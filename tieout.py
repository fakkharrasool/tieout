"""FS Tie-out prototype (v0.2)

Reads a financial statements PDF (text-based, not scanned) and runs:
  C   Casting        - totals and subtotals on the statements add up (any number of columns)
  X   Cross-cast     - in the statement of changes in equity, each row's total equals its columns
  B   Balance        - total assets equal total equity and liabilities
  NC  Note casting   - figures inside notes add up to their subtotals and totals
  N   Note tie       - each face figure with a note reference is found in that note
  PY  Prior year     - comparatives equal last year's figures (when a prior-year PDF is supplied)

Outputs an Excel exceptions report and a tickmarked copy of the PDF.

Usage:
  python tieout.py CURRENT.pdf [--prior PRIOR.pdf] [--out OUTPUT_FOLDER]

How totals are recognised (no AI yet): a line is a total if it has figures and either no label,
a label like "Total ...", "Net ...", "Profit ...", "Closing balance", or a label in capitals.
A total is accepted if it equals one of: the lines since the last sub-heading, the lines since the
last total, the whole section, a running total (previous total plus lines since), the last few
lines, or the sum of earlier section totals. "Less:" groups are subtracted.
"""
import argparse
import re
from dataclasses import dataclass, field
from pathlib import Path

import pdfplumber
try:
    import pypdfium2 as pdfium
    import pytesseract
    HAVE_OCR = True
except ImportError:
    HAVE_OCR = False
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from pypdf import PdfReader, PdfWriter
from reportlab.lib.colors import Color
from reportlab.pdfgen import canvas

VALUE_RE = re.compile(r"^\(?-?\d{1,3}(,\d{3})*(\.\d+)?\)?$|^\(?-?\d+(\.\d+)?\)?$|^-$")
YEAR_RE = re.compile(r"^(19|20)\d{2}$")
NOTEREF_RE = re.compile(r"^\d{1,2}(\.\d{1,2}){0,2}$")
NOTE_HEAD_RE = re.compile(r"^(\d{1,2})[.,]\s+[A-Z][A-Z ,'&()/\-‘’]+")
SUBNOTE_HEAD_RE = re.compile(r"^(\d{1,2})[.,](\d{1,2})(\.\d{1,2})?\.?\s+[A-Za-z]")
TOTAL_WORDS = ("total", "net ", "profit ", "loss ", "profit for", "loss for", "gross ", "closing ",
               "cash and cash equivalents at end")
SKIP_WORDS = {"rupees", "(rupees", "‘000)", "'000)", "’000)", "note", "rs", "(rs"}
TOL = 1


def parse_num(t):
    if t == "-":
        return 0
    neg = (t.startswith("(") and t.endswith(")")) or t.startswith("-")
    v = float(t.strip("()-").replace(",", ""))
    v = int(v) if v.is_integer() else v
    return -v if neg else v


def fmt(v):
    if v is None:
        return ""
    if isinstance(v, float):
        s = f"{abs(v):,.2f}"
    else:
        s = f"{abs(v):,}"
    return f"({s})" if v < 0 else s


@dataclass
class Line:
    page: int
    top: float
    bottom: float
    label: str
    scope: str          # "Company" or "Consolidated"
    statement: str
    note_ref: str | None = None
    values: dict = field(default_factory=dict)   # column key -> value
    boxes: dict = field(default_factory=dict)    # column key -> bbox
    note_no: int | None = None                   # note this line sits in (notes section)
    new_section: bool = False                    # note / sub-note heading starts a fresh section
    ocr: bool = False                            # read from a scanned image

    @property
    def is_total(self):
        if not self.values:
            return False
        lab = self.label.strip().lower()
        if not lab:
            return True
        letters = re.sub(r"[^A-Za-z]", "", self.label)
        if letters and letters.isupper() and len(letters) > 3:
            return True
        return lab.startswith(TOTAL_WORDS)


@dataclass
class Result:
    check: str
    where: str
    item: str
    col: str
    shown: object
    expected: object
    ok: bool
    page: int
    box: tuple | None
    detail: str = ""

    @property
    def diff(self):
        try:
            return round(self.shown - self.expected, 2)
        except TypeError:
            return None


# ------------------------------------------------------------------ reading the PDF

def group_rows(words, tol=None):
    """Group words into rows. Scanned (OCR) words are grouped by their vertical centre, which is steadier."""
    if not words:
        return []
    ocr = words[0].get("fontname") == "OCR"
    tol = tol or (4.0 if ocr else 3.0)
    key = (lambda w: (w["top"] + w["bottom"]) / 2) if ocr else (lambda w: w["top"])
    rows = []
    for w in sorted(words, key=lambda w: (key(w), w["x0"])):
        if rows and abs(key(w) - rows[-1][0]) <= tol:
            rows[-1][1].append(w)
        else:
            rows.append([key(w), [w]])
    return [sorted(r[1], key=lambda w: w["x0"]) for r in rows]


def is_value_token(t):
    return bool(VALUE_RE.match(t)) and not YEAR_RE.match(t)


def has_letters(t):
    return bool(re.search(r"[A-Za-z]", t)) and t.lower() not in SKIP_WORDS



OCR_DPI = 300


def clean_token(t):
    t = t.strip("|—–_[]{}")
    if re.fullmatch(r"\(?-?\d{1,3}(\.\d{3})+\)?", t):          # OCR reads thousand commas as dots
        t = t.replace(".", ",")
    return t


def ocr_page(doc, pno):
    """Read a scanned page with Tesseract; return words in PDF points, like pdfplumber's."""
    page = doc[pno]
    l, b, r, t = page.get_mediabox()
    page.set_cropbox(l, b, r, t)                                # read the whole page, not just the visible crop
    img = page.render(scale=OCR_DPI / 72).to_pil().convert("L")
    d = pytesseract.image_to_data(img, config="--psm 6", output_type=pytesseract.Output.DICT)
    k = 72 / OCR_DPI
    words = []
    for i, txt in enumerate(d["text"]):
        txt = clean_token(txt or "")
        if not txt or float(d["conf"][i]) < 30:
            continue
        x0, y0 = d["left"][i] * k, d["top"][i] * k
        words.append({"text": txt, "x0": x0, "x1": x0 + d["width"][i] * k, "top": y0,
                      "bottom": y0 + d["height"][i] * k, "fontname": "OCR", "upright": True})
    return words


def without_overlapping_spaces(page):
    """Some PDFs place a space character on top of digits (\"9 79,515\"); drop spaces that overlap a character."""
    chars = [c for c in page.chars if c["text"] != " "]
    by_row = {}
    for c in chars:
        by_row.setdefault(round(c["top"]), []).append((c["x0"], c["x1"]))

    def overlaps(sp):
        for key in (round(sp["top"]) - 1, round(sp["top"]), round(sp["top"]) + 1):
            for x0, x1 in by_row.get(key, ()):
                if min(x1, sp["x1"]) - max(x0, sp["x0"]) > 0.2:
                    return True
        return False

    return page.filter(lambda o: not (o.get("object_type") == "char" and (
        o.get("size", 9) <= 5.2 or (o.get("text") == " " and overlaps(o)))))


def needs_ocr(page, words):
    area = float(page.width * page.height)
    img = sum(max(0, min(im["x1"], page.width) - max(im["x0"], 0)) *
              max(0, min(im["bottom"], page.height) - max(im["top"], 0)) for im in page.images)
    return img / area > 0.3 and len(words) < 60


def split_panels(words):
    """Statements printed side by side (liabilities left, assets right): return [left, right] or [words]."""
    rows = group_rows(words)
    starts = []
    for ws in rows:
        seen_label, seen_value = False, False
        for w in ws:
            t = w["text"]
            if not seen_value and has_letters(t) and len(t) > 2:
                seen_label = True                      # a label on the left ...
            elif seen_label and is_value_token(t) and len(t) >= 5:
                seen_value = True                      # ... its figures ...
            elif seen_value and has_letters(t) and len(t) > 2:
                if is_value_token(ws[-1]["text"]) and len(ws[-1]["text"]) >= 5:
                    starts.append(w["x0"])             # ... then a second label with figures at the end of the row
                break
    if len(starts) < 5:
        return [words]
    starts.sort()
    groups = []
    for x in starts:                                   # right-hand labels must line up with each other
        if groups and x - groups[-1][-1] <= 12:
            groups[-1].append(x)
        else:
            groups.append([x])
    best = max(groups, key=len)
    page_right = max(w["x1"] for w in words)
    if len(best) < 5 or best[0] < 0.35 * page_right:
        return [words]
    split = best[0] - 3
    left = [w for w in words if w["x0"] < split]
    right = [w for w in words if w["x0"] >= split]
    if sum(1 for w in right if is_value_token(w["text"]) and len(w["text"]) >= 5) < 5:
        return [words]
    return [left, right]


def page_columns(rows):
    """Right edges of figure columns on one page: figures that sit to the right of all words."""
    xs = []
    for ws in rows:
        last_alpha = max((i for i, w in enumerate(ws) if has_letters(w["text"])), default=-1)
        xs += [w["x1"] for w in ws[last_alpha + 1:]
               if is_value_token(w["text"]) and len(w["text"]) >= 3]
    xs.sort()
    clusters = []
    for x in xs:
        if clusters and x - clusters[-1][-1] <= 3:
            clusters[-1].append(x)
        else:
            clusters.append([x])
    return [sum(c) / len(c) for c in clusters if len(c) >= 3]


def title_of(text):
    """Return (scope, statement) if this line is a statement title, else None."""
    letters = re.sub(r"[^A-Za-z]", "", text)
    if not letters or not letters.isupper():
        return None
    t = text.upper()
    scope = "Consolidated" if "CONSOLIDATED" in t else "Company"
    if "NOTES TO THE" in t:
        return scope, "Notes"
    if "STATEMENT" not in t and "BALANCE SHEET" not in t and "ACCOUNT" not in t:
        return None
    if "FINANCIAL POSITION" in t or "BALANCE SHEET" in t:
        return scope, "Statement of financial position"
    if "COMPREHENSIVE INCOME" in t:
        return scope, "Statement of comprehensive income"
    if "PROFIT OR LOSS" in t or "PROFIT AND LOSS" in t or "INCOME STATEMENT" in t:
        return scope, "Statement of profit or loss"
    if "CHANGES IN EQUITY" in t:
        return scope, "Statement of changes in equity"
    if "CASH FLOW" in t:
        return scope, "Statement of cash flows"
    return None


def read_pdf(path):
    pages_words, ocr_pages = [], set()
    with pdfplumber.open(path) as pdf:
        heights = [float(p.height) for p in pdf.pages]
        doc = pdfium.PdfDocument(path) if HAVE_OCR else None
        for pno, p in enumerate(pdf.pages):
            ws = [w for w in without_overlapping_spaces(p).extract_words(extra_attrs=["fontname", "size"])
                  if w.get("upright", True) and w.get("size", 9) > 5.2]
            for w in ws:
                w["text"] = clean_token(w["text"])
            ws = [w for w in ws if w["text"]]
            if doc is not None and needs_ocr(p, ws):
                ws = ocr_page(doc, pno)
                ocr_pages.add(pno)
            pages_words.append(ws)
    read_pdf.ocr_pages = ocr_pages
    lines, scope, statement, note_no = [], "Company", None, None
    for pno, page_words in enumerate(pages_words):
      for words in split_panels(page_words):
        rows = group_rows(words)
        cols = page_columns(rows)
        for ws in rows[:8]:
            t = title_of(" ".join(w["text"] for w in ws))
            if t and ws[0]["top"] < 160:
                if t != (scope, statement):
                    scope, statement = t
                    note_no = None
                break
        for ws in rows:
            text = " ".join(w["text"] for w in ws)
            if title_of(text) or statement is None:
                continue
            if (len(ws) == 1 and ws[0]["text"].isdigit() and len(ws[0]["text"]) <= 3) or \
                    ws[0]["top"] > heights[pno] - 45 or ws[-1]["bottom"] < 45:
                continue  # page numbers, headers and footers
            if any(k in text for k in ("Chairman", "Chief Executive", "annexed notes", "Half Yearly")):
                continue
            ln = Line(pno, min(w["top"] for w in ws), max(w["bottom"] for w in ws), "", scope, statement)
            ln.ocr = pno in ocr_pages
            last_alpha = max((i for i, w in enumerate(ws) if has_letters(w["text"])), default=-1)
            label_words = []
            for i, w in enumerate(ws):
                t = w["text"]
                if t.lower() in SKIP_WORDS:
                    continue
                if i <= last_alpha:
                    label_words.append(t)
                    continue
                near = min(cols, key=lambda c: abs(c - w["x1"])) if cols else None
                aligned = near is not None and abs(near - w["x1"]) <= (12 if t == "-" else 5)
                if is_value_token(t) and aligned and round(near, 1) not in ln.values:
                    ln.values[round(near, 1)] = parse_num(t)
                    ln.boxes[round(near, 1)] = (w["x0"], w["top"], w["x1"], w["bottom"])
                elif (statement == "Statement of changes in equity" and is_value_token(t) and "," in t
                      and round(w["x1"], 1) not in ln.values):
                    ln.values[round(w["x1"], 1)] = parse_num(t)      # a sparse column (few figures in it)
                    ln.boxes[round(w["x1"], 1)] = (w["x0"], w["top"], w["x1"], w["bottom"])
                elif NOTEREF_RE.match(t) and ln.note_ref is None and label_words and w["x0"] > 150:
                    ln.note_ref = t
                else:
                    label_words.append(t)
            ln.label = " ".join(label_words).strip()
            first_val = next((i for i, w in enumerate(ws) if i > last_alpha and is_value_token(w["text"])), None)
            rs_before = first_val is not None and first_val > 0 and \
                ws[first_val - 1]["text"].lower().rstrip(".") in ("rs", "pkr", "rupees", "usd", "us$")
            if (len(label_words) > 10 and re.search(r"\d{1,3},\d{3}", ln.label) and len(ln.values) == 1) or \
                    (rs_before and len(ln.values) == 1):
                # a sentence that happens to end with an amount: narrative, not a figure
                ln.label = text
                ln.values, ln.boxes = {}, {}
            if not ln.values and ln.label and YEAR_RE.match(ln.label.split(" ")[-1]):
                continue  # header rows such as "June 30, 2026"
            if statement == "Notes":
                if (NOTE_HEAD_RE.match(ln.label) or re.match(r"^\d{1,2}[.,]$", ln.label)) and not ln.values:
                    note_no = int(re.match(r"\d+", ln.label).group())
                    ln.new_section = True
                elif SUBNOTE_HEAD_RE.match(ln.label) and not ln.values:
                    note_no = int(re.match(r"\d+", ln.label).group())
                    ln.new_section = True
                ln.note_no = note_no
            if ln.label or ln.values:
                lines.append(ln)
    lines = merge_wrapped(lines)
    canonical_columns(lines)
    return lines


def canonical_columns(lines):
    """Within each statement / note, number the figure columns 1, 2, 3... from the left."""
    groups = {}
    for ln in lines:
        groups.setdefault((ln.scope, ln.statement, ln.note_no), []).append(ln)
    for bl in groups.values():
        xs = sorted({k for l in bl for k in l.values})
        clusters = []
        for x in xs:
            if clusters and x - clusters[-1][-1] <= 8:
                clusters[-1].append(x)
            else:
                clusters.append([x])
        cmap = {x: i for i, c in enumerate(clusters) for x in c}
        for l in bl:
            l.values = {cmap[k]: v for k, v in l.values.items()}
            l.boxes = {cmap[k]: b for k, b in l.boxes.items()}


def merge_wrapped(lines):
    """Join label lines that wrap onto the next line (continuation starts in lower case)."""
    out = []
    for ln in lines:
        prev = out[-1] if out else None
        if (prev and not prev.values and ln.label and ln.label[0].islower() and prev.page == ln.page
                and prev.statement == ln.statement and not ln.new_section and ln.top - prev.bottom < 8):
            ln.label = prev.label + " " + ln.label
            ln.new_section = prev.new_section
            ln.note_ref = ln.note_ref or prev.note_ref
            out[-1] = ln
            continue
        out.append(ln)
    return out


# ------------------------------------------------------------------ casting engine

class Section:
    def __init__(self, last_total=None):
        self.entries = []      # list of [value, is_total]
        self.markers = []      # stack of (index, is_less) opened by sub-headings
        self.last_total = last_total
        self.last_total_idx = -1


def is_caps_heading(label):
    letters = re.sub(r"[^A-Za-z]", "", label)
    return letters.isupper() and len(letters) > 3


def cast_lines(lines, where, results, check="Casting"):
    """Cast every column of a run of lines (a statement or a note)."""
    keys = sorted({k for l in lines for k in l.values})
    for key in keys:
        sec, closed = Section(), []
        for ln in lines:
            if not ln.values:                                   # a heading or sub-heading
                if ln.new_section:
                    sec, closed = Section(), []
                elif is_caps_heading(ln.label):
                    if sec.entries:
                        closed.append(sum(e[0] for e in sec.entries))
                    sec = Section(sec.last_total)
                else:
                    sec.markers.append((len(sec.entries), ln.label.lower().startswith("less")))
                continue
            if key not in ln.values:
                continue
            v = ln.values[key]
            lab = ln.label.lower()
            total = ln.is_total or (lab.startswith("balance as at") and sec.entries) or ln.label.endswith(":")
            if not total:
                less = lab.startswith("less") or any(m[1] for m in sec.markers)
                sec.entries.append([-v if less and v > 0 else v, False])
                continue
            # candidate explanations for this total, most specific first
            cands = []
            if sec.markers and sec.entries[sec.markers[-1][0]:]:
                idx, less = sec.markers[-1]
                cands.append(("group", sum(e[0] for e in sec.entries[idx:]), idx, less))
            since = sec.entries[sec.last_total_idx + 1:]
            if since:
                cands.append(("since", sum(e[0] for e in since), sec.last_total_idx + 1, False))
                if sec.last_total is not None:
                    cands.append(("running", sec.last_total + sum(e[0] for e in since), 0, False))
            if sec.entries:
                cands.append(("section", sum(e[0] for e in sec.entries), 0, False))
            for k in range(1, len(closed) + 1):
                if sec.entries or k > 1:
                    cands.append((f"sections{k}", sum(closed[-k:]) + sum(e[0] for e in sec.entries), 0, False))
            n_tot = 0
            for e in reversed(sec.entries):
                if not e[1]:
                    break
                n_tot += 1
            for k in range(2, n_tot + 1):
                cands.append(("tail", sum(e[0] for e in sec.entries[-k:]), len(sec.entries) - k, False))
            for k in range(2, len(since)):
                cands.append(("tail", sum(e[0] for e in since[-k:]), len(sec.entries) - k, False))
            if not cands:          # an opening figure, e.g. profit brought into comprehensive income
                sec.entries.append([v, True])
                sec.last_total, sec.last_total_idx = v, len(sec.entries) - 1
                continue
            match, sign = None, 1
            for c in cands:
                if abs(c[1] - v) <= TOL:
                    match = c
                    break
                if c[3] and abs(c[1] + v) <= TOL:              # a "Less:" group shown as a positive figure
                    match, sign = c, -1
                    break
            item = ln.label or "(subtotal)"
            if not match:
                if check == "Note casting" and ln.label and not lab.startswith("total"):
                    sec.entries.append([v, False])            # a labelled line in a note: treat as an item
                    continue
                best = min(cands, key=lambda c: abs(c[1] - v))
                labelled_note_total = check == "Note casting" and ln.label
                results.append(Result(check, where, item, col_name(key), v, best[1],
                                      None if labelled_note_total else False, ln.page, ln.boxes[key],
                                      "Labelled 'total' does not agree to the lines above - may not be a total, check"
                                      if labelled_note_total else "Total does not agree to the figures above it"))
                match, sign = best, 1          # carry the shown figure forward in the closest structure
            else:
                results.append(Result(check, where, item, col_name(key), v, v, True, ln.page, ln.boxes[key]))
            kind, _, start, _ = match
            newv = v * sign
            if kind == "group":
                del sec.entries[start:]
                sec.markers.pop()
            elif kind in ("since", "tail"):
                del sec.entries[start:]
                sec.markers = [m for m in sec.markers if m[0] < start]
            else:                                              # running, section, sectionsN
                sec.entries, sec.markers = [], []
                if kind.startswith("sections"):
                    closed = closed[:-int(kind[8:])]
            sec.entries.append([newv, True])
            sec.last_total, sec.last_total_idx = newv, len(sec.entries) - 1


def col_name(key):
    return f"Column {key + 1}"


# ------------------------------------------------------------------ other checks

def blocks_by(lines, keyfn):
    out = {}
    for ln in lines:
        out.setdefault(keyfn(ln), []).append(ln)
    return out


def relabel_columns(results, lines):
    """Turn raw column keys into 'Column 1, 2...' counted from the left within each statement."""
    order = {}
    for ln in lines:
        order.setdefault((ln.scope, ln.statement), set()).update(ln.values.keys())
    return order


def balance_check(lines, results):
    for scope in ("Company", "Consolidated"):
        bs = [l for l in lines if l.scope == scope and l.statement == "Statement of financial position"]
        ta = next((l for l in bs if l.label.lower().strip() == "total assets"), None)
        tel = next((l for l in bs if "total equity and liabilities" in l.label.lower()), None)
        if not ta or not tel:
            continue
        for k in ta.values:
            if k in tel.values:
                ok = abs(ta.values[k] - tel.values[k]) <= TOL
                results.append(Result("Balance", f"{scope} - financial position",
                                      "Total assets vs total equity and liabilities", col_name(k),
                                      tel.values[k], ta.values[k], ok, tel.page, tel.boxes[k],
                                      "" if ok else "Statement of financial position does not balance"))


def cross_cast_soce(lines, results):
    """Each row: the last column is the total. Where a middle column is itself a sub-total
    (e.g. equity attributable to owners, before non-controlling interest), check it too."""
    for ln in lines:
        if ln.statement != "Statement of changes in equity" or len(ln.values) < 3:
            continue
        keys = sorted(ln.values)
        vals = [ln.values[k] for k in keys]
        where = f"{ln.scope} - changes in equity"
        item = ln.label or "(subtotal)"
        total_k = keys[-1]
        sub_i = None
        for i in range(2, len(vals) - 1):              # a middle column equal to the columns before it
            if abs(sum(vals[:i]) - vals[i]) <= TOL and vals[i] != 0:
                sub_i = i
        if sub_i is not None:
            expected = vals[sub_i] + sum(vals[sub_i + 1:-1])
            results.append(Result("Cross-cast", where, item, "Owners' total column", vals[sub_i],
                                  sum(vals[:sub_i]), True, ln.page, ln.boxes[keys[sub_i]]))
        else:
            expected = sum(vals[:-1])
        ok = abs(expected - vals[-1]) <= TOL
        results.append(Result("Cross-cast", where, item, "Total column", vals[-1], expected, ok, ln.page,
                              ln.boxes[total_k], "" if ok else "Row total does not equal the sum of the columns"))


def note_ties(lines, results):
    notes = {}
    for ln in lines:
        if ln.statement == "Notes" and ln.note_no is not None and ln.values:
            notes.setdefault((ln.scope, ln.note_no), []).append(ln)
    for ln in lines:
        if ln.statement == "Notes" or not ln.note_ref or not ln.values:
            continue
        try:
            n = int(ln.note_ref.split(".")[0])
        except ValueError:
            continue
        note_lines = notes.get((ln.scope, n))
        where = f"{ln.scope} - {ln.statement.replace('Statement of ', '')}"
        for k, v in ln.values.items():
            if v == 0:
                continue
            if not note_lines:
                results.append(Result("Note tie", where, f"{ln.label} (Note {ln.note_ref})", col_name(k), v,
                                      None, None, ln.page, ln.boxes[k],
                                      f"Note {n} has no table of figures - tie manually"))
                continue
            found = [nl for nl in note_lines
                     if any(abs(abs(x) - abs(v)) <= TOL for x in nl.values.values())]
            ok = bool(found)
            if not ok and len(note_lines) < 2:
                results.append(Result("Note tie", where, f"{ln.label} (Note {ln.note_ref})", col_name(k), v,
                                      None, None, ln.page, ln.boxes[k],
                                      f"Note {n} is mainly narrative - tie the figure manually"))
                continue
            results.append(Result("Note tie", where, f"{ln.label} (Note {ln.note_ref})", col_name(k), v,
                                  v if ok else None, ok, ln.page, ln.boxes[k],
                                  f"Agrees to note {n}, page {found[0].page + 1}" if ok
                                  else f"Figure not found in note {n}"))


def norm(label):
    return re.sub(r"[^a-z ]", "", label.lower()).strip()


def prior_year(lines, prior_lines, results):
    prior = {}
    for l in prior_lines:
        if l.statement != "Notes" and l.label and l.values:
            prior.setdefault((l.scope, l.statement, norm(l.label)), l)
    for ln in lines:
        if ln.statement in ("Notes", "Statement of changes in equity") or not ln.label or len(ln.values) != 2:
            continue
        p = prior.get((ln.scope, ln.statement, norm(ln.label)))
        k_py = sorted(ln.values)[1]
        v = ln.values[k_py]
        where = f"{ln.scope} - {ln.statement.replace('Statement of ', '')}"
        if p is None:
            results.append(Result("Prior year", where, ln.label, "Comparative", v, None, None, ln.page,
                                  ln.boxes[k_py], "Line not found in prior-year statements - check manually"))
            continue
        pv = p.values[sorted(p.values)[0]]
        ok = abs(v - pv) <= TOL
        results.append(Result("Prior year", where, ln.label, "Comparative", v, pv, ok, ln.page, ln.boxes[k_py],
                              "" if ok else "Comparative does not agree to prior-year figure"))


def run(current, prior=None):
    lines = read_pdf(current)
    results = []
    for (scope, st), bl in blocks_by(lines, lambda l: (l.scope, l.statement)).items():
        if st == "Notes":
            for n, nb in blocks_by(bl, lambda l: l.note_no).items():
                if n is not None:
                    cast_lines(nb, f"{scope} - Note {n}", results, check="Note casting")
        elif st != "Statement of changes in equity":
            cast_lines(bl, f"{scope} - {st.replace('Statement of ', '')}", results)
    balance_check(lines, results)
    cross_cast_soce(lines, results)
    note_ties(lines, results)
    if prior:
        prior_year(lines, read_pdf(prior), results)
    ocr = getattr(read_pdf, "ocr_pages", set())
    for r in results:
        if r.page in ocr and r.ok is not True:
            r.detail = (r.detail + " " if r.detail else "") + "(scanned page - confirm the figure; OCR may have misread it)"
    results.sort(key=lambda r: (r.page, r.box[1] if r.box else 0))
    return results, lines


# ------------------------------------------------------------------ outputs

CODES = {"Casting": "C", "Cross-cast": "X", "Balance": "B", "Note casting": "NC", "Note tie": "N",
         "Prior year": "PY"}


def status(r):
    return "Agrees" if r.ok else ("Review" if r.ok is None else "Exception")


def write_excel(results, path, source):
    wb = Workbook()
    head_fill = PatternFill("solid", fgColor="1F3864")
    fills = {"Exception": PatternFill("solid", fgColor="FDE2E1"), "Review": PatternFill("solid", fgColor="FFF4CE")}
    headers = ["#", "Status", "Check", "Where", "Line item", "Column", "Shown", "Expected", "Difference",
               "Page", "Comment"]

    def sheet(ws, rows):
        ws.append(headers)
        for c in ws[1]:
            c.font, c.fill = Font(bold=True, color="FFFFFF"), head_fill
        for i, r in enumerate(rows, 1):
            st = status(r)
            ws.append([i, st, r.check, r.where, r.item, r.col, r.shown, r.expected, r.diff, r.page + 1,
                       r.detail])
            if st in fills:
                for c in ws[ws.max_row]:
                    c.fill = fills[st]
        for col, w in zip("ABCDEFGHIJK", (5, 10, 13, 32, 46, 13, 16, 16, 13, 6, 46)):
            ws.column_dimensions[col].width = w
        for row in ws.iter_rows(min_row=2, min_col=7, max_col=9):
            for c in row:
                c.number_format = '#,##0.##;(#,##0.##);"-"'
        ws.freeze_panes = "A2"

    s = wb.active
    s.title = "Summary"
    s.append(["FS tie-out report (prototype v0.4)"])
    s["A1"].font = Font(bold=True, size=14)
    s.append(["File checked", Path(source).name])
    s.append(["Checks run", len(results)])
    s.append(["Exceptions", sum(r.ok is False for r in results)])
    s.append(["To review manually", sum(r.ok is None for r in results)])
    ocr = sorted(p + 1 for p in getattr(read_pdf, "ocr_pages", set()))
    s.append(["Scanned pages read by OCR", ", ".join(map(str, ocr)) if ocr else "None"])
    s.append([])
    s.append(["Check", "Run", "Agrees", "Exceptions", "Review"])
    for c in s[8]:
        c.font = Font(bold=True)
    for name in CODES:
        rs = [r for r in results if r.check == name]
        s.append([name, len(rs), sum(r.ok is True for r in rs), sum(r.ok is False for r in rs),
                  sum(r.ok is None for r in rs)])
    s.append([])
    s.append(["Tickmarks: green tick = agrees, red cross = exception, amber ? = review manually. "
              "Codes: C casting, X cross-cast, B balance, NC note casting, N note tie, PY prior year."])
    for col, w in zip("ABCDE", (26, 30, 10, 12, 10)):
        s.column_dimensions[col].width = w
    sheet(wb.create_sheet("Exceptions"), [r for r in results if r.ok is not True])
    sheet(wb.create_sheet("All checks"), results)
    wb.save(path)


def write_marked_pdf(src, results, path):
    writer = PdfWriter(clone_from=src)          # pages belong to the writer before they are stamped
    green, red, amber = Color(0.1, 0.55, 0.2), Color(0.85, 0.1, 0.1), Color(0.85, 0.55, 0.0)
    by_page = {}
    for r in results:
        if r.box:
            by_page.setdefault(r.page, []).append(r)
    tmp = Path(path).with_suffix(".overlay.tmp.pdf")
    for pno, page in enumerate(writer.pages):
        marks = by_page.get(pno)
        if not marks:
            continue
        w, h = float(page.mediabox.width), float(page.mediabox.height)
        c = canvas.Canvas(str(tmp), pagesize=(w, h))
        slots = {}
        for r in marks:
            x0, top, x1, bottom = r.box
            k = (round(x1), round(top))
            n = slots.get(k, 0)
            slots[k] = n + 1
            x, y = x1 + 1.5, h - bottom + 0.5 + n * 5.5
            col = green if r.ok else (amber if r.ok is None else red)
            c.setStrokeColor(col)
            c.setFillColor(col)
            c.setLineWidth(0.8)
            if r.ok:
                c.lines([(x, y + 2.2, x + 1.5, y + 0.8), (x + 1.5, y + 0.8, x + 4.5, y + 4.5)])
            elif r.ok is None:
                c.setFont("Helvetica-Bold", 5)
                c.drawString(x + 0.5, y + 0.5, "?")
            else:
                c.lines([(x, y + 0.8, x + 3.8, y + 4.6), (x, y + 4.6, x + 3.8, y + 0.8)])
            c.setFont("Helvetica-Bold", 3.6)
            c.drawString(x + 5, y + 1, CODES[r.check])
            if r.ok is not True:
                c.setLineWidth(0.6)
                c.rect(x0 - 1.2, h - bottom - 1.2, x1 - x0 + 2.4, bottom - top + 2.4, stroke=1, fill=0)
        c.save()
        page.merge_page(PdfReader(str(tmp)).pages[0])
    tmp.unlink(missing_ok=True)
    with open(path, "wb") as f:
        writer.write(f)


def main():
    ap = argparse.ArgumentParser(description="FS tie-out prototype")
    ap.add_argument("current")
    ap.add_argument("--prior")
    ap.add_argument("--out", default="output")
    a = ap.parse_args()
    out = Path(a.out)
    out.mkdir(exist_ok=True)
    results, _ = run(a.current, a.prior)
    stem = Path(a.current).stem
    write_excel(results, out / f"{stem}_tieout_report.xlsx", a.current)
    write_marked_pdf(a.current, results, out / f"{stem}_tickmarked.pdf")
    exc = [r for r in results if r.ok is False]
    rev = [r for r in results if r.ok is None]
    print(f"{len(results)} checks run: {len(results) - len(exc) - len(rev)} agree, {len(exc)} exceptions, "
          f"{len(rev)} to review")
    for r in exc + rev:
        print(f"  [{status(r)}][{r.check}] p{r.page + 1} {r.where} | {r.item} | {r.col}: shown {fmt(r.shown)}, "
              f"expected {fmt(r.expected)} | {r.detail}")


if __name__ == "__main__":
    main()
