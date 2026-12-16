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
import hashlib
import json
import re
from dataclasses import dataclass, field
from pathlib import Path

import math
import numpy as np
from PIL import Image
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
               "cash and cash equivalents at end", "operating profit", "operating loss", "cash generated from",
               "cash used in operations", "cash at end", "balance at end", "balance at the end")
SKIP_WORDS = {"rupees", "(rupees", "‘000)", "'000)", "’000)", "note", "rs", "(rs"}
TOL = 1


def parse_num(t):
    if t == "-":
        return 0
    neg = t.startswith("(") or t.endswith(")") or t.startswith("-")   # "(83,130)" sometimes arrives as "83,130)"
    v = float(t.strip("()-").replace(",", ""))
    v = int(v) if v.is_integer() else v
    return -v if neg else v


def fmt(v):
    if v is None:
        return ""
    if isinstance(v, str):
        return v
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
    note_ref_box: tuple | None = None            # where the note number sits on the page
    table: str = ""                              # title of the note table the line belongs to
    table_years: bool = False                    # the table's columns are years (current, prior)
    cmp: tuple | None = None                     # (month, year) of the comparative column, from its header

    @property
    def is_total(self):
        if not self.values or getattr(self, "force_item", False):
            return False
        lab = self.label.strip().lower()
        if not lab:
            return True
        if re.match(r"(equity holders|owners|shareholders|holders) of|non[- ]controlling interests?$|"
                    r"attributable to|(profit|loss|gain) on ", lab):
            return False                      # attribution lines / "profit on deposits" are items, not totals
        letters = re.sub(r"[^A-Za-z]", "", self.label)
        if letters and letters.isupper() and len(letters) > 3 and not getattr(self, "caps_style", False):
            return True                       # a capitalised caption among normal-case items is a total
        if re.match(r"other comprehensive .*net of tax", lab) or re.match(
                r"other comprehensive (income|loss|\(loss\)|income\s*/\s*\(loss\)|\(loss\)\s*/\s*income)"
                r" for the (year|period)", lab):
            return True                       # OCI subtotal: "Other comprehensive income - net of tax / for the year"
        if re.match(r"(less:?\s*)?closing (stock|inventor)", lab):
            return False                      # "Closing stock of finished goods" is a deduction, not a total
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

PROGRESS = None           # optional callable(stage, done, total) - the web app shows it while a job runs


def _progress(stage, done, total):
    fn = PROGRESS
    if fn is not None:
        try:
            fn(stage, done, total)
        except Exception:                       # progress must never break a run
            pass


def text_layer_chars(doc, pno):
    """How many characters pdfium can pull from a page's text layer. 0 means there is no text to search:
    a scanned page, or a report printed to PDF with its text drawn as outlines. None if it cannot tell."""
    try:
        tp = doc[pno].get_textpage()
    except Exception:
        return None
    try:
        return tp.count_chars()
    finally:
        try:
            tp.close()
        except Exception:
            pass


def ocr_readable(words, ink):
    """A page that has ink on it should come back from OCR as words, not noise. Blank pages are fine."""
    if ink < 0.004:
        return True                                   # nothing on the page to read
    texts = [w["text"] for w in words]
    chars = sum(len(t) for t in texts)
    if chars == 0:
        return False
    real_words = sum(1 for t in texts if sum(c.isalpha() for c in t) >= 3)
    letters = sum(c.isalpha() for c in "".join(texts))
    return real_words >= 6 and letters >= 0.3 * chars


def clean_token(t):
    t = t.strip("|—–_[]{}")
    if t in ("(", ")", "-(", "(-"):                                # a bracket split off from its figure
        return ""
    if re.fullmatch(r"\(?-?\d{1,3}(\.\d{3})+\)?", t):          # OCR reads thousand commas as dots
        t = t.replace(".", ",")
    return t


def table_skew(words):
    """Tilt (degrees) of a scanned table, from its figures: on one row the right-hand column sits higher or
    lower than the left-hand one. Uses the two fullest figure columns; 0 when straight or unclear. (A whole-page
    measure would be fooled by a straight letterhead above a tilted table pasted as a picture.)"""
    figs = [w for w in words if is_value_token(w["text"]) and "," in w["text"]]
    if len(figs) < 8:
        return 0.0
    cols = []
    for w in sorted(figs, key=lambda w: w["x1"]):
        if cols and w["x1"] - cols[-1][-1]["x1"] <= 15:
            cols[-1].append(w)
        else:
            cols.append([w])
    cols = sorted(sorted(cols, key=len)[-2:], key=lambda c: c[0]["x1"])
    if len(cols) < 2 or min(len(c) for c in cols) < 4:
        return 0.0
    mid = lambda w: (w["top"] + w["bottom"]) / 2
    slopes = []
    for a in cols[0]:
        b = min(cols[1], key=lambda b: abs(mid(b) - mid(a)))
        dx = b["x1"] - a["x1"]
        if abs(mid(b) - mid(a)) < 6 and dx > 20:
            slopes.append((mid(b) - mid(a)) / dx)
    if len(slopes) < 4:
        return 0.0
    slopes.sort()
    angle = math.degrees(math.atan(slopes[len(slopes) // 2]))
    return round(angle, 2) if 0.3 <= abs(angle) <= 6 else 0.0


def ocr_page(doc, pno, f=1.0, stats_out=None):
    """Read a scanned page with Tesseract; return words in PDF points, like pdfplumber's. f scales an
    oversized page (a scan saved with one point per pixel) to A4 units. stats_out (optional) records how
    much ink the page carries, so a page that comes back as noise can be told from a blank one."""
    page = doc[pno]
    l, b, r, t = page.get_mediabox()
    page.set_cropbox(l, b, r, t)                                # read the whole page, not just the visible crop
    img = page.render(scale=OCR_DPI / 72 * f).to_pil().convert("L")
    if stats_out is not None:
        stats_out[pno] = {"ink": sum(img.histogram()[:110]) / max(1, img.width * img.height)}

    def read(im):
        d = pytesseract.image_to_data(im, config="--psm 6", output_type=pytesseract.Output.DICT)
        k = 72 / OCR_DPI
        out = []
        for i, txt in enumerate(d["text"]):
            txt = clean_token(re.sub(r"^[~—–=_-]+(?=\(?\d{1,3},\d{3})", "", txt or ""))
            conf = float(d["conf"][i])
            if conf < 60 and re.fullmatch(r"\(?\d{3}(,\d{3})+\)?", txt):
                txt = leading_one(im, d["left"][i], d["top"][i], d["width"][i], d["height"][i], txt)
            if not txt or conf < 30 and not (conf >= 0 and re.fullmatch(r"\(?\d{1,3}(,\d{3})+\)?", txt)):
                continue                          # keep a clean figure even when Tesseract is unsure of it
            x0, y0 = d["left"][i] * k, d["top"][i] * k
            out.append({"text": txt, "x0": x0, "x1": x0 + d["width"][i] * k, "top": y0,
                        "bottom": y0 + d["height"][i] * k, "fontname": "OCR", "upright": True})
        return out

    def read_with_title(im):
        out = read(im)
        band = int(im.size[1] * 0.15)                # a full-page read can drop a large, thin title line:
        top = read(im.crop((0, 0, im.size[0], band)))  # read the top of the page on its own as well
        cut = band * 72 / OCR_DPI
        if len(" ".join(w["text"] for w in top)) > len(" ".join(w["text"] for w in out if w["bottom"] <= cut)):
            out = top + [w for w in out if w["top"] >= cut]
        return out

    words = read_with_title(img)
    angle = table_skew(words)
    read_pdf.page_rotation[pno] = angle
    if angle:                                     # a tilted table: straighten the scan and read it again
        words = read_with_title(img.rotate(angle, resample=Image.BICUBIC, expand=False, fillcolor=255))
    return words


def leading_one(im, l, t, w, h, txt):
    """Thin fonts lose a leading "1," ("1,499,085,072" read as "499,085,072"). Re-read the figure on its own,
    a little wider to the left, without the light shading and without a box border; take the "1" if found."""
    digits = re.sub(r"\D", "", txt)
    for m in (40, 100):
        crop = im.crop((max(0, l - m), max(0, t - 15), l + w + 15, t + h + 15)).point(lambda v: 255 if v > 170 else 0)
        a = np.asarray(crop) < 128
        tall = [x for x in range(min(m, a.shape[1])) if a[:, x].mean() > 0.85]
        if tall:                                       # a box border on the left - cut it off
            crop = crop.crop((tall[-1] + 3, 0, crop.width, crop.height))
        crop = crop.resize((crop.width * 3, crop.height * 3))
        r = pytesseract.image_to_string(crop, config="--psm 7 -c tessedit_char_whitelist=0123456789,()")
        if re.sub(r"\D", "", r) == "1" + digits:
            n = "{:,}".format(int("1" + digits))
            return "(" + n + ")" if txt.startswith("(") else n
    return txt


def align_labels(words):
    """On a scanned statement the captions can sit lower than their figures, and even run at a different line
    spacing (a table pasted as a picture). Find the stretch and shift (y' = a*y + b) that best brings the caption
    rows onto the figure rows, and apply it to the caption words, if it clearly helps."""
    figs = [w for w in words if is_value_token(w["text"]) and ("," in w["text"] or "(" in w["text"])]
    if len(figs) < 6:
        return words
    first_fig = min(w["x0"] for w in figs)
    labels = [w for w in words if has_letters(w["text"]) and w["x1"] < first_fig - 5]
    if len(labels) < 6:
        return words
    fig_rows = sorted({round((w["top"] + w["bottom"]) / 2, 1) for w in figs})
    lab_rows = sorted({round((w["top"] + w["bottom"]) / 2, 1) for w in labels})
    gap = sorted(b - a for a, b in zip(fig_rows, fig_rows[1:]) if b - a > 2)
    row_h = gap[len(gap) // 2] if gap else 12
    F = np.array(fig_rows)
    L = np.array(lab_rows)
    y0 = float(L.min())                                   # stretch about the first caption

    def cost(a, b):
        y = (L - y0) * a + y0 + b
        return float(np.minimum(np.abs(y[:, None] - F[None, :]).min(axis=1), row_h / 2).sum())

    base = cost(1.0, 0.0)
    best = (base, 1.0, 0.0)
    for a in np.arange(0.85, 1.25, 0.01):
        for b in np.arange(-1.5 * row_h, 1.5 * row_h, 0.25):
            c = cost(a, b)
            if c < best[0] - 1e-9:
                best = (c, float(a), float(b))
    c, a, b = best
    if c > 0.6 * base or (abs(a - 1) < 0.005 and abs(b) < 1.5):
        return words
    ids = {id(w) for w in labels}
    out = []
    for w in words:
        if id(w) in ids:
            mid = (w["top"] + w["bottom"]) / 2
            new = (mid - y0) * a + y0 + b
            w = dict(w, top=w["top"] + new - mid, bottom=w["bottom"] + new - mid)
        out.append(w)
    return out


def without_overlapping_spaces(page):
    """Some PDFs place a space character on top of digits (\"9 79,515\"); drop spaces that overlap a character."""
    chars = [c for c in page.chars if c["text"].isdigit()]
    by_row = {}
    for c in chars:
        by_row.setdefault(round(c["top"]), []).append((c["x0"], c["x1"]))

    def overlaps(sp):
        width = max(sp["x1"] - sp["x0"], 0.1)
        for key in (round(sp["top"]) - 1, round(sp["top"]), round(sp["top"]) + 1):
            for x0, x1 in by_row.get(key, ()):
                if min(x1, sp["x1"]) - max(x0, sp["x0"]) >= 0.5 * width:   # a space sitting on a digit
                    return True
        return False

    return page.filter(lambda o: not (o.get("object_type") == "char" and (
        o.get("size", 9) <= 5.2 or (o.get("text") == " " and overlaps(o)))))


def needs_ocr(page, words):
    area = float(page.width * page.height)
    img = sum(max(0, min(im["x1"], page.width) - max(im["x0"], 0)) *
              max(0, min(im["bottom"], page.height) - max(im["top"], 0)) for im in page.images)
    if len(words) >= 60:
        return False
    # a scan, or text drawn as outlines (shapes, no font) - both have to be read from the picture
    return img / area > 0.3 or len(page.curves) > 400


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
    """Figure columns on one page. Figures are usually right-aligned, but some reports left-align them;
    use whichever edge lines the figures up best. Returns the column positions; the edge used is kept
    in page_columns.edge ("x1" right, "x0" left)."""
    toks = []
    for ws in rows:
        last_alpha = max((i for i, w in enumerate(ws) if has_letters(w["text"])), default=-1)
        toks += [w for w in ws[last_alpha + 1:] if is_value_token(w["text"]) and len(w["text"]) >= 3
                 and not NOTEREF_RE.match(w["text"])]          # "27.2", "34.6" are note numbers, not figures

    def clusters(edge):
        xs = sorted(w[edge] for w in toks)
        out = []
        for x in xs:
            if out and x - out[-1][-1] <= 3:
                out[-1].append(x)
            else:
                out.append([x])
        need = 3 if len(toks) >= 20 else 2           # a short statement (e.g. OCI) has few figures per column
        return [c for c in out if len(c) >= need]

    best = None
    for edge in ("x1", "x0"):
        cl = clusters(edge)
        covered = sum(len(c) for c in cl)
        score = (covered, -len(cl))
        if best is None or score > best[0]:
            best = (score, edge, [sum(c) / len(c) for c in cl])
    page_columns.edge = best[1] if best else "x1"
    return best[2] if best else []


page_columns.edge = "x1"


STMT_RE = re.compile(r"^(\d{1,2}\.\s+)?(consolidated |company |group |separate )?(condensed )?(interim )?"
                     r"(statement of (financial position|comprehensive income|profit or loss( and other comprehensive"
                     r" income)?|changes in (shareholders'?|members'? )?equity|cash flows?)|balance sheet|"
                     r"income statement|profit and loss account|cash flows?( statement)?|equity statement)\s*$", re.I)


def title_of(text, loose=False):
    """Return (scope, statement) if this line is a statement title, else None.
    loose=True also accepts titles in normal case ("2. Consolidated statement of cash flows")."""
    letters = re.sub(r"[^A-Za-z]", "", text)
    if loose and len(text) < 90 and re.match(r"^notes to the (condensed )?(interim )?(consolidated )?"
                                             r"(financial statements|accounts)\b", text.strip(), re.I):
        return ("Consolidated" if re.search(r"(?<!un)consolidated", text.lower()) else "Company"), "Notes"
    if loose and len(text) < 90 and STMT_RE.match(text.strip()):
        letters = letters.upper()
        text = text.upper()
    if not letters or not letters.isupper():
        return None
    t = text.upper()
    scope = "Consolidated" if (re.search(r"(?<!UN)CONSOLIDATED", t) or t.strip().startswith("GROUP ")) \
        else "Company"                         # "UNCONSOLIDATED" statements are the company's own
    if "NOTES TO THE" in t:
        return scope, "Notes"
    if "STATEMENT" not in t and "BALANCE SHEET" not in t and "ACCOUNT" not in t and not \
            re.fullmatch(r"\s*((GROUP|COMPANY|CONSOLIDATED) )?CASH FLOWS?\s*", t):
        return None
    if "FINANCIAL POSITION" in t or "BALANCE SHEET" in t:
        return scope, "Statement of financial position"
    if "COMPREHENSIVE INCOME" in t:
        return scope, "Statement of comprehensive income"
    if "PROFIT OR LOSS" in t or "PROFIT AND LOSS" in t or "INCOME STATEMENT" in t:
        return scope, "Statement of profit or loss"
    if "CHANGES IN EQUITY" in t or "EQUITY STATEMENT" in t or re.search(r"CHANGES IN \w+'? EQUITY", t):
        return scope, "Statement of changes in equity"
    if "CASH FLOW" in t:
        return scope, "Statement of cash flows"
    return None


MONTHS_RE = r"(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?"


def merge_spilled_pages(pages_words, widths, ocr_pages):
    """A spreadsheet printed too wide puts the comparative column on later pages: those pages hold only figures
    (and the repeated title), on the same rows as a main page. Printing runs 'down, then over', so a run of m
    spilled pages belongs to the m main pages before it. Each is joined onto its main page, to the right.
    Returns {main page: (spilled page, x offset, first joined x)}."""
    def figures_only(p):
        ws = pages_words[p]
        if p in ocr_pages or not ws:
            return False
        inside = [w for w in ws if w["x0"] >= 0 and w["x1"] <= widths[p] + 1]
        words = [w for w in inside if not re.fullmatch(r"(note|gbp|£?'?000|£000|" + MONTHS_RE + r"|\d{1,2}|"
                                                      r"(19|20)\d{2})", w["text"].strip(",").lower())]
        return len([w for w in words if is_value_token(w["text"])]) >= 3 and \
            not any(has_letters(w["text"]) for w in words)

    def aligned(main, sp):
        tops = {round(v["top"]) for v in pages_words[main]}
        figs = [w for w in pages_words[sp] if w["x0"] >= 0 and is_value_token(w["text"])]
        return figs and sum(1 for w in figs if any(abs(round(w["top"]) - t) <= 1 for t in tops)) >= 0.7 * len(figs)

    flags = [figures_only(p) for p in range(len(pages_words))]
    spill, p = {}, 0
    while p < len(pages_words):
        if not flags[p]:
            p += 1
            continue
        q = p
        while q < len(pages_words) and flags[q]:
            q += 1
        m = q - p                                   # spilled pages p..q-1
        for i in range(m):
            sp = p + i
            main = next((mp for mp in (p - m + i, sp - 1) if mp >= 0 and not flags[mp] and mp not in spill
                         and aligned(mp, sp)), None)
            if main is None:
                continue
            ws, prev = pages_words[sp], pages_words[main]
            banner = {round(w["top"]) for w in ws if w["x0"] < 0}      # the repeated title, cut at the edge
            inside = [w for w in ws if w["x0"] >= 0 and w["x1"] <= widths[sp] + 1 and round(w["top"]) not in banner]
            offset = None
            for w in ws:                            # a title word repeated on both pages at the same height
                if w["x0"] < 0:
                    twin = [v for v in prev if v["text"] == w["text"] and abs(v["top"] - w["top"]) < 1]
                    if twin:
                        offset = twin[0]["x0"] - w["x0"]
                        break
            if offset is None:
                offset = max(v["x1"] for v in prev) + 12 - min(w["x0"] for w in inside)
            moved = [dict(w, x0=w["x0"] + offset, x1=w["x1"] + offset) for w in inside]
            pages_words[main] = prev + moved
            pages_words[sp] = []
            spill[main] = (sp, offset, min(w["x0"] for w in moved))
        p = q
    return spill


def unspill(results, spill):
    """Marks on a joined column go back to the page they came from."""
    for r in results:
        if r.box and r.page in spill:
            p2, offset, split = spill[r.page]
            if r.box[0] >= split - 0.5:
                r.page = p2
                r.box = (r.box[0] - offset, r.box[1], r.box[2] - offset, r.box[3])


def join_split_numbers(ws):
    """'2 ,060,564' / '3 ,093,972': a figure broken by a stray space after its first digits. Join a short digit
    group to a following ',ddd' group on the same line when they almost touch."""
    ws = sorted(ws, key=lambda w: (round(w["top"]), w["x0"]))
    out = []
    for w in ws:
        p = out[-1] if out else None
        if (p and re.fullmatch(r"\(?\d{1,3}", p["text"]) and re.fullmatch(r",\d{3}(,\d{3})*(\.\d+)?\)?", w["text"])
                and abs(p["top"] - w["top"]) < 2 and 0 <= w["x0"] - p["x1"] < 4):
            out[-1] = dict(p, text=p["text"] + w["text"], x1=w["x1"], bottom=max(p["bottom"], w["bottom"]))
        else:
            out.append(w)
    return out


def read_pdf(path, skip=None):
    pages_words, ocr_pages, unreadable, ocr_stats = [], set(), set(), {}
    with pdfplumber.open(path) as pdf:
        heights = [float(p.height) for p in pdf.pages]
        doc = pdfium.PdfDocument(path) if HAVE_OCR else None
        read_pdf.legend_pages = set()
        read_pdf.page_scale = {}
        read_pdf.page_rotation = {}
        skip = set(skip or ())
        for pno, p in enumerate(pdf.pages):
            _progress("read", pno + 1, len(pdf.pages))
            if pno in skip:
                pages_words.append([])                    # left out by the user: no checks, no marks
                continue
            no_text = doc is not None and text_layer_chars(doc, pno) == 0
            ws = [] if no_text else [w for w in without_overlapping_spaces(p).extract_words(extra_attrs=["fontname", "size"])
                                     if w.get("upright", True) and w.get("size", 9) > 5.2]
            if "tie-out - legend and summary" in " ".join(w["text"] for w in ws[:12]) or read_pdf.legend_pages:
                read_pdf.legend_pages.add(pno)            # a legend page from an earlier run - ignore it
                pages_words.append([])
                continue
            for w in ws:
                w["text"] = clean_token(w["text"])
            ws = join_split_numbers([w for w in ws if w["text"]])
            f = 595.0 / float(p.width) if float(p.width) > 1500 else 1.0   # a scan saved at 1 pt per pixel
            read_pdf.page_scale[pno] = f
            if no_text or doc is not None and needs_ocr(p, ws):    # no text layer: a scan, or text drawn as shapes
                ws = align_labels(ocr_page(doc, pno, f, stats_out=ocr_stats))
                ocr_pages.add(pno)
                if not ocr_readable(ws, ocr_stats.get(pno, {}).get("ink", 1.0)):
                    unreadable.add(pno)                # ink on the page, but OCR could not make words of it
                    ws = []
                    pages_words.append(ws)
                    continue
            elif f != 1.0:
                ws = [dict(w, x0=w["x0"] * f, x1=w["x1"] * f, top=w["top"] * f, bottom=w["bottom"] * f) for w in ws]
            pages_words.append(ws)
        widths = [float(p.width) * read_pdf.page_scale.get(i, 1.0) for i, p in enumerate(pdf.pages)]
    read_pdf.spill = merge_spilled_pages(pages_words, widths, ocr_pages)
    read_pdf.ocr_pages = ocr_pages
    read_pdf.ocr_stats = ocr_stats
    read_pdf.unreadable = unreadable
    read_pdf.page_words = pages_words
    read_pdf.page_ctx = {}
    # reports without a "Notes to the financial statements" heading: statements and notes are numbered sections
    all_text = " ".join(w["text"] for ws in pages_words for w in ws).upper()
    sections = "NOTES TO THE" not in all_text
    read_pdf.section_mode = sections
    lines, scope, statement, note_no = [], "Company", None, None
    for pno, page_words in enumerate(pages_words):
      # the title runs across the page, over both halves of a side-by-side statement: find it first
      for ws in group_rows(page_words)[:8]:
          head = " ".join(w["text"] for w in ws)
          t = title_of(head) or (title_of(head, loose=True) if not re.search(r"\d\s*(onwards)?$", head)
                                 and len(ws) <= 12 else None)
          if t and ws[0]["top"] < 260:
              if t != (scope, statement):
                  scope, statement = t
                  note_no = None
              break
      for words in split_panels(page_words):
        rows = group_rows(words)
        cols = page_columns(rows)
        edge = page_columns.edge
        for ws in rows[:8]:
            # a heading in capitals, or in normal case when it is a line on its own (not a contents entry)
            head = " ".join(w["text"] for w in ws)
            t = title_of(head) or (title_of(head, loose=True) if not re.search(r"\d\s*(onwards)?$", head)
                                   and len(ws) <= 12 else None)
            if t and ws[0]["top"] < 260:            # below a logo / letterhead on scanned filings
                if t != (scope, statement):
                    scope, statement = t
                    note_no = None
                break
        for ws in rows:
            text = " ".join(w["text"] for w in ws)
            if sections:
                t = title_of(text, loose=True)
                if t:
                    scope, statement = t
                    if "CONSOLIDATED" not in text.upper() and "GROUP" not in text.upper():
                        scope = "Company"
                    note_no = None
                    continue
                m = re.match(r"^(\d{1,2})\.\s+[A-Z][A-Za-z ,'&()/\-]+$", text)
                if m and len(text) < 90 and not any(is_value_token(w["text"]) and len(w["text"]) >= 3 for w in ws):
                    statement, note_no = "Notes", int(m.group(1))
            if statement not in (None, "Notes") and re.match(r"^note\s+\d{1,2}\s*[:–—.\-]\s*[A-Z]", text, re.I):
                statement, note_no = "Notes", None   # notes start with "Note 3: ..." and no "Notes to the" heading
            if title_of(text) or statement is None:
                continue
            if (len(ws) == 1 and ws[0]["text"].isdigit() and len(ws[0]["text"]) <= 3) or \
                    ws[0]["top"] > heights[pno] - 45 or ws[-1]["bottom"] < 45:
                continue  # page numbers, headers and footers
            if any(k in text for k in ("Chairman", "Chief Executive", "annexed notes", "Half Yearly",
                                        "NOT FOR EXTERNAL USE")):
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
                ex = w[edge]
                near = min(cols, key=lambda c: abs(c - ex)) if cols else None
                aligned = near is not None and abs(near - ex) <= (12 if t == "-" else 5)
                if is_value_token(t) and aligned and round(near, 1) not in ln.values:
                    ln.values[round(near, 1)] = parse_num(t)
                    ln.boxes[round(near, 1)] = (w["x0"], w["top"], w["x1"], w["bottom"])
                elif (statement == "Statement of changes in equity" and is_value_token(t) and "," in t
                      and round(w["x1"], 1) not in ln.values):
                    ln.values[round(w["x1"], 1)] = parse_num(t)      # a sparse column (few figures in it)
                    ln.boxes[round(w["x1"], 1)] = (w["x0"], w["top"], w["x1"], w["bottom"])
                elif NOTEREF_RE.match(t) and ln.note_ref is None and label_words and w["x0"] > 150:
                    ln.note_ref = t
                    ln.note_ref_box = (w["x0"], w["top"], w["x1"], w["bottom"])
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
            if (not ln.values and ln.label and YEAR_RE.match(ln.label.split(" ")[-1])
                    and not NOTE_HEAD_RE.match(ln.label) and not re.match(r"^note\s+\d", text, re.I)
                    and not (statement == "Notes" and re.search(r"(000|£|\$|€)", ln.label))):
                continue  # header rows such as "June 30, 2026"
            if statement == "Notes":
                mh = re.match(r"^note\s+(\d{1,2})\s*[–—:.\-]?\s+[A-Z]", text, re.I)
                if mh and all(1900 <= abs(v) <= 2100 for v in ln.values.values()) and len(text) < 100:
                    text = re.sub(r"\s+((\d{1,2}\s+)?[A-Z][a-z]{2,8}\.?\s+)?(\d{1,2},?\s+)?(19|20)\d{2}\b.*$", "", text)
                    ln.values, ln.boxes = {}, {}
                    note_no = int(mh.group(1))      # "Note 7 – Property, plant and equipment"
                    ln.new_section = True
                    ln.label = f"{note_no}. " + re.sub(r"^note\s+\d{1,2}\s*[–—:.\-]?\s+", "", text, flags=re.I)
                elif (NOTE_HEAD_RE.match(ln.label) or re.match(r"^\d{1,2}[.,]$", ln.label)) and not ln.values:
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
    table, last_note, years = "", None, False
    hdr, hdr_page, months_seen = None, None, []
    for ln in lines:                                   # note tables: "PPE movement (£'000)", "Lease liabilities (Rs)"
        if ln.statement != "Notes":
            continue
        # column headers above a table: "Un-audited Audited" / "June 30, December 31," / "2026 2025"
        if ln.page != hdr_page:
            hdr, hdr_page, months_seen = None, ln.page, []
        if not ln.values and len(ln.label) < 60:
            ms = [MONTHS[t.lower().strip(".,")] for t in ln.label.split() if t.lower().strip(".,") in MONTHS]
            ys = [int(t) for t in ln.label.split() if YEAR_RE.match(t)]
            if ms and not ys:
                months_seen = ms
            if len(ys) >= 2 and ys[0] > ys[1] and len(ln.label.split()) <= 8:
                mon = (months_seen or ms)[1] if len(months_seen or ms) >= 2 else None
                hdr = (ys[1], mon)
        ln.cmp = (hdr[1], hdr[0]) if hdr else None
        if ln.note_no != last_note:
            table, last_note = "", ln.note_no
        if not ln.values and re.search(r"(000|rupees|£|\$|€)", ln.label, re.I) and len(ln.label) < 90:
            years = len([t for t in ln.label.split() if YEAR_RE.match(t)]) >= 2
            if not years:
                hdr = None                    # a new table whose columns are not years (e.g. maturities)
                ln.cmp = None
            table = re.sub(r"\(?[£$€]?\s*'?‘?’?000\)?|\(?rupees[^)]*\)?|\(?in thousands?\)?|\b(19|20)\d{2}\b", "",
                           ln.label, flags=re.I)
            table = re.sub(r"\s+", " ", table).strip(" ()")
        ln.table = table
        ln.table_years = (bool(table) and years if table else False) or bool(hdr)
    for ln in lines:                                   # which statement each page belongs to
        read_pdf.page_ctx.setdefault(ln.page, (ln.scope, ln.statement))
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
                sec.entries.append([-v if less and v > 0 else v, False, (ln, key)])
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
                sec.entries.append([v, True, None])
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
                if check == "Note casting" and ln.label and not lab.startswith(("total", "closing", "balance at")):
                    sec.entries.append([v, False, (ln, key)])  # a labelled line in a note: treat as an item
                    continue
                best = min(cands, key=lambda c: abs(c[1] - v))
                near = abs(best[1] - v) <= 0.1 * max(abs(v), 1)
                labelled_note_total = (check == "Note casting" and ln.label and lab.startswith("total")
                                       and not near)
                results.append(Result(check, where, item, col_name(key), v, best[1],
                                      None if labelled_note_total else False, ln.page, ln.boxes[key],
                                      "Labelled 'total' does not agree to the lines above - may not be a total, check"
                                      if labelled_note_total else "Total does not agree to the figures above it"))
                match, sign = best, 1          # carry the shown figure forward in the closest structure
            else:
                results.append(Result(check, where, item, col_name(key), v, v, True, ln.page, ln.boxes[key]))
                # every figure inside a total that casts is footed
                kind0, start0 = match[0], match[2]
                inside = sec.entries if kind0 in ("running", "section") or kind0.startswith("sections") \
                    else sec.entries[start0:]
                for e in inside:
                    if not e[1] and e[2] is not None:
                        fl, fk = e[2]
                        results.append(Result("Footed", where, fl.label or "(figure)", col_name(fk), fl.values[fk],
                                              fl.values[fk], True, fl.page, fl.boxes[fk]))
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
            sec.entries.append([newv, True, None])
            sec.last_total, sec.last_total_idx = newv, len(sec.entries) - 1


def col_name(key):
    return f"Column {key + 1}"


# ------------------------------------------------------------------ other checks

# statements printed without brackets ("Cost of sales  8,460"): the caption says whether a figure is deducted
PL_OUT_RE = re.compile(
    r"^(less:?\s*)?(cost of (sales|revenue|goods sold)|distribution|selling|marketing|administrative|"
    r"other (operating )?expenses|operating expenses|finance (costs?|expenses?)|interest (expense|payable)|"
    r"(income )?tax(ation)?( expense| charge)?$|income tax expense|impairment|research and development)", re.I)
CF_OUT_RE = re.compile(
    r"^(less:?\s*)?(gain on|profit on (disposal|sale)|finance income|interest (income|received on)|"
    r"increase in (inventor|stocks?|trade and other receivables|(trade )?receivables|prepayments|"
    r"other receivables|contract assets)|decrease in (trade and other payables|(trade )?payables|provisions|"
    r"contract liabilities)|(income )?tax(es)? paid|interest paid|purchases? of|acquisition of|"
    r"payments? (for|to)|repayments? of|dividends? paid|principal (elements|portion)|net cash (used|outflow)|"
    r"net decrease in cash)", re.I)


def drop_memo_lines(lines):
    """'Authorised share capital - 250,000,000 ordinary shares of Rs 10 each  2,500,000' is a memo line on the
    balance sheet, not part of equity: keep it out of every total (it gets no tick)."""
    memo = False
    for l in lines:
        if l.statement != "Statement of financial position":
            memo = False
            continue
        lab = l.label.lower()
        if re.search(r"authori[sz]ed (share )?capital", lab):
            memo = True
        elif re.search(r"issued|paid[- ]up|reserves|total|liabilities|assets", lab):
            memo = False
        if memo and l.values:
            l.values, l.boxes = {}, {}


def mark_caps_style(lines):
    """Some statements print every caption in capitals ("REVENUE", "COST OF SALES"). There capitals say nothing
    about totals: flag those statements so only 'total'-type words and blank captions count as totals."""
    for key, bl in blocks_by([l for l in lines if l.statement != "Notes" and l.values and l.label.strip()],
                             lambda l: (l.scope, l.statement, l.page)).items():
        caps = [l for l in bl if re.sub(r"[^A-Za-z]", "", l.label).isupper()]
        if len(bl) >= 5 and len(caps) >= 0.6 * len(bl):
            for l in lines:
                if (l.scope, l.statement, l.page) == key:
                    l.caps_style = True


def apply_unsigned_signs(lines):
    """P&L, comprehensive income and cash flow blocks without a single bracketed figure are 'unsigned':
    deductions are shown as positive numbers. Give those lines a negative sign so totals can be cast."""
    flows = ("Statement of profit or loss", "Statement of comprehensive income", "Statement of cash flows")
    for (scope, st), bl in blocks_by([l for l in lines if l.statement in flows],
                                     lambda l: (l.scope, l.statement)).items():
        if any(v < 0 for l in bl for v in l.values.values()):
            continue
        for l in bl:
            lab = l.label.strip()
            rx = CF_OUT_RE if st == "Statement of cash flows" else PL_OUT_RE
            if l.values and rx.match(lab) and not re.match(r"^(net cash (from|generated)|net increase)", lab, re.I):
                l.values = {k: -v for k, v in l.values.items()}
                l.signed = True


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
        na = next((l for l in bs if l.label.lower().startswith("net assets")), None)
        if na and not tel:                             # "Net assets" followed by the equity lines
            after = bs[bs.index(na) + 1:]
            eq_total = next((l for l in after if l.label.lower().startswith("total equity")), None)
            for k, v in na.values.items():
                parts = [l for l in after if k in l.values and l is not eq_total]
                if eq_total and k in eq_total.values:
                    shown, box, pg = eq_total.values[k], eq_total.boxes[k], eq_total.page
                elif parts:
                    shown, box, pg = sum(l.values[k] for l in parts), na.boxes[k], na.page
                else:
                    continue
                ok = abs(shown - v) <= TOL
                results.append(Result("Balance", f"{scope} - financial position", "Net assets vs total equity",
                                      col_name(k), shown, v, ok, pg, box,
                                      "" if ok else "Equity does not agree to net assets"))
                if ok:
                    for l in parts:
                        results.append(Result("Footed", f"{scope} - financial position", l.label, col_name(k),
                                              l.values[k], l.values[k], True, l.page, l.boxes[k]))
            continue
        if not ta or not tel:
            continue
        for k in ta.values:
            if k in tel.values:
                ok = abs(ta.values[k] - tel.values[k]) <= TOL
                results.append(Result("Balance", f"{scope} - financial position",
                                      "Total assets vs total equity and liabilities", col_name(k),
                                      tel.values[k], ta.values[k], ok, tel.page, tel.boxes[k],
                                      "" if ok else "Statement of financial position does not balance"))


def soce_subtotal_columns(rows, keys):
    """Columns of an equity statement that are sub-totals of the columns just before them (capital reserves
    total, total reserves, equity attributable to owners): {column: [the columns it adds up]}. A column counts
    when it equals that sum on every row with figures in it (at least two such rows)."""
    subs = {}
    for j in range(2, len(keys) - 1):
        for st in range(j - 2, -1, -1):
            run = [k for k in keys[st:j] if k not in subs]
            if len(run) < 2:
                continue
            used = [r for r in rows if any(r.values.get(k) for k in keys[st:j + 1])]
            if len(used) >= 2 and all(abs(sum(r.values.get(k, 0) for k in run) - r.values.get(keys[j], 0)) <= TOL
                                      for r in used):
                subs[keys[j]] = run
                break
    return subs


def cross_cast_soce(lines, results):
    """Each row: the last column is the total of the columns before it. Sub-total columns (capital reserves,
    total reserves, equity attributable to owners) are checked too and not counted twice."""
    soce = [l for l in lines if l.statement == "Statement of changes in equity" and len(l.values) >= 3]
    for (scope, page), rows in blocks_by(soce, lambda l: (l.scope, l.page)).items():
        keys = sorted({k for r in rows for k in r.values})
        subs = soce_subtotal_columns(rows, keys)
        for ln in rows:
            where = f"{ln.scope} - changes in equity"
            item = ln.label or "(subtotal)"
            rk = sorted(ln.values)
            total_k = rk[-1]
            for sk, run in subs.items():
                if sk in ln.values and sk != total_k:
                    exp = sum(ln.values.get(k, 0) for k in run)
                    ok = abs(exp - ln.values[sk]) <= TOL
                    results.append(Result("Cross-cast", where, item, "Sub-total column", ln.values[sk], exp, ok,
                                          ln.page, ln.boxes[sk], "" if ok else "Sub-total column does not add up"))
            base = [k for k in rk[:-1] if k not in subs]
            expected = sum(ln.values[k] for k in base)
            ok = abs(expected - ln.values[total_k]) <= TOL
            results.append(Result("Cross-cast", where, item, "Total column", ln.values[total_k], expected, ok,
                                  ln.page, ln.boxes[total_k], "" if ok else "Row total does not equal the sum of the columns"))


# ------------------------------------------------------------------ statement of changes in equity
BAL_RE = re.compile(r"^(balance|as at|at (\d{1,2}(st|nd|rd|th)? )?[a-z]+ \d|at \d|closing balance|opening balance)|"
                    r"\bat (the )?(beginning|start|end) of (the )?(year|period)|\b(brought|carried) forward$|"
                    r"^(opening|closing)\b", re.I)
OPEN_RE = re.compile(r"\b(beginning|start) of (the )?(year|period)|brought forward|^opening\b", re.I)
PROFIT_RE = re.compile(r"^(net )?(profit|loss|\(loss\)|profit\s*/\s*\(loss\))(\s*/\s*\(?loss\)?)?"
                       r"( after (income )?tax(ation)?)?( for the (year|period))?\s*$", re.I)
OCI_RE = re.compile(r"^other comprehensive (income|loss|\(loss\))", re.I)
TCI_RE = re.compile(r"^total comprehensive (income|loss|\(loss\))", re.I)


def current_cols(ln):
    """Keys of the current and comparative period: a P&L with quarter and cumulative columns (four figures)
    compares on the cumulative pair - first or last, whichever the statement uses (cum_first)."""
    keys = sorted(ln.values)
    if len(keys) == 4:
        return (keys[0], keys[1]) if getattr(ln, "cum_first", False) else (keys[2], keys[3])
    return (keys[0], keys[1] if len(keys) > 1 else None)


def mark_cumulative_columns(lines):
    """Quarter + cumulative P&Ls put the cumulative (six/nine months) pair first or last. The cumulative figures
    are the larger ones on most lines: vote per statement and flag the lines (ln.cum_first)."""
    four = [l for l in lines if len(l.values) == 4 and l.statement != "Notes"]
    for key, bl in blocks_by(four, lambda l: (l.scope, l.statement)).items():
        votes = 0
        for l in bl:
            v = [abs(l.values[k]) for k in sorted(l.values)]
            votes += v[0] + v[1] - v[2] - v[3]          # weighted: small OCI items must not outvote the totals
        for l in bl:
            l.cum_first = votes > 0


def vec_sum(rows, keys):
    return {k: sum(r.values.get(k, 0) for r in rows) for k in keys}


def vertical_equity(lines, scope, soce, results):
    """An equity statement laid out like the other statements, with a column per year:
    'Retained earnings at beginning of year / Profit for the year / Dividends paid / at end of year'.
    Each column rolls forward; profit agrees to the P&L; the closing balance agrees to the financial position
    and this year's opening to last year's closing. Returns False when the layout is columnar instead."""
    if max(len(r.values) for r in soce) > 2 or not any(OPEN_RE.search(r.label) for r in soce):
        return False
    ocr = read_pdf.ocr_pages
    where = f"{scope} - changes in equity"
    keys = sorted({k for r in soce for k in r.values})
    bal = [i for i, r in enumerate(soce) if BAL_RE.search(r.label.strip())]

    def add(row, k, expected, ok, msg, check="Equity statement"):
        results.append(Result(check, where, row.label or "(subtotal)", col_name(k), row.values.get(k, 0), expected,
                              ok if (ok or row.page not in ocr) else None, row.page, row.boxes.get(k), msg))

    pl = sorted([l for l in lines if l.scope == scope and l.values and PROFIT_RE.match(l.label.strip())
                 and l.statement in ("Statement of profit or loss", "Statement of comprehensive income")],
                key=lambda l: l.statement != "Statement of profit or loss")
    fp = [l for l in lines if l.scope == scope and l.statement == "Statement of financial position" and l.values]
    fpk = sorted({k for l in fp for k in l.values})
    for a, b in zip(bal, bal[1:]):
        if b - a < 2 or not OPEN_RE.search(soce[a].label):
            continue
        moves, run = [], []
        for r in soce[a + 1:b]:                    # movements; a subtotal of the rows above is not counted twice
            blank = not re.search(r"[A-Za-z]", r.label) or r.label.lower().startswith("total")
            if run and (blank or (len(run) > 1 and all(abs(r.values.get(k, 0) - sum(x.values.get(k, 0) for x in run))
                                                       <= TOL for k in keys))):
                run = []
                continue
            moves.append(r)
            run.append(r)
        for k in keys:
            if k not in soce[b].values:
                continue
            exp = soce[a].values.get(k, 0) + sum(r.values.get(k, 0) for r in moves)
            ok = abs(exp - soce[b].values[k]) <= TOL
            add(soce[b], k, exp, ok, "" if ok else "Closing balance is not opening balance plus the movements",
                check="Casting")
        for i, k in enumerate(keys[:2]):
            # profit for the year agrees to the P&L (same column)
            for r in [r for r in moves if PROFIT_RE.match(r.label.strip()) and k in r.values][:1]:
                if pl:
                    pk = current_cols(pl[0])[i]
                    if pk is not None and pk in pl[0].values:
                        exp = pl[0].values[pk]
                        ok = abs(r.values[k] - exp) <= TOL
                        add(r, k, exp, ok, f"Agrees to {pl[0].label} ({short(pl[0].statement)})" if ok else
                            f"Does not agree to the statement of profit or loss ({pl[0].label})")
            # closing balance agrees to the financial position, same column
            if i < len(fpk) and k in soce[b].values:
                v = soce[b].values[k]
                same = [l for l in fp if fpk[i] in l.values and abs(l.values[fpk[i]] - v) <= TOL]
                cap = [l for l in fp if fpk[i] in l.values and stem_words(l.label) & stem_words(soce[b].label)]
                if same:
                    add(soce[b], k, v, True, f"Agrees to the financial position ({same[0].label})")
                elif cap:
                    add(soce[b], k, cap[0].values[fpk[i]], False,
                        f"Does not agree to {cap[0].label} on the financial position")
                else:
                    add(soce[b], k, None, None, "Closing balance not found on the financial position - tie manually")
        # this year's opening = last year's closing (the comparative column)
        if len(keys) == 2 and keys[0] in soce[a].values and keys[1] in soce[b].values:
            v, exp = soce[a].values[keys[0]], soce[b].values[keys[1]]
            ok = abs(v - exp) <= TOL
            add(soce[a], keys[0], exp, ok, "Agrees to last year's closing balance" if ok else
                "Opening balance does not agree to last year's closing balance")
    return True


def equity_ties(lines, results):
    """Equity statement: profit and OCI agree to the P&L / comprehensive income, each column rolls forward from
    opening to closing, closing (and opening) balances agree to the financial position, dividends and share
    issues agree to a supporting figure."""
    ocr = read_pdf.ocr_pages
    for scope in sorted({l.scope for l in lines}):
        soce = [l for l in lines if l.scope == scope and l.statement == "Statement of changes in equity" and l.values]
        if not soce:
            continue
        where = f"{scope} - changes in equity"
        if vertical_equity(lines, scope, soce, results):
            continue
        keys = sorted({k for r in soce for k in r.values})
        total_k = keys[-1]
        bal = [i for i, r in enumerate(soce) if BAL_RE.match(r.label.strip())]
        blocks = [(a, b) for a, b in zip(bal, bal[1:]) if b - a > 1]

        def add(row, k, expected, ok, msg, check="Equity statement", item=None):
            results.append(Result(check, where, item or row.label or "(subtotal)", col_name(k), row.values.get(k, 0),
                                  expected, ok if (ok or row.page not in ocr) else None, row.page,
                                  row.boxes.get(k), msg))

        # 1. each column rolls forward: opening + movements = closing (subtotal rows are not counted twice)
        for a, b in blocks:
            moves, run = [], []
            for r in soce[a + 1:b]:
                blank = not re.search(r"[A-Za-z]", r.label) or r.label.lower().startswith("total")
                if run and (blank or (len(run) > 1 and all(abs(r.values.get(k, 0) - vec_sum(run, [k])[k]) <= TOL
                                                           for k in keys))):
                    run = []
                    continue
                moves.append(r)
                run.append(r)
            exps = {k: soce[a].values.get(k, 0) + sum(r.values.get(k, 0) for r in moves)
                    for k in keys if k in soce[b].values}
            diff = {k: soce[b].values[k] - e for k, e in exps.items()}
            shifted = set()
            ks = sorted(diff)
            for k1, k2 in zip(ks, ks[1:]):              # +x in one column, -x in the next: a figure read one
                if abs(diff[k1]) > TOL and abs(diff[k1] + diff[k2]) <= TOL:     # column off, not an error
                    shifted |= {k1, k2}
            for k, exp in exps.items():
                ok = abs(diff[k]) <= TOL
                if not ok and k in shifted:
                    add(soce[b], k, exp, None, "A figure above seems to sit one column off (the next column "
                        "differs by the same amount) - check the columns", check="Casting")
                else:
                    add(soce[b], k, exp, ok, "" if ok else "Closing balance is not opening balance plus the movements",
                        check="Casting")

        # 2. profit and other comprehensive income agree to the P&L and the statement of comprehensive income
        pl = [l for l in lines if l.scope == scope and l.values and PROFIT_RE.match(l.label.strip())
              and l.statement in ("Statement of profit or loss", "Statement of comprehensive income")]
        pl = sorted(pl, key=lambda l: l.statement != "Statement of profit or loss")
        oci = [l for l in lines if l.scope == scope and l.values and l.statement == "Statement of comprehensive income"
               and OCI_RE.match(l.label.strip()) and "net" in l.label.lower()]
        tci = [l for l in lines if l.scope == scope and l.values and TCI_RE.match(l.label.strip())
               and l.statement in ("Statement of comprehensive income", "Statement of profit or loss")]
        # current period = last block; comparative = the block that closes a year earlier (an interim equity
        # statement may also show the months between, e.g. January-June 2025 in a December half-year)
        def close_date(i):
            ds = find_dates(soce[i].label)
            return ds[0][0] if ds else None
        periods = blocks[-1:]
        if len(blocks) >= 2:
            cd = close_date(blocks[-1][1])
            comp = [blk for blk in blocks[:-1] if cd and close_date(blk[1]) and
                    (close_date(blk[1]).year, close_date(blk[1]).month, close_date(blk[1]).day) ==
                    (cd.year - 1, cd.month, cd.day)]
            periods.append(comp[-1] if comp else blocks[-2])
        for pos, (a, b) in enumerate(periods):                     # pos 0 = current period, 1 = comparative
            rows = soce[a + 1:b]
            for rx, src, name in ((PROFIT_RE, pl, "profit or loss"), (OCI_RE, oci, "comprehensive income"),
                                  (TCI_RE, tci, "comprehensive income")):
                for r in [r for r in rows if rx.match(r.label.strip()) and total_k in r.values][:1]:
                    if not src:
                        continue
                    k = current_cols(src[0])[pos]
                    if k is None or k not in src[0].values:
                        continue
                    exp = src[0].values[k]
                    ok = abs(r.values[total_k] - exp) <= TOL
                    add(r, total_k, exp, ok, f"Agrees to {src[0].label} ({short(src[0].statement)})" if ok else
                        f"Does not agree to the statement of {name} ({src[0].label})")
            # no "other comprehensive income - net" line: the OCI is total comprehensive income less profit
            if not oci and tci and pl:
                for r in [r for r in rows if OCI_RE.match(r.label.strip()) and total_k in r.values][:1]:
                    kt, kp = current_cols(tci[0])[pos], current_cols(pl[0])[pos]
                    if kt in tci[0].values and kp in pl[0].values:
                        exp = tci[0].values[kt] - pl[0].values[kp]
                        ok = abs(r.values[total_k] - exp) <= TOL
                        add(r, total_k, exp, ok, "Agrees to comprehensive income less profit" if ok else
                            "Does not agree to total comprehensive income less profit")

        # 3. closing and opening balances agree to the equity lines on the financial position
        fp = [l for l in lines if l.scope == scope and l.statement == "Statement of financial position" and l.values]
        if fp and blocks:
            fpk = sorted({k for l in fp for k in l.values})
            a, b = blocks[-1]
            for row, pos in ((soce[b], 0), (soce[a], 1)):
                if pos >= len(fpk):
                    continue
                have = {l.values[fpk[pos]] for l in fp if fpk[pos] in l.values}
                found = lambda v: any(abs(v - h) <= TOL for h in have)
                cols = [k for k in keys if row.values.get(k)]
                total_ok = total_k in row.values and found(row.values[total_k])
                side = "closing" if pos == 0 else "opening"
                for i, k in enumerate(cols):
                    v = row.values[k]
                    if k == total_k:
                        add(row, k, None, total_ok, "Agrees to the financial position" if total_ok else
                            f"Total equity ({side}) not found on the financial position")
                        continue
                    ok = found(v) or any(found(sum(row.values.get(c, 0) for c in cols[i0:i1]))
                                         for i0 in range(len(cols)) for i1 in range(i0 + 2, len(cols))
                                         if cols[i0] <= k < cols[min(i1, len(cols) - 1)] and total_k not in cols[i0:i1])
                    add(row, k, None, True if ok else (None if total_ok else False),
                        "Agrees to the financial position" if ok else
                        ("Shown combined on the financial position - tie manually" if total_ok else
                                       f"Not found on the financial position ({side} balance)"))

        # 4. dividends and share issues agree to a supporting figure in the notes or cash flow
        support = [l for l in lines if l.scope == scope and l.values and l.statement != "Statement of changes in equity"]
        for r in soce:
            lab = r.label.lower()
            kind = "dividend" if "dividend" in lab else ("share" if re.search(r"issu|bonus|right", lab) else None)
            if not kind or total_k not in r.values or not r.values[total_k]:
                continue
            v = abs(r.values[total_k])
            hit = [l for l in support if kind in l.label.lower() and any(abs(abs(x) - v) <= TOL
                                                                        for x in l.values.values())]
            if hit:
                add(r, total_k, None, True, f"Agrees to {short(hit[0].statement) if hit[0].statement != 'Notes' else 'note ' + str(hit[0].note_no)}")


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
        # the note may cover fewer periods than the face (e.g. six-month note, P&L with quarter columns):
        # then columns the note does not cover are skipped, as long as at least one column ties
        narrow = bool(note_lines) and len(ln.values) > max(len(nl.values) for nl in note_lines)
        tied = {k for k, v in ln.values.items() if note_lines and
                any(abs(abs(x) - abs(v)) <= TOL for nl in note_lines for x in nl.values.values())}
        for k, v in ln.values.items():
            if narrow and tied and k not in tied:
                continue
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

        # SFP line vs the note's closing balance, column by column: only for a two-column SFP line and a
        # two-column note printed current year first (the note's opening figure for column 1 agrees to the
        # face figure for column 2), with exactly one closing row. Exceptions only; the tie above stays.
        if ln.statement != "Statement of financial position" or len(ln.values) != 2 or not note_lines:
            continue
        note_cols = sorted({k for nl in note_lines for k in nl.values})
        if len(note_cols) != len(ln.values):
            continue
        opening = next((nl for nl in note_lines
                        if nl.label.strip().lower().startswith("opening") and note_cols[0] in nl.values), None)
        closing = [nl for nl in note_lines if nl.values and
                   (nl.is_total or nl.label.strip().lower().startswith(("closing", "balance as at")))]
        face_cols = sorted(ln.values)
        if (opening is None or len(closing) != 1 or
                abs(abs(opening.values[note_cols[0]]) - abs(ln.values[face_cols[1]])) > TOL):
            continue
        for fc, nc in zip(face_cols, note_cols):
            if nc in closing[0].values and abs(abs(closing[0].values[nc]) - abs(ln.values[fc])) > TOL:
                results.append(Result("Note tie", f"{ln.scope} - Note {n}", f"{closing[0].label} (Note {n})",
                                      col_name(fc), closing[0].values[nc], ln.values[fc], False,
                                      closing[0].page, closing[0].boxes.get(nc),
                                      f"Closing balance does not agree to the financial position ({ln.label})"))


def norm(label):
    return re.sub(r"[^a-z ]", "", label.lower()).strip()


def prior_year(lines, prior_lines, results, same_period=True, prior_date=None):
    """Comparatives (second column) agree to last year's current-year column. Statements are matched by
    caption; note tables by note title, table title, caption and position. When one file is interim and the
    other annual, only balance sheet figures share a date, so flows (P&L, cash flow) are not compared."""
    def keyed(ls):
        out, seen = {}, {}
        titles = note_index(ls)[2]
        for l in ls:
            if not l.label or not l.values or l.statement in (None, "Statement of changes in equity"):
                continue
            if l.statement == "Notes":
                base = ("Notes", norm(titles.get((l.scope, l.note_no), "")), norm(l.table), norm(l.label))
            else:
                base = (l.statement, norm(l.label))
            k = (l.scope,) + base
            seen[k] = seen.get(k, 0) + 1
            out.setdefault(k + (seen[k],), l)
        return out

    prior = keyed(prior_lines)
    for k, ln in keyed(lines).items():
        if len(ln.values) != 2 or (ln.statement == "Notes" and not ln.table_years):
            continue
        if not same_period and ln.statement != "Statement of financial position" and not (
                ln.statement == "Notes" and ln.cmp and prior_date and ln.cmp == (prior_date.month, prior_date.year)):
            continue                 # interim vs annual: only balances at the annual date can be compared
        k_py = sorted(ln.values)[1]
        v = ln.values[k_py]
        where = f"{ln.scope} - " + (f"Note {ln.note_no}" if ln.statement == "Notes" else short(ln.statement))
        p = prior.get(k)
        if p is None or not p.values:
            if ln.statement != "Notes":
                results.append(Result("Prior year", where, ln.label, "Comparative", v, None, None, ln.page,
                                      ln.boxes[k_py], "Line not found in prior-year statements - check manually"))
            continue
        pv = p.values[sorted(p.values)[0]]
        ok = abs(v - pv) <= TOL
        results.append(Result("Prior year", where, ln.label + (f" ({ln.table})" if ln.table else ""), "Comparative",
                              v, pv, ok, ln.page, ln.boxes[k_py],
                              "" if ok else "Comparative does not agree to prior-year figure"))


# ------------------------------------------------------------------ dates, report, notes, references

MONTHS = {m: i + 1 for i, m in enumerate(["january", "february", "march", "april", "may", "june", "july",
                                            "august", "september", "october", "november", "december"])}
MONTHS.update({k[:3]: v for k, v in list(MONTHS.items())})
MONTHS["sept"] = 9
_MON = r"(January|February|March|April|May|June|July|August|September|October|November|December|" \
       r"Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sept|Sep|Oct|Nov|Dec)"
DATE_RES = [
    (re.compile(_MON + r"\.?\s+(\d{1,2}),?\s+(\d{4})\b", re.I), "mdy"),
    (re.compile(r"\b(\d{1,2})(?:st|nd|rd|th)?\s+" + _MON + r"\.?,?\s+(\d{4})\b", re.I), "dmy"),
    (re.compile(r"\b(\d{1,2})[./-](\d{1,2})[./-](\d{4})\b"), "num"),
]


def find_dates(text):
    """All dates in a piece of text: [(date, start, end)]."""
    import datetime as _dt
    out = []
    for rx, kind in DATE_RES:
        for m in rx.finditer(text):
            try:
                if kind == "mdy":
                    d = _dt.date(int(m.group(3)), MONTHS[m.group(1).lower()], int(m.group(2)))
                elif kind == "dmy":
                    d = _dt.date(int(m.group(3)), MONTHS[m.group(2).lower()], int(m.group(1)))
                else:
                    d = _dt.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
            except (ValueError, KeyError):
                continue
            if not any(s <= m.start() < e for _, s, e in out):
                out.append((d, m.start(), m.end()))
    return sorted(out, key=lambda x: x[1])


def row_text(ws):
    """Row text plus the character span of each word, to map a match back to a word's position."""
    parts, spans, pos = [], [], 0
    for w in ws:
        parts.append(w["text"])
        spans.append((pos, pos + len(w["text"]), w))
        pos += len(w["text"]) + 1
    return " ".join(parts), spans


def box_at(spans, end):
    for s, e, w in spans:
        if s < end <= e + 1:
            return (w["x0"], w["top"], w["x1"], w["bottom"])
    w = spans[-1][2]
    return (w["x0"], w["top"], w["x1"], w["bottom"])


def dstr(d):
    return d.strftime("%d %B %Y").lstrip("0") if d else ""


def page_rows():
    for pno, words in enumerate(getattr(read_pdf, "page_words", [])):
        yield pno, group_rows(words)


def reporting_date():
    from collections import Counter
    c = Counter()
    for pno, rows in page_rows():
        if read_pdf.page_ctx.get(pno, (None, None))[1] is None:
            continue
        for ws in rows[:14]:
            text, _ = row_text(ws)
            if re.search(r"\b(as at|ended)\b", text, re.I):
                for d, _, _ in find_dates(text):
                    c[d] += 1
    if not c:
        # statements without dated headings ("£000 2026 2025"): the cover / notes text gives the year end
        for pno, rows in page_rows():
            for ws in rows:
                text, _ = row_text(ws)
                for d, st_, _ in find_dates(text):
                    if re.search(r"(year|period|months) ended\s*$|\bas (at|of)\s*$", text[:st_], re.I):
                        c[d] += 1
    return c.most_common(1)[0][0] if c else None


def short(st):
    return (st or "").replace("Statement of ", "")


def check_dates(results, rd):
    if rd is None:
        return
    ocr = read_pdf.ocr_pages
    for pno, rows in page_rows():
        scope, st = read_pdf.page_ctx.get(pno, (None, None))
        if st is None:
            continue
        where = f"{scope} - {short(st)}"
        # 1. the "as at ... / for the period ended ..." heading of each statement and of the notes
        first_fig = next((i for i, ws in enumerate(rows)
                          if sum(1 for w in ws if is_value_token(w["text"]) and len(w["text"]) >= 5) >= 1), len(rows))
        for i, ws in enumerate(rows[:14]):
            text, spans = row_text(ws)
            if not re.search(r"\b(as at|ended)\b", text, re.I) or len(text) > 110 or i >= first_fig:
                continue
            if st == "Notes" and not re.match(r"^\s*(for the|as at)\b", text, re.I):
                continue
            for d, s, e in find_dates(text):
                ok = d == rd
                results.append(Result("Date", where, text[:90], "Heading", dstr(d), dstr(rd),
                                      ok if ok or pno not in ocr else None, pno, box_at(spans, e),
                                      "" if ok else "Date differs from the reporting date"))
        # 2. the heading over the current-period column
        if st == "Notes":
            continue
        panel = split_panels(read_pdf.page_words[pno])[0]
        prow = group_rows(panel)
        cols = page_columns(prow)
        if not cols:
            continue
        first_data = next((i for i, ws in enumerate(prow)
                           if sum(1 for w in ws if is_value_token(w["text"]) and len(w["text"]) >= 5) >= 2), None)
        if not first_data:
            continue
        cx = cols[0]
        if page_columns.edge == "x0":
            head = [w for ws in prow[:first_data] for w in ws if cx - 8 <= w["x0"] < cx + 45]
        else:
            head = [w for ws in prow[:first_data] for w in ws if cx - 45 < w["x1"] <= cx + 8 and w["x0"] > cx - 90]
        if not head:
            continue
        text, spans = row_text(head)
        found = find_dates(text)
        if found:
            d, _, e = found[-1]
            ok = d == rd
            results.append(Result("Date", where, "Current period column heading", "Heading", dstr(d), dstr(rd),
                                  ok if ok or pno not in ocr else None, pno, box_at(spans, e),
                                  "" if ok else "Column is headed with a different date"))
        else:
            yrs = [(i, w) for i, (_, _, w) in enumerate(spans) if YEAR_RE.match(w["text"])]
            if yrs:
                w = yrs[-1][1]
                ok = int(w["text"]) == rd.year
                results.append(Result("Date", where, "Current period column heading", "Heading", w["text"],
                                      str(rd.year), ok if ok or pno not in ocr else None, pno,
                                      (w["x0"], w["top"], w["x1"], w["bottom"]),
                                      "" if ok else "Column is headed with a different year"))


def check_report(results, rd):
    """Auditor's (review) report: refers to the reporting date; dated after the statements were authorised."""
    if rd is None:
        return
    auth, auth_box = None, None
    for pno, rows in page_rows():
        for i, ws in enumerate(rows):
            text, _ = row_text(ws)
            if re.search(r"authori[sz]ed for issue", text, re.I):
                nxt = " ".join(row_text(r)[0] for r in rows[i:i + 2])
                ds = [d for d, _, _ in find_dates(nxt) if d > rd]
                if ds:
                    auth = max(ds)
    for pno, rows in page_rows():
        heads = [row_text(ws)[0].upper() for ws in rows[:8] if len(ws) <= 10]     # a heading, not a sentence
        body = " ".join(row_text(ws)[0] for ws in rows).lower()
        if not any("REPORT" in h and ("AUDITOR" in h or "REVIEW REPORT" in h) for h in heads):
            continue
        if not any(k in body for k in ("conclusion", "opinion", "we have reviewed", "we have audited")):
            continue
        where = "Auditor's report"
        period_hits, later = [], []
        for ws in rows:
            text, spans = row_text(ws)
            for d, s, e in find_dates(text):
                box = box_at(spans, e)
                if d == rd:
                    period_hits.append((d, box))
                elif d > rd:
                    later.append((d, box))
        prev = ""
        for ws in rows:
            text, spans = row_text(ws)
            for d, st_, e in find_dates(text):
                before = (prev + " " + text[:st_]).lower()[-40:]
                if (d != rd and d.year != rd.year and (d.month, d.day) == (rd.month, rd.day)
                        and re.search(r"(ended|as at|as of)\s*$", before)
                        and not re.search(r"audited by|reviewed by|another|predecessor|comparative|corresponding",
                                          (prev + " " + text).lower())):
                    results.append(Result("Report", where, "Period referred to in the report", "Text", dstr(d),
                                          dstr(rd), False, pno, box_at(spans, e),
                                          "Report refers to a different period end - copied from last year?"))
            prev = text
        if period_hits:
            for d, box in period_hits:
                results.append(Result("Report", where, "Period referred to in the report", "Text", dstr(d),
                                      dstr(rd), True, pno, box))
        else:
            results.append(Result("Report", where, "Period referred to in the report", "Text", "", dstr(rd), None,
                                  pno, None, "Reporting date not found in the report - check manually"))
        if later:
            sign_d, sign_box = max(later, key=lambda x: x[0])
            if auth:
                ok = sign_d >= auth
                results.append(Result("Report", where, "Report date vs date authorised for issue", "Text",
                                      dstr(sign_d), f"on or after {dstr(auth)}", ok, pno, sign_box,
                                      "" if ok else "Report is dated before the statements were authorised for issue"))
            else:
                results.append(Result("Report", where, "Report date after the reporting date", "Text", dstr(sign_d),
                                      f"after {dstr(rd)}", True, pno, sign_box))
        break


def note_index(lines):
    """Per scope: main note numbers, sub-note numbers and note titles."""
    mains, subs, titles = {}, {}, {}
    pending = None
    for ln in lines:
        if ln.statement != "Notes":
            continue
        if pending:
            if not ln.values and ln.label and is_caps_heading(ln.label) and not ln.label[0].isdigit():
                titles[pending] = ln.label
            pending = None
        if not ln.new_section:
            continue
        m = re.match(r"^(\d{1,2})[.,](\d{1,2})(\.\d{1,2})?", ln.label)
        if m and SUBNOTE_HEAD_RE.match(ln.label):
            subs.setdefault(ln.scope, set()).add(f"{m.group(1)}.{m.group(2)}{m.group(3) or ''}")
            continue
        m = re.match(r"^(\d{1,2})[.,]\s*(.*)$", ln.label)
        if m:
            n = int(m.group(1))
            mains.setdefault(ln.scope, set()).add(n)
            if m.group(2).strip():
                titles[(ln.scope, n)] = m.group(2).strip()
            else:
                pending = (ln.scope, n)
    return mains, subs, titles


STOP = {"and", "the", "for", "from", "with", "other", "total", "less", "period", "year", "note", "notes",
        "net", "secured", "unsecured", "current", "portion", "shown", "under"}


def sig_words(t):
    return {w for w in re.findall(r"[a-z]{4,}", t.lower()) if w not in STOP}


def word_box(page, top, prefix):
    """Box of the word starting with `prefix` on the row at `top` (falls back to the row's first word)."""
    words = [w for w in read_pdf.page_words[page] if abs(w["top"] - top) < 4]
    hit = [w for w in words if w["text"].startswith(prefix)] or sorted(words, key=lambda w: w["x0"])[:1]
    return (hit[0]["x0"], hit[0]["top"], hit[0]["x1"], hit[0]["bottom"]) if hit else None


def check_subnote_sequence(lines, results):
    """Sub-notes run 5.1, 5.2, 5.3 under note 5; 5.2.1 sits under an existing 5.2; nothing skipped or repeated."""
    ocr = read_pdf.ocr_pages
    seen = {}                      # (scope, parent tuple) -> last child number
    exists = set()
    for ln in lines:
        if ln.statement != "Notes" or not ln.new_section:
            continue
        m = re.match(r"^(\d{1,2})[.,](\d{1,2})(?:\.(\d{1,2}))?", ln.label)
        if not (m and SUBNOTE_HEAD_RE.match(ln.label)):
            continue
        parts = tuple(int(g) for g in m.groups() if g)
        num = ".".join(map(str, parts))
        parent, child = parts[:-1], parts[-1]
        where = f"{ln.scope} - Note {parts[0]}"
        box = word_box(ln.page, ln.top, num)
        problem = None
        if ln.note_no is not None and parts[0] != ln.note_no:
            problem = f"Sub-note {num} sits under note {ln.note_no}"
        elif len(parts) == 3 and (ln.scope, parts[:2]) not in exists:
            problem = f"Sub-note {num} has no {parts[0]}.{parts[1]} above it"
        else:
            last = seen.get((ln.scope, parent), 0)
            if child == last:
                problem = f"Sub-note {num} is repeated"
            elif child > last + 1:
                missing = ".".join(map(str, parent + (last + 1,)))
                problem = f"Sub-note {num} follows {'.'.join(map(str, parent + (last,))) if last else 'the note heading'}"\
                          f" - {missing} is missing"
            elif child < last:
                problem = f"Sub-note {num} comes after {'.'.join(map(str, parent + (last,)))} - out of order"
        seen[(ln.scope, parent)] = max(child, seen.get((ln.scope, parent), 0))
        exists.add((ln.scope, parts))
        results.append(Result("Note numbering", where, ln.label[:60], "Sub-note", num, None,
                              True if not problem else (None if ln.page in ocr else False), ln.page, box,
                              problem or ""))


def check_note_numbering(lines, results):
    mains, _, _ = note_index(lines)
    ocr = read_pdf.ocr_pages
    for pno, rows in page_rows():
        scope, st = read_pdf.page_ctx.get(pno, (None, None))
        if st is None or st == "Notes":
            continue
        for ws in rows:
            text, spans = row_text(ws)
            m = re.search(r"notes?\s+1\s+to\s+(\d{1,3})\b", text, re.I)
            if not m:
                continue
            n = int(m.group(1))
            have = mains.get(scope, set())
            missing = sorted(set(range(1, n + 1)) - have)
            extra = sorted(x for x in have if x > n)
            ok = not missing and not extra
            detail = ""
            if missing:
                detail = f"Notes not found: {', '.join(map(str, missing))}"
            if extra:
                detail += (" " if detail else "") + f"Notes beyond {n}: {', '.join(map(str, extra))}"
            scanned = any(l.ocr for l in lines if l.scope == scope and l.statement == "Notes")
            results.append(Result("Note numbering", f"{scope} - {short(st)}", f"'The annexed notes 1 to {n}'",
                                  "Text", n, max(have) if have else None,
                                  ok if ok or not scanned else None, pno, box_at(spans, m.end()),
                                  detail + (" (scanned notes - a heading may have been misread)"
                                            if not ok and scanned else "")))


def check_note_references(lines, results):
    """Face statements: the referenced note exists and its title matches the caption."""
    mains, subs, titles = note_index(lines)
    ocr = read_pdf.ocr_pages
    for ln in lines:
        if ln.statement == "Notes" or not ln.note_ref or not ln.note_ref_box:
            continue
        where = f"{ln.scope} - {short(ln.statement)}"
        n = int(re.match(r"\d+", ln.note_ref).group())
        title = titles.get((ln.scope, n))
        cand = [(len(sig_words(ln.label) & sig_words(t)), num) for (sc, num), t in titles.items()
                if sc == ln.scope and num != n and sig_words(ln.label) & sig_words(t)]
        hint = f" - note {max(cand)[1]} is '{titles[(ln.scope, max(cand)[1])]}'" if cand else ""
        if n not in mains.get(ln.scope, set()):
            results.append(Result("Note reference", where, ln.label, "Note", ln.note_ref, None,
                                  None if ln.page in ocr else False, ln.page, ln.note_ref_box,
                                  f"Note {n} does not exist" + hint))
            continue
        ok = bool(sig_words(ln.label) & sig_words(title or ""))
        wrong = False                          # unrelated title and none of the figures are in that note
        if not ok and ln.values:
            wrong = not any(abs(abs(x) - abs(v)) <= TOL for nl in lines
                            if nl.statement == "Notes" and nl.scope == ln.scope and nl.note_no == n
                            for x in nl.values.values() for v in ln.values.values() if v)
        results.append(Result("Note reference", where, ln.label, "Note", ln.note_ref, title,
                              True if ok else (False if wrong and ln.page not in ocr else None), ln.page,
                              ln.note_ref_box,
                              "" if ok else f"Note {n} is titled '{title}'" + (
                                  " and does not contain this figure - the reference looks wrong" + hint if wrong
                                  else " - check the reference is right")))


_NREF = r"\d{1,2}(?:\.\d{1,2}){0,2}(?![\d,]|\.\d)"
INTER_RE = re.compile(r"\bnotes?\s+(" + _NREF + r"(?:\s*(?:&|and|,)\s*" + _NREF + r")*)(?!\s*to\s)"
                      r"(?!\s+" + MONTHS_RE + r"\b)", re.I)          # "Note | 31 Mar 2026" is a column header


def report_pages():
    """Auditor's / review report pages and the set of statements each reports on: {page: scope}."""
    out = {}
    for pno, rows in page_rows():
        heads = [row_text(ws)[0].upper() for ws in rows[:8] if len(ws) <= 10]
        if any("REPORT" in h and ("AUDITOR" in h or "REVIEW REPORT" in h) for h in heads):
            top = " ".join(row_text(ws)[0] for ws in rows[:25]).lower()
            out[pno] = "Consolidated" if re.search(r"(?<!un)consolidated", top) else "Company"
    for pno in sorted(out):                     # a report runs on to the next page until the statements start
        nxt = pno + 1
        if nxt not in out and read_pdf.page_ctx.get(nxt, (None, None))[1] is None and nxt < len(read_pdf.page_words):
            out[nxt] = out[pno]
    return out


SUBJECT_SKIP = {"detailed", "explained", "disclosed", "referred", "given", "stated", "mentioned", "described",
                "refer", "respect", "accordance", "further", "details", "included", "presented", "shown", "please",
                "which", "these", "this", "that", "also", "under", "with", "from", "have", "been", "were", "fully",
                "matter", "matters", "financial", "statements", "statement", "interim", "condensed", "company",
                "group", "consolidated", "accompanying", "attention", "draw", "drawn", "emphasis", "explanation"}


def check_inter_note_refs(lines, results):
    mains, subs, titles = note_index(lines)
    ocr = read_pdf.ocr_pages
    sub_titles = {}
    for ln in lines:
        m = re.match(r"^(\d{1,2}(?:[.,]\d{1,2}){1,2})\.?\s+(.*)$", ln.label) if ln.new_section else None
        if m and ln.statement == "Notes":
            sub_titles[(ln.scope, m.group(1).replace(",", "."))] = m.group(2)[:80]

    def subject(scope, ref, before):
        """Words just before 'note 14' name what the note is about; they should fit that note's title."""
        words = [w for w in re.findall(r"[a-z]{4,}", before.lower())[-6:] if w not in SUBJECT_SKIP]
        said = stem_words(" ".join(words))
        if not said:
            return None
        main = int(ref.split(".")[0])
        about = stem_words(titles.get((scope, main), "") + " " + sub_titles.get((scope, ref), ""))
        if not about or said & about:
            return None
        better = [(len(said & stem_words(t)), n) for (sc, n), t in titles.items() if sc == scope and n != main
                  and said & stem_words(t)]
        if not better:
            return None
        n = max(better)[1]
        return f"Text refers to '{' '.join(words)}' but note {main} is '{titles.get((scope, main))}' - " \
               f"note {n} is '{titles[(scope, n)]}'"

    def exists(scope, ref):
        if "." in ref:
            return ref in subs.get(scope, set())
        return int(ref) in mains.get(scope, set())

    def record(scope, pno, where, item, ref, box, before=""):
        ok = exists(scope, ref)
        wrong = subject(scope, ref, before) if ok and before else None
        if wrong:
            results.append(Result("Inter-note reference", where, item, "Reference", ref, None,
                                  None if pno in ocr else False, pno, box, wrong))
            return
        top = max(mains.get(scope, {0}) or {0})
        main = int(ref.split(".")[0])
        status_ = True if ok else (None if pno in ocr or main > top or main in mains.get(scope, set()) else False)
        letters = re.findall(r"[^\W\d_]", item or "")
        latin = not letters or sum(c.isascii() for c in letters) >= 0.6 * len(letters)
        if not latin:
            return                             # Urdu / other-script text: numbers there are not references
        if status_ is None and latin and pno not in ocr and ref.count(".") == 1 and main in mains.get(scope, set()):
            sib = [int(x.split(".")[1]) for x in subs.get(scope, set()) if x.count(".") == 1 and
                   x.split(".")[0] == str(main)]
            if sib and int(ref.split(".")[1]) > max(sib):
                status_ = False            # note 6 has 6.1 and 6.2 only - "note 6.3" cannot be right
        results.append(Result("Inter-note reference", where, item, "Reference", ref, ref if ok else None, status_,
                              pno, box, "" if ok else
                              (f"Note {ref} not found" + (" - may be a sub-paragraph without a heading, check"
                                                          if status_ is None else ""))))

    # references written in the text ("as detailed in note 7.1"), including the auditor's report, which is
    # checked against its own set of notes (company report - company notes, consolidated - consolidated)
    reports = report_pages()
    for pno, rows in page_rows():
        scope, st = read_pdf.page_ctx.get(pno, (None, None))
        if pno in reports:
            scope, st = reports[pno], "Auditor's report"
            if not mains.get(scope):
                scope = "Company"
        if st is None:
            continue
        prev_text = ""
        for ws in rows:
            text, spans = row_text(ws)
            letters = re.findall(r"[^\W\d_]", text)
            if letters and sum(c.isascii() for c in letters) < 0.6 * len(letters):
                continue                       # Urdu / other-script text (e.g. directors' review in Urdu)
            ctx_prev, prev_text = prev_text, text
            for m in INTER_RE.finditer(text):
                if m.start() == 0 and re.match(r"\s*[:–—.\-]?\s*[A-Z]", text[m.end():]):
                    continue                   # "Note 5 Revenue" / "Note 11: Trade payables" is a heading
                if re.search(r"annual|consolidated financial statements of|ias|ifrs", text[max(0, m.start() - 40):m.end() + 60], re.I) \
                        and "these" not in text[m.end():m.end() + 30].lower():
                    continue
                for rm in re.finditer(r"\d{1,2}(?:\.\d{1,2}){0,2}", m.group(1)):
                    ref = rm.group().rstrip(".")
                    end = m.start(1) + rm.end()
                    record(scope, pno, f"{scope} - {short(st)}", text[:80], ref, box_at(spans, end),
                           before=ctx_prev + " " + text[:m.start()])
    # note numbers in the Note column inside notes (e.g. "Conventional borrowings  5.1")
    for ln in lines:
        if ln.statement == "Notes" and ln.note_ref and ln.note_ref_box and (ln.values or len(ln.label) <= 60):
            record(ln.scope, ln.page, f"{ln.scope} - Note {ln.note_no}", ln.label, ln.note_ref, ln.note_ref_box)


def stem_words(t):
    t = t.lower().replace("ppe", "property plant equipment")
    return {w.rstrip("s") for w in re.findall(r"[a-z]{4,}", t)} - {w.rstrip("s") for w in STOP} - {
        "movement", "balance", "book", "value", "opening", "closing", "analysi", "breakdown", "per"}


def caption_ties(lines, results):
    """No note numbers on the statements: tie each note table's closing / total figure to the statement
    line(s) with the same caption (e.g. 'Intangible asset movement' -> 'Intangible assets')."""
    face = [l for l in lines if l.statement not in (None, "Notes") and l.values and l.label]
    if any(l.note_ref for l in face):
        return
    tables = {}
    for ln in lines:
        if ln.statement == "Notes" and ln.table and ln.values:
            tables.setdefault((ln.scope, ln.note_no, ln.table), []).append(ln)
    for (scope, n, title), tl in tables.items():
        tw = stem_words(title)
        if not tw:
            continue
        total = next((l for l in reversed(tl) if l.is_total or l.label.lower().startswith(("closing", "total"))), None)
        if total is None:
            continue
        matches = [l for l in face if l.scope == scope and not l.is_total and stem_words(l.label)
                   and stem_words(l.label) <= tw]
        if not matches:
            continue
        for k, v in total.values.items():
            m = [l for l in matches if k in l.values]
            if not m:
                continue
            shown = sum(abs(l.values[k]) for l in m)
            ok = abs(shown - abs(v)) <= TOL
            caption = " + ".join(l.label for l in m)
            results.append(Result("Note tie", f"{scope} - Note {n}", f"{title}: {total.label} vs {caption}",
                                  col_name(k), v, shown if not ok else v, ok, total.page, total.boxes[k],
                                  "" if ok else f"Note total does not agree to the statement ({caption})"))
            for l in m:
                together = f"Together with {', '.join(o.label for o in m if o is not l)}: {fmt(shown)} " if len(m) > 1 else ""
                results.append(Result("Note tie", f"{l.scope} - {short(l.statement)}", f"{l.label} (note {n}: {title})",
                                      col_name(k), shown if len(m) > 1 else l.values[k], v, ok, l.page, l.boxes[k],
                                      "" if ok else together + f"does not agree to note {n} ({title}) total of {fmt(v)}"))


def is_interim():
    """True when the page headings of the file just read describe an interim period."""
    heads = " ".join(" ".join(w["text"] for w in ws) for _, rows in page_rows() for ws in rows[:12]).lower()
    return bool(re.search(r"\b(six|three|nine) months?|half[- ]year|interim|quarter", heads))


LINK_RE = re.compile(r"\b(profit|loss|comprehensive income|operating|cash and cash equivalents|cash at)\b", re.I)


def statement_links(lines, results):
    """The same figure shown on two primary statements must agree, e.g. operating profit in the cash flow
    and the income statement, profit in the P&L and in comprehensive income, closing cash in the cash flow
    and the balance sheet."""
    prim = [l for l in lines if l.statement not in (None, "Notes", "Statement of changes in equity")
            and l.values and l.label]
    # interim reports: the balance sheet comparative is the last year-end, the flows' comparative the prior
    # period, so only the current column can be compared with the balance sheet
    interim = is_interim()
    for scope in {l.scope for l in prim}:
        sl = [l for l in prim if l.scope == scope]
        seen = set()
        for a in sl:
            if not LINK_RE.search(a.label) or a.statement != "Statement of cash flows" and \
                    a.statement != "Statement of comprehensive income":
                continue
            if re.search(r"\b(at end|at the end|closing)\b", a.label, re.I) and "cash" in a.label.lower():
                target = [b for b in sl if b.statement == "Statement of financial position"
                          and re.match(r"cash and (cash equivalents|bank balances)", b.label, re.I)]
                kind = "cash"
                # the cash flow may break cash equivalents down (cash and bank, short-term investments, borrowings):
                # then the breakdown's matching line is what agrees to the balance sheet
                breakdown = [x for x in sl if x.statement == "Statement of cash flows" and x is not a and target
                             and norm(x.label) == norm(target[0].label)]
                if breakdown:
                    a, kind = breakdown[0], "same"
            else:
                target = [b for b in sl if b.statement != a.statement and norm(b.label) == norm(a.label)
                          and b.statement in ("Statement of profit or loss", "Statement of comprehensive income")]
                kind = "same"
            for b in target[:1]:
                cols_ = sorted(set(a.values) & set(b.values))
                if interim and "Statement of financial position" in (a.statement, b.statement):
                    cols_ = cols_[:1]
                for k in cols_:
                    key = (a.page, a.label, k)
                    if key in seen:
                        continue
                    seen.add(key)
                    ok = abs(a.values[k] - b.values[k]) <= TOL
                    # no overdraft or other reconciling line anywhere: the cash flow's cash must equal the balance sheet
                    reconciling = any(re.search(r"overdraft|short[- ]term (investments|deposits)|bank borrowings",
                                                x.label, re.I) and x.values for x in lines if x.scope == scope)
                    status_ = ok if (ok or kind == "same" or not reconciling) else None
                    msg = "" if ok else (f"Does not agree to {short(b.statement)} ({b.label})"
                                         if kind == "same" or not reconciling else
                                         f"Differs from {b.label} on the financial position - check whether cash "
                                         "equivalents include other items (e.g. overdrafts, short-term investments)")
                    for x, y in ((a, b), (b, a)):
                        results.append(Result("Between statements", f"{scope} - {short(x.statement)}",
                                              f"{x.label} vs {short(y.statement)}", col_name(k), x.values[k],
                                              y.values[k], status_, x.page, x.boxes[k], msg))


PLACEHOLDER_RE = re.compile(r"\[?\s*\b(date|month|year|amount|name)\]|\[\s*(date|d+/m+/y+|●|•|x+|tbc|tbd|tba|amount|name|insert[^\]]{0,30}|to be [a-z]+)\s*\]|"
                            r"\bTBC\b|\bTBD\b|\bXX+\b|\?\?\?")


def check_placeholders(results):
    """Draft text left in: "authorised for issue on [date]", "TBC", "XX"."""
    for pno, rows in page_rows():
        if pno in read_pdf.ocr_pages:
            continue                           # OCR noise ("XX") is not a placeholder
        scope, st = read_pdf.page_ctx.get(pno, ("Company", None))
        for ws in rows:
            text, spans = row_text(ws)
            for m in PLACEHOLDER_RE.finditer(text):
                results.append(Result("Placeholder", f"{scope} - {short(st) if st else 'Text'}", text[:80], "Text",
                                      "[" + m.group().strip(" []") + "]" if "]" in m.group() else m.group(), None,
                                      False, pno, box_at(spans, m.end()),
                                      "Placeholder left in the draft - complete before issue"))


# ------------------------------------------------------------------ comparatives written in note text
_AMT = r"(?:(?:Rs\.?|PKR|USD|GBP|£|\$|€)\s?)?\(?\d[\d,]*(?:\.\d+)?\)?"
_UNIT = r"(?:\s?(?:%|per\s?cent|thousand|million|billion|mn|bn|m|k)\b)?"
_PYLAB = r"(?:[A-Z][a-z]+\.?\s+\d{1,2},?\s+|\d{1,2}\s+[A-Z][a-z]+,?\s+)?(?:19|20)\d{2}"
TEXT_PY_RE = re.compile(r"(?P<cur>" + _AMT + r")(?P<cu>" + _UNIT + r")\s*\(\s*(?P<lab>" + _PYLAB + r")\s*[:\-–]\s*"
                        r"(?P<py>" + _AMT + r")(?P<pu>" + _UNIT + r")\s*\)")
_SCALE = {"thousand": 1e3, "k": 1e3, "million": 1e6, "mn": 1e6, "m": 1e6, "billion": 1e9, "bn": 1e9}


def _amount(num, unit):
    t = re.sub(r"[^\d.()\-]", "", num)
    neg = t.startswith("(") and t.endswith(")")
    t = t.strip("()")
    if not t or t == ".":
        return None
    try:
        v = float(t)
    except ValueError:
        return None
    u = unit.strip().lower()
    return (-v if neg else v) * _SCALE.get(u, 1)


def text_comparatives():
    """'... 5,000 shares were issued (2025: 2,000)' in the file just read: the context words before the amount,
    the current amount, the comparative's label and amount, and where the comparative sits."""
    out = []
    for pno, rows in page_rows():
        if pno in read_pdf.ocr_pages:
            continue
        prev, prev_spans = "", []
        for ws in rows:
            text, spans = row_text(ws)
            joined = (prev + " " + text) if prev else text
            off = len(prev) + 1 if prev else 0
            for m in TEXT_PY_RE.finditer(joined):
                if m.end() <= off:
                    continue                           # wholly on the previous row: already seen
                cur, py = _amount(m.group("cur"), m.group("cu")), _amount(m.group("py"), m.group("pu"))
                if cur is None or py is None:
                    continue
                if re.fullmatch(r"(19|20)\d{2}", m.group("cur").strip("() ")) and not m.group("cu").strip():
                    continue                           # "... year 2025 (2024: ...)" - a year, not an amount
                words = re.findall(r"[a-z]{3,}", joined[:m.start()].lower())[-8:]
                pe = m.end("py") - off
                box = box_at(spans, pe) if pe > 0 else box_at(prev_spans, m.end("py"))
                out.append(dict(page=pno, ctx=set(words), cur=cur, py=py, lab=m.group("lab"),
                                pct="%" in m.group("cu") + m.group("pu") or "cent" in m.group("pu"),
                                py_text=m.group("py") + m.group("pu"), cur_text=m.group("cur") + m.group("cu"),
                                snippet=" ".join(words[-5:]), box=box))
            prev, prev_spans = text, spans
    return out


def check_text_comparatives(current, prior, prior_date, same_period, results):
    """A comparative written in a note's text agrees to the amount the same sentence gave in last year's
    statements."""
    for c in current:
        ds = find_dates(c["lab"])
        if prior_date:
            if ds and ds[0][0] != prior_date:
                continue                               # e.g. 'June 30, 2025' against an annual December file
            if not ds and (int(re.search(r"(19|20)\d{2}", c["lab"]).group()) != prior_date.year or not same_period):
                continue
        best, score = None, 0.0
        for p in prior:
            if p["pct"] != c["pct"]:
                continue
            shared = len(c["ctx"] & p["ctx"])
            sc = shared / max(1, len(c["ctx"] | p["ctx"]))
            if shared >= 3 and sc > score:
                best, score = p, sc
        if not best or score < 0.5:
            continue
        tol = 0.0001 if c["pct"] or c["py"] != int(c["py"]) else TOL
        scale = max(1.0, abs(best["cur"]) * 1e-9)
        ok = abs(c["py"] - best["cur"]) <= tol * scale
        results.append(Result("Prior year", f"Company - text (page {c['page'] + 1})", f"...{c['snippet']}", "Text",
                              c["py_text"].strip(), best["cur_text"].strip(), ok, c["page"], c["box"],
                              "" if ok else f"Last year's statements give {best['cur_text'].strip()} for this "
                                            f"(page {best['page'] + 1})"))


def summary_cash_flow_items(lines):
    """A summary cash flow ('Net cash from operating activities 1,400' with no lines above it): the three
    'net cash' lines are the items of the net increase, not totals of anything."""
    for (scope, st), bl in blocks_by([l for l in lines if l.statement == "Statement of cash flows"],
                                     lambda l: (l.scope, l.statement)).items():
        prev = None                     # the line with figures before this one
        for l in bl:
            if not l.values:
                continue
            if re.match(r"^net cash (flows? )?(from|used in|generated|\(used in\)|\(used\)|inflow|outflow)",
                        l.label.strip(), re.I) and (prev is None or getattr(prev, "force_item", False)):
                l.force_item = True
            prev = l


def orphan_notes(lines, results):
    """A note with figures that nothing refers to: often the note a wrong reference should have pointed to."""
    mains, subs, titles = note_index(lines)
    referred = {(l.scope, int(l.note_ref.split(".")[0])) for l in lines if l.note_ref and
                re.match(r"\d+", l.note_ref) and l.statement != "Notes"}
    if len(referred) < 3:
        return                          # the statements do not use note numbers at all
    usual = re.compile(r"related part|segment|shariah|general|authori[sz]ation|events? after|subsequent event|"
                       r"financial risk|fair value|corresponding|rounding|employees|accounting|estimates|"
                       r"basis of|compliance|operations|reporting entity|approval", re.I)
    for pno, rows in page_rows():
        for ws in rows:
            text = row_text(ws)[0]
            for m in INTER_RE.finditer(text):
                if m.start() == 0 and re.match(r"\s*[:–—.\-]?\s*[A-Z]", text[m.end():]):
                    continue                       # "Note 11: Trade payables" is the heading, not a reference
                for ref in re.findall(_NREF, m.group(1)):
                    for sc in ("Company", "Consolidated"):
                        referred.add((sc, int(ref.split(".")[0])))
    for l in lines:
        if l.statement == "Notes" and l.new_section and l.note_no and (l.scope, l.note_no) not in referred \
                and re.match(r"^\d{1,2}\.\s", l.label) and not usual.search(l.label):
            has_figs = any(x.values for x in lines if x.scope == l.scope and x.note_no == l.note_no)
            if has_figs:
                referred.add((l.scope, l.note_no))
                results.append(Result("Note reference", f"{l.scope} - Note {l.note_no}", l.label[:60], "Note",
                                      str(l.note_no), None, None, l.page, word_box(l.page, l.top, ""),
                                      "No statement or note refers to this note - check the references"))


FRONT_RE = re.compile(r"DIRECTORS'?’? (REPORT|REVIEW)|CHAIRMAN|STRATEGIC REPORT|COMPANY INFORMATION|CORPORATE INFORMATION|"
                      r"^CONTENTS|TABLE OF CONTENTS|VISION|MISSION|NOTICE OF|REVIEW OF OPERATIONS|CORPORATE GOVERNANCE|"
                      r"SUSTAINABILITY|PATTERN OF SHAREHOLDING|DIRECTORS'?’? RESPONSIBILIT|GOVERNANCE REPORT|"
                      r"REMUNERATION REPORT|CHIEF EXECUTIVE", re.M)


def scan_sections(path):
    """A quick look at each page (no OCR) to name the parts of the PDF, for the user to choose what to check.
    Returns [{"label", "scope", "kind", "pages": [first, last] (1-based), "check": default tick}]."""
    kinds = []
    doc = pdfium.PdfDocument(path) if HAVE_OCR else None
    pages, text_pages = 0, 0
    with pdfplumber.open(path) as pdf:
        pages = len(pdf.pages)
        for pno, p in enumerate(pdf.pages):
            _progress("scan", pno + 1, pages)
            if doc is not None and text_layer_chars(doc, pno) == 0:     # no text layer - don't parse it (slow on outlines)
                kinds.append(("Scanned pages", "", "scan"))
                continue
            text_pages += 1
            ws = [w for w in p.extract_words() if w.get("upright", True)]
            rows = group_rows(ws)
            heads = [" ".join(w["text"] for w in r) for r in rows[:10]]
            head_up = "\n".join(h.upper() for h in heads)
            letters = re.findall(r"[^\W\d_]", " ".join(w["text"] for w in ws))
            kind = None
            if "tie-out - legend and summary" in " ".join(heads).lower():
                kind = ("Earlier TieOut legend", "", "legend")
            elif kinds and kinds[-1][2] == "legend":
                kind = kinds[-1]
            elif needs_ocr(p, [dict(w, text=clean_token(w["text"])) for w in ws]):
                kind = ("Scanned pages", "", "scan")
            elif any(re.match(r"^(table of )?contents\b", h.strip(), re.I) for h in heads[:4]):
                kind = ("Contents", "", "front")
            elif letters and sum(c.isascii() for c in letters) < 0.6 * len(letters):
                kind = ("Urdu section", "", "front")
            else:
                for h, r in zip(heads, rows[:10]):
                    if "REPORT" in h.upper() and ("AUDITOR" in h.upper() or "REVIEW REPORT" in h.upper()) and len(r) <= 10:
                        top = " ".join(heads).lower()
                        kind = ("Auditor's report", "Consolidated" if re.search(r"(?<!un)consolidated", top)
                                else "Company", "report")
                        break
                    if re.search(r"(?<![\d,])\d{1,3}\s*$", h) and re.search(r"statement|notes?\b", h, re.I) and len(r) > 3:
                        continue                         # a contents entry ending in its page number
                    t = title_of(h) or (title_of(h, loose=True) if not re.search(r"\d\s*$", h) else None)
                    if t:
                        kind = (t[1].replace("Statement of", "Statement of"), t[0], "fs")
                        break
                    if re.match(r"^note\s+\d{1,2}\s*[:–—.\-]\s*[A-Z]", h, re.I):
                        kind = ("Notes", "Company", "fs")
                        break
                front = [FRONT_RE.match(h.upper().strip()) for h in heads[:5]]
                front = [m for m in front if m]
                if kind is None and front:
                    kind = (front[0].group().title().replace("'S", "'s").replace("’S", "’s").strip(), "", "front")
            if kind is None and kinds and kinds[-1][2] in ("fs", "report", "scan"):
                kind = kinds[-1]                         # a statement, note or report running on
            kinds.append(kind or ("Other pages", "", "front"))
    out = []
    for pno, (label, scope, kind) in enumerate(kinds):
        name = f"{label} ({scope.lower()})" if scope and (label == "Auditor's report" or label == "Notes" or
                                                        any(k[1] == "Consolidated" for k in kinds)) else label
        if out and out[-1]["label"] == name and out[-1]["pages"][1] == pno:
            out[-1]["pages"][1] = pno + 1
        else:
            out.append({"label": name, "kind": kind, "pages": [pno + 1, pno + 1],
                        "check": kind in ("fs", "report", "scan")})
    for i, sec in enumerate(out):                 # a lone scanned cover is not worth reading; scanned statements are
        if sec["kind"] == "scan":
            near = [out[j]["kind"] for j in (i - 1, i + 1) if 0 <= j < len(out)]
            sec["check"] = sec["pages"][1] - sec["pages"][0] >= 2 or any(k in ("fs", "report") for k in near)
    scan_sections.stats = {"pages": pages or len(out), "text": text_pages}   # pages with a real text layer
    return out


def run(current, prior=None, skip=None):
    """skip: page numbers (0-based) of the current file to leave out, e.g. the directors' report."""
    _progress("checks", 0, 0)
    lines = read_pdf(current, skip)
    cur_spill = getattr(read_pdf, "spill", {})
    drop_memo_lines(lines)
    mark_caps_style(lines)
    mark_cumulative_columns(lines)
    apply_unsigned_signs(lines)
    summary_cash_flow_items(lines)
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
    equity_ties(lines, results)
    note_ties(lines, results)
    caption_ties(lines, results)
    statement_links(lines, results)
    check_note_references(lines, results)
    check_inter_note_refs(lines, results)
    check_note_numbering(lines, results)
    check_subnote_sequence(lines, results)
    orphan_notes(lines, results)
    rd = reporting_date()
    run.reporting_date = rd
    check_dates(results, rd)
    check_report(results, rd)
    check_placeholders(results)
    if prior:
        saved = (read_pdf.page_words, read_pdf.page_ctx, read_pdf.ocr_pages, read_pdf.page_scale,
                 read_pdf.legend_pages, getattr(read_pdf, "spill", {}), read_pdf.page_rotation,
                 getattr(read_pdf, "unreadable", set()), getattr(read_pdf, "ocr_stats", {}))
        cur_interim = is_interim()
        cur_text = text_comparatives()
        prior_lines = read_pdf(prior)
        drop_memo_lines(prior_lines)
        mark_caps_style(prior_lines)
        mark_cumulative_columns(prior_lines)
        apply_unsigned_signs(prior_lines)
        summary_cash_flow_items(prior_lines)
        same_period = is_interim() == cur_interim
        prior_text, prior_date = text_comparatives(), reporting_date()
        (read_pdf.page_words, read_pdf.page_ctx, read_pdf.ocr_pages, read_pdf.page_scale,
         read_pdf.legend_pages, read_pdf.spill, read_pdf.page_rotation,
         read_pdf.unreadable, read_pdf.ocr_stats) = saved
        prior_year(lines, prior_lines, results, same_period, prior_date)
        check_text_comparatives(cur_text, prior_text, prior_date, same_period, results)
    unspill(results, cur_spill)
    ocr = getattr(read_pdf, "ocr_pages", set())
    bad = getattr(read_pdf, "unreadable", set())
    for r in results:
        if r.page in bad:                             # a page OCR could not make sense of: never report it as clean
            r.detail = (r.detail + " " if r.detail else "") + "(this page could not be read reliably - check it by hand)"
        elif r.page in ocr and r.ok is not True:
            r.detail = (r.detail + " " if r.detail else "") + "(scanned page - confirm the figure; OCR may have misread it)"
    results.sort(key=lambda r: (r.page, r.box[1] if r.box else 0))
    return results, lines


# ------------------------------------------------------------------ outputs

CHECKS = [
    ("Casting", "C", "Cast", "Total or subtotal agrees to the figures above it"),
    ("Footed", "F", "Footed", "Figure is included in a total that casts"),
    ("Cross-cast", "X", "Cross-cast", "Row total agrees to the columns across (equity statement)"),
    ("Balance", "B", "Balances", "Total assets agree to total equity and liabilities"),
    ("Note casting", "NC", "Note cast", "Figures inside the note add up to its subtotals and totals"),
    ("Note tie", "N", "Agreed to note", "Figure on the statement agrees to the note"),
    ("Note reference", "NR", "Note reference", "Referenced note exists and its title matches the caption"),
    ("Inter-note reference", "IR", "Inter-note reference", "Note or sub-note referred to exists"),
    ("Equity statement", "E", "Agreed in equity statement",
     "Equity statement agrees to the P&L, comprehensive income, financial position and supporting notes"),
    ("Between statements", "S", "Agreed between statements", "Same figure agrees on two statements (e.g. P&L and cash flow)"),
    ("Prior year", "PY", "Agreed to prior year", "Comparative agrees to last year's financial statements"),
    ("Date", "D", "Date", "Date agrees to the reporting date"),
    ("Report", "R", "Auditor's report", "Report refers to the reporting date and is dated after authorisation"),
    ("Note numbering", "NN", "Note numbering", "Notes are complete and match 'the annexed notes 1 to N'"),
    ("Placeholder", "PH", "Placeholder", "No draft placeholders left ([date], TBC, XX)"),
]
CODES = {name: code for name, code, _, _ in CHECKS}


def status(r):
    return "Agrees" if r.ok else ("Review" if r.ok is None else "Exception")


def findings_from(results, ocr_pages=()):
    """Turn a run's Results into the findings a reviewer works on (one dict per check)."""
    ocr = set(ocr_pages)
    out, seen = [], {}
    for r in results:
        stmt = r.where.split(" - ", 1)[1] if " - " in r.where else r.where
        key = f"{r.page}|{r.where}|{r.item}|{r.col}|{r.check}|{fmt(r.shown)}|{fmt(r.expected)}"
        n = seen[key] = seen.get(key, 0) + 1
        out.append(dict(
            id=hashlib.sha1(key.encode()).hexdigest()[:10] + (f"-{n}" if n > 1 else ""),
            page=r.page + 1,
            statement=stmt,
            line=r.item,
            column=r.col,
            shown=fmt(r.shown),
            expected=fmt(r.expected),
            check=r.check,
            message=r.detail,
            status="agree" if r.ok else ("review" if r.ok is None else "exception"),
            is_ocr_page=r.page in ocr))
    return out


def save_findings(folder, findings):
    """Write findings to <folder>/feedback/findings.json, so reviewer decisions can be keyed by id."""
    dest = Path(folder) / "feedback"
    dest.mkdir(parents=True, exist_ok=True)
    (dest / "findings.json").write_text(json.dumps(findings, indent=2, ensure_ascii=False), encoding="utf-8")
    return dest / "findings.json"


def summary_rows(results):
    out = []
    for name, code, title, meaning in CHECKS:
        rs = [r for r in results if r.check == name]
        out.append((code, title, meaning, len(rs), sum(r.ok is True for r in rs), sum(r.ok is False for r in rs),
                    sum(r.ok is None for r in rs)))
    return out


def write_excel(results, path, source):
    wb = Workbook()
    head_fill = PatternFill("solid", fgColor="1F3864")
    fills = {"Exception": PatternFill("solid", fgColor="FDE2E1"), "Review": PatternFill("solid", fgColor="FFF4CE")}
    headers = ["#", "Status", "Code", "Check", "Where", "Line item", "Column", "Shown", "Expected", "Difference",
               "Page", "Comment"]

    def head(ws):
        for c in ws[ws.max_row]:
            c.font, c.fill = Font(bold=True, color="FFFFFF"), head_fill

    def sheet(ws, rows):
        ws.append(headers)
        head(ws)
        for i, r in enumerate(rows, 1):
            st = status(r)
            ws.append([i, st, CODES[r.check], r.check, r.where, r.item, r.col, r.shown, r.expected, r.diff,
                       r.page + 1, r.detail])
            if st in fills:
                for c in ws[ws.max_row]:
                    c.fill = fills[st]
        for col, w in zip("ABCDEFGHIJKL", (5, 10, 6, 18, 30, 44, 13, 16, 16, 13, 6, 50)):
            ws.column_dimensions[col].width = w
        for row in ws.iter_rows(min_row=2, min_col=8, max_col=10):
            for c in row:
                if isinstance(c.value, (int, float)):
                    c.number_format = '#,##0.##;(#,##0.##);"-"'
        ws.freeze_panes = "A2"

    s = wb.active
    s.title = "Summary"
    s.append(["Financial statement tie-out report"])
    s["A1"].font = Font(bold=True, size=14)
    rd = getattr(run, "reporting_date", None)
    ocr = sorted(p + 1 for p in getattr(read_pdf, "ocr_pages", set()))
    s.append(["File checked", Path(source).name])
    s.append(["Reporting date", dstr(rd) if rd else "Not found"])
    s.append(["Checks run", len(results)])
    s.append(["Exceptions", sum(r.ok is False for r in results)])
    s.append(["To review", sum(r.ok is None for r in results)])
    s.append(["Scanned pages read by OCR", ", ".join(map(str, ocr)) if ocr else "None"])
    s.append([])
    s.append(["Code", "Check", "What it confirms", "Run", "Agrees", "Exceptions", "Review"])
    head(s)
    for row in summary_rows(results):
        s.append(list(row))
    for col, w in zip("ABCDEFG", (26, 22, 62, 8, 9, 11, 9)):
        s.column_dimensions[col].width = w
    sheet(wb.create_sheet("Exceptions"), [r for r in results if r.ok is not True])
    sheet(wb.create_sheet("All checks"), results)
    lg = wb.create_sheet("Legend")
    lg.append(["Mark", "Meaning"])
    head(lg)
    for m, t in (("Green tick", "Agrees"), ("Red cross and box", "Exception - figure or reference does not agree"),
                 ("Amber ?", "Review - could not be confirmed automatically (for example a scanned page)")):
        lg.append([m, t])
    lg.append([])
    lg.append(["Code", "Tickmark", "What it confirms"])
    head(lg)
    for name, code, title, meaning in CHECKS:
        lg.append([code, title, meaning])
    for col, w in zip("ABC", (18, 24, 70)):
        lg.column_dimensions[col].width = w
    wb.save(path)


GREEN, RED, AMBER = Color(0.1, 0.55, 0.2), Color(0.85, 0.1, 0.1), Color(0.85, 0.55, 0.0)
INK, GREY = Color(0.1, 0.12, 0.18), Color(0.45, 0.47, 0.52)


def draw_mark(c, x, y, ok, code, size=1.0):
    col = GREEN if ok else (AMBER if ok is None else RED)
    c.setStrokeColor(col)
    c.setFillColor(col)
    c.setLineWidth(0.8 * size)
    if ok:
        c.lines([(x, y + 2.2 * size, x + 1.5 * size, y + 0.8 * size),
                 (x + 1.5 * size, y + 0.8 * size, x + 4.5 * size, y + 4.5 * size)])
    elif ok is None:
        c.setFont("Helvetica-Bold", 5 * size)
        c.drawString(x + 0.5 * size, y + 0.5 * size, "?")
    else:
        c.lines([(x, y + 0.8 * size, x + 3.8 * size, y + 4.6 * size),
                 (x, y + 4.6 * size, x + 3.8 * size, y + 0.8 * size)])
    c.setFont("Helvetica-Bold", 3.8 * size)
    c.drawString(x + 5 * size, y + 1 * size, code)


def legend_pages(path, results, source, size):
    """A legend and summary page (or two) to append to the tickmarked PDF."""
    w, h = size
    c = canvas.Canvas(str(path), pagesize=(w, h))
    m = 40
    y = h - m

    def line(txt, font="Helvetica", sz=9, col=INK, dx=0):
        nonlocal y
        c.setFont(font, sz)
        c.setFillColor(col)
        c.drawString(m + dx, y, txt)
        y -= sz + 5

    line("Financial statement tie-out - legend and summary", "Helvetica-Bold", 14)
    rd = getattr(run, "reporting_date", None)
    ocr = sorted(p + 1 for p in getattr(read_pdf, "ocr_pages", set()))
    line(f"File: {Path(source).name}", sz=8.5, col=GREY)
    line(f"Reporting date: {dstr(rd) if rd else 'not found'}    Checks run: {len(results)}    "
         f"Exceptions: {sum(r.ok is False for r in results)}    To review: {sum(r.ok is None for r in results)}",
         sz=8.5, col=GREY)
    if ocr:
        line(f"Scanned pages read by OCR: {', '.join(map(str, ocr))} - confirm any exceptions on these pages.",
             sz=8.5, col=GREY)
    y -= 6
    line("Marks", "Helvetica-Bold", 10.5)
    for ok, txt in ((True, "Agrees"), (False, "Exception - does not agree (figure boxed in red)"),
                    (None, "Review - could not be confirmed automatically")):
        draw_mark(c, m + 2, y - 1, ok, "", size=1.6)
        c.setFillColor(INK)
        c.setFont("Helvetica", 9)
        c.drawString(m + 18, y, txt)
        y -= 15
    y -= 6
    line("Tickmark codes", "Helvetica-Bold", 10.5)
    cols = [m, m + 34, m + 140, w - m - 150, w - m - 108, w - m - 58]
    c.setFont("Helvetica-Bold", 8)
    c.setFillColor(GREY)
    for x, t in zip(cols, ("Code", "Tickmark", "What it confirms", "Run", "Agrees", "Exc. / Review")):
        c.drawString(x, y, t)
    y -= 13
    for code, title, meaning, n, ag, ex, rv in summary_rows(results):
        draw_mark(c, cols[0], y - 1, True, code, size=1.5)
        c.setFillColor(INK)
        c.setFont("Helvetica-Bold", 8.5)
        c.drawString(cols[1], y, title)
        c.setFont("Helvetica", 8)
        c.setFont("Helvetica", 7.6)
        c.drawString(cols[2], y, meaning[:75])
        c.drawRightString(cols[3] + 18, y, str(n))
        c.drawRightString(cols[4] + 26, y, str(ag))
        c.setFillColor(RED if ex else INK)
        c.drawRightString(cols[5] + 20, y, f"{ex} / {rv}")
        y -= 14
    y -= 8
    issues = [r for r in results if r.ok is not True]
    line("Exceptions and items to review" + (" (first 25 - full list in the Excel report)" if len(issues) > 25 else ""),
         "Helvetica-Bold", 10.5)
    if not issues:
        line("None.", sz=9)
    for r in issues[:25]:
        if y < m + 20:
            c.showPage()
            y = h - m
        draw_mark(c, m, y - 1, r.ok, CODES[r.check], size=1.3)
        c.setFillColor(INK)
        c.setFont("Helvetica", 7.6)
        txt = f"p{r.page + 1}  {r.where} | {r.item[:48]} | shown {fmt(r.shown) if not isinstance(r.shown, str) else r.shown}"
        if r.expected not in (None, ""):
            txt += f", expected {fmt(r.expected) if not isinstance(r.expected, str) else r.expected}"
        c.drawString(m + 22, y, txt[:150])
        y -= 10
        if r.detail:
            c.setFillColor(GREY)
            c.drawString(m + 22, y, r.detail[:150])
            y -= 11
    c.save()


def write_marked_pdf(src, results, path, source_name=None):
    writer = PdfWriter(clone_from=src)          # pages belong to the writer before they are stamped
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
        f = getattr(read_pdf, "page_scale", {}).get(pno, 1.0)
        if f != 1.0:                                      # marks were placed in A4 units: scale up to the page
            c.scale(1 / f, 1 / f)
            w, h = w * f, h * f
        rot = getattr(read_pdf, "page_rotation", {}).get(pno, 0.0)
        if rot:                                           # the scan was straightened for reading: turn the marks
            c.translate(w / 2, h / 2)                     # back to the page as it is printed
            c.rotate(-rot)
            c.translate(-w / 2, -h / 2)
        groups = {}
        for r in marks:                                   # all checks on one figure share one mark
            k = (round(r.box[2]), round(r.box[1]))
            groups.setdefault(k, []).append(r)
        for rs_ in groups.values():
            x0, top, x1, bottom = rs_[0].box
            if any(r.ok is False for r in rs_):
                ok = False
            elif any(r.ok is None for r in rs_):
                ok = None
            else:
                ok = True
            order = sorted(rs_, key=lambda r: (r.ok is True, r.ok is None))       # problems first
            codes = []
            for r in order:
                if CODES[r.check] not in codes:
                    codes.append(CODES[r.check])
            text_mark = all(r.check in ("Date", "Report", "Note numbering", "Inter-note reference") for r in rs_)
            y = h - top + 0.5 if text_mark else h - bottom + 0.5     # words: just above, figures: alongside
            draw_mark(c, (x1 - 3 if text_mark else x1 + 1.5), y, ok, "\u00b7".join(codes))
            if ok is not True:
                c.setStrokeColor(RED if ok is False else AMBER)
                c.setLineWidth(0.6)
                c.rect(x0 - 1.2, h - bottom - 1.2, x1 - x0 + 2.4, bottom - top + 2.4, stroke=1, fill=0)
        c.save()
        page.merge_page(PdfReader(str(tmp)).pages[0])
    for pno in sorted(getattr(read_pdf, "legend_pages", set()), reverse=True):
        del writer.pages[pno]                       # drop the legend from an earlier run
    first = writer.pages[0]
    size = (float(first.mediabox.width), float(first.mediabox.height))
    if size[0] > size[1] or size[0] > 1500:
        size = (595.0, 842.0)
    legend_pages(tmp, results, source_name or src, size)
    for pg in PdfReader(str(tmp)).pages:
        writer.add_page(pg)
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
    write_marked_pdf(a.current, results, out / f"{stem}_tickmarked.pdf", a.current)
    exc = [r for r in results if r.ok is False]
    rev = [r for r in results if r.ok is None]
    print(f"{len(results)} checks run: {len(results) - len(exc) - len(rev)} agree, {len(exc)} exceptions, "
          f"{len(rev)} to review")
    for r in exc + rev:
        print(f"  [{status(r)}][{r.check}] p{r.page + 1} {r.where} | {r.item} | {r.col}: shown {fmt(r.shown)}, "
              f"expected {fmt(r.expected)} | {r.detail}")


if __name__ == "__main__":
    main()
