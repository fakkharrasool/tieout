"""Realistic test pair in the layout of a PSX-listed fertilizer company's half-yearly report.

Sutlej Agro Fertilizers Limited is fictitious; every name and figure is invented.

  samples/Sutlej_HY2026_draft.pdf      condensed interim financial statements, six months to June 30, 2026
                                       (draft, with planted errors - see PLANTED below)
  samples/Sutlej_AR2025_audited.pdf    audited annual financial statements, year ended December 31, 2025

Story behind several errors: a late provision of Rs 50,000 thousand was booked in other expenses after the
pack was drafted. The P&L was updated, but some other places were not (OCI, EPS, the cash flow working,
the directors' review) - the classic "late adjustment" problem.
"""
from pathlib import Path
from reportlab.pdfgen import canvas
from reportlab.lib.colors import Color, black, white

OUT = Path(__file__).parent / "samples"
W, H = 405, 792
GREY = Color(0.85, 0.85, 0.85)
DARK = Color(0.35, 0.35, 0.35)
CO = "SUTLEJ AGRO FERTILIZERS LIMITED"
LATE = 50_000                       # late provision (Rs '000)
SHARES = 1_272_500                  # thousand shares of Rs 10 -> share capital 12,725,000

PLANTED = [
    ("E1", "Trade debts on the statement of financial position typed as 18,452,610; note 12 total is 18,425,610 "
           "(transposition). Total current assets was computed from the right figure, so it no longer casts.",
     "N + C"),
    ("E2", "Comparatives reclassified without disclosure: stores 6,214,880 (audited 6,241,880) and stock in trade "
           "4,318,640 (audited 4,291,640). Totals still agree to the audited accounts.", "PY x2"),
    ("E3", "P&L three-month 2026 'Profit for the period' 1,000 too high (formula not updated).", "C (+S vs OCI)"),
    ("E4", "Statement of comprehensive income still shows the six-month profit before the late provision "
           "(21,536,330 vs P&L 21,486,330).", "S"),
    ("E5", "EPS six-month 2026 still 16.92 (stale); should be 16.88. EPS is not recalculated by TieOut yet.",
     "not caught - gap"),
    ("E6", "Note 18 cash generated from operations starts from the stale profit before tax (+50,000 vs the P&L).",
     "not caught - gap"),
    ("E7", "Note 18 working capital: trade debts movement updated, subtotal not.", "NC"),
    ("E8", "SOCE first interim dividend 2026: total column shows (6,326,500), the reserve column (6,362,500).",
     "X"),
    ("E9", "Short term borrowings on the face refer to note 8 (Contingencies); the borrowings note is 7 "
           "(notes renumbered).", "NR + N"),
    ("E10", "Note 5.2.1 refers to note 6.3, which does not exist.", "IR"),
    ("E11", "Statements say 'the annexed notes 1 to 22'; the notes end at 21.", "NN"),
    ("E12", "Auditor's review report dated August 18, 2026; the statements were authorised on August 20, 2026.",
     "R"),
    ("E13", "Review report conclusion still says 'six month period ended June 30, 2025' (copied from last year).",
     "R"),
    ("E14", "Statement of cash flows heading says 'six month period ended June 30, 2025'.", "D"),
    ("E15", "Note 9.1 PPE movement: depreciation updated to 3,307,490, closing written down value not updated.",
     "NC"),
    ("E16", "Cash flow comparative: finance cost paid shown as 2,198,770 without brackets.", "C"),
    ("E17", "Cash flow, cash and cash equivalents: cash and bank balances typed 4,876,415 (balance sheet "
           "4,786,415); the total was computed from the right figure.", "S + C"),
    ("E18", "Directors' review still quotes profit after tax of Rs 21.54 billion.", "not caught - gap"),
    ("E19", "Note 1 says the authorised share capital is disclosed in note 5; note 5 is long term borrowings "
            "(share capital is note 4).", "IR"),
    ("T1", "Trap (should NOT be an exception): note 10 items add to 38,650,001 against a total of 38,650,000 "
           "(rounding).", "no exception"),
    ("T2", "Trap: the P&L and cash flow comparatives are for six months, the prior file is a full year - they "
           "must not be compared.", "no exception"),
]


def fmt(v):
    if v is None:
        return ""
    if isinstance(v, str):
        return v
    if v == 0:
        return "-"
    s = f"{abs(v):,}"
    return f"({s})" if v < 0 else s


class Doc:
    def __init__(self, path, banner_right):
        self.c = canvas.Canvas(str(path), pagesize=(W, H))
        self.c.setTitle(CO.title() + " (fictitious)")
        self.banner_right = banner_right
        self.pno = 0
        self.y = None
        self.cols = []
        self.shade = []
        self.size = 6.4

    # ---------- page furniture
    def new_page(self):
        if self.y is not None:
            self.c.showPage()
        self.pno += 1
        c = self.c
        c.setFillColor(black)
        if self.pno % 2:
            for i in range(3):
                c.rect(18, H - 42 + i * 3.2, 24, 1.2, stroke=0, fill=1)
            c.setFont("Helvetica-Bold", 7.5)
            c.drawString(50, H - 42, CO + "  (fictitious)")
        else:
            c.setFont("Helvetica", 7.5)
            c.drawRightString(W - 50, H - 42, self.banner_right)
            for i in range(3):
                c.rect(W - 42, H - 42 + i * 3.2, 24, 1.2, stroke=0, fill=1)
        c.setFillColor(DARK)
        if self.pno % 2:
            c.rect(0, 22, 46, 11, stroke=0, fill=1)
            c.setFillColor(white); c.setFont("Helvetica", 7); c.drawRightString(40, 25, str(self.pno))
        else:
            c.rect(W - 46, 22, 46, 11, stroke=0, fill=1)
            c.setFillColor(white); c.setFont("Helvetica", 7); c.drawString(W - 40, 25, str(self.pno))
        c.setFillColor(black)
        self.y = H - 85

    def title(self, text, sub=None):
        self.c.setFont("Helvetica-Bold", 8.6)
        self.c.drawString(30, self.y, text)
        self.y -= 10
        if sub:
            self.c.setFont("Helvetica", 7)
            self.c.drawString(30, self.y, sub)
            self.y -= 10
        self.y -= 6

    def para(self, text, x=30, width=345, size=6.6, bold=False, gap=4):
        c = self.c
        font = "Helvetica-Bold" if bold else "Helvetica"
        c.setFont(font, size)
        words, line = text.split(), ""
        for w in words:
            t = (line + " " + w).strip()
            if c.stringWidth(t, font, size) > width:
                c.drawString(x, self.y, line); self.y -= size + 2.6; line = w
            else:
                line = t
        if line:
            c.drawString(x, self.y, line); self.y -= size + 2.6
        self.y -= gap

    def note_head(self, num, text):
        self.c.setFont("Helvetica-Bold", 6.8)
        self.c.drawString(30, self.y, f"{num}")
        self.c.drawString(52, self.y, text)
        self.y -= 13

    # ---------- tables
    def table(self, cols, heads, unit_spans, note_x=None, shade=(0,), group=None):
        """cols: right x of each figure column. heads: list of header lines per column."""
        self.cols, self.note_x, self.shade = cols, note_x, shade
        c = self.c
        top = self.y
        if group:
            c.setFont("Helvetica-Bold", 6.2)
            for (a, b), text in group:
                xm = (cols[a] - 40 + cols[b]) / 2
                c.drawCentredString(xm, self.y, text)
                c.setLineWidth(0.5); c.line(cols[a] - 44, self.y - 3, cols[b] + 2, self.y - 3)
            self.y -= 12
        nlines = max(len(h) for h in heads)
        for i in range(nlines):
            for x, h in zip(cols, heads):
                k = i - (nlines - len(h))
                if k >= 0:
                    c.setFont("Helvetica-Bold", 6.2)
                    c.drawCentredString(x - 22, self.y, h[k])
            if i == nlines - 1 and note_x:
                c.drawCentredString(note_x, self.y, "Note")
            self.y -= 8
        c.setLineWidth(0.8)
        c.line(cols[0] - 46, self.y + 4, cols[-1] + 2, self.y + 4)
        self.y -= 6
        c.setFont("Helvetica-Bold", 6.2)
        for a, b in unit_spans:
            c.drawCentredString((cols[a] - 44 + cols[b]) / 2, self.y, "(Rupees '000)")
        self.y -= 14

    def row(self, label, vals=(), note=None, bold=False, indent=0, total=False, box=False, double=False,
            size=None):
        c = self.c
        size = size or self.size
        for i in self.shade:
            if i < len(self.cols):
                c.setFillColor(GREY)
                c.rect(self.cols[i] - 46, self.y - 4, 48, 12.5, stroke=0, fill=1)
        c.setFillColor(black)
        if total:
            c.setLineWidth(0.5)
            for x, v in zip(self.cols, vals):
                if v is not None:
                    c.line(x - 44, self.y + 8, x + 1, self.y + 8)
        if double:
            for x, v in zip(self.cols, vals):
                if v is not None:
                    c.line(x - 44, self.y - 3, x + 1, self.y - 3)
                    c.line(x - 44, self.y - 4.6, x + 1, self.y - 4.6)
        font = "Helvetica-Bold" if bold else "Helvetica"
        if label and vals:
            end = 30 + indent + c.stringWidth(label, font, size)
            limit = min([x - 50 for x, v in zip(self.cols, vals) if v is not None] +
                        ([self.note_x - 8] if note and self.note_x else []) or [W])
            assert end < limit, f"label overlaps figures: {label!r} ends {end:.0f} > {limit:.0f}"
        if label:
            c.setFont(font, size)
            c.drawString(30 + indent, self.y, label)
        if note and self.note_x:
            c.setFont("Helvetica", size)
            c.drawCentredString(self.note_x, self.y, str(note))
        for x, v in zip(self.cols, vals):
            c.setFont("Helvetica-Bold" if (bold or total) else "Helvetica", size)
            c.drawRightString(x, self.y, fmt(v))
        self.y -= 12.5

    def gap(self, h=6):
        self.y -= h

    def signatures(self):
        c = self.c
        y = 70
        c.setFont("Helvetica-Bold", 6.6)
        for x, t in ((60, "Chairman"), (150, "Chief Executive Officer"), (250, "Director"),
                     (330, "Chief Financial Officer")):
            c.drawCentredString(x, y, t)
            c.setLineWidth(0.4); c.line(x - 32, y + 10, x + 32, y + 10)

    def save(self):
        self.c.save()


def ssum(*xs):
    return sum(x for x in xs if x is not None)


# =====================================================================================  figures (Rs '000)

def balance_sheets():
    """Columns: Jun 30 2026, Dec 31 2025, Dec 31 2024. Trade and other payables balances each column."""
    a = {
        "Property, plant and equipment": [62_418_500, 60_925_300, 57_204_110],
        "Intangible assets": [1_320_000, 1_345_000, 1_395_000],
        "Long term investments": [38_650_000, 37_890_000, 35_412_600],
        "Long term loans and advances": [1_104_200, 986_700, 902_330],
        "Long term deposits and prepayments": [24_800, 24_800, 22_150],
        "Stores, spares and loose tools": [6_402_110, 6_241_880, 5_880_420],
        "Stock in trade": [9_873_220, 4_291_640, 3_604_910],
        "Trade debts": [18_425_610, 15_314_880, 12_806_400],
        "Loans and advances": [2_184_530, 1_906_400, 1_640_220],
        "Deposits and prepayments": [498_770, 312_150, 288_600],
        "Other receivables": [8_126_450, 7_604_380, 6_912_830],
        "Short term investments": [142_850_000, 131_200_600, 118_440_000],
        "Cash and bank balances": [4_786_415, 6_903_270, 5_118_640],
    }
    l = {
        "Share capital": [12_725_000] * 3,
        "Capital reserves": [1_850_000] * 3,
        "General reserves": [6_500_000] * 3,
        "Unappropriated profit": [79_563_880, 73_347_550, 58_400_000],
        "Surplus on remeasurement of investments": [412_300, 455_700, 380_500],
        "Long term borrowings - secured": [42_500_000, 31_000_000, 28_000_000],
        "Deferred tax liability": [5_284_610, 4_961_200, 4_502_330],
        "Compensated leave absences": [612_400, 1_935_300, 1_804_210],
        "Current portion of long term borrowings - secured": [8_500_000, 7_000_000, 5_500_000],
        "Mark-up accrued": [512_330, 604_118, 548_270],
        "Short term borrowings - secured": [16_204_660, 12_880_400, 11_206_550],
        "Unclaimed dividend": [884_212, 862_749, 801_220],
        "Provision for taxation": [9_806_440, 12_118_330, 10_904_610],
    }
    tot_a = [sum(v[i] for v in a.values()) for i in range(3)]
    tot_l = [sum(v[i] for v in l.values()) for i in range(3)]
    l["Trade and other payables"] = [tot_a[i] - tot_l[i] for i in range(3)]
    return a, l


def pl_figures():
    """P&L for Q2 2026, Q2 2025, H1 2026, H1 2025 and FY 2025, FY 2024."""
    p = {
        "Turnover - net": [61_240_310, 52_118_940, 118_905_470, 98_226_315, 205_412_880, 176_330_410],
        "Cost of sales": [-40_812_560, -35_004_215, -79_446_890, -65_331_700, -136_904_330, -119_552_810],
        "Distribution cost": [-5_912_430, -5_206_770, -11_264_980, -9_982_410, -20_418_600, -18_204_330],
        "Finance cost": [-1_302_450, -1_118_330, -2_640_115, -2_284_920, -4_702_330, -4_118_220],
        "Other expenses": [-1_688_120 - LATE, -1_512_600, -3_190_775 - LATE, -2_898_410, -6_014_220, -5_388_410],
        "Other income": [6_914_880, 5_880_410, 13_312_640, 11_206_880, 23_402_110, 20_118_330],
        "Final taxes - levies": [-2_880, -190, -3_115, -4_870, -7_204, -6_116],
    }
    profit = [10_904_440, 9_150_220, 21_486_330, 18_250_400, 37_852_550, 32_104_880]
    gp = [p["Turnover - net"][i] + p["Cost of sales"][i] for i in range(6)]
    s1 = [gp[i] + p["Distribution cost"][i] for i in range(6)]
    s2 = [s1[i] + p["Finance cost"][i] + p["Other expenses"][i] for i in range(6)]
    pbt_ft = [s2[i] + p["Other income"][i] for i in range(6)]
    pbt = [pbt_ft[i] + p["Final taxes - levies"][i] for i in range(6)]
    tax = [profit[i] - pbt[i] for i in range(6)]
    return p, gp, s1, s2, pbt_ft, pbt, tax, profit


OCI = {"gross": [-31_143, 18_000, -62_000, 51_714, 88_514, 41_200], "tax": [9_343, -5_400, 18_600, -15_514, -13_314, -12_360]}


# =====================================================================================  interim (current)

def interim():
    a, l = balance_sheets()
    p, gp, s1, s2, pbt_ft, pbt, tax, profit = pl_figures()
    d = Doc(OUT / "Sutlej_HY2026_draft.pdf", "Half Yearly Financial Statements 2026")
    c = d.c

    # cover
    d.new_page()
    c.setFont("Helvetica-Bold", 16); c.drawString(30, 600, "SUTLEJ AGRO")
    c.drawString(30, 580, "FERTILIZERS LIMITED")
    c.setFont("Helvetica", 11); c.drawString(30, 550, "Half Yearly Financial Statements 2026")
    c.setFont("Helvetica-Oblique", 7.5)
    c.drawString(30, 520, "Fictitious company - test document for TieOut. All names and figures are invented.")

    # company information
    d.new_page()
    d.title("Company Information")
    for k, v in (("BOARD OF DIRECTORS", "Mr Imran Qadir (Chairman), Mr Saad Iqbal (Chief Executive), "
                  "Ms Hina Javed, Mr Tariq Mehmood, Mr Faisal Anwar, Ms Ayesha Rafiq"),
                 ("CHIEF FINANCIAL OFFICER", "Mr Usman Ghani"), ("COMPANY SECRETARY", "Ms Sana Tahir"),
                 ("REGISTERED OFFICE", "Sutlej House, 14 Canal Road, Lahore (fictitious)"),
                 ("AUDITORS", "Ravi & Co., Chartered Accountants (fictitious)"),
                 ("BANKERS", "Habib Metropolitan, Meezan, MCB, Allied, United Bank (sample list)")):
        d.para(k, bold=True, gap=0); d.para(v, gap=6)

    # directors' review
    d.new_page()
    d.title("Directors' Review", "for the period ended June 30, 2026")
    d.para("Dear Shareholders,")
    d.para("On behalf of the Board of Directors, we present the condensed interim financial statements of the "
           "Company for the six month period ended June 30, 2026.")
    d.para("Urea offtake of the Company remained strong during the period on the back of a favourable Kharif "
           "season. Turnover increased to Rs 118.91 billion compared with Rs 98.23 billion in the same period "
           "last year, supported by higher volumes and improved prices.")
    d.para("Profit after tax for the period was Rs 21.54 billion against Rs 18.25 billion last year, "  # E18
           "translating into earnings per share of Rs 16.92 (June 30, 2025: Rs 14.34).")
    d.para("The Board has declared a first interim dividend of Rs 5.00 per share for the year 2026. Cash and "
           "short term investments stood at Rs 147.64 billion at the period end.")
    d.para("The Board acknowledges the dedication of employees and the support of shareholders, dealers and "
           "farmers.")
    d.para("For and on behalf of the Board", gap=2)
    d.para("Saad Iqbal, Chief Executive          Imran Qadir, Chairman", gap=2)
    d.para("Lahore, August 20, 2026")

    # review report
    d.new_page()
    d.title("INDEPENDENT AUDITOR'S REVIEW REPORT")
    d.para("To the members of Sutlej Agro Fertilizers Limited", bold=True)
    d.para("Report on review of Interim Financial Statements", bold=True)
    d.para("Introduction", bold=True, gap=1)
    d.para("We have reviewed the accompanying condensed interim statement of financial position of Sutlej Agro "
           "Fertilizers Limited as at June 30, 2026 and the related condensed interim statement of profit or "
           "loss, condensed interim statement of comprehensive income, condensed interim statement of changes "
           "in equity, and condensed interim statement of cash flows, and notes to the financial statements for "
           "the six month period then ended (here-in-after referred to as the 'interim financial statements'). "
           "Management is responsible for the preparation and presentation of these interim financial "
           "statements in accordance with accounting and reporting standards as applicable in Pakistan for "
           "interim financial reporting. Our responsibility is to express a conclusion on these financial "
           "statements based on our review.")
    d.para("Scope of Review", bold=True, gap=1)
    d.para("We conducted our review in accordance with International Standard on Review Engagements 2410, "
           "'Review of Interim Financial Information Performed by the Independent Auditor of the Entity'. A "
           "review of interim financial statements consists of making inquiries, primarily of persons "
           "responsible for financial and accounting matters, and applying analytical and other review "
           "procedures.")
    d.para("Conclusion", bold=True, gap=1)
    d.para("Based on our review, nothing has come to our attention that causes us to believe that the "  # E13
           "accompanying interim financial statements for the six month period ended June 30, 2025 are not "
           "prepared, in all material respects, in accordance with the accounting and reporting standards as "
           "applicable in Pakistan for interim financial reporting.")
    d.para("Other Matter", bold=True, gap=1)
    d.para("The figures for the three month periods ended June 30, 2026 and June 30, 2025 in the condensed "
           "interim statement of profit or loss and condensed interim statement of comprehensive income have not "
           "been reviewed, as we are required to review only the cumulative figures for the six month period.")
    d.para("The engagement partner on the review resulting in this independent auditor's review report is "
           "Kamran Aziz.")
    d.para("Ravi & Co.", bold=True, gap=0); d.para("Chartered Accountants", gap=0)
    d.para("Lahore", gap=0); d.para("Date: August 18, 2026")                             # E12
    d.para("UDIN: RR202610145Xk9TqLmPa")

    # ---------- statement of financial position (two pages, like the original layout)
    BS_COLS, BS_NOTE = [325, 385], 262
    heads = [["Un-audited", "June 30,", "2026"], ["Audited", "December 31,", "2025"]]
    cur = lambda k: (a.get(k) or l.get(k))[0]
    prv = lambda k: (a.get(k) or l.get(k))[1]

    d.new_page()
    d.title("CONDENSED INTERIM STATEMENT OF FINANCIAL POSITION", "As at June 30, 2026")
    d.table(BS_COLS, heads, [(0, 1)], note_x=BS_NOTE)
    d.row("EQUITY AND LIABILITIES", bold=True)
    d.row("EQUITY AND RESERVES", bold=True)
    d.row("Share capital", [cur("Share capital"), prv("Share capital")], note=4, indent=12)
    d.row("Capital reserves", [cur("Capital reserves"), prv("Capital reserves")], indent=12)
    d.row("Revenue reserves", indent=12)
    d.row("General reserves", [cur("General reserves"), prv("General reserves")], indent=20)
    d.row("Unappropriated profit", [cur("Unappropriated profit"), prv("Unappropriated profit")], indent=20)
    rr = [cur("General reserves") + cur("Unappropriated profit"), prv("General reserves") + prv("Unappropriated profit")]
    d.row("", rr, total=True)
    d.gap(2)
    d.row("Surplus on remeasurement of investments", indent=12)
    d.row("at fair value - net", [cur("Surplus on remeasurement of investments"),
                                  prv("Surplus on remeasurement of investments")], indent=16)
    eq = [sum((a.get(k) or l.get(k))[i] for k in ("Share capital", "Capital reserves", "General reserves",
          "Unappropriated profit", "Surplus on remeasurement of investments")) for i in (0, 1)]
    d.row("", eq, total=True)
    d.gap(4)
    d.row("NON - CURRENT LIABILITIES", bold=True)
    ncl_k = ["Long term borrowings - secured", "Deferred tax liability", "Compensated leave absences"]
    for k in ncl_k:
        d.row(k, [cur(k), prv(k)], note=5 if "borrowings" in k else None, indent=12)
    ncl = [sum(l[k][i] for k in ncl_k) for i in (0, 1)]
    d.row("", ncl, total=True)
    d.gap(4)
    d.row("CURRENT LIABILITIES", bold=True)
    cl_k = ["Current portion of long term borrowings - secured", "Trade and other payables", "Mark-up accrued",
            "Short term borrowings - secured", "Unclaimed dividend", "Provision for taxation"]
    notes_cl = {"Current portion of long term borrowings - secured": 5, "Trade and other payables": 6,
                "Short term borrowings - secured": 8}                                     # E9: should be 7
    for k in cl_k:
        d.row(k, [cur(k), prv(k)], note=notes_cl.get(k), indent=12)
    cl = [sum(l[k][i] for k in cl_k) for i in (0, 1)]
    d.row("", cl, total=True)
    d.gap(8)
    d.row("TOTAL LIABILITIES", [ncl[0] + cl[0], ncl[1] + cl[1]], bold=True, total=True)
    d.gap(6)
    tel = [eq[i] + ncl[i] + cl[i] for i in (0, 1)]
    d.row("TOTAL EQUITY AND LIABILITIES", tel, bold=True, total=True, double=True)
    d.gap(10)
    d.row("CONTINGENCIES AND COMMITMENTS", note=8, bold=True)
    d.shade = ()
    d.gap(10)
    d.para("The annexed notes 1 to 22 form an integral part of these condensed interim financial statements.")  # E11

    d.new_page()
    d.title("CONDENSED INTERIM STATEMENT OF FINANCIAL POSITION", "As at June 30, 2026")
    d.table(BS_COLS, heads, [(0, 1)], note_x=BS_NOTE)
    d.row("ASSETS", bold=True)
    d.row("NON - CURRENT ASSETS", bold=True)
    nca_k = ["Property, plant and equipment", "Intangible assets", "Long term investments",
             "Long term loans and advances", "Long term deposits and prepayments"]
    for k, n in zip(nca_k, (9, None, 10, None, None)):
        d.row(k, [cur(k), prv(k)], note=n, indent=12)
    nca = [sum(a[k][i] for k in nca_k) for i in (0, 1)]
    d.row("", nca, total=True)
    d.gap(4)
    d.row("CURRENT ASSETS", bold=True)
    ca_k = ["Stores, spares and loose tools", "Stock in trade", "Trade debts", "Loans and advances",
            "Deposits and prepayments", "Other receivables", "Short term investments", "Cash and bank balances"]
    shown = {k: [cur(k), prv(k)] for k in ca_k}
    shown["Trade debts"][0] = 18_452_610                                                  # E1 transposition
    shown["Stores, spares and loose tools"][1] = 6_214_880                                # E2 reclass
    shown["Stock in trade"][1] = 4_318_640                                                # E2 reclass
    for k, n in zip(ca_k, (None, 11, 12, None, None, None, 13, 14)):
        d.row(k, shown[k], note=n, indent=12)
    ca = [sum(a[k][i] for k in ca_k) for i in (0, 1)]
    d.row("", ca, total=True)
    d.gap(8)
    d.row("TOTAL ASSETS", [nca[0] + ca[0], nca[1] + ca[1]], bold=True, total=True, double=True)
    d.shade = ()
    d.gap(10)
    d.para("The annexed notes 1 to 22 form an integral part of these condensed interim financial statements.")
    d.signatures()

    # ---------- profit or loss (four columns)
    PL_COLS, PL_NOTE = [224, 272, 334, 387], 156
    plh = [["June 30,", "2026"], ["June 30,", "2025"], ["June 30,", "2026"], ["June 30,", "2025"]]
    q = lambda v: [v[0], v[1], v[2], v[3]]
    d.size = 6.0
    d.new_page()
    d.title("CONDENSED INTERIM STATEMENT OF PROFIT OR LOSS (UN-AUDITED)",
            "For the six month period ended June 30, 2026")
    d.table(PL_COLS, plh, [(0, 1), (2, 3)], note_x=PL_NOTE, shade=(0, 2),
            group=[((0, 1), "Three month period ended"), ((2, 3), "Six month period ended")])
    d.row("Turnover - net", q(p["Turnover - net"]), note=15)
    d.row("Cost of sales", q(p["Cost of sales"]), note=16)
    d.row("GROSS PROFIT", q(gp), bold=True, total=True)
    d.row("Distribution cost", q(p["Distribution cost"]))
    d.row("", q(s1), total=True)
    d.gap(3)
    d.row("Finance cost", q(p["Finance cost"]))
    d.row("Other expenses", q(p["Other expenses"]))
    d.row("", q(s2), total=True)
    d.gap(3)
    d.row("Other income", q(p["Other income"]))
    d.row("PROFIT BEFORE INCOME TAX AND FINAL TAX", q(pbt_ft), bold=True, total=True)
    d.row("Final taxes - levies", q(p["Final taxes - levies"]))
    d.row("PROFIT BEFORE INCOME TAX", q(pbt), bold=True, total=True)
    d.row("Provision for taxation", q(tax), note=17)
    shown_profit = q(profit)
    shown_profit[0] += 1_000                                                              # E3
    d.row("PROFIT FOR THE PERIOD", shown_profit, bold=True, total=True, double=True)
    d.gap(4)
    eps = [f"{v / SHARES:.2f}" for v in profit[:4]]
    eps[2] = f"{(profit[2] + LATE) / SHARES:.2f}"                                         # E5 stale EPS
    d.row("Earnings per share - basic and diluted", indent=0)
    d.row("(Rupees)", eps, bold=True, double=True)
    d.shade = ()
    d.gap(10)
    d.para("The annexed notes 1 to 22 form an integral part of these condensed interim financial statements.")
    d.signatures()

    # ---------- comprehensive income
    d.new_page()
    d.title("CONDENSED INTERIM STATEMENT OF COMPREHENSIVE INCOME (UN-AUDITED)",
            "For the six month period ended June 30, 2026")
    d.table(PL_COLS, plh, [(0, 1), (2, 3)], shade=(0, 2),
            group=[((0, 1), "Three month period ended"), ((2, 3), "Six month period ended")])
    oci_profit = q(profit)
    oci_profit[2] += LATE                                                                 # E4 stale profit
    d.row("Profit for the period", oci_profit)
    d.gap(4)
    d.row("Other comprehensive income:", bold=True)
    d.row("Items that will not be subsequently reclassified to", indent=0)
    d.row("profit or loss:", indent=0)
    d.row("(Deficit) / surplus on remeasurement of investments", indent=8)
    d.row("at fair value through OCI", q(OCI["gross"]), indent=12)
    d.row("Related deferred tax", q(OCI["tax"]), indent=8)
    net = [OCI["gross"][i] + OCI["tax"][i] for i in range(4)]
    d.row("Other comprehensive (loss)/income - net of tax", net, total=True)
    d.gap(4)
    d.row("Total comprehensive income", [oci_profit[i] + net[i] for i in range(4)], bold=True,
          total=True, double=True)
    d.shade = ()
    d.gap(10)
    d.para("The annexed notes 1 to 22 form an integral part of these condensed interim financial statements.")
    d.signatures()

    d.size = 6.4
    # ---------- changes in equity
    soce(d, interim=True, profit=profit, net=net)

    # ---------- cash flows
    cf = cash_flow_figures(a, l, profit, pbt)
    d.new_page()
    d.title("CONDENSED INTERIM STATEMENT OF CASH FLOWS (UN-AUDITED)",
            "For the six month period ended June 30, 2025")                               # E14
    d.table(BS_COLS, [["June 30,", "2026"], ["June 30,", "2025"]], [(0, 1)], note_x=BS_NOTE)
    d.row("CASH FLOWS FROM OPERATING ACTIVITIES", bold=True)
    d.row("Cash generated from operations", cf["cgo"], note=18, indent=8)
    fc_paid = list(cf["fc_paid"]); fc_shown = [fc_paid[0], -fc_paid[1]]                   # E16 sign dropped
    d.row("Finance cost paid", fc_shown, indent=8)
    d.row("Income taxes paid", cf["tax_paid"], indent=8)
    d.row("Levies paid", cf["levies"], indent=8)
    d.row("", [cf["fc_paid"][i] + cf["tax_paid"][i] + cf["levies"][i] for i in (0, 1)], total=True)
    d.row("Net cash generated from operating activities", cf["op"], total=True, indent=8)
    d.gap(4)
    d.row("CASH FLOWS FROM INVESTING ACTIVITIES", bold=True)
    for k in ("Fixed capital expenditure", "Proceeds from disposal of property, plant and equipment",
              "Long term investments - net", "Long term loans and advances - net", "Short term investments - net",
              "Interest received", "Dividend received"):
        d.row(k, cf["inv"][k], indent=8)
    d.row("Net cash used in investing activities", cf["inv_tot"], total=True, indent=8)
    d.gap(4)
    d.row("CASH FLOWS FROM FINANCING ACTIVITIES", bold=True)
    d.row("Long term financing:", indent=8)
    d.row("Draw-downs", cf["draw"], indent=14)
    d.row("Repayments", cf["repay"], indent=14)
    d.row("Dividend paid", cf["div_paid"], indent=8)
    d.row("Net cash used in financing activities", cf["fin_tot"], total=True, indent=8)
    d.row("Net (decrease) / increase in cash and cash equivalents", cf["net"], total=True)
    d.gap(4)
    d.row("Cash and cash equivalents at beginning of the period", cf["open"], bold=True)
    d.row("Effect of exchange rate changes", cf["fx"])
    d.row("Cash and cash equivalents at end of the period", cf["close"], bold=True, total=True)
    d.gap(4)
    d.row("CASH AND CASH EQUIVALENTS", bold=True)
    cb = list(cf["cash_bank"]); cb[0] = 4_876_415                                        # E17 typo
    d.row("Cash and bank balances", cb, indent=8)
    d.row("Short term borrowings - secured", cf["stb"], indent=8)
    d.row("Short term highly liquid investments", cf["liquid"], indent=8)
    d.row("", cf["close"], total=True, double=True)
    d.shade = ()
    d.gap(8)
    d.para("The annexed notes 1 to 22 form an integral part of these condensed interim financial statements.")
    d.signatures()

    notes_interim(d, a, l, p, tax, profit, pbt, pbt_ft, cf)
    d.new_page()
    c.setFont("Helvetica-Bold", 12); c.drawString(30, 600, "SUTLEJ AGRO FERTILIZERS LIMITED")
    c.setFont("Helvetica", 8); c.drawString(30, 580, "Sutlej House, 14 Canal Road, Lahore (fictitious)")
    d.save()


def cash_flow_figures(a, l, profit, pbt):
    """Six-month cash flows 2026 and 2025, consistent with the balance sheets."""
    cf = {
        "fc_paid": [-2_731_903, -2_198_770], "tax_paid": [-23_118_480, -19_806_330], "levies": [-3_115, -4_870],
        "inv": {
            "Fixed capital expenditure": [-4_920_330, -3_884_120],
            "Proceeds from disposal of property, plant and equipment": [51_050, 38_400],
            "Long term investments - net": [-760_000, -1_204_300],
            "Long term loans and advances - net": [-117_500, -64_210],
            "Short term investments - net": [-4_398_800, -2_115_600],
            "Interest received": [6_604_880, 5_402_310],
            "Dividend received": [6_104_330, 5_120_440],
        },
        "draw": [17_000_000, 12_000_000], "repay": [-4_000_000, -7_500_000],
        "div_paid": [-15_248_537, -16_480_110], "fx": [-118_404, -96_220],
    }
    cf["inv_tot"] = [sum(v[i] for v in cf["inv"].values()) for i in (0, 1)]
    cf["fin_tot"] = [cf["draw"][i] + cf["repay"][i] + cf["div_paid"][i] for i in (0, 1)]
    # closing cash and cash equivalents from the balance sheet; liquid investments = term deposits (note 13)
    liquid = [98_450_000, 84_206_300]
    cash_bank = [a["Cash and bank balances"][0], 5_402_880]
    stb = [-l["Short term borrowings - secured"][0], -10_884_310]
    close = [cash_bank[i] + stb[i] + liquid[i] for i in (0, 1)]
    open_ = [a["Cash and bank balances"][1] - l["Short term borrowings - secured"][1] + 91_200_000, 84_118_430]
    # operating cash flow is the balancing figure, then cash generated from operations
    net = [close[i] - open_[i] - cf["fx"][i] for i in (0, 1)]
    op = [net[i] - cf["inv_tot"][i] - cf["fin_tot"][i] for i in (0, 1)]
    cgo = [op[i] - cf["fc_paid"][i] - cf["tax_paid"][i] - cf["levies"][i] for i in (0, 1)]
    cf.update(cash_bank=cash_bank, stb=stb, liquid=liquid, close=close, open=open_, net=net, op=op, cgo=cgo)
    return cf


def soce(d, interim, profit, net):
    cols = [196, 228, 260, 304, 346, 390]
    heads = [["Share", "capital"], ["Capital", "reserves"], ["General", "reserves"], ["Unappropriated", "profit"],
             ["Surplus on", "investments", "at FVOCI"], ["Total"]]
    d.new_page()
    if interim:
        d.title("CONDENSED INTERIM STATEMENT OF CHANGES IN EQUITY (UN-AUDITED)",
                "For the six month period ended June 30, 2026")
    else:
        d.title("STATEMENT OF CHANGES IN EQUITY", "For the year ended December 31, 2025")
    c = d.c
    d.cols, d.note_x, d.shade = cols, None, ()
    c.setFont("Helvetica-Bold", 5.8)
    for x, h in zip(cols, heads):
        for k, t in enumerate(h):
            c.drawCentredString(x - 18, d.y - (k + 3 - len(h)) * 7, t)
    d.y -= 24
    c.drawCentredString(250, d.y, "(Rupees '000)")
    d.y -= 14

    def r(label, v, bold=False, total=False):
        vals = list(v) + ([None] if all(x is None for x in v) else [sum(x for x in v if x)])
        d.row(label, vals, bold=bold, total=total, size=5.4)

    def r_raw(label, vals, bold=False, total=False):
        d.row(label, vals, bold=bold, total=total, size=5.4)

    o25 = 36_200
    if interim:
        start = [12_725_000, 1_850_000, 6_500_000, 58_400_000, 380_500]
        r("Balance as at January 1, 2025 (Audited)", start, bold=True)
        r("Profit for the period", [0, 0, 0, profit[3], 0])
        r("Other comprehensive income - net of tax", [0, 0, 0, 0, o25])
        r("", [0, 0, 0, profit[3], o25], total=True)
        r("Distributions:", [None] * 5)
        r("Final dividend 2024: Rs 9.00 per share", [0, 0, 0, -11_452_500, 0])
        r("First interim dividend 2025: Rs 4.00 per share", [0, 0, 0, -5_090_000, 0])
        r("", [0, 0, 0, -16_542_500, 0], total=True)
        mid = [12_725_000, 1_850_000, 6_500_000, 58_400_000 + profit[3] - 16_542_500, 380_500 + o25]
        r("Balance as at June 30, 2025 (Un-audited)", mid, bold=True, total=True)
        d.gap(6)
        start = [12_725_000, 1_850_000, 6_500_000, 73_347_550, 455_700]
        r("Balance as at January 1, 2026 (Audited)", start, bold=True)
        r("Profit for the period", [0, 0, 0, profit[2], 0])
        r("Other comprehensive loss - net of tax", [0, 0, 0, 0, net[2]])
        r("", [0, 0, 0, profit[2], net[2]], total=True)
        r("Distributions:", [None] * 5)
        r("Final dividend 2025: Rs 7.00 per share", [0, 0, 0, -8_907_500, 0])
        r_raw("First interim dividend 2026: Rs 5.00 per share", [0, 0, 0, -6_362_500, 0, -6_326_500])  # E8
        r("", [0, 0, 0, -15_270_000, 0], total=True)
        end = [12_725_000, 1_850_000, 6_500_000, 73_347_550 + profit[2] - 15_270_000, 455_700 + net[2]]
        r("Balance as at June 30, 2026 (Un-audited)", end, bold=True, total=True)
    else:
        start = [12_725_000, 1_850_000, 6_500_000, 43_901_620, 341_660]
        r("Balance as at January 1, 2024", start, bold=True)
        r("Profit for the year", [0, 0, 0, profit[5], 0])
        r("Other comprehensive income - net of tax", [0, 0, 0, 0, 38_840])
        r("", [0, 0, 0, profit[5], 38_840], total=True)
        r("Distributions:", [None] * 5)
        r("Final dividend 2023: Rs 8.00 per share", [0, 0, 0, -10_180_000, 0])
        r("Interim dividends 2024: Rs 6.00 per share", [0, 0, 0, -7_426_500, 0])
        r("", [0, 0, 0, -17_606_500, 0], total=True)
        r("Balance as at December 31, 2024", [12_725_000, 1_850_000, 6_500_000, 58_400_000, 380_500], bold=True,
          total=True)
        d.gap(6)
        r("Balance as at January 1, 2025", [12_725_000, 1_850_000, 6_500_000, 58_400_000, 380_500], bold=True)
        r("Profit for the year", [0, 0, 0, profit[4], 0])
        r("Other comprehensive income - net of tax", [0, 0, 0, 0, 75_200])
        r("", [0, 0, 0, profit[4], 75_200], total=True)
        r("Distributions:", [None] * 5)
        r("Final dividend 2024: Rs 9.00 per share", [0, 0, 0, -11_452_500, 0])
        r("Interim dividends 2025: Rs 9.00 per share", [0, 0, 0, -11_452_500, 0])
        r("", [0, 0, 0, -22_905_000, 0], total=True)
        r("Balance as at December 31, 2025", [12_725_000, 1_850_000, 6_500_000, 73_347_550, 455_700], bold=True,
          total=True)
    d.gap(10)
    if interim:
        d.para("The annexed notes 1 to 22 form an integral part of these condensed interim financial statements.")
    else:
        d.para("The annexed notes 1 to 16 form an integral part of these financial statements.")
    d.signatures()


def notes_interim(d, a, l, p, tax, profit, pbt, pbt_ft, cf):
    NOTE_HEAD = "NOTES TO THE CONDENSED INTERIM FINANCIAL STATEMENTS"
    SUB = "For the six month period ended June 30, 2026"
    COLS, NX = [325, 385], 262
    bsh = [["Un-audited", "June 30,", "2026"], ["Audited", "December 31,", "2025"]]
    plh = [["Six month period ended", "June 30,", "2026"], ["", "June 30,", "2025"]]

    def page():
        d.new_page()
        d.title(NOTE_HEAD, SUB)

    def need(h):
        if d.y < 90 + h:
            page()

    def tab(heads=bsh):
        d.table(COLS, heads, [(0, 1)], note_x=NX)

    page()
    d.note_head("1.", "THE COMPANY AND ITS OPERATIONS")
    d.para("1.1  Sutlej Agro Fertilizers Limited (the Company) is a public company incorporated in Pakistan under the "
           "Companies Act, 2017 and its shares are listed on the Pakistan Stock Exchange. The principal activity of "
           "the Company is manufacturing, purchasing and marketing of fertilizers and chemicals. The registered "
           "office of the Company is situated in Lahore (all details fictitious). Details of the authorised share "
           "capital are disclosed in note 5.", x=52, width=320)                                       # E19
    d.note_head("2.", "STATEMENT OF COMPLIANCE")
    d.para("These condensed interim financial statements have been prepared in accordance with the accounting and "
           "reporting standards as applicable in Pakistan for interim financial reporting, comprising IAS 34, "
           "Interim Financial Reporting, and the provisions of and directives issued under the Companies Act, 2017.",
           x=52, width=320)
    d.para("These condensed interim financial statements do not include all of the information required for full "
           "annual financial statements and should be read in conjunction with the annual audited financial "
           "statements for the year ended December 31, 2025.", x=52, width=320)
    d.note_head("3.", "MATERIAL ACCOUNTING POLICIES AND ESTIMATES")
    d.para("The accounting policies, judgements and estimates adopted in preparing these condensed interim "
           "financial statements are the same as those applied in the annual financial statements for the year "
           "ended December 31, 2025.", x=52, width=320)
    need(120)
    tab()
    d.note_head("4.", "SHARE CAPITAL")
    d.row("Issued, subscribed and paid up capital", bold=True)
    d.row("Ordinary shares of Rs 10 each issued for cash", [4_240_000, 4_240_000], indent=8)
    d.row("Ordinary shares issued as fully paid bonus shares", [8_485_000, 8_485_000], indent=8)
    d.row("", [12_725_000, 12_725_000], total=True)

    page()
    tab()
    d.note_head("5.", "LONG TERM BORROWINGS - SECURED")
    d.row("5.1  Long term borrowings comprise:", bold=True)
    d.row("Conventional borrowings", [32_000_000, 25_500_000], indent=8)
    d.row("Islamic borrowings", [19_000_000, 12_500_000], indent=8)
    d.row("", [51_000_000, 38_000_000], total=True)
    d.row("Less: current portion shown under current liabilities", [-8_500_000, -7_000_000], indent=8)
    d.row("", [42_500_000, 31_000_000], total=True)
    d.gap(6)
    d.row("5.2  Movement during the period / year is as follows:", bold=True)
    d.row("Opening balance", [38_000_000, 33_500_000], indent=8)
    d.row("Draw-downs during the period / year", [17_000_000, 12_000_000], indent=8)
    d.row("Repayments during the period / year", [-4_000_000, -7_500_000], indent=8)
    d.row("Closing balance", [51_000_000, 38_000_000], note="5.2.1", total=True, indent=8)
    d.shade = ()
    d.gap(4)
    d.para("5.2.1  These borrowings are secured by a first pari passu charge over present and future fixed assets of "
           "the Company with a 25% margin, and by the lien on deposits referred to in note 6.3. They carry mark-up "  # E10
           "at 6 month KIBOR plus 0.10% to 0.35% per annum and are repayable up to December 2032.", x=30, width=345)
    need(170)
    tab()
    d.note_head("6.", "TRADE AND OTHER PAYABLES")
    pay = l["Trade and other payables"]
    items = [("Creditors", [21_004_310, 19_885_140]), ("Accrued liabilities", [9_882_760, 11_204_330]),
             ("Advances from customers", [38_420_110, 29_806_550]), ("Sales tax payable", [2_114_060, 3_018_870]),
             ("Workers' profit participation fund", [3_512_400, 6_204_180])]
    items.append(("Other payables", [pay[i] - sum(v[i] for _, v in items) for i in (0, 1)]))
    for k, v in items:
        d.row(k, v, note="6.1" if k.startswith("Workers") else ("6.2" if k == "Other payables" else None), indent=8)
    d.row("", pay[:2], total=True, double=True)
    d.shade = ()
    d.gap(4)
    d.para("6.1  The allocation to the workers' profit participation fund for the period has been made at 5% of "
           "profit before tax in accordance with the Companies Profits (Workers' Participation) Act, 1968.",
           x=30, width=345)
    d.para("6.2  Other payables include Rs 1,204,330 thousand (December 31, 2025: Rs 1,118,600 thousand) payable to "
           "dealers in respect of retained security deposits.", x=30, width=345)

    page()
    tab()
    d.note_head("7.", "SHORT TERM BORROWINGS - SECURED")
    stb = l["Short term borrowings - secured"]
    d.row("Conventional borrowings", [10_604_660, 8_412_300], note="7.1", indent=8)
    d.row("Islamic borrowings", [stb[0] - 10_604_660, stb[1] - 8_412_300], note="7.2", indent=8)
    d.row("", stb[:2], total=True, double=True)
    d.shade = ()
    d.gap(4)
    d.para("7.1  These represent running finance facilities from commercial banks of Rs 38,500,000 thousand "
           "(December 31, 2025: Rs 34,000,000 thousand), secured by hypothecation of current assets.",
           x=30, width=345)
    d.para("7.2  These represent Islamic finance facilities under Musharaka and Istisna arrangements.",
           x=30, width=345)
    d.note_head("8.", "CONTINGENCIES AND COMMITMENTS")
    d.para("8.1  Contingencies", bold=True, gap=1)
    d.para("There is no material change in the status of contingencies as reported in the annual financial "
           "statements for the year ended December 31, 2025, except that guarantees issued by banks on behalf of "
           "the Company amount to Rs 1,804,220 thousand (December 31, 2025: Rs 1,622,140 thousand).",
           x=30, width=345)
    need(80)
    tab()
    d.row("8.2  Commitments in respect of:", bold=True)
    d.row("Capital expenditure", [3_415_220, 2_880_140], indent=8)
    d.row("Letters of credit for purchase of raw material and spares", [1_902_660, 2_450_330], indent=8)
    d.row("", [5_317_880, 5_330_470], total=True)

    page()
    tab()
    d.note_head("9.", "PROPERTY, PLANT AND EQUIPMENT")
    d.row("Operating fixed assets", [55_904_710, 55_210_480], note="9.1", indent=8)
    d.row("Capital work in progress", [6_513_790, 5_714_820], note="9.2", indent=8)
    d.row("", a["Property, plant and equipment"][:2], total=True, double=True)
    d.gap(4)
    d.row("9.1  Operating fixed assets", bold=True)
    d.row("Opening written down value", [55_210_480, 52_118_600], indent=8)
    d.row("Additions during the period / year", [4_120_330, 9_804_200], indent=8)
    d.row("Disposals during the period / year - at written down value", [-38_610, -122_920], indent=8)
    d.row("Depreciation for the period / year", [-3_307_490, -6_589_400], indent=8)            # E15 (was 3,387,490)
    d.row("Closing written down value", [55_904_710, 55_210_480], total=True, indent=8)
    d.shade = ()
    d.gap(4)
    d.para("9.2  Additions to capital work in progress during the period amounted to Rs 799,000 thousand "
           "(December 31, 2025: Rs 2,104,500 thousand) relating mainly to the urea plant efficiency project.",
           x=30, width=345)
    need(120)
    tab()
    d.note_head("10.", "LONG TERM INVESTMENTS")
    d.row("Investment in subsidiary - at cost", [12_400_000, 12_400_000], indent=8)
    d.row("Investments in associates - at cost", [18_250_000, 18_250_000], indent=8)
    d.row("Investments at fair value through OCI", [2_112_301, 2_155_700], indent=8)       # T1 rounding
    d.row("Term deposit receipts", [5_887_700, 5_084_300], indent=8)
    d.row("", a["Long term investments"][:2], total=True, double=True)

    page()
    tab()
    d.note_head("11.", "STOCK IN TRADE")
    d.row("Raw materials", [2_104_330, 1_402_210], indent=8)
    d.row("Packing material", [312_560, 288_040], indent=8)
    d.row("Finished goods", [7_456_330, 2_628_390], indent=8)
    d.row("", [9_873_220, 4_318_640], total=True, double=True)
    d.gap(4)
    d.note_head("12.", "TRADE DEBTS")
    d.row("Considered good:", bold=True)
    d.row("Secured", [9_812_400, 8_104_300], indent=8)
    d.row("Unsecured", [8_613_210, 7_210_580], indent=8)
    d.row("", [18_425_610, 15_314_880], total=True)
    d.row("Considered doubtful", [214_560, 198_230], indent=8)
    d.row("", [18_640_170, 15_513_110], total=True)
    d.row("Less: allowance for expected credit losses", [-214_560, -198_230], indent=8)
    d.row("", [18_425_610, 15_314_880], total=True, double=True)
    d.gap(4)
    d.note_head("13.", "SHORT TERM INVESTMENTS")
    d.row("Term deposits with banks", [98_450_000, 91_200_000], note="13.1", indent=8)
    d.row("Market treasury bills", [44_400_000, 40_000_600], indent=8)
    d.row("", a["Short term investments"][:2], total=True, double=True)
    d.shade = ()
    d.gap(4)
    d.para("13.1  These carry profit at 9.85% to 11.20% per annum and mature within three months.",
           x=30, width=345)
    need(110)
    tab()
    d.note_head("14.", "CASH AND BANK BALANCES")
    d.row("Cash in hand", [3_215, 2_870], indent=8)
    d.row("Balances with banks on current accounts", [1_104_800, 1_880_200], indent=8)
    d.row("Balances with banks on deposit accounts", [3_678_400, 5_020_200], indent=8)
    d.row("", a["Cash and bank balances"][:2], total=True, double=True)

    # ---------- P&L notes (six month columns)
    page()
    tab(plh)
    d.note_head("15.", "TURNOVER - NET")
    d.row("Gross sales:", bold=True)
    d.row("Urea - own manufactured", [121_340_220, 100_220_410], indent=8)
    d.row("Imported fertilizers", [12_804_150, 9_860_320], indent=8)
    d.row("Others", [1_066_380, 905_135], indent=8)
    d.row("", [135_210_750, 110_985_865], total=True)
    d.row("Less: sales tax", [-14_860_200, -11_440_210], indent=8)
    d.row("Less: trade discounts", [-1_445_080, -1_319_340], indent=8)
    d.row("", [p["Turnover - net"][2], p["Turnover - net"][3]], total=True, double=True)
    d.gap(4)
    d.note_head("16.", "COST OF SALES")
    own = [("Raw materials consumed", [38_410_220, 32_804_110]), ("Fuel and power", [14_802_330, 12_904_560]),
           ("Chemicals and supplies", [1_204_880, 1_018_240]),
           ("Salaries, wages and benefits", [8_960_410, 7_884_300]), ("Depreciation", [3_387_490, 3_204_110]),
           ("Repairs and maintenance", [2_104_300, 1_806_420]), ("Other expenses", [1_933_140, 1_660_870])]
    for k, v in own:
        d.row(k, v, indent=8)
    mfg = [sum(v[i] for _, v in own) for i in (0, 1)]
    d.row("Manufacturing cost", mfg, total=True)
    d.row("Opening stock of finished goods", [2_628_390, 2_204_660], indent=8)
    d.row("Closing stock of finished goods", [-7_456_330, -3_118_420], indent=8)
    own_cost = [mfg[0] + 2_628_390 - 7_456_330, mfg[1] + 2_204_660 - 3_118_420]
    d.row("Cost of sales - own manufactured product", own_cost, total=True)
    purch = [-p["Cost of sales"][2] - own_cost[0], -p["Cost of sales"][3] - own_cost[1]]
    d.row("Cost of sales - purchased fertilizers", purch, indent=8)
    d.row("", [-p["Cost of sales"][2], -p["Cost of sales"][3]], total=True, double=True)

    page()
    tab(plh)
    d.note_head("17.", "PROVISION FOR TAXATION")
    cur_t = [-tax[2] - 340_210 + 118_400, -tax[3] - 288_640 + 96_220]
    d.row("Current tax - for the period", cur_t, indent=8)
    d.row("Current tax - prior years", [-118_400, -96_220], indent=8)
    d.row("Deferred tax", [340_210, 288_640], indent=8)
    d.row("", [-tax[2], -tax[3]], total=True, double=True)
    d.gap(4)
    d.note_head("18.", "CASH GENERATED FROM OPERATIONS")
    pbt_used = [pbt_ft[2] + LATE, pbt_ft[3]]                                                # E6 stale PBT
    d.row("Profit before income tax and final tax", pbt_used, indent=8)
    adj = [("Depreciation", [3_387_490, 3_204_110]), ("Amortisation", [25_000, 25_000]),
           ("Provision for compensated leave absences", [98_410, 91_220]), ("Finance cost", [2_640_115, 2_284_920]),
           ("Gain on disposal of property, plant and equipment", [-12_440, -9_880]),
           ("Dividend income", [-6_104_330, -5_120_440]), ("Interest income", [-6_880_210, -5_610_330]),
           ("Exchange loss", [118_404, 96_220])]
    d.row("Adjustments for:", indent=8)
    for k, v in adj:
        d.row(k, v, indent=14)
    adj_t = [sum(v[i] for _, v in adj) for i in (0, 1)]
    d.row("", adj_t, total=True)
    d.row("Changes in working capital:", indent=8)
    wc_other = [("(Increase) in stores, spares and loose tools", [-160_230, -204_880]),
                ("(Increase) in stock in trade", [-5_554_580, -2_104_660]),
                ("(Increase) in trade debts", None),
                ("(Increase) in loans, advances, deposits and prepayments", [-464_750, -188_410]),
                ("(Increase) in other receivables", [-522_070, -316_880]),
                ("Increase in trade and other payables", None)]
    base = [pbt_used[i] + adj_t[i] for i in (0, 1)]
    wc_true = [cf["cgo"][i] - base[i] for i in (0, 1)]
    td = [-3_110_730, -1_984_220]
    known = [sum(v[i] for _, v in wc_other if v) + td[i] for i in (0, 1)]
    pay_mv = [wc_true[i] - known[i] for i in (0, 1)]
    for k, v in wc_other:
        if k.startswith("(Increase) in trade debts"):
            v = [td[0] - 40_000, td[1]]                         # E7 line updated later, subtotal not
        elif k.startswith("Increase in trade"):
            v = pay_mv
        d.row(k, v, indent=14)
    d.row("", wc_true, total=True)
    d.row("", cf["cgo"], total=True, double=True)
    d.shade = ()

    page()
    d.note_head("19.", "TRANSACTIONS WITH RELATED PARTIES")
    d.para("Related parties comprise the subsidiary, associates, directors, key management personnel and "
           "post-employment benefit funds. Transactions during the period were as follows:", x=52, width=320)
    tab(plh)
    d.row("Subsidiary - purchase of electricity", [1_204_330, 1_102_210], indent=8)
    d.row("Associates - dividend received", [3_804_120, 3_210_040], indent=8)
    d.row("Key management personnel - remuneration", [412_880, 368_450], indent=8)
    d.row("Contributions to post-employment benefit funds", [512_330, 488_210], indent=8)
    d.shade = ()
    d.gap(6)
    d.note_head("20.", "DATE OF AUTHORISATION FOR ISSUE")
    d.para("These condensed interim financial statements were authorised for issue by the Board of Directors of "
           "the Company on August 20, 2026.", x=52, width=320)
    d.note_head("21.", "GENERAL")
    d.para("Figures have been rounded off to the nearest thousand rupees unless otherwise stated. Corresponding "
           "figures have been rearranged and reclassified, wherever necessary, for better presentation; however, "
           "no significant reclassifications were made.", x=52, width=320)
    d.signatures()


# =====================================================================================  annual (prior year)

def annual():
    a, l = balance_sheets()
    p, gp, s1, s2, pbt_ft, pbt, tax, profit = pl_figures()
    d = Doc(OUT / "Sutlej_AR2025_audited.pdf", "Annual Report 2025")
    c = d.c
    d.new_page()
    c.setFont("Helvetica-Bold", 16); c.drawString(30, 600, "SUTLEJ AGRO")
    c.drawString(30, 580, "FERTILIZERS LIMITED")
    c.setFont("Helvetica", 11); c.drawString(30, 550, "Annual Report 2025 - Financial Statements")
    c.setFont("Helvetica-Oblique", 7.5)
    c.drawString(30, 520, "Fictitious company - test document for TieOut. All names and figures are invented.")

    d.new_page()
    d.title("INDEPENDENT AUDITOR'S REPORT")
    d.para("To the members of Sutlej Agro Fertilizers Limited", bold=True)
    d.para("Report on the Audit of the Financial Statements", bold=True)
    d.para("Opinion", bold=True, gap=1)
    d.para("We have audited the annexed financial statements of Sutlej Agro Fertilizers Limited (the Company), "
           "which comprise the statement of financial position as at December 31, 2025, and the statement of "
           "profit or loss, the statement of comprehensive income, the statement of changes in equity, the "
           "statement of cash flows for the year then ended, and notes to the financial statements, including "
           "material accounting policy information and other explanatory information.")
    d.para("In our opinion and to the best of our information and according to the explanations given to us, the "
           "statement of financial position, the statement of profit or loss, the statement of comprehensive "
           "income, the statement of changes in equity and the statement of cash flows together with the notes "
           "forming part thereof conform with the accounting and reporting standards as applicable in Pakistan "
           "and give a true and fair view of the state of the Company's affairs as at December 31, 2025 and of the "
           "profit, other comprehensive income, the changes in equity and its cash flows for the year then ended.")
    d.para("Basis for Opinion", bold=True, gap=1)
    d.para("We conducted our audit in accordance with International Standards on Auditing (ISAs) as applicable in "
           "Pakistan. We are independent of the Company in accordance with the International Ethics Standards "
           "Board for Accountants' Code of Ethics for Professional Accountants as adopted by the Institute of "
           "Chartered Accountants of Pakistan.")
    d.para("The engagement partner on the audit resulting in this independent auditor's report is Kamran Aziz.")
    d.para("Ravi & Co.", bold=True, gap=0); d.para("Chartered Accountants", gap=0)
    d.para("Lahore", gap=0); d.para("Date: February 24, 2026")

    COLS, NX = [325, 385], 262
    heads = [["2025"], ["2024"]]
    d.new_page()
    d.title("STATEMENT OF FINANCIAL POSITION", "As at December 31, 2025")
    d.table(COLS, heads, [(0, 1)], note_x=NX)
    v = lambda k: [(a.get(k) or l.get(k))[1], (a.get(k) or l.get(k))[2]]
    d.row("EQUITY AND LIABILITIES", bold=True)
    d.row("EQUITY AND RESERVES", bold=True)
    d.row("Share capital", v("Share capital"), note=4, indent=12)
    d.row("Capital reserves", v("Capital reserves"), indent=12)
    d.row("Revenue reserves", indent=12)
    d.row("General reserves", v("General reserves"), indent=20)
    d.row("Unappropriated profit", v("Unappropriated profit"), indent=20)
    d.row("", [v("General reserves")[i] + v("Unappropriated profit")[i] for i in (0, 1)], total=True)
    d.gap(2)
    d.row("Surplus on remeasurement of investments", indent=12)
    d.row("at fair value - net", v("Surplus on remeasurement of investments"), indent=16)
    eq = [sum(v(k)[i] for k in ("Share capital", "Capital reserves", "General reserves", "Unappropriated profit",
                                "Surplus on remeasurement of investments")) for i in (0, 1)]
    d.row("", eq, total=True)
    d.gap(4)
    d.row("NON - CURRENT LIABILITIES", bold=True)
    ncl_k = ["Long term borrowings - secured", "Deferred tax liability", "Compensated leave absences"]
    for k in ncl_k:
        d.row(k, v(k), note=5 if "borrowings" in k else None, indent=12)
    ncl = [sum(v(k)[i] for k in ncl_k) for i in (0, 1)]
    d.row("", ncl, total=True)
    d.gap(4)
    d.row("CURRENT LIABILITIES", bold=True)
    cl_k = ["Current portion of long term borrowings - secured", "Trade and other payables", "Mark-up accrued",
            "Short term borrowings - secured", "Unclaimed dividend", "Provision for taxation"]
    nts = {"Current portion of long term borrowings - secured": 5, "Trade and other payables": 6,
           "Short term borrowings - secured": 7}
    for k in cl_k:
        d.row(k, v(k), note=nts.get(k), indent=12)
    cl = [sum(v(k)[i] for k in cl_k) for i in (0, 1)]
    d.row("", cl, total=True)
    d.gap(8)
    d.row("TOTAL LIABILITIES", [ncl[i] + cl[i] for i in (0, 1)], bold=True, total=True)
    d.gap(6)
    d.row("TOTAL EQUITY AND LIABILITIES", [eq[i] + ncl[i] + cl[i] for i in (0, 1)], bold=True, total=True,
          double=True)
    d.gap(10)
    d.row("CONTINGENCIES AND COMMITMENTS", note=8, bold=True)
    d.shade = ()
    d.gap(10)
    d.para("The annexed notes 1 to 16 form an integral part of these financial statements.")

    d.new_page()
    d.title("STATEMENT OF FINANCIAL POSITION", "As at December 31, 2025")
    d.table(COLS, heads, [(0, 1)], note_x=NX)
    d.row("ASSETS", bold=True)
    d.row("NON - CURRENT ASSETS", bold=True)
    nca_k = ["Property, plant and equipment", "Intangible assets", "Long term investments",
             "Long term loans and advances", "Long term deposits and prepayments"]
    for k, n in zip(nca_k, (9, None, 10, None, None)):
        d.row(k, v(k), note=n, indent=12)
    nca = [sum(v(k)[i] for k in nca_k) for i in (0, 1)]
    d.row("", nca, total=True)
    d.gap(4)
    d.row("CURRENT ASSETS", bold=True)
    ca_k = ["Stores, spares and loose tools", "Stock in trade", "Trade debts", "Loans and advances",
            "Deposits and prepayments", "Other receivables", "Short term investments", "Cash and bank balances"]
    for k, n in zip(ca_k, (None, 11, 12, None, None, None, 13, 14)):
        d.row(k, v(k), note=n, indent=12)
    ca = [sum(v(k)[i] for k in ca_k) for i in (0, 1)]
    d.row("", ca, total=True)
    d.gap(8)
    d.row("TOTAL ASSETS", [nca[i] + ca[i] for i in (0, 1)], bold=True, total=True, double=True)
    d.shade = ()
    d.gap(10)
    d.para("The annexed notes 1 to 16 form an integral part of these financial statements.")
    d.signatures()

    d.new_page()
    d.title("STATEMENT OF PROFIT OR LOSS", "For the year ended December 31, 2025")
    d.table(COLS, heads, [(0, 1)], note_x=NX)
    yr = lambda vv: [vv[4], vv[5]]
    d.row("Turnover - net", yr(p["Turnover - net"]), note=15)
    d.row("Cost of sales", yr(p["Cost of sales"]), note=16)
    d.row("GROSS PROFIT", yr(gp), bold=True, total=True)
    d.row("Distribution cost", yr(p["Distribution cost"]))
    d.row("", yr(s1), total=True)
    d.row("Finance cost", yr(p["Finance cost"]))
    d.row("Other expenses", yr(p["Other expenses"]))
    d.row("", yr(s2), total=True)
    d.row("Other income", yr(p["Other income"]))
    d.row("PROFIT BEFORE INCOME TAX AND FINAL TAX", yr(pbt_ft), bold=True, total=True)
    d.row("Final taxes - levies", yr(p["Final taxes - levies"]))
    d.row("PROFIT BEFORE INCOME TAX", yr(pbt), bold=True, total=True)
    d.row("Provision for taxation", yr(tax))
    d.row("PROFIT FOR THE YEAR", yr(profit), bold=True, total=True, double=True)
    d.gap(4)
    d.row("Earnings per share - basic and diluted (Rupees)", [f"{profit[4] / SHARES:.2f}",
                                                             f"{profit[5] / SHARES:.2f}"], bold=True)
    d.shade = ()
    d.gap(10)
    d.para("The annexed notes 1 to 16 form an integral part of these financial statements.")
    d.signatures()

    soce(d, interim=False, profit=profit, net=None)

    d.new_page()
    d.title("NOTES TO THE FINANCIAL STATEMENTS", "For the year ended December 31, 2025")
    d.table(COLS, heads, [(0, 1)], note_x=NX)
    d.note_head("4.", "SHARE CAPITAL")
    d.row("Ordinary shares of Rs 10 each issued for cash", [4_240_000, 4_240_000], indent=8)
    d.row("Ordinary shares issued as fully paid bonus shares", [8_485_000, 8_485_000], indent=8)
    d.row("", [12_725_000, 12_725_000], total=True)
    d.gap(4)
    d.note_head("11.", "STOCK IN TRADE")
    d.row("Raw materials", [1_402_210, 1_180_440], indent=8)
    d.row("Packing material", [288_040, 240_410], indent=8)
    d.row("Finished goods", [2_601_390, 2_184_060], indent=8)
    d.row("", [4_291_640, 3_604_910], total=True, double=True)
    d.gap(4)
    d.note_head("12.", "TRADE DEBTS")
    d.row("Secured", [8_104_300, 6_880_200], indent=8)
    d.row("Unsecured", [7_210_580, 5_926_200], indent=8)
    d.row("", [15_314_880, 12_806_400], total=True, double=True)
    d.gap(4)
    d.note_head("14.", "CASH AND BANK BALANCES")
    d.row("Cash in hand", [2_870, 2_410], indent=8)
    d.row("Balances with banks on current accounts", [1_880_200, 1_604_330], indent=8)
    d.row("Balances with banks on deposit accounts", [5_020_200, 3_511_900], indent=8)
    d.row("", [6_903_270, 5_118_640], total=True, double=True)
    d.shade = ()
    d.gap(8)
    d.para("Notes 1 to 3, 5 to 10, 13, 15 and 16 are omitted from this test extract.")
    d.save()


if __name__ == "__main__":
    OUT.mkdir(exist_ok=True)
    interim()
    annual()
    print("written:", OUT / "Sutlej_HY2026_draft.pdf", OUT / "Sutlej_AR2025_audited.pdf")
    for code, what, expect in PLANTED:
        print(f"{code:4} [{expect}] {what}")
