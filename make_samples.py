"""Generate sample financial statements (Pakistan style) for testing the tie-out engine.

Creates:
  samples/FS_2026_draft.pdf    current-year draft with 2025 comparatives (4 planted errors)
  samples/FS_2025_audited.pdf  prior-year audited statements (2025 and 2024)

Planted errors in the 2026 draft:
  E1 Casting      - P&L: Profit after taxation 2025 shown as 2,100,000 (should be 2,000,000)
  E2 Note tie     - Trade debts 2026 on the face is 3,200,000 but Note 7 totals 3,250,000
  E3 Note casting - Note 4: plant and machinery 4,400,000, items add to 12,400,000 vs total 12,500,000
  E4 Prior year   - 2025 comparatives misclassified: stock in trade 4,000,000 vs audited 4,050,000
                    and cash 1,500,000 vs audited 1,450,000 (totals still agree)
"""
from pathlib import Path
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas

W, H = A4
LABEL_X, NOTE_X, CY_X, PY_X = 50, 315, 460, 545
OUT = Path(__file__).parent / "samples"


def fmt(v):
    if v is None:
        return ""
    s = f"{abs(v):,}"
    return f"({s})" if v < 0 else s


class Doc:
    def __init__(self, path, company, cy, py):
        self.c = canvas.Canvas(str(path), pagesize=A4)
        self.company, self.cy, self.py = company, cy, py
        self.y = None

    def page(self, title):
        if self.y is not None:
            self.c.showPage()
        self.y = H - 60
        self.c.setFont("Helvetica-Bold", 12)
        self.c.drawString(LABEL_X, self.y, self.company)
        self.y -= 18
        self.c.drawString(LABEL_X, self.y, title)
        self.y -= 26
        self.c.setFont("Helvetica-Bold", 9)
        self.c.drawRightString(NOTE_X + 15, self.y, "Note")
        self.c.drawRightString(CY_X, self.y, self.cy)
        self.c.drawRightString(PY_X, self.y, self.py)
        self.y -= 12
        self.c.setFont("Helvetica", 8)
        self.c.drawRightString(PY_X, self.y, "Rupees")
        self.y -= 20

    def heading(self, text):
        self.c.setFont("Helvetica-Bold", 9)
        self.c.drawString(LABEL_X, self.y, text)
        self.y -= 16

    def line(self, label, cy, py, note=None, total=False):
        if total:
            self.c.setLineWidth(0.5)
            self.c.line(CY_X - 70, self.y + 10, CY_X, self.y + 10)
            self.c.line(PY_X - 70, self.y + 10, PY_X, self.y + 10)
        self.c.setFont("Helvetica-Bold" if total else "Helvetica", 9)
        if label:
            self.c.drawString(LABEL_X + (0 if total else 10), self.y, label)
        if note:
            self.c.drawRightString(NOTE_X + 15, self.y, str(note))
        self.c.drawRightString(CY_X, self.y, fmt(cy))
        self.c.drawRightString(PY_X, self.y, fmt(py))
        self.y -= 16 if not total else 22

    def save(self):
        self.c.save()


def face_statements(d, bs, pl):
    d.page("STATEMENT OF FINANCIAL POSITION")
    for row in bs:
        if isinstance(row, str):
            d.heading(row)
        else:
            d.line(*row)
    d.page("STATEMENT OF PROFIT OR LOSS")
    for row in pl:
        d.line(*row)


def notes(d, notes_data):
    d.page("NOTES TO THE FINANCIAL STATEMENTS")
    for num, title, items, total in notes_data:
        if d.y < 160:
            d.page("NOTES TO THE FINANCIAL STATEMENTS")
        d.heading(f"{num}. {title}")
        for label, cy, py in items:
            d.line(label, cy, py)
        d.line("", total[0], total[1], total=True)
        d.y -= 6


def current_year():
    bs = [
        "NON-CURRENT ASSETS",
        ("Property, plant and equipment", 12_500_000, 11_000_000, 4),
        ("Intangible assets", 1_200_000, 1_400_000, 5),
        ("Long-term deposits", 300_000, 300_000),
        ("Total non-current assets", 14_000_000, 12_700_000, None, True),
        "CURRENT ASSETS",
        ("Stock in trade", 4_500_000, 4_000_000, 6),           # E4: audited 2025 = 4,050,000
        ("Trade debts", 3_200_000, 2_900_000, 7),              # E2: note 7 says 3,250,000
        ("Cash and bank balances", 1_800_000, 1_500_000, 8),
        ("Total current assets", 9_500_000, 8_400_000, None, True),
        ("Total assets", 23_500_000, 21_100_000, None, True),
        "EQUITY AND LIABILITIES",
        ("Share capital", 10_000_000, 10_000_000, 9),
        ("Unappropriated profit", 6_500_000, 5_100_000),
        ("Total equity", 16_500_000, 15_100_000, None, True),
        "NON-CURRENT LIABILITIES",
        ("Long-term financing", 3_000_000, 3_500_000, 10),
        ("Total non-current liabilities", 3_000_000, 3_500_000, None, True),
        "CURRENT LIABILITIES",
        ("Trade and other payables", 4_000_000, 2_500_000, 11),
        ("Total current liabilities", 4_000_000, 2_500_000, None, True),
        ("Total equity and liabilities", 23_500_000, 21_100_000, None, True),
    ]
    pl = [
        ("Revenue", 25_000_000, 22_000_000, 12),
        ("Cost of sales", -18_000_000, -16_000_000, 13),
        ("Gross profit", 7_000_000, 6_000_000, None, True),
        ("Administrative expenses", -2_500_000, -2_300_000),
        ("Finance cost", -600_000, -500_000),
        ("Profit before taxation", 3_900_000, 3_200_000, None, True),
        ("Taxation", -1_500_000, -1_200_000),
        ("Profit after taxation", 2_400_000, 2_100_000, None, True),  # E1: 2025 should be 2,000,000
    ]
    nts = [
        (4, "PROPERTY, PLANT AND EQUIPMENT",
         [("Freehold land", 3_000_000, 3_000_000), ("Buildings", 5_000_000, 4_500_000),
          ("Plant and machinery", 4_400_000, 3_500_000)],              # E3: should be 4,500,000
         (12_500_000, 11_000_000)),
        (5, "INTANGIBLE ASSETS", [("Software", 1_200_000, 1_400_000)], (1_200_000, 1_400_000)),
        (6, "STOCK IN TRADE",
         [("Raw material", 2_000_000, 1_800_000), ("Finished goods", 2_500_000, 2_200_000)],
         (4_500_000, 4_000_000)),
        (7, "TRADE DEBTS",
         [("Considered good", 3_400_000, 3_000_000), ("Less: allowance for expected credit loss", -150_000, -100_000)],
         (3_250_000, 2_900_000)),
        (8, "CASH AND BANK BALANCES",
         [("Cash in hand", 100_000, 80_000), ("Cash at bank - current accounts", 1_700_000, 1_420_000)],
         (1_800_000, 1_500_000)),
        (9, "SHARE CAPITAL", [("1,000,000 ordinary shares of Rs 10 each", 10_000_000, 10_000_000)],
         (10_000_000, 10_000_000)),
        (10, "LONG-TERM FINANCING",
         [("Term finance - secured", 3_500_000, 4_000_000), ("Less: current portion", -500_000, -500_000)],
         (3_000_000, 3_500_000)),
        (11, "TRADE AND OTHER PAYABLES",
         [("Trade creditors", 3_200_000, 1_900_000), ("Accrued liabilities", 800_000, 600_000)],
         (4_000_000, 2_500_000)),
        (12, "REVENUE", [("Local sales", 20_000_000, 18_000_000), ("Export sales", 5_000_000, 4_000_000)],
         (25_000_000, 22_000_000)),
        (13, "COST OF SALES",
         [("Raw material consumed", 12_000_000, 10_500_000), ("Salaries and wages", 4_000_000, 3_800_000),
          ("Fuel and power", 2_000_000, 1_700_000)],
         (18_000_000, 16_000_000)),
    ]
    return bs, pl, nts


def prior_year():
    bs = [
        "NON-CURRENT ASSETS",
        ("Property, plant and equipment", 11_000_000, 9_800_000, 4),
        ("Intangible assets", 1_400_000, 1_600_000, 5),
        ("Long-term deposits", 300_000, 300_000),
        ("Total non-current assets", 12_700_000, 11_700_000, None, True),
        "CURRENT ASSETS",
        ("Stock in trade", 4_050_000, 3_600_000, 6),
        ("Trade debts", 2_900_000, 2_500_000, 7),
        ("Cash and bank balances", 1_450_000, 1_100_000, 8),
        ("Total current assets", 8_400_000, 7_200_000, None, True),
        ("Total assets", 21_100_000, 18_900_000, None, True),
        "EQUITY AND LIABILITIES",
        ("Share capital", 10_000_000, 10_000_000, 9),
        ("Unappropriated profit", 5_100_000, 3_100_000),
        ("Total equity", 15_100_000, 13_100_000, None, True),
        "NON-CURRENT LIABILITIES",
        ("Long-term financing", 3_500_000, 4_000_000, 10),
        ("Total non-current liabilities", 3_500_000, 4_000_000, None, True),
        "CURRENT LIABILITIES",
        ("Trade and other payables", 2_500_000, 1_800_000, 11),
        ("Total current liabilities", 2_500_000, 1_800_000, None, True),
        ("Total equity and liabilities", 21_100_000, 18_900_000, None, True),
    ]
    pl = [
        ("Revenue", 22_000_000, 19_000_000, 12),
        ("Cost of sales", -16_000_000, -14_000_000, 13),
        ("Gross profit", 6_000_000, 5_000_000, None, True),
        ("Administrative expenses", -2_300_000, -2_000_000),
        ("Finance cost", -500_000, -600_000),
        ("Profit before taxation", 3_200_000, 2_400_000, None, True),
        ("Taxation", -1_200_000, -900_000),
        ("Profit after taxation", 2_000_000, 1_500_000, None, True),
    ]
    return bs, pl


if __name__ == "__main__":
    OUT.mkdir(exist_ok=True)
    co = "SAMPLE TEXTILES LIMITED (fictitious)"
    bs, pl, nts = current_year()
    d = Doc(OUT / "FS_2026_draft.pdf", co, "2026", "2025")
    face_statements(d, bs, pl)
    notes(d, nts)
    d.save()
    bs, pl = prior_year()
    d = Doc(OUT / "FS_2025_audited.pdf", co, "2025", "2024")
    face_statements(d, bs, pl)
    d.save()
    print("samples written to", OUT)
