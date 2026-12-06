# FS Tie-out prototype v0.4

Upload a financial statements PDF and get back a tickmarked PDF plus an Excel exceptions report.

## What it checks
| Code | Check | What it means |
| --- | --- | --- |
| C | Casting | Totals and subtotals on the statements add up, in every column |
| X | Cross-cast | In the statement of changes in equity, each row's total equals its columns |
| B | Balance | Total assets equal total equity and liabilities |
| NC | Note casting | Figures inside notes add up to their subtotals and totals |
| N | Note tie | Each face figure with a note number is found in that note |
| PY | Prior year | Comparatives equal last year's figures (when a prior-year PDF is supplied) |

Results are marked: green tick = agrees, red cross = exception, amber ? = review manually.
The arithmetic is plain code, with no AI, so every check is exact (tolerance of 1 for rounding).

## How to run it
1. Install Python 3.10+ from python.org.
2. In a terminal in this folder: `pip install pdfplumber pypdf reportlab openpyxl`
3. Run: `python tieout.py samples/FFC_HY2026.pdf --out output_ffc`
   With a prior-year file: `python tieout.py CURRENT.pdf --prior PRIOR.pdf --out output`
4. Open the output folder for the tickmarked PDF and the Excel report.

## Scanned pages and unusual layouts (v0.4)
- Scanned (image) pages are read with OCR (Tesseract). The portal and report list which pages were OCR'd;
  exceptions on those pages say the figure may have been misread.
- Statements printed side by side (liabilities left, assets right) are split and read as two panels.
- Space characters overlapping digits in some PDFs are removed, so numbers are not split.
- In the statement of changes in equity, a sub-total column (owners' equity before non-controlling
  interest) is recognised and cross-cast separately.

## Test results
**Fauji Fertilizer half-yearly report, June 2026 (51 pages, company and consolidated):**
355 checks, 343 agree, 0 exceptions, 12 to review. The review items are notes 6 and 11
(narrative, no table to tie to) and a "Total interest earned" line in the Shariah note that is not a total.

**Mari Energies half-yearly report, Dec 2025 (66 pages, 20 of them scanned):**
314 checks, 292 agree, 20 exceptions, 2 to review. The consolidated statements (text) tie out with no
false exceptions; the 20 exceptions are on the scanned company-only pages, mostly OCR misreads to confirm.

**Planted-error test** (`python test_planted_errors.py path/to/FFC.pdf`): six errors planted in the FFC figures
(a balance sheet line, a P&L subtotal, a note movement, a cash flow line, a face-to-note difference,
an equity row). All six are caught.

**Sample statements** (`samples/FS_2026_draft.pdf`): four planted errors, all caught, no false alarms.

## How totals are recognised
A line is a total if it has figures and either no label, a label in capitals, or a label like
"Total...", "Net...", "Profit...", "Closing balance". It is accepted if it equals: the lines since the
last sub-heading, the lines since the last total, the whole section, a running total, the last few
lines or totals, or earlier section totals plus the current section. "Less:" lines and groups are subtracted.

## Current limits (next steps)
- Text PDFs only. Scanned PDFs need OCR.
- Statement of changes in equity: rows are cross-cast, columns are not yet cast down.
- Share-count columns in the share capital note are ignored (rupee columns are checked).
- Prior-year check needs last year's report. For FFC that is the December 2025 annual report.
- Cross-statement links not yet checked (profit to equity statement, cash at end to cash flow note).
- Command line only. The web upload portal comes after the engine is reliable on about 10 different companies.
