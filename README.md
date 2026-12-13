# FS Tie-out prototype v0.5

Upload a financial statements PDF and get back a tickmarked PDF plus an Excel exceptions report.

## What it checks
Every verified figure gets a tick on the PDF, with a code for each check. Several checks on one figure share
one tick (for example `F·N`). A legend and summary page is added at the end of the tickmarked PDF, and the
Excel report has Summary, Exceptions, All checks and Legend sheets.

| Code | Check | What it confirms |
| --- | --- | --- |
| C | Cast | Total or subtotal agrees to the figures above it |
| F | Footed | Figure is included in a total that casts |
| X | Cross-cast | Row total agrees to the columns across (equity statement), including an owners' sub-total column |
| E | Agreed in equity statement | Equity statement: profit and OCI agree to the P&L and comprehensive income; opening and closing balances agree to the financial position; dividends and share issues to a supporting figure. Each column also rolls forward (opening + movements = closing, C) |
| B | Balances | Total assets agree to total equity and liabilities |
| NC | Note cast | Figures inside the note add up to its subtotals and totals |
| N | Agreed to note | Figure on the statement agrees to the note |
| NR | Note reference | Referenced note exists and its title matches the line caption |
| IR | Inter-note reference | Note or sub-note referred to ("as detailed in note 7.1", "5.1" in a note, a note cited in the auditor's report) exists, and the words before it fit that note's subject |
| S | Agreed between statements | Same figure agrees on two statements: cash flow and comprehensive income lines to the P&L, closing cash to the balance sheet |
| PY | Agreed to prior year | Comparatives on statements and in note tables, and amounts written in note text ("(2025: 570)"), agree to last year's financial statements (needs last year's PDF) |
| D | Date | Statement headings, notes headings and the current-period column heading agree to the reporting date |
| R | Auditor's report | Report refers to the reporting date and is dated on or after the date the statements were authorised |
| PH | Placeholder | No draft placeholders left ([date], TBC, XX) |
| NN | Note numbering | Notes 1 to N are all present and match "the annexed notes 1 to N"; sub-notes run 5.1, 5.2, 5.2.1 under the right note |

Marks: green tick = agrees, red cross with a red box = exception, amber ? = review manually.
The arithmetic is plain code, with no AI, so every check is exact (tolerance of 1 for rounding).

## Web app
After upload a pop-up lists the parts TieOut found (auditor's report, each statement, notes, directors' report,
scanned pages) with page ranges; unticked pages are left out of every check.
`server.py` (FastAPI) with the pages in `web/` is the portal: login, upload, results, downloads, files
deleted after 30 minutes. Deployment steps are in DEPLOY.md (Render). `app.py` is the older Streamlit portal.

## How to run it
1. Install Python 3.10+ from python.org.
2. In a terminal in this folder: `pip install pdfplumber pypdf reportlab openpyxl`
3. Run: `python tieout.py samples/FFC_HY2026.pdf --out output_ffc`
   With a prior-year file: `python tieout.py CURRENT.pdf --prior PRIOR.pdf --out output`
4. Open the output folder for the tickmarked PDF and the Excel report.

## Scanned pages and unusual layouts (v0.4)
- Scanned (image) pages are read with OCR (Tesseract). The portal and report list which pages were OCR'd;
  exceptions on those pages say the figure may have been misread.
- Pages with **no text layer at all** are also OCR'd: a scan saved as a PDF, or a report saved with
  **"Print to PDF"** (where the text is drawn as outlines). pdfium checks each page in a fraction of a second,
  so these pages are read as pictures instead of being passed over as blank.
- A page OCR cannot make sense of (blurred, dark, blank-looking) is flagged: those pages are listed to the
  user and left out of the checks, instead of the report pretending there was nothing to disagree.
- Statements printed side by side (liabilities left, assets right) are split and read as two panels.
- Space characters overlapping digits in some PDFs are removed, so numbers are not split.
- In the statement of changes in equity, a sub-total column (owners' equity before non-controlling
  interest) is recognised and cross-cast separately.

## Test results
**Fauji Fertilizer half-yearly report, June 2026 (51 pages, company and consolidated):**
1,199 checks, 0 exceptions, 12 to review (20 of 20 figures agree between statements). The review items are notes 6 and 11
(narrative, no table to tie to) and a "Total interest earned" line in the Shariah note that is not a total.

**Mari Energies half-yearly report, Dec 2025 (66 pages, 20 of them scanned):**
988 checks, 21 exceptions, 22 to review (14 of 14 agree between statements). The consolidated statements (text) tie out with no
false exceptions; the 20 exceptions are on the scanned company-only pages, mostly OCR misreads to confirm.

**Northstar Components (fictional UK group, FY2025, with FY2024 as prior year):** a test file with
deliberate errors and a different layout (numbered sections, left-aligned figures, no note numbers on the
statements). All planted errors are caught: cash generated from operations (both years), net increase in
cash, 2024 closing cash, intangibles note (695 vs 630) and its tie to the balance sheet (610), lease note
(960 vs 940) and its tie to the balance sheet, and the comparatives that differ from the FY2024 file.
Result with prior year: 217 checks, 166 agree, 51 exceptions, all of them planted. Where statements carry no note numbers, note tables are tied to statement lines by caption.

**Sutlej Agro Fertilizers (fictitious, `make_sutlej_samples.py`):** a half-yearly report in a PSX-listed
fertilizer company's layout (quarter and half-year P&L, equity statement, cash flow with cash-equivalents
breakdown, 21 notes, review report) with the audited annual report as the prior year. 18 realistic errors
planted (late adjustment not flowed through, transpositions, undisclosed reclassification, renumbered notes,
review report copied from last year, wrong dates). Result: 486 checks, 30 exceptions, 0 false exceptions.
15 of the 18 errors are caught; EPS, the cash flow working's opening profit and narrative figures in the
directors' review are not checked yet.

**Northbridge Components (fictional UK company, outside test file):** unsigned presentation (no brackets),
normal-case headings, "Note 7 - Title" style. 270 checks, 6 exceptions: balance sheet out by 10, closing cash
755 vs 850 (both sides), comparative provisions movement 10 vs audited 0, comparative cash generated from
operations does not cast, "[date]" placeholder.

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
- Any PDF can be uploaded: text, scanned, or saved with "Print to PDF". Pages without a text layer are read with
  OCR, so the host needs Tesseract (`packages.txt` / the Dockerfile install it). A scan is much slower than a
  text PDF - about 2 seconds a page on a normal machine, so prefer the original file when it exists.
- Statement of changes in equity: rows are cross-cast, columns are not yet cast down.
- Share-count columns in the share capital note are ignored (rupee columns are checked).
- Prior-year check needs last year's report. For FFC that is the December 2025 annual report.
- Cross-statement links not yet checked (profit to equity statement, cash at end to cash flow note).
- Command line only. The web upload portal comes after the engine is reliable on about 10 different companies.
