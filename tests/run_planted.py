"""Grade the engine against the planted-exceptions pack.

    python tests/run_planted.py [--current PDF] [--prior PDF] [--expectations JSON]

Reads tests/planted_expectations.json (one entry per planted case), runs the engine on the pack
and prints PASS / FAIL per case. A case whose expected_status is "unknown" prints INFO instead:
the findings found on that line are shown for someone to verify by hand.
A case may also carry an optional "column" (1-based, the way the engine prints it: 1 = "Column 1");
when it is given, only findings in that column match. Without it the line matches on every column.
Page numbers are 1-based, the same as the engine's own output ("p8 Company - Note 16").
The PDFs are local scratch files and are not in the repo, so the defaults point at Downloads.
"""
import argparse
import json
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
import tieout  # noqa: E402

DEFAULT_CURRENT = Path(r"C:\Users\DELL\Downloads\Draft_Pakistani_ListCo_FS_Planted_Exceptions.pdf")
DEFAULT_PRIOR = Path(r"C:\Users\DELL\Downloads\Northstar_Energy_FY2025_Prior_Year_FS.pdf")
DEFAULT_EXPECTATIONS = Path(__file__).resolve().parent / "planted_expectations.json"


def norm(text):
    return re.sub(r"\s+", " ", text).strip().lower()


def column_key(col):
    """Compare "Column 2" as the engine prints it with the case's 1-based column number."""
    return norm(f"Column {col}" if isinstance(col, int) else str(col))


def matching(case, findings):
    """Findings on the case's page (any page when page is null) with the case's line and column."""
    line = norm(case["line"])
    want_col = column_key(case["column"]) if case.get("column") is not None else None
    out = []
    for f in findings:
        if case["page"] is not None and f["page"] != case["page"]:
            continue
        if line not in norm(f["line"]):
            continue
        if want_col is not None and column_key(f["column"]) != want_col:
            continue
        out.append(f)
    return out


def describe(f):
    extra = f", expected {f['expected']}" if f["expected"] else ""
    msg = f" - {f['message']}" if f["message"] else ""
    return (f"[{f['status']}] {f['check']} p{f['page']} | {f['line']} | {f['column']}: "
            f"shown {f['shown']}{extra}{msg}")


def grade(case, findings):
    """Return (verdict, detail); verdict is PASS, FAIL or INFO."""
    cands = matching(case, findings)
    want = case["expected_status"]
    if want == "unknown":
        return "INFO", "; ".join(describe(f) for f in cands) or "no finding on this line"
    if case["should_flag"]:
        hits = [f for f in cands if f["status"] == want]
        if hits:
            return "PASS", "; ".join(describe(f) for f in hits)
        if not cands:
            return "FAIL", f"no finding for this line (wanted {want})"
        return "FAIL", f"wanted {want}, got: " + "; ".join(describe(f) for f in cands)
    flagged = [f for f in cands if f["status"] != "agree"]
    if flagged:
        return "FAIL", "should not be flagged, got: " + "; ".join(describe(f) for f in flagged)
    if cands:
        cols = ", ".join(sorted({f["column"] for f in cands}))
        return "PASS", f"not flagged ({len(cands)} agreeing finding(s) in {cols})"
    return "PASS", "no finding on this line - nothing flagged"


def expectation_text(case):
    if case["expected_status"] == "unknown":
        return "status left unknown - verify by hand"
    if case["should_flag"]:
        return f"should be flagged {case['expected_status']}"
    return "should not be flagged (must agree)"


def main():
    ap = argparse.ArgumentParser(description="Run the planted-exceptions pack against the engine.")
    ap.add_argument("--current", default=str(DEFAULT_CURRENT))
    ap.add_argument("--prior", default=str(DEFAULT_PRIOR))
    ap.add_argument("--expectations", default=str(DEFAULT_EXPECTATIONS))
    args = ap.parse_args()

    for p in (args.current, args.prior, args.expectations):
        if not Path(p).exists():
            sys.exit(f"missing file: {p}")
    cases = json.loads(Path(args.expectations).read_text(encoding="utf-8"))

    results, _ = tieout.run(args.current, args.prior)
    findings = tieout.findings_from(results, getattr(tieout.read_pdf, "ocr_pages", ()))
    tally = {"agree": 0, "exception": 0, "review": 0}
    for f in findings:
        tally[f["status"]] += 1
    print(f"{len(findings)} findings: {tally['agree']} agree, {tally['exception']} exceptions, "
          f"{tally['review']} to review\n")

    counts = {"PASS": 0, "FAIL": 0, "INFO": 0}
    for case in cases:
        verdict, detail = grade(case, findings)
        counts[verdict] += 1
        where = f"p{case['page']}" if case["page"] is not None else "any page"
        col = f", Column {case['column']}" if case.get("column") is not None else ", any column"
        print(f"{verdict}  {case['id']}  ({where}{col}, \"{case['line']}\")  - {expectation_text(case)}")
        print(f"      {detail}")
        if verdict == "FAIL":
            print(f"      why: {case['note']}")
    print(f"\nSummary: {counts['PASS']} PASS, {counts['FAIL']} FAIL, {counts['INFO']} to verify by hand")


if __name__ == "__main__":
    main()
