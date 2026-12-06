"""TieOut portal (basic version) - a web page around the tie-out engine.

Run locally:   streamlit run app.py
Logins:        set PORTAL_USERS="firm1:password1,firm2:password2"
               (or a [users] table in .streamlit/secrets.toml). Without it, the demo login is demo / demo.
Usage log:     usage_log.csv (one line per run: time, firm, file name, pages, checks, exceptions).
Files:         uploads are processed in a temporary folder and deleted straight after the run.
"""
import csv
import hmac
import os
import tempfile
from datetime import datetime, timezone
from pathlib import Path

import pdfplumber
import streamlit as st

import tieout

APP_NAME = "TieOut"
LOG = Path(__file__).parent / "usage_log.csv"
MAX_MB = 25

st.set_page_config(page_title=f"{APP_NAME} - financial statement tie-out", page_icon="✔", layout="centered")


def load_users():
    try:
        if "users" in st.secrets:
            return dict(st.secrets["users"])
    except Exception:
        pass
    raw = os.environ.get("PORTAL_USERS", "")
    users = dict(p.split(":", 1) for p in raw.split(",") if ":" in p)
    return users or {"demo": "demo"}


def login():
    st.title(APP_NAME)
    st.caption("Automatic casting, note referencing and prior-year checks for financial statements.")
    with st.form("login"):
        user = st.text_input("Firm login")
        pw = st.text_input("Password", type="password")
        if st.form_submit_button("Log in", type="primary"):
            users = {k.strip().lower(): str(v) for k, v in load_users().items()}
            user = user.strip().lower()
            if user in users and hmac.compare_digest(users[user].strip(), pw.strip()):
                st.session_state.user = user
                st.rerun()
            st.error("Login or password not recognised.")


def log_run(user, name, pages, results):
    new = not LOG.exists()
    with LOG.open("a", newline="") as f:
        w = csv.writer(f)
        if new:
            w.writerow(["time_utc", "firm", "file", "pages", "checks", "exceptions", "review"])
        w.writerow([datetime.now(timezone.utc).isoformat(timespec="seconds"), user, name, pages, len(results),
                    sum(r.ok is False for r in results), sum(r.ok is None for r in results)])


def run_tieout(current_file, prior_file):
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        cur = tmp / "current.pdf"
        cur.write_bytes(current_file.getvalue())
        pri = None
        if prior_file is not None:
            pri = tmp / "prior.pdf"
            pri.write_bytes(prior_file.getvalue())
        with pdfplumber.open(cur) as pdf:
            pages = len(pdf.pages)
            has_text = any((p.extract_text() or "").strip() for p in pdf.pages[:5])
        if not has_text and not tieout.HAVE_OCR:
            return None, pages, None, None
        results, _ = tieout.run(str(cur), str(pri) if pri else None)
        st.session_state.ocr_pages = sorted(p + 1 for p in getattr(tieout.read_pdf, "ocr_pages", set()))
        st.session_state.was_marked = bool(getattr(tieout.read_pdf, "legend_pages", set()))
        stem = Path(current_file.name).stem
        xlsx, marked = tmp / f"{stem}_tieout_report.xlsx", tmp / f"{stem}_tickmarked.pdf"
        tieout.write_excel(results, xlsx, current_file.name)
        tieout.write_marked_pdf(str(cur), results, marked, current_file.name)
        return results, pages, xlsx.read_bytes(), marked.read_bytes()
    # the temporary folder, uploads and outputs are deleted when the block ends


def portal():
    user = st.session_state.user
    top = st.columns([4, 1])
    top[0].title(APP_NAME)
    if top[1].button("Log out"):
        st.session_state.clear()
        st.rerun()
    st.caption(f"Logged in as **{user}**. Files are deleted as soon as the check finishes.")

    current = st.file_uploader("Financial statements to check (PDF)", type="pdf")
    prior = st.file_uploader("Last year's audited statements (PDF, optional - for prior-year checks)", type="pdf")
    big = [f for f in (current, prior) if f is not None and f.size > MAX_MB * 1024 * 1024]
    if big:
        st.error(f"Files must be under {MAX_MB} MB.")
        return

    if st.button("Run tie-out", type="primary", disabled=current is None):
        with st.spinner("Reading the statements and checking every figure..."):
            try:
                results, pages, xlsx, marked = run_tieout(current, prior)
            except Exception as e:
                st.error(f"Could not process this file: {e}")
                return
        if results is None:
            st.error("This PDF has no readable text and OCR is not available on this server.")
            return
        log_run(user, current.name, pages, results)
        st.session_state.last = dict(name=current.name, results=results, pages=pages, xlsx=xlsx, marked=marked)

    last = st.session_state.get("last")
    if not last:
        return
    rs = last["results"]
    exc = [r for r in rs if r.ok is False]
    rev = [r for r in rs if r.ok is None]
    st.divider()
    st.subheader(last["name"])
    c = st.columns(4)
    c[0].metric("Pages", last["pages"])
    c[1].metric("Checks run", len(rs))
    c[2].metric("Exceptions", len(exc))
    c[3].metric("To review", len(rev))
    if st.session_state.get("was_marked"):
        st.warning("This PDF was already tickmarked by an earlier run. The old legend page was removed, but old "
                   "ticks are still on the pages - upload the original PDF for a clean copy.")
    ocr = st.session_state.get("ocr_pages") or []
    if ocr:
        st.info(f"{len(ocr)} scanned page(s) were read with OCR (pages {', '.join(map(str, ocr))}). "
                "Exceptions on these pages may be misread figures - confirm them against the PDF.")
    if not exc:
        st.success("No exceptions found. Review any amber items, then spot-check the tickmarked PDF.")
    stem = Path(last["name"]).stem
    d = st.columns(2)
    d[0].download_button("Download tickmarked PDF", last["marked"], f"{stem}_tickmarked.pdf", "application/pdf",
                         use_container_width=True)
    d[1].download_button("Download Excel report", last["xlsx"], f"{stem}_tieout_report.xlsx",
                         "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                         use_container_width=True)
    if exc or rev:
        st.markdown("**Exceptions and items to review**")
        st.dataframe(
            [{"Status": "Exception" if r.ok is False else "Review", "Page": r.page + 1, "Check": r.check,
              "Where": r.where, "Line": r.item, "Column": r.col, "Shown": tieout.fmt(r.shown),
              "Expected": tieout.fmt(r.expected), "Comment": r.detail} for r in exc + rev],
            hide_index=True, use_container_width=True)
    st.caption("Tickmarks: green tick = agrees, red cross = exception, amber ? = review. "
               "Codes: C casting, X cross-cast, B balance, NC note casting, N note tie, PY prior year.")


if "user" in st.session_state:
    portal()
else:
    login()
