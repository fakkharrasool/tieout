"""TieOut web app (v1) - replaces the Streamlit portal.

Run locally:   uvicorn server:app --reload        then open http://localhost:8000
Settings (environment variables):
  TIEOUT_USERS    "firm1:password1,firm2:password2"   (required in production; without it: demo / demo)
  SESSION_SECRET  any long random string               (required in production; keeps logins signed)
  KEEP_MINUTES    how long results stay downloadable  (default 30, then files are deleted)
  MAX_OCR_PAGES   most pages of a scan / print-to-PDF copy that TieOut will read with OCR (default 30)
  FEEDBACK_DIR    where reviewer decisions and comments are kept (default feedback/ inside the repo);
                  not deleted with the job, but lost if the server restarts without a persistent disk

Any PDF can be uploaded: a normal text PDF is read directly, a scanned PDF and a "print to PDF" copy
(where the text is drawn as outlines) are read with OCR. Pages OCR cannot read reliably are reported to
the user instead of being passed off as clean.

Privacy: uploads and outputs live only in a temporary folder per job and are deleted when the download
window expires, when the user clicks "Delete now", or when the server restarts. Reviewer decisions and
comments are the exception: they are saved in FEEDBACK_DIR/decisions.json with the firm login, date and time
and are not deleted with the job, but they are not promised to last - if the server restarts they can be
lost (on a hosting plan with a temporary disk the file is wiped), so reviewers should keep their own copy.
Nothing is written to a database. The log line per run holds firm, page count and check counts - never file
names or figures.
"""
import hmac
import json
import os
import secrets
import shutil
import tempfile
import threading
import time
import uuid
from datetime import datetime
from pathlib import Path

import pdfplumber
from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse, RedirectResponse
from starlette.middleware.sessions import SessionMiddleware

import tieout

APP_NAME = "TieOut"
MAX_MB = 25
MAX_OCR_PAGES = int(os.environ.get("MAX_OCR_PAGES", "30"))
KEEP = int(os.environ.get("KEEP_MINUTES", "30")) * 60
FEEDBACK = Path(os.environ.get("FEEDBACK_DIR") or (Path(__file__).parent / "feedback"))
DECISIONS = FEEDBACK / "decisions.json"   # not deleted with the job; lost if the server restarts without a persistent disk
DECISIONS_LOCK = threading.Lock()
DECISION_VALUES = ("none", "accept", "discrepancy", "open")
ROOT = Path(tempfile.gettempdir()) / "tieout_jobs"
shutil.rmtree(ROOT, ignore_errors=True)  # anything left from before a restart is deleted
ROOT.mkdir(parents=True, exist_ok=True)
STATIC = Path(__file__).parent / "web"
# Stamped into the page as ?v=... so a browser never runs yesterday's app.js against today's server.
STAMP = str(int(max(f.stat().st_mtime for f in STATIC.glob("*.*"))))

app = FastAPI(docs_url=None, redoc_url=None, openapi_url=None)
app.add_middleware(SessionMiddleware, secret_key=os.environ.get("SESSION_SECRET") or secrets.token_hex(32),
                   same_site="strict", https_only=bool(os.environ.get("HTTPS_ONLY")), max_age=8 * 3600)

JOBS = {}                     # job id -> dict(user, status, created, ...)
ENGINE = threading.Lock()     # the engine keeps per-run state, so one file is processed at a time
QUEUE = []


def users():
    raw = os.environ.get("TIEOUT_USERS", "")
    clean = lambda x: x.strip().strip("\"'").strip()  # tolerate quotes and spaces typed around values
    u = {clean(k).lower(): clean(v) for k, v in (p.split(":", 1) for p in raw.split(",") if ":" in p)}
    return u or {"demo": "demo"}


def current_user(request: Request):
    user = request.session.get("user")
    if not user or user not in users():
        raise HTTPException(401, "Please log in again.")
    return user


def own_job(request, job_id):
    user = current_user(request)
    job = JOBS.get(job_id)
    if not job or job["user"] != user:
        raise HTTPException(404, "This result has expired or was deleted.")
    return job


def load_decisions():
    """Reviewer decisions: {job_id: {finding_id: {decision, comment, reviewer, date, time}}}."""
    try:
        data = json.loads(DECISIONS.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}
    return data if isinstance(data, dict) else {}


def save_decision(job_id, finding_id, decision, comment, user):
    """Store one decision, overwriting any earlier one for the same job and finding."""
    now = datetime.now()
    record = dict(decision=decision, comment=comment, reviewer=user,
                  date=now.strftime("%Y-%m-%d"), time=now.strftime("%H:%M:%S"))
    with DECISIONS_LOCK:
        data = load_decisions()
        data.setdefault(job_id, {})[finding_id] = record
        DECISIONS.parent.mkdir(parents=True, exist_ok=True)
        DECISIONS.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")
    return record


def job_findings(job_id, job):
    """The findings saved for a finished run, each with the reviewer's saved decision merged in."""
    try:
        findings = json.loads((Path(job["dir"]) / "feedback" / "findings.json").read_text(encoding="utf-8"))
    except (OSError, ValueError):
        findings = []
    saved = load_decisions().get(job_id, {})
    out = []
    for f in findings if isinstance(findings, list) else []:
        if not isinstance(f, dict):
            continue
        d = saved.get(f.get("id")) or {}
        out.append(dict(f, decision=d.get("decision") if d.get("decision") in DECISION_VALUES else "none",
                        comment=d.get("comment", ""), decided_by=d.get("reviewer"),
                        decided_date=d.get("date"), decided_time=d.get("time")))
    return out


def delete_job(job_id):
    job = JOBS.pop(job_id, None)
    if job:
        shutil.rmtree(job["dir"], ignore_errors=True)


def sweeper():
    while True:
        time.sleep(60)
        for jid, job in list(JOBS.items()):
            cancelled = job.get("cancel")
            force = cancelled and time.time() - job.get("cancel_at", 0) > 120   # stuck on one page: drop it anyway
            if force or (time.time() - job["created"] > KEEP
                         and job["status"] in ("done", "failed", "choose", "reading", "cancelling")):
                delete_job(jid)


threading.Thread(target=sweeper, daemon=True).start()


class Cancelled(BaseException):
    """Raised from the engine's progress hook when the user cancels. BaseException, not Exception, so the
    engine's `except Exception: pass` around the hook cannot swallow it."""


def prepare(job_id):
    """Read the parts of the PDF in the background so a big upload never holds up the browser."""
    job = JOBS.get(job_id)
    if not job:
        return
    with ENGINE:
        if job_id not in JOBS:
            return                                             # deleted while it was waiting
        d = Path(job["dir"])

        def hook(stage, done, total):
            if job.get("cancel"):
                raise Cancelled
            job.update(stage=stage, stage_done=done, stage_total=total)

        tieout.PROGRESS = hook
        try:
            sections = tieout.scan_sections(str(d / "current.pdf"))
            stats = dict(getattr(tieout.scan_sections, "stats", {}) or {})
        except Cancelled:
            delete_job(job_id)                                 # the user gave up waiting: drop the file
            print(f"cancelled firm={job.get('user')} stage=scan", flush=True)
            return
        except Exception:  # noqa: BLE001 - a PDF pdfplumber cannot open
            job.update(status="failed", stage=None,
                       error="This PDF could not be read. It may be damaged or password protected.")
            return
        finally:
            tieout.PROGRESS = None
        if job.get("cancel"):
            delete_job(job_id)
            return
        job.update(status="choose", sections=sections, stage=None, stage_done=None, stage_total=None,
                   pages=sections[-1]["pages"][1] if sections else stats.get("pages", 0),
                   text_pages=stats.get("text"))


def process(job_id):
    job = JOBS.get(job_id)
    if not job:
        return
    with ENGINE:
        if job_id in QUEUE:
            QUEUE.remove(job_id)
        if job_id not in JOBS:
            return
        if job.get("cancel"):                                  # cancelled while it was waiting for the engine
            delete_job(job_id)
            return
        job["status"], job["started"] = "running", time.time()
        job.update(stage="read", stage_done=0, stage_total=job.get("pages") or 0)
        d = Path(job["dir"])
        cur, pri = d / "current.pdf", (d / "prior.pdf" if (d / "prior.pdf").exists() else None)
        def hook(stage, done, total):
            if job.get("cancel"):                              # checked once per page, so Cancel lands within a page
                raise Cancelled
            job.update(stage=stage, stage_done=done, stage_total=total)

        tieout.PROGRESS = hook
        try:
            with pdfplumber.open(cur) as pdf:
                job["pages"] = len(pdf.pages)
            selected = job["pages"] - len(job.get("skip") or ())
            if job.get("text_pages") == 0 and selected > MAX_OCR_PAGES:
                job.update(status="failed", stage=None, error=(
                    f"This PDF has no text layer - it is a scan or a print-to-PDF copy - and {selected} pages would "
                    f"have to be read with OCR. TieOut reads up to {MAX_OCR_PAGES} such pages at a time: tick fewer "
                    f"parts above, split the file, or upload the original PDF."))
                print(f"too many scanned pages firm={job['user']} pages={job['pages']}", flush=True)
                return
            results, _ = tieout.run(str(cur), str(pri) if pri else None, skip=job.get("skip"))
            if job.get("cancel"):
                delete_job(job_id)
                print(f"cancelled firm={job.get('user')} stage=run", flush=True)
                return
            ocr = sorted(p + 1 for p in getattr(tieout.read_pdf, "ocr_pages", set()))
            bad = sorted(p + 1 for p in getattr(tieout.read_pdf, "unreadable", set()))
            was_marked = bool(getattr(tieout.read_pdf, "legend_pages", set()))
            if not results:                           # never pass a blank run off as "no exceptions"
                job.update(status="failed", stage=None, error=(
                    "TieOut could not read any figures it could check in this file - it looks like a scan or a "
                    "print-to-PDF copy that OCR could not make sense of. Upload a clearer copy or the original PDF."
                    if bad else
                    "TieOut found no figures to check in this file. Check that the financial statements are in the "
                    "parts you ticked, or upload the original PDF."))
                print(f"no figures firm={job['user']} pages={job['pages']} unreadable={bad}", flush=True)
                return
            tieout.write_excel(results, d / "report.xlsx", job["name"])
            tieout.write_marked_pdf(str(cur), results, d / "tickmarked.pdf", job["name"])
            try:                                      # a copy for the review screen, inside the job folder
                tieout.save_findings(job["dir"], tieout.findings_from(
                    results, getattr(tieout.read_pdf, "ocr_pages", set())))
            except Exception as e:  # noqa: BLE001 - a missing findings copy must not fail the run
                print(f"findings not saved firm={job['user']} error={type(e).__name__}", flush=True)
            for f in ("current.pdf", "prior.pdf"):   # the uploads are not needed any more
                (d / f).unlink(missing_ok=True)
            by_check = {}
            for r in results:
                c = by_check.setdefault(r.check, [0, 0, 0])
                c[0 if r.ok else 1 if r.ok is False else 2] += 1
            codes = {name: code for name, code, *_ in tieout.CHECKS}
            warning = None
            if bad:
                warning = (f"{len(bad)} page{'s' if len(bad) > 1 else ''} could not be read reliably "
                           f"({ranges(bad)}). Those pages were left out of the checks - check them by hand, or "
                           f"upload a clearer scan.")
            job.update(
                status="done", seconds=round(time.time() - job["started"]), ocr_pages=ocr, was_marked=was_marked,
                unreadable_pages=bad, warning=warning, stage=None, stage_done=None, stage_total=None,
                checks=len(results), agree=sum(r.ok is True for r in results),
                exceptions=sum(r.ok is False for r in results), review=sum(r.ok is None for r in results),
                by_check=[dict(check=k, code=codes.get(k, ""), agree=v[0], exceptions=v[1], review=v[2])
                          for k, v in by_check.items()],
                items=[dict(status="Exception" if r.ok is False else "Review", page=r.page + 1, check=r.check,
                            where=r.where, line=r.item, column=r.col, shown=tieout.fmt(r.shown),
                            expected=tieout.fmt(r.expected), comment=r.detail)
                       for r in results if r.ok is not True])
            print(f"run firm={job['user']} pages={job['pages']} checks={job['checks']} "
                  f"exceptions={job['exceptions']} unreadable={len(bad)} seconds={job['seconds']}", flush=True)
        except Cancelled:
            delete_job(job_id)
            print(f"cancelled firm={job.get('user')} stage=run", flush=True)
            return
        except Exception as e:  # noqa: BLE001 - report any engine failure to the user
            msg = f"Could not process this file ({type(e).__name__}: {e})."
            if "tesseract" in str(e).lower():
                msg = ("This PDF is a scan or a print-to-PDF copy, so its pages have to be read with OCR - and OCR is "
                       "not installed on this server. Upload the original text PDF, or ask your administrator to "
                       "install Tesseract.")
            job.update(status="failed", stage=None, error=msg)
            print(f"failed firm={job['user']} error={type(e).__name__}", flush=True)
        finally:
            tieout.PROGRESS = None


# ---------- pages ----------

@app.get("/", response_class=HTMLResponse)
def home(request: Request):
    page = "app.html" if request.session.get("user") in users() else "login.html"
    html = (STATIC / page).read_text().replace("{{APP}}", APP_NAME).replace("{{V}}", STAMP)
    return HTMLResponse(html, headers={"Cache-Control": "no-cache"})


@app.get("/privacy", response_class=HTMLResponse)
def privacy():
    return (STATIC / "privacy.html").read_text().replace("{{APP}}", APP_NAME).replace("{{KEEP}}", str(KEEP // 60))


@app.get("/static/{name}")
def static(name: str):
    f = STATIC / Path(name).name
    if not f.exists() or f.suffix not in (".css", ".js", ".svg"):
        raise HTTPException(404)
    return FileResponse(f, headers={"Cache-Control": "no-cache"})   # revalidate, so a reload always picks up a fix


@app.get("/login")
def login_page():
    return RedirectResponse("/", 303)          # typed or bookmarked /login: show the login page


@app.post("/login")
def login(request: Request, user: str = Form(...), password: str = Form(...)):
    u = users()
    user = user.strip().lower()
    if user in u and hmac.compare_digest(u[user].encode(), password.strip().encode()):
        request.session.clear()
        request.session["user"] = user
        return RedirectResponse("/", 303)
    time.sleep(1)  # slows down password guessing
    return RedirectResponse("/?error=1", 303)


@app.post("/logout")
def logout(request: Request):
    request.session.clear()
    return RedirectResponse("/", 303)


# ---------- API ----------

@app.get("/api/me")
def me(request: Request):
    return {"user": current_user(request), "keep_minutes": KEEP // 60, "max_mb": MAX_MB}


async def save(upload: UploadFile, path: Path):
    size = 0
    with path.open("wb") as f:
        while chunk := await upload.read(1 << 20):
            size += len(chunk)
            if size > MAX_MB * 1024 * 1024:
                raise HTTPException(413, f"Files must be under {MAX_MB} MB.")
            f.write(chunk)
    with path.open("rb") as f:
        if f.read(5) != b"%PDF-":
            raise HTTPException(400, f"{upload.filename} is not a PDF.")


@app.post("/api/jobs")
async def create_job(request: Request, current: UploadFile = File(...), prior: UploadFile | None = File(None)):
    user = current_user(request)
    if sum(1 for j in JOBS.values() if j["user"] == user and j["status"] in ("queued", "running", "reading")) >= 2:
        raise HTTPException(429, "You already have files running - wait for them to finish.")
    job_id = uuid.uuid4().hex
    d = ROOT / job_id
    d.mkdir()
    try:
        await save(current, d / "current.pdf")
        if prior is not None and prior.filename:
            await save(prior, d / "prior.pdf")
    except HTTPException:
        shutil.rmtree(d, ignore_errors=True)
        raise
    JOBS[job_id] = dict(user=user, status="reading", created=time.time(), dir=str(d), stage="scan",
                        name=Path(current.filename or "statements.pdf").name,
                        prior_name=Path(prior.filename).name if prior is not None and prior.filename else None,
                        sections=[], pages=0)
    threading.Thread(target=prepare, args=(job_id,), daemon=True).start()   # the list of parts appears when ready
    return {"id": job_id}


@app.post("/api/jobs/{job_id}/start")
async def start_job(request: Request, job_id: str):
    """The user has ticked the parts of the PDF to check: everything else is left out."""
    job = own_job(request, job_id)
    if job["status"] != "choose":
        raise HTTPException(409, "This file has already started.")
    body = await request.json()
    pages = {int(p) for p in body.get("pages", []) if str(p).isdigit()}
    pages = {p for p in pages if 1 <= p <= job["pages"]}
    if not pages:
        raise HTTPException(400, "Choose at least one part to check.")
    job["skip"] = sorted(p - 1 for p in range(1, job["pages"] + 1) if p not in pages)
    job["left_out"] = ranges(sorted(set(range(1, job["pages"] + 1)) - pages))
    job["status"] = "queued"
    QUEUE.append(job_id)
    threading.Thread(target=process, args=(job_id,), daemon=True).start()
    return {"started": True}


def ranges(nums):
    """[1, 2, 3, 7] -> '1-3, 7'"""
    out, start = [], None
    for i, n in enumerate(nums):
        if start is None:
            start = n
        if i == len(nums) - 1 or nums[i + 1] != n + 1:
            out.append(f"{start}-{n}" if n > start else str(start))
            start = None
    return ", ".join(out)


@app.get("/api/jobs")
def list_jobs(request: Request):
    user = current_user(request)
    return [job_view(jid, j) for jid, j in sorted(JOBS.items(), key=lambda x: -x[1]["created"]) if j["user"] == user]


def job_view(jid, job):
    out = {k: v for k, v in job.items() if k not in ("dir", "user", "skip", "text_pages")}
    out["id"] = jid
    out["expires_in"] = max(0, round((job["created"] + KEEP - time.time()) / 60))
    if job["status"] == "queued":
        out["position"] = QUEUE.index(jid) + 1 if jid in QUEUE else 1
    if job["status"] in ("running", "reading"):
        out["elapsed"] = round(time.time() - job.get("started", job["created"]))
    return out


@app.get("/api/jobs/{job_id}")
def get_job(request: Request, job_id: str):
    return job_view(job_id, own_job(request, job_id))


@app.get("/api/jobs/{job_id}/findings")
def get_findings(request: Request, job_id: str):
    """Every finding of a finished run, with the reviewer's saved decision merged in.
    Declared before /api/jobs/{job_id}/{kind}, which would otherwise take 'findings' for a download kind."""
    job = own_job(request, job_id)
    if job["status"] != "done":
        raise HTTPException(409, "The findings are ready when the run has finished.")
    return job_findings(job_id, job)


@app.post("/api/jobs/{job_id}/findings/{finding_id}")
async def set_decision(request: Request, job_id: str, finding_id: str):
    """Save (or overwrite) the reviewer's decision on one finding of a finished run."""
    job = own_job(request, job_id)
    if job["status"] != "done":
        raise HTTPException(409, "The findings are ready when the run has finished.")
    body = await request.json()
    decision = str((body or {}).get("decision") or "none").strip().lower()
    if decision not in DECISION_VALUES:
        raise HTTPException(400, "Decision must be none, accept, discrepancy or open.")
    comment = str((body or {}).get("comment") or "").strip()[:2000]
    if finding_id not in {f.get("id") for f in job_findings(job_id, job)}:
        raise HTTPException(404, "This finding is not part of this run.")
    return dict(id=finding_id, **save_decision(job_id, finding_id, decision, comment, job["user"]))


@app.get("/api/jobs/{job_id}/{kind}")
def download(request: Request, job_id: str, kind: str):
    job = own_job(request, job_id)
    if job["status"] != "done" or kind not in ("pdf", "xlsx"):
        raise HTTPException(404)
    stem = Path(job["name"]).stem
    if kind == "pdf":
        return FileResponse(Path(job["dir"]) / "tickmarked.pdf", filename=f"{stem}_tickmarked.pdf",
                            media_type="application/pdf")
    return FileResponse(Path(job["dir"]) / "report.xlsx", filename=f"{stem}_tieout_report.xlsx",
                        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.delete("/api/jobs/{job_id}")
def remove(request: Request, job_id: str):
    """Delete a finished result - or cancel a file that is still being read or is stuck running."""
    job = own_job(request, job_id)
    if job["status"] in ("reading", "queued", "running"):
        job.update(cancel=True, cancel_at=time.time(), status="cancelling", stage=None,
                   stage_done=None, stage_total=None)
        if job_id in QUEUE:
            QUEUE.remove(job_id)
        print(f"cancel requested firm={job['user']}", flush=True)
        return {"cancelling": True}          # the worker stops at the next page and removes the file
    if job_id in QUEUE:
        QUEUE.remove(job_id)
    delete_job(job_id)
    return {"deleted": True}


@app.get("/api/checks")
def checks():
    return [dict(check=c[0], code=c[1], name=c[2], meaning=c[3]) for c in tieout.CHECKS]


@app.get("/healthz")
def health():
    return JSONResponse({"ok": True, "ocr": tieout.HAVE_OCR})
