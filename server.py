"""TieOut web app (v1) - replaces the Streamlit portal.

Run locally:   uvicorn server:app --reload        then open http://localhost:8000
Settings (environment variables):
  TIEOUT_USERS    "firm1:password1,firm2:password2"   (required in production; without it: demo / demo)
  SESSION_SECRET  any long random string               (required in production; keeps logins signed)
  KEEP_MINUTES    how long results stay downloadable  (default 30, then files are deleted)

Privacy: uploads and outputs live only in a temporary folder per job and are deleted when the download
window expires, when the user clicks "Delete now", or when the server restarts. Nothing is written to a
database. The log line per run holds firm, page count and check counts - never file names or figures.
"""
import hmac
import os
import secrets
import shutil
import tempfile
import threading
import time
import uuid
from pathlib import Path

import pdfplumber
from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse, RedirectResponse
from starlette.concurrency import run_in_threadpool
from starlette.middleware.sessions import SessionMiddleware

import tieout

APP_NAME = "TieOut"
MAX_MB = 25
KEEP = int(os.environ.get("KEEP_MINUTES", "30")) * 60
ROOT = Path(tempfile.gettempdir()) / "tieout_jobs"
shutil.rmtree(ROOT, ignore_errors=True)  # anything left from before a restart is deleted
ROOT.mkdir(parents=True, exist_ok=True)
STATIC = Path(__file__).parent / "web"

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


def delete_job(job_id):
    job = JOBS.pop(job_id, None)
    if job:
        shutil.rmtree(job["dir"], ignore_errors=True)


def sweeper():
    while True:
        time.sleep(60)
        for jid, job in list(JOBS.items()):
            if time.time() - job["created"] > KEEP and job["status"] in ("done", "failed", "choose"):
                delete_job(jid)


threading.Thread(target=sweeper, daemon=True).start()


def process(job_id):
    job = JOBS.get(job_id)
    if not job:
        return
    with ENGINE:
        if job_id in QUEUE:
            QUEUE.remove(job_id)
        if job_id not in JOBS:
            return
        job["status"], job["started"] = "running", time.time()
        d = Path(job["dir"])
        cur, pri = d / "current.pdf", (d / "prior.pdf" if (d / "prior.pdf").exists() else None)
        try:
            with pdfplumber.open(cur) as pdf:
                job["pages"] = len(pdf.pages)
            results, _ = tieout.run(str(cur), str(pri) if pri else None, skip=job.get("skip"))
            ocr = sorted(p + 1 for p in getattr(tieout.read_pdf, "ocr_pages", set()))
            was_marked = bool(getattr(tieout.read_pdf, "legend_pages", set()))
            tieout.write_excel(results, d / "report.xlsx", job["name"])
            tieout.write_marked_pdf(str(cur), results, d / "tickmarked.pdf", job["name"])
            for f in ("current.pdf", "prior.pdf"):   # the uploads are not needed any more
                (d / f).unlink(missing_ok=True)
            by_check = {}
            for r in results:
                c = by_check.setdefault(r.check, [0, 0, 0])
                c[0 if r.ok else 1 if r.ok is False else 2] += 1
            codes = {name: code for name, code, *_ in tieout.CHECKS}
            job.update(
                status="done", seconds=round(time.time() - job["started"]), ocr_pages=ocr, was_marked=was_marked,
                checks=len(results), agree=sum(r.ok is True for r in results),
                exceptions=sum(r.ok is False for r in results), review=sum(r.ok is None for r in results),
                by_check=[dict(check=k, code=codes.get(k, ""), agree=v[0], exceptions=v[1], review=v[2])
                          for k, v in by_check.items()],
                items=[dict(status="Exception" if r.ok is False else "Review", page=r.page + 1, check=r.check,
                            where=r.where, line=r.item, column=r.col, shown=tieout.fmt(r.shown),
                            expected=tieout.fmt(r.expected), comment=r.detail)
                       for r in results if r.ok is not True])
            print(f"run firm={job['user']} pages={job['pages']} checks={job['checks']} "
                  f"exceptions={job['exceptions']} seconds={job['seconds']}", flush=True)
        except Exception as e:  # noqa: BLE001 - report any engine failure to the user
            job.update(status="failed", error=f"Could not process this file ({type(e).__name__}: {e}).")
            print(f"failed firm={job['user']} error={type(e).__name__}", flush=True)


# ---------- pages ----------

@app.get("/", response_class=HTMLResponse)
def home(request: Request):
    page = "app.html" if request.session.get("user") in users() else "login.html"
    return (STATIC / page).read_text().replace("{{APP}}", APP_NAME)


@app.get("/privacy", response_class=HTMLResponse)
def privacy():
    return (STATIC / "privacy.html").read_text().replace("{{APP}}", APP_NAME).replace("{{KEEP}}", str(KEEP // 60))


@app.get("/static/{name}")
def static(name: str):
    f = STATIC / Path(name).name
    if not f.exists() or f.suffix not in (".css", ".js", ".svg"):
        raise HTTPException(404)
    return FileResponse(f)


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
    if sum(1 for j in JOBS.values() if j["user"] == user and j["status"] in ("queued", "running")) >= 2:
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
    try:
        sections = await run_in_threadpool(tieout.scan_sections, str(d / "current.pdf"))
    except Exception:  # noqa: BLE001 - a PDF pdfplumber cannot open
        shutil.rmtree(d, ignore_errors=True)
        raise HTTPException(400, "This PDF could not be read.")
    JOBS[job_id] = dict(user=user, status="choose", created=time.time(), dir=str(d),
                        name=Path(current.filename or "statements.pdf").name,
                        prior_name=Path(prior.filename).name if prior is not None and prior.filename else None,
                        sections=sections, pages=sections[-1]["pages"][1] if sections else 0)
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
    out = {k: v for k, v in job.items() if k not in ("dir", "user", "skip")}
    out["id"] = jid
    out["expires_in"] = max(0, round((job["created"] + KEEP - time.time()) / 60))
    if job["status"] == "queued":
        out["position"] = QUEUE.index(jid) + 1 if jid in QUEUE else 1
    if job["status"] == "running":
        out["elapsed"] = round(time.time() - job["started"])
    return out


@app.get("/api/jobs/{job_id}")
def get_job(request: Request, job_id: str):
    return job_view(job_id, own_job(request, job_id))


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
    own_job(request, job_id)
    if JOBS[job_id]["status"] == "running":
        raise HTTPException(409, "This file is still running.")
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
