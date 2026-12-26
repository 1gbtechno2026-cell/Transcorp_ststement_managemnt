"""FastAPI app: fetch statements from the Transcorp portal, or build them from an uploaded CSV/Excel file.

Run:  uvicorn app.main:app --reload   then open http://127.0.0.1:8000
"""
from __future__ import annotations

import threading
import uuid
from datetime import date, datetime
from pathlib import Path

from fastapi import FastAPI, File, HTTPException, Query, UploadFile
from fastapi.responses import FileResponse, Response
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

from . import config, downloader
from .parser import ParseError, Transaction, mask_card, parse_file
from .pdf import render_pdf
from .statement import build_statement, cards_in

STATIC = Path(__file__).parent / "static"
app = FastAPI(title="Transcorp Card Statement")
app.mount("/static", StaticFiles(directory=STATIC), name="static")

# In-memory stores (local single-user tool; cleared on restart).
UPLOADS: dict[str, list[Transaction]] = {}
JOBS: dict[str, dict] = {}
JOB_LOCK = threading.Lock()


@app.get("/")
def index():
    return FileResponse(STATIC / "index.html")


# ---------- Portal fetch ----------

class FetchRequest(BaseModel):
    date_from: date
    date_to: date


@app.get("/api/portal/status")
def portal_status():
    status = {"config_ok": False, "cards": [], "error": None}
    try:
        downloader.load_config()
        status["config_ok"] = True
        status["cards"] = [mask_card(c.card_number) for c in downloader.load_cards(downloader.DEFAULT_CARDS)]
    except Exception as e:
        status["error"] = str(e)
    return status


@app.post("/api/portal/fetch")
def portal_fetch(req: FetchRequest):
    if req.date_from > req.date_to:
        raise HTTPException(400, "'From' date must be on or before 'To' date.")
    with JOB_LOCK:
        if any(j["state"] == "running" for j in JOBS.values()):
            raise HTTPException(409, "A fetch is already running.")
        job_id = uuid.uuid4().hex[:10]
        JOBS[job_id] = {"state": "running", "log": [], "results": []}
    job = JOBS[job_id]

    def log(msg: str):
        job["log"].append(f"{datetime.now():%H:%M:%S}  {msg}")

    def work():
        try:
            res = downloader.run(req.date_from, req.date_to, log=log)
            job["results"] = [r.__dict__ for r in res]
            job["state"] = "done"
        except Exception as e:
            log(f"ERROR: {e}")
            job["state"] = "error"

    threading.Thread(target=work, daemon=True).start()
    return {"job_id": job_id}


@app.get("/api/portal/jobs/{job_id}")
def job_status(job_id: str):
    if job_id not in JOBS:
        raise HTTPException(404, "Unknown job")
    return JOBS[job_id]


@app.get("/api/files")
def list_files():
    out = downloader.OUT_DIR
    if not out.exists():
        return []
    files = [p for p in out.rglob("*") if p.is_file()]
    files.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    return [{"path": p.relative_to(out).as_posix(), "size": p.stat().st_size,
             "modified": datetime.fromtimestamp(p.stat().st_mtime).isoformat(timespec="seconds")} for p in files[:200]]


@app.get("/api/files/{path:path}")
def get_file(path: str):
    out = downloader.OUT_DIR.resolve()
    target = (out / path).resolve()
    if out not in target.parents or not target.is_file():
        raise HTTPException(404, "File not found")
    return FileResponse(target, filename=target.name)


# ---------- From uploaded file ----------

@app.post("/api/upload")
async def upload(file: UploadFile = File(...)):
    content = await file.read()
    if len(content) > config.MAX_UPLOAD_MB * 1024 * 1024:
        raise HTTPException(413, f"File larger than {config.MAX_UPLOAD_MB} MB")
    try:
        txns, warnings = parse_file(file.filename or "", content)
    except ParseError as e:
        raise HTTPException(400, str(e))
    upload_id = uuid.uuid4().hex
    UPLOADS[upload_id] = txns
    dates = [t.date for t in txns]
    return {
        "upload_id": upload_id,
        "count": len(txns),
        "cards": [{"value": c, "label": mask_card(c) if c != "DEFAULT" else "All transactions"} for c in cards_in(txns)],
        "min_date": min(dates).isoformat(),
        "max_date": max(dates).isoformat(),
        "warnings": warnings[:20],
    }


def _statement(upload_id: str, card: str | None, date_from: date | None, date_to: date | None):
    if upload_id not in UPLOADS:
        raise HTTPException(404, "Upload not found or expired. Please upload the file again.")
    if date_from and date_to and date_from > date_to:
        raise HTTPException(400, "'From' date must be on or before 'To' date.")
    return build_statement(UPLOADS[upload_id], card, date_from, date_to)


@app.get("/api/statement")
def statement(upload_id: str, card: str | None = None,
              date_from: date | None = Query(None), date_to: date | None = Query(None)):
    return _statement(upload_id, card, date_from, date_to).to_json()


@app.get("/api/statement/pdf")
def statement_pdf(upload_id: str, card: str | None = None,
                  date_from: date | None = Query(None), date_to: date | None = Query(None)):
    st = _statement(upload_id, card, date_from, date_to)
    last4 = "".join(ch for ch in st.card_number if ch.isdigit())[-4:] or "card"
    name = f"Transcorp_Statement_{last4}_{st.period_from:%Y%m%d}_{st.period_to:%Y%m%d}.pdf"
    return Response(render_pdf(st), media_type="application/pdf",
                    headers={"Content-Disposition": f'attachment; filename="{name}"'})
