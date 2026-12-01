"""FastAPI web app: upload a buildsheet, review/edit generated CSVs, download.

Run with: uvicorn buildsheet.web.app:app --host 0.0.0.0 --port 8000
"""

from __future__ import annotations

import tempfile
import uuid
from pathlib import Path

from fastapi import FastAPI, HTTPException, UploadFile
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

from . import planner

app = FastAPI(title="Buildsheet")

STATIC_DIR = Path(__file__).parent / "static"
SESSIONS: dict[str, Path] = {}


@app.post("/api/upload")
async def upload(file: UploadFile):
    session_id = uuid.uuid4().hex
    session_dir = Path(tempfile.mkdtemp(prefix=f"buildsheet-{session_id}-"))
    xlsx_path = session_dir / (file.filename or "upload.xlsx")
    xlsx_path.write_bytes(await file.read())
    SESSIONS[session_id] = xlsx_path
    return {
        "session_id": session_id,
        "filename": file.filename,
        "subsets": planner.SUBSETS,
    }


class PlanRequest(BaseModel):
    session_id: str
    vendor: str
    subset: str
    unity_cos: str | None = None


@app.post("/api/plan")
def plan(req: PlanRequest):
    xlsx_path = SESSIONS.get(req.session_id)
    if xlsx_path is None:
        raise HTTPException(404, "Unknown or expired session. Please re-upload.")
    try:
        files = planner.plan(req.vendor, req.subset, xlsx_path, req.unity_cos)
    except Exception as exc:  # surface to the UI instead of a bare 500 page
        raise HTTPException(400, str(exc)) from exc
    return {
        "files": [
            {
                "filename": f.filename,
                "columns": f.columns,
                "rows": f.rows.reindex(columns=f.columns).fillna("").astype(str).to_dict(orient="records"),
            }
            for f in files
        ]
    }


@app.get("/")
def index():
    return FileResponse(STATIC_DIR / "index.html")


app.mount("/static", StaticFiles(directory=STATIC_DIR), name="static")
