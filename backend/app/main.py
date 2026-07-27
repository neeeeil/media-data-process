"""FastAPI entry point for Media Data Process."""

from __future__ import annotations

import shutil
from datetime import date, datetime
import os
from pathlib import Path
from uuid import uuid4

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse

from .processor import process_workbook

BASE_DIR = Path(__file__).resolve().parents[1]
STORAGE_DIR = BASE_DIR / "storage"
UPLOAD_DIR = STORAGE_DIR / "uploads"
OUTPUT_DIR = STORAGE_DIR / "outputs"

app = FastAPI(title="Media Data Process", version="0.1.0")
cors_origins = [
    origin.strip()
    for origin in os.getenv("CORS_ORIGINS", "http://localhost:5173,http://127.0.0.1:5173").split(",")
    if origin.strip()
]
app.add_middleware(
    CORSMiddleware,
    allow_origins=cors_origins,
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


@app.get("/health")
def health() -> dict[str, str]:
    return {"status": "ok"}


@app.post("/api/process")
async def process_excel(
    file: UploadFile = File(...),
    start_date: str = Form(...),
    end_date: str = Form(...),
) -> dict:
    if not file.filename or not file.filename.lower().endswith(".xlsx"):
        raise HTTPException(status_code=400, detail="请上传 .xlsx 文件")

    try:
        start = _parse_date(start_date)
        end = _parse_date(end_date)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail="日期格式必须是 YYYY-MM-DD") from exc
    if start > end:
        raise HTTPException(status_code=400, detail="开始日期不能晚于结束日期")

    UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    job_id = uuid4().hex
    input_path = UPLOAD_DIR / f"{job_id}.xlsx"
    safe_stem = Path(file.filename).stem.replace("/", "_").replace("\\", "_")
    output_filename = f"{safe_stem}_处理结果.xlsx"
    output_path = OUTPUT_DIR / f"{job_id}_{output_filename}"

    with input_path.open("wb") as handle:
        shutil.copyfileobj(file.file, handle)

    try:
        summary = process_workbook(input_path, output_path, start, end)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:  # noqa: BLE001 - API should return a user-friendly error.
        raise HTTPException(status_code=500, detail=f"处理失败: {exc}") from exc

    return {
        "download_id": job_id,
        "download_filename": output_filename,
        "download_url": f"/api/download/{job_id}",
        "summary": summary,
    }


@app.get("/api/download/{download_id}")
def download(download_id: str) -> FileResponse:
    matches = list(OUTPUT_DIR.glob(f"{download_id}_*.xlsx"))
    if not matches:
        raise HTTPException(status_code=404, detail="文件不存在或已过期")
    path = matches[0]
    filename = path.name.split("_", 1)[1] if "_" in path.name else path.name
    return FileResponse(
        path,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=filename,
    )


def _parse_date(value: str) -> date:
    return datetime.strptime(value, "%Y-%m-%d").date()
