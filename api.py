"""
api.py
------
FastAPI asynchronous report generation service.
Handles API requests for generating investment reports via a background job queue.

Features:
  - Background task processing to avoid blocking HTTP requests
  - Status polling endpoints for job tracking
  - File streaming for downloading completed reports (Word, Excel, PDF, Autopsy)

Run:
  uvicorn api:app --host 0.0.0.0 --port 8000 --workers 4
"""

import os
import uuid
from typing import Optional, Dict
from pathlib import Path
from datetime import datetime
from fastapi import FastAPI, BackgroundTasks, HTTPException
from fastapi.responses import FileResponse
from pydantic import BaseModel

import logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger("api")

app = FastAPI(
    title="Tauric Research API",
    description="Automated Investment Research Pipeline v2.0",
    version="2.0.0",
)

# ---------------------------------------------------------------------------
# In-memory job queue (use Redis + Celery/RQ for production)
# ---------------------------------------------------------------------------
JOBS: Dict[str, dict] = {}

class GenerateRequest(BaseModel):
    ticker: str


# ---------------------------------------------------------------------------
# Background worker
# ---------------------------------------------------------------------------
def _process_report_job(job_id: str, ticker: str):
    """Background task to run the report pipeline."""
    from run_report import run_pipeline

    JOBS[job_id]["status"] = "processing"
    JOBS[job_id]["started_at"] = datetime.utcnow().isoformat() + "Z"
    
    try:
        logger.info(f"[API Job {job_id}] Starting pipeline for {ticker}")
        
        # Run the full pipeline
        outputs = run_pipeline(ticker)
        
        JOBS[job_id]["status"] = "completed"
        JOBS[job_id]["completed_at"] = datetime.utcnow().isoformat() + "Z"
        JOBS[job_id]["outputs"] = {
            "word":          outputs.get("word"),
            "excel":         outputs.get("excel"),
            "pdf":           outputs.get("pdf"),
            "trade_autopsy": outputs.get("trade_autopsy"),
        }
        JOBS[job_id]["valuation_summary"] = {
            "rating":           outputs["dcf"]["rating"],
            "intrinsic_value":  outputs["dcf"]["intrinsic_value"],
            "margin_of_safety": outputs["dcf"]["margin_of_safety"],
            "current_price":    outputs["dcf"]["current_price"],
            "wacc":             outputs["dcf"]["wacc"],
            "terminal_value_pct": outputs["dcf"].get("terminal_value_pct", 0),
        }
        
        logger.info(f"[API Job {job_id}] Completed successfully")

    except Exception as e:
        logger.error(f"[API Job {job_id}] Failed: {e}")
        JOBS[job_id]["status"] = "failed"
        JOBS[job_id]["error"] = str(e)


# ---------------------------------------------------------------------------
# Endpoints
# ---------------------------------------------------------------------------
@app.post("/reports/generate")
async def generate_report(req: GenerateRequest, background_tasks: BackgroundTasks):
    """Submit a ticker for report generation."""
    ticker = req.ticker.upper().strip()
    if not ticker:
        raise HTTPException(status_code=400, detail="Ticker is required")

    job_id = str(uuid.uuid4())
    
    JOBS[job_id] = {
        "job_id": job_id,
        "ticker": ticker,
        "status": "pending",
        "queued_at": datetime.utcnow().isoformat() + "Z",
        "outputs": {},
    }
    
    background_tasks.add_task(_process_report_job, job_id, ticker)
    
    return {
        "job_id": job_id,
        "ticker": ticker,
        "status": "pending",
        "message": "Report generation queued. Poll /reports/status/{job_id} for updates."
    }


@app.get("/reports/status/{job_id}")
async def get_report_status(job_id: str):
    """Check the status of a report generation job."""
    if job_id not in JOBS:
        raise HTTPException(status_code=404, detail="Job not found")
        
    return JOBS[job_id]


@app.get("/reports/download/{job_id}/{file_type}")
async def download_report(job_id: str, file_type: str):
    """
    Download a completed report file.
    file_type must be one of: word, excel, pdf, autopsy
    """
    if job_id not in JOBS:
        raise HTTPException(status_code=404, detail="Job not found")
        
    job = JOBS[job_id]
    
    if job["status"] != "completed":
        raise HTTPException(status_code=400, detail=f"Job is not completed (status: {job['status']})")
        
    outputs = job.get("outputs", {})
    
    # Map requested file type to internal key
    type_map = {
        "word": "word",
        "excel": "excel",
        "pdf": "pdf",
        "autopsy": "trade_autopsy"
    }
    
    internal_key = type_map.get(file_type.lower())
    if not internal_key:
        raise HTTPException(status_code=400, detail=f"Invalid file_type. Must be one of: {list(type_map.keys())}")
        
    file_path_str = outputs.get(internal_key)
    if not file_path_str:
        raise HTTPException(status_code=404, detail=f"File of type '{file_type}' was not generated for this job")
        
    file_path = Path(file_path_str)
    if not file_path.exists():
        raise HTTPException(status_code=404, detail="File has been deleted from the server")
        
    # Return file as download
    media_types = {
        "word": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        "excel": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "pdf": "application/pdf",
        "autopsy": "application/pdf"
    }
    
    return FileResponse(
        path=file_path,
        filename=file_path.name,
        media_type=media_types.get(file_type.lower(), "application/octet-stream")
    )


if __name__ == "__main__":
    import uvicorn
    # Local dev server
    uvicorn.run("api:app", host="127.0.0.0", port=8000, reload=True)
