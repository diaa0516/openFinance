import os
import uuid
import time
import asyncio
from typing import Optional, Dict
from pathlib import Path
from datetime import datetime
from fastapi import FastAPI, BackgroundTasks, HTTPException
from fastapi.responses import FileResponse, HTMLResponse
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel

app = FastAPI()

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

JOBS: Dict[str, dict] = {}

class GenerateRequest(BaseModel):
    ticker: str

async def _process_report_job(job_id: str, ticker: str):
    JOBS[job_id]["status"] = "processing"
    JOBS[job_id]["started_at"] = datetime.utcnow().isoformat() + "Z"
    
    # Simulate processing time for demo
    for i in range(5):
        await asyncio.sleep(1)
        
    JOBS[job_id]["status"] = "completed"
    JOBS[job_id]["completed_at"] = datetime.utcnow().isoformat() + "Z"
    JOBS[job_id]["outputs"] = {
        "word":          "dummy.docx",
        "excel":         "dummy.xlsx",
        "pdf":           "dummy.pdf",
        "trade_autopsy": "dummy.pdf",
    }
    JOBS[job_id]["valuation_summary"] = {
        "rating":           "BUY",
        "intrinsic_value":  215.50,
        "margin_of_safety": 0.15,
        "current_price":    187.35,
        "wacc":             0.09,
        "terminal_value_pct": 0.60,
    }

@app.post("/reports/generate")
async def generate_report(req: GenerateRequest, background_tasks: BackgroundTasks):
    ticker = req.ticker.upper().strip()
    job_id = str(uuid.uuid4())
    
    JOBS[job_id] = {
        "job_id": job_id,
        "ticker": ticker,
        "status": "pending",
        "queued_at": datetime.utcnow().isoformat() + "Z",
        "outputs": {},
    }
    
    background_tasks.add_task(_process_report_job, job_id, ticker)
    return {"job_id": job_id, "ticker": ticker, "status": "pending"}

@app.get("/reports/status/{job_id}")
async def get_report_status(job_id: str):
    if job_id not in JOBS:
        raise HTTPException(status_code=404, detail="Job not found")
    return JOBS[job_id]

@app.get("/reports/download/{job_id}/{file_type}")
async def download_report(job_id: str, file_type: str):
    file_type = file_type.lower()
    if file_type == "pdf":
        path = Path("reports/AAPL_2026-07-29_Trade_Autopsy.pdf")
        media_type = "application/pdf"
    elif file_type == "excel":
        path = Path("templates/dcf_model.xlsx")
        media_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    else:
        path = Path("templates/investment_memo.docx")
        media_type = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        
    if not path.exists():
        raise HTTPException(status_code=404, detail="File not found on server")
        
    # Return file as download
    return FileResponse(path=path, filename=f"Demo_{file_type.upper()}_{path.name}", media_type=media_type)


@app.get("/")
async def get_ui():
    html_content = Path("demo_ui.html").read_text(encoding="utf-8")
    return HTMLResponse(content=html_content)
