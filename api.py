"""api.py — FastAPI web service for the GS1 Name Generator.

Endpoints:
  GET  /          → serves the browser UI
  GET  /health    → health check
  POST /generate  → accepts Excel upload, runs gs1_generator, returns output Excel
"""

import base64
import json
import os
import shutil
import sys
import tempfile
import urllib.request
from datetime import datetime, timezone
from pathlib import Path
from typing import List, Optional

sys.path.insert(0, str(Path(__file__).parent))

from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.responses import HTMLResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

from gs1_generator import process_excel_file

app = FastAPI(title="GS1 Name Generator")
app.mount("/static", StaticFiles(directory="static"), name="static")


# ── Routes ─────────────────────────────────────────────────────────────────

@app.get("/", response_class=HTMLResponse)
def index():
    return (Path(__file__).parent / "static" / "index.html").read_text(encoding="utf-8")


@app.get("/health")
def health():
    return {"status": "ok"}


@app.post("/generate")
async def generate(file: UploadFile = File(...)):
    if not file.filename or not file.filename.lower().endswith((".xlsx", ".xls")):
        raise HTTPException(status_code=400, detail="Only Excel files (.xlsx, .xls) are accepted.")

    with tempfile.TemporaryDirectory() as tmp:
        tmp_path = Path(tmp)
        input_path = tmp_path / file.filename
        output_path = tmp_path / "gs1_output.xlsx"

        with input_path.open("wb") as fh:
            shutil.copyfileobj(file.file, fh)

        try:
            process_excel_file(str(input_path), str(output_path))
        except Exception as exc:
            raise HTTPException(status_code=422, detail=str(exc))

        report_b64 = base64.b64encode(output_path.read_bytes()).decode()

    return JSONResponse({
        "report_b64": report_b64,
        "filename": "gs1_output.xlsx",
    })


# ── Bug report ─────────────────────────────────────────────────────────────

_GITHUB_REPO = os.environ.get("GITHUB_REPO", "yolinab/GS1-Name-Generator")


class BugReportRequest(BaseModel):
    message: str


@app.post("/report-bug")
async def report_bug(body: BugReportRequest):
    token = os.environ.get("GITHUB_TOKEN", "")
    timestamp = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC")

    issue_body = f"**Submitted:** {timestamp}\n\n### User message\n{body.message.strip() or '_No message provided._'}"
    issue_title = f"[Bug Report] {(body.message.strip()[:60] + '…') if len(body.message.strip()) > 60 else body.message.strip() or timestamp}"

    print(f"[BUG REPORT {timestamp}] {body.message[:200]}")

    if not token:
        return {"status": "logged", "note": "Logged to server output (GITHUB_TOKEN not configured)."}

    payload = json.dumps({"title": issue_title, "body": issue_body, "labels": ["bug"]}).encode()
    req = urllib.request.Request(
        f"https://api.github.com/repos/{_GITHUB_REPO}/issues",
        data=payload,
        headers={
            "Authorization": f"Bearer {token}",
            "Accept": "application/vnd.github+json",
            "X-GitHub-Api-Version": "2022-11-28",
            "Content-Type": "application/json",
            "User-Agent": "gs1-name-generator",
        },
    )

    try:
        with urllib.request.urlopen(req, timeout=10) as resp:
            resp_data = json.loads(resp.read().decode())
            issue_url = resp_data.get("html_url", "")
        print(f"[BUG REPORT] GitHub issue created: {issue_url}")
    except Exception as exc:
        print(f"[BUG REPORT] GitHub API error: {exc}")
        raise HTTPException(status_code=500, detail="Could not create bug report. The report has been logged.")

    return {"status": "sent"}
