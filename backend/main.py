from __future__ import annotations

import re
import threading
import time
import uuid
from dataclasses import asdict
from pathlib import Path
from typing import Dict, Optional

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, Response
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

from ai_planner import (
    generate_deck_outline,
    generate_redesign_outline,
    revise_deck_outline,
    test_gemini_connection,
)
from config import (
    AVAILABLE_MODELS,
    THEMES,
    get_gemini_api_key,
    get_gemini_model,
    get_masked_api_key,
    save_ai_settings,
)
from excel_parser import ParsedWorkbook, parse_excel_bytes
from models import AnalyzeResponse, ExportRequest, ReviseRequest, ReviseResponse
from pptx_builder import build_pptx_bytes
from pptx_parser import ParsedPresentation, parse_pptx_bytes
from pro_designer import generate_pro_deck, rebuild_pro_with_theme, revise_pro_deck

app = FastAPI(title="DeckStudio Pro — Excel & PPTX AI Designer", version="2.0.0")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# In-memory session & job storage (keeps last 25 sessions / 40 jobs)
SESSIONS: Dict[str, ParsedWorkbook | ParsedPresentation] = {}
PRO_SESSIONS: Dict[str, dict] = {}
PRO_JOBS: Dict[str, dict] = {}
MAX_SESSIONS = 25


def _store_session(source: ParsedWorkbook | ParsedPresentation) -> str:
    if len(SESSIONS) >= MAX_SESSIONS:
        oldest_key = next(iter(SESSIONS))
        del SESSIONS[oldest_key]
    sid = uuid.uuid4().hex[:12]
    SESSIONS[sid] = source
    return sid


class AiSettingsRequest(BaseModel):
    api_key: Optional[str] = None
    model: str = "gemini-4-hydrogen"
    verify: bool = True


@app.get("/api/health")
def health():
    configured = bool(get_gemini_api_key())
    return {
        "status": "ok",
        "gemini_configured": configured,
        "gemini_model": get_gemini_model() if configured else get_gemini_model(),
        "api_key_masked": get_masked_api_key(),
        "available_models": AVAILABLE_MODELS,
        "themes": [asdict(t) for t in THEMES.values()],
    }


@app.post("/api/settings/ai")
def update_ai_settings(req: AiSettingsRequest):
    key_to_use = req.api_key.strip() if req.api_key is not None and req.api_key.strip() else get_gemini_api_key()
    if not key_to_use:
        raise HTTPException(status_code=400, detail="Masukkan Gemini API Key dari Google AI Studio terlebih dahulu.")

    if req.verify:
        ok, message = test_gemini_connection(key_to_use, req.model)
        if not ok:
            raise HTTPException(status_code=400, detail=message)
    else:
        message = f"Pengaturan disimpan ({req.model})."

    save_ai_settings(api_key=key_to_use, model=req.model)
    return {
        "status": "ok",
        "message": message,
        "gemini_configured": True,
        "gemini_model": get_gemini_model(),
        "api_key_masked": get_masked_api_key(),
    }


@app.delete("/api/settings/ai")
def clear_ai_settings():
    save_ai_settings(api_key="", model=get_gemini_model())
    return {
        "status": "ok",
        "gemini_configured": False,
        "api_key_masked": None,
    }


@app.post("/api/analyze", response_model=AnalyzeResponse)
async def analyze_source(
    file: UploadFile = File(...),
    prompt: str = Form(""),
    language: str = Form("auto"),
):
    filename = file.filename or "document.xlsx"
    lower_name = filename.lower()
    is_excel = lower_name.endswith((".xlsx", ".xlsm"))
    is_pptx = lower_name.endswith(".pptx")

    if not (is_excel or is_pptx):
        raise HTTPException(
            status_code=400,
            detail="Format file harus Excel (.xlsx, .xlsm) atau PowerPoint (.pptx).",
        )

    raw_bytes = await file.read()
    if not raw_bytes:
        raise HTTPException(status_code=400, detail="File yang di-upload kosong.")
    if len(raw_bytes) > 35 * 1024 * 1024:
        raise HTTPException(status_code=400, detail="Ukuran file maksimal 35 MB.")

    if is_pptx:
        try:
            pptx_doc = parse_pptx_bytes(raw_bytes, filename)
        except Exception as exc:
            raise HTTPException(status_code=422, detail=f"Gagal membaca PowerPoint: {exc}") from exc

        session_id = _store_session(pptx_doc)
        outline, assistant_msg, ai_mode, ai_model = generate_redesign_outline(
            pptx_doc=pptx_doc,
            user_prompt=prompt,
            language=language,
        )
        return AnalyzeResponse(
            session_id=session_id,
            filename=filename,
            source_type="pptx",
            ai_mode=ai_mode,  # type: ignore[arg-type]
            ai_model=ai_model,
            sheets=pptx_doc.to_previews(),
            outline=outline,
            assistant_message=assistant_msg,
        )

    try:
        workbook = parse_excel_bytes(raw_bytes, filename)
    except Exception as exc:
        raise HTTPException(status_code=422, detail=f"Gagal membaca Excel: {exc}") from exc

    session_id = _store_session(workbook)
    outline, assistant_msg, ai_mode, ai_model = generate_deck_outline(
        workbook=workbook,
        user_prompt=prompt,
        language=language,
    )

    return AnalyzeResponse(
        session_id=session_id,
        filename=filename,
        source_type="excel",
        ai_mode=ai_mode,  # type: ignore[arg-type]
        ai_model=ai_model,
        sheets=workbook.to_previews(),
        outline=outline,
        assistant_message=assistant_msg,
    )


@app.post("/api/revise", response_model=ReviseResponse)
async def revise_outline(req: ReviseRequest):
    workbook = SESSIONS.get(req.session_id)
    if workbook is None:
        raise HTTPException(
            status_code=404,
            detail="Sesi file Excel sudah kedaluwarsa. Silakan upload ulang file Excel.",
        )

    updated, msg, ai_mode = revise_deck_outline(
        workbook=workbook,
        current_outline=req.current_outline,
        instruction=req.instruction,
    )
    return ReviseResponse(
        outline=updated,
        assistant_message=msg,
        ai_mode=ai_mode,  # type: ignore[arg-type]
    )


@app.post("/api/export")
async def export_pptx(req: ExportRequest):
    try:
        pptx_bytes = build_pptx_bytes(
            outline=req.outline,
            theme_id=req.theme_id,
            accent_color=req.accent_color,
            logo_base64=req.logo_base64,
            company_name=req.company_name,
        )
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Gagal membangun PowerPoint: {exc}") from exc

    safe_name = re.sub(r"[^a-zA-Z0-9_\- ]+", "", req.outline.deck_title).strip() or "Presentasi"
    safe_name = re.sub(r"\s+", "_", safe_name)[:60]
    return Response(
        content=pptx_bytes,
        media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        headers={
            "Content-Disposition": f'attachment; filename="{safe_name}.pptx"',
        },
    )


class ProReviseRequest(BaseModel):
    session_id: str
    instruction: str
    theme_id: str = "corporate_raker"
    accent_color: Optional[str] = None
    company_name: Optional[str] = None
    logo_base64: Optional[str] = None


class ProRethemeRequest(BaseModel):
    session_id: str
    theme_id: str = "corporate_raker"
    accent_color: Optional[str] = None
    company_name: Optional[str] = None
    logo_base64: Optional[str] = None


@app.get("/api/pro/jobs/{job_id}")
async def pro_job_status(job_id: str):
    job = PRO_JOBS.get(job_id)
    if not job:
        raise HTTPException(status_code=404, detail="Job tidak ditemukan atau server baru saja restart.")
    elapsed = int(round((job.get("finished_at") or time.time()) - job["started_at"]))
    return {
        "job_id": job_id,
        "status": job["status"],
        "stage": job["stage"],
        "elapsed_seconds": elapsed,
        "result": job.get("result"),
        "error": job.get("error"),
    }


@app.post("/api/pro/generate")
async def pro_generate(
    file: UploadFile = File(...),
    prompt: str = Form(""),
    language: str = Form("auto"),
    theme_id: str = Form("corporate_raker"),
    accent_color: str = Form(""),
    company_name: str = Form(""),
    logo_base64: str = Form(""),
):
    if not get_gemini_api_key():
        raise HTTPException(
            status_code=400,
            detail="Mode Pro membutuhkan Gemini API Key. Pasang API Key lewat tombol Pengaturan AI di kanan atas.",
        )

    filename = file.filename or "document.xlsx"
    lower_name = filename.lower()
    is_excel = lower_name.endswith((".xlsx", ".xlsm"))
    is_pptx = lower_name.endswith(".pptx")

    if not (is_excel or is_pptx):
        raise HTTPException(
            status_code=400,
            detail="Format file harus Excel (.xlsx, .xlsm) atau PowerPoint (.pptx).",
        )

    raw_bytes = await file.read()
    if not raw_bytes:
        raise HTTPException(status_code=400, detail="File yang di-upload kosong.")
    if len(raw_bytes) > 35 * 1024 * 1024:
        raise HTTPException(status_code=400, detail="Ukuran file maksimal 35 MB.")

    try:
        if is_pptx:
            parsed = parse_pptx_bytes(raw_bytes, filename)
            source_type = "pptx"
        else:
            parsed = parse_excel_bytes(raw_bytes, filename)
            source_type = "excel"
    except Exception as exc:
        raise HTTPException(status_code=422, detail=f"Gagal membaca file: {exc}") from exc

    dossier = parsed.to_ai_dossier()
    job_id = uuid.uuid4().hex[:12]
    preferred_model = get_gemini_model() or "gemini-4-neon"

    if len(PRO_JOBS) >= 40:
        del PRO_JOBS[next(iter(PRO_JOBS))]

    PRO_JOBS[job_id] = {
        "status": "running",
        "stage": f"Data diekstrak dari {filename}. Memulai Mode Pro ({preferred_model})...",
        "started_at": time.time(),
        "finished_at": None,
        "result": None,
        "error": None,
    }

    def _worker():
        def on_progress(msg: str):
            PRO_JOBS[job_id]["stage"] = msg

        try:
            result = generate_pro_deck(
                source_dossier=dossier,
                filename=filename,
                user_prompt=prompt,
                language=language,
                theme_id=theme_id,
                accent_color=accent_color or None,
                company_name=company_name or None,
                logo_base64=logo_base64 or None,
                preferred_model=preferred_model,
                progress_cb=on_progress,
            )
            if len(PRO_SESSIONS) >= MAX_SESSIONS:
                del PRO_SESSIONS[next(iter(PRO_SESSIONS))]

            PRO_SESSIONS[result.session_id] = {
                "source_dossier": dossier,
                "filename": filename,
                "source_type": source_type,
                "script_code": result.script_code,
                "pptx_path": result.pptx_path,
                "deck_title": result.deck_title,
                "theme_id": theme_id,
                "accent_color": accent_color or None,
                "company_name": company_name or None,
                "logo_base64": logo_base64 or None,
            }
            PRO_JOBS[job_id]["result"] = {
                "session_id": result.session_id,
                "filename": filename,
                "source_type": source_type,
                "deck_title": result.deck_title,
                "model_used": result.model_used,
                "slides": result.slides_summary,
                "assistant_message": result.assistant_message,
            }
            PRO_JOBS[job_id]["stage"] = "Selesai!"
            PRO_JOBS[job_id]["status"] = "done"
        except Exception as exc:
            PRO_JOBS[job_id]["error"] = str(exc)
            PRO_JOBS[job_id]["stage"] = "Gagal memproses presentasi."
            PRO_JOBS[job_id]["status"] = "error"
        finally:
            PRO_JOBS[job_id]["finished_at"] = time.time()

    threading.Thread(target=_worker, daemon=True).start()
    return {
        "job_id": job_id,
        "status": "running",
        "stage": PRO_JOBS[job_id]["stage"],
    }


@app.post("/api/pro/revise")
async def pro_revise(req: ProReviseRequest):
    sess = PRO_SESSIONS.get(req.session_id)
    if not sess:
        raise HTTPException(status_code=404, detail="Sesi Mode Pro sudah kedaluwarsa. Silakan upload ulang file.")

    job_id = uuid.uuid4().hex[:12]
    preferred_model = get_gemini_model() or "gemini-4-neon"
    if len(PRO_JOBS) >= 40:
        del PRO_JOBS[next(iter(PRO_JOBS))]

    PRO_JOBS[job_id] = {
        "status": "running",
        "stage": f"Mengirim permintaan revisi ke {preferred_model}...",
        "started_at": time.time(),
        "finished_at": None,
        "result": None,
        "error": None,
    }

    def _worker():
        def on_progress(msg: str):
            PRO_JOBS[job_id]["stage"] = msg

        try:
            result = revise_pro_deck(
                session_id=req.session_id,
                source_dossier=sess["source_dossier"],
                filename=sess["filename"],
                current_code=sess["script_code"],
                instruction=req.instruction,
                theme_id=req.theme_id or sess["theme_id"],
                accent_color=req.accent_color if req.accent_color is not None else sess["accent_color"],
                company_name=req.company_name if req.company_name is not None else sess["company_name"],
                logo_base64=req.logo_base64 if req.logo_base64 is not None else sess["logo_base64"],
                preferred_model=preferred_model,
                progress_cb=on_progress,
            )
            sess["script_code"] = result.script_code
            sess["pptx_path"] = result.pptx_path
            sess["deck_title"] = result.deck_title
            sess["theme_id"] = req.theme_id or sess["theme_id"]

            PRO_JOBS[job_id]["result"] = {
                "deck_title": result.deck_title,
                "model_used": result.model_used,
                "slides": result.slides_summary,
                "assistant_message": result.assistant_message,
            }
            PRO_JOBS[job_id]["stage"] = "Revisi selesai!"
            PRO_JOBS[job_id]["status"] = "done"
        except Exception as exc:
            PRO_JOBS[job_id]["error"] = str(exc)
            PRO_JOBS[job_id]["stage"] = "Revisi gagal."
            PRO_JOBS[job_id]["status"] = "error"
        finally:
            PRO_JOBS[job_id]["finished_at"] = time.time()

    threading.Thread(target=_worker, daemon=True).start()
    return {
        "job_id": job_id,
        "status": "running",
        "stage": PRO_JOBS[job_id]["stage"],
    }


@app.post("/api/pro/retheme")
async def pro_retheme(req: ProRethemeRequest):
    sess = PRO_SESSIONS.get(req.session_id)
    if not sess:
        raise HTTPException(status_code=404, detail="Sesi Mode Pro sudah kedaluwarsa.")

    try:
        out_path, summaries = rebuild_pro_with_theme(
            session_id=req.session_id,
            filename=sess["filename"],
            current_code=sess["script_code"],
            theme_id=req.theme_id,
            accent_color=req.accent_color if req.accent_color is not None else sess["accent_color"],
            company_name=req.company_name if req.company_name is not None else sess["company_name"],
            logo_base64=req.logo_base64 if req.logo_base64 is not None else sess["logo_base64"],
        )
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    sess["pptx_path"] = out_path
    sess["theme_id"] = req.theme_id
    return {"status": "ok", "slides": summaries}


@app.get("/api/pro/download/{session_id}")
async def pro_download(session_id: str):
    sess = PRO_SESSIONS.get(session_id)
    if not sess or not sess["pptx_path"].exists():
        raise HTTPException(status_code=404, detail="File PowerPoint tidak ditemukan. Silakan generate ulang.")

    safe_name = re.sub(r"[^a-zA-Z0-9_\- ]+", "", sess["deck_title"]).strip() or "Presentasi_Pro"
    safe_name = re.sub(r"\s+", "_", safe_name)[:60]
    return Response(
        content=sess["pptx_path"].read_bytes(),
        media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        headers={
            "Content-Disposition": f'attachment; filename="{safe_name}_Pro.pptx"',
        },
    )


# Serve built React SPA in production (Docker / Dokploy)
STATIC_DIR = Path(__file__).parent / "static"
if STATIC_DIR.is_dir():
    assets_dir = STATIC_DIR / "assets"
    if assets_dir.is_dir():
        app.mount("/assets", StaticFiles(directory=str(assets_dir)), name="assets")

    @app.get("/{full_path:path}")
    async def serve_spa(full_path: str):
        if full_path.startswith("api/"):
            raise HTTPException(status_code=404, detail="Not Found")
        target = STATIC_DIR / full_path
        if full_path and target.is_file():
            return FileResponse(str(target))
        return FileResponse(str(STATIC_DIR / "index.html"))
