"""
FastAPI Backend Server for Automated Statistical Report Generation (BPS).
Provides REST endpoints for upload, pipeline orchestration, verification, review, and presentation download.
"""

import os
import re
import shutil
from typing import Optional, List
from urllib.parse import urlparse
from fastapi import FastAPI, Request, UploadFile, File, Form, HTTPException
from fastapi.responses import FileResponse, JSONResponse, Response
from fastapi.staticfiles import StaticFiles
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel

from app.orchestration.report_orchestrator import ReportOrchestrator
from domain.normalization.period_parser import get_period_label
from app.config import get_config

app = FastAPI(
    title="BPS Automated Statistical Report System",
    description="Auto-generated Berita Resmi Statistik (BRS) with Deterministic Analytics & Factuality Verification",
    version="1.0.0"
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

PROJECT_ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))


def _resolve_project_path(path: str) -> str:
    expanded_path = os.path.expanduser(path)
    if os.path.isabs(expanded_path):
        return expanded_path
    return os.path.abspath(os.path.join(PROJECT_ROOT, expanded_path))


def _normalize_spreadsheet_id(value: str) -> str:
    value = value.strip()
    if not value:
        return ""
    if "://" in value:
        parsed_url = urlparse(value)
        match = re.search(r"/spreadsheets/d/([A-Za-z0-9_-]+)", parsed_url.path)
        if parsed_url.netloc not in {"docs.google.com", "www.docs.google.com"} or not match:
            raise HTTPException(status_code=400, detail="Masukkan ID spreadsheet atau URL Google Sheets yang valid.")
        return match.group(1)
    if not re.fullmatch(r"[A-Za-z0-9_-]+", value):
        raise HTTPException(status_code=400, detail="Masukkan ID spreadsheet atau URL Google Sheets yang valid.")
    return value


@app.middleware("http")
async def prevent_stale_ui_assets(request: Request, call_next) -> Response:
    response = await call_next(request)
    if request.url.path in {"/", "/index.html", "/app.js", "/index.css"}:
        response.headers["Cache-Control"] = "no-cache, must-revalidate"
    return response


config = get_config()
orchestrator = ReportOrchestrator(
    template_pptx=_resolve_project_path(
        config.get("report", "template_pptx", "BRS_Pariwisata_2026_07.pptx")
        or "BRS_Pariwisata_2026_07.pptx"
    )
)


from datetime import datetime

class GenerateRequest(BaseModel):
    period_code: str  # e.g., "2026-07"
    report_id: Optional[str] = None
    release_no: Optional[str] = None
    release_date: Optional[str] = None
    region: Optional[str] = None
    head_name: Optional[str] = None
    narrative_mode: Optional[str] = "default"  # 'default' atau 'best'


class UpdateNarrativeRequest(BaseModel):
    section_code: str
    new_text: str


@app.get("/api/health")
def health_check():
    return {"status": "ok", "service": "BPS Statistical Report Auto-Generator", "version": "1.0.0"}


@app.get("/api/periods")
def get_periods():
    periods = orchestrator.repository.list_periods()
    return {
        "periods": [
            {"code": p, "label": get_period_label(p)}
            for p in periods
        ]
    }


@app.get("/api/observations")
def get_observations(
    period_code: Optional[str] = None,
    indicator_code: Optional[str] = None,
    category_code: Optional[str] = None,
    limit: int = 100
):
    if period_code:
        all_obs = orchestrator.repository.get_period_observations(period_code)
    else:
        periods = orchestrator.repository.list_periods()
        latest = periods[-1] if periods else "2026-07"
        all_obs = orchestrator.repository.get_period_observations(latest)

    if indicator_code:
        all_obs = [o for o in all_obs if o.indicator_code == indicator_code]
    if category_code:
        all_obs = [o for o in all_obs if o.category_code == category_code]

    return {"count": len(all_obs), "data": [o.model_dump() for o in all_obs[:limit]]}


@app.get("/api/timeseries")
def get_timeseries(period_code: Optional[str] = None, limit: int = 13):
    ts_total = orchestrator.repository.get_time_series("TPK", "TOTAL", "GABUNGAN", limit=limit, end_period=period_code)
    ts_bin = orchestrator.repository.get_time_series("TPK", "BINTANG", "GABUNGAN", limit=limit, end_period=period_code)
    ts_non = orchestrator.repository.get_time_series("TPK", "NONBINTANG", "GABUNGAN", limit=limit, end_period=period_code)

    return {
        "period_code": period_code,
        "labels": [o.period_label for o in ts_total],
        "total": [o.value for o in ts_total],
        "bintang": [o.value for o in ts_bin],
        "nonbintang": [o.value for o in ts_non]
    }


@app.get("/api/upload-history")
def get_upload_history(limit: int = 50):
    return {"history": orchestrator.repository.list_upload_history(limit=limit)}


@app.delete("/api/upload-history/{upload_id}")
def delete_upload_history(upload_id: int):
    record = orchestrator.repository.get_upload_history_record(upload_id)
    if not record:
        raise HTTPException(status_code=404, detail="Riwayat unggahan tidak ditemukan.")

    upload_root = os.path.realpath(_resolve_project_path("uploads"))
    saved_path = os.path.realpath(_resolve_project_path(record["saved_path"]))
    saved_filename = record["saved_filename"]
    if (
        not saved_filename
        or os.path.basename(saved_filename) != saved_filename
        or os.path.normcase(os.path.dirname(saved_path)) != os.path.normcase(upload_root)
        or os.path.basename(saved_path) != saved_filename
    ):
        raise HTTPException(
            status_code=400,
            detail="Berkas yang tercatat bukan file mentah di folder uploads aplikasi.",
        )

    if os.path.exists(saved_path):
        if not os.path.isfile(saved_path):
            raise HTTPException(status_code=400, detail="Lokasi file tersimpan bukan sebuah file.")
        try:
            os.remove(saved_path)
        except OSError as exc:
            raise HTTPException(
                status_code=500,
                detail=f"Gagal menghapus file mentah tersimpan: {exc}",
            ) from exc

    if not orchestrator.repository.delete_upload_history(upload_id):
        raise HTTPException(status_code=404, detail="Riwayat unggahan tidak ditemukan.")
    return {
        "success": True,
        "id": upload_id,
        "message": "File mentah dihapus; data observasi hasil impor tetap tersimpan.",
    }


@app.post("/api/upload")
async def upload_dataset(
    file: Optional[UploadFile] = File(None),
    sheet_name: Optional[str] = Form(None)
):
    os.makedirs("uploads", exist_ok=True)
    now_str = datetime.now().strftime("%Y%m%d_%H%M%S")

    if file and file.filename:
        orig_name, ext = os.path.splitext(file.filename)
        safe_fname = f"{orig_name}_{now_str}{ext}"
        saved_path = os.path.join("uploads", safe_fname)
        with open(saved_path, "wb") as buffer:
            shutil.copyfileobj(file.file, buffer)
        orig_filename = file.filename
    else:
        # Fallback to local default dataset
        configured_file = config.get("data", "local_tpk_file", "")
        if configured_file:
            default_file = _resolve_project_path(configured_file)
        else:
            local_candidates = [
                _resolve_project_path(os.path.join("uploads", "TPK.xlsx")),
                _resolve_project_path("TPK.xlsx")
            ]
            default_file = next((path for path in local_candidates if os.path.exists(path)), local_candidates[-1])
        if not os.path.exists(default_file):
            raise HTTPException(
                status_code=400,
                detail=f"File data Excel lokal tidak ditemukan: '{default_file}'. Periksa pengaturan data.local_tpk_file di config.json."
            )
        safe_fname = f"TPK_{now_str}.xlsx"
        saved_path = os.path.join("uploads", safe_fname)
        shutil.copy(default_file, saved_path)
        orig_filename = "TPK.xlsx"

    try:
        sync_result = orchestrator.ingest_and_sync(
            saved_path,
            specific_sheet=sheet_name,
            original_filename=orig_filename
        )
        sync_result["saved_path"] = saved_path
        sync_result["saved_filename"] = safe_fname
        return sync_result
    except Exception as e:
        raise HTTPException(status_code=400, detail=str(e))


@app.post("/api/generate")
def generate_report(req: GenerateRequest):
    p_code = req.period_code
    r_id = req.report_id or f"report_tpk_{p_code.replace('-', '_')}"

    # Default release date with 2-month publication lag (e.g. data Mei -> rilis Juli)
    p_label = get_period_label(p_code)
    parts = p_code.split("-")
    yr, mo = int(parts[0]), int(parts[1])
    rel_mo = mo + 2
    rel_yr = yr
    if rel_mo > 12:
        rel_mo -= 12
        rel_yr += 1
    rel_label = get_period_label(f"{rel_yr}-{rel_mo:02d}")
    rel_m_name, rel_y_name = rel_label.split()

    default_release_no = "No. 15/07/3278/Th.XXIX" if p_code == "2026-05" else f"No. {rel_mo:02d}/{rel_mo:02d}/3278/Th.XXIX"
    bps_meta = config.get("bps_metadata") or {}

    meta = {
        "release_no": req.release_no or default_release_no,
        "release_date": req.release_date or f"1 {rel_m_name} {rel_y_name}",
        "region": req.region or bps_meta.get("region_name", "Kota Tasikmalaya"),
        "head_name": req.head_name or bps_meta.get("head_name", "Agung Hartadi, S.ST.,M.E"),
        "head_title": bps_meta.get("head_title", "Kepala BPS Kota Tasikmalaya"),
        "phone": bps_meta.get("contact_phone", "(0265) 346022"),
        "email": bps_meta.get("contact_email", "bps3278@bps.go.id")
    }

    try:
        report = orchestrator.generate_report(
            p_code,
            report_id=r_id,
            metadata=meta,
            narrative_mode=req.narrative_mode or "default"
        )
        return report.model_dump()
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@app.get("/api/report/{report_id}")
def get_report(report_id: str):
    report = orchestrator.workspace_manager.get_report(report_id)
    if not report:
        raise HTTPException(status_code=404, detail=f"Report {report_id} not found")
    return report.model_dump()


@app.get("/api/reports")
def list_reports():
    return orchestrator.workspace_manager.list_reports()


@app.put("/api/report/{report_id}/section/{section_code}")
def update_section(report_id: str, section_code: str, req: UpdateNarrativeRequest):
    report = orchestrator.workspace_manager.update_narrative(report_id, section_code, req.new_text)
    if not report:
        raise HTTPException(status_code=404, detail="Report not found")
    return report.model_dump()


@app.post("/api/report/{report_id}/reverify")
def reverify_report(report_id: str):
    report = orchestrator.workspace_manager.get_report(report_id)
    if not report:
        raise HTTPException(status_code=404, detail="Report not found")

    total_claims = 0
    passed_claims = 0
    failed_claims = 0

    for sec in report.sections:
        claims = orchestrator.claim_extractor.extract_claims(sec.narrative_id, sec.text, report.facts)
        sec, ver_results = orchestrator.verification_engine.verify_section(sec, claims, report.facts)

        total_claims += len(claims)
        passed_claims += sum(1 for r in ver_results if r.result == "PASS")
        failed_claims += sum(1 for r in ver_results if r.result == "FAIL")

    summary = {
        "total_claims": total_claims,
        "passed": passed_claims,
        "failed": failed_claims,
        "review_required": total_claims - passed_claims - failed_claims
    }
    report.verification_summary = summary
    report.status = "verified" if failed_claims == 0 else "review_required"
    orchestrator.workspace_manager.save_report(report)

    # Re-generate presentation
    orchestrator.generate_presentation(report_id)
    return report.model_dump()


@app.post("/api/report/{report_id}/approve")
def approve_report(report_id: str):
    report = orchestrator.workspace_manager.approve_report(report_id)
    if not report:
        raise HTTPException(status_code=404, detail="Report not found")
    return report.model_dump()


@app.get("/api/infographic/{filename}")
def download_infographic(filename: str):
    fpath = os.path.join(orchestrator.presentation_adapter.output_dir, filename)
    if not os.path.exists(fpath):
        # fallback to sample infographic if exists
        alt_path = os.path.join("outputs", "infografis_slide5_juli2026.jpeg")
        if os.path.exists(alt_path):
            return FileResponse(alt_path, media_type="image/jpeg", filename="Infografis_TPK_Slide5.jpeg")
        alt_png = "Infografis TPK Bulan Mei.png"
        if os.path.exists(alt_png):
            return FileResponse(alt_png, media_type="image/png", filename="Infografis_TPK_Slide5.png")
        raise HTTPException(status_code=404, detail="Infographic not found")

    media_type = "image/png" if filename.endswith(".png") else "image/jpeg"
    return FileResponse(fpath, media_type=media_type, filename=filename)


@app.post("/api/report/{report_id}/change-narrative-mode")
def change_narrative_mode(report_id: str, mode: str = "default"):
    report = orchestrator.workspace_manager.get_report(report_id)
    if not report:
        raise HTTPException(status_code=404, detail="Report not found")

    target_period = report.metadata.get("period", "2026-07")
    reg = report.metadata.get("region", "Kota Tasikmalaya")

    new_sections = orchestrator.nlg_adapter.generate_narratives(
        report.content_plan,
        report.facts,
        region_name=reg,
        narrative_mode=mode
    )

    verified_sections = []
    total_claims = 0
    passed_claims = 0
    failed_claims = 0

    for sec in new_sections:
        claims = orchestrator.claim_extractor.extract_claims(sec.narrative_id, sec.text, report.facts)
        sec, ver_results = orchestrator.verification_engine.verify_section(sec, claims, report.facts)
        total_claims += len(claims)
        passed_claims += sum(1 for r in ver_results if r.result == "PASS")
        failed_claims += sum(1 for r in ver_results if r.result == "FAIL")
        verified_sections.append(sec)

    report.sections = verified_sections
    report.metadata["narrative_mode"] = mode
    report.verification_summary = {
        "total_claims": total_claims,
        "passed": passed_claims,
        "failed": failed_claims,
        "review_required": total_claims - passed_claims - failed_claims
    }
    report.status = "verified" if failed_claims == 0 else "review_required"
    orchestrator.workspace_manager.save_report(report)
    orchestrator.generate_presentation(report_id)
    return report.model_dump()


@app.get("/api/report/{report_id}/download/pptx")
def download_pptx(report_id: str):
    report = orchestrator.workspace_manager.get_report(report_id)
    if not report:
        raise HTTPException(status_code=404, detail="Report not found")

    p_code = report.metadata.get("period", "report").replace("-", "_")
    fname = f"BRS_Pariwisata_{p_code}.pptx"
    fpath = os.path.join(orchestrator.presentation_adapter.output_dir, fname)

    if not os.path.exists(fpath):
        orchestrator.generate_presentation(report_id)

    if not os.path.exists(fpath):
        raise HTTPException(status_code=500, detail="Failed to locate generated PPTX file")

    return FileResponse(
        fpath,
        media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        filename=fname
    )


@app.get("/api/report/{report_id}/download/sheets")
def download_sheets(report_id: str):
    report = orchestrator.workspace_manager.get_report(report_id)
    if not report:
        raise HTTPException(status_code=404, detail="Report not found")

    generated_files = orchestrator.generate_presentation(report_id)
    fpath = generated_files.get("sheets_path")

    if not fpath or not os.path.exists(fpath):
        raise HTTPException(status_code=500, detail="Failed to locate generated Google Sheets file")

    fname = os.path.basename(fpath)
    return FileResponse(
        fpath,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=fname
    )


@app.get("/api/report/{report_id}/download/json")
def download_json(report_id: str):
    report = orchestrator.workspace_manager.get_report(report_id)
    if not report:
        raise HTTPException(status_code=404, detail="Report not found")
    return JSONResponse(content=report.model_dump())


class GoogleSyncRequest(BaseModel):
    spreadsheet_id: Optional[str] = None
    service_account_path: Optional[str] = None
    share_email: Optional[str] = None


@app.post("/api/report/{report_id}/sync/google")
def sync_google(report_id: str, req: GoogleSyncRequest):
    report = orchestrator.workspace_manager.get_report(report_id)
    if not report:
        raise HTTPException(status_code=404, detail="Report not found")

    configured_sa_path = req.service_account_path or config.get("google_cloud", "service_account_key_file", "")
    sa_path = _resolve_project_path(configured_sa_path) if configured_sa_path else ""
    configured_sheet_id = req.spreadsheet_id or config.get("google_cloud", "spreadsheet_id", "")
    sheet_id = _normalize_spreadsheet_id(configured_sheet_id)

    if not os.path.exists(sa_path):
        raise HTTPException(
            status_code=400,
            detail=f"Berkas kredensial Google Service Account tidak ditemukan: '{sa_path or '(belum dikonfigurasi)'}'. Atur google_cloud.service_account_key_file di config.json."
        )

    if not sheet_id:
        raise HTTPException(
            status_code=400,
            detail="Spreadsheet ID belum diatur. Silakan buat Google Spreadsheet kosong di folder Drive Anda lalu masukkan ID/link-nya di config.json atau form ini."
        )

    report_period = report.metadata.get("period")
    ts_data = orchestrator.get_chart_data(end_period=report_period)

    result = orchestrator.google_sheets_adapter.sync_to_google_drive(
        report=report,
        time_series_data=ts_data,
        credentials_file=sa_path,
        spreadsheet_id=sheet_id,
        share_email=req.share_email
    )
    if not result.get("success"):
        raise HTTPException(status_code=500, detail=result.get("error", "Sync failed"))
    return result


@app.get("/api/config")
def get_system_config():
    credential_path = config.get("google_cloud", "service_account_key_file", "")
    return {
        "google_cloud": {
            "service_account_key_file": credential_path,
            "spreadsheet_id": config.get("google_cloud", "spreadsheet_id"),
            "drive_folder_id": config.get("google_cloud", "drive_folder_id"),
            "has_key_file": bool(credential_path and os.path.exists(_resolve_project_path(credential_path)))
        },
        "data": config.get("data"),
        "report": config.get("report"),
        "bps_metadata": config.get("bps_metadata")
    }


class ConfigUpdateRequest(BaseModel):
    spreadsheet_id: Optional[str] = None
    service_account_key_file: Optional[str] = None
    drive_folder_id: Optional[str] = None
    region_name: Optional[str] = None
    head_name: Optional[str] = None
    head_title: Optional[str] = None
    contact_phone: Optional[str] = None
    contact_email: Optional[str] = None
    local_tpk_file: Optional[str] = None
    template_pptx: Optional[str] = None


@app.post("/api/config")
def update_system_config(req: ConfigUpdateRequest):
    updates = {}
    gcloud = config.get("google_cloud").copy()
    if req.spreadsheet_id is not None: gcloud["spreadsheet_id"] = req.spreadsheet_id.strip()
    if req.service_account_key_file is not None: gcloud["service_account_key_file"] = req.service_account_key_file.strip()
    if req.drive_folder_id is not None: gcloud["drive_folder_id"] = req.drive_folder_id.strip()
    updates["google_cloud"] = gcloud

    bps = config.get("bps_metadata").copy()
    if req.region_name is not None: bps["region_name"] = req.region_name.strip()
    if req.head_name is not None: bps["head_name"] = req.head_name.strip()
    if req.head_title is not None: bps["head_title"] = req.head_title.strip()
    if req.contact_phone is not None: bps["contact_phone"] = req.contact_phone.strip()
    if req.contact_email is not None: bps["contact_email"] = req.contact_email.strip()
    updates["bps_metadata"] = bps

    data = config.get("data").copy()
    if req.local_tpk_file is not None: data["local_tpk_file"] = req.local_tpk_file.strip()
    updates["data"] = data

    report = config.get("report").copy()
    if req.template_pptx is not None: report["template_pptx"] = req.template_pptx.strip()
    updates["report"] = report

    config.save(updates)
    return {"status": "ok", "message": "Konfigurasi berhasil disimpan!", "config": config.data}


# Mount static files for the UI
static_dir = os.path.join(os.path.dirname(__file__), "..", "ui")
if os.path.exists(static_dir):
    app.mount("/", StaticFiles(directory=static_dir, html=True), name="static")
