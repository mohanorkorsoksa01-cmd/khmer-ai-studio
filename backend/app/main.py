"""
Khmer AI Suite v3.0 PRO — FastAPI Main Application
==================================================
Password-protected (Mohanorkor@108), Unlimited Pages, 5 Complete Modules:
  - Module 1: Khmer Teaching Slide Generator
  - Module 2: Khmer Professional Presentation Slide Generator (12 Pro Themes + True .pptx Cloner)
  - Module 3: Khmer PDF -> Word (.docx) (300 DPI OCR + Tables + Images + w:cs)
  - Module 4: English PDF -> Khmer Word (.docx) (2-Pass Glossary + Context Translation)
  - Module 5: English PDF -> Khmer PowerPoint (.pptx) (2-Pass Glossary + Layout/Tables/Images)
  + Recent History manager + UTF-8 RFC 5987 Khmer downloads for PC & Mobile!
"""

from __future__ import annotations

import asyncio
import json
import uuid
from contextlib import asynccontextmanager
from datetime import datetime
from pathlib import Path
from typing import Optional
from urllib.parse import quote

from fastapi import Depends, FastAPI, File, Form, HTTPException, Request, Response, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, HTMLResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

from .config import FONTS_DIR, FRONTEND_DIR, OUTPUTS_DIR, TEMPLATES_DIR, settings
from .core.auth import (
    SESSION_COOKIE_NAME,
    SESSION_TTL_SECONDS,
    create_session_token,
    extract_token_from_request,
    require_auth,
    validate_session_token,
    verify_password,
)
from .core.khmer_integrity import assess_khmer_quality, normalize_khmer, safe_khmer_filename
from .models.schemas import AIProviderConfig, ConversionReport, SlideGenerationRequest
from .services.cv_generator import generate_cv_and_cover_letter, list_cv_templates
from .services.email_architect import generate_diplomatic_email, translate_and_reply_email
from .services.khmer_editor_summarizer import run_khmer_editor_or_summarizer
from .services.khmer_ocr_engine import is_local_ocr_available
from .services.pdf_en_to_docx_km import convert_english_pdf_to_khmer_docx
from .services.pdf_to_docx import convert_khmer_pdf_to_docx
from .services.pdf_to_khmer_pptx import convert_english_pdf_to_khmer_pptx
from .services.slide_generator import generate_khmer_slides
from .services.telegram_bot import telegram_bot_manager
from .services.template_engine import list_custom_templates, list_themes
from .services.visual_assets_engine import (
    CATEGORY_LABELS_KM,
    VISUAL_ASSET_CATALOG,
    build_visual_assets_zip,
    build_visual_assets_zip_with_meta,
    get_visual_asset_gif,
    get_visual_asset_hd_png,
    get_visual_asset_svg,
    get_visual_catalog_count,
    list_visual_assets,
)
from .services.animation_engine import get_animation_presets_count
from .services.work_teaching_docs import generate_work_or_teaching_doc


@asynccontextmanager
async def _lifespan(app: FastAPI):
    await telegram_bot_manager.start_if_enabled()
    try:
        yield
    finally:
        await telegram_bot_manager.stop()


app = FastAPI(
    title="Khmer AI Studio v15.0 PRO MAX — 35 Zero-Ghosting Living-Human Studio Animations, 1,071 FK Anatomical Human-Gesture Vectors & Full Suite",
    version="15.0.0",
    lifespan=_lifespan,
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


@app.middleware("http")
async def _no_stale_static_cache(request: Request, call_next):
    response = await call_next(request)
    if request.url.path == "/" or request.url.path.startswith("/static/"):
        response.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
        response.headers["Pragma"] = "no-cache"
    return response

app.mount("/fonts", StaticFiles(directory=str(FONTS_DIR)), name="fonts")
if FRONTEND_DIR.exists():
    app.mount("/static", StaticFiles(directory=str(FRONTEND_DIR)), name="static")


def _parse_ai_config(raw_json: str) -> AIProviderConfig:
    if not raw_json or not raw_json.strip():
        return AIProviderConfig()
    try:
        return AIProviderConfig.model_validate(json.loads(raw_json))
    except Exception:
        return AIProviderConfig()


# =============================================================================
# Public Routes (UI Shell, Manifest, Health, Auth Login/Status)
# =============================================================================
@app.get("/", response_class=HTMLResponse)
async def serve_home():
    index_path = FRONTEND_DIR / "index.html"
    if not index_path.exists():
        return HTMLResponse("<h1>Khmer AI Studio v3.0 PRO</h1>")
    return HTMLResponse(index_path.read_text(encoding="utf-8"))


@app.get("/manifest.json")
async def serve_manifest():
    m = FRONTEND_DIR / "manifest.json"
    if not m.exists():
        raise HTTPException(status_code=404, detail="Manifest not found")
    return FileResponse(str(m), media_type="application/manifest+json")


@app.get("/favicon.ico", include_in_schema=False)
async def favicon():
    return Response(status_code=204)


@app.get("/api/health")
async def health():
    feat_cnt = sum(1 for m in VISUAL_ASSET_CATALOG.values() if m.get("featured"))
    human_cnt = sum(1 for m in VISUAL_ASSET_CATALOG.values() if m.get("has_human") or m.get("featured"))
    return {
        "status": "ok",
        "version": "15.0.0",
        "modules_count": 10,
        "fonts_bundled": [p.name for p in FONTS_DIR.glob("*.ttf")],
        "local_khmer_ocr_ready": is_local_ocr_available(),
        "themes_count": len(list_themes()),
        "visual_assets_count": get_visual_catalog_count(),
        "featured_count": feat_cnt,
        "human_gestures_count": human_cnt,
        "animation_presets_count": get_animation_presets_count(),
        "diagram_types_count": 15,
        "cv_templates_count": len(list_cv_templates()),
        "animations_ready": True,
        "three_pass_translation": True,
        "telegram_bot_ready": True,
        "telegram_bot_running": telegram_bot_manager.get_status()["running"],
        "password_protected": True,
        "page_limit": "unlimited",
    }


class LoginBody(BaseModel):
    password: str


@app.get("/api/auth/status")
async def auth_status(request: Request):
    tok = extract_token_from_request(request)
    return {"authenticated": validate_session_token(tok)}


@app.post("/api/auth/login")
async def auth_login(body: LoginBody, response: Response):
    if not verify_password(body.password):
        raise HTTPException(status_code=401, detail="ពាក្យសម្ងាត់មិនត្រឹមត្រូវទេ! សូមព្យាយាមម្តងទៀត។")
    token = create_session_token()
    response.set_cookie(
        key=SESSION_COOKIE_NAME,
        value=token,
        max_age=SESSION_TTL_SECONDS,
        httponly=True,
        samesite="lax",
    )
    return {"ok": True, "token": token}


@app.post("/api/auth/logout")
async def auth_logout(response: Response):
    response.delete_cookie(SESSION_COOKIE_NAME)
    return {"ok": True}


# =============================================================================
# Protected API Routes (Require valid Password Session!)
# =============================================================================
@app.get("/api/themes", dependencies=[Depends(require_auth)])
async def api_themes():
    return {
        "themes": list_themes(),
        "custom_templates": list_custom_templates(),
        "cv_templates": list_cv_templates(),
    }


@app.post("/api/templates/upload", dependencies=[Depends(require_auth)])
async def upload_custom_template(file: UploadFile = File(...)):
    if not file.filename or not file.filename.lower().endswith(".pptx"):
        raise HTTPException(status_code=400, detail="សូមបញ្ចូលឯកសារ PowerPoint (.pptx) តែប៉ុណ្ណោះ។")
    content = await file.read()
    if len(content) > settings.MAX_UPLOAD_MB * 1024 * 1024:
        raise HTTPException(status_code=413, detail="ឯកសារមានទំហំធំពេក។")
    safe = safe_khmer_filename(file.filename, fallback="template", max_len=36)
    tpl_id = f"{safe}_{uuid.uuid4().hex[:5]}"
    dest = TEMPLATES_DIR / f"{tpl_id}.pptx"
    dest.write_bytes(content)
    return {"id": tpl_id, "filename": dest.name, "templates": list_custom_templates()}


@app.delete("/api/templates/{template_id}", dependencies=[Depends(require_auth)])
async def delete_custom_template(template_id: str):
    safe_id = Path(template_id).name
    target = TEMPLATES_DIR / f"{safe_id}.pptx"
    if target.exists():
        target.unlink()
    return {"ok": True, "templates": list_custom_templates()}


class KhmerCheckBody(BaseModel):
    text: str


@app.post("/api/khmer/normalize", dependencies=[Depends(require_auth)])
async def api_khmer_normalize(body: KhmerCheckBody):
    q_before = assess_khmer_quality(body.text)
    fixed = normalize_khmer(body.text, repair_pdf_visual_order=True)
    q_after = assess_khmer_quality(fixed)
    return {
        "original": body.text,
        "normalized": fixed,
        "score_before": q_before.score,
        "score_after": q_after.score,
        "issues_detected": q_before.reasons,
    }


@app.post("/api/slides/generate", response_model=ConversionReport, dependencies=[Depends(require_auth)])
async def api_generate_slides(
    topic: str = Form(""),
    source_text: str = Form(""),
    mode: str = Form("auto"),
    slide_count: int = Form(0),  # 0 = Auto unlimited based on full document!
    theme_id: str = Form("khmer_audit_exec"),
    custom_template_id: Optional[str] = Form(None),
    audience: str = Form(""),
    domain: str = Form("auto"),
    animation_style: str = Form("auto"),
    include_animations: bool = Form(True),
    include_mascot: bool = Form(True),
    include_animated_visuals: bool = Form(True),
    include_khmer_motifs: bool = Form(True),
    include_diagrams: bool = Form(True),
    include_images: bool = Form(True),
    include_speaker_notes: bool = Form(True),
    ai_config_json: str = Form("{}"),
    file: Optional[UploadFile] = File(None),
):
    uploaded_bytes: Optional[bytes] = None
    uploaded_filename = ""
    if file is not None and file.filename:
        uploaded_bytes = await file.read()
        uploaded_filename = file.filename

    if not topic.strip() and not source_text.strip() and not uploaded_bytes:
        raise HTTPException(status_code=400, detail="សូមវាយប្រធានបទ ឬបញ្ចូលឯកសារ Word/PDF ជាមុនសិន។")

    valid_anim = animation_style if animation_style in ("modern_smooth", "executive_crisp", "dynamic_story", "teaching_step", "none") else "modern_smooth"
    req = SlideGenerationRequest(
        topic=topic,
        source_text=source_text,
        mode="teaching" if mode == "teaching" else "presentation",
        slide_count=max(0, slide_count),  # Unlimited!
        theme_id=theme_id,
        custom_template_id=custom_template_id or None,
        audience=audience,
        domain=domain or "general",
        animation_style=valid_anim,
        include_animations=include_animations,
        include_mascot=include_mascot,
        include_animated_visuals=include_animated_visuals,
        include_khmer_motifs=include_khmer_motifs,
        include_diagrams=include_diagrams,
        include_images=include_images,
        include_speaker_notes=include_speaker_notes,
        ai_config=_parse_ai_config(ai_config_json),
    )
    return await generate_khmer_slides(req, uploaded_bytes, uploaded_filename)


@app.post("/api/convert/pdf-to-docx", response_model=ConversionReport, dependencies=[Depends(require_auth)])
async def api_pdf_to_docx(
    file: UploadFile = File(...),
    force_ocr: bool = Form(False),
    ai_config_json: str = Form("{}"),
):
    if not file.filename or not file.filename.lower().endswith(".pdf"):
        raise HTTPException(status_code=400, detail="សូមបញ្ចូលឯកសារ PDF (.pdf) តែប៉ុណ្ណោះ។")
    content = await file.read()
    return await convert_khmer_pdf_to_docx(
        pdf_bytes=content,
        original_filename=file.filename,
        ai_config=_parse_ai_config(ai_config_json),
        force_ocr=force_ocr,
    )


@app.post("/api/convert/pdf-en-to-docx-km", response_model=ConversionReport, dependencies=[Depends(require_auth)])
async def api_pdf_en_to_docx_km(
    file: UploadFile = File(...),
    keep_technical_terms: bool = Form(False),
    domain: str = Form("auto"),
    high_accuracy_polish: bool = Form(True),
    bilingual_review: bool = Form(False),
    ai_config_json: str = Form("{}"),
):
    if not file.filename or not file.filename.lower().endswith(".pdf"):
        raise HTTPException(status_code=400, detail="សូមបញ្ចូលឯកសារ PDF (.pdf) តែប៉ុណ្ណោះ។")
    content = await file.read()
    return await convert_english_pdf_to_khmer_docx(
        pdf_bytes=content,
        original_filename=file.filename,
        ai_config=_parse_ai_config(ai_config_json),
        keep_technical_terms=keep_technical_terms,
        domain=domain,
        high_accuracy_polish=high_accuracy_polish,
        bilingual_review=bilingual_review,
    )


@app.post("/api/convert/pdf-en-to-pptx-km", response_model=ConversionReport, dependencies=[Depends(require_auth)])
async def api_pdf_en_to_pptx_km(
    file: UploadFile = File(...),
    keep_technical_terms: bool = Form(False),
    domain: str = Form("auto"),
    high_accuracy_polish: bool = Form(True),
    ai_config_json: str = Form("{}"),
):
    if not file.filename or not file.filename.lower().endswith(".pdf"):
        raise HTTPException(status_code=400, detail="សូមបញ្ចូលឯកសារ PDF (.pdf) តែប៉ុណ្ណោះ។")
    content = await file.read()
    return await convert_english_pdf_to_khmer_pptx(
        pdf_bytes=content,
        original_filename=file.filename,
        ai_config=_parse_ai_config(ai_config_json),
        keep_technical_terms=keep_technical_terms,
        domain=domain,
        high_accuracy_polish=high_accuracy_polish,
    )


# =============================================================================
# Module 6: 1-Click Canva-Standard CV & Cover Letter Studio (Khmer + English)
# =============================================================================
@app.post("/api/cv/generate", response_model=ConversionReport, dependencies=[Depends(require_auth)])
async def api_generate_cv(
    full_name: str = Form(""),
    job_title: str = Form(""),
    target_organization: str = Form(""),
    recipient_name: str = Form(""),
    email: str = Form(""),
    phone: str = Form(""),
    address: str = Form(""),
    linkedin_or_web: str = Form(""),
    summary_text: str = Form(""),
    experience_text: str = Form(""),
    education_text: str = Form(""),
    skills_text: str = Form(""),
    languages_text: str = Form(""),
    certifications_text: str = Form(""),
    references_text: str = Form(""),
    language: str = Form("both"),
    template_id: str = Form("canva_navy_sidebar"),
    font_en: str = Form("Calibri"),
    font_km: str = Form("Khmer OS Siemreap"),
    custom_primary: str = Form(""),
    custom_secondary: str = Form(""),
    include_cover_letter: bool = Form(True),
    ai_config_json: str = Form("{}"),
    photo: Optional[UploadFile] = File(None),
):
    if not full_name.strip():
        raise HTTPException(status_code=400, detail="សូមបំពេញឈ្មោះពេញរបស់បងជាមុនសិន!")
    photo_bytes: Optional[bytes] = None
    if photo is not None and photo.filename:
        photo_bytes = await photo.read()
        if len(photo_bytes) > 25 * 1024 * 1024:
            raise HTTPException(status_code=413, detail="រូបថតមានទំហំធំពេក (អតិបរមា 25MB)។")

    profile = {
        "full_name": full_name,
        "job_title": job_title,
        "target_role": job_title,
        "target_organization": target_organization,
        "recipient_name": recipient_name,
        "email": email,
        "phone": phone,
        "address": address,
        "linkedin_or_web": linkedin_or_web,
        "summary_text": summary_text,
        "experience_text": experience_text,
        "education_text": education_text,
        "skills_text": skills_text,
        "languages_text": languages_text,
        "certifications_text": certifications_text,
        "references_text": references_text,
    }
    return await generate_cv_and_cover_letter(
        profile=profile,
        language=language,
        template_id=template_id,
        include_cover_letter=include_cover_letter,
        photo_bytes=photo_bytes,
        ai_config=_parse_ai_config(ai_config_json),
        font_en=font_en,
        font_km=font_km,
        custom_primary=custom_primary,
        custom_secondary=custom_secondary,
    )


# =============================================================================
# Module 7: 1-Click Diplomatic & Official E-mail Architect + Translator
# =============================================================================
@app.post("/api/email/generate", dependencies=[Depends(require_auth)])
async def api_generate_email(
    recipient_type: str = Form("ministry"),
    scope: str = Form("international"),
    purpose: str = Form("fee_waiver_conference"),
    tone: str = Form("diplomatic"),
    recipient_name: str = Form(""),
    recipient_org: str = Form(""),
    event_or_topic: str = Form(""),
    event_date_location: str = Form(""),
    sender_name: str = Form(""),
    sender_title: str = Form(""),
    sender_org: str = Form(""),
    sender_email: str = Form(""),
    sender_phone: str = Form(""),
    extra_details: str = Form(""),
    ai_config_json: str = Form("{}"),
):
    return await generate_diplomatic_email(
        recipient_type=recipient_type,
        scope=scope,
        purpose=purpose,
        tone=tone,
        recipient_name=recipient_name,
        recipient_org=recipient_org,
        event_or_topic=event_or_topic,
        event_date_location=event_date_location,
        sender_name=sender_name,
        sender_title=sender_title,
        sender_org=sender_org,
        sender_email=sender_email,
        sender_phone=sender_phone,
        extra_details=extra_details,
        ai_config=_parse_ai_config(ai_config_json),
    )


@app.post("/api/email/translate-reply", dependencies=[Depends(require_auth)])
async def api_translate_reply_email(
    incoming_email_text: str = Form(""),
    reply_intent: str = Form(""),
    tone: str = Form("diplomatic"),
    sender_name: str = Form(""),
    ai_config_json: str = Form("{}"),
):
    if not incoming_email_text.strip():
        raise HTTPException(status_code=400, detail="សូមបិទភ្ជាប់ខ្លឹមសារ E-mail ដែលបងទទួលបានជាមុនសិន!")
    return await translate_and_reply_email(
        incoming_email_text=incoming_email_text,
        reply_intent=reply_intent,
        tone=tone,
        sender_name=sender_name,
        ai_config=_parse_ai_config(ai_config_json),
    )


# =============================================================================
# Module 8: AI Khmer Proofreader, Formal Polisher, Summarizer & 3-Part Exam Studio
# =============================================================================
@app.post("/api/editor/run", dependencies=[Depends(require_auth)])
async def api_run_khmer_editor(
    action: str = Form("proofread_polish"),
    input_text: str = Form(""),
    tone: str = Form("formal_official"),
    target_language: str = Form("auto"),
    custom_prompt: str = Form(""),
    doc_category: str = Form("auto"),
    exam_parts: str = Form("mcq,applied,case_study"),
    mcq_count: int = Form(10),
    applied_count: int = Form(4),
    case_study_count: int = Form(1),
    exam_difficulty: str = Form("medium_very_hard"),
    applied_types: str = Form("lesson,compare,analyze,explain"),
    ai_config_json: str = Form("{}"),
    file: Optional[UploadFile] = File(None),
):
    uploaded_bytes: Optional[bytes] = None
    uploaded_filename = ""
    if file is not None and file.filename:
        uploaded_bytes = await file.read()
        uploaded_filename = file.filename
    if not input_text.strip() and not uploaded_bytes:
        raise HTTPException(status_code=400, detail="សូមបិទភ្ជាប់អត្ថបទ ឬបញ្ចូលឯកសារ Word/PDF ជាមុនសិន!")
    return await run_khmer_editor_or_summarizer(
        action=action,
        input_text=input_text,
        tone=tone,
        target_language=target_language,
        custom_prompt=custom_prompt,
        doc_category=doc_category,
        exam_parts=exam_parts,
        mcq_count=mcq_count,
        applied_count=applied_count,
        case_study_count=case_study_count,
        exam_difficulty=exam_difficulty,
        applied_types=applied_types,
        uploaded_bytes=uploaded_bytes,
        uploaded_filename=uploaded_filename,
        ai_config=_parse_ai_config(ai_config_json),
    )


# =============================================================================
# Telegram Bot Management Endpoints (100% Free Forever — Wi-Fi & 4G/5G Ready!)
# =============================================================================
class TelegramConfigBody(BaseModel):
    bot_token: Optional[str] = None
    enabled: bool = True
    ai_config: Optional[dict] = None


@app.get("/api/telegram/status", dependencies=[Depends(require_auth)])
async def api_telegram_status():
    return telegram_bot_manager.get_status()


@app.post("/api/telegram/configure", dependencies=[Depends(require_auth)])
async def api_telegram_configure(body: TelegramConfigBody):
    return await telegram_bot_manager.configure(
        bot_token=body.bot_token,
        enabled=body.enabled,
        ai_config=body.ai_config,
    )


# Backwards-compatible Official Docs route
@app.post("/api/docs/generate", response_model=ConversionReport, dependencies=[Depends(require_auth)])
async def api_generate_work_teaching_doc(
    doc_type: str = Form("official_letter"),
    title_or_topic: str = Form(""),
    organization: str = Form(""),
    recipient_or_audience: str = Form(""),
    date_place: str = Form("រាជធានីភ្នំពេញ ថ្ងៃទី....... ខែ............. ឆ្នាំ២០២៦"),
    details_or_notes: str = Form(""),
    ai_config_json: str = Form("{}"),
    file: Optional[UploadFile] = File(None),
):
    uploaded_bytes: Optional[bytes] = None
    uploaded_filename = ""
    if file is not None and file.filename:
        uploaded_bytes = await file.read()
        uploaded_filename = file.filename

    if not title_or_topic.strip() and not details_or_notes.strip() and not uploaded_bytes:
        raise HTTPException(status_code=400, detail="សូមវាយប្រធានបទ/កម្មវត្ថុ ឬបញ្ចូលឯកសារយោងជាមុនសិន!")

    return await generate_work_or_teaching_doc(
        doc_type=doc_type,
        title_or_topic=title_or_topic,
        organization=organization,
        recipient_or_audience=recipient_or_audience,
        date_place=date_place,
        details_or_notes=details_or_notes,
        uploaded_bytes=uploaded_bytes,
        uploaded_filename=uploaded_filename,
        ai_config=_parse_ai_config(ai_config_json),
    )


@app.get("/api/history", dependencies=[Depends(require_auth)])
async def api_history():
    files = []
    for p in sorted(OUTPUTS_DIR.iterdir(), key=lambda x: x.stat().st_mtime, reverse=True):
        if p.is_file() and p.suffix.lower() in (".pptx", ".docx"):
            st = p.stat()
            files.append(
                {
                    "filename": p.name,
                    "ext": p.suffix.lower().lstrip("."),
                    "size_kb": round(st.st_size / 1024, 1),
                    "created_at": datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M"),
                    "download_url": f"/api/download/{quote(p.name)}",
                }
            )
    return {"files": files[:40]}


@app.delete("/api/history/{filename}", dependencies=[Depends(require_auth)])
async def api_delete_history(filename: str):
    target = OUTPUTS_DIR / Path(filename).name
    if target.exists():
        target.unlink()
    return {"ok": True}


@app.get("/api/download/{filename}", dependencies=[Depends(require_auth)])
async def download_file(filename: str):
    safe_name = Path(filename).name
    target = OUTPUTS_DIR / safe_name
    if not target.exists():
        raise HTTPException(status_code=404, detail="រកមិនឃើញឯកសារនេះទេ។")
    media = (
        "application/vnd.openxmlformats-officedocument.presentationml.presentation"
        if safe_name.endswith(".pptx")
        else "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )
    encoded_name = quote(safe_name)
    ascii_fallback = "khmer_document" + target.suffix
    return FileResponse(
        str(target),
        media_type=media,
        headers={
            "Content-Disposition": f'attachment; filename="{ascii_fallback}"; filename*=UTF-8\'\'{encoded_name}'
        },
    )


@app.get("/api/assets/catalog", dependencies=[Depends(require_auth)])
async def api_assets_catalog(category: str = "all", q: str = "", color: str = "#0d7a86"):
    cat = (category or "all").strip().lower()
    items = list_visual_assets(cat, query=q)
    cat_counts: dict[str, int] = {"featured": 0, "human_gestures": 0}
    for meta in VISUAL_ASSET_CATALOG.values():
        cat_counts[meta["category"]] = cat_counts.get(meta["category"], 0) + 1
        if meta.get("featured"):
            cat_counts["featured"] += 1
        if meta.get("has_human") or meta.get("featured"):
            cat_counts["human_gestures"] += 1
    col_q = f"?color={quote(color)}" if color else ""
    out_items = [
        {
            "id": it["id"],
            "category": it["category"],
            "featured": bool(it.get("featured")),
            "has_human": bool(it.get("has_human") or it.get("featured")),
            "animated": bool(it.get("animated", True)),
            "source": it.get("source", "undraw"),
            "motion_type": it.get("motion_type", "workflow_schedule"),
            "label_km": it["label_km"],
            "label_en": it["label_en"],
            "tags": it.get("tags", []),
            "preview_url": f"/api/assets/preview/{quote(it['id'])}{col_q}",
            "gif_url": f"/api/assets/gif/{quote(it['id'])}{col_q}",
            "download_url": f"/api/assets/download/{quote(it['id'])}{col_q}",
            "download_hd_url": f"/api/assets/download-hd/{quote(it['id'])}{col_q}",
            "download_svg_url": f"/api/assets/download-svg/{quote(it['id'])}{col_q}",
        }
        for it in items
    ]
    return {
        "total": len(out_items),
        "all_total": len(VISUAL_ASSET_CATALOG),
        "featured_count": cat_counts["featured"],
        "human_gestures_count": cat_counts["human_gestures"],
        "categories": cat_counts,
        "category_labels": CATEGORY_LABELS_KM,
        "items": out_items,
    }


@app.get("/api/assets/preview/{asset_id}", dependencies=[Depends(require_auth)])
async def api_asset_preview(asset_id: str, color: str = "#0d7a86", fmt: str = "svg"):
    if asset_id not in VISUAL_ASSET_CATALOG:
        raise HTTPException(status_code=404, detail="រកមិនឃើញរូបភាព Editorial នេះទេ។")
    use_fmt = (fmt or "svg").strip().lower()
    if use_fmt == "gif":
        gif_bytes = await asyncio.to_thread(
            get_visual_asset_gif,
            asset_id,
            (15, 35, 66),
            (13, 122, 134),
            (217, 119, 6),
            (255, 255, 255),
            (480, 360),
            16,
            color,
        )
        return Response(
            content=gif_bytes,
            media_type="image/gif",
            headers={
                "Content-Disposition": "inline",
                "Cache-Control": "public, max-age=86400",
            },
        )
    svg_bytes = await asyncio.to_thread(get_visual_asset_svg, asset_id, color, True)
    return Response(
        content=svg_bytes,
        media_type="image/svg+xml",
        headers={
            "Content-Disposition": "inline",
            "Cache-Control": "public, max-age=86400",
        },
    )


class PrepareZipBody(BaseModel):
    category: str = "featured"
    fmt: str = "gif"
    color: str = "#0d7a86"


@app.post("/api/assets/prepare-zip", dependencies=[Depends(require_auth)])
async def api_assets_prepare_zip(body: PrepareZipBody):
    zip_path, file_count = await asyncio.to_thread(
        build_visual_assets_zip_with_meta,
        body.category,
        None,
        body.fmt,
        body.color,
        0,
    )
    if not zip_path.exists():
        raise HTTPException(status_code=500, detail="មិនអាចបង្កើតឯកសារ ZIP បានទេ។")
    size_mb = round(zip_path.stat().st_size / (1024 * 1024), 2)
    return {
        "ok": True,
        "filename": zip_path.name,
        "file_count": file_count,
        "size_mb": size_mb,
        "download_url": f"/api/assets/zip-file/{quote(zip_path.name)}",
    }


@app.get("/api/assets/zip-file/{filename}", dependencies=[Depends(require_auth)])
async def api_assets_zip_file(filename: str):
    safe_name = Path(filename).name
    if not safe_name.endswith(".zip"):
        raise HTTPException(status_code=400, detail="ប្រភេទឯកសារ ZIP មិនត្រឹមត្រូវទេ។")
    target = OUTPUTS_DIR / safe_name
    if not target.exists():
        raise HTTPException(status_code=404, detail="រកមិនឃើញឯកសារ ZIP នេះទេ។")
    return FileResponse(
        str(target),
        media_type="application/zip",
        headers={"Content-Disposition": f'attachment; filename="{safe_name}"'},
    )


@app.get("/api/assets/gif/{asset_id}", dependencies=[Depends(require_auth)])
async def api_asset_gif(asset_id: str, color: str = "#0d7a86"):
    if asset_id not in VISUAL_ASSET_CATALOG:
        raise HTTPException(status_code=404, detail="រកមិនឃើញរូបភាព Editorial នេះទេ។")
    gif_bytes = await asyncio.to_thread(
        get_visual_asset_gif,
        asset_id,
        (15, 35, 66),
        (13, 122, 134),
        (217, 119, 6),
        (248, 250, 252),
        (420, 320),
        16,
        color,
    )
    return Response(
        content=gif_bytes,
        media_type="image/gif",
        headers={"Cache-Control": "public, max-age=86400"},
    )


@app.get("/api/assets/download/{asset_id}", dependencies=[Depends(require_auth)])
async def api_asset_download(asset_id: str, color: str = "#0d7a86"):
    meta = VISUAL_ASSET_CATALOG.get(asset_id)
    if not meta:
        raise HTTPException(status_code=404, detail="រកមិនឃើញរូបភាព Editorial នេះទេ។")
    gif_bytes = await asyncio.to_thread(
        get_visual_asset_gif,
        asset_id,
        (15, 35, 66),
        (13, 122, 134),
        (217, 119, 6),
        (248, 250, 252),
        (420, 320),
        16,
        color,
    )
    safe_en = "".join(ch if (ch.isalnum() or ch in ("_", "-")) else "_" for ch in meta["label_en"]).strip("_")
    dl_name = f"{asset_id}_{safe_en[:32]}.gif"
    encoded_name = quote(dl_name)
    return Response(
        content=gif_bytes,
        media_type="image/gif",
        headers={
            "Content-Disposition": f'attachment; filename="{dl_name}"; filename*=UTF-8\'\'{encoded_name}'
        },
    )


@app.get("/api/assets/download-zip", dependencies=[Depends(require_auth)])
async def api_assets_download_zip(category: str = "all", fmt: str = "gif", color: str = "#0d7a86"):
    cat = (category or "all").strip().lower()
    zip_path = await asyncio.to_thread(build_visual_assets_zip, cat, None, fmt, color, 0)
    if not zip_path.exists():
        raise HTTPException(status_code=500, detail="មិនអាចបង្កើតឯកសារ ZIP បានទេ។")
    dl_name = zip_path.name
    return FileResponse(
        str(zip_path),
        media_type="application/zip",
        headers={"Content-Disposition": f'attachment; filename="{dl_name}"'},
    )


@app.get("/api/assets/download-hd/{asset_id}", dependencies=[Depends(require_auth)])
async def api_asset_download_hd(asset_id: str, color: str = "#0d7a86"):
    meta = VISUAL_ASSET_CATALOG.get(asset_id)
    if not meta:
        raise HTTPException(status_code=404, detail="រកមិនឃើញរូបភាព Editorial នេះទេ។")
    png_bytes = await asyncio.to_thread(get_visual_asset_hd_png, asset_id, color)
    safe_en = "".join(ch if (ch.isalnum() or ch in ("_", "-")) else "_" for ch in meta["label_en"]).strip("_")
    dl_name = f"{asset_id}_{safe_en[:32]}_HD.png"
    encoded_name = quote(dl_name)
    return Response(
        content=png_bytes,
        media_type="image/png",
        headers={
            "Content-Disposition": f'attachment; filename="{dl_name}"; filename*=UTF-8\'\'{encoded_name}'
        },
    )


@app.get("/api/assets/download-svg/{asset_id}", dependencies=[Depends(require_auth)])
async def api_asset_download_svg(asset_id: str, color: str = "#0d7a86"):
    meta = VISUAL_ASSET_CATALOG.get(asset_id)
    if not meta:
        raise HTTPException(status_code=404, detail="រកមិនឃើញរូបភាព Editorial SVG នេះទេ។")
    svg_bytes = await asyncio.to_thread(get_visual_asset_svg, asset_id, color)
    safe_en = "".join(ch if (ch.isalnum() or ch in ("_", "-")) else "_" for ch in meta["label_en"]).strip("_")
    dl_name = f"{asset_id}_{safe_en[:32]}.svg"
    encoded_name = quote(dl_name)
    return Response(
        content=svg_bytes,
        media_type="image/svg+xml",
        headers={
            "Cache-Control": "public, max-age=86400",
            "Content-Disposition": f'attachment; filename="{dl_name}"; filename*=UTF-8\'\'{encoded_name}',
        },
    )
