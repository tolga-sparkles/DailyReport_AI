from __future__ import annotations

from datetime import date
import re
from threading import Lock
from time import monotonic
from uuid import uuid4

from fastapi import Depends, FastAPI, HTTPException, Request
from fastapi.exceptions import RequestValidationError
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from pydantic import ValidationError
from starlette.concurrency import run_in_threadpool
from starlette.background import BackgroundTask

from app.config import PROJECT_ROOT, Settings, get_settings
from app.models import (
    AnalyzeAndSaveResponse,
    AnalysisRequest,
    GeminiWorkRecord,
    LiveExcelResponse,
    MailOptionsResponse,
    MailSendRequest,
    MailSendResponse,
    OptionsResponse,
    SaveRecord,
    SaveResponse,
    Status,
)
from app.services.excel_service import ExcelService, ExcelServiceError
from app.services.gemini_service import (
    GeminiConfigurationError,
    GeminiInvalidJsonError,
    GeminiSchemaValidationError,
    GeminiService,
    GeminiUnavailableError,
    MultipleJobsError,
)
from app.services.mail_service import (
    MailConfigurationError,
    MailDeliveryError,
    MailService,
)
from app.utils.date_utils import apply_date_defaults


app = FastAPI(
    title="Gün Sonu Raporu",
    description="Doğal dildeki günlük işleri onay sonrasında Excel'e kaydeder.",
    version="1.0.0",
)
app.mount("/static", StaticFiles(directory=PROJECT_ROOT / "app/static"), name="static")
templates = Jinja2Templates(directory=PROJECT_ROOT / "app/templates")
MAX_REQUEST_BYTES = 64 * 1024
SESSION_COOKIE_NAME = "gun_sonu_oturum"
SESSION_ID_PATTERN = re.compile(r"^[a-f0-9]{32}$")
MAIL_SEND_COOLDOWN_SECONDS = 60.0
_mail_send_lock = Lock()
_mail_last_sent: dict[str, float] = {}


@app.middleware("http")
async def reject_oversized_requests(request: Request, call_next):
    content_length = request.headers.get("content-length")
    if content_length:
        try:
            if int(content_length) > MAX_REQUEST_BYTES:
                return JSONResponse(
                    status_code=413,
                    content={"detail": "Gönderilen istek izin verilen boyutu aşıyor."},
                )
        except ValueError:
            return JSONResponse(
                status_code=400,
                content={"detail": "Geçersiz istek boyutu bilgisi."},
            )
    return await call_next(request)


@app.middleware("http")
async def assign_browser_session(request: Request, call_next):
    session_id = request.cookies.get(SESSION_COOKIE_NAME, "")
    is_new_session = not SESSION_ID_PATTERN.fullmatch(session_id)
    if is_new_session:
        session_id = uuid4().hex
    request.state.session_id = session_id
    response = await call_next(request)
    if is_new_session:
        response.set_cookie(
            key=SESSION_COOKIE_NAME,
            value=session_id,
            httponly=True,
            samesite="lax",
            secure=False,
            path="/",
        )
    return response


def get_excel_service(
    request: Request, settings: Settings = Depends(get_settings)
) -> ExcelService:
    session_id = request.state.session_id
    service = ExcelService(
        excel_path=settings.resolved_excel_path.parent / "sessions" / f"{session_id}.xlsx",
        backup_dir=settings.resolved_backup_dir / "sessions" / session_id,
        lock_timeout=settings.excel_lock_timeout,
        options_fallback_path=settings.resolved_excel_path,
        selectable_responsibles=settings.responsible_list,
        selectable_participants=settings.participant_list,
    )
    service.initialize_from_template(settings.resolved_excel_path)
    return service


def get_gemini_service(settings: Settings = Depends(get_settings)) -> GeminiService:
    return GeminiService(settings)


def get_mail_service(settings: Settings = Depends(get_settings)) -> MailService:
    return MailService(settings)


def reserve_mail_send(session_id: str, client_ip: str, recipient: str) -> None:
    now = monotonic()
    keys = (
        f"session:{session_id}",
        f"ip:{client_ip}",
        f"recipient:{recipient}",
    )
    with _mail_send_lock:
        for key in keys:
            last_sent = _mail_last_sent.get(key)
            if last_sent is not None and now - last_sent < MAIL_SEND_COOLDOWN_SECONDS:
                remaining = max(
                    1, int(MAIL_SEND_COOLDOWN_SECONDS - (now - last_sent))
                )
                raise HTTPException(
                    status_code=429,
                    detail=f"Yeni bir mail göndermek için {remaining} saniye bekleyin.",
                )
        for key in keys:
            _mail_last_sent[key] = now


def validate_people_selection(
    responsible: str | None,
    participant: str | None,
    options: OptionsResponse,
) -> None:
    """Kişi alanlarında yalnızca Excel'den gelen seçeneklere izin verir."""
    if responsible and responsible not in options.sorumlular:
        raise HTTPException(
            status_code=422,
            detail="Sorumlu kişi yalnızca listeden seçilebilir.",
        )
    if participant and participant not in options.katilanlar:
        raise HTTPException(
            status_code=422,
            detail="Stajyer/İUP yalnızca listeden seçilebilir.",
        )


@app.exception_handler(RequestValidationError)
async def validation_exception_handler(
    request: Request, exc: RequestValidationError
) -> JSONResponse:
    errors = exc.errors()
    locations = {str(item) for error in errors for item in error.get("loc", ())}
    if "text" in locations:
        message = "Açıklama boş bırakılamaz ve 10-5000 karakter arasında olmalıdır."
    else:
        message = "Gönderilen alanlardan biri eksik veya geçersiz. Formu kontrol edin."
    return JSONResponse(status_code=422, content={"detail": message})


@app.get("/", include_in_schema=False)
async def index(request: Request):
    return templates.TemplateResponse(request=request, name="index.html")


@app.get("/api/options", response_model=OptionsResponse)
async def options(
    excel_service: ExcelService = Depends(get_excel_service),
) -> OptionsResponse:
    try:
        return await run_in_threadpool(excel_service.get_options)
    except ExcelServiceError as exc:
        raise HTTPException(status_code=503, detail=str(exc)) from exc


@app.get("/api/download", response_class=FileResponse)
async def download_excel(
    excel_service: ExcelService = Depends(get_excel_service),
    settings: Settings = Depends(get_settings),
) -> FileResponse:
    try:
        snapshot = await run_in_threadpool(excel_service.create_download_snapshot)
        return FileResponse(
            path=snapshot,
            filename=settings.resolved_excel_path.name,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            background=BackgroundTask(excel_service.remove_download_snapshot, snapshot),
        )
    except ExcelServiceError as exc:
        raise HTTPException(status_code=503, detail=str(exc)) from exc


@app.get("/api/mail/options", response_model=MailOptionsResponse)
async def mail_options(
    settings: Settings = Depends(get_settings),
) -> MailOptionsResponse:
    today = date.today().strftime("%d.%m.%Y")
    return MailOptionsResponse(
        sender=settings.mail_sender.strip(),
        recipients=settings.mail_recipient_list,
        attachment_filename=settings.resolved_excel_path.name,
        default_subject=f"Gün Sonu Raporu – {today}",
        default_message="Gün sonu raporu ekte bilgilerinize sunulmuştur.",
        configured=settings.mail_is_configured,
    )


@app.post("/api/mail/send", response_model=MailSendResponse)
async def send_mail(
    request: Request,
    payload: MailSendRequest,
    excel_service: ExcelService = Depends(get_excel_service),
    mail_service: MailService = Depends(get_mail_service),
    settings: Settings = Depends(get_settings),
) -> MailSendResponse:
    recipient = payload.recipient.strip().lower()
    if recipient not in settings.mail_recipient_list:
        raise HTTPException(
            status_code=422,
            detail="Alıcı adresi yalnızca izin verilen listeden seçilebilir.",
        )
    if not settings.mail_is_configured:
        raise HTTPException(
            status_code=503,
            detail="Mail gönderimi için 16 karakterlik Gmail uygulama şifresi yapılandırılmamış.",
        )
    client_ip = request.client.host if request.client else "unknown"
    reserve_mail_send(request.state.session_id, client_ip, recipient)
    snapshot = None
    try:
        snapshot = await run_in_threadpool(excel_service.create_download_snapshot)
        await run_in_threadpool(
            mail_service.send_excel,
            recipient,
            payload.subject,
            payload.message,
            snapshot,
            settings.resolved_excel_path.name,
        )
        return MailSendResponse()
    except MailConfigurationError as exc:
        raise HTTPException(status_code=503, detail=str(exc)) from exc
    except MailDeliveryError as exc:
        raise HTTPException(status_code=502, detail=str(exc)) from exc
    except ExcelServiceError as exc:
        raise HTTPException(status_code=503, detail=str(exc)) from exc
    finally:
        if snapshot is not None:
            await run_in_threadpool(excel_service.remove_download_snapshot, snapshot)


@app.get("/api/records", response_model=LiveExcelResponse)
async def live_excel(
    excel_service: ExcelService = Depends(get_excel_service),
) -> LiveExcelResponse:
    try:
        return await run_in_threadpool(excel_service.get_live_excel)
    except ExcelServiceError as exc:
        raise HTTPException(status_code=503, detail=str(exc)) from exc


@app.put("/api/records/{record_id}", response_model=SaveResponse)
async def update_excel_record(
    record_id: int,
    payload: SaveRecord,
    excel_service: ExcelService = Depends(get_excel_service),
) -> SaveResponse:
    if record_id < 1:
        raise HTTPException(status_code=422, detail="Kayıt ID geçersiz.")
    try:
        options = await run_in_threadpool(excel_service.get_options)
        validate_people_selection(payload.sorumlu, payload.stajyer_iup, options)
        return await run_in_threadpool(
            excel_service.update_record, record_id, payload
        )
    except ExcelServiceError as exc:
        status_code = 404 if "bulunamadı" in str(exc) else 503
        raise HTTPException(status_code=status_code, detail=str(exc)) from exc


@app.delete("/api/records/{record_id}", response_model=SaveResponse)
async def delete_excel_record(
    record_id: int,
    excel_service: ExcelService = Depends(get_excel_service),
) -> SaveResponse:
    if record_id < 1:
        raise HTTPException(status_code=422, detail="Kayıt ID geçersiz.")
    try:
        return await run_in_threadpool(excel_service.delete_record, record_id)
    except ExcelServiceError as exc:
        status_code = 404 if "bulunamadı" in str(exc) else 503
        raise HTTPException(status_code=status_code, detail=str(exc)) from exc


@app.post("/api/analyze", response_model=GeminiWorkRecord)
async def analyze(
    payload: AnalysisRequest,
    excel_service: ExcelService = Depends(get_excel_service),
    gemini_service: GeminiService = Depends(get_gemini_service),
) -> GeminiWorkRecord:
    try:
        options = await run_in_threadpool(excel_service.get_options)
        validate_people_selection(payload.responsible, payload.participant, options)
        result = await gemini_service.analyze(
            payload,
            options.kategoriler[:100],
            options.is_alanlari[:100],
            responsibles=options.sorumlular,
            participants=options.katilanlar,
            requesters=options.talep_edenler,
            affected_users=options.etkilenen_kullanicilar,
        )
        result = result.model_copy(
            update={
                "sorumlu": result.sorumlu if result.sorumlu in options.sorumlular else None,
                "stajyer_iup": (
                    result.stajyer_iup if result.stajyer_iup in options.katilanlar else None
                ),
            }
        )
        status = result.statu or Status.PLANLANDI
        start, end = apply_date_defaults(
            result.baslama_tarihi,
            result.bitis_tarihi,
            status,
            today=date.today(),
        )
        return result.model_copy(
            update={"statu": status, "baslama_tarihi": start, "bitis_tarihi": end}
        )
    except MultipleJobsError as exc:
        raise HTTPException(status_code=422, detail=str(exc)) from exc
    except GeminiConfigurationError as exc:
        raise HTTPException(status_code=503, detail=str(exc)) from exc
    except (GeminiInvalidJsonError, GeminiSchemaValidationError) as exc:
        raise HTTPException(status_code=502, detail=str(exc)) from exc
    except GeminiUnavailableError as exc:
        raise HTTPException(status_code=503, detail=str(exc)) from exc
    except ExcelServiceError as exc:
        raise HTTPException(status_code=503, detail=str(exc)) from exc


@app.post("/api/save", response_model=SaveResponse)
async def save(
    payload: SaveRecord,
    excel_service: ExcelService = Depends(get_excel_service),
) -> SaveResponse:
    try:
        options = await run_in_threadpool(excel_service.get_options)
        validate_people_selection(payload.sorumlu, payload.stajyer_iup, options)
        return await run_in_threadpool(excel_service.save_record, payload)
    except ExcelServiceError as exc:
        raise HTTPException(status_code=503, detail=str(exc)) from exc


@app.post("/api/analyze-and-save", response_model=AnalyzeAndSaveResponse)
async def analyze_and_save(
    payload: AnalysisRequest,
    excel_service: ExcelService = Depends(get_excel_service),
    gemini_service: GeminiService = Depends(get_gemini_service),
) -> AnalyzeAndSaveResponse:
    analysis = await analyze(payload, excel_service, gemini_service)
    try:
        confirmed_record = SaveRecord.model_validate(analysis.model_dump())
    except ValidationError as exc:
        raise HTTPException(
            status_code=422,
            detail=(
                "Yapay zekâ kaydı tamamlamak için yeterli bilgi üretemedi. "
                "Lütfen işi biraz daha ayrıntılı anlatın."
            ),
        ) from exc
    try:
        saved = await run_in_threadpool(excel_service.save_record, confirmed_record)
        return AnalyzeAndSaveResponse(**saved.model_dump(), analysis=analysis)
    except ExcelServiceError as exc:
        raise HTTPException(status_code=503, detail=str(exc)) from exc
