from __future__ import annotations

from datetime import date
from enum import Enum

from pydantic import BaseModel, ConfigDict, Field, ValidationInfo, field_validator, model_validator


def canonicalize_person_name(value: str | None) -> str | None:
    """Bilinen kısa kişi adlarını tek ve tutarlı ada dönüştürür."""
    if value is None:
        return None
    normalized = " ".join(value.split()).casefold().translate(
        str.maketrans({"ı": "i", "ç": "c", "ö": "o", "ş": "s", "ğ": "g", "ü": "u"})
    )
    if normalized in {"ali", "ali bey", "ali ozturk", "ali ozturk bey"}:
        return "ALİ ÖZTÜRK"
    return value


class Priority(str, Enum):
    DUSUK = "Düşük"
    ORTA = "Orta"
    YUKSEK = "Yüksek"
    KRITIK = "Kritik"


class Status(str, Enum):
    PLANLANDI = "Planlandı"
    DEVAM_EDIYOR = "Devam Ediyor"
    BEKLEMEDE = "Beklemede"
    TAMAMLANDI = "Tamamlandı"
    IPTAL_EDILDI = "İptal Edildi"


class AnalysisRequest(BaseModel):
    model_config = ConfigDict(str_strip_whitespace=True)

    text: str = Field(min_length=10, max_length=5000)
    responsible: str | None = Field(default=None, max_length=200)
    participant: str | None = Field(default=None, max_length=200)

    @field_validator("responsible", "participant", mode="before")
    @classmethod
    def blank_optional_text(cls, value: object) -> object:
        if isinstance(value, str) and not value.strip():
            return None
        return canonicalize_person_name(value) if isinstance(value, str) else value


class GeminiWorkRecord(BaseModel):
    """Gemini structured-output şeması; eksik kaynak bilgisi null kalabilir."""

    # Gemini response_schema, JSON Schema'daki additionalProperties anahtarını
    # kabul etmediği için ekstra alan yasağı burada şemaya yansıtılmaz.
    model_config = ConfigDict(str_strip_whitespace=True, extra="ignore")

    kategori: str | None = Field(default=None, max_length=200)
    is_alani: str | None = Field(default=None, max_length=200)
    is_adi: str | None = Field(default=None, max_length=300)
    aciklama: str | None = Field(default=None, max_length=3000)
    talep_eden: str | None = Field(default=None, max_length=200)
    sorumlu: str | None = Field(default=None, max_length=200)
    stajyer_iup: str | None = Field(default=None, max_length=200)
    baslama_tarihi: date | None = None
    bitis_tarihi: date | None = None
    etkilenen_kullanicilar: str | None = Field(default=None, max_length=500)
    oncelik: Priority = Priority.ORTA
    statu: Status | None = None
    notlar_link: str | None = Field(default=None, max_length=1000)

    @field_validator(
        "kategori",
        "is_alani",
        "is_adi",
        "aciklama",
        "talep_eden",
        "sorumlu",
        "stajyer_iup",
        "etkilenen_kullanicilar",
        "notlar_link",
        mode="before",
    )
    @classmethod
    def normalize_optional_text(cls, value: object, info: ValidationInfo) -> object:
        if isinstance(value, str):
            value = " ".join(value.split())
            if info.field_name in {"sorumlu", "stajyer_iup"}:
                value = canonicalize_person_name(value)
            return value or None
        return value


class SaveRecord(BaseModel):
    """Kullanıcının ön izleme ekranında onayladığı kayıt."""

    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    kategori: str | None = Field(default=None, max_length=200)
    is_alani: str | None = Field(default=None, max_length=200)
    is_adi: str = Field(min_length=2, max_length=300)
    aciklama: str = Field(min_length=2, max_length=3000)
    talep_eden: str | None = Field(default=None, max_length=200)
    sorumlu: str | None = Field(default=None, max_length=200)
    stajyer_iup: str | None = Field(default=None, max_length=200)
    baslama_tarihi: date | None = None
    bitis_tarihi: date | None = None
    etkilenen_kullanicilar: str | None = Field(default=None, max_length=500)
    oncelik: Priority
    statu: Status
    notlar_link: str | None = Field(default=None, max_length=1000)

    @field_validator(
        "kategori",
        "is_alani",
        "is_adi",
        "aciklama",
        "talep_eden",
        "sorumlu",
        "stajyer_iup",
        "etkilenen_kullanicilar",
        "notlar_link",
        mode="before",
    )
    @classmethod
    def normalize_text(cls, value: object, info: ValidationInfo) -> object:
        if isinstance(value, str):
            value = " ".join(value.split())
            if info.field_name in {"sorumlu", "stajyer_iup"}:
                value = canonicalize_person_name(value)
            return value or None
        return value

    @model_validator(mode="after")
    def dates_are_ordered(self) -> "SaveRecord":
        if self.baslama_tarihi and self.bitis_tarihi:
            if self.bitis_tarihi < self.baslama_tarihi:
                raise ValueError("Bitiş tarihi başlama tarihinden önce olamaz.")
        return self


class SaveResponse(BaseModel):
    success: bool = True
    message: str = "Rapor başarıyla kaydedildi."
    record_id: int
    excel_row: int


class AnalyzeAndSaveResponse(SaveResponse):
    analysis: GeminiWorkRecord


class OptionsResponse(BaseModel):
    kategoriler: list[str]
    is_alanlari: list[str]
    sorumlular: list[str]
    talep_edenler: list[str]
    katilanlar: list[str]
    etkilenen_kullanicilar: list[str]
    oncelikler: list[str]
    statuler: list[str]


class LiveExcelResponse(BaseModel):
    headers: list[str]
    rows: list[list[str | int | float | None]]


class MailOptionsResponse(BaseModel):
    sender: str
    recipients: list[str]
    attachment_filename: str
    default_subject: str
    default_message: str
    configured: bool


class MailSendRequest(BaseModel):
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    recipient: str = Field(min_length=3, max_length=254)
    subject: str = Field(min_length=1, max_length=200)
    message: str = Field(min_length=1, max_length=2000)

    @field_validator("subject")
    @classmethod
    def reject_header_breaks(cls, value: str) -> str:
        if "\r" in value or "\n" in value:
            raise ValueError("Konu satır sonu içeremez.")
        return value


class MailSendResponse(BaseModel):
    success: bool = True
    message: str = "Rapor başarıyla mail olarak gönderildi."
