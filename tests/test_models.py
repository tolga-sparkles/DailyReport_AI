from __future__ import annotations

from datetime import date

import pytest
from pydantic import ValidationError

from app.models import GeminiWorkRecord, SaveRecord, Status
from app.services.gemini_service import (
    appears_to_contain_multiple_jobs,
    classification_updates,
    completion_updates,
    infer_status,
    match_person_option,
)
from app.utils.date_utils import apply_date_defaults, calculate_duration
from app.utils.security import sanitize_excel_text
from tests.conftest import make_record


def test_formula_injection_values_are_sanitized() -> None:
    for prefix in ("=", "+", "-", "@"):
        assert sanitize_excel_text(prefix + "KOMUT") == "'" + prefix + "KOMUT"
    assert sanitize_excel_text("Normal metin") == "Normal metin"
    assert sanitize_excel_text(None) is None


def test_invalid_priority_is_rejected() -> None:
    with pytest.raises(ValidationError):
        SaveRecord(**{**make_record().model_dump(), "oncelik": "Çok Acil"})


def test_invalid_status_is_rejected() -> None:
    with pytest.raises(ValidationError):
        SaveRecord(**{**make_record().model_dump(), "statu": "Bitti Sayılır"})


def test_gemini_response_is_validated_by_pydantic() -> None:
    record = GeminiWorkRecord.model_validate(
        {
            "kategori": "Altyapı",
            "is_alani": "Network",
            "is_adi": "Switch Değişimi",
            "aciklama": "Switch değiştirildi.",
            "talep_eden": None,
            "sorumlu": "Ali",
            "stajyer_iup": None,
            "baslama_tarihi": None,
            "bitis_tarihi": None,
            "etkilenen_kullanicilar": "Tüm Personel",
            "oncelik": "Orta",
            "statu": "Tamamlandı",
            "notlar_link": None,
        }
    )
    assert record.is_adi == "Switch Değişimi"
    assert record.oncelik.value == "Orta"
    assert record.sorumlu == "ALİ ÖZTÜRK"


def test_person_aliases_are_saved_under_one_name() -> None:
    record = make_record(sorumlu="Ali", stajyer_iup="Ali Bey")
    assert record.sorumlu == "ALİ ÖZTÜRK"
    assert record.stajyer_iup == "ALİ ÖZTÜRK"


def test_date_duration_rules() -> None:
    assert calculate_duration(date(2026, 7, 18), date(2026, 7, 18)) == 1
    assert calculate_duration(date(2026, 7, 18), None) is None
    for status in (Status.PLANLANDI, Status.DEVAM_EDIYOR, Status.BEKLEMEDE):
        _, end = apply_date_defaults(
            date(2026, 7, 18), date(2026, 7, 20), status
        )
        assert end is None


def test_multiple_numbered_jobs_are_detected() -> None:
    text = "1) Switch değiştirildi.\n2) Yeni kullanıcı hesapları açıldı."
    assert appears_to_contain_multiple_jobs(text)
    assert not appears_to_contain_multiple_jobs(
        "Switch değiştirildi ve aynı çalışmada VLAN ayarları tamamlandı."
    )


def test_work_area_is_inferred_from_technical_text() -> None:
    result = GeminiWorkRecord(
        is_adi="Omurga Switch Değişimi",
        aciklama="VLAN ayarları tamamlandı.",
        oncelik="Orta",
        statu="Tamamlandı",
    )
    updates = classification_updates(
        result,
        "Ana binadaki switch değiştirildi.",
        ["Altyapı", "Mevzuat"],
        ["Network", "Veri Güvenliği"],
    )
    assert updates == {"is_alani": "Network", "kategori": "Altyapı"}


def test_data_security_work_area_is_inferred() -> None:
    result = GeminiWorkRecord(
        is_adi="KVKK Envanteri",
        aciklama="Kişisel veri envanteri güncellendi.",
        oncelik="Orta",
        statu="Tamamlandı",
    )
    updates = classification_updates(
        result,
        "KVKK veri işleme envanteri incelendi.",
        ["Altyapı", "Mevzuat"],
        ["Network", "Veri Güvenliği"],
    )
    assert updates == {"is_alani": "Veri Güvenliği", "kategori": "Mevzuat"}


def test_ai_result_is_completed_from_explicit_source_details() -> None:
    result = GeminiWorkRecord(oncelik="Orta")
    updates = completion_updates(
        result,
        (
            "Ana binadaki sunucuyu değiştirdik, herkes etkilendi. "
            "Ali sorumluydu, Can da çalışmaya katıldı. "
            "Bilgi İşlem tarafından talep edilmişti, çalışma devam ediyor ve bitmedi. "
            "Detay: https://example.com/kayit"
        ),
        ["Altyapı", "Mevzuat"],
        ["Network", "Sistem", "Veri Güvenliği"],
        ["ALİ ÖZTÜRK", "AHMET YILMAZ"],
        ["Can", "Ayşe"],
        ["Bilgi İşlem"],
        ["Tüm Personel"],
    )
    assert updates["kategori"] == "Altyapı"
    assert updates["is_alani"] == "Sistem"
    assert updates["sorumlu"] == "ALİ ÖZTÜRK"
    assert updates["stajyer_iup"] == "Can"
    assert updates["talep_eden"] == "Bilgi İşlem"
    assert updates["etkilenen_kullanicilar"] == "Tüm Personel"
    assert updates["statu"] == Status.DEVAM_EDIYOR
    assert updates["notlar_link"] == "https://example.com/kayit"
    assert updates["is_adi"]
    assert updates["aciklama"]


def test_status_and_person_variants_are_normalized() -> None:
    assert infer_status("Çalışma tamamlanmadı ve devam ediyor.") == Status.DEVAM_EDIYOR
    assert match_person_option("Ahmet Bey", ["AHMET YILMAZ"]) == "AHMET YILMAZ"


def test_standard_work_area_is_used_when_excel_has_no_matching_option() -> None:
    result = GeminiWorkRecord(oncelik="Orta")
    updates = classification_updates(
        result,
        "Ana binadaki sunucuyu değiştirdik.",
        ["Altyapı", "Mevzuat"],
        ["Network", "Veri Güvenliği"],
    )
    assert updates == {"is_alani": "Sistem", "kategori": "Altyapı"}
