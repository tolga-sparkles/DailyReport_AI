from __future__ import annotations

import hashlib

from fastapi.testclient import TestClient

from app.config import Settings, get_settings
from app.main import (
    _mail_last_sent,
    app,
    get_excel_service,
    get_gemini_service,
    get_mail_service,
)
from app.models import GeminiWorkRecord
from tests.conftest import make_record


class FakeGeminiService:
    async def analyze(self, payload, categories, work_areas, **options):
        assert "Altyapı" in categories
        assert "Network" in work_areas
        assert "Ali" in options["responsibles"]
        assert "Can" in options["participants"]
        return GeminiWorkRecord(
            kategori="Altyapı",
            is_alani="Network",
            is_adi="Omurga Switch Değişimi",
            aciklama="Omurga switchi değiştirilerek VLAN ayarları tamamlandı.",
            talep_eden="Bilgi İşlem",
            sorumlu="Ali",
            stajyer_iup="Can",
            etkilenen_kullanicilar="Tüm Personel",
            oncelik="Orta",
            statu="Tamamlandı",
        )


class FakeMailService:
    def __init__(self) -> None:
        self.sent: list[dict[str, object]] = []

    def send_excel(
        self, recipient, subject, body, attachment_path, attachment_filename
    ) -> None:
        self.sent.append(
            {
                "recipient": recipient,
                "subject": subject,
                "body": body,
                "attachment_path": attachment_path,
                "attachment_bytes": attachment_path.read_bytes(),
                "attachment_filename": attachment_filename,
            }
        )


def test_settings_parse_private_selection_lists_without_duplicates() -> None:
    settings = Settings(
        _env_file=None,
        selectable_responsibles="Example Manager, Second Manager,Example Manager",
        selectable_participants="Example Intern, Second Intern",
        mail_allowed_recipients="USER@example.com,user@example.com",
    )
    assert settings.responsible_list == ["Example Manager", "Second Manager"]
    assert settings.participant_list == ["Example Intern", "Second Intern"]
    assert settings.mail_recipient_list == ["user@example.com"]


def test_analyze_endpoint_uses_mocked_gemini(excel_service) -> None:
    app.dependency_overrides[get_excel_service] = lambda: excel_service
    app.dependency_overrides[get_gemini_service] = lambda: FakeGeminiService()
    try:
        with TestClient(app) as client:
            response = client.post(
                "/api/analyze",
                json={
                    "text": "Ali ve Can ile omurga switchini değiştirip VLAN ayarlarını yaptık.",
                },
            )
        assert response.status_code == 200
        body = response.json()
        assert body["is_adi"] == "Omurga Switch Değişimi"
        assert body["baslama_tarihi"] is not None
        assert body["bitis_tarihi"] is not None
    finally:
        app.dependency_overrides.clear()


def test_analyze_and_save_immediately_updates_live_excel(excel_service) -> None:
    app.dependency_overrides[get_excel_service] = lambda: excel_service
    app.dependency_overrides[get_gemini_service] = lambda: FakeGeminiService()
    try:
        with TestClient(app) as client:
            response = client.post(
                "/api/analyze-and-save",
                json={
                    "text": "Ali ve Can ile omurga switchini değiştirip VLAN ayarlarını yaptık.",
                },
            )
            live_response = client.get("/api/records")
        assert response.status_code == 200
        assert response.json()["record_id"] == 8
        assert response.json()["analysis"]["is_adi"] == "Omurga Switch Değişimi"
        assert live_response.status_code == 200
        assert live_response.json()["rows"][-1][3] == "Omurga Switch Değişimi"
    finally:
        app.dependency_overrides.clear()


def test_save_endpoint_writes_confirmed_record(excel_service) -> None:
    app.dependency_overrides[get_excel_service] = lambda: excel_service
    try:
        with TestClient(app) as client:
            response = client.post(
                "/api/save", json=make_record().model_dump(mode="json")
            )
        assert response.status_code == 200
        assert response.json()["record_id"] == 8
        assert response.json()["excel_row"] == 4
    finally:
        app.dependency_overrides.clear()


def test_update_endpoint_edits_row_without_changing_id(excel_service) -> None:
    app.dependency_overrides[get_excel_service] = lambda: excel_service
    payload = make_record(is_adi="Tablodan Güncellenen İş").model_dump(mode="json")
    try:
        with TestClient(app) as client:
            response = client.put("/api/records/7", json=payload)
            live_response = client.get("/api/records")
        assert response.status_code == 200
        assert response.json()["record_id"] == 7
        assert live_response.json()["rows"][0][0] == 7
        assert live_response.json()["rows"][0][3] == "Tablodan Güncellenen İş"
    finally:
        app.dependency_overrides.clear()


def test_delete_endpoint_removes_record(excel_service) -> None:
    app.dependency_overrides[get_excel_service] = lambda: excel_service
    try:
        with TestClient(app) as client:
            response = client.delete("/api/records/7")
            live_response = client.get("/api/records")
            missing_response = client.delete("/api/records/7")
        assert response.status_code == 200
        assert response.json()["record_id"] == 7
        assert live_response.json()["rows"] == []
        assert missing_response.status_code == 404
    finally:
        app.dependency_overrides.clear()


def test_short_analysis_text_returns_turkish_error() -> None:
    with TestClient(app) as client:
        response = client.post("/api/analyze", json={"text": "kısa"})
    assert response.status_code == 422
    assert "10-5000" in response.json()["detail"]


def test_interface_shows_automatic_table_save() -> None:
    with TestClient(app) as client:
        response = client.get("/")
    assert response.status_code == 200
    assert "Değişiklikler otomatik kaydedilir" in response.text
    assert 'id="saveTableChanges"' not in response.text
    assert '<select id="sorumlu"' in response.text
    assert '<select id="stajyer_iup"' in response.text
    assert 'id="responsible"' not in response.text
    assert 'id="participant"' not in response.text
    assert 'id="dateDialog"' in response.text
    assert 'id="dateCalendarDays"' in response.text
    assert 'data-date-shortcut="today"' in response.text
    assert 'id="mailOpenButton"' in response.text
    assert 'id="mailDialog"' in response.text


def test_save_rejects_people_outside_select_options(excel_service) -> None:
    app.dependency_overrides[get_excel_service] = lambda: excel_service
    try:
        with TestClient(app) as client:
            responsible_response = client.post(
                "/api/save",
                json=make_record(sorumlu="Liste Dışı Kişi").model_dump(mode="json"),
            )
            participant_response = client.post(
                "/api/save",
                json=make_record(stajyer_iup="Liste Dışı Stajyer").model_dump(mode="json"),
            )
        assert responsible_response.status_code == 422
        assert responsible_response.json()["detail"] == "Sorumlu kişi yalnızca listeden seçilebilir."
        assert participant_response.status_code == 422
        assert participant_response.json()["detail"] == "Stajyer/İUP yalnızca listeden seçilebilir."
    finally:
        app.dependency_overrides.clear()


def test_download_returns_excel_without_modifying_source(
    excel_service, workbook_path
) -> None:
    original_digest = hashlib.sha256(workbook_path.read_bytes()).hexdigest()
    app.dependency_overrides[get_excel_service] = lambda: excel_service
    try:
        with TestClient(app) as client:
            response = client.get("/api/download")
        assert response.status_code == 200
        assert response.content[:2] == b"PK"
        assert ".xlsx" in response.headers["content-disposition"]
        assert hashlib.sha256(response.content).hexdigest() == original_digest
        assert hashlib.sha256(workbook_path.read_bytes()).hexdigest() == original_digest
    finally:
        app.dependency_overrides.clear()


def test_mail_options_expose_only_safe_configuration(workbook_path, tmp_path) -> None:
    settings = Settings(
        excel_file_path=workbook_path,
        backup_dir=tmp_path / "backups",
        mail_sender="sender@example.com",
        mail_allowed_recipients="recipient@example.com, ikinci@example.com",
        mail_smtp_app_password="",
    )
    app.dependency_overrides[get_settings] = lambda: settings
    try:
        with TestClient(app) as client:
            response = client.get("/api/mail/options")
        assert response.status_code == 200
        assert response.json()["sender"] == "sender@example.com"
        assert response.json()["recipients"] == [
            "recipient@example.com",
            "ikinci@example.com",
        ]
        assert response.json()["configured"] is False
        assert "password" not in response.text.casefold()
    finally:
        app.dependency_overrides.clear()


def test_mail_send_attaches_session_excel_and_removes_snapshot(
    excel_service, workbook_path
) -> None:
    original_digest = hashlib.sha256(workbook_path.read_bytes()).hexdigest()
    settings = Settings(
        excel_file_path=workbook_path,
        mail_sender="sender@example.com",
        mail_allowed_recipients="recipient@example.com",
        mail_smtp_app_password="abcdefghijklmnop",
    )
    fake_mail = FakeMailService()
    _mail_last_sent.clear()
    app.dependency_overrides[get_settings] = lambda: settings
    app.dependency_overrides[get_excel_service] = lambda: excel_service
    app.dependency_overrides[get_mail_service] = lambda: fake_mail
    try:
        with TestClient(app) as client:
            response = client.post(
                "/api/mail/send",
                json={
                    "recipient": "recipient@example.com",
                    "subject": "Gün Sonu Raporu",
                    "message": "Rapor ekte sunulmuştur.",
                },
            )
        assert response.status_code == 200
        assert len(fake_mail.sent) == 1
        sent = fake_mail.sent[0]
        assert sent["recipient"] == "recipient@example.com"
        assert sent["attachment_bytes"][:2] == b"PK"
        assert sent["attachment_filename"] == workbook_path.name
        assert not sent["attachment_path"].exists()
        assert hashlib.sha256(workbook_path.read_bytes()).hexdigest() == original_digest
    finally:
        _mail_last_sent.clear()
        app.dependency_overrides.clear()


def test_mail_send_rejects_recipient_outside_allowlist(
    excel_service, workbook_path
) -> None:
    settings = Settings(
        excel_file_path=workbook_path,
        mail_allowed_recipients="recipient@example.com",
        mail_smtp_app_password="abcdefghijklmnop",
    )
    fake_mail = FakeMailService()
    app.dependency_overrides[get_settings] = lambda: settings
    app.dependency_overrides[get_excel_service] = lambda: excel_service
    app.dependency_overrides[get_mail_service] = lambda: fake_mail
    try:
        with TestClient(app) as client:
            response = client.post(
                "/api/mail/send",
                json={
                    "recipient": "outside@example.com",
                    "subject": "Rapor",
                    "message": "Rapor ekte.",
                },
            )
        assert response.status_code == 422
        assert fake_mail.sent == []
    finally:
        app.dependency_overrides.clear()


def test_browser_sessions_use_isolated_workbooks(workbook_path, tmp_path) -> None:
    original_digest = hashlib.sha256(workbook_path.read_bytes()).hexdigest()
    settings = Settings(
        excel_file_path=workbook_path,
        backup_dir=tmp_path / "backups",
        excel_lock_timeout=1,
        selectable_responsibles="Ali",
        selectable_participants="Can",
    )
    app.dependency_overrides[get_settings] = lambda: settings
    try:
        with TestClient(app) as first_client:
            first_client.get("/")
            first_cookie = first_client.cookies.get("gun_sonu_oturum")
            assert first_client.get("/api/records").json()["rows"] == []
            save_response = first_client.post(
                "/api/save", json=make_record().model_dump(mode="json")
            )
            assert save_response.status_code == 200
            assert len(first_client.get("/api/records").json()["rows"]) == 1

        with TestClient(app) as second_client:
            second_client.get("/")
            second_cookie = second_client.cookies.get("gun_sonu_oturum")
            assert second_cookie != first_cookie
            live_data = second_client.get("/api/records").json()
            assert live_data["rows"] == []
            assert live_data["headers"][0] == "ID"

        assert hashlib.sha256(workbook_path.read_bytes()).hexdigest() == original_digest
        assert len(list((tmp_path / "sessions").glob("*.xlsx"))) == 2
    finally:
        app.dependency_overrides.clear()
