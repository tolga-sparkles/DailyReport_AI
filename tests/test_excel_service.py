from __future__ import annotations

import hashlib
from datetime import date, datetime
from pathlib import Path

import pytest
from openpyxl import load_workbook

from app.models import Priority, Status
from app.services.excel_service import (
    ExcelFileNotFoundError,
    ExcelService,
)
from tests.conftest import HEADERS, make_record


def test_excel_headers_are_detected(excel_service: ExcelService) -> None:
    report = excel_service.inspect_workbook()
    assert report.selected_sheet == "Günlük Rapor"
    assert report.header_row == 2
    assert list(report.headers.values()) == HEADERS


def test_first_empty_row_is_found(excel_service: ExcelService) -> None:
    workbook = excel_service._load_workbook()
    try:
        layout = excel_service.detect_layout(workbook)
        assert excel_service.find_first_empty_row(layout) == 4
    finally:
        workbook.close()


def test_next_id_uses_highest_numeric_value(excel_service: ExcelService) -> None:
    workbook = excel_service._load_workbook()
    try:
        layout = excel_service.detect_layout(workbook)
        layout.worksheet["A5"] = 41
        layout.worksheet["A6"] = "metin"
        assert excel_service.find_next_id(layout) == 42
    finally:
        workbook.close()


def test_same_day_completed_work_has_duration_one(
    excel_service: ExcelService, workbook_path: Path
) -> None:
    result = excel_service.save_record(make_record())
    workbook = load_workbook(workbook_path)
    try:
        assert workbook.active.cell(result.excel_row, 11).value == 1
    finally:
        workbook.close()


def test_ongoing_work_keeps_end_date_and_duration_empty(
    excel_service: ExcelService, workbook_path: Path
) -> None:
    record = make_record(
        statu=Status.DEVAM_EDIYOR,
        baslama_tarihi=date(2026, 7, 18),
        bitis_tarihi=None,
    )
    result = excel_service.save_record(record)
    workbook = load_workbook(workbook_path)
    try:
        assert workbook.active.cell(result.excel_row, 10).value is None
        assert workbook.active.cell(result.excel_row, 11).value is None
    finally:
        workbook.close()


@pytest.mark.parametrize(
    "status",
    [Status.PLANLANDI, Status.DEVAM_EDIYOR, Status.BEKLEMEDE],
)
def test_open_statuses_clear_supplied_end_date_and_duration(
    excel_service: ExcelService,
    workbook_path: Path,
    status: Status,
) -> None:
    record = make_record(
        statu=status,
        baslama_tarihi=date(2026, 7, 18),
        bitis_tarihi=date(2026, 7, 20),
    )
    result = excel_service.save_record(record)
    workbook = load_workbook(workbook_path)
    try:
        assert workbook.active.cell(result.excel_row, 10).value is None
        assert workbook.active.cell(result.excel_row, 11).value is None
    finally:
        workbook.close()


def test_missing_excel_file_has_clear_error(tmp_path: Path) -> None:
    service = ExcelService(tmp_path / "yok.xlsx", tmp_path / "backups")
    with pytest.raises(ExcelFileNotFoundError, match="Excel dosyası bulunamadı"):
        service.inspect_workbook()


def test_new_row_preserves_existing_cell_styles(
    excel_service: ExcelService, workbook_path: Path
) -> None:
    result = excel_service.save_record(make_record())
    workbook = load_workbook(workbook_path)
    try:
        worksheet = workbook.active
        for column in range(1, 16):
            if column == 13:
                continue
            assert worksheet.cell(result.excel_row, column)._style == worksheet.cell(3, column)._style
        assert worksheet["I4"].number_format == "dd.mm.yyyy"
        assert worksheet["M4"].fill.fgColor.rgb.endswith("FFF2CC")
        assert worksheet.tables["RaporTablosu"].ref == "A2:O4"
    finally:
        workbook.close()


@pytest.mark.parametrize(
    ("priority", "fill_color"),
    [
        (Priority.DUSUK, "C6EFCE"),
        (Priority.ORTA, "FFF2CC"),
        (Priority.YUKSEK, "FCE4D6"),
        (Priority.KRITIK, "F4CCCC"),
    ],
)
def test_priority_colors_are_written_to_excel(
    excel_service: ExcelService,
    workbook_path: Path,
    priority: Priority,
    fill_color: str,
) -> None:
    result = excel_service.save_record(make_record(oncelik=priority))
    workbook = load_workbook(workbook_path)
    try:
        cell = workbook.active.cell(result.excel_row, 13)
        assert cell.fill.fgColor.rgb.endswith(fill_color)
        assert cell.font.bold is True
    finally:
        workbook.close()


def test_backup_is_created_before_save(
    excel_service: ExcelService, workbook_path: Path, tmp_path: Path
) -> None:
    original_digest = hashlib.sha256(workbook_path.read_bytes()).hexdigest()
    excel_service.save_record(make_record())
    backups = list((tmp_path / "backups").glob("*.xlsx"))
    assert len(backups) == 1
    assert hashlib.sha256(backups[0].read_bytes()).hexdigest() == original_digest


def test_dates_are_written_as_real_excel_dates(
    excel_service: ExcelService, workbook_path: Path
) -> None:
    result = excel_service.save_record(make_record())
    workbook = load_workbook(workbook_path)
    try:
        value = workbook.active.cell(result.excel_row, 9).value
        assert isinstance(value, datetime)
        assert value.date() == date(2026, 7, 18)
    finally:
        workbook.close()


def test_session_workbook_keeps_headers_and_clears_template_data(
    workbook_path: Path, tmp_path: Path
) -> None:
    original_digest = hashlib.sha256(workbook_path.read_bytes()).hexdigest()
    session_path = tmp_path / "sessions" / "oturum.xlsx"
    service = ExcelService(session_path, tmp_path / "session-backups", lock_timeout=1)
    service.initialize_from_template(workbook_path)

    report = service.inspect_workbook()
    live_data = service.get_live_excel()
    assert report.header_row == 2
    assert live_data.headers == HEADERS
    assert live_data.rows == []
    assert hashlib.sha256(workbook_path.read_bytes()).hexdigest() == original_digest

    service.save_record(make_record())
    assert len(service.get_live_excel().rows) == 1


def test_empty_session_uses_template_values_for_ai_options(
    workbook_path: Path, tmp_path: Path
) -> None:
    service = ExcelService(
        tmp_path / "sessions" / "secenek-oturumu.xlsx",
        tmp_path / "backups",
        lock_timeout=1,
        options_fallback_path=workbook_path,
        selectable_responsibles=["Example Manager", "Second Manager"],
        selectable_participants=["Example Intern", "Second Intern"],
    )
    service.initialize_from_template(workbook_path)
    categories, work_areas = service.prompt_options()
    assert categories == ["Altyapı"]
    assert work_areas == ["Network"]
    options = service.get_options()
    assert options.sorumlular == ["Example Manager", "Second Manager"]
    assert options.katilanlar == ["Example Intern", "Second Intern"]


def test_person_names_are_preserved_in_options_and_live_table(
    excel_service: ExcelService,
) -> None:
    options = excel_service.get_options()
    assert "Ali" in options.sorumlular
    live = excel_service.get_live_excel()
    assert live.rows[0][6] == "Ali"


def test_session_ids_increment_and_updates_keep_id(
    workbook_path: Path, tmp_path: Path
) -> None:
    service = ExcelService(
        tmp_path / "sessions" / "id-oturumu.xlsx",
        tmp_path / "backups",
        lock_timeout=1,
    )
    service.initialize_from_template(workbook_path)
    results = [service.save_record(make_record()) for _ in range(3)]
    assert [result.record_id for result in results] == [1, 2, 3]

    updated = make_record(
        is_adi="Güncellenmiş İş Adı",
        statu=Status.DEVAM_EDIYOR,
        bitis_tarihi=None,
    )
    update_result = service.update_record(2, updated)
    rows = service.get_live_excel().rows
    assert update_result.record_id == 2
    assert [row[0] for row in rows] == [1, 2, 3]
    assert rows[1][3] == "Güncellenmiş İş Adı"
    assert rows[1][10] is None


def test_delete_record_removes_data_and_creates_backup(
    excel_service: ExcelService, tmp_path: Path
) -> None:
    result = excel_service.delete_record(7)
    assert result.record_id == 7
    assert result.message == "Rapor başarıyla silindi."
    assert excel_service.get_live_excel().rows == []
    assert len(list((tmp_path / "backups").glob("*.xlsx"))) == 1
