from __future__ import annotations

import os
import re
import shutil
import tempfile
import unicodedata
from copy import copy
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any

from filelock import FileLock, Timeout
from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import PatternFill
from openpyxl.utils.cell import get_column_letter, range_boundaries
from openpyxl.worksheet.worksheet import Worksheet

from app.models import (
    LiveExcelResponse,
    OptionsResponse,
    Priority,
    SaveRecord,
    SaveResponse,
    Status,
    canonicalize_person_name,
)
from app.utils.date_utils import apply_date_defaults, calculate_duration
from app.utils.security import sanitize_excel_text


class ExcelServiceError(Exception):
    """Kullanıcıya güvenli bir mesajla gösterilebilen Excel hatası."""


class ExcelFileNotFoundError(ExcelServiceError):
    pass


class ExcelColumnsMismatchError(ExcelServiceError):
    pass


class ExcelFileLockedError(ExcelServiceError):
    pass


class ExcelPermissionError(ExcelServiceError):
    pass


FIELD_ORDER = (
    "id",
    "kategori",
    "is_alani",
    "is_adi",
    "aciklama",
    "talep_eden",
    "sorumlu",
    "stajyer_iup",
    "baslama_tarihi",
    "bitis_tarihi",
    "sure",
    "etkilenen_kullanicilar",
    "oncelik",
    "statu",
    "notlar_link",
)

HEADER_ALIASES = {
    "id": {"id"},
    "kategori": {"kategori"},
    "is_alani": {"is alani"},
    "is_adi": {"is adi"},
    "aciklama": {"aciklama"},
    "talep_eden": {"talep eden"},
    "sorumlu": {"sorumlu"},
    "stajyer_iup": {"stajyer iup", "stajyer", "iup"},
    "baslama_tarihi": {"baslama tarihi"},
    "bitis_tarihi": {"bitis tarihi"},
    "sure": {"sure", "sure gun", "sure gunu"},
    "etkilenen_kullanicilar": {"etkilenen kullanicilar"},
    "oncelik": {"oncelik"},
    "statu": {"statu", "durum"},
    "notlar_link": {"notlar link", "not link", "notlar"},
}

TEXT_FIELDS = {
    "kategori",
    "is_alani",
    "is_adi",
    "aciklama",
    "talep_eden",
    "sorumlu",
    "stajyer_iup",
    "etkilenen_kullanicilar",
    "oncelik",
    "statu",
    "notlar_link",
}

PRIORITY_COLORS = {
    Priority.DUSUK.value: ("C6EFCE", "006100"),
    Priority.ORTA.value: ("FFF2CC", "7F6000"),
    Priority.YUKSEK.value: ("FCE4D6", "C65911"),
    Priority.KRITIK.value: ("F4CCCC", "9C0006"),
}


@dataclass(frozen=True)
class WorkbookLayout:
    worksheet: Worksheet
    header_row: int
    columns: dict[str, int]


@dataclass(frozen=True)
class WorkbookInspection:
    sheet_names: list[str]
    selected_sheet: str
    header_row: int
    headers: dict[str, str]
    merged_ranges: list[str]
    formula_cells: list[str]
    table_ranges: list[str]
    max_row: int
    max_column: int


def normalize_header(value: object) -> str:
    text = str(value or "").strip().translate(
        str.maketrans({"ı": "i", "İ": "i", "ş": "s", "Ş": "s", "ğ": "g", "Ğ": "g"})
    )
    text = unicodedata.normalize("NFKD", text)
    text = "".join(char for char in text if not unicodedata.combining(char))
    text = re.sub(r"[^a-zA-Z0-9]+", " ", text.casefold())
    return " ".join(text.split())


def _canonical_choice(value: object, choices: list[str]) -> str | None:
    if value is None:
        return None
    normalized = normalize_header(value)
    for choice in choices:
        if normalize_header(choice) == normalized:
            return choice
    return str(value).strip() or None


class ExcelService:
    def __init__(
        self,
        excel_path: Path,
        backup_dir: Path,
        lock_timeout: float = 10.0,
        options_fallback_path: Path | None = None,
        selectable_responsibles: list[str] | None = None,
        selectable_participants: list[str] | None = None,
    ) -> None:
        self.excel_path = Path(excel_path)
        self.backup_dir = Path(backup_dir)
        self.lock_timeout = lock_timeout
        self.options_fallback_path = (
            Path(options_fallback_path) if options_fallback_path else None
        )
        self.selectable_responsibles = list(selectable_responsibles or [])
        self.selectable_participants = list(selectable_participants or [])
        self.lock = FileLock(str(self.excel_path) + ".lock", timeout=lock_timeout)

    def initialize_from_template(self, template_path: Path) -> None:
        """Oturum için başlık/biçimleri koruyan, verileri boş bir Excel üretir."""
        if self.excel_path.is_file():
            return
        template_path = Path(template_path)
        if not template_path.is_file():
            raise ExcelFileNotFoundError(f"Excel şablonu bulunamadı: {template_path}")

        self.excel_path.parent.mkdir(parents=True, exist_ok=True)
        initialization_lock = FileLock(
            str(self.excel_path) + ".init.lock", timeout=self.lock_timeout
        )
        try:
            with initialization_lock:
                if self.excel_path.is_file():
                    return
                workbook = load_workbook(template_path, data_only=False, keep_links=True)
                temp_path: Path | None = None
                try:
                    layout = self.detect_layout(workbook)
                    worksheet = layout.worksheet
                    for row_number in range(layout.header_row + 1, worksheet.max_row + 1):
                        for column in layout.columns.values():
                            cell = worksheet.cell(row_number, column)
                            if isinstance(cell, MergedCell):
                                continue
                            cell.value = None
                            cell.hyperlink = None
                            cell.comment = None

                    for name in worksheet.tables:
                        table = worksheet.tables[name]
                        min_col, min_row, max_col, _ = range_boundaries(table.ref)
                        if min_row == layout.header_row:
                            table.ref = (
                                f"{get_column_letter(min_col)}{min_row}:"
                                f"{get_column_letter(max_col)}{layout.header_row + 1}"
                            )

                    descriptor, raw_temp_path = tempfile.mkstemp(
                        prefix=f".{self.excel_path.stem}_init_",
                        suffix=self.excel_path.suffix,
                        dir=self.excel_path.parent,
                    )
                    os.close(descriptor)
                    temp_path = Path(raw_temp_path)
                    workbook.save(temp_path)
                    workbook.close()
                    shutil.copymode(template_path, temp_path)
                    os.replace(temp_path, self.excel_path)
                    temp_path = None
                finally:
                    workbook.close()
                    if temp_path and temp_path.exists():
                        temp_path.unlink(missing_ok=True)
        except Timeout as exc:
            raise ExcelFileLockedError(
                "Oturuma özel Excel dosyası şu anda hazırlanıyor."
            ) from exc
        except PermissionError as exc:
            raise ExcelPermissionError(
                "Oturuma özel Excel dosyası oluşturmak için yazma izni yok."
            ) from exc
        except OSError as exc:
            raise ExcelServiceError(
                "Oturuma özel Excel dosyası oluşturulamadı."
            ) from exc

    def _ensure_file_exists(self) -> None:
        if not self.excel_path.is_file():
            raise ExcelFileNotFoundError(
                f"Excel dosyası bulunamadı: {self.excel_path}"
            )

    def _load_workbook(self):
        self._ensure_file_exists()
        try:
            return load_workbook(self.excel_path, data_only=False, keep_links=True)
        except PermissionError as exc:
            raise ExcelPermissionError(
                "Excel dosyası okunamıyor. Dosya açık olabilir veya okuma izni yok."
            ) from exc
        except OSError as exc:
            raise ExcelServiceError("Excel dosyası güvenli biçimde açılamadı.") from exc

    @staticmethod
    def _match_row(worksheet: Worksheet, row_number: int) -> dict[str, int]:
        reverse_aliases = {
            alias: field
            for field, aliases in HEADER_ALIASES.items()
            for alias in aliases
        }
        matched: dict[str, int] = {}
        for cell in worksheet[row_number]:
            field = reverse_aliases.get(normalize_header(cell.value))
            if field and field not in matched:
                matched[field] = cell.column
        return matched

    @classmethod
    def detect_layout(cls, workbook) -> WorkbookLayout:
        best_match: tuple[Worksheet, int, dict[str, int]] | None = None
        for worksheet in workbook.worksheets:
            scan_limit = min(max(worksheet.max_row, 1), 25)
            for row_number in range(1, scan_limit + 1):
                matched = cls._match_row(worksheet, row_number)
                if best_match is None or len(matched) > len(best_match[2]):
                    best_match = (worksheet, row_number, matched)
                if set(matched) == set(FIELD_ORDER):
                    return WorkbookLayout(worksheet, row_number, matched)

        found = set(best_match[2]) if best_match else set()
        missing = [field for field in FIELD_ORDER if field not in found]
        raise ExcelColumnsMismatchError(
            "Excel sütunları beklenen yapıyla eşleşmedi. Eksik alanlar: "
            + ", ".join(missing)
        )

    def inspect_workbook(self) -> WorkbookInspection:
        workbook = self._load_workbook()
        try:
            layout = self.detect_layout(workbook)
            worksheet = layout.worksheet
            formulas = [
                cell.coordinate
                for row in worksheet.iter_rows()
                for cell in row
                if cell.data_type == "f"
            ]
            return WorkbookInspection(
                sheet_names=workbook.sheetnames,
                selected_sheet=worksheet.title,
                header_row=layout.header_row,
                headers={
                    field: str(worksheet.cell(layout.header_row, column).value)
                    for field, column in layout.columns.items()
                },
                merged_ranges=[str(item) for item in worksheet.merged_cells.ranges],
                formula_cells=formulas,
                table_ranges=[worksheet.tables[name].ref for name in worksheet.tables],
                max_row=worksheet.max_row,
                max_column=worksheet.max_column,
            )
        finally:
            workbook.close()

    @staticmethod
    def find_first_empty_row(layout: WorkbookLayout) -> int:
        worksheet = layout.worksheet
        row_number = layout.header_row + 1
        while row_number <= worksheet.max_row:
            values = [worksheet.cell(row_number, column).value for column in layout.columns.values()]
            if all(value is None or (isinstance(value, str) and not value.strip()) for value in values):
                return row_number
            row_number += 1
        return max(worksheet.max_row + 1, layout.header_row + 1)

    @staticmethod
    def find_next_id(layout: WorkbookLayout) -> int:
        worksheet = layout.worksheet
        column = layout.columns["id"]
        maximum = 0
        for row_number in range(layout.header_row + 1, worksheet.max_row + 1):
            value = worksheet.cell(row_number, column).value
            if isinstance(value, bool):
                continue
            try:
                numeric = float(value)
            except (TypeError, ValueError):
                continue
            if numeric.is_integer():
                maximum = max(maximum, int(numeric))
        return maximum + 1

    @staticmethod
    def _previous_data_row(layout: WorkbookLayout, target_row: int) -> int | None:
        worksheet = layout.worksheet
        for row_number in range(target_row - 1, layout.header_row, -1):
            if any(worksheet.cell(row_number, col).value is not None for col in layout.columns.values()):
                return row_number
        return None

    @classmethod
    def _copy_row_style(cls, layout: WorkbookLayout, source_row: int, target_row: int) -> None:
        worksheet = layout.worksheet
        for column in layout.columns.values():
            source = worksheet.cell(source_row, column)
            target = worksheet.cell(target_row, column)
            if source.has_style:
                target._style = copy(source._style)
            if source.alignment:
                target.alignment = copy(source.alignment)
            if source.protection:
                target.protection = copy(source.protection)
        if source_row in worksheet.row_dimensions:
            worksheet.row_dimensions[target_row].height = worksheet.row_dimensions[source_row].height

    @staticmethod
    def _extend_tables(layout: WorkbookLayout, target_row: int) -> None:
        worksheet = layout.worksheet
        mapped_columns = set(layout.columns.values())
        for name in worksheet.tables:
            table = worksheet.tables[name]
            min_col, min_row, max_col, max_row = range_boundaries(table.ref)
            table_columns = set(range(min_col, max_col + 1))
            if min_row == layout.header_row and mapped_columns.issubset(table_columns):
                table.ref = (
                    f"{get_column_letter(min_col)}{min_row}:"
                    f"{get_column_letter(max_col)}{max(max_row, target_row)}"
                )

    def _create_backup(self) -> Path:
        try:
            self.backup_dir.mkdir(parents=True, exist_ok=True)
            timestamp = datetime.now().strftime("%Y-%m-%d_%H%M%S_%f")
            backup_path = self.backup_dir / f"{self.excel_path.stem}_{timestamp}{self.excel_path.suffix}"
            shutil.copy2(self.excel_path, backup_path)
            return backup_path
        except PermissionError as exc:
            raise ExcelPermissionError("Excel yedeği oluşturmak için yazma izni yok.") from exc
        except OSError as exc:
            raise ExcelServiceError("Kaydetme öncesi Excel yedeği oluşturulamadı.") from exc

    @staticmethod
    def _record_values(record: SaveRecord, record_id: int, duration: int | None) -> dict[str, Any]:
        return {
            "id": record_id,
            "kategori": record.kategori,
            "is_alani": record.is_alani,
            "is_adi": record.is_adi,
            "aciklama": record.aciklama,
            "talep_eden": record.talep_eden,
            "sorumlu": record.sorumlu,
            "stajyer_iup": record.stajyer_iup,
            "baslama_tarihi": record.baslama_tarihi,
            "bitis_tarihi": record.bitis_tarihi,
            "sure": duration,
            "etkilenen_kullanicilar": record.etkilenen_kullanicilar,
            "oncelik": record.oncelik.value,
            "statu": record.statu.value,
            "notlar_link": record.notlar_link,
        }

    @staticmethod
    def _apply_priority_style(
        layout: WorkbookLayout, row_number: int, priority: Priority
    ) -> None:
        fill_color, font_color = PRIORITY_COLORS[priority.value]
        cell = layout.worksheet.cell(row_number, layout.columns["oncelik"])
        cell.fill = PatternFill(fill_type="solid", fgColor=fill_color)
        font = copy(cell.font)
        font.color = font_color
        font.bold = True
        cell.font = font

    def save_record(self, record: SaveRecord) -> SaveResponse:
        try:
            with self.lock:
                workbook = self._load_workbook()
                temp_path: Path | None = None
                try:
                    layout = self.detect_layout(workbook)
                    record_id = self.find_next_id(layout)
                    target_row = self.find_first_empty_row(layout)
                    start, end = apply_date_defaults(
                        record.baslama_tarihi,
                        record.bitis_tarihi,
                        record.statu,
                    )
                    validated_record = record.model_copy(
                        update={"baslama_tarihi": start, "bitis_tarihi": end}
                    )
                    duration = calculate_duration(start, end)

                    self._create_backup()
                    source_row = self._previous_data_row(layout, target_row)
                    if source_row is not None:
                        self._copy_row_style(layout, source_row, target_row)

                    for field, value in self._record_values(
                        validated_record, record_id, duration
                    ).items():
                        if field in TEXT_FIELDS and isinstance(value, str):
                            value = sanitize_excel_text(value)
                        layout.worksheet.cell(target_row, layout.columns[field]).value = value

                    self._apply_priority_style(layout, target_row, validated_record.oncelik)

                    for field in ("baslama_tarihi", "bitis_tarihi"):
                        cell = layout.worksheet.cell(target_row, layout.columns[field])
                        if cell.value is not None and cell.number_format == "General":
                            cell.number_format = "dd.mm.yyyy"

                    self._extend_tables(layout, target_row)

                    descriptor, raw_temp_path = tempfile.mkstemp(
                        prefix=f".{self.excel_path.stem}_",
                        suffix=self.excel_path.suffix,
                        dir=self.excel_path.parent,
                    )
                    os.close(descriptor)
                    temp_path = Path(raw_temp_path)
                    workbook.save(temp_path)
                    workbook.close()

                    # Atomik değiştirme sonrasında dosya izinlerinin değişmemesini sağlar.
                    shutil.copymode(self.excel_path, temp_path)

                    verification = load_workbook(temp_path, read_only=True, data_only=False)
                    try:
                        verified_layout = self.detect_layout(verification)
                        saved_id = verified_layout.worksheet.cell(
                            target_row, verified_layout.columns["id"]
                        ).value
                        if saved_id != record_id:
                            raise ExcelServiceError("Geçici Excel dosyası doğrulanamadı.")
                    finally:
                        verification.close()

                    os.replace(temp_path, self.excel_path)
                    temp_path = None
                    return SaveResponse(record_id=record_id, excel_row=target_row)
                except PermissionError as exc:
                    raise ExcelPermissionError(
                        "Excel dosyasına yazılamadı. Dosyayı Excel'de kapatıp yeniden deneyin."
                    ) from exc
                finally:
                    workbook.close()
                    if temp_path and temp_path.exists():
                        temp_path.unlink(missing_ok=True)
        except Timeout as exc:
            raise ExcelFileLockedError(
                "Excel dosyası şu anda başka bir kayıt işlemi tarafından kullanılıyor."
            ) from exc

    @staticmethod
    def find_record_row(layout: WorkbookLayout, record_id: int) -> int | None:
        worksheet = layout.worksheet
        id_column = layout.columns["id"]
        for row_number in range(layout.header_row + 1, worksheet.max_row + 1):
            value = worksheet.cell(row_number, id_column).value
            if isinstance(value, bool):
                continue
            try:
                numeric = float(value)
            except (TypeError, ValueError):
                continue
            if numeric.is_integer() and int(numeric) == record_id:
                return row_number
        return None

    def update_record(self, record_id: int, record: SaveRecord) -> SaveResponse:
        """Mevcut satırı ID'yi değiştirmeden doğrular ve günceller."""
        try:
            with self.lock:
                workbook = self._load_workbook()
                temp_path: Path | None = None
                try:
                    layout = self.detect_layout(workbook)
                    target_row = self.find_record_row(layout, record_id)
                    if target_row is None:
                        raise ExcelServiceError(
                            f"Güncellenecek kayıt bulunamadı. Kayıt ID: {record_id}"
                        )

                    start, end = apply_date_defaults(
                        record.baslama_tarihi,
                        record.bitis_tarihi,
                        record.statu,
                    )
                    validated_record = record.model_copy(
                        update={"baslama_tarihi": start, "bitis_tarihi": end}
                    )
                    duration = calculate_duration(start, end)
                    self._create_backup()

                    values = self._record_values(
                        validated_record, record_id, duration
                    )
                    for field, value in values.items():
                        if field == "id":
                            continue
                        if field in TEXT_FIELDS and isinstance(value, str):
                            value = sanitize_excel_text(value)
                        layout.worksheet.cell(
                            target_row, layout.columns[field]
                        ).value = value

                    self._apply_priority_style(layout, target_row, validated_record.oncelik)

                    for field in ("baslama_tarihi", "bitis_tarihi"):
                        cell = layout.worksheet.cell(target_row, layout.columns[field])
                        if cell.value is not None and cell.number_format == "General":
                            cell.number_format = "dd.mm.yyyy"

                    descriptor, raw_temp_path = tempfile.mkstemp(
                        prefix=f".{self.excel_path.stem}_update_",
                        suffix=self.excel_path.suffix,
                        dir=self.excel_path.parent,
                    )
                    os.close(descriptor)
                    temp_path = Path(raw_temp_path)
                    workbook.save(temp_path)
                    workbook.close()
                    shutil.copymode(self.excel_path, temp_path)

                    verification = load_workbook(
                        temp_path, read_only=True, data_only=False
                    )
                    try:
                        verified_layout = self.detect_layout(verification)
                        saved_id = verified_layout.worksheet.cell(
                            target_row, verified_layout.columns["id"]
                        ).value
                        if saved_id != record_id:
                            raise ExcelServiceError(
                                "Güncellenen geçici Excel dosyası doğrulanamadı."
                            )
                    finally:
                        verification.close()

                    os.replace(temp_path, self.excel_path)
                    temp_path = None
                    return SaveResponse(
                        message="Rapor başarıyla güncellendi.",
                        record_id=record_id,
                        excel_row=target_row,
                    )
                except PermissionError as exc:
                    raise ExcelPermissionError(
                        "Excel dosyası güncellenemedi. Dosyayı kapatıp yeniden deneyin."
                    ) from exc
                finally:
                    workbook.close()
                    if temp_path and temp_path.exists():
                        temp_path.unlink(missing_ok=True)
        except Timeout as exc:
            raise ExcelFileLockedError(
                "Excel dosyası şu anda başka bir işlem tarafından kullanılıyor."
            ) from exc

    def delete_record(self, record_id: int) -> SaveResponse:
        """Kaydı yedek aldıktan sonra hücre biçimlerini koruyarak temizler."""
        try:
            with self.lock:
                workbook = self._load_workbook()
                temp_path: Path | None = None
                try:
                    layout = self.detect_layout(workbook)
                    target_row = self.find_record_row(layout, record_id)
                    if target_row is None:
                        raise ExcelServiceError(
                            f"Silinecek kayıt bulunamadı. Kayıt ID: {record_id}"
                        )

                    self._create_backup()
                    for column in layout.columns.values():
                        cell = layout.worksheet.cell(target_row, column)
                        if isinstance(cell, MergedCell):
                            continue
                        cell.value = None
                        cell.hyperlink = None
                        cell.comment = None

                    descriptor, raw_temp_path = tempfile.mkstemp(
                        prefix=f".{self.excel_path.stem}_delete_",
                        suffix=self.excel_path.suffix,
                        dir=self.excel_path.parent,
                    )
                    os.close(descriptor)
                    temp_path = Path(raw_temp_path)
                    workbook.save(temp_path)
                    workbook.close()
                    shutil.copymode(self.excel_path, temp_path)

                    verification = load_workbook(
                        temp_path, read_only=True, data_only=False
                    )
                    try:
                        verified_layout = self.detect_layout(verification)
                        remaining_id = verified_layout.worksheet.cell(
                            target_row, verified_layout.columns["id"]
                        ).value
                        if remaining_id is not None:
                            raise ExcelServiceError(
                                "Silme işlemi geçici Excel dosyasında doğrulanamadı."
                            )
                    finally:
                        verification.close()

                    os.replace(temp_path, self.excel_path)
                    temp_path = None
                    return SaveResponse(
                        message="Rapor başarıyla silindi.",
                        record_id=record_id,
                        excel_row=target_row,
                    )
                except PermissionError as exc:
                    raise ExcelPermissionError(
                        "Excel kaydı silinemedi. Dosyayı kapatıp yeniden deneyin."
                    ) from exc
                finally:
                    workbook.close()
                    if temp_path and temp_path.exists():
                        temp_path.unlink(missing_ok=True)
        except Timeout as exc:
            raise ExcelFileLockedError(
                "Excel dosyası şu anda başka bir işlem tarafından kullanılıyor."
            ) from exc

    def get_options(self) -> OptionsResponse:
        try:
            with self.lock:
                workbook = self._load_workbook()
                try:
                    layout = self.detect_layout(workbook)
                    worksheet = layout.worksheet
                    option_fields = {
                        "kategoriler": "kategori",
                        "is_alanlari": "is_alani",
                        "sorumlular": "sorumlu",
                        "talep_edenler": "talep_eden",
                        "katilanlar": "stajyer_iup",
                        "etkilenen_kullanicilar": "etkilenen_kullanicilar",
                    }
                    result: dict[str, list[str]] = {}
                    for response_name, field in option_fields.items():
                        column = layout.columns[field]
                        values = {
                            canonicalize_person_name(
                                str(worksheet.cell(row, column).value).strip()
                            )
                            if field in {"sorumlu", "stajyer_iup"}
                            else str(worksheet.cell(row, column).value).strip()
                            for row in range(layout.header_row + 1, worksheet.max_row + 1)
                            if worksheet.cell(row, column).value not in (None, "")
                        }
                        result[response_name] = sorted(values, key=str.casefold)[:200]
                    if self.selectable_responsibles:
                        result["sorumlular"] = self.selectable_responsibles.copy()
                    if self.selectable_participants:
                        result["katilanlar"] = self.selectable_participants.copy()
                    result["oncelikler"] = [item.value for item in Priority]
                    result["statuler"] = [item.value for item in Status]
                    local_options = OptionsResponse(**result)
                finally:
                    workbook.close()
        except Timeout as exc:
            raise ExcelFileLockedError("Excel seçenekleri şu anda okunamıyor.") from exc

        fallback_path = self.options_fallback_path
        if not fallback_path or fallback_path == self.excel_path or not fallback_path.is_file():
            return local_options

        fallback = ExcelService(
            fallback_path,
            self.backup_dir,
            lock_timeout=self.lock_timeout,
            selectable_responsibles=self.selectable_responsibles,
            selectable_participants=self.selectable_participants,
        ).get_options()
        merged: dict[str, list[str]] = {}
        for field in (
            "kategoriler",
            "is_alanlari",
            "sorumlular",
            "talep_edenler",
            "katilanlar",
            "etkilenen_kullanicilar",
        ):
            if field == "sorumlular" and self.selectable_responsibles:
                merged[field] = self.selectable_responsibles.copy()
            elif field == "katilanlar" and self.selectable_participants:
                merged[field] = self.selectable_participants.copy()
            else:
                merged[field] = sorted(
                    set(getattr(local_options, field)) | set(getattr(fallback, field)),
                    key=str.casefold,
                )[:200]
        merged["oncelikler"] = [item.value for item in Priority]
        merged["statuler"] = [item.value for item in Status]
        return OptionsResponse(**merged)

    def prompt_options(self) -> tuple[list[str], list[str]]:
        options = self.get_options()
        return options.kategoriler[:100], options.is_alanlari[:100]

    @staticmethod
    def _display_cell_value(value: object) -> str | int | float | None:
        if value is None:
            return None
        if isinstance(value, datetime):
            return value.strftime("%d.%m.%Y")
        if isinstance(value, date):
            return value.strftime("%d.%m.%Y")
        if isinstance(value, bool):
            return str(value)
        if isinstance(value, (str, int, float)):
            return value
        return str(value)

    def get_live_excel(self) -> LiveExcelResponse:
        try:
            with self.lock:
                workbook = self._load_workbook()
                try:
                    layout = self.detect_layout(workbook)
                    worksheet = layout.worksheet
                    ordered_fields = sorted(
                        layout.columns.items(), key=lambda item: item[1]
                    )
                    headers = [
                        str(worksheet.cell(layout.header_row, column).value)
                        for _, column in ordered_fields
                    ]
                    rows: list[list[str | int | float | None]] = []
                    for row_number in range(
                        layout.header_row + 1, worksheet.max_row + 1
                    ):
                        row = []
                        for field, column in ordered_fields:
                            value = worksheet.cell(row_number, column).value
                            if field in {"sorumlu", "stajyer_iup"} and isinstance(value, str):
                                value = canonicalize_person_name(value)
                            row.append(self._display_cell_value(value))
                        if any(value not in (None, "") for value in row):
                            rows.append(row)
                    return LiveExcelResponse(headers=headers, rows=rows)
                finally:
                    workbook.close()
        except Timeout as exc:
            raise ExcelFileLockedError(
                "Güncel Excel görünümü şu anda hazırlanıyor."
            ) from exc

    def create_download_snapshot(self) -> Path:
        """Ana dosyaya dokunmadan, tutarlı bir indirme kopyası oluşturur."""
        try:
            with self.lock:
                self._ensure_file_exists()
                temporary_dir = Path(tempfile.mkdtemp(prefix="gun-sonu-indir_"))
                snapshot = temporary_dir / self.excel_path.name
                try:
                    shutil.copy2(self.excel_path, snapshot)
                except Exception:
                    temporary_dir.rmdir()
                    raise
                return snapshot
        except Timeout as exc:
            raise ExcelFileLockedError(
                "Excel dosyası şu anda hazırlanıyor. Lütfen indirmeyi yeniden deneyin."
            ) from exc
        except PermissionError as exc:
            raise ExcelPermissionError("Excel dosyası indirme için okunamadı.") from exc
        except OSError as exc:
            raise ExcelServiceError("Excel indirme kopyası oluşturulamadı.") from exc

    @staticmethod
    def remove_download_snapshot(snapshot: Path) -> None:
        snapshot.unlink(missing_ok=True)
        try:
            snapshot.parent.rmdir()
        except OSError:
            pass
