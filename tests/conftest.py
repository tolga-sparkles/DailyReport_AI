from __future__ import annotations

from datetime import date
from pathlib import Path

import pytest
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.table import Table, TableStyleInfo

from app.models import Priority, SaveRecord, Status
from app.services.excel_service import ExcelService


HEADERS = [
    "ID",
    "Kategori",
    "İş Alanı",
    "İş Adı",
    "Açıklama",
    "Talep Eden",
    "Sorumlu",
    "Stajyer/İUP",
    "Başlama Tarihi",
    "Bitiş Tarihi",
    "Süre (Gün)",
    "Etkilenen Kullanıcılar",
    "Öncelik",
    "Statü",
    "Notlar / Link",
]


@pytest.fixture
def workbook_path(tmp_path: Path) -> Path:
    path = tmp_path / "rapor.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Günlük Rapor"
    worksheet.merge_cells("A1:O1")
    worksheet["A1"] = "Günlük İş Raporu"
    worksheet.append(HEADERS)
    worksheet.append(
        [
            7,
            "Altyapı",
            "Network",
            "Switch Değişimi",
            "Switch değiştirildi.",
            "Bilgi İşlem",
            "Ali",
            "Can",
            date(2026, 7, 10),
            date(2026, 7, 10),
            1,
            "Tüm Personel",
            "Orta",
            "Tamamlandı",
            None,
        ]
    )
    thin = Side(style="thin", color="223344")
    for cell in worksheet[3]:
        cell.font = Font(name="Calibri", size=11, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="3156D3")
        cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    worksheet["I3"].number_format = "dd.mm.yyyy"
    worksheet["J3"].number_format = "dd.mm.yyyy"
    table = Table(displayName="RaporTablosu", ref="A2:O3")
    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2", showFirstColumn=False, showLastColumn=False,
        showRowStripes=True, showColumnStripes=False
    )
    worksheet.add_table(table)
    workbook.save(path)
    workbook.close()
    return path


@pytest.fixture
def excel_service(workbook_path: Path, tmp_path: Path) -> ExcelService:
    return ExcelService(workbook_path, tmp_path / "backups", lock_timeout=1)


def make_record(**updates) -> SaveRecord:
    values = {
        "kategori": "Altyapı",
        "is_alani": "Network",
        "is_adi": "Omurga Switch Değişimi",
        "aciklama": "Omurga switchi değiştirilerek VLAN ayarları tamamlandı.",
        "talep_eden": "Bilgi İşlem",
        "sorumlu": "Ali",
        "stajyer_iup": "Can",
        "baslama_tarihi": date(2026, 7, 18),
        "bitis_tarihi": date(2026, 7, 18),
        "etkilenen_kullanicilar": "Tüm Personel",
        "oncelik": Priority.ORTA,
        "statu": Status.TAMAMLANDI,
        "notlar_link": None,
    }
    values.update(updates)
    return SaveRecord(**values)
