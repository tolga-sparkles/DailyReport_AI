from __future__ import annotations

from datetime import date

from app.models import Status


def apply_date_defaults(
    start_date: date | None,
    end_date: date | None,
    status: Status,
    today: date | None = None,
) -> tuple[date, date | None]:
    current = today or date.today()
    start = start_date or current
    end = end_date
    open_statuses = {
        Status.PLANLANDI,
        Status.DEVAM_EDIYOR,
        Status.BEKLEMEDE,
    }
    if status in open_statuses:
        end = None
    elif status == Status.TAMAMLANDI and end is None:
        end = current
    return start, end


def calculate_duration(start_date: date | None, end_date: date | None) -> int | None:
    if start_date is None or end_date is None:
        return None
    difference = (end_date - start_date).days
    if difference < 0:
        raise ValueError("Bitiş tarihi başlama tarihinden önce olamaz.")
    return max(1, difference)
