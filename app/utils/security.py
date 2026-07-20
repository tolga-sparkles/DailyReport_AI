from __future__ import annotations


FORMULA_PREFIXES = ("=", "+", "-", "@")


def sanitize_excel_text(value: str | None) -> str | None:
    """Excel'in kullanıcı metnini formül olarak çalıştırmasını engeller."""
    if value is None:
        return None
    if value.startswith(FORMULA_PREFIXES):
        return "'" + value
    return value
