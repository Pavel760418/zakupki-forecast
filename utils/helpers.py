"""Вспомогательные функции без зависимости от бизнес-логики."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path

from config.settings import OUTPUT_DIR


def ensure_output_dir() -> Path:
    """Создаёт каталог output при необходимости."""
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    return OUTPUT_DIR


def timestamp_filename(prefix: str, ext: str = "xlsx") -> str:
    """Имя файла с меткой времени."""
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return f"{prefix}_{stamp}.{ext}"


def safe_str(value, default: str = "") -> str:
    """
    Безопасное преобразование в строку без потери пробелов и спецсимволов.
    Не обрезает длинные наименования.
    """
    if value is None:
        return default
    try:
        import pandas as pd

        if pd.isna(value):
            return default
    except Exception:
        pass
    text = str(value)
    # Убираем только управляющие символы, не трогая пробелы и кириллицу
    return "".join(ch for ch in text if ch == "\t" or (ord(ch) >= 32) or ch in "\n\r")


def parse_plain_number(value, default: float = 0.0) -> float:
    """
    Разбор числа из выгрузки 1С/Excel.

    Суммы без копеек вида «7 200» или «7,200» читаются как 7200, а не как 7.2.
    «7,20» / «13.5» / «467,741.589» / «4 614 345,01» тоже разбираются верно.
    """
    if value is None:
        return default
    if isinstance(value, bool):
        return default
    if isinstance(value, (int, float)):
        try:
            import math

            if isinstance(value, float) and (math.isnan(value) or math.isinf(value)):
                return default
        except Exception:
            pass
        return float(value)
    try:
        import pandas as pd

        if pd.isna(value):
            return default
        if not isinstance(value, str) and hasattr(value, "item"):
            try:
                return parse_plain_number(value.item(), default)
            except Exception:
                pass
    except Exception:
        pass

    text = str(value).strip()
    if not text or text in {"-", "—", "–", "None", "nan", "#NULL!"}:
        return default
    text = (
        text.replace("\xa0", " ")
        .replace("\u202f", " ")
        .replace("\u2009", " ")
        .replace("'", "")
        .replace("`", "")
    )
    # Убираем пробелы-разряды: «7 200» → «7200», «4 614 345,01» → «4614345,01»
    compact = text.replace(" ", "")
    if "," in compact and "." in compact:
        if compact.rfind(".") > compact.rfind(","):
            compact = compact.replace(",", "")  # 467,741.589
        else:
            compact = compact.replace(".", "").replace(",", ".")  # 467.741,589
    elif "," in compact:
        parts = compact.split(",")
        int_part = parts[0].lstrip("+-")
        if (
            len(parts) >= 2
            and int_part.isdigit()
            and all(len(p) == 3 and p.isdigit() for p in parts[1:])
        ):
            compact = compact.replace(",", "")  # 7,200 / 9,327,007
        else:
            compact = compact.replace(",", ".")  # 7,20
    elif compact.count(".") > 1:
        parts = compact.split(".")
        int_part = parts[0].lstrip("+-")
        if int_part.isdigit() and all(len(p) == 3 and p.isdigit() for p in parts[1:]):
            compact = compact.replace(".", "")  # 9.327.007
    try:
        return float(compact)
    except (TypeError, ValueError):
        return default


def safe_float(value, default: float = 0.0) -> float:
    """Безопасное преобразование в float (см. parse_plain_number)."""
    return parse_plain_number(value, default)


def normalize_text(value) -> str:
    """Нормализация ключа сопоставления (артикул) без искажения отображаемого имени."""
    text = safe_str(value).strip()
    return text.casefold()
