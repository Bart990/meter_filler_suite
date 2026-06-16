import os
import re
import subprocess
import sys
from datetime import datetime
from pathlib import Path
from typing import Any, Iterable, List, Optional

from .models import RangeSpec


_RANGE_RE = re.compile(r"^([A-Za-z]+)(\d+):([A-Za-z]+)(\d+)$")
_YEAR_RE = re.compile(r"\b(20\d{2})\b")
_SUFFIX_RE = re.compile(r"^(.*?)-(\d{1,4})$")
_PLAIN_NUMBER_RE = re.compile(r"^\d+(?:\.0+)?$")

RUSSIAN_MONTHS = {
    1: "январь",
    2: "февраль",
    3: "март",
    4: "апрель",
    5: "май",
    6: "июнь",
    7: "июль",
    8: "август",
    9: "сентябрь",
    10: "октябрь",
    11: "ноябрь",
    12: "декабрь",
}

MONTH_NAME_TO_NUMBER = dict((name, number) for number, name in RUSSIAN_MONTHS.items())


def parse_range(range_text: str) -> RangeSpec:
    if not range_text:
        raise ValueError("Пустой диапазон")
    match = _RANGE_RE.match(range_text.strip())
    if not match:
        raise ValueError("Некорректный диапазон: {0}".format(range_text))

    left_col, left_row, right_col, right_row = match.groups()
    left_col = left_col.upper()
    right_col = right_col.upper()
    if left_col != right_col:
        raise ValueError("Диапазон должен быть в одной колонке: {0}".format(range_text))

    start_row = int(left_row)
    end_row = int(right_row)
    if end_row < start_row:
        raise ValueError("Конец диапазона выше начала: {0}".format(range_text))

    return RangeSpec(column=left_col, start_row=start_row, end_row=end_row)


def range_lengths_match(ranges: Iterable[Optional[RangeSpec]]) -> bool:
    lengths = [item.length for item in ranges if item is not None]
    return len(set(lengths)) <= 1


def normalize_cell_value(value: Any) -> Any:
    if isinstance(value, str):
        text = value.strip()
        return text if text else None
    return value


def is_excel_error(value: Any) -> bool:
    if not isinstance(value, str):
        return False
    text = value.strip().upper()
    return text in ("#N/A", "#NAME?", "#VALUE!", "#DIV/0!", "#REF!", "#NUM!", "#NULL!")


def _strip_numeric_suffix(text: str) -> str:
    match = _SUFFIX_RE.match(text)
    if not match:
        return text
    left_part, right_part = match.groups()
    if any(ch.isdigit() for ch in left_part):
        return left_part
    return text


def normalize_meter_for_match(value: Any) -> Optional[str]:
    value = normalize_cell_value(value)
    if value is None:
        return None

    if isinstance(value, float) and value.is_integer():
        text = str(int(value))
    elif isinstance(value, int):
        text = str(value)
    else:
        text = str(value).strip()

    text = text.replace("\xa0", "")
    text = text.replace(" ", "")
    text = text.replace("–", "-").replace("—", "-")
    if text.startswith("'"):
        text = text[1:]

    text = _strip_numeric_suffix(text)

    if _PLAIN_NUMBER_RE.match(text):
        text = str(int(float(text)))

    if text.isdigit():
        text = text.lstrip("0") or "0"

    return text.upper() if text else None


def normalize_meter_for_display(value: Any) -> Optional[str]:
    return normalize_meter_for_match(value)


def normalize_duplicate_key(value: Any) -> Optional[str]:
    return normalize_meter_for_match(value)


def coerce_number(value: Any) -> Optional[float]:
    value = normalize_cell_value(value)
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(" ", "").replace(",", ".")
    if text == "":
        return None
    try:
        return float(text)
    except Exception:
        return None


def sum_tariffs(values) -> Optional[Any]:
    numbers = []
    for item in values:
        parsed = coerce_number(item)
        if parsed is not None:
            numbers.append(parsed)
    if not numbers:
        return None
    total = sum(numbers)
    if float(total).is_integer():
        return int(total)
    return round(total, 6)


def normalize_tariff_label(value: Any) -> str:
    value = normalize_cell_value(value)
    if value is None:
        return ""
    text = str(value).strip().lower().replace("ё", "е")
    return re.sub(r"\s+", "", text)


def timestamp_text() -> str:
    return datetime.now().strftime("%d.%m.%Y %H:%M:%S")


def get_runtime_base_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def ensure_directory(path: Path) -> None:
    if not path.exists():
        path.mkdir(parents=True)


def make_report_path(output_path: str) -> str:
    if output_path.lower().endswith(".xlsx"):
        return output_path[:-5] + "_отчет.txt"
    return output_path + "_отчет.txt"


def open_path(path: str) -> None:
    if not path:
        return
    if sys.platform.startswith("win"):
        os.startfile(path)  # type: ignore[attr-defined]
        return
    if sys.platform == "darwin":
        subprocess.Popen(["open", path])
        return
    subprocess.Popen(["xdg-open", path])


def parse_dropped_files(widget, data: str) -> List[str]:
    try:
        parts = widget.tk.splitlist(data)
        return [item for item in parts if item]
    except Exception:
        return [data.strip()] if data else []


def _extract_month_year_from_path(path: str):
    if not path:
        return None

    stem = Path(path).stem.lower().replace("ё", "е")
    month_number = None
    month_position = None
    for month_name, number in MONTH_NAME_TO_NUMBER.items():
        if month_name in stem:
            position = stem.index(month_name)
            if month_position is None or position < month_position:
                month_number = number
                month_position = position

    if month_number is None:
        return None

    year_match = _YEAR_RE.search(stem)
    if not year_match:
        return None

    return month_number, int(year_match.group(1))


def detect_reporting_period(source_paths, now=None):
    detected = []
    for path in source_paths:
        item = _extract_month_year_from_path(path)
        if item is not None:
            detected.append(item)

    if detected:
        first = detected[0]
        if all(item == first for item in detected):
            return first
        return first

    current_dt = now or datetime.now()
    return current_dt.month, current_dt.year


def make_collected_output_filename(source_paths=None, now=None) -> str:
    month_number, year_value = detect_reporting_period(source_paths or [], now=now)
    return "Общие показания - {0} {1}.xlsx".format(RUSSIAN_MONTHS[month_number], year_value)


def make_filled_template_output_filename(template_path: str, collected_path: str = "", now=None) -> str:
    period_month, period_year = detect_reporting_period([template_path, collected_path], now=now)
    template_name = Path(template_path).stem if template_path else "Шаблон"
    return "{0} - заполнено - {1} {2}.xlsx".format(
        template_name,
        RUSSIAN_MONTHS[period_month],
        period_year,
    )
