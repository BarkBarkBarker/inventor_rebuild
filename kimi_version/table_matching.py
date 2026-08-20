# table_matching.py
# -*- coding: utf-8 -*-

"""
Модуль парсинга таблиц изменений, чтения размеров чертежа Inventor
и их сопоставления.

Основные функции:
    process_table(...)
    process_drawing(...)
    match_table_and_drawing(...)
"""

from __future__ import annotations

import csv
import logging
import math
import re
from collections import OrderedDict
from dataclasses import dataclass, field, fields, asdict
from pathlib import Path
from typing import Any, Iterable, Sequence


# ============================================================
# Константы и регулярные выражения
# ============================================================

OLD_COLUMN_NAMES = {
    "old",
    "old value",
    "old_value",
    "было",
    "исходный размер",
    "размер по чертежу",
    "размер по чертежу, мм",
}

NEW_COLUMN_NAMES = {
    "new",
    "new value",
    "new_value",
    "стало",
    "новый размер",
    "целевой размер",
    "измененный размер",
    "измененный размер, мм",
    "факт. размер xсред",
    "факт размер xсред",
    "факт. размер сред",
    "фактический размер",
    "факт размер",
}

VIEW_COLUMN_NAMES = {
    "вид",
    "распол.",
    "расположение",
    "view",
    "разрез",
    "сечение",
}

SERVICE_TOKEN_RE = re.compile(
    r"доработк|изготовлен|паспортизац|материал|отливк|№|номер|замечан|примечан|"
    r"покрыти|лак|краск|клей|неплоскостн|параллельн|перпендикулярн|позиционн|"
    r"соосност|цилиндричн|круглост|плоскостн|биени|профиль|допуск формы",
    re.I,
)

VIEW_LETTER_MAP = {
    "a": "а",
    "b": "б",
    "c": "в",
    "d": "д",
    "e": "е",
    "f": "ф",
    "g": "г",
    "h": "х",
}


# ============================================================
# Структуры данных
# ============================================================

@dataclass
class ValueInfo:
    """Информация об одном значении (номинал, диапазон, тип размера)."""

    text: str = ""
    nominal: float | None = None
    min_value: float | None = None
    max_value: float | None = None

    unit: str = "mm"

    has_range: bool = False
    range_is_artificial: bool = False

    has_tolerance: bool = False
    tolerance_lower: float = 0.0
    tolerance_upper: float = 0.0

    is_diameter: bool = False
    is_radius: bool = False
    is_chamfer: bool = False
    is_angle: bool = False
    is_roughness: bool = False

    quantity: int | None = None

    normalized: str = ""


@dataclass
class TableRow:
    """Одна строка таблицы изменений: было -> стало."""

    row: int
    source_sheet: str = ""

    view_name: str = ""

    old: ValueInfo = field(default_factory=ValueInfo)
    new: ValueInfo = field(default_factory=ValueInfo)

    unit: str = "mm"
    has_explicit_range: bool = False

    raw_old: str = ""
    raw_new: str = ""
    raw_view: str = ""

    parse_status: str = "ok"
    parse_message: str = ""


@dataclass
class DrawingDimension:
    """Один размер, прочитанный с чертежа Inventor."""

    index: int
    sheet: str = ""
    view_name: str = ""

    text: str = ""
    value: float = 0.0
    unit: str = "mm"

    reference_key: str = ""

    tolerance_lower: float = 0.0
    tolerance_upper: float = 0.0

    attached: Any = None

    is_diameter: bool = False
    is_radius: bool = False
    is_chamfer: bool = False
    is_angle: bool = False

    quantity: int | None = None

    normalized: str = ""

    # Номинал, извлеченный из текста (fallback, когда value уже изменено)
    text_nominal: float | None = None

    # Ссылка на COM-объект (не сериализуется)
    dim: Any = field(default=None, repr=False)

    def to_dict(self) -> dict[str, Any]:
        result = {}
        for f in fields(self):
            if f.name == "dim":
                continue
            result[f.name] = getattr(self, f.name)
        return result


@dataclass
class MatchCandidate:
    """Кандидат на сопоставление из чертежа."""

    drawing_index: int
    reference_key: str = ""
    text: str = ""
    view_name: str = ""
    value: float = 0.0
    score: float = 0.0


@dataclass
class MatchResult:
    """Результат сопоставления одной строки таблицы."""

    table_index: int
    excel_row: int

    drawing_index: int | None = None
    status: str = "not_processed"
    message: str = ""

    candidates: list[MatchCandidate] = field(default_factory=list)


@dataclass
class MeasurementTableInfo:
    """Информация о таблице замеров."""
    index: int  # индекс таблицы в файле (0, 1, 2...)
    header_row: int  # строка с заголовком "Данные контрольных замеров..."
    data_start_row: int  # строка с данными (после заголовков столбцов)
    metadata: dict[str, str] = field(default_factory=dict)  # служебная информация
    title: str = ""  # полный заголовок таблицы

# ============================================================
# Вспомогательные текстовые функции
# ============================================================

def _clean_text(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _has_dimension_pattern(value: Any) -> bool:
    """
    Возвращает True, если текст похож на размер, диапазон, диаметр,
    радиус, угол, фаску и т.п.
    """

    s = _clean_text(value)

    if not s:
        return False

    # 3,6 ... 3,65
    if re.search(r"\d+(?:[.,]\d+)?\s*(?:\.\.\.|…)\s*\d+(?:[.,]\d+)?", s):
        return True

    # 4,5±0,5
    if re.search(r"±\s*\d", s):
        return True

    # Ø27,8
    if re.search(r"[ØOОoФ]\s*\d", s):
        return True

    # R1 / R0,5
    if re.match(r"^\s*[RrРр]\s*\d", s):
        return True

    # 45°
    if re.search(r"\d+(?:[.,]\d+)?\s*°", s):
        return True

    # 0,5х45
    if re.search(r"\d+(?:[.,]\d+)?\s*[x×х]\s*45", s):
        return True

    # Просто число: 7 / 3,5
    if re.fullmatch(r"\d+(?:[.,]\d+)?", s.strip()):
        return True

    return False


def _normalize_header(value: Any) -> str:
    s = _clean_text(value).lower().replace("ё", "е")
    s = re.sub(r"\s+", " ", s)
    return s.strip()


def _strip_annotations(value: str) -> str:
    """Убирает служебные пометки, мешающие парсингу номинала."""
    s = value.strip()

    # Текст в скобках
    s = re.sub(r"\s*\([^)]*\)", " ", s)

    # MAX/MIN, по контуру
    s = re.sub(r"\s*\bmax\b", " ", s, flags=re.I)
    s = re.sub(r"\s*\bmin\b", " ", s, flags=re.I)
    s = re.sub(r"\s*по контуру\b", " ", s, flags=re.I)

    # "4 места", "2 мест"
    s = re.sub(r"\s*\bмест(а|ов)?\b", " ", s, flags=re.I)

    return s.strip()


def _is_roughness(value: str) -> bool:
    """Распознает шероховатость: Ra, Rа (кириллица), RA, RА."""
    return bool(re.match(r"^\s*r\s*[aа]\s*\d", value, re.I))


def _is_radius(value: str) -> bool:
    if _is_roughness(value):
        return False
    return bool(re.match(r"^\s*[RrРр]\s*\d", value))


def _is_diameter(value: str) -> bool:
    if "Ø" in value or "ø" in value or "Ф" in value:
        return True
    # O/О/o перед числом, но не часть слова
    return bool(re.search(r"(?<![A-Za-zА-Яа-я0-9.,])[OОo]\s*\d", value))


def _is_chamfer(value: str) -> bool:
    return bool(re.search(r"\d+(?:[.,]\d+)?\s*[x×х]\s*45", value, re.I))


def _is_angle(value: str) -> bool:
    return bool(re.search(r"°|deg|град|rad|´|′|\d\s*'", value, re.I))


def _is_service_text(value: Any) -> bool:
    """
    Возвращает True, если текст похож на служебную запись,
    а не на геометрический размер.

    Важно: если в тексте есть явный размерный паттерн,
    он НЕ считается служебным.
    """

    s = _clean_text(value)

    if not s:
        return True

    # Если есть размерный паттерн — это не служебный текст.
    if _has_dimension_pattern(s):
        return False

    if SERVICE_TOKEN_RE.search(s):
        return True

    # Удаляем разрешённые токены.
    t = s.lower()

    allowed_tokens = (
        "r",
        "ra",
        "n",
        "max",
        "min",
        "x",
        "х",
        "deg",
        "град",
        "отв",
        "мест",
        "паз",
        "по",
        "контуру",
    )

    for token in allowed_tokens:
        t = re.sub(rf"\b{re.escape(token)}\b", " ", t)

    # Если после очистки остались осмысленные буквы — вероятно, служебный текст.
    t = re.sub(r"[^a-zа-яё]+", " ", t)
    letters = re.findall(r"[a-zа-яё]{3,}", t)

    return len(letters) > 0


def _parse_chamfer_nominal(value: Any) -> float | None:
    """
    0,5х45° -> 0.5
    1.5x45  -> 1.5
    4х45°   -> 4.0
    """
    s = _clean_text(value).replace(",", ".")

    m = re.search(r"(\d+(?:\.\d+)?)\s*[x×х]\s*45", s, re.I)
    if not m:
        return None

    try:
        return float(m.group(1))
    except Exception:
        return None


def _split_leading_quantity(value: Any) -> tuple[int | None, str]:
    """
    11R1,7 -> (11, 'R1,7')
    3R1,7  -> (3,  'R1,7')
    6R0,5  -> (6,  'R0,5')
    4Ø3,1  -> (4,  'Ø3,1')
    """
    s = _clean_text(value)

    m = re.match(r"^\s*(\d+)\s*([RrРрØOОoФn])", s)
    if not m:
        return None, s

    try:
        qty = int(m.group(1))
    except Exception:
        return None, s

    rest = s[m.end(1):].lstrip()
    return qty, rest


def _split_quantity_from_text(
    value: Any,
    hint_value: float | None = None,
) -> tuple[str, int | None]:
    """
    Отделяет размер от количества в текстах вида:
        R1,711 мест   -> R1,7 + 11 мест
        R0,56 мест    -> R0,5 + 6 мест
        82места       -> 8 + 2 места
        15,54отв.     -> 15,5 + 4 отв.
        426 пазов     -> 4 + 26 пазов

    Использует hint_value (фактическое значение из Inventor или новый
    номинал из таблицы), чтобы понять, где заканчивается номинал и
    начинается количество.
    """
    s = _clean_text(value)

    m = re.search(r"(\d[\d,\.]*)\s*(?:мест|отв|паз)", s, re.I)
    if not m:
        return s, None

    token = m.group(1)
    candidates: list[str] = []

    if "," in token:
        int_part, frac = token.split(",", 1)
        for n in range(1, len(frac) + 1):
            candidates.append(f"{int_part},{frac[:n]}")
        candidates.append(token)
    else:
        for k in range(1, len(token) + 1):
            candidates.append(token[:k])

    best: str | None = None
    best_diff = float("inf")

    for cand in candidates:
        parsed = parse_linear_value(cand)
        if parsed is None:
            continue

        if hint_value is not None:
            diff = abs(parsed - float(hint_value))
        else:
            # Без подсказки предпочитаем самый длинный вариант
            diff = -len(cand)

        if diff < best_diff:
            best = cand
            best_diff = diff

    if best is None:
        return s, None

    rest_digits = token[len(best):]
    qty: int | None = None

    if rest_digits:
        digits = re.sub(r"\D", "", rest_digits)
        if digits:
            try:
                qty = int(digits)
            except Exception:
                qty = None

    new_s = s.replace(token, best, 1)
    return new_s, qty


def _detect_quantity(
    value: Any,
    hint_value: float | None = None,
) -> int | None:
    """Определяет количество одинаковых размеров."""
    qty, _ = _split_leading_quantity(value)
    if qty is not None:
        return qty

    if hint_value is not None:
        _, trailing_qty = _split_quantity_from_text(value, hint_value)
        if trailing_qty is not None:
            return trailing_qty

    s = _clean_text(value)
    m = re.search(r"\b(\d+)\s*(?:мест|отв|паз)", s, re.I)
    if m:
        try:
            return int(m.group(1))
        except Exception:
            return None

    return None


# ============================================================
# Парсинг значений
# ============================================================

def parse_angle_deg(value: Any) -> float | None:
    """Парсит угловое значение: 20°, 19°50', 30', 2 deg."""
    s = _clean_text(value).replace(",", ".")
    if not s:
        return None

    s = _strip_annotations(s)

    if not _is_angle(s):
        return None

    # 19°50', 0°24'
    deg_min_match = re.search(
        r"(\d+(?:\.\d+)?)\s*°\s*(\d+(?:\.\d+)?)?\s*['′´]?", s
    )
    if deg_min_match:
        degrees = float(deg_min_match.group(1))
        minutes = float(deg_min_match.group(2)) if deg_min_match.group(2) else 0.0
        return degrees + minutes / 60.0

    # Только минуты: 48´, 30'
    min_only = re.search(r"^(\d+(?:\.\d+)?)\s*['′´]$", s.strip())
    if min_only:
        return float(min_only.group(1)) / 60.0

    # Только градусы: 45°, 2°
    deg_only = re.search(r"(\d+(?:\.\d+)?)\s*°", s)
    if deg_only:
        return float(deg_only.group(1))

    # deg/град
    deg_kw = re.search(r"(\d+(?:\.\d+)?)\s*(?:deg|град)", s, re.I)
    if deg_kw:
        return float(deg_kw.group(1))

    return None


def parse_linear_value(value: Any) -> float | None:
    """Парсит линейное значение."""
    s = _clean_text(value).replace("−", "-")
    if not s:
        return None

    if s.strip() in ("-", "—", "–", ""):
        return None

    s = _strip_annotations(s)

    if _is_roughness(s):
        return None

    if _is_angle(s):
        return None

    # Фаска: 0.5x45 -> 0.5
    chamfer_match = re.search(r"(\d+(?:[.,]\d+)?)\s*[x×х]\s*45", s, re.I)
    if chamfer_match:
        try:
            return float(chamfer_match.group(1).replace(",", "."))
        except Exception:
            return None

    # Убираем ведущее количество перед R/Ø: 11R1,7 -> R1,7
    s = re.sub(r"^\s*\d+\s*(?=[RrРр][^aаAa])", "", s)

    # Диаметры: 4Ø7 -> 7, Ø7 -> 7
    s = re.sub(r"^\s*\d+\s*[ØOОoФ]\s*", "", s)
    s = re.sub(r"^\s*[ØOОoФ]\s*", "", s)

    # n7 -> 7
    s = re.sub(r"^\s*n\s*", "", s, flags=re.I)

    # Радиусы: R2.5 -> 2.5
    s = re.sub(r"^\s*[RrРр]\s*(?=\d)", "", s)

    s = s.replace(",", ".")

    numbers = re.findall(r"[-+]?\d+(?:\.\d+)?", s)
    if not numbers:
        return None

    try:
        return float(numbers[0])
    except Exception:
        return None


def _parse_value_by_unit(value: Any, unit: str) -> float | None:
    """Парсит значение с учётом ожидаемой единицы измерения."""
    if unit == "deg":
        result = parse_angle_deg(value)
        if result is not None:
            return result
        return parse_linear_value(value)
    return parse_linear_value(value)


def parse_measurement_range(
    value: Any,
    unit_hint: str = "mm",
) -> tuple[float, float, float, bool] | None:
    """
    Парсит фактическое значение из таблицы.
    Возвращает: (min, mid, max, has_range)
    """
    s = _clean_text(value).replace("−", "-").replace(",", ".")
    if not s:
        return None

    if s.strip() in ("-", "—", "–", ""):
        return None

    s = _strip_annotations(s)

    if _is_roughness(s):
        return None

    unit = "deg" if (unit_hint == "deg" or _is_angle(s)) else "mm"

    def parse_one(part: str) -> float | None:
        return _parse_value_by_unit(part, unit)

    # 10±0.3
    pm_match = re.search(r"([-+]?\d+(?:\.\d+)?)\s*±\s*(\d+(?:\.\d+)?)", s)
    if pm_match:
        try:
            center = float(pm_match.group(1))
            tolerance = abs(float(pm_match.group(2)))
            return center - tolerance, center, center + tolerance, True
        except Exception:
            pass

    # 3.6 ... 3.65
    parts = re.split(r"\.\.\.|\.\.|…", s)
    if len(parts) >= 2:
        values = []
        for part in parts[:2]:
            parsed = parse_one(part)
            if parsed is not None:
                values.append(parsed)

        if len(values) >= 2:
            low, high = sorted(values[:2])
            return low, (low + high) / 2.0, high, True

    # Одно значение
    single = parse_one(s)
    if single is not None:
        return single, single, single, False

    return None


def parse_tolerance_text(value: Any) -> tuple[float, float]:
    """
    Извлекает (lower_abs, upper_abs) из текста допуска.
    Поддерживает: ±0.3, -0.5+0.7, +0.7-0.5, 70+0.7, 3-0.2
    """
    s = _clean_text(value).replace(",", ".").replace("−", "-")
    if not s:
        return 0.0, 0.0

    # ±X
    match = re.search(r"±\s*(\d+(?:\.\d+)?)", s)
    if match:
        try:
            amount = abs(float(match.group(1)))
            return amount, amount
        except Exception:
            return 0.0, 0.0

    # Убираем префиксы
    cleaned = re.sub(r"^\s*\d+\s*[×x]?\s*", "", s)
    cleaned = re.sub(r"^\s*[ØOОoR]\s*", "", cleaned)
    cleaned = re.sub(r"\*\*", "", cleaned)

    # Два отклонения
    two_dev = re.findall(r"([-+]\s*\d+(?:\.\d+)?)", cleaned)

    if len(two_dev) >= 2:
        try:
            vals = [float(v.replace(" ", "")) for v in two_dev[:2]]
            lower = abs(min(vals))
            upper = abs(max(vals))
            return lower, upper
        except Exception:
            return 0.0, 0.0

    if len(two_dev) == 1:
        try:
            v = float(two_dev[0].replace(" ", ""))
            if v < 0:
                return abs(v), 0.0
            return 0.0, abs(v)
        except Exception:
            return 0.0, 0.0

    return 0.0, 0.0


def normalize_dim_text(value: Any) -> str:
    """Нормализация текста размера для сравнения."""
    s = _clean_text(value).lower().replace("ё", "е")
    s = s.replace(",", ".").replace("−", "-")
    s = s.replace("х", "x").replace("Х", "x")

    s = _strip_annotations(s)

    # Убираем "Nместа" / "N мест"
    s = re.sub(r"\d+\s*места?\b", "", s)

    # Убираем префикс количества: 4Ø7 → Ø7, 2R0,5 → R0,5
    s = re.sub(r"^\d+\s*(?=[ØOОoRr])", "", s)

    # Нормализуем Ø и n
    s = re.sub(r"[ØOОo]", "ø", s)
    s = re.sub(r"^n\s*(\d)", r"ø\1", s)

    # Звёздочки
    s = s.replace("*", "")

    # "отв."
    s = re.sub(r"\d+\s*отв\.?", "", s)

    # Ra (шероховатость)
    s = re.sub(r"^\s*r\s*[aа]\s*\d+(?:\.\d+)?", "", s, flags=re.I)

    # HTML-теги
    s = re.sub(r"<[^>]+>", "", s)

    # Единицы измерения
    s = re.sub(r"(?:\bmm\b|мм)", "", s)

    # Допуски
    s = re.sub(r"[-+±]\s*\d+(?:\.\d+)?", "", s)

    # Пробелы
    s = re.sub(r"\s+", "", s)

    return s


# ============================================================
# make_value_info
# ============================================================

def make_value_info(
    text: Any,
    role: str = "old",
    hint_value: float | None = None,
) -> ValueInfo:
    """
    Собирает ValueInfo из текста.

    role:
        "old" — номинал из колонки "было";
        "new" — фактическое/целевое значение из колонки "стало".

    hint_value:
        подсказка для отделения склеенного количества.
        Например: old='R64 места', new=6 → old=R6 + 4 места.
    """
    raw = _clean_text(text)
    info = ValueInfo(text=raw)

    if not raw:
        return info

    if _is_service_text(raw):
        return info

    info.normalized = normalize_dim_text(raw)

    # 1. Ведущее количество: 11R1,7, 4Ø3,1
    leading_qty, work = _split_leading_quantity(raw)
    if leading_qty is not None:
        info.quantity = leading_qty

    # 2. Склеенное количество после номинала: R1,711 мест, 82места
    work, trailing_qty = _split_quantity_from_text(work, hint_value)
    if info.quantity is None and trailing_qty is not None:
        info.quantity = trailing_qty

    if info.quantity is None:
        info.quantity = _detect_quantity(work, hint_value)

    # 3. Тип размера
    info.is_roughness = _is_roughness(work)
    if info.is_roughness:
        return info

    info.is_chamfer = _is_chamfer(work)
    info.is_radius = _is_radius(work)
    info.is_diameter = _is_diameter(work)
    info.is_angle = _is_angle(work) and not info.is_chamfer

    # Фаска — линейный размер, даже если есть 45°
    if info.is_chamfer:
        info.unit = "mm"
    elif info.is_angle:
        info.unit = "deg"
    else:
        info.unit = "mm"

    # 4. Номинал
    if info.is_chamfer:
        info.nominal = _parse_chamfer_nominal(work)
    elif info.is_angle:
        info.nominal = parse_angle_deg(work)
        if info.nominal is None:
            info.nominal = parse_linear_value(work)
    else:
        info.nominal = parse_linear_value(work)

    info.min_value = info.nominal
    info.max_value = info.nominal

    # 5. Допуски из текста
    lower, upper = parse_tolerance_text(raw)
    info.tolerance_lower = lower
    info.tolerance_upper = upper
    info.has_tolerance = lower > 1e-12 or upper > 1e-12

    # 6. Диапазон для фактического значения
    if role == "new":
        parsed_range = parse_measurement_range(work, info.unit)
        if parsed_range is not None:
            min_val, mid_val, max_val, has_range = parsed_range
            info.nominal = mid_val
            info.min_value = min_val
            info.max_value = max_val
            info.has_range = has_range

    return info


# ============================================================
# 1. Обработка таблицы
# ============================================================

def _find_column(headers: Sequence[str], names: set[str]) -> int | None:
    normalized = [_normalize_header(h) for h in headers]
    for i, h in enumerate(normalized):
        if h in names:
            return i
    return None


def _read_table_rows(
    path: Path,
    sheet_name: str | None = None,
) -> tuple[list[list[Any]], str]:
    suffix = path.suffix.lower()

    if suffix == ".xlsx":
        try:
            import openpyxl
        except ImportError as exc:
            raise RuntimeError("Для чтения .xlsx нужно установить openpyxl") from exc

        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
        ws = wb[sheet_name] if sheet_name else wb[wb.sheetnames[0]]
        rows = [list(row) for row in ws.iter_rows(values_only=True)]
        return rows, ws.title

    if suffix in {".csv", ".txt"}:
        with path.open("r", encoding="utf-8-sig", newline="") as f:
            sample = f.read(8192)
            f.seek(0)
            try:
                dialect = csv.Sniffer().sniff(sample, delimiters=",;")
            except csv.Error:
                dialect = csv.excel
            rows = [list(row) for row in csv.reader(f, dialect)]
            return rows, ""

    raise ValueError(f"Неподдерживаемый формат таблицы: {path.suffix}")


def _find_table_header(
    rows: list[list[Any]],
) -> tuple[int, int, int, int | None]:
    limit = min(len(rows), 30)

    for header_index in range(limit):
        headers = [_normalize_header(x) for x in rows[header_index]]

        old_col = _find_column(headers, OLD_COLUMN_NAMES)
        new_col = _find_column(headers, NEW_COLUMN_NAMES)

        if old_col is None or new_col is None:
            continue

        view_col = _find_column(headers, VIEW_COLUMN_NAMES)
        return header_index, old_col, new_col, view_col

    raise ValueError(
        "В таблице не найдены две колонки для сопоставления. "
        "Ожидаются old/new, было/стало или "
        "'Размер по чертежу'/'Факт. размер Xсред'."
    )


def process_table(
    path: str | Path,
    sheet_name: str | None = None,
    default_range_mm: float = 0.0,
    table_index: int | None = None,  # None = последняя таблица
) -> tuple[list[TableRow], list[MeasurementTableInfo]]:
    """
    Читает таблицу изменений и возвращает список TableRow и информацию о найденных таблицах.
    
    Args:
        path: путь к файлу
        sheet_name: имя листа (None = первый лист)
        default_range_mm: диапазон по умолчанию
        table_index: индекс таблицы (None = последняя, 0 = первая, и т.д.)
    
    Returns:
        tuple: (список TableRow, список MeasurementTableInfo)
    """
    path = Path(path)
    raw_rows, source_sheet = _read_table_rows(path, sheet_name)
    
    # Находим все таблицы замеров
    all_tables = _find_measurement_tables(raw_rows)
    
    if not all_tables:
        # Fallback: если не нашли по паттернам, пробуем старый метод
        logging.warning(
            "Не найдены заголовки таблиц замеров. "
            "Используем fallback-парсинг."
        )
        header_index, old_col, new_col, view_col = _find_table_header(raw_rows)
        selected_table = MeasurementTableInfo(
            index=0,
            header_row=header_index,
            data_start_row=header_index + 1,
            metadata={},
            title="Fallback table",
        )
        all_tables = [selected_table]
        chosen_table = selected_table
    else:
        # Выбираем таблицу
        if table_index is None:
            # По умолчанию - последняя таблица
            chosen_table = all_tables[-1]
            logging.info(
                "Найдено таблиц замеров: %d. Выбрана последняя: '%s'",
                len(all_tables),
                chosen_table.title,
            )
        elif 0 <= table_index < len(all_tables):
            chosen_table = all_tables[table_index]
            logging.info(
                "Найдено таблиц замеров: %d. Выбрана таблица %d: '%s'",
                len(all_tables),
                table_index,
                chosen_table.title,
            )
        else:
            raise ValueError(
                f"Указан индекс таблицы {table_index}, "
                f"но найдено только {len(all_tables)} таблиц"
            )
    
    # Парсим выбранную таблицу
    result: list[TableRow] = []
    
    # Находим заголовки столбцов в выбранной таблице
    header_row_idx = chosen_table.data_start_row - 1
    if header_row_idx < 0 or header_row_idx >= len(raw_rows):
        raise ValueError(f"Некорректная строка заголовков: {header_row_idx}")
    
    headers = raw_rows[header_row_idx]
    old_col = _find_column(headers, OLD_COLUMN_NAMES)
    new_col = _find_column(headers, NEW_COLUMN_NAMES)
    view_col = _find_column(headers, VIEW_COLUMN_NAMES)
    
    if old_col is None or new_col is None:
        raise ValueError(
            f"В таблице '{chosen_table.title}' не найдены колонки old/new. "
            f"Заголовки: {headers}"
        )
    
    # Парсим строки данных
    for row_no, row in enumerate(
        raw_rows[chosen_table.data_start_row:], 
        chosen_table.data_start_row + 1
    ):
        old_raw = row[old_col] if old_col < len(row) else None
        new_raw = row[new_col] if new_col < len(row) else None
        view_raw = row[view_col] if view_col is not None and view_col < len(row) else None
        
        old_text = _clean_text(old_raw)
        new_text = _clean_text(new_raw)
        view_text = _clean_text(view_raw)
        
        # Пропускаем пустые строки
        if not old_text and not new_text:
            continue
        
        parse_status = "ok"
        parse_message = ""
        
        # Парсим значения
        new_pre = make_value_info(new_text, role="new")
        old_info = make_value_info(
            old_text,
            role="old",
            hint_value=new_pre.nominal,
        )
        new_info = make_value_info(
            new_text,
            role="new",
            hint_value=old_info.nominal,
        )
        
        # Проверяем на служебные строки
        if view_text and "материал" in view_text.lower():
            parse_status = "skipped_service"
            parse_message = "view is marked as material"
        elif _is_service_text(old_text) and old_info.nominal is None:
            parse_status = "skipped_service"
            parse_message = "old text looks like service text"
        elif old_info.is_roughness or new_info.is_roughness:
            parse_status = "skipped_roughness"
            parse_message = "roughness Ra is not a geometric dimension"
        elif old_info.nominal is None:
            parse_status = "invalid_old"
            parse_message = "old nominal was not parsed"
        elif new_info.nominal is None:
            if new_text.strip() in {"-", "—", "–", ""}:
                new_info.nominal = old_info.nominal
                new_info.min_value = old_info.nominal
                new_info.max_value = old_info.nominal
                new_info.has_range = False
                parse_message = "new value is empty; old value used as target"
            else:
                parse_status = "invalid_new"
                parse_message = "new nominal was not parsed"
        
        # Приводим единицы и диапазон
        if parse_status == "ok":
            unit = "mm"
            if old_info.unit == "deg" or new_info.unit == "deg":
                unit = "deg"
            if old_info.is_chamfer or new_info.is_chamfer:
                unit = "mm"
            old_info.unit = unit
            new_info.unit = unit
            if new_info.min_value is None:
                new_info.min_value = new_info.nominal
            if new_info.max_value is None:
                new_info.max_value = new_info.nominal
        
        table_row = TableRow(
            row=row_no,
            source_sheet=source_sheet,
            view_name=view_text,
            old=old_info,
            new=new_info,
            unit=getattr(old_info, "unit", "mm"),
            has_explicit_range=bool(new_info.has_range),
            raw_old=old_text,
            raw_new=new_text,
            raw_view=view_text,
            parse_status=parse_status,
            parse_message=parse_message,
        )
        result.append(table_row)
    
    return result, all_tables


def _find_measurement_tables(
    rows: list[list[Any]],
) -> list[MeasurementTableInfo]:
    """
    Находит все таблицы замеров в Excel-файле.
    Ищет строки с "Данные контрольных замеров" или аналогичными заголовками.
    """
    tables: list[MeasurementTableInfo] = []
    
    # Паттерны для поиска заголовка таблицы
    header_patterns = [
        r"данные\s+контрольных\s+замеров",
        r"карта\s+замеров",
        r"измерения\s+гнездо",
    ]
    
    for row_idx, row in enumerate(rows):
        # Проверяем каждую ячейку в строке
        for cell in row:
            cell_text = _clean_text(cell).lower()
            if not cell_text:
                continue
            
            # Проверяем, соответствует ли строка паттерну заголовка таблицы
            is_table_header = any(
                re.search(pattern, cell_text, re.I) 
                for pattern in header_patterns
            )
            
            if is_table_header:
                # Нашли заголовок таблицы
                table_info = MeasurementTableInfo(
                    index=len(tables),
                    header_row=row_idx,
                    data_start_row=row_idx,  # будет уточнено позже
                    title=_clean_text(cell),
                )
                
                # Извлекаем метаданные из этой строки и следующих
                # Ищем паттерны типа "Изготовление 09.06.2025", "№10234", "Материал ..."
                metadata = {}
                
                # Проверяем текущую строку и несколько следующих
                for meta_row_idx in range(row_idx, min(row_idx + 5, len(rows))):
                    meta_row = rows[meta_row_idx]
                    row_text = " ".join(_clean_text(c) for c in meta_row if c)
                    
                    # Дата изготовления
                    date_match = re.search(
                        r"изготовлен(?:ие)?\s+(\d{1,2}[.\-]\d{1,2}[.\-]\d{2,4})",
                        row_text,
                        re.I,
                    )
                    if date_match:
                        metadata["manufacture_date"] = date_match.group(1)
                    
                    # Номер изготовления
                    number_match = re.search(r"№\s*(\d+)", row_text)
                    if number_match:
                        metadata["manufacture_number"] = number_match.group(1)
                    
                    # Материал
                    material_match = re.search(
                        r"материал\s+(.+?)(?:\s{2,}|$)",
                        row_text,
                        re.I,
                    )
                    if material_match:
                        metadata["material"] = material_match.group(1).strip()
                    
                    # Гнездность
                    nest_match = re.search(r"гнезд(?:о|ность)\s+(\d+)", row_text, re.I)
                    if nest_match:
                        metadata["nest_count"] = nest_match.group(1)
                
                table_info.metadata = metadata
                
                # Находим строку с заголовками столбцов (Чертеж, Распол., Размер по чертежу...)
                # Обычно она через 1-3 строки после заголовка таблицы
                for search_offset in range(1, 6):
                    check_row_idx = row_idx + search_offset
                    if check_row_idx >= len(rows):
                        break
                    
                    check_row = rows[check_row_idx]
                    row_headers = [_normalize_header(c) for c in check_row]
                    
                    # Проверяем, есть ли в строке заголовки столбцов
                    has_column_headers = any(
                        h in row_headers 
                        for h in ["чертеж", "распол.", "размер по чертежу", "размер"]
                    )
                    
                    if has_column_headers:
                        table_info.data_start_row = check_row_idx + 1
                        break
                
                tables.append(table_info)
                break  # переходим к поиску следующей таблицы
    
    return tables

# ============================================================
# COM-хелперы для Inventor
# ============================================================

def _find_view_by_position(
    pos: tuple[float, float] | None,
    views_bounds: list[dict],
) -> str:
    """
    Универсальный поиск вида по позиции на листе.
    """

    if pos is None:
        return ""

    x, y = pos
    best_view = ""
    best_area = float("inf")

    for view_bounds in views_bounds:
        bounds = view_bounds.get("bounds")

        if bounds is None:
            continue

        min_x, min_y, max_x, max_y = bounds
        margin = 0.5

        if (
            (min_x - margin) <= x <= (max_x + margin)
            and (min_y - margin) <= y <= (max_y + margin)
        ):
            area = (max_x - min_x) * (max_y - min_y)

            if area < best_area:
                best_area = area
                best_view = view_bounds.get("name", "")

    return best_view


def _annotation_display_text(obj: Any) -> str:
    """
    Читает текст из note/annotation объектов Inventor.
    """

    for prop in ("DisplayText", "FormattedText", "Text", "Content"):
        value = _com_get(obj, prop, None)

        if isinstance(value, str) and value.strip():
            return value.strip()

    text_obj = _com_get(obj, "Text", None)

    if text_obj is not None and not isinstance(text_obj, str):
        for prop in ("Text", "FormattedText", "PlainText"):
            value = _com_get(text_obj, prop, None)

            if isinstance(value, str) and value.strip():
                return value.strip()

    return ""


def _get_annotation_position(obj: Any) -> tuple[float, float] | None:
    """
    Пытается получить позицию annotation-объекта на листе.
    """

    for attr in ("Position", "Location", "InsertionPoint", "Center"):
        pt = _com_get(obj, attr, None)

        if pt is None:
            continue

        try:
            return (
                float(_com_get(pt, "X", 0.0) or 0.0),
                float(_com_get(pt, "Y", 0.0) or 0.0),
            )
        except Exception:
            continue

    text_obj = _com_get(obj, "Text", None)

    if text_obj is not None and not isinstance(text_obj, str):
        try:
            origin = _com_get(text_obj, "Origin", None)

            if origin is not None:
                if callable(origin):
                    origin = origin()

                if origin is not None:
                    return (
                        float(_com_get(origin, "X", 0.0) or 0.0),
                        float(_com_get(origin, "Y", 0.0) or 0.0),
                    )
        except Exception:
            pass

        try:
            range_box = _com_get(text_obj, "RangeBox", None)

            if range_box is not None:
                min_pt = _com_get(range_box, "MinPoint", None)
                max_pt = _com_get(range_box, "MaxPoint", None)

                if min_pt is not None and max_pt is not None:
                    cx = (
                        float(_com_get(min_pt, "X", 0.0) or 0.0)
                        + float(_com_get(max_pt, "X", 0.0) or 0.0)
                    ) / 2.0

                    cy = (
                        float(_com_get(min_pt, "Y", 0.0) or 0.0)
                        + float(_com_get(max_pt, "Y", 0.0) or 0.0)
                    ) / 2.0

                    return cx, cy
        except Exception:
            pass

    return None


def _is_likely_dimension_note(value: Any) -> bool:
    """
    Фильтр для drawing notes.

    Нужно не тащить в сопоставление обычные текстовые примечания,
    но не потерять hole notes / diameter notes / angular notes.
    """

    s = _clean_text(value)

    if not s:
        return False

    # Явные размерные признаки
    if re.search(r"[ØOОoФ]|°|[RrРр]\s*\d|[x×х]\s*45", s, re.I):
        return True

    # Если есть длинные слова и нет явных размерных признаков —
    # скорее всего это технический текст.
    letters = re.findall(r"[A-Za-zА-Яа-яЁё]{3,}", s)

    if letters:
        return False

    # Чистые числовые значения: 3,4 / 27.8 / 2 и т.п.
    return bool(re.search(r"\d", s))


def _com_get(obj: Any, name: str, default: Any = None) -> Any:
    try:
        val = getattr(obj, name)
        if val is not None:
            return val
    except Exception:
        pass

    try:
        oleobj = obj._oleobj_
        dispid = oleobj.GetIDsOfNames(name)
        return oleobj.Invoke(dispid, 0, 0x2, 1)  # DISPATCH_PROPERTYGET
    except Exception:
        pass

    return default


def _iter_com_collection(collection: Any) -> Iterable[Any]:
    if collection is None:
        return

    try:
        yield from collection
        return
    except Exception:
        pass

    try:
        count = int(_com_get(collection, "Count", 0))
        for i in range(1, count + 1):
            yield collection.Item(i)
    except Exception:
        return


def _dimension_display_text(dim: Any) -> str:
    for value in (_com_get(dim, "DisplayValue"), _com_get(dim, "FormattedText")):
        if isinstance(value, str) and value.strip():
            return value.strip()

    dimension_text = _com_get(dim, "Text")
    if isinstance(dimension_text, str) and dimension_text.strip():
        return dimension_text.strip()

    for value in (
        _com_get(dimension_text, "Text"),
        _com_get(dimension_text, "FormattedText"),
        _com_get(dimension_text, "PlainText"),
    ):
        if isinstance(value, str) and value.strip():
            return value.strip()

    return ""


def _dimension_tolerance_mm(dim: Any, unit: str) -> tuple[float, float]:
    tolerance = _com_get(dim, "Tolerance")
    if tolerance is None:
        return 0.0, 0.0

    try:
        upper = abs(float(_com_get(tolerance, "Upper", 0.0) or 0.0))
    except Exception:
        upper = 0.0

    try:
        lower = abs(float(_com_get(tolerance, "Lower", 0.0) or 0.0))
    except Exception:
        lower = 0.0

    factor = 180.0 / math.pi if unit == "deg" else 10.0
    return round(upper * factor, 6), round(lower * factor, 6)


def _get_dim_view_name(dim: Any) -> str:
    try:
        import win32com.client
        dim_late = win32com.client.Dispatch(dim._oleobj_)
    except Exception:
        return ""

    for attr in ("Intent", "IntentOne", "IntentTwo"):
        try:
            intent = getattr(dim_late, attr, None)
            if intent is None:
                continue
            geometry = getattr(intent, "Geometry", None)
            if geometry is None:
                continue
            parent = getattr(geometry, "Parent", None)
            if parent is None:
                continue
            name = str(getattr(parent, "Name", "")).strip()
            if name:
                return name
        except Exception:
            continue

    return ""


def _get_dim_position(dim: Any) -> tuple[float, float] | None:
    text_obj = _com_get(dim, "Text")
    if text_obj is None:
        return None

    try:
        origin = _com_get(text_obj, "Origin")
        if origin is not None:
            if callable(origin):
                origin = origin()
            if origin is not None:
                return float(origin.X), float(origin.Y)
    except Exception:
        pass

    try:
        rb = _com_get(text_obj, "RangeBox")
        if rb is not None:
            min_pt = _com_get(rb, "MinPoint")
            max_pt = _com_get(rb, "MaxPoint")
            if min_pt is not None and max_pt is not None:
                cx = (float(_com_get(min_pt, "X", 0) or 0) +
                      float(_com_get(max_pt, "X", 0) or 0)) / 2
                cy = (float(_com_get(min_pt, "Y", 0) or 0) +
                      float(_com_get(max_pt, "Y", 0) or 0)) / 2
                return cx, cy
    except Exception:
        pass

    return None


def _get_sheet_views_bounds(sheet: Any) -> list[dict]:
    views_bounds = []
    for view in _iter_com_collection(_com_get(sheet, "DrawingViews")):
        vname = str(_com_get(view, "Name", "")).strip()
        try:
            left = float(view.Left)
            top = float(view.Top)
            width = float(view.Width)
            height = float(view.Height)
            bounds = (left, top - height, left + width, top)
        except Exception:
            bounds = None
        views_bounds.append({"name": vname, "bounds": bounds})
    return views_bounds


def _find_dimension_view_by_position(dim: Any, views_bounds: list[dict]) -> str:
    pos = _get_dim_position(dim)
    if pos is None:
        return ""

    x, y = pos
    best_view = ""
    best_area = float("inf")

    for vb in views_bounds:
        bounds = vb["bounds"]
        if bounds is None:
            continue
        min_x, min_y, max_x, max_y = bounds
        margin = 0.5
        if ((min_x - margin) <= x <= (max_x + margin) and
                (min_y - margin) <= y <= (max_y + margin)):
            area = (max_x - min_x) * (max_y - min_y)
            if area < best_area:
                best_area = area
                best_view = vb["name"]

    return best_view


def _dimension_api_shape(dim: Any) -> str:
    """
    Пытается понять тип размера из Inventor API:
    radius / diameter / ''.
    """
    for attr in ("DimensionType", "Type"):
        value = _com_get(dim, attr, None)
        if value is None:
            continue
        s = str(value).lower()
        if "radius" in s:
            return "radius"
        if "diameter" in s:
            return "diameter"

    for attr in ("IsRadius", "IsDiameter"):
        try:
            value = _com_get(dim, attr, False)
            if attr == "IsRadius" and bool(value):
                return "radius"
            if attr == "IsDiameter" and bool(value):
                return "diameter"
        except Exception:
            continue

    return ""


def _extract_text_nominal(
    text: Any,
    value_mm: float | None = None,
    unit: str = "mm",
) -> float | None:
    """
    Извлекает номинал из текста размера.

    Fallback для случаев, когда фактическое значение модели уже
    отличается от исходного номинала:
        text='R1',   value=0.5   -> nominal=1
        text='R550', value=9.13  -> nominal=550
        text='n27',  value=26.72 -> nominal=27
    """
    if not text:
        return None

    work, _ = _split_quantity_from_text(text, value_mm)

    if _is_chamfer(work):
        return _parse_chamfer_nominal(work)

    if _is_angle(work):
        result = parse_angle_deg(work)
        if result is not None:
            return result
        return parse_linear_value(work)

    return parse_linear_value(work)


def open_inventor_drawing(
    drawing_path: str | Path,
    visible: bool = False,
) -> tuple[Any, Any]:
    """Открывает чертёж в Inventor и возвращает (app, drawing)."""
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()

    app = win32com.client.Dispatch("Inventor.Application")
    app.Visible = visible

    try:
        app.SilentOperation = True
    except Exception:
        pass

    drawing = app.Documents.Open(str(Path(drawing_path)), True)

    try:
        drawing = win32com.client.CastTo(drawing, "DrawingDocument")
    except Exception:
        pass

    return app, drawing


# ============================================================
# 2. Обработка чертежа
# ============================================================

def process_drawing(
    drawing: Any,
    visible: bool = False,
    debug_print: bool = True,
) -> list[DrawingDimension]:
    """
    Читает размеры с чертежа.

    Улучшенная версия:
    - проходит все листы;
    - активирует каждый лист перед чтением;
    - печатает диагностику по каждому листу;
    - читает DrawingDimensions / GeneralDimensions;
    - дополнительно читает HoleThreadNotes / ChamferNotes / BendNotes / DrawingNotes;
    - дедуплицирует объекты внутри листа;
    - для note-объектов парсит значение из текста.
    """

    if isinstance(drawing, (str, Path)):
        _, drawing = open_inventor_drawing(Path(drawing), visible=visible)

    result: list[DrawingDimension] = []
    existing_keys: set[tuple[str, str, float]] = set()

    global_index = 0

    sheets = list(_iter_com_collection(_com_get(drawing, "Sheets")))

    if debug_print:
        print(f"[process_drawing] листов в чертеже: {len(sheets)}")

    sheet_summary: list[tuple[str, int]] = []

    for sheet in sheets:
        sheet_name = str(_com_get(sheet, "Name", "Sheet")).strip()

        # Принудительно активируем лист.
        # На некоторых конфигурациях Inventor размеры неактивного листа
        # читаются некорректно или не читаются вообще.
        try:
            sheet.Activate()
        except Exception as exc:
            if debug_print:
                print(f"[process_drawing] не удалось активировать лист {sheet_name!r}: {exc}")

        views_bounds = _get_sheet_views_bounds(sheet)

        count_before = len(result)

        seen_ids_on_sheet: set[int] = set()

        # ------------------------------------------------------------
        # 1. Обычные размеры
        # ------------------------------------------------------------

        dimension_items: list[Any] = []
        dimension_counts: dict[str, int] = {}

        for collection_name in ("DrawingDimensions", "GeneralDimensions"):
            collection = _com_get(sheet, collection_name, None)
            items = list(_iter_com_collection(collection))
            dimension_counts[collection_name] = len(items)
            dimension_items.extend(items)

        # ------------------------------------------------------------
        # 2. Notes / специальные размеры
        # ------------------------------------------------------------

        note_items: list[Any] = []
        note_counts: dict[str, int] = {}

        for collection_name in ("HoleThreadNotes", "ChamferNotes", "BendNotes"):
            collection = _com_get(sheet, collection_name, None)
            items = list(_iter_com_collection(collection))
            note_counts[collection_name] = len(items)
            note_items.extend(items)

        drawing_notes = _com_get(sheet, "DrawingNotes", None)

        if drawing_notes is not None:
            items = list(_iter_com_collection(drawing_notes))
            note_counts["DrawingNotes"] = len(items)
            note_items.extend(items)

        if debug_print:
            print(f"[process_drawing] Лист {sheet_name!r}:")

            for name, count in dimension_counts.items():
                print(f"  {name}: {count}")

            for name, count in note_counts.items():
                print(f"  {name}: {count}")

        # ------------------------------------------------------------
        # Локальная функция добавления размера/ноты
        # ------------------------------------------------------------

        def try_add_object(obj: Any, source_kind: str) -> None:
            nonlocal global_index

            try:
                obj_id = id(obj._oleobj_)
            except Exception:
                obj_id = id(obj)

            if obj_id in seen_ids_on_sheet:
                return

            seen_ids_on_sheet.add(obj_id)

            if source_kind == "dimension":
                text_value = _dimension_display_text(obj)
            else:
                text_value = _annotation_display_text(obj)

            if not text_value:
                return

            # Для notes фильтруем обычный технический текст.
            if source_kind == "note" and not _is_likely_dimension_note(text_value):
                return

            view_name = _get_dim_view_name(obj)

            if source_kind == "dimension":
                model_value = _com_get(obj, "ModelValue", None)

                if model_value is None:
                    model_value = _com_get(obj, "Value", None)

                chamfer = _is_chamfer(text_value)
                angle = _is_angle(text_value)

                unit = "deg" if (angle and not chamfer) else "mm"

                if chamfer:
                    value_mm = _parse_chamfer_nominal(text_value)

                    if value_mm is None:
                        try:
                            value_mm = float(model_value) * 10.0
                        except Exception:
                            value_mm = None
                else:
                    try:
                        factor = 180.0 / math.pi if unit == "deg" else 10.0
                        value_mm = float(model_value) * factor
                    except Exception:
                        if unit == "deg":
                            value_mm = parse_angle_deg(text_value)
                        else:
                            value_mm = parse_linear_value(text_value)

                if value_mm is None:
                    return

                tolerance_lower, tolerance_upper = _dimension_tolerance_mm(obj, unit)

                attached = _com_get(obj, "Attached", None)

                try:
                    attached = bool(attached)
                except Exception:
                    attached = None

                api_shape = _dimension_api_shape(obj)

                is_radius = _is_radius(text_value) or api_shape == "radius"
                is_diameter = _is_diameter(text_value) or api_shape == "diameter"

                if not view_name:
                    pos = _get_dim_position(obj)
                    view_name = _find_view_by_position(pos, views_bounds)

            else:
                # Note-объекты: значение чаще всего приходится брать из текста.
                leading_qty_note, work_note = _split_leading_quantity(text_value)
                work_note, _ = _split_quantity_from_text(work_note, None)

                chamfer = _is_chamfer(work_note)
                angle = _is_angle(work_note) and not chamfer

                unit = "deg" if angle else "mm"

                if chamfer:
                    value_mm = _parse_chamfer_nominal(work_note)
                elif angle:
                    value_mm = parse_angle_deg(work_note)

                    if value_mm is None:
                        value_mm = parse_linear_value(work_note)
                else:
                    value_mm = parse_linear_value(work_note)

                if value_mm is None:
                    return

                tolerance_lower = 0.0
                tolerance_upper = 0.0
                attached = None

                is_radius = _is_radius(work_note)
                is_diameter = _is_diameter(work_note)

                if not view_name:
                    pos = _get_annotation_position(obj)
                    view_name = _find_view_by_position(pos, views_bounds)

            # Количество и text_nominal считаем уже от полного текста
            cleaned_text_for_nominal, trailing_qty = _split_quantity_from_text(
                text_value,
                value_mm,
            )

            leading_qty, _ = _split_leading_quantity(text_value)

            quantity = leading_qty

            if quantity is None:
                quantity = trailing_qty

            if quantity is None:
                quantity = _detect_quantity(text_value, value_mm)

            text_nominal = _extract_text_nominal(
                cleaned_text_for_nominal,
                value_mm,
                unit,
            )

            normalized = normalize_dim_text(text_value)

            dedup_key = (
                sheet_name,
                normalized,
                round(float(value_mm), 6),
            )

            # Если такой же номинал/текст уже есть среди обычных размеров,
            # note-дубль не добавляем.
            if source_kind != "dimension" and dedup_key in existing_keys:
                return

            existing_keys.add(dedup_key)

            index = global_index
            global_index += 1

            reference_key = "|".join([
                source_kind,
                sheet_name,
                view_name,
                str(index),
                text_value,
                f"{float(value_mm):.12g}",
            ])

            record = DrawingDimension(
                index=index,
                sheet=sheet_name,
                view_name=view_name,
                text=text_value,
                value=float(value_mm),
                unit=unit,
                reference_key=reference_key,
                tolerance_lower=tolerance_lower,
                tolerance_upper=tolerance_upper,
                attached=attached,
                is_diameter=is_diameter,
                is_radius=is_radius,
                is_chamfer=chamfer,
                is_angle=angle,
                quantity=quantity,
                normalized=normalized,
                text_nominal=text_nominal,
                dim=obj,
            )

            result.append(record)

        # Сначала обычные размеры, потом notes.
        for dim in dimension_items:
            try_add_object(dim, "dimension")

        for note in note_items:
            try_add_object(note, "note")

        added_count = len(result) - count_before
        sheet_summary.append((sheet_name, added_count))

        if debug_print:
            print(f"[process_drawing] Лист {sheet_name!r}: добавлено размеров: {added_count}")

    if debug_print:
        print(f"[process_drawing] всего прочитано размеров: {len(result)}")

        for sheet_name, added_count in sheet_summary:
            print(f"[process_drawing]   {sheet_name!r}: {added_count}")

    return result


# ============================================================
# 3. Сопоставление таблицы и чертежа
# ============================================================

def _normalize_view(value: str) -> str:
    """
    Нормализует имя вида для сравнения.
    D-D -> д, Б-Б -> б, VIEW1 -> view1
    """
    s = _clean_text(value).lower().replace("ё", "е")

    # Убираем служебные слова
    s = re.sub(r"\b(вид|view|разрез|сечение|лист)\b", " ", s)

    # A-A / Б-Б / D-D превращаем в одну букву
    s = re.sub(r"([A-Za-zА-Яа-я])\s*[-–—]\s*\1", r"\1", s)

    # Оставляем только буквы/цифры
    s = re.sub(r"[^A-Za-zА-Яа-я0-9]+", " ", s)

    tokens = []
    for token in s.split():
        if len(token) == 1:
            token = VIEW_LETTER_MAP.get(token, token)
        tokens.append(token)

    return " ".join(tokens).strip()


def _views_match(drawing_view: str, table_view: str) -> bool:
    """Сравнение имён видов чертежа и таблицы с нормализацией."""
    if not table_view:
        return True

    dv = _normalize_view(drawing_view)
    tv = _normalize_view(table_view)

    if not dv:
        return False

    if dv == tv:
        return True

    if tv in dv or dv in tv:
        return True

    if len(tv) <= 2:
        if dv.startswith(tv) or dv.endswith(tv):
            return True

    return False


def _tolerances_match(
    drawing_tol: tuple[float, float],
    table_tol: tuple[float, float],
    eps: float = 0.005,
) -> bool:
    d1, d2 = drawing_tol
    t1, t2 = table_tol

    if abs(d1 - t1) <= eps and abs(d2 - t2) <= eps:
        return True

    if abs(d1 - t2) <= eps and abs(d2 - t1) <= eps:
        return True

    return False


def _is_grade_text(value: Any) -> bool:
    """Марки материалов/сплавы: АК12, Rilsamid..., сталь 65Г и т.п."""
    s = _clean_text(value)
    if not s:
        return False
    if _has_dimension_pattern(s):
        return False
    # начинается с буквы и не является R/Ø-размером
    return bool(re.match(r"^[A-Za-zА-Яа-я]", s))


def _shape_filter_required(old_info: ValueInfo) -> bool:
    return old_info.is_radius or old_info.is_diameter or old_info.is_chamfer


def _shape_matches(old_info: ValueInfo, dim: DrawingDimension) -> bool:
    if old_info.is_radius != dim.is_radius:
        return False
    if old_info.is_diameter != dim.is_diameter:
        return False
    if old_info.is_chamfer != dim.is_chamfer:
        return False
    return True


def _score_candidate(
    table_row: TableRow,
    dim: DrawingDimension,
    tol_mm: float,
) -> float:
    old = table_row.old

    if old.nominal is None:
        return float("inf")

    diffs: list[float] = []

    if dim.value is not None:
        diffs.append(abs(dim.value - old.nominal))

    if dim.text_nominal is not None:
        diffs.append(abs(dim.text_nominal - old.nominal))

    if not diffs:
        return float("inf")

    value_diff = min(diffs)
    score = value_diff / max(tol_mm, 1e-9)

    if (
        dim.text_nominal is not None
        and dim.value is not None
        and abs(dim.text_nominal - old.nominal) < abs(dim.value - old.nominal)
    ):
        score += 1.0

    # Вид
    if table_row.view_name:
        if dim.view_name and _views_match(dim.view_name, table_row.view_name):
            score -= 1.0
        else:
            score += 5.0

    # Форма: R / Ø / фаска
    if _shape_matches(old, dim):
        score -= 0.5
    else:
        score += 10.0

    # ------------------------------------------------------------
    # ДОПУСКИ — ключевой фактор разборки неоднозначностей.
    #
    # В таблице:  3,5      -> должен пойти на размер без допуска
    #             3,5±0,3  -> должен пойти на размер с допуском ±0,3
    # ------------------------------------------------------------

    dim_has_tol = dim.tolerance_lower > 1e-9 or dim.tolerance_upper > 1e-9

    if old.has_tolerance and dim_has_tol:
        if _tolerances_match(
            (dim.tolerance_lower, dim.tolerance_upper),
            (old.tolerance_lower, old.tolerance_upper),
        ):
            score -= 3.0
        else:
            score += 3.0
    elif old.has_tolerance != dim_has_tol:
        # У одного есть допуск, у другого нет — почти наверняка другой размер.
        score += 2.0
    else:
        # Оба без допуска.
        score -= 0.5

    # Одинаковый нормализованный текст
    if old.normalized and dim.normalized and old.normalized == dim.normalized:
        score -= 2.0

    return score


def _find_candidates(
    table_row: TableRow,
    drawing_dims: Sequence[DrawingDimension],
    used_indices: set[int],
    tol_mm: float,
    require_view: bool,
    needed_count: int = 1,
) -> list[MatchCandidate]:
    """
    Многопроходный поиск кандидатов с постепенным ослаблением фильтров.

    Порядок попыток:
    1. strict shape + точное значение
    2. strict shape + fuzzy значение
    3. relaxed shape + точное значение
    4. relaxed shape + fuzzy значение
    5. relaxed shape + точное text_nominal
    6. relaxed shape + fuzzy text_nominal
    """
    old = table_row.old

    if old.nominal is None:
        return []

    dim_by_index = {d.index: d for d in drawing_dims}

    base_pool = [
        d for d in drawing_dims
        if d.index not in used_indices and d.unit == old.unit
    ]

    if require_view and table_row.view_name:
        view_pool = [
            d for d in base_pool
            if d.view_name and _views_match(d.view_name, table_row.view_name)
        ]
        if view_pool:
            base_pool = view_pool
        else:
            return []

    ordered_dims: list[DrawingDimension] = []
    seen: set[int] = set()

    def add_dims(items: list[DrawingDimension]) -> None:
        for d in items:
            if d.index not in seen:
                ordered_dims.append(d)
                seen.add(d.index)

    def filter_pool(
        pool: list[DrawingDimension],
        tol_mult: float,
        use_text_nominal: bool,
    ) -> list[DrawingDimension]:
        tol = max(tol_mm * tol_mult, 1e-9)
        if use_text_nominal:
            tol = max(tol, 0.05)

        res: list[DrawingDimension] = []
        for d in pool:
            ok = False

            if d.value is not None and abs(d.value - old.nominal) <= tol:
                ok = True

            if (not ok and d.text_nominal is not None and
                    abs(d.text_nominal - old.nominal) <= tol):
                ok = True

            if ok:
                res.append(d)

        return res

    attempts = [
        (False, 1.0, False),  # strict shape + exact value
        (False, 5.0, False),  # strict shape + fuzzy value
        (True, 1.0, False),   # relaxed shape + exact value
        (True, 5.0, False),   # relaxed shape + fuzzy value
        (True, 1.0, True),    # relaxed shape + exact text_nominal
        (True, 5.0, True),    # relaxed shape + fuzzy text_nominal
    ]

    for relax_shape, tol_mult, use_text_nominal in attempts:
        pool = base_pool

        if not relax_shape and _shape_filter_required(old):
            strict_pool = [d for d in pool if _shape_matches(old, d)]
            if strict_pool:
                add_dims(filter_pool(strict_pool, tol_mult, use_text_nominal))
                if len(ordered_dims) >= needed_count:
                    break

        add_dims(filter_pool(pool, tol_mult, use_text_nominal))

        if len(ordered_dims) >= needed_count:
            break

    # Предпочитаем допуски, если кандидатов больше чем нужно
    if len(ordered_dims) > needed_count and old.has_tolerance:
        tol_matches = [
            d for d in ordered_dims
            if _tolerances_match(
                (old.tolerance_lower, old.tolerance_upper),
                (d.tolerance_lower, d.tolerance_upper),
            )
        ]
        if len(tol_matches) >= needed_count:
            ordered_dims = tol_matches

    candidates: list[MatchCandidate] = []
    for d in ordered_dims:
        candidates.append(MatchCandidate(
            drawing_index=d.index,
            reference_key=d.reference_key,
            text=d.text,
            view_name=d.view_name,
            value=d.value,
            score=_score_candidate(table_row, d, tol_mm),
        ))

    candidates.sort(key=lambda x: x.score)
    return candidates


def match_table_and_drawing(
    table_rows: Sequence[TableRow],
    drawing_dims: Sequence[DrawingDimension],
    tol_mm: float = 0.02,
    auto_resolve_ambiguous: bool = False,
) -> list[MatchResult]:
    """
    Сопоставляет строки таблицы с размерами чертежа.
    Возвращает list[MatchResult].
    """
    results: list[MatchResult | None] = [None] * len(table_rows)
    used_drawing_indices: set[int] = set()

    groups: OrderedDict[tuple[Any, ...], list[int]] = OrderedDict()

    for index, table_row in enumerate(table_rows):
        key = (
            table_row.unit,
            table_row.view_name.lower(),
            round(table_row.old.nominal, 9) if table_row.old.nominal is not None else None,
            round(table_row.new.min_value, 9) if table_row.new.min_value is not None else None,
            round(table_row.new.max_value, 9) if table_row.new.max_value is not None else None,
            table_row.old.is_radius,
            table_row.old.is_diameter,
            table_row.old.is_chamfer,
            table_row.old.is_angle,
        )
        groups.setdefault(key, []).append(index)

    def make_candidate_list(
        candidates: list[MatchCandidate],
        limit: int = 20,
    ) -> list[MatchCandidate]:
        return candidates[:limit]

    def assign_candidates(
        indices: list[int],
        candidates: list[MatchCandidate],
        status: str,
    ) -> list[int]:
        assigned: list[int] = []
        for table_index, candidate in zip(indices, candidates):
            if candidate.drawing_index in used_drawing_indices:
                continue
            used_drawing_indices.add(candidate.drawing_index)
            results[table_index] = MatchResult(
                table_index=table_index,
                excel_row=table_rows[table_index].row,
                drawing_index=candidate.drawing_index,
                status=status,
                message=f"candidate score={candidate.score:.6f}",
                candidates=[candidate],
            )
            assigned.append(table_index)
        return assigned

    for _, table_indices in groups.items():
        valid_indices: list[int] = []
        for table_index in table_indices:
            table_row = table_rows[table_index]

            # Строки, отброшенные парсером (материал, шероховатость, служба),
            # НЕ сопоставляем и не превращаем в цели.
            if getattr(table_row, "parse_status", "ok") != "ok":
                results[table_index] = MatchResult(
                    table_index=table_index,
                    excel_row=table_row.row,
                    drawing_index=None,
                    status=table_row.parse_status,
                    message=table_row.parse_message or "row skipped by parser",
                    candidates=[],
                )
                continue

            if table_row.old.nominal is None:
                results[table_index] = MatchResult(
                    table_index=table_index,
                    excel_row=table_row.row,
                    drawing_index=None,
                    status="skipped_invalid",
                    message="old nominal is not parsed",
                    candidates=[],
                )
            else:
                valid_indices.append(table_index)

        if not valid_indices:
            continue

        first_row = table_rows[valid_indices[0]]

        # Проход 1: точное совпадение по виду
        exact_view_candidates = _find_candidates(
            first_row,
            drawing_dims,
            used_drawing_indices,
            tol_mm,
            require_view=True,
            needed_count=len(valid_indices),
        )

        candidates = exact_view_candidates

        # Если не хватает кандидатов, добавляем из fallback (без фильтра вида)
        if len(candidates) < len(valid_indices):
            fallback_candidates = _find_candidates(
                first_row,
                drawing_dims,
                used_drawing_indices,
                tol_mm,
                require_view=False,
                needed_count=len(valid_indices),
            )
            existing = {c.drawing_index for c in candidates}
            candidates.extend(
                c for c in fallback_candidates
                if c.drawing_index not in existing
            )

        if exact_view_candidates:
            base_status = "matched_exact_view"
        else:
            base_status = "matched_fallback"

        if not candidates:
            for table_index in valid_indices:
                results[table_index] = MatchResult(
                    table_index=table_index,
                    excel_row=table_rows[table_index].row,
                    drawing_index=None,
                    status="not_found",
                    message="no candidates",
                    candidates=[],
                )
            continue

        # Одна строка
        if len(valid_indices) == 1:
            table_index = valid_indices[0]

            if len(candidates) == 1:
                assign_candidates(valid_indices, candidates, base_status)
            else:
                if auto_resolve_ambiguous:
                    assign_candidates(valid_indices, candidates, "ambiguous_resolved")
                else:
                    results[table_index] = MatchResult(
                        table_index=table_index,
                        excel_row=table_rows[table_index].row,
                        drawing_index=None,
                        status="unresolved",
                        message=f"{len(candidates)} candidates",
                        candidates=make_candidate_list(candidates),
                    )
            continue

        # Группа одинаковых строк
        if len(candidates) >= len(valid_indices):
            assign_candidates(
                valid_indices,
                candidates,
                "ambiguous_resolved" if len(candidates) > 1 else base_status,
            )
            continue

        if len(valid_indices) >= len(candidates):
            assigned = assign_candidates(
                valid_indices,
                candidates,
                "ambiguous_resolved",
            )
            unassigned = [i for i in valid_indices if i not in assigned]
            for table_index in unassigned:
                results[table_index] = MatchResult(
                    table_index=table_index,
                    excel_row=table_rows[table_index].row,
                    drawing_index=None,
                    status="unresolved",
                    message="not enough candidates for identical rows",
                    candidates=make_candidate_list(candidates),
                )
            continue

        if auto_resolve_ambiguous:
            assigned = assign_candidates(
                valid_indices,
                candidates,
                "ambiguous_resolved",
            )
            unassigned = [i for i in valid_indices if i not in assigned]
            for table_index in unassigned:
                results[table_index] = MatchResult(
                    table_index=table_index,
                    excel_row=table_rows[table_index].row,
                    drawing_index=None,
                    status="unresolved",
                    message="not enough candidates even with auto resolve",
                    candidates=make_candidate_list(candidates),
                )
            continue

        for table_index in valid_indices:
            results[table_index] = MatchResult(
                table_index=table_index,
                excel_row=table_rows[table_index].row,
                drawing_index=None,
                status="unresolved",
                message=f"{len(candidates)} candidates for identical group",
                candidates=make_candidate_list(candidates),
            )

    # Заполняем остаток
    final_results: list[MatchResult] = []
    for index, item in enumerate(results):
        if item is None:
            final_results.append(MatchResult(
                table_index=index,
                excel_row=table_rows[index].row if index < len(table_rows) else -1,
                drawing_index=None,
                status="not_processed",
                message="internal error",
                candidates=[],
            ))
        else:
            final_results.append(item)

    return final_results


# ============================================================
# Сериализация для отладки
# ============================================================

def _to_jsonable(value: Any) -> Any:
    if isinstance(value, DrawingDimension):
        return value.to_dict()

    if isinstance(value, (TableRow, ValueInfo, MatchResult, MatchCandidate)):
        return asdict(value)

    if isinstance(value, list):
        return [_to_jsonable(item) for item in value]

    if isinstance(value, dict):
        return {key: _to_jsonable(val) for key, val in value.items()}

    if isinstance(value, Path):
        return str(value)

    return value


def dump_debug_json(
    table_rows: Sequence[TableRow],
    drawing_dims: Sequence[DrawingDimension],
    match_results: Sequence[MatchResult],
    out_path: str | Path,
) -> None:
    import json

    payload = {
        "table": _to_jsonable(table_rows),
        "drawing": _to_jsonable(drawing_dims),
        "matches": _to_jsonable(match_results),
    }

    Path(out_path).write_text(
        json.dumps(payload, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


# ============================================================
# CLI для автономной отладки
# ============================================================

def main() -> int:
    import argparse
    import traceback

    parser = argparse.ArgumentParser(
        description="Отладка парсинга таблицы, чтения чертежа и сопоставления размеров."
    )
    parser.add_argument("--table", required=True, help="Путь к .xlsx/.csv таблице")
    parser.add_argument("--sheet", default=None, help="Имя листа Excel")
    parser.add_argument("--drawing", default=None, help="Путь к .idw чертежу")
    parser.add_argument("--visible", action="store_true", help="Показывать Inventor")
    parser.add_argument("--tol", type=float, default=0.02, help="Допуск сопоставления, мм")
    parser.add_argument("--auto-resolve", action="store_true", help="Авто-разрешение неоднозначностей")
    parser.add_argument("--default-range", type=float, default=0.1, help="Искусственный диапазон")
    parser.add_argument("--out", default=None, help="Путь к JSON для сохранения результата")

    args = parser.parse_args()

    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
    )

    table_path = Path(args.table)
    table_rows = process_table(table_path, args.sheet, args.default_range)

    print(f"Прочитано строк таблицы: {len(table_rows)}")

    for row in table_rows[:20]:
        print(
            f"  row {row.row}: old={row.old.nominal} new={row.new.nominal} "
            f"unit={row.unit} view={row.view_name!r} "
            f"range={row.has_explicit_range} radius={row.old.is_radius} "
            f"diameter={row.old.is_diameter} angle={row.unit == 'deg'}"
        )

    drawing_dims: list[DrawingDimension] = []

    if args.drawing:
        drawing_path = Path(args.drawing)
        drawing_dims = process_drawing(drawing_path, visible=args.visible)

        print(f"Прочитано размеров чертежа: {len(drawing_dims)}")

        for dim in drawing_dims[:30]:
            print(
                f"  [{dim.index}] value={dim.value:g} {dim.unit}, "
                f"text={dim.text!r}, view={dim.view_name!r}, "
                f"R={dim.is_radius}, Ø={dim.is_diameter}, ang={dim.is_angle}"
            )

    match_results: list[MatchResult] = []

    if drawing_dims:
        match_results = match_table_and_drawing(
            table_rows,
            drawing_dims,
            tol_mm=args.tol,
            auto_resolve_ambiguous=args.auto_resolve,
        )

        status_count: dict[str, int] = {}
        for result in match_results:
            status_count[result.status] = status_count.get(result.status, 0) + 1

        print("Результаты сопоставления:")
        for status, count in sorted(status_count.items()):
            print(f"  {status}: {count}")

        for result in match_results:
            if result.status in {"matched_exact_view", "matched_fallback", "ambiguous_resolved"}:
                print(
                    f"  Excel row {result.excel_row} -> drawing index {result.drawing_index} "
                    f"({result.status})"
                )
            else:
                print(
                    f"  Excel row {result.excel_row} -> {result.status}: {result.message}"
                )

    if args.out:
        dump_debug_json(table_rows, drawing_dims, match_results, args.out)
        print(f"Отладочный JSON сохранён: {args.out}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())