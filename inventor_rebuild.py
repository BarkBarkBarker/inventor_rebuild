"""Update a copied Inventor part from drawing dimensions and an Excel change table.

The program deliberately works on a copy of the IPT.  The IDW is copied to a
temporary/output folder as well, because a drawing opened against the original
part cannot be used as a live sensor for the copied part.

Supported change-table shapes:
  * columns old/new (also: было/стало, old_value/new_value, исходный/новый);
  * columns "Размер по чертежу" and "Факт. размер Xсред" (or equivalent);
  * columns "Размер по чертежу" and "Новый размер" (or equivalent).

The measurement-card format uses the nominal drawing value as ``old`` and the
actual mean value as ``new``.  For a measured range (``3,6 ... 3,65``) the
arithmetic mean is used.
"""

from __future__ import annotations

import argparse
import csv
import json
import logging
import math
import re
import shutil
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterable, Iterator, Sequence
import pythoncom
import win32com.client
import numpy as np


ROOT = Path(__file__).resolve().parent
MODEL_DIR = ROOT / "Модели"


class ModelIntegrityError(RuntimeError):
    """Raised when a drawing dimension loses its model association."""


@dataclass(frozen=True)
class Change:
    old_mm: float
    new_mm: float
    row: int
    label: str = ""
    old_text: str = ""
    new_text: str = ""
    new_min_mm: float | None = None
    new_max_mm: float | None = None
    unit: str = "mm"
    view_name: str = "" 
    has_explicit_range: bool = True  


def com_get_prop(obj: Any, name: str) -> Any:
    """Надёжное получение свойства COM-объекта (работает с late binding)."""
    # Обычный getattr
    try:
        val = getattr(obj, name)
        if val is not None:
            return val
    except Exception:
        pass
    # Через Invoke
    try:
        oleobj = obj._oleobj_
        dispid = oleobj.GetIDsOfNames(name)
        return oleobj.Invoke(dispid, 0, pythoncom.DISPATCH_PROPERTYGET, 1)
    except Exception:
        pass
    return None


def text(value: Any) -> str:
    return "" if value is None else str(value).strip()


def normalize_header(value: Any) -> str:
    s = text(value).lower().replace("ё", "е")
    s = re.sub(r"\s+", " ", s)
    return s.strip()


def parse_mm(value: Any, average_range: bool = False) -> float | None:
    """Parse a linear value; optionally average a measured min/max range."""
    if value is None:
        return None
    s = text(value).replace("−", "-")
    if not s:
        return None

    if s.strip() in ("-", "—", "–", ""):
        return None

    s = clean_annotation_text(s)

    if re.match(r"^\s*r\s*[aа]\s*[-+]?\d", s, re.I):
        return None

    s = re.sub(r"^\s*\d+\s*[ØOОo]\s*", "", s)
    s = re.sub(r"^\s*[ØOОo]\s*", "", s)

    if not re.match(r"^\s*(?:[-+]?\d|[rр]\s*(?:a|а)?\s*[-+]?\d)", s, re.I):
        return None
    if re.search(r"(?:°|deg|рад|rad|´|′)", s, re.I):
        return None

    if re.match(r"^\s*r(?:a|а)?\s*[-+]?\d", s, re.I):
        s = re.sub(r"^\s*r(?:a|а)?\s*", "", s, flags=re.I)

    chamfer_match = re.match(r"^\s*(\d+(?:[.,]\d+)?)\s*[x×х]\s*45", s, re.I)
    if chamfer_match:
        return float(chamfer_match.group(1).replace(",", "."))

    s = s.replace(",", ".")
    # ИСПРАВЛЕННЫЙ REGEX
    numbers = re.findall(r"[-+]?\d+(?:\.\d+)?", s)
    if not numbers:
        return None
    try:
        if average_range and len(numbers) >= 2:
            return (float(numbers[0]) + float(numbers[1])) / 2.0
        return float(numbers[0])
    except ValueError:
        return None


def parse_angle_deg(value: Any) -> float | None:
    s = text(value).replace(",", ".")
    if not s:
        return None

    # Пропуск пустых значений
    if s.strip() in ("-", "—", "–", ""):
        return None

    # Убираем служебные пометки
    s = clean_annotation_text(s)

    if not re.search(r"(?:°|deg|рад|rad|´|′|\d\s*[''])", s, re.I):
        return None

    # Формат: 19°50' или 0°24' или 4°40'
    deg_min_match = re.search(
        r"(\d+(?:\.\d+)?)\s*°\s*(\d+(?:\.\d+)?)?\s*['′´]?", s
    )
    if deg_min_match:
        degrees = float(deg_min_match.group(1))
        minutes = float(deg_min_match.group(2)) if deg_min_match.group(2) else 0.0
        return degrees + minutes / 60.0

    # Формат: только минуты — 48´, 30', 23′
    min_only = re.search(r"^(\d+(?:\.\d+)?)\s*['′´]$", s.strip())
    if min_only:
        return float(min_only.group(1)) / 60.0

    # Формат: только градусы — 45°, 2°
    deg_only = re.search(r"(\d+(?:\.\d+)?)\s*°", s)
    if deg_only:
        return float(deg_only.group(1))

    return None


def parse_measurement_range(value: Any, unit: str = "mm") -> tuple[float, float, float] | None:
    """Return (minimum, midpoint, maximum) for a measured Excel value."""
    if value is None:
        return None
    s = text(value).replace("−", "-").replace(",", ".")
    if not s:
        return None

    if s.strip() in ("-", "—", "–", ""):
        return None

    s = clean_annotation_text(s)

    if re.match(r"^\s*r\s*[aа]\s*[-+]?\d", s, re.I):
        return None

    # === УГЛОВЫЕ ЗНАЧЕНИЯ ===
    if unit == "deg" or re.search(r"(?:°|´|′)", s):
        angle_range_match = re.match(
            r"^\s*(\d+\s*°\s*\d*\s*['′´]?)\s*[-–—]\s*(\d+\s*°\s*\d*\s*['′´]?)\s*$", s
        )
        if angle_range_match:
            low = parse_angle_deg(angle_range_match.group(1))
            high = parse_angle_deg(angle_range_match.group(2))
            if low is not None and high is not None:
                low, high = sorted((low, high))
                return low, (low + high) / 2.0, high

        parts = re.split(r"\.\.\.|\.\.\|…", s)
        values = [parse_angle_deg(part) for part in parts]
        values = [item for item in values if item is not None]
        if len(values) >= 2:
            low, high = sorted(values[:2])
            return low, (low + high) / 2.0, high

        value_deg = parse_angle_deg(s)
        return (value_deg, value_deg, value_deg) if value_deg is not None else None

    # === ЛИНЕЙНЫЕ ЗНАЧЕНИЯ ===
    if re.search(r"(?:ra\s*\d|rа\s*\d)", s, re.I):
        return None

    s = re.sub(r"^\s*\d+\s*[ØOОo]\s*", "", s)
    s = re.sub(r"^\s*[ØOОo]\s*", "", s)

    if not re.match(r"^\s*(?:[-+]?\d|[rр]\s*(?:a|а)?\s*[-+]?\d)", s, re.I):
        return None

    if re.match(r"^\s*r(?:a|а)?\s*[-+]?\d", s, re.I):
        s = re.sub(r"^\s*r(?:a|а)?\s*", "", s, flags=re.I)

    chamfer_match = re.match(r"^\s*(\d+(?:\.\d+)?)\s*[x×х]\s*45", s, re.I)
    if chamfer_match:
        val = float(chamfer_match.group(1))
        return val, val, val

    # ИСПРАВЛЕННЫЙ REGEX: убрана альтернатива \.\d+
    numbers = re.findall(r"[-+]?\d+(?:\.\d+)?", s)
    if not numbers:
        return None
    values = [float(n) for n in numbers[:2]]

    if "±" in s and len(values) >= 2:
        center, tolerance = values[0], abs(values[1])
        return center - tolerance, center, center + tolerance

    if ("..." in s or ".." in s or "…" in s) and len(values) >= 2:
        low, high = sorted(values[:2])
        return low, (low + high) / 2.0, high

    if len(values) >= 2 and "+" not in s:
        range_match = re.match(
            r"^\s*(\d+(?:\.\d+)?)\s*[-–—]\s*(\d+(?:\.\d+)?)\s*$", s
        )
        if range_match:
            low = float(range_match.group(1))
            high = float(range_match.group(2))
            low, high = sorted((low, high))
            return low, (low + high) / 2.0, high

    return values[0], values[0], values[0]


def _find_column(headers: Sequence[str], names: set[str]) -> int | None:
    normalized = [normalize_header(h) for h in headers]
    for i, h in enumerate(normalized):
        if h in names:
            return i
    return None


def parse_rows(rows: Iterable[Sequence[Any]], default_range_mm: float = 0.0) -> list[Change]:
    rows = [list(row) for row in rows]
    for header_row, headers in enumerate(rows[:20]):
        old_col = _find_column(headers, {
            "old", "old value", "old_value", "было", "исходный размер",
            "размер по чертежу", "размер по чертежу, мм",
        })
        new_col = _find_column(headers, {
            "new", "new value", "new_value", "стало", "новый размер",
            "целевой размер", "измененный размер", "измененный размер, мм",
            "факт. размер xсред", "факт размер xсред", "факт. размер сред",
            "фактический размер", "факт размер",
        })
        # Колонка вида (может отсутствовать — обратная совместимость)
        view_col = _find_column(headers, {
            "вид", "распол.", "расположение", "view", "разрез", "сечение",
        })

        if old_col is None or new_col is None:
            continue

        changes: list[Change] = []
        for row_no, row in enumerate(rows[header_row + 1:], header_row + 2):
            old_raw = row[old_col] if old_col < len(row) else None
            new_raw = row[new_col] if new_col < len(row) else None
            view_raw = row[view_col] if view_col is not None and view_col < len(row) else None
            view_name = text(view_raw) if view_raw else ""

            unit = "deg" if parse_angle_deg(old_raw) is not None else "mm"
            old = parse_angle_deg(old_raw) if unit == "deg" else parse_mm(old_raw)
            measured_range = parse_measurement_range(new_raw, unit)
            new = measured_range[1] if measured_range else parse_mm(new_raw, average_range=True)

            if old is None and new is None:
                continue
            if old is None or new is None:
                continue
                raise ValueError(f"Строка {row_no}: нужны оба значения old/new")


            # Определяем, был ли явный диапазон в таблице
            new_text = text(new_raw)
            has_explicit_range = bool(re.search(r"\.\.\.|…|±", new_text))

            if measured_range:
                new_min, new_max = measured_range[0], measured_range[2]
            else:
                new_min, new_max = new, new

            # Если диапазона нет — создаём искусственный ± default_range_mm
            if not has_explicit_range and default_range_mm > 0:
                new_min = new - default_range_mm
                new_max = new + default_range_mm

            changes.append(Change(
                old, new, row_no,
                old_text=text(old_raw),
                new_text=new_text,
                new_min_mm=new_min,
                new_max_mm=new_max,
                unit=unit,
                view_name=view_name,
                has_explicit_range=has_explicit_range,
            ))
        print("\nПроверка изменений после парсинга:")
        for change in changes[:10]:
            print(f"  Строка {change.row}: old={change.old_mm}, new={change.new_mm}, "
                f"min={change.new_min_mm}, max={change.new_max_mm}, "
                f"old_text={change.old_text!r}, new_text={change.new_text!r}")
        if not changes:
            raise ValueError("Таблица содержит заголовки old/new, но не содержит строк изменений")
        return changes

    raise ValueError(
        "В Excel не найдены две колонки для сопоставления. Ожидаются old/new, "
        "было/стало или 'Размер по чертежу'/'Факт. размер Xсред'."
    )


def load_changes(path: Path, sheet: str | None = None, default_range_mm: float = 0.0) -> list[Change]:
    suffix = path.suffix.lower()
    if suffix == ".xlsx":
        return parse_excel(path, sheet, default_range_mm)
    if suffix in {".csv", ".txt"}:
        return parse_csv(path, default_range_mm)
    raise ValueError(f"Неподдерживаемый формат таблицы: {path.suffix}")


def parse_excel(path: Path, sheet: str | None = None, default_range_mm: float = 0.0) -> list[Change]:
    try:
        import openpyxl
    except ImportError as exc:
        raise RuntimeError("Для чтения .xlsx установите openpyxl") from exc
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ws = wb[sheet] if sheet else wb[wb.sheetnames[0]]
    return parse_rows(ws.iter_rows(values_only=True), default_range_mm)


def parse_csv(path: Path, default_range_mm: float = 0.0) -> list[Change]:
    with path.open("r", encoding="utf-8-sig", newline="") as f:
        sample = f.read(8192)
        f.seek(0)
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",;")
        except csv.Error:
            dialect = csv.excel
        return parse_rows(csv.reader(f, dialect), default_range_mm)


def first_file(folder: Path, pattern: str) -> Path | None:
    for candidate in sorted(folder.glob(pattern)):
        if not candidate.name.startswith("~$"):
            return candidate
    return None


def iter_collection(collection: Any) -> Iterator[Any]:
    if collection is None:
        return
    try:
        yield from collection
        return
    except Exception:
        pass
    try:
        for i in range(1, int(collection.Count) + 1):
            yield collection.Item(i)
    except Exception:
        return


def get(obj: Any, name: str, default: Any = None) -> Any:
    try:
        return getattr(obj, name)
    except Exception:
        return default


def dimension_display_text(dim: Any) -> str:
    """Read the visible dimension notation across Inventor API variants."""
    for value in (get(dim, "DisplayValue"), get(dim, "FormattedText")):
        if isinstance(value, str) and value.strip():
            return value.strip()
    dimension_text = get(dim, "Text")
    if isinstance(dimension_text, str) and dimension_text.strip():
        return dimension_text.strip()
    for value in (get(dimension_text, "Text"),
                  get(dimension_text, "FormattedText"),
                  get(dimension_text, "PlainText")):
        if isinstance(value, str) and value.strip():
            return value.strip()
    return ""


def inspect_com_object(obj: Any, names: Sequence[str] | None = None) -> dict[str, Any]:
    """Best-effort readable dump of a pywin32 COM object for notebook debugging."""
    if obj is None:
        return {"<none>": None}
    if names is None:
        try:
            names = sorted(name for name in dir(obj) if not name.startswith("_"))
        except Exception:
            names = []
    result = {}
    for name in names:
        try:
            value = getattr(obj, name)
            if isinstance(value, (str, int, float, bool, type(None))):
                result[name] = value
            else:
                result[name] = f"<{type(value).__name__}>"
        except Exception as exc:
            result[name] = f"<error: {exc}>"
    return result


def inspect_dimension(dim: Any) -> dict[str, Any]:
    """Dump a dimension and its tolerance/text subobjects."""
    result = {"dimension": inspect_com_object(dim)}
    for name in ("Text", "Tolerance", "ModelValue", "Value", "DisplayValue", "FormattedText"):
        value = get(dim, name)
        if name in ("Text", "Tolerance"):
            result[name] = inspect_com_object(value)
        else:
            result[name] = value
    return result


def dimension_tolerance_mm(dim: Any) -> tuple[float, float]:
    """Return absolute (upper, lower) tolerance values in millimetres."""
    tolerance = get(dim, "Tolerance")
    try:
        upper = abs(float(get(tolerance, "Upper", 0.0))) * 10.0
    except (TypeError, ValueError):
        upper = 0.0
    try:
        lower = abs(float(get(tolerance, "Lower", 0.0))) * 10.0
    except (TypeError, ValueError):
        lower = 0.0
    return round(upper, 6), round(lower, 6)


def apply_final_drawing_tolerances(
    drawing: Any,
    targets: Sequence[dict[str, Any]],
    final_values: Sequence[float],
) -> int:
    """Clear all drawing tolerances and apply only the Excel target ranges."""
    all_dimensions = drawing_dimensions(drawing)
    cleared = 0
    for record in all_dimensions:
        tolerance = get(record["dim"], "Tolerance")
        if tolerance is None:
            continue
        try:
            tolerance.SetToDefault()
            cleared += 1
        except Exception:
            logging.exception("Не удалось сбросить допуск размера %s", record.get("text", ""))

    applied = 0
    for target, nominal in zip(targets, final_values):
        # Пропускаем искусственные диапазоны (созданные из EPS_MM)
        if not target.get("has_explicit_range", True):
            continue

        low = float(target.get("target_min_mm", target["target_mm"]))
        high = float(target.get("target_max_mm", target["target_mm"]))
        if abs(high - low) < 1e-12:
            continue
        tolerance = get(target["dim"], "Tolerance")
        if tolerance is None:
            continue
        factor = math.pi / 180.0 if target.get("unit") == "deg" else 0.1
        upper_internal = (high - float(nominal)) * factor
        lower_internal = (low - float(nominal)) * factor
        tolerance.SetToDeviation(upper_internal, lower_internal)
        applied += 1
    logging.info(
        "Допуски итогового чертежа: сброшено=%s, нанесено по таблице=%s",
        cleared, applied,
    )
    return applied


def text_tolerance_mm(value: Any) -> tuple[float, float]:
    """Extract (lower_abs, upper_abs) tolerance from an Excel nominal cell.

    Поддерживает:
      ±0,3       → (0.3, 0.3)
      -0,5+0,7   → (0.5, 0.7)
      +0,7-0,5   → (0.5, 0.7)
      70+0,7     → (0.0, 0.7)
      3-0,2      → (0.2, 0.0)
    """
    s = text(value).replace(",", ".").replace("−", "-")

    # ±X
    match = re.search(r"±\s*(\d+(?:\.\d+)?)", s)
    if match:
        amount = float(match.group(1))
        return round(amount, 6), round(amount, 6)

    # -X+Y, +Y-X, +X, -X (односторонние)
    # Ищем паттерн после номинала
    # Убираем префиксы: Ø, R, число×
    cleaned = re.sub(r"^\s*\d+\s*[×x]?\s*", "", s)  # 4Ø7...
    cleaned = re.sub(r"^\s*[ØOОoR]\s*", "", cleaned)
    cleaned = re.sub(r"\*\*", "", cleaned)

    # Два отклонения: -0,5+0,7 или +0,7-0,5
    two_dev = re.findall(r"([-+]\s*\d+(?:\.\d+)?)", cleaned)
    if len(two_dev) >= 2:
        vals = [float(v.replace(" ", "")) for v in two_dev[:2]]
        lower = abs(min(vals))
        upper = abs(max(vals))
        return round(lower, 6), round(upper, 6)
    if len(two_dev) == 1:
        v = float(two_dev[0].replace(" ", ""))
        if v < 0:
            return round(abs(v), 6), 0.0
        else:
            return 0.0, round(v, 6)

    return 0.0, 0.0


def connect_inventor(visible: bool):
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    app = win32com.client.Dispatch("Inventor.Application")
    app.Visible = visible
    try:
        app.SilentOperation = True
    except Exception:
        pass
    return app


def connect_inventor_ensure(visible: bool):
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    try:
        app = win32com.client.gencache.EnsureDispatch("Inventor.Application")
    except Exception:
        app = win32com.client.Dispatch("Inventor.Application")
    app.Visible = visible
    try:
        app.SilentOperation = True
    except Exception:
        pass
    return app


def clean_annotation_text(s: str) -> str:
    """Убирает служебные пометки из текста размера."""
    s = re.sub(r"\s*\([^)]*\)", "", s)
    s = re.sub(r"\s*\bmax\b", "", s, flags=re.I)
    s = re.sub(r"\s*\bmin\b", "", s, flags=re.I)
    s = re.sub(r"\s*по контуру\b", "", s, flags=re.I)
    return s.strip()


def open_part_and_drawing(app, part_path: Path, drawing_path: Path):
    import win32com.client
    part = app.Documents.Open(str(part_path), True)
    drawing = app.Documents.Open(str(drawing_path), True)
    
    # Приводим к конкретным типам
    try:
        drawing = win32com.client.CastTo(drawing, "DrawingDocument")
    except Exception:
        pass
    try:
        part = win32com.client.CastTo(part, "PartDocument")
    except Exception:
        pass
    
    return part, drawing
    part = app.Documents.Open(str(part_path), True)
    drawing = app.Documents.Open(str(drawing_path), True)
    
    # Приводим к конкретным типам документов
    import win32com.client
    try:
        drawing = win32com.client.CastTo(drawing, "DrawingDocument")
    except Exception:
        pass
    try:
        part = win32com.client.CastTo(part, "PartDocument")
    except Exception:
        pass
    
    return part, drawing


def replace_drawing_reference(drawing: Any, original: Path, copied: Path) -> dict[str, int]:
    inspected = 0
    replaced = 0
    verified = 0

    logging.info("Ожидаемый оригинал: %s", original.resolve())
    logging.info("Целевая копия: %s", copied.resolve())

    # Имена файлов для сравнения (без пути)
    original_name = original.name.lower()
    copied_name = copied.name.lower()

    for sheet in iter_collection(get(drawing, "Sheets")):
        for view in iter_collection(get(sheet, "DrawingViews")):
            view_name = text(get(view, "Name", ""))
            descriptor = get(view, "ReferencedDocumentDescriptor")
            if descriptor is None:
                continue
            referenced_file = get(descriptor, "ReferencedFileDescriptor")
            if referenced_file is None:
                continue
            inspected += 1

            current_name = text(get(referenced_file, "FullFileName"))
            if not current_name:
                current_name = text(get(descriptor, "FullDocumentName"))

            logging.info("Вид %s: текущая ссылка = %r", view_name, current_name)

            if not current_name:
                continue

            # Сравниваем по имени файла (без пути)
            current_file_name = Path(current_name).name.lower()

            try:
                current_resolved = Path(current_name).resolve().as_posix().lower()
            except (OSError, ValueError):
                current_resolved = current_name.lower()

            original_resolved = original.resolve().as_posix().lower()
            copied_resolved = copied.resolve().as_posix().lower()

            if current_resolved == copied_resolved or current_file_name == copied_name:
                verified += 1
                logging.info("Вид %s: уже ссылается на копию", view_name)
            elif current_resolved == original_resolved or current_file_name == original_name:
                # Совпадение по полному пути ИЛИ по имени файла
                try:
                    referenced_file.ReplaceReference(str(copied.resolve()))
                    replaced += 1
                    logging.info("Вид %s: ссылка заменена на копию", view_name)
                except Exception as e:
                    logging.error("Вид %s: ошибка замены ссылки: %s", view_name, e)
            else:
                logging.warning(
                    "Вид %s: ссылка не совпадает ни с оригиналом, ни с копией. "
                    "current=%s, original=%s",
                    view_name, current_resolved, original_resolved,
                )

    logging.info(
        "Ссылки чертежа: проверено=%s, заменено=%s, подтверждено на updated-модель=%s",
        inspected, replaced, verified,
    )
    return {"inspected": inspected, "replaced": replaced, "verified": verified}
                
    
    # Финальная проверка
    for sheet in iter_collection(get(drawing, "Sheets")):
        for view in iter_collection(get(sheet, "DrawingViews")):
            descriptor = get(view, "ReferencedDocumentDescriptor")
            if descriptor is None:
                continue
            referenced_file = get(descriptor, "ReferencedFileDescriptor")
            if referenced_file is None:
                continue
            final_name = text(get(referenced_file, "FullFileName"))
            if final_name and Path(final_name).resolve().as_posix().lower() == copied.resolve().as_posix().lower():
                pass  # уже посчитано
    
    logging.info(
        "Ссылки чертежа: проверено=%s, заменено=%s, подтверждено на updated-модель=%s",
        inspected, replaced, verified,
    )
    return {"inspected": inspected, "replaced": replaced, "verified": verified}


def all_part_parameters(part: Any, dimensions: Sequence[dict[str, Any]] | None = None) -> list[dict[str, Any]]:
    result = []
    params = get(get(part, "ComponentDefinition"), "Parameters")
    if params is None:
        return result
    groups = []
    for group_name in ("UserParameters", "ModelParameters"):
        groups.extend(list(iter_collection(get(params, group_name))))
    parameter_names = {
        text(get(parameter, "Name", ""))
        for parameter in groups
        if text(get(parameter, "Name", ""))
    }
    linked_parameters = []
    for p in groups:
        name = text(get(p, "Name", "Unnamed"))
        expr = text(get(p, "Expression"))
        if not expr or not bool(get(p, "IsModifiable", True)):
            continue
        references = [
            other_name for other_name in parameter_names
            if other_name != name
            and re.search(rf"(?<![\w]){re.escape(other_name)}(?![\w])", expr, re.I)
        ]
        if references:
            linked_parameters.append((name, references, expr))
            continue
        try:
            value = float(p.Value)
        except Exception:
            continue
        if not math.isfinite(value):
            continue
        unit = "deg" if re.search(r"deg|rad|°|град|радиан|′|\"|min", expr, re.I) else "mm"
        result.append({"param": p, "name": name,
                       "expression": expr, "value_cm": value,
                       "unit": unit})
    if linked_parameters:
        logging.info(
            "Зависимые параметры исключены из решения: %s",
            "; ".join(
                f"{name} -> {', '.join(references)} ({expression})"
                for name, references, expression in linked_parameters
            ),
        )
    if dimensions:
        for record in result:
            factor = 180.0 / math.pi if record.get("unit") == "deg" else 10.0
            value_mm = record["value_cm"] * factor
            drawing_values = [
                float(d["value_mm"]) for d in dimensions
                if d.get("unit", "mm") == record.get("unit", "mm")
            ]
            if not drawing_values:
                record["priority_distance_mm"] = float("inf")
                continue
            distance = min(
                abs(value_mm - drawing_value) for drawing_value in drawing_values
            )
            record["priority_distance_mm"] = 0.0 if distance < 1e-9 else distance
        result.sort(key=lambda record: (record["priority_distance_mm"], record["name"]))
    return result


def collect_taper_parameters(part: Any) -> set[str]:
    """Собрать имена параметров конусности из всех фич модели."""
    taper_names: set[str] = set()
    comp_def = get(part, "ComponentDefinition")
    if comp_def is None:
        return taper_names
    
    features = get(comp_def, "Features")
    if features is None:
        return taper_names
    
    for feature in iter_collection(features):
        for attr_name in ("TaperAngle", "TaperAngle1", "TaperAngle2", 
                          "TaperAngleLeft", "TaperAngleRight"):
            taper_param = get(feature, attr_name)
            if taper_param is not None:
                param_name = text(get(taper_param, "Name"))
                if param_name:
                    taper_names.add(param_name)
                    logging.debug(
                        "Найден параметр конусности: %s (фича: %s)",
                        param_name, text(get(feature, "Name", "Unknown")),
                    )
    
    params = get(comp_def, "Parameters")
    if params is not None:
        for group_name in ("UserParameters", "ModelParameters"):
            for p in iter_collection(get(params, group_name)):
                name = text(get(p, "Name", ""))
                expr = text(get(p, "Expression", ""))
                if re.search(r"град|deg|rad|°", expr, re.I):
                    try:
                        value = float(get(p, "Value", 1.0))
                        if abs(value) < 1e-10:
                            if re.search(r"taper|конус|конусн|уклон", name, re.I):
                                taper_names.add(name)
                    except (TypeError, ValueError):
                        pass
    
    if taper_names:
        logging.info(
            "Параметры конусности исключены из варьирования: %s",
            ", ".join(sorted(taper_names)),
        )
    return taper_names


def param_mm(record: dict[str, Any]) -> float:
    factor = 180.0 / math.pi if record.get("unit") == "deg" else 10.0
    try:
        return float(record["param"].Value) * factor
    except Exception:
        expr = text(get(record["param"], "Expression"))
        parsed = parse_angle_deg(expr) if record.get("unit") == "deg" else parse_mm(expr)
        if parsed is not None:
            return float(parsed)
        raise


def set_param_mm(record: dict[str, Any], value_mm: float) -> None:
    unit = "deg" if record.get("unit") == "deg" else "mm"
    record["param"].Expression = f"{value_mm:.9f} {unit}"


def drawing_dimensions(drawing: Any) -> list[dict[str, Any]]:
    result = []
    seen_keys: set[tuple] = set()  # Для дедупликации

    for sheet in iter_collection(get(drawing, "Sheets")):
        sheet_name = text(get(sheet, "Name", "Sheet"))

        all_dims = []
        for dim_coll_name in ("DrawingDimensions", "GeneralDimensions"):
            all_dims.extend(iter_collection(get(sheet, dim_coll_name)))

        # Дедупликация по COM-идентификатору, а не по значению
        seen_ids: set[int] = set()
        for dim in all_dims:
            try:
                dim_id = id(dim._oleobj_)
            except Exception:
                dim_id = id(dim)
            if dim_id in seen_ids:
                continue
            seen_ids.add(dim_id)
            
            view_name = _get_dim_view_name(dim)
            record = _build_dim_record(dim, sheet_name, view_name)
            if record is not None:
                record["source_index"] = len(result)
                result.append(record)

    

    return result


def _get_sheet_views_bounds(sheet: Any) -> list[dict]:
    """Кэшируемый сбор границ видов листа."""
    views_bounds = []
    for view in iter_collection(get(sheet, "DrawingViews")):
        vname = text(get(view, "Name", ""))
        bounds = _get_view_bounds(view)
        views_bounds.append({"name": vname, "bounds": bounds})
    return views_bounds


def _get_dim_view_name(dim: Any) -> str:
    try:
        dim_late = win32com.client.Dispatch(dim._oleobj_)
    except Exception:
        return ""
    
    intents = []
    for attr in ("Intent", "IntentOne", "IntentTwo"):
        try:
            intent = getattr(dim_late, attr)
            if intent is not None:
                intents.append(intent)
        except Exception:
            pass
    
    for intent in intents:
        try:
            geom = intent.Geometry
            if geom is None:
                continue
            parent = geom.Parent
            if parent is None:
                continue
            
            name = text(get(parent, "Name", ""))
            if name:
                return name
        except Exception:
            continue
    
    return ""


def _get_dim_position(dim: Any) -> tuple[float, float] | None:
    """Позиция текста размера на листе (см)."""
    text_obj = com_get_prop(dim, "Text")
    if text_obj is None:
        return None

    # Способ 1: Origin через Invoke
    try:
        origin = com_get_prop(text_obj, "Origin")
        if origin is not None:
            if callable(origin):
                origin = origin()
            if origin is not None:
                return (float(origin.X), float(origin.Y))
    except Exception:
        pass

    # Способ 2: RangeBox через Invoke
    try:
        rb = com_get_prop(text_obj, "RangeBox")
        if rb is not None:
            min_pt = com_get_prop(rb, "MinPoint")
            max_pt = com_get_prop(rb, "MaxPoint")
            if min_pt is not None and max_pt is not None:
                cx = (float(com_get_prop(min_pt, "X") or 0) +
                      float(com_get_prop(max_pt, "X") or 0)) / 2
                cy = (float(com_get_prop(min_pt, "Y") or 0) +
                      float(com_get_prop(max_pt, "Y") or 0)) / 2
                return (cx, cy)
    except Exception:
        pass

    return None


def _get_view_bounds(view: Any) -> tuple[float, float, float, float] | None:
    """Границы вида: (min_x, min_y, max_x, max_y)."""
    try:
        left = float(view.Left)
        top = float(view.Top)
        width = float(view.Width)
        height = float(view.Height)
        return (left, top - height, left + width, top)
    except (TypeError, ValueError, AttributeError):
        pass
    return None


def _find_dimension_view_by_position(dim: Any, views_bounds: list[dict]) -> str:
    """Определить вид по позиции текста размера."""
    pos = _get_dim_position(dim)
    if pos is None:
        return ""
    x, y = pos

    best_view = ""
    best_area = float('inf')
    for vb in views_bounds:
        bounds = vb["bounds"]
        if bounds is None:
            continue
        min_x, min_y, max_x, max_y = bounds
        margin = 0.5  # допуск 0.5 см
        if (min_x - margin) <= x <= (max_x + margin) and \
           (min_y - margin) <= y <= (max_y + margin):
            area = (max_x - min_x) * (max_y - min_y)
            if area < best_area:
                best_area = area
                best_view = vb["name"]
    return best_view


def _build_dim_record(dim: Any, sheet_name: str, view_name: str) -> dict[str, Any] | None:
    display = dimension_display_text(dim)
    value = get(dim, "ModelValue", None)
    if value is None:
        value = get(dim, "Value", None)
    
    # Фаски типа "0,5х45°" — линейные размеры
    is_chamfer = bool(re.match(r"^\s*\d+[.,]?\d*\s*[x×х]\s*45\s*°?", display, re.I))
    
    if is_chamfer:
        unit = "mm"
        # Берём первое число из текста (0,5)
        chamfer_match = re.match(r"^\s*(\d+[.,]?\d*)\s*[x×х]", display, re.I)
        if chamfer_match:
            value_mm = float(chamfer_match.group(1).replace(",", "."))
        else:
            try:
                value_mm = float(value) * 10.0
            except (TypeError, ValueError):
                return None
    else:
        unit = "deg" if re.search(r"deg|rad|°|´|′", display, re.I) else "mm"
    
    try:
        factor = 180.0 / math.pi if unit == "deg" else 10.0
        value_mm = float(value) * factor
    except (TypeError, ValueError):
        value_mm = parse_angle_deg(display) if unit == "deg" else parse_mm(display)
    if value_mm is None:
        return None
    return {
        "sheet": sheet_name,
        "dim": dim,
        "value_mm": float(value_mm),
        "text": display,
        "unit": unit,
        "view_name": view_name,
        "tolerance_mm": dimension_tolerance_mm(dim),
        "attached_initial": get(dim, "Attached", None),
        "model_value": get(dim, "ModelValue", None),
    }


def _find_dimension_view(dim: Any, views_info: list[dict]) -> str:
    """Определить имя вида, к которому относится размер."""
    # Способ 1: Parent напрямую
    parent = get(dim, "Parent")
    if parent is not None:
        # Проверяем, является ли parent DrawingView
        parent_type = text(get(parent, "Type", ""))
        parent_name = text(get(parent, "Name", ""))
        if parent_name and parent_name.lower() not in ("sheet", "лист"):
            return parent_name
    
    # Способ 2: Intent → Geometry →所属 View (через ReferencedEntity)
    intent = get(dim, "Intent")
    if intent is not None:
        geometry = get(intent, "Geometry")
        if geometry is not None:
            ref_entity = get(geometry, "ReferencedEntity")
            if ref_entity is not None:
                ref_view = get(ref_entity, "View")
                if ref_view is not None:
                    view_name = text(get(ref_view, "Name", ""))
                    if view_name:
                        return view_name
    
    # Способ 3: BoundingBox
    dim_pos = None
    # Пробуем разные способы получить позицию
    for attr_path in (
        lambda: get(get(dim, "Text"), "Position"),
        lambda: get(dim, "CenterText"),
    ):
        try:
            pos = attr_path()
            if pos is not None:
                dim_pos = pos
                break
        except Exception:
            continue
    
    if dim_pos is not None:
        try:
            x = float(get(dim_pos, "X", 0))
            y = float(get(dim_pos, "Y", 0))
        except (TypeError, ValueError):
            return ""
        
        best_view = ""
        best_area = float('inf')
        for vi in views_info:
            bbox = vi["bbox"]
            if bbox is None:
                continue
            try:
                min_pt = get(bbox, "MinPoint")
                max_pt = get(bbox, "MaxPoint")
                if min_pt is None or max_pt is None:
                    continue
                min_x = float(get(min_pt, "X", 0))
                min_y = float(get(min_pt, "Y", 0))
                max_x = float(get(max_pt, "X", 0))
                max_y = float(get(max_pt, "Y", 0))
                
                if min_x <= x <= max_x and min_y <= y <= max_y:
                    area = (max_x - min_x) * (max_y - min_y)
                    if area < best_area:  # Выбираем наименьший подходящий вид
                        best_area = area
                        best_view = vi["name"]
            except (TypeError, ValueError):
                continue
        return best_view
    
    return ""


def _extract_nominal_from_text(text_str: str) -> float | None:
    """Извлечь номинал из текста размера, отбросив допуски."""
    s = text(text_str).lower().replace(",", ".").replace("−", "-")
    s = clean_annotation_text(s)
    s = re.sub(r"^\s*\d+\s*[ØOОo]\s*", "", s)
    s = re.sub(r"^\s*[ØOОo]\s*", "", s)
    if re.match(r"^\s*r(?:a|а)?\s*[-+]?\d", s, re.I):
        s = re.sub(r"^\s*r(?:a|а)?\s*", "", s, flags=re.I)
    # Убираем допуски: +0.7, -0.5, ±0.3
    s = re.sub(r"[-+±]\s*\d+(?:\.\d+)?", "", s)
    numbers = re.findall(r"\d+(?:\.\d+)?", s)
    if numbers:
        return float(numbers[0])
    return None


def validate_measured_dimensions(
    dimensions, current_values, *,
    initial_values=None, reference_values=None,
    zero_tolerance=1e-6, min_significant_mm=0.02,
    collapse_ratio=0.08, jump_relative=0.85, jump_absolute_mm=5.0,
):
    broken = []
    for index, record in enumerate(dimensions):
        if index >= len(current_values):
            break
        label = f"#{index} {record.get('text', '')!r} on {record.get('sheet', '')}"
        
        attached_initial = record.get("attached_initial")
        attached_current = get(record["dim"], "Attached", None)
        if attached_initial is True and attached_current is False:
            broken.append(label)
            continue

        try:
            current = float(current_values[index])
        except (TypeError, ValueError):
            continue
        if not math.isfinite(current):
            broken.append(f"{label} (некорректное значение)")
            continue

        is_angle = record.get("unit") == "deg"
        
        initial = (
            float(initial_values[index])
            if initial_values is not None and index < len(initial_values)
            else None
        )
        reference = (
            float(reference_values[index])
            if reference_values is not None and index < len(reference_values)
            else None
        )

        # Нормализуем текущее значение относительно reference
        if is_angle and reference is not None:
            current = normalize_angle_flip(current, reference)
            current_values[index] = current  # Обновляем для консистентности

        for source_name, baseline in (("исходное", initial), ("эталонное", reference)):
            if baseline is None or abs(baseline) <= min_significant_mm:
                continue
            
            # Для углов нормализуем и baseline
            if is_angle:
                baseline = normalize_angle_flip(baseline, current)
            
            if abs(current) <= zero_tolerance:
                broken.append(f"{label} (схлопнулось в ноль: {source_name} {baseline:.6g} -> {current:.6g})")
                break
            if abs(current) < collapse_ratio * abs(baseline):
                broken.append(f"{label} (резкое схлопывание: {source_name} {baseline:.6g} -> {current:.6g})")
                break
            delta = abs(current - baseline)
            if (
                delta > max(jump_absolute_mm, jump_relative * abs(baseline))
                and abs(current) < collapse_ratio * abs(baseline)
            ):
                broken.append(f"{label} (резкий скачок: {source_name} {baseline:.6g} -> {current:.6g})")
                break
    return broken


def validate_drawing_dimensions(
    dimensions: Sequence[dict[str, Any]],
    current_values: np.ndarray | None = None,
    previous_values: np.ndarray | None = None,
    initial_values: np.ndarray | None = None,
) -> list[str]:
    """Backward-compatible wrapper around :func:`validate_measured_dimensions`."""
    if current_values is None:
        current_values = measure(dimensions)
    return validate_measured_dimensions(
        dimensions,
        current_values,
        initial_values=initial_values,
        reference_values=previous_values,
    )


def normalize_dimension_text(value: Any) -> str:
    """Normalize nominal dimension notation while retaining tolerances."""
    s = text(value).lower().replace("ё", "е")
    s = s.replace(",", ".").replace("−", "-")
    s = s.replace("х", "x").replace("Х", "x")

    # Убираем служебные пометки
    s = clean_annotation_text(s)

    # Убираем "Nместа" / "N мест"
    s = re.sub(r"\d+\s*места?\b", "", s)
    # Убираем префикс количества: 4Ø7 → Ø7, 2R0,5 → R0,5
    s = re.sub(r"^\d+\s*(?=[ØOОoRr])", "", s)
    # Нормализуем Ø и n к единому символу
    s = re.sub(r"[ØOОo]", "ø", s)
    s = re.sub(r"^n\s*(\d)", r"ø\1", s)
    # Убираем звёздочки
    s = s.replace("*", "")
    # Убираем "отв."
    s = re.sub(r"\d+\s*отв\.?", "", s)
    # Убираем Ra (шероховатость)
    s = re.sub(r"^\s*r\s*[aа]\s*\d+(?:\.\d+)?", "", s, flags=re.I)
    s = re.sub(r"<[^>]+>", "", s)
    s = re.sub(r"(?:\bmm\b|мм)", "", s)
    s = re.sub(r"\s+", "", s)
    return s


def match_changes(
    dimensions: Sequence[dict[str, Any]],
    changes: Sequence[Change],
    tol_mm: float,
    auto_resolve_ambiguous: bool = False, 
) -> tuple[list[dict[str, Any]], dict[int, str]]:
    used: set[int] = set()
    matches: list[dict[str, Any]] = []
    statuses: dict[int, str] = {}

    def change_key(change: Change) -> tuple[Any, ...]:
        return (
            change.unit,
            change.view_name,
            round(change.old_mm, 9),
            round(change.new_min_mm if change.new_min_mm is not None else change.new_mm, 9),
            round(change.new_max_mm if change.new_max_mm is not None else change.new_mm, 9),
        )
    # Проверяем, что все виды из таблицы существуют на чертеже
    drawing_views = {d.get("view_name", "") for d in dimensions}
    table_views = {c.view_name for c in changes if c.view_name}
    missing_views = table_views - {v for v in drawing_views if v}
    for mv in sorted(missing_views):
        # Проверяем через _views_match (А-А может соответствовать А)
        found = any(_views_match(dv, mv) for dv in drawing_views if dv)
        if not found:
            logging.warning("Вид %r из таблицы не найден на чертеже", mv)

    # Подсчёт одинаковых строк для каждого ключа
    key_counts: dict[tuple, int] = {}
    for change in changes:
        k = change_key(change)
        key_counts[k] = key_counts.get(k, 0) + 1

    def find_candidates(change: Change, ignore_view: bool = False) -> list[int]:
        pool = list(range(len(dimensions)))

        if not ignore_view and change.view_name:
            view_filtered = [
                i for i in pool
                if dimensions[i].get("view_name", "") not in ("", "Лист:1")
                and _views_match(dimensions[i].get("view_name", ""), change.view_name)
            ]
            if view_filtered:
                pool = view_filtered
            else:
                return []

        # Обязательный фильтр: R/Ø в таблице ↔ R/Ø на чертеже
        if change.old_text:
            norm_change = normalize_dimension_text(change.old_text)
            change_has_r_prefix = bool(re.match(r"^r", norm_change))
            filtered_pool = []
            for i in pool:
                norm_dim = normalize_dimension_text(dimensions[i].get("text", ""))
                dim_has_r_prefix = bool(re.match(r"^r", norm_dim))
                if change_has_r_prefix == dim_has_r_prefix:
                    filtered_pool.append(i)
            if filtered_pool:
                pool = filtered_pool

        # Фильтр по номиналу
        candidates = [
            i for i in pool
            if i not in used
            and dimensions[i].get("unit", "mm") == change.unit
            and abs(dimensions[i]["value_mm"] - change.old_mm) <= tol_mm
        ]

        # Fallback по тексту
        if not candidates and change.old_text:
            change_nominal = _extract_nominal_from_text(change.old_text)
            if change_nominal is not None:
                candidates = [
                    i for i in pool
                    if i not in used
                    and dimensions[i].get("unit", "mm") == change.unit
                    and abs(dimensions[i]["value_mm"] - change_nominal) <= max(tol_mm * 3, 0.1)
                ]

        # Фильтр по допускам
        if len(candidates) > 1:
            requested_tol = text_tolerance_mm(change.old_text)
            if requested_tol != (0.0, 0.0):
                tol_matches = [
                    i for i in candidates
                    if _tolerances_match(dimensions[i].get("tolerance_mm", (0.0, 0.0)), requested_tol)
                ]
                if tol_matches:
                    candidates = tol_matches

        return candidates

    def accept(change: Change, dim_index: int, status: str) -> None:
        used.add(dim_index)
        matches.append({"dimension_index": dim_index, "change": change})
        statuses[change.row] = status

    def is_part_of_group(change: Change) -> bool:
        """Проверить, является ли строка частью группы одинаковых."""
        return key_counts.get(change_key(change), 0) > 1

    def resolve(change: Change, candidates: list[int], base_status: str) -> None:
        if len(candidates) == 1:
            status = "ambiguous" if is_part_of_group(change) else base_status
            accept(change, candidates[0], status)
        elif len(candidates) > 1:
            # Неоднозначность: разрешаем если одинаковых строк >= кандидатов
            if is_part_of_group(change) and key_counts[change_key(change)] >= len(candidates):
                accept(change, candidates[0], "ambiguous")
                logging.warning(
                    "Неоднозначность строки Excel %s разрешена произвольно: "
                    "%s одинаковых строк (вид: %s)",
                    change.row, key_counts[change_key(change)], change.view_name or "-",
                )
            elif auto_resolve_ambiguous:
                # Разрешаем произвольно
                accept(change, candidates[0], "ambiguous")
                logging.warning(
                    "Неоднозначность строки Excel %s разрешена произвольно (auto): "
                    "кандидатов %s (вид: %s)",
                    change.row, len(candidates), change.view_name or "-",
                )
            else:
                statuses[change.row] = "unresolved"
                details = ", ".join(
                    f"{dimensions[i].get('text', '')} [{dimensions[i].get('view_name', '')}]"
                    for i in candidates
                )
                logging.warning(
                    "Пропуск строки Excel %s (вид %s): размер %s; кандидаты: %s",
                    change.row, change.view_name or "-",
                    change.old_text or f"{change.old_mm:g}", details,
                )
        else:
            statuses[change.row] = "not_found"
            logging.warning(
                "Пропуск строки Excel %s (вид %s): размер %s не найден на чертеже",
                change.row, change.view_name or "-",
                change.old_text or f"{change.old_mm:g}",
            )

    # === ПРОХОД 1: в указанных видах ===
    unmatched: list[Change] = []
    for change in changes:
        candidates = find_candidates(change, ignore_view=False)
        if candidates:
            resolve(change, candidates, "exact_view")
            if statuses.get(change.row) in ("unresolved", "not_found"):
                # Не удалось — попробуем во втором проходе
                if statuses[change.row] == "not_found":
                    unmatched.append(change)
                # unresolved не откладываем — кандидаты уже были
        else:
            unmatched.append(change)

    # === ПРОХОД 2: среди всех размеров ===
    for change in unmatched:
        if change.row in statuses and statuses[change.row] not in ("not_found",):
            continue
        candidates = find_candidates(change, ignore_view=True)
        resolve(change, candidates, "fallback_sheet")

    return matches, statuses


def _views_match(drawing_view: str, table_view: str) -> bool:
    """Сравнение имён видов чертежа и таблицы."""
    if not table_view:
        return True

    dv = drawing_view.lower().replace("ё", "е").strip()
    tv = table_view.lower().replace("ё", "е").strip()

    if not dv:
        return False

    # Точное совпадение
    if dv == tv:
        return True

    # Сечение "А-А" может быть "Разрез А-А", "Сечение А-А", "А-А" и т.п.
    if tv in dv or dv in tv:
        return True
    
    # Одна буква: вид "В" может быть записан как "Вид В", "View В"
    if len(tv) <= 2:
        if dv.startswith(tv) or dv.endswith(tv):
            return True

    return False


def _tolerances_match(
    drawing_tol: tuple[float, float],
    table_tol: tuple[float, float],
    eps: float = 0.005,
) -> bool:
    """Сравнение допусков. Учитывает возможный разный порядок (upper,lower) vs (lower,upper)."""
    d1, d2 = drawing_tol
    t1, t2 = table_tol
    # Прямое сравнение
    if abs(d1 - t1) <= eps and abs(d2 - t2) <= eps:
        return True
    # Перекрёстное сравнение (на случай разного порядка)
    if abs(d1 - t2) <= eps and abs(d2 - t1) <= eps:
        return True
    return False


def rebuild(app: Any, part: Any, drawing: Any) -> None:
    try:
        part.Update2(True)
    except Exception:
        part.Update()
    try:
        drawing.Update2(True)
    except Exception:
        drawing.Update()
    try:
        app.CommandManager.ControlDefinitions.Item("AppUpdateAllCmd").Execute()
    except Exception:
        pass


def reopen_clean_documents(app: Any, part: Any, drawing: Any,
                           output_part: Path, output_drawing: Path,
                           original_part: Path) -> tuple[Any, Any]:
    """Discard unsaved COM state and reopen the untouched copied files."""
    for doc in (drawing, part):
        try:
            doc.Close(True)
        except Exception:
            logging.exception("Не удалось закрыть документ Inventor при откате")
    clean_part, clean_drawing = open_part_and_drawing(app, output_part, output_drawing)
    replace_drawing_reference(clean_drawing, original_part, output_part)
    clean_drawing.Save()
    rebuild(app, clean_part, clean_drawing)
    return clean_part, clean_drawing


def measure(dimensions: Sequence[dict[str, Any]]) -> np.ndarray:
    values = []
    for d in dimensions:
        value = get(d["dim"], "ModelValue", None)
        if value is None:
            value = get(d["dim"], "Value", None)
        try:
            factor = 180.0 / math.pi if d.get("unit") == "deg" else 10.0
            values.append(float(value) * factor)
        except (TypeError, ValueError):
            display = dimension_display_text(d["dim"])
            fallback = parse_angle_deg(display) if d.get("unit") == "deg" else parse_mm(display)
            values.append(fallback if fallback is not None else np.nan)
    return np.asarray(values, dtype=float)


def solve_score(
    values: np.ndarray,
    target_values: np.ndarray,
    target_min_values: np.ndarray,
    target_max_values: np.ndarray,
    tolerance_mm: float,
) -> tuple[int, float, float, float]:
    """Lexicographic objective: in-range count, approach_penalty, weighted RMS, then violations.

    approach_penalty: взвешенная сумма расстояний от out-of-range размеров до их диапазонов.
    """
    in_range = 0
    weighted_sq = 0.0
    total_weight = 0.0
    max_violation = 0.0
    approach_penalty = 0.0
    for value, center, low, high in zip(
        values, target_values, target_min_values, target_max_values,
    ):
        width = max(float(high - low), tolerance_mm)
        weight = 1.0 / width
        if float(low) - tolerance_mm <= float(value) <= float(high) + tolerance_mm:
            in_range += 1
        else:
            if float(value) < float(low):
                min_distance = float(low) - float(value)
            else:
                min_distance = float(value) - float(high)
            approach_penalty += min_distance * weight
            max_violation = max(
                max_violation,
                max(float(low) - float(value), float(value) - float(high), 0.0),
            )
        weighted_sq += weight * (float(value) - float(center)) ** 2
        total_weight += weight
    weighted_rms = math.sqrt(weighted_sq / total_weight) if total_weight else 0.0
    return in_range, approach_penalty, weighted_rms, max_violation


def score_is_better(
    candidate: tuple[int, float, float, float],
    baseline: tuple[int, float, float, float],
) -> bool:
    """Higher in-range count wins; then lower approach_penalty; then lower weighted RMS; then lower violation."""
    if candidate[0] != baseline[0]:
        return candidate[0] > baseline[0]
    if not math.isclose(candidate[1], baseline[1], rel_tol=0.0, abs_tol=1e-9):
        return candidate[1] < baseline[1]
    if not math.isclose(candidate[2], baseline[2], rel_tol=0.0, abs_tol=1e-9):
        return candidate[2] < baseline[2]
    return candidate[3] < baseline[3]


def normalize_angle_flip(value_deg: float, reference_deg: float) -> float:
    """Нормализация углового перескока через 180°."""
    if abs(value_deg - reference_deg) > 45.0:
        flipped = 180.0 - value_deg
        if abs(flipped - reference_deg) < abs(value_deg - reference_deg):
            return flipped
    return value_deg


def row_priority_order(
    values: np.ndarray,
    target_min_values: np.ndarray,
    target_max_values: np.ndarray,
    tolerance_mm: float,
) -> list[int]:
    """Out-of-range rows first; within each group narrow ranges before wide ones."""
    priorities: list[tuple[int, float, int]] = []
    for index, (value, low, high) in enumerate(
        zip(values, target_min_values, target_max_values)
    ):
        in_range = float(low) - tolerance_mm <= float(value) <= float(high) + tolerance_mm
        width = max(float(high - low), tolerance_mm)
        priorities.append((0 if in_range else 1, width, index))
    priorities.sort(key=lambda item: (-item[0], item[1], item[2]))
    return [index for _, _, index in priorities]


def save_fail_documents(
    ir,
    part,
    drawing,
    output_part: Path,
    output_drawing: Path,
    original_part: Path,
    model_dir: Path,
) -> tuple[Path, Path]:
    fail_part = model_dir / f"{original_part.stem}_fail.ipt"
    fail_drawing = fail_part.with_suffix(".idw")

    # Если старые fail-файлы уже есть, пробуем удалить
    for p in (fail_part, fail_drawing):
        try:
            if p.exists():
                p.unlink()
        except Exception:
            logging.exception("Не удалось удалить старый файл: %s", p)

    # Сначала сохраняем текущее состояние в рабочие updated-файлы
    try:
        part.Save()
        drawing.Save()
    except Exception:
        logging.exception("Не удалось сохранить текущие документы перед fail-копией")

    # Сохраняем деталь как fail-копию
    try:
        part.SaveAs(str(fail_part), True)
        logging.info("Fail-деталь сохранена: %s", fail_part)
    except Exception:
        logging.exception("SaveAs fail-детали не удался, пробуем shutil.copy2")
        try:
            shutil.copy2(output_part, fail_part)
        except Exception:
            logging.exception("Не удалось скопировать fail-деталь")

    # Для чертежа желательно временно переключить ссылку на fail-деталь,
    # сохранить копию чертежа, затем вернуть ссылку обратно.
    try:
        ir.replace_drawing_reference(drawing, output_part, fail_part)

        try:
            drawing.SaveAs(str(fail_drawing), True)
            logging.info("Fail-чертёж сохранён: %s", fail_drawing)
        finally:
            try:
                ir.replace_drawing_reference(drawing, fail_part, output_part)
            except Exception:
                logging.exception("Не удалось вернуть ссылку чертежа на updated-деталь")

    except Exception:
        logging.exception(
            "Не удалось корректно сохранить fail-чертёж с заменой ссылки, "
            "делаем простую копию чертежа"
        )

        try:
            shutil.copy2(output_drawing, fail_drawing)
        except Exception:
            logging.exception("Не удалось скопировать fail-чертёж")

    return fail_part, fail_drawing


def build_local_blocks(
    jacobian: np.ndarray,
    active_columns: Sequence[int],
    row_order: Sequence[int],
    max_rows: int = 5,
    max_cols: int = 6,
    influence_threshold: float = 1e-8,
) -> list[dict[str, list[int]]]:
    """Build row-centric subsystems capturing coupled dimensions."""
    if not active_columns or not row_order:
        return []

    blocks: list[dict[str, list[int]]] = []
    used_rows: set[int] = set()

    for seed_row in row_order:
        if seed_row in used_rows:
            continue
        ranked_cols = sorted(
            active_columns,
            key=lambda col: abs(float(jacobian[seed_row, col])),
            reverse=True,
        )
        seed_cols = [
            col for col in ranked_cols[:max_cols]
            if abs(float(jacobian[seed_row, col])) >= influence_threshold
        ]
        if not seed_cols:
            continue

        block_rows = {seed_row}
        for col in seed_cols:
            for row in range(jacobian.shape[0]):
                if abs(float(jacobian[row, col])) >= influence_threshold:
                    block_rows.add(row)
        block_rows_list = sorted(block_rows)[:max_rows]

        block_cols = [
            col for col in active_columns
            if max(abs(float(jacobian[row, col])) for row in block_rows_list) >= influence_threshold
        ]
        block_cols = sorted(
            block_cols,
            key=lambda col: max(abs(float(jacobian[row, col])) for row in block_rows_list),
            reverse=True,
        )[:max_cols]
        if not block_rows_list or not block_cols:
            continue

        blocks.append({"rows": block_rows_list, "cols": block_cols})
        used_rows.update(block_rows_list)

    return blocks


def find_direct_pairs(jacobian: np.ndarray, current_values: np.ndarray,
                      parameters: Sequence[dict[str, Any]],
                      targets: Sequence[dict[str, Any]] | None = None,
                      target_units: Sequence[str] | None = None,
                      value_tolerance_mm: float = 0.02,
                      slope_tolerance: float = 0.20,
                      cross_influence_tolerance: float = 0.05) -> list[dict[str, Any]]:
    """Find one-to-one model/drawing pairs that behave like direct dimensions.
    
    Добавлена проверка конфликтов: если параметр влияет на другие размеры,
    которые уже в диапазоне, он помечается как конфликтующий.
    """
    candidates = []
    for row, drawing_value in enumerate(current_values):
        for column, record in enumerate(parameters):
            if target_units is not None and record.get("unit", "mm") != target_units[row]:
                continue
            parameter_value = param_mm(record)
            diagonal = float(jacobian[row, column])
            off_diagonal = np.delete(np.abs(jacobian[:, column]), row)
            cross = float(np.max(off_diagonal)) if len(off_diagonal) else 0.0
            if abs(parameter_value - drawing_value) > value_tolerance_mm:
                continue
            if abs(diagonal - 1.0) > slope_tolerance:
                continue
            
            # Проверяем конфликты с другими размерами
            conflicting_dims = []
            if targets is not None:
                for other_row in range(len(targets)):
                    if other_row == row:
                        continue
                    if abs(jacobian[other_row, column]) < 1e-6:
                        continue
                    other_target = targets[other_row]
                    other_current = float(current_values[other_row])
                    other_low = float(other_target.get("target_min_mm", other_target["target_mm"]))
                    other_high = float(other_target.get("target_max_mm", other_target["target_mm"]))
                    
                    in_range = other_low - value_tolerance_mm <= other_current <= other_high + value_tolerance_mm
                    if in_range:
                        margin_low = other_current - other_low
                        margin_high = other_high - other_current
                        min_margin = min(margin_low, margin_high)
                        range_width = max(other_high - other_low, 1e-9)
                        # Если запас мал (< 20% ширины диапазона), считаем конфликтующим
                        if min_margin < 0.2 * range_width:
                            conflicting_dims.append(other_row)
            
            score = (
                abs(parameter_value - drawing_value)
                + abs(diagonal - 1.0)
                + cross
                + len(conflicting_dims) * 10.0
            )
            candidates.append((score, row, column, diagonal, cross, conflicting_dims))

    pairs = []
    used_rows = set()
    used_columns = set()
    for score, row, column, diagonal, cross, conflicts in sorted(candidates):
        if row in used_rows or column in used_columns:
            continue
        used_rows.add(row)
        used_columns.add(column)
        pairs.append({
            "row": row,
            "column": column,
            "parameter": parameters[column]["name"],
            "diagonal": diagonal,
            "cross": cross,
            "score": score,
            "conflicts": conflicts,
        })
    return pairs


def diagnose_coupled_dimensions(
    problem_indices: list[int],
    jacobian: np.ndarray,
    parameters: list[dict[str, Any]],
    targets: list[dict[str, Any]],
    current_values: np.ndarray,
) -> None:
    """Расширенная диагностика с выявлением топологических конфликтов."""
    logging.info("=" * 80)
    logging.info("ДИАГНОСТИКА СВЯЗЕЙ ПРОБЛЕМНЫХ РАЗМЕРОВ")
    logging.info("=" * 80)
    
    for idx in problem_indices:
        target = targets[idx]
        current_val = float(current_values[idx])
        low = float(target.get("target_min_mm", target["target_mm"]))
        high = float(target.get("target_max_mm", target["target_mm"]))
        deficit = low - current_val if current_val < low else current_val - high
        
        logging.info(
            "Размер %d: %s (цель: %.3f, диапазон: [%.3f, %.3f], текущее: %.3f, дефицит: %.3f)",
            idx + 1,
            target.get("label", target.get("old_text", "")),
            target["target_mm"], low, high, current_val, deficit,
        )
        
        influences = [(abs(jacobian[idx, col]), col, parameters[col]["name"], float(jacobian[idx, col])) 
                      for col in range(len(parameters))]
        influences.sort(reverse=True)
        
        logging.info("  Влияющие параметры:")
        for influence, col, name, j_val in influences[:5]:
            if influence < 1e-10:
                break
            dependent_dims = [
                i for i in range(len(targets))
                if abs(jacobian[i, col]) > 1e-6
            ]
            in_range_count = sum(
                1 for i in dependent_dims
                if float(targets[i].get("target_min_mm", targets[i]["target_mm"])) - 0.02 <=
                   float(current_values[i]) <=
                   float(targets[i].get("target_max_mm", targets[i]["target_mm"])) + 0.02
            )
            logging.info(
                "    %s: J=%.6f (текущее: %.3f, влияет на %d размеров, %d в диапазоне)",
                name, j_val, param_mm(parameters[col]), len(dependent_dims), in_range_count,
            )
            
            for dep_idx in dependent_dims:
                if dep_idx == idx:
                    continue
                dep_target = targets[dep_idx]
                dep_current = float(current_values[dep_idx])
                dep_low = float(dep_target.get("target_min_mm", dep_target["target_mm"]))
                dep_high = float(dep_target.get("target_max_mm", dep_target["target_mm"]))
                in_range = dep_low - 0.02 <= dep_current <= dep_high + 0.02
                status = "в диапазоне" if in_range else "ВНЕ ДИАПАЗОНА"
                margin_low = dep_current - dep_low
                margin_high = dep_high - dep_current
                logging.info(
                    "      → Размер %d (%.3f): J=%.6f, текущее %.3f [%s], запас [-%.3f, +%.3f]",
                    dep_idx + 1, dep_target["target_mm"], jacobian[dep_idx, col],
                    dep_current, status, margin_low, margin_high,
                )
    
    logging.info("=" * 80)


def solve(
    app: Any,
    part: Any,
    drawing: Any,
    parameters: list[dict[str, Any]],
    targets: list[dict[str, Any]],
    eps_mm: float,
    max_iter: int,
    tolerance_mm: float,
    max_step_mm: float,
    output_part: Path | None = None,
    output_drawing: Path | None = None,
    original_part: Path | None = None,
    monitor_dimensions: Sequence[dict[str, Any]] | None = None,
    solve_report: dict[str, Any] | None = None,
    max_integrity_failures: int = 2,
    two_phase: bool = True,
    max_active_params: int = 30,
    iteration_callback=None,
) -> tuple[np.ndarray, Any, Any, list[dict[str, Any]]]:
    """
    two_phase=True  — быстрый режим: фаза 1 (прямые параметры без возмущений),
                      фаза 2 (Якоби только для оставшихся).
    two_phase=False — классический режим: полный Якоби каждую итерацию
                      с отбором релевантных параметров.
    """
    target_dims = targets
    dimension_records = list(monitor_dimensions or targets)
    direct_discovered_names: set[str] = set()
    fixed_parameter_names: set[str] = set()
    banned_parameter_names: set[str] = set()
    integrity_failure_counts: dict[str, int] = {}
    initial_parameter_expressions = {
        record["name"]: text(get(record["param"], "Expression"))
        for record in parameters
    }

    taper_parameter_names = collect_taper_parameters(part)
    for name in taper_parameter_names:
        if name not in banned_parameter_names:
            banned_parameter_names.add(name)
            fixed_parameter_names.add(name)
            logging.info("Параметр конусности %s заблокирован от изменений", name)

    polish_mode = False
    polish_no_improve_count = 0
    max_polish_no_improve = 3

    cached_jacobian: np.ndarray | None = None
    cached_param_expressions: dict[str, str] | None = None

    def start_transaction(name: str) -> Any:
        try:
            return app.TransactionManager.StartTransaction(part, name)
        except Exception as e:
            logging.error("Не удалось начать транзакцию %s: %s", name, e)
            return None

    def end_transaction(transaction: Any, commit: bool = True) -> bool:
        if transaction is None:
            return True
        try:
            if commit:
                transaction.End()
            else:
                transaction.Abort()
            return True
        except Exception as e:
            logging.error("Ошибка при завершении транзакции: %s", e)
            return False

    def is_variation_allowed(name: str) -> bool:
        return name not in fixed_parameter_names and name not in banned_parameter_names

    def ban_parameter(name: str, reason: str) -> None:
        if name in banned_parameter_names:
            return
        banned_parameter_names.add(name)
        fixed_parameter_names.add(name)
        expression = initial_parameter_expressions.get(name)
        if expression:
            for record in parameters:
                if record["name"] == name:
                    try:
                        record["param"].Expression = expression
                    except Exception:
                        logging.exception("Не удалось восстановить нестабильный параметр %s", name)
                    break
        logging.warning("Параметр %s исключён из варьирования: %s", name, reason)

    def record_integrity_failure(name: str | None, reason: str) -> None:
        if not name:
            return
        integrity_failure_counts[name] = integrity_failure_counts.get(name, 0) + 1
        if integrity_failure_counts[name] >= max_integrity_failures:
            ban_parameter(name, reason)

    def save_checkpoint() -> None:
        if output_part is None or output_drawing is None:
            return
        try:
            part.Save()
            drawing.Save()
            logging.info("Сохранена контрольная точка после принятого изменения")
        except Exception:
            logging.exception("Не удалось сохранить контрольную точку")

    def log_iteration_table(iteration: int, values: np.ndarray) -> None:
        logging.info("Текущее состояние после итерации %s:", iteration)
        logging.info("№ | Размер | Цель | Текущее | Ошибка | Статус")
        for index, (target, value) in enumerate(zip(targets, values), start=1):
            low = float(target.get("target_min_mm", target["target_mm"]))
            high = float(target.get("target_max_mm", target["target_mm"]))
            error = abs(float(value) - float(target["target_mm"]))
            status = "в диапазоне" if low - tolerance_mm <= value <= high + tolerance_mm else "вне диапазона"
            logging.info(
                "%s | %s | %.6g %s | %.6g %s | %.6g %s | %s",
                index, target.get("label", target.get("old_text", "")),
                target["target_mm"], "°" if target.get("unit") == "deg" else "мм",
                value, "°" if target.get("unit") == "deg" else "мм",
                error, "°" if target.get("unit") == "deg" else "мм", status,
            )

    def refresh_after_rollback() -> None:
        nonlocal part, drawing, parameters, dimension_records, last_good_all_values, cached_jacobian, cached_param_expressions
        dimension_records = drawing_dimensions(drawing)
        for target in targets:
            source_index = target.get("source_index")
            if source_index is not None and source_index < len(dimension_records):
                target["dim"] = dimension_records[source_index]["dim"]
        for record in dimension_records:
            source_index = record.get("source_index")
            if source_index is not None and source_index < len(dimension_records):
                record["dim"] = dimension_records[source_index]["dim"]
        parameters = all_part_parameters(part, dimension_records)
        rebuild(app, part, drawing)
        last_good_all_values = measure(dimension_records)
        cached_jacobian = None
        cached_param_expressions = None

    def parameter_by_name(name: str) -> dict[str, Any] | None:
        for record in parameters:
            if record["name"] == name:
                return record
        return None

    def parameter_column(name: str) -> int | None:
        for index, record in enumerate(parameters):
            if record["name"] == name:
                return index
        return None

    def current_expressions_by_name() -> dict[str, str]:
        return {
            record["name"]: text(get(record["param"], "Expression"))
            for record in parameters
        }

    target_values = np.asarray([x["target_mm"] for x in targets], dtype=float)
    target_min_values = np.asarray([
        x.get("target_min_mm", x["target_mm"]) for x in targets
    ], dtype=float)
    target_max_values = np.asarray([
        x.get("target_max_mm", x["target_mm"]) for x in targets
    ], dtype=float)
    base = measure(target_dims)
    if np.isnan(base).any():
        raise RuntimeError("Не удалось измерить все размеры чертежа")
    initial_all_values = measure(dimension_records)
    last_good_all_values = initial_all_values.copy()
    def _notify_iteration(stage: str, values: np.ndarray) -> None:
        arr = np.asarray(values, dtype=float)

        if solve_report is not None:
            try:
                solve_report.setdefault("iterations", []).append(
                    {
                        "stage": stage,
                        "values": arr.copy(),
                        "target_values": target_values.copy(),
                        "target_min_values": target_min_values.copy(),
                        "target_max_values": target_max_values.copy(),
                    }
                )
            except Exception:
                logging.exception("Не удалось сохранить итерацию в solve_report")

        if iteration_callback is not None:
            try:
                iteration_callback(stage, arr.copy(), targets)
            except Exception:
                logging.exception("Ошибка iteration_callback")

    _notify_iteration("00_initial", base)
    direct_parameter_by_row: dict[int, dict[str, Any]] = {}

    def current_score(values: np.ndarray) -> tuple[int, float, float, float]:
        return solve_score(
            values, target_values, target_min_values, target_max_values, tolerance_mm,
        )

    def finish(values: np.ndarray):
        values = np.asarray(values, dtype=float)

        restored = []

        for record in parameters:
            name = record["name"]

            if (
                name in fixed_parameter_names
                and name not in direct_discovered_names
                and name not in banned_parameter_names
                and name in initial_parameter_expressions
            ):
                try:
                    record["param"].Expression = initial_parameter_expressions[name]
                    restored.append(name)
                except Exception:
                    logging.exception(
                        "Не удалось восстановить фиксированный параметр %s",
                        name,
                    )

        if restored:
            rebuild(app, part, drawing)
            values = measure(target_dims)
            values = np.asarray(values, dtype=float)

            logging.info(
                "Восстановлены исходные значения фиксированных параметров: %s",
                ", ".join(restored),
            )

        try:
            notify = _notify_iteration
        except NameError:
            notify = None

        if callable(notify):
            try:
                notify("final", values)
            except Exception:
                logging.exception(
                    "Не удалось отправить финальное уведомление итерации"
                )

        if solve_report is not None:
            solve_report["initial_values"] = base.copy()
            solve_report["target_values"] = target_values.copy()
            solve_report["final_values"] = values.copy()
            solve_report["direct_by_row"] = dict(direct_parameter_by_row)
            solve_report["fixed_parameters"] = sorted(
                fixed_parameter_names
                - direct_discovered_names
                - banned_parameter_names
            )
            solve_report["banned_parameters"] = sorted(banned_parameter_names)

        return values, part, drawing, parameters

    def all_targets_in_range(values: np.ndarray) -> bool:
        return bool(np.all(values >= target_min_values - tolerance_mm)
                    and np.all(values <= target_max_values + tolerance_mm))

    def dimension_integrity_issues(
        reference_all_values: np.ndarray | None = None,
    ) -> list[str]:
        current_all_values = measure(dimension_records)
        return validate_measured_dimensions(
            dimension_records,
            current_all_values,
            initial_values=initial_all_values,
            reference_values=last_good_all_values if reference_all_values is None else reference_all_values,
        )

    def check_integrity(
        stage: str,
        suspect_param: str | None = None,
        reference_all_values: np.ndarray | None = None,
    ) -> bool:
        if output_part is None or output_drawing is None or original_part is None:
            return True
        broken = dimension_integrity_issues(reference_all_values)
        if broken:
            logging.error("Нарушена целостность размеров на этапе %s: %s", stage, "; ".join(broken))
            record_integrity_failure(
                suspect_param,
                f"модель ломается при изменении ({stage})",
            )
            return False
        return True

    def validate_and_save_checkpoint(stage: str) -> bool:
        nonlocal last_good_all_values
        if output_part is None or output_drawing is None:
            return True
        broken = dimension_integrity_issues(last_good_all_values)
        if broken:
            logging.error(
                "Контрольная точка не сохранена (%s): %s",
                stage, "; ".join(broken),
            )
            refresh_after_rollback()
            return False
        save_checkpoint()
        last_good_all_values = measure(dimension_records)
        return True

    def restore_expressions(expressions_by_name: dict[str, str]) -> None:
        for name, expression in expressions_by_name.items():
            record = parameter_by_name(name)
            if record is None or not is_variation_allowed(name):
                continue
            try:
                record["param"].Expression = expression
            except Exception:
                pass

    def identify_integrity_culprits(
        delta_by_name: dict[str, float],
        alpha: float,
        base_expressions: dict[str, str],
        stage: str,
        reference_all_values: np.ndarray | None = None,
    ) -> list[str]:
        culprits: list[str] = []
        significant = sorted(
            (
                (name, step)
                for name, step in delta_by_name.items()
                if is_variation_allowed(name) and abs(float(step)) >= 1e-9
            ),
            key=lambda item: abs(item[1]),
            reverse=True,
        )
        for name, step in significant:
            transaction = start_transaction(f"Проверка виновника {name}")
            try:
                restore_expressions(base_expressions)
                rebuild(app, part, drawing)
                record = parameter_by_name(name)
                if record is None:
                    end_transaction(transaction, commit=False)
                    continue
                set_param_mm(
                    record,
                    param_mm(record) + float(np.clip(alpha * step, -max_step_mm, max_step_mm)),
                )
                rebuild(app, part, drawing)
                broken = dimension_integrity_issues(reference_all_values)
                end_transaction(transaction, commit=False)
                if broken:
                    record_integrity_failure(
                        name,
                        f"модель ломается при одиночном шаге ({stage})",
                    )
                    culprits.append(name)
                else:
                    restore_expressions(base_expressions)
                    rebuild(app, part, drawing)
            except Exception as e:
                end_transaction(transaction, commit=False)
                logging.error("Ошибка при проверке виновника %s: %s", name, e)
        return culprits

    def select_relevant_parameters(max_params: int) -> set[str]:
        """Отобрать параметры, вероятнее всего влияющие на целевые размеры."""
        allowed = [p for p in parameters if is_variation_allowed(p["name"])]
        if len(allowed) <= max_params:
            return {p["name"] for p in allowed}

        target_vals = [t.get("value_mm", t["target_mm"]) for t in targets]
        scored = []
        for p in allowed:
            p_value = param_mm(p)
            min_dist = min(abs(p_value - tv) for tv in target_vals) if target_vals else float('inf')
            bonus = -100.0 if p.get("priority_distance_mm", float('inf')) < 1e-6 else 0.0
            scored.append((min_dist + bonus, p["name"]))

        scored.sort(key=lambda x: x[0])
        selected = {name for _, name in scored[:max_params]}
        logging.info(
            "Отобрано %s/%s параметров для варьирования",
            len(selected), len(allowed),
        )
        return selected

    def jacobian_is_still_valid() -> bool:
        if cached_jacobian is None or cached_param_expressions is None:
            return False
        return current_expressions_by_name() == cached_param_expressions

    def refresh_com_objects() -> None:
        """Быстрое обновление: переподключение к существующим COM-объектам."""
        import win32com.client
        for target in target_dims:
            try:
                target["dim"] = win32com.client.Dispatch(target["dim"]._oleobj_)
            except Exception:
                pass

    def refresh_com_objects_old() -> None:
        """Пересоздать COM-объекты размеров после обновления модели."""
        nonlocal target_dims, dimension_records
        try:
            fresh_all = drawing_dimensions(drawing)
        except Exception:
            return
        for target in target_dims:
            si = target.get("source_index")
            if si is not None and si < len(fresh_all):
                target["dim"] = fresh_all[si]["dim"]
        for record in dimension_records:
            si = record.get("source_index")
            if si is not None and si < len(fresh_all):
                record["dim"] = fresh_all[si]["dim"]

    

    def build_jacobian(
        current: np.ndarray,
        active_param_names: set[str],
        jacobian_reference_all: np.ndarray,
    ) -> tuple[np.ndarray, set[str]]:
        nonlocal cached_jacobian, cached_param_expressions
        nonlocal last_good_all_values, initial_all_values

        if jacobian_is_still_valid():
            logging.info("Якоби не изменился, используем кэш")
            return cached_jacobian, set()

        jacobian = np.zeros((len(targets), len(parameters)))
        perturbed_names: set[str] = set()  # НОВОЕ: реально возмущённые
        
        column_by_name = {record["name"]: index for index, record in enumerate(parameters)}
        allowed_names = [
            name for name in column_by_name
            if name in active_param_names and is_variation_allowed(name)
        ]
        total = len(allowed_names)
        logging.info("Построение Якоби: %s параметров...", total)

        for param_idx, name in enumerate(allowed_names):
            if (param_idx + 1) % 10 == 0 or param_idx == 0:
                logging.info("  Возмущение %s/%s: %s", param_idx + 1, total, name)

            record = parameter_by_name(name)
            if record is None:
                continue

            old_value = param_mm(record)
            column_valid = False
            perturbation = eps_mm

            transaction = start_transaction(f"Возмущение {name} eps={perturbation}")

            try:
                set_param_mm(record, old_value + perturbation)
                rebuild(app, part, drawing)
                refresh_com_objects()

                if not check_integrity(
                    f"возмущение параметра {name}, eps={perturbation:g}",
                    suspect_param=name,
                    reference_all_values=jacobian_reference_all,
                ):
                    end_transaction(transaction, commit=False)
                    refresh_com_objects()
                    try:
                        drawing.Update2(True)
                    except Exception:
                        pass

                    post_restore = measure(dimension_records)
                    still_broken = validate_measured_dimensions(
                        dimension_records, post_restore,
                        initial_values=initial_all_values,
                        reference_values=last_good_all_values,
                    )
                    if still_broken:
                        last_good_all_values = post_restore.copy()

                    ban_parameter(name, "нестабильность модели при возмущении")
                    continue

                perturbed = measure(target_dims)
                for i, t in enumerate(targets):
                    if t.get("unit") == "deg" and not np.isnan(perturbed[i]):
                        perturbed[i] = normalize_angle_flip(perturbed[i], current[i])

                max_change = float(np.max(np.abs(perturbed - current)))
                if max_change > 50.0:
                    end_transaction(transaction, commit=False)
                    refresh_com_objects()
                    continue

                end_transaction(transaction, commit=False)
                refresh_com_objects()

                if not np.isnan(perturbed).any():
                    column = parameter_column(name)
                    if column is not None:
                        jacobian[:, column] = (perturbed - current) / perturbation
                    column_valid = True
                    perturbed_names.add(name)  # НОВОЕ

            except Exception as e:
                end_transaction(transaction, commit=False)
                refresh_com_objects()
                logging.error("Ошибка при возмущении %s: %s", name, e)

            if not column_valid:
                logging.info("Столбец Якоби для %s пропущен", name)

        cached_jacobian = jacobian.copy()
        cached_param_expressions = current_expressions_by_name()
        return jacobian, perturbed_names  # НОВОЕ

    def try_apply_delta(
        delta_by_name: dict[str, float],
        baseline_values: np.ndarray,
        stage: str,
        active_names: Sequence[str] | None = None,
        reference_all_values: np.ndarray | None = None,
    ) -> tuple[bool, np.ndarray | None, float | None, tuple[int, float, float, float] | None]:
        nonlocal polish_mode
        if active_names is None:
            active_names = [
                name for name, step in delta_by_name.items()
                if is_variation_allowed(name) and abs(float(step)) >= 1e-9
            ]
        if not active_names:
            return False, None, None, None

        if reference_all_values is None:
            reference_all_values = measure(dimension_records)

        baseline_score = current_score(baseline_values)
        base_expressions = current_expressions_by_name()
        best_candidate: np.ndarray | None = None
        best_alpha: float | None = None
        best_score: tuple[int, float, float, float] | None = None

        for alpha in [1]:
            transaction = start_transaction(f"Пробный шаг alpha={alpha}")
            try:
                # === ВСТРОЕННЫЙ БЛОК: один rebuild вместо двух ===
                # Восстанавливаем все параметры к базовым значениям
                for name, expr in base_expressions.items():
                    record = parameter_by_name(name)
                    if record is None:
                        continue
                    try:
                        record["param"].Expression = expr
                    except Exception:
                        pass
                # Сразу применяем изменения для активных параметров
                for name in active_names:
                    record = parameter_by_name(name)
                    if record is None:
                        continue
                    set_param_mm(
                        record,
                        param_mm(record) + float(np.clip(alpha * delta_by_name[name], -max_step_mm, max_step_mm)),
                    )
                # Один rebuild вместо двух
                rebuild(app, part, drawing)
                refresh_com_objects()
                # === КОНЕЦ ВСТРОЕННОГО БЛОКА ===

                if not check_integrity(
                    f"{stage}, alpha={alpha:g}",
                    reference_all_values=reference_all_values,
                ):
                    end_transaction(transaction, commit=False)
                    refresh_com_objects()
                    continue

                candidate = measure(target_dims)
                if np.isnan(candidate).any():
                    end_transaction(transaction, commit=False)
                    continue

                if polish_mode and not all_targets_in_range(candidate):
                    end_transaction(transaction, commit=False)
                    continue

                candidate_score = current_score(candidate)
                if score_is_better(candidate_score, baseline_score):
                    if best_score is None or score_is_better(candidate_score, best_score):
                        best_candidate = candidate
                        best_alpha = alpha
                        best_score = candidate_score

                end_transaction(transaction, commit=False)
                refresh_com_objects()

            except Exception as e:
                end_transaction(transaction, commit=False)
                refresh_com_objects()
                logging.error("Ошибка в транзакции alpha=%s: %s", alpha, e)

        if best_candidate is None:
            # Восстанавливаем базовое состояние
            for name, expr in base_expressions.items():
                record = parameter_by_name(name)
                if record is None:
                    continue
                try:
                    record["param"].Expression = expr
                except Exception:
                    pass
            rebuild(app, part, drawing)
            refresh_com_objects()
            return False, None, None, None

        # Финальное применение лучшего alpha
        final_transaction = start_transaction(f"Финальное применение alpha={best_alpha}")
        try:
            # === Тот же блок для финального применения ===
            for name, expr in base_expressions.items():
                record = parameter_by_name(name)
                if record is None:
                    continue
                try:
                    record["param"].Expression = expr
                except Exception:
                    pass
            for name in active_names:
                record = parameter_by_name(name)
                if record is None:
                    continue
                set_param_mm(
                    record,
                    param_mm(record) + float(np.clip(best_alpha * delta_by_name[name], -max_step_mm, max_step_mm)),
                )
            rebuild(app, part, drawing)
            refresh_com_objects()
            # === КОНЕЦ БЛОКА ===

            if not check_integrity(
                f"{stage}, финальное применение alpha={best_alpha:g}",
                reference_all_values=reference_all_values,
            ):
                end_transaction(final_transaction, commit=False)
                # Восстанавливаем базовое состояние
                for name, expr in base_expressions.items():
                    record = parameter_by_name(name)
                    if record is None:
                        continue
                    try:
                        record["param"].Expression = expr
                    except Exception:
                        pass
                rebuild(app, part, drawing)
                refresh_com_objects()
                return False, None, None, None

            end_transaction(final_transaction, commit=True)
            return True, measure(target_dims), best_alpha, best_score

        except Exception as e:
            end_transaction(final_transaction, commit=False)
            logging.error("Ошибка при применении лучшего шага: %s", e)
            return False, None, None, None

    # ============================================================
    # ФАЗА 1 (только two_phase=True): прямые параметры без возмущений
    # ============================================================
    if two_phase:
        logging.info("=== ФАЗА 1: поиск прямых параметров по совпадению значений ===")
        current = measure(target_dims)
        phase1_applied = 0
        used_param_names: set[str] = set()

        for row_idx, target in enumerate(targets):
            target_val = target.get("value_mm", target["target_mm"])
            target_unit = target.get("unit", "mm")
            best_param = None
            best_dist = 0.05  # порог совпадения

            for p in parameters:
                if not is_variation_allowed(p["name"]):
                    continue
                if p["name"] in used_param_names:
                    continue
                if p.get("unit", "mm") != target_unit:
                    continue
                dist = abs(param_mm(p) - target_val)
                if dist < best_dist:
                    best_dist = dist
                    best_param = p

            if best_param is None:
                continue

            step = target_values[row_idx] - current[row_idx]
            if abs(step) < 1e-9:
                direct_discovered_names.add(best_param["name"])
                direct_parameter_by_row[row_idx] = {
                    "name": best_param["name"],
                    "model_start_mm": param_mm(best_param),
                    "model_final_mm": param_mm(best_param),
                }
                used_param_names.add(best_param["name"])
                continue

            transaction = start_transaction(f"Фаза1: {best_param['name']} -> размер {row_idx}")
            try:
                old_val = param_mm(best_param)
                set_param_mm(best_param, old_val + step)
                rebuild(app, part, drawing)

                if check_integrity(
                    f"фаза 1, параметр {best_param['name']}",
                    suspect_param=best_param["name"],
                    reference_all_values=last_good_all_values,
                ):
                    end_transaction(transaction, commit=True)
                    direct_discovered_names.add(best_param["name"])
                    direct_parameter_by_row[row_idx] = {
                        "name": best_param["name"],
                        "model_start_mm": old_val,
                        "model_final_mm": old_val + step,
                    }
                    used_param_names.add(best_param["name"])
                    phase1_applied += 1
                else:
                    end_transaction(transaction, commit=False)
            except Exception as e:
                end_transaction(transaction, commit=False)
                logging.error("Ошибка фазы 1 для %s: %s", best_param["name"], e)

        logging.info("Фаза 1 завершена: применено %s прямых параметров", phase1_applied)

        if phase1_applied > 0:
            if not validate_and_save_checkpoint("фаза 1"):
                current = measure(target_dims)

        current = measure(target_dims)
        _notify_iteration("phase1_result", current)
        if all_targets_in_range(current):
            logging.info("Все размеры в диапазонах после фазы 1")
            return finish(current)

    # ============================================================
    # ОСНОВНОЙ ЦИКЛ ИТЕРАЦИЙ
    # ============================================================
    logging.info("=== Основной цикл итераций (режим: %s) ===",
                 "двухфазный" if two_phase else "классический")

    for iteration in range(max_iter):
        current = measure(target_dims)
        residual = target_values - current
        iteration_start_score = current_score(current)

        _notify_iteration(f"{iteration + 1:02d}_start", current)

        if all_targets_in_range(current):
            if not polish_mode:
                polish_mode = True
                polish_no_improve_count = 0
                logging.info(
                    "Все размеры в диапазонах (итерация %s). Переход в режим полировки RMS.",
                    iteration + 1,
                )
        else:
            if polish_mode:
                polish_mode = False
                polish_no_improve_count = 0

        iteration_broken = dimension_integrity_issues(last_good_all_values)
        if iteration_broken:
            logging.error(
                "В начале итерации %s обнаружено повреждение размеров: %s",
                iteration + 1, "; ".join(iteration_broken),
            )
            refresh_after_rollback()
            current = measure(target_dims)
            residual = target_values - current
            continue

        # Отбор параметров и построение Якоби
        active_param_names = select_relevant_parameters(max_active_params)
        jacobian_reference_all = measure(dimension_records)
        jacobian, perturbed_names = build_jacobian(current, active_param_names, jacobian_reference_all)

        # Прямые пары (только в классическом режиме; в двухфазном они уже применены)
        if not two_phase:
            target_units = [target.get("unit", "mm") for target in targets]
            direct_pairs = [
                pair for pair in find_direct_pairs(jacobian, current, parameters, targets, target_units)
                if parameters[pair["column"]]["name"] not in direct_discovered_names
                and is_variation_allowed(parameters[pair["column"]]["name"])
            ]
            accepted_direct_names = set()
            direct_reference_all = measure(dimension_records)

            for pair in direct_pairs:
                record = parameters[pair["column"]]
                if record["name"] in accepted_direct_names:
                    continue

                if pair.get("conflicts"):
                    logging.info(
                        "Прямая пара %s пропущена: конфликты с размерами %s",
                        record["name"],
                        ", ".join(str(idx + 1) for idx in pair["conflicts"]),
                    )
                    continue

                row = pair["row"]
                step = (target_values[row] - current[row]) / pair["diagonal"]
                if abs(step) < 1e-9:
                    accepted_direct_names.add(record["name"])
                    direct_discovered_names.add(record["name"])
                    fixed_parameter_names.discard(record["name"])
                    direct_parameter_by_row[row] = {
                        "name": record["name"],
                        "model_start_mm": param_mm(record),
                        "model_final_mm": param_mm(record),
                    }
                    continue

                expressions_before = [text(get(item["param"], "Expression")) for item in parameters]
                current_before = current.copy()
                direct_applied = False

                for step_scale in (1.0, 0.5, 0.25):
                    transaction = start_transaction(f"Прямая пара {record['name']} scale={step_scale}")
                    try:
                        for item, expression in zip(parameters, expressions_before):
                            try:
                                item["param"].Expression = expression
                            except Exception:
                                pass
                        rebuild(app, part, drawing)
                        set_param_mm(record, param_mm(record) + float(step * step_scale))
                        rebuild(app, part, drawing)

                        if check_integrity(
                            f"прямая пара {record['name']}, итерация {iteration + 1}, scale={step_scale:g}",
                            suspect_param=record["name"],
                            reference_all_values=direct_reference_all,
                        ):
                            direct_applied = True
                            end_transaction(transaction, commit=True)
                            break
                        else:
                            end_transaction(transaction, commit=False)
                    except Exception as e:
                        end_transaction(transaction, commit=False)
                        logging.error("Ошибка при применении прямой пары %s: %s", record['name'], e)

                if not direct_applied:
                    restore_transaction = start_transaction(f"Восстановление после неудачной прямой пары {record['name']}")
                    try:
                        for item, expression in zip(parameters, expressions_before):
                            try:
                                item["param"].Expression = expression
                            except Exception:
                                pass
                        rebuild(app, part, drawing)
                        end_transaction(restore_transaction, commit=True)
                    except Exception as e:
                        end_transaction(restore_transaction, commit=False)
                        logging.error("Ошибка при восстановлении: %s", e)
                    logging.info("Прямая пара отклонена: %s, модель нестабильна", record["name"])
                    continue

                candidate = measure(target_dims)

                if polish_mode and not all_targets_in_range(candidate):
                    rollback_transaction = start_transaction(f"Откат прямой пары {record['name']} (полировка)")
                    try:
                        for item, expression in zip(parameters, expressions_before):
                            try:
                                item["param"].Expression = expression
                            except Exception:
                                pass
                        rebuild(app, part, drawing)
                        end_transaction(rollback_transaction, commit=True)
                    except Exception:
                        end_transaction(rollback_transaction, commit=False)
                    continue

                candidate_score = current_score(candidate)
                baseline_score = current_score(current_before)
                other_rows = np.delete(candidate - current_before, row)
                target_improved = score_is_better(candidate_score, baseline_score)
                other_impact = float(np.max(np.abs(other_rows))) if len(other_rows) else 0.0

                if target_improved:
                    current = candidate
                    accepted_direct_names.add(record["name"])
                    direct_discovered_names.add(record["name"])
                    fixed_parameter_names.discard(record["name"])
                    direct_parameter_by_row[row] = {
                        "name": record["name"],
                        "model_start_mm": param_mm(record) - float(step),
                        "model_final_mm": param_mm(record),
                    }
                    logging.info(
                        "Прямая пара принята: %s -> размер строки %s, шаг %.6f мм, "
                        "J=%.6f, изменение остальных=%.6f мм, in-range=%s/%s",
                        record["name"], row, float(step), pair["diagonal"], other_impact,
                        candidate_score[0], len(targets),
                    )
                else:
                    rollback_transaction = start_transaction(f"Откат прямой пары {record['name']}")
                    try:
                        for item, expression in zip(parameters, expressions_before):
                            try:
                                item["param"].Expression = expression
                            except Exception:
                                pass
                        rebuild(app, part, drawing)
                        end_transaction(rollback_transaction, commit=True)
                    except Exception as e:
                        end_transaction(rollback_transaction, commit=False)
                        logging.error("Ошибка при откате прямой пары: %s", e)
                    logging.info(
                        "Прямая пара отклонена: %s, улучшение=%s, изменение остальных=%.6f мм",
                        record["name"], target_improved, other_impact,
                    )

            if accepted_direct_names:
                residual = target_values - current
                logging.info(
                    "Принято прямых пар: %s; прямые параметры оставлены в остаточной задаче",
                    len(accepted_direct_names),
                )
                if all_targets_in_range(current) and not polish_mode:
                    polish_mode = True
                    polish_no_improve_count = 0
                    logging.info("Все размеры в диапазонах после прямых пар. Режим полировки.")
                if not validate_and_save_checkpoint(f"прямые пары, итерация {iteration + 1}"):
                    current = measure(target_dims)
                    residual = target_values - current
                continue

        # Фиксация неактивных параметров
        inactive_columns = [
            column for column in range(jacobian.shape[1])
            if (
                is_variation_allowed(parameters[column]["name"])
                and parameters[column]["name"] not in direct_discovered_names
                and parameters[column]["name"] in perturbed_names  # НОВОЕ
                and float(np.max(np.abs(jacobian[:, column]))) < 1e-8
            )
        ]
        newly_fixed = []
        for column in inactive_columns:
            name = parameters[column]["name"]
            if name not in fixed_parameter_names:
                fixed_parameter_names.add(name)
                newly_fixed.append(name)
        if newly_fixed:
            logging.info(
                "Параметры без влияния на целевые размеры зафиксированы: %s",
                ", ".join(newly_fixed),
            )
            fix_transaction = start_transaction("Фиксация неактивных параметров")
            try:
                for record in parameters:
                    if record["name"] in fixed_parameter_names:
                        expression = initial_parameter_expressions.get(record["name"])
                        if expression:
                            record["param"].Expression = expression
                rebuild(app, part, drawing)
                end_transaction(fix_transaction, commit=True)
            except Exception as e:
                end_transaction(fix_transaction, commit=False)
                logging.error("Ошибка при фиксации параметров: %s", e)

            current = measure(target_dims)
            residual = target_values - current
            jacobian[:, inactive_columns] = 0.0

        if not len(parameters):
            raise RuntimeError("Не осталось параметров для остаточного решения")
        active_columns = [
            column for column in range(len(parameters))
            if column not in inactive_columns
            and is_variation_allowed(parameters[column]["name"])
            and parameters[column]["name"] in active_param_names
        ]
        if not active_columns:
            logging.warning("Все параметры модели не влияют на целевые размеры")
            return finish(current)

        baseline_values = current.copy()
        baseline_all_values = measure(dimension_records)
        baseline_score = current_score(baseline_values)
        accepted = False
        accepted_alpha = None
        candidate: np.ndarray | None = None
        new_score: tuple[int, float, float, float] | None = None

        row_order = row_priority_order(
            current, target_min_values, target_max_values, tolerance_mm,
        )
        local_blocks = build_local_blocks(jacobian, active_columns, row_order)
        if local_blocks:
            logging.info(
                "Локальные блоки: %s",
                "; ".join(
                    f"rows={block['rows']} cols={[parameters[c]['name'] for c in block['cols']]}"
                    for block in local_blocks
                ),
            )

        for block_index, block in enumerate(local_blocks, start=1):
            rows = block["rows"]
            cols = block["cols"]
            sub_jacobian = jacobian[np.ix_(rows, cols)]
            if np.max(np.abs(sub_jacobian)) < 1e-12:
                continue
            sub_delta, *_ = np.linalg.lstsq(sub_jacobian, residual[rows], rcond=None)
            if not np.isfinite(sub_delta).any() or np.max(np.abs(sub_delta)) < 1e-9:
                continue
            block_names = [parameters[global_col]["name"] for global_col in cols]
            delta_by_name = {
                block_names[local_col]: float(sub_delta[local_col])
                for local_col in range(len(cols))
            }
            block_accepted, block_candidate, block_alpha, block_score = try_apply_delta(
                delta_by_name,
                baseline_values,
                stage=f"локальный блок {block_index}, итерация {iteration + 1}",
                active_names=block_names,
                reference_all_values=baseline_all_values,
            )
            if block_accepted and block_candidate is not None and block_score is not None:
                previous_score = baseline_score
                accepted = True
                candidate = block_candidate
                accepted_alpha = block_alpha
                new_score = block_score
                baseline_values = block_candidate.copy()
                baseline_score = block_score
                current = block_candidate
                residual = target_values - current
                logging.info(
                    "Локальный блок %s принят с alpha=%.5g: in-range %s->%s, "
                    "approach %.6f -> %.6f, RMS %.6f -> %.6f",
                    block_index,
                    block_alpha,
                    previous_score[0], new_score[0],
                    previous_score[1], new_score[1],
                    previous_score[2], new_score[2],
                )
                if all_targets_in_range(current) and not polish_mode:
                    polish_mode = True
                    polish_no_improve_count = 0
                    logging.info("Все размеры в диапазонах. Режим полировки RMS.")

        # Компромиссы для застрявших размеров (только вне режима полировки)
        if not accepted and not polish_mode and iteration >= 2:
            stuck_indices = []
            for i, (target, value) in enumerate(zip(targets, current)):
                low = float(target.get("target_min_mm", target["target_mm"]))
                high = float(target.get("target_max_mm", target["target_mm"]))
                if not (low - tolerance_mm <= value <= high + tolerance_mm):
                    stuck_indices.append(i)

            for stuck_idx in stuck_indices:
                stuck_target = targets[stuck_idx]
                stuck_current = float(current[stuck_idx])
                stuck_low = float(stuck_target.get("target_min_mm", stuck_target["target_mm"]))
                stuck_high = float(stuck_target.get("target_max_mm", stuck_target["target_mm"]))

                influencing_cols = [
                    col for col in range(len(parameters))
                    if abs(jacobian[stuck_idx, col]) > 1e-6 and is_variation_allowed(parameters[col]["name"])
                ]

                if not influencing_cols:
                    continue

                for col in influencing_cols:
                    param_name = parameters[col]["name"]
                    j_stuck = float(jacobian[stuck_idx, col])

                    other_in_range = []
                    for other_idx in range(len(targets)):
                        if other_idx == stuck_idx:
                            continue
                        if abs(jacobian[other_idx, col]) < 1e-6:
                            continue
                        other_target = targets[other_idx]
                        other_current = float(current[other_idx])
                        other_low = float(other_target.get("target_min_mm", other_target["target_mm"]))
                        other_high = float(other_target.get("target_max_mm", other_target["target_mm"]))
                        if other_low - tolerance_mm <= other_current <= other_high + tolerance_mm:
                            margin_low = other_current - other_low
                            margin_high = other_high - other_current
                            other_in_range.append((other_idx, margin_low, margin_high, float(jacobian[other_idx, col])))

                    if not other_in_range:
                        continue

                    needed_change = (stuck_low - stuck_current) if stuck_current < stuck_low else (stuck_high - stuck_current)
                    param_step = needed_change / j_stuck

                    max_allowed_step = float('inf')
                    for other_idx, margin_low, margin_high, j_other in other_in_range:
                        if j_other * j_stuck > 0:
                            if param_step > 0:
                                max_step = margin_high / abs(j_other)
                            else:
                                max_step = margin_low / abs(j_other)
                            max_allowed_step = min(max_allowed_step, max_step)

                    if max_allowed_step < 1e-9 or not math.isfinite(max_allowed_step):
                        continue

                    actual_step = float(np.clip(param_step, -max_allowed_step * 0.9, max_allowed_step * 0.9))
                    if abs(actual_step) < 1e-9:
                        continue

                    logging.info(
                        "Компромисс: размер %d (%.3f -> %.3f), параметр %s, шаг %.6f мм",
                        stuck_idx + 1, stuck_current, stuck_current + j_stuck * actual_step,
                        param_name, actual_step,
                    )

                    transaction = start_transaction(f"Компромисс для размера {stuck_idx + 1}")
                    try:
                        record = parameter_by_name(param_name)
                        if record is None:
                            end_transaction(transaction, commit=False)
                            continue

                        set_param_mm(record, param_mm(record) + actual_step)
                        rebuild(app, part, drawing)

                        candidate_comp = measure(target_dims)
                        if np.isnan(candidate_comp).any():
                            end_transaction(transaction, commit=False)
                            continue

                        candidate_score = current_score(candidate_comp)
                        baseline_score_comp = current_score(current)

                        if score_is_better(candidate_score, baseline_score_comp):
                            end_transaction(transaction, commit=True)
                            current = candidate_comp
                            residual = target_values - current
                            accepted = True
                            candidate = candidate_comp
                            new_score = candidate_score
                            logging.info(
                                "Компромисс принят: in-range %s->%s, approach %.6f -> %.6f",
                                baseline_score_comp[0], candidate_score[0],
                                baseline_score_comp[1], candidate_score[1],
                            )
                            break
                        else:
                            end_transaction(transaction, commit=False)
                    except Exception as e:
                        end_transaction(transaction, commit=False)
                        logging.error("Ошибка при компромиссе: %s", e)

                    if accepted:
                        break

                if accepted:
                    break

        # Глобальная итерация
        if not accepted:
            reduced_jacobian = jacobian[:, active_columns]
            reduced_delta, *_ = np.linalg.lstsq(reduced_jacobian, residual, rcond=None)
            delta_by_name = {
                parameters[col]["name"]: float(reduced_delta[index])
                for index, col in enumerate(active_columns)
            }
            if delta_by_name and all(
                math.isfinite(step) for step in delta_by_name.values()
            ) and max(abs(step) for step in delta_by_name.values()) >= 1e-9:
                global_accepted, global_candidate, global_alpha, global_score = try_apply_delta(
                    delta_by_name,
                    baseline_values,
                    stage=f"глобальная итерация {iteration + 1}",
                    reference_all_values=baseline_all_values,
                )
                if global_accepted and global_candidate is not None and global_score is not None:
                    accepted = True
                    candidate = global_candidate
                    accepted_alpha = global_alpha
                    new_score = global_score
                    current = global_candidate

        if not accepted:
            logging.warning(
                "Итерация %s не улучшила метрику ни одним локальным или глобальным шагом; "
                "состояние откатано, решение продолжается",
                iteration + 1,
            )

            if polish_mode:
                polish_no_improve_count += 1
                if polish_no_improve_count >= max_polish_no_improve:
                    logging.info(
                        "Полировка завершена: нет улучшений %d итераций. Финальный RMS: %.6f",
                        max_polish_no_improve, iteration_start_score[2],
                    )
                    log_iteration_table(iteration + 1, current)
                    return finish(current)

            if iteration >= 2 and not polish_mode:
                stuck_indices = []
                for i, (target, value) in enumerate(zip(targets, current)):
                    low = float(target.get("target_min_mm", target["target_mm"]))
                    high = float(target.get("target_max_mm", target["target_mm"]))
                    if not (low - tolerance_mm <= value <= high + tolerance_mm):
                        stuck_indices.append(i)

                if stuck_indices:
                    diagnose_coupled_dimensions(stuck_indices, jacobian, parameters, targets, current)

            continue

        # Проверка полировки после принятого шага
        if polish_mode:
            if new_score is not None and new_score[2] < iteration_start_score[2] - 1e-7:
                polish_no_improve_count = 0
            else:
                polish_no_improve_count += 1

            if polish_no_improve_count >= max_polish_no_improve:
                logging.info(
                    "Полировка завершена: RMS не улучшается %d итераций подряд. Финальный RMS: %.6f",
                    max_polish_no_improve,
                    new_score[2] if new_score else iteration_start_score[2],
                )
                log_iteration_table(iteration + 1, current)
                return finish(current)

        logging.info(
            "Итерация %s принята с alpha=%.5g: in-range=%s/%s, "
            "approach %.6f -> %.6f, RMS %.6f -> %.6f%s",
            iteration + 1,
            accepted_alpha,
            new_score[0] if new_score else iteration_start_score[0],
            len(targets),
            iteration_start_score[1],
            new_score[1] if new_score else iteration_start_score[1],
            iteration_start_score[2],
            new_score[2] if new_score else iteration_start_score[2],
            " [полировка]" if polish_mode else "",
        )
        if not validate_and_save_checkpoint(f"итерация {iteration + 1}"):
            continue
        if candidate is not None:
            log_iteration_table(iteration + 1, candidate)
            _notify_iteration(f"{iteration + 1:02d}_result", candidate)
        for record in parameters:
            record.pop("iteration_expression", None)

    # Завершение по лимиту итераций
    final_values = measure(target_dims)
    if polish_mode:
        logging.info(
            "Достигнут лимит итераций (%d) в режиме полировки. Финальный RMS: %.6f",
            max_iter, current_score(final_values)[2],
        )
    return finish(final_values)


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--model-dir", type=Path, default=MODEL_DIR)
    parser.add_argument("--part", type=Path)
    parser.add_argument("--drawing", type=Path)
    parser.add_argument("--changes", type=Path)
    parser.add_argument("--sheet")
    parser.add_argument("--output", type=Path)
    parser.add_argument("--apply", action="store_true")
    parser.add_argument("--visible", action="store_true")
    args = parser.parse_args(argv)
    logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")

    part_path = args.part or first_file(args.model_dir, "*.ipt")
    drawing_path = args.drawing or first_file(args.model_dir, "*.idw")
    changes_path = args.changes or first_file(args.model_dir, "*.xlsx") or first_file(args.model_dir, "*.csv")
    if not all((part_path, drawing_path, changes_path)):
        raise FileNotFoundError("В папке должны быть .ipt, .idw и таблица .xlsx/.csv")
    changes = load_changes(changes_path, args.sheet)
    output = args.output or part_path.with_name(part_path.stem + "_updated.ipt")
    temp_drawing = output.with_suffix(".idw")
    shutil.copy2(part_path, output)
    shutil.copy2(drawing_path, temp_drawing)
    if not args.apply:
        logging.info("Dry run: таблица прочитана (%s изменений), копии подготовлены, Inventor не изменен", len(changes))
        return 0

    app = connect_inventor(args.visible)
    part, drawing = open_part_and_drawing(app, output, temp_drawing)
    replace_drawing_reference(drawing, part_path, output)
    rebuild(app, part, drawing)
    dimensions = drawing_dimensions(drawing)
    matches = match_changes(dimensions, changes, tol_mm=0.02)

    targets = []
    for m in matches:
        target = dict(dimensions[m['dimension_index']])
        target['target_mm'] = m['change'].new_mm
        target['unit'] = m['change'].unit
        if target['unit'] == 'deg':
            drawing_value = target['value_mm']  # Текущее значение на чертеже
            target_value = target['target_mm']
            # Если чертёж показывает 179°, а цель 1.5° → инвертируем цель
            if abs(drawing_value - (180.0 - target_value)) < abs(drawing_value - target_value):
                target['target_mm'] = 180.0 - target_value
                if target.get('target_min_mm') is not None:
                    old_min, old_max = target['target_min_mm'], target['target_max_mm']
                    target['target_min_mm'] = 180.0 - old_max
                    target['target_max_mm'] = 180.0 - old_min
                logging.info(
                    "Угловая цель инвертирована для согласования с чертежом: %s -> %s",
                    m['change'].new_mm, target['target_mm'],
                )
        
        targets.append(target)
    parameters = all_part_parameters(part)
    final = solve(app, part, drawing, parameters, targets, eps_mm=0.05,
                  max_iter=8, tolerance_mm=0.02, max_step_mm=1.0)
    errors = final - np.asarray([t["target_mm"] for t in targets])
    if np.max(np.abs(errors)) > 0.02:
        raise RuntimeError(f"Цели не достигнуты: максимальная ошибка {np.max(np.abs(errors)):.4f} мм")
    part.Save()
    drawing.Save()
    logging.info("Сохранено: %s", output)
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        logging.error("Ошибка: %s", exc)
        raise