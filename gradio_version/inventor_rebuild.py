# inventor_rebuild.py
# -*- coding: utf-8 -*-

"""Update a copied Inventor part from drawing dimensions and an Excel change table."""

from __future__ import annotations

import csv
import logging
import math
import re
import shutil
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterable, Iterator, Sequence

import pythoncom
import win32com.client
import numpy as np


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
    try:
        val = getattr(obj, name)
        if val is not None:
            return val
    except Exception:
        pass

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


def clean_annotation_text(s: str) -> str:
    s = re.sub(r"\s*\([^)]*\)", " ", s)
    s = re.sub(r"\s*\bmax\b", " ", s, flags=re.I)
    s = re.sub(r"\s*\bmin\b", " ", s, flags=re.I)
    s = re.sub(r"\s*по контуру\b", " ", s, flags=re.I)
    return s.strip()


def parse_mm(value: Any, average_range: bool = False) -> float | None:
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

    if not re.match(r"^\s*(?:[-+]?\d|[rр]\s*[aа]?\s*[-+]?\d)", s, re.I):
        return None

    if re.search(r"(?:°|deg|рад|rad|´|′)", s, re.I):
        return None

    if re.match(r"^\s*r(?:a|а)?\s*[-+]?\d", s, re.I):
        s = re.sub(r"^\s*r(?:a|а)?\s*", "", s, flags=re.I)

    chamfer_match = re.match(r"^\s*(\d+(?:[.,]\d+)?)\s*[x×х]\s*45", s, re.I)
    if chamfer_match:
        return float(chamfer_match.group(1).replace(",", "."))

    s = s.replace(",", ".")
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
    if value is None:
        return None

    s = text(value).replace(",", ".")
    if not s:
        return None

    if s.strip() in ("-", "—", "–", ""):
        return None

    s = clean_annotation_text(s)

    if not re.search(r"(?:°|deg|рад|rad|´|′|\d\s*[''])", s, re.I):
        return None

    deg_min_match = re.search(
        r"(\d+(?:\.\d+)?)\s*°\s*(\d+(?:\.\d+)?)?\s*['′´]?",
        s,
    )

    if deg_min_match:
        degrees = float(deg_min_match.group(1))
        minutes = float(deg_min_match.group(2)) if deg_min_match.group(2) else 0.0
        return degrees + minutes / 60.0

    min_only = re.search(r"^(\d+(?:\.\d+)?)\s*['′´]$", s.strip())
    if min_only:
        return float(min_only.group(1)) / 60.0

    deg_only = re.search(r"^\s*(\d+(?:\.\d+)?)\s*°", s)
    if deg_only:
        return float(deg_only.group(1))

    return None


def parse_measurement_range(value: Any, unit: str = "mm") -> tuple[float, float, float] | None:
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

    if unit == "deg" or re.search(r"(?:°|´|′)", s):
        angle_range_match = re.match(
            r"^\s*(\d+\s*°\s*\d*\s*['′´]?)\s*[-–—]\s*(\d+\s*°\s*\d*\s*['′´]?)\s*$",
            s,
        )

        if angle_range_match:
            low = parse_angle_deg(angle_range_match.group(1))
            high = parse_angle_deg(angle_range_match.group(2))
            if low is not None and high is not None:
                low, high = sorted((low, high))
                return low, (low + high) / 2.0, high

        parts = re.split(r"\.\.\.|\.\.|…", s)
        values = [parse_angle_deg(part) for part in parts]
        values = [item for item in values if item is not None]

        if len(values) >= 2:
            low, high = sorted(values[:2])
            return low, (low + high) / 2.0, high

        value_deg = parse_angle_deg(s)
        return (value_deg, value_deg, value_deg) if value_deg is not None else None

    if re.search(r"(?:ra\s*\d|rа\s*\d)", s, re.I):
        return None

    s = re.sub(r"^\s*\d+\s*[ØOОo]\s*", "", s)
    s = re.sub(r"^\s*[ØOОo]\s*", "", s)

    if not re.match(r"^\s*(?:[-+]?\d|[rр]\s*[aа]?\s*[-+]?\d)", s, re.I):
        return None

    if re.match(r"^\s*r(?:a|а)?\s*[-+]?\d", s, re.I):
        s = re.sub(r"^\s*r(?:a|а)?\s*", "", s, flags=re.I)

    chamfer_match = re.match(r"^\s*(\d+(?:[.,]\d+)?)\s*[x×х]\s*45", s, re.I)
    if chamfer_match:
        val = float(chamfer_match.group(1))
        return val, val, val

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
            r"^\s*(\d+(?:\.\d+)?)\s*[-–—]\s*(\d+(?:\.\d+)?)\s*$",
            s,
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
        old_col = _find_column(
            headers,
            {
                "old",
                "old value",
                "old_value",
                "было",
                "исходный размер",
                "размер по чертежу",
                "размер по чертежу, мм",
            },
        )

        new_col = _find_column(
            headers,
            {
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
            },
        )

        view_col = _find_column(
            headers,
            {
                "вид",
                "распол.",
                "расположение",
                "view",
                "разрез",
                "сечение",
            },
        )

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

            if old is None or new is None:
                continue

            new_text = text(new_raw)
            has_explicit_range = bool(re.search(r"\.\.\.|…|±", new_text))

            if measured_range:
                new_min, new_max = measured_range[0], measured_range[2]
            else:
                new_min, new_max = new, new

            if not has_explicit_range and default_range_mm > 0 and unit == "mm":
                new_min = new - default_range_mm
                new_max = new + default_range_mm

            changes.append(
                Change(
                    old,
                    new,
                    row_no,
                    old_text=text(old_raw),
                    new_text=new_text,
                    new_min_mm=new_min,
                    new_max_mm=new_max,
                    unit=unit,
                    view_name=view_name,
                    has_explicit_range=has_explicit_range,
                )
            )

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
    for value in (get(dim, "DisplayValue"), get(dim, "FormattedText")):
        if isinstance(value, str) and value.strip():
            return value.strip()

    dimension_text = get(dim, "Text")
    if isinstance(dimension_text, str) and dimension_text.strip():
        return dimension_text.strip()

    for value in (
        get(dimension_text, "Text"),
        get(dimension_text, "FormattedText"),
        get(dimension_text, "PlainText"),
    ):
        if isinstance(value, str) and value.strip():
            return value.strip()

    return ""


def dimension_tolerance_mm(dim: Any) -> tuple[float, float]:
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
    damaged_flags: Sequence[bool] | None = None,
) -> int:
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

    for i, (target, nominal) in enumerate(zip(targets, final_values)):
        if damaged_flags is not None and i < len(damaged_flags) and damaged_flags[i]:
            continue

        if not target.get("has_explicit_range", True):
            continue

        low = float(target.get("target_min_mm", target["target_mm"]))
        high = float(target.get("target_max_mm", target["target_mm"]))

        if abs(high - low) < 1e-12:
            continue

        tolerance = get(target.get("dim"), "Tolerance")
        if tolerance is None:
            continue

        factor = math.pi / 180.0 if target.get("unit") == "deg" else 0.1

        upper_internal = (high - float(nominal)) * factor
        lower_internal = (low - float(nominal)) * factor

        try:
            tolerance.SetToDeviation(upper_internal, lower_internal)
            applied += 1
        except Exception:
            logging.exception("Не удалось применить допуск к размеру %s", target.get("text", ""))

    logging.info(
        "Допуски итогового чертежа: сброшено=%s, нанесено по таблице=%s",
        cleared,
        applied,
    )

    return applied


def text_tolerance_mm(value: Any) -> tuple[float, float]:
    s = text(value).replace(",", ".").replace("−", "-")

    match = re.search(r"±\s*(\d+(?:\.\d+)?)", s)
    if match:
        amount = float(match.group(1))
        return round(amount, 6), round(amount, 6)

    cleaned = re.sub(r"^\s*\d+\s*[×x]?\s*", "", s)
    cleaned = re.sub(r"^\s*[ØOОoR]\s*", "", cleaned)
    cleaned = cleaned.replace("**", "")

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
        return 0.0, round(v, 6)

    return 0.0, 0.0


def connect_inventor(visible: bool):
    pythoncom.CoInitialize()
    app = win32com.client.Dispatch("Inventor.Application")
    app.Visible = visible

    try:
        app.SilentOperation = True
    except Exception:
        pass

    return app


def open_part_and_drawing(app, part_path: Path, drawing_path: Path):
    part = app.Documents.Open(str(part_path), True)
    drawing = app.Documents.Open(str(drawing_path), True)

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
                try:
                    referenced_file.ReplaceReference(str(copied.resolve()))
                    replaced += 1
                    logging.info("Вид %s: ссылка заменена на копию", view_name)
                except Exception as e:
                    logging.error("Вид %s: ошибка замены ссылки: %s", view_name, e)
            else:
                logging.warning(
                    "Вид %s: ссылка не совпадает ни с оригиналом, ни с копией. current=%s, original=%s",
                    view_name,
                    current_resolved,
                    original_resolved,
                )

    logging.info(
        "Ссылки чертежа: проверено=%s, заменено=%s, подтверждено на updated-модель=%s",
        inspected,
        replaced,
        verified,
    )

    return {"inspected": inspected, "replaced": replaced, "verified": verified}


def all_part_parameters(
    part: Any,
    dimensions: Sequence[dict[str, Any]] | None = None,
) -> list[dict[str, Any]]:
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
            other_name
            for other_name in parameter_names
            if other_name != name
            and re.search(rf"(?<!\w){re.escape(other_name)}(?!\w)", expr, re.I)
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

        unit = "deg" if re.search(r"deg|rad|°|град|радиан|′|'", expr, re.I) else "mm"

        result.append(
            {
                "param": p,
                "name": name,
                "expression": expr,
                "value_cm": value,
                "unit": unit,
            }
        )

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
                float(d["value_mm"])
                for d in dimensions
                if d.get("unit", "mm") == record.get("unit", "mm")
            ]

            if not drawing_values:
                record["priority_distance_mm"] = float("inf")
                continue

            distance = min(abs(value_mm - drawing_value) for drawing_value in drawing_values)
            record["priority_distance_mm"] = 0.0 if distance < 1e-9 else distance

    result.sort(key=lambda record: (record.get("priority_distance_mm", float("inf")), record["name"]))
    return result


def collect_taper_parameters(part: Any) -> set[str]:
    taper_names: set[str] = set()

    comp_def = get(part, "ComponentDefinition")
    if comp_def is None:
        return taper_names

    features = get(comp_def, "Features")
    if features is not None:
        for feature in iter_collection(features):
            for attr_name in (
                "TaperAngle",
                "TaperAngle1",
                "TaperAngle2",
                "TaperAngleLeft",
                "TaperAngleRight",
            ):
                taper_param = get(feature, attr_name)
                if taper_param is not None:
                    param_name = text(get(taper_param, "Name"))
                    if param_name:
                        taper_names.add(param_name)

    params = get(comp_def, "Parameters")
    if params is not None:
        for group_name in ("UserParameters", "ModelParameters"):
            for p in iter_collection(get(params, group_name)):
                name = text(get(p, "Name", ""))
                expr = text(get(p, "Expression", ""))

                if re.search(r"град|deg|rad|°", expr, re.I):
                    try:
                        value = float(get(p, "Value", 1.0))
                        if abs(value) < 1e-10 and re.search(r"taper|конус|конусн|уклон", name, re.I):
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


def _get_sheet_views_bounds(sheet: Any) -> list[dict]:
    views_bounds = []

    for view in iter_collection(get(sheet, "DrawingViews")):
        vname = text(get(view, "Name", ""))
        bounds = _get_view_bounds(view)
        views_bounds.append({"name": vname, "bounds": bounds})

    return views_bounds


def _get_view_bounds(view: Any) -> tuple[float, float, float, float] | None:
    try:
        left = float(view.Left)
        top = float(view.Top)
        width = float(view.Width)
        height = float(view.Height)
        return (left, top - height, left + width, top)
    except (TypeError, ValueError, AttributeError):
        return None


def _get_dim_position(dim: Any) -> tuple[float, float] | None:
    text_obj = com_get_prop(dim, "Text")
    if text_obj is None:
        return None

    try:
        origin = com_get_prop(text_obj, "Origin")
        if origin is not None:
            if callable(origin):
                origin = origin()
            if origin is not None:
                return (float(origin.X), float(origin.Y))
    except Exception:
        pass

    try:
        rb = com_get_prop(text_obj, "RangeBox")
        if rb is not None:
            min_pt = com_get_prop(rb, "MinPoint")
            max_pt = com_get_prop(rb, "MaxPoint")

            if min_pt is not None and max_pt is not None:
                cx = (float(com_get_prop(min_pt, "X") or 0) + float(com_get_prop(max_pt, "X") or 0)) / 2
                cy = (float(com_get_prop(min_pt, "Y") or 0) + float(com_get_prop(max_pt, "Y") or 0)) / 2
                return (cx, cy)
    except Exception:
        pass

    return None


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

        if (min_x - margin) <= x <= (max_x + margin) and (min_y - margin) <= y <= (max_y + margin):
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

    is_chamfer = bool(re.match(r"^\s*\d+[.,]?\d*\s*[x×х]\s*45\s*°?", display, re.I))

    if is_chamfer:
        unit = "mm"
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


def drawing_dimensions(drawing: Any) -> list[dict[str, Any]]:
    result = []
    seen_ids: set[int] = set()

    for sheet in iter_collection(get(drawing, "Sheets")):
        sheet_name = text(get(sheet, "Name", "Sheet"))
        views_bounds = _get_sheet_views_bounds(sheet)

        all_dims = []
        for dim_coll_name in ("DrawingDimensions", "GeneralDimensions"):
            all_dims.extend(iter_collection(get(sheet, dim_coll_name)))

        for dim in all_dims:
            try:
                dim_id = id(dim._oleobj_)
            except Exception:
                dim_id = id(dim)

            if dim_id in seen_ids:
                continue

            seen_ids.add(dim_id)

            view_name = _get_dim_view_name(dim)
            if not view_name:
                view_name = _find_dimension_view_by_position(dim, views_bounds)

            record = _build_dim_record(dim, sheet_name, view_name)

            if record is not None:
                record["source_index"] = len(result)
                result.append(record)

    return result


def normalize_angle_flip(value_deg: float, reference_deg: float) -> float:
    if abs(value_deg - reference_deg) > 45.0:
        flipped = 180.0 - value_deg
        if abs(flipped - reference_deg) < abs(value_deg - reference_deg):
            return flipped
    return value_deg


def validate_measured_dimensions(
    dimensions,
    current_values,
    *,
    initial_values=None,
    reference_values=None,
    zero_tolerance=1e-6,
    min_significant_mm=0.02,
    collapse_ratio=0.08,
    jump_relative=0.85,
    jump_absolute_mm=5.0,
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

        if is_angle and reference is not None:
            current = normalize_angle_flip(current, reference)

        for source_name, baseline in (("исходное", initial), ("эталонное", reference)):
            if baseline is None or abs(baseline) <= min_significant_mm:
                continue

            if is_angle:
                baseline = normalize_angle_flip(baseline, current)

            if abs(current) <= zero_tolerance:
                broken.append(
                    f"{label} (схлопнулось в ноль: {source_name} {baseline:.6g} -> {current:.6g})"
                )
                break

            if abs(current) < collapse_ratio * abs(baseline):
                broken.append(
                    f"{label} (резкое схлопывание: {source_name} {baseline:.6g} -> {current:.6g})"
                )
                break

            delta = abs(current - baseline)
            if (
                delta > max(jump_absolute_mm, jump_relative * abs(baseline))
                and abs(current) < collapse_ratio * abs(baseline)
            ):
                broken.append(
                    f"{label} (резкий скачок: {source_name} {baseline:.6g} -> {current:.6g})"
                )
                break

    return broken


def normalize_dimension_text(value: Any) -> str:
    s = text(value).lower().replace("ё", "е")
    s = s.replace(",", ".").replace("−", "-")
    s = s.replace("х", "x").replace("Х", "x")

    s = clean_annotation_text(s)
    s = re.sub(r"\d+\s*места?\b", "", s)
    s = re.sub(r"^\d+\s*(?=[ØOОoRr])", "", s)
    s = re.sub(r"[ØOОo]", "ø", s)
    s = re.sub(r"^n\s*(\d)", r"ø\1", s)
    s = s.replace("*", "")
    s = re.sub(r"\d+\s*отв\.?", "", s)
    s = re.sub(r"^\s*r\s*[aа]\s*\d+(?:\.\d+)?", "", s, flags=re.I)
    s = re.sub(r"<[^>]+>", "", s)
    s = re.sub(r"(?:\bmm\b|мм)", "", s)
    s = re.sub(r"\s+", "", s)

    return s


def _views_match(drawing_view: str, table_view: str) -> bool:
    if not table_view:
        return True

    dv = drawing_view.lower().replace("ё", "е").strip()
    tv = table_view.lower().replace("ё", "е").strip()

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


def _extract_nominal_from_text(text_str: str) -> float | None:
    s = text(text_str).lower().replace(",", ".").replace("−", "-")
    s = clean_annotation_text(s)

    s = re.sub(r"^\s*\d+\s*[ØOОo]\s*", "", s)
    s = re.sub(r"^\s*[ØOОo]\s*", "", s)

    if re.match(r"^\s*r(?:a|а)?\s*[-+]?\d", s, re.I):
        s = re.sub(r"^\s*r(?:a|а)?\s*", "", s, flags=re.I)

    s = re.sub(r"[-+±]\s*\d+(?:\.\d+)?", "", s)
    numbers = re.findall(r"\d+(?:\.\d+)?", s)

    if numbers:
        return float(numbers[0])

    return None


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

    key_counts: dict[tuple, int] = {}
    for change in changes:
        k = change_key(change)
        key_counts[k] = key_counts.get(k, 0) + 1

    def find_candidates(change: Change, ignore_view: bool = False) -> list[int]:
        pool = list(range(len(dimensions)))

        if not ignore_view and change.view_name:
            view_filtered = [
                i
                for i in pool
                if dimensions[i].get("view_name", "") not in ("", "Лист:1")
                and _views_match(dimensions[i].get("view_name", ""), change.view_name)
            ]

            if view_filtered:
                pool = view_filtered
            else:
                return []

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

        candidates = [
            i
            for i in pool
            if i not in used
            and dimensions[i].get("unit", "mm") == change.unit
            and abs(dimensions[i]["value_mm"] - change.old_mm) <= tol_mm
        ]

        if not candidates and change.old_text:
            change_nominal = _extract_nominal_from_text(change.old_text)
            if change_nominal is not None:
                candidates = [
                    i
                    for i in pool
                    if i not in used
                    and dimensions[i].get("unit", "mm") == change.unit
                    and abs(dimensions[i]["value_mm"] - change_nominal) <= max(tol_mm * 3, 0.1)
                ]

        if len(candidates) > 1:
            requested_tol = text_tolerance_mm(change.old_text)
            if requested_tol != (0.0, 0.0):
                tol_matches = [
                    i
                    for i in candidates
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
        return key_counts.get(change_key(change), 0) > 1

    def resolve(change: Change, candidates: list[int], base_status: str) -> None:
        if len(candidates) == 1:
            status = "ambiguous" if is_part_of_group(change) else base_status
            accept(change, candidates[0], status)
        elif len(candidates) > 1:
            if is_part_of_group(change) and key_counts[change_key(change)] >= len(candidates):
                accept(change, candidates[0], "ambiguous")
            elif auto_resolve_ambiguous:
                accept(change, candidates[0], "ambiguous")
            else:
                statuses[change.row] = "unresolved"
        else:
            statuses[change.row] = "not_found"

    unmatched: list[Change] = []

    for change in changes:
        candidates = find_candidates(change, ignore_view=False)

        if candidates:
            resolve(change, candidates, "exact_view")
            if statuses.get(change.row) == "not_found":
                unmatched.append(change)
        else:
            unmatched.append(change)

    for change in unmatched:
        if change.row in statuses and statuses[change.row] not in ("not_found",):
            continue

        candidates = find_candidates(change, ignore_view=True)
        resolve(change, candidates, "fallback_sheet")

    return matches, statuses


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


def rebuild_or_fail(app: Any, part: Any, drawing: Any) -> bool:
    try:
        try:
            part.Update2(True)
        except Exception:
            part.Update()
    except Exception:
        return False

    try:
        try:
            drawing.Update2(True)
        except Exception:
            drawing.Update()
    except Exception:
        logging.exception("Обновление чертежа не удалось, продолжаем, если модель жива")

    try:
        app.CommandManager.ControlDefinitions.Item("AppUpdateAllCmd").Execute()
    except Exception:
        pass

    return True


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


def detect_damaged_dimensions(
    dimensions: Sequence[dict[str, Any]],
    current_values: Sequence[float],
    initial_values: Sequence[float] | None = None,
) -> list[bool]:
    damaged = []

    for index, record in enumerate(dimensions):
        flag = False

        attached_initial = record.get("attached_initial")
        attached_current = get(record["dim"], "Attached", None)

        if attached_initial is True and attached_current is False:
            flag = True

        if get(record["dim"], "ModelValue", None) is None and get(record["dim"], "Value", None) is None:
            flag = True

        if index >= len(current_values):
            damaged.append(True)
            continue

        try:
            current = float(current_values[index])
        except (TypeError, ValueError):
            damaged.append(True)
            continue

        if not math.isfinite(current):
            flag = True
        elif initial_values is not None and index < len(initial_values):
            try:
                initial = float(initial_values[index])
            except (TypeError, ValueError):
                initial = float("nan")

            if math.isfinite(initial) and abs(initial) > 1e-6:
                if abs(current) <= 1e-6:
                    flag = True
                elif abs(current) < 0.08 * abs(initial):
                    flag = True
                elif abs(current - initial) > max(5.0, 0.85 * abs(initial)) and abs(current) < 0.5 * abs(initial):
                    flag = True

        damaged.append(flag)

    return damaged


def solve_score(
    values: np.ndarray,
    target_values: np.ndarray,
    target_min_values: np.ndarray,
    target_max_values: np.ndarray,
    tolerance_mm: float,
) -> tuple[int, float, float, float]:
    in_range = 0
    weighted_sq = 0.0
    total_weight = 0.0
    max_violation = 0.0
    approach_penalty = 0.0

    for value, center, low, high in zip(
        values,
        target_values,
        target_min_values,
        target_max_values,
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
    """
    Строгий Pareto-критерий.

    Кандидат лучше, если:
    - in-range count не уменьшился;
    - approach_penalty не увеличился;
    - weighted RMS не увеличился;
    - max violation не увеличился;
    - и хотя бы одна метрика стала лучше.
    """

    eps = 1e-9

    c_in_range, c_approach, c_rms, c_max_violation = candidate
    b_in_range, b_approach, b_rms, b_max_violation = baseline

    if c_in_range < b_in_range:
        return False

    if c_approach > b_approach + eps:
        return False

    if c_rms > b_rms + eps:
        return False

    if c_max_violation > b_max_violation + eps:
        return False

    improved = (
        c_in_range > b_in_range
        or c_approach < b_approach - eps
        or c_rms < b_rms - eps
        or c_max_violation < b_max_violation - eps
    )

    return improved


def score_not_worse(
    candidate: tuple[int, float, float, float],
    baseline: tuple[int, float, float, float],
) -> bool:
    """
    Возвращает True, если candidate не хуже baseline.
    Используется, например, в finish(), чтобы не ухудшить результат
    восстановлением fixed-параметров.
    """

    eps = 1e-9

    c_in_range, c_approach, c_rms, c_max_violation = candidate
    b_in_range, b_approach, b_rms, b_max_violation = baseline

    return (
        c_in_range >= b_in_range
        and c_approach <= b_approach + eps
        and c_rms <= b_rms + eps
        and c_max_violation <= b_max_violation + eps
    )


def capture_feature_state(part: Any) -> dict[str, dict[str, Any]]:
    """
    Снимок состояния операций модели.

    Используется как baseline, чтобы отличать уже существовавшие
    подавленные/ошибочные операции от новых поломок.
    """

    state: dict[str, dict[str, Any]] = {}

    comp_def = get(part, "ComponentDefinition")
    features = get(comp_def, "Features")

    if features is None:
        return state

    for index, feature in enumerate(iter_collection(features)):
        name = text(get(feature, "Name", "")) or f"feature_{index}"

        suppressed = False

        for attr in ("Suppressed", "IsSuppressed"):
            value = get(feature, attr, None)

            if value is None:
                continue

            try:
                suppressed = bool(value)
                break
            except Exception:
                continue

        health = get(feature, "HealthState", None)

        if health is None:
            health = get(feature, "HealthStatus", None)

        state[name] = {
            "suppressed": suppressed,
            "health": "" if health is None else str(health),
        }

    return state


def model_health_issues(
    part: Any,
    baseline_state: dict[str, dict[str, Any]] | None,
) -> list[str]:
    """
    Возвращает список новых проблем модели.

    Проблемы:
    - операция в error/invalid/fail состоянии;
    - операция неожиданно стала suppressed.
    """

    if baseline_state is None:
        baseline_state = {}

    issues: list[str] = []

    current_state = capture_feature_state(part)

    bad_words = (
        "error",
        "invalid",
        "fail",
        "failed",
        "broken",
        "corrupt",
        "inconsistent",
    )

    for name, current in current_state.items():
        baseline = baseline_state.get(name, {})

        current_health = str(current.get("health", "")).lower()
        baseline_health = str(baseline.get("health", "")).lower()

        current_bad = any(word in current_health for word in bad_words)
        baseline_bad = any(word in baseline_health for word in bad_words)

        if current_bad and not baseline_bad:
            issues.append(
                f"{name}: ошибка операции ({current.get('health', 'unknown')})"
            )

        if current.get("suppressed", False) and not baseline.get("suppressed", False):
            issues.append(f"{name}: операция неожиданно подавлена")

    return issues


def rebuild_or_fail(app: Any, part: Any, drawing: Any) -> bool:
    """
    Обновление модели и чертежа.

    Если деталь или чертёж не обновляются, возвращает False.
    Используется в обычном режиме, где нельзя ломать ни модель, ни чертёж.
    """

    try:
        try:
            part.Update2(True)
        except Exception:
            part.Update()
    except Exception:
        logging.exception("Не удалось обновить деталь")
        return False

    try:
        try:
            drawing.Update2(True)
        except Exception:
            drawing.Update()
    except Exception:
        logging.exception("Не удалось обновить чертёж")
        return False

    try:
        app.CommandManager.ControlDefinitions.Item("AppUpdateAllCmd").Execute()
    except Exception:
        pass

    return True


def row_priority_order(
    values: np.ndarray,
    target_min_values: np.ndarray,
    target_max_values: np.ndarray,
    tolerance_mm: float,
) -> list[int]:
    priorities: list[tuple[int, float, int]] = []

    for index, (value, low, high) in enumerate(
        zip(values, target_min_values, target_max_values)
    ):
        in_range = float(low) - tolerance_mm <= float(value) <= float(high) + tolerance_mm
        width = max(float(high - low), tolerance_mm)
        priorities.append((0 if in_range else 1, width, index))

    priorities.sort(key=lambda item: (-item[0], item[1], item[2]))
    return [index for _, _, index in priorities]


def build_local_blocks(
    jacobian: np.ndarray,
    active_columns: Sequence[int],
    row_order: Sequence[int],
    max_rows: int = 5,
    max_cols: int = 6,
    influence_threshold: float = 1e-8,
) -> list[dict[str, list[int]]]:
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
            col
            for col in ranked_cols[:max_cols]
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
            col
            for col in active_columns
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


def save_snapshot_documents(
    part: Any,
    drawing: Any,
    output_part: Path,
    output_drawing: Path,
    original_part: Path,
    model_dir: Path,
    suffix: str,
) -> tuple[Path, Path]:
    snap_part = model_dir / f"{Path(original_part).stem}_{suffix}.ipt"
    snap_drawing = snap_part.with_suffix(".idw")

    for p in (snap_part, snap_drawing):
        try:
            if p.exists():
                p.unlink()
        except Exception:
            logging.exception("Не удалось удалить старый файл: %s", p)

    try:
        part.Save()
        drawing.Save()
    except Exception:
        logging.exception("Не удалось сохранить текущие документы перед snapshot-копией")

    try:
        part.SaveAs(str(snap_part), True)
        logging.info("Snapshot-деталь сохранена: %s", snap_part)
    except Exception:
        logging.exception("SaveAs snapshot-детали не удался, пробуем shutil.copy2")
        try:
            shutil.copy2(output_part, snap_part)
        except Exception:
            logging.exception("Не удалось скопировать snapshot-деталь")

    try:
        replace_drawing_reference(drawing, output_part, snap_part)

        try:
            drawing.SaveAs(str(snap_drawing), True)
            logging.info("Snapshot-чертёж сохранён: %s", snap_drawing)
        finally:
            try:
                replace_drawing_reference(drawing, snap_part, output_part)
            except Exception:
                logging.exception("Не удалось вернуть ссылку чертежа на updated-деталь")
    except Exception:
        logging.exception(
            "Не удалось корректно сохранить snapshot-чертёж с заменой ссылки, делаем простую копию чертежа"
        )

        try:
            shutil.copy2(output_drawing, snap_drawing)
        except Exception:
            logging.exception("Не удалось скопировать snapshot-чертёж")

    return snap_part, snap_drawing


def select_relevant_parameters_global(
    parameters: Sequence[dict[str, Any]],
    targets: Sequence[dict[str, Any]],
    max_params: int,
    banned_names: set[str],
    forced_names: Sequence[str] | None = None,
) -> set[str]:
    allowed = []
    forced = set(forced_names or [])

    for p in parameters:
        name = p.get("name", "")

        if not name or name in banned_names:
            continue

        if not bool(get(p.get("param"), "IsModifiable", True)):
            continue

        allowed.append(p)

    if len(allowed) <= max_params:
        return {p["name"] for p in allowed}

    target_vals = [float(t.get("target_mm", 0.0)) for t in targets]
    scored = []

    for p in allowed:
        name = p["name"]

        if name in forced:
            score = -1e9
        else:
            try:
                pval = param_mm(p)
            except Exception:
                pval = float("inf")

            dist = min(abs(pval - tv) for tv in target_vals) if target_vals else float("inf")
            priority = float(p.get("priority_distance_mm", float("inf")) or float("inf"))
            score = dist + 0.01 * priority

        scored.append((score, name))

    scored.sort(key=lambda x: x[0])
    return {name for _, name in scored[:max_params]}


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
    checkpoint_callback=None,
    resume_state: dict[str, Any] | None = None,
) -> tuple[np.ndarray, Any, Any, list[dict[str, Any]]]:
    target_dims = targets
    dimension_records = list(monitor_dimensions or targets)

    direct_discovered_names: set[str] = set()
    fixed_parameter_names: set[str] = set()
    banned_parameter_names: set[str] = set()
    direct_parameter_by_row: dict[int, dict[str, Any]] = {}
    integrity_failure_counts: dict[str, int] = {}

    initial_parameter_expressions = {
        record["name"]: text(get(record["param"], "Expression"))
        for record in parameters
    }

    if resume_state:
        for name in resume_state.get("banned_parameters", []):
            banned_parameter_names.add(name)
            fixed_parameter_names.add(name)

        for name in resume_state.get("fixed_parameters", []):
            fixed_parameter_names.add(name)

        for name in resume_state.get("direct_discovered_names", []):
            direct_discovered_names.add(name)

        for row_key, info in resume_state.get("direct_parameter_by_row", {}).items():
            try:
                row = int(row_key)
            except Exception:
                continue

            if isinstance(info, dict):
                direct_parameter_by_row[row] = info
                if info.get("name"):
                    direct_discovered_names.add(info["name"])
            else:
                direct_parameter_by_row[row] = {"name": str(info)}
                direct_discovered_names.add(str(info))

        resume_exprs = resume_state.get("parameter_expressions", {})
        if resume_exprs:
            for name, expr in resume_exprs.items():
                if name in initial_parameter_expressions:
                    initial_parameter_expressions[name] = expr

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

    def ban_parameter(
        name: str,
        reason: str,
        restore_initial: bool = False,
    ) -> None:
        if name in banned_parameter_names:
            return

        banned_parameter_names.add(name)
        fixed_parameter_names.add(name)

        if restore_initial:
            expression = initial_parameter_expressions.get(name)

            if expression:
                record = parameter_by_name(name)

                if record is not None:
                    try:
                        record["param"].Expression = expression
                    except Exception:
                        logging.exception(
                            "Не удалось восстановить параметр %s к исходному значению",
                            name,
                        )

        logging.warning(
            "Параметр %s исключён из варьирования: %s",
            name,
            reason,
        )

    def record_integrity_failure(name: str | None, reason: str) -> None:
        if not name:
            return

        integrity_failure_counts[name] = integrity_failure_counts.get(name, 0) + 1

        if integrity_failure_counts[name] >= max_integrity_failures:
            ban_parameter(
                name,
                reason,
                restore_initial=False,
            )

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
                index,
                target.get("label", target.get("text", "")),
                target["target_mm"],
                "°" if target.get("unit") == "deg" else "мм",
                value,
                "°" if target.get("unit") == "deg" else "мм",
                error,
                "°" if target.get("unit") == "deg" else "мм",
                status,
            )

    def refresh_after_rollback() -> None:
        nonlocal part, drawing, parameters, dimension_records
        nonlocal last_good_all_values, cached_jacobian, cached_param_expressions
        nonlocal last_good_expressions

        if last_good_expressions:
            for name, expression in last_good_expressions.items():
                record = parameter_by_name(name)

                if record is None:
                    continue

                try:
                    record["param"].Expression = expression
                except Exception:
                    logging.exception(
                        "Не удалось восстановить параметр %s при откате",
                        name,
                    )

            rebuild_or_fail(app, part, drawing)

        dimension_records = drawing_dimensions(drawing)

        for target in targets:
            source_index = target.get("source_index")
            if source_index is not None and source_index < len(dimension_records):
                target["dim"] = dimension_records[source_index]["dim"]

        parameters = all_part_parameters(part, dimension_records)

        rebuild_or_fail(app, part, drawing)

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


    last_good_expressions = current_expressions_by_name()
    try:
        baseline_feature_state = capture_feature_state(part)
    except NameError:
        baseline_feature_state = {}

    target_values = np.asarray([x["target_mm"] for x in targets], dtype=float)

    target_min_values = np.asarray(
        [x.get("target_min_mm", x["target_mm"]) for x in targets],
        dtype=float,
    )

    target_max_values = np.asarray(
        [x.get("target_max_mm", x["target_mm"]) for x in targets],
        dtype=float,
    )

    base = measure(target_dims)
    if np.isnan(base).any():
        raise RuntimeError("Не удалось измерить все размеры чертежа")

    initial_all_values = measure(dimension_records)
    last_good_all_values = initial_all_values.copy()

    def _notify_iteration(stage: str, values: np.ndarray) -> None:
        arr = np.asarray(values, dtype=float)

        direct_snapshot: dict[int, dict[str, Any]] = {}

        for row, info in direct_parameter_by_row.items():
            try:
                row_key = int(row)
            except Exception:
                continue

            if isinstance(info, dict):
                direct_snapshot[row_key] = {
                    "name": info.get("name", ""),
                    "model_start_mm": info.get("model_start_mm"),
                    "model_final_mm": info.get("model_final_mm"),
                }
            else:
                direct_snapshot[row_key] = {"name": str(info)}

        if solve_report is not None:
            try:
                solve_report.setdefault("iterations", []).append(
                    {
                        "stage": stage,
                        "values": arr.copy(),
                        "target_values": target_values.copy(),
                        "target_min_values": target_min_values.copy(),
                        "target_max_values": target_max_values.copy(),
                        "direct_by_row": direct_snapshot,
                    }
                )
            except Exception:
                logging.exception("Не удалось сохранить итерацию в solve_report")

        if iteration_callback is not None:
            try:
                iteration_callback(stage, arr.copy(), targets, direct_snapshot)
            except TypeError:
                try:
                    iteration_callback(stage, arr.copy(), targets)
                except Exception:
                    logging.exception("Ошибка iteration_callback")
            except Exception:
                logging.exception("Ошибка iteration_callback")

    def current_score(values: np.ndarray) -> tuple[int, float, float, float]:
        return solve_score(
            values,
            target_values,
            target_min_values,
            target_max_values,
            tolerance_mm,
        )

    def finish(values: np.ndarray):
        values = np.asarray(values, dtype=float)

        pre_finish_expressions = current_expressions_by_name()
        pre_finish_score = current_score(values)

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
            rebuild_or_fail(app, part, drawing)

            candidate_values = measure(target_dims)
            candidate_values = np.asarray(candidate_values, dtype=float)

            candidate_score = current_score(candidate_values)

            if score_not_worse(candidate_score, pre_finish_score):
                values = candidate_values
                logging.info(
                    "Восстановлены исходные значения фиксированных параметров: %s",
                    ", ".join(restored),
                )
            else:
                logging.warning(
                    "Восстановление фиксированных параметров ухудшило результат. "
                    "Возврат к состоянию до восстановления."
                )

                for name, expression in pre_finish_expressions.items():
                    record = parameter_by_name(name)

                    if record is None:
                        continue

                    try:
                        record["param"].Expression = expression
                    except Exception:
                        logging.exception(
                            "Не удалось вернуть параметр %s при откате finish",
                            name,
                        )

                rebuild_or_fail(app, part, drawing)
                values = measure(target_dims)
                values = np.asarray(values, dtype=float)

        try:
            _notify_iteration("final", values)
        except Exception:
            logging.exception("Не удалось отправить финальное уведомление итерации")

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
        return bool(
            np.all(values >= target_min_values - tolerance_mm)
            and np.all(values <= target_max_values + tolerance_mm)
        )

    def dimension_integrity_issues(reference_all_values: np.ndarray | None = None) -> list[str]:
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

        if not rebuild_or_fail(app, part, drawing):
            logging.error(
                "Нарушена целостность системы на этапе %s: модель или чертёж не обновляются",
                stage,
            )
            record_integrity_failure(
                suspect_param,
                f"ошибка обновления модели/чертежа ({stage})",
            )
            return False

        health_issues = model_health_issues(part, baseline_feature_state)

        if health_issues:
            logging.error(
                "Повреждена модель на этапе %s: %s",
                stage,
                "; ".join(health_issues),
            )
            record_integrity_failure(
                suspect_param,
                f"повреждение операций модели ({stage})",
            )
            return False

        broken = dimension_integrity_issues(reference_all_values)

        if broken:
            logging.error(
                "Нарушена целостность размеров на этапе %s: %s",
                stage,
                "; ".join(broken),
            )
            record_integrity_failure(
                suspect_param,
                f"повреждение размеров чертежа ({stage})",
            )
            return False

        return True

    def validate_and_save_checkpoint(
        stage: str,
        iteration: int = 0,
        values: np.ndarray | None = None,
    ) -> bool:
        nonlocal last_good_all_values
        nonlocal last_good_expressions

        if output_part is None or output_drawing is None:
            return True

        # Проверка обновления модели/чертежа.
        # Если rebuild_or_fail ещё не внедрён, используем обычный rebuild.
        try:
            update_ok = rebuild_or_fail(app, part, drawing)
        except NameError:
            rebuild(app, part, drawing)
            update_ok = True

        if not update_ok:
            logging.error(
                "Контрольная точка не сохранена (%s): модель или чертёж не обновляются",
                stage,
            )
            refresh_after_rollback()
            return False

        # Проверка здоровья операций модели, если функция уже добавлена.
        try:
            health_issues = model_health_issues(part, baseline_feature_state)
        except NameError:
            health_issues = []

        if health_issues:
            logging.error(
                "Контрольная точка не сохранена (%s): повреждена модель: %s",
                stage,
                "; ".join(health_issues),
            )
            refresh_after_rollback()
            return False

        # Проверка целостности размеров чертежа.
        broken = dimension_integrity_issues(last_good_all_values)

        if broken:
            logging.error(
                "Контрольная точка не сохранена (%s): %s",
                stage,
                "; ".join(broken),
            )
            refresh_after_rollback()
            return False

        # Обычное сохранение part/drawing.
        save_checkpoint()

        # Обновляем последнюю хорошую точку.
        last_good_all_values = measure(dimension_records)
        last_good_expressions = current_expressions_by_name()

        # Если есть callback чекпоинтов, передаём состояние.
        try:
            if checkpoint_callback is not None:
                current_values = values if values is not None else measure(target_dims)

                state = {
                    "stage": stage,
                    "iteration": int(iteration),
                    "values": current_values,
                    "parameter_expressions": current_expressions_by_name(),
                    "fixed_parameters": sorted(
                        fixed_parameter_names
                        - direct_discovered_names
                        - banned_parameter_names
                    ),
                    "banned_parameters": sorted(banned_parameter_names),
                    "direct_discovered_names": sorted(direct_discovered_names),
                    "direct_parameter_by_row": direct_parameter_by_row,
                }

                checkpoint_callback(stage, state)
        except NameError:
            # checkpoint_callback может отсутствовать в старых версиях
            pass
        except Exception:
            logging.exception("Ошибка callback чекпоинта")

        return True

    def restore_expressions(expressions_by_name: dict[str, str]) -> None:
        for name, expression in expressions_by_name.items():
            record = parameter_by_name(name)
            if record is None:
                continue

            try:
                record["param"].Expression = expression
            except Exception:
                pass

    def select_relevant_parameters(max_params: int) -> set[str]:
        allowed = [p for p in parameters if is_variation_allowed(p["name"])]

        if len(allowed) <= max_params:
            return {p["name"] for p in allowed}

        target_vals = [float(t.get("value_mm", t["target_mm"])) for t in targets]
        scored = []

        for p in allowed:
            try:
                p_value = param_mm(p)
            except Exception:
                p_value = float("inf")

            min_dist = min(abs(p_value - tv) for tv in target_vals) if target_vals else float("inf")
            bonus = -100.0 if p.get("priority_distance_mm", float("inf")) < 1e-6 else 0.0
            scored.append((min_dist + bonus, p["name"]))

        scored.sort(key=lambda x: x[0])
        selected = {name for _, name in scored[:max_params]}

        logging.info("Отобрано %s/%s параметров для варьирования", len(selected), len(allowed))
        return selected

    def jacobian_is_still_valid() -> bool:
        if cached_jacobian is None or cached_param_expressions is None:
            return False
        return current_expressions_by_name() == cached_param_expressions

    def refresh_com_objects() -> None:
        for target in target_dims:
            try:
                target["dim"] = win32com.client.Dispatch(target["dim"]._oleobj_)
            except Exception:
                pass

    def build_jacobian(
        current: np.ndarray,
        active_param_names: set[str],
        jacobian_reference_all: np.ndarray,
    ) -> tuple[np.ndarray, set[str]]:
        nonlocal cached_jacobian, cached_param_expressions

        if jacobian_is_still_valid():
            logging.info("Якоби не изменился, используем кэш")
            return cached_jacobian, set()

        jacobian = np.zeros((len(targets), len(parameters)))
        perturbed_names: set[str] = set()

        column_by_name = {
            record["name"]: index
            for index, record in enumerate(parameters)
        }

        allowed_names = [
            name
            for name in column_by_name
            if name in active_param_names and is_variation_allowed(name)
        ]

        total = len(allowed_names)
        logging.info("Построение Якоби: %s параметров...", total)

        for param_idx, name in enumerate(allowed_names):
            if (param_idx + 1) % 10 == 0 or param_idx == 0:
                logging.info(
                    "  Возмущение %s/%s: %s",
                    param_idx + 1,
                    total,
                    name,
                )

            record = parameter_by_name(name)

            if record is None:
                continue

            old_value = param_mm(record)
            perturbation = eps_mm

            transaction = start_transaction(f"Возмущение {name} eps={perturbation}")

            try:
                set_param_mm(record, old_value + perturbation)

                if not rebuild_or_fail(app, part, drawing):
                    raise RuntimeError("модель или чертёж не обновились")

                refresh_com_objects()

                if not check_integrity(
                    f"возмущение параметра {name}, eps={perturbation:g}",
                    suspect_param=None,
                    reference_all_values=jacobian_reference_all,
                ):
                    raise RuntimeError("нарушена целостность модели или чертежа")

                perturbed = measure(target_dims)

                for i, target in enumerate(targets):
                    if target.get("unit") == "deg" and not np.isnan(perturbed[i]):
                        perturbed[i] = normalize_angle_flip(perturbed[i], current[i])

                if np.isnan(perturbed).any():
                    raise RuntimeError("измерения содержат NaN")

                max_change = float(np.max(np.abs(perturbed - current)))

                if max_change > 50.0:
                    raise RuntimeError("слишком большое изменение при возмущении")

                column = parameter_column(name)

                if column is not None:
                    jacobian[:, column] = (perturbed - current) / perturbation
                    perturbed_names.add(name)

                end_transaction(transaction, commit=False)
                rebuild_or_fail(app, part, drawing)
                refresh_com_objects()

            except Exception as exc:
                end_transaction(transaction, commit=False)
                rebuild_or_fail(app, part, drawing)
                refresh_com_objects()

                record_integrity_failure(
                    name,
                    f"нестабильность при возмущении ({exc})",
                )

                logging.info(
                    "Столбец Якоби для %s пропущен: %s",
                    name,
                    exc,
                )

        cached_jacobian = jacobian.copy()
        cached_param_expressions = current_expressions_by_name()

        return jacobian, perturbed_names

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
                name
                for name, step in delta_by_name.items()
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

        for alpha in (1.0, 0.5, 0.25, 0.1, 0.05):
            transaction = start_transaction(f"Пробный шаг alpha={alpha}")

            try:
                for name, expression in base_expressions.items():
                    record = parameter_by_name(name)

                    if record is None:
                        continue

                    try:
                        record["param"].Expression = expression
                    except Exception:
                        pass

                for name in active_names:
                    record = parameter_by_name(name)

                    if record is None:
                        continue

                    step = float(
                        np.clip(
                            alpha * delta_by_name[name],
                            -max_step_mm,
                            max_step_mm,
                        )
                    )

                    if abs(step) < 1e-12:
                        continue

                    set_param_mm(record, param_mm(record) + step)

                if not rebuild_or_fail(app, part, drawing):
                    raise RuntimeError("модель или чертёж не обновились")

                refresh_com_objects()

                if not check_integrity(
                    f"{stage}, alpha={alpha:g}",
                    reference_all_values=reference_all_values,
                ):
                    raise RuntimeError("нарушена целостность модели или чертежа")

                candidate = measure(target_dims)

                if np.isnan(candidate).any():
                    raise RuntimeError("измерения содержат NaN")

                if polish_mode and not all_targets_in_range(candidate):
                    raise RuntimeError("шаг нарушает режим полировки")

                candidate_score = current_score(candidate)

                if score_is_better(candidate_score, baseline_score):
                    if best_score is None or score_is_better(candidate_score, best_score):
                        best_candidate = candidate
                        best_alpha = alpha
                        best_score = candidate_score

                end_transaction(transaction, commit=False)
                rebuild_or_fail(app, part, drawing)
                refresh_com_objects()

            except Exception as exc:
                end_transaction(transaction, commit=False)
                rebuild_or_fail(app, part, drawing)
                refresh_com_objects()

                logging.info(
                    "Шаг отклонён (%s, alpha=%.5g): %s",
                    stage,
                    alpha,
                    exc,
                )

        if best_candidate is None:
            for name, expression in base_expressions.items():
                record = parameter_by_name(name)

                if record is None:
                    continue

                try:
                    record["param"].Expression = expression
                except Exception:
                    pass

            rebuild_or_fail(app, part, drawing)
            refresh_com_objects()

            return False, None, None, None

        final_transaction = start_transaction(f"Финальное применение alpha={best_alpha}")

        try:
            for name, expression in base_expressions.items():
                record = parameter_by_name(name)

                if record is None:
                    continue

                try:
                    record["param"].Expression = expression
                except Exception:
                    pass

            for name in active_names:
                record = parameter_by_name(name)

                if record is None:
                    continue

                step = float(
                    np.clip(
                        best_alpha * delta_by_name[name],
                        -max_step_mm,
                        max_step_mm,
                    )
                )

                if abs(step) < 1e-12:
                    continue

                set_param_mm(record, param_mm(record) + step)

            if not rebuild_or_fail(app, part, drawing):
                raise RuntimeError("модель или чертёж не обновились")

            refresh_com_objects()

            if not check_integrity(
                f"{stage}, финальное применение alpha={best_alpha:g}",
                reference_all_values=reference_all_values,
            ):
                raise RuntimeError("нарушена целостность модели или чертежа")

            end_transaction(final_transaction, commit=True)

            return True, measure(target_dims), best_alpha, best_score

        except Exception as exc:
            end_transaction(final_transaction, commit=False)

            for name, expression in base_expressions.items():
                record = parameter_by_name(name)

                if record is None:
                    continue

                try:
                    record["param"].Expression = expression
                except Exception:
                    pass

            rebuild_or_fail(app, part, drawing)
            refresh_com_objects()

            logging.error(
                "Ошибка при применении лучшего шага (%s, alpha=%s): %s",
                stage,
                best_alpha,
                exc,
            )

            return False, None, None, None

    if two_phase:
        logging.info("=== ФАЗА 1: поиск прямых параметров по совпадению значений ===")

        current = measure(target_dims)
        phase1_score = current_score(current)
        phase1_applied = 0
        used_param_names: set[str] = set()

        for row_idx, target in enumerate(targets):
            target_val = target.get("value_mm", target["target_mm"])
            target_unit = target.get("unit", "mm")

            best_param = None
            best_dist = 0.05

            for p in parameters:
                if not is_variation_allowed(p["name"]):
                    continue

                if p["name"] in used_param_names:
                    continue

                if p.get("unit", "mm") != target_unit:
                    continue

                try:
                    dist = abs(param_mm(p) - target_val)
                except Exception:
                    continue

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

            accepted = False

            for scale in (1.0, 0.5, 0.25):
                transaction = start_transaction(
                    f"Фаза1: {best_param['name']} -> размер {row_idx}, scale={scale}"
                )

                try:
                    old_val = param_mm(best_param)
                    applied_step = float(step * scale)

                    set_param_mm(best_param, old_val + applied_step)

                    if not rebuild_or_fail(app, part, drawing):
                        raise RuntimeError("модель или чертёж не обновились")

                    refresh_com_objects()

                    if not check_integrity(
                        f"фаза 1, параметр {best_param['name']}, scale={scale:g}",
                        suspect_param=best_param["name"],
                        reference_all_values=last_good_all_values,
                    ):
                        raise RuntimeError("нарушена целостность модели или чертежа")

                    candidate = measure(target_dims)

                    if np.isnan(candidate).any():
                        raise RuntimeError("измерения содержат NaN")

                    candidate_score = current_score(candidate)

                    if not score_is_better(candidate_score, phase1_score):
                        raise RuntimeError("шаг ухудшает метрики")

                    end_transaction(transaction, commit=True)

                    direct_discovered_names.add(best_param["name"])
                    direct_parameter_by_row[row_idx] = {
                        "name": best_param["name"],
                        "model_start_mm": old_val,
                        "model_final_mm": old_val + applied_step,
                    }

                    used_param_names.add(best_param["name"])
                    phase1_applied += 1

                    current = candidate
                    phase1_score = candidate_score

                    accepted = True

                    logging.info(
                        "Фаза 1: параметр %s принят для размера %s, scale=%.2f",
                        best_param["name"],
                        row_idx + 1,
                        scale,
                    )

                    break

                except Exception as exc:
                    end_transaction(transaction, commit=False)
                    rebuild_or_fail(app, part, drawing)
                    refresh_com_objects()

                    logging.info(
                        "Фаза 1: шаг отклонён (%s, size %s, scale=%.2f): %s",
                        best_param["name"],
                        row_idx + 1,
                        scale,
                        exc,
                    )

            if not accepted:
                logging.info(
                    "Фаза 1: размер %s не был изменён прямым параметром %s",
                    row_idx + 1,
                    best_param["name"],
                )

        logging.info(
            "Фаза 1 завершена: применено %s прямых параметров",
            phase1_applied,
        )

        if phase1_applied > 0:
            if not validate_and_save_checkpoint("фаза 1"):
                current = measure(target_dims)

        current = measure(target_dims)
        _notify_iteration("phase1_result", current)

        if all_targets_in_range(current):
            logging.info("Все размеры в диапазонах после фазы 1")
            return finish(current)

    logging.info(
        "=== Основной цикл итераций (режим: %s) ===",
        "двухфазный" if two_phase else "классический",
    )

    for iteration in range(max_iter):
        current = measure(target_dims)

        if np.isnan(current).any():
            refresh_after_rollback()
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
                iteration + 1,
                "; ".join(iteration_broken),
            )
            refresh_after_rollback()
            current = measure(target_dims)
            residual = target_values - current
            continue

        active_param_names = select_relevant_parameters(max_active_params)
        jacobian_reference_all = measure(dimension_records)

        jacobian, perturbed_names = build_jacobian(
            current,
            active_param_names,
            jacobian_reference_all,
        )

        inactive_columns = [
            column
            for column in range(jacobian.shape[1])
            if (
                is_variation_allowed(parameters[column]["name"])
                and parameters[column]["name"] not in direct_discovered_names
                and parameters[column]["name"] in perturbed_names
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
            column
            for column in range(len(parameters))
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
            current,
            target_min_values,
            target_max_values,
            tolerance_mm,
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
                    "Локальный блок %s принят с alpha=%.5g: in-range %s->%s, approach %.6f -> %.6f, RMS %.6f -> %.6f",
                    block_index,
                    block_alpha,
                    previous_score[0],
                    new_score[0],
                    previous_score[1],
                    new_score[1],
                    previous_score[2],
                    new_score[2],
                )

                if all_targets_in_range(current) and not polish_mode:
                    polish_mode = True
                    polish_no_improve_count = 0
                    logging.info("Все размеры в диапазонах. Режим полировки RMS.")

        if not accepted:
            reduced_jacobian = jacobian[:, active_columns]
            reduced_delta, *_ = np.linalg.lstsq(reduced_jacobian, residual, rcond=None)

            delta_by_name = {
                parameters[col]["name"]: float(reduced_delta[index])
                for index, col in enumerate(active_columns)
            }

            if (
                delta_by_name
                and all(math.isfinite(step) for step in delta_by_name.values())
                and max(abs(step) for step in delta_by_name.values()) >= 1e-9
            ):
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
                        max_polish_no_improve,
                        iteration_start_score[2],
                    )
                    log_iteration_table(iteration + 1, current)
                    return finish(current)

            continue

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
            "Итерация %s принята с alpha=%.5g: in-range=%s/%s, approach %.6f -> %.6f, RMS %.6f -> %.6f%s",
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

        if not validate_and_save_checkpoint(f"итерация {iteration + 1}", iteration + 1, candidate):
            continue

        if candidate is not None:
            log_iteration_table(iteration + 1, candidate)
            _notify_iteration(f"{iteration + 1:02d}_result", candidate)

    final_values = measure(target_dims)

    if polish_mode:
        logging.info(
            "Достигнут лимит итераций (%d) в режиме полировки. Финальный RMS: %.6f",
            max_iter,
            current_score(final_values)[2],
        )

    return finish(final_values)


def solve_risky(
    app: Any,
    part: Any,
    drawing: Any,
    parameters: list[dict[str, Any]],
    targets: list[dict[str, Any]],
    eps_mm: float,
    tolerance_mm: float,
    monitor_dimensions: Sequence[dict[str, Any]] | None = None,
    previous_report: dict[str, Any] | None = None,
    max_iter: int = 5,
    max_active_params: int = 60,
) -> tuple[np.ndarray, list[bool], Any, Any, list[dict[str, Any]], dict[str, Any]]:
    target_dims = targets
    dimension_records = list(monitor_dimensions or targets)
    previous_report = previous_report or {}

    target_values = np.asarray([x["target_mm"] for x in targets], dtype=float)

    target_min_values = np.asarray(
        [x.get("target_min_mm", x["target_mm"]) for x in targets],
        dtype=float,
    )

    target_max_values = np.asarray(
        [x.get("target_max_mm", x["target_mm"]) for x in targets],
        dtype=float,
    )

    banned_parameter_names = set(previous_report.get("banned_parameters", []))
    banned_parameter_names.update(collect_taper_parameters(part))

    direct_by_row_raw = previous_report.get("direct_by_row", {})
    direct_by_row: dict[int, dict[str, Any]] = {}

    for k, v in direct_by_row_raw.items():
        try:
            row = int(k)
        except Exception:
            continue

        if isinstance(v, dict):
            direct_by_row[row] = v
        else:
            direct_by_row[row] = {"name": str(v)}

    known_values = previous_report.get("final_values")
    raw_start = measure(target_dims)

    current_estimated = np.empty(len(targets), dtype=float)

    for i in range(len(targets)):
        raw_val = float(raw_start[i]) if i < len(raw_start) else float("nan")

        known_val = float("nan")
        if known_values is not None and i < len(known_values):
            known_val = float(known_values[i])

        if math.isfinite(raw_val):
            current_estimated[i] = raw_val
        elif math.isfinite(known_val):
            current_estimated[i] = known_val
        else:
            current_estimated[i] = float(target_values[i])

    initial_values = previous_report.get("initial_values")
    if initial_values is None:
        initial_values = raw_start

    def start_transaction(name: str) -> Any:
        try:
            return app.TransactionManager.StartTransaction(part, name)
        except Exception:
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
        except Exception:
            return False

    def parameter_by_name(name: str) -> dict[str, Any] | None:
        for record in parameters:
            if record.get("name") == name:
                return record
        return None

    def current_expressions_by_name() -> dict[str, str]:
        return {
            record["name"]: text(get(record["param"], "Expression"))
            for record in parameters
        }

    def restore_expressions(expressions_by_name: dict[str, str]) -> None:
        for name, expression in expressions_by_name.items():
            record = parameter_by_name(name)
            if record is None:
                continue

            try:
                record["param"].Expression = expression
            except Exception:
                pass

    def in_range_est(value: float, index: int) -> bool:
        return bool(
            float(target_min_values[index]) - tolerance_mm
            <= float(value)
            <= float(target_max_values[index]) + tolerance_mm
        )

    def all_in_range_est(values: np.ndarray) -> bool:
        for i, v in enumerate(values):
            if not in_range_est(float(v), i):
                return False
        return True

    def score_est(values: np.ndarray) -> tuple[int, float, float, float]:
        return solve_score(
            values,
            target_values,
            target_min_values,
            target_max_values,
            tolerance_mm,
        )

    def measure_estimated() -> tuple[np.ndarray, np.ndarray]:
        raw = measure(target_dims)
        est = current_estimated.copy()

        for i, val in enumerate(raw):
            if i >= len(est):
                break

            if math.isfinite(float(val)):
                v = float(val)
                if targets[i].get("unit") == "deg":
                    v = normalize_angle_flip(v, float(est[i]))
                est[i] = v

        return raw, est

    direct_applied = []

    # Фаза прямых параметров для недостижимых размеров.
    for row in range(len(targets)):
        if in_range_est(float(current_estimated[row]), row):
            continue

        info = direct_by_row.get(row)
        if not info:
            continue

        name = info.get("name") if isinstance(info, dict) else str(info)
        if not name or name in banned_parameter_names:
            continue

        record = parameter_by_name(name)
        if record is None:
            continue

        transaction = start_transaction(f"Risky direct {name} -> row {row}")
        base_exprs = current_expressions_by_name()

        try:
            set_param_mm(record, float(target_values[row]))

            if not rebuild_or_fail(app, part, drawing):
                raise RuntimeError("rebuild failed")

            end_transaction(transaction, commit=True)
            direct_applied.append(row)

            _, current_estimated = measure_estimated()

            if not math.isfinite(float(current_estimated[row])):
                current_estimated[row] = float(target_values[row])

        except Exception:
            end_transaction(transaction, commit=False)
            restore_expressions(base_exprs)
            rebuild_or_fail(app, part, drawing)
            banned_parameter_names.add(name)

    # Итерации по Jacobian для оставшихся недостижимых размеров.
    for _ in range(max_iter):
        if all_in_range_est(current_estimated):
            break

        parameters = all_part_parameters(part, dimension_records)

        unreached = [
            i for i in range(len(targets)) if not in_range_est(float(current_estimated[i]), i)
        ]

        if not unreached:
            break

        forced_names = []
        for row in unreached:
            info = direct_by_row.get(row)
            if info and info.get("name"):
                forced_names.append(info["name"])

        allowed_names = select_relevant_parameters_global(
            parameters,
            targets,
            max_active_params,
            banned_parameter_names,
            forced_names=forced_names,
        )

        if not allowed_names:
            break

        jacobian = np.zeros((len(targets), len(parameters)))
        base_exprs = current_expressions_by_name()
        raw_current, current_estimated = measure_estimated()

        for col, record in enumerate(parameters):
            name = record.get("name", "")

            if name not in allowed_names or name in banned_parameter_names:
                continue

            old_value = param_mm(record)
            transaction = start_transaction(f"Risky jacobian {name}")

            try:
                set_param_mm(record, old_value + eps_mm)

                if not rebuild_or_fail(app, part, drawing):
                    raise RuntimeError("rebuild failed")

                perturbed = measure(target_dims)
                filled = current_estimated.copy()

                for i, val in enumerate(perturbed):
                    if math.isfinite(float(val)):
                        v = float(val)
                        if targets[i].get("unit") == "deg":
                            v = normalize_angle_flip(v, float(current_estimated[i]))
                        filled[i] = v
                    else:
                        info = direct_by_row.get(i)
                        if isinstance(info, dict) and info.get("name") == name:
                            filled[i] = old_value + eps_mm
                        else:
                            filled[i] = current_estimated[i]

                jacobian[:, col] = (filled - current_estimated) / eps_mm

                end_transaction(transaction, commit=False)
                restore_expressions(base_exprs)
                rebuild_or_fail(app, part, drawing)

            except Exception:
                end_transaction(transaction, commit=False)
                restore_expressions(base_exprs)
                rebuild_or_fail(app, part, drawing)
                banned_parameter_names.add(name)

        unreached = [
            i for i in range(len(targets)) if not in_range_est(float(current_estimated[i]), i)
        ]

        if not unreached:
            break

        active_cols = [
            col
            for col in range(len(parameters))
            if parameters[col]["name"] not in banned_parameter_names
            and float(np.max(np.abs(jacobian[unreached, col]))) > 1e-9
        ]

        if not active_cols:
            break

        sub_jacobian = jacobian[np.ix_(unreached, active_cols)]
        residual = target_values[unreached] - current_estimated[unreached]

        try:
            delta, *_ = np.linalg.lstsq(sub_jacobian, residual, rcond=None)
        except Exception:
            break

        if not np.isfinite(delta).any():
            break

        accepted = False
        base_exprs = current_expressions_by_name()
        baseline_score = score_est(current_estimated)

        for alpha in (1.0, 0.5, 0.25, 0.1, 0.05):
            transaction = start_transaction(f"Risky step alpha={alpha}")

            try:
                restore_expressions(base_exprs)

                for local_col, global_col in enumerate(active_cols):
                    step = float(alpha * delta[local_col])
                    if abs(step) < 1e-12:
                        continue

                    record = parameters[global_col]
                    set_param_mm(record, param_mm(record) + step)

                if not rebuild_or_fail(app, part, drawing):
                    raise RuntimeError("rebuild failed")

                raw_candidate = measure(target_dims)

                full_delta = np.zeros(len(parameters), dtype=float)
                for local_col, global_col in enumerate(active_cols):
                    full_delta[global_col] = float(alpha * delta[local_col])

                predicted = current_estimated + (jacobian @ full_delta)

                candidate_estimated = current_estimated.copy()

                for i, val in enumerate(raw_candidate):
                    if math.isfinite(float(val)):
                        v = float(val)
                        if targets[i].get("unit") == "deg":
                            v = normalize_angle_flip(v, float(current_estimated[i]))
                        candidate_estimated[i] = v
                    elif i < len(predicted) and math.isfinite(float(predicted[i])):
                        candidate_estimated[i] = float(predicted[i])

                candidate_score = score_est(candidate_estimated)

                if score_is_better(candidate_score, baseline_score):
                    end_transaction(transaction, commit=True)
                    current_estimated = candidate_estimated
                    accepted = True
                    break

                end_transaction(transaction, commit=False)

            except Exception:
                end_transaction(transaction, commit=False)
                restore_expressions(base_exprs)
                rebuild_or_fail(app, part, drawing)

                if len(active_cols):
                    max_local = int(np.argmax(np.abs(delta)))
                    ban_name = parameters[active_cols[max_local]]["name"]
                    banned_parameter_names.add(ban_name)

                break

        if not accepted:
            break

    raw_final = measure(target_dims)
    final_estimated = current_estimated.copy()

    for i, val in enumerate(raw_final):
        if i >= len(final_estimated):
            break

        if math.isfinite(float(val)):
            v = float(val)
            if targets[i].get("unit") == "deg":
                v = normalize_angle_flip(v, float(final_estimated[i]))
            final_estimated[i] = v

    damaged = detect_damaged_dimensions(target_dims, raw_final, initial_values)

    risky_report = {
        "direct_applied": direct_applied,
        "banned_parameters": sorted(banned_parameter_names),
    }

    return final_estimated, damaged, part, drawing, parameters, risky_report