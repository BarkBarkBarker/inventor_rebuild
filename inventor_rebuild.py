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

import numpy as np


ROOT = Path(__file__).resolve().parent
MODEL_DIR = ROOT / "Модели"


class ModelIntegrityError(RuntimeError):
    """Raised when a drawing dimension loses its model association."""


BAD_HEALTH_STATUSES = {
    11777,  # kUnknownHealth
    11779,  # kOutOfDateHealth
    11780,  # kDriverLostHealth
    11781,  # kInErrorHealth
    11782,  # kDeletedHealth
    11783,  # kCannotComputeHealth
    11785,  # kBeyondStopNodeHealth
    11786,  # kInconsistentHealth
    11787,  # kRedundantHealth
    11789,  # kInvalidLimitsHealth
    11790,  # kJointDOFLockedHealth
}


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


def text(value: Any) -> str:
    return "" if value is None else str(value).strip()


def normalize_header(value: Any) -> str:
    s = text(value).lower().replace("ё", "е")
    s = re.sub(r"\s+", " ", s)
    return s.strip()


def parse_mm(value: Any, average_range: bool = False) -> float | None:
    """Parse a linear value, accepting decimal comma and radius notation."""
    if value is None:
        return None
    s = text(value).replace("−", "-")
    if not s or re.search(r"(?:°|deg|рад|rad)", s, re.I):
        return None
    if not re.match(r"^\s*(?:[-+]?\d|[rр]\s*(?:a|а)?\s*[-+]?\d)", s, re.I):
        return None
    # Surface roughness (Ra...) is not a dimensional value.
    if re.match(r"^\s*r(?:a|а)\s*[-+]?\d", s, re.I):
        return None
    s = re.sub(r"^\s*r\s*", "", s, flags=re.I)
    numbers = re.findall(r"[-+]?(?:\d+(?:[.,]\d+)?|[.,]\d+)", s)
    if not numbers:
        return None
    values = [float(number.replace(",", ".")) for number in numbers[:2]]
    return sum(values) / len(values) if average_range and len(values) >= 2 else values[0]


def parse_angle_deg(value: Any) -> float | None:
    """Parse an angle written in degrees, optionally with arc minutes."""
    s = text(value).replace(",", ".")
    if not s or not re.search(r"(?:°|deg|рад|rad)", s, re.I):
        return None
    match = re.search(r"[-+]?(?:\d+(?:\.\d+)?|\.\d+)", s)
    if not match:
        return None
    degrees = float(match.group(0))
    minute_match = re.search(r"°\s*(\d+(?:\.\d+)?)\s*['′]", s)
    if minute_match:
        degrees += float(minute_match.group(1)) / 60.0
    return degrees


def parse_measurement_range(value: Any) -> tuple[float, float, float] | None:
    """Return (minimum, midpoint, maximum) for a measured Excel value."""
    if value is None:
        return None
    s = text(value).replace("−", "-").replace(",", ".")
    if not s:
        return None
    if re.search(r"(?:°|deg|рад|rad)", s, re.I):
        parts = re.split(r"\.\.\.|\.\.\|…", s)
        values = [parse_angle_deg(part) for part in parts]
        values = [value for value in values if value is not None]
        if len(values) >= 2:
            low, high = sorted(values[:2])
            return low, (low + high) / 2.0, high
        value = parse_angle_deg(s)
        return (value, value, value) if value is not None else None
    if re.match(r"^\s*r(?:a|а)\s*[-+]?\d", s, re.I):
        return None
    if not re.match(r"^\s*(?:[-+]?\d|[rр]\s*(?:a|а)?\s*[-+]?\d)", s, re.I):
        return None
    numbers = re.findall(r"[-+]?(?:\d+(?:\.\d+)?|\.\d+)", s)
    if not numbers:
        return None
    values = [float(n) for n in numbers[:2]]
    if "±" in s and len(values) >= 2:
        center, tolerance = values[0], abs(values[1])
        return center - tolerance, center, center + tolerance
    if ("..." in s or ".." in s) and len(values) >= 2:
        low, high = sorted(values[:2])
        return low, (low + high) / 2.0, high
    return values[0], values[0], values[0]


def _find_column(headers: Sequence[str], names: set[str]) -> int | None:
    normalized = [normalize_header(h) for h in headers]
    for i, h in enumerate(normalized):
        if h in names:
            return i
    return None


def parse_rows(rows: Iterable[Sequence[Any]]) -> list[Change]:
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
        if old_col is None or new_col is None:
            continue

        changes: list[Change] = []
        for row_no, row in enumerate(rows[header_row + 1:], header_row + 2):
            old_raw = row[old_col] if old_col < len(row) else None
            new_raw = row[new_col] if new_col < len(row) else None
            unit = "deg" if parse_angle_deg(old_raw) is not None else "mm"
            old = parse_angle_deg(old_raw) if unit == "deg" else parse_mm(old_raw)
            measured_range = parse_measurement_range(new_raw)
            new = measured_range[1] if measured_range else parse_mm(new_raw, average_range=True)
            # Non-linear rows (angles, material, notes) are outside the first
            # linear solver and are ignored when both cells are non-linear.
            if old is None and new is None:
                continue
            if old is None or new is None:
                raise ValueError(f"Строка {row_no}: нужны оба значения old/new")
            changes.append(Change(
                old, new, row_no, old_text=text(old_raw), new_text=text(new_raw),
                new_min_mm=measured_range[0] if measured_range else new,
                new_max_mm=measured_range[2] if measured_range else new,
                unit=unit,
            ))
        if not changes:
            raise ValueError("Таблица содержит заголовки old/new, но не содержит строк изменений")
        return changes

    raise ValueError(
        "В Excel не найдены две колонки для сопоставления. Ожидаются old/new, "
        "было/стало или 'Размер по чертежу'/'Факт. размер Xсред'."
    )


def parse_excel(path: Path, sheet: str | None = None) -> list[Change]:
    try:
        import openpyxl
    except ImportError as exc:
        raise RuntimeError("Для чтения .xlsx установите openpyxl") from exc
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ws = wb[sheet] if sheet else wb[wb.sheetnames[0]]
    return parse_rows(ws.iter_rows(values_only=True))


def parse_csv(path: Path) -> list[Change]:
    with path.open("r", encoding="utf-8-sig", newline="") as f:
        sample = f.read(8192)
        f.seek(0)
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",;")
        except csv.Error:
            dialect = csv.excel
        return parse_rows(csv.reader(f, dialect))


def load_changes(path: Path, sheet: str | None = None) -> list[Change]:
    suffix = path.suffix.lower()
    if suffix == ".xlsx":
        return parse_excel(path, sheet)
    if suffix in {".csv", ".txt"}:
        return parse_csv(path)
    raise ValueError(f"Неподдерживаемый формат таблицы: {path.suffix}")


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


def dimension_tolerance_mm(dim: Any, unit: str = "mm") -> tuple[float, float]:
    """Return absolute (upper, lower) tolerance values in millimetres."""
    tolerance = get(dim, "Tolerance")
    try:
        upper = abs(float(get(tolerance, "Upper", 0.0)))
    except (TypeError, ValueError):
        upper = 0.0
    try:
        lower = abs(float(get(tolerance, "Lower", 0.0)))
    except (TypeError, ValueError):
        lower = 0.0
    factor = 180.0 / math.pi if unit == "deg" else 10.0
    return round(upper * factor, 6), round(lower * factor, 6)


def text_tolerance_mm(value: Any) -> tuple[float, float]:
    """Extract a simple ± tolerance from an Excel nominal cell."""
    s = text(value).replace(",", ".")
    match = re.search(r"±\s*(\d+(?:\.\d+)?)", s)
    if match:
        amount = float(match.group(1))
        return round(amount, 6), round(amount, 6)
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


def open_part_and_drawing(app, part_path: Path, drawing_path: Path):
    part = app.Documents.Open(str(part_path), True)
    drawing = app.Documents.Open(str(drawing_path), True)
    return part, drawing


def replace_drawing_reference(drawing: Any, original: Path, copied: Path) -> dict[str, int]:
    """Point all drawing view references at the copied IPT where possible."""
    inspected = 0
    replaced = 0
    verified = 0
    for sheet in iter_collection(get(drawing, "Sheets")):
        for view in iter_collection(get(sheet, "DrawingViews")):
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
            if Path(current_name).resolve().as_posix().lower() == original.resolve().as_posix().lower():
                # ReplaceReference belongs to FileDescriptor, not DocumentDescriptor.
                referenced_file.ReplaceReference(str(copied.resolve()))
                replaced += 1
            final_name = text(get(referenced_file, "FullFileName"))
            if final_name and Path(final_name).resolve().as_posix().lower() == copied.resolve().as_posix().lower():
                verified += 1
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
    for group_name in ("UserParameters", "ModelParameters"):
        for p in iter_collection(get(params, group_name)):
            expr = text(get(p, "Expression"))
            if not expr or not bool(get(p, "IsModifiable", True)):
                continue
            try:
                value = float(p.Value)
            except Exception:
                continue
            if not math.isfinite(value):
                continue
            unit = "deg" if re.search(r"deg|rad|°", expr, re.I) else "mm"
            result.append({"param": p, "name": text(get(p, "Name", "Unnamed")),
                           "expression": expr, "value_cm": value, "unit": unit})
    if dimensions:
        for record in result:
            value_mm = param_mm(record)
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


def param_mm(record: dict[str, Any]) -> float:
    value = float(record["param"].Value)
    return value * (180.0 / math.pi if record.get("unit") == "deg" else 10.0)


def set_param_mm(record: dict[str, Any], value_mm: float) -> None:
    unit = "deg" if record.get("unit") == "deg" else "mm"
    record["param"].Expression = f"{value_mm:.9f} {unit}"


def drawing_dimensions(drawing: Any) -> list[dict[str, Any]]:
    result = []
    for sheet in iter_collection(get(drawing, "Sheets")):
        dimensions = []
        for name in ("DrawingDimensions", "GeneralDimensions"):
            dimensions.extend(iter_collection(get(sheet, name)))
        if not dimensions:
            for view in iter_collection(get(sheet, "DrawingViews")):
                for name in ("DrawingDimensions", "GeneralDimensions"):
                    dimensions.extend(iter_collection(get(view, name)))
        for dim in dimensions:
            display = dimension_display_text(dim)
            value = get(dim, "ModelValue", None)
            if value is None:
                value = get(dim, "Value", None)
            unit = "deg" if re.search(r"deg|rad|°", display, re.I) else "mm"
            try:
                value_mm = float(value) * (180.0 / math.pi if unit == "deg" else 10.0)
            except (TypeError, ValueError):
                value_mm = parse_angle_deg(display) if unit == "deg" else parse_mm(display)
            if value_mm is None:
                continue
            result.append({"source_index": len(result),
                           "sheet": text(get(sheet, "Name", "Sheet")),
                           "dim": dim, "value_mm": float(value_mm), "text": display,
                           "value": float(value_mm), "unit": unit,
                           "tolerance_mm": dimension_tolerance_mm(dim, unit),
                           "attached_initial": get(dim, "Attached", None)})
    return result


def validate_drawing_dimensions(dimensions: Sequence[dict[str, Any]]) -> list[str]:
    """Return descriptions of dimensions that are no longer model-attached."""
    broken = []
    for index, record in enumerate(dimensions):
        initial = record.get("attached_initial")
        current = get(record["dim"], "Attached", None)
        if initial is True and current is False:
            broken.append(
                f"#{index} {record.get('text', '')!r} on {record.get('sheet', '')}"
            )
    return broken


def normalize_dimension_text(value: Any) -> str:
    """Normalize nominal dimension notation while retaining tolerances."""
    s = text(value).lower().replace("ё", "е")
    s = s.replace(",", ".").replace("−", "-")
    s = re.sub(r"<[^>]+>", "", s)
    s = re.sub(r"(?:\bmm\b|мм)", "", s)
    s = re.sub(r"\s+", "", s)
    return s


def match_changes(dimensions: Sequence[dict[str, Any]], changes: Sequence[Change], tol_mm: float) -> list[dict[str, Any]]:
    used: set[int] = set()
    matches = []
    def change_key(change: Change) -> tuple[Any, ...]:
        return (
            change.unit,
            round(change.old_mm, 9),
            round(change.new_min_mm if change.new_min_mm is not None else change.new_mm, 9),
            round(change.new_max_mm if change.new_max_mm is not None else change.new_mm, 9),
        )

    for change_index, change in enumerate(changes):
        candidates = [i for i, d in enumerate(dimensions)
            if i not in used
            and d.get("unit", "mm") == change.unit
            and abs(d["value_mm"] - change.old_mm) <= tol_mm]
        if len(candidates) > 1 and change.old_text:
            requested = normalize_dimension_text(change.old_text)
            exact = [i for i in candidates
                     if normalize_dimension_text(dimensions[i].get("text", "")) == requested]
            if exact:
                candidates = exact
        if len(candidates) > 1:
            requested_tolerance = text_tolerance_mm(change.old_text)
            def dimension_tolerance(index: int) -> tuple[float, float]:
                value = dimensions[index].get("tolerance_mm")
                if not isinstance(value, (tuple, list)) or len(value) != 2:
                    return (0.0, 0.0)
                return (float(value[0]), float(value[1]))

            tolerance_matches = [
                i for i in candidates
                if (
                    (requested_tolerance == (0.0, 0.0)
                     and dimension_tolerance(i) == (0.0, 0.0))
                    or (
                        requested_tolerance[0] == requested_tolerance[1]
                        and max(dimension_tolerance(i)) == requested_tolerance[0]
                    )
                )
            ]
            if tolerance_matches:
                candidates = tolerance_matches
        if len(candidates) != 1:
            identical_remaining = sum(
                change_key(other) == change_key(change)
                for other in changes[change_index:]
            )
            if len(candidates) > 1 and identical_remaining >= len(candidates):
                chosen = candidates[0]
                logging.warning(
                    "Неоднозначность строки Excel %s разрешена произвольно: "
                    "%s одинаковых строк имеют одинаковый номинал и диапазон",
                    change.row, identical_remaining,
                )
                used.add(chosen)
                matches.append({"dimension_index": chosen, "change": change})
                continue
            details = ", ".join(dimensions[i].get("text", "") for i in candidates)
            if candidates:
                logging.warning(
                    "Пропуск строки Excel %s: размер %s (%s) невозможно однозначно "
                    "идентифицировать на чертеже; найдено кандидатов: %s. "
                    "Добавьте дополнительное обозначение/позицию на чертёж и в таблицу.",
                    change.row, change.old_text or f"{change.old_mm:g} мм",
                    change.new_text or f"цель {change.new_mm:g} мм", details,
                )
            else:
                logging.warning(
                    "Пропуск строки Excel %s: размер %s не найден на чертеже. "
                    "Проверьте номинал, обозначение допуска и единицы измерения.",
                    change.row, change.old_text or f"{change.old_mm:g} мм",
                )
            continue
        i = candidates[0]
        used.add(i)
        matches.append({"dimension_index": i, "change": change})
    return matches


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


def validate_model(part: Any) -> list[str]:
    """Return model-health problems after an Inventor update."""
    problems = []
    document_status = get(part, "HealthStatus", None)
    try:
        if int(document_status) in BAD_HEALTH_STATUSES:
            problems.append(f"document HealthStatus={int(document_status)}")
    except (TypeError, ValueError):
        pass

    component_definition = get(part, "ComponentDefinition")
    bodies = get(component_definition, "SurfaceBodies")
    try:
        if bodies is None or int(get(bodies, "Count", 0)) == 0:
            problems.append("no SurfaceBodies")
    except (TypeError, ValueError):
        pass

    features = get(component_definition, "Features")
    for feature in iter_collection(features):
        status = get(feature, "HealthStatus", None)
        try:
            if int(status) in BAD_HEALTH_STATUSES:
                name = text(get(feature, "Name", type(feature).__name__))
                problems.append(f"feature {name} HealthStatus={int(status)}")
        except (TypeError, ValueError):
            pass
    return problems


def reopen_clean_documents(app: Any, part: Any, drawing: Any,
                           output_part: Path, output_drawing: Path,
                           original_part: Path) -> tuple[Any, Any]:
    """Discard unsaved COM state and reopen the last saved checkpoint."""
    for doc in (drawing, part):
        try:
            # Inventor Close(True) discards unsaved changes.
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
            values.append(parse_mm(dimension_display_text(d["dim"])) or np.nan)
    return np.asarray(values, dtype=float)


def apply_drawing_tolerances(targets: Sequence[dict[str, Any]], final_values: Sequence[float]) -> int:
    """Write measured min/max ranges as deviations around the final nominal."""
    updated = 0
    for target, nominal in zip(targets, final_values):
        dim = target["dim"]
        tolerance = get(dim, "Tolerance")
        if tolerance is None:
            continue
        low = float(target.get("target_min_mm", target["target_mm"])) - float(nominal)
        high = float(target.get("target_max_mm", target["target_mm"])) - float(nominal)
        factor = math.pi / 180.0 if target.get("unit") == "deg" else 0.1
        tolerance.SetToDeviation(high * factor, low * factor)
        updated += 1
    logging.info("Обновлено допусков в итоговом чертеже: %s", updated)
    return updated


def find_direct_pairs(jacobian: np.ndarray, current_values: np.ndarray,
                      parameters: Sequence[dict[str, Any]],
                      target_units: Sequence[str] | None = None,
                      value_tolerance_mm: float = 0.02,
                      slope_tolerance: float = 0.20,
                      cross_influence_tolerance: float = 0.05) -> list[dict[str, Any]]:
    """Find one-to-one model/drawing pairs that behave like direct dimensions."""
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
            # A direct parameter may legitimately influence derived dimensions
            # (for example 40 = 21 + 2*9.5).  The diagonal coefficient is the
            # primary criterion; cross influence is reported, not rejected.
            score = (
                abs(parameter_value - drawing_value)
                + abs(diagonal - 1.0)
                + cross
            )
            candidates.append((score, row, column, diagonal, cross))

    pairs = []
    used_rows = set()
    used_columns = set()
    for score, row, column, diagonal, cross in sorted(candidates):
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
        })
    return pairs


def solve(app: Any, part: Any, drawing: Any, parameters: list[dict[str, Any]], targets: list[dict[str, Any]], eps_mm: float,
          max_iter: int, tolerance_mm: float, max_step_mm: float,
          output_part: Path | None = None, output_drawing: Path | None = None,
          original_part: Path | None = None,
          monitor_dimensions: Sequence[dict[str, Any]] | None = None,
          solve_report: dict[str, Any] | None = None,
          direct_anchor_weight: float = 10.0) -> tuple[np.ndarray, Any, Any, list[dict[str, Any]]]:
    # measure() expects dimension records, not bare COM dimension objects.
    target_dims = targets
    dimension_records = list(monitor_dimensions or targets)

    def save_checkpoint() -> None:
        """Persist the last known-good Inventor state for safe rollbacks."""
        if output_part is None or output_drawing is None:
            return
        try:
            part.Save()
            drawing.Save()
            logging.info("Сохранена контрольная точка рабочего состояния")
        except Exception:
            logging.exception("Не удалось сохранить контрольную точку рабочего состояния")

    def refresh_after_rollback() -> None:
        nonlocal part, drawing, parameters, dimension_records
        if output_part is None or output_drawing is None or original_part is None:
            return
        part, drawing = reopen_clean_documents(
            app, part, drawing, output_part, output_drawing, original_part
        )
        refreshed_dimensions = drawing_dimensions(drawing)
        for target in targets:
            source_index = target.get("source_index")
            if source_index is not None and source_index < len(refreshed_dimensions):
                target["dim"] = refreshed_dimensions[source_index]["dim"]
        for record in dimension_records:
            source_index = record.get("source_index")
            if source_index is not None and source_index < len(refreshed_dimensions):
                record["dim"] = refreshed_dimensions[source_index]["dim"]
        dimension_records = refreshed_dimensions
        parameters = all_part_parameters(part, dimension_records)
        rebuild(app, part, drawing)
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
    direct_parameter_by_row: dict[int, dict[str, Any]] = {}
    direct_discovered_names: set[str] = set()
    unstable_parameter_names: set[str] = set()
    initial_parameter_expressions = {
        record["name"]: text(get(record["param"], "Expression"))
        for record in parameters
    }
    relevant_parameter_names: set[str] = set()

    def finish(values: np.ndarray):
        # Restore parameters proven not to influence any target dimension.
        current_records = all_part_parameters(part, dimension_records)
        restored = []
        for record in current_records:
            name = record["name"]
            if name in initial_parameter_expressions and (
                name in unstable_parameter_names or name not in relevant_parameter_names
            ):
                try:
                    record["param"].Expression = initial_parameter_expressions[name]
                    restored.append(name)
                except Exception:
                    logging.exception("Не удалось восстановить неактивный параметр %s", name)
        if restored:
            rebuild(app, part, drawing)
            values = measure(target_dims)
            logging.info("Восстановлены исходные значения неактивных параметров: %s", ", ".join(restored))
        if solve_report is not None:
            solve_report["initial_values"] = base.copy()
            solve_report["target_values"] = target_values.copy()
            solve_report["final_values"] = values.copy()
            solve_report["direct_by_row"] = dict(direct_parameter_by_row)
            solve_report["unstable_parameters"] = sorted(unstable_parameter_names)
        return values, part, drawing, parameters

    def all_targets_in_range(values: np.ndarray) -> bool:
        return bool(np.all(values >= target_min_values - tolerance_mm)
                    and np.all(values <= target_max_values + tolerance_mm))

    def check_integrity(stage: str) -> bool:
        if output_part is None or output_drawing is None or original_part is None:
            return True
        model_problems = validate_model(part)
        if model_problems:
            logging.error(
                "Модель повреждена на этапе %s: %s",
                stage, "; ".join(model_problems),
            )
            refresh_after_rollback()
            logging.warning("Модель откатана и переоткрыта из последней контрольной точки")
            return False
        broken = validate_drawing_dimensions(dimension_records)
        if broken:
            logging.error("Размеры отсоединились на этапе %s: %s", stage, "; ".join(broken))
            refresh_after_rollback()
            logging.warning(
                "Состояние откатано; расчёт матрицы продолжается со следующего параметра"
            )
            return False
        return True

    for iteration in range(max_iter):
        current = measure(target_dims)
        residual = target_values - current
        # Being inside a tolerance range is enough for the final pass, but we
        # continue optimizing toward range midpoints while iterations remain.
        if float(np.sqrt(np.mean(np.square(residual)))) <= tolerance_mm:
            return finish(current)

        jacobian = np.zeros((len(targets), len(parameters)))
        parameter_count = len(parameters)
        restart_after_rollback = False
        for j in range(parameter_count):
            record = parameters[j]
            if record["name"] in unstable_parameter_names:
                logging.info("Параметр %s пропущен: ранее стабильно повреждал модель", record["name"])
                continue
            old_expression = text(get(record["param"], "Expression"))
            perturbation_valid = True
            try:
                record["iteration_expression"] = old_expression
                set_param_mm(record, param_mm(record) + eps_mm)
                rebuild(app, part, drawing)
                perturbation_valid = check_integrity(f"возмущение параметра {record['name']}")
                if not perturbation_valid:
                    unstable_parameter_names.add(record["name"])
                    logging.warning(
                        "Параметр %s отложен: его одиночное изменение повреждает модель "
                        "или отсоединяет чертёж; повторные пробы отключены",
                        record["name"],
                    )
                    restart_after_rollback = True
                else:
                    perturbed = measure(target_dims)
                    if not np.isnan(perturbed).any():
                        jacobian[:, j] = (perturbed - current) / eps_mm
            except Exception as exc:
                logging.error(
                    "Ошибка построения при возмущении параметра %s: %s",
                    record["name"], exc,
                )
                try:
                    refresh_after_rollback()
                except Exception:
                    logging.exception("Не удалось откатить модель после ошибки построения")
                unstable_parameter_names.add(record["name"])
                logging.warning(
                    "Параметр %s отложен после ошибки построения; повторные пробы отключены",
                    record["name"],
                )
                restart_after_rollback = True
            finally:
                try:
                    record["param"].Expression = old_expression
                    rebuild(app, part, drawing)
                except Exception:
                    # If integrity checking reopened the documents, the old
                    # COM object is invalid and has already been discarded.
                    pass

            if restart_after_rollback:
                # refresh_after_rollback replaces the COM objects and the
                # parameter records. Do not continue iterating over stale
                # records from the old document instance.
                break

        if restart_after_rollback:
            # A parameter that broke the model must not remain changed in the
            # saved checkpoint. Restore it before the next Jacobian pass.
            for record in parameters:
                name = record["name"]
                if name not in unstable_parameter_names:
                    continue
                initial_expression = initial_parameter_expressions.get(name)
                if initial_expression:
                    try:
                        record["param"].Expression = initial_expression
                    except Exception:
                        logging.exception("Не удалось вернуть нестабильный параметр %s", name)
                relevant_parameter_names.discard(name)
                direct_discovered_names.discard(name)
                for row, direct in list(direct_parameter_by_row.items()):
                    if direct.get("name") == name:
                        direct_parameter_by_row.pop(row, None)
            rebuild(app, part, drawing)
            save_checkpoint()
            current = measure(target_dims)
            continue

        for column, record in enumerate(parameters):
            if float(np.max(np.abs(jacobian[:, column]))) >= 1e-8:
                relevant_parameter_names.add(record["name"])

        target_units = [target.get("unit", "mm") for target in targets]
        direct_pairs = [
            pair for pair in find_direct_pairs(jacobian, current, parameters, target_units)
            if parameters[pair["column"]]["name"] not in direct_discovered_names
        ]
        accepted_direct_names = set()
        for pair in direct_pairs:
            record = parameters[pair["column"]]
            if record["name"] in accepted_direct_names:
                continue
            row = pair["row"]
            step = (target_values[row] - current[row]) / pair["diagonal"]
            if abs(step) < 1e-9:
                accepted_direct_names.add(record["name"])
                direct_discovered_names.add(record["name"])
                relevant_parameter_names.add(record["name"])
                direct_parameter_by_row[row] = {
                    "name": record["name"],
                    "model_start_mm": param_mm(record),
                    "model_final_mm": param_mm(record),
                }
                continue

            expressions_before = [text(get(item["param"], "Expression")) for item in parameters]
            current_before = current.copy()
            set_param_mm(record, param_mm(record) + float(step))
            rebuild(app, part, drawing)
            direct_valid = check_integrity(
                f"прямая пара {record['name']}, итерация {iteration + 1}"
            )
            if direct_valid:
                candidate = measure(target_dims)
                other_rows = np.delete(candidate - current_before, row)
                target_improved = abs(target_values[row] - candidate[row]) < abs(target_values[row] - current_before[row])
                other_impact = float(np.max(np.abs(other_rows))) if len(other_rows) else 0.0
            else:
                candidate = current_before
                target_improved = False
                other_impact = float("inf")

            if direct_valid and target_improved:
                current = candidate
                accepted_direct_names.add(record["name"])
                direct_discovered_names.add(record["name"])
                relevant_parameter_names.add(record["name"])
                direct_parameter_by_row[row] = {
                    "name": record["name"],
                    "model_start_mm": param_mm(record) - float(step),
                    "model_final_mm": param_mm(record),
                }
                logging.info(
                    "Прямая пара принята: %s -> размер строки %s, шаг %.6f мм, "
                    "J=%.6f, изменение остальных=%.6f мм",
                    record["name"], row, float(step), pair["diagonal"], other_impact,
                )
                # A later sensitivity probe may break an Inventor feature.
                # Keep this accepted direct change in the rollback checkpoint.
                save_checkpoint()
            else:
                for item, expression in zip(parameters, expressions_before):
                    try:
                        item["param"].Expression = expression
                    except Exception:
                        pass
                rebuild(app, part, drawing)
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
            if float(np.sqrt(np.mean(np.square(residual)))) <= tolerance_mm:
                return finish(current)
            continue

        inactive_columns = [
            column for column in range(jacobian.shape[1])
            if float(np.max(np.abs(jacobian[:, column]))) < 1e-8
        ]
        if inactive_columns:
            logging.info(
                "Параметры без влияния на целевые размеры зафиксированы: %s",
                ", ".join(parameters[column]["name"] for column in inactive_columns),
            )
        unstable_columns = [
            column for column, record in enumerate(parameters)
            if record["name"] in unstable_parameter_names
        ]
        augmented_matrix = jacobian
        augmented_residual = residual
        if direct_discovered_names:
            anchor_rows = []
            for column, record in enumerate(parameters):
                if record["name"] in direct_discovered_names:
                    row = np.zeros(len(parameters), dtype=float)
                    row[column] = math.sqrt(direct_anchor_weight)
                    anchor_rows.append(row)
            if anchor_rows:
                augmented_matrix = np.vstack([jacobian, np.asarray(anchor_rows)])
                augmented_residual = np.hstack([residual, np.zeros(len(anchor_rows))])
        delta, *_ = np.linalg.lstsq(augmented_matrix, augmented_residual, rcond=None)
        if inactive_columns:
            delta[inactive_columns] = 0.0
        if unstable_columns:
            delta[unstable_columns] = 0.0
        if not len(parameters):
            logging.warning("Не осталось параметров для остаточного решения")
            return finish(current)
        if not np.isfinite(delta).all() or np.max(np.abs(delta)) < 1e-9:
            logging.warning(
                "Матрица чувствительности не даёт ненулевого решения; "
                "состояние модели сохраняется, дальнейшие изменения не применяются"
            )
            return finish(current)
        old_error = float(np.max(np.abs(residual)))
        old_metric = float(np.sqrt(np.mean(np.square(residual))))
        base_expressions = [text(get(record["param"], "Expression")) for record in parameters]
        accepted = False
        accepted_alpha = None
        new_error = old_error

        # Backtracking line search: do not stop the whole solve because the
        # full linearized step is too large or breaks drawing references.
        for alpha in (1.0, 0.5, 0.25, 0.125, 0.0625, 0.03125):
            for record, expression in zip(parameters, base_expressions):
                record["param"].Expression = expression
            rebuild(app, part, drawing)

            for record, step in zip(parameters, delta):
                set_param_mm(
                    record,
                    param_mm(record) + float(np.clip(alpha * step, -max_step_mm, max_step_mm)),
                )
            rebuild(app, part, drawing)
            if not check_integrity(f"итерация {iteration + 1}, alpha={alpha:g}"):
                continue

            candidate = measure(target_dims)
            if np.isnan(candidate).any():
                continue
            candidate_residual = target_values - candidate
            new_error = float(np.max(np.abs(candidate_residual)))
            new_metric = float(np.sqrt(np.mean(np.square(candidate_residual))))
            if new_metric < old_metric:
                accepted = True
                accepted_alpha = alpha
                break

        if not accepted:
            for record, expression in zip(parameters, base_expressions):
                record["param"].Expression = expression
            rebuild(app, part, drawing)
            logging.warning(
                "Итерация %s не улучшила RMS-метрику ни при одном размере шага; "
                "состояние откатано, решение продолжается",
                iteration + 1,
            )
            continue

        logging.info(
            "Итерация %s принята с alpha=%.5g: RMS %.6f -> %.6f мм; max=%.6f мм",
            iteration + 1, accepted_alpha, old_metric, new_metric, new_error,
        )
        save_checkpoint()
        for record in parameters:
            record.pop("iteration_expression", None)
    return finish(measure(target_dims))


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
    targets = [{"dim": dimensions[m["dimension_index"]]["dim"],
                "target_mm": m["change"].new_mm} for m in matches]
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
