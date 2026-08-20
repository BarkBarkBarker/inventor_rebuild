# preprocessing.py
# -*- coding: utf-8 -*-

"""
Preprocessing:
- найти .ipt / .idw / .xlsx в папке;
- создать рабочую копию;
- подключить Inventor;
- прочитать параметры модели;
- определить зависимости параметров;
- заморозить проблемные параметры;
- прочитать размеры чертежа через table_matching;
- сопоставить таблицу и чертёж через table_matching;
- построить первичную карту размер -> параметры;
- передать данные в logic.py.
"""

from __future__ import annotations

import argparse
import datetime
import json
import logging
import math
import re
import shutil
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Iterable

import numpy as np

import table_matching as tm


logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
)


# ============================================================
# Константы
# ============================================================

TAPER_ANGLE_ATTRS = (
    "TaperAngle",
    "TaperAngle1",
    "TaperAngle2",
    "TaperAngleLeft",
    "TaperAngleRight",
    "DraftAngle",
    "Draft",
    "Taper",
)

PARAM_DEPENDENCY_RE = r"(?<!\w){name}(?!\w)"


# ============================================================
# Структуры данных
# ============================================================

@dataclass
class ModelParameter:
    name: str
    value: float
    unit: str
    expression: str

    is_modifiable: bool = True
    is_reference: bool = False

    dependencies: list[str] = field(default_factory=list)
    referenced_by: list[str] = field(default_factory=list)

    blacklist_kind: str = ""   # "model" | "drawing" | ""

    owner: str = ""

    status: str = "active"
    status_reason: str = ""

    baseline_value: float = 0.0
    probe_step: float = 0.0
    safe_step: float = 0.0

    group_color: int = -1


@dataclass
class TargetDimension:
    table_row: int
    drawing_index: int

    reference_key: str
    sheet: str
    view_name: str
    text: str

    unit: str

    current_value: float
    target_value: float
    target_min: float
    target_max: float

    has_explicit_range: bool = False

    failure_category: str = ""  # "no_influence" | "model_break" | "drawing_break" | "conflict"

    weight: float = 1.0
    status: str = "active"
    status_reason: str = ""

    parameter_links: list[str] = field(default_factory=list)
    map_confidence: float = 0.0

    direct_parameter: str | None = None
    final_value: float | None = None

    direct_parameter: str | None = None
    direct_exclusive: bool = False


@dataclass
class PreprocessResult:
    part_path: Path
    drawing_path: Path
    table_path: Path

    work_part: Path
    work_drawing: Path

    parameters: list[ModelParameter]
    drawing_dimensions: list[tm.DrawingDimension]
    table_rows: list[tm.TableRow]
    match_results: list[tm.MatchResult]
    targets: list[TargetDimension]

    baseline_feature_state: dict[str, dict[str, Any]] = field(default_factory=dict)

    messages: list[str] = field(default_factory=list)


# ============================================================
# COM helpers
# ============================================================

def _com_get(obj: Any, name: str, default: Any = None) -> Any:
    try:
        value = getattr(obj, name)
        if value is not None:
            return value
    except Exception:
        pass

    try:
        import pythoncom

        oleobj = obj._oleobj_
        dispid = oleobj.GetIDsOfNames(name)
        return oleobj.Invoke(dispid, 0, pythoncom.DISPATCH_PROPERTYGET, 1)
    except Exception:
        return default


def _com_text(value: Any) -> str:
    return "" if value is None else str(value).strip()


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


def _print_matching_summary(pre: PreprocessResult) -> None:
    counts: dict[str, int] = {}

    for match in pre.match_results:
        counts[match.status] = counts.get(match.status, 0) + 1

    print("Статусы сопоставления таблицы:")

    for status, count in sorted(counts.items()):
        print(f"  {status}: {count}")

    bad_statuses = {
        "unresolved",
        "not_found",
        "skipped_invalid",
        "not_processed",
    }

    for match in pre.match_results:
        if match.status not in bad_statuses:
            continue

        if 0 <= match.table_index < len(pre.table_rows):
            table_row = pre.table_rows[match.table_index]

            print(
                f"  Excel row {table_row.row}: {match.status}; "
                f"old={table_row.raw_old!r}, new={table_row.raw_new!r}, "
                f"view={table_row.view_name!r}, message={match.message!r}"
            )

    print(f"Создано целевых размеров: {len(pre.targets)}")

    active_targets = sum(
        1
        for t in pre.targets
        if t.status == "active" and t.weight > 0.0
    )

    print(f"Активных целевых размеров: {active_targets}")


def debug_influence_for_rows(
    session: "InventorSession",
    pre: "PreprocessResult",
    excel_rows: Sequence[int] = (18, 19),
    probe_rel: float = 0.02,
    min_step: float = 0.02,
    influence_eps: float = 1e-3,
) -> list[str]:
    """
    Отладка: для указанных строк таблицы перебирает ВСЕ параметры модели
    (включая замороженные и reference) и для каждого делает пробы +δ и -δ.

    Для каждой пробы печатает:
      - изменение целевых размеров интересующих строк;
      - ломает ли параметр (rebuild / health / отвал размеров / NaN);
    Для здоровых влияющих параметров дополнительно печатает,
    на какие ещё размеры чертежа они влияют.

    Возвращает список имён здоровых влияющих параметров.
    """
    all_dims = session.drawing_dimensions

    interest = [t for t in pre.targets if t.table_row in set(excel_rows)]
    if not interest:
        logging.warning("DEBUG: не найдены целевые размеры для строк %s", excel_rows)
        return []

    interest_idx = [t.drawing_index for t in interest]
    interest_label = "/".join(str(t.table_row) for t in interest)

    # drawing_index -> строка Excel (для целевых размеров)
    target_row_by_dim_index = {t.drawing_index: t.table_row for t in pre.targets}

    def read_all_values() -> np.ndarray:
        vals = []
        for d in all_dims:
            mv = _com_get(d.dim, "ModelValue", None)
            if mv is None:
                mv = _com_get(d.dim, "Value", None)
            factor = 180.0 / math.pi if d.unit == "deg" else 10.0
            try:
                vals.append(float(mv) * factor)
            except Exception:
                vals.append(np.nan)
        return np.asarray(vals)

    def read_attached() -> list[bool]:
        out = []
        for d in all_dims:
            try:
                out.append(bool(_com_get(d.dim, "Attached", True)))
            except Exception:
                out.append(False)
        return out

    logging.info("=" * 100)
    logging.info(
        "DEBUG ВЛИЯНИЙ: строки %s (%s)",
        interest_label,
        "; ".join(f"row{t.table_row}={t.text!r}" for t in interest),
    )
    logging.info("=" * 100)

    session.restore_baseline()
    base_values = read_all_values()
    base_attached = read_attached()
    base_health = set(session.model_health_issues())

    healthy_influencers: list[str] = []

    for name in sorted(session.parameters_by_name):
        rec = session.parameters_by_name[name]
        p = session.parameter_objects.get(name)
        if p is None:
            continue

        base = rec.baseline_value
        step = max(abs(base) * probe_rel, min_step)

        probe_lines: list[str] = []
        any_influence = False
        healthy = False
        best_side: list[tuple[int, float]] = []

        for sign in (1.0, -1.0):
            delta = sign * step

            try:
                p.Expression = f"{base + delta:.9f} {rec.unit}"
            except Exception as exc:
                probe_lines.append(
                    f"  sign={sign:+.0f}: не удалось задать значение ({exc})"
                )
                continue

            rebuild_ok = session.rebuild()
            health_new = set(session.model_health_issues()) - base_health
            attached = read_attached()
            orphans = [
                i for i in range(len(all_dims))
                if base_attached[i] and not attached[i]
            ]
            vals = read_all_values()
            d_all = vals - base_values
            d_interest = [float(d_all[i]) for i in interest_idx]

            nan_found = bool(np.isnan(vals).any())
            breaks = (not rebuild_ok) or bool(health_new) or bool(orphans) or nan_found

            sig = max((abs(x) for x in d_interest), default=0.0) > influence_eps
            if sig:
                any_influence = True

            if sig and not breaks:
                healthy = True
                best_side = [
                    (i, float(d_all[i]))
                    for i in range(len(all_dims))
                    if abs(float(d_all[i])) > influence_eps
                    and i not in interest_idx
                ]

            broken_desc: list[str] = []
            if not rebuild_ok:
                broken_desc.append("rebuild")
            if health_new:
                broken_desc.append("health: " + "; ".join(sorted(health_new)))
            if orphans:
                broken_desc.append(
                    "отвал размеров: "
                    + ", ".join(f"#{i} {all_dims[i].text!r}" for i in orphans)
                )
            if nan_found:
                broken_desc.append("NaN-значения")

            probe_lines.append(
                "  sign={:+.0f}: d[{}] = {}; ломает={}".format(
                    sign,
                    interest_label,
                    ", ".join(f"{x:+.5f}" for x in d_interest),
                    "НЕТ" if not breaks else "ДА (" + "; ".join(broken_desc) + ")",
                )
            )

            session.restore_baseline()

        if not any_influence:
            continue

        logging.info(
            "ПАРАМЕТР %s (статус=%s, base=%.6g %s):",
            name,
            rec.status,
            base,
            rec.unit,
        )
        for line in probe_lines:
            logging.info(line)

        if healthy:
            healthy_influencers.append(name)
            logging.info("  -> ЗДОРОВЫЙ влияющий параметр")
            if best_side:
                logging.info("     Побочные влияния (кроме строк %s):", interest_label)
                for dim_index, dv in best_side:
                    dim = all_dims[dim_index]
                    row_tag = ""
                    if dim_index in target_row_by_dim_index:
                        row_tag = f" [целевая строка {target_row_by_dim_index[dim_index]}]"
                    logging.info(
                        "       #%s %r view=%r %s: d=%+.5f%s",
                        dim_index,
                        dim.text,
                        dim.view_name,
                        dim.unit,
                        dv,
                        row_tag,
                    )
            else:
                logging.info("     Побочных влияний нет (параметр эксклюзивный)")
        else:
            logging.info("  -> влияет, но ЛОМАЕТ модель/чертёж во всех пробах")

    logging.info("=" * 100)
    logging.info(
        "DEBUG ВЛИЯНИЙ итог: здоровые влияющие параметры для строк %s: %s",
        interest_label,
        ", ".join(healthy_influencers) if healthy_influencers else "НЕ НАЙДЕНЫ",
    )
    logging.info("=" * 100)

    session.restore_baseline()
    return healthy_influencers

# ============================================================
# Inventor session
# ============================================================

class InventorSession:
    """
    Весь обмен с Inventor сосредоточен здесь.
    """

    def __init__(
        self,
        part_path: Path,
        drawing_path: Path,
        table_path: Path,
        visible: bool = True,
    ) -> None:
        self.part_path = Path(part_path).resolve()
        self.drawing_path = Path(drawing_path).resolve()
        self.table_path = Path(table_path).resolve()

        self.visible = visible

        ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        self.work_dir = self.part_path.parent / f"_fit_work_{ts}"
        self.work_dir.mkdir(parents=True, exist_ok=True)

        self.work_part = self.work_dir / f"{self.part_path.stem}_work.ipt"
        self.work_drawing = self.work_dir / f"{self.drawing_path.stem}_work.idw"

        self.app: Any = None
        self.part: Any = None
        self.drawing: Any = None

        self.parameter_objects: dict[str, Any] = {}
        self.parameters_by_name: dict[str, ModelParameter] = {}

        self.baseline_expressions: dict[str, str] = {}
        self.baseline_feature_state: dict[str, dict[str, Any]] = {}

        self.drawing_dimensions: list[tm.DrawingDimension] = []

        self.rebuild_count = 0

    # --------------------------------------------------------
    # files / open
    # --------------------------------------------------------

    @staticmethod
    def find_input_files(folder: str | Path) -> tuple[Path, Path, Path]:
        folder = Path(folder)

        if not folder.exists():
            raise FileNotFoundError(f"Папка не найдена: {folder}")

        part = None
        drawing = None
        table = None

        for p in sorted(folder.glob("*.ipt")):
            if not p.name.startswith("~$"):
                part = p
                break

        for p in sorted(folder.glob("*.idw")):
            if not p.name.startswith("~$"):
                drawing = p
                break

        for p in sorted(folder.glob("*.xlsx")):
            if not p.name.startswith("~$"):
                table = p
                break

        if table is None:
            for p in sorted(folder.glob("*.csv")):
                if not p.name.startswith("~$"):
                    table = p
                    break

        if part is None:
            raise FileNotFoundError(f"В папке {folder} не найден .ipt файл")

        if drawing is None:
            raise FileNotFoundError(f"В папке {folder} не найден .idw файл")

        if table is None:
            raise FileNotFoundError(f"В папке {folder} не найден .xlsx/.csv файл")

        return part, drawing, table

    def open(self) -> None:
        import time 
        shutil.copy2(self.part_path, self.work_part)
        shutil.copy2(self.drawing_path, self.work_drawing)

        import pythoncom
        import win32com.client

        pythoncom.CoInitialize()

        # DispatchEx ВСЕГДА создаёт новый экземпляр,
        # не подключаясь к leftover-зомби из ROT.
        self.app = win32com.client.DispatchEx("Inventor.Application")

        # Ждём готовности и только потом показываем окно.
        for _ in range(60):
            try:
                self.app.Visible = bool(self.visible)
                break
            except Exception:
                time.sleep(0.5)

        try:
            self.app.SilentOperation = True
        except Exception:
            pass
        if not self.visible:
            try:
                self.app.ScreenUpdating = False
            except Exception:
                pass

        self.part = self.app.Documents.Open(str(self.work_part), True)
        self.drawing = self.app.Documents.Open(str(self.work_drawing), True)

        try:
            self.app.Visible = bool(self.visible)
        except Exception:
            pass
        
        try:
            self.part = win32com.client.CastTo(self.part, "PartDocument")
        except Exception:
            pass
        try:
            self.drawing = win32com.client.CastTo(self.drawing, "DrawingDocument")
        except Exception:
            pass

        self._replace_drawing_reference(self.part_path, self.work_part)
        try:
            self.drawing.Save()
        except Exception:
            logging.exception("Не удалось сохранить чертёж после переназначения ссылки")

        self.rebuild()
        self.baseline_feature_state = self._capture_feature_state()

    def reopen_clean(self) -> None:
        """
        Закрыть документы и переоткрыть с диска.
        Гарантированно здоровое состояние, если rollback не помог.
        """
        import win32com.client

        for doc in (self.drawing, self.part):
            try:
                doc.Close(True)
            except Exception:
                pass

        self.part = self.app.Documents.Open(str(self.work_part), True)
        self.drawing = self.app.Documents.Open(str(self.work_drawing), True)

        try:
            self.part = win32com.client.CastTo(self.part, "PartDocument")
        except Exception:
            pass
        try:
            self.drawing = win32com.client.CastTo(self.drawing, "DrawingDocument")
        except Exception:
            pass

        self._replace_drawing_reference(self.part_path, self.work_part)
        self.rebuild()
        self.baseline_feature_state = self._capture_feature_state()
        self.drawing_dimensions = tm.process_drawing(self.drawing, debug_print=False)

    def _replace_drawing_reference(self, old_part: Path, new_part: Path) -> None:
        old_resolved = Path(old_part).resolve().as_posix().lower()
        new_resolved = Path(new_part).resolve().as_posix().lower()

        old_name = Path(old_part).name.lower()
        new_name = Path(new_part).name.lower()

        replaced = 0
        verified = 0

        sheets = _com_get(self.drawing, "Sheets")

        for sheet in _iter_com_collection(sheets):
            views = _com_get(sheet, "DrawingViews")

            for view in _iter_com_collection(views):
                descriptor = _com_get(view, "ReferencedDocumentDescriptor")

                if descriptor is None:
                    continue

                referenced_file = _com_get(descriptor, "ReferencedFileDescriptor")

                if referenced_file is None:
                    continue

                current_name = _com_text(_com_get(referenced_file, "FullFileName"))

                if not current_name:
                    current_name = _com_text(_com_get(descriptor, "FullDocumentName"))

                if not current_name:
                    continue

                current_file_name = Path(current_name).name.lower()

                try:
                    current_resolved = Path(current_name).resolve().as_posix().lower()
                except Exception:
                    current_resolved = current_name.lower()

                if current_resolved == new_resolved or current_file_name == new_name:
                    verified += 1
                elif current_resolved == old_resolved or current_file_name == old_name:
                    try:
                        referenced_file.ReplaceReference(str(Path(new_part).resolve()))
                        replaced += 1
                    except Exception:
                        logging.exception(
                            "Не удалось заменить ссылку вида на рабочую деталь"
                        )

        logging.info(
            "Ссылки чертежа: заменено=%s, уже на рабочую деталь=%s",
            replaced,
            verified,
        )

    def close(self) -> None:
        import gc

        for doc in (self.drawing, self.part):
            try:
                if doc is not None:
                    doc.Close(True)
            except Exception:
                logging.exception("Не удалось закрыть документ")

        self.part = None
        self.drawing = None
        gc.collect()

        try:
            if self.app is not None:
                self.app.Quit()
        except Exception:
            logging.exception("Не удалось завершить Inventor")

        self.app = None
        gc.collect()

        try:
            import pythoncom
            pythoncom.CoUninitialize()
        except Exception:
            pass

        logging.info("Inventor закрыт")


        # --------------------------------------------------------
    
    # --------------------------------------------------------
    # transactions / rollback ("Ctrl+Z")
    # --------------------------------------------------------
    
    def begin_transaction(self, name: str):
        """Начинает транзакцию по детали и чертежу одновременно."""
        tm = self.app.TransactionManager
        t_part = tm.StartTransaction(self.part, name)
        t_draw = tm.StartTransaction(self.drawing, name + "_drawing")
        return (t_part, t_draw)

    def abort_transaction(self, tx) -> None:
        t_part, t_draw = tx
        for t in (t_draw, t_part):
            try:
                if t is not None:
                    t.Abort()
            except Exception:
                logging.exception("Не удалось прервать транзакцию")

    def end_transaction(self, tx) -> None:
        t_part, t_draw = tx
        for t in (t_part, t_draw):
            try:
                if t is not None:
                    t.End()
            except Exception:
                logging.exception("Не удалось завершить транзакцию")

    def is_clean(self, targets) -> bool:
        """Текущее состояние полностью здорово (health + orphans)."""
        if self.model_health_issues():
            return False
        if self.check_target_orphans(targets):
            return False
        return True

    def ensure_clean(self, targets) -> bool:
        """
        Если после отката состояние всё ещё повреждено (размеры чертежа
        не прицепились обратно, операции остались sick) — переоткрываем
        документы с диска и проверяем ещё раз.
        """
        if self.is_clean(targets):
            return True

        logging.warning(
            "Состояние после отката всё ещё повреждено. "
            "Переоткрытие документов с чистых рабочих файлов."
        )
        self.reopen_clean()

        if self.is_clean(targets):
            return True

        logging.error("Даже после переоткрытия состояние не чистое!")
        return False

    def reopen_clean(self) -> None:
        """Полный сброс: закрыть документы и открыть заново с диска."""
        import gc
        import win32com.client

        for doc in (self.drawing, self.part):
            try:
                if doc is not None:
                    doc.Close(True)
            except Exception:
                logging.exception("Не удалось закрыть документ при переоткрытии")

        self.part = None
        self.drawing = None
        gc.collect()

        self.part = self.app.Documents.Open(str(self.work_part), True)
        self.drawing = self.app.Documents.Open(str(self.work_drawing), True)

        try:
            self.part = win32com.client.CastTo(self.part, "PartDocument")
        except Exception:
            pass
        try:
            self.drawing = win32com.client.CastTo(self.drawing, "DrawingDocument")
        except Exception:
            pass

        self._replace_drawing_reference(self.part_path, self.work_part)
        self.rebuild()

        # Обновляем COM-кэши (старые объекты больше недействительны)
        self.parameter_objects = {}
        self.parameters_by_name = {}
        self.list_parameters()
        self.read_drawing_dimensions()
        self.baseline_feature_state = self._capture_feature_state()


    # --------------------------------------------------------
    # rebuild / health
    # --------------------------------------------------------

    def rebuild(self) -> bool:
        try:
            try:
                self.part.Update2(True)
            except Exception:
                self.part.Update()
        except Exception:
            logging.exception("Не удалось обновить деталь")
            return False

        try:
            try:
                self.drawing.Update2(True)
            except Exception:
                self.drawing.Update()
        except Exception:
            logging.exception("Не удалось обновить чертёж")

        try:
            self.app.CommandManager.ControlDefinitions.Item("AppUpdateAllCmd").Execute()
        except Exception:
            pass

        self.rebuild_count += 1
        return True

    def _capture_feature_state(self) -> dict[str, dict[str, Any]]:
        state: dict[str, dict[str, Any]] = {}
        comp_def = _com_get(self.part, "ComponentDefinition")
        features = _com_get(comp_def, "Features")
        if features is None:
            return state

        for index, feature in enumerate(_iter_com_collection(features)):
            name = _com_text(_com_get(feature, "Name", "")) or f"feature_{index}"

            suppressed = False
            for attr in ("Suppressed", "IsSuppressed"):
                value = _com_get(feature, attr, None)
                if value is None:
                    continue
                try:
                    suppressed = bool(value)
                    break
                except Exception:
                    continue

            # HealthStatus/HealthState — это enum (int). Сохраняем как int,
            # чтобы сравнение работало независимо от кодировки enum.
            health = None
            for attr in ("HealthStatus", "HealthState"):
                value = _com_get(feature, attr, None)
                if value is not None:
                    try:
                        health = int(value)
                    except (TypeError, ValueError):
                        health = str(value)
                    break

            state[name] = {"suppressed": suppressed, "health": health}

        return state

    def model_health_issues(self) -> list[str]:
        """
        Надёжная проверка: ЛЮБОЕ изменение health/suppression операции
        относительно baseline считается поломкой.
        Не зависит от того, как Inventor кодирует enum.
        """
        issues: list[str] = []
        current_state = self._capture_feature_state()

        for name, current in current_state.items():
            baseline = self.baseline_feature_state.get(name, {})

            if current["health"] != baseline.get("health"):
                issues.append(
                    f"{name}: health {baseline.get('health')} -> {current['health']}"
                )

            if current["suppressed"] and not baseline.get("suppressed", False):
                issues.append(f"{name}: операция подавлена")

        return issues

    def _read_dim_value(self, dim_record: Any, unit: str) -> float | None:
        dim = dim_record.dim

        model_value = _com_get(dim, "ModelValue", None)

        if model_value is None:
            model_value = _com_get(dim, "Value", None)

        try:
            # ModelValue хранится во ВНУТРЕННИХ единицах Inventor:
            #   см      -> мм  : * 10
            #   радианы -> град: * 180/pi
            #
            # Коэффициенты 0.1 и pi/180 нужны только ПРИ ЗАПИСИ
            # допусков (SetToDeviation), но не при чтении!
            factor = 180.0 / math.pi if unit == "deg" else 10.0

            return float(model_value) * factor
        except Exception:
            return None

    def apply_target_tolerances(self, targets: Sequence[TargetDimension]) -> int:
        """
        Очищает все допуски и наносит диапазоны из таблицы.

        Важно: размеры ищутся заново после финальной регенерации,
        допуск считается от ЖИВОГО значения размера, поэтому чертёж
        и отчёт всегда согласованы.
        """

        # Свежее чтение размеров: старые COM-ссылки после регенераций
        # могут указывать не на те размеры.
        fresh_dims = tm.process_drawing(self.drawing, debug_print=False)
        self.drawing_dimensions = fresh_dims

        cleared = 0

        for dim_record in fresh_dims:
            tolerance = _com_get(dim_record.dim, "Tolerance", None)

            if tolerance is None:
                continue

            try:
                tolerance.SetToDefault()
                cleared += 1
            except Exception:
                logging.exception(
                    "Не удалось сбросить допуск размера %s",
                    dim_record.text,
                )

        assigned: set[int] = set()
        applied = 0

        for target in targets:
            if not target.has_explicit_range:
                continue

            low = min(float(target.target_min), float(target.target_max))
            high = max(float(target.target_min), float(target.target_max))

            if high - low < 1e-12:
                continue

            # Форма target-размера по его исходному тексту
            t_radius = tm._is_radius(target.text)
            t_diameter = tm._is_diameter(target.text)
            t_chamfer = tm._is_chamfer(target.text)

            reference = (
                target.final_value
                if target.final_value is not None
                else target.current_value
            )

            candidates: list[tuple[float, int, float]] = []

            for idx, dim_record in enumerate(fresh_dims):
                if idx in assigned:
                    continue

                if dim_record.unit != target.unit:
                    continue

                if dim_record.is_radius != t_radius:
                    continue

                if dim_record.is_diameter != t_diameter:
                    continue

                if dim_record.is_chamfer != t_chamfer:
                    continue

                if (
                    target.view_name
                    and dim_record.view_name
                    and dim_record.view_name != target.view_name
                ):
                    continue

                live = self._read_dim_value(dim_record, target.unit)

                if live is None:
                    continue

                candidates.append((abs(live - float(reference)), idx, live))

            if not candidates:
                logging.warning(
                    "Не найден размер на чертеже для допуска: строка %s, %s",
                    target.table_row,
                    target.text,
                )
                continue

            candidates.sort(key=lambda item: item[0])
            _, idx, live = candidates[0]

            assigned.add(idx)

            dim_record = fresh_dims[idx]

            # Синхронизируем отчёт с тем, что реально на чертеже
            target.drawing_index = idx
            target.final_value = live

            tolerance = _com_get(dim_record.dim, "Tolerance", None)

            if tolerance is None:
                continue

            factor = math.pi / 180.0 if target.unit == "deg" else 0.1

            upper_internal = (high - live) * factor
            lower_internal = (low - live) * factor

            try:
                tolerance.SetToDeviation(upper_internal, lower_internal)
                applied += 1
            except Exception:
                logging.exception(
                    "Не удалось применить допуск к размеру %s",
                    dim_record.text,
                )

        try:
            self.drawing.Update2(True)
        except Exception:
            try:
                self.drawing.Update()
            except Exception:
                logging.exception("Не удалось обновить чертёж после допусков")

        try:
            self.drawing.Save()
        except Exception:
            logging.exception("Не удалось сохранить чертёж после допусков")

        logging.info(
            "Допуски итогового чертежа: сброшено=%s, нанесено по таблице=%s",
            cleared,
            applied,
        )

        return applied
    # --------------------------------------------------------
    # parameters
    # --------------------------------------------------------

    def _collect_taper_parameter_names(self) -> set[str]:
        taper_names: set[str] = set()

        comp_def = _com_get(self.part, "ComponentDefinition")

        if comp_def is None:
            return taper_names

        features = _com_get(comp_def, "Features")

        if features is not None:
            for feature in _iter_com_collection(features):
                for attr_name in TAPER_ANGLE_ATTRS:
                    taper_param = _com_get(feature, attr_name, None)

                    if taper_param is None:
                        continue

                    param_name = _com_text(_com_get(taper_param, "Name"))

                    if param_name:
                        taper_names.add(param_name)

        params = _com_get(comp_def, "Parameters")

        if params is not None:
            for group_name in ("UserParameters", "ModelParameters"):
                group = _com_get(params, group_name, None)

                for p in _iter_com_collection(group):
                    name = _com_text(_com_get(p, "Name", ""))
                    expr = _com_text(_com_get(p, "Expression", ""))

                    if re.search(r"град|deg|rad|°", expr, re.I):
                        try:
                            value = float(_com_get(p, "Value", 1.0))
                        except Exception:
                            continue

                        if abs(value) < 1e-10 and re.search(
                            r"taper|конус|конусн|уклон",
                            name,
                            re.I,
                        ):
                            taper_names.add(name)

        return taper_names

    def list_parameters(self) -> list[ModelParameter]:
        params_container = _com_get(
            _com_get(self.part, "ComponentDefinition"),
            "Parameters",
        )

        if params_container is None:
            return []

        raw_items: list[tuple[Any, str, str]] = []

        for group_name in ("UserParameters", "ModelParameters"):
            group = _com_get(params_container, group_name, None)

            for p in _iter_com_collection(group):
                name = _com_text(_com_get(p, "Name", ""))

                if not name:
                    continue

                expr = _com_text(_com_get(p, "Expression", ""))
                raw_items.append((p, name, expr))

        all_names = {name for _, name, _ in raw_items}

        taper_names = self._collect_taper_parameter_names()

        parameters: list[ModelParameter] = []

        for p, name, expr in raw_items:
            try:
                is_modifiable = bool(_com_get(p, "IsModifiable", True))
            except Exception:
                is_modifiable = True

            dependencies: list[str] = []

            for other_name in all_names:
                if other_name == name:
                    continue

                pattern = PARAM_DEPENDENCY_RE.format(name=re.escape(other_name))

                if re.search(pattern, expr, re.I):
                    dependencies.append(other_name)

            unit = "deg" if re.search(
                r"deg|rad|°|град|радиан|′|'",
                expr,
                re.I,
            ) else "mm"

            try:
                raw_value = float(_com_get(p, "Value", 0.0))
            except Exception:
                raw_value = 0.0

            factor = 180.0 / math.pi if unit == "deg" else 10.0
            value = raw_value * factor

            record = ModelParameter(
                name=name,
                value=value,
                unit=unit,
                expression=expr,
                is_modifiable=is_modifiable,
                is_reference=bool(dependencies),
                dependencies=dependencies,
                owner="",
                status="active",
                status_reason="",
                baseline_value=value,
            )

            if not is_modifiable:
                record.status = "frozen"
                record.status_reason = "parameter is not modifiable"

            if dependencies:
                record.status = "frozen"
                record.status_reason = "parameter expression depends on other parameters"

            if name in taper_names:
                record.status = "frozen"
                record.status_reason = "taper / problematic feature parameter"

            parameters.append(record)

            self.parameter_objects[name] = p
            self.parameters_by_name[name] = record
            self.baseline_expressions[name] = expr

        # referenced_by
        for record in parameters:
            for dep in record.dependencies:
                parent = self.parameters_by_name.get(dep)

                if parent is not None:
                    parent.referenced_by.append(record.name)

        return parameters

    def get_parameter_value(self, name: str) -> float:
        record = self.parameters_by_name.get(name)

        if record is None:
            raise KeyError(f"Параметр не найден: {name}")

        p = self.parameter_objects.get(name)

        if p is None:
            return record.baseline_value

        try:
            raw_value = float(_com_get(p, "Value", 0.0))
        except Exception:
            return record.baseline_value

        factor = 180.0 / math.pi if record.unit == "deg" else 10.0
        return raw_value * factor

    def set_parameter_values(self, values: dict[str, float]) -> None:
        for name, value in values.items():
            record = self.parameters_by_name.get(name)
            p = self.parameter_objects.get(name)

            if record is None or p is None:
                continue

            try:
                p.Expression = f"{float(value):.9f} {record.unit}"
            except Exception:
                logging.exception("Не удалось установить параметр %s", name)

    def restore_baseline(self) -> None:
        for name, expr in self.baseline_expressions.items():
            p = self.parameter_objects.get(name)

            if p is None:
                continue

            try:
                p.Expression = expr
            except Exception:
                logging.exception("Не удалось восстановить параметр %s", name)

        self.rebuild()

    # --------------------------------------------------------
    # drawing dimensions / targets
    # --------------------------------------------------------

    def read_drawing_dimensions(self) -> list[tm.DrawingDimension]:
        dims = tm.process_drawing(self.drawing, debug_print=False)
        self.drawing_dimensions = dims
        return dims

    def measure_targets(self, targets: Sequence[TargetDimension]) -> np.ndarray:
        values: list[float] = []

        for target in targets:
            if target.drawing_index < 0 or target.drawing_index >= len(self.drawing_dimensions):
                values.append(np.nan)
                continue

            dim = self.drawing_dimensions[target.drawing_index].dim

            model_value = _com_get(dim, "ModelValue", None)

            if model_value is None:
                model_value = _com_get(dim, "Value", None)

            try:
                factor = 180.0 / math.pi if target.unit == "deg" else 10.0
                values.append(float(model_value) * factor)
            except Exception:
                values.append(np.nan)

        return np.asarray(values, dtype=float)

    def check_target_orphans(self, targets: Sequence[TargetDimension]) -> list[int]:
        orphans: list[int] = []

        for index, target in enumerate(targets):
            if target.drawing_index < 0 or target.drawing_index >= len(self.drawing_dimensions):
                orphans.append(index)
                continue

            dim_record = self.drawing_dimensions[target.drawing_index]
            dim = dim_record.dim

            attached_initial = dim_record.attached

            try:
                attached_current = bool(_com_get(dim, "Attached", None))
            except Exception:
                attached_current = False

            if attached_initial is True and attached_current is False:
                orphans.append(index)
                continue

            model_value = _com_get(dim, "ModelValue", None)

            if model_value is None:
                model_value = _com_get(dim, "Value", None)

            try:
                factor = 180.0 / math.pi if target.unit == "deg" else 10.0
                value = float(model_value) * factor

                if not math.isfinite(value):
                    orphans.append(index)
            except Exception:
                orphans.append(index)

        return orphans

    def rebuild_and_audit(
        self,
        targets: Sequence[TargetDimension],
    ) -> tuple[bool, list[str], list[int], np.ndarray]:
        rebuild_ok = self.rebuild()

        health_issues = self.model_health_issues() if rebuild_ok else ["rebuild failed"]

        orphans = self.check_target_orphans(targets) if rebuild_ok else list(range(len(targets)))
        values = self.measure_targets(targets) if rebuild_ok else np.full(len(targets), np.nan)

        if np.isnan(values).any():
            for i, value in enumerate(values):
                if np.isnan(value) and i not in orphans:
                    orphans.append(i)

        ok = rebuild_ok and not health_issues

        return ok, health_issues, orphans, values

    # --------------------------------------------------------
    # checkpoints
    # --------------------------------------------------------

    def save_checkpoint(self, tag: str, checkpoint_dir: Path) -> tuple[Path, Path]:
        checkpoint_dir.mkdir(parents=True, exist_ok=True)

        cp_part = checkpoint_dir / f"{tag}.ipt"
        cp_drawing = checkpoint_dir / f"{tag}.idw"

        try:
            self.part.Save()
            self.drawing.Save()
        except Exception:
            logging.exception("Не удалось сохранить документы перед чекпоинтом")

        try:
            self.part.SaveAs(str(cp_part), True)
        except Exception:
            logging.exception("SaveAs чекпоинта детали не удался, пробуем copy2")

            try:
                shutil.copy2(self.work_part, cp_part)
            except Exception:
                logging.exception("Не удалось скопировать чекпоинт детали")

        try:
            self._replace_drawing_reference(self.work_part, cp_part)

            try:
                self.drawing.SaveAs(str(cp_drawing), True)
            finally:
                try:
                    self._replace_drawing_reference(cp_part, self.work_part)
                except Exception:
                    logging.exception(
                        "Не удалось вернуть ссылку чертежа на рабочую деталь после чекпоинта"
                    )
        except Exception:
            logging.exception(
                "Не удалось сохранить чекпоинт чертежа с заменой ссылки, делаем copy2"
            )

            try:
                shutil.copy2(self.work_drawing, cp_drawing)
            except Exception:
                logging.exception("Не удалось скопировать чекпоинт чертежа")

        return cp_part, cp_drawing

    def debug_dump_taper_candidates(self) -> None:
        """
        Отладка: печатает, как в Inventor выглядят параметры конусности:
        - какие feature-атрибуты отдают Parameter и как он называется;
        - все угловые параметры с нулевым значением (типичные конусности).
        """
        comp_def = _com_get(self.part, "ComponentDefinition")
        features = _com_get(comp_def, "Features")

        probe_attrs = (
            "TaperAngle", "TaperAngle1", "TaperAngle2",
            "TaperAngleLeft", "TaperAngleRight",
            "DraftAngle", "Draft", "Taper", "Angle",
        )

        for feature in _iter_com_collection(features):
            fname = _com_text(_com_get(feature, "Name", ""))
            found = []
            for attr in probe_attrs:
                obj = _com_get(feature, attr, None)
                if obj is None:
                    continue
                pname = _com_text(_com_get(obj, "Name"))
                pexpr = _com_text(_com_get(obj, "Expression"))
                found.append(f"{attr} -> {pname} ({pexpr})")
            if found:
                logging.info("FEATURE %s: %s", fname, "; ".join(found))

        for name, rec in self.parameters_by_name.items():
            if rec.unit == "deg" and abs(rec.baseline_value) < 1e-9:
                logging.info(
                    "ZERO-ANGLE PARAM %s: expr=%r, referenced_by=%s",
                    name,
                    rec.expression,
                    rec.referenced_by,
                )

    def freeze_suspected_tapers(
            
        self,
        parameters: Sequence[ModelParameter],
        targets: Sequence[TargetDimension],
    ) -> list[str]:
        """
        Замораживает угловые нулевые модельные параметры, не связанные
        ни с одним целевым размером — это почти всегда конусности.
        """
        linked: set[str] = set()
        for t in targets:
            linked.update(t.parameter_links)

        frozen: list[str] = []
        for p in parameters:
            if p.status != "active":
                continue
            if p.name in linked:
                continue
            if (
                p.unit == "deg"
                and abs(p.baseline_value) < 1e-9
                and p.is_modifiable
                and not p.dependencies
            ):
                p.status = "frozen"
                p.status_reason = "zero-angle unlinked parameter (suspected taper)"
                frozen.append(p.name)

        if frozen:
            logging.info(
                "Заморожены подозреваемые конусности: %s", ", ".join(frozen)
            )
        return frozen
        
# ============================================================
# mapping / targets
# ============================================================

def _build_targets(
    table_rows: Sequence[tm.TableRow],
    drawing_dims: Sequence[tm.DrawingDimension],
    match_results: Sequence[tm.MatchResult],
    match_tol: float,
) -> list[TargetDimension]:
    targets: list[TargetDimension] = []

    for result in match_results:
        if result.drawing_index is None:
            continue

        if result.status not in {
            "matched_exact_view",
            "matched_fallback",
            "ambiguous_resolved",
        }:
            continue

        if result.table_index < 0 or result.table_index >= len(table_rows):
            continue

        if result.drawing_index < 0 or result.drawing_index >= len(drawing_dims):
            continue

        table_row = table_rows[result.table_index]
        drawing_dim = drawing_dims[result.drawing_index]

        target_value = table_row.new.nominal

        if target_value is None:
            continue

        target_min = table_row.new.min_value
        target_max = table_row.new.max_value

        if target_min is None:
            target_min = target_value

        if target_max is None:
            target_max = target_value

        range_width = max(float(target_max) - float(target_min), match_tol)
        weight = 1.0 / range_width

        target = TargetDimension(
            table_row=table_row.row,
            drawing_index=result.drawing_index,
            reference_key=drawing_dim.reference_key,
            sheet=drawing_dim.sheet,
            view_name=drawing_dim.view_name,
            text=drawing_dim.text,
            unit=drawing_dim.unit,
            current_value=drawing_dim.value,
            target_value=float(target_value),
            target_min=float(target_min),
            target_max=float(target_max),
            has_explicit_range=table_row.has_explicit_range,
            weight=weight,
            status="active",
            status_reason="",
            parameter_links=[],
            map_confidence=0.0,
            final_value=None,
        )

        targets.append(target)

    return targets


def _build_dimension_parameter_links(
    parameters: Sequence[ModelParameter],
    targets: Sequence[TargetDimension],
    match_tol: float,
) -> None:
    active_params = [p for p in parameters if p.status == "active"]

    link_tol = max(0.05, match_tol * 5.0)

    for target in targets:
        candidates: list[tuple[float, ModelParameter]] = []

        for param in active_params:
            if param.unit != target.unit:
                continue

            diff = abs(param.value - target.current_value)
            candidates.append((diff, param))

        candidates.sort(key=lambda item: item[0])

        links: list[str] = []

        if candidates:
            best_diff, best_param = candidates[0]

            if best_diff <= link_tol:
                for diff, param in candidates:
                    if diff <= link_tol:
                        links.append(param.name)

                confidence = max(0.0, 1.0 - best_diff / link_tol)
            else:
                # Низкая уверенность, но даём top-3 кандидатов,
                # чтобы не оставить размер полностью без управления.
                links = [param.name for _, param in candidates[:3]]
                confidence = 0.1
        else:
            links = []
            confidence = 0.0

        # Ограничим число кандидатов, чтобы не раздувать граф.
        links = links[:50]

        target.parameter_links = links
        target.map_confidence = confidence

        if not links:
            target.status = "unmapped"
            target.status_reason = "no parameter candidates found"
            target.weight = 0.0


def _screen_parameters(
    parameters: Sequence[ModelParameter],
    targets: Sequence[TargetDimension],
) -> None:
    # НЕ замораживаем параметры по отсутствию value-proximity связей:
    # это ненадёжный признак (кейс d15). Реальный скрининг — в logic.py
    # по нулевым столбцам Якобиана после проб.
    return


# ============================================================
# prepare
# ============================================================

def prepare(
    folder: str | Path,
    visible: bool = True,
    match_tol: float = 0.02,
    auto_resolve: bool = True,
    default_range_mm: float = 0.02,
    table_index: int | None = None,  # добавить параметр
) -> tuple[PreprocessResult, InventorSession]:
    part_path, drawing_path, table_path = InventorSession.find_input_files(folder)
    logging.info("Деталь: %s", part_path)
    logging.info("Чертёж: %s", drawing_path)
    logging.info("Таблица: %s", table_path)
    
    session = InventorSession(
        part_path=part_path,
        drawing_path=drawing_path,
        table_path=table_path,
        visible=visible,
    )
    session.open()
    
    parameters = session.list_parameters()
    drawing_dims = session.read_drawing_dimensions()
    
    # Парсим таблицу с поддержкой нескольких таблиц
    table_rows, all_tables = tm.process_table(
        table_path,
        default_range_mm=default_range_mm,
        table_index=table_index,
    )
    
    # Сохраняем информацию о таблицах в сессии для будущего использования
    session.measurement_tables = all_tables
    
    # Выводим информацию о найденных таблицах
    if len(all_tables) > 1:
        logging.info("Найдено несколько таблиц замеров:")
        for i, table_info in enumerate(all_tables):
            marker = " ← выбрана" if table_info == all_tables[-1] else ""
            logging.info(
                "  [%d] %s%s",
                i,
                table_info.title,
                marker,
            )
            if table_info.metadata:
                for key, value in table_info.metadata.items():
                    logging.info("      %s: %s", key, value)
    
    match_results = tm.match_table_and_drawing(
        table_rows,
        drawing_dims,
        tol_mm=match_tol,
        auto_resolve_ambiguous=auto_resolve,
    )
    
    targets = _build_targets(
        table_rows,
        drawing_dims,
        match_results,
        match_tol,
    )
    
    _build_dimension_parameter_links(
        parameters,
        targets,
        match_tol,
    )
    
    _screen_parameters(parameters, targets)
    
    result = PreprocessResult(
        part_path=part_path,
        drawing_path=drawing_path,
        table_path=table_path,
        work_part=session.work_part,
        work_drawing=session.work_drawing,
        parameters=parameters,
        drawing_dimensions=drawing_dims,
        table_rows=table_rows,
        match_results=match_results,
        targets=targets,
        baseline_feature_state=session.baseline_feature_state,
        messages=[],
    )
    
    return result, session


# ============================================================
# CLI entrypoint
# ============================================================

def main() -> int:
    parser = argparse.ArgumentParser(
        description="Preprocessing + запуск основного решения."
    )
    parser.add_argument("--folder", default=".", help="Папка с .ipt/.idw/.xlsx")
    parser.add_argument("--visible", action="store_true", help="Показывать Inventor")
    parser.add_argument("--tol", type=float, default=0.02, help="Допуск сопоставления")
    parser.add_argument("--auto-resolve", action="store_true", help="Разрешать неоднозначности")
    parser.add_argument(
        "--table-index",
        type=int,
        default=None,
        help="Индекс таблицы замеров (по умолчанию - последняя)",
    )
    args = parser.parse_args()
    
    import logic
    import postprocessing
    
    session = None
    try:
        pre, session = prepare(
            folder=args.folder,
            visible=args.visible,
            match_tol=args.tol,
            auto_resolve=args.auto_resolve,
        )
        
        post = postprocessing.Postprocessor(session.work_dir)
        post.save_preprocess_report(pre)
        post.save_checkpoint("baseline", session, pre)
        _print_matching_summary(pre)
        
        solver_result = logic.run(pre, session, post)
        
        # Нанести целевые допуски на итоговый чертёж
        session.apply_target_tolerances(pre.targets)
        
        # Сохранить чертёж с допусками как отдельный чекпоинт
        post.save_checkpoint("final_with_tolerances", session, pre)
        
        post.finalize(pre, session, solver_result)
        
        print("Готово.")
        print("Рабочая папка:", session.work_dir)
        return 0
        
    except KeyboardInterrupt:
        print("\nПрервано пользователем")
        return 1
    except Exception:
        logging.exception("Ошибка в main()")
        return 1
    finally:
        # Гарантированно закрыть Inventor
        if session is not None:
            session.close()


if __name__ == "__main__":
    raise SystemExit(main())