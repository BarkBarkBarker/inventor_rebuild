# preprocessing.py
# -*- coding: utf-8 -*-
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

logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")

TAPER_ANGLE_ATTRS = ("TaperAngle", "TaperAngle1", "TaperAngle2", "TaperAngleLeft", "TaperAngleRight", "DraftAngle", "Draft", "Taper")
PARAM_DEPENDENCY_RE = r"(?<!\w){name}(?!\w)"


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
    blacklist_kind: str = ""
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
    weight: float = 1.0
    status: str = "active"
    status_reason: str = ""
    parameter_links: list[str] = field(default_factory=list)
    map_confidence: float = 0.0
    direct_parameter: str | None = None
    final_value: float | None = None
    direct_exclusive: bool = False
    failure_category: str = ""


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
    mode: str = "part"
    work_files: list[Path] = field(default_factory=list)


def _com_get(obj, name, default=None):
    try:
        val = getattr(obj, name)
        if val is not None:
            return val
    except Exception:
        pass
    try:
        oleobj = obj._oleobj_
        dispid = oleobj.GetIDsOfNames(name)
        return oleobj.Invoke(dispid, 0, 0x2)
    except Exception:
        return default


def _com_text(v):
    return "" if v is None else str(v).strip()


def _iter_com_collection(collection):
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


class InventorSession:
    """
    Весь обмен с Inventor сосредоточен здесь.
    Поддерживает два режима:
    - "part":     одна деталь .ipt (обратная совместимость);
    - "assembly": сборка .iam (возможно вложенная) + чертёж .idw.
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
        
        # Определяем режим работы
        self.mode = "assembly" if self.part_path.suffix.lower() == ".iam" else "part"

        ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        self.work_dir = self.part_path.parent / f"_fit_work_{ts}"
        self.work_dir.mkdir(parents=True, exist_ok=True)

        # Рабочие копии файлов
        self.work_part = self.work_dir / f"{self.part_path.stem}_work{self.part_path.suffix}"
        self.work_drawing = self.work_dir / f"{self.drawing_path.stem}_work.idw"

        self.app: Any = None
        self.part: Any = None          # Главный документ (PartDocument или AssemblyDocument)
        self.drawing: Any = None       # DrawingDocument
        
        # Для сборок: списки всех открытых документов деталей и подсборок
        self.part_documents: list[Any] = []
        self.assembly_documents: list[Any] = []
        self.work_files: list[Path] = [] # Список путей ко всем рабочим файлам (.ipt/.iam)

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

        drawing = None
        for p in sorted(folder.glob("*.idw")):
            if not p.name.startswith("~$"):
                drawing = p
                break
        if drawing is None:
            raise FileNotFoundError(f"В папке {folder} не найден .idw файл")

        table = None
        for p in sorted(folder.glob("*.xlsx")):
            if not p.name.startswith("~$"):
                table = p
                break
        if table is None:
            for p in sorted(folder.glob("*.csv")):
                if not p.name.startswith("~$"):
                    table = p
                    break
        if table is None:
            raise FileNotFoundError(f"В папке {folder} не найден .xlsx/.csv файл")

        # Поиск главной модели/сборки
        # Приоритет: файл с именем, совпадающим с чертежом
        top_iam = folder / (drawing.stem + ".iam")
        top_ipt = folder / (drawing.stem + ".ipt")
        
        primary = None
        if top_iam.exists():
            primary = top_iam
        elif top_ipt.exists():
            primary = top_ipt
        else:
            # Fallback: ищем любой .iam или .ipt
            iams = [p for p in sorted(folder.glob("*.iam")) if not p.name.startswith("~$")]
            parts = [p for p in sorted(folder.glob("*.ipt")) if not p.name.startswith("~$")]
            if iams:
                primary = iams[0]
            elif parts:
                primary = parts[0]
            else:
                raise FileNotFoundError(f"В папке {folder} не найден .ipt/.iam файл")

        return primary, drawing, table

    # --------------------------------------------------------
    # files / open
    # --------------------------------------------------------
    def open(self) -> None:
        import time
        import pythoncom
        import win32com.client

        pythoncom.CoInitialize()

        # DispatchEx всегда создаёт новый экземпляр, не цепляясь к зомби
        self.app = win32com.client.DispatchEx("Inventor.Application")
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

        if self.mode == "assembly":
            self._open_assembly()
        else:
            self._open_part()

        try:
            self.app.Visible = bool(self.visible)
        except Exception:
            pass

        try:
            self.drawing.Save()
        except Exception:
            logging.exception("Не удалось сохранить чертёж после переназначения ссылки")

        self.rebuild()
        self.baseline_feature_state = self._capture_feature_state()

    def _open_part(self) -> None:
        """Логика для одиночной детали (.ipt)."""
        import win32com.client

        shutil.copy2(self.part_path, self.work_part)
        shutil.copy2(self.drawing_path, self.work_drawing)

        self.part = self.app.Documents.Open(str(self.work_part), self.visible)
        self.drawing = self.app.Documents.Open(str(self.work_drawing), self.visible)
        try:
            self.part = win32com.client.CastTo(self.part, "PartDocument")
        except Exception:
            pass
        try:
            self.drawing = win32com.client.CastTo(self.drawing, "DrawingDocument")
        except Exception:
            pass

        # Безусловно направляем ВСЕ виды на рабочую деталь.
        # Лечит также «испорченный» исходный чертёж, который ссылается
        # на старые _fit_work-копии. Никакого mapping здесь не нужно.
        self._force_drawing_references_to(self.work_part)

        self.work_files = [self.work_part]
        self.part_documents = [self.part]
        self.assembly_documents = []

    def _open_assembly(self) -> None:
        """Логика для сборки (.iam): копия всех файлов + ReplaceReference."""
        import win32com.client

        original_top = self.app.Documents.Open(str(self.part_path), self.visible)
        files = self._collect_referenced_files(original_top)
        logging.info("Документов в графе сборки: %s", len(files))

        used_names: set[str] = set()
        mapping: dict[str, Path] = {}
        for src in files:
            name = src.name
            if name in used_names:
                name = f"{src.parent.name}_{name}"
            used_names.add(name)
            dst = self.work_dir / name
            try:
                shutil.copy2(src, dst)
            except Exception:
                logging.exception("Не удалось скопировать файл сборки: %s", src)
                continue
            mapping[src.resolve().as_posix().lower()] = dst

        self.work_files = list(mapping.values())
        self.work_part = mapping.get(
            self.part_path.resolve().as_posix().lower(),
            self.work_dir / self.part_path.name,
        )

        try:
            original_top.Close(True)
        except Exception:
            pass

        self.part = self.app.Documents.Open(str(self.work_part), self.visible)
        try:
            self.part = win32com.client.CastTo(self.part, "AssemblyDocument")
        except Exception:
            pass

        self._replace_all_references(mapping)
        self._collect_documents()

        shutil.copy2(self.drawing_path, self.work_drawing)
        self.drawing = self.app.Documents.Open(str(self.work_drawing), self.visible)
        try:
            self.drawing = win32com.client.CastTo(self.drawing, "DrawingDocument")
        except Exception:
            pass

        self._replace_drawing_references(mapping)

    def _collect_referenced_files(self, top: Any) -> list[Path]:
        files: list[Path] = []
        seen: set[str] = set()
        stack = [top]
        while stack:
            doc = stack.pop()
            fn = _com_text(_com_get(doc, "FullFileName", ""))
            key = fn.lower()
            if not fn or key in seen:
                continue
            seen.add(key)
            try:
                files.append(Path(fn))
            except Exception:
                continue
            if key.endswith(".iam"):
                for ref in _iter_com_collection(_com_get(doc, "ReferencedDocuments")):
                    stack.append(ref)
        return files

    def _collect_documents(self) -> None:
        import win32com.client

        self.part_documents = []
        self.assembly_documents = []
        seen: set[str] = set()
        for path in self.work_files:
            suffix = path.suffix.lower()
            if suffix not in (".ipt", ".iam"):
                continue
            key = path.resolve().as_posix().lower()
            if key in seen:
                continue
            seen.add(key)
            try:
                doc = self.app.Documents.Open(str(path), self.visible)
            except Exception:
                logging.exception("Не удалось открыть документ: %s", path)
                continue
            try:
                if suffix == ".ipt":
                    doc = win32com.client.CastTo(doc, "PartDocument")
                else:
                    doc = win32com.client.CastTo(doc, "AssemblyDocument")
            except Exception:
                pass
            if suffix == ".ipt":
                self.part_documents.append(doc)
            else:
                self.assembly_documents.append(doc)
        logging.info(
            "Документы для сбора параметров: деталей=%s, сборок=%s",
            len(self.part_documents),
            len(self.assembly_documents),
        )

    def _replace_all_references(self, mapping: dict[str, Path]) -> None:
        replaced = 0
        verified = 0
        mapped_values = {p.resolve().as_posix().lower() for p in mapping.values()}
        seen: set[str] = set()
        stack = [self.part]
        while stack:
            doc = stack.pop()
            fn = _com_text(_com_get(doc, "FullFileName", "")).lower()
            if fn in seen:
                continue
            seen.add(fn)
            comp_def = _com_get(doc, "ComponentDefinition")
            descriptors = _com_get(comp_def, "ReferencedDocumentDescriptors")
            for desc in _iter_com_collection(descriptors):
                rfd = _com_get(desc, "ReferencedFileDescriptor")
                if rfd is None:
                    continue
                current = _com_text(_com_get(rfd, "FullFileName"))
                if not current:
                    continue
                try:
                    cur_key = Path(current).resolve().as_posix().lower()
                except Exception:
                    cur_key = current.lower()
                if cur_key in mapped_values:
                    verified += 1
                elif cur_key in mapping:
                    try:
                        rfd.ReplaceReference(str(mapping[cur_key].resolve()))
                        replaced += 1
                    except Exception:
                        logging.exception("Не удалось заменить ссылку в сборке: %s", current)
            for ref in _iter_com_collection(_com_get(doc, "ReferencedDocuments")):
                stack.append(ref)
        logging.info("Ссылки сборок: заменено=%s, уже на рабочих копиях=%s", replaced, verified)

    def _replace_drawing_references(self, mapping: dict[str, Path]) -> None:
        replaced = 0
        verified = 0
        mapped_values = {p.resolve().as_posix().lower() for p in mapping.values()}
        sheets = _com_get(self.drawing, "Sheets")
        for sheet in _iter_com_collection(sheets):
            for view in _iter_com_collection(_com_get(sheet, "DrawingViews")):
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
                try:
                    current_resolved = Path(current_name).resolve().as_posix().lower()
                except Exception:
                    current_resolved = current_name.lower()
                if current_resolved in mapped_values:
                    verified += 1
                elif current_resolved in mapping:
                    try:
                        referenced_file.ReplaceReference(str(mapping[current_resolved].resolve()))
                        replaced += 1
                    except Exception:
                        logging.exception("Не удалось заменить ссылку вида: %s", current_name)
        logging.info("Ссылки чертежа (сборка): заменено=%s, уже на рабочих копиях=%s", replaced, verified)

    def _force_drawing_references_to(self, new_part: Path) -> int:
        """Безусловно направляет ВСЕ виды чертежа на new_part (part-режим)."""
        replaced = 0
        new_resolved = Path(new_part).resolve().as_posix().lower()
        sheets = _com_get(self.drawing, "Sheets")
        for sheet in _iter_com_collection(sheets):
            for view in _iter_com_collection(_com_get(sheet, "DrawingViews")):
                descriptor = _com_get(view, "ReferencedDocumentDescriptor")
                if descriptor is None:
                    continue
                referenced_file = _com_get(descriptor, "ReferencedFileDescriptor")
                if referenced_file is None:
                    continue
                current = _com_text(_com_get(referenced_file, "FullFileName"))
                try:
                    cur_key = Path(current).resolve().as_posix().lower()
                except Exception:
                    cur_key = current.lower()
                if cur_key == new_resolved:
                    continue
                try:
                    referenced_file.ReplaceReference(str(Path(new_part).resolve()))
                    replaced += 1
                except Exception:
                    logging.exception("Не удалось заменить ссылку вида: %s", current)
        logging.info(
            "Ссылки чертежа принудительно направлены на %s: заменено=%s",
            Path(new_part).name,
            replaced,
        )
        return replaced

    def _replace_drawing_reference(self, old_part: Path, new_part: Path) -> None:
        """Обёртка для чекпоинтов: старый формат вызова с двумя аргументами."""
        mapping = {
            Path(old_part).resolve().as_posix().lower(): Path(new_part),
        }
        self._replace_drawing_references(mapping)


    def _read_dim_value(self, dim_record: Any, unit: str) -> float | None:
        dim = dim_record.dim
        model_value = _com_get(dim, "ModelValue", None)
        if model_value is None:
            model_value = _com_get(dim, "Value", None)
        try:
            factor = 180.0 / math.pi if unit == "deg" else 10.0
            return float(model_value) * factor
        except Exception:
            return None

    def apply_target_tolerances(self, targets) -> int:
        """Очищает все допуски и наносит диапазоны из таблицы от ЖИВОГО значения."""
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
                logging.exception("Не удалось сбросить допуск размера %s", dim_record.text)

        assigned: set[int] = set()
        applied = 0
        for target in targets:
            if not getattr(target, "has_explicit_range", False):
                continue
            low = min(float(target.target_min), float(target.target_max))
            high = max(float(target.target_min), float(target.target_max))
            if high - low < 1e-12:
                continue

            t_radius = tm._is_radius(target.text)
            t_diameter = tm._is_diameter(target.text)
            t_chamfer = tm._is_chamfer(target.text)
            reference = (
                target.final_value
                if target.final_value is not None
                else target.current_value
            )

            candidates = []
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
                    target.table_row, target.text,
                )
                continue

            candidates.sort(key=lambda item: item[0])
            _, idx, live = candidates[0]
            assigned.add(idx)
            dim_record = fresh_dims[idx]
            target.drawing_index = idx
            target.final_value = live

            tolerance = _com_get(dim_record.dim, "Tolerance", None)
            if tolerance is None:
                continue
            factor = math.pi / 180.0 if target.unit == "deg" else 0.1
            try:
                tolerance.SetToDeviation((high - live) * factor, (low - live) * factor)
                applied += 1
            except Exception:
                logging.exception("Не удалось применить допуск к размеру %s", dim_record.text)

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
            cleared, applied,
        )
        return applied


        """
        Логика для сборки (.iam):
        1) открыть оригинал и собрать граф документов;
        2) скопировать все файлы в рабочую папку (без SaveAs);
        3) открыть рабочие копии и переназначить ссылки ReplaceReference;
        4) открыть рабочий чертёж и переназначить его ссылки.
        """
        import win32com.client

        # 1. Граф оригинала
        original_top = self.app.Documents.Open(str(self.part_path), bool(self.visible))
        files = self._collect_referenced_files(original_top)
        logging.info("Документов в графе сборки: %s", len(files))

        # 2. Копирование всех файлов в work_dir
        used_names: set[str] = set()
        mapping: dict[str, Path] = {}
        for src in files:
            name = src.name
            if name in used_names:
                name = f"{src.parent.name}_{name}"
            used_names.add(name)
            dst = self.work_dir / name
            try:
                shutil.copy2(src, dst)
            except Exception:
                logging.exception("Не удалось скопировать файл сборки: %s", src)
                continue
            mapping[src.resolve().as_posix().lower()] = dst

        self.work_files = list(mapping.values())
        self.work_part = mapping.get(
            self.part_path.resolve().as_posix().lower(),
            self.work_dir / self.part_path.name,
        )

        # Оригинал больше не нужен — закрываем, чтобы не плодить окна и ссылки.
        try:
            original_top.Close(True)
        except Exception:
            pass

        # 3. Рабочая сборка + переназначение ссылок внутри
        self.part = self.app.Documents.Open(str(self.work_part), bool(self.visible))
        try:
            self.part = win32com.client.CastTo(self.part, "AssemblyDocument")
        except Exception:
            pass
        self._replace_all_references(mapping)
        self._collect_documents()

        # 4. Рабочий чертёж + переназначение его ссылок
        shutil.copy2(self.drawing_path, self.work_drawing)
        self.drawing = self.app.Documents.Open(str(self.work_drawing), bool(self.visible))
        try:
            self.drawing = win32com.client.CastTo(self.drawing, "DrawingDocument")
        except Exception:
            pass
        self._replace_drawing_references(mapping)


        """Собирает ссылки на все открытые документы деталей и подсборок."""
        self.part_documents = []
        self.assembly_documents = []
        seen: set[str] = set()

        for path in self.work_files:
            suffix = path.suffix.lower()
            if suffix not in (".ipt", ".iam"):
                continue
            
            key = path.resolve().as_posix().lower()
            if key in seen:
                continue
            seen.add(key)

            try:
                # Documents.Open вернёт уже открытый документ, если он открыт
                doc = self.app.Documents.Open(str(path), True)
                
                # Приводим к конкретному интерфейсу для надёжности
                import win32com.client
                if suffix == ".ipt":
                    doc = win32com.client.CastTo(doc, "PartDocument")
                    self.part_documents.append(doc)
                else:
                    doc = win32com.client.CastTo(doc, "AssemblyDocument")
                    self.assembly_documents.append(doc)
            except Exception:
                logging.exception("Не удалось получить документ: %s", path)

        logging.info(
            "Документы для сбора параметров: деталей=%s, сборок=%s",
            len(self.part_documents),
            len(self.assembly_documents),
        )


        """
        Обёртка для part-режима и чекпоинтов.
        Переводит вызов с двумя аргументами в формат словаря (mapping),
        который ожидает универсальный метод _replace_drawing_references.
        """
        mapping = {
            Path(old_part).resolve().as_posix().lower(): Path(new_part),
        }
        self._replace_drawing_references(mapping)
    # --------------------------------------------------------
    # rebuild / health
    # --------------------------------------------------------

    def rebuild(self) -> bool:
        ok = True
        
        # Обновляем главный документ
        if self.part is not None:
            try:
                self.part.Update2(True)
            except Exception:
                try:
                    self.part.Update()
                except Exception:
                    logging.exception("Не удалось обновить главный документ")
                    ok = False

        # Для сборок обновляем также все вложенные детали (на всякий случай)
        if self.mode == "assembly":
            for doc in self.part_documents:
                if doc is not self.part:
                    try:
                        doc.Update2(True)
                    except Exception:
                        pass

        # Обновляем чертёж
        if self.drawing is not None:
            try:
                # Активируем первый лист, чтобы размеры обновились корректно
                sheets = _com_get(self.drawing, "Sheets")
                if sheets is not None:
                    first_sheet = next(_iter_com_collection(sheets), None)
                    if first_sheet is not None:
                        first_sheet.Activate()
            except Exception:
                pass

            try:
                self.drawing.Update2(True)
            except Exception:
                try:
                    self.drawing.Update()
                except Exception:
                    logging.exception("Не удалось обновить чертёж")
                    ok = False

        try:
            self.app.CommandManager.ControlDefinitions.Item("AppUpdateAllCmd").Execute()
        except Exception:
            pass

        self.rebuild_count += 1
        return ok

    def _capture_feature_state(self) -> dict[str, dict[str, Any]]:
        state: dict[str, dict[str, Any]] = {}
        # Снимаем состояние со всех документов деталей
        docs_to_check = self.part_documents if self.mode == "assembly" else [self.part]
        
        for doc in docs_to_check:
            if doc is None: continue
            # Для сборок используем имя файла как префикс, чтобы избежать коллизий имён фич
            owner = self._doc_owner(doc) if self.mode == "assembly" else ""
            
            comp_def = _com_get(doc, "ComponentDefinition")
            features = _com_get(comp_def, "Features")
            if features is None:
                continue
            
            for index, feature in enumerate(_iter_com_collection(features)):
                fname = _com_text(_com_get(feature, "Name", "")) or f"feature_{index}"
                key = f"{owner}::{fname}" if owner else fname
                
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
                
                health = _com_get(feature, "HealthState", None)
                if health is None:
                    health = _com_get(feature, "HealthStatus", None)
                
                # Сохраняем как int или str, чтобы сравнение работало надёжно
                try:
                    health_key = int(health)
                except Exception:
                    health_key = "" if health is None else str(health)
                    
                state[key] = {"suppressed": suppressed, "health": health_key}
        return state

    def model_health_issues(self) -> list[str]:
        issues: list[str] = []
        current_state = self._capture_feature_state()
        
        for name, current in current_state.items():
            baseline = self.baseline_feature_state.get(name, {})
            if not baseline:
                continue # Новая фича, не считаем ошибкой
            
            # Сравнение здоровья
            if current.get("health") != baseline.get("health"):
                issues.append(f"{name}: health {baseline.get('health')} -> {current.get('health')}")
            
            # Сравнение подавления
            if current.get("suppressed", False) and not baseline.get("suppressed", False):
                issues.append(f"{name}: операция неожиданно подавлена")
                
        return issues

    # --------------------------------------------------------
    # parameters
    # --------------------------------------------------------

    def _doc_owner(self, doc: Any) -> str:
        """Возвращает имя владельца (файла) без расширения."""
        fn = Path(_com_text(_com_get(doc, "FullFileName", "")))
        try:
            rel = fn.resolve().relative_to(self.work_dir.resolve())
            return rel.with_suffix("").as_posix()
        except Exception:
            return fn.stem

    def _collect_taper_parameter_names(self, doc: Any) -> set[str]:
        taper_names: set[str] = set()
        comp_def = _com_get(doc, "ComponentDefinition")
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
                if group is None: continue
                for p in _iter_com_collection(group):
                    name = _com_text(_com_get(p, "Name", ""))
                    expr = _com_text(_com_get(p, "Expression", ""))
                    if re.search(r"град|deg|rad|°", expr, re.I):
                        try:
                            value = float(_com_get(p, "Value", 1.0))
                        except Exception:
                            continue
                        if abs(value) < 1e-10 and re.search(r"taper|конус|конусн|уклон", name, re.I):
                            taper_names.add(name)
        return taper_names

    def list_parameters(self) -> list[ModelParameter]:
        parameters: list[ModelParameter] = []
        
        # Определяем, из каких документов собирать параметры
        docs_to_process: list[Any] = []
        if self.mode == "assembly":
            docs_to_process = self.part_documents
        else:
            docs_to_process = [self.part]

        if not docs_to_process:
            logging.warning("Не найдено документов для сбора параметров")
            return []

        logging.info("Сбор параметров из %d документов", len(docs_to_process))

        for doc in docs_to_process:
            if doc is None: continue
            
            # Для сборок используем квалифицированные имена (owner::name)
            owner = self._doc_owner(doc) if self.mode == "assembly" else ""
            
            params_container = _com_get(_com_get(doc, "ComponentDefinition"), "Parameters")
            if params_container is None:
                logging.warning("Не найден контейнер параметров в документе: %s", _com_get(doc, "FullFileName"))
                continue

            raw_items: list[tuple[Any, str, str]] = []
            for group_name in ("UserParameters", "ModelParameters"):
                group = _com_get(params_container, group_name, None)
                if group is None: continue
                for p in _iter_com_collection(group):
                    name = _com_text(_com_get(p, "Name", ""))
                    if not name: continue
                    expr = _com_text(_com_get(p, "Expression", ""))
                    raw_items.append((p, name, expr))

            if not raw_items:
                continue

            all_names = {name for _, name, _ in raw_items}
            taper_names = self._collect_taper_parameter_names(doc)

            for p, name, expr in raw_items:
                qualified_name = f"{owner}::{name}" if owner else name
                
                try:
                    is_modifiable = bool(_com_get(p, "IsModifiable", True))
                except Exception:
                    is_modifiable = True

                dependencies: list[str] = []
                for other_name in all_names:
                    if other_name == name: continue
                    pattern = PARAM_DEPENDENCY_RE.format(name=re.escape(other_name))
                    if re.search(pattern, expr, re.I):
                        dep_qualified = f"{owner}::{other_name}" if owner else other_name
                        dependencies.append(dep_qualified)

                unit = "deg" if re.search(r"deg|rad|°|град|радиан|′|'", expr, re.I) else "mm"
                try:
                    raw_value = float(_com_get(p, "Value", 0.0))
                except Exception:
                    raw_value = 0.0
                
                factor = 180.0 / math.pi if unit == "deg" else 10.0
                value = raw_value * factor

                record = ModelParameter(
                    name=qualified_name,
                    value=value,
                    unit=unit,
                    expression=expr,
                    is_modifiable=is_modifiable,
                    is_reference=bool(dependencies),
                    dependencies=dependencies,
                    owner=owner,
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
                self.parameter_objects[qualified_name] = p
                self.parameters_by_name[qualified_name] = record
                self.baseline_expressions[qualified_name] = expr

        # Построение referenced_by
        for record in parameters:
            for dep in record.dependencies:
                parent = self.parameters_by_name.get(dep)
                if parent is not None:
                    parent.referenced_by.append(record.name)

        logging.info("Всего собрано параметров: %d", len(parameters))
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
            if record.status == "frozen":
                continue
            try:
                p.Expression = f"{float(value):.9f} {record.unit}"
            except Exception as exc:
                # Если параметр нельзя установить (например, reference), замораживаем его
                record.status = "frozen"
                record.status_reason = "expression not settable (reference parameter)"
                logging.warning("Параметр %s не принимает выражение -> заморожен (%s)", name, exc)

    def restore_baseline(self) -> None:
        for name, expr in self.baseline_expressions.items():
            record = self.parameters_by_name.get(name)
            p = self.parameter_objects.get(name)
            if record is None or p is None:
                continue
            if record.status == "frozen":
                continue
            try:
                p.Expression = expr
            except Exception:
                logging.exception("Не удалось восстановить параметр %s", name)
        self.rebuild()

    # --------------------------------------------------------
    # drawing dimensions / targets
    # --------------------------------------------------------

    def _force_drawing_references_to(self, new_part: Path) -> int:
        """Безусловно перенаправляет ВСЕ виды чертежа на указанный файл."""
        replaced = 0
        new_resolved = Path(new_part).resolve()
        sheets = _com_get(self.drawing, "Sheets")
        for sheet in _iter_com_collection(sheets):
            for view in _iter_com_collection(_com_get(sheet, "DrawingViews")):
                descriptor = _com_get(view, "ReferencedDocumentDescriptor")
                if descriptor is None:
                    continue
                referenced_file = _com_get(descriptor, "ReferencedFileDescriptor")
                if referenced_file is None:
                    continue
                try:
                    referenced_file.ReplaceReference(str(new_resolved))
                    replaced += 1
                except Exception:
                    logging.exception("Не удалось принудительно заменить ссылку вида")
        logging.info(
            "Ссылки чертежа принудительно направлены на %s: видов=%d",
            new_resolved.name, replaced,
        )
        return replaced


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

    def save_checkpoint(self, tag: str, checkpoint_dir: Path) -> tuple[list[Path], Path]:
        checkpoint_dir.mkdir(parents=True, exist_ok=True)
        
        # Сохраняем все открытые документы
        for doc in self.part_documents + self.assembly_documents:
            try:
                doc.Save()
            except Exception:
                logging.exception("Не удалось сохранить документ перед чекпоинтом")
        
        try:
            self.drawing.Save()
        except Exception:
            logging.exception("Не удалось сохранить чертёж перед чекпоинтом")

        copied: list[Path] = []
        for wf in self.work_files:
            try:
                rel = wf.relative_to(self.work_dir)
            except Exception:
                rel = Path(wf.name)
            dst = checkpoint_dir / rel
            dst.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(wf, dst)
            copied.append(dst)

        cp_drawing = checkpoint_dir / self.work_drawing.name
        shutil.copy2(self.work_drawing, cp_drawing)
        
        return copied, cp_drawing

    def close(self) -> None:
        import gc
        for doc in (self.drawing, self.part):
            try:
                if doc is not None:
                    doc.Close(True)
            except Exception:
                pass
        
        # Закрываем все остальные открытые документы (на всякий случай)
        if self.app is not None:
            try:
                for doc in _iter_com_collection(self.app.Documents):
                    try:
                        doc.Close(True)
                    except Exception:
                        pass
            except Exception:
                pass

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


# ================= mapping / targets (без изменений) =================
def _build_targets(table_rows, drawing_dims, match_results, match_tol):
    targets = []
    for result in match_results:
        if result.drawing_index is None:
            continue
        if result.status not in {"matched_exact_view", "matched_fallback", "ambiguous_resolved"}:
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
        targets.append(TargetDimension(
            table_row=table_row.row, drawing_index=result.drawing_index,
            reference_key=drawing_dim.reference_key, sheet=drawing_dim.sheet,
            view_name=drawing_dim.view_name, text=drawing_dim.text, unit=drawing_dim.unit,
            current_value=drawing_dim.value, target_value=float(target_value),
            target_min=float(target_min), target_max=float(target_max),
            has_explicit_range=bool(table_row.has_explicit_range), weight=weight,
            status="active", status_reason="", parameter_links=[], map_confidence=0.0,
            final_value=None))
    return targets


def _build_dimension_parameter_links(parameters, targets, match_tol):
    active_params = [p for p in parameters if p.status == "active"]
    link_tol = max(0.05, match_tol * 5.0)
    for target in targets:
        candidates = []
        for param in active_params:
            if param.unit != target.unit:
                continue
            candidates.append((abs(param.value - target.current_value), param))
        candidates.sort(key=lambda item: item[0])
        links = []
        if candidates:
            best_diff, best_param = candidates[0]
            if best_diff <= link_tol:
                links = [p.name for d, p in candidates if d <= link_tol]
                confidence = max(0.0, 1.0 - best_diff / link_tol)
            else:
                links = [p.name for _, p in candidates[:3]]
                confidence = 0.1
        else:
            confidence = 0.0
        target.parameter_links = links[:50]
        target.map_confidence = confidence
        if not links:
            target.status = "unmapped"
            target.status_reason = "no parameter candidates found"
            target.weight = 0.0


def _screen_parameters(parameters, targets):
    # НЕ замораживаем по отсутствию связей — реальный скрининг в logic.py
    return


def prepare(folder, visible=True, match_tol=0.02, auto_resolve=True, default_range_mm=0.0, table_index=None):
    part_path, drawing_path, table_path = InventorSession.find_input_files(folder)
    logging.info("Деталь/сборка: %s", part_path)
    logging.info("Чертёж: %s", drawing_path)
    logging.info("Таблица: %s", table_path)
    session = InventorSession(part_path=part_path, drawing_path=drawing_path, table_path=table_path, visible=visible)
    session.open()
    parameters = session.list_parameters()
    drawing_dims = session.read_drawing_dimensions()
    logging.info(f"Прочитано размеров с чертежа: {len(drawing_dims)}")
    table_rows, all_tables = tm.process_table(table_path, default_range_mm=default_range_mm, table_index=table_index)
    if len(all_tables) > 1:
        logging.info("Найдено таблиц замеров: %d. Выбрана: '%s'", len(all_tables), all_tables[-1 if table_index is None else table_index].title)
    match_results = tm.match_table_and_drawing(table_rows, drawing_dims, tol_mm=match_tol, auto_resolve_ambiguous=auto_resolve)
    targets = _build_targets(table_rows, drawing_dims, match_results, match_tol)
    _build_dimension_parameter_links(parameters, targets, match_tol)
    _screen_parameters(parameters, targets)
    result = PreprocessResult(
        part_path=part_path, drawing_path=drawing_path, table_path=table_path,
        work_part=session.work_part, work_drawing=session.work_drawing,
        parameters=parameters, drawing_dimensions=drawing_dims, table_rows=table_rows,
        match_results=match_results, targets=targets,
        baseline_feature_state=session.baseline_feature_state, messages=[])
    result.mode = session.mode
    result.work_files = list(session.work_files)
    return result, session


def _print_matching_summary(pre):
    counts = {}
    for match in pre.match_results:
        counts[match.status] = counts.get(match.status, 0) + 1
    print("Статусы сопоставления таблицы:")
    for status, count in sorted(counts.items()):
        print(f"  {status}: {count}")
    print(f"Создано целевых размеров: {len(pre.targets)}")
    active = sum(1 for t in pre.targets if t.status == "active" and t.weight > 0.0)
    print(f"Активных целевых размеров: {active}")


def main():
    parser = argparse.ArgumentParser(description="Preprocessing + запуск решения.")
    parser.add_argument("--folder", default=".")
    parser.add_argument("--visible", action="store_true")
    parser.add_argument("--tol", type=float, default=0.02)
    parser.add_argument("--auto-resolve", action="store_true")
    parser.add_argument("--table-index", type=int, default=None)
    args = parser.parse_args()
    import logic
    import postprocessing
    pre, session = prepare(folder=args.folder, visible=args.visible, match_tol=args.tol,
                           auto_resolve=args.auto_resolve, table_index=args.table_index)
    post = postprocessing.Postprocessor(session.work_dir)
    post.save_preprocess_report(pre)
    post.save_checkpoint("baseline", session, pre)
    _print_matching_summary(pre)
    solver_result = logic.run(pre, session, post)
    if pre.targets:
        session.apply_target_tolerances(pre.targets)
        post.save_checkpoint("final_with_tolerances", session, pre)
    post.finalize(pre, session, solver_result)
    print("Готово.")
    print("Рабочая папка:", session.work_dir)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())