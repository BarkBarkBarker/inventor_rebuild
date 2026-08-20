# app.py
# -*- coding: utf-8 -*-

from pathlib import Path
from time import perf_counter

import datetime
import hashlib
import json
import logging
import math
import re
import shutil
import sys

import numpy as np

try:
    from report_ui import show_table, stop_ui
except Exception:
    show_table = None
    stop_ui = None


def _base_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


BASE_DIR = _base_dir()

DEFAULT_CONFIG = {
    "MODEL_DIR": "",
    "APPLY_CHANGES": True,
    "VISIBLE_INVENTOR": True,
    "HYPERPARAM_TEST": False,
    "AUTO_RESOLVE_AMBIGUOUS": True,
    "SHEET_NAME": None,
    "USE_TWO_PHASE": False,
    "MAX_ACTIVE_PARAMS": 100,
    "MATCH_TOL_MM": 0.02,
    "RESULT_TOL_MM": 0.02,
    "EPS_MM": 0.1,
    "MAX_ITER": 3,
    "MAX_PARAM_STEP_MM": 0.5,
    "SHOW_TABLE_WINDOWS": True,
    "SAVE_REPORTS": True,
    "SAVE_REPORT_IMAGES": False,
}


def load_config() -> dict:
    cfg = DEFAULT_CONFIG.copy()
    cfg_path = BASE_DIR / "config.json"

    if cfg_path.exists():
        try:
            user_cfg = json.loads(cfg_path.read_text(encoding="utf-8"))
            if isinstance(user_cfg, dict):
                cfg.update(user_cfg)
        except Exception as exc:
            print(f"Не удалось прочитать config.json: {exc}")
    else:
        try:
            cfg_path.write_text(
                json.dumps(cfg, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )
            print(f"Создан файл настроек по умолчанию: {cfg_path}")
        except Exception as exc:
            print(f"Не удалось создать config.json рядом с exe: {exc}")

    return cfg


def first_file(folder: Path, patterns, what: str) -> Path:
    if isinstance(patterns, str):
        patterns = [patterns]

    for pattern in patterns:
        for p in sorted(folder.glob(pattern)):
            if not p.name.startswith("~$"):
                return p

    raise FileNotFoundError(f"Не найден {what} в папке {folder}")


def target_limits(target: dict) -> tuple[float, float]:
    val = float(target.get("target_mm", 0.0))
    low = target.get("target_min_mm")
    high = target.get("target_max_mm")

    low = float(low) if low is not None else val
    high = float(high) if high is not None else val

    return low, high


def safe_stage_name(value: str) -> str:
    s = str(value)
    s = re.sub(r"[^0-9A-Za-zА-Яа-яЁё_-]+", "_", s)
    s = re.sub(r"_+", "_", s)
    return s.strip("_") or "stage"


def _safe_stage_name(value: str) -> str:
    return safe_stage_name(value)


def file_hash(path: Path) -> str:
    h = hashlib.sha256()

    with Path(path).open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)

    return h.hexdigest()


def _float_or_none(value):
    try:
        if value is None:
            return None
        return float(value)
    except Exception:
        return None


def serialize_targets(targets: list[dict]) -> list[dict]:
    result = []

    for t in targets:
        tol = t.get("tolerance_mm")
        if isinstance(tol, (tuple, list)):
            tol = list(tol)

        result.append(
            {
                "source_index": t.get("source_index"),
                "sheet": t.get("sheet", ""),
                "view_name": t.get("view_name", ""),
                "text": t.get("text", ""),
                "unit": t.get("unit", "mm"),
                "value_mm": _float_or_none(t.get("value_mm")),
                "target_mm": _float_or_none(t.get("target_mm")),
                "target_min_mm": _float_or_none(t.get("target_min_mm")),
                "target_max_mm": _float_or_none(t.get("target_max_mm")),
                "has_explicit_range": bool(t.get("has_explicit_range", True)),
                "tolerance_mm": tol,
                "label": t.get("label", t.get("text", "")),
            }
        )

    return result


def serialize_direct_by_row(direct_by_row: dict) -> dict:
    result = {}

    for row, info in (direct_by_row or {}).items():
        try:
            row_key = str(int(row))
        except Exception:
            continue

        if isinstance(info, dict):
            result[row_key] = {
                "name": info.get("name", ""),
                "model_start_mm": _float_or_none(info.get("model_start_mm")),
                "model_final_mm": _float_or_none(info.get("model_final_mm")),
            }
        else:
            result[row_key] = {"name": str(info)}

    return result


def make_checkpoint_callback(
    cfg: dict,
    data_dir: Path,
    run_name: str,
    model_dir: Path,
    part_path: Path,
    drawing_path: Path,
    changes_path: Path,
    output_part: Path,
    output_drawing: Path,
    targets: list[dict],
):
    counter = {"n": 0}

    original_hashes = {
        "original_part": file_hash(part_path),
        "original_drawing": file_hash(drawing_path),
        "changes": file_hash(changes_path),
    }

    def checkpoint_callback(stage: str, state: dict) -> None:
        try:
            counter["n"] += 1

            cp_root = Path(data_dir) / "checkpoints" / run_name
            cp_root.mkdir(parents=True, exist_ok=True)

            iteration = int(state.get("iteration", 0))
            safe_stage = safe_stage_name(stage)
            cp_dir = cp_root / f"{counter['n']:03d}_iter{iteration:03d}_{safe_stage}"
            cp_dir.mkdir(parents=True, exist_ok=True)

            cp_part = cp_dir / "checkpoint.ipt"
            cp_drawing = cp_dir / "checkpoint.idw"

            shutil.copy2(output_part, cp_part)
            shutil.copy2(output_drawing, cp_drawing)

            values = state.get("values", [])
            try:
                values = [float(x) for x in np.asarray(values, dtype=float)]
            except Exception:
                values = []

            meta = {
                "timestamp": datetime.datetime.now().isoformat(),
                "run_name": run_name,
                "stage": stage,
                "iteration": iteration,
                "config": cfg,
                "model_dir": str(model_dir),
                "original_part": str(part_path),
                "original_drawing": str(drawing_path),
                "changes_path": str(changes_path),
                "output_part_name": Path(output_part).name,
                "output_drawing_name": Path(output_drawing).name,
                "checkpoint_part_name": cp_part.name,
                "checkpoint_drawing_name": cp_drawing.name,
                "hashes": original_hashes,
                "targets": serialize_targets(targets),
                "values": values,
                "parameter_expressions": state.get("parameter_expressions", {}),
                "fixed_parameters": state.get("fixed_parameters", []),
                "banned_parameters": state.get("banned_parameters", []),
                "direct_discovered_names": state.get("direct_discovered_names", []),
                "direct_parameter_by_row": serialize_direct_by_row(
                    state.get("direct_parameter_by_row", {})
                ),
            }

            (cp_dir / "checkpoint.json").write_text(
                json.dumps(meta, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )

            (cp_root / "latest_checkpoint.txt").write_text(
                str(cp_dir),
                encoding="utf-8",
            )

            logging.info("Чекпоинт сохранён: %s", cp_dir)
            print(f"Чекпоинт сохранён: {cp_dir}")
        except Exception:
            logging.exception("Не удалось создать чекпоинт")

    return checkpoint_callback


def list_checkpoints(data_dir: Path):
    root = Path(data_dir) / "checkpoints"
    result = []

    if not root.exists():
        return result

    for meta_path in root.rglob("checkpoint.json"):
        try:
            meta = json.loads(meta_path.read_text(encoding="utf-8"))
            ts = meta.get("timestamp")

            if not ts:
                ts = datetime.datetime.fromtimestamp(meta_path.stat().st_mtime).isoformat()

            result.append((ts, meta_path.parent, meta))
        except Exception:
            logging.exception("Не удалось прочитать чекпоинт: %s", meta_path)

    result.sort(key=lambda x: x[0])
    return [(path, meta) for _, path, meta in result]


def find_latest_checkpoint(data_dir: Path):
    items = list_checkpoints(data_dir)
    if not items:
        return None, None
    return items[-1]


def validate_checkpoint_meta(meta: dict, part_path: Path, drawing_path: Path, changes_path: Path) -> None:
    hashes = meta.get("hashes", {})

    current = {
        "original_part": file_hash(part_path),
        "original_drawing": file_hash(drawing_path),
        "changes": file_hash(changes_path),
    }

    for key, stored in hashes.items():
        if stored and current.get(key) != stored:
            raise RuntimeError(
                f"Восстановление невозможно: исходный файл для ключа '{key}' "
                "изменился после создания чекпоинта."
            )


def ask_yes_no(prompt: str, default: bool = False) -> bool:
    try:
        answer = input(prompt).strip().lower()
        if not answer:
            return default
        return answer in {"y", "yes", "да", "д", "1", "true"}
    except Exception:
        return default


def save_iteration_report(
    reporter,
    name: str,
    title: str,
    targets: list,
    values,
    tolerance_mm: float,
    direct_by_row: dict | None = None,
) -> None:
    headers = [
        "№",
        "Размер",
        "Исходный",
        "Цель",
        "Текущее",
        "Ошибка",
        "Диапазон",
        "Параметр",
        "Статус",
    ]

    rows = []
    colors = []

    direct_norm: dict[int, Any] = {}

    if direct_by_row:
        for key, value in direct_by_row.items():
            try:
                direct_norm[int(key)] = value
            except Exception:
                continue

    for i, target in enumerate(targets):
        target_value = float(target.get("target_mm", 0.0))

        if i < len(values):
            current_value = float(values[i])
        else:
            current_value = float("nan")

        low, high = target_limits(target)

        if math.isfinite(current_value):
            error = abs(current_value - target_value)
            in_range = low - tolerance_mm <= current_value <= high + tolerance_mm
        else:
            error = float("nan")
            in_range = False

        status = "В диапазоне" if in_range else "Вне диапазона"
        color = "#c6efce" if in_range else "#ffc7ce"
        initial_value = target.get("value_mm", "")

        model_name = ""
        direct_info = direct_norm.get(i)

        if direct_info is not None:
            if isinstance(direct_info, dict):
                model_name = direct_info.get("name", "")
            else:
                model_name = str(direct_info)

        rows.append(
            [
                i + 1,
                target.get("text", ""),
                initial_value,
                f"{target_value:.6g}",
                f"{current_value:.6g}",
                f"{error:.6g}",
                f"{low:.6g} ... {high:.6g}",
                model_name,
                status,
            ]
        )

        colors.append(color)

    reporter.save_table(name, title, headers, rows, colors)


def make_iteration_callback(reporter, cfg: dict):
    if reporter is None:
        return None

    iteration_counter = {"n": 0}

    def on_solve_iteration(stage: str, values, targets_, direct_by_row=None):
        if reporter is None:
            return

        iteration_counter["n"] += 1

        safe_stage = safe_stage_name(stage)
        name = f"iteration_{iteration_counter['n']:02d}_{safe_stage}"
        title = f"Промежуточный отчёт: {stage}"

        try:
            save_iteration_report(
                reporter,
                name,
                title,
                targets_,
                values,
                float(cfg.get("RESULT_TOL_MM", 0.02)),
                direct_by_row=direct_by_row,
            )
        except Exception:
            logging.exception(
                "Не удалось сохранить промежуточный отчёт: %s",
                stage,
            )

    return on_solve_iteration


def build_result_table(
    targets: list[dict],
    final_values,
    initial_values,
    target_values,
    direct_by_row: dict,
    tol: float,
    damaged_flags=None,
):
    headers = [
        "№",
        "Размер",
        "Исходный",
        "Цель",
        "Фактический",
        "Ошибка",
        "Параметр модели",
        "Статус",
    ]

    if damaged_flags is not None:
        headers.append("Поврежден")

    damaged_col = len(headers) - 1 if damaged_flags is not None else None

    rows = []
    colors = []
    cell_styles = {}
    all_in_range = True

    direct_norm = {}
    for k, v in (direct_by_row or {}).items():
        try:
            direct_norm[int(k)] = v
        except Exception:
            continue

    for i, target in enumerate(targets):
        final_value = float(final_values[i]) if i < len(final_values) else float("nan")
        target_value = (
            float(target_values[i])
            if target_values is not None and i < len(target_values)
            else float(target.get("target_mm", 0.0))
        )

        initial_value = (
            float(initial_values[i])
            if initial_values is not None and i < len(initial_values)
            else float(target.get("value_mm", target_value))
        )

        error = abs(final_value - target_value) if math.isfinite(final_value) else float("nan")
        low, high = target_limits(target)

        in_range = (
            math.isfinite(final_value)
            and low - tol <= final_value <= high + tol
        )

        if not in_range:
            all_in_range = False

        direct = direct_norm.get(i)
        if isinstance(direct, dict):
            model_name = direct.get("name", "")
        else:
            model_name = str(direct) if direct else ""

        damaged = False
        if damaged_flags is not None and i < len(damaged_flags):
            damaged = bool(damaged_flags[i])

        initial_error = abs(initial_value - target_value) if math.isfinite(initial_value) else float("inf")

        if damaged:
            if in_range:
                if math.isfinite(error) and error <= tol:
                    status = "Достигнуто, размер повреждён"
                else:
                    status = "В диапазоне, размер повреждён"
            else:
                status = "Вне диапазона, размер повреждён"
        else:
            if direct and in_range and math.isfinite(error) and error <= tol:
                status = "Прямой параметр"
            elif in_range and math.isfinite(error) and error <= tol:
                status = "Достигнуто"
            elif in_range:
                status = "В диапазоне, не в середине"
            elif math.isfinite(error) and error < initial_error:
                status = "Улучшено, но вне диапазона"
            else:
                status = "Вне диапазона"

        if in_range:
            color = "#c6efce" if math.isfinite(error) and error <= tol else "#ffeb9c"
        else:
            color = "#ffc7ce"

        row = [
            i + 1,
            target.get("text", ""),
            f"{initial_value:.6g}",
            f"{target_value:.6g}",
            f"{final_value:.6g}",
            f"{error:.6g}",
            model_name,
            status,
        ]

        if damaged_flags is not None:
            row.append("Да" if damaged else "Нет")

        rows.append(row)
        colors.append(color)

        if damaged and damaged_col is not None:
            cell_styles[(i, damaged_col)] = ("#000000", "#ffffff")

    return headers, rows, colors, cell_styles, all_in_range


def show_report_table(show_windows: bool, title: str, headers, rows, colors):
    if show_windows and show_table:
        try:
            show_table(title, headers, rows, colors)
        except Exception:
            logging.exception("Не удалось открыть окно: %s", title)


def finalize_solution(
    ir,
    app,
    cfg: dict,
    reporter,
    show_windows: bool,
    model_dir: Path,
    part_path: Path,
    output_part: Path,
    output_drawing: Path,
    targets: list[dict],
    dimensions: list[dict],
    part,
    drawing,
    parameters: list[dict],
    final_values,
    solve_report: dict,
    mode_name: str,
):
    tol = float(cfg.get("RESULT_TOL_MM", 0.02))

    target_values = np.asarray([float(t["target_mm"]) for t in targets], dtype=float)

    initial_values = solve_report.get("initial_values")
    if initial_values is None:
        initial_values = np.asarray(
            [float(t.get("value_mm", t["target_mm"])) for t in targets],
            dtype=float,
        )

    direct_by_row = solve_report.get("direct_by_row", {})

    headers, rows, colors, cell_styles, all_in_range = build_result_table(
        targets=targets,
        final_values=final_values,
        initial_values=initial_values,
        target_values=target_values,
        direct_by_row=direct_by_row,
        tol=tol,
        damaged_flags=None,
    )

    if reporter:
        try:
            reporter.save_table(
                "result_table",
                f"Результаты изменения модели ({mode_name})",
                headers,
                rows,
                colors,
                cell_styles,
            )
        except Exception:
            logging.exception("Не удалось сохранить отчёт результатов")

    show_report_table(
        show_windows,
        f"Результаты изменения модели ({mode_name})",
        headers,
        rows,
        colors,
    )

    if all_in_range:
        try:
            ir.apply_final_drawing_tolerances(drawing, targets, final_values)
            part.Save()
            drawing.Save()
        except Exception:
            logging.exception("Не удалось применить допуски и сохранить успешный результат")

        if reporter:
            try:
                reporter.save_table(
                    "result_table_success",
                    f"Итоговый отчёт SUCCESS ({mode_name})",
                    headers,
                    rows,
                    colors,
                    cell_styles,
                )
            except Exception:
                logging.exception("Не удалось сохранить success-отчёт")

        print("Сохранено:", output_part)
        return final_values, None

    logging.error(
        "Не все размеры попали в фактические диапазоны. "
        "Доступен рисковый режим либо сохранение fail-копий."
    )

    if ask_yes_no("Запустить рисковый режим? [y/N]: ", False):
        try:
            risky_max_iter = max(1, int(cfg.get("MAX_ITER", 3))) + 2

            final_values, damaged, part, drawing, parameters, risky_report = ir.solve_risky(
                app=app,
                part=part,
                drawing=drawing,
                parameters=parameters,
                targets=targets,
                eps_mm=float(cfg.get("EPS_MM", 0.1)),
                tolerance_mm=tol,
                monitor_dimensions=dimensions,
                previous_report=solve_report,
                max_iter=risky_max_iter,
                max_active_params=int(cfg.get("MAX_ACTIVE_PARAMS", 60)),
            )

            headers_risky, rows_risky, colors_risky, cell_styles_risky, all_in_range_risky = build_result_table(
                targets=targets,
                final_values=final_values,
                initial_values=initial_values,
                target_values=target_values,
                direct_by_row=solve_report.get("direct_by_row", {}),
                tol=tol,
                damaged_flags=damaged,
            )

            try:
                ir.apply_final_drawing_tolerances(
                    drawing,
                    targets,
                    final_values,
                    damaged_flags=damaged,
                )
                part.Save()
                drawing.Save()

                risky_part, risky_drawing = ir.save_snapshot_documents(
                    part=part,
                    drawing=drawing,
                    output_part=output_part,
                    output_drawing=output_drawing,
                    original_part=part_path,
                    model_dir=model_dir,
                    suffix="risky",
                )

                print("Risky деталь:", risky_part)
                print("Risky чертёж:", risky_drawing)
            except Exception:
                logging.exception("Не удалось сохранить risky-результат")

            if reporter:
                try:
                    reporter.save_table(
                        "result_table_risky",
                        f"Итоговый отчёт RISKY ({mode_name})",
                        headers_risky,
                        rows_risky,
                        colors_risky,
                        cell_styles_risky,
                    )
                except Exception:
                    logging.exception("Не удалось сохранить risky-отчёт")

            show_report_table(
                show_windows,
                f"Результаты рискового режима ({mode_name})",
                headers_risky,
                rows_risky,
                colors_risky,
            )

            if not all_in_range_risky:
                logging.error("Рисковый режим завершён: не все размеры попали в диапазоны.")

            return final_values, damaged

        except Exception:
            logging.exception("Рисковый режим завершился критической ошибкой")

    try:
        fail_part, fail_drawing = ir.save_snapshot_documents(
            part=part,
            drawing=drawing,
            output_part=output_part,
            output_drawing=output_drawing,
            original_part=part_path,
            model_dir=model_dir,
            suffix="fail",
        )
        print("Fail деталь:", fail_part)
        print("Fail чертёж:", fail_drawing)
    except Exception:
        logging.exception("Не удалось сохранить fail-копии модели и чертежа")

    if reporter:
        try:
            reporter.save_table(
                "result_table_fail",
                f"Итоговый отчёт FAIL ({mode_name})",
                headers,
                rows,
                colors,
                cell_styles,
            )
        except Exception:
            logging.exception("Не удалось сохранить fail-отчёт")

    raise RuntimeError(
        "Не все размеры попали в фактические диапазоны. "
        "Сохранены файлы с суффиксом _fail."
    )


def run() -> None:
    cfg = load_config()

    from app_logging import setup_logging, get_data_dir
    from report_output import ReportWriter

    log_path = setup_logging(BASE_DIR, "InventorUpdater")
    data_dir = get_data_dir(BASE_DIR)

    save_reports = bool(cfg.get("SAVE_REPORTS", True))
    show_windows = bool(cfg.get("SHOW_TABLE_WINDOWS", True))

    reporter = (
        ReportWriter(
            data_dir,
            save_png=bool(cfg.get("SAVE_REPORT_IMAGES", False)),
        )
        if save_reports
        else None
    )

    print("Лог:", log_path)
    if reporter:
        print("Отчёты:", reporter.dir)

    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
    )

    model_dir_cfg = str(cfg.get("MODEL_DIR") or "").strip()
    if model_dir_cfg:
        model_dir = Path(model_dir_cfg).expanduser()
        if not model_dir.is_absolute():
            model_dir = BASE_DIR / model_dir
        model_dir = model_dir.resolve()
    else:
        model_dir = BASE_DIR / "Модели"

    if not model_dir.exists():
        raise FileNotFoundError(f"Папка моделей не найдена: {model_dir}")

    part_path = first_file(model_dir, "*.ipt", "деталь .ipt")
    drawing_path = first_file(model_dir, "*.idw", "чертёж .idw")
    changes_path = first_file(
        model_dir,
        ["*.xlsx", "*.csv", "*.txt"],
        "таблица изменений .xlsx/.csv",
    )

    output_part = model_dir / f"{part_path.stem}_updated.ipt"
    output_drawing = output_part.with_suffix(".idw")

    print("Деталь:", part_path)
    print("Чертёж:", drawing_path)
    print("Таблица:", changes_path)
    print("Результат:", output_part)

    try:
        import pywintypes  # noqa: F401
        import pythoncom  # noqa: F401
        import win32com.client  # noqa: F401
    except ModuleNotFoundError as exc:
        raise RuntimeError(
            f"Отсутствует модуль {exc.name}. "
            "Для сборки/запуска нужен Python с установленным pywin32."
        ) from exc

    import inventor_rebuild as ir

    changes = ir.load_changes(
        changes_path,
        cfg.get("SHEET_NAME", None),
        default_range_mm=float(cfg.get("EPS_MM", 0.1)),
    )

    print(f"Прочитано изменений: {len(changes)}")
    for item in changes:
        unit = "°" if item.unit == "deg" else "мм"
        print(f"  строка {item.row}: {item.old_mm:g} -> {item.new_mm:g} {unit}")

    if not changes:
        print("В таблице нет изменений для применения.")
        return

    shutil.copy2(part_path, output_part)
    shutil.copy2(drawing_path, output_drawing)
    print("Копии подготовлены")

    if not bool(cfg.get("APPLY_CHANGES", True)):
        print("DRY RUN: Inventor не запускается, исходная модель не изменяется.")
        return

    started = perf_counter()

    def progress(step: str, message: str) -> None:
        elapsed = perf_counter() - started
        print(f"[{elapsed:8.1f} с] [{step}] {message}", flush=True)

    progress("1/7", "Подключение к Inventor...")
    app = ir.connect_inventor(bool(cfg.get("VISIBLE_INVENTOR", True)))
    progress("1/7", "Inventor подключен")

    progress("2/7", "Открытие копии детали и чертежа...")
    part, drawing = ir.open_part_and_drawing(app, output_part, output_drawing)
    progress("2/7", "Файлы Inventor открыты")

    progress("3/7", "Переназначение ссылки чертежа на копию детали...")
    ir.replace_drawing_reference(drawing, part_path, output_part)
    drawing.Save()
    progress("3/7", "Ссылка переназначена")

    progress("4/7", "Первое обновление модели и чертежа...")
    ir.rebuild(app, part, drawing)
    progress("4/7", "Первое обновление завершено")

    progress("5/7", "Чтение размеров чертежа...")
    dimensions = ir.drawing_dimensions(drawing)
    progress("5/7", f"Размеры прочитаны: {len(dimensions)}")

    print("Прочитанные обозначения размеров:")
    for i, dim in enumerate(dimensions):
        view = dim.get("view_name", "")
        unit_char = "°" if dim.get("unit") == "deg" else "мм"
        print(
            f"  [{i}] value={dim['value_mm']:g} {unit_char}, "
            f"text={dim['text']!r}, view={view!r}, "
            f"tolerance={dim.get('tolerance_mm')}"
        )

    progress("6/7", "Сопоставление номиналов с картой замеров...")
    matches, match_statuses = ir.match_changes(
        dimensions,
        changes,
        float(cfg.get("MATCH_TOL_MM", 0.02)),
        auto_resolve_ambiguous=bool(cfg.get("AUTO_RESOLVE_AMBIGUOUS", True)),
    )
    progress("6/7", f"Сопоставление завершено: {len(matches)}")

    match_by_row = {m["change"].row: m for m in matches}

    STATUS_COLORS = {
        "exact_view": ("#c6efce", "#000000"),
        "fallback_sheet": ("#e2efda", "#000000"),
        "ambiguous": ("#ffeb9c", "#000000"),
        "unresolved": ("#ffc7ce", "#000000"),
        "not_found": ("#000000", "#ffffff"),
    }

    STATUS_LABELS = {
        "exact_view": "Найдено в виде",
        "fallback_sheet": "Найдено (базовый вид)",
        "ambiguous": "Неоднозначность разрешена",
        "unresolved": "Неоднозначность не разрешена",
        "not_found": "Не найдено на чертеже",
    }

    table1_headers = [
        "Строка",
        "Вид",
        "Размер по чертежу",
        "Факт. размер",
        "Найдено на чертеже",
        "Статус",
    ]

    table1_rows = []
    table1_colors = []

    for change in changes:
        status = match_statuses.get(change.row, "not_found")
        color = STATUS_COLORS.get(status, ("#ffffff", "#000000"))
        label = STATUS_LABELS.get(status, status)

        matched_dim_text = ""
        match = match_by_row.get(change.row)
        if match:
            d = dimensions[match["dimension_index"]]
            matched_dim_text = f"{d['value_mm']:g} [{d.get('view_name', '')}]"

        table1_rows.append(
            [
                change.row,
                change.view_name,
                change.old_text,
                change.new_text,
                matched_dim_text,
                label,
            ]
        )
        table1_colors.append(color)

    if reporter:
        try:
            reporter.save_table(
                "match_status",
                "Сопоставление изменений",
                table1_headers,
                table1_rows,
                table1_colors,
            )
        except Exception:
            logging.exception("Не удалось сохранить отчёт 'Сопоставление изменений'")

    show_report_table(
        show_windows,
        "Сопоставление изменений",
        table1_headers,
        table1_rows,
        table1_colors,
    )

    progress("7/7", "Чтение параметров модели...")
    parameters = ir.all_part_parameters(part, dimensions)
    progress("7/7", f"Параметры прочитаны: {len(parameters)}")

    print("Параметры в порядке приоритета:")
    for parameter in parameters:
        factor = 180.0 / np.pi if parameter.get("unit") == "deg" else 10.0
        parameter_value = parameter["value_cm"] * factor
        parameter_unit = "°" if parameter.get("unit") == "deg" else "мм"
        print(
            f"  {parameter['name']}: {parameter_value:g} {parameter_unit}, "
            f"расстояние до ближайшего размера: "
            f"{parameter.get('priority_distance_mm', float('nan')):g} мм"
        )

    print(f"Размеров чертежа: {len(dimensions)}")
    print(f"Сопоставлено изменений: {len(matches)}")
    print(f"Параметров модели: {len(parameters)}")

    if not matches:
        raise RuntimeError("Ни одно изменение из таблицы не найдено на чертеже.")

    targets = []
    for m in matches:
        target = dict(dimensions[m["dimension_index"]])
        target["source_index"] = m["dimension_index"]
        target["target_mm"] = m["change"].new_mm
        target["unit"] = m["change"].unit
        target["target_min_mm"] = m["change"].new_min_mm
        target["target_max_mm"] = m["change"].new_max_mm
        target["has_explicit_range"] = m["change"].has_explicit_range
        targets.append(target)

    for match in matches:
        dim = dimensions[match["dimension_index"]]
        change = match["change"]
        print(f"  {dim['sheet']}: {dim['value_mm']:g} -> {change.new_mm:g} мм")

    run_name = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")

    checkpoint_callback = make_checkpoint_callback(
        cfg=cfg,
        data_dir=data_dir,
        run_name=run_name,
        model_dir=model_dir,
        part_path=part_path,
        drawing_path=drawing_path,
        changes_path=changes_path,
        output_part=output_part,
        output_drawing=output_drawing,
        targets=targets,
    )

    iteration_callback = make_iteration_callback(reporter, cfg)

    solve_report = {}

    final_values, part, drawing, parameters = ir.solve(
        app,
        part,
        drawing,
        parameters,
        targets,
        eps_mm=float(cfg.get("EPS_MM", 0.1)),
        max_iter=int(cfg.get("MAX_ITER", 3)),
        tolerance_mm=float(cfg.get("RESULT_TOL_MM", 0.02)),
        max_step_mm=float(cfg.get("MAX_PARAM_STEP_MM", 0.5)),
        output_part=output_part,
        output_drawing=output_drawing,
        original_part=part_path,
        monitor_dimensions=dimensions,
        solve_report=solve_report,
        two_phase=bool(cfg.get("USE_TWO_PHASE", True)),
        max_active_params=int(cfg.get("MAX_ACTIVE_PARAMS", 60)),
        iteration_callback=iteration_callback,
        checkpoint_callback=checkpoint_callback,
        resume_state=None,
    )

    target_values = np.asarray([float(t["target_mm"]) for t in targets], dtype=float)
    errors = final_values - target_values
    max_error = float(np.max(np.abs(errors)))
    rms_error = float(np.sqrt(np.mean(np.square(errors))))

    print("Максимальная остаточная ошибка:", max_error, "мм")
    print("Среднеквадратичная ошибка:", rms_error, "мм")

    fixed_parameters = solve_report.get("fixed_parameters", [])
    banned_parameters = solve_report.get("banned_parameters", [])

    if fixed_parameters:
        print(
            "Параметры без влияния на размеры (восстановлены исходными):",
            ", ".join(fixed_parameters),
        )

    if banned_parameters:
        print(
            "Нестабильные параметры (исключены из варьирования):",
            ", ".join(banned_parameters),
        )

    finalize_solution(
        ir=ir,
        app=app,
        cfg=cfg,
        reporter=reporter,
        show_windows=show_windows,
        model_dir=model_dir,
        part_path=part_path,
        output_part=output_part,
        output_drawing=output_drawing,
        targets=targets,
        dimensions=dimensions,
        part=part,
        drawing=drawing,
        parameters=parameters,
        final_values=final_values,
        solve_report=solve_report,
        mode_name="обычный режим",
    )

    if stop_ui:
        try:
            stop_ui()
        except Exception:
            pass


def run_restore() -> None:
    cfg = load_config()

    from app_logging import setup_logging, get_data_dir
    from report_output import ReportWriter

    log_path = setup_logging(BASE_DIR, "InventorUpdaterRestore")
    data_dir = get_data_dir(BASE_DIR)

    save_reports = bool(cfg.get("SAVE_REPORTS", True))
    show_windows = bool(cfg.get("SHOW_TABLE_WINDOWS", True))

    reporter = (
        ReportWriter(
            data_dir,
            save_png=bool(cfg.get("SAVE_REPORT_IMAGES", False)),
        )
        if save_reports
        else None
    )

    print("Лог:", log_path)
    if reporter:
        print("Отчёты:", reporter.dir)

    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
    )

    cp_dir, meta = find_latest_checkpoint(data_dir)

    if cp_dir is None or meta is None:
        print("Чекпоинты не найдены.")
        return

    print("Выбран чекпоинт:", cp_dir)

    model_dir_cfg = str(cfg.get("MODEL_DIR") or "").strip()
    if model_dir_cfg:
        model_dir = Path(model_dir_cfg).expanduser()
        if not model_dir.is_absolute():
            model_dir = BASE_DIR / model_dir
        model_dir = model_dir.resolve()
    else:
        model_dir = BASE_DIR / "Модели"

    if not model_dir.exists():
        raise FileNotFoundError(f"Папка моделей не найдена: {model_dir}")

    part_path = first_file(model_dir, "*.ipt", "деталь .ipt")
    drawing_path = first_file(model_dir, "*.idw", "чертёж .idw")
    changes_path = first_file(
        model_dir,
        ["*.xlsx", ".csv", "*.txt"],
        "таблица изменений .xlsx/.csv",
    )

    validate_checkpoint_meta(meta, part_path, drawing_path, changes_path)

    output_part = model_dir / meta.get("output_part_name", f"{part_path.stem}_updated.ipt")
    output_drawing = output_part.with_suffix(".idw")

    cp_part = cp_dir / meta.get("checkpoint_part_name", "checkpoint.ipt")
    cp_drawing = cp_dir / meta.get("checkpoint_drawing_name", "checkpoint.idw")

    if not cp_part.exists() or not cp_drawing.exists():
        raise FileNotFoundError(f"Файлы чекпоинта не найдены: {cp_dir}")

    shutil.copy2(cp_part, output_part)
    shutil.copy2(cp_drawing, output_drawing)

    print("Восстановлены файлы из чекпоинта:")
    print("Деталь:", output_part)
    print("Чертёж:", output_drawing)

    import inventor_rebuild as ir

    app = ir.connect_inventor(bool(cfg.get("VISIBLE_INVENTOR", True)))
    part, drawing = ir.open_part_and_drawing(app, output_part, output_drawing)

    ir.replace_drawing_reference(drawing, part_path, output_part)
    drawing.Save()
    ir.rebuild(app, part, drawing)

    dimensions = ir.drawing_dimensions(drawing)

    targets = []
    for tmeta in meta.get("targets", []):
        target = None
        idx = tmeta.get("source_index")

        if isinstance(idx, int) and 0 <= idx < len(dimensions):
            target = dict(dimensions[idx])
        else:
            for d in dimensions:
                if d.get("text") == tmeta.get("text"):
                    target = dict(d)
                    break

        if target is None:
            continue

        for key in (
            "unit",
            "target_mm",
            "target_min_mm",
            "target_max_mm",
            "has_explicit_range",
            "value_mm",
            "label",
            "view_name",
            "sheet",
            "text",
        ):
            if key in tmeta:
                target[key] = tmeta[key]

        if "source_index" in tmeta:
            target["source_index"] = tmeta["source_index"]

        targets.append(target)

    if not targets:
        raise RuntimeError("Не удалось восстановить целевые размеры из чекпоинта.")

    parameters = ir.all_part_parameters(part, dimensions)

    resume_state = {
        "banned_parameters": meta.get("banned_parameters", []),
        "fixed_parameters": meta.get("fixed_parameters", []),
        "direct_parameter_by_row": meta.get("direct_parameter_by_row", {}),
        "direct_discovered_names": meta.get("direct_discovered_names", []),
        "parameter_expressions": meta.get("parameter_expressions", {}),
    }

    run_name = "restore_" + datetime.datetime.now().strftime("%Y%m%d_%H%M%S")

    checkpoint_callback = make_checkpoint_callback(
        cfg=cfg,
        data_dir=data_dir,
        run_name=run_name,
        model_dir=model_dir,
        part_path=part_path,
        drawing_path=drawing_path,
        changes_path=changes_path,
        output_part=output_part,
        output_drawing=output_drawing,
        targets=targets,
    )

    iteration_callback = make_iteration_callback(reporter, cfg)
    solve_report = {}

    final_values, part, drawing, parameters = ir.solve(
        app,
        part,
        drawing,
        parameters,
        targets,
        eps_mm=float(cfg.get("EPS_MM", 0.1)),
        max_iter=int(cfg.get("MAX_ITER", 3)),
        tolerance_mm=float(cfg.get("RESULT_TOL_MM", 0.02)),
        max_step_mm=float(cfg.get("MAX_PARAM_STEP_MM", 0.5)),
        output_part=output_part,
        output_drawing=output_drawing,
        original_part=part_path,
        monitor_dimensions=dimensions,
        solve_report=solve_report,
        two_phase=bool(cfg.get("USE_TWO_PHASE", True)),
        max_active_params=int(cfg.get("MAX_ACTIVE_PARAMS", 60)),
        iteration_callback=iteration_callback,
        checkpoint_callback=checkpoint_callback,
        resume_state=resume_state,
    )

    finalize_solution(
        ir=ir,
        app=app,
        cfg=cfg,
        reporter=reporter,
        show_windows=show_windows,
        model_dir=model_dir,
        part_path=part_path,
        output_part=output_part,
        output_drawing=output_drawing,
        targets=targets,
        dimensions=dimensions,
        part=part,
        drawing=drawing,
        parameters=parameters,
        final_values=final_values,
        solve_report=solve_report,
        mode_name="восстановление",
    )

    if stop_ui:
        try:
            stop_ui()
        except Exception:
            pass