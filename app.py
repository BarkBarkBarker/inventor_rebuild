# app.py
# -*- coding: utf-8 -*-

from pathlib import Path
from time import perf_counter
import json
import logging
import shutil
import sys
import math
import re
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
    "USE_TWO_PHASE": True,
    "MAX_ACTIVE_PARAMS": 60,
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


def _safe_stage_name(value: str) -> str:
    s = str(value)
    s = re.sub(r"[^0-9A-Za-zА-Яа-яЁё_-]+", "_", s)
    s = re.sub(r"_+", "_", s)
    return s.strip("_") or "stage"


def save_iteration_report(
    reporter,
    name: str,
    title: str,
    targets: list,
    values,
    tolerance_mm: float,
) -> None:
    headers = [
        "№",
        "Размер",
        "Исходный",
        "Цель",
        "Текущее",
        "Ошибка",
        "Диапазон",
        "Статус",
    ]

    rows = []
    colors = []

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

        rows.append(
            [
                i + 1,
                target.get("text", ""),
                initial_value,
                f"{target_value:.6g}",
                f"{current_value:.6g}",
                f"{error:.6g}",
                f"{low:.6g} ... {high:.6g}",
                status,
            ]
        )
        colors.append(color)

    reporter.save_table(name, title, headers, rows, colors)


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

    iteration_counter = {"n": 0}

    def on_solve_iteration(stage: str, values, targets_):
        if reporter is None:
            return

        iteration_counter["n"] += 1

        safe_stage = _safe_stage_name(stage)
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
            )
        except Exception:
            logging.exception("Не удалось сохранить промежуточный отчёт: %s", stage)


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
        import pywintypes
        import pythoncom
        import win32com.client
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

    if show_windows and show_table:
        try:
            show_table(
                "Сопоставление изменений",
                table1_headers,
                table1_rows,
                table1_colors,
            )
        except Exception:
            logging.exception("Не удалось открыть окно 'Сопоставление изменений'")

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
        iteration_callback=on_solve_iteration if reporter else None,
    )

    target_values = np.asarray([float(t["target_mm"]) for t in targets], dtype=float)
    errors = final_values - target_values

    max_error = float(np.max(np.abs(errors)))
    rms_error = float(np.sqrt(np.mean(np.square(errors))))

    print("Максимальная остаточная ошибка:", max_error, "мм")
    print("Среднеквадратичная ошибка:", rms_error, "мм")

    initial_values = solve_report.get("initial_values")

    if initial_values is None:
        initial_values = np.asarray(
            [float(t.get("value_mm", t["target_mm"])) for t in targets],
            dtype=float,
        )

    direct_by_row = solve_report.get("direct_by_row", {})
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

    tol = float(cfg.get("RESULT_TOL_MM", 0.02))

    table2_headers = [
        "№",
        "Размер",
        "Исходный",
        "Цель",
        "Фактический",
        "Ошибка",
        "Параметр модели",
        "Статус",
    ]

    table2_rows = []
    table2_colors = []

    for i, target in enumerate(targets):
        final_value = float(final_values[i])
        target_value = float(target_values[i])

        if i < len(initial_values):
            initial_value = float(initial_values[i])
        else:
            initial_value = target_value

        error = abs(final_value - target_value)

        low, high = target_limits(target)
        in_range = low - tol <= final_value <= high + tol

        initial_error = abs(initial_value - target_value)
        direct = direct_by_row.get(i)

        if direct and in_range and error <= tol:
            status = "Прямой параметр"
            color = "#c6efce"
            model_name = direct["name"]
        elif in_range and error <= tol:
            status = "Достигнуто"
            color = "#c6efce"
            model_name = direct["name"] if direct else ""
        elif in_range:
            status = "В диапазоне, не в середине"
            color = "#ffeb9c"
            model_name = direct["name"] if direct else ""
        elif error < initial_error:
            status = "Улучшено, но вне диапазона"
            color = "#ffc7ce"
            model_name = direct["name"] if direct else ""
        else:
            status = "Вне диапазона"
            color = "#ffc7ce"
            model_name = ""

        table2_rows.append(
            [
                i + 1,
                target.get("text", ""),
                f"{initial_value:.6g}",
                f"{target_value:.6g}",
                f"{final_value:.6g}",
                f"{error:.6g}",
                model_name,
                status,
            ]
        )
        table2_colors.append(color)

    if reporter:
        try:
            reporter.save_table(
                "result_table",
                "Результаты изменения модели",
                table2_headers,
                table2_rows,
                table2_colors,
            )
        except Exception:
            logging.exception("Не удалось сохранить отчёт 'Результаты изменения модели'")

    if show_windows and show_table:
        try:
            show_table(
                "Результаты изменения модели",
                table2_headers,
                table2_rows,
                table2_colors,
            )
        except Exception:
            logging.exception("Не удалось открыть окно 'Результаты изменения модели'")

    all_in_range = True

    for i, target in enumerate(targets):
        low, high = target_limits(target)
        value = float(final_values[i])

        if not (low - tol <= value <= high + tol):
            all_in_range = False
            break

    if not all_in_range:
        logging.error(
            "Не все размеры попали в фактические диапазоны. "
            "Будут сохранены файлы с суффиксом _fail."
        )

        try:
            fail_part, fail_drawing = save_fail_documents(
                ir,
                part,
                drawing,
                output_part,
                output_drawing,
                part_path,
                model_dir,
            )

            print("Fail деталь:", fail_part)
            print("Fail чертёж:", fail_drawing)

        except Exception:
            logging.exception("Не удалось сохранить fail-копии модели и чертежа")

        if reporter:
            try:
                reporter.save_table(
                    "result_table_fail",
                    "Итоговый отчёт (FAIL)",
                    table2_headers,
                    table2_rows,
                    table2_colors,
                )
            except Exception:
                logging.exception("Не удалось сохранить fail-отчёт")

        raise RuntimeError(
            "Не все размеры попали в фактические диапазоны. "
            "Сохранены файлы с суффиксом _fail."
        )

    ir.apply_final_drawing_tolerances(drawing, targets, final_values)

    part.Save()
    drawing.Save()

    if reporter:
        try:
            reporter.save_table(
                "result_table_success",
                "Итоговый отчёт (SUCCESS)",
                table2_headers,
                table2_rows,
                table2_colors,
            )
        except Exception:
            logging.exception("Не удалось сохранить итоговый success-отчёт")

    print("Сохранено:", output_part)
    print("Лог:", log_path)

    if reporter:
        print("Отчёты:", reporter.dir)

