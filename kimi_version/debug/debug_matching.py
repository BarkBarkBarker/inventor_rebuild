# debug_matching.py
# -*- coding: utf-8 -*-

"""
Пакетная консольная отладка сопоставления таблиц и чертежей.

Формат работы:
1. Заводим массив имён чертежей.
2. Заводим массив соответствующих им таблиц.
3. Для каждой пары:
   - читаем таблицу;
   - читаем размеры чертежа;
   - пробуем сопоставить;
   - для строк таблицы, которые не удалось привязать, печатаем подробности;
   - печатаем все размеры чертежа с разметкой:
       [x] — размер занят сопоставлением;
       [ ] — размер остался свободным.
"""

from __future__ import annotations

from pathlib import Path
import traceback

import table_matching as tm


# ============================================================
# Настройки отладки
# ============================================================

# Папка, где лежат чертежи и таблицы.
# По умолчанию — папка, где находится этот скрипт.
FOLDER = Path(__file__).resolve().parent

# Массивы должны быть одинаковой длины.
# DRAWING_FILES[i] соответствует TABLE_FILES[i].

DRAWING_FILES = [
    "1.idw",
    "2.idw",
    "3.idw",
    "4.idw",
    "5.idw",
]

TABLE_FILES = [
    "1.xlsx",
    "2.xlsx",
    "3.xlsx",
    "4.xlsx",
    "5.xlsx",
]

# Показывать Inventor или нет.
VISIBLE = True

# Допуск сопоставления номиналов, мм.
MATCH_TOL = 0.02

# Разрешать автоматически неоднозначности.
AUTO_RESOLVE = False

# Искусственный диапазон для строк таблицы без явно заданного диапазона.
# Если не нужно, поставь 0.0.
DEFAULT_RANGE = 0.1

# Закрывать чертёж после чтения размеров.
# Для отладки это обычно удобно, чтобы не копить открытые документы.
CLOSE_DRAWINGS = True

# Выйти из Inventor после завершения всех пар.
QUIT_INVENTOR = False


# ============================================================
# Inventor helpers
# ============================================================

def get_inventor_app():
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()

    app = win32com.client.Dispatch("Inventor.Application")
    app.Visible = VISIBLE

    try:
        app.SilentOperation = True
    except Exception:
        pass

    return app


def open_drawing(app, drawing_path: Path):
    drawing = app.Documents.Open(str(drawing_path), True)

    try:
        import win32com.client
        drawing = win32com.client.CastTo(drawing, "DrawingDocument")
    except Exception:
        pass

    return drawing


def close_drawing(drawing) -> None:
    try:
        drawing.Close(False)
    except Exception:
        pass


# ============================================================
# Console helpers
# ============================================================

def flags_text(old: tm.ValueInfo, new: tm.ValueInfo) -> str:
    flags = []

    if old.is_radius:
        flags.append("R")

    if old.is_diameter:
        flags.append("Ø")

    if old.is_angle or new.is_angle:
        flags.append("°")

    if old.is_chamfer:
        flags.append("x45")

    if new.has_range:
        flags.append("range")
    elif new.range_is_artificial:
        flags.append("artif-range")

    if old.has_tolerance:
        flags.append("tol")

    if old.is_roughness:
        flags.append("roughness")

    return ",".join(flags) if flags else "-"


def format_status_counts(match_results: list[tm.MatchResult]) -> dict[str, int]:
    counts: dict[str, int] = {}

    for result in match_results:
        counts[result.status] = counts.get(result.status, 0) + 1

    return counts


def print_unmatched_table_rows(
    table_rows: list[tm.TableRow],
    match_results: list[tm.MatchResult],
) -> None:
    bad_statuses = {
        "not_found",
        "unresolved",
        "skipped_invalid",
        "not_processed",
    }

    bad_results = [
        result
        for result in match_results
        if result.status in bad_statuses
    ]

    if not bad_results:
        print("  Все строки таблицы сопоставлены.")
        return

    print(f"  Не сопоставлено строк таблицы: {len(bad_results)}")
    print()

    for result in bad_results:
        if result.table_index < 0 or result.table_index >= len(table_rows):
            print(f"  [table_index={result.table_index}] внутренняя ошибка")
            continue

        row = table_rows[result.table_index]

        print(
            f"  Excel row {row.row}: status={result.status}"
        )

        if result.message:
            print(f"    message: {result.message}")

        print(
            f"    old: text={row.raw_old!r}, nominal={row.old.nominal}, "
            f"unit={row.unit}, view={row.view_name!r}"
        )

        print(
            f"    new: text={row.raw_new!r}, nominal={row.new.nominal}, "
            f"min={row.new.min_value}, max={row.new.max_value}"
        )

        print(
            f"    flags: {flags_text(row.old, row.new)}"
        )

        if result.candidates:
            print("    candidates:")

            for cand in result.candidates[:5]:
                print(
                    f"      dim[{cand.drawing_index}] "
                    f"value={cand.value:g}, "
                    f"text={cand.text!r}, "
                    f"view={cand.view_name!r}, "
                    f"score={cand.score:.4f}"
                )

        print()


def print_drawing_dimensions(
    drawing_dims: list[tm.DrawingDimension],
    match_results: list[tm.MatchResult],
) -> None:
    matched_map: dict[int, list[tuple[int, str]]] = {}

    for result in match_results:
        if result.drawing_index is None:
            continue

        matched_map.setdefault(result.drawing_index, []).append(
            (result.excel_row, result.status)
        )

    used_count = len(matched_map)
    free_count = len(drawing_dims) - used_count

    print(
        f"  Размеры чертежа: всего={len(drawing_dims)}, "
        f"занято={used_count}, свободно={free_count}"
    )

    for dim in drawing_dims:
        if dim.index in matched_map:
            mark = "x"

            excel_rows = sorted(
                excel_row
                for excel_row, _ in matched_map[dim.index]
            )

            statuses = sorted(
                {status for _, status in matched_map[dim.index]}
            )

            rows_text = ", ".join(str(r) for r in excel_rows)
            status_text = ", ".join(statuses)

            match_text = f" -> Excel rows: {rows_text} ({status_text})"
        else:
            mark = " "
            match_text = ""

        unit_char = "°" if dim.unit == "deg" else "мм"

        tolerance_text = ""

        if dim.tolerance_lower > 1e-12 or dim.tolerance_upper > 1e-12:
            tolerance_text = (
                f", tol=+{dim.tolerance_upper:g}/-{dim.tolerance_lower:g}"
            )

        shape_flags = []

        if dim.is_radius:
            shape_flags.append("R")

        if dim.is_diameter:
            shape_flags.append("Ø")

        if dim.is_chamfer:
            shape_flags.append("x45")

        if dim.is_angle:
            shape_flags.append("°")

        if dim.quantity is not None:
            shape_flags.append(f"qty={dim.quantity}")

        flags_text_local = f" [{','.join(shape_flags)}]" if shape_flags else ""

        print(
            f"  [{mark}] #{dim.index:3d} "
            f"sheet={dim.sheet!r}, "
            f"{dim.value:g} {unit_char}, "
            f"text={dim.text!r}, "
            f"view={dim.view_name!r}"
            f"{tolerance_text}"
            f"{flags_text_local}"
            f"{match_text}"
        )


# ============================================================
# Основная обработка одной пары
# ============================================================

def debug_pair(
    app,
    drawing_file: str,
    table_file: str,
    pair_index: int,
    total_pairs: int,
) -> dict[str, int] | None:
    drawing_path = FOLDER / drawing_file
    table_path = FOLDER / table_file

    print()
    print("=" * 100)
    print(f"[{pair_index}/{total_pairs}] Чертёж: {drawing_path}")
    print(f"[{pair_index}/{total_pairs}] Таблица: {table_path}")
    print("=" * 100)

    if not drawing_path.exists():
        print("  Файл чертежа не найден.")
        return None

    if not table_path.exists():
        print("  Файл таблицы не найден.")
        return None

    # 1. Чтение таблицы.
    table_rows = tm.process_table(
        table_path,
        default_range_mm=DEFAULT_RANGE,
    )

    print(f"  Прочитано строк таблицы: {len(table_rows)}")

    if not table_rows:
        print("  В таблице нет пригодных строк.")
        return {}

    # 2. Открытие чертежа и чтение размеров.
    drawing = open_drawing(app, drawing_path)

    try:
        drawing_dims = tm.process_drawing(drawing)
    finally:
        if CLOSE_DRAWINGS:
            close_drawing(drawing)

    print(f"  Прочитано размеров чертежа: {len(drawing_dims)}")

    if not drawing_dims:
        print("  В чертеже не найдено размеров.")
        return {}

    # 3. Сопоставление.
    match_results = tm.match_table_and_drawing(
        table_rows,
        drawing_dims,
        tol_mm=MATCH_TOL,
        auto_resolve_ambiguous=AUTO_RESOLVE,
    )

    counts = format_status_counts(match_results)

    print("  Статусы сопоставления:")

    if counts:
        for status, count in sorted(counts.items()):
            print(f"    {status}: {count}")
    else:
        print("    нет результатов")

    print()
    print("  Не сопоставленные строки таблицы:")
    print_unmatched_table_rows(table_rows, match_results)

    print()
    print("  Считанные размеры чертежа:")
    print_drawing_dimensions(drawing_dims, match_results)

    return counts


# ============================================================
# main
# ============================================================

def main() -> int:
    if len(DRAWING_FILES) != len(TABLE_FILES):
        print(
            "Внимание: DRAWING_FILES и TABLE_FILES имеют разную длину. "
            "Лишние файлы будут пропущены."
        )

    pairs = list(zip(DRAWING_FILES, TABLE_FILES))

    if not pairs:
        print("Массивы DRAWING_FILES и TABLE_FILES пусты.")
        return 0

    app = get_inventor_app()

    summary: list[tuple[str, str, dict[str, int] | None]] = []

    for index, (drawing_file, table_file) in enumerate(pairs, start=1):
        try:
            counts = debug_pair(
                app,
                drawing_file,
                table_file,
                index,
                len(pairs),
            )
        except Exception:
            traceback.print_exc()
            counts = None

        summary.append((drawing_file, table_file, counts))

    print()
    print("=" * 100)
    print("ИТОГ ПО ВСЕМ ПАРАМ")
    print("=" * 100)

    for index, (drawing_file, table_file, counts) in enumerate(summary, start=1):
        if counts is None:
            print(f"{index}. {drawing_file} / {table_file}: ошибка или файлы не найдены")
            continue

        if not counts:
            print(f"{index}. {drawing_file} / {table_file}: нет результатов")
            continue

        status_parts = []

        for status, count in sorted(counts.items()):
            status_parts.append(f"{status}={count}")

        print(
            f"{index}. {drawing_file} / {table_file}: "
            + ", ".join(status_parts)
        )

    if QUIT_INVENTOR:
        try:
            app.Quit()
        except Exception:
            pass

    return 0


if __name__ == "__main__":
    raise SystemExit(main())