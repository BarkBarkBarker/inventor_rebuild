from pathlib import Path
import logging
import shutil
import sys

import numpy as np

ROOT = Path.cwd()
MODEL_DIR = ROOT / 'Модели'
PART_PATH = next(p for p in sorted(MODEL_DIR.glob('*.ipt')) if not p.name.startswith('~$'))
DRAWING_PATH = next(p for p in sorted(MODEL_DIR.glob('*.idw')) if not p.name.startswith('~$'))
CHANGES_PATH = next(p for p in sorted(MODEL_DIR.glob('*.xlsx')) if not p.name.startswith('~$'))
OUTPUT_PART = MODEL_DIR / f'{PART_PATH.stem}_updated.ipt'
OUTPUT_DRAWING = OUTPUT_PART.with_suffix('.idw')

# Рабочие настройки ноутбука
APPLY_CHANGES = True
VISIBLE_INVENTOR = True
HYPERPARAM_TEST = False
AUTO_RESOLVE_AMBIGUOUS = True
SHEET_NAME = None  # например: 'гнездо «1»'
USE_TWO_PHASE = True     # True = быстрый двухфазный, False = классический
MAX_ACTIVE_PARAMS = 60   # Максимум параметров для возмущения за итерацию
MATCH_TOL_MM = 0.02
RESULT_TOL_MM = 0.02
EPS_MM = 0.1
MAX_ITER = 3
MAX_PARAM_STEP_MM = 0.5
SHOW_TABLE_WINDOWS = True
SAVE_REPORTS = True
SAVE_REPORT_IMAGES = False

logging.basicConfig(level=logging.INFO, format='%(asctime)s [%(levelname)s] %(message)s')
print('Деталь:', PART_PATH)
print('Чертёж:', DRAWING_PATH)
print('Таблица:', CHANGES_PATH)
print('Результат:', OUTPUT_PART)

# Модуль содержит только переиспользуемые функции; последовательность действий остаётся в ноутбуке.
# reload нужен, чтобы после правок COM-кода ноутбук не использовал старую версию из кэша.
import importlib
import inventor_rebuild
importlib.reload(inventor_rebuild)
from inventor_rebuild import (
    connect_inventor, open_part_and_drawing, replace_drawing_reference,
    all_part_parameters, drawing_dimensions, load_changes, match_changes,
    rebuild, solve, measure, apply_final_drawing_tolerances
)

print('Python ядра:', sys.executable)
try:
    import pywintypes, pythoncom, win32com.client
except ModuleNotFoundError as exc:
    raise RuntimeError(
        f'В ядре Jupyter отсутствует {exc.name}. Выберите ядро Python 3.10, '
        'где установлен pywin32, либо выполните в терминале: '
        f'{sys.executable} -m pip install pywin32'
    ) from exc

# Передаём EPS_MM как default_range_mm для значений без диапазона
changes = load_changes(CHANGES_PATH, SHEET_NAME, default_range_mm=EPS_MM)
print(f'Прочитано изменений: {len(changes)}')
for item in changes:
    unit = '°' if item.unit == 'deg' else 'мм'
    print(f'  строка {item.row}: {item.old_mm:g} -> {item.new_mm:g} {unit}')


shutil.copy2(PART_PATH, OUTPUT_PART)
shutil.copy2(DRAWING_PATH, OUTPUT_DRAWING)
print('Копии подготовлены')

if not APPLY_CHANGES:
    print('DRY RUN: Inventor не запускается, исходная модель не изменяется.')


from time import perf_counter

def progress(step, message):
    elapsed = perf_counter() - progress.started
    print(f'[{elapsed:8.1f} с] [{step}] {message}', flush=True)

progress.started = perf_counter()

if APPLY_CHANGES:
    progress('1/7', 'Подключение к Inventor...')
    app = connect_inventor(VISIBLE_INVENTOR)
    progress('1/7', 'Inventor подключен')

    progress('2/7', 'Открытие копии детали и чертежа...')
    part, drawing = open_part_and_drawing(app, OUTPUT_PART, OUTPUT_DRAWING)
    progress('2/7', 'Файлы Inventor открыты')

    progress('3/7', 'Переназначение ссылки чертежа на копию детали...')
    reference_info = replace_drawing_reference(drawing, PART_PATH, OUTPUT_PART)
    drawing.Save()
    progress('3/7', 'Ссылка переназначена')

    progress('4/7', 'Первое обновление модели и чертежа...')
    rebuild(app, part, drawing)
    progress('4/7', 'Первое обновление завершено')

    progress('5/7', 'Чтение размеров чертежа...')
    dimensions = drawing_dimensions(drawing)
    progress('5/7', f'Размеры прочитаны: {len(dimensions)}')
    print('Прочитанные обозначения размеров:')
    for i, dim in enumerate(dimensions):
        view = dim.get('view_name', '')
        unit_char = '°' if dim.get('unit') == 'deg' else 'мм'
        print(f"  [{i}] value={dim['value_mm']:g} {unit_char}, "
            f"text={dim['text']!r}, view={view!r}, "
            f"tolerance={dim.get('tolerance_mm')}")

    # Отладка повторяющихся номиналов: смотрим Tolerance у размеров 3,5 мм.
    from pprint import pprint
    from inventor_rebuild_old import inspect_dimension
    duplicate_dims = [d for d in dimensions if abs(d['value_mm'] - 3.5) <= MATCH_TOL_MM]
    print(f'Отладка: найдено размеров 3,5 мм: {len(duplicate_dims)}')
    for i, item in enumerate(duplicate_dims, 1):
        print(f'--- размер 3,5 №{i} ---')
        pprint(inspect_dimension(item['dim']))

    progress('6/7', 'Сопоставление номиналов с картой замеров...')
    matches, match_statuses = match_changes(
    dimensions, changes, MATCH_TOL_MM,
    auto_resolve_ambiguous=AUTO_RESOLVE_AMBIGUOUS,
    )
    progress('6/7', f'Сопоставление завершено: {len(matches)}')
    from html import escape
    from IPython.display import HTML, display
    
    STATUS_COLORS = {
        "exact_view":     ("#c6efce", "#000000"),
        "fallback_sheet": ("#e2efda", "#000000"),
        "ambiguous":      ("#ffeb9c", "#000000"),
        "unresolved":     ("#ffc7ce", "#000000"),
        "not_found":      ("#000000", "#ffffff"),
    }
    STATUS_LABELS = {
        "exact_view":     "Найдено в виде",
        "fallback_sheet": "Найдено (базовый вид)",
        "ambiguous":      "Неоднозначность разрешена",
        "unresolved":     "Неоднозначность не разрешена",
        "not_found":      "Не найдено на чертеже",
    }
    
    html_rows = []
    for change in changes:
        status = match_statuses.get(change.row, "not_found")
        bg_color, text_color = STATUS_COLORS.get(status, ("#ffffff", "#000000"))
        label = STATUS_LABELS.get(status, "?")

        matched_dim_text = ""
        for m in matches:
            if m["change"].row == change.row:
                d = dimensions[m["dimension_index"]]
                matched_dim_text = f"{d['value_mm']:g} [{d.get('view_name', '')}]"
                break

        html_rows.append(
            f"<tr style='background:{bg_color}; color:{text_color}'>"
            f"<td>{change.row}</td>"
            f"<td>{escape(change.view_name)}</td>"
            f"<td>{escape(change.old_text)}</td>"
            f"<td>{escape(change.new_text)}</td>"
            f"<td>{matched_dim_text}</td>"
            f"<td>{label}</td>"
            f"</tr>"
        )
    
    display(HTML(
        "<table style='border-collapse:collapse; font-size:12px'>"
        "<tr><th>Строка</th><th>Вид</th><th>Размер по чертежу</th>"
        "<th>Факт. размер</th><th>Найдено на чертеже</th><th>Статус</th></tr>"
        + "".join(html_rows) + "</table>"
    ))
    
    progress('7/7', 'Чтение параметров модели...')
    parameters = all_part_parameters(part, dimensions)
    print('Параметры в порядке приоритета:')
    for parameter in parameters:
        parameter_value = parameter['value_cm'] * (180 / np.pi if parameter.get('unit') == 'deg' else 10)
        parameter_unit = '°' if parameter.get('unit') == 'deg' else 'мм'
        print(f"  {parameter['name']}: {parameter_value:g} {parameter_unit}, "
              f"расстояние до ближайшего размера: {parameter.get('priority_distance_mm', float('nan')):g} мм")
    progress('7/7', f'Параметры прочитаны: {len(parameters)}')

    print(f'Размеров чертежа: {len(dimensions)}')
    print(f'Сопоставлено изменений: {len(matches)}')
    print(f'Параметров модели: {len(parameters)}')
    for match in matches:
        dim = dimensions[match['dimension_index']]
        change = match['change']
        print(f"  {dim['sheet']}: {dim['value_mm']:g} -> {change.new_mm:g} мм")
else:
    print('Диагностика Inventor пропущена: APPLY_CHANGES=False')



if APPLY_CHANGES:
    targets = []
    for m in matches:
        target = dict(dimensions[m['dimension_index']])
        target['source_index'] = m['dimension_index']
        target['target_mm'] = m['change'].new_mm
        target['unit'] = m['change'].unit
        target['target_min_mm'] = m['change'].new_min_mm
        target['target_max_mm'] = m['change'].new_max_mm
        target['has_explicit_range'] = m['change'].has_explicit_range
        targets.append(target)
    solve_report = {}
    final_values, part, drawing, parameters = solve(
        app, part, drawing, parameters, targets,
        eps_mm=EPS_MM, max_iter=MAX_ITER,
        tolerance_mm=RESULT_TOL_MM, max_step_mm=MAX_PARAM_STEP_MM,
        output_part=OUTPUT_PART, output_drawing=OUTPUT_DRAWING,
        original_part=PART_PATH, monitor_dimensions=dimensions,
        solve_report=solve_report,
        two_phase=USE_TWO_PHASE,          # НОВЫЙ ФЛАЖОК
        max_active_params=MAX_ACTIVE_PARAMS,  # НОВЫЙ ПАРАМЕТР
    )
    target_values = np.asarray([t['target_mm'] for t in targets])
    errors = final_values - target_values
    max_error = float(np.max(np.abs(errors)))
    rms_error = float(np.sqrt(np.mean(np.square(errors))))
    print('Максимальная остаточная ошибка:', max_error, 'мм')
    print('Среднеквадратичная ошибка:', rms_error, 'мм')

    from html import escape
    from IPython.display import HTML, display
    initial_values = solve_report.get('initial_values', np.asarray([t['value_mm'] for t in targets]))
    direct_by_row = solve_report.get('direct_by_row', {})
    fixed_parameters = solve_report.get('fixed_parameters', [])
    banned_parameters = solve_report.get('banned_parameters', [])
    if fixed_parameters:
        print('Параметры без влияния на размеры (восстановлены исходными):', ', '.join(fixed_parameters))
    if banned_parameters:
        print('Нестабильные параметры (исключены из варьирования):', ', '.join(banned_parameters))
    html_rows = []
    for i, target in enumerate(targets):
        final_value = float(final_values[i])
        target_value = float(target_values[i])
        initial_value = float(initial_values[i])
        error = abs(final_value - target_value)
        target_min = float(target.get('target_min_mm', target_value))
        target_max = float(target.get('target_max_mm', target_value))
        in_range = target_min - RESULT_TOL_MM <= final_value <= target_max + RESULT_TOL_MM
        initial_error = abs(initial_value - target_value)
        direct = direct_by_row.get(i)
        if direct and in_range and error <= RESULT_TOL_MM:
            status, color = 'Прямой параметр', '#c6efce'
            model_name = direct['name']
        elif in_range and error <= RESULT_TOL_MM:
            status, color = 'Достигнуто', '#c6efce'
            model_name = direct['name'] if direct else ''
        elif in_range:
            status, color = 'В диапазоне, не в середине', '#ffeb9c'
            model_name = direct['name'] if direct else ''
        elif error < initial_error:
            status, color = 'Улучшено, но вне диапазона', '#ffc7ce'
            model_name = direct['name'] if direct else ''
        else:
            status, color = 'Вне диапазона', '#ffc7ce'
            model_name = ''
        html_rows.append(
            f"<tr style='background:{color}'><td>{i + 1}</td>"
            f"<td>{escape(str(target.get('text', '')))}</td>"
            f"<td>{initial_value:.6g}</td><td>{target_value:.6g}</td>"
            f"<td>{final_value:.6g}</td><td>{error:.6g}</td>"
            f"<td>{escape(model_name)}</td><td>{status}</td></tr>"
        )
    display(HTML(
        "<table style='border-collapse:collapse'>"
        "<tr><th>№</th><th>Размер</th><th>Исходный</th><th>Цель</th>"
        "<th>Фактический</th><th>Ошибка</th><th>Параметр модели</th><th>Статус</th></tr>"
        + ''.join(html_rows) + "</table>"
    ))
    all_in_range = all(
        target.get('target_min_mm', target['target_mm']) - RESULT_TOL_MM <= final_values[i] <=
        target.get('target_max_mm', target['target_mm']) + RESULT_TOL_MM
        for i, target in enumerate(targets)
    )
    if not all_in_range:
        raise RuntimeError('Не все размеры попали в фактические диапазоны; файлы не сохраняются.')
    apply_final_drawing_tolerances(drawing, targets, final_values)
    part.Save()
    drawing.Save()
    print('Сохранено:', OUTPUT_PART)
else:
    print('Изменение модели пропущено: установите APPLY_CHANGES=True после проверки диагностики.')

