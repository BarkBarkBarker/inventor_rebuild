import json


cells = []


def add_md(source):
    cells.append({
        'cell_type': 'markdown',
        'metadata': {},
        'source': source
    })


def add_code(source):
    cells.append({
        'cell_type': 'code',
        'execution_count': None,
        'metadata': {},
        'outputs': [],
        'source': source
    })


add_md('''# Inventor Auto Dimension Update — первая итерация

Notebook для проверки автоматической корректировки модели Inventor по таблице изменений размеров.

## Порядок работы

1. Заполните `CONFIG` в следующем блоке.
2. Выполните блок импорта и логирования.
3. Выполните блок загрузки документов.
4. Выполните блок тестов.
5. Выполните рабочий прогон.

По умолчанию рабочий прогон работает в режиме `APPLY_CHANGES = False`, то есть только анализирует задачу, но не применяет финальные изменения.

Для реальной модификации модели установите:

```python
'APPLY_CHANGES': True
'SAVE_RESULT': True
```

Важно: работайте только на копии модели.
''')


add_code('''CONFIG = {
    'IAM_PATH': 'C:/work/assembly.iam',
    'IDW_PATH': 'C:/work/drawing.idw',
    'CHANGES_CSV': 'C:/work/changes.csv',

    'LOG_FILE': 'inventor_auto_log.txt',
    'BACKUP_JSON': 'parameter_backup.json',
    'REPORT_CSV': 'dimension_report.csv',

    # Шаг возмущения параметра при построении матрицы чувствительности, мм
    'EPS_MM': 0.1,

    # Допуск совпадения old значения из CSV с текущим значением на чертеже, мм
    'TOL_MATCH_MM': 0.02,

    # Допуск достижения целевых размеров, мм
    'TOL_RESULT_MM': 0.02,

    # Регуляризация решения. Чем больше, тем меньше меняются параметры.
    'REGULARIZATION': 1e-3,

    # Максимальное число итераций уточнения
    'MAX_ITER': 5,

    # Коэффициент применения рассчитанного шага
    'SCALE': 1.0,

    # Ограничение изменения одного параметра за итерацию, мм
    'MAX_PARAM_STEP_MM': 1.0,

    # Включать ли неизменяемые размеры как ограничения
    'INCLUDE_UNCHANGED_DIMS': True,

    # Максимальное число неизменяемых размеров, используемых как ограничения
    'MAX_UNCHANGED_DIMS': 80,

    # Вес измененных размеров в целевой функции
    'CHANGED_WEIGHT': 10.0,

    # Вес неизмененных размеров в целевой функции
    'UNCHANGED_WEIGHT': 1.0,

    # Разрешать ли неоднозначное совпадение old-размера с несколькими размерами чертежа
    'ALLOW_AMBIGUOUS_DIM_MATCH': False,

    # Если False — только анализ, без финального изменения модели
    'APPLY_CHANGES': False,

    # Если True — сохранить измененные документы Inventor
    'SAVE_RESULT': False,

    # Если True — вернуть исходное состояние параметров при неудаче
    'RESTORE_IF_FAILED': True,

    # Показывать ли окно Inventor
    'VISIBLE_INVENTOR': True
}

STATE = {}
''')


add_code('''import sys
import os
import re
import csv
import json
import math
import datetime
import logging
import traceback
from pathlib import Path

try:
    import pythoncom
    import win32com.client
except Exception as ex:
    print('pywin32 is required:', ex)

try:
    import numpy as np
except Exception as ex:
    print('numpy is required:', ex)
    raise

if 'STATE' not in globals():
    STATE = {}


def setup_logger(log_file):
    logger = logging.getLogger('inventor_auto')
    logger.setLevel(logging.INFO)

    if not logger.handlers:
        fmt = logging.Formatter('%(asctime)s [%(levelname)s] %(message)s')

        fh = logging.FileHandler(log_file, mode='a', encoding='utf-8')
        fh.setFormatter(fmt)

        ch = logging.StreamHandler()
        ch.setFormatter(fmt)

        logger.addHandler(fh)
        logger.addHandler(ch)

    return logger


log = setup_logger(CONFIG['LOG_FILE'])
log.info('Notebook started')
''')


add_code('''def safe_str(value, default=''):
    try:
        return str(value)
    except Exception:
        return default


def parse_text_mm(text):
    if text is None:
        return None

    s = safe_str(text).strip()
    if not s:
        return None

    s = re.sub(r'(mm|мм|MM|ММ)', '', s)

    m = re.search(r'[-+]?(?:[0-9]+(?:[.,][0-9]+)?|[.,][0-9]+)', s)
    if not m:
        return None

    num = m.group(0).replace(',', '.')
    if num in ('', '+', '-'):
        return None

    try:
        return float(num)
    except Exception:
        return None


def iter_collection(coll):
    if coll is None:
        return

    try:
        for item in coll:
            yield item
        return
    except TypeError:
        pass
    except Exception:
        pass

    try:
        count = int(coll.Count)
        for i in range(1, count + 1):
            yield coll.Item(i)
        return
    except Exception:
        pass

    try:
        count = len(coll)
        for i in range(count):
            yield coll.Item(i)
    except Exception:
        return


def safe_get(obj, name, default=None):
    try:
        return getattr(obj, name)
    except Exception:
        return default
''')


add_code('''def connect_inventor():
    pythoncom.CoInitialize()
    app = win32com.client.Dispatch('Inventor.Application')

    try:
        app.Visible = CONFIG['VISIBLE_INVENTOR']
    except Exception:
        log.exception('Could not set Inventor Visible')

    try:
        app.SilentOperation = True
    except Exception:
        log.warning('Could not set SilentOperation')

    return app


def open_documents(app):
    log.info('Opening IAM: %s', CONFIG['IAM_PATH'])
    asm_doc = app.Documents.Open(CONFIG['IAM_PATH'])

    log.info('Opening IDW: %s', CONFIG['IDW_PATH'])
    draw_doc = app.Documents.Open(CONFIG['IDW_PATH'])

    return asm_doc, draw_doc


def iter_all_documents(root_doc):
    seen = set()

    def recursive(doc):
        try:
            refs = doc.ReferencedDocuments
        except Exception:
            return

        for ref in iter_collection(refs):
            try:
                name = ref.FullDocumentName
            except Exception:
                name = str(id(ref))

            if name not in seen:
                seen.add(name)
                yield ref
                yield from recursive(ref)

    yield root_doc
    yield from recursive(root_doc)


def iter_parameters(doc):
    try:
        comp_def = doc.ComponentDefinition
        params = comp_def.Parameters
    except Exception:
        return

    for coll_name in ['UserParameters', 'ModelParameters']:
        try:
            coll = getattr(params, coll_name)
        except Exception:
            continue

        for p in iter_collection(coll):
            yield doc, p, coll_name
''')


add_code('''def is_candidate_parameter(p):
    try:
        if hasattr(p, 'IsModifiable') and not p.IsModifiable:
            return False
    except Exception:
        pass

    try:
        expr = safe_str(p.Expression)
    except Exception:
        expr = ''

    if not expr.strip():
        return False

    if chr(34) in expr or chr(39) in expr:
        return False

    low = expr.lower()

    if 'true' in low or 'false' in low:
        return False

    if 'deg' in low or 'rad' in low or '°' in expr:
        return False

    try:
        val = float(p.Value)
    except Exception:
        return False

    if math.isnan(val) or math.isinf(val):
        return False

    return True


def get_param_mm(p):
    # Для длины внутренняя единица Inventor обычно сантиметр.
    # Поэтому значение умножается на 10.
    return float(p.Value) * 10.0


def set_param_mm(p, value_mm):
    p.Expression = f'{value_mm:.6f} mm'


def rebuild(app, asm_doc, draw_doc):
    docs = []

    try:
        docs = list(iter_all_documents(asm_doc))
    except Exception:
        docs = [asm_doc]

    for doc in docs:
        try:
            doc.Update2(True)
        except Exception:
            try:
                doc.Update()
            except Exception:
                pass

    try:
        asm_doc.Update2(True)
    except Exception:
        try:
            asm_doc.Update()
        except Exception:
            pass

    if draw_doc is not None:
        try:
            draw_doc.Update2(True)
        except Exception:
            try:
                draw_doc.Update()
            except Exception:
                pass

    try:
        app.CommandManager.ControlDefinitions.Item('AppUpdateAllCmd').Execute()
    except Exception:
        pass
''')


add_code('''def iter_drawing_dimensions(draw_doc):
    for sheet in iter_collection(draw_doc.Sheets):
        yielded = False

        for attr in ['DrawingDimensions', 'GeneralDimensions']:
            try:
                dims = getattr(sheet, attr)
            except Exception:
                continue

            for dim in iter_collection(dims):
                yielded = True
                yield sheet, dim

        if yielded:
            continue

        try:
            views = sheet.DrawingViews
        except Exception:
            continue

        for view in iter_collection(views):
            for attr in ['DrawingDimensions', 'GeneralDimensions']:
                try:
                    dims = getattr(view, attr)
                except Exception:
                    continue

                for dim in iter_collection(dims):
                    yield sheet, dim


def get_dim_value_mm(dim):
    raw = None

    try:
        raw = float(dim.Value)
    except Exception:
        raw = None

    text_value = None

    try:
        text_value = parse_text_mm(safe_get(dim, 'DisplayValue', ''))
    except Exception:
        text_value = None

    if raw is None:
        return text_value

    value_from_cm = raw * 10.0

    if text_value is None:
        return value_from_cm

    tol = max(0.01, abs(text_value) * 0.01)

    if abs(text_value - value_from_cm) <= tol:
        return value_from_cm

    if abs(text_value - raw) <= tol:
        return raw

    return text_value


def collect_parameters(asm_doc):
    result = []
    seen = set()

    for doc in iter_all_documents(asm_doc):
        try:
            doc_name = doc.FullDocumentName
        except Exception:
            doc_name = 'Unknown'

        for doc2, p, coll_name in iter_parameters(doc):
            try:
                if not is_candidate_parameter(p):
                    continue

                name = safe_str(p.Name, 'Unnamed')
                key = (doc_name, name)

                if key in seen:
                    continue

                seen.add(key)

                result.append({
                    'doc': doc2,
                    'param': p,
                    'name': name,
                    'collection': coll_name,
                    'file': doc_name,
                    'original_expr': safe_str(p.Expression),
                    'original_mm': get_param_mm(p)
                })
            except Exception:
                log.exception('Failed collecting parameter')

    return result


def collect_dimensions(draw_doc):
    result = []

    for sheet, dim in iter_drawing_dimensions(draw_doc):
        try:
            text = safe_str(safe_get(dim, 'DisplayValue', ''))
            low_text = text.lower()

            # Первый проход: угловые размеры пропускаем.
            if '°' in text or 'deg' in low_text or 'rad' in low_text:
                continue

            value = get_dim_value_mm(dim)
            if value is None:
                continue

            sheet_name = safe_str(safe_get(sheet, 'Name', 'Sheet'), 'Sheet')

            result.append({
                'sheet': sheet_name,
                'dim': dim,
                'value': float(value),
                'text': text
            })
        except Exception:
            log.exception('Failed collecting dimension')

    return result
''')


add_code('''def parse_changes(path):
    changes = []

    with open(path, 'r', encoding='utf-8-sig', newline='') as f:
        sample = f.read(8192)
        f.seek(0)

        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=',;')
        except Exception:
            dialect = csv.excel

        reader = csv.DictReader(f, dialect=dialect)

        if not reader.fieldnames:
            return changes

        fields = {}
        for field in reader.fieldnames:
            fields[field.strip().lower()] = field

        old_key = fields.get('old') or fields.get('было') or fields.get('old_value')
        new_key = fields.get('new') or fields.get('стало') or fields.get('new_value')

        if not old_key or not new_key:
            raise ValueError('CSV must contain old,new columns or было,стало')

        for row in reader:
            old = parse_text_mm(row.get(old_key))
            new = parse_text_mm(row.get(new_key))

            if old is None or new is None:
                continue

            changes.append({'old': float(old), 'new': float(new)})

    return changes


def match_changes(dim_records, changes):
    matched = []
    missing = []
    ambiguous = []
    used_dim_indices = set()

    tol = CONFIG['TOL_MATCH_MM']

    for ci, change in enumerate(changes):
        candidates = []

        for di, rec in enumerate(dim_records):
            if di in used_dim_indices:
                continue

            if abs(rec['value'] - change['old']) <= tol:
                candidates.append(di)

        if not candidates:
            missing.append(ci)
            continue

        if len(candidates) > 1:
            ambiguous.append({
                'change_index': ci,
                'candidates': candidates,
                'old': change['old']
            })

            if not CONFIG['ALLOW_AMBIGUOUS_DIM_MATCH']:
                continue

        chosen = candidates[0]

        matched.append({
            'change_index': ci,
            'dim_index': chosen,
            'old': change['old'],
            'new': change['new'],
            'current': dim_records[chosen]['value']
        })

        used_dim_indices.add(chosen)

    return {
        'matched': matched,
        'missing': missing,
        'ambiguous': ambiguous,
        'used_dim_indices': used_dim_indices
    }


def select_targets(dim_records, match_result):
    selected = []
    target_values = []
    weights = []
    changed_flags = []
    matched_dim_indices = set()

    for m in match_result['matched']:
        selected.append(m['dim_index'])
        target_values.append(m['new'])
        weights.append(CONFIG['CHANGED_WEIGHT'])
        changed_flags.append(True)
        matched_dim_indices.add(m['dim_index'])

    if CONFIG['INCLUDE_UNCHANGED_DIMS']:
        added = 0

        for i, rec in enumerate(dim_records):
            if i in matched_dim_indices:
                continue

            if added >= CONFIG['MAX_UNCHANGED_DIMS']:
                break

            selected.append(i)
            target_values.append(rec['value'])
            weights.append(CONFIG['UNCHANGED_WEIGHT'])
            changed_flags.append(False)
            added += 1

    target_dims = [dim_records[i]['dim'] for i in selected]
    current_values = [dim_records[i]['value'] for i in selected]

    return {
        'indices': selected,
        'dims': target_dims,
        'target_values': np.array(target_values, dtype=float),
        'weights': np.array(weights, dtype=float),
        'changed_flags': changed_flags,
        'current_values': np.array(current_values, dtype=float)
    }
''')


add_code('''def measure_dimension_values(dim_objects):
    values = []

    for dim in dim_objects:
        try:
            v = get_dim_value_mm(dim)
        except Exception:
            v = None

        values.append(np.nan if v is None else float(v))

    return np.array(values, dtype=float)


def build_jacobian(app, asm_doc, draw_doc, param_records, dim_objects, eps_mm):
    base = measure_dimension_values(dim_objects)

    if np.isnan(base).any():
        raise ValueError('Base dimension vector contains NaN values')

    J = np.zeros((len(dim_objects), len(param_records)), dtype=float)
    bad_params = []

    for j, pr in enumerate(param_records):
        p = pr['param']
        old_expr = pr['original_expr']

        try:
            current = get_param_mm(p)
            set_param_mm(p, current + eps_mm)

            rebuild(app, asm_doc, draw_doc)

            plus = measure_dimension_values(dim_objects)

            if np.isnan(plus).any():
                bad_params.append(pr['name'])
            else:
                J[:, j] = (plus - base) / eps_mm

        except Exception as ex:
            bad_params.append(pr['name'])
            log.warning('Perturbation failed for %s: %s', pr.get('name'), ex)

        finally:
            try:
                p.Expression = old_expr
                rebuild(app, asm_doc, draw_doc)
            except Exception as ex:
                log.error('Restore failed for %s: %s', pr.get('name'), ex)

    J[np.abs(J) < 1e-7] = 0.0

    return base, J, bad_params


def solve_delta(J, residual, weights, reg):
    n = J.shape[1]

    if n == 0:
        return np.array([])

    WJ = J * weights[:, None]
    Wr = residual * weights

    A = np.vstack([WJ, math.sqrt(reg) * np.eye(n)])
    b = np.hstack([Wr, np.zeros(n)])

    delta, _, _, _ = np.linalg.lstsq(A, b, rcond=None)

    return np.nan_to_num(delta)


def backup_parameter_state(param_records):
    state = []

    for pr in param_records:
        try:
            expr = safe_str(pr['param'].Expression)
        except Exception:
            expr = pr.get('original_expr', '')

        state.append({
            'name': pr.get('name'),
            'file': pr.get('file'),
            'expression': expr,
            'param': pr['param']
        })

    return state


def restore_parameter_state(state, app=None, asm_doc=None, draw_doc=None):
    for item in reversed(state):
        try:
            item['param'].Expression = item['expression']
        except Exception as ex:
            log.error('Restore item failed %s: %s', item.get('name'), ex)

    if app is not None and asm_doc is not None:
        try:
            rebuild(app, asm_doc, draw_doc)
        except Exception:
            log.exception('Rebuild after restore failed')


def apply_delta(param_records, delta_p, scale=1.0, max_step_mm=1.0):
    restore_list = []

    for pr, dp in zip(param_records, delta_p):
        if dp is None or abs(float(dp)) < 1e-7:
            continue

        step = float(np.clip(float(dp) * scale, -max_step_mm, max_step_mm))

        if abs(step) < 1e-7:
            continue

        p = pr['param']

        try:
            old_expr = safe_str(p.Expression)
            current = get_param_mm(p)
            set_param_mm(p, current + step)

            restore_list.append((p, old_expr))
        except Exception as ex:
            log.error('Apply delta failed for %s: %s', pr.get('name'), ex)

    return restore_list


def restore_rollback(restore_list, app=None, asm_doc=None, draw_doc=None):
    for p, old_expr in reversed(restore_list):
        try:
            p.Expression = old_expr
        except Exception as ex:
            log.error('Rollback failed: %s', ex)

    if app is not None and asm_doc is not None:
        try:
            rebuild(app, asm_doc, draw_doc)
        except Exception:
            log.exception('Rebuild after rollback failed')


def save_all_docs(app, asm_doc):
    for doc in iter_all_documents(asm_doc):
        try:
            doc.Save()
            log.info('Saved document %s', safe_get(doc, 'FullDocumentName', 'Unknown'))
        except Exception as ex:
            log.error('Save failed for %s: %s', safe_get(doc, 'FullDocumentName', 'Unknown'), ex)
''')


add_md('''## Считывание файлов

Этот блок:

- подключается к Inventor;
- открывает `.iam` и `.idw`;
- собирает список referenced документов;
- собирает параметры из `.iam` и `.ipt`;
- собирает размеры из `.idw`;
- читает CSV с изменениями.
''')


add_code('''log.info('=== LOAD DOCUMENTS AND DATA ===')

try:
    app = connect_inventor()
    STATE['app'] = app

    asm_doc, draw_doc = open_documents(app)
    STATE['asm_doc'] = asm_doc
    STATE['idw_doc'] = draw_doc

    STATE['documents'] = list(iter_all_documents(asm_doc))
    STATE['parameters'] = collect_parameters(asm_doc)
    STATE['dimensions'] = collect_dimensions(draw_doc)
    STATE['changes'] = parse_changes(CONFIG['CHANGES_CSV'])

    log.info('Documents: %s', len(STATE['documents']))
    log.info('Candidate parameters: %s', len(STATE['parameters']))
    log.info('Readable drawing dimensions: %s', len(STATE['dimensions']))
    log.info('Changes in CSV: %s', len(STATE['changes']))

except Exception:
    log.exception('Load documents failed')
''')


add_md('''## Тесты

Этот блок не применяет финальные изменения.

Он проверяет:

- наличие файлов;
- наличие подключений;
- наличие параметров;
- наличие размеров;
- наличие изменений;
- сопоставление old-размеров из CSV с размерами на чертеже.
''')


add_code('''log.info('=== TESTS ===')

test_results = []


def add_test(name, ok, details=''):
    test_results.append({
        'name': name,
        'ok': bool(ok),
        'details': details
    })

    log.info('TEST %s: %s %s', name, 'OK' if ok else 'FAIL', details)


add_test('numpy available', 'np' in globals())
add_test('pywin32 available', 'win32com' in globals() and 'pythoncom' in globals())

add_test('IAM path exists', Path(CONFIG['IAM_PATH']).exists(), CONFIG['IAM_PATH'])
add_test('IDW path exists', Path(CONFIG['IDW_PATH']).exists(), CONFIG['IDW_PATH'])
add_test('Changes CSV exists', Path(CONFIG['CHANGES_CSV']).exists(), CONFIG['CHANGES_CSV'])

add_test('STATE has app', 'app' in STATE)
add_test('STATE has asm_doc', 'asm_doc' in STATE)
add_test('STATE has idw_doc', 'idw_doc' in STATE)
add_test('STATE has documents', 'documents' in STATE)

add_test(
    'Parameters found',
    len(STATE.get('parameters', [])) > 0,
    'count=' + str(len(STATE.get('parameters', [])))
)

add_test(
    'Dimensions found',
    len(STATE.get('dimensions', [])) > 0,
    'count=' + str(len(STATE.get('dimensions', [])))
)

add_test(
    'Changes found',
    len(STATE.get('changes', [])) > 0,
    'count=' + str(len(STATE.get('changes', [])))
)

log.info('First dimensions:')
for rec in STATE.get('dimensions', [])[:20]:
    log.info('DIM sheet=%s value=%s text=%s', rec.get('sheet'), rec.get('value'), rec.get('text'))

log.info('First parameters:')
for pr in STATE.get('parameters', [])[:20]:
    log.info('PARAM name=%s file=%s expr=%s mm=%s',
             pr.get('name'), pr.get('file'), pr.get('original_expr'), pr.get('original_mm'))

try:
    match_result = match_changes(STATE.get('dimensions', []), STATE.get('changes', []))
    STATE['match_result'] = match_result

    add_test(
        'Match executed',
        True,
        'matched=' + str(len(match_result['matched'])) +
        ', missing=' + str(len(match_result['missing'])) +
        ', ambiguous=' + str(len(match_result['ambiguous']))
    )

    if match_result['ambiguous']:
        log.warning('Ambiguous matches: %s', match_result['ambiguous'])

    if match_result['missing']:
        log.warning('Missing changes indices: %s', match_result['missing'])

    target_info = select_targets(STATE.get('dimensions', []), match_result)
    STATE['target_info'] = target_info

    add_test(
        'Target selection',
        len(target_info['dims']) > 0,
        'target_dims=' + str(len(target_info['dims']))
    )

except Exception:
    log.exception('Match/target test failed')
    add_test('Match executed', False, 'exception')

failed = [t for t in test_results if not t['ok']]

if failed:
    log.warning('Tests failed: %s', len(failed))
else:
    log.info('All tests passed')
''')


add_md('''## Рабочий прогон

Если `APPLY_CHANGES = False`, блок выполняет только анализ и не меняет модель.

Если `APPLY_CHANGES = True`, блок:

1. делает backup параметров в JSON;
2. строит матрицу чувствительности;
3. рассчитывает изменения параметров;
4. итеративно применяет изменения;
5. проверяет фактические размеры на чертеже;
6. при успехе и `SAVE_RESULT = True` сохраняет документы;
7. при неудаче может вернуть исходное состояние параметров.
''')


add_code('''log.info('=== WORK RUN ===')

try:
    if 'app' not in STATE or 'asm_doc' not in STATE or 'idw_doc' not in STATE:
        raise RuntimeError('Run load documents block first')

    app = STATE['app']
    asm_doc = STATE['asm_doc']
    draw_doc = STATE['idw_doc']

    dim_records = STATE['dimensions']
    param_records = STATE['parameters']

    if not param_records:
        raise RuntimeError('No candidate parameters found')

    if 'match_result' not in STATE:
        STATE['match_result'] = match_changes(dim_records, STATE['changes'])

    match_result = STATE['match_result']

    if not match_result['matched']:
        raise RuntimeError('No matched dimensions. Check CSV, tolerance, units.')

    if match_result['ambiguous'] and not CONFIG['ALLOW_AMBIGUOUS_DIM_MATCH']:
        raise RuntimeError('Ambiguous dimension matches. Add more match info or set ALLOW_AMBIGUOUS_DIM_MATCH=True.')

    target_info = select_targets(dim_records, match_result)
    STATE['target_info'] = target_info

    if len(target_info['dims']) == 0:
        raise RuntimeError('No target dimensions selected')

    log.info('Selected target dimensions: %s', len(target_info['dims']))
    log.info('Changed dims: %s', sum(target_info['changed_flags']))
    log.info('Unchanged constraint dims: %s',
             len(target_info['changed_flags']) - sum(target_info['changed_flags']))

    if not CONFIG['APPLY_CHANGES']:
        log.info('Dry run finished. Set APPLY_CHANGES=True to modify model.')

    else:
        backup = []

        for pr in param_records:
            backup.append({
                'name': pr.get('name'),
                'file': pr.get('file'),
                'expression': pr.get('original_expr')
            })

        Path(CONFIG['BACKUP_JSON']).write_text(
            json.dumps(backup, ensure_ascii=False, indent=2),
            encoding='utf-8'
        )

        initial_state = backup_parameter_state(param_records)

        base, J, bad_params = build_jacobian(
            app,
            asm_doc,
            draw_doc,
            param_records,
            target_info['dims'],
            CONFIG['EPS_MM']
        )

        STATE['J'] = J
        STATE['bad_params'] = bad_params

        log.info('Jacobian shape: %s', J.shape)
        log.info('Bad parameters excluded: %s', len(bad_params))

        if bad_params:
            log.warning('Bad params sample: %s', bad_params[:20])

        target_values = target_info['target_values']
        weights = target_info['weights']

        scale = CONFIG['SCALE']
        ok = False

        current = measure_dimension_values(target_info['dims'])

        for iteration in range(CONFIG['MAX_ITER']):
            current = measure_dimension_values(target_info['dims'])

            if np.isnan(current).any():
                raise RuntimeError('Current dimension measurement contains NaN')

            residual = target_values - current
            max_err = float(np.max(np.abs(residual))) if len(residual) else 0.0

            log.info('Iteration %s, max residual = %s mm', iteration, max_err)

            if max_err <= CONFIG['TOL_RESULT_MM']:
                ok = True
                break

            delta = solve_delta(J, residual, weights, CONFIG['REGULARIZATION'])

            restore_list = apply_delta(
                param_records,
                delta,
                scale,
                CONFIG['MAX_PARAM_STEP_MM']
            )

            try:
                rebuild(app, asm_doc, draw_doc)

                new_current = measure_dimension_values(target_info['dims'])

                if np.isnan(new_current).any():
                    raise RuntimeError('Measurement after update contains NaN')

                new_residual = target_values - new_current
                new_err = float(np.max(np.abs(new_residual))) if len(new_residual) else 0.0

                if new_err < max_err:
                    current = new_current
                    continue

                raise RuntimeError('No improvement after applying delta: old=' + str(max_err) + ', new=' + str(new_err))

            except Exception as ex:
                log.warning('Iteration %s failed: %s', iteration, ex)

                restore_rollback(restore_list, app, asm_doc, draw_doc)

                scale *= 0.5

                if scale < 0.05:
                    log.error('Scale too small, stopping iterations')
                    break

        final_current = measure_dimension_values(target_info['dims'])
        final_residual = target_values - final_current
        final_max = float(np.max(np.abs(final_residual))) if len(final_residual) else 0.0

        log.info('Final max residual = %s mm', final_max)

        report = []

        for i, rec_idx in enumerate(target_info['indices']):
            rec = dim_records[rec_idx]

            report.append({
                'sheet': rec['sheet'],
                'old_value': rec['value'],
                'target_value': float(target_values[i]),
                'final_value': float(final_current[i]) if not np.isnan(final_current[i]) else None,
                'error_mm': float(final_residual[i]) if not np.isnan(final_residual[i]) else None,
                'changed': bool(target_info['changed_flags'][i])
            })

        with open(CONFIG['REPORT_CSV'], 'w', encoding='utf-8', newline='') as f:
            writer = csv.DictWriter(
                f,
                fieldnames=['sheet', 'old_value', 'target_value', 'final_value', 'error_mm', 'changed']
            )
            writer.writeheader()
            writer.writerows(report)

        if ok and CONFIG['SAVE_RESULT']:
            save_all_docs(app, asm_doc)
            log.info('Result saved')

        elif ok and not CONFIG['SAVE_RESULT']:
            log.info('Target reached but SAVE_RESULT=False, documents not saved')

        else:
            log.error('Target not reached')

            if CONFIG['RESTORE_IF_FAILED']:
                log.info('Restoring initial parameter state because RESTORE_IF_FAILED=True')
                restore_parameter_state(initial_state, app, asm_doc, draw_doc)

except Exception:
    log.exception('Work run failed')
''')


add_md('''## Результаты

После рабочего прогона смотрите файлы:

- `inventor_auto_log.txt` — лог;
- `parameter_backup.json` — backup исходных параметров;
- `dimension_report.csv` — отчет по целевым размерам.

Если размеры не сошлись:

1. Увеличьте `TOL_MATCH_MM`, если old значения из CSV не находятся.
2. Уменьшите `EPS_MM`, если модель чувствительная.
3. Увеличьте `REGULARIZATION`, если параметры меняются слишком сильно.
4. Уменьшите `MAX_PARAM_STEP_MM`.
5. Проверьте, нет ли неоднозначных совпадений размеров.
6. Проверьте, не ломаются ли features/constraints при возмущении параметров.
''')


nb = {
    'cells': cells,
    'metadata': {
        'kernelspec': {
            'display_name': 'Python 3',
            'language': 'python',
            'name': 'python3'
        },
        'language_info': {
            'name': 'python',
            'version': '3'
        }
    },
    'nbformat': 4,
    'nbformat_minor': 5
}

with open('inventor_auto_first_iteration.ipynb', 'w', encoding='utf-8') as f:
    json.dump(nb, f, ensure_ascii=False, indent=1)

print('Saved inventor_auto_first_iteration.ipynb')
