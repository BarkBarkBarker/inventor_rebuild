# logic.py
# -*- coding: utf-8 -*-

"""
Logic:
- скрининг активных параметров и целей;
- построение разреженного Jacobian;
- раскраска графа параметров для групповых проб;
- адаптивные пробы;
- декомпозиция на блоки;
- решение обратной задачи;
- финальное применение одной пачкой.
"""

from __future__ import annotations

import logging
import math
from dataclasses import dataclass, field
from typing import Any, Sequence

import numpy as np


# ============================================================
# Config / result structures
# ============================================================

@dataclass
class LogicConfig:
    # Пробы для Jacobian
    probe_rel_step: float = 5e-3
    probe_min_step_mm: float = 0.02
    probe_min_step_deg: float = 0.02

    probe_max_shrink: int = 4

    # Solver
    reg_lambda: float = 1e-3

    # Групповые пробы пока отключены: sparsity-гипотеза ненадёжна,
    # aliasing в группах портит столбцы. Включаем после появления кэша
    # Якобиана между запусками.
    use_group_probes: bool = False

    ignore_excel_rows: list[int] = field(default_factory=lambda: [])

    # Trust region
    # Увеличен сильно, потому что probe_step — это только шаг для пробы,
    # а не максимальное проектное изменение.
    trust_factor: float = 10.0

    # Максимальный допустимый шаг параметра за одну попытку.
    max_param_step_mm: float = 1.0
    max_param_step_deg: float = 1.0

    # Direct parameters
    direct_value_tol: float = 0.1
    direct_slope_tol: float = 0.3

    # Centering inside allowed range
    center_weight: float = 0.1

    # Iterative correction
    max_correction_iters: int = 8

    # Optional scipy
    use_scipy_refinement: bool = False
    loss: str = "soft_l1"
    max_solver_evals: int = 4

    jacobian_zero_threshold: float = 1e-10


@dataclass
class Block:
    rows: list[int]
    cols: list[int]


@dataclass
class SolverResult:
    success: bool = False

    deltas: dict[str, float] = field(default_factory=dict)

    initial_values: np.ndarray | None = None
    final_values: np.ndarray | None = None

    target_statuses: list[str] = field(default_factory=list)
    parameter_statuses: dict[str, str] = field(default_factory=dict)

    jacobian: np.ndarray | None = None
    blocks: list[Block] = field(default_factory=list)

    rebuild_count: int = 0

    messages: list[str] = field(default_factory=list)


# ============================================================
# Helpers
# ============================================================

def _identify_direct_parameters(
    active_targets: Sequence[Any],
    active_params: Sequence[Any],
    jacobian: np.ndarray,
    cfg: LogicConfig,
) -> None:
    """
    Помечает прямой параметр для размера.
    
    Требования:
    - диагональный коэффициент Jacobian близок к ±1;
    - перекрёстное влияние на другие ЦЕЛЕВЫЕ размеры мало.
    
    Базовое значение параметра больше не обязано совпадать со значением
    размера (кейс: параметр=диаметр, размер=радиус, но diag=1).
    """
    if jacobian is None or jacobian.size == 0:
        return

    threshold = max(cfg.jacobian_zero_threshold, 1e-8)
    used_params: set[int] = set()

    for row, target in enumerate(active_targets):
        if row >= jacobian.shape[0]:
            continue

        best: tuple[float, int, bool] | None = None
        target_current = float(getattr(target, "current_value", 0.0))

        for col, param in enumerate(active_params):
            if param.status != "active":
                continue
            if col in used_params:
                continue
            if param.unit != target.unit:
                continue

            diag = float(jacobian[row, col])
            if abs(diag) < threshold:
                continue

            # Главное условие: влияние 1:1 (или -1:1)
            slope_ok = abs(abs(diag) - 1.0) <= cfg.direct_slope_tol

            # Перекрёстное влияние только на другие ЦЕЛЕВЫЕ размеры
            cross = max(
                (
                    abs(float(jacobian[other_row, col]))
                    for other_row in range(jacobian.shape[0])
                    if other_row != row
                ),
                default=0.0,
            )

            cross_ok = cross <= 0.2 * abs(diag)

            if not (slope_ok and cross_ok):
                continue

            # Эксклюзивный = не влияет на другие целевые размеры
            exclusive = cross <= 0.05 * abs(diag)

            # Скоринг: предпочитаем меньшее перекрёстное влияние и ближе к 1
            score = abs(abs(diag) - 1.0) + cross

            if best is None or score < best[0]:
                best = (score, col, exclusive)

        if best is not None:
            _, col, exclusive = best
            param_name = active_params[col].name
            
            logging.info(
                "Прямой параметр для строки %s (%s): %s "
                "(diag=%.3f, cross=%.3f, exclusive=%s)",
                target.table_row,
                target.text,
                param_name,
                float(jacobian[row, col]),
                max(
                    (abs(float(jacobian[other_row, col])) 
                     for other_row in range(jacobian.shape[0]) 
                     if other_row != row),
                    default=0.0
                ),
                exclusive,
            )

            try:
                target.direct_parameter = param_name
                target.direct_exclusive = exclusive
            except Exception:
                setattr(target, "direct_parameter", param_name)
                setattr(target, "direct_exclusive", exclusive)

            used_params.add(col)


def _event(post: Any, stage: str, payload: dict | None = None) -> None:
    if post is None:
        return

    try:
        post.event(stage, payload or {})
    except Exception:
        logging.exception("Не удалось записать событие postprocessing: %s", stage)


def _initial_probe_step(param: Any, cfg: LogicConfig) -> float:
    if param.unit == "deg":
        return max(
            abs(param.baseline_value) * cfg.probe_rel_step,
            cfg.probe_min_step_deg,
        )

    return max(
        abs(param.baseline_value) * cfg.probe_rel_step,
        cfg.probe_min_step_mm,
    )


def _greedy_color_columns(sparsity: np.ndarray) -> list[list[int]]:
    """
    Жадная раскраска столбцов.

    Два параметра соединены ребром, если у них есть общий размер
    (строка), то есть их столбцы структурно не ортогональны.
    """

    if sparsity.size == 0:
        return []

    m, n = sparsity.shape

    adj: list[set[int]] = [set() for _ in range(n)]

    for row in range(m):
        cols = np.flatnonzero(sparsity[row]).tolist()

        for i in range(len(cols)):
            for j in range(i + 1, len(cols)):
                a = cols[i]
                b = cols[j]

                adj[a].add(b)
                adj[b].add(a)

    order = sorted(range(n), key=lambda v: len(adj[v]), reverse=True)

    colors = [-1] * n

    for v in order:
        used = {colors[u] for u in adj[v] if colors[u] >= 0}

        color = 0

        while color in used:
            color += 1

        colors[v] = color

    groups: dict[int, list[int]] = {}

    for v, color in enumerate(colors):
        groups.setdefault(color, []).append(v)

    return list(groups.values())


def _blocks_from_sparsity(
    jacobian: np.ndarray,
    row_active: Sequence[bool],
    col_active: Sequence[bool],
    threshold: float = 1e-12,
) -> list[Block]:
    rows = [i for i, active in enumerate(row_active) if active]
    cols = [j for j, active in enumerate(col_active) if active]

    if not rows or not cols:
        return []

    m = len(rows)
    n = len(cols)

    parent = list(range(m + n))

    def find(x: int) -> int:
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    def union(a: int, b: int) -> None:
        ra = find(a)
        rb = find(b)

        if ra != rb:
            parent[rb] = ra

    for ri, row in enumerate(rows):
        for cj, col in enumerate(cols):
            if abs(jacobian[row, col]) > threshold:
                union(ri, m + cj)

    components: dict[int, dict[str, list[int]]] = {}

    for ri, row in enumerate(rows):
        root = find(ri)
        components.setdefault(root, {"rows": [], "cols": []})["rows"].append(row)

    for cj, col in enumerate(cols):
        root = find(m + cj)
        components.setdefault(root, {"rows": [], "cols": []})["cols"].append(col)

    blocks: list[Block] = []

    for data in components.values():
        if data["rows"] and data["cols"]:
            blocks.append(Block(rows=data["rows"], cols=data["cols"]))

    return blocks


def _weighted_out_of_range_score(
    values: np.ndarray,
    targets: Sequence[Any],
) -> float:
    score = 0.0

    for value, target in zip(values, targets):
        if not math.isfinite(float(value)):
            score += target.weight * 1e6
            continue

        violation = max(
            target.target_min - float(value),
            float(value) - target.target_max,
            0.0,
        )

        score += target.weight * violation

    return score


def _count_out_of_range(values: np.ndarray, targets: Sequence[Any], tol: float = 0.0) -> int:
    n = 0
    for v, t in zip(values, targets):
        if not math.isfinite(float(v)):
            n += 1
            continue
        if float(v) < float(t.target_min) - tol or float(v) > float(t.target_max) + tol:
            n += 1
    return n


def _lex_better(
    new_vals: np.ndarray,
    cur_vals: np.ndarray,
    targets: Sequence[Any],
    cfg: LogicConfig,
) -> bool:
    """
    Лексикографический критерий:
    сначала число размеров вне диапазона (меньше = лучше),
    затем quality score.
    Не позволяет жертвовать попаданием одного размера ради score другого.
    """
    out_new = _count_out_of_range(new_vals, targets)
    out_cur = _count_out_of_range(cur_vals, targets)
    if out_new != out_cur:
        return out_new < out_cur
    return _quality_score(new_vals, targets, cfg) < _quality_score(cur_vals, targets, cfg) - 1e-9

# ============================================================
# Probing
# ============================================================

def _probe_jacobian(
    session: Any,
    active_params: Sequence[Any],
    active_targets: Sequence[Any],
    sparsity: np.ndarray,
    baseline_param_values: np.ndarray,
    f0: np.ndarray,
    cfg: LogicConfig,
    post: Any,
) -> tuple[np.ndarray, int]:
    m = len(active_targets)
    n = len(active_params)

    jacobian = np.zeros((m, n), dtype=float)

    rebuilds = 0

    param_names = [p.name for p in active_params]

    def restore_baseline() -> None:
        values = {
            param_names[i]: float(baseline_param_values[i])
            for i in range(n)
        }

        session.set_parameter_values(values)
        session.rebuild()

    def apply_probe_values(probe_values: dict[str, float]) -> tuple[bool, list[str], list[int], np.ndarray]:
        session.set_parameter_values(probe_values)
        ok, health_issues, orphans, measured = session.rebuild_and_audit(active_targets)
        return ok, health_issues, orphans, measured

    def probe_single(col: int) -> bool:
        nonlocal rebuilds
        param = active_params[col]
        if param.status != "active":
            # Заморожен на лету (reference и т.п.) — просто пропускаем,
            # НЕ считая это blacklisted.
            return False
        base_value = float(baseline_param_values[col])
        step = _initial_probe_step(param, cfg)
        param.probe_step = step
        
        # Пробуем только scale=1, sign=+1 для быстрой проверки
        # Если параметр ломает модель даже на минимальном шаге — он чёрный
        delta = step
        probe_values = {
            param_names[i]: float(baseline_param_values[i])
            for i in range(n)
        }
        probe_values[param.name] = base_value + delta
        
        ok, health_issues, orphans, measured = apply_probe_values(probe_values)
        rebuilds += 1
        
        if ok and not orphans and not np.isnan(measured).any():
            # Успех — записываем столбец Якоби
            delta_f = measured - f0
            rows = np.flatnonzero(sparsity[:, col])
            if len(rows) == 0:
                rows = np.arange(m)
            jacobian[rows, col] = delta_f[rows] / delta
            param.safe_step = abs(delta)
            param.status = "active"
            restore_baseline()
            rebuilds += 1
            return True
        
        # Параметр сломал модель — пробуем sign=-1 для подтверждения
        logging.warning(
            "Проба параметра %s неудачна: scale=1 sign=+1 health=%s orphans=%s",
            param.name, health_issues, orphans,
        )
        
        param.status = "blacklisted"
        param.status_reason = "probe failed: model/drawing instability at minimal step"
        restore_baseline()
        rebuilds += 1
        return False

    color_groups = _greedy_color_columns(sparsity)

    for group_index, group in enumerate(color_groups):
        if not group:
            continue
        group = [c for c in group if active_params[c].status == "active"]
        if not group:
            continue

        # Проверка: внутри группы не должно быть общей строки.
        # Иначе нельзя разделить эффекты одной регенерацией.
        group_ok = True

        for row in range(m):
            connected = sum(1 for col in group if sparsity[row, col])

            if connected > 1:
                group_ok = False
                break

        if len(group) == 1 or not group_ok or not cfg.use_group_probes:
            for col in group:
                probe_single(col)
                _event(post, "probe_single", {"param": param_names[col]})
            continue

        probe_values = {
            param_names[i]: float(baseline_param_values[i])
            for i in range(n)
        }

        steps: dict[int, float] = {}

        for col in group:
            param = active_params[col]

            step = _initial_probe_step(param, cfg)
            param.probe_step = step
            steps[col] = step

            probe_values[param.name] = float(baseline_param_values[col]) + step

        tx = session.begin_transaction(f"probe group {group_index}")
        session.set_parameter_values(probe_values)
        ok, health_issues, orphans, measured = session.rebuild_and_audit(active_targets)
        rebuilds += 1

        success = ok and not orphans and not np.isnan(measured).any()

        if success:
            delta_f = measured - f0
            for col in group:
                rows = np.flatnonzero(sparsity[:, col])
                if len(rows) == 0:
                    rows = np.arange(m)
                jacobian[rows, col] = delta_f[rows] / steps[col]
                active_params[col].safe_step = steps[col]
            _event(post, "probe_group_ok", {
                "group_index": group_index,
                "params": [param_names[col] for col in group],
            })

        session.abort_transaction(tx)
        rebuilds += 1

        if success:
            session.ensure_clean(active_targets)
        else:
            logging.warning(
                "Групповая проба %s неудачна, переходим к поштучным пробам",
                group_index,
            )
            _event(post, "probe_group_fail", {
                "group_index": group_index,
                "params": [param_names[col] for col in group],
                "health_issues": health_issues,
                "orphans": orphans,
            })
            session.ensure_clean(active_targets)
            for col in group:
                probe_single(col)

        restore_baseline()
        rebuilds += 1

    return jacobian, rebuilds


# ============================================================
# Solvers
# ============================================================

def _solve_block_linear(
    jacobian_block: np.ndarray,
    residual_block: np.ndarray,
    weights_block: np.ndarray,
    reg_lambda: float,
    bounds: np.ndarray,
) -> np.ndarray:
    """
    Регуляризованное решение блока.

    Обрезка по границам теперь делается позже, динамически,
    чтобы probe_step не ограничивал проектное движение.
    """

    if jacobian_block.size == 0:
        return np.zeros(jacobian_block.shape[1])

    weighted_j = jacobian_block * weights_block[:, None]
    weighted_r = residual_block * weights_block

    n = weighted_j.shape[1]

    a = weighted_j.T @ weighted_j + reg_lambda * np.eye(n)
    b = weighted_j.T @ weighted_r

    try:
        delta = np.linalg.solve(a, b)
    except Exception:
        delta = np.linalg.pinv(a) @ b

    return delta


def _compute_direct_deltas(
    active_targets: Sequence[Any],
    active_params: Sequence[Any],
    name_to_col: dict[str, int],
    jacobian: np.ndarray,
    f0: np.ndarray,
    cfg: LogicConfig,
) -> tuple[np.ndarray, set[int]]:
    """
    Принудительно считает дельты для прямых параметров.

    Если размер имеет прямой параметр, этот параметр должен идти
    к целевому значению, а не только к общему регуляризованному решению.
    """

    deltas = np.zeros(len(active_params), dtype=float)
    used_cols: set[int] = set()

    for row, target in enumerate(active_targets):
        direct_name = getattr(target, "direct_parameter", None)
        # Связанный прямой параметр (влияет ещё на размеры) жёстко не фиксируем:
        # он остаётся в совместной оптимизации с dead-zone/центровкой.
        if not getattr(target, "direct_exclusive", False):
            continue

        if not direct_name:
            continue

        col = name_to_col.get(direct_name)

        if col is None or col in used_cols:
            continue

        if row >= jacobian.shape[0] or col >= jacobian.shape[1]:
            continue

        diag = float(jacobian[row, col])

        if abs(diag) < 1e-6:
            continue

        residual = float(target.target_value) - float(f0[row])
        delta = residual / diag

        max_step = (
            cfg.max_param_step_deg
            if active_params[col].unit == "deg"
            else cfg.max_param_step_mm
        )

        delta = float(np.clip(delta, -max_step, max_step))

        deltas[col] = delta
        used_cols.add(col)

    return deltas, used_cols


def _dynamic_bounds(
    active_params: Sequence[Any],
    deltas: np.ndarray,
    cfg: LogicConfig,
) -> np.ndarray:
    """
    Границы шага параметров.

    Важно: граница не должна быть только 3 * probe_step.
    Если расчётная дельта больше, разрешаем её, но не выше max_param_step.
    """

    bounds: list[float] = []

    for i, param in enumerate(active_params):
        if param.unit == "deg":
            max_step = cfg.max_param_step_deg
            min_probe = cfg.probe_min_step_deg
        else:
            max_step = cfg.max_param_step_mm
            min_probe = cfg.probe_min_step_mm

        base = max(
            float(param.safe_step),
            float(param.probe_step),
            float(min_probe),
        ) * cfg.trust_factor

        required = abs(float(deltas[i])) if deltas is not None and i < len(deltas) else 0.0

        bound = max(base, required * 1.1, min_probe)
        bound = min(bound, max_step)

        bounds.append(bound)

    return np.asarray(bounds, dtype=float)


def _quality_score(
    values: np.ndarray,
    targets: Sequence[Any],
    cfg: LogicConfig,
) -> float:
    """
    Штраф:
    - сильный штраф за выход из диапазона;
    - слабый штраф за отклонение от середины диапазона,
      если размер уже внутри диапазона.
    """

    score = 0.0

    for value, target in zip(values, targets):
        weight = float(getattr(target, "weight", 1.0))

        if not math.isfinite(float(value)):
            score += weight * 1e6
            continue

        value = float(value)

        low = float(target.target_min)
        high = float(target.target_max)
        center = float(target.target_value)

        if value < low:
            score += weight * (low - value) * 10.0
            score += weight * abs(center - value)
        elif value > high:
            score += weight * (value - high) * 10.0
            score += weight * abs(center - value)
        else:
            score += weight * cfg.center_weight * abs(center - value)

    return score


def _compute_residual_and_weights(
    current_values: np.ndarray,
    targets: Sequence[Any],
    cfg: LogicConfig,
) -> tuple[np.ndarray, np.ndarray]:
    """
    Возвращает невязку и веса для следующей коррекции.

    Если размер вне диапазона — тянем его к целевому значению сильно.
    Если размер внутри диапазона — только слегка центрируем.
    """

    residual = np.zeros(len(targets), dtype=float)
    weights = np.zeros(len(targets), dtype=float)

    for i, target in enumerate(targets):
        value = float(current_values[i])

        if not math.isfinite(value):
            residual[i] = 0.0
            weights[i] = 0.0
            continue

        low = float(target.target_min)
        high = float(target.target_max)
        center = float(target.target_value)

        outside = value < low or value > high

        if outside:
            residual[i] = center - value
            weights[i] = float(target.weight)
        else:
            residual[i] = cfg.center_weight * (center - value)
            weights[i] = float(target.weight) * cfg.center_weight

    return residual, weights


def _solve_global_linear(
    jacobian: np.ndarray,
    residual: np.ndarray,
    weights: np.ndarray,
    reg_lambda: float,
    bounds: np.ndarray,
) -> np.ndarray:
    """
    Регуляризованный линейный шаг по всему Jacobian.

    Используется для поправок после первого применения.
    """

    n = jacobian.shape[1]

    if jacobian.size == 0 or n == 0:
        return np.zeros(n)

    active_cols = np.flatnonzero(np.any(np.abs(jacobian) > 1e-12, axis=0))

    if len(active_cols) == 0:
        return np.zeros(n)

    if np.sum(weights) <= 1e-12:
        return np.zeros(n)

    j_sub = jacobian[:, active_cols]

    weighted_j = j_sub * weights[:, None]
    weighted_r = residual * weights

    a = weighted_j.T @ weighted_j + reg_lambda * np.eye(len(active_cols))
    b = weighted_j.T @ weighted_r

    try:
        delta_sub = np.linalg.solve(a, b)
    except Exception:
        delta_sub = np.linalg.pinv(a) @ b

    delta_sub = np.clip(delta_sub, -bounds[active_cols], bounds[active_cols])

    delta = np.zeros(n, dtype=float)
    delta[active_cols] = delta_sub

    return delta


def _apply_with_corrections(
    session: Any,
    active_params: Sequence[Any],
    active_targets: Sequence[Any],
    baseline_param_values: np.ndarray,
    initial_deltas: np.ndarray,
    direct_cols: set[int],
    jacobian: np.ndarray,
    cfg: LogicConfig,
    result: SolverResult,
) -> tuple[bool, np.ndarray | None, np.ndarray]:
    """
    Фаза 1: прямые эксклюзивные параметры по одному, с ПОЛНОЙ дельтой.
    Фаза 2: совместные коррекции по всем активным колонкам,
    кроме прямых параметров, уже выставленных в фазе 1.
    """
    param_names = [p.name for p in active_params]
    n = len(active_params)

    f0 = session.measure_targets(active_targets)
    accepted = np.zeros(n, dtype=float)
    current = f0.copy()

    def set_state(cum: np.ndarray):
        values = {
            param_names[i]: float(baseline_param_values[i] + cum[i])
            for i in range(n)
        }
        session.set_parameter_values(values)
        ok, health, orphans, measured = session.rebuild_and_audit(active_targets)
        result.rebuild_count += 1
        return ok, health, orphans, measured

    def rollback_to_accepted() -> None:
        nonlocal current
        ok, health, orphans, measured = set_state(accepted)
        if ok and not orphans and not np.isnan(measured).any():
            current = measured

    # ------------------------------------------------------------
    # Фаза 1: прямые эксклюзивные параметры по одному.
    # ВАЖНО: дельта берётся из initial_deltas и НЕ обнуляется.
    # ------------------------------------------------------------
    applied_direct: set[int] = set()
    order = sorted(
        (c for c in direct_cols if c < n),
        key=lambda c: -abs(float(initial_deltas[c])),
    )
    for col in order:
        delta = float(initial_deltas[col])
        if abs(delta) < 1e-9:
            continue

        trial = accepted.copy()
        trial[col] = delta
        ok, health, orphans, measured = set_state(trial)

        if (
            ok and not orphans and not np.isnan(measured).any()
            and _lex_better(measured, current, active_targets, cfg)
        ):
            accepted = trial.copy()
            current = measured.copy()
            applied_direct.add(col)
            logging.info(
                "Параметр %s применён (direct): delta=%.6f, score=%.6g",
                param_names[col], delta,
                _quality_score(current, active_targets, cfg),
            )
        else:
            logging.info(
                "Параметр %s отклонён (direct): delta=%.6f health=%s orphans=%s",
                param_names[col], delta, health, orphans,
            )
            rollback_to_accepted()

    # ------------------------------------------------------------
    # Фаза 2: совместные коррекции; выставленные прямые не трогаем.
    # ------------------------------------------------------------
    correction_bounds = np.asarray(
        [
            cfg.max_param_step_deg if p.unit == "deg" else cfg.max_param_step_mm
            for p in active_params
        ],
        dtype=float,
    )

    for correction_index in range(cfg.max_correction_iters):
        residual, weights = _compute_residual_and_weights(
            current, active_targets, cfg,
        )
        if np.max(np.abs(residual * weights)) < 1e-6:
            logging.info("Коррекции завершены: невязка мала")
            break

        correction = _solve_global_linear(
            jacobian, residual, weights, cfg.reg_lambda, correction_bounds,
        )
        for c in applied_direct:
            correction[c] = 0.0
        if np.max(np.abs(correction)) < 1e-9:
            break

        step_accepted = False
        for scale in (1.0, 0.5, 0.25):
            trial = accepted + correction * scale
            ok, health, orphans, measured = set_state(trial)
            if not ok or orphans or np.isnan(measured).any():
                logging.warning(
                    "Коррекция %s scale=%.2f отклонена: health=%s orphans=%s",
                    correction_index + 1, scale, health, orphans,
                )
                rollback_to_accepted()
                continue

            if _lex_better(measured, current, active_targets, cfg):
                accepted = trial.copy()
                current = measured.copy()
                step_accepted = True
                logging.info(
                    "Коррекция %s принята: scale=%.2f, score=%.6g",
                    correction_index + 1, scale,
                    _quality_score(current, active_targets, cfg),
                )
                break
            else:
                rollback_to_accepted()

        if not step_accepted:
            logging.info("Коррекция %d не принята ни на одном scale", correction_index + 1)
            break

    return True, current, accepted


def _solve_block_scipy(
    session: Any,
    active_params: Sequence[Any],
    active_targets: Sequence[Any],
    block: Block,
    baseline_param_values: np.ndarray,
    jacobian_block: np.ndarray,
    residual_block: np.ndarray,
    weights_block: np.ndarray,
    bounds: np.ndarray,
    cfg: LogicConfig,
) -> np.ndarray | None:
    try:
        from scipy.optimize import least_squares
    except Exception:
        logging.info("scipy недоступен, пропускаем scipy refinement")
        return None

    param_names = [active_params[col].name for col in block.cols]
    baseline_block = np.asarray(
        [float(baseline_param_values[col]) for col in block.cols],
        dtype=float,
    )

    def fun(x: np.ndarray) -> np.ndarray:
        values = {
            active_params[i].name: float(baseline_param_values[i])
            for i in range(len(active_params))
        }

        for local_index, col in enumerate(block.cols):
            values[active_params[col].name] = float(baseline_block[local_index] + x[local_index])

        session.set_parameter_values(values)

        ok, health_issues, orphans, measured = session.rebuild_and_audit(
            [active_targets[row] for row in block.rows]
        )

        if not ok or orphans or np.isnan(measured).any():
            return np.full(len(block.rows), 1e6)

        residual = measured - np.asarray(
            [active_targets[row].target_value for row in block.rows],
            dtype=float,
        )

        return weights_block * residual

    def jac(x: np.ndarray) -> np.ndarray:
        return weights_block[:, None] * jacobian_block

    try:
        res = least_squares(
            fun,
            x0=np.zeros(len(block.cols)),
            jac=jac,
            bounds=(-bounds, bounds),
            method="trf",
            loss=cfg.loss,
            max_nfev=cfg.max_solver_evals,
        )

        return res.x
    except Exception:
        logging.exception("scipy least_squares не удался, fallback на линейное решение")
        return None


# ============================================================
# Main logic entry
# ============================================================

def run(
    pre: Any,
    session: Any,
    post: Any = None,
    cfg: LogicConfig | None = None,
) -> SolverResult:
    cfg = cfg or LogicConfig()

    result = SolverResult()

    active_params_all = [p for p in pre.parameters if p.status == "active"]
    active_targets_all = [
        t
        for t in pre.targets
        if t.status == "active" and t.weight > 0.0
    ]

    if not active_params_all:
        result.messages.append("Нет активных параметров")
        return result

    if not active_targets_all:
        result.messages.append("Нет активных целевых размеров")
        return result

    param_names = [p.name for p in active_params_all]
    name_to_col = {name: i for i, name in enumerate(param_names)}

    baseline_param_values = np.asarray(
        [float(p.baseline_value) for p in active_params_all],
        dtype=float,
    )

    f0 = session.measure_targets(active_targets_all)

    # Отметить изначально битые размеры
    for index, value in enumerate(f0):
        if not math.isfinite(float(value)):
            active_targets_all[index].status = "orphaned"
            active_targets_all[index].status_reason = "initial measurement is NaN"
            active_targets_all[index].weight = 0.0

    ignored_rows = set(cfg.ignore_excel_rows)
    for t in active_targets_all:
        if t.table_row in ignored_rows:
            t.status = "uncontrolled"
            t.status_reason = "ignored by config ignore_excel_rows"
            t.weight = 0.0

    active_targets = [
        t
        for t in active_targets_all
        if t.status == "active" and t.weight > 0.0
    ]

    if not active_targets:
        result.messages.append("После первичного аудита нет живых целевых размеров")
        return result

    f0 = session.measure_targets(active_targets)

    target_values = np.asarray(
        [float(t.target_value) for t in active_targets],
        dtype=float,
    )

    weights = np.asarray(
        [float(t.weight) for t in active_targets],
        dtype=float,
    )

    # ------------------------------------------------------------
    # Sparsity hypothesis
    # ------------------------------------------------------------

    sparsity = np.zeros((len(active_targets), len(active_params_all)), dtype=bool)

    for row, target in enumerate(active_targets):
        linked = False

        for param_name in target.parameter_links:
            col = name_to_col.get(param_name)

            if col is not None:
                sparsity[row, col] = True
                linked = True

        if not linked:
            target.status = "uncontrolled"
            target.status_reason = "no active parameter links"
            target.weight = 0.0
            target.failure_category = "no_influence"

    # Пересобрать активные цели после marking uncontrolled
    alive_rows = [
        i
        for i, target in enumerate(active_targets)
        if target.status == "active" and target.weight > 0.0
    ]

    if not alive_rows:
        result.messages.append("Нет целевых размеров с активными связями")
        return result

    active_targets = [active_targets[i] for i in alive_rows]
    f0 = f0[alive_rows]
    target_values = target_values[alive_rows]
    weights = weights[alive_rows]
    sparsity = sparsity[alive_rows, :]

    result.initial_values = f0.copy()

    _event(post, "logic_start", {
        "active_params": len(active_params_all),
        "active_targets": len(active_targets),
    })

    # ------------------------------------------------------------
    # Probe Jacobian
    # ------------------------------------------------------------

    jacobian, probe_rebuilds = _probe_jacobian(
        session=session,
        active_params=active_params_all,
        active_targets=active_targets,
        sparsity=sparsity,
        baseline_param_values=baseline_param_values,
        f0=f0,
        cfg=cfg,
        post=post,
    )

    result.rebuild_count += probe_rebuilds
    result.jacobian = jacobian

    _identify_direct_parameters(
        active_targets,
        active_params_all,
        jacobian,
        cfg,
    )

    for i, p in enumerate(active_params_all):
        if p.status != "active":
            continue
        if not np.any(np.abs(jacobian[:, i]) > cfg.jacobian_zero_threshold):
            p.status = "frozen"
            p.status_reason = "zero jacobian column: no influence on targets"

    frozen_names = sorted(p.name for p in pre.parameters if p.status == "frozen")
    black_names = sorted(p.name for p in pre.parameters if p.status == "blacklisted")
    logging.info(
        "Заморожено параметров: %d -> %s",
        len(frozen_names), ", ".join(frozen_names) or "-",
    )
    logging.info(
        "Заблокировано из-за нестабильности: %d -> %s",
        len(black_names), ", ".join(black_names) or "-",
    )



    result.messages.append(f"frozen={len(frozen_names)} blacklisted={len(black_names)}")
    # Исключить blacklisted параметры
    col_active = [
        p.status == "active"
        and np.any(np.abs(jacobian[:, i]) > cfg.jacobian_zero_threshold)
        for i, p in enumerate(active_params_all)
    ]

    row_active = [
        t.status == "active" and t.weight > 0.0
        for t in active_targets
    ]

    blocks = _blocks_from_sparsity(
        jacobian,
        row_active=row_active,
        col_active=col_active,
        threshold=cfg.jacobian_zero_threshold,
    )

    result.blocks = blocks

    _event(post, "blocks", {"count": len(blocks)})

    # ------------------------------------------------------------
    # Solve blocks
    # ------------------------------------------------------------

    deltas = np.zeros(len(active_params_all), dtype=float)

    for block_index, block in enumerate(blocks):
        j_block = jacobian[block.rows][:, block.cols]
        residual_block = target_values[block.rows] - f0[block.rows]
        weights_block = weights[block.rows]

        bounds = np.asarray(
            [
                max(
                    active_params_all[col].safe_step,
                    active_params_all[col].probe_step,
                    cfg.probe_min_step_mm,
                )
                * cfg.trust_factor
                for col in block.cols
            ],
            dtype=float,
        )

        delta_block = _solve_block_linear(
            j_block,
            residual_block,
            weights_block,
            cfg.reg_lambda,
            bounds,
        )

        if cfg.use_scipy_refinement:
            scipy_delta = _solve_block_scipy(
                session=session,
                active_params=active_params_all,
                active_targets=active_targets,
                block=block,
                baseline_param_values=baseline_param_values,
                jacobian_block=j_block,
                residual_block=residual_block,
                weights_block=weights_block,
                bounds=bounds,
                cfg=cfg,
            )

            if scipy_delta is not None:
                delta_block = scipy_delta

        for local_index, col in enumerate(block.cols):
            deltas[col] = float(delta_block[local_index])

        _event(post, "block_solved", {
            "block_index": block_index,
            "rows": len(block.rows),
            "cols": len(block.cols),
        })

    # ------------------------------------------------------------
    # Direct deltas override
    # ------------------------------------------------------------


    direct_deltas, direct_cols = _compute_direct_deltas(
        active_targets=active_targets,
        active_params=active_params_all,
        name_to_col=name_to_col,
        jacobian=jacobian,
        f0=f0,
        cfg=cfg,
    )
    for col in direct_cols:
        deltas[col] = direct_deltas[col]

    # Joint-дельты (для границ): прямые колонки обнуляем, их ставит фаза 1
    joint_deltas = deltas.copy()
    for col in direct_cols:
        joint_deltas[col] = 0.0

    success, final_values, accepted_cumulative = _apply_with_corrections(
        session=session,
        active_params=active_params_all,
        active_targets=active_targets,
        baseline_param_values=baseline_param_values,
        initial_deltas=deltas,
        direct_cols=direct_cols,
        jacobian=jacobian,
        cfg=cfg,
        result=result,
    )

    if not success or final_values is None:
        result.success = False
        result.messages.append("Final application was rejected or failed")

        for target in active_targets:
            target.final_value = None

            if target.status == "active":
                target.status = "out_of_tolerance"
                target.status_reason = "final application failed"

    else:
        result.success = True
        result.final_values = final_values.copy()

        for target, value in zip(active_targets, final_values):
            target.final_value = float(value)

            if target.status == "orphaned":
                continue

            if target.status == "uncontrolled":
                continue

            if math.isfinite(float(value)) and target.target_min <= float(value) <= target.target_max:
                target.status = "fitted"
                target.status_reason = ""
            else:
                target.status = "out_of_tolerance"
                target.status_reason = "final value outside target range"

        result.deltas = {
            active_params_all[i].name: float(accepted_cumulative[i])
            for i in range(len(active_params_all))
        }


    # ------------------------------------------------------------
    # Классификация причин для проваленных размеров
    # ------------------------------------------------------------
    if result.jacobian is not None:
        thr = max(cfg.jacobian_zero_threshold, 1e-8)
        n_params = len(active_params_all)
        for row, target in enumerate(active_targets):
            if target.status != "out_of_tolerance":
                continue
            if row >= result.jacobian.shape[0]:
                target.failure_category = "no_influence"
                continue
            row_j = result.jacobian[row]
            infl = [i for i in range(n_params) if abs(row_j[i]) > thr]
            if not infl:
                target.failure_category = "no_influence"
                continue
            active_infl = [
                i for i in infl if active_params_all[i].status == "active"
            ]
            black_infl = [
                i for i in infl if active_params_all[i].status == "blacklisted"
            ]
            if active_infl:
                target.failure_category = "conflict"
            elif black_infl:
                kinds = {active_params_all[i].blacklist_kind for i in black_infl}
                target.failure_category = (
                    "model_break" if "model" in kinds else "drawing_break"
                )
            else:
                target.failure_category = "no_influence"


    # ------------------------------------------------------------
    # Fill result
    # ------------------------------------------------------------

    for param in pre.parameters:
        result.parameter_statuses[param.name] = param.status

    for target in active_targets:
        result.target_statuses.append(target.status)

    result.messages.append("solver finished")

    _event(post, "logic_finish", {
        "success": result.success,
        "rebuild_count": result.rebuild_count,
    })

    return result