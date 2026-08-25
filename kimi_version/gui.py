# gui.py
# -*- coding: utf-8 -*-
"""Gradio-GUI для конвейера preprocessing -> logic -> postprocessing (Gradio 6.0 compatible)."""
from __future__ import annotations

import logging
import shutil
import sys
import threading
import traceback
from pathlib import Path

import gradio as gr

import logic
import postprocessing as postmod
import preprocessing as pp

BASE_DIR = Path(__file__).resolve().parent

STATE = {
    "running": False,
    "buf": [],
    "stage": "Ожидание",
    "sub_stage": "",
    "percent": 0,
    "sub_percent": 0,
    "total_probes": 0,
    "probes_done": 0,
    "total_blocks": 0,
    "blocks_done": 0,
    "done": None,
    "delivered": False,
    "parsing_report": None,
}

HEAD_JS = """
<script>
function setupConsoleAutoscroll(){
  var el = document.querySelector('#console_box textarea');
  if(!el) return;
  if(el.__autoscroll_setup) return;
  el.__autoscroll_setup = true;
  el.__autoscroll = true;
  el.addEventListener('scroll', function(){
    var near = el.scrollHeight - el.scrollTop - el.clientHeight < 40;
    el.__autoscroll = near;
  });
  setInterval(function(){
    if(el.__autoscroll){ el.scrollTop = el.scrollHeight; }
  }, 400);
}
setInterval(setupConsoleAutoscroll, 800);
</script>
"""

CSS = """
#console_box textarea {
  font-family: Consolas, monospace;
  font-size: 11px;
  line-height: 1.3;
}
"""

theme = gr.themes.Default(
    primary_hue=gr.themes.colors.green,
    secondary_hue=gr.themes.colors.gray,
)


class _GuiPost(postmod.Postprocessor):
    def __init__(self, work_dir, state):
        super().__init__(work_dir)
        self.state = state

    def event(self, stage, payload=None):
        st = self.state
        payload = payload or {}
        if stage == "logic_start":
            st["stage"] = "Исследование параметров"
            st["sub_stage"] = "Пробы"
            st["total_probes"] = int(payload.get("active_params", 0))
            st["probes_done"] = 0
        elif stage in ("probe_single", "probe_group_ok", "probe_group_fail"):
            st["probes_done"] += (
                1 if stage == "probe_single" else len(payload.get("params", []))
            )
        elif stage == "blocks":
            st["stage"] = "Решение блоков"
            st["sub_stage"] = "Оптимизация"
            st["total_blocks"] = int(payload.get("count", 0))
            st["blocks_done"] = 0
        elif stage == "block_solved":
            st["blocks_done"] = st.get("blocks_done", 0) + 1
        elif stage == "logic_finish":
            st["stage"] = "Применение допусков"
            st["sub_stage"] = "Финализация"
        super().event(stage, payload)


def _current_percent() -> int:
    st = STATE
    stage = st["stage"]
    if stage == "Открытие Inventor":
        return 5
    if stage == "Предобработка":
        return 15
    if stage == "Исследование параметров":
        total = max(1, st["total_probes"])
        return 20 + int(60 * min(1.0, st["probes_done"] / total))
    if stage == "Решение блоков":
        total = max(1, st["total_blocks"])
        return 80 + int(15 * min(1.0, st["blocks_done"] / total))
    if stage in ("Применение допусков", "Готово"):
        return 100
    return 0


def _sub_percent() -> int:
    st = STATE
    stage = st["stage"]
    if stage == "Исследование параметров":
        total = max(1, st["total_probes"])
        return int(100 * min(1.0, st["probes_done"] / total))
    if stage == "Решение блоков":
        total = max(1, st["total_blocks"])
        return int(100 * min(1.0, st["blocks_done"] / total))
    return 0


def _worker(state, run_cfg):
    buf = state["buf"]

    class _Tee:
        def __init__(self, orig):
            self.orig = orig

        def write(self, s):
            if s:
                buf.append(s)
            try:
                self.orig.write(s)
            except Exception:
                pass

        def flush(self):
            try:
                self.orig.flush()
            except Exception:
                pass

    orig_stdout = sys.stdout
    sys.stdout = _Tee(orig_stdout)

    handler = logging.Handler()
    handler.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(message)s"))
    handler.emit = (lambda rec: buf.append(handler.format(rec) + "\n"))
    logging.getLogger().addHandler(handler)

    session = None
    try:
        state["stage"] = "Открытие Inventor"
        state["sub_stage"] = "Инициализация"
        
        pre, session = pp.prepare(
            folder=state["folder"],
            visible=state["visible"],
            match_tol=state["match_tol"],
            auto_resolve=state["auto_resolve"],
        )
        
        state["stage"] = "Предобработка"
        state["sub_stage"] = "Отчёты"
        
        post = _GuiPost(session.work_dir, state)
        post.save_preprocess_report(pre)
        state["parsing_report"] = post.reports_dir / "01_parsing_report.html"
        post.save_checkpoint("baseline", session, pre)
        
        cfg = logic.LogicConfig(
            max_param_step_mm=run_cfg["max_step"],
            max_correction_iters=run_cfg["max_corr"],
            probe_min_step_mm=run_cfg["probe_step"],
        )
        
        result = logic.run(pre, session, post, cfg=cfg)
        
        state["stage"] = "Применение допусков"
        state["sub_stage"] = "Нанесение допусков"
        
        if pre.targets:
            session.apply_target_tolerances(pre.targets)
            post.save_checkpoint("final_with_tolerances", session, pre)
            
        post.finalize(pre, session, result)
        
        reports = sorted(
            str(p) for p in sorted(post.reports_dir.glob("*"))
            if p.suffix in (".html", ".xlsx")
        )
        
        final_files = [str(session.work_part), str(session.work_drawing)]
        cp_dir = post.checkpoints_dir / "final_with_tolerances"
        if cp_dir.exists():
            final_files += [str(p) for p in sorted(cp_dir.glob("*")) if p.is_file()]
            
        state["done"] = {
            "success": bool(result.success),
            "reports": reports,
            "final_files": final_files,
            "post": post,
        }
    except Exception:
        buf.append(traceback.format_exc())
        state["done"] = {"success": False, "reports": [], "final_files": []}
    finally:
        sys.stdout = orig_stdout
        logging.getLogger().removeHandler(handler)
        if session is not None:
            try:
                session.close()
            except Exception:
                pass
        state["running"] = False


# ------------------------------------------------------------
# UI — Gradio 6.0 совместимый
# ------------------------------------------------------------

# ИСПРАВЛЕНИЕ 1: Убираем theme, css, head из конструктора Blocks
with gr.Blocks(title="Inventor Fit") as demo:
    gr.Markdown("## Подгонка модели Inventor под таблицу замеров")

    with gr.Row():
        # ЛЕВАЯ КОЛОНКА: настройки
        with gr.Column(scale=1):
            gr.Markdown("### Настройки")
            cb_hide = gr.Checkbox(True, label="Скрывать Inventor")
            cb_auto = gr.Checkbox(True, label="Авторазрешение неоднозначностей")
            num_step = gr.Number(1.0, label="Макс. шаг, мм")
            num_corr = gr.Number(8, label="Итераций коррекции")
            num_probe = gr.Number(0.02, label="Шаг пробы, мм")
            num_tol = gr.Number(0.02, label="Допуск сопоставления, мм")
            
            gr.Markdown("---")
            run_btn = gr.Button("▶ Запустить расчёт", variant="primary", size="lg")
            stop_btn = gr.Button("■ Остановить", variant="stop", visible=False)

        # ПРАВАЯ КОЛОНКА: ввод / консоль / результаты
        with gr.Column(scale=4):
            # Секция ввода (до запуска)
            with gr.Group(visible=True) as input_section:
                gr.Markdown("### Входные данные")
                mode = gr.Radio(
                    ["folder", "files"],
                    value="folder",
                    label="Режим",
                )
                folder_box = gr.Textbox(
                    label="Путь к папке с .ipt/.iam + .idw + .xlsx",
                    placeholder="C:\\...\\Модели\\5",
                    visible=True,
                )
                gr.Markdown(
                    "*Для сборок (.iam) используйте только режим «Папка».*"
                )
                f_model = gr.File(label="Модель (.ipt)", visible=False)
                f_draw = gr.File(label="Чертёж (.idw)", visible=False)
                f_table = gr.File(label="Таблица (.xlsx)", visible=False)

            # Секция выполнения (после запуска)
            with gr.Group(visible=False) as run_section:
                gr.Markdown("### Выполнение")
                
                # ИСПРАВЛЕНИЕ 2: Убран show_copy_button (нет в Gradio 6)
                console = gr.Textbox(
                    lines=12,
                    interactive=False,
                    label="Консоль",
                    elem_id="console_box",
                )
                
                with gr.Row():
                    stage_label = gr.Textbox("", label="Этап", interactive=False, scale=2)
                    main_progress = gr.Label("0%", label="Общий прогресс", scale=1)
                
                sub_progress = gr.Slider(0, 100, value=0, label="Прогресс этапа", interactive=False)

            # Секция результатов (после завершения)
            with gr.Group(visible=False) as result_section:
                gr.Markdown("### Результаты")
                with gr.Tabs():
                    with gr.Tab("Парсинг"):
                        html_parse = gr.HTML("<i>Ожидание…</i>")
                    with gr.Tab("Финальный отчёт"):
                        html_final = gr.HTML("<i>Ожидание…</i>")
                    with gr.Tab("Парсинг + решение"):
                        html_parse_final = gr.HTML("<i>Ожидание…</i>")
                    with gr.Tab("Параметры"):
                        html_params = gr.HTML("<i>Ожидание…</i>")
                files_out = gr.Files(label="Скачать файлы")

    SETTINGS = [cb_hide, cb_auto, num_step, num_corr, num_probe, num_tol]
    INPUTS = [mode, folder_box, f_model, f_draw, f_table]
    
    OUTPUTS = (
        [run_btn, stop_btn, stage_label, main_progress, sub_progress, 
         console, files_out, html_parse, html_final, html_parse_final, html_params,
         input_section, run_section, result_section]
        + SETTINGS + INPUTS
    )

    def _mode_toggle(m):
        files = m == "files"
        return (
            gr.update(visible=not files),
            gr.update(visible=files),
            gr.update(visible=files),
            gr.update(visible=files),
        )

    mode.change(_mode_toggle, inputs=[mode], outputs=[folder_box, f_model, f_draw, f_table])

    def on_run(hide_inv, auto_res, max_step, max_corr, probe_step, match_tol,
               m, folder_box_val, fm, fd, ft):
        if STATE["running"]:
            return [gr.update()] * len(OUTPUTS)
            
        err = None
        folder_to_use = None
        
        if m == "folder":
            if not folder_box_val or not folder_box_val.strip():
                err = "Укажите путь к папке."
            else:
                folder_to_use = Path(folder_box_val.strip())
                if not folder_to_use.exists():
                    err = f"Папка не существует: {folder_to_use}"
        else:
            if not (fm and fd and ft):
                err = "Прикрепите модель, чертёж и таблицу."
            elif str(fm).lower().endswith(".iam"):
                err = "Модель — сборка (.iam): используйте режим «Папка»."
            else:
                tmp = BASE_DIR / "gui_work" / __import__("datetime").datetime.now().strftime("%Y%m%d_%H%M%S")
                tmp.mkdir(parents=True, exist_ok=True)
                for src in (fm, fd, ft):
                    shutil.copy2(src, tmp / Path(str(src)).name)
                folder_to_use = tmp

        if err:
            # Возвращаем ошибку в кнопку запуска (или можно в отдельное поле)
            # Для простоты просто вернем обновления, но можно добавить алерт
            return (
                [gr.update(value="❌ " + err, variant="stop")]
                + [gr.update()] * (len(OUTPUTS) - 1)
            )

        STATE.update(
            running=True, buf=[], stage="Открытие Inventor", sub_stage="Инициализация",
            percent=0, sub_percent=0, total_probes=0, probes_done=0, 
            total_blocks=0, blocks_done=0, done=None, delivered=False,
            parsing_report=None,
            folder=str(folder_to_use),
            visible=not hide_inv,
            auto_resolve=auto_res,
            match_tol=match_tol,
        )

        run_cfg = {
            "max_step": float(max_step),
            "max_corr": int(max_corr),
            "probe_step": float(probe_step),
        }

        threading.Thread(target=_worker, args=(STATE, run_cfg), daemon=True).start()

        return (
            [
                gr.update(visible=False),  # run_btn
                gr.update(visible=True),   # stop_btn
                gr.update(value="Открытие Inventor"),
                gr.update(value="0%"),
                gr.update(value=0),
                gr.update(value=""),
                gr.update(value=[]),
                gr.update(value="<i>Ожидание…</i>"),
                gr.update(value="<i>Ожидание…</i>"),
                gr.update(value="<i>Ожидание…</i>"),
                gr.update(value="<i>Ожидание…</i>"),
                gr.update(visible=False),  # input_section
                gr.update(visible=True),   # run_section
                gr.update(visible=False),  # result_section
            ]
            + [gr.update(interactive=False) for _ in SETTINGS]
            + [gr.update(interactive=False) for _ in INPUTS]
        )

    def tick():
        st = STATE
        console_text = "".join(st["buf"])[-30000:]
        percent = _current_percent()
        sub_pct = _sub_percent()
        stage = st["stage"]
        sub_stage = st.get("sub_stage", "")
        
        stage_text = f"{stage}" + (f" → {sub_stage}" if sub_stage else "")
        main_pct_text = f"{percent}%"

        upd = [
            gr.update(),  # run_btn
            gr.update(),  # stop_btn
            gr.update(value=stage_text),
            gr.update(value=main_pct_text),
            gr.update(value=sub_pct),
            gr.update(value=console_text),
            gr.update(),  # files_out
            gr.update(),  # html_parse
            gr.update(),  # html_final
            gr.update(),  # html_parse_final
            gr.update(),  # html_params
            gr.update(),  # input_section
            gr.update(),  # run_section
            gr.update(),  # result_section
        ] + [gr.update()] * (len(SETTINGS) + len(INPUTS))

        # Показать отчёт о парсинге, как только он готов
        if st.get("parsing_report") and Path(st["parsing_report"]).exists():
            upd[7] = gr.update(value=Path(st["parsing_report"]).read_text(encoding="utf-8"))

        if st["done"] and not st["delivered"]:
            st["delivered"] = True
            done = st["done"]
            post = done.get("post")

            def _html(name):
                if post is None:
                    return "<i>нет</i>"
                p = post.reports_dir / name
                return p.read_text(encoding="utf-8") if p.exists() else "<i>нет</i>"

            if done["success"]:
                btn_text = "✅ Готово — запустить снова"
                btn_variant = "primary"
            else:
                btn_text = "❌ Ошибка — запустить снова"
                btn_variant = "stop"

            upd[0] = gr.update(value=btn_text, variant=btn_variant, visible=True, interactive=True)
            upd[1] = gr.update(visible=False)  # stop_btn
            upd[6] = gr.update(value=done["reports"] + done["final_files"])
            upd[8] = gr.update(value=_html("02_final_report.html"))
            upd[9] = gr.update(value=_html("03_parsing_final.html"))
            upd[10] = gr.update(value=_html("04_parameters_report.html"))
            
            # Переключаем видимость секций
            upd[11] = gr.update(visible=False)  # input_section скрыть
            upd[12] = gr.update(visible=True)   # run_section оставить (чтобы видеть лог) или скрыть? Оставим видимым
            upd[13] = gr.update(visible=True)   # result_section показать
            
            # Разблокировать настройки
            upd[14:14 + len(SETTINGS)] = [gr.update(interactive=True) for _ in SETTINGS]
            upd[14 + len(SETTINGS):] = [gr.update(interactive=True) for _ in INPUTS]

        return upd

    run_btn.click(on_run, inputs=SETTINGS + INPUTS, outputs=OUTPUTS)
    
    timer = gr.Timer(0.3)
    timer.tick(fn=tick, outputs=OUTPUTS)

if __name__ == "__main__":
    # ИСПРАВЛЕНИЕ 1 (продолжение): Передаем theme, css, head в launch()
    demo.launch(theme=theme, css=CSS, head=HEAD_JS)