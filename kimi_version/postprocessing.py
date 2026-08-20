# postprocessing.py
# -*- coding: utf-8 -*-

"""
Postprocessing:
- чекпоинты;
- события;
- цветные HTML/XLSX отчёты;
- отчёт о парсинге/сопоставлении;
- финальный отчёт по решению.
"""

from __future__ import annotations

import datetime
import json
import logging
import re
from pathlib import Path
from typing import Any


# ============================================================
# Colors / labels
# ============================================================

PARSE_STATUS_LABELS = {
    "ok": "OK",
    "skipped_service": "Служебная строка",
    "skipped_roughness": "Шероховатость",
    "invalid_old": "Не распознано 'было'",
    "invalid_new": "Не распознано 'стало'",
    "not_processed": "Не обработано",
}

PARSE_STATUS_COLORS = {
    "ok": "#FFFFFF",
    "skipped_service": "#D9D9D9",
    "skipped_roughness": "#D9D9D9",
    "invalid_old": "#FFC7CE",
    "invalid_new": "#FFC7CE",
    "not_processed": "#FFFFFF",
}

MATCH_STATUS_LABELS = {
    "matched_exact_view": "Найдено в виде",
    "matched_fallback": "Найдено без вида",
    "ambiguous_resolved": "Неоднозначность решена",
    "unresolved": "Неоднозначность не решена",
    "not_found": "Не найдено",
    "skipped_invalid": "Пропущено (служебная строка)",
    "not_processed": "Не обработано",
}

MATCH_STATUS_COLORS = {
    "matched_exact_view": "#C6EFCE",
    "matched_fallback": "#E2EFDA",
    "ambiguous_resolved": "#FFEB9C",
    "unresolved": "#FFC7CE",
    "not_found": ("#C00000", "#FFFFFF"),
    "skipped_invalid": "#D9D9D9",
    "not_processed": "#FFFFFF",
}

FINAL_STATUS_COLORS = {
    "Попал в центр": "#C6EFCE",
    "В диапазоне": "#FFEB9C",
    "Вне диапазона": "#FFC7CE",
    "Размер потерян": "#D9D9D9",
    "Неуправляемый": "#F4B084",
    "Нет результата": "#D9D9D9",
}

FAILURE_LABELS = {
    "no_influence": "Не найдены влияющие параметры",
    "model_break": "Найдены влияющие параметры: модель ломается",
    "drawing_break": "Найдены влияющие параметры: чертёж ломается",
    "conflict": "Найдены влияющие параметры: противоречие с другими размерами",
}

FAILURE_COLORS = {
    "no_influence": ("#C00000", "#FFFFFF"),   # красный
    "model_break": "#F79646",                 # оранжевый
    "drawing_break": "#F49AC1",               # розовый
    "conflict": ("#8B4513", "#FFFFFF"),       # коричневый
}


# ============================================================
# Helpers
# ============================================================

def _hex_color(value: Any) -> str | None:
    if not value:
        return None

    s = str(value).strip().lstrip("#")

    if len(s) == 3:
        s = "".join(ch * 2 for ch in s)

    if re.fullmatch(r"[0-9A-Fa-f]{6}", s):
        return s.upper()

    return None


def _color_parts(color: Any) -> tuple[str | None, str | None]:
    if color is None:
        return None, None

    if isinstance(color, (tuple, list)):
        bg = _hex_color(color[0]) if len(color) > 0 and color[0] else None
        fg = _hex_color(color[1]) if len(color) > 1 and color[1] else None
    else:
        bg = _hex_color(color)
        fg = None

    return bg, fg


def _cell(value: Any) -> Any:
    if value is None:
        return ""
    return value


def _sanitize_sheet_title(value: Any) -> str:
    s = str(value)
    s = re.sub(r"[\\/:*?\[\]]", "_", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s[:31] or "Report"


def _save_html_table(
    path: Path,
    title: str,
    headers: list[str],
    rows: list[list[Any]],
    row_colors: list[Any] | None = None,
) -> None:
    import html

    body: list[str] = []

    body.append("<!doctype html>")
    body.append('<html lang="ru">')
    body.append("<head>")
    body.append('<meta charset="utf-8">')
    body.append(f"<title>{html.escape(title)}</title>")
    body.append(
        """
<style>
body { font-family: Arial, sans-serif; margin: 16px; }
table { border-collapse: collapse; width: 100%; }
th, td { border: 1px solid #999; padding: 4px 6px; font-size: 12px; }
th { background: #D9D9D9; }
</style>
"""
    )
    body.append("</head>")
    body.append("<body>")
    body.append(f"<h2>{html.escape(title)}</h2>")
    body.append("<table>")

    header_cells = "".join(f"<th>{html.escape(str(h))}</th>" for h in headers)
    body.append(f"<tr>{header_cells}</tr>")

    for idx, row in enumerate(rows):
        color = row_colors[idx] if row_colors and idx < len(row_colors) else None
        bg, fg = _color_parts(color)

        style = ""

        if bg:
            style += f"background:#{bg};"

        if fg:
            style += f"color:#{fg};"

        style_attr = f' style="{style}"' if style else ""

        cells = "".join(
            f"<td{style_attr}>{html.escape(str('' if x is None else x))}</td>"
            for x in row
        )

        body.append(f"<tr{style_attr}>{cells}</tr>")

    body.append("</table>")
    body.append("</body>")
    body.append("</html>")

    path.write_text("\n".join(body), encoding="utf-8")


def _save_xlsx_table(
    path: Path,
    title: str,
    headers: list[str],
    rows: list[list[Any]],
    row_colors: list[Any] | None = None,
) -> bool:
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill
        from openpyxl.utils import get_column_letter
    except Exception:
        logging.warning("openpyxl не установлен, XLSX отчёт не сохранён")
        return False

    wb = Workbook()
    ws = wb.active
    ws.title = _sanitize_sheet_title(title)

    ws.append([str(h) for h in headers])

    header_fill = PatternFill(
        fill_type="solid",
        start_color="FFD9D9D9",
        end_color="FFD9D9D9",
    )

    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = header_fill

    for row_idx, row in enumerate(rows, start=2):
        ws.append([_cell(x) for x in row])

        color = row_colors[row_idx - 2] if row_colors and row_idx - 2 < len(row_colors) else None
        bg, fg = _color_parts(color)

        if bg:
            fill = PatternFill(
                fill_type="solid",
                start_color=f"FF{bg}",
                end_color=f"FF{bg}",
            )

            for cell in ws[row_idx]:
                cell.fill = fill

        if fg:
            font = Font(color=f"FF{fg}")

            for cell in ws[row_idx]:
                cell.font = font

    for col_idx, header in enumerate(headers, start=1):
        max_len = len(str(header))

        for row in rows:
            if col_idx - 1 < len(row):
                max_len = max(max_len, len(str(row[col_idx - 1])))

        width = min(80, max(10, max_len + 2))
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    wb.save(path)
    return True




# ============================================================
# Postprocessor
# ============================================================

class Postprocessor:
    def __init__(self, work_dir: str | Path) -> None:
        self.work_dir = Path(work_dir)
        self.reports_dir = self.work_dir / "reports"
        self.checkpoints_dir = self.work_dir / "checkpoints"

        self.reports_dir.mkdir(parents=True, exist_ok=True)
        self.checkpoints_dir.mkdir(parents=True, exist_ok=True)

        self.events_path = self.reports_dir / "events.jsonl"



    def _build_parameters_report(
        self,
        pre: Any,
        result: Any,
    ) -> tuple[list[str], list[list[Any]], list[Any]]:
        headers = ["Параметр", "Статус", "Причина", "Базовое значение", "Единица"]

        status_colors = {
            "active": "#FFFFFF",
            "frozen": "#D9D9D9",
            "blacklisted": "#FFC7CE",
        }

        rows: list[list[Any]] = []
        colors: list[Any] = []

        for p in getattr(pre, "parameters", []):
            status = getattr(result, "parameter_statuses", {}).get(p.name, p.status)

            rows.append([
                p.name,
                status,
                getattr(p, "status_reason", "") or "",
                round(float(p.baseline_value), 6),
                p.unit,
            ])
            colors.append(status_colors.get(status, "#FFFFFF"))

        return headers, rows, colors
    # --------------------------------------------------------
    # events
    # --------------------------------------------------------

    def event(self, stage: str, payload: dict | None = None) -> None:
        item = {
            "timestamp": datetime.datetime.now().isoformat(),
            "stage": stage,
            "payload": payload or {},
        }

        try:
            with self.events_path.open("a", encoding="utf-8") as f:
                f.write(json.dumps(item, ensure_ascii=False) + "\n")
        except Exception:
            logging.exception("Не удалось записать событие %s", stage)

    # --------------------------------------------------------
    # checkpoints
    # --------------------------------------------------------

    def save_checkpoint(
        self,
        tag: str,
        session: Any,
        pre: Any | None = None,
    ) -> None:
        try:
            cp_part, cp_drawing = session.save_checkpoint(tag, self.checkpoints_dir)

            meta = {
                "tag": tag,
                "timestamp": datetime.datetime.now().isoformat(),
                "part": str(cp_part),
                "drawing": str(cp_drawing),
                "rebuild_count": getattr(session, "rebuild_count", 0),
            }

            if pre is not None:
                meta["targets_count"] = len(pre.targets)
                meta["parameters_count"] = len(pre.parameters)

            (self.checkpoints_dir / f"{tag}.json").write_text(
                json.dumps(meta, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )

            self.event("checkpoint", {"tag": tag})
        except Exception:
            logging.exception("Не удалось сохранить чекпоинт %s", tag)

    # --------------------------------------------------------
    # table saving
    # --------------------------------------------------------

    def _save_table(
        self,
        name: str,
        title: str,
        headers: list[str],
        rows: list[list[Any]],
        row_colors: list[Any] | None = None,
    ) -> None:
        html_path = self.reports_dir / f"{name}.html"
        xlsx_path = self.reports_dir / f"{name}.xlsx"

        try:
            _save_html_table(html_path, title, headers, rows, row_colors)
        except Exception:
            logging.exception("Не удалось сохранить HTML отчёт %s", name)

        try:
            _save_xlsx_table(xlsx_path, title, headers, rows, row_colors)
        except Exception:
            logging.exception("Не удалось сохранить XLSX отчёт %s", name)

        self.event("report_saved", {"name": name})

    # --------------------------------------------------------
    # parsing / matching report
    # --------------------------------------------------------

    def _build_parsing_report(
        self,
        pre: Any,
        include_final: bool = False,
    ) -> tuple[list[str], list[list[Any]], list[Any]]:
        headers = [
            "Строка Excel",
            "Вид из таблицы",
            "Было (текст)",
            "Стало (текст)",
            "Номинал было",
            "Номинал стало",
            "Диапазон",
            "Найденный размер",
            "Лист",
            "Вид на чертеже",
            "Текущее значение",
            "Прямой параметр",
            "Статус",
        ]

        if include_final:
            headers.extend([
                "Факт после решения",
                "Статус решения",
            ])

        rows: list[list[Any]] = []
        colors: list[Any] = []

        match_by_index = {
            m.table_index: m
            for m in getattr(pre, "match_results", [])
        }

        target_by_excel_row = {
            t.table_row: t
            for t in getattr(pre, "targets", [])
        }

        for table_index, table_row in enumerate(getattr(pre, "table_rows", [])):
            match = match_by_index.get(table_index)

            parse_status = getattr(table_row, "parse_status", "ok")

            if match is not None:
                status = match.status
                if status == "skipped_invalid" and parse_status != "ok":
                    status = parse_status
            else:
                status = parse_status

            if status == "ok":
                status = "not_processed"

            label = MATCH_STATUS_LABELS.get(status)
            if label is None:
                label = PARSE_STATUS_LABELS.get(status, status)

            color = MATCH_STATUS_COLORS.get(status)
            if color is None:
                color = PARSE_STATUS_COLORS.get(status, "#FFFFFF")

            drawing_text = ""
            drawing_sheet = ""
            drawing_view = ""
            current_value = ""

            if (
                match is not None
                and match.drawing_index is not None
                and 0 <= match.drawing_index < len(getattr(pre, "drawing_dimensions", []))
            ):
                dim = pre.drawing_dimensions[match.drawing_index]
                drawing_text = dim.text
                drawing_sheet = dim.sheet
                drawing_view = dim.view_name
                current_value = dim.value

            target = target_by_excel_row.get(table_row.row)

            direct_parameter = ""
            final_value = ""
            final_status = ""

            if target is not None:
                direct_parameter = getattr(target, "direct_parameter", "") or ""
                final_value = target.final_value
                final_status = target.status

            range_text = ""
            if table_row.new.has_range or table_row.has_explicit_range:
                if table_row.new.min_value is not None and table_row.new.max_value is not None:
                    range_text = (
                        f"{table_row.new.min_value:.6g} ... {table_row.new.max_value:.6g}"
                    )

            row = [
                table_row.row,
                table_row.view_name,
                table_row.raw_old,
                table_row.raw_new,
                table_row.old.nominal,
                table_row.new.nominal,
                range_text,
                drawing_text,
                drawing_sheet,
                drawing_view,
                current_value,
                direct_parameter,
                label,
            ]

            if include_final:
                row.extend([final_value, final_status])

            rows.append(row)
            colors.append(color)

        return headers, rows, colors

    # --------------------------------------------------------
    # final report
    # --------------------------------------------------------

    def _build_final_report(
        self,
        pre: Any,
        result: Any,
    ) -> tuple[list[str], list[list[Any]], list[Any]]:
        headers = [
            "Строка Excel",
            "Размер",
            "Лист",
            "Вид",
            "Исходное",
            "Цель",
            "Диапазон",
            "Факт",
            "Ошибка",
            "Прямой параметр",
            "Статус",
        ]

        rows: list[list[Any]] = []
        colors: list[Any] = []

        for target in getattr(pre, "targets", []):
            low = float(target.target_min)
            high = float(target.target_max)
            has_range = bool(target.has_explicit_range)
            range_text = f"{low:.6g} ... {high:.6g}" if has_range else ""
            final_value = target.final_value
            direct = getattr(target, "direct_parameter", "") or ""
            category = getattr(target, "failure_category", "") or ""

            def failure_or_default() -> tuple[str, Any]:
                if category:
                    return (
                        FAILURE_LABELS.get(category, "Вне диапазона"),
                        FAILURE_COLORS.get(category, "#FFC7CE"),
                    )
                return "Вне диапазона", "#FFC7CE"

            if final_value is None:
                error = None
                if target.status == "orphaned":
                    label = "Размер потерян"
                    color = FINAL_STATUS_COLORS[label]
                elif category:
                    label, color = failure_or_default()
                else:
                    label = "Нет результата"
                    color = "#D9D9D9"
            else:
                final_value = float(final_value)
                error = abs(final_value - float(target.target_value))

                if has_range:
                    if low <= final_value <= high:
                        if error <= 0.1:
                            label, color = "Попал в центр", "#C6EFCE"
                        else:
                            label, color = "В диапазоне", "#FFEB9C"
                    else:
                        label, color = failure_or_default()
                else:
                    # Без явного диапазона: зелёный только при ошибке <= 0.1
                    if error <= 0.1:
                        label, color = "Попал в центр", "#C6EFCE"
                    else:
                        label, color = failure_or_default()

            rows.append([
                target.table_row,
                target.text,
                target.sheet,
                target.view_name,
                target.current_value,
                target.target_value,
                range_text,
                final_value,
                error,
                direct,
                label,
            ])
            colors.append(color)

        return headers, rows, colors

    # --------------------------------------------------------
    # reports
    # --------------------------------------------------------

    def save_preprocess_report(self, pre: Any) -> None:
        headers, rows, colors = self._build_parsing_report(pre, include_final=False)

        self._save_table(
            "01_parsing_report",
            "Отчёт о парсинге и сопоставлении таблицы",
            headers,
            rows,
            colors,
        )

        self.event("preprocess_report_saved")

    def finalize(
        self,
        pre: Any,
        session: Any,
        result: Any,
    ) -> None:
        # Финальный отчёт по решению
        headers, rows, colors = self._build_final_report(pre, result)

        self._save_table(
            "02_final_report",
            "Финальный отчёт по размерам",
            headers,
            rows,
            colors,
        )

        # Финальный парсинг/сопоставление уже с результатом решения
        headers, rows, colors = self._build_parsing_report(pre, include_final=True)

        self._save_table(
            "03_parsing_final",
            "Парсинг и сопоставление после решения",
            headers,
            rows,
            colors,
        )

        headers, rows, colors = self._build_parameters_report(pre, result)

        self._save_table(
            "04_parameters_report",
            "Статусы параметров модели",
            headers,
            rows,
            colors,
        )

        summary = {
            "timestamp": datetime.datetime.now().isoformat(),
            "success": bool(getattr(result, "success", False)),
            "rebuild_count": int(getattr(result, "rebuild_count", 0)),
            "messages": list(getattr(result, "messages", [])),
            "parameter_statuses": dict(getattr(result, "parameter_statuses", {})),
            "target_statuses": list(getattr(result, "target_statuses", [])),
            "deltas": dict(getattr(result, "deltas", {})),
        }

        (self.reports_dir / "final_report.json").write_text(
            json.dumps(summary, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

        self.event("finalize", {"success": summary["success"]})

        # Console summary по финальному отчёту
        counts: dict[str, int] = {}

        for row in rows:
            # rows here are parsing_final rows; better use final report rows
            pass

        final_headers, final_rows, final_colors = self._build_final_report(pre, result)

        counts = {}

        for row in final_rows:
            status = str(row[-1])
            counts[status] = counts.get(status, 0) + 1

        print("Итог по целевым размерам:")

        for status, count in sorted(counts.items()):
            print(f"  {status}: {count}")

        print("Отчёты:", self.reports_dir)
        print("Чекпоинты:", self.checkpoints_dir)