# report_output.py
# -*- coding: utf-8 -*-

import csv
import datetime
import html
import logging
import re
from pathlib import Path


def sanitize_filename(value):
    s = str(value).strip()
    s = re.sub(r'[\\/:*?"<>|]+', "_", s)
    s = re.sub(r"\s+", " ", s)
    return s or "report"


def _hex_color(value):
    s = str(value).lstrip("#").upper()
    if len(s) == 3:
        s = "".join(ch * 2 for ch in s)
    return s


def _color_parts(color):
    """
    Возвращает (background_hex, foreground_hex) без '#'.
    """
    if not color:
        return None, None

    if isinstance(color, (tuple, list)):
        bg = _hex_color(color[0]) if len(color) > 0 and color[0] else None
        fg = _hex_color(color[1]) if len(color) > 1 and color[1] else None
    else:
        bg = _hex_color(color)
        fg = None

    return bg, fg


def _cell_value(value):
    if value is None:
        return ""
    if isinstance(value, (int, float, bool)):
        return value
    return str(value)


class ReportWriter:
    def __init__(self, base_dir, run_name=None, save_png=False):
        ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        self.dir = Path(base_dir) / "reports" / (run_name or ts)
        self.dir.mkdir(parents=True, exist_ok=True)
        self.save_png = save_png

        try:
            (self.dir.parent / "latest_report_dir.txt").write_text(
                str(self.dir),
                encoding="utf-8",
            )
        except Exception:
            pass

    def save_table(self, name, title, headers, rows, row_colors=None):
        safe = sanitize_filename(name)
        paths = []

        try:
            paths.append(self._save_csv(safe, headers, rows))
        except Exception:
            logging.exception("Не удалось сохранить CSV: %s", title)

        try:
            paths.append(self._save_html(safe, title, headers, rows, row_colors))
        except Exception:
            logging.exception("Не удалось сохранить HTML: %s", title)

        try:
            xlsx_path = self._save_xlsx(safe, title, headers, rows, row_colors)
            if xlsx_path:
                paths.append(xlsx_path)
        except Exception:
            logging.exception("Не удалось сохранить XLSX: %s", title)

        try:
            png_path = self._save_png(safe, title, headers, rows, row_colors)
            if png_path:
                paths.append(png_path)
        except Exception:
            logging.exception("Не удалось сохранить PNG: %s", title)

        if paths:
            logging.info(
                "Отчёт %s сохранён: %s",
                title,
                "; ".join(str(p) for p in paths),
            )
        else:
            logging.warning("Не удалось сохранить отчёт: %s", title)

        return paths

    def _save_csv(self, safe, headers, rows):
        path = self.dir / f"{safe}.csv"

        with path.open("w", encoding="utf-8-sig", newline="") as f:
            writer = csv.writer(f)
            writer.writerow([_cell_value(h) for h in headers])

            for row in rows:
                writer.writerow([_cell_value(x) for x in row])

        return path

    def _save_html(self, safe, title, headers, rows, row_colors=None):
        path = self.dir / f"{safe}.html"

        body = []
        body.append("<!DOCTYPE html>")
        body.append("<html>")
        body.append("<head>")
        body.append('<meta charset="utf-8">')
        body.append(f"<title>{html.escape(str(title))}</title>")
        body.append(
            """
<style>
body { font-family: Arial, sans-serif; margin: 16px; }
table { border-collapse: collapse; font-size: 13px; }
th, td { border: 1px solid #999; padding: 5px 8px; }
th { background: #d9d9d9; }
h2 { font-size: 18px; }
</style>
"""
        )
        body.append("</head>")
        body.append("<body>")
        body.append(f"<h2>{html.escape(str(title))}</h2>")
        body.append("<table>")

        header_cells = "".join(
            f"<th>{html.escape(str(h))}</th>" for h in headers
        )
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
                f"<td>{html.escape('' if x is None else str(x))}</td>"
                for x in row
            )

            body.append(f"<tr{style_attr}>{cells}</tr>")

        body.append("</table>")
        body.append("</body>")
        body.append("</html>")

        path.write_text("\n".join(body), encoding="utf-8")
        return path

    def _save_xlsx(self, safe, title, headers, rows, row_colors=None):
        try:
            from openpyxl import Workbook
            from openpyxl.styles import Font, PatternFill
            from openpyxl.utils import get_column_letter
        except Exception:
            logging.debug("openpyxl недоступен, XLSX не сохраняется")
            return None

        path = self.dir / f"{safe}.xlsx"

        wb = Workbook()
        ws = wb.active
        ws.title = sanitize_filename(title)[:31] or "Report"

        ws.append([_cell_value(h) for h in headers])

        header_fill = PatternFill(
            fill_type="solid",
            start_color="FFD9D9D9",
            end_color="FFD9D9D9",
        )

        for cell in ws[1]:
            cell.font = Font(bold=True)
            cell.fill = header_fill

        for row_idx, row in enumerate(rows, start=2):
            ws.append([_cell_value(x) for x in row])

            color = (
                row_colors[row_idx - 2]
                if row_colors and row_idx - 2 < len(row_colors)
                else None
            )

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
        return path

    def _save_png(self, safe, title, headers, rows, row_colors=None):
        if not self.save_png:
            return None

        try:
            import matplotlib

            matplotlib.use("Agg")

            import matplotlib.pyplot as plt
        except Exception:
            logging.debug("matplotlib недоступен, PNG не сохраняется")
            return None

        path = self.dir / f"{safe}.png"

        text_rows = [[str(x) for x in row] for row in rows]

        fig_height = max(2, len(text_rows) * 0.4 + 1.5)
        fig_width = max(8, len(headers) * 2)

        fig, ax = plt.subplots(figsize=(fig_width, fig_height))
        ax.axis("off")
        ax.set_title(str(title), loc="left")

        table = ax.table(
            cellText=text_rows,
            colLabels=[str(h) for h in headers],
            loc="center",
            cellLoc="left",
        )

        table.auto_set_font_size(False)
        table.set_fontsize(8)
        table.scale(1, 1.4)

        for (row_idx, col_idx), cell in table.get_celld().items():
            if row_idx == 0:
                cell.set_facecolor("#d9d9d9")
                cell.set_text_props(weight="bold")
            else:
                color = (
                    row_colors[row_idx - 1]
                    if row_colors and row_idx - 1 < len(row_colors)
                    else None
                )

                bg, fg = _color_parts(color)

                if bg:
                    cell.set_facecolor(f"#{bg}")

                if fg:
                    cell.set_text_props(color=f"#{fg}")

        fig.savefig(path, bbox_inches="tight", dpi=150)
        plt.close(fig)

        return path