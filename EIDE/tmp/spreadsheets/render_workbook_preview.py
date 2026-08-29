from __future__ import annotations

import html
import textwrap
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


BOOK = Path("D:/desktop") / "\u5468\u671f\u4fe1\u53f7\u6d4b\u91cf\u53c2\u6570.xlsx"
PREVIEW = Path("outputs/periodic_signal_tests_20260801/workbook_preview.html")
SVG_DIR = Path("outputs/periodic_signal_tests_20260801/previews")


def rgb(color, fallback: str) -> str:
    if color is None or color.type != "rgb" or not color.rgb:
        return fallback
    value = color.rgb[-6:]
    return f"#{value}"


def sheet_html(ws) -> str:
    merged_anchor = {}
    merged_skip = set()
    for area in ws.merged_cells.ranges:
        merged_anchor[(area.min_row, area.min_col)] = (area.max_row - area.min_row + 1, area.max_col - area.min_col + 1)
        for row in range(area.min_row, area.max_row + 1):
            for col in range(area.min_col, area.max_col + 1):
                if (row, col) != (area.min_row, area.min_col):
                    merged_skip.add((row, col))

    parts = [f"<section><h2>{html.escape(ws.title)}</h2><div class='scroll'><table>"]
    for row in range(1, ws.max_row + 1):
        parts.append("<tr>")
        for col in range(1, ws.max_column + 1):
            if (row, col) in merged_skip:
                continue
            cell = ws.cell(row, col)
            rowspan, colspan = merged_anchor.get((row, col), (1, 1))
            fill = rgb(cell.fill.fgColor, "#ffffff") if cell.fill.fill_type == "solid" else "#ffffff"
            font_color = rgb(cell.font.color, "#1f1f1f")
            align = cell.alignment.horizontal or "center"
            weight = "700" if cell.font.bold else "400"
            value = "" if cell.value is None else str(cell.value)
            style = f"background:{fill};color:{font_color};text-align:{align};font-weight:{weight};"
            parts.append(
                f"<td rowspan='{rowspan}' colspan='{colspan}' style='{style}'>{html.escape(value)}</td>"
            )
        parts.append("</tr>")
    parts.append("</table></div></section>")
    return "".join(parts)


def sheet_svg(ws, output: Path) -> None:
    col_widths = []
    for col in range(1, ws.max_column + 1):
        letter = get_column_letter(col)
        width = ws.column_dimensions[letter].width or 13
        col_widths.append(max(70, min(260, int(width * 7.3))))
    row_heights = []
    for row in range(1, ws.max_row + 1):
        height = ws.row_dimensions[row].height or 22
        row_heights.append(max(28, int(height * 1.35)))
    x_positions = [20]
    for width in col_widths:
        x_positions.append(x_positions[-1] + width)
    y_positions = [50]
    for height in row_heights:
        y_positions.append(y_positions[-1] + height)

    merged_anchor = {}
    merged_skip = set()
    for area in ws.merged_cells.ranges:
        merged_anchor[(area.min_row, area.min_col)] = (area.max_row, area.max_col)
        for row in range(area.min_row, area.max_row + 1):
            for col in range(area.min_col, area.max_col + 1):
                if (row, col) != (area.min_row, area.min_col):
                    merged_skip.add((row, col))

    width = x_positions[-1] + 20
    height = y_positions[-1] + 20
    parts = [
        f"<svg xmlns='http://www.w3.org/2000/svg' width='{width}' height='{height}' viewBox='0 0 {width} {height}'>",
        "<rect width='100%' height='100%' fill='#f3f6fa'/>",
        f"<text x='20' y='32' font-family='Microsoft YaHei' font-size='18' font-weight='700' fill='#0f3757'>{html.escape(ws.title)}</text>",
    ]
    for row in range(1, ws.max_row + 1):
        for col in range(1, ws.max_column + 1):
            if (row, col) in merged_skip:
                continue
            cell = ws.cell(row, col)
            end_row, end_col = merged_anchor.get((row, col), (row, col))
            x = x_positions[col - 1]
            y = y_positions[row - 1]
            cell_width = x_positions[end_col] - x
            cell_height = y_positions[end_row] - y
            fill = rgb(cell.fill.fgColor, "#ffffff") if cell.fill.fill_type == "solid" else "#ffffff"
            font_color = rgb(cell.font.color, "#1f1f1f")
            parts.append(
                f"<rect x='{x}' y='{y}' width='{cell_width}' height='{cell_height}' fill='{fill}' stroke='#d9e2f3' stroke-width='1'/>"
            )
            value = "" if cell.value is None else str(cell.value)
            if not value:
                continue
            char_limit = max(5, int((cell_width - 12) / 12))
            lines = textwrap.wrap(value, width=char_limit, break_long_words=True, break_on_hyphens=False)[:3]
            align = cell.alignment.horizontal or "center"
            if align == "left":
                text_x = x + 7
                anchor = "start"
            else:
                text_x = x + cell_width / 2
                anchor = "middle"
            font_size = 12 if row != 1 else 18
            line_height = font_size + 3
            first_y = y + max(font_size + 4, (cell_height - len(lines) * line_height) / 2 + font_size)
            weight = "700" if cell.font.bold else "400"
            parts.append(
                f"<text x='{text_x}' y='{first_y}' text-anchor='{anchor}' font-family='Microsoft YaHei' font-size='{font_size}' font-weight='{weight}' fill='{font_color}'>"
            )
            for index, line in enumerate(lines):
                dy = 0 if index == 0 else line_height
                parts.append(f"<tspan x='{text_x}' dy='{dy}'>{html.escape(line)}</tspan>")
            parts.append("</text>")
    parts.append("</svg>")
    output.write_text("".join(parts), encoding="utf-8")


def main() -> None:
    workbook = load_workbook(BOOK, data_only=False)
    body = "".join(sheet_html(sheet) for sheet in workbook.worksheets)
    document = f"""<!doctype html>
<html lang='zh-CN'>
<head><meta charset='utf-8'><title>工作簿预览</title>
<style>
body{{font-family:'Microsoft YaHei',sans-serif;background:#f3f6fa;margin:24px;color:#1f1f1f}}
section{{background:#fff;margin:0 0 28px;padding:18px;border-radius:10px;box-shadow:0 2px 10px #0001}}
h2{{margin:0 0 12px;color:#0f3757}}
.scroll{{overflow:auto;border:1px solid #d9e2f3}}
table{{border-collapse:collapse;white-space:nowrap;font-size:12px}}
td{{border:1px solid #d9e2f3;padding:7px 10px;min-width:72px;max-width:340px;white-space:normal;vertical-align:middle}}
</style></head><body>{body}</body></html>"""
    PREVIEW.parent.mkdir(parents=True, exist_ok=True)
    PREVIEW.write_text(document, encoding="utf-8")
    SVG_DIR.mkdir(parents=True, exist_ok=True)
    for index, sheet in enumerate(workbook.worksheets, 1):
        sheet_svg(sheet, SVG_DIR / f"sheet_{index}.svg")
    print(PREVIEW.resolve())


if __name__ == "__main__":
    main()
