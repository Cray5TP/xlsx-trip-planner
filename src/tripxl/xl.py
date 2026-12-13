"""Small openpyxl styling helpers for custom sheets (title bar, note strip, table header, input cells).

The main builder (kit.py) uses xlsxwriter; these helpers are for people who post-process
a workbook with openpyxl and want the same look. `gsearch` is shared with the builder.
"""
from urllib.parse import quote

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

FONT = "Calibri"
NAVY, BLUE, NOTE, YELLOW, LINK = "1F4E79", "2F5597", "F2F2F2", "FFF2CC", "0563C1"
THIN = Side(style="thin", color="D9D9D9")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def gsearch(q: str) -> str:
    return "https://www.google.com/maps/search/?api=1&query=" + quote(q)


def gdir(points: list[str], mode: str = "walking") -> str:
    url = f"https://www.google.com/maps/dir/?api=1&origin={quote(points[0])}&destination={quote(points[-1])}&travelmode={mode}"
    return url + (f"&waypoints={quote('|'.join(points[1:-1]))}" if len(points) > 2 else "")


def bar(ws, row: int, text: str, cols: int, color: str = NAVY, size: int = 15, height: int = 30, font: str = FONT) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=cols)
    c = ws.cell(row, 1, text)
    c.font = Font(name=font, size=size, bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=color)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = height


def note(ws, row: int, text: str, cols: int, fill: str = NOTE, font: str = FONT) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=cols)
    c = ws.cell(row, 1, text)
    c.font = Font(name=font, size=9, color="404040")
    c.fill = PatternFill("solid", fgColor=fill)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    ws.row_dimensions[row].height = 32


def head(ws, row: int, labels: list[str], color: str = BLUE, font: str = FONT) -> None:
    for i, label in enumerate(labels, 1):
        c = ws.cell(row, i, label)
        c.font = Font(name=font, size=9, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=color)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BOX
    ws.row_dimensions[row].height = 24


def put(ws, row: int, values: list, links: dict | None = None, inputs: tuple = (), fmt: dict | None = None, font: str = FONT) -> None:
    """Write one row. links={col: url} makes a blue link, inputs=cols with a yellow fill, fmt={col: number format}."""
    for i, v in enumerate(values, 1):
        c = ws.cell(row, i, v)
        c.font = Font(name=font, size=10)
        c.alignment = Alignment(vertical="center", wrap_text=True)
        c.border = BOX
        if links and i in links:
            c.hyperlink = links[i]
            c.font = Font(name=font, size=10, bold=True, color=LINK, underline="single")
            c.alignment = Alignment(horizontal="center", vertical="center")
        if i in inputs:
            c.fill = PatternFill("solid", fgColor=YELLOW)
        if fmt and i in fmt:
            c.number_format = fmt[i]
    ws.row_dimensions[row].height = 30


def widths(ws, ws_widths: list[int]) -> None:
    for i, w in enumerate(ws_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def choice(ws, cells: str, options: list[str]) -> None:
    dv = DataValidation(type="list", formula1='"' + ",".join(options) + '"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(cells)
