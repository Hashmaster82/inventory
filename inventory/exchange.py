import json
from datetime import date
from pathlib import Path

from .models import ASSETS, FIELDS


def legacy(folder):
    def read(name, kind, required=False):
        path = Path(folder) / (name + ".json")
        if not path.exists() and not required:
            return kind()
        value = json.loads(path.read_text("utf-8-sig"))
        if not isinstance(value, kind):
            raise ValueError("Некорректная структура " + path.name)
        return value

    return dict(
        rows=read("inventory", list, True),
        types=read("equipment_types", list),
        employees=read("sotrudniki", list),
        history=read("history", dict),
        legacy=True,
    )


def spreadsheet(path):
    from openpyxl import load_workbook

    book = load_workbook(path, read_only=True)
    try:
        rows = book.active.values
        labels = {v: k for k, v in FIELDS.items()}
        keys = [labels.get(str(c).strip(), str(c).strip()) for c in next(rows, ())]
        if not {"equipment_type", "serial_number"} <= set(keys) or len(keys) != len(set(keys)):
            raise ValueError("Проверьте заголовки Excel. Обязательны Тип и Серийный номер")
        return [
            {
                k: v if isinstance(v, date) else str(v)
                for k, v in zip(keys, row)
                if v is not None and k in FIELDS
            }
            for row in rows
            if any(v is not None for v in row)
        ]
    finally:
        book.close()


def excel(path, headers, rows):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter

    book = Workbook()
    sheet = book.active
    for r, values in enumerate([headers, *rows], 1):
        for c, value in enumerate(values, 1):
            if len(str(value)) > 32767:
                raise ValueError("Текст превышает лимит Excel")
            cell = sheet.cell(r, c, str(value))
            cell.data_type = "s"
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    for i, title in enumerate(headers, 1):
        sheet.column_dimensions[get_column_letter(i)].width = max(20, len(title) + 5)
    book.save(path)


def pdf(path, title, headers, rows):
    from fpdf import FPDF
    from fpdf.enums import MethodReturnValue

    doc = FPDF(orientation="L")
    doc.add_font("Chakra", fname=str(ASSETS / "fonts/ChakraPetch-Regular.ttf"))
    doc.set_font("Chakra", size=9)
    width = doc.epw / len(headers)

    def page():
        doc.add_page()
        doc.cell(0, 9, title + "   /   " + str(doc.page_no()), new_x="LMARGIN", new_y="NEXT")

    def draw(row, head=False):
        cells = [
            doc.multi_cell(width, 5, str(v), dry_run=True, output=MethodReturnValue.LINES) or [""]
            for v in row
        ]
        for i in range(max(map(len, cells))):
            if doc.will_page_break(5):
                page()
                if not head:
                    draw(headers, True)
            doc.set_fill_color(*((208, 228, 244) if head else (245, 247, 250)))
            for lines in cells:
                doc.cell(width, 5, lines[i] if i < len(lines) else "", fill=True)
            doc.ln(5)
        doc.ln(1)

    page()
    draw(headers, True)
    for row in rows:
        draw(row)
    doc.output(path)
