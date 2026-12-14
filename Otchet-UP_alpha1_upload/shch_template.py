# -*- coding: utf-8 -*-
"""Шаблон файла ШЧ для отдела, который даёт штатную численность."""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.comments import Comment

import config as C


def make(path, month_label=""):
    wb = Workbook()
    fill = PatternFill("solid", fgColor="FFF2CC")
    head = Font(name="Arial", bold=True)
    for title, key, rows in [("ОП", "Группа", C.OP_ORDER),
                             ("КАТ", "Категория", [c for c in C.CAT_ORDER if c != "Итого"])]:
        ws = wb.active if title == "ОП" else wb.create_sheet(title)
        ws.title = title
        ws.append([key, "ШЧ"])
        for c in ws[1]:
            c.font = head
        for r in rows:
            ws.append([r, None])
            ws.cell(ws.max_row, 2).fill = fill
        ws.column_dimensions["A"].width = 32
        ws.column_dimensions["B"].width = 12
        ws["D1"] = f"Заполните жёлтые ячейки ШЧ {month_label}. Названия в столбце A не меняйте."
        ws["D1"].font = Font(name="Arial", italic=True)
        ws["B1"].comment = Comment("Штатная численность на дату отчёта, человек", "Отчёт УП")
    wb["КАТ"]["D2"] = "«Итого» программа посчитает сама: Основные + Вспомогательные + " \
                      "Водители + Машинисты + ЛР + РСС."
    wb.save(path)
    return path


if __name__ == "__main__":
    import sys
    print(make(sys.argv[1] if len(sys.argv) > 1 else "ШЧ.xlsx"))
