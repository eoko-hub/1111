# -*- coding: utf-8 -*-
"""生成“按部门汇总”示例付款表：单工作表、首行为列名，数据用于手算验收。"""
import os
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

TARGET = os.path.join(os.path.dirname(os.path.abspath(__file__)), "付款表.xlsx")

ROWS = [
    ["P001", 1200.50, "财务部"],
    ["P002", 800, "财务部"],
    ["P003", None, "财务部"],
    ["P004", 350, "行政部"],
    ["P005", "待确认", "行政部"],
    ["P006", -50, " 行政部 "],
    ["P007", 100, None],
    [None, None, None],
    ["P008", 0, "行政部"],
    ["P009", None, "采购部"],
]


def main():
    book = Workbook()
    sheet = book.active
    sheet.title = "部门付款"
    sheet.append(["流水号", "实付金额", "部门"])
    for cell in sheet[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="EDF1F6")
        cell.alignment = Alignment(horizontal="center")
    for index, row in enumerate(ROWS, start=2):
        sheet.cell(row=index, column=1, value=row[0])
        sheet.cell(row=index, column=2, value=row[1]).number_format = "0.00"
        department = sheet.cell(row=index, column=3, value=row[2])
        if isinstance(row[2], str) and row[2] != row[2].strip():
            department.alignment = Alignment(horizontal="left")
        if row[0] is None and row[1] is None and row[2] is None:
            for column in range(1, 4):
                sheet.cell(row=index, column=column, value=None)
    sheet.column_dimensions["A"].width = 12
    sheet.column_dimensions["B"].width = 14
    sheet.column_dimensions["C"].width = 16
    book.save(TARGET)
    print("wrote " + TARGET)


if __name__ == "__main__":
    main()
