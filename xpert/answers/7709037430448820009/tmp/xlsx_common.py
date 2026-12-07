#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# 共享 xlsx 生成助手：标题行/表头样式/列宽/百分比口径
from openpyxl.styles import Font, Alignment, PatternFill

HDR_FILL = PatternFill("solid", fgColor="D9E1F2")
TITLE_FONT = Font(bold=True, size=12)
HDR_FONT = Font(bold=True)
WRAP = Alignment(wrap_text=True, vertical="top")


def style_header(ws, row, ncol):
    for c in range(1, ncol + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = HDR_FONT
        cell.fill = HDR_FILL
        cell.alignment = WRAP


def autowidth(ws, widths):
    from openpyxl.utils import get_column_letter
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def write_title(ws, text, ncol):
    ws.cell(row=1, column=1, value=text).font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)


def pct(a, b):
    return f"{a}/{b}={a/b*100:.1f}%"


def wrap_all(ws, min_row=2):
    for row in ws.iter_rows(min_row=min_row):
        for c in row:
            c.alignment = WRAP
