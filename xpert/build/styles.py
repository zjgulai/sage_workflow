# -*- coding: utf-8 -*-
"""商务蓝财务工作簿样式与通用写入工具。"""
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

CN_FONT = "微软雅黑"
EN_FONT = "Arial"
SIZE = 10

# 配色（商务蓝）
HEADER_BG = "006185"   # 一级标题/大标题
SECOND_BG = "049FD7"   # 二级表头
LIGHT_BG = "D9F3FD"    # 浅蓝信息区
WARN_BG = "FCE4D6"     # 触发/例外（浅橙，语义警示，非红绿）
PASS_BG = "E2EFDA"     # 通过（浅绿底，仅语义状态；字体仍黑色）
GREY_LINE = "BFBFBF"
INPUT_BLUE = "0000FF"  # 输入项字体
LINK_GREEN = "008000"  # 跨表引用字体
AUX_GREY = "808080"

thin = Side(style="thin", color=GREY_LINE)
med = Side(style="medium", color=HEADER_BG)
box = Border(left=thin, right=thin, top=thin, bottom=thin)
top_bd = Border(top=thin)
final_bd = Border(top=thin, bottom=Side(style="double", color="404040"))

FILL_HEADER = PatternFill("solid", fgColor=HEADER_BG)
FILL_SECOND = PatternFill("solid", fgColor=SECOND_BG)
FILL_LIGHT = PatternFill("solid", fgColor=LIGHT_BG)
FILL_WARN = PatternFill("solid", fgColor=WARN_BG)
FILL_PASS = PatternFill("solid", fgColor=PASS_BG)

def f_title(sz=14):
    return Font(name=CN_FONT, size=sz, bold=True, color="FFFFFF")
def f_hdr():
    return Font(name=CN_FONT, size=SIZE, bold=True, color="FFFFFF")
def f_normal(bold=False, color="000000", italic=False):
    return Font(name=CN_FONT, size=SIZE, bold=bold, color=color, italic=italic)
def f_input():
    return Font(name=CN_FONT, size=SIZE, color=INPUT_BLUE)
def f_link():
    return Font(name=CN_FONT, size=SIZE, color=LINK_GREEN)
def f_aux():
    return Font(name=CN_FONT, size=SIZE, color=AUX_GREY, italic=True)

ALIGN_C = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_L = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_R = Alignment(horizontal="right", vertical="center", wrap_text=True)

FMT_INT = '#,##0;(#,##0);"-"'
FMT_2 = '#,##0.00;(#,##0.00);"-"'
FMT_3 = '#,##0.000;(#,##0.000);"-"'
FMT_PCT = '0.0%'
FMT_PCT2 = '0.00%'

def title_block(ws, text, ncols, row=1, sub=None):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1, value=text)
    c.fill = FILL_HEADER; c.font = f_title(); c.alignment = ALIGN_L
    ws.row_dimensions[row].height = 26
    if sub:
        ws.merge_cells(start_row=row+1, start_column=1, end_row=row+1, end_column=ncols)
        s = ws.cell(row=row+1, column=1, value=sub)
        s.font = f_aux(); s.alignment = ALIGN_L
        ws.row_dimensions[row+1].height = 18

def section(ws, row, ncols, text, fill=FILL_SECOND):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1, value=text)
    c.fill = fill; c.font = f_hdr(); c.alignment = ALIGN_L
    ws.row_dimensions[row].height = 20

def header_row(ws, row, headers, widths=None):
    for j, h in enumerate(headers, start=1):
        c = ws.cell(row=row, column=j, value=h)
        c.fill = FILL_SECOND; c.font = f_hdr(); c.alignment = ALIGN_C; c.border = box
    ws.row_dimensions[row].height = 30
    if widths:
        for j, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(j)].width = w

def put(ws, row, col, value, font=None, align=ALIGN_C, fmt=None, fill=None, border=box):
    c = ws.cell(row=row, column=col, value=value)
    c.font = font or f_normal()
    c.alignment = align
    if fmt: c.number_format = fmt
    if fill: c.fill = fill
    if border: c.border = border
    return c

def setup(ws, grid_off=True):
    ws.sheet_view.showGridLines = grid_off
