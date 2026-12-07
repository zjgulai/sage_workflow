#!/usr/bin/env python3
# -*- coding: utf-8 -*-
from openpyxl import load_workbook
OUT="/Users/pray/project/xpert/双11促销机制设计方案与明细表.xlsx"
wb=load_workbook(OUT)
print("fullCalcOnLoad:", wb.calculation.fullCalcOnLoad)
w9=wb["4_增量目标PR09"]
print("\n[PR09 合计行21]")
for col in [2,5,7,8,11,12,13]:
    print(" ",w9.cell(21,col).coordinate, w9.cell(21,col).value)
print("\n[PR09 目标块25-27]")
for r in range(24,29):
    print(" |".join(str(w9.cell(r,c).value) for c in range(1,7)))
wc=wb["方案说明"]
print("\n[封面 联动公式]")
for r in range(1,60):
    v=wc.cell(r,2).value
    if isinstance(v,str) and v.startswith("="):
        print(" row",r, wc.cell(r,1).value,"=>",v)
w3=wb["3_合规审批PR05-08"]
print("\n[合规表 row4 BB-1000 关键格]")
for c in [8,9,10,11,19,22,24,25,26,28]:
    print(" ",w3.cell(4,c).coordinate, w3.cell(4,c).value)
# 冻结/网格
for ws in wb.worksheets:
    print(ws.title,"gridlines:",ws.sheet_view.showGridLines,"freeze:",ws.freeze_panes,"dims:",ws.dimensions)
