#!/usr/bin/env python3
# -*- coding: utf-8 -*-
from openpyxl import load_workbook
OUT="/Users/pray/project/xpert/双11促销机制设计方案与明细表.xlsx"
wb=load_workbook(OUT, data_only=False)
print("SHEETS:", wb.sheetnames)
# 1) 语法静态检查
bad=0; nf=0; names=set(wb.sheetnames)
for ws in wb.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value,str) and c.value.startswith("="):
                nf+=1
                f=c.value
                if f.count("(")!=f.count(")") or "#REF" in f:
                    bad+=1; print("PAREN/REF BAD",ws.title,c.coordinate,f)
                # 引用的表名是否存在
                import re
                for m in re.findall(r"'([^']+)'!", f):
                    if m not in names:
                        bad+=1; print("UNKNOWN SHEET",ws.title,c.coordinate,m)
print(f"公式总数={nf} 异常={bad}")

# 2) 关键行公式抽查
def show(sheet, row, cols):
    ws=wb[sheet]
    print("\n#### ",sheet,"row",row, ws.cell(row,1).value)
    for col in cols:
        print(f"  {col}: {ws.cell(row, ord(col)-64).value}")

# NB-DB01 在源数据行=? 找行
wd=wb["源数据"]; rowmap={wd.cell(r,1).value:r for r in range(4,20)}
for sku in ["BB-1000","NB-DB01","FW-80","FM-02","CM-90","TK-100","CM-50","BF-150"]:
    r=rowmap[sku]
    show("1_准入PR01", r, ["D","E","F","H","I","L","M"])
    show("2_定价毛利PR02-04", r, ["G","H","I","J","K","L","M","Q","R","S","V","W"])
