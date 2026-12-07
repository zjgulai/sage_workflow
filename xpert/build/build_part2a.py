# -*- coding: utf-8 -*-
"""Part2a：07-单件成本（48档全量公式）、06-分配明细（60条，公式联动）。"""
from openpyxl import load_workbook
from styles import *
from build_data import SKU, DEMAND, ROUTE_ORDER, ROUTES, SEGMENTS, ALLOC

PATH = "/Users/pray/project/xpert/build/wb_partial.xlsx"
wb = load_workbook(PATH)

P1 = "'01-参数与假设'"
P3 = "'03-路线与运价'"
P6 = "'06-分配明细'"
P7 = "'07-单件成本'"

# 本期实际承接（路线,段）-> 件数，用于备注
from collections import defaultdict
used_qty = defaultdict(int)
for a in ALLOC:
    used_qty[(a[6], a[4])] += a[7]
note_map = {
 "RT-D-EU2": "本期不入选：DDU到付B2C禁用+UN38.3缺失+时效不达标",
 "RT-D-MX2": "本期零售件不可用：DDU禁用+UN38.3缺失+时效远不达标",
 "RT-D-UK1": "本期零流量备选：英国溢出DDP含VAT路线（UK溢出未发生）",
 "RT-D-MX1": "仅例外估算：ML直发18天>8天承诺，不入选主方案",
}

# ============ 07 单件成本 ============
ws = wb.create_sheet("07-单件成本")
setup(ws)
hdr = ["键(路线|重量段)","路线编号","重量段","结算币种","原币单件单价","锚点汇率","杭州操作费(CNY)",
       "RMB单件成本","RS-02上限(CNY)","上限核验","本期承接(件)","备注"]
widths = [20,11,9,9,12,9,12,13,13,9,11,40]
title_block(ws, "单件履约成本测算（原币单价×锚点汇率+杭州操作费；不含关税，口径见附件03/RS-02）", 12)
header_row(ws, 3, hdr, widths)
r = 4
c7_start = r
for rt in ROUTE_ORDER:
    is_fba = rt.startswith("RT-FBA")
    for seg in SEGMENTS:
        put(ws, r, 1, f"{rt}|{seg}", align=ALIGN_L)
        put(ws, r, 2, rt)
        put(ws, r, 3, seg)
        put(ws, r, 4, ROUTES[rt][3])  # 币种
        if is_fba:
            put(ws, r, 5, f"=VLOOKUP($C{r},{P3}!$A$33:$E$36,5,0)", font=f_link(), fmt=FMT_2)
        else:
            put(ws, r, 5, (f"=INDEX({P3}!$D$20:$G$29,"
                           f"MATCH($B{r},{P3}!$A$20:$A$29,0),"
                           f"MATCH($C{r},{P3}!$D$19:$G$19,0))"), font=f_link(), fmt=FMT_2)
        put(ws, r, 6, f"=VLOOKUP($D{r},{P1}!$E$4:$F$6,2,0)", font=f_link(), fmt=FMT_2)
        put(ws, r, 7, f'=IF(LEFT($B{r},5)="RT-D-",{P1}!$B$7,0)', font=f_link(), fmt=FMT_2)
        put(ws, r, 8, f"=E{r}*F{r}+G{r}", font=f_normal(bold=True), fmt=FMT_2, fill=FILL_LIGHT)
        put(ws, r, 9, f"=VLOOKUP($C{r},{P1}!$E$9:$F$12,2,0)", font=f_link(), fmt=FMT_INT)
        put(ws, r, 10, f'=IF(H{r}<=I{r},"通过","触发")', font=f_normal(bold=True))
        put(ws, r, 11, f"=SUMIFS({P6}!$K$4:$K$63,{P6}!$J$4:$J$63,$B{r},{P6}!$G$4:$G$63,$C{r})",
            font=f_link(), fmt=FMT_INT)
        q = used_qty.get((rt, seg), 0)
        if rt in note_map:
            note = note_map[rt]
        elif q > 0:
            note = f"本期实际承接{q}件"
        else:
            note = "本期零流量档位（保留全档供复算/备选）"
        put(ws, r, 12, note, font=f_aux(), align=ALIGN_L)
        r += 1
c7_end = r - 1
# 条件高亮：J列触发浅橙、通过浅绿（静态条件格式，按公式结果）
from openpyxl.formatting.rule import CellIsRule
ws.conditional_formatting.add(f"J{c7_start}:J{c7_end}",
    CellIsRule(operator="equal", formula=['"触发"'], fill=FILL_WARN))
ws.conditional_formatting.add(f"J{c7_start}:J{c7_end}",
    CellIsRule(operator="equal", formula=['"通过"'], fill=FILL_PASS))
ws.freeze_panes = "D4"
r += 1
for t in [
 "公式：FBA单件取03页FBA分档（=头程+配送费×(1+15%)，USD）；其余路线按路线×重量段INDEX/MATCH取03页原币运价。",
 "RMB单件=原币单价×锚点汇率+杭州操作费（仅RT-D-*直发计8 CNY/件）；RS-02上限按重量段VLOOKUP参数页。",
 "『本期承接』为SUMIFS自06分配明细实时汇总；触发档若承接=0即不影响本期主方案，仅作书面备选限制。",
]:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=12)
    put(ws, r, 1, t, font=f_aux(), align=ALIGN_L, border=None); r += 1

# ============ 06 分配明细 ============
ws = wb.create_sheet("06-分配明细")
setup(ws)
dhdr = ["序号","需求行","SKU编码","品名","目的国","渠道","重量段","备货件数","履约方式","路线编号",
        "分配件数","路线段时效(天)","缓冲(天)","实际总时效(天)","标准承诺","大件承诺","适用承诺上限",
        "时效结论","结算币种","原币单价","汇率","杭州操作费","RMB单件成本","RMB总成本","RS-02上限",
        "成本结论","备注/依据"]
widths = [6,7,10,22,8,20,9,9,9,11,9,10,8,11,9,9,12,9,9,10,8,10,12,13,11,9,34]
title_block(ws, "履约分配明细（37需求行拆分60条；FBA/本地仓/直发溢出/例外，逐行时效与成本可复算）", len(dhdr))
header_row(ws, 3, dhdr, widths)

way_rank = {"FBA":0, "本地仓":1, "直发溢出":2, "例外":3}
rows = sorted(ALLOC, key=lambda a: (a[0], way_rank[a[5]]))
demand_map = {d[0]: d for d in DEMAND}

def remark(a):
    line, sku, country, channel, seg, way, rt, q = a
    if way == "FBA":
        return "RS-03：Amazon渠道且在FBA在库可发上限内；FBA缓冲0天"
    if way == "例外":
        return "RS-07例外：WH-MX产能满载，RT-D-MX1 16+2=18天>ML 8天承诺；成本按最接近路线估算，处置见10页"
    if way == "直发溢出":
        if line == 15:
            return "RS-05：WH-US满载，TikTok同渠道轻→重溢出，CS-200末位溢出120件；路由表指定RT-D-US2时效优先"
        if line == 30:
            return "RS-05：WH-EU满载，独立站大件末位占用10件后溢出70件；DE路由RT-D-EU1 DDP（>150EUR不适用IOSS）"
        if channel.startswith("独立站") and country == "美国":
            return "RS-05：WH-US满载独立站全量溢出；路由表独立站选成本更低的RT-D-US1 DHL DDP"
        return "RS-05产能溢出，按附件04路由决策表指定直发路线（DDP）"
    # 本地仓
    if channel.startswith("Amazon"):
        return "RS-03/05：FBA上限外的Amazon MFN件，按组内最高优先级占用海外仓"
    return "RS-05：非Amazon渠道主路线占用海外仓（组内渠道优先级排序）"

r = 4
d6_start = r
for idx, a in enumerate(rows, start=1):
    line, sku, country, channel, seg, way, rt, q = a
    d = demand_map[line]
    qty_total, ps, pb = d[4], d[7], d[8]
    vals_static = [idx, line, sku, SKU[sku][0], country, channel, seg, qty_total, way, rt, q,
                   None, None, None, ps, pb, None, None, None, None, None, None, None, None, None, None, remark(a)]
    for j, v in enumerate(vals_static, 1):
        if v is None:
            continue
        put(ws, r, j, v, align=ALIGN_L if j in (4,6,27) else ALIGN_C,
            fmt=FMT_INT if j in (1,2,8,11) else None)
    # 公式列
    put(ws, r, 12, f"=INDEX({P3}!$J$5:$M$16,MATCH($J{r},{P3}!$A$5:$A$16,0),MATCH(\"时效\"&LEFT($G{r},2),{P3}!$J$4:$M$4,0))", font=f_link(), fmt=FMT_INT)
    put(ws, r, 13, f'=IF(LEFT($J{r},6)="RT-FBA",0,IF(LEFT($J{r},4)="RT-D",2,1))', font=f_normal())
    put(ws, r, 14, f"=L{r}+M{r}", font=f_normal(bold=True), fmt=FMT_INT)
    put(ws, r, 17, f'=IF(OR($G{r}="中大件",$G{r}="大件"),P{r},O{r})', font=f_normal(), fmt=FMT_INT)
    put(ws, r, 18, f'=IF(N{r}<=Q{r},"通过","触发")', font=f_normal(bold=True))
    put(ws, r, 19, f"=VLOOKUP($J{r},{P3}!$A$5:$N$16,14,0)", font=f_link())
    put(ws, r, 20, f"=VLOOKUP($J{r}&\"|\"&$G{r},{P7}!$A$4:$L$51,5,0)", font=f_link(), fmt=FMT_2)
    put(ws, r, 21, f"=VLOOKUP($S{r},{P1}!$E$4:$F$6,2,0)", font=f_link(), fmt=FMT_2)
    put(ws, r, 22, f'=IF(LEFT($J{r},5)="RT-D-",{P1}!$B$7,0)', font=f_link(), fmt=FMT_2)
    put(ws, r, 23, f"=VLOOKUP($J{r}&\"|\"&$G{r},{P7}!$A$4:$L$51,8,0)", font=f_link(), fmt=FMT_2, fill=FILL_LIGHT)
    put(ws, r, 24, f"=K{r}*W{r}", font=f_normal(bold=True), fmt=FMT_2, fill=FILL_LIGHT)
    put(ws, r, 25, f"=VLOOKUP($G{r},{P1}!$E$9:$F$12,2,0)", font=f_link(), fmt=FMT_INT)
    put(ws, r, 26, f'=IF(W{r}<=Y{r},"通过","触发")', font=f_normal(bold=True))
    r += 1
d6_end = r - 1
# 合计行
put(ws, r, 1, "合计", font=f_normal(bold=True), fill=FILL_LIGHT)
for j in range(2, 11):
    put(ws, r, j, "", fill=FILL_LIGHT)
put(ws, r, 11, f"=SUM(K{d6_start}:K{d6_end})", font=f_normal(bold=True), fmt=FMT_INT, fill=FILL_LIGHT)
for j in (12,13,14,15,16,17,18,19,20,21,22,23,25,26):
    put(ws, r, j, "", fill=FILL_LIGHT)
put(ws, r, 24, f"=SUM(X{d6_start}:X{d6_end})", font=f_normal(bold=True), fmt=FMT_2, fill=FILL_LIGHT)
put(ws, r, 27, "分配件数须=备货11,380；总成本为含例外估算全口径", font=f_aux(), align=ALIGN_L, fill=FILL_LIGHT)
total_row = r
# 条件高亮 R/Z 列
ws.conditional_formatting.add(f"R{d6_start}:R{d6_end}",
    CellIsRule(operator="equal", formula=['"触发"'], fill=FILL_WARN))
ws.conditional_formatting.add(f"R{d6_start}:R{d6_end}",
    CellIsRule(operator="equal", formula=['"通过"'], fill=FILL_PASS))
ws.conditional_formatting.add(f"Z{d6_start}:Z{d6_end}",
    CellIsRule(operator="equal", formula=['"触发"'], fill=FILL_WARN))
ws.conditional_formatting.add(f"Z{d6_start}:Z{d6_end}",
    CellIsRule(operator="equal", formula=['"通过"'], fill=FILL_PASS))
ws.conditional_formatting.add(f"I{d6_start}:I{d6_end}",
    CellIsRule(operator="equal", formula=['"例外"'], fill=FILL_WARN))
ws.freeze_panes = "C4"

wb.save(PATH)
print("part2a saved. 07 rows", c7_start, c7_end, "| 06 rows", d6_start, d6_end, "total row", total_row, "| records", len(rows))
