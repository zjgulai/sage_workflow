# -*- coding: utf-8 -*-
"""Part2b：05-时效核验、04-RS规则核验。"""
from openpyxl import load_workbook
from styles import *
from build_data import ROUTE_ORDER, ROUTE_META, ROUTES, RS_RULES, ALLOC

PATH = "/Users/pray/project/xpert/build/wb_partial.xlsx"
wb = load_workbook(PATH)
P1, P3, P6, P7 = "'01-参数与假设'", "'03-路线与运价'", "'06-分配明细'", "'07-单件成本'"

# ==================== 05 时效核验 ====================
ws = wb.create_sheet("05-时效核验")
setup(ws)
for col, w in zip("ABCDEFGHI", [11,24,9,11,11,11,11,10,13]):
    ws.column_dimensions[col].width = w
title_block(ws, "RS-01 时效可行性核验：路线承诺时效+节点缓冲 vs 渠道送达承诺（自然日）", 9)
section(ws, 3, 9, "一、12路线×重量段 实际总耗时（=路线时效+缓冲）")
header_row(ws, 4, ["路线编号","路线名称","缓冲(天)","轻小件","中小件","中大件","大件","结算币种","本期承接(件)"])
r = 5
for rt in ROUTE_ORDER:
    put(ws, r, 1, rt)
    put(ws, r, 2, ROUTE_META[rt][0], align=ALIGN_L)
    put(ws, r, 3, f'=IF(LEFT($A{r},6)="RT-FBA",0,IF(LEFT($A{r},4)="RT-D",2,1))', fmt=FMT_INT)
    for k, col in zip(range(1, 5), ["D", "E", "F", "G"]):
        put(ws, r, ord(col)-64,
            f"=INDEX({P3}!$J$5:$M$16,MATCH($A{r},{P3}!$A$5:$A$16,0),{k})+C{r}", fmt=FMT_INT)
    put(ws, r, 8, ROUTES[rt][3])
    put(ws, r, 9, f"=SUMIFS({P6}!$K$4:$K$63,{P6}!$J$4:$J$63,A{r})", font=f_link(), fmt=FMT_INT)
    r += 1
r += 1
section(ws, r, 9, "二、渠道送达承诺上限（附件01/RS-01，自然日；轻小/中小用标准，中大/大件用大件）"); r += 1
header_row(ws, r, ["渠道","标准件承诺","大件承诺","","","","","",""]); r += 1
promises = [("Amazon US",7,12),("Amazon DE",7,12),("Amazon UK",7,12),("TikTok Shop US",10,14),
            ("独立站(Shopify US)",12,14),("独立站(Shopify EU)",12,14),("Mercado Libre MX",8,8)]
for ch, a, b in promises:
    put(ws, r, 1, ch, align=ALIGN_L); put(ws, r, 2, a, fmt=FMT_INT); put(ws, r, 3, b, fmt=FMT_INT)
    for j in range(4, 10): put(ws, r, j, "")
    r += 1
r += 1
section(ws, r, 9, "三、本期60条分配记录时效核验统计（实时引用06明细，分母=60条履约记录）"); r += 1
stats = [
 ("分配记录总数(条)", f"=COUNTA({P6}!$J$4:$J$63)", "37需求行拆分后的履约记录条数"),
 ("时效通过记录数", f'=COUNTIF({P6}!$R$4:$R$63,"通过")', "实际总时效≤适用承诺上限"),
 ("时效触发记录数", f'=COUNTIF({P6}!$R$4:$R$63,"触发")', "仅需求行33 NB-DB01墨西哥例外120件（1条记录）"),
 ("时效触发占比", f"=COUNTIF({P6}!$R$4:$R$63,\"触发\")/COUNTA({P6}!$J$4:$J$63)", "分母=60条记录"),
]
for name, fml, note in stats:
    put(ws, r, 1, name, align=ALIGN_L, fill=FILL_LIGHT)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
    put(ws, r, 2, fml, font=f_link(), fmt=FMT_PCT if "占比" in name else FMT_INT, fill=FILL_LIGHT)
    ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=9)
    put(ws, r, 4, note, font=f_aux(), align=ALIGN_L)
    r += 1
r += 1
section(ws, r, 9, "四、可行性关键结论（含未入选/禁入路线）"); r += 1
findings = [
 "1. FBA（缓冲0）2/2/3/4天、海外仓（缓冲1）W-US 5/6/7/8、W-EU 4/5/6/7、W-MX 3/4/5/6，对各自承接渠道承诺全部通过。",
 "2. RT-D-US2 FedEx（+2）6/7/8/9天：TikTok 10/14全档通过、Amazon 7/12全档通过，为TikTok/MFN指定溢出；本期承接TikTok CS-200中大件120件（8≤14）。",
 "3. RT-D-US1 DHL（+2）7/8/9/10天：独立站12/14全档通过；其中中小件8天>Amazon标准承诺7天，按路由决策表不可做Amazon MFN溢出。",
 "4. RT-D-EU1 DHL欧盟（+2）9/10/11/12天：独立站EU 12/14全档通过（本期大件BB-1000 70件，12≤14）；对Amazon标准7天多档不达标，仅作独立站溢出。",
 "5. RT-D-UK1（+2）8/9/10/11天满足英国独立站/DDP含VAT要求，本期UK无溢出故零流量，保留为英国备选。",
 "6. RT-D-MX1 FedEx（+2）14/16/18/20天，对Mercado Libre 8/8承诺全档不达标，仅作例外估算；RT-D-MX2燕文18/20/22/25天差距更大且DDU/资质违规。",
 "7. RT-D-EU2燕文（+2）14/16/18/20天，对独立站12/14轻小/中小已超标，叠加B2C禁DDU、UN38.3缺失，本期不入选；RT-D-MX2同理不入选。",
]
for t in findings:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=9)
    put(ws, r, 1, t, align=ALIGN_L, border=None); ws.row_dimensions[r].height = 24; r += 1

# ==================== 04 RS 规则核验 ====================
ws = wb.create_sheet("04-RS规则核验")
setup(ws)
widths = [10,12,46,52,16]
for j, w in enumerate(widths, 1):
    ws.column_dimensions[chr(64+j)].width = w
title_block(ws, "RS-01~RS-07 路线选择规则逐条核验（结论与06/07/09页公式结果一致）", 5)
section(ws, 3, 5, "一、规则逐条核验")
header_row(ws, 4, ["规则编号","类别","规则要点（附件04原文）","本期核验过程与结论摘要","核验状态"])
status = {
 "RS-01":"通过（例外单列）",
 "RS-02":"通过（3零流量档触发）",
 "RS-03":"通过",
 "RS-04":"通过",
 "RS-05":"触发（三仓满载）",
 "RS-06":"通过",
 "RS-07":"触发（120件例外）",
}
detail = {
 "RS-01":"60条履约记录中59条『路线时效+缓冲≤渠道承诺』通过；唯一触发为行33墨西哥NB-DB01溢出120件（RT-D-MX1中大件16+2=18天>ML 8天），无可行主路线，转入RS-07例外。RT-D-US1中小件8天>Amazon 7天，按决策表不用于MFN溢出。",
 "RS-02":"48个路线×重量档中3档RMB单价超上限：RT-D-EU1轻小164.00、RT-D-MX1轻小164.20、RT-D-MX2轻小163.80（均>160）；该3档本期承接件数均为0（EU1仅承接大件476≤520、MX1仅中大件例外估算292≤340、MX2不入选），实际承接59条记录成本核验全部通过。",
 "RS-03":"FBA分配5,450件，全部为Amazon渠道且未超各行FBA在库可发（合计5,450件，见区块二勾稽）；非Amazon渠道FBA件数=0；Mercado Libre直发最短14天>8天，ML零售件主路线仅RT-W-MX。",
 "RS-04":"本期唯一锂电SKU为FM-02（共440件：US 280/DE 160），全部由RT-FBA-US/EU与RT-W-US/EU承接，UN38.3+MSDS资质有效；FM-02走燕文RT-D-EU2/RT-D-MX2件数=0；海运头程/海外仓末端随货提供MSDS（CR-03）。",
 "RS-05":"三仓均触顶满载：WH-US 1,400/1,400、WH-EU 1,400/1,400、WH-MX 1,500/1,500。严格按组内渠道优先级（US：Amazon MFN>TikTok>独立站；EU：Amazon MFN>独立站；MX仅ML）、同渠道重量段轻→重、同段SKU升序占用，溢出1,510件走指定直发、120件转例外，过程见区块三。",
 "RS-06":"CR-01~CR-05对27个SKU×国别组合逐项核验通过（详见09页）：HS/MFN齐备、B2C清关模式合规、FM-02资质有效、目的国认证矩阵列明、CR-05纳入月度监控；实际选用路线无CR一票否决项。",
 "RS-07":"仅1项例外：行33 NB-DB01墨西哥ML 120件无满足RS-01~06路线。已给三套处置（提前补仓WH-MX为首选/协商放宽/替代节点），例外成本按最接近的RT-D-MX1中大件292.00 CNY/件估算=35,040 CNY并单独标注，不计入主方案承诺成本。",
}
r = 5
for code, cat, text in RS_RULES:
    put(ws, r, 1, code, font=f_normal(bold=True))
    put(ws, r, 2, cat)
    put(ws, r, 3, text, align=ALIGN_L)
    put(ws, r, 4, detail[code], align=ALIGN_L)
    st = status[code]
    put(ws, r, 5, st, font=f_normal(bold=True),
        fill=FILL_WARN if "触发" in st else FILL_PASS)
    ws.row_dimensions[r].height = 92
    r += 1
r += 1

section(ws, r, 5, "二、核验量化指标（公式自06/07/02页实时计算）"); r += 1
header_row(ws, r, ["指标","数值","口径/分母","",""]); r += 1
q_metrics = [
 ("RS-01 时效触发记录数", f'=COUNTIF({P6}!$R$4:$R$63,"触发")', "分母=60条记录；主方案应为0，例外1条", FMT_INT),
 ("RS-02 成本超限档位数", f'=COUNTIF({P7}!$J$4:$J$51,"触发")', "分母=48个路线×重量档", FMT_INT),
 ("RS-02 其中本期仍承接的超限档数", f"=SUMPRODUCT(({P7}!$J$4:$J$51=\"触发\")*({P7}!$K$4:$K$51>0))", "超限且承接>0即影响主方案，应为0", FMT_INT),
 ("RS-02 实际承接成本触发件数", f'=COUNTIF({P6}!$Z$4:$Z$63,"触发")', "按60条记录的单件成本核验，应为0", FMT_INT),
 ("RS-03 FBA分配件数", f'=SUMIFS({P6}!$K$4:$K$63,{P6}!$I$4:$I$63,"FBA")', "应=FBA在库可发合计5,450", FMT_INT),
 ("RS-03 非Amazon渠道走FBA件数", f"=SUMPRODUCT(({P6}!$I$4:$I$63=\"FBA\")*(LEFT({P6}!$F$4:$F$63,6)<>\"Amazon\")*{P6}!$K$4:$K$63)", "应为0", FMT_INT),
 ("RS-04 FM-02锂电总件数", f'=SUMIFS({P6}!$K$4:$K$63,{P6}!$C$4:$C$63,"FM-02")', "US 280+DE 160=440件", FMT_INT),
 ("RS-04 FM-02走燕文两线件数", f"=SUMPRODUCT(({P6}!$C$4:$C$63=\"FM-02\")*(({P6}!$J$4:$J$63=\"RT-D-EU2\")+({P6}!$J$4:$J$63=\"RT-D-MX2\"))*{P6}!$K$4:$K$63)", "UN38.3缺失路线，应为0", FMT_INT),
 ("RS-05 海外仓实际占用合计", f'=SUMIFS({P6}!$K$4:$K$63,{P6}!$J$4:$J$63,"RT-W-US")+SUMIFS({P6}!$K$4:$K$63,{P6}!$J$4:$J$63,"RT-W-EU")+SUMIFS({P6}!$K$4:$K$63,{P6}!$J$4:$J$63,"RT-W-MX")', "产能上限合计4,300（1400+1400+1500）", FMT_INT),
 ("RS-07 例外件数", f'=SUMIFS({P6}!$K$4:$K$63,{P6}!$I$4:$I$63,"例外")', "应=120（行33 NB-DB01/MX）", FMT_INT),
 ("分配总件数勾稽", f"=SUM({P6}!$K$4:$K$63)", "应=附件01备货合计11,380件", FMT_INT),
]
for name, fml, note, fmt in q_metrics:
    put(ws, r, 1, name, align=ALIGN_L)
    put(ws, r, 2, fml, font=f_link(), fmt=fmt)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=5)
    put(ws, r, 3, note, font=f_aux(), align=ALIGN_L)
    r += 1
r += 1

section(ws, r, 5, "三、RS-05 海外仓产能占用过程（按组内渠道优先级，公式实时汇总06明细）"); r += 1
header_row(ws, r, ["海外仓/渠道","优先级","进仓件数","溢出/例外件数","规则说明"]); r += 1
proc = [
 ("RT-W-US（产能1,400）","",None,None,""),
 ("　Amazon US(MFN)","1",("RT-W-US","Amazon US"),"直发", "FBA上限外MFN 800件最高优先级全部进仓"),
 ("　TikTok Shop US","2",("RT-W-US","TikTok Shop US"),"直发", "剩余600进仓；同渠道轻→重，CS-200溢出120件走RT-D-US2"),
 ("　独立站Shopify US","3",("RT-W-US","独立站(Shopify US)"),"直发", "产能耗尽，1,320件全部溢出走RT-D-US1"),
 ("RT-W-EU（产能1,400）","",None,None,""),
 ("　Amazon DE/UK(MFN)","1",("RT-W-EU","Amazon DE/UK"),"直发", "DE 410+UK 340=750件全部进仓"),
 ("　独立站Shopify EU","2",("RT-W-EU","独立站(Shopify EU)"),"直发", "剩余650按轻→重进仓，大件BB-1000末位溢出70件走RT-D-EU1"),
 ("RT-W-MX（产能1,500）","",None,None,""),
 ("　Mercado Libre MX","1",("RT-W-MX","Mercado Libre MX"),"例外", "按轻→重进仓1,500，中大件NB-DB01末位120件转RS-07例外"),
]
for name, pri, key, ovf_kind, note_txt in proc:
    if key is None:
        put(ws, r, 1, name, font=f_normal(bold=True), align=ALIGN_L, fill=FILL_LIGHT)
        for j in range(2, 6): put(ws, r, j, "", fill=FILL_LIGHT)
    else:
        wh, ch = key
        put(ws, r, 1, name, align=ALIGN_L); put(ws, r, 2, pri)
        if ch == "Amazon DE/UK":
            f_in = (f'=SUMIFS({P6}!$K$4:$K$63,{P6}!$J$4:$J$63,"RT-W-EU",{P6}!$F$4:$F$63,"Amazon DE")'
                    f'+SUMIFS({P6}!$K$4:$K$63,{P6}!$J$4:$J$63,"RT-W-EU",{P6}!$F$4:$F$63,"Amazon UK")')
            f_ov = (f'=SUMIFS({P6}!$K$4:$K$63,{P6}!$F$4:$F$63,"Amazon DE",{P6}!$I$4:$I$63,"直发溢出")'
                    f'+SUMIFS({P6}!$K$4:$K$63,{P6}!$F$4:$F$63,"Amazon UK",{P6}!$I$4:$I$63,"直发溢出")')
        else:
            f_in = f'=SUMIFS({P6}!$K$4:$K$63,{P6}!$J$4:$J$63,"{wh}",{P6}!$F$4:$F$63,"{ch}")'
            if ovf_kind == "例外":
                f_ov = f'=SUMIFS({P6}!$K$4:$K$63,{P6}!$F$4:$F$63,"{ch}",{P6}!$I$4:$I$63,"例外")'
            else:
                f_ov = f'=SUMIFS({P6}!$K$4:$K$63,{P6}!$F$4:$F$63,"{ch}",{P6}!$I$4:$I$63,"直发溢出")'
        put(ws, r, 3, f_in, font=f_link(), fmt=FMT_INT)
        put(ws, r, 4, f_ov, font=f_link(), fmt=FMT_INT)
        put(ws, r, 5, note_txt, font=f_aux(), align=ALIGN_L)
    r += 1

wb.save(PATH)
print("part2b saved; last row", r)
