# -*- coding: utf-8 -*-
"""构建 Part1：工作簿、00封面、01参数、02 SKU与需求、03路线与运价。"""
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from styles import *
from build_data import (SKU, DEMAND, ROUTES, RATE, FBA_USD, FBA_RAW, ROUTE_ORDER,
                        ROUTE_META, SEGMENTS, FX, OPS_CNY, CAP)

wb = Workbook()
wb.remove(wb.active)

# ============ 00 封面说明 ============
ws = wb.create_sheet("00-封面说明")
setup(ws)
for col, w in zip("ABCDEFG", [3,22,20,20,20,20,20]):
    ws.column_dimensions[col].width = w
title_block(ws, "棉朵BloomBaby · 跨境履约路线选择与成本测算表（Q4双11+黑五）", 7, row=1)
r = 3
info = [
 ("编制角色", "海外运营中心 履约经理"),
 ("基准日", "2025-11-01"),
 ("销售期", "双11 2025-11-08~11-21；黑五 2025-11-28~12-02"),
 ("需求总盘", "9个SKU × 4目的国 × 7渠道，37行，合计11,380件（附件01）"),
 ("数据来源", "附件01 备货需求与SKU参数；附件02 候选路线库；附件03 运价与汇率；附件04 RS/CR规则与合规矩阵；附件05 历史绩效与异常案例"),
 ("复算原则", "全部参数逐字录入01~03页（蓝字=附件原始输入）；派生金额/汇总均为单元格公式，改参数可联动重算；不引入附件外运价或汇率"),
]
for k, v in info:
    put(ws, r, 2, k, font=f_normal(bold=True), align=ALIGN_L, fill=FILL_LIGHT)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=7)
    put(ws, r, 3, v, align=ALIGN_L)
    ws.row_dimensions[r].height = 30
    r += 1

r += 1
section(ws, r, 7, "工作簿目录"); r += 1
toc = [
 ("01-参数与假设", "锚点汇率、杭州操作费、FBA旺季附加、RS-02成本上限（全部蓝字输入）"),
 ("02-SKU与需求", "9个SKU参数与37行备货需求、FBA在库可发、渠道送达承诺（附件01）"),
 ("03-路线与运价", "12条候选路线属性/时效/产能/资质与分档原币运价、FBA分档成本（附件02/03）"),
 ("04-RS规则核验", "RS-01~RS-07逐条核验过程、通过/触发结论与海外仓产能占用过程"),
 ("05-时效核验", "12路线×4重量段『时效+缓冲』总耗时、渠道承诺参照与触发统计"),
 ("06-分配明细", "37行拆分为60条履约记录：FBA/本地仓/直发溢出/例外、时效与单件/总成本公式"),
 ("07-单件成本", "12路线×4档原币单价×锚点汇率换算RMB、操作费、RS-02上限核验"),
 ("08-成本汇总", "分国别×履约方式件数/成本/均价、方式与国别汇总、总盘与占比（注明分母）"),
 ("09-CR合规核验", "27个SKU×国别组合HS/关税/认证/清关模式与CR-01~05逐项结论"),
 ("10-监控与预案", "节点监控口径、CR-05阈值数据限制、例外件处置、双11/黑五风险预案"),
]
for name, desc in toc:
    put(ws, r, 2, name, font=f_normal(bold=True), align=ALIGN_L)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=7)
    put(ws, r, 3, desc, align=ALIGN_L)
    r += 1
r += 1
section(ws, r, 7, "颜色与口径约定"); r += 1
conv = [
 "蓝字=附件原始输入/假设（可修改联动）；黑字=本表公式；绿字=跨工作表引用；灰色斜体=口径注释。",
 "汇率仅USD/EUR/MXN三种（2025-10均值锚点）；英国站承运商以EUR计价、FBA以USD计价，销售币种GBP不参与成本换算（附件03口径）。",
 "人民币单件成本=分档原币单价×锚点汇率+杭州仓操作费（仅RT-D-*直发路线计8 CNY/件；海外仓/FBA已含仓内操作不另计）。",
 "百分比一律注明分母：件数占比分母=全部备货11,380件；成本占比分母=全口径总成本；MFN关税率分母=完税申报价；绩效率分母=该路线同期承运件数。",
 "状态底色：浅绿=通过/满足，浅橙=触发/例外/受限；颜色不作为唯一信息载体，均同时给出文字结论。",
]
for t in conv:
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=7)
    put(ws, r, 2, t, font=f_aux(), align=ALIGN_L, border=None)
    ws.row_dimensions[r].height = 26
    r += 1

# ============ 01 参数与假设 ============
ws = wb.create_sheet("01-参数与假设")
setup(ws)
for col, w in zip("ABCDEF", [26,12,40,4,12,12]):
    ws.column_dimensions[col].width = w
title_block(ws, "参数与假设（蓝字可修改，全簿公式联动；数值逐字取自附件03）", 6)
header_row(ws, 3, ["参数", "数值", "口径/来源", "", "币种/重量段", "数值（公式引用区）"])
params = [
 ("USD/CNY 锚点汇率", FX["USD"], "2025-10月均值锚点（附件03）", FMT_2),
 ("EUR/CNY 锚点汇率", FX["EUR"], "2025-10月均值锚点（附件03）", FMT_2),
 ("MXN/CNY 锚点汇率", FX["MXN"], "2025-10月均值锚点（附件03）", FMT_2),
 ("杭州仓操作费(CNY/件)", OPS_CNY, "仅RT-D-*直发路线收取（附件03）", FMT_2),
 ("FBA旺季附加率", 0.15, "双11/黑五FBA配送费附加（附件03）", FMT_PCT),
 ("RS-02上限-轻小件(CNY/件)", CAP["轻小件"], "单件履约成本(不含关税)绝对上限", FMT_INT),
 ("RS-02上限-中小件(CNY/件)", CAP["中小件"], "单件履约成本(不含关税)绝对上限", FMT_INT),
 ("RS-02上限-中大件(CNY/件)", CAP["中大件"], "单件履约成本(不含关税)绝对上限", FMT_INT),
 ("RS-02上限-大件(CNY/件)", CAP["大件"], "单件履约成本(不含关税)绝对上限", FMT_INT),
]
r = 4
for name, val, note, fmt in params:
    put(ws, r, 1, name, align=ALIGN_L)
    put(ws, r, 2, val, font=f_input(), fmt=fmt)
    put(ws, r, 3, note, font=f_aux(), align=ALIGN_L)
    r += 1
# VLOOKUP 引用区 E4:F6 币种汇率
put(ws, 4, 5, "USD", font=f_normal(bold=True), fill=FILL_LIGHT)
put(ws, 5, 5, "EUR", font=f_normal(bold=True), fill=FILL_LIGHT)
put(ws, 6, 5, "MXN", font=f_normal(bold=True), fill=FILL_LIGHT)
for rr in (4, 5, 6):
    put(ws, rr, 6, f"=B{rr}", font=f_link(), fmt=FMT_2)
# E9:F12 段上限
for i, seg in enumerate(SEGMENTS):
    rr = 9 + i
    put(ws, rr, 5, seg, font=f_normal(bold=True), fill=FILL_LIGHT)
    put(ws, rr, 6, f"=B{rr}", font=f_link(), fmt=FMT_INT)
r = 14
notes = [
 "换算口径（附件03）：人民币成本=分档单价×对应币种汇率+杭州仓操作费(如适用)。",
 "英国站以EUR计价（承运商欧元报价），FBA欧洲仓以USD结算；销售币种GBP仅用于销售端，不参与成本换算。",
 "直发DDP报价已含清关与目的国关税预估及旺季时效附加；本表成本上限口径不含关税，MFN关税仅在09页合规核验列示。",
]
for t in notes:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    put(ws, r, 1, t, font=f_aux(), align=ALIGN_L, border=None)
    r += 1

# ============ 02 SKU与需求 ============
ws = wb.create_sheet("02-SKU与需求")
setup(ws)
widths = [8,26,10,12,10,10,12,16,20]
title_block(ws, "SKU参数与双11+黑五备货需求（附件01原值，蓝字=源数据）", 9)
section(ws, 3, 9, "一、SKU参数（9个）")
sku_hdr = ["SKU编码","品名","类目","单件重量(kg)","重量段","电器类(锂电)","申报货值EUR","IOSS适用判定","备注"]
header_row(ws, 4, sku_hdr, widths)
cat = {"BB-1000":"童车","CS-200":"安全座椅","NB-DB01":"耗材","FW-80":"耗材","FM-02":"电器类",
       "SC-250":"喂养","BS-300":"洗护","BF-150":"喂养","TK-100":"玩具"}
r = 5
for sku in ["BB-1000","CS-200","NB-DB01","FW-80","FM-02","SC-250","BS-300","BF-150","TK-100"]:
    name, wt, seg, elec, eur = SKU[sku]
    ioss = "否(>150EUR须DDP)" if eur > 150 else "是(≤150EUR可IOSS/DDP)"
    note = "锂电池UN38.3适用" if elec else "—"
    vals = [sku, name, cat[sku], wt, seg, "是" if elec else "否", eur, ioss, note]
    for j, v in enumerate(vals, 1):
        put(ws, r, j, v, font=f_input(), align=ALIGN_L if j in (2,9) else ALIGN_C,
            fmt=FMT_2 if j == 4 else (FMT_2 if j == 7 else None))
    r += 1
r += 1
section(ws, r, 9, "二、备货需求明细（37行，合计11,380件）"); r += 1
dhdr = ["需求行","SKU编码","品名","重量段","目的国","渠道","备货件数","FBA在库可发","销售币种"]
hrow = r
header_row(ws, r, dhdr, [8,12,26,10,10,22,12,12,12]); r += 1
d_start = r
for d in DEMAND:
    line, sku, country, channel, qty, fba, cur, ps, pb = d
    vals = [line, sku, SKU[sku][0], SKU[sku][2], country, channel, qty, fba if fba else "—", cur]
    for j, v in enumerate(vals, 1):
        put(ws, r, j, v, font=f_input(),
            align=ALIGN_L if j in (3,6) else ALIGN_C,
            fmt=FMT_INT if j in (1,7,8) and isinstance(v, int) else None)
    r += 1
d_end = r - 1
# 合计行
put(ws, r, 1, "合计", font=f_normal(bold=True), fill=FILL_LIGHT)
for j in range(2, 7):
    put(ws, r, j, "", fill=FILL_LIGHT)
put(ws, r, 7, f"=SUM(G{d_start}:G{d_end})", font=f_normal(bold=True), fmt=FMT_INT, fill=FILL_LIGHT)
put(ws, r, 8, f"=SUM(H{d_start}:H{d_end})", font=f_normal(bold=True), fmt=FMT_INT, fill=FILL_LIGHT)
put(ws, r, 9, "", fill=FILL_LIGHT)
r += 2
for t in [
 "重量段口径（附件01）：轻小≤0.5kg / 中小0.5–2kg / 中大2–10kg / 大件>10kg；一单一件。",
 "渠道送达承诺（自然日，标准/大件）：Amazon 7/12、TikTok 10/14、独立站 12/14、Mercado Libre 8/8；轻小/中小适用标准承诺，中大/大件适用大件承诺。",
 "FBA在库可发=截至2025-11-01计划投向本期的FBA可用库存上限，超出部分须走本地仓/直发（RS-03）。",
]:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=9)
    put(ws, r, 1, t, font=f_aux(), align=ALIGN_L, border=None); r += 1
ws.freeze_panes = f"A{d_start}"

# ============ 03 路线与运价 ============
ws = wb.create_sheet("03-路线与运价")
setup(ws)
title_block(ws, "候选履约路线属性与分档运价（附件02/03原值，蓝字=源数据）", 15)
section(ws, 3, 15, "一、候选路线库（12条）")
rh = ["路线编号","路线名称","起运节点","目的区域","承运商/方式","清关模式","重量上限(kg)","月产能(件)",
      "电器类资质","时效轻小","时效中小","时效中大","时效大件","结算币种","备注"]
header_row(ws, 4, rh, [11,24,12,10,14,16,11,12,20,9,9,9,9,9,34])
r = 5
prop_start = r
for rt in ROUTE_ORDER:
    nm, org, dst, car, mode, wmax, capm, elec, cur, note = ROUTE_META[rt]
    eta = ROUTES[rt][2]
    vals = [rt, nm, org, dst, car, mode, wmax, capm, elec,
            eta["轻小件"], eta["中小件"], eta["中大件"], eta["大件"], cur, note]
    for j, v in enumerate(vals, 1):
        put(ws, r, j, v, font=f_input(), align=ALIGN_L if j in (2,9,15) else ALIGN_C,
            fmt=FMT_INT if j in (7,10,11,12,13) else None)
    r += 1
prop_end = r - 1  # 5..16
r += 1
section(ws, r, 15, "二、直发与海外仓分档运价（原币/件，附件03）"); r += 1
rate_hdr = ["路线编号","承运商/方式","结算币种","轻小件","中小件","中大件","大件"]
for j, h in enumerate(rate_hdr, 1):
    c = ws.cell(row=r, column=j, value=h); c.fill=FILL_SECOND; c.font=f_hdr(); c.alignment=ALIGN_C; c.border=box
r += 1
rate_start = r
rate_order = ["RT-D-US1","RT-D-US2","RT-D-EU1","RT-D-EU2","RT-D-UK1","RT-D-MX1","RT-D-MX2",
              "RT-W-US","RT-W-EU","RT-W-MX"]
for rt in rate_order:
    cur, table = RATE[rt]
    car = ROUTE_META[rt][4]
    vals = [rt, car, cur] + [table[s] for s in SEGMENTS]
    for j, v in enumerate(vals, 1):
        put(ws, r, j, v, font=f_input(), align=ALIGN_L if j == 2 else ALIGN_C,
            fmt=FMT_2 if j >= 4 else None)
    r += 1
rate_end = r - 1  # 数据区
r += 1
section(ws, r, 15, "三、FBA分档单件成本（USD，附件03；E列=附件列示报价为准，G列=构成式全精度验算）"); r += 1
fb_hdr = ["重量段","FBA头程均值(USD)","FBA配送费(USD)","旺季附加率","FBA单件成本(USD·附件报价)","计算式(附件)","构成式全精度验算"]
for j, h in enumerate(fb_hdr, 1):
    c = ws.cell(row=r, column=j, value=h); c.fill=FILL_SECOND; c.font=f_hdr(); c.alignment=ALIGN_C; c.border=box
r += 1
fba_start = r
for seg, head, deliv in FBA_RAW:
    listed = FBA_USD[seg]
    put(ws, r, 1, seg, font=f_input())
    put(ws, r, 2, head, font=f_input(), fmt=FMT_2)
    put(ws, r, 3, deliv, font=f_input(), fmt=FMT_2)
    put(ws, r, 4, "='01-参数与假设'!$B$8", font=f_link(), fmt=FMT_PCT)
    put(ws, r, 5, listed, font=f_input(), fmt=FMT_2, fill=FILL_LIGHT)
    put(ws, r, 6, f"{head}+{deliv}×1.15", font=f_aux(), align=ALIGN_L)
    put(ws, r, 7, f"=B{r}+C{r}*(1+D{r})", font=f_aux(), fmt=FMT_3)
    r += 1
fba_end = r - 1
r += 1
for t in [
 "月产能口径（附件02）：单路线双11+黑五销售期月度最大可承接件数；FBA无独立月产能，以附件01各行FBA在库可发为上限。",
 "缓冲口径（RS-01）：海外仓发货1天、杭州直发2天、FBA 0天；燕文两线（RT-D-EU2/RT-D-MX2）DDU后付B2C禁用且UN38.3缺失、时效不达标，本期零售件不入选。",
 "FBA口径：E列为附件03列示的两位小数报价（4.25/7.43/15.62/29.17 USD），成本测算以列示报价为准；G列构成式全精度为15.625/29.175，附件已四舍五入列示，尾差不调账。",
]:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=15)
    put(ws, r, 1, t, font=f_aux(), align=ALIGN_L, border=None); r += 1
ws.freeze_panes = "B5"

wb.save("/Users/pray/project/xpert/build/wb_partial.xlsx")
print("part1 saved; prop rows", prop_start, prop_end, "rate rows", rate_start, rate_end, "fba rows", fba_start, fba_end)
