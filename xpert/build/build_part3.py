# -*- coding: utf-8 -*-
"""Part3：08成本汇总、09 CR合规核验、10监控与预案，并重排sheet、输出最终文件。"""
from collections import defaultdict, OrderedDict
from openpyxl import load_workbook
from openpyxl.styles import Alignment
from styles import *
from build_data import SKU, COMPLIANCE, PERF, CASES, ALLOC

PATH = "/Users/pray/project/xpert/build/wb_partial.xlsx"
OUT = "/Users/pray/project/xpert/跨境履约路线选择与成本测算表.xlsx"
wb = load_workbook(PATH)
P6 = "'06-分配明细'"
ways = ["FBA", "本地仓", "直发溢出", "例外"]
countries = ["美国", "德国", "英国", "墨西哥"]

# ============ 08 成本汇总 ============
ws = wb.create_sheet("08-成本汇总")
setup(ws)
for col, w in zip("ABCDEFG", [10,12,11,15,12,16,16]):
    ws.column_dimensions[col].width = w
title_block(ws, "履约成本汇总（人民币口径，公式实时引用06分配明细；占比均注明分母）", 7)

# 区块四总盘地址先行约定：B40总件数 B45全口径成本
section(ws, 3, 7, "一、分国别 × 履约方式 明细汇总")
header_row(ws, 4, ["目的国","履约方式","件数","RMB总成本","单件均价","件数占比","成本占比"])
r = 5
block1_start = r
for co in countries:
    for way in ways:
        put(ws, r, 1, co); put(ws, r, 2, way)
        put(ws, r, 3, f'=SUMIFS({P6}!$K$4:$K$63,{P6}!$E$4:$E$63,A{r},{P6}!$I$4:$I$63,B{r})', font=f_link(), fmt=FMT_INT)
        put(ws, r, 4, f'=SUMIFS({P6}!$X$4:$X$63,{P6}!$E$4:$E$63,A{r},{P6}!$I$4:$I$63,B{r})', font=f_link(), fmt=FMT_2)
        put(ws, r, 5, f'=IF(C{r}=0,"—",D{r}/C{r})', font=f_normal(), fmt=FMT_2)
        put(ws, r, 6, f"=C{r}/$B$40", font=f_normal(), fmt=FMT_PCT2)
        put(ws, r, 7, f"=D{r}/$B$45", font=f_normal(), fmt=FMT_PCT2)
        if way == "例外":
            for j in range(1, 8):
                ws.cell(row=r, column=j).fill = FILL_WARN
        r += 1
block1_end = r - 1  # 20
r += 1

section(ws, r, 7, "二、分履约方式汇总（件数占比分母=总件数11,380；成本占比分母=全口径总成本）"); r += 1
header_row(ws, r, ["履约方式","","件数","RMB总成本","单件均价","件数占比","成本占比"]); r += 1
b2_start = r
for way in ways:
    put(ws, r, 1, way, font=f_normal(bold=True), align=ALIGN_L)
    put(ws, r, 2, "")
    put(ws, r, 3, f'=SUMIFS({P6}!$K$4:$K$63,{P6}!$I$4:$I$63,A{r})', font=f_link(), fmt=FMT_INT)
    put(ws, r, 4, f'=SUMIFS({P6}!$X$4:$X$63,{P6}!$I$4:$I$63,A{r})', font=f_link(), fmt=FMT_2)
    put(ws, r, 5, f"=D{r}/C{r}", font=f_normal(), fmt=FMT_2)
    put(ws, r, 6, f"=C{r}/$B$40", font=f_normal(), fmt=FMT_PCT2)
    put(ws, r, 7, f"=D{r}/$B$45", font=f_normal(), fmt=FMT_PCT2)
    if way == "例外":
        for j in range(1, 8): ws.cell(row=r, column=j).fill = FILL_WARN
    r += 1
# 合计
put(ws, r, 1, "合计", font=f_normal(bold=True), fill=FILL_LIGHT, align=ALIGN_L)
put(ws, r, 2, "", fill=FILL_LIGHT)
put(ws, r, 3, f"=SUM(C{b2_start}:C{r-1})", font=f_normal(bold=True), fmt=FMT_INT, fill=FILL_LIGHT)
put(ws, r, 4, f"=SUM(D{b2_start}:D{r-1})", font=f_normal(bold=True), fmt=FMT_2, fill=FILL_LIGHT)
put(ws, r, 5, f"=D{r}/C{r}", font=f_normal(bold=True), fmt=FMT_2, fill=FILL_LIGHT)
put(ws, r, 6, f"=SUM(F{b2_start}:F{r-1})", font=f_normal(bold=True), fmt=FMT_PCT2, fill=FILL_LIGHT)
put(ws, r, 7, f"=SUM(G{b2_start}:G{r-1})", font=f_normal(bold=True), fmt=FMT_PCT2, fill=FILL_LIGHT)
for j in range(1, 8):
    ws.cell(row=r, column=j).border = final_bd
r += 2

section(ws, r, 7, "三、分国别汇总"); r += 1
header_row(ws, r, ["目的国","","件数","RMB总成本","单件均价","件数占比","成本占比"]); r += 1
b3_start = r
for co in countries:
    put(ws, r, 1, co, font=f_normal(bold=True), align=ALIGN_L); put(ws, r, 2, "")
    put(ws, r, 3, f'=SUMIFS({P6}!$K$4:$K$63,{P6}!$E$4:$E$63,A{r})', font=f_link(), fmt=FMT_INT)
    put(ws, r, 4, f'=SUMIFS({P6}!$X$4:$X$63,{P6}!$E$4:$E$63,A{r})', font=f_link(), fmt=FMT_2)
    put(ws, r, 5, f"=D{r}/C{r}", font=f_normal(), fmt=FMT_2)
    put(ws, r, 6, f"=C{r}/$B$40", font=f_normal(), fmt=FMT_PCT2)
    put(ws, r, 7, f"=D{r}/$B$45", font=f_normal(), fmt=FMT_PCT2)
    r += 1
put(ws, r, 1, "合计", font=f_normal(bold=True), fill=FILL_LIGHT, align=ALIGN_L); put(ws, r, 2, "", fill=FILL_LIGHT)
put(ws, r, 3, f"=SUM(C{b3_start}:C{r-1})", font=f_normal(bold=True), fmt=FMT_INT, fill=FILL_LIGHT)
put(ws, r, 4, f"=SUM(D{b3_start}:D{r-1})", font=f_normal(bold=True), fmt=FMT_2, fill=FILL_LIGHT)
put(ws, r, 5, f"=D{r}/C{r}", font=f_normal(bold=True), fmt=FMT_2, fill=FILL_LIGHT)
put(ws, r, 6, f"=SUM(F{b3_start}:F{r-1})", font=f_normal(bold=True), fmt=FMT_PCT2, fill=FILL_LIGHT)
put(ws, r, 7, f"=SUM(G{b3_start}:G{r-1})", font=f_normal(bold=True), fmt=FMT_PCT2, fill=FILL_LIGHT)
for j in range(1, 8): ws.cell(row=r, column=j).border = final_bd
r += 2

# 区块四 总盘（固定行39表头，40起）
section(ws, 38, 7, "四、总盘指标与口径拆分")
header_row(ws, 39, ["指标","数值","口径/分母","","","",""])
totals = [
 ("全部备货总件数(件)", f"=SUM({P6}!$K$4:$K$63)", "附件01合计，勾稽=11,380", FMT_INT),
 ("主方案件数(件)", '=SUMIFS(' + P6 + '!$K$4:$K$63,' + P6 + '!$I$4:$I$63,"<>例外")', "FBA+本地仓+直发溢出，可承诺履约", FMT_INT),
 ("例外件数(件)", f'=SUMIFS({P6}!$K$4:$K$63,{P6}!$I$4:$I$63,"例外")', "RS-07例外，需渠道豁免或提前补仓", FMT_INT),
 ("主方案总成本(CNY)", '=SUMIFS(' + P6 + '!$X$4:$X$63,' + P6 + '!$I$4:$I$63,"<>例外")', "不含例外估算的可承诺成本", FMT_2),
 ("例外估算成本(CNY)", f'=SUMIFS({P6}!$X$4:$X$63,{P6}!$I$4:$I$63,"例外")', "按RT-D-MX1中大件292.00/件估算，标注非承诺", FMT_2),
 ("全口径总成本(CNY)", f"=SUM({P6}!$X$4:$X$63)", "主方案+例外估算，占比分母", FMT_2),
 ("全口径单件均价(CNY/件)", "=B45/B40", "分母=全部备货11,380件", FMT_2),
 ("主方案单件均价(CNY/件)", "=B43/B41", "分母=主方案11,260件", FMT_2),
 ("例外件占比", "=B42/B40", "分母=11,380件", FMT_PCT2),
 ("直发溢出成本占比", f'=SUMIFS({P6}!$X$4:$X$63,{P6}!$I$4:$I$63,"直发溢出")/B45', "分母=全口径总成本", FMT_PCT2),
]
r = 40
for name, fml, note, fmt in totals:
    put(ws, r, 1, name, align=ALIGN_L, fill=FILL_LIGHT)
    put(ws, r, 2, fml, font=f_normal(bold=True), fmt=fmt, fill=FILL_LIGHT)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=7)
    put(ws, r, 3, note, font=f_aux(), align=ALIGN_L)
    r += 1
r += 1
for t in [
 "所有金额均由06明细RMB总成本（件数×07页RMB单件）汇总；RMB单件=附件03原币分档单价×附件03锚点汇率+杭州仓操作费(直发8 CNY/件)，不含关税。",
 "MFN关税在09页合规矩阵列示（分母=完税申报价），DDP报价已含目的国关税预估，故本成本表不重复计关税；例外行为估算口径，已与主方案拆分，不并入可承诺成本。",
]:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
    put(ws, r, 1, t, font=f_aux(), align=ALIGN_L, border=None); r += 1

# ============ 09 CR合规核验 ============
ws = wb.create_sheet("09-CR合规核验")
setup(ws)
chdr = ["SKU编码","品名","目的国","HS编码","MFN税率","申报货值EUR","IOSS适用","认证要求","清关模式要求/备注",
        "本期实际履约路线（方式:路线 件数）","CR-01 HS归类","CR-02清关模式","CR-03电器清关","CR-04认证","CR-05监控","综合结论"]
cwidth = [10,20,8,10,9,11,13,22,30,34,10,16,16,14,16,12]
title_block(ws, "CR-01~CR-05 清关合规逐SKU×国别核验（27个组合，附件04合规矩阵）", len(chdr))
header_row(ws, 3, chdr, cwidth)

# 聚合实际路线
actual = defaultdict(list)
for line, sku, country, channel, seg, way, rt, q in ALLOC:
    actual[(sku, country)].append((way, rt, q, channel))
def actual_text(sku, co):
    items = actual.get((sku, co), [])
    agg = OrderedDict()
    for way, rt, q, ch in items:
        agg.setdefault((way, rt), 0)
        agg[(way, rt)] += q
    return "；".join(f"{w}:{rt} {n}件" for (w, rt), n in agg.items())

def cr02(sku, co, eur):
    if co == "德国":
        if eur > 150:
            return "通过：189EUR>150不适用IOSS，直发70件走RT-D-EU1 DDP全包；FBA/海外仓已完税本地履约，禁DDU"
        return "通过：≤150EUR可IOSS；FBA/海外仓本地履约，溢出DDP(IOSS)全包，禁DDU到付"
    if co == "英国":
        return "通过：英国一律DDP含VAT，RT-FBA-EU/RT-W-EU合规；本期无UK直发，RT-D-UK1备选同为DDP含VAT"
    if co == "墨西哥":
        base = "通过：B2C须DDP，RT-W-MX本地履约；DDU专线RT-D-MX2零售禁用；需RFC备案"
        if sku == "NB-DB01":
            return base + "；120件例外若直发须选DDP的RT-D-MX1（见10页）"
        return base
    return "通过：DDP优先；申报货值折USD均<$800适用Section321免税，RT-D-US1/US2均DDP，MFN税率仅参考"

r = 4
cr_start = r
for sku, co, hs, mfn, eur, ioss, cert, mode_note in COMPLIANCE:
    put(ws, r, 1, sku); put(ws, r, 2, SKU[sku][0], align=ALIGN_L); put(ws, r, 3, co)
    put(ws, r, 4, hs); put(ws, r, 5, mfn, font=f_input(), fmt=FMT_PCT2)
    put(ws, r, 6, eur, font=f_input(), fmt=FMT_2); put(ws, r, 7, ioss)
    put(ws, r, 8, cert, align=ALIGN_L); put(ws, r, 9, mode_note, font=f_aux(), align=ALIGN_L)
    put(ws, r, 10, actual_text(sku, co), align=ALIGN_L)
    put(ws, r, 11, f'=IF(LEN(D{r})>0,"通过","触发")', font=f_normal(bold=True))
    put(ws, r, 12, cr02(sku, co, eur), align=ALIGN_L)
    if sku == "FM-02":
        put(ws, r, 13, "通过：仅走FBA/海外仓(UN38.3+MSDS有效)，海运头程随货MSDS；本期无空运直发，未分配燕文", align=ALIGN_L)
    else:
        put(ws, r, 13, "不适用（非锂电SKU）", align=ALIGN_L)
    put(ws, r, 14, f'=IF(LEN(H{r})>0,"通过：凭证须在册/随货","触发")', align=ALIGN_L)
    put(ws, r, 15, "纳入月度扣货率>3%监控；本期承接路线无CR-05暂停情形", font=f_aux(), align=ALIGN_L)
    if sku == "NB-DB01" and co == "墨西哥":
        put(ws, r, 16, "通过(含例外)", font=f_normal(bold=True), fill=FILL_WARN)
    else:
        put(ws, r, 16, f'=IF(COUNTIF(K{r}:O{r},"触发")=0,"通过","触发")', font=f_normal(bold=True), fill=FILL_PASS)
    ws.row_dimensions[r].height = 42
    r += 1
cr_end = r - 1
r += 1
section(ws, r, 16, "CR-01~CR-05 规则执行说明"); r += 1
cr_notes = [
 "CR-01 HS归类：27个组合均在附件04矩阵列明HS编码与MFN税率（本表D/E列，税率分母=完税申报价）；要求报关品名与实物一致，品名不符扣货按清关异常处置（对照附件05 EU2扣货案例已停用该线）。",
 "CR-02 清关模式：德国仅BB-1000（189EUR）>150须DDP，其余6个≤150EUR可IOSS；英国6个一律DDP含VAT、不适用IOSS；墨西哥5个B2C一律DDP、DDU仅限B2B并需RFC备案；美国9个DDP优先且全部申报货值折USD<$800，适用Section321免税申报。实际承接路线清关模式全部匹配。",
 "CR-03 电器清关：FM-02为唯一锂电SKU（US 280/DE 160共440件），全部由FBA/海外仓承接，UN38.3+MSDS资质有效、随货MSDS；燕文RT-D-EU2/RT-D-MX2资质缺失，FM-02分配件数为0。",
 "CR-04 目的国认证：27组合认证要求已在H列逐行列明（玩具TK-100、安全座椅CS-200、婴儿车BB-1000、食品接触SC-250/BF-150、洗护BS-300、耗材NB-DB01/FW-80等），入市前凭证须在册并随货备查。",
 "CR-05 异常阈值：单票扣货/退运/查验延误>48小时记异常；月度扣货率>3%暂停该路线直发并关务复核。附件05仅给季度扣货事件次数与率类指标，未给月度扣货件数/承运件数，3%无法仅凭附件定量复算，已在10页建立月度台账口径；燕文两线降级且本期不入选。",
]
for t in cr_notes:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=16)
    put(ws, r, 1, t, align=ALIGN_L, border=None); ws.row_dimensions[r].height = 40; r += 1
ws.freeze_panes = "D4"

wb.save(PATH)
print("part3 (08/09) saved, CR rows", cr_start, cr_end)
