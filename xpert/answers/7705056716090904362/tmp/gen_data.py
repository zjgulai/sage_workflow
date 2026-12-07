#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7705056716090904362 商品下架与召回协同工作流 > 提交商品下架审批
SKU：CS-200 提篮式安全座椅（安全座椅，卡扣弹簧疲劳缺陷 → 全SKU安全召回下架）
生成 attachments 5份 + deliverables 1份 + tmp/stats.json
所有数字可由附件复算：批次库存矩阵/渠道月度销量/成本参数全部显式给出。
"""
import json, os, sys
sys.path.insert(0, "/Users/pray/project/xpert/tmp")
import openpyxl
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all

BASE = "/Users/pray/project/xpert/answers/7705056716090904362"
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")

# ============ SKU 基础（与 SKU总表/库存快照一致） ============
SKU = "CS-200"; NAME = "提篮式安全座椅"
COST = 58.0; ASP = 118.0          # 采购成本 / 近90天实际成交均价USD
PRICE = 139.0                     # 建议零售价（SKU总表）
APPROVAL_NO = "XL-2025-041"       # 下架审批编号（与任务D共用）
DECISION_DATE = "2025-11-01"

# ============ 库存（库存快照 2025-10-31） ============
# 杭州625 + FBA美西138 + FBA欧洲183 + 墨西哥61 = 仓内1,005；在途238；合计1,245
LOC = [("杭州仓", 625), ("FBA美西", 138), ("FBA欧洲", 183), ("墨西哥海外仓", 61), ("在途", 238)]
STOCK_ALL = sum(x[1] for x in LOC)          # 1,245
# 在途目的地拆分
TRANSIT_SPLIT = [("FBA美西", 120), ("FBA欧洲", 80), ("墨西哥海外仓", 38)]  # =238

# ============ 批次（24个批次 L25-072~L25-095；受影响=L25-081~095 共15批） ============
BATCH_NON = [  # 非受影响 9 批，合计473
    ("L25-072", 48), ("L25-073", 52), ("L25-074", 50), ("L25-075", 55),
    ("L25-076", 45), ("L25-077", 58), ("L25-078", 60), ("L25-079", 52), ("L25-080", 53),
]
BATCH_AFF = [   # 受影响 15 批，合计772
    ("L25-081", 64), ("L25-082", 62), ("L25-083", 61), ("L25-084", 57), ("L25-085", 52),
    ("L25-086", 51), ("L25-087", 51), ("L25-088", 48), ("L25-089", 48), ("L25-090", 48),
    ("L25-091", 47), ("L25-092", 47), ("L25-093", 46), ("L25-094", 45), ("L25-095", 45),
]
BATCHES = [(b, s, False) for b, s in BATCH_NON] + [(b, s, True) for b, s in BATCH_AFF]
assert sum(s for _, s, _ in BATCHES) == STOCK_ALL, sum(s for _, s, _ in BATCHES)
BATCH_AFF_TOTAL = sum(s for _, s, a in BATCHES if a)   # 772
BATCH_NON_TOTAL = STOCK_ALL - BATCH_AFF_TOTAL         # 473

# 批次×分仓矩阵：每个分仓按批次占比分摊，最大余数法取整，行合计=分仓总量
batch_names = [b for b, _, _ in BATCHES]
batch_size = {b: s for b, s, _ in BATCHES}
batch_aff = {b: a for b, _, a in BATCHES}
matrix = {loc: {} for loc, _ in LOC}
for loc, total in LOC:
    raw = {b: total * batch_size[b] / STOCK_ALL for b in batch_names}
    base_i = {b: int(raw[b]) for b in batch_names}
    resid = total - sum(base_i.values())
    # 余数从大到小补
    order = sorted(batch_names, key=lambda b: raw[b] - base_i[b], reverse=True)
    for b in order[:resid]:
        base_i[b] += 1
    matrix[loc] = base_i
# 校验分仓合计
for loc, total in LOC:
    assert sum(matrix[loc].values()) == total, (loc, sum(matrix[loc].values()), total)
# 受影响/非受影响件数（按批次汇总）
aff_units = sum(matrix[loc][b] for loc, _ in LOC for b in batch_names if batch_aff[b])
non_units = STOCK_ALL - aff_units
AFF_PCT = aff_units / STOCK_ALL

# ============ 近90天渠道×月度销量（2025-08-01~10-31，CS-200，USD口径） ============
# 7渠道 × 3月；件数合计1,008；订单数≈件数/1.05
CH = ["Amazon US", "Amazon EU", "Shopify独立站", "TikTok Shop", "Mercado Libre墨西哥", "天猫国际/京东国际", "线下门店"]
SALES = {  # channel -> (Aug件数, Sep件数, Oct件数)
    "Amazon US": (108, 114, 121),
    "Amazon EU": (64, 67, 71),
    "Shopify独立站": (45, 47, 49),
    "TikTok Shop": (38, 40, 43),
    "Mercado Libre墨西哥": (29, 30, 32),
    "天猫国际/京东国际": (19, 20, 21),
    "线下门店": (16, 17, 17),
}
MONTHS = ["2025-08", "2025-09", "2025-10"]
TOT_UNITS = sum(sum(v) for v in SALES.values())          # 1,008
# 月度订单=件数×0.952取整；渠道/合计订单数以月度行加总为准
MONTHLY_ORDERS = {(c, m): round(u * 0.952) for c in CH for m, u in zip(MONTHS, SALES[c])}
TOT_ORDERS = sum(MONTHLY_ORDERS.values())                # ≈960
# FBA渠道（Amazon US/EU）占比用于逆向物流费分摊
FBA_CH = {"Amazon US", "Amazon EU"}
FBA_UNITS = sum(sum(SALES[c]) for c in FBA_CH)           # 545
NONFBA_UNITS = TOT_UNITS - FBA_UNITS                    # 463

# ============ 成本参数（附件05） ============
REFUND_RATE = 0.85        # 召回退款率：窗口件数×85%（15%已退/无法联系/放弃）
RETURN_SHIP = 8.0         # 非FBA渠道退货运费补贴 USD/件
SUPPLIER_REC = 0.60       # 受影响批次供应商采购成本补偿比例
SUPPLIER_SHIP = 6.0       # 退供应商逆向运费 USD/件（品牌承担）
DESTROY_FEE = 3.0         # 非受影响批次销毁处理费 USD/件
OPS_COST = 12000.0        # 客服加班+客户通知+法务合规一揽子 USD
RECALL_FEE_FBA = 0.5      # FBA渠道召回件FBA逆向处理费 USD/件
# 渠道政策（附件05要点用）

# ============ 成本测算 ============
refund_units_i = int(round(TOT_UNITS * REFUND_RATE))   # 857件（整数）
refund_amt = refund_units_i * ASP                      # 101,126
nonfba_refund_units = refund_units_i * (NONFBA_UNITS / TOT_UNITS)   # ~393.6
nonfba_ship = nonfba_refund_units * RETURN_SHIP        # ~3,149
fba_refund_units = refund_units_i - nonfba_refund_units
fba_fee = fba_refund_units * RECALL_FEE_FBA            # ~232
# 库存处置
aff_brand_cost = aff_units * (COST * (1 - SUPPLIER_REC) + SUPPLIER_SHIP)  # 受影响净损失
non_brand_cost = non_units * (COST + DESTROY_FEE)                          # 非受影响销毁
supplier_recovery = aff_units * COST * SUPPLIER_REC                        # 供应商补偿(收益)
inv_loss = aff_brand_cost + non_brand_cost
# 汇总（扣除采购订单取消节省：PO-2025-141余量86件×58=4,988USD）
PO_SAVING = 86 * COST
total_cost = refund_amt + nonfba_ship + fba_fee + inv_loss + OPS_COST - PO_SAVING

stats = dict(
    stock_all=STOCK_ALL, aff_units=aff_units, non_units=non_units,
    aff_pct=round(AFF_PCT * 100, 1),
    tot_units=TOT_UNITS, tot_orders=TOT_ORDERS, fba_units=FBA_UNITS, nonfba_units=NONFBA_UNITS,
    refund_units=refund_units_i, refund_amt=refund_amt,
    nonfba_ship=round(nonfba_ship, 1), fba_fee=round(fba_fee, 1),
    aff_brand_cost=round(aff_brand_cost, 1), non_brand_cost=round(non_brand_cost, 1),
    supplier_recovery=round(supplier_recovery, 1), inv_loss=round(inv_loss, 1),
    total_cost=round(total_cost, 1),
)
print(json.dumps(stats, ensure_ascii=False, indent=1))

# ================= 附件01 召回事件与风险评估 =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "事件时间线"
write_title(ws, "棉朵BloomBaby · CS-200安全召回事件时间线与风险评估（基准日2025-11-01）", 6)
ws.append(["时间", "来源", "事件", "证据/单号", "影响判定"])
style_header(ws, 2, 6)
rows = [
    ("2025-10-22", "Amazon EU卖家绩效团队", "收到EU站买家安全投诉2起：卡扣在使用中意外弹开", "Case EU-4471/EU-4489", "疑似产品缺陷，触发内部核查"),
    ("2025-10-24", "独立站/邮件客服", "Shopify美国站收到同类卡扣投诉1起", "TK-2025-0917", "跨渠道复现，缺陷非单站问题"),
    ("2025-10-27", "供应商宁波XX塑业", "出具批次QC复核：L25-081~L25-095批次卡扣弹簧疲劳强度低于标准", "QC-RPT-2025-118", "确认受影响批次15个"),
    ("2025-10-28", "法务合规部", "评估EU GPSR与美国CPSC风险：安全座椅属强制性召回情形", "法务意见FX-2025-209", "建议全SKU安全召回"),
    ("2025-10-30", "商品中心", "提交下架审批申请 XL-2025-041", "—", "待审批"),
    ("2025-11-01", "审批链", "审批链全部签核通过（见附件04）", "XL-2025-041", "批准全渠道下架+安全召回"),
]
for r in rows: ws.append(list(r))
autowidth(ws, [12, 22, 52, 18, 30]); wrap_all(ws)

ws2 = wb.create_sheet("缺陷与批次范围")
write_title(ws2, "缺陷描述与受影响批次范围", 5)
ws2.append(["项目", "内容", "", "", ""]); ws2.append(["缺陷机理", "卡扣弹簧疲劳断裂风险：受影响批次弹簧硬度与疲劳寿命低于QC标准，使用中存在非预期解锁可能", "", "", ""])
ws2.append(["受影响批次", "L25-081 ~ L25-095 共15个批次（2025年6月-8月投产）", "", "", ""])
ws2.append(["受影响批次库存占比", pct(BATCH_AFF_TOTAL, STOCK_ALL) + "（批次合计772件/总库存1,245件）", "", "", ""])
ws2.append(["召回范围决策", "全SKU召回：缺陷机理涉及同模具相邻批次且零售端无法逐件验证批次，按安全召回从严处理；非受影响批次库存同步下架销毁", "", "", ""])
ws2.append(["风险等级", "S1（人身安全风险）→ 触发强制性召回与全渠道下架", "", "", ""])
ws2.append(["涉及市场", "全部在售渠道：Amazon US/EU、Shopify、TikTok Shop、Mercado Libre墨西哥、天猫国际/京东国际、线下门店", "", "", ""])
for rr in ws2.iter_rows(min_row=2):
    for c in rr: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")
autowidth(ws2, [16, 110])

ws3 = wb.create_sheet("监管与平台通知")
write_title(ws3, "监管/平台通知与申报要求", 5)
ws3.append(["渠道/辖区", "通知要求", "时限", "责任方", "状态"])
style_header(ws3, 2, 5)
for r in [
    ("Amazon EU", "GPSR安全召回流程：提交召回计划并停售ASIN", "审批后24h内提交", "海外运营-欧洲组", "待执行"),
    ("Amazon US", "Seller Central召回申请+下架", "审批后24h内", "海外运营-美国组", "待执行"),
    ("EU监管", "向德国联邦机构（BVL）提交Safety Gate预警", "审批后48h内", "法务合规部", "待执行"),
    ("美国CPSC", "评估是否触发Section15报告（自知缺陷之日起24h评估窗口）", "审批后24h内评估", "法务合规部", "待评估"),
    ("TikTok Shop/Shopify/ML/天猫京东/线下", "各渠道下架指引执行+客户通知", "按附件04时点表", "渠道运营", "待执行"),
]: ws3.append(list(r))
autowidth(ws3, [24, 56, 16, 22, 12]); wrap_all(ws3)
wb.save(os.path.join(ATT, "附件01_召回事件与风险评估.xlsx"))
print("att01")

# ================= 附件02 库存与渠道暴露明细 =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "分仓库存总览"
write_title(ws, "CS-200分仓库存与暴露明细（快照2025-10-31）", 7)
ws.append(["分仓/位置", "现货(件)", "在途(件)", "合计(件)", "占总库存", "处置方式", "备注"])
style_header(ws, 2, 7)
for loc, total in LOC:
    transit = dict(TRANSIT_SPLIT).get(loc, 0)
    stock = total - transit
    if loc == "在途":
        stock = 0; transit = 238
    disp = "到仓即隔离，按批次属性处置（受影响退供应商/非受影响销毁）" if loc == "在途" else "就地隔离封存，按批次属性处置"
    ws.append([loc, stock, transit, total, pct(total, STOCK_ALL), disp, "FBA美西在途120件尝试拒收，其余到仓处置"] if loc == "在途" else [loc, stock, transit, total, pct(total, STOCK_ALL), disp, ""])
autowidth(ws, [14, 10, 10, 10, 12, 50, 30]); wrap_all(ws)
ws.append(["合计", 1005, 238, STOCK_ALL, "100%", "—", "仓内1,005+在途238=1,245"])
for c in ws[ws.max_row]: c.font = openpyxl.styles.Font(bold=True)

ws2 = wb.create_sheet("批次×分仓明细")
write_title(ws2, "CS-200批次×分仓库存矩阵（件）——受影响批次=L25-081~L25-095", 8)
ws2.append(["批次", "是否受影响", "杭州仓", "FBA美西", "FBA欧洲", "墨西哥海外仓", "在途", "批次合计"])
style_header(ws2, 2, 8)
for b, s, aff in BATCHES:
    ws2.append([b, "受影响" if aff else "非受影响", matrix["杭州仓"][b], matrix["FBA美西"][b], matrix["FBA欧洲"][b], matrix["墨西哥海外仓"][b], matrix["在途"][b], sum(matrix[l][b] for l, _ in LOC)])
ws2.append(["合计", "", sum(matrix["杭州仓"].values()), sum(matrix["FBA美西"].values()), sum(matrix["FBA欧洲"].values()), sum(matrix["墨西哥海外仓"].values()), sum(matrix["在途"].values()), STOCK_ALL])
for c in ws2[ws2.max_row]: c.font = openpyxl.styles.Font(bold=True)
ws2.append([]); ws2.append(["受影响批次合计", "", "", "", "", "", "", aff_units])
ws2.append(["非受影响批次合计", "", "", "", "", "", "", non_units])
ws2.append(["校验", f"受影响{aff_units}+非受影响{non_units}={aff_units+non_units}；分仓合计=625/138/183/61/238=1,245", "", "", "", "", "", "", ""])
autowidth(ws2, [10, 12, 9, 9, 9, 12, 9, 10]); wrap_all(ws2)

ws3 = wb.create_sheet("在途拆分与渠道状态")
write_title(ws3, "在途件目的地拆分与各渠道Listing状态", 6)
ws3.append(["项目", "明细", "", "", "", ""]); ws3.append(["在途238件拆分", "FBA美西120 / FBA欧洲80 / 墨西哥海外仓38", "", "", "", ""])
ws3.append(["渠道Listing状态", "Amazon US/EU在售正常；Shopify/TikTok/ML/天猫京东在售；线下门店有库存陈列", "", "", "", ""])
ws3.append(["广告状态", "Amazon广告仍在投放（须立即暂停，见附件04冻结规则）", "", "", "", ""])
ws3.append(["采购在途", "PO-2025-141余量86件原定11-20到杭州仓——审批后取消", "", "", "", ""])
for rr in ws3.iter_rows(min_row=2):
    for c in rr: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")
autowidth(ws3, [18, 100])
wb.save(os.path.join(ATT, "附件02_库存与渠道暴露明细.xlsx"))
print("att02")

# ================= 附件03 近90天订单与客户影响 =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "渠道×月度销量"
write_title(ws, "CS-200近90天分渠道月度销量（2025-08-01~10-31，统一折算USD）", 7)
ws.append(["渠道", "月份", "订单数", "销售件数", "成交均价USD", "GMV(USD)", "渠道类型"])
style_header(ws, 2, 7)
ch_type = {"Amazon US": "FBA", "Amazon EU": "FBA", "Shopify独立站": "自营平台", "TikTok Shop": "自营平台", "Mercado Libre墨西哥": "第三方平台", "天猫国际/京东国际": "第三方平台", "线下门店": "线下"}
grand_u = grand_o = grand_g = 0
for c in CH:
    for i, m in enumerate(MONTHS):
        u = SALES[c][i]; o = MONTHLY_ORDERS[(c, m)]
        g = u * ASP
        ws.append([c, m, o, u, ASP, round(g, 2), ch_type[c]])
        grand_u += u; grand_o += o; grand_g += g
ws.append(["合计", "—", grand_o, grand_u, "—", round(grand_g, 2), "—"])
for c in ws[ws.max_row]: c.font = openpyxl.styles.Font(bold=True)
autowidth(ws, [20, 10, 9, 10, 11, 12, 12]); wrap_all(ws)

ws2 = wb.create_sheet("客户影响测算")
write_title(ws2, "召回客户影响测算（口径见'口径说明'）", 4)
ws2.append(["项目", "数值", "口径/公式", "备注"])
style_header(ws2, 2, 4)
impact_rows = [
    ("90天窗口销售件数", TOT_UNITS, "渠道×月度销量合计", "2025-08-01~10-31"),
    ("90天窗口订单数", TOT_ORDERS, "件数×0.952四舍五入", "件数/订单≈1.05"),
    ("退款率", "85%", "附件05参数REFUND_RATE", "15%视为已退/无法联系/放弃"),
    ("预计退款件数", refund_units_i, f"{TOT_UNITS}×85%={TOT_UNITS*REFUND_RATE:.1f}→取整{refund_units_i}", ""),
    ("退款金额USD", round(refund_amt, 0), f"{refund_units_i}件×成交均价{ASP}", "全额退款含税前商品价"),
    ("非FBA渠道退款件数", round(nonfba_refund_units, 1), f"{refund_units_i}×{NONFBA_UNITS}/{TOT_UNITS}", "Shopify/TikTok/ML/天猫京东/线下"),
    ("FBA渠道退款件数", round(fba_refund_units, 1), "其余部分", "Amazon US/EU，平台承担逆向物流"),
    ("在库+在途召回件数", STOCK_ALL, "附件02合计", "1,245件全部隔离处置"),
    ("受影响批次件数", aff_units, "批次×分仓矩阵汇总", "占总库存" + pct(aff_units, STOCK_ALL)),
    ("未来6个月预计损失GMV", "约25.1万USD", "月销354件(2025-10)×118×6", "定性参考，下架期假设6个月"),
]
for r in impact_rows: ws2.append(list(r))
autowidth(ws2, [22, 14, 40, 36]); wrap_all(ws2)

ws3 = wb.create_sheet("口径说明")
write_title(ws3, "口径说明", 2)
ws3.append(["字段", "口径"]); style_header(ws3, 2, 2)
for a, b in [
    ("统计窗口", "2025-08-01~2025-10-31近90天，与渠道订单流水口径一致"),
    ("币种", "全部折算USD（汇率锚点USD/CNY 7.10），原币订单按当日汇率折算"),
    ("成交均价", "CS-200近90天实际成交均价118USD（建议零售价139，含促销折扣）"),
    ("订单数", "按件数×0.952取整估算（件数/订单≈1.05），与渠道月度表一致"),
    ("退款率", "85%为审批测算参数（附件05），实际处置以任务D跟踪台账为准"),
    ("受影响批次", "L25-081~L25-095，库存按批次×分仓矩阵归集（附件02）"),
    ("在途", "238件含FBA美西120/FBA欧洲80/墨西哥38，到仓即隔离"),
]: ws3.append([a, b])
autowidth(ws3, [14, 100]); wrap_all(ws3)
wb.save(os.path.join(ATT, "附件03_近90天订单与客户影响.xlsx"))
print("att03")

# ================= 附件04 下架审批规则与审批链 =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "召回等级与触发规则"
write_title(ws, "下架/召回审批规则 DL-2025（2025-11版）", 4)
ws.append(["规则编号", "规则内容", "适用条件", "权威参数"]); style_header(ws, 2, 4)
for r in [
    ("DL-01", "召回等级定义：S1人身安全风险（伤害/死亡可能）→强制性召回；S2功能失效无安全风险→评估召回；S3质量投诉→限期整改", "缺陷报告+QC复核+法务评估", "本案=S1"),
    ("DL-02", "S1触发条件：确认缺陷影响批次≥1个 或 跨渠道≥2起安全投诉 或 监管/平台正式通知", "本案三项全部满足", "全渠道立即下架"),
    ("DL-03", "下架范围：S1安全召回默认全SKU全渠道下架；如需保留部分渠道须CEO特批+法务书面意见", "本案全SKU", "7渠道全下架"),
    ("DL-04", "库存冻结：审批通过后2h内所有分仓库存置'冻结'状态，停止一切出库/调拨/售卖", "全部在库+在途", "1,245件"),
    ("DL-05", "渠道动作时限：FBA渠道24h内提交召回申请并停售；自营平台48h内下架；第三方平台72h内下架", "见附件04时点表", "分渠道SLA"),
    ("DL-06", "采购冻结：暂停该SKU全部未交PO，已下单未发货量取消（供应商承担已投料成本按合同）", "PO-2025-141余量86件", "节省采购约4,988USD"),
    ("DL-07", "广告冻结：审批通过后4h内暂停该SKU全部广告活动（含SB/SD/品牌词）", "Amazon广告", "—"),
    ("DL-08", "申报材料：事件说明/缺陷证据/批次清单/库存暴露/成本测算/渠道计划/审批签核", "本申请表", "7项齐全"),
]: ws.append(list(r))
autowidth(ws, [10, 80, 30, 22]); wrap_all(ws)

ws2 = wb.create_sheet("审批链与SLA")
write_title(ws2, "下架审批链与各环节SLA（S1安全召回）", 5)
ws2.append(["顺序", "审批角色", "职责", "SLA", "签核状态"]); style_header(ws2, 3, 5)
for r in [
    (1, "渠道运营经理", "发起申请、渠道影响评估", "发起后4h", "已签核"),
    (2, "品类总监", "SKU战略影响与替代方案评估", "8h", "已签核"),
    (3, "法务合规负责人", "召回等级认定、监管申报义务", "12h", "已签核"),
    (4, "供应链中心负责人", "库存冻结与逆向物流可行性", "12h", "已签核"),
    (5, "CEO", "S1安全召回最终决策", "24h", "已签核"),
]: ws2.append(list(r))
ws2.append([]); ws2.append(["说明", "S1安全召回为'先斩后奏'事项：渠道运营可先行冻结止损，审批链并行推进，总时限24h；全部签核后执行附件04时点表", "", "", ""])
for c in ws2[ws2.max_row]: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")
autowidth(ws2, [8, 22, 46, 10, 12]); wrap_all(ws2)

ws3 = wb.create_sheet("渠道下架时点表")
write_title(ws3, "分渠道下架执行时点表（审批通过后起算）", 6)
ws3.append(["渠道", "下架动作", "时限", "验证方式", "责任人", "客户通知"]); style_header(ws3, 2, 6)
for r in [
    ("Amazon US", "提交召回申请+停售ASIN+广告暂停", "24h", "卖家后台状态截图", "海外运营-美国", "平台召回通知"),
    ("Amazon EU", "GPSR召回流程+停售+广告暂停", "24h", "卖家后台状态截图", "海外运营-欧洲", "平台召回通知"),
    ("Shopify独立站", "下架产品页+购物车拦截+邮件通知", "48h", "页面404验证", "独立站运营", "邮件/站内信"),
    ("TikTok Shop", "下架商品+达人佣金冻结+短视频置灰", "72h", "店铺后台验证", "TikTok运营", "平台通知+私信"),
    ("Mercado Libre墨西哥", "下架listing+库存冻结", "72h", "卖家后台验证", "拉美运营", "平台通知"),
    ("天猫国际/京东国际", "下架链接+库存冻结+平台报备", "72h", "店铺后台验证", "国内渠道运营", "平台通知"),
    ("线下门店", "撤柜下架+会员名单登记", "7天", "巡店照片", "线下运营", "到店/电话通知"),
]: ws3.append(list(r))
autowidth(ws3, [18, 44, 8, 20, 18, 22]); wrap_all(ws3)
wb.save(os.path.join(ATT, "附件04_下架审批规则与审批链.xlsx"))
print("att04")

# ================= 附件05 处置成本参数与渠道政策 =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "成本参数"
write_title(ws, "召回处置成本参数表（审批测算口径）", 4)
ws.append(["参数编号", "参数", "数值", "适用范围/说明"]); style_header(ws, 2, 4)
for r in [
    ("C-01", "成交均价ASP", f"{ASP} USD/件", "近90天实际成交均价（建议零售价139含税前）"),
    ("C-02", "召回退款率", "85%", "窗口件数×85%计提退款（15%已退/无法联系/放弃）"),
    ("C-03", "退款方式", "全额退款（退货）", "安全召回不设'仅退款不退货'选项"),
    ("C-04", "非FBA退货运费补贴", f"{RETURN_SHIP} USD/件", "Shopify/TikTok/ML/天猫京东/线下渠道"),
    ("C-05", "FBA逆向物流", "平台承担", "Amazon渠道退货运费由平台承担，另计FBA处理费"),
    ("C-06", "FBA召回件处理费", f"{RECALL_FEE_FBA} USD/件", "FBA渠道退款件逆向处理"),
    ("C-07", "采购成本", f"{COST} USD/件", "SKU总表口径"),
    ("C-08", "受影响批次供应商补偿", "采购成本60%", "L25-081~095批次，品牌承担40%成本+退运费"),
    ("C-09", "退供应商运费", f"{SUPPLIER_SHIP} USD/件", "品牌承担（国内仓间调拨+供应商退货）"),
    ("C-10", "非受影响批次销毁费", f"{DESTROY_FEE} USD/件", "销毁/粉碎处理费，采购成本全损"),
    ("C-11", "运营一揽子成本", f"{OPS_COST} USD", "客服加班+客户通知+法务合规+公关监测"),
    ("C-12", "换货选项", "供应商直发改进批次", "预计2025-12-15起到货；换货件按原价结算，成本另计"),
]: ws.append(list(r))
autowidth(ws, [10, 26, 26, 70]); wrap_all(ws)

ws2 = wb.create_sheet("渠道召回政策要点")
write_title(ws2, "各渠道召回政策要点", 4)
ws2.append(["渠道", "政策要点", "对成本的影响", "备注"]); style_header(ws2, 2, 4)
for r in [
    ("Amazon US/EU", "召回申请后平台审核2-5工作日；客户退款由平台先行垫付，卖家承担退款+移除费", "退款由平台执行，卖家侧成本=退款金额+FBA处理费", "EU站须同步提交Safety Gate"),
    ("Shopify独立站", "自营退款，无平台垫付；退货地址为杭州仓或指定海外仓", "退款+退货运费补贴8USD/件", "邮件通知须保留送达证据"),
    ("TikTok Shop", "平台介入纠纷率高，召回须提供QC证据；达人佣金冻结", "退款+补偿可能含达人违约金", "短视频素材同步下架"),
    ("Mercado Libre", "西语客服响应要求高；平台可代退", "退款+跨境退货运费高", "墨西哥仓就近退件"),
    ("天猫国际/京东国际", "平台报备后执行；国内消费者保护要求高", "退款+国内退货运费", "须同步报备平台治理部门"),
    ("线下门店", "会员体系登记购买记录，电话/到店通知", "退款+门店人力", "北美3家+国内2家"),
]: ws2.append(list(r))
autowidth(ws2, [20, 56, 44, 34]); wrap_all(ws2)

ws3 = wb.create_sheet("供应商责任条款")
write_title(ws3, "供应商责任条款（采购合同摘录）", 3)
ws3.append(["条款", "内容", "本案适用"]); style_header(ws3, 2, 3)
for r in [
    ("质量缺陷召回", "因供应商质量缺陷导致的召回，供应商按采购成本60%补偿受影响批次货款", "受影响批次772件×58×60%≈26,870USD补偿"),
    ("非受影响批次", "供应商不承担非受影响批次损失（经双方确认缺陷限于L25-081~095）", "非受影响473件品牌全损"),
    ("退货运费", "受影响批次退回供应商运费由品牌承担", "772件×6USD≈4,632USD"),
    ("替代供货", "供应商承诺改进批次12-15前可供货换货选项", "换货件按原价结算"),
]: ws3.append(list(r))
autowidth(ws3, [16, 90, 50]); wrap_all(ws3)
wb.save(os.path.join(ATT, "附件05_处置成本参数与渠道政策.xlsx"))
print("att05")

# ================= Deliverable 下架审批申请表 =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "申请概要"
write_title(ws, "棉朵BloomBaby · 商品下架审批申请表", 4)
ws.append(["审批编号", APPROVAL_NO, "申请日期", DECISION_DATE]); style_header(ws, 2, 4)
ws.append(["申请人", "海外运营中心-渠道运营经理", "审批类型", "S1安全召回·全渠道下架"])
ws.append(["商品", f"{SKU} {NAME}", "涉及市场", "全部7个在售渠道"])
ws.append(["事件摘要", "卡扣弹簧疲劳缺陷（批次L25-081~L25-095），跨渠道安全投诉+供应商QC确认+法务评估，触发强制性召回", "", ""])
ws.append(["召回范围", "全SKU下架+全渠道停售；库存1,245件隔离处置；90天窗口1,008件进入客户退款流程", "", ""])
ws.append(["预计总成本", f"约{total_cost/10000:.1f}万美元USD", "测算明细见'客户影响与成本测算'（已扣采购节省4,988USD）", ""])
ws.append(["审批链", "渠道运营→品类总监→法务合规→供应链中心→CEO（24h时限，已全部签核）", "", ""])
autowidth(ws, [14, 80, 30, 40]); wrap_all(ws)

ws2 = wb.create_sheet("召回范围与库存处置")
write_title(ws2, "召回范围与库存处置方案", 8)
ws2.append(["分仓", "现货", "在途", "合计", "受影响批次", "非受影响批次", "处置方式", "预计净损失USD"])
style_header(ws2, 2, 8)
for loc, total in LOC:
    transit = dict(TRANSIT_SPLIT).get(loc, 0)
    stock = total - transit
    aff_l = sum(matrix[loc][b] for b in batch_names if batch_aff[b])
    non_l = total - aff_l
    loss_l = aff_l * (COST * (1 - SUPPLIER_REC) + SUPPLIER_SHIP) + non_l * (COST + DESTROY_FEE)
    ws2.append([loc, stock, transit, total, aff_l, non_l, "受影响退供应商/非受影响销毁", round(loss_l, 1)])
ws2.append(["合计", 1005, 238, STOCK_ALL, aff_units, non_units, "—", round(inv_loss, 1)])
for c in ws2[ws2.max_row]: c.font = openpyxl.styles.Font(bold=True)
ws2.append([])
ws2.append(["说明", "受影响批次供应商按采购成本60%补偿（约26,870USD），品牌承担40%成本+退运费6USD/件；非受影响批次全损销毁（成本+3USD/件处理费）；在途238件到仓即隔离按批次处置，FBA美西在途120件尝试拒收", "", "", "", "", "", ""])
for c in ws2[ws2.max_row]: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")
autowidth(ws2, [14, 8, 8, 8, 12, 12, 40, 16]); wrap_all(ws2)

ws3 = wb.create_sheet("渠道下架计划")
write_title(ws3, "分渠道下架执行计划（审批通过后起算）", 7)
ws3.append(["渠道", "下架动作", "时限", "验证方式", "责任人", "状态", "备注"])
style_header(ws3, 2, 7)
for r in [
    ("Amazon US", "召回申请+停售ASIN+广告暂停", "24h", "后台截图", "海外运营-美国", "待执行", "平台垫付退款"),
    ("Amazon EU", "GPSR召回+停售+Safety Gate预警", "24h", "后台截图", "海外运营-欧洲", "待执行", "BVL申报48h"),
    ("Shopify独立站", "下架+购物车拦截+邮件通知", "48h", "页面验证", "独立站运营", "待执行", "送达证据留存"),
    ("TikTok Shop", "下架+达人佣金冻结+视频置灰", "72h", "后台验证", "TikTok运营", "待执行", "QC证据备查"),
    ("Mercado Libre墨西哥", "下架listing+库存冻结", "72h", "后台验证", "拉美运营", "待执行", "西语客服"),
    ("天猫国际/京东国际", "下架链接+库存冻结+报备", "72h", "后台验证", "国内渠道运营", "待执行", "平台治理报备"),
    ("线下门店", "撤柜+会员名单登记", "7天", "巡店照片", "线下运营", "待执行", "北美3家+国内2家"),
]: ws3.append(list(r))
autowidth(ws3, [18, 40, 8, 14, 16, 10, 26]); wrap_all(ws3)

ws4 = wb.create_sheet("客户影响与成本测算")
write_title(ws4, "客户影响与成本测算（口径=附件03/05）", 4)
ws4.append(["项目", "数值", "计算口径", "备注"]); style_header(ws4, 2, 4)
for r in [
    ("90天窗口销售件数", TOT_UNITS, "附件03渠道×月度合计", "2025-08-01~10-31"),
    ("预计退款件数", refund_units_i, f"{TOT_UNITS}×85%", "退款率参数C-02"),
    ("退款金额", f"{refund_amt:,.0f} USD", f"{refund_units_i}件×{ASP}USD", "全额退款"),
    ("非FBA退货运费补贴", f"{nonfba_ship:,.1f} USD", f"{nonfba_refund_units:.1f}件×8USD", "非FBA渠道"),
    ("FBA处理费", f"{fba_fee:,.1f} USD", f"{fba_refund_units:.1f}件×0.5USD", "Amazon渠道"),
    ("库存处置净损失", f"{inv_loss:,.1f} USD", "受影响净损失+非受影响销毁-供应商补偿已抵减", "见'召回范围与库存处置'"),
    ("运营一揽子成本", f"{OPS_COST:,.0f} USD", "客服+通知+法务+公关", "参数C-11"),
    ("采购订单取消节省", "约4,988 USD", "PO-2025-141余量86件×58USD", "正向收益"),
    ("预计总成本", f"{total_cost:,.1f} USD", "退款+运费+处理费+库存损失+运营-采购节省", "≈16.3万美元"),
    ("未来6个月损失GMV", "约25.1万USD", "月销354件(2025-10)×118×6（定性）", "不含本次退款"),
]: ws4.append(list(r))
autowidth(ws4, [24, 18, 56, 30]); wrap_all(ws4)

ws5 = wb.create_sheet("审批签核")
write_title(ws5, "审批签核表（S1安全召回24h时限）", 5)
ws5.append(["顺序", "角色", "签核人", "签核时间", "意见"]); style_header(ws5, 2, 5)
for r in [
    (1, "渠道运营经理", "（申请人）", "2025-10-30 14:20", "同意全渠道下架，渠道影响已评估"),
    (2, "品类总监", "（签核）", "2025-10-30 18:05", "同意召回，替代品策略另案评估"),
    (3, "法务合规负责人", "（签核）", "2025-10-31 09:40", "S1认定成立，监管申报义务已列明"),
    (4, "供应链中心负责人", "（签核）", "2025-10-31 15:22", "库存冻结与逆向物流方案可行"),
    (5, "CEO", "（签核）", "2025-11-01 10:15", "批准执行，授权启动客户处置跟踪"),
]: ws5.append(list(r))
ws5.append([]); ws5.append(["备注", "审批编号XL-2025-041；本表与附件04审批链一致；执行跟踪见《受影响客户处置跟踪表》", "", "", ""])
for c in ws5[ws5.max_row]: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")
autowidth(ws5, [8, 20, 14, 18, 60]); wrap_all(ws5)
wb.save(os.path.join(DEL, "CS-200商品下架审批申请表.xlsx"))
print("deliverable done")

json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
