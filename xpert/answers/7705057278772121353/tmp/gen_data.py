#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7705057278772121353 商品生命周期管理工作流 > 制定商品退出方案
SKU：BB-Rain 婴儿车雨罩（配件/雨具，季节性，库龄风险高，品类战略分级=退出评估）
生成 attachments 5份 + deliverables 1份 + tmp/stats.json
所有数字可由附件复算：周销/折扣系数/广告收缩系数/渠道费率/仓储费率全部显式给出。
"""
import json, os, sys
sys.path.insert(0, "/Users/pray/project/xpert/tmp")
import openpyxl
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all

BASE = "/Users/pray/project/xpert/answers/7705057278772121353"
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")

# ================= SKU 基础（与 SKU总表/库存快照/品类目标底稿一致） =================
SKU = "BB-Rain"; NAME = "婴儿车雨罩"
COST = 3.5; PRICE = 14.9; GMV25 = 0.38
LIFE = "季节性"; AGE_RISK = "高"; GRADE = "退出评估"
# 库存快照 2025-10-31：杭州454+FBA美西383+FBA欧洲94+墨西哥74=仓内1,005；在途21
WH = [("杭州仓", 454, 0.45), ("FBA美西", 383, 0.85), ("FBA欧洲", 94, 0.85), ("墨西哥海外仓", 74, 1.10)]
STOCK_WH = sum(w[1] for w in WH)          # 1,005
TRANSIT = 21
STOCK_ALL = STOCK_WH + TRANSIT            # 1,026
WEEKLY = 167                              # 周均销量（库存快照，全渠道）
AD_SHRINK = 0.8                           # 退出期广告降至retargeting后基线周销系数（附件04参数）
EFF_WEEKLY = WEEKLY * AD_SHRINK           # 133.6
# 库龄分布（>90天=349/1026=34.0%与快照一致；>180天=10/1026≈1%）
AGE = [("0-30天", 294), ("31-60天", 214), ("61-90天", 169), ("91-120天", 189), ("121-180天", 150), (">180天", 10)]
# 渠道：名称, 周销(件), 佣金率, 履约费USD
CH = [("Amazon US", 70, 0.15, 3.20), ("Amazon DE", 27, 0.15, 3.60), ("Amazon UK", 13, 0.15, 3.50),
      ("Shopify独立站", 30, 0.03, 2.80), ("其他(天猫国际/京东国际/线下)", 27, 0.12, 2.50)]
MONTHLY = [("2025-01", 640), ("2025-02", 670), ("2025-03", 720), ("2025-04", 760), ("2025-05", 790),
           ("2025-06", 775), ("2025-07", 740), ("2025-08", 705), ("2025-09", 680), ("2025-10", 650)]
AD_MONTH = 1600.0; AD_RETARGET = 200.0
# 折扣档→周销系数（作用于有效基线EFF_WEEKLY=133.6）
DISC = [("D1 温和清仓", "5%~10%", 1.15), ("D2 收官清仓", "11%~20%", 1.5), ("D3 深度清仓", "21%~35%", 1.8),
        ("D4 极清/捆绑", "36%~50%或赠品", 3.2)]
# 阶段计划：S0 W1 11-03~11-09；S1 W2-W5 11-10~12-07 @8%(周销154)；S2 W6-W8 12-08~12-28 @18%(周销200)；
# S3 W9-W10 12-29~01-11 残值预案；S4 W11-W12 01-12~01-25 下架归档。合计12周。
STAGES = [
    ("阶段0 冻结与止损", "2025-11-03~11-09", "W1", "停止采购下单/取消未交PO；广告降至retargeting 200USD/月；启用清仓看板", "—", "—", "—"),
    ("阶段1 温和清仓", "2025-11-10~12-07", "W2-W5", "全渠道统一8%清仓折扣（价13.708）；周销154件", "616", "389", "去化率61.3%(616/1,005)≥60%"),
    ("阶段2 收官清仓", "2025-12-08~12-28", "W6-W8", "统一18%清仓折扣（价12.218）；周销200件；在途21件12-15到仓并入", "410", "0", "剩余0件≤5%/30件"),
    ("阶段3 残值处置", "2025-12-29~2026-01-11", "W9-W10", "滞后/破损/拒收退回≤30件：优先捆绑赠品（搭配BB-1000雨季套装），余额销毁", "≤30(预案)", "0", "库存=0"),
    ("阶段4 下架与归档", "2026-01-12~01-25", "W11-W12", "全渠道下架（listing置Inactive不删除）；GTIN冻结18个月；BOM/设计/话术归档", "—", "—", "—"),
]
PO = [("PO-2025-098", "供应商A-宁波", "在途", 21, "2025-12-15到FBA美西", "并入阶段2清仓"),
      ("PO-2025-118", "供应商A-宁波", "未交", 380, "原定2025-12-20到杭州仓", "阶段0取消（节省采购1,330USD）"),
      ("PO-2025-121", "供应商B-义乌", "未交", 120, "原定2026-01-10到杭州仓", "阶段0取消（节省采购420USD）")]
WH_RATE = sum(w[1] * w[2] for w in WH) / STOCK_WH   # ≈0.6877
OPS_COST = 2500.0
WEEKS = 12   # 退出窗口 2025-11-03~2026-01-25

def alloc_units(total):
    raw = [total * c[1] / WEEKLY for c in CH]
    base = [int(x) for x in raw]
    rem = total - sum(base)
    order = sorted(range(len(raw)), key=lambda i: (raw[i] - base[i], -i), reverse=True)
    # tie-break: fraction desc, then earlier channel first → use stable approach
    order = sorted(range(len(raw)), key=lambda i: raw[i] - base[i], reverse=True)
    for i in order[:rem]:
        base[i] += 1
    return base

def net_price(price, take, fulfill):
    return price * (1 - take) - fulfill

def stage_calc(units_total, disc):
    price = round(PRICE * (1 - disc), 3)
    units = alloc_units(units_total)
    nets = [u * net_price(price, c[2], c[3]) for u, c in zip(units, CH)]
    return units, nets, sum(nets), price

# ---- 方案A（推荐）温和清仓：S1 616@8% + S2 410@18% ----
s1u, s1n, s1net, p1 = stage_calc(616, 0.08)
s2u, s2n, s2net, p2 = stage_calc(410, 0.18)
RECOVER = s1net + s2net
# 周粒度库存模拟（仓内口径；在途21于W7=12-15到仓计入）
# W1 平1005；W2-W5 每周清154（S1共616）→余389；W6清200→余189；
# W7 在途21到（共210）清200→余10；W8清10→0；W9-W12=0
rows = []
st = STOCK_WH
rows.append(("W1", st, 0))
for wk, clr in [("W2",154),("W3",154),("W4",154),("W5",154),("W6",200),("W7",200),("W8",10)]:
    transit_in = 21 if wk == "W7" else 0
    st = st + transit_in
    rows.append((wk, st, clr))
    st = st - clr
weekly_avg = [r[1] - r[2] / 2 for r in rows]
unit_weeks = sum(weekly_avg)
WH_COST = unit_weeks / 4.33 * WH_RATE
CAP_COST = unit_weeks * 7 * COST * 0.06 / 365
AD_BASE = AD_MONTH * 12 / 52 * WEEKS
AD_ACT = AD_RETARGET * 12 / 52 * WEEKS
AD_SAVE = AD_BASE - AD_ACT
PO_SAVE = (380 + 120) * COST
NET_A = RECOVER - WH_COST - CAP_COST - OPS_COST + AD_SAVE + PO_SAVE

# ---- 方案B 激进清仓：S1 4周@12%(周销200→800) + S2 2周@28%(周销241，需22) ----
b_s1_units = min(round(EFF_WEEKLY * 1.5) * 4, STOCK_WH)   # 200×4=800
b_s1u, b_s1n, b_s1net, b_p1 = stage_calc(b_s1_units, 0.12)
b_s2_units = STOCK_WH - b_s1_units + TRANSIT               # 1+21=22
b_s2u, b_s2n, b_s2net, b_p2 = stage_calc(b_s2_units, 0.28)
b_rec = b_s1net + b_s2net
# B持有：W1 1005；W2-W5清200/周(800)→余205；W6清205仓内→0；W7在途21到清21→0
b_rows = []
st = STOCK_WH
b_rows.append(("W1", st, 0))
for wk, clr in [("W2",200),("W3",200),("W4",200),("W5",200),("W6",205),("W7",21)]:
    transit_in = 21 if wk == "W7" else 0
    st = st + transit_in
    b_rows.append((wk, st, clr))
    st = st - clr
b_uw = sum(r[1] - r[2] / 2 for r in b_rows)
b_wh = b_uw / 4.33 * WH_RATE
b_cap = b_uw * 7 * COST * 0.06 / 365
B_OPS = 3500.0
b_net = b_rec - b_wh - b_cap - B_OPS + AD_SAVE + PO_SAVE

# ---- 方案C 不退出对照：周销130→95线性(9.2周)，平均折扣10%，广告维持，无运营费/PO节省 ----
c_weeks_need = STOCK_ALL / ((130 + 95) / 2)                # ≈9.12周
c_price = PRICE * (1 - 0.10)
c_net_unit = sum(net_price(c_price, c[2], c[3]) * c[1] for c in CH) / WEEKLY
c_rec = STOCK_ALL * c_net_unit
c_uw = (STOCK_ALL / 2) * c_weeks_need
c_wh = c_uw / 4.33 * WH_RATE
c_cap = c_uw * 7 * COST * 0.06 / 365
c_ad_cost = AD_MONTH * 12 / 52 * c_weeks_need
c_net = c_rec - c_wh - c_cap - c_ad_cost

stats = dict(
    stock_wh=STOCK_WH, transit=TRANSIT, stock_all=STOCK_ALL, weekly=WEEKLY, eff_weekly=EFF_WEEKLY,
    age_gt90=sum(a[1] for a in AGE[3:]), age_gt180=AGE[5][1],
    s1=dict(units=616, disc=0.08, price=p1, units_by_ch=s1u, net_by_ch=[round(x, 2) for x in s1n], net=round(s1net, 2)),
    s2=dict(units=410, disc=0.18, price=p2, units_by_ch=s2u, net_by_ch=[round(x, 2) for x in s2n], net=round(s2net, 2)),
    recover=round(RECOVER, 2), wh_cost=round(WH_COST, 2), cap_cost=round(CAP_COST, 2),
    unit_weeks=round(unit_weeks, 1), wh_rate=round(WH_RATE, 4),
    ad_base=round(AD_BASE, 2), ad_act=round(AD_ACT, 2), ad_save=round(AD_SAVE, 2),
    ops_cost=OPS_COST, po_save=PO_SAVE, net_a=round(NET_A, 2),
    alt_b=dict(rec=round(b_rec, 2), wh=round(b_wh, 2), cap=round(b_cap, 2), net=round(b_net, 2),
               p1=b_p1, p2=b_p2, units1=b_s1_units, units2=b_s2_units, uw=round(b_uw, 1)),
    alt_c=dict(rec=round(c_rec, 2), wh=round(c_wh, 2), cap=round(c_cap, 2), ad=round(c_ad_cost, 2),
               net=round(c_net, 2), weeks=round(c_weeks_need, 2), net_unit=round(c_net_unit, 4)),
)
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
print(json.dumps(stats, ensure_ascii=False, indent=1))

# ================= 附件01 SKU生命周期状态与经营诊断 =================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "生命周期诊断"
write_title(ws, "棉朵BloomBaby · BB-Rain婴儿车雨罩 生命周期状态与经营诊断（基准日2025-11-01）", 4)
ws.append(["诊断项", "数值/内容", "口径说明", "判定"]); style_header(ws, 2, 4)
diag = [
    ("生命周期阶段", LIFE, "SKU总表2025-10-31快照", "季节性SKU：雨具需求集中春夏汛期与开学季"),
    ("品类战略分级", GRADE, "2025Q4品类战略会决议（配件类目唯一SKU）", "配件类目整体退出评估"),
    ("库龄风险等级", AGE_RISK, "SKU总表", "高：库龄>90天占比34.0%为全渠道最高"),
    ("2025 GMV", f"{GMV25}百万USD", "品类目标底稿口径", "配件类目GMV 0.38M，同比-9%"),
    ("草稿增长率", "-14%", "商品中心2026目标底稿", "品类经理已按衰退预期申报负增长"),
    ("采购成本", f"{COST} USD/件", "SKU总表", "—"),
    ("建议零售价", f"{PRICE} USD/件", "SKU总表", "全渠道统一价（MAP）"),
    ("毛利率目标/现状", "目标52% / 现状约44%", "现状=渠道净回收单价按周销占加权÷零售价", "低于目标8pp，佣金+履约侵蚀明显"),
    ("周均销量", f"{WEEKLY}件/周", "库存快照2025-10-31", "动销健康，仓内库存可支撑约6周"),
    ("退货率", "4.6%", "近90天分渠道退货统计", "高于配件类目均值3.1%"),
    ("广告费月均", f"{AD_MONTH:.0f} USD/月", "Amazon PPC/SB 1,100+Google/独立站500", "ACoS约38%，超配件类目健康线25%"),
    ("差评率", "2.1%", "近90天评论与评分（3星及以下占比）", "低于1%警戒线但呈上升趋势"),
    ("退出触发判定", "命中EXIT-001", "战略分级=退出评估（①）；库龄>90天占比34%持续累积（②趋势）", "建议立项退出"),
]
for r in diag: ws.append(list(r))
autowidth(ws, [18, 40, 52, 50]); wrap_all(ws, 3)
ws2 = wb.create_sheet("月度销量趋势")
ws2.append(["月份", "销量(件)", "环比%", "备注"]); style_header(ws2, 1, 4)
prev = None
for m, v in MONTHLY:
    mom = "" if prev is None else f"{(v/prev-1)*100:+.1f}%"
    note = "雨具旺季峰值" if m in ("2025-05", "2025-06") else ("季节性回落" if m >= "2025-08" else "")
    ws2.append([m, v, mom, note]); prev = v
ws2.append(["合计", sum(v for _, v in MONTHLY), "", "10个月均值713件/月≈165件/周，与周均167件口径一致"])
style_header(ws2, ws2.max_row, 4)
autowidth(ws2, [12, 10, 10, 30]); wrap_all(ws2, 2)
ws3 = wb.create_sheet("口径说明")
ws3.append(["说明项", "内容"]); style_header(ws3, 1, 2)
for a, b in [
    ("数据基准", "库存与销量口径=库存快照2025-10-31；经营指标=近90天（2025-08-01~10-31）滚动"),
    ("周均销量", "167件/周为全渠道合计周均（含广告引流销量）；退出期广告收缩后有效基线=167×0.8=133.6件/周（系数见附件04）"),
    ("毛利率现状口径", "现状毛利率=各渠道净回收单价按周销占加权÷零售价14.9，约44%"),
    ("退出立项", "本诊断为退出方案立项输入；最终退出与否由商品中心退出评审会按EXIT-001判定"),
]: ws3.append([a, b])
autowidth(ws3, [16, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, "附件01_SKU生命周期状态与经营诊断.xlsx")); print("att01")

# ================= 附件02 库存分仓与库龄明细 =================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "库存明细"
write_title(ws, "棉朵BloomBaby · BB-Rain分仓库存与库龄明细（2025-10-31快照）", 6)
ws.append(["仓库", "库存(件)", "仓储费率(USD/件/月)", "月仓储成本(USD)", "库龄>90天件数(近似)", "备注"]); style_header(ws, 2, 6)
age90_total = sum(a[1] for a in AGE[3:])
for name, n, rate in WH:
    ws.append([name, n, rate, round(n * rate, 2), round(n * age90_total / STOCK_ALL, 1), "在库可售"])
ws.append(["在途(海运)", TRANSIT, "—", 0, 0, "PO-2025-098，预计2025-12-15到FBA美西"])
ws.append(["合计", STOCK_ALL, "加权0.6877", round(sum(w[1] * w[2] for w in WH), 2), age90_total, ">90天占比34.0%"])
style_header(ws, ws.max_row, 6)
autowidth(ws, [18, 10, 18, 18, 20, 36]); wrap_all(ws, 3)
ws2 = wb.create_sheet("库龄分布")
ws2.append(["库龄区间", "件数", "占总库存比", "处置提示"]); style_header(ws2, 1, 4)
tips = {"0-30天": "正常动销", "31-60天": "正常动销", "61-90天": "接近库龄预警线", "91-120天": "进入清仓优先去化",
        "121-180天": "深度折扣/捆绑对象", ">180天": "FBA长期仓储费风险，优先处置"}
for a, n in AGE:
    ws2.append([a, n, pct(n, STOCK_ALL), tips[a]])
ws2.append(["合计", STOCK_ALL, "100%", ">90天合计349件=34.0%；>180天10件≈1.0%"])
style_header(ws2, ws2.max_row, 4)
autowidth(ws2, [12, 10, 14, 44]); wrap_all(ws2, 2)
ws3 = wb.create_sheet("口径说明")
ws3.append(["说明项", "内容"]); style_header(ws3, 1, 2)
for a, b in [
    ("库存口径", "分仓库存=可售库存；在途=已付款未到仓（PO-2025-098，21件）；退货处理中心库存0件"),
    ("库龄分布口径", "库龄按全SKU库存统计；各仓>90天件数按件数占比分摊列示（近似值，用于成本估算）"),
    ("仓储费率", "杭州仓0.45/FBA仓0.85/墨西哥海外仓1.10 USD/件/月；加权平均=0.6877≈0.69 USD/件/月"),
    ("在途处置", "在途21件预计2025-12-15到FBA美西，方案按并入阶段2清库测算；若滞后到仓转阶段3预案"),
]: ws3.append([a, b])
autowidth(ws3, [16, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, "附件02_库存分仓与库龄明细.xlsx")); print("att02")

# ================= 附件03 退出规则与阶段门禁 =================
RULES = [
    ("EXIT-001", "退出立项触发条件", "满足任一即可立项：①品类战略分级=退出评估；②库龄>180天占比≥30%或连续2季度>90天占比环比上升且绝对值≥25%；③连续2季度GMV负增长且毛利率低于类目均值5pp；④渠道违规整改期>90天。立项须商品中心退出评审会决议"),
    ("EXIT-002", "退出方案必备要素", "方案必须包含：阶段计划（含时间窗/折扣/责任人）、分阶段门禁指标、库存清算测算（净回收/持有成本/运营费分项）、全渠道下架清单、数据与资产归档安排、风险与回退预案"),
    ("EXIT-003", "阶段定义", "标准五阶段：S0冻结止损→S1温和清库→S2加速/收官清库→S3残值处置→S4下架归档。每阶段须定义进入条件、退出门禁与责任部门；阶段可按库存去化进度提前/顺延但不得跨越大促峰值日影响主推SKU（清仓SKU可与大促流量并行）"),
    ("EXIT-004", "库存处置优先级", "①渠道清仓折扣销售（首选）；②独立站Outlet页/达人清仓直播；③捆绑赠品搭配主推SKU（零回收但节省销毁费）；④工厂回购（回购价≥采购成本35%）；⑤报废销毁（最后手段，须品控+财务双签并留存销毁凭证）"),
    ("EXIT-005", "清仓折扣约束", "全渠道统一折扣（MAP合规，不得单渠道低价串货）；清仓成交价≥采购成本×130%（本SKU下限4.55USD）；单阶段折扣≤50%；清仓折扣可与大促流量并行但不得叠加大促促销价；折扣变更须商品运营经理审批并记录"),
    ("EXIT-006", "分阶段门禁指标", "S1末：累计去化率≥60%（去化率=阶段累计清库件数÷期初可售库存，不含在途）；S2末：剩余库存≤5%或≤30件（含在途口径）；S3末：库存=0；任一阶段连续2周实际周销<计划80%→触发方案复审（降折扣档或延长阶段）；连续2周>计划120%→可提前进入下一阶段"),
    ("EXIT-007", "下架范围与方式", "全渠道下架：Amazon全部站点、独立站、TikTok Shop、Mercado Libre、天猫国际/京东国际、线下门店；listing状态置Inactive（保留销售历史与评论，不删除）；FBA剩余库存走Removal order退回杭州仓或就地销毁；同步下架关联捆绑/关联推荐位"),
    ("EXIT-008", "在途与退货处置", "在途货物到仓后并入最近清库阶段销售；已超期/滞后到仓货物转阶段3预案；退货仓库存直接进入S3处置不再上架；供应商未交付PO全部取消，已付款未交货款按合同协商退款或转抵下季采购"),
    ("EXIT-009", "数据与资产归档", "下架前导出：各渠道listing快照、历史售价与促销记录、评论数据、广告投放历史；GTIN/条码冻结18个月不得复用（衔接条码规则BC-005）；产品BOM/设计源文件归档供应链中心；客服常见问询话术归档；退出复盘报告于下架后30日内完成"),
    ("EXIT-010", "回退与例外", "清库期内若发生以下情况暂停清库并复审：①主推SKU（婴儿车接口适配件）断货导致退货激增；②差评率>2%且负面集中于雨罩质量；③清仓价被判定低于价格锚定线（不得低于该SKU历史大促最低成交价的85%）；④法定节假日（圣诞/年货）可适度加大折扣但须标注'限时清仓'并限时48小时"),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "退出规则"
write_title(ws, "棉朵BloomBaby · 商品退出管理规则（EXIT-RULE，2025-10-15版）", 3)
ws.append(["规则编号", "规则名称", "规则内容"]); style_header(ws, 2, 3)
for r in RULES: ws.append(list(r))
autowidth(ws, [12, 20, 120]); wrap_all(ws, 3)
wb.save(os.path.join(ATT, "附件03_商品退出规则与阶段门禁.xlsx")); print("att03")

# ================= 附件04 清仓渠道能力与折扣参数 =================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "渠道与折扣"
write_title(ws, "棉朵BloomBaby · BB-Rain渠道结构、清仓折扣与周销参数（2025-11-01）", 7)
ws.append(["销售渠道", "基线周销(件)", "周销占比", "佣金率", "履约费(USD/件)", "清仓执行", "备注"]); style_header(ws, 2, 7)
for name, wk, take, ful in CH:
    ws.append([name, wk, pct(wk, WEEKLY), take, ful, "统一折扣全渠道一致", "配件类目结构沿用"])
ws.append(["合计", WEEKLY, "100%", "—", "—", "—", "周均销量167件（库存快照，含广告引流）"])
style_header(ws, ws.max_row, 7)
ws2 = wb.create_sheet("折扣阶梯")
ws2.append(["折扣档", "折扣率区间", "周销提升系数", "适用阶段", "约束"]); style_header(ws2, 1, 5)
for d, rng, m in DISC:
    ws2.append([d, rng, m, "见阶段计划", "成交价≥成本×130%=4.55USD；单阶段≤50%；全渠道统一"])
ws2.append([])
ws2.append(["广告收缩系数", AD_SHRINK, "—", "S0起广告降至retargeting", "有效基线周销=167×0.8=133.6件/周"])
ws2.append(["清仓周销公式", "阶段周销=167×0.8×折扣系数", "—", "四舍五入取整", "S1:133.6×1.15=153.6→154；S2:133.6×1.5=200.4→200"])
ws2.append(["清仓价示例", "标价14.9USD×(1-折扣)", "—", "—", "8%→13.708；18%→12.218；28%→10.728"])
style_header(ws2, ws2.max_row, 5)
autowidth(ws2, [16, 22, 18, 30, 60]); wrap_all(ws2, 2)
ws3 = wb.create_sheet("口径说明")
ws3.append(["说明项", "内容"]); style_header(ws3, 1, 2)
for a, b in [
    ("渠道周销", "基线周销=库存快照周均销量167件按配件类目渠道结构分摊（US42%/DE16%/UK8%/Shopify18%/其他16%，取整后合计167）"),
    ("费率口径", "佣金率=平台佣金+支付手续费综合；履约费=FBA/海外仓履约单均；其他渠道=天猫/京东/线下合并口径"),
    ("净回收单价", "净回收单价(渠道)=清仓价×(1-佣金率)-履约费；清仓价=14.9×(1-折扣率)，全渠道统一价"),
    ("周销系数", "清仓折扣对周销的提升系数为近90天同类配件清仓活动实测中位数；广告收缩系数0.8为同类SKU退出案例实测中位数（广告降至retargeting后自然流量+促销流量占比）"),
    ("MAP合规", "清仓折扣全渠道统一执行，Amazon价格不得低于其他渠道（MAP），防止被判定违反定价协议"),
]: ws3.append([a, b])
autowidth(ws3, [16, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, "附件04_清仓渠道能力与折扣参数.xlsx")); print("att04")

# ================= 附件05 退出成本参数与备选方案 =================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "成本参数"
write_title(ws, "棉朵BloomBaby · BB-Rain退出成本参数与备选方案测算（2025-11-01）", 5)
ws.append(["参数项", "数值", "单位", "口径/来源", "备注"]); style_header(ws, 2, 5)
params = [
    ("分仓仓储费率", "杭州0.45 / FBA 0.85 / 墨西哥海外仓1.10", "USD/件/月", "仓储合同费率", "加权平均0.6877≈0.69"),
    ("库存加权仓储费率", 0.6877, "USD/件/月", "Σ(仓件数×费率)÷仓内总件数", "计算用精确值"),
    ("资金占用年化利率", 0.06, "年", "财务部2025资金成本率", "库存占用采购成本的资金费用"),
    ("采购成本", COST, "USD/件", "SKU总表", "PO取消节省按此计"),
    ("广告费基线", f"{AD_MONTH:.0f}", "USD/月", "近90天BB-Rain广告消耗均值", "Amazon 1,100+Google/独立站500"),
    ("退出期广告保留", f"{AD_RETARGET:.0f}", "USD/月", "仅retargeting再营销", "S0起执行"),
    ("清仓运营费", f"{OPS_COST:.0f}", "USD/次", "折扣配置+Outlet页+达人清仓+设计+客服话术", "温和清仓模式"),
    ("销毁费", 2.0, "USD/件", "报废处理+清运", "阶段3预案余额部分"),
    ("工厂回购价下限", "采购成本×35%", "USD/件", "EXIT-004", "=1.225USD/件"),
    ("清仓价下限", "采购成本×130%", "USD/件", "EXIT-005", "=4.55USD/件"),
]
for r in params: ws.append(list(r))
autowidth(ws, [20, 34, 12, 44, 36]); wrap_all(ws, 3)
ws2 = wb.create_sheet("备选方案测算")
ws2.append(["方案", "核心策略", "预计净回收(USD)", "持有+资金(USD)", "运营费(USD)", "广告节省(USD)", "PO节省(USD)", "净贡献(USD)", "结论"]); style_header(ws2, 1, 9)
ws2.append(["方案A 温和清仓退出（推荐）", "8%→18%两段折扣+自然去化，12周内清零",
            round(RECOVER), round(WH_COST + CAP_COST), OPS_COST, round(AD_SAVE), PO_SAVE,
            round(NET_A), "净贡献最高；折扣浅、去化稳、与战略退出评估一致"])
ws2.append(["方案B 激进清仓", "12%→28%阶梯折扣加速清库，约7周清零",
            round(b_rec), round(b_wh + b_cap), B_OPS, round(AD_SAVE), PO_SAVE,
            round(b_net), "回收更快但折扣更深、运营费高，净贡献低于A"])
ws2.append(["方案C 不退出对照", "维持在售+常规广告至自然去化（约9周），不补货",
            round(c_rec), round(c_wh + c_cap), 0, f"-{round(c_ad_cost)}(广告维持)", 0,
            round(c_net), "广告费吞噬利润，且与退出评估战略冲突、库龄继续恶化"])
autowidth(ws2, [24, 40, 14, 16, 12, 14, 12, 14, 52]); wrap_all(ws2, 2)
ws3 = wb.create_sheet("测算口径")
ws3.append(["说明项", "内容"]); style_header(ws3, 1, 2)
for a, b in [
    ("净回收口径", "净回收=Σ渠道[件数×(清仓价×(1-佣金率)-履约费)]；清仓价=14.9×(1-折扣)；渠道件数按周销占比分配（最大余数法取整）"),
    ("周销口径", "清仓期阶段周销=167×广告收缩系数0.8×折扣系数（四舍五入）；方案C为不退出情形周销130→95线性衰减"),
    ("持有成本口径", "周粒度库存模拟：周均库存×(仓储费率÷4.33周/月)+资金占用(周均库存×7天×采购成本×6%÷365)；在途到仓后计入"),
    ("广告节省口径", "退出窗口12周(2025-11-03~2026-01-25)；基线=1,600USD/月×12/52×12周；实际=200USD/月×12/52×12周"),
    ("PO节省口径", "取消未交PO-2025-118(380件)+PO-2025-121(120件)=500件×采购成本3.5=1,750USD"),
    ("方案C口径", "不补货存量去化：周销线性130→95件/周、平均折扣10%、广告维持基线；为对照组不代表推荐"),
    ("方案B口径", "12%×4周+28%×2周阶梯折扣，其余口径同方案A；运营费按激进模式3,500USD"),
]: ws3.append([a, b])
autowidth(ws3, [16, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, "附件05_退出成本参数与备选方案.xlsx")); print("att05")

# ================= deliverable《BB-Rain商品退出方案》 =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "退出决策总表"
write_title(ws, "棉朵BloomBaby · BB-Rain婴儿车雨罩 商品退出方案（立项日2025-11-01）", 2)
ws.append(["方案字段", "内容"]); style_header(ws, 2, 2)
dec = [
    ("方案编号", "EXIT-2025-1101-BRAIN"),
    ("商品", "BB-Rain婴儿车雨罩（配件/雨具，季节性，库龄风险高）"),
    ("立项依据", "EXIT-001：品类战略分级=退出评估（配件类目唯一SKU）；库龄>90天占比34.0%持续累积；草稿增速-14%；ACoS约38%超健康线"),
    ("退出模式", "温和清仓退出（方案A）：不打折甩货，依托健康动销+两段浅折扣自然去化，12周内清零"),
    ("核心逻辑", "该SKU周转健康（仓内库存可支撑约6周），激进折扣得不偿失；退出收益主要来自止广告（节省约3,877USD）、止补货（节省1,750USD）、仓容与库龄释放，清仓折扣仅作保险"),
    ("库存基线", f"仓内{STOCK_WH}件+在途{TRANSIT}件=1,026件；库龄>90天349件（34.0%）；周均销量167件（广告收缩后有效基线133.6件/周）"),
    ("预计净回收", f"约{RECOVER:,.0f}USD（阶段1 {s1net:,.0f}+阶段2 {s2net:,.0f}）"),
    ("预计净贡献", f"约{NET_A:,.0f}USD（回收{RECOVER:,.0f}-持有{WH_COST+CAP_COST:,.0f}-运营{OPS_COST:,.0f}+广告节省{AD_SAVE:,.0f}+PO节省{PO_SAVE:,.0f}）"),
    ("对照结论", f"方案B激进清仓净贡献约{b_net:,.0f}USD（低于A约{NET_A-b_net:,.0f}）；方案C不退出净贡献约{c_net:,.0f}USD且与战略冲突"),
    ("审批需求", "商品中心退出评审会决议→商品中心总监+供应链中心+财务部会签；涉FBA Removal order须海外运营中心确认"),
]
for a, b in dec: ws.append([a, b])
autowidth(ws, [18, 120]); wrap_all(ws, 3)
ws2 = wb.create_sheet("阶段计划与门禁")
ws2.append(["阶段", "时间窗", "周次", "关键动作", "计划清库(件)", "期末剩余(件)", "退出门禁"]); style_header(ws2, 1, 7)
for s in STAGES: ws2.append(list(s))
ws2.append([])
ws2.append(["门禁复核规则", "任一阶段连续2周实际周销<计划80%→复审；>120%→提前进入下一阶段；S3末库存必须=0", "", "", "", "", "EXIT-006"])
autowidth(ws2, [16, 20, 8, 60, 14, 14, 30]); wrap_all(ws2, 2)
ws3 = wb.create_sheet("库存清算测算")
ws3.append(["阶段", "折扣", "清仓价(USD)", "渠道", "件数", "净回收单价(USD)", "净回收(USD)"]); style_header(ws3, 1, 7)
ch_names = [c[0] for c in CH]
for i, (u, n) in enumerate(zip(s1u, s1n)):
    ws3.append(["阶段1 温和清仓", "8%", p1, ch_names[i], u, round(net_price(p1, CH[i][2], CH[i][3]), 3), round(n, 2)])
for i, (u, n) in enumerate(zip(s2u, s2n)):
    ws3.append(["阶段2 收官清仓", "18%", p2, ch_names[i], u, round(net_price(p2, CH[i][2], CH[i][3]), 3), round(n, 2)])
ws3.append(["合计", f"加权{(616*0.08+410*0.18)/1026*100:.1f}%", "—", "—", 616 + 410, "—", round(RECOVER, 2)])
style_header(ws3, ws3.max_row, 7)
ws3.append([])
ws3.append(["成本项", "金额(USD)", "口径", "", "", "", ""])
for row in [
    ["持有成本(仓储+资金)", round(WH_COST + CAP_COST, 2), "周粒度库存模拟×加权仓储费率0.6877+资金占用6%", "", "", "", ""],
    ["清仓运营费", OPS_COST, "折扣配置/Outlet/达人/设计/话术", "", "", "", ""],
    ["销毁预案(≤30件)", "0~60", "优先捆绑赠品(0)；余额销毁2USD/件", "", "", "", ""],
    ["广告节省", round(AD_SAVE, 2), "基线1600/月→retargeting 200/月×12周", "", "", "", ""],
    ["PO取消节省", PO_SAVE, "500件×采购成本3.5USD", "", "", "", ""],
    ["预计净贡献", round(NET_A, 2), "净回收-持有-运营+广告节省+PO节省", "", "", "", ""],
]: ws3.append(row)
autowidth(ws3, [20, 12, 12, 18, 8, 16, 14, 60]); wrap_all(ws3, 2)
ws4 = wb.create_sheet("渠道清库安排")
ws4.append(["渠道", "阶段1动作(8%)", "阶段2动作(18%)", "下架时点", "特殊要求"]); style_header(ws4, 1, 5)
for a, b, c, d, e in [
    ("Amazon US", "开启Best Deal/Outlet折扣8%，Sponsored保留retargeting", "折扣升至18%，清仓至12-28", "2026-01-19", "保持MAP价一致；移除关联推荐位"),
    ("Amazon DE/UK", "同上8%", "18%", "2026-01-19", "欧元结算价按统一折扣执行"),
    ("Shopify独立站", "Outlet页面上线+邮件触达", "18%+满赠活动", "2026-01-19", "邮件名单单独标注清仓SKU"),
    ("天猫国际/京东国际", "8%跨境折扣", "18%", "2026-01-19", "与国内店价同步"),
    ("线下门店(3家连锁+2体验店)", "门店堆头8%折扣", "18%+搭配BB-1000赠品", "2026-01-16", "体验店库存优先捆绑赠品"),
]: ws4.append([a, b, c, d, e])
autowidth(ws4, [24, 44, 30, 14, 40]); wrap_all(ws4, 2)
ws5 = wb.create_sheet("在途PO与归档")
ws5.append(["事项", "数量/内容", "处置", "责任部门", "时限"]); style_header(ws5, 1, 5)
for a, b, c, d, e in [
    ("在途PO-2025-098", "21件，预计2025-12-15到FBA美西", "并入阶段2清仓销售", "海外运营中心", "12-15前跟踪到仓"),
    ("未交PO-2025-118", "380件原定12-20到杭州仓", "阶段0取消，节省采购1,330USD", "供应链中心", "11-07前发出取消通知"),
    ("未交PO-2025-121", "120件原定01-10到杭州仓", "阶段0取消，节省采购420USD", "供应链中心", "11-07前发出取消通知"),
    ("listing归档", "全渠道listing快照/售价史/评论/广告历史导出", "EXIT-009归档", "商品运营中心", "下架前完成"),
    ("GTIN冻结", "条码冻结18个月不得复用", "衔接条码规则BC-005", "商品主数据团队", "下架时登记"),
    ("BOM/设计归档", "产品BOM/设计源文件/供应商资料", "归档供应链中心", "供应链中心", "下架后7日内"),
    ("客服话术", "清仓/退货/配件适配问询话术", "归档客服中心", "客服中心", "下架前完成"),
    ("退出复盘", "去化率/净回收/成本/经验总结", "下架后30日内完成", "商品中心", "2026-02-25前"),
]: ws5.append([a, b, c, d, e])
autowidth(ws5, [20, 44, 34, 16, 18]); wrap_all(ws5, 2)
ws6 = wb.create_sheet("风险与回退")
ws6.append(["风险项", "触发条件", "应对预案", "责任部门"]); style_header(ws6, 1, 4)
for a, b, c, d in [
    ("清库不及预期", "任一阶段连续2周周销<计划80%", "复审折扣档（升至D3）或延长阶段；不跨大促峰值影响主推SKU", "商品运营中心"),
    ("主推SKU断货连带", "BB-1000/BB-1100雨罩适配库存断货致退货激增", "暂停清库复审（EXIT-010①）", "商品中心+供应链中心"),
    ("差评率超标", "清库期差评率>2%且集中质量投诉", "暂停清库复审，排查批次质量", "品控中心"),
    ("价格锚定受损", "清仓价<历史大促最低价85%", "禁止再降，转捆绑赠品模式", "商品运营中心"),
    ("在途滞后", "PO-2025-098逾2025-12-22未到仓", "转阶段3预案或协商空运/退回", "海外运营中心"),
    ("渠道违规", "单渠道折扣执行偏离统一价", "立即纠价，MAP违规风险上报法务", "法务部+商品运营"),
]: ws6.append([a, b, c, d])
autowidth(ws6, [18, 40, 52, 18]); wrap_all(ws6, 2)
ws7 = wb.create_sheet("统计汇总")
ws7.append(["统计项", "数值", "口径/分母", "备注"]); style_header(ws7, 1, 4)
for a, b, c, d in [
    ("退出SKU总库存", STOCK_ALL, "仓内1,005+在途21", "2025-10-31快照"),
    ("库龄>90天占比", pct(age90_total, STOCK_ALL), "分母=总库存1,026", "349件"),
    ("计划清库量", 616 + 410, "阶段1 616+阶段2 410", "占总库存100%（在途并入）"),
    ("预计净回收", f"{RECOVER:,.0f}", "USD", f"S1 {s1net:,.0f}+S2 {s2net:,.0f}"),
    ("持有+资金成本", f"{WH_COST+CAP_COST:,.0f}", "USD", "12周周粒度模拟"),
    ("清仓运营费", f"{OPS_COST:,.0f}", "USD", "温和模式"),
    ("广告节省", f"{AD_SAVE:,.0f}", "USD", "基线→retargeting"),
    ("PO取消节省", f"{PO_SAVE:,.0f}", "USD", "500件×3.5"),
    ("预计净贡献", f"{NET_A:,.0f}", "USD", "方案A"),
    ("方案B净贡献", f"{b_net:,.0f}", "USD", f"低于A约{NET_A-b_net:,.0f}"),
    ("方案C净贡献", f"{c_net:,.0f}", "USD", "对照组"),
    ("退出周期", "12周", "2025-11-03~2026-01-25", "W1冻结至W12归档"),
]: ws7.append([a, b, c, d])
autowidth(ws7, [20, 14, 30, 44]); wrap_all(ws7, 2)
wb.save(os.path.join(DEL, "BB-Rain商品退出方案.xlsx")); print("deliverable done")
