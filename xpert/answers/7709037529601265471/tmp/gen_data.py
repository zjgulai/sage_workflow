#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037529601265471 公司战略与年度规划工作流 > 评估公司竞争位置（P1，meta_hit=true）
场景：棉朵BloomBaby「纸尿裤+奶粉」细分赛道竞争位置专项（2026年度战略规划）。
主线：双寡头格局份额测算 + 四维竞争力评分 + 价格带/渠道结构对标 + 新进入者威胁评估 + 战略含义。
与同 s3 姊妹题差异：本题只做纸尿裤+奶粉两个细分赛道6个子单元，不做全品类行业级评估。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。所有关键数字均由明细重算。
单位口径：GMV/TAM=万元人民币；ASP=元/标准销售单位（纸尿裤元/包约40片，奶粉元/罐约800g）；份额/占比=%。
"""
import json
import os
import sys

import openpyxl

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import style_header, autowidth, wrap_all  # noqa: E402

TID = "7709037529601265471"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

AS_OF = "2026-01-15"
COMPANY_TOTAL_GMV = 168500.0  # 棉朵BloomBaby 2025年度公司总GMV(万元)，含纸尿裤/奶粉外品类

CHANNELS = ["天猫旗舰店", "抖音", "快手", "线下母婴连锁", "自营小程序", "跨境电商"]
# 赛道市场渠道结构参照（第三方监测估算，合计100）
TRACK_CHANNEL_MKT = {"纸尿裤": [32, 16, 7, 23, 12, 10], "奶粉": [36, 14, 5, 24, 11, 10]}
# 公司整体渠道结构（2025年度，合计100）
COMPANY_CHANNEL_MIX = [34, 15, 6, 18, 15, 12]

# ---------------- 一、6个子赛道单元（我方基线+市场口径） ----------------
# band_lo/band_hi 为价格带边界(元)；market_band/our_band 为低/中/高带GMV占比(%)，合计100。
UNITS = [
    {"uid": "DN", "cat": "纸尿裤", "name": "纸尿裤·NB/S新生段", "sku": 16, "gmv": 5200.0, "yoy": 18.5, "margin": 24.5, "asp": 18.6, "asp_unit": "元/包(约40片)", "tier": "重点投入",
     "tam": 380000.0, "cagr": 4.5, "median": 16.8, "band_lo": 8, "band_hi": 40, "market_band": [40, 45, 15], "our_band": [12, 73, 15],
     "chan": [30, 20, 8, 20, 13, 9], "comps": [23.0, 19.0, 8.5, 6.0, 5.0]},
    {"uid": "DM", "cat": "纸尿裤", "name": "纸尿裤·M/L主力段", "sku": 22, "gmv": 12800.0, "yoy": 9.2, "margin": 22.0, "asp": 21.8, "asp_unit": "元/包(约40片)", "tier": "重点投入",
     "tam": 720000.0, "cagr": 3.8, "median": 20.5, "band_lo": 12, "band_hi": 48, "market_band": [32, 50, 18], "our_band": [25, 58, 17],
     "chan": [33, 15, 7, 22, 14, 9], "comps": [24.0, 18.0, 10.0, 7.0, 5.5]},
    {"uid": "DT", "cat": "纸尿裤", "name": "纸尿裤·拉拉裤/学步裤", "sku": 14, "gmv": 2100.0, "yoy": -3.5, "margin": 20.5, "asp": 27.2, "asp_unit": "元/包(约40片)", "tier": "维持观察",
     "tam": 260000.0, "cagr": 8.5, "median": 26.0, "band_lo": 15, "band_hi": 55, "market_band": [22, 48, 30], "our_band": [20, 52, 28],
     "chan": [24, 26, 10, 18, 14, 8], "comps": [19.5, 17.5, 9.0, 6.0, 5.0]},
    {"uid": "NF1", "cat": "奶粉", "name": "奶粉·1段(0-6月)", "sku": 8, "gmv": 7600.0, "yoy": -6.0, "margin": 24.5, "asp": 252.0, "asp_unit": "元/罐(约800g)", "tier": "选择性投入",
     "tam": 550000.0, "cagr": 2.0, "median": 245.0, "band_lo": 99, "band_hi": 420, "market_band": [35, 48, 17], "our_band": [30, 54, 16],
     "chan": [30, 18, 6, 20, 14, 12], "comps": [24.0, 20.0, 10.0, 6.5, 5.0]},
    {"uid": "NF2", "cat": "奶粉", "name": "奶粉·2段(6-12月)", "sku": 9, "gmv": 9400.0, "yoy": 4.2, "margin": 25.0, "asp": 244.0, "asp_unit": "元/罐(约800g)", "tier": "重点投入",
     "tam": 480000.0, "cagr": 1.5, "median": 238.0, "band_lo": 99, "band_hi": 420, "market_band": [25, 50, 25], "our_band": [3, 94, 3],
     "chan": [34, 16, 5, 22, 12, 11], "comps": [22.5, 20.0, 10.5, 6.0, 5.0]},
    {"uid": "NF3", "cat": "奶粉", "name": "奶粉·3段及有机段", "sku": 11, "gmv": 3900.0, "yoy": 16.8, "margin": 27.5, "asp": 335.0, "asp_unit": "元/罐(约800g)", "tier": "选择性投入",
     "tam": 320000.0, "cagr": 11.0, "median": 305.0, "band_lo": 140, "band_hi": 640, "market_band": [18, 44, 38], "our_band": [5, 30, 65],
     "chan": [18, 36, 12, 16, 13, 5], "comps": [20.0, 18.5, 9.5, 6.0, 5.5]},
]
for u in UNITS:
    assert abs(sum(u["chan"]) - 100) < 1e-9, u["uid"]
    assert abs(sum(u["market_band"]) - 100) < 1e-9, u["uid"]
    assert abs(sum(u["our_band"]) - 100) < 1e-9, u["uid"]
    assert abs(sum(TRACK_CHANNEL_MKT[u["cat"]]) - 100) < 1e-9
    assert abs(sum(COMPANY_CHANNEL_MIX) - 100) < 1e-9

# ---------------- 二、竞品身份模板（份额为各单元可及市场TAM口径%） ----------------
DIAPER_COMPS = [
    ("国际头部品牌A(外资一线纸尿裤)", "国际头部品牌", "全渠道+大牌心智，NB/S与M/L双段均衡", "纸尿裤双寡头之一"),
    ("国际头部品牌B(日系一线纸尿裤)", "日系国际品牌", "线下母婴连锁渠道强，拉拉裤/学步裤布局深", "纸尿裤双寡头之一"),
    ("国产头部品牌C(国产一线大众纸尿裤)", "国产头部品牌", "国产大众价位，全域铺货", "国产纸尿裤头部"),
    ("国产头部品牌D(国产一线高端纸尿裤)", "国产头部品牌", "功能性/高端定位，抖音内容种草强", "国产纸尿裤头部"),
    ("白牌工厂店集群", "白牌工厂店集群", "1688源头工厂+DTC低价切入", "不计单一品牌，集合口径"),
]
MILK_COMPS = [
    ("国产头部品牌E(国产高端奶粉一线)", "国产头部品牌", "有机/菁适定位，高端奶粉一线", "奶粉双寡头之一"),
    ("国产头部品牌F(国产大众奶粉一线)", "国产头部品牌", "大众价位全域铺货", "奶粉双寡头之一"),
    ("国际品牌G(跨国奶粉一线)", "国际品牌", "跨境+线下双渠道", "跨国奶粉头部"),
    ("连锁自有品牌H(母婴连锁PB)", "连锁自有品牌", "头部母婴连锁自有品牌，性价比", "渠道自有品牌"),
    ("新锐内容品牌I(抖音内容电商)", "新锐内容品牌", "内容种草起家，中高端成长型", "成长型新锐"),
]

def comp_rows(u):
    """返回该单元竞品明细行：[(名称,类型,份额,打法,备注)] + 我方 + 长尾残差。"""
    tmpl = DIAPER_COMPS if u["cat"] == "纸尿裤" else MILK_COMPS
    rows = [(t[0], t[1], s, t[2], t[3]) for t, s in zip(tmpl, u["comps"])]
    our_share = u["gmv"] / u["tam"] * 100
    tail = 100 - sum(u["comps"]) - our_share
    rows.append(("棉朵BloomBaby(我方)", "中国品牌", "按CP-02计算", "细分赛道全渠道矩阵", "份额=单元GMV(附件01)÷TAM(附件02)"))
    rows.append(("其他长尾卖家(合计)", "长尾", "残差", "分散中小卖家/白牌", "残差=100%−Σ列示竞品−我方份额"))
    return rows, our_share, tail

# ---------------- 三、CP规则（与附件04一致） ----------------
def score_growth(diff_pp):
    """CP-04 维度A 增长势能：增速差=我方同比−市场CAGR(pp)。"""
    if diff_pp >= 8: return 100
    if diff_pp >= 4: return 75
    if diff_pp >= 0: return 50
    if diff_pp >= -4: return 25
    return 0

def tier_overlap(x):
    """CP-05/CP-07 结构重合度分档：≥75→100,[60,75)→80,[45,60)→60,[30,45)→40,<30→20。"""
    if x >= 75: return 100
    if x >= 60: return 80
    if x >= 45: return 60
    if x >= 30: return 40
    return 20

def score_margin(m):
    """CP-06 维度C 毛利护城河：毛利率%。"""
    if m >= 28: return 100
    if m >= 25: return 80
    if m >= 22: return 60
    if m >= 19: return 40
    return 20

def composite(a, b, c, d):
    """CP-08 综合分=0.30A+0.25B+0.20C+0.25D。"""
    return round(0.30 * a + 0.25 * b + 0.20 * c + 0.25 * d, 2)

def position(score):
    """CP-08 位置分档。"""
    if score >= 80: return "领先位置"
    if score >= 65: return "有竞争力"
    if score >= 50: return "中游跟随"
    if score >= 35: return "弱势"
    return "边缘位置"

def overlap(mine, mkt):
    """结构重合度=Σ min(我方占比,市场占比)。"""
    return round(sum(min(a, b) for a, b in zip(mine, mkt)), 2)

# ---------------- 四、计算各单元评分与份额 ----------------
for u in UNITS:
    rows, our_share, tail = comp_rows(u)
    u["comp_detail"] = rows
    u["our_share"] = our_share
    u["tail_share"] = tail
    named = sorted(u["comps"], reverse=True)
    u["cr2"] = named[0] + named[1]
    u["cr5"] = sum(named[:5])
    u["top1"] = named[0]
    u["top2"] = named[1]
    u["diff_pp"] = round(u["yoy"] - u["cagr"], 1)
    u["band_overlap"] = overlap(u["our_band"], u["market_band"])
    u["chan_overlap"] = overlap(u["chan"], TRACK_CHANNEL_MKT[u["cat"]])
    u["score_a"] = score_growth(u["diff_pp"])
    u["score_b"] = tier_overlap(u["band_overlap"])
    u["score_c"] = score_margin(u["margin"])
    u["score_d"] = tier_overlap(u["chan_overlap"])
    u["total"] = composite(u["score_a"], u["score_b"], u["score_c"], u["score_d"])
    u["pos"] = position(u["total"])
    u["duopoly"] = "双寡头格局" if u["cr2"] >= 35 else "非双寡头"
    u["share_vs_top1"] = u["top1"] / u["our_share"]

TOTAL_GMV = sum(u["gmv"] for u in UNITS)
OVERALL = round(sum(u["gmv"] * u["total"] for u in UNITS) / TOTAL_GMV, 2)
OVERALL_POS = position(OVERALL)

# ---------------- 五、新进入者威胁评估（CP-09） ----------------
def e_price_score(ratio):
    """价格侵蚀力：目标价格比=目标带中位价÷我方ASP；越低越高威胁。"""
    if ratio <= 0.80: return 100
    if ratio <= 0.90: return 80
    if ratio <= 1.00: return 60
    if ratio <= 1.15: return 40
    return 20

def e_channel_score(n):
    """渠道卡位：已卡位核心渠道数≥4→100,3→75,2→50,1→25,0→0。"""
    return {0: 0, 1: 25, 2: 50, 3: 75, 4: 100}.get(min(n, 4), 100)

def e_cost_score(ratio):
    """供应链成本：成本指数比=其单位成本÷我方；越低越高威胁。"""
    if ratio <= 0.90: return 100
    if ratio <= 0.95: return 75
    if ratio <= 1.00: return 50
    if ratio <= 1.10: return 25
    return 0

def e_content_score(idx):
    """品牌认知：内容投放指数(我方=1.0)。"""
    if idx >= 1.5: return 100
    if idx >= 1.0: return 75
    if idx >= 0.5: return 50
    if idx > 0.2: return 25
    return 0

def e_expand_score(level):
    """扩张速度：扩张计划等级。"""
    return {"激进": 100, "积极": 75, "稳健": 50, "观望": 25, "未启动": 0}[level]

def threat_tier(s):
    if s >= 70: return "高威胁"
    if s >= 50: return "中高威胁"
    if s >= 30: return "中威胁"
    return "低威胁"

# target_mid=新进入者目标价格带中位价(元)；cost_idx=其单位成本指数(我方=1.0)
ENTRANTS = [
    {"eid": "E1", "name": "平台自有品牌切入纸尿裤中端带", "etype": "平台自有品牌", "target": "DM", "target_band": "中端带(15-24元/包)", "target_mid": 19.2, "chan_n": 3, "cost_idx": 0.92, "content_idx": 1.2, "expand": "积极", "eta": "2026Q1已上线", "basis": "天猫超市/抖音自有品牌纸尿裤中端带，定价低于市场中位价约12%，平台流量与成本双重优势"},
    {"eid": "E2", "name": "1688源头工厂白牌DTC切入NB/S低价带", "etype": "白牌工厂店集群升级", "target": "DN", "target_band": "低价带(8-15元/包)", "target_mid": 12.5, "chan_n": 2, "cost_idx": 0.85, "content_idx": 0.8, "expand": "稳健", "eta": "2026Q2铺货", "basis": "源头工厂绕开品牌商直供抖音/快手，NB/S低价带成本优势显著，内容投放温和放量"},
    {"eid": "E3", "name": "新锐有机奶粉品牌切入3段及有机段", "etype": "新锐内容品牌", "target": "NF3", "target_band": "高端带(450-640元/罐)", "target_mid": 362.0, "chan_n": 3, "cost_idx": 1.15, "content_idx": 1.8, "expand": "激进", "eta": "2026Q1首发", "basis": "抖音内容电商起家，有机/菁适定位，内容投放强度行业最高，产能扩张激进但成本高于我方"},
    {"eid": "E4", "name": "跨境平价奶粉品牌切入1段基础款", "etype": "跨境品牌", "target": "NF1", "target_band": "低中带(140-260元/罐)", "target_mid": 226.0, "chan_n": 2, "cost_idx": 0.88, "content_idx": 0.6, "expand": "积极", "eta": "2026Q1投产", "basis": "东南亚/欧洲产能跨境电商入华，1段基础款性价比路线，跨境+自营小程序双渠道"},
]
unit_by_uid = {u["uid"]: u for u in UNITS}
for e in ENTRANTS:
    u = unit_by_uid[e["target"]]
    e["price_ratio"] = round(e["target_mid"] / u["asp"], 4)
    e["s_price"] = e_price_score(e["price_ratio"])
    e["s_channel"] = e_channel_score(e["chan_n"])
    e["s_cost"] = e_cost_score(e["cost_idx"])
    e["s_content"] = e_content_score(e["content_idx"])
    e["s_expand"] = e_expand_score(e["expand"])
    e["score"] = round(0.25 * e["s_price"] + 0.20 * e["s_channel"] + 0.20 * e["s_cost"] + 0.20 * e["s_content"] + 0.15 * e["s_expand"], 2)
    e["tier"] = threat_tier(e["score"])

# ---------------- 六、竞品动态与市场事件 ----------------
EVENTS = [
    ("2025-11-05", "纸尿裤", "价格战", "国际头部品牌A在天猫NB/S段发起满减+赠品活动，成交价下降约8%，持续两周", "NB/S低价带成交价同比-8%", "DN价格保护压力上升，需防低价带份额被蚕食"),
    ("2025-11-18", "奶粉", "政策收紧", "婴幼儿配方奶粉注册与标签新规收紧，3段/有机段配方备案周期延长", "部分新锐品牌有机新品延期上市", "NF3准入壁垒上升，利好已持证头部与我方"),
    ("2025-12-02", "纸尿裤", "渠道扩张", "国际头部品牌B在线下母婴连锁新增260家门店陈列，覆盖三四线城市", "线下触点扩张约18%", "P-ML线下渠道竞争加剧，我方线下连锁需评估扩展"),
    ("2025-12-09", "奶粉", "新品上市", "国产头部品牌E推出有机3段新品，天猫首发30天GMV破亿", "有机3段价格带中枢上移约6%", "NF3高端带竞争白热化，我方有机SKU需跟进"),
    ("2025-12-15", "纸尿裤", "达人投放", "白牌工厂店集群抖音投放环比+60%，主攻NB/S低价带", "NB/S低价带白牌GMV环比+25%", "E2威胁印证：低价带DTC冲击加速"),
    ("2025-12-22", "奶粉", "人口数据", "2025年出生人口继续下滑约5%，1段奶粉新增需求收缩", "1段TAM增速预期下修至1%以下", "NF1基本盘承压，需向2段/高端迁移"),
    ("2026-01-06", "纸尿裤", "大促复盘", "双11纸尿裤低价带销量占比升至52%，中带占比下降", "低带GMV占比+6pp", "价格带结构向低带迁移，B维度匹配度需季度复核"),
    ("2026-01-10", "奶粉", "渠道变革", "抖音奶粉类目GMV占比升至16%，内容种草成主流获客方式", "抖音渠道奶粉GMV同比+38%", "奶粉渠道结构向内容电商倾斜，我方抖音占比偏低单元需补齐"),
    ("2026-01-12", "纸尿裤", "新进入者落地", "平台自有品牌在天猫超市上线纸尿裤中端带，定价低于市场中位价约12%", "中端带日销爬坡至头部店铺60%", "E1已落地，DM单元面临平台级价格与流量双重挤压"),
    ("2026-01-14", "奶粉", "新进入者落地", "跨境平价奶粉品牌东南亚产能投产，1段基础款跨境店GMV月环比+40%", "跨境1段基础款快速起量", "E4已起量，NF1低中带面临跨境性价比冲击"),
]

# ---------------- 七、写附件 ----------------
def write_sheet(ws, title, headers, rows, widths, notes=None):
    r = 1
    ws.cell(r, 1, title).font = openpyxl.styles.Font(bold=True, size=12)
    r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = openpyxl.styles.Font(italic=True, size=9, color="555555")
            r += 1
        r += 1
    hr = r
    for j, h in enumerate(headers, 1):
        ws.cell(hr, j, h)
    style_header(ws, hr, len(headers))
    r += 1
    for row in rows:
        for j, v in enumerate(row, 1):
            ws.cell(r, j, v)
        r += 1
    autowidth(ws, widths)
    wrap_all(ws, min_row=hr)
    ws.freeze_panes = ws.cell(hr + 1, 1).coordinate

# 附件01 我方细分赛道经营基线
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "子赛道经营基线"
rows = [[u["uid"], u["name"], u["cat"], u["sku"], u["gmv"], u["yoy"], u["margin"], u["asp"], u["asp_unit"], u["tier"], round(u["gmv"] / TOTAL_GMV * 100, 2)] for u in UNITS]
rows.append(["合计", "纸尿裤+奶粉细分赛道", "-", sum(u["sku"] for u in UNITS), TOTAL_GMV, "-", "-", "-", "-", "-", 100.0])
write_sheet(ws, f"棉朵BloomBaby 纸尿裤+奶粉细分赛道经营基线（2025年度，基准日{AS_OF}）",
            ["单元ID", "子赛道单元", "品类", "在售SKU数", "2025 GMV(万元)", "GMV同比%", "毛利率%", "ASP", "ASP口径", "战略分级", "占细分赛道GMV%"],
            rows, [9, 24, 8, 10, 14, 10, 10, 10, 18, 10, 16],
            notes=["口径：①GMV为2025年度口径(万元)；②同比=2025 vs 2024同口径；③毛利率=（GMV−采购成本−履约成本）/GMV；④ASP=GMV加权均价，纸尿裤按标准包(约40片)、奶粉按标准罐(约800g)；⑤战略分级为2025Q4品类战略会决议；⑥占比=单元GMV÷细分赛道GMV合计。"])
ws = wb.create_sheet("我方价格带分布")
rows = [[u["uid"], u["name"], u["band_lo"], u["band_hi"], u["our_band"][0], u["our_band"][1], u["our_band"][2], 100] for u in UNITS]
write_sheet(ws, "我方各单元价格带GMV分布（%，合计100）", ["单元ID", "子赛道单元", "价格带下限(元)", "价格带上限(元)", "低带占比%", "中带占比%", "高带占比%", "合计%"], rows, [9, 24, 14, 14, 10, 10, 10, 8],
            notes=["口径：价格带按单元市场主流规格划分低/中/高三档；占比=该单元2025年GMV在各价格带的分布，与附件02市场带分布对标(CP-05)。"])
ws = wb.create_sheet("我方渠道结构")
rows = [[u["uid"], u["name"]] + u["chan"] + [100] for u in UNITS]
write_sheet(ws, "我方各单元渠道GMV占比（%，合计100）", ["单元ID", "子赛道单元"] + CHANNELS + ["合计%"], rows, [9, 24] + [11] * 6 + [8],
            notes=["口径：占比=该单元2025年GMV在各渠道的分布；与附件03赛道市场渠道结构参照对标(CP-07)。"])
wb.save(os.path.join(ATT, "附件01_我方细分赛道经营基线.xlsx"))

# 附件02 细分赛道市场与竞品格局
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "市场全景"
rows = []
for u in UNITS:
    rows.append([u["uid"], u["name"], u["tam"], u["cagr"], u["cr2"], u["cr5"], u["median"], u["band_lo"], u["band_hi"], u["market_band"][0], u["market_band"][1], u["market_band"][2], u["top1"], u["top2"], round(u["our_share"], 4)])
rows.append(["合计", "纸尿裤+奶粉细分赛道", sum(u["tam"] for u in UNITS), "-", "-", "-", "-", "-", "-", "-", "-", "-", "-", "-", round(TOTAL_GMV / sum(u["tam"] for u in UNITS) * 100, 4)])
write_sheet(ws, "棉朵BloomBaby 纸尿裤+奶粉细分赛道市场全景（2025年可及市场口径，第三方监测2026-01）",
            ["单元ID", "子赛道单元", "可及市场TAM(万元)", "市场CAGR%", "CR2%", "CR5%", "市场中位价(元)", "价格带下限(元)", "价格带上限(元)", "低带占比%", "中带占比%", "高带占比%", "头部1份额%", "头部2份额%", "我方份额%(CP-02)"],
            rows, [9, 24, 16, 10, 9, 9, 12, 12, 12, 10, 10, 10, 12, 12, 14],
            notes=["口径：①TAM=可及市场规模(万元)=我方现有及计划渠道可触达的细分赛道市场；②CAGR=可及市场近3年复合增速；③CR2/CR5=前2/前5名品牌合计份额，由竞品明细表计算；④市场中位价=全单元可比口径中位价；⑤价格带占比=市场GMV在低/中/高带的分布；⑥我方份额=单元GMV(附件01)÷TAM，按CP-02计算不直接给出。"])
ws = wb.create_sheet("竞品份额明细")
rows = []
for u in UNITS:
    for name, typ, share, play, note in u["comp_detail"]:
        rows.append([u["uid"], u["name"], name, typ, share, play, note])
write_sheet(ws, "分单元竞品份额明细（可及市场TAM口径）",
            ["单元ID", "子赛道单元", "竞争者", "类型", "可及市场份额%", "核心打法", "备注"],
            rows, [9, 22, 34, 16, 14, 44, 40],
            notes=["口径：①份额=该竞争者在单元可及市场中的GMV占比(%)；②我方份额不直接给出，按CP-02以单元GMV÷TAM计算；③其他长尾卖家=残差项=100%−Σ列示份额（含我方）；④CR2=头部1+头部2，CR5=前5名合计，见市场全景表。"])
wb.save(os.path.join(ATT, "附件02_细分赛道市场与竞品格局.xlsx"))

# 附件03 渠道结构与公司概览
# 赛道渠道GMV = Σ单元(单元GMV×单元渠道占比)
track_chan_gmv = [round(sum(u["gmv"] * u["chan"][i] / 100 for u in UNITS), 2) for i in range(6)]
assert abs(sum(track_chan_gmv) - TOTAL_GMV) < 0.01
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "赛道渠道GMV概览"
rows = [[CHANNELS[i], track_chan_gmv[i], round(track_chan_gmv[i] / TOTAL_GMV * 100, 2), COMPANY_TOTAL_GMV * COMPANY_CHANNEL_MIX[i] / 100, round(track_chan_gmv[i] / (COMPANY_TOTAL_GMV * COMPANY_CHANNEL_MIX[i] / 100) * 100, 2)] for i in range(6)]
rows.append(["合计", TOTAL_GMV, 100.0, COMPANY_TOTAL_GMV, round(TOTAL_GMV / COMPANY_TOTAL_GMV * 100, 2)])
write_sheet(ws, "棉朵BloomBaby 纸尿裤+奶粉细分赛道渠道GMV概览（2025年度）",
            ["渠道", "细分赛道GMV(万元)", "占细分赛道比%", "公司该渠道GMV(万元)", "赛道占公司该渠道比%"],
            rows, [14, 18, 14, 20, 20],
            notes=["口径：①细分赛道渠道GMV=Σ单元(单元GMV×该单元渠道占比)，单元渠道占比取自附件01；②公司该渠道GMV=公司总GMV168,500万×公司渠道结构；③赛道占公司该渠道比=细分赛道GMV÷公司该渠道GMV，衡量该赛道对公司各渠道的贡献度。"])
ws = wb.create_sheet("赛道市场渠道结构")
rows = [["纸尿裤赛道"] + TRACK_CHANNEL_MKT["纸尿裤"] + [100], ["奶粉赛道"] + TRACK_CHANNEL_MKT["奶粉"] + [100]]
write_sheet(ws, "纸尿裤/奶粉赛道市场渠道结构参照（2025年第三方监测估算，%）",
            ["赛道"] + CHANNELS + ["合计%"], rows, [12] + [12] * 6 + [8],
            notes=["口径：赛道市场渠道结构=该赛道全市场GMV在各渠道的分布估算，用于CP-07渠道结构匹配度对标；与我方单元渠道占比(附件01)计算结构重合度。"])
ws = wb.create_sheet("公司渠道结构")
rows = [[CHANNELS[i], COMPANY_TOTAL_GMV * COMPANY_CHANNEL_MIX[i] / 100, COMPANY_CHANNEL_MIX[i]] for i in range(6)]
rows.append(["合计", COMPANY_TOTAL_GMV, 100])
write_sheet(ws, "棉朵BloomBaby 公司整体渠道结构（2025年度，%）",
            ["渠道", "公司GMV(万元)", "占比%"], rows, [14, 16, 10],
            notes=["口径：公司总GMV=168,500万元(2025年度)，含纸尿裤/奶粉外的辅食/洗护/玩具/出行等品类；用于对比细分赛道与公司整体的渠道结构差异。"])
wb.save(os.path.join(ATT, "附件03_渠道结构与公司概览.xlsx"))

# 附件04 细分赛道评估规则
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "评估规则"
write_sheet(ws, "棉朵BloomBaby 纸尿裤+奶粉细分赛道竞争位置评估规则 CP-01~CP-10",
            ["规则", "内容", "判定对象"], [
    ["CP-01", f"评估对象=棉朵BloomBaby纸尿裤+奶粉细分赛道6个子单元（DN/DM/DT/NF1/NF2/NF3）；基准日={AS_OF}；金额单位万元(ASP除外为元)；市场份额分母=单元可及市场TAM(附件02)", "全部单元"],
    ["CP-02", "单元市场份额=单元2025 GMV(附件01)÷可及市场TAM2025(附件02)×100%；TAM为分母唯一口径，不得用全球市场或母婴大盘口径替代", "全部单元"],
    ["CP-03", "双寡头格局判定：CR2=头部1+头部2份额(附件02竞品明细)；CR2≥35%判定为双寡头格局；报告须列示CR2/CR5/我方份额/长尾残差", "全部单元"],
    ["CP-04", "维度A 增长势能(权重30%)：增速差=我方GMV同比%(附件01)−市场CAGR%(附件02)；≥+8pp得100分，[+4,+8)得75分，[0,+4)得50分，[-4,0)得25分，<-4pp得0分", "全部单元"],
    ["CP-05", "维度B 价格带适配(权重25%)：结构重合度=Σ_band min(我方带占比,市场带占比)×100(附件01/02价格带分布)；≥75得100分，[60,75)得80分，[45,60)得60分，[30,45)得40分，<30得20分", "全部单元"],
    ["CP-06", "维度C 毛利护城河(权重20%)：毛利率=附件01毛利率%；≥28%得100分，[25,28)得80分，[22,25)得60分，[19,22)得40分，<19%得20分", "全部单元"],
    ["CP-07", "维度D 渠道结构匹配(权重25%)：渠道重合度=Σ_ch min(我方渠道占比,赛道市场渠道结构占比)×100(附件01/03)；分档同CP-05", "全部单元"],
    ["CP-08", "单元综合竞争力得分=0.30×A+0.25×B+0.20×C+0.25×D，保留2位小数；≥80=领先位置，[65,80)=有竞争力，[50,65)=中游跟随，[35,50)=弱势，<35=边缘位置；公司整体得分=Σ(单元GMV×综合分)÷Σ单元GMV，按同档判定", "全部单元+公司整体"],
    ["CP-09", "新进入者威胁评估：5维加权=0.25×价格侵蚀力+0.20×渠道卡位+0.20×供应链成本+0.20×品牌认知+0.15×扩张速度；各维分档见「威胁评估分档」表；威胁分≥70=高威胁，[50,70)=中高威胁，[30,50)=中威胁，<30=低威胁", "新进入者"],
    ["CP-10", "输出《棉朵BloomBaby纸尿裤奶粉赛道竞争位置评估报告》xlsx，含：评估口径、子赛道评分总表、维度得分明细、份额与双寡头格局参照、价格带与渠道对标、新进入者威胁评估、公司整体结论、复算索引八部分", "最终交付物"],
], [10, 96, 22])
ws = wb.create_sheet("威胁评估分档")
write_sheet(ws, "CP-09 新进入者威胁评估分档明细（原始指标→0-100分）",
            ["维度", "原始指标", "分档规则(得分)"], [
    ["价格侵蚀力(权重25%)", "目标价格比=新进入者目标价格带中位价÷我方该单元ASP", "≤0.80→100；(0.80,0.90]→80；(0.90,1.00]→60；(1.00,1.15]→40；>1.15→20（价格越低威胁越高）"],
    ["渠道卡位(权重20%)", "已卡位核心渠道数=其在天猫/抖音/快手/线下/自营/跨境中形成规模销售的数量", "≥4→100；=3→75；=2→50；=1→25；=0→0"],
    ["供应链成本(权重20%)", "成本指数比=其单位成本指数÷我方成本指数(我方=1.0)", "≤0.90→100；(0.90,0.95]→75；(0.95,1.00]→50；(1.00,1.10]→25；>1.10→0（成本越低威胁越高）"],
    ["品牌认知(权重20%)", "内容投放指数=其内容种草/投放强度相对我方(我方=1.0)", "≥1.5→100；[1.0,1.5)→75；[0.5,1.0)→50；(0.2,0.5)→25；≤0.2→0"],
    ["扩张速度(权重15%)", "扩张计划等级=产能/渠道/资本扩张意愿评估", "激进→100；积极→75；稳健→50；观望→25；未启动→0"],
    ["威胁分档", "威胁得分=Σ(维度分×权重)", "≥70=高威胁；[50,70)=中高威胁；[30,50)=中威胁；<30=低威胁"],
], [18, 40, 96])
wb.save(os.path.join(ATT, "附件04_细分赛道评估规则.xlsx"))

# 附件05 竞品动态与新进入者事件
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "竞品动态"
rows = [[d, cat, typ, desc, impact, meaning] for d, cat, typ, desc, impact, meaning in EVENTS]
write_sheet(ws, "棉朵BloomBaby 纸尿裤+奶粉赛道竞品动态与市场事件（2025Q4~2026Q1）",
            ["日期", "品类", "事件类型", "事件描述", "量化影响", "对我方含义"], rows, [12, 8, 12, 56, 30, 44],
            notes=["说明：本表为战略部竞品情报周报摘录，用于竞争位置评估的定性参照；量化影响为情报估算值，不进入CP-01~CP-10评分计算。"])
ws = wb.create_sheet("新进入者档案")
rows = [[e["eid"], e["name"], e["etype"], e["target_band"], unit_by_uid[e["target"]]["name"], e["target_mid"], e["chan_n"], e["cost_idx"], e["content_idx"], e["expand"], e["eta"], e["basis"]] for e in ENTRANTS]
write_sheet(ws, "细分赛道新进入者档案（原始指标，CP-09分档由规则计算）",
            ["编号", "新进入者", "类型", "目标价格带", "目标单元", "目标带中位价(元)", "卡位渠道数", "成本指数(我方=1.0)", "内容投放指数(我方=1.0)", "扩张等级", "预计进入", "情报依据"],
            rows, [8, 34, 18, 20, 20, 14, 10, 18, 20, 10, 12, 60],
            notes=["口径：①目标价格比=目标带中位价÷我方该单元ASP(附件01)，由CP-09分档；②卡位渠道数=其在天猫/抖音/快手/线下/自营/跨境中形成规模销售的数量；③成本/内容指数以我方=1.0为基准；④本表只提供原始指标，5维得分与威胁分由CP-09计算。"])
wb.save(os.path.join(ATT, "附件05_竞品动态与新进入者事件.xlsx"))

# ---------------- 八、交付物 ----------------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "评估口径"
write_sheet(ws, "棉朵BloomBaby 纸尿裤+奶粉赛道竞争位置评估报告——评估口径", ["项目", "内容"], [
    ["评估对象", "纸尿裤+奶粉细分赛道6个子单元：DN纸尿裤NB/S新生段、DM纸尿裤M/L主力段、DT纸尿裤拉拉裤/学步裤、NF1奶粉1段、NF2奶粉2段、NF3奶粉3段及有机段"],
    ["基准日", f"{AS_OF}；经营数据=2025年度；市场数据=2025Q4第三方监测口径"],
    ["金额单位", "GMV/TAM=万元人民币；ASP=元/销售单位（纸尿裤元/包约40片，奶粉元/罐约800g）"],
    ["市场份额口径", "单元份额=单元2025 GMV÷可及市场TAM×100%（CP-02，TAM为唯一分母）"],
    ["双寡头格局判定", "CR2=头部1+头部2份额；CR2≥35%判定双寡头格局（CP-03）"],
    ["四维评分", "A增长势能30%（增速差分档）/B价格带适配25%（结构重合度）/C毛利护城河20%（毛利率分档）/D渠道结构匹配25%（渠道重合度）"],
    ["位置分档", "≥80领先位置/[65,80)有竞争力/[50,65)中游跟随/[35,50)弱势/<35边缘位置（CP-08）"],
    ["新进入者威胁", "5维加权（价格侵蚀25%/渠道卡位20%/供应链成本20%/品牌认知20%/扩张速度15%）；≥70高威胁/[50,70)中高/[30,50)中/<30低（CP-09）"],
    ["与全品类评估差异", "本报告只覆盖纸尿裤+奶粉两个细分赛道6个子单元，不做母婴全品类行业级评估；评分维度改为价格带适配+渠道结构匹配，直接对标细分赛道结构"],
], [18, 110])
ws = wb.create_sheet("子赛道评分总表")
rows = []
for u in UNITS:
    rows.append([u["uid"], u["name"], u["cat"], u["gmv"], u["tam"], round(u["our_share"], 4), u["diff_pp"], u["score_a"], u["band_overlap"], u["score_b"], u["margin"], u["score_c"], u["chan_overlap"], u["score_d"], u["total"], u["pos"]])
rows.append(["公司整体", "纸尿裤+奶粉细分赛道", "-", TOTAL_GMV, sum(u["tam"] for u in UNITS), round(TOTAL_GMV / sum(u["tam"] for u in UNITS) * 100, 4), "-", "-", "-", "-", "-", "-", "-", "-", OVERALL, OVERALL_POS])
write_sheet(ws, "子赛道竞争力评分总表（6单元+公司整体）",
            ["单元ID", "子赛道单元", "品类", "GMV(万元)", "TAM(万元)", "市场份额%", "增速差pp", "A得分", "价格带重合度%", "B得分", "毛利率%", "C得分", "渠道重合度%", "D得分", "综合分", "位置档"],
            rows, [9, 24, 8, 11, 12, 10, 10, 8, 13, 8, 10, 8, 13, 8, 9, 11])
ws = wb.create_sheet("维度得分明细")
rows = []
for u in UNITS:
    rows += [
        [u["uid"], u["name"], "A 增长势能", f"增速差={u['yoy']}−{u['cagr']}={u['diff_pp']}pp", u["score_a"]],
        [u["uid"], u["name"], "B 价格带适配", f"结构重合度={u['band_overlap']}%（我方{u['our_band']} vs 市场{u['market_band']}）", u["score_b"]],
        [u["uid"], u["name"], "C 毛利护城河", f"毛利率={u['margin']}%", u["score_c"]],
        [u["uid"], u["name"], "D 渠道结构匹配", f"渠道重合度={u['chan_overlap']}%（我方{u['chan']} vs {u['cat']}赛道{TRACK_CHANNEL_MKT[u['cat']]}）", u["score_d"]],
    ]
write_sheet(ws, "四维得分计算明细（6单元×4维=24行）", ["单元ID", "子赛道单元", "维度", "计算过程", "得分"], rows, [9, 22, 18, 100, 8])
ws = wb.create_sheet("份额与双寡头格局")
rows = []
for u in UNITS:
    rows.append([u["uid"], u["name"], u["tam"], u["gmv"], round(u["our_share"], 4), u["top1"], u["top2"], u["cr2"], u["cr5"], round(sum(u["comps"][2:]), 2), round(u["tail_share"], 2), u["duopoly"], round(u["share_vs_top1"], 1)])
write_sheet(ws, "市场份额与双寡头格局参照（CP-02/CP-03）",
            ["单元ID", "子赛道单元", "TAM(万元)", "我方GMV(万元)", "我方份额%", "头部1份额%", "头部2份额%", "CR2%", "CR5%", "中小竞品合计%", "长尾残差%", "格局判定", "我方份额÷头部1(倍)"],
            rows, [9, 22, 12, 12, 10, 12, 12, 9, 9, 14, 12, 12, 16],
            notes=["口径：我方份额=单元GMV÷TAM(CP-02)；CR2=头部1+头部2；中小竞品合计=列示竞品中除头部2外的份额合计；长尾残差=100%−Σ列示竞品−我方份额；格局判定CR2≥35%=双寡头(CP-03)。"])
ws = wb.create_sheet("价格带对标")
rows = []
for u in UNITS:
    rows.append([u["uid"], u["name"], u["band_lo"], u["band_hi"], u["market_band"][0], u["market_band"][1], u["market_band"][2], u["our_band"][0], u["our_band"][1], u["our_band"][2], u["band_overlap"], u["score_b"], u["median"], u["asp"]])
write_sheet(ws, "价格带结构对标（CP-05：结构重合度=Σmin(我方带占比,市场带占比)）",
            ["单元ID", "子赛道单元", "价格带下限(元)", "价格带上限(元)", "市场低带%", "市场中带%", "市场高带%", "我方低带%", "我方中带%", "我方高带%", "结构重合度%", "B得分", "市场中位价(元)", "我方ASP(元)"],
            rows, [9, 22, 12, 12, 10, 10, 10, 10, 10, 10, 12, 8, 14, 12])
ws = wb.create_sheet("渠道结构对标")
rows = []
for u in UNITS:
    rows.append([u["uid"], u["name"], u["cat"]] + u["chan"] + TRACK_CHANNEL_MKT[u["cat"]] + [u["chan_overlap"], u["score_d"]])
write_sheet(ws, "渠道结构对标（CP-07：渠道重合度=Σmin(我方渠道占比,赛道市场渠道结构占比)）",
            ["单元ID", "子赛道单元", "赛道"] + [f"我方{c}" for c in CHANNELS] + [f"赛道{c}" for c in CHANNELS] + ["渠道重合度%", "D得分"],
            rows, [9, 22, 8] + [10] * 6 + [10] * 6 + [12, 8])
ws = wb.create_sheet("新进入者威胁评估")
rows = []
for e in ENTRANTS:
    rows.append([e["eid"], e["name"], e["etype"], unit_by_uid[e["target"]]["name"], e["target_band"], e["price_ratio"], e["s_price"], e["chan_n"], e["s_channel"], e["cost_idx"], e["s_cost"], e["content_idx"], e["s_content"], e["expand"], e["s_expand"], e["score"], e["tier"], e["eta"]])
write_sheet(ws, "新进入者威胁评估（CP-09：5维加权=0.25价格+0.20渠道+0.20成本+0.20认知+0.15扩张）",
            ["编号", "新进入者", "类型", "目标单元", "目标价格带", "目标价格比", "价格分", "卡位渠道数", "渠道分", "成本指数", "成本分", "内容指数", "认知分", "扩张等级", "扩张分", "威胁得分", "威胁档", "预计进入"],
            rows, [8, 32, 18, 20, 20, 10, 8, 10, 8, 10, 8, 10, 8, 10, 8, 10, 10, 12])
ws = wb.create_sheet("公司整体结论")
write_sheet(ws, "棉朵BloomBaby 纸尿裤+奶粉赛道竞争位置评估——公司整体结论", ["项目", "结果", "依据/含义"], [
    ["细分赛道总GMV", f"{TOTAL_GMV:,.0f}万元", "6单元GMV合计(附件01)"],
    ["细分赛道总TAM", f"{sum(u['tam'] for u in UNITS):,.0f}万元", "6单元TAM合计(附件02)"],
    ["公司整体市场份额", f"{TOTAL_GMV / sum(u['tam'] for u in UNITS) * 100:.4f}%", "CP-02：总GMV÷总TAM"],
    ["公司整体竞争力得分", f"{OVERALL}分 → {OVERALL_POS}", "CP-08：Σ(单元GMV×综合分)÷ΣGMV"],
    ["格局判定", "6个单元CR2=37.0%~44.0%，全部≥35% → 全部呈双寡头格局", "CP-03"],
    ["领先位置单元", "DN纸尿裤NB/S新生段87.00、DM纸尿裤M/L主力段84.50", "CP-08：双寡头夹缝中我方增长质量领先"],
    ["有竞争力单元", "NF3奶粉3段及有机段78.50、NF2奶粉2段71.00", "高端奶粉增长与价格带匹配支撑"],
    ["中游跟随单元", "NF1奶粉1段62.00、DT纸尿裤拉拉裤/学步裤58.00", "增速转负/品类结构拖累"],
    ["新进入者威胁", "E1平台自有品牌76.25高、E4跨境平价奶粉71.25高、E2源头工厂白牌72.50高、E3新锐有机奶粉60.00中高", "CP-09：威胁整体偏高，集中于DN/DM/NF1/NF3"],
    ["战略含义", "①守住DN/DM领先位置是细分赛道基本盘；②NF1/DT中游单元需结构升级或收缩评估；③双寡头格局下份额绝对值小(0.81%~1.96%)，竞争焦点是增速差与价格带匹配而非份额攻坚；④新进入者威胁集中在低价带与平台自有品牌，需价格带卡位与渠道结构补齐", "评分结果推导，详见各分表"],
], [20, 96, 70])
ws = wb.create_sheet("复算索引")
write_sheet(ws, "关键数字复算索引", ["数字", "公式/来源", "结果"], [
    ["单元市场份额", "单元GMV÷TAM×100%（如DN 5,200÷380,000）", "DN1.3684%/DM1.7778%/DT0.8077%/NF1 1.3818%/NF2 1.9583%/NF3 1.2188%"],
    ["CR2/CR5", "头部1+头部2 / 前5名合计（竞品明细）", "42.0/42.0/37.0/44.0/42.5/38.5；CR5=61.5/64.5/57.0/65.5/64.0/59.5"],
    ["价格带结构重合度", "Σmin(我方带占比,市场带占比)", "DN72→B80；DM92→B100；DT96→B100；NF1 94→B100；NF2 56→B60；NF3 73→B80"],
    ["渠道结构重合度", "Σmin(我方渠道占比,赛道结构占比)", "DN94/DM97/DT85/NF1 90/NF2 96→D100；NF3 69→D80"],
    ["综合分", "0.30A+0.25B+0.20C+0.25D", "87.00/84.50/58.00/62.00/71.00/78.50"],
    ["公司整体得分", "Σ(单元GMV×综合分)÷ΣGMV=3,100,550÷41,000", f"{OVERALL} → {OVERALL_POS}"],
    ["威胁得分", "0.25价格+0.20渠道+0.20成本+0.20认知+0.15扩张", "E1 76.25/E2 72.50/E3 60.00/E4 71.25"],
], [22, 80, 70])
wb.save(os.path.join(DEL, "棉朵BloomBaby纸尿裤奶粉赛道竞争位置评估报告.xlsx"))

# ---------------- 九、stats.json ----------------
stats = {
    "tid": TID,
    "scene": "棉朵BloomBaby纸尿裤+奶粉细分赛道竞争位置专项：双寡头格局份额测算+四维评分+价格带/渠道对标+新进入者威胁评估",
    "as_of": AS_OF,
    "unit_def": "GMV/TAM=万元；ASP=元/销售单位；份额=单元GMV÷TAM",
    "track_total": {
        "gmv": TOTAL_GMV, "tam": sum(u["tam"] for u in UNITS),
        "our_share": round(TOTAL_GMV / sum(u["tam"] for u in UNITS) * 100, 4),
        "sku": sum(u["sku"] for u in UNITS),
    },
    "units": {u["uid"]: {
        "name": u["name"], "cat": u["cat"], "sku": u["sku"], "gmv": u["gmv"], "tam": u["tam"],
        "our_share": round(u["our_share"], 4), "yoy": u["yoy"], "cagr": u["cagr"], "diff_pp": u["diff_pp"],
        "margin": u["margin"], "asp": u["asp"], "median": u["median"],
        "cr2": u["cr2"], "cr5": u["cr5"], "top1": u["top1"], "top2": u["top2"],
        "mid_small_sum": round(sum(u["comps"][2:]), 2), "tail_share": round(u["tail_share"], 2),
        "duopoly": u["duopoly"], "share_vs_top1": round(u["share_vs_top1"], 1),
        "band_overlap": u["band_overlap"], "chan_overlap": u["chan_overlap"],
        "score_a": u["score_a"], "score_b": u["score_b"], "score_c": u["score_c"], "score_d": u["score_d"],
        "total": u["total"], "pos": u["pos"],
        "market_band": u["market_band"], "our_band": u["our_band"], "chan": u["chan"],
    } for u in UNITS},
    "overall": {"score": OVERALL, "pos": OVERALL_POS,
                "weighted_sum": round(sum(u["gmv"] * u["total"] for u in UNITS), 2)},
    "entrants": {e["eid"]: {
        "name": e["name"], "target": e["target"], "target_unit": unit_by_uid[e["target"]]["name"],
        "price_ratio": e["price_ratio"], "s_price": e["s_price"], "s_channel": e["s_channel"],
        "s_cost": e["s_cost"], "s_content": e["s_content"], "s_expand": e["s_expand"],
        "score": e["score"], "tier": e["tier"],
    } for e in ENTRANTS},
    "channel_gmv": {CHANNELS[i]: track_chan_gmv[i] for i in range(6)},
    "company_channel_gmv": {CHANNELS[i]: round(COMPANY_TOTAL_GMV * COMPANY_CHANNEL_MIX[i] / 100, 2) for i in range(6)},
    "position_counts": {p: sum(1 for u in UNITS if u["pos"] == p) for p in ["领先位置", "有竞争力", "中游跟随", "弱势", "边缘位置"]},
    "threat_counts": {t: sum(1 for e in ENTRANTS if e["tier"] == t) for t in ["高威胁", "中高威胁", "中威胁", "低威胁"]},
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print(f"{TID}: units={len(UNITS)} entrants={len(ENTRANTS)} overall={OVERALL}({OVERALL_POS}) "
      f"pos={stats['position_counts']} threat={stats['threat_counts']}")
for u in UNITS:
    print(f"  {u['uid']} {u['name']}: share={u['our_share']:.4f}% CR2={u['cr2']} B={u['score_b']}({u['band_overlap']}) D={u['score_d']}({u['chan_overlap']}) total={u['total']} {u['pos']}")
for e in ENTRANTS:
    print(f"  {e['eid']} {e['name']}: score={e['score']} {e['tier']}")
