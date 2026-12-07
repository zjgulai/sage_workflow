#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037488170405668 品类战略规划工作流 > 识别品类增长机会（P1，meta_hit=true）
差异化场景：2026 棉朵BloomBaby 国内直营旗舰店（SH-S01 上海静安旗舰店、CD-S01 成都春熙旗舰店）
          + 微信小程序私域 + O2O 同城即时达 10 个母婴生活场景细分品类增长机会识别
          （CNY 人民币口径，总专项预算 ¥1,800.00 万元，突出效期管理、同城仓配履约、礼盒化客单提升三大约束）
产出：attachments/ 5份xlsx + deliverables/ 1份含真实Excel公式多Sheet工作簿xlsx + tmp/stats.json
"""
import io
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from xlsx_common import WRAP, autowidth, pct, style_header, wrap_all, write_title

TID = "7709037488170405668"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF = "2026-01-10"
BUDGET_POOL_WAN = Decimal("1800.00")  # ¥1,800.00 万元 CNY

# 样式常量
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
TOTAL_FILL = PatternFill("solid", fgColor="F2F4F8")
THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)
BOLD_FONT = Font(bold=True)


# ============ 精度工具（全 Decimal 算术，零浮点舍入偏差） ============
def D(val):
    return val if isinstance(val, Decimal) else Decimal(str(val))


def d_round(val, digits="0.01"):
    return D(val).quantize(Decimal(digits), rounding=ROUND_HALF_UP)


def f2(val):
    return float(d_round(val, "0.01"))


def f4(val):
    return float(d_round(val, "0.0001"))


def f1(val):
    return float(d_round(val, "0.1"))


def sum2(xs):
    return float(sum((D(x) for x in xs), Decimal("0.00")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


# ============ 1. 10个国内母婴生活场景细分品类主数据与约束参数 ============
CHANNELS = [
    "SH-S01上海静安旗舰店",
    "CD-S01成都春熙旗舰店",
    "微信小程序私域",
    "O2O同城即时达",
]

# 品类定义：(cat_id, 品类名称, 生活场景定位, 代表SKU,
#           market_2025_wan, cagr_2026, ind_margin, cr3, search_growth,
#           supply_maturity, stock_fill_rate, ba_exp_score, gift_bom_score, o2o_fulfill_rate, compliance_score,
#           shelf_life_m, expiry_loss_rate, weight_kg, volume_m3,
#           compliance_status, market_drivers, constraint_note, channel_strategy)
CATEGORIES = [
    (
        "CAT-01", "新生儿院线待产与满月礼盒", "产房急救+亲友满月节礼", "MB-300/BS-300/CM-50/MP-60组合",
        78000.0, 0.23, 0.56, 0.31, 0.34,
        4.6, 0.94, 4.7, 4.8, 0.93, 5.0,
        24, 0.015, 3.8, 0.045,
        "二类洗护+婴童纺织备案齐全",
        "一二线高净值孕产礼赠刚需+院线周边30分钟急送场景爆发",
        "标准两轮骑手可达；礼盒化客单价提升显著且高毛利；需控24个月套盒批号一致",
        "双店BA院线试配体验+私域伴手礼定制+O2O产房急救包极速达",
    ),
    (
        "CAT-02", "敏肌婴童专研洗护", "换季湿疹/泛红高频专研护理", "BS-300/CM-50专研版",
        105000.0, 0.24, 0.58, 0.38, 0.32,
        4.1, 0.84, 4.1, 3.8, 0.84, 4.4,
        18, 0.038, 0.9, 0.008,
        "二类婴童功效洗护+化妆品完整备案",
        "母婴敏肌分阶护理趋势强劲，私域复购周期短(45天)且单客年消费高",
        "18个月短效期且近效期损耗率3.8%>=3.5%，触发高风险效期惩罚(-0.40)致由S降为A",
        "门店肤质测试锁客+私域周期购订阅制+小批高频调拨严控前置仓效期",
    ),
    (
        "CAT-03", "夜用防漏超薄拉拉裤与便携湿巾", "夜间安睡/外出突发断货急救", "NB-Pull/NB-DB02/FW-80",
        165000.0, 0.07, 0.33, 0.62, 0.14,
        4.5, 0.95, 3.5, 2.6, 0.96, 5.0,
        24, 0.024, 2.6, 0.032,
        "日用耗材国标质检完备",
        "O2O夜间应急下单最高频引流入口，老客私域复购惯性强",
        "毛利薄(行业33%)且CR3=62%；24个月效期损耗2.4%(-0.20)；降价绑赠礼盒毛利稀释(-2.2%)禁批礼盒研发",
        "作为O2O同城流量钩子稳盘+私域多箱季卡锁客+严禁降价凑单伪礼盒",
    ),
    (
        "CAT-04", "轻量化折叠伞车与同城出行背带", "城市公园/商场短途遛娃出行", "BB-1000/HT-01",
        64000.0, 0.16, 0.49, 0.44, 0.25,
        4.2, 0.88, 4.4, 3.2, 0.52, 4.8,
        999, 0.002, 9.8, 0.420,
        "国家3C童车安全认证完备",
        "高颜值轻量可登机出行升级，门店实推对比成交转化率高",
        "BB-1000重9.8kg/体积0.42m3远超两轮骑手限值(<=5kg/<=0.06m3)，触发-0.35惩罚且O2O专项预算强制归0",
        "聚焦SH-S01/CD-S01门店试推体验+私域线上下单四轮专送或门店自提",
    ),
    (
        "CAT-05", "高客单可旋转智能安全座椅", "家庭自驾安全出行升级", "CS-200升级款",
        42000.0, 0.04, 0.37, 0.68, 0.09,
        3.4, 0.72, 3.2, 1.8, 0.25, 4.0,
        999, 0.001, 11.2, 0.380,
        "3C+i-Size认证完备，缺门店实车安装技师",
        "中大件耐用品，但公域电商价格战严重且本地门店占坪高、安装履约重",
        "超重超体积禁O2O(-0.35)+CR3=68%红海+低周转低礼盒，机会指数<3.00列D级压缩止损",
        "不进O2O前置仓、缩减门店样机陈列面积，仅保留旗舰店预约安装服务",
    ),
    (
        "CAT-06", "恒温调奶与辅食微厨小电", "6月龄辅食添加+夜间精准喂养", "PT-03/FM-02/BF-150",
        65000.0, 0.17, 0.47, 0.46, 0.22,
        4.1, 0.87, 4.1, 4.1, 0.86, 4.6,
        999, 0.004, 3.4, 0.042,
        "小家电3C与食品接触级认证完备",
        "科学精准喂养刚需，辅食机+玻璃奶瓶礼盒套组拉高客单显著",
        "单件控制在3.4kg/0.042m3内适配同城配送；需强化SH/CD门店现磨辅食演示区",
        "门店实操试用转化+私域辅食食谱社群带货+礼盒套装拉动连带",
    ),
    (
        "CAT-07", "便携防摔吸管杯与户外喂养配件", "商场/早教/户外应急补水配件", "SC-250/便携餐盒",
        38000.0, 0.11, 0.39, 0.52, 0.15,
        3.8, 0.83, 3.3, 2.8, 0.84, 4.2,
        60, 0.006, 0.6, 0.006,
        "食品接触材料国标合格",
        "门店收银台与O2O满减凑单高毛利小件，丢损补买频次稳定",
        "无明显效期与配送限制，但市场绝对体量中等、礼盒客单提升幅度有限",
        "双店收银台场景陈列+O2O主品顺带凑单+私域积分换购",
    ),
    (
        "CAT-08", "有机棉恒温分腿睡袋与护脊床品", "四季分阶安睡环境+新生礼盒", "BS-4P/MP-60/有机棉睡袋",
        92000.0, 0.22, 0.57, 0.33, 0.29,
        4.5, 0.91, 4.6, 4.7, 0.90, 5.0,
        999, 0.005, 1.8, 0.025,
        "A类婴幼儿有机棉纺织国标齐全",
        "一二线家长关注睡眠温控与安全，高颜值有机棉礼盒复购跨季稳定",
        "零短效期损耗、支持两轮即时达且礼盒化客单提升+36%并推升毛利(+0.25)",
        "门店触感对比陈列+私域分月龄睡眠顾问推荐+年货/换季礼盒主推",
    ),
    (
        "CAT-09", "0-3岁蒙氏感统益智早教礼盒", "居家早教陪伴+周岁节庆礼赠", "TK-100/SW-60礼盒版",
        54000.0, 0.18, 0.54, 0.39, 0.26,
        4.2, 0.89, 4.2, 4.6, 0.88, 4.8,
        999, 0.003, 2.2, 0.036,
        "国标玩具CCC及环保水性漆检测齐全",
        "节日与周岁伴手礼需求旺盛，门店互动区家长带娃停留转化高",
        "无短效期担忧，单件尺寸适中可同城专送，礼盒化溢价(+38%)与毛利双优",
        "双店亲子互动区体验+私域节庆定制贺卡礼盒+O2O同城急送送礼",
    ),
    (
        "CAT-10", "婴幼儿居家智能看护与医疗体温监测", "夜间突发发热应急+居家看护", "TP-02/智能体征监测",
        56000.0, 0.18, 0.50, 0.66, 0.27,
        3.6, 0.78, 3.6, 2.5, 0.83, 3.0,
        24, 0.022, 0.5, 0.004,
        "二类医疗器械经营与门店备案审批中(3.0分)",
        "夜间应急发热O2O搜购刚需爆发，毛利空间尚可但受头部器械大厂CR3=66%挤压",
        "二类器械门店备案待完成+前置仓齐码率78%+电子校准/探头24月效期损耗2.2%(-0.20)致落入B级",
        "优先完成上海/成都门店二类器械备案+夜间O2O急救试点+不盲目扩SKU",
    ),
]

# 40条渠道明细原始参数：(cat_id -> {ch: (qty, price, margin, return_rate, gift_price, gift_margin_delta, turnover_days, inv_wan)})
# 注意：2025成交GMV(万元)严格按 round(qty * price / 10000, 2) 计算
CH_RAW = {
    "CAT-01": {
        "SH-S01上海静安旗舰店": (7600, 560.0, 0.56, 0.020, 760.0, 0.020, 32, 36.0),
        "CD-S01成都春熙旗舰店": (5800, 540.0, 0.55, 0.022, 735.0, 0.018, 35, 29.0),
        "微信小程序私域":        (8800, 550.0, 0.54, 0.028, 745.0, 0.022, 26, 38.0),
        "O2O同城即时达":         (4800, 530.0, 0.51, 0.015, 700.0, 0.012, 22, 24.0),
    },
    "CAT-02": {
        "SH-S01上海静安旗舰店": (13200, 235.0, 0.58, 0.018, 305.0, 0.015, 42, 31.0),
        "CD-S01成都春熙旗舰店": (10800, 225.0, 0.57, 0.020, 290.0, 0.012, 46, 26.0),
        "微信小程序私域":        (26000, 220.0, 0.56, 0.025, 285.0, 0.014, 34, 48.0),
        "O2O同城即时达":         (15500, 230.0, 0.53, 0.014, 292.0, 0.008, 28, 29.0),
    },
    "CAT-03": {
        "SH-S01上海静安旗舰店": (8500,  112.0, 0.34, 0.012, 134.0, -0.020, 28, 12.0),
        "CD-S01成都春熙旗舰店": (7800,  108.0, 0.33, 0.012, 130.0, -0.022, 30, 11.0),
        "微信小程序私域":        (32000, 105.0, 0.32, 0.015, 126.0, -0.024, 24, 28.0),
        "O2O同城即时达":         (46000, 110.0, 0.29, 0.010, 131.0, -0.021, 18, 35.0),
    },
    "CAT-04": {
        "SH-S01上海静安旗舰店": (2450, 1480.0, 0.48, 0.032, 1680.0, 0.005, 48, 42.0),
        "CD-S01成都春熙旗舰店": (1850, 1450.0, 0.47, 0.035, 1640.0, 0.004, 52, 34.0),
        "微信小程序私域":        (1650, 1420.0, 0.46, 0.042, 1610.0, 0.005, 44, 28.0),
        "O2O同城即时达":         (320,  1460.0, 0.41, 0.055, 1600.0, -0.005, 65, 12.0),
    },
    "CAT-05": {
        "SH-S01上海静安旗舰店": (680, 1880.0, 0.36, 0.045, 1960.0, -0.008, 92, 48.0),
        "CD-S01成都春熙旗舰店": (520, 1840.0, 0.35, 0.048, 1920.0, -0.010, 98, 38.0),
        "微信小程序私域":        (410, 1790.0, 0.34, 0.056, 1860.0, -0.012, 86, 29.0),
        "O2O同城即时达":         (40,  1820.0, 0.29, 0.080, 1880.0, -0.015, 120, 6.0),
    },
    "CAT-06": {
        "SH-S01上海静安旗舰店": (4600, 485.0, 0.48, 0.026, 610.0, 0.012, 40, 26.0),
        "CD-S01成都春熙旗舰店": (3800, 475.0, 0.47, 0.028, 595.0, 0.010, 43, 22.0),
        "微信小程序私域":        (6900, 465.0, 0.46, 0.032, 585.0, 0.014, 35, 34.0),
        "O2O同城即时达":         (3400, 480.0, 0.43, 0.020, 590.0, 0.008, 30, 18.0),
    },
    "CAT-07": {
        "SH-S01上海静安旗舰店": (7200,  118.0, 0.44, 0.016, 134.0, -0.004, 38, 9.5),
        "CD-S01成都春熙旗舰店": (6100,  115.0, 0.43, 0.018, 130.0, -0.005, 40, 8.0),
        "微信小程序私域":        (8400,  112.0, 0.42, 0.022, 128.0, -0.003, 34, 10.5),
        "O2O同城即时达":         (9600,  116.0, 0.40, 0.014, 131.0, -0.006, 26, 11.0),
    },
    "CAT-08": {
        "SH-S01上海静安旗舰店": (8400,  365.0, 0.56, 0.021, 502.0, 0.022, 34, 34.0),
        "CD-S01成都春熙旗舰店": (6800,  355.0, 0.55, 0.023, 486.0, 0.020, 36, 28.0),
        "微信小程序私域":        (11200, 350.0, 0.54, 0.026, 478.0, 0.024, 28, 39.0),
        "O2O同城即时达":         (5400,  360.0, 0.51, 0.018, 482.0, 0.015, 25, 21.0),
    },
    "CAT-09": {
        "SH-S01上海静安旗舰店": (7900, 298.0, 0.54, 0.020, 415.0, 0.020, 36, 27.0),
        "CD-S01成都春熙旗舰店": (6400, 288.0, 0.53, 0.022, 400.0, 0.018, 38, 22.0),
        "微信小程序私域":        (9200, 285.0, 0.52, 0.024, 396.0, 0.022, 31, 29.0),
        "O2O同城即时达":         (5800, 292.0, 0.49, 0.016, 398.0, 0.014, 27, 19.0),
    },
    "CAT-10": {
        "SH-S01上海静安旗舰店": (3100, 310.0, 0.51, 0.028, 352.0, -0.006, 48, 16.0),
        "CD-S01成都春熙旗舰店": (2400, 302.0, 0.50, 0.030, 342.0, -0.008, 52, 13.0),
        "微信小程序私域":        (3800, 295.0, 0.49, 0.034, 336.0, -0.005, 42, 18.0),
        "O2O同城即时达":         (6200, 308.0, 0.47, 0.022, 345.0, -0.010, 28, 22.0),
    },
}

STORE_INFRA = [
    ("SH-S01", "上海静安旗舰店", "直营旗舰店", 480, 12, "3.0km极速圈+全城当日达", 5.0, 0.06, "具备母婴洗护体验区/推车试推道/礼盒包装吧台"),
    ("CD-S01", "成都春熙旗舰店", "直营旗舰店", 420, 10, "3.0km极速圈+全城当日达", 5.0, 0.06, "西南形象店，具备亲子早教区与辅食演示台"),
    ("WH-HD01", "华东同城前置仓群(含沪宁杭)", "O2O前置微仓", 650, 8, "30-60分钟两轮骑手即时达", 5.0, 0.06, "标品耗材+中小件常备，禁放10kg以上大件耐用品"),
    ("WH-XN01", "西南同城前置仓群(成渝核心)", "O2O前置微仓", 480, 6, "30-60分钟两轮骑手即时达", 5.0, 0.06, "支持高温湿敏洗护温控位，严格执行FIFO效期预警"),
]


# ============ 2. 评分与预算规则函数（与Excel公式100%对齐） ============
def score_scale(m26):
    if m26 >= 120000: return 5.0
    if m26 >= 80000:  return 4.2
    if m26 >= 50000:  return 3.5
    if m26 >= 25000:  return 2.6
    return 1.8


def score_cagr(cagr):
    if cagr >= 0.22: return 5.0
    if cagr >= 0.15: return 4.2
    if cagr >= 0.10: return 3.4
    if cagr >= 0.05: return 2.5
    return 1.5


def score_margin(m):
    if m >= 0.55: return 5.0
    if m >= 0.48: return 4.2
    if m >= 0.40: return 3.3
    if m >= 0.32: return 2.4
    return 1.5


def score_comp_momentum(cr3, sg):
    w = D("4.8") if cr3 < 0.35 else (D("3.8") if cr3 < 0.50 else (D("2.8") if cr3 < 0.65 else D("1.8")))
    s = D("5.0") if sg >= 0.30 else (D("4.2") if sg >= 0.20 else (D("3.3") if sg >= 0.12 else D("2.2")))
    return f2(D("0.5") * w + D("0.5") * s)


def score_channel_perf(gmv, margin):
    g = D("4.8") if gmv >= 1200 else (D("4.0") if gmv >= 700 else (D("3.2") if gmv >= 350 else (D("2.4") if gmv >= 150 else D("1.6"))))
    m = D("4.8") if margin >= 0.52 else (D("4.0") if margin >= 0.45 else (D("3.2") if margin >= 0.38 else D("2.2")))
    return f2(D("0.5") * g + D("0.5") * m)


def score_supply(maturity, fill):
    fr = D("4.8") if fill >= 0.92 else (D("4.0") if fill >= 0.85 else (D("3.0") if fill >= 0.75 else D("2.0")))
    return f2(D("0.5") * D(maturity) + D("0.5") * fr)


def score_exp_gift(ba, bom, uplift):
    up = D("4.8") if uplift >= 0.35 else (D("4.0") if uplift >= 0.22 else (D("3.0") if uplift >= 0.10 else D("2.0")))
    return f2(D("0.4") * D(ba) + D("0.3") * D(bom) + D("0.3") * up)


def score_fulfill(o2o_rate, comp):
    r = D("4.8") if o2o_rate >= 0.92 else (D("4.0") if o2o_rate >= 0.82 else (D("3.0") if o2o_rate >= 0.65 else (D("2.0") if o2o_rate >= 0.40 else D("1.2"))))
    return f2(D("0.6") * r + D("0.4") * D(comp))


def classify_tier(mkt, cap, opp):
    if mkt >= 4.10 and cap >= 4.00:
        return "S级-核心进攻"
    if (mkt >= 3.80 and cap >= 3.45) or (mkt >= 3.60 and cap >= 3.90):
        return "A级-重点拓展"
    if mkt >= 3.50 or (opp >= 3.45 and cap >= 3.30):
        return "B级-聚焦试点"
    if opp >= 3.00:
        return "C级-运营提效"
    return "D级-防守收缩"


TIER_RANK = {"S级-核心进攻": 1, "A级-重点拓展": 2, "B级-聚焦试点": 3, "C级-运营提效": 4, "D级-防守收缩": 5}
TIER_COEFF = {"S级-核心进攻": 2.60, "A级-重点拓展": 1.65, "B级-聚焦试点": 0.95, "C级-运营提效": 0.45, "D级-防守收缩": 0.15}
TIER_BASE_ROI = {"S级-核心进攻": 4.60, "A级-重点拓展": 3.80, "B级-聚焦试点": 3.10, "C级-运营提效": 2.40, "D级-防守收缩": 1.20}


# ============ 3. 自下而上生成渠道明细并聚合品类指标 ============
CH_RECORDS = []
CAT_AGG = {}
rec_no = 0

for c in CATEGORIES:
    cid, cname, scene, skus, m25, cagr, ind_m, cr3, sg, sup_m, fill_r, ba_s, bom_s, o2o_r, comp_s, sl_m, exp_loss, wt_kg, vol_m3, comp_txt, drv_txt, cstr_txt, strat_txt = c
    cat_rows = []
    for ch in CHANNELS:
        rec_no += 1
        qty, price, mg, ret_r, g_price, g_mdelta, td, inv = CH_RAW[cid][ch]
        gmv_wan = f2(D(qty) * D(price) / D("10000"))
        gp_wan = f2(D(gmv_wan) * D(mg))
        gift_gmv_wan = f2(D(qty) * D(g_price) / D("10000"))
        ret_gmv_wan = f2(D(gmv_wan) * D(ret_r))
        gp_delta_num = f4(D(gmv_wan) * D(g_mdelta))
        td_num = f2(D(gmv_wan) * D(td))
        row = {
            "rec_id": f"CH-{rec_no:02d}",
            "cat_id": cid, "cat_name": cname, "channel": ch,
            "qty": qty, "price": price, "gmv_wan": gmv_wan, "margin": mg,
            "gp_wan": gp_wan, "ret_rate": ret_r, "gift_price": g_price,
            "gift_mdelta": g_mdelta, "turnover_days": td, "inv_wan": inv,
            "gift_gmv_wan": gift_gmv_wan, "ret_gmv_wan": ret_gmv_wan,
            "gp_delta_num": gp_delta_num, "td_num": td_num,
        }
        CH_RECORDS.append(row)
        cat_rows.append(row)

    tot_qty = sum(r["qty"] for r in cat_rows)
    tot_gmv = sum2(r["gmv_wan"] for r in cat_rows)
    tot_gp = sum2(r["gp_wan"] for r in cat_rows)
    tot_gift_gmv = sum2(r["gift_gmv_wan"] for r in cat_rows)
    tot_ret_gmv = sum2(r["ret_gmv_wan"] for r in cat_rows)
    tot_gp_delta = float(sum((D(r["gp_delta_num"]) for r in cat_rows), Decimal("0")).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP))
    tot_td_num = sum2(r["td_num"] for r in cat_rows)
    tot_inv = sum2(r["inv_wan"] for r in cat_rows)

    w_margin = f4(D(tot_gp) / D(tot_gmv))
    w_price = f2(D(tot_gmv) * D("10000") / D(tot_qty))
    w_gift_price = f2(D(tot_gift_gmv) * D("10000") / D(tot_qty))
    gift_uplift = f4((D(tot_gift_gmv) - D(tot_gmv)) / D(tot_gmv))
    gift_mdelta_w = f4(D(tot_gp_delta) / D(tot_gmv))
    w_ret = f4(D(tot_ret_gmv) / D(tot_gmv))
    w_td = f1(D(tot_td_num) / D(tot_gmv))

    store_gmv = sum2(r["gmv_wan"] for r in cat_rows if r["channel"].startswith("SH-") or r["channel"].startswith("CD-"))
    priv_gmv = sum2(r["gmv_wan"] for r in cat_rows if r["channel"] == "微信小程序私域")
    o2o_gmv = sum2(r["gmv_wan"] for r in cat_rows if r["channel"] == "O2O同城即时达")
    online_local_share = f4((D(priv_gmv) + D(o2o_gmv)) / D(tot_gmv))

    # 市场吸引力分
    m26 = f2(D(m25) * (D("1") + D(cagr)))
    s_scale = score_scale(m26)
    s_cagr = score_cagr(cagr)
    s_margin = score_margin(ind_m)
    s_cm = score_comp_momentum(cr3, sg)
    mkt_score = f2(D("0.25") * D(s_scale) + D("0.30") * D(s_cagr) + D("0.25") * D(s_margin) + D("0.20") * D(s_cm))

    # 基础能力分
    s_ch = score_channel_perf(tot_gmv, w_margin)
    s_sup = score_supply(sup_m, fill_r)
    s_eg = score_exp_gift(ba_s, bom_s, gift_uplift)
    s_fc = score_fulfill(o2o_r, comp_s)
    cap_base = f2(D("0.25") * D(s_ch) + D("0.25") * D(s_sup) + D("0.25") * D(s_eg) + D("0.25") * D(s_fc))

    # 三大约束
    exp_pen = 0.40 if (sl_m <= 24 and exp_loss >= 0.035) else (0.20 if (sl_m <= 24 and exp_loss >= 0.020) else 0.00)
    o2o_over = (wt_kg > 5.0) or (vol_m3 > 0.06)
    o2o_pen = 0.35 if o2o_over else (0.15 if o2o_r < 0.80 else 0.00)
    o2o_gate = "禁止标准O2O骑手(限自提/四轮专车)" if o2o_over else ("前置仓补货待补齐" if o2o_r < 0.80 else "绿灯通畅(支持30-60分即时达)")

    pseudo_gift = gift_mdelta_w < -0.015
    if pseudo_gift:
        gift_bonus = 0.00
        gift_gate = "伪礼盒毛利稀释警示(禁降价绑赠)"
    elif gift_uplift >= 0.30 and gift_mdelta_w >= 0.0 and bom_s >= 4.0:
        gift_bonus = 0.25
        gift_gate = "优质礼盒化解锁(+0.25)"
    elif gift_uplift >= 0.20 and gift_mdelta_w >= -0.015:
        gift_bonus = 0.10
        gift_gate = "常规礼盒化达标(+0.10)"
    else:
        gift_bonus = 0.00
        gift_gate = "非礼盒主导"

    cap_final = f2(min(D("5.00"), max(D("1.00"), D(cap_base) - D(exp_pen) - D(o2o_pen) + D(gift_bonus))))
    opp_base = f2(D("0.55") * D(mkt_score) + D("0.45") * D(cap_base))
    opp_idx = f2(D("0.55") * D(mkt_score) + D("0.45") * D(cap_final))

    tier_pre = classify_tier(mkt_score, cap_base, opp_base)
    tier_final = classify_tier(mkt_score, cap_final, opp_idx)
    if tier_pre == tier_final:
        shift_flag = "无变动"
    elif TIER_RANK[tier_final] > TIER_RANK[tier_pre]:
        shift_flag = f"约束降档({tier_pre}→{tier_final})"
    else:
        shift_flag = f"约束调升({tier_pre}→{tier_final})"

    tier_rank = TIER_RANK[tier_final]
    sort_key = float(Decimal(str(tier_rank * 100)) - Decimal(str(opp_idx)) - Decimal(str(tot_gmv)) / Decimal("100000"))

    CAT_AGG[cid] = {
        "cat_id": cid, "cat_name": cname, "scene": scene, "skus": skus,
        "tot_qty": tot_qty, "tot_gmv": tot_gmv, "tot_gp": tot_gp,
        "w_margin": w_margin, "w_price": w_price, "w_gift_price": w_gift_price,
        "gift_uplift": gift_uplift, "gift_mdelta_w": gift_mdelta_w,
        "w_ret": w_ret, "w_td": w_td, "tot_inv": tot_inv,
        "store_gmv": store_gmv, "priv_gmv": priv_gmv, "o2o_gmv": o2o_gmv,
        "online_local_share": online_local_share,
        "m25": m25, "cagr": cagr, "m26": m26, "ind_m": ind_m, "cr3": cr3, "sg": sg,
        "s_scale": s_scale, "s_cagr": s_cagr, "s_margin": s_margin, "s_cm": s_cm, "mkt_score": mkt_score,
        "sup_m": sup_m, "fill_r": fill_r, "ba_s": ba_s, "bom_s": bom_s, "o2o_r": o2o_r, "comp_s": comp_s,
        "s_ch": s_ch, "s_sup": s_sup, "s_eg": s_eg, "s_fc": s_fc, "cap_base": cap_base,
        "sl_m": sl_m, "exp_loss": exp_loss, "wt_kg": wt_kg, "vol_m3": vol_m3,
        "exp_pen": exp_pen, "o2o_pen": o2o_pen, "o2o_over": o2o_over, "o2o_gate": o2o_gate,
        "pseudo_gift": pseudo_gift, "gift_bonus": gift_bonus, "gift_gate": gift_gate,
        "cap_final": cap_final, "opp_base": opp_base, "opp_idx": opp_idx,
        "tier_pre": tier_pre, "tier_final": tier_final, "shift_flag": shift_flag,
        "tier_rank": tier_rank, "sort_key": sort_key,
        "comp_txt": comp_txt, "drv_txt": drv_txt, "cstr_txt": cstr_txt, "strat_txt": strat_txt,
    }

# 确定性排序（R-05）
ORDERED_CATS = sorted(
    CAT_AGG.values(),
    key=lambda x: (x["tier_rank"], -x["opp_idx"], -x["tot_gmv"], x["cat_id"])
)
for rk, item in enumerate(ORDERED_CATS, 1):
    item["rank"] = rk

# ============ 4. 计算预算分配与三池拆解、预期增量及敏感性（R-06 ~ R-08，全 Decimal） ============
for item in ORDERED_CATS:
    t = item["tier_final"]
    coeff = TIER_COEFF[t]
    raw_base = float(d_round(D(coeff) * D(item["opp_idx"]) * (D("1") + D(item["tot_gmv"]) / D("2000")), "0.0001"))
    item["tier_coeff"] = coeff
    item["raw_base"] = raw_base

sum_raw_base = sum(D(x["raw_base"]) for x in ORDERED_CATS)
# 先给 Rank 2..10 按 ROUND(..., 2) 计算，Rank 1 吸收微调尾差使总预算精确等于 1800.00 万
other_budget_sum = Decimal("0.00")
for item in ORDERED_CATS:
    share = float((D(item["raw_base"]) / sum_raw_base).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP))
    item["budget_share_raw"] = share
    if item["rank"] > 1:
        b = d_round(BUDGET_POOL_WAN * D(item["raw_base"]) / sum_raw_base, "0.01")
        item["budget_wan"] = float(b)
        other_budget_sum += b

ORDERED_CATS[0]["budget_wan"] = float((BUDGET_POOL_WAN - other_budget_sum).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
for item in ORDERED_CATS:
    item["budget_share"] = float(D(item["budget_wan"]) / BUDGET_POOL_WAN)
    # 三池比例判定（Excel IF逻辑完全对齐）
    if item["o2o_over"]:
        if item["tier_final"] == "D级-防守收缩":
            p_gift, p_priv, p_o2o = 0.10, 0.90, 0.00
        else:
            p_gift, p_priv, p_o2o = 0.35, 0.65, 0.00
    elif item["pseudo_gift"]:
        p_gift, p_priv, p_o2o = 0.05, 0.55, 0.40
    elif item["tier_final"] in ("S级-核心进攻", "A级-重点拓展"):
        p_gift, p_priv, p_o2o = 0.30, 0.40, 0.30
    elif item["tier_final"] == "B级-聚焦试点":
        p_gift, p_priv, p_o2o = 0.35, 0.40, 0.25
    elif item["tier_final"] == "C级-运营提效":
        p_gift, p_priv, p_o2o = 0.15, 0.45, 0.40
    else:
        p_gift, p_priv, p_o2o = 0.10, 0.70, 0.20

    item["p_gift"], item["p_priv"], item["p_o2o"] = p_gift, p_priv, p_o2o
    b_gift = f2(D(item["budget_wan"]) * D(p_gift))
    b_o2o = f2(D(item["budget_wan"]) * D(p_o2o))
    b_priv = f2(D(item["budget_wan"]) - D(b_gift) - D(b_o2o))
    item["b_gift"], item["b_priv"], item["b_o2o"] = b_gift, b_priv, b_o2o

    # 杠杆ROI与增量测算（R-07，严格匹配 Excel ROUND 表达式）
    base_roi = TIER_BASE_ROI[item["tier_final"]]
    adj_roi = f2(D(base_roi) + (D("0.30") if item["gift_bonus"] == 0.25 else D("0")) - (D("0.40") if item["exp_pen"] >= 0.40 else D("0")))
    inc_gmv = f2(D(item["budget_wan"]) * D(adj_roi))
    tgt_gmv = f2(D(item["tot_gmv"]) + D(inc_gmv))
    eff_margin_dec = D(item["w_margin"]) + (max(Decimal("0"), D(item["gift_mdelta_w"]) * D("0.5")) if item["gift_bonus"] > 0 else Decimal("0"))
    eff_margin = f4(eff_margin_dec)
    inc_gp = f2(D(inc_gmv) * eff_margin_dec)
    gp_roi = f2(D(inc_gp) / D(item["budget_wan"]))

    item["base_roi"] = base_roi
    item["adj_roi"] = adj_roi
    item["inc_gmv"] = inc_gmv
    item["tgt_gmv"] = tgt_gmv
    item["eff_margin"] = eff_margin
    item["inc_gp"] = inc_gp
    item["gp_roi"] = gp_roi

    # 敏感性双情景（R-08，严格匹配 Excel ROUND 表达式）
    stress_roi = f2(D(adj_roi) * D("0.85"))
    stress_inc_gmv = f2(D(item["budget_wan"]) * D(stress_roi))
    stress_margin_dec = eff_margin_dec - (D("0.015") if item["sl_m"] <= 24 else D("0"))
    stress_inc_gp = f2(D(stress_inc_gmv) * stress_margin_dec)
    stress_gp_roi = f2(D(stress_inc_gp) / D(item["budget_wan"]))
    stress_alert = "跌破1.20止损线" if stress_gp_roi < 1.20 else "安全达标"

    upside_roi = f2(D(adj_roi) + (D("0.50") if item["gift_bonus"] > 0 else D("0.15")))
    upside_inc_gmv = f2(D(item["budget_wan"]) * D(upside_roi))
    upside_margin_dec = D(item["w_margin"]) + (max(Decimal("0"), D(item["gift_mdelta_w"]) * D("0.8")) if item["gift_bonus"] > 0 else Decimal("0"))
    upside_inc_gp = f2(D(upside_inc_gmv) * upside_margin_dec)
    upside_gp_roi = f2(D(upside_inc_gp) / D(item["budget_wan"]))

    item["stress_roi"] = stress_roi
    item["stress_inc_gmv"] = stress_inc_gmv
    item["stress_inc_gp"] = stress_inc_gp
    item["stress_gp_roi"] = stress_gp_roi
    item["stress_alert"] = stress_alert
    item["upside_roi"] = upside_roi
    item["upside_inc_gmv"] = upside_inc_gmv
    item["upside_inc_gp"] = upside_inc_gp
    item["upside_gp_roi"] = upside_gp_roi


# ============ 5. 通用写表辅助函数 ============
def put_table(ws, start_row, headers, rows, widths=None, fmts=None, formula_cache=None):
    """写带样式表格，formula_cache 若传入 dict 则记录单元格缓存值"""
    ncol = len(headers)
    for c_idx, h in enumerate(headers, 1):
        ws.cell(row=start_row, column=c_idx, value=h)
    style_header(ws, start_row, ncol)
    for r_off, row_vals in enumerate(rows, 1):
        r_idx = start_row + r_off
        for c_idx, val in enumerate(row_vals, 1):
            # 支持 (formula_str, cached_val) 元组！
            if isinstance(val, tuple) and len(val) == 2 and isinstance(val[0], str) and val[0].startswith("="):
                f_str, c_val = val
                cell = ws.cell(row=r_idx, column=c_idx, value=f_str)
                if formula_cache is not None:
                    coord = f"{get_column_letter(c_idx)}{r_idx}"
                    formula_cache[ws.title][coord] = c_val
            else:
                cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.alignment = WRAP
            cell.border = THIN_BORDER
            if fmts and c_idx in fmts:
                cell.number_format = fmts[c_idx]
    if widths:
        autowidth(ws, widths)
    return start_row + len(rows)


def apply_cached_values_to_xlsx(xlsx_path, cache_by_sheet):
    """在保留原生Excel公式 <f> 的同时写入精确缓存值 <v>，确保 openpyxl(data_only=False) 与 data_only=True 均完美可读"""
    NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", NS)

    with open(xlsx_path, "rb") as f:
        raw_bytes = f.read()

    zin = zipfile.ZipFile(io.BytesIO(raw_bytes), "r")
    # 解析 workbook.xml 与 rels 以精确映射 Sheet名称 -> xl/worksheets/sheet*.xml
    wb_root = ET.fromstring(zin.read("xl/workbook.xml"))
    rels_root = ET.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
    rid_to_target = {}
    for rel in rels_root:
        tgt = rel.attrib["Target"].lstrip("/")
        if not tgt.startswith("xl/"):
            tgt = "xl/" + tgt
        rid_to_target[rel.attrib["Id"]] = tgt

    target_to_sheet = {}
    for sh in wb_root.findall(f".//{{{NS}}}sheet"):
        name = sh.attrib["name"]
        rid = sh.attrib[f"{{{REL_NS}}}id"]
        target_to_sheet[rid_to_target[rid]] = name

    out_buf = io.BytesIO()
    with zipfile.ZipFile(out_buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            sh_name = target_to_sheet.get(item.filename)
            if sh_name and sh_name in cache_by_sheet and cache_by_sheet[sh_name]:
                sh_cache = cache_by_sheet[sh_name]
                root = ET.fromstring(data)
                for c_el in root.findall(f".//{{{NS}}}c"):
                    ref = c_el.attrib.get("r")
                    if ref in sh_cache:
                        val = sh_cache[ref]
                        v_el = c_el.find(f"{{{NS}}}v")
                        if v_el is None:
                            v_el = ET.SubElement(c_el, f"{{{NS}}}v")
                        if isinstance(val, bool):
                            c_el.attrib["t"] = "b"
                            v_el.text = "1" if val else "0"
                        elif isinstance(val, (int, float)):
                            c_el.attrib.pop("t", None)
                            v_el.text = str(val)
                        else:
                            c_el.attrib["t"] = "str"
                            v_el.text = str(val)
                data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            zout.writestr(item, data)
    zin.close()

    with open(xlsx_path, "wb") as f:
        f.write(out_buf.getvalue())


# ============ 6. 写 5 份输入附件 ============
# --- 附件01：国内各渠道历史销售与毛利明细 ---
wb1 = openpyxl.Workbook()
ws1 = wb1.active
ws1.title = "分渠道销售与毛利明细"
write_title(ws1, f"棉朵BloomBaby 2025年国内四场域分品类销售、毛利与礼盒测算明细（基准{ASOF}，CNY）", 14)
put_table(
    ws1, 2,
    ["记录ID", "品类ID", "品类名称", "场域渠道", "2025销量(件)", "现单件均价(元)", "2025成交GMV(万元)",
     "单件毛利率", "2025退货率", "礼盒化预估客单价(元)", "礼盒化毛利率变动", "库存周转天数", "期末库存金额(万元)", "主推代表SKU"],
    [[r["rec_id"], r["cat_id"], r["cat_name"], r["channel"], r["qty"], r["price"], r["gmv_wan"],
      r["margin"], r["ret_rate"], r["gift_price"], r["gift_mdelta"], r["turnover_days"], r["inv_wan"],
      CAT_AGG[r["cat_id"]]["skus"]] for r in CH_RECORDS],
    widths=[9, 9, 28, 22, 13, 14, 16, 12, 12, 18, 16, 13, 16, 26],
    fmts={5: "#,##0", 6: "#,##0.00", 7: "#,##0.00", 8: "0.0%", 9: "0.0%", 10: "#,##0.00", 11: "0.0%", 12: "0", 13: "#,##0.00"}
)
ws1b = wb1.create_sheet("门店与前置仓基线台账")
write_title(ws1b, "2026 国内直营门店与同城前置微仓基线台账", 9)
put_table(
    ws1b, 2,
    ["设施编码", "设施名称", "类型", "营业/仓储面积(㎡)", "配置人数", "同城履约覆盖圈", "骑手单件限重(kg)", "骑手单件限体积(m³)", "功能区与运营备注"],
    STORE_INFRA,
    widths=[11, 28, 15, 18, 10, 24, 16, 18, 46]
)
wb1.save(os.path.join(ATT, "附件01_国内各渠道历史销售与毛利明细.xlsx"))

# --- 附件02：母婴生活场景市场研究与竞品数据 ---
wb2 = openpyxl.Workbook()
ws2 = wb2.active
ws2.title = "市场规模与竞品研究"
write_title(ws2, f"棉朵BloomBaby 国内一二线核心城市场母婴生活场景市场规模与竞品数据（{ASOF}，CNY）", 12)
put_table(
    ws2, 2,
    ["品类ID", "品类名称", "生活场景定位", "代表SKU", "2025核心城市场容量(万元)", "2026预测增速",
     "行业平均毛利率", "国内CR3集中度", "O2O/私域搜索势能增速", "核心消费驱动因素", "主要外部风险", "2026拟定主攻策略"],
    [[c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7], c[8], c[20], "红海竞品与平台费率波动", c[22]] for c in CATEGORIES],
    widths=[9, 28, 24, 24, 22, 13, 14, 14, 18, 38, 24, 38],
    fmts={5: "#,##0.00", 6: "0.0%", 7: "0.0%", 8: "0.0%", 9: "0.0%"}
)
wb2.save(os.path.join(ATT, "附件02_母婴生活场景市场研究与竞品数据.xlsx"))

# --- 附件03：供应链效期与同城仓配履约约束表 ---
wb3 = openpyxl.Workbook()
ws3 = wb3.active
ws3.title = "供应链效期与履约约束"
write_title(ws3, f"2026 国内供应链、效期管理、O2O同城骑手物理约束与礼盒BOM就绪度（{ASOF}）", 14)
put_table(
    ws3, 2,
    ["品类ID", "品类名称", "国产供应链成熟度(1-5)", "双店现货齐码率", "BA门店体验专业度(1-5)", "礼盒BOM就绪度(1-5)",
     "O2O30-60分可履约率", "合规资质分(1-5)", "保质期/有效期(月,999=长期)", "2025近效期损耗率",
     "单件重量(kg)", "单件体积(m³)", "资质备案现状", "核心运营约束说明"],
    [[c[0], c[1], c[9], c[10], c[11], c[12], c[13], c[14], c[15], c[16], c[17], c[18], c[19], c[21]] for c in CATEGORIES],
    widths=[9, 28, 18, 14, 18, 16, 16, 14, 20, 15, 13, 13, 28, 42],
    fmts={3: "0.0", 4: "0.0%", 5: "0.0", 6: "0.0", 7: "0.0%", 8: "0.0", 9: "0", 10: "0.0%", 11: "0.0", 12: "0.000"}
)
wb3.save(os.path.join(ATT, "附件03_供应链效期与同城仓配履约约束表.xlsx"))

# --- 附件04：2026国内新零售预算池与渠道资源配置参数 ---
wb4 = openpyxl.Workbook()
ws4 = wb4.active
ws4.title = "预算池与分级系数"
write_title(ws4, f"2026 国内新零售增长专项预算池（¥1,800.00 万 CNY）与分级投入参数（{ASOF}）", 7)
put_table(
    ws4, 2,
    ["机会等级", "基础分配权重系数", "基准GMV杠杆(x)", "礼盒研发池占比(默认)", "私域门店池占比(默认)", "O2O前置仓池占比(默认)", "分级投入定位说明"],
    [
        ["S级-核心进攻", 2.60, 4.60, 0.30, 0.40, 0.30, "全渠道重仓主推，优先保障门店爆款陈列+私域主推+O2O备货"],
        ["A级-重点拓展", 1.65, 3.80, 0.30, 0.40, 0.30, "主力规模扩张，针对效期/齐码等单点短板同步配控风险动作"],
        ["B级-聚焦试点", 0.95, 3.10, 0.35, 0.40, 0.25, "受限或待备案品类的结构性场景试点（遇O2O禁行则O2O池强制转私域门店）"],
        ["C级-运营提效", 0.45, 2.40, 0.15, 0.45, 0.40, "现金流与引流基盘提效，严控伪礼盒补贴，提升周转与连带"],
        ["D级-防守收缩", 0.15, 1.20, 0.10, 0.70, 0.20, "仅保留最低样机/清库维护预算（遇O2O禁行则O2O池归0转90%门店维护）"],
    ],
    widths=[16, 16, 16, 18, 18, 18, 48],
    fmts={2: "0.00", 3: "0.00", 4: "0.0%", 5: "0.0%", 6: "0.0%"}
)
ws4b = wb4.create_sheet("约束门禁与敏感性参数")
write_title(ws4b, "预算约束门禁覆盖规则与敏感性情景参数表", 4)
put_table(
    ws4b, 2,
    ["规则编码", "触发条件", "参数调整 / 门禁规则", "业务目的"],
    [
        ["POOL-TOTAL", "2026年度国内专项总池", "¥1,800.00 万元 CNY（尾差由Priority Rank 1吸收调平）", "确保全盘资源严格闭环在集团批复预算框内"],
        ["GATE-O2O", "单件重量>5.0kg 或 单件体积>0.06m³", "O2O前置仓池强制=0%；B级转35%/65%/0%，D级转10%/90%/0%", "防止大件重货进入两轮即时达导致骑手拒单与高额超时赔付"],
        ["GATE-GIFT", "礼盒化毛利率变动 < -1.5%", "礼盒研发池压降至5%（5%/55%/40%），禁批降价绑赠礼盒", "防范耗材类目通过降价凑单礼盒虚增客单却稀释现金毛利"],
        ["ROI-MOD", "礼盒加分=+0.25 / 高效期惩罚=-0.40", "杠杆ROI分别 +0.30x / -0.40x；净毛利贡献按礼盒权重折算", "真实反映高溢价礼盒增利与临期损耗对投入产出的正反影响"],
        ["SENS-STRESS", "悲观承压情景（流量费+15%/短效期损增）", "全品类有效GMV杠杆×0.85；保质期<=24月品类毛利率再降1.5pct；毛利ROI<1.20亮红灯", "识别抗风险弱、承压跌破毛利底线的止损预警品类"],
        ["SENS-UPSIDE", "礼盒跃升乐观情景", "具备礼盒加分(>0)品类杠杆+0.50x且净毛利贡献按0.8计入，其余+0.15x", "量化SH-S01/CD-S01与私域节礼爆发带来的盈利上行弹性"],
    ],
    widths=[14, 34, 46, 44]
)
wb4.save(os.path.join(ATT, "附件04_2026国内新零售预算池与渠道资源配置参数.xlsx"))

# --- 附件05：增长机会评估口径与决策门禁标准 ---
wb5 = openpyxl.Workbook()
ws5 = wb5.active
ws5.title = "R01_R08核心规则"
write_title(ws5, f"国内新零售品类增长机会识别权威规则（R-01 ~ R-08，基准{ASOF}）", 4)
put_table(
    ws5, 2,
    ["规则编号", "规则名称", "权威公式与阈值参数", "审计核验要点"],
    [
        ["R-01", "分析范围与统一口径", "棉朵BloomBaby国内4场域（SH-S01、CD-S01、微信小程序私域、O2O同城即时达）×10品类，统一CNY万元/元，得分2位小数", "40条明细聚合与10品类总GMV完全一致"],
        ["R-02", "市场吸引力评分(5分制)", "0.25×规模分(>=12万万5/8万万4.2/5万万3.5/2.5万万2.6/<2.5万万1.8) + 0.30×增速分(>=22%5/15%4.2/10%3.4/5%2.5/<5%1.5) + 0.25×毛利分(>=55%5/48%4.2/40%3.3/32%2.4/<32%1.5) + 0.20×竞争势能分(0.5×CR3分[<35%4.8/<50%3.8/<65%2.8/>=65%1.8] + 0.5×搜索分[>=30%5/20%4.2/12%3.3/<12%2.2])", "全部由附件02原始指标分档算出"],
        ["R-03", "基础能力匹配度(5分制)", "0.25×渠道实绩分(0.5×GMV分[>=1200万4.8/700万4.0/350万3.2/150万2.4/<150万1.6]+0.5×我司毛利分[>=52%4.8/45%4.0/38%3.2/<38%2.2]) + 0.25×供应链分(0.5×成熟度+0.5×齐码率分[>=92%4.8/85%4/75%3/<75%2]) + 0.25×体验礼盒分(0.4×BA+0.3×BOM+0.3×客单提升分[>=35%4.8/22%4/10%3/<10%2]) + 0.25×履约合规分(0.6×履约率分[>=92%4.8/82%4/65%3/40%2/<40%1.2]+0.4×资质分)", "需先从附件01 40行聚合实绩GMV/毛利/礼盒提升"],
        ["R-04", "三大国内运营约束修正", "1)效期惩罚：保质<=24月且损耗>=3.5%扣0.40；>=2.0%扣0.20；2)同城仓配惩罚：重量>5kg或体积>0.06m³扣0.35并禁标准O2O，否则履约<80%扣0.15；3)礼盒加分：毛利变动<-1.5%为伪礼盒警示(0加分)；否则提升>=30%&毛利变动>=0&BOM>=4加0.25，提升>=20%&变动>=-1.5%加0.10；最终能力=MIN(5,MAX(1,基础-效期-仓配+礼盒))", "核验CAT-02约束降档、CAT-04/05禁O2O、CAT-03伪礼盒"],
        ["R-05", "机会指数与分级排序", "综合机会指数=0.55×市场+0.45×最终能力；分级：S(市>=4.10且能>=4.00)、A(非S且[市>=3.80&能>=3.45 或 市>=3.60&能>=3.90])、B(非SA且[市>=3.50 或 指数>=3.45&能>=3.30])、C(指数>=3.00)、D(<3.00)；排序=等级序→指数降序→实绩GMV降序→ID升序", "确定性排序1~10，无并列歧义"],
        ["R-06", "预算分配与三池门禁", "基数=等级系数(2.6/1.65/0.95/0.45/0.15)×机会指数×(1+2025GMV/2000)；按占比分配¥1,800.00万（Rank 1吸收0.01级尾差调平）；再按附件04三池规则与O2O/伪礼盒门禁拆分三池", "总预算与三池合计严格等于¥1,800.00万；O2O禁行品O2O池=0"],
        ["R-07", "增量GMV与毛利ROI", "修正杠杆=分级基准ROI(4.6/3.8/3.1/2.4/1.2) + 礼盒0.30(若+0.25) - 效期0.40(若-0.40)；增量GMV=预算×修正杠杆；有效毛利率=我司毛利率 + 正向礼盒净贡献；新增毛利=增量GMV×有效毛利率；毛利ROI=新增毛利/预算", "可逐行复算增量GMV、新增毛利与毛利ROI"],
        ["R-08", "敏感性校验与止损门禁", "对比基准/悲观承压(杠杆×0.85,短效期毛利-1.5pct)/礼盒乐观(+0.50x/+0.15x)；悲观毛利ROI<1.20触发止损收缩预警", "完整体现风险防线与动态退出条件"],
    ],
    widths=[11, 22, 68, 36]
)
ws5b = wb5.create_sheet("验收标准AC01_AC08")
write_title(ws5b, "交付物《国内新零售品类增长机会评估与优先级规划表.xlsx》验收标准", 4)
put_table(
    ws5b, 2,
    ["验收编码", "验收维度", "通过标准", "对应交付Sheet"],
    [
        ["AC-01", "多Sheet与Excel公式", "包含6个联动Sheet且关键汇总/评分/预算/敏感性列均使用真实Excel公式（非死数字）", "全部6个Sheet"],
        ["AC-02", "渠道聚合自洽", "40条原始渠道记录自下而上汇总的2025总销量、总GMV、毛利额、加权客单完全一致", "Sheet1 / Sheet2"],
        ["AC-03", "约束修正与降档识别", "准确识别效期扣分、O2O限重扣分及禁行、礼盒加分与伪礼盒警示，及CAT-02约束降档", "Sheet3 / Sheet5"],
        ["AC-04", "分级排序零误差", "S/A/B/C/D五级划分与1~10优先级排序完全遵循R-05规则", "Sheet3 / Sheet4"],
        ["AC-05", "¥1,800万预算闭环", "10品类核定预算合计与三池之和均精确等于¥1,800.00万，O2O禁行品O2O池=0", "Sheet4 / Sheet6"],
        ["AC-06", "增量ROI与敏感性", "基准、悲观承压、礼盒乐观三情景ROI可复算，正确标出悲观跌破1.20红线品类", "Sheet4 / Sheet5"],
        ["AC-07", "国内新零售场景聚焦", "体现SH-S01/CD-S01/私域/O2O场域协同与动作，无海外跨境/外币口径混入", "Sheet1 / Sheet4 / Sheet5"],
        ["AC-08", "全链路一致性", "正文报告、交付工作簿、附件01~05数值100%匹配零冲突", "全交付链"],
    ],
    widths=[11, 22, 56, 24]
)
wb5.save(os.path.join(ATT, "附件05_增长机会评估口径与决策门禁标准.xlsx"))


# ============ 7. 生成交付工作簿（6 Sheets + 真实 Excel 公式 + XML缓存值） ============
wb_del = openpyxl.Workbook()
wb_del.calculation.calcMode = "auto"
wb_del.calculation.fullCalcOnLoad = True
cache = defaultdict(dict)

# 先创建全部 Sheet 名称以便跨表公式准确引用
ws_s1 = wb_del.active
ws_s1.title = "执行摘要与核心指标"
ws_s2 = wb_del.create_sheet("渠道基线汇总与场域特征")
ws_s3 = wb_del.create_sheet("双维评分与约束修正明细")
ws_s4 = wb_del.create_sheet("机会分级排序与资源预算表")
ws_s5 = wb_del.create_sheet("约束专题分析与敏感性测算")
ws_s6 = wb_del.create_sheet("行业与规则映射附录")

# ---------- Sheet 2: 渠道基线汇总与场域特征 ----------
write_title(ws_s2, f"棉朵BloomBaby 2025 国内四场域分品类销售与毛利聚合表（基准{ASOF}，CNY）", 18)
ws_s2.cell(row=2, column=1, value="一、40条分渠道原始流水与辅助核算（引自附件01）").font = SECT_FONT

s2_top_rows = []
for idx, r in enumerate(CH_RECORDS, 4):
    s2_top_rows.append([
        r["rec_id"], r["cat_id"], r["cat_name"], r["channel"], r["qty"], r["price"],
        (f"=ROUND(E{idx}*F{idx}/10000,2)", r["gmv_wan"]),
        r["margin"],
        (f"=ROUND(G{idx}*H{idx},2)", r["gp_wan"]),
        r["ret_rate"], r["gift_price"], r["gift_mdelta"], r["turnover_days"], r["inv_wan"],
        (f"=ROUND(E{idx}*K{idx}/10000,2)", r["gift_gmv_wan"]),
        (f"=ROUND(G{idx}*J{idx},2)", r["ret_gmv_wan"]),
        (f"=ROUND(G{idx}*L{idx},4)", r["gp_delta_num"]),
        (f"=ROUND(G{idx}*M{idx},2)", r["td_num"]),
    ])
# 合计行 (Row 44)
tot_qty_all = sum(r["qty"] for r in CH_RECORDS)
tot_gmv_all = sum2(r["gmv_wan"] for r in CH_RECORDS)
tot_gp_all = sum2(r["gp_wan"] for r in CH_RECORDS)
tot_inv_all = sum2(r["inv_wan"] for r in CH_RECORDS)
tot_gift_gmv_all = sum2(r["gift_gmv_wan"] for r in CH_RECORDS)
tot_ret_gmv_all = sum2(r["ret_gmv_wan"] for r in CH_RECORDS)
tot_gp_delta_all = float(sum((Decimal(str(r["gp_delta_num"])) for r in CH_RECORDS), Decimal("0")).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP))
tot_td_num_all = sum2(r["td_num"] for r in CH_RECORDS)

s2_top_rows.append([
    "合计", "全10品类", "全渠道合计", "4场域汇总",
    ("=SUM(E4:E43)", tot_qty_all),
    ("=ROUND(G44*10000/E44,2)", f2(tot_gmv_all * 10000.0 / tot_qty_all)),
    ("=SUM(G4:G43)", tot_gmv_all),
    ("=ROUND(I44/G44,4)", f4(tot_gp_all / tot_gmv_all)),
    ("=SUM(I4:I43)", tot_gp_all),
    ("=ROUND(P44/G44,4)", f4(tot_ret_gmv_all / tot_gmv_all)),
    ("=ROUND(O44*10000/E44,2)", f2(tot_gift_gmv_all * 10000.0 / tot_qty_all)),
    ("=ROUND(Q44/G44,4)", f4(tot_gp_delta_all / tot_gmv_all)),
    ("=ROUND(R44/G44,1)", f1(tot_td_num_all / tot_gmv_all)),
    ("=SUM(N4:N43)", tot_inv_all),
    ("=SUM(O4:O43)", tot_gift_gmv_all),
    ("=SUM(P4:P43)", tot_ret_gmv_all),
    ("=SUM(Q4:Q43)", tot_gp_delta_all),
    ("=SUM(R4:R43)", tot_td_num_all),
])

r_s2_end = put_table(
    ws_s2, 3,
    ["记录ID", "品类ID", "品类名称", "场域渠道", "2025销量(件)", "现单件均价(元)", "2025成交GMV(万元)",
     "单件毛利率", "2025毛利额(万元)", "2025退货率", "礼盒化客单价(元)", "礼盒毛利率变动", "库存周转天数", "期末库存(万元)",
     "礼盒折算销售额(万元)", "退货折算额(万元)", "礼盒毛利变动加权", "周转天数加权分子"],
    s2_top_rows,
    widths=[9, 9, 28, 22, 13, 13, 16, 11, 15, 11, 15, 14, 12, 14, 18, 15, 16, 16],
    fmts={5: "#,##0", 6: "#,##0.00", 7: "#,##0.00", 8: "0.0%", 9: "#,##0.00", 10: "0.0%", 11: "#,##0.00",
          12: "0.0%", 13: "0.0", 14: "#,##0.00", 15: "#,##0.00", 16: "#,##0.00", 17: "0.0000", 18: "#,##0.00"},
    formula_cache=cache
)
for col_i in range(1, 19):
    ws_s2.cell(row=44, column=col_i).font = BOLD_FONT
    ws_s2.cell(row=44, column=col_i).fill = TOTAL_FILL

# Sheet 2 下半部分: 10品类汇总表 (Header row=46, Data rows=47..56, Total row=57)
ws_s2.cell(row=45, column=1, value="二、10个母婴生活场景细分品类自下而上聚合汇总（SUMIF/SUMIFS动态联动）").font = SECT_FONT
s2_bot_rows = []
for idx_c, c in enumerate(CATEGORIES):
    cid = c[0]
    a = CAT_AGG[cid]
    rr = 47 + idx_c
    s2_bot_rows.append([
        cid, a["cat_name"],
        (f"=SUMIF($B$4:$B$43,A{rr},$E$4:$E$43)", a["tot_qty"]),
        (f"=SUMIF($B$4:$B$43,A{rr},$G$4:$G$43)", a["tot_gmv"]),
        (f"=SUMIF($B$4:$B$43,A{rr},$I$4:$I$43)", a["tot_gp"]),
        (f"=ROUND(E{rr}/D{rr},4)", a["w_margin"]),
        (f"=ROUND(D{rr}*10000/C{rr},2)", a["w_price"]),
        (f"=ROUND(SUMIF($B$4:$B$43,A{rr},$O$4:$O$43)*10000/C{rr},2)", a["w_gift_price"]),
        (f"=ROUND((SUMIF($B$4:$B$43,A{rr},$O$4:$O$43)-D{rr})/D{rr},4)", a["gift_uplift"]),
        (f"=ROUND(SUMIF($B$4:$B$43,A{rr},$Q$4:$Q$43)/D{rr},4)", a["gift_mdelta_w"]),
        (f"=ROUND(SUMIF($B$4:$B$43,A{rr},$P$4:$P$43)/D{rr},4)", a["w_ret"]),
        (f"=ROUND(SUMIF($B$4:$B$43,A{rr},$R$4:$R$43)/D{rr},1)", a["w_td"]),
        (f"=SUMIFS($G$4:$G$43,$B$4:$B$43,A{rr},$D$4:$D$43,\"SH-S01上海静安旗舰店\")+SUMIFS($G$4:$G$43,$B$4:$B$43,A{rr},$D$4:$D$43,\"CD-S01成都春熙旗舰店\")", a["store_gmv"]),
        (f"=SUMIFS($G$4:$G$43,$B$4:$B$43,A{rr},$D$4:$D$43,\"微信小程序私域\")", a["priv_gmv"]),
        (f"=SUMIFS($G$4:$G$43,$B$4:$B$43,A{rr},$D$4:$D$43,\"O2O同城即时达\")", a["o2o_gmv"]),
        (f"=ROUND((N{rr}+O{rr})/D{rr},4)", a["online_local_share"]),
        (f"=SUMIF($B$4:$B$43,A{rr},$N$4:$N$43)", a["tot_inv"]),
    ])
# Row 57 合计
tot_store_gmv = sum2(CAT_AGG[c[0]]["store_gmv"] for c in CATEGORIES)
tot_priv_gmv = sum2(CAT_AGG[c[0]]["priv_gmv"] for c in CATEGORIES)
tot_o2o_gmv = sum2(CAT_AGG[c[0]]["o2o_gmv"] for c in CATEGORIES)
s2_bot_rows.append([
    "合计/均值", "10品类全盘基线",
    ("=SUM(C47:C56)", tot_qty_all),
    ("=SUM(D47:D56)", tot_gmv_all),
    ("=SUM(E47:E56)", tot_gp_all),
    ("=ROUND(E57/D57,4)", f4(tot_gp_all / tot_gmv_all)),
    ("=ROUND(D57*10000/C57,2)", f2(tot_gmv_all * 10000.0 / tot_qty_all)),
    ("=ROUND(SUMIF($B$4:$B$43,\"CAT-*\",$O$4:$O$43)*10000/C57,2)", f2(tot_gift_gmv_all * 10000.0 / tot_qty_all)),
    ("=ROUND((SUMIF($B$4:$B$43,\"CAT-*\",$O$4:$O$43)-D57)/D57,4)", f4((tot_gift_gmv_all - tot_gmv_all) / tot_gmv_all)),
    ("=ROUND(SUMIF($B$4:$B$43,\"CAT-*\",$Q$4:$Q$43)/D57,4)", f4(tot_gp_delta_all / tot_gmv_all)),
    ("=ROUND(SUMIF($B$4:$B$43,\"CAT-*\",$P$4:$P$43)/D57,4)", f4(tot_ret_gmv_all / tot_gmv_all)),
    ("=ROUND(SUMIF($B$4:$B$43,\"CAT-*\",$R$4:$R$43)/D57,1)", f1(tot_td_num_all / tot_gmv_all)),
    ("=SUM(M47:M56)", tot_store_gmv),
    ("=SUM(N47:N56)", tot_priv_gmv),
    ("=SUM(O47:O56)", tot_o2o_gmv),
    ("=ROUND((N57+O57)/D57,4)", f4((tot_priv_gmv + tot_o2o_gmv) / tot_gmv_all)),
    ("=SUM(Q47:Q56)", tot_inv_all),
])
put_table(
    ws_s2, 46,
    ["品类ID", "品类名称", "2025总销量(件)", "2025总GMV(万元)", "2025总毛利额(万元)", "加权毛利率",
     "加权现客单(元)", "礼盒加权客单(元)", "礼盒客单提升率", "礼盒毛利率变动", "加权退货率", "加权周转天数",
     "直营双店GMV(万元)", "私域GMV(万元)", "O2O即时达GMV(万元)", "私域+O2O占比", "期末库存总金额(万元)"],
    s2_bot_rows,
    fmts={3: "#,##0", 4: "#,##0.00", 5: "#,##0.00", 6: "0.0%", 7: "#,##0.00", 8: "#,##0.00", 9: "0.0%",
          10: "0.0%", 11: "0.0%", 12: "0.0", 13: "#,##0.00", 14: "#,##0.00", 15: "#,##0.00", 16: "0.0%", 17: "#,##0.00"},
    formula_cache=cache
)
for col_i in range(1, 18):
    ws_s2.cell(row=57, column=col_i).font = BOLD_FONT
    ws_s2.cell(row=57, column=col_i).fill = TOTAL_FILL

# ---------- Sheet 3: 双维评分与约束修正明细 (Rows 4..13) ----------
write_title(ws_s3, f"2026 国内10品类双维增长机会评分与三大约束修正引擎（R-02~R-05，基准{ASOF}）", 46)
ws_s3.cell(row=2, column=1, value="说明：所有子项评分、三大约束（效期/O2O骑手/礼盒化）、等级切换与优先级排名均通过Excel原生公式由Sheet2与附件02/03实算。").font = NOTE_FONT

# 列映射(1..45 = A..AS):
# A(1)品类ID B(2)品类名称 C(3)生活场景 D(4)2025容量 E(5)2026增速 F(6)2026容量 G(7)行业毛利率 H(8)CR3 I(9)搜索增速
# J(10)规模分 K(11)增速分 L(12)毛利分 M(13)竞争势能分 N(14)市场吸引力得分
# O(15)我司GMV[Sheet2!D] P(16)我司毛利率[Sheet2!F] Q(17)供应链成熟度 R(18)双店齐码率 S(19)BA专业度 T(20)礼盒BOM就绪 U(21)礼盒客单提升[Sheet2!I]
# V(22)O2O可履约率 W(23)资质分 X(24)渠道实绩分 Y(25)供应链分 Z(26)体验礼盒分 AA(27)履约合规分 AB(28)基础能力分
# AC(29)保质期月 AD(30)近效期损耗率 AE(31)单件重kg AF(32)单件体m3 AG(33)礼盒毛利变动[Sheet2!J]
# AH(34)效期惩罚 AI(35)同城仓配惩罚 AJ(36)O2O门禁状态 AK(37)礼盒加分 AL(38)礼盒门禁状态
# AM(39)最终能力匹配度 AN(40)约束前模拟等级 AO(41)最终机会等级 AP(42)约束降档标记 AQ(43)综合机会指数 AR(44)等级序号 AS(45)排序键值 AT(46)最终优先级排名
S3_HEADERS = [
    "品类ID", "品类名称", "生活场景定位", "2025城市容量(万元)", "2026预测增速", "2026预测容量(万元)",
    "行业毛利率", "国内CR3", "搜索势能增速", "规模分", "增速分", "毛利分", "竞争势能分", "市场吸引力得分",
    "2025我司GMV(万元)", "我司加权毛利率", "供应链成熟度", "双店齐码率", "BA专业度", "礼盒BOM就绪度", "礼盒客单提升率",
    "O2O可履约率", "合规资质分", "渠道实绩分", "供应链能力分", "体验礼盒分", "履约合规分", "基础能力匹配分",
    "保质期(月)", "近效期损耗率", "单件重量(kg)", "单件体积(m³)", "礼盒毛利率变动",
    "效期惩罚", "同城仓配惩罚", "O2O骑手门禁状态", "礼盒加分", "礼盒门禁状态",
    "最终能力匹配度", "约束前模拟等级", "最终机会等级", "约束等级变动", "综合机会指数", "等级序号", "排序键值", "最终优先级排名"
]

def tier_excel_expr(m_ref, c_ref, opp_ref):
    return (
        f"IF(AND({m_ref}>=4.1,{c_ref}>=4),\"S级-核心进攻\","
        f"IF(OR(AND({m_ref}>=3.8,{c_ref}>=3.45),AND({m_ref}>=3.6,{c_ref}>=3.9)),\"A级-重点拓展\","
        f"IF(OR({m_ref}>=3.5,AND({opp_ref}>=3.45,{c_ref}>=3.3)),\"B级-聚焦试点\","
        f"IF({opp_ref}>=3,\"C级-运营提效\",\"D级-防守收缩\"))))"
    )

s3_rows = []
for idx_c, c in enumerate(CATEGORIES):
    cid = c[0]
    a = CAT_AGG[cid]
    r = 4 + idx_c
    s2r = 47 + idx_c
    opp_pre_expr = f"ROUND(0.55*N{r}+0.45*AB{r},2)"
    tier_pre_expr = "=" + tier_excel_expr(f"N{r}", f"AB{r}", opp_pre_expr)
    tier_fin_expr = "=" + tier_excel_expr(f"N{r}", f"AM{r}", f"AQ{r}")
    s3_rows.append([
        cid, a["cat_name"], a["scene"], a["m25"], a["cagr"],
        (f"=ROUND(D{r}*(1+E{r}),2)", a["m26"]),
        a["ind_m"], a["cr3"], a["sg"],
        (f"=IF(F{r}>=120000,5,IF(F{r}>=80000,4.2,IF(F{r}>=50000,3.5,IF(F{r}>=25000,2.6,1.8))))", a["s_scale"]),
        (f"=IF(E{r}>=0.22,5,IF(E{r}>=0.15,4.2,IF(E{r}>=0.1,3.4,IF(E{r}>=0.05,2.5,1.5))))", a["s_cagr"]),
        (f"=IF(G{r}>=0.55,5,IF(G{r}>=0.48,4.2,IF(G{r}>=0.4,3.3,IF(G{r}>=0.32,2.4,1.5))))", a["s_margin"]),
        (f"=ROUND(0.5*IF(H{r}<0.35,4.8,IF(H{r}<0.5,3.8,IF(H{r}<0.65,2.8,1.8)))+0.5*IF(I{r}>=0.3,5,IF(I{r}>=0.2,4.2,IF(I{r}>=0.12,3.3,2.2))),2)", a["s_cm"]),
        (f"=ROUND(0.25*J{r}+0.3*K{r}+0.25*L{r}+0.2*M{r},2)", a["mkt_score"]),
        (f"='渠道基线汇总与场域特征'!D{s2r}", a["tot_gmv"]),
        (f"='渠道基线汇总与场域特征'!F{s2r}", a["w_margin"]),
        a["sup_m"], a["fill_r"], a["ba_s"], a["bom_s"],
        (f"='渠道基线汇总与场域特征'!I{s2r}", a["gift_uplift"]),
        a["o2o_r"], a["comp_s"],
        (f"=ROUND(0.5*IF(O{r}>=1200,4.8,IF(O{r}>=700,4,IF(O{r}>=350,3.2,IF(O{r}>=150,2.4,1.6))))+0.5*IF(P{r}>=0.52,4.8,IF(P{r}>=0.45,4,IF(P{r}>=0.38,3.2,2.2))),2)", a["s_ch"]),
        (f"=ROUND(0.5*Q{r}+0.5*IF(R{r}>=0.92,4.8,IF(R{r}>=0.85,4,IF(R{r}>=0.75,3,2))),2)", a["s_sup"]),
        (f"=ROUND(0.4*S{r}+0.3*T{r}+0.3*IF(U{r}>=0.35,4.8,IF(U{r}>=0.22,4,IF(U{r}>=0.1,3,2))),2)", a["s_eg"]),
        (f"=ROUND(0.6*IF(V{r}>=0.92,4.8,IF(V{r}>=0.82,4,IF(V{r}>=0.65,3,IF(V{r}>=0.4,2,1.2))))+0.4*W{r},2)", a["s_fc"]),
        (f"=ROUND(0.25*X{r}+0.25*Y{r}+0.25*Z{r}+0.25*AA{r},2)", a["cap_base"]),
        a["sl_m"], a["exp_loss"], a["wt_kg"], a["vol_m3"],
        (f"='渠道基线汇总与场域特征'!J{s2r}", a["gift_mdelta_w"]),
        (f"=IF(AND(AC{r}<=24,AD{r}>=0.035),0.4,IF(AND(AC{r}<=24,AD{r}>=0.02),0.2,0))", a["exp_pen"]),
        (f"=IF(OR(AE{r}>5,AF{r}>0.06),0.35,IF(V{r}<0.8,0.15,0))", a["o2o_pen"]),
        (f"=IF(OR(AE{r}>5,AF{r}>0.06),\"禁止标准O2O骑手(限自提/四轮专车)\",IF(V{r}<0.8,\"前置仓补货待补齐\",\"绿灯通畅(支持30-60分即时达)\"))", a["o2o_gate"]),
        (f"=IF(AG{r}<-0.015,0,IF(AND(U{r}>=0.3,AG{r}>=0,T{r}>=4),0.25,IF(AND(U{r}>=0.2,AG{r}>=-0.015),0.1,0)))", a["gift_bonus"]),
        (f"=IF(AG{r}<-0.015,\"伪礼盒毛利稀释警示(禁降价绑赠)\",IF(AND(U{r}>=0.3,AG{r}>=0,T{r}>=4),\"优质礼盒化解锁(+0.25)\",IF(AND(U{r}>=0.2,AG{r}>=-0.015),\"常规礼盒化达标(+0.10)\",\"非礼盒主导\")))", a["gift_gate"]),
        (f"=ROUND(MIN(5,MAX(1,AB{r}-AH{r}-AI{r}+AK{r})),2)", a["cap_final"]),
        (tier_pre_expr, a["tier_pre"]),
        (tier_fin_expr, a["tier_final"]),
        (f"=IF(AN{r}=AO{r},\"无变动\",IF(OR(AND(AN{r}=\"S级-核心进攻\",AO{r}<>\"S级-核心进攻\"),AND(AN{r}=\"A级-重点拓展\",OR(AO{r}=\"B级-聚焦试点\",AO{r}=\"C级-运营提效\",AO{r}=\"D级-防守收缩\"))),\"约束降档(\"&AN{r}&\"→\"&AO{r}&\")\",\"约束调升(\"&AN{r}&\"→\"&AO{r}&\")\"))", a["shift_flag"]),
        (f"=ROUND(0.55*N{r}+0.45*AM{r},2)", a["opp_idx"]),
        (f"=IF(AO{r}=\"S级-核心进攻\",1,IF(AO{r}=\"A级-重点拓展\",2,IF(AO{r}=\"B级-聚焦试点\",3,IF(AO{r}=\"C级-运营提效\",4,5))))", a["tier_rank"]),
        (f"=AR{r}*100-AQ{r}-O{r}/100000", round(a["sort_key"], 6)),
        (f"=RANK(AS{r},$AS$4:$AS$13,1)", a["rank"]),
    ])
# Row 14 均值参考行
avg_mkt = f2(sum(a["mkt_score"] for a in ORDERED_CATS) / 10.0)
avg_cap_b = f2(sum(a["cap_base"] for a in ORDERED_CATS) / 10.0)
avg_cap_f = f2(sum(a["cap_final"] for a in ORDERED_CATS) / 10.0)
avg_opp = f2(sum(a["opp_idx"] for a in ORDERED_CATS) / 10.0)
s3_rows.append([
    "均值/汇总", "10品类算术均值", "-", ("=SUM(D4:D13)", sum2(a["m25"] for a in ORDERED_CATS)), ("=AVERAGE(E4:E13)", f4(sum(a["cagr"] for a in ORDERED_CATS)/10.0)),
    ("=SUM(F4:F13)", sum2(a["m26"] for a in ORDERED_CATS)), ("=AVERAGE(G4:G13)", f4(sum(a["ind_m"] for a in ORDERED_CATS)/10.0)),
    ("=AVERAGE(H4:H13)", f4(sum(a["cr3"] for a in ORDERED_CATS)/10.0)), ("=AVERAGE(I4:I13)", f4(sum(a["sg"] for a in ORDERED_CATS)/10.0)),
    ("=AVERAGE(J4:J13)", f2(sum(a["s_scale"] for a in ORDERED_CATS)/10.0)), ("=AVERAGE(K4:K13)", f2(sum(a["s_cagr"] for a in ORDERED_CATS)/10.0)),
    ("=AVERAGE(L4:L13)", f2(sum(a["s_margin"] for a in ORDERED_CATS)/10.0)), ("=AVERAGE(M4:M13)", f2(sum(a["s_cm"] for a in ORDERED_CATS)/10.0)),
    ("=ROUND(AVERAGE(N4:N13),2)", avg_mkt), ("=SUM(O4:O13)", tot_gmv_all), ("=AVERAGE(P4:P13)", f4(sum(a["w_margin"] for a in ORDERED_CATS)/10.0)),
    "-", "-", "-", "-", "-", "-", "-", "-", "-", "-", "-",
    ("=ROUND(AVERAGE(AB4:AB13),2)", avg_cap_b), "-", "-", "-", "-", "-",
    ("=SUM(AH4:AH13)", sum2(a["exp_pen"] for a in ORDERED_CATS)), ("=SUM(AI4:AI13)", sum2(a["o2o_pen"] for a in ORDERED_CATS)),
    "-", ("=SUM(AK4:AK13)", sum2(a["gift_bonus"] for a in ORDERED_CATS)), "-",
    ("=ROUND(AVERAGE(AM4:AM13),2)", avg_cap_f), "-", "-", "-",
    ("=ROUND(AVERAGE(AQ4:AQ13),2)", avg_opp), "-", "-", "-"
])
put_table(
    ws_s3, 3, S3_HEADERS, s3_rows,
    widths=[9, 26, 22, 16, 12, 16, 11, 10, 12, 9, 9, 9, 10, 14, 15, 13, 12, 11, 10, 12, 13, 11, 10, 10, 11, 11, 11, 13, 10, 12, 11, 11, 13, 10, 12, 26, 10, 26, 14, 14, 14, 24, 13, 9, 12, 13],
    fmts={4: "#,##0.0", 5: "0.0%", 6: "#,##0.0", 7: "0.0%", 8: "0.0%", 9: "0.0%",
          10: "0.00", 11: "0.00", 12: "0.00", 13: "0.00", 14: "0.00", 15: "#,##0.00", 16: "0.0%",
          18: "0.0%", 21: "0.0%", 22: "0.0%", 24: "0.00", 25: "0.00", 26: "0.00", 27: "0.00", 28: "0.00",
          30: "0.0%", 31: "0.0", 32: "0.000", 33: "0.0%", 34: "0.00", 35: "0.00", 37: "0.00", 39: "0.00", 43: "0.00"},
    formula_cache=cache
)
for col_i in range(1, len(S3_HEADERS) + 1):
    ws_s3.cell(row=14, column=col_i).font = BOLD_FONT
    ws_s3.cell(row=14, column=col_i).fill = TOTAL_FILL

# ---------- Sheet 4: 机会分级排序与资源预算表 (Rows 4..13 sorted by rank 1..10, Row 14 Total) ----------
# 按优先级排序写入静态身份列(排序/品类ID/品类名称)，其余评分/约束/预算/ROI全靠 INDEX/MATCH 联动 Sheet3 与公式实算！
write_title(ws_s4, f"2026 国内新零售品类增长机会分级排序与 ¥1,800.00 万资源预算分配表（R-05~R-07，CNY万元）", 24)
ws_s4.cell(row=2, column=1, value="注：本表严格按R-05优先级排序（Rank 1..10），数据全部由Excel公式联动Sheet3并归一化闭环至¥1,800.00万元，O2O禁行品O2O池=0。").font = NOTE_FONT

# Cols:
# A(1)排名 B(2)品类ID C(3)品类名称 D(4)机会等级 E(5)市场吸引力 F(6)最终能力 G(7)综合机会指数 H(8)2025实绩GMV I(9)我司毛利率
# J(10)O2O门禁状态 K(11)礼盒门禁状态 L(12)等级系数 M(13)原始分配基数 N(14)预算占比 O(15)2026核定预算(万元)
# P(16)礼盒研发池(万元) Q(17)私域门店池(万元) R(18)O2O前置仓池(万元) S(19)修正ROI杠杆 T(20)预期增量GMV(万元) U(21)预期2026总GMV(万元)
# V(22)预期新增毛利(万元) W(23)毛利ROI(x) X(24)主攻策略与约束动作
S4_HEADERS = [
    "优先级排名", "品类ID", "品类名称", "机会等级", "市场吸引力", "最终能力度", "综合机会指数",
    "2025实绩GMV(万元)", "我司毛利率", "O2O骑手门禁", "礼盒门禁", "等级系数", "原始分配基数",
    "核定预算占比", "2026核定总预算(万元)", "礼盒与研发池(万元)", "私域与门店池(万元)", "O2O前置仓池(万元)",
    "修正GMV杠杆(x)", "预期2026增量GMV(万元)", "预期2026总GMV(万元)", "预期新增毛利(万元)", "毛利ROI(x)", "2026分场域策略与约束动作"
]

# 找到各品类在 Sheet3 的行号 (4..13)
s3_row_map = {c[0]: 4 + idx for idx, c in enumerate(CATEGORIES)}
s4_rows = []
for idx_o, item in enumerate(ORDERED_CATS):
    r = 4 + idx_o
    sr = s3_row_map[item["cat_id"]]
    s3_ref = f"'双维评分与约束修正明细'"
    # 预算：Rank 2..10 用 ROUND(1800*M/SUM, 2)，Rank 1 用 1800 - SUM(O5:O13) 确保绝对零尾差
    if idx_o == 0:
        b_expr = "=ROUND(1800-SUM(O5:O13),2)"
    else:
        b_expr = f"=ROUND(1800*M{r}/$M$14,2)"

    s4_rows.append([
        (f"={s3_ref}!AT{sr}", item["rank"]),
        item["cat_id"], item["cat_name"],
        (f"={s3_ref}!AO{sr}", item["tier_final"]),
        (f"={s3_ref}!N{sr}", item["mkt_score"]),
        (f"={s3_ref}!AM{sr}", item["cap_final"]),
        (f"={s3_ref}!AQ{sr}", item["opp_idx"]),
        (f"={s3_ref}!O{sr}", item["tot_gmv"]),
        (f"={s3_ref}!P{sr}", item["w_margin"]),
        (f"={s3_ref}!AJ{sr}", item["o2o_gate"]),
        (f"={s3_ref}!AL{sr}", item["gift_gate"]),
        (f"=IF(D{r}=\"S级-核心进攻\",2.6,IF(D{r}=\"A级-重点拓展\",1.65,IF(D{r}=\"B级-聚焦试点\",0.95,IF(D{r}=\"C级-运营提效\",0.45,0.15))))", item["tier_coeff"]),
        (f"=ROUND(L{r}*G{r}*(1+H{r}/2000),4)", item["raw_base"]),
        (f"=O{r}/$O$14", item["budget_share"]),
        (b_expr, item["budget_wan"]),
        # 三池公式严格遵循 R-06
        (f"=ROUND(O{r}*IF(LEFT(J{r},2)=\"禁止\",IF(D{r}=\"D级-防守收缩\",0.1,0.35),IF(LEFT(K{r},3)=\"伪礼盒\",0.05,IF(OR(D{r}=\"S级-核心进攻\",D{r}=\"A级-重点拓展\"),0.3,IF(D{r}=\"B级-聚焦试点\",0.35,IF(D{r}=\"C级-运营提效\",0.15,0.1))))),2)", item["b_gift"]),
        (f"=ROUND(O{r}-P{r}-R{r},2)", item["b_priv"]),
        (f"=ROUND(O{r}*IF(LEFT(J{r},2)=\"禁止\",0,IF(LEFT(K{r},3)=\"伪礼盒\",0.4,IF(OR(D{r}=\"S级-核心进攻\",D{r}=\"A级-重点拓展\"),0.3,IF(D{r}=\"B级-聚焦试点\",0.25,IF(D{r}=\"C级-运营提效\",0.4,0.2))))),2)", item["b_o2o"]),
        # 杠杆与增量
        (f"=ROUND(IF(D{r}=\"S级-核心进攻\",4.6,IF(D{r}=\"A级-重点拓展\",3.8,IF(D{r}=\"B级-聚焦试点\",3.1,IF(D{r}=\"C级-运营提效\",2.4,1.2))))+IF({s3_ref}!AK{sr}=0.25,0.3,0)-IF({s3_ref}!AH{sr}>=0.4,0.4,0),2)", item["adj_roi"]),
        (f"=ROUND(O{r}*S{r},2)", item["inc_gmv"]),
        (f"=ROUND(H{r}+T{r},2)", item["tgt_gmv"]),
        (f"=ROUND(T{r}*(I{r}+IF({s3_ref}!AK{sr}>0,MAX(0,{s3_ref}!AG{sr}*0.5),0)),2)", item["inc_gp"]),
        (f"=ROUND(V{r}/O{r},2)", item["gp_roi"]),
        item["strat_txt"],
    ])

tot_budget_chk = sum2(x["budget_wan"] for x in ORDERED_CATS)
tot_b_gift = sum2(x["b_gift"] for x in ORDERED_CATS)
tot_b_priv = sum2(x["b_priv"] for x in ORDERED_CATS)
tot_b_o2o = sum2(x["b_o2o"] for x in ORDERED_CATS)
tot_inc_gmv = sum2(x["inc_gmv"] for x in ORDERED_CATS)
tot_tgt_gmv = sum2(x["tgt_gmv"] for x in ORDERED_CATS)
tot_inc_gp = sum2(x["inc_gp"] for x in ORDERED_CATS)
tot_raw_base_f = float(sum_raw_base.quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP))
tot_gmv_roi = f2(tot_inc_gmv / tot_budget_chk)
tot_gp_roi = f2(tot_inc_gp / tot_budget_chk)

s4_rows.append([
    "合计", "全10品类", "2026预算与增量汇总", "-",
    ("=ROUND(AVERAGE(E4:E13),2)", avg_mkt),
    ("=ROUND(AVERAGE(F4:F13),2)", avg_cap_f),
    ("=ROUND(AVERAGE(G4:G13),2)", avg_opp),
    ("=SUM(H4:H13)", tot_gmv_all),
    ("=AVERAGE(I4:I13)", f4(sum(x["w_margin"] for x in ORDERED_CATS)/10.0)),
    "-", "-", "-",
    ("=SUM(M4:M13)", tot_raw_base_f),
    ("=SUM(N4:N13)", 1.0),
    ("=SUM(O4:O13)", tot_budget_chk),
    ("=SUM(P4:P13)", tot_b_gift),
    ("=SUM(Q4:Q13)", tot_b_priv),
    ("=SUM(R4:R13)", tot_b_o2o),
    ("=ROUND(T14/O14,2)", tot_gmv_roi),
    ("=SUM(T4:T13)", tot_inc_gmv),
    ("=SUM(U4:U13)", tot_tgt_gmv),
    ("=SUM(V4:V13)", tot_inc_gp),
    ("=ROUND(V14/O14,2)", tot_gp_roi),
    "100%预算闭环¥1,800.00万，O2O禁行品O2O池=0",
])

put_table(
    ws_s4, 3, S4_HEADERS, s4_rows,
    widths=[10, 9, 28, 14, 11, 11, 12, 15, 11, 26, 26, 10, 12, 12, 16, 16, 16, 16, 13, 18, 18, 16, 11, 40],
    fmts={5: "0.00", 6: "0.00", 7: "0.00", 8: "#,##0.00", 9: "0.0%", 12: "0.00", 13: "0.0000", 14: "0.0%",
          15: "#,##0.00", 16: "#,##0.00", 17: "#,##0.00", 18: "#,##0.00", 19: "0.00", 20: "#,##0.00", 21: "#,##0.00", 22: "#,##0.00", 23: "0.00"},
    formula_cache=cache
)
for col_i in range(1, len(S4_HEADERS) + 1):
    ws_s4.cell(row=14, column=col_i).font = BOLD_FONT
    ws_s4.cell(row=14, column=col_i).fill = TOTAL_FILL

# ---------- Sheet 5: 约束专题分析与敏感性测算 ----------
write_title(ws_s5, f"国内三大约束专题校验与三情景敏感性测算（R-04 & R-08，基准{ASOF}）", 15)
ws_s5.cell(row=2, column=1, value="一、三情景敏感性测算（基准 vs 悲观承压[杠杆×0.85,短效期毛利-1.5pct] vs 礼盒跃升乐观[礼盒加分品+0.50x]）").font = SECT_FONT

s5_sens_rows = []
for idx_o, item in enumerate(ORDERED_CATS):
    r4 = 4 + idx_o
    sr = s3_row_map[item["cat_id"]]
    r5 = 4 + idx_o
    s4r = f"'机会分级排序与资源预算表'"
    s3r = f"'双维评分与约束修正明细'"
    s5_sens_rows.append([
        item["rank"], item["cat_id"], item["cat_name"],
        (f"={s4r}!D{r4}", item["tier_final"]),
        (f"={s4r}!O{r4}", item["budget_wan"]),
        (f"={s4r}!T{r4}", item["inc_gmv"]),
        (f"={s4r}!V{r4}", item["inc_gp"]),
        (f"={s4r}!W{r4}", item["gp_roi"]),
        (f"=ROUND({s4r}!O{r4}*ROUND({s4r}!S{r4}*0.85,2),2)", item["stress_inc_gmv"]),
        (f"=ROUND(I{r5}*(({s4r}!I{r4}+IF({s3r}!AK{sr}>0,MAX(0,{s3r}!AG{sr}*0.5),0))-IF({s3r}!AC{sr}<=24,0.015,0)),2)", item["stress_inc_gp"]),
        (f"=ROUND(J{r5}/E{r5},2)", item["stress_gp_roi"]),
        (f"=IF(K{r5}<1.2,\"跌破1.20止损线\",\"安全达标\")", item["stress_alert"]),
        (f"=ROUND({s4r}!O{r4}*ROUND({s4r}!S{r4}+IF({s3r}!AK{sr}>0,0.5,0.15),2),2)", item["upside_inc_gmv"]),
        (f"=ROUND(M{r5}*({s4r}!I{r4}+IF({s3r}!AK{sr}>0,MAX(0,{s3r}!AG{sr}*0.8),0)),2)", item["upside_inc_gp"]),
        (f"=ROUND(N{r5}/E{r5},2)", item["upside_gp_roi"]),
    ])

tot_stress_gmv = sum2(x["stress_inc_gmv"] for x in ORDERED_CATS)
tot_stress_gp = sum2(x["stress_inc_gp"] for x in ORDERED_CATS)
tot_upside_gmv = sum2(x["upside_inc_gmv"] for x in ORDERED_CATS)
tot_upside_gp = sum2(x["upside_inc_gp"] for x in ORDERED_CATS)

s5_sens_rows.append([
    "合计", "全10品类", "敏感性全盘合计", "-",
    ("=SUM(E4:E13)", tot_budget_chk),
    ("=SUM(F4:F13)", tot_inc_gmv),
    ("=SUM(G4:G13)", tot_inc_gp),
    ("=ROUND(G14/E14,2)", tot_gp_roi),
    ("=SUM(I4:I13)", tot_stress_gmv),
    ("=SUM(J4:J13)", tot_stress_gp),
    ("=ROUND(J14/E14,2)", f2(tot_stress_gp / tot_budget_chk)),
    ("=COUNTIF(L4:L13,\"跌破1.20止损线\")&\"项触线\"", f"{sum(1 for x in ORDERED_CATS if x['stress_alert'] != '安全达标')}项触线"),
    ("=SUM(M4:M13)", tot_upside_gmv),
    ("=SUM(N4:N13)", tot_upside_gp),
    ("=ROUND(N14/E14,2)", f2(tot_upside_gp / tot_budget_chk)),
])

put_table(
    ws_s5, 3,
    ["排名", "品类ID", "品类名称", "机会等级", "核定预算(万元)", "基准增量GMV", "基准新增毛利", "基准毛利ROI",
     "悲观增量GMV", "悲观新增毛利", "悲观毛利ROI", "悲观止损判定", "乐观增量GMV", "乐观新增毛利", "乐观毛利ROI"],
    s5_sens_rows,
    widths=[8, 9, 28, 14, 14, 13, 13, 12, 13, 13, 12, 16, 13, 13, 12],
    fmts={5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "0.00", 9: "#,##0.00", 10: "#,##0.00",
          11: "0.00", 13: "#,##0.00", 14: "#,##0.00", 15: "0.00"},
    formula_cache=cache
)
for col_i in range(1, 16):
    ws_s5.cell(row=14, column=col_i).font = BOLD_FONT
    ws_s5.cell(row=14, column=col_i).fill = TOTAL_FILL

# Sheet 5 下半部: 约束专题矩阵 (Row 16+)
ws_s5.cell(row=16, column=1, value="二、三大国内核心约束逐品类风控核查与止损门禁表（引自Sheet3/Sheet4）").font = SECT_FONT
s5_cstr_rows = []
for idx_o, item in enumerate(ORDERED_CATS):
    sr = s3_row_map[item["cat_id"]]
    r4 = 4 + idx_o
    s3r = f"'双维评分与约束修正明细'"
    s4r = f"'机会分级排序与资源预算表'"
    s5_cstr_rows.append([
        item["cat_id"], item["cat_name"],
        (f"={s3r}!AC{sr}", item["sl_m"]),
        (f"={s3r}!AD{sr}", item["exp_loss"]),
        (f"={s3r}!AH{sr}", item["exp_pen"]),
        (f"={s3r}!AE{sr}", item["wt_kg"]),
        (f"={s3r}!AF{sr}", item["vol_m3"]),
        (f"={s3r}!AI{sr}", item["o2o_pen"]),
        (f"={s3r}!AJ{sr}", item["o2o_gate"]),
        (f"={s4r}!R{r4}", item["b_o2o"]),
        (f"={s3r}!AK{sr}", item["gift_bonus"]),
        (f"={s3r}!AL{sr}", item["gift_gate"]),
        (f"={s3r}!AP{sr}", item["shift_flag"]),
        item["cstr_txt"],
    ])
put_table(
    ws_s5, 17,
    ["品类ID", "品类名称", "保质期(月)", "近效期损耗率", "效期惩罚", "单件重(kg)", "单件体(m³)", "仓配惩罚",
     "O2O骑手门禁", "O2O池核定预算(万元)", "礼盒加分", "礼盒门禁状态", "约束分级变动", "管理动作与止损红线"],
    s5_cstr_rows,
    fmts={4: "0.0%", 5: "0.00", 6: "0.0", 7: "0.000", 8: "0.00", 10: "#,##0.00", 11: "0.00"},
    formula_cache=cache
)

# ---------- Sheet 6: 行业与规则映射附录 ----------
write_title(ws_s6, f"R-01~R-08 参数锚点与自动化勾稽校验表（{ASOF}）", 4)
ws_s6.cell(row=2, column=1, value="一、自动勾稽校验哨兵（全部必须为 PASS）").font = SECT_FONT
s4r = "'机会分级排序与资源预算表'"
s2r = "'渠道基线汇总与场域特征'"
s3r = "'双维评分与约束修正明细'"
s5r = "'约束专题分析与敏感性测算'"

chk_rows = [
    ["CHK-01", "总预算精确闭环校验(¥1,800.00万)",
     (f"=IF(ABS({s4r}!O14-1800)<0.001,\"PASS\",\"FAIL\")", "PASS"),
     (f"={s4r}!O14", tot_budget_chk)],
    ["CHK-02", "三池预算合计与总预算闭环校验",
     (f"=IF(ABS(({s4r}!P14+{s4r}!Q14+{s4r}!R14)-1800)<0.001,\"PASS\",\"FAIL\")", "PASS"),
     (f"={s4r}!P14+{s4r}!Q14+{s4r}!R14", f2(tot_b_gift + tot_b_priv + tot_b_o2o))],
    ["CHK-03", "O2O超限重禁行品O2O预算强归零校验",
     (f"=IF(SUMIFS({s4r}!R4:R13,{s4r}!J4:J13,\"禁止*\")=0,\"PASS\",\"FAIL\")", "PASS"),
     (f"=SUMIFS({s4r}!R4:R13,{s4r}!J4:J13,\"禁止*\")", 0.0)],
    ["CHK-04", "40行渠道明细与10品类GMV聚合一致校验",
     (f"=IF(ABS({s2r}!G44-{s2r}!D57)<0.01,\"PASS\",\"FAIL\")", "PASS"),
     (f"={s2r}!D57", tot_gmv_all)],
    ["CHK-05", "伪礼盒品类礼盒研发池占5%校验",
     (f"=IF(ABS(SUMIFS({s4r}!P4:P13,{s4r}!K4:K13,\"伪礼盒*\")-ROUND(SUMIFS({s4r}!O4:O13,{s4r}!K4:K13,\"伪礼盒*\")*0.05,2))<0.01,\"PASS\",\"FAIL\")", "PASS"),
     (f"=SUMIFS({s4r}!P4:P13,{s4r}!K4:K13,\"伪礼盒*\")", sum2(x["b_gift"] for x in ORDERED_CATS if x["pseudo_gift"]))],
    ["CHK-06", "敏感性预算基数勾稽校验",
     (f"=IF(ABS({s5r}!E14-{s4r}!O14)<0.001,\"PASS\",\"FAIL\")", "PASS"),
     (f"={s5r}!E14", tot_budget_chk)],
]
put_table(ws_s6, 3, ["校验编码", "核查项", "状态", "实算核验值"], chk_rows, widths=[12, 38, 12, 20], fmts={4: "#,##0.00"}, formula_cache=cache)

ws_s6.cell(row=11, column=1, value="二、R-01~R-08 分级阈值与规则摘要").font = SECT_FONT
put_table(
    ws_s6, 12,
    ["规则编号", "规则模块", "判定标准与公式定义", "对应模型位置"],
    [
        ["R-01", "国内场域口径", "SH-S01(静安)+CD-S01(春熙)+微信小程序私域+O2O同城即时达，CNY万元", "Sheet1 / Sheet2"],
        ["R-02", "市场吸引力模型", "0.25规模+0.30增速+0.25毛利+0.20竞争势能(CR3与搜索势能各50%)", "Sheet3 J~N列"],
        ["R-03", "基础能力模型", "0.25渠道实绩+0.25供应链齐码+0.25门店体验礼盒+0.25履约合规", "Sheet3 X~AB列"],
        ["R-04", "三大约束修正", "效期(-0.40/-0.20)+O2O超限重(-0.35或-0.15)+礼盒(+0.25/+0.10,伪礼盒0)", "Sheet3 AH~AM列"],
        ["R-05", "机会分级与排序", "S/A/B/C/D五级，按等级→机会指数降序→实绩GMV降序→ID升序", "Sheet3 AN~AT列"],
        ["R-06", "¥1,800万三池分配", "权重基数归一化，Rank1调平，O2O禁行品O2O池=0，伪礼盒礼盒池=5%", "Sheet4 O~R列"],
        ["R-07", "增量与毛利ROI", "基准杠杆+礼盒/效期修正，算出预期增量GMV、新增毛利与毛利ROI", "Sheet4 S~W列"],
        ["R-08", "敏感性止损", "悲观×0.85&短效期毛利-1.5pct(<1.20触警)；乐观礼盒+0.50x", "Sheet5 E~O列"],
    ],
    widths=[12, 22, 62, 22]
)

# ---------- Sheet 1: 执行摘要与核心指标 (全部用动态公式引自 Sheet2/3/4/5) ----------
write_title(ws_s1, f"棉朵BloomBaby 2026 国内新零售品类增长机会识别执行摘要（基准{ASOF}，CNY）", 9)
ws_s1.cell(row=2, column=1, value="一、核心经营与预算总览指标（动态联动Sheet2~5）").font = SECT_FONT

kpi_rows = [
    ["评估范围与场域", "10个母婴生活场景品类 × 4国内场域", "SH-S01上海静安、CD-S01成都春熙、微信小程序私域、O2O同城即时达"],
    ["2025国内实绩总GMV(万元)", (f"={s2r}!D57", tot_gmv_all), "40条原始渠道流水自下而上汇总"],
    ["2025国内实绩总毛利(万元)", (f"={s2r}!E57", tot_gp_all), "加权综合毛利率 = " + f"{f4(tot_gp_all/tot_gmv_all)*100:.2f}%"],
    ["2026专项预算总池(万元)", (f"={s4r}!O14", tot_budget_chk), "100%闭环调平（礼盒池+私域门店池+O2O池）"],
    ["礼盒研发与合规池(万元)", (f"={s4r}!P14", tot_b_gift), "伪礼盒品类（CAT-03）限制仅占5%"],
    ["私域种草与门店BA池(万元)", (f"={s4r}!Q14", tot_b_priv), "含O2O禁行品类（CAT-04/05）转入的门店体验与专送预算"],
    ["O2O前置仓与即时达池(万元)", (f"={s4r}!R14", tot_b_o2o), "O2O禁行品（重量>5kg或体积>0.06m³）严格计0.00万元"],
    ["2026预期增量GMV(万元)", (f"={s4r}!T14", tot_inc_gmv), "基于分级修正杠杆与预算实算"],
    ["2026目标总GMV(万元)", (f"={s4r}!U14", tot_tgt_gmv), "2025实绩 + 2026增量（全盘预期增速 = " + f"{tot_inc_gmv/tot_gmv_all*100:.1f}%）"],
    ["2026预期新增毛利额(万元)", (f"={s4r}!V14", tot_inc_gp), "计入礼盒化正向毛利贡献"],
    ["全盘基准GMV ROI / 毛利ROI", (f"=TEXT({s4r}!S14,\"0.00\")&\"x / \"&TEXT({s4r}!W14,\"0.00\")&\"x\"", f"{tot_gmv_roi:.2f}x / {tot_gp_roi:.2f}x"), "增量GMV÷预算 / 新增毛利÷预算"],
    ["悲观承压预期新增毛利(万元)", (f"={s5r}!J14", tot_stress_gp), "流量费+15%且短效期毛利-1.5pct；触线预警品类见下"],
    ["礼盒跃升乐观新增毛利(万元)", (f"={s5r}!N14", tot_upside_gp), "双店与私域节礼礼盒转化超预期上行弹性"],
]
put_table(ws_s1, 3, ["核心战略指标", "数值 / 规模", "口径与管理说明"], kpi_rows, widths=[28, 34, 58], fmts={2: "#,##0.00"}, formula_cache=cache)

# Sheet 1 Section 2: 五级机会分布汇总 (Row 18 header, Rows 19..23 data, Row 24 total)
ws_s1.cell(row=17, column=1, value="二、机会分级（S/A/B/C/D）结构与资源倾斜汇总（COUNTIF / SUMIF 动态汇总）").font = SECT_FONT
tier_list = ["S级-核心进攻", "A级-重点拓展", "B级-聚焦试点", "C级-运营提效", "D级-防守收缩"]
tier_agg_stats = {}
t_rows = []
for idx_t, tname in enumerate(tier_list):
    rr = 19 + idx_t
    sub = [x for x in ORDERED_CATS if x["tier_final"] == tname]
    cnt = len(sub)
    gmv25_t = sum2(x["tot_gmv"] for x in sub)
    bud_t = sum2(x["budget_wan"] for x in sub)
    b_sh_t = float(D(bud_t) / D(tot_budget_chk))
    inc_t = sum2(x["inc_gmv"] for x in sub)
    gp_t = sum2(x["inc_gp"] for x in sub)
    opp_avg_t = f2(sum((D(x["opp_idx"]) for x in sub), Decimal("0")) / D(cnt))
    tier_agg_stats[tname] = {
        "count": cnt, "cat_ids": [x["cat_id"] for x in sub],
        "gmv_2025": gmv25_t, "budget_wan": bud_t, "budget_share": f4(b_sh_t),
        "inc_gmv": inc_t, "inc_gp": gp_t, "avg_opp": opp_avg_t,
        "gp_roi": f2(D(gp_t) / D(bud_t)),
    }
    t_rows.append([
        tname,
        (f"=COUNTIF({s4r}!$D$4:$D$13,A{rr})", cnt),
        (f"=SUMIF({s4r}!$D$4:$D$13,A{rr},{s4r}!$H$4:$H$13)", gmv25_t),
        (f"=SUMIF({s4r}!$D$4:$D$13,A{rr},{s4r}!$O$4:$O$13)", bud_t),
        (f"=D{rr}/$D$24", b_sh_t),
        (f"=SUMIF({s4r}!$D$4:$D$13,A{rr},{s4r}!$T$4:$T$13)", inc_t),
        (f"=SUMIF({s4r}!$D$4:$D$13,A{rr},{s4r}!$V$4:$V$13)", gp_t),
        (f"=ROUND(G{rr}/D{rr},2)", f2(D(gp_t) / D(bud_t))),
        (f"=ROUND(AVERAGEIF({s4r}!$D$4:$D$13,A{rr},{s4r}!$G$4:$G$13),2)", opp_avg_t),
    ])
t_rows.append([
    "合计",
    ("=SUM(B19:B23)", 10),
    ("=SUM(C19:C23)", tot_gmv_all),
    ("=SUM(D19:D23)", tot_budget_chk),
    ("=SUM(E19:E23)", 1.0),
    ("=SUM(F19:F23)", tot_inc_gmv),
    ("=SUM(G19:G23)", tot_inc_gp),
    ("=ROUND(G24/D24,2)", tot_gp_roi),
    (f"={s4r}!G14", avg_opp),
])
put_table(
    ws_s1, 18,
    ["机会等级", "品类数", "2025实绩GMV(万元)", "核定预算(万元)", "预算占比", "预期增量GMV(万元)", "预期新增毛利(万元)", "毛利ROI(x)", "平均机会指数"],
    t_rows,
    fmts={3: "#,##0.00", 4: "#,##0.00", 5: "0.0%", 6: "#,##0.00", 7: "#,##0.00", 8: "0.00", 9: "0.00"},
    formula_cache=cache
)
for col_i in range(1, 10):
    ws_s1.cell(row=24, column=col_i).font = BOLD_FONT
    ws_s1.cell(row=24, column=col_i).fill = TOTAL_FILL

# Sheet 1 Section 3: 四大国内场域 2025 实绩基线汇总 (Row 27 header, Rows 28..31 data, Row 32 total)
ws_s1.cell(row=26, column=1, value="三、四大国内场域2025基线对比（SUMIF引自Sheet2原始流水）").font = SECT_FONT
ch_stats = {}
ch_rows = []
for idx_ch, ch in enumerate(CHANNELS):
    rr = 28 + idx_ch
    sub = [r for r in CH_RECORDS if r["channel"] == ch]
    q_ch = sum(r["qty"] for r in sub)
    gmv_ch = sum2(r["gmv_wan"] for r in sub)
    gp_ch = sum2(r["gp_wan"] for r in sub)
    sh_ch = float(D(gmv_ch) / D(tot_gmv_all))
    mg_ch = f4(D(gp_ch) / D(gmv_ch))
    aov_ch = f2(D(gmv_ch) * D("10000") / D(q_ch))
    ch_stats[ch] = {"qty": q_ch, "gmv_wan": gmv_ch, "gmv_share": f4(sh_ch), "gp_wan": gp_ch, "margin": mg_ch, "aov": aov_ch}
    ch_rows.append([
        ch,
        (f"=SUMIF({s2r}!$D$4:$D$43,A{rr},{s2r}!$E$4:$E$43)", q_ch),
        (f"=SUMIF({s2r}!$D$4:$D$43,A{rr},{s2r}!$G$4:$G$43)", gmv_ch),
        (f"=C{rr}/$C$32", sh_ch),
        (f"=SUMIF({s2r}!$D$4:$D$43,A{rr},{s2r}!$I$4:$I$43)", gp_ch),
        (f"=ROUND(E{rr}/C{rr},4)", mg_ch),
        (f"=ROUND(C{rr}*10000/B{rr},2)", aov_ch),
    ])
ch_rows.append([
    "四场域合计",
    ("=SUM(B28:B31)", tot_qty_all),
    ("=SUM(C28:C31)", tot_gmv_all),
    ("=SUM(D28:D31)", 1.0),
    ("=SUM(E28:E31)", tot_gp_all),
    ("=ROUND(E32/C32,4)", f4(tot_gp_all / tot_gmv_all)),
    ("=ROUND(C32*10000/B32,2)", f2(tot_gmv_all * 10000.0 / tot_qty_all)),
])
put_table(
    ws_s1, 27,
    ["场域渠道", "2025销量(件)", "2025成交GMV(万元)", "GMV占比", "2025毛利额(万元)", "场域毛利率", "场域综合客单价(元)"],
    ch_rows,
    fmts={2: "#,##0", 3: "#,##0.00", 4: "0.0%", 5: "#,##0.00", 6: "0.0%", 7: "#,##0.00"},
    formula_cache=cache
)
for col_i in range(1, 8):
    ws_s1.cell(row=32, column=col_i).font = BOLD_FONT
    ws_s1.cell(row=32, column=col_i).fill = TOTAL_FILL

for ws_any in wb_del.worksheets:
    wrap_all(ws_any, min_row=2)

del_path = os.path.join(DEL, "国内新零售品类增长机会评估与优先级规划表.xlsx")
wb_del.save(del_path)
apply_cached_values_to_xlsx(del_path, cache)


# ============ 8. 独立回读验证（同时验证公式存在性与缓存值/附件自下而上复算 0 误差） ============
def verify_from_disk():
    w1 = openpyxl.load_workbook(os.path.join(ATT, "附件01_国内各渠道历史销售与毛利明细.xlsx"), data_only=True)
    w2 = openpyxl.load_workbook(os.path.join(ATT, "附件02_母婴生活场景市场研究与竞品数据.xlsx"), data_only=True)
    w3 = openpyxl.load_workbook(os.path.join(ATT, "附件03_供应链效期与同城仓配履约约束表.xlsx"), data_only=True)
    wd_f = openpyxl.load_workbook(del_path, data_only=False)
    wd_v = openpyxl.load_workbook(del_path, data_only=True)

    # 1) 附件行数与金额校验
    r1 = list(w1["分渠道销售与毛利明细"].iter_rows(min_row=3, max_row=42, values_only=True))
    assert len(r1) == 40
    disk_gmv = sum2(x[6] for x in r1)
    assert disk_gmv == tot_gmv_all, f"disk_gmv {disk_gmv} != {tot_gmv_all}"

    r2 = list(w2["市场规模与竞品研究"].iter_rows(min_row=3, max_row=12, values_only=True))
    r3 = list(w3["供应链效期与履约约束"].iter_rows(min_row=3, max_row=12, values_only=True))
    assert len(r2) == 10 and len(r3) == 10

    # 2) 验证交付物中确实含真实 Excel 公式（=SUM / =SUMIF / =IF / =ROUND / =RANK）
    formula_cells = 0
    for sh_name in ["执行摘要与核心指标", "渠道基线汇总与场域特征", "双维评分与约束修正明细", "机会分级排序与资源预算表", "约束专题分析与敏感性测算", "行业与规则映射附录"]:
        ws_f = wd_f[sh_name]
        ws_v = wd_v[sh_name]
        for row_f, row_v in zip(ws_f.iter_rows(values_only=True), ws_v.iter_rows(values_only=True)):
            for cf, cv in zip(row_f, row_v):
                if isinstance(cf, str) and cf.startswith("="):
                    formula_cells += 1
                    assert cv is not None, f"Missing cached value for formula {cf} in {sh_name}"
    assert formula_cells >= 250, f"Too few formula cells: {formula_cells}"

    # 3) 验证总预算精确等于 1800.00，且 O2O 禁行品 O2O池 = 0
    assert wd_v["机会分级排序与资源预算表"]["O14"].value == 1800.0
    assert sum2(wd_v["机会分级排序与资源预算表"][f"{col}14"].value for col in ("P", "Q", "R")) == 1800.0
    for row in wd_v["机会分级排序与资源预算表"].iter_rows(min_row=4, max_row=13, values_only=True):
        if str(row[9]).startswith("禁止"):
            assert row[17] == 0.0, f"O2O forbidden category {row[1]} has non-zero O2O pool {row[17]}"
    return formula_cells


formula_count = verify_from_disk()


# ============ 9. 输出 stats.json ============
stats = {
    "scenario": {
        "brand": "棉朵BloomBaby",
        "asof": ASOF,
        "currency": "CNY",
        "budget_pool_wan": float(BUDGET_POOL_WAN),
        "categories_count": 10,
        "channels": CHANNELS,
        "channel_detail_rows": len(CH_RECORDS),
        "formula_cells_verified": formula_count,
    },
    "baseline_2025": {
        "tot_qty": tot_qty_all,
        "tot_gmv_wan": tot_gmv_all,
        "tot_gp_wan": tot_gp_all,
        "weighted_margin": f4(tot_gp_all / tot_gmv_all),
        "weighted_aov_yuan": f2(tot_gmv_all * 10000.0 / tot_qty_all),
        "tot_inv_wan": tot_inv_all,
        "by_channel": ch_stats,
    },
    "constraints_summary": {
        "expiry_high_pen": [x["cat_id"] for x in ORDERED_CATS if x["exp_pen"] >= 0.40],
        "expiry_mid_pen": [x["cat_id"] for x in ORDERED_CATS if 0 < x["exp_pen"] < 0.40],
        "o2o_forbidden": [x["cat_id"] for x in ORDERED_CATS if x["o2o_over"]],
        "o2o_stock_warn": [x["cat_id"] for x in ORDERED_CATS if (not x["o2o_over"]) and x["o2o_pen"] > 0],
        "giftbox_high_bonus": [x["cat_id"] for x in ORDERED_CATS if x["gift_bonus"] == 0.25],
        "giftbox_mid_bonus": [x["cat_id"] for x in ORDERED_CATS if x["gift_bonus"] == 0.10],
        "pseudo_gift_warn": [x["cat_id"] for x in ORDERED_CATS if x["pseudo_gift"]],
        "downgraded_by_constraints": [
            {"cat_id": x["cat_id"], "cat_name": x["cat_name"], "pre": x["tier_pre"], "post": x["tier_final"], "shift": x["shift_flag"]}
            for x in ORDERED_CATS if x["tier_pre"] != x["tier_final"]
        ],
    },
    "portfolio_2026": {
        "avg_mkt_score": avg_mkt,
        "avg_cap_base": avg_cap_b,
        "avg_cap_final": avg_cap_f,
        "avg_opp_idx": avg_opp,
        "budget_wan": tot_budget_chk,
        "pool_gift_wan": tot_b_gift,
        "pool_priv_store_wan": tot_b_priv,
        "pool_o2o_wan": tot_b_o2o,
        "inc_gmv_wan": tot_inc_gmv,
        "target_gmv_wan": tot_tgt_gmv,
        "gmv_growth_pct": f1(tot_inc_gmv / tot_gmv_all * 100.0),
        "inc_gp_wan": tot_inc_gp,
        "gmv_roi": tot_gmv_roi,
        "gp_roi": tot_gp_roi,
    },
    "sensitivity": {
        "stress_inc_gmv_wan": tot_stress_gmv,
        "stress_inc_gp_wan": tot_stress_gp,
        "stress_gp_roi": f2(tot_stress_gp / tot_budget_chk),
        "stress_breach_cats": [x["cat_id"] for x in ORDERED_CATS if x["stress_alert"] != "安全达标"],
        "upside_inc_gmv_wan": tot_upside_gmv,
        "upside_inc_gp_wan": tot_upside_gp,
        "upside_gp_roi": f2(tot_upside_gp / tot_budget_chk),
    },
    "tier_summary": tier_agg_stats,
    "ranked_categories": ORDERED_CATS,
}

with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("Generated attachments:", sorted(os.listdir(ATT)))
print("Generated deliverables:", sorted(os.listdir(DEL)))
print(f"Verified formula cells: {formula_count}")
print(f"2025 Baseline GMV={tot_gmv_all:.2f}万, GP={tot_gp_all:.2f}万 ({f4(tot_gp_all/tot_gmv_all)*100:.2f}%)")
print(f"2026 Budget={tot_budget_chk:.2f}万 (Gift={tot_b_gift:.2f}, PrivStore={tot_b_priv:.2f}, O2O={tot_b_o2o:.2f})")
print(f"2026 IncGMV={tot_inc_gmv:.2f}万, TargetGMV={tot_tgt_gmv:.2f}万, IncGP={tot_inc_gp:.2f}万, GMV_ROI={tot_gmv_roi:.2f}x, GP_ROI={tot_gp_roi:.2f}x")
print("Constraints shifts:", stats["constraints_summary"]["downgraded_by_constraints"])
print("Stress breach:", stats["sensitivity"]["stress_breach_cats"])
for x in ORDERED_CATS:
    print(f"  #{x['rank']:2d} {x['cat_id']} {x['cat_name']:18s} | Mkt={x['mkt_score']:.2f} Cap={x['cap_base']:.2f}->{x['cap_final']:.2f} Opp={x['opp_idx']:.2f} | {x['tier_pre']}->{x['tier_final']} | Bud={x['budget_wan']:6.2f}w (G={x['b_gift']:.2f}, P={x['b_priv']:.2f}, O={x['b_o2o']:.2f}) | IncGMV={x['inc_gmv']:.2f} GP_ROI={x['gp_roi']:.2f} (Stress={x['stress_gp_roi']:.2f})")
