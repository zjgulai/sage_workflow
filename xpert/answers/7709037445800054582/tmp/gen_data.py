#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037445800054582 商家分层经营工作流 > 诊断商家增长瓶颈（P1，meta_hit=true）
品牌与主体：棉朵BloomBaby（棉朵BloomBaby严选开放平台 / 棉朵BloomBaby商家运营中心）
场景（T1）：新入驻冷启动商家（入驻 30–180 天，24 家母婴生态合作商家）破冰增长瓶颈诊断
  - 时间锚点：基准日 2025-11-10，观察近30天（2025-10-11~2025-11-09），货币 CNY
  - 与同 s3 姊妹题差异化：
    * T1（本题）：冷启期（30–180天）破冰漏斗（动销/CTR/CVR/自然流量/30天首复购）+ 冷启四层(L1/L2/L3/L4) + 效期/假货/刷单红线 + 冷启流量券/达人撮合配额优化
    * T2（7709037456607760191）：腰部成熟存量商家（>12个月）GMV停滞与复购/客单天花板诊断
    * T3（7709037461356285737）：双11大促复盘暨双12筹备重点商家爆发力与履约承压诊断

产出：attachments/ 5 份 xlsx + deliverables/冷启动商家增长瓶颈诊断报告.xlsx + tmp/stats.json
全部数字由原始输入底表程序化复算，严禁硬编码衍生指标。
"""
import json
import os
import sys
from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from xlsx_common import style_header, autowidth, write_title, pct as fmt_pct, wrap_all  # noqa: E402

TID = "7709037445800054582"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF_DATE = date(2025, 11, 10)
ASOF_STR = "2025-11-10"
WINDOW_STR = "2025-10-11~2025-11-09"

# ============ 数值工具 ============
def r2(val):
    return float(Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def r1(val):
    return float(Decimal(str(val)).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))


def r4(val):
    return float(Decimal(str(val)).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP))


def rsum2(xs):
    return float(sum((Decimal(str(x)) for x in xs), Decimal("0")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


# ============ 品类冷启动基准（附件03） ============
# 品类 -> dict(gmv_bench, active_sku_rate, ctr, cvr, organic_share, repeat_30d, aov, refund_cap, expiry_sens, note)
CAT_BENCH = {
    "纸尿裤湿巾": {
        "gmv_bench": 60000.00,
        "active_sku_rate": 0.650,
        "ctr": 0.042,
        "cvr": 0.140,
        "organic_share": 0.380,
        "repeat_30d": 0.240,
        "aov": 118.00,
        "refund_cap": 0.060,
        "expiry_sens": "中",
        "note": "高频日耗品，复购率与动销率要求高，刷单套利监控重点",
    },
    "奶粉辅食": {
        "gmv_bench": 85000.00,
        "active_sku_rate": 0.700,
        "ctr": 0.038,
        "cvr": 0.125,
        "organic_share": 0.400,
        "repeat_30d": 0.280,
        "aov": 245.00,
        "refund_cap": 0.045,
        "expiry_sens": "高（强红线）",
        "note": "入口高敏品类，复购基准最高且效期临期≥3次直接触发红线冻结",
    },
    "喂养洗护": {
        "gmv_bench": 50000.00,
        "active_sku_rate": 0.600,
        "ctr": 0.040,
        "cvr": 0.130,
        "organic_share": 0.350,
        "repeat_30d": 0.180,
        "aov": 105.00,
        "refund_cap": 0.065,
        "expiry_sens": "中",
        "note": "中高频刚需，详情页信任与授权链完整性对加购转化影响大",
    },
    "玩具服饰": {
        "gmv_bench": 45000.00,
        "active_sku_rate": 0.500,
        "ctr": 0.048,
        "cvr": 0.115,
        "organic_share": 0.320,
        "repeat_30d": 0.120,
        "aov": 95.00,
        "refund_cap": 0.090,
        "expiry_sens": "低",
        "note": "长尾SKU较多，主图CTR基准最高，尺码/退货容忍上限相对宽松",
    },
    "出行床品": {
        "gmv_bench": 95000.00,
        "active_sku_rate": 0.550,
        "ctr": 0.032,
        "cvr": 0.095,
        "organic_share": 0.340,
        "repeat_30d": 0.060,
        "aov": 560.00,
        "refund_cap": 0.070,
        "expiry_sens": "低（安全敏感）",
        "note": "高客单重决策耐用品，30天复购天然偏低，主抓商详CVR与质检授权",
    },
}

HIGH_FREQ_CATS = {"纸尿裤湿巾", "奶粉辅食", "喂养洗护"}

# ============ 合规扣分字典（附件01 & 附件05 DIAG-04） ============
DEDUCT_RULES = {
    "一般效期预警投诉（常规品类）": 5,
    "一般效期预警投诉（奶粉辅食高敏）": 8,
    "商品信息与类目错放": 6,
    "延迟履约发货超时": 5,
    "授权链部分待补": 10,
    "疑似假货核实红线": 35,
    "授权链缺失过期红线": 40,
    "冷启刷单冲量异常红线": 35,
}

# ============ 扶持资源池与配额规则（附件04 & 附件05 DIAG-07/08） ============
TOOLS = {
    "冷启搜索加权券": {
        "code": "RES-01",
        "unit_cost": 4000.00,
        "max_slots": 5,
        "max_budget": 20000.00,
        "uplift_rate": 0.35,
        "desc": "站内核心词冷启搜索加权曝光包（有效期30天，按单商固定¥4,000流量券核算）",
    },
    "达人开箱撮合": {
        "code": "RES-02",
        "unit_cost": 3000.00,
        "max_slots": 5,
        "max_budget": 15000.00,
        "uplift_rate": 0.30,
        "desc": "母婴垂直中腰部达人开箱测评与社群种草撮合坑位（含寄样与坑位补贴¥3,000）",
    },
    "爆品主图优化包": {
        "code": "RES-03",
        "unit_cost": 1500.00,
        "max_slots": 5,
        "max_budget": 7500.00,
        "uplift_rate": 0.18,
        "desc": "主图点击测试重构+商详首屏卖点与合规信息体检优化服务（¥1,500/家）",
    },
    "清退淘汰预警": {
        "code": "RES-04",
        "unit_cost": 0.00,
        "max_slots": 99,
        "max_budget": 0.00,
        "uplift_rate": 0.00,
        "desc": "14日滞销/低合规淘汰预警督导，不发放流量或资金扶持",
    },
    "红线冻结整改（禁用扶持）": {
        "code": "RES-99",
        "unit_cost": 0.00,
        "max_slots": 99,
        "max_budget": 0.00,
        "uplift_rate": 0.00,
        "desc": "命中合规红线转入L4冻结观察，100%拦截冷启扶持资格，7日内提交整改材料",
    },
    "资源候补观察（配额满）": {
        "code": "RES-WAIT",
        "unit_cost": 0.00,
        "max_slots": 99,
        "max_budget": 0.00,
        "uplift_rate": 0.00,
        "desc": "因平台分项资源配额已满暂列下期候补池，先依托商家自主优化中心自查",
    },
}

TIER_MULT = {
    "L1 冷启跃升层": 1.10,
    "L2 破冰孵化层": 1.00,
    "L3 滞销卡点层": 0.80,
    "L4 红线冻结层": 0.00,
}

# ============ 24 家冷启动商家原始底表数据 ============
# 字段：(mid, name, cat, mode, days_onboard, auth_status, expiry_complaints, fake_hits,
#       violations[(vtype, count, date, desc)], owner,
#       sku_listed, sku_active, exp_uv, clk_uv, pdp_uv, cart_uv, total_pv, total_uv, org_uv,
#       orders, gmv, first_cust, repeat_cust, new_orders, new_refunds, same_ip_orders, risk_note)
RAW_MERCHANTS = [
    # --- L1 冷启跃升层 (5家) ---
    ("M-101", "舒宝柔护母婴专营店", "纸尿裤湿巾", "品牌直营", 125, "完整有效", 0, 0,
     [("延迟履约发货超时", 1, "2025-10-18", "大促前备货衔接延迟1单超时")], "林知夏",
     20, 16, 220000, 10560, 9800, 1568, 31200, 10560, 4435, 1080, 131760.00, 900, 243, 820, 37, 8, "常规经营正常"),

    ("M-102", "澳倍亲营养旗舰店", "奶粉辅食", "授权专卖", 150, "完整有效", 1, 0,
     [("一般效期预警投诉（奶粉辅食高敏）", 1, "2025-10-22", "批次距保质期5个月遭1单客诉已换货")], "陈嘉木",
     12, 10, 240000, 9600, 9000, 1260, 28800, 9600, 2304, 560, 142800.00, 450, 135, 410, 14, 4, "效期1次轻度预警未触红线"),

    ("M-107", "水润贝比护理旗舰店", "喂养洗护", "品牌直营", 108, "完整有效", 0, 0,
     [("商品信息与类目错放", 1, "2025-10-15", "辅食剪副属性标签误填")], "周予安",
     24, 18, 180000, 7920, 7400, 1110, 22200, 7920, 2930, 900, 99000.00, 760, 152, 700, 35, 6, "常规经营正常"),

    ("M-112", "童乐米拉潮玩旗舰店", "玩具服饰", "严选ODM", 132, "完整有效", 0, 0,
     [("延迟履约发货超时", 1, "2025-10-25", "新品预售尾款发货超48h")], "许念慈",
     25, 17, 190000, 9500, 8800, 1100, 26400, 9500, 1900, 900, 88200.00, 780, 109, 740, 52, 7, "自然搜索权重尚未打开"),

    ("M-118", "行稳致远童车专营店", "出行床品", "授权专卖", 165, "部分待补", 0, 0,
     [("授权链部分待补", 1, "2025-10-20", "新增配件子品牌二级授权函待系统复审")], "陆沉舟",
     10, 7, 160000, 5600, 5200, 338, 16800, 5600, 2016, 200, 118000.00, 190, 13, 180, 10, 2, "合规分90踩线，加购转化偏低"),

    # --- L2 破冰孵化层 (9家，含 M-103 入驻<45天边界判例 & M-119 合规黄线) ---
    ("M-103", "棉语初生纸品旗舰店", "纸尿裤湿巾", "品牌直营", 38, "完整有效", 0, 0,
     [("延迟履约发货超时", 1, "2025-10-29", "首波入仓调拨延迟1单")], "林知夏",
     16, 12, 150000, 6900, 6400, 960, 19200, 6900, 1794, 720, 86400.00, 620, 155, 580, 29, 5, "入驻38天<45天，虽GMV超8万按DIAG-03上限入L2"),

    ("M-105", "牧纯草饲优品店", "奶粉辅食", "授权专卖", 78, "完整有效", 0, 0,
     [("商品信息与类目错放", 2, "2025-10-19", "段位标注不规范及营养表字段漏填")], "陈嘉木",
     14, 10, 110000, 4400, 4100, 533, 13200, 4400, 1100, 260, 63700.00, 220, 59, 200, 8, 2, "付费依赖偏高，自然搜索占比不足"),

    ("M-106", "禾苗成长辅食店", "奶粉辅食", "严选ODM", 65, "完整有效", 1, 0,
     [("一般效期预警投诉（奶粉辅食高敏）", 1, "2025-10-27", "果泥临期3个月提醒投诉1次")], "陈嘉木",
     18, 8, 95000, 3990, 3700, 481, 11200, 3990, 1596, 220, 48400.00, 190, 33, 170, 11, 3, "多款长尾辅食SKU未破零"),

    ("M-111", "暖棉小筑童装店", "玩具服饰", "严选ODM", 118, "完整有效", 0, 0,
     [("商品信息与类目错放", 2, "2025-10-14", "面料成分标签与详情页表述不一致")], "许念慈",
     30, 13, 120000, 5760, 5300, 636, 16200, 5760, 2016, 520, 46800.00, 470, 25, 440, 57, 4, "30天复购偏低且尺码退款偏高"),

    ("M-108", "奶瓶工坊旗舰店", "喂养洗护", "品牌直营", 84, "完整有效", 0, 0,
     [("商品信息与类目错放", 1, "2025-10-21", "耐高温材质参数表述简略")], "周予安",
     20, 13, 130000, 3120, 2900, 232, 9050, 3120, 1123, 380, 41800.00, 340, 65, 310, 19, 3, "主图点击与商详加购双弱"),

    ("M-123", "萌兜柔棉纸品店", "纸尿裤湿巾", "严选ODM", 82, "完整有效", 0, 0,
     [("延迟履约发货超时", 1, "2025-10-28", "偏远地区仓发延误1单")], "林知夏",
     18, 8, 90000, 3870, 3600, 522, 10800, 3870, 1509, 320, 38400.00, 280, 42, 260, 22, 3, "动销与复购双偏低"),

    ("M-113", "启智木玩旗舰店", "玩具服饰", "授权专卖", 72, "完整有效", 0, 0,
     [("延迟履约发货超时", 2, "2025-10-24", "礼盒装打包慢致2单超时")], "许念慈",
     24, 11, 115000, 3220, 3000, 210, 9200, 3220, 1063, 360, 36000.00, 320, 40, 300, 24, 4, "主图吸引力与详情页转化承接差"),

    ("M-117", "安睡宝贝床品店", "出行床品", "品牌直营", 98, "完整有效", 0, 0,
     [("延迟履约发货超时", 2, "2025-10-26", "大件床垫物流揽收延迟2单")], "陆沉舟",
     15, 6, 85000, 1955, 1820, 164, 5850, 1955, 560, 60, 33600.00, 58, 4, 54, 4, 1, "动销40.0%踩L2门槛，同时主图CTR略弱"),

    ("M-119", "贝护康健辅食店", "奶粉辅食", "授权专卖", 136, "部分待补", 0, 0,
     [("授权链部分待补", 1, "2025-10-16", "进口报关单批次号未及时回传"),
      ("商品信息与类目错放", 1, "2025-10-23", "辅食月龄段位推荐冲突")], "陈嘉木",
     15, 9, 76000, 3040, 2800, 370, 8900, 3040, 1246, 140, 31500.00, 125, 22, 113, 7, 2, "合规分84黄线预警，复购与退款略承压"),

    # --- L3 滞销卡点层 (6家：2家合格L3 + 4家清退淘汰预警，含 M-114 合规78降档) ---
    ("M-114", "净护婴童洗护店", "喂养洗护", "授权专卖", 105, "部分待补", 0, 0,
     [("授权链部分待补", 1, "2025-10-13", "品牌经销授权续签件未补传"),
      ("商品信息与类目错放", 2, "2025-10-21", "化妆品备案功效夸大词违规")], "周予安",
     20, 10, 88000, 3520, 3200, 416, 10100, 3520, 774, 360, 36000.00, 320, 58, 290, 18, 3, "GMV与动销达L2但合规分78(<80)降档至L3并触发清退预警"),

    ("M-115", "小象木屋童装店", "玩具服饰", "严选ODM", 62, "完整有效", 0, 0,
     [("商品信息与类目错放", 1, "2025-10-19", "洗涤标示与类目属性漏填")], "许念慈",
     24, 7, 72000, 2592, 2400, 252, 7200, 2592, 778, 240, 21600.00, 220, 24, 200, 18, 2, "合格L3，动销29.2%与CTR3.6%偏弱"),

    ("M-121", "叮当哺乳用品店", "喂养洗护", "授权专卖", 54, "完整有效", 0, 0,
     [("延迟履约发货超时", 2, "2025-10-27", "仓库拣货错漏致2单延误")], "周予安",
     20, 7, 68000, 1972, 1800, 148, 5400, 1972, 434, 160, 16800.00, 150, 15, 143, 10, 2, "合格L3但并发曝光/转化/复购三缺口，因配额满进入候补"),

    ("M-120", "乐途童行装备店", "出行床品", "授权专卖", 172, "完整有效", 0, 0,
     [("商品信息与类目错放", 1, "2025-10-12", "适用年龄段标注错误"),
      ("延迟履约发货超时", 2, "2025-10-20", "大件物流断档超时2单")], "陆沉舟",
     12, 3, 52000, 1040, 960, 53, 2800, 1040, 218, 20, 11200.00, 19, 1, 18, 2, 1, "临近180天冷启大限，动销25%且GMV<1.2万触发淘汰预警"),

    ("M-124", "小鹿初生棉品店", "纸尿裤湿巾", "严选ODM", 155, "完整有效", 2, 0,
     [("一般效期预警投诉（常规品类）", 2, "2025-10-24", "柔纸巾批次临期4个月遭2单投诉")], "林知夏",
     20, 6, 48000, 1680, 1550, 132, 4400, 1680, 403, 90, 10800.00, 82, 9, 74, 7, 2, "GMV仅¥10,800(<1.2万)且动销/复购双差，淘汰预警"),

    ("M-109", "奇趣童服严选店", "玩具服饰", "严选ODM", 145, "完整有效", 0, 0,
     [("商品信息与类目错放", 2, "2025-10-17", "童装安全类别A/B类标注错误")], "许念慈",
     40, 8, 55000, 1540, 1400, 84, 3900, 1540, 277, 100, 9600.00, 95, 5, 86, 12, 2, "铺货40款仅8款动销(20%)，全漏斗崩塌淘汰预警"),

    # --- L4 红线冻结层 (4家：均含高伪装或明确红线一票拦截) ---
    ("M-104", "贝悦臻选营养店", "奶粉辅食", "授权专卖", 112, "完整有效", 4, 0,
     [("一般效期预警投诉（奶粉辅食高敏）", 4, "2025-10-15~2025-11-02", "4起奶粉批次距到期不足3个月投诉核实属实")], "陈嘉木",
     16, 12, 140000, 5880, 5500, 742, 17640, 5880, 2470, 385, 92400.00, 310, 90, 275, 11, 3, "GMV超9万但命中奶粉效期投诉≥3次且合规分68<70，一票冻结"),

    ("M-122", "柔云舒护母婴店", "纸尿裤湿巾", "严选ODM", 48, "完整有效", 0, 0,
     [("冷启刷单冲量异常红线", 1, "2025-11-04", "风控核实集中IP刷单冲量后大面积极速仅退款套利")], "林知夏",
     20, 14, 180000, 8100, 8000, 1200, 9558, 8100, 3240, 600, 84000.00, 520, 130, 480, 150, 150, "平均访问深度1.18<1.35且新客退款率31.25%+同IP占比25%，一票冻结"),

    ("M-110", "安途安全座椅专卖", "出行床品", "授权专卖", 95, "完整有效", 0, 1,
     [("疑似假货核实红线", 1, "2025-10-30", "3C防伪码抽检异常且消费者举证非原厂配件核实属实")], "陆沉舟",
     10, 7, 105000, 3465, 3200, 314, 10200, 3465, 1213, 120, 68000.00, 112, 7, 100, 8, 2, "命中疑似假货核实红线，直接转L4冻结"),

    ("M-116", "柔润宝宝用品店", "喂养洗护", "授权专卖", 140, "缺失过期", 0, 0,
     [("授权链缺失过期红线", 1, "2025-10-18", "品牌总代授权书于2025-09-30到期未续签仍持续在售"),
      ("延迟履约发货超时", 1, "2025-10-22", "超时发货1单")], "周予安",
     18, 9, 78000, 2262, 2050, 210, 6350, 2262, 656, 300, 34500.00, 270, 38, 250, 15, 3, "授权链缺失过期一票红线，合共扣45分至55分转L4冻结"),
]

assert len(RAW_MERCHANTS) == 24, f"Expected 24 merchants, got {len(RAW_MERCHANTS)}"

# ============ 核心诊断与计算引擎 ============
def diagnose_merchant(row):
    (mid, name, cat, mode, days_on, auth_st, exp_cnt, fake_hits,
     violations, owner,
     sku_listed, sku_active, exp_uv, clk_uv, pdp_uv, cart_uv, total_pv, total_uv, org_uv,
     orders, gmv, first_cust, repeat_cust, new_orders, new_refunds, same_ip_orders, risk_note) = row

    onboard_date = (ASOF_DATE - timedelta(days=days_on)).strftime("%Y-%m-%d")
    bench = CAT_BENCH[cat]

    # 1. 合规扣分与在售合规分
    deduct_total = sum(DEDUCT_RULES[vt] * cnt for vt, cnt, _, _ in violations)
    comp_score = 100 - deduct_total

    # 2. 原始计数复算 8 项核心指标
    active_sku_rate = sku_active / sku_listed
    ctr = clk_uv / exp_uv
    cvr = cart_uv / pdp_uv
    org_share = org_uv / total_uv
    repeat_30d = repeat_cust / first_cust
    aov = r2(gmv / orders)
    refund_rate = new_refunds / new_orders
    visit_depth = r2(total_pv / total_uv)
    same_ip_rate = same_ip_orders / orders

    # 3. DIAG-04 合规与刷单红线检测
    brush_cond_a = (orders >= 150 and visit_depth < 1.35 and refund_rate >= 0.25)
    brush_cond_b = (same_ip_rate >= 0.20 and refund_rate >= 0.18)
    brush_flag = brush_cond_a or brush_cond_b

    red_reasons = []
    if comp_score < 70:
        red_reasons.append(f"合规分{comp_score}<70")
    if fake_hits >= 1:
        red_reasons.append(f"假货核实{fake_hits}次")
    if auth_st == "缺失过期":
        red_reasons.append("授权链缺失过期")
    if (cat == "奶粉辅食" and exp_cnt >= 3) or exp_cnt >= 5:
        red_reasons.append(f"效期临期投诉{exp_cnt}次超标")
    if brush_flag:
        red_reasons.append(f"刷单冲量异常(深度{visit_depth}<1.35/新客退{refund_rate*100:.1f}%/同IP{same_ip_rate*100:.1f}%)")
    is_red = len(red_reasons) > 0
    is_yellow = (not is_red) and (70 <= comp_score < 85)

    # 4. DIAG-03 四层分层判定
    tier_note = ""
    if is_red:
        tier = "L4 红线冻结层"
        tier_note = "命中红线一票冻结：" + "；".join(red_reasons)
    elif gmv >= 80000.0 and active_sku_rate >= 0.65 and comp_score >= 90 and days_on >= 45:
        tier = "L1 冷启跃升层"
        tier_note = "GMV≥8万、动销≥65%、合规≥90且入驻≥45天，全门槛达标"
    elif gmv >= 80000.0 and active_sku_rate >= 0.65 and comp_score >= 90 and days_on < 45:
        tier = "L2 破冰孵化层"
        tier_note = f"边界截断：指标达L1但入驻{days_on}天<45天，按DIAG-03上限归入L2观察"
    elif gmv >= 25000.0 and active_sku_rate >= 0.40 and comp_score >= 80:
        tier = "L2 破冰孵化层"
        tier_note = "GMV≥2.5万、动销≥40%且合规≥80，处于破冰爬坡期"
    else:
        tier = "L3 滞销卡点层"
        if gmv >= 25000.0 and active_sku_rate >= 0.40 and comp_score < 80:
            tier_note = f"合规边缘降档：GMV与动销达L2但合规分{comp_score}<80，降档入L3"
        else:
            reasons = []
            if gmv < 25000.0:
                reasons.append(f"GMV ¥{gmv:,.0f}<2.5万")
            if active_sku_rate < 0.40:
                reasons.append(f"动销{active_sku_rate*100:.1f}%<40%")
            if comp_score < 80:
                reasons.append(f"合规分{comp_score}<80")
            tier_note = "未达L2门槛（" + "、".join(reasons) + "）"

    # 5. DIAG-05 & DIAG-06 瓶颈归因与阻塞优先分计算
    def sev_coef(gap_rate):
        if gap_rate >= 0.50:
            return 1.5
        elif gap_rate >= 0.35:
            return 1.2
        return 1.0

    bn_scores = {}
    bn_details = {}

    # B1 曝光不足
    org_gap = (bench["organic_share"] - org_share) / bench["organic_share"]
    ctr_gap = (bench["ctr"] - ctr) / bench["ctr"]
    b1_org_hit = org_share < bench["organic_share"] * 0.75
    b1_ctr_hit = ctr < bench["ctr"] * 0.80
    if b1_org_hit or b1_ctr_hit:
        max_g = max(org_gap if b1_org_hit else 0.0, ctr_gap if b1_ctr_hit else 0.0)
        sc = sev_coef(max_g)
        lev = 1.2 if days_on <= 90 else 1.0
        bn_scores["B1 曝光不足"] = r2(20.0 * sc * lev)
        sub = []
        if b1_org_hit:
            sub.append(f"自然流量{org_share*100:.1f}%<基准75%({bench['organic_share']*75:.1f}%)")
        if b1_ctr_hit:
            sub.append(f"CTR{ctr*100:.2f}%<基准80%({bench['ctr']*80:.2f}%)")
        bn_details["B1 曝光不足"] = " & ".join(sub)

    # B2 转化承接差
    sku_gap = (bench["active_sku_rate"] - active_sku_rate) / bench["active_sku_rate"]
    cvr_gap = (bench["cvr"] - cvr) / bench["cvr"]
    b2_sku_hit = active_sku_rate < bench["active_sku_rate"] * 0.75
    b2_cvr_hit = cvr < bench["cvr"] * 0.75
    if b2_sku_hit or b2_cvr_hit:
        max_g = max(sku_gap if b2_sku_hit else 0.0, cvr_gap if b2_cvr_hit else 0.0)
        sc = sev_coef(max_g)
        lev = 1.2
        bn_scores["B2 转化承接差"] = r2(25.0 * sc * lev)
        sub = []
        if b2_sku_hit:
            sub.append(f"动销{active_sku_rate*100:.1f}%<基准75%({bench['active_sku_rate']*75:.1f}%)")
        if b2_cvr_hit:
            sub.append(f"加购CVR{cvr*100:.1f}%<基准75%({bench['cvr']*75:.1f}%)")
        bn_details["B2 转化承接差"] = " & ".join(sub)

    # B3 复购留存弱
    rep_gap = (bench["repeat_30d"] - repeat_30d) / bench["repeat_30d"]
    ref_excess = (refund_rate - bench["refund_cap"]) / bench["refund_cap"]
    b3_rep_hit = repeat_30d < bench["repeat_30d"] * 0.70
    b3_ref_hit = refund_rate > bench["refund_cap"] * 1.30
    if b3_rep_hit or b3_ref_hit:
        max_g = max(rep_gap if b3_rep_hit else 0.0, ref_excess if b3_ref_hit else 0.0)
        sc = sev_coef(max_g)
        lev = 1.1 if cat in HIGH_FREQ_CATS else 0.8
        bn_scores["B3 复购留存弱"] = r2(15.0 * sc * lev)
        sub = []
        if b3_rep_hit:
            sub.append(f"30天复购{repeat_30d*100:.1f}%<基准70%({bench['repeat_30d']*70:.1f}%)")
        if b3_ref_hit:
            sub.append(f"新客退款{refund_rate*100:.1f}%>基准上限130%({bench['refund_cap']*130:.1f}%)")
        bn_details["B3 复购留存弱"] = " & ".join(sub)

    # B4 合规风险阻塞
    if is_red:
        bn_scores["B4 合规风险阻塞"] = r2(40.0 * 1.5 * 1.0)
        bn_details["B4 合规风险阻塞"] = "红线冻结：" + "；".join(red_reasons)
    elif is_yellow:
        bn_scores["B4 合规风险阻塞"] = r2(40.0 * 0.6 * 1.0)
        bn_details["B4 合规风险阻塞"] = f"合规黄线：在售合规分{comp_score}∈[70,85)"

    total_block_score = r2(sum(bn_scores.values()))
    tie_rank = {"B4 合规风险阻塞": 4, "B2 转化承接差": 3, "B1 曝光不足": 2, "B3 复购留存弱": 1}
    if bn_scores:
        primary_bn = max(bn_scores.keys(), key=lambda k: (bn_scores[k], tie_rank[k]))
    else:
        primary_bn = "无核心瓶颈（健康跃升）"

    if is_red or total_block_score >= 65.0:
        rect_prio = "P0"
    elif total_block_score >= 35.0:
        rect_prio = "P1"
    elif total_block_score > 0.0:
        rect_prio = "P2"
    else:
        rect_prio = "健康达标"

    # 6. 确定首选扶持需求（在配额分配前先判定资格与首选意图）
    is_l3_elim = (tier == "L3 滞销卡点层") and (gmv < 12000.0 or active_sku_rate < 0.25 or comp_score < 80)
    if is_red:
        desired_tool = "红线冻结整改（禁用扶持）"
        eligible_for_pool = False
    elif is_l3_elim:
        desired_tool = "清退淘汰预警"
        eligible_for_pool = False
    else:
        eligible_for_pool = True
        if primary_bn == "无核心瓶颈（健康跃升）":
            desired_tool = "冷启搜索加权券"
        elif primary_bn == "B4 合规风险阻塞":
            desired_tool = "爆品主图优化包"
        elif primary_bn == "B1 曝光不足":
            desired_tool = "冷启搜索加权券" if b1_org_hit else "爆品主图优化包"
        elif primary_bn == "B2 转化承接差":
            desired_tool = "达人开箱撮合" if b2_sku_hit else "爆品主图优化包"
        else:  # B3 复购留存弱
            desired_tool = "达人开箱撮合"

    return {
        "mid": mid, "name": name, "cat": cat, "mode": mode,
        "onboard_date": onboard_date, "days_on": days_on, "auth_st": auth_st,
        "exp_cnt": exp_cnt, "fake_hits": fake_hits, "violations": violations,
        "deduct_total": deduct_total, "comp_score": comp_score, "owner": owner,
        "sku_listed": sku_listed, "sku_active": sku_active,
        "exp_uv": exp_uv, "clk_uv": clk_uv, "pdp_uv": pdp_uv, "cart_uv": cart_uv,
        "total_pv": total_pv, "total_uv": total_uv, "org_uv": org_uv,
        "orders": orders, "gmv": gmv, "first_cust": first_cust, "repeat_cust": repeat_cust,
        "new_orders": new_orders, "new_refunds": new_refunds, "same_ip_orders": same_ip_orders,
        "risk_note": risk_note,
        # Derived metrics
        "active_sku_rate": active_sku_rate, "ctr": ctr, "cvr": cvr,
        "org_share": org_share, "repeat_30d": repeat_30d, "aov": aov,
        "refund_rate": refund_rate, "visit_depth": visit_depth, "same_ip_rate": same_ip_rate,
        # Compliance flags
        "brush_flag": brush_flag, "red_reasons": red_reasons,
        "is_red": is_red, "is_yellow": is_yellow,
        "comp_flag": "红线冻结" if is_red else ("黄线警告" if is_yellow else "合规正常"),
        # Tier & Bottlenecks
        "tier": tier, "tier_note": tier_note,
        "b1_org_hit": b1_org_hit, "b1_ctr_hit": b1_ctr_hit,
        "b2_sku_hit": b2_sku_hit, "b2_cvr_hit": b2_cvr_hit,
        "b3_rep_hit": b3_rep_hit, "b3_ref_hit": b3_ref_hit,
        "bn_scores": bn_scores, "bn_details": bn_details,
        "bn_list_str": "；".join(bn_scores.keys()) if bn_scores else "无核心瓶颈",
        "primary_bn": primary_bn,
        "total_block_score": total_block_score,
        "rect_prio": rect_prio,
        "is_l3_elim": is_l3_elim,
        "desired_tool": desired_tool,
        "eligible_for_pool": eligible_for_pool,
    }


RECS = [diagnose_merchant(r) for r in RAW_MERCHANTS]

# ============ DIAG-08 资源配额约束分配与溢出处理 ============
TIER_RANK = {"L1 冷启跃升层": 1, "L2 破冰孵化层": 2, "L3 滞销卡点层": 3, "L4 红线冻结层": 4}
slots_rem = {k: v["max_slots"] for k, v in TOOLS.items()}

# 对进入资源池竞争的商家按 分层(L1>L2>L3) -> GMV降序 -> 合规分降序 -> ID升序 排队
pool_candidates = sorted(
    [x for x in RECS if x["eligible_for_pool"]],
    key=lambda x: (TIER_RANK[x["tier"]], -x["gmv"], -x["comp_score"], x["mid"])
)

for x in RECS:
    if not x["eligible_for_pool"]:
        x["final_tool"] = x["desired_tool"]
        x["overflow_flag"] = "非扶持对象（冻结/预警）"
        x["alloc_rank"] = "—"

for idx, x in enumerate(pool_candidates, 1):
    x["alloc_rank"] = idx
    want = x["desired_tool"]
    if slots_rem[want] > 0:
        slots_rem[want] -= 1
        x["final_tool"] = want
        x["overflow_flag"] = "正常首配"
    elif want in ("冷启搜索加权券", "达人开箱撮合") and slots_rem["爆品主图优化包"] > 0:
        slots_rem["爆品主图优化包"] -= 1
        x["final_tool"] = "爆品主图优化包"
        x["overflow_flag"] = f"配额溢出替补（原拟{want}满额）"
    else:
        x["final_tool"] = "资源候补观察（配额满）"
        x["overflow_flag"] = f"配额满候补（原拟{want}及替补均满）"

for x in RECS:
    tinfo = TOOLS[x["final_tool"]]
    x["tool_cost"] = tinfo["unit_cost"]
    x["gmv_uplift"] = r2(x["gmv"] * tinfo["uplift_rate"] * TIER_MULT[x["tier"]]) if x["tool_cost"] > 0 else 0.00
    x["roi"] = r2(x["gmv_uplift"] / x["tool_cost"]) if x["tool_cost"] > 0 else None


# ============ 汇总口径（严格加权 = 分子之和 / 分母之和） ============
def calc_weighted_group(rs):
    n = len(rs)
    gmv_sum = rsum2(x["gmv"] for x in rs)
    sku_l = sum(x["sku_listed"] for x in rs)
    sku_a = sum(x["sku_active"] for x in rs)
    exp_s = sum(x["exp_uv"] for x in rs)
    clk_s = sum(x["clk_uv"] for x in rs)
    pdp_s = sum(x["pdp_uv"] for x in rs)
    cart_s = sum(x["cart_uv"] for x in rs)
    tuv_s = sum(x["total_uv"] for x in rs)
    org_s = sum(x["org_uv"] for x in rs)
    ord_s = sum(x["orders"] for x in rs)
    fc_s = sum(x["first_cust"] for x in rs)
    rc_s = sum(x["repeat_cust"] for x in rs)
    no_s = sum(x["new_orders"] for x in rs)
    nr_s = sum(x["new_refunds"] for x in rs)
    pv_s = sum(x["total_pv"] for x in rs)
    return {
        "n": n,
        "gmv_sum": gmv_sum,
        "active_sku_rate": sku_a / sku_l if sku_l else 0.0,
        "ctr": clk_s / exp_s if exp_s else 0.0,
        "cvr": cart_s / pdp_s if pdp_s else 0.0,
        "org_share": org_s / tuv_s if tuv_s else 0.0,
        "repeat_30d": rc_s / fc_s if fc_s else 0.0,
        "aov": r2(gmv_sum / ord_s) if ord_s else 0.0,
        "refund_rate": nr_s / no_s if no_s else 0.0,
        "visit_depth": r2(pv_s / tuv_s) if tuv_s else 0.0,
        "avg_comp_score": r1(sum(x["comp_score"] for x in rs) / n) if n else 0.0,
        "cost_sum": rsum2(x["tool_cost"] for x in rs),
        "uplift_sum": rsum2(x["gmv_uplift"] for x in rs),
    }


ALL_W = calc_weighted_group(RECS)
ALL_SIMPLE = {
    "active_sku_rate": sum(x["active_sku_rate"] for x in RECS) / len(RECS),
    "ctr": sum(x["ctr"] for x in RECS) / len(RECS),
    "cvr": sum(x["cvr"] for x in RECS) / len(RECS),
    "org_share": sum(x["org_share"] for x in RECS) / len(RECS),
    "repeat_30d": sum(x["repeat_30d"] for x in RECS) / len(RECS),
    "aov": r2(sum(x["aov"] for x in RECS) / len(RECS)),
    "refund_rate": sum(x["refund_rate"] for x in RECS) / len(RECS),
}

TIER_ORDER = ["L1 冷启跃升层", "L2 破冰孵化层", "L3 滞销卡点层", "L4 红线冻结层"]
tier_agg = {t: calc_weighted_group([x for x in RECS if x["tier"] == t]) for t in TIER_ORDER}

CAT_ORDER = ["纸尿裤湿巾", "奶粉辅食", "喂养洗护", "玩具服饰", "出行床品"]
cat_agg = {}
for c in CAT_ORDER:
    crs = [x for x in RECS if x["cat"] == c]
    d = calc_weighted_group(crs)
    d["b1_cnt"] = sum(1 for x in crs if "B1 曝光不足" in x["bn_scores"])
    d["b2_cnt"] = sum(1 for x in crs if "B2 转化承接差" in x["bn_scores"])
    d["b3_cnt"] = sum(1 for x in crs if "B3 复购留存弱" in x["bn_scores"])
    d["b4_cnt"] = sum(1 for x in crs if "B4 合规风险阻塞" in x["bn_scores"])
    cat_agg[c] = d

BN_KEYS = ["B1 曝光不足", "B2 转化承接差", "B3 复购留存弱", "B4 合规风险阻塞"]
bn_freq = {b: sum(1 for x in RECS if b in x["bn_scores"]) for b in BN_KEYS}
primary_bn_freq = {}
for x in RECS:
    primary_bn_freq[x["primary_bn"]] = primary_bn_freq.get(x["primary_bn"], 0) + 1

prio_freq = {p: sum(1 for x in RECS if x["rect_prio"] == p) for p in ["P0", "P1", "P2", "健康达标"]}

TOOL_ORDER = ["冷启搜索加权券", "达人开箱撮合", "爆品主图优化包", "资源候补观察（配额满）", "清退淘汰预警", "红线冻结整改（禁用扶持）"]
tool_agg = {}
for t in TOOL_ORDER:
    trs = [x for x in RECS if x["final_tool"] == t]
    cost_s = rsum2(x["tool_cost"] for x in trs)
    uplift_s = rsum2(x["gmv_uplift"] for x in trs)
    tool_agg[t] = {
        "n": len(trs),
        "ids": [x["mid"] for x in trs],
        "max_slots": TOOLS[t]["max_slots"] if TOOLS[t]["max_slots"] < 99 else "不限",
        "cost": cost_s,
        "max_budget": TOOLS[t]["max_budget"] if TOOLS[t]["max_budget"] > 0 else 0.0,
        "uplift": uplift_s,
        "roi": r2(uplift_s / cost_s) if cost_s > 0 else None,
    }

TOTAL_BUDGET_CAP = 42500.00
TOTAL_SLOTS_CAP = 15
TOTAL_COST = ALL_W["cost_sum"]
TOTAL_UPLIFT = ALL_W["uplift_sum"]
TOTAL_ROI = r2(TOTAL_UPLIFT / TOTAL_COST)

# ============ Excel 渲染助手 ============
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
NOTE_FONT = Font(size=9, color="595959", italic=True)
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP_TOP = Alignment(wrap_text=True, vertical="top")


def add_title(ws, text, ncol=12):
    write_title(ws, text, ncol)
    ws.cell(row=1, column=1).font = TITLE_FONT
    return 2


def add_note(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = WRAP_TOP
    return row + 1


def put_table(ws, start_row, headers, data, fmts=None, widths=None):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=start_row, column=j, value=h)
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.border = THIN
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for i, row in enumerate(data):
        for j, v in enumerate(row, 1):
            c = ws.cell(row=start_row + 1 + i, column=j, value=v)
            c.border = THIN
            c.alignment = WRAP_TOP
            if fmts and j in fmts and v not in ("—", None, ""):
                c.number_format = fmts[j]
    if widths:
        autowidth(ws, widths)
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(data)


# ============ 1. 附件01_冷启动商家基础档案与合规台账.xlsx ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = add_title(ws, "附件01 · 棉朵BloomBaby严选开放平台冷启动商家基础档案与合规台账", 8)
r = add_note(ws, r + 1, f"诊断基准日：{ASOF_STR}；观察期：{WINDOW_STR}（近30天）；覆盖入驻30–180天的新合作母婴商家共24家。")
r = add_note(ws, r, "在售合规分计算口径：基准100分起扣，在售合规分 = 100 - 近30天合规扣分合计（逐笔扣分见「合规扣分明细」sheet）。")
r = add_note(ws, r, "授权链状态分三档：完整有效 / 部分待补（扣10分） / 缺失过期（扣40分并触发红线冻结）。")
ws.column_dimensions["A"].width = 96

ws2 = wb.create_sheet("商家基础档案")
rows_a1 = [
    [x["mid"], x["name"], x["cat"], x["mode"], x["onboard_date"], x["days_on"],
     x["auth_st"], x["exp_cnt"], x["fake_hits"], x["deduct_total"], x["comp_score"], x["owner"]]
    for x in RECS
]
put_table(
    ws2, 1,
    ["商家ID", "商家名称", "主营品类", "合作模式", "入驻日期", "入驻天数",
     "授权链状态", "效期临期投诉数", "疑似假货举报核实数", "近30天合规扣分", "在售合规分", "负责运营专员"],
    rows_a1,
    widths=[9, 22, 12, 10, 12, 9, 12, 14, 16, 14, 11, 12],
)

ws3 = wb.create_sheet("合规扣分明细")
rows_viol = []
vid = 1
for x in RECS:
    for vt, cnt, vdate, vdesc in x["violations"]:
        unit_pts = DEDUCT_RULES[vt]
        rows_viol.append([
            f"V-{vid:03d}", x["mid"], x["name"], x["cat"], vt, unit_pts, cnt, unit_pts * cnt,
            "是（一票红线）" if "红线" in vt or (x["cat"] == "奶粉辅食" and x["exp_cnt"] >= 3) else "否",
            vdate, vdesc,
        ])
        vid += 1
put_table(
    ws3, 1,
    ["记录ID", "商家ID", "商家名称", "主营品类", "违规类型", "单次扣分", "发生次数", "合计扣分", "是否触发红线", "发生时间", "核查说明"],
    rows_viol,
    widths=[9, 9, 22, 12, 26, 9, 9, 9, 14, 22, 46],
)
wb.save(os.path.join(ATT, "附件01_冷启动商家基础档案与合规台账.xlsx"))


# ============ 2. 附件02_冷启动30天经营与流量漏斗明细.xlsx ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = add_title(ws, f"附件02 · 冷启动商家近30天（{WINDOW_STR}）经营与流量漏斗原始计数", 10)
r = add_note(ws, r + 1, "全部经营与漏斗比率指标均须从本表原始整数字段/金额严格复算，严禁凭主观估测。")
r = add_note(ws, r, "核心口径：动销SKU率=动销SKU数/上架SKU数；主图CTR=商品主图点击UV/主图曝光UV；商详加购CVR=商详加购UV/商详访问UV；")
r = add_note(ws, r, "自然搜索占比=自然搜索进店UV/总进店UV；30天首单复购率=30天内复购首单客户数/首单成交客户数；客单价AOV=近30天GMV/成交订单数；")
r = add_note(ws, r, "新客退款率=新客退款订单数/新客成交订单数；平均访问深度=商详总浏览PV/总进店UV；同IP集中订单占比=同IP集中地址订单数/成交订单数。")
ws.column_dimensions["A"].width = 104

ws2 = wb.create_sheet("经营漏斗原始计数")
rows_a2 = [
    [x["mid"], x["name"], x["cat"], x["sku_listed"], x["sku_active"],
     x["exp_uv"], x["clk_uv"], x["pdp_uv"], x["cart_uv"], x["total_pv"],
     x["total_uv"], x["org_uv"], x["orders"], x["gmv"],
     x["first_cust"], x["repeat_cust"], x["new_orders"], x["new_refunds"], x["same_ip_orders"]]
    for x in RECS
]
put_table(
    ws2, 1,
    ["商家ID", "商家名称", "主营品类", "上架SKU数", "动销SKU数",
     "主图曝光UV", "商品主图点击UV", "商详访问UV", "商详加购UV", "商详总浏览PV",
     "总进店UV", "自然搜索进店UV", "成交订单数", "近30天GMV_CNY",
     "首单成交客户数", "30天内复购首单客户数", "新客成交订单数", "新客退款订单数", "同IP集中地址订单数"],
    rows_a2,
    fmts={6: "#,##0", 7: "#,##0", 8: "#,##0", 9: "#,##0", 10: "#,##0",
          11: "#,##0", 12: "#,##0", 13: "#,##0", 14: "#,##0.00"},
    widths=[9, 22, 12, 10, 10, 12, 14, 11, 11, 13, 11, 14, 11, 15, 14, 18, 14, 14, 16],
)

ws3 = wb.create_sheet("异常刷单与风险核查")
rows_risk = []
for x in RECS:
    if x["is_red"] or x["is_yellow"] or x["is_l3_elim"] or x["days_on"] < 45:
        rows_risk.append([
            x["mid"], x["name"], x["cat"], x["days_on"],
            x["visit_depth"], x["same_ip_rate"], x["refund_rate"],
            x["exp_cnt"], x["fake_hits"], x["auth_st"], x["risk_note"],
        ])
put_table(
    ws3, 1,
    ["商家ID", "商家名称", "主营品类", "入驻天数", "平均访问深度(PV/UV)", "同IP集中订单占比",
     "新客退款率", "效期临期投诉数", "疑似假货核实数", "授权链状态", "运营与风控核查备注"],
    rows_risk,
    fmts={5: "0.00", 6: "0.0%", 7: "0.0%"},
    widths=[9, 22, 12, 9, 18, 16, 11, 14, 14, 12, 48],
)
wb.save(os.path.join(ATT, "附件02_冷启动30天经营与流量漏斗明细.xlsx"))


# ============ 3. 附件03_母婴各品类冷启动基准值表.xlsx ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = add_title(ws, "附件03 · 棉朵BloomBaby严选开放平台母婴五品类冷启动基准值表", 8)
r = add_note(ws, r + 1, "本基准表依据棉朵BloomBaby严选开放平台 2025 Q3~Q4 入驻 30–180 天冷启期合格商家中位/良性分位值核定。")
r = add_note(ws, r, "诊断规则（DIAG-05）：商家须与自身所属「主营品类」基准对照，不得跨品类一刀切；例如出行床品天然30天复购率偏低（基准6.0%），奶粉辅食复购基准高达28.0%。")
ws.column_dimensions["A"].width = 96

ws2 = wb.create_sheet("品类冷启基准值")
rows_cat = []
for c in CAT_ORDER:
    b = CAT_BENCH[c]
    rows_cat.append([
        c, b["gmv_bench"], b["active_sku_rate"], b["ctr"], b["cvr"],
        b["organic_share"], b["repeat_30d"], b["aov"], b["refund_cap"],
        b["expiry_sens"], b["note"],
    ])
put_table(
    ws2, 1,
    ["主营品类", "冷启GMV基准_CNY", "动销SKU率基准", "主图CTR基准", "商详加购CVR基准",
     "自然搜索流量占比基准", "30天首单复购率基准", "客单价基准_CNY", "新客退款率上限基准", "效期合规敏感度", "品类特征说明"],
    rows_cat,
    fmts={2: "#,##0.00", 3: "0.0%", 4: "0.0%", 5: "0.0%", 6: "0.0%", 7: "0.0%", 8: "#,##0.00", 9: "0.0%"},
    widths=[12, 16, 14, 12, 15, 18, 17, 14, 17, 15, 52],
)
wb.save(os.path.join(ATT, "附件03_母婴各品类冷启动基准值表.xlsx"))


# ============ 4. 附件04_冷启动扶持资源池与配额规则.xlsx ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = add_title(ws, "附件04 · 双11前新入驻冷启动商家扶持资源池与配额预算规则", 8)
r = add_note(ws, r + 1, f"本批次诊断池（24家冷启商家）平台预算硬上限：¥{TOTAL_BUDGET_CAP:,.2f}（对应15席专项扶持名额），分项工具配额刚性不可串用。")
r = add_note(ws, r, "预期GMV增量公式：预期GMV增量 = 近30天GMV × 策略拉动系数 × 层级转化乘数（L1=1.10 / L2=1.00 / L3=0.80 / L4=0.00）；")
r = add_note(ws, r, "单商/总ROI口径：扶持ROI = 预期GMV增量 / 平台投入成本（投入为0不计算ROI）。")
ws.column_dimensions["A"].width = 100

ws2 = wb.create_sheet("扶持资源工具箱")
rows_tools = []
for t in TOOL_ORDER:
    info = TOOLS[t]
    rows_tools.append([
        info["code"], t, info["unit_cost"],
        info["max_slots"] if info["max_slots"] < 99 else "无上限(按规则触发)",
        info["max_budget"] if info["max_budget"] > 0 else 0.0,
        info["uplift_rate"], info["desc"],
    ])
put_table(
    ws2, 1,
    ["工具编码", "扶持工具/处置策略", "单家平台投入成本CNY", "最大配额席位", "分项预算上限CNY", "基础GMV拉动系数", "说明与适用范围"],
    rows_tools,
    fmts={3: "#,##0.00", 5: "#,##0.00", 6: "0.0%"},
    widths=[10, 24, 18, 18, 16, 15, 56],
)

ws3 = wb.create_sheet("层级乘数与溢出规则")
put_table(
    ws3, 1,
    ["规则项", "参数值", "执行说明"],
    [
        ["L1 冷启跃升层转化乘数", "1.10", "商品力与履约稳定，资源放大效应+10%"],
        ["L2 破冰孵化层转化乘数", "1.00", "标准冷启弹性系数"],
        ["L3 滞销卡点层转化乘数", "0.80", "基础动销偏弱，扶持转化折价20%（且仅合格L3可参与排队）"],
        ["L4 红线冻结层转化乘数", "0.00", "100%一票拦截，禁止一切流量券/达人坑位/视觉补贴投入"],
        ["资源队列竞争排序规则", "L1 > L2 > 合格L3 → GMV降序 → 合规分降序 → 商家ID升序", "确保稀缺冷启预算优先流向高潜力且高合规商家"],
        ["配额溢出替补规则", "搜索加权券/达人撮合满额 → 替补「爆品主图优化包」 → 仍满额则「资源候补观察（配额满）」", "替补后若优化包5席亦满，则不突破总预算上限¥42,500"],
    ],
    widths=[24, 42, 58],
)
wb.save(os.path.join(ATT, "附件04_冷启动扶持资源池与配额规则.xlsx"))


# ============ 5. 附件05_冷启动诊断任务单与规则验收标准.xlsx ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "任务单"
r = add_title(ws, "附件05 · 棉朵BloomBaby冷启动商家增长瓶颈诊断任务单与权威规则库", 6)
TASK_META = [
    ("任务背景", f"棉朵BloomBaby严选开放平台商家运营中心在双11核心周期前（基准日 {ASOF_STR}），需对新入驻 30–180 天（入驻日期 2025-05-14~2025-10-11）的 24 家母婴生态合作商家进行冷启期破冰健康诊断（观察近30天 {WINDOW_STR} 经营漏斗与合规表现）。"),
    ("诊断目标", "严格依据本附件 DIAG-01~DIAG-08 规则体系，完成：①原始漏斗指标复算与加权汇总；②冷启四层（L1/L2/L3/L4）及边界降档判定；③B1~B4 瓶颈归因与阻塞优先分/P0-P1-P2 排序；④效期/假货/授权/刷单合规红线拦截；⑤在 ¥42,500（5+5+5=15 席）预算约束下完成扶持策略分配与 ROI 测算。"),
    ("输入附件", "附件01_冷启动商家基础档案与合规台账.xlsx；附件02_冷启动30天经营与流量漏斗明细.xlsx；附件03_母婴各品类冷启动基准值表.xlsx；附件04_冷启动扶持资源池与配额规则.xlsx；附件05_冷启动诊断任务单与规则验收标准.xlsx。"),
    ("交付物要求", "deliverables/冷启动商家增长瓶颈诊断报告.xlsx，含 6 个 sheet：①商家诊断与分层明细；②分层结构汇总（含加权vs算术平均对比）；③品类基准对照与短板分析；④瓶颈归因与优先级排序；⑤合规红线与风险拦截清单；⑥扶持资源分配与ROI测算。"),
    ("数值与口径约束", "全部金额单位人民币 CNY，百分比保留 1 位小数（CTR 保留 2 位小数），GMV/AOV/投入成本/增量保留 2 位小数；分组或全池比率类指标一律采用加权口径（分子之和/分母之和），禁止误用算术平均替代加权口径。"),
]
rr = 3
for k, v in TASK_META:
    ws.cell(row=rr, column=1, value=k).font = SECT_FONT
    c = ws.cell(row=rr, column=2, value=v)
    c.alignment = WRAP_TOP
    ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=6)
    rr += 1
ws.column_dimensions["A"].width = 16
for col in "BCDEF":
    ws.column_dimensions[col].width = 24

ws2 = wb.create_sheet("DIAG规则体系")
DIAG_RULES = [
    ["DIAG-01", "诊断范围与合规计分",
     f"基准日 {ASOF_STR}，观察窗 {WINDOW_STR}（30天），覆盖入驻 30–180 天商家共 24 家（5大母婴品类），货币 CNY。在售合规分 = 100 - 近30天合规扣分合计（逐笔扣分见附件01）。",
     "全部24家"],
    ["DIAG-02", "漏斗指标复算与加权口径",
     "动销SKU率=动销SKU/上架SKU；主图CTR=点击UV/曝光UV；商详加购CVR=加购UV/商详访问UV；自然流量占比=自然搜索UV/总进店UV；30天首复购率=复购首单客户/首单客户；AOV=GMV/成交订单；新客退款率=新客退款单/新客成交单；平均访问深度=商详PV/总进店UV。分组及全池汇总必须按分子之和/分母之和加权。",
     "指标复算"],
    ["DIAG-03", "冷启四层分层判定",
     "先执行DIAG-04一票拦截转 L4 红线冻结层；非红线商家按：①L1 冷启跃升层：GMV≥¥80,000 且 动销SKU率≥65.0% 且 在售合规分≥90 且 入驻天数≥45；②L2 破冰孵化层：不满足L1（含入驻<45天被截断者），且 GMV≥¥25,000 且 动销SKU率≥40.0% 且 在售合规分≥80；③L3 滞销卡点层：其余非红线商家（含因70≤合规分<80从L2降档者）。",
     "全部24家"],
    ["DIAG-04", "合规风险与刷单识别",
     "扣分项：常规效期5分/奶粉辅食效期8分/错放6分/超时5分/授权待补10分/假货核实35分/授权缺失过期40分/刷单异常35分。刷单异常红线满足任一：①订单≥150 且 访问深度<1.35 且 新客退款率≥25.0%；②同IP集中订单占比≥20.0% 且 新客退款率≥18.0%。红线触发条件：合规分<70 OR 假货≥1 OR 授权缺失过期 OR (奶粉辅食且效期≥3) OR 效期≥5 OR 刷单异常→一票转L4冻结并拦截全部扶持。黄线警告：非红线且70≤合规分<85。",
     "风控合规"],
    ["DIAG-05", "品类基准短板瓶颈诊断",
     "与所属品类基准（附件03）对照，可并发命中：①B1 曝光不足：自然占比<基准×0.75 OR CTR<基准×0.80；②B2 转化承接差：动销率<基准×0.75 OR 加购CVR<基准×0.75；③B3 复购留存弱：30天复购<基准×0.70 OR 新客退款>基准上限×1.30；④B4 合规风险阻塞：命中红线或黄线警告（合规分<85）。",
     "瓶颈归因"],
    ["DIAG-06", "多瓶颈阻塞优先分与P0/P1/P2",
     "单项阻塞分=round(权重×严重度系数×杠杆系数, 2)。权重：B4=40, B2=25, B1=20, B3=15。严重度系数：B1/B2/B3按触发指标最大偏离率g（缺口或超限比例）：g≥50%→1.5, 35%≤g<50%→1.2, <35%→1.0；B4红线→1.5, 黄线→0.6。杠杆系数：B1(≤90天1.2 / >90天1.0), B2(1.2), B3(高频纸尿裤/奶粉/喂养1.1 / 低频玩具/出行0.8), B4(1.0)。总阻塞分=命中单项之和；首要瓶颈取最高单项分（同分优先级B4>B2>B1>B3）。分级：红线或总分≥65→P0；35≤总分<65→P1；0<总分<35→P2；0分→健康达标。",
     "排序与分级"],
    ["DIAG-07", "分层扶持策略精准匹配",
     "①L4→红线冻结整改（禁用扶持）；②L3且(GMV<¥12,000 OR 动销<25.0% OR 合规分<80)→清退淘汰预警；③其余合规可扶持池（L1/L2/合格L3）按首选意图匹配：健康达标或B1含自然流量短板→冷启搜索加权券；B1仅CTR低或B2仅CVR低或首要瓶颈为B4黄线→爆品主图优化包；B2含动销率低或首要瓶颈为B3→达人开箱撮合。",
     "策略匹配"],
    ["DIAG-08", "预算配额约束与ROI测算",
     "资源池硬上限：冷启搜索加权券5席×¥4,000=¥20,000；达人开箱撮合5坑×¥3,000=¥15,000；爆品主图优化包5包×¥1,500=¥7,500，合计总预算¥42,500（15席）。排队优先级：L1>L2>合格L3→GMV降序→合规分降序→商家ID升序。搜索券/达人满额时若主图包尚余名额则替补优化包，仍满额转「资源候补观察（配额满）」。预期GMV增量=近30天GMV×策略拉动系数(券35%/达人30%/主图18%)×层级乘数(L1 1.10 / L2 1.00 / L3 0.80)；ROI=预期GMV增量/平台投入成本。",
     "配额与ROI"],
]
put_table(ws2, 1, ["规则编号", "规则名称", "完整逻辑、公式与阈值参数", "适用对象"], DIAG_RULES, widths=[10, 22, 108, 12])

ws3 = wb.create_sheet("指标公式与分层阈值")
FORMULA_ROWS = [
    ["动销SKU率", "动销SKU数 / 上架SKU数", "百分比(0.0%)", "L1≥65.0% / L2≥40.0% / L3淘汰线<25.0%"],
    ["主图点击率(CTR)", "商品主图点击UV / 主图曝光UV", "百分比(0.00%)", "低于所属品类基准×80%触发B1"],
    ["商详加购转化率(CVR)", "商详加购UV / 商详访问UV", "百分比(0.0%)", "低于所属品类基准×75%触发B2"],
    ["自然搜索流量占比", "自然搜索进店UV / 总进店UV", "百分比(0.0%)", "低于所属品类基准×75%触发B1"],
    ["30天首单复购率", "30天内复购首单客户数 / 首单成交客户数", "百分比(0.0%)", "低于所属品类基准×70%触发B3"],
    ["客单价(AOV)", "近30天GMV / 成交订单数", "CNY(0.00)", "品类对照辅助经营参考"],
    ["新客退款率", "新客退款订单数 / 新客成交订单数", "百分比(0.0%)", "高于品类上限×130%触发B3；≥25%参与刷单红线判定"],
    ["平均访问深度", "商详总浏览PV / 总进店UV", "数值(0.00)", "订单≥150且深度<1.35且退款≥25%触发刷单红线"],
    ["在售合规分", "100 - Σ(违规单次扣分×次数)", "整数(分)", "L1≥90 / L2≥80 / 黄线[70,85) / 红线<70"],
]
put_table(ws3, 1, ["指标名称", "严格复算公式（附件01/02字段）", "展示格式", "判定阈值作用"], FORMULA_ROWS, widths=[20, 42, 14, 48])

ws4 = wb.create_sheet("瓶颈权重与优先级公式")
r4 = add_title(ws4, "瓶颈权重、严重度系数与恢复杠杆公式（DIAG-06）", 6)
r4 = add_note(ws4, r4 + 1, "指标相对偏离率 g 口径：短板指标缺口率 = (品类基准 - 实际值) / 品类基准；新客退款超限率 = (实际退款率 - 品类上限基准) / 品类上限基准；同瓶颈多指标命中取 max(g)。")
WEIGHT_ROWS = [
    ["B4 合规风险阻塞", 40, "合规分<85或命中红线", "红线=1.5 / 黄线=0.6", "固定 1.0", "60.0(红线) / 24.0(黄线)"],
    ["B2 转化承接差", 25, "动销<基准×0.75 或 CVR<基准×0.75", "max缺口g: ≥50%→1.5 / 35%~50%→1.2 / <35%→1.0", "固定 1.2", "30.0 / 36.0 / 45.0"],
    ["B1 曝光不足", 20, "自然占比<基准×0.75 或 CTR<基准×0.80", "max缺口g: ≥50%→1.5 / 35%~50%→1.2 / <35%→1.0", "入驻≤90天=1.2 / >90天=1.0", "20.0 ~ 36.0"],
    ["B3 复购留存弱", 15, "复购<基准×0.70 或 新客退款>上限×1.30", "max偏离g: ≥50%→1.5 / 35%~50%→1.2 / <35%→1.0", "高频品类=1.1 / 低频品类=0.8", "12.0 ~ 24.75"],
]
put_table(ws4, 3, ["瓶颈类别", "基础权重", "触发条件", "严重度系数规则", "恢复杠杆系数规则", "单项分可能区间"], WEIGHT_ROWS, widths=[18, 10, 32, 38, 28, 22])

ws5 = wb.create_sheet("扶持配额与验收标准")
AC_ROWS = [
    ["AC-01", "底层可复算性", "24家商家全部比率指标必须由附件02原始计数精确复算，合规分由附件01扣分明细逐笔核算。"],
    ["AC-02", "加权汇总准确性", "分层汇总与全池汇总的比率类指标必须采用分子之和/分母之和加权口径，并在交付物中对照算术平均差异。"],
    ["AC-03", "分层与边界判定", "L1/L2/L3/L4分层符合DIAG-03；须正确识别M-103(<45天截断入L2)、M-114(合规78降档L3)、M-104/122(高GMV触红线转L4)。"],
    ["AC-04", "瓶颈与排序正确", "B1~B4按所属品类基准对照触发，阻塞分与P0/P1/P2优先级严格按DIAG-06权重与系数表计算。"],
    ["AC-05", "红线一票拦截", "4家红线商家（M-104效期/M-110假货/M-116授权过期/M-122刷单）100%拦截扶持资格，投入成本=0。"],
    ["AC-06", "预算配额硬约束", "搜索券≤5席(¥20,000)、达人≤5坑(¥15,000)、主图包≤5包(¥7,500)，总投入≤¥42,500；溢出替补与候补(M-121)可审计。"],
    ["AC-07", "增量与ROI核算", "预期GMV增量与ROI按附件04公式严格复算，分工具与全批次汇总加总一致。"],
    ["AC-08", "交付物完整性", "《冷启动商家增长瓶颈诊断报告.xlsx》6个sheet齐全、结构清晰、无公式错误或禁用品牌残留。"],
]
put_table(ws5, 1, ["验收编号", "验收维度", "验收标准与必查边界"], AC_ROWS, widths=[10, 18, 92])
wb.save(os.path.join(ATT, "附件05_冷启动诊断任务单与规则验收标准.xlsx"))


# ============ 交付物：冷启动商家增长瓶颈诊断报告.xlsx（6 Sheets） ============
wb = openpyxl.Workbook()

# Sheet 1: 商家诊断与分层明细
ws1 = wb.active
ws1.title = "商家诊断与分层明细"
r = add_title(ws1, f"棉朵BloomBaby · 新入驻冷启动商家诊断与分层明细（24家，基准{ASOF_STR}，CNY）", 26)
r = add_note(ws1, r + 1, "全部指标由附件02原始计数复算；合规分由附件01扣分明细复算；规则严格依据附件05 DIAG-01~08。")
H1 = [
    "商家ID", "商家名称", "主营品类", "入驻天数", "近30天GMV_CNY",
    "动销SKU率", "主图CTR", "商详加购CVR", "自然流量占比", "30天首复购率",
    "客单价AOV", "新客退款率", "访问深度", "在售合规分", "合规标记",
    "冷启分层", "分层判定依据", "命中瓶颈清单", "首要瓶颈", "总阻塞优先分",
    "整改优先级", "匹配扶持策略", "配额分配说明", "平台投入CNY", "预期GMV增量CNY", "预期ROI",
]
D1 = []
for x in RECS:
    D1.append([
        x["mid"], x["name"], x["cat"], x["days_on"], x["gmv"],
        x["active_sku_rate"], x["ctr"], x["cvr"], x["org_share"], x["repeat_30d"],
        x["aov"], x["refund_rate"], x["visit_depth"], x["comp_score"], x["comp_flag"],
        x["tier"], x["tier_note"], x["bn_list_str"], x["primary_bn"], x["total_block_score"],
        x["rect_prio"], x["final_tool"], x["overflow_flag"], x["tool_cost"], x["gmv_uplift"],
        x["roi"] if x["roi"] is not None else "—",
    ])
put_table(
    ws1, 3, H1, D1,
    fmts={5: "#,##0.00", 6: "0.0%", 7: "0.00%", 8: "0.0%", 9: "0.0%", 10: "0.0%",
          11: "#,##0.00", 12: "0.0%", 13: "0.00", 20: "0.00", 24: "#,##0.00", 25: "#,##0.00", 26: "0.00"},
    widths=[8, 21, 11, 9, 14, 10, 9, 11, 11, 11, 10, 10, 9, 10, 10, 15, 36, 30, 18, 12, 10, 22, 24, 12, 14, 10],
)

# Sheet 2: 分层结构汇总
ws2 = wb.create_sheet("分层结构汇总")
r = add_title(ws2, "冷启商家分层结构汇总（严格加权口径 = 分子之和 / 分母之和）", 14)
r = add_note(ws2, r + 1, "注：所有比率类汇总指标均为加权汇总口径；下方附全池「加权平均 vs 简单算术平均」口径对照。")
H2 = [
    "冷启层级", "商家数", "数量占比", "GMV合计CNY", "GMV占比",
    "加权动销SKU率", "加权主图CTR", "加权加购CVR", "加权自然流量占比",
    "加权30天首复购率", "加权客单价AOV", "加权新客退款率", "平均合规分", "扶持投入CNY",
]
D2 = []
for t in TIER_ORDER:
    d = tier_agg[t]
    D2.append([
        t, d["n"], d["n"] / 24, d["gmv_sum"], d["gmv_sum"] / ALL_W["gmv_sum"],
        d["active_sku_rate"], d["ctr"], d["cvr"], d["org_share"],
        d["repeat_30d"], d["aov"], d["refund_rate"], d["avg_comp_score"], d["cost_sum"],
    ])
D2.append([
    "全池合计(加权)", ALL_W["n"], 1.0, ALL_W["gmv_sum"], 1.0,
    ALL_W["active_sku_rate"], ALL_W["ctr"], ALL_W["cvr"], ALL_W["org_share"],
    ALL_W["repeat_30d"], ALL_W["aov"], ALL_W["refund_rate"], ALL_W["avg_comp_score"], ALL_W["cost_sum"],
])
next_r = put_table(
    ws2, 3, H2, D2,
    fmts={3: "0.0%", 4: "#,##0.00", 5: "0.0%", 6: "0.0%", 7: "0.00%", 8: "0.0%", 9: "0.0%",
          10: "0.0%", 11: "#,##0.00", 12: "0.0%", 13: "0.0", 14: "#,##0.00"},
    widths=[18, 8, 10, 15, 10, 13, 12, 12, 15, 15, 13, 13, 11, 14],
)
ws2.cell(row=next_r + 2, column=1, value="口径审计对照：全池加权口径 vs 商家简单算术平均").font = SECT_FONT
COMP_ROWS = [
    ["动销SKU率", ALL_W["active_sku_rate"], ALL_SIMPLE["active_sku_rate"], ALL_W["active_sku_rate"] - ALL_SIMPLE["active_sku_rate"], "长尾铺货大店如M-109拉低加权值"],
    ["主图点击率(CTR)", ALL_W["ctr"], ALL_SIMPLE["ctr"], ALL_W["ctr"] - ALL_SIMPLE["ctr"], "高曝光L1商家拉高加权CTR"],
    ["商详加购CVR", ALL_W["cvr"], ALL_SIMPLE["cvr"], ALL_W["cvr"] - ALL_SIMPLE["cvr"], "头部流量店铺承接优势推升加权CVR"],
    ["自然搜索流量占比", ALL_W["org_share"], ALL_SIMPLE["org_share"], ALL_W["org_share"] - ALL_SIMPLE["org_share"], "受总进店UV规模权重影响"],
    ["30天首单复购率", ALL_W["repeat_30d"], ALL_SIMPLE["repeat_30d"], ALL_W["repeat_30d"] - ALL_SIMPLE["repeat_30d"], "高频纸尿裤/奶粉高单量商家拉高加权复购"],
    ["新客退款率", ALL_W["refund_rate"], ALL_SIMPLE["refund_rate"], ALL_W["refund_rate"] - ALL_SIMPLE["refund_rate"], "M-122高单量刷单高退拉升全池加权退款"],
]
put_table(
    ws2, next_r + 3,
    ["比率指标", "严格加权口径(权威)", "简单算术平均(参考对照)", "口径偏差(加权-算术)", "偏差成因解读"],
    COMP_ROWS,
    fmts={2: "0.00%", 3: "0.00%", 4: "+0.00%;-0.00%;0.00%"},
    widths=[18, 18, 20, 20, 48],
)

# Sheet 3: 品类基准对照与短板分析
ws3 = wb.create_sheet("品类基准对照与短板分析")
r = add_title(ws3, "五品类加权经营表现 vs 冷启动基准对照及短板分布", 15)
H3 = [
    "主营品类", "商家数", "GMV合计CNY", "加权动销 vs 基准", "加权CTR vs 基准",
    "加权CVR vs 基准", "加权自然占比 vs 基准", "加权复购 vs 基准", "加权退款 vs 上限",
    "加权AOV_CNY", "B1曝光短板数", "B2转化短板数", "B3复购短板数", "B4合规阻塞数",
]
D3 = []
for c in CAT_ORDER:
    d = cat_agg[c]
    b = CAT_BENCH[c]
    D3.append([
        c, d["n"], d["gmv_sum"],
        f"{d['active_sku_rate']*100:.1f}% / {b['active_sku_rate']*100:.1f}%",
        f"{d['ctr']*100:.2f}% / {b['ctr']*100:.2f}%",
        f"{d['cvr']*100:.1f}% / {b['cvr']*100:.1f}%",
        f"{d['org_share']*100:.1f}% / {b['organic_share']*100:.1f}%",
        f"{d['repeat_30d']*100:.1f}% / {b['repeat_30d']*100:.1f}%",
        f"{d['refund_rate']*100:.1f}% / ≤{b['refund_cap']*100:.1f}%",
        d["aov"], d["b1_cnt"], d["b2_cnt"], d["b3_cnt"], d["b4_cnt"],
    ])
put_table(
    ws3, 3, H3, D3,
    fmts={3: "#,##0.00", 10: "#,##0.00"},
    widths=[12, 8, 15, 16, 17, 16, 19, 17, 17, 12, 12, 12, 12, 12],
)

# Sheet 4: 瓶颈归因与优先级排序
ws4 = wb.create_sheet("瓶颈归因与优先级排序")
r = add_title(ws4, "24家冷启动商家瓶颈阻塞分计算与P0/P1/P2整改排序", 13)
PRIO_ORD = {"P0": 1, "P1": 2, "P2": 3, "健康达标": 4}
sorted_bn = sorted(RECS, key=lambda x: (PRIO_ORD[x["rect_prio"]], -x["total_block_score"], -x["gmv"]))
H4 = [
    "整改排序", "整改优先级", "商家ID", "商家名称", "冷启分层",
    "B4合规分(40)", "B2转化分(25)", "B1曝光分(20)", "B3复购分(15)",
    "总阻塞优先分", "首要瓶颈", "具体短板触发依据", "匹配处置/扶持动作",
]
D4 = []
for idx, x in enumerate(sorted_bn, 1):
    D4.append([
        idx, x["rect_prio"], x["mid"], x["name"], x["tier"],
        x["bn_scores"].get("B4 合规风险阻塞", 0.0),
        x["bn_scores"].get("B2 转化承接差", 0.0),
        x["bn_scores"].get("B1 曝光不足", 0.0),
        x["bn_scores"].get("B3 复购留存弱", 0.0),
        x["total_block_score"], x["primary_bn"],
        " | ".join(f"{k}: {v}" for k, v in x["bn_details"].items()) if x["bn_details"] else "各项核心指标均达品类冷启基准",
        x["final_tool"],
    ])
nr4 = put_table(
    ws4, 3, H4, D4,
    fmts={6: "0.00", 7: "0.00", 8: "0.00", 9: "0.00", 10: "0.00"},
    widths=[9, 10, 9, 21, 15, 12, 12, 12, 12, 12, 18, 54, 22],
)
ws4.cell(row=nr4 + 2, column=1, value="瓶颈命中频次与优先级分布").font = SECT_FONT
put_table(
    ws4, nr4 + 3,
    ["维度", "类别", "商家数", "占总池比(分母=24)"],
    [[("瓶颈命中(可并发)" if k in BN_KEYS else "整改优先级"), k, v, v / 24]
     for k, v in list(bn_freq.items()) + list(prio_freq.items())],
    fmts={4: "0.0%"},
    widths=[18, 20, 10, 18],
)

# Sheet 5: 合规红线与风险拦截清单
ws5 = wb.create_sheet("合规红线与风险拦截清单")
r = add_title(ws5, "冷启动合规红线一票拦截与黄线预警审计清单（含L4冻结与L3降档）", 12)
risk_recs = [x for x in RECS if x["is_red"] or x["is_yellow"] or x["comp_score"] < 85]
H5 = [
    "商家ID", "商家名称", "主营品类", "近30天GMV_CNY", "在售合规分",
    "风险级别", "冷启分层结果", "效期投诉数", "假货核实数", "授权链状态",
    "刷单异常判定", "拦截与整改指令",
]
D5 = []
for x in risk_recs:
    D5.append([
        x["mid"], x["name"], x["cat"], x["gmv"], x["comp_score"],
        x["comp_flag"], x["tier"], x["exp_cnt"], x["fake_hits"], x["auth_st"],
        f"是（深度{x['visit_depth']},新客退{x['refund_rate']*100:.1f}%,同IP{x['same_ip_rate']*100:.1f}%）" if x["brush_flag"] else "否",
        ("一票冻结，拦截全部扶持，7日内整改复核：" + "；".join(x["red_reasons"])) if x["is_red"]
        else (f"合规黄线/降档（{x['comp_score']}分）：{x['tier_note']}，整改闭环后方放开高阶流量券"),
    ])
put_table(
    ws5, 3, H5, D5,
    fmts={4: "#,##0.00"},
    widths=[9, 21, 12, 14, 10, 10, 15, 11, 11, 12, 34, 48],
)

# Sheet 6: 扶持资源分配与ROI测算
ws6 = wb.create_sheet("扶持资源分配与ROI测算")
r = add_title(ws6, "平台冷启扶持资源池分配汇总、预算约束核查与ROI测算", 10)
H6 = ["策略/处置类别", "工具编码", "分配商家数", "配额上限", "平台投入CNY", "分项预算上限CNY", "预期GMV增量CNY", "预期ROI", "入围商家ID清单"]
D6 = []
for t in TOOL_ORDER:
    ta = tool_agg[t]
    D6.append([
        t, TOOLS[t]["code"], ta["n"], ta["max_slots"], ta["cost"],
        ta["max_budget"] if ta["max_budget"] > 0 else "—",
        ta["uplift"], ta["roi"] if ta["roi"] is not None else "—",
        "、".join(ta["ids"]),
    ])
D6.append([
    "全池合计", "—", 24, f"扶持上限{TOTAL_SLOTS_CAP}席", TOTAL_COST, TOTAL_BUDGET_CAP,
    TOTAL_UPLIFT, TOTAL_ROI, "含15家扶持+1候补+4预警+4冻结",
])
nr6 = put_table(
    ws6, 3, H6, D6,
    fmts={5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "0.00"},
    widths=[24, 10, 10, 14, 14, 16, 16, 10, 40],
)

ws6.cell(row=nr6 + 2, column=1, value="资源池竞争排序与配额溢出明细（16家合格候选商家）").font = SECT_FONT
H6B = ["排队顺位", "商家ID", "商家名称", "冷启分层", "近30天GMV_CNY", "合规分", "首选需求策略", "最终分配策略", "分配说明", "投入CNY", "预期GMV增量CNY", "单商ROI"]
D6B = [
    [x["alloc_rank"], x["mid"], x["name"], x["tier"], x["gmv"], x["comp_score"],
     x["desired_tool"], x["final_tool"], x["overflow_flag"], x["tool_cost"], x["gmv_uplift"],
     x["roi"] if x["roi"] is not None else "—"]
    for x in pool_candidates
]
put_table(
    ws6, nr6 + 3, H6B, D6B,
    fmts={5: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00", 12: "0.00"},
    widths=[9, 9, 21, 15, 14, 8, 18, 22, 28, 11, 15, 9],
)

wb.save(os.path.join(DEL, "冷启动商家增长瓶颈诊断报告.xlsx"))

# ============ 输出 stats.json ============
stats = {
    "scenario": {
        "brand": "棉朵BloomBaby",
        "platform": "棉朵BloomBaby严选开放平台",
        "center": "棉朵BloomBaby商家运营中心",
        "context": "双11前新入驻冷启动商家（入驻30-180天）破冰增长瓶颈诊断",
        "asof": ASOF_STR,
        "window": WINDOW_STR,
        "currency": "CNY",
        "merchant_count": len(RECS),
    },
    "pool_weighted": {
        "gmv_sum": ALL_W["gmv_sum"],
        "active_sku_rate_pct": r1(ALL_W["active_sku_rate"] * 100),
        "ctr_pct": r2(ALL_W["ctr"] * 100),
        "cvr_pct": r1(ALL_W["cvr"] * 100),
        "org_share_pct": r1(ALL_W["org_share"] * 100),
        "repeat_30d_pct": r1(ALL_W["repeat_30d"] * 100),
        "aov": ALL_W["aov"],
        "refund_rate_pct": r1(ALL_W["refund_rate"] * 100),
        "avg_comp_score": ALL_W["avg_comp_score"],
    },
    "pool_simple_avg": {
        "active_sku_rate_pct": r1(ALL_SIMPLE["active_sku_rate"] * 100),
        "ctr_pct": r2(ALL_SIMPLE["ctr"] * 100),
        "cvr_pct": r1(ALL_SIMPLE["cvr"] * 100),
        "org_share_pct": r1(ALL_SIMPLE["org_share"] * 100),
        "repeat_30d_pct": r1(ALL_SIMPLE["repeat_30d"] * 100),
        "aov": ALL_SIMPLE["aov"],
        "refund_rate_pct": r1(ALL_SIMPLE["refund_rate"] * 100),
    },
    "tier_summary": {
        t: {
            "n": tier_agg[t]["n"],
            "ids": [x["mid"] for x in RECS if x["tier"] == t],
            "gmv_sum": tier_agg[t]["gmv_sum"],
            "gmv_share_pct": r1(tier_agg[t]["gmv_sum"] / ALL_W["gmv_sum"] * 100),
            "active_sku_rate_pct": r1(tier_agg[t]["active_sku_rate"] * 100),
            "ctr_pct": r2(tier_agg[t]["ctr"] * 100),
            "cvr_pct": r1(tier_agg[t]["cvr"] * 100),
            "org_share_pct": r1(tier_agg[t]["org_share"] * 100),
            "repeat_30d_pct": r1(tier_agg[t]["repeat_30d"] * 100),
            "aov": tier_agg[t]["aov"],
            "refund_rate_pct": r1(tier_agg[t]["refund_rate"] * 100),
            "avg_comp_score": tier_agg[t]["avg_comp_score"],
            "cost_sum": tier_agg[t]["cost_sum"],
            "uplift_sum": tier_agg[t]["uplift_sum"],
        }
        for t in TIER_ORDER
    },
    "category_summary": {
        c: {
            "n": cat_agg[c]["n"],
            "gmv_sum": cat_agg[c]["gmv_sum"],
            "active_sku_rate_pct": r1(cat_agg[c]["active_sku_rate"] * 100),
            "ctr_pct": r2(cat_agg[c]["ctr"] * 100),
            "cvr_pct": r1(cat_agg[c]["cvr"] * 100),
            "org_share_pct": r1(cat_agg[c]["org_share"] * 100),
            "repeat_30d_pct": r1(cat_agg[c]["repeat_30d"] * 100),
            "aov": cat_agg[c]["aov"],
            "refund_rate_pct": r1(cat_agg[c]["refund_rate"] * 100),
            "b1_cnt": cat_agg[c]["b1_cnt"],
            "b2_cnt": cat_agg[c]["b2_cnt"],
            "b3_cnt": cat_agg[c]["b3_cnt"],
            "b4_cnt": cat_agg[c]["b4_cnt"],
        }
        for c in CAT_ORDER
    },
    "bottleneck_freq": bn_freq,
    "primary_bottleneck_freq": primary_bn_freq,
    "priority_freq": prio_freq,
    "priority_top5": [
        {
            "mid": x["mid"], "name": x["name"], "tier": x["tier"],
            "rect_prio": x["rect_prio"], "total_block_score": x["total_block_score"],
            "primary_bn": x["primary_bn"], "final_tool": x["final_tool"],
        }
        for x in sorted_bn[:5]
    ],
    "compliance": {
        "red_count": sum(1 for x in RECS if x["is_red"]),
        "red_ids": [x["mid"] for x in RECS if x["is_red"]],
        "yellow_count": sum(1 for x in RECS if x["is_yellow"]),
        "yellow_ids": [x["mid"] for x in RECS if x["is_yellow"]],
        "l3_downgrade_ids": [x["mid"] for x in RECS if x["tier"] == "L3 滞销卡点层" and x["gmv"] >= 25000],
        "l2_days_cap_ids": [x["mid"] for x in RECS if x["days_on"] < 45 and x["gmv"] >= 80000],
    },
    "allocation": {
        "budget_cap": TOTAL_BUDGET_CAP,
        "slots_cap": TOTAL_SLOTS_CAP,
        "funded_count": sum(1 for x in RECS if x["tool_cost"] > 0),
        "total_cost": TOTAL_COST,
        "total_uplift": TOTAL_UPLIFT,
        "total_roi": TOTAL_ROI,
        "by_tool": tool_agg,
        "overflow_substitutes": [x["mid"] for x in RECS if "溢出替补" in x["overflow_flag"]],
        "waitlisted": [x["mid"] for x in RECS if x["final_tool"] == "资源候补观察（配额满）"],
    },
    "merchants": [
        {
            "mid": x["mid"], "name": x["name"], "cat": x["cat"], "days_on": x["days_on"],
            "gmv": x["gmv"], "comp_score": x["comp_score"], "tier": x["tier"],
            "active_sku_pct": r1(x["active_sku_rate"] * 100),
            "ctr_pct": r2(x["ctr"] * 100),
            "cvr_pct": r1(x["cvr"] * 100),
            "org_pct": r1(x["org_share"] * 100),
            "rep_pct": r1(x["repeat_30d"] * 100),
            "aov": x["aov"],
            "ref_pct": r1(x["refund_rate"] * 100),
            "visit_depth": x["visit_depth"],
            "bn_scores": x["bn_scores"],
            "primary_bn": x["primary_bn"],
            "total_block_score": x["total_block_score"],
            "rect_prio": x["rect_prio"],
            "desired_tool": x["desired_tool"],
            "final_tool": x["final_tool"],
            "overflow_flag": x["overflow_flag"],
            "tool_cost": x["tool_cost"],
            "gmv_uplift": x["gmv_uplift"],
            "roi": x["roi"],
        }
        for x in RECS
    ],
}

with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("attachments:", sorted(os.listdir(ATT)))
print("deliverables:", sorted(os.listdir(DEL)))
print("stats saved ->", os.path.join(TMP, "stats.json"))
print("Tier counts:", {t: tier_agg[t]["n"] for t in TIER_ORDER})
print("Prio counts:", prio_freq)
print("Allocation:", {k: (v["n"], v["cost"], v["uplift"], v["roi"]) for k, v in tool_agg.items()})
print("Total GMV:", ALL_W["gmv_sum"], "| Cost:", TOTAL_COST, "| Uplift:", TOTAL_UPLIFT, "| ROI:", TOTAL_ROI)
