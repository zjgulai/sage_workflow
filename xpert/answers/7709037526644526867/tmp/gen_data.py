#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037526644526867 直播策划与排品工作流 > 核验直播价格库存（P1，meta_hit=true）
场景：棉朵BloomBaby 国内天猫旗舰店 + 抖音品牌自播「双12大促首播场次 LIVE-CN1212-01」开播前配置草稿核验。
基准时间：2025-12-08 17:00（CST，20:00 开播前 3 小时），纯人民币 CNY 口径。
差异化说明：
  - 区别于参考包 TikTok US 双11返场（USD/海外仓）；
  - 区别于同波 T1（抖音日常4h双循环排品）与 T3（抖音头部达人双12专场排品）。
输入：
  - 附件01_直播价格库存核验规则.xlsx（规则 VP-01~VP-09、渠道费率与毛利/限购阈值）
  - 附件02_双12直播链接配置草稿.xlsx（26条链接配置草稿 LK-01~LK-26）
  - 附件03_三仓物理库存与调拨台账.xlsx（26主品+6赠品=32 SKU，杭州总仓/华南仓/华北仓物理库存、三类扣减、在途、调拨状态、COGS、快递费）
  - 附件04_促销券池与30天价保红线.xlsx（跨店满减/店铺券/主播红包规则 + 26条链接近30天双11最低价保红线与在保/预估单量）
  - 附件05_任务单与验收标准.xlsx（任务背景、AC-01~AC-08验收标准、VP-01~VP-09公式速查表）
产出：
  - deliverables/双12直播价格库存核验与修正配置表.xlsx（6表可审计台账）
  - tmp/stats.json（全量自洽统计口径）
"""
import json
import os
import sys
from decimal import Decimal, ROUND_HALF_UP, ROUND_CEILING

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from xlsx_common import autowidth, style_header, wrap_all, write_title

BASE = os.path.join(ROOT, "answers", "7709037526644526867")
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF_TIME = "2025-12-08 17:00"
LIVE_START = "2025-12-08 20:00"
EVENT_ID = "LIVE-CN1212-01"

# ============ 数值舍入助手（精确至分） ============
CENT = Decimal("0.01")


def D(v):
    return Decimal(str(v))


def r2(v):
    return float(D(v).quantize(CENT, rounding=ROUND_HALF_UP))


def ceil2(v):
    return float(D(v).quantize(CENT, rounding=ROUND_CEILING))


# ============ 规则常量（VP-01 ~ VP-09，与附件01/04/05一致） ============
CHANNEL_FEE = {
    "TM": D("0.05"),  # 天猫旗舰店平台扣点+佣金 5.0%
    "DY": D("0.02"),  # 抖音品牌自播技术服务费 2.0%
}
CHANNEL_NAME = {
    "TM": "天猫旗舰店",
    "DY": "抖音自播",
}
CROSS_RATE = {
    "TM": D("50") / D("300"),  # 每满300减50凑单分摊上限 16.67%
    "DY": D("30") / D("200"),  # 每满200减30凑单分摊上限 15.00%
}
SHOP_TIERS = [
    (799, 100, "DP-799（满799减100）"),
    (399, 50, "DP-399（满399减50）"),
    (199, 25, "DP-199（满199减25）"),
    (99, 10, "DP-99（满99减10）"),
]
HB_MAP = {
    "无": 0,
    "HB-10": 10,
    "HB-15": 15,
    "HB-20": 20,
}
MARGIN_FLOOR = {
    "引流款": D("0.05"),
    "常规款": D("0.15"),
}

# ============ 1. SKU 三仓物理库存与成本台账（附件03，32 SKU：26主品 + 6赠品） ============
# (sku, name, role_type, status, cogs, ship_fee, hz, sc, nc, safety_lock, ch_lock, defect, in_transit, transfer_status, note)
SKUS_RAW = [
    # 26 主品 SKU
    ("FW-80",     "婴儿湿巾80抽",         "主品", "已上架",  5.00,  5.00, 4800, 2600, 2100, 500, 350, 150, 400, "单仓直发48h可达", "日常高频引流消耗品"),
    ("BF-150",    "防胀气奶瓶150ml",      "主品", "已上架", 11.00,  5.00, 1200,  650,  550, 150, 100,  50, 200, "三仓齐备现货",     "新生儿喂养主力单品"),
    ("NB-DB01",   "纸尿裤日用NB",         "主品", "已上架", 28.00, 10.00, 3800, 2100, 1700, 500, 400, 100, 600, "三仓齐备现货",     "3箱装需≥6000件满足2000套"),
    ("NB-Pull",   "拉拉裤NB",             "主品", "已上架", 36.00,  8.00, 2400, 1300, 1100, 300, 220,  80, 300, "三仓齐备现货",     "2箱装需≥4000件满足2000套"),
    ("BB-1000",   "轻便婴儿车",           "主品", "已上架",398.00, 22.00,  260,  140,  120,  35,  25,  10,  80, "三仓齐备现货",     "高客单大件爆品"),
    ("CS-200",    "提篮式安全座椅",       "主品", "已上架",268.00, 18.00,  220,  110,  110,  30,  20,  10,  50, "三仓齐备现货",     "安全出行核心主推"),
    ("FM-02",     "辅食料理机",           "主品", "已上架",108.00, 10.00,  280,  150,  130,  40,  30,  10,  60, "三仓齐备现货",     "厨房喂养电器的爆品"),
    ("TP-02",     "婴儿体温计额温枪",     "主品", "已上架", 33.00,  5.00,  380,  200,  160,  60,  40,  20,  90, "三仓齐备现货",     "二类医疗器械备案"),
    ("CM-90",     "护脊婴儿床垫90×190",   "主品", "已上架",168.00, 20.00,  160,   80,   60,  50,  40,  10, 300, "跨仓调拨未达标需72h", "在途300件未质检入库，不可计入可售"),
    ("FP-02",     "婴儿米粉原味250g",     "主品", "已上架", 18.00,  5.00, 1100,  550,  450, 150, 100,  50, 200, "三仓齐备现货",     "辅食高频复购单品"),
    ("NP-F1",     "进口婴儿配方奶粉1段900g","主品","已上架",215.00,  8.00,  260,  140,  120,  40,  30,  10, 120, "三仓齐备现货",     "高客单刚需低毛利品"),
    ("SC-250",    "吸管杯250ml",          "主品", "已上架", 17.00,  5.00,  500,  260,  220,  80,  50,  20, 100, "单仓直发48h可达", "引流款学饮杯"),
    ("BB-1100",   "双人折叠婴儿车",       "主品", "已上架",612.00, 28.00,  130,   40,   30,  20,  15,   5,  60, "跨仓调拨未达标需72h", "华南华北未齐备，仅杭州主仓发全国需72h"),
    ("BS-4P",     "婴儿床品4件套",        "主品", "已上架", 52.00,  8.00,  240,   90,   70,  40,  30,  10, 110, "跨仓调拨未达标需72h", "棉纺织品补调在途，需72h发货"),
    ("CM-50",     "护臀膏50ml",           "主品", "已上架",  7.50,  5.00,  420,  220,  180,  80,  60,  30, 100, "三仓齐备现货",     "洗护引流单品"),
    ("HT-01",     "婴儿背带",             "主品", "已上架", 45.00,  6.00,  110,   50,   40,  30,  20,  10,  40, "单仓直发48h可达", "库存紧张≤200件"),
    ("TK-100",    "早教积木100pcs",       "主品", "已上架", 29.00,  6.00,  340,  180,  160,  70,  50,  20,  80, "三仓齐备现货",     "益智玩具主推品"),
    ("MP-60",     "隔尿床笠60×80",        "主品", "已上架", 12.00,  5.00,  300,  160,  140,  60,  40,  20,  50, "单仓直发48h可达", "引流款家居件"),
    ("MB-300",    "新生儿提篮",           "主品", "已上架",198.00, 15.00,  170,   90,   80,  40,  30,  10,  30, "三仓齐备现货",     "出行中大件"),
    ("NB-DB02",   "纸尿裤夜用NB+",        "主品", "已上架", 33.00,  8.00, 1100,  600,  500, 200, 150,  50, 200, "三仓齐备现货",     "夜用囤货2箱装"),
    ("BF-250",    "防胀气奶瓶250ml",      "主品", "已上架", 13.00,  5.00,  800,  420,  360, 130, 100,  50, 150, "三仓齐备现货",     "喂养2支组合装"),
    ("PT-03",     "恒温水壶1.5L",         "主品", "已上架", 38.00,  7.00,  260,  140,  120,  50,  35,  15,  60, "三仓齐备现货",     "喂养小家电"),
    ("SW-01",     "防惊跳睡袋",           "主品", "已上架", 38.00,  6.00,  200,  100,   90,  40,  30,  10,  40, "单仓直发48h可达", "冬季睡眠主力款"),
    ("BS-300",    "二类婴儿洗发沐浴",     "主品", "已上架", 10.00,  5.00,  850,  450,  380, 140, 100,  40, 160, "三仓齐备现货",     "洗护2瓶囤货装"),
    ("NP-01",     "婴儿床围护栏",         "主品", "已上架", 58.00, 10.00,  210,  100,   80,  50,  35,  15,  90, "跨仓调拨未达标需72h", "需72h发，草稿已合规配置"),
    ("CM-Winter", "加厚连体睡衣NB",       "主品", "已上架", 24.00,  5.00,  320,  170,  140,  60,  35,  15,  50, "单仓直发48h可达", "冬季引流款服饰"),
    # 6 赠品 SKU（独立赠品池，无跨链接争夺）
    ("GF-01",     "婴儿便携柔纸巾20抽",   "赠品", "已上架",  4.50,  0.00,  130,   60,   50,  30,  20,  10, 500, "三仓齐备现货",     "买赠1:1绑定LK-03；可用仅180件，在途500件未入库"),
    ("GF-02",     "硅胶感温软勺",         "赠品", "已上架",  3.50,  0.00,  400,  200,  150,  80,  50,  20, 100, "三仓齐备现货",     "绑定LK-02，库存充足"),
    ("GF-03",     "新生儿纯棉口水巾",     "赠品", "已上架",  6.00,  0.00,  140,   50,   50,  30,  20,  10, 300, "三仓齐备现货",     "买赠1:2绑定LK-04；可用仅180件（最高90套）"),
    ("GF-04",     "洗护出行体验礼盒",     "赠品", "已上架", 12.00,  0.00,  320,  160,  140,  60,  40,  20,  80, "三仓齐备现货",     "绑定LK-10，高成本赠品拉低毛利"),
    ("GF-05",     "推车透气冰丝凉席",     "赠品", "已下架停售",18.00,0.00,  20,   10,    0,   0,   0,  30,   0, "三仓齐备现货",     "季节性已下架停售且余货均为残次，可用0"),
    ("GF-06",     "恒温奶瓶保温套",       "赠品", "待上架",  8.00,  0.00,  180,   60,   60,  20,  10,  10,  50, "三仓齐备现货",     "系统处于待上架状态，真实可用260件"),
]

SKU_MAP = {}
for row in SKUS_RAW:
    sku, name, rtype, status, cogs, ship_fee, hz, sc, nc, slock, clock, defect, transit, tstat, note = row
    phys = hz + sc + nc
    sellable = max(0, phys - slock - clock - defect)
    SKU_MAP[sku] = {
        "sku": sku,
        "name": name,
        "role_type": rtype,
        "status": status,
        "cogs": cogs,
        "ship_fee": ship_fee,
        "hz": hz,
        "sc": sc,
        "nc": nc,
        "phys": phys,
        "safety_lock": slock,
        "ch_lock": clock,
        "defect": defect,
        "in_transit": transit,
        "sellable": sellable,
        "transfer_status": tstat,
        "note": note,
    }

# ============ 2. 26 条直播链接配置草稿（附件02）+ 30天价保红线与单量（附件04） ============
# (lid, ch, slot, role, title, main_sku, main_qty, list_p, draft_p,
#  allow_cross, allow_shop, hb_tier, rep_stock, gift_sku, gift_qty, limit_qty, sla_ship, operator,
#  min_30d, protected_orders, est_orders)
LINKS_RAW = [
    # --- P0 阻断开播（10条：LK-01 ~ LK-10） ---
    ("LK-01", "DY", 1, "引流款", "【福利秒杀】婴儿湿巾80抽×5大包",          "FW-80",     5,  79.00,  39.90,
     False, False, "HB-10", 1200, "无",    0,  5, "48h发货", "林悦",  32.90, 1200, 800),
    ("LK-02", "TM", 1, "引流款", "【新生儿专享】防胀气奶瓶150ml+赠硅胶软勺","BF-150",    1,  49.00,  29.90,
     True,  False, "HB-10",  500, "GF-02", 1,  1, "48h发货", "陈思",  23.90,  650, 350),
    ("LK-03", "TM", 2, "常规款", "纸尿裤日用NB 3箱囤货装+赠便携柔纸巾",     "NB-DB01",   3, 239.00, 209.00,
     False, False, "HB-10", 1500, "GF-01", 1,  2, "48h发货", "陈思", 189.00,  380, 160),
    ("LK-04", "DY", 2, "常规款", "拉拉裤NB 2箱装+赠纯棉口水巾×2条",         "NB-Pull",   2, 199.00, 169.00,
     False, False, "HB-10",  800, "GF-03", 2, 99, "48h发货", "林悦", 149.00,  290,  85),
    ("LK-05", "TM", 3, "常规款", "【双12镇店爆品】轻便折叠婴儿车 BB-1000",  "BB-1000",   1, 999.00, 899.00,
     True,  True,  "HB-20",  400, "无",    0,  2, "48h发货", "陈思", 799.00,  240, 180),
    ("LK-06", "DY", 3, "常规款", "提篮式安全座椅 CS-200（0-15个月）",      "CS-200",    1, 699.00, 399.00,
     True,  True,  "HB-15",  300, "无",    0,  2, "48h发货", "林悦", 499.00,  110, 120),
    ("LK-07", "TM", 4, "常规款", "辅食料理机 FM-02+赠推车冰丝凉席",         "FM-02",     1, 299.00, 249.00,
     False, False, "HB-15",  350, "GF-05", 1,  2, "48h发货", "周晨", 219.00,  150, 110),
    ("LK-08", "DY", 4, "常规款", "婴儿额温枪 TP-02+赠奶瓶保温套",           "TP-02",     1,  99.00,  79.00,
     False, False, "无",     300, "GF-06", 1,  2, "48h发货", "林悦",  69.00,  220, 180),
    ("LK-09", "TM", 5, "常规款", "护脊婴儿床垫90×190 CM-90",               "CM-90",     1, 459.00, 399.00,
     True,  True,  "无",     450, "无",    0,  3, "48h发货", "周晨", 349.00,   85,  90),
    ("LK-10", "DY", 5, "引流款", "【拉新加购】婴儿米粉250g×2盒+赠洗护礼盒","FP-02",     2,  79.80,  59.00,
     False, False, "HB-10",  400, "GF-04", 1,  1, "48h发货", "赵敏",  49.00,  310, 280),

    # --- P1 修正上架（7条：LK-11 ~ LK-17） ---
    ("LK-11", "TM", 6, "常规款", "进口婴儿配方奶粉1段900g NP-F1",          "NP-F1",     1, 329.00, 289.00,
     False, True,  "HB-10",  320, "无",    0,  3, "48h发货", "周晨", 249.00,  190, 150),
    ("LK-12", "DY", 6, "引流款", "吸管杯250ml SC-250（防呛重力球）",       "SC-250",    1,  45.00,  33.00,
     False, False, "HB-10",  600, "无",    0,  1, "48h发货", "赵敏",  22.90,  420, 300),
    ("LK-13", "TM", 7, "常规款", "双人折叠婴儿车 BB-1100（二胎出行）",     "BB-1100",   1,1399.00,1199.00,
     False, True,  "无",     150, "无",    0,  2, "48h发货", "陈思",1049.00,   45,  55),
    ("LK-14", "DY", 7, "常规款", "婴儿床品4件套 BS-4P（A类纯棉）",         "BS-4P",     1, 159.00, 129.00,
     False, False, "无",     280, "无",    0, 99, "48h发货", "赵敏", 119.00,  130, 120),
    ("LK-15", "TM", 8, "引流款", "婴儿护臀膏50ml CM-50（泛醇修护）",       "CM-50",     1,  29.90,  16.90,
     False, False, "无",     500, "无",    0, 99, "48h发货", "周晨",  15.90,  560, 400),
    ("LK-16", "DY", 8, "常规款", "多功能婴儿背带 HT-01（四季透气款）",     "HT-01",     1, 119.00,  99.00,
     False, False, "无",     120, "无",    0,  0, "48h发货", "林悦",  89.00,   95,  80),
    ("LK-17", "TM", 9, "常规款", "早教益智积木100pcs TK-100",              "TK-100",    1,  89.00,  69.90,
     False, False, "无",       0, "无",    0,  3, "48h发货", "陈思",  65.00,  180, 160),

    # --- 正常通过（9条：LK-18 ~ LK-26） ---
    ("LK-18", "DY", 9, "引流款", "隔尿床笠60×80 MP-60（防水透气）",        "MP-60",     1,  39.00,  29.90,
     False, False, "无",     400, "无",    0,  1, "48h发货", "赵敏",  28.00,  340, 260),
    ("LK-19", "TM",10, "常规款", "新生儿安全提篮 MB-300（车载睡篮）",     "MB-300",    1, 499.00, 449.00,
     False, True,  "无",     220, "无",    0,  3, "48h发货", "周晨", 389.00,   90,  85),
    ("LK-20", "DY",10, "常规款", "纸尿裤夜用NB+ 2箱整箱装",                "NB-DB02",   2, 179.00, 158.00,
     False, False, "HB-10",  750, "无",    0,  3, "48h发货", "林悦", 145.00,  410, 320),
    ("LK-21", "TM",11, "常规款", "防胀气奶瓶250ml 2支礼盒装",              "BF-250",    2,  79.80,  59.80,
     False, False, "无",     500, "无",    0,  3, "48h发货", "陈思",  55.00,  270, 210),
    ("LK-22", "DY",11, "常规款", "智能恒温水壶1.5L PT-03（72h恒温）",      "PT-03",     1, 109.00,  89.00,
     False, False, "HB-10",  360, "无",    0,  3, "48h发货", "赵敏",  79.00,  160, 140),
    ("LK-23", "TM",12, "常规款", "分腿防惊跳睡袋 SW-01（恒温夹棉）",       "SW-01",     1, 109.00,  89.00,
     False, False, "无",     250, "无",    0,  3, "48h发货", "周晨",  85.00,  140, 110),
    ("LK-24", "DY",12, "常规款", "二类婴儿洗发沐浴露 2瓶家庭装",           "BS-300",    2,  69.80,  56.00,
     False, False, "无",     600, "无",    0,  3, "48h发货", "林悦",  52.00,  390, 290),
    ("LK-25", "TM",13, "常规款", "婴儿床围防撞护栏 NP-01（1.8米单面）",    "NP-01",     1, 159.00, 129.00,
     False, True,  "无",     240, "无",    0,  3, "72h发货", "陈思", 115.00,   95,  80),
    ("LK-26", "DY",13, "引流款", "加厚保暖连体睡衣NB CM-Winter",           "CM-Winter", 1,  59.00,  49.00,
     False, False, "HB-10",  400, "无",    0,  1, "48h发货", "赵敏",  38.00,  260, 220),
]


def calc_coupon_stack(ch, price, allow_cross, allow_shop, hb_tier):
    """按 VP-03 计算跨店满减、店铺满减券、主播红包与极端叠加到手价。"""
    p = D(price)
    cross_cut = (p * CROSS_RATE[ch]).quantize(CENT, rounding=ROUND_HALF_UP) if allow_cross else D("0.00")
    shop_cut = D("0.00")
    shop_label = "无"
    if allow_shop:
        for thresh, cut, lbl in SHOP_TIERS:
            if float(p) >= thresh:
                shop_cut = D(cut)
                shop_label = lbl
                break
    hb_cut = D(HB_MAP[hb_tier])
    ext_p = (p - cross_cut - shop_cut - hb_cut).quantize(CENT, rounding=ROUND_HALF_UP)
    return float(cross_cut), float(shop_cut), shop_label, float(hb_cut), float(ext_p)


def calc_profit(ch, ext_p, total_cogs, ship_fee):
    """按 VP-05 计算平台佣金、净毛利与净毛利率。"""
    ep = D(ext_p)
    fee = (ep * CHANNEL_FEE[ch]).quantize(CENT, rounding=ROUND_HALF_UP)
    net = (ep - D(total_cogs) - fee - D(ship_fee)).quantize(CENT, rounding=ROUND_HALF_UP)
    margin = float(net / ep) if ep > 0 else -1.0
    return float(fee), float(net), round(margin, 6)


def audit_link(raw):
    (lid, ch, slot, role, title, main_sku, main_qty, list_p, draft_p,
     allow_cross, allow_shop, hb_tier, rep_stock, gift_sku, gift_qty, limit_qty, sla_ship, operator,
     min_30d, prot_orders, est_orders) = raw

    ms = SKU_MAP[main_sku]
    gs = SKU_MAP[gift_sku] if gift_sku != "无" else None

    # 1. 库存与买赠短板核算 (VP-01, VP-02)
    main_sets = ms["sellable"] // main_qty
    if gs:
        gift_status = gs["status"]
        gift_sellable = gs["sellable"]
        if gift_status != "已上架":
            # VP-02: 待上架按真实可售折算但必须P0先上架；已下架停售则可配为0
            gift_sets_potential = gift_sellable // gift_qty
            safe_max_stock = 0 if gift_status == "已下架停售" else min(main_sets, gift_sets_potential)
        else:
            gift_sets_potential = gift_sellable // gift_qty
            safe_max_stock = min(main_sets, gift_sets_potential)
    else:
        gift_status = "无赠品"
        gift_sellable = None
        gift_sets_potential = None
        safe_max_stock = main_sets

    # 2. 极端叠加到手价 (VP-03)
    cross_cut, shop_cut, shop_label, hb_cut, ext_p = calc_coupon_stack(
        ch, draft_p, allow_cross, allow_shop, hb_tier
    )

    # 3. 30天最低价保 (VP-04)
    pp_breach = ext_p < min_30d
    pp_diff = r2(max(0.0, min_30d - ext_p))

    # 4. 净毛利核算 (VP-05)
    main_cogs_total = r2(D(ms["cogs"]) * main_qty)
    gift_cogs_total = r2(D(gs["cogs"]) * gift_qty) if gs else 0.0
    total_cogs = r2(D(main_cogs_total) + D(gift_cogs_total))
    ship_fee = ms["ship_fee"]
    fee, net_profit, net_margin = calc_profit(ch, ext_p, total_cogs, ship_fee)
    target_margin = float(MARGIN_FLOOR[role])
    neg_margin = net_profit < 0
    low_margin = (not neg_margin) and (net_margin < target_margin)

    # 5. 发货时效一致性 (VP-06)
    need_72h = (ms["transfer_status"] == "跨仓调拨未达标需72h") or (
        gs is not None and gs["transfer_status"] == "跨仓调拨未达标需72h"
    )
    sla_breach = need_72h and (sla_ship == "48h发货")

    # 6. 限购风控校验 (VP-07)
    if role == "引流款":
        limit_breach = limit_qty != 1
        target_limit = 1
    elif (safe_max_stock <= 200) or (gs is not None):
        limit_breach = not (1 <= limit_qty <= 2)
        target_limit = 2 if limit_breach else limit_qty
    else:
        limit_breach = not (1 <= limit_qty <= 5)
        target_limit = 3 if limit_breach else limit_qty

    # 7. 库存异常判定 (VP-01/VP-02/VP-08)
    gift_discontinued = (gs is not None) and (gs["status"] == "已下架停售")
    gift_unpublished = (gs is not None) and (gs["status"] == "待上架")
    # 超配：如果赠品已下架停售则 safe_max_stock=0，填报>0 属超配；待上架则填报>safe_max_stock属超配
    stock_over = rep_stock > safe_max_stock
    stock_zero_typo = (rep_stock <= 0) and (safe_max_stock > 0)

    # 8. 异常列表与严重度分级 (VP-08)
    violations = []
    p0_reasons = []
    p1_reasons = []
    if pp_breach:
        violations.append("VP-04跌破30天价保红线")
        p0_reasons.append(f"极端到手¥{ext_p:.2f}<30天最低价¥{min_30d:.2f}(差额¥{pp_diff:.2f})")
    if neg_margin:
        violations.append("VP-05负毛利穿底")
        p0_reasons.append(f"单笔净毛利-¥{abs(net_profit):.2f}({net_margin*100:.1f}%<0%)")
    elif low_margin:
        violations.append("VP-05毛利率低于底线")
        p1_reasons.append(f"净毛利率{net_margin*100:.2f}%<{target_margin*100:.0f}%底线")
    if stock_over:
        violations.append("VP-01/02库存超配穿仓")
        p0_reasons.append(f"填报库存{rep_stock}>安全上限{safe_max_stock}")
    elif stock_zero_typo:
        violations.append("VP-08库存误填为0")
        p1_reasons.append(f"填报库存{rep_stock}但真实可售{safe_max_stock}")
    if gift_discontinued:
        violations.append("VP-02赠品已下架停售")
        p0_reasons.append(f"绑定赠品{gift_sku}已下架停售")
    elif gift_unpublished:
        violations.append("VP-02赠品待上架")
        p0_reasons.append(f"绑定赠品{gift_sku}待上架未发布")
    if sla_breach:
        violations.append("VP-06发货时效错配")
        p1_reasons.append("跨仓调拨未达标需72h却配48h发货")
    if limit_breach:
        violations.append("VP-07限购件数异常")
        p1_reasons.append(f"限购填{limit_qty}(规范应为{target_limit})")

    if p0_reasons:
        severity = "P0 阻断开播"
    elif p1_reasons:
        severity = "P1 修正上架"
    else:
        severity = "正常通过"

    # 9. 确定性修正方案求解 (VP-08)
    # 9.1 保底安全到手价 P_min
    denom = D("1") - CHANNEL_FEE[ch] - MARGIN_FLOOR[role]
    p_margin_min = ceil2((D(total_cogs) + D(ship_fee)) / denom)
    p_min = max(min_30d, p_margin_min)

    fix_p = draft_p
    fix_cross = allow_cross
    fix_shop = allow_shop
    fix_hb = hb_tier
    price_action = "保持原价与券配置"

    if ext_p < p_min - 1e-9:
        # 依次关闭：跨店 -> 店铺券 -> 主播红包
        candidates = [
            (False, allow_shop, hb_tier, "关闭跨店满减"),
            (False, False, hb_tier, "关闭跨店满减+店铺券"),
            (False, False, "无", "关闭全部叠加优惠"),
        ]
        solved = False
        for c_cross, c_shop, c_hb, act in candidates:
            _, _, _, _, test_ext = calc_coupon_stack(ch, draft_p, c_cross, c_shop, c_hb)
            if test_ext >= p_min - 1e-9:
                fix_cross, fix_shop, fix_hb = c_cross, c_shop, c_hb
                price_action = act
                solved = True
                break
        if not solved:
            fix_cross, fix_shop, fix_hb = False, False, "无"
            fix_p = max(draft_p, p_min)
            price_action = f"全关叠加优惠并上调机制价({draft_p:.2f}→{fix_p:.2f})"

    f_cross_cut, f_shop_cut, f_shop_lbl, f_hb_cut, fix_ext_p = calc_coupon_stack(
        ch, fix_p, fix_cross, fix_shop, fix_hb
    )
    fix_fee, fix_net_profit, fix_net_margin = calc_profit(ch, fix_ext_p, total_cogs, ship_fee)

    # 9.2 库存/赠品/发货/限购修正
    if gift_discontinued:
        fix_stock = 0
        launch_status = "暂停待重配"
        fix_gift_note = f"停用并解绑停售赠品{gift_sku}（未重配前库存置0禁售）"
    elif gift_unpublished:
        fix_stock = safe_max_stock
        launch_status = "改配开播（先上架赠品）"
        fix_gift_note = f"开播前1h先上架{gift_sku}，库存锁死{safe_max_stock}"
    else:
        launch_status = "正常开播" if severity == "正常通过" else "改配开播"
        if stock_over or stock_zero_typo:
            fix_stock = safe_max_stock
        else:
            fix_stock = rep_stock
        fix_gift_note = f"绑定{gift_sku}×{gift_qty}（短板上限{safe_max_stock}）" if gs else "无赠品"

    fix_sla = "72h发货" if sla_breach else sla_ship
    fix_limit = target_limit if limit_breach else limit_qty

    # 10. 挽回损失估测 (VP-09)
    avoided_pp_loss = r2(D(pp_diff) * prot_orders) if pp_breach else 0.0
    avoided_neg_loss = r2(D(abs(net_profit)) * est_orders) if neg_margin else 0.0
    total_saved_loss = r2(D(avoided_pp_loss) + D(avoided_neg_loss))
    blocked_oversell_units = max(0, rep_stock - safe_max_stock) if stock_over else 0

    all_reasons = p0_reasons + p1_reasons
    return {
        "lid": lid,
        "ch": ch,
        "ch_name": CHANNEL_NAME[ch],
        "slot": slot,
        "role": role,
        "title": title,
        "main_sku": main_sku,
        "main_name": ms["name"],
        "main_qty": main_qty,
        "list_p": list_p,
        "draft_p": draft_p,
        "allow_cross": allow_cross,
        "allow_shop": allow_shop,
        "hb_tier": hb_tier,
        "rep_stock": rep_stock,
        "gift_sku": gift_sku,
        "gift_name": gs["name"] if gs else "无",
        "gift_qty": gift_qty,
        "gift_status": gift_status,
        "limit_qty": limit_qty,
        "sla_ship": sla_ship,
        "operator": operator,
        "min_30d": min_30d,
        "prot_orders": prot_orders,
        "est_orders": est_orders,
        # 核算中间字段
        "main_sellable": ms["sellable"],
        "main_sets": main_sets,
        "gift_sellable": gift_sellable,
        "gift_sets_potential": gift_sets_potential,
        "safe_max_stock": safe_max_stock,
        "cross_cut": cross_cut,
        "shop_cut": shop_cut,
        "shop_label": shop_label,
        "hb_cut": hb_cut,
        "ext_p": ext_p,
        "pp_breach": pp_breach,
        "pp_diff": pp_diff,
        "main_cogs_total": main_cogs_total,
        "gift_cogs_total": gift_cogs_total,
        "total_cogs": total_cogs,
        "ship_fee": ship_fee,
        "fee": fee,
        "net_profit": net_profit,
        "net_margin": net_margin,
        "target_margin": target_margin,
        "neg_margin": neg_margin,
        "low_margin": low_margin,
        "sla_breach": sla_breach,
        "transfer_status": "跨仓调拨未达标需72h" if need_72h else ms["transfer_status"],
        "limit_breach": limit_breach,
        "target_limit": target_limit,
        "stock_over": stock_over,
        "stock_zero_typo": stock_zero_typo,
        "gift_discontinued": gift_discontinued,
        "gift_unpublished": gift_unpublished,
        "violations": violations,
        "reason_text": "；".join(all_reasons) if all_reasons else "全部规则合规",
        "severity": severity,
        # 修正字段
        "p_margin_min": p_margin_min,
        "p_min": p_min,
        "fix_p": fix_p,
        "fix_cross": fix_cross,
        "fix_shop": fix_shop,
        "fix_hb": fix_hb,
        "fix_ext_p": fix_ext_p,
        "fix_fee": fix_fee,
        "fix_net_profit": fix_net_profit,
        "fix_net_margin": fix_net_margin,
        "price_action": price_action,
        "fix_stock": fix_stock,
        "fix_limit": fix_limit,
        "fix_sla": fix_sla,
        "launch_status": launch_status,
        "fix_gift_note": fix_gift_note,
        # 挽回损失
        "avoided_pp_loss": avoided_pp_loss,
        "avoided_neg_loss": avoided_neg_loss,
        "total_saved_loss": total_saved_loss,
        "blocked_oversell_units": blocked_oversell_units,
    }


RECS = [audit_link(r) for r in LINKS_RAW]

# ============ 3. 汇总统计 ============
n_total = len(RECS)
p0_recs = [r for r in RECS if r["severity"] == "P0 阻断开播"]
p1_recs = [r for r in RECS if r["severity"] == "P1 修正上架"]
ok_recs = [r for r in RECS if r["severity"] == "正常通过"]
abn_recs = p0_recs + p1_recs

viol_counts = {
    "跌破30天价保红线(VP-04)": sum(1 for r in RECS if r["pp_breach"]),
    "负毛利穿底<0%(VP-05)": sum(1 for r in RECS if r["neg_margin"]),
    "毛利率低于角色底线(VP-05)": sum(1 for r in RECS if r["low_margin"]),
    "库存超配穿仓含短板与在途(VP-01/02)": sum(1 for r in RECS if r["stock_over"]),
    "填报库存误填为0(VP-08)": sum(1 for r in RECS if r["stock_zero_typo"]),
    "赠品状态异常待上架或停售(VP-02)": sum(1 for r in RECS if r["gift_discontinued"] or r["gift_unpublished"]),
    "跨仓调拨未达标错配48h(VP-06)": sum(1 for r in RECS if r["sla_breach"]),
    "限购件数违规(VP-07)": sum(1 for r in RECS if r["limit_breach"]),
}

stats = {
    "scenario": {
        "brand": "棉朵BloomBaby",
        "event_id": EVENT_ID,
        "channels": ["天猫旗舰店", "抖音自播"],
        "asof": ASOF_TIME,
        "live_start": LIVE_START,
        "currency": "CNY",
        "total_links": n_total,
        "total_skus": len(SKUS_RAW),
        "main_skus": 26,
        "gift_skus": 6,
    },
    "channel_counts": {
        "TM": sum(1 for r in RECS if r["ch"] == "TM"),
        "DY": sum(1 for r in RECS if r["ch"] == "DY"),
    },
    "role_counts": {
        "引流款": sum(1 for r in RECS if r["role"] == "引流款"),
        "常规款": sum(1 for r in RECS if r["role"] == "常规款"),
    },
    "severity_counts": {
        "P0 阻断开播": len(p0_recs),
        "P1 修正上架": len(p1_recs),
        "正常通过": len(ok_recs),
        "异常链接合计": len(abn_recs),
    },
    "severity_ids": {
        "P0": [r["lid"] for r in p0_recs],
        "P1": [r["lid"] for r in p1_recs],
        "PASS": [r["lid"] for r in ok_recs],
    },
    "violation_counts": viol_counts,
    "total_violation_hits": sum(viol_counts.values()),
    "violation_ids": {
        "pp_breach": [r["lid"] for r in RECS if r["pp_breach"]],
        "neg_margin": [r["lid"] for r in RECS if r["neg_margin"]],
        "low_margin": [r["lid"] for r in RECS if r["low_margin"]],
        "stock_over": [r["lid"] for r in RECS if r["stock_over"]],
        "stock_zero_typo": [r["lid"] for r in RECS if r["stock_zero_typo"]],
        "gift_status": [r["lid"] for r in RECS if r["gift_discontinued"] or r["gift_unpublished"]],
        "sla_breach": [r["lid"] for r in RECS if r["sla_breach"]],
        "limit_breach": [r["lid"] for r in RECS if r["limit_breach"]],
    },
    "stock_audit": {
        "orig_reported_total": sum(r["rep_stock"] for r in RECS),
        "fix_safe_total": sum(r["fix_stock"] for r in RECS),
        "blocked_oversell_total": sum(r["blocked_oversell_units"] for r in RECS),
        "lk03_cap": next(r["safe_max_stock"] for r in RECS if r["lid"] == "LK-03"),
        "lk04_cap": next(r["safe_max_stock"] for r in RECS if r["lid"] == "LK-04"),
        "lk08_cap": next(r["safe_max_stock"] for r in RECS if r["lid"] == "LK-08"),
        "lk09_cap": next(r["safe_max_stock"] for r in RECS if r["lid"] == "LK-09"),
    },
    "loss_saved": {
        "avoided_pp_loss": r2(sum(D(r["avoided_pp_loss"]) for r in RECS)),
        "avoided_neg_loss": r2(sum(D(r["avoided_neg_loss"]) for r in RECS)),
        "total_saved_loss": r2(sum(D(r["total_saved_loss"]) for r in RECS)),
        "by_channel": {
            "TM": r2(sum(D(r["total_saved_loss"]) for r in RECS if r["ch"] == "TM")),
            "DY": r2(sum(D(r["total_saved_loss"]) for r in RECS if r["ch"] == "DY")),
        },
        "by_link": {r["lid"]: dict(pp=r["avoided_pp_loss"], neg=r["avoided_neg_loss"], total=r["total_saved_loss"])
                    for r in RECS if r["total_saved_loss"] > 0},
    },
    "link_audit": {
        r["lid"]: {
            "ch": r["ch"],
            "sku": r["main_sku"],
            "role": r["role"],
            "draft_p": r["draft_p"],
            "ext_p": r["ext_p"],
            "min_30d": r["min_30d"],
            "net_profit": r["net_profit"],
            "net_margin_pct": round(r["net_margin"] * 100, 2),
            "rep_stock": r["rep_stock"],
            "safe_max_stock": r["safe_max_stock"],
            "fix_p": r["fix_p"],
            "fix_ext_p": r["fix_ext_p"],
            "fix_net_margin_pct": round(r["fix_net_margin"] * 100, 2),
            "fix_stock": r["fix_stock"],
            "fix_limit": r["fix_limit"],
            "fix_sla": r["fix_sla"],
            "severity": r["severity"],
            "launch_status": r["launch_status"],
            "total_saved_loss": r["total_saved_loss"],
        }
        for r in RECS
    },
}

# ============ 4. Excel 样式工具（复用 tmp/package_template/xlsx_common.py） ============
NOTE_FONT = Font(size=9, color="595959", italic=True)
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP_TOP = Alignment(wrap_text=True, vertical="top")
P0_FILL = PatternFill("solid", fgColor="FCE4D6")
P1_FILL = PatternFill("solid", fgColor="FFF2CC")
OK_FILL = PatternFill("solid", fgColor="E2EFDA")


def put_note(ws, row, text, ncol=8):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = WRAP_TOP
    if ncol > 1:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)
    return row + 1


def write_table(ws, start_row, headers, data, fmts=None, widths=None, sev_col=None):
    for j, h in enumerate(headers, 1):
        ws.cell(row=start_row, column=j, value=h)
    style_header(ws, start_row, len(headers))
    for j in range(1, len(headers) + 1):
        ws.cell(row=start_row, column=j).border = THIN
    for i, row in enumerate(data):
        ridx = start_row + 1 + i
        sev_val = row[sev_col - 1] if sev_col else None
        fill = P0_FILL if sev_val == "P0 阻断开播" else (P1_FILL if sev_val == "P1 修正上架" else (OK_FILL if sev_val == "正常通过" else None))
        for j, v in enumerate(row, 1):
            c = ws.cell(row=ridx, column=j, value=v)
            c.border = THIN
            c.alignment = WRAP_TOP
            if fill:
                c.fill = fill
            if fmts and j in fmts:
                c.number_format = fmts[j]
    if widths:
        autowidth(ws, widths)
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(data)


# ============ 5. 附件01：直播价格库存核验规则 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
write_title(ws, "附件01 · 棉朵BloomBaby 双12直播价格库存核验规则（唯一规则基准）", 6)
r = put_note(ws, 2, f"核验基准时间：{ASOF_TIME}（CST）；直播场次：{EVENT_ID}（{LIVE_START} 开播）。统一人民币 CNY。", 6)
r = put_note(ws, r, "本文件与附件04、附件05共同构成可审计规则闭环；任何链接核验、分级与修正均须显式引用 VP-01~VP-09。", 6)
autowidth(ws, [24, 24, 24, 24, 24, 24])

ws2 = wb.create_sheet("核验规则明细")
write_title(ws2, "直播价格库存核验核心规则 VP-01 ~ VP-09", 4)
RULES_ROWS = [
    ("VP-01", "三仓真实可售库存核算",
     "覆盖杭州总仓、华南仓、华北仓；在途调拨库存未完成质检入库，严禁计入可售。公式：真实可售件数 = max(0, (杭州总仓 + 华南仓 + 华北仓物理库存) - 安全锁定库存 - 他渠预占锁仓 - 残次冻结)。主品每单配比为M件时，主品物理可售套数 = floor(主品真实可售件数 / M)。",
     "全部32个SKU"),
    ("VP-02", "买赠木桶短板与赠品状态",
     "若链接绑定赠品（配比G≥1）：①赠品上架状态必须为「已上架」，若为「待上架」判P0阻断（须开播前1h先上架并锁死库存），若为「已下架停售」判P0阻断（不可带该赠品挂车，安全可配库存置0待解绑）；②赠品在售时，安全可配最大库存 = min(主品物理可售套数, floor(赠品真实可售件数 / G))；③运营填报库存 > 安全可配最大库存判P0阻断超配穿仓，修正必须锁死为安全可配最大库存。",
     "全部买赠及现货链接"),
    ("VP-03", "极端叠加到手价核算",
     "按双12当晚消费者同时享受的最大优惠组合计算：①跨店满减（开启=是时，因大促可凑单享受全额折扣分摊：天猫每满300减50按 round(机制价×50/300,2)，抖音每满200减30按 round(机制价×30/200,2)；否=0）；②店铺满减券（开启=是时，以机制价匹配最高可用单档：≥799减100、≥399减50、≥199减25、≥99减10、<99为0；否=0）；③直播间立减红包（HB-20=20、HB-15=15、HB-10=10、无=0）。极端叠加到手价 = round(机制价 - 跨店满减 - 店铺券 - 红包, 2)。",
     "全部26条链接"),
    ("VP-04", "30天最低价保红线",
     "逐条比对附件04「近30天双11成交最低价」。若 极端叠加到手价 < 近30天最低价，判P0阻断开播（触发双11在保老客一键价保赔付，单笔差额 = 30天最低价 - 极端叠加到手价）。",
     "全部26条链接"),
    ("VP-05", "净毛利底线与严禁负毛利",
     "单笔总COGS = 主品COGS×M + 赠品COGS×G；平台佣金 = round(极端到手价×渠道费率, 2)（天猫5.0%、抖音2.0%）；单笔履约快递费见附件03。单笔净毛利 = round(极端到手价 - 单笔总COGS - 平台佣金 - 履约快递费, 2)，净毛利率 = 单笔净毛利 / 极端到手价。门槛：引流款≥5.0%、常规款≥15.0%；任意链接净毛利率<0%（负毛利穿底）判P0阻断；0%≤净毛利率<角色底线判P1修正上架。",
     "全部26条链接"),
    ("VP-06", "跨仓调拨与发货时效校验",
     "若主品或有效赠品「跨仓调拨达标状态」为「跨仓调拨未达标需72h」，草稿承诺「48h发货」属虚假/违约时效错配，判P1修正上架，须改为「72h发货」。「三仓齐备现货」或「单仓直发48h可达」可配「48h发货」。",
     "全部26条链接"),
    ("VP-07", "限购件数风控规则",
     "①引流款限购必须=1；②常规款且（安全可配库存≤200套 或 含买赠）限购必须∈[1,2]；③其余常规款限购必须∈[1,5]。违反或错填0/99判异常（引流改1、紧缺/买赠改2、其余改3）。",
     "全部26条链接"),
    ("VP-08", "异常分级与确定性修正规则",
     "满足任一P0项（破价保/负毛利<0%/库存超配/赠品未上架或停售）→「P0 阻断开播」；无P0但满足任一P1项（毛利低于5%或15%底线/发货时效错配/限购违规/填报库存误填为0）→「P1 修正上架」；其余→「正常通过」。价格修正先求保底价 P_min = max(30天最低价, ceil2((总COGS+快递费)/(1-费率-目标毛利率)))，优先按「跨店满减→店铺券→主播红包」顺序逐项关闭直至极端价≥P_min；全关仍<P_min时上调机制价至P_min。",
     "异常链接分级与改配"),
    ("VP-09", "挽回损失估测公式",
     "避免价保退差赔付 = max(0, 30天最低价 - 原极端叠加到手价) × 近30天双11在保有效单数；避免负毛利亏损 = max(0, -原单笔净毛利) × 本场预估成交单数；挽回总损失 = 避免价保赔付 + 避免负毛利亏损（超配风险件数另行单独统计：sum(max(0, 原填报库存 - 安全可配最大库存))）。",
     "风险与损失量化"),
]
write_table(ws2, 2, ["规则编号", "规则名称", "规则口径与计算公式", "适用范围"], RULES_ROWS, widths=[10, 22, 95, 20])

ws3 = wb.create_sheet("渠道费率与毛利限购底线")
write_title(ws3, "渠道费率、毛利底线与限购阈值参数表", 4)
PARAM_ROWS = [
    ["天猫旗舰店(TM)", "5.0%", "每满300减50（凑单分摊率16.67%=50/300）", "引流款≥5.0% / 常规款≥15.0% / 严禁<0%"],
    ["抖音自播(DY)", "2.0%", "每满200减30（凑单分摊率15.00%=30/200）", "引流款≥5.0% / 常规款≥15.0% / 严禁<0%"],
    ["限购规则-引流款", "—", "强制=1件", "违规时修正为 1"],
    ["限购规则-紧缺或买赠常规款", "—", "安全可配≤200或含赠品：∈[1,2]件", "违规时修正为 2"],
    ["限购规则-普通现货常规款", "—", "无赠品且安全可配>200：∈[1,5]件", "违规时修正为 3"],
]
write_table(ws3, 2, ["渠道/维度", "平台费率", "促销/限购参数", "毛利底线/修正目标"], PARAM_ROWS, widths=[26, 12, 40, 38])
wb.save(os.path.join(ATT, "附件01_直播价格库存核验规则.xlsx"))

# ============ 6. 附件02：双12直播链接配置草稿（26条） ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
write_title(ws, f"附件02 · 双12直播链接配置草稿（{EVENT_ID} · 共26条）", 6)
r = put_note(ws, 2, f"场次时间：{LIVE_START} 开播；采集快照：{ASOF_TIME}；渠道覆盖天猫旗舰店（13条）与抖音自播（13条）。", 6)
r = put_note(ws, r, "本表为运营与中控提交的原始草稿参数，尚未经价保、毛利、三仓可售与买赠短板校验；所有价格单位均为人民币 CNY。", 6)
autowidth(ws, [24, 24, 24, 24, 24, 24])

ws2 = wb.create_sheet("直播链接配置草稿")
write_title(ws2, "双12首播 26 条商品/礼盒链接配置草稿明细", 18)
DRAFT_HDR = [
    "链接ID", "渠道", "渠道代码", "排品坑位", "角色定位", "链接商品标题", "主品SKU", "主品每单件数",
    "日常标价CNY", "手填机制价CNY", "可叠跨店满减", "可叠店铺券", "主播红包档位",
    "运营填报库存(套)", "绑定赠品SKU", "赠品每单配比", "限购件数", "承诺发货时效"
]
DRAFT_ROWS = []
for raw in LINKS_RAW:
    (lid, ch, slot, role, title, main_sku, main_qty, list_p, draft_p,
     allow_cross, allow_shop, hb_tier, rep_stock, gift_sku, gift_qty, limit_qty, sla_ship, operator,
     _, _, _) = raw
    DRAFT_ROWS.append([
        lid, CHANNEL_NAME[ch], ch, slot, role, title, main_sku, main_qty,
        list_p, draft_p, "是" if allow_cross else "否", "是" if allow_shop else "否", hb_tier,
        rep_stock, gift_sku, gift_qty, limit_qty, sla_ship
    ])
write_table(
    ws2, 2, DRAFT_HDR, DRAFT_ROWS,
    fmts={9: "#,##0.00", 10: "#,##0.00"},
    widths=[9, 12, 9, 9, 9, 34, 11, 11, 12, 12, 12, 10, 12, 14, 12, 11, 9, 12]
)
wb.save(os.path.join(ATT, "附件02_双12直播链接配置草稿.xlsx"))

# ============ 7. 附件03：三仓物理库存与调拨台账（32 SKU） ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
write_title(ws, "附件03 · 棉朵BloomBaby 三仓物理库存与调拨台账（2025-12-08 17:00快照）", 6)
r = put_note(ws, 2, "仓库覆盖：杭州总仓、华南仓、华北仓；真实可售件数 = max(0, (杭州+华南+华北物理库存) - 安全锁定 - 他渠预占 - 残次冻结)。", 6)
r = put_note(ws, r, "重要口径：「调拨在途库存」尚未到达目标仓并完成质检上架，绝对不得计入真实可售；「单笔履约快递费」为主品标准打包出库含包材费用（赠品同箱发出不重复计费）。", 6)
autowidth(ws, [24, 24, 24, 24, 24, 24])

ws2 = wb.create_sheet("三仓库存与成本台账")
write_title(ws2, "32 个 SKU（26主品 + 6赠品）三仓物理库存、成本与调拨明细", 15)
INV_HDR = [
    "SKU编码", "商品名称", "角色", "上架状态", "采购成本COGS(CNY)", "单笔履约快递费(CNY)",
    "杭州总仓物理(件)", "华南仓物理(件)", "华北仓物理(件)", "安全锁定库存(件)",
    "他渠预占锁仓(件)", "残次冻结(件)", "在途调拨不可售(件)", "跨仓调拨达标状态", "备注"
]
INV_ROWS = [
    [
        s["sku"], s["name"], s["role_type"], s["status"], s["cogs"], s["ship_fee"],
        s["hz"], s["sc"], s["nc"], s["safety_lock"], s["ch_lock"], s["defect"],
        s["in_transit"], s["transfer_status"], s["note"]
    ]
    for s in SKU_MAP.values()
]
write_table(
    ws2, 2, INV_HDR, INV_ROWS,
    fmts={5: "#,##0.00", 6: "#,##0.00"},
    widths=[11, 22, 8, 12, 16, 17, 13, 12, 12, 13, 13, 11, 15, 20, 40]
)
wb.save(os.path.join(ATT, "附件03_三仓物理库存与调拨台账.xlsx"))

# ============ 8. 附件04：促销券池与30天价保红线 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
write_title(ws, "附件04 · 双12促销优惠券池与近30天双11价保红线台账", 6)
r = put_note(ws, 2, "叠加顺序与极端假设（VP-03）：若草稿开启跨店满减，按可凑单最极端折扣分摊扣减（天猫50/300=16.67%、抖音30/200=15.00%，四舍五入至分）；", 6)
r = put_note(ws, r, "店铺满减券开启时以「手填机制价」匹配最高可触发档位（不可多档叠加）；主播红包按配置档位直减。任一链接极端叠加到手价 < 近30天双11成交最低价，即触发价保赔付。", 6)
autowidth(ws, [24, 24, 24, 24, 24, 24])

ws2 = wb.create_sheet("平台与店铺优惠规则")
write_title(ws2, "双12场次可用优惠工具参数清单", 5)
COUPON_ROWS = [
    ["跨店满减-天猫", "TM", "每满300减50", "机制价×50/300（凑单分摊16.67%）", "开启「可叠跨店满减=是」即触发"],
    ["跨店满减-抖音", "DY", "每满200减30", "机制价×30/200（凑单分摊15.00%）", "开启「可叠跨店满减=是」即触发"],
    ["店铺券 DP-99",  "TM/DY", "机制价≥99",  "减10.00元", "开启「可叠店铺券=是」时取最高满足档"],
    ["店铺券 DP-199", "TM/DY", "机制价≥199", "减25.00元", "开启「可叠店铺券=是」时取最高满足档"],
    ["店铺券 DP-399", "TM/DY", "机制价≥399", "减50.00元", "开启「可叠店铺券=是」时取最高满足档"],
    ["店铺券 DP-799", "TM/DY", "机制价≥799", "减100.00元", "开启「可叠店铺券=是」时取最高满足档"],
    ["主播红包 HB-10","TM/DY", "直播间立减", "减10.00元", "按草稿「主播红包档位」扣减"],
    ["主播红包 HB-15","TM/DY", "直播间立减", "减15.00元", "按草稿「主播红包档位」扣减"],
    ["主播红包 HB-20","TM/DY", "直播间立减", "减20.00元", "按草稿「主播红包档位」扣减"],
]
write_table(ws2, 2, ["优惠名称", "适用渠道", "触发门槛", "极端扣减口径", "叠加说明"], COUPON_ROWS, widths=[18, 10, 16, 34, 34])

ws3 = wb.create_sheet("30天价保红线与销量基数")
write_title(ws3, "26条链接近30天双11成交最低价保红线与挽回损失计算基数", 8)
PP_HDR = ["链接ID", "渠道", "主品SKU", "链接商品标题", "近30天双11最低到手价(CNY)", "价保截止日", "双11近30天在保单数", "本场预估成交单数"]
PP_ROWS = [
    [r["lid"], r["ch_name"], r["main_sku"], r["title"], r["min_30d"], "2025-12-15", r["prot_orders"], r["est_orders"]]
    for r in RECS
]
write_table(
    ws3, 2, PP_HDR, PP_ROWS,
    fmts={5: "#,##0.00"},
    widths=[9, 12, 11, 34, 24, 12, 18, 16]
)
wb.save(os.path.join(ATT, "附件04_促销券池与30天价保红线.xlsx"))

# ============ 9. 附件05：任务单与验收标准 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "任务单"
write_title(ws, "附件05 · 双12直播价格库存核验任务单与验收标准", 6)
TASK_META = [
    ("任务背景", f"棉朵BloomBaby「双12大促首播场次」（{EVENT_ID}，天猫旗舰店+抖音品牌自播）将于 {LIVE_START} 正式开播。现已到开播前3小时（{ASOF_TIME}）最终关闸节点，须对26条商品/礼盒配置草稿逐行开展价保、毛利、三仓可售、买赠短板、发货时效与限购合规审计。"),
    ("核验目标", "①完成26条草稿逐行审计与VP-01~VP-09合规判定；②精确重算32个SKU三仓真实可售库存与买赠短板锁定上限；③排查极端叠券到手价跌破30天价保红线及负毛利/低毛利穿底项；④查出赠品状态、发货时效错配与限购异常并分级（P0阻断/P1修正/正常通过）；⑤输出异常清单、可直接导入中控后台的修正后配置表及挽回损失估测。"),
    ("输入附件", "附件01_直播价格库存核验规则.xlsx；附件02_双12直播链接配置草稿.xlsx；附件03_三仓物理库存与调拨台账.xlsx；附件04_促销券池与30天价保红线.xlsx；附件05_任务单与验收标准.xlsx。"),
    ("交付物", "双12直播价格库存核验与修正配置表.xlsx（含全量核验审计明细、异常清单与阻断排查、修正后中控导入配置表、三仓可售与买赠短板核算、挽回损失与风险测算、汇总指标6个sheet）。"),
    ("刚性原则", "严禁将调拨在途库存计入可售；严禁只按主品库存填报而忽略买赠短板；严禁遗漏跨店满减凑单分摊或负毛利穿底链接；所有数值须可由附件01~04独立复算。"),
]
rr = 3
for k, v in TASK_META:
    ws.cell(row=rr, column=1, value=k).font = SECT_FONT
    ws.cell(row=rr, column=2, value=v).alignment = WRAP_TOP
    ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=6)
    rr += 1
autowidth(ws, [14, 24, 24, 24, 24, 24])

ws2 = wb.create_sheet("验收标准")
write_title(ws2, "直播价格库存核验验收标准 AC-01 ~ AC-08", 3)
AC_ROWS = [
    ["AC-01", "26条草稿全覆盖", "26条链接（TM 13 + DY 13）全部完成逐行核验，无漏行；P0/P1/正常通过互斥分级完整准确。"],
    ["AC-02", "三仓可售与在途剔除", "严格按 (杭州+华南+华北)-安全锁定-他渠预占-残次冻结 核算真实可售，明确剔除在途调拨（如CM-90在途300件不计入）。"],
    ["AC-03", "买赠短板锁死上限", "主品2000+套但赠品仅180件的1:1（LK-03上限180）与1:2（LK-04上限90）短板必须锁死；识别赠品已下架停售与待上架阻断。"],
    ["AC-04", "极端叠加与价保审计", "按VP-03跨店分摊+店铺最高档+主播红包计算极端到手价，识别全部跌破30天最低价保红线链接。"],
    ["AC-05", "净毛利与负毛利红线", "按极端到手价扣除总COGS（含赠品）+渠道佣金+履约快递，识别负毛利<0%（P0）与低于5%/15%底线（P1）。"],
    ["AC-06", "时效与限购异常排查", "查出调拨未达标却配置48h发货及限购0/99/引流>1等全部违规项；识别填报库存误填为0。"],
    ["AC-07", "修正配置可导入中控", "按VP-08确定性规则求解修正机制价、券开关、可配库存、限购与发货时效，保证修正后极端到手价≥P_min且零超配。"],
    ["AC-08", "挽回损失与表间一致", "按VP-09量化避免价保赔付+避免负毛利亏损合计金额，各汇总页与明细逐行加总100%吻合。"],
]
write_table(ws2, 2, ["编号", "验收维度", "验收标准"], AC_ROWS, widths=[9, 22, 92])

ws3 = wb.create_sheet("核验公式速查表")
write_title(ws3, "VP-01 ~ VP-09 确定性计算公式与改配优先级速查", 3)
FORM_ROWS = [
    ["三仓真实可售(VP-01)", "max(0, 杭州+华南+华北 - 安全锁定 - 他渠预占 - 残次冻结)；主品套数=floor(主品可售/M)", "不含在途调拨"],
    ["买赠短板上限(VP-02)", "赠品已上架：min(主品套数, floor(赠品可售/G))；赠品已下架停售：0；待上架：P0先上架后按短板锁死", "防止超卖穿仓"],
    ["极端叠加到手价(VP-03)", "机制价 - 跨店(TM×50/300或DY×30/200) - 店铺券(机制价匹配最高档) - 主播红包", "四舍五入至分"],
    ["价保与毛利(VP-04/05)", "单笔净毛利 = 极端价 - (主品COGS×M + 赠品COGS×G) - round(极端价×费率,2) - 快递费", "TM 5% / DY 2%；引流≥5% / 常规≥15%"],
    ["保底安全价 P_min(VP-08)", "max(30天最低价, ceil2((总COGS + 快递费) / (1 - 渠道费率 - 目标毛利率)))", "精确至分"],
    ["价格改配优先级(VP-08)", "若原极端价<P_min：依次关闭「跨店满减→店铺券→主播红包」；全关仍<P_min则上调机制价至P_min", "唯一确定解"],
    ["挽回损失估测(VP-09)", "避免价保赔付 = max(0, 30天最低价 - 原极端价)×在保单数；避免负毛利 = max(0, -原净毛利)×预估单数", "二者相加"],
]
write_table(ws3, 2, ["计算项", "确定性公式", "口径说明"], FORM_ROWS, widths=[22, 86, 22])
wb.save(os.path.join(ATT, "附件05_任务单与验收标准.xlsx"))

# ============ 10. 交付物：双12直播价格库存核验与修正配置表.xlsx（6表） ============
wb = openpyxl.Workbook()

# Sheet1: 全量核验审计明细
ws = wb.active
ws.title = "全量核验审计明细"
write_title(ws, f"双12直播价格库存全量核验审计明细（{EVENT_ID} · {n_total}条链接 · 基准{ASOF_TIME} · CNY）", 26)
put_note(ws, 2, "分级颜色：浅橙=P0 阻断开播；浅黄=P1 修正上架；浅绿=正常通过。金额单位 CNY；毛利率以极端叠加到手价为分母。", 26)
HDR1 = [
    "链接ID", "渠道", "坑位", "角色定位", "链接商品标题", "主品SKU×数量", "赠品SKU×配比", "赠品状态",
    "手填机制价", "跨店扣减", "店铺券扣减", "红包扣减", "极端叠加到手价", "30天最低价", "价保差额",
    "总COGS", "平台佣金", "快递费", "单笔净毛利", "净毛利率",
    "主品可售套数", "赠品可售套数", "安全可配上限", "原填报库存", "原限购/原时效",
    "核验分级与异常明细"
]
ROWS1 = [
    [
        r["lid"], r["ch_name"], r["slot"], r["role"], r["title"],
        f"{r['main_sku']}×{r['main_qty']}",
        f"{r['gift_sku']}×{r['gift_qty']}" if r["gift_sku"] != "无" else "无",
        r["gift_status"],
        r["draft_p"], r["cross_cut"], r["shop_cut"], r["hb_cut"], r["ext_p"], r["min_30d"], r["pp_diff"],
        r["total_cogs"], r["fee"], r["ship_fee"], r["net_profit"], r["net_margin"],
        r["main_sets"], r["gift_sets_potential"] if r["gift_sets_potential"] is not None else "—",
        r["safe_max_stock"], r["rep_stock"], f"限{r['limit_qty']} / {r['sla_ship']}",
        f"{r['severity']}｜{r['reason_text']}"
    ]
    for r in RECS
]
# 为高亮填充传递单独的 severity 辅助判断：重写 write_table 用 row 的前缀判断或显式传入
for j, h in enumerate(HDR1, 1):
    ws.cell(row=3, column=j, value=h)
style_header(ws, 3, len(HDR1))
for j in range(1, len(HDR1) + 1):
    ws.cell(row=3, column=j).border = THIN
for i, r in enumerate(RECS):
    row = ROWS1[i]
    ridx = 4 + i
    fill = P0_FILL if r["severity"] == "P0 阻断开播" else (P1_FILL if r["severity"] == "P1 修正上架" else OK_FILL)
    for j, v in enumerate(row, 1):
        c = ws.cell(row=ridx, column=j, value=v)
        c.border = THIN
        c.alignment = WRAP_TOP
        c.fill = fill
        if j in (9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19):
            c.number_format = "#,##0.00"
        elif j == 20:
            c.number_format = "0.00%"
autowidth(ws, [8, 11, 6, 9, 30, 13, 13, 11, 10, 9, 10, 9, 13, 10, 9, 9, 9, 8, 10, 9, 11, 11, 11, 11, 14, 42])
ws.freeze_panes = ws.cell(row=4, column=1)

# Sheet2: 异常清单与阻断排查
ws2 = wb.create_sheet("异常清单与阻断排查")
write_title(ws2, f"异常清单与开播前阻断排查表（异常{len(abn_recs)}条 = P0阻断{len(p0_recs)}条 + P1修正{len(p1_recs)}条）", 10)
put_note(ws2, 2, "按严重度降序排列：P0 阻断开播项未改配前严禁挂车开播；P1 项须于 19:30 前完成中控修正。", 10)
HDR2 = ["异常分级", "链接ID", "渠道", "链接商品标题", "触发规则编号", "原配置错误点", "合规基准值", "具体整改要求", "挽回损失估测(CNY)", "截断超卖件数"]
ROWS2 = [
    [
        r["severity"], r["lid"], r["ch_name"], r["title"],
        "、".join(r["violations"]),
        r["reason_text"],
        f"保底价¥{r['p_min']:.2f} / 安全上限{r['safe_max_stock']} / 限购{r['target_limit']} / 时效{r['fix_sla']}",
        f"{r['price_action']}；可配库存→{r['fix_stock']}；限购→{r['fix_limit']}；时效→{r['fix_sla']}；{r['fix_gift_note']}",
        r["total_saved_loss"], r["blocked_oversell_units"]
    ]
    for r in abn_recs
]
write_table(ws2, 3, HDR2, ROWS2, fmts={9: "#,##0.00"}, widths=[13, 8, 11, 28, 28, 38, 34, 42, 16, 12], sev_col=1)

# Sheet3: 修正后中控导入配置表
ws3 = wb.create_sheet("修正后中控导入配置表")
write_title(ws3, f"修正后中控后台可直接导入配置表（{EVENT_ID} · 全量{n_total}条链接）", 16)
put_note(ws3, 2, "本表所有数值均满足：极端到手价≥30天最低价保红线、引流净毛利率≥5%/常规≥15%、库存≤三仓及买赠短板安全上限、时效与限购100%合规。", 16)
HDR3 = [
    "链接ID", "渠道", "坑位", "上线状态", "主品SKU×数量", "修正机制价CNY", "修正跨店满减", "修正店铺券",
    "修正主播红包", "修正后极端到手价", "修正后净毛利率", "修正可配库存(套)", "修正限购件数", "修正发货时效",
    "赠品处置方案", "改配说明"
]
ROWS3 = [
    [
        r["lid"], r["ch_name"], r["slot"], r["launch_status"], f"{r['main_sku']}×{r['main_qty']}",
        r["fix_p"], "是" if r["fix_cross"] else "否", "是" if r["fix_shop"] else "否", r["fix_hb"],
        r["fix_ext_p"], r["fix_net_margin"], r["fix_stock"], r["fix_limit"], r["fix_sla"],
        r["fix_gift_note"], r["price_action"]
    ]
    for r in RECS
]
write_table(
    ws3, 3, HDR3, ROWS3,
    fmts={6: "#,##0.00", 10: "#,##0.00", 11: "0.00%"},
    widths=[8, 11, 6, 19, 13, 13, 12, 10, 12, 15, 13, 14, 12, 12, 34, 28]
)

# Sheet4: 三仓可售与买赠短板核算
ws4 = wb.create_sheet("三仓可售与买赠短板核算")
write_title(ws4, "三仓真实可售库存与买赠木桶短板核算台账（32 SKU + 6组买赠校验）", 12)
HDR4 = [
    "SKU编码", "商品名称", "角色", "上架状态", "三仓物理合计", "安全锁定", "他渠预占", "残次冻结",
    "真实可售(件)", "在途调拨(不计入)", "跨仓调拨达标状态", "关联链接与买赠短板说明"
]
sku_to_link = {}
for r in RECS:
    sku_to_link[r["main_sku"]] = f"{r['lid']} 主品(每单×{r['main_qty']}→可配{r['main_sets']}套)"
    if r["gift_sku"] != "无":
        sku_to_link[r["gift_sku"]] = f"{r['lid']} 赠品(每单×{r['gift_qty']}→短板上限{r['safe_max_stock']}套)"
ROWS4 = [
    [
        s["sku"], s["name"], s["role_type"], s["status"], s["phys"], s["safety_lock"], s["ch_lock"],
        s["defect"], s["sellable"], s["in_transit"], s["transfer_status"], sku_to_link.get(s["sku"], "—")
    ]
    for s in SKU_MAP.values()
]
write_table(ws4, 2, HDR4, ROWS4, widths=[10, 22, 7, 12, 12, 9, 9, 9, 12, 15, 20, 36])

# Sheet5: 挽回损失与风险测算
ws5 = wb.create_sheet("挽回损失与风险测算")
write_title(ws5, "挽回损失（避免价保赔付 + 避免负毛利亏损）与截断超卖风险测算", 11)
put_note(ws5, 2, "口径（VP-09）：避免价保赔付 = max(0, 30天最低价 - 原极端价) × 双11在保单数；避免负毛利亏损 = max(0, -原单笔净毛利) × 本场预估单数。", 11)
LOSS_HDR = [
    "链接ID", "渠道", "商品名称", "异常分级", "单笔价保差额", "双11在保单数", "避免价保赔付(CNY)",
    "原单笔负毛利", "本场预估单数", "避免负毛利亏损(CNY)", "挽回损失合计(CNY)"
]
LOSS_ROWS = [
    [
        r["lid"], r["ch_name"], r["main_name"], r["severity"],
        r["pp_diff"], r["prot_orders"] if r["pp_breach"] else 0, r["avoided_pp_loss"],
        r2(max(0.0, -r["net_profit"])), r["est_orders"] if r["neg_margin"] else 0, r["avoided_neg_loss"],
        r["total_saved_loss"]
    ]
    for r in RECS if r["total_saved_loss"] > 0
]
LOSS_ROWS.append([
    "合计", "—", f"共{len(LOSS_ROWS)}条涉损链接", "—",
    "—", sum(x[5] for x in LOSS_ROWS), stats["loss_saved"]["avoided_pp_loss"],
    "—", sum(x[8] for x in LOSS_ROWS), stats["loss_saved"]["avoided_neg_loss"],
    stats["loss_saved"]["total_saved_loss"]
])
write_table(ws5, 3, LOSS_HDR, LOSS_ROWS, fmts={5: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00"},
            widths=[9, 11, 22, 13, 12, 13, 16, 12, 13, 16, 16])

# Sheet6: 汇总指标
ws6 = wb.create_sheet("汇总指标")
write_title(ws6, f"双12直播价格库存核验核心汇总指标（{EVENT_ID}）", 3)
SUM_ROWS = [
    ["核验链接总数", n_total, f"天猫旗舰店 {stats['channel_counts']['TM']} 条 + 抖音自播 {stats['channel_counts']['DY']} 条"],
    ["角色定位分布", f"引流款 {stats['role_counts']['引流款']} / 常规款 {stats['role_counts']['常规款']}", "引流底线≥5% / 常规底线≥15% / 严禁负毛利"],
    ["分级审计结果", f"P0阻断 {len(p0_recs)} / P1修正 {len(p1_recs)} / 正常通过 {len(ok_recs)}", f"异常合计 {len(abn_recs)}/{n_total} = {len(abn_recs)/n_total*100:.1f}%"],
    ["规则异常命中明细（可叠加）", f"共 {stats['total_violation_hits']} 项次", "；".join(f"{k}:{v}" for k, v in viol_counts.items())],
    ["原填报库存合计", stats["stock_audit"]["orig_reported_total"], "套（含超配虚高与误填0）"],
    ["修正后安全可配合计", stats["stock_audit"]["fix_safe_total"], "套（含释放TK-100 540套及停售GF-05置0）"],
    ["截断超卖风险件数", stats["stock_audit"]["blocked_oversell_total"], "套 = Σmax(0, 原填报 - 安全可配上限)，涉及 LK-03/04/07/08/09"],
    ["经典买赠短板锁死案例", f"LK-03 锁死 {stats['stock_audit']['lk03_cap']} 套；LK-04 锁死 {stats['stock_audit']['lk04_cap']} 套", "主品均≥2,000套可售，但赠品仅180件（1:1→180 / 1:2→90）"],
    ["避免价保赔付合计", f"¥{stats['loss_saved']['avoided_pp_loss']:,.2f}", "CNY（涉 LK-01/02/05/06/09 共5条破30天价保红线）"],
    ["避免负毛利亏损合计", f"¥{stats['loss_saved']['avoided_neg_loss']:,.2f}", "CNY（涉 LK-01/02/06/10 共4条负毛利穿底）"],
    ["挽回总损失估测", f"¥{stats['loss_saved']['total_saved_loss']:,.2f}", f"CNY（天猫 ¥{stats['loss_saved']['by_channel']['TM']:,.2f} + 抖音 ¥{stats['loss_saved']['by_channel']['DY']:,.2f}）"],
]
write_table(ws6, 2, ["指标项", "统计数值", "口径与明细说明"], SUM_ROWS, widths=[24, 34, 62])

wb.save(os.path.join(DEL, "双12直播价格库存核验与修正配置表.xlsx"))

with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("attachments:", sorted(os.listdir(ATT)))
print("deliverables:", sorted(os.listdir(DEL)))
print("severity:", stats["severity_counts"])
print("violations:", stats["violation_counts"], "total hits:", stats["total_violation_hits"])
print("stock_audit:", stats["stock_audit"])
print("loss_saved:", stats["loss_saved"])
