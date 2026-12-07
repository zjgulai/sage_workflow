#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037470616227625 品类战略规划工作流 > 设定品类经营目标（P1，meta_hit=true）
场景：棉朵BloomBaby 2026 H2（Q3返校换季 + Q4双11/黑五/双12/圣诞）全渠道8大核心品类滚动经营目标设定。
      覆盖：多币种实绩折算CNY（USD=7.10, EUR=7.80, MXN=0.41）、32个SKU自下而上汇总与异常锁定（合规冻结/停采清库/效期警戒）、
      4级战略增速带钳制（g0->g1）、集团毛利底线触发等额GMV腾挪调平（g1->g2）、SKU等比调平与尾差吸收、
      8大渠道权重归一化与原币目标还原（含天猫/京东/小程序/SH-S01与CD-S01直营店）、6大促销节点拆解及财管双口径毛利对账。
产出：attachments/ 5份xlsx + deliverables/ 1份7-Sheet含真实Excel公式的xlsx + tmp/stats.json
"""
import json
import os
import re
import sys
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from xlsx_common import autowidth, style_header, wrap_all, write_title

TID = "7709037470616227625"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF = "2026-06-15"
CURRENCY_FX = {
    "USD": Decimal("7.10"),
    "EUR": Decimal("7.80"),
    "MXN": Decimal("0.41"),
    "CNY": Decimal("1.00"),
}

SECT_FONT = Font(bold=True, size=11, color="1F4E78")
SUB_FONT = Font(italic=True, size=10, color="333333")
TOT_FILL = PatternFill("solid", fgColor="EEF3FA")
WARN_FILL = PatternFill("solid", fgColor="FFF2CC")
OK_FILL = PatternFill("solid", fgColor="E2EFDA")
THIN_SIDE = Side(style="thin", color="D0D7DE")
CELL_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)


def d2(val):
    return Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def d4(val):
    return Decimal(str(val)).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


def f2(val):
    return float(d2(val))


def f4(val):
    return float(d4(val))


def dsum2(vals):
    return float(sum((Decimal(str(x)) for x in vals), Decimal("0.00")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


# ============ 1. 原始业务数据源（将分别写入附件01~05，后续强制从磁盘回读复算） ============

# 8大渠道定义（附件03 源数据）
# (ch_id, ch_name, region, currency, fx, growth_coeff, plat_fee_pct, fulfill_fee_pct, strategy_note)
CHANNELS_RAW = [
    ("CH-01", "Amazon US & Shopify美区", "北美跨境", "USD", 7.10, 1.12, 0.1500, 0.1250,
     "Amazon US 自营+VC 与 Shopify 独立站美区合并结算（USD），保持稳健扩盘与 Prime/大促转化"),
    ("CH-02", "TikTok Shop US", "北美跨境", "USD", 7.10, 1.45, 0.1000, 0.1150,
     "美国达人直播与短视频内容电商核心增量阵地（USD），2026H2 给予最高流量与货盘倾斜系数 1.45"),
    ("CH-03", "Amazon DE & Shopify EU", "欧洲跨境", "EUR", 7.80, 1.22, 0.1450, 0.1350,
     "2025 Q3起欧洲站持续放量（EUR统一结算），承接返校换季与黑五/圣诞高客单需求"),
    ("CH-04", "Mercado Libre MX", "拉美跨境", "MXN", 0.41, 1.38, 0.1600, 0.1400,
     "墨西哥站点高增速扩张（MXN结算），退出评估品类 CAT-07 基数为 0 且维持不准入"),
    ("CH-05", "天猫官方旗舰店", "国内公域", "CNY", 1.00, 1.04, 0.0750, 0.0650,
     "国内核心货架阵地（CNY），双11/双12基本盘稳健承接，注重毛利与会员复购"),
    ("CH-06", "京东自营/POP", "国内公域", "CNY", 1.00, 1.06, 0.0850, 0.0600,
     "国内标品刚需与大件仓配优势阵地（CNY），依托 211 时效提升纸尿裤/喂养/出行转化"),
    ("CH-07", "微信小程序私域", "国内私域", "CNY", 1.00, 1.28, 0.0200, 0.0650,
     "低平台抽佣高净毛利私域阵地（CNY），承担老客复购与效期敏感品（CM-50）会员定向消化"),
    ("CH-08", "国内直营体验店(SH-S01/CD-S01)", "国内线下", "CNY", 1.00, 1.10, 0.0150, 0.0950,
     "上海静安 SH-S01 与成都春熙 CD-S01 旗舰体验店（CNY），主抓高客单出行大件体验与同城自提"),
]

# 8大品类战略分级定义（附件01 Sheet1 源数据）
# (cat_id, cat_name, tier, band_lo, band_hi, owner, strategy_note)
CATEGORIES_RAW = [
    ("CAT-01", "婴幼儿消耗品", "重点投入", 0.2400, 0.3800, "周婷（品类经理）", "纸尿裤/拉拉裤/湿巾刚需高频高毛利，为核心利润与拉新压舱石"),
    ("CAT-02", "科学喂养器具", "重点投入", 0.2400, 0.3800, "周婷（品类经理）", "防胀气奶瓶/辅食机/学饮杯，TikTok与返校换季高爆发主赛道"),
    ("CAT-03", "婴童出行大件", "选择性投入", 0.1000, 0.2400, "陈锐（商品中心总监）", "含BB-1100合规冻结SKU，需控制盲目扩盘节奏，保障直营店及欧美毛利"),
    ("CAT-04", "睡眠家居寝具", "选择性投入", 0.1000, 0.2400, "林嘉（品类经理）", "有机棉四件套/护脊床垫/恒温分腿睡袋，聚焦秋冬换季与高客单"),
    ("CAT-05", "婴童敏肌洗护", "选择性投入", 0.1000, 0.2400, "林嘉（品类经理）", "高毛利潜力赛道，含CM-50效期警戒批次需于Q3优先消化去化"),
    ("CAT-06", "益智早教玩具", "维持观察", 0.0000, 0.1000, "许哲（增长策略经理）", "Q4圣诞与双12礼盒季节性强，控制常规期库存占用与增速上限"),
    ("CAT-07", "便携出行配件", "退出评估", -0.1500, 0.0000, "许哲（增长策略经理）", "长尾低毛利配件线，含2款停采清库SKU，严防断崖下跌导致残值报废"),
    ("CAT-08", "婴童四季棉服", "维持观察", 0.0000, 0.1000, "吴帆（品类运营经理）", "非标尺码退货率与换季折让拉低毛利，严控增速为高毛利核心线让渡额度"),
]

# 2025 H2 分品类 × 分渠道 原币实绩基数（单位：万元原币；附件01 Sheet2 源数据）
# 设计保证各渠道按汇率(USD=7.10, EUR=7.80, MXN=0.41, CNY=1.00)折算后精准汇总为整数/整百万元CNY
CH_ORIG_BASE = {
    "CAT-01": {"CH-01": 115.00, "CH-02": 65.00, "CH-03": 50.00, "CH-04": 500.00, "CH-05": 940.00, "CH-06": 680.00, "CH-07": 352.00, "CH-08": 155.00},
    "CAT-02": {"CH-01": 90.00,  "CH-02": 45.00, "CH-03": 40.00, "CH-04": 300.00, "CH-05": 600.00, "CH-06": 400.00, "CH-07": 206.50, "CH-08": 100.00},
    "CAT-03": {"CH-01": 110.00, "CH-02": 30.00, "CH-03": 55.00, "CH-04": 200.00, "CH-05": 540.00, "CH-06": 410.00, "CH-07": 125.00, "CH-08": 320.00},
    "CAT-04": {"CH-01": 50.00,  "CH-02": 25.00, "CH-03": 30.00, "CH-04": 150.00, "CH-05": 420.00, "CH-06": 260.00, "CH-07": 192.00, "CH-08": 100.00},
    "CAT-05": {"CH-01": 35.00,  "CH-02": 25.00, "CH-03": 15.00, "CH-04": 100.00, "CH-05": 380.00, "CH-06": 225.00, "CH-07": 231.00, "CH-08": 80.00},
    "CAT-06": {"CH-01": 35.00,  "CH-02": 20.00, "CH-03": 20.00, "CH-04": 100.00, "CH-05": 220.00, "CH-06": 140.00, "CH-07": 82.50,  "CH-08": 70.00},
    "CAT-07": {"CH-01": 15.00,  "CH-02": 5.00,  "CH-03": 10.00, "CH-04": 0.00,   "CH-05": 105.00, "CH-06": 65.00,  "CH-07": 35.00,  "CH-08": 25.00},
    "CAT-08": {"CH-01": 30.00,  "CH-02": 20.00, "CH-03": 25.00, "CH-04": 100.00, "CH-05": 520.00, "CH-06": 310.00, "CH-07": 249.00, "CH-08": 130.00},
}

# 32个SKU 2026 H2目标提报底稿（附件02 源数据）
# (sku_id, sku_name, cat_id, cat_name, status, shelf_days, base_25h2_cny, raw_draft_g, base_gm_25, cost_save_pp, promo_disc_pp, note)
SKUS_RAW = [
    # CAT-01 婴幼儿消耗品 (4000.00 万元)
    ("NB-DB01", "棉朵超薄透气纸尿裤日用NB", "CAT-01", "婴幼儿消耗品", "正常主推", 540, 1350.00, 0.2800, 0.5670, 0.0120, 0.0080, "核心拉新复购单品，供应链规模直采降本+1.2pp"),
    ("NB-DB02", "棉朵安睡夜用纸尿裤NB+", "CAT-01", "婴幼儿消耗品", "正常主推", 540, 1000.00, 0.3000, 0.5630, 0.0120, 0.0080, "高客单夜用升级款，私域与天猫旗舰店复购稳增"),
    ("NB-Pull", "棉朵云柔拉拉裤学步系列", "CAT-01", "婴幼儿消耗品", "正常主推", 540, 1050.00, 0.3200, 0.5590, 0.0140, 0.0080, "TikTok US及京东POP双高增长爆品"),
    ("FW-80",   "棉朵EDI纯水婴儿湿巾80抽", "CAT-01", "婴幼儿消耗品", "正常主推", 480, 600.00,  0.2750, 0.5810, 0.0100, 0.0060, "高频凑单连带款，全渠道大促搭配箱装"),
    # CAT-02 科学喂养器具 (2700.00 万元)
    ("BF-150",  "棉朵PPSU防胀气奶瓶150ml", "CAT-02", "科学喂养器具", "正常主推", 999, 720.00,  0.3100, 0.5140, 0.0100, 0.0080, "新生儿礼盒核心单品，美区与国内同步放量"),
    ("BF-250",  "棉朵PPSU防胀气奶瓶250ml", "CAT-02", "科学喂养器具", "正常主推", 999, 740.00,  0.3400, 0.5100, 0.0100, 0.0080, "大龄段换瓶刚需，TikTok直播间重点种草款"),
    ("FM-02",   "棉朵蒸搅一体辅食料理机", "CAT-02", "科学喂养器具", "正常主推", 999, 780.00,  0.3500, 0.5040, 0.0120, 0.0090, "返校换季辅食添加高峰，黑五/双11主力礼盒"),
    ("SC-250",  "棉朵重力球吸管学饮杯250ml", "CAT-02", "科学喂养器具", "正常主推", 999, 460.00,  0.3200, 0.5200, 0.0080, 0.0060, "幼儿园返校季必备，高频易耗配件带动复购"),
    # CAT-03 婴童出行大件 (2900.00 万元)
    ("BB-1000", "棉朵轻便航空折叠婴儿车", "CAT-03", "婴童出行大件", "正常主推", 999, 1020.00, 0.3200, 0.4360, 0.0080, 0.0080, "直营店SH-S01/CD-S01主力体验款，业务线提报高增"),
    ("BB-1100", "棉朵双人双向折叠婴儿车", "CAT-03", "婴童出行大件", "合规冻结", 999, 480.00,  0.1800, 0.4100, 0.0000, 0.0100, "欧/拉美新批次安全卡扣复检排队，按TG-02强制锁定增速0.00%"),
    ("CS-200",  "棉朵i-Size提篮式安全座椅", "CAT-03", "婴童出行大件", "正常主推", 999, 850.00,  0.3300, 0.4480, 0.0080, 0.0090, "欧洲站DE/EU合规大件主力，双11/黑五高单价冲击款"),
    ("MB-300",  "棉朵便携车载新生儿提篮", "CAT-03", "婴童出行大件", "正常主推", 999, 550.00,  0.2900, 0.4320, 0.0060, 0.0080, "北美母婴渠道稳定贡献款"),
    # CAT-04 睡眠家居寝具 (1800.00 万元)
    ("BS-400",  "棉朵A类有机棉四件套", "CAT-04", "睡眠家居寝具", "正常主推", 999, 580.00,  0.1600, 0.4840, 0.0080, 0.0070, "幼儿园返校午睡刚需品，稳健增长"),
    ("CM-90",   "棉朵3D透气护脊婴儿床垫", "CAT-04", "睡眠家居寝具", "正常主推", 999, 480.00,  0.1900, 0.4780, 0.0080, 0.0070, "大件睡眠联带销售，直营体验店口碑稳居前列"),
    ("SG-01",   "棉朵恒温有机棉分腿睡袋", "CAT-04", "睡眠家居寝具", "新品导入", 999, 420.00,  0.2800, 0.5020, 0.0060, 0.0060, "2026秋季换季核心新品，主打温控恒湿卖点"),
    ("MP-60",   "棉朵竹纤维防水隔尿垫", "CAT-04", "睡眠家居寝具", "正常主推", 999, 320.00,  0.1550, 0.4680, 0.0060, 0.0060, "高频家居耗材，稳健跟涨"),
    # CAT-05 婴童敏肌洗护 (1500.00 万元)
    ("BS-300",  "棉朵二类温和洗发沐浴露", "CAT-05", "婴童敏肌洗护", "正常主推", 365, 560.00,  0.2300, 0.5580, 0.0080, 0.0070, "敏肌家庭日常洗护核心品，全渠道均衡增长"),
    ("CM-50",   "棉朵氧化锌舒缓护臀膏50g", "CAT-05", "婴童敏肌洗护", "效期警戒", 148, 400.00,  0.1400, 0.5420, 0.0000, 0.0300, "剩余效期148天(<180天红线)，Q3折让-3.0pp加速私域清库"),
    ("BO-20",   "棉朵冷榨山茶花婴儿抚触油", "CAT-05", "婴童敏肌洗护", "新品导入", 540, 300.00,  0.3100, 0.5680, 0.0060, 0.0070, "高毛利秋冬季干燥护理新品，拉升品类毛利结构"),
    ("LT-120",  "棉朵神经酰胺敏肌润肤乳", "CAT-05", "婴童敏肌洗护", "正常主推", 420, 240.00,  0.1900, 0.5380, 0.0060, 0.0070, "秋冬换季保湿复购款"),
    # CAT-06 益智早教玩具 (1100.00 万元)
    ("TK-100",  "棉朵德国榉木早教积木组", "CAT-06", "益智早教玩具", "正常主推", 999, 380.00,  0.1400, 0.4820, 0.0060, 0.0080, "黑五/圣诞礼盒主力，受维持观察带上限约束"),
    ("SW-60",   "棉朵食品级触觉感统球", "CAT-06", "益智早教玩具", "正常主推", 999, 260.00,  0.1200, 0.4860, 0.0060, 0.0080, "低龄启蒙经典单品"),
    ("CB-08",   "棉朵双语声光早教布书礼盒", "CAT-06", "益智早教玩具", "正常主推", 999, 280.00,  0.1600, 0.4780, 0.0060, 0.0080, "圣诞馈赠热门礼盒，业务线提报乐观"),
    ("PM-04",   "棉朵加厚折叠防摔爬行垫", "CAT-06", "益智早教玩具", "正常主推", 999, 180.00,  0.1100, 0.4660, 0.0060, 0.0080, "体积重履约成本较高，维持平稳"),
    # CAT-07 便携出行配件 (450.00 万元)
    ("AC-01",   "棉朵老款推车挂钩收纳袋", "CAT-07", "便携出行配件", "停采清库", 999, 140.00, -0.3000, 0.4250, 0.0000, 0.0600, "停采清库老款，目标额锁死清库上限不参与上调"),
    ("AC-02",   "棉朵旧版便携奶瓶保温套", "CAT-07", "便携出行配件", "停采清库", 999, 110.00, -0.2500, 0.4200, 0.0000, 0.0600, "停采清库老款，目标额锁死清库上限不参与上调"),
    ("AC-03",   "棉朵通用婴儿车防雨防风罩", "CAT-07", "便携出行配件", "正常主推", 999, 120.00, -0.1200, 0.4150, 0.0050, 0.0100, "在售搭配配件，承接品类止跌调平配额"),
    ("AC-04",   "棉朵轻量化多功能妈咪包", "CAT-07", "便携出行配件", "正常主推", 999, 80.00,  -0.1500, 0.4100, 0.0050, 0.0100, "在售搭配配件，随出行大件搭售"),
    # CAT-08 婴童四季棉服 (1800.00 万元)
    ("CW-01",   "棉朵A类纯棉无骨连体哈衣", "CAT-08", "婴童四季棉服", "正常主推", 999, 640.00,  0.1600, 0.4220, 0.0040, 0.0120, "受尺码退换货率与换季折扣拖累，毛利率低于46%"),
    ("CW-02",   "棉朵秋冬防风夹棉外出抱服", "CAT-08", "婴童四季棉服", "正常主推", 999, 560.00,  0.1800, 0.4120, 0.0040, 0.0140, "冬季备货重、尾货折价风险高，TG-06重点压降"),
    ("CW-03",   "棉朵精梳棉防滑学步袜礼盒", "CAT-08", "婴童四季棉服", "正常主推", 999, 340.00,  0.1200, 0.4280, 0.0040, 0.0100, "基础棉品配套款"),
    ("CW-04",   "棉朵新生儿胎帽口水巾礼盒", "CAT-08", "婴童四季棉服", "正常主推", 999, 260.00,  0.1100, 0.4180, 0.0040, 0.0100, "常规礼盒配套款"),
]

# 6大时间窗/大促节点定义与分品类权重（附件04 源数据）
NODES_DEF = [
    ("N1", "Q3返校换季（7-9月）",     "Q3", "2026-07-01 ~ 2026-09-30", "涵盖秋季开学/换季刚需备货及CM-50效期先销清库"),
    ("N2", "Q4双11大促（10.20-11.15）", "Q4", "2026-10-20 ~ 2026-11-15", "国内天猫/京东/小程序核心蓄水与爆发节点"),
    ("N3", "Q4黑五网一（11.20-12.02）", "Q4", "2026-11-20 ~ 2026-12-02", "Amazon US/EU、Shopify、TikTok Shop US、ML MX跨境峰值"),
    ("N4", "Q4双12大促（12.03-12.14）", "Q4", "2026-12-03 ~ 2026-12-14", "国内年终返场大促与冬装/家居清补"),
    ("N5", "Q4圣诞礼遇季（12.15-12.26）", "Q4", "2026-12-15 ~ 2026-12-26", "欧美及拉美年末礼盒馈赠季（玩具/喂养/礼盒突出）"),
    ("N6", "Q4常规长尾日销（10月初及12月末）", "Q4", "2026-10-01~19 & 12-27~31", "非促平销期与年末盘点尾单"),
]

NODE_WEIGHTS_RAW = {
    "CAT-01": [0.3800, 0.2200, 0.1500, 0.1000, 0.0700, 0.0800],
    "CAT-02": [0.3600, 0.2100, 0.1600, 0.1100, 0.0800, 0.0800],
    "CAT-03": [0.3700, 0.2000, 0.1700, 0.0900, 0.0900, 0.0800],
    "CAT-04": [0.3900, 0.2000, 0.1300, 0.1200, 0.0800, 0.0800],
    "CAT-05": [0.4500, 0.1800, 0.1200, 0.1000, 0.0700, 0.0800],
    "CAT-06": [0.3000, 0.1700, 0.1600, 0.1300, 0.1700, 0.0700],
    "CAT-07": [0.4800, 0.1800, 0.1000, 0.1000, 0.0600, 0.0800],
    "CAT-08": [0.3500, 0.2200, 0.1100, 0.1500, 0.0900, 0.0800],
}

RULES_SPEC = [
    ("TG-01", "多币种实绩折算与基数核对", "统一汇报口径CNY（万元）",
     "Base_CNY(c,j) = round(Base_Orig(c,j) × FX(j), 2)；其中USD=7.10, EUR=7.80, MXN=0.41, CNY=1.00",
     "严禁原币数值直接加总；各品类8渠道折算CNY之和必须与附件02对应品类SKU基数之和残差=0.00"),
    ("TG-02", "SKU底稿聚合与合规冻结锁定", "汇总32个SKU得品类草稿增速g0",
     "若SKU状态='合规冻结'，审定草稿增速Eff_Draft_g=0.00%（覆写业务线虚高提报）；草稿目标=round(Base×(1+Eff_Draft_g),2)；g0=round(Σ草稿目标/Σ基数 - 1, 4)",
     "BB-1100虽被业务线提报+18.00%，但因安全认证复检必须先行锁死为0.00%再聚合CAT-03的g0"),
    ("TG-03", "战略分级增速带第一轮钳制(g0→g1)", "重点[24%,38%] / 选择性[10%,24%] / 维持[0%,10%] / 退出[-15%,0%]",
     "g1 = min(Upper_Band, max(Lower_Band, g0))；Pass1目标 = round(Base × (1 + g1), 2)",
     "超上限压降至上限、超下限抬升至下限；同时计算品类加权预期商品毛利率Cat_GM%=round(Σ(草稿目标×SKU预期毛利率)/Σ草稿目标, 4)"),
    ("TG-04", "SKU预期毛利率构成规则", "供应链降本与大促/效期/清库折让联动",
     "SKU_2026H2_GM% = round(Base_GM_25 + Cost_Save_pp - Promo_Clear_Disc_pp, 4)",
     "效期警戒SKU(CM-50)含-3.0pp效期去化折让；停采清库SKU(AC-01/02)含-6.0pp清库折让；合规冻结SKU(BB-1100)无降本"),
    ("TG-05", "集团校验双红线门禁", "规模区间与毛利底线双重校验",
     "红线1: 集团H2总GMV ∈ [18,500.00, 20,500.00]万元且同比>=+18.00%；红线2: 集团综合商品毛利率>=50.00%且高于2025H2基线；红线3: 分级计数=2/3/2/1",
     "先对Pass1(g1)执行全项校验；若总GMV达标但综合商品毛利率<50.00%，触发TG-06调平"),
    ("TG-06", "集团级毛利等额GMV腾挪调平(g1→g2)", "确定性一轮置换调平，不突破战略增速带",
     "若Pass1毛利率<50.00%：将所有「维持观察」级且Cat_GM%<46.00%且g1>0%的品类压降至g2=0.00%（释放ΔGMV）；将ΔGMV全额转移至「重点投入」级毛利率最高品类(CAT-01)，反算g2=round((Target_g1+ΔGMV)/Base - 1, 4)并校验<=38.00%",
     "CAT-06毛利率>=46.00%不压降，仅CAT-08压降至0.00%释放180.00万元转予CAT-01，实现等额GMV置换与毛利率跨过50.00%"),
    ("TG-07", "SKU级等比调平与尾差吸收", "对g2 != g0的品类执行SKU目标落地调平",
     "锁定「停采清库」与「合规冻结」SKU审定草稿目标不变；可调平系数k=(Cat_Target_g2 - Locked_Sum)/Adj_Draft_Sum；其余SKU按round(Draft×k,2)计算，四舍五入尾差由该品类草稿额最大可调平SKU吸收",
     "保证ΣSKU终版目标 == Cat_Target_g2（残差0.00），并核算SKU终版实算毛利额以校验结构微差"),
    ("TG-08", "渠道归一化、节点拆解与财务净毛利对账", "8渠道×8品类(64格) + 6节点×8品类(48格)",
     "渠道归一化权重W_cj=(Base_cj/Base_c×Coeff_j)/Σ_k(Base_ck/Base_c×Coeff_k)；目标CNY=round(Cat_Target×W_cj,2)，尾差归入最大渠道；目标原币=round(目标CNY/FX_j,2)；财务净贡献=商品毛利-平台佣金-履约费",
     "CAT-07在CH-04基数为0.00则目标保持0.00；节点拆解最大节点吸收尾差；Q3返校换季须优先承接CM-50效期消化"),
]

AC_SPEC = [
    ("AC-01", "多币种折算零错", "附件01全64单元格按USD=7.10/EUR=7.80/MXN=0.41/CNY=1.00折算CNY，与附件02品类基数和=16,250.00万元严格吻合"),
    ("AC-02", "合规冻结优先锁死", "CAT-03下BB-1100虽业务线提报+18.00%，须在汇总g0前强制锁死为0.00%，影响CAT-03草稿总额与调平系数"),
    ("AC-03", "四级增速带钳制完整", "准确识别4个被钳制品类（3个超上限压降：CAT-03/CAT-06/CAT-08；1个超下限抬升：CAT-07）与4个带内通过品类"),
    ("AC-04", "集团毛利触发与腾挪调平", "Pass1综合毛利率<50.00%触发TG-06；CAT-08压降至0.00%释放180.00万元转予CAT-01，Pass2毛利率达标>=50.00%且总GMV等额守恒"),
    ("AC-05", "SKU调平锁定与尾差闭合", "AC-01/AC-02停采清库及BB-1100合规冻结在SKU调平时锁定不动；32SKU终版之和==8品类终版之和==总目标"),
    ("AC-06", "8渠道归一化与原币还原", "64格渠道权重每品类和=100.00%，CNY目标和==品类目标，且提供USD/EUR/MXN/CNY原币目标；CH-04对CAT-07保持0.00"),
    ("AC-07", "6大促销节点与Q3Q4拆解", "覆盖Q3返校换季+Q4双11/黑五/双12/圣诞/长尾共6节点，8品类×6节点加总==集团总目标，体现CM-50 Q3优先去化"),
    ("AC-08", "7-Sheet交付物公式自洽", "交付工作簿7个Sheet齐全、使用真实Excel公式勾稽、财管双口径毛利对账桥残差=0.00"),
]


def put_styled_table(ws, start_row, headers, rows, fmts=None, widths=None, bold_last=False, col_fills=None):
    fmts = fmts or {}
    col_fills = col_fills or {}
    ncol = len(headers)
    for c_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=start_row, column=c_idx, value=h)
        cell.border = CELL_BORDER
    style_header(ws, start_row, ncol)
    r = start_row + 1
    for r_i, row_vals in enumerate(rows):
        is_last = bold_last and (r_i == len(rows) - 1)
        for c_idx, val in enumerate(row_vals, 1):
            cell = ws.cell(row=r, column=c_idx, value=val)
            cell.alignment = Alignment(wrap_text=True, vertical="center",
                                       horizontal="right" if isinstance(val, (int, float)) or (isinstance(val, str) and val.startswith("=") and c_idx in fmts) else "left")
            cell.border = CELL_BORDER
            if c_idx in fmts:
                cell.number_format = fmts[c_idx]
            if is_last:
                cell.font = Font(bold=True)
                cell.fill = TOT_FILL
            elif (r_i, c_idx) in col_fills:
                cell.fill = col_fills[(r_i, c_idx)]
        r += 1
    if widths:
        autowidth(ws, widths)
    return r


# ============ 2. 生成 5 份原始附件 (.xlsx) ============

def build_attachments():
    # 附件01: 2025H2全渠道品类经营基数与战略分级.xlsx
    wb1 = openpyxl.Workbook()
    ws1a = wb1.active
    ws1a.title = "品类战略分级与增速带"
    write_title(ws1a, f"棉朵BloomBaby · 2026 H2 8大核心品类战略分级与增速带约束（基准日 {ASOF}）", 7)
    put_styled_table(
        ws1a, 3,
        ["品类ID", "品类名称", "战略分级", "增速带下限", "增速带上限", "品类负责人", "战略定位与经营要求"],
        [[c[0], c[1], c[2], c[3], c[4], c[5], c[6]] for c in CATEGORIES_RAW],
        fmts={4: "0.00%", 5: "0.00%"},
        widths=[10, 16, 13, 12, 12, 18, 52],
    )

    ws1b = wb1.create_sheet("2025H2分品类渠道原币实绩")
    write_title(ws1b, "2025 H2（2025-07-01 ~ 2025-12-31）分品类×分渠道原币实绩明细（单位：万元原币，须按Sheet3汇率折算CNY）", 7)
    ch_map = {c[0]: c for c in CHANNELS_RAW}
    orig_rows = []
    for c in CATEGORIES_RAW:
        cid, cname = c[0], c[1]
        for ch in CHANNELS_RAW:
            chid, chname, _, curr, *_ = ch
            amt = CH_ORIG_BASE[cid][chid]
            note = "退出评估品类在墨西哥站无准入基数（保持0）" if (cid == "CAT-07" and chid == "CH-04") else f"2025H2 {curr} 实绩结算"
            orig_rows.append([cid, cname, chid, chname, curr, amt, note])
    put_styled_table(
        ws1b, 3,
        ["品类ID", "品类名称", "渠道ID", "渠道名称", "结算币种", "2025H2原币GMV(万元)", "口径备注"],
        orig_rows,
        fmts={6: "#,##0.00"},
        widths=[10, 16, 10, 30, 10, 20, 42],
    )

    ws1c = wb1.create_sheet("集团统一汇率锚点表")
    write_title(ws1c, "棉朵BloomBaby 2026 H2 目标设定集团统一汇率锚点", 4)
    put_styled_table(
        ws1c, 3,
        ["原币种", "折算CNY汇率", "适用渠道", "口径说明"],
        [
            ["USD", 7.10, "CH-01 Amazon US & Shopify美区；CH-02 TikTok Shop US", "集团汇率锚点，逐行round(原币×7.10, 2)"],
            ["EUR", 7.80, "CH-03 Amazon DE & Shopify EU", "欧洲区统一EUR结算，逐行round(原币×7.80, 2)"],
            ["MXN", 0.41, "CH-04 Mercado Libre MX", "拉美墨西哥比索结算，严禁未折算直接加总"],
            ["CNY", 1.00, "CH-05 天猫；CH-06 京东；CH-07 微信小程序；CH-08 SH-S01/CD-S01", "国内全渠道人民币直接计价"],
        ],
        fmts={2: "0.00"},
        widths=[10, 14, 54, 46],
    )
    wb1.save(os.path.join(ATT, "附件01_2025H2全渠道品类经营基数与战略分级.xlsx"))

    # 附件02: SKU级2026H2目标提报底稿.xlsx
    wb2 = openpyxl.Workbook()
    ws2a = wb2.active
    ws2a.title = "SKU级目标提报底稿"
    write_title(ws2a, f"2026 H2 32个核心SKU自下而上目标提报底稿（单位：万元CNY · 基准日 {ASOF}）", 12)
    put_styled_table(
        ws2a, 3,
        ["SKU编码", "SKU名称", "品类ID", "品类名称", "SKU状态", "剩余效期(天)",
         "2025H2基数(万元CNY)", "2026H2业务线提报增速", "2025H2基准毛利率",
         "供应链降本(pp)", "促销与清库折让(pp)", "状态与业务备注"],
        [list(s) for s in SKUS_RAW],
        fmts={7: "#,##0.00", 8: "0.00%", 9: "0.00%", 10: "0.00%", 11: "0.00%"},
        widths=[11, 26, 10, 15, 11, 12, 18, 19, 16, 14, 17, 46],
    )
    ws2b = wb2.create_sheet("异常SKU处理口径说明")
    write_title(ws2b, "SKU异常状态识别与审定规则（配合附件05 TG-02 / TG-04 / TG-07执行）", 4)
    put_styled_table(
        ws2b, 3,
        ["SKU状态", "涉及SKU", "对草稿增速与调平的影响", "对毛利率与节点的影响"],
        [
            ["合规冻结", "BB-1100 (CAT-03)", "业务线误报+18.00%，计算g0前必须强制覆写为0.00%，后续品类调平时锁定目标480.00万元不动", "无降本(0.00pp)，含1.00pp认证配合折让，预期毛利率40.20%"],
            ["停采清库", "AC-01, AC-02 (CAT-07)", "按提报负增长(-30%/-25%)计算草稿目标，在CAT-07止跌抬升调平时锁定目标不动", "清库折让6.00pp，预期毛利率分别为36.50%与36.00%"],
            ["效期警戒", "CM-50 (CAT-05)", "剩余效期148天(<180天红线)，正常参与提报与调平", "含3.00pp临期加速去化折让（预期毛利率51.20%），且须在Q3返校换季优先去化"],
            ["新品导入/正常主推", "其余28个SKU", "正常参与g0聚合与品类等比调平（最大可调平SKU吸收舍入尾差）", "预期毛利率 = 2025H2基准毛利率 + 供应链降本 - 促销折让"],
        ],
        widths=[18, 22, 54, 52],
    )
    wb2.save(os.path.join(ATT, "附件02_SKU级2026H2目标提报底稿.xlsx"))

    # 附件03: 全渠道增长系数与平台费率表.xlsx
    wb3 = openpyxl.Workbook()
    ws3a = wb3.active
    ws3a.title = "全渠道增长系数与费率"
    write_title(ws3a, "棉朵BloomBaby 2026 H2 全渠道增长倾斜系数与财务费用率口径", 9)
    put_styled_table(
        ws3a, 3,
        ["渠道ID", "渠道名称", "区域归属", "结算币种", "折算汇率",
         "2026H2增长倾斜系数", "平台佣金及支付费率", "仓储履约及头程费率", "运营策略说明"],
        [list(ch) for ch in CHANNELS_RAW],
        fmts={5: "0.00", 6: "0.00", 7: "0.00%", 8: "0.00%"},
        widths=[10, 30, 11, 10, 10, 17, 17, 17, 48],
    )
    ws3b = wb3.create_sheet("渠道折算与净毛利口径说明")
    write_title(ws3b, "渠道目标归一化与财务净贡献毛利折算说明", 3)
    put_styled_table(
        ws3b, 3,
        ["核对项", "公式定义", "边界要求"],
        [
            ["渠道权重归一化", "Norm_W(c,j) = (Base_CNY(c,j)/Base_CNY(c) × Coeff(j)) / Σ_k(...)", "每个品类8渠道Norm_W之和严格=100.00%"],
            ["渠道目标CNY与原币还原", "Target_CNY(c,j)=round(Cat_Target(c)×Norm_W(c,j),2)；Target_Orig(c,j)=round(Target_CNY(c,j)/FX(j),2)", "每品类舍入尾差由该品类Target_CNY最大渠道吸收；CAT-07在CH-04保持0.00"],
            ["财务净贡献毛利(财务口径)", "Net_Contrib(c,j) = SKU口径商品毛利(c,j) - Target_CNY(c,j)×(平台费率j + 履约费率j)", "实现货盘商品毛利与扣减渠道费用后财务净毛利的端到端调平对账"],
        ],
        widths=[26, 62, 54],
    )
    wb3.save(os.path.join(ATT, "附件03_全渠道增长系数与平台费率表.xlsx"))

    # 附件04: 2026H2大促节点日历与权重表.xlsx
    wb4 = openpyxl.Workbook()
    ws4a = wb4.active
    ws4a.title = "H2大促日历与节点定义"
    write_title(ws4a, "2026 H2（Q3返校换季 + Q4双11/黑五/双12/圣诞）六大时间窗日历定义", 5)
    put_styled_table(
        ws4a, 3,
        ["节点ID", "节点名称", "所属季度", "时间窗范围", "重点覆盖渠道与货盘波段"],
        [list(n) for n in NODES_DEF],
        widths=[10, 30, 10, 28, 56],
    )
    ws4b = wb4.create_sheet("分品类H2节点目标权重")
    write_title(ws4b, "2026 H2 分品类六大节点目标权重基准（每品类行合计严格 = 100.00%）", 9)
    nw_rows = []
    for c in CATEGORIES_RAW:
        cid, cname = c[0], c[1]
        ws = NODE_WEIGHTS_RAW[cid]
        nw_rows.append([cid, cname] + ws + [sum(ws)])
    put_styled_table(
        ws4b, 3,
        ["品类ID", "品类名称", "N1_Q3返校换季", "N2_Q4双11", "N3_Q4黑五网一", "N4_Q4双12", "N5_Q4圣诞季", "N6_Q4长尾日销", "H2权重合计"],
        nw_rows,
        fmts={i: "0.00%" for i in range(3, 10)},
        widths=[10, 16, 15, 13, 15, 13, 13, 15, 13],
    )
    wb4.save(os.path.join(ATT, "附件04_2026H2大促节点日历与权重表.xlsx"))

    # 附件05: 目标设定规则与集团校验标准.xlsx
    wb5 = openpyxl.Workbook()
    ws5a = wb5.active
    ws5a.title = "目标设定规则(TG-01~08)"
    write_title(ws5a, f"棉朵BloomBaby 2026 H2 品类经营目标设定权威规则手册（基准日 {ASOF}）", 5)
    put_styled_table(
        ws5a, 3,
        ["规则编号", "规则名称", "适用范围", "权威计算公式与阈值", "边界处置与审计要求"],
        [list(r) for r in RULES_SPEC],
        widths=[11, 28, 28, 62, 54],
    )
    ws5b = wb5.create_sheet("集团校验与验收标准(AC-01~08)")
    write_title(ws5b, "2026 H2 目标设定集团门禁阈值与验收标准", 3)
    put_styled_table(
        ws5b, 3,
        ["验收编号", "验收维度", "通过判定标准（0残差口径）"],
        [list(a) for a in AC_SPEC],
        widths=[11, 24, 90],
    )
    wb5.save(os.path.join(ATT, "附件05_目标设定规则与集团校验标准.xlsx"))


build_attachments()


# ============ 3. 从刚落盘的 5 份附件回读原始数据，自下而上全链路计算 ============

def compute_from_disk_attachments():
    w1 = openpyxl.load_workbook(os.path.join(ATT, "附件01_2025H2全渠道品类经营基数与战略分级.xlsx"), data_only=True)
    w2 = openpyxl.load_workbook(os.path.join(ATT, "附件02_SKU级2026H2目标提报底稿.xlsx"), data_only=True)
    w3 = openpyxl.load_workbook(os.path.join(ATT, "附件03_全渠道增长系数与平台费率表.xlsx"), data_only=True)
    w4 = openpyxl.load_workbook(os.path.join(ATT, "附件04_2026H2大促节点日历与权重表.xlsx"), data_only=True)

    # 读取汇率锚点
    fx_map = {}
    for row in w1["集团统一汇率锚点表"].iter_rows(min_row=4, values_only=True):
        if row[0]:
            fx_map[row[0]] = Decimal(str(row[1]))

    # 读取战略分级
    cats = []
    cat_meta = {}
    for row in w1["品类战略分级与增速带"].iter_rows(min_row=4, values_only=True):
        if row[0]:
            item = {
                "cat_id": row[0], "cat_name": row[1], "tier": row[2],
                "band_lo": float(row[3]), "band_hi": float(row[4]),
                "owner": row[5], "note": row[6],
            }
            cats.append(item)
            cat_meta[row[0]] = item

    # 读取 2025H2 分品类×渠道原币实绩并按汇率折算 CNY
    ch_orig_rows = []
    base_by_cat_ch = defaultdict(Decimal)
    base_by_cat_from_ch = defaultdict(Decimal)
    for row in w1["2025H2分品类渠道原币实绩"].iter_rows(min_row=4, values_only=True):
        if row[0]:
            cid, cname, chid, chname, curr, orig_amt, note = row
            fx = fx_map[curr]
            cny_amt = f2(Decimal(str(orig_amt)) * fx)
            ch_orig_rows.append({
                "cat_id": cid, "cat_name": cname, "ch_id": chid, "ch_name": chname,
                "currency": curr, "orig_25": f2(orig_amt), "fx": float(fx),
                "cny_25": cny_amt, "note": note,
            })
            base_by_cat_ch[(cid, chid)] = Decimal(str(cny_amt))
            base_by_cat_from_ch[cid] += Decimal(str(cny_amt))

    # 读取 32 个 SKU 底稿（TG-02 & TG-04）
    skus = []
    skus_by_cat = defaultdict(list)
    for row in w2["SKU级目标提报底稿"].iter_rows(min_row=4, values_only=True):
        if row[0]:
            sku_id, sku_name, cid, cname, status, shelf_days, base_cny, raw_g, gm25, cs, pd, note = row
            eff_g = 0.0 if status == "合规冻结" else float(raw_g)
            draft_target = f2(Decimal(str(base_cny)) * (Decimal("1") + Decimal(str(eff_g))))
            raw_unfrozen_target = f2(Decimal(str(base_cny)) * (Decimal("1") + Decimal(str(raw_g))))
            gm26 = f4(Decimal(str(gm25)) + Decimal(str(cs)) - Decimal(str(pd)))
            draft_gm_amt = f2(Decimal(str(draft_target)) * Decimal(str(gm26)))
            base_gm25_amt = f2(Decimal(str(base_cny)) * Decimal(str(gm25)))
            s_obj = {
                "sku_id": sku_id, "sku_name": sku_name, "cat_id": cid, "cat_name": cname,
                "status": status, "shelf_days": int(shelf_days),
                "base_25": f2(base_cny), "raw_draft_g": float(raw_g), "eff_draft_g": eff_g,
                "draft_target": draft_target, "raw_unfrozen_target": raw_unfrozen_target,
                "gm25": float(gm25), "cost_save": float(cs), "promo_disc": float(pd),
                "gm26": gm26, "draft_gm_amt": draft_gm_amt, "base_gm25_amt": base_gm25_amt,
                "locked": status in ("停采清库", "合规冻结"),
                "note": note,
            }
            skus.append(s_obj)
            skus_by_cat[cid].append(s_obj)

    # 校验附件01渠道汇总 == 附件02 SKU基数汇总（TG-01）
    for cid, meta in cat_meta.items():
        ch_sum = f2(base_by_cat_from_ch[cid])
        sku_sum = dsum2(s["base_25"] for s in skus_by_cat[cid])
        assert ch_sum == sku_sum, f"TG-01 Base mismatch {cid}: ch={ch_sum} vs sku={sku_sum}"
        meta["base_25"] = ch_sum

    # 读取渠道系数与费率（附件03）
    channels = []
    ch_meta = {}
    for row in w3["全渠道增长系数与费率"].iter_rows(min_row=4, values_only=True):
        if row[0]:
            obj = {
                "ch_id": row[0], "ch_name": row[1], "region": row[2],
                "currency": row[3], "fx": float(row[4]), "coeff": float(row[5]),
                "plat_fee": float(row[6]), "fulfill_fee": float(row[7]), "note": row[8],
            }
            channels.append(obj)
            ch_meta[row[0]] = obj

    # 读取大促节点权重（附件04）
    node_weights = {}
    for row in w4["分品类H2节点目标权重"].iter_rows(min_row=4, values_only=True):
        if row[0]:
            cid = row[0]
            ws = [float(x) for x in row[2:8]]
            assert abs(sum(ws) - 1.0) < 1e-6, f"Node weight sum != 1 for {cid}"
            node_weights[cid] = ws

    # Step 1-3: 计算品类 g0, g1, Pass1 目标与毛利 (TG-02, TG-03, TG-05)
    for c in cats:
        cid = c["cat_id"]
        lst = skus_by_cat[cid]
        base_25 = c["base_25"]
        draft_sum = dsum2(s["draft_target"] for s in lst)
        raw_unfrozen_sum = dsum2(s["raw_unfrozen_target"] for s in lst)
        draft_gm_sum = dsum2(s["draft_gm_amt"] for s in lst)
        base_gm25_sum = dsum2(s["base_gm25_amt"] for s in lst)

        g0 = f4(Decimal(str(draft_sum)) / Decimal(str(base_25)) - Decimal("1"))
        g0_unfrozen = f4(Decimal(str(raw_unfrozen_sum)) / Decimal(str(base_25)) - Decimal("1"))
        g1 = min(c["band_hi"], max(c["band_lo"], g0))
        if g0 > c["band_hi"]:
            clamp_flag = "超上限压降"
        elif g0 < c["band_lo"]:
            clamp_flag = "超下限抬升"
        else:
            clamp_flag = "带内通过"

        cat_gm26_pct = f4(Decimal(str(draft_gm_sum)) / Decimal(str(draft_sum)))
        cat_gm25_pct = f4(Decimal(str(base_gm25_sum)) / Decimal(str(base_25)))
        t1 = f2(Decimal(str(base_25)) * (Decimal("1") + Decimal(str(g1))))
        gm1 = f2(Decimal(str(t1)) * Decimal(str(cat_gm26_pct)))

        c.update({
            "draft_sum": draft_sum, "raw_unfrozen_sum": raw_unfrozen_sum,
            "g0": g0, "g0_unfrozen": g0_unfrozen, "g1": g1, "clamp_flag": clamp_flag,
            "cat_gm25_pct": cat_gm25_pct, "base_gm25_amt": base_gm25_sum,
            "cat_gm26_pct": cat_gm26_pct, "t1": t1, "gm1": gm1,
        })

    tot_base_25 = dsum2(c["base_25"] for c in cats)
    tot_base_gm25 = dsum2(c["base_gm25_amt"] for c in cats)
    base_gm25_rate = f4(Decimal(str(tot_base_gm25)) / Decimal(str(tot_base_25)))

    p1_gmv = dsum2(c["t1"] for c in cats)
    p1_gm = dsum2(c["gm1"] for c in cats)
    p1_gm_rate = f4(Decimal(str(p1_gm)) / Decimal(str(p1_gmv)))
    p1_yoy = f4(Decimal(str(p1_gmv)) / Decimal(str(tot_base_25)) - Decimal("1"))

    # Step 4: TG-06 集团级毛利等额GMV腾挪调平 (g1 -> g2)
    triggered_tg06 = p1_gm_rate < 0.5000
    shift_pool = Decimal("0.00")
    rebalance_drop_cats = []
    if triggered_tg06:
        for c in cats:
            if c["tier"] == "维持观察" and c["cat_gm26_pct"] < 0.4600 and c["g1"] > 0.0:
                rebalance_drop_cats.append(c["cat_id"])
                drop_target = f2(Decimal(str(c["base_25"])) * Decimal("1.00"))
                shift_pool += Decimal(str(c["t1"])) - Decimal(str(drop_target))
        priority_cands = [c for c in cats if c["tier"] == "重点投入" and c["g1"] < c["band_hi"]]
        receiver = max(priority_cands, key=lambda x: x["cat_gm26_pct"])
        receiver_id = receiver["cat_id"]
    else:
        receiver_id = None

    for c in cats:
        cid = c["cat_id"]
        if cid in rebalance_drop_cats:
            g2 = 0.0000
            t2 = f2(Decimal(str(c["base_25"])) * Decimal("1.00"))
            rebal_note = f"TG-06触发：维持观察且毛利率{c['cat_gm26_pct']*100:.2f}%<46%，增速{c['g1']*100:.2f}%→0.00%"
        elif cid == receiver_id:
            target_raw = Decimal(str(c["t1"])) + shift_pool
            g2 = f4(target_raw / Decimal(str(c["base_25"])) - Decimal("1"))
            assert g2 <= c["band_hi"], f"TG-06 receiver {cid} g2={g2} exceeds band_hi"
            t2 = f2(Decimal(str(c["base_25"])) * (Decimal("1") + Decimal(str(g2))))
            rebal_note = f"TG-06触发：承接等额调平额度+{float(shift_pool):.2f}万，增速{c['g1']*100:.2f}%→{g2*100:.2f}%"
        else:
            g2 = c["g1"]
            t2 = c["t1"]
            rebal_note = "无调平（维持g1）"
        gm2 = f2(Decimal(str(t2)) * Decimal(str(c["cat_gm26_pct"])))
        c.update({"g2": g2, "t2": t2, "gm2": gm2, "rebal_note": rebal_note})

    p2_gmv = dsum2(c["t2"] for c in cats)
    p2_gm = dsum2(c["gm2"] for c in cats)
    p2_gm_rate = f4(Decimal(str(p2_gm)) / Decimal(str(p2_gmv)))
    p2_yoy = f4(Decimal(str(p2_gmv)) / Decimal(str(tot_base_25)) - Decimal("1"))

    # Step 5: TG-07 SKU级等比调平与尾差吸收
    sku_rebal_log = []
    for c in cats:
        cid = c["cat_id"]
        lst = skus_by_cat[cid]
        t2 = c["t2"]
        locked_list = [s for s in lst if s["locked"]]
        adj_list = [s for s in lst if not s["locked"]]
        locked_sum = dsum2(s["draft_target"] for s in locked_list)
        adj_draft_sum = dsum2(s["draft_target"] for s in adj_list)
        adj_target = f2(Decimal(str(t2)) - Decimal(str(locked_sum)))
        k_adj = float(Decimal(str(adj_target)) / Decimal(str(adj_draft_sum)))

        for s in locked_list:
            s["k_adj"] = 1.0
            s["init_target"] = s["draft_target"]
            s["tail_diff"] = 0.00
            s["is_tail_anchor"] = False
            s["final_target"] = s["draft_target"]
            s["final_gm_amt"] = f2(Decimal(str(s["final_target"])) * Decimal(str(s["gm26"])))

        anchor_sku = max(adj_list, key=lambda x: (x["draft_target"], x["sku_id"]))
        init_sum = Decimal("0.00")
        for s in adj_list:
            s["k_adj"] = round(k_adj, 6)
            s["init_target"] = f2(Decimal(str(s["draft_target"])) * Decimal(str(adj_target)) / Decimal(str(adj_draft_sum)))
            init_sum += Decimal(str(s["init_target"]))
        tail = f2(Decimal(str(adj_target)) - init_sum)
        for s in adj_list:
            if s["sku_id"] == anchor_sku["sku_id"]:
                s["is_tail_anchor"] = True
                s["tail_diff"] = tail
                s["final_target"] = f2(Decimal(str(s["init_target"])) + Decimal(str(tail)))
            else:
                s["is_tail_anchor"] = False
                s["tail_diff"] = 0.00
                s["final_target"] = s["init_target"]
            s["final_gm_amt"] = f2(Decimal(str(s["final_target"])) * Decimal(str(s["gm26"])))

        sku_fin_sum = dsum2(s["final_target"] for s in lst)
        assert sku_fin_sum == t2, f"SKU rebalance sum mismatch {cid}: {sku_fin_sum} vs {t2}"
        sku_fin_gm = dsum2(s["final_gm_amt"] for s in lst)
        c["sku_fin_gm"] = sku_fin_gm
        c["sku_fin_gm_pct"] = f4(Decimal(str(sku_fin_gm)) / Decimal(str(t2)))
        c["k_adj"] = round(k_adj, 6)
        sku_rebal_log.append({
            "cat_id": cid, "cat_name": c["cat_name"], "t2": t2,
            "locked_skus": [s["sku_id"] for s in locked_list],
            "locked_sum": locked_sum, "adj_draft_sum": adj_draft_sum, "adj_target": adj_target,
            "k_adj": round(k_adj, 6), "anchor_sku": anchor_sku["sku_id"], "tail_diff": tail,
        })

    sku_tot_gmv = dsum2(s["final_target"] for s in skus)
    sku_tot_gm = dsum2(s["final_gm_amt"] for s in skus)
    sku_tot_gm_rate = f4(Decimal(str(sku_tot_gm)) / Decimal(str(sku_tot_gmv)))

    # Step 6: TG-08 8渠道归一化与原币还原 + 财务净贡献毛利对账
    ch_cells = []
    ch_tail_log = []
    for c in cats:
        cid = c["cat_id"]
        t2 = c["t2"]
        cat_gm_pct = c["sku_fin_gm_pct"]
        cat_ch_rows = [r for r in ch_orig_rows if r["cat_id"] == cid]
        raw_ws = []
        for r in cat_ch_rows:
            ch = ch_meta[r["ch_id"]]
            share_25 = Decimal(str(r["cny_25"])) / Decimal(str(c["base_25"]))
            rw = share_25 * Decimal(str(ch["coeff"]))
            r["share_25"] = float(share_25)
            r["coeff"] = ch["coeff"]
            r["raw_w"] = float(rw)
            raw_ws.append(rw)
        rw_sum = sum(raw_ws)
        for r, rw in zip(cat_ch_rows, raw_ws):
            nw = rw / rw_sum
            r["norm_w"] = float(nw)
            r["init_cny"] = f2(Decimal(str(t2)) * nw)

        anchor_ch = max(cat_ch_rows, key=lambda x: (x["init_cny"], x["ch_id"]))
        init_ch_sum = dsum2(r["init_cny"] for r in cat_ch_rows)
        ch_tail = f2(Decimal(str(t2)) - Decimal(str(init_ch_sum)))
        for r in cat_ch_rows:
            ch = ch_meta[r["ch_id"]]
            if r["ch_id"] == anchor_ch["ch_id"]:
                r["is_tail_anchor"] = True
                r["tail_diff"] = ch_tail
                r["target_cny"] = f2(Decimal(str(r["init_cny"])) + Decimal(str(ch_tail)))
            else:
                r["is_tail_anchor"] = False
                r["tail_diff"] = 0.00
                r["target_cny"] = r["init_cny"]
            r["target_orig"] = f2(Decimal(str(r["target_cny"])) / Decimal(str(ch["fx"])))
            r["cat_sku_gm_pct"] = cat_gm_pct
            r["merch_gm_amt"] = f2(Decimal(str(r["target_cny"])) * Decimal(str(cat_gm_pct)))
            r["plat_fee_rate"] = ch["plat_fee"]
            r["fulfill_fee_rate"] = ch["fulfill_fee"]
            r["plat_fee_amt"] = f2(Decimal(str(r["target_cny"])) * Decimal(str(ch["plat_fee"])))
            r["fulfill_fee_amt"] = f2(Decimal(str(r["target_cny"])) * Decimal(str(ch["fulfill_fee"])))
            r["net_contrib_amt"] = f2(Decimal(str(r["merch_gm_amt"])) - Decimal(str(r["plat_fee_amt"])) - Decimal(str(r["fulfill_fee_amt"])))
            ch_cells.append(r)

        assert dsum2(r["target_cny"] for r in cat_ch_rows) == t2
        ch_tail_log.append({
            "cat_id": cid, "anchor_ch": anchor_ch["ch_id"], "tail_diff": ch_tail,
            "sum_cny": dsum2(r["target_cny"] for r in cat_ch_rows),
        })

    # Step 7: 6大促销节点与Q3/Q4拆解
    node_rows = []
    node_tail_log = []
    for c in cats:
        cid = c["cat_id"]
        t2 = c["t2"]
        ws = node_weights[cid]
        init_ns = [f2(Decimal(str(t2)) * Decimal(str(w))) for w in ws]
        anchor_idx = max(range(6), key=lambda i: (init_ns[i], -i))
        n_tail = f2(Decimal(str(t2)) - Decimal(str(sum(Decimal(str(x)) for x in init_ns))))
        fin_ns = list(init_ns)
        fin_ns[anchor_idx] = f2(Decimal(str(fin_ns[anchor_idx])) + Decimal(str(n_tail)))
        assert dsum2(fin_ns) == t2
        q3_amt = fin_ns[0]
        q4_amt = dsum2(fin_ns[1:])
        node_rows.append({
            "cat_id": cid, "cat_name": c["cat_name"], "t2": t2,
            "weights": ws, "init_nodes": init_ns, "fin_nodes": fin_ns,
            "anchor_node": NODES_DEF[anchor_idx][0], "anchor_idx": anchor_idx, "tail_diff": n_tail,
            "q3_amt": q3_amt, "q4_amt": q4_amt,
            "q3_share": f4(Decimal(str(q3_amt)) / Decimal(str(t2))),
            "q4_share": f4(Decimal(str(q4_amt)) / Decimal(str(t2))),
        })
        node_tail_log.append({"cat_id": cid, "anchor_node": NODES_DEF[anchor_idx][0], "tail_diff": n_tail})

    # 渠道维度汇总
    ch_summary = []
    for ch in channels:
        chid = ch["ch_id"]
        sub = [r for r in ch_cells if r["ch_id"] == chid]
        o25 = dsum2(r["orig_25"] for r in sub)
        c25 = dsum2(r["cny_25"] for r in sub)
        c26 = dsum2(r["target_cny"] for r in sub)
        o26 = f2(Decimal(str(c26)) / Decimal(str(ch["fx"])))
        o26_rowsum = dsum2(r["target_orig"] for r in sub)
        mgm = dsum2(r["merch_gm_amt"] for r in sub)
        pfee = dsum2(r["plat_fee_amt"] for r in sub)
        ffee = dsum2(r["fulfill_fee_amt"] for r in sub)
        nc = dsum2(r["net_contrib_amt"] for r in sub)
        ch_summary.append({
            "ch_id": chid, "ch_name": ch["ch_name"], "region": ch["region"],
            "currency": ch["currency"], "fx": ch["fx"], "coeff": ch["coeff"],
            "orig_25": o25, "cny_25": c25, "cny_26": c26,
            "orig_26_from_tot": o26, "orig_26_rowsum": o26_rowsum,
            "yoy": f4(Decimal(str(c26)) / Decimal(str(c25)) - Decimal("1")),
            "share_26": f4(Decimal(str(c26)) / Decimal(str(p2_gmv))),
            "merch_gm_amt": mgm, "plat_fee_amt": pfee, "fulfill_fee_amt": ffee,
            "net_contrib_amt": nc, "net_contrib_pct": f4(Decimal(str(nc)) / Decimal(str(c26))),
        })

    # 节点汇总
    node_totals = [dsum2(nr["fin_nodes"][i] for nr in node_rows) for i in range(6)]
    q3_total = dsum2(nr["q3_amt"] for nr in node_rows)
    q4_total = dsum2(nr["q4_amt"] for nr in node_rows)
    assert dsum2(node_totals) == p2_gmv
    assert f2(Decimal(str(q3_total)) + Decimal(str(q4_total))) == p2_gmv

    # 战略分级汇总
    tier_order = ["重点投入", "选择性投入", "维持观察", "退出评估"]
    tier_summary = []
    for tname in tier_order:
        sub = [c for c in cats if c["tier"] == tname]
        b25 = dsum2(c["base_25"] for c in sub)
        t2_s = dsum2(c["t2"] for c in sub)
        gm_s = dsum2(c["sku_fin_gm"] for c in sub)
        tier_summary.append({
            "tier": tname, "count": len(sub),
            "base_25": b25, "target_26": t2_s,
            "inc_gmv": f2(Decimal(str(t2_s)) - Decimal(str(b25))),
            "yoy": f4(Decimal(str(t2_s)) / Decimal(str(b25)) - Decimal("1")),
            "share_26": f4(Decimal(str(t2_s)) / Decimal(str(p2_gmv))),
            "sku_gm_amt": gm_s, "sku_gm_pct": f4(Decimal(str(gm_s)) / Decimal(str(t2_s))),
        })

    tot_plat_fee = dsum2(r["plat_fee_amt"] for r in ch_cells)
    tot_fulfill_fee = dsum2(r["fulfill_fee_amt"] for r in ch_cells)
    tot_ch_merch_gm = dsum2(r["merch_gm_amt"] for r in ch_cells)
    tot_net_contrib = dsum2(r["net_contrib_amt"] for r in ch_cells)
    net_contrib_rate = f4(Decimal(str(tot_net_contrib)) / Decimal(str(p2_gmv)))

    return {
        "asof": ASOF,
        "cats": cats,
        "skus": skus,
        "channels": channels,
        "ch_cells": ch_cells,
        "ch_summary": ch_summary,
        "node_rows": node_rows,
        "node_totals": node_totals,
        "q3_total": q3_total,
        "q4_total": q4_total,
        "tier_summary": tier_summary,
        "sku_rebal_log": sku_rebal_log,
        "ch_tail_log": ch_tail_log,
        "node_tail_log": node_tail_log,
        "group": {
            "base_25_gmv": tot_base_25,
            "base_25_gm": tot_base_gm25,
            "base_25_gm_rate": base_gm25_rate,
            "pass1_gmv": p1_gmv,
            "pass1_yoy": p1_yoy,
            "pass1_gm": p1_gm,
            "pass1_gm_rate": p1_gm_rate,
            "pass1_gm_pass": p1_gm_rate >= 0.5000,
            "triggered_tg06": triggered_tg06,
            "shift_pool_gmv": float(shift_pool),
            "pass2_gmv": p2_gmv,
            "pass2_yoy": p2_yoy,
            "pass2_gm": p2_gm,
            "pass2_gm_rate": p2_gm_rate,
            "sku_final_gmv": sku_tot_gmv,
            "sku_final_gm": sku_tot_gm,
            "sku_final_gm_rate": sku_tot_gm_rate,
            "sku_vs_cat_gm_diff": f2(Decimal(str(sku_tot_gm)) - Decimal(str(p2_gm))),
            "ch_merch_gm": tot_ch_merch_gm,
            "ch_merch_vs_sku_diff": f2(Decimal(str(tot_ch_merch_gm)) - Decimal(str(sku_tot_gm))),
            "plat_fee_total": tot_plat_fee,
            "fulfill_fee_total": tot_fulfill_fee,
            "net_contrib_total": tot_net_contrib,
            "net_contrib_rate": net_contrib_rate,
        },
    }


D = compute_from_disk_attachments()
G = D["group"]


# ============ 4. 生成含真实 Excel 公式的 7-Sheet 交付工作簿 ============

def build_deliverable():
    wb = openpyxl.Workbook()
    S1 = "汇总指标与集团校验"
    S2 = "品类目标总表与毛利调平"
    S3 = "SKU底稿与等比调平"
    S4 = "全渠道原币与CNY拆解"
    S5 = "大促节点与Q3Q4拆解"
    S6 = "集团口径调平与尾差说明"
    S7 = "异常边界与业务洞察"

    # ---- Sheet 2: 品类目标总表与毛利调平 (先构表以确定绝对坐标, 再放回合适Sheet顺序) ----
    ws1 = wb.active
    ws1.title = S1
    ws2 = wb.create_sheet(S2)
    ws3 = wb.create_sheet(S3)
    ws4 = wb.create_sheet(S4)
    ws5 = wb.create_sheet(S5)
    ws6 = wb.create_sheet(S6)
    ws7 = wb.create_sheet(S7)

    # --- 构建 Sheet 4 (全渠道原币与CNY拆解) 64行: Rows 4..67, Total Row 68 ---
    write_title(ws4, f"2026 H2 全渠道原币与 CNY 拆解及财务净贡献测算（64单元 · 统一汇率 USD=7.10/EUR=7.80/MXN=0.41 · 基准日 {ASOF}）", 23)
    ws4.cell(row=2, column=1, value="全部计算列采用真实Excel公式关联品类终版目标，每品类舍入尾差由最大渠道吸收，残差=0.00。").font = SUB_FONT
    s4_hdr = [
        "品类ID", "品类名称", "渠道ID", "渠道名称", "结算币种", "2025H2原币(万)", "折算汇率",
        "2025H2折算CNY(万)", "增长系数", "2025品类占比", "Raw权重", "归一化2026权重",
        "初算目标CNY(万)", "尾差调平(万)", "终版目标CNY(万)", "终版目标原币(万)",
        "品类SKU毛利率", "商品毛利额CNY(万)", "平台佣金率", "平台佣金费CNY(万)",
        "履约费率", "履约仓储费CNY(万)", "财务净贡献毛利CNY(万)",
    ]
    s4_rows = []
    for idx, r in enumerate(D["ch_cells"]):
        er = 4 + idx
        cid = r["cat_id"]
        c_rows_idx = [4 + i for i, x in enumerate(D["ch_cells"]) if x["cat_id"] == cid]
        c_start, c_end = min(c_rows_idx), max(c_rows_idx)
        cat_target_ref = f"INDEX('{S2}'!$P$4:$P$11,MATCH(A{er},'{S2}'!$A$4:$A$11,0))"
        cat_gm_ref = f"INDEX('{S2}'!$R$4:$R$11,MATCH(A{er},'{S2}'!$A$4:$A$11,0))/{cat_target_ref}"
        tail_formula = f"={cat_target_ref}-SUMIFS($M$4:$M$67,$A$4:$A$67,A{er})" if r["is_tail_anchor"] else 0.0
        s4_rows.append([
            r["cat_id"], r["cat_name"], r["ch_id"], r["ch_name"], r["currency"],
            r["orig_25"], r["fx"],
            f"=ROUND(F{er}*G{er},2)",
            r["coeff"],
            f"=H{er}/SUMIFS($H$4:$H$67,$A$4:$A$67,A{er})",
            f"=J{er}*I{er}",
            f"=K{er}/SUMIFS($K$4:$K$67,$A$4:$A$67,A{er})",
            f"=ROUND({cat_target_ref}*L{er},2)",
            tail_formula,
            f"=M{er}+N{er}",
            f"=ROUND(O{er}/G{er},2)",
            f"={cat_gm_ref}",
            f"=ROUND(O{er}*Q{er},2)",
            r["plat_fee_rate"],
            f"=ROUND(O{er}*S{er},2)",
            r["fulfill_fee_rate"],
            f"=ROUND(O{er}*U{er},2)",
            f"=R{er}-T{er}-V{er}",
        ])
    s4_rows.append([
        "合计", "全品类全渠道", "ALL", "8渠道汇总", "CNY统一",
        "—", "—", "=SUM(H4:H67)", "—", "—", "—", "—",
        "=SUM(M4:M67)", "=SUM(N4:N67)", "=SUM(O4:O67)", "—",
        "=R68/O68", "=SUM(R4:R67)", "=T68/O68", "=SUM(T4:T67)",
        "=V68/O68", "=SUM(V4:V67)", "=SUM(W4:W67)",
    ])
    r4_next = put_styled_table(
        ws4, 3, s4_hdr, s4_rows,
        fmts={6: "#,##0.00", 7: "0.00", 8: "#,##0.00", 9: "0.00", 10: "0.00%", 11: "0.0000", 12: "0.00%",
              13: "#,##0.00", 14: "0.00", 15: "#,##0.00", 16: "#,##0.00", 17: "0.00%", 18: "#,##0.00",
              19: "0.00%", 20: "#,##0.00", 21: "0.00%", 22: "#,##0.00", 23: "#,##0.00"},
        widths=[9, 15, 9, 28, 9, 14, 9, 16, 10, 11, 10, 13, 15, 11, 15, 15, 13, 16, 11, 15, 10, 15, 18],
        bold_last=True,
    )
    # 渠道汇总透视表 (Row 70..)
    ws4.cell(row=r4_next + 1, column=1, value="分渠道汇总对比表（2025H2 vs 2026H2 含原币目标指引与净贡献毛利）").font = SECT_FONT
    ch_sum_hdr = ["渠道ID", "渠道名称", "币种", "汇率", "系数", "2025H2原币(万)", "2025H2折算CNY(万)",
                  "2026H2目标CNY(万)", "2026H2目标原币(万)", "同比增速", "渠道占比",
                  "商品毛利CNY(万)", "平台佣金CNY(万)", "履约费CNY(万)", "财务净贡献CNY(万)", "净贡献率"]
    ch_sum_rows = []
    start_cs = r4_next + 3
    for i, ch in enumerate(D["channels"]):
        cr = start_cs + i
        ch_sum_rows.append([
            ch["ch_id"], ch["ch_name"], ch["currency"], ch["fx"], ch["coeff"],
            f"=SUMIFS($F$4:$F$67,$C$4:$C$67,A{cr})",
            f"=SUMIFS($H$4:$H$67,$C$4:$C$67,A{cr})",
            f"=SUMIFS($O$4:$O$67,$C$4:$C$67,A{cr})",
            f"=ROUND(H{cr}/D{cr},2)",
            f"=H{cr}/G{cr}-1",
            f"=H{cr}/$H${start_cs+8}",
            f"=SUMIFS($R$4:$R$67,$C$4:$C$67,A{cr})",
            f"=SUMIFS($T$4:$T$67,$C$4:$C$67,A{cr})",
            f"=SUMIFS($V$4:$V$67,$C$4:$C$67,A{cr})",
            f"=SUMIFS($W$4:$W$67,$C$4:$C$67,A{cr})",
            f"=O{cr}/H{cr}",
        ])
    tot_cs = start_cs + 8
    ch_sum_rows.append([
        "合计", "全渠道8大平台", "CNY统一", "—", "—", "—",
        f"=SUM(G{start_cs}:G{tot_cs-1})", f"=SUM(H{start_cs}:H{tot_cs-1})", "—",
        f"=H{tot_cs}/G{tot_cs}-1", "100.00%",
        f"=SUM(L{start_cs}:L{tot_cs-1})", f"=SUM(M{start_cs}:M{tot_cs-1})",
        f"=SUM(N{start_cs}:N{tot_cs-1})", f"=SUM(O{start_cs}:O{tot_cs-1})",
        f"=O{tot_cs}/H{tot_cs}",
    ])
    put_styled_table(
        ws4, r4_next + 2, ch_sum_hdr, ch_sum_rows,
        fmts={4: "0.00", 5: "0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00",
              10: "0.00%", 11: "0.00%", 12: "#,##0.00", 13: "#,##0.00", 14: "#,##0.00", 15: "#,##0.00", 16: "0.00%"},
        bold_last=True,
    )

    # --- 构建 Sheet 3 (SKU底稿与等比调平) 32行: Rows 4..35, Total Row 36 ---
    write_title(ws3, f"2026 H2 32个核心 SKU 目标底稿聚合、异常锁定与等比调平表（单位：万元CNY · 基准日 {ASOF}）", 21)
    ws3.cell(row=2, column=1, value="合规冻结(BB-1100)在审定草稿增速列强制覆写为0.00%；停采清库(AC-01/AC-02)与BB-1100锁定不动；尾差由最大可调平SKU吸收。").font = SUB_FONT
    s3_hdr = [
        "SKU编码", "SKU名称", "品类ID", "品类名称", "SKU状态", "剩余效期(天)",
        "2025H2基数(万)", "提报增速", "审定草稿增速", "审定草稿目标(万)",
        "2025H2毛利率", "降本(pp)", "折让(pp)", "2026H2预期毛利率", "草稿毛利额(万)",
        "调平锁定状态", "品类调平系数k", "初算调平目标(万)", "尾差调平(万)", "终版目标GMV(万)", "终版SKU毛利额(万)",
    ]
    s3_rows = []
    for idx, s in enumerate(D["skus"]):
        er = 4 + idx
        cat_t2_ref = f"INDEX('{S2}'!$P$4:$P$11,MATCH(C{er},'{S2}'!$A$4:$A$11,0))"
        k_formula = (
            f'=IF(P{er}="锁定不调",1,'
            f'({cat_t2_ref}-SUMIFS($J$4:$J$35,$C$4:$C$35,C{er},$P$4:$P$35,"锁定不调"))'
            f'/SUMIFS($J$4:$J$35,$C$4:$C$35,C{er},$P$4:$P$35,"参与调平"))'
        )
        tail_formula = f"={cat_t2_ref}-SUMIFS($R$4:$R$35,$C$4:$C$35,C{er})" if s["is_tail_anchor"] else 0.0
        s3_rows.append([
            s["sku_id"], s["sku_name"], s["cat_id"], s["cat_name"], s["status"], s["shelf_days"],
            s["base_25"], s["raw_draft_g"],
            f'=IF(E{er}="合规冻结",0,H{er})',
            f"=ROUND(G{er}*(1+I{er}),2)",
            s["gm25"], s["cost_save"], s["promo_disc"],
            f"=ROUND(K{er}+L{er}-M{er},4)",
            f"=ROUND(J{er}*N{er},2)",
            f'=IF(OR(E{er}="停采清库",E{er}="合规冻结"),"锁定不调","参与调平")',
            k_formula,
            f'=IF(P{er}="锁定不调",J{er},ROUND(J{er}*Q{er},2))',
            tail_formula,
            f"=R{er}+S{er}",
            f"=ROUND(T{er}*N{er},2)",
        ])
    s3_rows.append([
        "合计", "32个核心SKU总计", "ALL", "8大品类", "含3锁定+1效期", "—",
        "=SUM(G4:G35)", "—", "=J36/G36-1", "=SUM(J4:J35)",
        "=SUMPRODUCT(G4:G35,K4:K35)/G36", "—", "—", "=U36/T36", "=SUM(O4:O35)",
        "—", "—", "=SUM(R4:R35)", "=SUM(S4:S35)", "=SUM(T4:T35)", "=SUM(U4:U35)",
    ])
    put_styled_table(
        ws3, 3, s3_hdr, s3_rows,
        fmts={7: "#,##0.00", 8: "0.00%", 9: "0.00%", 10: "#,##0.00",
              11: "0.00%", 12: "0.00%", 13: "0.00%", 14: "0.00%", 15: "#,##0.00",
              17: "0.000000", 18: "#,##0.00", 19: "0.00", 20: "#,##0.00", 21: "#,##0.00"},
        widths=[10, 26, 9, 14, 11, 11, 14, 10, 12, 15, 12, 10, 10, 15, 14, 12, 13, 15, 11, 15, 16],
        bold_last=True,
    )

    # --- 构建 Sheet 2 (品类目标总表与毛利调平) Rows 4..11, Total Row 12 ---
    write_title(ws2, f"2026 H2 8大核心品类滚动经营目标设定总表（g0 → g1 战略钳制 → g2 集团毛利调平 · 基准日 {ASOF}）", 18)
    ws2.cell(row=2, column=1, value="所有基数、草稿、钳制、集团调平及SKU实算毛利全部使用Excel公式实时勾稽。").font = SUB_FONT
    s2_hdr = [
        "品类ID", "品类名称", "战略分级", "增速下限", "增速上限",
        "2025H2基数(万)", "审定草稿目标(万)", "草稿增速g0", "Pass1增速g1", "战略钳制判定",
        "Pass1目标GMV(万)", "品类预期毛利率", "Pass1毛利额(万)",
        "终版增速g2", "集团调平说明(TG-06)", "终版目标GMV(万)", "品类口径毛利额(万)", "SKU调平后实算毛利额(万)",
    ]
    s2_rows = []
    for idx, c in enumerate(D["cats"]):
        er = 4 + idx
        n_expr = (
            f'=IF($M$12/$K$12>=0.5,I{er},'
            f'IF(AND(C{er}="维持观察",L{er}<0.46,I{er}>0),0,'
            f'IF(A{er}="CAT-01",ROUND((K{er}+SUMIFS($K$4:$K$11,$C$4:$C$11,"维持观察",$L$4:$L$11,"<0.46")'
            f'-SUMIFS($F$4:$F$11,$C$4:$C$11,"维持观察",$L$4:$L$11,"<0.46"))/F{er}-1,4),I{er})))'
        )
        o_expr = f'=IF(N{er}=I{er},"无调平(维持g1)",IF(N{er}<I{er},"TG-06压降至0.00%释放额度","TG-06等额承接高毛利额度"))'
        s2_rows.append([
            c["cat_id"], c["cat_name"], c["tier"], c["band_lo"], c["band_hi"],
            f"=SUMIFS('{S4}'!$H$4:$H$67,'{S4}'!$A$4:$A$67,A{er})",
            f"=SUMIFS('{S3}'!$J$4:$J$35,'{S3}'!$C$4:$C$35,A{er})",
            f"=ROUND(G{er}/F{er}-1,4)",
            f"=MIN(E{er},MAX(D{er},H{er}))",
            f'=IF(H{er}>E{er},"超上限压降",IF(H{er}<D{er},"超下限抬升","带内通过"))',
            f"=ROUND(F{er}*(1+I{er}),2)",
            f"=ROUND(SUMIFS('{S3}'!$O$4:$O$35,'{S3}'!$C$4:$C$35,A{er})/G{er},4)",
            f"=ROUND(K{er}*L{er},2)",
            n_expr,
            o_expr,
            f"=ROUND(F{er}*(1+N{er}),2)",
            f"=ROUND(P{er}*L{er},2)",
            f"=SUMIFS('{S3}'!$U$4:$U$35,'{S3}'!$C$4:$C$35,A{er})",
        ])
    s2_rows.append([
        "合计", "全品类8大核心线", "2/3/2/1", "—", "—",
        "=SUM(F4:F11)", "=SUM(G4:G11)", "=G12/F12-1", "=K12/F12-1", "4钳制+4带内",
        "=SUM(K4:K11)", "=Q12/P12", "=SUM(M4:M11)",
        "=P12/F12-1", "Pass1 49.79%→Pass2 50.06%", "=SUM(P4:P11)", "=SUM(Q4:Q11)", "=SUM(R4:R11)",
    ])
    # fix Pass1 text label dynamically or keep clean static description in row 12? Even better: formula for col O12!
    s2_rows[-1][14] = '=TEXT(M12/K12,"0.00%")&"→"&TEXT(Q12/P12,"0.00%")'
    s2_rows[-1][11] = "=M12/K12"
    r2_next = put_styled_table(
        ws2, 3, s2_hdr, s2_rows,
        fmts={4: "0.00%", 5: "0.00%", 6: "#,##0.00", 7: "#,##0.00", 8: "0.00%", 9: "0.00%",
              11: "#,##0.00", 12: "0.00%", 13: "#,##0.00", 14: "0.00%", 16: "#,##0.00", 17: "#,##0.00", 18: "#,##0.00"},
        widths=[10, 16, 12, 10, 10, 15, 16, 11, 11, 13, 16, 14, 15, 11, 28, 16, 17, 18],
        bold_last=True,
    )

    # Sheet 2 下方补充战略分级汇总表
    ws2.cell(row=r2_next + 1, column=1, value="按战略分级目标与增量贡献汇总（终版 g2 口径）").font = SECT_FONT
    ts_hdr = ["战略分级", "品类数", "2025H2基数(万)", "2026H2终版目标(万)", "GMV增量(万)", "同比增速", "目标占比", "SKU实算毛利(万)", "品类毛利率"]
    ts_rows = []
    st_row = r2_next + 3
    for i, ts in enumerate(D["tier_summary"]):
        tr = st_row + i
        ts_rows.append([
            ts["tier"],
            f"=COUNTIF($C$4:$C$11,A{tr})",
            f"=SUMIFS($F$4:$F$11,$C$4:$C$11,A{tr})",
            f"=SUMIFS($P$4:$P$11,$C$4:$C$11,A{tr})",
            f"=D{tr}-C{tr}",
            f"=D{tr}/C{tr}-1",
            f"=D{tr}/$D${st_row+4}",
            f"=SUMIFS($R$4:$R$11,$C$4:$C$11,A{tr})",
            f"=H{tr}/D{tr}",
        ])
    tot_tr = st_row + 4
    ts_rows.append([
        "合计", f"=SUM(B{st_row}:B{tot_tr-1})", f"=SUM(C{st_row}:C{tot_tr-1})",
        f"=SUM(D{st_row}:D{tot_tr-1})", f"=SUM(E{st_row}:E{tot_tr-1})",
        f"=D{tot_tr}/C{tot_tr}-1", "100.00%",
        f"=SUM(H{st_row}:H{tot_tr-1})", f"=H{tot_tr}/D{tot_tr}",
    ])
    put_styled_table(
        ws2, r2_next + 2, ts_hdr, ts_rows,
        fmts={3: "#,##0.00", 4: "#,##0.00", 5: "#,##0.00", 6: "0.00%", 7: "0.00%", 8: "#,##0.00", 9: "0.00%"},
        bold_last=True,
    )

    # --- 构建 Sheet 5 (大促节点与Q3Q4拆解) Rows 4..11, Total Row 12 ---
    write_title(ws5, f"2026 H2 六大时间窗（Q3返校换季 + Q4双11/黑五/双12/圣诞/长尾）分品类目标拆解（单位：万元CNY · 基准日 {ASOF}）", 17)
    ws5.cell(row=2, column=1, value="每品类各节点目标基于终版GMV按附件04权重计算，舍入尾差由该品类最大权重节点吸收，确保Q3+Q4=品类终版目标。").font = SUB_FONT
    s5_hdr = [
        "品类ID", "品类名称", "终版目标(万)",
        "N1_Q3权重", "N2_双11权重", "N3_黑五权重", "N4_双12权重", "N5_圣诞权重", "N6_长尾权重",
        "N1_Q3返校换季(万)", "N2_Q4双11(万)", "N3_Q4黑五(万)", "N4_Q4双12(万)", "N5_Q4圣诞(万)", "N6_Q4长尾(万)",
        "Q4合计(万)", "Q4占比",
    ]
    s5_rows = []
    for idx, nr in enumerate(D["node_rows"]):
        er = 4 + idx
        c_col = f"C{er}"
        w_cols = ["D", "E", "F", "G", "H", "I"]
        n_cols = ["J", "K", "L", "M", "N", "O"]
        node_formulas = []
        for i in range(6):
            if i == nr["anchor_idx"]:
                others = [f"{n_cols[j]}{er}" for j in range(6) if j != i]
                node_formulas.append(f"={c_col}-({'+'.join(others)})")
            else:
                node_formulas.append(f"=ROUND({c_col}*{w_cols[i]}{er},2)")
        s5_rows.append(
            [nr["cat_id"], nr["cat_name"], f"='{S2}'!P{er}"]
            + nr["weights"]
            + node_formulas
            + [f"=SUM(K{er}:O{er})", f"=P{er}/C{er}"]
        )
    s5_rows.append([
        "合计", "全品类节点汇总", "=SUM(C4:C11)",
        "=J12/C12", "=K12/C12", "=L12/C12", "=M12/C12", "=N12/C12", "=O12/C12",
        "=SUM(J4:J11)", "=SUM(K4:K11)", "=SUM(L4:L11)", "=SUM(M4:M11)", "=SUM(N4:N11)", "=SUM(O4:O11)",
        "=SUM(P4:P11)", "=P12/C12",
    ])
    r5_next = put_styled_table(
        ws5, 3, s5_hdr, s5_rows,
        fmts={3: "#,##0.00", 4: "0.00%", 5: "0.00%", 6: "0.00%", 7: "0.00%", 8: "0.00%", 9: "0.00%",
              10: "#,##0.00", 11: "#,##0.00", 12: "#,##0.00", 13: "#,##0.00", 14: "#,##0.00", 15: "#,##0.00",
              16: "#,##0.00", 17: "0.00%"},
        widths=[9, 15, 14, 10, 10, 10, 10, 10, 10, 15, 13, 13, 13, 13, 13, 14, 10],
        bold_last=True,
    )
    ws5.cell(row=r5_next + 1, column=1, value="2026 H2 六大时间窗与 Q3/Q4 集团目标节奏汇总").font = SECT_FONT
    n_sum_rows = []
    n_cols = ["J", "K", "L", "M", "N", "O"]
    for i, nd in enumerate(NODES_DEF):
        n_sum_rows.append([nd[0], nd[1], nd[2], nd[3], f"={n_cols[i]}12", f"={n_cols[i]}12/$C$12", nd[4]])
    n_sum_rows.append(["H2合计", "Q3返校换季 + Q4全季", "H2", "2026-07-01 ~ 2026-12-31", "=SUM(J12:O12)", "100.00%", f"Q3={D['q3_total']:,.2f}万 / Q4={D['q4_total']:,.2f}万"])
    put_styled_table(
        ws5, r5_next + 2,
        ["节点ID", "节点名称", "季度", "时间范围", "目标GMV(万元CNY)", "占H2比重", "核心品类与风控重点"],
        n_sum_rows,
        fmts={5: "#,##0.00", 6: "0.00%"},
        bold_last=True,
    )

    # --- 构建 Sheet 1 (汇总指标与集团校验) ---
    write_title(ws1, f"棉朵BloomBaby · 2026 H2 全渠道品类经营目标设定执行摘要与集团校验（基准日 {ASOF}）", 7)
    ws1.cell(row=2, column=1, value="统一汇报币种：万元 CNY（USD/CNY=7.10 · EUR/CNY=7.80 · MXN/CNY=0.41）；本表核心指标全部以Excel公式实时链接明细Sheet。").font = SUB_FONT

    ws1.cell(row=4, column=1, value="一、全盘经营目标演进对比（2025H2实际 → Pass1战略钳制 → Pass2集团调平 → SKU终版实算）").font = SECT_FONT
    t1_hdr = ["演进阶段", "全盘GMV(万元CNY)", "较2025H2增速", "商品毛利额(万元CNY)", "综合商品毛利率", "集团红线判定", "口径说明"]
    t1_rows = [
        ["2025 H2 实际基数", f"='{S2}'!F12", "—", f"='{S3}'!K36*'{S3}'!G36", "=D6/B6", "基线对照", "8渠道原币实绩按7.10/7.80/0.41折算CNY"],
        ["Pass 0：审定SKU草稿(g0)", f"='{S2}'!G12", f"='{S2}'!H12", f"='{S3}'!O36", "=D7/B7", "未约束底稿", "已按TG-02冻结BB-1100增速为0.00%"],
        ["Pass 1：战略增速带钳制(g1)", f"='{S2}'!K12", f"='{S2}'!I12", f"='{S2}'!M12", "=D8/B8", f'=IF(AND(B8>=18500,B8<=20500,E8>=0.5),"PASS","FAIL(触发TG-06)")', "4品类钳制，毛利率<50.00%触发集团调平"],
        ["Pass 2：集团毛利调平终版(g2)", f"='{S2}'!P12", f"='{S2}'!N12", f"='{S2}'!Q12", "=D9/B9", f'=IF(AND(B9>=18500,B9<=20500,E9>=0.5),"PASS","FAIL")', "CAT-08压降至0%释放180万等额转入CAT-01"],
        ["SKU终版等比调平实算(终态)", f"='{S3}'!T36", f"=B10/B6-1", f"='{S3}'!U36", "=D10/B10", f'=IF(AND(B10>=18500,B10<=20500,E10>=0.5),"PASS","FAIL")', "32SKU锁定+调平后精确加权毛利（与Pass2零GMV差）"],
    ]
    # Note: 2025 H2 GM amount = sumproduct exact from Sheet 3; let's compute exact formula `=SUMPRODUCT('SKU底稿与等比调平'!G4:G35,'SKU底稿与等比调平'!K4:K35)`!
    t1_rows[0][3] = f"=SUMPRODUCT('{S3}'!G4:G35,'{S3}'!K4:K35)"
    r1_next = put_styled_table(
        ws1, 5, t1_hdr, t1_rows,
        fmts={2: "#,##0.00", 3: "0.00%", 4: "#,##0.00", 5: "0.00%"},
        widths=[26, 18, 14, 20, 15, 22, 46],
    )

    ws1.cell(row=r1_next + 1, column=1, value="二、集团校验五项门禁核查（Pass 1 vs Pass 2 对比）").font = SECT_FONT
    g_hdr = ["校验编号", "门禁指标", "集团阈值要求", "Pass 1(g1)结果", "Pass 1判定", "Pass 2(g2)终版结果", "终版判定"]
    g_rows = [
        ["GATE-01", "集团H2总GMV规模区间", "[18,500.00, 20,500.00] 万元", "=B8", '=IF(AND(D14>=18500,D14<=20500),"PASS","FAIL")', "=B9", '=IF(AND(F14>=18500,F14<=20500),"PASS","FAIL")'],
        ["GATE-02", "集团H2同比2025H2增速", ">= 18.00%", "=C8", '=IF(D15>=0.18,"PASS","FAIL")', "=C9", '=IF(F15>=0.18,"PASS","FAIL")'],
        ["GATE-03", "集团综合商品毛利率(货盘)", ">= 50.00%", "=E8", '=IF(D16>=0.5,"PASS","FAIL")', "=E10", '=IF(F16>=0.5,"PASS","FAIL")'],
        ["GATE-04", "集团毛利率较2025H2提升", f'="> 2025H2基线("&TEXT(E6,"0.00%")&")"', "=E8-E6", '=IF(D17>0,"PASS","FAIL")', "=E10-E6", '=IF(F17>0,"PASS","FAIL")'],
        ["GATE-05", "分级计数与全口径0残差", "分级2/3/2/1且四表和=B10", "2/3/2/1", "PASS", f"=ABS('{S3}'!T36-'{S4}'!O68)+ABS('{S5}'!C12-'{S2}'!P12)", '=IF(F18<0.001,"PASS(0残差)","FAIL")'],
    ]
    r1_next = put_styled_table(
        ws1, r1_next + 2, g_hdr, g_rows,
        fmts={4: "#,##0.00", 6: "#,##0.00"},
        widths=[11, 24, 26, 16, 13, 18, 16],
    )
    # 单独格式化 GATE-02~04 百分比行 (Rows r1_next-4 .. r1_next-2 -> rows 15,16,17)
    for pr in (15, 16, 17):
        ws1.cell(pr, 4).number_format = "0.00%"
        ws1.cell(pr, 6).number_format = "0.00%"

    ws1.cell(row=r1_next + 1, column=1, value="三、集团级双口径毛利对账桥（货盘商品毛利 → 扣减渠道费率 → 财务净贡献毛利）").font = SECT_FONT
    b_hdr = ["对账桥项目", "金额(万元CNY)", "占终版GMV比例", "勾稽来源与口径说明"]
    b_start = r1_next + 3
    b_rows = [
        ["1. 品类终版加权商品毛利额（Pass 2）", f"='{S2}'!Q12", f"=B{b_start}/B10", "按各品类审定草稿加权毛利率 × 终版目标GMV"],
        ["2. 加/减：SKU等比调平后内部结构微差", f"='{S3}'!U36-'{S2}'!Q12", f"=B{b_start+1}/B10", "32个SKU锁定及比例调平后高毛利SKU权重变动"],
        ["3. = SKU终版实算商品毛利总额（货盘口径）", f"='{S3}'!U36", f"=B{b_start+2}/B10", "32个SKU终版毛利加总（Sheet 3 U36）"],
        ["4. 加/减：64渠道拆分布局舍入尾差", f"='{S4}'!R68-'{S3}'!U36", f"=B{b_start+3}/B10", "64个渠道行逐行ROUND(目标×毛利率,2)产生的分位微差"],
        ["5. 减：全渠道平台佣金及支付手续费", f"=-'{S4}'!T68", f"=B{b_start+4}/B10", "按8渠道分别适用1.5%~16.0%平台费率加总"],
        ["6. 减：全渠道仓储履约及跨境头程物流费", f"=-'{S4}'!V68", f"=B{b_start+5}/B10", "按8渠道分别适用6.0%~14.0%履约头程费率加总"],
        ["7. = 集团全渠道财务净贡献毛利（财务口径）", f"=B{b_start+2}+B{b_start+3}+B{b_start+4}+B{b_start+5}", f"=B{b_start+6}/B10", "与全渠道明细表 W68（财务净贡献合计）0.00残差严格一致"],
    ]
    put_styled_table(
        ws1, r1_next + 2, b_hdr, b_rows,
        fmts={2: "#,##0.00", 3: "0.00%"},
        widths=[40, 18, 16, 56],
        bold_last=True,
    )

    # --- 构建 Sheet 6 (集团口径调平与尾差说明) ---
    write_title(ws6, f"集团口径调平、SKU等比调平系数与三表尾差归零审计底稿（基准日 {ASOF}）", 9)
    ws6.cell(row=2, column=1, value="本页留存Pass1→Pass2等额腾挪、32SKU/64渠道/48节点舍入尾差归属及四方对账0残差证明。").font = SUB_FONT
    ws6.cell(row=4, column=1, value="一、Pass 1 → Pass 2 集团毛利调平（TG-06 等额GMV腾挪明细）").font = SECT_FONT
    r6 = put_styled_table(
        ws6, 5,
        ["调整角色", "品类ID", "品类名称", "Pass1增速g1", "终版增速g2", "Pass1 GMV(万)", "终版GMV(万)", "GMV变动(万)", "毛利额变动(万)"],
        [
            ["压降端(维持观察<46%毛利)", "CAT-08", "婴童四季棉服",
             f"='{S2}'!I11", f"='{S2}'!N11", f"='{S2}'!K11", f"='{S2}'!P11", "=G6-F6", f"='{S2}'!Q11-'{S2}'!M11"],
            ["承接端(重点投入最高毛利)", "CAT-01", "婴幼儿消耗品",
             f"='{S2}'!I4", f"='{S2}'!N4", f"='{S2}'!K4", f"='{S2}'!P4", "=G7-F7", f"='{S2}'!Q4-'{S2}'!M4"],
            ["净调平影响合计", "ALL", "8大核心品类",
             f"='{S2}'!I12", f"='{S2}'!N12", f"='{S2}'!K12", f"='{S2}'!P12", "=G8-F8", f"='{S2}'!Q12-'{S2}'!M12"],
        ],
        fmts={4: "0.00%", 5: "0.00%", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00"},
        widths=[24, 10, 15, 13, 13, 15, 15, 14, 15],
        bold_last=True,
    )

    ws6.cell(row=r6 + 1, column=1, value="二、分品类 SKU 等比调平系数（k）及三表尾差吸收归属台账").font = SECT_FONT
    log_rows = []
    for s_log, c_log, n_log in zip(D["sku_rebal_log"], D["ch_tail_log"], D["node_tail_log"]):
        cid = s_log["cat_id"]
        idx_c = [i for i, x in enumerate(D["cats"]) if x["cat_id"] == cid][0]
        er = 4 + idx_c
        log_rows.append([
            cid, s_log["cat_name"], f"='{S2}'!P{er}",
            ", ".join(s_log["locked_skus"]) or "无", s_log["locked_sum"],
            s_log["k_adj"], s_log["anchor_sku"], s_log["tail_diff"],
            c_log["anchor_ch"], c_log["tail_diff"], n_log["anchor_node"], n_log["tail_diff"],
        ])
    r6 = put_styled_table(
        ws6, r6 + 2,
        ["品类ID", "品类名称", "终版目标(万)", "锁定SKU", "锁定额(万)", "SKU调平系数k",
         "SKU尾差吸收锚点", "SKU尾差(万)", "渠道尾差锚点", "渠道尾差(万)", "节点尾差锚点", "节点尾差(万)"],
        log_rows,
        fmts={3: "#,##0.00", 5: "#,##0.00", 6: "0.000000", 8: "0.00", 10: "0.00", 12: "0.00"},
        widths=[9, 15, 13, 18, 12, 13, 15, 11, 13, 11, 13, 11],
    )

    ws6.cell(row=r6 + 1, column=1, value="三、全口径汇总一致性勾稽核验（残差必须严格 = 0.00）").font = SECT_FONT
    put_styled_table(
        ws6, r6 + 2,
        ["核验口径", "GMV合计(万元CNY)", "商品毛利合计(万元CNY)", "较基准品类总表GMV残差", "判定"],
        [
            ["1. 品类目标总表（Sheet 2）", f"='{S2}'!P12", f"='{S2}'!Q12", 0.00, "基准锚"],
            ["2. 32个SKU终版汇总（Sheet 3）", f"='{S3}'!T36", f"='{S3}'!U36", f"=B{r6+4}-B{r6+3}", f'=IF(ABS(D{r6+4})<0.001,"PASS(0残差)","FAIL")'],
            ["3. 64个全渠道单元汇总（Sheet 4）", f"='{S4}'!O68", f"='{S4}'!R68", f"=B{r6+5}-B{r6+3}", f'=IF(ABS(D{r6+5})<0.001,"PASS(0残差)","FAIL")'],
            ["4. 48个促销节点汇总（Sheet 5）", f"='{S5}'!C12", "—", f"=B{r6+6}-B{r6+3}", f'=IF(ABS(D{r6+6})<0.001,"PASS(0残差)","FAIL")'],
        ],
        fmts={2: "#,##0.00", 3: "#,##0.00", 4: "0.00"},
        widths=[32, 18, 22, 22, 16],
    )

    # --- 构建 Sheet 7 (异常边界与业务洞察) ---
    write_title(ws7, f"2026 H2 异常边界处置清单与品类战略洞察报告（基准日 {ASOF}）", 5)
    ws7.cell(row=4, column=1, value="一、五类关键业务异常与边界案例处置记录").font = SECT_FONT
    cat1 = [c for c in D["cats"] if c["cat_id"] == "CAT-01"][0]
    cat3 = [c for c in D["cats"] if c["cat_id"] == "CAT-03"][0]
    cat7 = [c for c in D["cats"] if c["cat_id"] == "CAT-07"][0]
    cat8 = [c for c in D["cats"] if c["cat_id"] == "CAT-08"][0]
    q4_11_bf_pct = (D['node_totals'][1] + D['node_totals'][2]) / D['q4_total'] * 100
    edge_rows = [
        ["EDGE-01", "合规冻结SKU误提报", "BB-1100 (CAT-03 婴童出行大件)",
         f"业务线误提报+18.00%(拟566.40万)，按TG-02强制锁定为0.00%(480.00万)，使CAT-03草稿增速由{cat3['g0_unfrozen']*100:.2f}%降至{cat3['g0']*100:.2f}%",
         f"调平阶段保持480.00万锁定，余下3款正常主推SKU按k={cat3['k_adj']:.6f}缩减吸收上限压降"],
        ["EDGE-02", "停采清库SKU锁死防稀释", "AC-01 / AC-02 (CAT-07 便携出行配件)",
         f"CAT-07底稿g0={cat7['g0']*100:.2f}%超退出带下限-15.00%，抬升至g1=-15.00%({cat7['t2']:.2f}万)以防库存残值断崖报废",
         f"AC-01(98.00万)与AC-02(82.50万)清库上限锁死，AC-03/AC-04按k={cat7['k_adj']:.6f}承接止跌配额"],
        ["EDGE-03", "效期敏感品折价与Q3前置", "CM-50 (CAT-05 敏肌护臀膏50g)",
         f"剩余效期148天(<180天红线)，扣减-3.00pp折让后预期毛利率51.20%；CAT-05 Q3返校换季权重提升至45.00%({D['node_rows'][4]['q3_amt']:.2f}万)",
         "定向依托微信小程序私域(CH-07,佣金仅2.00%)开展会员换季套组清货，规避跨年过期报损"],
        ["EDGE-04", "多币种折算与零基数边界", "CH-01~04 跨境渠道 & CAT-07×CH-04",
         "MXN=0.41、USD=7.10、EUR=7.80逐行折算CNY，防止原币直接加总虚增拉美盘口；CAT-07在ML MX基数为0.00保持不准入",
         "输出8渠道CNY与原币双重目标表，便于TikTok US(USD)与ML MX(MXN)站点直接下发考核"],
        ["EDGE-05", "集团毛利红线未过触发调平", "Pass 1 (g1) vs Pass 2 (g2)",
         f"Pass 1总GMV {G['pass1_gmv']:,.2f}万达标，但毛利率{G['pass1_gm_rate']*100:.2f}%<50.00%触发TG-06",
         f"CAT-08从{cat8['g1']*100:.2f}%压降至{cat8['g2']*100:.2f}%释放{G['shift_pool_gmv']:.2f}万转入CAT-01({cat1['g1']*100:.2f}%→{cat1['g2']*100:.2f}%)，总GMV维持{G['pass2_gmv']:,.2f}万，SKU实算毛利率达{G['sku_final_gm_rate']*100:.2f}%"],
    ]
    r7 = put_styled_table(
        ws7, 5,
        ["边界ID", "边界类型", "涉事对象", "量化影响与规则依据", "业务执行与落地措施"],
        edge_rows,
        widths=[10, 22, 28, 56, 56],
    )

    ws7.cell(row=r7 + 1, column=1, value="二、核心战略洞察与经营建议（基于 stats.json 实算）").font = SECT_FONT
    cs_map = {x["ch_id"]: x for x in D["ch_summary"]}
    ts_map = {x["tier"]: x for x in D["tier_summary"]}
    p2_inc = round(G["pass2_gmv"] - G["base_25_gmv"], 2)
    prio_inc_share = round(ts_map["重点投入"]["inc_gmv"] / p2_inc * 100, 1)
    tt_ch = cs_map["CH-02"]
    wx_ch = cs_map["CH-07"]
    ins_rows = [
        ["INS-01", "重点投入双核驱动集团增长",
         f"「重点投入」2个品类(CAT-01+CAT-02)2026H2目标{ts_map['重点投入']['target_26']:,.2f}万元(占全盘{ts_map['重点投入']['share_26']*100:.2f}%)，合计贡献GMV增量{ts_map['重点投入']['inc_gmv']:,.2f}万元，占集团总增量{p2_inc:,.2f}万元的{prio_inc_share:.1f}%，是达成50%+毛利率底线的决定性引擎。"],
        ["INS-02", "内容跨境与私域渠道毛利与增速双优",
         f"TikTok Shop US(CH-02)受益1.45高倾斜系数同比增{tt_ch['yoy']*100:.2f}%至{tt_ch['cny_26']:,.2f}万(${tt_ch['orig_26_from_tot']:,.2f}万USD)；微信小程序私域(CH-07)仅2.00%平台费率实现{wx_ch['net_contrib_pct']*100:.2f}%财务净贡献率，位居全渠道首位，宜优先承接高毛利复购及CM-50清库。"],
        ["INS-03", "财管双口径毛利差揭示履约费用优化空间",
         f"集团SKU货盘商品毛利{G['sku_final_gm']:,.2f}万元({G['sku_final_gm_rate']*100:.2f}%)，扣减平台佣金{G['plat_fee_total']:,.2f}万与仓储头程履约费{G['fulfill_fee_total']:,.2f}万后，集团财务净贡献毛利为{G['net_contrib_total']:,.2f}万元({G['net_contrib_rate']*100:.2f}%)；跨境平台综合费率21.50%~30.00%，Q4须严控空运补货占比。"],
        ["INS-04", "Q4脉冲备货与Q3前置去化节奏错峰",
         f"H2整体呈Q3 {D['q3_total']:,.2f}万({D['q3_total']/G['pass2_gmv']*100:.2f}%) vs Q4 {D['q4_total']:,.2f}万({D['q4_total']/G['pass2_gmv']*100:.2f}%)节奏，双11({D['node_totals'][1]:,.2f}万)与黑五({D['node_totals'][2]:,.2f}万)合计占Q4的{q4_11_bf_pct:.2f}%；供应链须于8月末锁定Q4海运头程，同时Q3先消化CM-50及AC-01/02清库货盘。"],
    ]
    put_styled_table(
        ws7, r7 + 2,
        ["洞察ID", "洞察主题", "量化依据与执行建议"],
        ins_rows,
        widths=[10, 30, 108],
    )

    del_path = os.path.join(DEL, "2026H2全渠道品类经营目标设定与调平报告.xlsx")
    wb.save(del_path)
    return del_path


DELIV_PATH = build_deliverable()


# ============ 5. 落盘验证：验证交付物公式语法与工作表完整度 ============

def verify_deliverable_formulas(path):
    wb_f = openpyxl.load_workbook(path, data_only=False)
    expected_sheets = [
        "汇总指标与集团校验", "品类目标总表与毛利调平", "SKU底稿与等比调平",
        "全渠道原币与CNY拆解", "大促节点与Q3Q4拆解", "集团口径调平与尾差说明", "异常边界与业务洞察"
    ]
    assert wb_f.sheetnames == expected_sheets, f"Sheets mismatch: {wb_f.sheetnames}"
    formula_count = 0
    bad_tokens = ("#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A")
    for sn in expected_sheets:
        ws = wb_f[sn]
        for row in ws.iter_rows(values_only=True):
            for val in row:
                if isinstance(val, str):
                    for bt in bad_tokens:
                        assert bt not in val, f"Bad token {bt} in {sn}: {val}"
                    if val.startswith("="):
                        formula_count += 1
    assert formula_count >= 500, f"Too few formulas: {formula_count}"
    return formula_count


FORMULA_COUNT = verify_deliverable_formulas(DELIV_PATH)


# ============ 6. 输出 tmp/stats.json ============

stats = {
    "scenario": {
        "brand": "棉朵BloomBaby",
        "asof": ASOF,
        "period": "2026 H2（Q3返校换季 + Q4双11/黑五/双12/圣诞）",
        "base_period": "2025 H2（2025-07-01 ~ 2025-12-31）",
        "unit": "万元CNY",
        "fx": {"USD": 7.10, "EUR": 7.80, "MXN": 0.41, "CNY": 1.00},
        "categories_count": len(D["cats"]),
        "skus_count": len(D["skus"]),
        "channels_count": len(D["channels"]),
        "channel_cells_count": len(D["ch_cells"]),
        "promo_nodes_count": len(NODES_DEF),
        "deliverable_sheets": 7,
        "deliverable_formula_count": FORMULA_COUNT,
    },
    "group": G,
    "categories": D["cats"],
    "tier_summary": D["tier_summary"],
    "channels": D["ch_summary"],
    "nodes": {
        "node_defs": [{"node_id": n[0], "node_name": n[1], "quarter": n[2], "total_cny": D["node_totals"][i],
                       "share_h2": f4(Decimal(str(D["node_totals"][i])) / Decimal(str(G["pass2_gmv"])))}
                      for i, n in enumerate(NODES_DEF)],
        "q3_total": D["q3_total"],
        "q4_total": D["q4_total"],
        "q3_share": f4(Decimal(str(D["q3_total"])) / Decimal(str(G["pass2_gmv"]))),
        "q4_share": f4(Decimal(str(D["q4_total"])) / Decimal(str(G["pass2_gmv"]))),
        "by_cat": D["node_rows"],
    },
    "rebalance_and_tails": {
        "sku_rebal_log": D["sku_rebal_log"],
        "ch_tail_log": D["ch_tail_log"],
        "node_tail_log": D["node_tail_log"],
    },
    "skus": D["skus"],
}

stats_path = os.path.join(TMP, "stats.json")
with open(stats_path, "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("Attachments:", [(fn, os.path.getsize(os.path.join(ATT, fn))) for fn in sorted(os.listdir(ATT))])
print("Deliverable:", [(fn, os.path.getsize(os.path.join(DEL, fn))) for fn in sorted(os.listdir(DEL))])
print("Formula count:", FORMULA_COUNT)
print("Group summary:", json.dumps(G, ensure_ascii=False, indent=2))
