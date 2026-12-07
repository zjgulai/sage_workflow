#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037547016064822 品类战略规划工作流 > 定义品类角色定位（P1，meta_hit=true）
场景：2026 国内全渠道（天猫官方旗舰店、京东自营/POP、微信小程序私域、直营旗舰店 SH-S01 与 CD-S01）
      棉朵BloomBaby 8 大母婴核心类目组合角色重定位与资源测算（纯 CNY 人民币口径）。
核心冲突：国内站内付费流量成本同比大幅上涨（广告费率上行 +3~6pp），叠加部分类目/SKU 7天无理由退货损耗激增，
          迫使 2026 年度通过「角色重定位 + 退货惩罚 + 渠道重平衡」守住 1,800万广告盘与 1,000万备货盘，
          实现利润/现金牛重平衡与退货损耗治理。
基准日期：2025-11-01（统计周期 2024-11-01 ~ 2025-10-31，对比基期 2023-11-01 ~ 2024-10-31）。
产出：5 份输入附件 (.xlsx) + 1 份含真实 Excel 公式的 7-Sheet 交付工作簿 (.xlsx) + tmp/stats.json。
"""
import json
import os
import sys
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from xlsx_common import autowidth, pct, style_header, wrap_all, write_title

TID = "7709037547016064822"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF = "2025-11-01"
PERIOD_CUR = "2024-11-01 ~ 2025-10-31"
PERIOD_PREV = "2023-11-01 ~ 2024-10-31"

AD_POOL_CNY = Decimal("18000000.00")
STK_POOL_CNY = Decimal("10000000.00")


def d2(val):
    return Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def f2(val):
    return float(d2(val))


def sum2(vals):
    return float(sum((Decimal(str(x)) for x in vals), Decimal("0.00")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


# ============ 1. 基础维度定义 ============
CHANNELS = [
    "天猫官方旗舰店",
    "京东自营/POP",
    "微信小程序私域",
    "直营旗舰店(SH-S01/CD-S01)",
]

# 8 大核心母婴类目市场底座（附件02 Sheet2 源数据）
# (cat_id, cat_name, tam_wan, ind_yoy, cr3, comp_ret_rate, y2026_pred_yoy, mkt_note)
MARKET_RAW = [
    ("CAT-01", "婴儿出行与安全大件", 54000, 0.065, 0.46, 0.085, 0.060,
     "国内头部安全座椅与推车专业厂商占主导，中高端轻便折叠与i-Size认证需求稳健"),
    ("CAT-02", "纸尿裤与日常消耗", 76000, 0.080, 0.52, 0.038, 0.075,
     "综合纸尿裤大牌集中度高，价格透明且复购刚需，属公域拉新与私域留存基础盘"),
    ("CAT-03", "喂养器具与辅食电器", 40000, 0.145, 0.41, 0.068, 0.155,
     "PPSU防胀气奶瓶与智能辅食机持续升级，国货高颜值功能型品牌加速替代"),
    ("CAT-04", "敏肌洗护与婴童护肤", 31000, 0.195, 0.34, 0.052, 0.210,
     "功效型敏肌婴童护理高速扩容，山茶油/二类温和洗护获年轻宝妈高复购"),
    ("CAT-05", "婴童有机棉纺与睡眠家居", 36000, 0.050, 0.31, 0.145, 0.048,
     "有机棉纺同质化竞争加剧，公域直播试穿退货偏高但私域复购与礼盒毛利尚可"),
    ("CAT-06", "早教益智与感统玩具", 33000, 0.085, 0.29, 0.105, 0.080,
     "木质与感统玩具品类分散、季节礼盒脉冲强，非刚需环境下易受大促压价挤压"),
    ("CAT-07", "婴童健康监测与护理器械", 46000, 0.265, 0.38, 0.060, 0.280,
     "居家二类医疗监测与智能护理蓝海高增，我方切入较晚但毛利空间与增速双优"),
    ("CAT-08", "出行配件与季节周边", 15000, -0.035, 0.24, 0.170, -0.040,
     "白牌低价配件替代严重，跨车型适配差导致退货率高且季节尾货积压严重"),
]
MKT_MAP = {m[0]: {
    "cat_id": m[0], "cat_name": m[1], "tam_wan": m[2], "ind_yoy": m[3],
    "cr3": m[4], "comp_ret_rate": m[5], "y2026_pred_yoy": m[6], "mkt_note": m[7]
} for m in MARKET_RAW}

# 国内渠道流量趋势表（附件02 Sheet3 源数据）
CHANNEL_TRAFFIC_RAW = [
    ("天猫官方旗舰店", 2024, 2.35, 0.034, 69.12, 0.108, "站内付费竞争尚温和，大促首单转化稳定"),
    ("天猫官方旗舰店", 2025, 3.05, 0.029, 105.17, 0.122, "万相台/直通车CPC上涨+29.8%且CVR回落，7天无理由退货抬升"),
    ("京东自营/POP", 2024, 2.10, 0.036, 58.33, 0.056, "标品与大件搜索精准，履约确定性强"),
    ("京东自营/POP", 2025, 2.48, 0.034, 72.94, 0.061, "CPC温和上行+18.1%，大件与消耗品净利保持稳健"),
    ("微信小程序私域", 2024, 0.85, 0.062, 13.71, 0.023, "企微导购+老客复购裂变，获客与退货双低"),
    ("微信小程序私域", 2025, 0.92, 0.064, 14.38, 0.024, "高粘性复购护城河，承担2026利润重平衡核心承接池"),
    ("直营旗舰店(SH-S01/CD-S01)", 2024, 1.40, 0.125, 11.20, 0.015, "SH-S01静安与CD-S01春熙体验店场景试推拉动高客单"),
    ("直营旗舰店(SH-S01/CD-S01)", 2025, 1.48, 0.132, 11.21, 0.016, "实体体验降退货+引导企微留存，是棉纺与出行试错最优场域"),
]

# ============ 2. 原始经营明细（32条 渠道×类目 交易与成本事实表） ============
# 字段: (cc_id, cat_id, channel, gmv, units_sold, ret_amt, ret_units, cogs, ad_spend, comm_fulfill, ret_loss,
#        prev_gmv, prev_ret, prev_ad)
# 全部为人民币元精确整数/分位原始台账。
CHANNEL_CAT_RAW = [
    # CAT-01 婴儿出行与安全大件 (2025 含税GMV 28,000,000)
    ("CC-01", "CAT-01", "天猫官方旗舰店", 11000000.00, 9560, 1265000.00, 1095, 5013525.00, 1898325.00, 1654950.00, 354200.00, 10395000.00, 1091475.00, 1321099.00),
    ("CC-02", "CAT-01", "京东自营/POP", 9800000.00, 8120, 637000.00, 528, 4627315.00, 1191190.00, 1420265.00, 178360.00, 9163000.00, 549780.00, 878548.00),
    ("CC-03", "CAT-01", "微信小程序私域", 2600000.00, 2240, 65000.00, 56, 1216800.00, 76050.00, 152100.00, 18200.00, 2288000.00, 57200.00, 53539.00),
    ("CC-04", "CAT-01", "直营旗舰店(SH-S01/CD-S01)", 4600000.00, 3580, 69000.00, 54, 2106855.00, 203895.00, 815580.00, 19320.00, 4416000.00, 66240.00, 165291.00),

    # CAT-02 纸尿裤与日常消耗 (2025 含税GMV 26,600,000)
    ("CC-05", "CAT-02", "天猫官方旗舰店", 12200000.00, 106800, 549000.00, 4810, 7515245.00, 2038925.00, 1922415.00, 109800.00, 11224000.00, 471408.00, 1419342.00),
    ("CC-06", "CAT-02", "京东自营/POP", 8600000.00, 72500, 240800.00, 2030, 5308122.00, 1003104.00, 1295676.00, 48160.00, 7869000.00, 204594.00, 728119.00),
    ("CC-07", "CAT-02", "微信小程序私域", 4800000.00, 41200, 72000.00, 618, 2813160.00, 132384.00, 307320.00, 14400.00, 4272000.00, 64080.00, 92574.00),
    ("CC-08", "CAT-02", "直营旗舰店(SH-S01/CD-S01)", 1000000.00, 8450, 10000.00, 84, 594000.00, 39600.00, 168300.00, 2000.00, 950000.00, 9500.00, 32918.00),

    # CAT-03 喂养器具与辅食电器 (2025 含税GMV 20,000,000)
    ("CC-09", "CAT-03", "天猫官方旗舰店", 9400000.00, 51200, 846000.00, 4610, 4277000.00, 1668030.00, 1325870.00, 211500.00, 8084000.00, 662888.00, 1076061.00),
    ("CC-10", "CAT-03", "京东自营/POP", 6200000.00, 31400, 341000.00, 1730, 2870910.00, 761670.00, 849555.00, 85250.00, 5208000.00, 270816.00, 493718.00),
    ("CC-11", "CAT-03", "微信小程序私域", 2900000.00, 16800, 58000.00, 336, 1307320.00, 90944.00, 170520.00, 14500.00, 2262000.00, 45240.00, 55419.00),
    ("CC-12", "CAT-03", "直营旗舰店(SH-S01/CD-S01)", 1500000.00, 7200, 22500.00, 108, 672262.00, 66488.00, 243788.00, 5625.00, 1305000.00, 19575.00, 46275.00),

    # CAT-04 敏肌洗护与婴童护肤 (2025 含税GMV 16,900,000)
    ("CC-13", "CAT-04", "天猫官方旗舰店", 7400000.00, 88200, 532800.00, 6350, 3055908.00, 1407776.00, 1064416.00, 159840.00, 6216000.00, 422688.00, 880583.00),
    ("CC-14", "CAT-04", "京东自营/POP", 3500000.00, 41500, 147000.00, 1740, 1458555.00, 452655.00, 469420.00, 44100.00, 2905000.00, 116200.00, 284458.00),
    ("CC-15", "CAT-04", "微信小程序私域", 4100000.00, 49800, 73800.00, 896, 1650742.00, 128838.00, 241572.00, 22140.00, 3116000.00, 56088.00, 73438.00),
    ("CC-16", "CAT-04", "直营旗舰店(SH-S01/CD-S01)", 1900000.00, 21200, 22800.00, 254, 760271.00, 84474.00, 309738.00, 6840.00, 1558000.00, 18696.00, 53876.00),

    # CAT-05 婴童有机棉纺与睡眠家居 (2025 含税GMV 18,100,000；天猫高退货24.5% + 高广告26.8%严重侵蚀现金牛利润!)
    ("CC-17", "CAT-05", "天猫官方旗舰店", 9900000.00, 48600, 2425500.00, 11910, 3916647.00, 2002446.00, 1232792.00, 848925.00, 9603000.00, 1872585.00, 1352823.00),
    ("CC-18", "CAT-05", "京东自营/POP", 3700000.00, 17200, 462500.00, 2150, 1651125.00, 550462.00, 485625.00, 148000.00, 3515000.00, 386650.00, 369145.00),
    ("CC-19", "CAT-05", "微信小程序私域", 2800000.00, 14100, 126000.00, 635, 1270150.00, 101612.00, 173810.00, 40320.00, 2464000.00, 103488.00, 66094.00),
    ("CC-20", "CAT-05", "直营旗舰店(SH-S01/CD-S01)", 1700000.00, 7400, 34000.00, 148, 774690.00, 91630.00, 291550.00, 10880.00, 1564000.00, 31280.00, 64374.00),

    # CAT-06 早教益智与感统玩具 (2025 含税GMV 9,400,000；YoY -4.1%，防误判清仓)
    ("CC-21", "CAT-06", "天猫官方旗舰店", 4800000.00, 36800, 648000.00, 4970, 2387400.00, 892680.00, 685080.00, 181440.00, 5040000.00, 604800.00, 687456.00),
    ("CC-22", "CAT-06", "京东自营/POP", 2500000.00, 18400, 187500.00, 1380, 1306563.00, 335312.00, 346875.00, 52500.00, 2575000.00, 180250.00, 258633.00),
    ("CC-23", "CAT-06", "微信小程序私域", 1200000.00, 9400, 36000.00, 282, 628560.00, 46560.00, 75660.00, 10080.00, 1176000.00, 32928.00, 34292.00),
    ("CC-24", "CAT-06", "直营旗舰店(SH-S01/CD-S01)", 900000.00, 6100, 18000.00, 122, 471870.00, 48510.00, 154350.00, 5040.00, 918000.00, 18360.00, 40484.00),

    # CAT-07 婴童健康监测与护理器械 (2025 含税GMV 7,000,000；高增蓝海+低份额培育品)
    ("CC-25", "CAT-07", "天猫官方旗舰店", 3500000.00, 15600, 280000.00, 1250, 1545600.00, 676200.00, 499100.00, 84000.00, 2870000.00, 215250.00, 430069.00),
    ("CC-26", "CAT-07", "京东自营/POP", 2000000.00, 8800, 96000.00, 422, 904400.00, 266560.00, 276080.00, 28800.00, 1620000.00, 72900.00, 167087.00),
    ("CC-27", "CAT-07", "微信小程序私域", 950000.00, 4400, 17100.00, 79, 415137.00, 32652.00, 55974.00, 5130.00, 712500.00, 12825.00, 19591.00),
    ("CC-28", "CAT-07", "直营旗舰店(SH-S01/CD-S01)", 550000.00, 2300, 6600.00, 28, 239096.00, 27170.00, 89661.00, 1980.00, 440000.00, 5280.00, 17389.00),

    # CAT-08 出行配件与季节周边 (2025 含税GMV 4,200,000；负增-14.5% + 负贡献净利率 + 高库龄 -> 清仓退出品)
    ("CC-29", "CAT-08", "天猫官方旗舰店", 2400000.00, 28400, 588000.00, 6960, 1132500.00, 480180.00, 317100.00, 223440.00, 2784000.00, 584640.00, 406882.00),
    ("CC-30", "CAT-08", "京东自营/POP", 1000000.00, 11200, 145000.00, 1625, 525825.00, 158175.00, 136800.00, 55100.00, 1140000.00, 148200.00, 133893.00),
    ("CC-31", "CAT-08", "微信小程序私域", 420000.00, 4900, 25200.00, 294, 228972.00, 21714.00, 27636.00, 9576.00, 441000.00, 24255.00, 17503.00),
    ("CC-32", "CAT-08", "直营旗舰店(SH-S01/CD-S01)", 380000.00, 4100, 11400.00, 123, 210078.00, 23959.00, 66348.00, 4332.00, 418000.00, 11704.00, 21127.00),
]
assert len(CHANNEL_CAT_RAW) == 32

# ============ 3. 原始 32 个国内 SKU 货盘明细（附件03 源数据） ============
# 严格保证：每个类目下 4 个 SKU 的近12月含税GMV、退货金额、商品成本合计 == 附件01对应类目合计（0误差！）
# 字段: (sku_id, sku_name, cat_id, lifecycle, unit_cost, retail_price, qty_stock, qty_aged180,
#        yr_gmv, yr_ret, yr_cogs, status_tag, risk_note)
SKU_RAW = [
    # CAT-01 (sum GMV=28,000,000; ret=2,036,000; cogs=12,964,495)
    ("BB-1000-CN", "轻便折叠高景观婴儿车(国标3C)", "CAT-01", "成长期", 520.00, 1299.00, 2150, 170, 11800000.00, 708000.00, 5435100.00, "正常在售", "主力高景观车，需求稳健但大件备货偏深"),
    ("CS-200-CN",  "i-Size 360度旋转安全座椅",     "CAT-01", "成长期", 640.00, 1699.00, 1820, 120, 10200000.00, 561000.00, 4432400.00, "正常在售", "核心现金牛主力，京东/门店高转化"),
    ("MB-300-CN",  "新生儿便携安全提篮经典款",     "CAT-01", "成熟期", 280.00,  699.00, 1680, 410,  3600000.00, 329400.00, 1831600.00, "控货观察", "老款待换代，库龄>180天占比24.4%超标，需控采捆绑去化"),
    ("HT-01-CN",   "四季透气轻便腰凳背带",         "CAT-01", "成熟期", 115.00,  329.00, 2580, 240,  2400000.00, 437600.00, 1265395.00, "控货观察", "单品退货率18.2%偏高，主因佩戴教程缺失与尺码不贴合"),

    # CAT-02 (sum GMV=26,600,000; ret=871,800; cogs=16,230,527)
    ("NB-DB01-CN", "超薄透气日用纸尿裤箱装",       "CAT-02", "成熟期",  54.00,  119.00, 9200, 260, 10400000.00, 343200.00, 6436350.00, "正常在售", "公域第一引流大单品，高周转低退货"),
    ("NB-DB02-CN", "整夜干爽夜用纸尿裤箱装",       "CAT-02", "成熟期",  62.00,  139.00, 6500, 210,  6800000.00, 204000.00, 4092840.00, "正常在售", "私域高复购爆款，客单高于日用款"),
    ("NB-PULL-CN", "云柔弹力腰围拉拉裤箱装",       "CAT-02", "成熟期",  66.00,  145.00, 6200, 200,  6600000.00, 224400.00, 4050450.00, "正常在售", "成长月龄衔接核心SKU，复购周期24天"),
    ("FW-80-CN",   "EDI纯水手口婴儿湿巾10包箱装",  "CAT-02", "成熟期",  22.00,   49.90, 9100, 320,  2800000.00, 100200.00, 1650887.00, "正常在售", "私域加购搭售及门店满赠引流款"),

    # CAT-03 (sum GMV=20,000,000; ret=1,267,500; cogs=9,127,492)
    ("BF-150-CN",  "PPSU防胀气新生儿奶瓶150ml",    "CAT-03", "成熟期",  28.00,   89.00, 7400, 420,  4600000.00, 230000.00, 2053900.00, "正常在售", "高复购高频易耗配件带动主品转化"),
    ("BF-250-CN",  "PPSU宽口径学饮奶瓶250ml",      "CAT-03", "成长期",  32.00,   99.00, 8200, 490,  5400000.00, 286200.00, 2403450.00, "正常在售", "明星喂养主力，全渠道评分4.9分"),
    ("FM-02-CN",   "蒸煮搅拌一体智能辅食机",       "CAT-03", "成长期", 165.00,  459.00, 3400, 260,  6000000.00, 480000.00, 2760000.00, "正常在售", "高客单高毛利明星电器，6-12月龄核心增长引擎"),
    ("PT-03-CN",   "恒温调奶消毒二合一水壶",       "CAT-03", "成长期", 110.00,  329.00, 3500, 270,  4000000.00, 271300.00, 1910142.00, "正常在售", "礼盒套组核心，私域与门店高连带"),

    # CAT-04 (sum GMV=16,900,000; ret=776,400; cogs=6,925,476)
    ("BS-300-CN",  "二类弱酸敏肌洗发沐浴露300ml",  "CAT-04", "成长期",  18.00,   79.00, 12800, 560, 5600000.00, 240800.00, 2248100.00, "正常在售", "敏肌口碑头牌，私域60天复购率42%"),
    ("CM-50-CN",   "氧化锌舒缓护臀膏50ml",         "CAT-04", "成熟期",  14.00,   69.00, 11400, 520, 4100000.00, 164000.00, 1613760.00, "正常在售", "高毛利日常必需品，与纸尿裤强关联"),
    ("OL-120-CN",  "婴童山茶油保湿润肤乳120ml",    "CAT-04", "成长期",  24.00,  109.00, 11600, 620, 4800000.00, 206400.00, 1956420.00, "正常在售", "秋冬高增主力，私域会员复购贡献大"),
    ("SP-80-CN",   "物理防晒温和隔离乳80ml",       "CAT-04", "导入期",  26.00,  119.00,  8900, 660, 2400000.00, 165200.00, 1107196.00, "正常在售", "导入期新品夏季放量快，可控季节节奏"),

    # CAT-05 (sum GMV=18,100,000; ret=3,048,000; cogs=7,612,612；含 SW-01-CN & CM-WIN-CN 双高元凶SKU)
    ("BS-4P-CN",   "A类有机彩棉婴儿床品4件套",     "CAT-05", "成熟期",  95.00,  299.00, 4400, 480,  5200000.00, 468000.00, 2271360.00, "正常在售", "相对稳健床品，退货9.0%可控，私域门店主推"),
    ("CM-90-CN",   "3D透气护脊婴儿床垫90x190",     "CAT-05", "成熟期", 220.00,  599.00, 1950, 210,  4300000.00, 430000.00, 1935000.00, "正常在售", "线下SH-S01/CD-S01试睡体验转化佳，退货10%"),
    ("SW-01-CN",   "四季恒温防惊跳投降睡袋",       "CAT-05", "成熟期",  58.00,  179.00, 5100, 1280, 4900000.00, 1127000.00, 1886500.00, "控货观察", "高库龄25.1%+高退货23.0%双触发！尺码偏小引发试穿退货"),
    ("CM-WIN-CN",  "有机棉夹棉连体睡衣礼盒装",     "CAT-05", "季节性",  64.00,  189.00, 4100, 1080, 3700000.00, 1023000.00, 1519752.00, "控货观察", "高库龄26.3%+高退货27.6%重灾区！天猫7天试穿退损严重"),

    # CAT-06 (sum GMV=9,400,000; ret=889,500; cogs=4,794,393；含 TK-GIFT-CN & SW-60-CN 高库龄SKU)
    ("TK-100-CN",  "榉木大颗粒早教积木100粒",      "CAT-06", "成熟期",  48.00,  129.00, 6200, 560,  3400000.00, 244800.00, 1735360.00, "正常在售", "常青稳健木玩，退货7.2%正常"),
    ("SW-60-CN",   "触觉按摩感统训练大球60cm",     "CAT-06", "成熟期",  36.00,   99.00, 6600, 1450, 2100000.00, 178500.00, 1076040.00, "控货观察", "库龄>180天占比22.0%超标，需减采并与早教课合作去化"),
    ("PL-20-CN",   "新生儿黑白视觉安抚摇铃礼盒",   "CAT-06", "成长期",  42.00,  119.00, 5100, 450,  2000000.00, 140000.00, 1004400.00, "正常在售", "门店与私域新生儿送礼常备款"),
    ("TK-GIFT-CN", "节日限定声光启蒙积木礼盒",     "CAT-06", "季节性",  68.00,  169.00, 3600, 1180, 1900000.00, 326200.00,  978593.00, "控货观察", "季节礼盒尾货库龄32.8%偏高+退货17.2%，需节日捆绑促销消化"),

    # CAT-07 (sum GMV=7,000,000; ret=399,700; cogs=3,104,233)
    ("TP-02-CN",   "红外医用级额温枪(二类医疗)",   "CAT-07", "成长期",  62.00,  199.00, 2600, 140,  2500000.00, 130000.00, 1113900.00, "正常在售", "持二类医疗注册证，口碑优异，退货5.2%"),
    ("NA-01-CN",   "电动恒压婴童吸鼻器",           "CAT-07", "导入期",  54.00,  179.00, 2200, 130,  1600000.00,  92800.00,  708384.00, "正常在售", "导入期高速放量，换季刚需转化高"),
    ("NC-01-CN",   "静音防夹肉电动指甲磨甲器",     "CAT-07", "成长期",  34.00,  119.00, 3100, 190,  1400000.00,  72800.00,  610512.00, "正常在售", "私域裂变与门店高连带小件"),
    ("UV-05-CN",   "紫外线热风烘干奶瓶消毒柜",     "CAT-07", "导入期", 210.00,  599.00,  680,  60,  1500000.00, 104100.00,  671437.00, "正常在售", "高客单智能消毒培育重点，联动喂养明星品搭售"),

    # CAT-08 (sum GMV=4,200,000; ret=769,600; cogs=2,097,375；整类清仓冻结!)
    ("BB-RAIN-CN", "通用婴儿车透明防风防雨罩",     "CAT-08", "衰退期",  28.00,   79.00, 5400, 1620, 1350000.00, 297000.00,  642240.00, "拟淘汰清库", "高库龄30.0%+高退货22.0%双高，跨品牌车型不适配退货严重"),
    ("BB-FOOT-CN", "冬季加绒防风推车保暖脚套",     "CAT-08", "季节尾货", 52.00, 129.00, 4800, 1630, 1150000.00, 241500.00,  572145.00, "拟淘汰清库", "高库龄34.0%+高退货21.0%双高，过季滞销占比大"),
    ("BB-COOL-CN", "冰丝透气推车凉席垫",           "CAT-08", "季节尾货", 24.00,  69.00, 5600, 1340,  900000.00, 115100.00,  478920.00, "拟淘汰清库", "高库龄23.9%，季节积压严重，建议做BB-1000捆绑赠品清仓"),
    ("BB-BAG-CN",  "轻便推车挂包妈咪收纳袋",       "CAT-08", "衰退期",  38.00,   99.00, 2700, 320,  800000.00, 116000.00,  404070.00, "拟淘汰清库", "低毛利+低周转衰退尾货，随全类目停采清出"),
]
assert len(SKU_RAW) == 32

# ============ 4. 规则常量与资源池参数（附件04/05 镜像） ============
ROLE_PARAMS = {
    "明星品":     {"ad_w": 1.35, "stk_coeff": 1.20, "ito_cap": 75, "rule": "CR-06", "order": 4},
    "培育品":     {"ad_w": 1.25, "stk_coeff": 1.15, "ito_cap": 80, "rule": "CR-04", "order": 2},
    "利润现金牛": {"ad_w": 1.10, "stk_coeff": 1.00, "ito_cap": 70, "rule": "CR-07", "order": 5},
    "流量引流品": {"ad_w": 0.85, "stk_coeff": 0.95, "ito_cap": 45, "rule": "CR-05", "order": 3},
    "防御稳健品": {"ad_w": 0.75, "stk_coeff": 0.85, "ito_cap": 65, "rule": "CR-08", "order": 6},
    "清仓退出品": {"ad_w": 0.15, "stk_coeff": 0.00, "ito_cap": 30, "rule": "CR-03", "order": 1},
}
ROLE_ORDER = ["利润现金牛", "明星品", "流量引流品", "培育品", "防御稳健品", "清仓退出品"]


def classify_role(yoy_net, aged_ratio, net_margin, ind_yoy, mkt_share, gm_rate, net_share):
    """严格按 CR-02 首个命中顺序判定品类角色"""
    if yoy_net < -0.05 and (aged_ratio >= 0.20 or net_margin < 0.0):
        return "清仓退出品", "CR-03"
    if ind_yoy >= 0.18 and mkt_share <= 0.03 and gm_rate >= 0.42:
        return "培育品", "CR-04"
    if net_share >= 0.15 and gm_rate <= 0.42:
        return "流量引流品", "CR-05"
    if yoy_net >= 0.15 and gm_rate >= 0.48 and net_margin >= 0.12:
        return "明星品", "CR-06"
    if gm_rate >= 0.48 and 0.0 <= yoy_net < 0.15:
        return "利润现金牛", "CR-07"
    return "防御稳健品", "CR-08"


def return_penalty(ret_rate):
    if ret_rate > 0.15:
        return 0.75
    if ret_rate > 0.08:
        return 0.90
    return 1.00


# ============ 5. 自下而上全量计算 ============
# 5.1 渠道×类目明细计算
CH_CAT_ROWS = []
for row in CHANNEL_CAT_RAW:
    (cc_id, cid, ch, gmv, u_sold, ret_amt, u_ret, cogs, ad, comm, ret_loss,
     p_gmv, p_ret, p_ad) = row
    net = f2(gmv - ret_amt)
    p_net = f2(p_gmv - p_ret)
    gp = f2(net - cogs)
    np_amt = f2(gp - ad - comm - ret_loss)
    ret_rate = ret_amt / gmv
    gm_rate = gp / net
    ad_rate = ad / net
    p_ad_rate = p_ad / p_net
    ad_pp_diff = (ad_rate - p_ad_rate) * 100.0
    np_rate = np_amt / net
    loss_rate = ret_loss / gmv
    yoy_net = (net - p_net) / p_net
    CH_CAT_ROWS.append({
        "cc_id": cc_id, "cat_id": cid, "cat_name": MKT_MAP[cid]["cat_name"], "channel": ch,
        "gmv": f2(gmv), "units_sold": u_sold, "ret_amt": f2(ret_amt), "ret_units": u_ret,
        "net": net, "cogs": f2(cogs), "gp": gp, "ad": f2(ad), "comm": f2(comm), "ret_loss": f2(ret_loss),
        "np_amt": np_amt, "ret_rate": ret_rate, "gm_rate": gm_rate, "ad_rate": ad_rate,
        "np_rate": np_rate, "loss_rate": loss_rate,
        "prev_gmv": f2(p_gmv), "prev_ret": f2(p_ret), "prev_net": p_net, "prev_ad": f2(p_ad),
        "prev_ad_rate": p_ad_rate, "ad_pp_diff": ad_pp_diff, "yoy_net": yoy_net,
    })

# 5.2 SKU 明细计算（并强制校验与附件01类目口径 0 误差对齐）
SKU_ROWS = []
for s in SKU_RAW:
    (sid, sname, cid, lc, u_cost, r_price, q_stk, q_aged, yr_gmv, yr_ret, yr_cogs, stag, rnote) = s
    stk_cost = f2(q_stk * u_cost)
    aged_cost = f2(q_aged * u_cost)
    aged_pct = aged_cost / stk_cost
    yr_net = f2(yr_gmv - yr_ret)
    yr_gp = f2(yr_net - yr_cogs)
    yr_gm = yr_gp / yr_net
    ret_r = yr_ret / yr_gmv
    is_high_aged = aged_pct >= 0.20
    is_high_ret = ret_r >= 0.18
    if cid == "CAT-08":
        sku_act = "冻结新增采买，捆绑整车或折扣渠道3个月内清库"
    elif is_high_aged and is_high_ret:
        sku_act = "立即整改尺码/详情页降退+暂停补货，优先私域老客换购消化积压"
    elif is_high_aged:
        sku_act = "暂停常规补货，联合直营门店(SH-S01/CD-S01)及私域礼盒捆绑清库"
    elif is_high_ret:
        sku_act = "补充佩戴/使用视频教程并优化天猫评价引导，压降7天无理由退货"
    else:
        sku_act = "核心健康SKU，按角色备货额度保障供应链稳定供应"
    SKU_ROWS.append({
        "sku_id": sid, "sku_name": sname, "cat_id": cid, "cat_name": MKT_MAP[cid]["cat_name"],
        "lifecycle": lc, "unit_cost": f2(u_cost), "retail_price": f2(r_price),
        "qty_stock": q_stk, "stock_cost": stk_cost, "qty_aged180": q_aged, "aged_cost": aged_cost,
        "aged_pct": aged_pct, "yr_gmv": f2(yr_gmv), "yr_ret": f2(yr_ret), "yr_net": yr_net,
        "yr_cogs": f2(yr_cogs), "yr_gp": yr_gp, "yr_gm": yr_gm, "ret_rate": ret_r,
        "status_tag": stag, "is_high_aged": is_high_aged, "is_high_ret": is_high_ret,
        "sku_action": sku_act, "risk_note": rnote,
    })

# 强制交叉校验 SKU 合计 == 渠道明细合计
for cid in MKT_MAP:
    ch_sub = [r for r in CH_CAT_ROWS if r["cat_id"] == cid]
    sk_sub = [s for s in SKU_ROWS if s["cat_id"] == cid]
    assert sum2(r["gmv"] for r in ch_sub) == sum2(s["yr_gmv"] for s in sk_sub), f"{cid} GMV mismatch"
    assert sum2(r["ret_amt"] for r in ch_sub) == sum2(s["yr_ret"] for s in sk_sub), f"{cid} RET mismatch"
    assert sum2(r["net"] for r in ch_sub) == sum2(s["yr_net"] for s in sk_sub), f"{cid} NET mismatch"
    assert sum2(r["cogs"] for r in ch_sub) == sum2(s["yr_cogs"] for s in sk_sub), f"{cid} COGS mismatch"

# 5.3 类目级聚合与角色判定
TOTAL_NET_SALES = sum2(r["net"] for r in CH_CAT_ROWS)
TOTAL_GMV = sum2(r["gmv"] for r in CH_CAT_ROWS)
TOTAL_RET = sum2(r["ret_amt"] for r in CH_CAT_ROWS)
TOTAL_COGS = sum2(r["cogs"] for r in CH_CAT_ROWS)
TOTAL_GP = sum2(r["gp"] for r in CH_CAT_ROWS)
TOTAL_AD25 = sum2(r["ad"] for r in CH_CAT_ROWS)
TOTAL_COMM = sum2(r["comm"] for r in CH_CAT_ROWS)
TOTAL_LOSS = sum2(r["ret_loss"] for r in CH_CAT_ROWS)
TOTAL_NP = sum2(r["np_amt"] for r in CH_CAT_ROWS)
TOTAL_PREV_NET = sum2(r["prev_net"] for r in CH_CAT_ROWS)
TOTAL_PREV_AD = sum2(r["prev_ad"] for r in CH_CAT_ROWS)
TOTAL_STOCK_COST = sum2(s["stock_cost"] for s in SKU_ROWS)
TOTAL_AGED_COST = sum2(s["aged_cost"] for s in SKU_ROWS)

CAT_AGG = []
for m in MARKET_RAW:
    cid = m[0]
    ch_sub = [r for r in CH_CAT_ROWS if r["cat_id"] == cid]
    sk_sub = [s for s in SKU_ROWS if s["cat_id"] == cid]
    gmv = sum2(r["gmv"] for r in ch_sub)
    ret = sum2(r["ret_amt"] for r in ch_sub)
    net = sum2(r["net"] for r in ch_sub)
    cogs = sum2(r["cogs"] for r in ch_sub)
    gp = sum2(r["gp"] for r in ch_sub)
    ad = sum2(r["ad"] for r in ch_sub)
    comm = sum2(r["comm"] for r in ch_sub)
    loss = sum2(r["ret_loss"] for r in ch_sub)
    np_amt = sum2(r["np_amt"] for r in ch_sub)
    p_net = sum2(r["prev_net"] for r in ch_sub)
    p_ad = sum2(r["prev_ad"] for r in ch_sub)
    stk_cost = sum2(s["stock_cost"] for s in sk_sub)
    aged_cost = sum2(s["aged_cost"] for s in sk_sub)

    net_share = net / TOTAL_NET_SALES
    ret_rate = ret / gmv
    gm_rate = gp / net
    ad_rate = ad / net
    p_ad_rate = p_ad / p_net
    ad_pp_diff = (ad_rate - p_ad_rate) * 100.0
    loss_rate = loss / gmv
    np_rate = np_amt / net
    yoy_net = (net - p_net) / p_net
    aged_ratio = aged_cost / stk_cost
    ito_days = stk_cost / cogs * 365.0
    mkt_share = (net / 10000.0) / m[2]

    role, rule_id = classify_role(yoy_net, aged_ratio, np_rate, m[3], mkt_share, gm_rate, net_share)
    rp = ROLE_PARAMS[role]
    ret_pen = return_penalty(ret_rate)

    # 三维风险预警 (CR-09)
    aged_warn = "红灯预警(>=20%)" if aged_ratio >= 0.20 else ("黄灯预警(>=15%)" if aged_ratio >= 0.15 else "正常")
    ito_warn = "清仓冻结(停补清出)" if role == "清仓退出品" else ("周转超限预警" if ito_days > rp["ito_cap"] else "达标")
    ret_warn = "退货红灯(>15%)" if ret_rate > 0.15 else ("退货黄灯(>8%)" if ret_rate > 0.08 else "正常(<=8%)")
    cow_erosion = (role == "利润现金牛" and np_rate < 0.12)

    ad_base = (net / 10000.0) * rp["ad_w"] * ret_pen
    stk_base = (cogs / 10000.0) * (rp["ito_cap"] / 365.0) * rp["stk_coeff"]

    high_aged_cnt = sum(1 for s in sk_sub if s["is_high_aged"])
    high_ret_cnt = sum(1 for s in sk_sub if s["is_high_ret"])

    CAT_AGG.append({
        "cat_id": cid, "cat_name": m[1], "tam_wan": m[2], "ind_yoy": m[3], "cr3": m[4],
        "gmv": gmv, "ret": ret, "net": net, "net_share": net_share, "ret_rate": ret_rate,
        "cogs": cogs, "gp": gp, "gm_rate": gm_rate, "ad25": ad, "ad_rate25": ad_rate,
        "comm": comm, "ret_loss": loss, "loss_rate": loss_rate, "np_amt": np_amt, "np_rate": np_rate,
        "prev_net": p_net, "yoy_net": yoy_net, "prev_ad": p_ad, "prev_ad_rate": p_ad_rate,
        "ad_pp_diff": ad_pp_diff, "stock_cost": stk_cost, "aged_cost": aged_cost,
        "aged_ratio": aged_ratio, "ito_days": ito_days, "mkt_share": mkt_share,
        "role": role, "rule_id": rule_id, "ad_w": rp["ad_w"], "ret_pen": ret_pen,
        "ad_base": ad_base, "ito_cap": rp["ito_cap"], "stk_coeff": rp["stk_coeff"], "stk_base": stk_base,
        "aged_warn": aged_warn, "ito_warn": ito_warn, "ret_warn": ret_warn, "cow_erosion": cow_erosion,
        "high_aged_cnt": high_aged_cnt, "high_ret_cnt": high_ret_cnt,
    })

# 5.4 CR-10 & CR-11 双池资源分配（含基线对比 & 激进压测敏感性）
SUM_AD_BASE = sum(c["ad_base"] for c in CAT_AGG)
SUM_STK_BASE = sum(c["stk_base"] for c in CAT_AGG)

# 敏感性方案C参数：明星权重 1.45, 培育 1.25, 现金牛 1.10, 流量 0.80, 防御 0.70, 清仓 0.10; 红灯退货惩罚 0.60
SENS_W = {"明星品": 1.45, "培育品": 1.25, "利润现金牛": 1.10, "流量引流品": 0.80, "防御稳健品": 0.70, "清仓退出品": 0.10}
for c in CAT_AGG:
    pen_c = 0.60 if c["ret_rate"] > 0.15 else c["ret_pen"]
    c["ad_base_c"] = (c["net"] / 10000.0) * SENS_W[c["role"]] * pen_c
SUM_AD_BASE_C = sum(c["ad_base_c"] for c in CAT_AGG)

for c in CAT_AGG:
    c["ad26"] = float(d2(float(AD_POOL_CNY) * c["ad_base"] / SUM_AD_BASE))
    c["ad26_share"] = c["ad26"] / float(AD_POOL_CNY)
    c["ad_vs_25"] = f2(c["ad26"] - c["ad25"])
    c["ad_vs_25_pct"] = c["ad_vs_25"] / c["ad25"]
    c["ad_rate26"] = c["ad26"] / c["net"]
    c["ad_base_inert"] = float(d2(float(AD_POOL_CNY) * c["net"] / TOTAL_NET_SALES))
    c["ad_rebal_shift"] = f2(c["ad26"] - c["ad_base_inert"])
    c["ad26_sens_c"] = float(d2(float(AD_POOL_CNY) * c["ad_base_c"] / SUM_AD_BASE_C))
    c["stk26"] = float(d2(float(STK_POOL_CNY) * c["stk_base"] / SUM_STK_BASE))
    c["stk_adj"] = f2(c["stk26"] - c["stock_cost"])

# 验证双池合计误差（若有微小分位舍入差，记录于 stats，最好检查 exact sum）
AD26_SUM = sum2(c["ad26"] for c in CAT_AGG)
AD_INERT_SUM = sum2(c["ad_base_inert"] for c in CAT_AGG)
AD_SENSC_SUM = sum2(c["ad26_sens_c"] for c in CAT_AGG)
STK26_SUM = sum2(c["stk26"] for c in CAT_AGG)

# 5.5 角色汇总 & 渠道汇总
ROLE_AGG = {}
for role in ROLE_ORDER:
    sub = [c for c in CAT_AGG if c["role"] == role]
    gmv = sum2(c["gmv"] for c in sub)
    net = sum2(c["net"] for c in sub)
    ad25 = sum2(c["ad25"] for c in sub)
    ad26 = sum2(c["ad26"] for c in sub)
    ad_in = sum2(c["ad_base_inert"] for c in sub)
    stk_cur = sum2(c["stock_cost"] for c in sub)
    stk26 = sum2(c["stk26"] for c in sub)
    ROLE_AGG[role] = {
        "count": len(sub), "cats": [c["cat_id"] for c in sub],
        "cat_names": [c["cat_name"] for c in sub],
        "gmv": gmv, "net": net, "net_share": net / TOTAL_NET_SALES,
        "ad25": ad25, "ad26": ad26, "ad_vs_25": f2(ad26 - ad25),
        "ad_inert": ad_in, "ad_shift": f2(ad26 - ad_in),
        "stk_cur": stk_cur, "stk26": stk26, "stk_adj": f2(stk26 - stk_cur),
    }

CH_AGG = {}
for ch in CHANNELS:
    sub = [r for r in CH_CAT_ROWS if r["channel"] == ch]
    gmv = sum2(r["gmv"] for r in sub)
    ret = sum2(r["ret_amt"] for r in sub)
    net = sum2(r["net"] for r in sub)
    cogs = sum2(r["cogs"] for r in sub)
    gp = sum2(r["gp"] for r in sub)
    ad = sum2(r["ad"] for r in sub)
    comm = sum2(r["comm"] for r in sub)
    loss = sum2(r["ret_loss"] for r in sub)
    np_amt = sum2(r["np_amt"] for r in sub)
    p_net = sum2(r["prev_net"] for r in sub)
    p_ad = sum2(r["prev_ad"] for r in sub)
    CH_AGG[ch] = {
        "gmv": gmv, "ret": ret, "net": net, "net_share": net / TOTAL_NET_SALES,
        "ret_rate": ret / gmv, "gm_rate": gp / net, "ad25": ad, "ad_rate": ad / net,
        "prev_ad_rate": p_ad / p_net, "ad_pp_diff": (ad / net - p_ad / p_net) * 100.0,
        "comm": comm, "ret_loss": loss, "loss_rate": loss / gmv,
        "np_amt": np_amt, "np_rate": np_amt / net, "yoy_net": (net - p_net) / p_net,
    }


# ============ 6. Excel 样式与写作助手 ============
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
SUB_FILL = PatternFill("solid", fgColor="EAF1FB")
TOT_FILL = PatternFill("solid", fgColor="F2F4F8")
WARN_FILL = PatternFill("solid", fgColor="FFF2CC")
RED_FILL = PatternFill("solid", fgColor="FCE4D6")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
NOTE_FONT = Font(size=9, color="595959", italic=True)
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
BOLD_FONT = Font(bold=True, size=10)
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP_TOP = Alignment(wrap_text=True, vertical="top")


def put_table(ws, start_row, headers, rows, fmts=None, widths=None, bold_last=False):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=start_row, column=j, value=h)
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.border = THIN
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for i, row in enumerate(rows):
        is_last = bold_last and (i == len(rows) - 1)
        for j, v in enumerate(row, 1):
            c = ws.cell(row=start_row + 1 + i, column=j, value=v)
            c.border = THIN
            c.alignment = WRAP_TOP
            if is_last:
                c.font = BOLD_FONT
                c.fill = TOT_FILL
            if fmts and j in fmts:
                c.number_format = fmts[j]
    if widths:
        autowidth(ws, widths)
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(rows)


def put_note(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = WRAP_TOP
    return row + 1


# ============ 7. 生成 5 份输入附件 (.xlsx) ============
# --- 附件01：国内全渠道分品类经营流水 ---
wb1 = openpyxl.Workbook()
ws1 = wb1.active
ws1.title = "口径说明"
write_title(ws1, "附件01 · 棉朵BloomBaby 2025国内全渠道分品类经营流水（CNY）", 6)
r = put_note(ws1, 3, f"基准时间：{ASOF} | 本期统计窗：{PERIOD_CUR}（近12个月滚动经营周期）；对比基期：{PERIOD_PREV}。")
r = put_note(ws1, r, "币种口径：纯人民币（CNY，元）。覆盖国内4大渠道：天猫官方旗舰店、京东自营/POP、微信小程序私域、直营旗舰店(SH-S01上海静安/CD-S01成都春熙)。")
r = put_note(ws1, r, "指标口径：净销售额 = 含税GMV - 退货金额；毛利额 = 净销售额 - 商品采购成本；贡献净利润 = 毛利额 - 站内付费广告费 - 平台佣金及履约费 - 退货损耗金额。")
r = put_note(ws1, r, "注意：本表仅提供原始交易与成本发生额，类目聚合汇总、同比增速、广告费率变化pp及贡献净利率须由分析方自下而上计算。")

ws1_cur = wb1.create_sheet("渠道品类经营明细")
put_table(ws1_cur, 1,
          ["记录ID", "类目ID", "类目名称", "渠道", "含税GMV(元)", "销售件数", "退货金额(元)", "退货件数",
           "商品采购成本(元)", "站内付费广告费(元)", "平台佣金及履约费(元)", "退货损耗金额(元)"],
          [[x["cc_id"], x["cat_id"], x["cat_name"], x["channel"], x["gmv"], x["units_sold"], x["ret_amt"],
            x["ret_units"], x["cogs"], x["ad"], x["comm"], x["ret_loss"]] for x in CH_CAT_ROWS],
          fmts={5: "#,##0.00", 6: "#,##0", 7: "#,##0.00", 8: "#,##0", 9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00", 12: "#,##0.00"},
          widths=[8, 9, 24, 24, 15, 10, 14, 10, 16, 16, 18, 15])

ws1_prev = wb1.create_sheet("基期同比对比明细")
put_table(ws1_prev, 1,
          ["记录ID", "类目ID", "类目名称", "渠道", "上期含税GMV(元)", "上期退货金额(元)", "上期净销售额(元)", "上期站内广告费(元)"],
          [[x["cc_id"], x["cat_id"], x["cat_name"], x["channel"], x["prev_gmv"], x["prev_ret"], x["prev_net"], x["prev_ad"]]
           for x in CH_CAT_ROWS],
          fmts={5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00"},
          widths=[8, 9, 24, 24, 16, 15, 16, 16])
wb1.save(os.path.join(ATT, "附件01_国内全渠道分品类经营流水.xlsx"))

# --- 附件02：国内母婴行业市场与竞争对标表 ---
wb2 = openpyxl.Workbook()
ws2 = wb2.active
ws2.title = "口径说明"
write_title(ws2, "附件02 · 2025国内母婴行业市场规模与渠道流量成本趋势", 6)
r = put_note(ws2, 3, "市场口径来源：中国母婴电商行业监测白皮书（2025Q3滚动口径，纯CNY万元）。")
r = put_note(ws2, r, "关键关联公式：我方国内市占率 = (附件01类目近12月净销售额 / 10000) / 本表2025国内市场规模TAM(万元)，用于CR-04培育品判定。")
r = put_note(ws2, r, "竞争对标表含国内4大渠道2024 vs 2025 CPC与转化率变化趋势，供利润重平衡与渠道迁移测算参考。")

ws2_mkt = wb2.create_sheet("行业市场规模与竞争格局")
put_table(ws2_mkt, 1,
          ["类目ID", "类目名称", "2025国内TAM(万元)", "行业近12月同比增速", "头部CR3集中度", "竞品平均退货率", "2026行业预测增速", "竞争格局与价格带特征"],
          [[m[0], m[1], m[2], m[3], m[4], m[5], m[6], m[7]] for m in MARKET_RAW],
          fmts={3: "#,##0", 4: "+0.0%;-0.0%;0.0%", 5: "0.0%", 6: "0.0%", 7: "+0.0%;-0.0%;0.0%"},
          widths=[9, 24, 18, 17, 14, 14, 16, 48])

ws2_trf = wb2.create_sheet("国内渠道流量成本趋势")
put_table(ws2_trf, 1,
          ["渠道", "年份", "平均CPC(元)", "平均CVR", "单客获客成本CAC(元)", "渠道平均退货率", "流量成本与退货趋势研判"],
          CHANNEL_TRAFFIC_RAW,
          fmts={3: "0.00", 4: "0.0%", 5: "0.00", 6: "0.0%"},
          widths=[26, 8, 12, 10, 18, 14, 48])
wb2.save(os.path.join(ATT, "附件02_国内母婴行业市场与竞争对标表.xlsx"))

# --- 附件03：国内SKU货盘库存与库龄明细 ---
wb3 = openpyxl.Workbook()
ws3 = wb3.active
ws3.title = "口径说明"
write_title(ws3, "附件03 · 棉朵BloomBaby 2025-11-01 国内SKU货盘库存与库龄明细（32个SKU）", 6)
r = put_note(ws3, 3, f"库存盘点时点：{ASOF}（双11备货快照）；全量32个国内主力SKU（8大类目每类目4个），含单品成本、库存数量、库龄>180天件数及近12月交易实绩。")
r = put_note(ws3, r, "校验约束：按类目汇总的近12月含税GMV、退货金额、商品成本与附件01完全一致（零误差勾稽）。")
r = put_note(ws3, r, "风险判定阈值（参见附件05）：单SKU库龄>180天占比>=20.0%标为高库龄风险SKU；单SKU退货率>=18.0%标为高退货元凶SKU。")

ws3_sku = wb3.create_sheet("国内SKU货盘明细")
put_table(ws3_sku, 1,
          ["SKU编码", "SKU名称", "类目ID", "类目名称", "生命周期", "单位采购成本(元)", "国内零售价(元)",
           "当前在库数量(件)", "期末库存成本(元)", "库龄>180天件数(件)", "库龄>180天库存成本(元)",
           "近12月含税GMV(元)", "近12月退货金额(元)", "近12月净销售额(元)", "近12月商品成本(元)", "当前状态标签", "风险诊断备注"],
          [[s["sku_id"], s["sku_name"], s["cat_id"], s["cat_name"], s["lifecycle"], s["unit_cost"], s["retail_price"],
            s["qty_stock"], s["stock_cost"], s["qty_aged180"], s["aged_cost"], s["yr_gmv"], s["yr_ret"], s["yr_net"],
            s["yr_cogs"], s["status_tag"], s["risk_note"]] for s in SKU_ROWS],
          fmts={6: "#,##0.00", 7: "#,##0.00", 8: "#,##0", 9: "#,##0.00", 10: "#,##0", 11: "#,##0.00",
                12: "#,##0.00", 13: "#,##0.00", 14: "#,##0.00", 15: "#,##0.00"},
          widths=[13, 28, 8, 22, 10, 15, 13, 14, 15, 16, 18, 15, 15, 15, 15, 12, 42])
wb3.save(os.path.join(ATT, "附件03_国内SKU货盘库存与库龄明细.xlsx"))

# --- 附件04：2026国内年度预算池与约束参数 ---
wb4 = openpyxl.Workbook()
ws4 = wb4.active
ws4.title = "口径说明"
write_title(ws4, "附件04 · 2026国内全渠道年度资源池与硬约束参数", 6)
r = put_note(ws4, 3, "面对2025国内站内CPC同比上涨及部分类目高退货吞噬毛利，2026年度实施「控费重平衡」双池预算约束：")
r = put_note(ws4, r, "1）站内广告预算池严格封顶 ¥18,000,000.00（1,800万元），按 CR-10「净销售额×角色权重×退货损耗惩罚系数」加权分配；")
r = put_note(ws4, r, "2）年度滚存备货资金额度池严格封顶 ¥10,000,000.00（1,000万元），按 CR-11「年度商品成本×(目标周转上限/365)×备货角色系数」加权分配，清仓品系数=0.00（冻结新增采买）。")

ws4_pool = wb4.create_sheet("2026资源池总盘与硬约束")
put_table(ws4_pool, 1,
          ["约束编号", "约束项名称", "设定值/数值", "单位", "业务管控说明"],
          [
              ["C-01", "2026国内站内广告总预算池", 18000000.00, "CNY(元)", "8大类目站内付费推广合计封顶1,800万元（严控费率通胀）"],
              ["C-02", "2026年度滚存备货资金总池", 10000000.00, "CNY(元)", "8大类目期末核定备货资金合计封顶1,000万元（较现状1,041万压降去水）"],
              ["C-03", "清仓退出品新增备货上限", 0.00, "CNY(元)", "CR-03清仓品备货系数强制为0.00，严禁新增采买，现有库存全量清出"],
              ["C-04", "利润现金牛健康贡献净利率下限", 0.12, "比率(12%)", "利润现金牛若贡献净利率<12.0%，须触发利润侵蚀重平衡预警与渠道迁移"],
              ["C-05", "单SKU高库龄风险线 / 高退货红线", 0.20, "比率(20%/18%)", "SKU库龄>180天占比>=20%标为高库龄SKU；SKU退货率>=18%标为高退货元凶SKU"],
          ],
          fmts={3: "#,##0.00"}, widths=[10, 30, 16, 14, 52])

ws4_role = wb4.create_sheet("分角色配置权重与周转上限")
put_table(ws4_role, 1,
          ["角色名称", "判定规则", "广告角色基础权重", "备货角色弹性系数", "目标周转天数上限(天)", "资源配置战略意图"],
          [
              ["明星品", "CR-06", 1.35, 1.20, 75, "倾斜付费流量与前置安全库存，放大高毛利高增速规模效应"],
              ["培育品", "CR-04", 1.25, 1.15, 80, "给予蓝海增量投放与新品备货空间，加速爬坡抢占国内市占率"],
              ["利润现金牛", "CR-07", 1.10, 1.00, 70, "稳健护盘核心利润池（高于传统1.0权重以对冲公域流量通胀，但受退货惩罚约束）"],
              ["流量引流品", "CR-05", 0.85, 0.95, 45, "严控低毛利公域盲目烧钱拉新（权重下调至0.85），保持45天快周转防缺货"],
              ["防御稳健品", "CR-08", 0.75, 0.85, 65, "压缩非核心投放与库存水位，向高回报与高增长类目腾挪资金"],
              ["清仓退出品", "CR-03", 0.15, 0.00, 30, "仅保留极少量清仓引流预算（0.15），新增采买额度归零冻结"],
          ],
          fmts={3: "0.00", 4: "0.00", 5: "0"}, widths=[14, 10, 16, 16, 20, 52])

ws4_pen = wb4.create_sheet("退货损耗惩罚阶梯表")
put_table(ws4_pen, 1,
          ["阶梯档位", "类目综合退货率区间", "退货惩罚系数", "管控规则说明"],
          [
              ["正常绿灯", "综合退货率 <= 8.0%", 1.00, "退货损耗可控，按角色基础权重足额配置2026广告预算"],
              ["轻度黄灯", "8.0% < 综合退货率 <= 15.0%", 0.90, "存在退货损耗侵蚀风险，投放权重打9折（扣减10%）"],
              ["高危红灯", "综合退货率 > 15.0%", 0.75, "触发退货损耗红线，投放权重强制打75折（扣减25%），倒逼先治理再买量"],
          ],
          fmts={3: "0.00"}, widths=[14, 28, 14, 54])
wb4.save(os.path.join(ATT, "附件04_2026国内年度预算池与约束参数.xlsx"))

# --- 附件05：2026品类角色定位规则与验收标准 ---
wb5 = openpyxl.Workbook()
ws5 = wb5.active
ws5.title = "口径说明"
write_title(ws5, "附件05 · 2026国内品类角色定位规则（CR-01~12）与验收标准", 6)
r = put_note(ws5, 3, "本规则集为本次品类战略规划的唯一权威判定依据，所有阈值、优先顺序、惩罚阶梯与验收标准均在此显式锁定。")
r = put_note(ws5, r, "核心原则：判定顺序严格遵守 CR-02 首个命中原则；风险预警（CR-09）独立于角色判定并行触发；资源配置（CR-10/11）须严格校验总额齐平与清仓冻结。")

ws5_cr = wb5.create_sheet("角色判定与资源规则CR01-12")
put_table(ws5_cr, 1,
          ["规则编号", "规则模块", "权威计算公式与判定阈值", "边界与优先约束说明"],
          [
              ["CR-01", "指标计算口径",
               "净销售额=含税GMV-退货金额；净销售额占比=类目净销售额/8类目净销售额总计；净销售额同比=(本期净销-上期净销)/上期净销；综合退货率=退货金额/含税GMV；退货损耗率=退货损耗金额/含税GMV；毛利率=(净销-商品成本)/净销；广告费率=站内广告费/净销；贡献净利润=毛利额-广告费-佣金履约费-退货损耗金额；贡献净利率=贡献净利润/净销；ITO=期末库存成本/年商品成本×365；库龄>180天占比=库龄>180天成本/期末库存成本；我方国内市占率=(净销/10000)/国内TAM(万元)。",
               "所有金额统一CNY元；百分比保留1~2位小数；资源金额四舍五入至分(0.01元)"],
              ["CR-02", "决策树首个命中顺序",
               "严格按 CR-03(清仓退出品) -> CR-04(培育品) -> CR-05(流量引流品) -> CR-06(明星品) -> CR-07(利润现金牛) -> CR-08(防御稳健品) 顺序逐一判定，首个命中即终止并锁定角色。",
               "严禁跳过顺序或多重归类"],
              ["CR-03", "清仓退出品判定",
               "净销售额同比 < -5.0% 且 (库龄>180天占比 >= 20.0% 或 贡献净利率 < 0.0%)",
               "必须同时满足负增长<-5%与积压/亏损条件之一；如CAT-06(-4.1%, 库龄18.4%, 净利>0)不触发清仓"],
              ["CR-04", "培育品判定(外部口径)",
               "国内行业同比增速 >= 18.0% 且 我方国内市占率 <= 3.0% 且 毛利率 >= 42.0%",
               "使用附件02行业增速与附件01/02联算市占率；若行业>=18%但市占率>3%(如CAT-04达5.2%)则不入培育品"],
              ["CR-05", "流量引流品判定",
               "净销售额占比 >= 15.0%（分母=8类目净销售额总计）且 毛利率 <= 42.0%",
               "双条件须同时成立；高占比且高毛利类目(如CAT-01/03毛利>=50%)不得误判为流量品"],
              ["CR-06", "明星品判定",
               "净销售额同比 >= 15.0% 且 毛利率 >= 48.0% 且 贡献净利率 >= 12.0%",
               "须同时满足高增速、高毛利及健康净利贡献"],
              ["CR-07", "利润现金牛判定",
               "毛利率 >= 48.0% 且 0.0% <= 净销售额同比 < 15.0%",
               "增速低于明星线但毛利率达标的规模/盈利核心；若贡献净利率<12%仍归利润现金牛但触发CR-09重平衡预警"],
              ["CR-08", "防御稳健品判定",
               "未命中 CR-03 ~ CR-07 的所有剩余类目归入防御稳健品",
               "兜底分类，重在稳住基本盘、控货降险、防止继续滑向清仓区"],
              ["CR-09", "三维经营风险预警",
               "①库龄预警：类目库龄>180天>=15%黄灯、>=20%红灯；②周转预警：ITO>对应角色上限；③退货与侵蚀预警：类目退货率>8%黄灯、>15%红灯，利润现金牛若贡献净利率<12%触发「现金牛利润侵蚀重平衡预警」。SKU级：库龄>=20%标高库龄SKU、退货>=18%标高退货元凶SKU。",
               "独立于角色判定，多风险可并存标注"],
              ["CR-10", "2026广告预算重平衡",
               "广告加权基数 = 净销售额(万元) × 角色广告权重 × 退货惩罚系数；2026核定预算 = ROUND(18,000,000 × 加权基数 / Σ加权基数, 2)。同步对比「按2025净销售额比例惯性分配」基线。",
               "惩罚系数：<=8%取1.00，(8%,15%]取0.90，>15%取0.75"],
              ["CR-11", "2026备货资金池分配",
               "备货加权基数 = 年度商品成本(万元) × (角色周转上限/365) × 备货角色系数；2026核定备货额度 = ROUND(10,000,000 × 备货基数 / Σ备货基数, 2)；备货调整空间 = 核定额度 - 期末现状库存成本。",
               "清仓退出品备货系数=0.00，额度强制为¥0.00"],
              ["CR-12", "渠道重平衡与处置路线",
               "公域高广告/高退货亏损或侵蚀单元(天猫净利率<5%)须限流整改尺码详情与评价引导；引导现金牛/洗护复购向微信小程序私域及SH-S01/CD-S01直营旗舰店迁移；清仓SKU与高库龄SKU须冻结补货并捆绑消化。",
               "须落到具体类目、渠道及问题SKU编码"],
          ],
          widths=[10, 22, 62, 42])

ws5_risk = wb5.create_sheet("三维风险阈值与处置映射")
put_table(ws5_risk, 1,
          ["风险维度", "触发条件", "预警等级", "对应处置动作与渠道要求"],
          [
              ["类目库龄积压", "库龄>180天占比 >= 20.0%", "红灯预警", "清仓冻结补货，折价/赠品捆绑3个月清库"],
              ["类目库龄积压", "15.0% <= 库龄>180天占比 < 20.0%", "黄灯预警", "压缩新品导入频次，门店及私域专题促消化"],
              ["类目周转超限", "ITO > 角色周转天数上限", "周转超限预警", "按CR-11备货额度硬控采买，压降在库深水SKU"],
              ["类目退货损耗", "综合退货率 > 15.0%", "退货红灯(惩罚0.75)", "先冻结公域拉新放量，核查高退货元凶SKU尺码/适配问题"],
              ["类目退货损耗", "8.0% < 综合退货率 <= 15.0%", "退货黄灯(惩罚0.90)", "适度扣减公域权重，优化开箱图文与视频教程"],
              ["现金牛利润侵蚀", "利润现金牛且贡献净利率 < 12.0%", "现金牛重平衡预警", "削减天猫低效付费广告，迁移复购至私域与SH-S01/CD-S01门店"],
              ["SKU高库龄", "单SKU库龄>180天占比 >= 20.0%", "高库龄风险SKU", "停止常规滚动下单，绑定爆品或门店礼包去库存"],
              ["SKU高退货", "单SKU近12月退货率 >= 18.0%", "高退货元凶SKU", "强制详情页尺码/适配警示升级，暂停大促盲目投流"],
          ],
          widths=[16, 30, 20, 52])

ws5_ac = wb5.create_sheet("交付验收标准AC01-08")
put_table(ws5_ac, 1,
          ["验收编号", "验收项", "硬性达标要求"],
          [
              ["AC-01", "全量类目角色判定", "8大类目均须严格按CR-02~08判定角色并给出唯一命中规则编号，不得漏判或错位"],
              ["AC-02", "经营指标自下而上复算", "含税GMV/净销售额/退货率/毛利率/广告费率(及同比pp)/贡献净利率/ITO/库龄/市占率均须由附件01~03复算一致"],
              ["AC-03", "利润/现金牛重平衡识别", "须精准识别CAT-05利润现金牛虽毛利49.6%但被16.8%退货+17.5%广告侵蚀至净利<12%，区别于CAT-01健康现金牛"],
              ["AC-04", "边界辨析准确", "须正确区分CAT-06防御品(YoY -4.1%>-5%且库龄18.4%<20%)不入清仓，CAT-04(市占5.2%>3%)不入培育"],
              ["AC-05", "双池预算公式100%对齐", "广告预算合计¥18,000,000.00、备货额度合计¥10,000,000.00、清仓品备货¥0.00，且给出vs惯性基线转移额"],
              ["AC-06", "渠道与流量通胀对比", "须量化4大国内渠道贡献净利率差异及广告费率同比上涨趋势，提出具体公域控流+私域/门店承接方案"],
              ["AC-07", "三维风险与SKU交叉核验", "须精准定位全部高库龄SKU与高退货元凶SKU(含CAT-01内嵌高退货SKU HT-01-CN)并映射动作"],
              ["AC-08", "交付工作簿与真实公式", "交付物须含多Sheet且核心汇总、角色判定、双池测算及风险标签使用真实Excel公式(SUMIFS/IF/ROUND等)互相勾稽"],
          ],
          widths=[10, 24, 72])
wb5.save(os.path.join(ATT, "附件05_2026品类角色定位规则与验收标准.xlsx"))


# ============ 8. 构建交付工作簿：2026国内全渠道品类角色定位与资源配置表.xlsx（7 Sheets，含真实 Excel 公式） ============
wb_del = openpyxl.Workbook()

# 先建 Sheet6 与 Sheet7（同步底层数据，使所有 Sheet1~5 公式 100% 工作簿内动态计算且无外部链接断链）
ws6 = wb_del.create_sheet("渠道经营底稿_同步附件01_02")
write_title(ws6, "渠道经营与市场行业底稿（同步附件01及附件02，供Sheet1~5实时公式引用）", 17)
put_note(ws6, 2, "表1（行4~35）：32条国内渠道×类目本期与基期原始发生额；表2（行40~47）：8大类目国内TAM与行业增速。")
put_table(ws6, 3,
          ["记录ID", "类目ID", "类目名称", "渠道", "含税GMV(元)", "销售件数", "退货金额(元)", "退货件数",
           "商品采购成本(元)", "站内付费广告费(元)", "平台佣金及履约费(元)", "退货损耗金额(元)",
           "上期含税GMV(元)", "上期退货金额(元)", "上期净销售额(元)", "上期站内广告费(元)"],
          [[x["cc_id"], x["cat_id"], x["cat_name"], x["channel"], x["gmv"], x["units_sold"], x["ret_amt"],
            x["ret_units"], x["cogs"], x["ad"], x["comm"], x["ret_loss"],
            x["prev_gmv"], x["prev_ret"], x["prev_net"], x["prev_ad"]] for x in CH_CAT_ROWS],
          fmts={5: "#,##0.00", 6: "#,##0", 7: "#,##0.00", 8: "#,##0", 9: "#,##0.00", 10: "#,##0.00",
                11: "#,##0.00", 12: "#,##0.00", 13: "#,##0.00", 14: "#,##0.00", 15: "#,##0.00", 16: "#,##0.00"},
          widths=[8, 9, 22, 24, 14, 9, 14, 9, 15, 15, 16, 14, 15, 14, 15, 15])

ws6.cell(row=38, column=1, value="表2：8大核心母婴类目国内市场TAM与竞争格局（同步附件02，行40~47）").font = SECT_FONT
put_table(ws6, 39,
          ["类目ID", "类目名称", "2025国内TAM(万元)", "行业近12月同比增速", "头部CR3集中度", "竞品平均退货率", "2026行业预测增速"],
          [[m[0], m[1], m[2], m[3], m[4], m[5], m[6]] for m in MARKET_RAW],
          fmts={3: "#,##0", 4: "+0.0%;-0.0%;0.0%", 5: "0.0%", 6: "0.0%", 7: "+0.0%;-0.0%;0.0%"})

ws7 = wb_del.create_sheet("SKU库存底稿_同步附件03")
write_title(ws7, "国内32个核心SKU库存与库龄底稿（同步附件03，供Sheet2/Sheet5实时公式汇总）", 16)
put_note(ws7, 2, "行4~35为32个SKU原始在库成本、库龄>180天成本、近12月GMV/退货/成本明细。")
put_table(ws7, 3,
          ["SKU编码", "SKU名称", "类目ID", "类目名称", "生命周期", "单位采购成本(元)", "国内零售价(元)",
           "当前在库数量(件)", "期末库存成本(元)", "库龄>180天件数(件)", "库龄>180天库存成本(元)",
           "近12月含税GMV(元)", "近12月退货金额(元)", "近12月净销售额(元)", "近12月商品成本(元)", "当前状态标签"],
          [[s["sku_id"], s["sku_name"], s["cat_id"], s["cat_name"], s["lifecycle"], s["unit_cost"], s["retail_price"],
            s["qty_stock"], f"=F{4+i}*H{4+i}", s["qty_aged180"], f"=F{4+i}*J{4+i}", s["yr_gmv"], s["yr_ret"],
            f"=L{4+i}-M{4+i}", s["yr_cogs"], s["status_tag"]] for i, s in enumerate(SKU_ROWS)],
          fmts={6: "#,##0.00", 7: "#,##0.00", 8: "#,##0", 9: "#,##0.00", 10: "#,##0", 11: "#,##0.00",
                12: "#,##0.00", 13: "#,##0.00", 14: "#,##0.00", 15: "#,##0.00"},
          widths=[13, 28, 8, 22, 10, 14, 12, 13, 15, 15, 17, 15, 15, 15, 15, 12])

# Sheet 2: 品类经营聚合与角色判定（行4~11=8类目，行12=合计）
ws2_cat = wb_del.create_sheet("品类经营聚合与角色判定", 1)
write_title(ws2_cat, "2026国内全渠道8大类目经营指标聚合与CR-02决策树角色判定（CNY）", 16)
put_note(ws2_cat, 2, "全部指标均由Sheet6/Sheet7通过SUMIFS/INDEX-MATCH实时公式聚合；判定角色与命中规则由CR-03~CR-08嵌套IF公式自动判定。")

cat_headers = [
    "类目ID", "类目名称", "含税GMV(元)", "退货金额(元)", "净销售额(元)", "净销售额占比", "综合退货率",
    "年度商品成本(元)", "毛利额(元)", "毛利率", "2025站内广告费(元)", "2025广告费率",
    "平台佣金及履约费(元)", "退货损耗金额(元)", "退货损耗率", "贡献净利润(元)", "贡献净利率",
    "上期净销售额(元)", "净销售额同比", "上期广告费率", "广告费率变化(pp)",
    "期末库存成本(元)", "库龄>180天成本(元)", "库龄>180天占比", "周转天数ITO(天)",
    "国内TAM(万元)", "行业同比增速", "我方国内市占率", "判定角色", "命中规则"
]
cat_rows_formula = []
S6 = "'渠道经营底稿_同步附件01_02'"
S7 = "'SKU库存底稿_同步附件03'"
for idx, c in enumerate(CAT_AGG):
    rw = 4 + idx
    role_formula = (
        f'=IF(AND(S{rw}<-0.05,OR(X{rw}>=0.2,Q{rw}<0)),"清仓退出品",'
        f'IF(AND(AA{rw}>=0.18,AB{rw}<=0.03,J{rw}>=0.42),"培育品",'
        f'IF(AND(F{rw}>=0.15,J{rw}<=0.42),"流量引流品",'
        f'IF(AND(S{rw}>=0.15,J{rw}>=0.48,Q{rw}>=0.12),"明星品",'
        f'IF(AND(J{rw}>=0.48,S{rw}>=0,S{rw}<0.15),"利润现金牛","防御稳健品")))))'
    )
    rule_formula = (
        f'=IF(AC{rw}="清仓退出品","CR-03",'
        f'IF(AC{rw}="培育品","CR-04",'
        f'IF(AC{rw}="流量引流品","CR-05",'
        f'IF(AC{rw}="明星品","CR-06",'
        f'IF(AC{rw}="利润现金牛","CR-07","CR-08")))))'
    )
    cat_rows_formula.append([
        c["cat_id"], c["cat_name"],
        f"=SUMIFS({S6}!$E$4:$E$35,{S6}!$B$4:$B$35,A{rw})",
        f"=SUMIFS({S6}!$G$4:$G$35,{S6}!$B$4:$B$35,A{rw})",
        f"=C{rw}-D{rw}",
        f"=E{rw}/$E$12",
        f"=D{rw}/C{rw}",
        f"=SUMIFS({S6}!$I$4:$I$35,{S6}!$B$4:$B$35,A{rw})",
        f"=E{rw}-H{rw}",
        f"=I{rw}/E{rw}",
        f"=SUMIFS({S6}!$J$4:$J$35,{S6}!$B$4:$B$35,A{rw})",
        f"=K{rw}/E{rw}",
        f"=SUMIFS({S6}!$K$4:$K$35,{S6}!$B$4:$B$35,A{rw})",
        f"=SUMIFS({S6}!$L$4:$L$35,{S6}!$B$4:$B$35,A{rw})",
        f"=N{rw}/C{rw}",
        f"=I{rw}-K{rw}-M{rw}-N{rw}",
        f"=P{rw}/E{rw}",
        f"=SUMIFS({S6}!$O$4:$O$35,{S6}!$B$4:$B$35,A{rw})",
        f"=(E{rw}-R{rw})/R{rw}",
        f"=SUMIFS({S6}!$P$4:$P$35,{S6}!$B$4:$B$35,A{rw})/R{rw}",
        f"=(L{rw}-T{rw})*100",
        f"=SUMIFS({S7}!$I$4:$I$35,{S7}!$C$4:$C$35,A{rw})",
        f"=SUMIFS({S7}!$K$4:$K$35,{S7}!$C$4:$C$35,A{rw})",
        f"=W{rw}/V{rw}",
        f"=V{rw}/H{rw}*365",
        f"=INDEX({S6}!$C$40:$C$47,MATCH(A{rw},{S6}!$A$40:$A$47,0))",
        f"=INDEX({S6}!$D$40:$D$47,MATCH(A{rw},{S6}!$A$40:$A$47,0))",
        f"=(E{rw}/10000)/Z{rw}",
        role_formula,
        rule_formula,
    ])
# Row 12: 合计/整体加权行
cat_rows_formula.append([
    "TOTAL", "全盘合计/加权均值",
    "=SUM(C4:C11)", "=SUM(D4:D11)", "=SUM(E4:E11)", "=SUM(F4:F11)", "=D12/C12",
    "=SUM(H4:H11)", "=SUM(I4:I11)", "=I12/E12", "=SUM(K4:K11)", "=K12/E12",
    "=SUM(M4:M11)", "=SUM(N4:N11)", "=N12/C12", "=SUM(P4:P11)", "=P12/E12",
    "=SUM(R4:R11)", "=(E12-R12)/R12", f"=SUM({S6}!$P$4:$P$35)/R12", "=(L12-T12)*100",
    "=SUM(V4:V11)", "=SUM(W4:W11)", "=W12/V12", "=V12/H12*365",
    "=SUM(Z4:Z11)", "—", "=(E12/10000)/Z12", "6大角色/8类目", "CR-02"
])
put_table(ws2_cat, 3, cat_headers, cat_rows_formula,
          fmts={3: "#,##0.00", 4: "#,##0.00", 5: "#,##0.00", 6: "0.0%", 7: "0.00%",
                8: "#,##0.00", 9: "#,##0.00", 10: "0.00%", 11: "#,##0.00", 12: "0.00%",
                13: "#,##0.00", 14: "#,##0.00", 15: "0.00%", 16: "#,##0.00", 17: "0.00%",
                18: "#,##0.00", 19: "+0.0%;-0.0%;0.0%", 20: "0.00%", 21: "+0.00;-0.00;0.00",
                22: "#,##0.00", 23: "#,##0.00", 24: "0.0%", 25: "0.0",
                26: "#,##0", 27: "+0.0%;-0.0%;0.0%", 28: "0.00%"},
          widths=[8, 22, 15, 13, 15, 11, 10, 15, 14, 9, 15, 11, 15, 14, 10, 14, 10, 14, 11, 11, 12, 15, 15, 11, 12, 12, 11, 12, 13, 9],
          bold_last=True)

# Sheet 3: 双池资源配置与重平衡测算
ws3_res = wb_del.create_sheet("双池资源配置与重平衡测算", 2)
write_title(ws3_res, "2026双池资源配置测算（站内广告¥1,800万 + 备货资金¥1,000万）与基线对比", 16)
put_note(ws3_res, 2, "全部预算分配、退货惩罚系数、基线惯性转移额与备货压降/扩容空间均采用真实Excel公式链接Sheet2计算。")

S2 = "'品类经营聚合与角色判定'"
res_headers = [
    "类目ID", "类目名称", "判定角色", "2025净销售额(元)", "综合退货率", "2025实际广告费(元)",
    "角色广告权重", "退货惩罚系数", "广告加权基数(万元)", "2026重平衡广告预算(元)", "占1800万预算比",
    "vs 2025广告增减(元)", "2026目标广告费率", "基线_按净销比例惯性(元)", "重平衡净转移额(vs基线)",
    "目标周转上限(天)", "备货角色系数", "备货加权基数(万元)", "2026核定备货额度(元)", "期末现状库存(元)", "备货调整空间(元)"
]
res_rows = []
for idx in range(len(CAT_AGG)):
    rw = 4 + idx
    w_f = f'=IF(C{rw}="明星品",1.35,IF(C{rw}="培育品",1.25,IF(C{rw}="利润现金牛",1.10,IF(C{rw}="流量引流品",0.85,IF(C{rw}="防御稳健品",0.75,0.15)))))'
    p_f = f'=IF(E{rw}>0.15,0.75,IF(E{rw}>0.08,0.90,1.00))'
    cap_f = f'=IF(C{rw}="明星品",75,IF(C{rw}="培育品",80,IF(C{rw}="利润现金牛",70,IF(C{rw}="流量引流品",45,IF(C{rw}="防御稳健品",65,30)))))'
    sc_f = f'=IF(C{rw}="明星品",1.20,IF(C{rw}="培育品",1.15,IF(C{rw}="利润现金牛",1.00,IF(C{rw}="流量引流品",0.95,IF(C{rw}="防御稳健品",0.85,0.00)))))'
    res_rows.append([
        f"={S2}!A{rw}", f"={S2}!B{rw}", f"={S2}!AC{rw}", f"={S2}!E{rw}", f"={S2}!G{rw}", f"={S2}!K{rw}",
        w_f, p_f, f"=(D{rw}/10000)*G{rw}*H{rw}",
        f"=ROUND(18000000*I{rw}/$I$12,2)", f"=J{rw}/$J$12", f"=J{rw}-F{rw}", f"=J{rw}/D{rw}",
        f"=ROUND(18000000*D{rw}/$D$12,2)", f"=J{rw}-N{rw}",
        cap_f, sc_f, f"=({S2}!H{rw}/10000)*(P{rw}/365)*Q{rw}",
        f"=ROUND(10000000*R{rw}/$R$12,2)", f"={S2}!V{rw}", f"=S{rw}-T{rw}"
    ])
res_rows.append([
    "TOTAL", "全盘合计", "—", "=SUM(D4:D11)", f"={S2}!G12", "=SUM(F4:F11)",
    "—", "—", "=SUM(I4:I11)", "=SUM(J4:J11)", "=SUM(K4:K11)", "=J12-F12", "=J12/D12",
    "=SUM(N4:N11)", "=J12-N12", "—", "—", "=SUM(R4:R11)", "=SUM(S4:S11)", "=SUM(T4:T11)", "=S12-T12"
])
r3_end = put_table(ws3_res, 3, res_headers, res_rows,
                   fmts={4: "#,##0.00", 5: "0.00%", 6: "#,##0.00", 7: "0.00", 8: "0.00", 9: "#,##0.00",
                         10: "#,##0.00", 11: "0.0%", 12: "+#,##0.00;-#,##0.00;0.00", 13: "0.00%",
                         14: "#,##0.00", 15: "+#,##0.00;-#,##0.00;0.00", 16: "0", 17: "0.00",
                         18: "#,##0.00", 19: "#,##0.00", 20: "#,##0.00", 21: "+#,##0.00;-#,##0.00;0.00"},
                   widths=[8, 22, 12, 15, 10, 15, 11, 11, 14, 16, 12, 15, 12, 16, 16, 12, 11, 14, 16, 15, 15],
                   bold_last=True)

# Sheet 3 表2: 敏感性方案对比（方案A 惯性 vs 方案B CR-10标准重平衡 vs 方案C 激进压测）
r3_s2 = r3_end + 2
ws3_res.cell(row=r3_s2, column=1, value="表2：广告资源配置方案敏感性与重平衡对比（CR-10 标准 vs 历史惯性 vs 激进治理压测）").font = SECT_FONT
sens_headers = ["类目ID", "类目名称", "判定角色", "方案A：按净销比例惯性(元)", "方案B：CR-10标准重平衡(元)",
                "方案C：激进压测(红灯0.60/明星1.45)加权基数", "方案C：激进压测预算(元)", "方案C vs 方案B增减(元)"]
sens_rows = []
for idx in range(len(CAT_AGG)):
    rw = 4 + idx
    srw = r3_s2 + 2 + idx
    c_w = f'=IF(C{srw}="明星品",1.45,IF(C{srw}="培育品",1.25,IF(C{srw}="利润现金牛",1.10,IF(C{srw}="流量引流品",0.80,IF(C{srw}="防御稳健品",0.70,0.10)))))'
    c_p = f'=IF(E{rw}>0.15,0.60,H{rw})'
    sens_rows.append([
        f"=A{rw}", f"=B{rw}", f"=C{rw}", f"=N{rw}", f"=J{rw}",
        f"=(D{rw}/10000)*({c_w[1:]})*({c_p[1:]})",
        f"=ROUND(18000000*F{srw}/$F${r3_s2+10},2)",
        f"=G{srw}-E{srw}"
    ])
sens_rows.append([
    "TOTAL", "合计", "—",
    f"=SUM(D{r3_s2+2}:D{r3_s2+9})", f"=SUM(E{r3_s2+2}:E{r3_s2+9})",
    f"=SUM(F{r3_s2+2}:F{r3_s2+9})", f"=SUM(G{r3_s2+2}:G{r3_s2+9})", f"=G{r3_s2+10}-E{r3_s2+10}"
])
put_table(ws3_res, r3_s2 + 1, sens_headers, sens_rows,
          fmts={4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "+#,##0.00;-#,##0.00;0.00"},
          bold_last=True)

# Sheet 4: 渠道重平衡与流量成本分析
ws4_ch = wb_del.create_sheet("渠道重平衡与流量成本分析", 3)
write_title(ws4_ch, "2025国内4大渠道效率对比与32个类目×渠道重平衡矩阵（CNY）", 15)
put_note(ws4_ch, 2, "表1按4大国内渠道SUMIFS汇总；表2逐条展示32个类目×渠道P&L瀑布及公域限流/私域门店迁移策略。")

ch_headers = ["渠道名称", "含税GMV(元)", "净销售额(元)", "占全盘净销比", "综合退货率", "毛利率",
              "2025广告费(元)", "2025广告费率", "上期广告费率", "广告费率变化(pp)",
              "退货损耗金额(元)", "贡献净利润(元)", "贡献净利率", "2026渠道重平衡战略定位"]
ch_strat = {
    "天猫官方旗舰店": "公域控流提效：削减高退货/低毛利盲目投流，严控费率上限并整顿试穿退货",
    "京东自营/POP": "稳盘提纯：聚焦大件出行与刚需纸尿裤自营稳收，保持13%合理费率",
    "微信小程序私域": "利润承接主池：承接棉纺/敏肌/消耗品高净利复购（净利率40%+）",
    "直营旗舰店(SH-S01/CD-S01)": "体验降退样板：发挥SH-S01与CD-S01试穿/试推高客单优势，引导企微留存",
}
ch_rows = []
for idx, ch in enumerate(CHANNELS):
    rw = 4 + idx
    ch_rows.append([
        ch,
        f"=SUMIFS({S6}!$E$4:$E$35,{S6}!$D$4:$D$35,A{rw})",
        f"=SUMIFS({S6}!$E$4:$E$35,{S6}!$D$4:$D$35,A{rw})-SUMIFS({S6}!$G$4:$G$35,{S6}!$D$4:$D$35,A{rw})",
        f"=C{rw}/$C$8",
        f"=SUMIFS({S6}!$G$4:$G$35,{S6}!$D$4:$D$35,A{rw})/B{rw}",
        f"=(C{rw}-SUMIFS({S6}!$I$4:$I$35,{S6}!$D$4:$D$35,A{rw}))/C{rw}",
        f"=SUMIFS({S6}!$J$4:$J$35,{S6}!$D$4:$D$35,A{rw})",
        f"=G{rw}/C{rw}",
        f"=SUMIFS({S6}!$P$4:$P$35,{S6}!$D$4:$D$35,A{rw})/SUMIFS({S6}!$O$4:$O$35,{S6}!$D$4:$D$35,A{rw})",
        f"=(H{rw}-I{rw})*100",
        f"=SUMIFS({S6}!$L$4:$L$35,{S6}!$D$4:$D$35,A{rw})",
        f"=(C{rw}-SUMIFS({S6}!$I$4:$I$35,{S6}!$D$4:$D$35,A{rw}))-G{rw}-SUMIFS({S6}!$K$4:$K$35,{S6}!$D$4:$D$35,A{rw})-K{rw}",
        f"=L{rw}/C{rw}",
        ch_strat[ch],
    ])
ch_rows.append([
    "全渠道合计", "=SUM(B4:B7)", "=SUM(C4:C7)", "=SUM(D4:D7)",
    f"=SUM({S6}!$G$4:$G$35)/B8", f"=(C8-SUM({S6}!$I$4:$I$35))/C8",
    "=SUM(G4:G7)", "=G8/C8", f"=SUM({S6}!$P$4:$P$35)/SUM({S6}!$O$4:$O$35)", "=(H8-I8)*100",
    "=SUM(K4:K7)", "=SUM(L4:L7)", "=L8/C8", "核心迁移：压缩天猫低效买量，转向私域与线下双旗舰店"
])
r4_end = put_table(ws4_ch, 3, ch_headers, ch_rows,
                   fmts={2: "#,##0.00", 3: "#,##0.00", 4: "0.0%", 5: "0.00%", 6: "0.00%",
                         7: "#,##0.00", 8: "0.00%", 9: "0.00%", 10: "+0.00;-0.00;0.00",
                         11: "#,##0.00", 12: "#,##0.00", 13: "0.00%"},
                   widths=[26, 15, 15, 11, 10, 9, 15, 11, 11, 13, 14, 15, 10, 48],
                   bold_last=True)

r4_t2 = r4_end + 2
ws4_ch.cell(row=r4_t2, column=1, value="表2：32条（类目 × 渠道）经营盈利瀑布与重平衡指令明细").font = SECT_FONT
cc_headers = ["记录ID", "类目ID", "类目名称", "渠道", "含税GMV(元)", "净销售额(元)", "退货率",
              "毛利率", "2025广告费率", "广告费率变化(pp)", "退货损耗(元)", "贡献净利润(元)", "贡献净利率", "重平衡处置指令"]
cc_rows = []
for idx in range(len(CH_CAT_ROWS)):
    s6r = 4 + idx
    rw = r4_t2 + 2 + idx
    cmd_f = (
        f'=IF(B{rw}="CAT-08","清仓停投：仅留极低尾货清仓流",'
        f'IF(AND(M{rw}<0.05,G{rw}>0.15),"高危重平衡：立即削减公域广告+整改退货，转私域/门店",'
        f'IF(M{rw}<0.05,"控费降本：压降广告费率并优化单品转化",'
        f'IF(M{rw}>=0.30,"优质高利池：放大复购承接与会员礼盒转化","稳健经营：维持合理ROI与周转"))))'
    )
    cc_rows.append([
        f"={S6}!A{s6r}", f"={S6}!B{s6r}", f"={S6}!C{s6r}", f"={S6}!D{s6r}",
        f"={S6}!E{s6r}", f"={S6}!E{s6r}-{S6}!G{s6r}", f"={S6}!G{s6r}/E{rw}",
        f"=(F{rw}-{S6}!I{s6r})/F{rw}", f"={S6}!J{s6r}/F{rw}",
        f"=(I{rw}-({S6}!P{s6r}/{S6}!O{s6r}))*100",
        f"={S6}!L{s6r}",
        f"=F{rw}-{S6}!I{s6r}-{S6}!J{s6r}-{S6}!K{s6r}-K{rw}",
        f"=L{rw}/F{rw}",
        cmd_f
    ])
put_table(ws4_ch, r4_t2 + 1, cc_headers, cc_rows,
          fmts={5: "#,##0.00", 6: "#,##0.00", 7: "0.00%", 8: "0.00%", 9: "0.00%",
                10: "+0.00;-0.00;0.00", 11: "#,##0.00", 12: "#,##0.00", 13: "0.00%"},
          widths=[26, 15, 22, 24, 14, 14, 15, 11, 11, 13, 14, 15, 11, 48])

# Sheet 5: 风险预警与SKU处置清单
ws5_rk = wb_del.create_sheet("风险预警与SKU处置清单", 4)
write_title(ws5_rk, "2026三维经营风险预警（CR-09）与32个国内SKU交叉核验清单", 14)
put_note(ws5_rk, 2, "表1为类目级三维风险预警与SKU问题计数（实时IF/COUNTIFS公式）；表2为32个SKU逐品库龄/退货识别与处置路线。")

rk_headers = ["类目ID", "类目名称", "判定角色", "库龄>180天占比", "库龄预警(CR-09)", "周转ITO(天)",
              "周转上限(天)", "周转预警(CR-09)", "综合退货率", "退货预警(CR-09)",
              "贡献净利率", "现金牛利润侵蚀预警", "高库龄SKU数", "高退货SKU数", "核心处置与治理路线"]
S3 = "'双池资源配置与重平衡测算'"
C_MAP = {c["cat_id"]: c for c in CAT_AGG}
rk_actions = {
    "CAT-01": f"整体健康现金牛；聚焦压降库存¥{abs(C_MAP['CAT-01']['stk_adj'])/10000:.1f}万至70天上限内，加速MB-300-CN清退及HT-01-CN教程降退",
    "CAT-02": f"流量基本盘稳健；维持45天快周转与{C_MAP['CAT-02']['ret_rate']*100:.1f}%低退货，削减公域溢价投放引导企微复购",
    "CAT-03": f"高毛利高增速明星；广告同比{C_MAP['CAT-03']['ad_vs_25_pct']*100:+.1f}%、备货{C_MAP['CAT-03']['stk_adj']/10000:+.1f}万倾斜，冲刺双11与年货节电器礼盒",
    "CAT-04": f"最高净利明星({C_MAP['CAT-04']['np_rate']*100:.1f}%)；广告同比{C_MAP['CAT-04']['ad_vs_25_pct']*100:+.1f}%、备货{C_MAP['CAT-04']['stk_adj']/10000:+.1f}万倾斜，深化私域60天复购与SH-S01/CD-S01体验",
    "CAT-05": f"重点重平衡对象：广告较2025削减{abs(C_MAP['CAT-05']['ad_vs_25_pct']*100):.1f}%，立即下架/限流天猫SW-01-CN与CM-WIN-CN并整改尺码、迁移私域",
    "CAT-06": f"防御承压(非清仓)；广告减投{abs(C_MAP['CAT-06']['ad_vs_25_pct']*100):.1f}%、库存压降¥{abs(C_MAP['CAT-06']['stk_adj'])/10000:.1f}万，重点清理TK-GIFT-CN与SW-60-CN积压",
    "CAT-07": f"蓝海培育品；广告{C_MAP['CAT-07']['ad_vs_25_pct']*100:+.1f}%、备货{C_MAP['CAT-07']['stk_adj']/10000:+.1f}万护航，二类器械TP-02与消毒柜UV-05绑定喂养连带",
    "CAT-08": f"清仓退出品：新增备货归零(-¥{C_MAP['CAT-08']['stock_cost']/10000:.1f}万全额压降)，4个SKU 3个月内捆绑/特卖清出",
}
rk_rows = []
for idx, c in enumerate(CAT_AGG):
    rw = 4 + idx
    rk_rows.append([
        f"={S2}!A{rw}", f"={S2}!B{rw}", f"={S2}!AC{rw}", f"={S2}!X{rw}",
        f'=IF(D{rw}>=0.20,"红灯预警(>=20%)",IF(D{rw}>=0.15,"黄灯预警(>=15%)","正常"))',
        f"={S2}!Y{rw}", f"={S3}!P{rw}",
        f'=IF(C{rw}="清仓退出品","清仓冻结(停补清出)",IF(F{rw}>G{rw},"周转超限预警","达标"))',
        f"={S2}!G{rw}",
        f'=IF(I{rw}>0.15,"退货红灯(>15%惩罚0.75)",IF(I{rw}>0.08,"退货黄灯(>8%惩罚0.90)","正常(<=8%)"))',
        f"={S2}!Q{rw}",
        f'=IF(AND(C{rw}="利润现金牛",K{rw}<0.12),"现金牛侵蚀重平衡预警","正常")',
        f'=COUNTIFS({S7}!$C$4:$C$35,A{rw},N$18:N$49,"是")',  # wait, let's point directly to Table 2 col in Sheet5!
        f'=COUNTIFS({S7}!$C$4:$C$35,A{rw},O$18:O$49,"是")',
        rk_actions[c["cat_id"]],
    ])
# Let's check exact row coordinates for Table 2 in Sheet5:
# Table 1 headers at row 3, data rows 4..11 (8 rows). So r5_end = 11.
# r5_t2 = r5_end + 2 = 13 (section title), Table 2 headers at row 14, data rows 15..46 (32 rows)!
# Fix rows reference to 15..46! Let's compute dynamically right after knowing r5_t2!
r5_t2 = 14
for idx in range(len(CAT_AGG)):
    rk_rows[idx][12] = f'=COUNTIFS($C${r5_t2+2}:$C${r5_t2+33},A{4+idx},$L${r5_t2+2}:$L${r5_t2+33},"是")'
    rk_rows[idx][13] = f'=COUNTIFS($C${r5_t2+2}:$C${r5_t2+33},A{4+idx},$M${r5_t2+2}:$M${r5_t2+33},"是")'
rk_rows.append([
    "TOTAL", "全盘汇总", "—", f"={S2}!X12", "1红灯(CAT-08)+2黄灯(05/06)", f"={S2}!Y12", "—",
    f'=COUNTIF(H4:H11,"周转超限预警")&"超限+1冻结"', f"={S2}!G12",
    f'=COUNTIF(J4:J11,"*红灯*")&"红灯+" & COUNTIF(J4:J11,"*黄灯*")&"黄灯"',
    f"={S2}!Q12", f'=COUNTIF(L4:L11,"现金牛侵蚀*")&"项侵蚀(CAT-05)"',
    "=SUM(M4:M11)", "=SUM(N4:N11)", "高库龄与高退货SKU定位见表2"
])
r5_end = put_table(ws5_rk, 3, rk_headers, rk_rows,
                   fmts={4: "0.0%", 6: "0.0", 7: "0", 9: "0.00%", 11: "0.00%", 13: "0", 14: "0"},
                   widths=[8, 22, 12, 13, 18, 11, 11, 18, 10, 22, 10, 22, 11, 11, 48],
                   bold_last=True)
assert r5_end == 13

ws5_rk.cell(row=r5_t2, column=1, value="表2：32个国内SKU结构交叉核验与问题SKU识别清单（同步附件03）").font = SECT_FONT
sku_del_headers = ["SKU编码", "SKU名称", "类目ID", "类目名称", "生命周期", "期末库存成本(元)", "库龄>180天成本(元)",
                   "库龄>180天占比", "近12月净销售额(元)", "毛利率", "SKU退货率", "高库龄SKU(>=20%)", "高退货SKU(>=18%)", "SKU级处置策略"]
sku_del_rows = []
for idx, s in enumerate(SKU_ROWS):
    s7r = 4 + idx
    rw = r5_t2 + 2 + idx  # 15..46
    act_f = (
        f'=IF(C{rw}="CAT-08","清仓冻结：停采并3个月捆绑折价清出",'
        f'IF(AND(L{rw}="是",M{rw}="是"),"双高紧急治理：暂停补货+整改尺码详描，私域清积压",'
        f'IF(L{rw}="是","高库龄去化：减采+门店/私域礼盒捆绑去库存",'
        f'IF(M{rw}="是","高退货治理：补全佩戴/使用教程并控公域投流","正常主力：按角色配额稳健补货"))))'
    )
    sku_del_rows.append([
        f"={S7}!A{s7r}", f"={S7}!B{s7r}", f"={S7}!C{s7r}", f"={S7}!D{s7r}", f"={S7}!E{s7r}",
        f"={S7}!I{s7r}", f"={S7}!K{s7r}", f"=G{rw}/F{rw}",
        f"={S7}!N{s7r}", f"=({S7}!N{s7r}-{S7}!O{s7r})/{S7}!N{s7r}", f"={S7}!M{s7r}/{S7}!L{s7r}",
        f'=IF(H{rw}>=0.20,"是","否")', f'=IF(K{rw}>=0.18,"是","否")', act_f
    ])
put_table(ws5_rk, r5_t2 + 1, sku_del_headers, sku_del_rows,
          fmts={6: "#,##0.00", 7: "#,##0.00", 8: "0.0%", 9: "#,##0.00", 10: "0.0%", 11: "0.0%"},
          widths=[13, 28, 8, 22, 10, 15, 16, 13, 15, 9, 10, 15, 15, 44])

# Sheet 1: 执行摘要与角色分布（置首位）
ws1_sum = wb_del.active
ws1_sum.title = "执行摘要与角色分布"
write_title(ws1_sum, f"棉朵BloomBaby 2026国内全渠道品类角色定位与资源配置执行摘要（基准{ASOF} · CNY）", 10)
put_note(ws1_sum, 2, "本工作簿全部汇总指标、角色分布、双池预算及风险计数均通过Excel真实公式自下而上动态链接Sheet2~Sheet7。")

S4 = "'渠道重平衡与流量成本分析'"
S5 = "'风险预警与SKU处置清单'"
tm_ret = CH_AGG["天猫官方旗舰店"]["ret_rate"] * 100
wx_ret = CH_AGG["微信小程序私域"]["ret_rate"] * 100
st_ret = CH_AGG["直营旗舰店(SH-S01/CD-S01)"]["ret_rate"] * 100
tm_np = CH_AGG["天猫官方旗舰店"]["np_rate"] * 100
wx_np = CH_AGG["微信小程序私域"]["np_rate"] * 100
prev_adr = (TOTAL_PREV_AD / TOTAL_PREV_NET) * 100
cur_adr = (TOTAL_AD25 / TOTAL_NET_SALES) * 100
aged_tot_pct = (TOTAL_AGED_COST / TOTAL_STOCK_COST) * 100
n_hi_aged = sum(1 for s in SKU_ROWS if s["is_high_aged"])
n_hi_ret = sum(1 for s in SKU_ROWS if s["is_high_ret"])
kpi_rows = [
    ["近12月全渠道含税GMV", f"={S2}!C12", "#,##0.00", "4大国内渠道8大母婴类目滚动12个月含税成交额（元）"],
    ["近12月全渠道净销售额", f"={S2}!E12", "#,##0.00", "含税GMV扣除退货金额（分母=8类目净销售额总计）"],
    ["全盘综合退货率", f"={S2}!G12", "0.00%", f"退货金额/含税GMV（天猫最高达{tm_ret:.2f}%，私域{wx_ret:.2f}%，门店{st_ret:.2f}%）"],
    ["全盘综合毛利率", f"={S2}!J12", "0.00%", "(净销售额-商品成本)/净销售额"],
    ["2025全盘站内广告费", f"={S2}!K12", "#,##0.00", f"站内广告费率由上期{prev_adr:.2f}%跃升至{cur_adr:.2f}%（+{cur_adr-prev_adr:.2f}pp通胀）"],
    ["2025全盘贡献净利润", f"={S2}!P12", "#,##0.00", "毛利额扣除广告费、佣金履约及退货损耗后的真实贡献利润"],
    ["2025全盘贡献净利率", f"={S2}!Q12", "0.00%", f"贡献净利润/净销售额（天猫{tm_np:.2f}% vs 微信小程序私域{wx_np:.2f}%）"],
    ["2026站内广告重平衡总盘", f"={S3}!J12", "#,##0.00", "CR-10核定总预算池（1,800万元封顶，vs惯性转移聚焦明星/培育/健康现金牛）"],
    ["2026年度备货资金总盘", f"={S3}!S12", "#,##0.00", f"CR-11核定备货池（1,000万元封顶，较现状库存{TOTAL_STOCK_COST/10000:,.2f}万元净压降）"],
    ["期末现状总库存成本", f"={S2}!V12", "#,##0.00", f"32个国内SKU当前在库成本合计，其中>180天高库龄占比{aged_tot_pct:.2f}%"],
    ["高库龄SKU / 高退货SKU数", f"={S5}!M12&\"个高库龄 / \"&{S5}!N12&\"个高退货\"", "@", f"跨类目定位{n_hi_aged}个高库龄SKU(>=20%)与{n_hi_ret}个高退货元凶SKU(>=18%)"],
]
r1_end = put_table(ws1_sum, 3, ["核心经营与战略指标", "指标数值(公式)", "口径与业务解读"],
                   [[k[0], k[1], k[3]] for k in kpi_rows],
                   widths=[26, 22, 72])
for idx, k in enumerate(kpi_rows):
    ws1_sum.cell(row=4 + idx, column=2).number_format = k[2]

r1_t2 = r1_end + 2
ws1_sum.cell(row=r1_t2, column=1, value="表2：6大品类角色分布统计与2026双池资源配置汇总（全公式SUMIF/COUNTIF自动汇总）").font = SECT_FONT
role_headers = ["品类角色", "类目数", "占总净销比", "净销售额(元)", "2025广告费(元)", "2026重平衡广告预算(元)",
                "vs 2025广告增减(元)", "vs 惯性基线转移(元)", "2026核定备货额度(元)", "期末现状库存(元)", "备货调整空间(元)"]
role_rows = []
for idx, ro in enumerate(ROLE_ORDER):
    rw = r1_t2 + 2 + idx
    role_rows.append([
        ro,
        f"=COUNTIF({S2}!$AC$4:$AC$11,A{rw})",
        f"=D{rw}/$D${r1_t2+8}",
        f"=SUMIF({S2}!$AC$4:$AC$11,A{rw},{S2}!$E$4:$E$11)",
        f"=SUMIF({S3}!$C$4:$C$11,A{rw},{S3}!$F$4:$F$11)",
        f"=SUMIF({S3}!$C$4:$C$11,A{rw},{S3}!$J$4:$J$11)",
        f"=F{rw}-E{rw}",
        f"=SUMIF({S3}!$C$4:$C$11,A{rw},{S3}!$O$4:$O$11)",
        f"=SUMIF({S3}!$C$4:$C$11,A{rw},{S3}!$S$4:$S$11)",
        f"=SUMIF({S3}!$C$4:$C$11,A{rw},{S3}!$T$4:$T$11)",
        f"=I{rw}-J{rw}",
    ])
tot_r = r1_t2 + 8
role_rows.append([
    "全盘合计", f"=SUM(B{r1_t2+2}:B{tot_r-1})", f"=SUM(C{r1_t2+2}:C{tot_r-1})",
    f"=SUM(D{r1_t2+2}:D{tot_r-1})", f"=SUM(E{r1_t2+2}:E{tot_r-1})", f"=SUM(F{r1_t2+2}:F{tot_r-1})",
    f"=F{tot_r}-E{tot_r}", f"=SUM(H{r1_t2+2}:H{tot_r-1})", f"=SUM(I{r1_t2+2}:I{tot_r-1})",
    f"=SUM(J{r1_t2+2}:J{tot_r-1})", f"=I{tot_r}-J{tot_r}"
])
put_table(ws1_sum, r1_t2 + 1, role_headers, role_rows,
          fmts={2: "0", 3: "0.0%", 4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00",
                7: "+#,##0.00;-#,##0.00;0.00", 8: "+#,##0.00;-#,##0.00;0.00",
                9: "#,##0.00", 10: "#,##0.00", 11: "+#,##0.00;-#,##0.00;0.00"},
          widths=[26, 22, 18, 15, 15, 18, 16, 16, 17, 15, 16],
          bold_last=True)

# 重新排列 Sheet 顺序为逻辑阅读序
desired_order = [
    "执行摘要与角色分布",
    "品类经营聚合与角色判定",
    "双池资源配置与重平衡测算",
    "渠道重平衡与流量成本分析",
    "风险预警与SKU处置清单",
    "渠道经营底稿_同步附件01_02",
    "SKU库存底稿_同步附件03",
]
wb_del._sheets = [wb_del[name] for name in desired_order]
del_path = os.path.join(DEL, "2026国内全渠道品类角色定位与资源配置表.xlsx")
wb_del.save(del_path)


# ============ 9. 独立回读验证（附件原始数值 + 交付物真实公式全检） ============
def verify_from_disk():
    w1 = openpyxl.load_workbook(os.path.join(ATT, "附件01_国内全渠道分品类经营流水.xlsx"), data_only=True)
    w2 = openpyxl.load_workbook(os.path.join(ATT, "附件02_国内母婴行业市场与竞争对标表.xlsx"), data_only=True)
    w3 = openpyxl.load_workbook(os.path.join(ATT, "附件03_国内SKU货盘库存与库龄明细.xlsx"), data_only=True)
    w4 = openpyxl.load_workbook(os.path.join(ATT, "附件04_2026国内年度预算池与约束参数.xlsx"), data_only=True)
    w5 = openpyxl.load_workbook(os.path.join(ATT, "附件05_2026品类角色定位规则与验收标准.xlsx"), data_only=True)
    wd = openpyxl.load_workbook(del_path, data_only=False)

    assert len(list(w1["渠道品类经营明细"].iter_rows(min_row=2, values_only=True))) == 32
    assert len(list(w1["基期同比对比明细"].iter_rows(min_row=2, values_only=True))) == 32
    assert len(list(w2["行业市场规模与竞争格局"].iter_rows(min_row=2, values_only=True))) == 8
    assert len(list(w3["国内SKU货盘明细"].iter_rows(min_row=2, values_only=True))) == 32
    assert len(list(w4["分角色配置权重与周转上限"].iter_rows(min_row=2, values_only=True))) == 6
    assert len(list(w5["角色判定与资源规则CR01-12"].iter_rows(min_row=2, values_only=True))) == 12

    # 交叉验证附件01与附件03落盘数据0误差
    att1_gmv = defaultdict(float)
    att1_ret = defaultdict(float)
    att1_cogs = defaultdict(float)
    for row in w1["渠道品类经营明细"].iter_rows(min_row=2, values_only=True):
        att1_gmv[row[1]] += row[4]
        att1_ret[row[1]] += row[6]
        att1_cogs[row[1]] += row[8]
    att3_gmv = defaultdict(float)
    att3_ret = defaultdict(float)
    att3_cogs = defaultdict(float)
    for row in w3["国内SKU货盘明细"].iter_rows(min_row=2, values_only=True):
        att3_gmv[row[2]] += row[11]
        att3_ret[row[2]] += row[12]
        att3_cogs[row[2]] += row[14]
    for cid in MKT_MAP:
        assert d2(att1_gmv[cid]) == d2(att3_gmv[cid]), f"{cid} disk GMV mismatch"
        assert d2(att1_ret[cid]) == d2(att3_ret[cid]), f"{cid} disk RET mismatch"
        assert d2(att1_cogs[cid]) == d2(att3_cogs[cid]), f"{cid} disk COGS mismatch"

    # 验证交付物各分析表均含大量真实 Excel 公式且无外部断链
    formula_cnt = 0
    for sname in wd.sheetnames:
        ws = wd[sname]
        for row in ws.iter_rows(values_only=True):
            for val in row:
                if isinstance(val, str) and val.startswith("="):
                    assert ".xlsx]" not in val, f"External link detected in {sname}: {val}"
                    assert "#REF!" not in val and "#NAME?" not in val, f"Error token in {sname}: {val}"
                    formula_cnt += 1
    assert formula_cnt >= 450, f"Too few formulas: {formula_cnt}"

    # 验证所有 xlsx 体积 >= 3000B
    for p in [os.path.join(ATT, fn) for fn in os.listdir(ATT)] + [del_path]:
        sz = os.path.getsize(p)
        assert sz >= 3000, f"File too small ({sz}B): {p}"
    return formula_cnt


FORMULA_COUNT = verify_from_disk()


# ============ 10. 输出 stats.json ============
stats = {
    "scenario": {
        "brand": "棉朵BloomBaby",
        "asof": ASOF,
        "period_cur": PERIOD_CUR,
        "period_prev": PERIOD_PREV,
        "currency": "CNY",
        "channels": CHANNELS,
        "categories_count": len(CAT_AGG),
        "ch_cat_rows": len(CH_CAT_ROWS),
        "sku_count": len(SKU_ROWS),
        "ad_pool_cny": float(AD_POOL_CNY),
        "stock_pool_cny": float(STK_POOL_CNY),
        "deliverable_formulas": FORMULA_COUNT,
    },
    "totals": {
        "gmv": TOTAL_GMV,
        "ret": TOTAL_RET,
        "ret_rate": round(TOTAL_RET / TOTAL_GMV * 100, 2),
        "net_sales": TOTAL_NET_SALES,
        "prev_net_sales": TOTAL_PREV_NET,
        "yoy_net_pct": round((TOTAL_NET_SALES - TOTAL_PREV_NET) / TOTAL_PREV_NET * 100, 2),
        "cogs": TOTAL_COGS,
        "gp": TOTAL_GP,
        "gm_rate_pct": round(TOTAL_GP / TOTAL_NET_SALES * 100, 2),
        "ad25": TOTAL_AD25,
        "ad_rate25_pct": round(TOTAL_AD25 / TOTAL_NET_SALES * 100, 2),
        "prev_ad": TOTAL_PREV_AD,
        "prev_ad_rate_pct": round(TOTAL_PREV_AD / TOTAL_PREV_NET * 100, 2),
        "ad_pp_diff": round((TOTAL_AD25 / TOTAL_NET_SALES - TOTAL_PREV_AD / TOTAL_PREV_NET) * 100, 2),
        "comm_fulfill": TOTAL_COMM,
        "ret_loss": TOTAL_LOSS,
        "ret_loss_rate_pct": round(TOTAL_LOSS / TOTAL_GMV * 100, 2),
        "np_amt": TOTAL_NP,
        "np_rate_pct": round(TOTAL_NP / TOTAL_NET_SALES * 100, 2),
        "stock_cost": TOTAL_STOCK_COST,
        "aged_cost": TOTAL_AGED_COST,
        "aged_ratio_pct": round(TOTAL_AGED_COST / TOTAL_STOCK_COST * 100, 2),
        "ito_days": round(TOTAL_STOCK_COST / TOTAL_COGS * 365.0, 1),
        "ad26_sum": AD26_SUM,
        "ad_inert_sum": AD_INERT_SUM,
        "ad_sens_c_sum": AD_SENSC_SUM,
        "stk26_sum": STK26_SUM,
        "stk_adj_net": f2(STK26_SUM - TOTAL_STOCK_COST),
    },
    "categories": [
        {
            "cat_id": c["cat_id"], "cat_name": c["cat_name"], "role": c["role"], "rule_id": c["rule_id"],
            "gmv": c["gmv"], "ret": c["ret"], "ret_rate_pct": round(c["ret_rate"] * 100, 2),
            "net": c["net"], "net_share_pct": round(c["net_share"] * 100, 1),
            "cogs": c["cogs"], "gp": c["gp"], "gm_rate_pct": round(c["gm_rate"] * 100, 2),
            "ad25": c["ad25"], "ad_rate25_pct": round(c["ad_rate25"] * 100, 2),
            "prev_ad_rate_pct": round(c["prev_ad_rate"] * 100, 2), "ad_pp_diff": round(c["ad_pp_diff"], 2),
            "comm": c["comm"], "ret_loss": c["ret_loss"], "loss_rate_pct": round(c["loss_rate"] * 100, 2),
            "np_amt": c["np_amt"], "np_rate_pct": round(c["np_rate"] * 100, 2),
            "prev_net": c["prev_net"], "yoy_net_pct": round(c["yoy_net"] * 100, 2),
            "stock_cost": c["stock_cost"], "aged_cost": c["aged_cost"],
            "aged_ratio_pct": round(c["aged_ratio"] * 100, 1), "ito_days": round(c["ito_days"], 1),
            "tam_wan": c["tam_wan"], "ind_yoy_pct": round(c["ind_yoy"] * 100, 1),
            "mkt_share_pct": round(c["mkt_share"] * 100, 2),
            "ad_w": c["ad_w"], "ret_pen": c["ret_pen"], "ad26": c["ad26"],
            "ad_vs_25": c["ad_vs_25"], "ad_vs_25_pct": round(c["ad_vs_25_pct"] * 100, 1),
            "ad_rate26_pct": round(c["ad_rate26"] * 100, 2),
            "ad_base_inert": c["ad_base_inert"], "ad_rebal_shift": c["ad_rebal_shift"],
            "ad26_sens_c": c["ad26_sens_c"],
            "ito_cap": c["ito_cap"], "stk_coeff": c["stk_coeff"], "stk26": c["stk26"], "stk_adj": c["stk_adj"],
            "aged_warn": c["aged_warn"], "ito_warn": c["ito_warn"], "ret_warn": c["ret_warn"],
            "cow_erosion": c["cow_erosion"], "high_aged_cnt": c["high_aged_cnt"], "high_ret_cnt": c["high_ret_cnt"],
        }
        for c in CAT_AGG
    ],
    "roles": {
        ro: {
            "count": v["count"], "cats": v["cats"], "cat_names": v["cat_names"],
            "gmv": v["gmv"], "net": v["net"], "net_share_pct": round(v["net_share"] * 100, 1),
            "ad25": v["ad25"], "ad26": v["ad26"], "ad_vs_25": v["ad_vs_25"],
            "ad_inert": v["ad_inert"], "ad_shift": v["ad_shift"],
            "stk_cur": v["stk_cur"], "stk26": v["stk26"], "stk_adj": v["stk_adj"],
        }
        for ro, v in ROLE_AGG.items()
    },
    "channels": {
        ch: {
            "gmv": v["gmv"], "ret": v["ret"], "net": v["net"], "net_share_pct": round(v["net_share"] * 100, 1),
            "ret_rate_pct": round(v["ret_rate"] * 100, 2), "gm_rate_pct": round(v["gm_rate"] * 100, 2),
            "ad25": v["ad25"], "ad_rate_pct": round(v["ad_rate"] * 100, 2),
            "prev_ad_rate_pct": round(v["prev_ad_rate"] * 100, 2), "ad_pp_diff": round(v["ad_pp_diff"], 2),
            "ret_loss": v["ret_loss"], "loss_rate_pct": round(v["loss_rate"] * 100, 2),
            "np_amt": v["np_amt"], "np_rate_pct": round(v["np_rate"] * 100, 2),
            "yoy_net_pct": round(v["yoy_net"] * 100, 2),
        }
        for ch, v in CH_AGG.items()
    },
    "risks": {
        "high_aged_skus": [
            {"sku_id": s["sku_id"], "sku_name": s["sku_name"], "cat_id": s["cat_id"],
             "aged_pct": round(s["aged_pct"] * 100, 1), "stock_cost": s["stock_cost"], "aged_cost": s["aged_cost"]}
            for s in SKU_ROWS if s["is_high_aged"]
        ],
        "high_ret_skus": [
            {"sku_id": s["sku_id"], "sku_name": s["sku_name"], "cat_id": s["cat_id"],
             "ret_rate_pct": round(s["ret_rate"] * 100, 1), "yr_gmv": s["yr_gmv"], "yr_ret": s["yr_ret"]}
            for s in SKU_ROWS if s["is_high_ret"]
        ],
        "cow_erosion_cats": [c["cat_id"] for c in CAT_AGG if c["cow_erosion"]],
        "ito_over_cats": [c["cat_id"] for c in CAT_AGG if c["ito_warn"] == "周转超限预警"],
        "aged_warn_cats": [c["cat_id"] for c in CAT_AGG if c["aged_warn"] != "正常"],
        "ret_red_cats": [c["cat_id"] for c in CAT_AGG if c["ret_warn"] == "退货红灯(>15%)"],
        "ret_yellow_cats": [c["cat_id"] for c in CAT_AGG if c["ret_warn"] == "退货黄灯(>8%)"],
        "cat05_tmall_np_pct": round(next(r["np_rate"] for r in CH_CAT_ROWS if r["cat_id"] == "CAT-05" and r["channel"] == "天猫官方旗舰店") * 100, 2),
        "cat05_wx_np_pct": round(next(r["np_rate"] for r in CH_CAT_ROWS if r["cat_id"] == "CAT-05" and r["channel"] == "微信小程序私域") * 100, 2),
        "cat08_tmall_np_pct": round(next(r["np_rate"] for r in CH_CAT_ROWS if r["cat_id"] == "CAT-08" and r["channel"] == "天猫官方旗舰店") * 100, 2),
    },
}

stats_path = os.path.join(TMP, "stats.json")
with open(stats_path, "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("Generated attachments:", sorted(os.listdir(ATT)))
print("Generated deliverables:", sorted(os.listdir(DEL)))
print(f"Formulas verified in deliverable: {FORMULA_COUNT}")
print(f"Totals: GMV=¥{TOTAL_GMV:,.2f}, Net=¥{TOTAL_NET_SALES:,.2f} (YoY {stats['totals']['yoy_net_pct']:+.2f}%), Ret={stats['totals']['ret_rate']:.2f}%, GM={stats['totals']['gm_rate_pct']:.2f}%, Ad25=¥{TOTAL_AD25:,.2f} ({stats['totals']['ad_rate25_pct']:.2f}%, {stats['totals']['ad_pp_diff']:+.2f}pp), NP=¥{TOTAL_NP:,.2f} ({stats['totals']['np_rate_pct']:.2f}%)")
print(f"Pools: Ad26=¥{AD26_SUM:,.2f}, AdInert=¥{AD_INERT_SUM:,.2f}, AdSensC=¥{AD_SENSC_SUM:,.2f}, Stk26=¥{STK26_SUM:,.2f} (CurStk=¥{TOTAL_STOCK_COST:,.2f})")
for c in CAT_AGG:
    print(f"  {c['cat_id']} {c['cat_name']:12s} | {c['role']:5s}({c['rule_id']}) | Net={c['net']/10000:7.2f}w({c['net_share']*100:4.1f}%) | Ret={c['ret_rate']*100:5.2f}% | GM={c['gm_rate']*100:5.2f}% | AdR={c['ad_rate25']*100:5.2f}%({c['ad_pp_diff']:+.2f}pp) | NP={c['np_rate']*100:6.2f}% | YoY={c['yoy_net']*100:+6.2f}% | ITO={c['ito_days']:5.1f}d Aged={c['aged_ratio']*100:4.1f}% | Ad26={c['ad26']/10000:6.2f}w(sh={c['ad_rebal_shift']/10000:+6.2f}w) | Stk26={c['stk26']/10000:6.2f}w(adj={c['stk_adj']/10000:+6.2f}w)")
