#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037446717165348 品类战略规划工作流 > 识别品类增长机会（P1，meta_hit=true）
场景：2026 棉朵BloomBaby 拉美（Mercado Libre MX + 巴西筹备）与欧洲（Amazon DE/UK + Shopify EU + TikTok Shop UK）
      跨境 10 个新兴母婴细分品类增长机会双维评估与三池资源排序。
口径：USD 主核算，附统一汇率锚 USD/CNY=7.10、EUR/CNY=7.80、MXN/CNY=0.41；
      自 30 条 SKU 跨境明细自下而上聚合品类基线，突出 NOM/CE 认证周期折价门禁与进口关税对落地净毛利的硬约束。
与同 s3 姊妹题 T6（7709037488170405668 国内直营门店 SH-S01/CD-S01 + 私域 O2O，纯 CNY 口径）彻底区隔。
产出：attachments/ 5份xlsx + deliverables/ 1份7-Sheet公式工作簿 + tmp/stats.json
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
from xlsx_common import HDR_FONT, autowidth, style_header, wrap_all, write_title

TID = "7709037446717165348"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF = "2025-11-01"
FX_USD_CNY = Decimal("7.10")
FX_EUR_CNY = Decimal("7.80")
FX_MXN_CNY = Decimal("0.41")

THIN_SIDE = Side(border_style="thin", color="D0D7DE")
BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
SUB_FILL = PatternFill("solid", fgColor="EEF3FB")
SUM_FILL = PatternFill("solid", fgColor="FFF2CC")
WARN_FILL = PatternFill("solid", fgColor="FCE4D6")


def d0(val):
    return Decimal(str(val)).quantize(Decimal("1"), rounding=ROUND_HALF_UP)


def d1(val):
    return Decimal(str(val)).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)


def d2(val):
    return Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def d4(val):
    return Decimal(str(val)).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


def f1(val):
    return float(d1(val))


def f2(val):
    return float(d2(val))


def usd_to_cny(usd_val):
    return float((Decimal(str(usd_val)) * FX_USD_CNY).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def local_to_usd(local_amt, currency):
    rate = FX_EUR_CNY if currency == "EUR" else FX_MXN_CNY
    return float((Decimal(str(local_amt)) * rate / FX_USD_CNY).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def style_table(ws, start_row, end_row, ncol, num_cols=None, pct_cols=None, int_cols=None, one_dec_cols=None):
    num_cols = num_cols or set()
    pct_cols = pct_cols or set()
    int_cols = int_cols or set()
    one_dec_cols = one_dec_cols or set()
    for r in range(start_row, end_row + 1):
        for c in range(1, ncol + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = BORDER
            if cell.alignment is None or cell.alignment.wrap_text is not True:
                cell.alignment = Alignment(wrap_text=True, vertical="center")
            if c in num_cols and (isinstance(cell.value, (int, float)) or (isinstance(cell.value, str) and cell.value.startswith("="))):
                cell.number_format = "#,##0.00"
            elif c in pct_cols and (isinstance(cell.value, (int, float)) or (isinstance(cell.value, str) and cell.value.startswith("="))):
                cell.number_format = "0.00%"
            elif c in int_cols and (isinstance(cell.value, (int, float)) or (isinstance(cell.value, str) and cell.value.startswith("="))):
                cell.number_format = "#,##0"
            elif c in one_dec_cols and (isinstance(cell.value, (int, float)) or (isinstance(cell.value, str) and cell.value.startswith("="))):
                cell.number_format = "0.0"


# ============ 1. 区域与渠道基准参数（附件01 Sheet1） ============
CHANNELS_MASTER = [
    ("EU-CH1", "EU", "Amazon DE", "EUR", "FBA欧洲Pan-EU", "19.0% VAT", "德语高客单耐用品与敏肌洗护核心放量阵地"),
    ("EU-CH2", "EU", "Amazon UK", "EUR(含GBP折算)", "FBA英国仓", "20.0% VAT", "脱欧后需独立UKCA/CE互认与英代贴标"),
    ("EU-CH3", "EU", "Shopify 独立站(EU)", "EUR", "欧洲海外仓直发", "OSS一站式申报", "适合品牌溢价与睡袋/洗护订阅组合装"),
    ("EU-CH4", "EU", "TikTok Shop UK", "EUR(含GBP折算)", "UK本土仓/跨境小包", "20.0% VAT", "适合高视觉种草轻小件，不适配大型安全座椅"),
    ("LA-CH1", "LATAM", "Mercado Libre MX-Full", "MXN", "ML墨西哥Full仓", "16.0% IVA", "墨西哥流量主仓，需事先完成NOM贴标与RFC绑定"),
    ("LA-CH2", "LATAM", "Mercado Libre MX-自发货", "MXN", "跨境直邮小包", "16.0% IVA", "清关与时效波动大，大件/高税率SKU毛利易被侵蚀"),
    ("LA-CH3", "LATAM", "Amazon MX", "MXN", "FBA墨西哥仓", "16.0% IVA", "中产客群集中，适合PPSU奶瓶与健康护理电器"),
    ("LA-CH4", "LATAM", "巴西筹备站(Mercado Libre BR)", "MXN(筹备以MX折算)", "巴西2026H2保税/本地仓筹备", "高进口关税+ICMS", "需额外完成INMETRO/ANVISA准入，禁止无证提前压货"),
]

# ============ 2. 法规认证与进口关税台账（附件03 Sheet1） ============
CERTS_MASTER = [
    ("CERT-EU-01", "EU", "CE EN1888 婴童推车安全认证", 4, 22000.0, "红线强制", "物理制动与折叠机构测试，棉朵BB系列已取证"),
    ("CERT-EU-02", "EU", "ECE R129 (i-Size) 儿童安全座椅认证", 7, 48000.0, "红线强制", "欧盟最新版侧面碰撞法规，实验室排期长且需实车台架测试"),
    ("CERT-EU-03", "EU", "OEKO-TEX Standard 100 + EU纺织品标签", 3, 18000.0, "准入前置", "婴幼儿A类有机竹棉重金属/染料年度复检与多语洗标"),
    ("CERT-EU-04", "EU", "EU CPNP 化妆品通报与敏肌斑贴测试", 4, 26000.0, "红线强制", "欧盟责任人(RP)备案及48小时皮肤安全毒理评估"),
    ("CERT-EU-05", "EU", "CE EN71-1/2/3 玩具机械与化学迁移认证", 3, 24000.0, "红线强制", "木质积木涂层重金属迁移与小零件防吞咽测试"),
    ("CERT-LA-01", "LATAM", "NOM-050 西语标签 + 食品接触级检测", 3, 16000.0, "标签/准入", "奶瓶/水壶已持证；床围配件需补充物理强度抽检与西语贴标"),
    ("CERT-LA-02", "LATAM", "NOM-001/003 电器安规 + 巴西 INMETRO 预审", 8, 52000.0, "红线强制", "吸奶器与辅食机带电加热组件需墨西哥实验室实测+巴西能效预审"),
    ("CERT-LA-03", "LATAM", "NOM-116 / COFEPRIS 个人卫生用品备案", 2, 22000.0, "准入前置", "拉拉裤/湿巾卫生指标快检，主要障碍为22%保护性进口关税"),
    ("CERT-LA-04", "LATAM", "COFEPRIS II类医疗器械 + 巴西 ANVISA 准入", 11, 56000.0, "特批红线", "红外额温枪属二类医疗器械，墨巴双证审核周期极长"),
]

# ============ 3. 10个新兴跨境母婴细分品类原始参数（附件01/02/03 源数据） ============
# (cat_id, region, name, channels_str, sam_m, cagr, cr5, med_local, cur, band_low, band_high,
#  fit_ch, cur_ch, sell_months, cert_code, cert_req_desc, rem_cert_months, cert_quote_usd,
#  tariff_rate, sc_rating, cur_hc, br_status, br_roadmap, tariff_note)
CATEGORIES_DEF = [
    ("CAT-01", "EU", "便携折叠登机婴儿车", "Amazon DE/UK, Shopify EU, TikTok Shop UK",
     420.0, 0.215, 0.320, 175.0, "EUR", 145.0, 220.0,
     4, 3, 11, "CERT-EU-01", "CE EN1888 婴童推车安全认证", 0, 0.0,
     0.047, "A", 2, "不适用（纯欧洲线）", "聚焦DE/UK全渠道放量与TT UK短视频直播切入",
     "EU儿童推车MFN关税仅4.7%，税负极轻"),
    ("CAT-02", "EU", "i-Size R129旋转提篮座椅", "Amazon DE/UK, Shopify EU",
     520.0, 0.135, 0.440, 115.0, "EUR", 95.0, 165.0,
     3, 2, 12, "CERT-EU-02", "ECE R129 (i-Size) 侧碰升级认证", 7, 48000.0,
     0.027, "B", 1, "不适用（纯欧洲线）", "先评估降本改款，待ECE R129落地后再定扩量",
     "EU安全座椅关税2.7%，但ASP $264.31为市场中位价$126.34的2.09倍，价格带严重高估"),
    ("CAT-03", "EU", "有机竹棉防踢分腿睡袋", "Amazon DE/UK, Shopify EU, TikTok Shop UK",
     310.0, 0.172, 0.290, 36.0, "EUR", 28.0, 48.0,
     4, 3, 10, "CERT-EU-03", "OEKO-TEX Standard 100 + EU多语洗标", 3, 18000.0,
     0.120, "A-", 1, "不适用（纯欧洲线）", "3个月内完成OEKO-TEX复检与欧盟多语洗标切换",
     "EU婴童纺织品标准关税12.0%，但高毛利与低CR5蓝海足以消化税负"),
    ("CAT-04", "EU", "无硅油益生菌婴童洗护礼盒", "Amazon DE/UK, Shopify EU",
     280.0, 0.065, 0.600, 24.0, "EUR", 18.0, 32.0,
     3, 3, 12, "CERT-EU-04", "EU CPNP 化妆品通报与敏肌斑贴测试", 4, 26000.0,
     0.065, "A-", 1, "不适用（纯欧洲线）", "稳健深耕Amazon订阅复购与Shopify礼盒客单",
     "EU洗护关税6.5%，落地净毛利率48.89%全盘最高，属优势现金牛"),
    ("CAT-05", "EU", "木质蒙特梭利感统早教玩具", "Amazon DE/UK, Shopify EU, TikTok Shop UK",
     350.0, 0.158, 0.280, 34.0, "EUR", 26.0, 46.0,
     4, 2, 7, "CERT-EU-05", "CE EN71-1/2/3 机械与化学迁移认证", 3, 24000.0,
     0.047, "B", 1, "不适用（纯欧洲线）", "Q3前完成EN71认证并对标Q4礼赠季控周转",
     "EU木制玩具关税4.7%，主要约束为7个月强季节性及63.8天偏慢周转"),
    ("CAT-06", "LATAM", "防胀气PPSU恒温奶瓶套装", "ML MX-Full/自发货, Amazon MX, 巴西筹备站",
     240.0, 0.192, 0.330, 480.0, "MXN", 380.0, 620.0,
     4, 3, 12, "CERT-LA-01", "NOM-050 西语标签 + 食品接触级检测", 0, 0.0,
     0.100, "A", 2, "MEX已持证；BR葡语标签预审中", "2026 H1墨西哥ML Full主攻放量，H2率先卡位巴西站",
     "墨西哥喂养塑料件关税10.0%，高复购与A级供应链保持42.67%落地净毛利"),
    ("CAT-07", "LATAM", "无线吸奶与辅食蒸搅一体机", "ML MX-Full, Amazon MX, 巴西筹备站",
     195.0, 0.175, 0.310, 960.0, "MXN", 750.0, 1250.0,
     3, 2, 11, "CERT-LA-02", "NOM-001/003 电器安规 + 巴西 INMETRO 预审", 8, 52000.0,
     0.150, "B+", 1, "MEX认证中；BR INMETRO预审启动", "H1冻结大规模备货，集中攻克NOM-001/003，H2后发",
     "拉美小家电关税15.0%且ASP较中位价高33%，叠加8个月电器安规周期"),
    ("CAT-08", "LATAM", "超薄透气拉拉裤湿巾组合", "ML MX-Full/自发货, Amazon MX, 巴西筹备站",
     680.0, 0.185, 0.420, 310.0, "MXN", 240.0, 400.0,
     4, 3, 12, "CERT-LA-03", "NOM-116 / COFEPRIS 个人卫生用品备案", 2, 22000.0,
     0.220, "A-", 1, "MEX快检中；BR关税测算暂缓", "优先墨西哥本地分装/保税仓试点及FOB降本谈判以突破25%毛利红线",
     "墨西哥卫生纸品保护性高关税22.0%，叠加重泡履约将净毛利率压至21.99%（触发高关税门禁降档）"),
    ("CAT-09", "LATAM", "红外额温枪与电动吸鼻器", "ML MX-Full, Amazon MX, 巴西筹备站",
     160.0, 0.140, 0.380, 520.0, "MXN", 410.0, 680.0,
     3, 1, 12, "CERT-LA-04", "COFEPRIS II类医疗器械 + 巴西 ANVISA 准入", 11, 56000.0,
     0.120, "C+", 0, "MEX未启动；BR ANVISA长周期阻塞", "仅批25%合规预研费，暂缓新品采购，评估墨西哥本地OEM贴牌替代",
     "医疗器械关税12.0%，主要致命约束为11个月COFEPRIS+ANVISA双证审批"),
    ("CAT-10", "LATAM", "便携床围护栏与背带配件包", "ML MX-自发货, Amazon MX",
     135.0, 0.050, 0.640, 380.0, "MXN", 280.0, 480.0,
     2, 2, 9, "CERT-LA-01", "NOM-050 西语标签 + 物理强度抽检", 4, 16000.0,
     0.200, "C+", 1, "不进巴西（90天清库退出）", "零新增认证/营销/备货投入，90天内折扣清退墨西哥仓滞销库存",
     "纺织与五金混合关税高达20.0%，净毛利率仅17.07%且负增长-9.10%"),
]

# ============ 4. 30个 SKU 原始跨境经营明细（附件02 Sheet1 源数据） ============
# (sku_id, sku_name, cat_id, region, channel, price_usd, gmv_2024_usd, qty_2025,
#  cost_usd, fulfill_usd, inv_days, aging_90_pct, cert_status, note)
SKUS_DEF = [
    # CAT-01 (3 SKUs)
    ("BB-1000-EU", "轻便折叠登机婴儿车标准版", "CAT-01", "EU", "Amazon DE/UK", 189.0, 870000.0, 6200, 78.0, 24.0, 34, 0.032, "已持证", "EN1888持证主力款"),
    ("BB-1050-EU", "一键收车轻量航空婴儿车", "CAT-01", "EU", "Shopify EU/Amazon DE", 199.0, 795000.0, 5400, 82.0, 25.0, 36, 0.041, "已持证", "TT UK短视频引流爆款"),
    ("BB-1100-EU", "双向高景观轻便婴儿车", "CAT-01", "EU", "Amazon DE/Shopify EU", 215.0, 505000.0, 3100, 90.0, 27.0, 40, 0.068, "已持证", "德国仓跨仓调拨在途计入周转"),
    # CAT-02 (3 SKUs)
    ("CS-200-EU", "提篮式婴儿安全座椅", "CAT-02", "EU", "Amazon DE", 249.0, 480000.0, 2200, 122.0, 40.0, 71, 0.145, "认证中", "需补ECE R129侧碰新标"),
    ("CS-360-EU", "360度旋转ISOFIX安全座椅", "CAT-02", "EU", "Amazon DE/UK", 299.0, 495000.0, 1900, 148.0, 48.0, 76, 0.182, "认证中", "定价远超EU €115中位价带"),
    ("MB-300-EU", "新生儿车载安全提篮", "CAT-02", "EU", "Shopify EU", 235.0, 230000.0, 1100, 118.0, 38.0, 72, 0.130, "认证中", "大件FBA仓储与退换成本偏高"),
    # CAT-03 (3 SKUs)
    ("BS-4P-EU", "有机竹棉四季分腿睡袋", "CAT-03", "EU", "Amazon DE/Shopify EU", 39.9, 450000.0, 14500, 13.2, 7.2, 42, 0.048, "认证中", "OEKO-TEX年度复检中"),
    ("BS-SLP-EU", "恒温夹棉防踢睡袋", "CAT-03", "EU", "Amazon UK/TT UK", 44.9, 420000.0, 12000, 14.8, 7.8, 45, 0.055, "认证中", "秋冬客单高，受12%纺织关税约束"),
    ("MP-60-EU", "有机棉透气隔尿睡垫", "CAT-03", "EU", "Amazon DE/UK", 38.0, 165000.0, 5500, 12.6, 7.0, 46, 0.062, "认证中", "连带加购率高"),
    # CAT-04 (3 SKUs)
    ("BS-300-EU", "无硅油婴儿二合一洗发沐浴露", "CAT-04", "EU", "Amazon DE/UK", 24.9, 330000.0, 16000, 6.8, 4.4, 34, 0.025, "认证中", "CPNP主配方已完成预审"),
    ("CM-50-EU", "益生菌婴儿舒缓护臀膏", "CAT-04", "EU", "Shopify EU/Amazon DE", 22.9, 230000.0, 12000, 6.1, 4.1, 35, 0.029, "认证中", "复购周期45天"),
    ("BS-GIFT-EU", "新生儿敏肌洗护礼盒装", "CAT-04", "EU", "Shopify EU", 31.9, 252000.0, 9500, 8.9, 5.2, 37, 0.036, "认证中", "独立站高毛利订阅核心款"),
    # CAT-05 (3 SKUs)
    ("TK-100-EU", "榉木蒙特梭利几何早教积木", "CAT-05", "EU", "Amazon DE/TT UK", 26.9, 265000.0, 11000, 10.8, 5.9, 62, 0.115, "认证中", "Q4圣诞旺季出货占全年62%"),
    ("SW-60-EU", "感统触觉认知软木球套装", "CAT-05", "EU", "Amazon UK/TT UK", 24.9, 212000.0, 9500, 10.1, 5.6, 65, 0.128, "认证中", "低价引流款，r=0.74低于中位价带"),
    ("TK-MON-EU", "蒙氏木质忙碌屋认知盒", "CAT-05", "EU", "Shopify EU/Amazon DE", 31.9, 210000.0, 7500, 12.6, 6.7, 65, 0.120, "认证中", "需补齐EN71-3化学迁移新报告"),
    # CAT-06 (4 SKUs)
    ("BF-150-MX", "PPSU防胀气新生儿奶瓶150ml", "CAT-06", "LATAM", "Mercado Libre MX-Full", 24.9, 250000.0, 14000, 7.2, 4.6, 33, 0.022, "已持证", "NOM-050已持证，ML全站Top单品"),
    ("BF-250-MX", "PPSU宽口径防胀气奶瓶250ml", "CAT-06", "LATAM", "Mercado Libre MX-Full", 27.9, 272000.0, 13500, 8.1, 5.1, 35, 0.028, "已持证", "墨西哥Full仓稳定日销"),
    ("BF-SET-MX", "PPSU新生儿喂养4件礼盒", "CAT-06", "LATAM", "Amazon MX/ML Full", 34.9, 248000.0, 9800, 10.2, 6.2, 36, 0.031, "已持证", "客单稳居MX$480黄金中位价带"),
    ("PT-03-MX", "便携恒温调奶保温水壶", "CAT-06", "LATAM", "Amazon MX/ML Full", 36.9, 195000.0, 7200, 11.0, 6.6, 37, 0.035, "已持证", "喂养场景连带转化核心"),
    # CAT-07 (2 SKUs)
    ("FM-02-MX", "无线便携辅食蒸搅一体机", "CAT-07", "LATAM", "ML MX-Full/Amazon MX", 69.0, 322000.0, 5800, 24.0, 11.5, 51, 0.088, "认证中", "NOM-001/003电器安规测试排队中"),
    ("PM-01-MX", "静音双边电动吸奶器", "CAT-07", "LATAM", "Amazon MX/ML Full", 79.0, 332000.0, 5200, 27.5, 12.8, 53, 0.095, "认证中", "巴西INMETRO同步预审需8个月"),
    # CAT-08 (4 SKUs)
    ("NB-DB01-MX", "超薄透气日用拉拉裤M码", "CAT-08", "LATAM", "Mercado Libre MX-Full", 17.9, 325000.0, 24000, 6.4, 3.6, 33, 0.019, "认证中", "受22%墨西哥卫生纸品高关税冲击"),
    ("NB-DB02-MX", "超薄夜用加长拉拉裤L码", "CAT-08", "LATAM", "Mercado Libre MX-Full", 19.9, 318000.0, 21000, 7.1, 4.0, 34, 0.021, "认证中", "复购极高但关税严重压缩净毛利"),
    ("NB-PULL-MX", "学步期防漏拉拉裤XL箱装", "CAT-08", "LATAM", "Amazon MX/ML Full", 20.9, 308000.0, 19500, 7.5, 4.2, 35, 0.024, "认证中", "重泡比高导致头程物流占比高"),
    ("FW-80-MX", "纯水手口便携湿巾80抽×6", "CAT-08", "LATAM", "Mercado Libre MX-Full", 16.9, 160000.0, 12500, 6.1, 3.5, 34, 0.020, "认证中", "墨西哥保护关税上调至22%"),
    # CAT-09 (2 SKUs)
    ("TP-02-MX", "医用级非接触红外额温枪", "CAT-09", "LATAM", "Amazon MX", 31.9, 220000.0, 7600, 10.5, 5.6, 61, 0.112, "未启动", "COFEPRIS II类医疗器械注册未启动"),
    ("NC-01-MX", "低噪电动婴幼儿吸鼻器", "CAT-09", "LATAM", "ML MX-Full/Amazon MX", 33.9, 167000.0, 5400, 11.2, 5.9, 63, 0.118, "未启动", "巴西ANVISA医疗准入周期11个月"),
    # CAT-10 (3 SKUs)
    ("NP-01-MX", "折叠便携婴儿床围护栏", "CAT-10", "LATAM", "ML MX-自发货", 34.9, 158000.0, 4100, 14.2, 7.8, 98, 0.315, "认证中", "滞销高库龄，20%关税侵蚀严重"),
    ("HT-01-MX", "多背法四季轻便婴儿背带", "CAT-10", "LATAM", "ML MX-自发货/Amazon MX", 29.9, 157000.0, 4800, 12.1, 6.7, 94, 0.280, "认证中", "销量同比下滑且退货率偏高"),
    ("AC-BAG-MX", "推车挂袋与防走失配件包", "CAT-10", "LATAM", "ML MX-自发货", 26.9, 95000.0, 3200, 10.8, 6.1, 96, 0.295, "未启动", "部分自发货包裹缺NOM-050西语标签被退回"),
]

# ============ 5. 映射表与三池预算参数（附件04/05 源数据） ============
SC_MAP = {"A": 95.0, "A-": 88.0, "B+": 82.0, "B": 75.0, "C+": 65.0, "C": 55.0}
POOL1_CAP = Decimal("260000.00")   # 合规认证与检测专项池
POOL2_CAP = Decimal("640000.00")   # 营销获客与渠道拓展池
POOL3_CAP = Decimal("900000.00")   # 备货与关税垫资池
TOTAL_STRATEGIC_POOL = POOL1_CAP + POOL2_CAP + POOL3_CAP  # $1,800,000.00
HEADCOUNT_POOL = 14
CENTRAL_COMPLIANCE_HC = 3

POOL2_SHARE = {"S级-重点投入": Decimal("0.60"), "A级-选择性投入": Decimal("0.32"), "B级-维持观察": Decimal("0.08"), "C级-暂缓/退出评估": Decimal("0.00")}
POOL3_SHARE = {"S级-重点投入": Decimal("0.65"), "A级-选择性投入": Decimal("0.30"), "B级-维持观察": Decimal("0.05"), "C级-暂缓/退出评估": Decimal("0.00")}
POOL1_APPROVE_RATE = {"S级-重点投入": Decimal("1.00"), "A级-选择性投入": Decimal("1.00"), "B级-维持观察": Decimal("0.25"), "C级-暂缓/退出评估": Decimal("0.00")}
TIER_ORDER = {"S级-重点投入": 1, "A级-选择性投入": 2, "B级-维持观察": 3, "C级-暂缓/退出评估": 4}
HC_BY_TIER = {"S级-重点投入": 2.0, "A级-选择性投入": 1.0, "B级-维持观察": 0.5, "C级-暂缓/退出评估": 0.0}


# ============ 6. 自下而上全链路动态计算 ============
cat_map = {c[0]: c for c in CATEGORIES_DEF}
sku_by_cat = defaultdict(list)
sku_rows_calc = []

for s in SKUS_DEF:
    sku_id, sku_name, cid, reg, ch, price, gmv24, qty25, cost, fulfill, inv_d, ag90, cstat, note = s
    tar_rate = Decimal(str(cat_map[cid][18]))
    gmv25_d = d2(Decimal(str(price)) * Decimal(str(qty25)))
    pre_tar_gp_d = d2((Decimal(str(price)) - Decimal(str(cost)) - Decimal(str(fulfill))) * Decimal(str(qty25)))
    tar_cost_d = d2(gmv25_d * tar_rate)
    landed_gp_d = pre_tar_gp_d - tar_cost_d
    lgm_pct = float((landed_gp_d / gmv25_d * Decimal("100")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
    yoy_pct = float(((gmv25_d - Decimal(str(gmv24))) / Decimal(str(gmv24)) * Decimal("100")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
    inv_w_d = d2(Decimal(str(inv_d)) * gmv25_d)
    rec = {
        "sku_id": sku_id, "sku_name": sku_name, "cat_id": cid, "region": reg, "channel": ch,
        "price_usd": price, "gmv_2024_usd": gmv24, "qty_2025": qty25, "gmv_2025_usd": float(gmv25_d),
        "yoy_pct": yoy_pct, "cost_usd": cost, "fulfill_usd": fulfill, "tariff_rate": float(tar_rate),
        "pre_tariff_gp_usd": float(pre_tar_gp_d), "tariff_cost_usd": float(tar_cost_d),
        "landed_gp_usd": float(landed_gp_d), "landed_gm_pct": lgm_pct,
        "inv_days": inv_d, "inv_weighted_gmv": float(inv_w_d), "aging_90_pct": ag90,
        "cert_status": cstat, "note": note
    }
    sku_rows_calc.append(rec)
    sku_by_cat[cid].append(rec)

cat_results = []
for c in CATEGORIES_DEF:
    (cid, reg, name, ch_str, sam_m, cagr, cr5, med_loc, cur, band_low, band_high,
     fit_ch, cur_ch, sell_m, cert_code, cert_desc, rem_cert, cert_quote,
     tar_rate, sc_rate, cur_hc, br_status, br_roadmap, tar_note) = c
    sks = sku_by_cat[cid]
    n_sku = len(sks)
    qty25 = sum(x["qty_2025"] for x in sks)
    gmv24 = sum(Decimal(str(x["gmv_2024_usd"])) for x in sks)
    gmv25 = sum(Decimal(str(x["gmv_2025_usd"])) for x in sks)
    pre_gp = sum(Decimal(str(x["pre_tariff_gp_usd"])) for x in sks)
    tar_cost = sum(Decimal(str(x["tariff_cost_usd"])) for x in sks)
    lgp = sum(Decimal(str(x["landed_gp_usd"])) for x in sks)
    inv_w_sum = sum(Decimal(str(x["inv_weighted_gmv"])) for x in sks)

    asp = d2(gmv25 / Decimal(qty25))
    yoy_dec = (gmv25 - gmv24) / gmv24
    yoy_pct = float((yoy_dec * Decimal("100")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
    pre_gm_dec = pre_gp / gmv25
    pre_gm_pct = float((pre_gm_dec * Decimal("100")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
    lgm_dec = lgp / gmv25
    lgm_pct = float((lgm_dec * Decimal("100")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
    inv_days = float(d1(inv_w_sum / gmv25))

    med_usd = Decimal(str(local_to_usd(med_loc, cur)))
    r_val = d4(asp / med_usd)

    # Market Attractiveness A
    s1 = float(d1(min(Decimal(str(cagr)) * Decimal("500"), Decimal("100"))))
    s2 = float(d1(Decimal("100") - Decimal(str(cr5)) * Decimal("100")))
    if Decimal("0.85") <= r_val <= Decimal("1.25"):
        s3 = 100.0
    elif r_val < Decimal("0.85"):
        s3 = float(d1(r_val / Decimal("0.85") * Decimal("100")))
    elif r_val <= Decimal("2.00"):
        s3 = float(d1((Decimal("2.00") - r_val) / Decimal("0.75") * Decimal("100")))
    else:
        s3 = 0.0
    s4 = float(d1(Decimal(str(fit_ch)) / Decimal("4") * Decimal("100")))
    s5 = float(d1(Decimal(str(sell_m)) / Decimal("12") * Decimal("100")))
    score_a = float(d1(Decimal("0.30") * Decimal(str(s1)) + Decimal("0.20") * Decimal(str(s2))
                       + Decimal("0.20") * Decimal(str(s3)) + Decimal("0.15") * Decimal(str(s4))
                       + Decimal("0.15") * Decimal(str(s5))))

    # Capability Match B
    c1 = SC_MAP[sc_rate]
    c2 = 100.0 if lgm_dec >= Decimal("0.45") else (80.0 if lgm_dec >= Decimal("0.35") else (60.0 if lgm_dec >= Decimal("0.25") else (40.0 if lgm_dec >= Decimal("0.15") else 20.0)))
    c3 = 100.0 if inv_days <= 40.0 else (80.0 if inv_days <= 55.0 else (60.0 if inv_days <= 70.0 else (40.0 if inv_days <= 90.0 else 20.0)))
    c4_sku = min(Decimal(str(n_sku)) / Decimal("4") * Decimal("100"), Decimal("100"))
    c4_yoy = max(Decimal("0"), min(yoy_dec * Decimal("250"), Decimal("100")))
    c4 = float(d1(Decimal("0.5") * c4_sku + Decimal("0.5") * c4_yoy))
    score_b = float(d1(Decimal("0.30") * Decimal(str(c1)) + Decimal("0.25") * Decimal(str(c2))
                       + Decimal("0.25") * Decimal(str(c3)) + Decimal("0.20") * Decimal(str(c4))))

    t_raw = float(d1(Decimal("0.5") * Decimal(str(score_a)) + Decimal("0.5") * Decimal(str(score_b))))
    cert_factor = 1.00 if rem_cert == 0 else (0.92 if rem_cert <= 5 else (0.80 if rem_cert <= 9 else 0.68))
    t_adj = float(d1(Decimal(str(t_raw)) * Decimal(str(cert_factor))))

    # Quadrant
    if score_a >= 65.0 and score_b >= 65.0:
        quad = "Q1-高A高B(明星扩张)"
    elif score_a >= 65.0:
        quad = "Q2-高A低B(潜力补短板)"
    elif score_b >= 65.0:
        quad = "Q3-低A高B(优势现金牛)"
    else:
        quad = "Q4-低A低B(审慎收缩)"

    # Tier + Gate check
    high_tariff = (tar_rate >= 0.18) or (lgm_dec < Decimal("0.25"))
    long_cert = rem_cert >= 6
    ultra_cert = rem_cert >= 10
    if t_adj >= 75.0 and lgm_dec >= Decimal("0.25") and rem_cert < 6:
        tier = "S级-重点投入"
    elif t_adj >= 60.0:
        tier = "A级-选择性投入"
    elif t_adj >= 45.0:
        tier = "B级-维持观察"
    else:
        tier = "C级-暂缓/退出评估"

    gate_flags = []
    if t_adj >= 75.0 and (lgm_dec < Decimal("0.25") or rem_cert >= 6):
        gate_flags.append("高关税/认证门禁降档")
    elif high_tariff:
        gate_flags.append("高关税警示")
    if ultra_cert:
        gate_flags.append("超长周期认证门禁")
    elif long_cert:
        gate_flags.append("长周期认证门禁")
    if float(r_val) > 2.0:
        gate_flags.append("价格带错位S3=0")
    elif float(r_val) < 0.85:
        gate_flags.append("低价带折损")
    gate_label = " / ".join(gate_flags) if gate_flags else "正常通行"

    # Drivers & Constraints tags
    drivers = []
    if cagr >= 0.15:
        drivers.append(f"高增速(CAGR {cagr*100:.1f}%)")
    if cr5 <= 0.35:
        drivers.append(f"低集中蓝海(CR5 {cr5*100:.1f}%)")
    if 0.85 <= float(r_val) <= 1.25:
        drivers.append(f"黄金价格带(r={float(r_val):.2f})")
    if lgm_pct >= 40.0:
        drivers.append(f"高净毛利护城河({lgm_pct:.2f}%)")
    if inv_days <= 40.0:
        drivers.append(f"快反高周转({inv_days:.1f}天)")
    if rem_cert == 0:
        drivers.append("已持证免等待(0个月)")
    if not drivers:
        drivers.append("大盘存量刚需")

    constraints = []
    if float(r_val) > 2.00:
        constraints.append(f"价格严重高估错位(r={float(r_val):.2f},S3=0)")
    elif float(r_val) > 1.25:
        constraints.append(f"高溢价承压(r={float(r_val):.2f})")
    elif float(r_val) < 0.85:
        constraints.append(f"低于中位价带(r={float(r_val):.2f})")
    if high_tariff:
        constraints.append(f"高关税侵蚀(税率{tar_rate*100:.1f}%→净毛利{lgm_pct:.2f}%)")
    if rem_cert >= 10:
        constraints.append(f"超长医疗认证阻塞({rem_cert}个月,×0.68)")
    elif rem_cert >= 6:
        constraints.append(f"长周期强认证阻塞({rem_cert}个月,×0.80)")
    elif rem_cert > 0:
        constraints.append(f"常规认证整改({rem_cert}个月,×0.92)")
    if inv_days > 70.0:
        constraints.append(f"滞销慢周转({inv_days:.1f}天)")
    if yoy_pct < 0:
        constraints.append(f"收入萎缩(YoY {yoy_pct:.2f}%)")
    if sell_m <= 8:
        constraints.append(f"强季节窗口受限({sell_m}/12个月)")

    cat_results.append({
        "cat_id": cid, "region": reg, "name": name, "channels": ch_str,
        "sam_m": sam_m, "cagr": cagr, "cr5": cr5, "med_local": med_loc, "currency": cur,
        "band_low": band_low, "band_high": band_high, "med_usd": float(med_usd),
        "fit_ch": fit_ch, "cur_ch": cur_ch, "sell_months": sell_m,
        "cert_code": cert_code, "cert_desc": cert_desc, "rem_cert_months": rem_cert, "cert_quote_usd": cert_quote,
        "tariff_rate": tar_rate, "sc_rating": sc_rate, "cur_hc": cur_hc,
        "br_status": br_status, "br_roadmap": br_roadmap, "tariff_note": tar_note,
        "sku_count": n_sku, "qty_2025": qty25, "gmv_2024_usd": float(gmv24), "gmv_2025_usd": float(gmv25),
        "asp_usd": float(asp), "r_price_ratio": float(r_val), "yoy_pct": yoy_pct,
        "pre_tariff_gp_usd": float(pre_gp), "pre_tariff_gm_pct": pre_gm_pct,
        "tariff_cost_usd": float(tar_cost), "landed_gp_usd": float(lgp), "landed_gm_pct": lgm_pct,
        "inv_days": inv_days,
        "S1": s1, "S2": s2, "S3": s3, "S4": s4, "S5": s5, "score_A": score_a,
        "C1": c1, "C2": c2, "C3": c3, "C4": c4, "score_B": score_b,
        "T_raw": t_raw, "cert_factor": cert_factor, "T_adj": t_adj,
        "quadrant": quad, "tier": tier, "gate_label": gate_label,
        "drivers": "；".join(drivers), "constraints": "；".join(constraints),
    })

# Deterministic Rank: Tier order -> T_adj desc -> score_A desc -> rem_cert asc -> cat_id asc
cat_ranked = sorted(cat_results, key=lambda x: (TIER_ORDER[x["tier"]], -x["T_adj"], -x["score_A"], x["rem_cert_months"], x["cat_id"]))
for idx, item in enumerate(cat_ranked, 1):
    item["rank"] = idx

# Allocate Pool 1, Pool 2, Pool 3, Headcount
by_tier = defaultdict(list)
for item in cat_ranked:
    by_tier[item["tier"]].append(item)

for tr_name, items in by_tier.items():
    p2_pool = POOL2_CAP * POOL2_SHARE[tr_name]
    p3_pool = POOL3_CAP * POOL3_SHARE[tr_name]
    tsum = sum(Decimal(str(x["T_adj"])) for x in items)
    p2_rem = p2_pool
    p3_rem = p3_pool
    for i, x in enumerate(items):
        p1 = float(d2(Decimal(str(x["cert_quote_usd"])) * POOL1_APPROVE_RATE[tr_name]))
        if tr_name == "C级-暂缓/退出评估":
            p2 = 0.0
            p3 = 0.0
        elif i == len(items) - 1:
            p2 = float(d0(p2_rem))
            p3 = float(d0(p3_rem))
        else:
            p2_dec = d0(p2_pool * Decimal(str(x["T_adj"])) / tsum)
            p3_dec = d0(p3_pool * Decimal(str(x["T_adj"])) / tsum)
            p2 = float(p2_dec)
            p3 = float(p3_dec)
            p2_rem -= p2_dec
            p3_rem -= p3_dec
        tot_usd = float(d2(Decimal(str(p1)) + Decimal(str(p2)) + Decimal(str(p3))))
        if tr_name == "C级-暂缓/退出评估":
            rel_status = "不批新增·90天清库回笼"
        elif x["rem_cert_months"] >= 6:
            rel_status = "冻结·待认证通过后释放"
        elif x["tariff_rate"] >= 0.18 or x["landed_gm_pct"] < 25.0:
            rel_status = "条件释放·需降税/试销核验"
        else:
            rel_status = "立即释放可备货"
        x["pool1_cert_usd"] = p1
        x["pool2_mkt_usd"] = p2
        x["pool3_stock_usd"] = p3
        x["stock_release_status"] = rel_status
        x["total_budget_usd"] = tot_usd
        x["total_budget_cny"] = usd_to_cny(tot_usd)
        x["headcount_alloc"] = HC_BY_TIER[tr_name]

cat_by_id = {x["cat_id"]: x for x in cat_ranked}

# ============ 7. 生成 5 份原始输入附件 (.xlsx) ============
def build_att01():
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "区域宏观汇率与渠道基准"
    write_title(ws1, f"棉朵BloomBaby · 2026跨境区域宏观汇率与渠道基准（基准日 {ASOF}）", 7)
    ws1.cell(row=2, column=1, value="统一汇率锚点参数").font = HDR_FONT
    fx_rows = [
        ("USD/CNY 汇率锚", 7.10, "主核算币种美元对人民币"),
        ("EUR/CNY 汇率锚", 7.80, "欧元区原币折算人民币，交叉USD=EUR×7.80/7.10"),
        ("MXN/CNY 汇率锚", 0.41, "墨西哥比索折算人民币，交叉USD=MXN×0.41/7.10"),
    ]
    for idx, (k, v, d) in enumerate(fx_rows, 3):
        ws1.cell(row=idx, column=1, value=k)
        ws1.cell(row=idx, column=2, value=v).number_format = "0.00"
        ws1.cell(row=idx, column=3, value=d)
    style_table(ws1, 3, 5, 3)

    hdr_row = 7
    headers1 = ["渠道ID", "区域", "渠道名称", "本地结算币种", "标准履约模式", "标准VAT/IVA税率", "2026渠道拓展与准入要点"]
    for c, h in enumerate(headers1, 1):
        ws1.cell(row=hdr_row, column=c, value=h)
    style_header(ws1, hdr_row, len(headers1))
    for i, ch in enumerate(CHANNELS_MASTER, hdr_row + 1):
        for c, val in enumerate(ch, 1):
            ws1.cell(row=i, column=c, value=val)
    style_table(ws1, hdr_row + 1, hdr_row + len(CHANNELS_MASTER), len(headers1))
    wrap_all(ws1, 2)
    autowidth(ws1, [14, 10, 26, 20, 22, 16, 46])

    ws2 = wb.create_sheet("10品类市场全景原始指标")
    write_title(ws2, f"棉朵BloomBaby · 2026拉美与欧洲10个新兴母婴品类市场全景调研（基准日 {ASOF}）", 14)
    headers2 = ["品类ID", "品类名称", "目标区域", "主攻渠道组合", "2025可及市场SAM(USD M)", "3年预测CAGR",
                "头部集中度CR5", "市场中位价(原币)", "原币币种", "价格带下限(原币)", "价格带上限(原币)",
                "市场适配渠道数(满4)", "全年有效可售月数", "主要合规认证要求"]
    for c, h in enumerate(headers2, 1):
        ws2.cell(row=3, column=c, value=h)
    style_header(ws2, 3, len(headers2))
    for i, cat in enumerate(CATEGORIES_DEF, 4):
        vals = [cat[0], cat[2], cat[1], cat[3], cat[4], cat[5], cat[6], cat[7], cat[8], cat[9], cat[10], cat[11], cat[13], cat[15]]
        for c, v in enumerate(vals, 1):
            ws2.cell(row=i, column=c, value=v)
    style_table(ws2, 4, 3 + len(CATEGORIES_DEF), len(headers2),
                num_cols={5, 8, 10, 11}, pct_cols={6, 7}, int_cols={12, 13})
    wrap_all(ws2, 3)
    autowidth(ws2, [10, 24, 10, 32, 18, 13, 14, 15, 10, 14, 14, 16, 15, 34])
    wb.save(os.path.join(ATT, "附件01_跨境区域市场与细分品类调研表.xlsx"))


def build_att02():
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "30个SKU跨境经营明细"
    write_title(ws1, f"棉朵BloomBaby · 30个跨境SKU经营基线与成本关税明细（基准日 {ASOF} · 原始输入未聚合）", 14)
    headers1 = ["SKU编码", "商品名称", "所属品类ID", "目标区域", "主销渠道", "单品售价(USD)", "2024_GMV(USD)",
                "2025_销量(件)", "单品采购成本(USD)", "头程尾程履约费(USD)", "平均库存周转天数", "90天以上库龄占比",
                "当前认证状态", "经营与库龄备注"]
    for c, h in enumerate(headers1, 1):
        ws1.cell(row=3, column=c, value=h)
    style_header(ws1, 3, len(headers1))
    for i, s in enumerate(SKUS_DEF, 4):
        for c, v in enumerate(s, 1):
            ws1.cell(row=i, column=c, value=v)
    style_table(ws1, 4, 3 + len(SKUS_DEF), len(headers1),
                num_cols={6, 7, 9, 10}, int_cols={8, 11}, pct_cols={12})
    wrap_all(ws1, 3)
    autowidth(ws1, [14, 26, 12, 10, 22, 14, 15, 13, 15, 16, 15, 14, 12, 36])

    ws2 = wb.create_sheet("10品类供应链与运营基线")
    write_title(ws2, f"棉朵BloomBaby · 10品类供应链评级、现行渠道与巴西筹备状态（基准日 {ASOF}）", 7)
    headers2 = ["品类ID", "品类名称", "目标区域", "供应链与品控评级", "我方已上线目标渠道数", "当前配备跨境专员(人)", "巴西筹备与拓展就绪状态"]
    for c, h in enumerate(headers2, 1):
        ws2.cell(row=3, column=c, value=h)
    style_header(ws2, 3, len(headers2))
    for i, cat in enumerate(CATEGORIES_DEF, 4):
        vals = [cat[0], cat[2], cat[1], cat[19], cat[12], cat[20], cat[21]]
        for c, v in enumerate(vals, 1):
            ws2.cell(row=i, column=c, value=v)
    style_table(ws2, 4, 3 + len(CATEGORIES_DEF), len(headers2), int_cols={5, 6})
    wrap_all(ws2, 3)
    autowidth(ws2, [10, 24, 10, 16, 18, 18, 36])
    wb.save(os.path.join(ATT, "附件02_棉朵品类经营基线与SKU明细.xlsx"))


def build_att03():
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "法规认证与进口关税台账"
    write_title(ws1, f"棉朵BloomBaby · 欧洲CE/ECE与拉美NOM/COFEPRIS/巴西法规台账（{ASOF}）", 7)
    headers1 = ["法规编码", "目标区域", "认证/法规名称", "标准办证周期(月)", "单品类全额报价(USD)", "强制监管级别", "主要延期与准入风险说明"]
    for c, h in enumerate(headers1, 1):
        ws1.cell(row=3, column=c, value=h)
    style_header(ws1, 3, len(headers1))
    for i, cert in enumerate(CERTS_MASTER, 4):
        for c, v in enumerate(cert, 1):
            ws1.cell(row=i, column=c, value=v)
    style_table(ws1, 4, 3 + len(CERTS_MASTER), len(headers1), int_cols={4}, num_cols={5})
    wrap_all(ws1, 3)
    autowidth(ws1, [14, 10, 36, 15, 18, 14, 48])

    ws2 = wb.create_sheet("10品类认证周期与关税约束映射")
    write_title(ws2, "10个细分品类对应剩余认证周期、认证报价与进口关税税率明细", 8)
    headers2 = ["品类ID", "品类名称", "目标区域", "主认证编码", "剩余认证周期(月)", "必要认证全额报价(USD)", "适用进口关税率", "关税壁垒与巴西前瞻约束说明"]
    for c, h in enumerate(headers2, 1):
        ws2.cell(row=3, column=c, value=h)
    style_header(ws2, 3, len(headers2))
    for i, cat in enumerate(CATEGORIES_DEF, 4):
        vals = [cat[0], cat[2], cat[1], cat[14], cat[16], cat[17], cat[18], cat[23]]
        for c, v in enumerate(vals, 1):
            ws2.cell(row=i, column=c, value=v)
    style_table(ws2, 4, 3 + len(CATEGORIES_DEF), len(headers2), int_cols={5}, num_cols={6}, pct_cols={7})
    wrap_all(ws2, 3)
    autowidth(ws2, [10, 24, 10, 14, 15, 18, 14, 52])
    wb.save(os.path.join(ATT, "附件03_NOM与CE认证周期及关税约束台账.xlsx"))


def build_att04():
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "2026三池战略预算与人力编制池"
    write_title(ws1, f"棉朵BloomBaby · 2026拉美与欧洲新兴品类扩张资源池上限（基准日 {ASOF}）", 5)
    headers1 = ["资源池名称", "核定预算上限(USD)", "折算CNY(汇率7.10)", "专员编制上限(人)", "适用范围与管控原则"]
    for c, h in enumerate(headers1, 1):
        ws1.cell(row=3, column=c, value=h)
    style_header(ws1, 3, len(headers1))
    pool_rows = [
        ("Pool1_合规认证与检测专项池", float(POOL1_CAP), usd_to_cny(POOL1_CAP), CENTRAL_COMPLIANCE_HC,
         "按S/A 100%、B 25%预研、C 0%批复各品类认证报价；未用余额留作巴西ANVISA/INMETRO机动储备"),
        ("Pool2_营销获客与渠道拓展池", float(POOL2_CAP), usd_to_cny(POOL2_CAP), 0,
         "按S级60%、A级32%、B级8%、C级0%分配至梯队，梯队内按T_adj加权取整至美元整数（末位补差调平）"),
        ("Pool3_备货与关税垫资池", float(POOL3_CAP), usd_to_cny(POOL3_CAP), 11,
         "按S级65%、A级30%、B级5%、C级0%分配至梯队（同法取整至美元整数）；受长周期认证/高关税约束者按门禁冻结或条件释放"),
        ("2026战略资源总池合计", float(TOTAL_STRATEGIC_POOL), usd_to_cny(TOTAL_STRATEGIC_POOL), HEADCOUNT_POOL,
         "总计USD $1,800,000.00（¥12,780,000.00）及14名跨境专项人力（含3名中台合规机动编制）"),
    ]
    for i, r in enumerate(pool_rows, 4):
        for c, v in enumerate(r, 1):
            ws1.cell(row=i, column=c, value=v)
    style_table(ws1, 4, 7, 5, num_cols={2, 3}, int_cols={4})
    ws1.cell(row=7, column=1).font = HDR_FONT
    for c in range(1, 6):
        ws1.cell(row=7, column=c).fill = SUM_FILL
    wrap_all(ws1, 3)
    autowidth(ws1, [28, 18, 20, 16, 56])

    ws2 = wb.create_sheet("分级资源分配比例与释放门禁")
    write_title(ws2, "四档分级对应的三池分配比例、编制标准与备货释放门禁规则", 7)
    headers2 = ["机会分级", "Pool1认证批复率", "Pool2营销池占比", "Pool3备货池占比", "单品类专项编制(人)", "备货释放与清库门禁规则", "梯队内分摊规则"]
    for c, h in enumerate(headers2, 1):
        ws2.cell(row=3, column=c, value=h)
    style_header(ws2, 3, len(headers2))
    tier_rules = [
        ("S级-重点投入", 1.00, 0.60, 0.65, 2.0, "全额立即释放可备货，优先配齐FBA/ML Full安全库存", "梯队内按T_adj占比加权ROUND取整至美元（末位自动补差调平）"),
        ("A级-选择性投入", 1.00, 0.32, 0.30, 1.0, "剩余认证>=6月则冻结待取证后释放；高关税<25%净毛利则条件试销释放", "梯队内按T_adj占比加权ROUND取整至美元（末位自动补差调平）"),
        ("B级-维持观察", 0.25, 0.08, 0.05, 0.5, "冻结新品扩张备货，2品类共享1名运营编制（各0.5等效），仅批25%认证预研", "梯队内按T_adj占比加权ROUND取整至美元（末位自动补差调平）"),
        ("C级-暂缓/退出评估", 0.00, 0.00, 0.00, 0.0, "0新增预算与0人力，执行90天墨西哥仓折扣清库回笼现金", "固定为0.00"),
    ]
    for i, r in enumerate(tier_rules, 4):
        for c, v in enumerate(r, 1):
            ws2.cell(row=i, column=c, value=v)
    style_table(ws2, 4, 7, 7, pct_cols={2, 3, 4}, one_dec_cols={5})
    wrap_all(ws2, 3)
    autowidth(ws2, [18, 16, 16, 16, 18, 44, 42])
    wb.save(os.path.join(ATT, "附件04_2026跨境资源池与投入预算约束.xlsx"))


def build_att05():
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "规则目录(OP-01至OP-08)"
    write_title(ws1, f"棉朵BloomBaby · 品类增长机会评估权威规则目录 OP-01~OP-08（基准日 {ASOF}）", 5)
    headers1 = ["规则编号", "规则模块", "权威数学公式与判定逻辑", "精度与边界约束", "依据附件"]
    for c, h in enumerate(headers1, 1):
        ws1.cell(row=3, column=c, value=h)
    style_header(ws1, 3, len(headers1))
    rules = [
        ("OP-01", "多币种汇率锚与SKU自下而上聚合",
         "USD/CNY=7.10，EUR/CNY=7.80，MXN/CNY=0.41；原币中位价折USD=ROUND(原币×原币CNY汇率/7.10,2)；SKU层2025_GMV=ROUND(售价×销量,2)，未扣关税毛利=ROUND((售价-采购-履约)×销量,2)，关税成本=ROUND(2025_GMV×关税率,2)，落地净毛利=未扣关税毛利-关税成本；品类ASP=ROUND(ΣGMV/Σ销量,2)，品类周转天数=ROUND(Σ(周转×SKU_GMV)/品类GMV,1)。",
         "所有USD/CNY金额保留2位小数，周转保留1位小数；巴西筹备站未产生实销不计入2025 GMV。", "附件01/02"),
        ("OP-02", "市场吸引力A维度评分(0-100)",
         "A=ROUND(0.30*S1+0.20*S2+0.20*S3+0.15*S4+0.15*S5,1)。S1=ROUND(MIN(CAGR*500,100),1)[CAGR小数形式即百分点×5，>=20%封顶100]；S2=ROUND(100-CR5*100,1)；S3按价格比r=ROUND(ASP/Median_USD,4)分段：[0.85,1.25]→100，<0.85→ROUND(r/0.85*100,1)，(1.25,2.00]→ROUND((2-r)/0.75*100,1)，>2.00→0；S4=ROUND(适配渠道数/4*100,1)；S5=ROUND(可售月数/12*100,1)。",
         "各子分先四舍五入至1位小数再带入加权；r>2.00强制S3=0.0。", "附件01"),
        ("OP-03", "能力匹配度B维度评分(0-100)",
         "B=ROUND(0.30*C1+0.25*C2+0.25*C3+0.20*C4,1)。C1按供应链评级映射(A=95/A-=88/B+=82/B=75/C+=65/C=55)；C2按落地净毛利率Landed_GM分档(>=45%→100,[35%,45%)→80,[25%,35%)→60,[15%,25%)→40,<15%→20)；C3按加权周转天数(<=40→100,(40,55]→80,(55,70]→60,(70,90]→40,>90→20)；C4=ROUND(0.5*MIN(SKU数/4*100,100)+0.5*MAX(0,MIN(YoY*250,100)),1)。",
         "C2必须使用扣除了采购+履约+进口关税的落地净毛利率，严禁用未扣关税毛利率替代；YoY<=0增长得分为0。", "附件02/03"),
        ("OP-04", "双维基础分与NOM/CE认证折价",
         "T_raw=ROUND(0.50*A+0.50*B,1)；按剩余认证周期(月)查表得Cert_Factor（0月=1.00，1~5月=0.92，6~9月=0.80，>=10月=0.68）；最终调整分T_adj=ROUND(T_raw×Cert_Factor,1)。",
         "认证周期>=6月标注[长周期认证门禁]；>=10月标注[超长周期认证门禁]。", "附件03"),
        ("OP-05", "增长机会四档分级与硬门禁排序",
         "S级-重点投入需同时满足三重门禁：T_adj>=75.0 AND Landed_GM>=25.0% AND Rem_Cert_Months<6；若T_adj>=75.0但触犯低净毛利/高关税(<25%)或长认证(>=6月)，强制门禁降档为A级-选择性投入；否则60.0<=T_adj<75.0为A级，45.0<=T_adj<60.0为B级-维持观察，T_adj<45.0为C级-暂缓/退出评估。排序：分级(S>A>B>C)→T_adj降序→A降序→剩余认证月升序→品类ID升序。",
         "门禁降档优先于纯分数排序，确保S级均为可快速放量且抗关税的优质标的。", "附件03/05"),
        ("OP-06", "双维象限划分与驱动约束标注",
         "以A>=65.0、B>=65.0切分四象限：Q1(高A高B明星扩张)/Q2(高A低B潜力补短板)/Q3(低A高B优势现金牛)/Q4(低A低B审慎收缩)。驱动/约束按客观阈值触发标注（CAGR>=15%/CR5<=35%/r区间/税率>=18%/净毛利<25%/认证>=6月/周转>70天/YoY<0/可售<=8月）。",
         "拉美线须逐一给出墨西哥先发与巴西2026H2筹备分阶段路线。", "附件01/02/03"),
        ("OP-07", "三池资源预算定量测算与释放管控",
         "总池USD $1,800,000（CNY=ROUND(USD*7.10,2)逐行求和）：Pool1($260,000)按S/A 100%、B 25%、C 0%批复报价，未批复余额留存为机动储备；Pool2($640,000)按60%/32%/8%/0%入梯队池，梯队内按T_adj比例加权ROUND取整至美元整数（末位补差调平）；Pool3($900,000)按65%/30%/5%/0%入梯队池（同法加权取整），按认证<6月且税负安全判定立即释放/条件释放/冻结/清库。人力14名=S×2+A×1+B共享1+中台合规机动3。",
         "备货池对剩余认证>=6个月品类执行冻结；高关税/低净毛利品类执行条件释放。", "附件04"),
        ("OP-08", "全链路口径与噪声说明",
         "附件02包含真实运营备注（如TT UK调拨在途、自发货缺西语贴标退货等），计算全部以附件01~04结构化数值字段为准，严禁跨附件修改基准汇率或私自篡改认证报价。",
         "交付物7表须全部含动态Excel公式且总计可相互勾稽。", "附件01~05"),
    ]
    for i, r in enumerate(rules, 4):
        for c, v in enumerate(r, 1):
            ws1.cell(row=i, column=c, value=v)
    style_table(ws1, 4, 3 + len(rules), 5)
    wrap_all(ws1, 3)
    autowidth(ws1, [10, 26, 56, 36, 12])

    ws2 = wb.create_sheet("子分映射与阈值参数表")
    write_title(ws2, "评分子分映射、认证折价系数与门禁阈值参数表", 5)
    headers2 = ["参数模块", "区间/评级条件", "映射分值/系数", "适用字段", "说明"]
    for c, h in enumerate(headers2, 1):
        ws2.cell(row=3, column=c, value=h)
    style_header(ws2, 3, len(headers2))
    params = [
        ("C1供应链评级", "A", 95.0, "供应链评级", "全链条稳定交付"),
        ("C1供应链评级", "A-", 88.0, "供应链评级", "交付稳定偶有微调"),
        ("C1供应链评级", "B+", 82.0, "供应链评级", "小家电/标准供应链"),
        ("C1供应链评级", "B", 75.0, "供应链评级", "受大件或季节波动影响"),
        ("C1供应链评级", "C+", 65.0, "供应链评级", "合规/退货或供方薄弱"),
        ("C1供应链评级", "C", 55.0, "供应链评级", "急需替换"),
        ("C2落地净毛利", "Landed_GM >= 45.0%", 100.0, "落地净毛利率", "高盈利抗税护城河"),
        ("C2落地净毛利", "35.0% <= Landed_GM < 45.0%", 80.0, "落地净毛利率", "健康跨境盈利"),
        ("C2落地净毛利", "25.0% <= Landed_GM < 35.0%", 60.0, "落地净毛利率", "中等抗压能力"),
        ("C2落地净毛利", "15.0% <= Landed_GM < 25.0%", 40.0, "落地净毛利率", "触发高关税/低毛利警示"),
        ("C2落地净毛利", "Landed_GM < 15.0%", 20.0, "落地净毛利率", "盈利危险区"),
        ("C3周转健康度", "Inventory_Days <= 40.0天", 100.0, "加权周转天数", "高周转快反"),
        ("C3周转健康度", "40.0 < Days <= 55.0天", 80.0, "加权周转天数", "良好周转"),
        ("C3周转健康度", "55.0 < Days <= 70.0天", 60.0, "加权周转天数", "中等偏慢"),
        ("C3周转健康度", "70.0 < Days <= 90.0天", 40.0, "加权周转天数", "大件慢周转预警"),
        ("C3周转健康度", "Days > 90.0天", 20.0, "加权周转天数", "严重积压清库区"),
        ("Cert_Factor", "剩余认证周期 = 0个月", 1.00, "剩余认证月", "已持证零折价"),
        ("Cert_Factor", "1 <= 剩余认证周期 <= 5个月", 0.92, "剩余认证月", "常规标签/实验室复检"),
        ("Cert_Factor", "6 <= 剩余认证周期 <= 9个月", 0.80, "剩余认证月", "长周期认证门禁"),
        ("Cert_Factor", "剩余认证周期 >= 10个月", 0.68, "剩余认证月", "超长周期医疗/特批门禁"),
        ("高关税警示阈值", "Tariff >= 18.0% 或 Landed_GM < 25.0%", 0.0, "关税率/净毛利", "禁止直入S级，强制门禁降档或条件释放"),
    ]
    for i, r in enumerate(params, 4):
        for c, v in enumerate(r, 1):
            ws2.cell(row=i, column=c, value=v)
    style_table(ws2, 4, 3 + len(params), 5, num_cols={3})
    wrap_all(ws2, 3)
    autowidth(ws2, [18, 34, 14, 16, 40])

    ws3 = wb.create_sheet("交付物验收标准(AC-01至AC-08)")
    write_title(ws3, "交付工作簿《拉美与欧洲跨境品类增长机会评估报告.xlsx》验收标准", 4)
    headers3 = ["验收编号", "验收维度", "通过标准", "校验方式"]
    for c, h in enumerate(headers3, 1):
        ws3.cell(row=3, column=c, value=h)
    style_header(ws3, 3, len(headers3))
    acs = [
        ("AC-01", "7-Sheet完整度", "必须含执行摘要与核心指标/SKU聚合与落地毛利测算/市场吸引力A维度测算/能力匹配度B维度测算/双维矩阵与分级排序/驱动因素与约束标注/分级资源预算与编制方案7个Sheet", "工作簿Sheet核对"),
        ("AC-02", "SKU自下而上聚合", "30行SKU明细须含2025_GMV、YoY、未扣关税毛利、关税成本、落地净毛利与周转加权积，且第4表通过COUNTIF/SUMIFS真实聚合", "公式链与总计校验"),
        ("AC-03", "交叉汇率与S3四分段", "Market Median须按EUR 7.80/MXN 0.41与USD 7.10实时折算；价格比r须覆盖<0.85、[0.85,1.25]、(1.25,2.00]、>2.00四类边界", "公式核查与CAT-02 S3=0.0核验"),
        ("AC-04", "落地净毛利抗税测算", "C2必须基于扣关税后Landed_GM计算，验证CAT-08税前可行但税后21.99%低于25%", "对比未扣税与落地毛利列"),
        ("AC-05", "认证周期折价与门禁降档", "验证4档Cert_Factor(1.0/0.92/0.80/0.68)及CAT-08虽T_adj=77.6>=75仍因关税/净毛利门禁降为A级", "CAT-08/07/09/02逐项复核"),
        ("AC-06", "优先级与四象限覆盖", "输出1~10确定性排序及S=3/A=4/B=2/C=1分级与Q1~Q4全覆盖结论", "Sheet5核验"),
        ("AC-07", "三池预算与释放门禁", "Pool1已核定$168,000+机动储备$92,000=$260,000；Pool2=$640,000；Pool3=$900,000（区分立即/条件/冻结/清库）；总计$1,800,000 / ¥12,780,000与14名编制精准平衡", "Sheet7合计行与CNY=ROUND(USD*7.10,2)校验"),
        ("AC-08", "零跨界混杂", "全部场景严格限定拉美(ML MX+BR)与欧洲(Amazon DE/UK/Shopify/TT UK)跨境USD主口径，不混入国内门店CNY数据", "全表审计"),
    ]
    for i, r in enumerate(acs, 4):
        for c, v in enumerate(r, 1):
            ws3.cell(row=i, column=c, value=v)
    style_table(ws3, 4, 3 + len(acs), 4)
    wrap_all(ws3, 3)
    autowidth(ws3, [12, 24, 56, 26])
    wb.save(os.path.join(ATT, "附件05_评估口径与规则标准.xlsx"))


# ============ 8. 生成多 Sheet 且含真实 Excel 公式的交付工作簿 ============
def build_deliverable():
    wb = openpyxl.Workbook()

    # ---------- Sheet 2 (先建数据sheet便于检查坐标): SKU聚合与落地毛利测算 ----------
    ws_exec = wb.active
    ws_exec.title = "执行摘要与核心指标"

    ws_sku = wb.create_sheet("SKU聚合与落地毛利测算")
    write_title(ws_sku, f"棉朵BloomBaby · 30个跨境SKU自下而上聚合与关税侵蚀明细（基准日 {ASOF}）", 21)
    ws_sku.cell(row=2, column=1, value="公式口径：2025_GMV=售价×销量；未扣关税毛利=(售价-采购-履约)×销量；关税成本=GMV×关税率；落地净毛利=未扣关税毛利-关税成本；周转加权积=周转天数×GMV").font = Font(italic=True, size=10)
    sku_hdrs = [
        "SKU编码", "商品名称", "所属品类ID", "目标区域", "主销渠道",
        "单品售价(USD)", "2024_GMV(USD)", "2025_销量(件)", "2025_GMV(USD)", "YoY增速",
        "采购成本(USD)", "履约费(USD)", "进口关税率", "未扣关税毛利(USD)", "进口关税成本(USD)",
        "落地净毛利额(USD)", "落地净毛利率", "平均周转天数", "周转GMV加权积", "90天+库龄占比", "当前认证状态"
    ]
    for c, h in enumerate(sku_hdrs, 1):
        ws_sku.cell(row=4, column=c, value=h)
    style_header(ws_sku, 4, len(sku_hdrs))

    for i, s in enumerate(sku_rows_calc, 5):
        ws_sku.cell(row=i, column=1, value=s["sku_id"])
        ws_sku.cell(row=i, column=2, value=s["sku_name"])
        ws_sku.cell(row=i, column=3, value=s["cat_id"])
        ws_sku.cell(row=i, column=4, value=s["region"])
        ws_sku.cell(row=i, column=5, value=s["channel"])
        ws_sku.cell(row=i, column=6, value=s["price_usd"])
        ws_sku.cell(row=i, column=7, value=s["gmv_2024_usd"])
        ws_sku.cell(row=i, column=8, value=s["qty_2025"])
        ws_sku.cell(row=i, column=9, value=f"=ROUND(F{i}*H{i},2)")
        ws_sku.cell(row=i, column=10, value=f"=(I{i}-G{i})/G{i}")
        ws_sku.cell(row=i, column=11, value=s["cost_usd"])
        ws_sku.cell(row=i, column=12, value=s["fulfill_usd"])
        ws_sku.cell(row=i, column=13, value=s["tariff_rate"])
        ws_sku.cell(row=i, column=14, value=f"=ROUND((F{i}-K{i}-L{i})*H{i},2)")
        ws_sku.cell(row=i, column=15, value=f"=ROUND(I{i}*M{i},2)")
        ws_sku.cell(row=i, column=16, value=f"=N{i}-O{i}")
        ws_sku.cell(row=i, column=17, value=f"=P{i}/I{i}")
        ws_sku.cell(row=i, column=18, value=s["inv_days"])
        ws_sku.cell(row=i, column=19, value=f"=ROUND(R{i}*I{i},2)")
        ws_sku.cell(row=i, column=20, value=s["aging_90_pct"])
        ws_sku.cell(row=i, column=21, value=s["cert_status"])

    tot_r = 35
    ws_sku.cell(row=tot_r, column=1, value="全盘30SKU合计")
    ws_sku.cell(row=tot_r, column=3, value="=COUNTA(A5:A34)")
    ws_sku.cell(row=tot_r, column=7, value="=SUM(G5:G34)")
    ws_sku.cell(row=tot_r, column=8, value="=SUM(H5:H34)")
    ws_sku.cell(row=tot_r, column=9, value="=SUM(I5:I34)")
    ws_sku.cell(row=tot_r, column=10, value="=(I35-G35)/G35")
    ws_sku.cell(row=tot_r, column=14, value="=SUM(N5:N34)")
    ws_sku.cell(row=tot_r, column=15, value="=SUM(O5:O34)")
    ws_sku.cell(row=tot_r, column=16, value="=SUM(P5:P34)")
    ws_sku.cell(row=tot_r, column=17, value="=P35/I35")
    ws_sku.cell(row=tot_r, column=18, value="=ROUND(S35/I35,1)")
    ws_sku.cell(row=tot_r, column=19, value="=SUM(S5:S34)")
    style_table(ws_sku, 5, tot_r, len(sku_hdrs),
                num_cols={6, 7, 9, 11, 12, 14, 15, 16, 19}, pct_cols={10, 13, 17, 20},
                int_cols={3, 8}, one_dec_cols={18})
    for c in range(1, len(sku_hdrs) + 1):
        ws_sku.cell(row=tot_r, column=c).fill = SUM_FILL
        ws_sku.cell(row=tot_r, column=c).font = HDR_FONT
    wrap_all(ws_sku, 4)
    autowidth(ws_sku, [14, 24, 11, 9, 20, 13, 14, 12, 14, 10, 12, 12, 11, 15, 14, 15, 12, 12, 16, 12, 11])

    # ---------- Sheet 3: 市场吸引力A维度测算 ----------
    ws_a = wb.create_sheet("市场吸引力A维度测算")
    write_title(ws_a, f"市场吸引力 A 维度双币交叉折算与 5 子分测算（基准日 {ASOF}）", 21)
    ws_a.cell(row=3, column=1, value="汇率锚参数：")
    ws_a.cell(row=3, column=2, value="USD/CNY=")
    ws_a.cell(row=3, column=3, value=7.10).number_format = "0.00"
    ws_a.cell(row=3, column=4, value=7.80).number_format = "0.00"
    ws_a.cell(row=3, column=5, value=0.41).number_format = "0.00"
    ws_a.cell(row=3, column=6, value="说明：D3=EUR/CNY，E3=MXN/CNY；A=0.30*S1+0.20*S2+0.20*S3+0.15*S4+0.15*S5")
    a_hdrs = [
        "品类ID", "品类名称", "目标区域", "主攻渠道", "2025 SAM(USD M)", "3年CAGR", "CR5集中度",
        "市场中位价(原币)", "原币币种", "原币CNY汇率", "市场中位价(USD)", "我方ASP(USD)", "价格比r",
        "适配渠道数", "可售月数", "S1_增速(30%)", "S2_分散(20%)", "S3_价格带(20%)", "S4_渠道(15%)", "S5_可售(15%)", "市场吸引力A"
    ]
    for c, h in enumerate(a_hdrs, 1):
        ws_a.cell(row=4, column=c, value=h)
    style_header(ws_a, 4, len(a_hdrs))

    for idx, cat in enumerate(cat_results, 5):
        ws_a.cell(row=idx, column=1, value=cat["cat_id"])
        ws_a.cell(row=idx, column=2, value=cat["name"])
        ws_a.cell(row=idx, column=3, value=cat["region"])
        ws_a.cell(row=idx, column=4, value=cat["channels"])
        ws_a.cell(row=idx, column=5, value=cat["sam_m"])
        ws_a.cell(row=idx, column=6, value=cat["cagr"])
        ws_a.cell(row=idx, column=7, value=cat["cr5"])
        ws_a.cell(row=idx, column=8, value=cat["med_local"])
        ws_a.cell(row=idx, column=9, value=cat["currency"])
        ws_a.cell(row=idx, column=10, value=f'=IF(I{idx}="EUR",$D$3,$E$3)')
        ws_a.cell(row=idx, column=11, value=f"=ROUND(H{idx}*J{idx}/$C$3,2)")
        ws_a.cell(row=idx, column=12, value=f"='能力匹配度B维度测算'!G{idx}")
        ws_a.cell(row=idx, column=13, value=f"=ROUND(L{idx}/K{idx},4)")
        ws_a.cell(row=idx, column=14, value=cat["fit_ch"])
        ws_a.cell(row=idx, column=15, value=cat["sell_months"])
        ws_a.cell(row=idx, column=16, value=f"=ROUND(MIN(F{idx}*500,100),1)")
        ws_a.cell(row=idx, column=17, value=f"=ROUND(100-G{idx}*100,1)")
        ws_a.cell(row=idx, column=18, value=f"=IF(AND(M{idx}>=0.85,M{idx}<=1.25),100,IF(M{idx}<0.85,ROUND(M{idx}/0.85*100,1),IF(M{idx}<=2,ROUND((2-M{idx})/0.75*100,1),0)))")
        ws_a.cell(row=idx, column=19, value=f"=ROUND(N{idx}/4*100,1)")
        ws_a.cell(row=idx, column=20, value=f"=ROUND(O{idx}/12*100,1)")
        ws_a.cell(row=idx, column=21, value=f"=ROUND(0.3*P{idx}+0.2*Q{idx}+0.2*R{idx}+0.15*S{idx}+0.15*T{idx},1)")

    ws_a.cell(row=15, column=1, value="合计/均值")
    ws_a.cell(row=15, column=5, value="=SUM(E5:E14)")
    ws_a.cell(row=15, column=21, value="=ROUND(AVERAGE(U5:U14),1)")
    style_table(ws_a, 5, 15, len(a_hdrs),
                num_cols={5, 8, 10, 11, 12}, pct_cols={6, 7}, int_cols={14, 15},
                one_dec_cols={16, 17, 18, 19, 20, 21})
    for r in range(5, 15):
        ws_a.cell(row=r, column=13).number_format = "0.0000"
    for c in range(1, len(a_hdrs) + 1):
        ws_a.cell(row=15, column=c).fill = SUM_FILL
        ws_a.cell(row=15, column=c).font = HDR_FONT
    wrap_all(ws_a, 4)
    autowidth(ws_a, [10, 22, 9, 28, 14, 10, 10, 14, 9, 12, 14, 13, 10, 11, 10, 11, 11, 12, 11, 11, 12])

    # ---------- Sheet 4: 能力匹配度B维度测算 ----------
    ws_b = wb.create_sheet("能力匹配度B维度测算")
    write_title(ws_b, f"能力匹配度 B 维度测算（动态聚合 30 SKU 并扣除进口关税，基准日 {ASOF}）", 20)
    b_hdrs = [
        "品类ID", "品类名称", "目标区域", "SKU数", "2024_GMV(USD)", "2025_GMV(USD)", "加权ASP(USD)",
        "YoY增速", "未扣关税毛利率", "进口关税率", "关税成本(USD)", "落地净毛利额(USD)", "落地净毛利率",
        "加权周转天数", "供应链评级", "C1_供应链(30%)", "C2_净毛利(25%)", "C3_周转(25%)", "C4_齐套势能(20%)", "能力匹配度B"
    ]
    for c, h in enumerate(b_hdrs, 1):
        ws_b.cell(row=4, column=c, value=h)
    style_header(ws_b, 4, len(b_hdrs))

    for idx, cat in enumerate(cat_results, 5):
        ws_b.cell(row=idx, column=1, value=cat["cat_id"])
        ws_b.cell(row=idx, column=2, value=cat["name"])
        ws_b.cell(row=idx, column=3, value=cat["region"])
        ws_b.cell(row=idx, column=4, value=f"=COUNTIF('SKU聚合与落地毛利测算'!$C$5:$C$34,A{idx})")
        ws_b.cell(row=idx, column=5, value=f"=SUMIFS('SKU聚合与落地毛利测算'!$G$5:$G$34,'SKU聚合与落地毛利测算'!$C$5:$C$34,A{idx})")
        ws_b.cell(row=idx, column=6, value=f"=SUMIFS('SKU聚合与落地毛利测算'!$I$5:$I$34,'SKU聚合与落地毛利测算'!$C$5:$C$34,A{idx})")
        ws_b.cell(row=idx, column=7, value=f"=ROUND(F{idx}/SUMIFS('SKU聚合与落地毛利测算'!$H$5:$H$34,'SKU聚合与落地毛利测算'!$C$5:$C$34,A{idx}),2)")
        ws_b.cell(row=idx, column=8, value=f"=(F{idx}-E{idx})/E{idx}")
        ws_b.cell(row=idx, column=9, value=f"=SUMIFS('SKU聚合与落地毛利测算'!$N$5:$N$34,'SKU聚合与落地毛利测算'!$C$5:$C$34,A{idx})/F{idx}")
        ws_b.cell(row=idx, column=10, value=cat["tariff_rate"])
        ws_b.cell(row=idx, column=11, value=f"=SUMIFS('SKU聚合与落地毛利测算'!$O$5:$O$34,'SKU聚合与落地毛利测算'!$C$5:$C$34,A{idx})")
        ws_b.cell(row=idx, column=12, value=f"=SUMIFS('SKU聚合与落地毛利测算'!$P$5:$P$34,'SKU聚合与落地毛利测算'!$C$5:$C$34,A{idx})")
        ws_b.cell(row=idx, column=13, value=f"=L{idx}/F{idx}")
        ws_b.cell(row=idx, column=14, value=f"=ROUND(SUMIFS('SKU聚合与落地毛利测算'!$S$5:$S$34,'SKU聚合与落地毛利测算'!$C$5:$C$34,A{idx})/F{idx},1)")
        ws_b.cell(row=idx, column=15, value=cat["sc_rating"])
        ws_b.cell(row=idx, column=16, value=f'=IF(O{idx}="A",95,IF(O{idx}="A-",88,IF(O{idx}="B+",82,IF(O{idx}="B",75,IF(O{idx}="C+",65,55)))))')
        ws_b.cell(row=idx, column=17, value=f"=IF(M{idx}>=0.45,100,IF(M{idx}>=0.35,80,IF(M{idx}>=0.25,60,IF(M{idx}>=0.15,40,20))))")
        ws_b.cell(row=idx, column=18, value=f"=IF(N{idx}<=40,100,IF(N{idx}<=55,80,IF(N{idx}<=70,60,IF(N{idx}<=90,40,20))))")
        ws_b.cell(row=idx, column=19, value=f"=ROUND(0.5*MIN(D{idx}/4*100,100)+0.5*MAX(0,MIN(H{idx}*250,100)),1)")
        ws_b.cell(row=idx, column=20, value=f"=ROUND(0.3*P{idx}+0.25*Q{idx}+0.25*R{idx}+0.2*S{idx},1)")

    ws_b.cell(row=15, column=1, value="全盘合计/均值")
    ws_b.cell(row=15, column=4, value="=SUM(D5:D14)")
    ws_b.cell(row=15, column=5, value="=SUM(E5:E14)")
    ws_b.cell(row=15, column=6, value="=SUM(F5:F14)")
    ws_b.cell(row=15, column=8, value="=(F15-E15)/E15")
    ws_b.cell(row=15, column=11, value="=SUM(K5:K14)")
    ws_b.cell(row=15, column=12, value="=SUM(L5:L14)")
    ws_b.cell(row=15, column=13, value="=L15/F15")
    ws_b.cell(row=15, column=20, value="=ROUND(AVERAGE(T5:T14),1)")
    style_table(ws_b, 5, 15, len(b_hdrs),
                num_cols={5, 6, 7, 11, 12}, pct_cols={8, 9, 10, 13}, int_cols={4},
                one_dec_cols={14, 16, 17, 18, 19, 20})
    for c in range(1, len(b_hdrs) + 1):
        ws_b.cell(row=15, column=c).fill = SUM_FILL
        ws_b.cell(row=15, column=c).font = HDR_FONT
    wrap_all(ws_b, 4)
    autowidth(ws_b, [10, 22, 9, 8, 14, 14, 12, 10, 13, 11, 13, 15, 12, 12, 10, 12, 12, 11, 14, 12])

    # ---------- Sheet 5: 双维矩阵与分级排序 ----------
    ws_m = wb.create_sheet("双维矩阵与分级排序")
    write_title(ws_m, f"双维矩阵、NOM/CE认证折价、高关税门禁降档与优先级排序（{ASOF}）", 16)
    m_hdrs = [
        "优先级排名", "品类ID", "品类名称", "目标区域", "市场吸引力A", "能力匹配度B",
        "双维基础分T_raw", "剩余认证月", "认证折价系数", "调整后综合分T_adj",
        "落地净毛利率", "进口关税率", "双维象限判定", "门禁与风险告警", "最终机会分级", "巴西筹备状态"
    ]
    for c, h in enumerate(m_hdrs, 1):
        ws_m.cell(row=4, column=c, value=h)
    style_header(ws_m, 4, len(m_hdrs))

    for idx, item in enumerate(cat_ranked, 5):
        ws_m.cell(row=idx, column=1, value=item["rank"])
        ws_m.cell(row=idx, column=2, value=item["cat_id"])
        ws_m.cell(row=idx, column=3, value=item["name"])
        ws_m.cell(row=idx, column=4, value=item["region"])
        ws_m.cell(row=idx, column=5, value=f"=INDEX('市场吸引力A维度测算'!$U$5:$U$14,MATCH(B{idx},'市场吸引力A维度测算'!$A$5:$A$14,0))")
        ws_m.cell(row=idx, column=6, value=f"=INDEX('能力匹配度B维度测算'!$T$5:$T$14,MATCH(B{idx},'能力匹配度B维度测算'!$A$5:$A$14,0))")
        ws_m.cell(row=idx, column=7, value=f"=ROUND(0.5*E{idx}+0.5*F{idx},1)")
        ws_m.cell(row=idx, column=8, value=item["rem_cert_months"])
        ws_m.cell(row=idx, column=9, value=f"=IF(H{idx}=0,1,IF(H{idx}<=5,0.92,IF(H{idx}<=9,0.8,0.68)))")
        ws_m.cell(row=idx, column=10, value=f"=ROUND(G{idx}*I{idx},1)")
        ws_m.cell(row=idx, column=11, value=f"=INDEX('能力匹配度B维度测算'!$M$5:$M$14,MATCH(B{idx},'能力匹配度B维度测算'!$A$5:$A$14,0))")
        ws_m.cell(row=idx, column=12, value=f"=INDEX('能力匹配度B维度测算'!$J$5:$J$14,MATCH(B{idx},'能力匹配度B维度测算'!$A$5:$A$14,0))")
        ws_m.cell(row=idx, column=13, value=f'=IF(AND(E{idx}>=65,F{idx}>=65),"Q1-高A高B(明星扩张)",IF(AND(E{idx}>=65,F{idx}<65),"Q2-高A低B(潜力补短板)",IF(AND(E{idx}<65,F{idx}>=65),"Q3-低A高B(优势现金牛)","Q4-低A低B(审慎收缩)")))')
        ws_m.cell(row=idx, column=14, value=f'=IF(AND(J{idx}>=75,OR(K{idx}<0.25,H{idx}>=6)),"[高关税/认证门禁降档]",IF(H{idx}>=10,"[超长周期认证门禁]",IF(H{idx}>=6,"[长周期认证门禁]",IF(OR(L{idx}>=0.18,K{idx}<0.25),"[高关税警示]","正常通行"))))')
        ws_m.cell(row=idx, column=15, value=f'=IF(AND(J{idx}>=75,K{idx}>=0.25,H{idx}<6),"S级-重点投入",IF(J{idx}>=60,"A级-选择性投入",IF(J{idx}>=45,"B级-维持观察","C级-暂缓/退出评估")))')
        ws_m.cell(row=idx, column=16, value=item["br_status"])

    ws_m.cell(row=15, column=1, value="均值/统计")
    ws_m.cell(row=15, column=5, value="=ROUND(AVERAGE(E5:E14),1)")
    ws_m.cell(row=15, column=6, value="=ROUND(AVERAGE(F5:F14),1)")
    ws_m.cell(row=15, column=7, value="=ROUND(AVERAGE(G5:G14),1)")
    ws_m.cell(row=15, column=10, value="=ROUND(AVERAGE(J5:J14),1)")
    style_table(ws_m, 5, 15, len(m_hdrs), int_cols={1, 8}, one_dec_cols={5, 6, 7, 10}, pct_cols={11, 12})
    for r in range(5, 15):
        ws_m.cell(row=r, column=9).number_format = "0.00"
    for c in range(1, len(m_hdrs) + 1):
        ws_m.cell(row=15, column=c).fill = SUM_FILL
        ws_m.cell(row=15, column=c).font = HDR_FONT
    wrap_all(ws_m, 4)
    autowidth(ws_m, [10, 10, 22, 9, 12, 12, 13, 11, 11, 13, 12, 11, 22, 24, 18, 26])

    # ---------- Sheet 6: 驱动因素与约束标注 ----------
    ws_d = wb.create_sheet("驱动因素与约束标注")
    write_title(ws_d, "10个跨境细分品类核心驱动因素、NOM/CE与关税约束及区域推进策略", 11)
    d_hdrs = [
        "排名", "品类ID", "品类名称", "目标区域", "最终分级", "T_adj", "价格比r", "关税率",
        "核心驱动因素", "核心约束与风险障碍", "认证/降税/巴西筹备专项动作"
    ]
    for c, h in enumerate(d_hdrs, 1):
        ws_d.cell(row=4, column=c, value=h)
    style_header(ws_d, 4, len(d_hdrs))

    for idx, item in enumerate(cat_ranked, 5):
        ws_d.cell(row=idx, column=1, value=f"='双维矩阵与分级排序'!A{idx}")
        ws_d.cell(row=idx, column=2, value=item["cat_id"])
        ws_d.cell(row=idx, column=3, value=item["name"])
        ws_d.cell(row=idx, column=4, value=item["region"])
        ws_d.cell(row=idx, column=5, value=f"='双维矩阵与分级排序'!O{idx}")
        ws_d.cell(row=idx, column=6, value=f"='双维矩阵与分级排序'!J{idx}")
        ws_d.cell(row=idx, column=7, value=f"=INDEX('市场吸引力A维度测算'!$M$5:$M$14,MATCH(B{idx},'市场吸引力A维度测算'!$A$5:$A$14,0))")
        ws_d.cell(row=idx, column=8, value=f"='双维矩阵与分级排序'!L{idx}")
        ws_d.cell(row=idx, column=9, value=item["drivers"])
        ws_d.cell(row=idx, column=10, value=item["constraints"])
        ws_d.cell(row=idx, column=11, value=f"{item['br_roadmap']}（{item['tariff_note']}）")
    style_table(ws_d, 5, 14, len(d_hdrs), int_cols={1}, one_dec_cols={6}, pct_cols={8})
    for r in range(5, 15):
        ws_d.cell(row=r, column=7).number_format = "0.0000"
    wrap_all(ws_d, 4)
    autowidth(ws_d, [8, 10, 22, 9, 17, 9, 10, 10, 36, 38, 44])

    # ---------- Sheet 7: 分级资源预算与编制方案 ----------
    ws_r = wb.create_sheet("分级资源预算与编制方案")
    write_title(ws_r, f"2026三池资源预算定量分配与备货释放门禁表（总池 $1,800,000 / ¥12,780,000 · {ASOF}）", 14)
    ws_r.cell(row=3, column=1, value="池参数：")
    ws_r.cell(row=3, column=2, value="USD/CNY=")
    ws_r.cell(row=3, column=3, value=7.10).number_format = "0.00"
    ws_r.cell(row=3, column=4, value=float(POOL1_CAP)).number_format = "#,##0.00"
    ws_r.cell(row=3, column=5, value=float(POOL2_CAP)).number_format = "#,##0.00"
    ws_r.cell(row=3, column=6, value=float(POOL3_CAP)).number_format = "#,##0.00"
    ws_r.cell(row=3, column=7, value="D3=Pool1认证池上限($260k), E3=Pool2营销池($640k), F3=Pool3备货池($900k)")

    r_hdrs = [
        "排名", "品类ID", "品类名称", "最终分级", "T_adj", "认证全额报价(USD)", "Pool1_认证预算(USD)",
        "Pool2_营销预算(USD)", "Pool3_备货预算(USD)", "备货释放门禁状态", "核定总预算(USD)",
        "核定总预算(CNY)", "专项编制(人)", "占已核定总预算比"
    ]
    for c, h in enumerate(r_hdrs, 1):
        ws_r.cell(row=4, column=c, value=h)
    style_header(ws_r, 4, len(r_hdrs))

    for idx, item in enumerate(cat_ranked, 5):
        ws_r.cell(row=idx, column=1, value=f"='双维矩阵与分级排序'!A{idx}")
        ws_r.cell(row=idx, column=2, value=item["cat_id"])
        ws_r.cell(row=idx, column=3, value=item["name"])
        ws_r.cell(row=idx, column=4, value=f"='双维矩阵与分级排序'!O{idx}")
        ws_r.cell(row=idx, column=5, value=f"='双维矩阵与分级排序'!J{idx}")
        ws_r.cell(row=idx, column=6, value=item["cert_quote_usd"])
        ws_r.cell(row=idx, column=7, value=f'=ROUND(F{idx}*IF(OR(D{idx}="S级-重点投入",D{idx}="A级-选择性投入"),1,IF(D{idx}="B级-维持观察",0.25,0)),2)')
        if idx == 5:
            # First row of sheet (Rank 1 in S-tier of 3) avoids referencing row 4 header in SUMIFS
            ws_r.cell(row=idx, column=8, value=f'=ROUND(0.6*$E$3*E{idx}/SUMIFS($E$5:$E$14,$D$5:$D$14,D{idx}),0)')
            ws_r.cell(row=idx, column=9, value=f'=ROUND(0.65*$F$3*E{idx}/SUMIFS($E$5:$E$14,$D$5:$D$14,D{idx}),0)')
        else:
            prev = idx - 1
            ws_r.cell(row=idx, column=8, value=(
                f'=IF(D{idx}="C级-暂缓/退出评估",0,'
                f'IF(COUNTIFS($D$5:$D{idx},D{idx})=COUNTIF($D$5:$D$14,D{idx}),'
                f'IF(D{idx}="S级-重点投入",0.6*$E$3,IF(D{idx}="A级-选择性投入",0.32*$E$3,0.08*$E$3))-SUMIFS($H$5:$H{prev},$D$5:$D{prev},D{idx}),'
                f'ROUND(IF(D{idx}="S级-重点投入",0.6*$E$3,IF(D{idx}="A级-选择性投入",0.32*$E$3,0.08*$E$3))*E{idx}/SUMIFS($E$5:$E$14,$D$5:$D$14,D{idx}),0)))'
            ))
            ws_r.cell(row=idx, column=9, value=(
                f'=IF(D{idx}="C级-暂缓/退出评估",0,'
                f'IF(COUNTIFS($D$5:$D{idx},D{idx})=COUNTIF($D$5:$D$14,D{idx}),'
                f'IF(D{idx}="S级-重点投入",0.65*$F$3,IF(D{idx}="A级-选择性投入",0.30*$F$3,0.05*$F$3))-SUMIFS($I$5:$I{prev},$D$5:$D{prev},D{idx}),'
                f'ROUND(IF(D{idx}="S级-重点投入",0.65*$F$3,IF(D{idx}="A级-选择性投入",0.30*$F$3,0.05*$F$3))*E{idx}/SUMIFS($E$5:$E$14,$D$5:$D$14,D{idx}),0)))'
            ))
        ws_r.cell(row=idx, column=10, value=(
            f'=IF(D{idx}="C级-暂缓/退出评估","不批新增·90天清库回笼",'
            f'IF(\'双维矩阵与分级排序\'!H{idx}>=6,"冻结·待认证通过后释放",'
            f'IF(OR(\'双维矩阵与分级排序\'!L{idx}>=0.18,\'双维矩阵与分级排序\'!K{idx}<0.25),"条件释放·需降税/试销核验","立即释放可备货")))'
        ))
        ws_r.cell(row=idx, column=11, value=f"=G{idx}+H{idx}+I{idx}")
        ws_r.cell(row=idx, column=12, value=f"=ROUND(K{idx}*$C$3,2)")
        ws_r.cell(row=idx, column=13, value=f'=IF(D{idx}="S级-重点投入",2,IF(D{idx}="A级-选择性投入",1,IF(D{idx}="B级-维持观察",0.5,0)))')
        ws_r.cell(row=idx, column=14, value=f"=K{idx}/$K$15")

    ws_r.cell(row=15, column=1, value="已核定合计")
    ws_r.cell(row=15, column=6, value="=SUM(F5:F14)")
    ws_r.cell(row=15, column=7, value="=SUM(G5:G14)")
    ws_r.cell(row=15, column=8, value="=SUM(H5:H14)")
    ws_r.cell(row=15, column=9, value="=SUM(I5:I14)")
    ws_r.cell(row=15, column=11, value="=SUM(K5:K14)")
    ws_r.cell(row=15, column=12, value="=SUM(L5:L14)")
    ws_r.cell(row=15, column=13, value="=SUM(M5:M14)")
    ws_r.cell(row=15, column=14, value="=SUM(N5:N14)")

    # Reconciliation block rows 17..22
    ws_r.cell(row=17, column=1, value="全盘预算与编制闭环核对").font = HDR_FONT
    recon_hdr = ["核对项目", "USD金额", "CNY金额(7.10)", "专项编制(人)", "说明"]
    for c, h in enumerate(recon_hdr, 1):
        ws_r.cell(row=18, column=c, value=h)
    style_header(ws_r, 18, 5)
    recon_rows = [
        ("10品类已核定投入合计", "=K15", "=L15", "=M15", "S级+A级+B级核定投入（C级为0）"),
        ("Pool1认证池机动储备(未分配余额)", "=D3-G15", "=ROUND((D3-G15)*C3,2)", CENTRAL_COMPLIANCE_HC, "用于巴西ANVISA/INMETRO机动攻坚与中台3名合规编制"),
        ("2026跨境战略资源总池闭环", "=B19+B20", "=C19+C20", "=D19+D20", "精确等于$1,800,000.00（¥12,780,000.00）及14名编制"),
    ]
    for i, rr in enumerate(recon_rows, 19):
        for c, v in enumerate(rr, 1):
            ws_r.cell(row=i, column=c, value=v)

    style_table(ws_r, 5, 15, len(r_hdrs), num_cols={6, 7, 8, 9, 11, 12}, int_cols={1}, one_dec_cols={5, 13}, pct_cols={14})
    style_table(ws_r, 19, 21, 5, num_cols={2, 3}, one_dec_cols={4})
    for c in range(1, len(r_hdrs) + 1):
        ws_r.cell(row=15, column=c).fill = SUM_FILL
        ws_r.cell(row=15, column=c).font = HDR_FONT
    for c in range(1, 6):
        ws_r.cell(row=21, column=c).fill = SUM_FILL
        ws_r.cell(row=21, column=c).font = HDR_FONT
    wrap_all(ws_r, 4)
    autowidth(ws_r, [8, 10, 22, 17, 9, 15, 16, 16, 16, 26, 16, 17, 12, 14])

    # ---------- Sheet 1: 执行摘要与核心指标 (全部引用明细 Sheet 公式) ----------
    write_title(ws_exec, f"棉朵BloomBaby · 2026拉美与欧洲跨境品类增长机会评估执行摘要（{ASOF}）", 7)
    ws_exec.cell(row=2, column=1, value="口径：USD主核算（USD/CNY=7.10，EUR/CNY=7.80，MXN/CNY=0.41）| 评估对象：EU 5品类+LATAM 5品类（30个SKU）")
    kpi_hdrs = ["指标维度", "指标名称", "主口径数值", "补充对照/占比", "口径说明"]
    for c, h in enumerate(kpi_hdrs, 1):
        ws_exec.cell(row=4, column=c, value=h)
    style_header(ws_exec, 4, 5)
    kpis = [
        ("评估范围", "新兴细分品类数 / SKU总数", "=COUNTA('双维矩阵与分级排序'!B5:B14)", "='能力匹配度B维度测算'!D15", "主口径=10个品类，补充=30个SKU（EU 5 / LATAM 5）"),
        ("市场与经营基线", "2025可及市场SAM(USD M) / 我方GMV(USD)", "='市场吸引力A维度测算'!E15", "='能力匹配度B维度测算'!F15", "SAM合计与30SKU聚合2025_GMV（CNY=7.10折算）"),
        ("关税侵蚀测算", "全盘关税总成本(USD) / 落地净毛利率", "='能力匹配度B维度测算'!K15", "='能力匹配度B维度测算'!M15", "关税成本显式扣减后加权净毛利率"),
        ("双维均值", "市场吸引力A均值 / 能力匹配度B均值", "='双维矩阵与分级排序'!E15", "='双维矩阵与分级排序'!F15", "调整后综合分T_adj均值见Sheet5"),
        ("预算闭环", "10品类已核定总预算(USD / CNY)", "='分级资源预算与编制方案'!K15", "='分级资源预算与编制方案'!L15", "另含认证机动储备$92,000（总池$1,800,000）"),
        ("备货释放状态", "立即释放备货额度(USD) / 条件+冻结(USD)",
         "=SUMIFS('分级资源预算与编制方案'!I5:I14,'分级资源预算与编制方案'!J5:J14,\"立即释放可备货\")",
         "=SUM('分级资源预算与编制方案'!I5:I14)-C10",
         "门禁严格拦截长认证周期与高关税风险品类的提前压货"),
    ]
    for i, k in enumerate(kpis, 5):
        for c, v in enumerate(k, 1):
            ws_exec.cell(row=i, column=c, value=v)
    style_table(ws_exec, 5, 10, 5)
    ws_exec.cell(row=5, column=3).number_format = "#,##0"
    ws_exec.cell(row=5, column=4).number_format = "#,##0"
    ws_exec.cell(row=6, column=3).number_format = "#,##0.0"
    ws_exec.cell(row=6, column=4).number_format = "#,##0.00"
    ws_exec.cell(row=7, column=3).number_format = "#,##0.00"
    ws_exec.cell(row=7, column=4).number_format = "0.00%"
    ws_exec.cell(row=8, column=3).number_format = "0.0"
    ws_exec.cell(row=8, column=4).number_format = "0.0"
    ws_exec.cell(row=9, column=3).number_format = "#,##0.00"
    ws_exec.cell(row=9, column=4).number_format = "#,##0.00"
    ws_exec.cell(row=10, column=3).number_format = "#,##0.00"
    ws_exec.cell(row=10, column=4).number_format = "#,##0.00"

    # Tier breakdown (rows 12..18)
    ws_exec.cell(row=12, column=1, value="一、四档机会分级汇总").font = HDR_FONT
    tier_names = ["S级-重点投入", "A级-选择性投入", "B级-维持观察", "C级-暂缓/退出评估"]
    t_hdrs = ["机会分级", "品类数", "均值T_adj", "Pool1认证(USD)", "Pool2营销(USD)", "Pool3备货(USD)", "核定总预算(USD)"]
    for c, h in enumerate(t_hdrs, 1):
        ws_exec.cell(row=13, column=c, value=h)
    style_header(ws_exec, 13, 7)
    for i, tn in enumerate(tier_names, 14):
        ws_exec.cell(row=i, column=1, value=tn)
        ws_exec.cell(row=i, column=2, value=f"=COUNTIF('分级资源预算与编制方案'!$D$5:$D$14,A{i})")
        ws_exec.cell(row=i, column=3, value=f"=ROUND(AVERAGEIFS('分级资源预算与编制方案'!$E$5:$E$14,'分级资源预算与编制方案'!$D$5:$D$14,A{i}),1)")
        ws_exec.cell(row=i, column=4, value=f"=SUMIFS('分级资源预算与编制方案'!$G$5:$G$14,'分级资源预算与编制方案'!$D$5:$D$14,A{i})")
        ws_exec.cell(row=i, column=5, value=f"=SUMIFS('分级资源预算与编制方案'!$H$5:$H$14,'分级资源预算与编制方案'!$D$5:$D$14,A{i})")
        ws_exec.cell(row=i, column=6, value=f"=SUMIFS('分级资源预算与编制方案'!$I$5:$I$14,'分级资源预算与编制方案'!$D$5:$D$14,A{i})")
        ws_exec.cell(row=i, column=7, value=f"=SUMIFS('分级资源预算与编制方案'!$K$5:$K$14,'分级资源预算与编制方案'!$D$5:$D$14,A{i})")
    ws_exec.cell(row=18, column=1, value="核定合计")
    ws_exec.cell(row=18, column=2, value="=SUM(B14:B17)")
    ws_exec.cell(row=18, column=3, value="='双维矩阵与分级排序'!J15")
    ws_exec.cell(row=18, column=4, value="=SUM(D14:D17)")
    ws_exec.cell(row=18, column=5, value="=SUM(E14:E17)")
    ws_exec.cell(row=18, column=6, value="=SUM(F14:F17)")
    ws_exec.cell(row=18, column=7, value="=SUM(G14:G17)")
    style_table(ws_exec, 14, 18, 7, int_cols={2}, one_dec_cols={3}, num_cols={4, 5, 6, 7})
    for c in range(1, 8):
        ws_exec.cell(row=18, column=c).fill = SUM_FILL
        ws_exec.cell(row=18, column=c).font = HDR_FONT

    # Region breakdown (rows 20..24) — referencing Sheet4 (for GMV/Tariff/LGP) & Sheet5 (for scores/counts)
    ws_exec.cell(row=20, column=1, value="二、欧洲(EU) vs 拉美(LATAM) 区域对比汇总").font = HDR_FONT
    reg_hdrs = ["目标区域", "品类数", "2025_SAM(USD M)", "2025_GMV(USD)", "关税成本(USD)", "落地净毛利率", "均值T_adj"]
    for c, h in enumerate(reg_hdrs, 1):
        ws_exec.cell(row=21, column=c, value=h)
    style_header(ws_exec, 21, 7)
    for i, rn in enumerate(["EU", "LATAM"], 22):
        ws_exec.cell(row=i, column=1, value=rn)
        ws_exec.cell(row=i, column=2, value=f"=COUNTIF('双维矩阵与分级排序'!$D$5:$D$14,A{i})")
        ws_exec.cell(row=i, column=3, value=f"=SUMIFS('市场吸引力A维度测算'!$E$5:$E$14,'市场吸引力A维度测算'!$C$5:$C$14,A{i})")
        ws_exec.cell(row=i, column=4, value=f"=SUMIFS('能力匹配度B维度测算'!$F$5:$F$14,'能力匹配度B维度测算'!$C$5:$C$14,A{i})")
        ws_exec.cell(row=i, column=5, value=f"=SUMIFS('能力匹配度B维度测算'!$K$5:$K$14,'能力匹配度B维度测算'!$C$5:$C$14,A{i})")
        ws_exec.cell(row=i, column=6, value=f"=SUMIFS('能力匹配度B维度测算'!$L$5:$L$14,'能力匹配度B维度测算'!$C$5:$C$14,A{i})/D{i}")
        ws_exec.cell(row=i, column=7, value=f"=ROUND(AVERAGEIFS('双维矩阵与分级排序'!$J$5:$J$14,'双维矩阵与分级排序'!$D$5:$D$14,A{i}),1)")
    ws_exec.cell(row=24, column=1, value="全盘合计/均值")
    ws_exec.cell(row=24, column=2, value="=SUM(B22:B23)")
    ws_exec.cell(row=24, column=3, value="=SUM(C22:C23)")
    ws_exec.cell(row=24, column=4, value="=SUM(D22:D23)")
    ws_exec.cell(row=24, column=5, value="=SUM(E22:E23)")
    ws_exec.cell(row=24, column=6, value="='能力匹配度B维度测算'!M15")
    ws_exec.cell(row=24, column=7, value="='双维矩阵与分级排序'!J15")
    style_table(ws_exec, 22, 24, 7, int_cols={2}, num_cols={3, 4, 5}, pct_cols={6}, one_dec_cols={7})
    ws_exec.cell(row=22, column=3).number_format = "#,##0.0"
    ws_exec.cell(row=23, column=3).number_format = "#,##0.0"
    ws_exec.cell(row=24, column=3).number_format = "#,##0.0"
    for c in range(1, 8):
        ws_exec.cell(row=24, column=c).fill = SUM_FILL
        ws_exec.cell(row=24, column=c).font = HDR_FONT

    # Quadrant breakdown (rows 26..32)
    ws_exec.cell(row=26, column=1, value="三、双维矩阵四象限分布汇总").font = HDR_FONT
    q_hdrs = ["双维象限", "品类数", "均值A", "均值B", "均值T_adj", "定位与策略方向"]
    for c, h in enumerate(q_hdrs, 1):
        ws_exec.cell(row=27, column=c, value=h)
    style_header(ws_exec, 27, 6)
    quad_info = [
        ("Q1-高A高B(明星扩张)", "高增长+强能力：主力扩张池，高关税与长认证品类须先过门禁"),
        ("Q2-高A低B(潜力补短板)", "市场优质但受周转/供应链/长医疗认证拖累：先补短板或预研"),
        ("Q3-低A高B(优势现金牛)", "高毛利快周转强供应链：稳健收割利润与独立站订阅复购"),
        ("Q4-低A低B(审慎收缩)", "价格错位或负增长滞销：暂停扩张，降本改款或90天清库退出"),
    ]
    for i, (qn, qdesc) in enumerate(quad_info, 28):
        ws_exec.cell(row=i, column=1, value=qn)
        ws_exec.cell(row=i, column=2, value=f"=COUNTIF('双维矩阵与分级排序'!$M$5:$M$14,A{i})")
        ws_exec.cell(row=i, column=3, value=f"=ROUND(AVERAGEIFS('双维矩阵与分级排序'!$E$5:$E$14,'双维矩阵与分级排序'!$M$5:$M$14,A{i}),1)")
        ws_exec.cell(row=i, column=4, value=f"=ROUND(AVERAGEIFS('双维矩阵与分级排序'!$F$5:$F$14,'双维矩阵与分级排序'!$M$5:$M$14,A{i}),1)")
        ws_exec.cell(row=i, column=5, value=f"=ROUND(AVERAGEIFS('双维矩阵与分级排序'!$J$5:$J$14,'双维矩阵与分级排序'!$M$5:$M$14,A{i}),1)")
        ws_exec.cell(row=i, column=6, value=qdesc)
    style_table(ws_exec, 28, 31, 6, int_cols={2}, one_dec_cols={3, 4, 5})
    wrap_all(ws_exec, 4)
    autowidth(ws_exec, [24, 28, 18, 18, 18, 18, 22])

    dlv_path = os.path.join(DEL, "拉美与欧洲跨境品类增长机会评估报告.xlsx")
    wb.save(dlv_path)
    return dlv_path


# ============ 9. 生成 stats.json 并执行回读与守恒校验 ============
build_att01()
build_att02()
build_att03()
build_att04()
build_att05()
dlv_path = build_deliverable()

# 全盘汇聚统计
total_gmv24 = float(sum(Decimal(str(x["gmv_2024_usd"])) for x in cat_ranked))
total_gmv25 = float(sum(Decimal(str(x["gmv_2025_usd"])) for x in cat_ranked))
total_sam = float(sum(Decimal(str(x["sam_m"])) for x in cat_ranked))
total_pre_gp = float(sum(Decimal(str(x["pre_tariff_gp_usd"])) for x in cat_ranked))
total_tar_cost = float(sum(Decimal(str(x["tariff_cost_usd"])) for x in cat_ranked))
total_lgp = float(sum(Decimal(str(x["landed_gp_usd"])) for x in cat_ranked))
total_qty25 = sum(x["qty_2025"] for x in cat_ranked)
overall_yoy = float(((Decimal(str(total_gmv25)) - Decimal(str(total_gmv24))) / Decimal(str(total_gmv24)) * Decimal("100")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
overall_pre_gm = float((Decimal(str(total_pre_gp)) / Decimal(str(total_gmv25)) * Decimal("100")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
overall_lgm = float((Decimal(str(total_lgp)) / Decimal(str(total_gmv25)) * Decimal("100")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
overall_share_pct = float((Decimal(str(total_gmv25)) / (Decimal(str(total_sam)) * Decimal("1000000")) * Decimal("100")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))

avg_a = float(d1(sum(Decimal(str(x["score_A"])) for x in cat_ranked) / Decimal("10")))
avg_b = float(d1(sum(Decimal(str(x["score_B"])) for x in cat_ranked) / Decimal("10")))
avg_t_raw = float(d1(sum(Decimal(str(x["T_raw"])) for x in cat_ranked) / Decimal("10")))
avg_t_adj = float(d1(sum(Decimal(str(x["T_adj"])) for x in cat_ranked) / Decimal("10")))

alloc_p1 = float(sum(Decimal(str(x["pool1_cert_usd"])) for x in cat_ranked))
alloc_p2 = float(sum(Decimal(str(x["pool2_mkt_usd"])) for x in cat_ranked))
alloc_p3 = float(sum(Decimal(str(x["pool3_stock_usd"])) for x in cat_ranked))
alloc_tot_usd = float(sum(Decimal(str(x["total_budget_usd"])) for x in cat_ranked))
alloc_tot_cny = float(sum(Decimal(str(x["total_budget_cny"])) for x in cat_ranked))
p1_reserve_usd = float(POOL1_CAP - Decimal(str(alloc_p1)))
p1_reserve_cny = usd_to_cny(p1_reserve_usd)

stock_rel = defaultdict(Decimal)
for x in cat_ranked:
    stock_rel[x["stock_release_status"]] += Decimal(str(x["pool3_stock_usd"]))

tier_summary = {}
for tn in ["S级-重点投入", "A级-选择性投入", "B级-维持观察", "C级-暂缓/退出评估"]:
    items = [x for x in cat_ranked if x["tier"] == tn]
    t_usd = float(sum(Decimal(str(x["total_budget_usd"])) for x in items))
    t_cny = float(sum(Decimal(str(x["total_budget_cny"])) for x in items))
    tier_summary[tn] = {
        "count": len(items),
        "cat_ids": [x["cat_id"] for x in items],
        "gmv_2025_usd": float(sum(Decimal(str(x["gmv_2025_usd"])) for x in items)),
        "avg_T_adj": float(d1(sum(Decimal(str(x["T_adj"])) for x in items) / Decimal(len(items)))),
        "pool1_usd": float(sum(Decimal(str(x["pool1_cert_usd"])) for x in items)),
        "pool2_usd": float(sum(Decimal(str(x["pool2_mkt_usd"])) for x in items)),
        "pool3_usd": float(sum(Decimal(str(x["pool3_stock_usd"])) for x in items)),
        "total_usd": t_usd,
        "total_cny": t_cny,
        "headcount": sum(x["headcount_alloc"] for x in items),
    }

region_summary = {}
for rg in ["EU", "LATAM"]:
    items = [x for x in cat_ranked if x["region"] == rg]
    rg_gmv25 = sum(Decimal(str(x["gmv_2025_usd"])) for x in items)
    rg_lgp = sum(Decimal(str(x["landed_gp_usd"])) for x in items)
    rg_tar = sum(Decimal(str(x["tariff_cost_usd"])) for x in items)
    rg_usd = float(sum(Decimal(str(x["total_budget_usd"])) for x in items))
    rg_cny = float(sum(Decimal(str(x["total_budget_cny"])) for x in items))
    region_summary[rg] = {
        "count": len(items),
        "cat_ids": [x["cat_id"] for x in items],
        "sam_m": float(sum(Decimal(str(x["sam_m"])) for x in items)),
        "gmv_2025_usd": float(rg_gmv25),
        "tariff_cost_usd": float(rg_tar),
        "landed_gp_usd": float(rg_lgp),
        "landed_gm_pct": float((rg_lgp / rg_gmv25 * Decimal("100")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)),
        "avg_A": float(d1(sum(Decimal(str(x["score_A"])) for x in items) / Decimal(len(items)))),
        "avg_B": float(d1(sum(Decimal(str(x["score_B"])) for x in items) / Decimal(len(items)))),
        "avg_T_adj": float(d1(sum(Decimal(str(x["T_adj"])) for x in items) / Decimal(len(items)))),
        "budget_usd": rg_usd,
        "budget_cny": rg_cny,
    }

quad_summary = {}
for qn in ["Q1-高A高B(明星扩张)", "Q2-高A低B(潜力补短板)", "Q3-低A高B(优势现金牛)", "Q4-低A低B(审慎收缩)"]:
    items = [x for x in cat_ranked if x["quadrant"] == qn]
    quad_summary[qn] = {
        "count": len(items),
        "cat_ids": [x["cat_id"] for x in items],
        "avg_A": float(d1(sum(Decimal(str(x["score_A"])) for x in items) / Decimal(len(items)))),
        "avg_B": float(d1(sum(Decimal(str(x["score_B"])) for x in items) / Decimal(len(items)))),
        "avg_T_adj": float(d1(sum(Decimal(str(x["T_adj"])) for x in items) / Decimal(len(items)))),
    }

stats = {
    "tid": TID,
    "asof": ASOF,
    "fx": {"USD_CNY": 7.10, "EUR_CNY": 7.80, "MXN_CNY": 0.41},
    "scale": {
        "category_count": len(cat_ranked),
        "eu_count": region_summary["EU"]["count"],
        "latam_count": region_summary["LATAM"]["count"],
        "sku_count": len(sku_rows_calc),
        "total_qty_2025": total_qty25,
        "total_sam_usd_m": total_sam,
        "total_gmv_2024_usd": total_gmv24,
        "total_gmv_2025_usd": total_gmv25,
        "total_gmv_2025_cny": usd_to_cny(total_gmv25),
        "overall_yoy_pct": overall_yoy,
        "overall_share_pct": overall_share_pct,
        "total_pre_tariff_gp_usd": total_pre_gp,
        "overall_pre_tariff_gm_pct": overall_pre_gm,
        "total_tariff_cost_usd": total_tar_cost,
        "total_tariff_cost_cny": usd_to_cny(total_tar_cost),
        "total_landed_gp_usd": total_lgp,
        "overall_landed_gm_pct": overall_lgm,
    },
    "scores_mean": {"A": avg_a, "B": avg_b, "T_raw": avg_t_raw, "T_adj": avg_t_adj},
    "tiers": tier_summary,
    "regions": region_summary,
    "quadrants": quad_summary,
    "edge_cases": {
        "s1_capped_100": [x["cat_id"] for x in cat_ranked if x["S1"] == 100.0],
        "s3_zero_overpriced": [x["cat_id"] for x in cat_ranked if x["S3"] == 0.0],
        "s3_underpriced": [x["cat_id"] for x in cat_ranked if x["r_price_ratio"] < 0.85],
        "s3_mild_overpriced": [x["cat_id"] for x in cat_ranked if 1.25 < x["r_price_ratio"] <= 2.0],
        "tariff_gate_downgraded": [x["cat_id"] for x in cat_ranked if "降档" in x["gate_label"]],
        "high_tariff_warn": [x["cat_id"] for x in cat_ranked if x["tariff_rate"] >= 0.18 or x["landed_gm_pct"] < 25.0],
        "long_cert_gate_6m": [x["cat_id"] for x in cat_ranked if x["rem_cert_months"] >= 6],
        "ultra_cert_gate_10m": [x["cat_id"] for x in cat_ranked if x["rem_cert_months"] >= 10],
        "zero_cert_wait": [x["cat_id"] for x in cat_ranked if x["rem_cert_months"] == 0],
    },
    "budgets": {
        "strategic_pool_cap_usd": float(TOTAL_STRATEGIC_POOL),
        "strategic_pool_cap_cny": usd_to_cny(TOTAL_STRATEGIC_POOL),
        "pool1_cap_usd": float(POOL1_CAP),
        "pool1_allocated_usd": alloc_p1,
        "pool1_allocated_cny": usd_to_cny(alloc_p1),
        "pool1_reserve_usd": p1_reserve_usd,
        "pool1_reserve_cny": p1_reserve_cny,
        "pool2_allocated_usd": alloc_p2,
        "pool2_allocated_cny": usd_to_cny(alloc_p2),
        "pool3_allocated_usd": alloc_p3,
        "pool3_allocated_cny": usd_to_cny(alloc_p3),
        "total_allocated_usd": alloc_tot_usd,
        "total_allocated_cny": alloc_tot_cny,
        "stock_release_breakdown_usd": {k: float(d2(v)) for k, v in stock_rel.items()},
        "headcount_total": HEADCOUNT_POOL,
        "headcount_category_assigned": sum(x["headcount_alloc"] for x in cat_ranked),
        "headcount_central_compliance": CENTRAL_COMPLIANCE_HC,
    },
    "categories_ranked": cat_ranked,
}

with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2)

# 回读验证所有 6 个 xlsx 存在且 >= 3000B，且无遗留错误公式/缺失Sheet
files_check = sorted([os.path.join(ATT, fn) for fn in os.listdir(ATT) if fn.endswith(".xlsx")]) + [dlv_path]
assert len(files_check) == 6
for p in files_check:
    sz = os.path.getsize(p)
    assert sz >= 3000, f"File too small ({sz}B): {p}"
    wb_chk = openpyxl.load_workbook(p, data_only=False)
    print(f"OK {os.path.basename(p)}: {sz}B, sheets={wb_chk.sheetnames}")

assert len(cat_ranked) == 10
assert sum(v["count"] for v in tier_summary.values()) == 10
assert sum(v["count"] for v in quad_summary.values()) == 10
assert abs(alloc_p1 + p1_reserve_usd - float(POOL1_CAP)) < 0.01
assert abs(alloc_tot_usd + p1_reserve_usd - float(TOTAL_STRATEGIC_POOL)) < 0.01
print(f"STATS SUMMARY: GMV25=${total_gmv25:,.2f} (¥{usd_to_cny(total_gmv25):,.2f}) | SAM=${total_sam:.1f}M | Share={overall_share_pct:.2f}% | Tariff=${total_tar_cost:,.2f} | LGM={overall_lgm:.2f}%")
print(f"TIERS: S={tier_summary['S级-重点投入']['count']} A={tier_summary['A级-选择性投入']['count']} B={tier_summary['B级-维持观察']['count']} C={tier_summary['C级-暂缓/退出评估']['count']}")
print(f"BUDGETS: Alloc=${alloc_tot_usd:,.2f} (¥{alloc_tot_cny:,.2f}) + Reserve=${p1_reserve_usd:,.2f} = ${alloc_tot_usd+p1_reserve_usd:,.2f}")
