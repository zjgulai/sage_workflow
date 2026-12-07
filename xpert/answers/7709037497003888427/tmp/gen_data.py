#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
wave_41 T4 (7709037497003888427) - 交易异常处理工作流 / 匹配订单处理规则
棉朵BloomBaby 圣诞季（2025-12-22 18:00 CET 快照）欧洲站(EUR)与墨西哥站(MXN) 40笔待分流订单规则匹配
生成 5 份输入附件 xlsx + 1 份多Sheet交付物 xlsx + tmp/stats.json（全量程序化计算，零硬编码）
"""
import json
import os
import sys
from datetime import datetime, timedelta
import openpyxl

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all  # noqa: E402

PKG_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
ATT_DIR = os.path.join(PKG_DIR, "attachments")
DLV_DIR = os.path.join(PKG_DIR, "deliverables")
TMP_DIR = os.path.join(PKG_DIR, "tmp")

os.makedirs(ATT_DIR, exist_ok=True)
os.makedirs(DLV_DIR, exist_ok=True)

# 基准快照时间与汇率口径
SNAPSHOT_STR = "2025-12-22 18:00"
SNAPSHOT_DT = datetime.strptime(SNAPSHOT_STR, "%Y-%m-%d %H:%M")

FX_CNY = {"EUR": 7.80, "MXN": 0.41, "USD": 7.10}
IOSS_LIMIT_EUR = 150.00
HIGH_VALUE_CNY = 2000.00
RISK_SCORE_THRESHOLD = 80
SLA_WARN_HOURS = 4.0

# 1. 规则库 R-01 ~ R-10（按优先级 1~10 严格首匹配）
RULES = [
    ("R-01", 1, "风控拦截", "支付状态∈{未到账,拒付预警,金额不符} OR 风控评分>=80",
     "CH-RISK-HOLD", "风控拦截冻结队列", "暂不分配(HOLD)", 2, "是", "交易风控专员+支付运营",
     "冻结发货指令，2h内完成支付网关流水复核与高风险人工核验"),
    ("R-02", 2, "欧盟IOSS超限拦截", "区域=EU AND 发货模式=跨境直邮 AND 原币金额(EUR)>150.00",
     "CH-EU-DDP", "欧盟DDP商业清关/本地仓转单队列", "优先转WH-EU-DE，无现货则WH-HZ-01(DDP)", 4, "是", "欧洲关务专员",
     "拦截IOSS直邮面单，核查WH-EU-DE本地库存转仓或改走DDP商业清关补缴VAT"),
    ("R-03", 3, "墨西哥税号缺失拦截", "区域=MX AND 发货模式=跨境直邮 AND 税号状态=缺失",
     "CH-MX-TAX", "墨西哥税号补录拦截队列", "暂不分配(HOLD-TAX)", 6, "否", "西语客服专员",
     "暂扣发运，6h内通过Mercado Libre站内信/外呼联系买家补录有效RFC或CURP税号"),
    ("R-04", 4, "墨西哥NOM清关查验", "区域=MX AND 发货模式=跨境直邮 AND 含NOM管控SKU=是",
     "CH-MX-NOM", "墨西哥NOM专项清关查验通道", "WH-HZ-01(附NOM证书)", 8, "是", "拉美合规关务专员",
     "走NOM专项清关通道，随箱附合规检测报告与西语标签核验后放行"),
    ("R-05", 5, "缺货跨仓调拨", "默认仓现货判定=缺货（默认仓可用库存<订单数量）",
     "CH-INV-REALLOC", "跨境多仓调拨与拆单队列", "按备选仓优先级调拨(全网缺货标FULL-OOS)", 4, "是", "履约调度主管",
     "触发备选仓调拨指令；若全网缺货(FULL-OOS)则立即升级联系买家改发或退款"),
    ("R-06", 6, "地址异常核验", "地址校验状态∈{邮编异常,偏远岛屿/无法派送,收件信息不全}",
     "CH-ADDR-FIX", "地址人工核验与补全队列", "暂缓下发(HOLD-ADDR)", 6, "否", "区域客服专员",
     "暂缓打单，6h内核实邮编/门牌号或确认偏远岛屿附加费与改址方案"),
    ("R-07", 7, "圣诞大额/VIP加急", "金额_CNY>=2000.00 OR (客户等级=VIP AND 圣诞加急标记=是)",
     "CH-XMAS-VIP", "圣诞VIP大额加急履约通道", "默认现货仓优先波次", 4, "否", "履约调度专员",
     "纳入圣诞节前优先波次拣货，4h内完成打单交运并推送物流追踪"),
    ("R-08", 8, "欧盟IOSS常规直邮", "区域=EU AND 发货模式=跨境直邮 AND 原币金额(EUR)<=150.00",
     "CH-EU-IOSS", "欧盟IOSS直邮快线", "WH-HZ-01(IOSS税标)", 12, "否", "跨境履约专员",
     "自动匹配棉朵BloomBaby欧盟IOSS税号，12h内出库走欧线直邮快线"),
    ("R-09", 9, "墨西哥常规直邮", "区域=MX AND 发货模式=跨境直邮（已通过R-01~R-07校验）",
     "CH-MX-DIRECT", "墨西哥常规直邮专线", "WH-HZ-01", 12, "否", "跨境履约专员",
     "随附买家RFC/CURP信息走拉美常规直邮专线，12h内完成杭州仓出库"),
    ("R-10", 10, "本地仓常规放行", "发货模式=本地仓发货（未命中R-01~R-07的常规订单）",
     "CH-LOCAL-STD", "本地仓常规自动放行通道", "默认本地仓(WH-EU-FBA/WH-EU-DE/WH-MX-01)", 24, "否", "仓配自动调度",
     "自动下发本地海外仓常规波次，24h内完成出库扫描"),
]
RULE_MAP = {r[0]: r for r in RULES}

# 2. SKU 主数据与四仓库存快照（全部来自棉朵BloomBaby BRAND_BIBLE SKU族）
# 字段: sku, name, category, unit_eur, unit_mxn, nom_ctrl, eu_safety, wh_eu_fba, wh_eu_de, wh_mx_01, wh_hz_01
SKUS = [
    ("BB-1000", "轻便折叠婴儿车", "出行大件", 198.00, 3980.00, "是", "是", 28, 12, 10, 45),
    ("BB-1000-PRO", "全地形旗舰婴儿车", "出行大件", 279.00, 5600.00, "是", "是", 0, 0, 0, 0),  # 全网缺货测试SKU
    ("CS-200", "提篮式婴儿安全座椅", "出行大件", 168.00, 3450.00, "是", "是", 18, 8, 0, 30),   # WH-MX-01缺货
    ("MB-300", "便携婴儿安全提篮", "出行大件", 118.00, 2400.00, "是", "是", 20, 0, 12, 35),   # WH-EU-DE缺货
    ("NB-DB01", "棉柔透气纸尿裤礼盒", "日常耗材", 42.00, 860.00, "否", "否", 120, 80, 95, 300),
    ("FW-80", "纯水婴儿手口湿巾12包", "日常耗材", 26.00, 520.00, "否", "否", 150, 90, 110, 400),
    ("BF-150", "防胀气PPSU奶瓶套装", "喂养器具", 34.00, 690.00, "否", "否", 95, 60, 70, 220),
    ("FM-02", "智能蒸搅一体辅食机", "喂养小电", 89.00, 1850.00, "是", "是", 35, 16, 22, 85),
    ("SC-250", "重力球吸管学饮杯", "喂养器具", 24.00, 490.00, "否", "否", 110, 75, 85, 260),
    ("BS-4", "有机棉婴儿床品四件套", "婴童家居", 68.00, 1390.00, "否", "否", 0, 18, 25, 90),  # WH-EU-FBA缺货
    ("CM-90", "护脊透气婴儿床垫", "婴童家居", 96.00, 1980.00, "否", "否", 24, 14, 15, 50),
    ("MP-60", "防水竹纤维隔尿垫2条装", "婴童家居", 30.00, 610.00, "否", "否", 85, 50, 60, 190),
    ("BS-300", "二类婴儿洗发沐浴露", "婴童洗护", 28.00, 580.00, "是", "否", 70, 45, 55, 160),
    ("CM-50", "氧化锌护臀膏双支装", "婴童洗护", 32.00, 650.00, "否", "否", 90, 55, 65, 200),
    ("TK-100", "蒙氏早教实木积木盒", "益智玩具", 50.00, 1020.00, "是", "否", 60, 32, 40, 140),
    ("SW-60", "婴儿感官触觉球礼盒", "益智玩具", 36.00, 740.00, "否", "否", 80, 48, 52, 175),
]
SKU_MAP = {s[0]: s for s in SKUS}

# 3. 40 笔待分流订单（25 笔 EU + 15 笔 MX）
# 字段: oid, region, channel, country, order_time_cet, ship_mode, default_wh, sku, qty, currency, amount_orig,
#       pay_status, risk_score, tax_status, addr_status, tier, xmas_urgent, note
ORDERS_RAW = [
    # --- 欧洲站 25 笔 (EUR) ---
    # R-01 风控拦截（含多规则冲突与评分80精确边界）
    ("EU-202512-001", "EU", "Shopify EU", "DE", "2025-12-22 15:20", "跨境直邮", "WH-HZ-01", "BB-1000", 1, "EUR", 198.00,
     "拒付预警", 86, "有效IOSS", "正常", "普通", "否", "高风险卡段+IOSS超€150，R-01压制R-02"),
    ("EU-202512-002", "EU", "Amazon EU (DE)", "DE", "2025-12-22 16:40", "本地仓发货", "WH-EU-FBA", "CS-200", 2, "EUR", 336.00,
     "已支付", 80, "有效VAT", "正常", "VIP", "是", "风控评分恰=80边界+大额VIP加急，R-01压制R-07"),
    ("EU-202512-003", "EU", "Shopify EU", "FR", "2025-12-22 14:10", "跨境直邮", "WH-HZ-01", "FM-02", 1, "EUR", 89.00,
     "金额不符", 45, "有效IOSS", "邮编异常", "普通", "否", "支付金额差€10+邮编异常，R-01压制R-06/R-08"),

    # R-02 欧盟 IOSS > €150 超限拦截（含 €150.50 边界 & 与地址/大额冲突 & WH-EU-DE有/无现货分流）
    ("EU-202512-004", "EU", "Shopify EU", "DE", "2025-12-22 13:30", "跨境直邮", "WH-HZ-01", "BB-1000", 1, "EUR", 198.00,
     "已支付", 32, "有效IOSS", "正常", "普通", "否", "直邮€198>€150，WH-EU-DE有现货可转本地发"),
    ("EU-202512-005", "EU", "Shopify EU", "NL", "2025-12-22 15:00", "跨境直邮", "WH-HZ-01", "CS-200", 2, "EUR", 336.00,
     "已支付", 28, "有效IOSS", "正常", "VIP", "是", "直邮€336>€150且CNY>=2000+VIP加急，R-02压制R-07"),
    ("EU-202512-006", "EU", "Shopify EU", "ES", "2025-12-22 16:10", "跨境直邮", "WH-HZ-01", "MB-300", 2, "EUR", 236.00,
     "已支付", 25, "有效IOSS", "偏远岛屿/无法派送", "普通", "否", "直邮€236>€150+偏远岛屿地址，WH-EU-DE无货走DDP，R-02压制R-06"),
    ("EU-202512-007", "EU", "Shopify EU", "IT", "2025-12-22 17:00", "跨境直邮", "WH-HZ-01", "FM-02", 2, "EUR", 150.50,
     "已支付", 19, "有效IOSS", "正常", "普通", "否", "IOSS超限精确边界€150.50>€150.00（含促销折后价），WH-EU-DE有现货"),

    # R-05 缺货跨仓调拨（含全网缺货 FULL-OOS 与跨仓调拨）
    ("EU-202512-008", "EU", "Amazon EU (DE)", "DE", "2025-12-22 13:00", "本地仓发货", "WH-EU-FBA", "BS-4", 2, "EUR", 136.00,
     "已支付", 15, "有效VAT", "正常", "VIP", "是", "WH-EU-FBA缺货+VIP加急，调拨至WH-EU-DE，R-05压制R-07"),
    ("EU-202512-009", "EU", "Shopify EU", "DE", "2025-12-22 14:30", "本地仓发货", "WH-EU-DE", "MB-300", 1, "EUR", 118.00,
     "已支付", 20, "有效VAT", "正常", "普通", "否", "WH-EU-DE缺货，调拨至WH-EU-FBA"),
    ("EU-202512-010", "EU", "Amazon EU (FR)", "FR", "2025-12-22 15:15", "本地仓发货", "WH-EU-FBA", "BB-1000-PRO", 1, "EUR", 279.00,
     "已支付", 18, "有效VAT", "正常", "VIP", "是", "全网四仓均0库存(FULL-OOS)+大额VIP，R-05压制R-07"),

    # R-06 地址异常核验
    ("EU-202512-011", "EU", "Shopify EU", "FR", "2025-12-22 11:00", "跨境直邮", "WH-HZ-01", "NB-DB01", 3, "EUR", 126.00,
     "已支付", 22, "有效IOSS", "邮编异常", "普通", "否", "法国5位邮编缺失，R-06压制R-08"),
    ("EU-202512-012", "EU", "Amazon EU (FR)", "FR", "2025-12-22 13:45", "本地仓发货", "WH-EU-FBA", "CM-90", 3, "EUR", 288.00,
     "已支付", 30, "有效VAT", "偏远岛屿/无法派送", "VIP", "是", "科西嘉岛派送异常+大额VIP，R-06压制R-07"),
    ("EU-202512-013", "EU", "Shopify EU", "ES", "2025-12-22 16:20", "本地仓发货", "WH-EU-DE", "TK-100", 2, "EUR", 100.00,
     "已支付", 14, "有效VAT", "收件信息不全", "普通", "否", "缺少门牌号与联系电话，R-06压制R-10"),

    # R-07 圣诞大额/VIP加急（含风控79不触发R-01边界、本地仓>€150不触发R-02边界）
    ("EU-202512-014", "EU", "Amazon EU (DE)", "DE", "2025-12-22 13:10", "本地仓发货", "WH-EU-FBA", "BB-1000", 2, "EUR", 396.00,
     "已支付", 79, "有效VAT", "正常", "普通", "否", "风控评分=79(<80不触发R-01)+本地仓€396=¥3088.80>=¥2000，命中R-07"),
    ("EU-202512-015", "EU", "Amazon EU (FR)", "FR", "2025-12-22 15:40", "本地仓发货", "WH-EU-FBA", "CS-200", 2, "EUR", 336.00,
     "已支付", 12, "有效VAT", "正常", "普通", "否", "本地仓大额€336=¥2620.80>=¥2000，不触发R-02，命中R-07"),
    ("EU-202512-016", "EU", "Shopify EU", "DE", "2025-12-22 16:50", "跨境直邮", "WH-HZ-01", "BF-150", 3, "EUR", 102.00,
     "已支付", 16, "有效IOSS", "正常", "VIP", "是", "VIP+圣诞加急且直邮<=€150，R-07压制R-08"),
    ("EU-202512-017", "EU", "Shopify EU", "NL", "2025-12-22 17:15", "本地仓发货", "WH-EU-DE", "FM-02", 1, "EUR", 89.00,
     "已支付", 11, "有效VAT", "正常", "VIP", "是", "VIP+圣诞加急，R-07压制R-10"),

    # R-08 欧盟 IOSS <= €150 常规直邮（含 €150.00 精确边界）
    ("EU-202512-018", "EU", "Shopify EU", "DE", "2025-12-22 05:30", "跨境直邮", "WH-HZ-01", "TK-100", 3, "EUR", 150.00,
     "已支付", 18, "有效IOSS", "正常", "普通", "否", "IOSS精确边界€150.00<=€150.00，不触发R-02，命中R-08"),
    ("EU-202512-019", "EU", "Shopify EU", "FR", "2025-12-22 08:20", "跨境直邮", "WH-HZ-01", "FW-80", 4, "EUR", 104.00,
     "已支付", 21, "有效IOSS", "正常", "VIP", "否", "VIP但非圣诞加急，且<¥2000，命中R-08"),
    ("EU-202512-020", "EU", "Shopify EU", "IT", "2025-12-22 10:15", "跨境直邮", "WH-HZ-01", "SC-250", 3, "EUR", 72.00,
     "已支付", 15, "有效IOSS", "正常", "普通", "否", "常规IOSS直邮"),
    ("EU-202512-021", "EU", "Shopify EU", "ES", "2025-12-22 14:40", "跨境直邮", "WH-HZ-01", "MP-60", 4, "EUR", 120.00,
     "已支付", 10, "有效IOSS", "正常", "普通", "否", "常规IOSS直邮"),

    # R-10 本地仓常规放行（含 €256.00=¥1996.80 < ¥2000 边界）
    ("EU-202512-022", "EU", "Amazon EU (DE)", "DE", "2025-12-21 17:30", "本地仓发货", "WH-EU-FBA", "CM-50", 8, "EUR", 256.00,
     "已支付", 12, "有效VAT", "正常", "普通", "否", "本地仓€256.00=¥1996.80<¥2000.00边界，不触发R-02/R-07，命中R-10"),
    ("EU-202512-023", "EU", "Amazon EU (FR)", "FR", "2025-12-21 21:00", "本地仓发货", "WH-EU-FBA", "NB-DB01", 3, "EUR", 126.00,
     "已支付", 9, "有效VAT", "正常", "普通", "否", "本地仓常规放行（临期预警）"),
    ("EU-202512-024", "EU", "Shopify EU", "DE", "2025-12-22 09:00", "本地仓发货", "WH-EU-DE", "SW-60", 2, "EUR", 72.00,
     "已支付", 13, "有效VAT", "正常", "普通", "否", "本地仓常规放行"),
    ("EU-202512-025", "EU", "Amazon EU (DE)", "DE", "2025-12-22 12:30", "本地仓发货", "WH-EU-FBA", "BF-150", 2, "EUR", 68.00,
     "已支付", 8, "有效VAT", "正常", "普通", "否", "本地仓常规放行"),

    # --- 墨西哥站 15 笔 (MXN) ---
    # R-01 风控拦截
    ("MX-202512-001", "MX", "Mercado Libre MX", "MX", "2025-12-22 15:50", "跨境直邮", "WH-HZ-01", "FM-02", 2, "MXN", 3700.00,
     "未到账", 68, "缺失", "正常", "普通", "否", "支付未到账+税号缺失+NOM管控，R-01压制R-03/R-04"),
    ("MX-202512-002", "MX", "Mercado Libre MX", "MX", "2025-12-22 16:30", "本地仓发货", "WH-MX-01", "BB-1000", 1, "MXN", 3980.00,
     "已支付", 84, "有效RFC", "正常", "VIP", "是", "风控评分84>=80+VIP加急，R-01压制R-07"),

    # R-03 墨西哥 RFC/CURP 税号缺失拦截
    ("MX-202512-003", "MX", "Mercado Libre MX", "MX", "2025-12-22 11:20", "跨境直邮", "WH-HZ-01", "BS-300", 4, "MXN", 2320.00,
     "已支付", 26, "缺失", "正常", "普通", "否", "直邮税号缺失+NOM管控洗护，R-03压制R-04"),
    ("MX-202512-004", "MX", "Mercado Libre MX", "MX", "2025-12-22 13:50", "跨境直邮", "WH-HZ-01", "NB-DB01", 3, "MXN", 2580.00,
     "已支付", 20, "缺失", "邮编异常", "普通", "否", "直邮税号缺失+邮编异常，R-03压制R-06/R-09"),
    ("MX-202512-005", "MX", "Mercado Libre MX", "MX", "2025-12-22 15:10", "跨境直邮", "WH-HZ-01", "BB-1000", 2, "MXN", 7960.00,
     "已支付", 34, "缺失", "正常", "VIP", "是", "直邮税号缺失+NOM+大额VIP，R-03压制R-04/R-07"),

    # R-04 墨西哥 NOM 专项清关查验
    ("MX-202512-006", "MX", "Mercado Libre MX", "MX", "2025-12-22 09:30", "跨境直邮", "WH-HZ-01", "CS-200", 1, "MXN", 3450.00,
     "已支付", 24, "有效RFC", "正常", "普通", "否", "安全座椅NOM强制认证清关查验"),
    ("MX-202512-007", "MX", "Mercado Libre MX", "MX", "2025-12-22 12:10", "跨境直邮", "WH-HZ-01", "FM-02", 3, "MXN", 5550.00,
     "已支付", 19, "有效CURP", "正常", "VIP", "是", "辅食机NOM管控+大额¥2275.50+VIP加急，R-04压制R-07"),
    ("MX-202512-008", "MX", "Mercado Libre MX", "MX", "2025-12-22 14:50", "跨境直邮", "WH-HZ-01", "TK-100", 2, "MXN", 2040.00,
     "已支付", 15, "有效RFC", "收件信息不全", "普通", "否", "玩具NOM管控+收件信息不全，R-04压制R-06"),

    # R-05 墨西哥缺货跨仓调拨
    ("MX-202512-009", "MX", "Mercado Libre MX", "MX", "2025-12-22 13:20", "本地仓发货", "WH-MX-01", "CS-200", 1, "MXN", 3450.00,
     "已支付", 17, "有效RFC", "正常", "普通", "否", "WH-MX-01缺货，调拨至WH-HZ-01跨境发运"),

    # R-06 墨西哥地址异常核验
    ("MX-202512-010", "MX", "Mercado Libre MX", "MX", "2025-12-22 11:40", "本地仓发货", "WH-MX-01", "BS-4", 2, "MXN", 2780.00,
     "已支付", 23, "有效RFC", "邮编异常", "普通", "否", "墨西哥城外围邮编异常，R-06压制R-10"),

    # R-07 墨西哥圣诞大额/VIP加急（含 MX$4880=¥2000.80 >= ¥2000 跨币种精确边界）
    ("MX-202512-011", "MX", "Mercado Libre MX", "MX", "2025-12-22 14:20", "本地仓发货", "WH-MX-01", "MP-60", 8, "MXN", 4880.00,
     "已支付", 14, "有效RFC", "正常", "普通", "否", "MX$4880=¥2000.80>=¥2000跨币种大额边界，命中R-07"),
    ("MX-202512-012", "MX", "Mercado Libre MX", "MX", "2025-12-22 16:00", "跨境直邮", "WH-HZ-01", "BF-150", 2, "MXN", 1380.00,
     "已支付", 12, "有效CURP", "正常", "VIP", "是", "VIP+圣诞加急且非NOM，R-07压制R-09"),

    # R-09 墨西哥常规直邮专线
    ("MX-202512-013", "MX", "Mercado Libre MX", "MX", "2025-12-22 05:10", "跨境直邮", "WH-HZ-01", "FW-80", 4, "MXN", 2080.00,
     "已支付", 16, "有效RFC", "正常", "普通", "否", "非NOM常规直邮（已逾期）"),
    ("MX-202512-014", "MX", "Mercado Libre MX", "MX", "2025-12-22 09:40", "跨境直邮", "WH-HZ-01", "SC-250", 3, "MXN", 1470.00,
     "已支付", 11, "有效CURP", "正常", "普通", "否", "非NOM常规直邮（临期预警）"),

    # R-10 墨西哥本地仓常规放行（注意：本地仓即使税号=缺失也不触发R-03）
    ("MX-202512-015", "MX", "Mercado Libre MX", "MX", "2025-12-22 10:00", "本地仓发货", "WH-MX-01", "CM-50", 3, "MXN", 1950.00,
     "已支付", 10, "缺失", "正常", "普通", "否", "本地仓发货无需进口清关RFC，不触发R-03，命中R-10"),
]


def get_wh_stock(sku_code, wh_code):
    s = SKU_MAP[sku_code]
    idx = {"WH-EU-FBA": 7, "WH-EU-DE": 8, "WH-MX-01": 9, "WH-HZ-01": 10}[wh_code]
    return s[idx]


def choose_realloc_wh(region, default_wh, sku_code, qty):
    if region == "EU":
        candidates = ["WH-EU-DE", "WH-EU-FBA", "WH-HZ-01"]
    else:
        candidates = ["WH-MX-01", "WH-HZ-01"]
    for wh in candidates:
        if wh == default_wh:
            continue
        if get_wh_stock(sku_code, wh) >= qty:
            return f"调拨至{wh}"
    return "FULL-OOS(全网缺货升级)"


def evaluate_order(o):
    (oid, region, channel, country, order_time_str, ship_mode, default_wh,
     sku, qty, currency, amount_orig, pay_status, risk_score, tax_status,
     addr_status, tier, xmas_urgent, note) = o

    sku_info = SKU_MAP[sku]
    sku_name = sku_info[1]
    nom_ctrl = sku_info[5]
    amount_cny = round(amount_orig * FX_CNY[currency], 2)
    amount_usd = round(amount_cny / FX_CNY["USD"], 2)

    default_stock = get_wh_stock(sku, default_wh)
    stock_status = "现货充足" if default_stock >= qty else "缺货"

    # 逐条评估 R-01 ~ R-10 全部命中的候选规则
    matched = []
    if pay_status in ("未到账", "拒付预警", "金额不符") or risk_score >= RISK_SCORE_THRESHOLD:
        matched.append("R-01")
    if region == "EU" and ship_mode == "跨境直邮" and amount_orig > IOSS_LIMIT_EUR:
        matched.append("R-02")
    if region == "MX" and ship_mode == "跨境直邮" and tax_status == "缺失":
        matched.append("R-03")
    if region == "MX" and ship_mode == "跨境直邮" and nom_ctrl == "是":
        matched.append("R-04")
    if stock_status == "缺货":
        matched.append("R-05")
    if addr_status in ("邮编异常", "偏远岛屿/无法派送", "收件信息不全"):
        matched.append("R-06")
    if amount_cny >= HIGH_VALUE_CNY or (tier == "VIP" and xmas_urgent == "是"):
        matched.append("R-07")
    if region == "EU" and ship_mode == "跨境直邮" and amount_orig <= IOSS_LIMIT_EUR:
        matched.append("R-08")
    if region == "MX" and ship_mode == "跨境直邮":
        matched.append("R-09")
    if ship_mode == "本地仓发货":
        matched.append("R-10")

    assert len(matched) >= 1, f"{oid} matched no rule!"
    winner = matched[0]  # 严格按 R-01 -> R-10 首匹配裁决
    rule = RULE_MAP[winner]
    is_conflict = "是" if len(matched) >= 2 else "否"

    # 推荐目标仓逻辑
    if winner == "R-01":
        rec_wh = "暂不分配(HOLD)"
    elif winner == "R-02":
        if get_wh_stock(sku, "WH-EU-DE") >= qty:
            rec_wh = "转WH-EU-DE本地发"
        else:
            rec_wh = "WH-HZ-01(DDP商业清关)"
    elif winner == "R-03":
        rec_wh = "暂不分配(HOLD-TAX)"
    elif winner == "R-04":
        rec_wh = "WH-HZ-01(附NOM证书)"
    elif winner == "R-05":
        rec_wh = choose_realloc_wh(region, default_wh, sku, qty)
    elif winner == "R-06":
        rec_wh = "暂缓下发(HOLD-ADDR)"
    elif winner == "R-07":
        rec_wh = f"{default_wh}(优先波次)"
    elif winner == "R-08":
        rec_wh = "WH-HZ-01(IOSS税标)"
    elif winner == "R-09":
        rec_wh = "WH-HZ-01"
    else:
        rec_wh = default_wh

    sla_hours = rule[7]
    order_dt = datetime.strptime(order_time_str, "%Y-%m-%d %H:%M")
    deadline_dt = order_dt + timedelta(hours=sla_hours)
    rem_hours = round((deadline_dt - SNAPSHOT_DT).total_seconds() / 3600.0, 2)
    if rem_hours < 0:
        sla_status = "已逾期"
    elif rem_hours <= SLA_WARN_HOURS:
        sla_status = "临期预警"
    else:
        sla_status = "正常"

    return {
        "oid": oid, "region": region, "channel": channel, "country": country,
        "order_time": order_time_str, "ship_mode": ship_mode, "default_wh": default_wh,
        "sku": sku, "sku_name": sku_name, "qty": qty, "currency": currency,
        "amount_orig": amount_orig, "amount_cny": amount_cny, "amount_usd": amount_usd,
        "pay_status": pay_status, "risk_score": risk_score, "tax_status": tax_status,
        "addr_status": addr_status, "tier": tier, "xmas_urgent": xmas_urgent,
        "nom_ctrl": nom_ctrl, "default_stock": default_stock, "stock_status": stock_status,
        "matched_rules": " / ".join(matched), "matched_count": len(matched),
        "is_conflict": is_conflict, "winner_rule": winner, "winner_prio": rule[1],
        "winner_name": rule[2], "channel_code": rule[4], "channel_name": rule[5],
        "rec_wh": rec_wh, "sla_hours": sla_hours,
        "sla_deadline": deadline_dt.strftime("%Y-%m-%d %H:%M"),
        "rem_hours": rem_hours, "sla_status": sla_status,
        "escalate": rule[8], "owner": rule[9], "action": rule[10], "note": note,
    }


def verify_stock_unambiguous(results):
    """确保逐单库存判定与累计库存扣减判定完全一致，杜绝口径歧义"""
    demand = {}
    for r in results:
        key = (r["sku"], r["default_wh"])
        demand[key] = demand.get(key, 0) + r["qty"]
    for (sku, wh), tot_qty in demand.items():
        st = get_wh_stock(sku, wh)
        if st > 0:
            assert st >= tot_qty, f"Ambiguous stock for {sku}@{wh}: stock={st} < total_demand={tot_qty}"


def build_att01():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "规则库R01_R10"
    write_title(ws, "棉朵BloomBaby 欧墨圣诞季订单处理规则与首匹配优先级库（R-01~R-10）", 11)
    hdrs = ["规则编号", "优先级", "规则名称", "触发条件（严格判定口径）", "分流通道编码",
            "分流通道名称", "目标仓分配逻辑", "SLA时限(h)", "是否升级", "责任角色", "标准处置动作"]
    ws.append(hdrs)
    style_header(ws, 2, len(hdrs))
    for r in RULES:
        ws.append(list(r))
    autowidth(ws, [10, 8, 18, 42, 16, 26, 30, 11, 10, 18, 42])
    wrap_all(ws, 2)

    ws2 = wb.create_sheet("汇率与核心阈值参数")
    write_title(ws2, "多币种汇率基准、合规阈值与SLA判定口径", 4)
    h2 = ["参数类别", "参数名称", "标准值/公式", "说明与边界口径"]
    ws2.append(h2)
    style_header(ws2, 2, 4)
    params = [
        ("时间锚点", "快照基准时间", "2025-12-22 18:00 CET", "所有SLA截止与剩余小时均以本快照时间为基准"),
        ("汇率基准", "EUR/CNY", "7.80", "金额_CNY = round(原币EUR × 7.80, 2)"),
        ("汇率基准", "MXN/CNY", "0.41", "金额_CNY = round(原币MXN × 0.41, 2)"),
        ("汇率基准", "USD/CNY", "7.10", "统一对照USD口径：金额_USD = round(金额_CNY / 7.10, 2)"),
        ("风控阈值", "风控评分拦截线", ">= 80", "评分>=80或支付状态∈{未到账,拒付预警,金额不符}触发R-01；79分不触发"),
        ("欧盟合规", "IOSS免商业清关上限", "<= €150.00", "仅限EU跨境直邮：>€150.00触发R-02；<=€150.00走R-08；本地仓发货不触发R-02"),
        ("墨西哥合规", "RFC/CURP税号要求", "跨境直邮必填", "仅限MX跨境直邮：税号状态=缺失触发R-03；本地仓发货不涉及进口清关不触发R-03"),
        ("墨西哥合规", "NOM强制认证管控", "跨境直邮核验", "仅限MX跨境直邮且主SKU在附件03标为NOM管控=是触发R-04"),
        ("大额加急", "多币种大额阈值", "金额_CNY >= 2000.00", "统一折算CNY判定（€256.41+或MX$4,878.05+），或VIP且圣诞加急=是触发R-07"),
        ("优先级裁决", "首匹配原则", "Priority 1 → 10", "单笔订单命中多条规则时，严格取优先级数字最小者生效，并记录全部候选规则"),
        ("SLA状态", "逾期与预警口径", "已逾期<0h / 临期0~4h / 正常>4h", "SLA截止=下单时间(CET)+规则SLA(h)；剩余小时=(截止-基准)/3600"),
    ]
    for p in params:
        ws2.append(list(p))
    autowidth(ws2, [14, 22, 26, 56])
    wrap_all(ws2, 2)
    wb.save(os.path.join(ATT_DIR, "附件01_订单处理规则与优先级库.xlsx"))


def build_att02():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "待分流订单明细"
    write_title(ws, "棉朵BloomBaby 圣诞季欧洲站(EUR)与墨西哥站(MXN)待分流订单明细（40笔 · 2025-12-22 18:00 CET）", 18)
    hdrs = ["订单号", "区域", "销售渠道", "目的国", "下单时间(CET)", "发货模式", "默认履约仓",
            "主SKU编码", "主SKU品名", "数量", "原币币种", "原币金额", "支付状态", "风控评分",
            "税号状态", "地址校验状态", "客户等级", "圣诞加急标记"]
    ws.append(hdrs)
    style_header(ws, 2, len(hdrs))
    for o in ORDERS_RAW:
        sku_name = SKU_MAP[o[7]][1]
        ws.append([o[0], o[1], o[2], o[3], o[4], o[5], o[6], o[7], sku_name,
                   o[8], o[9], o[10], o[11], o[12], o[13], o[14], o[15], o[16]])
    autowidth(ws, [16, 7, 18, 8, 18, 12, 12, 13, 22, 7, 9, 11, 11, 10, 11, 18, 9, 12])
    wrap_all(ws, 2)
    wb.save(os.path.join(ATT_DIR, "附件02_圣诞季欧墨待分流订单明细.xlsx"))


def build_att03():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "SKU合规与四仓库存"
    write_title(ws, "棉朵BloomBaby 欧墨核心SKU合规属性与四仓可用库存快照（2025-12-22 18:00 CET）", 11)
    hdrs = ["SKU编码", "品名", "类目", "欧洲标价(EUR)", "墨西哥标价(MXN)", "墨西哥NOM管控",
            "欧盟安全敏感", "WH-EU-FBA可用", "WH-EU-DE可用", "WH-MX-01可用", "WH-HZ-01可用"]
    ws.append(hdrs)
    style_header(ws, 2, len(hdrs))
    for s in SKUS:
        ws.append(list(s))
    autowidth(ws, [14, 22, 12, 14, 15, 14, 13, 14, 14, 14, 14])
    wrap_all(ws, 2)

    ws2 = wb.create_sheet("跨仓调拨优先级")
    write_title(ws2, "跨境多仓缺货备选调拨顺序与全网缺货定义", 4)
    h2 = ["区域", "默认仓缺货后备选顺序", "全网缺货判定", "执行说明"]
    ws2.append(h2)
    style_header(ws2, 2, 4)
    rows = [
        ("EU", "WH-EU-DE → WH-EU-FBA → WH-HZ-01（跳过原缺货仓）", "上述三仓均不足订单数量→FULL-OOS", "R-02超€150直邮拦截优先核查WH-EU-DE现货转本地发，无货则WH-HZ-01走DDP"),
        ("MX", "WH-MX-01 → WH-HZ-01（跳过原缺货仓）", "上述两仓均不足订单数量→FULL-OOS", "墨西哥本地仓缺货调拨至WH-HZ-01后由履约调度主管复核清关时效"),
    ]
    for r in rows:
        ws2.append(list(r))
    autowidth(ws2, [10, 42, 34, 52])
    wrap_all(ws2, 2)
    wb.save(os.path.join(ATT_DIR, "附件03_SKU合规属性与多仓库存快照.xlsx"))


def build_att04():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "分流通道与圣诞SLA"
    write_title(ws, "棉朵BloomBaby 欧墨圣诞季分流通道、承运清关与SLA映射表", 8)
    hdrs = ["通道编码", "通道名称", "关联规则", "SLA时限(h)", "圣诞截单节点(CET)", "承运/清关方式", "是否升级", "异常处理与放行SOP"]
    ws.append(hdrs)
    style_header(ws, 2, len(hdrs))
    sop_map = {
        "CH-RISK-HOLD": ("2025-12-22 20:00", "暂扣不发运", "核对支付网关流水/Stripe/ML回执，确认无拒付风险后手工释放"),
        "CH-EU-DDP": ("2025-12-23 12:00", "优先转WH-EU-DE本地发，否则DHL DDP商业清关", "避免IOSS申报退件；转本地仓直接走DHL DE，无货则走DDP预缴VAT"),
        "CH-MX-TAX": ("2025-12-23 12:00", "暂扣待补税号", "通过西语模板联系买家提供13位RFC或18位CURP，补录后重跑规则"),
        "CH-MX-NOM": ("2025-12-23 14:00", "墨西哥NOM合规专线清关", "随箱附NOM认证副本及西语合规标签，由拉美关务放行"),
        "CH-INV-REALLOC": ("2025-12-23 10:00", "跨仓调拨/拆单", "按备选仓优先级重分配OMS履约仓；FULL-OOS立即升级通知买家"),
        "CH-ADDR-FIX": ("2025-12-23 14:00", "暂缓打单待核址", "校验欧盟5位邮编/偏远岛屿附加费或墨西哥 colonia 街道信息"),
        "CH-XMAS-VIP": ("2025-12-23 10:00", "DHL Express / ML Full加急", "高客单或VIP圣诞加急订单优先波次打单，保障节前妥投"),
        "CH-EU-IOSS": ("2025-12-23 16:00", "欧线IOSS直邮快线", "自动注入棉朵BloomBaby IOSS编号完成电子清关预申报"),
        "CH-MX-DIRECT": ("2025-12-23 16:00", "拉美常规直邮专线", "税号齐全且非NOM商品自动推送杭州仓打单发运"),
        "CH-LOCAL-STD": ("2025-12-23 18:00", "FBA / DHL DE / ML Full常规", "本地海外仓自动下发常规波次，24h内出库扫描"),
    }
    for r in RULES:
        cc = r[4]
        cutoff, carrier, sop = sop_map[cc]
        ws.append([cc, r[5], r[0], r[7], cutoff, carrier, r[8], sop])
    autowidth(ws, [16, 26, 10, 11, 18, 30, 10, 48])
    wrap_all(ws, 2)
    wb.save(os.path.join(ATT_DIR, "附件04_仓配通道与圣诞SLA映射表.xlsx"))


def build_att05():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "任务单与验收标准"
    write_title(ws, "棉朵BloomBaby 圣诞季欧墨订单规则匹配任务单与验收标准（AC-01~AC-08）", 4)
    hdrs = ["验收编号", "验收维度", "明确口径与强制要求", "核验方式"]
    ws.append(hdrs)
    style_header(ws, 2, len(hdrs))
    acs = [
        ("AC-01", "订单完整性与多币种折算", "40笔订单（EU 25笔EUR + MX 15笔MXN）逐笔保留原币金额，并按EUR/CNY=7.80、MXN/CNY=0.41、USD/CNY=7.10折算CNY与USD（保留2位小数）", "核对40行明细与汇率公式"),
        ("AC-02", "首匹配优先级裁决", "严格按R-01(P1)→R-10(P10)顺序评估全部候选规则；命中>=2条的冲突订单须列出全部候选规则并仅取优先级最高者胜出", "核对冲突清单与逐单匹配明细"),
        ("AC-03", "欧盟IOSS €150边界", "EU跨境直邮>€150.00触发R-02（WH-EU-DE有货转本地发、无货走DDP）；<=€150.00不触发R-02；本地仓订单即使>€150也不触发R-02", "抽查€150.00/€150.50及本地仓>€150订单"),
        ("AC-04", "墨西哥RFC与NOM合规", "MX跨境直邮缺失税号触发R-03；税号齐全且含NOM管控SKU触发R-04；本地仓发货不涉及进口清关不触发R-03/R-04", "抽查MX直邮缺税号、NOM及本地仓缺税号订单"),
        ("AC-05", "库存核验与跨仓调拨", "按附件03快照逐单核验默认仓可用库存（本批SKU库存在逐单与累计口径下完全一致）；缺货触发R-05并按备选仓调拨，全网缺货标FULL-OOS", "核对附件03库存与R-05推荐仓"),
        ("AC-06", "大额¥2000与风控80边界", "风控评分>=80触发R-01（79分不触发）；大额统一按CNY折算>=2000.00判定（€256.00=¥1996.80不触发，MX$4880=¥2000.80触发）", "抽查评分80/79及¥1996.80/¥2000.80订单"),
        ("AC-07", "圣诞SLA预警与升级清单", "自下单时间(CET)起算SLA截止时间，对照2025-12-22 18:00 CET判定已逾期(<0h)/临期预警(0~4h)/正常(>4h)；R-01/R-02/R-04/R-05须标升级", "核对SLA与升级清单Sheet"),
        ("AC-08", "交付物六表结构与自洽", "交付物《欧墨圣诞季订单规则匹配结果表.xlsx》须含6个Sheet：逐单匹配明细/规则与通道汇总/多规则冲突裁决清单/区域渠道与币种汇总/SLA预警与升级清单/核心汇总指标，所有汇总与明细100%一致", "复算全部汇总表与核心指标"),
    ]
    for a in acs:
        ws.append(list(a))
    autowidth(ws, [10, 22, 62, 34])
    wrap_all(ws, 2)
    wb.save(os.path.join(ATT_DIR, "附件05_任务单与口径验收标准.xlsx"))


def build_deliverable_and_stats(results):
    wb = openpyxl.Workbook()

    # Sheet 1: 逐单匹配明细
    ws1 = wb.active
    ws1.title = "逐单匹配明细"
    write_title(ws1, "棉朵BloomBaby 欧墨圣诞季40笔订单规则匹配明细（快照：2025-12-22 18:00 CET）", 24)
    h1 = ["订单号", "区域", "销售渠道", "目的国", "下单时间(CET)", "发货模式", "默认履约仓",
          "主SKU", "数量", "币种", "原币金额", "折算CNY", "折算USD", "支付状态", "风控评分",
          "税号状态", "地址状态", "NOM管控", "默认仓现货", "命中全部规则", "是否冲突",
          "胜出规则", "分流通道编码", "推荐目标仓", "SLA(h)", "SLA截止(CET)", "剩余(h)", "SLA状态", "是否升级", "责任角色"]
    # update title merge to len(h1)
    ws1.unmerge_cells(start_row=1, start_column=1, end_row=1, end_column=24)
    write_title(ws1, "棉朵BloomBaby 欧墨圣诞季40笔订单规则匹配明细（快照：2025-12-22 18:00 CET）", len(h1))
    ws1.append(h1)
    style_header(ws1, 2, len(h1))
    for r in results:
        ws1.append([
            r["oid"], r["region"], r["channel"], r["country"], r["order_time"], r["ship_mode"],
            r["default_wh"], r["sku"], r["qty"], r["currency"], r["amount_orig"], r["amount_cny"],
            r["amount_usd"], r["pay_status"], r["risk_score"], r["tax_status"], r["addr_status"],
            r["nom_ctrl"], r["stock_status"], r["matched_rules"], r["is_conflict"], r["winner_rule"],
            r["channel_code"], r["rec_wh"], r["sla_hours"], r["sla_deadline"], r["rem_hours"],
            r["sla_status"], r["escalate"], r["owner"]
        ])
    autowidth(ws1, [15, 6, 16, 7, 17, 11, 11, 12, 6, 6, 10, 10, 10, 10, 9, 10, 15, 9, 10, 22, 8, 9, 15, 22, 7, 17, 8, 10, 9, 16])
    wrap_all(ws1, 2)

    # Sheet 2: 规则与通道汇总
    ws2 = wb.create_sheet("规则与通道汇总")
    write_title(ws2, "按规则（R-01~R-10）与分流通道汇总统计", 10)
    h2 = ["规则编号", "优先级", "规则名称", "分流通道编码", "订单数", "占比", "CNY总额", "USD总额", "已逾期数", "临期预警数"]
    ws2.append(h2)
    style_header(ws2, 2, len(h2))
    rule_summary = {}
    total_n = len(results)
    for ru in RULES:
        rc = ru[0]
        sub = [r for r in results if r["winner_rule"] == rc]
        cnt = len(sub)
        cny = round(sum(r["amount_cny"] for r in sub), 2)
        usd = round(sum(r["amount_usd"] for r in sub), 2)
        ov = sum(1 for r in sub if r["sla_status"] == "已逾期")
        wn = sum(1 for r in sub if r["sla_status"] == "临期预警")
        rule_summary[rc] = {
            "name": ru[2], "channel_code": ru[4], "count": cnt,
            "cny": cny, "usd": usd, "overdue": ov, "warn": wn, "escalate": ru[8]
        }
        ws2.append([rc, ru[1], ru[2], ru[4], cnt, pct(cnt, total_n), cny, usd, ov, wn])
    tot_cny = round(sum(r["amount_cny"] for r in results), 2)
    tot_usd = round(sum(r["amount_usd"] for r in results), 2)
    tot_ov = sum(1 for r in results if r["sla_status"] == "已逾期")
    tot_wn = sum(1 for r in results if r["sla_status"] == "临期预警")
    ws2.append(["合计", "-", "全部10条规则", "-", total_n, "100.0%", tot_cny, tot_usd, tot_ov, tot_wn])
    autowidth(ws2, [10, 8, 18, 16, 9, 14, 13, 13, 10, 11])
    wrap_all(ws2, 2)

    # Sheet 3: 多规则冲突裁决清单
    ws3 = wb.create_sheet("多规则冲突裁决清单")
    conflicts = [r for r in results if r["is_conflict"] == "是"]
    write_title(ws3, f"多规则冲突首匹配裁决清单（共{len(conflicts)}笔命中>=2条规则）", 9)
    h3 = ["订单号", "区域", "销售渠道", "折算CNY", "命中规则数", "全部候选规则", "首匹配胜出规则", "胜出通道", "裁决与压制说明"]
    ws3.append(h3)
    style_header(ws3, 2, len(h3))
    for r in conflicts:
        ws3.append([r["oid"], r["region"], r["channel"], r["amount_cny"], r["matched_count"],
                    r["matched_rules"], r["winner_rule"], r["channel_code"], r["note"]])
    autowidth(ws3, [16, 7, 17, 11, 11, 24, 14, 16, 46])
    wrap_all(ws3, 2)

    # Sheet 4: 区域渠道与币种汇总
    ws4 = wb.create_sheet("区域渠道与币种汇总")
    write_title(ws4, "按区域、渠道与币种汇总订单金额及拦截放行结构", 10)
    h4 = ["区域", "销售渠道", "币种", "订单数", "原币总额", "折算CNY总额", "折算USD总额", "异常拦截/查验单数(R-01~R-06)", "直接放行单数(R-07~R-10)", "拦截占比"]
    ws4.append(h4)
    style_header(ws4, 2, len(h4))
    ch_keys = [("EU", "Amazon EU (DE)", "EUR"), ("EU", "Amazon EU (FR)", "EUR"),
               ("EU", "Shopify EU", "EUR"), ("MX", "Mercado Libre MX", "MXN")]
    channel_summary = {}
    for reg, ch, cur in ch_keys:
        sub = [r for r in results if r["channel"] == ch]
        cnt = len(sub)
        orig = round(sum(r["amount_orig"] for r in sub), 2)
        cny = round(sum(r["amount_cny"] for r in sub), 2)
        usd = round(sum(r["amount_usd"] for r in sub), 2)
        held = sum(1 for r in sub if r["winner_rule"] in ("R-01", "R-02", "R-03", "R-04", "R-05", "R-06"))
        rel = cnt - held
        channel_summary[ch] = {
            "region": reg, "currency": cur, "count": cnt, "orig": orig,
            "cny": cny, "usd": usd, "held": held, "released": rel
        }
        ws4.append([reg, ch, cur, cnt, orig, cny, usd, held, rel, pct(held, cnt)])
    # 区域小计
    region_summary = {}
    for reg, cur in [("EU", "EUR"), ("MX", "MXN")]:
        sub = [r for r in results if r["region"] == reg]
        cnt = len(sub)
        orig = round(sum(r["amount_orig"] for r in sub), 2)
        cny = round(sum(r["amount_cny"] for r in sub), 2)
        usd = round(sum(r["amount_usd"] for r in sub), 2)
        held = sum(1 for r in sub if r["winner_rule"] in ("R-01", "R-02", "R-03", "R-04", "R-05", "R-06"))
        rel = cnt - held
        region_summary[reg] = {
            "currency": cur, "count": cnt, "orig": orig, "cny": cny, "usd": usd,
            "held": held, "released": rel
        }
        ws4.append([f"{reg}小计", "-", cur, cnt, orig, cny, usd, held, rel, pct(held, cnt)])
    tot_held = sum(1 for r in results if r["winner_rule"] in ("R-01", "R-02", "R-03", "R-04", "R-05", "R-06"))
    tot_rel = total_n - tot_held
    ws4.append(["总计", "全4渠道", "多币种折算", total_n, "-", tot_cny, tot_usd, tot_held, tot_rel, pct(tot_held, total_n)])
    autowidth(ws4, [10, 18, 11, 9, 13, 14, 14, 24, 22, 14])
    wrap_all(ws4, 2)

    # Sheet 5: SLA预警与升级清单
    ws5 = wb.create_sheet("SLA预警与升级清单")
    alert_orders = [r for r in results if r["sla_status"] in ("已逾期", "临期预警") or r["escalate"] == "是"]
    alert_orders.sort(key=lambda x: (0 if x["sla_status"] == "已逾期" else (1 if x["sla_status"] == "临期预警" else 2), x["rem_hours"]))
    write_title(ws5, f"圣诞SLA预警与需升级订单处置清单（共{len(alert_orders)}笔）", 11)
    h5 = ["订单号", "区域", "胜出规则", "分流通道", "推荐目标仓", "折算CNY", "SLA(h)", "SLA截止(CET)", "剩余(h)", "SLA状态", "是否升级/责任角色"]
    ws5.append(h5)
    style_header(ws5, 2, len(h5))
    for r in alert_orders:
        ws5.append([r["oid"], r["region"], r["winner_rule"], r["channel_code"], r["rec_wh"],
                    r["amount_cny"], r["sla_hours"], r["sla_deadline"], r["rem_hours"],
                    r["sla_status"], f"{r['escalate']} / {r['owner']}"])
    autowidth(ws5, [16, 7, 10, 16, 22, 11, 8, 17, 9, 11, 24])
    wrap_all(ws5, 2)

    # Sheet 6: 核心汇总指标
    ws6 = wb.create_sheet("核心汇总指标")
    write_title(ws6, "棉朵BloomBaby 圣诞季欧墨订单规则匹配核心指标看板", 3)
    h6 = ["指标名称", "计算结果", "口径与说明"]
    ws6.append(h6)
    style_header(ws6, 2, 3)

    esc_orders = [r for r in results if r["escalate"] == "是"]
    r02_orders = [r for r in results if r["winner_rule"] == "R-02"]
    r02_local = [r["oid"] for r in r02_orders if "WH-EU-DE" in r["rec_wh"]]
    r02_ddp = [r["oid"] for r in r02_orders if "DDP" in r["rec_wh"]]
    r05_orders = [r for r in results if r["winner_rule"] == "R-05"]
    full_oos = [r["oid"] for r in r05_orders if "FULL-OOS" in r["rec_wh"]]
    ov_orders = [r["oid"] for r in results if r["sla_status"] == "已逾期"]
    wn_orders = [r["oid"] for r in results if r["sla_status"] == "临期预警"]
    norm_orders = [r["oid"] for r in results if r["sla_status"] == "正常"]

    kpis = [
        ("待分流订单总数", f"{total_n}笔（EU {region_summary['EU']['count']}笔 / MX {region_summary['MX']['count']}笔）", "Amazon EU DE/FR + Shopify EU + Mercado Libre MX"),
        ("原币金额汇总", f"EU €{region_summary['EU']['orig']:,.2f} / MX MX${region_summary['MX']['orig']:,.2f}", "附件02原币直接加总"),
        ("折算人民币总额(CNY)", f"¥{tot_cny:,.2f}（EU ¥{region_summary['EU']['cny']:,.2f} / MX ¥{region_summary['MX']['cny']:,.2f}）", "EUR/CNY=7.80, MXN/CNY=0.41"),
        ("折算美元总额(USD)", f"${tot_usd:,.2f}（EU ${region_summary['EU']['usd']:,.2f} / MX ${region_summary['MX']['usd']:,.2f}）", "统一按 CNY / 7.10 折算"),
        ("规则匹配覆盖率", f"{total_n}/{total_n}=100.0%", "R-01~R-10严格首匹配，零孤儿单"),
        ("异常拦截/查验单数(R-01~R-06)", f"{tot_held}笔（{tot_held/total_n*100:.1f}%）", "风控5+IOSS超限4+MX缺税号3+MX NOM3+缺货4+地址4"),
        ("直接放行单数(R-07~R-10)", f"{tot_rel}笔（{tot_rel/total_n*100:.1f}%）", "圣诞VIP大额6+EU IOSS直邮4+MX常规直邮2+本地仓常规5"),
        ("多规则冲突订单数", f"{len(conflicts)}笔（{len(conflicts)/total_n*100:.1f}%）", "命中>=2条规则，严格按Priority 1→10首匹配裁决"),
        ("欧盟IOSS超限(R-02)分流", f"共{len(r02_orders)}笔：转WH-EU-DE本地发{len(r02_local)}笔({','.join(r02_local)})；走DDP商业清关{len(r02_ddp)}笔({','.join(r02_ddp)})", "直邮>€150.00触发；€150.00(EU-202512-018)不触发"),
        ("缺货调拨(R-05)与全网缺货", f"共{len(r05_orders)}笔：跨仓调拨{len(r05_orders)-len(full_oos)}笔；全网缺货FULL-OOS {len(full_oos)}笔({','.join(full_oos)})", "BB-1000-PRO四仓均0库存"),
        ("需升级订单数", f"{len(esc_orders)}笔（{len(esc_orders)/total_n*100:.1f}%）", "R-01(5)+R-02(4)+R-04(3)+R-05(4)"),
        ("SLA状态分布", f"已逾期{len(ov_orders)}笔 / 临期预警{len(wn_orders)}笔 / 正常{len(norm_orders)}笔", "基准2025-12-22 18:00 CET；预警清单共含去重" + str(len(alert_orders)) + "笔"),
    ]
    for k in kpis:
        ws6.append(list(k))
    autowidth(ws6, [28, 52, 50])
    wrap_all(ws6, 2)

    dlv_path = os.path.join(DLV_DIR, "欧墨圣诞季订单规则匹配结果表.xlsx")
    wb.save(dlv_path)

    stats = {
        "snapshot": SNAPSHOT_STR + " CET",
        "fx": FX_CNY,
        "total_orders": total_n,
        "region_summary": region_summary,
        "channel_summary": channel_summary,
        "total_cny": tot_cny,
        "total_usd": tot_usd,
        "held_count": tot_held,
        "held_pct": round(tot_held / total_n * 100, 1),
        "released_count": tot_rel,
        "released_pct": round(tot_rel / total_n * 100, 1),
        "conflict_count": len(conflicts),
        "conflict_pct": round(len(conflicts) / total_n * 100, 1),
        "conflict_oids": [r["oid"] for r in conflicts],
        "escalate_count": len(esc_orders),
        "escalate_pct": round(len(esc_orders) / total_n * 100, 1),
        "sla_overdue_count": len(ov_orders),
        "sla_overdue_oids": ov_orders,
        "sla_warn_count": len(wn_orders),
        "sla_warn_oids": wn_orders,
        "sla_normal_count": len(norm_orders),
        "alert_sheet_count": len(alert_orders),
        "r02_local_oids": r02_local,
        "r02_ddp_oids": r02_ddp,
        "full_oos_oids": full_oos,
        "rule_summary": rule_summary,
        "boundary_cases": {
            "ioss_exact_150": next(r for r in results if r["oid"] == "EU-202512-018"),
            "ioss_over_150_50": next(r for r in results if r["oid"] == "EU-202512-007"),
            "risk_exact_80": next(r for r in results if r["oid"] == "EU-202512-002"),
            "risk_79_pass": next(r for r in results if r["oid"] == "EU-202512-014"),
            "cny_below_2000": next(r for r in results if r["oid"] == "EU-202512-022"),
            "cny_above_2000_mx": next(r for r in results if r["oid"] == "MX-202512-011"),
            "mx_local_no_tax": next(r for r in results if r["oid"] == "MX-202512-015"),
            "full_oos": next(r for r in results if r["oid"] == "EU-202512-010"),
        }
    }
    with open(os.path.join(TMP_DIR, "stats.json"), "w", encoding="utf-8") as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
    print(f"Generated 5 attachments + 1 deliverable + stats.json | orders={total_n} CNY={tot_cny} USD={tot_usd} held={tot_held} rel={tot_rel} conflicts={len(conflicts)} esc={len(esc_orders)} ov={len(ov_orders)} wn={len(wn_orders)}")


def main():
    results = [evaluate_order(o) for o in ORDERS_RAW]
    verify_stock_unambiguous(results)
    build_att01()
    build_att02()
    build_att03()
    build_att04()
    build_att05()
    build_deliverable_and_stats(results)


if __name__ == "__main__":
    main()
