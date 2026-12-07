#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037514233401129 本地补贴与活动工作流 > 筛选本地补贴对象（P1，meta_hit=true）
场景：棉朵BloomBaby 2026 双 11 国内全渠道（天猫官方旗舰店 / 京东自营与POP / 微信小程序私域 /
      上海静安直营旗舰店 SH-S01 / 成都春熙直营旗舰店 CD-S01，纯 CNY 人民币口径）
      48 个敏肌洗护 / 有机棉睡袋 / 日用耗材 SKU × 渠道单元平台百亿补贴与同城消费券筛选。
聚焦：效期剩余月数门禁、大促前 15 天价格防破价拦截、同城现货履约率及备选池递补机制。
与 T2（北美耐用品 USD）、T3（欧拉美跨境 EUR/MXN 折 USD）彻底区隔。
产出：attachments/ 5份xlsx + deliverables/ 1份多Sheet含真实Excel公式xlsx + tmp/stats.json
"""
import json
import os
import sys
from collections import defaultdict
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from xlsx_common import autowidth, pct, style_header, wrap_all, write_title

TID = "7709037514233401129"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF_DATE = date(2026, 10, 15)
ASOF_STR = "2026-10-15"
PROMO_DAYS = 14
PROMO_WINDOW = "2026-11-01 ~ 2026-11-14"
PRICE_WINDOW = "2026-10-01 ~ 2026-10-15"
DELIV_NAME = "2026双11国内全渠道补贴对象筛选与备选递补报告.xlsx"

# ============ 样式常量 ============
DARK_BLUE_FILL = PatternFill("solid", fgColor="1F4E78")
SUB_HDR_FILL = PatternFill("solid", fgColor="D9E1F2")
PASS_FILL = PatternFill("solid", fgColor="E2EFDA")
WARN_FILL = PatternFill("solid", fgColor="FFF2CC")
FAIL_FILL = PatternFill("solid", fgColor="FCE4D6")
TOTAL_FILL = PatternFill("solid", fgColor="F2F2F2")

HDR_WHITE_FONT = Font(bold=True, color="FFFFFF", size=10)
TITLE_DARK_FONT = Font(bold=True, size=13, color="1F4E78")
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
NOTE_FONT = Font(size=9, color="595959", italic=True)
BOLD_FONT = Font(bold=True, size=10)
DATA_FONT = Font(size=10)
THIN_SIDE = Side(style="thin", color="BFBFBF")
THIN_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)


# ============ 精度工具 ============
def d2(val):
    return Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def f2(val):
    return float(d2(val))


def d1(val):
    return Decimal(str(val)).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)


def f1(val):
    return float(d1(val))


def f4(val):
    return float(Decimal(str(val)).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP))


def sum2(vals):
    return float(sum((Decimal(str(x)) for x in vals), Decimal("0.00")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def months_remaining(exp_date):
    if exp_date is None:
        return None
    return f1(Decimal((exp_date - ASOF_DATE).days) / Decimal("30"))


# ============ 1. 12 个国内核心 SKU 主数据（附件01 + 附件04 源数据） ============
# (sku, name, cat1, cat2, spec, lifecycle, cogs, msrp, price_floor, aging_risk, shelf_ctrl, weight_kg,
#  hist_ch_cnt, hist_sub_cny, hist_gmv_cny, hist_redeem_rate, hist_return_rate)
SKUS_RAW = [
    # 敏肌洗护（4个，全部效期管控）
    ("BS-300", "二类婴儿敏肌洗发沐浴露", "敏肌洗护", "洗浴护理", "300ml/瓶", "成熟期",
     24.00, 69.00, 48.00, "否", "是", 0.42, 5, 42000.00, 80640.00, 0.89, 0.021),
    ("BS-310", "敏肌婴儿氨基酸洁面泡泡", "敏肌洗护", "面部清洁", "150ml/瓶", "成长期",
     21.00, 65.00, 49.00, "否", "是", 0.26, 4, 24000.00, 42000.00, 0.85, 0.024),
    ("CM-50", "敏肌护臀舒缓膏", "敏肌洗护", "局部修护", "50ml/支", "成熟期",
     16.50, 55.00, 39.00, "否", "是", 0.12, 5, 36000.00, 67680.00, 0.91, 0.018),
    ("BL-200", "敏肌倍润神经酰胺润肤乳", "敏肌洗护", "身体润肤", "200ml/瓶", "成长期",
     32.00, 89.00, 64.00, "否", "是", 0.31, 4, 30000.00, 50400.00, 0.84, 0.026),
    # 有机棉睡袋（4个，非效期管控）
    ("SW-01", "有机棉防惊跳襁褓睡袋", "有机棉睡袋", "四季襁褓", "1.0 TOG·S/M码", "成熟期",
     56.00, 139.00, 99.00, "否", "否", 0.48, 4, 32000.00, 51840.00, 0.83, 0.045),
    ("SW-02", "有机棉恒温分腿睡袋", "有机棉睡袋", "秋冬分腿", "2.0 TOG·L码", "成长期",
     86.00, 229.00, 168.00, "否", "否", 0.78, 5, 48000.00, 88320.00, 0.88, 0.039),
    ("SW-04", "有机棉抗菌护肚贴身睡袋", "有机棉睡袋", "春秋护肚", "1.5 TOG·M/L码", "成熟期",
     68.00, 179.00, 129.00, "否", "否", 0.62, 3, 28000.00, 43120.00, 0.82, 0.041),
    ("SW-03", "有机棉纱布夏凉薄款睡袋", "有机棉睡袋", "夏季薄款", "0.5 TOG·S码", "淘汰/清仓期",
     52.00, 109.00, 75.00, "是", "否", 0.34, 3, 25000.00, 23000.00, 0.68, 0.094),
    # 日用耗材（4个，全部效期管控）
    ("NB-DB01", "超薄透气日用纸尿裤", "日用耗材", "纸尿裤", "NB/S码·64片/包", "成熟期",
     38.00, 85.00, 59.00, "否", "是", 1.05, 5, 55000.00, 134750.00, 0.94, 0.015),
    ("NB-DB02", "护眠夜用防漏拉拉裤", "日用耗材", "拉拉裤", "L/XL码·48片/包", "成熟期",
     46.00, 99.00, 69.00, "否", "是", 1.12, 4, 34000.00, 53720.00, 0.86, 0.019),
    ("FW-80", "敏肌EDI纯水手口湿巾", "日用耗材", "湿巾耗材", "80抽×5包/提", "成熟期",
     18.00, 49.90, 35.00, "否", "是", 1.35, 5, 38000.00, 81700.00, 0.92, 0.012),
    ("MP-60", "一次性隔尿垫", "日用耗材", "隔尿护理", "60×90cm·30片装", "成熟期",
     22.50, 39.00, 29.00, "否", "是", 0.85, 4, 20000.00, 21000.00, 0.74, 0.042),
]

SKU_MAP = {}
for row in SKUS_RAW:
    (sku, name, cat1, cat2, spec, lifecycle, cogs, msrp, pfloor, aging, sctrl, wkg,
     h_ch, h_sub, h_gmv, h_red, h_ret) = row
    base_margin = f4((Decimal(str(msrp)) - Decimal(str(cogs))) / Decimal(str(msrp)))
    hist_roi = f2(Decimal(str(h_gmv)) / Decimal(str(h_sub)))
    SKU_MAP[sku] = {
        "sku": sku, "name": name, "cat1": cat1, "cat2": cat2, "spec": spec,
        "lifecycle": lifecycle, "cogs": cogs, "msrp": msrp, "price_floor": pfloor,
        "aging_risk": aging, "shelf_ctrl": sctrl, "weight_kg": wkg,
        "base_margin": base_margin,
        "hist_ch_cnt": h_ch, "hist_sub_cny": h_sub, "hist_gmv_cny": h_gmv,
        "hist_roi": hist_roi, "hist_redeem_rate": h_red, "hist_return_rate": h_ret,
    }


# ============ 2. 渠道与履约模式规则配置（附件04 源数据） ============
# (ch_id, ch_name, default_wh, act_type, quota, budget_cap_cny, backup_cap, min_discount_rate, o2o_note)
CHANNELS = [
    ("CH-TM", "天猫官方旗舰店", "WH-TM-HZ", "平台百亿补贴", 5, 115000.00, 3, 0.05,
     "非同城门店；需杭州天猫RDC仓现货履约率>=85%，洗护效期>=12月/耗材>=18月"),
    ("CH-JD", "京东自营与POP", "WH-JD-ZY/WH-JD-POP", "平台百亿补贴", 5, 75000.00, 3, 0.05,
     "区分京东自营入仓(履约率>=90%)与POP商家仓(>=85%)，洗护>=12月/耗材>=18月"),
    ("CH-WX", "微信小程序私域", "WH-HZ-MAIN", "私域会员补贴券", 5, 32000.00, 3, 0.03,
     "全额品牌让利券(平台出资=0)；杭州总仓直发履约率>=80%，洗护>=9月/耗材>=12月"),
    ("SH-S01", "上海静安直营旗舰店", "WH-SH-S01", "同城消费券", 3, 11000.00, 2, 0.03,
     "上海静安同城消费券核销；门店前置现货履约率>=92%，洗护>=9月/耗材>=12月"),
    ("CD-S01", "成都春熙直营旗舰店", "WH-CD-S01", "同城消费券", 3, 9000.00, 2, 0.03,
     "成都春熙同城消费券核销；门店前置现货履约率>=92%，洗护>=9月/耗材>=12月"),
]
CH_MAP = {
    c[0]: {
        "ch_id": c[0], "ch_name": c[1], "default_wh": c[2], "act_type": c[3],
        "quota": c[4], "budget_cap": c[5], "backup_cap": c[6],
        "min_disc_rate": c[7], "o2o_note": c[8],
    }
    for c in CHANNELS
}

# 履约模式映射表（6种）
# (mode_name, ch_id, wh_code, wh_name, comm_rate, fulfill_fee, min_fulfill_rate, shelf_xihu_m, shelf_haocai_m, o2o_orders_30d, o2o_ontime_30d)
FULFILL_MODES = [
    ("天猫RDC直发", "CH-TM", "WH-TM-HZ", "杭州天猫RDC协同仓", 0.050, 6.50, 0.85, 12.0, 18.0, 12400, 11346),
    ("京东自营入仓", "CH-JD", "WH-JD-ZY", "京东亚洲一号自营仓", 0.030, 5.50, 0.90, 12.0, 18.0, 9600, 8880),
    ("京东POP商家仓", "CH-JD", "WH-JD-POP", "京东POP杭州商家仓", 0.055, 6.80, 0.85, 12.0, 18.0, 6800, 6086),
    ("私域总仓直发", "CH-WX", "WH-HZ-MAIN", "杭州小程序私域总仓", 0.006, 7.00, 0.80, 9.0, 12.0, 5400, 4806),
    ("上海同城门店现货", "SH-S01", "WH-SH-S01", "上海静安旗舰店前置仓", 0.020, 4.00, 0.92, 9.0, 12.0, 2150, 2038),
    ("成都同城门店现货", "CD-S01", "WH-CD-S01", "成都春熙旗舰店前置仓", 0.020, 3.50, 0.92, 9.0, 12.0, 1820, 1698),
]
MODE_MAP = {
    m[0]: {
        "mode": m[0], "ch_id": m[1], "wh_code": m[2], "wh_name": m[3], "comm_rate": m[4],
        "fulfill_fee": m[5], "min_fulfill_rate": m[6],
        "shelf_xihu_m": m[7], "shelf_haocai_m": m[8],
        "o2o_orders_30d": m[9], "o2o_ontime_30d": m[10],
        "mode_avg_fulfill_rate": f4(Decimal(str(m[10])) / Decimal(str(m[9]))),
    }
    for m in FULFILL_MODES
}
WH_NAME_MAP = {m[2]: m[3] for m in FULFILL_MODES}


# ============ 3. 分仓分店批次效期台账（附件03 源数据，共50条批次） ============
BATCHES_RAW = []


def add_batch(bid, wh, sku, pdate, edate, qty, so30, note="常规合格批次"):
    BATCHES_RAW.append({
        "batch_id": bid, "wh_code": wh, "wh_name": WH_NAME_MAP[wh], "sku": sku,
        "prod_date": pdate, "exp_date": edate,
        "stock_qty": qty, "stockout_30d": so30,
        "rem_months": months_remaining(edate), "note": note,
    })


# 1) WH-TM-HZ (天猫华东RDC，13条批次覆盖12 SKU，含NB-DB01双批次)
TM_BATCHES = [
    ("B-TM-01", "BS-300", date(2025, 11, 20), date(2028, 5, 20), 2600, 0, "常规合格批次"),
    ("B-TM-02", "BS-310", date(2026, 2, 10), date(2028, 8, 10), 1500, 0, "常规合格批次"),
    ("B-TM-03", "CM-50", date(2026, 3, 5), date(2028, 9, 5), 3200, 0, "常规合格批次"),
    ("B-TM-04", "BL-200", date(2025, 12, 15), date(2028, 6, 15), 2100, 0, "常规合格批次"),
    ("B-TM-05", "SW-01", date(2026, 4, 1), None, 980, 0, "纯棉织品长期非效期管控"),
    ("B-TM-06", "SW-02", date(2026, 8, 10), None, 1950, 0, "纯棉织品长期非效期管控"),
    ("B-TM-07", "SW-04", date(2026, 6, 12), None, 1300, 0, "纯棉织品长期非效期管控"),
    ("B-TM-08", "SW-03", date(2024, 5, 10), None, 420, 0, "夏凉滞销积压尾货"),
    ("B-TM-09A", "NB-DB01", date(2025, 3, 1), date(2028, 2, 28), 900, 0, "次临期批次(剩16.7月<18.0月门禁，须锁仓隔离)"),
    ("B-TM-09B", "NB-DB01", date(2026, 4, 15), date(2028, 10, 15), 4200, 0, "主发合规批次(剩24.4月>=18.0月门禁)"),
    ("B-TM-10", "NB-DB02", date(2026, 5, 10), date(2028, 11, 10), 2400, 0, "常规合格批次"),
    ("B-TM-11", "FW-80", date(2026, 6, 1), date(2028, 12, 1), 4600, 0, "常规合格批次"),
    ("B-TM-12", "MP-60", date(2026, 3, 20), date(2028, 9, 20), 1800, 1, "常规合格批次"),
]
for b in TM_BATCHES:
    add_batch(b[0], "WH-TM-HZ", b[1], b[2], b[3], b[4], b[5], b[6])

# 2) WH-JD-ZY (6条) & WH-JD-POP (6条)
JD_ZY_BATCHES = [
    ("B-JDZ-01", "BS-300", date(2026, 1, 12), date(2028, 7, 12), 2300, 0, "自营入仓合格批次"),
    ("B-JDZ-02", "CM-50", date(2026, 2, 18), date(2028, 8, 18), 2800, 1, "库存充足但近期自营入仓履约波动"),
    ("B-JDZ-03", "BL-200", date(2025, 10, 5), date(2027, 10, 5), 1400, 0, "剩余效期11.8个月(<12.0自营门禁差0.2月)"),
    ("B-JDZ-04", "NB-DB01", date(2026, 5, 20), date(2028, 11, 20), 3800, 0, "自营入仓合格批次"),
    ("B-JDZ-05", "NB-DB02", date(2026, 4, 8), date(2028, 10, 8), 2100, 0, "自营入仓合格批次"),
    ("B-JDZ-06", "FW-80", date(2026, 6, 18), date(2028, 12, 18), 3900, 0, "自营入仓合格批次"),
]
for b in JD_ZY_BATCHES:
    add_batch(b[0], "WH-JD-ZY", b[1], b[2], b[3], b[4], b[5], b[6])

JD_POP_BATCHES = [
    ("B-JDP-01", "BS-310", date(2026, 3, 1), date(2028, 9, 1), 1600, 0, "POP商家仓合格批次"),
    ("B-JDP-02", "SW-01", date(2026, 5, 1), None, 860, 0, "纯棉织品长期非效期管控"),
    ("B-JDP-03", "SW-02", date(2026, 8, 15), None, 1550, 0, "纯棉织品长期非效期管控"),
    ("B-JDP-04", "SW-04", date(2026, 7, 1), None, 1150, 0, "纯棉织品长期非效期管控"),
    ("B-JDP-05", "SW-03", date(2024, 6, 1), None, 310, 0, "夏凉滞销积压尾货"),
    ("B-JDP-06", "MP-60", date(2026, 4, 10), date(2028, 10, 10), 1500, 0, "POP商家仓合格批次"),
]
for b in JD_POP_BATCHES:
    add_batch(b[0], "WH-JD-POP", b[1], b[2], b[3], b[4], b[5], b[6])

# 3) WH-HZ-MAIN (微信小程序私域杭州总仓，10条)
WX_BATCHES = [
    ("B-WX-01", "BS-300", date(2026, 1, 15), date(2028, 7, 15), 1450, 0, "私域总仓合格批次"),
    ("B-WX-02", "BS-310", date(2026, 2, 20), date(2028, 8, 20), 1100, 0, "私域总仓合格批次"),
    ("B-WX-03", "CM-50", date(2026, 3, 12), date(2028, 9, 12), 1850, 0, "私域总仓合格批次"),
    ("B-WX-04", "BL-200", date(2026, 4, 1), date(2028, 10, 1), 1250, 0, "私域总仓合格批次"),
    ("B-WX-05", "SW-01", date(2026, 5, 10), None, 620, 0, "纯棉织品长期非效期管控"),
    ("B-WX-06", "SW-02", date(2026, 8, 20), None, 950, 0, "纯棉织品长期非效期管控"),
    ("B-WX-07", "SW-03", date(2024, 5, 25), None, 260, 0, "夏凉滞销积压尾货"),
    ("B-WX-08", "NB-DB01", date(2026, 5, 1), date(2028, 11, 1), 2400, 0, "私域总仓合格批次"),
    ("B-WX-09", "FW-80", date(2026, 6, 15), date(2028, 12, 15), 2600, 0, "私域总仓合格批次"),
    ("B-WX-10", "MP-60", date(2026, 4, 15), date(2028, 10, 15), 980, 0, "私域总仓合格批次"),
]
for b in WX_BATCHES:
    add_batch(b[0], "WH-HZ-MAIN", b[1], b[2], b[3], b[4], b[5], b[6])

# 4) WH-SH-S01 (上海静安直营旗舰店，7条)
SH_BATCHES = [
    ("B-SH-01", "BS-300", date(2025, 9, 1), date(2028, 3, 1), 420, 0, "上海前置仓合格批次"),
    ("B-SH-02", "CM-50", date(2025, 11, 1), date(2028, 5, 1), 540, 0, "上海前置仓合格批次"),
    ("B-SH-03", "BL-200", date(2025, 10, 1), date(2028, 4, 1), 360, 0, "上海前置仓合格批次"),
    ("B-SH-04", "SW-01", date(2026, 6, 1), None, 136, 2, "门店库存仅136件(覆盖13.6天<14.0天差4件)"),
    ("B-SH-05", "SW-02", date(2026, 8, 25), None, 310, 0, "上海前置仓充足现货"),
    ("B-SH-06", "NB-DB01", date(2026, 3, 15), date(2028, 9, 15), 680, 0, "上海前置仓合格批次"),
    ("B-SH-07", "MP-60", date(2026, 1, 10), date(2028, 7, 10), 280, 0, "上海前置仓合格批次"),
]
for b in SH_BATCHES:
    add_batch(b[0], "WH-SH-S01", b[1], b[2], b[3], b[4], b[5], b[6])

# 5) WH-CD-S01 (成都春熙直营旗舰店，8条，含BS-300双批次)
CD_BATCHES = [
    ("B-CD-01A", "BS-300", date(2024, 12, 15), date(2027, 6, 15), 180, 0, "门店临期批次(剩8.1月<9.0月门禁被剔除)"),
    ("B-CD-01B", "BS-300", date(2025, 8, 25), date(2028, 2, 25), 120, 1, "合规批次仅120件(剩16.6月，覆盖8.0天<14.0天)"),
    ("B-CD-02", "BS-310", date(2025, 11, 15), date(2028, 5, 15), 340, 0, "成都前置仓合格批次"),
    ("B-CD-03", "CM-50", date(2025, 12, 10), date(2028, 6, 10), 460, 0, "成都前置仓合格批次"),
    ("B-CD-04", "BL-200", date(2025, 10, 20), date(2028, 4, 20), 320, 1, "合规库存足但近30天同城履约仅88.5%"),
    ("B-CD-05", "SW-02", date(2026, 8, 28), None, 260, 0, "成都前置仓充足现货"),
    ("B-CD-06", "NB-DB01", date(2026, 4, 1), date(2028, 10, 1), 620, 0, "成都前置仓合格批次"),
    ("B-CD-07", "FW-80", date(2026, 5, 10), date(2028, 11, 10), 750, 0, "成都前置仓合格批次"),
]
for b in CD_BATCHES:
    add_batch(b[0], "WH-CD-S01", b[1], b[2], b[3], b[4], b[5], b[6])


# ============ 4. 48 个 SKU × 渠道提报单元明细（附件02 + 前15天价格监控基准源数据） ============
# (unit_id, sku, ch_id, fulfill_mode, list_promo_price, p15_min_price, p15_min_date, plat_sub, brand_sub, daily_qty, fulfill_rate)
UNITS_RAW = [
    # 一、CH-TM 天猫官方旗舰店（12单元）
    ("U-01", "BS-300", "CH-TM", "天猫RDC直发", 62.00, 58.00, "2026-10-06", 4.00, 5.00, 140, 0.942),
    ("U-02", "BS-310", "CH-TM", "天猫RDC直发", 59.00, 58.00, "2026-10-08", 3.50, 5.00, 85, 0.918),
    ("U-03", "CM-50",  "CH-TM", "天猫RDC直发", 51.00, 48.00, "2026-10-04", 3.00, 5.00, 160, 0.955),
    ("U-04", "BL-200", "CH-TM", "天猫RDC直发", 81.00, 76.00, "2026-10-09", 5.00, 7.00, 110, 0.931),
    ("U-05", "SW-01",  "CH-TM", "天猫RDC直发", 125.00, 118.00, "2026-10-05", 6.00, 10.00, 52, 0.905),
    ("U-06", "SW-02",  "CH-TM", "天猫RDC直发", 206.00, 195.00, "2026-10-07", 10.00, 16.00, 95, 0.948),
    ("U-07", "SW-04",  "CH-TM", "天猫RDC直发", 162.00, 154.00, "2026-10-10", 8.00, 12.00, 68, 0.922),
    ("U-08", "SW-03",  "CH-TM", "天猫RDC直发", 96.00, 89.00, "2026-10-03", 4.00, 8.00, 22, 0.880),
    ("U-09", "NB-DB01","CH-TM", "天猫RDC直发", 74.00, 71.00, "2026-10-11", 4.00, 5.00, 200, 0.961),
    ("U-10", "NB-DB02","CH-TM", "天猫RDC直发", 89.00, 84.00, "2026-10-06", 4.00, 4.00, 115, 0.925),
    ("U-11", "FW-80",  "CH-TM", "天猫RDC直发", 44.00, 42.00, "2026-10-12", 2.00, 4.00, 220, 0.950),
    ("U-12", "MP-60",  "CH-TM", "天猫RDC直发", 36.00, 34.00, "2026-10-05", 1.50, 2.50, 90, 0.900),

    # 二、CH-JD 京东自营与POP（12单元：6自营 + 6 POP）
    ("U-13", "BS-300", "CH-JD", "京东自营入仓", 61.50, 58.00, "2026-10-05", 4.00, 5.00, 125, 0.946),
    ("U-14", "CM-50",  "CH-JD", "京东自营入仓", 50.50, 48.00, "2026-10-07", 3.00, 4.50, 145, 0.882),
    ("U-15", "BL-200", "CH-JD", "京东自营入仓", 80.50, 76.00, "2026-10-06", 5.00, 6.50, 85, 0.935),
    ("U-16", "NB-DB01","CH-JD", "京东自营入仓", 74.50, 71.00, "2026-10-10", 4.00, 6.00, 190, 0.952),
    ("U-17", "NB-DB02","CH-JD", "京东自营入仓", 86.00, 83.00, "2026-10-08", 4.50, 5.50, 110, 0.930),
    ("U-18", "FW-80",  "CH-JD", "京东自营入仓", 43.50, 41.50, "2026-10-11", 2.00, 3.50, 195, 0.948),
    ("U-19", "BS-310", "CH-JD", "京东POP商家仓", 60.00, 58.00, "2026-10-04", 3.00, 5.00, 75, 0.896),
    ("U-20", "SW-01",  "CH-JD", "京东POP商家仓", 126.00, 118.00, "2026-10-09", 6.00, 10.00, 45, 0.888),
    ("U-21", "SW-02",  "CH-JD", "京东POP商家仓", 188.00, 188.00, "2026-10-12", 10.00, 18.00, 80, 0.912),
    ("U-22", "SW-04",  "CH-JD", "京东POP商家仓", 164.00, 155.00, "2026-10-06", 8.00, 12.00, 55, 0.902),
    ("U-23", "SW-03",  "CH-JD", "京东POP商家仓", 95.00, 89.00, "2026-10-03", 4.00, 8.00, 18, 0.865),
    ("U-24", "MP-60",  "CH-JD", "京东POP商家仓", 36.00, 34.00, "2026-10-05", 1.50, 2.50, 70, 0.875),

    # 三、CH-WX 微信小程序私域（10单元，全额品牌承担券 plat_sub=0）
    ("U-25", "BS-300", "CH-WX", "私域总仓直发", 60.00, 58.00, "2026-10-06", 0.00, 5.00, 78, 0.915),
    ("U-26", "BS-310", "CH-WX", "私域总仓直发", 58.00, 57.00, "2026-10-08", 0.00, 5.50, 55, 0.902),
    ("U-27", "CM-50",  "CH-WX", "私域总仓直发", 49.00, 48.00, "2026-10-05", 0.00, 4.50, 85, 0.934),
    ("U-28", "BL-200", "CH-WX", "私域总仓直发", 79.00, 76.00, "2026-10-09", 0.00, 7.00, 62, 0.908),
    ("U-29", "SW-01",  "CH-WX", "私域总仓直发", 122.00, 118.00, "2026-10-07", 0.00, 8.00, 32, 0.895),
    ("U-30", "SW-02",  "CH-WX", "私域总仓直发", 198.00, 192.00, "2026-10-10", 0.00, 12.00, 48, 0.928),
    ("U-31", "SW-03",  "CH-WX", "私域总仓直发", 92.00, 88.00, "2026-10-04", 0.00, 6.00, 14, 0.840),
    ("U-32", "NB-DB01","CH-WX", "私域总仓直发", 73.00, 71.00, "2026-10-11", 0.00, 6.00, 120, 0.940),
    ("U-33", "FW-80",  "CH-WX", "私域总仓直发", 43.50, 39.90, "2026-10-13", 0.00, 10.00, 130, 0.910),
    ("U-34", "MP-60",  "CH-WX", "私域总仓直发", 35.00, 34.00, "2026-10-05", 0.00, 2.50, 50, 0.860),

    # 四、SH-S01 上海静安直营旗舰店（7单元，同城消费券）
    ("U-35", "BS-300", "SH-S01", "上海同城门店现货", 62.00, 58.00, "2026-10-05", 4.00, 4.00, 18, 0.952),
    ("U-36", "CM-50",  "SH-S01", "上海同城门店现货", 51.00, 48.00, "2026-10-06", 3.00, 4.00, 24, 0.964),
    ("U-37", "BL-200", "SH-S01", "上海同城门店现货", 82.00, 76.00, "2026-10-08", 5.00, 6.00, 16, 0.938),
    ("U-38", "SW-01",  "SH-S01", "上海同城门店现货", 126.00, 118.00, "2026-10-09", 6.00, 8.00, 10, 0.940),
    ("U-39", "SW-02",  "SH-S01", "上海同城门店现货", 204.00, 195.00, "2026-10-10", 10.00, 12.00, 15, 0.958),
    ("U-40", "NB-DB01","SH-S01", "上海同城门店现货", 75.00, 71.00, "2026-10-12", 4.00, 5.00, 30, 0.948),
    ("U-41", "MP-60",  "SH-S01", "上海同城门店现货", 36.00, 34.00, "2026-10-04", 1.50, 2.00, 12, 0.930),

    # 五、CD-S01 成都春熙直营旗舰店（7单元，同城消费券）
    ("U-42", "BS-300", "CD-S01", "成都同城门店现货", 62.00, 58.00, "2026-10-05", 4.00, 4.00, 15, 0.940),
    ("U-43", "BS-310", "CD-S01", "成都同城门店现货", 57.50, 57.00, "2026-10-07", 3.50, 3.50, 16, 0.932),
    ("U-44", "CM-50",  "CD-S01", "成都同城门店现货", 50.00, 48.00, "2026-10-06", 3.00, 3.50, 20, 0.955),
    ("U-45", "BL-200", "CD-S01", "成都同城门店现货", 82.00, 76.00, "2026-10-09", 5.00, 5.50, 14, 0.885),
    ("U-46", "SW-02",  "CD-S01", "成都同城门店现货", 204.00, 195.00, "2026-10-10", 10.00, 12.00, 14, 0.945),
    ("U-47", "NB-DB01","CD-S01", "成都同城门店现货", 75.00, 71.00, "2026-10-12", 4.00, 3.00, 26, 0.950),
    ("U-48", "FW-80",  "CD-S01", "成都同城门店现货", 42.50, 41.00, "2026-10-11", 2.00, 3.50, 32, 0.928),
]


# ============ 5. 规则引擎（从源数据自下而上计算，供生成与独立复算共享） ============
RULES_DEF = [
    ("SEL-01a", "SKU经济毛利门槛", "SKU级准入", "基础毛利率 = (MSRP - COGS) / MSRP >= 45.0%",
     "低毛利日常耗材无法覆盖大促让利与履约费；直接淘汰全渠道提报"),
    ("SEL-01b", "SKU历史补贴绩效", "SKU级准入", "上期618补贴ROI >= 1.20 且 核销率 >= 75.0%",
     "上期ROI<1.20或核销低迷说明消费券拉动失效；整SKU出局"),
    ("SEL-01c", "SKU质量退货门槛", "SKU级准入", "近90天全渠道退货率 <= 8.0%",
     "高退货率放大不可逆补贴损失与逆向履约成本"),
    ("SEL-01d", "SKU生命周期与老化", "SKU级准入", "非「淘汰/清仓期」且 老化积压风险 =「否」",
     "清仓尾货禁止纳入百亿补贴/同城消费券主推池"),
    ("SEL-02", "分仓分店效期剩余月数门禁", "仓配效期硬闸门",
     "非效期管控(睡袋)免检；受管控品按履约模式要求：天猫/京东(洗护>=12.0月, 耗材>=18.0月)、私域/同城门店(洗护>=9.0月, 耗材>=12.0月)。仅累加合格批次库存；剩余月数=ROUND((到期日-2026-10-15)/30, 1)",
     "剔除临期/次临期批次后若合格库存=0则直接SEL-02拦截；若部分剔除后导致覆盖<14天则触发SEL-02+SEL-04a联动拦截；若仍>=14天则通过并标预警"),
    ("SEL-03a", "大促前15天防破价红线", "价格防破价硬闸门",
     "消费者到手价 = 报名价 - 平台补贴 - 品牌让利；须同时满足 到手价 >= 品牌控价底线 且 到手价 >= ROUND(前15天最低成交价 * 0.88, 2)（即降幅<=12.0%）",
     "防止大促击穿品牌日常价盘与平台前15天最低价触发价保赔付"),
    ("SEL-03b", "渠道最小真降幅门槛", "价格真实性硬闸门",
     "较前15天低价真降幅 = (前15天低价 - 到手价)/前15天低价 >= 渠道门槛（天猫/京东 >= 5.0%，私域/上海/成都 >= 3.0%）",
     "防止虚标报名价、对日常最低价伪降价蹭百亿补贴流量"),
    ("SEL-03c", "补贴后净毛利率底线", "单件盈利硬闸门",
     "品牌实收 = 报名价 - 品牌让利；佣金 = ROUND(到手价 * 佣金率, 2)；单件净毛利 = 品牌实收 - COGS - 履约费 - 佣金；净毛利率 = 净毛利 / 品牌实收 >= 25.0%",
     "确保补贴后单件仍保持>=25.0%健康贡献毛利，杜绝亏损补贴"),
    ("SEL-04a", "14天有效合规库存覆盖", "库存履约硬闸门",
     "有效可售覆盖天数 = ROUND(效期合规有效库存 / 预估日均销量, 2) >= 14.0 天（活动期2026-11-01~11-14共14天）",
     "覆盖不足14天将导致大促中途断货浪费坑位；在途未入库不计入"),
    ("SEL-04b", "仓店现货履约率门禁", "库存履约硬闸门",
     "近30天现货履约率 >= 履约模式要求（京东自营>=90.0%、上海/成都同城门店>=92.0%、天猫RDC/京东POP>=85.0%、私域总仓>=80.0%）",
     "同城消费券与京东自营对当日履约准时率敏感，未达红线一票否决"),
    ("SEL-05", "渠道坑位排名、备选池与递补机制", "竞争排序与递补",
     "通过SEL-01~04全部硬闸门的单元在渠道内按「补贴后净毛利率降序 → 单件品牌让利升序 → 历史ROI降序 → 单元ID升序」排名：前K名(天猫5/京东5/私域5/上海3/成都3)正式入选，其余按上限(3/3/3/2/2)入备选池；递补须满足：替补双端14天补贴 <= 退出释放预算 + 渠道预留预算余量",
     "严格控制各渠道坑位与双端14天补贴预算池(合计¥242,000.00)；并监控纯毛利率排序对高ROI引流耗材的挤压风险"),
]

AC_DEF = [
    ("AC-01", "基准时间与纯CNY口径", "筛选基准2026-10-15，活动14天(2026-11-01~11-14)，前15天监控(2026-10-01~10-15)，全流程纯CNY人民币无外币"),
    ("AC-02", "48单元全量判定覆盖", "覆盖12个国内SKU×5大渠道共48个提报单元，入选+备选+排除=48，5渠道21坑位满配"),
    ("AC-03", "效期剩余月数与多批次隔离", "精确识别U-15(11.8月<12.0月)、U-42(180件8.1月剔除后仅剩120件=8.0天)、U-09(900件16.7月隔离后4,200件仍过线)"),
    ("AC-04", "前15天防破价与真降幅拦截", "精确识别U-02(-12.93%破价)、U-10(-3.57%真降幅不足)、U-21(-14.89%且<¥168双破价)、U-33(-16.04%<¥35且毛利率24.78%<25%)"),
    ("AC-05", "同城现货率与覆盖天数边界", "精确识别U-38(136件/10=13.6天<14.0差4件)、U-14(自营履约88.2%<90%)、U-45(同城履约88.5%<92%)"),
    ("AC-06", "备选池与预算余量校核", "列出11个备选单元顺位与双端补贴金额，校验递补预算约束(如CH-TM余¥7,340时U-09需¥25,200)"),
    ("AC-07", "高ROI耗材排挤风险洞察", "指出NB-DB01(ROI 2.45最高/核销94%最高)5/5渠道过闸门却全落备选，量化对比绝对净毛利与GMV差距并提规则修订"),
    ("AC-08", "多Sheet公式审计工作簿", "交付物6个Sheet含真实Excel公式且与stats.json、附件01~05零误差勾稽"),
]


def evaluate_all(skus_map, ch_map, mode_map, batches_list, units_list):
    """纯函数式规则引擎：既用于内存主数据计算，也用于从磁盘读取的Excel数据独立复算！"""
    batches_by_ws = defaultdict(list)
    for b in batches_list:
        batches_by_ws[(b["wh_code"], b["sku"])].append(b)

    # 1. SKU级 SEL-01
    sku_eval = {}
    for sku, s in skus_map.items():
        p_01a = s["base_margin"] >= 0.45
        p_01b = (s["hist_roi"] >= 1.20) and (s["hist_redeem_rate"] >= 0.75)
        p_01c = s["hist_return_rate"] <= 0.08
        p_01d = (s["lifecycle"] != "淘汰/清仓期") and (s["aging_risk"] == "否")
        pass_01 = p_01a and p_01b and p_01c and p_01d
        reasons = []
        if not p_01a:
            reasons.append(f"SEL-01a基础毛利率{s['base_margin']*100:.2f}%<45.0%")
        if not p_01b:
            reasons.append(f"SEL-01b上期ROI={s['hist_roi']:.2f}(<1.20)且核销率={s['hist_redeem_rate']*100:.1f}%(<75.0%)")
        if not p_01c:
            reasons.append(f"SEL-01c退货率{s['hist_return_rate']*100:.1f}%>8.0%")
        if not p_01d:
            reasons.append(f"SEL-01d生命周期={s['lifecycle']}/老化风险={s['aging_risk']}")
        sku_eval[sku] = {
            "pass_01a": p_01a, "pass_01b": p_01b, "pass_01c": p_01c, "pass_01d": p_01d,
            "pass_01": pass_01, "fail_reasons_01": reasons,
        }

    # 2. 48单元硬闸门计算
    units_eval = []
    for u in units_list:
        uid = u["unit_id"]
        sku = u["sku"]
        ch_id = u["ch_id"]
        mode_name = u["fulfill_mode"]
        s = skus_map[sku]
        se = sku_eval[sku]
        ch = ch_map[ch_id]
        m = mode_map[mode_name]
        wh = m["wh_code"]

        lp = Decimal(str(u["list_promo_price"]))
        p15 = Decimal(str(u["p15_min_price"]))
        psub = Decimal(str(u["plat_sub"]))
        bsub = Decimal(str(u["brand_sub"]))
        dq = int(u["daily_qty"])
        fr = float(u["fulfill_rate"])

        # 价格与单位经济
        final_price = f2(lp - psub - bsub)
        brand_rev = f2(lp - bsub)
        comm_fee = f2(Decimal(str(final_price)) * Decimal(str(m["comm_rate"])))
        net_margin_cny = f2(Decimal(str(brand_rev)) - Decimal(str(s["cogs"])) - Decimal(str(m["fulfill_fee"])) - Decimal(str(comm_fee)))
        net_margin_rate = f4(Decimal(str(net_margin_cny)) / Decimal(str(brand_rev)))
        disc_vs_p15 = f4((p15 - Decimal(str(final_price))) / p15)
        anti_dump_floor = f2(p15 * Decimal("0.88"))

        # 批次效期与有效库存
        bs = batches_by_ws[(wh, sku)]
        if s["shelf_ctrl"] == "否":
            req_months = 0.0
        elif s["cat1"] == "敏肌洗护":
            req_months = m["shelf_xihu_m"]
        else:
            req_months = m["shelf_haocai_m"]

        phys_stock = sum(int(x["stock_qty"]) for x in bs)
        elig_stock = 0
        isol_stock = 0
        min_elig_m = None
        min_all_m = None
        for x in bs:
            rm = x["rem_months"]
            if rm is not None:
                min_all_m = rm if min_all_m is None else min(min_all_m, rm)
            if rm is None or rm >= req_months:
                elig_stock += int(x["stock_qty"])
                if rm is not None:
                    min_elig_m = rm if min_elig_m is None else min(min_elig_m, rm)
            else:
                isol_stock += int(x["stock_qty"])

        cov_phys_days = f2(Decimal(phys_stock) / Decimal(dq))
        cov_elig_days = f2(Decimal(elig_stock) / Decimal(dq))

        # 门禁判定（全部独立计算布尔，便于审计，汇总时 SEL-01 未过直接归类 SKU 淘汰）
        pass_01 = se["pass_01"]
        pass_02 = (s["shelf_ctrl"] == "否") or (elig_stock > 0 and cov_elig_days >= 14.0) or (elig_stock > 0 and isol_stock == 0)
        # 更精确的 SEL-02 语义：如果存在因效期不合格被剔除的库存，且(合格库存==0 或 因剔除临期批次导致合格覆盖跌破14天而物理覆盖>=14天)，即效期门禁失败!
        if s["shelf_ctrl"] == "否":
            pass_02 = True
        elif elig_stock == 0:
            pass_02 = False
        elif isol_stock > 0 and cov_elig_days < 14.0 and cov_phys_days >= 14.0:
            pass_02 = False
        else:
            pass_02 = True

        pass_03a = (final_price >= s["price_floor"]) and (final_price >= anti_dump_floor)
        pass_03b = disc_vs_p15 >= ch["min_disc_rate"]
        pass_03c = net_margin_rate >= 0.25
        pass_04a = cov_elig_days >= 14.0
        pass_04b = fr >= m["min_fulfill_rate"]

        pass_all_hard = pass_01 and pass_02 and pass_03a and pass_03b and pass_03c and pass_04a and pass_04b

        # 14天规模指标（潜在/全口径 vs 入选后激活口径）
        qty_14d = dq * PROMO_DAYS
        bsub_14d = f2(bsub * Decimal(qty_14d))
        psub_14d = f2(psub * Decimal(qty_14d))
        dual_sub_14d = f2(Decimal(str(bsub_14d)) + Decimal(str(psub_14d)))
        gmv_14d = f2(Decimal(str(final_price)) * Decimal(qty_14d))
        net_profit_14d = f2(Decimal(str(net_margin_cny)) * Decimal(qty_14d))

        fail_codes = []
        fail_descs = []
        if not pass_01:
            fail_codes.append("SEL-01")
            fail_descs.extend(se["fail_reasons_01"])
        else:
            if not pass_02:
                fail_codes.append("SEL-02")
                if elig_stock == 0:
                    fail_descs.append(f"SEL-02效期剩余{min_all_m:.1f}月<{req_months:.1f}月(可用0件)")
                else:
                    fail_descs.append(f"SEL-02剔除临期{isol_stock}件({min_all_m:.1f}月<{req_months:.1f}月)后合格仅{elig_stock}件")
            if not pass_03a:
                fail_codes.append("SEL-03a")
                sub_pts = []
                if final_price < anti_dump_floor:
                    sub_pts.append(f"较15天低价¥{float(p15):.2f}降{disc_vs_p15*100:.2f}%>12.0%(破¥{anti_dump_floor:.2f}红线)")
                if final_price < s["price_floor"]:
                    sub_pts.append(f"到手¥{final_price:.2f}<控价底线¥{s['price_floor']:.2f}")
                fail_descs.append("SEL-03a防破价拦截(" + "且".join(sub_pts) + ")")
            if not pass_03b:
                fail_codes.append("SEL-03b")
                fail_descs.append(f"SEL-03b真降幅{disc_vs_p15*100:.2f}%<{ch['min_disc_rate']*100:.1f}%渠道下限")
            if not pass_03c:
                fail_codes.append("SEL-03c")
                fail_descs.append(f"SEL-03c补贴后净毛利率{net_margin_rate*100:.2f}%<25.0%")
            if not pass_04a:
                fail_codes.append("SEL-04a")
                fail_descs.append(f"SEL-04a有效覆盖{cov_elig_days:.1f}天<14.0天(缺{dq*14 - elig_stock}件)")
            if not pass_04b:
                fail_codes.append("SEL-04b")
                fail_descs.append(f"SEL-04b履约率{fr*100:.1f}%<{m['min_fulfill_rate']*100:.1f}%")

        warn_note = ""
        if pass_all_hard and isol_stock > 0:
            warn_note = f"多批次隔离预警：已隔离{isol_stock}件({min_all_m:.1f}月<{req_months:.1f}月)，合规{elig_stock}件覆盖{cov_elig_days:.1f}天达标"

        units_eval.append({
            "unit_id": uid, "sku": sku, "sku_name": s["name"], "cat1": s["cat1"],
            "ch_id": ch_id, "ch_name": ch["ch_name"], "fulfill_mode": mode_name, "wh_code": wh,
            "cogs": s["cogs"], "msrp": s["msrp"], "price_floor": s["price_floor"],
            "base_margin": s["base_margin"], "hist_roi": s["hist_roi"],
            "hist_redeem_rate": s["hist_redeem_rate"], "hist_return_rate": s["hist_return_rate"],
            "aging_risk": s["aging_risk"], "shelf_ctrl": s["shelf_ctrl"], "req_months": req_months,
            "list_promo_price": float(lp), "p15_min_price": float(p15), "p15_min_date": u["p15_min_date"],
            "plat_sub": float(psub), "brand_sub": float(bsub), "final_price": final_price,
            "brand_rev": brand_rev, "comm_rate": m["comm_rate"], "comm_fee": comm_fee,
            "fulfill_fee": m["fulfill_fee"], "net_margin_cny": net_margin_cny,
            "net_margin_rate": net_margin_rate, "disc_vs_p15": disc_vs_p15,
            "anti_dump_floor": anti_dump_floor,
            "daily_qty": dq, "qty_14d": qty_14d,
            "phys_stock": phys_stock, "elig_stock": elig_stock, "isol_stock": isol_stock,
            "min_all_m": min_all_m, "min_elig_m": min_elig_m,
            "cov_phys_days": cov_phys_days, "cov_elig_days": cov_elig_days,
            "fulfill_rate": fr, "min_fulfill_rate": m["min_fulfill_rate"],
            "pass_01": pass_01, "pass_02": pass_02,
            "pass_03a": pass_03a, "pass_03b": pass_03b, "pass_03c": pass_03c,
            "pass_04a": pass_04a, "pass_04b": pass_04b,
            "pass_all_hard": pass_all_hard,
            "fail_codes": "+".join(fail_codes) if fail_codes else "",
            "fail_reason": "；".join(fail_descs) if fail_descs else (warn_note or "通过全部硬闸门"),
            "warn_note": warn_note,
            "bsub_14d": bsub_14d, "psub_14d": psub_14d, "dual_sub_14d": dual_sub_14d,
            "gmv_14d": gmv_14d, "net_profit_14d": net_profit_14d,
            "ch_rank": None, "backup_rank": None, "decision": "排除",
        })

    # 3. 渠道内排名截断 SEL-05
    for ch_id, ch in ch_map.items():
        passing = [x for x in units_eval if x["ch_id"] == ch_id and x["pass_all_hard"]]
        passing.sort(key=lambda x: (-x["net_margin_rate"], x["brand_sub"], -x["hist_roi"], x["unit_id"]))
        q = ch["quota"]
        bcap = ch["backup_cap"]
        for rank, x in enumerate(passing, 1):
            x["ch_rank"] = rank
            if rank <= q:
                x["decision"] = "入选"
            elif rank - q <= bcap:
                x["decision"] = "备选"
                x["backup_rank"] = rank - q
            else:
                x["decision"] = "排除"
                x["fail_codes"] = "SEL-05(备选上限)"
                x["fail_reason"] = f"通过硬闸门但渠道备选顺位#{rank-q}>上限{bcap}"

    return sku_eval, units_eval


# Build input dicts for evaluation
UNITS_INPUT = [
    {
        "unit_id": r[0], "sku": r[1], "ch_id": r[2], "fulfill_mode": r[3],
        "list_promo_price": r[4], "p15_min_price": r[5], "p15_min_date": r[6],
        "plat_sub": r[7], "brand_sub": r[8], "daily_qty": r[9], "fulfill_rate": r[10],
    }
    for r in UNITS_RAW
]

SKU_EVAL, UNITS_EVAL = evaluate_all(SKU_MAP, CH_MAP, MODE_MAP, BATCHES_RAW, UNITS_INPUT)


# ============ 6. 渠道 / SKU / 备选 / 风险汇总计算 ============
def compute_summaries(skus_map, sku_eval, ch_map, units_eval):
    ch_stats = {}
    for ch_id, ch in ch_map.items():
        cu = [x for x in units_eval if x["ch_id"] == ch_id]
        sel = [x for x in cu if x["decision"] == "入选"]
        bak = sorted([x for x in cu if x["decision"] == "备选"], key=lambda x: x["backup_rank"])
        exc = [x for x in cu if x["decision"] == "排除"]
        p01 = [x for x in cu if x["pass_01"]]
        phard = [x for x in cu if x["pass_all_hard"]]

        sel_bsub = sum2(x["bsub_14d"] for x in sel)
        sel_psub = sum2(x["psub_14d"] for x in sel)
        sel_dual = sum2(x["dual_sub_14d"] for x in sel)
        sel_gmv = sum2(x["gmv_14d"] for x in sel)
        sel_np = sum2(x["net_profit_14d"] for x in sel)
        rem_budget = f2(ch["budget_cap"] - sel_dual)
        assert rem_budget >= 0, f"{ch_id} budget exceeded: {sel_dual} > {ch['budget_cap']}"

        ch_stats[ch_id] = {
            "ch_id": ch_id, "ch_name": ch["ch_name"], "act_type": ch["act_type"],
            "quota": ch["quota"], "backup_cap": ch["backup_cap"], "budget_cap": ch["budget_cap"],
            "min_disc_rate": ch["min_disc_rate"],
            "candidates": len(cu), "pass_01": len(p01), "pass_hard": len(phard),
            "hard_blocked": len(p01) - len(phard),
            "selected": len(sel), "backup": len(bak), "excluded": len(exc),
            "sel_rate_of_cand": f4(len(sel) / len(cu)),
            "quota_fill_rate": f4(len(sel) / ch["quota"]),
            "sel_bsub_14d": sel_bsub, "sel_psub_14d": sel_psub, "sel_dual_14d": sel_dual,
            "budget_util_rate": f4(sel_dual / ch["budget_cap"]),
            "budget_rem": rem_budget,
            "sel_gmv_14d": sel_gmv, "sel_net_profit_14d": sel_np,
            "sel_units": [x["unit_id"] for x in sorted(sel, key=lambda z: z["ch_rank"])],
            "bak_units": [x["unit_id"] for x in bak],
            "exc_units": [x["unit_id"] for x in exc],
        }

    # SKU分布汇总
    sku_stats = {}
    for sku, s in skus_map.items():
        su = [x for x in units_eval if x["sku"] == sku]
        sku_stats[sku] = {
            "sku": sku, "name": s["name"], "cat1": s["cat1"],
            "base_margin": s["base_margin"], "hist_roi": s["hist_roi"],
            "hist_redeem_rate": s["hist_redeem_rate"], "hist_return_rate": s["hist_return_rate"],
            "pass_01": sku_eval[sku]["pass_01"],
            "submitted_ch": len(su),
            "pass_hard_ch": sum(1 for x in su if x["pass_all_hard"]),
            "selected_ch": sum(1 for x in su if x["decision"] == "入选"),
            "backup_ch": sum(1 for x in su if x["decision"] == "备选"),
            "excluded_ch": sum(1 for x in su if x["decision"] == "排除"),
            "selected_channels": [x["ch_id"] for x in su if x["decision"] == "入选"],
            "backup_channels": [x["ch_id"] for x in su if x["decision"] == "备选"],
            "excluded_channels": [(x["ch_id"], x["fail_codes"]) for x in su if x["decision"] == "排除"],
        }

    # 类目汇总
    cat_stats = {}
    for cat in ["敏肌洗护", "有机棉睡袋", "日用耗材"]:
        cu = [x for x in units_eval if x["cat1"] == cat]
        sel = [x for x in cu if x["decision"] == "入选"]
        cat_stats[cat] = {
            "candidates": len(cu),
            "pass_hard": sum(1 for x in cu if x["pass_all_hard"]),
            "selected": len(sel),
            "backup": sum(1 for x in cu if x["decision"] == "备选"),
            "excluded": sum(1 for x in cu if x["decision"] == "排除"),
            "sel_dual_14d": sum2(x["dual_sub_14d"] for x in sel),
            "sel_gmv_14d": sum2(x["gmv_14d"] for x in sel),
            "sel_net_profit_14d": sum2(x["net_profit_14d"] for x in sel),
        }

    # 备选池与替换校验
    backup_list = sorted(
        [x for x in units_eval if x["decision"] == "备选"],
        key=lambda x: ([c[0] for c in CHANNELS].index(x["ch_id"]), x["backup_rank"])
    )
    backup_details = []
    for b in backup_list:
        ch_id = b["ch_id"]
        rem = ch_stats[ch_id]["budget_rem"]
        min_drop_needed = max(0.0, f2(b["dual_sub_14d"] - rem))
        ch_sel_units = sorted([x for x in units_eval if x["ch_id"] == ch_id and x["decision"] == "入选"], key=lambda z: -z["ch_rank"])
        eligible_repl = [s["unit_id"] for s in ch_sel_units if s["dual_sub_14d"] + rem >= b["dual_sub_14d"]]
        blocked_repl = [s["unit_id"] for s in ch_sel_units if s["dual_sub_14d"] + rem < b["dual_sub_14d"]]
        backup_details.append({
            "unit_id": b["unit_id"], "ch_id": ch_id, "ch_name": b["ch_name"],
            "backup_rank": b["backup_rank"], "sku": b["sku"], "sku_name": b["sku_name"],
            "net_margin_rate": b["net_margin_rate"], "hist_roi": b["hist_roi"],
            "bsub_14d": b["bsub_14d"], "psub_14d": b["psub_14d"], "dual_sub_14d": b["dual_sub_14d"],
            "gmv_14d": b["gmv_14d"], "net_profit_14d": b["net_profit_14d"],
            "ch_budget_rem": rem, "min_drop_needed": min_drop_needed,
            "direct_replace_ok": eligible_repl, "budget_blocked_replace": blocked_repl,
        })

    # NB-DB01 vs 各渠道末位入选对比（量化排序口径冲突）
    nb_conflicts = []
    for ch_id in [c[0] for c in CHANNELS]:
        nb_u = next(x for x in units_eval if x["ch_id"] == ch_id and x["sku"] == "NB-DB01")
        last_sel = max([x for x in units_eval if x["ch_id"] == ch_id and x["decision"] == "入选"], key=lambda z: z["ch_rank"])
        nb_conflicts.append({
            "ch_id": ch_id, "ch_name": CH_MAP[ch_id]["ch_name"],
            "nb_unit": nb_u["unit_id"], "nb_rank": nb_u["ch_rank"], "nb_backup_rank": nb_u["backup_rank"],
            "nb_margin_rate": nb_u["net_margin_rate"], "nb_gmv_14d": nb_u["gmv_14d"],
            "nb_net_profit_14d": nb_u["net_profit_14d"], "nb_dual_sub_14d": nb_u["dual_sub_14d"],
            "last_sel_unit": last_sel["unit_id"], "last_sel_sku": last_sel["sku"],
            "last_sel_rank": last_sel["ch_rank"], "last_sel_margin_rate": last_sel["net_margin_rate"],
            "last_sel_roi": last_sel["hist_roi"], "last_sel_gmv_14d": last_sel["gmv_14d"],
            "last_sel_net_profit_14d": last_sel["net_profit_14d"], "last_sel_dual_sub_14d": last_sel["dual_sub_14d"],
            "delta_gmv_14d": f2(nb_u["gmv_14d"] - last_sel["gmv_14d"]),
            "delta_profit_14d": f2(nb_u["net_profit_14d"] - last_sel["net_profit_14d"]),
            "new_ch_dual_sub": f2(ch_stats[ch_id]["sel_dual_14d"] - last_sel["dual_sub_14d"] + nb_u["dual_sub_14d"]),
            "ch_budget_cap": CH_MAP[ch_id]["budget_cap"],
        })

    return ch_stats, sku_stats, cat_stats, backup_details, nb_conflicts


CH_STATS, SKU_STATS, CAT_STATS, BACKUP_DETAILS, NB_CONFLICTS = compute_summaries(SKU_MAP, SKU_EVAL, CH_MAP, UNITS_EVAL)


# ============ 7. Excel 表格辅助工具 ============
def style_sheet_table(ws, start_row, headers, rows, fmts=None, widths=None, header_fill=DARK_BLUE_FILL):
    fmts = fmts or {}
    ncol = len(headers)
    for c_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=start_row, column=c_idx, value=h)
        cell.fill = header_fill
        cell.font = HDR_WHITE_FONT if header_fill == DARK_BLUE_FILL else Font(bold=True, size=10)
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        cell.border = THIN_BORDER
    ws.row_dimensions[start_row].height = 28

    for r_off, row_vals in enumerate(rows, 1):
        r_idx = start_row + r_off
        for c_idx, val in enumerate(row_vals, 1):
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.font = DATA_FONT
            cell.border = THIN_BORDER
            cell.alignment = Alignment(
                wrap_text=True, vertical="center",
                horizontal="right" if isinstance(val, (int, float)) and not isinstance(val, bool) else (
                    "center" if c_idx == 1 else "left"
                )
            )
            if c_idx in fmts and val is not None and val != "":
                cell.number_format = fmts[c_idx]
    if widths:
        autowidth(ws, widths)
    return start_row + len(rows)


def apply_row_style(ws, row_idx, ncol, fill=None, font=None, fmts=None):
    for c_idx in range(1, ncol + 1):
        cell = ws.cell(row=row_idx, column=c_idx)
        if fill:
            cell.fill = fill
        if font:
            cell.font = font
        if fmts and c_idx in fmts:
            cell.number_format = fmts[c_idx]


# ============ 8. 生成 5 份输入附件 ============
def build_attachments():
    # ----- 附件01_国内SKU主数据与经济控价表.xlsx -----
    wb1 = openpyxl.Workbook()
    ws1a = wb1.active
    ws1a.title = "SKU主数据与经济指标"
    write_title(ws1a, f"棉朵BloomBaby 2026 双11国内12个核心SKU主数据与经济控价指标（基准 {ASOF_STR}，纯CNY）", 14)
    ws1a.cell(row=2, column=1, value="说明：基础毛利率 = (MSRP - COGS) / MSRP；品牌控价底线为全渠道绝对价格红线。").font = NOTE_FONT
    h1a = ["SKU编码", "商品名称", "一级类目", "二级品类", "规格型号", "生命周期",
           "采购成本COGS(CNY)", "建议零售价MSRP(CNY)", "品牌控价底线(CNY)", "基础毛利率",
           "老化积压风险", "是否效期管控", "单件毛重(kg)", "准入风控备注"]
    r1a = []
    for idx, row in enumerate(SKUS_RAW, 4):
        (sku, name, cat1, cat2, spec, lifecycle, cogs, msrp, pfloor, aging, sctrl, wkg,
         _hch, _hsub, _hgmv, _hred, _hret) = row
        note = "淘汰尾货高退货率" if aging == "是" else ("引流刚需大单品" if sku == "NB-DB01" else "正常主力在售")
        r1a.append([
            sku, name, cat1, cat2, spec, lifecycle, cogs, msrp, pfloor,
            f"=ROUND((H{idx}-G{idx})/H{idx},4)", aging, sctrl, wkg, note
        ])
    style_sheet_table(ws1a, 3, h1a, r1a, fmts={7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00", 10: "0.00%", 13: "0.00"},
                      widths=[11, 24, 12, 11, 18, 13, 16, 17, 16, 12, 13, 13, 13, 20])

    ws1b = wb1.create_sheet("前15天价格监控基准")
    write_title(ws1b, f"48个SKU×渠道单元大促前15天价格监控基准（窗口 {PRICE_WINDOW}，纯CNY）", 11)
    ws1b.cell(row=2, column=1, value="防破价12%红线 = ROUND(前15天最低成交价 * 0.88, 2)；大促到手价须同时 >= 品牌控价底线 与 防破价12%红线。").font = NOTE_FONT
    h1b = ["单元ID", "SKU编码", "商品名称", "渠道ID", "渠道名称", "监控窗口",
           "15天日常均价(CNY)", "前15天最低成交价(CNY)", "最低价发生日", "防破价12%红线(CNY)", "品牌控价底线(CNY)"]
    r1b = []
    for idx, u in enumerate(UNITS_INPUT, 4):
        s = SKU_MAP[u["sku"]]
        ch = CH_MAP[u["ch_id"]]
        avg15 = f2(u["p15_min_price"] * 1.05)
        r1b.append([
            u["unit_id"], u["sku"], s["name"], u["ch_id"], ch["ch_name"], PRICE_WINDOW,
            avg15, u["p15_min_price"], u["p15_min_date"],
            f"=ROUND(H{idx}*0.88,2)", s["price_floor"]
        ])
    style_sheet_table(ws1b, 3, h1b, r1b, fmts={7: "#,##0.00", 8: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00"},
                      widths=[10, 11, 24, 10, 20, 23, 17, 20, 13, 18, 17])
    wb1.save(os.path.join(ATT, "附件01_国内SKU主数据与经济控价表.xlsx"))

    # ----- 附件02_48单元提报报价与大促预估表.xlsx -----
    wb2 = openpyxl.Workbook()
    ws2a = wb2.active
    ws2a.title = "48单元提报明细"
    write_title(ws2a, f"2026 双11国内全渠道48个SKU×渠道提报报价与大促预估表（活动期 {PROMO_WINDOW}，共{PROMO_DAYS}天）", 14)
    ws2a.cell(row=2, column=1, value="消费者预估到手价 = 大促报名价 - 平台出资补贴 - 品牌让利补贴；微信小程序私域平台出资为0。").font = NOTE_FONT
    h2a = ["单元ID", "SKU编码", "商品名称", "渠道ID", "渠道名称", "履约模式",
           "大促报名价(CNY)", "前15天最低成交价(CNY)", "平台出资补贴(CNY/件)", "品牌让利补贴(CNY/件)",
           "预估到手价(CNY)", "预估日均销量(件/天)", "14天预估总销量(件)", "近30天履约率实绩"]
    r2a = []
    for idx, u in enumerate(UNITS_INPUT, 4):
        s = SKU_MAP[u["sku"]]
        ch = CH_MAP[u["ch_id"]]
        r2a.append([
            u["unit_id"], u["sku"], s["name"], u["ch_id"], ch["ch_name"], u["fulfill_mode"],
            u["list_promo_price"], u["p15_min_price"], u["plat_sub"], u["brand_sub"],
            f"=ROUND(G{idx}-I{idx}-J{idx},2)", u["daily_qty"], f"=L{idx}*{PROMO_DAYS}", u["fulfill_rate"]
        ])
    style_sheet_table(ws2a, 3, h2a, r2a,
                      fmts={7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00", 12: "#,##0", 13: "#,##0", 14: "0.0%"},
                      widths=[10, 11, 24, 10, 20, 18, 15, 19, 18, 18, 15, 18, 17, 16])

    ws2b = wb2.create_sheet("分渠道提报分布统计")
    write_title(ws2b, "五大国内渠道提报单元与预估销量分布统计", 6)
    h2b = ["渠道ID", "渠道名称", "提报单元数", "预估日均总销量(件)", "14天预估总销量(件)", "提报全口径双端补贴申领(CNY)"]
    r2b = []
    for idx, c in enumerate(CHANNELS, 4):
        cid = c[0]
        cu = [u for u in UNITS_INPUT if u["ch_id"] == cid]
        tot_dq = sum(u["daily_qty"] for u in cu)
        tot_raw_sub = sum2((u["plat_sub"] + u["brand_sub"]) * u["daily_qty"] * PROMO_DAYS for u in cu)
        r2b.append([
            cid, c[1], f"=COUNTIF('48单元提报明细'!$D$4:$D$51,A{idx})",
            f"=SUMIF('48单元提报明细'!$D$4:$D$51,A{idx},'48单元提报明细'!$L$4:$L$51)",
            f"=D{idx}*{PROMO_DAYS}", tot_raw_sub
        ])
    r2b.append(["合计", "国内5大渠道全口径", "=SUM(C4:C8)", "=SUM(D4:D8)", "=SUM(E4:E8)", "=SUM(F4:F8)"])
    end2b = style_sheet_table(ws2b, 3, h2b, r2b, fmts={3: "#,##0", 4: "#,##0", 5: "#,##0", 6: "#,##0.00"},
                              widths=[11, 22, 13, 18, 18, 25])
    apply_row_style(ws2b, end2b, 6, fill=TOTAL_FILL, font=BOLD_FONT)
    wb2.save(os.path.join(ATT, "附件02_48单元提报报价与大促预估表.xlsx"))

    # ----- 附件03_分仓门店批次效期与现货库存表.xlsx -----
    wb3 = openpyxl.Workbook()
    ws3a = wb3.active
    ws3a.title = "分仓分店批次效期台账"
    write_title(ws3a, f"棉朵BloomBaby 6大国内仓/门店50条批次效期与现货库存台账（快照 {ASOF_STR}）", 10)
    ws3a.cell(row=2, column=1, value="剩余月数 = IF(ISBLANK(到期日), \"非效期管控\", ROUND((到期日 - DATE(2026,10,15)) / 30, 1))；纯棉睡袋长期非效期管控。").font = NOTE_FONT
    h3a = ["批次ID", "仓/店编码", "仓/店名称", "SKU编码", "生产日期", "到期日",
           "距基准日剩余月数", "当前现货库存(件)", "近30天缺货次数", "批次质量与效期备注"]
    r3a = []
    for idx, b in enumerate(BATCHES_RAW, 4):
        r3a.append([
            b["batch_id"], b["wh_code"], b["wh_name"], b["sku"], b["prod_date"], b["exp_date"],
            f"=IF(ISBLANK(F{idx}),\"非效期管控\",ROUND((F{idx}-DATE(2026,10,15))/30,1))",
            b["stock_qty"], b["stockout_30d"], b["note"]
        ])
    end3a = style_sheet_table(ws3a, 3, h3a, r3a, fmts={5: "yyyy-mm-dd", 6: "yyyy-mm-dd", 7: "0.0", 8: "#,##0", 9: "#,##0"},
                              widths=[11, 13, 22, 11, 13, 13, 17, 16, 15, 42])

    ws3b = wb3.create_sheet("仓店物理库存汇总与口径")
    write_title(ws3b, "6大仓/店物理库存汇总与双11锁仓隔离口径说明", 6)
    h3b = ["仓/店编码", "仓/店名称", "对应履约模式", "含批次数", "物理总库存(件)", "口径与锁仓规则说明"]
    r3b = []
    for idx, m in enumerate(FULFILL_MODES, 4):
        whc = m[2]
        r3b.append([
            whc, m[3], m[0],
            f"=COUNTIF('分仓分店批次效期台账'!$B$4:$B${end3a},A{idx})",
            f"=SUMIF('分仓分店批次效期台账'!$B$4:$B${end3a},A{idx},'分仓分店批次效期台账'!$H$4:$H${end3a})",
            f"在途未入库不计入现货；效期不达标批次(如小于洗护{m[7]}月/耗材{m[8]}月)须锁仓隔离"
        ])
    r3b.append(["合计", "6大仓/店全口径", "-", "=SUM(D4:D9)", "=SUM(E4:E9)", "以2026-10-15现货冻结库存为唯一合法输入"])
    end3b = style_sheet_table(ws3b, 3, h3b, r3b, fmts={4: "#,##0", 5: "#,##0"},
                              widths=[13, 22, 18, 11, 16, 52])
    apply_row_style(ws3b, end3b, 6, fill=TOTAL_FILL, font=BOLD_FONT)
    wb3.save(os.path.join(ATT, "附件03_分仓门店批次效期与现货库存表.xlsx"))

    # ----- 附件04_渠道配额预算规则与上期绩效表.xlsx -----
    wb4 = openpyxl.Workbook()
    ws4a = wb4.active
    ws4a.title = "五大渠道配额与预算池"
    write_title(ws4a, "2026 双11国内5大渠道坑位配额、双端补贴预算池与最小降幅规则", 9)
    h4a = ["渠道ID", "渠道名称", "默认仓/店", "活动类型", "正式坑位上限",
           "双端14天预算池(CNY)", "备选池上限", "最小真降幅门槛", "渠道规则与同城说明"]
    r4a = [list(c) for c in CHANNELS]
    r4a.append(["合计", "国内5大渠道全口径", "-", "-", "=SUM(E4:E8)", "=SUM(F4:F8)", "=SUM(G4:G8)", "-", "预算池为平台+品牌双端14天总补贴上限"])
    end4a = style_sheet_table(ws4a, 3, h4a, r4a, fmts={5: "#,##0", 6: "#,##0.00", 7: "#,##0", 8: "0.0%"},
                              widths=[10, 20, 20, 16, 13, 20, 12, 15, 48])
    apply_row_style(ws4a, end4a, 9, fill=TOTAL_FILL, font=BOLD_FONT)

    ws4b = wb4.create_sheet("六大履约模式参数表")
    write_title(ws4b, "6种履约模式费率、履约成本、履约率门禁及效期剩余月数门槛", 11)
    h4b = ["履约模式", "所属渠道ID", "对应仓/店编码", "平台佣金/手续费率", "单件履约费(CNY)",
           "最低现货履约率门禁", "敏肌洗护效期门禁(月)", "日用耗材效期门禁(月)",
           "近30天总单量", "近30天准时履约单量", "仓店整体履约均值"]
    r4b = []
    for idx, m in enumerate(FULFILL_MODES, 4):
        r4b.append([m[0], m[1], m[2], m[4], m[5], m[6], m[7], m[8], m[9], m[10], f"=ROUND(J{idx}/I{idx},4)"])
    style_sheet_table(ws4b, 3, h4b, r4b,
                      fmts={4: "0.0%", 5: "#,##0.00", 6: "0.0%", 7: "0.0", 8: "0.0", 9: "#,##0", 10: "#,##0", 11: "0.00%"},
                      widths=[18, 12, 14, 17, 16, 18, 20, 20, 14, 18, 16])

    ws4c = wb4.create_sheet("上期618分SKU绩效台账")
    write_title(ws4c, "上期大促（2026年618）12个核心SKU补贴投入、ROI与退货率绩效", 8)
    h4c = ["SKU编码", "商品名称", "上期参补渠道数", "上期补贴投入(CNY)", "上期引导GMV(CNY)",
           "上期补贴ROI", "上期核销率", "近90天退货率"]
    r4c = []
    for idx, row in enumerate(SKUS_RAW, 4):
        sku, name, *_mid, hch, hsub, hgmv, hred, hret = row
        r4c.append([sku, name, hch, hsub, hgmv, f"=ROUND(E{idx}/D{idx},2)", hred, hret])
    r4c.append(["合计/均值", "12个核心SKU", "-", "=SUM(D4:D15)", "=SUM(E4:E15)", "=ROUND(E16/D16,2)", "=AVERAGE(G4:G15)", "=AVERAGE(H4:H15)"])
    end4c = style_sheet_table(ws4c, 3, h4c, r4c,
                              fmts={3: "#,##0", 4: "#,##0.00", 5: "#,##0.00", 6: "0.00", 7: "0.0%", 8: "0.0%"},
                              widths=[11, 24, 15, 18, 18, 13, 13, 14])
    apply_row_style(ws4c, end4c, 8, fill=TOTAL_FILL, font=BOLD_FONT)
    wb4.save(os.path.join(ATT, "附件04_渠道配额预算规则与上期绩效表.xlsx"))

    # ----- 附件05_筛选规则引擎口径与验收标准.xlsx -----
    wb5 = openpyxl.Workbook()
    ws5a = wb5.active
    ws5a.title = "SEL-01至SEL-05规则口径"
    write_title(ws5a, f"2026 双11国内全渠道补贴对象筛选规则引擎口径（基准 {ASOF_STR}，纯CNY）", 5)
    ws5a.cell(row=2, column=1, value="全局参数锁定：基准日=2026-10-15；活动期=2026-11-01~11-14(14天)；前15天窗口=2026-10-01~10-15；唯一货币=CNY人民币。").font = NOTE_FONT
    h5a = ["规则编号", "规则名称", "所属层级", "权威公式与硬性阈值", "执行与边界判定说明"]
    r5a = [list(x) for x in RULES_DEF]
    style_sheet_table(ws5a, 3, h5a, r5a, widths=[12, 22, 16, 48, 48])

    ws5b = wb5.create_sheet("验收标准与边界核查清单")
    write_title(ws5b, "交付物验收标准（AC-01~AC-08）与必查边界清单", 3)
    h5b = ["验收编号", "验收维度", "明确达标要求与复算标准"]
    r5b = [list(x) for x in AC_DEF]
    style_sheet_table(ws5b, 3, h5b, r5b, widths=[12, 24, 72])
    wb5.save(os.path.join(ATT, "附件05_筛选规则引擎口径与验收标准.xlsx"))


# ============ 9. 生成多 Sheet 含真实 Excel 公式的交付工作簿 ============
def build_deliverable():
    wb = openpyxl.Workbook()

    # 我们先规划好 Sheet 顺序，但为了汇总页公式直接引用准确的单元格坐标，
    # 先把 Sheet2~Sheet6 的行号结构明确固定，或者先建好 Sheet1 占位再填汇总页！
    ws_sum = wb.active
    ws_sum.title = "汇总指标"
    ws_fun = wb.create_sheet("分渠道筛选漏斗与预算汇总")
    ws_sku = wb.create_sheet("SKU级准入与全渠道分布")
    ws_mat = wb.create_sheet("48单元全规则判定矩阵")
    ws_bak = wb.create_sheet("备选池清单与递补规则")
    ws_aud = wb.create_sheet("边界案例与口径审计清单")

    # ---------- Sheet 4: 48单元全规则判定矩阵 (Rows 5..52, Row 53=Total) ----------
    write_title(ws_mat, f"棉朵BloomBaby 2026 双11国内全渠道 48单元全规则判定矩阵（基准 {ASOF_STR}，活动期{PROMO_DAYS}天，纯CNY）", 20)
    ws_mat.cell(row=2, column=1, value="本表除原始提报/库存字段外，所有单位经济、真降幅、覆盖天数、SEL-01~04判定、渠道内排名及14天补贴均采用真实Excel公式，与附件01~05严格一致。").font = NOTE_FONT
    ws_mat.cell(row=3, column=1, value="注：硬闸门判定列采用纯Excel逻辑公式；SEL-05按渠道内净毛利率降序截断（前K入选，其余按备选上限入备选池）。").font = NOTE_FONT

    mat_headers = [
        "单元ID", "SKU编码", "商品名称", "一级类目", "渠道ID", "渠道名称", "履约模式", "仓/店编码",
        "COGS(CNY)", "控价底线(CNY)", "基础毛利率", "上期ROI", "上期核销率", "退货率", "老化风险", "效期管控", "效期门禁(月)",
        "报名价(CNY)", "前15天低价(CNY)", "平台补贴(CNY)", "品牌让利(CNY)",
        "到手价(CNY)", "品牌实收(CNY)", "佣金率", "佣金(CNY)", "履约费(CNY)", "单件净毛利(CNY)", "补贴后净毛利率",
        "较15天低价真降幅", "12%防破价红线(CNY)", "日均销量(件)", "物理总库存(件)", "合规有效库存(件)", "有效覆盖(天)", "近30天履约率", "履约率门禁",
        "SEL-01", "SEL-02", "SEL-03a", "SEL-03b", "SEL-03c", "SEL-04a", "SEL-04b",
        "硬闸门汇总", "渠道内毛利排名", "最终判定", "14天入选品牌补贴", "14天入选平台补贴", "14天入选双端补贴", "14天入选GMV", "14天入选净毛利", "判定与预警说明"
    ]
    COL = {h: get_column_letter(i) for i, h in enumerate(mat_headers, 1)}
    NCOL_MAT = len(mat_headers)

    # 先写表头（Row 4）
    for c_idx, h in enumerate(mat_headers, 1):
        cell = ws_mat.cell(row=4, column=c_idx, value=h)
        cell.fill = DARK_BLUE_FILL
        cell.font = HDR_WHITE_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        cell.border = THIN_BORDER
    ws_mat.row_dimensions[4].height = 34

    # 渠道规则查找区域在 Sheet 2 (分渠道筛选漏斗与预算汇总) 的 A4:H8：
    # A=渠道ID, B=渠道名称, C=默认仓, D=活动类型, E=正式坑位上限, F=双端预算池, G=备选上限, H=最小真降幅
    CH_REF_TBL = "'分渠道筛选漏斗与预算汇总'!$A$4:$H$8"

    start_r = 5
    for idx, x in enumerate(UNITS_EVAL):
        r = start_r + idx
        c_ch = COL["渠道ID"]
        c_lp = COL["报名价(CNY)"]
        c_p15 = COL["前15天低价(CNY)"]
        c_psub = COL["平台补贴(CNY)"]
        c_bsub = COL["品牌让利(CNY)"]
        c_fp = COL["到手价(CNY)"]
        c_brev = COL["品牌实收(CNY)"]
        c_crate = COL["佣金率"]
        c_cfee = COL["佣金(CNY)"]
        c_ffee = COL["履约费(CNY)"]
        c_cogs = COL["COGS(CNY)"]
        c_nm = COL["单件净毛利(CNY)"]
        c_nmr = COL["补贴后净毛利率"]
        c_disc = COL["较15天低价真降幅"]
        c_adf = COL["12%防破价红线(CNY)"]
        c_dq = COL["日均销量(件)"]
        c_phys = COL["物理总库存(件)"]
        c_elig = COL["合规有效库存(件)"]
        c_cov = COL["有效覆盖(天)"]
        c_fr = COL["近30天履约率"]
        c_frm = COL["履约率门禁"]
        c_bm = COL["基础毛利率"]
        c_roi = COL["上期ROI"]
        c_red = COL["上期核销率"]
        c_ret = COL["退货率"]
        c_age = COL["老化风险"]
        c_sctrl = COL["效期管控"]
        c_pfloor = COL["控价底线(CNY)"]
        c_s1 = COL["SEL-01"]
        c_s2 = COL["SEL-02"]
        c_s3a = COL["SEL-03a"]
        c_s3b = COL["SEL-03b"]
        c_s3c = COL["SEL-03c"]
        c_s4a = COL["SEL-04a"]
        c_s4b = COL["SEL-04b"]
        c_hard = COL["硬闸门汇总"]
        c_rank = COL["渠道内毛利排名"]
        c_dec = COL["最终判定"]

        # 原始+公式列
        row_vals = [
            x["unit_id"], x["sku"], x["sku_name"], x["cat1"], x["ch_id"], x["ch_name"], x["fulfill_mode"], x["wh_code"],
            x["cogs"], x["price_floor"], x["base_margin"], x["hist_roi"], x["hist_redeem_rate"], x["hist_return_rate"],
            x["aging_risk"], x["shelf_ctrl"], x["req_months"],
            x["list_promo_price"], x["p15_min_price"], x["plat_sub"], x["brand_sub"],
            # 到手价, 品牌实收, 佣金率, 佣金, 履约费, 单件净毛利, 补贴后净毛利率
            f"=ROUND({c_lp}{r}-{c_psub}{r}-{c_bsub}{r},2)",
            f"=ROUND({c_lp}{r}-{c_bsub}{r},2)",
            x["comm_rate"],
            f"=ROUND({c_fp}{r}*{c_crate}{r},2)",
            x["fulfill_fee"],
            f"=ROUND({c_brev}{r}-{c_cogs}{r}-{c_ffee}{r}-{c_cfee}{r},2)",
            f"=ROUND({c_nm}{r}/{c_brev}{r},4)",
            # 真降幅, 12%防破价线, 日均销量, 物理库存, 合规有效库存, 有效覆盖, 履约率, 履约率门禁
            f"=ROUND(({c_p15}{r}-{c_fp}{r})/{c_p15}{r},4)",
            f"=ROUND({c_p15}{r}*0.88,2)",
            x["daily_qty"], x["phys_stock"], x["elig_stock"],
            f"=ROUND({c_elig}{r}/{c_dq}{r},2)",
            x["fulfill_rate"], x["min_fulfill_rate"],
            # SEL-01 ~ SEL-04b 公式
            f'=IF(AND({c_bm}{r}>=0.45,{c_roi}{r}>=1.2,{c_red}{r}>=0.75,{c_ret}{r}<=0.08,{c_age}{r}="否"),"通过","不通过")',
            f'=IF({c_sctrl}{r}="否","通过",IF(OR({c_elig}{r}=0,AND({c_elig}{r}<{c_phys}{r},{c_cov}{r}<14,ROUND({c_phys}{r}/{c_dq}{r},2)>=14)),"不通过","通过"))',
            f'=IF(AND({c_fp}{r}>={c_pfloor}{r},{c_fp}{r}>={c_adf}{r}),"通过","不通过")',
            f'=IF({c_disc}{r}>=VLOOKUP({c_ch}{r},{CH_REF_TBL},8,FALSE),"通过","不通过")',
            f'=IF({c_nmr}{r}>=0.25,"通过","不通过")',
            f'=IF({c_cov}{r}>=14,"通过","不通过")',
            f'=IF({c_fr}{r}>={c_frm}{r},"通过","不通过")',
            # 硬闸门汇总
            f'=IF(AND({c_s1}{r}="通过",{c_s2}{r}="通过",{c_s3a}{r}="通过",{c_s3b}{r}="通过",{c_s3c}{r}="通过",{c_s4a}{r}="通过",{c_s4b}{r}="通过"),"通过全部硬闸门","未通过")',
            # 渠道内毛利排名 (对通过全部硬闸门者排名，无并列)
            f'=IF({c_hard}{r}="通过全部硬闸门",1+COUNTIFS(${c_ch}$5:${c_ch}$52,{c_ch}{r},${c_hard}$5:${c_hard}$52,"通过全部硬闸门",${c_nmr}$5:${c_nmr}$52,">"&{c_nmr}{r}),"")',
            # 最终判定
            f'=IF({c_hard}{r}<>"通过全部硬闸门","排除",IF({c_rank}{r}<=VLOOKUP({c_ch}{r},{CH_REF_TBL},5,FALSE),"入选",IF({c_rank}{r}<=VLOOKUP({c_ch}{r},{CH_REF_TBL},5,FALSE)+VLOOKUP({c_ch}{r},{CH_REF_TBL},7,FALSE),"备选","排除")))',
            # 14天入选口径金额（仅入选单元计入激活金额）
            f'=IF({c_dec}{r}="入选",ROUND({c_bsub}{r}*{c_dq}{r}*{PROMO_DAYS},2),0)',
            f'=IF({c_dec}{r}="入选",ROUND({c_psub}{r}*{c_dq}{r}*{PROMO_DAYS},2),0)',
            f'=IF({c_dec}{r}="入选",ROUND(({c_bsub}{r}+{c_psub}{r})*{c_dq}{r}*{PROMO_DAYS},2),0)',
            f'=IF({c_dec}{r}="入选",ROUND({c_fp}{r}*{c_dq}{r}*{PROMO_DAYS},2),0)',
            f'=IF({c_dec}{r}="入选",ROUND({c_nm}{r}*{c_dq}{r}*{PROMO_DAYS},2),0)',
            x["fail_reason"]
        ]
        for c_idx, val in enumerate(row_vals, 1):
            cell = ws_mat.cell(row=r, column=c_idx, value=val)
            cell.font = DATA_FONT
            cell.border = THIN_BORDER
            cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center" if c_idx in (1, 2, 5, 15, 16) or c_idx >= 37 else "right" if isinstance(val, (int, float)) or (isinstance(val, str) and val.startswith("=ROUND")) else "left")

        # 格式化数字列
        mat_fmts = {
            9: "#,##0.00", 10: "#,##0.00", 11: "0.00%", 12: "0.00", 13: "0.0%", 14: "0.0%", 17: "0.0",
            18: "#,##0.00", 19: "#,##0.00", 20: "#,##0.00", 21: "#,##0.00",
            22: "#,##0.00", 23: "#,##0.00", 24: "0.0%", 25: "#,##0.00", 26: "#,##0.00", 27: "#,##0.00", 28: "0.00%",
            29: "0.00%", 30: "#,##0.00", 31: "#,##0", 32: "#,##0", 33: "#,##0", 34: "0.00", 35: "0.0%", 36: "0.0%",
            45: "0", 47: "#,##0.00", 48: "#,##0.00", 49: "#,##0.00", 50: "#,##0.00", 51: "#,##0.00"
        }
        for ci, fmt in mat_fmts.items():
            ws_mat.cell(row=r, column=ci).number_format = fmt
        # 判定底色高亮
        dec_fill = PASS_FILL if x["decision"] == "入选" else (WARN_FILL if x["decision"] == "备选" else FAIL_FILL)
        ws_mat.cell(row=r, column=46).fill = dec_fill

    # Row 53: 合计行
    tot_r = 53
    ws_mat.cell(row=tot_r, column=1, value="合计/均值")
    ws_mat.cell(row=tot_r, column=2, value='=COUNTA(A5:A52)&"单元"')
    for hname in ["日均销量(件)", "物理总库存(件)", "合规有效库存(件)", "14天入选品牌补贴", "14天入选平台补贴", "14天入选双端补贴", "14天入选GMV", "14天入选净毛利"]:
        col_l = COL[hname]
        c_i = mat_headers.index(hname) + 1
        ws_mat.cell(row=tot_r, column=c_i, value=f"=SUM({col_l}5:{col_l}52)")
    ws_mat.cell(row=tot_r, column=mat_headers.index("补贴后净毛利率") + 1, value=f"=AVERAGE({COL['补贴后净毛利率']}5:{COL['补贴后净毛利率']}52)")
    ws_mat.cell(row=tot_r, column=mat_headers.index("最终判定") + 1, value=f'=COUNTIF({COL["最终判定"]}5:{COL["最终判定"]}52,"入选")&"入/"&COUNTIF({COL["最终判定"]}5:{COL["最终判定"]}52,"备选")&"备/"&COUNTIF({COL["最终判定"]}5:{COL["最终判定"]}52,"排除")&"排"')
    apply_row_style(ws_mat, tot_r, NCOL_MAT, fill=TOTAL_FILL, font=BOLD_FONT,
                    fmts={28: "0.00%", 31: "#,##0", 32: "#,##0", 33: "#,##0", 47: "#,##0.00", 48: "#,##0.00", 49: "#,##0.00", 50: "#,##0.00", 51: "#,##0.00"})
    for c_idx in range(1, NCOL_MAT + 1):
        ws_mat.cell(row=tot_r, column=c_idx).border = THIN_BORDER

    mat_widths = [8, 10, 22, 11, 9, 18, 16, 12] + [11] * 28 + [9, 9, 9, 9, 9, 9, 9, 14, 12, 10, 15, 15, 15, 15, 15, 42]
    autowidth(ws_mat, mat_widths)
    ws_mat.freeze_panes = "C5"

    # ---------- Sheet 2: 分渠道筛选漏斗与预算汇总 ----------
    write_title(ws_fun, f"五大国内渠道配置、筛选漏斗与双端14天补贴预算汇总（活动期 {PROMO_WINDOW}，纯CNY）", 12)
    ws_fun.cell(row=2, column=1, value="表一：渠道配额与预算池基准参数（供48单元矩阵与汇总表VLOOKUP引用）").font = SECT_FONT
    h_cfg = ["渠道ID", "渠道名称", "默认仓/店", "活动类型", "正式坑位上限", "双端14天预算池(CNY)", "备选池上限", "最小真降幅门槛", "渠道特征说明"]
    r_cfg = [list(c) for c in CHANNELS]
    style_sheet_table(ws_fun, 3, h_cfg, r_cfg, fmts={5: "#,##0", 6: "#,##0.00", 7: "#,##0", 8: "0.0%"},
                      widths=[10, 20, 19, 15, 13, 18, 12, 15, 46])

    ws_fun.cell(row=10, column=1, value="表二：分渠道五级筛选漏斗与双端补贴预算执行汇总（全部公式动态统计48单元矩阵）").font = SECT_FONT
    M_CH = f"'48单元全规则判定矩阵'!${COL['渠道ID']}$5:${COL['渠道ID']}$52"
    M_S1 = f"'48单元全规则判定矩阵'!${COL['SEL-01']}$5:${COL['SEL-01']}$52"
    M_HD = f"'48单元全规则判定矩阵'!${COL['硬闸门汇总']}$5:${COL['硬闸门汇总']}$52"
    M_DC = f"'48单元全规则判定矩阵'!${COL['最终判定']}$5:${COL['最终判定']}$52"
    M_BS = f"'48单元全规则判定矩阵'!${COL['14天入选品牌补贴']}$5:${COL['14天入选品牌补贴']}$52"
    M_PS = f"'48单元全规则判定矩阵'!${COL['14天入选平台补贴']}$5:${COL['14天入选平台补贴']}$52"
    M_DS = f"'48单元全规则判定矩阵'!${COL['14天入选双端补贴']}$5:${COL['14天入选双端补贴']}$52"
    M_GM = f"'48单元全规则判定矩阵'!${COL['14天入选GMV']}$5:${COL['14天入选GMV']}$52"
    M_NP = f"'48单元全规则判定矩阵'!${COL['14天入选净毛利']}$5:${COL['14天入选净毛利']}$52"
    M_CAT = f"'48单元全规则判定矩阵'!${COL['一级类目']}$5:${COL['一级类目']}$52"

    h_fun = [
        "渠道ID", "渠道名称", "提报单元数", "SEL-01通过", "硬闸门全通过", "硬闸门拦截数",
        "正式入选", "坑位上限", "坑位填充率", "备选池数", "排除总数", "入选率(分母提报)",
        "双端预算池(CNY)", "入选品牌补贴(CNY)", "入选平台补贴(CNY)", "入选双端补贴(CNY)",
        "预算利用率", "预留预算余量(CNY)", "入选14天GMV(CNY)", "入选14天净毛利(CNY)"
    ]
    r_fun = []
    for i, c in enumerate(CHANNELS):
        r = 12 + i
        cfg_r = 4 + i
        r_fun.append([
            c[0], c[1],
            f"=COUNTIF({M_CH},A{r})",
            f'=COUNTIFS({M_CH},A{r},{M_S1},"通过")',
            f'=COUNTIFS({M_CH},A{r},{M_HD},"通过全部硬闸门")',
            f"=D{r}-E{r}",
            f'=COUNTIFS({M_CH},A{r},{M_DC},"入选")',
            f"=E{cfg_r}",
            f"=G{r}/H{r}",
            f'=COUNTIFS({M_CH},A{r},{M_DC},"备选")',
            f'=COUNTIFS({M_CH},A{r},{M_DC},"排除")',
            f"=G{r}/C{r}",
            f"=F{cfg_r}",
            f'=SUMIFS({M_BS},{M_CH},A{r},{M_DC},"入选")',
            f'=SUMIFS({M_PS},{M_CH},A{r},{M_DC},"入选")',
            f"=N{r}+O{r}",
            f"=P{r}/M{r}",
            f"=M{r}-P{r}",
            f'=SUMIFS({M_GM},{M_CH},A{r},{M_DC},"入选")',
            f'=SUMIFS({M_NP},{M_CH},A{r},{M_DC},"入选")',
        ])
    r_fun.append([
        "合计", "国内5大渠道全口径",
        "=SUM(C12:C16)", "=SUM(D12:D16)", "=SUM(E12:E16)", "=SUM(F12:F16)",
        "=SUM(G12:G16)", "=SUM(H12:H16)", "=G17/H17", "=SUM(J12:J16)", "=SUM(K12:K16)", "=G17/C17",
        "=SUM(M12:M16)", "=SUM(N12:N16)", "=SUM(O12:O16)", "=SUM(P12:P16)",
        "=P17/M17", "=M17-P17", "=SUM(S12:S16)", "=SUM(T12:T16)"
    ])
    end_fun = style_sheet_table(ws_fun, 11, h_fun, r_fun,
                                fmts={3: "#,##0", 4: "#,##0", 5: "#,##0", 6: "#,##0", 7: "#,##0", 8: "#,##0",
                                      9: "0.0%", 10: "#,##0", 11: "#,##0", 12: "0.0%", 13: "#,##0.00",
                                      14: "#,##0.00", 15: "#,##0.00", 16: "#,##0.00", 17: "0.0%",
                                      18: "#,##0.00", 19: "#,##0.00", 20: "#,##0.00"},
                                widths=[10, 20, 11, 11, 12, 12, 10, 10, 11, 10, 10, 14, 15, 16, 16, 16, 11, 16, 16, 16])
    apply_row_style(ws_fun, end_fun, 20, fill=TOTAL_FILL, font=BOLD_FONT)

    ws_fun.cell(row=19, column=1, value="表三：分三大核心品类筛选结果与预算产出结构").font = SECT_FONT
    h_cat = ["一级类目", "提报单元数", "硬闸门全通过", "正式入选", "备选池数", "排除总数",
             "入选14天双端补贴(CNY)", "入选14天GMV(CNY)", "入选14天净毛利(CNY)", "入选GMV占比"]
    r_cat = []
    for i, cat in enumerate(["敏肌洗护", "有机棉睡袋", "日用耗材"]):
        r = 21 + i
        r_cat.append([
            cat,
            f"=COUNTIF({M_CAT},A{r})",
            f'=COUNTIFS({M_CAT},A{r},{M_HD},"通过全部硬闸门")',
            f'=COUNTIFS({M_CAT},A{r},{M_DC},"入选")',
            f'=COUNTIFS({M_CAT},A{r},{M_DC},"备选")',
            f'=COUNTIFS({M_CAT},A{r},{M_DC},"排除")',
            f'=SUMIFS({M_DS},{M_CAT},A{r},{M_DC},"入选")',
            f'=SUMIFS({M_GM},{M_CAT},A{r},{M_DC},"入选")',
            f'=SUMIFS({M_NP},{M_CAT},A{r},{M_DC},"入选")',
            f"=H{r}/$H$24"
        ])
    r_cat.append(["合计", "=SUM(B21:B23)", "=SUM(C21:C23)", "=SUM(D21:D23)", "=SUM(E21:E23)", "=SUM(F21:F23)",
                  "=SUM(G21:G23)", "=SUM(H21:H23)", "=SUM(I21:I23)", "=SUM(J21:J23)"])
    end_cat = style_sheet_table(ws_fun, 20, h_cat, r_cat,
                                fmts={2: "#,##0", 3: "#,##0", 4: "#,##0", 5: "#,##0", 6: "#,##0",
                                      7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00", 10: "0.0%"},
                                widths=[14, 12, 13, 10, 10, 10, 20, 18, 18, 13])
    apply_row_style(ws_fun, end_cat, 10, fill=TOTAL_FILL, font=BOLD_FONT)

    # ---------- Sheet 3: SKU级准入与全渠道分布 ----------
    write_title(ws_sku, "12个国内核心SKU准入（SEL-01）与五渠道入选/备选/排除分布总表", 16)
    ws_sku.cell(row=2, column=1, value="SEL-01四门槛：基础毛利率>=45%、上期ROI>=1.20且核销率>=75%、退货率<=8.0%、非淘汰清仓/高老化风险（AND关系）。").font = NOTE_FONT
    M_SKU = f"'48单元全规则判定矩阵'!${COL['SKU编码']}$5:${COL['SKU编码']}$52"
    h_sku = [
        "SKU编码", "商品名称", "一级类目", "基础毛利率", "上期ROI", "上期核销率", "近90天退货率", "老化风险",
        "SEL-01判定", "提报渠道数", "过硬闸门数", "入选渠道数", "备选渠道数", "排除渠道数",
        "入选渠道明细", "结构性诊断与风险备注"
    ]
    r_sku = []
    for i, row in enumerate(SKUS_RAW):
        r = 4 + i
        sku = row[0]
        s = SKU_MAP[sku]
        st = SKU_STATS[sku]
        sel_chs = "、".join(st["selected_channels"]) if st["selected_channels"] else "无"
        if not st["pass_01"]:
            diag = "；".join(SKU_EVAL[sku]["fail_reasons_01"]) + f"（{st['excluded_ch']}渠道全排除）"
        elif sku == "NB-DB01":
            diag = "全品牌最高ROI(2.45)/最高核销(94%)，5渠道全过硬闸门却0入选、5备选（纯毛利率排序挤压风险！）"
        elif st["selected_ch"] == st["submitted_ch"]:
            diag = f"高毛利核心款，提报{st['submitted_ch']}渠道全部正式入选"
        else:
            bak_s = "、".join(st["backup_channels"]) if st["backup_channels"] else "无"
            exc_s = "、".join(f"{c}({fc})" for c, fc in st["excluded_channels"]) if st["excluded_channels"] else "无"
            diag = f"入选{sel_chs}；备选={bak_s}；排除={exc_s}"
        r_sku.append([
            sku, s["name"], s["cat1"], s["base_margin"], s["hist_roi"], s["hist_redeem_rate"], s["hist_return_rate"], s["aging_risk"],
            f'=IF(AND(D{r}>=0.45,E{r}>=1.2,F{r}>=0.75,G{r}<=0.08,H{r}="否"),"通过","淘汰")',
            f"=COUNTIF({M_SKU},A{r})",
            f'=COUNTIFS({M_SKU},A{r},{M_HD},"通过全部硬闸门")',
            f'=COUNTIFS({M_SKU},A{r},{M_DC},"入选")',
            f'=COUNTIFS({M_SKU},A{r},{M_DC},"备选")',
            f'=COUNTIFS({M_SKU},A{r},{M_DC},"排除")',
            sel_chs, diag
        ])
    r_sku.append([
        "合计", "12个核心SKU", "-", "=AVERAGE(D4:D15)", "=AVERAGE(E4:E15)", "=AVERAGE(F4:F15)", "=AVERAGE(G4:G15)", "-",
        '=COUNTIF(I4:I15,"通过")&"过/"&COUNTIF(I4:I15,"淘汰")&"汰"',
        "=SUM(J4:J15)", "=SUM(K4:K15)", "=SUM(L4:L15)", "=SUM(M4:M15)", "=SUM(N4:N15)", "-", "48提报单元=21入选+11备选+16排除"
    ])
    end_sku = style_sheet_table(ws_sku, 3, h_sku, r_sku,
                                fmts={4: "0.00%", 5: "0.00", 6: "0.0%", 7: "0.0%",
                                      10: "#,##0", 11: "#,##0", 12: "#,##0", 13: "#,##0", 14: "#,##0"},
                                widths=[10, 22, 11, 11, 10, 11, 12, 10, 11, 11, 11, 11, 11, 11, 22, 46])
    apply_row_style(ws_sku, end_sku, 16, fill=TOTAL_FILL, font=BOLD_FONT)
    for i, row in enumerate(SKUS_RAW, 4):
        if not SKU_EVAL[row[0]]["pass_01"]:
            ws_sku.cell(row=i, column=9).fill = FAIL_FILL
        elif row[0] == "NB-DB01":
            ws_sku.cell(row=i, column=9).fill = WARN_FILL
        else:
            ws_sku.cell(row=i, column=9).fill = PASS_FILL

    # ---------- Sheet 5: 备选池清单与递补规则 ----------
    write_title(ws_bak, f"备选池（{len(BACKUP_DETAILS)}单元）清单、递补预算校核及 NB-DB01 排序口径冲突分析", 13)
    ws_bak.cell(row=2, column=1, value=f"表一：全部{len(BACKUP_DETAILS)}个备选单元清单（通过SEL-01~04全部硬闸门，仅因渠道内净毛利率排名>正式坑位上限进入备选池）").font = SECT_FONT
    h_bak = [
        "单元ID", "渠道ID", "渠道名称", "备选顺位", "SKU编码", "商品名称",
        "补贴后净毛利率", "上期ROI", "14天品牌补贴(CNY)", "14天平台补贴(CNY)", "14天双端补贴(CNY)",
        "14天预估GMV(CNY)", "14天净毛利(CNY)", "渠道预算余量(CNY)", "单替须至少释放预算(CNY)", "可直接平替入选单元（含余量）"
    ]
    start_bak = 4
    end_bak_data = start_bak + len(BACKUP_DETAILS) - 1
    r_bak = []
    for i, b in enumerate(BACKUP_DETAILS):
        r = start_bak + i
        ok_txt = "、".join(b["direct_replace_ok"]) if b["direct_replace_ok"] else "需限流或追加预算"
        if b["budget_blocked_replace"]:
            first_blk = next(x["dual_sub_14d"] for x in UNITS_EVAL if x["unit_id"] == b["budget_blocked_replace"][0])
            gap_amt = f2(b["dual_sub_14d"] - b["ch_budget_rem"] - first_blk)
            ok_txt += f"（注意：{','.join(b['budget_blocked_replace'])}释放+余量仍差¥{gap_amt:,.2f}）"
        r_bak.append([
            b["unit_id"], b["ch_id"], b["ch_name"], f"备选#{b['backup_rank']}", b["sku"], b["sku_name"],
            b["net_margin_rate"], b["hist_roi"], b["bsub_14d"], b["psub_14d"], f"=I{r}+J{r}",
            b["gmv_14d"], b["net_profit_14d"],
            f"=VLOOKUP(B{r},'分渠道筛选漏斗与预算汇总'!$A$12:$R$16,18,FALSE)",
            f"=MAX(0,ROUND(K{r}-N{r},2))",
            ok_txt
        ])
    r_bak.append([
        "合计/均值", f"{len(BACKUP_DETAILS)}备选", "-", "-", "-", "-",
        f"=AVERAGE(G{start_bak}:G{end_bak_data})", f"=AVERAGE(H{start_bak}:H{end_bak_data})",
        f"=SUM(I{start_bak}:I{end_bak_data})", f"=SUM(J{start_bak}:J{end_bak_data})", f"=SUM(K{start_bak}:K{end_bak_data})",
        f"=SUM(L{start_bak}:L{end_bak_data})", f"=SUM(M{start_bak}:M{end_bak_data})",
        "-", "-", f"备选池上限合计{sum(c[6] for c in CHANNELS)}位，实际{len(BACKUP_DETAILS)}位(0溢出)"
    ])
    end_bak = style_sheet_table(ws_bak, 3, h_bak, r_bak,
                                fmts={7: "0.00%", 8: "0.00", 9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00",
                                      12: "#,##0.00", 13: "#,##0.00", 14: "#,##0.00", 15: "#,##0.00"},
                                widths=[9, 9, 19, 10, 10, 22, 14, 10, 16, 16, 16, 16, 15, 16, 20, 38])
    apply_row_style(ws_bak, end_bak, 16, fill=TOTAL_FILL, font=BOLD_FONT)

    r_sec2 = end_bak + 2
    ws_bak.cell(row=r_sec2, column=1, value="表二：SEL-05 纯净毛利率排序挤压高ROI刚需品风险量化对比（NB-DB01 vs 各渠道末位正式入选单元）").font = SECT_FONT
    h_nb = [
        "渠道ID", "渠道名称", "NB-DB01单元", "渠道排名", "NB-DB01净毛利率", "NB-DB01 14天GMV", "NB-DB01 14天净毛利", "NB-DB01双端补贴",
        "末位入选单元", "末位净毛利率", "末位上期ROI", "末位14天GMV", "末位14天净毛利",
        "替换后GMV增量", "替换后净毛利增量", "替换后是否超预算池"
    ]
    r_nb = []
    start_nb = r_sec2 + 2
    end_nb_data = start_nb + len(NB_CONFLICTS) - 1
    nb_tot_r = end_nb_data + 1
    c_mat_ds = COL["14天入选双端补贴"]
    for i, c in enumerate(NB_CONFLICTS):
        r = start_nb + i
        r_nb.append([
            c["ch_id"], c["ch_name"], c["nb_unit"], f"#{c['nb_rank']}(备选#{c['nb_backup_rank']})",
            c["nb_margin_rate"], c["nb_gmv_14d"], c["nb_net_profit_14d"], c["nb_dual_sub_14d"],
            f"{c['last_sel_unit']}({c['last_sel_sku']})", c["last_sel_margin_rate"], c["last_sel_roi"],
            c["last_sel_gmv_14d"], c["last_sel_net_profit_14d"],
            f"=F{r}-L{r}", f"=G{r}-M{r}",
            f'=IF(VLOOKUP(A{r},\'分渠道筛选漏斗与预算汇总\'!$A$12:$P$16,16,FALSE)-INDEX(\'48单元全规则判定矩阵\'!${c_mat_ds}$5:${c_mat_ds}$52,MATCH("{c["last_sel_unit"]}",\'48单元全规则判定矩阵\'!$A$5:$A$52,0))+H{r}<=VLOOKUP(A{r},\'分渠道筛选漏斗与预算汇总\'!$A$12:$M$16,13,FALSE),"在预算池内","超池(需限流)")'
        ])
    r_nb.append([
        "合计/均值", "5大渠道对比", "5/5全备选", "-",
        f"=AVERAGE(E{start_nb}:E{end_nb_data})", f"=SUM(F{start_nb}:F{end_nb_data})",
        f"=SUM(G{start_nb}:G{end_nb_data})", f"=SUM(H{start_nb}:H{end_nb_data})",
        "5个末位入选", f"=AVERAGE(J{start_nb}:J{end_nb_data})", f"=AVERAGE(K{start_nb}:K{end_nb_data})",
        f"=SUM(L{start_nb}:L{end_nb_data})", f"=SUM(M{start_nb}:M{end_nb_data})",
        f"=SUM(N{start_nb}:N{end_nb_data})", f"=SUM(O{start_nb}:O{end_nb_data})", "按各渠道实际预算余量动态校验"
    ])
    end_nb = style_sheet_table(ws_bak, r_sec2 + 1, h_nb, r_nb,
                               fmts={5: "0.00%", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00",
                                     10: "0.00%", 11: "0.00", 12: "#,##0.00", 13: "#,##0.00",
                                     14: "#,##0.00", 15: "#,##0.00"},
                               widths=[9, 19, 12, 13, 15, 16, 16, 15, 18, 12, 12, 15, 15, 15, 16, 20])
    apply_row_style(ws_bak, end_nb, 16, fill=TOTAL_FILL, font=BOLD_FONT)

    nb_dgmv = sum2(c["delta_gmv_14d"] for c in NB_CONFLICTS)
    nb_dprof = sum2(c["delta_profit_14d"] for c in NB_CONFLICTS)
    r_sec3 = end_nb + 2
    ws_bak.cell(row=r_sec3, column=1, value="表三：备选池递补执行SOP与下期规则修订建议").font = SECT_FONT
    sop_rows = [
        ["1. 触发递补场景", "入选SKU在活动前(2026-10-16~10-31)或活动中出现：效期临界隔离导致可用<14天、近7天仓店履约跌破门禁、竞价破价被平台清退、主动断货下线"],
        ["2. 递补顺位与预算校核", f"严格按「同渠道备选顺位#1→#2→#3」触发；须满足「备选14天双端补贴 <= 退出单元释放预算 + 渠道预留预算余量」，如CH-TM余¥{CH_STATS['CH-TM']['budget_rem']:,.2f}时U-09(¥25,200)替U-01(¥17,640)会超预算，须限流或替U-04(¥18,480)"],
        ["3. 排序口径冲突风险与修订", f"NB-DB01(上期ROI=2.45第1、核销率94%第1、退货率1.5%最低)在5大渠道全面过闸门却全落备选，5渠道单换末位可净变动GMV {nb_dgmv:+,.2f}元与净毛利 {nb_dprof:+,.2f}元（5渠道合计双端补贴¥241,948.00仍低于总池¥242,000.00，但天猫/京东/私域单渠道需跨池调剂或微调限流）；建议下期改为「60%净毛利率 + 40%历史ROI」加权或单设1个引流高ROI耗材保底坑位"],
    ]
    style_sheet_table(ws_bak, r_sec3 + 1, ["治理维度", "执行标准与量化建议"], sop_rows, widths=[24, 118])

    # ---------- Sheet 6: 边界案例与口径审计清单 ----------
    write_title(ws_aud, "核心边界拦截案例解析与 16 个排除单元失败归因审计清单", 7)
    ws_aud.cell(row=2, column=1, value="表一：8大代表性边界案例逐项复算解析（涵盖效期剩余月数、多批次隔离、前15天防破价、真降幅、同城现货履约率）").font = SECT_FONT
    edge_rows = [
        ["E-01 效期临界卡线拦截", "U-15 BL-200 @ CH-JD(京东自营)", "SEL-02", "净毛利率46.53%(原本可进京东Top2)",
         "到期2027-10-05，距2026-10-15剩11.8个月 < 自营洗护门禁12.0个月(差0.2月)", "排除（不可售0件）；建议转仓至私域(9月门禁)或上海/成都门店销售"],
        ["E-02 双批次效期覆盖陷阱", "U-42 BS-300 @ CD-S01(成都春熙)", "SEL-02+SEL-04a", "物理库存300件(表面20.0天>=14天)",
         "B-CD-01A(180件)剩8.1月<9.0月门禁被剔除；合规B-CD-01B仅120件=8.0天<14.0天", "排除（拦截虚假高覆盖）；紧急从杭州总仓调拨新批次补货90件+"],
        ["E-03 多批次隔离安全预警", "U-09 NB-DB01 @ CH-TM(天猫)", "通过(附预警)", "物理5,100件，B-TM-09A 900件剩16.7月<18.0月",
         "隔离900件次临期批次后，合规B-TM-09B仍有4,200件(剩24.4月)=21.0天>=14.0天", "过硬闸门(排#8列备选#3)；WMS必须对B-TM-09A锁仓严禁发百亿补贴订单"],
        ["E-04 前15天防破价红线拦截", "U-02 BS-310 @ CH-TM(天猫)", "SEL-03a", "到手¥50.50 > 控价底线¥49.00，毛利率44.39%",
         "前15天最低成交价¥58.00，降幅12.93% > 12.0%红线(破¥51.04防破价线¥0.54)", "排除；建议上调报名价¥1或降品牌让利¥1使到手价>=¥51.50"],
        ["E-05 双重破价极限拦截", "U-21 SW-02 @ CH-JD(POP)", "SEL-03a", "前15天最低价¥188.00，报名价未拉高直接折上折",
         "到手¥160.00同时低于控价底线¥168.00与12%防破价线¥165.44(-14.89%)", "排除；全网控价敏感期严禁突破品牌控价底线"],
        ["E-06 破价+净毛利不足双拦截", "U-33 FW-80 @ CH-WX(私域)", "SEL-03a+SEL-03c", "私域全额让利¥10.00冲量",
         "到手¥33.50(<¥35底线且-16.04%破价)，且补贴后净毛利率24.78%<25.0%", "排除；私域湿巾补贴封顶¥6.00内方可兼顾价盘与25%毛利底线"],
        ["E-07 真降幅不足防伪降价", "U-10 NB-DB02 @ CH-TM(天猫)", "SEL-03b", "报名价¥89减¥8看似降9%",
         "对比前15天真实低价¥84.00仅降3.57% < 天猫百亿补贴5.0%真降幅红线", "排除；避免伪促销消耗百亿补贴核心坑位与平台信任分"],
        ["E-08 同城库存边界与履约红线", "U-38 SW-01@SH / U-14@JD / U-45@CD", "SEL-04a / SEL-04b",
         "U-38覆盖13.6天；U-14履约88.2%；U-45履约88.5%",
         "U-38差4件达14天(136/140)；U-14<90%自营红线(49.37%高毛利仍被毙)；U-45<92%同城红线", "排除；大促前优先整改自营入仓调度与成都门店O2O拣货时效"],
    ]
    end_e = style_sheet_table(ws_aud, 3, ["案例类型", "涉及单元", "触发规则", "表象数据", "真实复算与边界定位", "处置与运营建议"], edge_rows,
                              widths=[22, 24, 15, 26, 46, 42])

    ws_aud.cell(row=end_e + 2, column=1, value="表二：16个排除单元逐一失败规则与原因全量台账").font = SECT_FONT
    exc_rows = []
    for x in [u for u in UNITS_EVAL if u["decision"] == "排除"]:
        exc_rows.append([x["unit_id"], x["ch_id"], x["ch_name"], x["sku"], x["sku_name"], x["fail_codes"], x["fail_reason"]])
    style_sheet_table(ws_aud, end_e + 3, ["单元ID", "渠道ID", "渠道名称", "SKU编码", "商品名称", "失败规则编号", "详细失败原因"], exc_rows,
                      widths=[9, 9, 19, 10, 22, 16, 62])

    # ---------- Sheet 1: 汇总指标（全部引用Sheet2~Sheet5公式） ----------
    tot_cap_cny = sum2(c[5] for c in CHANNELS)
    tot_dual_cny = sum2(CH_STATS[c[0]]["sel_dual_14d"] for c in CHANNELS)
    tot_util_pct = tot_dual_cny / tot_cap_cny * 100
    c_mat_dec = COL["最终判定"]
    write_title(ws_sum, f"棉朵BloomBaby 2026 双11国内全渠道补贴对象筛选核心汇总指标（纯CNY）", 4)
    ws_sum.cell(row=2, column=1, value=f"基准日：{ASOF_STR} ｜ 活动周期：{PROMO_WINDOW}（{PROMO_DAYS}天） ｜ 前15天监控窗：{PRICE_WINDOW} ｜ 全部指标由明细工作表公式动态汇总").font = NOTE_FONT
    sum_rows = [
        ["全渠道提报规模", "12个核心SKU / 5大国内渠道 / 48个提报单元", "=COUNTA('48单元全规则判定矩阵'!A5:A52)", "天猫12 + 京东(自营6/POP6)12 + 私域10 + 上海7 + 成都7"],
        ["SKU级准入（SEL-01）", "通过10个SKU（41单元）；淘汰2个SKU（7单元）", "='分渠道筛选漏斗与预算汇总'!D17", "淘汰SW-03(ROI 0.92/退货9.4%/清仓老化)与MP-60(毛利42.31%/ROI 1.05/核销74%)"],
        ["渠道级硬闸门拦截（SEL-02~04）", "共拦截9个通过SEL-01的单元", "='分渠道筛选漏斗与预算汇总'!F17", "效期拦截2(U-15/U-42)、防破价/降幅/净毛利4(U-02/10/21/33)、覆盖/履约3(U-38/14/45)"],
        ["最终三级判定分布", "入选21单元 / 备选11单元 / 排除16单元", f"='48单元全规则判定矩阵'!{c_mat_dec}53", "入选率 21/48 = 43.8%；5大渠道坑位(5+5+5+3+3=21)100%满配"],
        ["正式入选14天品牌让利补贴(CNY)", "品牌承担优惠让利总预算", "='分渠道筛选漏斗与预算汇总'!N17", "其中微信小程序私域全额由品牌承担（平台出资=0）"],
        ["正式入选14天平台出资补贴(CNY)", "天猫/京东/同城消费券平台共担补贴", "='分渠道筛选漏斗与预算汇总'!O17", f"天猫¥{CH_STATS['CH-TM']['sel_psub_14d']:,.0f} + 京东¥{CH_STATS['CH-JD']['sel_psub_14d']:,.0f} + 上海¥{CH_STATS['SH-S01']['sel_psub_14d']:,.0f} + 成都¥{CH_STATS['CD-S01']['sel_psub_14d']:,.0f}"],
        ["正式入选14天双端补贴合计(CNY)", "平台+品牌双端实际占用补贴池", "='分渠道筛选漏斗与预算汇总'!P17", f"对应5渠道总预算池 ¥{tot_cap_cny:,.2f}"],
        ["总预算池利用率与余量", "预留递补安全垫余量(CNY)", "='分渠道筛选漏斗与预算汇总'!R17", f"总预算利用率 = ¥{tot_dual_cny:,.2f} / ¥{tot_cap_cny:,.2f} = {tot_util_pct:.1f}%"],
        ["入选14天预估总GMV(CNY)", "按到手价 × 预估14天销量汇总", "='分渠道筛选漏斗与预算汇总'!S17", "纯CNY人民币口径"],
        ["入选14天预估净毛利贡献(CNY)", "扣除COGS/履约费/佣金/品牌补贴后净贡献", "='分渠道筛选漏斗与预算汇总'!T17", "对应总入选补贴ROI效应显著"],
        ["备选池规模与递补余量", f"{len(BACKUP_DETAILS)}个备选单元（占13个上限的{len(BACKUP_DETAILS)/13*100:.1f}%，0溢出）", "='分渠道筛选漏斗与预算汇总'!J17", "天猫3/3、京东2/3、私域2/3、上海2/2、成都2/2"],
        ["排序口径冲突核心风险", "NB-DB01（ROI 2.45全品牌第1）5渠道全落备选", f"='备选池清单与递补规则'!N{nb_tot_r}", f"5渠道单换末位可净增GMV {nb_dgmv:+,.2f}元、净毛利 {nb_dprof:+,.2f}元"],
    ]
    style_sheet_table(ws_sum, 3, ["核心审计维度", "业务口径摘要", "公式汇总值", "结构拆解与说明"], sum_rows,
                      fmts={3: "#,##0.00"}, widths=[28, 38, 22, 62])
    # 为整数计数行覆盖整数格式
    for r_i in (4, 5, 6, 14):
        ws_sum.cell(row=r_i, column=3).number_format = "#,##0"

    del_path = os.path.join(DEL, DELIV_NAME)
    wb.save(del_path)
    return del_path


# ============ 10. 从落盘 xlsx 独立回读重算与公式校验 ============
def verify_from_disk(del_path):
    w1 = openpyxl.load_workbook(os.path.join(ATT, "附件01_国内SKU主数据与经济控价表.xlsx"), data_only=False)
    w2 = openpyxl.load_workbook(os.path.join(ATT, "附件02_48单元提报报价与大促预估表.xlsx"), data_only=False)
    w3 = openpyxl.load_workbook(os.path.join(ATT, "附件03_分仓门店批次效期与现货库存表.xlsx"), data_only=False)
    w4 = openpyxl.load_workbook(os.path.join(ATT, "附件04_渠道配额预算规则与上期绩效表.xlsx"), data_only=False)
    w5 = openpyxl.load_workbook(os.path.join(ATT, "附件05_筛选规则引擎口径与验收标准.xlsx"), data_only=False)
    wd = openpyxl.load_workbook(del_path, data_only=False)

    # 1. 验证交付物Sheet数量与公式覆盖
    assert len(wd.sheetnames) == 6, f"deliverable sheets={len(wd.sheetnames)}"
    formula_cells = 0
    for sn in wd.sheetnames:
        ws = wd[sn]
        for row in ws.iter_rows(values_only=True):
            for val in row:
                if isinstance(val, str) and val.startswith("="):
                    formula_cells += 1
                    assert val.count("(") == val.count(")"), f"Unbalanced parens in {sn}: {val}"
    assert formula_cells >= 700, f"Too few Excel formulas: {formula_cells}"

    # 2. 从附件01/02/03/04重新读出原始字段（不依赖内存常量），重新跑一遍 evaluate_all！
    disk_skus = {}
    for r in w1["SKU主数据与经济指标"].iter_rows(min_row=4, max_row=15, values_only=True):
        sku, name, cat1, cat2, spec, lifecycle, cogs, msrp, pfloor, _bm, aging, sctrl, wkg, _n = r
        disk_skus[sku] = {
            "sku": sku, "name": name, "cat1": cat1, "cat2": cat2, "spec": spec,
            "lifecycle": lifecycle, "cogs": float(cogs), "msrp": float(msrp), "price_floor": float(pfloor),
            "aging_risk": aging, "shelf_ctrl": sctrl, "weight_kg": float(wkg),
            "base_margin": f4((Decimal(str(msrp)) - Decimal(str(cogs))) / Decimal(str(msrp))),
        }
    for r in w4["上期618分SKU绩效台账"].iter_rows(min_row=4, max_row=15, values_only=True):
        sku, _name, hch, hsub, hgmv, _roi, hred, hret = r
        disk_skus[sku].update({
            "hist_ch_cnt": int(hch), "hist_sub_cny": float(hsub), "hist_gmv_cny": float(hgmv),
            "hist_roi": f2(Decimal(str(hgmv)) / Decimal(str(hsub))),
            "hist_redeem_rate": float(hred), "hist_return_rate": float(hret),
        })

    disk_ch = {}
    for r in w4["五大渠道配额与预算池"].iter_rows(min_row=4, max_row=8, values_only=True):
        disk_ch[r[0]] = {
            "ch_id": r[0], "ch_name": r[1], "default_wh": r[2], "act_type": r[3],
            "quota": int(r[4]), "budget_cap": float(r[5]), "backup_cap": int(r[6]),
            "min_disc_rate": float(r[7]), "o2o_note": r[8],
        }

    disk_modes = {}
    for r in w4["六大履约模式参数表"].iter_rows(min_row=4, max_row=9, values_only=True):
        disk_modes[r[0]] = {
            "mode": r[0], "ch_id": r[1], "wh_code": r[2], "comm_rate": float(r[3]),
            "fulfill_fee": float(r[4]), "min_fulfill_rate": float(r[5]),
            "shelf_xihu_m": float(r[6]), "shelf_haocai_m": float(r[7]),
        }

    disk_batches = []
    for r in w3["分仓分店批次效期台账"].iter_rows(min_row=4, max_row=53, values_only=True):
        ed = r[5].date() if isinstance(r[5], datetime) else r[5]
        disk_batches.append({
            "batch_id": r[0], "wh_code": r[1], "sku": r[3],
            "exp_date": ed, "stock_qty": int(r[7]), "rem_months": months_remaining(ed),
        })

    p15_dates = {}
    for r in w1["前15天价格监控基准"].iter_rows(min_row=4, max_row=51, values_only=True):
        p15_dates[r[0]] = r[8]

    disk_units = []
    for r in w2["48单元提报明细"].iter_rows(min_row=4, max_row=51, values_only=True):
        disk_units.append({
            "unit_id": r[0], "sku": r[1], "ch_id": r[3], "fulfill_mode": r[5],
            "list_promo_price": float(r[6]), "p15_min_price": float(r[7]),
            "p15_min_date": p15_dates[r[0]],
            "plat_sub": float(r[8]), "brand_sub": float(r[9]),
            "daily_qty": int(r[11]), "fulfill_rate": float(r[13]),
        })

    d_sku_eval, d_units_eval = evaluate_all(disk_skus, disk_ch, disk_modes, disk_batches, disk_units)
    assert len(d_units_eval) == 48
    for u_mem, u_dsk in zip(UNITS_EVAL, d_units_eval):
        assert u_mem["unit_id"] == u_dsk["unit_id"]
        assert u_mem["decision"] == u_dsk["decision"]
        assert u_mem["net_margin_rate"] == u_dsk["net_margin_rate"]
        assert u_mem["cov_elig_days"] == u_dsk["cov_elig_days"]
        assert u_mem["fail_codes"] == u_dsk["fail_codes"]

    # 3. 核对交付物Sheet4每一行关键写值与公式列对应无误
    mat_rows = list(wd["48单元全规则判定矩阵"].iter_rows(min_row=5, max_row=52, values_only=True))
    assert len(mat_rows) == 48
    for u_dsk, mr in zip(d_units_eval, mat_rows):
        assert mr[0] == u_dsk["unit_id"]
        assert mr[32] == u_dsk["elig_stock"]
        assert mr[51] == u_dsk["fail_reason"]

    # 4. 确认全部 6 个 xlsx 文件 >= 3000B
    for p in [os.path.join(ATT, fn) for fn in sorted(os.listdir(ATT)) if fn.endswith(".xlsx")] + [del_path]:
        sz = os.path.getsize(p)
        assert sz >= 3000, f"File too small: {p} ({sz}B)"

    return formula_cells


# ============ 11. 主流程：落盘 xlsx + 独立复算 + 写入 stats.json ============
def main():
    build_attachments()
    del_path = build_deliverable()
    formula_cells = verify_from_disk(del_path)

    sel_all = [x for x in UNITS_EVAL if x["decision"] == "入选"]
    bak_all = [x for x in UNITS_EVAL if x["decision"] == "备选"]
    exc_all = [x for x in UNITS_EVAL if x["decision"] == "排除"]

    tot_budget_cap = sum2(c[5] for c in CHANNELS)
    tot_bsub_14d = sum2(x["bsub_14d"] for x in sel_all)
    tot_psub_14d = sum2(x["psub_14d"] for x in sel_all)
    tot_dual_14d = sum2(x["dual_sub_14d"] for x in sel_all)
    tot_gmv_14d = sum2(x["gmv_14d"] for x in sel_all)
    tot_np_14d = sum2(x["net_profit_14d"] for x in sel_all)
    tot_rem = f2(tot_budget_cap - tot_dual_14d)

    stats = {
        "tid": TID,
        "brand": "棉朵BloomBaby",
        "asof_date": ASOF_STR,
        "promo_window": PROMO_WINDOW,
        "promo_days": PROMO_DAYS,
        "price_window": PRICE_WINDOW,
        "currency": "CNY",
        "formula_cells_in_deliverable": formula_cells,
        "counts": {
            "skus_total": len(SKUS_RAW),
            "skus_pass_sel01": sum(1 for v in SKU_EVAL.values() if v["pass_01"]),
            "skus_fail_sel01": sum(1 for v in SKU_EVAL.values() if not v["pass_01"]),
            "channels": len(CHANNELS),
            "fulfill_modes": len(FULFILL_MODES),
            "batches": len(BATCHES_RAW),
            "units_total": len(UNITS_EVAL),
            "units_pass_sel01": sum(1 for x in UNITS_EVAL if x["pass_01"]),
            "units_pass_all_hard": sum(1 for x in UNITS_EVAL if x["pass_all_hard"]),
            "units_hard_blocked_after_sel01": sum(1 for x in UNITS_EVAL if x["pass_01"] and not x["pass_all_hard"]),
            "total_quota": sum(c[4] for c in CHANNELS),
            "total_backup_cap": sum(c[6] for c in CHANNELS),
            "selected": len(sel_all),
            "backup": len(bak_all),
            "excluded": len(exc_all),
            "overall_select_rate": f4(len(sel_all) / len(UNITS_EVAL)),
            "quota_fill_rate": f4(len(sel_all) / sum(c[4] for c in CHANNELS)),
        },
        "budgets_cny": {
            "total_budget_cap": tot_budget_cap,
            "sel_brand_sub_14d": tot_bsub_14d,
            "sel_plat_sub_14d": tot_psub_14d,
            "sel_dual_sub_14d": tot_dual_14d,
            "budget_util_rate": f4(tot_dual_14d / tot_budget_cap),
            "budget_rem": tot_rem,
            "sel_gmv_14d": tot_gmv_14d,
            "sel_net_profit_14d": tot_np_14d,
            "bak_brand_sub_14d": sum2(x["bsub_14d"] for x in bak_all),
            "bak_plat_sub_14d": sum2(x["psub_14d"] for x in bak_all),
            "bak_dual_sub_14d": sum2(x["dual_sub_14d"] for x in bak_all),
            "bak_gmv_14d": sum2(x["gmv_14d"] for x in bak_all),
            "bak_net_profit_14d": sum2(x["net_profit_14d"] for x in bak_all),
        },
        "channel_stats": CH_STATS,
        "category_stats": CAT_STATS,
        "sku_stats": SKU_STATS,
        "backup_pool": BACKUP_DETAILS,
        "nb_db01_conflicts": NB_CONFLICTS,
        "nb_db01_conflict_totals": {
            "delta_gmv_14d": sum2(c["delta_gmv_14d"] for c in NB_CONFLICTS),
            "delta_profit_14d": sum2(c["delta_profit_14d"] for c in NB_CONFLICTS),
        },
        "excluded_units": [
            {
                "unit_id": x["unit_id"], "sku": x["sku"], "sku_name": x["sku_name"],
                "ch_id": x["ch_id"], "ch_name": x["ch_name"], "fail_codes": x["fail_codes"],
                "fail_reason": x["fail_reason"], "net_margin_rate": x["net_margin_rate"],
                "final_price": x["final_price"], "disc_vs_p15": x["disc_vs_p15"],
                "phys_stock": x["phys_stock"], "elig_stock": x["elig_stock"],
                "cov_elig_days": x["cov_elig_days"], "fulfill_rate": x["fulfill_rate"],
            }
            for x in exc_all
        ],
        "selected_units": [
            {
                "unit_id": x["unit_id"], "sku": x["sku"], "sku_name": x["sku_name"],
                "ch_id": x["ch_id"], "ch_name": x["ch_name"], "ch_rank": x["ch_rank"],
                "final_price": x["final_price"], "brand_rev": x["brand_rev"],
                "net_margin_cny": x["net_margin_cny"], "net_margin_rate": x["net_margin_rate"],
                "disc_vs_p15": x["disc_vs_p15"], "cov_elig_days": x["cov_elig_days"],
                "bsub_14d": x["bsub_14d"], "psub_14d": x["psub_14d"], "dual_sub_14d": x["dual_sub_14d"],
                "gmv_14d": x["gmv_14d"], "net_profit_14d": x["net_profit_14d"],
            }
            for x in sorted(sel_all, key=lambda z: ([c[0] for c in CHANNELS].index(z["ch_id"]), z["ch_rank"]))
        ],
        "all_units": UNITS_EVAL,
    }

    stats_path = os.path.join(TMP, "stats.json")
    with open(stats_path, "w", encoding="utf-8") as f:
        json.dump(stats, f, ensure_ascii=False, indent=1, default=str)

    print(f"OK! Generated 5 attachments + 1 deliverable ({formula_cells} formulas) + stats.json")
    print(f"Counts: 48={len(sel_all)}入选+{len(bak_all)}备选+{len(exc_all)}排除; 14d双端补贴=¥{tot_dual_14d:,.2f}/¥{tot_budget_cap:,.2f} ({stats['budgets_cny']['budget_util_rate']*100:.1f}%)")


if __name__ == "__main__":
    main()
