#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037434089525034 · 品类战略规划工作流 > 分析品类市场规模（P1，meta_hit=true）
场景：2026 中国大陆一二线城市母婴敏肌洗护与有机棉纺睡袋自下而上市场规模与 TAM / SAM / SOM 测算
口径：纯 CNY 人民币口径（含税有效终端净零售额），覆盖 4 大目标渠道：
      天猫官方旗舰店 / 京东自营及POP / 微信小程序私域 / 直营旗舰店(SH-S01 上海静安、CD-S01 成都春熙)
基准时点：2026-01-05（依据 2025 全年实绩锁数与 2026–2028 年度规划参数）
产出：
  - answers/7709037434089525034/attachments/ × 5 份原始输入工作簿（每份 >= 3000B）
  - answers/7709037434089525034/deliverables/2026中国一二线母婴敏肌洗护与有机棉睡袋市场规模测算报告.xlsx（7 Sheet 含真实 Excel 公式）
  - answers/7709037434089525034/tmp/stats.json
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
from xlsx_common import autowidth, style_header, write_title

TID = "7709037434089525034"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF = "2026-01-05"
DELIV_NAME = "2026中国一二线母婴敏肌洗护与有机棉睡袋市场规模测算报告.xlsx"


# ============ 精度工具（与 Excel ROUND(..., n) 一致的 ROUND_HALF_UP） ============
def dec(val):
    return Decimal(str(val))


def d_round(val, n=2):
    q = Decimal("1") if n == 0 else Decimal("1." + "0" * n)
    return dec(val).quantize(q, rounding=ROUND_HALF_UP)


def f_round(val, n=2):
    return float(d_round(val, n))


def sum_d(vals, n=2):
    q = Decimal("1") if n == 0 else Decimal("1." + "0" * n)
    return float(sum((dec(x) for x in vals), Decimal("0")).quantize(q, rounding=ROUND_HALF_UP))


# ============ Excel 样式助手 ============
THIN = Side(border_style="thin", color="D9D9D9")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP_TOP = Alignment(wrap_text=True, vertical="top")
RIGHT_TOP = Alignment(horizontal="right", vertical="top")
SUB_FILL = PatternFill("solid", fgColor="EEF2FA")
TOT_FILL = PatternFill("solid", fgColor="FCE4D6")
NOTE_FONT = Font(italic=True, color="444444", size=10)
BOLD_FONT = Font(bold=True)


def put_note(ws, row, text, ncol=8):
    ws.cell(row=row, column=1, value=text).font = NOTE_FONT
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)


def write_table(ws, start_row, headers, rows, widths=None, fmts=None, total_row_idx=None):
    ncol = len(headers)
    for c, h in enumerate(headers, 1):
        ws.cell(row=start_row, column=c, value=h)
    style_header(ws, start_row, ncol)
    for c in range(1, ncol + 1):
        ws.cell(row=start_row, column=c).border = BORDER

    for r_off, row_vals in enumerate(rows, 1):
        rr = start_row + r_off
        is_tot = (total_row_idx is not None and r_off == total_row_idx)
        for c, v in enumerate(row_vals, 1):
            cell = ws.cell(row=rr, column=c, value=v)
            cell.border = BORDER
            if is_tot:
                cell.font = BOLD_FONT
                cell.fill = TOT_FILL
            if fmts and c in fmts:
                cell.number_format = fmts[c]
                cell.alignment = RIGHT_TOP
            elif isinstance(v, (int, float)) and not isinstance(v, bool):
                cell.alignment = RIGHT_TOP
            else:
                cell.alignment = WRAP_TOP
    if widths:
        autowidth(ws, widths)
    return start_row + len(rows)


# ============ 1. 源数据定义：地域与人口基盘（附件01） ============
REGIONS_RAW = [
    ("REG-01", "一线-上海", "一线", "是", 0.96, "是", "SH-S01", 7.20, 15.00, 23.80),
    ("REG-02", "一线-北京", "一线", "是", 0.96, "否", "无", 7.00, 14.60, 23.40),
    ("REG-03", "一线-深圳", "一线", "是", 0.96, "否", "无", 9.20, 18.40, 28.40),
    ("REG-04", "一线-广州", "一线", "是", 0.96, "否", "无", 7.60, 15.80, 24.60),
    ("REG-05", "二线-长三角(杭宁苏甬)", "二线", "是", 0.95, "否", "无", 19.60, 40.40, 65.00),
    ("REG-06", "二线-成渝(成都/重庆)", "二线", "是", 0.95, "是", "CD-S01", 18.80, 38.80, 62.40),
    ("REG-07", "二线-华中(武汉/长沙/合肥)", "二线", "是", 0.95, "否", "无", 15.40, 31.60, 51.00),
    ("REG-08", "二线-华北环渤海(津青济)", "二线", "是", 0.95, "否", "无", 13.80, 28.40, 45.80),
    ("REG-09", "二线-华南海西(厦福莞佛)", "二线", "是", 0.95, "否", "无", 13.20, 27.20, 43.60),
    ("REG-10", "二线-西北东北(西安/郑州/沈阳)", "二线", "是", 0.95, "否", "无", 11.00, 22.60, 36.40),
]

EXCLUDED_DEMO_ROWS = [
    ("REG-01", "一线-上海", "一线", "是", "37-72月(超龄对照组)", "否", 45.00, 0.96, "超3岁大童不纳入0-36月婴幼儿洗护睡袋口径"),
    ("REG-02", "一线-北京", "一线", "是", "37-72月(超龄对照组)", "否", 44.00, 0.96, "超3岁大童不纳入0-36月婴幼儿洗护睡袋口径"),
    ("REG-03", "一线-深圳", "一线", "是", "37-72月(超龄对照组)", "否", 54.00, 0.96, "超3岁大童不纳入0-36月婴幼儿洗护睡袋口径"),
    ("REG-05", "二线-长三角(杭宁苏甬)", "二线", "是", "37-72月(超龄对照组)", "否", 122.00, 0.95, "超3岁大童不纳入0-36月婴幼儿洗护睡袋口径"),
    ("REG-06", "二线-成渝(成都/重庆)", "二线", "是", "37-72月(超龄对照组)", "否", 118.00, 0.95, "超3岁大童不纳入0-36月婴幼儿洗护睡袋口径"),
    ("REG-07", "二线-华中(武汉/长沙/合肥)", "二线", "是", "37-72月(超龄对照组)", "否", 96.00, 0.95, "超3岁大童不纳入0-36月婴幼儿洗护睡袋口径"),
    ("REG-11", "三线及以下下沉市场对照组", "三线及以下", "否", "0-6月", "否", 315.00, 0.92, "非一二线城市群，R-01边界剔除"),
    ("REG-11", "三线及以下下沉市场对照组", "三线及以下", "否", "7-18月", "否", 645.00, 0.92, "非一二线城市群，R-01边界剔除"),
    ("REG-11", "三线及以下下沉市场对照组", "三线及以下", "否", "19-36月", "否", 1020.00, 0.92, "非一二线城市群，R-01边界剔除"),
    ("REG-11", "三线及以下下沉市场对照组", "三线及以下", "否", "37-72月(超龄对照组)", "否", 1960.00, 0.92, "双非口径（三线+超龄），R-01边界剔除"),
]

AGE_BRACKETS = ["0-6月", "7-18月", "19-36月"]

# ============ 2. 6个细分子品类定义与2026 TAM/SAM参数（附件01 & 附件02） ============
SUBCATS = [
    ("CAT-W1", "敏肌婴幼儿沐浴洗发露", "敏肌洗护", "BS-300 / BS-300S", "0-36月全龄适用",
     "温和无泪弱酸性配方，高频日耗基本盘"),
    ("CAT-W2", "敏肌护臀与舒缓面霜修护膏", "敏肌洗护", "CM-50 / CM-100", "0-36月全龄适用",
     "神经酰胺+氧化锌修护，新生儿与换季湿疹刚需"),
    ("CAT-W3", "敏肌特护身体乳与抚触油", "敏肌洗护", "LO-200 / OL-150", "0-36月全龄适用",
     "秋冬季干痒特护高毛利增长赛道"),
    ("CAT-S1", "新生儿防惊跳有机棉睡袋", "有机棉睡袋", "SW-01 (0.5-1.5 TOG)", "仅0-6月新生儿适用",
     "防惊跳包裹设计，7-36月生物阶段不适用(渗透=0%)"),
    ("CAT-S2", "分腿式四季恒温有机棉睡袋", "有机棉睡袋", "SW-02 (1.0-2.0 TOG)", "仅7-36月学步幼童适用",
     "6月以上踢被替代核心品，0-6月新生儿不适用(渗透=0%)"),
    ("CAT-S3", "秋冬加厚恒温有机棉连体睡袋", "有机棉睡袋", "CM-Winter / SW-03 (2.5-3.5 TOG)", "0-36月全龄适用",
     "冬季保暖刚需，件单价最高但退货与季节波动大"),
]

TAM_SAM_PARAMS = {
    ("CAT-W1", "一线", "0-6月"):   (0.84, 3.6, 76.0, 0.46, 124.0),
    ("CAT-W1", "一线", "7-18月"):  (0.82, 4.0, 74.0, 0.44, 120.0),
    ("CAT-W1", "一线", "19-36月"): (0.78, 4.2, 72.0, 0.42, 118.0),
    ("CAT-W1", "二线", "0-6月"):   (0.76, 3.3, 68.0, 0.38, 114.0),
    ("CAT-W1", "二线", "7-18月"):  (0.74, 3.7, 66.0, 0.36, 112.0),
    ("CAT-W1", "二线", "19-36月"): (0.68, 3.8, 64.0, 0.34, 110.0),

    ("CAT-W2", "一线", "0-6月"):   (0.86, 4.4, 72.0, 0.48, 118.0),
    ("CAT-W2", "一线", "7-18月"):  (0.78, 3.8, 70.0, 0.46, 116.0),
    ("CAT-W2", "一线", "19-36月"): (0.64, 3.2, 68.0, 0.44, 114.0),
    ("CAT-W2", "二线", "0-6月"):   (0.78, 4.0, 64.0, 0.40, 108.0),
    ("CAT-W2", "二线", "7-18月"):  (0.70, 3.4, 62.0, 0.38, 106.0),
    ("CAT-W2", "二线", "19-36月"): (0.56, 2.8, 60.0, 0.35, 104.0),

    ("CAT-W3", "一线", "0-6月"):   (0.62, 3.0, 88.0, 0.50, 146.0),
    ("CAT-W3", "一线", "7-18月"):  (0.58, 2.8, 86.0, 0.48, 144.0),
    ("CAT-W3", "一线", "19-36月"): (0.52, 2.4, 84.0, 0.46, 142.0),
    ("CAT-W3", "二线", "0-6月"):   (0.52, 2.7, 78.0, 0.42, 134.0),
    ("CAT-W3", "二线", "7-18月"):  (0.48, 2.5, 76.0, 0.40, 132.0),
    ("CAT-W3", "二线", "19-36月"): (0.42, 2.2, 74.0, 0.38, 130.0),

    ("CAT-S1", "一线", "0-6月"):   (0.68, 1.9, 156.0, 0.52, 242.0),
    ("CAT-S1", "一线", "7-18月"):  (0.00, 0.0, 156.0, 0.00, 242.0),
    ("CAT-S1", "一线", "19-36月"): (0.00, 0.0, 156.0, 0.00, 242.0),
    ("CAT-S1", "二线", "0-6月"):   (0.56, 1.7, 142.0, 0.44, 226.0),
    ("CAT-S1", "二线", "7-18月"):  (0.00, 0.0, 142.0, 0.00, 226.0),
    ("CAT-S1", "二线", "19-36月"): (0.00, 0.0, 142.0, 0.00, 226.0),

    ("CAT-S2", "一线", "0-6月"):   (0.00, 0.0, 205.0, 0.00, 318.0),
    ("CAT-S2", "一线", "7-18月"):  (0.66, 1.8, 205.0, 0.44, 318.0),
    ("CAT-S2", "一线", "19-36月"): (0.52, 1.5, 210.0, 0.42, 322.0),
    ("CAT-S2", "二线", "0-6月"):   (0.00, 0.0, 186.0, 0.00, 296.0),
    ("CAT-S2", "二线", "7-18月"):  (0.56, 1.6, 186.0, 0.36, 296.0),
    ("CAT-S2", "二线", "19-36月"): (0.42, 1.4, 190.0, 0.34, 300.0),

    ("CAT-S3", "一线", "0-6月"):   (0.42, 1.3, 222.0, 0.42, 344.0),
    ("CAT-S3", "一线", "7-18月"):  (0.48, 1.4, 228.0, 0.40, 348.0),
    ("CAT-S3", "一线", "19-36月"): (0.40, 1.2, 232.0, 0.38, 352.0),
    ("CAT-S3", "二线", "0-6月"):   (0.36, 1.2, 204.0, 0.34, 318.0),
    ("CAT-S3", "二线", "7-18月"):  (0.42, 1.3, 208.0, 0.33, 322.0),
    ("CAT-S3", "二线", "19-36月"): (0.34, 1.1, 212.0, 0.32, 326.0),
}

CHANNELS = ["天猫官方旗舰店", "京东自营/POP", "微信小程序私域", "直营旗舰店"]

CHANNEL_REACH_RULES = {
    ("一线", "是", "敏肌洗护"):   (0.33, 0.24, 0.11, 0.06),
    ("一线", "否", "敏肌洗护"):   (0.35, 0.25, 0.11, 0.00),
    ("二线", "是", "敏肌洗护"):   (0.33, 0.23, 0.10, 0.04),
    ("二线", "否", "敏肌洗护"):   (0.34, 0.24, 0.10, 0.00),
    ("一线", "是", "有机棉睡袋"): (0.35, 0.21, 0.11, 0.07),
    ("一线", "否", "有机棉睡袋"): (0.37, 0.22, 0.11, 0.00),
    ("二线", "是", "有机棉睡袋"): (0.34, 0.20, 0.10, 0.05),
    ("二线", "否", "有机棉睡袋"): (0.35, 0.21, 0.10, 0.00),
}

ALL_RETAIL_CHANNELS = [
    ("天猫平台货架电商", "棉朵对应：天猫官方旗舰店", "纳入SAM", "核心主阵地，一二线高净值母婴首选官方心智平台"),
    ("京东自营与POP品质货架", "棉朵对应：京东自营/POP", "纳入SAM", "次日达即时补货强心智，敏肌洗护高复购主仓"),
    ("品牌微信生态私域", "棉朵对应：微信小程序私域", "纳入SAM", "门店导购与育儿顾问沉淀会员池，高客单连带"),
    ("一二线核心商圈直营精品店", "棉朵对应：直营旗舰店(SH-S01/CD-S01)", "纳入SAM", "仅上海/成都两城计入物理覆盖，余8城市群直营=0%"),
    ("抖音/快手兴趣直播低价盘", "非棉朵重点覆盖/剔除低价白牌投流", "剔除出SAM", "高退货与低价白牌为主，不纳入中高端SAM口径"),
    ("拼多多平价拼团渠道", "非棉朵覆盖渠道", "剔除出SAM", "低价敏感客群，不符合敏肌专研/A类有机棉价格带"),
    ("三四线传统母婴加盟与商超", "非一二线目标渠道", "剔除出SAM", "地域及渠道结构均不在棉朵2026目标范围"),
]

# ============ 3. 自下而上测算 2026E TAM 与 SAM（180行底表） ============
DETAIL_ROWS = []
idx_counter = 0
for reg in REGIONS_RAW:
    reg_id, reg_name, tier, in_t12, hh_factor, has_store, store_code, pop06, pop718, pop1936 = reg
    pop_map = {"0-6月": pop06, "7-18月": pop718, "19-36月": pop1936}
    for age in AGE_BRACKETS:
        pop_raw = pop_map[age]
        eff_units = float(d_round(dec(pop_raw) * dec(hh_factor), 4))
        for sub in SUBCATS:
            sub_id, sub_name, cat_group, *_ = sub
            tam_pen, freq, tam_asp, prem_share, sam_asp = TAM_SAM_PARAMS[(sub_id, tier, age)]
            p_tm, p_jd, p_wx, p_st = CHANNEL_REACH_RULES[(tier, has_store, cat_group)]
            tot_reach = float(d_round(dec(p_tm) + dec(p_jd) + dec(p_wx) + dec(p_st), 4))

            tam_qty = float(d_round(dec(eff_units) * dec(tam_pen) * dec(freq), 4))
            tam_amt = float(d_round(dec(tam_qty) * dec(tam_asp), 2))
            sam_qty = float(d_round(dec(tam_qty) * dec(prem_share) * dec(tot_reach), 4))

            sam_tm = float(d_round(dec(tam_qty) * dec(prem_share) * dec(p_tm) * dec(sam_asp), 2))
            sam_jd = float(d_round(dec(tam_qty) * dec(prem_share) * dec(p_jd) * dec(sam_asp), 2))
            sam_wx = float(d_round(dec(tam_qty) * dec(prem_share) * dec(p_wx) * dec(sam_asp), 2))
            sam_st = float(d_round(dec(tam_qty) * dec(prem_share) * dec(p_st) * dec(sam_asp), 2))
            sam_amt = sum_d([sam_tm, sam_jd, sam_wx, sam_st], 2)
            sam_tam_ratio = float(d_round(dec(sam_amt) / dec(tam_amt), 4)) if tam_amt > 0 else 0.0

            idx_counter += 1
            DETAIL_ROWS.append({
                "idx": idx_counter,
                "reg_id": reg_id, "reg_name": reg_name, "tier": tier, "has_store": has_store, "store_code": store_code,
                "age": age, "cat_group": cat_group, "sub_id": sub_id, "sub_name": sub_name,
                "pop_raw": pop_raw, "hh_factor": hh_factor, "eff_units": eff_units,
                "tam_pen": tam_pen, "freq": freq, "tam_asp": tam_asp,
                "tam_qty": tam_qty, "tam_amt": tam_amt,
                "prem_share": prem_share, "p_tm": p_tm, "p_jd": p_jd, "p_wx": p_wx, "p_st": p_st,
                "tot_reach": tot_reach, "sam_asp": sam_asp,
                "sam_qty": sam_qty, "sam_tm": sam_tm, "sam_jd": sam_jd, "sam_wx": sam_wx, "sam_st": sam_st,
                "sam_amt": sam_amt, "sam_tam_ratio": sam_tam_ratio,
            })

assert len(DETAIL_ROWS) == 180
assert sum_d([r["sam_st"] for r in DETAIL_ROWS if r["has_store"] == "否"]) == 0.0
assert sum_d([r["tam_amt"] for r in DETAIL_ROWS if r["sub_id"] == "CAT-S1" and r["age"] != "0-6月"]) == 0.0
assert sum_d([r["tam_amt"] for r in DETAIL_ROWS if r["sub_id"] == "CAT-S2" and r["age"] == "0-6月"]) == 0.0

SAM_2026_BY_SUB_CH = {}
for sub in SUBCATS:
    sid = sub[0]
    rows_s = [r for r in DETAIL_ROWS if r["sub_id"] == sid]
    SAM_2026_BY_SUB_CH[(sid, "天猫官方旗舰店")] = sum_d([r["sam_tm"] for r in rows_s])
    SAM_2026_BY_SUB_CH[(sid, "京东自营/POP")] = sum_d([r["sam_jd"] for r in rows_s])
    SAM_2026_BY_SUB_CH[(sid, "微信小程序私域")] = sum_d([r["sam_wx"] for r in rows_s])
    SAM_2026_BY_SUB_CH[(sid, "直营旗舰店")] = sum_d([r["sam_st"] for r in rows_s])

# ============ 4. 2025 历史基准、棉朵实绩（含退货率折净）与 2026–2028 增速驱动（附件03） ============
HIST_YOY_2026 = {
    "CAT-W1": {"tam_yoy": 0.025, "sam_yoy": 0.045},
    "CAT-W2": {"tam_yoy": 0.055, "sam_yoy": 0.095},
    "CAT-W3": {"tam_yoy": 0.095, "sam_yoy": 0.150},
    "CAT-S1": {"tam_yoy": 0.030, "sam_yoy": 0.060},
    "CAT-S2": {"tam_yoy": 0.105, "sam_yoy": 0.165},
    "CAT-S3": {"tam_yoy": 0.028, "sam_yoy": 0.050},
}

COTTON_2025_SPEC = {
    ("CAT-W1", "天猫官方旗舰店"): (1980.00, 0.038),
    ("CAT-W1", "京东自营/POP"):   (1420.00, 0.032),
    ("CAT-W1", "微信小程序私域"): (580.00,  0.022),
    ("CAT-W1", "直营旗舰店"):     (110.00,  0.018),

    ("CAT-W2", "天猫官方旗舰店"): (1620.00, 0.042),
    ("CAT-W2", "京东自营/POP"):   (1140.00, 0.035),
    ("CAT-W2", "微信小程序私域"): (490.00,  0.025),
    ("CAT-W2", "直营旗舰店"):     (95.00,   0.020),

    ("CAT-W3", "天猫官方旗舰店"): (680.00,  0.040),
    ("CAT-W3", "京东自营/POP"):   (460.00,  0.034),
    ("CAT-W3", "微信小程序私域"): (230.00,  0.024),
    ("CAT-W3", "直营旗舰店"):     (48.00,   0.018),

    ("CAT-S1", "天猫官方旗舰店"): (440.00,  0.085),
    ("CAT-S1", "京东自营/POP"):   (265.00,  0.075),
    ("CAT-S1", "微信小程序私域"): (148.00,  0.045),
    ("CAT-S1", "直营旗舰店"):     (34.00,   0.032),

    ("CAT-S2", "天猫官方旗舰店"): (1050.00, 0.110),
    ("CAT-S2", "京东自营/POP"):   (620.00,  0.095),
    ("CAT-S2", "微信小程序私域"): (340.00,  0.055),
    ("CAT-S2", "直营旗舰店"):     (75.00,   0.038),

    ("CAT-S3", "天猫官方旗舰店"): (760.00,  0.125),
    ("CAT-S3", "京东自营/POP"):   (450.00,  0.110),
    ("CAT-S3", "微信小程序私域"): (215.00,  0.065),
    ("CAT-S3", "直营旗舰店"):     (52.00,   0.040),
}

HIST_2025_TAM_BY_SUB = {}
for sub in SUBCATS:
    sid = sub[0]
    tam26 = sum_d([r["tam_amt"] for r in DETAIL_ROWS if r["sub_id"] == sid])
    HIST_2025_TAM_BY_SUB[sid] = float(d_round(dec(tam26) / (Decimal("1") + dec(HIST_YOY_2026[sid]["tam_yoy"])), 2))

HIST_2025_ROWS = []
for sub in SUBCATS:
    sid = sub[0]
    g_sam = HIST_YOY_2026[sid]["sam_yoy"]
    for ch in CHANNELS:
        sam26 = SAM_2026_BY_SUB_CH[(sid, ch)]
        sam25 = float(d_round(dec(sam26) / (Decimal("1") + dec(g_sam)), 2))
        gmv25, ret_rate = COTTON_2025_SPEC[(sid, ch)]
        net25 = float(d_round(dec(gmv25) * (Decimal("1") - dec(ret_rate)), 2))
        HIST_2025_ROWS.append({
            "sub_id": sid, "sub_name": sub[1], "cat_group": sub[2], "channel": ch,
            "sam_2025": sam25, "sam_2026": sam26,
            "cotton_gmv_2025": gmv25, "ret_rate_2025": ret_rate, "cotton_net_2025": net25,
            "share_2025": float(d_round(dec(net25) / dec(sam25), 4)) if sam25 > 0 else 0.0,
        })

FORECAST_DRIVERS = {
    "CAT-W1": (0.040, 0.035, 0.015, 0.010, 0.065, 0.055, 0.020, 0.018, "常规洗护进入存量替换期，敏肌替代拉动温和增长"),
    "CAT-W2": (0.088, 0.080, 0.045, 0.040, 0.125, 0.115, 0.048, 0.042, "二胎与城市换季过敏率上升推高功效修护客单与复购"),
    "CAT-W3": (0.145, 0.132, 0.085, 0.075, 0.195, 0.178, 0.085, 0.078, "身体乳+抚触油由大童与秋冬干敏需求驱动快速放量"),
    "CAT-S1": (0.052, 0.045, 0.020, 0.015, 0.085, 0.075, 0.025, 0.020, "受新生儿出生数约束，增长主要来自有机棉材质升级"),
    "CAT-S2": (0.155, 0.140, 0.090, 0.080, 0.210, 0.188, 0.095, 0.085, "分腿睡袋适龄周期长达30个月，一二线高渗透拉动最强"),
    "CAT-S3": (0.048, 0.042, 0.018, 0.015, 0.078, 0.068, 0.024, 0.020, "南北方供暖差异稳定，冬季款受竞品高退货挤压温和增长"),
}

# ============ 5. 竞争格局（2025 SAM 口径 TOP5 + 棉朵 + 长尾）与三重约束（附件04） ============
SAM_2025_BY_SUB = {s[0]: sum_d([r["sam_2025"] for r in HIST_2025_ROWS if r["sub_id"] == s[0]]) for s in SUBCATS}
NET_2025_BY_SUB = {s[0]: sum_d([r["cotton_net_2025"] for r in HIST_2025_ROWS if r["sub_id"] == s[0]]) for s in SUBCATS}
COTTON_SHARE_2025_BY_SUB = {sid: float(d_round(dec(NET_2025_BY_SUB[sid]) / dec(SAM_2025_BY_SUB[sid]), 4)) for sid in SAM_2025_BY_SUB}

COMP_OTHERS_DEF = {
    "CAT-W1": ([("贝亲优护(外资头部)", 0.2850), ("红色小象(国民头部)", 0.2420), ("启初敏肌线(国货老牌)", 0.1680), ("戴可思(新锐国货)", 0.0840)], 22),
    "CAT-W2": ([("艾维诺Aveeno(进口标杆)", 0.2150), ("纽强儿童润肤(敏肌专研)", 0.1760), ("松达山茶油(植物国货)", 0.1380), ("海龟爸爸(儿童专研)", 0.0920)], 20),
    "CAT-W3": ([("艾维诺Aveeno", 0.1480), ("松达抚触护理", 0.1220), ("润本温和身体乳", 0.1040), ("戴可思抚触系列", 0.0820)], 28),
    "CAT-S1": ([("良良婴童(传统棉纺)", 0.2240), ("欧孕Ouyun(垂直睡袋)", 0.1860), ("全棉时代(棉品头部)", 0.1450), ("十月结晶(母婴全品)", 0.0620)], 18),
    "CAT-S2": ([("欧孕Ouyun", 0.1580), ("蒂爱Tiai(睡眠棉品)", 0.1360), ("良良分腿款", 0.1120), ("全棉时代", 0.0940)], 24),
    "CAT-S3": ([("欧孕Ouyun", 0.2120), ("蒂爱Tiai", 0.1680), ("全棉时代", 0.1340), ("卡特兔睡眠线", 0.0880)], 20),
}

COMP_LANDSCAPE_ROWS = []
HHI_SUMMARY = {}

for sub in SUBCATS:
    sid = sub[0]
    comps, n_tail = COMP_OTHERS_DEF[sid]
    c_share = COTTON_SHARE_2025_BY_SUB[sid]
    named = list(comps) + [("棉朵BloomBaby(本品牌)", c_share)]
    named_sorted = sorted(named, key=lambda x: -x[1])
    sum_named = sum([x[1] for x in named_sorted])
    tail_share = float(d_round(Decimal("1") - dec(sum_named), 4))
    assert tail_share > 0.05

    rows_sub = []
    cr3 = sum_d([x[1] for x in named_sorted[:3]], 4)
    cr5 = sum_d([x[1] for x in named_sorted[:5]], 4)
    hhi_total = Decimal("0")
    cotton_rank = None
    top1_brand, top1_share = named_sorted[0]
    top3_share = named_sorted[2][1]

    for rk, (bname, bsh) in enumerate(named_sorted, 1):
        is_c = "棉朵BloomBaby" in bname
        if is_c:
            cotton_rank = rk
        hhi_part = float(d_round((dec(bsh) * Decimal("100")) ** 2, 2))
        hhi_total += dec(hhi_part)
        rows_sub.append({
            "sub_id": sid, "sub_name": sub[1], "rank": rk, "brand": bname,
            "role": "棉朵本品牌" if is_c else f"头部竞品#{rk}",
            "n_entities": 1, "sam_share": bsh,
            "sam_2025_amt": float(d_round(dec(SAM_2025_BY_SUB[sid]) * dec(bsh), 2)),
            "in_top3": "是" if rk <= 3 else "否",
            "in_top5": "是" if rk <= 5 else "否",
            "hhi_contrib": hhi_part,
        })

    tail_each = dec(tail_share) / Decimal(str(n_tail))
    hhi_tail = float(d_round(Decimal(str(n_tail)) * ((tail_each * Decimal("100")) ** 2), 2))
    hhi_total += dec(hhi_tail)
    rows_sub.append({
        "sub_id": sid, "sub_name": sub[1], "rank": 6, "brand": f"其他长尾品牌池({n_tail}家均值)",
        "role": "长尾聚合(按N家均分)",
        "n_entities": n_tail, "sam_share": tail_share,
        "sam_2025_amt": float(d_round(dec(SAM_2025_BY_SUB[sid]) * dec(tail_share), 2)),
        "in_top3": "否", "in_top5": "否",
        "hhi_contrib": hhi_tail,
    })

    hhi_val = float(d_round(hhi_total, 2))
    if hhi_val >= 1800:
        tier_lbl = "高度集中红海"
        max_delta_pp = 0.010
    elif hhi_val >= 1000:
        tier_lbl = "中度集中均衡"
        max_delta_pp = 0.018
    else:
        tier_lbl = "分散竞争蓝海"
        max_delta_pp = 0.025

    HHI_SUMMARY[sid] = {
        "sub_id": sid, "sub_name": sub[1], "cat_group": sub[2],
        "sam_2025": SAM_2025_BY_SUB[sid], "cotton_net_2025": NET_2025_BY_SUB[sid],
        "cotton_share_2025": c_share, "cotton_rank": cotton_rank,
        "top1_brand": top1_brand, "top1_share": top1_share,
        "gap_to_top1_pp": float(d_round(dec(top1_share) - dec(c_share), 4)),
        "gap_to_top1_amt": float(d_round(dec(SAM_2025_BY_SUB[sid]) * (dec(top1_share) - dec(c_share)), 2)),
        "top3_share": top3_share,
        "gap_to_top3_pp": float(d_round(max(Decimal("0"), dec(top3_share) - dec(c_share)), 4)),
        "cr3": cr3, "cr5": cr5, "hhi": hhi_val,
        "market_type": tier_lbl, "max_delta_pp": max_delta_pp,
    }
    COMP_LANDSCAPE_ROWS.extend(rows_sub)

assert HHI_SUMMARY["CAT-W1"]["market_type"] == "高度集中红海"
assert HHI_SUMMARY["CAT-W2"]["market_type"] == "中度集中均衡"
assert HHI_SUMMARY["CAT-W3"]["market_type"] == "分散竞争蓝海"
assert HHI_SUMMARY["CAT-S2"]["market_type"] == "分散竞争蓝海"

# ============ 6. 2026 商业期望目标与三重硬约束（附件04 Sheet 2） ============
# 精心校验24单元，使四大状态分布均衡、极具业务解释力：
# 竞争格局封顶(4): CAT-W1 天猫/京东/私域 + CAT-S3 天猫
# 供应链产能封顶(3): CAT-S1 天猫/京东/私域（有机长绒棉坯布+A类印染年度配额限制）
# 渠道预算/坪效封顶(8): 6品类直营旗舰店(SH-S01/CD-S01物理面积限制) + CAT-W2京东(ROI底线) + CAT-S3京东(高退货控费)
# 未触顶可达期望(9): CAT-W2天猫/私域 + CAT-W3天猫/京东/私域 + CAT-S2天猫/京东/私域 + CAT-S3私域
TARGET_CAP_INPUTS = {
    # CAT-W1: 2025 net=(1904.76, 1374.56, 567.24, 108.02); comp_cap=(2295.44, 1656.40, 682.13, 129.01)
    ("CAT-W1", "天猫官方旗舰店"): (2580.00, 2900.00, 2650.00, "红海品类头部壁垒高，+1.0pp竞争封顶生效"),
    ("CAT-W1", "京东自营/POP"):   (1840.00, 2200.00, 1920.00, "京东自营类目增速放缓，+1.0pp竞争封顶生效"),
    ("CAT-W1", "微信小程序私域"): (710.00,  880.00,  740.00,  "私域复购稳健但受品类红海总盘+1.0pp竞争上限锁死"),
    ("CAT-W1", "直营旗舰店"):     (155.00,  180.00,  116.00,  "SH-S01/CD-S01洗护专柜陈列坪效物理上限116万"),

    # CAT-W2: 2025 net=(1551.96, 1100.10, 477.75, 93.10); comp_cap=(2137.99, 1515.67, 656.41, 115.26)
    ("CAT-W2", "天猫官方旗舰店"): (2060.00, 2350.00, 2200.00, "敏肌面霜+护臀膏主阵地，规划2060万低于三上限(未触顶)"),
    ("CAT-W2", "京东自营/POP"):   (1500.00, 1750.00, 1380.00, "京东站内CPC上涨，ROI>=2.8红线约束投流上限1380万"),
    ("CAT-W2", "微信小程序私域"): (635.00,  780.00,  680.00,  "会员首单转复购私域转化稳健，低于三上限(未触顶)"),
    ("CAT-W2", "直营旗舰店"):     (140.00,  165.00,  108.00,  "门店护肤试用台面积限制，坪效上限108万"),

    # CAT-W3: 2025 net=(652.80, 444.36, 224.48, 47.14); comp_cap=(1178.75, 813.97, 388.60, 67.28)
    ("CAT-W3", "天猫官方旗舰店"): (1150.00, 1450.00, 1320.00, "分散蓝海战略增投赛道(+2.5pp空间足)，期望1150万未触顶"),
    ("CAT-W3", "京东自营/POP"):   (760.00,  980.00,  890.00,  "秋冬身体乳搭配套盒连带放量，未触顶"),
    ("CAT-W3", "微信小程序私域"): (365.00,  460.00,  410.00,  "育儿顾问推新礼盒转化率高，未触顶"),
    ("CAT-W3", "直营旗舰店"):     (86.00,   105.00,  62.00,   "门店体验台容量受限，坪效上限62万"),

    # CAT-S1: 2025 net=(402.60, 245.13, 141.34, 32.91); comp_cap=(510.45, 309.70, 174.21, 37.82)
    ("CAT-S1", "天猫官方旗舰店"): (580.00,  475.00,  610.00,  "新疆A类有机长绒棉坯布年度配额锁死，供应链上限475万"),
    ("CAT-S1", "京东自营/POP"):   (355.00,  295.00,  370.00,  "自营入仓需整批GOTS有机检疫排期，供应链上限295万"),
    ("CAT-S1", "微信小程序私域"): (205.00,  168.00,  215.00,  "新生儿旺季排产配额集中，私域可供配额上限168万"),
    ("CAT-S1", "直营旗舰店"):     (48.00,   44.00,   36.00,   "门店新生儿样衣陈列坪效上限36万(严于竞争37.82万与供应链44万)"),

    # CAT-S2: 2025 net=(934.50, 561.10, 321.30, 72.15); comp_cap=(1575.04, 943.69, 516.64, 101.29)
    ("CAT-S2", "天猫官方旗舰店"): (1480.00, 1850.00, 1680.00, "分腿睡袋扩产已完成+蓝海+2.5pp空间充裕，1480万未触顶"),
    ("CAT-S2", "京东自营/POP"):   (890.00,  1120.00, 1020.00, "京东母婴超品日坑位锁定，890万未触顶"),
    ("CAT-S2", "微信小程序私域"): (485.00,  610.00,  540.00,  "老客尺码迭代复购强，485万未触顶"),
    ("CAT-S2", "直营旗舰店"):     (128.00,  145.00,  92.00,   "门店童装棉纺墙面挂架上限92万"),

    # CAT-S3: 2025 net=(665.00, 400.50, 201.03, 49.92); comp_cap=(953.74, 572.74, 285.55, 61.43)
    ("CAT-S3", "天猫官方旗舰店"): (1020.00, 1120.00, 1060.00, "冬季厚款存量竞争加剧，受+1.8pp竞争上限953.74万封顶"),
    ("CAT-S3", "京东自营/POP"):   (590.00,  680.00,  515.00,  "高退货率(11.0%)压低净销ROI，主动控费投放上限515万"),
    ("CAT-S3", "微信小程序私域"): (265.00,  320.00,  285.00,  "私域顾问精准尺码推荐退货仅6.5%，265万未触顶"),
    ("CAT-S3", "直营旗舰店"):     (76.00,   92.00,   56.00,   "冬季厚睡袋占门店后仓容积，坪效上限56万"),
}

SOM_ROWS = []
for hrow in HIST_2025_ROWS:
    sid = hrow["sub_id"]
    ch = hrow["channel"]
    sam26 = hrow["sam_2026"]
    sam25 = hrow["sam_2025"]
    net25 = hrow["cotton_net_2025"]
    sh25 = hrow["share_2025"]
    max_dpp = HHI_SUMMARY[sid]["max_delta_pp"]
    comp_cap_sh = min(1.0, float(d_round(dec(sh25) + dec(max_dpp), 4)))
    comp_cap_amt = float(d_round(dec(sam26) * dec(comp_cap_sh), 2))

    tgt_amt, sup_cap, ch_cap, cap_note = TARGET_CAP_INPUTS[(sid, ch)]
    som_amt = min(tgt_amt, comp_cap_amt, sup_cap, ch_cap)

    if som_amt == tgt_amt:
        bottleneck = "未触顶(可达期望)"
    elif som_amt == comp_cap_amt:
        bottleneck = "竞争格局封顶"
    elif som_amt == sup_cap:
        bottleneck = "供应链产能封顶"
    else:
        bottleneck = "渠道预算/坪效封顶"

    som_sh26 = float(d_round(dec(som_amt) / dec(sam26), 4)) if sam26 > 0 else 0.0
    delta_pp = float(d_round(dec(som_sh26) - dec(sh25), 4))
    tgt_gap = float(d_round(dec(tgt_amt) - dec(som_amt), 2))
    assert som_amt >= net25, f"{sid}/{ch}: som {som_amt} < net25 {net25}"

    SOM_ROWS.append({
        "sub_id": sid, "sub_name": hrow["sub_name"], "cat_group": hrow["cat_group"], "channel": ch,
        "sam_2025": sam25, "net_2025": net25, "sh_2025": sh25,
        "sam_2026": sam26, "max_delta_pp": max_dpp, "comp_cap_amt": comp_cap_amt,
        "tgt_amt": tgt_amt, "sup_cap_amt": sup_cap, "ch_cap_amt": ch_cap,
        "som_2026": som_amt, "som_sh_2026": som_sh26, "delta_pp": delta_pp,
        "tgt_gap": tgt_gap, "bottleneck": bottleneck, "note": cap_note,
    })

# 2025->2028E 多情景预测计算（确保与 Excel 公式中的 ROUND(..., 4) 分享口径完全一致）
FORECAST_ROWS = []
for sub in SUBCATS:
    sid = sub[0]
    tam25 = HIST_2025_TAM_BY_SUB[sid]
    tam26 = sum_d([r["tam_amt"] for r in DETAIL_ROWS if r["sub_id"] == sid])
    sam25 = SAM_2025_BY_SUB[sid]
    sam26 = sum_d([r["sam_amt"] for r in DETAIL_ROWS if r["sub_id"] == sid])
    som25 = NET_2025_BY_SUB[sid]
    som26 = sum_d([r["som_2026"] for r in SOM_ROWS if r["sub_id"] == sid])

    b27, b28, c27, c28, o27, o28, tb27, tb28, dnote = FORECAST_DRIVERS[sid]
    tam27_b = float(d_round(dec(tam26) * (Decimal("1") + dec(tb27)), 2))
    tam28_b = float(d_round(dec(tam27_b) * (Decimal("1") + dec(tb28)), 2))
    sam27_b = float(d_round(dec(sam26) * (Decimal("1") + dec(b27)), 2))
    sam28_b = float(d_round(dec(sam27_b) * (Decimal("1") + dec(b28)), 2))
    sam27_c = float(d_round(dec(sam26) * (Decimal("1") + dec(c27)), 2))
    sam28_c = float(d_round(dec(sam27_c) * (Decimal("1") + dec(c28)), 2))
    sam27_o = float(d_round(dec(sam26) * (Decimal("1") + dec(o27)), 2))
    sam28_o = float(d_round(dec(sam27_o) * (Decimal("1") + dec(o28)), 2))

    max_d = HHI_SUMMARY[sid]["max_delta_pp"]
    sh26 = float(d_round(dec(som26) / dec(sam26), 4))
    step_pp = 0.004 if sid == "CAT-S1" else float(d_round(dec(max_d) * Decimal("0.60"), 4))
    sh27_b = min(1.0, float(d_round(dec(sh26) + dec(step_pp), 4)))
    sh28_b = min(1.0, float(d_round(dec(sh27_b) + dec(step_pp), 4)))
    som27_b = float(d_round(dec(sam27_b) * dec(sh27_b), 2))
    som28_b = float(d_round(dec(sam28_b) * dec(sh28_b), 2))

    sh27_c = float(d_round(dec(sh26) + Decimal("0.001"), 4))
    sh28_c = float(d_round(dec(sh27_c) + Decimal("0.001"), 4))
    som27_c = float(d_round(dec(sam27_c) * dec(sh27_c), 2))
    som28_c = float(d_round(dec(sam28_c) * dec(sh28_c), 2))

    sh27_o = float(d_round(dec(sh26) + dec(max_d), 4))
    sh28_o = float(d_round(dec(sh27_o) + dec(max_d), 4))
    som27_o = float(d_round(dec(sam27_o) * dec(sh27_o), 2))
    som28_o = float(d_round(dec(sam28_o) * dec(sh28_o), 2))

    cagr_sam_25_28 = float(d_round((dec(sam28_b) / dec(sam25)) ** (Decimal("1") / Decimal("3")) - Decimal("1"), 4))
    cagr_sam_26_28 = float(d_round((dec(sam28_b) / dec(sam26)) ** (Decimal("1") / Decimal("2")) - Decimal("1"), 4))
    cagr_som_25_28 = float(d_round((dec(som28_b) / dec(som25)) ** (Decimal("1") / Decimal("3")) - Decimal("1"), 4))

    FORECAST_ROWS.append({
        "sub_id": sid, "sub_name": sub[1], "cat_group": sub[2],
        "tam_2025": tam25, "tam_2026": tam26, "tam_2027_b": tam27_b, "tam_2028_b": tam28_b,
        "sam_2025": sam25, "sam_2026": sam26, "sam_2027_b": sam27_b, "sam_2028_b": sam28_b,
        "sam_2027_c": sam27_c, "sam_2028_c": sam28_c, "sam_2027_o": sam27_o, "sam_2028_o": sam28_o,
        "som_2025": som25, "som_2026": som26, "som_2027_b": som27_b, "som_2028_b": som28_b,
        "som_2027_c": som27_c, "som_2028_c": som28_c, "som_2027_o": som27_o, "som_2028_o": som28_o,
        "b27": b27, "b28": b28, "c27": c27, "c28": c28, "o27": o27, "o28": o28,
        "tb27": tb27, "tb28": tb28, "step_pp": step_pp, "max_d": max_d,
        "sh26": sh26, "sh27_b": sh27_b, "sh28_b": sh28_b,
        "cagr_sam_25_28": cagr_sam_25_28, "cagr_sam_26_28": cagr_sam_26_28, "cagr_som_25_28": cagr_som_25_28,
        "driver_note": dnote,
    })


# ============ 7. 生成 5 个输入附件 (.xlsx) ============

# --- 附件01_一二线城市母婴人口与消费参数表.xlsx ---
wb1 = openpyxl.Workbook()
ws1_1 = wb1.active
ws1_1.title = "城市适龄人口明细"
write_title(ws1_1, f"棉朵BloomBaby 2026 一二线城市母婴适龄人口明细表（基准 {ASOF}，含对照组边界）", 9)
put_note(ws1_1, 2, "口径提醒(R-01)：仅「是否一二线=是」且「是否0-36月=是」的 30 行纳入测算；37-72月超龄组及 REG-11 三线以下对照组必须剔除！", 9)
att1_rows = []
for reg in REGIONS_RAW:
    reg_id, reg_name, tier, in_t12, hh, has_st, st_code, p06, p718, p1936 = reg
    for age, pop_v in [("0-6月", p06), ("7-18月", p718), ("19-36月", p1936)]:
        att1_rows.append([reg_id, reg_name, tier, in_t12, age, "是", pop_v, hh,
                          f"有效目标单元（直营门店：{st_code}）"])
for ex in EXCLUDED_DEMO_ROWS:
    att1_rows.append(list(ex))
write_table(ws1_1, 3,
            ["地域ID", "城市群名称", "城市线级", "是否一二线", "月龄段", "是否0-36月", "适龄婴幼儿(万人)", "户均独立消费折算系数", "口径备注"],
            att1_rows, fmts={7: "#,##0.00", 8: "0.00"},
            widths=[9, 26, 11, 11, 18, 12, 16, 18, 34])

ws1_2 = wb1.create_sheet("细分子品类渗透与频次参数")
write_title(ws1_2, "6大细分子品类 2026E TAM 渗透率、年均件数与成交均价参数表", 10)
put_note(ws1_2, 2, "生物月龄约束(R-02)：CAT-S1 防惊跳睡袋仅适用 0-6 月（7-36 月渗透=0.0%）；CAT-S2 分腿睡袋仅适用 7-36 月（0-6 月渗透=0.0%）。", 10)
p_rows = []
for sub in SUBCATS:
    sid, sname, cg, sku_a, age_r, note = sub
    for tier in ["一线", "二线"]:
        for age in AGE_BRACKETS:
            pen, freq, t_asp, prem_sh, s_asp = TAM_SAM_PARAMS[(sid, tier, age)]
            p_rows.append([sid, sname, cg, sku_a, tier, age, pen, freq, t_asp, age_r])
write_table(ws1_2, 3,
            ["子品类ID", "子品类名称", "品类大类", "棉朵核心SKU", "城市线级", "月龄段", "2026E TAM渗透率", "年均消费件数", "TAM成交均价(元/件)", "适用月龄规则"],
            p_rows, fmts={7: "0.0%", 8: "0.0", 9: "#,##0.00"},
            widths=[9, 28, 12, 22, 9, 10, 15, 13, 18, 26])
wb1.save(os.path.join(ATT, "附件01_一二线城市母婴人口与消费参数表.xlsx"))

# --- 附件02_SAM中高端需求与四渠道可达率表.xlsx ---
wb2 = openpyxl.Workbook()
ws2_1 = wb2.active
ws2_1.title = "全市场渠道结构与SAM口径"
write_title(ws2_1, "中国大陆母婴零售渠道结构与棉朵BloomBaby SAM 纳入判定标准", 4)
write_table(ws2_1, 3, ["渠道板块", "棉朵对应执行渠道", "SAM口径判定", "业务归因与界定说明"],
            [list(x) for x in ALL_RETAIL_CHANNELS], widths=[26, 32, 14, 48])

ws2_2 = wb2.create_sheet("SAM中高端占比与均价")
write_title(ws2_2, "6大细分子品类 2026E 中高端敏肌/有机棉筛选率与 SAM 成交均价(CNY)", 8)
sam_p_rows = []
for sub in SUBCATS:
    sid, sname, cg, *_ = sub
    for tier in ["一线", "二线"]:
        for age in AGE_BRACKETS:
            pen, freq, t_asp, prem_sh, s_asp = TAM_SAM_PARAMS[(sid, tier, age)]
            sam_p_rows.append([sid, sname, cg, tier, age, prem_sh, s_asp,
                               "洗护>=68元 / 睡袋>=168元中高端敏肌与A类有机棉"])
write_table(ws2_2, 3,
            ["子品类ID", "子品类名称", "品类大类", "城市线级", "月龄段", "中高端需求占比", "SAM成交均价(元/件)", "价格带与材质界定"],
            sam_p_rows, fmts={6: "0.0%", 7: "#,##0.00"},
            widths=[9, 28, 12, 9, 10, 15, 18, 38])

ws2_3 = wb2.create_sheet("城市群四渠道可达比例")
write_title(ws2_3, "10大一二线城市群分四大目标渠道 SAM 可达覆盖率矩阵", 11)
put_note(ws2_3, 2, "地理约束(R-03)：仅一线-上海(SH-S01)与二线-成渝(CD-S01)计入线下直营可达份额，余 8 城市群直营=0.0%。", 11)
ch_rows = []
for reg in REGIONS_RAW:
    reg_id, reg_name, tier, in_t12, hh, has_st, st_code, *_ = reg
    for cg in ["敏肌洗护", "有机棉睡袋"]:
        ptm, pjd, pwx, pst = CHANNEL_REACH_RULES[(tier, has_st, cg)]
        ch_rows.append([reg_id, reg_name, tier, has_st, st_code, cg, ptm, pjd, pwx, pst,
                        round(ptm + pjd + pwx + pst, 4)])
write_table(ws2_3, 3,
            ["地域ID", "城市群名称", "城市线级", "直营覆盖", "直营门店", "品类大类",
             "天猫官方旗舰店", "京东自营/POP", "微信小程序私域", "直营旗舰店", "四渠道总可达率"],
            ch_rows, fmts={7: "0.0%", 8: "0.0%", 9: "0.0%", 10: "0.0%", 11: "0.0%"},
            widths=[9, 26, 9, 10, 10, 12, 15, 14, 15, 12, 15])
wb2.save(os.path.join(ATT, "附件02_SAM中高端需求与四渠道可达率表.xlsx"))

# --- 附件03_棉朵2025实绩与2026至2028增长预测参数表.xlsx ---
wb3 = openpyxl.Workbook()
ws3_1 = wb3.active
ws3_1.title = "2025基准大盘与棉朵实绩"
write_title(ws3_1, "2025 全年行业基准规模与棉朵BloomBaby 分品类分渠道 GMV 及退货率明细（万元 CNY）", 9)
put_note(ws3_1, 2, "净销口径(R-04)：必须先按 净销售额 = GMV × (1 - 退货率) 折算，再与 2025 SAM 对比计算历史真实份额。", 9)
h_att_rows = [
    [r["sub_id"], r["sub_name"], r["cat_group"], r["channel"],
     HIST_2025_TAM_BY_SUB[r["sub_id"]], r["sam_2025"], r["cotton_gmv_2025"], r["ret_rate_2025"],
     "2025全年含税锁数"]
    for r in HIST_2025_ROWS
]
write_table(ws3_1, 3,
            ["子品类ID", "子品类名称", "品类大类", "渠道名称", "2025品类TAM参考(万元)",
             "2025渠道SAM(万元)", "2025棉朵GMV(万元)", "2025渠道退货率", "备注"],
            h_att_rows, fmts={5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "0.0%"},
            widths=[9, 28, 12, 16, 20, 18, 18, 14, 18])

ws3_2 = wb3.create_sheet("2026至2028三情景增长驱动")
write_title(ws3_2, "2026→2028E 细分子品类三情景（基准/保守/乐观）增长驱动系数表", 12)
fc_att_rows = []
for sub in SUBCATS:
    sid = sub[0]
    b27, b28, c27, c28, o27, o28, tb27, tb28, dnote = FORECAST_DRIVERS[sid]
    fc_att_rows.append([sid, sub[1], sub[2], tb27, tb28, b27, b28, c27, c28, o27, o28, dnote])
write_table(ws3_2, 3,
            ["子品类ID", "子品类名称", "品类大类", "TAM基准27增速", "TAM基准28增速",
             "SAM基准27增速", "SAM基准28增速", "SAM保守27增速", "SAM保守28增速", "SAM乐观27增速", "SAM乐观28增速", "驱动逻辑"],
            fc_att_rows, fmts={i: "0.0%" for i in range(4, 12)},
            widths=[9, 28, 12, 13, 13, 13, 13, 13, 13, 13, 13, 42])
wb3.save(os.path.join(ATT, "附件03_棉朵2025实绩与2026至2028增长预测参数表.xlsx"))

# --- 附件04_竞争格局与2026可达SOM约束边界表.xlsx ---
wb4 = openpyxl.Workbook()
ws4_1 = wb4.active
ws4_1.title = "细分子品类竞争格局TOP5"
write_title(ws4_1, "6大细分子品类 2025 SAM 竞争格局明细（主要品牌 + 棉朵 + 长尾池，合计=100%）", 7)
put_note(ws4_1, 2, "HHI算法(R-05)：主要品牌按 (份额×100)² 计算；长尾品牌池按 N 家均分计算 N×((长尾份额/N)×100)²，汇总判别格局类型。", 7)
comp_att_rows = [
    [r["sub_id"], r["sub_name"], r["rank"], r["brand"], r["role"], r["n_entities"], r["sam_share"]]
    for r in COMP_LANDSCAPE_ROWS
]
write_table(ws4_1, 3,
            ["子品类ID", "子品类名称", "份额排名", "品牌主体", "品牌角色", "主体家数", "2025 SAM市占率"],
            comp_att_rows, fmts={7: "0.00%"},
            widths=[9, 28, 9, 28, 22, 10, 16])

ws4_2 = wb4.create_sheet("2026棉朵目标与供给渠道上限")
write_title(ws4_2, "2026 棉朵分品类分渠道商业期望目标、供应链产能上限与渠道投放/坪效上限（万元 CNY）", 8)
put_note(ws4_2, 2, "三重封顶门禁(R-06)：2026可达SOM = min(商业期望目标, 竞争格局增量封顶, 供应链产能上限, 渠道投放/坪效上限)。", 8)
cap_att_rows = []
for sub in SUBCATS:
    sid = sub[0]
    for ch in CHANNELS:
        tgt, sup, chc, cnote = TARGET_CAP_INPUTS[(sid, ch)]
        cap_att_rows.append([sid, sub[1], sub[2], ch, tgt, sup, chc, cnote])
write_table(ws4_2, 3,
            ["子品类ID", "子品类名称", "品类大类", "渠道名称", "2026商业期望目标(万元)",
             "供应链可交付上限(万元)", "渠道投放/坪效上限(万元)", "约束条件说明"],
            cap_att_rows, fmts={5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00"},
            widths=[9, 28, 12, 16, 20, 20, 22, 46])
wb4.save(os.path.join(ATT, "附件04_竞争格局与2026可达SOM约束边界表.xlsx"))

# --- 附件05_测算口径与规则标准.xlsx ---
wb5 = openpyxl.Workbook()
ws5_1 = wb5.active
ws5_1.title = "规则与公式标准(R-01~R-08)"
write_title(ws5_1, f"2026 中国大陆一二线城市品类市场规模测算口径与规则标准（基准 {ASOF}）", 4)
RULES_ROWS = [
    ["R-01", "范围与币种口径锁定",
     "仅计入中国大陆一二线城市（REG-01~10 共4一线+6二线群）且适龄 0-36 个月（0-6月/7-18月/19-36月）共 30 个人口网格；全量剔除 37-72 月超龄组及 REG-11 三线以下城市对照组。全部金额统一 CNY 人民币含税有效净零售额口径。",
     "防范围越界虚增基盘"],
    ["R-02", "自下而上 TAM 公式与生物月龄约束",
     "有效消费单元(万人) = 适龄宝宝数 × 户均折算系数（一线0.96/二线0.95）；TAM销量(万件) = 有效消费单元 × TAM渗透率 × 年均件数；TAM规模(万元) = ROUND(TAM销量 × TAM_ASP, 2)。严守生物适用边界：CAT-S1 仅计 0-6月、CAT-S2 仅计 7-36月（非适用月龄渗透率=0%）。",
     "防错配月龄高估睡袋规模"],
    ["R-03", "SAM 两级漏斗与直营地理约束",
     "SAM销量 = ROUND(TAM销量 × 中高端需求占比 × 四渠道总可达率, 4)；分渠道 SAM = ROUND(TAM销量 × 中高端占比 × 渠道可达率 × SAM_ASP, 2)，SAM规模(万元) = SUM(四渠道SAM)。仅 REG-01(上海 SH-S01) 与 REG-06(成渝 CD-S01) 计入直营可达率，余 8 城市群直营=0%。",
     "确保直营与线上渠道边界真实"],
    ["R-04", "2025 净销折算与份额差距分析",
     "2025 棉朵净销售额(万元) = ROUND(2025 GMV × (1 - 2025渠道退货率), 2)；2025 SAM份额 = ROUND(净销售额 ÷ 2025 SAM, 4)。同步测算棉朵距子品类 Top1 竞品及 Top3 梯队门槛的份额差（pp）与金额差（万元）。",
     "严禁以未扣退货 GMV 直接算市占率"],
    ["R-05", "竞争格局 CR3/CR5/HHI 判定标准",
     "CR3 = 前3大品牌SAM份额和；CR5 = 前5大品牌SAM份额和；HHI（0-10,000刻度）= Σ(主要品牌份额×100)² + N长尾 × ((长尾总份额/N长尾)×100)²。分级标准：HHI >= 1800 为「高度集中红海」（单年份额最大增幅 <= +1.0pp）；1000 <= HHI < 1800 为「中度集中均衡」（<= +1.8pp）；HHI < 1000 为「分散竞争蓝海」（<= +2.5pp）。",
     "量化竞争壁垒与单年份额上限"],
    ["R-06", "2026 可达 SOM 三重硬约束取最小",
     "对24个(子品类×渠道)单元：竞争上限(万元) = ROUND(2026渠道SAM × min(1, 2025渠道SAM份额 + 单年份额增量上限), 2)；2026可达SOM(万元) = MIN(商业期望目标, 竞争上限, 供应链产能上限, 渠道投放/坪效上限)。输出目标与可达SOM差距(万元)及核心瓶颈标签。",
     "杜绝拍脑袋目标当作可执行SOM"],
    ["R-07", "2025–2028E 多情景市场增长预测",
     "基于 2026E SAM，按附件03的基准/保守/乐观三情景 2027E/2028E 增速复合递推至 2028E；2027–2028 基准棉朵 SOM 按各品类份额温和递进（CAT-S1 受限于面料配额按 +0.4pp/年，其余品类按 0.6×单年最大增幅推进；保守按+0.1pp/年；乐观按满额单年增幅）。计算 2025-2028E 与 2026-2028E CAGR。",
     "兼顾战略规划与敏感性边界"],
    ["R-08", "舍入与表间勾稽校验规则",
     "金额统一保留 2 位小数（万元口径，ROUND_HALF_UP），折算亿元 = 万元 / 10000 保留 2 位小数展示；份额/占比保留 2 位小数百分比（pp 精确至 0.01pp）。交付工作簿所有汇总指标须通过 Excel 公式（SUM/SUMIFS/MIN/IF/POWER）与 180 行底表及 24 单元 SOM 明细 100% 勾稽。",
     "确保财务与战略审批可审计性"],
]
write_table(ws5_1, 3, ["规则编号", "规则名称", "权威公式与边界标准", "控制目的"],
            RULES_ROWS, widths=[10, 26, 68, 28])

ws5_2 = wb5.create_sheet("交付结构与验收门禁(AC-01~AC-08)")
write_title(ws5_2, f"交付工作簿《{DELIV_NAME}》7 Sheet 结构与验收标准", 4)
AC_ROWS = [
    ["AC-01", "执行摘要", "核心 KPI 卡片：2026 TAM/SAM/商业期望/可达 SOM、6子品类通览、2025-2028E 趋势（全部公式引用下游 Sheet）", "无硬编码错漏"],
    ["AC-02", "底表自下而上TAM_SAM", "180 行（10有效城市群×3有效月龄×6子品类）自下而上公式测算，含分渠道 SAM 与合计行", "30人口网格全覆盖，排除超龄与下沉对照组"],
    ["AC-03", "分品类与城市渠道汇总", "6子品类+2大类小计、4大目标渠道（含SH-S01/CD-S01）、10城市群（一线 vs 二线）SUMIFS 聚合表", "三维度加总严丝合缝等于总TAM/总SAM"],
    ["AC-04", "市场份额与差距分析", "24单元+6品类 2025 GMV 扣减退货率转净销、2025 SAM 份额、距 Top1 及 Top3 门槛差距（pp 与万元）", "净销口径无误"],
    ["AC-05", "竞争格局与可达份额判断", "6品类 Top5 品牌+棉朵+长尾明细、CR3/CR5/HHI 实算、三档市场集中度分级及单年份额增量上限", "HHI 与分级阈值一一对应"],
    ["AC-06", "SOM约束测算与目标差距", "24单元三重封顶对比、MIN 公式输出可达 SOM、核心瓶颈识别、目标-SOM 不可达缺口量化", "四大瓶颈分类清晰"],
    ["AC-07", "市场增长预测_2025_2028", "2025–2028E TAM/SAM/SOM 基准与保守/乐观敏感性测算及 3 年 CAGR 公式", "趋势与假设一致"],
    ["AC-08", "全链路一致性", "工作簿内全部公式无错误值，所有数字与规则 R-01~R-08 及 stats.json 100% 一致", "品牌仅棉朵BloomBaby"],
]
write_table(ws5_2, 3, ["验收ID", "Sheet 名称", "必含结构与公式要求", "门禁标准"],
            AC_ROWS, widths=[10, 24, 62, 28])
wb5.save(os.path.join(ATT, "附件05_测算口径与规则标准.xlsx"))


# ============ 8. 生成多 Sheet 含真实 Excel 公式的交付工作簿 ============
wb_d = openpyxl.Workbook()
ws_exec = wb_d.active
ws_exec.title = "执行摘要"

# === Sheet 2: 底表自下而上TAM_SAM ===
ws_det = wb_d.create_sheet("底表自下而上TAM_SAM")
write_title(ws_det, "2026 一二线城市母婴敏肌洗护与有机棉睡袋自下而上 TAM / SAM 测算底表（180 单元，万元 CNY）", 30)
put_note(ws_det, 2, "口径：按 R-01 已剔除 37-72 月超龄组及 REG-11 三线以下对照组；按 R-02/R-03 全部衍生列采用真实 Excel 公式计算。", 30)
det_headers = [
    "序号", "地域ID", "城市群名称", "城市线级", "月龄段", "品类大类", "子品类ID", "子品类名称",
    "适龄宝宝(万人)", "户均折算系数", "有效单元(万人)", "TAM渗透率", "年均件数", "TAM_ASP(元)",
    "TAM销量(万件)", "TAM规模(万元)", "中高端占比", "天猫可达率", "京东可达率", "私域可达率", "直营可达率",
    "四渠道总可达率", "SAM_ASP(元)", "SAM销量(万件)",
    "天猫SAM(万元)", "京东SAM(万元)", "私域SAM(万元)", "直营SAM(万元)", "SAM规模(万元)", "SAM占TAM比"
]
det_rows_xl = []
for idx, r in enumerate(DETAIL_ROWS):
    rr = 4 + idx
    det_rows_xl.append([
        r["idx"], r["reg_id"], r["reg_name"], r["tier"], r["age"], r["cat_group"], r["sub_id"], r["sub_name"],
        r["pop_raw"], r["hh_factor"], f"=ROUND(I{rr}*J{rr},4)",
        r["tam_pen"], r["freq"], r["tam_asp"],
        f"=ROUND(K{rr}*L{rr}*M{rr},4)", f"=ROUND(O{rr}*N{rr},2)",
        r["prem_share"], r["p_tm"], r["p_jd"], r["p_wx"], r["p_st"],
        f"=SUM(R{rr}:U{rr})", r["sam_asp"],
        f"=ROUND(O{rr}*Q{rr}*V{rr},4)",
        f"=ROUND(O{rr}*Q{rr}*R{rr}*W{rr},2)",
        f"=ROUND(O{rr}*Q{rr}*S{rr}*W{rr},2)",
        f"=ROUND(O{rr}*Q{rr}*T{rr}*W{rr},2)",
        f"=ROUND(O{rr}*Q{rr}*U{rr}*W{rr},2)",
        f"=SUM(Y{rr}:AB{rr})",
        f"=IF(P{rr}>0,AC{rr}/P{rr},0)",
    ])
det_rows_xl.append([
    "合计", "-", "10大一二线城市群", "一二线", "0-36月", "全品类", "ALL", "全部6大细分子品类合计",
    "-", "-", "-", "-", "-", "-",
    "=SUM(O4:O183)", "=SUM(P4:P183)", "-", "-", "-", "-", "-", "-", "-",
    "=SUM(X4:X183)", "=SUM(Y4:Y183)", "=SUM(Z4:Z183)", "=SUM(AA4:AA183)", "=SUM(AB4:AB183)",
    "=SUM(AC4:AC183)", "=IF(P184>0,AC184/P184,0)"
])
det_fmts = {
    9: "#,##0.00", 10: "0.00", 11: "#,##0.0000", 12: "0.0%", 13: "0.0", 14: "#,##0.00",
    15: "#,##0.00", 16: "#,##0.00", 17: "0.0%", 18: "0.0%", 19: "0.0%", 20: "0.0%", 21: "0.0%", 22: "0.0%",
    23: "#,##0.00", 24: "#,##0.00", 25: "#,##0.00", 26: "#,##0.00", 27: "#,##0.00", 28: "#,##0.00", 29: "#,##0.00", 30: "0.0%"
}
write_table(ws_det, 3, det_headers, det_rows_xl, fmts=det_fmts,
            widths=[6, 8, 22, 8, 9, 11, 9, 26, 13, 12, 13, 10, 9, 11, 13, 14, 10, 10, 10, 10, 10, 12, 11, 13, 14, 14, 14, 14, 14, 11],
            total_row_idx=181)

# === Sheet 3: 分品类与城市渠道汇总 ===
ws_agg = wb_d.create_sheet("分品类与城市渠道汇总")
write_title(ws_agg, "2026E 分品类、分目标渠道及分城市群（一线 vs 二线）市场规模汇总（全公式链接底表）", 10)
put_note(ws_agg, 3, "表A：6大细分子品类与2大品类 TAM / SAM 汇总（万元 CNY，SUMIFS 实时链接底表）", 10)
agg_a_rows = []
for idx, sub in enumerate(SUBCATS[:3]):
    rr = 5 + idx
    agg_a_rows.append([
        sub[0], sub[1], sub[2],
        f"=SUMIFS('底表自下而上TAM_SAM'!$O$4:$O$183,'底表自下而上TAM_SAM'!$G$4:$G$183,A{rr})",
        f"=SUMIFS('底表自下而上TAM_SAM'!$P$4:$P$183,'底表自下而上TAM_SAM'!$G$4:$G$183,A{rr})",
        f"=ROUND(E{rr}/10000,2)",
        f"=SUMIFS('底表自下而上TAM_SAM'!$X$4:$X$183,'底表自下而上TAM_SAM'!$G$4:$G$183,A{rr})",
        f"=SUMIFS('底表自下而上TAM_SAM'!$AC$4:$AC$183,'底表自下而上TAM_SAM'!$G$4:$G$183,A{rr})",
        f"=ROUND(H{rr}/10000,2)",
        f"=IF(E{rr}>0,H{rr}/E{rr},0)",
    ])
agg_a_rows.append([
    "SUB-W", "母婴敏肌洗护大类小计", "敏肌洗护",
    "=SUM(D5:D7)", "=SUM(E5:E7)", "=ROUND(E8/10000,2)",
    "=SUM(G5:G7)", "=SUM(H5:H7)", "=ROUND(H8/10000,2)", "=IF(E8>0,H8/E8,0)"
])
for idx, sub in enumerate(SUBCATS[3:]):
    rr = 9 + idx
    agg_a_rows.append([
        sub[0], sub[1], sub[2],
        f"=SUMIFS('底表自下而上TAM_SAM'!$O$4:$O$183,'底表自下而上TAM_SAM'!$G$4:$G$183,A{rr})",
        f"=SUMIFS('底表自下而上TAM_SAM'!$P$4:$P$183,'底表自下而上TAM_SAM'!$G$4:$G$183,A{rr})",
        f"=ROUND(E{rr}/10000,2)",
        f"=SUMIFS('底表自下而上TAM_SAM'!$X$4:$X$183,'底表自下而上TAM_SAM'!$G$4:$G$183,A{rr})",
        f"=SUMIFS('底表自下而上TAM_SAM'!$AC$4:$AC$183,'底表自下而上TAM_SAM'!$G$4:$G$183,A{rr})",
        f"=ROUND(H{rr}/10000,2)",
        f"=IF(E{rr}>0,H{rr}/E{rr},0)",
    ])
agg_a_rows.append([
    "SUB-S", "有机棉纺睡袋大类小计", "有机棉睡袋",
    "=SUM(D9:D11)", "=SUM(E9:E11)", "=ROUND(E12/10000,2)",
    "=SUM(G9:G11)", "=SUM(H9:H11)", "=ROUND(H12/10000,2)", "=IF(E12>0,H12/E12,0)"
])
agg_a_rows.append([
    "TOTAL", "全品类总计(6大细分子品类)", "全品类",
    "=D8+D12", "=E8+E12", "=ROUND(E13/10000,2)",
    "=G8+G12", "=H8+H12", "=ROUND(H13/10000,2)", "=IF(E13>0,H13/E13,0)"
])
write_table(ws_agg, 4,
            ["子品类ID", "子品类名称", "品类大类", "2026 TAM销量(万件)", "2026 TAM(万元)", "2026 TAM(亿元)",
             "2026 SAM销量(万件)", "2026 SAM(万元)", "2026 SAM(亿元)", "SAM/TAM转化率"],
            agg_a_rows,
            fmts={4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00", 10: "0.0%"},
            total_row_idx=9)
for rr_sub in (8, 12):
    for c in range(1, 11):
        ws_agg.cell(row=rr_sub, column=c).fill = SUB_FILL
        ws_agg.cell(row=rr_sub, column=c).font = BOLD_FONT

put_note(ws_agg, 15, "表B：四大目标执行渠道 2026E SAM 结构分布与 2025→2026 可达 SOM 概览（万元 CNY）", 10)
ch_col_map = {"天猫官方旗舰店": "Y", "京东自营/POP": "Z", "微信小程序私域": "AA", "直营旗舰店": "AB"}
agg_b_rows = []
for idx, ch in enumerate(CHANNELS):
    rr = 17 + idx
    colL = ch_col_map[ch]
    note_ch = "覆盖全部10城市群" if ch != "直营旗舰店" else "仅限SH-S01(上海)与CD-S01(成渝)"
    agg_b_rows.append([
        ch,
        f"=SUM('底表自下而上TAM_SAM'!${colL}$4:${colL}$183)",
        f"=IF($B$21>0,B{rr}/$B$21,0)",
        f"=SUMIFS('SOM约束测算与目标差距'!$F$5:$F$28,'SOM约束测算与目标差距'!$D$5:$D$28,A{rr})",
        f"=SUMIFS('SOM约束测算与目标差距'!$K$5:$K$28,'SOM约束测算与目标差距'!$D$5:$D$28,A{rr})",
        f"=SUMIFS('SOM约束测算与目标差距'!$N$5:$N$28,'SOM约束测算与目标差距'!$D$5:$D$28,A{rr})",
        f"=IF(B{rr}>0,ROUND(F{rr}/B{rr},4),0)",
        f"=E{rr}-F{rr}",
        note_ch
    ])
agg_b_rows.append([
    "合计", "=SUM(B17:B20)", "=SUM(C17:C20)", "=SUM(D17:D20)", "=SUM(E17:E20)",
    "=SUM(F17:F20)", "=IF(B21>0,ROUND(F21/B21,4),0)", "=E21-F21", "全四大渠道合计"
])
write_table(ws_agg, 16,
            ["渠道名称", "2026 SAM(万元)", "SAM渠道占比", "2025棉朵净销(万元)", "2026商业期望(万元)",
             "2026可达SOM(万元)", "2026可达SAM份额", "目标-SOM差距(万元)", "地理与渠道口径"],
            agg_b_rows,
            fmts={2: "#,##0.00", 3: "0.0%", 4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "0.00%", 8: "#,##0.00"},
            total_row_idx=5)

put_note(ws_agg, 23, "表C：10大一二线城市群与城市线级 TAM / SAM 结构汇总（按适龄人口及渠道辐射分布，万元 CNY）", 10)
agg_c_rows = []
for idx, reg in enumerate(REGIONS_RAW[:4]):
    rr = 25 + idx
    agg_c_rows.append([
        reg[0], reg[1], reg[2], reg[6],
        f"=SUMIFS('底表自下而上TAM_SAM'!$K$4:$K$183,'底表自下而上TAM_SAM'!$B$4:$B$183,A{rr})/6",
        f"=SUMIFS('底表自下而上TAM_SAM'!$P$4:$P$183,'底表自下而上TAM_SAM'!$B$4:$B$183,A{rr})",
        f"=SUMIFS('底表自下而上TAM_SAM'!$AC$4:$AC$183,'底表自下而上TAM_SAM'!$B$4:$B$183,A{rr})",
        f"=SUMIFS('底表自下而上TAM_SAM'!$AB$4:$AB$183,'底表自下而上TAM_SAM'!$B$4:$B$183,A{rr})",
        f"=IF($G$37>0,G{rr}/$G$37,0)",
        f"=IF(F{rr}>0,G{rr}/F{rr},0)",
    ])
agg_c_rows.append([
    "TIER-1", "一线城市小计(北上广深)", "一线", "SH-S01",
    "=SUM(E25:E28)", "=SUM(F25:F28)", "=SUM(G25:G28)", "=SUM(H25:H28)",
    "=IF($G$37>0,G29/$G$37,0)", "=IF(F29>0,G29/F29,0)"
])
for idx, reg in enumerate(REGIONS_RAW[4:]):
    rr = 30 + idx
    agg_c_rows.append([
        reg[0], reg[1], reg[2], reg[6],
        f"=SUMIFS('底表自下而上TAM_SAM'!$K$4:$K$183,'底表自下而上TAM_SAM'!$B$4:$B$183,A{rr})/6",
        f"=SUMIFS('底表自下而上TAM_SAM'!$P$4:$P$183,'底表自下而上TAM_SAM'!$B$4:$B$183,A{rr})",
        f"=SUMIFS('底表自下而上TAM_SAM'!$AC$4:$AC$183,'底表自下而上TAM_SAM'!$B$4:$B$183,A{rr})",
        f"=SUMIFS('底表自下而上TAM_SAM'!$AB$4:$AB$183,'底表自下而上TAM_SAM'!$B$4:$B$183,A{rr})",
        f"=IF($G$37>0,G{rr}/$G$37,0)",
        f"=IF(F{rr}>0,G{rr}/F{rr},0)",
    ])
agg_c_rows.append([
    "TIER-2", "二线城市群小计(6大区域)", "二线", "CD-S01",
    "=SUM(E30:E35)", "=SUM(F30:F35)", "=SUM(G30:G35)", "=SUM(H30:H35)",
    "=IF($G$37>0,G36/$G$37,0)", "=IF(F36>0,G36/F36,0)"
])
agg_c_rows.append([
    "TOTAL", "一二线总计(10城市群)", "全口径", "2店",
    "=E29+E36", "=F29+F36", "=G29+G36", "=H29+H36",
    "=I29+I36", "=IF(F37>0,G37/F37,0)"
])
write_table(ws_agg, 24,
            ["地域ID", "城市群名称", "线级", "直营门店", "有效消费单元(万人)",
             "2026 TAM(万元)", "2026 SAM(万元)", "其中直营SAM(万元)", "SAM区域占比", "SAM/TAM转化率"],
            agg_c_rows,
            fmts={5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "0.0%", 10: "0.0%"},
            widths=[9, 26, 9, 10, 17, 15, 15, 16, 12, 14],
            total_row_idx=13)
for rr_sub in (29, 36):
    for c in range(1, 11):
        ws_agg.cell(row=rr_sub, column=c).fill = SUB_FILL
        ws_agg.cell(row=rr_sub, column=c).font = BOLD_FONT

# === Sheet 4: 市场份额与差距分析 ===
ws_sh = wb_d.create_sheet("市场份额与差距分析")
write_title(ws_sh, "2025 基准棉朵BloomBaby 净销售额折算、SAM 份额及距竞品差距分析", 13)
put_note(ws_sh, 3, "表A：24 个（子品类×渠道）2025 退货率扣减与净销份额明细（R-04：净销售额 = GMV × (1 - 退货率)）", 13)
sh_a_rows = []
for idx, r in enumerate(HIST_2025_ROWS):
    rr = 5 + idx
    sh_a_rows.append([
        r["sub_id"], r["sub_name"], r["cat_group"], r["channel"],
        r["cotton_gmv_2025"], r["ret_rate_2025"],
        f"=ROUND(E{rr}*(1-F{rr}),2)",
        r["sam_2025"],
        f"=IF(H{rr}>0,ROUND(G{rr}/H{rr},4),0)",
        f"=ROUND(E{rr}-G{rr},2)"
    ])
sh_a_rows.append([
    "TOTAL", "全品类全渠道合计", "全品类", "全4渠道",
    "=SUM(E5:E28)", "=1-G29/E29", "=SUM(G5:G28)", "=SUM(H5:H28)", "=IF(H29>0,ROUND(G29/H29,4),0)", "=SUM(J5:J28)"
])
write_table(ws_sh, 4,
            ["子品类ID", "子品类名称", "品类大类", "渠道名称", "2025棉朵GMV(万元)",
             "2025退货率", "2025棉朵净销(万元)", "2025渠道SAM(万元)", "2025 SAM份额", "退货扣减额(万元)"],
            sh_a_rows,
            fmts={5: "#,##0.00", 6: "0.0%", 7: "#,##0.00", 8: "#,##0.00", 9: "0.00%", 10: "#,##0.00"},
            total_row_idx=25)

put_note(ws_sh, 31, "表B：6大细分子品类 2025 基准市场份额与头部竞品（Top1 / Top3门槛）差距分析（万元 CNY）", 13)
sh_b_rows = []
for idx, sub in enumerate(SUBCATS):
    rr = 33 + idx
    sid = sub[0]
    hs = HHI_SUMMARY[sid]
    tam25_v = HIST_2025_TAM_BY_SUB[sid]
    sh_b_rows.append([
        sid, sub[1], tam25_v,
        f"=SUMIFS($H$5:$H$28,$A$5:$A$28,A{rr})",
        f"=SUMIFS($E$5:$E$28,$A$5:$A$28,A{rr})",
        f"=SUMIFS($G$5:$G$28,$A$5:$A$28,A{rr})",
        f"=IF(D{rr}>0,ROUND(F{rr}/D{rr},4),0)",
        f"=IF(C{rr}>0,ROUND(F{rr}/C{rr},4),0)",
        hs["top1_share"],
        f"=I{rr}-G{rr}",
        f"=ROUND(D{rr}*J{rr},2)",
        hs["top3_share"],
        f"=MAX(0,L{rr}-G{rr})"
    ])
sh_b_rows.append([
    "TOTAL", "全品类合计", "=SUM(C33:C38)", "=SUM(D33:D38)", "=SUM(E33:E38)", "=SUM(F33:F38)",
    "=IF(D39>0,ROUND(F39/D39,4),0)", "=IF(C39>0,ROUND(F39/C39,4),0)", "-", "-", "=SUM(K33:K38)", "-", "-"
])
write_table(ws_sh, 32,
            ["子品类ID", "子品类名称", "2025 TAM(万元)", "2025 SAM(万元)", "2025棉朵GMV(万元)", "2025棉朵净销(万元)",
             "2025 SAM份额", "2025 TAM份额", "Top1份额", "距Top1差距(pp)", "距Top1缺口(万元)", "Top3门槛份额", "距Top3差距(pp)"],
            sh_b_rows,
            fmts={3: "#,##0.00", 4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "0.00%", 8: "0.00%",
                  9: "0.00%", 10: "0.00%", 11: "#,##0.00", 12: "0.00%", 13: "0.00%"},
            widths=[9, 28, 14, 14, 15, 15, 12, 12, 10, 13, 15, 13, 13],
            total_row_idx=7)

# === Sheet 5: 竞争格局与可达份额判断 ===
ws_comp = wb_d.create_sheet("竞争格局与可达份额判断")
write_title(ws_comp, "6大细分子品类竞争格局（CR3 / CR5 / HHI）与单年可达份额增幅判定（R-05）", 11)
put_note(ws_comp, 3, "表A：细分子品类品牌市占率与 HHI 分项贡献明细（R-05：HHI按主要品牌份额平方和 + 长尾 N 家均分）", 11)
comp_xl_rows = []
for idx, r in enumerate(COMP_LANDSCAPE_ROWS):
    rr = 5 + idx
    comp_xl_rows.append([
        r["sub_id"], r["sub_name"], r["rank"], r["brand"], r["role"], r["n_entities"],
        r["sam_share"],
        f"=ROUND(G{rr}*'市场份额与差距分析'!$D${33 + [s[0] for s in SUBCATS].index(r['sub_id'])},2)",
        "是" if r["rank"] <= 3 else "否",
        "是" if r["rank"] <= 5 else "否",
        f"=ROUND(F{rr}*((G{rr}/F{rr})*100)^2,2)"
    ])
write_table(ws_comp, 4,
            ["子品类ID", "子品类名称", "排名", "品牌主体", "品牌角色", "主体家数",
             "2025 SAM份额", "对应2025销售额(万元)", "Top3标志", "Top5标志", "HHI分项贡献"],
            comp_xl_rows,
            fmts={7: "0.00%", 8: "#,##0.00", 11: "#,##0.00"},
            widths=[9, 28, 6, 28, 20, 9, 13, 18, 9, 9, 13])

put_note(ws_comp, 42, "表B：6大细分子品类 CR3 / CR5 / HHI 汇总与 2026 单年份额增幅上限判定（全部公式聚合）", 11)
comp_b_rows = []
for idx, sub in enumerate(SUBCATS):
    rr = 44 + idx
    sid = sub[0]
    hs = HHI_SUMMARY[sid]
    comp_b_rows.append([
        sid, sub[1], hs["cotton_rank"],
        f"='市场份额与差距分析'!G{33+idx}",
        f"=SUMIFS($G$5:$G$40,$A$5:$A$40,A{rr},$I$5:$I$40,\"是\")",
        f"=SUMIFS($G$5:$G$40,$A$5:$A$40,A{rr},$J$5:$J$40,\"是\")",
        f"=SUMIFS($K$5:$K$40,$A$5:$A$40,A{rr})",
        f"=IF(G{rr}>=1800,\"高度集中红海\",IF(G{rr}>=1000,\"中度集中均衡\",\"分散竞争蓝海\"))",
        f"=IF(G{rr}>=1800,0.010,IF(G{rr}>=1000,0.018,0.025))",
        f"=D{rr}+I{rr}"
    ])
comp_b_rows.append([
    "AVG", "6大细分子品类算术均值", "-",
    "=AVERAGE(D44:D49)", "=AVERAGE(E44:E49)", "=AVERAGE(F44:F49)", "=AVERAGE(G44:G49)",
    "=IF(G50>=1800,\"高度集中\",IF(G50>=1000,\"中度集中均值\",\"分散均值\"))",
    "=AVERAGE(I44:I49)", "=AVERAGE(J44:J49)"
])
write_table(ws_comp, 43,
            ["子品类ID", "子品类名称", "棉朵当前排名", "2025棉朵SAM份额", "CR3集中度", "CR5集中度",
             "HHI指数", "竞争格局判定", "单年份额增幅上限(pp)", "2026品类名义最高份额"],
            comp_b_rows,
            fmts={4: "0.00%", 5: "0.00%", 6: "0.00%", 7: "#,##0.00", 9: "0.0%", 10: "0.00%"},
            widths=[9, 28, 12, 16, 11, 11, 11, 16, 18, 18],
            total_row_idx=7)

# === Sheet 6: SOM约束测算与目标差距 ===
ws_som = wb_d.create_sheet("SOM约束测算与目标差距")
write_title(ws_som, "2026 棉朵BloomBaby 可达 SOM 三重硬约束测算与目标可行性差距（24 单元，万元 CNY）", 19)
put_note(ws_som, 3, "表A：24 个（子品类×渠道）单元三重硬约束封顶测算明细（R-06：可达SOM = MIN(期望, 竞争上限, 供应链上限, 渠道上限)）", 19)
som_a_rows = []
for idx, r in enumerate(SOM_ROWS):
    rr = 5 + idx
    sid = r["sub_id"]
    sub_idx = [s[0] for s in SUBCATS].index(sid)
    comp_ref_rr = 44 + sub_idx
    sh_ref_rr = 5 + idx
    sam26_formula = (
        f"=IF(D{rr}=\"天猫官方旗舰店\",SUMIFS('底表自下而上TAM_SAM'!$Y$4:$Y$183,'底表自下而上TAM_SAM'!$G$4:$G$183,A{rr}),"
        f"IF(D{rr}=\"京东自营/POP\",SUMIFS('底表自下而上TAM_SAM'!$Z$4:$Z$183,'底表自下而上TAM_SAM'!$G$4:$G$183,A{rr}),"
        f"IF(D{rr}=\"微信小程序私域\",SUMIFS('底表自下而上TAM_SAM'!$AA$4:$AA$183,'底表自下而上TAM_SAM'!$G$4:$G$183,A{rr}),"
        f"SUMIFS('底表自下而上TAM_SAM'!$AB$4:$AB$183,'底表自下而上TAM_SAM'!$G$4:$G$183,A{rr}))))"
    )
    som_a_rows.append([
        sid, r["sub_name"], r["cat_group"], r["channel"],
        f"='市场份额与差距分析'!H{sh_ref_rr}",
        f"='市场份额与差距分析'!G{sh_ref_rr}",
        f"=IF(E{rr}>0,ROUND(F{rr}/E{rr},4),0)",
        sam26_formula,
        f"='竞争格局与可达份额判断'!I{comp_ref_rr}",
        f"=ROUND(H{rr}*MIN(1,G{rr}+I{rr}),2)",
        r["tgt_amt"], r["sup_cap_amt"], r["ch_cap_amt"],
        f"=MIN(J{rr},K{rr},L{rr},M{rr})",
        f"=IF(H{rr}>0,ROUND(N{rr}/H{rr},4),0)",
        f"=O{rr}-G{rr}",
        f"=ROUND(K{rr}-N{rr},2)",
        f"=IF(N{rr}=K{rr},\"未触顶(可达期望)\",IF(N{rr}=J{rr},\"竞争格局封顶\",IF(N{rr}=L{rr},\"供应链产能封顶\",\"渠道预算/坪效封顶\")))",
        r["note"]
    ])
som_a_rows.append([
    "TOTAL", "全品类全渠道合计", "全品类", "全4渠道",
    "=SUM(E5:E28)", "=SUM(F5:F28)", "=IF(E29>0,ROUND(F29/E29,4),0)",
    "=SUM(H5:H28)", "-", "=SUM(J5:J28)", "=SUM(K5:K28)", "=SUM(L5:L28)", "=SUM(M5:M28)",
    "=SUM(N5:N28)", "=IF(H29>0,ROUND(N29/H29,4),0)", "=O29-G29", "=SUM(Q5:Q28)", "24单元加总", "全面汇总"
])
write_table(ws_som, 4,
            ["子品类ID", "子品类名称", "品类大类", "渠道名称", "2025渠道SAM(万元)", "2025棉朵净销(万元)", "2025 SAM份额",
             "2026渠道SAM(万元)", "单年增幅上限", "竞争封顶上限(万元)", "2026商业期望(万元)", "供应链上限(万元)", "渠道/坪效上限(万元)",
             "2026可达SOM(万元)", "2026可达份额", "份额变动(pp)", "目标-SOM差距(万元)", "核心约束瓶颈", "约束原因"],
            som_a_rows,
            fmts={5: "#,##0.00", 6: "#,##0.00", 7: "0.00%", 8: "#,##0.00", 9: "0.0%", 10: "#,##0.00",
                  11: "#,##0.00", 12: "#,##0.00", 13: "#,##0.00", 14: "#,##0.00", 15: "0.00%", 16: "0.00%", 17: "#,##0.00"},
            widths=[8, 24, 10, 15, 14, 14, 11, 14, 11, 14, 14, 14, 15, 14, 11, 11, 14, 18, 34],
            total_row_idx=25)

put_note(ws_som, 31, "表B：分细分子品类与两大类 2026 期望 vs 可达 SOM 汇总及差距分解（万元 CNY）", 12)
som_b_rows = []
for idx, sub in enumerate(SUBCATS[:3]):
    rr = 33 + idx
    som_b_rows.append([
        sub[0], sub[1], sub[2],
        f"=SUMIFS($F$5:$F$28,$A$5:$A$28,A{rr})",
        f"=SUMIFS($H$5:$H$28,$A$5:$A$28,A{rr})",
        f"=SUMIFS($K$5:$K$28,$A$5:$A$28,A{rr})",
        f"=SUMIFS($N$5:$N$28,$A$5:$A$28,A{rr})",
        f"=IF(E{rr}>0,ROUND(G{rr}/E{rr},4),0)",
        f"=F{rr}-G{rr}",
        f"=IF(F{rr}>0,I{rr}/F{rr},0)"
    ])
som_b_rows.append([
    "SUB-W", "敏肌洗护大类小计", "敏肌洗护",
    "=SUM(D33:D35)", "=SUM(E33:E35)", "=SUM(F33:F35)", "=SUM(G33:G35)",
    "=IF(E36>0,ROUND(G36/E36,4),0)", "=F36-G36", "=IF(F36>0,I36/F36,0)"
])
for idx, sub in enumerate(SUBCATS[3:]):
    rr = 37 + idx
    som_b_rows.append([
        sub[0], sub[1], sub[2],
        f"=SUMIFS($F$5:$F$28,$A$5:$A$28,A{rr})",
        f"=SUMIFS($H$5:$H$28,$A$5:$A$28,A{rr})",
        f"=SUMIFS($K$5:$K$28,$A$5:$A$28,A{rr})",
        f"=SUMIFS($N$5:$N$28,$A$5:$A$28,A{rr})",
        f"=IF(E{rr}>0,ROUND(G{rr}/E{rr},4),0)",
        f"=F{rr}-G{rr}",
        f"=IF(F{rr}>0,I{rr}/F{rr},0)"
    ])
som_b_rows.append([
    "SUB-S", "有机棉睡袋大类小计", "有机棉睡袋",
    "=SUM(D37:D39)", "=SUM(E37:E39)", "=SUM(F37:F39)", "=SUM(G37:G39)",
    "=IF(E40>0,ROUND(G40/E40,4),0)", "=F40-G40", "=IF(F40>0,I40/F40,0)"
])
som_b_rows.append([
    "TOTAL", "全品类合计", "全品类",
    "=D36+D40", "=E36+E40", "=F36+F40", "=G36+G40",
    "=IF(E41>0,ROUND(G41/E41,4),0)", "=F41-G41", "=IF(F41>0,I41/F41,0)"
])
write_table(ws_som, 32,
            ["子品类ID", "子品类名称", "品类大类", "2025净销(万元)", "2026 SAM(万元)",
             "2026期望(万元)", "2026可达SOM(万元)", "2026可达SAM份额", "目标-SOM差距(万元)", "差距占期望比"],
            som_b_rows,
            fmts={4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "0.00%", 9: "#,##0.00", 10: "0.0%"},
            total_row_idx=9)
for rr_sub in (36, 40):
    for c in range(1, 11):
        ws_som.cell(row=rr_sub, column=c).fill = SUB_FILL
        ws_som.cell(row=rr_sub, column=c).font = BOLD_FONT

# === Sheet 7: 市场增长预测_2025_2028 ===
ws_fc = wb_d.create_sheet("市场增长预测_2025_2028")
write_title(ws_fc, "2025–2028E 中国大陆一二线母婴敏肌洗护与有机棉睡袋市场增长预测及三情景敏感性（万元 CNY）", 17)
put_note(ws_fc, 3, "表A：基准情景（Base）2025 实绩 → 2026E 测算 → 2027E/2028E 预测及 CAGR（全公式推演）", 17)
fc_a_rows = []
for idx, r in enumerate(FORECAST_ROWS):
    rr = 5 + idx
    ag_row = 5 + idx if idx < 3 else 6 + idx
    som_b_row = 33 + idx if idx < 3 else 34 + idx
    fc_a_rows.append([
        r["sub_id"], r["sub_name"],
        r["tam_2025"],
        f"='分品类与城市渠道汇总'!E{ag_row}",
        f"=ROUND(D{rr}*(1+{r['tb27']}),2)",
        f"=ROUND(E{rr}*(1+{r['tb28']}),2)",
        f"='市场份额与差距分析'!D{33+idx}",
        f"='分品类与城市渠道汇总'!H{ag_row}",
        r["b27"], r["b28"],
        f"=ROUND(H{rr}*(1+I{rr}),2)",
        f"=ROUND(K{rr}*(1+J{rr}),2)",
        f"=POWER(L{rr}/G{rr},1/3)-1",
        f"='SOM约束测算与目标差距'!G{som_b_row}",
        f"=ROUND(K{rr}*MIN(1,('SOM约束测算与目标差距'!H{som_b_row}+{round(r['step_pp'], 4)})),2)",
        f"=ROUND(L{rr}*MIN(1,('SOM约束测算与目标差距'!H{som_b_row}+{round(r['step_pp']*2, 4)})),2)",
        f"=POWER(P{rr}/'SOM约束测算与目标差距'!D{som_b_row},1/3)-1"
    ])
fc_a_rows.append([
    "TOTAL", "全品类合计",
    "=SUM(C5:C10)", "=SUM(D5:D10)", "=SUM(E5:E10)", "=SUM(F5:F10)",
    "=SUM(G5:G10)", "=SUM(H5:H10)", "=K11/H11-1", "=L11/K11-1",
    "=SUM(K5:K10)", "=SUM(L5:L10)", "=POWER(L11/G11,1/3)-1",
    "=SUM(N5:N10)", "=SUM(O5:O10)", "=SUM(P5:P10)", "=POWER(P11/'SOM约束测算与目标差距'!D41,1/3)-1"
])
write_table(ws_fc, 4,
            ["子品类ID", "子品类名称", "2025 TAM", "2026E TAM", "2027E TAM", "2028E TAM",
             "2025 SAM", "2026E SAM", "27E SAM增速", "28E SAM增速", "2027E SAM", "2028E SAM", "25-28 SAM CAGR",
             "2026E SOM", "2027E SOM", "2028E SOM", "25-28 SOM CAGR"],
            fc_a_rows,
            fmts={3: "#,##0.00", 4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00",
                  9: "0.0%", 10: "0.0%", 11: "#,##0.00", 12: "#,##0.00", 13: "0.0%",
                  14: "#,##0.00", 15: "#,##0.00", 16: "#,##0.00", 17: "0.0%"},
            widths=[9, 26, 13, 13, 13, 13, 13, 13, 11, 11, 13, 13, 14, 13, 13, 13, 14],
            total_row_idx=7)

put_note(ws_fc, 13, "表B：2028E 三情景（保守 / 基准 / 乐观）SAM 与棉朵 SOM 敏感性对比区间（万元 CNY）", 17)
fc_b_rows = []
for idx, r in enumerate(FORECAST_ROWS):
    rr = 15 + idx
    base_rr = 5 + idx
    som_b_row = 33 + idx if idx < 3 else 34 + idx
    fc_b_rows.append([
        r["sub_id"], r["sub_name"],
        f"=ROUND(ROUND(H{base_rr}*(1+{r['c27']}),2)*(1+{r['c28']}),2)",
        f"=L{base_rr}",
        f"=ROUND(ROUND(H{base_rr}*(1+{r['o27']}),2)*(1+{r['o28']}),2)",
        f"=ROUND(C{rr}*('SOM约束测算与目标差距'!H{som_b_row}+0.002),2)",
        f"=P{base_rr}",
        f"=ROUND(E{rr}*MIN(1,('SOM约束测算与目标差距'!H{som_b_row}+{round(r['max_d']*2, 4)})),2)",
        f"=H{rr}-F{rr}",
        r["driver_note"]
    ])
fc_b_rows.append([
    "TOTAL", "全品类合计",
    "=SUM(C15:C20)", "=SUM(D15:D20)", "=SUM(E15:E20)",
    "=SUM(F15:F20)", "=SUM(G15:G20)", "=SUM(H15:H20)", "=H21-F21", "三情景区间跨度汇总"
])
write_table(ws_fc, 14,
            ["子品类ID", "子品类名称", "2028E 保守SAM", "2028E 基准SAM", "2028E 乐观SAM",
             "2028E 保守SOM", "2028E 基准SOM", "2028E 乐观SOM", "2028E SOM情景振幅", "增长驱动核心假设"],
            fc_b_rows,
            fmts={3: "#,##0.00", 4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00"},
            widths=[9, 26, 15, 15, 15, 15, 15, 15, 16, 44],
            total_row_idx=7)

# === 回到 Sheet 1: 执行摘要 ===
write_title(ws_exec, f"棉朵BloomBaby 2026 中国大陆一二线城市母婴敏肌洗护与有机棉睡袋市场规模与 TAM/SAM/SOM 执行摘要（基准 {ASOF}）", 11)
put_note(ws_exec, 2, "口径：纯 CNY 人民币含税净零售额；覆盖天猫官方旗舰店 / 京东自营及POP / 微信小程序私域 / 直营旗舰店(SH-S01, CD-S01)。本页全部指标均为跨表动态公式。", 11)

exec_rows = [
    ["1. 有效人口基盘（0-36月一二线）", "='分品类与城市渠道汇总'!E37", "万人（有效消费单元）", "已按R-01剔除37-72月及REG-11下沉对照组，一线0.96/二线0.95折算"],
    ["2. 2026E 总 TAM 市场规模", "='分品类与城市渠道汇总'!E13", "万元（约亿元见右侧）", "='分品类与城市渠道汇总'!F13&\"亿元（180单元自下而上汇总）\""],
    ["   ├─ 敏肌洗护大类 2026E TAM", "='分品类与城市渠道汇总'!E8", "万元", "='分品类与城市渠道汇总'!F8&\"亿元（占总TAM \"&TEXT('分品类与城市渠道汇总'!E8/'分品类与城市渠道汇总'!E13,\"0.0%\")&\"）\""],
    ["   └─ 有机棉纺睡袋大类 2026E TAM", "='分品类与城市渠道汇总'!E12", "万元", "='分品类与城市渠道汇总'!F12&\"亿元（含CAT-S1仅0-6月/CAT-S2仅7-36月约束）\""],
    ["3. 2026E 总 SAM 可服务市场", "='分品类与城市渠道汇总'!H13", "万元", "='分品类与城市渠道汇总'!I13&\"亿元（SAM/TAM转化率 \"&TEXT('分品类与城市渠道汇总'!J13,\"0.0%\")&\"）\""],
    ["   ├─ 一线城市(北上广深) 2026E SAM", "='分品类与城市渠道汇总'!G29", "万元", "=TEXT('分品类与城市渠道汇总'!I29,\"0.0%\")&\" 占总SAM（含SH-S01直营）\""],
    ["   └─ 二线城市群(6大区域) 2026E SAM", "='分品类与城市渠道汇总'!G36", "万元", "=TEXT('分品类与城市渠道汇总'!I36,\"0.0%\")&\" 占总SAM（含CD-S01直营）\""],
    ["4. 棉朵 2025 基准净销售额", "='市场份额与差距分析'!G29", "万元", "=\"原始GMV \"&TEXT('市场份额与差距分析'!E29,\"#,##0.00\")&\"万元，扣退货率\"&TEXT('市场份额与差距分析'!F29,\"0.0%\")"],
    ["5. 棉朵 2025 基准 SAM 份额", "='市场份额与差距分析'!G39", "SAM 市占率", "=\"对应2025总SAM \"&TEXT('市场份额与差距分析'!D39,\"#,##0.00\")&\"万元\""],
    ["6. 2026E 管理层商业期望目标", "='SOM约束测算与目标差距'!K29", "万元", "未受竞争/供应链/渠道坪效三重硬约束前的渠道目标加总"],
    ["7. 2026E 客观可达 SOM 总规模", "='SOM约束测算与目标差距'!N29", "万元", "=\"可达SAM份额 \"&TEXT('SOM约束测算与目标差距'!O29,\"0.00%\")&\"（较2025提升+\"&TEXT('SOM约束测算与目标差距'!P29*100,\"0.00\")&\"pp）\""],
    ["8. 目标与可达 SOM 差距(缺口)", "='SOM约束测算与目标差距'!Q29", "万元", "=\"占商业期望目标 \"&TEXT('SOM约束测算与目标差距'!J41,\"0.0%\")&\"，须重点破局CAT-S1产能与W1红海\""],
    ["9. 2028E 基准预测 SAM（3年终点）", "='市场增长预测_2025_2028'!L11", "万元", "=\"2025-2028E SAM 复合增速 CAGR \"&TEXT('市场增长预测_2025_2028'!M11,\"0.0%\")"],
    ["10. 2028E 基准预测棉朵 SOM", "='市场增长预测_2025_2028'!P11", "万元", "=\"2025-2028E SOM CAGR \"&TEXT('市场增长预测_2025_2028'!Q11,\"0.0%\")&\"；保守-乐观区间 \"&TEXT('市场增长预测_2025_2028'!F21,\"#,##0\")&\"~\"&TEXT('市场增长预测_2025_2028'!H21,\"#,##0\")&\"万元\""],
]
write_table(ws_exec, 4, ["核心战略指标", "指标数值", "单位/口径", "动态解释与勾稽来源"],
            exec_rows, fmts={2: "#,##0.00"}, widths=[34, 18, 22, 62])
ws_exec.cell(row=13, column=2).number_format = "0.00%"

put_note(ws_exec, 20, "表B：6大细分子品类 2026E TAM / SAM / 竞争格局 / 可达 SOM 与核心制约因素一览（全公式链接）", 11)
ex_b_rows = []
for idx, sub in enumerate(SUBCATS):
    ag_row = 5 + idx if idx < 3 else 6 + idx
    som_b_row = 33 + idx if idx < 3 else 34 + idx
    comp_row = 44 + idx
    fc_row = 5 + idx
    ex_b_rows.append([
        sub[0], sub[1],
        f"='分品类与城市渠道汇总'!E{ag_row}",
        f"='分品类与城市渠道汇总'!H{ag_row}",
        f"='竞争格局与可达份额判断'!G{comp_row}",
        f"='竞争格局与可达份额判断'!H{comp_row}",
        f"='SOM约束测算与目标差距'!F{som_b_row}",
        f"='SOM约束测算与目标差距'!G{som_b_row}",
        f"='SOM约束测算与目标差距'!H{som_b_row}",
        f"='SOM约束测算与目标差距'!I{som_b_row}",
        f"='市场增长预测_2025_2028'!M{fc_row}"
    ])
ex_b_rows.append([
    "TOTAL", "全品类合计",
    "='分品类与城市渠道汇总'!E13", "='分品类与城市渠道汇总'!H13",
    "-", "-",
    "='SOM约束测算与目标差距'!F41", "='SOM约束测算与目标差距'!G41",
    "='SOM约束测算与目标差距'!H41", "='SOM约束测算与目标差距'!I41",
    "='市场增长预测_2025_2028'!M11"
])
write_table(ws_exec, 21,
            ["子品类ID", "子品类名称", "2026 TAM(万元)", "2026 SAM(万元)", "HHI指数", "竞争格局",
             "2026期望(万元)", "2026可达SOM(万元)", "可达SAM份额", "目标-SOM差距(万元)", "25-28 SAM CAGR"],
            ex_b_rows,
            fmts={3: "#,##0.00", 4: "#,##0.00", 5: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "0.00%", 10: "#,##0.00", 11: "0.0%"},
            widths=[9, 26, 14, 14, 10, 14, 14, 15, 12, 16, 14],
            total_row_idx=7)

wb_d.save(os.path.join(DEL, DELIV_NAME))


# ============ 9. 回读检验 + 模拟 Excel 公式精准勾稽校验 + 写入 stats.json ============
for p in [os.path.join(ATT, fn) for fn in os.listdir(ATT) if fn.endswith(".xlsx")] + [os.path.join(DEL, DELIV_NAME)]:
    sz = os.path.getsize(p)
    assert sz >= 3000, f"File too small: {p} ({sz}B)"

pop_raw_valid_0_36 = sum_d([reg[7] + reg[8] + reg[9] for reg in REGIONS_RAW])
eff_units_total = sum_d([
    float(d_round(dec(reg[7] + reg[8] + reg[9]) * dec(reg[4]), 4))
    for reg in REGIONS_RAW
])
pop_excluded_overage = sum_d([x[6] for x in EXCLUDED_DEMO_ROWS if x[2] != "三线及以下"])
pop_excluded_t3plus = sum_d([x[6] for x in EXCLUDED_DEMO_ROWS if x[2] == "三线及以下"])

tam_2026_total = sum_d([r["tam_amt"] for r in DETAIL_ROWS])
tam_2026_qty = sum_d([r["tam_qty"] for r in DETAIL_ROWS])
sam_2026_total = sum_d([r["sam_amt"] for r in DETAIL_ROWS])
sam_2026_qty = sum_d([r["sam_qty"] for r in DETAIL_ROWS])

tam_2026_wash = sum_d([r["tam_amt"] for r in DETAIL_ROWS if r["cat_group"] == "敏肌洗护"])
sam_2026_wash = sum_d([r["sam_amt"] for r in DETAIL_ROWS if r["cat_group"] == "敏肌洗护"])
tam_2026_sleep = sum_d([r["tam_amt"] for r in DETAIL_ROWS if r["cat_group"] == "有机棉睡袋"])
sam_2026_sleep = sum_d([r["sam_amt"] for r in DETAIL_ROWS if r["cat_group"] == "有机棉睡袋"])

tam_2026_t1 = sum_d([r["tam_amt"] for r in DETAIL_ROWS if r["tier"] == "一线"])
sam_2026_t1 = sum_d([r["sam_amt"] for r in DETAIL_ROWS if r["tier"] == "一线"])
tam_2026_t2 = sum_d([r["tam_amt"] for r in DETAIL_ROWS if r["tier"] == "二线"])
sam_2026_t2 = sum_d([r["sam_amt"] for r in DETAIL_ROWS if r["tier"] == "二线"])

assert abs(tam_2026_wash + tam_2026_sleep - tam_2026_total) < 0.02
assert abs(sam_2026_wash + sam_2026_sleep - sam_2026_total) < 0.02
assert abs(tam_2026_t1 + tam_2026_t2 - tam_2026_total) < 0.02
assert abs(sam_2026_t1 + sam_2026_t2 - sam_2026_total) < 0.02

sub_stats = {}
for sub in SUBCATS:
    sid = sub[0]
    rs = [r for r in DETAIL_ROWS if r["sub_id"] == sid]
    soms = [r for r in SOM_ROWS if r["sub_id"] == sid]
    fc = [r for r in FORECAST_ROWS if r["sub_id"] == sid][0]
    hs = HHI_SUMMARY[sid]
    t26 = sum_d([r["tam_amt"] for r in rs])
    s26 = sum_d([r["sam_amt"] for r in rs])
    tgt26 = sum_d([r["tgt_amt"] for r in soms])
    som26 = sum_d([r["som_2026"] for r in soms])
    gmv25 = sum_d([r["cotton_gmv_2025"] for r in HIST_2025_ROWS if r["sub_id"] == sid])
    net25 = hs["cotton_net_2025"]
    s25 = hs["sam_2025"]
    sub_stats[sid] = {
        "sub_name": sub[1],
        "cat_group": sub[2],
        "tam_2025": HIST_2025_TAM_BY_SUB[sid],
        "tam_2026": t26,
        "tam_2026_yi": f_round(t26 / 10000.0, 2),
        "tam_qty_2026": sum_d([r["tam_qty"] for r in rs]),
        "sam_2025": s25,
        "sam_2026": s26,
        "sam_2026_yi": f_round(s26 / 10000.0, 2),
        "sam_qty_2026": sum_d([r["sam_qty"] for r in rs]),
        "sam_tam_pct": f_round(s26 / t26 * 100, 1),
        "cotton_gmv_2025": gmv25,
        "cotton_net_2025": net25,
        "cotton_share_2025_pct": f_round(net25 / s25 * 100, 2),
        "cotton_rank_2025": hs["cotton_rank"],
        "cr3_pct": f_round(hs["cr3"] * 100, 2),
        "cr5_pct": f_round(hs["cr5"] * 100, 2),
        "hhi": hs["hhi"],
        "market_type": hs["market_type"],
        "max_delta_pp": f_round(hs["max_delta_pp"] * 100, 1),
        "top1_brand": hs["top1_brand"],
        "top1_share_pct": f_round(hs["top1_share"] * 100, 2),
        "gap_to_top1_pp": f_round(hs["gap_to_top1_pp"] * 100, 2),
        "gap_to_top1_amt": hs["gap_to_top1_amt"],
        "target_2026": tgt26,
        "som_2026": som26,
        "som_share_2026_pct": f_round(som26 / s26 * 100, 2),
        "delta_pp_26_vs_25": f_round((som26 / s26 - net25 / s25) * 100, 2),
        "target_som_gap": f_round(tgt26 - som26, 2),
        "sam_2028_base": fc["sam_2028_b"],
        "sam_2028_cons": fc["sam_2028_c"],
        "sam_2028_opt": fc["sam_2028_o"],
        "som_2028_base": fc["som_2028_b"],
        "som_2028_cons": fc["som_2028_c"],
        "som_2028_opt": fc["som_2028_o"],
        "sam_cagr_25_28_pct": f_round(fc["cagr_sam_25_28"] * 100, 1),
        "som_cagr_25_28_pct": f_round(fc["cagr_som_25_28"] * 100, 1),
    }

ch_stats = {}
for ch in CHANNELS:
    sam26_c = sum_d([SAM_2026_BY_SUB_CH[(s[0], ch)] for s in SUBCATS])
    h_c = [r for r in HIST_2025_ROWS if r["channel"] == ch]
    s_c = [r for r in SOM_ROWS if r["channel"] == ch]
    gmv25_c = sum_d([r["cotton_gmv_2025"] for r in h_c])
    net25_c = sum_d([r["cotton_net_2025"] for r in h_c])
    sam25_c = sum_d([r["sam_2025"] for r in h_c])
    tgt26_c = sum_d([r["tgt_amt"] for r in s_c])
    som26_c = sum_d([r["som_2026"] for r in s_c])
    ch_stats[ch] = {
        "sam_2025": sam25_c,
        "sam_2026": sam26_c,
        "sam_share_of_total_pct": f_round(sam26_c / sam_2026_total * 100, 1),
        "cotton_gmv_2025": gmv25_c,
        "cotton_net_2025": net25_c,
        "share_2025_pct": f_round(net25_c / sam25_c * 100, 2),
        "target_2026": tgt26_c,
        "som_2026": som26_c,
        "som_share_2026_pct": f_round(som26_c / sam26_c * 100, 2),
        "target_som_gap": f_round(tgt26_c - som26_c, 2),
    }

reg_stats = {}
for reg in REGIONS_RAW:
    rid = reg[0]
    rs = [r for r in DETAIL_ROWS if r["reg_id"] == rid]
    t26_r = sum_d([r["tam_amt"] for r in rs])
    s26_r = sum_d([r["sam_amt"] for r in rs])
    st26_r = sum_d([r["sam_st"] for r in rs])
    reg_stats[rid] = {
        "reg_name": reg[1], "tier": reg[2], "store": reg[6],
        "eff_units": float(d_round(dec(reg[7] + reg[8] + reg[9]) * dec(reg[4]), 2)),
        "tam_2026": t26_r, "sam_2026": s26_r, "store_sam_2026": st26_r,
        "sam_pct_of_total": f_round(s26_r / sam_2026_total * 100, 1),
    }

tot_gmv_25 = sum_d([r["cotton_gmv_2025"] for r in HIST_2025_ROWS])
tot_net_25 = sum_d([r["cotton_net_2025"] for r in HIST_2025_ROWS])
tot_sam_25 = sum_d([r["sam_2025"] for r in HIST_2025_ROWS])
tot_tam_25 = sum_d([HIST_2025_TAM_BY_SUB[s[0]] for s in SUBCATS])
tot_tgt_26 = sum_d([r["tgt_amt"] for r in SOM_ROWS])
tot_som_26 = sum_d([r["som_2026"] for r in SOM_ROWS])
tot_gap_26 = f_round(tot_tgt_26 - tot_som_26, 2)

tot_sam_27_b = sum_d([r["sam_2027_b"] for r in FORECAST_ROWS])
tot_sam_28_b = sum_d([r["sam_2028_b"] for r in FORECAST_ROWS])
tot_sam_28_c = sum_d([r["sam_2028_c"] for r in FORECAST_ROWS])
tot_sam_28_o = sum_d([r["sam_2028_o"] for r in FORECAST_ROWS])
tot_som_27_b = sum_d([r["som_2027_b"] for r in FORECAST_ROWS])
tot_som_28_b = sum_d([r["som_2028_b"] for r in FORECAST_ROWS])
tot_som_28_c = sum_d([r["som_2028_c"] for r in FORECAST_ROWS])
tot_som_28_o = sum_d([r["som_2028_o"] for r in FORECAST_ROWS])

bottleneck_counts = defaultdict(int)
bottleneck_gaps = defaultdict(float)
for r in SOM_ROWS:
    bottleneck_counts[r["bottleneck"]] += 1
    bottleneck_gaps[r["bottleneck"]] = sum_d([bottleneck_gaps[r["bottleneck"]], r["tgt_gap"]])

# 验证四大瓶颈分类均 > 0 且合计 = 24
assert len(bottleneck_counts) == 4
assert sum(bottleneck_counts.values()) == 24

# 验证各子品类 2026 可达 SOM 汇总份额变动未突破该品类 HHI 单年上限
for sid, st in sub_stats.items():
    assert st["delta_pp_26_vs_25"] <= st["max_delta_pp"] + 0.02, f"{sid} exceeded delta ceiling!"

stats = {
    "tid": TID,
    "asof": ASOF,
    "currency": "CNY",
    "unit": "万元",
    "demographics": {
        "valid_regions": len(REGIONS_RAW),
        "valid_age_brackets": len(AGE_BRACKETS),
        "valid_cells_180": len(DETAIL_ROWS),
        "excluded_rows": len(EXCLUDED_DEMO_ROWS),
        "pop_raw_valid_wan": pop_raw_valid_0_36,
        "eff_units_wan": eff_units_total,
        "excluded_overage_wan": pop_excluded_overage,
        "excluded_tier3plus_wan": pop_excluded_t3plus,
    },
    "totals_2026": {
        "tam_2026": tam_2026_total,
        "tam_2026_yi": f_round(tam_2026_total / 10000.0, 2),
        "tam_qty_2026": tam_2026_qty,
        "sam_2026": sam_2026_total,
        "sam_2026_yi": f_round(sam_2026_total / 10000.0, 2),
        "sam_qty_2026": sam_2026_qty,
        "sam_tam_pct": f_round(sam_2026_total / tam_2026_total * 100, 1),
        "tam_wash": tam_2026_wash,
        "sam_wash": sam_2026_wash,
        "tam_sleep": tam_2026_sleep,
        "sam_sleep": sam_2026_sleep,
        "tam_t1": tam_2026_t1,
        "sam_t1": sam_2026_t1,
        "t1_sam_pct": f_round(sam_2026_t1 / sam_2026_total * 100, 1),
        "tam_t2": tam_2026_t2,
        "sam_t2": sam_2026_t2,
        "t2_sam_pct": f_round(sam_2026_t2 / sam_2026_total * 100, 1),
    },
    "share_and_som": {
        "tam_2025": tot_tam_25,
        "sam_2025": tot_sam_25,
        "cotton_gmv_2025": tot_gmv_25,
        "cotton_ret_rate_2025_pct": f_round((1 - tot_net_25 / tot_gmv_25) * 100, 2),
        "cotton_net_2025": tot_net_25,
        "cotton_share_2025_sam_pct": f_round(tot_net_25 / tot_sam_25 * 100, 2),
        "cotton_share_2025_tam_pct": f_round(tot_net_25 / tot_tam_25 * 100, 2),
        "target_2026": tot_tgt_26,
        "som_2026": tot_som_26,
        "som_2026_yi": f_round(tot_som_26 / 10000.0, 2),
        "som_share_2026_sam_pct": f_round(tot_som_26 / sam_2026_total * 100, 2),
        "som_share_2026_tam_pct": f_round(tot_som_26 / tam_2026_total * 100, 2),
        "delta_pp_26_vs_25": f_round((tot_som_26 / sam_2026_total - tot_net_25 / tot_sam_25) * 100, 2),
        "target_som_gap": tot_gap_26,
        "gap_pct_of_target": f_round(tot_gap_26 / tot_tgt_26 * 100, 1),
        "bottleneck_counts": dict(bottleneck_counts),
        "bottleneck_gaps": dict(bottleneck_gaps),
    },
    "forecast_2025_2028": {
        "sam_2027_base": tot_sam_27_b,
        "sam_2028_base": tot_sam_28_b,
        "sam_2028_base_yi": f_round(tot_sam_28_b / 10000.0, 2),
        "sam_2028_cons": tot_sam_28_c,
        "sam_2028_opt": tot_sam_28_o,
        "sam_cagr_25_28_pct": f_round(((tot_sam_28_b / tot_sam_25) ** (1 / 3) - 1) * 100, 1),
        "sam_cagr_26_28_pct": f_round(((tot_sam_28_b / sam_2026_total) ** 0.5 - 1) * 100, 1),
        "som_2027_base": tot_som_27_b,
        "som_2028_base": tot_som_28_b,
        "som_2028_base_yi": f_round(tot_som_28_b / 10000.0, 2),
        "som_2028_cons": tot_som_28_c,
        "som_2028_opt": tot_som_28_o,
        "som_cagr_25_28_pct": f_round(((tot_som_28_b / tot_net_25) ** (1 / 3) - 1) * 100, 1),
    },
    "subcategories": sub_stats,
    "channels": ch_stats,
    "regions": reg_stats,
    "som_24_cells": SOM_ROWS,
}

with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2)

print("Generated all 5 attachments + 7-sheet deliverable + stats.json successfully!")
print(f"2026 TAM={tam_2026_total:,.2f}万元({stats['totals_2026']['tam_2026_yi']}亿) | "
      f"SAM={sam_2026_total:,.2f}万元({stats['totals_2026']['sam_2026_yi']}亿) | "
      f"2025净销={tot_net_25:,.2f}万元({stats['share_and_som']['cotton_share_2025_sam_pct']}%) | "
      f"2026期望={tot_tgt_26:,.2f}万元 vs 可达SOM={tot_som_26:,.2f}万元({stats['share_and_som']['som_share_2026_sam_pct']}%) | "
      f"不可达缺口={tot_gap_26:,.2f}万元")
print("Bottlenecks:", dict(bottleneck_counts), dict(bottleneck_gaps))
