#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037470617669417 商家分层经营工作流 > 计算商家经营指标（P1，meta_hit=true）
品牌与场景：棉朵BloomBaby严选开放平台 / 棉朵BloomBaby商家运营中心
时间锚点：2025-12-01（核算周期：2025-11-01 ~ 2025-11-30 全月度，货币 CNY）
范围：26 家跨越 S/A/B/C 四层级与 6 大母婴类目（纸尿裤湿巾/奶粉辅食/喂养洗护/玩具早教/家居床品/出行装备）的平台合作商家。
核心能力落实：
  1. 商家经营指标计算：从原始原子计数底表复算总退款额、复算净GMV、自报净GMV偏差。
  2. 比率类指标复算：精确复算 8 项核心比率（CTR、CVR、AOV、UPT、退款率、48h准时发货率、复购率、推广ROI）及零分母/缺失安全输出 N/A。
  3. 分层与基准组汇总（加权 vs 算术平均陷阱）：S/A/B/C 与全池双口径（口径A全量原始 vs 口径B有效基准）加权汇总，量化算术均值偏差(pp/CNY/倍率)。
  4. 指标校验与异常标记：CHK-01~06 全覆盖判定与双口径剔除处置。
  5. 类目基准对照：6 大母婴类目 5 维核心指标（净GMV/CVR/退款率/复购率/推广ROI）偏离度与标杆/滞后预警分级。
产出：attachments/ 5份xlsx + deliverables/商家经营指标计算报告.xlsx + tmp/stats.json
"""
import json
import os
import sys
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: F401

BASE = os.path.join(ROOT, "answers", "7709037470617669417")
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF = "2025-12-01"
PERIOD = "2025-11-01 ~ 2025-11-30"
MONTH_STR = "2025-11"

# ============ 样式常量 ============
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
NOTE_FONT = Font(size=9, color="595959", italic=True)
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
WARN_FILL = PatternFill("solid", fgColor="FCE4D6")
OK_FILL = PatternFill("solid", fgColor="E2EFDA")
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP = Alignment(wrap_text=True, vertical="top")


def put_table(ws, start_row, headers, data, fmts=None, widths=None, row_fills=None):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=start_row, column=j, value=h)
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.border = THIN
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for i, row in enumerate(data):
        rno = start_row + 1 + i
        fill = row_fills.get(i) if row_fills else None
        for j, v in enumerate(row, 1):
            c = ws.cell(row=rno, column=j, value=v)
            c.border = THIN
            c.alignment = WRAP
            if fill:
                c.fill = fill
            if fmts and j in fmts and isinstance(v, (int, float)):
                c.number_format = fmts[j]
    if widths:
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(data)


def put_note(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = WRAP
    return row + 1


def put_title(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = TITLE_FONT
    return row + 1


def r2(val):
    return float(Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def rsum2(xs):
    return float(sum((Decimal(str(x)) for x in xs), Decimal("0")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def calc_pct(num, den):
    if num is None or den is None or den == 0:
        return None
    return float((Decimal(str(num)) * Decimal("100") / Decimal(str(den))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def calc_ratio(num, den):
    if num is None or den is None or den == 0:
        return None
    return float((Decimal(str(num)) / Decimal(str(den))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def mean2(xs):
    vals = [Decimal(str(x)) for x in xs if x is not None]
    if not vals:
        return None
    return float((sum(vals) / Decimal(len(vals))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


# ============ 1. 类目基准与层级参考线（附件04） ============
# (类目, 基准净GMV_CNY, 基准CTR_%, 基准CVR_%, 基准AOV_CNY, 基准UPT, 基准退款率_%, 基准48h准时发货率_%, 基准复购率_%, 基准推广ROI)
CAT_BENCH = {
    "纸尿裤湿巾": dict(net_gmv=450000.00, ctr=5.20, cvr=9.50, aov=138.00, upt=2.40, refund_rate=7.50, ship_48h=95.00, repeat_rate=38.00, roi=5.20),
    "奶粉辅食":   dict(net_gmv=520000.00, ctr=4.80, cvr=8.80, aov=310.00, upt=2.10, refund_rate=6.50, ship_48h=96.00, repeat_rate=42.00, roi=5.60),
    "喂养洗护":   dict(net_gmv=360000.00, ctr=5.50, cvr=8.20, aov=145.00, upt=2.20, refund_rate=8.50, ship_48h=94.00, repeat_rate=30.00, roi=4.80),
    "玩具早教":   dict(net_gmv=240000.00, ctr=6.00, cvr=7.50, aov=158.00, upt=1.85, refund_rate=9.00, ship_48h=93.00, repeat_rate=22.00, roi=4.50),
    "家居床品":   dict(net_gmv=320000.00, ctr=4.60, cvr=7.20, aov=265.00, upt=1.65, refund_rate=10.00, ship_48h=92.00, repeat_rate=20.00, roi=4.20),
    "出行装备":   dict(net_gmv=480000.00, ctr=4.20, cvr=6.50, aov=680.00, upt=1.25, refund_rate=11.00, ship_48h=91.00, repeat_rate=15.00, roi=4.00),
}
CAT_ORDER = ["纸尿裤湿巾", "奶粉辅食", "喂养洗护", "玩具早教", "家居床品", "出行装备"]

TIER_REF = [
    ("S", "头部核心战略商", "≥ 1,000,000.00", "≤ 8.00%", "≥ 96.00%", "≥ 35.00%"),
    ("A", "腰部高潜成长商", "350,000.00 ~ 999,999.99", "≤ 10.00%", "≥ 93.00%", "≥ 28.00%"),
    ("B", "中部稳定经营商", "100,000.00 ~ 349,999.99", "≤ 13.00%", "≥ 90.00%", "≥ 20.00%"),
    ("C", "长尾孵化冷启商", "< 100,000.00", "≤ 16.00%", "≥ 85.00%", "≥ 12.00%"),
]
TIER_ORDER = ["S", "A", "B", "C"]

# ============ 2. 26家平台合作商家原始数据（附件01/02/03） ============
# 每行字段：
# mid, name, tier, cat, mode, onboard_date, sku_cnt, is_new, status_note,
# pv, uv, ord_cnt, ord_qty, pay_cnt, pay_gmv, self_net_gmv, ad_spend,
# refund_only, refund_ret, ship_due, ship_48h, rep_buyers, rep_orders, active_buyers, etl_note
MERCHANTS_RAW = [
    # ---- S 层 (4家) ----
    ("M-001", "棉朵严选舒柔纸尿裤旗舰店", "S", "纸尿裤湿巾", "品牌直营", "2023-06-15", 48, "否", "正常经营",
     2650000, 174900, 21200, 57240, 19800, 2970000.00, 2815560.00, 420000.00,
     52440.00, 102000.00, 19600, 19208, 7250, 8920, 16200, "完整"),
    ("M-002", "贝启营养跨境直供旗舰店", "S", "奶粉辅食", "品牌授权", "2023-08-20", 36, "否", "正常经营",
     1980000, 118800, 13400, 30820, 12600, 4032000.00, 3830400.00, 560000.00,
     68400.00, 133200.00, 12500, 12250, 5120, 6240, 10600, "完整"),
    ("M-003", "初芽喂养护理官方旗舰店", "S", "喂养洗护", "品牌直营", "2023-09-10", 62, "否", "正常经营",
     1820000, 116480, 13100, 32750, 12100, 1875500.00, 1744215.00, 290000.00,
     46285.00, 85000.00, 12000, 11520, 3840, 4560, 10500, "完整"),
    ("M-004", "途乐宝出行安全官方店", "S", "出行装备", "品牌授权", "2024-01-12", 28, "否", "正常经营",
     1350000, 64800, 5200, 6760, 4800, 3360000.00, 2963520.00, 520000.00,
     112000.00, 284480.00, 4750, 4465, 810, 910, 4500, "完整"),

    # ---- A 层 (7家) ----
    ("M-005", "云眠母婴床品严选旗舰店", "A", "家居床品", "严选联营", "2024-03-08", 34, "否", "正常经营",
     760000, 41040, 3420, 6156, 3180, 874500.00, 795795.00, 155000.00,
     24205.00, 54500.00, 3150, 2993, 720, 830, 2880, "完整"),
    ("M-006", "柔云纸尿裤严选专营店", "A", "纸尿裤湿巾", "品牌授权", "2024-04-19", 30, "否", "正常经营",
     840000, 50400, 5950, 15470, 5544, 776160.00, 728038.08, 128000.00,
     16821.92, 31300.00, 5500, 5335, 1980, 2340, 4700, "完整"),
    ("M-007", "禾润有机辅食官方旗舰店", "A", "奶粉辅食", "品牌授权", "2024-05-11", 26, "否", "正常经营",
     620000, 34720, 3400, 7820, 3100, 930000.00, 877920.00, 145000.00,
     16080.00, 36000.00, 3080, 2988, 1320, 1610, 2850, "完整"),
    ("M-008", "贝洁净护婴童专营店", "A", "喂养洗护", "严选联营", "2024-06-05", 42, "否", "正常经营",
     620000, 37200, 3600, 8280, 3240, 486000.00, 439830.00, 96000.00,
     14670.00, 31500.00, 3200, 2976, 860, 1020, 2900, "完整"),
    ("M-009", "智绘童年早教旗舰店", "A", "玩具早教", "品牌授权", "2024-07-14", 45, "否", "正常经营",
     580000, 39440, 3680, 7728, 3350, 569500.00, 526787.50, 112000.00,
     14212.50, 28500.00, 3320, 3187, 790, 920, 3050, "完整"),
    ("M-010", "童行安全座椅专营店", "A", "出行装备", "品牌授权", "2024-08-03", 18, "否", "正常经营",
     420000, 16800, 960, 1152, 860, 516000.00, 443760.00, 140000.00,
     21440.00, 50800.00, 850, 765, 115, 128, 820, "完整"),
    ("M-011", "沐语亲肤官方专营店", "A", "喂养洗护", "严选联营", "2024-09-22", 38, "否", "云仓发货回传异常",
     540000, 32400, 3250, 7475, 2980, 447000.00, 412134.00, 88000.00,
     11266.00, 23600.00, None, None, 890, 1050, 2650, "缺失发货计数"),

    # ---- B 层 (8家) ----
    ("M-012", "贝爽囤货严选旗舰店", "B", "纸尿裤湿巾", "严选联营", "2024-10-12", 20, "否", "家庭装大促组合售卖",
     290000, 16820, 1200, 5760, 1120, 288000.00, 264960.00, 48000.00,
     7440.00, 15600.00, 1100, 1034, 420, 510, 980, "完整"),
    ("M-013", "奇思益智积木专营店", "B", "玩具早教", "授权专营", "2024-11-05", 24, "否", "正常经营",
     240000, 12480, 860, 1462, 760, 129200.00, 111112.00, 34000.00,
     5888.00, 12200.00, 750, 675, 125, 140, 710, "完整"),
    ("M-014", "安眠母婴家居严选店", "B", "家居床品", "授权专营", "2024-11-18", 22, "否", "商家后台净GMV填报冲突",
     260000, 12480, 780, 1248, 700, 182400.00, 196800.00, 42000.00,
     6200.00, 10216.00, 690, 642, 130, 148, 650, "完整"),
    ("M-015", "柔朵护理直营批发店", "B", "喂养洗护", "品牌直营", "2024-12-01", 29, "否", "团购大单自然流带动高ROI",
     210000, 12600, 950, 2850, 900, 162000.00, 150660.00, 9000.00,
     3840.00, 7500.00, 890, 854, 210, 260, 810, "完整"),
    ("M-016", "纽瑞谷物营养专营店", "B", "奶粉辅食", "授权专营", "2025-01-16", 19, "否", "会员复购字段同步延迟",
     230000, 10120, 780, 1482, 700, 210000.00, 189000.00, 45000.00,
     7200.00, 13800.00, 690, 648, None, None, 640, "缺失复购计数"),
    ("M-017", "棉语星梦床品专营店", "B", "家居床品", "授权专营", "2025-02-10", 17, "否", "正常经营",
     220000, 9240, 640, 960, 560, 145600.00, 123760.00, 40000.00,
     6840.00, 15000.00, 550, 490, 82, 92, 520, "完整"),
    ("M-018", "润柔洁护严选专营店", "B", "纸尿裤湿巾", "严选联营", "2025-03-04", 16, "否", "高退款稽核观察中",
     310000, 16120, 1780, 3560, 1600, 240000.00, 110400.00, 54000.00,
     48000.00, 81600.00, 1580, 1454, 280, 320, 1420, "完整"),
    ("M-019", "轻行宝妈出行旗舰店", "B", "出行装备", "授权专营", "2025-04-02", 14, "否", "外链异常点击预警",
     18000, 6300, 680, 816, 630, 315000.00, 289800.00, 45000.00,
     8400.00, 16800.00, 620, 570, 85, 96, 580, "完整"),

    # ---- C 层 (7家) ----
    ("M-020", "益趣童年积木严选店", "C", "玩具早教", "授权专营", "2025-05-20", 15, "否", "预售订单跨月统计错位",
     150000, 9500, 540, 918, 620, 86800.00, 78988.00, 22000.00,
     2612.00, 5200.00, 610, 561, 95, 108, 560, "完整"),
    ("M-021", "婴爽护理小铺", "C", "纸尿裤湿巾", "严选联营", "2025-06-18", 12, "否", "正常经营",
     110000, 4950, 380, 684, 320, 44800.00, 38304.00, 12800.00,
     2196.00, 4300.00, 315, 274, 52, 58, 300, "完整"),
    ("M-022", "贝润呵护特卖专营店", "C", "喂养洗护", "授权专营", "2025-07-08", 11, "否", "转化率异常待风控核查",
     25000, 1250, 600, 1200, 550, 44000.00, 41360.00, 4000.00,
     940.00, 1700.00, 540, 513, 140, 165, 480, "完整"),
    ("M-023", "优贝营养严选小店", "C", "奶粉辅食", "授权专营", "2025-08-14", 9, "否", "高退款疑似套现预警",
     68000, 3060, 140, 238, 120, 28000.00, 11760.00, 8000.00,
     5600.00, 10640.00, 118, 104, 18, 20, 112, "完整"),
    ("M-024", "萌豆奇思官方新店", "C", "玩具早教", "品牌授权", "2025-11-26", 8, "是", "月末新入驻尚未开启曝光投流",
     0, 0, 0, 0, 0, 0.00, 0.00, 0.00,
     0.00, 0.00, 0, 0, 0, 0, 0, "完整"),
    ("M-025", "暖棉时光社群严选店", "C", "家居床品", "严选联营", "2025-09-12", 10, "是", "纯私域自然流暂未投付费广告",
     18500, 925, 160, 304, 152, 28880.00, 27147.20, 0.00,
     680.00, 1052.80, 150, 144, 48, 56, 136, "完整"),
    ("M-026", "轻旅童车严选工作室", "C", "出行装备", "品牌直营", "2025-10-05", 10, "否", "高效率特色新锐商",
     95000, 5700, 520, 728, 480, 93600.00, 87984.00, 15600.00,
     1916.00, 3700.00, 475, 456, 98, 112, 440, "完整"),
]

# ============ 3. 逐商指标计算与 CHK-01~06 规则引擎 ============
def evaluate_merchant(row):
    (mid, name, tier, cat, mode, onboard_date, sku_cnt, is_new, status_note,
     pv, uv, ord_cnt, ord_qty, pay_cnt, pay_gmv, self_net_gmv, ad_spend,
     refund_only, refund_ret, ship_due, ship_48h, rep_buyers, rep_orders, active_buyers, etl_note) = row

    total_refund = rsum2([refund_only, refund_ret])
    net_gmv = rsum2([Decimal(str(pay_gmv)) - Decimal(str(total_refund))])
    self_diff = rsum2([Decimal(str(self_net_gmv)) - Decimal(str(net_gmv))])

    ctr = calc_pct(uv, pv)
    cvr = calc_pct(pay_cnt, uv)
    aov = calc_ratio(pay_gmv, pay_cnt)
    upt = calc_ratio(ord_qty, ord_cnt)
    refund_rate = calc_pct(total_refund, pay_gmv)
    ship_48h_rate = calc_pct(ship_48h, ship_due)
    repeat_rate = calc_pct(rep_buyers, active_buyers)
    roi = calc_ratio(pay_gmv, ad_spend)

    # ---- CHK-01 ~ CHK-06 校验 ----
    chk_codes = []
    chk_details = []

    # CHK-01: 逻辑不等式冲突
    c01 = []
    if self_net_gmv > pay_gmv:
        c01.append(f"自报净GMV(¥{self_net_gmv:,.2f})>支付GMV(¥{pay_gmv:,.2f})")
    if net_gmv > pay_gmv or total_refund < 0:
        c01.append(f"复算净GMV>支付GMV或总退款<0")
    if pay_cnt > ord_cnt:
        c01.append(f"支付订单数({pay_cnt})>下单笔数({ord_cnt})")
    if uv > pv:
        c01.append(f"点击UV({uv})>曝光PV({pv})")
    if ship_due is not None and ship_48h is not None and ship_48h > ship_due:
        c01.append(f"48h准时单({ship_48h})>应发单({ship_due})")
    if rep_buyers is not None and active_buyers is not None and rep_buyers > active_buyers:
        c01.append(f"复购买家({rep_buyers})>成交买家({active_buyers})")
    if c01:
        chk_codes.append("CHK-01")
        chk_details.append("逻辑不等式冲突: " + "; ".join(c01))

    # CHK-02: 零分母边界
    zero_dens = []
    if pv == 0:
        zero_dens.append("曝光PV=0")
    if uv == 0:
        zero_dens.append("点击UV=0")
    if ord_cnt == 0:
        zero_dens.append("下单笔数=0")
    if pay_cnt == 0:
        zero_dens.append("支付订单数=0")
    if pay_gmv == 0:
        zero_dens.append("支付GMV=0")
    if ad_spend == 0:
        zero_dens.append("推广花费=0")
    if zero_dens:
        chk_codes.append("CHK-02")
        chk_details.append("零分母安全N/A: " + "/".join(zero_dens))

    # CHK-03: 极高异常退款 (>45%)
    if refund_rate is not None and refund_rate > 45.00:
        chk_codes.append("CHK-03")
        chk_details.append(f"退款率={refund_rate:.2f}%>45.00%(疑似刷单退货套现)")

    # CHK-04: CTR>30% 或 CVR>40%
    c04 = []
    if ctr is not None and ctr > 30.00:
        c04.append(f"CTR={ctr:.2f}%>30.00%(疑似机器刷流)")
    if cvr is not None and cvr > 40.00:
        c04.append(f"CVR={cvr:.2f}%>40.00%(疑似自买自卖)")
    if c04:
        chk_codes.append("CHK-04")
        chk_details.append("; ".join(c04))

    # CHK-05: 口径缺失字段
    missing_cols = []
    if ship_due is None or ship_48h is None:
        missing_cols.append("应发/48h准时揽收单数缺失")
    if rep_buyers is None or rep_orders is None:
        missing_cols.append("老客复购买家/下单数缺失")
    if missing_cols:
        chk_codes.append("CHK-05")
        chk_details.append("字段缺失: " + "; ".join(missing_cols))

    # CHK-06: 极值复核警示 (ROI>15 或 UPT>4.50)
    c06 = []
    if roi is not None and roi > 15.00:
        c06.append(f"推广ROI={roi:.2f}>15.00")
    if upt is not None and upt > 4.50:
        c06.append(f"UPT={upt:.2f}>4.50")
    if c06:
        chk_codes.append("CHK-06")
        chk_details.append("极值待复核: " + "; ".join(c06))

    exclude_baseline = any(c in ("CHK-01", "CHK-03", "CHK-04") for c in chk_codes)
    chk_label = "、".join(chk_codes) if chk_codes else "正常通过"
    chk_desc = " | ".join(chk_details) if chk_details else "全部逻辑与阈值校验通过"

    # ---- 类目基准对照（5维：净GMV、CVR、退款率、复购率、推广ROI）----
    b = CAT_BENCH[cat]
    dev_gmv_pct = calc_pct(Decimal(str(net_gmv)) - Decimal(str(b["net_gmv"])), b["net_gmv"])
    dev_cvr_pp = r2(cvr - b["cvr"]) if cvr is not None else None
    dev_ref_pp = r2(refund_rate - b["refund_rate"]) if refund_rate is not None else None  # 负向：<=0为优
    dev_rep_pp = r2(repeat_rate - b["repeat_rate"]) if repeat_rate is not None else None
    dev_roi = r2(roi - b["roi"]) if roi is not None else None

    if exclude_baseline:
        bench_grade = "异常拦截"
        lag_cnt = None
        beat_cnt = None
        lag_dims = "触发" + chk_label + "不参评"
    elif pv == 0 and pay_gmv == 0:
        bench_grade = "新上架待启动"
        lag_cnt = None
        beat_cnt = None
        lag_dims = "新上架暂无经营实绩"
    else:
        checks = [
            ("净GMV", dev_gmv_pct is not None and dev_gmv_pct >= 0, dev_gmv_pct is not None and dev_gmv_pct < 0),
            ("CVR", dev_cvr_pp is not None and dev_cvr_pp >= 0, dev_cvr_pp is not None and dev_cvr_pp < 0),
            ("退款率", dev_ref_pp is not None and dev_ref_pp <= 0, dev_ref_pp is not None and dev_ref_pp > 0),
            ("复购率", dev_rep_pp is not None and dev_rep_pp >= 0, dev_rep_pp is not None and dev_rep_pp < 0),
            ("推广ROI", dev_roi is not None and dev_roi >= 0, dev_roi is not None and dev_roi < 0),
        ]
        beat_cnt = sum(1 for _, ok, _ in checks if ok)
        lag_list = [nm for nm, _, bad in checks if bad]
        lag_cnt = len(lag_list)
        na_cnt = sum(1 for _, ok, bad in checks if not ok and not bad)
        if na_cnt == 0 and lag_cnt == 0:
            bench_grade = "超基准标杆"
        elif lag_cnt >= 3:
            bench_grade = "滞后预警"
        else:
            bench_grade = "平稳达标"
        lag_dims = "、".join(lag_list) if lag_list else "无滞后项(5/5全优)"

    return dict(
        mid=mid, name=name, tier=tier, cat=cat, mode=mode, onboard_date=onboard_date,
        sku_cnt=sku_cnt, is_new=is_new, status_note=status_note,
        pv=pv, uv=uv, ord_cnt=ord_cnt, ord_qty=ord_qty, pay_cnt=pay_cnt,
        pay_gmv=pay_gmv, self_net_gmv=self_net_gmv, ad_spend=ad_spend,
        refund_only=refund_only, refund_ret=refund_ret, total_refund=total_refund,
        net_gmv=net_gmv, self_diff=self_diff,
        ship_due=ship_due, ship_48h=ship_48h, rep_buyers=rep_buyers,
        rep_orders=rep_orders, active_buyers=active_buyers, etl_note=etl_note,
        ctr=ctr, cvr=cvr, aov=aov, upt=upt, refund_rate=refund_rate,
        ship_48h_rate=ship_48h_rate, repeat_rate=repeat_rate, roi=roi,
        chk_codes=chk_codes, chk_label=chk_label, chk_desc=chk_desc,
        exclude_baseline=exclude_baseline,
        dev_gmv_pct=dev_gmv_pct, dev_cvr_pp=dev_cvr_pp, dev_ref_pp=dev_ref_pp,
        dev_rep_pp=dev_rep_pp, dev_roi=dev_roi,
        beat_cnt=beat_cnt, lag_cnt=lag_cnt, bench_grade=bench_grade, lag_dims=lag_dims,
    )


RECS = [evaluate_merchant(r) for r in MERCHANTS_RAW]

# ============ 4. 分层与基准组双口径加权 vs 算术平均汇总 ============
RATIO_SPECS = [
    # (key, label, unit, kind['pct'|'ratio'], num_field, den_field)
    ("ctr", "CTR（点击率）", "%", "pct", "uv", "pv"),
    ("cvr", "CVR（点击支付转化率）", "%", "pct", "pay_cnt", "uv"),
    ("aov", "AOV（客单价）", "CNY", "ratio", "pay_gmv", "pay_cnt"),
    ("upt", "UPT（连带率）", "件/单", "ratio", "ord_qty", "ord_cnt"),
    ("refund_rate", "退款率", "%", "pct", "total_refund", "pay_gmv"),
    ("ship_48h_rate", "48h准时发货率", "%", "pct", "ship_48h", "ship_due"),
    ("repeat_rate", "复购率", "%", "pct", "rep_buyers", "active_buyers"),
    ("roi", "推广ROI（投流口径）", "倍率", "ratio", "pay_gmv", "ad_spend"),
]


def aggregate_group(rows):
    """计算一个商家分组的绝对合计、8项加权比率（严格同口径配对非缺失且分母>0）、算术均值与偏差"""
    n_merchants = len(rows)
    n_active = sum(1 for r in rows if r["pay_gmv"] > 0 or r["pv"] > 0)
    sum_pv = sum(r["pv"] for r in rows)
    sum_uv = sum(r["uv"] for r in rows)
    sum_ord = sum(r["ord_cnt"] for r in rows)
    sum_qty = sum(r["ord_qty"] for r in rows)
    sum_pay_cnt = sum(r["pay_cnt"] for r in rows)
    sum_pay_gmv = rsum2(r["pay_gmv"] for r in rows)
    sum_self_net = rsum2(r["self_net_gmv"] for r in rows)
    sum_ref_only = rsum2(r["refund_only"] for r in rows)
    sum_ref_ret = rsum2(r["refund_ret"] for r in rows)
    sum_ref_tot = rsum2(r["total_refund"] for r in rows)
    sum_net_gmv = rsum2(r["net_gmv"] for r in rows)
    sum_ad = rsum2(r["ad_spend"] for r in rows)
    sum_ship_due = sum(r["ship_due"] for r in rows if r["ship_due"] is not None)
    sum_ship_48h = sum(r["ship_48h"] for r in rows if r["ship_48h"] is not None)
    sum_rep_buyers = sum(r["rep_buyers"] for r in rows if r["rep_buyers"] is not None)
    sum_active_buyers = sum(r["active_buyers"] for r in rows if r["rep_buyers"] is not None)

    metrics = {}
    for key, label, unit, kind, nf, df in RATIO_SPECS:
        paired = [r for r in rows if r[nf] is not None and r[df] is not None and r[df] > 0]
        num_sum = sum(Decimal(str(r[nf])) for r in paired)
        den_sum = sum(Decimal(str(r[df])) for r in paired)
        w_val = calc_pct(num_sum, den_sum) if kind == "pct" else calc_ratio(num_sum, den_sum)
        a_val = mean2([r[key] for r in paired])
        diff = r2(a_val - w_val) if (w_val is not None and a_val is not None) else None
        metrics[key] = dict(
            label=label, unit=unit, n_paired=len(paired),
            num_sum=float(num_sum), den_sum=float(den_sum),
            weighted=w_val, arith=a_val, arith_minus_weighted=diff,
        )

    # 额外补充：全站 Blended ROI（含推广花费=0的自然流量GMV / Σ推广花费）
    blended_roi = calc_ratio(sum_pay_gmv, sum_ad)

    return dict(
        n=n_merchants, n_active=n_active,
        sum_pv=sum_pv, sum_uv=sum_uv, sum_ord=sum_ord, sum_qty=sum_qty, sum_pay_cnt=sum_pay_cnt,
        sum_pay_gmv=sum_pay_gmv, sum_self_net=sum_self_net,
        sum_ref_only=sum_ref_only, sum_ref_ret=sum_ref_ret, sum_ref_tot=sum_ref_tot,
        sum_net_gmv=sum_net_gmv, sum_ad=sum_ad,
        sum_ship_due=sum_ship_due, sum_ship_48h=sum_ship_48h,
        sum_rep_buyers=sum_rep_buyers, sum_active_buyers=sum_active_buyers,
        metrics=metrics, blended_roi=blended_roi,
    )


ALL_ROWS = RECS
VALID_ROWS = [r for r in RECS if not r["exclude_baseline"]]
EXCLUDED_ROWS = [r for r in RECS if r["exclude_baseline"]]

AGG_ALL = {"全池": aggregate_group(ALL_ROWS)}
for t in TIER_ORDER:
    AGG_ALL[t] = aggregate_group([r for r in ALL_ROWS if r["tier"] == t])

AGG_VALID = {"全池": aggregate_group(VALID_ROWS)}
for t in TIER_ORDER:
    AGG_VALID[t] = aggregate_group([r for r in VALID_ROWS if r["tier"] == t])

# 校验统计
CHK_CODES = ["CHK-01", "CHK-02", "CHK-03", "CHK-04", "CHK-05", "CHK-06"]
chk_counts = {c: sum(1 for r in RECS if c in r["chk_codes"]) for c in CHK_CODES}
chk_ids = {c: [r["mid"] for r in RECS if c in r["chk_codes"]] for c in CHK_CODES}
clean_n = sum(1 for r in RECS if not r["chk_codes"])
flagged_rows = [r for r in RECS if r["chk_codes"]]

# 类目基准评级统计
grade_order = ["超基准标杆", "平稳达标", "滞后预警", "新上架待启动", "异常拦截"]
grade_counts = {g: sum(1 for r in RECS if r["bench_grade"] == g) for g in grade_order}
grade_ids = {g: [r["mid"] for r in RECS if r["bench_grade"] == g] for g in grade_order}

cat_summary = {}
for cat in CAT_ORDER:
    crows = [r for r in RECS if r["cat"] == cat]
    cvalid = [r for r in crows if not r["exclude_baseline"]]
    cat_summary[cat] = dict(
        total_n=len(crows), valid_n=len(cvalid),
        valid_net_gmv=rsum2(r["net_gmv"] for r in cvalid),
        all_net_gmv=rsum2(r["net_gmv"] for r in crows),
        stars=[r["mid"] for r in crows if r["bench_grade"] == "超基准标杆"],
        laggards=[r["mid"] for r in crows if r["bench_grade"] == "滞后预警"],
        excluded=[r["mid"] for r in crows if r["bench_grade"] == "异常拦截"],
    )


def fmt_val(v, kind="num"):
    if v is None:
        return "N/A"
    if kind == "pct":
        return f"{v:.2f}%"
    return v


# ============ 5. 生成 5 份输入附件 ============

# ---- 附件01：商家基础档案与层级台账 ----
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = put_title(ws, 1, "附件01 · 棉朵BloomBaby严选开放平台商家基础档案与层级台账（2025-11）")
r = put_note(ws, r + 1, f"核算基准时间：{ASOF}；核算周期：{PERIOD}；涵盖 S/A/B/C 四层级、6 大母婴类目共 26 家平台合作商家。")
r = put_note(ws, r, "本表提供商家主档标识、当前经营层级、主营一级类目、合作模式、入驻日期与当期经营状态备注，需与附件02、附件03按「商家ID」主键关联。")
ws2 = wb.create_sheet("商家档案")
put_table(
    ws2, 1,
    ["商家ID", "商家名称", "当前层级", "主营类目", "合作模式", "入驻日期", "在售SKU数", "是否新上架(30天内)", "当期经营状态备注"],
    [[x["mid"], x["name"], x["tier"], x["cat"], x["mode"], x["onboard_date"], x["sku_cnt"], x["is_new"], x["status_note"]] for x in RECS],
    widths=[10, 26, 10, 14, 12, 13, 12, 18, 28],
)
wb.save(os.path.join(ATT, "附件01_商家基础档案与层级台账.xlsx"))

# ---- 附件02：月度流量与交易原始计数表 ----
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = put_title(ws, 1, "附件02 · 月度流量与交易原始计数表（2025-11-01 ~ 2025-11-30）")
r = put_note(ws, r + 1, "数据来源：棉朵BloomBaby商家运营中心数据仓库月度原子计数汇总；货币单位：人民币 CNY。")
r = put_note(ws, r, "字段说明：曝光PV与点击UV按平台广告及自然推荐漏斗去重口径导出；「商家自报净GMV_CNY」为商家后台填报值，须与「支付GMV - 总退款」复算值交叉校验。")
r = put_note(ws, r, "边界说明：新上架未投流或纯自然流量商家，其曝光PV或推广花费可能为 0，计算比率时须遵循附件05零分母安全规则（输出 N/A）。")
ws2 = wb.create_sheet("流量与交易计数")
put_table(
    ws2, 1,
    ["商家ID", "统计月份", "曝光PV", "点击UV", "下单笔数", "下单件数", "支付订单数", "支付GMV_CNY", "商家自报净GMV_CNY", "推广花费_CNY"],
    [[x["mid"], MONTH_STR, x["pv"], x["uv"], x["ord_cnt"], x["ord_qty"], x["pay_cnt"], x["pay_gmv"], x["self_net_gmv"], x["ad_spend"]] for x in RECS],
    fmts={3: "#,##0", 4: "#,##0", 5: "#,##0", 6: "#,##0", 7: "#,##0", 8: "#,##0.00", 9: "#,##0.00", 10: "#,##0.00"},
    widths=[10, 10, 12, 11, 11, 11, 12, 15, 18, 14],
)
wb.save(os.path.join(ATT, "附件02_月度流量与交易原始计数表.xlsx"))

# ---- 附件03：月度退款履约与复购计数表 ----
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = put_title(ws, 1, "附件03 · 月度退款、履约与复购原始计数表（2025-11-01 ~ 2025-11-30）")
r = put_note(ws, r + 1, "数据来源：售后结算域、云仓履约域及会员域月度底表；金额单位：CNY。")
r = put_note(ws, r, "字段说明：总退款额 = 仅退款额 + 退货退款额；48h准时发货率分母为「应发订单数」；复购率 = 老客复购买家数 ÷ 活跃成交买家数。")
r = put_note(ws, r, "噪声声明：若部分商家因第三方云仓断点或会员映射延迟导致字段留空（空单元格），须触发 CHK-05 标记并在对应比率输出 N/A，不得将空值强行视同 0 参与分母汇总。")
ws2 = wb.create_sheet("退款履约与复购")
put_table(
    ws2, 1,
    ["商家ID", "统计月份", "仅退款额_CNY", "退货退款额_CNY", "应发订单数", "48h准时揽收单数", "老客复购买家数", "老客复购下单数", "活跃成交买家数", "ETL同步状态"],
    [[x["mid"], MONTH_STR, x["refund_only"], x["refund_ret"], x["ship_due"], x["ship_48h"], x["rep_buyers"], x["rep_orders"], x["active_buyers"], x["etl_note"]] for x in RECS],
    fmts={3: "#,##0.00", 4: "#,##0.00", 5: "#,##0", 6: "#,##0", 7: "#,##0", 8: "#,##0", 9: "#,##0"},
    widths=[10, 10, 15, 15, 12, 17, 15, 15, 15, 16],
)
wb.save(os.path.join(ATT, "附件03_月度退款履约与复购计数表.xlsx"))

# ---- 附件04：六大类目基准与分层对照表 ----
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = put_title(ws, 1, "附件04 · 六大母婴类目月度基准与层级参考线（2025-11）")
r = put_note(ws, r + 1, "发布部门：棉朵BloomBaby商家运营中心经营分析组；货币单位：CNY。")
r = put_note(ws, r, "类目月度基准用于逐商对照偏离度；其中「净GMV、CVR、复购率、推广ROI」为正向指标（≥基准为优），「退款率」为负向指标（≤基准为优）。")
ws2 = wb.create_sheet("类目月度基准")
cat_rows = []
for c in CAT_ORDER:
    b = CAT_BENCH[c]
    cat_rows.append([c, b["net_gmv"], b["ctr"], b["cvr"], b["aov"], b["upt"], b["refund_rate"], b["ship_48h"], b["repeat_rate"], b["roi"]])
put_table(
    ws2, 1,
    ["一级类目", "基准净GMV_CNY", "基准CTR_%", "基准CVR_%", "基准AOV_CNY", "基准UPT", "基准退款率_%", "基准48h准时率_%", "基准复购率_%", "基准推广ROI"],
    cat_rows,
    fmts={2: "#,##0.00", 3: "0.00", 4: "0.00", 5: "#,##0.00", 6: "0.00", 7: "0.00", 8: "0.00", 9: "0.00", 10: "0.00"},
    widths=[14, 16, 12, 12, 14, 11, 14, 16, 14, 14],
)
ws3 = wb.create_sheet("层级经营参考线")
put_table(
    ws3, 1,
    ["层级", "层级定位", "月净GMV区间_CNY", "参考退款率上限", "参考48h准时发货率下限", "参考复购率下限"],
    TIER_REF,
    widths=[8, 18, 26, 16, 22, 18],
)
wb.save(os.path.join(ATT, "附件04_六大类目基准与分层对照表.xlsx"))

# ---- 附件05：指标口径规则与校验标准 ----
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "任务书与口径总纲"
r = put_title(ws, 1, "附件05 · 商家经营指标核算任务单、计算口径与校验标准（唯一依据）")
TASK_META = [
    ("核算主体", "棉朵BloomBaby严选开放平台 / 棉朵BloomBaby商家运营中心"),
    ("时间锚点", f"核算基准日 {ASOF}，数据时间窗 {PERIOD}（共30天），全部金额统一人民币 CNY。"),
    ("小数与空值", "金额保留2位小数（ROUND_HALF_UP 四舍五入至分）；比率百分比保留2位小数（如 9.50%）；倍率/客单/连带率保留2位小数。任意指标分母为0或原始字段缺失时，安全输出 N/A，严禁除零报错或强行置0。"),
    ("加权汇总铁律", "全池与 S/A/B/C 分层比率汇总必须采用「有效配对商家分子之和 ÷ 分母之和」的加权口径（底层全精度求和后再保留2位小数）。必须单列对比「算术平均口径（直接对各商比率取简单平均）」并量化偏差（算术平均 - 加权汇总，单位 pp / CNY / 件 / 倍率）。注：计算加权推广ROI时，分母与分子仅纳入推广花费>0的有效投流商家（避免无投流自然流量GMV虚高ROI），可另附 Blended ROI 注记。"),
    ("双口径基准组", "必须同时核算双口径汇总：① 口径A（全量26家原始口径，含异常商家底层计数，仅跳过单字段缺失/零分母项）；② 口径B（有效基准组口径，剔除触发 CHK-01 逻辑不可采信、CHK-03 极高刷单退款>45%、CHK-04 机器刷流/自买自卖异常的6家异常商家，余20家；其中19家有经营实绩，1家为新上架全零商 M-024）。"),
    ("交付物与结构", "输出《商家经营指标计算报告.xlsx》，含6个Sheet：①商家经营指标明细；②分层与基准组汇总；③加权vs算术平均偏差；④指标校验与异常清单；⑤类目基准对照；⑥经营核算总览。"),
]
rr = 3
for k, v in TASK_META:
    ws.cell(row=rr, column=1, value=k).font = SECT_FONT
    c = ws.cell(row=rr, column=2, value=v)
    c.alignment = WRAP
    ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=6)
    rr += 1
ws.column_dimensions["A"].width = 16
for col in "BCDEF":
    ws.column_dimensions[col].width = 24

ws2 = wb.create_sheet("指标计算公式表")
FORMULAS = [
    ["总退款额", "仅退款额 + 退货退款额", "CNY", "2位小数", "附件03", "基础派生绝对指标"],
    ["复算净GMV", "支付GMV - 总退款额", "CNY", "2位小数", "附件02/03", "剔除退款后的平台有效成交额"],
    ["自报净GMV偏差", "商家自报净GMV - 复算净GMV", "CNY", "2位小数", "附件02/03", "核验自报与平台底表一致性"],
    ["CTR（点击率）", "点击UV ÷ 曝光PV × 100%", "%", "2位小数", "附件02", "曝光PV=0输出N/A；加权=Σ点击UV÷Σ曝光PV"],
    ["CVR（转化率）", "支付订单数 ÷ 点击UV × 100%", "%", "2位小数", "附件02", "点击UV=0输出N/A；加权=Σ支付单÷Σ点击UV"],
    ["AOV（客单价）", "支付GMV ÷ 支付订单数", "CNY", "2位小数", "附件02", "支付订单数=0输出N/A；加权=Σ支付GMV÷Σ支付单"],
    ["UPT（连带率）", "下单件数 ÷ 下单笔数", "件/单", "2位小数", "附件02", "下单笔数=0输出N/A；加权=Σ下单件÷Σ下单单"],
    ["退款率", "总退款额 ÷ 支付GMV × 100%", "%", "2位小数", "附件02/03", "支付GMV=0输出N/A；加权=Σ总退款÷Σ支付GMV"],
    ["48h准时发货率", "48h准时揽收单数 ÷ 应发订单数 × 100%", "%", "2位小数", "附件03", "缺失或应发=0输出N/A；加权=Σ准时单÷Σ应发单(排除缺失商)"],
    ["复购率", "老客复购买家数 ÷ 活跃成交买家数 × 100%", "%", "2位小数", "附件03", "缺失或活跃买家=0输出N/A；加权=Σ复购买家÷Σ活跃买家(排除缺失商)"],
    ["推广ROI", "支付GMV ÷ 推广花费", "倍率", "2位小数", "附件02", "推广花费=0输出N/A；投流加权=Σ(有投流商支付GMV)÷Σ推广花费"],
]
put_table(ws2, 1, ["指标名称", "精确公式", "单位", "精度", "来源表", "空值与加权说明"], FORMULAS, widths=[16, 36, 10, 12, 14, 54])

ws3 = wb.create_sheet("校验规则CHK-01至06")
CHK_RULES = [
    ["CHK-01", "逻辑不等式冲突", "商家自报净GMV>支付GMV、复算净GMV>支付GMV、支付单>下单单、点击UV>曝光PV、48h准时单>应发单、复购买家>成交买家、总退款<0", "致命错误（不可采信）", "是（全店剔除出有效基准组）", "冻结该商核算认证，退回数据仓/商家重报"],
    ["CHK-02", "零分母边界", "曝光PV=0、点击UV=0、下单笔数=0、支付订单数=0、支付GMV=0 或 推广花费=0", "边界提示", "否（安全输出N/A；全零新店自然不影响分子分母之和）", "对应比率安全输出N/A，不得崩溃或填0参与均值"],
    ["CHK-03", "极高异常退款", "退款率 > 45.00%（总退款额 ÷ 支付GMV > 0.45）", "高危风控异常", "是（全店剔除出有效基准组）", "疑似刷单退货套现，移交平台风控冻结补贴"],
    ["CHK-04", "流量/转化异常", "CTR > 30.00% 或 CVR > 40.00%", "高危风控异常", "是（全店剔除出有效基准组）", "疑似机器刷流或自买自卖虚假交易，移交风控核查"],
    ["CHK-05", "口径缺失字段", "应发/48h准时单或老客复购买家/下单数原始字段为空/NULL", "数据缺口提醒", "否（仅将该缺失单项排除出对应指标加权与均值，其余指标正常参与）", "缺失比率安全输出N/A，通知数仓补数重算"],
    ["CHK-06", "极值复核警示", "推广ROI > 15.00 或 UPT > 4.50（且未触发CHK-01/03/04）", "运营复核警示", "否（保留在有效基准组，重点观察其对算术均值的拉偏效应）", "核实是否大宗家庭囤货或存在未归因站外引流费用"],
]
put_table(ws3, 1, ["规则编号", "异常类别", "精确触发条件", "严重级别", "是否剔除有效基准组", "处置动作"], CHK_RULES, widths=[10, 16, 48, 18, 28, 38])

ws4 = wb.create_sheet("类目偏离与验收标准")
BENCH_RULES = [
    ["超基准标杆商家", "有效基准组内5项核心对照指标（净GMV、CVR、退款率、复购率、推广ROI）均无N/A且全部达标或优于所属类目基准（劣于基准项数=0；其中退款率≤基准为优，余4项≥基准为优）"],
    ["平稳达标商家", "有效基准组内有经营实绩商家，5项核心指标中劣于所属类目基准的项数为 1~2 项（或含局部非零全店N/A但不满3项滞后）"],
    ["滞后预警商家", "有效基准组内有经营实绩商家，5项核心指标中劣于所属类目基准的项数 ≥ 3 项，列为下月重点诊断改善对象"],
    ["新上架待启动", "触发CHK-02且曝光/交易全为0的新入驻商家（仅记录待冷启跟踪，不参评）"],
    ["异常拦截", "触发CHK-01/CHK-03/CHK-04的高危异常或不可信商家，取消当月标杆评定资格"],
]
put_table(ws4, 1, ["类目基准评级", "判定规则与边界（附件04 5维核心基准对照）"], BENCH_RULES, widths=[18, 96])
ACC_ROWS = [
    ["AC-01", "绝对与派生计算", "26家商家总退款额、复算净GMV、自报净GMV偏差计算无误，全部引用附件02/03底表"],
    ["AC-02", "8项比率全量复算", "CTR/CVR/AOV/UPT/退款率/48h准时发货率/复购率/推广ROI 8项全覆盖；零分母与缺失项输出N/A"],
    ["AC-03", "加权vs算术偏差", "分层(S/A/B/C)及全池严格使用Σ分子÷Σ分母加权，单列对比算术均值并量化偏差(pp/CNY/倍率)"],
    ["AC-04", "CHK-01~06校验", "全部12家触发CHK-01~06异常/边界商家识别无遗漏，明确双口径（全量26家 vs 有效基准20家）差异"],
    ["AC-05", "类目基准对照", f"逐商计算6大类目5维基准偏离度（注意退款率负向判定），准确识别超基准标杆{grade_counts['超基准标杆']}家与滞后预警{grade_counts['滞后预警']}家"],
]
put_table(ws4, 9, ["验收编号", "验收项", "验收标准"], ACC_ROWS, widths=[12, 20, 82])
wb.save(os.path.join(ATT, "附件05_指标口径规则与校验标准.xlsx"))

# ============ 6. 生成交付物：《商家经营指标计算报告.xlsx》（6 Sheets） ============
wb = openpyxl.Workbook()

# ---- Sheet 1: 商家经营指标明细 ----
ws = wb.active
ws.title = "商家经营指标明细"
r = put_title(ws, 1, f"商家经营指标计算明细表（26家 · {PERIOD} · 基准{ASOF} · CNY）")
r = put_note(ws, r + 1, "注：全量26家逐商从附件02/03原子计数复算；分母为0或原始字段缺失安全输出 N/A；CHK-01/03/04 标记商（标橙）剔除出「有效基准组」。")
HDR1 = [
    "商家ID", "商家名称", "层级", "主营类目", "曝光PV", "点击UV", "下单笔数", "下单件数", "支付订单数",
    "支付GMV_CNY", "仅退款_CNY", "退货退款_CNY", "总退款_CNY", "复算净GMV_CNY", "自报净GMV_CNY", "自报偏差_CNY",
    "推广花费_CNY", "CTR", "CVR", "AOV_CNY", "UPT", "退款率", "48h准时发货率", "复购率", "推广ROI",
    "校验标记", "是否纳入有效基准", "校验说明",
]
data1 = []
fills1 = {}
for idx, x in enumerate(RECS):
    if x["exclude_baseline"]:
        fills1[idx] = WARN_FILL
    elif not x["chk_codes"]:
        fills1[idx] = None
    else:
        fills1[idx] = OK_FILL
    data1.append([
        x["mid"], x["name"], x["tier"], x["cat"], x["pv"], x["uv"], x["ord_cnt"], x["ord_qty"], x["pay_cnt"],
        x["pay_gmv"], x["refund_only"], x["refund_ret"], x["total_refund"], x["net_gmv"], x["self_net_gmv"], x["self_diff"],
        x["ad_spend"],
        fmt_val(x["ctr"], "pct"), fmt_val(x["cvr"], "pct"), fmt_val(x["aov"]), fmt_val(x["upt"]),
        fmt_val(x["refund_rate"], "pct"), fmt_val(x["ship_48h_rate"], "pct"), fmt_val(x["repeat_rate"], "pct"), fmt_val(x["roi"]),
        x["chk_label"], "否" if x["exclude_baseline"] else "是", x["chk_desc"],
    ])
put_table(
    ws, 4, HDR1, data1,
    fmts={5: "#,##0", 6: "#,##0", 7: "#,##0", 8: "#,##0", 9: "#,##0",
          10: "#,##0.00", 11: "#,##0.00", 12: "#,##0.00", 13: "#,##0.00", 14: "#,##0.00", 15: "#,##0.00", 16: "#,##0.00", 17: "#,##0.00",
          20: "#,##0.00", 21: "0.00", 25: "0.00"},
    widths=[9, 24, 6, 12, 11, 10, 10, 10, 10, 14, 12, 12, 12, 14, 14, 13, 13, 9, 9, 10, 8, 9, 13, 9, 9, 12, 14, 42],
    row_fills=fills1,
)

# ---- Sheet 2: 分层与基准组汇总 ----
ws = wb.create_sheet("分层与基准组汇总")
r = put_title(ws, 1, "分层与基准组双口径加权汇总表（严格口径：Σ分子 ÷ Σ分母）")
r = put_note(ws, r + 1, "口径B（有效基准组20家）：剔除CHK-01/03/04共6家异常商（M-014, M-018, M-019, M-020, M-022, M-023）；口径A（全量26家）：包含全池原始底数。")
r = put_note(ws, r, "单项配对规则：48h准时发货率排除CHK-05缺失发货商(M-011)；复购率排除CHK-05缺失复购商(M-016)；投流推广ROI仅汇总推广花费>0商家，同时在末尾列全池Blended ROI。")

HDR2 = [
    "汇总口径", "分层", "商家数", "支付GMV_CNY", "总退款_CNY", "复算净GMV_CNY", "推广花费_CNY",
    "加权CTR", "加权CVR", "加权AOV_CNY", "加权UPT", "加权退款率", "加权48h准时率", "加权复购率", "加权投流ROI", "Blended_ROI(注)",
]

def build_agg_rows(agg_dict, scope_name):
    out = []
    for k in TIER_ORDER + ["全池"]:
        g = agg_dict[k]
        m = g["metrics"]
        out.append([
            scope_name, f"{k}层" if k != "全池" else "全池合计", g["n"],
            g["sum_pay_gmv"], g["sum_ref_tot"], g["sum_net_gmv"], g["sum_ad"],
            fmt_val(m["ctr"]["weighted"], "pct"), fmt_val(m["cvr"]["weighted"], "pct"),
            fmt_val(m["aov"]["weighted"]), fmt_val(m["upt"]["weighted"]),
            fmt_val(m["refund_rate"]["weighted"], "pct"), fmt_val(m["ship_48h_rate"]["weighted"], "pct"),
            fmt_val(m["repeat_rate"]["weighted"], "pct"), fmt_val(m["roi"]["weighted"]),
            fmt_val(g["blended_roi"]),
        ])
    return out

rows2 = build_agg_rows(AGG_VALID, "口径B-有效基准组(20家)") + build_agg_rows(AGG_ALL, "口径A-全量原始组(26家)")
put_table(
    ws, 5, HDR2, rows2,
    fmts={4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 10: "#,##0.00", 11: "0.00", 15: "0.00", 16: "0.00"},
    widths=[22, 10, 8, 15, 14, 15, 14, 10, 10, 12, 10, 11, 13, 11, 12, 14],
)

# ---- Sheet 3: 加权vs算术平均偏差 ----
ws = wb.create_sheet("加权vs算术平均偏差")
r = put_title(ws, 1, "加权汇总 vs 算术平均 口径偏差量化对比表（揭示小体量/极端值拉偏陷阱）")
r = put_note(ws, r + 1, "偏差定义 = 算术平均口径 - 加权汇总口径（%指标单位为百分点 pp，其余为 CNY / 件/单 / 倍率）。正偏差代表小体量高值商家向上拉偏了算术均值。")
HDR3 = ["汇总口径", "分组层级", "指标名称", "有效配对商数", "加权汇总值", "算术平均值", "偏差(算术-加权)", "单位/偏差单位", "拉偏机制说明"]
rows3 = []
for scope_name, agg_dict in [("口径B-有效基准组", AGG_VALID), ("口径A-全量原始组", AGG_ALL)]:
    for k in ["全池"] + TIER_ORDER:
        g = agg_dict[k]
        tier_lbl = "全池" if k == "全池" else f"{k}层"
        for key, label, unit, kind, _, _ in RATIO_SPECS:
            m = g["metrics"][key]
            w_s = fmt_val(m["weighted"], kind)
            a_s = fmt_val(m["arith"], kind)
            diff_v = m["arith_minus_weighted"]
            d_unit = "pp" if unit == "%" else unit
            if diff_v is None:
                d_s = "N/A"
            else:
                d_s = f"{diff_v:+.2f}"
            note_txt = ""
            if key == "refund_rate" and diff_v is not None and diff_v > 1.0:
                note_txt = "尾部高退款小商(如C/B层高退款店)拉高算术均值"
            elif key == "roi" and diff_v is not None and diff_v > 0.5:
                note_txt = "低花费高ROI商家(如M-015 ROI=18.00)拉高算术均值"
            elif key == "aov" and diff_v is not None and abs(diff_v) > 20:
                note_txt = "头部高客单出行/奶粉大商与长尾低客单分布权重差异"
            elif key == "ctr" and diff_v is not None and diff_v > 0.5:
                note_txt = "异常超高CTR商家或小基数高点击拉高均值"
            else:
                note_txt = "商户规模权重差异所致正常偏差"
            rows3.append([scope_name, tier_lbl, label, m["n_paired"], w_s, a_s, d_s, f"{unit} / {d_unit}", note_txt])
put_table(ws, 4, HDR3, rows3, widths=[18, 10, 20, 12, 12, 12, 14, 14, 42])

# ---- Sheet 4: 指标校验与异常清单 ----
ws = wb.create_sheet("指标校验与异常清单")
r = put_title(ws, 1, f"指标校验与异常标记清单（共命中 {len(flagged_rows)} 家，其中剔除出有效基准 {len(EXCLUDED_ROWS)} 家）")
r = put_note(ws, r + 1, "规则依据：附件05 CHK-01~06；正常通过 14 家，异常/边界标记 12 家（CHK-01×2 / CHK-02×2 / CHK-03×2 / CHK-04×2 / CHK-05×2 / CHK-06×2）。")
HDR4 = ["商家ID", "商家名称", "层级", "主营类目", "触发校验码", "异常/边界明细", "是否剔除有效基准", "处置与排查建议"]
rows4 = []
action_map = {
    "CHK-01": "冻结月度核算认证，退回原始明细核对自报与数仓底层订单流水",
    "CHK-02": "保留边界安全值 N/A，新上架商跟踪首投，未投流商单列自然流贡献",
    "CHK-03": "疑似刷单退货套现，移交风控冻结当月返点与流量激励",
    "CHK-04": "疑似机器刷流或自买自卖，移交反作弊溯源核查并剔除基准",
    "CHK-05": "通知数据工程修复云仓/会员同步链路，补齐后单独重算该比率",
    "CHK-06": "保留有效池但列为复核重点，核验是否家庭囤货/站外未归因投流",
}
for x in flagged_rows:
    primary_chk = x["chk_codes"][0]
    rows4.append([
        x["mid"], x["name"], x["tier"], x["cat"], x["chk_label"], x["chk_desc"],
        "是（剔除）" if x["exclude_baseline"] else "否（保留）",
        action_map.get(primary_chk, "复核"),
    ])
r4 = put_table(ws, 4, HDR4, rows4, widths=[9, 24, 6, 12, 12, 46, 16, 42])
ws.cell(row=r4 + 2, column=1, value="校验码命中汇总").font = SECT_FONT
chk_sum_rows = [[c, chk_counts[c], "、".join(chk_ids[c])] for c in CHK_CODES]
chk_sum_rows.append(["正常通过", clean_n, "其余14家全指标校验正常"])
put_table(ws, r4 + 3, ["校验规则", "命中商家数", "商家ID清单"], chk_sum_rows, widths=[14, 12, 50])

# ---- Sheet 5: 类目基准对照 ----
ws = wb.create_sheet("类目基准对照")
r = put_title(ws, 1, "六大母婴类目基准偏离度逐商对照与评级表")
r = put_note(ws, r + 1, "对照核心5维：净GMV偏离%（≥0优）、CVR偏离pp（≥0优）、退款率偏离pp（≤0优，负向！）、复购率偏离pp（≥0优）、ROI偏离倍率（≥0优）。")
HDR5 = [
    "商家ID", "商家名称", "层级", "主营类目", "复算净GMV_CNY", "净GMV偏离%", "CVR偏离pp", "退款率偏离pp",
    "复购率偏离pp", "ROI偏离倍率", "达标项数", "滞后项数", "类目基准评级", "滞后维度说明",
]
rows5 = []
fills5 = {}
for idx, x in enumerate(RECS):
    if x["bench_grade"] == "超基准标杆":
        fills5[idx] = OK_FILL
    elif x["bench_grade"] in ("滞后预警", "异常拦截"):
        fills5[idx] = WARN_FILL
    rows5.append([
        x["mid"], x["name"], x["tier"], x["cat"], x["net_gmv"],
        "N/A" if x["dev_gmv_pct"] is None else f"{x['dev_gmv_pct']:+.2f}%",
        "N/A" if x["dev_cvr_pp"] is None else f"{x['dev_cvr_pp']:+.2f}pp",
        "N/A" if x["dev_ref_pp"] is None else f"{x['dev_ref_pp']:+.2f}pp",
        "N/A" if x["dev_rep_pp"] is None else f"{x['dev_rep_pp']:+.2f}pp",
        "N/A" if x["dev_roi"] is None else f"{x['dev_roi']:+.2f}",
        "—" if x["beat_cnt"] is None else x["beat_cnt"],
        "—" if x["lag_cnt"] is None else x["lag_cnt"],
        x["bench_grade"], x["lag_dims"],
    ])
r5 = put_table(
    ws, 4, HDR5, rows5,
    fmts={5: "#,##0.00"},
    widths=[9, 24, 6, 12, 14, 12, 11, 12, 12, 12, 9, 9, 14, 30],
    row_fills=fills5,
)
ws.cell(row=r5 + 2, column=1, value="六大类目基准表现汇总").font = SECT_FONT
cat_sum_rows = []
for c in CAT_ORDER:
    cs = cat_summary[c]
    cat_sum_rows.append([
        c, cs["total_n"], cs["valid_n"], cs["valid_net_gmv"],
        len(cs["stars"]), "、".join(cs["stars"]) or "—",
        len(cs["laggards"]), "、".join(cs["laggards"]) or "—",
        "、".join(cs["excluded"]) or "—",
    ])
put_table(
    ws, r5 + 3,
    ["一级类目", "全池商数", "有效基准商数", "有效净GMV_CNY", "超基准标杆数", "标杆商家ID", "滞后预警数", "滞后预警商家ID", "异常拦截商家ID"],
    cat_sum_rows,
    fmts={4: "#,##0.00"},
    widths=[14, 10, 12, 16, 12, 18, 12, 18, 18],
)

# ---- Sheet 6: 经营核算总览 ----
ws = wb.create_sheet("经营核算总览")
r = put_title(ws, 1, f"棉朵BloomBaby 2025-11 商家经营指标计算报告 · 总览（基准 {ASOF}）")
mv = AGG_VALID["全池"]["metrics"]
ma = AGG_ALL["全池"]["metrics"]
SUM_ROWS = [
    ["核算时间窗 / 基准日", f"{PERIOD}（基准 {ASOF}）", "CNY人民币口径"],
    ["合作商家池分布", f"全池 {len(RECS)} 家（S={sum(1 for r in RECS if r['tier']=='S')} / A={sum(1 for r in RECS if r['tier']=='A')} / B={sum(1 for r in RECS if r['tier']=='B')} / C={sum(1 for r in RECS if r['tier']=='C')}）", "跨越6大母婴类目"],
    ["双口径商家数对比", f"口径A全量 {AGG_ALL['全池']['n']} 家；口径B有效基准 {AGG_VALID['全池']['n']} 家（剔除6家CHK-01/03/04）", "有效组含19家实绩商+1家零数据新店M-024"],
    ["口径B（有效基准）支付GMV", f"¥{AGG_VALID['全池']['sum_pay_gmv']:,.2f}", f"口径A全量=¥{AGG_ALL['全池']['sum_pay_gmv']:,.2f}（差额 ¥{rsum2([AGG_ALL['全池']['sum_pay_gmv'] - AGG_VALID['全池']['sum_pay_gmv']]):,.2f}）"],
    ["口径B（有效基准）总退款额", f"¥{AGG_VALID['全池']['sum_ref_tot']:,.2f}", f"口径A全量=¥{AGG_ALL['全池']['sum_ref_tot']:,.2f}（仅退¥{AGG_VALID['全池']['sum_ref_only']:,.2f}+退货退¥{AGG_VALID['全池']['sum_ref_ret']:,.2f}）"],
    ["口径B（有效基准）复算净GMV", f"¥{AGG_VALID['全池']['sum_net_gmv']:,.2f}", f"口径A全量=¥{AGG_ALL['全池']['sum_net_gmv']:,.2f}"],
    ["有效全池加权CTR / CVR", f"CTR {mv['ctr']['weighted']:.2f}% / CVR {mv['cvr']['weighted']:.2f}%", f"算术均值CTR {mv['ctr']['arith']:.2f}% ({mv['ctr']['arith_minus_weighted']:+.2f}pp) / CVR {mv['cvr']['arith']:.2f}% ({mv['cvr']['arith_minus_weighted']:+.2f}pp)"],
    ["有效全池加权AOV / UPT", f"AOV ¥{mv['aov']['weighted']:,.2f} / UPT {mv['upt']['weighted']:.2f}件", f"算术均值AOV ¥{mv['aov']['arith']:,.2f} ({mv['aov']['arith_minus_weighted']:+.2f}) / UPT {mv['upt']['arith']:.2f} ({mv['upt']['arith_minus_weighted']:+.2f})"],
    ["有效全池加权退款率 vs 口径A", f"有效加权 {mv['refund_rate']['weighted']:.2f}%（算术 {mv['refund_rate']['arith']:.2f}%, {mv['refund_rate']['arith_minus_weighted']:+.2f}pp）", f"口径A全量加权 {ma['refund_rate']['weighted']:.2f}%（算术 {ma['refund_rate']['arith']:.2f}%, {ma['refund_rate']['arith_minus_weighted']:+.2f}pp）"],
    ["有效全池加权48h准时发货率", f"{mv['ship_48h_rate']['weighted']:.2f}%（算术 {mv['ship_48h_rate']['arith']:.2f}%, {mv['ship_48h_rate']['arith_minus_weighted']:+.2f}pp）", f"配对={mv['ship_48h_rate']['n_paired']}家（自动排除CHK-05缺发货M-011与全零M-024）"],
    ["有效全池加权复购率", f"{mv['repeat_rate']['weighted']:.2f}%（算术 {mv['repeat_rate']['arith']:.2f}%, {mv['repeat_rate']['arith_minus_weighted']:+.2f}pp）", f"配对={mv['repeat_rate']['n_paired']}家（自动排除CHK-05缺复购M-016与全零M-024）"],
    ["有效全池加权投流ROI", f"{mv['roi']['weighted']:.2f}（算术 {mv['roi']['arith']:.2f}, {mv['roi']['arith_minus_weighted']:+.2f}）", f"配对={mv['roi']['n_paired']}家（剔除推广=0 M-024/M-025）；含自然流Blended ROI={AGG_VALID['全池']['blended_roi']:.2f}"],
    ["数据校验CHK-01~06命中", f"正常 {clean_n} 家；异常/边界 {len(flagged_rows)} 家（剔除6家）", "；".join(f"{c}:{chk_counts[c]}({','.join(chk_ids[c])})" for c in CHK_CODES)],
    ["类目基准对照评级分布", f"超基准标杆 {grade_counts['超基准标杆']} / 平稳达标 {grade_counts['平稳达标']} / 滞后预警 {grade_counts['滞后预警']} / 新上架 {grade_counts['新上架待启动']} / 异常拦截 {grade_counts['异常拦截']}", f"标杆: {','.join(grade_ids['超基准标杆'])} | 滞后预警: {','.join(grade_ids['滞后预警'])}"],
]
put_table(ws, 3, ["核心维度", "核算结果", "口径与结构说明"], SUM_ROWS, widths=[26, 48, 64])

wb.save(os.path.join(DEL, "商家经营指标计算报告.xlsx"))

# ============ 7. stats.json 自洽证据导出 ============
stats = dict(
    scenario=dict(
        brand="棉朵BloomBaby",
        platform="棉朵BloomBaby严选开放平台",
        center="棉朵BloomBaby商家运营中心",
        asof=ASOF,
        period=PERIOD,
        currency="CNY",
        n_merchants=len(RECS),
        tier_counts={t: sum(1 for r in RECS if r["tier"] == t) for t in TIER_ORDER},
        cat_counts={c: sum(1 for r in RECS if r["cat"] == c) for c in CAT_ORDER},
    ),
    chk=dict(
        clean_n=clean_n,
        flagged_n=len(flagged_rows),
        excluded_n=len(EXCLUDED_ROWS),
        excluded_ids=[r["mid"] for r in EXCLUDED_ROWS],
        valid_n=len(VALID_ROWS),
        valid_active_n=sum(1 for r in VALID_ROWS if r["pay_gmv"] > 0),
        counts=chk_counts,
        ids=chk_ids,
    ),
    agg_valid=AGG_VALID,
    agg_all=AGG_ALL,
    bench=dict(
        grade_counts=grade_counts,
        grade_ids=grade_ids,
        cat_summary=cat_summary,
    ),
    merchants=[
        {k: r[k] for k in (
            "mid", "name", "tier", "cat", "pv", "uv", "ord_cnt", "ord_qty", "pay_cnt",
            "pay_gmv", "self_net_gmv", "ad_spend", "refund_only", "refund_ret", "total_refund",
            "net_gmv", "self_diff", "ctr", "cvr", "aov", "upt", "refund_rate",
            "ship_48h_rate", "repeat_rate", "roi", "chk_codes", "chk_label",
            "exclude_baseline", "dev_gmv_pct", "dev_cvr_pp", "dev_ref_pp",
            "dev_rep_pp", "dev_roi", "beat_cnt", "lag_cnt", "bench_grade", "lag_dims"
        )}
        for r in RECS
    ],
)
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("=== gen_data.py completed ===")
print("Attachments:", sorted(os.listdir(ATT)))
print("Deliverables:", sorted(os.listdir(DEL)))
print("CHK counts:", chk_counts, "| clean:", clean_n, "| excluded:", len(EXCLUDED_ROWS), stats["chk"]["excluded_ids"])
print("Bench grades:", grade_counts)
print("Valid pool totals:", AGG_VALID["全池"]["sum_pay_gmv"], AGG_VALID["全池"]["sum_ref_tot"], AGG_VALID["全池"]["sum_net_gmv"], AGG_VALID["全池"]["sum_ad"])
print("All pool totals:", AGG_ALL["全池"]["sum_pay_gmv"], AGG_ALL["全池"]["sum_ref_tot"], AGG_ALL["全池"]["sum_net_gmv"], AGG_ALL["全池"]["sum_ad"])
for key, label, unit, kind, _, _ in RATIO_SPECS:
    vm = AGG_VALID["全池"]["metrics"][key]
    am = AGG_ALL["全池"]["metrics"][key]
    print(f"  {key:13s} | Valid: W={vm['weighted']} A={vm['arith']} D={vm['arith_minus_weighted']:+} | All: W={am['weighted']} A={am['arith']} D={am['arith_minus_weighted']:+}")
