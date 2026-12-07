#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037523147132708 组织与零售人力规划工作流 > 规划门店人力供给（P1，meta_hit=true）
场景：棉朵BloomBaby 北美3合作店（LA-P01 洛杉矶 / NY-P01 纽约 / SEA-P01 西雅图）
     2026年春季母婴换季与母亲节预热双周（2026-04-27 ~ 05-10，14天，基准制定日 2026-04-24 09:00 PST）
     USD 主口径（同步列示总部汇总参考折算 CNY @ 7.10）。
核心刻画：
  1. 一线导购（客流/活动降额定额+保底）vs 收银（营业不断档+结账双开阈值+POS认证）vs 支持（早补货箱数+中峰BOPIS+大促闭店补货）三大岗位池差异化测算；
  2. 本地高校期末考窗口（2026-04-30 ~ 05-08）导致兼职学生供给骤降；
  3. 全职(1.00) / 兼职(一线0.80、收银及支持1.00)有效供给折算与 <=0.20 紧平衡免补容差；
  4. 严禁跨时段/跨池无条件互抵的毛缺口判定；
  5. 5级成本递增处置瀑布（店内跨池借调$0 → 内部平价加排 → 跨店巡回整段派驻 → 全职1.5x加班 → 第三方零售外包代理）及外包>30%预警；
  6. 高峰日识别与早/中峰/晚时段结构分析。
"""
import json
import math
import os
import sys
from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from xlsx_common import autowidth, write_title  # noqa: E402

TID = "7709037523147132708"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

USD_CNY = 7.10
SHIFT_HOURS = 4.0
PT_FRONTLINE_FACTOR = 0.80
TIGHT_TOL = 0.20
OUTSOURCE_WARN_PCT = 0.30

SLOTS = ["AM", "PEAK", "PM"]
SLOT_NAMES = {
    "AM": "早班(10:00-14:00)",
    "PEAK": "中峰班(14:00-18:00)",
    "PM": "晚班(18:00-22:00)",
}
POOLS = ["一线", "收银", "支持"]
POOL_FULL = {"一线": "一线导购岗", "收银": "POS收银岗", "支持": "支持补货与BOPIS岗"}

START_DATE = date(2026, 4, 27)
DAYS = [START_DATE + timedelta(days=i) for i in range(14)]
DAY_STRS = [d.isoformat() for d in DAYS]
WEEKDAY_CN = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]
DATE_WEEK = {d.isoformat(): (1 if i < 7 else 2) for i, d in enumerate(DAYS)}
DATE_WD = {d.isoformat(): WEEKDAY_CN[d.weekday()] for d in DAYS}


def r2(x):
    return float(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def r1(x):
    return float(Decimal(str(x)).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))


# ============ 1. 门店参数与口径 ============
STORES = {
    "LA-P01": {
        "name": "洛杉矶合作店",
        "region": "美西-加州",
        "sqm": 420,
        "pos_cnt": 2,
        "floor": {"AM": 1, "PEAK": 2, "PM": 1},
        "quota_reg": 21,
        "quota_promo": 17,
        "pos_dual_thresh": 28,
        "sup_carton_thresh": 42,
        "sup_bopis_thresh": 24,
        "base_daily_traffic": 108,
        "agency_rate": {"一线": 42.0, "收银": 45.0, "支持": 38.0},
        "ot_rule": "CA州规则：单日>8h或单周>40h均计1.5x加班",
    },
    "NY-P01": {
        "name": "纽约合作店",
        "region": "美东-纽约州",
        "sqm": 360,
        "pos_cnt": 2,
        "floor": {"AM": 1, "PEAK": 2, "PM": 1},
        "quota_reg": 20,
        "quota_promo": 16,
        "pos_dual_thresh": 26,
        "sup_carton_thresh": 38,
        "sup_bopis_thresh": 22,
        "base_daily_traffic": 96,
        "agency_rate": {"一线": 46.0, "收银": 48.0, "支持": 42.0},
        "ot_rule": "NY州规则：单周>40h计1.5x加班",
    },
    "SEA-P01": {
        "name": "西雅图合作店",
        "region": "美西-华盛顿州",
        "sqm": 240,
        "pos_cnt": 2,
        "floor": {"AM": 1, "PEAK": 1, "PM": 1},
        "quota_reg": 21,
        "quota_promo": 17,
        "pos_dual_thresh": 22,
        "sup_carton_thresh": 30,
        "sup_bopis_thresh": 18,
        "base_daily_traffic": 72,
        "agency_rate": {"一线": 40.0, "收银": 43.0, "支持": 36.0},
        "ot_rule": "WA州规则：单周>40h计1.5x加班",
    },
}
STORE_ORDER = ["LA-P01", "NY-P01", "SEA-P01"]


# ============ 2. 员工编制与14天可用班次构建 (38人: 20 FT + 18 PT) ============
# (emp_id, name, store, pool, emp_type, school_or_note, pos_cert, cross_pools, hourly_usd,
#  base_biweekly_shifts, ot_cap_week, pattern_mode)
EMPLOYEES = [
    # --- LA-P01: 8 FT + 7 PT = 15 ---
    ("LA-FT01", "Maya Lin", "LA-P01", "一线", "FT", "全职资深母婴顾问(休周二/三,AM+PEAK)", "是", ["收银"], 24.0, 20, 2, "FT_TUE_WED_AMPEAK"),
    ("LA-FT02", "Daniel Park", "LA-P01", "一线", "FT", "全职车椅顾问(休周一/四,PEAK+PM)", "是", ["收银"], 24.0, 20, 1, "FT_MON_THU_PEAKPM"),
    ("LA-FT03", "Chloe Gomez", "LA-P01", "一线", "FT", "全职换季顾问(W1周三PTO,AM+PEAK)", "否", ["支持"], 24.0, 20, 1, "FT_TUE_OFF_WED_PTO_W1_AMPEAK"),
    ("LA-FT04", "Lucas Bennett", "LA-P01", "一线", "FT", "全职洗护喂养顾问(休周一/二,PEAK+PM)", "是", ["收银"], 24.0, 20, 1, "FT_MON_TUE_PEAKPM"),
    ("LA-FT05", "Kevin Patel", "LA-P01", "收银", "FT", "全职主收银员A(休周二/三,AM+PEAK)", "是", ["一线"], 23.0, 20, 1, "FT_TUE_WED_AMPEAK"),
    ("LA-FT06", "Aria Morales", "LA-P01", "收银", "FT", "全职主收银员B(休周一/四,周二三顶早班)", "是", ["一线"], 23.0, 20, 1, "FT_MON_THU_CASHB"),
    ("LA-FT07", "Sophia Wu", "LA-P01", "支持", "FT", "全职BOPIS与补货专员A(休周一/四,AM+PEAK)", "是", ["一线", "收银"], 24.0, 20, 1, "FT_MON_THU_AMPEAK"),
    ("LA-FT08", "Leo Brooks", "LA-P01", "支持", "FT", "全职理货专员B(休周二/三,AM+PEAK)", "否", ["一线"], 24.0, 20, 1, "FT_TUE_WED_AMPEAK"),
    ("LA-PT01", "Hannah Kim", "LA-P01", "一线", "PT", "UCLA大三(04-30~05-06期末考)", "否", [], 20.0, 10, 0, "PT_UCLA_HEAVY"),
    ("LA-PT02", "Lucas Tran", "LA-P01", "一线", "PT", "USC研一(05-01~05-07期末考)", "否", [], 20.0, 10, 0, "PT_USC_HEAVY"),
    ("LA-PT03", "Emily Zhang", "LA-P01", "一线", "PT", "CalState大四(考期交错,备选加排)", "是", ["收银"], 20.0, 10, 0, "PT_CALSTATE_MOD"),
    ("LA-PT04", "Noah Reed", "LA-P01", "一线", "PT", "UCLA大二(05-02~05-08集中停排)", "否", [], 20.0, 10, 0, "PT_UCLA_MID"),
    ("LA-PT05", "Mia Howard", "LA-P01", "一线", "PT", "USC大二(05-01~05-06晚段停排)", "否", [], 20.0, 8, 0, "PT_USC_LATE"),
    ("LA-PT06", "Zoe Morales", "LA-P01", "收银", "PT", "SMC学生(05-01~05-06收银缺口)", "是", ["一线"], 20.0, 10, 0, "PT_CASH_LA"),
    ("LA-PT07", "Ethan Cho", "LA-P01", "支持", "PT", "USC大三(05-02~05-06支持受限)", "否", ["一线"], 20.0, 8, 0, "PT_SUP_LA"),

    # --- NY-P01: 7 FT + 7 PT = 14 ---
    ("NY-FT01", "Rachel Cohen", "NY-P01", "一线", "FT", "全职资深母婴顾问(休周二/三,AM+PEAK)", "是", ["收银"], 26.0, 20, 2, "FT_TUE_WED_AMPEAK"),
    ("NY-FT02", "Marcus Cole", "NY-P01", "一线", "FT", "全职礼盒陈列顾问(W2周二PTO,PEAK+PM)", "是", ["收银"], 26.0, 20, 1, "FT_MON_OFF_TUE_PTO_W2_PEAKPM"),
    ("NY-FT03", "Elena Rossi", "NY-P01", "一线", "FT", "全职喂养洗护顾问(休周一/四,AM+PEAK)", "否", ["支持"], 26.0, 20, 1, "FT_MON_THU_AMPEAK"),
    ("NY-FT04", "Devon Price", "NY-P01", "收银", "FT", "全职主收银员A(休周三/四,AM+PEAK)", "是", ["一线"], 25.0, 20, 1, "FT_WED_THU_AMPEAK"),
    ("NY-FT05", "Nadia Cruz", "NY-P01", "收银", "FT", "全职主收银员B(休周一/二,周三四顶早班)", "是", ["一线"], 25.0, 20, 1, "FT_MON_TUE_CASHB"),
    ("NY-FT06", "Grace Chen", "NY-P01", "支持", "FT", "全职支持专员A(休周一/二,AM+PEAK)", "是", ["一线", "收银"], 25.0, 20, 1, "FT_MON_TUE_AMPEAK"),
    ("NY-FT07", "Owen Ross", "NY-P01", "支持", "FT", "全职支持专员B(休周三/四,AM+PEAK)", "否", ["一线"], 25.0, 20, 1, "FT_WED_THU_AMPEAK"),
    ("NY-PT01", "Olivia Hart", "NY-P01", "一线", "PT", "NYU大三(04-30~05-06期末考)", "否", [], 22.0, 10, 0, "PT_NYU_HEAVY"),
    ("NY-PT02", "Liam Silva", "NY-P01", "一线", "PT", "CUNY大四(05-01~05-06期末考)", "是", ["收银"], 22.0, 10, 0, "PT_CUNY_MOD"),
    ("NY-PT03", "Ava Xu", "NY-P01", "一线", "PT", "NYU大二(05-02~05-08集中停排)", "否", [], 22.0, 10, 0, "PT_NYU_MID"),
    ("NY-PT04", "Ella Stone", "NY-P01", "一线", "PT", "Fordham大三(05-01~05-07考)", "否", [], 22.0, 8, 0, "PT_FORD_LATE"),
    ("NY-PT05", "Caleb Ng", "NY-P01", "收银", "PT", "CUNY大三(05-01~05-06收银考期)", "是", ["一线"], 22.0, 10, 0, "PT_CASH_NY"),
    ("NY-PT06", "Iris Ward", "NY-P01", "收银", "PT", "NYU大四(05-02~05-08周末停排)", "是", ["一线"], 22.0, 8, 0, "PT_CASH_NY2"),
    ("NY-PT07", "Nora Bell", "NY-P01", "支持", "PT", "Pace大三(05-01~05-07考期冲击)", "否", ["一线"], 22.0, 8, 0, "PT_SUP_NY"),

    # --- SEA-P01: 5 FT + 4 PT = 9 ---
    ("SEA-FT01", "Claire Bennett", "SEA-P01", "一线", "FT", "全职资深顾问A(休周二/三,AM+PEAK)", "是", ["收银", "支持"], 23.0, 20, 2, "FT_TUE_WED_AMPEAK"),
    ("SEA-FT02", "Ryan Walsh", "SEA-P01", "一线", "FT", "全职车椅顾问B(休周一/四,PEAK+PM)", "是", ["收银"], 23.0, 20, 1, "FT_MON_THU_PEAKPM"),
    ("SEA-FT03", "Jason Miller", "SEA-P01", "收银", "FT", "全职主收银员A(休周一/四,AM+PEAK)", "是", ["一线"], 22.0, 20, 1, "FT_MON_THU_AMPEAK"),
    ("SEA-FT04", "Tara King", "SEA-P01", "收银", "FT", "全职主收银员B(休周二/三,周一四顶早班)", "是", ["一线"], 22.0, 20, 1, "FT_TUE_WED_CASHB"),
    ("SEA-FT05", "Lily Sato", "SEA-P01", "支持", "FT", "全职支持专员(休周二/三,AM+PEAK)", "是", ["一线", "收银"], 23.0, 20, 1, "FT_TUE_WED_AMPEAK"),
    ("SEA-PT01", "Mia Nelson", "SEA-P01", "一线", "PT", "UW大三(05-01~05-07期末考)", "否", [], 20.0, 10, 0, "PT_UW_HEAVY"),
    ("SEA-PT02", "Owen Price", "SEA-P01", "一线", "PT", "UW大四(04-30~05-06集中考)", "是", ["收银"], 20.0, 10, 0, "PT_UW_MOD"),
    ("SEA-PT03", "Ruby Diaz", "SEA-P01", "收银", "PT", "SeattleU大三(05-01~05-07考)", "是", ["一线"], 20.0, 8, 0, "PT_CASH_SEA"),
    ("SEA-PT04", "Sam Rivera", "SEA-P01", "支持", "PT", "UW大二(05-02~05-07停排)", "否", ["一线"], 20.0, 8, 0, "PT_SUP_SEA"),
]

ROVERS = [
    {
        "id": "FL-W01",
        "name": "Victor Zhao (美西巡回资深专员)",
        "stores": ["LA-P01", "SEA-P01"],
        "base_rate": 25.0,
        "allowance_per_shift": 25.0,
        "unit_cost": 125.0,
        "max_days": 6,
        "pools": ["一线", "收银", "支持"],
    },
    {
        "id": "FL-W02",
        "name": "Amber Reed (美西巡回品牌专员)",
        "stores": ["LA-P01", "SEA-P01"],
        "base_rate": 25.0,
        "allowance_per_shift": 25.0,
        "unit_cost": 125.0,
        "max_days": 5,
        "pools": ["一线", "收银", "支持"],
    },
    {
        "id": "FL-E01",
        "name": "Julian Vance (美东巡回资深专员)",
        "stores": ["NY-P01"],
        "base_rate": 27.0,
        "allowance_per_shift": 25.0,
        "unit_cost": 133.0,
        "max_days": 6,
        "pools": ["一线", "收银", "支持"],
    },
]


def build_emp_day_schedule(emp):
    eid, _, store, pool, etype, _, _, _, _, base_bi, _, mode = emp
    sched = {}
    for i, d in enumerate(DAYS):
        ds = d.isoformat()
        wd = d.weekday()
        wk = 1 if i < 7 else 2
        row = {s: "未排班" for s in SLOTS}

        if etype == "FT":
            off_wds = set()
            pto = False
            if mode.endswith("_AMPEAK"):
                shift_pair = "AMPEAK"
            elif mode.endswith("_CASHB"):
                # 当Cashier A休假时(其余工作日)，Cashier B顶AM+PEAK保证开店POS不断档；否则PEAK+PM
                if mode.startswith("FT_MON_THU") and wd in {1, 2}:
                    shift_pair = "AMPEAK"
                elif mode.startswith("FT_MON_TUE") and wd in {2, 3}:
                    shift_pair = "AMPEAK"
                elif mode.startswith("FT_TUE_WED") and wd in {0, 3}:
                    shift_pair = "AMPEAK"
                else:
                    shift_pair = "PEAKPM"
            else:
                shift_pair = "PEAKPM"
            if mode.startswith("FT_TUE_WED"):
                off_wds = {1, 2}
            elif mode.startswith("FT_MON_THU"):
                off_wds = {0, 3}
            elif mode.startswith("FT_MON_TUE"):
                off_wds = {0, 1}
            elif mode.startswith("FT_WED_THU"):
                off_wds = {2, 3}
            elif mode.startswith("FT_TUE_OFF_WED_PTO_W1"):
                off_wds = {1, 2} if wk == 2 else {1}
                if wk == 1 and wd == 2:
                    pto = True
            elif mode.startswith("FT_MON_OFF_TUE_PTO_W2"):
                off_wds = {0, 1} if wk == 1 else {0}
                if wk == 2 and wd == 1:
                    pto = True

            if pto:
                for s in SLOTS:
                    row[s] = "已批PTO休假"
            elif wd in off_wds:
                # 休假日在工作量低谷只开放PEAK或PM备选加班(1.5xOT)
                row["AM"] = "常规公休OFF"
                row["PEAK"] = "备选加班(1.5xOT)"
                row["PM"] = "备选加班(1.5xOT)" if wd in {2, 3} else "常规公休OFF"
            else:
                if shift_pair == "AMPEAK":
                    row["AM"] = "正常可排"
                    row["PEAK"] = "正常可排"
                    row["PM"] = "备选加班(1.5xOT)"
                else:
                    row["AM"] = "备选加班(1.5xOT)"
                    row["PEAK"] = "正常可排"
                    row["PM"] = "正常可排"
        else:
            if mode == "PT_UCLA_HEAVY":
                base_map = {0: "PM", 2: "PM", 4: "PEAK", 5: "PEAK", 6: "PEAK"}
                exam_blocks = {"2026-05-01", "2026-05-02", "2026-05-03", "2026-05-04", "2026-05-06", "2026-05-09"}
                extra_oncall = {("2026-05-10", "PM")}
            elif mode == "PT_USC_HEAVY":
                base_map = {0: "PEAK", 2: "PM", 4: "PM", 5: "PEAK", 6: "PM"}
                exam_blocks = {"2026-05-01", "2026-05-02", "2026-05-03", "2026-05-04", "2026-05-06", "2026-05-08", "2026-05-10"}
                extra_oncall = {("2026-04-28", "PM")}
            elif mode == "PT_CALSTATE_MOD":
                base_map = {1: "PM", 3: "PM", 4: "PEAK", 5: "PM", 6: "PEAK"}
                exam_blocks = {"2026-05-01", "2026-05-05", "2026-05-07"}
                extra_oncall = {("2026-05-02", "PEAK"), ("2026-05-08", "PEAK")}
            elif mode == "PT_UCLA_MID":
                base_map = {1: "PEAK", 2: "PEAK", 4: "PM", 5: "PEAK", 6: "PEAK"}
                exam_blocks = {"2026-05-02", "2026-05-03", "2026-05-05", "2026-05-06", "2026-05-08", "2026-05-09"}
                extra_oncall = {("2026-05-10", "PM")}
            elif mode == "PT_USC_LATE":
                base_map = {1: "PM", 4: "PM", 5: "PM", 6: "PM"}
                exam_blocks = {"2026-05-01", "2026-05-02", "2026-05-05", "2026-05-08", "2026-05-09"}
                extra_oncall = set()
            elif mode == "PT_CASH_LA":
                base_map = {0: "PM", 2: "PM", 4: "PM", 5: "PEAK", 6: "PEAK"}
                exam_blocks = {"2026-05-01", "2026-05-02", "2026-05-04", "2026-05-06", "2026-05-08"}
                extra_oncall = {("2026-05-03", "PM"), ("2026-05-09", "PM")}
            elif mode == "PT_SUP_LA":
                base_map = {1: "AM", 3: "AM", 5: "AM", 6: "AM"}
                exam_blocks = {"2026-05-02", "2026-05-05", "2026-05-09"}
                extra_oncall = {("2026-04-30", "AM"), ("2026-05-08", "AM")}

            elif mode == "PT_NYU_HEAVY":
                base_map = {0: "PM", 2: "PM", 4: "PEAK", 5: "PEAK", 6: "PEAK"}
                exam_blocks = {"2026-05-01", "2026-05-02", "2026-05-03", "2026-05-04", "2026-05-06", "2026-05-08", "2026-05-09"}
                extra_oncall = set()
            elif mode == "PT_CUNY_MOD":
                base_map = {1: "PM", 3: "PM", 4: "PM", 5: "PEAK", 6: "PM"}
                exam_blocks = {"2026-05-01", "2026-05-05", "2026-05-07", "2026-05-08", "2026-05-10"}
                extra_oncall = {("2026-05-02", "PM")}
            elif mode == "PT_NYU_MID":
                base_map = {1: "PEAK", 3: "PEAK", 4: "PEAK", 5: "PM", 6: "PEAK"}
                exam_blocks = {"2026-05-01", "2026-05-02", "2026-05-05", "2026-05-07", "2026-05-09", "2026-05-10"}
                extra_oncall = set()
            elif mode == "PT_FORD_LATE":
                base_map = {1: "PM", 4: "PM", 5: "PM", 6: "PM"}
                exam_blocks = {"2026-05-01", "2026-05-02", "2026-05-05", "2026-05-08", "2026-05-09"}
                extra_oncall = {("2026-05-03", "PEAK")}
            elif mode == "PT_CASH_NY":
                base_map = {0: "PM", 2: "PM", 4: "PEAK", 5: "PEAK", 6: "PEAK"}
                exam_blocks = {"2026-05-01", "2026-05-02", "2026-05-03", "2026-05-04", "2026-05-06"}
                extra_oncall = {("2026-05-08", "PM"), ("2026-05-10", "PM")}
            elif mode == "PT_CASH_NY2":
                base_map = {1: "PM", 3: "PM", 5: "PM", 6: "PM"}
                exam_blocks = {"2026-05-02", "2026-05-03", "2026-05-06", "2026-05-09", "2026-05-10"}
                extra_oncall = set()
            elif mode == "PT_SUP_NY":
                base_map = {1: "AM", 3: "AM", 5: "AM", 6: "AM"}
                exam_blocks = {"2026-05-02", "2026-05-05", "2026-05-09"}
                extra_oncall = {("2026-05-01", "AM"), ("2026-05-08", "AM")}

            elif mode == "PT_UW_HEAVY":
                base_map = {0: "PM", 2: "PM", 4: "PEAK", 5: "PEAK", 6: "PEAK"}
                exam_blocks = {"2026-05-01", "2026-05-02", "2026-05-03", "2026-05-04", "2026-05-06", "2026-05-09"}
                extra_oncall = set()
            elif mode == "PT_UW_MOD":
                base_map = {1: "PM", 3: "PM", 4: "PM", 5: "PEAK", 6: "PM"}
                exam_blocks = {"2026-04-30", "2026-05-01", "2026-05-02", "2026-05-05", "2026-05-08", "2026-05-10"}
                extra_oncall = set()
            elif mode == "PT_CASH_SEA":
                base_map = {1: "PM", 4: "PEAK", 5: "PEAK", 6: "PEAK"}
                exam_blocks = {"2026-05-01", "2026-05-02", "2026-05-05", "2026-05-08", "2026-05-09"}
                extra_oncall = {("2026-05-03", "PM")}
            elif mode == "PT_SUP_SEA":
                base_map = {0: "AM", 3: "AM", 5: "AM", 6: "AM"}
                exam_blocks = {"2026-04-30", "2026-05-02", "2026-05-09", "2026-05-10"}
                extra_oncall = {("2026-05-08", "AM")}
            else:
                base_map, exam_blocks, extra_oncall = {}, set(), set()

            if wd in base_map:
                bslot = base_map[wd]
                row[bslot] = "高校期末考停排" if ds in exam_blocks else "正常可排"
            for (ed, es) in extra_oncall:
                if ed == ds and row[es] == "未排班":
                    row[es] = "备选加排(平价)"

        sched[ds] = row
    return sched


EMP_SCHED = {e[0]: build_emp_day_schedule(e) for e in EMPLOYEES}


# ============ 3. 14天分店分班次客流与业务量预测（附件03） ============
# 严格设计：仅 05-01~05-03 及 05-08~05-10 六天达到高峰日门槛 (>=430人次 或 >=42班次)
DAILY_FACTORS = {
    "2026-04-27": ("平日", False, 0.90, (0.27, 0.44, 0.29), 24, 14),
    "2026-04-28": ("平日", False, 0.92, (0.27, 0.44, 0.29), 22, 15),
    "2026-04-29": ("平日", False, 0.96, (0.26, 0.45, 0.29), 26, 16),
    "2026-04-30": ("春促备货日", False, 1.08, (0.26, 0.45, 0.29), 44, 20),
    "2026-05-01": ("五一春促高峰", True, 1.60, (0.23, 0.46, 0.31), 46, 28),
    "2026-05-02": ("五一春促高峰", True, 1.98, (0.22, 0.47, 0.31), 44, 34),
    "2026-05-03": ("五一春促高峰", True, 1.82, (0.23, 0.47, 0.30), 34, 30),
    "2026-05-04": ("平日", False, 0.88, (0.27, 0.44, 0.29), 24, 14),
    "2026-05-05": ("平日", False, 0.92, (0.27, 0.44, 0.29), 24, 15),
    "2026-05-06": ("平日", False, 0.98, (0.26, 0.45, 0.29), 28, 17),
    "2026-05-07": ("母亲节备货日", False, 1.12, (0.26, 0.45, 0.29), 44, 21),
    "2026-05-08": ("母亲节预热高峰", True, 1.66, (0.23, 0.46, 0.31), 46, 30),
    "2026-05-09": ("母亲节预热高峰", True, 2.12, (0.22, 0.47, 0.31), 46, 38),
    "2026-05-10": ("母亲节当日高峰", True, 2.02, (0.23, 0.47, 0.30), 36, 36),
}

STORE_BIZ_MULT = {
    "LA-P01": {"carton": 1.00, "bopis": 1.00, "pos_conv": 0.48},
    "NY-P01": {"carton": 0.92, "bopis": 0.95, "pos_conv": 0.50},
    "SEA-P01": {"carton": 0.72, "bopis": 0.72, "pos_conv": 0.46},
}

FORECAST_DAILY = []
FORECAST_SLOTS = []
for ds in DAY_STRS:
    day_type, is_promo, t_mult, slot_shares, base_carton, base_bopis = DAILY_FACTORS[ds]
    for st in STORE_ORDER:
        cfg = STORES[st]
        bm = STORE_BIZ_MULT[st]
        tot_traffic = round(cfg["base_daily_traffic"] * t_mult)
        cartons = round(base_carton * bm["carton"])
        bopis = round(base_bopis * bm["bopis"])
        big_ticket_pct = 0.34 if is_promo else 0.22
        FORECAST_DAILY.append({
            "date": ds, "wd": DATE_WD[ds], "week": DATE_WEEK[ds], "store": st,
            "day_type": day_type, "is_promo": is_promo,
            "traffic": tot_traffic, "big_ticket_pct": big_ticket_pct,
            "cartons": cartons, "bopis": bopis,
        })
        am_t = round(tot_traffic * slot_shares[0])
        pk_t = round(tot_traffic * slot_shares[1])
        pm_t = tot_traffic - am_t - pk_t
        for sl, sl_t in zip(SLOTS, (am_t, pk_t, pm_t)):
            conv = bm["pos_conv"] + (0.04 if sl == "PEAK" else (0.02 if sl == "PM" else 0.0)) + (0.05 if is_promo else 0.0)
            pos_orders = round(sl_t * conv)
            FORECAST_SLOTS.append({
                "date": ds, "wd": DATE_WD[ds], "week": DATE_WEEK[ds], "store": st,
                "slot": sl, "day_type": day_type, "is_promo": is_promo,
                "traffic": sl_t, "pos_orders": pos_orders,
                "cartons": cartons, "bopis": bopis,
            })


# ============ 4. 需求测算与常规有效供给（R-02 ~ R-04） ============
def calc_demand(rec):
    st = rec["store"]
    sl = rec["slot"]
    cfg = STORES[st]
    quota = cfg["quota_promo"] if rec["is_promo"] else cfg["quota_reg"]
    dem_fl = max(cfg["floor"][sl], math.ceil(rec["traffic"] / quota))
    dem_ca = min(cfg["pos_cnt"], 2 if rec["pos_orders"] >= cfg["pos_dual_thresh"] else 1)
    if sl == "AM":
        dem_su = 2 if rec["cartons"] >= cfg["sup_carton_thresh"] else 1
    elif sl == "PEAK":
        dem_su = 1 if rec["bopis"] >= cfg["sup_bopis_thresh"] else 0
    else:
        dem_su = 1 if (rec["is_promo"] and rec["cartons"] >= cfg["sup_carton_thresh"]) else 0
    return {"一线": dem_fl, "收银": dem_ca, "支持": dem_su}, quota


CELLS = {}
SLOT_INDEX = {}
for rec in FORECAST_SLOTS:
    SLOT_INDEX[(rec["store"], rec["date"], rec["slot"])] = rec
    dems, used_quota = calc_demand(rec)
    st, ds, sl = rec["store"], rec["date"], rec["slot"]
    for pool in POOLS:
        ft_cnt = 0
        pt_cnt = 0
        for e in EMPLOYEES:
            eid, _, est, epool, etype, _, _, _, _, _, _, _ = e
            if est == st and epool == pool:
                if EMP_SCHED[eid][ds][sl] == "正常可排":
                    if etype == "FT":
                        ft_cnt += 1
                    else:
                        pt_cnt += 1
        pt_factor = PT_FRONTLINE_FACTOR if pool == "一线" else 1.00
        eff_sup = r2(ft_cnt * 1.00 + pt_cnt * pt_factor)
        dem = dems[pool]
        diff = r2(eff_sup - dem)
        gross_gap = max(0.0, r2(dem - eff_sup))
        if pool == "收银" and dem > 0 and eff_sup == 0:
            gap_lvl = "严重缺口"
        elif diff >= 0.50:
            gap_lvl = "富余"
        elif diff >= -TIGHT_TOL:
            gap_lvl = "平衡"
        elif diff >= -1.20:
            gap_lvl = "轻度缺口"
        else:
            gap_lvl = "严重缺口"

        need_fill = 0 if gross_gap <= TIGHT_TOL else math.ceil(round(gross_gap - TIGHT_TOL, 6))
        CELLS[(st, ds, sl, pool)] = {
            "store": st, "date": ds, "wd": rec["wd"], "week": rec["week"],
            "slot": sl, "pool": pool, "day_type": rec["day_type"], "is_promo": rec["is_promo"],
            "traffic": rec["traffic"], "pos_orders": rec["pos_orders"],
            "cartons": rec["cartons"], "bopis": rec["bopis"], "quota": used_quota,
            "dem": dem, "ft_sup": ft_cnt, "pt_raw_sup": pt_cnt,
            "pt_eff_sup": r2(pt_cnt * pt_factor), "eff_sup": eff_sup,
            "diff": diff, "gross_gap": gross_gap, "gap_lvl": gap_lvl,
            "need_fill": need_fill, "rem_gap": gross_gap,
            "fills": [], "inc_cost": 0.0, "post_eff_sup": eff_sup,
        }


# ============ 5. 5级优先级处置瀑布引擎（R-05） ============
EMP_USED_SLOT = set()
for e in EMPLOYEES:
    eid = e[0]
    for ds in DAY_STRS:
        for sl in SLOTS:
            if EMP_SCHED[eid][ds][sl] == "正常可排":
                EMP_USED_SLOT.add((eid, ds, sl))

EMP_WEEK_REG = {(e[0], wk): sum(1 for ds in DAY_STRS if DATE_WEEK[ds] == wk for sl in SLOTS if EMP_SCHED[e[0]][ds][sl] == "正常可排")
                for e in EMPLOYEES for wk in (1, 2)}
EMP_WEEK_OT = {(e[0], wk): 0 for e in EMPLOYEES for wk in (1, 2)}

DISPATCH_LOG = []
EMP_META = {e[0]: {
    "id": e[0], "name": e[1], "store": e[2], "pool": e[3], "type": e[4],
    "note": e[5], "pos_cert": e[6], "cross": e[7], "rate": e[8],
    "base_bi": e[9], "ot_cap_wk": e[10]
} for e in EMPLOYEES}


def apply_fill(cell, tier, tier_name, res_id, res_desc, phys_shifts, eff_add, unit_cost, note=""):
    st = cell["store"]
    pool = cell["pool"]
    ag_unit = r2(STORES[st]["agency_rate"][pool] * SHIFT_HOURS)
    cost = r2(phys_shifts * unit_cost)
    ag_base = r2(phys_shifts * ag_unit)
    cell["post_eff_sup"] = r2(cell["post_eff_sup"] + eff_add)
    cell["rem_gap"] = max(0.0, r2(cell["dem"] - cell["post_eff_sup"]))
    cell["inc_cost"] = r2(cell["inc_cost"] + cost)
    cell["fills"].append(f"T{tier}:{res_id}(+{eff_add:.2f}效,${cost:.0f})")
    DISPATCH_LOG.append({
        "store": st, "date": cell["date"], "wd": cell["wd"], "week": cell["week"],
        "slot": cell["slot"], "pool": pool, "day_type": cell["day_type"],
        "tier": tier, "tier_name": tier_name,
        "res_id": res_id, "res_desc": res_desc,
        "phys_shifts": phys_shifts, "eff_add": eff_add,
        "unit_cost": unit_cost, "cost": cost,
        "agency_baseline_cost": ag_base, "savings": r2(ag_base - cost),
        "note": note,
    })


# --- Tier 1: 店内跨池同班次借调 ($0) ---
for ds in DAY_STRS:
    for sl in SLOTS:
        for st in STORE_ORDER:
            for target_pool in ["收银", "一线", "支持"]:
                cell = CELLS[(st, ds, sl, target_pool)]
                while cell["rem_gap"] > TIGHT_TOL:
                    picked = None
                    for src_pool in POOLS:
                        if src_pool == target_pool:
                            continue
                        scell = CELLS[(st, ds, sl, src_pool)]
                        if r2(scell["post_eff_sup"] - scell["dem"]) < 1.00:
                            continue
                        cands = []
                        for e in EMPLOYEES:
                            eid = e[0]
                            em = EMP_META[eid]
                            if em["store"] == st and em["pool"] == src_pool and EMP_SCHED[eid][ds][sl] == "正常可排":
                                if (eid, ds, sl) in EMP_USED_SLOT and target_pool in em["cross"]:
                                    if target_pool == "收银" and em["pos_cert"] != "是":
                                        continue
                                    out_f = 1.00 if (em["type"] == "FT" or src_pool != "一线") else PT_FRONTLINE_FACTOR
                                    tgt_f = 1.00 if (em["type"] == "FT" or target_pool != "一线") else PT_FRONTLINE_FACTOR
                                    if r2(scell["post_eff_sup"] - out_f - scell["dem"]) >= -TIGHT_TOL:
                                        cands.append((0 if em["type"] == "FT" else 1, eid, out_f, tgt_f))
                        if cands:
                            cands.sort()
                            _, eid, out_f, tgt_f = cands[0]
                            picked = (eid, src_pool, out_f, tgt_f)
                            break
                    if not picked:
                        break
                    eid, src_pool, out_f, tgt_f = picked
                    EMP_USED_SLOT.remove((eid, ds, sl))
                    scell = CELLS[(st, ds, sl, src_pool)]
                    scell["post_eff_sup"] = r2(scell["post_eff_sup"] - out_f)
                    scell["fills"].append(f"T1借出至{target_pool}:{eid}(-{out_f:.2f})")
                    apply_fill(
                        cell, 1, "Tier 1｜店内跨池借调", eid,
                        f"{EMP_META[eid]['name']}({src_pool}→{target_pool})",
                        1, tgt_f, 0.0, f"同班次{src_pool}富余借调至{target_pool}"
                    )

# --- Tier 2: 内部员工平价备选加排 (<40h/wk, 1.0x时薪) ---
for ds in DAY_STRS:
    wk = DATE_WEEK[ds]
    for sl in SLOTS:
        for st in STORE_ORDER:
            for target_pool in ["收银", "一线", "支持"]:
                cell = CELLS[(st, ds, sl, target_pool)]
                while cell["rem_gap"] > TIGHT_TOL:
                    cands = []
                    for e in EMPLOYEES:
                        eid = e[0]
                        em = EMP_META[eid]
                        if em["store"] != st or (eid, ds, sl) in EMP_USED_SLOT:
                            continue
                        if EMP_SCHED[eid][ds][sl] != "备选加排(平价)":
                            continue
                        if EMP_WEEK_REG[(eid, wk)] >= 10:
                            continue
                        if em["pool"] != target_pool and target_pool not in em["cross"]:
                            continue
                        if target_pool == "收银" and em["pos_cert"] != "是":
                            continue
                        eff_add = 1.00 if (em["type"] == "FT" or target_pool != "一线") else PT_FRONTLINE_FACTOR
                        old_need = math.ceil(round(cell["rem_gap"] - TIGHT_TOL, 6))
                        rem_after = max(0.0, round(cell["rem_gap"] - eff_add, 6))
                        new_need = 0 if rem_after <= TIGHT_TOL else math.ceil(round(rem_after - TIGHT_TOL, 6))
                        if new_need >= old_need:
                            continue
                        cands.append((em["rate"] * SHIFT_HOURS, -eff_add, eid, eff_add))
                    if not cands:
                        break
                    cands.sort()
                    unit_c, _, eid, eff_add = cands[0]
                    EMP_USED_SLOT.add((eid, ds, sl))
                    EMP_WEEK_REG[(eid, wk)] += 1
                    apply_fill(
                        cell, 2, "Tier 2｜内部平价加排", eid,
                        f"{EMP_META[eid]['name']}({EMP_META[eid]['type']}平价1.0x薪)",
                        1, eff_add, r2(unit_c), "员工意愿备选时段平价加排(<40h/wk)"
                    )

# --- Tier 3: 跨店巡回支援（连续>=2天 × 每天2班次整段派驻） ---
ROVER_USED_DAYS = {rv["id"]: set() for rv in ROVERS}


def find_best_rover_block(rv):
    best = None
    for st in rv["stores"]:
        for start_idx in range(len(DAYS) - 1):
            for length in (3, 2):
                end_idx = start_idx + length - 1
                if end_idx >= len(DAYS):
                    continue
                bdays = [DAY_STRS[k] for k in range(start_idx, end_idx + 1)]
                if any(d in ROVER_USED_DAYS[rv["id"]] for d in bdays):
                    continue
                if len(ROVER_USED_DAYS[rv["id"]]) + length > rv["max_days"]:
                    continue
                for sl_pair in (("PEAK", "PM"), ("AM", "PEAK")):
                    valid = True
                    assigns = []
                    total_savings = 0.0
                    for d in bdays:
                        for sl in sl_pair:
                            pool_cands = []
                            for p in rv["pools"]:
                                c = CELLS[(st, d, sl, p)]
                                if c["rem_gap"] > TIGHT_TOL:
                                    ag_cost = r2(STORES[st]["agency_rate"][p] * SHIFT_HOURS)
                                    pool_cands.append((ag_cost - rv["unit_cost"], c["rem_gap"], p))
                            if not pool_cands:
                                valid = False
                                break
                            pool_cands.sort(reverse=True)
                            sav, _, chosen_p = pool_cands[0]
                            assigns.append((d, sl, chosen_p))
                            total_savings += sav
                        if not valid:
                            break
                    if valid and total_savings > 0:
                        cand = (r2(total_savings), length, st, bdays, sl_pair, assigns)
                        if best is None or cand[0] > best[0]:
                            best = cand
    return best


for rv in ROVERS:
    while len(ROVER_USED_DAYS[rv["id"]]) <= rv["max_days"] - 2:
        blk = find_best_rover_block(rv)
        if not blk:
            break
        _, length, st, bdays, sl_pair, assigns = blk
        for d in bdays:
            ROVER_USED_DAYS[rv["id"]].add(d)
        blk_tag = f"{bdays[0]}~{bdays[-1]}({sl_pair[0]}+{sl_pair[1]})"
        for d, sl, p in assigns:
            cell = CELLS[(st, d, sl, p)]
            apply_fill(
                cell, 3, "Tier 3｜跨店巡回支援", rv["id"],
                f"{rv['name']}", 1, 1.00, rv["unit_cost"],
                f"整段跨店巡回派驻 {blk_tag}"
            )

# --- Tier 4: 本店全职 1.5x 法定加班（FT Overtime） ---
for ds in DAY_STRS:
    wk = DATE_WEEK[ds]
    for sl in SLOTS:
        for st in STORE_ORDER:
            for target_pool in ["收银", "一线", "支持"]:
                cell = CELLS[(st, ds, sl, target_pool)]
                while cell["rem_gap"] > TIGHT_TOL:
                    cands = []
                    for e in EMPLOYEES:
                        eid = e[0]
                        em = EMP_META[eid]
                        if em["store"] != st or em["type"] != "FT":
                            continue
                        if (eid, ds, sl) in EMP_USED_SLOT:
                            continue
                        if EMP_SCHED[eid][ds][sl] != "备选加班(1.5xOT)":
                            continue
                        if EMP_WEEK_OT[(eid, wk)] >= em["ot_cap_wk"]:
                            continue
                        if em["pool"] != target_pool and target_pool not in em["cross"]:
                            continue
                        if target_pool == "收银" and em["pos_cert"] != "是":
                            continue
                        ot_cost = r2(em["rate"] * 1.5 * SHIFT_HOURS)
                        same_pool_pri = 0 if em["pool"] == target_pool else 1
                        cands.append((ot_cost, same_pool_pri, eid))
                    if not cands:
                        break
                    cands.sort()
                    ot_cost, _, eid = cands[0]
                    EMP_USED_SLOT.add((eid, ds, sl))
                    EMP_WEEK_OT[(eid, wk)] += 1
                    apply_fill(
                        cell, 4, "Tier 4｜全职1.5x加班", eid,
                        f"{EMP_META[eid]['name']}(FT-1.5xOT)",
                        1, 1.00, ot_cost, f"W{wk}全职法定1.5x加班({STORES[st]['ot_rule']})"
                    )

# --- Tier 5: 第三方零售外包代理（3rd-Party Staffing Agency） ---
for ds in DAY_STRS:
    for sl in SLOTS:
        for st in STORE_ORDER:
            for target_pool in POOLS:
                cell = CELLS[(st, ds, sl, target_pool)]
                while cell["rem_gap"] > TIGHT_TOL:
                    ag_cost = r2(STORES[st]["agency_rate"][target_pool] * SHIFT_HOURS)
                    ag_id = f"AG-{st[:2]}-{target_pool[:1]}"
                    apply_fill(
                        cell, 5, "Tier 5｜第三方外包代理", ag_id,
                        f"{STORES[st]['name']}外包({POOL_FULL[target_pool]})",
                        1, 1.00, ag_cost, "内部与巡回耗尽后由第三方零售代理兜底"
                    )


# ============ 6. 汇总校验与高维统计 ============
ALL_CELLS = [CELLS[(st, ds, sl, p)] for ds in DAY_STRS for st in STORE_ORDER for sl in SLOTS for p in POOLS]
uncovered = [c for c in ALL_CELLS if c["rem_gap"] > TIGHT_TOL]
assert len(uncovered) == 0, f"Still uncovered cells: {uncovered}"

pt_emps = [e for e in EMPLOYEES if e[4] == "PT"]
pt_base_total = sum(e[9] for e in pt_emps)
pt_actual_total = sum(1 for e in pt_emps for ds in DAY_STRS for sl in SLOTS if EMP_SCHED[e[0]][ds][sl] == "正常可排")
pt_exam_blocked = sum(1 for e in pt_emps for ds in DAY_STRS for sl in SLOTS if EMP_SCHED[e[0]][ds][sl] == "高校期末考停排")
pt_oncall_avail = sum(1 for e in pt_emps for ds in DAY_STRS for sl in SLOTS if EMP_SCHED[e[0]][ds][sl] == "备选加排(平价)")

pt_by_store = {}
for st in STORE_ORDER:
    emps_st = [e for e in pt_emps if e[2] == st]
    base_s = sum(e[9] for e in emps_st)
    act_s = sum(1 for e in emps_st for ds in DAY_STRS for sl in SLOTS if EMP_SCHED[e[0]][ds][sl] == "正常可排")
    blk_s = sum(1 for e in emps_st for ds in DAY_STRS for sl in SLOTS if EMP_SCHED[e[0]][ds][sl] == "高校期末考停排")
    oncall_s = sum(1 for e in emps_st for ds in DAY_STRS for sl in SLOTS if EMP_SCHED[e[0]][ds][sl] == "备选加排(平价)")
    pt_by_store[st] = {
        "pt_headcount": len(emps_st),
        "base_shifts": base_s,
        "actual_shifts": act_s,
        "exam_blocked_shifts": blk_s,
        "oncall_shifts": oncall_s,
        "drop_pct": r1((base_s - act_s) / base_s * 100),
    }

# Daily summary & Peak Day identification (R-06: 三店合计客流>=430 或 总需求班次>=42；>=530为S级核心高峰日)
PEAK_TRAFFIC_THRESH = 430
PEAK_DEM_THRESH = 42
PEAK_S_TRAFFIC_THRESH = 530

DAILY_STATS = []
for ds in DAY_STRS:
    d_cells = [c for c in ALL_CELLS if c["date"] == ds]
    d_fore = [f for f in FORECAST_DAILY if f["date"] == ds]
    tot_tr = sum(f["traffic"] for f in d_fore)
    tot_dem = sum(c["dem"] for c in d_cells)
    tot_eff = r2(sum(c["eff_sup"] for c in d_cells))
    tot_gap = r2(sum(c["gross_gap"] for c in d_cells))
    tot_fill = sum(c["need_fill"] for c in d_cells)
    tot_cost = r2(sum(c["inc_cost"] for c in d_cells))
    is_peak = (tot_tr >= PEAK_TRAFFIC_THRESH) or (tot_dem >= PEAK_DEM_THRESH)
    peak_grade = "S级高峰" if tot_tr >= PEAK_S_TRAFFIC_THRESH else ("A级高峰" if is_peak else "平日/备货")
    DAILY_STATS.append({
        "date": ds, "wd": DATE_WD[ds], "week": DATE_WEEK[ds],
        "day_type": DAILY_FACTORS[ds][0],
        "traffic": tot_tr, "dem": tot_dem, "eff_sup": tot_eff,
        "net_diff": r2(tot_eff - tot_dem), "gross_gap": tot_gap,
        "need_fill": tot_fill, "inc_cost": tot_cost,
        "is_peak": is_peak, "peak_grade": peak_grade,
    })

peak_days = [d for d in DAILY_STATS if d["is_peak"]]

STORE_POOL_STATS = []
for st in STORE_ORDER:
    for p in POOLS:
        cs = [c for c in ALL_CELLS if c["store"] == st and c["pool"] == p]
        logs = [l for l in DISPATCH_LOG if l["store"] == st and l["pool"] == p]
        t_cnt = {t: sum(l["phys_shifts"] for l in logs if l["tier"] == t) for t in range(1, 6)}
        STORE_POOL_STATS.append({
            "store": st, "pool": p,
            "dem": sum(c["dem"] for c in cs),
            "ft_sup": sum(c["ft_sup"] for c in cs),
            "pt_raw_sup": sum(c["pt_raw_sup"] for c in cs),
            "eff_sup": r2(sum(c["eff_sup"] for c in cs)),
            "net_diff": r2(sum(c["diff"] for c in cs)),
            "gross_gap": r2(sum(c["gross_gap"] for c in cs)),
            "tight_slots": sum(1 for c in cs if c["gap_lvl"] == "平衡" and c["gross_gap"] > 0),
            "severe_slots": sum(1 for c in cs if c["gap_lvl"] == "严重缺口"),
            "mild_slots": sum(1 for c in cs if c["gap_lvl"] == "轻度缺口"),
            "need_fill": sum(c["need_fill"] for c in cs),
            "tier_shifts": t_cnt,
            "inc_cost": r2(sum(l["cost"] for l in logs)),
            "agency_base": r2(sum(l["agency_baseline_cost"] for l in logs)),
        })

STORE_TOTALS = {}
for st in STORE_ORDER:
    rows = [r for r in STORE_POOL_STATS if r["store"] == st]
    STORE_TOTALS[st] = {
        "dem": sum(r["dem"] for r in rows),
        "eff_sup": r2(sum(r["eff_sup"] for r in rows)),
        "net_diff": r2(sum(r["net_diff"] for r in rows)),
        "gross_gap": r2(sum(r["gross_gap"] for r in rows)),
        "need_fill": sum(r["need_fill"] for r in rows),
        "inc_cost": r2(sum(r["inc_cost"] for r in rows)),
        "agency_base": r2(sum(r["agency_base"] for r in rows)),
        "t5_shifts": sum(r["tier_shifts"][5] for r in rows),
    }

tot_dem_all = sum(c["dem"] for c in ALL_CELLS)
tot_gap_all = r2(sum(c["gross_gap"] for c in ALL_CELLS))
tot_fill_all = sum(c["need_fill"] for c in ALL_CELLS)
SLOT_STATS = {}
for sl in SLOTS:
    cs = [c for c in ALL_CELLS if c["slot"] == sl]
    dem_s = sum(c["dem"] for c in cs)
    eff_s = r2(sum(c["eff_sup"] for c in cs))
    gap_s = r2(sum(c["gross_gap"] for c in cs))
    fill_s = sum(c["need_fill"] for c in cs)
    tr_s = sum(f["traffic"] for f in FORECAST_SLOTS if f["slot"] == sl)
    SLOT_STATS[sl] = {
        "slot_name": SLOT_NAMES[sl],
        "traffic": tr_s,
        "dem": dem_s,
        "dem_share_pct": r1(dem_s / tot_dem_all * 100),
        "eff_sup": eff_s,
        "gross_gap": gap_s,
        "gap_share_pct": r1(gap_s / tot_gap_all * 100) if tot_gap_all else 0.0,
        "deficit_rate_pct": r1(gap_s / dem_s * 100),
        "need_fill": fill_s,
        "inc_cost": r2(sum(c["inc_cost"] for c in cs)),
    }

TIER_NAMES = {
    1: "Tier 1｜店内跨池借调",
    2: "Tier 2｜内部平价加排",
    3: "Tier 3｜跨店巡回支援",
    4: "Tier 4｜全职1.5x加班",
    5: "Tier 5｜第三方外包代理",
}
TIER_STATS = {}
tot_phys_fill = sum(l["phys_shifts"] for l in DISPATCH_LOG)
tot_inc_cost = r2(sum(l["cost"] for l in DISPATCH_LOG))
tot_agency_base = r2(sum(l["agency_baseline_cost"] for l in DISPATCH_LOG))
tot_savings = r2(tot_agency_base - tot_inc_cost)
for t in range(1, 6):
    ls = [l for l in DISPATCH_LOG if l["tier"] == t]
    ph = sum(l["phys_shifts"] for l in ls)
    ef = r2(sum(l["eff_add"] for l in ls))
    co = r2(sum(l["cost"] for l in ls))
    TIER_STATS[t] = {
        "name": TIER_NAMES[t],
        "phys_shifts": ph,
        "eff_shifts": ef,
        "share_pct": r1(ph / tot_phys_fill * 100) if tot_phys_fill else 0.0,
        "cost_usd": co,
        "cost_cny": r2(co * USD_CNY),
        "avg_unit_usd": r2(co / ph) if ph else 0.0,
    }

OUTSOURCE_WARNINGS = []
STORE_DAY_OUTSOURCE = []
for ds in DAY_STRS:
    for st in STORE_ORDER:
        cs = [c for c in ALL_CELLS if c["store"] == st and c["date"] == ds]
        dem_sd = sum(c["dem"] for c in cs)
        t5_sd = sum(l["phys_shifts"] for l in DISPATCH_LOG if l["store"] == st and l["date"] == ds and l["tier"] == 5)
        ratio = r1(t5_sd / dem_sd * 100) if dem_sd else 0.0
        warn = (t5_sd / dem_sd) > OUTSOURCE_WARN_PCT
        rec = {"date": ds, "wd": DATE_WD[ds], "store": st, "dem": dem_sd, "t5_shifts": t5_sd, "ratio_pct": ratio, "warn": warn}
        STORE_DAY_OUTSOURCE.append(rec)
        if warn:
            OUTSOURCE_WARNINGS.append(rec)

CASHIER_ZERO_GAPS = [
    {"store": c["store"], "date": c["date"], "slot": c["slot"], "dem": c["dem"]}
    for c in ALL_CELLS if c["pool"] == "收银" and c["eff_sup"] == 0 and c["dem"] > 0
]

TIGHT_SLOTS = [
    {"store": c["store"], "date": c["date"], "slot": c["slot"], "pool": c["pool"],
     "dem": c["dem"], "eff_sup": c["eff_sup"], "gross_gap": c["gross_gap"]}
    for c in ALL_CELLS if 0 < c["gross_gap"] <= TIGHT_TOL
]

# ============ 7. Excel 样式助手 ============
HDR_DARK = PatternFill("solid", fgColor="1F4E78")
HDR_WHITE = Font(color="FFFFFF", bold=True, size=10)
TITLE_BLUE = Font(bold=True, size=13, color="1F4E78")
SUB_BLUE = Font(bold=True, size=11, color="1F4E78")
NOTE_GRAY = Font(size=9, color="666666", italic=True)
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP_TOP = Alignment(wrap_text=True, vertical="top")


def put_tbl(ws, start_row, headers, rows, fmts=None, widths=None):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=start_row, column=j, value=h)
        c.fill = HDR_DARK
        c.font = HDR_WHITE
        c.border = THIN
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for i, r in enumerate(rows):
        for j, v in enumerate(r, 1):
            c = ws.cell(row=start_row + 1 + i, column=j, value=v)
            c.border = THIN
            c.alignment = WRAP_TOP
            if fmts and j in fmts:
                c.number_format = fmts[j]
    if widths:
        autowidth(ws, widths)
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(rows)


def add_title_note(ws, title_text, notes, ncol=8):
    write_title(ws, title_text, ncol)
    ws.cell(row=1, column=1).font = TITLE_BLUE
    r = 2
    for n in notes:
        c = ws.cell(row=r, column=1, value=n)
        c.font = NOTE_GRAY
        c.alignment = WRAP_TOP
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncol)
        r += 1
    return r


# ============ 8. 产出附件01~05 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = add_title_note(ws, "附件01 · 门店人力供给规划规则与口径（唯一判定依据）", [
    "品牌主体：棉朵BloomBaby 北美合作门店网络（LA-P01 洛杉矶 / NY-P01 纽约 / SEA-P01 西雅图）。",
    "规划窗口：2026-04-27 至 2026-05-10（共14天双周，含五一春促周末 05-01~05-03 及母亲节预热大周末 05-08~05-10）；基准锁定时间：2026-04-24 09:00 PST。",
    "货币口径：美元 USD 为主核算口径；总部财务折算参考汇率 USD/CNY = 7.10（EUR/CNY=7.80、MXN/CNY=0.41）。",
    "班次时间单元：每日营业 12 小时拆分为 3 个标准 4 小时班次时段：AM早班(10:00-14:00)、PEAK中峰班(14:00-18:00)、PM晚班(18:00-22:00)。1 标准班次 = 4.0 小时，1 标准全职人天 = 8.0 小时 = 2 标准班次。",
])
ws2 = wb.create_sheet("规则明细")
RULES = [
    ("R-01", "规划范围与岗位池", "覆盖 LA-P01、NY-P01、SEA-P01 三家北美合作店在 2026-04-27~05-10 期间（14天×3店×3时段=126个班次网格）的三大独立岗位池：①一线（导购与大件咨询）；②收银（POS结账）；③支持（晨间补货上架、BOPIS自提核销与礼盒预装），合计 378 个供需单元。", "全部门店/岗位池"),
    ("R-02", "一线需求班次测算", "按每店每时段客流独立测算：若当日为活动降额日（五一春促周末 05-01~05-03 及母亲节高峰 05-08~05-10，因婴儿车/安全座椅试推与母亲节礼盒定制拉长单客接待时长），采用「活动降额定额」；其余日期采用「平日定额」。公式：一线需求班次 = max(门店该时段最低保底班次, ceil(时段预估客流 / 适用单班服务定额))。", "一线导购岗"),
    ("R-03", "收银与支持岗口径", "①收银岗：营业时段严禁空岗（最低保底=1班次），若时段预估POS结账笔数 >= 门店双开阈值则需求升为2班次（上限受POS台数=2约束），且上岗人员必须具备 POS认证=是；②支持岗（不按瞬时客流线性算）：早班(AM)每店保底1班次，若当日补货箱数 >= 门店补货加配阈值则加配至2班次；中峰班(PEAK)若当日BOPIS自提单量 >= 门店BOPIS加配阈值则配1班次否则0；晚班(PM)平日0班次，仅当活动降额日=是且当日补货箱数 >= 补货加配阈值时配1班次（闭店盘点与次日预备）。", "收银与支持岗"),
    ("R-04", "全职/兼职折算与缺口分级", "仅「正常可排」状态计入常规有效供给。全职(FT)有效系数=1.00（常规每周<=10班次=40h）；兼职(PT)在「一线」岗位池因大件咨询与连带销售熟练度差异乘以有效供给折算系数 0.80，在「收银」「支持」标准化岗位池系数=1.00。供需差额 = 有效供给 - 需求；毛缺口 = max(0, 需求 - 有效供给)。容差与分档：①收银岗有效供给=0且需求>0直接判「严重缺口」；②差额>=+0.50判「富余」；③-0.20<=差额<+0.50判「平衡」（其中0<缺口<=0.20为紧平衡免补容差，现场吸收不触发新增）；④-1.20<=差额<-0.20判「轻度缺口」；⑤差额<-1.20判「严重缺口」。需补标准班次 = 0(若毛缺口<=0.20) 否则 ceil(毛缺口 - 0.20)。", "供需核算与分级"),
    ("R-05", "5级处置瀑布与约束", "按边际成本从低到高严格顺序处置：①Tier 1 店内跨池同班次借调($0/班)：优先借调同店同时段富余>=1.00且具备跨池/POS资质的在岗员工，严禁借出导致源池缺口；②Tier 2 内部平价加排($80-$104/班)：调用标记「备选加排(平价)」且本周正常排班<10班次的员工，若0.80折算无法严格减少剩余需补班次数(如1.20缺口仅需1个满效班)则留待1.00资源单班覆盖以防多占班次；③Tier 3 跨店巡回支援($125-$133/班含跨店差旅补贴)：区域巡回专员按连续>=2天且每天2个连续班次(AM+PEAK或PEAK+PM)整段派驻同区域门店（美西LA/SEA共用FL-W01/W02，美东NY使用FL-E01），优先覆盖可消弭最高外包成本的多日高峰段；④Tier 4 全职1.5x法定加班($132-$156/班)：调用「备选加班(1.5xOT)」，资深主顾问每周<=2班次(双周<=4班)、其余全职每周<=1班次(双周<=2班)，遵守CA单日>8h及各州周>40h加班规则；⑤Tier 5 第三方零售外包代理($144-$192/班)：兜底剩余实质缺口。单店单日外包班次占该店当日总需求>30%触发服务质量预警。", "缺口处置与成本"),
    ("R-06", "高峰日与时段结构", f"网络高峰日判定门槛（满足其一即判定为高峰日）：当日三店合计预估客流 >= {PEAK_TRAFFIC_THRESH} 人次，或三店合计总需求班次 >= {PEAK_DEM_THRESH} 班次（其中合计客流>={PEAK_S_TRAFFIC_THRESH}为S级核心高峰日，其余高峰日为A级高峰日）。同步按早班(AM)/中峰班(PEAK)/晚班(PM)拆分需求占比、毛缺口占比与缺口率。", "高峰日与时段分析"),
    ("R-07", "不可互抵与防双计原则", "①严禁以平日早班富余或支持岗闲置跨天/跨时段直接净抵消周末中峰/晚班缺口；须分别列示「总毛缺口」与「净差额」；②同一员工同一(日期,时段)不可在多个岗位池或加班中重复排班；③增量成本USD主口径须可与全外包基线成本对比计算节降金额。", "审计与复算要求"),
]
put_tbl(ws2, 1, ["规则编号", "规则名称", "详细口径与计算公式", "适用范围"], RULES, widths=[10, 20, 108, 18])
ws3 = wb.create_sheet("门店基础参数与定额")
ST_ROWS = []
for st in STORE_ORDER:
    c = STORES[st]
    ST_ROWS.append([
        st, c["name"], c["region"], c["sqm"], c["pos_cnt"],
        f"{c['floor']['AM']}/{c['floor']['PEAK']}/{c['floor']['PM']}",
        c["quota_reg"], c["quota_promo"], c["pos_dual_thresh"],
        c["sup_carton_thresh"], c["sup_bopis_thresh"], c["ot_rule"],
    ])
put_tbl(ws3, 1, ["门店代码", "门店名称", "所在区域", "面积(㎡)", "POS台数", "一线保底(AM/PEAK/PM)",
                 "一线平日定额(客/班)", "一线活动定额(客/班)", "收银双开阈值(笔/班)",
                 "支持补货阈值(箱/日)", "支持BOPIS阈值(单/日)", "州加班法规"],
        ST_ROWS, widths=[10, 14, 14, 10, 9, 18, 16, 16, 16, 16, 16, 32])
wb.save(os.path.join(ATT, "附件01_门店人力供给规划规则与口径.xlsx"))

# --- 附件02 ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = add_title_note(ws, "附件02 · 北美门店员工编制与高校期末考可用工时表", [
    f"共纳入棉朵BloomBaby北美3合作店在编员工 {len(EMPLOYEES)} 人（全职 FT {sum(1 for e in EMPLOYEES if e[4]=='FT')} 人 + 本地高校兼职 PT {len(pt_emps)} 人）。",
    f"常规基准：全职按 20 班次/双周（80h）；兼职按表列「常规双周基准可用班次」（{len(pt_emps)}名兼职合计 {pt_base_total} 班次）。",
    "外部冲击：2026-04-30 ~ 05-08 为 UCLA / USC / CalState / NYU / CUNY / Fordham / Pace / UW / SeattleU 等本地高校春季期末考集中周，Sheet3 逐日逐时段明确标示「高校期末考停排」与「备选加排(平价)」状态。",
])
ws2 = wb.create_sheet("员工编制与费率档案")
EMP_ROWS = []
for e in EMPLOYEES:
    eid, name, st, pool, etype, note, posc, cross, rate, base_bi, ot_wk, _ = e
    act_cnt = sum(1 for ds in DAY_STRS for sl in SLOTS if EMP_SCHED[eid][ds][sl] == "正常可排")
    blk_cnt = sum(1 for ds in DAY_STRS for sl in SLOTS if EMP_SCHED[eid][ds][sl] == "高校期末考停排")
    oncall_cnt = sum(1 for ds in DAY_STRS for sl in SLOTS if EMP_SCHED[eid][ds][sl] == "备选加排(平价)")
    eff_f = 1.00 if (etype == "FT" or pool != "一线") else PT_FRONTLINE_FACTOR
    EMP_ROWS.append([
        eid, name, st, pool, etype, note, posc,
        "、".join(cross) if cross else "无",
        rate, eff_f, base_bi, act_cnt, blk_cnt, oncall_cnt, ot_wk * 2,
    ])
put_tbl(ws2, 1, ["员工ID", "姓名", "所属门店", "主岗位池", "用工类型", "高校/排班备注", "POS认证",
                 "可跨支援池", "基本时薪USD", "主岗折算系数", "常规基准班次", "本次正常可排班次",
                 "期末考停排班次", "备选平价加排班次", "双周OT上限(班次)"],
        EMP_ROWS, fmts={9: "$#,##0.00", 10: "0.00"},
        widths=[10, 15, 9, 8, 8, 34, 8, 12, 12, 12, 12, 14, 14, 15, 14])

ws3 = wb.create_sheet("14天逐日可用状态明细")
SCHED_ROWS = []
for e in EMPLOYEES:
    eid, name, st, pool, etype = e[0], e[1], e[2], e[3], e[4]
    for ds in DAY_STRS:
        row_s = EMP_SCHED[eid][ds]
        day_av = sum(1 for sl in SLOTS if row_s[sl] == "正常可排")
        day_blk = sum(1 for sl in SLOTS if row_s[sl] == "高校期末考停排")
        SCHED_ROWS.append([
            eid, name, st, pool, etype, ds, DATE_WD[ds], f"W{DATE_WEEK[ds]}",
            row_s["AM"], row_s["PEAK"], row_s["PM"], day_av, day_blk,
        ])
put_tbl(ws3, 1, ["员工ID", "姓名", "门店", "主岗位池", "类型", "日期", "星期", "周次",
                 "AM(10:00-14:00)", "PEAK(14:00-18:00)", "PM(18:00-22:00)", "当日正常可排数", "当日期末考停排数"],
        SCHED_ROWS, widths=[10, 15, 9, 8, 6, 11, 7, 6, 18, 18, 18, 14, 15])
wb.save(os.path.join(ATT, "附件02_北美门店编制与期末考可用工时表.xlsx"))

# --- 附件03 ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = add_title_note(ws, "附件03 · 14天分店分班次客流与业务量预测（2026-04-27 ~ 05-10）", [
    "预测范围：3家北美合作店 × 14天 = 42个店日；拆分为 3 个 4 小时时段（AM / PEAK / PM），共 126 个班次观测单元。",
    "业务驱动：五一跨境春促周末（05-01~05-03）与母亲节预热大周末（05-08~05-10）期间，BB-1000/BB-1100婴儿车试推、CS-200安全座椅安装及BS-300/CM-50/BS-4P母亲节礼盒定制需求激增，标记为「是否活动降额日=是」。",
    "本表所有字段均为原始预测输入；各岗位池需求班次须严格按附件01 R-02、R-03公式及门店阈值复算。",
])
ws2 = wb.create_sheet("分店日度业务与补货预测")
FD_ROWS = [[f["date"], f["wd"], f"W{f['week']}", f["store"], STORES[f["store"]]["name"],
            f["day_type"], "是" if f["is_promo"] else "否", f["traffic"],
            f"{f['big_ticket_pct']*100:.0f}%", f["cartons"], f["bopis"]]
           for f in FORECAST_DAILY]
put_tbl(ws2, 1, ["日期", "星期", "周次", "门店代码", "门店名称", "活动日型", "是否活动降额日",
                 "全天预估客流", "大件/礼盒咨询占比", "当日补货箱数", "当日BOPIS自提单量"],
        FD_ROWS, widths=[11, 7, 6, 10, 14, 16, 14, 13, 16, 13, 16])

ws3 = wb.create_sheet("分班次客流与结账预测明细")
FS_ROWS = [[f["date"], f["wd"], f"W{f['week']}", f["store"], f["slot"], SLOT_NAMES[f["slot"]],
            "4.0h", f["day_type"], "是" if f["is_promo"] else "否",
            f["traffic"], f["pos_orders"], f["cartons"], f["bopis"]]
           for f in FORECAST_SLOTS]
put_tbl(ws3, 1, ["日期", "星期", "周次", "门店代码", "时段代码", "时段名称", "时段时长",
                 "活动日型", "是否活动降额日", "时段预估客流", "时段预估POS结账笔数", "当日补货箱数", "当日BOPIS单量"],
        FS_ROWS, widths=[11, 7, 6, 10, 9, 18, 9, 16, 14, 13, 18, 13, 14])
wb.save(os.path.join(ATT, "附件03_14天分班次客流与业务量预测.xlsx"))

# --- 附件04 ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = add_title_note(ws, "附件04 · 美区岗位薪酬、跨店巡回资源与第三方外包代理报价（USD）", [
    "主币种：美元 USD（1 标准班次 = 4.0 小时）。总部财务报告可按 USD/CNY = 7.10 折算列示。",
    "法定加班口径：加州(LA-P01)适用单日>8h或单周>40h 1.5x；纽约(NY-P01)与华盛顿州(SEA-P01)适用单周>40h 1.5x。兼职学生周上限<40h（10班次）备选平价加排按1.0x基础时薪计。",
    "处置优先顺序：Tier 1 店内跨池($0) → Tier 2 内部平价加排 → Tier 3 跨店巡回整段派驻 → Tier 4 全职1.5x加班 → Tier 5 第三方零售外包代理。",
])
ws2 = wb.create_sheet("美区岗位时薪与加班参数")
RATE_ROWS = []
for st in STORE_ORDER:
    for p in POOLS:
        ft_rates = sorted({e[8] for e in EMPLOYEES if e[2] == st and e[3] == p and e[4] == "FT"})
        pt_rates = sorted({e[8] for e in EMPLOYEES if e[2] == st and e[3] == p and e[4] == "PT"})
        ftr, ptr = ft_rates[0], pt_rates[0]
        RATE_ROWS.append([
            st, STORES[st]["name"], p, ftr, r2(ftr * 4), r2(ftr * 1.5), r2(ftr * 1.5 * 4),
            ptr, r2(ptr * 4), STORES[st]["agency_rate"][p], r2(STORES[st]["agency_rate"][p] * 4),
        ])
put_tbl(ws2, 1, ["门店代码", "门店名称", "岗位池", "FT时薪USD", "FT平价单班(4h)", "FT加班时薪(1.5x)",
                 "FT加班单班(4h)", "PT时薪USD", "PT单班(4h)", "外包代理时薪USD", "外包代理单班(4h)"],
        RATE_ROWS, fmts={i: "$#,##0.00" for i in range(4, 12)},
        widths=[10, 14, 8, 11, 13, 15, 14, 11, 12, 14, 15])

ws3 = wb.create_sheet("跨店巡回支援资源与费率")
RV_ROWS = [[rv["id"], rv["name"], " / ".join(rv["stores"]), "、".join(rv["pools"]),
            rv["base_rate"], rv["allowance_per_shift"], rv["unit_cost"],
            rv["max_days"], rv["max_days"] * 2,
            "须连续>=2天且每天覆盖2个连续班次(AM+PEAK或PEAK+PM)，两班均须对应实质缺口"]
           for rv in ROVERS]
put_tbl(ws3, 1, ["专员ID", "姓名与归属", "可覆盖门店", "可覆盖岗位池", "基础时薪USD",
                 "跨店津贴/班USD", "综合单班成本USD", "双周上限天数", "双周上限班次", "整段派驻规则"],
        RV_ROWS, fmts={5: "$#,##0.00", 6: "$#,##0.00", 7: "$#,##0.00"},
        widths=[10, 26, 18, 16, 12, 14, 15, 12, 12, 54])

ws4 = wb.create_sheet("第三方外包代理报价与预警")
AG_ROWS = []
for st in STORE_ORDER:
    for p in POOLS:
        ar = STORES[st]["agency_rate"][p]
        AG_ROWS.append([st, STORES[st]["name"], p, ar, r2(ar * 4), "4小时(1标准班)",
                        "须POS上机快筛认证" if p == "收银" else "须完成母婴基础安全培训",
                        "单店单日外包占总需求>30%触发服务质量风险预警"])
put_tbl(ws4, 1, ["门店代码", "门店名称", "岗位池", "外包全包时薪USD", "外包单班成本USD",
                 "最小起订单元", "上岗资质要求", "风控预警阈值"],
        AG_ROWS, fmts={4: "$#,##0.00", 5: "$#,##0.00"},
        widths=[10, 14, 8, 15, 15, 14, 24, 38])
wb.save(os.path.join(ATT, "附件04_美区薪酬费率与跨店外包报价.xlsx"))

# --- 附件05 ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "任务单"
write_title(ws, "附件05 · 北美门店人力供给规划任务单与验收标准", 6)
ws.cell(row=1, column=1).font = TITLE_BLUE
TASK_ITEMS = [
    ("任务背景", "2026年春季母婴换季与母亲节预热双周（2026-04-27~05-10，14天）即将到来，叠加五一跨境春促周末（05-01~05-03）与母亲节大周末（05-08~05-10），同时北美本地高校春季期末考（04-30~05-08）导致棉朵BloomBaby洛杉矶(LA-P01)、纽约(NY-P01)、西雅图(SEA-P01)三家合作店兼职供给大幅收缩。须在2026-04-24 09:00 PST前完成全周期人力供给盘点、缺口判定与USD增补方案制定。"),
    ("规划目标", "①按R-02/R-03测算126个时段的一线/收银/支持三池需求班次；②按R-04与附件02明细折算全职/兼职有效供给并量化期末考冲击；③按门店×日期×时段×岗位池判定缺口（严禁跨时段/池互抵），识别收银断档与紧平衡容差；④按R-05五级瀑布制定成本最优增补方案并核算USD成本与全外包节降；⑤按R-06识别高峰日、分析早/中峰/晚时段结构并输出外包>30%预警。"),
    ("输入附件", "附件01_门店人力供给规划规则与口径.xlsx；附件02_北美门店编制与期末考可用工时表.xlsx；附件03_14天分班次客流与业务量预测.xlsx；附件04_美区薪酬费率与跨店外包报价.xlsx；附件05_任务单与验收标准.xlsx。"),
    ("交付物要求", "deliverables/北美门店人力供给规划表.xlsx，须含6个Sheet：汇总指标 / 门店与岗位池汇总 / 高峰日与时段结构分析 / 分池供需与缺口明细 / 处置方案与成本明细 / 期末考冲击与风险预警。"),
    ("核心口径约束", "主币种USD（可附USD/CNY=7.10汇总折算）；1班次=4.0h；兼职一线有效折算系数=0.80，收银/支持=1.00；紧平衡免补容差<=0.20班次；需补标准班次=ceil(毛缺口-0.20)；不得以平日/富余池冲抵高峰毛缺口；所有数字须由附件独立复算。"),
]
rr = 3
for k, v in TASK_ITEMS:
    c1 = ws.cell(row=rr, column=1, value=k)
    c1.font = SUB_BLUE
    c1.alignment = WRAP_TOP
    c2 = ws.cell(row=rr, column=2, value=v)
    c2.alignment = WRAP_TOP
    ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=6)
    rr += 1
autowidth(ws, [16, 26, 26, 26, 26, 26])

ws2 = wb.create_sheet("验收标准")
ACC = [
    ["AC-01", "一线需求测算", "严格依据附件03客流及附件01 R-02（平日定额 vs 活动降额日定额、最低保底）逐时段复算一线需求班次"],
    ["AC-02", "收银与支持口径", "收银按营业不断档>=1及双开阈值判定；支持按AM补货箱数/PEAK BOPIS/PM活动补货判定，不套用客流公式"],
    ["AC-03", "FT/PT供给折算", "仅计「正常可排」；一线PT×0.80、收银及支持PT×1.00、FT×1.00；显式量化高校期末考导致的兼职供给降幅"],
    ["AC-04", "分池缺口与不容差", "378个(店-日-时段-池)单元独立判级，严禁总量互抵；<=0.20紧平衡免补、>0.20计需补班次；显式标出收银0岗断档"],
    ["AC-05", "5级处置与成本", "严格按T1跨池($0)→T2内部平价→T3跨店整段巡回→T4全职1.5xOT→T5外包执行，核对员工不重排、OT上限与全外包节降"],
    ["AC-06", "高峰日与时段结构", f"按客流>={PEAK_TRAFFIC_THRESH}或总需求>={PEAK_DEM_THRESH}识别全部高峰日；完整拆分AM/PEAK/PM需求占比、毛缺口占比与缺口率"],
    ["AC-07", "风险预警与可执行性", "核查单店单日外包占比>30%预警日及接近OT上限人员，并给出考期缓冲与招聘前置建议"],
    ["AC-08", "全链路数字一致性", "交付物6个Sheet及汇报摘要的全部数字与附件01~04复算100%一致，USD主口径清晰（附7.10折算参考）"],
]
put_tbl(ws2, 1, ["编号", "验收维度", "验收标准"], ACC, widths=[10, 20, 96])

ws3 = wb.create_sheet("规则阈值与公式速查")
REF_ROWS = [
    ["时间单元", "1标准班次 = 4.0h；1标准全职人天 = 8.0h = 2标准班次；AM(10-14) / PEAK(14-18) / PM(18-22)", "R-01"],
    ["一线需求公式", "max(时段最低保底, ceil(时段预估客流 / (活动降额定额 if 活动降额日=='是' else 平日定额)))", "R-02"],
    ["收银需求公式", "min(POS台数, 2 if 时段预估POS结账笔数 >= 收银双开阈值 else 1)；须POS认证=是", "R-03"],
    ["支持需求公式", "AM: 2 if 补货箱数>=补货阈值 else 1; PEAK: 1 if BOPIS>=BOPIS阈值 else 0; PM: 1 if (活动降额日=='是' and 补货箱数>=补货阈值) else 0", "R-03"],
    ["有效供给折算", "全职=1.00；兼职一线=0.80，兼职收银/支持=1.00；仅统计「正常可排」状态", "R-04"],
    ["缺口分级与免补", "富余(差额>=0.50) / 平衡(-0.20<=差额<0.50,免补) / 轻度缺口(-1.20<=差额<-0.20) / 严重缺口(差额<-1.20或收银0岗)", "R-04"],
    ["需补标准班次数", "0 (若毛缺口<=0.20) 否则 ceil(毛缺口 - 0.20)", "R-04"],
    ["处置瀑布顺序", "Tier1店内跨池($0) → Tier2内部平价加排 → Tier3跨店巡回(连续>=2天×2班) → Tier4 FT 1.5xOT(资深周<=2班/其余<=1班) → Tier5外包代理", "R-05"],
    ["高峰日与预警", f"高峰日: 三店合计客流>={PEAK_TRAFFIC_THRESH} 或 总需求>={PEAK_DEM_THRESH}班(S级>={PEAK_S_TRAFFIC_THRESH}); 外包预警: 单店单日外包/需求 > 30%; 汇率 USD/CNY=7.10", "R-06/R-07"],
]
put_tbl(ws3, 1, ["项目", "权威公式 / 阈值口径", "规则引用"], REF_ROWS, widths=[20, 92, 12])
wb.save(os.path.join(ATT, "附件05_任务单与验收标准.xlsx"))

# ============ 9. 产出交付物 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "汇总指标"
r = add_title_note(ws, f"北美门店人力供给规划表 · 汇总指标（2026-04-27 ~ 05-10，USD主口径）", [
    "品牌：棉朵BloomBaby | 门店：LA-P01 洛杉矶 / NY-P01 纽约 / SEA-P01 西雅图 | 基准时间：2026-04-24 09:00 PST",
    "汇率基准：USD/CNY = 7.10（仅汇总参考折算）。所有需求、供给、缺口、成本均由附件01~04明细复算。",
], ncol=4)
tot_ft_all = sum(c["ft_sup"] for c in ALL_CELLS)
tot_pt_raw_all = sum(c["pt_raw_sup"] for c in ALL_CELLS)
tot_eff_all = r2(sum(c["eff_sup"] for c in ALL_CELLS))
tot_net_all = r2(tot_eff_all - tot_dem_all)
tot_traffic_all = sum(f["traffic"] for f in FORECAST_DAILY)
KPI_ROWS = [
    ["规划网格规模", "3店 × 14天 × 3时段 × 3岗位池 = 378单元", f"126班次时段；{len(EMPLOYEES)}名在编员工({sum(1 for e in EMPLOYEES if e[4]=='FT')} FT + {len(pt_emps)} PT) + {len(ROVERS)}名巡回专员"],
    ["14天总预估客流", f"{tot_traffic_all:,} 人次", f"高峰日({len(peak_days)}天)客流占 {r1(sum(d['traffic'] for d in peak_days)/tot_traffic_all*100):.1f}%"],
    ["总需求班次（4h/班）", f"{tot_dem_all} 班次", f"一线 {sum(c['dem'] for c in ALL_CELLS if c['pool']=='一线')} / 收银 {sum(c['dem'] for c in ALL_CELLS if c['pool']=='收银')} / 支持 {sum(c['dem'] for c in ALL_CELLS if c['pool']=='支持')}"],
    ["常规物理可用班次", f"{tot_ft_all + tot_pt_raw_all} 班次", f"全职 {tot_ft_all} 班 + 兼职 {tot_pt_raw_all} 班（未折算前）"],
    ["常规有效供给（折算后）", f"{tot_eff_all:.2f} 有效班次", f"兼职一线×0.80折算损失 {r2(tot_pt_raw_all + tot_ft_all - tot_eff_all):.2f} 班；净差额 {tot_net_all:+.2f} 班"],
    ["高校期末考PT供给冲击", f"{pt_base_total} → {pt_actual_total} 班次 (-{r1((pt_base_total-pt_actual_total)/pt_base_total*100):.1f}%)", f"期末考停排 {pt_exam_blocked} 班次；另有备选平价加排 {pt_oncall_avail} 班次可用"],
    ["总毛缺口（不可互抵）", f"{tot_gap_all:.2f} 有效班次", f"涉及实质缺口需补班次 {tot_fill_all} 班（已剔除 {len(TIGHT_SLOTS)} 个<=0.20紧平衡免补单元）"],
    ["缺口状态分布(378单元)", f"富余{sum(1 for c in ALL_CELLS if c['gap_lvl']=='富余')} / 平衡{sum(1 for c in ALL_CELLS if c['gap_lvl']=='平衡')} / 轻度{sum(1 for c in ALL_CELLS if c['gap_lvl']=='轻度缺口')} / 严重{sum(1 for c in ALL_CELLS if c['gap_lvl']=='严重缺口')}", f"含收银0人断档 {len(CASHIER_ZERO_GAPS)} 处；剩余未覆盖缺口 0"],
    ["处置总增量成本（USD）", f"${tot_inc_cost:,.2f}", f"折合人民币约 ¥{tot_inc_cost*USD_CNY:,.2f}（@7.10）；总增补物理班次 {tot_phys_fill} 班"],
    ["全外包基线成本 vs 节降", f"基线 ${tot_agency_base:,.2f} → 节降 ${tot_savings:,.2f} ({r1(tot_savings/tot_agency_base*100):.1f}%)", "5级成本优先瀑布对比全部采用Tier 5第三方外包节省金额"],
    ["5级处置结构（物理班次）", f"T1:{TIER_STATS[1]['phys_shifts']} / T2:{TIER_STATS[2]['phys_shifts']} / T3:{TIER_STATS[3]['phys_shifts']} / T4:{TIER_STATS[4]['phys_shifts']} / T5:{TIER_STATS[5]['phys_shifts']}", f"T1跨池$0占比 {TIER_STATS[1]['share_pct']:.1f}%，T5外包占比 {TIER_STATS[5]['share_pct']:.1f}%"],
    ["高峰日与时段结构", f"高峰日 {len(peak_days)} 天（S级{sum(1 for d in peak_days if d['peak_grade']=='S级高峰')}/A级{sum(1 for d in peak_days if d['peak_grade']=='A级高峰')}）", f"PEAK中峰段占需求 {SLOT_STATS['PEAK']['dem_share_pct']:.1f}%、占总毛缺口 {SLOT_STATS['PEAK']['gap_share_pct']:.1f}%"],
    ["外包占比超30%预警", f"{len(OUTSOURCE_WARNINGS)} 个店日", "；".join(f"{w['date']} {w['store']}({w['ratio_pct']}%)" for w in OUTSOURCE_WARNINGS) or "无"],
]
put_tbl(ws, r + 1, ["核心指标", "数值 / 结论", "口径拆解与说明"], KPI_ROWS, widths=[26, 40, 68])

ws = wb.create_sheet("门店与岗位池汇总")
r = add_title_note(ws, "门店 × 岗位池供需与增补成本汇总（USD）", [
    "注：严禁跨日/跨时段互抵，「总毛缺口」为所有缺口单元加总，「净差额」仅供与总量假象对照。",
], ncol=14)
SP_ROWS = []
for row in STORE_POOL_STATS:
    tc = row["tier_shifts"]
    SP_ROWS.append([
        row["store"], STORES[row["store"]]["name"], row["pool"],
        row["dem"], row["ft_sup"], row["pt_raw_sup"], row["eff_sup"],
        row["net_diff"], row["gross_gap"], row["need_fill"],
        tc[1], tc[2], tc[3], tc[4], tc[5], row["inc_cost"], row["agency_base"], r2(row["agency_base"] - row["inc_cost"]),
    ])
SP_ROWS.append([
    "TOTAL", "三店合计", "全岗位池",
    tot_dem_all, tot_ft_all, tot_pt_raw_all, tot_eff_all, tot_net_all, tot_gap_all, tot_fill_all,
    TIER_STATS[1]["phys_shifts"], TIER_STATS[2]["phys_shifts"], TIER_STATS[3]["phys_shifts"],
    TIER_STATS[4]["phys_shifts"], TIER_STATS[5]["phys_shifts"],
    tot_inc_cost, tot_agency_base, tot_savings,
])
put_tbl(ws, r + 1, ["门店", "门店名称", "岗位池", "需求班次", "FT班次", "PT原始班", "有效供给", "净差额",
                    "毛缺口", "需补班次", "T1跨池", "T2加排", "T3巡回", "T4加班", "T5外包",
                    "增量成本USD", "全外包基线USD", "优化节降USD"],
        SP_ROWS, fmts={7: "0.00", 8: "+0.00;-0.00;0.00", 9: "0.00", 16: "$#,##0.00", 17: "$#,##0.00", 18: "$#,##0.00"},
        widths=[9, 13, 8, 9, 8, 9, 9, 9, 9, 9, 8, 8, 8, 8, 8, 13, 14, 13])

ws = wb.create_sheet("高峰日与时段结构分析")
r = add_title_note(ws, "14天高峰日识别与早/中峰/晚时段结构分析", [
    f"高峰日判定（R-06）：三店合计预估客流 >= {PEAK_TRAFFIC_THRESH} 人次 或 总需求班次 >= {PEAK_DEM_THRESH} 班次（>={PEAK_S_TRAFFIC_THRESH}人次为S级高峰）。",
], ncol=12)
DAY_ROWS = [[d["date"], d["wd"], f"W{d['week']}", d["day_type"], d["traffic"], d["dem"], d["eff_sup"],
             d["net_diff"], d["gross_gap"], d["need_fill"], "是" if d["is_peak"] else "否", d["peak_grade"], d["inc_cost"]]
            for d in DAILY_STATS]
rr_next = put_tbl(ws, r + 1, ["日期", "星期", "周次", "活动日型", "三店客流", "总需求班次", "常规有效供给",
                              "净差额", "总毛缺口", "需补班次", "是否高峰日", "高峰等级", "增量成本USD"],
                  DAY_ROWS, fmts={7: "0.00", 8: "+0.00;-0.00;0.00", 9: "0.00", 13: "$#,##0.00"},
                  widths=[11, 7, 6, 15, 10, 11, 12, 9, 10, 9, 11, 11, 13])
ws.cell(row=rr_next + 1, column=1, value="分时段结构分析（早班 AM / 中峰班 PEAK / 晚班 PM）").font = SUB_BLUE
SL_ROWS = []
for sl in SLOTS:
    s = SLOT_STATS[sl]
    SL_ROWS.append([sl, s["slot_name"], s["traffic"], s["dem"], f"{s['dem_share_pct']:.1f}%",
                    s["eff_sup"], s["gross_gap"], f"{s['gap_share_pct']:.1f}%",
                    f"{s['deficit_rate_pct']:.1f}%", s["need_fill"], s["inc_cost"]])
SL_ROWS.append(["合计", "全天12小时", tot_traffic_all, tot_dem_all, "100.0%", tot_eff_all,
                tot_gap_all, "100.0%", f"{r1(tot_gap_all/tot_dem_all*100):.1f}%", tot_fill_all, tot_inc_cost])
put_tbl(ws, rr_next + 2, ["时段代码", "时段名称", "总客流", "需求班次", "需求占比", "有效供给",
                          "毛缺口", "缺口占比", "时段缺口率", "需补班次", "增量成本USD"],
        SL_ROWS, fmts={6: "0.00", 7: "0.00", 11: "$#,##0.00"},
        widths=[10, 18, 10, 10, 10, 10, 10, 10, 11, 10, 13])

ws = wb.create_sheet("分池供需与缺口明细")
r = add_title_note(ws, "378个(日期×门店×时段×岗位池)供需与缺口明细", [
    "全量逐单元可复算底表。紧平衡(0<毛缺口<=0.20)无需补充，实际需补班次=ceil(毛缺口-0.20)。处置后有效供给均满足 >= 需求-0.20。",
], ncol=16)
DET_ROWS = []
for c in ALL_CELLS:
    DET_ROWS.append([
        c["date"], c["wd"], f"W{c['week']}", c["store"], c["slot"], c["pool"], c["day_type"],
        c["traffic"], c["pos_orders"], c["cartons"], c["bopis"],
        c["dem"], c["ft_sup"], c["pt_raw_sup"], c["eff_sup"], c["diff"],
        c["gross_gap"], c["gap_lvl"], c["need_fill"],
        "；".join(c["fills"]) if c["fills"] else "—",
        c["post_eff_sup"], c["rem_gap"], c["inc_cost"],
    ])
put_tbl(ws, r + 1, ["日期", "星期", "周次", "门店", "时段", "岗位池", "日型",
                    "客流", "结账笔数", "补货箱", "BOPIS",
                    "需求班次", "FT供给", "PT原始", "有效供给", "供需差额",
                    "毛缺口", "缺口状态", "需补班次", "处置与借调明细",
                    "处置后供给", "剩余缺口", "增量成本USD"],
        DET_ROWS, fmts={15: "0.00", 16: "+0.00;-0.00;0.00", 17: "0.00", 21: "0.00", 22: "0.00", 23: "$#,##0.00"},
        widths=[11, 6, 5, 8, 7, 7, 14, 7, 9, 7, 7, 9, 8, 8, 9, 9, 8, 10, 9, 36, 10, 9, 12])

ws = wb.create_sheet("处置方案与成本明细")
r = add_title_note(ws, "5级处置瀑布执行明细与成本核算（USD）", [
    "按 Tier 1($0) → Tier 2(内部平价) → Tier 3(跨店巡回) → Tier 4(全职1.5xOT) → Tier 5(外包代理) 严格顺序记录每笔增补事件。",
], ncol=14)
TIER_SUM_ROWS = [[TIER_STATS[t]["name"], TIER_STATS[t]["phys_shifts"], TIER_STATS[t]["eff_shifts"],
                  f"{TIER_STATS[t]['share_pct']:.1f}%", TIER_STATS[t]["avg_unit_usd"],
                  TIER_STATS[t]["cost_usd"], TIER_STATS[t]["cost_cny"]]
                 for t in range(1, 6)]
TIER_SUM_ROWS.append(["合计", tot_phys_fill, r2(sum(TIER_STATS[t]["eff_shifts"] for t in range(1, 6))),
                      "100.0%", r2(tot_inc_cost / tot_phys_fill) if tot_phys_fill else 0.0, tot_inc_cost, r2(tot_inc_cost * USD_CNY)])
rr_next = put_tbl(ws, r + 1, ["处置层级", "增补物理班次", "新增有效班次", "班次占比", "均单班成本USD", "总增量成本USD", "折合CNY(@7.10)"],
                  TIER_SUM_ROWS, fmts={3: "0.00", 5: "$#,##0.00", 6: "$#,##0.00", 7: "¥#,##0.00"},
                  widths=[24, 14, 14, 10, 15, 15, 16])

ws.cell(row=rr_next + 1, column=1, value=f"逐笔处置指令清单（共 {len(DISPATCH_LOG)} 笔事件）").font = SUB_BLUE
LOG_ROWS = [[l["date"], l["wd"], l["store"], l["slot"], l["pool"], l["tier_name"],
             l["res_id"], l["res_desc"], l["phys_shifts"], l["eff_add"],
             l["unit_cost"], l["cost"], l["agency_baseline_cost"], l["savings"], l["note"]]
            for l in DISPATCH_LOG]
put_tbl(ws, rr_next + 2, ["日期", "星期", "门店", "时段", "岗位池", "处置层级",
                          "指派资源ID", "指派资源说明", "物理班次", "折算有效班",
                          "单班成本USD", "小计成本USD", "全外包基线USD", "成本节降USD", "调度备注"],
        LOG_ROWS, fmts={10: "0.00", 11: "$#,##0.00", 12: "$#,##0.00", 13: "$#,##0.00", 14: "$#,##0.00"},
        widths=[11, 6, 8, 7, 7, 22, 11, 26, 9, 10, 12, 12, 13, 12, 34])

ws = wb.create_sheet("期末考冲击与风险预警")
r = add_title_note(ws, "高校期末考兼职冲击、外包占比预警与管理建议", [
    "量化评估 UCLA/USC/NYU/CUNY/UW 期末考窗口（04-30~05-08）对三店兼职供给的冲击，以及外包>30%高风险店日、全职OT满额人员预警。",
], ncol=8)
PT_ST_ROWS = [[st, STORES[st]["name"], pt_by_store[st]["pt_headcount"],
               pt_by_store[st]["base_shifts"], pt_by_store[st]["actual_shifts"],
               pt_by_store[st]["exam_blocked_shifts"], f"-{pt_by_store[st]['drop_pct']:.1f}%",
               pt_by_store[st]["oncall_shifts"]]
              for st in STORE_ORDER]
PT_ST_ROWS.append(["合计", "北美三合作店", len(pt_emps), pt_base_total, pt_actual_total,
                   pt_exam_blocked, f"-{r1((pt_base_total-pt_actual_total)/pt_base_total*100):.1f}%", pt_oncall_avail])
rr_next = put_tbl(ws, r + 1, ["门店", "门店名称", "PT人数", "常规基准PT班", "本次正常可排",
                              "期末考停排班", "可用班次降幅", "备选平价加排"],
                  PT_ST_ROWS, widths=[10, 15, 8, 13, 13, 13, 13, 13])

ws.cell(row=rr_next + 1, column=1, value="单店单日外包代理占比监控（预警阈值 > 30%）").font = SUB_BLUE
WARN_ROWS = [[w["date"], w["wd"], w["store"], STORES[w["store"]]["name"],
              w["dem"], w["t5_shifts"], f"{w['ratio_pct']:.1f}%",
              "超30%质量风险预警：建议提前2周锁定大促代理固定班组并配1对1老带新" if w["warn"] else "可控(<=30%)"]
             for w in STORE_DAY_OUTSOURCE if w["t5_shifts"] > 0]
rr_next2 = put_tbl(ws, rr_next + 2, ["日期", "星期", "门店", "门店名称", "当日总需求", "外包班次", "外包占比", "风控状态与举措"],
                   WARN_ROWS, widths=[11, 6, 8, 14, 11, 10, 10, 56])

ws.cell(row=rr_next2 + 1, column=1, value="全职加班负荷与收银0人断档处置复核").font = SUB_BLUE
OT_ROWS = []
for e in EMPLOYEES:
    if e[4] == "FT":
        eid = e[0]
        w1o = EMP_WEEK_OT[(eid, 1)]
        w2o = EMP_WEEK_OT[(eid, 2)]
        if w1o + w2o > 0:
            OT_ROWS.append([eid, e[1], e[2], e[3], w1o, w2o, w1o + w2o, e[10] * 2,
                            "双周OT达上限" if (w1o + w2o) >= e[10] * 2 else "未满额"])
put_tbl(ws, rr_next2 + 2, ["员工ID", "姓名", "门店", "岗位池", "W1加班", "W2加班", "双周合计OT", "双周上限", "负荷状态"],
        OT_ROWS, widths=[10, 16, 9, 8, 8, 8, 11, 9, 14])

wb.save(os.path.join(DEL, "北美门店人力供给规划表.xlsx"))


# ============ 10. 写入 tmp/stats.json ============
stats = {
    "scenario": {
        "brand": "棉朵BloomBaby",
        "region": "北美合作门店网络（LA-P01 / NY-P01 / SEA-P01）",
        "window": "2026-04-27 ~ 2026-05-10",
        "days": 14,
        "base_time": "2026-04-24 09:00 PST",
        "currency": "USD",
        "usd_cny": USD_CNY,
        "shift_hours": SHIFT_HOURS,
        "pt_frontline_factor": PT_FRONTLINE_FACTOR,
        "tight_tol": TIGHT_TOL,
    },
    "workforce": {
        "total_store_staff": len(EMPLOYEES),
        "ft_count": sum(1 for e in EMPLOYEES if e[4] == "FT"),
        "pt_count": len(pt_emps),
        "rovers_count": len(ROVERS),
        "pt_base_shifts": pt_base_total,
        "pt_actual_shifts": pt_actual_total,
        "pt_exam_blocked_shifts": pt_exam_blocked,
        "pt_oncall_shifts": pt_oncall_avail,
        "pt_drop_pct": r1((pt_base_total - pt_actual_total) / pt_base_total * 100),
        "pt_by_store": pt_by_store,
    },
    "totals": {
        "grid_cells": len(ALL_CELLS),
        "slot_cells": len(FORECAST_SLOTS),
        "total_traffic": tot_traffic_all,
        "total_demand_shifts": tot_dem_all,
        "demand_by_pool": {p: sum(c["dem"] for c in ALL_CELLS if c["pool"] == p) for p in POOLS},
        "total_ft_shifts": tot_ft_all,
        "total_pt_raw_shifts": tot_pt_raw_all,
        "total_eff_supply": tot_eff_all,
        "eff_supply_by_pool": {p: r2(sum(c["eff_sup"] for c in ALL_CELLS if c["pool"] == p)) for p in POOLS},
        "net_balance": tot_net_all,
        "total_gross_gap": tot_gap_all,
        "gross_gap_by_pool": {p: r2(sum(c["gross_gap"] for c in ALL_CELLS if c["pool"] == p)) for p in POOLS},
        "total_need_fill_shifts": tot_fill_all,
        "total_phys_fill_shifts": tot_phys_fill,
        "uncovered_count": len(uncovered),
        "inc_cost_usd": tot_inc_cost,
        "inc_cost_cny": r2(tot_inc_cost * USD_CNY),
        "agency_baseline_usd": tot_agency_base,
        "savings_usd": tot_savings,
        "savings_pct": r1(tot_savings / tot_agency_base * 100) if tot_agency_base else 0.0,
    },
    "gap_levels": {
        lvl: sum(1 for c in ALL_CELLS if c["gap_lvl"] == lvl)
        for lvl in ["富余", "平衡", "轻度缺口", "严重缺口"]
    },
    "tight_slots_count": len(TIGHT_SLOTS),
    "tight_slots_sample": TIGHT_SLOTS[:8],
    "cashier_zero_gaps_count": len(CASHIER_ZERO_GAPS),
    "cashier_zero_gaps": CASHIER_ZERO_GAPS,
    "store_totals": STORE_TOTALS,
    "store_pool_stats": STORE_POOL_STATS,
    "tier_stats": {f"T{t}": TIER_STATS[t] for t in range(1, 6)},
    "rover_usage": {
        rv["id"]: {
            "days": sorted(ROVER_USED_DAYS[rv["id"]]),
            "shifts": len(ROVER_USED_DAYS[rv["id"]]) * 2,
            "cost_usd": r2(len(ROVER_USED_DAYS[rv["id"]]) * 2 * rv["unit_cost"]),
        }
        for rv in ROVERS
    },
    "peak_days": {
        "count": len(peak_days),
        "s_grade_count": sum(1 for d in peak_days if d["peak_grade"] == "S级高峰"),
        "a_grade_count": sum(1 for d in peak_days if d["peak_grade"] == "A级高峰"),
        "dates": [d["date"] for d in peak_days],
        "peak_traffic": sum(d["traffic"] for d in peak_days),
        "peak_traffic_share_pct": r1(sum(d["traffic"] for d in peak_days) / tot_traffic_all * 100),
        "peak_dem": sum(d["dem"] for d in peak_days),
        "peak_dem_share_pct": r1(sum(d["dem"] for d in peak_days) / tot_dem_all * 100),
        "peak_gross_gap": r2(sum(d["gross_gap"] for d in peak_days)),
        "peak_gap_share_pct": r1(sum(d["gross_gap"] for d in peak_days) / tot_gap_all * 100),
        "top_day": max(DAILY_STATS, key=lambda x: x["traffic"]),
        "daily_list": DAILY_STATS,
    },
    "slot_structure": SLOT_STATS,
    "outsource_warnings_count": len(OUTSOURCE_WARNINGS),
    "outsource_warnings": OUTSOURCE_WARNINGS,
    "dispatch_events_count": len(DISPATCH_LOG),
}

with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("KEY:", json.dumps({
    "traffic": tot_traffic_all,
    "dem": tot_dem_all,
    "eff_sup": tot_eff_all,
    "net": tot_net_all,
    "gross_gap": tot_gap_all,
    "need_fill": tot_fill_all,
    "phys_fill": tot_phys_fill,
    "pt_base->act": f"{pt_base_total}->{pt_actual_total} (-{stats['workforce']['pt_drop_pct']}%)",
    "tiers": {t: TIER_STATS[t]["phys_shifts"] for t in range(1, 6)},
    "inc_cost_usd": tot_inc_cost,
    "agency_base_usd": tot_agency_base,
    "savings_usd": tot_savings,
    "peak_days": [d["date"] for d in peak_days],
    "peak_grades": {g: sum(1 for d in peak_days if d["peak_grade"]==g) for g in ("S级高峰", "A级高峰")},
    "slot_gap_shares": {sl: SLOT_STATS[sl]["gap_share_pct"] for sl in SLOTS},
    "outsource_warns": [(w["date"], w["store"], w["ratio_pct"]) for w in OUTSOURCE_WARNINGS],
    "tight_slots": len(TIGHT_SLOTS),
    "cashier_zero": len(CASHIER_ZERO_GAPS),
}, ensure_ascii=False, indent=1))
