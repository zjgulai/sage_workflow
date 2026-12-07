#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037546001534774 门店排班与工时工作流 > 核验员工可用时段（P1，meta_hit=true）
场景：棉朵BloomBaby 2026年货节前置筹备周（2026-01-19 ~ 2026-01-25，5店×7天×3班=105槽，52名员工）。
差异化：年货节前置筹备周，含10名寒假兼职认证与年龄/晚班前置约束 + 国内老员工年假分批返乡冲击导致的结构性覆盖缺口核验（与T1黑五感恩节周完全区分）。
输入：
  附件01_可用时段核验规则与参数.xlsx
  附件02_员工可用时段申报明细.xlsx
  附件03_门店需求与105班次槽位.xlsx
  附件04_员工主档与前置约束台账.xlsx
  附件05_任务单与核验标准.xlsx
产出：
  deliverables/员工可用时段核验报告.xlsx（7个Sheet）
  tmp/stats.json（全量统计真实重算产出）
"""
import json
import os
import re
import sys
from datetime import datetime, timedelta

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from xlsx_common import autowidth, pct, write_title

TID = "7709037546001534774"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

# ============ 0. 基础参数与规则常量 ============
BENCHMARK_TIME = "2026-01-13 09:00"
CUTOFF_TIME = "2026-01-12 18:00"
USD_CNY = 7.10

STORES = [
    ("SH-S01", "上海直营旗舰店", "国内直营", "CNY", "UTC+8", "09:00-22:00"),
    ("CD-S01", "成都直营旗舰店", "国内直营", "CNY", "UTC+8", "09:00-22:00"),
    ("LA-P01", "洛杉矶合作店", "北美合作", "USD", "UTC-8 (PST)", "09:00-22:00"),
    ("NY-P01", "纽约合作店", "北美合作", "USD", "UTC-5 (EST)", "09:00-22:00"),
    ("SEA-P01", "西雅图合作店", "北美合作", "USD", "UTC-8 (PST)", "09:00-22:00"),
]
STORE_MAP = {s[0]: s for s in STORES}
DOMESTIC_STORES = {"SH-S01", "CD-S01"}

DATES = ["2026-01-19", "2026-01-20", "2026-01-21", "2026-01-22", "2026-01-23", "2026-01-24", "2026-01-25"]
WD_NAMES = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]
PEAK_DATES = {"2026-01-23", "2026-01-24", "2026-01-25"}  # 年货节前置周末筹备峰值

SHIFTS = [
    ("M", "早班", "09:00", "14:00", 540, 840, 5.0),
    ("A", "中班", "13:00", "18:00", 780, 1080, 5.0),
    ("E", "晚班", "17:00", "22:00", 1020, 1320, 5.0),
]
SHIFT_MAP = {s[0]: s for s in SHIFTS}

MIN_WINDOW_MIN = 180   # W3: 最小有效连续可用窗口 >= 3.0小时 (180分钟)
OPEN_MIN = 480         # W4: 最早可接收申报边界 08:00
CLOSE_MIN = 1350       # W4: 最晚可接收申报边界 22:30
MINOR_AGE = 18         # W5/C4: 未成年工(<18岁)禁止晚班(17:00-22:00)

# ============ 1. 52名员工主档与前置约束台账（附件04） ============
# (emp_id, name, store, emp_type, age, seniority, skill, cert_status, cert_date, max_wk_h, hourly_rate, note)
EMPLOYEES = [
    # --- SH-S01 上海直营旗舰店 (12人: 6全职[4资深+2常规] + 2常态兼职 + 4寒假兼职) ---
    ("E-001", "陈志远", "SH-S01", "全职", 34, "资深老员工", "店助/全能带班", "已通过", "2024-03-01", 40, 42.0, "第一批年假返乡01-19~01-22"),
    ("E-002", "林婉清", "SH-S01", "全职", 31, "资深老员工", "资深育儿顾问", "已通过", "2024-05-12", 40, 38.0, "第二批年假返乡01-22~01-25"),
    ("E-003", "王建华", "SH-S01", "全职", 36, "资深老员工", "资深收银/核销", "已通过", "2023-11-20", 40, 38.0, "全周提前返乡01-19~01-25"),
    ("E-004", "张敏仪", "SH-S01", "全职", 29, "资深老员工", "O2O打包/大件导购", "已通过", "2024-06-18", 40, 36.0, "第二批年假返乡01-23~01-25"),
    ("E-005", "李思哲", "SH-S01", "全职", 26, "常规员工", "导购/理货", "已通过", "2025-04-10", 40, 32.0, "常规留守(周休2天)"),
    ("E-006", "赵晓雯", "SH-S01", "全职", 25, "常规员工", "收银/打包", "已通过", "2025-05-20", 40, 32.0, "部分申报(缺报01-25)"),
    ("E-007", "周明辉", "SH-S01", "常态兼职", 24, "常规员工", "理货/O2O打包", "已通过", "2025-07-01", 24, 28.0, "未提交可用时段申报"),
    ("E-008", "吴佳妮", "SH-S01", "常态兼职", 23, "常规员工", "导购/收银", "已通过", "2025-08-15", 24, 28.0, "含W1起止倒挂无效窗口"),
    ("E-009", "孙宇轩", "SH-S01", "寒假兼职", 19, "新进寒假兼职", "年货礼盒理货/引导", "已通过", "2026-01-08", 28, 25.0, "已认证成年寒假兼职"),
    ("E-010", "钱思琪", "SH-S01", "寒假兼职", 17, "新进寒假兼职", "礼盒装袋/引导", "已通过", "2026-01-08", 24, 24.0, "未成年工(<18岁)禁排晚班"),
    ("E-011", "冯子昂", "SH-S01", "寒假兼职", 20, "新进寒假兼职", "理货/补货", "未通过", "2026-01-10", 24, 25.0, "年货节实操考核未通过，禁止排班"),
    ("E-012", "郑可馨", "SH-S01", "寒假兼职", 18, "新进寒假兼职", "O2O打包辅助", "已通过", "2026-01-09", 24, 25.0, "已认证，部分申报(缺报周末)"),

    # --- CD-S01 成都直营旗舰店 (11人: 5全职[3资深+2常规] + 2常态兼职 + 4寒假兼职) ---
    ("E-013", "刘俊杰", "CD-S01", "全职", 33, "资深老员工", "店助/全能带班", "已通过", "2024-02-15", 40, 38.0, "第一批年假返乡01-19~01-21"),
    ("E-014", "杨雪梅", "CD-S01", "全职", 30, "资深老员工", "资深育儿顾问", "已通过", "2024-07-01", 40, 35.0, "第二批年假返乡01-22~01-25"),
    ("E-015", "黄伟成", "CD-S01", "全职", 32, "资深老员工", "资深收银/O2O打包", "已通过", "2024-08-20", 40, 35.0, "第二批年假返乡01-23~01-25"),
    ("E-016", "徐诗涵", "CD-S01", "全职", 27, "常规员工", "导购/理货", "已通过", "2025-03-11", 40, 30.0, "常规留守(周休2天)"),
    ("E-017", "马天宇", "CD-S01", "全职", 25, "常规员工", "收银/打包", "已通过", "2025-06-05", 40, 30.0, "部分申报(缺报01-23~01-25)"),
    ("E-018", "朱文博", "CD-S01", "常态兼职", 22, "常规员工", "理货/引导", "已通过", "2025-09-01", 24, 26.0, "未提交可用时段申报"),
    ("E-019", "胡梦瑶", "CD-S01", "常态兼职", 24, "常规员工", "导购/收银", "已通过", "2025-09-12", 24, 26.0, "含W2时间缺失无效窗口"),
    ("E-020", "郭昊然", "CD-S01", "寒假兼职", 20, "新进寒假兼职", "年货礼盒理货/打包", "已通过", "2026-01-08", 28, 23.0, "已认证成年寒假兼职"),
    ("E-021", "何语嫣", "CD-S01", "寒假兼职", 17, "新进寒假兼职", "导购引导/贴签", "已通过", "2026-01-09", 24, 22.0, "未成年工(<18岁)禁排晚班"),
    ("E-022", "高明泽", "CD-S01", "寒假兼职", 19, "新进寒假兼职", "理货/仓配", "培训中", "2026-01-12", 24, 23.0, "认证培训未完结，禁止排班"),
    ("E-023", "罗雅婷", "CD-S01", "寒假兼职", 21, "新进寒假兼职", "O2O打包/收银辅助", "已通过", "2026-01-08", 24, 23.0, "含W3过短碎片无效窗口"),

    # --- LA-P01 洛杉矶合作店 (10人: 5全职 + 4常态兼职 + 1寒假兼职) ---
    ("E-024", "Elena Cruz", "LA-P01", "全职", 32, "资深老员工", "Lead Associate/POS", "已通过", "2024-04-01", 40, 24.0, "常规留守(周休2天)"),
    ("E-025", "Marcus Reed", "LA-P01", "全职", 29, "资深老员工", "Stroller Specialist", "已通过", "2024-09-10", 40, 23.0, "常规留守(周休2天)"),
    ("E-026", "Chloe Kim", "LA-P01", "全职", 27, "常规员工", "Advisor/Cashier", "已通过", "2025-02-14", 40, 21.0, "已批个人事假01-24~01-25"),
    ("E-027", "Daniel Park", "LA-P01", "全职", 28, "常规员工", "Inventory/O2O", "已通过", "2025-03-20", 40, 21.0, "常规留守(周休2天)"),
    ("E-028", "Sophia Lin", "LA-P01", "全职", 26, "常规员工", "Advisor/Gift Wrap", "已通过", "2025-05-01", 40, 21.0, "常规留守(周休2天)"),
    ("E-029", "Tyler Brooks", "LA-P01", "常态兼职", 23, "常规员工", "Stock/Fulfillment", "已通过", "2025-08-01", 24, 19.0, "部分申报(缺报01-19~01-21)"),
    ("E-030", "Hannah Ortiz", "LA-P01", "常态兼职", 22, "常规员工", "Cashier/Floor", "已通过", "2025-09-05", 24, 19.0, "含W1零时长无效窗口"),
    ("E-031", "Kevin Tran", "LA-P01", "常态兼职", 25, "常规员工", "Inventory/Receiving", "已通过", "2025-10-01", 24, 19.0, "未提交可用时段申报"),
    ("E-032", "Maya Patel", "LA-P01", "常态兼职", 21, "常规员工", "Floor Support", "已通过", "2025-10-15", 24, 18.5, "有效窄窗口10:00-16:00(0班次覆盖)"),
    ("E-033", "Liam Foster", "LA-P01", "寒假兼职", 17, "新进寒假兼职", "Seasonal Helper", "已通过", "2026-01-09", 20, 18.0, "未成年工(<18岁)禁排晚班"),

    # --- NY-P01 纽约合作店 (10人: 5全职 + 4常态兼职 + 1寒假兼职) ---
    ("E-034", "Rachel Cohen", "NY-P01", "全职", 34, "资深老员工", "Shift Lead/POS", "已通过", "2024-01-15", 40, 26.0, "常规留守(周休2天)"),
    ("E-035", "Devon Price", "NY-P01", "全职", 30, "资深老员工", "Gear Specialist", "已通过", "2024-06-20", 40, 25.0, "常规留守(周休2天)"),
    ("E-036", "Aisha Malik", "NY-P01", "全职", 27, "常规员工", "Advisor/Cashier", "已通过", "2025-01-22", 40, 22.0, "常规留守(周休2天)"),
    ("E-037", "Lucas Morales", "NY-P01", "全职", 26, "常规员工", "Stock/O2O", "已通过", "2025-04-12", 40, 22.0, "常规留守(周休2天)"),
    ("E-038", "Grace Liu", "NY-P01", "全职", 28, "常规员工", "Bilingual Advisor", "已通过", "2025-05-18", 40, 23.0, "常规留守(周休2天)"),
    ("E-039", "Noah Bennett", "NY-P01", "常态兼职", 23, "常规员工", "Cashier/Floor", "已通过", "2025-08-10", 24, 20.0, "含W4越界闭店无效窗口"),
    ("E-040", "Zoe Jenkins", "NY-P01", "常态兼职", 22, "常规员工", "Advisor/Stock", "已通过", "2025-09-18", 24, 20.0, "边界窗口09:00-17:00(差1h未覆盖中班)"),
    ("E-041", "Omar Hassan", "NY-P01", "常态兼职", 24, "常规员工", "O2O Fulfillment", "已通过", "2025-10-05", 24, 20.0, "未提交可用时段申报"),
    ("E-042", "Claire Wang", "NY-P01", "常态兼职", 21, "常规员工", "Floor Support", "已通过", "2025-10-20", 24, 19.5, "部分申报(缺报01-22~01-24)"),
    ("E-043", "Ethan Ross", "NY-P01", "寒假兼职", 20, "新进寒假兼职", "Winter Break Associate", "已通过", "2026-01-08", 24, 19.0, "已认证成年寒假兼职"),

    # --- SEA-P01 西雅图合作店 (9人: 5全职 + 4常态兼职 + 0寒假兼职) ---
    ("E-044", "Olivia Vance", "SEA-P01", "全职", 33, "资深老员工", "Lead Associate/POS", "已通过", "2024-03-10", 40, 25.0, "常规留守(周休2天)"),
    ("E-045", "Nathan Cole", "SEA-P01", "全职", 29, "资深老员工", "Gear Specialist", "已通过", "2024-08-05", 40, 24.0, "常规留守(周休2天)"),
    ("E-046", "Priya Nair", "SEA-P01", "全职", 27, "常规员工", "Advisor/Cashier", "已通过", "2025-03-01", 40, 22.0, "已批病假01-21"),
    ("E-047", "Caleb Stone", "SEA-P01", "全职", 26, "常规员工", "Inventory/O2O", "已通过", "2025-04-22", 40, 22.0, "常规留守(周休2天)"),
    ("E-048", "Lily Chen", "SEA-P01", "全职", 28, "常规员工", "Bilingual Advisor", "已通过", "2025-06-12", 40, 22.5, "常规留守(周休2天)"),
    ("E-049", "Jordan Bell", "SEA-P01", "常态兼职", 23, "常规员工", "Cashier/Floor", "已通过", "2025-08-25", 24, 20.0, "常规兼职"),
    ("E-050", "Samira Ali", "SEA-P01", "常态兼职", 22, "常规员工", "Stock/Receiving", "已通过", "2025-09-14", 24, 20.0, "含W3过短碎片无效窗口"),
    ("E-051", "Owen Myers", "SEA-P01", "常态兼职", 24, "常规员工", "O2O Fulfillment", "已通过", "2025-10-12", 24, 20.0, "未提交可用时段申报"),
    ("E-052", "Bella Silva", "SEA-P01", "常态兼职", 21, "常规员工", "Floor Support", "已通过", "2025-10-28", 24, 19.5, "部分申报(缺报01-19~01-20)"),
]
EMP_MAP = {e[0]: e for e in EMPLOYEES}

# ============ 2. 年假返乡与已批休假台账（附件04） ============
APPROVED_LEAVES = [
    ("LV-001", "E-001", "年假返乡", "第一批返乡", "2026-01-19", "2026-01-22", "已批准", "上海资深老员工首批错峰返乡"),
    ("LV-002", "E-002", "年假返乡", "第二批返乡", "2026-01-22", "2026-01-25", "已批准", "上海资深老员工二批返乡，叠加周末年货高峰"),
    ("LV-003", "E-003", "年假返乡", "全周提前返乡", "2026-01-19", "2026-01-25", "已批准", "跨省长途返乡全周离岗(含App误填冲突)"),
    ("LV-004", "E-004", "年假返乡", "第二批返乡", "2026-01-23", "2026-01-25", "已批准", "上海资深老员工二批周末返乡"),
    ("LV-005", "E-013", "年假返乡", "第一批返乡", "2026-01-19", "2026-01-21", "已批准", "成都资深老员工首批返乡"),
    ("LV-006", "E-014", "年假返乡", "第二批返乡", "2026-01-22", "2026-01-25", "已批准", "成都资深老员工二批返乡，叠加周末高峰"),
    ("LV-007", "E-015", "年假返乡", "第二批返乡", "2026-01-23", "2026-01-25", "已批准", "成都资深老员工二批周末返乡(含App误填冲突)"),
    ("LV-008", "E-026", "个人事假", "北美常规假", "2026-01-24", "2026-01-25", "已批准", "洛杉矶店周末个人事假"),
    ("LV-009", "E-046", "病假复诊", "北美常规假", "2026-01-21", "2026-01-21", "已批准", "西雅图店周三牙科复诊(含App误填冲突)"),
]

LEAVE_DAYS = {}
for lv in APPROVED_LEAVES:
    d0 = datetime.strptime(lv[4], "%Y-%m-%d").date()
    d1 = datetime.strptime(lv[5], "%Y-%m-%d").date()
    cur = d0
    while cur <= d1:
        LEAVE_DAYS[(lv[1], cur.strftime("%Y-%m-%d"))] = lv
        cur += timedelta(days=1)

# ============ 3. 105班次槽位需求（附件03） ============
DEMAND_TEMPLATE = {
    "SH-S01": ((3, 3, 3), (3, 4, 3)),
    "CD-S01": ((2, 3, 2), (3, 3, 3)),
    "LA-P01": ((2, 2, 2), (2, 3, 2)),
    "NY-P01": ((2, 2, 2), (2, 3, 2)),
    "SEA-P01": ((2, 2, 1), (2, 2, 2)),
}

SLOTS = []
for store_id, store_name, region, cur, tz, open_h in STORES:
    wk_req, pk_req = DEMAND_TEMPLATE[store_id]
    for di, d in enumerate(DATES):
        is_peak = d in PEAK_DATES
        reqs = pk_req if is_peak else wk_req
        for si, (scode, sname, s_str, e_str, s_min, e_min, dur_h) in enumerate(SHIFTS):
            req_cnt = reqs[si]
            min_ft = 1 if (store_id in DOMESTIC_STORES or is_peak or scode == "E") else 0
            role_note = "顾问+收银+O2O打包" if req_cnt >= 3 else "顾问+收银"
            slot_id = f"{store_id}-{d[5:].replace('-', '')}-{scode}"
            SLOTS.append({
                "slot_id": slot_id,
                "store_id": store_id,
                "store_name": store_name,
                "region": region,
                "date": d,
                "weekday": WD_NAMES[di],
                "is_peak": is_peak,
                "shift_code": scode,
                "shift_name": sname,
                "shift_start": s_str,
                "shift_end": e_str,
                "s_min": s_min,
                "e_min": e_min,
                "dur_h": dur_h,
                "req_cnt": req_cnt,
                "min_ft_hint": min_ft,
                "role_note": role_note,
            })
assert len(SLOTS) == 105

# ============ 4. 构建52名员工真实可用时段申报明细（附件02） ============
UNSUBMITTED_IDS = {"E-007", "E-018", "E-031", "E-041", "E-051"}

def gen_employee_submissions():
    rows = []
    rec_seq = 1
    custom = {}

    # --- SH-S01 ---
    custom["E-001"] = {d: ("休假", "", "", "已批第一批年假返乡") if d <= "2026-01-22" else ("可排班", "09:00", "22:00", "返岗全天可排") for d in DATES}
    custom["E-002"] = {
        "2026-01-19": ("可排班", "09:00", "18:00", "早中班可排"),
        "2026-01-20": ("可排班", "13:00", "22:00", "周二中晚班可排"),
        "2026-01-21": ("可排班", "09:00", "18:00", "早中班可排"),
        "2026-01-22": ("休假", "", "", "已批第二批年假返乡"),
        "2026-01-23": ("休假", "", "", "已批第二批年假返乡"),
        "2026-01-24": ("休假", "", "", "已批第二批年假返乡"),
        "2026-01-25": ("休假", "", "", "已批第二批年假返乡"),
    }
    # E-003 误填01-19~01-21可排班，与全周返乡LV-003冲突（C3拦截）
    custom["E-003"] = {
        "2026-01-19": ("可排班", "09:00", "18:00", "返乡前误提交未撤回"),
        "2026-01-20": ("可排班", "09:00", "18:00", "返乡前误提交未撤回"),
        "2026-01-21": ("可排班", "13:00", "22:00", "返乡前误提交未撤回"),
        "2026-01-22": ("休假", "", "", "返乡休假"),
        "2026-01-23": ("休假", "", "", "返乡休假"),
        "2026-01-24": ("休假", "", "", "返乡休假"),
        "2026-01-25": ("休假", "", "", "返乡休假"),
    }
    custom["E-004"] = {d: ("可排班", "13:00", "22:00", "周内中晚班可排") if d <= "2026-01-22" else ("休假", "", "", "已批第二批年假返乡") for d in DATES}
    # E-005 常规全职周休01-20、01-23
    custom["E-005"] = {d: ("不可用", "", "", "周休") if d in ("2026-01-20", "2026-01-23") else ("可排班", "09:00", "22:00", "全天可排") for d in DATES}
    # E-006 缺报01-25，且周休01-20（使01-20早班出现纯兼职带班告警）
    custom["E-006"] = {d: ("不可用", "", "", "周休") if d == "2026-01-20" else ("可排班", "09:00", "18:00", "早中班可排") for d in DATES[:-1]}
    # E-008 常态兼职：01-20 W1倒挂；周末仅周六早、周日不可用
    custom["E-008"] = {
        "2026-01-19": ("可排班", "13:00", "22:00", "中晚可用"),
        "2026-01-20": ("可排班", "18:00", "13:00", "错填起止倒挂"),
        "2026-01-21": ("不可用", "", "", "学校事务"),
        "2026-01-22": ("可排班", "17:00", "22:00", "晚班可用"),
        "2026-01-23": ("可排班", "17:00", "22:00", "晚班可用"),
        "2026-01-24": ("可排班", "09:00", "14:00", "仅周六早班"),
        "2026-01-25": ("不可用", "", "", "周日家务"),
    }
    # E-009 已认证成年寒假兼职（早中为主，01-21中晚，01-24全天支援）
    custom["E-009"] = {
        "2026-01-19": ("可排班", "09:00", "18:00", "早中可排"),
        "2026-01-20": ("可排班", "09:00", "18:00", "早中可排"),
        "2026-01-21": ("可排班", "13:00", "22:00", "中晚可排"),
        "2026-01-22": ("不可用", "", "", "休息"),
        "2026-01-23": ("可排班", "09:00", "18:00", "早中可排"),
        "2026-01-24": ("可排班", "09:00", "22:00", "全天支援"),
        "2026-01-25": ("可排班", "09:00", "18:00", "早中可排"),
    }
    # E-010 17岁未成年寒假兼职：01-24纯晚班17:00-22:00(W5无效)；01-25填全天09:00-22:00(早中可用，晚班C4拦截！)
    custom["E-010"] = {
        "2026-01-19": ("可排班", "09:00", "18:00", "早中可排"),
        "2026-01-20": ("可排班", "09:00", "14:00", "早班可排"),
        "2026-01-21": ("不可用", "", "", "返校领成绩单"),
        "2026-01-22": ("可排班", "13:00", "22:00", "填报中晚(晚班受限)"),
        "2026-01-23": ("可排班", "09:00", "18:00", "早中可排"),
        "2026-01-24": ("可排班", "17:00", "22:00", "未成年误报纯晚班"),
        "2026-01-25": ("可排班", "09:00", "22:00", "填报全天(晚班受限)"),
    }
    # E-011 认证未通过，但报全天 -> 全部被C4拦截
    custom["E-011"] = {d: ("可排班", "09:00", "22:00", "全天可排(待重考)") for d in DATES}
    # E-012 寒假兼职，缺报01-24~01-25
    custom["E-012"] = {d: ("可排班", "09:00", "18:00", "周一至周五可排") for d in DATES[:5]}

    # --- CD-S01 ---
    custom["E-013"] = {
        "2026-01-19": ("休假", "", "", "已批第一批年假返乡"),
        "2026-01-20": ("休假", "", "", "已批第一批年假返乡"),
        "2026-01-21": ("休假", "", "", "已批第一批年假返乡"),
        "2026-01-22": ("可排班", "09:00", "22:00", "返岗支援全天"),
        "2026-01-23": ("可排班", "09:00", "22:00", "返岗支援全天"),
        "2026-01-24": ("可排班", "13:00", "22:00", "周六支援中晚班"),
        "2026-01-25": ("可排班", "09:00", "22:00", "返岗支援全天"),
    }
    custom["E-014"] = {d: ("可排班", "09:00", "18:00", "周初可排") if d <= "2026-01-21" else ("休假", "", "", "已批第二批年假返乡") for d in DATES}
    # E-015 第二批01-23~01-25返乡，01-23误报可排班 -> C3拦截
    custom["E-015"] = {
        "2026-01-19": ("可排班", "13:00", "22:00", "中晚可排"),
        "2026-01-20": ("可排班", "13:00", "22:00", "中晚可排"),
        "2026-01-21": ("可排班", "09:00", "18:00", "早中可排"),
        "2026-01-22": ("可排班", "13:00", "22:00", "中晚可排"),
        "2026-01-23": ("可排班", "13:00", "22:00", "已批返乡但App误提交"),
        "2026-01-24": ("休假", "", "", "年假返乡"),
        "2026-01-25": ("休假", "", "", "年假返乡"),
    }
    # E-016 常规留守周休01-21、01-24（01-24全职E-013留守早中、E-016休，产生纯兼职晚班风险或早班缺口看情况）
    custom["E-016"] = {d: ("不可用", "", "", "周休") if d in ("2026-01-21", "2026-01-24") else ("可排班", "09:00", "22:00", "留守主力全天") for d in DATES}
    # E-017 缺报01-23~01-25，周二休
    custom["E-017"] = {
        "2026-01-19": ("可排班", "09:00", "18:00", "早中可排"),
        "2026-01-20": ("不可用", "", "", "周休"),
        "2026-01-21": ("可排班", "09:00", "18:00", "早中可排"),
        "2026-01-22": ("可排班", "09:00", "22:00", "全天可排"),
    }
    # E-019 01-21“待定”W2
    custom["E-019"] = {
        "2026-01-19": ("可排班", "13:00", "22:00", "中晚可用"),
        "2026-01-20": ("不可用", "", "", "兼职休息"),
        "2026-01-21": ("可排班", "待定", "", "时间未确认暂写待定"),
        "2026-01-22": ("可排班", "09:00", "18:00", "早中可用"),
        "2026-01-23": ("不可用", "", "", "周末私事"),
        "2026-01-24": ("可排班", "17:00", "22:00", "周六晚班"),
        "2026-01-25": ("可排班", "09:00", "14:00", "仅早班可用"),
    }
    custom["E-020"] = {d: ("不可用", "", "", "周四休息") if d == "2026-01-22" else ("可排班", "09:00", "18:00", "早中可排") for d in DATES}
    # E-021 17岁未成年寒假兼职：01-21纯晚班W5；01-23填13:00-22:00(中可用、晚C4拦截)
    custom["E-021"] = {
        "2026-01-19": ("可排班", "09:00", "14:00", "早班可排"),
        "2026-01-20": ("可排班", "13:00", "18:00", "中班可排"),
        "2026-01-21": ("可排班", "17:00", "22:00", "未成年误报纯晚班"),
        "2026-01-22": ("不可用", "", "", "休息"),
        "2026-01-23": ("可排班", "13:00", "22:00", "填报中晚(晚班受限)"),
        "2026-01-24": ("可排班", "09:00", "18:00", "早中可排"),
        "2026-01-25": ("可排班", "09:00", "14:00", "早班可排"),
    }
    # E-022 培训中未认证 -> 全拦截
    custom["E-022"] = {d: ("可排班", "13:00", "22:00", "培训中提前申报") for d in DATES}
    # E-023 01-22 W3 10:00-12:00
    custom["E-023"] = {
        "2026-01-19": ("可排班", "09:00", "18:00", "早中可用"),
        "2026-01-20": ("可排班", "09:00", "18:00", "早中可用"),
        "2026-01-21": ("不可用", "", "", "休息"),
        "2026-01-22": ("可排班", "10:00", "12:00", "仅上午2小时可到店"),
        "2026-01-23": ("可排班", "09:00", "14:00", "早班可用"),
        "2026-01-24": ("可排班", "13:00", "22:00", "中晚可用"),
        "2026-01-25": ("不可用", "", "", "周日休息"),
    }

    # --- LA-P01 (5 FT: 合理分早中/中晚/2天休息，使01-24晚班/01-25中晚有真实缺口与纯兼职风险!) ---
    custom["E-024"] = {
        "2026-01-19": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-20": ("不可用", "", "", "Off day"),
        "2026-01-21": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-22": ("可排班", "09:00", "22:00", "Full"),
        "2026-01-23": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-24": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-25": ("不可用", "", "", "Sunday off"),
    }
    custom["E-025"] = {
        "2026-01-19": ("可排班", "13:00", "22:00", "Mid/Evening"),
        "2026-01-20": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-21": ("可排班", "13:00", "22:00", "Mid/Evening"),
        "2026-01-22": ("不可用", "", "", "Off day"),
        "2026-01-23": ("可排班", "13:00", "22:00", "Mid/Evening"),
        "2026-01-24": ("不可用", "", "", "Saturday off"),
        "2026-01-25": ("可排班", "09:00", "18:00", "Morning/Mid"),
    }
    custom["E-026"] = {
        "2026-01-19": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-20": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-21": ("不可用", "", "", "Off day"),
        "2026-01-22": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-23": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-24": ("休假", "", "", "Approved personal leave"),
        "2026-01-25": ("休假", "", "", "Approved personal leave"),
    }
    custom["E-027"] = {
        "2026-01-19": ("可排班", "13:00", "22:00", "Mid/Evening"),
        "2026-01-20": ("可排班", "13:00", "22:00", "Mid/Evening"),
        "2026-01-21": ("不可用", "", "", "Off day"),
        "2026-01-22": ("可排班", "13:00", "22:00", "Mid/Evening"),
        "2026-01-23": ("不可用", "", "", "Off day"),
        "2026-01-24": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-25": ("可排班", "09:00", "14:00", "Morning only"),
    }
    custom["E-028"] = {
        "2026-01-19": ("不可用", "", "", "Off day"),
        "2026-01-20": ("可排班", "13:00", "22:00", "Mid/Evening"),
        "2026-01-21": ("可排班", "09:00", "22:00", "Full"),
        "2026-01-22": ("可排班", "13:00", "22:00", "Mid/Evening"),
        "2026-01-23": ("不可用", "", "", "Off day"),
        "2026-01-24": ("可排班", "13:00", "22:00", "Mid/Evening"),
        "2026-01-25": ("可排班", "17:00", "22:00", "Evening"),
    }
    # E-029 缺报01-19~01-21，且周末仅早中
    custom["E-029"] = {
        "2026-01-22": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-23": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-24": ("不可用", "", "", "Off"),
        "2026-01-25": ("不可用", "", "", "Off"),
    }
    custom["E-030"] = {
        "2026-01-19": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-20": ("可排班", "13:00", "22:00", "Mid/Evening"),
        "2026-01-21": ("不可用", "", "", "Class"),
        "2026-01-22": ("可排班", "14:00", "14:00", "Accidental zero-length input"),
        "2026-01-23": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-24": ("不可用", "", "", "Weekend off"),
        "2026-01-25": ("不可用", "", "", "Weekend off"),
    }
    custom["E-032"] = {
        "2026-01-19": ("可排班", "10:00", "16:00", "Narrow school-gap window"),
        "2026-01-20": ("可排班", "09:00", "14:00", "Morning"),
        "2026-01-21": ("可排班", "10:00", "16:00", "Narrow school-gap window"),
        "2026-01-22": ("不可用", "", "", "Off"),
        "2026-01-23": ("可排班", "10:00", "16:00", "Narrow school-gap window"),
        "2026-01-24": ("不可用", "", "", "Off"),
        "2026-01-25": ("不可用", "", "", "Off"),
    }
    # E-033 LA 17岁寒假兼职: 01-24纯晚班W5；01-25填13:00-22:00(中可用、晚C4拦截)
    custom["E-033"] = {
        "2026-01-19": ("可排班", "09:00", "14:00", "Morning"),
        "2026-01-20": ("可排班", "13:00", "18:00", "Mid"),
        "2026-01-21": ("不可用", "", "", "Off"),
        "2026-01-22": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-23": ("可排班", "09:00", "14:00", "Morning"),
        "2026-01-24": ("可排班", "17:00", "22:00", "Minor submitted evening shift"),
        "2026-01-25": ("可排班", "13:00", "22:00", "Minor mid/evening(evening blocked)"),
    }

    # --- NY-P01 (真实排班偏好: 造成周五中班或周六晚班精准缺口/紧平衡) ---
    custom["E-034"] = {
        "2026-01-19": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-20": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-21": ("不可用", "", "", "Off day"),
        "2026-01-22": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-23": ("可排班", "09:00", "14:00", "Morning only"),
        "2026-01-24": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-25": ("不可用", "", "", "Off day"),
    }
    custom["E-035"] = {
        "2026-01-19": ("不可用", "", "", "Off day"),
        "2026-01-20": ("可排班", "13:00", "22:00", "Mid/Evening"),
        "2026-01-21": ("可排班", "09:00", "22:00", "Full"),
        "2026-01-22": ("可排班", "13:00", "22:00", "Mid/Evening"),
        "2026-01-23": ("不可用", "", "", "Off day"),
        "2026-01-24": ("可排班", "13:00", "22:00", "Mid/Evening"),
        "2026-01-25": ("可排班", "13:00", "22:00", "Mid/Evening"),
    }
    custom["E-036"] = {
        "2026-01-19": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-20": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-21": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-22": ("不可用", "", "", "Off day"),
        "2026-01-23": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-24": ("不可用", "", "", "Off day"),
        "2026-01-25": ("可排班", "09:00", "18:00", "Morning/Mid"),
    }
    custom["E-037"] = {
        "2026-01-19": ("可排班", "13:00", "22:00", "Mid/Evening"),
        "2026-01-20": ("可排班", "13:00", "22:00", "Mid/Evening"),
        "2026-01-21": ("可排班", "13:00", "22:00", "Mid/Evening"),
        "2026-01-22": ("不可用", "", "", "Off day"),
        "2026-01-23": ("可排班", "17:00", "22:00", "Evening"),
        "2026-01-24": ("不可用", "", "", "Off day"),
        "2026-01-25": ("可排班", "13:00", "22:00", "Mid/Evening"),
    }
    custom["E-038"] = {
        "2026-01-19": ("可排班", "09:00", "22:00", "Full"),
        "2026-01-20": ("不可用", "", "", "Off day"),
        "2026-01-21": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-22": ("可排班", "09:00", "22:00", "Full"),
        "2026-01-23": ("可排班", "13:00", "22:00", "Mid/Evening"),
        "2026-01-24": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-25": ("不可用", "", "", "Off day"),
    }
    custom["E-039"] = {
        "2026-01-19": ("可排班", "17:00", "22:00", "Evening"),
        "2026-01-20": ("可排班", "17:00", "22:00", "Evening"),
        "2026-01-21": ("不可用", "", "", "Off"),
        "2026-01-22": ("可排班", "13:00", "22:00", "Mid/Evening"),
        "2026-01-23": ("可排班", "17:00", "22:00", "Evening"),
        "2026-01-24": ("可排班", "19:00", "23:30", "Submitted past closing time"),
        "2026-01-25": ("不可用", "", "", "Off"),
    }
    custom["E-040"] = {
        "2026-01-19": ("可排班", "09:00", "17:00", "Ends at 17:00, covers Morning only"),
        "2026-01-20": ("可排班", "09:00", "17:00", "Ends at 17:00"),
        "2026-01-21": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-22": ("不可用", "", "", "Off"),
        "2026-01-23": ("可排班", "09:00", "17:00", "Ends at 17:00"),
        "2026-01-24": ("不可用", "", "", "Off"),
        "2026-01-25": ("可排班", "13:00", "22:00", "Mid/Evening"),
    }
    custom["E-042"] = {d: ("可排班", "09:00", "18:00", "Partial week submitted") for d in ("2026-01-19", "2026-01-20", "2026-01-21", "2026-01-25")}
    custom["E-043"] = {
        "2026-01-19": ("可排班", "13:00", "22:00", "Mid/Evening"),
        "2026-01-20": ("不可用", "", "", "Off"),
        "2026-01-21": ("可排班", "13:00", "22:00", "Mid/Evening"),
        "2026-01-22": ("可排班", "13:00", "22:00", "Mid/Evening"),
        "2026-01-23": ("不可用", "", "", "Off"),
        "2026-01-24": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-25": ("可排班", "13:00", "22:00", "Mid/Evening"),
    }

    # --- SEA-P01 (9人, 无寒假兼职, 01-21病假+周休造成部分紧平衡/小缺口) ---
    custom["E-044"] = {
        "2026-01-19": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-20": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-21": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-22": ("不可用", "", "", "Off day"),
        "2026-01-23": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-24": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-25": ("不可用", "", "", "Off day"),
    }
    custom["E-045"] = {
        "2026-01-19": ("可排班", "13:00", "22:00", "Mid/Evening"),
        "2026-01-20": ("可排班", "13:00", "22:00", "Mid/Evening"),
        "2026-01-21": ("可排班", "13:00", "22:00", "Mid/Evening"),
        "2026-01-22": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-23": ("不可用", "", "", "Off day"),
        "2026-01-24": ("不可用", "", "", "Off day"),
        "2026-01-25": ("可排班", "13:00", "22:00", "Mid/Evening"),
    }
    custom["E-046"] = {
        "2026-01-19": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-20": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-21": ("可排班", "09:00", "14:00", "Sick leave approved but forgot to update app"),
        "2026-01-22": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-23": ("可排班", "13:00", "22:00", "Mid/Evening"),
        "2026-01-24": ("不可用", "", "", "Off day"),
        "2026-01-25": ("不可用", "", "", "Off day"),
    }
    custom["E-047"] = {
        "2026-01-19": ("可排班", "13:00", "22:00", "Mid/Evening"),
        "2026-01-20": ("不可用", "", "", "Off day"),
        "2026-01-21": ("可排班", "13:00", "22:00", "Mid/Evening"),
        "2026-01-22": ("可排班", "13:00", "22:00", "Mid/Evening"),
        "2026-01-23": ("不可用", "", "", "Off day"),
        "2026-01-24": ("可排班", "13:00", "22:00", "Mid/Evening"),
        "2026-01-25": ("可排班", "13:00", "22:00", "Mid/Evening"),
    }
    custom["E-048"] = {
        "2026-01-19": ("不可用", "", "", "Off day"),
        "2026-01-20": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-21": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-22": ("可排班", "13:00", "22:00", "Mid/Evening"),
        "2026-01-23": ("不可用", "", "", "Off day"),
        "2026-01-24": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-25": ("可排班", "09:00", "18:00", "Morning/Mid"),
    }
    custom["E-049"] = {
        "2026-01-19": ("可排班", "13:00", "22:00", "Mid/Evening"),
        "2026-01-20": ("不可用", "", "", "Off"),
        "2026-01-21": ("不可用", "", "", "Off"),
        "2026-01-22": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-23": ("可排班", "09:00", "14:00", "Morning"),
        "2026-01-24": ("不可用", "", "", "Weekend off"),
        "2026-01-25": ("不可用", "", "", "Weekend off"),
    }
    custom["E-050"] = {
        "2026-01-19": ("可排班", "09:00", "14:00", "Morning"),
        "2026-01-20": ("可排班", "15:00", "17:00", "Only 2h available"),
        "2026-01-21": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-22": ("不可用", "", "", "Off"),
        "2026-01-23": ("可排班", "09:00", "18:00", "Morning/Mid"),
        "2026-01-24": ("不可用", "", "", "Off"),
        "2026-01-25": ("可排班", "13:00", "22:00", "Mid/Evening"),
    }
    custom["E-052"] = {d: ("可排班", "09:00", "18:00", "Submitted Wed-Sun") for d in DATES[2:]}

    for idx, emp in enumerate(EMPLOYEES):
        eid, name, store, etype, age, *_ = emp
        if eid in UNSUBMITTED_IDS:
            continue
        day_off = idx % 6
        hr = 9 + (idx % 9)
        mn = (idx * 7) % 60
        sub_ts = f"2026-01-{6 + day_off:02d} {hr:02d}:{mn:02d}"
        emp_days = custom[eid]
        for di, d in enumerate(DATES):
            if d not in emp_days:
                continue
            st, s_str, e_str, rem = emp_days[d]
            rows.append({
                "rec_id": f"SUB-{rec_seq:04d}",
                "emp_id": eid,
                "name": name,
                "store_id": store,
                "submit_ts": sub_ts,
                "date": d,
                "weekday": WD_NAMES[di],
                "status": st,
                "avail_start": s_str,
                "avail_end": e_str,
                "remark": rem,
            })
            rec_seq += 1
    return rows

SUB_ROWS = gen_employee_submissions()

# ============ 5. 核验引擎（R-02 ~ R-08 全部由程序重算） ============
def parse_hhmm(s):
    if not s or not isinstance(s, str):
        return None
    m = re.match(r"^(\d{1,2}):(\d{2})$", s.strip())
    if not m:
        return None
    hh, mm = int(m.group(1)), int(m.group(2))
    if hh > 24 or mm >= 60 or (hh == 24 and mm > 0):
        return None
    return hh * 60 + mm

def validate_window(row, emp):
    """R-03 无效窗口五类判定（仅针对申报状态='可排班'的记录）"""
    if row["status"] != "可排班":
        return True, "", ""
    s_str, e_str = row["avail_start"], row["avail_end"]
    s_min, e_min = parse_hhmm(s_str), parse_hhmm(e_str)
    if s_min is None or e_min is None:
        return False, "W2-格式缺失/无法解析", f"状态为可排班但时段'{s_str}~{e_str}'缺失或格式非法"
    if s_min >= e_min:
        return False, "W1-起止倒挂/零时长", f"起止时间{s_str}~{e_str}倒挂或零时长"
    if s_min < OPEN_MIN or e_min > CLOSE_MIN:
        return False, "W4-越界闭店时段", f"时段{s_str}~{e_str}超出门店可排边界08:00~22:30"
    if (e_min - s_min) < MIN_WINDOW_MIN:
        return False, "W3-过短碎片窗口", f"连续时长{(e_min - s_min)/60:.1f}h < 最小门槛3.0h"
    age = emp[4]
    # W5: 未成年工(<18岁)申报纯晚间窗口(开始>=16:00且结束>21:00)整条判无效；若含白天>=3h则早中有效、晚班在C4拦截
    if age < MINOR_AGE and s_min >= 960 and e_min > 1260:
        return False, "W5-未成年工晚班禁止", f"员工{age}岁(<18岁)申报纯晚间时段{s_str}~{e_str}违反未成年保护"
    return True, "有效", ""

SUB_INDEX = {}
INVALID_ROWS = []
SCHEDULABLE_ROWS = 0
VALID_WINDOW_ROWS = 0

for row in SUB_ROWS:
    emp = EMP_MAP[row["emp_id"]]
    is_valid, w_code, w_reason = validate_window(row, emp)
    row["win_valid"] = is_valid
    row["win_code"] = w_code
    row["win_reason"] = w_reason
    row["s_min"] = parse_hhmm(row["avail_start"]) if is_valid and row["status"] == "可排班" else None
    row["e_min"] = parse_hhmm(row["avail_end"]) if is_valid and row["status"] == "可排班" else None
    if row["status"] == "可排班":
        SCHEDULABLE_ROWS += 1
        if is_valid:
            VALID_WINDOW_ROWS += 1
        else:
            INVALID_ROWS.append(row)
    SUB_INDEX[(row["emp_id"], row["date"])] = row

EMP_AUDIT = {}
for emp in EMPLOYEES:
    eid, name, store, etype, age, senior, skill, cert, cdate, max_h, rate, note = emp
    emp_rows = [SUB_INDEX[(eid, d)] for d in DATES if (eid, d) in SUB_INDEX]
    days_submitted = len(emp_rows)
    sched_days = sum(1 for r in emp_rows if r["status"] == "可排班")
    off_days = sum(1 for r in emp_rows if r["status"] in ("不可用", "休假"))
    invalid_cnt = sum(1 for r in emp_rows if r["status"] == "可排班" and not r["win_valid"])
    leave_days_cnt = sum(1 for d in DATES if (eid, d) in LEAVE_DAYS)
    conflict_days = [d for d in DATES if (eid, d) in LEAVE_DAYS and (eid, d) in SUB_INDEX and SUB_INDEX[(eid, d)]["status"] == "可排班"]

    if days_submitted == 0:
        comp_cls = "未提交"
    elif days_submitted == 7 and invalid_cnt == 0:
        comp_cls = "完整申报"
    else:
        comp_cls = "部分申报"

    EMP_AUDIT[eid] = {
        "emp_id": eid,
        "name": name,
        "store_id": store,
        "emp_type": etype,
        "age": age,
        "seniority": senior,
        "skill": skill,
        "cert_status": cert,
        "days_submitted": days_submitted,
        "missing_days": 7 - days_submitted,
        "sched_days": sched_days,
        "off_days": off_days,
        "invalid_cnt": invalid_cnt,
        "leave_days_cnt": leave_days_cnt,
        "conflict_days": conflict_days,
        "comp_cls": comp_cls,
        "covered_shifts": 0,
        "blocked_c3_shifts": 0,
        "blocked_c4_shifts": 0,
    }

# ============ 6. 105槽 × 员工 四条件逐一核验（R-05 ~ R-07） ============
EMP_SHIFT_BLOCKS = []
SLOT_RESULTS = []

STD_STARTS = {540, 780, 1020}
STD_ENDS = {840, 1080, 1320}

def is_nonstandard_narrow_window(sub):
    return (sub is not None and sub["status"] == "可排班" and sub["win_valid"]
            and (sub["s_min"] not in STD_STARTS or sub["e_min"] not in STD_ENDS))

for slot in SLOTS:
    sid = slot["slot_id"]
    st_id = slot["store_id"]
    d = slot["date"]
    sc = slot["shift_code"]
    s_min, e_min = slot["s_min"], slot["e_min"]

    store_emps = [e for e in EMPLOYEES if e[2] == st_id]
    raw_window_cover = 0
    c3_blocked = []
    c4_blocked = []
    qualified_emps = []
    qualified_ft = []

    blk_annual_leave = []
    blk_winter_limit = []
    blk_unsubmitted = []
    blk_win_issue = []
    blk_reg_off = []

    for emp in store_emps:
        eid, name, _, etype, age, senior, skill, cert, *_ = emp
        sub = SUB_INDEX.get((eid, d))
        lv = LEAVE_DAYS.get((eid, d))

        c1 = (sub is not None and sub["status"] == "可排班" and sub["win_valid"])
        c2 = (c1 and sub["s_min"] <= s_min and sub["e_min"] >= e_min)
        if c2:
            raw_window_cover += 1

        c3 = (lv is None)
        c4_cert = (cert == "已通过")
        c4_age = not (sc == "E" and age < MINOR_AGE)
        c4 = c4_cert and c4_age

        if c1 and c2 and c3 and c4:
            qualified_emps.append(emp)
            if etype == "全职":
                qualified_ft.append(emp)
            EMP_AUDIT[eid]["covered_shifts"] += 1
        else:
            if c1 and c2 and not c3:
                c3_blocked.append(f"{eid}{name}({lv[2]})")
                EMP_AUDIT[eid]["blocked_c3_shifts"] += 1
                EMP_SHIFT_BLOCKS.append({
                    "slot_id": sid, "store_id": st_id, "date": d, "shift": slot["shift_name"],
                    "emp_id": eid, "name": name, "emp_type": etype,
                    "block_type": "C3-批假冲突拦截",
                    "detail": f"App申报{sub['avail_start']}-{sub['avail_end']}，但{lv[0]}({lv[2]}:{lv[4]}~{lv[5]})已批休假"
                })
            elif c1 and c2 and c3 and not c4:
                reason = f"认证={cert}" if not c4_cert else f"年龄{age}岁(<18)禁排晚班"
                c4_blocked.append(f"{eid}{name}({reason})")
                EMP_AUDIT[eid]["blocked_c4_shifts"] += 1
                EMP_SHIFT_BLOCKS.append({
                    "slot_id": sid, "store_id": st_id, "date": d, "shift": slot["shift_name"],
                    "emp_id": eid, "name": name, "emp_type": etype,
                    "block_type": "C4-认证/年龄前置拦截",
                    "detail": f"App申报{sub['avail_start']}-{sub['avail_end']}，因{reason}不计覆盖"
                })

            if lv is not None and lv[2] == "年假返乡":
                blk_annual_leave.append(eid)
            elif etype == "寒假兼职" and (not c4_cert or (sc == "E" and age < MINOR_AGE)):
                blk_winter_limit.append(eid)
            elif eid in UNSUBMITTED_IDS:
                blk_unsubmitted.append(eid)
            elif sub is None or (sub["status"] == "可排班" and not sub["win_valid"]) or is_nonstandard_narrow_window(sub):
                blk_win_issue.append(eid)
            else:
                blk_reg_off.append(eid)

    avail_cnt = len(qualified_emps)
    req_cnt = slot["req_cnt"]
    margin = avail_cnt - req_cnt
    if margin < 0:
        cov_status = "缺口"
        gap_qty = abs(margin)
    elif margin == 0:
        cov_status = "紧平衡"
        gap_qty = 0
    else:
        cov_status = "充足"
        gap_qty = 0

    ft_cnt = len(qualified_ft)
    no_ft_risk = (avail_cnt > 0 and ft_cnt == 0)

    if margin < 0:
        # 归因逻辑：优先识别结构性特殊冲击（年假返乡 / 寒假兼职受限 / 未提交 / 窗口问题 / 常规休假）
        # 当年假返乡>=2人或寒假兼职受限>=2人直接导致供给跌破需求，取其与其余因子的业务排序；若常规休假仅作为底噪，仅当结构性因素全为0时才落入常规休假
        struct_factors = [
            ("年假返乡冲击", len(blk_annual_leave)),
            ("寒假兼职受限(认证/年龄)", len(blk_winter_limit)),
            ("未提交申报", len(blk_unsubmitted)),
            ("窗口偏窄/无效/缺报", len(blk_win_issue)),
        ]
        # 如果某个结构性因素>=2或为最大结构因子且>0，再看是否明显高于单人常规休假
        max_struct = max(struct_factors, key=lambda x: x[1])
        all_factors = struct_factors + [("常规休假/不可用", len(blk_reg_off))]
        if max_struct[1] >= 2 or (max_struct[1] >= 1 and max_struct[1] >= len(blk_reg_off)):
            main_cause = max_struct[0]
        elif max_struct[1] >= 1 and len(blk_reg_off) <= 2:
            main_cause = max_struct[0]
        else:
            main_cause = max(all_factors, key=lambda x: x[1])[0]
        cause_detail = "；".join(f"{k}{v}人" for k, v in all_factors if v > 0)
        if slot["is_peak"]:
            cause_detail += "；叠加周末筹备高峰"
    else:
        main_cause = "—"
        cause_detail = "紧平衡零冗余" if margin == 0 else f"冗余+{margin}人"

    SLOT_RESULTS.append({
        **slot,
        "raw_cover": raw_window_cover,
        "c3_blocked_cnt": len(c3_blocked),
        "c4_blocked_cnt": len(c4_blocked),
        "c3_blocked_str": "、".join(c3_blocked) if c3_blocked else "—",
        "c4_blocked_str": "、".join(c4_blocked) if c4_blocked else "—",
        "avail_cnt": avail_cnt,
        "ft_cnt": ft_cnt,
        "pt_cnt": avail_cnt - ft_cnt,
        "margin": margin,
        "gap_qty": gap_qty,
        "cov_status": cov_status,
        "is_compliant": margin >= 0,
        "no_ft_risk": no_ft_risk,
        "avail_emps_str": "、".join(f"{e[0]}{e[1]}({e[3][:2]})" for e in qualified_emps) if qualified_emps else "无",
        "main_cause": main_cause,
        "cause_detail": cause_detail,
        "blk_counts": {
            "年假返乡": len(blk_annual_leave),
            "寒假兼职受限": len(blk_winter_limit),
            "未提交": len(blk_unsubmitted),
            "窗口偏窄无效缺报": len(blk_win_issue),
            "常规休假不可用": len(blk_reg_off),
        },
    })

# ============ 7. 统计汇总计算（写入 stats.json） ============
total_emps = len(EMPLOYEES)
comp_counts = {k: sum(1 for v in EMP_AUDIT.values() if v["comp_cls"] == k) for k in ("完整申报", "部分申报", "未提交")}
assert sum(comp_counts.values()) == total_emps

invalid_by_code = {}
for r in INVALID_ROWS:
    invalid_by_code[r["win_code"]] = invalid_by_code.get(r["win_code"], 0) + 1

winter_emps = [e for e in EMPLOYEES if e[3] == "寒假兼职"]
winter_cert_pass = sum(1 for e in winter_emps if e[7] == "已通过")
winter_cert_fail = len(winter_emps) - winter_cert_pass
winter_minors = sum(1 for e in winter_emps if e[4] < MINOR_AGE)
winter_active_usable = sum(1 for e in winter_emps if e[7] == "已通过" and EMP_AUDIT[e[0]]["covered_shifts"] > 0)

total_slots = len(SLOT_RESULTS)
compliant_slots = sum(1 for s in SLOT_RESULTS if s["is_compliant"])
sufficient_slots = sum(1 for s in SLOT_RESULTS if s["cov_status"] == "充足")
tight_slots = sum(1 for s in SLOT_RESULTS if s["cov_status"] == "紧平衡")
gap_slots_list = [s for s in SLOT_RESULTS if s["cov_status"] == "缺口"]
gap_slots = len(gap_slots_list)
no_ft_risk_slots = [s for s in SLOT_RESULTS if s["no_ft_risk"]]

total_req_shifts = sum(s["req_cnt"] for s in SLOT_RESULTS)
total_avail_shifts = sum(s["avail_cnt"] for s in SLOT_RESULTS)
total_capped_avail = sum(min(s["avail_cnt"], s["req_cnt"]) for s in SLOT_RESULTS)
total_gap_headshifts = sum(s["gap_qty"] for s in SLOT_RESULTS)
total_c3_blocks = sum(s["c3_blocked_cnt"] for s in SLOT_RESULTS)
total_c4_blocks = sum(s["c4_blocked_cnt"] for s in SLOT_RESULTS)
c4_cert_blocks = sum(1 for b in EMP_SHIFT_BLOCKS if b["block_type"] == "C4-认证/年龄前置拦截" and "认证=" in b["detail"])
c4_age_blocks = sum(1 for b in EMP_SHIFT_BLOCKS if b["block_type"] == "C4-认证/年龄前置拦截" and "禁排晚班" in b["detail"])

by_store = {}
for st_id, st_name, region, cur, tz, _ in STORES:
    ss = [s for s in SLOT_RESULTS if s["store_id"] == st_id]
    st_emps = [e for e in EMPLOYEES if e[2] == st_id]
    by_store[st_id] = {
        "name": st_name,
        "region": region,
        "currency": cur,
        "emp_cnt": len(st_emps),
        "winter_cnt": sum(1 for e in st_emps if e[3] == "寒假兼职"),
        "slots": len(ss),
        "compliant": sum(1 for s in ss if s["is_compliant"]),
        "sufficient": sum(1 for s in ss if s["cov_status"] == "充足"),
        "tight": sum(1 for s in ss if s["cov_status"] == "紧平衡"),
        "gap": sum(1 for s in ss if s["cov_status"] == "缺口"),
        "rate_pct": round(sum(1 for s in ss if s["is_compliant"]) / len(ss) * 100, 1),
        "req_shifts": sum(s["req_cnt"] for s in ss),
        "avail_shifts": sum(s["avail_cnt"] for s in ss),
        "gap_headshifts": sum(s["gap_qty"] for s in ss),
        "no_ft_risk_cnt": sum(1 for s in ss if s["no_ft_risk"]),
    }

by_shift = {}
for sc, sname, s_str, e_str, *_ in SHIFTS:
    ss = [s for s in SLOT_RESULTS if s["shift_code"] == sc]
    by_shift[sc] = {
        "name": sname,
        "window": f"{s_str}-{e_str}",
        "slots": len(ss),
        "compliant": sum(1 for s in ss if s["is_compliant"]),
        "gap": sum(1 for s in ss if s["cov_status"] == "缺口"),
        "tight": sum(1 for s in ss if s["cov_status"] == "紧平衡"),
        "rate_pct": round(sum(1 for s in ss if s["is_compliant"]) / len(ss) * 100, 1),
        "req_shifts": sum(s["req_cnt"] for s in ss),
        "avail_shifts": sum(s["avail_cnt"] for s in ss),
        "gap_headshifts": sum(s["gap_qty"] for s in ss),
    }

dom_slots = [s for s in SLOT_RESULTS if s["store_id"] in DOMESTIC_STORES]
na_slots = [s for s in SLOT_RESULTS if s["store_id"] not in DOMESTIC_STORES]
by_region = {
    "国内直营": {
        "stores": 2,
        "slots": len(dom_slots),
        "compliant": sum(1 for s in dom_slots if s["is_compliant"]),
        "gap": sum(1 for s in dom_slots if s["cov_status"] == "缺口"),
        "tight": sum(1 for s in dom_slots if s["cov_status"] == "紧平衡"),
        "rate_pct": round(sum(1 for s in dom_slots if s["is_compliant"]) / len(dom_slots) * 100, 1),
        "gap_headshifts": sum(s["gap_qty"] for s in dom_slots),
    },
    "北美合作": {
        "stores": 3,
        "slots": len(na_slots),
        "compliant": sum(1 for s in na_slots if s["is_compliant"]),
        "gap": sum(1 for s in na_slots if s["cov_status"] == "缺口"),
        "tight": sum(1 for s in na_slots if s["cov_status"] == "紧平衡"),
        "rate_pct": round(sum(1 for s in na_slots if s["is_compliant"]) / len(na_slots) * 100, 1),
        "gap_headshifts": sum(s["gap_qty"] for s in na_slots),
    },
}

gap_cause_agg = {}
for s in gap_slots_list:
    gap_cause_agg[s["main_cause"]] = gap_cause_agg.get(s["main_cause"], 0) + 1

annual_leave_days = sum(1 for k, v in LEAVE_DAYS.items() if v[2] == "年假返乡")
total_leave_days = len(LEAVE_DAYS)

stats = {
    "scenario": {
        "brand": "棉朵BloomBaby",
        "title": "年货节前置筹备周员工可用时段核验",
        "week": "2026-01-19 ~ 2026-01-25",
        "benchmark_time": BENCHMARK_TIME,
        "cutoff_time": CUTOFF_TIME,
        "usd_cny": USD_CNY,
        "stores": 5,
        "days": 7,
        "shifts_per_day": 3,
        "total_slots": total_slots,
        "total_employees": total_emps,
    },
    "employees": {
        "total": total_emps,
        "by_type": {
            "全职": sum(1 for e in EMPLOYEES if e[3] == "全职"),
            "常态兼职": sum(1 for e in EMPLOYEES if e[3] == "常态兼职"),
            "寒假兼职": len(winter_emps),
        },
        "completeness": comp_counts,
        "submitted_total": total_emps - comp_counts["未提交"],
        "submitted_rate_pct": round((total_emps - comp_counts["未提交"]) / total_emps * 100, 1),
        "complete_rate_pct": round(comp_counts["完整申报"] / total_emps * 100, 1),
        "unsubmitted_ids": sorted(UNSUBMITTED_IDS),
        "partial_missing_days_ids": sorted(k for k, v in EMP_AUDIT.items() if v["comp_cls"] == "部分申报" and v["missing_days"] > 0),
        "partial_invalid_only_ids": sorted(k for k, v in EMP_AUDIT.items() if v["comp_cls"] == "部分申报" and v["missing_days"] == 0 and v["invalid_cnt"] > 0),
    },
    "windows": {
        "total_submission_rows": len(SUB_ROWS),
        "schedulable_rows": SCHEDULABLE_ROWS,
        "valid_window_rows": VALID_WINDOW_ROWS,
        "invalid_window_rows": len(INVALID_ROWS),
        "valid_rate_pct": round(VALID_WINDOW_ROWS / SCHEDULABLE_ROWS * 100, 1),
        "invalid_by_code": invalid_by_code,
    },
    "constraints": {
        "winter_pt_total": len(winter_emps),
        "winter_pt_cert_pass": winter_cert_pass,
        "winter_pt_cert_fail": winter_cert_fail,
        "winter_pt_minors": winter_minors,
        "winter_pt_active_usable": winter_active_usable,
        "annual_leave_emps": len({v[1] for v in APPROVED_LEAVES if v[2] == "年假返乡"}),
        "annual_leave_days": annual_leave_days,
        "total_leave_days": total_leave_days,
        "c3_conflict_person_days": sum(len(v["conflict_days"]) for v in EMP_AUDIT.values()),
        "c3_blocked_shifts": total_c3_blocks,
        "c4_blocked_shifts": total_c4_blocks,
        "c4_cert_blocked_shifts": c4_cert_blocks,
        "c4_age_blocked_shifts": c4_age_blocks,
    },
    "coverage": {
        "total_slots": total_slots,
        "compliant_slots": compliant_slots,
        "sufficient_slots": sufficient_slots,
        "tight_slots": tight_slots,
        "gap_slots": gap_slots,
        "slot_compliance_rate_pct": round(compliant_slots / total_slots * 100, 1),
        "total_req_headshifts": total_req_shifts,
        "total_avail_headshifts": total_avail_shifts,
        "total_capped_avail_headshifts": total_capped_avail,
        "capped_fill_rate_pct": round(total_capped_avail / total_req_shifts * 100, 1),
        "raw_supply_demand_ratio_pct": round(total_avail_shifts / total_req_shifts * 100, 1),
        "total_gap_headshifts": total_gap_headshifts,
        "no_ft_risk_slots_cnt": len(no_ft_risk_slots),
        "no_ft_risk_slot_ids": [s["slot_id"] for s in no_ft_risk_slots],
        "gap_slot_ids": [s["slot_id"] for s in gap_slots_list],
    },
    "by_store": by_store,
    "by_shift": by_shift,
    "by_region": by_region,
    "gap_cause_agg": gap_cause_agg,
}

# ============ 8. xlsx 样式助手 ============
DARK_HDR_FILL = PatternFill("solid", fgColor="1F4E78")
DARK_HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
NOTE_FONT = Font(size=9, color="595959", italic=True)
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP = Alignment(wrap_text=True, vertical="top")
GAP_FILL = PatternFill("solid", fgColor="FCE4D6")
TIGHT_FILL = PatternFill("solid", fgColor="FFF2CC")
OK_FILL = PatternFill("solid", fgColor="E2EFDA")


def put_table(ws, start_row, headers, data, fmts=None, widths=None, row_fill_fn=None):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=start_row, column=j, value=h)
        c.fill = DARK_HDR_FILL
        c.font = DARK_HDR_FONT
        c.border = THIN
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for i, row in enumerate(data):
        fill = row_fill_fn(row) if row_fill_fn else None
        for j, v in enumerate(row, 1):
            c = ws.cell(row=start_row + 1 + i, column=j, value=v)
            c.border = THIN
            c.alignment = WRAP
            if fill is not None:
                c.fill = fill
            if fmts and j in fmts:
                c.number_format = fmts[j]
    if widths:
        autowidth(ws, widths)
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(data)


def add_note(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = WRAP
    return row + 1


# ============ 9. 生成5份输入附件 xlsx ============

# --- 附件01_可用时段核验规则与参数.xlsx ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
write_title(ws, "附件01 · 棉朵BloomBaby 门店员工可用时段核验规则与参数", 6)
r = add_note(ws, 3, f"场景周期：年货节前置筹备周 2026-01-19（周一）~ 2026-01-25（周日），共5店×7天×3班次=105槽；在册员工52名（含10名寒假兼职）。")
r = add_note(ws, r, f"核验基准时间：{BENCHMARK_TIME}；申报采集截止：{CUTOFF_TIME}；所有时段均以各门店当地时间（Local Store Time, 24h制）申报与核验，跨时区不混算。")
r = add_note(ws, r, f"币种汇率基准：国内直营店（SH-S01/CD-S01）按人民币CNY，北美合作店（LA-P01/NY-P01/SEA-P01）按美元USD，统一折算汇率 USD/CNY = {USD_CNY:.2f}。")
autowidth(ws, [22, 24, 24, 24, 24, 24])

ws2 = wb.create_sheet("规则明细")
RULES = [
    ("R-01", "核验范围与班次定义", "覆盖5家门店（SH-S01/CD-S01/LA-P01/NY-P01/SEA-P01）2026-01-19~01-25共7天×每日3标准班次=105个班次槽位。每日标准班次：早班M(09:00-14:00,5h)、中班A(13:00-18:00,5h)、晚班E(17:00-22:00,5h)。周五至周日（01-23~01-25）为年货节前置周末峰值。", "全部5店105槽"),
    ("R-02", "申报完整性三分类", "按员工在7天周期的申报明细严格分为三类（互斥且加总=52）：①未提交=申报记录为0天（未出现在流水或系统导出未提交日志）；②完整申报=7天日期全覆盖，每日状态明确（可排班/不可用/休假）且所有“可排班”记录均无无效窗口；③部分申报=已提交至少1天但存在缺报日期（覆盖<7天），或虽填满7天但含≥1条无效窗口。", "52名员工"),
    ("R-03", "无效窗口五类判定", "仅对申报状态=“可排班”的记录执行窗口有效性校验，命中以下任一条件判为无效窗口（不可用于排班覆盖）：W1-起止倒挂/零时长（开始时间>=结束时间）；W2-格式缺失/无法解析（时段为空/待定/非法时间）；W3-过短碎片窗口（连续可用时长<3.0h）；W4-越界闭店时段（早于08:00或晚于22:30）；W5-未成年工晚班禁止（年龄<18周岁员工申报纯晚间窗口即开始>=16:00且结束>21:00直接整条判无效；若报含白天>=3h的长窗口如09:00-22:00/13:00-22:00，早中班仍有效，晚班在R-05 C4拦截）。", "全部可排班申报行"),
    ("R-04", "未提交不计覆盖", "未提交可用时段申报的员工，以及“部分申报”中缺报的具体日期，严禁默认视为“全天可用”，一律按可用=0人处理，不计入任何门店、日期、班次的覆盖人数。", "未提交及缺报日"),
    ("R-05", "班次覆盖四条件判定", "某员工在某日某班次计为“合规可用”，必须同时满足4个条件：C1-有效申报窗口（非未提交、当日已报“可排班”且通过R-03有效性校验）；C2-时段全包络（可用开始时间<=班次开始时间 且 可用结束时间>=班次结束时间，不接受半班拼接）；C3-无批假冲突（当日在附件04《年假返乡与已批休假台账》中无已批准休假记录，批假优先于误报窗口）；C4-认证与年龄前置（上岗认证状态=“已通过”，且若目标班次为晚班17:00-22:00须年满18周岁）。", "员工×日×班次"),
    ("R-06", "105槽覆盖判定与分级", "槽位合规可用人数=该店同时满足R-05四条件的员工数。余量=合规可用人数-需求人数。达标判定：余量>=0为“达标”（其中余量>=1为“充足”，余量=0为“紧平衡”）；余量<0为“缺口”（缺口人班次=|余量|）。结构性预警：若合规可用人数>0但全职可用人数=0，标记为“纯兼职无全职带班风险”。", "105班次槽位"),
    ("R-07", "缺口定位与成因归类", "对全部余量<0的缺口槽位，统计该店当日未覆盖该班次人员的具体阻断因子：结构性特殊因子按优先级 年假返乡冲击 > 寒假兼职受限(认证/年龄) > 未提交申报 > 窗口偏窄/无效/缺报（含缺报当日、W1~W4无效窗、起止未对齐标准班次09:00/13:00/17:00与14:00/18:00/22:00之非标准偏窄窗），其余仅报其他班次或常规休息归入常规休假/不可用；当结构性因子人数>=2或>=常规休假人数（或常规休假<=2且存在结构因子）时取最大结构性因子为主因，否则归因常规休假/不可用，并标注是否叠加周末峰值。", "全部缺口槽位"),
    ("R-08", "达标率与口径声明", "各项指标须严格标明分母：①员工提交率/完整率分母=52人；②申报窗口有效率分母=状态为“可排班”总记录条数；③105槽总体覆盖达标率分母=105槽；④分门店达标率分母=21槽/店，分班次达标率分母=35槽/班，国内直营分母=42槽、北美合作分母=63槽；⑤人班次有效满足率（封顶）=Σmin(可用,需求)/Σ需求人班次，须与总体供需比（Σ可用/Σ需求）区分，防止冗余槽位掩盖缺口。", "全局汇总口径"),
]
put_table(ws2, 1, ["规则编号", "规则名称", "规则内容与阈值", "适用范围"], RULES, widths=[10, 18, 108, 16])

ws3 = wb.create_sheet("门店与班次参数")
ST_ROWS = [[s[0], s[1], s[2], s[3], s[4], s[5], "早M:09:00-14:00 | 中A:13:00-18:00 | 晚E:17:00-22:00"] for s in STORES]
put_table(ws3, 1, ["门店代码", "门店名称", "区域类型", "本地币种", "门店时区", "营业时段", "标准三班次定义(当地24h)"], ST_ROWS, widths=[10, 18, 12, 10, 14, 14, 52])
wb.save(os.path.join(ATT, "附件01_可用时段核验规则与参数.xlsx"))

# --- 附件02_员工可用时段申报明细.xlsx ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
write_title(ws, "附件02 · 员工可用时段申报明细（2026-01-19 ~ 2026-01-25）", 6)
r = add_note(ws, 3, f"数据来源：门店排班系统可用时段申报模块导出（采集窗口 2026-01-05 09:00 ~ {CUTOFF_TIME}）。")
r = add_note(ws, r, "《员工日申报流水》包含47名已提交员工的逐日明细（共" + str(len(SUB_ROWS)) + "条）；未提交员工在《未提交系统导出日志》单列（5人），不得默认全天可用。")
r = add_note(ws, r, "说明：原始流水保留了员工真实填报噪声（起止倒挂、时间待定、过短碎片、越界闭店、未成年误报晚班、已批休假误报可排班），须按附件01 R-02~R-05逐条核验。")
autowidth(ws, [22, 24, 24, 24, 24, 24])

ws2 = wb.create_sheet("员工日申报流水")
SUB_TBL = [[r["rec_id"], r["emp_id"], r["name"], r["store_id"], r["submit_ts"], r["date"], r["weekday"],
            r["status"], r["avail_start"], r["avail_end"], r["remark"]] for r in SUB_ROWS]
put_table(ws2, 1, ["记录ID", "员工ID", "姓名", "所属门店", "提交时间", "申报日期", "星期", "申报状态", "可用开始", "可用结束", "员工备注"],
          SUB_TBL, widths=[12, 10, 14, 10, 17, 12, 8, 10, 10, 10, 34])

ws3 = wb.create_sheet("未提交系统导出日志")
UNSUB_TBL = [[eid, EMP_MAP[eid][1], EMP_MAP[eid][2], EMP_MAP[eid][3], "未提交", "0天", "系统未捕获申报记录，按R-04可用=0处理"] for eid in sorted(UNSUBMITTED_IDS)]
put_table(ws3, 1, ["员工ID", "姓名", "所属门店", "用工类型", "提交状态", "已报天数", "系统处理说明"],
          UNSUB_TBL, widths=[10, 14, 10, 12, 10, 10, 40])
wb.save(os.path.join(ATT, "附件02_员工可用时段申报明细.xlsx"))

# --- 附件03_门店需求与105班次槽位.xlsx ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
write_title(ws, "附件03 · 棉朵BloomBaby 年货节前置筹备周门店需求与105班次槽位", 6)
r = add_note(ws, 3, "需求周期：2026-01-19 ~ 2026-01-25（5店×7天×3班次=105槽）；其中 01-23(周五)~01-25(周日) 为年货节前置筹备周末峰值。")
r = add_note(ws, r, f"总需求人班次：{total_req_shifts} 人班次（每班次标准时长 5.0h，总需求工时 {total_req_shifts*5:.0f} 小时）。")
autowidth(ws, [22, 24, 24, 24, 24, 24])

ws2 = wb.create_sheet("105班次需求明细")
SLOT_IN_TBL = [[s["slot_id"], s["store_id"], s["store_name"], s["region"], s["date"], s["weekday"],
                "是" if s["is_peak"] else "否", s["shift_code"], s["shift_name"],
                s["shift_start"], s["shift_end"], s["dur_h"], s["req_cnt"], s["min_ft_hint"], s["role_note"]] for s in SLOTS]
put_table(ws2, 1, ["槽位ID", "门店代码", "门店名称", "区域", "日期", "星期", "周末峰值", "班次代码", "班次名称",
                   "班次开始", "班次结束", "班次时长h", "需求人数", "建议全职带班", "岗位需求说明"],
          SLOT_IN_TBL, widths=[18, 10, 16, 10, 12, 7, 9, 9, 9, 10, 10, 10, 9, 12, 22])

ws3 = wb.create_sheet("门店周需求汇总")
ST_DEM_ROWS = []
for st_id, st_name, region, cur, *_ in STORES:
    ss = [s for s in SLOTS if s["store_id"] == st_id]
    m_req = sum(s["req_cnt"] for s in ss if s["shift_code"] == "M")
    a_req = sum(s["req_cnt"] for s in ss if s["shift_code"] == "A")
    e_req = sum(s["req_cnt"] for s in ss if s["shift_code"] == "E")
    ST_DEM_ROWS.append([st_id, st_name, region, len(ss), m_req, a_req, e_req, m_req + a_req + e_req, (m_req + a_req + e_req) * 5.0])
put_table(ws3, 1, ["门店代码", "门店名称", "区域", "槽位数", "早班需求", "中班需求", "晚班需求", "周总需求人班次", "周总需求工时h"],
          ST_DEM_ROWS, widths=[10, 18, 10, 9, 10, 10, 10, 15, 15])
wb.save(os.path.join(ATT, "附件03_门店需求与105班次槽位.xlsx"))

# --- 附件04_员工主档与前置约束台账.xlsx ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
write_title(ws, "附件04 · 员工主档、寒假兼职认证及年假返乡台账（52人）", 6)
r = add_note(ws, 3, "包含52名在册员工主档（全职26、常态兼职16、寒假兼职10）、10名寒假兼职年货节上岗认证与年龄/晚班限制、以及国内老员工年假分批返乡等已批休假台账。")
r = add_note(ws, r, "前置规则：1）寒假兼职须“上岗认证状态=已通过”方可排班；2）年龄<18岁未成年工严禁安排晚班(17:00-22:00)；3）已批休假效力优先于员工App申报。")
autowidth(ws, [22, 24, 24, 24, 24, 24])

ws2 = wb.create_sheet("员工主档(52人)")
EMP_TBL = [[e[0], e[1], e[2], STORE_MAP[e[2]][1], e[3], e[4], "是(<18禁晚班)" if e[4] < MINOR_AGE else "否",
            e[5], e[6], e[7], e[8], e[9], e[10], STORE_MAP[e[2]][3], e[11]] for e in EMPLOYEES]
put_table(ws2, 1, ["员工ID", "姓名", "门店代码", "门店名称", "用工类型", "年龄", "未成年限制", "资历等级",
                   "岗位技能", "上岗认证状态", "认证日期", "周工时上限h", "时薪", "币种", "备注"],
          EMP_TBL, fmts={13: "#,##0.00"}, widths=[9, 14, 10, 16, 10, 7, 14, 12, 18, 12, 12, 12, 9, 7, 32])

ws3 = wb.create_sheet("年假返乡与已批休假台账")
LV_TBL = [[lv[0], lv[1], EMP_MAP[lv[1]][1], EMP_MAP[lv[1]][2], EMP_MAP[lv[1]][5], lv[2], lv[3], lv[4], lv[5],
           (datetime.strptime(lv[5], "%Y-%m-%d") - datetime.strptime(lv[4], "%Y-%m-%d")).days + 1, lv[6], lv[7]] for lv in APPROVED_LEAVES]
put_table(ws3, 1, ["假单ID", "员工ID", "姓名", "所属门店", "资历等级", "请假类型", "返乡批次", "开始日期", "结束日期", "天数", "审批状态", "说明"],
          LV_TBL, widths=[10, 9, 14, 10, 12, 10, 14, 12, 12, 7, 10, 38])
wb.save(os.path.join(ATT, "附件04_员工主档与前置约束台账.xlsx"))

# --- 附件05_任务单与核验标准.xlsx ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "任务单"
write_title(ws, "附件05 · 棉朵BloomBaby 年货节前置筹备周可用时段核验任务单", 6)
TASK_INFO = [
    ("任务背景", "2026年年货节前置筹备周（2026-01-19~01-25），棉朵BloomBaby全球5家线下门店（国内上海SH-S01/成都CD-S01、北美洛杉矶LA-P01/纽约NY-P01/西雅图SEA-P01）面临备货与周末消费峰值，同时国内资深老员工开启年假分批返乡，且门店新引入10名寒假兼职补充运力。现须在基准时间2026-01-13 09:00前完成52名员工可用时段核验与105个班次槽位覆盖评估。"),
    ("核心目标", "①完成52名员工申报完整性三分类（完整/部分/未提交）；②识别并剔除W1~W5五类无效窗口；③严格执行“未提交不计覆盖”与“批假优先”原则；④按R-05四条件判定员工×班次有效覆盖；⑤输出105槽覆盖矩阵与结构性缺口定位（区分年假返乡冲击与寒假兼职受限）；⑥明确各项达标率分子分母口径。"),
    ("输入附件", "附件01_可用时段核验规则与参数.xlsx；附件02_员工可用时段申报明细.xlsx；附件03_门店需求与105班次槽位.xlsx；附件04_员工主档与前置约束台账.xlsx；附件05_任务单与核验标准.xlsx。"),
    ("交付物", "员工可用时段核验报告.xlsx（7个Sheet：核验总览与口径 / 员工申报完整性核验 / 无效窗口与拦截明细 / 105槽覆盖矩阵 / 门店与班次汇总 / 缺口定位与成因分析 / 寒假兼职与返乡专项）。"),
    ("硬性约束", "严禁将未提交/缺报日视为全天可用；严禁让未认证寒假兼职或<18岁未成年工覆盖晚班；所有比率必须显式声明分母；所有数据必须可由附件01~04独立复算。"),
]
rr = 3
for k, v in TASK_INFO:
    ws.cell(row=rr, column=1, value=k).font = SECT_FONT
    ws.cell(row=rr, column=2, value=v).alignment = WRAP
    ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=6)
    rr += 1
ws.column_dimensions["A"].width = 14
for col in "BCDEF":
    ws.column_dimensions[col].width = 24

ws2 = wb.create_sheet("验收标准")
ACC = [
    ["AC-01", "申报完整性三分类", "52名员工精确划分为完整申报/部分申报/未提交，三类互斥且合计=52；部分申报区分缺报天数与含无效窗口"],
    ["AC-02", "无效窗口五类判定", "准确检出W1起止倒挂零时长、W2格式缺失、W3过短碎片(<3h)、W4越界闭店、W5未成年工纯晚间窗口全部无效记录"],
    ["AC-03", "未提交不计覆盖", "5名未提交员工及部分申报者的缺报日期一律按可用=0处理，绝不默认全天可用"],
    ["AC-04", "班次覆盖四条件", "严格按C1(有效窗)+C2(全包络)+C3(无批假冲突)+C4(认证通过且晚班>=18岁)判定，逐条列出C3/C4拦截清单"],
    ["AC-05", "105槽覆盖矩阵", "完整输出5店×7天×3班=105槽矩阵，含需求人数/合规可用人数/余量/状态(充足/紧平衡/缺口)/全职带班风险告警"],
    ["AC-06", "缺口定位与成因分析", "定位全部缺口槽位，按R-07规则归因（年假返乡冲击/寒假兼职受限/未提交/窗口问题/常规休假），对比国内vs北美差异"],
    ["AC-07", "达标率与口径声明", "员工提交率(52)、窗口有效率(可排班行)、105槽达标率(105)、门店(21)、班次(35)、封顶满足率与供需比全部标明分母"],
    ["AC-08", "全链路可复算", "交付物7个Sheet及汇报摘要中全部数值与附件01~04交叉复算一致，无隐藏参数"],
]
put_table(ws2, 1, ["编号", "验收项", "验收标准与复算口径"], ACC, widths=[9, 20, 92])

ws3 = wb.create_sheet("口径与成因声明")
CAUSE_DESC = [
    ["年假返乡冲击", "国内SH-S01/CD-S01资深老员工按第一批/第二批获批年假返乡，导致在岗熟练工供给下降", "结构性主因优先级1"],
    ["寒假兼职受限(认证/年龄)", "寒假兼职上岗认证未通过/培训中，或未满18周岁禁排晚班(17:00-22:00)引发的运力折损", "结构性主因优先级2"],
    ["未提交申报", "员工截止前未提交申报，依R-04强制可用=0导致的有效覆盖损失", "结构性主因优先级3"],
    ["窗口偏窄/无效/缺报", "申报命中W1~W4无效规则、缺报部分日期、或有效窗口时间偏窄未完整包络5h班次", "结构性主因优先级4"],
    ["常规休假/不可用", "员工正常周休、个人事假/病假导致的可用人员不足", "兜底因素(无结构因子主导时)"],
]
put_table(ws3, 1, ["成因分类", "定义与判定逻辑", "归因优先级"], CAUSE_DESC, widths=[24, 72, 26])
wb.save(os.path.join(ATT, "附件05_任务单与核验标准.xlsx"))

# ============ 10. 生成交付物：员工可用时段核验报告.xlsx（7个Sheet） ============
wb = openpyxl.Workbook()

# Sheet 1: 核验总览与口径
ws1 = wb.active
ws1.title = "核验总览与口径"
write_title(ws1, f"棉朵BloomBaby 年货节前置筹备周员工可用时段核验报告（基准 {BENCHMARK_TIME}）", 4)
add_note(ws1, 3, "周期：2026-01-19~01-25（5店×7天×3班=105槽，52人）；本表显式声明全部比率分母与核验口径。")
KPI_ROWS = [
    ["在册核验员工总数", total_emps, "52人", "SH-S01(12)/CD-S01(11)/LA-P01(10)/NY-P01(10)/SEA-P01(9)；全职26/常态兼职16/寒假兼职10"],
    ["申报提交人数与提交率", f"{total_emps - comp_counts['未提交']}人 ({pct(total_emps - comp_counts['未提交'], total_emps)})", "分母=52人", f"未提交 {comp_counts['未提交']}人（每店1名常态兼职），按R-04不计覆盖"],
    ["申报完整性三分类", f"完整 {comp_counts['完整申报']} / 部分 {comp_counts['部分申报']} / 未提交 {comp_counts['未提交']}", "分母=52人", f"完整率 {pct(comp_counts['完整申报'], total_emps)}；部分申报含缺报天数{len(stats['employees']['partial_missing_days_ids'])}人+报满7天但含无效窗{len(stats['employees']['partial_invalid_only_ids'])}人"],
    ["可排班窗口有效率", f"{VALID_WINDOW_ROWS}/{SCHEDULABLE_ROWS} ({pct(VALID_WINDOW_ROWS, SCHEDULABLE_ROWS)})", f"分母={SCHEDULABLE_ROWS}条可排班记录", f"剔除无效窗口 {len(INVALID_ROWS)} 条（W1={invalid_by_code.get('W1-起止倒挂/零时长',0)}, W2={invalid_by_code.get('W2-格式缺失/无法解析',0)}, W3={invalid_by_code.get('W3-过短碎片窗口',0)}, W4={invalid_by_code.get('W4-越界闭店时段',0)}, W5={invalid_by_code.get('W5-未成年工晚班禁止',0)}）"],
    ["批假冲突与前置拦截", f"C3批假拦截 {total_c3_blocks}人班次 / C4认证年龄拦截 {total_c4_blocks}人班次", "员工×班次匹配池", f"批假冲突 {stats['constraints']['c3_conflict_person_days']}人天（E-003/E-015/E-046）；C4含未认证拦截{c4_cert_blocks}人班次+未成年晚班拦截{c4_age_blocks}人班次"],
    ["105槽覆盖达标率", f"{compliant_slots}/{total_slots} ({pct(compliant_slots, total_slots)})", "分母=105槽", f"充足(余量≥1)={sufficient_slots}槽，紧平衡(余量=0)={tight_slots}槽，缺口(余量<0)={gap_slots}槽"],
    ["国内 vs 北美覆盖达标率", f"国内 {by_region['国内直营']['compliant']}/42 ({pct(by_region['国内直营']['compliant'], 42)}) | 北美 {by_region['北美合作']['compliant']}/63 ({pct(by_region['北美合作']['compliant'], 63)})", "分母=国内42槽 / 北美63槽", f"国内缺口{by_region['国内直营']['gap']}槽({by_region['国内直营']['gap_headshifts']}人班次)，北美缺口{by_region['北美合作']['gap']}槽({by_region['北美合作']['gap_headshifts']}人班次)"],
    ["总人班次有效满足率(封顶)", f"{total_capped_avail}/{total_req_shifts} ({pct(total_capped_avail, total_req_shifts)})", f"分母={total_req_shifts}需求人班次", f"总净缺口={total_gap_headshifts}人班次；原始总供需比={total_avail_shifts}/{total_req_shifts}={total_avail_shifts/total_req_shifts*100:.1f}%（含冗余槽溢出，不可替代封顶满足率）"],
    ["寒假兼职有效可用率", f"{winter_active_usable}/{len(winter_emps)} ({pct(winter_active_usable, len(winter_emps))})", "分母=10名寒假兼职", f"认证通过{winter_cert_pass}人(含3名17岁未成年禁晚班)、未认证{winter_cert_fail}人(E-011未通过/E-022培训中)"],
    ["国内老员工年假返乡损耗", f"{stats['constraints']['annual_leave_emps']}人 / {annual_leave_days}人天", "国内2店资深全职", "第一批2人(01-19~22) + 第二批4人(01-22~25撞峰值) + 全周1人(E-003)"],
    ["纯兼职无全职带班风险槽位", f"{len(no_ft_risk_slots)}/{total_slots} ({pct(len(no_ft_risk_slots), total_slots)})", "分母=105槽", f"全职可用=0人且仅靠兼职支撑的结构性隐患班次：{', '.join(s['slot_id'] for s in no_ft_risk_slots) or '无'}"],
]
put_table(ws1, 5, ["核验指标", "核验结果", "口径分母", "明细拆分与业务说明"], KPI_ROWS, widths=[28, 38, 24, 72])

# Sheet 2: 员工申报完整性核验
ws2 = wb.create_sheet("员工申报完整性核验")
write_title(ws2, "52名员工可用时段申报完整性与覆盖贡献核验表", 15)
EMP_OUT = []
for eid in [e[0] for e in EMPLOYEES]:
    a = EMP_AUDIT[eid]
    EMP_OUT.append([
        a["emp_id"], a["name"], a["store_id"], a["emp_type"], a["age"], a["cert_status"],
        a["days_submitted"], a["missing_days"], a["sched_days"], a["off_days"], a["invalid_cnt"],
        len(a["conflict_days"]), a["comp_cls"], a["covered_shifts"],
        f"C3拦{a['blocked_c3_shifts']}/C4拦{a['blocked_c4_shifts']}" if (a["blocked_c3_shifts"] or a["blocked_c4_shifts"]) else "正常"
    ])
put_table(ws2, 3, ["员工ID", "姓名", "门店", "用工类型", "年龄", "上岗认证", "已报天数", "缺报天数", "可排班天数", "休假/不可用天数",
                   "无效窗口数", "批假冲突天", "完整性三分类", "合规贡献班次数", "前置拦截备注"],
          EMP_OUT, widths=[9, 14, 9, 10, 6, 10, 9, 9, 10, 12, 10, 10, 11, 13, 18])

# Sheet 3: 无效窗口与拦截明细
ws3 = wb.create_sheet("无效窗口与拦截明细")
write_title(ws3, f"无效窗口(W1~W5={len(INVALID_ROWS)}条)、未提交({len(UNSUBMITTED_IDS)}人)及C3/C4拦截({len(EMP_SHIFT_BLOCKS)}人班次)审计清单", 8)
INV_TBL = [[r["rec_id"], r["emp_id"], r["name"], r["store_id"], r["date"], f"{r['avail_start']}~{r['avail_end']}", r["win_code"], r["win_reason"]] for r in INVALID_ROWS]
r_next = put_table(ws3, 3, ["记录ID", "员工ID", "姓名", "门店", "申报日期", "原申报时段", "规则编号", "无效判定原因"],
                   INV_TBL, widths=[12, 9, 14, 9, 12, 16, 22, 46])
ws3.cell(row=r_next + 1, column=1, value="C3批假冲突 与 C4认证/年龄前置拦截明细（本来窗口满足但被前置约束否决）").font = SECT_FONT
BLK_TBL = [[b["slot_id"], b["store_id"], b["date"], b["shift"], b["emp_id"], b["name"], b["block_type"], b["detail"]] for b in EMP_SHIFT_BLOCKS]
put_table(ws3, r_next + 2, ["槽位ID", "门店", "日期", "班次", "员工ID", "姓名", "拦截类型", "判定依据详情"],
          BLK_TBL, widths=[18, 9, 12, 8, 9, 14, 22, 52])

# Sheet 4: 105槽覆盖矩阵
ws4 = wb.create_sheet("105槽覆盖矩阵")
write_title(ws4, f"5店×7天×3班 = 105班次槽位可用时段覆盖核验矩阵（达标 {compliant_slots}/105）", 20)
MAT_TBL = [[
    s["slot_id"], s["store_id"], s["region"], s["date"], s["weekday"], "是" if s["is_peak"] else "否",
    s["shift_name"], f"{s['shift_start']}-{s['shift_end']}", s["req_cnt"], s["raw_cover"],
    s["c3_blocked_cnt"], s["c4_blocked_cnt"], s["avail_cnt"], s["ft_cnt"], s["margin"],
    s["cov_status"], "纯兼职风险" if s["no_ft_risk"] else "正常",
    s["avail_emps_str"], s["main_cause"], s["cause_detail"]
] for s in SLOT_RESULTS]
def slot_row_fill(row):
    if row[15] == "缺口":
        return GAP_FILL
    if row[15] == "紧平衡":
        return TIGHT_FILL
    return OK_FILL

put_table(ws4, 3, ["槽位ID", "门店", "区域", "日期", "星期", "峰值", "班次", "时段", "需求人数", "原始窗包络数",
                   "C3批假拦截", "C4资质拦截", "合规可用人数", "全职可用数", "余量", "覆盖状态", "带班风险",
                   "合规可用人员清单", "缺口主因", "成因与冗余详情"],
          MAT_TBL, widths=[18, 9, 10, 11, 7, 6, 7, 13, 9, 11, 10, 10, 11, 10, 7, 9, 11, 44, 22, 36],
          row_fill_fn=slot_row_fill)

# Sheet 5: 门店与班次汇总
ws5 = wb.create_sheet("门店与班次汇总")
write_title(ws5, "分门店（21槽/店）、分区域（42/63槽）与分班次（35槽/班）覆盖达标率汇总", 15)
ST_AGG_TBL = []
for st_id, *_ in STORES:
    v = by_store[st_id]
    ST_AGG_TBL.append([st_id, v["name"], v["region"], v["emp_cnt"], v["winter_cnt"], v["slots"],
                       v["compliant"], v["sufficient"], v["tight"], v["gap"],
                       pct(v["compliant"], v["slots"]), v["req_shifts"], v["avail_shifts"], v["gap_headshifts"], v["no_ft_risk_cnt"]])
ST_AGG_TBL.append(["合计", "5家门店汇总", "全渠道", total_emps, len(winter_emps), total_slots,
                   compliant_slots, sufficient_slots, tight_slots, gap_slots,
                   pct(compliant_slots, total_slots), total_req_shifts, total_avail_shifts, total_gap_headshifts, len(no_ft_risk_slots)])
r5 = put_table(ws5, 3, ["门店代码", "门店名称", "区域", "员工数", "寒假兼职", "总槽位(分母)", "达标槽位", "充足槽位",
                        "紧平衡槽位", "缺口槽位", "槽位达标率", "总需求人班次", "可用人班次", "缺口人班次", "纯兼职告警槽"],
               ST_AGG_TBL, widths=[10, 16, 10, 8, 9, 12, 9, 9, 10, 9, 16, 12, 12, 11, 12])

ws5.cell(row=r5 + 1, column=1, value="分班次维度汇总（早/中/晚各35槽）").font = SECT_FONT
SH_AGG_TBL = []
for sc, *_ in SHIFTS:
    v = by_shift[sc]
    SH_AGG_TBL.append([sc, v["name"], v["window"], v["slots"], v["compliant"], v["tight"], v["gap"],
                       pct(v["compliant"], v["slots"]), v["req_shifts"], v["avail_shifts"], v["gap_headshifts"]])
r5b = put_table(ws5, r5 + 2, ["班次", "名称", "时段", "总槽位(分母)", "达标槽位", "紧平衡", "缺口槽位", "槽位达标率",
                             "总需求人班次", "可用人班次", "缺口人班次"],
                SH_AGG_TBL, widths=[8, 9, 14, 12, 9, 9, 9, 16, 12, 12, 11])

ws5.cell(row=r5b + 1, column=1, value="分区域维度汇总（国内直营42槽 vs 北美合作63槽）").font = SECT_FONT
RG_AGG_TBL = [[k, v["stores"], v["slots"], v["compliant"], v["tight"], v["gap"], pct(v["compliant"], v["slots"]), v["gap_headshifts"]]
              for k, v in by_region.items()]
put_table(ws5, r5b + 2, ["区域", "门店数", "总槽位(分母)", "达标槽位", "紧平衡", "缺口槽位", "槽位达标率", "缺口人班次"],
          RG_AGG_TBL, widths=[12, 9, 12, 9, 9, 9, 16, 12])

# Sheet 6: 缺口定位与成因分析
ws6 = wb.create_sheet("缺口定位与成因分析")
write_title(ws6, f"覆盖缺口逐槽定位（{gap_slots}槽，共缺{total_gap_headshifts}人班次）与结构性成因分析", 13)
GAP_TBL = []
for s in gap_slots_list:
    adv = "跨店借调/老员工错峰延后" if "年假返乡" in s["main_cause"] else (
          "加急完成认证或调成年兼职顶晚班" if "寒假兼职" in s["main_cause"] else (
          "催办未提交人员补报或临时增援" if "未提交" in s["main_cause"] else "沟通窗口微调延长1~2h或调整早晚班"))
    GAP_TBL.append([s["slot_id"], s["store_id"], s["region"], s["date"], s["weekday"], "峰值" if s["is_peak"] else "平峰",
                    s["shift_name"], s["req_cnt"], s["avail_cnt"], s["gap_qty"], s["main_cause"], s["cause_detail"], adv])
r6 = put_table(ws6, 3, ["槽位ID", "门店", "区域", "日期", "星期", "平/峰", "班次", "需求", "合规可用", "缺口人数", "缺口主因", "阻塞因子拆解", "调度补位建议"],
               GAP_TBL, widths=[18, 9, 10, 11, 7, 7, 7, 7, 9, 9, 22, 42, 32])

ws6.cell(row=r6 + 1, column=1, value="缺口主因结构分布").font = SECT_FONT
CAUSE_SUM_TBL = [[k, v, pct(v, gap_slots)] for k, v in sorted(gap_cause_agg.items(), key=lambda kv: -kv[1])]
put_table(ws6, r6 + 2, ["缺口主因", "涉及缺口槽位数", f"占缺口槽位比(分母={gap_slots})"], CAUSE_SUM_TBL, widths=[26, 14, 24])

# Sheet 7: 寒假兼职与返乡专项
ws7 = wb.create_sheet("寒假兼职与返乡专项")
write_title(ws7, "10名寒假兼职前置认证/年龄约束审计 & 国内老员工年假分批返乡冲击台账", 12)
WT_TBL = []
for e in winter_emps:
    a = EMP_AUDIT[e[0]]
    lim = "禁排晚班(<18岁)" if e[4] < MINOR_AGE else ("认证未过全禁排" if e[7] != "已通过" else "无前置限制")
    WT_TBL.append([e[0], e[1], e[2], e[4], e[7], a["comp_cls"], a["invalid_cnt"], a["covered_shifts"], a["blocked_c4_shifts"], lim])
r7 = put_table(ws7, 3, ["员工ID", "姓名", "门店", "年龄", "上岗认证", "申报完整性", "无效窗口数", "合规贡献班次", "C4拦截班次", "约束结论"],
               WT_TBL, widths=[9, 14, 9, 7, 10, 11, 10, 12, 12, 22])

ws7.cell(row=r7 + 1, column=1, value="国内老员工年假分批返乡与全周休假冲击台账").font = SECT_FONT
AL_TBL = []
for lv in APPROVED_LEAVES:
    if lv[2] != "年假返乡":
        continue
    e = EMP_MAP[lv[1]]
    a = EMP_AUDIT[lv[1]]
    days = (datetime.strptime(lv[5], "%Y-%m-%d") - datetime.strptime(lv[4], "%Y-%m-%d")).days + 1
    AL_TBL.append([lv[0], lv[1], e[1], e[2], e[5], lv[3], lv[4], lv[5], days, len(a["conflict_days"]), a["blocked_c3_shifts"], lv[7]])
put_table(ws7, r7 + 2, ["假单ID", "员工ID", "姓名", "门店", "资历", "返乡批次", "开始", "结束", "返乡天数", "App误报冲突天", "C3拦截班次", "影响说明"],
          AL_TBL, widths=[10, 9, 10, 9, 12, 14, 11, 11, 9, 13, 12, 34])

wb.save(os.path.join(DEL, "员工可用时段核验报告.xlsx"))

with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("attachments:", sorted(os.listdir(ATT)))
print("deliverables:", sorted(os.listdir(DEL)))
print("stats summary:", json.dumps(stats, ensure_ascii=False, indent=1))
