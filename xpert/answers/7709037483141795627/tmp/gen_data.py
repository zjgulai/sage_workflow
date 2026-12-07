#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037483141795627 · 组织与零售人力规划工作流 > 规划门店人力供给（P1，meta_hit=true）
品牌宇宙：棉朵BloomBaby（国内直营旗舰店 SH-S01 / CD-S01 + 华南春节快闪店 SZ-P01）
规划窗口：2026-01-26 ~ 2026-02-08（14天，2026年春节年货节核心双周，周一至周日完整两周）
汇率/币种：全人民币 CNY（紧邻 2026-02-16~02-19 除夕~初三法定300%三薪窗，单列三薪联动敏感性测算）

与同 s3 姊妹题 T4（7709037523147132708）彻底区分：
- 本题 T2：国内 2 直营旗舰店 + 1 华南春节快闪店，CNY 口径，春节年货节返乡请假冲击 + 寒假兼职折算 + 区域借调/快闪短招/全职加班组合优化 + 紧邻法定三薪窗预算联动。
- T4：北美 3 合作店（LA-P01/NY-P01/SEA-P01），USD 口径，2026 春季母亲节预热与高校期末考兼职骤降场景。

输入：attachments/ 5 份 xlsx；输出：deliverables/门店人力供给规划表.xlsx + tmp/stats.json
"""
import json
import math
import os
import sys
from datetime import datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from xlsx_common import autowidth, pct, style_header, wrap_all, write_title  # noqa: F401

TID = "7709037483141795627"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)


def r2(val):
    return float(Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def rsum2(xs):
    return float(sum((Decimal(str(x)) for x in xs), Decimal("0")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def r1(val):
    return float(Decimal(str(val)).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))


# ============ 1. 规划周期与日期元数据 ============
START_DATE = datetime(2026, 1, 26)
DAYS = []
WEEKDAY_CN = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]
DATE_TAGS = {
    "2026-01-26": ("腊八年货节启幕", False),
    "2026-01-27": ("年货节工作日", False),
    "2026-01-28": ("年货节工作日", False),
    "2026-01-29": ("年货节工作日", False),
    "2026-01-30": ("周五礼品预热", False),
    "2026-01-31": ("第一周末高峰", True),
    "2026-02-01": ("第一周末高峰", True),
    "2026-02-02": ("Week2返乡离岗启动", False),
    "2026-02-03": ("春运备货工作日", False),
    "2026-02-04": ("春运备货工作日", False),
    "2026-02-05": ("大件礼盒集采日", False),
    "2026-02-06": ("小年前周五冲刺", False),
    "2026-02-07": ("第二周末冲刺高峰", True),
    "2026-02-08": ("第二周末收官高峰", True),
}
for i in range(14):
    dt = START_DATE + timedelta(days=i)
    ds = dt.strftime("%Y-%m-%d")
    wd = WEEKDAY_CN[dt.weekday()]
    tag, is_wknd = DATE_TAGS[ds]
    wk = "Week 1" if i < 7 else "Week 2"
    DAYS.append(dict(idx=i, date=ds, weekday=wd, is_weekend=is_wknd, tag=tag, week=wk))
DATE_LIST = [d["date"] for d in DAYS]
DATE_INFO = {d["date"]: d for d in DAYS}

# ============ 2. 门店档案与规则参数（附件01 & 附件04） ============
STD_SHIFT_H = 8.0
POOLS = ["一线导购", "收银", "支持"]

STORES = {
    "SH-S01": {
        "name": "上海静安直营旗舰店",
        "city": "上海",
        "type": "直营旗舰店",
        "hours": "10:00-22:00",
        "has_mid_shift": True,
        "cap_full": 60,
        "cap_early": 42,
        "cap_late": 42,
        "floor_early": 2,
        "floor_late": 2,
        "cash_base": 2,
        "cash_thr_traffic": 280,
        "cash_thr_tx": 115,
        "sup_base": 1,
        "sup_fixed": False,
        "sup_thr_o2o": 90,
        "peak_thr": 330,
        "borrow_daily_h": 8.0,
        "borrow_biweek_h": 48.0,
        "borrow_rate": 42.0,
        "temp_daily_h": 16.0,
    },
    "CD-S01": {
        "name": "成都春熙直营旗舰店",
        "city": "成都",
        "type": "直营旗舰店",
        "hours": "10:00-22:00",
        "has_mid_shift": True,
        "cap_full": 55,
        "cap_early": 38,
        "cap_late": 38,
        "floor_early": 2,
        "floor_late": 2,
        "cash_base": 2,
        "cash_thr_traffic": 250,
        "cash_thr_tx": 105,
        "sup_base": 1,
        "sup_fixed": False,
        "sup_thr_o2o": 80,
        "peak_thr": 290,
        "borrow_daily_h": 8.0,
        "borrow_biweek_h": 40.0,
        "borrow_rate": 36.0,
        "temp_daily_h": 16.0,
    },
    "SZ-P01": {
        "name": "深圳万象天地春节快闪店",
        "city": "深圳",
        "type": "春节快闪店",
        "hours": "10:00-22:00",
        "has_mid_shift": False,
        "cap_full": 65,
        "cap_early": 45,
        "cap_late": 42,
        "floor_early": 1,
        "floor_late": 2,
        "cash_base": 2,
        "cash_thr_traffic": 220,
        "cash_thr_tx": 95,
        "sup_base": 1,
        "sup_fixed": True,  # 快闪店固定1班/日（大件直发深圳云仓）
        "sup_thr_o2o": 9999,
        "peak_thr": 240,
        "borrow_daily_h": 0.0,
        "borrow_biweek_h": 0.0,
        "borrow_rate": 0.0,
        "temp_daily_h": 16.0,
    },
}
STORE_ORDER = ["SH-S01", "CD-S01", "SZ-P01"]

# 费率（CNY/h）
BASE_RATE = {
    ("SH-S01", "一线导购"): 35.0,
    ("SH-S01", "收银"): 36.0,
    ("SH-S01", "支持"): 32.0,
    ("CD-S01", "一线导购"): 28.0,
    ("CD-S01", "收银"): 29.0,
    ("CD-S01", "支持"): 26.0,
    ("SZ-P01", "一线导购"): 34.0,
    ("SZ-P01", "收银"): 35.0,
    ("SZ-P01", "支持"): 31.0,
}
TEMP_RATE = {
    # (store, is_weekend) -> CNY/h（仅限一线导购）
    ("SH-S01", False): 38.0,
    ("SH-S01", True): 45.0,
    ("CD-S01", False): 30.0,
    ("CD-S01", True): 36.0,
    ("SZ-P01", False): 37.0,
    ("SZ-P01", True): 44.0,
}

# ============ 3. 分日分时段客流与业务预测（附件03，42条） ============
# (date, store, early_10_14, mid_14_18, late_18_22, tx_cnt, o2o_pkg)
RAW_FORECAST = [
    # SH-S01 上海静安直营旗舰店 (cap_full=60, cap_early=42, cap_late=42, peak_thr=330)
    ("2026-01-26", "SH-S01", 80, 175, 115, 146, 98),   # 370 高峰 -> 中班2
    ("2026-01-27", "SH-S01", 56, 96, 78, 98, 64),      # 230
    ("2026-01-28", "SH-S01", 52, 92, 76, 94, 62),      # 220
    ("2026-01-29", "SH-S01", 58, 100, 82, 102, 68),    # 240
    ("2026-01-30", "SH-S01", 66, 122, 98, 120, 84),    # 286 (收银+1)
    ("2026-01-31", "SH-S01", 84, 196, 124, 168, 122),  # 404 高峰 -> 中班2
    ("2026-02-01", "SH-S01", 82, 184, 120, 160, 116),  # 386 高峰 -> 中班2
    ("2026-02-02", "SH-S01", 58, 106, 84, 106, 72),    # 248
    ("2026-02-03", "SH-S01", 64, 118, 94, 116, 78),    # 276 (收银+1)
    ("2026-02-04", "SH-S01", 68, 124, 98, 122, 84),    # 290 (收银+1)
    ("2026-02-05", "SH-S01", 78, 162, 112, 144, 102),  # 352 高峰 -> 中班1
    ("2026-02-06", "SH-S01", 84, 180, 122, 158, 112),  # 386 高峰 -> 中班2
    ("2026-02-07", "SH-S01", 106, 212, 142, 188, 136), # 460 高峰 -> 中班1
    ("2026-02-08", "SH-S01", 96, 198, 126, 174, 126),  # 420 高峰 -> 中班1

    # CD-S01 成都春熙直营旗舰店 (cap_full=55, cap_early=38, cap_late=38, peak_thr=290)
    ("2026-01-26", "CD-S01", 70, 154, 106, 128, 86),   # 330 高峰 -> 中班1
    ("2026-01-27", "CD-S01", 48, 84, 68, 86, 54),      # 200
    ("2026-01-28", "CD-S01", 46, 80, 66, 82, 52),      # 192
    ("2026-01-29", "CD-S01", 50, 88, 72, 90, 58),      # 210
    ("2026-01-30", "CD-S01", 58, 108, 86, 108, 74),    # 252 (收银+1)
    ("2026-01-31", "CD-S01", 74, 174, 112, 148, 104),  # 360 高峰 -> 中班2
    ("2026-02-01", "CD-S01", 72, 162, 108, 140, 100),  # 342 高峰 -> 中班2
    ("2026-02-02", "CD-S01", 52, 92, 74, 94, 62),      # 218
    ("2026-02-03", "CD-S01", 58, 104, 84, 106, 68),    # 246 (收银+1)
    ("2026-02-04", "CD-S01", 62, 110, 88, 112, 76),    # 260 (收银+1)
    ("2026-02-05", "CD-S01", 70, 148, 104, 128, 88),   # 322 高峰 -> 中班1
    ("2026-02-06", "CD-S01", 74, 162, 110, 140, 96),   # 346 高峰 -> 中班2
    ("2026-02-07", "CD-S01", 88, 196, 132, 164, 116),  # 416 高峰 -> 中班1
    ("2026-02-08", "CD-S01", 82, 182, 114, 156, 110),  # 378 高峰 -> 中班1

    # SZ-P01 深圳万象天地春节快闪店 (cap_full=65, cap_early=45, cap_late=42, peak_thr=240, 无中班并入晚班)
    ("2026-01-26", "SZ-P01", 48, 112, 108, 108, 62),   # 268 高峰
    ("2026-01-27", "SZ-P01", 36, 66, 74, 76, 44),      # 176
    ("2026-01-28", "SZ-P01", 34, 64, 72, 72, 42),      # 170
    ("2026-01-29", "SZ-P01", 38, 70, 78, 80, 46),      # 186
    ("2026-01-30", "SZ-P01", 44, 86, 92, 96, 56),      # 222 (收银+1)
    ("2026-01-31", "SZ-P01", 58, 142, 124, 134, 82),   # 324 高峰 (并入晚班)
    ("2026-02-01", "SZ-P01", 56, 132, 118, 128, 78),   # 306 高峰
    ("2026-02-02", "SZ-P01", 40, 74, 80, 84, 48),      # 194
    ("2026-02-03", "SZ-P01", 42, 78, 82, 88, 52),      # 202
    ("2026-02-04", "SZ-P01", 44, 84, 92, 95, 54),      # 220 (收银+1)
    ("2026-02-05", "SZ-P01", 52, 116, 106, 110, 64),   # 274 高峰
    ("2026-02-06", "SZ-P01", 56, 126, 114, 120, 72),   # 296 高峰
    ("2026-02-07", "SZ-P01", 62, 158, 130, 146, 92),   # 350 高峰 (并入晚班)
    ("2026-02-08", "SZ-P01", 60, 148, 124, 140, 86),   # 332 高峰 (并入晚班)
]

# ============ 4. 员工花名册与逐日可用工时（附件02，42人） ============
def build_roster():
    # status codes: 'W'=在岗(std_h), 'R'=轮休(0), 'H'=返乡年假(0), 'S'=病事假(0), 'T'=培训期(0), 'Q'=离职停班(0), 'P'=待到岗(0)
    def pat(seq):
        assert len(seq) == 14
        return list(seq)

    staff = [
        # ---- SH-S01 (17人: 10 FT + 7 PT) ----
        ("EMP-SH-01", "陈思敏", "SH-S01", "FT", "一线导购", 8.0, "收银", "资深导购（做五休二）",
         pat("WRRWWWWWRRWWWW")),
        ("EMP-SH-02", "周嘉怡", "SH-S01", "FT", "一线导购", 8.0, "无", "资深导购（做五休二）",
         pat("WWRRWWWRRWWWWW")),
        ("EMP-SH-03", "林俊杰", "SH-S01", "FT", "一线导购", 8.0, "支持", "全职导购（做五休二）",
         pat("RWWWRWWRWWWRWW")),
        ("EMP-SH-04", "吴晓彤", "SH-S01", "FT", "一线导购", 8.0, "无", "全职导购（做五休二）",
         pat("WWWRRWWWWWRRWW")),
        ("EMP-SH-05", "徐志明", "SH-S01", "FT", "一线导购", 8.0, "无", "离职交接期：仅出勤至01-31，02-01起停班",
         pat("WWRWWWQQQQQQQQ")),
        ("EMP-SH-06", "何美琪", "SH-S01", "FT", "一线导购", 8.0, "无", "新员工：01-26~01-27总部实操培训(0h)，01-28起上岗",
         pat("TTWWWWWRWWWWRW")),
        ("EMP-SH-PT01", "张宇航", "SH-S01", "PT", "一线导购", 6.0, "无", "寒假兼职长班6h（折算0.75班次/日）",
         pat("WRWWWWWWRWWWWW")),
        ("EMP-SH-PT02", "刘诗雨", "SH-S01", "PT", "一线导购", 6.0, "无", "寒假兼职长班6h（折算0.75班次/日）",
         pat("WWRWWWWWWRWWWW")),
        ("EMP-SH-PT03", "王泽轩", "SH-S01", "PT", "一线导购", 4.0, "无", "寒假兼职半日4h（折算0.50班次/日，重点补周中轮休及W2）",
         pat("RWWWRWWRWWWRWW")),
        ("EMP-SH-PT04", "赵若溪", "SH-S01", "PT", "一线导购", 4.0, "无", "寒假兼职半日4h（折算0.50班次/日，重点补高峰日）",
         pat("WRRRWWWRRRWWWW")),
        # 收银 (2 FT + 2 PT)
        ("EMP-SH-07", "孙丽娜", "SH-S01", "FT", "收银", 8.0, "一线导购", "主收银（做五休二）",
         pat("WRRWWWWRRWWWWW")),
        ("EMP-SH-08", "冯佳琪", "SH-S01", "FT", "收银", 8.0, "无", "全职收银：02-04~02-06病休事假3天(0h)",
         pat("WWWRRWWWWSSSWW")),
        ("EMP-SH-PT05", "郭子墨", "SH-S01", "PT", "收银", 6.0, "无", "收银兼职长班6h（0.75班次/日）",
         pat("WWRWWWWWWRWWWW")),
        ("EMP-SH-PT07", "宋佳音", "SH-S01", "PT", "收银", 4.0, "无", "收银周末半日兼职4h（0.50班次/日）",
         pat("WRRRWWWRRRWWWW")),
        # 支持 (2 FT + 1 PT)
        ("EMP-SH-09", "马建国", "SH-S01", "FT", "支持", 8.0, "一线导购", "后仓理货与O2O拣货（做五休二）",
         pat("WWRRWWWWWRRWWW")),
        ("EMP-SH-10", "杨明宇", "SH-S01", "FT", "支持", 8.0, "无", "后仓理货（做五休二，错开休假）",
         pat("RRWWWWWRRWWWWW")),
        ("EMP-SH-PT06", "黄可馨", "SH-S01", "PT", "支持", 4.0, "无", "周末打包兼职4h（0.50班次，限周五至周日及高峰）",
         pat("WRRRWWWRRRWWWW")),

        # ---- CD-S01 (14人: 8 FT + 6 PT) ----
        ("EMP-CD-01", "李静雯", "CD-S01", "FT", "一线导购", 8.0, "收银", "资深导购（做五休二）",
         pat("WWRRWWWRRWWWWW")),
        ("EMP-CD-02", "张浩然", "CD-S01", "FT", "一线导购", 8.0, "支持", "全职导购（做五休二）",
         pat("RWWWRWWRWWWRWW")),
        ("EMP-CD-03", "唐婉清", "CD-S01", "FT", "一线导购", 8.0, "无", "全职导购（做五休二）",
         pat("WRRWWWWWWRRWWW")),
        ("EMP-CD-04", "罗文博", "CD-S01", "FT", "一线导购", 8.0, "无", "川南返乡员工：02-02起提前返乡年假(0h)",
         pat("WWWRRWWHHHHHHH")),
        ("EMP-CD-05", "邓雅琪", "CD-S01", "FT", "一线导购", 8.0, "无", "省外返乡员工：02-02起提前返乡年假(0h)",
         pat("WWRRWWWHHHHHHH")),
        ("EMP-CD-PT01", "曾子涵", "CD-S01", "PT", "一线导购", 6.0, "无", "寒假兼职长班6h（折算0.75班次/日）",
         pat("WRWWWWWWWRWWWW")),
        ("EMP-CD-PT02", "谢欣怡", "CD-S01", "PT", "一线导购", 6.0, "无", "寒假兼职长班6h（折算0.75班次/日）",
         pat("WWRWWWWWWRWWWW")),
        ("EMP-CD-PT03", "彭雨晨", "CD-S01", "PT", "一线导购", 4.0, "无", "寒假兼职半日4h（折算0.50班次/日，补周中与高峰）",
         pat("RWWWRWWRWWWRWW")),
        # 收银 (2 FT + 2 PT)
        ("EMP-CD-06", "蔡敏敏", "CD-S01", "FT", "收银", 8.0, "一线导购", "主收银（做五休二）",
         pat("WRRWWWWRRWWWWW")),
        ("EMP-CD-07", "胡俊峰", "CD-S01", "FT", "收银", 8.0, "无", "全职收银：02-07~02-08返乡前事假2天(0h)",
         pat("WWWRRWWWWWRWHH")),
        ("EMP-CD-PT04", "范思琪", "CD-S01", "PT", "收银", 6.0, "无", "收银兼职长班6h（0.75班次/日）",
         pat("WWRWWWWWWWRWWW")),
        ("EMP-CD-PT05", "田雨泽", "CD-S01", "PT", "收银", 4.0, "无", "收银周末兼职4h（0.50班次/日）",
         pat("WRRRWWWRRRWWWW")),
        # 支持 (2 FT)
        ("EMP-CD-08", "廖志伟", "CD-S01", "FT", "支持", 8.0, "无", "后仓及O2O打包（做五休二）",
         pat("WRRWWWWWWRRWWW")),
        ("EMP-CD-09", "肖文静", "CD-S01", "FT", "支持", 8.0, "无", "后仓及O2O打包（做五休二，错开休假）",
         pat("RRWWWWWRRWWWWW")),

        # ---- SZ-P01 (12人: 6 FT + 6 PT) ----
        ("EMP-SZ-01", "陈伟强", "SZ-P01", "FT", "一线导购", 8.0, "收银", "快闪店驻场主管兼导购（做五休二）",
         pat("WWRRWWWRRWWWWW")),
        ("EMP-SZ-02", "梁晓雪", "SZ-P01", "FT", "一线导购", 8.0, "无", "快闪店全职导购（做五休二）",
         pat("WRRWWWWWWWRRWW")),
        ("EMP-SZ-05", "周明哲", "SZ-P01", "FT", "一线导购", 8.0, "无", "华南快闪派驻全职导购（做五休二）",
         pat("WWWRRWWWRRWWWW")),
        ("EMP-SZ-PT01", "黄俊杰", "SZ-P01", "PT", "一线导购", 6.0, "无", "深圳高校寒假兼职6h（0.75班次/日）",
         pat("WWRWWWWWWRWWWW")),
        ("EMP-SZ-PT02", "林婉儿", "SZ-P01", "PT", "一线导购", 4.0, "无", "快闪半日兼职4h（0.50班次/日，周中替补与高峰加强）",
         pat("RWWWRWWRWWWRWW")),
        ("EMP-SZ-PT03", "吴梓轩", "SZ-P01", "PT", "一线导购", 4.0, "无", "待到岗兼职：健康证与进场证审核中，01-26~01-29未到岗(0h)，01-30起上岗",
         pat("PPPPWWWRRRWWWW")),
        # 收银 (2 FT + 2 PT)
        ("EMP-SZ-03", "郑嘉欣", "SZ-P01", "FT", "收银", 8.0, "一线导购", "快闪全职收银（做五休二）",
         pat("WRRWWWWRRWWWWW")),
        ("EMP-SZ-06", "李泽涛", "SZ-P01", "FT", "收银", 8.0, "无", "快闪调驻全职收银（做五休二，错开主收银休假）",
         pat("WWWRRWWRWRWWWW")),
        ("EMP-SZ-PT04", "许浩宇", "SZ-P01", "PT", "收银", 6.0, "无", "快闪收银兼职6h（0.75班次/日）",
         pat("WWRWWWWWWRWWWW")),
        ("EMP-SZ-PT06", "何依琳", "SZ-P01", "PT", "收银", 4.0, "无", "快闪收银周末兼职4h（0.50班次/日）",
         pat("WRRRWWWRRRWWWW")),
        # 支持 (1 FT + 1 PT)
        ("EMP-SZ-04", "赖志豪", "SZ-P01", "FT", "支持", 8.0, "无", "快闪礼盒封装与补货专员（做五休二）",
         pat("WWRRWWWRRWWWWW")),
        ("EMP-SZ-PT05", "谭思甜", "SZ-P01", "PT", "支持", 4.0, "无", "快闪支持兼职4h（0.50班次，专补FT轮休日及双周末）",
         pat("RRWWWRRWWWRRRR")),
    ]

    STATUS_MAP = {
        "W": "在岗",
        "R": "轮休",
        "H": "返乡年假",
        "S": "病事假",
        "T": "培训期",
        "Q": "离职停班",
        "P": "待到岗",
    }
    records = []
    for emp_id, name, store, etype, pool, std_h, backup, remark, seq in staff:
        daily_hours = [std_h if c == "W" else 0.0 for c in seq]
        daily_status = [STATUS_MAP[c] for c in seq]
        # 确保标准做五休二在岗FT(非特殊异动)14天不超过10天
        if etype == "FT" and not any(x in seq for x in ("H", "S", "T", "Q", "P")):
            assert seq.count("W") == 10, f"{emp_id} workdays={seq.count('W')}"
        records.append(
            dict(
                emp_id=emp_id,
                name=name,
                store=store,
                etype=etype,
                pool=pool,
                std_h=std_h,
                conv_coef=std_h / STD_SHIFT_H,
                base_rate=BASE_RATE[(store, pool)],
                backup=backup,
                remark=remark,
                seq=seq,
                daily_hours=daily_hours,
                daily_status=daily_status,
                total_h=sum(daily_hours),
                total_shifts=sum(daily_hours) / STD_SHIFT_H,
            )
        )
    return records


ROSTER = build_roster()

# ============ 5. 核心计算引擎：需求测算 -> 供给折算 -> 分池缺口 -> 处置优化 ============
def compute_all():
    day_store_rows = []
    pool_rows = []

    # Step 1 & 2: 测算 42 个门店-日的一线/收银/支持需求 + 供给折算 + 原始缺口
    for ds, st_code, e_traf, m_traf, l_traf, tx_cnt, o2o_pkg in RAW_FORECAST:
        st = STORES[st_code]
        dinfo = DATE_INFO[ds]
        tot_traf = e_traf + m_traf + l_traf
        is_peak = tot_traf >= st["peak_thr"]

        # 能力[0]: 一线导购分班需求测算
        line_early = max(st["floor_early"], math.ceil(e_traf / st["cap_early"]))
        line_late_raw = max(st["floor_late"], math.ceil(l_traf / st["cap_late"]))
        line_tot_req = max(line_early + line_late_raw, math.ceil(tot_traf / st["cap_full"]))
        if st["has_mid_shift"]:
            line_mid = max(0, line_tot_req - line_early - line_late_raw)
            line_late = line_late_raw
        else:
            line_mid = 0
            line_late = line_late_raw + max(0, line_tot_req - line_early - line_late_raw)
        line_total = line_early + line_mid + line_late
        assert line_total == line_tot_req

        # 能力[1]: 收银与支持岗口径应用
        cash_extra = 1 if (tot_traf >= st["cash_thr_traffic"] or tx_cnt >= st["cash_thr_tx"]) else 0
        cash_req = st["cash_base"] + cash_extra
        if st["sup_fixed"]:
            sup_req = st["sup_base"]
        else:
            sup_extra = 1 if (o2o_pkg >= st["sup_thr_o2o"] or dinfo["is_weekend"]) else 0
            sup_req = st["sup_base"] + sup_extra

        req_map = {"一线导购": line_total, "收银": cash_req, "支持": sup_req}

        # 门店当日在岗全职人数（用于全职加班上限 = 在岗FT人 × 2.0h）
        d_idx = dinfo["idx"]
        ft_on_duty_cnt = sum(
            1 for r in ROSTER if r["store"] == st_code and r["etype"] == "FT" and r["daily_hours"][d_idx] > 0
        )
        ot_store_cap_h = ft_on_duty_cnt * 3.0

        # 能力[2] & [3]: 分池供给折算与缺口判定
        st_sup_total = 0.0
        st_gap_total = 0.0
        for p in POOLS:
            dem_shifts = req_map[p]
            dem_h = dem_shifts * STD_SHIFT_H
            ft_h = sum(r["daily_hours"][d_idx] for r in ROSTER if r["store"] == st_code and r["pool"] == p and r["etype"] == "FT")
            pt_h = sum(r["daily_hours"][d_idx] for r in ROSTER if r["store"] == st_code and r["pool"] == p and r["etype"] == "PT")
            sup_h = ft_h + pt_h
            ft_shifts = ft_h / STD_SHIFT_H
            pt_shifts = pt_h / STD_SHIFT_H
            sup_shifts = sup_h / STD_SHIFT_H
            net_shifts = sup_shifts - dem_shifts
            gap_shifts = max(0.0, dem_shifts - sup_shifts)
            gap_h = gap_shifts * STD_SHIFT_H
            gap_rate = (gap_shifts / dem_shifts) if dem_shifts > 0 else 0.0

            # 最低底线校验（一线=早底+晚底；收银=基础2班；支持=基础1班）
            floor_map = {
                "一线导购": st["floor_early"] + st["floor_late"],
                "收银": st["cash_base"],
                "支持": st["sup_base"],
            }
            below_floor = sup_shifts < floor_map[p]
            if sup_shifts > dem_shifts:
                status = "富余"
            elif sup_shifts == dem_shifts:
                status = "平衡"
            elif gap_rate >= 0.25 or below_floor:
                status = "重度缺口"
            else:
                status = "轻度缺口"

            st_sup_total += sup_shifts
            st_gap_total += gap_shifts

            pool_rows.append(
                dict(
                    date=ds,
                    weekday=dinfo["weekday"],
                    is_weekend=dinfo["is_weekend"],
                    week=dinfo["week"],
                    tag=dinfo["tag"],
                    store=st_code,
                    store_name=st["name"],
                    pool=p,
                    is_peak=is_peak,
                    tot_traf=tot_traf,
                    dem_shifts=dem_shifts,
                    dem_h=dem_h,
                    ft_shifts=ft_shifts,
                    pt_shifts=pt_shifts,
                    sup_shifts=sup_shifts,
                    sup_h=sup_h,
                    net_shifts=net_shifts,
                    gap_shifts=gap_shifts,
                    gap_h=gap_h,
                    gap_rate=gap_rate,
                    below_floor=below_floor,
                    status=status,
                    ft_on_duty_cnt=ft_on_duty_cnt,
                    ot_store_cap_h=ot_store_cap_h,
                    # 处置占位
                    borrow_h=0.0,
                    temp_h=0.0,
                    ot_h=0.0,
                    unmet_h=0.0,
                    cost_cny=0.0,
                    all_ot_cost_cny=0.0,
                    holiday3x_cost_cny=0.0,
                    remedy="",
                    note="",
                )
            )

        day_store_rows.append(
            dict(
                date=ds,
                weekday=dinfo["weekday"],
                is_weekend=dinfo["is_weekend"],
                week=dinfo["week"],
                tag=dinfo["tag"],
                store=st_code,
                store_name=st["name"],
                e_traf=e_traf,
                m_traf=m_traf,
                l_traf=l_traf,
                tot_traf=tot_traf,
                e_pct=e_traf / tot_traf,
                m_pct=m_traf / tot_traf,
                l_pct=l_traf / tot_traf,
                tx_cnt=tx_cnt,
                o2o_pkg=o2o_pkg,
                is_peak=is_peak,
                line_early=line_early,
                line_mid=line_mid,
                line_late=line_late,
                line_total=line_total,
                cash_req=cash_req,
                sup_req=sup_req,
                total_dem_shifts=line_total + cash_req + sup_req,
                total_sup_shifts=st_sup_total,
                total_gap_shifts=st_gap_total,
            )
        )

    # Step 3: 能力[4] 处置规则与增补优化
    # 3A. 借调分配（优先分配给 SH-S01 / CD-S01 中 一线导购/支持 且 Gap_H >= 4.0h 的重度/高峰缺口）
    borrow_biweek_rem = {s: STORES[s]["borrow_biweek_h"] for s in STORE_ORDER}
    borrow_daily_rem = {(s, d): STORES[s]["borrow_daily_h"] for s in STORE_ORDER for d in DATE_LIST}

    candidates = [
        r for r in pool_rows
        if r["gap_h"] >= 4.0 and r["pool"] in ("一线导购", "支持") and STORES[r["store"]]["borrow_biweek_h"] > 0
    ]
    # 严格确定性排序：重度缺口优先 > 是否高峰日 > 缺口工时降序 > 一线导购优先于支持 > 日期升序
    candidates.sort(
        key=lambda r: (
            0 if r["status"] == "重度缺口" else 1,
            0 if r["is_peak"] else 1,
            -r["gap_h"],
            0 if r["pool"] == "一线导购" else 1,
            r["date"],
        )
    )
    for r in candidates:
        s, d = r["store"], r["date"]
        avail = min(borrow_biweek_rem[s], borrow_daily_rem[(s, d)])
        if avail >= 4.0:
            # 借调按实际缺口或单日配额取整（不超过缺口且整倍2h）
            alloc = min(avail, r["gap_h"])
            r["borrow_h"] = alloc
            borrow_biweek_rem[s] -= alloc
            borrow_daily_rem[(s, d)] -= alloc

    # 3B. 按门店×日期顺序分配 短招(仅一线>=4h剩余缺口) 与 全职内部加班(收银->支持->一线兜底)
    for ds in DATE_LIST:
        for st_code in STORE_ORDER:
            st = STORES[st_code]
            day_recs = {r["pool"]: r for r in pool_rows if r["date"] == ds and r["store"] == st_code}
            ot_rem = day_recs["一线导购"]["ot_store_cap_h"]
            temp_rem = st["temp_daily_h"]

            # 先处理 一线导购 短招（仅针对剩余缺口 >= 4.0h）
            r_line = day_recs["一线导购"]
            rem_line = r_line["gap_h"] - r_line["borrow_h"]
            if rem_line >= 4.0 and temp_rem >= 4.0:
                alloc_t = min(rem_line, temp_rem)
                r_line["temp_h"] = alloc_t
                temp_rem -= alloc_t

            # 再按池优先级分配全职内部加班：收银 -> 支持 -> 一线导购（<=2h微缺口及超短招上限余量）
            for p in ("收银", "支持", "一线导购"):
                rp = day_recs[p]
                rem = rp["gap_h"] - rp["borrow_h"] - rp["temp_h"]
                if rem > 0 and ot_rem > 0:
                    alloc_ot = min(rem, ot_rem)
                    rp["ot_h"] = alloc_ot
                    ot_rem -= alloc_ot
                rem_after = rp["gap_h"] - rp["borrow_h"] - rp["temp_h"] - rp["ot_h"]
                rp["unmet_h"] = max(0.0, rem_after)

    # 3C. 成本核算（CNY）与对比基准（纯全职加班方案 vs 优化组合 + 法定三薪3.0x外推成本）
    for r in pool_rows:
        st_code = r["store"]
        p = r["pool"]
        wknd = r["is_weekend"]
        base_h_rate = BASE_RATE[(st_code, p)]
        ot_mult = 2.0 if wknd else 1.5
        ot_rate = base_h_rate * ot_mult
        h3_rate = base_h_rate * 3.0

        b_cost = r["borrow_h"] * STORES[st_code]["borrow_rate"]
        t_cost = r["temp_h"] * TEMP_RATE[(st_code, wknd)] if r["temp_h"] > 0 else 0.0
        o_cost = r["ot_h"] * ot_rate
        r["cost_cny"] = rsum2([b_cost, t_cost, o_cost])
        # 若全部缺口按全职加班倍率硬扛（不借调、不短招，且忽略加班上限的纯费用基准）
        r["all_ot_cost_cny"] = r2(r["gap_h"] * ot_rate)
        # 若同样缺口发生在春节除夕~初三法定三薪窗（3.0x法定倍率全职兜底口径）
        r["holiday3x_cost_cny"] = r2(r["gap_h"] * h3_rate)

        # 生成处置方案标签与处理说明
        if r["gap_h"] == 0:
            r["remedy"] = "无需增补" if r["status"] == "平衡" else "富余可调剂"
            r["note"] = "供需平衡" if r["status"] == "平衡" else f"富余{r['net_shifts']:.2f}班次"
        else:
            parts = []
            if r["borrow_h"] > 0:
                parts.append(f"区域借调{r['borrow_h']:.0f}h")
            if r["temp_h"] > 0:
                parts.append(f"春节短招{r['temp_h']:.0f}h")
            if r["ot_h"] > 0:
                parts.append(f"全职加班{r['ot_h']:.0f}h")
            if r["unmet_h"] > 0:
                parts.append(f"未覆盖预警{r['unmet_h']:.0f}h")
            r["remedy"] = "+".join(parts)
            if r["unmet_h"] > 0:
                r["note"] = f"{r['status']}（权限/加班上限约束，余{r['unmet_h']:.0f}h需店长顶岗或紧急跨区调配）"
            else:
                r["note"] = f"已闭环覆盖（{r['remedy']}）"

    return day_store_rows, pool_rows


DAY_STORE, POOL_ROWS = compute_all()

# ============ 6. 聚合统计（100% 由明细重算写入 stats.json） ============
def build_stats():
    tot_dem_shifts = sum(r["dem_shifts"] for r in POOL_ROWS)
    tot_sup_shifts = sum(r["sup_shifts"] for r in POOL_ROWS)
    tot_ft_shifts = sum(r["ft_shifts"] for r in POOL_ROWS)
    tot_pt_shifts = sum(r["pt_shifts"] for r in POOL_ROWS)
    tot_gap_shifts = sum(r["gap_shifts"] for r in POOL_ROWS)
    tot_gap_h = sum(r["gap_h"] for r in POOL_ROWS)

    status_cnt = {}
    for st_lbl in ("富余", "平衡", "轻度缺口", "重度缺口"):
        status_cnt[st_lbl] = sum(1 for r in POOL_ROWS if r["status"] == st_lbl)

    tot_borrow_h = sum(r["borrow_h"] for r in POOL_ROWS)
    tot_temp_h = sum(r["temp_h"] for r in POOL_ROWS)
    tot_ot_h = sum(r["ot_h"] for r in POOL_ROWS)
    tot_unmet_h = sum(r["unmet_h"] for r in POOL_ROWS)
    tot_covered_h = tot_borrow_h + tot_temp_h + tot_ot_h

    tot_cost = rsum2(r["cost_cny"] for r in POOL_ROWS)
    tot_all_ot_cost = rsum2(r["all_ot_cost_cny"] for r in POOL_ROWS)
    tot_h3x_cost = rsum2(r["holiday3x_cost_cny"] for r in POOL_ROWS)
    cost_saving = r2(tot_all_ot_cost - tot_cost)

    # 分渠道费用
    borrow_cost = rsum2(r["borrow_h"] * STORES[r["store"]]["borrow_rate"] for r in POOL_ROWS)
    temp_cost = rsum2(r["temp_h"] * TEMP_RATE[(r["store"], r["is_weekend"])] for r in POOL_ROWS if r["temp_h"] > 0)
    ot_cost = rsum2(
        r["ot_h"] * BASE_RATE[(r["store"], r["pool"])] * (2.0 if r["is_weekend"] else 1.5)
        for r in POOL_ROWS if r["ot_h"] > 0
    )
    assert r2(borrow_cost + temp_cost + ot_cost) == tot_cost

    # 分店汇总
    by_store = {}
    for s in STORE_ORDER:
        rs = [r for r in POOL_ROWS if r["store"] == s]
        ds = [r for r in DAY_STORE if r["store"] == s]
        gap_s = sum(r["gap_shifts"] for r in rs)
        dem_s = sum(r["dem_shifts"] for r in rs)
        sup_s = sum(r["sup_shifts"] for r in rs)
        by_store[s] = dict(
            name=STORES[s]["name"],
            dem_shifts=dem_s,
            sup_shifts=sup_s,
            ft_shifts=sum(r["ft_shifts"] for r in rs),
            pt_shifts=sum(r["pt_shifts"] for r in rs),
            gap_shifts=gap_s,
            gap_h=sum(r["gap_h"] for r in rs),
            gap_rate_pct=r1(gap_s / dem_s * 100),
            severe_n=sum(1 for r in rs if r["status"] == "重度缺口"),
            mild_n=sum(1 for r in rs if r["status"] == "轻度缺口"),
            peak_days=sum(1 for r in ds if r["is_peak"]),
            mid_shift_days=sum(1 for r in ds if r["line_mid"] > 0),
            mid_shifts_total=sum(r["line_mid"] for r in ds),
            tot_traffic=sum(r["tot_traf"] for r in ds),
            borrow_h=sum(r["borrow_h"] for r in rs),
            temp_h=sum(r["temp_h"] for r in rs),
            ot_h=sum(r["ot_h"] for r in rs),
            unmet_h=sum(r["unmet_h"] for r in rs),
            cost_cny=rsum2(r["cost_cny"] for r in rs),
            all_ot_cost_cny=rsum2(r["all_ot_cost_cny"] for r in rs),
            holiday3x_cost_cny=rsum2(r["holiday3x_cost_cny"] for r in rs),
        )

    # 分池汇总
    by_pool = {}
    for p in POOLS:
        rs = [r for r in POOL_ROWS if r["pool"] == p]
        dem_s = sum(r["dem_shifts"] for r in rs)
        gap_s = sum(r["gap_shifts"] for r in rs)
        by_pool[p] = dict(
            dem_shifts=dem_s,
            sup_shifts=sum(r["sup_shifts"] for r in rs),
            ft_shifts=sum(r["ft_shifts"] for r in rs),
            pt_shifts=sum(r["pt_shifts"] for r in rs),
            gap_shifts=gap_s,
            gap_h=sum(r["gap_h"] for r in rs),
            gap_rate_pct=r1(gap_s / dem_s * 100),
            severe_n=sum(1 for r in rs if r["status"] == "重度缺口"),
            mild_n=sum(1 for r in rs if r["status"] == "轻度缺口"),
            borrow_h=sum(r["borrow_h"] for r in rs),
            temp_h=sum(r["temp_h"] for r in rs),
            ot_h=sum(r["ot_h"] for r in rs),
            unmet_h=sum(r["unmet_h"] for r in rs),
            cost_cny=rsum2(r["cost_cny"] for r in rs),
        )

    # Week 1 vs Week 2 返乡冲击对比
    by_week = {}
    for w in ("Week 1", "Week 2"):
        rs = [r for r in POOL_ROWS if r["week"] == w]
        ds = [r for r in DAY_STORE if r["week"] == w]
        dem_s = sum(r["dem_shifts"] for r in rs)
        gap_s = sum(r["gap_shifts"] for r in rs)
        by_week[w] = dict(
            tot_traffic=sum(r["tot_traf"] for r in ds),
            dem_shifts=dem_s,
            ft_shifts=sum(r["ft_shifts"] for r in rs),
            pt_shifts=sum(r["pt_shifts"] for r in rs),
            sup_shifts=sum(r["sup_shifts"] for r in rs),
            gap_shifts=gap_s,
            gap_h=sum(r["gap_h"] for r in rs),
            gap_rate_pct=r1(gap_s / dem_s * 100),
            cost_cny=rsum2(r["cost_cny"] for r in rs),
        )

    # 高峰日 vs 平峰日结构分析
    peak_ds = [r for r in DAY_STORE if r["is_peak"]]
    norm_ds = [r for r in DAY_STORE if not r["is_peak"]]
    peak_pr = [r for r in POOL_ROWS if r["is_peak"]]
    norm_pr = [r for r in POOL_ROWS if not r["is_peak"]]

    tot_traf_all = sum(r["tot_traf"] for r in DAY_STORE)
    e_all = sum(r["e_traf"] for r in DAY_STORE)
    m_all = sum(r["m_traf"] for r in DAY_STORE)
    l_all = sum(r["l_traf"] for r in DAY_STORE)

    peak_traf = sum(r["tot_traf"] for r in peak_ds)
    peak_gap = sum(r["gap_shifts"] for r in peak_pr)
    norm_gap = sum(r["gap_shifts"] for r in norm_pr)

    # 班次结构汇总（全周期一线导购）
    line_early_tot = sum(r["line_early"] for r in DAY_STORE)
    line_mid_tot = sum(r["line_mid"] for r in DAY_STORE)
    line_late_tot = sum(r["line_late"] for r in DAY_STORE)
    line_tot = sum(r["line_total"] for r in DAY_STORE)

    # 员工数与异动统计
    ft_cnt = sum(1 for r in ROSTER if r["etype"] == "FT")
    pt_cnt = sum(1 for r in ROSTER if r["etype"] == "PT")
    unmet_records = [
        dict(date=r["date"], store=r["store"], pool=r["pool"], gap_h=r["gap_h"], unmet_h=r["unmet_h"], status=r["status"])
        for r in POOL_ROWS if r["unmet_h"] > 0
    ]

    return dict(
        scenario=dict(
            brand="棉朵BloomBaby",
            window="2026-01-26 ~ 2026-02-08",
            days=14,
            stores=STORE_ORDER,
            store_days=len(DAY_STORE),
            pool_records=len(POOL_ROWS),
            currency="CNY",
            holiday_3x_window="2026-02-16 ~ 2026-02-19（除夕~初三法定三薪300%对比口径）",
        ),
        roster=dict(
            total_headcount=len(ROSTER),
            ft_count=ft_cnt,
            pt_count=pt_cnt,
            ft_total_h=sum(r["total_h"] for r in ROSTER if r["etype"] == "FT"),
            pt_total_h=sum(r["total_h"] for r in ROSTER if r["etype"] == "PT"),
            total_avail_h=sum(r["total_h"] for r in ROSTER),
            total_avail_shifts=sum(r["total_h"] for r in ROSTER) / STD_SHIFT_H,
        ),
        overall=dict(
            tot_traffic=tot_traf_all,
            dem_shifts=tot_dem_shifts,
            dem_h=tot_dem_shifts * STD_SHIFT_H,
            ft_shifts=tot_ft_shifts,
            pt_shifts=tot_pt_shifts,
            sup_shifts=tot_sup_shifts,
            sup_h=tot_sup_shifts * STD_SHIFT_H,
            gap_shifts=tot_gap_shifts,
            gap_h=tot_gap_h,
            gap_rate_pct=r1(tot_gap_shifts / tot_dem_shifts * 100),
            status_cnt=status_cnt,
            gap_records_n=status_cnt["轻度缺口"] + status_cnt["重度缺口"],
            below_floor_n=sum(1 for r in POOL_ROWS if r["below_floor"]),
        ),
        line_shifts=dict(
            early=line_early_tot,
            mid=line_mid_tot,
            late=line_late_tot,
            total=line_tot,
            early_pct=r1(line_early_tot / line_tot * 100),
            mid_pct=r1(line_mid_tot / line_tot * 100),
            late_pct=r1(line_late_tot / line_tot * 100),
            mid_triggered_store_days=sum(1 for r in DAY_STORE if r["line_mid"] > 0),
        ),
        peak_analysis=dict(
            peak_store_days=len(peak_ds),
            normal_store_days=len(norm_ds),
            peak_traffic=peak_traf,
            peak_traffic_pct=r1(peak_traf / tot_traf_all * 100),
            peak_gap_shifts=peak_gap,
            normal_gap_shifts=norm_gap,
            peak_gap_share_pct=r1(peak_gap / tot_gap_shifts * 100) if tot_gap_shifts else 0.0,
            slot_totals=dict(early=e_all, mid=m_all, late=l_all),
            slot_pct=dict(
                early=r1(e_all / tot_traf_all * 100),
                mid=r1(m_all / tot_traf_all * 100),
                late=r1(l_all / tot_traf_all * 100),
            ),
            peak_slot_pct=dict(
                early=r1(sum(r["e_traf"] for r in peak_ds) / peak_traf * 100),
                mid=r1(sum(r["m_traf"] for r in peak_ds) / peak_traf * 100),
                late=r1(sum(r["l_traf"] for r in peak_ds) / peak_traf * 100),
            ),
        ),
        remedy=dict(
            borrow_h=tot_borrow_h,
            borrow_shifts=tot_borrow_h / STD_SHIFT_H,
            borrow_cost_cny=borrow_cost,
            temp_h=tot_temp_h,
            temp_shifts=tot_temp_h / STD_SHIFT_H,
            temp_cost_cny=temp_cost,
            ot_h=tot_ot_h,
            ot_shifts=tot_ot_h / STD_SHIFT_H,
            ot_cost_cny=ot_cost,
            covered_h=tot_covered_h,
            coverage_rate_pct=r1(tot_covered_h / tot_gap_h * 100) if tot_gap_h else 100.0,
            unmet_h=tot_unmet_h,
            unmet_shifts=tot_unmet_h / STD_SHIFT_H,
            unmet_records=unmet_records,
            total_cost_cny=tot_cost,
            all_ot_cost_cny=tot_all_ot_cost,
            cost_saving_cny=cost_saving,
            saving_pct=r1(cost_saving / tot_all_ot_cost * 100) if tot_all_ot_cost else 0.0,
            holiday3x_cost_cny=tot_h3x_cost,
        ),
        by_store=by_store,
        by_pool=by_pool,
        by_week=by_week,
    )


STATS = build_stats()

# ============ 7. Excel 通用样式助手 ============
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
NOTE_FONT = Font(size=9, color="666666", italic=True)
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP = Alignment(wrap_text=True, vertical="top")


def put_table(ws, start_row, headers, data, fmts=None, widths=None):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=start_row, column=j, value=h)
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.border = THIN
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for i, row in enumerate(data):
        for j, v in enumerate(row, 1):
            c = ws.cell(row=start_row + 1 + i, column=j, value=v)
            c.border = THIN
            c.alignment = WRAP
            if fmts and j in fmts:
                c.number_format = fmts[j]
    if widths:
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(data)


def add_title(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = TITLE_FONT
    return row + 1


def add_note(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = WRAP
    return row + 1


# ============ 8. 生成 5 份输入附件 ============
def write_att01():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "口径说明"
    r = add_title(ws, 1, "附件01 · 棉朵BloomBaby 门店档案与排班规划规则（R-01~R-07）")
    r = add_note(ws, r + 1, "规划周期：2026-01-26 至 2026-02-08（共14天，2026年春节年货节高峰双周，周一至周日完整两周）。")
    r = add_note(ws, r, "标准工时口径：1标准班次 = 8.0小时（8.0h/班）；所有金额统一人民币 CNY（保留至分 ¥0.01）。")
    r = add_note(ws, r, "农历与法定节假日锚点：本双周为腊月初八腊八节至腊月廿一节前春运采买核心期；紧邻本双周之后的 2026-02-16（除夕）~02-19（初三）为春节法定三薪窗（300%倍率），规则R-05单列同缺口规模三薪预算对比口径。")

    ws2 = wb.create_sheet("规则明细")
    rules = [
        ("R-01", "一线需求班次测算",
         "按门店单班承载力与分时段承载力联合测算：早班需求=max(早班底线, ceil(早段客流/早段4h承载))；晚班初步需求=max(晚班底线, ceil(晚段4h承载分母下晚高峰客流))；全天总需求=max(早班底线+晚班底线, ceil(全天总客流/全班8h承载))。对设中班门店(SH-S01/CD-S01)：中班=max(0, 全天总需求-早班-晚班初步)，一线总需求=早班+中班+晚班；对不设中班门店(SZ-P01快闪)：中班=0，若全天总需求>早班+晚班初步，差额并入晚班（因快闪店午后至晚间连续高峰）。",
         "一线导购池"),
        ("R-02", "收银与支持岗口径",
         "收银岗：各店基础底线2班/日（早1+晚1）；当全天预测客流>=门店收银客流阈值 OR 预测交易笔数>=交易笔数阈值时，加开+1班次（即3班/日）。支持岗：SH-S01与CD-S01基础1班/日，当O2O及礼盒打包件数>=门店阈值 OR 当日为周末时加配+1班（即2班/日）；SZ-P01快闪店大件由深圳云仓直发，现场支持岗固定1班/日（不随周末或O2O单量增加）。",
         "收银池/支持池"),
        ("R-03", "全职/兼职供给折算",
         "必须逐日读取附件02《逐日可用工时矩阵》，严禁按花名册静态人头估数：有效供给班次=可用工时/8.0（全职在岗8h=1.00班、寒假兼职长班6h=0.75班、半日兼职4h=0.50班；轮休/返乡年假/病事假/培训期/离职停班/待到岗均折算为0.00班）。",
         "全部门店×岗位池"),
        ("R-04", "分池缺口判定与分级",
         "按（门店×日期×岗位池）42×3=126条独立核算（不跨池混抵）：净差额=有效供给-需求班次；净缺口=max(0, 需求-有效供给)；缺口工时=净缺口×8.0；缺口率=净缺口/需求班次。状态分级：有效供给>需求→富余；有效供给=需求→平衡；0<缺口率<25%且有效供给>=该池底线→轻度缺口；缺口率>=25% OR 有效供给<该池底线→重度缺口（底线：一线=早底线+晚底线，收银=2，支持=1）。",
         "126条分池记录"),
        ("R-05", "处置优先级与三薪联动",
         "1) 权限隔离：收银与支持岗涉POS资金及库房权限，严禁使用外部小时工短招；2) 区域/总部借调（SH-S01日限8h/双周限48h；CD-S01日限8h/双周限40h；SZ-P01=0h）仅用于一线导购与支持岗且缺口>=4h记录，按「重度缺口>轻度缺口→高峰日优先→缺口工时降序→一线优先于支持→日期升序」队列，每次按min(单日借调余额, 双周余额, 缺口工时)分配（允许4h/6h/8h，余量可继续匹配同日另一合规池）；3) 春节小时工短招仅限一线导购且借调后剩余缺口>=4h，按min(剩余缺口, 当日门店短招上限16h)精准排班；4) 门店在岗全职加班总上限=当日在岗全职人数×3.0h（《劳动法》第41条单日延班红线），同日按「收银→支持→一线导购」顺序消耗，工作日1.5×、周末2.0×；5) 仍未填平部分计为未覆盖预警工时（需店长顶岗/紧急跨区调度）；6) 同步按除夕~初三法定三薪3.0×倍率测算同缺口规模压力成本。",
         "缺口处置与预算"),
        ("R-06", "高峰日与时段结构分析",
         "当全天预测客流>=门店高峰阈值（SH-S01>=330、CD-S01>=290、SZ-P01>=240）即判定为该店高峰日。统计早段(10-14)/午后(14-18)/晚高峰(18-22)客流占比、高峰日 vs 平峰日结构变化、中班触发天数及高峰日缺口集中度。",
         "全周期结构分析"),
        ("R-07", "交付物与精度要求",
         "交付物《门店人力供给规划表.xlsx》须含6张Sheet；所有班次保留2位小数（0.25增量），金额单位CNY精确至分，百分比保留1位小数并明示分母。",
         "全部交付物"),
    ]
    put_table(ws2, 1, ["规则编号", "规则名称", "规则口径", "适用范围"], rules, widths=[10, 20, 108, 18])

    ws3 = wb.create_sheet("门店参数表")
    add_title(ws3, 1, "棉朵BloomBaby 门店基础档案与测算阈值（3家门店）")
    hdr3 = [
        "门店代码", "门店名称", "城市", "门店类型", "营业时间", "设中班",
        "一线全班8h承载", "早段4h承载", "晚段4h承载", "早班底线", "晚班底线",
        "收银基础班", "收银客流阈值", "收银交易阈值", "支持基础班", "支持固定口径",
        "支持O2O阈值", "高峰客流阈值",
    ]
    rows3 = []
    for s in STORE_ORDER:
        st = STORES[s]
        rows3.append([
            s, st["name"], st["city"], st["type"], st["hours"], "是" if st["has_mid_shift"] else "否",
            st["cap_full"], st["cap_early"], st["cap_late"], st["floor_early"], st["floor_late"],
            st["cash_base"], st["cash_thr_traffic"], st["cash_thr_tx"], st["sup_base"],
            "固定1班(不加配)" if st["sup_fixed"] else "周末/O2O达标+1班",
            "—" if st["sup_fixed"] else st["sup_thr_o2o"], st["peak_thr"],
        ])
    put_table(ws3, 3, hdr3, rows3, widths=[9, 22, 8, 12, 12, 8, 13, 11, 11, 9, 9, 10, 12, 12, 10, 18, 11, 12])
    wb.save(os.path.join(ATT, "附件01_门店档案与排班规则.xlsx"))


def write_att02():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "口径说明"
    r = add_title(ws, 1, f"附件02 · 人员编制与逐日可用工时明细（{len(ROSTER)}人 · 14天）")
    r = add_note(ws, r + 1, "折算规则：1标准班次 = 8.0小时；全职在岗8h=1.00班次，寒假兼职长班6h=0.75班次，半日兼职4h=0.50班次；休假/培训/离职/待到岗=0.00班次。")
    r = add_note(ws, r, "异常与边界提示（须逐日核对矩阵而非按总编制估算）：① CD-S01罗文博/邓雅琪自02-02起提前返乡年假(0h)；② SH-S01徐志明02-01起离职停班(0h)、何美琪01-26~27培训期(0h)、冯佳琪02-04~06病休(0h)；③ CD-S01胡俊峰02-07~08返乡事假(0h)；④ SZ-P01吴梓轩证件审核中01-26~29未到岗(0h)，01-30起生效。")

    ws2 = wb.create_sheet("员工编制花名册")
    hdr2 = ["员工ID", "姓名", "门店代码", "雇佣类型", "主岗池", "标准班工时h", "折算班次系数", "基准时薪CNY", "可支援副岗", "双周可用总工时", "双周折算标准班次", "排班与异动说明"]
    rows2 = [
        [
            r["emp_id"], r["name"], r["store"], r["etype"], r["pool"], r["std_h"],
            r["conv_coef"], r["base_rate"], r["backup"], r["total_h"], r["total_shifts"], r["remark"],
        ]
        for r in ROSTER
    ]
    put_table(ws2, 1, hdr2, rows2, fmts={6: "0.0", 7: "0.00", 8: "0.00", 10: "0.0", 11: "0.00"},
              widths=[13, 9, 9, 8, 10, 11, 12, 11, 10, 13, 14, 46])

    ws3 = wb.create_sheet("逐日可用工时矩阵")
    hdr3 = ["员工ID", "姓名", "门店代码", "雇佣类型", "主岗池"] + DATE_LIST + ["合计工时", "折算班次"]
    rows3 = [
        [r["emp_id"], r["name"], r["store"], r["etype"], r["pool"]] + r["daily_hours"] + [r["total_h"], r["total_shifts"]]
        for r in ROSTER
    ]
    fmts3 = {j: "0.0" for j in range(6, 21)}
    fmts3[21] = "0.00"
    put_table(ws3, 1, hdr3, rows3, fmts=fmts3,
              widths=[13, 8, 9, 8, 10] + [10] * 14 + [10, 10])

    ws4 = wb.create_sheet("逐日排班状态矩阵")
    hdr4 = ["员工ID", "姓名", "门店代码", "雇佣类型", "主岗池"] + DATE_LIST
    rows4 = [[r["emp_id"], r["name"], r["store"], r["etype"], r["pool"]] + r["daily_status"] for r in ROSTER]
    put_table(ws4, 1, hdr4, rows4, widths=[13, 8, 9, 8, 10] + [10] * 14)

    ws5 = wb.create_sheet("异动与边界人员清单")
    spec_rows = [
        [r["emp_id"], r["name"], r["store"], r["etype"], r["pool"], r["remark"], r["total_h"], r["total_shifts"]]
        for r in ROSTER if any(c in r["seq"] for c in ("H", "S", "T", "Q", "P"))
    ]
    put_table(ws5, 1, ["员工ID", "姓名", "门店代码", "雇佣类型", "主岗池", "异动与边界说明", "双周实际工时", "双周折算班次"],
              spec_rows, fmts={7: "0.0", 8: "0.00"}, widths=[13, 8, 9, 8, 10, 54, 12, 12])
    wb.save(os.path.join(ATT, "附件02_人员编制与逐日可用工时.xlsx"))


def write_att03():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "口径说明"
    r = add_title(ws, 1, "附件03 · 分日分时段客流与业务预测（2026-01-26~02-08 · 42条）")
    r = add_note(ws, r + 1, "全天预测客流 = 早段(10:00-14:00) + 午后(14:00-18:00) + 晚高峰(18:00-22:00)。")
    r = add_note(ws, r, "预测交易笔数用于触发收银加开阈值；预测O2O及礼盒打包件数用于触发SH-S01/CD-S01支持岗加配阈值（SZ-P01支持岗固定1班）。")

    ws2 = wb.create_sheet("分日客流与业务预测")
    hdr2 = [
        "日期", "星期", "是否周末", "周期", "节点标签", "门店代码", "门店名称",
        "早段客流(10-14)", "午后客流(14-18)", "晚高峰客流(18-22)", "全天预测客流",
        "预测交易笔数", "预测O2O及礼盒打包件数",
    ]
    rows2 = []
    for ds, st_code, e_t, m_t, l_t, tx, o2o in RAW_FORECAST:
        di = DATE_INFO[ds]
        rows2.append([
            ds, di["weekday"], "是" if di["is_weekend"] else "否", di["week"], di["tag"],
            st_code, STORES[st_code]["name"], e_t, m_t, l_t, e_t + m_t + l_t, tx, o2o,
        ])
    put_table(ws2, 1, hdr2, rows2, widths=[11, 6, 8, 8, 18, 9, 22, 14, 14, 15, 12, 12, 19])
    wb.save(os.path.join(ATT, "附件03_分日分时段客流与业务预测.xlsx"))


def write_att04():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "口径说明"
    r = add_title(ws, 1, "附件04 · 费率成本与增补规则（CNY口径 · 含春节三薪联动）")
    r = add_note(ws, r + 1, "本双周（2026-01-26~02-08）属于春节前备货与年货节高峰期，内部全职加班执行工作日1.5×、周末2.0×；春节法定三薪窗（2026-02-16除夕~02-19初三）执行3.0×。")
    r = add_note(ws, r, "风控边界：收银岗涉及POS资金与退换审批、支持岗涉及货品盘点权限，严禁使用外部临时小时工短招；仅一线导购允许小时工短招。")

    ws2 = wb.create_sheet("岗位薪资与费率参数")
    hdr2 = [
        "门店代码", "门店名称", "岗位池", "全职基准时薪", "工作日加班1.5×", "周末加班2.0×",
        "春节三薪3.0×(对比)", "短招小时工(工作日)", "短招小时工(周末)", "全职日加班上限", "门店日短招总上限",
    ]
    rows2 = []
    for s in STORE_ORDER:
        for p in POOLS:
            br = BASE_RATE[(s, p)]
            t_wd = TEMP_RATE[(s, False)] if p == "一线导购" else "禁止短招"
            t_we = TEMP_RATE[(s, True)] if p == "一线导购" else "禁止短招"
            rows2.append([
                s, STORES[s]["name"], p, br, r2(br * 1.5), r2(br * 2.0), r2(br * 3.0),
                t_wd, t_we, "在岗FT人数×3.0h", f"{STORES[s]['temp_daily_h']:.0f}h/日(仅一线)",
            ])
    put_table(ws2, 1, hdr2, rows2, fmts={4: "0.00", 5: "0.00", 6: "0.00", 7: "0.00"},
              widths=[9, 22, 10, 12, 14, 13, 17, 15, 14, 15, 16])

    ws3 = wb.create_sheet("区域借调配额表")
    rows3 = [
        [s, STORES[s]["name"], STORES[s]["borrow_daily_h"], STORES[s]["borrow_biweek_h"],
         STORES[s]["borrow_rate"], r2(STORES[s]["borrow_rate"] * 8),
         "一线导购、支持（收银除外）" if STORES[s]["borrow_biweek_h"] > 0 else "无跨店借调",
         "重度缺口>轻度缺口 > 高峰日优先 > 缺口工时降序 > 一线优先 > 日期升序"]
        for s in STORE_ORDER
    ]
    put_table(ws3, 1, ["门店代码", "门店名称", "单日借调上限h", "双周借调总上限h", "借调单价CNY/h", "折算8h班成本CNY", "可支援岗位", "配额分配优先级"],
              rows3, fmts={3: "0.0", 4: "0.0", 5: "0.00", 6: "0.00"}, widths=[9, 22, 13, 14, 13, 15, 22, 48])

    ws4 = wb.create_sheet("处置决策规则表")
    rules4 = [
        ("D-01", "一线导购(缺口>=4h)", "①区域借调(若有配额且落入高优队列，按min(日余额,双周余额,缺口)分配) → ②若借调后剩余缺口>=4h则启用春节小时工短招(按min(剩余缺口,日短招上限16h)) → ③若余量<4h或超短招上限则由在岗全职加班兜底 → ④未覆盖预警"),
        ("D-02", "一线导购(缺口<4h)", "直接由同店在岗全职内部延班加班覆盖（避免新招小时工4h起聘浪费），受门店日全职加班总上限约束"),
        ("D-03", "收银岗(任意缺口)", "严禁外部短招与非持证借调；优先使用门店在岗全职加班(同日最优先分配)，超限计为未覆盖预警(店长顶岗)"),
        ("D-04", "支持岗(任意缺口)", "严禁外部短招；优先动用区域借调(若Gap>=4h且有配额)或门店在岗全职加班(收银之后次优先)，超限计为未覆盖预警"),
        ("D-05", "全职加班上限分配顺序", "同门店同日可用加班池=当日在岗全职人数×3.0h（《劳动法》第41条日上限），按「收银 → 支持 → 一线导购」顺序消耗"),
    ]
    put_table(ws4, 1, ["决策编号", "适用场景", "执行顺序与约束"], rules4, widths=[10, 22, 92])
    wb.save(os.path.join(ATT, "附件04_费率成本与增补规则.xlsx"))


def write_att05():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "任务单"
    add_title(ws, 1, "附件05 · 门店人力供给规划任务单与验收标准")
    task_info = [
        ("任务背景", "2026年春节年货节核心双周（2026-01-26~02-08，14天）即将开启，棉朵BloomBaby国内2家直营旗舰店（SH-S01上海静安、CD-S01成都春熙）及华南春节快闪店（SZ-P01深圳万象天地）面临年货采购客流高峰与节前春运员工返乡休假双重冲击。"),
        ("规划目标", "①按R-01测算3店14天分早/中/晚班一线导购需求；②按R-02执行收银与支持岗差异化口径；③按R-03由逐日可用工时折算全职/兼职标准班次；④按R-04判定126条分池供需缺口与严重度；⑤按R-05给出最优增补组合与CNY成本对比（含紧邻02-16~02-19除夕~初三法定三薪3.0×联动测算）；⑥按R-06完成高峰日与时段结构分析。"),
        ("输入清单", "附件01_门店档案与排班规则.xlsx；附件02_人员编制与逐日可用工时.xlsx；附件03_分日分时段客流与业务预测.xlsx；附件04_费率成本与增补规则.xlsx；附件05_任务单与验收标准.xlsx。"),
        ("交付物", "deliverables/门店人力供给规划表.xlsx（含6个Sheet：分池供需与处置明细 / 分日分班一线测算与时段结构 / 分店与分池汇总 / 高峰日与时段结构分析 / 增补方案与成本对比 / 核心汇总指标）。"),
        ("精度与口径", "1标准班次=8.0h；班次保留2位小数（0.25增量）；金额CNY精确至分；百分比保留1位小数并标明分母。"),
    ]
    rr = 3
    for k, v in task_info:
        ws.cell(row=rr, column=1, value=k).font = SECT_FONT
        ws.cell(row=rr, column=2, value=v).alignment = WRAP
        ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=6)
        rr += 1
    ws.column_dimensions["A"].width = 14
    for col in "BCDEF":
        ws.column_dimensions[col].width = 24

    ws2 = wb.create_sheet("验收标准")
    acc = [
        ("AC-01", "一线班次与中班测算", "42个门店-日均按早/晚底线、早/晚4h承载、全天8h承载联合测算；SH-S01/CD-S01设中班，SZ-P01无中班并将冗余并入晚班"),
        ("AC-02", "收银与支持差异口径", "3店收银均满足客流或交易阈值加开+1；支持岗SH-S01/CD-S01周末或O2O达标+1，SZ-P01固定1班/日"),
        ("AC-03", "全职兼职逐日折算", "由附件02逐日可用工时/8.0精准折算，正确扣除返乡年假/离职停班/培训期/病休/待到岗0h记录"),
        ("AC-04", "分池缺口判定", "126条门店×日期×池独立判定富余/平衡/轻度缺口/重度缺口(>=25%或破底线)"),
        ("AC-05", "处置优化与三薪对比", "严格执行收银/支持禁短招、借调优先级、全职加班上限分配；算出优化成本、纯加班对比节降与法定3.0×三薪参考"),
        ("AC-06", "高峰日与时段结构", "按门店高峰阈值识别高峰日，输出早/午/晚客流占比、中班触发天数与高峰日缺口集中度"),
        ("AC-07", "交付物完整自洽", "6个Sheet齐全，126行明细与分店/分池/周度汇总加总100%一致，未覆盖预警明细单独列示"),
    ]
    put_table(ws2, 1, ["编号", "验收项", "验收标准"], acc, widths=[8, 22, 92])

    ws3 = wb.create_sheet("边界与异常核查清单")
    edge = [
        ("边界01", "CD-S01 Week2返乡冲击", "罗文博(EMP-CD-04)、邓雅琪(EMP-CD-05)自02-02起连续7天返乡年假0h，叠加收银胡俊峰(EMP-CD-07)02-07~08返乡事假0h，导致成都店W2供给大幅下滑"),
        ("边界02", "SH-S01离职/培训/病休", "徐志明(EMP-SH-05)02-01起离职停班；何美琪(EMP-SH-06)01-26~27培训期0h；冯佳琪(EMP-SH-08)02-04~06病休3天0h"),
        ("边界03", "SZ-P01快闪兼职待到岗", "吴梓轩(EMP-SZ-PT03)证件审核中，01-26~29可用0h，01-30起上岗；支持岗固定1班/日；全店无中班且无借调配额"),
        ("边界04", "非整班兼职折算", "6h兼职=0.75班次、4h兼职=0.50班次，由此产生的0.25/0.50/0.75班次微缺口按D-01/D-02分流(<=2h用加班)"),
        ("边界05", "极值未覆盖预警", "受收银/支持禁短招及门店全职加班上限限制，个别高峰日余留未覆盖工时须入风险台账，提请店长顶岗"),
        ("边界06", "春节法定三薪联动口径", "2026年除夕~初三为02-16~02-19（3.0×法定三薪），本双周为01-26~02-08（1.5×/2.0×），不可混淆倍率但需并列三薪压力测算"),
    ]
    put_table(ws3, 1, ["编号", "边界项", "核查要点"], edge, widths=[9, 22, 90])
    wb.save(os.path.join(ATT, "附件05_任务单与验收标准.xlsx"))


# ============ 9. 生成交付物：《门店人力供给规划表.xlsx》（6 Sheets） ============
def write_deliverable():
    S = STATS
    wb = openpyxl.Workbook()

    # Sheet 1: 分池供需与处置明细 (126行)
    ws1 = wb.active
    ws1.title = "分池供需与处置明细"
    add_title(ws1, 1, f"棉朵BloomBaby 门店分池供需缺口与增补处置明细（{S['scenario']['window']} · {S['scenario']['pool_records']}条 · CNY）")
    add_note(ws1, 2, "口径：1标准班次=8.0h；缺口率=缺口班次/需求班次；重度缺口=缺口率>=25%或破门店安全底线；严禁收银/支持池外招临时小时工。")
    hdr1 = [
        "日期", "星期", "周期", "门店代码", "门店名称", "岗位池", "是否高峰日",
        "需求班次", "全职有效班次", "兼职折算班次", "总有效供给", "净差额班次",
        "净缺口班次", "缺口工时h", "缺口率", "缺口状态", "处置方案",
        "区域借调h", "春节短招h", "全职加班h", "未覆盖预警h",
        "增补成本CNY", "纯加班对比CNY", "法定3×对比CNY", "处理说明",
    ]
    data1 = [
        [
            r["date"], r["weekday"], r["week"], r["store"], r["store_name"], r["pool"],
            "是" if r["is_peak"] else "否",
            r["dem_shifts"], r["ft_shifts"], r["pt_shifts"], r["sup_shifts"], r["net_shifts"],
            r["gap_shifts"], r["gap_h"], r["gap_rate"], r["status"], r["remedy"],
            r["borrow_h"], r["temp_h"], r["ot_h"], r["unmet_h"],
            r["cost_cny"], r["all_ot_cost_cny"], r["holiday3x_cost_cny"], r["note"],
        ]
        for r in POOL_ROWS
    ]
    put_table(ws1, 3, hdr1, data1,
              fmts={9: "0.00", 10: "0.00", 11: "0.00", 12: "0.00", 13: "0.00", 14: "0.0",
                    15: "0.0%", 18: "0.0", 19: "0.0", 20: "0.0", 21: "0.0",
                    22: "#,##0.00", 23: "#,##0.00", 24: "#,##0.00"},
              widths=[11, 6, 8, 9, 20, 10, 9, 9, 11, 11, 10, 10, 10, 10, 8, 10, 26, 10, 10, 10, 11, 12, 13, 13, 42])

    # Sheet 2: 分日分班一线测算与时段结构 (42行)
    ws2 = wb.create_sheet("分日分班一线测算与时段结构")
    add_title(ws2, 1, "分日分班一线导购需求测算与时段结构（42个门店-日）")
    add_note(ws2, 2, "一线总需求=早班+中班+晚班；SZ-P01快闪店不设中班，午后冗余需求并入晚班；收银/支持按R-02差异口径同步列示。")
    hdr2 = [
        "日期", "星期", "周期", "门店代码", "门店名称", "早段客流", "午后客流", "晚高峰客流", "全天总客流",
        "早段占比", "午后占比", "晚高峰占比", "交易笔数", "O2O件数", "是否高峰日",
        "一线早班", "一线中班", "一线晚班", "一线总需求", "收银需求", "支持需求", "全店总需求班次", "全店有效供给", "全店净缺口",
    ]
    data2 = [
        [
            r["date"], r["weekday"], r["week"], r["store"], r["store_name"],
            r["e_traf"], r["m_traf"], r["l_traf"], r["tot_traf"],
            r["e_pct"], r["m_pct"], r["l_pct"], r["tx_cnt"], r["o2o_pkg"],
            "是" if r["is_peak"] else "否",
            r["line_early"], r["line_mid"], r["line_late"], r["line_total"],
            r["cash_req"], r["sup_req"], r["total_dem_shifts"], r["total_sup_shifts"], r["total_gap_shifts"],
        ]
        for r in DAY_STORE
    ]
    put_table(ws2, 3, hdr2, data2,
              fmts={10: "0.0%", 11: "0.0%", 12: "0.0%", 23: "0.00", 24: "0.00"},
              widths=[11, 6, 8, 9, 20, 9, 9, 10, 10, 9, 9, 9, 9, 9, 9, 9, 9, 9, 10, 9, 9, 12, 11, 10])

    # Sheet 3: 分店与分池汇总
    ws3 = wb.create_sheet("分店与分池汇总")
    add_title(ws3, 1, "分门店、分岗位池及两周返乡冲击对比汇总")
    ws3.cell(row=3, column=1, value="一、分门店汇总（14天全周期）").font = SECT_FONT
    hdr3a = ["门店代码", "门店名称", "预测总客流", "高峰日数", "中班触发日", "需求班次", "全职供给", "兼职供给", "总有效供给", "总缺口班次", "缺口工时h", "缺口率", "重度缺口数", "轻度缺口数", "借调h", "短招h", "加班h", "未覆盖h", "增补成本CNY"]
    data3a = []
    for s in STORE_ORDER:
        v = S["by_store"][s]
        data3a.append([
            s, v["name"], v["tot_traffic"], v["peak_days"], v["mid_shift_days"],
            v["dem_shifts"], v["ft_shifts"], v["pt_shifts"], v["sup_shifts"],
            v["gap_shifts"], v["gap_h"], v["gap_rate_pct"] / 100.0,
            v["severe_n"], v["mild_n"], v["borrow_h"], v["temp_h"], v["ot_h"], v["unmet_h"], v["cost_cny"],
        ])
    ov = S["overall"]
    rm = S["remedy"]
    data3a.append([
        "合计", "全部3门店", ov["tot_traffic"], S["peak_analysis"]["peak_store_days"], S["line_shifts"]["mid_triggered_store_days"],
        ov["dem_shifts"], ov["ft_shifts"], ov["pt_shifts"], ov["sup_shifts"],
        ov["gap_shifts"], ov["gap_h"], ov["gap_rate_pct"] / 100.0,
        ov["status_cnt"]["重度缺口"], ov["status_cnt"]["轻度缺口"],
        rm["borrow_h"], rm["temp_h"], rm["ot_h"], rm["unmet_h"], rm["total_cost_cny"],
    ])
    rr = put_table(ws3, 4, hdr3a, data3a,
                   fmts={7: "0.00", 8: "0.00", 9: "0.00", 10: "0.00", 11: "0.0", 12: "0.0%", 15: "0.0", 16: "0.0", 17: "0.0", 18: "0.0", 19: "#,##0.00"},
                   widths=[9, 22, 11, 9, 10, 9, 9, 9, 10, 10, 10, 8, 10, 10, 8, 8, 8, 9, 13])

    rr += 2
    ws3.cell(row=rr, column=1, value="二、分岗位池汇总（14天全周期）").font = SECT_FONT
    hdr3b = ["岗位池", "需求班次", "全职供给", "兼职供给", "总有效供给", "净缺口班次", "缺口工时h", "缺口率", "重度缺口数", "轻度缺口数", "借调h", "短招h", "加班h", "未覆盖h", "增补成本CNY"]
    data3b = []
    for p in POOLS:
        v = S["by_pool"][p]
        data3b.append([
            p, v["dem_shifts"], v["ft_shifts"], v["pt_shifts"], v["sup_shifts"],
            v["gap_shifts"], v["gap_h"], v["gap_rate_pct"] / 100.0,
            v["severe_n"], v["mild_n"], v["borrow_h"], v["temp_h"], v["ot_h"], v["unmet_h"], v["cost_cny"],
        ])
    rr = put_table(ws3, rr + 1, hdr3b, data3b,
                   fmts={3: "0.00", 4: "0.00", 5: "0.00", 6: "0.00", 7: "0.0", 8: "0.0%", 11: "0.0", 12: "0.0", 13: "0.0", 14: "0.0", 15: "#,##0.00"},
                   widths=[12, 9, 9, 9, 10, 10, 10, 8, 10, 10, 8, 8, 8, 9, 13])

    rr += 2
    ws3.cell(row=rr, column=1, value="三、Week 1 vs Week 2 春节返乡离岗冲击对比").font = SECT_FONT
    hdr3c = ["周期", "日期范围", "总客流", "需求班次", "全职供给", "兼职供给", "总有效供给", "净缺口班次", "缺口工时h", "缺口率", "增补成本CNY"]
    data3c = []
    for w, rng in [("Week 1", "01-26 ~ 02-01"), ("Week 2", "02-02 ~ 02-08")]:
        v = S["by_week"][w]
        data3c.append([
            w, rng, v["tot_traffic"], v["dem_shifts"], v["ft_shifts"], v["pt_shifts"],
            v["sup_shifts"], v["gap_shifts"], v["gap_h"], v["gap_rate_pct"] / 100.0, v["cost_cny"],
        ])
    put_table(ws3, rr + 1, hdr3c, data3c,
              fmts={5: "0.00", 6: "0.00", 7: "0.00", 8: "0.00", 9: "0.0", 10: "0.0%", 11: "#,##0.00"},
              widths=[10, 16, 10, 9, 9, 9, 10, 10, 10, 8, 13])

    # Sheet 4: 高峰日与时段结构分析
    ws4 = wb.create_sheet("高峰日与时段结构分析")
    add_title(ws4, 1, "高峰日识别、时段结构对比与中班触发分析")
    pa = S["peak_analysis"]
    ls = S["line_shifts"]
    ws4.cell(row=3, column=1, value="一、全周期时段结构与一线三班分布").font = SECT_FONT
    rows4a = [
        ["早段客流 (10:00-14:00)", pa["slot_totals"]["early"], pa["slot_pct"]["early"] / 100.0, pa["peak_slot_pct"]["early"] / 100.0, f"一线早班={ls['early']}班({ls['early_pct']}%)"],
        ["午后客流 (14:00-18:00)", pa["slot_totals"]["mid"], pa["slot_pct"]["mid"] / 100.0, pa["peak_slot_pct"]["mid"] / 100.0, f"一线中班={ls['mid']}班({ls['mid_pct']}%)，触发{ls['mid_triggered_store_days']}店-日"],
        ["晚高峰客流 (18:00-22:00)", pa["slot_totals"]["late"], pa["slot_pct"]["late"] / 100.0, pa["peak_slot_pct"]["late"] / 100.0, f"一线晚班={ls['late']}班({ls['late_pct']}%)"],
        ["合计", ov["tot_traffic"], 1.0, 1.0, f"全周期一线总需求={ls['total']}班"],
    ]
    rr4 = put_table(ws4, 4, ["时段", "全周期客流人次", "全周期占比", "高峰日占比", "对应一线班次结构"],
                    rows4a, fmts={3: "0.0%", 4: "0.0%"}, widths=[24, 15, 13, 13, 44])

    rr4 += 2
    ws4.cell(row=rr4, column=1, value="二、高峰日清单（客流 >= 门店高峰阈值）").font = SECT_FONT
    peak_rows = [
        [r["date"], r["weekday"], r["store"], r["store_name"], r["tot_traf"], STORES[r["store"]]["peak_thr"],
         f"{r['e_pct']*100:.1f}% / {r['m_pct']*100:.1f}% / {r['l_pct']*100:.1f}%",
         r["line_early"], r["line_mid"], r["line_late"], r["total_dem_shifts"], r["total_sup_shifts"], r["total_gap_shifts"]]
        for r in DAY_STORE if r["is_peak"]
    ]
    put_table(ws4, rr4 + 1,
              ["日期", "星期", "门店代码", "门店名称", "预测客流", "高峰阈值", "早/午/晚占比", "一线早班", "一线中班", "一线晚班", "全店需求", "全店供给", "全店缺口"],
              peak_rows, fmts={12: "0.00", 13: "0.00"},
              widths=[11, 6, 9, 22, 9, 9, 20, 9, 9, 9, 9, 9, 9])

    # Sheet 5: 增补方案与成本对比
    ws5 = wb.create_sheet("增补方案与成本对比")
    add_title(ws5, 1, "增补渠道汇总、优化节降对比与春节三薪敏感性测算（CNY）")
    ws5.cell(row=3, column=1, value="一、分增补渠道投入与成本对比").font = SECT_FONT
    rows5a = [
        ["区域/总部借调", rm["borrow_h"], rm["borrow_shifts"], rm["borrow_cost_cny"], f"{rm['borrow_h']/ov['gap_h']*100:.1f}%（分母=总缺口工时{ov['gap_h']:.1f}h）", "SH-S01/CD-S01 一线与支持岗高峰优先"],
        ["春节小时工短招", rm["temp_h"], rm["temp_shifts"], rm["temp_cost_cny"], f"{rm['temp_h']/ov['gap_h']*100:.1f}%（分母=总缺口工时{ov['gap_h']:.1f}h）", "仅限一线导购池（>=4h缺口）"],
        ["内部全职加班", rm["ot_h"], rm["ot_shifts"], rm["ot_cost_cny"], f"{rm['ot_h']/ov['gap_h']*100:.1f}%（分母=总缺口工时{ov['gap_h']:.1f}h）", "收银/支持优先+一线微缺口兜底（平日1.5×/周末2.0×）"],
        ["已覆盖增补合计", rm["covered_h"], rm["covered_h"] / STD_SHIFT_H, rm["total_cost_cny"], f"{rm['coverage_rate_pct']}%（覆盖率）", "组合优化实际执行成本"],
        ["未覆盖缺口预警", rm["unmet_h"], rm["unmet_shifts"], 0.0, f"{rm['unmet_h']/ov['gap_h']*100:.1f}%（未覆盖率）", "超加班上限或禁短招池瓶颈，须店长顶岗"],
        ["对比基准：纯全职加班方案", ov["gap_h"], ov["gap_shifts"], rm["all_ot_cost_cny"], "100.0%（假设全靠FT加班）", f"优化组合比纯加班节省 ¥{rm['cost_saving_cny']:,.2f}（-{rm['saving_pct']}%）"],
        ["对比参考：除夕~初三法定三薪3.0×", ov["gap_h"], ov["gap_shifts"], rm["holiday3x_cost_cny"], "300%法定三薪口径", "02-16~02-19同缺口规模三薪兜底压力预算"],
    ]
    rr5 = put_table(ws5, 4, ["渠道/口径", "工时h", "折算班次", "成本CNY", "占总缺口工时比", "说明"],
                    rows5a, fmts={2: "0.0", 3: "0.00", 4: "#,##0.00"}, widths=[26, 10, 10, 14, 28, 48])

    rr5 += 2
    ws5.cell(row=rr5, column=1, value="二、未覆盖风险预警明细清单（须店长顶岗或紧急提前招募替补）").font = SECT_FONT
    rows5b = [
        [r["date"], r["store"], r["pool"], r["status"], r["gap_h"], r["unmet_h"],
         "权限禁短招且当日全职加班池已达上限，建议门店店长顶班或提前调入跨店持证储备"]
        for r in rm["unmet_records"]
    ]
    if not rows5b:
        rows5b = [["—", "—", "—", "无", 0.0, 0.0, "全部缺口已由组合方案闭环覆盖"]]
    put_table(ws5, rr5 + 1, ["日期", "门店代码", "岗位池", "缺口状态", "总缺口工时h", "未覆盖工时h", "风险缓释建议"],
              rows5b, fmts={5: "0.0", 6: "0.0"}, widths=[11, 9, 10, 10, 12, 12, 56])

    # Sheet 6: 核心汇总指标
    ws6 = wb.create_sheet("核心汇总指标")
    add_title(ws6, 1, "门店人力供给规划核心指标总览（与 stats.json 1:1 自洽）")
    sum_rows = [
        ["规划周期与范围", f"{S['scenario']['window']}（14天，3店×14天=42门店日，126条分池记录）", "棉朵BloomBaby国内直营+华南快闪"],
        ["员工花名册编制", f"{S['roster']['total_headcount']}人（FT {S['roster']['ft_count']}人 / PT {S['roster']['pt_count']}人）", "双周实际可用总工时=全部逐日工时加总"],
        ["双周总预测客流", f"{ov['tot_traffic']:,} 人次", f"高峰日{pa['peak_store_days']}门店-日占{pa['peak_traffic']:,}人次（{pa['peak_traffic_pct']}%）"],
        ["全周期总需求班次", f"{ov['dem_shifts']} 班次（{ov['dem_h']:,.1f}h）", "一线导购+收银+支持三池合计"],
        ["全周期有效供给班次", f"{ov['sup_shifts']:.2f} 班次（{ov['sup_h']:,.1f}h）", f"FT {ov['ft_shifts']:.2f}班 + PT折算 {ov['pt_shifts']:.2f}班"],
        ["分池供需净缺口", f"{ov['gap_shifts']:.2f} 班次（{ov['gap_h']:,.1f}h，缺口率{ov['gap_rate_pct']}%）", f"分母=总需求{ov['dem_shifts']}班；含缺口记录{ov['gap_records_n']}条/126条"],
        ["缺口严重度分布", f"富余{ov['status_cnt']['富余']} / 平衡{ov['status_cnt']['平衡']} / 轻度缺口{ov['status_cnt']['轻度缺口']} / 重度缺口{ov['status_cnt']['重度缺口']}", f"共126条门店×日期×池（破底线记录{ov['below_floor_n']}条）"],
        ["一线三班结构", f"早班{ls['early']}({ls['early_pct']}%) / 中班{ls['mid']}({ls['mid_pct']}%) / 晚班{ls['late']}({ls['late_pct']}%)", f"中班触发{ls['mid_triggered_store_days']}店-日（仅SH-S01/CD-S01）"],
        ["高峰日缺口集中度", f"高峰日缺口{pa['peak_gap_shifts']:.2f}班 / 平峰日{pa['normal_gap_shifts']:.2f}班", f"高峰日贡献{pa['peak_gap_share_pct']}%缺口（分母=总缺口{ov['gap_shifts']:.2f}班）"],
        ["增补工时结构", f"已覆盖{rm['covered_h']:.1f}h（覆盖率{rm['coverage_rate_pct']}%）：借调{rm['borrow_h']:.1f}h + 短招{rm['temp_h']:.1f}h + 加班{rm['ot_h']:.1f}h", f"未覆盖预警{rm['unmet_h']:.1f}h（{len(rm['unmet_records'])}条记录）"],
        ["优化增补执行成本", f"¥{rm['total_cost_cny']:,.2f}", f"借调¥{rm['borrow_cost_cny']:,.2f} + 短招¥{rm['temp_cost_cny']:,.2f} + 加班¥{rm['ot_cost_cny']:,.2f}"],
        ["成本节降效果", f"较纯全职加班方案(¥{rm['all_ot_cost_cny']:,.2f})节省 ¥{rm['cost_saving_cny']:,.2f}（-{rm['saving_pct']}%）", "分母=纯全职加班基准成本"],
        ["法定三薪窗联动测算", f"¥{rm['holiday3x_cost_cny']:,.2f}（按02-16~02-19除夕~初三3.0×倍率）", "同缺口规模法定三薪兜底敏感性预算"],
    ]
    put_table(ws6, 3, ["核心指标", "数值", "口径与说明"], sum_rows, widths=[22, 48, 48])

    wb.save(os.path.join(DEL, "门店人力供给规划表.xlsx"))


write_att01()
write_att02()
write_att03()
write_att04()
write_att05()
write_deliverable()

with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(STATS, f, ensure_ascii=False, indent=2)

print("Attachments:", sorted(os.listdir(ATT)))
print("Deliverables:", sorted(os.listdir(DEL)))
print("Key stats summary:")
print(json.dumps({
    "overall": STATS["overall"],
    "line_shifts": STATS["line_shifts"],
    "peak_analysis": STATS["peak_analysis"],
    "remedy": STATS["remedy"],
    "by_store": {k: {x: v[x] for x in ("dem_shifts", "sup_shifts", "gap_shifts", "gap_rate_pct", "severe_n", "mild_n", "peak_days", "mid_shift_days", "cost_cny", "unmet_h")} for k, v in STATS["by_store"].items()},
    "by_pool": {k: {x: v[x] for x in ("dem_shifts", "sup_shifts", "gap_shifts", "gap_rate_pct", "severe_n", "mild_n", "cost_cny", "unmet_h")} for k, v in STATS["by_pool"].items()},
    "by_week": STATS["by_week"],
}, ensure_ascii=False, indent=2))
