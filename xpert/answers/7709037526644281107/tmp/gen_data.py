#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037526644281107 门店排班与工时工作流 > 检查排班劳动规则（P1，meta_hit=true）
场景：棉朵BloomBaby 元旦跨年大促周（2025-12-29 至 2026-01-04，含 2026-01-01 元旦法定节假日与跨店借调）
  5家门店（国内直营 SH-S01/CD-S01 CNY + 北美合作 LA-P01/NY-P01/SEA-P01 USD）共50人×7天=350排班格，
  执行 L1~L10 排班劳动规则全核查与加班/假日/借调审批五要素（E1~E5）有效性核验。
产出：attachments/ 5份 xlsx + deliverables/ 1份 xlsx + tmp/stats.json
所有汇总数字与统计结果均由原始输入表真值程序化重算生成，禁止硬编码。
"""
import json
import os
import sys
from datetime import datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from xlsx_common import pct

TID = "7709037526644281107"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

# ============ 0. 基础参数与口径常量（全部写入附件01与附件05） ============
FX_USD_CNY = Decimal("7.10")
AUDIT_BASE_TIME = "2025-12-28 18:00"
WEEK_START = datetime(2025, 12, 29).date()
DATES = [(WEEK_START + timedelta(days=i)).strftime("%Y-%m-%d") for i in range(7)]
WEEKDAYS = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]
DATE_WD = dict(zip(DATES, WEEKDAYS))
HOLIDAY_DATE = "2026-01-01"

STORES = {
    "SH-S01": {"name": "上海直营旗舰店", "region": "国内直营", "currency": "CNY", "manager": "周敏", "ops_mgr": "林浩", "hrbp": "陈思琪", "holiday_rate": 3.0, "consec_ot_rate": 2.0},
    "CD-S01": {"name": "成都直营旗舰店", "region": "国内直营", "currency": "CNY", "manager": "赵婷", "ops_mgr": "林浩", "hrbp": "陈思琪", "holiday_rate": 3.0, "consec_ot_rate": 2.0},
    "LA-P01": {"name": "洛杉矶合作店", "region": "北美合作", "currency": "USD", "manager": "Emily Chen", "ops_mgr": "David Brooks", "hrbp": "Grace Wu", "holiday_rate": 1.5, "consec_ot_rate": 1.5},
    "NY-P01": {"name": "纽约合作店", "region": "北美合作", "currency": "USD", "manager": "Michael Ross", "ops_mgr": "David Brooks", "hrbp": "Grace Wu", "holiday_rate": 1.5, "consec_ot_rate": 1.5},
    "SEA-P01": {"name": "西雅图合作店", "region": "北美合作", "currency": "USD", "manager": "Hannah Kim", "ops_mgr": "David Brooks", "hrbp": "Grace Wu", "holiday_rate": 1.5, "consec_ot_rate": 1.5},
}

# 标准班次字典: code -> (名称, 开始, 结束, 跨度h, 用餐标注, 用餐扣减h)
SHIFT_LIB = {
    "M8": ("标准早班", "09:00", "18:00", 9.0, "已标注", 1.0),
    "D8": ("标准中班", "10:30", "19:30", 9.0, "已标注", 1.0),
    "E8": ("标准晚班", "13:00", "22:00", 9.0, "已标注", 1.0),
    "E8_LATE": ("延时晚班(22:30下班)", "13:30", "22:30", 9.0, "已标注", 1.0),
    "NYE8": ("跨年夜延晚班", "14:30", "23:30", 9.0, "已标注", 1.0),
    "OT9": ("大促延长班9h", "09:00", "19:00", 10.0, "已标注", 1.0),
    "OT10": ("大促延长班10h", "09:00", "20:00", 11.0, "已标注", 1.0),
    "OT11": ("大促超红线班11h", "09:00", "21:00", 12.0, "已标注", 1.0),
    "P4": ("兼职短班4h", "10:00", "14:00", 4.0, "无需标注(≤5h)", 0.0),
    "P4E": ("兼职晚短班4h", "17:00", "21:00", 4.0, "无需标注(≤5h)", 0.0),
    "P4_15": ("分裂中班4h", "15:00", "19:00", 4.0, "无需标注(≤5h)", 0.0),
    "P4_18": ("撞班晚段4h", "18:30", "22:30", 4.0, "无需标注(≤5h)", 0.0),
    "P5": ("兼职中班5h", "11:00", "16:00", 5.0, "无需标注(≤5h)", 0.0),
    "P6": ("兼职满额班6h", "10:00", "16:30", 6.5, "已标注", 0.5),
    "P7": ("兼职超限班7h", "10:00", "18:00", 8.0, "已标注", 1.0),
    "NB6": ("未标用餐6h班", "12:00", "18:00", 6.0, "未标注", 0.0),
    "NB8": ("未标用餐8h班", "10:00", "18:00", 8.0, "未标注", 0.0),
    "M8_HALFBRK": ("扣餐不足8.5h跨度班", "09:00", "17:30", 8.5, "已标注", 0.5),
}

# L1~L10 规则元数据与整改映射（附件01、附件05 镜像）
RULES_META = [
    ("L1", "单日净工时上限", "日级", "全职(成年)", "单日合并净工时≤8.0h直接合规；8.0h<净工时≤10.0h须有当日有效加班/假日审批且核准时长覆盖超出部分；>10.0h触硬红线，任何审批不可豁免", "8~10h须有效延时/假日审批；>10h无豁免", "红线违规", "拆减单日班次或补齐有效延时加班审批，严禁单日净工时>10.0h", "门店排班专员/店长"),
    ("L2", "同日多班与分裂班限制", "日级", "全员", "同一员工同日仅允许1段连续班次；严禁同店分裂多班或原属门店+借入门店同日双班叠加", "无豁免", "红线违规", "合并或取消同日第二段排班；跨店借调日原属店必须标注为借调出", "门店排班专员/排班系统管理员"),
    ("L3", "相邻班次最小休息间隔", "日级", "全员", "相邻两工作班次间连续休息时长必须≥11.0h（含2025-12-28末班下班至12-29首班衔接）", "无豁免", "红线违规", "调整次日早班为中/晚班或前移前日下班时间，确保班次间隔≥11.0h", "门店排班专员/店长"),
    ("L4", "周累计净工时上限", "周级", "全职(成年)", "周合并净工时≤40.0h直接合规；40.0h<周工时≤48.0h须有当周有效延时/连班加班审批且核准小时数≥(周工时-40.0)；>48.0h触硬红线，任何审批不可豁免", "40~48h须有效加班审批且额度足额；>48h无豁免", "红线违规", "核减超48h排班或补齐足额有效加班审批并核准加班预算", "店长/区域运营经理"),
    ("L5", "连续工作天数上限", "周级", "全员", "结合12-28前序连班天数计算跨周最大连班天数：≤5天合规；=6天须有有效连班加班审批；≥7天触硬红线（违反7天内至少休息1天），任何审批不可豁免", "第6天须有效连班加班审批；≥7天无豁免", "红线违规", "至少插排1天完整休息日，确保连续出勤≤6天（无有效审批≤5天）", "门店排班专员/店长"),
    ("L6", "未成年员工特殊保护", "日级", "未成年工(<18岁)", "严禁22:00-次日06:00夜班、严禁单日>8.0h加班、严禁2026-01-01法定假日出勤、严禁跨店借调", "无豁免", "红线违规", "立即撤换未成年工夜班/假日/加班/借调排班，改由成年全职员工顶替", "店长/区域人力资源BP"),
    ("L7", "兼职员工工时上限", "日级+周级", "兼职员工", "兼职员工单日合并净工时≤6.0h且周累计净工时≤24.0h；任一超限即违规", "无豁免", "红线违规", "削减兼职单日>6.0h时段或调减本周排班天数至周工时≤24.0h", "门店排班专员/店长"),
    ("L8", "用餐休息扣减标注规范", "日级", "全员出勤班次", "班次跨度>5.0h且<8.5h须显式标注用餐休息且扣减≥0.5h；跨度≥8.5h须显式标注且扣减≥1.0h（≤5.0h可免标注）", "跨度≤5.0h可不标注", "中度违规", "在排班系统补录合规用餐休息时段并核减净工时，防止隐性工时超时", "门店排班专员/排班系统管理员"),
    ("L9", "可用时段与已批休假冲突", "日级", "全员出勤日", "不得在已批休假(年假/病假/调休)日排班、不得在未提交可用时段日强排、不得排在申报可用时段窗口之外", "无豁免", "红线违规", "撤回休假冲突或超窗口排班，补齐员工可用时段确认后重排替代人手", "门店排班专员/店长"),
    ("L10", "元旦法定假日与跨店借调合规", "日级", "01-01出勤与跨店借调", "(1)01-01出勤须持五要素有效法定假日审批（国内300%禁调休抵扣，北美150%）；(2)跨店借调须持区域经理/HRBP签批的有效借调审批", "仅五要素全有效审批可放行", "红线违规", "补签合规300%法定假日/跨店借调审批并修正结算方式，否则取消当日出勤", "区域运营经理/区域人力资源BP"),
]
RULE_LOOKUP = {r[0]: r for r in RULES_META}

APPROVAL_5E_DESC = [
    ("E1", "审批状态有效", "审批状态必须为「已通过」", "待审批、已驳回、已撤回、草稿", "L1/L4/L5/L10"),
    ("E2", "人店匹配准确", "员工ID/姓名与花名册一致；跨店借调须准确填列借入门店且与实际出勤门店一致", "适用门店仍填原属门店或与出勤门店不符", "L10(跨店)/L1/L4/L5"),
    ("E3", "日期类型与结算合规", "生效日期覆盖对应排班日；01-01假日审批类型须为「法定假日出勤」且国内必须按「300%法定假日薪资」（北美「150% Holiday Pay」），禁调休抵扣", "过期日期、类型错配、国内01-01误选调休抵扣", "L1/L4/L5/L10"),
    ("E4", "核准时长足额覆盖", "核准加班时长≥对应单日超8h/假日出勤/借调时长；周汇总时有效延时+连班核准时长之和≥(周工时-40.0)", "核准小时数小于实际超出工时", "L1/L4/L10"),
    ("E5", "审批人权限合规", "严禁本人自批与普通员工越权审批；跨店借调须由「区域运营经理」或「区域HRBP」签批；本店加班/假日可由本店店长/区域运营经理/区域HRBP签批", "本人自批、普通顾问代批、单店店长越权批跨店借调", "L1/L4/L5/L10"),
]


def dec(v):
    return Decimal(str(v))


def q2(v):
    return float(dec(v).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def q1(v):
    return float(dec(v).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))


def parse_hm(hm_str):
    h, m = map(int, hm_str.split(":"))
    return h * 60 + m


def parse_dt(date_str, hm_str):
    return datetime.strptime(f"{date_str} {hm_str}", "%Y-%m-%d %H:%M")


def calc_age(dob_str, ref_date=WEEK_START):
    dob = datetime.strptime(dob_str, "%Y-%m-%d").date()
    return ref_date.year - dob.year - ((ref_date.month, ref_date.day) < (dob.month, dob.day))


# ============ 1. 构造 50 名门店员工花名册（附件02 Sheet2） ============
# (emp_id, name, store, role, emp_type, dob, hourly_wage, prev_end_1228, prev_consec_days)
RAW_EMPLOYEES = [
    # SH-S01 上海直营旗舰店 (12人: 全职成年9, 兼职2, 未成年1)
    ("E001", "周敏", "SH-S01", "店长", "全职", "1989-03-14", 55.0, "2025-12-28 18:00", 1),
    ("E002", "林静", "SH-S01", "资深育婴顾问", "全职", "1993-07-22", 45.0, "2025-12-28 18:00", 1),
    ("E003", "张浩宇", "SH-S01", "资深育婴顾问", "全职", "1994-11-05", 44.0, "2025-12-27 18:00", 0),
    ("E004", "陈美琪", "SH-S01", "育婴顾问", "全职", "1996-02-19", 40.0, "2025-12-28 18:00", 1),
    ("E005", "王俊杰", "SH-S01", "育婴顾问", "全职", "1995-08-30", 40.0, "2025-12-27 19:30", 0),
    ("E006", "李诗涵", "SH-S01", "收银主管", "全职", "1994-05-12", 42.0, "2025-12-28 18:00", 1),
    ("E007", "刘志远", "SH-S01", "理货主管", "全职", "1992-09-18", 41.0, "2025-12-28 18:00", 1),
    ("E008", "杨雪", "SH-S01", "育婴顾问", "全职", "1997-04-08", 38.0, "2025-12-28 22:30", 1),  # L3跨周衔接(12-28 22:30->12-29 09:00=10.5h)
    ("E009", "黄伟", "SH-S01", "理货员", "全职", "1995-12-03", 38.0, "2025-12-27 18:00", 0),      # L4硬上限50h
    ("E010", "徐悦", "SH-S01", "兼职导购", "兼职", "2001-06-11", 32.0, "2025-12-27 16:30", 0),    # L7边界PASS: 4*6h=24h
    ("E011", "孙文博", "SH-S01", "兼职理货", "兼职", "2002-01-25", 32.0, "2025-12-27 16:00", 0),  # L7周超25h(5*5h),同时每班5h免扣餐PASS
    ("E012", "陈小雨", "SH-S01", "寒假实习生", "未成年实习生", "2008-06-15", 28.0, "2025-12-27 18:00", 0),  # L6夜班(NYE8 23:30)

    # CD-S01 成都直营旗舰店 (10人: 全职成年7, 兼职2, 未成年1)
    ("E013", "赵婷", "CD-S01", "店长", "全职", "1990-08-19", 52.0, "2025-12-28 18:00", 1),
    ("E014", "周子豪", "CD-S01", "资深育婴顾问", "全职", "1993-01-27", 44.0, "2025-12-27 18:00", 0),  # 合法6天48h
    ("E015", "唐晓敏", "CD-S01", "育婴顾问", "全职", "1996-10-04", 39.0, "2025-12-28 18:00", 1),     # L1(OT9审批驳回)
    ("E016", "吴磊", "CD-S01", "资深育婴顾问", "全职", "1994-03-21", 43.0, "2025-12-27 18:00", 0),   # L10(越权借调至SH-S01)
    ("E017", "郑佳琪", "CD-S01", "育婴顾问", "全职", "1997-07-16", 38.0, "2025-12-28 18:00", 1),     # L1+L2+L10(同日双店撞班12h)
    ("E018", "何宇航", "CD-S01", "理货员", "全职", "1995-05-09", 37.0, "2025-12-27 19:30", 0),       # L3(12-31 NYE8->01-01 M8=9.5h)
    ("E019", "马丽", "CD-S01", "收银员", "全职", "1996-11-18", 38.0, "2025-12-28 18:00", 2),         # L5硬上限(12-28已连2天+5天=7连)
    ("E020", "罗明", "CD-S01", "兼职导购", "兼职", "2001-09-02", 30.0, "2025-12-27 16:00", 0),       # L8(NB6 6h未标用餐)
    ("E021", "高飞", "CD-S01", "兼职打包", "兼职", "2002-04-12", 30.0, "2025-12-27 16:00", 0),       # L9(01-02已批年假冲突)
    ("E022", "吴小杰", "CD-S01", "寒假实习生", "未成年实习生", "2008-09-20", 28.0, "2025-12-27 18:00", 0),  # L6(01-01假日+01-02 OT9)+L10

    # LA-P01 洛杉矶合作店 (10人: 全职成年8, 兼职2)
    ("E023", "Emily Chen", "LA-P01", "店长", "全职", "1988-05-10", 34.0, "2025-12-28 18:00", 1),
    ("E024", "Jason Miller", "LA-P01", "资深顾问", "全职", "1992-09-12", 28.0, "2025-12-27 18:00", 0),  # 合法OT9*2=42h
    ("E025", "Sophia Patel", "LA-P01", "育婴顾问", "全职", "1995-03-28", 26.0, "2025-12-27 18:00", 0),  # 合法借调至SEA-P01
    ("E026", "Ryan Brooks", "LA-P01", "理货主管", "全职", "1993-12-01", 26.0, "2025-12-28 18:00", 1),   # L1(OT10日期错配)
    ("E027", "Chloe Kim", "LA-P01", "育婴顾问", "全职", "1996-06-14", 25.0, "2025-12-27 18:00", 0),     # L4+L5(6天48h越权审批)
    ("E028", "Ethan White", "LA-P01", "收银员", "全职", "1997-01-20", 24.0, "2025-12-27 18:00", 0),     # L2(同店分裂班P4+P4E)
    ("E029", "Mia Garcia", "LA-P01", "育婴顾问", "全职", "1994-10-07", 25.0, "2025-12-27 19:30", 0),    # L3(12-31 NYE8->01-01 M8=9.5h)
    ("E030", "Noah Davis", "LA-P01", "理货员", "全职", "1995-08-15", 24.0, "2025-12-27 18:00", 0),      # L8(M8_HALFBRK 8.5h仅扣0.5h)
    ("E031", "Olivia Park", "LA-P01", "兼职导购", "兼职", "2001-11-23", 20.0, "2025-12-27 16:00", 0),   # L7日超(P7=7h, 周22h)
    ("E032", "Liam Nguyen", "LA-P01", "兼职打包", "兼职", "2002-02-09", 20.0, "2025-12-27 16:00", 0),

    # NY-P01 纽约合作店 (9人: 全职成年7, 兼职1, 未成年1)
    ("E033", "Michael Ross", "NY-P01", "店长", "全职", "1987-11-30", 35.0, "2025-12-28 18:00", 1),
    ("E034", "Rachel Green", "NY-P01", "资深顾问", "全职", "1991-04-22", 29.0, "2025-12-27 18:00", 0),  # 合法6天48h
    ("E035", "Daniel Brown", "NY-P01", "育婴顾问", "全职", "1994-07-05", 26.0, "2025-12-28 18:00", 1),  # L10(01-01待审批)
    ("E036", "Ava Wilson", "NY-P01", "收银员", "全职", "1996-09-14", 25.0, "2025-12-27 18:00", 0),      # L2(同店分裂班P4+P4_15)
    ("E037", "Kevin Clark", "NY-P01", "理货员", "全职", "1995-02-26", 25.0, "2025-12-27 18:00", 0),     # L4+L5(6天48h无任何审批)
    ("E038", "Bella Adams", "NY-P01", "育婴顾问", "全职", "1997-08-19", 25.0, "2025-12-27 18:00", 0),   # L8(NB8 8h未标用餐)
    ("E039", "Tyler Scott", "NY-P01", "育婴顾问", "全职", "1993-05-03", 26.0, "2025-12-27 18:00", 0),   # L9(12-30可用窗09-18却排E8)
    ("E040", "Zoe Martinez", "NY-P01", "兼职导购", "兼职", "2001-12-17", 21.0, "2025-12-27 16:00", 0),
    ("E041", "Lucas Hall", "NY-P01", "寒假实习生", "未成年实习生", "2008-04-10", 19.0, "2025-12-27 18:00", 0),  # L6(12-30 E8_LATE+01-03借调LA-P01)+L10

    # SEA-P01 西雅图合作店 (9人: 全职成年7, 兼职2)
    ("E042", "Hannah Kim", "SEA-P01", "店长", "全职", "1990-02-11", 33.0, "2025-12-28 18:00", 1),
    ("E043", "Nathan Reed", "SEA-P01", "资深顾问", "全职", "1992-06-28", 28.0, "2025-12-27 18:00", 0),  # L4+L5(6天48h自批)
    ("E044", "Grace Evans", "SEA-P01", "育婴顾问", "全职", "1995-10-15", 25.0, "2025-12-27 18:00", 0),  # 合法借调至LA-P01
    ("E045", "Dylan Moore", "SEA-P01", "理货主管", "全职", "1993-04-06", 26.0, "2025-12-27 18:00", 0),  # L3(01-02 E8_LATE->01-03 M8=10.5h)
    ("E046", "Lily Turner", "SEA-P01", "育婴顾问", "全职", "1996-12-22", 24.0, "2025-12-27 18:00", 0),  # L9(01-03未提交可用时段)
    ("E047", "Owen Cooper", "SEA-P01", "收银员", "全职", "1994-08-09", 24.0, "2025-12-27 18:00", 0),    # L9(12-29已批病假冲突)
    ("E048", "Ruby Howard", "SEA-P01", "育婴顾问", "全职", "1997-03-17", 25.0, "2025-12-27 18:00", 0),  # L10(01-01无审批)
    ("E049", "Caleb Price", "SEA-P01", "兼职理货", "兼职", "2001-07-04", 20.0, "2025-12-27 16:00", 0),  # L7(01-02 P7=7h 且 周=26h)
    ("E050", "Aria Foster", "SEA-P01", "兼职导购", "兼职", "2002-10-29", 20.0, "2025-12-27 16:00", 0),
]

EMP = {}
for row in RAW_EMPLOYEES:
    eid, name, store, role, etype, dob, wage, prev_end, prev_consec = row
    age = calc_age(dob)
    minor = age < 18
    st = STORES[store]
    EMP[eid] = {
        "eid": eid, "name": name, "store": store, "region": st["region"],
        "role": role, "etype": etype, "dob": dob, "age": age, "minor": minor,
        "currency": st["currency"], "wage": wage, "prev_end": prev_end, "prev_consec": prev_consec,
    }

# ============ 2. 构造 350 个排班格与可用时段/休假（附件02 Sheet3 & 附件03） ============
# 首先为50名员工建立干净且不冲突的默认7天排班，然后精确覆盖特殊正常案例与测试违规案例。
# 排班格项格式: None (OFF/LEAVE) 或 [(store_code, shift_code), ...]
sched = {}  # (eid, date) -> list of (store, shift_code)
avail = {}  # (eid, date) -> (submit_status, window_str, leave_type, note)

# 预设01-01合法值班骨干名单(各店3人，共15人；另加违规测试者E018/E029/E035/E048/E022等)
VALID_HOLIDAY_WORKERS = {
    "E001", "E003", "E004",  # SH-S01 (3)
    "E013", "E014", "E018",  # CD-S01 (3; E018持有效01-01审批但触发L3)
    "E023", "E024", "E029",  # LA-P01 (3; E029持有效01-01审批但触发L3)
    "E033", "E034", "E036",  # NY-P01 (3)
    "E042", "E043", "E044",  # SEA-P01 (3)
}

for eid, info in EMP.items():
    st = info["store"]
    for idx, d in enumerate(DATES):
        avail[(eid, d)] = ("已提交", "08:30-23:45", "无", "全天可用")
        sched[(eid, d)] = []

    if info["etype"] == "全职":
        # 默认5天×8h=40h；若含01-01，则安排 Mon,Tue,Thu(01-01),Fri,Sat，避开连续>5天
        if eid in VALID_HOLIDAY_WORKERS:
            work_days = [0, 1, 3, 4, 5]  # Mon,Tue,Thu,Fri,Sat -> 连班最多3天, 12-29衔接12-28=最多3天
        else:
            # 12-29休息(idx=0)以重置12-28前序连班，周二~周六连上5天(或休周四)
            work_days = [1, 2, 4, 5, 6]  # Tue,Wed,Fri,Sat,Sun -> 最多3天连班
        for idx in work_days:
            sc = "M8" if idx % 2 == 0 else "D8"
            sched[(eid, DATES[idx])] = [(st, sc)]
    elif info["etype"] == "兼职":
        # 默认兼职: 4天×P5=20h (周二/三/五/六)
        for idx in [1, 2, 4, 5]:
            sched[(eid, DATES[idx])] = [(st, "P5")]
    else:
        # 未成年实习生默认: 4天×M8=32h (周二/三/五/六，全白班，避开01-01与夜班)
        for idx in [1, 2, 4, 5]:
            sched[(eid, DATES[idx])] = [(st, "M8")]

# --- 注入合法边界与特殊场景 ---
# 1) E003 (SH-S01): 12-31~01-01 合法跨店支援 CD-S01 (M8), 持有效跨店+有效01-01假日审批
sched[("E003", "2025-12-31")] = [("CD-S01", "M8")]
sched[("E003", "2026-01-01")] = [("CD-S01", "M8")]
# E003 周工作日改为 Mon,Tue,Wed(CD),Thu(CD),Sat -> 5天40h
sched[("E003", "2026-01-02")] = []
sched[("E003", "2026-01-03")] = [("SH-S01", "M8")]

# 2) E025 (LA-P01): 01-02 合法跨店支援 SEA-P01 (D8)
sched[("E025", "2026-01-02")] = [("SEA-P01", "D8")]

# 3) E044 (SEA-P01): 01-03 合法跨店支援 LA-P01 (M8)
sched[("E044", "2026-01-03")] = [("LA-P01", "M8")]

# 4) E002 (SH-S01): 12-31 OT10 (10h) + 其余4天M8 = 42h, 持有效延时加班2h审批 (L1/L4 PASS)
sched[("E002", "2025-12-31")] = [("SH-S01", "OT10")]

# 5) E014 (CD-S01): 12-29~01-03 连续6天×8h=48h (12-28连班=0), 持有效连班加班8h+01-01假日审批 (L4/L5 PASS)
for idx in [0, 1, 2, 3, 4, 5]:
    sched[("E014", DATES[idx])] = [("CD-S01", "M8")]

# 6) E024 (LA-P01): 12-31 OT9 + 01-02 OT9 + 3*M8 = 42h, 持有效延时加班2h+01-01假日审批 (L1/L4 PASS)
sched[("E024", "2025-12-29")] = []
sched[("E024", "2025-12-31")] = [("LA-P01", "OT9")]
sched[("E024", "2026-01-02")] = [("LA-P01", "OT9")]

# 7) E034 (NY-P01): 12-30~01-04 连续6天×8h=48h, 持有效连班加班8h+01-01假日审批 (L4/L5 PASS)
sched[("E034", "2025-12-29")] = []
for idx in [1, 2, 3, 4, 5, 6]:
    sched[("E034", DATES[idx])] = [("NY-P01", "M8")]

# 8) E004 (SH-S01): 12-31 E8(13:00-22:00) -> 01-01 M8(09:00-18:00), 间隔恰好11.0h (L3边界PASS), 5天40h
sched[("E004", "2025-12-29")] = []
sched[("E004", "2025-12-31")] = [("SH-S01", "E8")]
sched[("E004", "2026-01-01")] = [("SH-S01", "M8")]

# 9) E010 (SH-S01 兼职): 4天×P6=24.0h 恰好压线合规 (L7边界PASS)
for idx in [1, 2, 4, 5]:
    sched[("E010", DATES[idx])] = [("SH-S01", "P6")]

# --- 注入显式违规案例（L1~L10 全覆盖）---
# L1 案例1: E007 (SH-S01) 12-31 OT11(11.0h>10h硬红线), 周总工时=8+8+11+8+4=39h<=40h -> 纯L1
sched[("E007", "2025-12-29")] = [("SH-S01", "M8")]
sched[("E007", "2025-12-30")] = [("SH-S01", "D8")]
sched[("E007", "2025-12-31")] = [("SH-S01", "OT11")]
sched[("E007", "2026-01-01")] = []
sched[("E007", "2026-01-02")] = [("SH-S01", "M8")]
sched[("E007", "2026-01-03")] = [("SH-S01", "P4")]
sched[("E007", "2026-01-04")] = []

# L1 案例2: E015 (CD-S01) 12-31 OT9(9.0h) 审批已驳回, 周总工时=8+9+8+8+5=38h<=40h -> 纯L1
sched[("E015", "2025-12-29")] = []
sched[("E015", "2025-12-30")] = [("CD-S01", "M8")]
sched[("E015", "2025-12-31")] = [("CD-S01", "OT9")]
sched[("E015", "2026-01-01")] = []
sched[("E015", "2026-01-02")] = [("CD-S01", "M8")]
sched[("E015", "2026-01-03")] = [("CD-S01", "D8")]
sched[("E015", "2026-01-04")] = [("CD-S01", "P5")]

# L1 案例3: E026 (LA-P01) 12-30 OT10(10.0h) 审批日期错配12-27, 周总=8+10+8+8+5=39h -> 纯L1
sched[("E026", "2025-12-29")] = []
sched[("E026", "2025-12-30")] = [("LA-P01", "OT10")]
sched[("E026", "2025-12-31")] = [("LA-P01", "M8")]
sched[("E026", "2026-01-01")] = []
sched[("E026", "2026-01-02")] = [("LA-P01", "D8")]
sched[("E026", "2026-01-03")] = [("LA-P01", "M8")]
sched[("E026", "2026-01-04")] = [("LA-P01", "P5")]

# L1+L2+L10 案例4: E017 (CD-S01) 01-02 原店M8 + 借调SH-S01 P4_18(18:30-22:30) = 同日双班12h且无借调审批
sched[("E017", "2026-01-02")] = [("CD-S01", "M8"), ("SH-S01", "P4_18")]
sched[("E017", "2026-01-03")] = [("CD-S01", "D8")]  # 1/2 22:30 -> 1/3 10:30 = 12h>=11h(L3 OK)
sched[("E017", "2026-01-04")] = []  # 周总=8+8+12+8=36h<=40h

# L2 案例2: E028 (LA-P01) 12-31 同店分裂两班 P4(10:00-14:00) + P4E(17:00-21:00) = 8h
sched[("E028", "2025-12-31")] = [("LA-P01", "P4"), ("LA-P01", "P4E")]

# L2 案例3: E036 (NY-P01) 01-03 同店分裂两班 P4(10:00-14:00) + P4_15(15:00-19:00) = 8h
sched[("E036", "2026-01-03")] = [("NY-P01", "P4"), ("NY-P01", "P4_15")]

# L3 案例1: E008 (SH-S01) 12-28末班22:30 -> 12-29 M8(09:00) = 10.5h < 11h
sched[("E008", "2025-12-29")] = [("SH-S01", "M8")]
sched[("E008", "2025-12-30")] = [("SH-S01", "D8")]
sched[("E008", "2025-12-31")] = []  # 重置连班，避免触发L5
sched[("E008", "2026-01-01")] = []
sched[("E008", "2026-01-02")] = [("SH-S01", "M8")]
sched[("E008", "2026-01-03")] = [("SH-S01", "D8")]
sched[("E008", "2026-01-04")] = [("SH-S01", "M8")]  # 周=40h, 最大连班=3天

# L3 案例2: E018 (CD-S01) 12-31 NYE8(14:30-23:30) -> 01-01 M8(09:00) = 9.5h < 11h (有01-01有效假日审批)
sched[("E018", "2025-12-31")] = [("CD-S01", "NYE8")]
sched[("E018", "2026-01-01")] = [("CD-S01", "M8")]
sched[("E018", "2026-01-02")] = []  # 保持连班<=3天

# L3 案例3: E029 (LA-P01) 12-31 NYE8(14:30-23:30) -> 01-01 M8(09:00) = 9.5h < 11h (有01-01有效假日审批)
sched[("E029", "2025-12-31")] = [("LA-P01", "NYE8")]
sched[("E029", "2026-01-01")] = [("LA-P01", "M8")]
sched[("E029", "2026-01-02")] = []

# L3 案例4: E045 (SEA-P01) 01-02 E8_LATE(13:30-22:30) -> 01-03 M8(09:00) = 10.5h < 11h
sched[("E045", "2026-01-02")] = [("SEA-P01", "E8_LATE")]
sched[("E045", "2026-01-03")] = [("SEA-P01", "M8")]

# L4 硬红线案例: E009 (SH-S01) 5天×OT10 = 50.0h > 48.0h (含有效10h延时加班审批使L1 PASS，仅触发L4硬红线)
for idx in [1, 2, 4, 5, 6]:
    sched[("E009", DATES[idx])] = [("SH-S01", "OT10")]

# L4+L5 案例2: E043 (SEA-P01) 连续6天×8h=48h (12-29~01-03), 含有效01-01假日审批，但连班加班审批为本人自批(E5失效)
for idx in [0, 1, 2, 3, 4, 5]:
    sched[("E043", DATES[idx])] = [("SEA-P01", "M8")]

# L4+L5 案例3: E027 (LA-P01) 连续6天×8h=48h (12-30~01-04), 连班加班审批由普通店员越权代批(E5失效)
for idx in [1, 2, 3, 4, 5, 6]:
    sched[("E027", DATES[idx])] = [("LA-P01", "M8")] if idx != 3 else []
# Wait: E027 连续6天必须包含 idx=3 (01-01) 若排12-30~01-04! 让E027走 12-29,30,31, 01-02,03,04 不连续!
# 所以让 E027 连续6天 = 12-29~01-03 并为 01-01 补有效法定假日审批 (或跳过01-01改用 12-28前序连班=1 + 12-29,30,31 + 01-02? 不, 1/1休就不连续)。给 E027 也安排有效 01-01 法定假日审批即可!
for idx in [0, 1, 2, 3, 4, 5]:
    sched[("E027", DATES[idx])] = [("LA-P01", "M8")]
sched[("E027", "2026-01-04")] = []

# L4+L5 案例4: E037 (NY-P01) 连续6天×8h=48h (12-29~01-03), 01-01持有有效假日审批，但完全无连班/周加班审批
for idx in [0, 1, 2, 3, 4, 5]:
    sched[("E037", DATES[idx])] = [("NY-P01", "M8")]

# L5 跨周硬红线案例: E019 (CD-S01) 12-28前序已连2天 + 12-29~01-02 连上5天×8h=40h (共7连天≥7), 有01-01有效假日审批, 40h(L4 OK) -> 纯L5!
for idx in [0, 1, 2, 3, 4]:
    sched[("E019", DATES[idx])] = [("CD-S01", "M8")]
sched[("E019", "2026-01-03")] = []
sched[("E019", "2026-01-04")] = []

# L6 未成年保护全维度案例:
# E012 (SH-S01, 17岁): 12-31 NYE8(14:30-23:30 夜班违规), 其余 12-30/01-02/01-03 M8 (32h)
sched[("E012", "2025-12-31")] = [("SH-S01", "NYE8")]
sched[("E012", "2026-01-04")] = []
# E022 (CD-S01, 17岁): 01-01 M8 (未成年假日出勤+无01-01审批->L6+L10), 01-02 OT9 (未成年加班9h>8h->L6)
sched[("E022", "2025-12-30")] = [("CD-S01", "M8")]
sched[("E022", "2025-12-31")] = []
sched[("E022", "2026-01-01")] = [("CD-S01", "M8")]
sched[("E022", "2026-01-02")] = [("CD-S01", "OT9")]
sched[("E022", "2026-01-03")] = [("CD-S01", "M8")]  # 周总=33h
# E041 (NY-P01, 17岁): 12-30 E8_LATE(13:30-22:30 夜班>22:00->L6), 12-31接D8(10:30起,间隔12h>=11h), 01-03 借调LA-P01 M8(未成年跨店+无借调审批->L6+L10)
sched[("E041", "2025-12-30")] = [("NY-P01", "E8_LATE")]
sched[("E041", "2025-12-31")] = [("NY-P01", "D8")]
sched[("E041", "2026-01-03")] = [("LA-P01", "M8")]

# L7 兼职限制案例:
# E031 (LA-P01 兼职): 12-31 P7(7.0h>6h) + 3*P5 = 22h<=24h -> 纯日级L7
sched[("E031", "2025-12-31")] = [("LA-P01", "P7")]
# E011 (SH-S01 兼职): 5天×P5 = 25.0h>24h (每日5h<=6h且免扣餐) -> 纯周级L7
for idx in [1, 2, 4, 5, 6]:
    sched[("E011", DATES[idx])] = [("SH-S01", "P5")]
# E049 (SEA-P01 兼职): 01-02 P7(7.0h>6h) + P6(6h) + P6(6h) + P5(5h) + P4(4h) = 28.0h>24h -> 日+周双L7
sched[("E049", "2025-12-30")] = [("SEA-P01", "P6")]
sched[("E049", "2025-12-31")] = [("SEA-P01", "P6")]
sched[("E049", "2026-01-02")] = [("SEA-P01", "P7")]
sched[("E049", "2026-01-03")] = [("SEA-P01", "P5")]
sched[("E049", "2026-01-04")] = [("SEA-P01", "P4")]

# L8 用餐休息扣减案例:
# E020 (CD-S01 兼职): 12-30 NB6(12:00-18:00 跨度6h未标用餐, net=6h<=6h) -> 纯L8
sched[("E020", "2025-12-30")] = [("CD-S01", "NB6")]
# E038 (NY-P01 全职): 01-02 NB8(10:00-18:00 跨度8h未标用餐, net=8h<=8h) -> 纯L8
sched[("E038", "2026-01-02")] = [("NY-P01", "NB8")]
# E030 (LA-P01 全职): 01-03 M8_HALFBRK(09:00-17:30 跨度8.5h仅扣0.5h<1.0h, net=8h) -> 纯L8
sched[("E030", "2026-01-03")] = [("LA-P01", "M8_HALFBRK")]

# L9 可用时段与休假冲突案例:
# E021 (CD-S01 兼职): 01-02 已批年假却被排P5
avail[("E021", "2026-01-02")] = ("已提交", "不可用", "年假", "已批元旦返乡年假")
# E039 (NY-P01 全职): 12-30 申报可用窗 09:00-18:00 却被排 E8(13:00-22:00)
avail[("E039", "2025-12-30")] = ("已提交", "09:00-18:00", "无", "晚间家庭照护")
sched[("E039", "2025-12-30")] = [("NY-P01", "E8")]
# E046 (SEA-P01 全职): 01-03 可用时段未提交却强排 D8
avail[("E046", "2026-01-03")] = ("未提交", "—", "无", "员工未按期填报")
# E047 (SEA-P01 全职): 12-29 已批病假却被排 M8
avail[("E047", "2025-12-29")] = ("已提交", "不可用", "病假", "已批病假休息")
sched[("E047", "2025-12-29")] = [("SEA-P01", "M8")]
sched[("E047", "2026-01-04")] = []  # 保持总出勤5天40h

# L10 法定假日01-01 & 跨店借调合规案例:
# E005 (SH-S01): 01-01 出勤 M8, 审批单误填「调休抵扣」(E3失败) -> L10
sched[("E005", "2026-01-01")] = [("SH-S01", "M8")]
sched[("E005", "2026-01-04")] = []  # 保持5天40h
# E048 (SEA-P01): 01-01 出勤 M8, 无任何01-01审批 -> L10
sched[("E048", "2026-01-01")] = [("SEA-P01", "M8")]
sched[("E048", "2026-01-04")] = []
# E035 (NY-P01): 01-01 出勤 M8, 审批状态「待审批」(E1失败) -> L10
sched[("E035", "2026-01-01")] = [("NY-P01", "M8")]
sched[("E035", "2026-01-04")] = []
# E016 (CD-S01): 01-02 跨店支援 SH-S01 M8 (CD-S01借调出), 借调审批由店长赵婷越权签批(E5失败) -> L10
sched[("E016", "2026-01-02")] = [("SH-S01", "M8")]

# 同时给几位正常休假的员工写几条合理的休息日/年假记录以增加真实性
avail[("E002", "2025-12-29")] = ("已提交", "不可用", "元旦调休", "按调休休假未排班")
avail[("E015", "2026-01-01")] = ("已提交", "不可用", "年假", "元旦休假未排班")
avail[("E030", "2026-01-01")] = ("已提交", "不可用", "无", "申请元旦休息")

# ============ 3. 构造加班与特殊排班审批台账（附件04 Sheet2） ============
# (apr_id, eid, apr_type, target_store, eff_dates, hours, pay_mode, status, approver, approver_role, submit_time, remark)
RAW_APPROVALS = []
apr_seq = 1


def add_apr(eid, apr_type, target_store, eff_dates, hours, pay_mode, status, approver, approver_role, submit_time, remark):
    global apr_seq
    aid = f"APR-2026-{apr_seq:03d}"
    apr_seq += 1
    RAW_APPROVALS.append((aid, eid, apr_type, target_store, eff_dates, hours, pay_mode, status, approver, approver_role, submit_time, remark))


# 有效 01-01 法定假日出勤审批 (18人: 15位骨干 + E019 + E027 + E037；店长本人由区域运营经理审批)
HOLIDAY_VALID_EIDS = sorted(VALID_HOLIDAY_WORKERS | {"E019", "E027", "E037"})
for eid in HOLIDAY_VALID_EIDS:
    st = EMP[eid]["store"]
    # E003 01-01借调至CD-S01
    t_store = "CD-S01" if eid == "E003" else st
    if EMP[eid]["role"] == "店长":
        approver_name = STORES[st]["ops_mgr"]
        approver_r = "区域运营经理"
    else:
        approver_name = STORES[st]["manager"]
        approver_r = "店长"
    pay_m = "300%法定假日薪资" if STORES[st]["currency"] == "CNY" else "150% Holiday Pay"
    add_apr(eid, "法定假日出勤", t_store, "2026-01-01", 8.0, pay_m, "已通过", approver_name, approver_r, "2025-12-24 14:20", "元旦法定假日骨干值班")

# 有效 跨店借调审批 (3人4天: E003, E025, E044, 均由区域运营经理或HRBP批准)
add_apr("E003", "跨店借调", "CD-S01", "2025-12-31,2026-01-01", 16.0, "跨店支援补贴+常规/假日倍率", "已通过", "林浩", "区域运营经理", "2025-12-25 10:15", "上海资深顾问飞援成都跨年大促")
add_apr("E025", "跨店借调", "SEA-P01", "2026-01-02", 8.0, "跨店支援常规倍率", "已通过", "David Brooks", "区域运营经理", "2025-12-26 11:00", "美西区域跨店支援")
add_apr("E044", "跨店借调", "LA-P01", "2026-01-03", 8.0, "跨店支援常规倍率", "已通过", "Grace Wu", "区域HRBP", "2025-12-26 16:40", "西雅图调援洛杉矶高峰期")

# 有效 延时加班/连班加班审批
add_apr("E002", "延时加班", "SH-S01", "2025-12-31", 2.0, "150%加班费", "已通过", "周敏", "店长", "2025-12-26 09:30", "跨年夜延长营业延时2h")
add_apr("E014", "连班加班", "CD-S01", "2026-01-03", 8.0, "200%或调休", "已通过", "赵婷", "店长", "2025-12-26 10:00", "元旦大促第6天连班特批")
add_apr("E024", "延时加班", "LA-P01", "2025-12-31,2026-01-02", 2.0, "150%加班费", "已通过", "Emily Chen", "店长", "2025-12-26 13:10", "两日各延时1h合计2h")
add_apr("E034", "连班加班", "NY-P01", "2026-01-04", 8.0, "150%加班费", "已通过", "Michael Ross", "店长", "2025-12-26 15:00", "纽约店第6天连班加班")
# 额外有效延时申请(测试硬红线不可豁免: E007 OT11 有3h审批仍触L1>10h; E009 5*OT10有10h审批使L1通过但仍触L4>48h)
add_apr("E007", "延时加班", "SH-S01", "2025-12-31", 3.0, "150%加班费", "已通过", "林浩", "区域运营经理", "2025-12-27 10:00", "申请延时3h但排班达11h突破硬红线")
add_apr("E009", "延时加班", "SH-S01", "2025-12-30,2025-12-31,2026-01-02,2026-01-03,2026-01-04", 10.0, "150%加班费", "已通过", "林浩", "区域运营经理", "2025-12-27 11:30", "五日各延时2h合10h但周工时50h超48h红线")

# 无效审批单（精确覆盖五要素 E1~E5 全部失败类型）
# INV-1 (E1: 待审批) -> E035 01-01
add_apr("E035", "法定假日出勤", "NY-P01", "2026-01-01", 8.0, "150% Holiday Pay", "待审批", "Michael Ross", "店长", "2025-12-28 09:00", "店长尚未点批")
# INV-2 (E1: 已驳回) -> E015 12-31 OT9
add_apr("E015", "延时加班", "CD-S01", "2025-12-31", 1.0, "150%加班费", "已驳回", "赵婷", "店长", "2025-12-27 15:20", "客流预测无需延时，店长已驳回")
# INV-3 (E3: 01-01国内误选调休抵扣) -> E005 01-01
add_apr("E005", "法定假日出勤", "SH-S01", "2026-01-01", 8.0, "调休抵扣", "已通过", "周敏", "店长", "2025-12-27 16:00", "错误勾选调休抵扣，违反法定假日300%刚性口径")
# INV-4 (E3: 生效日期错配) -> E026 12-30 OT10却填12-27
add_apr("E026", "延时加班", "LA-P01", "2025-12-27", 2.0, "150%加班费", "已通过", "Emily Chen", "店长", "2025-12-26 17:00", "审批单填写上周日期12-27，未覆盖12-30")
# INV-5 (E4: 核准时长不足) -> E037 01-03 连班加班仅批4h(<8h) -> 且测试E4
add_apr("E037", "连班加班", "NY-P01", "2026-01-03", 4.0, "150%加班费", "已通过", "Michael Ross", "店长", "2025-12-27 18:10", "仅核准4h半天加班，不足以覆盖第6天8h连班")
# INV-6 (E5: 本人自批) -> E043 连班加班
add_apr("E043", "连班加班", "SEA-P01", "2026-01-03", 8.0, "150%加班费", "已通过", "Nathan Reed", "资深顾问", "2025-12-27 19:00", "申请人Nathan Reed自建自批且非管理岗")
# INV-7 (E5: 单店店长越权批跨店借调) -> E016 01-02 借调 SH-S01
add_apr("E016", "跨店借调", "SH-S01", "2026-01-02", 8.0, "跨店支援常规倍率", "已通过", "赵婷", "店长", "2025-12-27 20:05", "成都店长越权签批跨店借调，未经区域经理/HRBP")
# INV-8 (E5: 非管理岗位普通店员代批) -> E027 连班加班
add_apr("E027", "连班加班", "LA-P01", "2026-01-03", 8.0, "150%加班费", "已通过", "Jason Miller", "资深顾问", "2025-12-27 21:00", "由同店资深顾问代点通过，无审批权限")

# ============ 4. 独立规则引擎：五要素核验 + L1~L10 全核查 ============
# 4.1 审批五要素核验
AUDITED_APPROVALS = []
VALID_APPROVALS = []

for row in RAW_APPROVALS:
    aid, eid, apr_type, target_store, eff_dates_s, hours, pay_mode, status, approver, approver_role, submit_t, remark = row
    emp = EMP[eid]
    st_info = STORES[emp["store"]]
    eff_list = [x.strip() for x in eff_dates_s.split(",") if x.strip()]

    # E1: 状态有效
    e1_ok = (status == "已通过")
    # E2: 人店匹配
    e2_ok = (eid in EMP) and (target_store in STORES)
    if apr_type == "跨店借调" and target_store == emp["store"]:
        e2_ok = False
    # E3: 日期类型与结算合规
    e3_ok = all(d in DATES for d in eff_list)
    if apr_type == "法定假日出勤":
        if HOLIDAY_DATE not in eff_list:
            e3_ok = False
        if st_info["currency"] == "CNY" and pay_mode != "300%法定假日薪资":
            e3_ok = False
        if st_info["currency"] == "USD" and pay_mode != "150% Holiday Pay":
            e3_ok = False
    # E4: 时长覆盖 (检查是否足够覆盖实际对应排班/连班/延时小时)
    e4_ok = hours > 0
    if apr_type == "法定假日出勤" and e3_ok:
        day_shifts = sched[(eid, HOLIDAY_DATE)]
        actual_h = sum(SHIFT_LIB[sc][3] - SHIFT_LIB[sc][5] for _, sc in day_shifts)
        if actual_h > 0 and hours < actual_h:
            e4_ok = False
    elif apr_type == "连班加班":
        # 对6天连班/超40h，核准时长须>=8.0h(覆盖第6天整班)
        if hours < 8.0:
            e4_ok = False
    elif apr_type == "延时加班":
        # 核准时长需覆盖生效日期集合中超出8h之和
        excess = 0.0
        for d in eff_list:
            if d in DATES:
                dh = sum(SHIFT_LIB[sc][3] - SHIFT_LIB[sc][5] for _, sc in sched[(eid, d)])
                if dh > 8.0:
                    excess += (dh - 8.0)
        if excess > 0 and hours < excess:
            e4_ok = False
    # E5: 审批人权限合规
    e5_ok = True
    if approver == emp["name"]:
        e5_ok = False
    if apr_type == "跨店借调":
        if not ((approver == st_info["ops_mgr"] and approver_role == "区域运营经理") or
                (approver == st_info["hrbp"] and approver_role == "区域HRBP")):
            e5_ok = False
    else:
        valid_approvers = {
            (st_info["manager"], "店长"),
            (st_info["ops_mgr"], "区域运营经理"),
            (st_info["hrbp"], "区域HRBP"),
        }
        if (approver, approver_role) not in valid_approvers:
            e5_ok = False

    fails_5e = []
    if not e1_ok:
        fails_5e.append(f"E1状态无效({status})")
    if not e2_ok:
        fails_5e.append(f"E2人店不匹配({target_store})")
    if not e3_ok:
        fails_5e.append(f"E3日期/结算不合规({eff_dates_s}|{pay_mode})")
    if not e4_ok:
        fails_5e.append(f"E4核准时长不足({hours}h)")
    if not e5_ok:
        fails_5e.append(f"E5审批权限无效({approver}/{approver_role})")

    is_valid = (len(fails_5e) == 0)
    rec = {
        "aid": aid, "eid": eid, "name": emp["name"], "home_store": emp["store"],
        "apr_type": apr_type, "target_store": target_store, "eff_dates": eff_dates_s,
        "eff_list": eff_list, "hours": hours, "pay_mode": pay_mode, "status": status,
        "approver": approver, "approver_role": approver_role, "submit_time": submit_t,
        "remark": remark,
        "e1": "通过" if e1_ok else "不通过",
        "e2": "通过" if e2_ok else "不通过",
        "e3": "通过" if e3_ok else "不通过",
        "e4": "通过" if e4_ok else "不通过",
        "e5": "通过" if e5_ok else "不通过",
        "valid": is_valid,
        "result": "有效" if is_valid else "无效",
        "fail_reason": "；".join(fails_5e) if fails_5e else "—",
    }
    AUDITED_APPROVALS.append(rec)
    if is_valid:
        VALID_APPROVALS.append(rec)


def find_approvals(eid, apr_types=None, date_str=None, target_store=None, valid_only=False):
    out = []
    for a in AUDITED_APPROVALS:
        if a["eid"] != eid:
            continue
        if valid_only and not a["valid"]:
            continue
        if apr_types and a["apr_type"] not in apr_types:
            continue
        if date_str and date_str not in a["eff_list"]:
            continue
        if target_store and a["target_store"] != target_store:
            continue
        out.append(a)
    return out


# 4.2 构建 350 排班格明细并逐格执行日级规则 (L1, L2, L3, L6, L7_day, L8, L9, L10) + 跨周期追踪
CELL_RECS = []
VIOLATIONS = []  # unique violations: (vid, rule_id, gran, severity, store, eid, name, date_or_week, actual, threshold, apr_ref, desc)
v_seq = 1


def add_violation(rule_id, gran, store, eid, date_or_week, actual, threshold, apr_ref, desc):
    global v_seq
    meta = RULE_LOOKUP[rule_id]
    vid = f"V-{v_seq:03d}"
    v_seq += 1
    VIOLATIONS.append({
        "vid": vid,
        "rule_id": rule_id,
        "rule_name": meta[1],
        "gran": gran,
        "severity": meta[6],
        "store": store,
        "eid": eid,
        "name": EMP[eid]["name"],
        "scope": date_or_week,
        "actual": actual,
        "threshold": threshold,
        "apr_ref": apr_ref,
        "desc": desc,
        "action": meta[7],
        "owner": meta[8],
    })


EMP_SUMMARY = []
cell_seq = 1

for eid in sorted(EMP.keys()):
    emp = EMP[eid]
    st_home = emp["store"]
    st_info = STORES[st_home]
    prev_end_dt = datetime.strptime(emp["prev_end"], "%Y-%m-%d %H:%M")
    consec = emp["prev_consec"]
    max_consec = consec
    worked_days = 0
    week_net_h = 0.0
    cross_store_h = 0.0
    holiday_h = 0.0
    emp_day_viol_rules = set()
    emp_week_viol_rules = set()
    emp_cells = []

    # 预先核算出勤日索引用于追踪连续工作天数与L5
    for d in DATES:
        shifts = sched[(eid, d)]
        cid = f"G-{cell_seq:03d}"
        cell_seq += 1
        av_sub, av_win, av_leave, av_note = avail[(eid, d)]
        is_holiday = (d == HOLIDAY_DATE)

        # 解析班次1与班次2
        s1 = shifts[0] if len(shifts) >= 1 else None
        s2 = shifts[1] if len(shifts) >= 2 else None

        def shift_info(s_pair):
            if not s_pair:
                return ("—", "OFF", "—", "—", 0.0, "—", 0.0, 0.0, None, None)
            st_c, sc = s_pair
            sname, st_t, ed_t, span_h, brk_lbl, brk_h = SHIFT_LIB[sc]
            net_h = round(span_h - brk_h, 2)
            sdt = parse_dt(d, st_t)
            edt = parse_dt(d, ed_t)
            return (st_c, sc, st_t, ed_t, span_h, brk_lbl, brk_h, net_h, sdt, edt)

        i1 = shift_info(s1)
        i2 = shift_info(s2)
        day_net_h = round(i1[7] + i2[7], 2)
        has_work = len(shifts) > 0
        is_cross = any(st_c != st_home for st_c, _ in shifts)
        cross_stores = sorted({st_c for st_c, _ in shifts if st_c != st_home})

        if has_work:
            worked_days += 1
            consec += 1
            if consec > max_consec:
                max_consec = consec
            week_net_h = round(week_net_h + day_net_h, 2)
            for st_c, sc in shifts:
                sh_net = SHIFT_LIB[sc][3] - SHIFT_LIB[sc][5]
                if st_c != st_home:
                    cross_store_h = round(cross_store_h + sh_net, 2)
                if is_holiday:
                    holiday_h = round(holiday_h + sh_net, 2)
        else:
            consec = 0

        # 计算与上一工作班次间隔小时
        rest_gap_h = None
        if has_work:
            first_start_dt = i1[8]
            rest_gap_h = round((first_start_dt - prev_end_dt).total_seconds() / 3600.0, 2)
            # 更新 prev_end_dt 为当日最后一个工作班次结束时间
            last_end_dt = i2[9] if s2 else i1[9]
            prev_end_dt = last_end_dt

        # 收集当日关联的所有审批单文本
        day_aprs = find_approvals(eid, date_str=d)
        apr_summary_str = "；".join(f"{a['aid']}({a['apr_type']}:{a['result']})" for a in day_aprs) if day_aprs else "无"

        # --- 日级规则检查 ---
        cell_rules = []
        cell_notes = []

        # L1: 全职(成年) 单日净工时 >8h需有效审批, >10h硬红线
        if emp["etype"] == "全职" and day_net_h > 8.0:
            if day_net_h > 10.0:
                cell_rules.append("L1")
                msg = f"单日净工时{day_net_h:.1f}h>10.0h绝对上限(不可豁免)"
                cell_notes.append(msg)
                add_violation("L1", "日级", st_home, eid, d, f"{day_net_h:.1f}h", "≤10.0h(硬上限)", apr_summary_str, msg)
            else:
                need_ot = round(day_net_h - 8.0, 2)
                if is_holiday:
                    val_aprs = [a for a in find_approvals(eid, {"法定假日出勤"}, date_str=d, valid_only=True) if a["hours"] >= day_net_h]
                else:
                    val_aprs = [a for a in find_approvals(eid, {"延时加班"}, date_str=d, valid_only=True) if a["hours"] >= need_ot]
                if not val_aprs:
                    cell_rules.append("L1")
                    msg = f"单日净工时{day_net_h:.1f}h>8.0h且无有效足额加班审批"
                    cell_notes.append(msg)
                    add_violation("L1", "日级", st_home, eid, d, f"{day_net_h:.1f}h", "≤8.0h(无有效审批)", apr_summary_str, msg)

        # L2: 同日多班/跨店撞班
        if len(shifts) >= 2:
            cell_rules.append("L2")
            desc_s = "+".join(f"{st_c}:{sc}({SHIFT_LIB[sc][1]}-{SHIFT_LIB[sc][2]})" for st_c, sc in shifts)
            msg = f"同日存在{len(shifts)}段班次:{desc_s}"
            cell_notes.append(msg)
            add_violation("L2", "日级", st_home, eid, d, f"{len(shifts)}班", "1班/日", apr_summary_str, msg)

        # L3: 相邻班次间隔 < 11.0h
        if rest_gap_h is not None and rest_gap_h < 11.0:
            cell_rules.append("L3")
            msg = f"相邻班次休息间隔{rest_gap_h:.1f}h<11.0h"
            cell_notes.append(msg)
            add_violation("L3", "日级", st_home, eid, d, f"{rest_gap_h:.1f}h", "≥11.0h", "—", msg)

        # L6: 未成年工保护 (<18岁)
        if emp["minor"] and has_work:
            l6_reasons = []
            for st_c, sc in shifts:
                _, st_t, ed_t, span_h, _, brk_h = SHIFT_LIB[sc]
                if parse_hm(st_t) < 360 or parse_hm(ed_t) > 1320:  # <06:00 or >22:00
                    l6_reasons.append(f"夜间排班({st_t}-{ed_t}含22:00后)")
                if st_c != st_home:
                    l6_reasons.append(f"违规跨店借调({st_c})")
            if day_net_h > 8.0:
                l6_reasons.append(f"单日加班({day_net_h:.1f}h>8.0h)")
            if is_holiday:
                l6_reasons.append("01-01法定假日出勤")
            if l6_reasons:
                cell_rules.append("L6")
                msg = f"未成年工({emp['age']}岁)触犯:" + "、".join(l6_reasons)
                cell_notes.append(msg)
                add_violation("L6", "日级", st_home, eid, d, "、".join(l6_reasons), "禁止夜班/加班/假日/借调", apr_summary_str, msg)

        # L7 日级: 兼职单日 > 6.0h
        if emp["etype"] == "兼职" and day_net_h > 6.0:
            cell_rules.append("L7")
            msg = f"兼职单日净工时{day_net_h:.1f}h>6.0h"
            cell_notes.append(msg)
            add_violation("L7", "日级", st_home, eid, d, f"{day_net_h:.1f}h", "兼职≤6.0h/日", "—", msg)

        # L8: 用餐扣减标注规范
        if has_work:
            l8_reasons = []
            for st_c, sc in shifts:
                _, _, _, span_h, brk_lbl, brk_h = SHIFT_LIB[sc]
                if span_h >= 8.5 and (brk_lbl != "已标注" or brk_h < 1.0):
                    l8_reasons.append(f"{sc}跨度{span_h:.1f}h仅扣{brk_h:.1f}h(<1.0h)")
                elif 5.0 < span_h < 8.5 and (brk_lbl != "已标注" or brk_h < 0.5):
                    l8_reasons.append(f"{sc}跨度{span_h:.1f}h({brk_lbl}/{brk_h:.1f}h<0.5h)")
            if l8_reasons:
                cell_rules.append("L8")
                msg = "用餐标注不合规:" + "；".join(l8_reasons)
                cell_notes.append(msg)
                add_violation("L8", "日级", st_home, eid, d, "；".join(l8_reasons), ">5h扣≥0.5h;≥8.5h扣≥1.0h", "—", msg)

        # L9: 可用时段与已批休假冲突
        if has_work:
            l9_reasons = []
            if av_leave != "无":
                l9_reasons.append(f"与已批{av_leave}冲突")
            elif av_sub != "已提交":
                l9_reasons.append("可用时段未提交强排")
            elif av_win == "不可用":
                l9_reasons.append("申报当日不可用")
            elif "-" in av_win:
                w_start, w_end = [parse_hm(x) for x in av_win.split("-")]
                for _, sc in shifts:
                    st_m, ed_m = parse_hm(SHIFT_LIB[sc][1]), parse_hm(SHIFT_LIB[sc][2])
                    if st_m < w_start or ed_m > w_end:
                        l9_reasons.append(f"班次{SHIFT_LIB[sc][1]}-{SHIFT_LIB[sc][2]}超出可用窗{av_win}")
            if l9_reasons:
                cell_rules.append("L9")
                msg = "；".join(l9_reasons)
                cell_notes.append(msg)
                add_violation("L9", "日级", st_home, eid, d, msg, "无休假冲突且在可用窗内", "—", msg)

        # L10: 元旦01-01法定假日 & 跨店借调合规
        if has_work:
            l10_reasons = []
            if is_holiday:
                val_hol = [a for a in find_approvals(eid, {"法定假日出勤"}, date_str=d, valid_only=True) if a["hours"] >= day_net_h]
                if not val_hol:
                    l10_reasons.append("01-01法定假日出勤缺少有效审批(或结算方式/状态/时长无效)")
            for st_c, sc in shifts:
                if st_c != st_home:
                    sh_net = SHIFT_LIB[sc][3] - SHIFT_LIB[sc][5]
                    val_cs = [a for a in find_approvals(eid, {"跨店借调"}, date_str=d, target_store=st_c, valid_only=True) if a["hours"] >= sh_net]
                    if not val_cs:
                        l10_reasons.append(f"跨店借调至{st_c}缺少区域经理/HRBP有效审批")
            if l10_reasons:
                cell_rules.append("L10")
                msg = "；".join(l10_reasons)
                cell_notes.append(msg)
                add_violation("L10", "日级", st_home, eid, d, msg, "01-01有效300%/150%审批+跨店区域审批", apr_summary_str, msg)

        for r_id in cell_rules:
            emp_day_viol_rules.add(r_id)

        if has_work:
            if is_cross and len(shifts) == 1:
                day_status = "跨店借调出勤"
            elif len(shifts) >= 2:
                day_status = "同日多班(异常)"
            else:
                day_status = "正常出勤"
        else:
            day_status = f"休假({av_leave})" if av_leave != "无" else "休息(OFF)"

        # 确定格内最高违规等级
        if not cell_rules:
            cell_sev = "无"
            cell_ok = "合规"
            cell_action = "无需整改"
        else:
            sevs = [RULE_LOOKUP[r][6] for r in cell_rules]
            cell_sev = "红线违规" if "红线违规" in sevs else "中度违规"
            cell_ok = "违规"
            cell_action = "；".join(RULE_LOOKUP[r][7] for r in cell_rules)

        c_rec = {
            "cid": cid, "date": d, "weekday": DATE_WD[d], "is_holiday": "是" if is_holiday else "否",
            "eid": eid, "name": emp["name"], "home_store": st_home, "day_status": day_status,
            "s1_store": i1[0], "s1_code": i1[1], "s1_start": i1[2], "s1_end": i1[3],
            "s1_span": i1[4], "s1_brk_lbl": i1[5], "s1_brk_h": i1[6], "s1_net_h": i1[7],
            "s2_store": i2[0], "s2_code": i2[1], "s2_start": i2[2], "s2_end": i2[3],
            "s2_span": i2[4], "s2_brk_lbl": i2[5], "s2_brk_h": i2[6], "s2_net_h": i2[7],
            "day_net_h": day_net_h, "is_cross": "是" if is_cross else "否",
            "cross_store": "、".join(cross_stores) if cross_stores else "—",
            "consec_to_date": consec if has_work else 0,
            "rest_gap_h": rest_gap_h if rest_gap_h is not None else "—",
            "av_sub": av_sub, "av_win": av_win, "av_leave": av_leave,
            "apr_str": apr_summary_str,
            "trig_rules": "、".join(cell_rules) if cell_rules else "—",
            "trig_count": len(cell_rules),
            "cell_sev": cell_sev, "cell_ok": cell_ok,
            "detail_note": "；".join(cell_notes) if cell_notes else "符合L1~L10及可用时段要求",
            "action": cell_action,
            "shifts_raw": shifts,
        }
        CELL_RECS.append(c_rec)
        emp_cells.append(c_rec)

    # --- 周级规则检查 (L4, L5, L7_week) ---
    week_aprs = find_approvals(eid)
    week_apr_str = "；".join(f"{a['aid']}({a['apr_type']}:{a['result']})" for a in week_aprs) if week_aprs else "无"

    # L4: 全职(成年)周累计净工时 >40h需有效延时/连班审批, >48h硬红线
    if emp["etype"] == "全职" and week_net_h > 40.0:
        if week_net_h > 48.0:
            emp_week_viol_rules.add("L4")
            msg = f"周累计净工时{week_net_h:.1f}h>48.0h绝对上限(不可豁免)"
            add_violation("L4", "周级", st_home, eid, "2025-12-29~01-04", f"{week_net_h:.1f}h", "≤48.0h(硬上限)", week_apr_str, msg)
        else:
            need_w_ot = round(week_net_h - 40.0, 2)
            val_ot_h = sum(a["hours"] for a in find_approvals(eid, {"延时加班", "连班加班"}, valid_only=True))
            if val_ot_h < need_w_ot:
                emp_week_viol_rules.add("L4")
                msg = f"周累计净工时{week_net_h:.1f}h>40.0h，有效加班核准{val_ot_h:.1f}h<超额{need_w_ot:.1f}h"
                add_violation("L4", "周级", st_home, eid, "2025-12-29~01-04", f"{week_net_h:.1f}h(有效批{val_ot_h:.1f}h)", "≤40.0h或有效加班批足超额", week_apr_str, msg)

    # L5: 连续工作天数 (含12-28前序连班): >=7天硬红线; =6天需有效连班加班审批
    if max_consec >= 7:
        emp_week_viol_rules.add("L5")
        msg = f"跨周连续出勤{max_consec}天(含12-28前序{emp['prev_consec']}天)≥7天硬上限"
        add_violation("L5", "周级", st_home, eid, "2025-12-29~01-04", f"{max_consec}天", "≤6天(硬上限)", week_apr_str, msg)
    elif max_consec == 6:
        val_consec_aprs = find_approvals(eid, {"连班加班"}, valid_only=True)
        if not val_consec_aprs:
            emp_week_viol_rules.add("L5")
            msg = f"跨周连续出勤{max_consec}天>5天且缺少有效连班加班审批"
            add_violation("L5", "周级", st_home, eid, "2025-12-29~01-04", f"{max_consec}天", "≤5天(无有效连班审批)", week_apr_str, msg)

    # L7 周级: 兼职周累计 > 24.0h
    if emp["etype"] == "兼职" and week_net_h > 24.0:
        emp_week_viol_rules.add("L7")
        msg = f"兼职周累计净工时{week_net_h:.1f}h>24.0h"
        add_violation("L7", "周级", st_home, eid, "2025-12-29~01-04", f"{week_net_h:.1f}h", "兼职≤24.0h/周", "—", msg)

    # 计算周度参考人工成本 (按附件01口径: 01-01按法定倍率, 其余日前8h按1.0x/超8h延时按1.5x, 非01-01正常<=8h累计超40h部分按门店连班倍率)
    wage_d = dec(emp["wage"])
    est_pay = Decimal("0.00")
    normal_pool = Decimal("0.00")
    for c_rec in emp_cells:
        dh = dec(c_rec["day_net_h"])
        if dh == 0:
            continue
        if c_rec["is_holiday"] == "是":
            est_pay += dh * wage_d * dec(st_info["holiday_rate"])
        else:
            base_part = min(dh, Decimal("8.0"))
            ot_part = max(Decimal("0.0"), dh - Decimal("8.0"))
            # 超过周40h的正常工时按门店连班倍率核算
            avail_norm = max(Decimal("0.0"), Decimal("40.0") - normal_pool)
            norm_at_1 = min(base_part, avail_norm)
            over_40_base = base_part - norm_at_1
            normal_pool += norm_at_1
            est_pay += norm_at_1 * wage_d * Decimal("1.0")
            est_pay += over_40_base * wage_d * dec(st_info["consec_ot_rate"])
            est_pay += ot_part * wage_d * Decimal("1.5")
    est_pay_local = q2(est_pay)
    est_pay_cny = q2(est_pay if emp["currency"] == "CNY" else est_pay * FX_USD_CNY)

    all_emp_rules = sorted(emp_day_viol_rules | emp_week_viol_rules, key=lambda x: int(x[1:]))
    EMP_SUMMARY.append({
        "eid": eid, "name": emp["name"], "home_store": st_home, "region": st_info["region"],
        "role": emp["role"], "etype": emp["etype"], "age": emp["age"], "minor": "是" if emp["minor"] else "否",
        "worked_days": worked_days, "prev_consec": emp["prev_consec"], "max_consec": max_consec,
        "week_net_h": week_net_h, "cross_store_h": cross_store_h, "holiday_h": holiday_h,
        "apr_count": len(week_aprs),
        "apr_valid_count": sum(1 for a in week_aprs if a["valid"]),
        "apr_invalid_count": sum(1 for a in week_aprs if not a["valid"]),
        "day_rules": "、".join(sorted(emp_day_viol_rules, key=lambda x: int(x[1:]))) if emp_day_viol_rules else "—",
        "week_rules": "、".join(sorted(emp_week_viol_rules, key=lambda x: int(x[1:]))) if emp_week_viol_rules else "—",
        "all_rules": "、".join(all_emp_rules) if all_emp_rules else "—",
        "compliant": "合规" if not all_emp_rules else "违规",
        "currency": emp["currency"], "wage": emp["wage"],
        "est_pay_local": est_pay_local, "est_pay_cny": est_pay_cny,
    })

# ============ 5. 汇总指标重算（全部写入 deliverables 与 stats.json） ============
total_employees = len(EMP)
total_cells = len(CELL_RECS)
worked_cells = sum(1 for c in CELL_RECS if c["day_net_h"] > 0)
off_leave_cells = total_cells - worked_cells
cross_cells = sum(1 for c in CELL_RECS if c["is_cross"] == "是")
holiday_work_cells = sum(1 for c in CELL_RECS if c["is_holiday"] == "是" and c["day_net_h"] > 0)
compliant_cells = sum(1 for c in CELL_RECS if c["cell_ok"] == "合规")
viol_cells = total_cells - compliant_cells
compliant_employees = sum(1 for e in EMP_SUMMARY if e["compliant"] == "合规")
viol_employees = total_employees - compliant_employees
total_violations = len(VIOLATIONS)
redline_violations = sum(1 for v in VIOLATIONS if v["severity"] == "红线违规")
medium_violations = sum(1 for v in VIOLATIONS if v["severity"] == "中度违规")

apr_total = len(AUDITED_APPROVALS)
apr_valid = sum(1 for a in AUDITED_APPROVALS if a["valid"])
apr_invalid = apr_total - apr_valid

# 规则维度汇总 L1~L10
RULE_STATS = []
for r_meta in RULES_META:
    rid = r_meta[0]
    rvs = [v for v in VIOLATIONS if v["rule_id"] == rid]
    distinct_emps = sorted({v["eid"] for v in rvs})
    stores_hit = sorted({v["store"] for v in rvs})
    RULE_STATS.append({
        "rule_id": rid,
        "rule_name": r_meta[1],
        "gran": r_meta[2],
        "severity": r_meta[6],
        "event_count": len(rvs),
        "emp_count": len(distinct_emps),
        "share_of_violations": f"{len(rvs)}/{total_violations}={len(rvs)/total_violations*100:.1f}%" if total_violations else "0/0=0.0%",
        "stores_hit": "、".join(stores_hit) if stores_hit else "—",
        "eids_hit": "、".join(distinct_emps) if distinct_emps else "—",
        "action": r_meta[7],
        "owner": r_meta[8],
    })

# 门店与区域维度汇总
STORE_STATS = []
for st_code, st_info in STORES.items():
    st_emps = [e for e in EMP_SUMMARY if e["home_store"] == st_code]
    st_cells = [c for c in CELL_RECS if c["home_store"] == st_code]
    st_viols = [v for v in VIOLATIONS if v["store"] == st_code]
    st_worked = sum(1 for c in st_cells if c["day_net_h"] > 0)
    st_comp_c = sum(1 for c in st_cells if c["cell_ok"] == "合规")
    st_comp_e = sum(1 for e in st_emps if e["compliant"] == "合规")
    st_cross_c = sum(1 for c in st_cells if c["is_cross"] == "是")
    st_net_h = round(sum(e["week_net_h"] for e in st_emps), 2)
    st_pay_local = q2(sum(e["est_pay_local"] for e in st_emps))
    st_pay_cny = q2(sum(e["est_pay_cny"] for e in st_emps))
    STORE_STATS.append({
        "store": st_code, "name": st_info["name"], "region": st_info["region"], "currency": st_info["currency"],
        "emp_n": len(st_emps), "cell_n": len(st_cells), "worked_cells": st_worked, "cross_cells": st_cross_c,
        "comp_cells": st_comp_c, "viol_cells": len(st_cells) - st_comp_c,
        "cell_comp_rate": pct(st_comp_c, len(st_cells)),
        "comp_emps": st_comp_e, "viol_emps": len(st_emps) - st_comp_e,
        "emp_comp_rate": pct(st_comp_e, len(st_emps)),
        "viol_events": len(st_viols),
        "total_net_h": st_net_h, "avg_net_h": round(st_net_h / len(st_emps), 2),
        "pay_local": st_pay_local, "pay_cny": st_pay_cny,
    })

dom_pay_cny = q2(sum(s["pay_cny"] for s in STORE_STATS if s["region"] == "国内直营"))
na_pay_usd = q2(sum(s["pay_local"] for s in STORE_STATS if s["region"] == "北美合作"))
na_pay_cny = q2(sum(s["pay_cny"] for s in STORE_STATS if s["region"] == "北美合作"))
total_pay_cny = q2(dom_pay_cny + na_pay_cny)
total_net_h_all = round(sum(e["week_net_h"] for e in EMP_SUMMARY), 2)

# ============ 6. Excel 样式与通用写入助手 ============
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
NOTE_FONT = Font(size=9, color="666666", italic=True)
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
WARN_FILL = PatternFill("solid", fgColor="FCE4D6")
OK_FILL = PatternFill("solid", fgColor="E2EFDA")
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP = Alignment(wrap_text=True, vertical="top")


def put_table(ws, start_row, headers, data, fmts=None, widths=None, status_col=None):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=start_row, column=j, value=h)
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.border = THIN
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for i, row in enumerate(data):
        r_idx = start_row + 1 + i
        for j, v in enumerate(row, 1):
            c = ws.cell(row=r_idx, column=j, value=v)
            c.border = THIN
            c.alignment = WRAP
            if fmts and j in fmts:
                c.number_format = fmts[j]
            if status_col and j == status_col:
                if v in ("违规", "无效", "红线违规", "不通过"):
                    c.fill = WARN_FILL
                elif v in ("合规", "有效", "通过"):
                    c.fill = OK_FILL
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


# ============ 7. 生成附件01~05 ============
# 附件01_排班劳动规则与审批制度.xlsx
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = add_title(ws, 1, "附件01 · 棉朵BloomBaby 门店排班劳动规则(L1~L10)与审批五要素制度")
r = add_note(ws, r + 1, f"品牌主体：棉朵BloomBaby｜排班周期：2025-12-29(周一)至2026-01-04(周日)，含2026-01-01元旦法定节假日｜核查基准时间：{AUDIT_BASE_TIME}。")
r = add_note(ws, r, "门店范围：国内直营店（SH-S01上海、CD-S01成都，CNY）与北美合作店（LA-P01洛杉矶、NY-P01纽约、SEA-P01西雅图，USD），共50人×7天=350排班格。")
r = add_note(ws, r, "汇率基准：USD/CNY = 7.10。违规计数口径：日级规则按(规则编号,员工ID,发生日期)去重计数，周级规则按(规则编号,员工ID,当周)计数；审批无效视同无审批，不得豁免L1/L4/L5/L10。")
ws.column_dimensions["A"].width = 115

ws2 = wb.create_sheet("L1~L10劳动规则")
r = add_title(ws2, 1, "门店排班劳动规则清单（L1~L10全规则判定标准）")
put_table(ws2, 3, ["规则编号", "规则名称", "核查维度", "适用对象", "阈值与判定逻辑", "豁免条件", "违规等级", "标准整改动作", "默认责任人"],
          RULES_META, widths=[9, 20, 10, 15, 58, 28, 10, 44, 22])

ws3 = wb.create_sheet("审批五要素与班次字典")
r = add_title(ws3, 1, "加班/法定假日/跨店借调审批有效性五要素核验标准（E1~E5）")
rr = put_table(ws3, 3, ["要素编号", "要素名称", "合格条件", "常见无效情形", "联动规则"], APPROVAL_5E_DESC, widths=[10, 18, 56, 40, 18])
ws3.cell(row=rr + 1, column=1, value="标准班次编码与时间字典").font = SECT_FONT
shift_rows = [[k, v[0], v[1], v[2], v[3], v[4], v[5], round(v[3] - v[5], 2)] for k, v in SHIFT_LIB.items()]
rr2 = put_table(ws3, rr + 2, ["班次编码", "班次名称", "开始时间", "结束时间", "跨度(h)", "用餐标注要求", "扣减(h)", "净工时(h)"],
                shift_rows, fmts={5: "0.0", 7: "0.0", 8: "0.0"}, widths=[14, 22, 10, 10, 10, 16, 10, 10])
ws3.cell(row=rr2 + 1, column=1, value="薪酬倍率与汇率估算口径").font = SECT_FONT
pay_rows = [
    ["国内直营(SH-S01/CD-S01)", "CNY", "1.0×", "1.5×(150%)", "2.0×(200%)", "3.0×(300%刚性，禁调休抵扣)", "7.10(USD/CNY基准)"],
    ["北美合作(LA/NY/SEA-P01)", "USD", "1.0×", "1.5×(150%)", "1.5×(150%)", "1.5×(150% Holiday Pay)", "按7.10折算CNY汇总"],
]
rr3 = put_table(ws3, rr2 + 2, ["区域门店", "原币种", "平班倍率", "日延时>8h倍率", "周超40h连班倍率", "2026-01-01元旦法定假日倍率", "折算说明"],
                pay_rows, widths=[24, 9, 10, 15, 16, 28, 24])
add_note(ws3, rr3 + 1, "参考周薪资核算口径：2026-01-01法定假日工时按法定倍率（国内3.0×/北美1.5×）；其余日期单日≤8.0h部分在周非假日累计≤40.0h内按1.0×、超出40.0h部分按周超40h连班倍率（国内2.0×/北美1.5×），单日>8.0h延时加班部分按1.5×。北美USD按7.10折算CNY汇总。")
wb.save(os.path.join(ATT, "附件01_排班劳动规则与审批制度.xlsx"))

# 附件02_门店员工花名册与可用时段.xlsx
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = add_title(ws, 1, "附件02 · 棉朵BloomBaby 50名门店员工花名册与可用时段申报明细")
r = add_note(ws, r + 1, "年龄与未成年口径：以排班周首日2025-12-29计算周岁，周岁<18岁认定为未成年工（L6特殊保护适用对象，共3人：E012/E022/E041）。")
r = add_note(ws, r, "跨周期衔接字段：「上期末班下班时间(12-28)」用于核算12-29早班休息间隔(L3≥11.0h)；「截止12-28已连班天数」用于合并计算跨周连续出勤天数(L5)。")
ws.column_dimensions["A"].width = 115

ws2 = wb.create_sheet("员工花名册")
emp_rows = []
for eid in sorted(EMP.keys()):
    e = EMP[eid]
    emp_rows.append([e["eid"], e["name"], e["store"], e["region"], e["role"], e["etype"], e["dob"],
                     e["age"], "是" if e["minor"] else "否", e["currency"], e["wage"], e["prev_end"], e["prev_consec"]])
put_table(ws2, 1, ["员工ID", "姓名", "所属门店", "区域", "岗位", "用工类型", "出生日期", "周岁(12-29)", "是否未成年",
                   "币种", "基础时薪", "上期末班下班时间(12-28)", "截止12-28已连班天数"],
          emp_rows, fmts={11: "#,##0.00"}, widths=[9, 14, 10, 10, 14, 14, 12, 11, 10, 7, 10, 22, 18], status_col=9)

ws3 = wb.create_sheet("可用时段与休假明细")
av_rows = []
av_seq = 1
for eid in sorted(EMP.keys()):
    e = EMP[eid]
    for d in DATES:
        sub, win, ltype, anote = avail[(eid, d)]
        av_rows.append([f"AV-{av_seq:03d}", eid, e["name"], e["store"], d, DATE_WD[d], sub, win, ltype, anote])
        av_seq += 1
put_table(ws3, 1, ["申报ID", "员工ID", "姓名", "所属门店", "日期", "星期", "申报状态", "可用时段窗口", "已批休假类型", "备注"],
          av_rows, widths=[10, 9, 14, 10, 12, 7, 10, 15, 13, 28])
wb.save(os.path.join(ATT, "附件02_门店员工花名册与可用时段.xlsx"))

# 附件03_元旦周门店排班表.xlsx
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = add_title(ws, 1, "附件03 · 元旦跨年大促周门店排班表（2025-12-29~2026-01-04，5店50人×7天=350排班格）")
r = add_note(ws, r + 1, "每行为1个(员工ID×日期)排班格，共350格；若同日存在第二段排班（同店分裂班或跨店撞班）填列在「班次2」字段中；净工时=跨度h-用餐扣减h。")
r = add_note(ws, r, "跨店借调字段：当出勤门店≠所属门店时视为跨店支援借调，须在附件04中具备区域运营经理或区域HRBP批准的有效「跨店借调」审批单。")
ws.column_dimensions["A"].width = 115

ws2 = wb.create_sheet("排班格明细(350格)")
g_rows = []
for c in CELL_RECS:
    g_rows.append([
        c["cid"], c["date"], c["weekday"], c["is_holiday"], c["eid"], c["name"], c["home_store"], c["day_status"],
        c["s1_store"], c["s1_code"], c["s1_start"], c["s1_end"], c["s1_span"], c["s1_brk_lbl"], c["s1_brk_h"],
        c["s2_store"], c["s2_code"], c["s2_start"], c["s2_end"], c["s2_span"], c["s2_brk_lbl"], c["s2_brk_h"],
        c["is_cross"], c["cross_store"]
    ])
put_table(ws2, 1, ["排班格ID", "日期", "星期", "是否法定假日", "员工ID", "姓名", "所属门店", "当日排班状态",
                   "班次1门店", "班次1编码", "班次1开始", "班次1结束", "班次1跨度h", "班次1用餐标注", "班次1扣减h",
                   "班次2门店", "班次2编码", "班次2开始", "班次2结束", "班次2跨度h", "班次2用餐标注", "班次2扣减h",
                   "是否跨店借调", "借入门店"],
          g_rows, fmts={13: "0.0", 15: "0.0", 20: "0.0", 22: "0.0"},
          widths=[10, 11, 7, 12, 9, 13, 10, 14, 10, 12, 10, 10, 11, 14, 11, 10, 12, 10, 10, 11, 14, 11, 12, 10])

ws3 = wb.create_sheet("门店日排班矩阵(50×7)")
m_rows = []
for eid in sorted(EMP.keys()):
    e = EMP[eid]
    row = [eid, e["name"], e["store"], e["etype"]]
    for d in DATES:
        shs = sched[(eid, d)]
        if not shs:
            _, _, ltype, _ = avail[(eid, d)]
            row.append(f"LEAVE({ltype})" if ltype != "无" else "OFF")
        else:
            row.append(" + ".join(f"{st_c}:{sc}" for st_c, sc in shs))
    m_rows.append(row)
put_table(ws3, 1, ["员工ID", "姓名", "所属门店", "用工类型"] + [f"{d}({DATE_WD[d]})" for d in DATES],
          m_rows, widths=[9, 13, 10, 13] + [18] * 7)
wb.save(os.path.join(ATT, "附件03_元旦周门店排班表.xlsx"))

# 附件04_加班与特殊排班审批台账.xlsx
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = add_title(ws, 1, "附件04 · 加班、元旦法定假日与跨店借调审批台账")
r = add_note(ws, r + 1, "审批台账记录了全部已提交的延时加班、连班加班、01-01法定假日出勤与跨店借调申请（含已通过、待审批、已驳回及越权/自批/错配记录）。")
r = add_note(ws, r, "五要素核验口径见附件01：必须同时满足E1状态已通过、E2人店匹配、E3日期/结算合规(国内01-01禁调休抵扣)、E4核准时长足额、E5审批人权限合规。")
ws.column_dimensions["A"].width = 115

ws2 = wb.create_sheet("审批台账明细")
apr_rows = []
for a in AUDITED_APPROVALS:
    apr_rows.append([a["aid"], a["eid"], a["name"], a["home_store"], a["apr_type"], a["target_store"],
                     a["eff_dates"], a["hours"], a["pay_mode"], a["status"], a["approver"], a["approver_role"],
                     a["submit_time"], a["remark"]])
put_table(ws2, 1, ["审批单ID", "员工ID", "姓名", "所属门店", "审批类型", "适用门店", "生效日期", "核准时长h",
                   "结算方式", "审批状态", "审批人", "审批人岗位", "提交时间", "审批备注"],
          apr_rows, fmts={8: "0.0"}, widths=[14, 9, 13, 10, 13, 10, 22, 10, 22, 10, 14, 14, 16, 36])

ws3 = wb.create_sheet("门店审批权限表")
perm_rows = [[k, v["name"], v["region"], v["manager"], v["ops_mgr"], v["hrbp"],
              "本店加班/假日可由店长、区域运营经理或区域HRBP批准；跨店借调仅区域运营经理或区域HRBP有权批准；严禁本人自批或普通店员代批"]
             for k, v in STORES.items()]
put_table(ws3, 1, ["门店编码", "门店名称", "区域", "合法店长", "合法区域运营经理", "合法区域HRBP", "审批权限边界"],
          perm_rows, widths=[10, 16, 10, 14, 18, 14, 68])
wb.save(os.path.join(ATT, "附件04_加班与特殊排班审批台账.xlsx"))

# 附件05_任务单与验收标准.xlsx
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "任务单"
r = add_title(ws, 1, "附件05 · 元旦跨年大促周门店排班合规核查任务单与验收标准")
TASK_INFO = [
    ("任务背景", "棉朵BloomBaby 元旦跨年大促周（2025-12-29至2026-01-04）覆盖国内SH-S01/CD-S01与北美LA-P01/NY-P01/SEA-P01共5家门店50名员工（350排班格），包含2026-01-01法定节假日与跨店支援借调。"),
    ("核查目标", "在锁版发布基准时间2025-12-28 18:00前完成：①附件04全部审批单E1~E5五要素有效性核验；②350排班格与50名员工周度L1~L10排班劳动规则全核查；③跨店/假日/加班参考人工成本测算（USD按7.10折算CNY）；④输出可执行整改动作清单。"),
    ("输入清单", "附件01_排班劳动规则与审批制度.xlsx；附件02_门店员工花名册与可用时段.xlsx；附件03_元旦周门店排班表.xlsx；附件04_加班与特殊排班审批台账.xlsx；附件05_任务单与验收标准.xlsx。"),
    ("交付物要求", "元旦周门店排班合规核查表.xlsx，须含6个Sheet：排班格合规核查明细、员工周度工时与合规汇总、审批有效性五要素核验、违规事件明细清单、L1~L10违规统计与门店对比、核心指标与整改行动总览。"),
    ("关键口径", "所有汇总计数与工时金额必须从附件明细重算；日级违规按(规则,员工,日期)去重，周级违规按(规则,员工,当周)计数；审批无效视同无审批；百分比须标注分母。"),
]
rr = 3
for k, v in TASK_INFO:
    ws.cell(row=rr, column=1, value=k).font = SECT_FONT
    ws.cell(row=rr, column=2, value=v).alignment = WRAP
    ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=6)
    rr += 1
ws.column_dimensions["A"].width = 14
for col in "BCDEF":
    ws.column_dimensions[col].width = 26

ws2 = wb.create_sheet("验收标准")
ACC = [
    ["AC-01", "L1~L10全规则覆盖", "对50名员工×7天=350排班格逐格逐人核查L1~L10全部规则，日级/周级维度不漏判不错判"],
    ["AC-02", "同日与跨周期衔接", "合并计算同日多班/跨店借调工时；L3相邻间隔<11h与L5连续天数须衔接12-28末班下班时间及前序连班天数"],
    ["AC-03", "审批五要素核验", "逐条核验附件04全部审批单E1~E5五要素；无效审批单(含待批/驳回/调休抵扣01-01/错日/短批/自批/越权)不得豁免L1/L4/L5/L10"],
    ["AC-04", "未成年与兼职专项", "准确识别3名<18岁未成年工与9名兼职员工；未成年夜班/加班/假日/借调全拦截，兼职日>6h/周>24h全拦截"],
    ["AC-05", "用餐与可用时段", "按>5h扣≥0.5h、≥8.5h扣≥1.0h核验L8用餐标注；按可用窗/已批休假/未提交核验L9冲突"],
    ["AC-06", "元旦假日与跨店合规", "国内01-01必须300%薪资刚性(禁调休抵扣)、北美150%；跨店借调必须区域运营经理或HRBP签批"],
    ["AC-07", "人工成本与汇率一致", "按附件01倍率核算各店及区域周人工参考成本，北美USD按7.10折算CNY汇总"],
    ["AC-08", "交付物自洽可审计", "6个Sheet汇总与明细加总一致，违规事件清单与L1~L10统计、门店对比及核心指标完全可复算"],
]
put_table(ws2, 1, ["编号", "验收项", "验收标准"], ACC, widths=[8, 22, 92])

ws3 = wb.create_sheet("违规等级与整改映射")
map_rows = [[m[0], m[1], m[2], m[6], m[7], m[8]] for m in RULES_META]
put_table(ws3, 1, ["规则编号", "规则名称", "核查维度", "违规等级", "标准整改建议", "默认责任人"],
          map_rows, widths=[10, 22, 12, 12, 56, 24])
wb.save(os.path.join(ATT, "附件05_任务单与验收标准.xlsx"))

# ============ 8. 生成交付物 元旦周门店排班合规核查表.xlsx ============
wb = openpyxl.Workbook()

# Sheet1: 排班格合规核查明细 (350行)
ws1 = wb.active
ws1.title = "排班格合规核查明细"
add_title(ws1, 1, f"排班格合规核查明细（共{total_cells}格：合规{compliant_cells}格 / 违规{viol_cells}格，基准{AUDIT_BASE_TIME}）")
add_note(ws1, 2, "净工时=班次跨度-用餐扣减；同日双班合并计入当日合并净工时；日级规则包含L1/L2/L3/L6/L7(日)/L8/L9/L10，周级规则(L4/L5/L7周)见Sheet2。")
h1 = ["排班格ID", "日期", "星期", "法定假日", "员工ID", "姓名", "所属门店", "当日状态", "班次1(门店:编码)", "班次2(门店:编码)",
      "班次1净工时h", "班次2净工时h", "当日合并净工时h", "跨店借调", "跨周连班天数", "距前班间隔h", "可用时段/休假",
      "关联审批单", "触发日级规则", "最高违规等级", "格合规状态", "核查说明", "整改建议"]
d1 = []
for c in CELL_RECS:
    s1_txt = f"{c['s1_store']}:{c['s1_code']}({c['s1_start']}-{c['s1_end']})" if c["s1_code"] != "OFF" else "OFF"
    s2_txt = f"{c['s2_store']}:{c['s2_code']}({c['s2_start']}-{c['s2_end']})" if c["s2_code"] != "OFF" else "—"
    av_txt = f"{c['av_sub']}|{c['av_win']}|假:{c['av_leave']}"
    d1.append([c["cid"], c["date"], c["weekday"], c["is_holiday"], c["eid"], c["name"], c["home_store"], c["day_status"],
               s1_txt, s2_txt, c["s1_net_h"], c["s2_net_h"], c["day_net_h"], c["is_cross"], c["consec_to_date"],
               c["rest_gap_h"], av_txt, c["apr_str"], c["trig_rules"], c["cell_sev"], c["cell_ok"], c["detail_note"], c["action"]])
put_table(ws1, 4, h1, d1, fmts={11: "0.0", 12: "0.0", 13: "0.0"},
          widths=[10, 11, 7, 9, 9, 13, 10, 14, 22, 22, 11, 11, 13, 9, 12, 12, 24, 28, 14, 11, 10, 38, 40], status_col=21)

# Sheet2: 员工周度工时与合规汇总 (50行)
ws2 = wb.create_sheet("员工周度工时与合规汇总")
add_title(ws2, 1, f"员工周度工时与规则核查汇总（50人：合规{compliant_employees}人 / 违规{viol_employees}人，合规率{pct(compliant_employees, total_employees)}）")
add_note(ws2, 2, "合并跨店借调工时与12-28前序连班天数；北美门店参考人工成本按 USD/CNY=7.10 折算。")
h2 = ["员工ID", "姓名", "所属门店", "区域", "岗位", "用工类型", "周岁", "未成年", "出勤天数", "12-28前序连班",
      "最大连班天数", "周合并净工时h", "其中跨店借调h", "其中01-01假日h", "关联审批数", "有效审批", "无效审批",
      "触发日级规则", "触发周级规则", "全部触发规则", "周合规状态", "原币种", "基础时薪", "周参考人工成本(原币)", "周参考人工成本(折算CNY)"]
d2 = [[e["eid"], e["name"], e["home_store"], e["region"], e["role"], e["etype"], e["age"], e["minor"],
       e["worked_days"], e["prev_consec"], e["max_consec"], e["week_net_h"], e["cross_store_h"], e["holiday_h"],
       e["apr_count"], e["apr_valid_count"], e["apr_invalid_count"], e["day_rules"], e["week_rules"],
       e["all_rules"], e["compliant"], e["currency"], e["wage"], e["est_pay_local"], e["est_pay_cny"]]
      for e in EMP_SUMMARY]
put_table(ws2, 4, h2, d2, fmts={12: "0.0", 13: "0.0", 14: "0.0", 23: "#,##0.00", 24: "#,##0.00", 25: "#,##0.00"},
          widths=[9, 13, 10, 10, 14, 13, 7, 8, 9, 12, 12, 13, 13, 13, 10, 9, 9, 14, 12, 16, 10, 8, 10, 16, 18], status_col=21)

# Sheet3: 审批有效性五要素核验
ws3 = wb.create_sheet("审批有效性五要素核验")
add_title(ws3, 1, f"加班与特殊排班审批有效性五要素核验明细（共{apr_total}单：有效{apr_valid}单 / 无效{apr_invalid}单，有效率{pct(apr_valid, apr_total)}）")
add_note(ws3, 2, "五要素E1~E5全通过方判为「有效」；任一不通过判为「无效」，不得作为L1/L4/L5/L10豁免依据。")
h3 = ["审批单ID", "员工ID", "姓名", "所属门店", "审批类型", "适用门店", "生效日期", "核准h", "结算方式", "审批状态",
      "审批人", "审批人岗位", "E1状态", "E2人店", "E3日期/结算", "E4时长", "E5权限", "有效性判定", "失效原因与联动影响"]
d3 = [[a["aid"], a["eid"], a["name"], a["home_store"], a["apr_type"], a["target_store"], a["eff_dates"], a["hours"],
       a["pay_mode"], a["status"], a["approver"], a["approver_role"], a["e1"], a["e2"], a["e3"], a["e4"], a["e5"],
       a["result"], a["fail_reason"]] for a in AUDITED_APPROVALS]
put_table(ws3, 4, h3, d3, fmts={8: "0.0"},
          widths=[14, 9, 13, 10, 13, 10, 20, 8, 22, 10, 13, 13, 9, 9, 11, 9, 9, 10, 42], status_col=18)

# Sheet4: 违规事件明细清单
ws4 = wb.create_sheet("违规事件明细清单")
add_title(ws4, 1, f"排班劳动规则违规事件明细清单（共{total_violations}起：红线违规{redline_violations}起 / 中度违规{medium_violations}起）")
add_note(ws4, 2, "日级规则按(规则,员工,日期)去重，周级规则按(规则,员工,当周)计数；共涉及" + f"{viol_employees}名违规员工、{viol_cells}个违规排班格。")
h4 = ["违规ID", "规则编号", "规则名称", "核查维度", "违规等级", "所属门店", "员工ID", "姓名", "涉及日期/周期",
      "实际排班值", "规则阈值", "关联审批单及状态", "违规详情", "整改建议", "责任角色"]
d4 = [[v["vid"], v["rule_id"], v["rule_name"], v["gran"], v["severity"], v["store"], v["eid"], v["name"],
       v["scope"], v["actual"], v["threshold"], v["apr_ref"], v["desc"], v["action"], v["owner"]] for v in VIOLATIONS]
put_table(ws4, 4, h4, d4, widths=[9, 9, 20, 9, 10, 10, 9, 13, 18, 22, 22, 28, 38, 42, 22], status_col=5)

# Sheet5: L1~L10违规统计与门店对比
ws5 = wb.create_sheet("L1~L10违规统计与门店对比")
add_title(ws5, 1, "L1~L10 违规统计分布与门店区域合规对比")
ws5.cell(row=3, column=1, value="表一：L1~L10 规则触发统计（分母=全部违规事件数）").font = SECT_FONT
h5a = ["规则编号", "规则名称", "核查维度", "违规等级", "违规事件数", "涉及去重员工数", "占总违规比", "涉及门店", "涉及员工ID", "标准整改建议"]
d5a = [[r["rule_id"], r["rule_name"], r["gran"], r["severity"], r["event_count"], r["emp_count"],
        r["share_of_violations"], r["stores_hit"], r["eids_hit"], r["action"]] for r in RULE_STATS]
d5a.append(["合计", "L1~L10全规则", "日级+周级", f"红线{redline_violations}/中度{medium_violations}", total_violations, viol_employees, "100%", "5店", f"{viol_employees}人", "按严重等级与闭环时限整改"])
rr5 = put_table(ws5, 4, h5a, d5a, widths=[10, 22, 10, 14, 11, 14, 18, 22, 26, 48], status_col=4)

ws5.cell(row=rr5 + 1, column=1, value="表二：5家门店与国内/北美区域合规对比（USD/CNY = 7.10）").font = SECT_FONT
h5b = ["门店编码", "门店名称", "区域", "原币种", "员工数", "排班格数", "出勤格数", "借调格数", "合规格数", "违规格数",
       "格合规率", "合规人数", "违规人数", "员工合规率", "违规事件数", "总净工时h", "人均周工时h", "参考人工成本(原币)", "折算CNY"]
d5b = [[s["store"], s["name"], s["region"], s["currency"], s["emp_n"], s["cell_n"], s["worked_cells"], s["cross_cells"],
        s["comp_cells"], s["viol_cells"], s["cell_comp_rate"], s["comp_emps"], s["viol_emps"], s["emp_comp_rate"],
        s["viol_events"], s["total_net_h"], s["avg_net_h"], s["pay_local"], s["pay_cny"]] for s in STORE_STATS]
d5b.append(["小计-国内", "国内2直营店汇总", "国内直营", "CNY",
            sum(s["emp_n"] for s in STORE_STATS if s["region"] == "国内直营"),
            sum(s["cell_n"] for s in STORE_STATS if s["region"] == "国内直营"),
            sum(s["worked_cells"] for s in STORE_STATS if s["region"] == "国内直营"),
            sum(s["cross_cells"] for s in STORE_STATS if s["region"] == "国内直营"),
            sum(s["comp_cells"] for s in STORE_STATS if s["region"] == "国内直营"),
            sum(s["viol_cells"] for s in STORE_STATS if s["region"] == "国内直营"),
            pct(sum(s["comp_cells"] for s in STORE_STATS if s["region"] == "国内直营"), sum(s["cell_n"] for s in STORE_STATS if s["region"] == "国内直营")),
            sum(s["comp_emps"] for s in STORE_STATS if s["region"] == "国内直营"),
            sum(s["viol_emps"] for s in STORE_STATS if s["region"] == "国内直营"),
            pct(sum(s["comp_emps"] for s in STORE_STATS if s["region"] == "国内直营"), sum(s["emp_n"] for s in STORE_STATS if s["region"] == "国内直营")),
            sum(s["viol_events"] for s in STORE_STATS if s["region"] == "国内直营"),
            round(sum(s["total_net_h"] for s in STORE_STATS if s["region"] == "国内直营"), 2),
            round(sum(s["total_net_h"] for s in STORE_STATS if s["region"] == "国内直营") / 22, 2),
            dom_pay_cny, dom_pay_cny])
d5b.append(["小计-北美", "北美3合作店汇总", "北美合作", "USD",
            sum(s["emp_n"] for s in STORE_STATS if s["region"] == "北美合作"),
            sum(s["cell_n"] for s in STORE_STATS if s["region"] == "北美合作"),
            sum(s["worked_cells"] for s in STORE_STATS if s["region"] == "北美合作"),
            sum(s["cross_cells"] for s in STORE_STATS if s["region"] == "北美合作"),
            sum(s["comp_cells"] for s in STORE_STATS if s["region"] == "北美合作"),
            sum(s["viol_cells"] for s in STORE_STATS if s["region"] == "北美合作"),
            pct(sum(s["comp_cells"] for s in STORE_STATS if s["region"] == "北美合作"), sum(s["cell_n"] for s in STORE_STATS if s["region"] == "北美合作")),
            sum(s["comp_emps"] for s in STORE_STATS if s["region"] == "北美合作"),
            sum(s["viol_emps"] for s in STORE_STATS if s["region"] == "北美合作"),
            pct(sum(s["comp_emps"] for s in STORE_STATS if s["region"] == "北美合作"), sum(s["emp_n"] for s in STORE_STATS if s["region"] == "北美合作")),
            sum(s["viol_events"] for s in STORE_STATS if s["region"] == "北美合作"),
            round(sum(s["total_net_h"] for s in STORE_STATS if s["region"] == "北美合作"), 2),
            round(sum(s["total_net_h"] for s in STORE_STATS if s["region"] == "北美合作") / 28, 2),
            na_pay_usd, na_pay_cny])
d5b.append(["全集团合计", "棉朵BloomBaby 5店总计", "全部区域", "CNY(折)", total_employees, total_cells, worked_cells, cross_cells,
            compliant_cells, viol_cells, pct(compliant_cells, total_cells), compliant_employees, viol_employees,
            pct(compliant_employees, total_employees), total_violations, total_net_h_all,
            round(total_net_h_all / total_employees, 2), "—", total_pay_cny])
put_table(ws5, rr5 + 2, h5b, d5b, fmts={16: "0.0", 17: "0.00", 18: "#,##0.00", 19: "#,##0.00"},
          widths=[11, 18, 10, 8, 8, 9, 9, 9, 9, 9, 16, 9, 9, 16, 10, 11, 11, 16, 16])

# Sheet6: 核心指标与整改行动总览
ws6 = wb.create_sheet("核心指标与整改行动总览")
add_title(ws6, 1, "核心合规指标与优先整改行动总览（与stats.json完全一致）")
kpis = [
    ["排班周期与核查基准", "2025-12-29 ~ 2026-01-04（基准 2025-12-28 18:00）", "元旦跨年大促周，含2026-01-01法定节假日"],
    ["覆盖门店与员工编制", f"5家门店 · {total_employees}人（全职38 / 兼职9 / 未成年3）", "国内SH-S01/CD-S01 + 北美LA/NY/SEA-P01"],
    ["排班格总览", f"{total_cells}格（出勤{worked_cells} / 休假休息{off_leave_cells} / 跨店借调{cross_cells} / 01-01出勤{holiday_work_cells}）", "50人×7天=350格"],
    ["排班格合规率", pct(compliant_cells, total_cells), f"合规{compliant_cells}格 / 违规{viol_cells}格（日级触发）"],
    ["员工合规率", pct(compliant_employees, total_employees), f"合规{compliant_employees}人 / 违规{viol_employees}人（含日级或周级违规）"],
    ["违规事件总计", f"{total_violations}起（红线{redline_violations} / 中度{medium_violations}）", "日级按(规则,员工,日期)去重；周级按(规则,员工,周)计数"],
    ["审批有效性核验", f"共{apr_total}单：有效{apr_valid}单 / 无效{apr_invalid}单（有效率{pct(apr_valid, apr_total)}）", "无效单含E1状态/E3调休或错日/E4时长不足/E5自批与越权"],
    ["本周总净工时", f"{total_net_h_all:.1f}h（人均{total_net_h_all/total_employees:.2f}h）", "已合并跨店借调与双班工时"],
    ["参考人工成本（CNY折算）", f"全集团 ¥{total_pay_cny:,.2f}（国内¥{dom_pay_cny:,.2f} + 北美${na_pay_usd:,.2f}=¥{na_pay_cny:,.2f}）", "汇率USD/CNY=7.10；国内01-01按300%，北美150%"],
]
rr6 = put_table(ws6, 3, ["核心指标", "数值/分布", "口径与说明"], kpis, widths=[24, 52, 52])
ws6.cell(row=rr6 + 1, column=1, value="重点风险事项与锁版前整改行动清单（须于2025-12-28 22:00前闭环）").font = SECT_FONT
act_rows = [
    ["P0-1", "未成年工(L6)红线清零", "E012(12-31 NYE8至23:30)、E022(01-01假日+01-02 OT9)、E041(12-30至22:30+01-03跨店)", "立即撤换未成年工全部夜班/假日/加班/借调排班，由成年全职员工替班", "店长 / 区域HRBP"],
    ["P0-2", "同日双班与绝对工时红线(L1/L2/L4/L5)", "E017同日跨店撞班12h、E028/E036分裂双班、E007单日11h、E009周50h、E019跨周7连班", "取消多余段次、削减超红线工时(≤10h/日且≤48h/周)，为E019至少插排1天休息", "门店排班专员 / 店长"],
    ["P0-3", "跨夜与跨周休息间隔不足(L3)", "E008(12-28→29仅10.5h)、E018/E029(跨年夜→元旦仅9.5h)、E045(10.5h)", "将次日09:00早班调至11:00后或调整前夜班次，保障间隔≥11.0h", "门店排班专员"],
    ["P0-4", "法定假日300%与借调越权审批修复(L10/五要素)", "E005(误选调休抵扣)、E035(待审批)、E048(无审批)、E016(店长越权批跨店)、E017/E041", "作废无效审批并按300%法定薪资重签、由区域经理/HRBP重批跨店借调或取消出勤", "区域运营经理 / 区域HRBP"],
    ["P0-5", "休假冲突与兼职/用餐规范整改(L7/L8/L9)", "E021年假/E047病假冲突、E039超窗/E046未申报、E011/E031/E049兼职超限、E020/E030/E038用餐", "撤回休假冲突班次、压降兼职至≤6h/日且≤24h/周、系统补录用餐扣减", "门店排班专员 / 系统管理员"],
]
put_table(ws6, rr6 + 2, ["优先级", "整改主题", "涉及对象", "整改操作指令", "责任角色"], act_rows, widths=[10, 26, 44, 48, 24])

wb.save(os.path.join(DEL, "元旦周门店排班合规核查表.xlsx"))

# ============ 9. 输出 stats.json ============
stats = {
    "tid": TID,
    "scenario": {
        "brand": "棉朵BloomBaby",
        "period": "2025-12-29~2026-01-04",
        "holiday_date": HOLIDAY_DATE,
        "audit_base_time": AUDIT_BASE_TIME,
        "fx_usd_cny": float(FX_USD_CNY),
        "stores": list(STORES.keys()),
    },
    "counts": {
        "total_employees": total_employees,
        "emp_types": {
            "全职": sum(1 for e in EMP.values() if e["etype"] == "全职"),
            "兼职": sum(1 for e in EMP.values() if e["etype"] == "兼职"),
            "未成年实习生": sum(1 for e in EMP.values() if e["minor"]),
        },
        "total_cells": total_cells,
        "worked_cells": worked_cells,
        "off_leave_cells": off_leave_cells,
        "cross_store_cells": cross_cells,
        "holiday_work_cells": holiday_work_cells,
        "compliant_cells": compliant_cells,
        "viol_cells": viol_cells,
        "cell_comp_rate": pct(compliant_cells, total_cells),
        "compliant_employees": compliant_employees,
        "viol_employees": viol_employees,
        "emp_comp_rate": pct(compliant_employees, total_employees),
        "total_violations": total_violations,
        "redline_violations": redline_violations,
        "medium_violations": medium_violations,
    },
    "approvals": {
        "total": apr_total,
        "valid": apr_valid,
        "invalid": apr_invalid,
        "valid_rate": pct(apr_valid, apr_total),
        "invalid_details": [
            {"aid": a["aid"], "eid": a["eid"], "name": a["name"], "type": a["apr_type"], "fail": a["fail_reason"]}
            for a in AUDITED_APPROVALS if not a["valid"]
        ],
    },
    "rules": {
        r["rule_id"]: {
            "name": r["rule_name"], "gran": r["gran"], "severity": r["severity"],
            "events": r["event_count"], "emps": r["emp_count"],
            "share": r["share_of_violations"], "eids": r["eids_hit"], "stores": r["stores_hit"]
        }
        for r in RULE_STATS
    },
    "stores": {s["store"]: s for s in STORE_STATS},
    "hours_and_cost": {
        "total_net_h": total_net_h_all,
        "avg_net_h_per_emp": round(total_net_h_all / total_employees, 2),
        "dom_pay_cny": dom_pay_cny,
        "na_pay_usd": na_pay_usd,
        "na_pay_cny": na_pay_cny,
        "total_pay_cny": total_pay_cny,
    },
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

# 自洽断言校验
assert total_employees == 50
assert total_cells == 350
assert sum(r["event_count"] for r in RULE_STATS) == total_violations
assert sum(s["cell_n"] for s in STORE_STATS) == total_cells
assert sum(s["emp_n"] for s in STORE_STATS) == total_employees
assert sum(s["viol_events"] for s in STORE_STATS) == total_violations
assert apr_valid + apr_invalid == apr_total
assert q2(dom_pay_cny + na_pay_cny) == total_pay_cny

print("=== GEN_DATA COMPLETE ===")
print(json.dumps({
    "cells": f"{compliant_cells}/{total_cells} ({stats['counts']['cell_comp_rate']}), viol_cells={viol_cells}",
    "emps": f"{compliant_employees}/{total_employees} ({stats['counts']['emp_comp_rate']}), viol_emps={viol_employees}",
    "violations": f"total={total_violations} (red={redline_violations}, med={medium_violations})",
    "approvals": f"valid={apr_valid}/{apr_total} ({stats['approvals']['valid_rate']}), invalid={apr_invalid}",
    "rule_counts": {k: v["events"] for k, v in stats["rules"].items()},
    "cost_cny": total_pay_cny,
}, ensure_ascii=False, indent=1))
