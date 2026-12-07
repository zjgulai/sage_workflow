#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037538660323115 设施与作业安全治理工作流 > 制定安全整改计划（P1，meta_hit=true）
场景：棉朵BloomBaby华南冷链仓投用前安全整改。冷链仓定于 2026-05-11 投用，
投用前安全专项检查登记 36 项缺陷、归并为 26 项整改措施，分温控/消防/货架/用电
四个专业班组。任务：制定《冷链仓投用前安全整改合并排期计划》——多专业并行合并排期、
关键路径识别、人力/物料/区域/停机窗口资源冲突消解、投用前验收节点倒排、费用测算。

主线：4专业26项措施 × 依赖(FS) × 班组人天 × 共享资源(高空车/叉车/焊机) × 区域在制上限
× 冷库停机窗口 → 并行SGS合并排期 → 驱动图总时差 → 关键路径 → 里程碑倒排 → 费用测算。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。所有关键数字均由明细重算。
"""
import json
import os
import sys
from datetime import date, timedelta

import openpyxl

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import style_header, autowidth, wrap_all  # noqa: E402

TID = "7709037538660323115"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

# ================= 一、施工日历 =================
ASOF = date(2026, 3, 6)          # 计划基准日
SCHED_START = date(2026, 3, 9)   # 施工窗口起（周一）
SCHED_END = date(2026, 5, 8)     # 施工窗口止（周五）
COMMISSION = date(2026, 5, 11)   # 投用验收日（周一）
HOLIDAYS = {date(2026, 4, 6), date(2026, 5, 1), date(2026, 5, 4), date(2026, 5, 5)}  # 清明补假+劳动节
WEEKDAY_CN = "一二三四五六日"

def is_workday(d):
    return d.weekday() < 5 and d not in HOLIDAYS

WDS = []
d = SCHED_START
while d <= SCHED_END:
    if is_workday(d):
        WDS.append(d)
    d += timedelta(days=1)
assert len(WDS) == 41, len(WDS)
WIDX = {dt: i for i, dt in enumerate(WDS)}
NWD = len(WDS)

def wd_idx(dt):
    return WIDX[dt]

def wd_date(i):
    return WDS[i]

def add_wd(i, n):
    """从工作日序号 i 起向后数 n 个工作日（含 i 当天为第1个）→ 返回序号；越界返回 None"""
    j = i + n - 1
    return j if 0 <= j < NWD else None

def latest_wd_on_or_before(dt):
    cands = [i for i, x in enumerate(WDS) if x <= dt]
    return max(cands) if cands else None

def wd_str(i):
    dt = wd_date(i)
    return f"{dt.isoformat()}（周{WEEKDAY_CN[dt.weekday()]}）"

# ================= 二、区域 / 班组 / 共享资源 / 停机窗口 =================
# 区域在制上限：同一工作日同一区域在制专业数上限（冷库=1，常温/分拣=2，办公=3）
ZONES = {
    "Z1": {"name": "冷藏库A区（0~4℃）", "cap": 1, "temp": "0~4℃", "area": 2400},
    "Z2": {"name": "冷藏库B区（0~4℃）", "cap": 1, "temp": "0~4℃", "area": 1800},
    "Z3": {"name": "冷冻库（-18℃）", "cap": 1, "temp": "≤-18℃", "area": 1200},
    "Z4": {"name": "常温暂存区", "cap": 2, "temp": "常温", "area": 3200},
    "Z5": {"name": "分拣包装区", "cap": 2, "temp": "常温", "area": 2600},
    "Z6": {"name": "办公生活区/出入口", "cap": 3, "temp": "常温", "area": 1500},
}
# 专业班组编制（人/日）；同一专业在制措施班组人数合计不得超过编制
TEAMS = {"WD": 8, "XF": 6, "JG": 10, "YD": 6}
SPEC_NAME = {"WD": "温控", "XF": "消防", "JG": "货架", "YD": "用电"}
# 人工单价（元/人天），附件04费率表
RATES = {"WD": 650, "XF": 580, "JG": 480, "YD": 520}
# 共享资源日占用上限
RES_CAP = {"高空作业车": 1, "叉车": 2, "焊机切割套": 1}
# 冷库停机窗口（工作日序号区间，闭区间）；needs_shutdown 措施必须整体落在单一窗口内
WINDOWS_RAW = [("W1", "2026-03-23", "2026-03-27"), ("W2", "2026-04-13", "2026-04-17"), ("W3", "2026-04-27", "2026-04-30")]
WINDOWS = []
for wname, s, e in WINDOWS_RAW:
    si, ei = wd_idx(date.fromisoformat(s)), wd_idx(date.fromisoformat(e))
    WINDOWS.append({"id": wname, "s": si, "e": ei, "label": f"{s}~{e}"})
# 计划停机窗口（W1/W2）窗口日冷库区域仅供停机类作业；W3为机动备用窗口，本次未排停机作业故开放
COLD_ZONES = {"Z1", "Z2", "Z3"}
ZONE_SHORT = {"Z1": "冷藏A", "Z2": "冷藏B", "Z3": "冷冻库", "Z4": "常温暂存", "Z5": "分拣包装", "Z6": "办公生活"}
RESERVE_IDX = set()
for w in WINDOWS[:2]:
    RESERVE_IDX.update(range(w["s"], w["e"] + 1))

def in_single_window(si, dur):
    """工作日序号 si 起连续 dur 天是否完整落在某一个停机窗口内"""
    ei = si + dur - 1
    return any(w["s"] <= si and ei <= w["e"] for w in WINDOWS)

# ================= 三、缺陷登记（附件01，36条） =================
# (编号, 专业, 区域, 检查项, 情形码, 严重度, 客观描述摘要)
DEFECTS = [
    # ---- 温控 9 ----
    ("DEF-T01", "WD", "Z1", "库温连续监测", "TEMP-01", "重大", "冷藏库A区库温24h波动达±2.3℃，超出0~4℃工艺带宽，奶粉/辅食存储区存在品质风险"),
    ("DEF-T02", "WD", "Z1", "保温层完整性", "TEMP-02", "重大", "冷藏库A区顶棚保温层破损3处、冷桥2处，库表面结露，热负荷上升约18%"),
    ("DEF-T03", "WD", "Z1", "制冷系统运行", "TEMP-03", "较大", "冷藏库A区蒸发器结霜严重，化霜周期异常，供液温度偏高1.8℃"),
    ("DEF-T04", "WD", "Z2", "保温层完整性", "TEMP-04", "较大", "冷藏库B区库门密封条老化、保温板接缝开裂2处，夜间库温回升至5.6℃"),
    ("DEF-T05", "WD", "Z3", "除霜系统", "TEMP-05", "重大", "冷冻库电热除霜失效，蒸发器挂霜厚度超12mm，库温一度升至-12℃"),
    ("DEF-T06", "WD", "Z3", "风幕机", "TEMP-06", "较大", "冷冻库风幕机2台轴承异响停转，库门开启时冷气外泄明显"),
    ("DEF-T07", "WD", "Z1/Z2/Z3", "温度监测布点", "TEMP-07", "较大", "三座冷库温度测点间距超8m，货架高位与库角存在监测盲区"),
    ("DEF-T08", "WD", "Z3", "温度记录备份", "TEMP-08", "一般", "冷冻库温度记录仪无异地备份，断电后历史数据丢失风险"),
    ("DEF-T09", "WD", "Z1/Z2/Z3", "温度分布验证", "TEMP-09", "一般", "投用前未做空载热分布测试，库内温差场未知"),
    # ---- 消防 11 ----
    ("DEF-F01", "XF", "Z5", "自动喷水灭火系统", "FIRE-01", "重大", "分拣包装区喷淋末端试水压力0.12MPa不足0.20MPa，3处管网锈蚀渗漏"),
    ("DEF-F02", "XF", "Z4", "自动喷水灭火系统", "FIRE-02", "较大", "常温暂存区喷淋支管腐蚀，喷头被货物遮挡12只，覆盖存在盲区"),
    ("DEF-F03", "XF", "Z1/Z2/Z3", "气体灭火防护区", "FIRE-03", "重大", "冷库气体灭火防护区密封失效，泄压口锈蚀，药剂保持时间无法满足30min要求"),
    ("DEF-F04", "XF", "Z1/Z2/Z3", "火灾探测", "FIRE-04", "较大", "冷库烟感/温感探测器缺失约40%，高位货架区无探测覆盖"),
    ("DEF-F05", "XF", "Z5", "火灾探测", "FIRE-05", "较大", "分拣区烟感探测器6只损坏未报修，联动试验不通过"),
    ("DEF-F06", "XF", "Z4/Z5", "消防通道", "FIRE-06", "重大", "常温区与分拣区消防通道被周转箱占用，净宽0.6m低于1.2m要求"),
    ("DEF-F07", "XF", "Z5", "防火分区", "FIRE-07", "较大", "分拣区防火卷帘1樘变形卡滞，无法形成有效防火分区"),
    ("DEF-F08", "XF", "Z5/Z6", "防火封堵", "FIRE-08", "一般", "电缆井与管道井防火封堵不严，封堵材料缺失12处"),
    ("DEF-F09", "XF", "Z4/Z5/Z6", "应急照明", "FIRE-09", "一般", "应急照明照度0.8lx低于1.0lx要求，蓄电池组到达设计容量70%"),
    ("DEF-F10", "XF", "Z6", "疏散指示", "FIRE-10", "一般", "出入口疏散指示标志缺失4处，安全出口标志不亮"),
    ("DEF-F11", "XF", "Z6", "消防验收资料", "FIRE-11", "一般", "消防设计审验资料不全，联动测试报告缺冷库气体灭火分区"),
    # ---- 货架 8 ----
    ("DEF-J01", "JG", "Z4", "货架本体", "RACK-01", "重大", "常温暂存区高位货架横梁变形2根、立柱锈蚀，额定载荷需重新核定"),
    ("DEF-J02", "JG", "Z4", "货架本体", "RACK-02", "较大", "常温区货架立柱局部锈蚀，防撞护栏缺失段约40m"),
    ("DEF-J03", "JG", "Z1/Z2", "冷库货架", "RACK-03", "较大", "冷藏库货架承重标识缺失，层载参数未确认"),
    ("DEF-J04", "JG", "Z3", "冷库货架", "RACK-04", "重大", "冷冻库高位货架防倾倒拉杆缺失，地脚螺栓松动8处"),
    ("DEF-J05", "JG", "Z5", "货架防护", "RACK-05", "较大", "分拣区货架端头防撞护栏缺失，叉车通道无隔离防护"),
    ("DEF-J06", "JG", "Z4", "货架基础", "RACK-06", "一般", "常温区地坪裂缝3处影响货架基础水平度，调平垫片缺失"),
    ("DEF-J07", "JG", "Z4", "货架验收", "RACK-07", "一般", "常温区货架未做分批加载试验，额定载荷无验证记录"),
    ("DEF-J08", "JG", "Z6", "货架标识", "RACK-08", "一般", "货架定位/承重标识不全，库位编码未更新"),
    # ---- 用电 8 ----
    ("DEF-Y01", "YD", "Z1/Z2/Z3", "电缆桥架", "ELEC-01", "较大", "冷库动力电缆桥架锈蚀，局部电缆绝缘层磨损，需更换敷设"),
    ("DEF-Y02", "YD", "Z3", "供电隔离接地", "ELEC-02", "重大", "冷冻库检修隔离开关分断能力不足，接地电阻4.8Ω超标"),
    ("DEF-Y03", "YD", "Z5", "插座用电", "ELEC-03", "较大", "分拣区插座烧焦2处，局部回路无漏电保护"),
    ("DEF-Y04", "YD", "Z5", "动力箱", "ELEC-04", "较大", "分拣区动力箱防护等级不足，箱体进水锈蚀"),
    ("DEF-Y05", "YD", "Z4", "照明", "ELEC-05", "一般", "常温区照明闪烁，个别灯具不亮，照度不均"),
    ("DEF-Y06", "YD", "Z6", "应急电源", "ELEC-06", "较大", "应急电源未接入消防联动回路，切换时间超15s"),
    ("DEF-Y07", "YD", "Z6", "变配电柜", "ELEC-07", "较大", "变配电柜保护定值与竣工图纸不符，未做整定校验"),
    ("DEF-Y08", "YD", "全库", "电气检测", "ELEC-08", "一般", "投用前未做电气安全检测与耐压/接地复测"),
]
SEV_RANK = {"重大": 3, "较大": 2, "一般": 1}
SPEC_OF_DEF = {d[1] for d in DEFECTS}

# ================= 四、整改措施（附件02，26项） =================
# mid, 专业, 名称, zones, 工期wd, 班组人, 前置, 资源{名:量}, 停机bool, 材料费, 外协费, 缺陷ids
M = [
    # ---- 用电 YD（先行：冷库电气隔离是温控停机施工前置） ----
    ("YD-01", "YD", "变配电柜清查整定与防护定值校验", ["Z6"], 3, 3, [], {}, False, 6000, 4000, ["DEF-Y07"]),
    ("YD-02", "YD", "冷库动力电缆桥架更换与敷设", ["Z1", "Z2", "Z3"], 5, 4, [], {"焊机切割套": 1}, True, 38000, 12000, ["DEF-Y01"]),
    ("YD-03", "YD", "冷库供电隔离与接地电阻检测", ["Z3"], 2, 2, ["YD-02"], {}, False, 1500, 6000, ["DEF-Y02"]),
    ("YD-04", "YD", "分拣区动力箱/插座/漏保整改", ["Z5"], 4, 3, [], {"焊机切割套": 1}, False, 9000, 3000, ["DEF-Y03", "DEF-Y04"]),
    ("YD-05", "YD", "常温区照明与应急电源回路改造", ["Z4", "Z6"], 3, 3, ["YD-01"], {}, False, 7000, 2500, ["DEF-Y05", "DEF-Y06"]),
    ("YD-06", "YD", "电气安全检测与耐压/接地复测", ["Z6"], 2, 2, ["YD-01", "YD-02", "YD-03", "YD-04", "YD-05"], {}, False, 800, 9000, ["DEF-Y08"]),
    # ---- 温控 WD ----
    ("WD-01", "WD", "冷藏库A区保温层破损修补与冷桥治理", ["Z1"], 3, 4, ["YD-03"], {"叉车": 1}, True, 26000, 15000, ["DEF-T02"]),
    ("WD-02", "WD", "冷藏库B区保温层修补与库门密封更换", ["Z2"], 3, 4, ["YD-03"], {"叉车": 1}, True, 22000, 12000, ["DEF-T04"]),
    ("WD-03", "WD", "冷冻库除霜系统与风幕机更换", ["Z3"], 2, 3, ["YD-03"], {}, True, 18000, 10000, ["DEF-T05", "DEF-T06"]),
    ("WD-04", "WD", "制冷机组检修与冷媒管路保压", ["Z1"], 3, 4, ["YD-02", "YD-03"], {"焊机切割套": 1}, False, 32000, 20000, ["DEF-T03"]),
    ("WD-05", "WD", "温湿度监测系统安装与联调", ["Z1", "Z2", "Z3"], 3, 3, ["WD-01", "WD-02", "WD-03"], {"高空作业车": 1}, False, 15000, 8000, ["DEF-T07", "DEF-T08"]),
    ("WD-06", "WD", "冷链库区温度分布验证（空载热分布）", ["Z1", "Z2", "Z3"], 2, 2, ["WD-04", "WD-05"], {}, False, 2000, 12000, ["DEF-T09"]),
    ("WD-07", "WD", "72小时温度连续验证与记录归档（不占施工区）", [], 3, 1, ["WD-06"], {}, False, 500, 15000, ["DEF-T01"]),
    # ---- 消防 XF ----
    ("XF-01", "XF", "消防通道与疏散通道净宽整改", ["Z4", "Z5"], 3, 4, [], {"叉车": 1}, False, 5000, 4000, ["DEF-F06"]),
    ("XF-02", "XF", "自动喷水灭火系统管网改造（沟槽卡箍连接）", ["Z4", "Z5"], 6, 4, ["YD-04"], {"高空作业车": 1}, False, 45000, 18000, ["DEF-F01", "DEF-F02"]),
    ("XF-03", "XF", "冷库气体灭火防护区隔离与控制柜改造", ["Z1", "Z2", "Z3"], 4, 3, ["YD-02", "YD-03"], {"焊机切割套": 1}, False, 30000, 14000, ["DEF-F03"]),
    ("XF-04", "XF", "烟感/温感探测器增补与消防联动调试", ["Z4", "Z5", "Z6"], 3, 3, ["XF-02"], {"高空作业车": 1}, False, 12000, 6000, ["DEF-F04", "DEF-F05"]),
    ("XF-05", "XF", "防火分区封堵与防火卷帘维修", ["Z5", "Z6"], 4, 4, [], {"高空作业车": 1}, False, 15000, 5000, ["DEF-F07", "DEF-F08"]),
    ("XF-06", "XF", "应急照明与疏散指示系统整改", ["Z4", "Z5", "Z6"], 3, 3, ["YD-05"], {}, False, 8000, 3000, ["DEF-F09", "DEF-F10"]),
    ("XF-07", "XF", "消防验收资料整理与联动测试", ["Z6"], 2, 2, ["XF-01", "XF-02", "XF-03", "XF-04", "XF-05", "XF-06"], {}, False, 1000, 5000, ["DEF-F11"]),
    # ---- 货架 JG ----
    ("JG-01", "JG", "高位货架立柱横梁更换加固", ["Z4"], 6, 6, ["XF-01"], {"高空作业车": 1, "叉车": 2}, False, 40000, 25000, ["DEF-J01", "DEF-J02"]),
    ("JG-02", "JG", "货架防撞护栏与立柱保护安装", ["Z4", "Z5"], 4, 4, [], {"高空作业车": 1}, False, 12000, 6000, ["DEF-J05"]),
    ("JG-03", "JG", "冷藏/冷冻库货架承重与防倾倒加固", ["Z1", "Z2", "Z3"], 2, 5, ["WD-01", "WD-02", "WD-03"], {"叉车": 1, "高空作业车": 1}, False, 20000, 10000, ["DEF-J03", "DEF-J04"]),
    ("JG-04", "JG", "地坪与货架基础检查整改", ["Z4", "Z5"], 3, 4, [], {"叉车": 1}, False, 8000, 5000, ["DEF-J06"]),
    ("JG-05", "JG", "货架区分批加载试验", ["Z4"], 3, 3, ["JG-01", "JG-02", "JG-03"], {"叉车": 2}, False, 2000, 8000, ["DEF-J07"]),
    ("JG-06", "JG", "货架验收资料与定位标识完善", ["Z6"], 2, 2, ["JG-04", "JG-05"], {}, False, 1500, 3000, ["DEF-J08"]),
]
MID = [m[0] for m in M]
assert len(MID) == 26 and len(set(MID)) == 26
# 转为 list 以便追加派生字段；校验：每条缺陷都被至少一项措施覆盖；每项措施缺陷都存在
M = [list(m) for m in M]
cov = {}
for m in M:
    for d in m[11]:
        cov[d] = cov.get(d, 0) + 1
def_ids = {d[0] for d in DEFECTS}
assert set(cov) == def_ids, (set(cov) ^ def_ids)
for m in M:
    for d in m[11]:
        assert d in def_ids
    m_sev = max(SEV_RANK[next(x[5] for x in DEFECTS if x[0] == d)] for d in m[11])
    m.append(m_sev)  # 追加严重度rank 3/2/1 → index12
# 费用：人工费=工期×班组人数×专业单价 + 材料费 + 外协费
for m in M:
    labor = m[4] * m[5] * RATES[m[1]]
    m.append(labor)              # index13 = 人工费
    m.append(labor + m[9] + m[10])  # index14 = 措施费用合计
MEASURES = {m[0]: m for m in M}
BUDGET_CAP = 800000  # 整改预算上限（元），待费用测算后校准

# ================= 五、里程碑与倒排期限（附件04） =================
# 里程碑（自然日）
MILESTONES = [
    {"id": "K1", "name": "消防专项验收（属地消防）", "date": date(2026, 4, 29), "req": "消防类措施全部完成并复查整改"},
    {"id": "K2", "name": "温控专项验收（冷链温控+72h记录）", "date": date(2026, 5, 7), "req": "温控措施完成+连续72h（3个工作日）温度记录达标"},
    {"id": "K3", "name": "综合安全验收（三自查一整改）", "date": date(2026, 5, 8), "req": "全部整改措施关闭+复查合格"},
    {"id": "K4", "name": "投用验收与移交运营", "date": COMMISSION, "req": "验收资料归档+投用条件确认"},
]
# 各专业最迟完成日（倒排终点，工作日）
LF_TERM = {
    "XF": latest_wd_on_or_before(date(2026, 4, 24)),   # 消防验收04-29前推3个工作日复查整改(04-27~29)
}
LF_WD07 = latest_wd_on_or_before(date(2026, 5, 6))    # WD-07验证最迟完成05-06（验收05-07前出报告）
LF_WD_OTHER = latest_wd_on_or_before(date(2026, 4, 28))  # 其余温控措施04-28前完成，给WD-07留验证窗口
LF_GENERAL = latest_wd_on_or_before(date(2026, 5, 6))    # 货架/用电05-06前完成（综合验收05-08前1工作日复查）

def term_lf(mid):
    m = MEASURES[mid]
    if m[1] == "XF":
        return LF_TERM["XF"]
    if m[0] == "WD-07":
        return LF_WD07
    if m[1] == "WD":
        return LF_WD_OTHER
    return LF_GENERAL

# ================= 六、合并排期（并行SGS） =================
# 调度顺序优先级（R-05）：里程碑倒排LF升序 → 关联缺陷最高严重度降序 → 工期降序 → 编号升序
# 资源/区域/班组/停机窗口约束逐日校验；冲突时顺延并记录消解。

occ = {mid: None for mid in MID}          # mid -> dict(es,ef,...)
zone_use = {z: [0] * NWD for z in ZONES}  # zone -> per-wd count
team_use = {s: [0] * NWD for s in TEAMS}  # spec -> per-wd crew sum
res_use = {r: [0] * NWD for r in RES_CAP} # res -> per-wd qty sum
window_use = [[0] * NWD for _ in WINDOWS] # window -> per-wd shutdown measure count

def feasible(m, s):
    """措施 m（元组）从工作日序号 s 起排 dur 天是否可行；返回违规列表"""
    mid, spec, name, zones, dur, crew, deps, needs, shutdown = m[0], m[1], m[2], m[3], m[4], m[5], m[6], m[7], m[8]
    viol = []
    ei = s + dur - 1
    if s < 0 or ei >= NWD:
        return [("OUT", 0, "排期越出施工窗口")]
    if shutdown and not in_single_window(s, dur):
        viol.append(("WINDOW", s, "不在同一停机窗口内"))
    if not shutdown and any(z in COLD_ZONES for z in zones) and any(i in RESERVE_IDX for i in range(s, ei + 1)):
        viol.append(("WINRES", s, "计划停机窗口日冷库仅供停机作业"))
    # 依赖：前置完成日 < s（前置ef+1 ≤ s）
    for p in deps:
        if occ[p] is not None and occ[p]["ef"] + 1 > s:
            viol.append(("DEP", occ[p]["ef"] + 1, p))
    for i in range(s, ei + 1):
        for z in zones:
            if zone_use[z][i] >= ZONES[z]["cap"]:
                viol.append(("ZONE", i, z))
        if team_use[spec][i] + crew > TEAMS[spec]:
            viol.append(("TEAM", i, spec))
        for r, q in needs.items():
            if res_use[r][i] + q > RES_CAP[r]:
                viol.append(("RES", i, r))
    return viol

def place(m, s, driver_info):
    mid, spec, zones, dur, crew, needs, shutdown = m[0], m[1], m[3], m[4], m[5], m[7], m[8]
    ei = s + dur - 1
    occ[mid] = {"es": s, "ef": ei, "dur": dur, "driver": driver_info}
    for i in range(s, ei + 1):
        for z in zones:
            zone_use[z][i] += 1
        team_use[spec][i] += crew
        for r, q in needs.items():
            res_use[r][i] += q
    if shutdown:
        for w in WINDOWS:
            if w["s"] <= s and ei <= w["e"]:
                for i in range(s, ei + 1):
                    window_use[WINDOWS.index(w)][i] += 1
                occ[mid]["window"] = w["id"]
                break

def blockers_at(m, s):
    """候选起点 s 的违规占用者：返回 {(类型,资源/区域): [措施mid]}（去重）"""
    viol = feasible(m, s)
    out = {}
    ei = s + m[4] - 1
    for v in viol:
        ctype, day, extra = v[0], v[1], v[2]
        if ctype in ("ZONE", "TEAM", "RES"):
            # 找当天占用该约束的已排措施
            holders = []
            for mid2, o in occ.items():
                if o is None or not (o["es"] <= day <= o["ef"]):
                    continue
                m2 = MEASURES[mid2]
                if ctype == "ZONE" and extra in m2[3]:
                    holders.append(mid2)
                elif ctype == "TEAM" and m2[1] == extra:
                    holders.append(mid2)
                elif ctype == "RES" and m2[7].get(extra, 0) > 0:
                    holders.append(mid2)
            key = f"{ctype}:{extra}"
            out.setdefault(key, set()).update(holders)
        elif ctype == "WINDOW":
            out.setdefault("WINDOW:停机窗口", set()).add("WINDOW")
        elif ctype == "OUT":
            out.setdefault("OUT:窗口", set()).add("OUT")
        elif ctype == "DEP":
            out.setdefault("DEP:" + str(extra), set()).add(extra)
    return out

# LF（倒排期限，工作日序号）：终点规则 + 依赖反向传播（只沿依赖边，不含资源）
LF = {mid: term_lf(mid) for mid in MID}
# 反向拓扑：按依赖 DAG 从后往前传播 LF[pred] = min(LF[pred], LS[succ]-1)
# LS[x] = LF[x] - dur + 1（工作日序号）
changed = True
while changed:
    changed = False
    for mid in MID:
        m = MEASURES[mid]
        for p in m[6]:
            pm = MEASURES[p]
            # succ=mid 的 LS = LF[mid]-dur+1；pred 的 ef 必须 ≤ LS-1 → LF[p] ≤ LS-1
            bound = LF[mid] - m[4] + 1 - 1
            if bound < LF[p]:
                LF[p] = bound
                changed = True
lf_idx = dict(LF)

# 调度主循环（并行SGS）：时间轴正向推进；每个工作日内在"可开工"措施中按R-05优先级
# （倒排期限LF升序→关联缺陷最高严重度降序→工期降序→编号升序）依次尝试当日开工，
# 同日可多项开工（受区域/班组/共享资源/停机窗口约束），无法当日开工者顺延下一工作日。
def dep_lb(mid):
    m = MEASURES[mid]
    return 0 if not m[6] else max(occ[p]["ef"] for p in m[6]) + 1

def ideal_lb(mid):
    """仅依赖+停机窗口约束下的最早可行起点（忽略区域/班组/共享资源，用于冲突量化）"""
    m = MEASURES[mid]
    s = dep_lb(mid)
    while s + m[4] - 1 < NWD:
        if not m[8] or in_single_window(s, m[4]):
            return s
        s += 1
    return None

def prio_key(mid):
    m = MEASURES[mid]
    return (lf_idx[mid], -m[12], -m[4], mid)

remaining = set(MID)
conflicts = []   # 冲突消解记录
drivers = {}     # mid -> set(driver mid or pseudo)
t = 0
while remaining:
    if t >= NWD:
        print("SCHEDULE_STUCK", sorted(remaining))
        for z in ("Z1", "Z2", "Z3"):
            print(z, "".join("#" if zone_use[z][i] >= ZONES[z]["cap"] else ("+" if zone_use[z][i] else ".") for i in range(NWD)))
        for mid2 in sorted(occ, key=lambda x: occ[x]["es"] if occ[x] else 999):
            if occ[mid2]:
                print("  ", mid2, MEASURES[mid2][1], wd_date(occ[mid2]["es"]).isoformat(), "->", wd_date(occ[mid2]["ef"]).isoformat(), "zones", MEASURES[mid2][3], "sd" if MEASURES[mid2][8] else "")
        for r in RES_CAP:
            print(r, "".join("#" if res_use[r][i] >= RES_CAP[r] else ("+" if res_use[r][i] else ".") for i in range(NWD)))
        raise AssertionError(f"施工窗口耗尽仍有{len(remaining)}项未排：{sorted(remaining)}")
    # 可开工 = 前置全部排定且前置ef < t（前置完成日的下一工作日≤t）
    cands = [mid for mid in remaining
             if all(occ[p] is not None and occ[p]["ef"] < t for p in MEASURES[mid][6])]
    cands.sort(key=prio_key)
    for mid in cands:
        if mid not in remaining:
            continue
        m = MEASURES[mid]
        if t + m[4] - 1 >= NWD or feasible(m, t):
            continue
        # 当日可开工 → 记录驱动与冲突后落位
        lb = dep_lb(mid)
        es = t
        dep_drv = {p for p in m[6] if occ[p]["ef"] == es - 1}
        if es == lb:
            drv = set(dep_drv) or {"SOURCE"}
        else:
            blk = blockers_at(m, es - 1)
            drv, pseudo = set(), []
            for k, v in blk.items():
                if k.startswith(("WINDOW", "OUT")):
                    pseudo.append(k.split(":")[0])
                else:
                    drv.update(x for x in v if x != "WINDOW")
            if pseudo:
                drv.add("PSEUDO:" + "+".join(sorted(set(pseudo))))
            if not drv:
                drv = set(dep_drv) or {"SOURCE"}
            ideal = ideal_lb(mid)
            conflicts.append({
                "mid": mid, "spec": m[1], "name": m[2],
                "lb_dep": wd_str(lb), "ideal": wd_str(ideal) if ideal is not None else "-",
                "es": wd_str(es), "delay_wd": es - lb, "res_delay_wd": (es - ideal) if ideal is not None else None,
                "blockers": {k: sorted(v) for k, v in blk.items()},
                "lf": wd_str(lf_idx[mid]),
            })
        drivers[mid] = drv
        place(m, es, None)
        remaining.discard(mid)
    t += 1

# 校验：所有措施 EF ≤ LF（倒排期限）
viol_lf = []
for mid in MID:
    m = MEASURES[mid]
    if occ[mid]["ef"] > lf_idx[mid]:
        viol_lf.append((mid, wd_str(occ[mid]["ef"]), wd_str(lf_idx[mid])))
assert not viol_lf, f"倒排期限违反: {viol_lf}"

# ================= 七、驱动图与总时差（关键路径） =================
# 边：全部依赖边 pred→succ + 驱动边 driver→mid（跳过 SOURCE/PSEUDO/DEP: 前缀伪节点）
succ = {mid: set() for mid in MID}
for mid in MID:
    m = MEASURES[mid]
    for p in m[6]:
        succ[p].add(mid)
    for d in drivers[mid]:
        if d in succ:  # 真实措施id才建边；SOURCE/PSEUDO伪驱动不建边
            succ[d].add(mid)

# 反向拓扑（Kahn，按 ef 降序近似即可——驱动图天然无环）
indeg = {mid: 0 for mid in MID}
for a in succ:
    for b in succ[a]:
        indeg[b] += 1
from collections import deque
q = deque([mid for mid in MID if indeg[mid] == 0])
topo = []
while q:
    x = q.popleft()
    topo.append(x)
    for y in succ[x]:
        indeg[y] -= 1
        if indeg[y] == 0:
            q.append(y)
assert len(topo) == len(MID), "驱动图有环"

# LF_float：终点=min(里程碑LF, 项目界)；沿 succ 边 LF[x] ≤ LS[y]-1 = LF[y]-dur[y]
LFf = {mid: lf_idx[mid] for mid in MID}
float_wd = {}
for x in reversed(topo):
    m = MEASURES[x]
    bound = LFf[x]
    for y in succ[x]:
        my = MEASURES[y]
        bound = min(bound, LFf[y] - my[4])  # LS[y]=LF[y]-dur+1 → x.ef ≤ LS[y]-1 = LF[y]-dur[y]
    LFf[x] = bound
for mid in MID:
    float_wd[mid] = LFf[mid] - occ[mid]["ef"]

# 关键路径：总时差=0 且位于"驱动链"上的措施，按 es 排序
crit = sorted([mid for mid in MID if float_wd[mid] == 0], key=lambda x: occ[x]["es"])
# makespan
makespan_mid = max(MID, key=lambda x: (occ[x]["ef"], -lf_idx[x]))
makespan_ef = occ[makespan_mid]["ef"]

# ================= 八、费用测算 =================
cost_rows = []
for mid in MID:
    m = MEASURES[mid]
    cost_rows.append({"mid": mid, "spec": m[1], "name": m[2], "dur": m[4], "crew": m[5],
                      "labor_days": m[4] * m[5], "labor": m[13], "mat": m[9], "sub": m[10],
                      "total": m[14], "zones": "、".join(m[3])})
tot_labor = sum(c["labor"] for c in cost_rows)
tot_mat = sum(c["mat"] for c in cost_rows)
tot_sub = sum(c["sub"] for c in cost_rows)
tot_cost = sum(c["total"] for c in cost_rows)
spec_cost = {}
for c in cost_rows:
    spec_cost.setdefault(c["spec"], {"labor": 0, "mat": 0, "sub": 0, "total": 0, "n": 0})
    for k in ("labor", "mat", "sub", "total"):
        spec_cost[c["spec"]][k] += c[k]
    spec_cost[c["spec"]]["n"] += 1

# ================= 九、写附件 =================
def write_sheet(ws, title, headers, rows, widths, notes=None):
    r = 1
    ws.cell(r, 1, title).font = openpyxl.styles.Font(bold=True, size=12)
    r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = openpyxl.styles.Font(italic=True, size=9, color="555555")
            r += 1
        r += 1
    hr = r
    for j, h in enumerate(headers, 1):
        ws.cell(hr, j, h)
    style_header(ws, hr, len(headers))
    r += 1
    for row in rows:
        for j, v in enumerate(row, 1):
            ws.cell(r, j, v)
        r += 1
    autowidth(ws, widths)
    wrap_all(ws, min_row=hr)
    ws.freeze_panes = ws.cell(hr + 1, 1).coordinate

# 附件01 缺陷登记表
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "缺陷登记"
def_zone_name = lambda z: "、".join(ZONES[x]["name"] if x in ZONES else x for x in z.split("/"))
rows = [[d[0], SPEC_NAME[d[1]], d[2], def_zone_name(d[2]), d[3], d[4], d[5], d[6]] for d in DEFECTS]
write_sheet(ws, "棉朵BloomBaby华南冷链仓 · 投用前安全检查缺陷登记表（36条，基准日2026-03-06）",
            ["缺陷编号", "专业", "区域码", "区域", "检查项", "情形码", "严重度", "客观描述摘要"], rows,
            [10, 8, 10, 30, 14, 10, 8, 70],
            notes=["口径：投用前安全专项检查（2026-02-24~2026-03-05）判定不符合项；严重度按影响程度分重大/较大/一般；每项缺陷由对应整改措施闭环。"])
wb.save(os.path.join(ATT, "附件01_冷链仓投用前安全检查缺陷登记表.xlsx"))

# 附件02 整改措施与资源需求
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "措施资源需求"
rows = []
for m in M:
    rows.append([m[0], SPEC_NAME[m[1]], m[2], "、".join(m[3]), m[4], m[5], m[4] * m[5],
                 "、".join(m[6]) if m[6] else "-", "、".join(f"{k}×{v}" for k, v in m[7].items()) if m[7] else "-",
                 "是" if m[8] else "否", m[9], m[10], "、".join(m[11]), {3: "重大", 2: "较大", 1: "一般"}[m[12]]])
write_sheet(ws, "冷链仓投用前安全整改措施与资源需求清单（26项，4专业）",
            ["措施编号", "专业", "措施名称", "作业区域", "工期(工作日)", "班组人数", "人工工日", "前置依赖", "共享资源需求", "需冷库停机", "材料费(元)", "外协费(元)", "关联缺陷", "缺陷最高严重度"],
            rows, [9, 8, 34, 14, 11, 9, 10, 22, 18, 10, 11, 10, 20, 12],
            notes=["工期单位=施工日历工作日；共享资源=高空作业车/叉车/焊机切割套；停机=须在冷库停机窗口内连续作业；费用=人工费+材料费+外协费（人工费=工期×人数×专业单价，单价见附件04）。"])
wb.save(os.path.join(ATT, "附件02_专项整改措施与资源需求清单.xlsx"))

# 附件03 班组/资源/日历
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "专业班组产能"
rows = [[s, SPEC_NAME[s] + "班组", TEAMS[s], "同一专业在制措施班组人数合计≤编制", "持证上岗，特种作业审批齐全"] for s in ("WD", "XF", "JG", "YD")]
write_sheet(ws, "专业班组产能台账", ["班组代码", "班组", "编制(人/日)", "约束口径", "备注"], rows, [10, 16, 12, 40, 30])
ws = wb.create_sheet("共享资源台账")
rows = [[r, RES_CAP[r], {"高空作业车": "高处作业专用，载人/载货", "叉车": "库内物料转运", "焊机切割套": "管道/桥架/结构焊接切割"}[r]] for r in RES_CAP]
write_sheet(ws, "共享资源日占用上限", ["资源", "日占用上限", "用途"], rows, [14, 12, 40])
ws = wb.create_sheet("冷库停机窗口")
rows = [[w["id"], w["label"], wd_date(w["s"]).isoformat(), wd_date(w["e"]).isoformat(), w["e"] - w["s"] + 1, "需停机措施必须整体落在单一窗口内连续作业"] for w in WINDOWS]
write_sheet(ws, "冷库停机窗口计划（W3为机动备用）", ["窗口", "日期区间", "开始", "结束", "工作日数", "约束"], rows, [8, 22, 12, 12, 10, 46])
ws = wb.create_sheet("施工日历")
hol_rows = [["节假日", "2026-04-06（清明补假）", "2026-05-01/05-04/05-05（劳动节）"]]
write_sheet(ws, "施工日历与节假日", ["项目", "内容"],
            [["施工窗口", f"{SCHED_START.isoformat()}~{SCHED_END.isoformat()}（工作日，共{NWD}天）"],
             ["节假日", "2026-04-06清明补假；2026-05-01、05-04、05-05劳动节（周末不施工）"],
             ["投用验收", f"{COMMISSION.isoformat()}（周一）"],
             ["基准日", ASOF.isoformat() + "（周五）"]], [12, 70])
wb.save(os.path.join(ATT, "附件03_专业班组共享资源与施工日历.xlsx"))

# 附件04 规则（里程碑/倒排/优先级/费用）
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "验收里程碑"
rows = [[k["id"], k["name"], k["date"].isoformat(), "周" + WEEKDAY_CN[k["date"].weekday()], k["req"]] for k in MILESTONES]
write_sheet(ws, "投用前验收里程碑（倒排基准）", ["里程碑", "名称", "日期", "星期", "前置要求"], rows, [9, 34, 12, 8, 50])
ws = wb.create_sheet("倒排期限规则")
rows = [
    ["R-01", "倒排总原则", "以K1~K4验收节点倒排：各专业措施最迟完成日=对应验收日前推复查整改窗口；任何措施不得晚于其倒排期限", "本规则"],
    ["R-02", "消防类期限", "XF类措施最迟完成2026-04-24（消防验收04-29前推3个工作日复查整改窗口04-27~29）", "K1倒排"],
    ["R-03", "温控类期限", "WD-07（72h温度验证）最迟完成2026-05-06；其余WD措施最迟完成2026-04-28，保证验证窗口", "K2倒排"],
    ["R-04", "货架/用电期限", "JG/YD类措施最迟完成2026-05-06（综合验收05-08前1个工作日复查整改）", "K3倒排"],
    ["R-05", "调度优先级", "合格措施按「倒排期限LF升序→关联缺陷最高严重度降序→工期降序→编号升序」确定调度顺序；资源/区域/班组/窗口冲突时先调度者占用，后续顺延至最早可行时点并记录消解；任一措施无法满足LF即判定计划不可行", "本规则"],
    ["R-06", "依赖关系", "措施间为FS依赖（前置完成后下一个工作日起排）；跨专业依赖见附件02前置列", "附件02"],
    ["R-07", "资源约束", "班组人天≤编制；共享资源日占用≤台账；区域在制≤区域上限；停机措施仅可在停机窗口内连续作业；计划停机窗口（W1/W2）窗口日冷库区域仅供停机类作业，非停机措施不得占用（W3为机动备用窗口，未排停机作业时其工作日按常规作业开放）", "附件03"],
    ["R-08", "费用测算", "措施费用=人工费（工期×班组人数×专业单价）+材料费+外协费；单价：WD650/XF580/JG480/YD520元每人天；总费用≤预算上限", "本规则"],
]
write_sheet(ws, "倒排期限与排期规则（R-01~R-08）", ["规则编号", "规则名称", "规则内容", "判定依据"], rows, [10, 16, 90, 14])
ws = wb.create_sheet("费用单价与预算")
rows = [[s, SPEC_NAME[s] + "班组", RATES[s], "人工费=工期×班组人数×单价"] for s in ("WD", "XF", "JG", "YD")]
rows.append(["合计", "—", "—", f"整改预算上限 {BUDGET_CAP:,} 元"])
write_sheet(ws, "人工单价与预算上限", ["专业", "班组", "人工单价(元/人天)", "口径"], rows, [10, 16, 16, 40])
wb.save(os.path.join(ATT, "附件04_投用验收倒排与排期规则.xlsx"))

# 附件05 区域与作业约束
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "区域台账"
rows = [[z, ZONES[z]["name"], ZONES[z]["temp"], ZONES[z]["area"], ZONES[z]["cap"], "冷库作业须停机窗口或局部断电保障" if z in ("Z1", "Z2", "Z3") else "常温作业"] for z in ZONES]
write_sheet(ws, "冷链仓区域台账与在制上限", ["区域码", "区域", "温区", "面积(㎡)", "在制专业数上限", "作业约束"], rows, [9, 24, 10, 10, 14, 40])
ws = wb.create_sheet("冷链温控要求")
rows = [
    ["冷藏库A/B区", "0~4℃", "奶粉/辅食/洗护存储", "连续监测，热分布验证后投用"],
    ["冷冻库", "≤-18℃", "高值冷冻品预留", "除霜系统与风幕机须完好"],
    ["72h验证口径", "连续3个工作日温度记录", "投用前必须完成", "温度记录归档随验收资料"],
]
write_sheet(ws, "冷链温控与验证要求", ["库区", "温度要求", "用途", "验收口径"], rows, [16, 22, 26, 40])
ws = wb.create_sheet("作业准入约束")
rows = [
    ["冷库停机作业", "保温层/电缆桥架/除霜等破坏性作业仅可在W1~W3停机窗口内连续进行，窗口间不得跨排；W1/W2为计划停机窗口，W3为机动备用", "R-07"],
    ["冷库常温作业", "监测安装/货架加固等可在非窗口期分区作业，但占用区域上限=1；W1/W2计划停机窗口日冷库区域仅供停机作业，W3备用窗口未启用时按常规作业开放", "R-07"],
    ["高处作业", "2m以上作业必须使用高空作业车（日占用上限1台）", "R-07"],
    ["动火作业", "消防管网/封堵焊接须办理动火证并配专人监护；喷淋管网采用沟槽卡箍连接，不占用焊机切割套", "附件02"],
    ["用电作业", "冷库电气作业须先完成YD-03供电隔离与接地检测", "附件02依赖"],
]
write_sheet(ws, "作业准入与安全约束", ["约束项", "内容", "规则依据"], rows, [14, 80, 14])
wb.save(os.path.join(ATT, "附件05_冷链仓区域与作业约束.xlsx"))

# ================= 十、交付物 =================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "结论摘要"
write_sheet(ws, "棉朵BloomBaby冷链仓投用前安全整改合并排期计划——结论摘要", ["项目", "结果", "口径/依据"], [
    ["基准日/施工窗口", f"{ASOF.isoformat()} / {SCHED_START.isoformat()}~{SCHED_END.isoformat()}（{NWD}个工作日）", "附件03施工日历"],
    ["投用验收日", COMMISSION.isoformat() + "（周一）", "里程碑K4"],
    ["整改措施", f"{len(MID)}项（温控{sum(1 for m in M if m[1]=='WD')}、消防{sum(1 for m in M if m[1]=='XF')}、货架{sum(1 for m in M if m[1]=='JG')}、用电{sum(1 for m in M if m[1]=='YD')}）", "附件02"],
    ["关联缺陷", f"{len(DEFECTS)}条全部覆盖", "附件01"],
    ["合并排期", f"全部{len(MID)}项排入窗口，最晚完成日 {wd_date(makespan_ef).isoformat()}", "并行SGS+R-05"],
    ["倒排期限符合", "全部措施EF≤LF，无违约", "R-01~R-04"],
    ["资源冲突消解", f"{len(conflicts)}项顺延记录", "R-05/R-07"],
    ["关键路径", f"{len(crit)}项措施总时差=0", "驱动图"],
    ["停机窗口使用", "、".join(sorted({occ[m]["window"] for m in MID if "window" in occ[m]})) + f"（停机措施{sum(1 for m in M if m[8])}项）", "附件03"],
    ["整改总费用", f"{tot_cost:,.2f} 元（人工{tot_labor:,.2f}+材料{tot_mat:,.2f}+外协{tot_sub:,.2f}）", "R-08"],
    ["预算对比", f"预算上限{BUDGET_CAP:,}元，余量{BUDGET_CAP-tot_cost:,.2f}元", "R-08"],
], [22, 62, 44])
ws = wb.create_sheet("专项措施明细")
rows = []
for m in M:
    c = next(x for x in cost_rows if x["mid"] == m[0])
    rows.append([m[0], SPEC_NAME[m[1]], m[2], "、".join(ZONE_SHORT.get(z, z) for z in m[3]) or "不占施工区", m[4], m[5], "、".join(m[6]) if m[6] else "-",
                 "、".join(f"{k}×{v}" for k, v in m[7].items()) if m[7] else "-", "是" if m[8] else "否",
                 "、".join(m[11]), {3: "重大", 2: "较大", 1: "一般"}[m[12]], f"{c['total']:,.2f}"])
write_sheet(ws, "26项整改措施明细（专业/工期/资源/缺陷/费用）", ["措施编号", "专业", "名称", "区域", "工期", "班组人数", "前置依赖", "共享资源", "需停机", "关联缺陷", "缺陷最高严重度", "措施费用(元)"], rows, [9, 8, 34, 14, 8, 9, 22, 18, 8, 20, 12, 14])
ws = wb.create_sheet("合并排期总表")
rows = []
for mid in sorted(MID, key=lambda x: occ[x]["es"]):
    m = MEASURES[mid]
    o = occ[mid]
    drv = "、".join(sorted(str(d) for d in drivers[mid]))
    rows.append([mid, SPEC_NAME[m[1]], m[2], "、".join(ZONE_SHORT.get(z, z) for z in m[3]) or "不占施工区", wd_date(o["es"]).isoformat(), wd_date(o["ef"]).isoformat(),
                 o["dur"], o.get("window", "-"), wd_str(lf_idx[mid]), wd_str(LFf[mid]), float_wd[mid], drv])
write_sheet(ws, "多专业合并排期总表（按开工序）", ["措施编号", "专业", "名称", "区域", "开工日", "完成日", "工期wd", "停机窗口", "倒排期限LF", "资源约束LF", "总时差wd", "驱动约束"], rows, [9, 8, 34, 14, 12, 12, 8, 9, 20, 20, 10, 40])
ws = wb.create_sheet("关键路径分析")
rows = []
for mid in crit:
    m = MEASURES[mid]
    o = occ[mid]
    rows.append([mid, SPEC_NAME[m[1]], m[2], wd_date(o["es"]).isoformat(), wd_date(o["ef"]).isoformat(), m[4], "0（关键）", "、".join(sorted(str(d) for d in drivers[mid]))])
write_sheet(ws, f"关键路径（总时差=0，共{len(crit)}项）", ["措施编号", "专业", "名称", "开工日", "完成日", "工期wd", "总时差", "驱动约束"], rows, [9, 8, 34, 12, 12, 8, 10, 40])
ws = wb.create_sheet("资源冲突消解")
rows = []
for c in conflicts:
    blk_txt = "；".join(f"{k}←{'、'.join(v)}" for k, v in sorted(c["blockers"].items()))
    rows.append([c["mid"], c["spec"], c["name"], c["lb_dep"], c["ideal"], c["es"], c["delay_wd"], c["lf"], blk_txt, "R-05顺延至最早可行时点"])
write_sheet(ws, f"资源冲突消解记录（{len(conflicts)}项顺延）", ["措施编号", "专业", "名称", "依赖下界", "无资源约束理想起点", "实际开工", "顺延wd", "倒排期限", "占用冲突方", "消解规则"], rows, [9, 8, 30, 20, 20, 20, 8, 20, 50, 26])
ws = wb.create_sheet("里程碑倒排")
rows = []
for k in MILESTONES:
    # 找该里程碑约束的措施组：K1→XF, K2→WD, K3→JG+YD+其余, K4→全部
    if k["id"] == "K1":
        grp = [mid for mid in MID if MEASURES[mid][1] == "XF"]
    elif k["id"] == "K2":
        grp = [mid for mid in MID if MEASURES[mid][1] == "WD"]
    elif k["id"] == "K3":
        grp = [mid for mid in MID if MEASURES[mid][1] in ("JG", "YD")]
    else:
        grp = MID
    max_ef = max(occ[x]["ef"] for x in grp)
    max_lf = max(lf_idx[x] for x in grp)
    slack = max_lf - max_ef
    rows.append([k["id"], k["name"], k["date"].isoformat(), "周" + WEEKDAY_CN[k["date"].weekday()],
                 f"{len(grp)}项", wd_date(max_lf).isoformat(), wd_date(max_ef).isoformat(),
                 f"{slack}wd" if slack >= 0 else f"超期{-slack}wd", "满足" if max_ef <= max_lf else "不满足"])
write_sheet(ws, "里程碑倒排与验收节点核对", ["里程碑", "名称", "日期", "星期", "约束措施数", "最晚允许完成日", "实际最晚完成日", "缓冲", "结论"], rows, [9, 34, 12, 8, 10, 16, 16, 10, 8])
ws = wb.create_sheet("费用测算")
rows = []
for c in cost_rows:
    rows.append([c["mid"], c["spec"], c["name"], c["dur"], c["crew"], c["labor_days"], f"{c['labor']:,.2f}", f"{c['mat']:,.2f}", f"{c['sub']:,.2f}", f"{c['total']:,.2f}"])
for s in ("WD", "XF", "JG", "YD"):
    sc = spec_cost[s]
    rows.append([f"小计-{SPEC_NAME[s]}", s, f"{sc['n']}项", "-", "-", "-", f"{sc['labor']:,.2f}", f"{sc['mat']:,.2f}", f"{sc['sub']:,.2f}", f"{sc['total']:,.2f}"])
rows.append(["合计", "-", f"{len(MID)}项", "-", "-", sum(c['labor_days'] for c in cost_rows), f"{tot_labor:,.2f}", f"{tot_mat:,.2f}", f"{tot_sub:,.2f}", f"{tot_cost:,.2f}"])
rows.append(["预算上限", "-", "R-08", "-", "-", "-", "-", "-", "-", f"{BUDGET_CAP:,.2f}"])
rows.append(["预算余量", "-", "-", "-", "-", "-", "-", "-", "-", f"{BUDGET_CAP - tot_cost:,.2f}"])
write_sheet(ws, "整改费用测算（人工+材料+外协）", ["措施编号", "专业", "名称", "工期wd", "班组人数", "人工工日", "人工费(元)", "材料费(元)", "外协费(元)", "措施费用(元)"], rows, [10, 8, 32, 8, 9, 9, 13, 12, 12, 14])
ws = wb.create_sheet("口径说明")
write_sheet(ws, "口径说明与复算索引", ["项目", "说明"], [
    ["排期算法", "并行SGS（时间轴正向）：按工作日推进，每时点在已满足FS依赖的候选措施中按R-05优先级（倒排LF升序→关联缺陷最高严重度降序→工期降序→编号升序）排序，逐项排入最早可行工作日；区域在制上限/班组编制/共享资源/停机窗口/窗口日冷库保留逐日校验，冲突顺延并记录消解"],
    ["依赖口径", "FS依赖：前置完成日的下一工作日起排；跨专业依赖见附件02"],
    ["区域口径", "区域在制上限=同一工作日同一区域在制专业数（冷库1/常温2/分拣2/办公3）"],
    ["班组口径", "同一专业在制措施班组人数合计≤编制（WD8/XF6/JG10/YD6人/日）"],
    ["资源口径", "高空作业车1台/日、叉车2台/日、焊机切割套1套/日"],
    ["停机口径", "需停机措施必须整体落在W1~W3单一窗口内连续作业，不得跨窗口"],
    ["倒排口径", "XF最迟04-24、WD-07最迟05-06、其余WD最迟04-28、JG/YD最迟05-06；再沿依赖反向传播得各措施LF"],
    ["关键路径口径", "驱动图=全部依赖边+实际驱动约束边；总时差=0的措施为关键路径"],
    ["费用口径", "人工费=工期×班组人数×专业单价(WD650/XF580/JG480/YD520)；+材料费+外协费；合计≤预算上限"],
], [16, 100])
wb.save(os.path.join(DEL, "棉朵BloomBaby冷链仓投用前安全整改合并排期计划.xlsx"))

# ================= 十一、stats.json =================
stats = {
    "tid": TID,
    "scene": "棉朵BloomBaby华南冷链仓2026-05-11投用前安全整改：温控/消防/货架/用电四专业26项措施合并排期",
    "calendar": {"asof": str(ASOF), "sched_start": str(SCHED_START), "sched_end": str(SCHED_END), "commission": str(COMMISSION), "workdays": NWD, "holidays": [str(h) for h in sorted(HOLIDAYS)]},
    "universe": {
        "defects": len(DEFECTS), "measures": len(MID),
        "by_spec": {s: sum(1 for m in M if m[1] == s) for s in ("WD", "XF", "JG", "YD")},
        "sev": {k: sum(1 for d in DEFECTS if d[5] == k) for k in ("重大", "较大", "一般")},
    },
    "schedule": {
        "makespan": wd_str(makespan_ef), "makespan_mid": makespan_mid,
        "measures": {mid: {"spec": MEASURES[mid][1], "name": MEASURES[mid][2], "es": wd_str(occ[mid]["es"]), "ef": wd_str(occ[mid]["ef"]),
                           "es_idx": occ[mid]["es"], "ef_idx": occ[mid]["ef"], "dur": occ[mid]["dur"],
                           "window": occ[mid].get("window"), "lf": wd_str(lf_idx[mid]), "lf_f": wd_str(LFf[mid]),
                           "float_wd": float_wd[mid], "drivers": sorted(str(d) for d in drivers[mid])} for mid in MID},
        "critical_path": crit,
        "conflicts": [{"mid": c["mid"], "delay_wd": c["delay_wd"], "blockers": c["blockers"]} for c in conflicts],
        "conflict_count": len(conflicts),
        "shutdown_usage": {w["id"]: sum(1 for mid in MID if occ[mid].get("window") == w["id"]) for w in WINDOWS},
    },
    "milestones": {k["id"]: {"date": str(k["date"]), "name": k["name"]} for k in MILESTONES},
    "cost": {"labor": tot_labor, "material": tot_mat, "subcontract": tot_sub, "total": tot_cost, "budget_cap": BUDGET_CAP,
             "remaining": BUDGET_CAP - tot_cost, "by_spec": spec_cost, "per_measure": {c["mid"]: c["total"] for c in cost_rows}},
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)
print(f"{TID}: measures={len(MID)} defects={len(DEFECTS)} makespan={wd_str(makespan_ef)} crit={len(crit)} conflicts={len(conflicts)} cost={tot_cost:,.0f}/{BUDGET_CAP:,}")
print("critical:", crit)
