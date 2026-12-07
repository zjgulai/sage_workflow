#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037442858929983 设施与作业安全治理工作流 > 制定安全整改计划（P1，meta_hit=true）
场景：棉朵BloomBaby 华东仓/华南仓/华北仓 消防设施专项整改。
主线：法规时限倒排（整改项→批次→里程碑→验收节点）+ 分批施工不停产约束（双11黑out）
      + 人力/物料/费用三维资源测算。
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

TID = "7709037442858929983"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

# ============ 规则参数（与附件02/03/05一致，单一事实源在本文件） ============
BASE_DATE = date(2026, 10, 12)          # 计划制定基准日（周一）
PLAN_END = date(2027, 3, 31)           # 计划窗口止
BLACKOUT_START = date(2026, 10, 20)    # 双11大促保障期起
BLACKOUT_END = date(2026, 11, 15)      # 双11大促保障期止（含）
HOLIDAYS = {date(2027, 1, 1), date(2027, 1, 2), date(2027, 1, 3)}  # 元旦法定假期
REVIEW_RESERVE_WD = 5                  # 施工完成→验收节点 预留工作日（自检整改3+复查执行2）
SELF_CHECK_WD = 2                       # M3自检完成 = M4 - 2工作日
PROCURE_LEAD_WD = 5                     # 采购下单→方案审批完成 预留工作日
ARRIVE_LEAD_WD = 1                      # 施工开始→物料到货验收 提前工作日
MGMT_RATE = 0.05                        # 整改计划管理费率
MAX_BATCH_ITEMS = 5                     # 单批次整改项上限
LONG_LEAD_WD = 12                       # 物料长周期阈值（工作日）
NODE_CLUSTER_DATE = date(2026, 11, 30)  # 重大隐患验收节点

TRADE_RATE = {"普工": 380, "电工": 450, "仪表工": 520, "管道工": 430, "焊工": 480, "架子工": 400}
INSPECT_FEE = {
    "消防水": 3000, "自动喷淋": 3500, "气体灭火": 5000, "干粉灭火": 3000,
    "火灾报警": 4000, "疏散指示": 1500, "电气消防": 3500, "应急照明": 1200,
    "防火分隔": 800, "专项治理": 6000,
}
SITES = {
    "HD": {"name": "华东仓（嘉兴）", "cap": 16, "teams": "4个班组×4人"},
    "HN": {"name": "华南仓（广州增城）", "cap": 12, "teams": "3个班组×4人"},
    "HB": {"name": "华北仓（天津武清）", "cap": 12, "teams": "3个班组×4人"},
}
SENSITIVE_OCC = {"出库通道", "库区", "充电区", "冷库"}   # 黑out期禁止施工的占用类型
NON_SENSITIVE_OCC = {"库顶机房", "办公区", "室外", "专用间", "食堂"}

# ============ 整改项清单（附件01明细；mats=[名称,数量,单价]） ============
ITEMS = [
    # ---- 华东仓 HD ----
    dict(id="F-01", site="HD", sys="消防水", name="3号高位水箱出水阀门锈蚀卡阻，消防水系统供水可靠性下降",
         level="重大隐患", reg="《消防给水及消火栓系统技术规范》GB50974 及消防验收意见",
         dreg=date(2026, 11, 20), occ="库顶机房", days=5, crew=4, trade="电工",
         mats=[["消防水系统闸阀DN100", 2, 3200], ["止回阀DN100", 1, 1800], ["防腐涂料", 4, 260]],
         lead=10, third=0, note="夜间窗口施工，阀门更换不停产"),
    dict(id="F-02", site="HD", sys="气体灭火", name="7号库气体灭火系统压力不足，需重新充装并检测密封性",
         level="重大隐患", reg="《气体灭火系统设计规范》GB50370 及系统验收规定",
         dreg=date(2026, 11, 30), occ="库顶机房", days=3, crew=4, trade="仪表工",
         mats=[["七氟丙烷灭火剂(kg)", 2, 26000], ["压力表组件", 2, 900]],
         lead=15, third=8000, note="钢瓶间夜间作业，充装由持证单位实施"),
    dict(id="F-03", site="HD", sys="火灾报警", name="全仓感烟/感温探测器约8%失效，火灾自动报警系统覆盖不全",
         level="重大隐患", reg="《火灾自动报警系统设计规范》GB50116",
         dreg=date(2026, 11, 30), occ="库区", days=8, crew=8, trade="仪表工",
         mats=[["感烟探测器", 120, 380], ["感温探测器", 40, 420], ["手动报警按钮", 6, 150]],
         lead=12, third=0, note="分区夜间更换，升降车作业，不占出库主通道"),
    dict(id="F-04", site="HD", sys="疏散指示", name="3号库疏散通道长期堆货占用，疏散指示标志缺失",
         level="较大隐患", reg="《建筑设计防火规范》GB50016 疏散与标志条款",
         dreg=date(2026, 12, 15), occ="出库通道", days=3, crew=4, trade="普工",
         mats=[["疏散指示标志", 30, 260], ["通道划线材料", 2, 1500], ["疏散锥", 20, 45]],
         lead=5, third=0, note="夜间清理划线，通道轮流封闭保留一条疏散通道"),
    dict(id="F-05", site="HD", sys="电气消防", name="配电室电气火灾监控装置未与消防主机联动",
         level="较大隐患", reg="《电气火灾监控系统技术标准》GB14287",
         dreg=date(2026, 12, 31), occ="库顶机房", days=5, crew=4, trade="电工",
         mats=[["电气火灾监控探测器", 24, 680], ["监控主机模块", 1, 12000], ["屏蔽箱", 8, 180]],
         lead=10, third=0, note="机房夜间作业，分区短时断电由物业配合"),
    dict(id="F-06", site="HD", sys="应急照明", name="库区应急照明灯具约30%不亮，疏散照明照度不足",
         level="一般隐患", reg="《消防应急照明和疏散指示系统技术标准》GB51309",
         dreg=date(2027, 1, 29), occ="库区", days=6, crew=6, trade="电工",
         mats=[["应急照明灯具", 80, 450], ["应急电源模块", 4, 2200], ["阻燃电缆", 300, 12]],
         lead=8, third=0, note="分区夜间更换，逐区回路测试"),
    dict(id="F-07", site="HD", sys="防火分隔", name="卷帘防火门下方堆货，防火分隔失效",
         level="较大隐患", reg="《防火卷帘》GB14102 及防火分隔验收要求",
         dreg=date(2026, 12, 31), occ="库区", days=4, crew=4, trade="普工",
         mats=[["防火卷帘维修包", 2, 6800], ["限位器", 4, 520], ["防火密封胶条", 20, 35]],
         lead=8, third=0, note="夜间检修，堆货清理与通道标识同步"),
    dict(id="F-08", site="HD", sys="专项治理", name="叉车/电动车集中充电区消防配置不足，缺充电防火分区与监控",
         level="重大隐患", reg="《电动汽车分散充电设施工程技术标准》GB/T51313 及专项检查要求",
         dreg=date(2026, 11, 30), occ="充电区", days=6, crew=6, trade="电工",
         mats=[["充电区监控摄像头", 6, 1200], ["充电桩防火护罩", 8, 950], ["干粉灭火器", 10, 380], ["接地检测点", 4, 260]],
         lead=10, third=5000, note="充电区夜间改造，充电计划避开施工时段"),
    # ---- 华南仓 HN ----
    dict(id="F-09", site="HN", sys="消防水", name="室外消火栓箱锈蚀、阀门渗漏，外区消防供水压力不足",
         level="较大隐患", reg="《消防给水及消火栓系统技术规范》GB50974",
         dreg=date(2026, 12, 15), occ="室外", days=4, crew=4, trade="管道工",
         mats=[["室外消火栓箱", 3, 5200], ["阀门组件", 6, 480], ["防腐漆", 4, 320]],
         lead=10, third=0, note="室外夜间作业，不影响库内作业"),
    dict(id="F-10", site="HN", sys="自动喷淋", name="喷淋末端水流指示器8处失灵，末端试水装置缺失",
         level="较大隐患", reg="《自动喷水灭火系统设计规范》GB50084",
         dreg=date(2026, 12, 31), occ="库区", days=5, crew=6, trade="仪表工",
         mats=[["水流指示器", 8, 1250], ["末端试水装置", 4, 980], ["信号阀", 6, 760]],
         lead=10, third=0, note="分区夜间更换，逐区试水验证"),
    dict(id="F-11", site="HN", sys="干粉灭火", name="员工食堂厨房干粉灭火器超过报废年限",
         level="一般隐患", reg="《建筑灭火器配置设计规范》GB50140",
         dreg=date(2027, 1, 29), occ="食堂", days=2, crew=2, trade="普工",
         mats=[["干粉灭火器", 6, 420], ["灭火器箱", 3, 180]],
         lead=5, third=0, note="食堂夜间更换，不影响供餐"),
    dict(id="F-12", site="HN", sys="疏散指示", name="各库区疏散指示标志磨损脱落需更换",
         level="一般隐患", reg="《建筑设计防火规范》GB50016 标志设置条款",
         dreg=date(2027, 3, 31), occ="库区", days=4, crew=4, trade="普工",
         mats=[["疏散指示标志", 45, 260], ["蓄光地贴", 60, 18]],
         lead=6, third=0, note="分区夜间更换标志"),
    dict(id="F-13", site="HN", sys="电气消防", name="办公楼电气线路老化，需分区改造并加装漏电保护",
         level="较大隐患", reg="《民用建筑电气设计标准》GB51348 及电气火灾防控要求",
         dreg=date(2026, 12, 31), occ="办公区", days=6, crew=6, trade="电工",
         mats=[["阻燃电缆", 400, 15], ["漏电保护器", 12, 680], ["配电箱", 4, 2600]],
         lead=12, third=0, note="办公区夜间分区断电改造，白班照常办公"),
    dict(id="F-14", site="HN", sys="防火分隔", name="危化品（消毒用品）存放间防火门闭门器失效、密封条老化",
         level="重大隐患", reg="《防火门》GB12955 及危化品存放防火分隔要求",
         dreg=date(2026, 11, 20), occ="专用间", days=4, crew=4, trade="电工",
         mats=[["防火门闭门器", 3, 1450], ["防火密封条", 12, 95], ["电磁释放器", 2, 2100]],
         lead=8, third=0, note="专用间夜间作业，不影响仓储作业"),
    dict(id="F-15", site="HN", sys="火灾报警", name="应急广播系统3个分区失效，火警音响覆盖不足",
         level="较大隐患", reg="《火灾自动报警系统设计规范》GB50116 及应急广播要求",
         dreg=date(2026, 12, 15), occ="库区", days=3, crew=4, trade="仪表工",
         mats=[["扬声器", 15, 380], ["功放模块", 2, 3600], ["音频线缆", 200, 9]],
         lead=8, third=0, note="分区夜间检修调试"),
    dict(id="F-16", site="HN", sys="专项治理", name="退货仓电动车集中充电无防火分区，充电区缺灭火与监控",
         level="重大隐患", reg="《电动汽车分散充电设施工程技术标准》GB/T51313 及专项检查要求",
         dreg=date(2026, 11, 30), occ="充电区", days=6, crew=6, trade="电工",
         mats=[["充电区监控", 4, 1200], ["防火护罩", 6, 950], ["干粉灭火器", 8, 380], ["接地点", 3, 260]],
         lead=10, third=5000, note="充电区夜间改造，错峰安排充电"),
    # ---- 华北仓 HB ----
    dict(id="F-17", site="HB", sys="消防水", name="消防水泵房1号主泵机械密封损坏，消防供水能力下降",
         level="重大隐患", reg="《消防给水及消火栓系统技术规范》GB50974 及特种设备管理规定",
         dreg=date(2026, 11, 13), occ="专用间", days=6, crew=6, trade="管道工",
         mats=[["消防泵机械密封件", 1, 8800], ["联轴器组件", 1, 5600], ["压力表", 2, 420], ["阀门", 4, 760]],
         lead=8, third=12000, note="泵房夜间检修，备用泵保障供水不停产"),
    dict(id="F-18", site="HB", sys="火灾报警", name="高架库烟感/温感探测器大面积失效，报警联动不全",
         level="重大隐患", reg="《火灾自动报警系统设计规范》GB50116",
         dreg=date(2026, 11, 30), occ="库区", days=7, crew=8, trade="仪表工",
         mats=[["感烟探测器", 200, 380], ["感温探测器", 60, 420], ["手动报警按钮", 8, 150], ["隔离器", 20, 120]],
         lead=12, third=0, note="高架库分区夜间更换"),
    dict(id="F-19", site="HB", sys="自动喷淋", name="高架库自动喷淋系统管网老化，需分区改造并加装快速响应喷头",
         level="重大隐患", reg="《自动喷水灭火系统设计规范》GB50084；消防部门同意2026-12-04前完成复查",
         dreg=date(2026, 12, 4), occ="库区", days=8, crew=8, trade="管道工",
         mats=[["快速响应喷头", 300, 260], ["管件组件", 40, 480], ["信号阀", 10, 760], ["末端试水", 6, 980]],
         lead=18, third=20000, note="分区夜间改造，逐区试压验收"),
    dict(id="F-20", site="HB", sys="疏散指示", name="疏散通道宽度不足且标识缺失，需调整分隔与标线",
         level="较大隐患", reg="《建筑设计防火规范》GB50016 疏散宽度与标志条款",
         dreg=date(2026, 12, 31), occ="出库通道", days=5, crew=6, trade="普工",
         mats=[["通道标线材料", 3, 1500], ["护栏", 20, 85], ["疏散指示", 25, 260]],
         lead=8, third=0, note="夜间调整，通道轮流封闭保留一条疏散通道"),
    dict(id="F-21", site="HB", sys="电气消防", name="变配电系统加装电气火灾监控与故障电弧检测",
         level="较大隐患", reg="《电气火灾监控系统技术标准》GB14287",
         dreg=date(2026, 12, 31), occ="专用间", days=6, crew=6, trade="电工",
         mats=[["电气火灾监控主机", 1, 18000], ["探测器", 30, 680], ["互感器", 12, 950]],
         lead=10, third=0, note="配电室夜间作业，分区断电不停产"),
    dict(id="F-22", site="HB", sys="应急照明", name="冷库应急照明与疏散指示失效",
         level="一般隐患", reg="《消防应急照明和疏散指示系统技术标准》GB51309",
         dreg=date(2027, 3, 31), occ="库区", days=5, crew=4, trade="电工",
         mats=[["防爆应急灯", 20, 720], ["电源模块", 3, 2200], ["阻燃电缆", 150, 12]],
         lead=8, third=0, note="冷库夜间更换防爆灯具"),
    dict(id="F-23", site="HB", sys="防火分隔", name="防火门闭门器/密封条老化，年度检测不合格项需整改",
         level="一般隐患", reg="《防火门》GB12955 及年度检测整改要求",
         dreg=date(2027, 1, 29), occ="库区", days=4, crew=4, trade="普工",
         mats=[["闭门器", 15, 1450], ["防火密封条", 40, 95]],
         lead=6, third=3000, note="分区夜间更换，第三方复测"),
    dict(id="F-24", site="HB", sys="专项治理", name="叉车充电区与电池存放区消防配置不足，缺防火分区与监控",
         level="较大隐患", reg="《电动汽车分散充电设施工程技术标准》GB/T51313 及专项检查要求",
         dreg=date(2026, 12, 15), occ="充电区", days=5, crew=6, trade="电工",
         mats=[["充电区监控", 5, 1200], ["防火护罩", 7, 950], ["干粉灭火器", 8, 380], ["接地点", 3, 260]],
         lead=10, third=5000, note="充电区夜间改造，叉车充电错峰"),
]
for it in ITEMS:
    it["sensitive"] = it["occ"] in SENSITIVE_OCC
    it["mat_cost"] = sum(q * p for _, q, p in it["mats"])
    it["person_days"] = it["crew"] * it["days"]
    it["labor_cost"] = it["person_days"] * TRADE_RATE[it["trade"]]
    it["inspect_cost"] = INSPECT_FEE[it["sys"]]
    it["sub_cost"] = it["labor_cost"] + it["mat_cost"] + it["inspect_cost"] + it["third"]

# ============ 工作日工具 ============
def is_workday(d):
    return d.weekday() < 5 and d not in HOLIDAYS

def prev_workday(d):
    d -= timedelta(days=1)
    while not is_workday(d):
        d -= timedelta(days=1)
    return d

def sub_workdays(d, n):
    """n 个工作日前（不含当日）。n<=0 返回当日（若工作日）。"""
    if n <= 0:
        return d
    for _ in range(n):
        d = prev_workday(d)
    return d

def iter_workdays_asc(a, b):
    d = a
    while d <= b:
        if is_workday(d):
            yield d
        d += timedelta(days=1)

def workdays_upto(d):
    """<=d 的全部工作日，降序。"""
    while True:
        if is_workday(d):
            yield d
        d -= timedelta(days=1)
        if d < BASE_DATE - timedelta(days=400):
            return

# ============ 分批装批（FB-02）：同场所按敏感性分两条流，期限升序贪心装批 ============
def pack_batches(site_items, site_cap):
    """同场所按敏感性分两条流（非敏感流在前），各流内按(法规要求完成日,编号)升序贪心装批。"""
    batches = []
    site = site_items[0]["site"]
    seq = {"NS": 1, "S": 1}
    for sens in (False, True):
        stream = sorted([i for i in site_items if i["sensitive"] == sens],
                        key=lambda x: (x["dreg"], x["id"]))
        cur = []
        def flush():
            nonlocal cur
            if not cur:
                return
            tag = "S" if cur[0]["sensitive"] else "NS"
            batches.append({
                "batch_id": f"{site}-{tag}{seq[tag]}",
                "members": cur,
                "items": [x["id"] for x in cur],
                "sensitive": cur[0]["sensitive"],
                "site": site,
                "W": max(x["days"] for x in cur),
                "peak_crew": sum(x["crew"] for x in cur),
                "item_count": len(cur),
                "min_dreg": min(x["dreg"] for x in cur),
                "max_lead": max(x["lead"] for x in cur),
            })
            seq[tag] += 1
            cur = []
        for it in stream:
            crew_sum = sum(x["crew"] for x in cur) + it["crew"]
            if cur and (len(cur) >= MAX_BATCH_ITEMS or crew_sum > site_cap):
                flush()
            cur.append(it)
        flush()
    return batches

# ============ 里程碑与排程 ============
def milestones_for_batch(b):
    m4 = b["min_dreg"]
    return {
        "M4": m4,                                  # 验收节点 = min(成员法规要求完成日)
        "M3": sub_workdays(m4, SELF_CHECK_WD),     # 自检完成 = M4-2工作日
        "M2": sub_workdays(m4, REVIEW_RESERVE_WD), # 施工完成 = M4-5工作日
    }

def allowed_day(d, sensitive):
    if not is_workday(d):
        return False
    if sensitive and BLACKOUT_START <= d <= BLACKOUT_END:
        return False
    return True

def collect_backward(cand, need, sensitive, occupied):
    days = []
    d = cand
    while len(days) < need:
        if allowed_day(d, sensitive) and d not in occupied and d >= BASE_DATE:
            days.append(d)
        d -= timedelta(days=1)
        if d < BASE_DATE - timedelta(days=1):
            break
    return list(reversed(days))

def schedule_batch(b, occupied):
    """倒排排程：取不晚于M2的最晚可行窗口（最晚施工完成节点优先）。"""
    need = b["W"]
    for cand in workdays_upto(b["M2"]):
        if cand < BASE_DATE:
            break
        if not allowed_day(cand, b["sensitive"]):
            continue
        days = collect_backward(cand, need, b["sensitive"], occupied)
        if len(days) == need:
            for d in days:
                occupied.add(d)
            return days
        break  # 更早的候选日可用施工日只会更少，直接判不可行
    return None

# 装批
for site in SITES:
    site_items = [i for i in ITEMS if i["site"] == site]
    batches = pack_batches(site_items, SITES[site]["cap"])
    # 里程碑
    for b in batches:
        b.update(milestones_for_batch(b))
    # 排程：按 M2 升序、同 M2 按批次创建序
    batches_sorted = sorted(batches, key=lambda x: (x["M2"], x["batch_id"]))
    occupied = set()
    for b in batches_sorted:
        days = schedule_batch(b, occupied)
        if days is None:
            raise RuntimeError(f"排程失败: {b['batch_id']} W={b['W']} M2={b['M2']}")
        b["workdays"] = days
        b["first_day"] = days[0]
        b["last_day"] = days[-1]
        # 物料/采购/审批倒排
        b["M1"] = prev_workday(b["first_day"])                    # 物料到货验收 = 施工开始前1工作日
        b["order_date"] = sub_workdays(b["first_day"], b["max_lead"])  # 采购下单 = 施工开始-max物料周期
        b["M0"] = sub_workdays(b["order_date"], PROCURE_LEAD_WD)     # 方案审批完成 = 下单-5工作日
        b["site"] = site
    batches_by_site = batches_sorted
    SITES[site]["batches"] = batches_by_site

ALL_BATCHES = [b for site in SITES for b in SITES[site]["batches"]]
for b in ALL_BATCHES:
    for it in ITEMS:
        if it["id"] in b["items"]:
            it["batch"] = b["batch_id"]

# ============ 费用与资源测算（FB-06） ============
for b in ALL_BATCHES:
    members = b["members"]
    b["item_count"] = len(members)
    b["labor_days"] = sum(i["person_days"] for i in members)
    b["labor_cost"] = sum(i["labor_cost"] for i in members)
    b["mat_cost"] = sum(i["mat_cost"] for i in members)
    b["inspect_cost"] = sum(i["inspect_cost"] for i in members)
    b["third_cost"] = sum(i["third"] for i in members)
    b["sub_cost"] = b["labor_cost"] + b["mat_cost"] + b["inspect_cost"] + b["third_cost"]
    b["mgmt_cost"] = round(b["sub_cost"] * MGMT_RATE, 2)
    b["total_cost"] = round(b["sub_cost"] + b["mgmt_cost"], 2)

for site in SITES:
    bs = SITES[site]["batches"]
    SITES[site]["labor_days"] = sum(b["labor_days"] for b in bs)
    SITES[site]["labor_cost"] = sum(b["labor_cost"] for b in bs)
    SITES[site]["mat_cost"] = sum(b["mat_cost"] for b in bs)
    SITES[site]["inspect_cost"] = sum(b["inspect_cost"] for b in bs)
    SITES[site]["third_cost"] = sum(b["third_cost"] for b in bs)
    SITES[site]["sub_cost"] = sum(b["sub_cost"] for b in bs)
    SITES[site]["mgmt_cost"] = round(SITES[site]["sub_cost"] * MGMT_RATE, 2)
    SITES[site]["total_cost"] = round(SITES[site]["sub_cost"] + SITES[site]["mgmt_cost"], 2)

TOTAL = {k: round(sum(SITES[s][k] for s in SITES), 2) for k in
         ["labor_days", "labor_cost", "mat_cost", "inspect_cost", "third_cost", "sub_cost"]}
TOTAL["mgmt_cost"] = round(TOTAL["sub_cost"] * MGMT_RATE, 2)
TOTAL["total_cost"] = round(TOTAL["sub_cost"] + TOTAL["mgmt_cost"], 2)
TOTAL["item_count"] = len(ITEMS)
TOTAL["batch_count"] = len(ALL_BATCHES)
TOTAL["person_days"] = sum(i["person_days"] for i in ITEMS)

# ============ 风险识别（FB-07） ============
def batch_risks(b):
    risks = []
    if b["M0"] < BASE_DATE:
        risks.append(("FL-01", "倒排冲突", f"方案审批节点{b['M0']}早于基准日{BASE_DATE}，常规周期不足",
                      "启用审批应急通道（压缩至3工作日）+关键物料加急+分批到货"))
    span_hits_blackout = b["sensitive"] and b["first_day"] <= BLACKOUT_END and b["last_day"] >= BLACKOUT_START
    if span_hits_blackout:
        risks.append(("FL-02", "黑out跨越", f"敏感批次窗口{b['first_day']}~{b['last_day']}跨越双11保障期{BLACKOUT_START}~{BLACKOUT_END}，施工日分段",
                      "大促期暂停库区/通道作业，夜间值守+复工前安全检查+通道轮封预案"))
    if b["max_lead"] >= LONG_LEAD_WD:
        risks.append(("FL-03", "物料长周期", f"最长物料到货周期{b['max_lead']}个工作日≥{LONG_LEAD_WD}",
                      "提前锁价下单+确定备选供应商+到货延迟预案"))
    if b["M4"] <= NODE_CLUSTER_DATE:
        risks.append(("FL-04", "节点集中", f"验收节点{b['M4']}≤{NODE_CLUSTER_DATE}重大隐患验收节点，复查资源排队风险",
                      "复查预约提前+整改预留执行+检测机构资源包干"))
    if not risks:
        risks.append(("FL-00", "常规", "常规排程，无特殊风险",
                      "执行夜间施工+通道轮封+消防值守等不停产措施"))
    return risks

for b in ALL_BATCHES:
    b["risks"] = batch_risks(b)

# ============ 工具函数 ============
def money(x):
    return f"{x:,.2f}"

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

CN_WEEK = "一二三四五六日"
def cn_date(d):
    return f"{d}（周{CN_WEEK[d.weekday()]}）"

# ============ 附件01：消防设施缺陷整改项清单 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "整改项清单"
headers = ["编号", "场所", "系统大类", "缺陷描述", "缺陷等级", "法规依据", "法规要求完成日", "施工占用", "敏感占用", "工期(施工日)", "每日施工人力", "工种", "人力人天", "物料最长周期(工作日)", "材料费", "人工费", "检测验收费", "第三方服务费", "分项小计", "所属批次", "不停产说明"]
rows = []
for it in sorted(ITEMS, key=lambda x: x["id"]):
    rows.append([it["id"], SITES[it["site"]]["name"], it["sys"], it["name"], it["level"], it["reg"],
                 str(it["dreg"]), it["occ"], "是" if it["sensitive"] else "否",
                 it["days"], it["crew"], it["trade"], it["person_days"], it["lead"],
                 it["mat_cost"], it["labor_cost"], it["inspect_cost"], it["third"],
                 round(it["sub_cost"], 2), it["batch"], it["note"]])
write_sheet(ws, "棉朵BloomBaby三仓消防设施缺陷整改项清单（24项）", headers, rows,
            [8, 16, 10, 44, 10, 34, 13, 10, 9, 12, 11, 8, 9, 14, 11, 11, 12, 12, 12, 10, 40],
            notes=["敏感占用=出库通道/库区/充电区/冷库，双11大促保障期（2026-10-20~11-15）禁止施工；其余占用为库顶机房/办公区/室外/专用间/食堂，保障期内可夜间施工。",
                   "分项小计=材料费+人工费+检测验收费+第三方服务费；批次管理费=分项小计×5%。"])
ws = wb.create_sheet("材料明细")
headers2 = ["编号", "材料/服务名称", "数量", "单价(元)", "金额(元)", "备注"]
rows2 = []
for it in sorted(ITEMS, key=lambda x: x["id"]):
    for name, q, p in it["mats"]:
        rows2.append([it["id"], name, q, p, q * p, "材料费" if "费" not in name else "含服务"])
    if it["third"] > 0:
        rows2.append([it["id"], "第三方服务费（充装/设计/检测代理等）", "-", "-", it["third"], "第三方服务费"])
write_sheet(ws, "整改项材料与第三方服务明细", headers2, rows2, [8, 40, 10, 12, 12, 22])
wb.save(os.path.join(ATT, "附件01_消防设施缺陷整改项清单.xlsx"))

# ============ 附件02：法规时限与验收节点 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "法规验收节点"
write_sheet(ws, "消防整改法规验收节点", ["节点", "日期", "含义", "依据"], [
    ["N1", "2026-11-30", "第一批重大隐患专项验收节点，重大隐患整改须于此前完成复查", "消防专项验收安排及《消防法》整改时限要求"],
    ["N2", "2026-12-31", "较大隐患清零验收节点", "消防整改通知约定时限"],
    ["N3", "2027-03-31", "一般隐患整改完成验收节点", "消防整改通知约定时限"],
], [8, 13, 56, 44], notes=["各整改项另有独立法规要求完成日（见附件01），项级验收节点以其法规要求完成日为准；批次验收节点=批次内最早法规要求完成日。"])
ws = wb.create_sheet("隐患分级与依据")
rows = [
    ["重大隐患", "可能导致人员重大伤亡或财产重大损失的消防设施缺陷，如消防供水能力下降、报警覆盖不全、自动灭火失效、防火分隔失效、充电区消防配置缺失", "《重大火灾隐患判定方法》GB35181；《中华人民共和国消防法》第六十条"],
    ["较大隐患", "影响消防安全但未达重大隐患判定条件的缺陷，如局部阀门锈蚀、标志缺失、电气监控未联动", "GB35181 判定方法及消防验收标准"],
    ["一般隐患", "不影响系统正常运行的局部缺陷，如灯具个别不亮、标志磨损、密封条老化", "日常消防检查与维保规范"],
]
write_sheet(ws, "缺陷分级口径", ["缺陷等级", "判定口径", "主要法规依据"], rows, [10, 70, 52])
ws = wb.create_sheet("倒排参数")
write_sheet(ws, "里程碑倒排参数（FB-03）", ["参数", "取值", "说明"], [
    ["验收节点M4", "批次内最早法规要求完成日", "复查验收不晚于该日"],
    ["自检完成节点M3", "M4 - 2个工作日", "自检整改完成"],
    ["施工完成节点M2", "M4 - 5个工作日", "预留自检整改3工作日+复查执行2工作日"],
    ["物料到货节点M1", "施工开始日 - 1个工作日", "到货验收合格后方可进场施工"],
    ["采购下单日", "施工开始日 - 批次最长物料周期(工作日)", "按批次最长物料周期倒排"],
    ["方案审批节点M0", "采购下单日 - 5个工作日", "深化设计+审批+招标"],
], [18, 52, 52])
wb.save(os.path.join(ATT, "附件02_法规时限与验收节点.xlsx"))

# ============ 附件03：施工窗口与产能约束 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "场所产能"
rows = [[SITES[s]["name"], SITES[s]["cap"], SITES[s]["teams"], "夜间施工（22:00-次日06:00）",
         "敏感批次黑out期停工；非敏感批次可夜间施工", "不停产，生产白班照常"] for s in SITES]
write_sheet(ws, "三仓施工班组产能与作业时段", ["场所", "班组产能上限(人)", "班组配置", "施工时段", "黑out期规则", "不停产口径"], rows,
            [20, 15, 14, 26, 40, 24], notes=["班组产能上限=同时在施批次的每日施工人力合计上限；单批次人力峰值=成员每日施工人力之和，不得超过产能上限。"])
ws = wb.create_sheet("黑out与工作日")
write_sheet(ws, "双11大促保障期与可施工日规则", ["规则", "内容"], [
    ["大促保障期", f"{BLACKOUT_START} ~ {BLACKOUT_END}（含首尾），仓库满负荷运转、出库高峰"],
    ["敏感占用", "出库通道/库区/充电区/冷库：保障期内禁止施工（白天与夜间均不可）"],
    ["非敏感占用", "库顶机房/办公区/室外/专用间/食堂：保障期内可夜间施工（22:00-06:00），不得占用出库通道"],
    ["可施工日", "周一至周五工作日（法定节假日除外）；每个可施工日提供1个夜间窗口"],
    ["法定节假日", "2027-01-01~2027-01-03 元旦假期不施工"],
    ["同场所约束", "同一场所各批次施工日不得重叠（夜间窗口资源互斥）"],
], [16, 92])
ws = wb.create_sheet("敏感占用定义")
rows = [[occ, "是" if occ in SENSITIVE_OCC else "否", "黑out期可施工" if occ not in SENSITIVE_OCC else "黑out期停工"] for occ in ["出库通道", "库区", "充电区", "冷库", "库顶机房", "办公区", "室外", "专用间", "食堂"]]
write_sheet(ws, "施工占用类型与敏感性", ["施工占用", "敏感占用", "黑out期(10-20~11-15)施工规则"], rows, [14, 10, 34])
wb.save(os.path.join(ATT, "附件03_施工窗口与产能约束.xlsx"))

# ============ 附件04：整改计划制定规则 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "计划制定规则"
rules = [
    ["FB-01", "整改范围圈定", "24项缺陷整改项全部纳入计划，不得豁免；整改项→批次→里程碑三级结构管理", "消防整改通知要求隐患清零，任何豁免都构成验收风险"],
    ["FB-02", "分批装批", "同场所内按敏感性分两条流（敏感占用=出库通道/库区/充电区/冷库；非敏感占用=库顶机房/办公区/室外/专用间/食堂）；各流内按法规要求完成日升序、编号升序贪心装批；每批≤5项且批次每日施工人力峰值≤场所班组产能上限；批次工期=成员最长工期（并行作业）", "敏感占用黑out期停工，混装会拖垮非敏感项的可施工窗口；产能约束保证班组可负荷"],
    ["FB-03", "倒排里程碑", "批次验收节点M4=批次内最早法规要求完成日；M3自检完成=M4-2工作日；M2施工完成=M4-5工作日；M1物料到货=施工开始日-1工作日；采购下单=施工开始日-批次最长物料周期；M0方案审批完成=采购下单日-5工作日；项级验收节点=成员自身法规要求完成日", "法规时限是硬约束，所有节点必须由验收节点向前倒排得出"],
    ["FB-04", "施工窗口排程", "施工日=周一至周五工作日（法定节假日除外）夜间22:00-06:00；敏感批次黑out期（2026-10-20~11-15）不施工，非敏感批次可施工；同场所各批次施工日不得重叠；各批次按M2升序取不晚于M2的最晚可行窗口（倒排排程），窗口内有效施工日≥批次工期", "倒排排程让刚性期限优先占用窗口，弹性批次自动后移"],
    ["FB-05", "不停产约束", "全部作业夜间进行；占用出库通道/库区的批次施工期间该区域轮流封闭、至少保留一条疏散通道；电气类作业分区断电由物业配合、不停产；每班配消防值守与应急照明检查", "双11大促期间生产连续性优先于施工效率"],
    ["FB-06", "三维资源测算", "人力=Σ(每日施工人力×工期)人天；人工费=人天×工种日单价；物料=Σ材料明细金额，按批次合并一次到货；检测验收费=成员数×系统标准；第三方服务费=项级金额；分项小计×1.05管理费=批次费用；场所与全计划汇总", "人力/物料/费用三维口径统一，保证各表勾稽一致"],
    ["FB-07", "风险与缓释", "FL-01倒排冲突：M0早于基准日→审批应急通道压缩至3工作日+关键物料加急+分批到货；FL-02黑out跨越：敏感批次窗口跨保障期→大促期暂停+夜间值守+复工前检查；FL-03物料长周期：最长物料周期≥12工作日→提前锁价+备选供应商；FL-04节点集中：验收节点≤2026-11-30的批次≥3→复查预约提前+整改预留执行+检测资源包干；全部批次执行FB-05不停产措施", "风险前置识别，措施与风险一一对应"],
    ["FB-08", "验收输出", "交付《消防设施专项整改计划》：结论摘要/整改项与批次归属/批次排期与倒排里程碑/施工日明细/三维资源测算/风险与缓释/口径说明；所有计数与日期可由附件01~05按FB规则复算", "计划须可独立复算，作为安全委员会审批与实施跟踪依据"],
]
write_sheet(ws, "消防设施专项整改计划制定规则 FB-01~08", ["规则", "主题", "内容", "目的"], rules, [8, 14, 92, 50])
wb.save(os.path.join(ATT, "附件04_整改计划制定规则.xlsx"))

# ============ 附件05：费用测算基准 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "人工日单价"
rows = [[k, v, "元/人天", "夜间施工班组综合单价（含社保公积金与夜班补贴）"] for k, v in TRADE_RATE.items()]
rows.append(["合计", "-", "-", "按工种分别计价"])
write_sheet(ws, "施工人工日单价基准", ["工种", "日单价(元/人天)", "单位", "口径"], rows, [14, 16, 14, 56])
ws = wb.create_sheet("检测验收费")
rows = [[k, v, "元/项", "按整改项系统大类收取，含第三方检测机构上门检测费"] for k, v in INSPECT_FEE.items()]
write_sheet(ws, "消防设施检测验收费标准", ["系统大类", "检测验收费(元/项)", "单位", "口径"], rows, [14, 18, 10, 52])
ws = wb.create_sheet("第三方服务费")
rows = []
for it in sorted(ITEMS, key=lambda x: x["id"]):
    if it["third"] > 0:
        svc = {"F-02": "气体灭火剂充装与密封性检测", "F-08": "充电区消防设计咨询", "F-16": "充电区消防设计咨询",
               "F-17": "消防泵特种设备检验", "F-19": "喷淋改造第三方设计与检测代理", "F-23": "防火门年度复测",
               "F-24": "充电区消防设计咨询"}.get(it["id"], "第三方服务")
        rows.append([it["id"], SITES[it["site"]]["name"], svc, it["third"]])
write_sheet(ws, "第三方服务费项级金额", ["编号", "场所", "服务内容", "金额(元)"], rows, [8, 18, 40, 12])
ws = wb.create_sheet("管理费与参数")
write_sheet(ws, "费用测算参数", ["参数", "取值", "说明"], [
    ["管理费率", f"{MGMT_RATE*100:.0f}%", "整改计划管理费=分项小计(人工+材料+检测+第三方)×费率，按批次计提"],
    ["物料到货周期参考", "5~18个工作日", "各项物料最长周期见附件01，批次按最长周期倒排采购"],
    ["物料到货方式", "按批次合并一次到货", "施工开始日前1个工作日完成到货验收"],
    ["费用口径", "人工费+材料费+检测验收费+第三方服务费=分项小计；分项小计×1.05=批次费用", "场所/全计划费用=各批次费用之和"],
], [18, 30, 76])
wb.save(os.path.join(ATT, "附件05_费用测算基准.xlsx"))

# ============ 交付物：消防设施专项整改计划 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "结论摘要"
write_sheet(ws, "棉朵BloomBaby三仓消防设施专项整改计划——结论摘要", ["项目", "结果", "口径/依据"], [
    ["计划基准日", str(BASE_DATE), "FB-04"],
    ["整改范围", f"{TOTAL['item_count']}项（重大隐患9/较大隐患10/一般隐患5）", "FB-01"],
    ["批次划分", f"{TOTAL['batch_count']}个批次（华东3/华南4/华北5）", "FB-02敏感性分流装批"],
    ["计划总费用", money(TOTAL["total_cost"]), f"分项小计{money(TOTAL['sub_cost'])}×1.05管理费"],
    ["人力资源", f"{TOTAL['labor_days']:,.0f}人天，人工费{money(TOTAL['labor_cost'])}元", "FB-06"],
    ["物料资源", f"材料费{money(TOTAL['mat_cost'])}元，按批次合并到货", "FB-06"],
    ["关键节点", "第一批重大隐患验收2026-11-30；施工倒排自2026-10-12起", "FB-03"],
    ["倒排冲突", "4个批次M0早于基准日，启用审批应急通道", "FL-01"],
    ["黑out跨越", "3个敏感批次跨越双11保障期，分段施工", "FL-02"],
    ["不停产", "全部夜间施工，大促期仅库顶机房/办公区/室外/专用间作业", "FB-05"],
], [18, 62, 46])

ws = wb.create_sheet("整改项与批次归属")
headers = ["编号", "场所", "系统大类", "缺陷摘要", "缺陷等级", "法规要求完成日", "施工占用", "工期", "每日人力", "人力人天", "所属批次", "批次验收节点M4"]
rows = []
for it in sorted(ITEMS, key=lambda x: x["id"]):
    b = next(b for b in ALL_BATCHES if b["batch_id"] == it["batch"])
    rows.append([it["id"], SITES[it["site"]]["name"], it["sys"], it["name"], it["level"], str(it["dreg"]),
                 it["occ"], it["days"], it["crew"], it["person_days"], it["batch"], str(b["M4"])])
write_sheet(ws, "24项整改与批次归属", headers, rows, [8, 16, 10, 42, 10, 13, 10, 8, 9, 9, 10, 14])

ws = wb.create_sheet("批次排期与里程碑")
headers = ["批次", "场所", "敏感性", "成员项", "项数", "工期(施工日)", "人力峰值", "M4验收节点", "M3自检完成", "M2施工完成", "M1物料到货", "采购下单", "M0方案审批", "施工窗口", "有效施工日数", "施工日"]
rows = []
for b in ALL_BATCHES:
    wd_str = "、".join(str(d)[5:] for d in b["workdays"])
    rows.append([b["batch_id"], SITES[b["site"]]["name"], "敏感" if b["sensitive"] else "非敏感",
                 "、".join(b["items"]), b["item_count"], b["W"], b["peak_crew"],
                 str(b["M4"]), str(b["M3"]), str(b["M2"]), str(b["M1"]), str(b["order_date"]), str(b["M0"]),
                 f"{b['first_day']}~{b['last_day']}", len(b["workdays"]), wd_str])
write_sheet(ws, "12个批次倒排里程碑与施工窗口", headers, rows,
            [9, 16, 9, 24, 7, 12, 10, 12, 12, 12, 12, 12, 12, 22, 12, 60])

ws = wb.create_sheet("施工日明细")
rows = []
for b in ALL_BATCHES:
    for d in b["workdays"]:
        rows.append([b["batch_id"], SITES[b["site"]]["name"], str(d), "夜间22:00-06:00",
                     "停工(黑out)" if (b["sensitive"] and BLACKOUT_START <= d <= BLACKOUT_END) else "施工",
                     "、".join(b["items"])])
write_sheet(ws, "批次逐施工日明细", ["批次", "场所", "日期", "时段", "状态", "在施项"], rows, [9, 16, 12, 18, 12, 30])

ws = wb.create_sheet("三维资源测算")
headers = ["批次", "场所", "项数", "人力人天", "人工费(元)", "材料费(元)", "检测验收费(元)", "第三方服务费(元)", "分项小计(元)", "管理费(元)", "批次费用(元)"]
rows = []
for b in ALL_BATCHES:
    rows.append([b["batch_id"], SITES[b["site"]]["name"], b["item_count"], b["labor_days"],
                 b["labor_cost"], b["mat_cost"], b["inspect_cost"], b["third_cost"],
                 round(b["sub_cost"], 2), b["mgmt_cost"], b["total_cost"]])
for site in SITES:
    s = SITES[site]
    rows.append([f"{site}-合计", s["name"], len(s["batches"]) and sum(b["item_count"] for b in s["batches"]),
                 s["labor_days"], s["labor_cost"], s["mat_cost"], s["inspect_cost"], s["third_cost"],
                 round(s["sub_cost"], 2), s["mgmt_cost"], s["total_cost"]])
rows.append(["全计划合计", "-", TOTAL["item_count"], TOTAL["person_days"], TOTAL["labor_cost"],
             TOTAL["mat_cost"], TOTAL["inspect_cost"], TOTAL["third_cost"],
             TOTAL["sub_cost"], TOTAL["mgmt_cost"], TOTAL["total_cost"]])
write_sheet(ws, "人力/物料/费用三维资源测算", headers, rows,
            [9, 18, 7, 10, 12, 12, 14, 14, 14, 11, 13])

ws = wb.create_sheet("风险与缓释")
rows = []
for b in ALL_BATCHES:
    for code, kind, desc, measure in b["risks"]:
        rows.append([b["batch_id"], SITES[b["site"]]["name"], "、".join(b["items"]), code, kind, desc, measure])
write_sheet(ws, "批次风险识别与缓释措施（FB-07）", ["批次", "场所", "成员项", "风险码", "风险类型", "风险描述", "缓释措施"], rows,
            [9, 16, 22, 8, 12, 60, 52])

ws = wb.create_sheet("口径说明")
write_sheet(ws, "计划口径与复算说明", ["项目", "口径"], [
    ["整改范围", "24项缺陷整改项全部纳入（FB-01），无豁免"],
    ["分批装批", "同场所按敏感占用分两条流，期限升序贪心装批；每批≤5项且人力峰值≤产能上限（FB-02）"],
    ["倒排里程碑", "M4=批次内最早法规要求完成日；M3=M4-2工作日；M2=M4-5工作日；M1=施工开始-1工作日；下单=施工开始-最长物料周期；M0=下单-5工作日（FB-03）"],
    ["施工窗口", "施工日=周一至周五工作日夜间；敏感批次黑out期(10-20~11-15)停工；同场所施工日不重叠；按M2升序取最晚可行窗口（FB-04）"],
    ["不停产", "全部夜间施工；通道/库区轮流封闭保留一条疏散通道；电气分区断电不停产；每班消防值守（FB-05）"],
    ["费用口径", "人工费=人天×工种日单价；材料费=明细金额；检测费=项数×系统标准；第三方费=项级金额；管理费=分项小计×5%（FB-06）"],
    ["勾稽关系", "批次费用=Σ成员分项小计×1.05；场所费用=Σ批次费用；全计划=Σ场所费用；各表计数与金额一致"],
], [18, 96])
wb.save(os.path.join(DEL, "棉朵BloomBaby三仓消防设施专项整改计划.xlsx"))

# ============ stats.json ============
stats = {
    "tid": TID,
    "scene": "棉朵BloomBaby华东/华南/华北三仓消防设施专项整改：法规时限倒排+分批施工不停产+三维费用测算",
    "baseline": str(BASE_DATE),
    "blackout": {"start": str(BLACKOUT_START), "end": str(BLACKOUT_END)},
    "items": {
        "total": TOTAL["item_count"],
        "by_level": {lv: sum(1 for i in ITEMS if i["level"] == lv) for lv in ["重大隐患", "较大隐患", "一般隐患"]},
        "by_site": {s: sum(1 for i in ITEMS if i["site"] == s) for s in SITES},
        "sensitive_items": sum(1 for i in ITEMS if i["sensitive"]),
    },
    "batches": {
        "total": TOTAL["batch_count"],
        "by_site": {s: len(SITES[s]["batches"]) for s in SITES},
        "detail": {b["batch_id"]: {
            "site": b["site"], "sensitive": b["sensitive"], "items": b["items"],
            "W": b["W"], "peak_crew": b["peak_crew"], "M4": str(b["M4"]), "M3": str(b["M3"]),
            "M2": str(b["M2"]), "M1": str(b["M1"]), "order": str(b["order_date"]), "M0": str(b["M0"]),
            "first_day": str(b["first_day"]), "last_day": str(b["last_day"]),
            "workdays": [str(d) for d in b["workdays"]],
            "labor_days": b["labor_days"], "total_cost": b["total_cost"],
            "risks": [r[0] for r in b["risks"]],
        } for b in ALL_BATCHES},
    },
    "resources": {
        "person_days": TOTAL["person_days"],
        "labor_cost": TOTAL["labor_cost"],
        "mat_cost": TOTAL["mat_cost"],
        "inspect_cost": TOTAL["inspect_cost"],
        "third_cost": TOTAL["third_cost"],
        "sub_cost": TOTAL["sub_cost"],
        "mgmt_cost": TOTAL["mgmt_cost"],
        "total_cost": TOTAL["total_cost"],
        "by_site": {s: {"person_days": SITES[s]["labor_days"], "labor_cost": SITES[s]["labor_cost"],
                        "mat_cost": SITES[s]["mat_cost"], "inspect_cost": SITES[s]["inspect_cost"],
                        "third_cost": SITES[s]["third_cost"], "sub_cost": SITES[s]["sub_cost"],
                        "mgmt_cost": SITES[s]["mgmt_cost"], "total_cost": SITES[s]["total_cost"]} for s in SITES},
    },
    "risk_summary": {
        "FL-01": [b["batch_id"] for b in ALL_BATCHES if any(r[0] == "FL-01" for r in b["risks"])],
        "FL-02": [b["batch_id"] for b in ALL_BATCHES if any(r[0] == "FL-02" for r in b["risks"])],
        "FL-03": [b["batch_id"] for b in ALL_BATCHES if any(r[0] == "FL-03" for r in b["risks"])],
        "FL-04": [b["batch_id"] for b in ALL_BATCHES if any(r[0] == "FL-04" for r in b["risks"])],
    },
    "consistency": {
        "batches_cover_all_items": sorted(i["id"] for b in ALL_BATCHES for i in ITEMS if i["id"] in b["items"]) == sorted(i["id"] for i in ITEMS),
        "site_cost_sum": round(sum(SITES[s]["total_cost"] for s in SITES), 2) == TOTAL["total_cost"],
        "batch_cost_sum": round(sum(b["total_cost"] for b in ALL_BATCHES), 2) == TOTAL["total_cost"],
        "mgmt_rate": MGMT_RATE,
    },
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print(f"{TID}: items={TOTAL['item_count']} batches={TOTAL['batch_count']} "
      f"person_days={TOTAL['person_days']} total_cost={TOTAL['total_cost']:,.2f}")
for b in ALL_BATCHES:
    flags = ",".join(r[0] for r in b["risks"])
    print(f"  {b['batch_id']:7s} {SITES[b['site']]['name'][:6]} W={b['W']} "
          f"M4={b['M4']} M2={b['M2']} win={b['first_day']}~{b['last_day']}({len(b['workdays'])}d) "
          f"cost={b['total_cost']:,.0f} risks={flags}")
