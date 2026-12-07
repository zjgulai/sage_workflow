# -*- coding: utf-8 -*-
"""任务4 deliverable：违规整改状态跟踪报告.xlsx"""
import json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

D = json.load(open("/Users/pray/project/xpert/answers/7705057207797092122/tmp/rectify_derived.json"))
OUT = "/Users/pray/project/xpert/answers/7705057207797092122/deliverables/违规整改状态跟踪报告.xlsx"
bold = Font(bold=True); fill = PatternFill("solid", fgColor="D9E1F2")
RED = PatternFill("solid", fgColor="FCE4E4")

wb = Workbook()
# Sheet1 跟踪总览
ws = wb.active; ws.title = "跟踪总览"
ws.append(["朵芽母婴跨境平台 Dooya · 违规整改状态跟踪报告"])
ws.append(["跟踪基准日", "2025-11-01", "整改通知总数", 45, "规则依据", "TR-2025-10 / GV-2025-10"])
ws.append([])
ws.append(["一、状态分布（分母=45件整改通知）"]); ws.append(["状态", "件数", "占比"])
for c in ws[5]: c.font = bold; c.fill = fill
order = ["已通过","待复查","驳回","逾期未提交","期限内未提交","逾期提交待复查"]
for k in order:
    n = D["counts"].get(k, 0)
    ws.append([k, n, f"{n/45*100:.1f}%"])
ws.append([])
ws.append(["二、逾期与升级关键指标"])
ws.append(["指标", "数值", "口径"])
for c in ws[ws.max_row]: c.font = bold; c.fill = fill
od_cases = [n for n in D["notices"] if n["overdue_days"] > 0]
od_unsub = [n for n in D["notices"] if n["status"] == "逾期未提交"]
l2 = [n for n in od_unsub if n["overdue_days"] >= 7]
pen_cases = [n for n in D["notices"] if n["status"] in ("逾期未提交","逾期提交待复查") or (n["status"]=="驳回" and n["overdue_days"]>0)]
ws.append(["存在逾期记录的案件", len(od_cases), "逾期天数>0，含逾期未提交/逾期提交/驳回逾期"])
ws.append(["逾期未提交整改", len(od_unsub), "台账状态=逾期未提交"])
ws.append(["升级L2下架（TR-02逾期≥7日）", len(l2), "逾期未提交且逾期天数≥7"])
ws.append(["扣6分案件数", len(pen_cases), "逾期未提交+逾期提交+驳回逾期"])
ws.append(["扣分合计", D["penalty_points"], f"{len(pen_cases)}件×6分（TR-02/TR-03）"])
ws.append(["同类复发未结案", len(D["recurrence"]), "近12个月同类违规≥2次含本案（TR-04）"])
ws.append(["冻结预警商家", len(D["freeze_warn"]), "当前积分≥40且存在逾期案件（TR-05）"])
ws.append([])
ws.append(["三、冻结预警名单（TR-05，报合规总监确认）"])
ws.append(["商家ID", "商家名称", "当前违规积分"])
for c in ws[ws.max_row]: c.font = bold; c.fill = fill
for f in D["freeze_warn"]:
    ws.append([f["mid"], f["name"], f["points"]]); ws.cell(ws.max_row, 3).fill = RED

# Sheet2 逾期与升级清单
ws2 = wb.create_sheet("逾期与升级清单")
ws2.append(["通知号", "商家ID", "商家名称", "违规类型", "通知日期", "整改期限", "逾期天数", "当前状态", "处置建议"])
for c in ws2[1]: c.font = bold; c.fill = fill
esc_map = {e["nid"]: e["esc"] for e in D["escalations"]}
for n in sorted(od_cases, key=lambda x: -x["overdue_days"]):
    ws2.append([n["nid"], n["mid"], n["mname"], f"{n['vt']}", n["issue"], n["ddl"], n["overdue_days"], n["status"], esc_map.get(n["nid"], "")])
    if n["overdue_days"] >= 7: ws2.cell(ws2.max_row, 7).fill = RED

# Sheet3 复发风险与处置建议
ws3 = wb.create_sheet("复发风险与处置建议")
ws3.append(["通知号", "商家ID", "商家名称", "违规类型", "当前状态", "历史同类次数", "逾期天数", "处置建议"])
for c in ws3[1]: c.font = bold; c.fill = fill
for n in D["notices"]:
    if n["nid"] in D["recurrence"]:
        ws3.append([n["nid"], n["mid"], n["mname"], n["vt"], n["status"], n["hist_same"], n["overdue_days"], esc_map.get(n["nid"], "同类复发升档（TR-04）")])

# Sheet4 跟踪行动建议
ws4 = wb.create_sheet("跟踪行动建议")
ws4.append(["类别", "数量", "行动建议", "责任人/时限"])
for c in ws4[1]: c.font = bold; c.fill = fill
rows4 = [
 ["升级L2下架审批", len(l2), "按GV-2025-10提交L2处置审批（含扣分与下架执行）", "治理运营专员，3个工作日内"],
 ["扣6分+催告", len(pen_cases) - len(l2), "系统自动扣分并发送催告通知，跟踪二次提交", "系统自动+专员复核，持续跟踪"],
 ["冻结预警", len(D["freeze_warn"]), "报合规总监确认后冻结商家预警", "合规总监，48小时内"],
 ["复查队列督办", 5, "待复查4件+逾期提交1件，5个工作日内出具复查结论（TR-06）", "审核组长督办"],
 ["期限内监测", 6, "整改期内每日自动巡检，临期前3日提醒商家", "系统自动+专员临期提醒"],
 ["同类复发升档", len(D["recurrence"]), "未结案复发案件处置建议升档一级，优先复核", "治理运营专员，本周内"],
]
for r in rows4: ws4.append(r)

wb.save(OUT)
print("saved", OUT)
for s in wb.sheetnames: print(s, wb[s].max_row, "x", wb[s].max_column)
