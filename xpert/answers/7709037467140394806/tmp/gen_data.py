#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037467140394806 公司战略与年度规划工作流 > 提交公司战略审批（P1，meta_hit=true）
场景：棉朵BloomBaby 2026年度战略执行中期评估（基准日2026-06-30）后的预算追加/调整方案报批——
变更类审批门禁差异（VB-01~VB-06，区别于新批口径）+ 追加金额分级路由（净追加占比L1/L2/L3）+
材料补正与退回重报判例（V-04补正闭环、CJ-2026-001/002历史判例）+ 会签路由判定 + 年内累计变更额度。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。所有关键数字均由明细重算。
金额单位：万元。
"""
import json
import os
import sys

import openpyxl

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import style_header, autowidth, wrap_all  # noqa: E402

TID = "7709037467140394806"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

# ============ 一、基础常量 ============
ORIG_DOC = "SJ-2025-119"          # 2026年度公司战略计划原审批文号
WRONG_DOC = "SJ-2025-118"         # 报送稿误写文号（实为2025年度经营预算批复）
ORIG_BUDGET = 4800.00             # 原批准战略专项预算总盘（万元）
CHANGE_ID = "CJ-2026-003"
MID_REVIEW_DATE = "2026-06-30"
FIRST_SUBMIT = "2026-07-10"
RESUBMIT = "2026-07-17"

# ============ 二、变更明细（权威数据，附件03） ============
ADD_ITEMS = [
    {"id": "CJ-A1", "name": "纸尿裤抖音渠道加码投放", "subject": "渠道投放与内容营销",
     "amount": 540.00, "q3": 270.00, "q4": 270.00,
     "basis": "中期评估：纸尿裤抖音信息流测试举措（CJ-2026-001）执行率78.4%未达标，GMV缺口需追加投放"},
    {"id": "CJ-A2", "name": "跨境冷链履约中心升级", "subject": "供应链与履约",
     "amount": 260.00, "q3": 130.00, "q4": 130.00,
     "basis": "中期评估：跨境冷链履约时效举措执行率72.6%，履约时效不达标需升级冷链设施"},
    {"id": "CJ-A3", "name": "线下门店数字化改造二期", "subject": "门店运营与数字化",
     "amount": 280.00, "q3": 140.00, "q4": 140.00,
     "basis": "中期评估：门店数字化改造一期执行率65.3%，二期改造测算回收期14个月"},
]
CUT_ITEMS = [
    {"id": "CJ-R1", "name": "快手渠道低效投放收缩", "subject": "渠道投放与内容营销",
     "amount": 270.00, "q3": 135.00, "q4": 135.00,
     "basis": "中期评估：快手渠道投放执行率58.9%、ROI为负，收缩预算"},
    {"id": "CJ-R2", "name": "玩具品类线下端架陈列削减", "subject": "门店运营与数字化",
     "amount": 150.00, "q3": 75.00, "q4": 75.00,
     "basis": "中期评估：玩具线下端架陈列执行率61.2%，坪效低于电商均值"},
]
# 报送稿错误：CJ-A3 报送为 460.00（明细 280.00），差 +180.00
REPORT_A3 = 460.00

ADD_TOTAL = sum(i["amount"] for i in ADD_ITEMS)          # 1,080.00
CUT_TOTAL = sum(i["amount"] for i in CUT_ITEMS)          # 420.00
Q3_ADD = sum(i["q3"] for i in ADD_ITEMS)                 # 540.00
Q4_ADD = sum(i["q4"] for i in ADD_ITEMS)                 # 540.00
Q3_CUT = sum(i["q3"] for i in CUT_ITEMS)                 # 210.00
Q4_CUT = sum(i["q4"] for i in CUT_ITEMS)                 # 210.00
NET_ADD = ADD_TOTAL - CUT_TOTAL                          # 660.00
NET_PCT = NET_ADD / ORIG_BUDGET * 100                    # 13.75%
Q3_NET = Q3_ADD - Q3_CUT                                 # 330.00
Q4_NET = Q4_ADD - Q4_CUT                                 # 330.00
assert abs(Q3_NET + Q4_NET - NET_ADD) < 1e-9
assert abs(Q3_ADD + Q4_ADD - ADD_TOTAL) < 1e-9
assert abs(Q3_CUT + Q4_CUT - CUT_TOTAL) < 1e-9

# 报送稿（错误值，由报送分项推导，保持内部自洽）
REPORT_ADD_TOTAL = sum([i["amount"] for i in ADD_ITEMS[:2]] + [REPORT_A3])  # 1,260.00
REPORT_NET_ADD = REPORT_ADD_TOTAL - CUT_TOTAL                               # 840.00
REPORT_NET_PCT = REPORT_NET_ADD / ORIG_BUDGET * 100                         # 17.50%
assert abs(REPORT_NET_PCT - 17.5) < 1e-9
DIFF = REPORT_ADD_TOTAL - ADD_TOTAL  # +180.00

# ============ 三、分级路由规则（附件04） ============
# 净追加占原批准总盘比例分级
TIER_L1_MAX = 0.05   # ≤5%
TIER_L2_MAX = 0.15   # >5% 且 ≤15%
L1_LIMIT = ORIG_BUDGET * TIER_L1_MAX   # 240.00万
L2_LIMIT = ORIG_BUDGET * TIER_L2_MAX   # 720.00万
ABS_SINGLE_LIMIT = 1000.00             # 单笔净追加≥1,000万升L3
CUM_CAP_PCT = 0.20                     # 年内累计净追加≤原盘子20%
CUM_CAP = ORIG_BUDGET * CUM_CAP_PCT     # 960.00万
CUM_WARN_PCT = 0.18                    # 累计占比>18%预警

def tier_of(net):
    if net <= L1_LIMIT:
        return "L1"
    if net <= L2_LIMIT:
        return "L2"
    return "L3"

AUTH_TIER = tier_of(NET_ADD)           # L2
PRIOR_CHANGES = [
    {"id": "CJ-2026-001", "date": "2026-03-15", "name": "纸尿裤抖音信息流测试追加",
     "net": 180.00, "tier": "L1", "result": "一次通过"},
    {"id": "CJ-2026-002", "date": "2026-05-20", "name": "会员体系升级预算调整",
     "net": 90.00, "tier": "L1", "result": "首报缺影响分析退回→补正通过"},
]
PRIOR_SUM = sum(c["net"] for c in PRIOR_CHANGES)          # 270.00
CUM_NET = PRIOR_SUM + NET_ADD                              # 930.00
CUM_PCT = CUM_NET / ORIG_BUDGET * 100                     # 19.375%
CUM_MARGIN = CUM_CAP - CUM_NET                            # 30.00
assert abs(CUM_NET - 930.00) < 1e-9 and abs(CUM_MARGIN - 30.00) < 1e-9
assert tier_of(PRIOR_CHANGES[0]["net"]) == "L1" and tier_of(PRIOR_CHANGES[1]["net"]) == "L1"

# ============ 四、原预算基线（附件02） ============
BUDGET_BASE = [
    ("渠道投放与内容营销", 1920.00, "40.0%"),
    ("产品研发与新品", 960.00, "20.0%"),
    ("供应链与履约", 720.00, "15.0%"),
    ("门店运营与数字化", 600.00, "12.5%"),
    ("人力与组织", 360.00, "7.5%"),
    ("战略机动金", 240.00, "5.0%"),
]
assert abs(sum(b[1] for b in BUDGET_BASE) - ORIG_BUDGET) < 1e-9
RESERVE_AVAILABLE = 240.00   # 机动金结余可动用（2026H1未动用）
OPS_SURPLUS = 420.00         # 经营性现金流结余补充
FUND_SOURCES = RESERVE_AVAILABLE + OPS_SURPLUS            # 660.00
assert abs(FUND_SOURCES - NET_ADD) < 1e-9

# ============ 五、中期执行评估（附件03） ============
EXEC_ITEMS = [
    ("M1", "纸尿裤天猫深耕", 96.2, "按计划推进"),
    ("M2", "纸尿裤抖音信息流加码（CJ-2026-001已批测试）", 78.4, "投放不足致GMV缺口，触发本次CJ-A1追加"),
    ("M3", "奶粉会员复购体系（CJ-2026-002）", 91.5, "基本达标"),
    ("M4", "跨境冷链履约时效", 72.6, "履约时效不达标，触发本次CJ-A2追加"),
    ("M5", "门店数字化改造一期", 65.3, "一期进度滞后，触发本次CJ-A3二期追加"),
    ("M6", "快手渠道投放", 58.9, "ROI为负，触发本次CJ-R1回收"),
    ("M7", "玩具品类线下端架陈列", 61.2, "坪效低于电商均值，触发本次CJ-R2回收"),
    ("M8", "自营供应链降本增效", 84.1, "基本达标"),
]
EXEC_AVG = sum(e[2] for e in EXEC_ITEMS) / len(EXEC_ITEMS)   # 76.025
H1_GMV_RATE = 94.6
H1_GROSS_RATE = 47.2

# ============ 六、材料清单与补正记录（附件01/05） ============
MATERIALS = [
    ("V-01", "变更申请表", "申请编号/变更类型/原审批文号/变更事项摘要", "已报送", "—"),
    ("V-02", "战略执行中期评估报告", "2026H1执行评估（基准日2026-06-30）", "已报送", "—"),
    ("V-03", "原年度战略预算批复及基线明细", "SJ-2025-119批复+分科目基线4,800万", "已报送", "—"),
    ("V-04", "追加预算测算底稿", "分举措分季度拆分+测算依据索引", "已报送", "补正：首报缺Q3/Q4分季度拆分及测算依据索引→退回→补正报送"),
    ("V-05", "预算调整对比表", "变更前/变更后分科目对比", "已报送", "—"),
    ("V-06", "影响分析与风险评估", "财务/业务/合规影响分析", "已报送", "—"),
    ("V-07", "会签意见汇总", "战略委/财务委/责任部门/风控委签署", "已报送", "—"),
    ("V-08", "历次变更记录查询回执", "年内变更台账查询结果", "已报送", "—"),
]

# ============ 七、风险登记（附件05） ============
RISKS = [
    ("R-01", "抖音加码投放ROI不及预期", "中", "商品中心", "分阶段考核投放ROI", "连续2月ROI<1:3触发复核"),
    ("R-02", "跨境冷链升级延期影响履约时效", "高", "海外运营中心", "里程碑验收+分批上线", "冷库改造逾期>30天触发"),
    ("R-03", "门店改造施工扰客与停业", "中", "门店运营中心", "分区域错峰施工", "单店停业>3天触发调整"),
    ("R-04", "回收项执行不到位形成预算沉淀", "中", "财务部", "月度执行监控", "季度执行率<70%触发追缴"),
    ("R-05", "累计变更额度余量不足影响后续调整", "低", "战略委员会", "额度预警机制", "累计占比>18%触发预警"),
    ("R-06", "分季度投放节奏错配", "中", "商品中心", "投放排期表+月度复盘", "Q3投放超计划20%触发"),
]

# ============ 八、门禁规则与路由（附件04） ============
GATES = [
    ("VB-01", "变更适用性", "申请属已批战略计划内预算追加/结构调整；引用原审批文号且台账可检索；新增战略举措不得走变更通道"),
    ("VB-02", "变更材料完整性与补正闭环", "8项变更材料V-01~V-08齐备；退回补正项已补齐"),
    ("VB-03", "追加金额口径", "净追加=追加合计−调整回收合计；报送值与权威明细一致"),
    ("VB-04", "分级路由判定", "按净追加÷原批准总盘分级；报送路径与权威口径一致"),
    ("VB-05", "风险登记完整性", "≥6条风险均含风险等级/责任部门/缓释措施/触发条件"),
    ("VB-06", "会签齐备与累计变更额度", "会签部门齐备；年内累计净追加≤原盘子20%"),
]
ROUTING_TIERS = [
    ("L1", f"净追加≤{L1_LIMIT:.0f}万（≤5%）", "战略委员会审批，董事会办公室备案",
     "战略委员会+责任部门", "战略委员会"),
    ("L2", f"{L1_LIMIT:.0f}万<净追加≤{L2_LIMIT:.0f}万（>5%且≤15%）",
     "战略委员会+财务委员会会签→董事会战略委员会终审",
     "战略委员会+财务委员会+CFO+风控委员会+责任部门", "董事会战略委员会"),
    ("L3", f"净追加>{L2_LIMIT:.0f}万（>15%）或单笔净追加≥{ABS_SINGLE_LIMIT:.0f}万",
     "董事会全会", "高管会全体会签", "董事会全会"),
]

# ============ 九、报送摘要（附件05，含错误值） ============
REPORT_SUMMARY = [
    ("申请编号", CHANGE_ID),
    ("变更类型", "预算追加与结构调整（变更类）"),
    ("原审批文号", WRONG_DOC),
    ("原批准战略专项预算总盘（万元）", f"{ORIG_BUDGET:.2f}"),
    ("追加金额合计（万元）", f"{REPORT_ADD_TOTAL:.2f}"),
    ("调整回收合计（万元）", f"{CUT_TOTAL:.2f}"),
    ("净追加金额（万元）", f"{REPORT_NET_ADD:.2f}"),
    ("净追加占原批准总盘比例", f"{REPORT_NET_PCT:.2f}%"),
    ("报送声明审批路径", "净追加占比17.50%>15%，按L3档报董事会全会"),
    ("报送时间", f"{FIRST_SUBMIT}首报退回→{RESUBMIT}补正报送（受理审查）"),
]

# ============ write_sheet helper ============
def write_sheet(ws, title, headers, rows, widths, notes=None):
    r = 1
    ws.cell(r, 1, title).font = openpyxl.styles.Font(bold=True, size=12)
    r += 1
    if notes:
        for n_ in notes:
            ws.cell(r, 1, n_).font = openpyxl.styles.Font(italic=True, size=9, color="555555")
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

def wan(v):
    return f"{v:,.2f}"

# ============ 十、附件01 变更材料清单与补正节点要求 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "变更材料清单"
rows = [[m[0], m[1], m[2], m[3], m[4]] for m in MATERIALS]
rows.append(["合计", "8项变更材料", "—", "全部报送", "V-04有补正记录"])
write_sheet(ws, "变更类审批必需材料清单（V-01~V-08）",
    ["编号", "材料名称", "核心内容要求", "报送状态", "补正记录"], rows,
    [8, 26, 52, 10, 56],
    notes=["变更类材料清单与新批战略审批口径不同：须含原审批文号引用、变更前后对比、中期评估依据与测算底稿。"])
ws = wb.create_sheet("补正节点要求")
write_sheet(ws, "审批节点与补正规则", ["节点", "内容", "说明"], [
    ["N-01 受理审查", "核对申请编号/变更类型/原审批文号有效性", "原文号须在历次变更台账可检索"],
    ["N-02 形式审查", "8项变更材料齐备性核验", "缺项即退回，不进入实质审查"],
    ["N-03 补正", "退回材料限期补正后重新报送", "本次V-04于2026-07-10首报退回、2026-07-17补正报送"],
    ["N-04 分级判定", "按净追加÷原批准总盘判定L1/L2/L3档位", "分级基数为净追加口径，非追加总额"],
    ["N-05 会签", "按档位会签矩阵收集会签意见", "L2档须财务委员会+CFO+风控委员会"],
    ["N-06 终审", "按档位终审层级批复", "L2档终审=董事会战略委员会"],
], [16, 60, 56])
ws = wb.create_sheet("变更类与新批类口径差异")
write_sheet(ws, "变更类审批与新批战略审批口径差异对照", ["维度", "新批战略审批", "变更类预算审批（本通道）"], [
    ["适用范围", "年度战略计划首次报批", "已批计划内预算追加/结构调整"],
    ["材料清单", "新批战略材料清单", "V-01~V-08变更材料（含原批复引用/变更前后对比/测算底稿）"],
    ["基线要求", "无（首次报批）", "须引用原审批文号+原批准总盘基线"],
    ["分级基数", "按方案投资额/战略层级", "按净追加÷原批准总盘比例（L1/L2/L3）"],
    ["累计约束", "无", "年内累计净追加≤原盘子20%"],
    ["会签与终审", "按年度战略层级定", "L1战略委/L2战略委+财务委→董战委/L3董事会全会"],
], [14, 30, 66])
wb.save(os.path.join(ATT, "附件01_变更材料清单与补正节点要求.xlsx"))

# ============ 十一、附件02 战略目标与原预算基线 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "战略目标与中期评估节点"
write_sheet(ws, "2026年度战略目标与中期评估节点", ["项目", "数值/日期", "说明"], [
    ["原审批文号", ORIG_DOC, "2025-11-20董事会批准2026年度公司战略计划"],
    ["中期评估基准日", MID_REVIEW_DATE, "覆盖2026H1战略执行评估"],
    ["2026H1 GMV完成率", f"{H1_GMV_RATE}%", "中期评估关键指标"],
    ["2026H1毛利率", f"{H1_GROSS_RATE}%", "中期评估关键指标"],
    ["战略举措平均执行率", f"{EXEC_AVG:.1f}%", "8个战略举措执行率均值"],
    ["本次变更申请编号", CHANGE_ID, "《2026年度战略预算追加与调整方案》"],
    ["首报/补正报送", f"{FIRST_SUBMIT}首报退回→{RESUBMIT}补正报送", "V-04补正闭环"],
], [22, 40, 60])
ws = wb.create_sheet("原预算基线")
rows = [[b[0], wan(b[1]), b[2], f"{b[1]/ORIG_BUDGET*100:.2f}%"] for b in BUDGET_BASE]
rows.append(["合计", wan(ORIG_BUDGET), "100.0%", "100.00%"])
write_sheet(ws, "原批准战略专项预算基线（分科目，万元）",
    ["预算科目", "金额（万元）", "占比", "复核占比"], rows,
    [24, 14, 10, 10],
    notes=["原盘子4,800.00万元为变更分级与累计额度的唯一基数；战略机动金科目240.00万元本次变更前结余可动用。"])
ws = wb.create_sheet("变更额度参数")
write_sheet(ws, "变更审批额度参数（附件04规则引用值）", ["参数", "数值", "说明"], [
    ["L1档上限", f"{L1_LIMIT:.2f}万（净追加≤5%）", "战略委员会审批，董事会办公室备案"],
    ["L2档区间", f"{L1_LIMIT:.2f}万<净追加≤{L2_LIMIT:.2f}万（>5%且≤15%）", "战略委+财务委会签→董事会战略委员会终审"],
    ["L3档条件", f"净追加>{L2_LIMIT:.2f}万或单笔净追加≥{ABS_SINGLE_LIMIT:.0f}万", "董事会全会"],
    ["累计变更上限", f"{CUM_CAP:.2f}万（20%×{ORIG_BUDGET:.0f}万）", "年内累计净追加上限"],
    ["累计预警线", f"{ORIG_BUDGET*CUM_WARN_PCT:.2f}万（18%）", "累计占比>18%触发额度预警"],
], [20, 44, 66])
wb.save(os.path.join(ATT, "附件02_战略目标与原预算基线.xlsx"))

# ============ 十二、附件03 变更测算与中期评估明细（权威数据源） ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "追加调整明细"
rows = []
for i in ADD_ITEMS:
    rows.append([i["id"], i["name"], "追加", i["subject"], wan(i["amount"]), wan(i["q3"]), wan(i["q4"]), i["basis"]])
for i in CUT_ITEMS:
    rows.append([i["id"], i["name"], "回收", i["subject"], wan(i["amount"]), wan(i["q3"]), wan(i["q4"]), i["basis"]])
rows.append(["合计", "追加合计", "—", "—", wan(ADD_TOTAL), wan(Q3_ADD), wan(Q4_ADD), "—"])
rows.append(["合计", "回收合计", "—", "—", wan(CUT_TOTAL), wan(Q3_CUT), wan(Q4_CUT), "—"])
rows.append(["合计", "净追加", "—", "—", wan(NET_ADD), wan(Q3_NET), wan(Q4_NET), f"占原盘子{NET_PCT:.2f}%"])
write_sheet(ws, "变更追加/调整明细（权威数据，万元）",
    ["编号", "举措名称", "方向", "预算科目", "金额（万元）", "2026Q3", "2026Q4", "测算依据"], rows,
    [10, 30, 8, 18, 12, 10, 10, 60],
    notes=["追加=正向新增预算；回收=从低效举措释放预算；净追加=追加合计−回收合计，为分级路由唯一基数。"])
ws = wb.create_sheet("中期执行评估")
rows = [[e[0], e[1], f"{e[2]:.1f}%", e[3]] for e in EXEC_ITEMS]
rows.append(["合计", "8个战略举措平均执行率", f"{EXEC_AVG:.1f}%", "—"])
write_sheet(ws, "2026H1战略执行中期评估（基准日2026-06-30）",
    ["编号", "战略举措", "执行率", "评估结论/处置"], rows,
    [8, 40, 10, 60])
ws = wb.create_sheet("历次变更台账")
rows = [
    [ORIG_DOC, "2026年度公司战略计划", "2025-11-20", "董事会", f"{ORIG_BUDGET:.2f}", "原批准总盘基线"],
    [WRONG_DOC, "2025年度经营预算批复", "2025-11-08", "董事会", "—", "非战略计划文号（报送稿误引）"],
]
for c in PRIOR_CHANGES:
    rows.append([c["id"], c["name"], c["date"], "战略委员会", wan(c["net"]), f"净追加{wan(c['net'])}万，{c['tier']}档，{c['result']}"])
rows.append([CHANGE_ID, "2026年度战略预算追加与调整方案", "2026-07-17", "待审", wan(NET_ADD), f"净追加{wan(NET_ADD)}万，权威口径{NET_PCT:.2f}%→{AUTH_TIER}档"])
write_sheet(ws, "历次变更与原审批台账", ["文号/编号", "事项", "日期", "审批层级", "净追加（万元）", "备注"], rows,
    [14, 40, 12, 12, 14, 60],
    notes=["累计变更额度=年内各变更净追加之和；本次为年内首个L2档变更。"])
ws = wb.create_sheet("资金覆盖测算")
write_sheet(ws, "净追加资金覆盖测算（万元）", ["项目", "金额（万元）", "说明"], [
    ["净追加资金需求", wan(NET_ADD), "追加合计1,080.00−回收合计420.00"],
    ["来源1：战略机动金结余可动用", wan(RESERVE_AVAILABLE), "机动金科目结余（2026H1未动用）"],
    ["来源2：经营性现金流结余", wan(OPS_SURPLUS), "2026H1经营结余分配"],
    ["来源合计", wan(FUND_SOURCES), "—"],
    ["资金缺口", "0.00", "来源合计=需求，闭合"],
], [34, 14, 60])
wb.save(os.path.join(ATT, "附件03_变更测算与中期评估明细.xlsx"))

# ============ 十三、附件04 变更审批门禁与分级路由 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "门禁规则"
rows = [[g[0], g[1], g[2]] for g in GATES]
write_sheet(ws, "变更类审批门禁 VB-01~VB-06", ["门禁", "名称", "判定规则"], rows,
    [10, 30, 90],
    notes=["变更类门禁与新批战略审批门禁不同：以原审批文号+原批准总盘为基线，分级基数为净追加口径。"])
ws = wb.create_sheet("分级路由阈值")
rows = [[t[0], t[1], t[2], t[3], t[4]] for t in ROUTING_TIERS]
write_sheet(ws, "追加金额分级路由（净追加÷原批准总盘4,800万）",
    ["档位", "净追加条件", "审批路径", "会签要求", "终审层级"], rows,
    [8, 40, 44, 52, 16])
ws = wb.create_sheet("会签矩阵")
write_sheet(ws, "分级会签矩阵", ["事项", "会签部门", "说明"], [
    ["变更申请与追加测算", "战略委员会+财务BP", "变更必要性与测算口径"],
    ["预算调整与回收", "CFO+财务部", "L2/L3档强制"],
    ["渠道投放类（CJ-A1/CJ-R1）", "商品中心+渠道运营中心", "抖音/快手投放调整"],
    ["跨境履约类（CJ-A2）", "海外运营中心+供应链中心", "冷链升级"],
    ["门店数字化类（CJ-A3/CJ-R2）", "门店运营中心", "门店改造与陈列调整"],
    ["风险与影响评估", "风控委员会", "L2/L3档会签"],
    ["终审", "按档位：L1战略委员会/L2董事会战略委员会/L3董事会全会", "—"],
], [30, 52, 50])
ws = wb.create_sheet("累计变更额度")
write_sheet(ws, "年内累计变更额度规则", ["规则", "内容"], [
    ["累计口径", "同一财年内全部变更申请净追加额之和"],
    ["上限", f"累计净追加≤原批准战略预算总盘20%（{CUM_CAP:.2f}万）"],
    ["预警", f"累计占比>18%（>{ORIG_BUDGET*CUM_WARN_PCT:.2f}万）触发额度预警"],
    ["本次核验", f"CJ-2026-001(180万)+CJ-2026-002(90万)+本次({NET_ADD:.2f}万)=930.00万≤960.00万，余量30.00万、占比19.375%"],
], [16, 110])
wb.save(os.path.join(ATT, "附件04_变更审批门禁与分级路由.xlsx"))

# ============ 十四、附件05 变更申请报送摘要与风险登记 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "报送摘要"
write_sheet(ws, "变更申请报送摘要（CJ-2026-003，补正报送稿）",
    ["项目", "报送值"], REPORT_SUMMARY, [40, 70],
    notes=["报送稿为待核对象：关键数字须与附件03权威明细逐项核对。"])
ws = wb.create_sheet("报送材料状态")
rows = [[m[0], m[1], m[3]] for m in MATERIALS]
rows.append(["合计", "8项变更材料", "全部报送"])
write_sheet(ws, "报送材料状态", ["编号", "材料名称", "状态"], rows, [8, 40, 14])
ws = wb.create_sheet("风险登记")
rows = [[r[0], r[1], r[2], r[3], r[4], r[5]] for r in RISKS]
write_sheet(ws, "风险登记册（6条）", ["编号", "风险事项", "风险等级", "责任部门", "缓释措施", "触发条件"], rows,
    [8, 34, 10, 16, 26, 30])
wb.save(os.path.join(ATT, "附件05_变更申请报送摘要与风险登记.xlsx"))

# ============ 十五、deliverable 核验包 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "材料完整性与补正核验"
rows = [[m[0], m[1], m[3], "齐备" if "已报送" in m[3] else "待核", m[4]] for m in MATERIALS]
write_sheet(ws, "材料完整性与补正核验（V-01~V-08）",
    ["编号", "材料名称", "报送状态", "核验结论", "补正记录"], rows,
    [8, 26, 10, 10, 60],
    notes=["结论：8项齐备满足VB-02受理前置；V-04补正闭环成立（2026-07-10首报缺Q3/Q4分季度拆分及测算依据索引→退回→2026-07-17补正报送受理）。"])
ws = wb.create_sheet("门禁评估VB01-06")
write_sheet(ws, "门禁评估结果（VB-01~VB-06）", ["门禁", "名称", "判定", "证据"], [
    ["VB-01", "变更适用性", "通过", f"属已批计划内预算追加/结构调整；原审批文号{ORIG_DOC}台账可检索；非新增战略举措"],
    ["VB-02", "材料完整性与补正闭环", "通过", "8项V-01~V-08齐备；V-04补正闭环核验成立"],
    ["VB-03", "追加金额口径", "不通过", f"报送追加合计{wan(REPORT_ADD_TOTAL)}万、净追加{wan(REPORT_NET_ADD)}万 vs 权威{wan(ADD_TOTAL)}万/{wan(NET_ADD)}万；回收合计{wan(CUT_TOTAL)}万一致"],
    ["VB-04", "分级路由判定", "不通过", f"报送按{REPORT_NET_PCT:.2f}%声称L3董事会全会；权威{NET_PCT:.2f}%应落{AUTH_TIER}档"],
    ["VB-05", "风险登记完整性", "通过", "6条风险均含等级/责任部门/缓释措施/触发条件四要素"],
    ["VB-06", "会签齐备与累计额度", "通过", f"会签齐备；累计净追加930.00万≤960.00万（20%×4,800万），余量{wan(CUM_MARGIN)}万、占比{CUM_PCT:.3f}%"],
], [10, 28, 10, 90])
ws = wb.create_sheet("一致性核对差异")
diff_rows = [
    ["①", "追加分项CJ-A3门店数字化改造二期", f"报送{wan(REPORT_A3)}万", f"明细{wan(ADD_ITEMS[2]['amount'])}万", f"+{wan(REPORT_A3-ADD_ITEMS[2]['amount'])}万", "附件05报送摘要 vs 附件03追加明细"],
    ["②", "追加金额合计", f"报送{wan(REPORT_ADD_TOTAL)}万", f"明细{wan(ADD_TOTAL)}万", f"+{wan(DIFF)}万", "同上（A1+A2+A3）"],
    ["③", "净追加金额", f"报送{wan(REPORT_NET_ADD)}万", f"明细{wan(NET_ADD)}万", f"+{wan(REPORT_NET_ADD-NET_ADD)}万", "净追加=追加−回收"],
    ["④", "净追加占原批准总盘比例", f"报送{REPORT_NET_PCT:.2f}%", f"明细{NET_PCT:.2f}%", f"+{REPORT_NET_PCT-NET_PCT:.2f}pct", "报送840÷4,800 vs 明细660÷4,800"],
    ["⑤", "原审批文号", f"报送{WRONG_DOC}", f"台账{ORIG_DOC}", "文号不符", "附件05 vs 附件03历次变更台账（118=2025年度经营预算批复）"],
]
write_sheet(ws, "一致性核对差异清单（5处）", ["序号", "核对项目", "报送值", "权威值", "差异", "溯源"], diff_rows,
    [6, 34, 18, 18, 14, 52],
    notes=["其余核对一致：调整回收合计420.00万、原批准总盘4,800.00万、申请编号CJ-2026-003、变更类型、分季度拆分Q3/Q4各净追加330.00万、历次变更台账、资金覆盖测算（240+420=660万缺口0）。"])
ws = wb.create_sheet("分级路由判定")
rows = [[t[0], t[1], t[2], t[3], t[4]] for t in ROUTING_TIERS]
write_sheet(ws, "分级路由阈值与本次判定", ["档位", "净追加条件", "审批路径", "会签要求", "终审层级"], rows,
    [8, 40, 44, 52, 16])
calc_rows = [
    ["权威净追加", wan(NET_ADD), "追加合计1,080.00−回收合计420.00"],
    ["权威占比", f"{NET_PCT:.2f}%", f"{wan(NET_ADD)}÷{ORIG_BUDGET:.0f}万"],
    ["权威落档", AUTH_TIER, "13.75%∈(5%,15%]→L2档"],
    ["报送占比", f"{REPORT_NET_PCT:.2f}%", f"{wan(REPORT_NET_ADD)}÷{ORIG_BUDGET:.0f}万（基于错误净追加）"],
    ["报送落档", "L3（错误）", "17.50%>15%→报送稿声称董事会全会，属错误路由"],
    ["正确终审层级", "董事会战略委员会", "L2档：战略委+财务委会签→董事会战略委员会终审"],
]
ws2 = wb.create_sheet("分级判定计算")
write_sheet(ws2, "分级判定计算过程", ["项目", "数值", "说明"], calc_rows, [20, 30, 70])
ws = wb.create_sheet("会签路由")
write_sheet(ws, "L2档会签路由与审批层级", ["事项", "会签部门", "V-07签署状态"], [
    ["变更申请与追加测算", "战略委员会+财务BP", "已签署"],
    ["预算调整与回收", "CFO+财务部", "已签署"],
    ["渠道投放类（CJ-A1/CJ-R1）", "商品中心+渠道运营中心", "已签署"],
    ["跨境履约类（CJ-A2）", "海外运营中心+供应链中心", "已签署"],
    ["门店数字化类（CJ-A3/CJ-R2）", "门店运营中心", "已签署"],
    ["风险与影响评估", "风控委员会", "已签署"],
    ["终审层级", "董事会战略委员会（L2档）", "待终审"],
], [30, 56, 14])
ws = wb.create_sheet("审批建议")
write_sheet(ws, "审批建议与修正清单", ["项目", "内容"], [
    ["审批建议", "退回补充修正后重新报送"],
    ["理由", "VB-03金额口径与VB-04分级路由不通过，均由报送摘要数据错误引起；VB-01/02/05/06已通过项不受影响"],
    ["修正1", "CJ-A3门店数字化改造二期金额：460.00万→280.00万"],
    ["修正2", "追加金额合计：1,260.00万→1,080.00万"],
    ["修正3", "净追加金额：840.00万→660.00万，占比17.50%→13.75%"],
    ["修正4", "原审批文号：SJ-2025-118→SJ-2025-119"],
    ["修正5", "申报路径：L3董事会全会→L2档（战略委员会+财务委员会会签→董事会战略委员会终审）"],
    ["不受影响项", "VB-01变更适用性、VB-02材料完整性与补正闭环、VB-05风险登记、VB-06会签与累计额度均已通过；V-04补正项不重复退回"],
], [14, 110])
wb.save(os.path.join(DEL, "棉朵BloomBaby战略预算变更审批核验包.xlsx"))

# ============ 十六、stats.json ============
stats = {
    "tid": TID,
    "scene": "棉朵BloomBaby 2026年度战略执行中期评估后预算追加/调整方案报批：变更类门禁VB-01~06+净追加分级路由L1/L2/L3+材料补正与退回重报判例+会签路由+累计变更额度",
    "approval": {
        "change_id": CHANGE_ID, "orig_doc": ORIG_DOC, "wrong_doc": WRONG_DOC,
        "orig_budget_wan": ORIG_BUDGET, "mid_review_date": MID_REVIEW_DATE,
        "first_submit": FIRST_SUBMIT, "resubmit": RESUBMIT,
    },
    "change": {
        "add_items": [{"id": i["id"], "name": i["name"], "amount": i["amount"], "q3": i["q3"], "q4": i["q4"]} for i in ADD_ITEMS],
        "cut_items": [{"id": i["id"], "name": i["name"], "amount": i["amount"], "q3": i["q3"], "q4": i["q4"]} for i in CUT_ITEMS],
        "add_total": ADD_TOTAL, "cut_total": CUT_TOTAL, "net_add": NET_ADD,
        "net_pct": round(NET_PCT, 4), "q3_net": Q3_NET, "q4_net": Q4_NET,
        "add_q3": Q3_ADD, "add_q4": Q4_ADD, "cut_q3": Q3_CUT, "cut_q4": Q4_CUT,
    },
    "routing": {
        "auth_tier": AUTH_TIER, "net_pct": round(NET_PCT, 4),
        "l1_limit": L1_LIMIT, "l2_limit": L2_LIMIT, "single_abs_limit": ABS_SINGLE_LIMIT,
        "final_review": "董事会战略委员会",
        "signers": "战略委员会+财务委员会+CFO+风控委员会+责任部门(商品中心/海外运营中心/门店运营中心)",
    },
    "report_errors": {
        "report_a3": REPORT_A3, "auth_a3": ADD_ITEMS[2]["amount"],
        "report_add_total": REPORT_ADD_TOTAL, "auth_add_total": ADD_TOTAL,
        "report_net_add": REPORT_NET_ADD, "auth_net_add": NET_ADD,
        "report_net_pct": REPORT_NET_PCT, "auth_net_pct": round(NET_PCT, 4),
        "report_doc": WRONG_DOC, "auth_doc": ORIG_DOC,
        "diffs": [
            {"item": "CJ-A3", "report": REPORT_A3, "auth": ADD_ITEMS[2]["amount"], "diff": REPORT_A3 - ADD_ITEMS[2]["amount"]},
            {"item": "追加合计", "report": REPORT_ADD_TOTAL, "auth": ADD_TOTAL, "diff": DIFF},
            {"item": "净追加", "report": REPORT_NET_ADD, "auth": NET_ADD, "diff": REPORT_NET_ADD - NET_ADD},
            {"item": "占比%", "report": REPORT_NET_PCT, "auth": round(NET_PCT, 4), "diff": round(REPORT_NET_PCT - NET_PCT, 4)},
            {"item": "原审批文号", "report": WRONG_DOC, "auth": ORIG_DOC, "diff": "文号不符"},
        ],
        "report_claimed_tier": "L3(董事会全会,错误)",
    },
    "cumulative": {
        "prior": [{"id": c["id"], "net": c["net"], "tier": c["tier"], "result": c["result"]} for c in PRIOR_CHANGES],
        "prior_sum": PRIOR_SUM, "current": NET_ADD, "cum_net": CUM_NET,
        "cap": CUM_CAP, "margin": CUM_MARGIN, "cum_pct": round(CUM_PCT, 4), "cap_pct": CUM_CAP_PCT,
    },
    "materials": {"count": len(MATERIALS), "v04_correction": "2026-07-10首报缺Q3/Q4拆分→退回→2026-07-17补正报送"},
    "mid_review": {"exec_avg": round(EXEC_AVG, 2), "h1_gmv_rate": H1_GMV_RATE, "h1_gross_rate": H1_GROSS_RATE,
                   "items": len(EXEC_ITEMS)},
    "funding": {"reserve": RESERVE_AVAILABLE, "ops_surplus": OPS_SURPLUS, "sources": FUND_SOURCES, "gap": 0.0},
    "budget_base": {"total": ORIG_BUDGET, "subjects": {b[0]: b[1] for b in BUDGET_BASE}},
    "risks": {"count": len(RISKS)},
    "gates": {"results": {"VB-01": "通过", "VB-02": "通过", "VB-03": "不通过", "VB-04": "不通过", "VB-05": "通过", "VB-06": "通过"}},
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print(f"{TID}: add={ADD_TOTAL} cut={CUT_TOTAL} net={NET_ADD} pct={NET_PCT:.2f}% tier={AUTH_TIER} "
      f"report_net={REPORT_NET_ADD}({REPORT_NET_PCT:.2f}%) cum={CUM_NET}/{CUM_CAP} margin={CUM_MARGIN}")
