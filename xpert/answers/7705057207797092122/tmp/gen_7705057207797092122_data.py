# -*- coding: utf-8 -*-
"""题 7705057207797092122 · 商品与内容治理工作流/跟踪违规整改状态
平台侧：朵芽母婴跨境平台 Dooya。45 条违规整改通知跟踪（基准日2025-11-01）。
"""
import json, os, sys
from datetime import date, timedelta
sys.path.insert(0, "/Users/pray/project/xpert/tmp")
from merchant_pool import MERCHANTS, M, VT_NAMES, hist_count, hist_str
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

BASE = "/Users/pray/project/xpert/answers/7705057207797092122"
OUT = f"{BASE}/attachments"; TMP = f"{BASE}/tmp"
os.makedirs(OUT, exist_ok=True)
bold = Font(bold=True); hdr_fill = PatternFill("solid", fgColor="D9E1F2")
def hdr(ws, row):
    for c in ws[row]: c.font = bold; c.fill = hdr_fill

BASE_DATE = date(2025, 11, 1)
RECTIFY_DAYS = 30

# ============ 45 条整改通知 ============
# (mid, vtype, issue, action, status, submit, review, reject_date)
# status: 通过 / 待复查 / 驳回 / 逾期未提交 / 期限内未提交 / 逾期提交待复查
NOTICES = [
 # ---- 已通过复查 16 ----
 ("M-1001","V-05","2025-09-12","下架详情页联系方式+整改导流内容","已通过","2025-09-26","通过",None),
 ("M-1002","V-01","2025-09-15","删除标题极限词+重新提交审核","已通过","2025-09-30","通过",None),
 ("M-1003","V-06","2025-09-18","更正材质描述+补充实物对比图","已通过","2025-10-02","通过",None),
 ("M-1005","V-01","2025-09-22","删除“进口同款”表述+修改标题","已通过","2025-10-08","通过",None),
 ("M-1007","V-01","2025-09-26","删除“最安全”用语+提交检测佐证","已通过","2025-10-10","通过",None),
 ("M-1009","V-04","2025-09-29","补齐材质必填属性+上传详情图","已通过","2025-10-13","通过",None),
 ("M-1010","V-06","2025-09-30","更正四季款描述+补充适用月龄","已通过","2025-10-12","通过",None),
 ("M-1013","V-02","2025-09-15","上传GB检测报告至资质库","已通过","2025-09-29","通过",None),
 ("M-1016","V-03","2025-09-25","下架侵权主图+更换自有图片","已通过","2025-10-09","通过",None),
 ("M-1021","V-06","2025-09-16","更正颜色描述+更新详情页","已通过","2025-09-30","通过",None),
 ("M-1025","V-01","2025-09-19","删除绝对化用语+重提审核","已通过","2025-10-03","通过",None),
 ("M-1027","V-02","2025-09-23","补充二类医疗器械备案或下架器械宣称","已通过","2025-10-07","通过",None),
 ("M-1028","V-06","2025-09-29","更正尺寸标注+更新规格参数","已通过","2025-10-14","通过",None),
 ("M-1022","V-01","2025-09-24","删除“最安全”表述+重提","已通过","2025-10-11","通过",None),
 ("M-1011","V-05","2025-10-01","删除详情页微信联系方式","已通过","2025-10-20","通过",None),
 ("M-1019","V-03","2025-09-30","删除盗用主图+上传自有素材","已通过","2025-10-18","通过",None),
 # ---- 待复查 5（含1件逾期提交）----
 ("M-1012","V-01","2025-10-02","删除“精准±0.1℃”宣称","待复查","2025-10-25","待复查",None),
 ("M-1015","V-06","2025-09-22","更正颜色描述","待复查","2025-10-15","待复查",None),
 ("M-1020","V-04","2025-10-02","补齐必填属性+详情图","待复查","2025-10-24","待复查",None),
 ("M-1024","V-04","2025-10-03","补齐必传详情图","待复查","2025-10-27","待复查",None),
 ("M-1026","V-04","2025-09-21","补齐类目属性","待复查","2025-10-28","待复查",None),  # 逾期提交7天
 # ---- 驳回待整改 4 ----
 ("M-1004","V-04","2025-09-20","补齐材质属性","驳回","2025-10-05","驳回","2025-10-24"),
 ("M-1017","V-05","2025-09-28","删除包裹卡引流内容","驳回","2025-10-10","驳回","2025-10-26"),
 ("M-1023","V-01","2025-09-27","删除极限词","驳回","2025-10-12","驳回","2025-10-22"),
 ("M-1008","V-04","2025-09-28","更换不达标图片","驳回","2025-10-08","驳回","2025-10-27"),
 # ---- 逾期未提交 14 ----
 ("M-1006","V-02","2025-09-25","上传GB检测报告","逾期未提交",None,None,None),
 ("M-1014","V-01","2025-09-18","删除医疗级宣称","逾期未提交",None,None,None),
 ("M-1018","V-02","2025-10-01","补充食品经营许可","逾期未提交",None,None,None),
 ("M-1008","V-01","2025-09-24","删除100%防护用语","逾期未提交",None,None,None),
 ("M-1023","V-04","2025-09-29","补齐必填属性","逾期未提交",None,None,None),
 ("M-1026","V-01","2025-09-26","删除精准宣称","逾期未提交",None,None,None),
 ("M-1014","V-04","2025-09-22","补齐类目属性","逾期未提交",None,None,None),
 ("M-1003","V-01","2025-09-27","删除有机棉虚假宣称","逾期未提交",None,None,None),
 ("M-1011","V-01","2025-10-01","删除医用级表述","逾期未提交",None,None,None),
 ("M-1017","V-06","2025-09-25","更正尺寸描述","逾期未提交",None,None,None),
 ("M-1022","V-06","2025-10-01","更正尺寸参数矛盾","逾期未提交",None,None,None),
 ("M-1020","V-01","2025-09-30","删除IP联名宣称","逾期未提交",None,None,None),
 ("M-1024","V-01","2025-09-28","删除绝对化用语","逾期未提交",None,None,None),
 ("M-1001","V-04","2025-09-25","补齐详情图","逾期未提交",None,None,None),
 # ---- 期限内未提交 6 ----
 ("M-1004","V-01","2025-10-03","删除功效宣称","期限内未提交",None,None,None),
 ("M-1019","V-01","2025-10-04","删除绝对化用语","期限内未提交",None,None,None),
 ("M-1021","V-04","2025-10-05","补齐必填属性","期限内未提交",None,None,None),
 ("M-1025","V-04","2025-10-04","补齐详情图","期限内未提交",None,None,None),
 ("M-1002","V-04","2025-10-05","补齐类目属性","期限内未提交",None,None,None),
 ("M-1013","V-04","2025-10-04","补齐材质属性","期限内未提交",None,None,None),
]
assert len(NOTICES) == 45

def d(s): return date.fromisoformat(s) if s else None

# ============ 附件01 违规整改通知台账 ============
wb = Workbook(); ws = wb.active; ws.title = "整改通知台账"
ws.append(["朵芽母婴跨境平台 Dooya · 违规整改通知台账（45件，跟踪基准日2025-11-01）"])
ws.append([])
ws.append(["通知号","商家ID","商家名称","违规类型","通知日期","整改期限","要求整改动作","当前状态"])
hdr(ws, 3)
for i, (mid, vt, issue, action, status, submit, review, rej) in enumerate(NOTICES, 1):
    nid = f"TZ-2025-{i:04d}"
    ddl = d(issue) + timedelta(days=RECTIFY_DAYS)
    ws.append([nid, mid, M[mid][1], f"{vt} {VT_NAMES[vt]}", issue, ddl.isoformat(), action, status])
ws.append([])
ws.append(["口径说明","1) 整改期30个自然日，自通知送达次日起算（TR-01）；2) 「当前状态」为台账登记状态，逾期天数与升级判定见附件04规则由跟踪人复核计算；3) 同一商家可有多张通知（不同违规或同类复发）。"])
wb.save(f"{OUT}/附件01_违规整改通知台账.xlsx")

# ============ 附件02 商家整改提交记录 ============
wb = Workbook(); ws = wb.active; ws.title = "整改提交记录"
ws.append(["朵芽母婴跨境平台 · 商家整改提交记录（截至2025-11-01）"])
ws.append([])
ws.append(["通知号","商家ID","提交时间","整改说明","提交凭证","是否逾期提交","复查状态"])
hdr(ws, 3)
for i, (mid, vt, issue, action, status, submit, review, rej) in enumerate(NOTICES, 1):
    if submit is None: continue
    nid = f"TZ-2025-{i:04d}"
    ddl = d(issue) + timedelta(days=RECTIFY_DAYS)
    late = "是" if d(submit) > ddl else "否"
    cred = {"已通过":"整改截图+修改后页面链接","待复查":"整改截图+修改后页面链接","驳回":"整改截图（复查未通过）"}[status]
    ws.append([nid, mid, submit, action + "（已执行）", cred, late, review])
ws.append([])
ws.append(["口径说明","逾期提交=提交时间晚于整改期限；平台复查时限为提交后5个个工作日（TR-06）。"])
wb.save(f"{OUT}/附件02_商家整改提交记录.xlsx")

# ============ 附件03 平台复查与自动巡检记录 ============
wb = Workbook(); ws = wb.active; ws.title = "复查与巡检记录"
ws.append(["朵芽母婴跨境平台 · 平台复查与自动巡检记录（截至2025-11-01）"])
ws.append([])
ws.append(["通知号","商家ID","巡检日期","巡检结果","复查结论","说明"])
hdr(ws, 3)
SCAN_NOTE = {
 "已通过":"复查通过，违规内容已清除，结案",
 "待复查":"已提交待复查，复查队列处理中",
 "驳回":"复查驳回：整改不完整，违规内容仍存在",
 "逾期未提交":"逾期未提交，自动巡检仍检出违规内容",
 "期限内未提交":"整改期内，自动巡检持续监测",
}
for i, (mid, vt, issue, action, status, submit, review, rej) in enumerate(NOTICES, 1):
    nid = f"TZ-2025-{i:04d}"
    if status == "已通过":
        scan = d(submit) + timedelta(days=3); concl = "复查通过"
    elif status == "待复查":
        scan = d(submit) + timedelta(days=2); concl = "待复查"
    elif status == "驳回":
        scan = d(rej); concl = "复查驳回"
    elif status == "逾期未提交":
        scan = d(issue) + timedelta(days=RECTIFY_DAYS + 1); concl = "逾期未整改"
    else:
        scan = BASE_DATE - timedelta(days=2); concl = "期限内监测中"
    ws.append([nid, mid, scan.isoformat(), "违规内容仍检出" if status in ("驳回","逾期未提交") else ("已清除" if status=="已通过" else "整改提交待核"), concl, SCAN_NOTE[status]])
ws.append([])
ws.append(["口径说明","自动巡检每日对整改期内及逾期案件执行内容扫描；复查结论以人工复查为准。"])
wb.save(f"{OUT}/附件03_平台复查与自动巡检记录.xlsx")

# ============ 附件04 逾期与升级处置规则 ============
wb = Workbook(); ws = wb.active; ws.title = "逾期升级规则"
ws.append(["朵芽母婴跨境平台 · 违规整改逾期与升级处置规则（TR-2025-10版）"])
ws.append([])
ws.append(["规则编号","规则内容"])
hdr(ws, 3)
tr = [
 ["TR-01","整改期：自通知送达次日起30个自然日；整改动作以通知书列明为准。"],
 ["TR-02","逾期未提交：逾期即扣6分并发送催告；逾期≥7日仍未提交整改→升级为L2下架处置（转GV-2025-10审批流程）。逾期后补交的，扣6分并照常复查，不直接升级。"],
 ["TR-03","复查驳回：商家须在驳回后5个工作日内二次整改；逾期未重新提交按TR-02处理（扣6分+催告，逾期≥7日升级L2）。"],
 ["TR-04","同类复发：商家近12个月同类违规≥2次（含本案）→处置建议升档一级；与TR-02升级叠加时取最高级别。"],
 ["TR-05","冻结预警：商家当前违规积分≥40且存在逾期未整改案件→直接冻结预警（报合规总监确认）。"],
 ["TR-06","复查时限：商家提交整改后5个工作日内出具复查结论；逾期未复查的由审核组长督办。"],
 ["TR-07","跟踪口径：状态分为已通过/待复查/驳回/逾期未提交/期限内未提交/逾期提交；逾期天数自整改期限次日起算至跟踪基准日；所有百分比须标注分母（分母=45件通知）。"],
]
for r in tr: ws.append(r)
wb.save(f"{OUT}/附件04_逾期与升级处置规则.xlsx")

# ============ 附件05 商家分层与违规积分 ============
wb = Workbook(); ws = wb.active; ws.title = "商家分层与积分"
ws.append(["朵芽母婴跨境平台 · 商家分层与违规积分（截至2025-11-01）"])
ws.append([])
ws.append(["商家ID","商家名称","主营类目","层级","当前违规积分","近12个月历史违规次数","历史违规明细"])
hdr(ws, 3)
used = sorted(set(n[0] for n in NOTICES))
for mid in used:
    m = M[mid]
    ws.append([mid, m[1], m[2], m[3], m[5], len(m[7]), hist_str(mid)])
ws.append([])
ws.append(["口径说明","层级与积分口径同内容治理模块；历史违规明细含日期/类型/历史处置，不含本台账45件在办案件；TR-04「同类≥2次含本案」=历史同类次数+1。"])
wb.save(f"{OUT}/附件05_商家分层与违规积分.xlsx")

# ============ derived.json ============
derived = {"notices": [], "counts": {}, "overdue_days": {}, "escalations": [],
           "recurrence": [], "penalty_points": 0, "freeze_warn": []}
counts = {"已通过":0,"待复查":0,"驳回":0,"逾期未提交":0,"期限内未提交":0,"逾期提交待复查":0}
for i, (mid, vt, issue, action, status, submit, review, rej) in enumerate(NOTICES, 1):
    nid = f"TZ-2025-{i:04d}"
    ddl = d(issue) + timedelta(days=RECTIFY_DAYS)
    # 状态规整
    st = status
    if status == "待复查" and submit and d(submit) > ddl:
        st = "逾期提交待复查"
    counts[st] = counts.get(st, 0) + 1
    od = max(0, (BASE_DATE - ddl).days) if st in ("逾期未提交",) else (max(0,(d(submit)-ddl).days) if st=="逾期提交待复查" else 0)
    # 逾期天数：未提交类按期限次日起算；驳回按驳回后5工作日截止
    if st == "逾期未提交":
        od = (BASE_DATE - ddl).days
    elif st == "逾期提交待复查":
        od = (d(submit) - ddl).days
    elif st == "驳回":
        # 驳回后5个工作日≈7自然日
        od = max(0, (BASE_DATE - (d(rej) + timedelta(days=7))).days)
    else:
        od = 0
    derived["overdue_days"][nid] = od
    same_hist = hist_count(mid, vt)
    recur = same_hist >= 1  # 历史同类≥1 → 含本案≥2 → TR-04复发
    rec = {"nid": nid, "mid": mid, "mname": M[mid][1], "vt": vt, "issue": issue,
           "ddl": ddl.isoformat(), "action": action, "status": st,
           "submit": submit, "review": review, "reject": rej,
           "overdue_days": od, "hist_same": same_hist, "recur": recur,
           "tier": M[mid][3], "points": M[mid][5]}
    derived["notices"].append(rec)
    # 升级判定
    esc = []
    pts_penalty = 0
    if st == "逾期未提交":
        pts_penalty = 6
        if od >= 7: esc.append("L2下架（TR-02逾期≥7日）")
        else: esc.append("扣6分+催告（TR-02）")
    elif st == "逾期提交待复查":
        pts_penalty = 6; esc.append("扣6分+继续复查（TR-02逾期提交）")
    elif st == "驳回":
        if od > 0:
            pts_penalty = 6
            esc.append("驳回逾期扣6分+催告（TR-03）" + ("；逾期≥7日升级L2" if od>=7 else ""))
        else:
            esc.append("限期二次整改中（TR-03，剩%d日）" % (7-od if od==0 else 0))
    if recur and st not in ("已通过",):
        esc.append("同类复发升档（TR-04）")
    if pts_penalty: derived["penalty_points"] += pts_penalty
    if esc: derived["escalations"].append({"nid": nid, "mid": mid, "esc": "；".join(esc)})
    if recur and st != "已通过":
        derived["recurrence"].append(nid)
# TR-05 冻结预警：当前积分≥40 且有逾期未提交/逾期提交/驳回逾期案件
for mid in set(n["mid"] for n in derived["notices"]):
    m = M[mid]
    has_od = any(n["mid"]==mid and n["status"] in ("逾期未提交","逾期提交待复查","驳回") and n["overdue_days"]>0 for n in derived["notices"])
    if m[5] >= 40 and has_od:
        derived["freeze_warn"].append({"mid": mid, "name": m[1], "points": m[5]})

derived["counts"] = counts
derived["total"] = len(NOTICES)
json.dump(derived, open(f"{TMP}/rectify_derived.json","w"), ensure_ascii=False, indent=1, default=str)

print("="*70)
print("状态分布:", counts, "总", len(NOTICES))
od_list = sorted([n["overdue_days"] for n in derived["notices"] if n["overdue_days"]>0], reverse=True)
print("逾期天数(降序):", od_list, "合计", sum(od_list))
print("升级/处置建议条数:", len(derived["escalations"]))
print("复发标记(未结案):", len(derived["recurrence"]))
print("扣分合计:", derived["penalty_points"])
print("冻结预警:", derived["freeze_warn"])
from collections import Counter
print(Counter(n["status"] for n in derived["notices"]))
print("saved", f"{TMP}/rectify_derived.json")
