# -*- coding: utf-8 -*-
"""题 7705056214518255414 · deliverable《2025年10月违规处置审批申请》xlsx
数据源：tmp/viol_derived.json
"""
import json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

BASE = "/Users/pray/project/xpert/answers/7705056214518255414"
d = json.load(open(f"{BASE}/tmp/viol_derived.json"))
bold = Font(bold=True); hdr_fill = PatternFill("solid", fgColor="D9E1F2")
l3_fill = PatternFill("solid", fgColor="FCE4D6"); p4_fill = PatternFill("solid", fgColor="FFF2CC")

wb = Workbook()

# Sheet1 审批汇总
ws = wb.active; ws.title = "审批汇总"
ws.append(["朵芽母婴跨境平台 Dooya · 2025年10月违规处置审批申请（汇总）"])
ws.append(["审批单批次", "2025-10月第4批", "案件数", len(d["cases"]), "编制日期", "2025-11-01"])
ws.append([])
ws.append(["处置级别分布", "案件数", "扣分合计", "审批层级分布", "案件数"])
for c in ws[4]: c.font = bold; c.fill = hdr_fill
pts_by_lvl = {"L1": 0, "L2": 0, "L3": 0}
for c in d["cases"]:
    pts_by_lvl["L1" if c["disp"] == "L1警告" else "L2" if c["disp"].startswith("L2") else "L3"] += c["pts"]
ws.append(["L1警告", d["counts"]["L1"], pts_by_lvl["L1"], "P1专员审批", d["counts"]["P1"]])
ws.append(["L2下架+扣分", d["counts"]["L2"], pts_by_lvl["L2"], "P2经理审批", d["counts"]["P2"]])
ws.append(["L3冻结", d["counts"]["L3"], pts_by_lvl["L3"], "P3总监审批", d["counts"]["P3"]])
ws.append(["合计", 24, d["total_points"], "P4总监+法务会签", d["counts"]["P4"]])
for c in ws[ws.max_row]: c.font = bold
ws.append([])
ws.append(["升级触发核查", "触发案件数", "说明"])
for c in ws[ws.max_row]: c.font = bold; c.fill = hdr_fill
trig = [c for c in d["cases"] if c["tier"] == "头部" or c["gmv"] >= 100000 or c["hist_n"] + 1 >= 3]
ws.append(["头部商家案件", sum(1 for c in d["cases"] if c["tier"] == "头部"), "WP-2510-005、WP-2510-012、WP-2510-020"])
ws.append(["单案GMV≥USD100,000", sum(1 for c in d["cases"] if c["gmv"] >= 100000), "WP-2510-004（128,000）"])
ws.append(["近12个月违规≥3次（含本案）", sum(1 for c in d["cases"] if c["hist_n"] + 1 >= 3), "WP-2510-002/003/004/010/015/023"])
ws.append(["合计触发案件（去重）", len(trig), "触发即按AP矩阵升级一级审批"])
ws.append([])
ws.append(["风控预警（处置后积分≥40）", "商家ID", "处置前积分", "本次扣分", "处置后积分"])
for c in ws[ws.max_row]: c.font = bold; c.fill = hdr_fill
for mid, pre, pts, post in d["post40"]:
    ws.append(["", mid, pre, pts, post])
ws.append(["合计", "", "", "", len(d["post40"])])

# Sheet2 处置审批明细
ws2 = wb.create_sheet("处置审批明细")
hdr2 = ["案件号","商家ID","商家名称","违规类型","涉及GMV(USD)","核验结论","处置决定","扣分","规则引用","商家历史考量","升级触发","审批层级","风控提示","系统初判是否一致"]
ws2.append(hdr2)
for c in ws2[1]: c.font = bold; c.fill = hdr_fill
RULE_REF = {
 "V-01": "GV-01", "V-02": "GV-02", "V-03": "GV-03", "V-04": "GV-04", "V-05": "GV-05", "V-06": "GV-06"}
for c in d["cases"]:
    vt = c["vt"]; hist_n = c["hist_n"]; same = c["hist_same"]
    # 规则引用细化
    ref = RULE_REF[vt]
    note = ""
    OVERRIDE = {
        "WP-2510-006": "GV-02b 资质类目无证", "WP-2510-007": "GV-02b 资质类目无证",
        "WP-2510-008": "GV-02a 检测报告缺失", "WP-2510-010": "GV-03 侵权累计≥2次",
        "WP-2510-012": "GV-03 同一权利人重复侵权", "WP-2510-018": "GV-05 多渠道导流",
    }
    if c["id"] in OVERRIDE:
        ref = OVERRIDE[c["id"]]
    elif vt == "V-01":
        note = f"同类第{same+1}次" if same + 1 <= 3 else "同类第3次及以上"
    elif vt == "V-04":
        note = f"累计第{same+1}次"
    elif vt == "V-03":
        note = f"侵权累计{same+1}次" if same >= 1 else "首次侵权"
    elif vt == "V-06":
        note = f"同类第{same+1}次/重复投诉"
    trig = []
    if c["tier"] == "头部": trig.append("头部")
    if c["gmv"] >= 100000: trig.append("GMV≥10万")
    if hist_n + 1 >= 3: trig.append("违规≥3次")
    sys_lvl = 1 if c["sys"].startswith("L1") else 2 if c["sys"].startswith("L2") else 3
    corr_lvl = 1 if c["disp"] == "L1警告" else 2 if c["disp"].startswith("L2") else 3
    risk = "处置后积分≥40" if any(mid == c["mid"] and post >= 40 for mid, _, _, post in d["post40"]) else ""
    ws2.append([c["id"], c["mid"], c["mname"], f"{vt} {RULE_REF[vt]}", c["gmv"], "证据成立",
                c["disp"], c["pts"], f"{ref}（{note}）" if note else ref,
                f"历史违规{hist_n}次（含本案{hist_n+1}次）", "、".join(trig) if trig else "未触发",
                c["appr"], risk, "一致" if sys_lvl == corr_lvl else "不一致"])
    if c["disp"].startswith("L3"):
        for cell in ws2[ws2.max_row]: cell.fill = l3_fill

# Sheet3 升级触发与风控说明
ws3 = wb.create_sheet("升级触发与风控说明")
ws3.append(["升级触发案件明细（按AP-2025-10矩阵）"])
ws3.append(["案件号","商家","处置级别","触发条件","审批层级","说明"])
for c in ws3[1]: c.font = bold; c.fill = hdr_fill
for c in d["cases"]:
    trig = []
    if c["tier"] == "头部": trig.append("头部商家")
    if c["gmv"] >= 100000: trig.append(f"单案GMV {c['gmv']:,}≥100,000")
    if c["hist_n"] + 1 >= 3: trig.append(f"近12个月违规{c['hist_n']+1}次（含本案）≥3")
    if trig:
        ws3.append([c["id"], f"{c['mid']} {c['mname']}", c["disp"], "；".join(trig), c["appr"],
                    "升级一级审批" if c["disp"] != "L3冻结店铺" and c["disp"] != "L3冻结+清退" else "L3触发升级=P4"])
ws3.append([])
ws3.append(["风控预警商家（处置后违规积分≥40）"])
ws3.append(["商家ID","处置前积分","本次扣分","处置后积分","涉及案件","处置建议"])
for c in ws3[ws3.max_row]: c.font = bold; c.fill = hdr_fill
NAME = {c["mid"]: c["mname"] for c in d["cases"]}
for mid, pre, pts, post in d["post40"]:
    cid = [c["id"] for c in d["cases"] if c["mid"] == mid][0]
    ws3.append([f"{mid} {NAME[mid]}", pre, pts, post, cid, "冻结/清退后积分仍≥40，建议纳入重点监控名单，30天复评"])
ws3.append([])
ws3.append(["口径说明","1) 扣分合计190分（L2类70分+L3类120分）；2) 系统初判与规则判定不一致案件12件，已按GV-2025-10规则更正；3) 审批通过后扣分计入商家积分，处置生效留痕≥180天。"])

# Sheet4 审批路由汇总
ws4 = wb.create_sheet("审批路由汇总")
ws4.append(["审批层级","案件数","案件号清单","审批人","时限"])
for c in ws4[1]: c.font = bold; c.fill = hdr_fill
for p, who, days in [("P1专员审批","内容治理审核专员","1个工作日"),
                     ("P2经理审批","治理运营经理","2个工作日"),
                     ("P3总监审批","合规总监","3个工作日"),
                     ("P4总监+法务会签","合规总监+法务","5个工作日")]:
    ids = [c["id"] for c in d["cases"] if c["appr"] == p]
    ws4.append([p, len(ids), "、".join(ids), who, days])

wb.save(f"{BASE}/deliverables/2025年10月违规处置审批申请.xlsx")
print("saved deliverable")
print("P分布:", {p: sum(1 for c in d['cases'] if c['appr']==p) for p in ['P1专员审批','P2经理审批','P3总监审批','P4总监+法务会签']})
