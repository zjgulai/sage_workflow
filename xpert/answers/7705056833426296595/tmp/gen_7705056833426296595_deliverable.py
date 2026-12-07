# -*- coding: utf-8 -*-
"""题 7705056833426296595 · deliverable《内容违规证据核验报告》xlsx"""
import json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

BASE = "/Users/pray/project/xpert/answers/7705056833426296595"
d = json.load(open(f"{BASE}/tmp/evidence_derived.json"))
bold = Font(bold=True); hdr_fill = PatternFill("solid", fgColor="D9E1F2")
yes_fill = PatternFill("solid", fgColor="FCE4D6"); no_fill = PatternFill("solid", fgColor="E2EFDA"); na_fill = PatternFill("solid", fgColor="FFF2CC")

# 逐案判定依据（与附件02/03对应）
EVIDENCE = {
 "CV-2025-1001": ("EV-01", "快照标题/五点/详情均无“进口同款”表述，举报引用与现网内容不符", "不成立"),
 "CV-2025-1002": ("EV-01", "标题含“医用级修复”，属医疗器械暗示宣称，无豁免依据", "成立"),
 "CV-2025-1003": ("EV-01", "标题含“最安全的积木”绝对化用语", "成立"),
 "CV-2025-1004": ("EV-01", "快照为“纯棉面料”非“100%纯棉”，五点如实标注“棉聚酯混纺”", "不成立"),
 "CV-2025-1005": ("EV-01", "“不含BPA”有SGS-2025-0331佐证合规，但“绝对安全”仍违规", "成立"),
 "CV-2025-1006": ("EV-02", "资质库有GB18401报告BT-2025-2201有效期至2026-03", "不成立"),
 "CV-2025-1007": ("EV-02", "按二类医疗器械销售但资质库无备案记录", "成立"),
 "CV-2025-1008": ("EV-02", "持有效SC许可SC12733025508891，类目为预包装零食非配方食品", "不成立"),
 "CV-2025-1009": ("EV-03", "权利人投诉+详情页第3屏确含星萌IP形象+无授权记录", "成立"),
 "CV-2025-1010": ("EV-03", "主图自有实拍、图片反查无水印，举报未指明权利人与位置", "不成立"),
 "CV-2025-1011": ("EV-03", "迪士尼投诉+主图/IP页确含小熊维尼形象+无授权记录", "成立"),
 "CV-2025-1012": ("EV-04", "主图3张+详情5张、必填属性齐全，巡检提示与快照不符", "不成立"),
 "CV-2025-1013": ("EV-04", "类目必填属性「材质」为空", "成立"),
 "CV-2025-1014": ("EV-04", "类目为服饰>袜子与标题一致，举报所述玩具类目与快照不符", "不成立"),
 "CV-2025-1015": ("EV-05", "详情页底部含“加微信：ruanran01”", "成立"),
 "CV-2025-1016": ("EV-05", "举报指向包裹夹卡属履约环节，非内容快照范围", "证据不足"),
 "CV-2025-1017": ("EV-06", "标题100×60×50cm与规格参数98×58×48cm矛盾", "成立"),
 "CV-2025-1018": ("EV-06", "详情页仅见报告编号CTI-2025-0477未见报告内容", "证据不足"),
}

wb = Workbook()
ws = wb.active; ws.title = "核验结论汇总"
ws.append(["朵芽母婴跨境平台 Dooya · 2025年10月内容违规证据核验报告"])
ws.append(["核验基准", "2025-10-31", "快照抓取时间", "2025-10-28", "规则依据", "EV-2025-10（附件03）"])
ws.append([])
ws.append(["核验结论", "案件数", "占比(分母=18)", "后续动作"])
for c in ws[4]: c.font = bold; c.fill = hdr_fill
cnt = d["counts"]
ws.append(["违规成立", cnt["成立"], f"{cnt['成立']}/18={cnt['成立']/18*100:.1f}%", "转入违规处置审批流程（GV规则定级）"])
ws.append(["不成立", cnt["不成立"], f"{cnt['不成立']}/18={cnt['不成立']/18*100:.1f}%", "归档备查，通知举报方（如适用）"])
ws.append(["证据不足", cnt["证据不足"], f"{cnt['证据不足']}/18={cnt['证据不足']/18*100:.1f}%", "补充证据后5个工作日内复核"])
ws.append(["合计", 18, "100%", ""])
for c in ws[ws.max_row]: c.font = bold
ws.append([])
ws.append(["按违规类型分布"])
for c in ws[ws.max_row]: c.font = bold; c.fill = hdr_fill
VT = {"V-01":"极限词/虚假宣传","V-02":"违禁品/资质缺失","V-03":"知识产权侵权","V-04":"信息完整性缺失","V-05":"站外导流","V-06":"描述不符"}
from collections import Counter
vt_cnt = Counter((c["vt"], c["verdict"]) for c in d["cases"])
vts = sorted(set(c["vt"] for c in d["cases"]))
ws.append(["违规类型","成立","不成立","证据不足","小计"])
for c in ws[ws.max_row]: c.font = bold; c.fill = hdr_fill
for vt in vts:
    row = [f"{vt} {VT[vt]}", vt_cnt.get((vt,"成立"),0), vt_cnt.get((vt,"不成立"),0), vt_cnt.get((vt,"证据不足"),0),
           sum(vt_cnt.get((vt,v),0) for v in ["成立","不成立","证据不足"])]
    ws.append(row)

# Sheet2 逐案核验明细
ws2 = wb.create_sheet("逐案核验明细")
ws2.append(["线索号","商家","商品链接ID","违规类型","举报来源","核验结论","判定规则","证据依据","判定理由"])
for c in ws2[1]: c.font = bold; c.fill = hdr_fill
NAME = {c["mid"]: c["mname"] for c in d["cases"]}
for c in d["cases"]:
    ev = EVIDENCE[c["cid"]]
    ws2.append([c["cid"], f"{c['mid']} {c['mname']}", c["pid"], c["vt"], c["source"],
                c["verdict"], ev[0], ev[1], ev[2]])
    fill = yes_fill if c["verdict"] == "成立" else no_fill if c["verdict"] == "不成立" else na_fill
    for cell in ws2[ws2.max_row][5:6]: cell.fill = fill

# Sheet3 证据不足待补充
ws3 = wb.create_sheet("证据不足待补充")
ws3.append(["线索号","商家","商品","违规类型","待补充证据","复核时限","复核责任"])
for c in ws3[1]: c.font = bold; c.fill = hdr_fill
NEED = {
 "CV-2025-1016": "包裹实物照片/开箱视频（含夹卡全貌）或物流签收凭证",
 "CV-2025-1018": "检测报告CTI-2025-0477原件（含透气率测试数据页）",
}
for c in d["cases"]:
    if c["verdict"] == "证据不足":
        ws3.append([c["cid"], f"{c['mid']} {c['mname']}", c["pid"], c["vt"],
                    NEED[c["cid"]], "5个工作日", "内容治理核验专员"])
ws3.append([])
ws3.append(["口径说明","证据不足不等于违规成立，补充证据后按EV规则重新判定；超时未补充按「证据不足-暂缓」处理，不转入处置。"])

# Sheet4 移交与归档建议
ws4 = wb.create_sheet("移交与归档建议")
ws4.append(["结论","案件数","去向","说明"])
for c in ws4[1]: c.font = bold; c.fill = hdr_fill
ws4.append(["成立", cnt["成立"], "转违规处置审批（GV-2025-10规则定级）",
            "9件成立案件移交治理运营专员按GV规则判定处置级别与审批层级"])
ws4.append(["不成立", cnt["不成立"], "归档+举报方反馈（如适用）",
            "7件不成立案件归档；权利人投诉类不成立须法务复核后再反馈"])
ws4.append(["证据不足", cnt["证据不足"], "限期补充证据复核",
            "2件证据不足案件发补证通知，5个工作日复核；逾期暂缓"])
ws4.append([])
ws4.append(["重点提示","CV-2025-1009/1011为权利人投诉成立案件，移交时附权利人主体资格文件；CV-2025-1015站外导流成立案件建议同步通知商家整改时限。",""])

wb.save(f"{BASE}/deliverables/内容违规证据核验报告.xlsx")
print("saved deliverable", d["counts"])
