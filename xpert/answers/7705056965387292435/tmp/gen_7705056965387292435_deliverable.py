# -*- coding: utf-8 -*-
"""题 7705056965387292435 · deliverable《滞销风险识别与清理优先级表》xlsx"""
import json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

BASE = "/Users/pray/project/xpert/answers/7705056965387292435"
results = json.load(open(f"{BASE}/tmp/slowmove_derived.json"))

bold = Font(bold=True)
hdr_fill = PatternFill("solid", fgColor="D9E1F2")
d1 = PatternFill("solid", fgColor="F8CBAD")   # 呆滞
d2 = PatternFill("solid", fgColor="FCE4D6")   # 滞销
d3 = PatternFill("solid", fgColor="FFF2CC")   # 慢动销
fills = {"呆滞": d1, "滞销": d2, "慢动销": d3}
action = {"呆滞":"清库/报废评估+渠道调拨","滞销":"折扣清仓或渠道结构优化","慢动销":"监控+滞销预警","正常":"正常运营","不适用(新品/无库存)":"—"}

wb = Workbook()
ws = wb.active; ws.title = "分级总览"
ws.append(["棉朵BloomBaby · 滞销风险识别与清理优先级表"])
ws.append(["报告日期","2025-11-01","数据基准","截至2025-11-01","规则依据","DS-01~08（附件01）"])
ws.append([])
ws.append(["风险层级","判定口径(可售天数)","SKU数","库存合计(件)","占比","处置方向"])
for c in ws[4]: c.font = bold; c.fill = hdr_fill
tot_stock = sum(r["stock"] for r in results)
for t in ["呆滞","滞销","慢动销","正常","不适用(新品/无库存)"]:
    sub = [r for r in results if r["tier"]==t]
    st = sum(r["stock"] for r in sub)
    ws.append([t, {"呆滞":">365天","滞销":"270~365天","慢动销":"180~270天","正常":"≤180天","不适用(新品/无库存)":"新品<8周/无库存"}[t],
               len(sub), st, f"{st/tot_stock*100:.1f}%" if tot_stock else "—", action[t]])
    if t in fills:
        for c in ws[ws.max_row]: c.fill = fills[t]
ws.append(["合计","—",len(results),tot_stock,"100.0%","—"])
for c in ws[ws.max_row]: c.font = bold
ws.append([])
ws.append(["关键结论","SW-60(506天)与BB-Rain(320天,季节性过季升档)为呆滞一级；FW-80(302天)与MB-300(278天)为滞销二级；BS-4P/CM-50/NP-01/TP-02为慢动销；TK-Xmas新品豁免；CM-Winter/SW-01处于季节性旺季暂判正常，过季后按DS-04复核。"])

ws2 = wb.create_sheet("SKU分级明细")
ws2.append(["全部SKU滞销分级明细（可售天数=四仓合计÷近4周周均×7）"])
ws2.append([])
hdr = ["SKU","商品名称","类目","生命周期","状态","四仓合计","在途","近4周周均","近8周周均","可售天数","库龄>180占比","风险层级","修正标记","清理建议"]
ws2.append(hdr)
for c in ws2[3]: c.font = bold; c.fill = hdr_fill
for r in results:
    flags = []
    if r["seas_up"]: flags.append("季节性过季升档")
    if r["age_up"]: flags.append("库龄升档")
    if r["stop_flag"]: flags.append(r["stop_flag"])
    if r["age_flag"]: flags.append(r["age_flag"])
    if r["transit_flag"]: flags.append(r["transit_flag"])
    ws2.append([r["sku"], r["name"], r["cat"], r["life"], r["status"], r["stock"], r["tr"],
                r["avg4"], r["avg8"], f"{r['cover_days']}天" if r['cover_days'] is not None else "—",
                r["a180"], r["tier"], "；".join(flags) if flags else "—", action[r["tier"]]])
    if r["tier"] in fills:
        for c in ws2[ws2.max_row]: c.fill = fills[r["tier"]]
ws2.append([])
ws2.append(["口径说明","可售天数以四仓在库为分子、不含在途；近4周=W5~W8(2025-10-06~11-01)；库龄占比为ERP批次台账口径；在途加重滞销=在途÷周均>可售天数×0.5。"])

ws3 = wb.create_sheet("高风险清理建议")
ws3.append(["呆滞/滞销SKU清理建议（按可售天数排序）"])
ws3.append([])
ws3.append(["SKU","商品名称","可售天数","库存","状态","核心问题","清理建议","优先级"])
for c in ws3[3]: c.font = bold; c.fill = hdr_fill
high = [r for r in results if r["tier"] in ("呆滞","滞销")]
for i, r in enumerate(high, 1):
    prob = {"SW-60":"停采+Amazon US/EU资质下架处理中，需求断崖","BB-Rain":"停采+雨季已过季，需求归零",
            "FW-80":"近4周销量走低至36件/周，库存周转恶化","MB-300":"清库品需求回落至12.5件/周"}[r["sku"]]
    ws3.append([r["sku"], r["name"], f"{r['cover_days']}天", r["stock"], r["status"], prob,
                "①呆滞：清库决策+报废评估+渠道调拨ML/独立站清仓；②滞销：折扣清仓+渠道结构优化，大促前完成清库决策", f"P{i}"])
    for c in ws3[ws3.max_row]: c.fill = fills[r["tier"]]
ws3.append([])
ws3.append(["口径说明","清理量建议以可售天数倒推：目标在双11窗口（14天）内将可售天数压至≤90天，即需清理量≈库存-近4周周均×13周；报废评估按采购成本核算损失。"])

ws4 = wb.create_sheet("季节性与边界说明")
ws4.append(["季节性SKU与边界情况说明"])
ws4.append([])
ws4.append(["SKU","生命周期","当前阶段","判定","过季后动作"])
for c in ws4[3]: c.font = bold; c.fill = hdr_fill
for r in results:
    if r["life"]=="季节性" or r["sku"]=="TK-Xmas":
        ws4.append([r["sku"], r["life"], "旺季" if r["sku"] in ("SW-01","CM-Winter","TK-Xmas") else "已过季",
                    r["tier"], "按DS-04过季后可售天数>60天自动升一级复核" if r["sku"]!="TK-Xmas" else "12-26后过季，未售完库存转滞销风险"])
ws4.append([])
ws4.append(["边界说明","①TK-Xmas上架<8周且现货0，按DS-02⑤不适用；②CM-Winter/SW-01当前季节性旺季判正常，旺季销量掩盖库存压力，过季（2026-03后）须复核；③SW-60停采且Amazon US/EU资质下架处理中（合规事件D-2025-1101-02），渠道收缩将进一步恶化周转；④FW-80高库龄占比16%标注但未达30%升级阈值。"])

wb.save(f"{BASE}/deliverables/滞销风险识别与清理优先级表.xlsx")
print("saved deliverable")
for t in ["呆滞","滞销","慢动销","正常","不适用(新品/无库存)"]:
    sub=[r for r in results if r["tier"]==t]
    print(t, len(sub), sum(r['stock'] for r in sub))
