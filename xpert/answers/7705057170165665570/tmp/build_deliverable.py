# -*- coding: utf-8 -*-
"""deliverable: 《2025-10承运商准时率月度考核报告》xlsx — 数据全部来自 oct-carrier-derived.json / oct-carrier-shipments.json"""
import json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

BASE = "/Users/pray/project/xpert/answers/7705057170165665570"
TMP = BASE + "/tmp"
OUT = BASE + "/deliverables/2025-10承运商准时率月度考核报告.xlsx"
bold = Font(bold=True); hdr_fill = PatternFill("solid", fgColor="D9E1F2")
title_f = Font(bold=True, size=13)
wrap = Alignment(wrap_text=True, vertical="top")

stats = json.load(open(f"{TMP}/oct-carrier-derived.json"))
ships = json.load(open(f"{TMP}/oct-carrier-shipments.json"))
CARRIERS = ["DHL Express","FedEx","顺丰国际","燕文物流","云途物流"]

def grade(rate):
    if rate >= 95: return "优秀", "服务费折让5%奖励"
    if rate >= 92: return "合格", "无罚则"
    if rate >= 88: return "观察整改", "书面整改计划+服务费折让2%"
    return "降级", "服务费折让8%+货量削减评估(≤30%)"

def reasons_of(car):
    d = {}
    for r in ships:
        if r["carrier"] != car or r["eval_flag"] != "考核-不准时": continue
        if r["exc_type"] in ("延误","丢失","拒收退回"):
            k = r["exc_reason"].split("｜")[0]
        elif r["exc_type"] == "破损": k = "破损"
        else: k = r["exc_type"]
        d[k] = d.get(k,0)+1
    return d

CAR_REASON = {c: reasons_of(c) for c in CARRIERS}
wb = Workbook()

# ================= Sheet1 考核总览 =================
ws = wb.active; ws.title = "考核总览"
ws.append(["棉朵BloomBaby · 2025-10承运商准时率月度考核报告"])
ws["A1"].font = title_f
ws.append(["考核期：2025-10-01~10-31（双11前哨月度）｜口径：附件03 V2.1（按件、签收时效≤承诺时效=准时；剔除不可抗力证明/买家责任/在途未结案）｜数据源：附件01~04"])
ws.append([])
ws.append(["一、总体指标"])
ws.append(["指标","数值","说明"])
for c in ws[4]: c.font=bold; c.fill=hdr_fill
all_s = stats["_all"]; ex = stats["_exclude"]
rows1 = [
 ["导出运单总数", all_s["total"], "附件02全部857票"],
 ["考核件数", all_s["assessed"], f"=总数-{ex['fm']}(不可抗力)-{ex['buyer']}(买家责任)-{ex['transit']}(在途未结案)"],
 ["准时签收件数", all_s["ontime"], "考核件中时效是否达成=是"],
 ["综合准时率", f"{all_s['rate']}%", "准时签收件数/考核件数"],
 ["考核不准时件数", all_s["assessed"]-all_s["ontime"], "延误签收+丢失+拒收退回(买家责任=否)"],
 ["剔除项合计", ex["fm"]+ex["buyer"]+ex["transit"], f"不可抗力{ex['fm']}｜买家责任{ex['buyer']}｜在途{ex['transit']}"],
 ["丢失未签收", stats["_lost"], "计入考核件且计不准时"],
 ["货损标记", stats["_damage"], "按时签收仍计准时，质量指标单列"],
 ["拒收退回(全部)", stats["_refused"], "含买家责任剔除"],
]
for r in rows1: ws.append(r)
ws.append([])
ws.append(["二、承运商综合准时率排名与等级判定"])
ws.append(["排名","承运商","考核件数","准时件数","准时率","等级","罚则/待遇（KPI-03）"])
for c in ws[ws.max_row]: c.font=bold; c.fill=hdr_fill
ranked = sorted(CARRIERS, key=lambda c: -stats[c]["rate"])
for i, car in enumerate(ranked, 1):
    s = stats[car]; g, pen = grade(s["rate"])
    ws.append([i, car, s["assessed"], s["ontime"], f"{s['rate']}%", g, pen])
ws.append([])
ws.append(["三、索赔汇总（附件04台账，PAY-01~02测算）"])
ws.append(["承运商","索赔金额(USD)","占比"])
for c in ws[ws.max_row]: c.font=bold; c.fill=hdr_fill
tot = stats["_claim_total"]
for car in ranked:
    v = stats["_claim_by_carrier"][car]
    ws.append([car, v, f"{v/tot*100:.1f}%" if tot else "—"])
ws.append(["合计", tot, "100%"])
ws.append(["索赔票数", stats["_claim_n"], "丢失+破损件；拒收退回按PAY-04不予赔付运费"])
ws.append([])
ws.append(["四、月内分段准时率走势（按揽收日）"])
ws.append(["时段","考核件数","准时件数","准时率"])
for c in ws[ws.max_row]: c.font=bold; c.fill=hdr_fill
for k in ("01-10","11-20","21-31"):
    s = stats["_by_month"][k]
    ws.append([f"2025-10-{k}", s["assessed"], s["ontime"], f"{s['rate']}%"])
for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
    for cell in row:
        if cell.row > 1: cell.alignment = wrap
ws.column_dimensions["A"].width = 22; ws.column_dimensions["B"].width = 60
for col in "CDEFG": ws.column_dimensions[col].width = 16

# ================= Sheet2 分段表现 =================
ws2 = wb.create_sheet("分段表现")
ws2.append(["承运商×线路 准时率分段（口径同综合）"])
ws2.append(["承运商","线路","目的国/区域","考核件数","准时件数","准时率","表现评述"])
for c in ws2[2]: c.font=bold; c.fill=hdr_fill
lane_meta = {
 ("DHL Express","欧洲快线"):("德国/法国/西班牙/英国","欧洲核心市场，DHL优势线路"),
 ("DHL Express","美国快线"):("美国","跨大西洋快件，清关+末端双重压力"),
 ("FedEx","美国本土线"):("美国","FedEx核心优势市场"),
 ("FedEx","加拿大墨西哥线"):("加拿大/墨西哥","美洲非核心市场"),
 ("FedEx","欧洲经济线"):("德国/法国/西班牙/英国","经济型产品时效承诺宽松但达成率波动"),
 ("顺丰国际","东南亚线"):("泰国/越南/新加坡/马来西亚","顺丰优势市场"),
 ("顺丰国际","美日线"):("美国/日本","长干线+末端转包"),
 ("顺丰国际","欧洲线"):("德国/法国/西班牙/英国","欧洲清关复杂"),
 ("燕文物流","拉美专线"):("墨西哥/巴西","经济型专线，末端派送网络薄弱"),
 ("燕文物流","东南亚经济线"):("泰国/越南/印尼/菲律宾","经济型产品"),
 ("燕文物流","中东非专线"):("阿联酋/沙特/南非","小众市场末端覆盖弱"),
 ("云途物流","美国小包线"):("美国","小包专线"),
 ("云途物流","欧洲小包线"):("德国/法国/西班牙/英国","欧洲小包清关(IOSS)要求高"),
 ("云途物流","澳新专线"):("澳大利亚/新西兰","澳新末端派送依赖第三方"),
}
for car in ranked:
    for ln, ls in stats[car]["lanes"].items():
        meta = lane_meta.get((car,ln),("—","—"))
        ws2.append([car, ln, meta[0], ls["assessed"], ls["ontime"], f"{ls['rate']}%", meta[1]])
ws2.append([])
ws2.append(["承运商×重量段 准时率分段"])
ws2.append(["承运商","重量段","考核件数","准时件数","准时率","表现评述"])
for c in ws2[ws2.max_row]: c.font=bold; c.fill=hdr_fill
tier_note = {"轻小件(≤0.5kg)":"小包为主","中小件(0.5-2kg)":"主力件型","中大件(2-10kg)":"婴儿车/安全座椅等",
             "大件(>10kg)":"提篮/床垫等重货，时效波动最大"}
for car in ranked:
    for t in ["轻小件(≤0.5kg)","中小件(0.5-2kg)","中大件(2-10kg)","大件(>10kg)"]:
        ts = stats[car]["tiers"][t]
        ws2.append([car, t, ts["assessed"], ts["ontime"], f"{ts['rate']}%", tier_note[t]])
for row in ws2.iter_rows(min_row=1, max_row=ws2.max_row):
    for cell in row:
        if cell.row > 2: cell.alignment = wrap
for col,w in zip("ABCDEFG",[14,16,26,10,10,10,44]): ws2.column_dimensions[col].width=w

# ================= Sheet3 异常归因 =================
ws3 = wb.create_sheet("异常归因")
ws3.append(["一、考核不准时件归因分布（总体）"])
ws3.append(["归因分类","件数","占考核不准时比","归类"])
for c in ws3[2]: c.font=bold; c.fill=hdr_fill
group_map = {
 "末端派送延误":"末端派送","末端丢失":"末端派送","地址无法派送":"末端派送",
 "清关延误":"清关","海关扣留查验":"清关",
 "系统中转延误":"系统/中转","分拣错发":"系统/中转","运力其他":"系统/中转",
 "地址信息错误":"地址/信息","天气延误":"天气","干线丢失":"干线","破损":"货损",
 "收件人拒收":"拒收退回","超期未取退回":"拒收退回",
}
late_total = all_s["assessed"] - all_s["ontime"]
for k,v in sorted(stats["_reasons"].items(), key=lambda x:-x[1]):
    g = group_map.get(k,"其他")
    ws3.append([k, v, f"{v/late_total*100:.1f}%", g])
ws3.append(["合计", late_total, "100%", "—"])
ws3.append([])
ws3.append(["二、分承运商 TOP3 归因"])
ws3.append(["承运商","TOP1归因","TOP2归因","TOP3归因","考核不准时件数"])
for c in ws3[ws3.max_row]: c.font=bold; c.fill=hdr_fill
for car in ranked:
    s = stats[car]; late = s["assessed"]-s["ontime"]
    tops = sorted(CAR_REASON[car].items(), key=lambda x:-x[1])[:3]
    tops += [("—",0)]*(3-len(tops))
    ws3.append([car, f"{tops[0][0]}({tops[0][1]})", f"{tops[1][0]}({tops[1][1]})",
                f"{tops[2][0]}({tops[2][1]})", late])
ws3.append([])
ws3.append(["三、剔除项与异常类型汇总"])
ws3.append(["项目","数量","说明"])
for c in ws3[ws3.max_row]: c.font=bold; c.fill=hdr_fill
for r in [
 ["不可抗力剔除", ex["fm"], "承运商已出具书面证明(FM-01~03)，不计入考核"],
 ["买家责任剔除", ex["buyer"], "客服确认为买家原因的拒收/退回"],
 ["在途未结案", ex["transit"], "10月末未签收结案，列入11月跟踪"],
 ["丢失未签收", stats["_lost"], "计入考核不准时，触发PAY-01索赔"],
 ["货损标记", stats["_damage"], "按时签收仍计准时；触发PAY-02索赔"],
 ["拒收退回(全部)", stats["_refused"], "含买家责任剔除；非买家责任部分计入考核不准时"],
]: ws3.append(r)
for row in ws3.iter_rows(min_row=1, max_row=ws3.max_row):
    for cell in row:
        if cell.row > 2: cell.alignment = wrap
for col,w in zip("ABCD",[18,10,14,52]): ws3.column_dimensions[col].width=w

# ================= Sheet4 改进与处罚建议 =================
ws4 = wb.create_sheet("改进与处罚建议")
ws4.append(["分承运商考核结论、罚则适用与改进建议"])
ws4.append(["承运商","等级","罚则适用","核心问题","改进/处罚建议"])
for c in ws4[2]: c.font=bold; c.fill=hdr_fill
suggest = {
 "顺丰国际": "93.90%合格且为本月第一。东南亚线92.00%、美日线94.64%、欧洲线96.97%三线均衡；双11期建议维持现有货量分配，对欧洲线清关资料前置要求保持。",
 "FedEx": "93.37%合格。美国本土线92.93%、加拿大墨西哥线92.50%、欧洲经济线95.24%分布均衡；建议大促期美国线货量按双11备货计划上浮，欧洲经济线继续观察时效稳定性。",
 "DHL Express": "93.01%合格。欧洲快线92.62%（122件为全场最大单线样本）、美国快线93.75%均衡；10月表现较Q3改善，建议保持，双11期重点监控欧洲快线清关峰值。",
 "云途物流": "88.59%观察整改（须10个工作日内提交书面整改计划，服务费折让2%）。美国小包线93.94%合格、澳新专线91.18%尚可，但欧洲小包线79.59%显著拉低综合——要求云途说明欧洲线IOSS清关与末端瓶颈；欧洲小包线<80%触发KPI-04货量调整权，整改验收合格前冻结该线新增货量。",
 "燕文物流": "74.32%降级（服务费折让8%+货量削减评估≤30%）。拉美专线74.39%、东南亚经济线78.57%、中东非专线66.67%三线全部<80%触发KPI-04货量调整权——按KPI-07双11货量上限冻结在10月实际货量90%；若11月连续两月<85%将触发KPI-05解约评估，建议立即启动备选线路（云途/专线）比价切换预案。",
}
for car in ranked:
    s = stats[car]; g, pen = grade(s["rate"])
    weak = min(s["lanes"].items(), key=lambda x: x[1]["rate"])
    ws4.append([car, f"{g}({s['rate']}%)", pen, f"最弱线路：{weak[0]} {weak[1]['rate']}%", suggest[car]])
ws4.append([])
ws4.append(["专项行动","责任方","时限","内容"])
for c in ws4[ws4.max_row]: c.font=bold; c.fill=hdr_fill
for r in [
 ["云途欧洲小包线货量冻结","供应链中心","即日","整改验收合格前冻结该线新增货量；比价FedEx欧洲经济线/DHL经济产品承接溢出件"],
 ["燕文三线货量削减","供应链中心","双11启动前","按KPI-07冻结双11货量至10月90%；拉美/东南亚经济线削减评估，切换备选线路"],
 ["燕文中东非线专项整改","物流履约","5个工作日","中东非66.67%为全场最低，要求书面末端派送优化方案，验收前停止中东非新增货量"],
 ["云途整改计划验收","物流履约","10个工作日","提交欧洲小包线清关+末端优化书面计划，服务费折让2%同步执行"],
 ["三大合格承运商双11加码评估","供应链中心","11-05前","顺丰/FedEx/DHL货量上浮空间评估，承接燕文/云途削减溢出"],
 ["索赔推进","物流履约","30日内",f"按PAY-05对{stats['_claim_n']}票索赔（合计{tot:,.2f}USD）跟进承运商答复"],
 ["11月月度考核衔接","物流履约","11-30","燕文连续两月<85%触发KPI-05解约评估；云途连续两月<88%升降级复核"],
]: ws4.append(r)
for row in ws4.iter_rows(min_row=1, max_row=ws4.max_row):
    for cell in row:
        if cell.row > 2: cell.alignment = wrap
for col,w in zip("ABCDE",[16,14,26,30,80]): ws4.column_dimensions[col].width=w

wb.save(OUT)
print("deliverable saved:", OUT)
print("late_total", late_total, "claims", tot, stats["_claim_n"])
