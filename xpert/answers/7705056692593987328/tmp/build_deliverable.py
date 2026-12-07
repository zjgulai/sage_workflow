# -*- coding: utf-8 -*-
"""deliverable: 《双11前在途订单交付跟踪周报》xlsx — 数据全部来自 tracking-derived.json"""
import json
from collections import Counter, defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

BASE = "/Users/pray/project/xpert/answers/7705056692593987328"
TMP = BASE + "/tmp"
OUT = BASE + "/deliverables/双11前在途订单交付跟踪周报.xlsx"
bold = Font(bold=True); hdr_fill = PatternFill("solid", fgColor="D9E1F2")
title_f = Font(bold=True, size=13); wrap = Alignment(wrap_text=True, vertical="top")
RED_FILL = PatternFill("solid", fgColor="FCE4E4")
YEL_FILL = PatternFill("solid", fgColor="FFF3CD")

d = json.load(open(f"{TMP}/tracking-derived.json"))
orders = d["orders"]; S = d["snapshot"]
CH_ORDER = ["Amazon US","Amazon DE","Amazon UK","TikTok Shop US","TikTok Shop UK","MercadoLibre MX","Shopify US","Shopify EU"]
STATUS_CN = {"DELIVERED":"已签收","OUT_FOR_DELIVERY":"派送中","IN_TRANSIT":"干线在途",
             "PICKED":"已拣货","CONFIRMED":"已确认","LOST":"干线丢失","ADDR_FAIL":"地址异常拦截"}
RISK_CN = {"RED":"红色-立即处置","YELLOW":"黄色-重点关注","GREEN":"绿色-正常"}
FLAG_CN = {"PICK_OVER":"拣货滞留","PICK_PLAN_PASSED":"拣货计划已过未拣货","SHIP_OVER":"发运滞留",
           "SHIP_PLAN_PASSED":"发运计划已过未发货","SHIP_LATE":"发货超时","LASTMILE_OVER":"派送滞留",
           "EDD_LATE":"预计延误","DLV_LATE":"签收超期","PROMISE_PASSED":"承诺已过未签收"}
ISSUE_CN = {"pick_delay":"拣货延误","pack_delay":"打包延误","pickup_late":"承运商揽收延误",
            "linehaul_slow":"干线运输延误","customs_hold":"海关清关延误","lastmile_slow":"末端派送延误",
            "stockout_delay":"库存缺货延误","dispatch_backlog":"仓库发货积压","lost":"干线丢件",
            "address_fail":"地址异常发货前拦截","on_time":"—"}
ACTION = {
 "RED":"当日客服主动触达买家+承运商催派/理赔工单+评估渠道时效补偿",
 "YELLOW":"每24h复查节点进展，48h未改善升级红色",
 "GREEN":"每日例行巡检",
}

wb = Workbook()
# ============ Sheet1 跟踪总览 ============
ws = wb.active; ws.title = "跟踪总览"
ws.append(["棉朵BloomBaby · 双11前在途订单交付跟踪周报"])
ws["A1"].font = title_f
ws.append([f"跟踪快照：{S}（UTC+8）｜覆盖订单：2025-10-30~11-07全部84单｜规则依据：附件03 TRK-00~10｜数据源：附件01~05"])
ws.append([])
ws.append(["一、订单状态分布（分母=84单）"])
ws.append(["状态","单量","占比"])
for c in ws[ws.max_row]: c.font=bold; c.fill=hdr_fill
for st in ["DELIVERED","IN_TRANSIT","OUT_FOR_DELIVERY","PICKED","CONFIRMED","LOST","ADDR_FAIL"]:
    n = sum(1 for o in orders if o["status"]==st)
    ws.append([STATUS_CN[st], n, f"{n/84*100:.1f}%"])
ws.append(["合计",84,"100.0%"])
ws.append([])
ws.append(["二、风险分级（分母=84单）"])
ws.append(["风险等级","单量","占比","处置要求"])
for c in ws[ws.max_row]: c.font=bold; c.fill=hdr_fill
for r in ["RED","YELLOW","GREEN"]:
    n = sum(1 for o in orders if o["risk"]==r)
    ws.append([RISK_CN[r], n, f"{n/84*100:.1f}%", ACTION[r]])
ws.append([])
ws.append(["三、已签收订单时效（分母=已签收29单）"])
ws.append(["指标","数值","说明"])
for c in ws[ws.max_row]: c.font=bold; c.fill=hdr_fill
dlv = [o for o in orders if o["status"]=="DELIVERED"]
on_time = [o for o in dlv if o["nodes"]["delivered"] and o["nodes"]["delivered"][:10] <= o["promised"]]
ws.append(["已签收订单数", len(dlv), "截至快照N5扫描≤快照"])
ws.append(["签收日≤承诺日", len(on_time), f"准时率 {len(on_time)}/{len(dlv)} = {len(on_time)/len(dlv)*100:.2f}%"])
ws.append(["签收日>承诺日", len(dlv)-len(on_time), "签收超期(DLV_LATE)"])
ws.append([])
ws.append(["四、黄标触发分布（按命中订单数，分母=84单）"])
ws.append(["触发标记","含义","命中订单数","占比"])
for c in ws[ws.max_row]: c.font=bold; c.fill=hdr_fill
for f in ["PICK_OVER","PICK_PLAN_PASSED","SHIP_OVER","SHIP_PLAN_PASSED","SHIP_LATE","LASTMILE_OVER","EDD_LATE","DLV_LATE","PROMISE_PASSED"]:
    n = sum(1 for o in orders if f in o["flags"])
    ws.append([FLAG_CN[f], f, n, f"{n/84*100:.1f}%"])
ws.append([])
ws.append(["五、分渠道风险矩阵（行=渠道，列=风险等级，单元格=单量）"])
ws.append(["渠道","总单量","红色","黄色","绿色","已签收","在途/派送","已拣货/已确认","异常终态"])
for c in ws[ws.max_row]: c.font=bold; c.fill=hdr_fill
for ch in CH_ORDER:
    sub = [o for o in orders if o["ch_name"]==ch]
    if not sub: continue
    rc = Counter(o["risk"] for o in sub)
    dlv_n = sum(1 for o in sub if o["status"]=="DELIVERED")
    infl = sum(1 for o in sub if o["status"] in ("IN_TRANSIT","OUT_FOR_DELIVERY"))
    pre = sum(1 for o in sub if o["status"] in ("PICKED","CONFIRMED"))
    term = sum(1 for o in sub if o["status"] in ("LOST","ADDR_FAIL"))
    ws.append([ch, len(sub), rc.get("RED",0), rc.get("YELLOW",0), rc.get("GREEN",0),
               dlv_n, infl, pre, term])
for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
    for cell in row:
        if cell.row > 1: cell.alignment = wrap
for col,w in zip("ABCDEF",[40,10,10,60]): ws.column_dimensions[col].width=w
for col,w in zip("ABCDEFGHI",[18,9,8,8,8,9,13,12,10]): ws.column_dimensions[col].width=w

# ============ Sheet2 订单节点明细 ============
ws2 = wb.create_sheet("订单节点明细")
ws2.append(["84单节点明细（快照2025-11-07 18:00 UTC+8；节点时间为实际扫描，空=未发生）"])
ws2.append(["订单号","渠道","区域","配送方式","状态","风险","拣货滞留/计划已过","发运滞留/超时","预计延误","承诺已过未签收","下单时间","T0","拣货完成","发货揽收","派送中","签收时间","承诺送达日","承运商EDD","异常原因"])
for c in ws2[2]: c.font=bold; c.fill=hdr_fill
def d10(x): return x[:10] if x else "—"
def dt16(x): return x[:16].replace("T"," ") if x else "—"
for o in sorted(orders, key=lambda x: x["order_no"]):
    fl = o["flags"]
    pre = "/".join(FLAG_CN[f] for f in fl if f.startswith("PICK")) or "—"
    shp = "/".join(FLAG_CN[f] for f in fl if f.startswith("SHIP")) or "—"
    edd_f = "预计延误" if "EDD_LATE" in fl else ("承诺已过未签收" if "PROMISE_PASSED" in fl else "—")
    pp = "承诺已过未签收" if "PROMISE_PASSED" in fl else "—"
    nd = o["nodes"]
    ws2.append([o["order_no"], o["ch_name"], o["zone"], o["method"], o["status_cn"], RISK_CN[o["risk"]],
                pre, shp, edd_f, pp, d10(o["order_dt"]), d10(o["t0"]),
                dt16(nd["picked"]), dt16(nd["shipped"]), dt16(nd["out_for_delivery"]), dt16(nd["delivered"]),
                d10(o["promised"]), d10(o["edd"]) if o["edd"] else "—", ISSUE_CN[o["issue"]]])
for row in ws2.iter_rows(min_row=3, max_row=ws2.max_row):
    for cell in row:
        cell.alignment = wrap
        if row[6].value and row[6].value != "—": row[6].fill = YEL_FILL
ws2.freeze_panes = "C3"
for col,w in zip("ABCDEFGHIJKLMNOPQR",[20,15,10,9,10,13,16,16,10,14,11,11,17,17,17,17,12,12,16]):
    ws2.column_dimensions[col].width=w

# ============ Sheet3 异常预警清单 ============
ws3 = wb.create_sheet("异常预警清单")
ws3.append(["红色7单+黄色10单处置清单（快照2025-11-07 18:00）"])
ws3.append(["风险","订单号","渠道","状态","触发标记","异常原因","承诺送达日","承运商EDD","处置建议"])
for c in ws3[2]: c.font=bold; c.fill=hdr_fill
advice = {
 "PROMISE_PASSED":"承诺日已过未签收：客服主动触达+承运商催派/理赔+评估渠道补偿",
 "SHIP_LATE":"发货超时触碰渠道ship-by：核查揽收延误责任+渠道申诉材料备档",
 "SHIP_OVER":"发运滞留：核对仓库发运积压/揽收预约，48h未改善升级",
 "EDD_LATE":"承运商预计送达日晚于承诺：要求承运商给出追回计划或改派快线",
 "PICK_OVER":"拣货滞留：仓库加急拣货+核查缺货/人力",
 "PICK_PLAN_PASSED":"拣货计划已过未拣货：立即催拣，防止发运计划连锁超期",
 "SHIP_PLAN_PASSED":"发运计划已过未发货：紧急预约揽收",
 "DLV_LATE":"签收超期：触发承运商时效考核扣罚+客户补偿评估",
 "LOST":"干线丢件：索赔单跟进+客户补发/退款方案",
 "ADDR_FAIL":"地址异常拦截：客服核实地址后重新发货",
}
for o in sorted([x for x in orders if x["risk"] in ("RED","YELLOW")], key=lambda x:(x["risk"]!="RED", x["order_no"])):
    fl = "、".join(FLAG_CN[f] for f in o["flags"]) if o["flags"] else ("干线丢失" if o["status"]=="LOST" else "地址异常拦截" if o["status"]=="ADDR_FAIL" else "—")
    adv = "；".join(dict.fromkeys(advice.get(f,"") for f in o["flags"])) or advice.get(o["status"], ACTION[o["risk"]])
    ws3.append([RISK_CN[o["risk"]], o["order_no"], o["ch_name"], o["status_cn"], fl,
                ISSUE_CN[o["issue"]], o["promised"], o["edd"] or "—", adv])
for row in ws3.iter_rows(min_row=3, max_row=ws3.max_row):
    for cell in row: cell.alignment = wrap
for col,w in zip("ABCDEFGHI",[14,20,15,10,42,16,12,12,60]): ws3.column_dimensions[col].width=w

# ============ Sheet4 处置建议与双11准备 ============
ws4 = wb.create_sheet("处置建议与双11准备")
ws4.append(["跟踪结论、风险归因与双11(11-08起)发货准备建议"])
ws4.append(["类别","事项","数据依据","建议"])
for c in ws4[2]: c.font=bold; c.fill=hdr_fill
for r in [
 ["总体","84单中红色7单(8.3%)、黄色10单(11.9%)、绿色67单(79.8%)","分母=84单","红色7单今日内完成TRK-10处置；黄色10单纳入每日复查清单"],
 ["红色-承诺超期","5单承诺日已过未签收：AMZ-DE-251030-009、TT-US-251030-015、ML-MX-251030-020、ML-MX-251031-017、ML-MX-251103-004","PROMISE_PASSED×5","优先处理ML-MX三单(清关/积压类)；逐单给买家时效补偿方案"],
 ["红色-异常终态","干线丢失1单(AMZ-US-251102-002)+地址拦截1单(SF-US-251104-003)","LOST/ADDR_FAIL","丢件索赔跟进+补发评估；地址单客服24h内核实重发"],
 ["黄色-仓库端","拣货滞留3单+拣货计划已过1单，均与stockout/pick_delay相关","PICK_OVER×3+PICK_PLAN_PASSED×1","双11前排查4个SKU缺货风险(SKU总表复核)，拣货线预案"],
 ["黄色-承运商端","发货超时9单(ship-late)+发运滞留7单+预计延误7单","SHIP_LATE×9/SHIP_OVER×7/EDD_LATE×7","FedEx 5单(含红色丢失单)、云途ML线3单、DHL 1单需分别发整改函；ML线ship-by K=1最紧，建议复核K值"],
 ["已签收","29单全部签收日≤承诺日，准时率100%(29/29)","DLV_LATE=0","但ML-MX-251101-013存在发货超时记录，渠道考核层面单独跟踪"],
 ["双11准备","11-08起进入高峰(T0窗口内发运+1工作日)","附件04-E","11-08起按日快照跟踪；预估单量上行30%+，仓库拣货/发运产能与承运商揽收能力需提前确认；建议11-07夜间完成红色单清零"],
]: ws4.append(r)
for row in ws4.iter_rows(min_row=1, max_row=ws4.max_row):
    for cell in row:
        if cell.row > 2: cell.alignment = wrap
for col,w in zip("ABCD",[12,50,40,70]): ws4.column_dimensions[col].width=w

wb.save(OUT)
print("deliverable saved:", OUT)
print("risk:", dict(Counter(o["risk"] for o in orders)))
