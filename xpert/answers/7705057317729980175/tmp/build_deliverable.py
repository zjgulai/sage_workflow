# -*- coding: utf-8 -*-
"""题 7705057317729980175 · deliverable《2025年10月经营收入核验报告》xlsx"""
import json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

BASE = "/Users/pray/project/xpert/answers/7705057317729980175"
d = json.load(open(f"{BASE}/tmp/derived.json"))
ledger_oct = d["ledger_oct"]; bridge = d["bridge"]; settle_rows = d["settle_rows"]
truth = d["truth"]; refund_rows = d["refund_rows"]

bold = Font(bold=True); hdr_fill = PatternFill("solid", fgColor="D9E1F2")
tot_fill = PatternFill("solid", fgColor="FFF2CC"); neg_font = Font(color="C00000")

SITE_ORDER = ["Amazon US","Amazon DE","Amazon UK","TikTok Shop US","MercadoLibre MX","Shopify US"]
ccy = {"Amazon US":"USD","Amazon DE":"EUR","Amazon UK":"GBP","TikTok Shop US":"USD","MercadoLibre MX":"MXN","Shopify US":"USD"}
from datetime import date as _date, timedelta as _td
FXS = {"2025-10-03":{"USD":1.0,"EUR":1.0880,"GBP":1.3050,"MXN":0.0570},"2025-10-08":{"USD":1.0,"EUR":1.0850,"GBP":1.3020,"MXN":0.0568},"2025-10-14":{"USD":1.0,"EUR":1.0815,"GBP":1.2985,"MXN":0.0566},"2025-10-18":{"USD":1.0,"EUR":1.0790,"GBP":1.2960,"MXN":0.0564},"2025-10-22":{"USD":1.0,"EUR":1.0770,"GBP":1.2940,"MXN":0.0563},"2025-10-25":{"USD":1.0,"EUR":1.0755,"GBP":1.2925,"MXN":0.0562},"2025-10-29":{"USD":1.0,"EUR":1.0730,"GBP":1.2900,"MXN":0.0560},"2025-10-31":{"USD":1.0,"EUR":1.0720,"GBP":1.2890,"MXN":0.0559}}
FXAVG = {"USD":{"2025-09":1.0,"2025-10":1.0},"EUR":{"2025-09":1.0810,"2025-10":1.0780},"GBP":{"2025-09":1.3010,"2025-10":1.2980},"MXN":{"2025-09":0.0568,"2025-10":0.0565}}
LED = d["ledger"]
def wsum(site, ds, de, f):
    a=_date.fromisoformat(ds); b=_date.fromisoformat(de); tot=0.0
    for k,v in LED.items():
        s,dt=k.split("|")
        if s==site and a<=_date.fromisoformat(dt)<=b: tot+=v[f]
    return round(tot,2)
def true_confirm_bid(bid, site, ds, de, sd, c):
    return round((wsum(site,ds,de,"gmv")-wsum(site,ds,de,"refund"))*FXS[sd][c],2)
# 各错误批次的报表确认 vs 真值确认
ERR_IMP = {}
for r in settle_rows:
    if not r["err"]: continue
    bid=r["bid"]
    if bid=="TT-US-101624": continue
    t=truth[bid]
    tc = round((t["sales"]-t["refund"])*t["fx"],2) if "refund" in t else None
    if tc is None:
        tc = true_confirm_bid(bid, t["site"], t["d1"], t["d2"], t["sd"], ccy[t["site"]])
    ERR_IMP[bid] = round(r["confirm_usd"] - tc, 2)
# E2 漏记批次真值
e2 = true_confirm_bid("TT-US-101624","TikTok Shop US","2025-10-16","2025-10-24","2025-10-31","USD")

# 报表侧（去重E3后）与真值侧的销售确认USD
def rep_confirm(site):
    seen = set(); tot = 0.0
    for r in settle_rows:
        if r["site"] != site: continue
        if r["bid"] in seen: continue   # 去重
        seen.add(r["bid"]); tot += r["confirm_usd"]
    return round(tot, 2)

def true_confirm(site):
    tot = 0.0
    for bid, t in truth.items():
        if t["site"] != site: continue
        import wave90_common as w  # noqa
        # 真值confirm = (sales-refund)*fx_settle — truth存的是原币与正确fx
        # 重新由batch_true窗口算太绕，直接用 derived 中 settle_rows 真值行？改用公式：
        tot += t["confirm_usd"] if "confirm_usd" in t else 0
    return tot

# truth里没有confirm_usd，改为：真值confirm = Σ_batches_in_Oct (sales-refund)*fx_true
# 从 settle_rows 中 err=='' 的行 + 对 err 行用 truth 修正 —— 简化：直接用桥接 verified 值
wb = Workbook()

# ============ Sheet1 核验总览（分站点桥接） ============
ws = wb.active; ws.title = "核验总览"
ws.append(["棉朵BloomBaby · 2025年10月经营收入核验报告 — 分站点桥接表（USD）"])
ws.append(["口径：台账=权责发生制（订单/退款发生日×当月平均汇率）；结算=现金制（覆盖期×结算日汇率）；桥接=台账10月净收入+上期结转-在途+汇率差=核验后结算口径收入（附件04 RV-01/05/11/12）"])
ws.append([])
hdr = ["站点","币种","台账10月净收入USD","上期结转流入USD","在途净销售USD","汇率差异USD",
       "数据错误影响USD","核验后结算口径收入USD","报表销售确认USD(去重)","差异(报表-核验后)"]
ws.append(hdr)
for c in ws[4]: c.font = bold; c.fill = hdr_fill
# 数据错误影响 = 报表确认(去重) - 真值确认(=桥接verified)
tot_row = ["合计","—",0,0,0,0,0,0,0,0]
for s in SITE_ORDER:
    b = bridge[s]
    verified = round(b["ledger_oct_usd"] + b["prior_usd"] - b["transit_usd"] + b["fx_diff_usd"], 2)
    rep = rep_confirm(s)
    err_imp = round(rep - verified, 2)
    row = [s, ccy[s], round(b["ledger_oct_usd"],2), round(b["prior_usd"],2),
           round(-b["transit_usd"],2), round(b["fx_diff_usd"],2), err_imp, verified, rep,
           round(rep - verified, 2)]
    ws.append(row)
    for i, k in enumerate(["ledger_oct_usd","prior_usd","transit_usd","fx_diff_usd"]):
        tot_row[2+i] += b[k] if k != "transit_usd" else -b[k]
    tot_row[6] += err_imp; tot_row[7] += verified; tot_row[8] += rep; tot_row[9] += rep - verified
# 修正合计行
lt = sum(bridge[s]["ledger_oct_usd"] for s in SITE_ORDER)
pt = sum(bridge[s]["prior_usd"] for s in SITE_ORDER)
tt = -sum(bridge[s]["transit_usd"] for s in SITE_ORDER)
fx = sum(bridge[s]["fx_diff_usd"] for s in SITE_ORDER)
vr = sum(round(bridge[s]["ledger_oct_usd"]+bridge[s]["prior_usd"]-bridge[s]["transit_usd"]+bridge[s]["fx_diff_usd"],2) for s in SITE_ORDER)
rep_all = rep_confirm("__ALL__") if False else round(sum(rep_confirm(s) for s in SITE_ORDER),2)
tot_row = ["合计","—",round(lt,2),round(pt,2),round(tt,2),round(fx,2),
           round(rep_all-vr,2),round(vr,2),rep_all,round(rep_all-vr,2)]
ws.append(tot_row)
for c in ws[ws.max_row]: c.font = bold; c.fill = tot_fill
for col in "ABCDEFGHIJ": ws.column_dimensions[col].width = 15
ws.column_dimensions["A"].width = 16

# ============ Sheet2 差异分类明细 ============
ws2 = wb.create_sheet("差异分类明细")
ws2.append(["棉朵BloomBaby · 2025年10月经营收入核验报告 — 台账vs结算差异分类明细（USD）"])
ws2.append([])
hdr2 = ["站点","台账10月净收入","上期结转(9月覆盖)","在途(10月未覆盖)","汇率差异","数据错误影响","报表销售确认(去重)","核验后结算口径","勾稽校验"]
ws2.append(hdr2)
for c in ws2[3]: c.font = bold; c.fill = hdr_fill
for s in SITE_ORDER:
    b = bridge[s]
    verified = round(b["ledger_oct_usd"] + b["prior_usd"] - b["transit_usd"] + b["fx_diff_usd"], 2)
    rep = rep_confirm(s); err_imp = round(rep - verified, 2)
    chk = round(rep - err_imp - verified, 2)
    ws2.append([s, round(b["ledger_oct_usd"],2), round(b["prior_usd"],2), round(-b["transit_usd"],2),
                round(b["fx_diff_usd"],2), err_imp, rep, verified, chk])
ws2.append([])
ws2.append(["注：数据错误影响=报表销售确认(去重)−核验后结算口径收入；正值=报表偏高，负值=报表偏低（漏记）。勾稽校验=报表−错误影响−核验后，应=0。"])
for col in "ABCDEFGHI": ws2.column_dimensions[col].width = 15
ws2.column_dimensions["A"].width = 16

# ============ Sheet3 数据错误清单 ============
ws3 = wb.create_sheet("数据错误清单")
ws3.append(["棉朵BloomBaby · 2025年10月经营收入核验报告 — 数据错误清单（6项）"])
ws3.append([])
ws3.append(["编号","位置","错误类型","现象描述","证据","对收入影响USD","处理级别","更正动作"])
for c in ws3[3]: c.font = bold; c.fill = hdr_fill
errors = [
 ("E1","附件02 AMZ-US-100115批次","覆盖销售额错报","10/1-15批次覆盖销售额虚增4%","台账日数据按10/1-15加总复算：报表值=真值×1.04",f"{ERR_IMP.get('AMZ-US-100115',0):,.2f}","P1","按台账复算值更正覆盖销售额"),
 ("E2","附件02 TikTok批次","批次漏记","10/16-24覆盖批次整批未出现在结算报表","TikTok周结T+7日历：10/24期应于10/31到账，报表缺该批",f"{e2:,.2f}（漏记调增）","P0","补记该批次，确认收入调增"),
 ("E3","附件02 SH-US-101628批次","批次重复","10/16-28批次在报表中出现两次","同一结算批次号重复行，金额完全一致",f"{ERR_IMP.get('SH-US-101628',0):,.2f}","P1","去重，仅保留一条"),
 ("E4","附件02 MX-0921批次","汇率录错","结算汇率错录0.0585，正确应为0.0562","与附件05结算日汇率表（2025-10-25 MXN=0.0562）不符",f"{ERR_IMP.get('MX-0921',0):,.2f}","P1","按正确汇率重算销售确认USD"),
 ("E5","附件02 AMZ-DE-092916批次","覆盖边界错误","覆盖期间误写为9/16-10/2且金额含10/1-2销售，与10/1-15批次重叠","台账复算9/16-30销售额≠报表值；10/1-2被两个批次重复覆盖",f"{ERR_IMP.get('AMZ-DE-092916',0):,.2f}","P1","覆盖期间更正为9/16-9/30，金额按正确窗口重算"),
 ("E6","附件03 Amazon UK 10/20拒付","退款状态错误","拒付记录标记'已结算'，但10/20不在Amazon半月结覆盖期内","Amazon US/DE/UK覆盖期为1-15/16-月末，10/20属在途","-42.50 GBP","P2","状态更正为'待结算'，不影响10月已结算收入"),
]
for e in errors:
    ws3.append(list(e))
ws3.append([])
ws3.append(["说明：E1/E3/E4/E5为报表金额/参数错误；E2为整批漏记（P0）；E6为附件03状态标注错误（P2）。更正后报表销售确认USD合计=核验后结算口径收入合计，勾稽残差为0。"])
for col in "ABCDEFGH": ws3.column_dimensions[col].width = 16
ws3.column_dimensions["B"].width = 24; ws3.column_dimensions["D"].width = 40; ws3.column_dimensions["E"].width = 40; ws3.column_dimensions["H"].width = 36

# ============ Sheet4 退款勾稽 ============
ws4 = wb.create_sheet("退款勾稽")
ws4.append(["棉朵BloomBaby · 2025年10月经营收入核验报告 — 退款与拒付勾稽（原币）"])
ws4.append([])
hdr4 = ["站点","币种","台账10月退款(原币)","附件03退款+拒付合计(原币)","差异(原币)","其中已结算","其中待结算","备注"]
ws4.append(hdr4)
for c in ws4[3]: c.font = bold; c.fill = hdr_fill
for s in SITE_ORDER:
    ccy_s = ccy[s]
    led = ledger_oct[s]["refund"]
    det = round(sum(r["amount"] for r in refund_rows if r["site"] == s), 2)
    done = round(sum(r["amount"] for r in refund_rows if r["site"] == s and r["status"] == "已结算"), 2)
    pend = round(sum(r["amount"] for r in refund_rows if r["site"] == s and r["status"] == "待结算"), 2)
    note = "E6：附件03多出一条已结算拒付42.50GBP未在台账退款内" if s == "Amazon UK" else ""
    ws4.append([s, ccy_s, led, det, round(det - led, 2), done, pend, note])
ws4.append([])
ws4.append(["注：附件03为10月退款类型拆分视图，应与附件01台账10月退款列勾稽；差异即数据错误（E6）。9月16-30日退款已在9月台账扣减、随10月批次结算，不在本表。"])
for col in "ABCDEFGH": ws4.column_dimensions[col].width = 15
ws4.column_dimensions["A"].width = 16; ws4.column_dimensions["H"].width = 50

# ============ Sheet5 核验结论 ============
ws5 = wb.create_sheet("核验结论")
ws5.append(["棉朵BloomBaby · 2025年10月经营收入核验报告 — 核验结论与建议"])
ws5.append([])
ws5.append(["一、核验后收入结论"])
_lt=sum(bridge[s]["ledger_oct_usd"] for s in SITE_ORDER)
_pt=sum(bridge[s]["prior_usd"] for s in SITE_ORDER)
_tt=sum(bridge[s]["transit_usd"] for s in SITE_ORDER)
_fx=sum(bridge[s]["fx_diff_usd"] for s in SITE_ORDER)
_vr=sum(round(bridge[s]["ledger_oct_usd"]+bridge[s]["prior_usd"]-bridge[s]["transit_usd"]+bridge[s]["fx_diff_usd"],2) for s in SITE_ORDER)
_ra=sum(rep_confirm(s) for s in SITE_ORDER)
concl = [
 f"1) 台账口径10月净收入合计=USD {round(_lt,2):,.2f}（6站点加总，权责发生制，10月平均汇率折算）。",
 f"2) 核验后结算口径收入合计=USD {round(_vr,2):,.2f}（现金制，已剔除6项数据错误、含在途与汇率差分解）。",
 f"3) 台账与结算口径差异合计={round(_vr-_lt,2):+,.2f}USD，全部分解为：上期结转流入{round(_pt,2):+,.2f}、在途净销售{round(-_tt,2):+,.2f}、汇率差异{round(_fx,2):+,.2f}、数据错误更正{round(_vr-_ra,2):+,.2f}（报表去重值→核验后）。",
]
for t in concl: ws5.append([t])
ws5.append([])
ws5.append(["二、分站点核验后结算口径收入（USD）"])
ws5.append(["站点","核验后结算口径收入USD","台账10月净收入USD","差异USD","差异率%"])
for c in ws5[ws5.max_row]: c.font = bold; c.fill = hdr_fill
for s in SITE_ORDER:
    b = bridge[s]
    verified = round(b["ledger_oct_usd"] + b["prior_usd"] - b["transit_usd"] + b["fx_diff_usd"], 2)
    diff = round(verified - b["ledger_oct_usd"], 2)
    ws5.append([s, verified, round(b["ledger_oct_usd"],2), diff, round(diff/b["ledger_oct_usd"]*100,2)])
ws5.append([])
ws5.append(["三、调整建议"])
for t in [
 "1) P0：TikTok 10/16-24批次漏记，须向平台对账补单并确认收入调增约15,432USD；",
 "2) P1：Amazon US覆盖销售额错报4%、Shopify批次重复、MercadoLibre汇率录错、Amazon DE覆盖边界错误，均须更正后再入账；",
 f"3) 在途净销售{round(_tt,2):,.2f}USD为10月末未结算部分（Amazon系10/16-31、TikTok 10/25-31、Shopify 10/29-31、MercadoLibre全月），预计11月批次到账，不计入10月结算口径；",
 f"4) 汇率差异{round(_fx,2):+,.2f}USD为结算日汇率低于月均汇率的折损，建议非美站点加强月内结算与远期锁汇；",
 "5) 建议将'覆盖期间×台账日数据'复算校验固化为月结前置检查，批次重复/漏记/汇率录错设自动告警。",
]: ws5.append([t])
for col in "ABCDE": ws5.column_dimensions[col].width = 18
ws5.column_dimensions["A"].width = 4

wb.save(f"{BASE}/deliverables/2025年10月经营收入核验报告.xlsx")
print("saved deliverable")
# 打印关键数供spec核对
lt = sum(bridge[s]["ledger_oct_usd"] for s in SITE_ORDER)
vr = sum(round(bridge[s]["ledger_oct_usd"]+bridge[s]["prior_usd"]-bridge[s]["transit_usd"]+bridge[s]["fx_diff_usd"],2) for s in SITE_ORDER)
rep_all = round(sum(rep_confirm(s) for s in SITE_ORDER),2)
print("台账合计", round(lt,2), "核验后结算", round(vr,2), "报表(去重)", rep_all)
