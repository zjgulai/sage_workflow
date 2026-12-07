# -*- coding: utf-8 -*-
"""deliverable: 《圣诞季跨境履约路线选择与成本测算报告》xlsx — 数据全部来自 route-derived.json"""
import json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

BASE = "/Users/pray/project/xpert/answers/7705057320996818728"
TMP = BASE + "/tmp"
OUT = BASE + "/deliverables/圣诞季跨境履约路线选择与成本测算报告.xlsx"
bold = Font(bold=True); hdr_fill = PatternFill("solid", fgColor="D9E1F2")
title_f = Font(bold=True, size=13)
wrap = Alignment(wrap_text=True, vertical="top")

d = json.load(open(f"{TMP}/route-derived.json"))
assign = d["assign"]; ch_cost = d["ch_cost"]; ch_units = d["ch_units"]
CH_ORDER = ["Amazon US","Amazon DE","Amazon UK","TikTok Shop US","TikTok Shop UK","MercadoLibre MX","Shopify US","Shopify EU"]

wb = Workbook()
# ============ Sheet1 路线选择矩阵 ============
ws = wb.active; ws.title = "路线选择矩阵"
ws.append(["棉朵BloomBaby · 2025圣诞季跨境履约路线选择与成本测算报告"])
ws["A1"].font = title_f
ws.append(["评估基准日：2025-11-01｜需求窗口：2025-12-01~12-25｜规则依据：附件03 R-01~R-08｜数据源：附件01~05｜总预测19,430件"])
ws.append([])
ws.append(["一、分渠道路线选择结论"])
ws.append(["渠道","预测件数","主路线","溢出/例外","渠道履约成本(USD)","单件均价(USD)"])
for c in ws[ws.max_row]: c.font=bold; c.fill=hdr_fill
ROUTE_NAME = {
 "RT-01":"美西仓末端派送","RT-02":"欧洲仓EU派送","RT-03":"欧洲仓UK派送",
 "RT-04":"墨西哥仓都会区","RT-05":"墨西哥仓其他地区","RT-FBA-US":"FBA美国仓","RT-FBA-EU":"FBA欧洲仓",
 "RT-11":"FedEx美国直发","RT-17":"DHL英国直发","RT-14":"DHL欧盟直发","NONE":"无可行直发",
}
EXC = {
 "Amazon US":"R-02触发：FBA中大/大件530件改走MFN；FBA 3,100件(轻小/中小)+美西仓MFN 2,550件",
 "Amazon DE":"R-02触发：FBA中大/大件340件改走MFN；FBA 1,800件+欧洲仓MFN 1,500件",
 "Amazon UK":"R-02触发：FBA中大/大件170件改走MFN；FBA 980件+欧洲仓UK MFN 840件",
 "TikTok Shop US":"美西仓分配1,950件，轻小件490件溢出→RT-11 FedEx直发",
 "TikTok Shop UK":"英国线产能2,010>1,800，溢出210件轻小件→RT-17 DHL UK直发",
 "MercadoLibre MX":"MX-R产能850>750，溢出100件轻小件→无直发满足8天承诺（例外）",
 "Shopify US":"WH-US产能分配为0（高优先级渠道占满4,500件），全量1,180件→RT-11 FedEx直发",
 "Shopify EU":"欧洲仓DE线分配1,300件，轻小件220件溢出→RT-14 DHL欧盟直发",
}
for ch in CH_ORDER:
    ws.append([ch, ch_units.get(ch,0), "见下表分档", EXC[ch], ch_cost.get(ch,0),
               round(ch_cost.get(ch,0)/ch_units.get(ch,1),2) if ch_units.get(ch) else "—"])
ws.append([])
ws.append(["二、渠道×重量段×履约方式明细"])
ws.append(["渠道","区域","重量段","履约方式","路线","件数","单件成本(USD)","小计(USD)","时效核验"])
for c in ws[ws.max_row]: c.font=bold; c.fill=hdr_fill
kind_name = {"FBA":"FBA","WH":"本地仓","OVF":"直发/溢出"}
for a in sorted(assign, key=lambda x:(CH_ORDER.index(x["ch"]), x["zone"], ["轻小件","中小件","中大件","大件"].index(x["tier"]), x["kind"])):
    cost = a["cost"]
    sub = f"{a['units']*cost:,.2f}(估算)" if a["route"]=="NONE" else round(a["units"]*cost,2)
    ws.append([a["ch"], a["zone"], a["tier"], kind_name[a["kind"]], ROUTE_NAME.get(a["route"],a["route"]),
               a["units"], cost, sub, a["note"]])
ws.append(["合计","","","","","", "", round(sum(ch_cost.values()),2), ""])
for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
    for cell in row:
        if cell.row > 1: cell.alignment = wrap
for col,w in zip("ABCDEFGHI",[18,8,12,10,22,8,12,12,56]): ws.column_dimensions[col].width=w

# ============ Sheet2 成本测算 ============
ws2 = wb.create_sheet("成本测算")
ws2.append(["履约成本测算（USD）——分渠道×重量段"])
ws2.append(["渠道","重量段","FBA件数","本地仓件数","直发件数","成本合计(USD)","占渠道成本比"])
for c in ws2[2]: c.font=bold; c.fill=hdr_fill
# 重新聚合
from collections import defaultdict
agg = defaultdict(lambda: defaultdict(float))
for a in assign:
    key = (a["ch"], a["tier"])
    agg[key][a["kind"]] += a["units"]
    agg[key]["cost"] += a["units"]*a["cost"]
for ch in CH_ORDER:
    tier_cost = defaultdict(float); tier_cnt = defaultdict(lambda: defaultdict(float))
    for (c,t),v in agg.items():
        if c != ch: continue
        tier_cost[t] += v["cost"]
        for k in ("FBA","WH","OVF"): tier_cnt[t][k] += v[k]
    ch_total = ch_cost.get(ch,0)
    for t in ["轻小件","中小件","中大件","大件"]:
        if t in tier_cost:
            ws2.append([ch, t, int(tier_cnt[t]["FBA"]), int(tier_cnt[t]["WH"]), int(tier_cnt[t]["OVF"]),
                        round(tier_cost[t],2), f"{tier_cost[t]/ch_total*100:.1f}%" if ch_total else "—"])
    ws2.append([ch, "小计", "", "", "", ch_total, "100%"])
ws2.append(["合计","","","","", round(sum(ch_cost.values()),2), "100%"])
ws2.append([])
ws2.append(["口径说明",f"本地仓/直发单件成本=附件04分档运价；FBA成本=头程均值+配送费×1.15（旺季附加）；ML MX-R溢出100件按协商放宽后RT-16 FedEx拉美价22USD/件估算；占比分母=该渠道成本合计；总成本{sum(ch_cost.values()):,.2f}USD÷{d['total_units']:,}件=均价{sum(ch_cost.values())/d['total_units']:.2f}USD/件。",""])
for row in ws2.iter_rows(min_row=1, max_row=ws2.max_row):
    for cell in row:
        if cell.row > 2: cell.alignment = wrap
for col,w in zip("ABCDEFG",[18,12,10,12,10,14,14]): ws2.column_dimensions[col].width=w

# ============ Sheet3 约束核验 ============
ws3 = wb.create_sheet("约束核验")
ws3.append(["R-01~R-08约束逐项核验结果"])
ws3.append(["规则","核验项","结果","说明"])
for c in ws3[2]: c.font=bold; c.fill=hdr_fill
for r in [
 ["R-01 时效约束","全部入选路线时效+缓冲≤渠道承诺","通过","本地仓缓冲1天/直发缓冲2天逐档核验；RT-05大件7天=ML上限7天边界通过；直发溢出件均满足对应渠道上限"],
 ["R-02 成本约束","单票运费≤订单金额×8%且≤分档上限","触发(已处置)","按含头程单件成本口径核验：FBA轻小4.58≤6/中小7.97≤9通过，中大16.70>15/大件30.25>22超限→该两档FBA件1,040件(US530/DE340/UK170)改走MFN本地仓主路线；直发溢出件19~58USD/件属R-07溢出备选非主路线，对应大件订单运费率<8%"],
 ["R-03 大件限制",">10kg仅大件货运/FBA","通过","大件段仅走RT-01/02/03/04/05本地仓、大件货运或FBA，无小包经济"],
 ["R-04 电器类资质","电器类仅走UN38.3有效承运商","通过","直发溢出走FedEx/DHL均持证；未选燕文(RT-13/15)/顺丰；ML溢出例外件若含电器类须走持证路线，协商放宽方案RT-16 FedEx可承接"],
 ["R-05 FBA约束","FBA仅Amazon渠道+入仓时效","部分满足","FBA件仅Amazon渠道；圣诞季入仓截止11-15，当前11-01剩14天<海运30天→需空运补仓，已列入风险"],
 ["R-06 清关合规","欧盟IOSS/英国DDP/墨西哥禁直发","通过","EU直发备选均DDP/IOSS；英国走DHL DDP；ML无直发入选"],
 ["R-07 产能分配","优先级分配+按段溢出","触发溢出","统一按渠道优先级占用+同渠道重量段轻→重溢出：WH-US 6,170>4,500→TT-US溢出轻小490件、SF-US分配0全量1,180件；WH-EU UK 2,010>1,800→TT-UK溢出轻小210件；WH-EU DE 3,020>2,800→SF-EU溢出轻小220件；MX-R 850>750→溢出100件轻小(例外)"],
 ["R-08 备选评分","溢出路线按成本40/时效30/稳定30评分","通过","美国溢出(TT-US 490+SF-US 1,180)选RT-11 FedEx(时效4-7天优于DHL 5-8天)；TT-UK溢出选RT-17 UK专线；SF-EU溢出选RT-14 DHL欧盟专线；备选均满足硬约束"],
]: ws3.append(r)
for row in ws3.iter_rows(min_row=1, max_row=ws3.max_row):
    for cell in row:
        if cell.row > 2: cell.alignment = wrap
for col,w in zip("ABCD",[16,40,10,80]): ws3.column_dimensions[col].width=w

# ============ Sheet4 风险与建议 ============
ws4 = wb.create_sheet("风险与建议")
ws4.append(["例外清单、风险提示与优化建议"])
ws4.append(["类别","事项","影响","建议"])
for c in ws4[2]: c.font=bold; c.fill=hdr_fill
for r in [
 ["例外-无可行路线","ML MX-R溢出100件轻小件：RT-15/RT-16直发12-18天均超ML 8天承诺","100件无法按承诺时效履约","①与ML协商该批次承诺放宽至15天走RT-16 FedEx(例外件含电器类亦可由RT-16承接)；②或海运补仓提前30天分批；③临时增配MX-R末端运力"],
 ["产能-WH-US","圣诞季WH-US需求6,170>产能4,500，TT-US轻小490件+SF-US全量1,180件直发","直发1,670件，SF-US单件25.15USD vs 仓配约7USD，增量成本约30,000USD","Q4增配美西仓产能或提升Amazon FBA/MFN占比回迁直发件，降本空间约15-20%"],
 ["产能-WH-EU UK","TT-UK溢出210件轻小件→RT-17 DHL UK","增量成本约3,150USD","跟踪欧洲仓UK线产能利用率，必要时分流至泛欧线"],
 ["产能-WH-EU DE","SF-EU溢出220件轻小件→RT-14 DHL欧盟直发","增量成本约3,560USD","同上；RT-12 IOSS小包备选时效较长需书面说明"],
 ["时效-FBA入仓","圣诞季FBA入仓截止11-15，当前11-01仅剩14天","海运30天不及，FBA补货存在断货风险","空运补仓紧急件+优先保障Amazon US/DE/UK FBA库存；评估部分FBA需求转MFN"],
 ["合规-电器类","电器类2,680件须全程持证承运","燕文/顺丰不可承接","直发溢出已规避；ML溢出例外按RT-16 FedEx协商放宽(持证可承接电器类)"],
 ["成本-结构","直发溢出件2,200件占总成本约33%（SF-US 29,680+TT-US溢出9,310+TT-UK溢出3,990+SF-EU溢出4,400+MX例外2,200）","均价被直发拉高","路线组合优化空间：提升FBA/仓配占比可降本约15-20%"],
 ["监控","双11(11-08~21)+圣诞(12-15~25)双峰","大促期产能再评估","11-08后按周复核各路线产能与时效达成率，异常>5pp触发备选切换"],
]: ws4.append(r)
for row in ws4.iter_rows(min_row=1, max_row=ws4.max_row):
    for cell in row:
        if cell.row > 2: cell.alignment = wrap
for col,w in zip("ABCD",[14,52,40,70]): ws4.column_dimensions[col].width=w

wb.save(OUT)
print("deliverable saved:", OUT)
print("total cost:", round(sum(ch_cost.values()),2), "units:", d["total_units"])
