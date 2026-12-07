#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7705056435168431922 采购订单管理工作流 > 提交采购订单审批
场景：TK-Xmas圣诞主题积木新品首单审批（SUP-04义乌童趣玩具）
      草稿PO-2025-171数量1,300→更正1,100（=预测缺口）；物流海运→空运
生成 attachments 5份 + deliverables 1份 + tmp/stats.json
"""
import json, os, sys
sys.path.insert(0, "/Users/pray/project/xpert/tmp")
sys.path.insert(0, "/Users/pray/project/xpert/tmp/wave20")
import openpyxl
from xlsx_common import style_header, autowidth, write_title, wrap_all
from po_common import SUP, cost, name

BASE = "/Users/pray/project/xpert/answers/7705056435168431922"
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

SKU = "TK-Xmas"; SUP_ID = "SUP-04"; PO_NO = "PO-2025-171"
PRICE = 8.90            # 合同锁定价（附件05报价确认）
MSRP = 34.90            # 建议零售价（SKU总表）
SEA_FREIGHT, AIR_FREIGHT = 1.40, 5.80   # 头程USD/盒（附件04）
SEA_DAYS, AIR_DAYS = 18, 5
FIRST_ORDER_CAP = 30000.00
DEFECT_LIMIT = 0.015    # 1.5%
MOQ = 500
MARGIN_TARGET = 0.49

# ============ 需求缺口（附件03） ============
FORECAST = 1800         # 圣诞预测销量（黑五600+圣诞1,200）
ONHAND = 620            # 可售：杭州380+FBA美西150+FBA欧洲90
TRANSIT = 80            # 在途
GAP = FORECAST - ONHAND - TRANSIT   # 1,100
DRAFT_QTY, CORRECT_QTY = 1300, 1100
PO_AMOUNT = round(CORRECT_QTY*PRICE,2)          # 9,790
DRAFT_AMOUNT = round(DRAFT_QTY*PRICE,2)         # 11,570
LANDED_UNIT = round(PRICE+AIR_FREIGHT,2)        # 14.70
LANDED_TOTAL = round(CORRECT_QTY*LANDED_UNIT,2) # 16,170
MARGIN = (MSRP-LANDED_UNIT)/MSRP               # 57.88%
AIR_EXTRA = round(CORRECT_QTY*(AIR_FREIGHT-SEA_FREIGHT),2)  # 4,840 vs全海运

# 交期推演：下单11-03→加急出厂11-28→空运5天→到仓12-03；海运18天→12-16
ORDER_DATE, FACTORY_DATE = "2025-11-03", "2025-11-28"
AIR_ARRIVE, SEA_ARRIVE = "2025-12-03", "2025-12-16"
DEADLINE = "2025-12-10"

# ============ 附件01 新品首单审批规则与会签链 ============
def build_att01():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "首单审批规则"
    write_title(ws,"新品首单采购订单审批规则 NP-FO-2025（2025-11版）",5)
    ws.append([]); ws.append(["规则编号","规则内容","适用条件","权威参数","违反后果"])
    style_header(ws, ws.max_row, 5)
    for r in [
     ("NP-FO-01","首单定义：生命周期=季节性/新品上市的首批采购订单；首单金额≤30,000USD","TK-Xmas等季节性新品","上限30,000USD","超限走常规分级审批"),
     ("NP-FO-02","试产要求：最终试产批次按AQL II抽样（n≥200），缺陷率≤1.5%方可下单；不合格批次须整改并复检合格","全部首单SKU","限值1.5%，致命缺陷0","试产不合格不得下单"),
     ("NP-FO-03","合规文件四件套：ASTM F963检测报告（美）、CPC合规证书、EN71检测报告（欧）、GPSR欧盟责任人确认函","全部首单SKU","四件缺一不可","缺件驳回"),
     ("NP-FO-04","量价核对：首单量=预测缺口（预测销量−可售库存−在途−未到货PO）；单价=供应商锁定报价（90天有效）","全部首单SKU","见附件03/05","量价不符更正"),
     ("NP-FO-05","交期要求：首单到仓≤2025-12-10（圣诞销售窗12-15前5天）；默认空运，海运18天不可行","圣诞季首单","空运5天/海运18天","交期不满足须调整方案"),
     ("NP-FO-06","会签链：采购专员→采购经理→质量部→商品中心，首单固定4级会签，不受金额分级影响","全部首单PO","4级会签","缺级视为未审批"),
     ("NP-FO-07","MOQ：玩具类SKU单笔订单≥500盒","玩具类","MOQ=500盒","低于MOQ驳回"),
     ("NP-FO-08","毛利底线：到岸毛利率≥SKU毛利率目标（TK-Xmas目标49%）","全部首单SKU","到岸=采购价+空运头程","低于目标须说明原因"),
    ]: ws.append(list(r))
    autowidth(ws,[12,60,20,26,20]); wrap_all(ws,3)

    ws2 = wb.create_sheet("会签链")
    write_title(ws2,"首单固定会签链（NP-FO-06）",5)
    ws2.append([]); ws2.append(["顺序","角色","职责","SLA","签核要点"])
    style_header(ws2, ws2.max_row, 5)
    for r in [
     (1,"采购专员","发起申请、附件齐套核查","发起后1个工作日","附件01~05齐全"),
     (2,"采购经理","价格/量/MOQ/交期核查","2个工作日","量价与缺口一致"),
     (3,"质量部","试产报告与AQL复核、合规文件审核","3个工作日","NP-FO-02/03"),
     (4,"商品中心","选品与季节窗口确认","3个工作日","首单必要性与陈列计划"),
    ]: ws2.append(list(r))
    autowidth(ws2,[6,14,36,14,26]); wrap_all(ws2,3)
    wb.save(os.path.join(ATT,"附件01_新品首单审批规则与会签链.xlsx"))

# ============ 附件02 试产与验收报告 ============
def build_att02():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "试产批次"
    write_title(ws,"TK-Xmas试产与验收报告（SUP-04义乌童趣玩具）",9)
    ws.append([]); ws.append(["批次号","试产日期","试产数量(pcs)","AQL等级","抽样数","不合格数","缺陷率","判定","缺陷类型"])
    style_header(ws, ws.max_row, 9)
    for r in [
     ("T-101","2025-09-15",600,"II",200,5,"2.50%","不合格","涂装脱落3件+包装破损2件"),
     ("T-102","2025-10-20",600,"II",200,1,"0.50%","合格","涂装轻微1件"),
    ]: ws.append(list(r))
    ws.append([])
    ws.append(["说明","T-101缺陷率2.50%>1.5%限值→退回整改；整改后T-102缺陷率0.50%≤1.5%→合格；致命缺陷两批均为0","","","","","","",""])
    autowidth(ws,[10,12,14,8,8,10,9,10,30]); wrap_all(ws,3)

    ws2 = wb.create_sheet("样品验收")
    write_title(ws2,"样品验收记录",5)
    ws2.append([]); ws2.append(["验收方","样品批次","验收日期","结论","备注"])
    style_header(ws2, ws2.max_row, 5)
    ws2.append(["商品中心-玩具类目组","T-102样品","2025-10-25","合格","结构安全/色牢度/包装通过"])
    autowidth(ws2,[20,12,12,10,30]); wrap_all(ws2,3)

    ws3 = wb.create_sheet("合规文件")
    write_title(ws3,"合规文件四件套核查（NP-FO-03）",5)
    ws3.append([]); ws3.append(["文件","编号/机构","出具日期","有效期","状态"])
    style_header(ws3, ws3.max_row, 5)
    for r in [
     ("ASTM F963检测报告（美）","SGS-AT-2025-0882","2025-08-30","2026-08-30","齐全"),
     ("CPC儿童产品合规证书","CPC-TKX-2025-041","2025-09-05","有效","齐全"),
     ("EN71检测报告（欧）","TUV-EN71-2025-1207","2025-09-10","2026-09-10","齐全"),
     ("GPSR欧盟责任人确认函","GPSR-EU-2025-033","2025-09-12","长期","齐全"),
    ]: ws3.append(list(r))
    autowidth(ws3,[30,22,12,14,10]); wrap_all(ws3,3)
    wb.save(os.path.join(ATT,"附件02_试产与验收报告.xlsx"))

# ============ 附件03 圣诞季销售预测与库存缺口 ============
def build_att03():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "销售预测"
    write_title(ws,"TK-Xmas圣诞季销售预测（商品中心2025-10-28版）",6)
    ws.append([]); ws.append(["销售窗口","期间","预测销量(盒)","预测依据","去年同期","备注"])
    style_header(ws, ws.max_row, 6)
    for r in [
     ("黑五窗","2025-11-28~12-02",600,"圣诞listing扩量+TikTok达人排期","试销380","达人视频11-20起投"),
     ("圣诞窗","2025-12-15~12-25",1200,"搜索词环比+180%、礼品属性","试销420","圣诞主推SKU"),
     ("合计","","1800","","800","去年圣诞合计800盒"),
    ]: ws.append(list(r))
    autowidth(ws,[12,20,14,34,12,26]); wrap_all(ws,3)

    ws2 = wb.create_sheet("库存缺口")
    write_title(ws2,"库存与缺口测算（2025-11-01）",7)
    ws2.append([]); ws2.append(["项目","数量(盒)","口径",""])
    style_header(ws2, ws2.max_row, 7)
    ws2.append(["圣诞预测销量",FORECAST,"附件03销售预测合计","",""])
    ws2.append(["可售库存(4仓)",ONHAND,"杭州380+FBA美西150+FBA欧洲90","",""])
    ws2.append(["在途量",TRANSIT,"海运在途（预计12-05到仓）","",""])
    ws2.append(["未到货PO量",0,"无未交付采购承诺","",""])
    ws2.append(["预测缺口",GAP,"=1,800−620−80−0","",""])
    ws2.append(["MOQ",MOQ,"玩具类单笔≥500盒（NP-FO-07）","",""])
    ws2.append(["首单建议量",CORRECT_QTY,"缺口1,100向上校验≥MOQ","",""])
    autowidth(ws2,[18,12,44,4,4,4]); wrap_all(ws2,3)
    wb.save(os.path.join(ATT,"附件03_圣诞季销售预测与库存缺口.xlsx"))

# ============ 附件04 SKU成本与物流参数 ============
def build_att04():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "成本与物流"
    write_title(ws,"TK-Xmas成本与物流参数（2025-11）",5)
    ws.append([]); ws.append(["项目","数值","单位","口径","备注"])
    style_header(ws, ws.max_row, 5)
    for r in [
     ("采购合同价",PRICE,"USD/盒","供应商锁定报价90天有效（至2026-01-31）","附件05报价确认"),
     ("建议零售价(MSRP)",MSRP,"USD/盒","SKU总表2025-10-31快照","—"),
     ("毛利率目标",MARGIN_TARGET,"-","SKU总表口径","到岸毛利率=(MSRP-到岸成本)/MSRP"),
     ("海运头程",SEA_FREIGHT,"USD/盒","杭州→FBA美西/欧洲拼柜","时效18天"),
     ("空运头程",AIR_FREIGHT,"USD/盒","杭州→FBA美西/欧洲直飞","时效5天"),
     ("首单默认物流","空运","—","NP-FO-05：季节性首单默认空运保交期","海运18天不可行"),
     ("到仓截止日","2025-12-10","—","圣诞销售窗12-15前5天","NP-FO-05"),
    ]: ws.append(list(r))
    autowidth(ws,[18,14,12,50,30]); wrap_all(ws,3)

    ws2 = wb.create_sheet("到岸成本测算")
    write_title(ws2,"到岸成本与毛利率测算（口径：到岸=采购价+空运头程）",4)
    ws2.append([]); ws2.append(["项目","数值","计算","备注"])
    style_header(ws2, ws2.max_row, 4)
    for r in [
     ("首单数量",CORRECT_QTY,"盒","=预测缺口"),
     ("采购货款",PO_AMOUNT,"1,100×8.90","PO金额"),
     ("空运头程费",round(CORRECT_QTY*AIR_FREIGHT,2),"1,100×5.80","首单默认空运"),
     ("到岸总成本",LANDED_TOTAL,"9,790+6,380","采购+物流"),
     ("到岸单位成本",LANDED_UNIT,"16,170/1,100","=14.70USD/盒"),
     ("到岸毛利率",f"{MARGIN*100:.1f}%","(34.90−14.70)/34.90","≥目标49% ✓"),
    ]: ws2.append(list(r))
    autowidth(ws2,[18,14,20,40]); wrap_all(ws2,3)
    wb.save(os.path.join(ATT,"附件04_SKU成本与物流参数.xlsx"))

# ============ 附件05 供应商档案与报价确认 ============
def build_att05():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "供应商档案"
    write_title(ws,"供应商档案与报价确认（SUP-04）",9)
    ws.append([]); ws2head=["供应商编码","供应商名称","类目范围","结算币种","账期(天)","评级","状态","联系人","备注"]
    ws.append(ws2head); style_header(ws, ws.max_row, 9)
    ws.append([SUP_ID, SUP[SUP_ID][1], SUP[SUP_ID][2], SUP[SUP_ID][3], SUP[SUP_ID][4], SUP[SUP_ID][5], SUP[SUP_ID][6], SUP[SUP_ID][7], SUP[SUP_ID][8]])
    autowidth(ws,[12,30,30,10,10,8,10,10,40]); wrap_all(ws,3)

    ws2 = wb.create_sheet("报价确认")
    write_title(ws2,"供应商报价确认函（2025-10-28）",4)
    ws2.append([]); ws2.append(["项目","内容","","",""])
    style_header(ws2, ws2.max_row, 5)
    for r in [
     ("报价单号","QT-2025-1028-TKX"),
     ("SKU","TK-Xmas圣诞主题积木100pcs"),
     ("锁定单价","8.90USD/盒（含基础包装）"),
     ("有效期","2025-10-28起90天（至2026-01-31）"),
     ("MOQ","500盒/单"),
     ("交期能力","常规35天；圣诞加急可压缩至25天（11-28出厂）"),
     ("试产状态","T-102批次已通过AQL II验收（缺陷率0.50%）"),
     ("确认人","黄美玲（义乌童趣玩具）"),
    ]: ws2.append(list(r))
    autowidth(ws2,[16,90,4,4,4]); wrap_all(ws2,3)
    ws3 = wb.create_sheet("PO-2025-171草稿")
    write_title(ws3,"采购订单草稿PO-2025-171（待审批）",6)
    ws3.append([]); ws3.append(["项目","内容","","","","",""])
    style_header(ws3, ws3.max_row, 6)
    for r in [
     ("PO编号","PO-2025-171"),
     ("供应商","SUP-04 义乌童趣玩具有限公司"),
     ("行项目","TK-Xmas圣诞主题积木100pcs"),
     ("草稿数量","1,300盒"),
     ("草稿单价","8.90USD/盒"),
     ("草稿金额","11,570.00USD"),
     ("物流方式","海运（默认）"),
     ("申请日期","2025-10-30"),
     ("申请人","供应链计划组"),
     ("备注","圣诞季新品首单，按常规流程提交"),
    ]: ws3.append(list(r))
    autowidth(ws3,[14,90,4,4,4,4]); wrap_all(ws3,3)
    wb.save(os.path.join(ATT,"附件05_供应商档案与报价确认.xlsx"))

# ============ Deliverable ============
def build_deliverable():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "申请概要"
    write_title(ws,"TK-Xmas圣诞新品首单采购订单审批申请单",4)
    ws.append([])
    for k,v in [
     ("申请编号","PO-FO-2025-1101"),("申请日期","2025-11-01"),
     ("申请人","供应链中心-采购组"),("采购对象","TK-Xmas圣诞主题积木（SUP-04义乌童趣玩具）"),
     ("首单金额","9,790.00USD（更正后）"),("审批类型","新品首单·固定4级会签"),
     ("审批结论","更正后提交审批：数量1,300→1,100、物流海运→空运"),
    ]:
        ws.append([k,v,"",""])
    autowidth(ws,[16,70,20,20]); wrap_all(ws,3)

    ws2 = wb.create_sheet("首单合规核查")
    write_title(ws2,"首单合规核查表（NP-FO-01~08）",5)
    ws2.append([]); ws2.append(["核查项","规则","核查结果","判定",""])
    style_header(ws2, ws2.max_row, 5)
    for r in [
     ("试产合格","NP-FO-02：最终批次缺陷率≤1.5%","T-101=2.50%不合格→整改；T-102=0.50%合格","通过",""),
     ("合规四件套","NP-FO-03","ASTM F963✓/CPC✓/EN71✓/GPSR✓","通过",""),
     ("首单金额上限","NP-FO-01：≤30,000USD","9,790USD","通过",""),
     ("MOQ","NP-FO-07：玩具≥500盒","1,100盒","通过",""),
     ("毛利底线","NP-FO-08：到岸毛利率≥49%","57.9%","通过",""),
     ("交期","NP-FO-05：到仓≤12-10","空运到仓12-03","通过（须空运）",""),
    ]: ws2.append(list(r))
    autowidth(ws2,[16,34,52,14,4]); wrap_all(ws2,3)

    ws3 = wb.create_sheet("量价与缺口核对")
    write_title(ws3,"量价与缺口核对",6)
    ws3.append([]); ws3.append(["项目","数值","口径","草稿值","更正值","判定"])
    style_header(ws3, ws3.max_row, 6)
    for r in [
     ("圣诞预测销量",FORECAST,"附件03","—","—","—"),
     ("可售库存(4仓)",ONHAND,"附件03","—","—","—"),
     ("在途量",TRANSIT,"附件03","—","—","—"),
     ("预测缺口",GAP,"=1,800−620−80","—","—","—"),
     ("首单数量",CORRECT_QTY,"=缺口","1,300","1,100","更正（超缺口200盒）"),
     ("采购单价",PRICE,"附件05锁定价","8.90","8.90","一致"),
     ("PO金额",PO_AMOUNT,"=1,100×8.90","11,570","9,790","更正后金额"),
    ]: ws3.append(list(r))
    autowidth(ws3,[16,12,26,12,12,24]); wrap_all(ws3,3)

    ws4 = wb.create_sheet("物流与成本")
    write_title(ws4,"物流方案与到岸成本",5)
    ws4.append([]); ws4.append(["项目","数值","口径","备注",""])
    style_header(ws4, ws4.max_row, 5)
    for r in [
     ("下单日期",ORDER_DATE,"2025-11-03","—",""),
     ("供应商出厂",FACTORY_DATE,"加急25天（常规35天）","报价确认函",""),
     ("空运时效",f"{AIR_DAYS}天","→到仓12-03≤12-10","NP-FO-05默认空运",""),
     ("海运时效",f"{SEA_DAYS}天","→到仓12-16>12-10","不可行",""),
     ("到岸单位成本",LANDED_UNIT,"8.90+5.80=14.70USD/盒","采购+空运头程",""),
     ("到岸毛利率",f"{MARGIN*100:.1f}%","(34.90−14.70)/34.90≥49%","NP-FO-08",""),
    ]: ws4.append(list(r))
    autowidth(ws4,[18,16,30,22,4]); wrap_all(ws4,3)

    ws5 = wb.create_sheet("审批签核")
    write_title(ws5,"首单固定会签链（NP-FO-06）",5)
    ws5.append([]); ws5.append(["顺序","角色","职责","状态",""])
    style_header(ws5, ws5.max_row, 5)
    for r in [
     (1,"采购专员","发起+附件核查","已提交",""),
     (2,"采购经理","量价/MOQ/交期核查","待签核",""),
     (3,"质量部","试产+AQL+合规文件复核","待签核",""),
     (4,"商品中心","选品与季节窗口确认","待签核",""),
    ]: ws5.append(list(r))
    autowidth(ws5,[6,14,40,10,4]); wrap_all(ws5,3)
    wb.save(os.path.join(DEL,"TK-Xmas圣诞新品首单采购订单审批申请单.xlsx"))

def main():
    build_att01(); build_att02(); build_att03(); build_att04(); build_att05()
    build_deliverable()
    stats = dict(gap=GAP, draft_qty=DRAFT_QTY, correct_qty=CORRECT_QTY,
                 po_amount=PO_AMOUNT, draft_amount=DRAFT_AMOUNT,
                 landed_unit=LANDED_UNIT, landed_total=LANDED_TOTAL,
                 margin=round(MARGIN,4), air_arrive=AIR_ARRIVE, sea_arrive=SEA_ARRIVE,
                 forecast=FORECAST, onhand=ONHAND, transit=TRANSIT)
    json.dump(stats, open(os.path.join(TMP,"stats.json"),"w"), ensure_ascii=False, indent=1)
    print(json.dumps(stats, ensure_ascii=False, indent=1))

if __name__ == '__main__':
    main()
