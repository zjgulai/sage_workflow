#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7705056016502066984 采购订单管理工作流 > 提交采购订单审批
场景：双11备货PO批量审批（6张草稿PO，覆盖纸品/喂养/家居/出行/服饰/洗护6家供应商）
生成 attachments 5份 + deliverables 1份 + tmp/stats.json
所有数字可由附件复算：需求测算口径/合同价/MOQ/审批分级全部显式给出。
"""
import json, os, sys, math
sys.path.insert(0, "/Users/pray/project/xpert/tmp")
sys.path.insert(0, "/Users/pray/project/xpert/tmp/wave20")
import openpyxl
from xlsx_common import style_header, autowidth, write_title, wrap_all
from po_common import (SKUS, SKU, SUPPLIERS, SUP, SNAP, onhand, transit, weekly,
                       forecast_demand, net_demand, suggested_qty, moq_for,
                       cost, name, unit, lifecycle, line_amount, promo_coef,
                       TARGET_WEEKS, COEF_NORMAL, COEF_SEASONAL)

BASE = "/Users/pray/project/xpert/answers/7705056016502066984"
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

ASOF = "2025-11-01"

# ============ 未到货PO量（附件05台账口径，2025-11-01已下单未发货） ============
OPEN_PO = {'BB-1000': 60, 'CM-90': 120, 'NP-01': 180, 'BS-4P': 220}
# 其余SKU未到货PO=0

# ============ 需求测算表SKU范围（=草稿PO涉及+零需求对照） ============
DEMAND_SKUS = [
 'NB-DB01','NB-DB02','NB-Pull','FW-80',          # SUP-01
 'PT-03','SC-250','FM-02','BF-150','BF-250',     # SUP-02
 'CM-90','SW-01','MP-60','NP-01','BS-4P',        # SUP-03
 'BB-1000','MB-300',                            # SUP-07
 'CM-Winter','BB-Rain','HT-01',                 # SUP-05
 'BS-300','CM-50',                              # SUP-06
]

def demand_row(code):
    oh, tr, w = onhand(code), transit(code), weekly(code)
    coef = promo_coef(code)
    pred = forecast_demand(code)
    opo = OPEN_PO.get(code, 0)
    net = net_demand(code, opo)
    sugg = suggested_qty(code, opo)
    return dict(code=code, name=name(code), life=lifecycle(code), unit=unit(code),
                price=cost(code), supplier=next(s[0] for s in SUPPLIERS if code in SUP_SKU_MAP[s[0]]),
                weekly=w, weeks=TARGET_WEEKS, coef=coef, pred=pred,
                onhand=oh, transit=tr, open_po=opo, net=net, moq=moq_for(cost(code)), sugg=sugg)

# SKU→供应商映射（附件02价目表同口径）
SUP_SKU_MAP = {
 'SUP-01': ['NB-DB01','NB-DB02','NB-Pull','FW-80'],
 'SUP-02': ['PT-03','SC-250','FM-02','BF-150','BF-250'],
 'SUP-03': ['CM-90','SW-01','MP-60','NP-01','BS-4P'],
 'SUP-04': ['TK-100','TK-Xmas','SW-60'],
 'SUP-05': ['CM-Winter','BB-Rain','HT-01'],
 'SUP-06': ['BS-300','CM-50'],
 'SUP-07': ['BB-1000','MB-300','CS-200'],
}

DEMAND = {c: demand_row(c) for c in DEMAND_SKUS}
for c in DEMAND_SKUS:
    DEMAND[c]['supplier'] = next(s for s, skus in SUP_SKU_MAP.items() if c in skus)

# ============ 草稿PO包（附件04）：(po_no, supplier, lines[(sku, draft_qty, draft_price)]) ============
DRAFT_POS = [
 ('PO-2025-161','SUP-01',[
   ('NB-DB01',4000,3.20),('NB-DB02',1000,3.80),('NB-Pull',1900,4.10),('FW-80',3000,1.10)]),
 ('PO-2025-162','SUP-02',[
   ('PT-03',2800,8.40),('SC-250',1800,3.30),('FM-02',800,24.00),('BF-150',800,2.40),('BF-250',2000,2.80)]),
 ('PO-2025-163','SUP-03',[
   ('CM-90',2140,38.00),('SW-01',2500,7.80),('MP-60',60,2.80)]),
 ('PO-2025-164','SUP-07',[
   ('BB-1000',1980,86.00),('MB-300',760,45.00)]),
 ('PO-2025-165','SUP-06',[
   ('BS-300',6000,2.20),('CM-50',4000,1.60)]),
 ('PO-2025-166','SUP-05',[
   ('CM-Winter',700,5.20),('BB-Rain',100,3.50),('HT-01',2700,9.50)]),
]

def draft_po_amount(po):
    return sum(line_amount(q,p) for _,q,p in po[2])

# ============ 审批分级规则（附件01） ============
# T1 <30,000 → 采购经理；T2 30,000~150,000 → 采购经理+采购总监；T3 ≥150,000 → 采购总监+财务总监+总经理
def tier(amount):
    if amount < 30000: return 'T1'
    if amount < 150000: return 'T2'
    return 'T3'
TIER_CHAIN = {
 'T1': '采购经理（1级签批）',
 'T2': '采购经理复核 → 采购总监审批（2级）',
 'T3': '采购总监 → 财务总监 → 总经理（3级）',
}

# ============ 更正后PO（golden口径） ============
# 判定规则：qty须=建议采购量；price须=合同价；供应商状态=正常；net=0→删行
CORRECTED = {
 'PO-2025-161': [('NB-DB02',1000,3.80),('NB-Pull',1900,4.10)],
 'PO-2025-162': [('PT-03',2800,8.40),('SC-250',1800,3.20),('FM-02',800,24.00),('BF-150',800,2.40),('BF-250',1400,2.80)],
 'PO-2025-163': [('CM-90',2020,38.00),('SW-01',1200,7.80),('MP-60',900,2.80)],
 'PO-2025-164': [('BB-1000',1980,86.00),('MB-300',760,45.00)],
 'PO-2025-165': [],   # 整单驳回
 'PO-2025-166': [('CM-Winter',700,5.20),('BB-Rain',100,3.50),('HT-01',2700,9.50)],
}
CORR_AMOUNT = {po: sum(line_amount(q,p) for _,q,p in lines) for po,lines in CORRECTED.items()}
APPROVED_TOTAL = sum(CORR_AMOUNT.values())

# ============ 附件01 采购订单审批规则与审批链 ============
def build_att01():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "审批规则PO-APR"
    write_title(ws, "采购订单审批规则 PO-APR-2025（2025-11版）", 5)
    ws.append([]); ws.append(["规则编号","规则内容","适用条件","权威参数","违反后果"])
    style_header(ws, ws.max_row, 5)
    rules = [
     ("PO-APR-01","PO金额分级审批：按更正后PO总金额（USD）定级","全部采购订单","T1<30,000→采购经理1级；T2 30,000≤金额<150,000→采购经理复核+采购总监；T3≥150,000→采购总监+财务总监+总经理3级","越级提交退回"),
     ("PO-APR-02","行项目数量必须等于《备货采购需求测算表》建议采购量；净需求=0的SKU不得下单","备货类PO","见附件03测算口径","数量不符退回更正"),
     ("PO-APR-03","申报单价必须等于供应商合同价目表价格；偏差>±3%须走价格例外流程（采购总监+财务会签，周期+5工作日）","全部行项目","合同价见附件02，允许±3%容差","超3%未走例外→驳回"),
     ("PO-APR-04","供应商状态=冻结/黑名单时，其名下PO一律不得提交审批","全部PO","冻结清单见附件02状态列","整单驳回"),
     ("PO-APR-05","MOQ校验：按申报单价分档——≥$30→20件；$10~$30→50件；<$10→100件；不足MOQ的行项目删除或并单","全部行项目","单位=SKU销售单位","低于MOQ行项目驳回"),
     ("PO-APR-06","结算币种=USD；付款条款按供应商档案账期执行；预付款比例按合同（默认30%）","全部PO","汇率不涉及（USD计价）","—"),
     ("PO-APR-07","季节性SKU（生命周期=季节性）大促系数=0.8，其余=1.25；目标覆盖周数=8周","需求测算","见附件03口径说明","测算口径错误→测算表作废重算"),
     ("PO-APR-08","驳回/更正后须由原申请人复核并重新提交，审批链重新计时","全部驳回件","—","—"),
    ]
    for r in rules: ws.append(list(r))
    autowidth(ws,[14,52,16,40,22]); wrap_all(ws,3)

    ws2 = wb.create_sheet("审批链明细")
    write_title(ws2,"分级审批链与签核职责（PO-APR-01）",5)
    ws2.append([]); ws2.append(["层级","金额区间(USD)","审批角色","SLA","签核要点"])
    style_header(ws2, ws2.max_row, 5)
    for r in [
     ("T1","<30,000","采购经理","1个工作日","核对附件03测算一致性、合同价、MOQ"),
     ("T2","30,000~150,000","采购经理复核→采购总监","2个工作日","复核行项目+金额合理性+供应商账期"),
     ("T3",">=150,000","采购总监→财务总监→总经理","3个工作日","追加现金流与大额采购合规审查"),
    ]: ws2.append(list(r))
    autowidth(ws2,[8,18,30,14,40]); wrap_all(ws2,3)

    ws3 = wb.create_sheet("价格偏差处理")
    write_title(ws3,"申报单价偏差判定（PO-APR-03）",4)
    ws3.append([]); ws3.append(["偏差幅度","判定","处理路径",""])
    style_header(ws3, ws3.max_row, 4)
    for r in [
     ("|申报价-合同价|/合同价 ≤3%","允许","按申报价执行，备注偏差原因"),
     (">3% 且供应商发出涨价函/议价纪要","价格例外","采购总监+财务会签，周期+5工作日"),
     (">3% 且无涨价依据","驳回更正","改回合同价后重新提交"),
    ]: ws3.append(list(r))
    autowidth(ws3,[34,12,34,4]); wrap_all(ws3,3)
    wb.save(os.path.join(ATT,"附件01_采购订单审批规则与审批链.xlsx"))

# ============ 附件02 供应商档案与合同价目 ============
def build_att02():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "供应商档案"
    write_title(ws,"供应商档案（2025-11-01快照）",9)
    ws.append([]); ws.append(["供应商编码","供应商名称","类目范围","结算币种","账期(天)","评级","状态","联系人","备注"])
    style_header(ws, ws.max_row, 9)
    for s in SUPPLIERS: ws.append(list(s))
    autowidth(ws,[12,30,30,10,10,8,10,10,36]); wrap_all(ws,3)

    ws2 = wb.create_sheet("合同价目表")
    write_title(ws2,"采购合同价目表（USD/销售单位，有效期2025-10-01~2026-03-31）",5)
    ws2.append([]); ws2.append(["SKU编码","商品名称","供应商","合同价(USD)","销售单位"])
    style_header(ws2, ws2.max_row, 5)
    for c in DEMAND_SKUS:
        sup = DEMAND[c]['supplier']
        ws2.append([c, name(c), SUP[sup][1], cost(c), unit(c)])
    autowidth(ws2,[12,22,30,12,10]); wrap_all(ws2,3)
    wb.save(os.path.join(ATT,"附件02_供应商档案与合同价目.xlsx"))

# ============ 附件03 备货采购需求测算表 ============
def build_att03():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "需求测算"
    write_title(ws,"双11备货采购需求测算表（基准日2025-11-01，计划部2025-10-30版）",14)
    ws.append([]); ws.append(["SKU编码","商品名称","供应商","生命周期","单位","合同价USD",
        "周均销量","目标周数","大促系数","预测需求量","可售库存(4仓)","在途量","未到货PO量","净需求量"])
    style_header(ws, ws.max_row, 14)
    for c in DEMAND_SKUS:
        d = DEMAND[c]
        ws.append([c,d['name'],SUP[d['supplier']][1],d['life'],d['unit'],d['price'],
                   d['weekly'],d['weeks'],d['coef'],d['pred'],d['onhand'],d['transit'],d['open_po'],d['net']])
    ws.append([])
    ws.append(["","合计/说明","","","","","","","","","","","",""])
    autowidth(ws,[12,20,26,10,8,10,10,9,9,11,13,9,12,10]); wrap_all(ws,3)

    ws2 = wb.create_sheet("建议采购量与MOQ")
    write_title(ws2,"建议采购量（=净需求向上取整到MOQ整数倍）",7)
    ws2.append([]); ws2.append(["SKU编码","净需求量","MOQ","MOQ档位","建议采购量","单价USD","建议金额USD"])
    style_header(ws2, ws2.max_row, 7)
    for c in DEMAND_SKUS:
        d = DEMAND[c]
        ws2.append([c,d['net'],d['moq'],
                    f"单价{d['price']}USD→{'≥30档20件' if d['moq']==20 else '10~30档50件' if d['moq']==50 else '<10档100件'}",
                    d['sugg'],d['price'],line_amount(d['sugg'],d['price']) if d['sugg'] else 0])
    autowidth(ws2,[12,10,8,20,12,10,14]); wrap_all(ws2,3)

    ws3 = wb.create_sheet("口径说明")
    write_title(ws3,"需求测算口径（权威定义）",2)
    ws3.append([]); ws3.append(["项目","口径"])
    style_header(ws3, ws3.max_row, 2)
    for k,v in [
     ("目标覆盖周数","8周（双11 11-08~21 + 黑五11-28~12-02 + 圣诞12-15~25窗口）"),
     ("大促系数","生命周期=季节性→0.8；成长期/成熟期→1.25（PO-APR-07）"),
     ("预测需求量","round(周均销量×8×大促系数)，四舍五入取整"),
     ("可售库存(4仓)","杭州仓+FBA美西+FBA欧洲+墨西哥海外仓合计；在途量单列不计入可售"),
     ("未到货PO量","已下单未发货承诺量，取自附件05台账（2025-11-01）"),
     ("净需求量","max(0, 预测需求量−可售库存−在途量−未到货PO量)"),
     ("建议采购量","净需求量向上取整到MOQ整数倍；净需求=0→建议采购量=0"),
     ("MOQ","按申报单价USD：≥30→20件；10~30→50件；<10→100件（PO-APR-05）"),
     ("库存数据源","库存快照2025-10-31（SKU总表口径），周均销量=近4周日均出库件数"),
     ("未到货PO来源","PO-2025-148(SUP-07/BB-1000余60)、PO-2025-149(SUP-03/CM-90余120)、PO-2025-152(SUP-03/NP-01余180、BS-4P余220)；其余SKU=0"),
    ]: ws3.append([k,v])
    autowidth(ws3,[18,90]); wrap_all(ws3,3)
    wb.save(os.path.join(ATT,"附件03_双11备货采购需求测算表.xlsx"))

# ============ 附件04 采购订单草稿包 ============
def build_att04():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "PO草稿包"
    write_title(ws,"采购订单草稿包（申请人：供应链计划组，2025-10-30提交，待审批）",9)
    ws.append([]); ws.append(["PO编号","供应商","行项目数","草稿金额USD","申请日期","申请人","状态","备注",""])
    style_header(ws, ws.max_row, 9)
    for po_no, sup, lines in DRAFT_POS:
        ws.append([po_no, SUP[sup][1], len(lines), sum(line_amount(q,p) for _,q,p in lines), "2025-10-30",
                   "供应链计划组-陈立", "待审批", "双11备货批次", ""])
    ws.append([])
    total_draft = sum(line_amount(q,p) for _,_,lines in DRAFT_POS for _,q,p in lines)
    ws.append(["草稿包合计","","","",total_draft,"","","",""])
    autowidth(ws,[14,30,10,14,12,20,10,16,4]); wrap_all(ws,3)

    ws2 = wb.create_sheet("行项目明细")
    write_title(ws2,"PO行项目明细（草稿申报值）",8)
    ws2.append([]); ws2.append(["PO编号","SKU编码","商品名称","草稿数量","草稿单价USD","草稿金额USD","供应商合同价USD","单价偏差%"])
    style_header(ws2, ws2.max_row, 8)
    for po_no, sup, lines in DRAFT_POS:
        for sku, q, p in lines:
            from decimal import Decimal, ROUND_HALF_UP
            dev_pct = (Decimal(str(p))-Decimal(str(cost(sku))))/Decimal(str(cost(sku)))*100
            dev_s = str(dev_pct.quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))
            sign = '+' if dev_pct > 0 else ''
            ws2.append([po_no, sku, name(sku), q, p, line_amount(q,p), cost(sku),
                        f"{sign}{dev_s}%" if abs(dev_pct)>Decimal('0.005') else "0.00%"])
    autowidth(ws2,[14,12,20,10,13,13,15,11]); wrap_all(ws2,3)
    wb.save(os.path.join(ATT,"附件04_采购订单草稿包.xlsx"))

# ============ 附件05 在途与未到货PO台账 ============
def build_att05():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "未到货PO台账"
    write_title(ws,"在途与未到货PO台账（2025-11-01）",9)
    ws.append([]); ws.append(["PO编号","供应商","SKU编码","商品名称","订单数量","已到货合格","未交付量","预计到仓","状态"])
    style_header(ws, ws.max_row, 9)
    rows = [
     ("PO-2025-148","SUP-07 安吉婴行出行","BB-1000","轻便婴儿车",150,90,60,"2025-11-05","部分到货-未交付60延期中"),
     ("PO-2025-149","SUP-03 中山妙眠家居","CM-90","护脊婴儿床垫",400,280,120,"2025-11-10","部分到货-未交付120延期中"),
     ("PO-2025-152","SUP-03 中山妙眠家居","NP-01","婴儿床围护栏",500,320,180,"2025-11-15","部分到货-供应商产能问题"),
     ("PO-2025-152","SUP-03 中山妙眠家居","BS-4P","婴儿床品4件套",600,380,220,"2025-11-12","部分到货-供应商产能问题"),
     ("PO-2025-152","SUP-03 中山妙眠家居","MP-60","隔尿床笠60×80",1200,1200,0,"2025-10-28","已完成"),
     ("PO-2025-140","SUP-02 深圳康喂实业","BF-150","防胀气奶瓶150ml",2000,2000,0,"2025-10-15","已完成"),
    ]
    for r in rows:
        ws.append([r[0],r[1],r[2],r[3],r[4],r[5],r[6],r[7],r[8]])
    ws.append([])
    ws.append(["口径说明","未交付量=订单数量−已到货合格（不含在途已发运量；在途量见库存快照）","","","","","","",""])
    autowidth(ws,[14,24,12,18,10,12,10,12,30]); wrap_all(ws,3)

    ws2 = wb.create_sheet("在途量口径")
    write_title(ws2,"在途量口径（与库存快照一致）",3)
    ws2.append([]); ws2.append(["项目","口径",""])
    style_header(ws2, ws2.max_row, 3)
    for r in [
     ("在途量","已发运未到仓数量，取自库存快照2025-10-31"),
     ("未到货PO量","已下单但供应商尚未发货的承诺量（本表未交付量）"),
     ("可售库存","4仓合计（杭州仓+FBA美西+FBA欧洲+墨西哥海外仓），不含在途"),
     ("覆盖关系","同一SKU的在途量与未到货PO量互不重叠，需求测算中同时扣减"),
    ]: ws2.append(list(r))
    autowidth(ws2,[14,80,4]); wrap_all(ws2,3)
    wb.save(os.path.join(ATT,"附件05_在途与未到货PO台账.xlsx"))

# ============ Deliverable ============
def build_deliverable():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "申请概要"
    write_title(ws,"双11备货采购订单审批申请单",4)
    ws.append([])
    for k,v in [
     ("申请编号","PO-APPR-2025-1101"),("申请日期","2025-11-01"),
     ("申请人","供应链中心-采购组"),("审批类型","备货类PO批量审批（6张草稿PO）"),
     ("数据基准","附件01~05（2025-11-01）"),
     ("审批结论","5张PO更正后提交审批（合计388,670USD），1张整单驳回（PO-2025-165）"),
    ]:
        ws.append([k,v,"",""])
    autowidth(ws,[16,60,20,20]); wrap_all(ws,3)

    ws2 = wb.create_sheet("分PO审批结论")
    write_title(ws2,"分PO审批结论（按更正后金额定级）",7)
    ws2.append([]); ws2.append(["PO编号","供应商","更正后行数","更正后金额USD","审批层级","审批链","结论"])
    style_header(ws2, ws2.max_row, 7)
    for po_no, sup, lines in DRAFT_POS:
        corr = CORRECTED[po_no]
        amt = CORR_AMOUNT[po_no]
        if not corr:
            ws2.append([po_no,SUP[sup][1],0,0,"—","—","驳回：供应商冻结（PO-APR-04）"])
        else:
            t = tier(amt)
            ws2.append([po_no,SUP[sup][1],len(corr),amt,t,TIER_CHAIN[t],"更正后提交审批"])
    ws2.append(["合计","","",APPROVED_TOTAL,"","","5张PO"])
    autowidth(ws2,[14,28,10,14,8,34,26]); wrap_all(ws2,3)

    ws3 = wb.create_sheet("行项目核对明细")
    write_title(ws3,"行项目核对明细（草稿值 vs 建议采购量/合同价）",10)
    ws3.append([]); ws3.append(["PO编号","SKU","商品名称","草稿数量","建议采购量","数量判定","草稿单价","合同价","价格判定","更正后金额USD"])
    style_header(ws3, ws3.max_row, 10)
    verdict_rows = []
    for po_no, sup, lines in DRAFT_POS:
        rejected = not CORRECTED[po_no]   # PO-2025-165供应商冻结整单驳回
        for sku, q, p in lines:
            d = DEMAND[sku]
            sugg = d['sugg']
            if rejected:
                ws3.append([po_no,sku,d['name'],q,sugg,"整单驳回(供应商冻结)",p,cost(sku),"—",0])
                continue
            if sugg == 0:
                qv = "删行(净需求=0)"; corr_q = 0
            elif q == sugg:
                qv = "一致"; corr_q = q
            elif q < d['moq']:
                qv = f"更正({q}<MOQ{d['moq']}且≠建议{sugg})"; corr_q = sugg
            else:
                qv = f"更正({q}→{sugg})"; corr_q = sugg
            pv = "一致" if abs(p-cost(sku))<0.005 else ("更正回合同价" if abs(p-cost(sku))/cost(sku)>0.03 else "偏差≤3%保留")
            corr_p = cost(sku) if pv != "一致" else p
            corr_amt = line_amount(corr_q, corr_p) if corr_q else 0
            ws3.append([po_no,sku,d['name'],q,sugg,qv,p,cost(sku),pv,corr_amt])
    autowidth(ws3,[14,12,18,10,12,26,11,10,14,14]); wrap_all(ws3,3)

    ws4 = wb.create_sheet("需求测算核对")
    write_title(ws4,"需求测算核对表（附件03口径复算）",11)
    ws4.append([]); ws4.append(["SKU","预测需求","可售库存","在途","未到货PO","净需求","MOQ","建议量","草稿量","差异","判定"])
    style_header(ws4, ws4.max_row, 11)
    for po_no, sup, lines in DRAFT_POS:
        for sku, q, p in lines:
            d = DEMAND[sku]
            diff = q - d['sugg']
            ws4.append([sku,d['pred'],d['onhand'],d['transit'],d['open_po'],d['net'],d['moq'],
                        d['sugg'],q,diff,"一致" if diff==0 and d['sugg']>0 else ("删行" if d['sugg']==0 else "更正")])
    autowidth(ws4,[12,10,10,8,10,9,8,9,9,8,10]); wrap_all(ws4,3)

    ws5 = wb.create_sheet("审批链与签核")
    write_title(ws5,"审批链判定与签核安排",5)
    ws5.append([]); ws5.append(["PO编号","金额USD","层级","审批链","签核状态"])
    style_header(ws5, ws5.max_row, 5)
    for po_no, sup, lines in DRAFT_POS:
        corr = CORRECTED[po_no]; amt = CORR_AMOUNT[po_no]
        if not corr:
            continue   # 驳回件由下方统一列示，避免状态重复/冲突
        t = tier(amt)
        ws5.append([po_no,amt,t,TIER_CHAIN[t],"待签核"])
    ws5.append(["驳回件","PO-2025-165","—","SUP-06苏州云舒母婴用品冻结新单（2025-09-15质量整改），BS-300/CM-50需求由替代供应商另案评估","已驳回"])
    autowidth(ws5,[14,12,8,50,16]); wrap_all(ws5,3)
    wb.save(os.path.join(DEL,"双11备货采购订单审批申请单.xlsx"))

def main():
    build_att01(); build_att02(); build_att03(); build_att04(); build_att05()
    build_deliverable()
    stats = dict(
        demand={c: DEMAND[c] for c in DEMAND_SKUS},
        draft_amounts={po[0]: sum(line_amount(q,p) for _,q,p in po[2]) for po in DRAFT_POS},
        corrected_amounts=CORR_AMOUNT, approved_total=APPROVED_TOTAL,
        tiers={po: (tier(CORR_AMOUNT[po]) if CORRECTED[po] else 'REJECT') for po in CORR_AMOUNT},
    )
    json.dump(stats, open(os.path.join(TMP,"stats.json"),"w"), ensure_ascii=False, indent=1, default=str)
    print("approved_total:", APPROVED_TOTAL)
    for po in CORR_AMOUNT: print(po, CORR_AMOUNT[po], stats['tiers'][po])

if __name__ == '__main__':
    main()
