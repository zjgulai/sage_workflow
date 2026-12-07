#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7705055989314326315 采购订单管理工作流 > 关闭采购订单
场景：PO-2025-138（SUP-01宁波禾享纸品）——NB-DB02批次B质检不合格整批拒收
      +供应商无法补货关闭余量；FW-80余量因超储关闭；PO全量关闭+质量索赔
生成 attachments 5份 + deliverables 1份 + tmp/stats.json
"""
import json, os, sys
sys.path.insert(0, "/Users/pray/project/xpert/tmp")
sys.path.insert(0, "/Users/pray/project/xpert/tmp/wave20")
import openpyxl
from xlsx_common import style_header, autowidth, write_title, wrap_all
from po_common import onhand, transit, weekly, cost, name, unit, SUP

BASE = "/Users/pray/project/xpert/answers/7705055989314326315"
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

PO_NO = "PO-2025-138"; SUP_ID = "SUP-01"
PREPAY_RATE = 0.30

# ============ PO-2025-138 行项目与批次结构 ============
# (sku, ordered, price, batches=[(batch,qty,accepted_qc,arrive_date,note)])
# accepted_qc = 验收合格入库数；拒收批次 accepted_qc=0（整批退回）
LINES = [
 ('NB-DB02', 2400, 3.80, [
   ("B-081","第一批",800,"2025-09-12",800,"合格入库"),
   ("B-082","第二批",1000,"2025-10-18",0,"抽检不合格整批拒收退回"),
   ("—","未生产",600,None,0,"供应商产线整改，无法在12-25前补货"),
 ]),
 ('FW-80', 5000, 1.10, [
   ("B-083","第一批",2000,"2025-09-20",2000,"合格入库"),
   ("—","未发货",3000,None,0,"供应商称11-15可恢复排产交付"),
 ]),
 ('NB-Pull', 1900, 4.10, [
   ("B-084","整批",1900,"2025-10-05",1900,"合格入库-已完成"),
 ]),
]

def line_sums(l):
    sku,q,p,batches = l
    ordered=q; accepted=sum(b[4] for b in batches); rejected=sum(b[2]-b[4] for b in batches if b[3])
    unshipped=sum(b[2] for b in batches if b[3] is None)
    return dict(sku=sku,ordered=ordered,price=p,accepted=accepted,rejected=rejected,unshipped=unshipped)

LS = [line_sums(l) for l in LINES]
PO_TOTAL = sum(l['ordered']*l['price'] for l in LS)          # 22,410
ACC_VALUE = sum(l['accepted']*l['price'] for l in LS)       # 13,030
REJ_VALUE = sum(l['rejected']*l['price'] for l in LS)       # 3,800
UNSHIP_VALUE = sum(l['unshipped']*l['price'] for l in LS)   # 5,580
UNSHIP_QTY = sum(l['unshipped'] for l in LS)                # 3,600
ACC_QTY = sum(l['accepted'] for l in LS)                    # 4,700
REJ_QTY = sum(l['rejected'] for l in LS)                    # 1,000

# 关闭判定
CLOSE = {  # sku -> (qty, amount, rule, reason)
 'NB-DB02': (600, round(600*3.80,2), 'PO-CL-05', '供应商产线异味整改无法在12-25前补货，书面确认'),
 'FW-80':   (3000, round(3000*1.10,2), 'PO-CL-03', '覆盖周数20.7≥阈值12周，超储'),
 'NB-Pull': (0, 0, '—', '已完成'),
}
CLOSE_TOTAL = sum(v[1] for v in CLOSE.values())             # 5,580
# 覆盖周数
FW80_COVER = (onhand('FW-80')+transit('FW-80'))/weekly('FW-80')   # 20.75
DB02_COVER_EXCL = (onhand('NB-DB02')+transit('NB-DB02'))/weekly('NB-DB02')  # 5.57
DB02_COVER_INCL = (onhand('NB-DB02')+transit('NB-DB02')+600)/weekly('NB-DB02') # 8.28
NPULL_COVER = (onhand('NB-Pull')+transit('NB-Pull'))/weekly('NB-Pull')  # 3.15

# 质检（附件02）
QC_BATCHES = [
 # (batch, sku, qty, arrive_date, sample_n, defect_n, severe_n, general_n, verdict)
 ("B-081","NB-DB02",800,"2025-09-12",160,1,0,1,"合格"),
 ("B-082","NB-DB02",1000,"2025-10-18",200,17,12,5,"不合格-整批拒收"),
 ("B-083","FW-80",2000,"2025-09-20",200,2,0,2,"合格"),
 ("B-084","NB-Pull",1900,"2025-10-05",200,1,0,1,"合格"),
]
B082_RATE = 17/200*100          # 8.5%
B082_SEVERE = 12/200*100        # 6.0%
B082_GENERAL = 5/200*100        # 2.5%

# 索赔（附件04 VB-2025）
CLAIM_REJECT = REJ_VALUE                       # 3,800 货款拒付
CLAIM_PENALTY = round(REJ_VALUE*0.05,2)        # 190 违约金5%
CLAIM_FREIGHT = 620.00                          # 退货运费（附件05凭证）
CLAIM_TOTAL = CLAIM_REJECT+CLAIM_PENALTY+CLAIM_FREIGHT   # 4,610

# 预付款
PREPAY_PAID = round(PO_TOTAL*PREPAY_RATE,2)     # 6,723
PREPAY_ALLOC = round(ACC_VALUE*PREPAY_RATE,2)   # 3,909
PREPAY_REJ = round(REJ_VALUE*PREPAY_RATE,2)     # 1,140
PREPAY_CLOSE = round(CLOSE_TOTAL*PREPAY_RATE,2) # 1,674
# 3,909+1,140+1,674 = 6,723 ✓

# ============ 附件01 PO台账与批次结构 ============
def build_att01():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "PO台账"
    write_title(ws,"采购订单台账（PO-2025-138）",10)
    ws.append([])
    for k,v in [
     ("PO编号",PO_NO),("供应商","SUP-01 宁波禾享纸品有限公司"),
     ("采购类别","双11纸品耗材备货"),("下单日期","2025-08-25"),
     ("付款条款","发货前预付30%+到货验收后付70%（账期30天）"),
     ("当前状态","部分到货（PARTIAL）"),("原预计完成","2025-11-10"),
    ]:
        ws.append([k,v,"","","","","","","","",""])
    ws.append([])
    ws.append(["PO总金额USD","",PO_TOTAL,"","已验收合格金额USD","",ACC_VALUE,"","未交付/拒收金额USD","",UNSHIP_VALUE+REJ_VALUE])
    autowidth(ws,[18,44,14,4,22,4,14,4,20,4,16]); wrap_all(ws,3)

    ws2 = wb.create_sheet("行项目与批次")
    write_title(ws2,"PO行项目与交付批次结构（2025-11-01状态）",10)
    ws2.append([]); ws2.append(["行号","SKU","商品名称","订单量","单价USD","批次","批次量","到货日期","验收合格","状态"])
    style_header(ws2, ws2.max_row, 10)
    for i,l in enumerate(LINES,1):
        sku,q,p,batches = l
        for j,b in enumerate(batches):
            bn,bn_name,bq,dt,acc,note = b
            ws2.append([i if j==0 else "",sku,name(sku),q if j==0 else "",p if j==0 else "",
                        f"{bn}({bn_name})",bq,dt or "—",acc,note])
    ws2.append([])
    ws2.append(["合计","","","",sum(l[1]*l[2] for l in LINES),"","","","","",""])
    autowidth(ws2,[6,12,20,10,10,16,10,12,10,30]); wrap_all(ws2,3)
    wb.save(os.path.join(ATT,"附件01_PO-2025-138订单台账与批次结构.xlsx"))

# ============ 附件02 验收与质检记录 ============
def build_att02():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "质检记录"
    write_title(ws,"PO-2025-138验收与质检记录（抽样口径：批量20%上限200件）",10)
    ws.append([]); ws.append(["批次","SKU","批次量","到货日期","抽样数","不合格数","缺陷率","严重缺陷数","一般缺陷数","判定"])
    style_header(ws, ws.max_row, 10)
    for b in QC_BATCHES:
        bn,sku,bq,dt,samp,dn,sn,gn,vd = b
        ws.append([bn,sku,bq,dt if isinstance(dt,str) else "—",samp,dn,f"{dn/samp*100:.2f}%",sn,gn,vd])
    ws.append([])
    ws.append(["B-082缺陷明细","NB-DB02第二批","","","","","","","",""])
    ws.append(["缺陷类型","数量","判定级别","限值","是否超标","","","","",""])
    style_header(ws, ws.max_row, 10)
    ws.append(["背胶粘性不足","12件","严重缺陷","≤1.0%(2件)","超标(6.00%)","","","","",""])
    ws.append(["尺码标识错误","5件","一般缺陷","≤2.5%(5件)","临界(2.50%)","","","","",""])
    autowidth(ws,[14,12,10,12,9,10,10,12,10,18]); wrap_all(ws,3)

    ws2 = wb.create_sheet("验收口径")
    write_title(ws2,"验收规则 VB-2025 口径",2)
    ws2.append([]); ws2.append(["项目","口径"])
    style_header(ws2, ws2.max_row, 2)
    for k,v in [
     ("抽样量","每批次按批量20%抽样，上限200件；批量<500全检"),
     ("缺陷率","不合格数/抽样数；分严重/一般两级判定"),
     ("限值","致命缺陷0件；严重缺陷≤1.0%；一般缺陷≤2.5%（占抽样数）"),
     ("判定","任一级超标→整批拒收退回供应商，不得部分入库"),
     ("已验收合格","=各批次合格入库数量合计，与附件01'验收合格'一致"),
    ]: ws2.append([k,v])
    autowidth(ws2,[14,90]); wrap_all(ws2,3)
    wb.save(os.path.join(ATT,"附件02_验收与质检记录.xlsx"))

# ============ 附件03 库存与覆盖周数测算 ============
def build_att03():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "覆盖测算"
    write_title(ws,"PO-2025-138涉及SKU库存与覆盖周数测算（基准日2025-11-01）",10)
    ws.append([]); ws.append(["SKU","商品名称","可售库存(4仓)","在途量","周均销量","覆盖周数(不含未交付)","覆盖周数(含未交付600/3000)","目标覆盖周数","阈值周数(×1.5)","判定"])
    style_header(ws, ws.max_row, 10)
    ws.append(["NB-DB02","纸尿裤夜用NB+",onhand('NB-DB02'),transit('NB-DB02'),weekly('NB-DB02'),
               round(DB02_COVER_EXCL,1),round(DB02_COVER_INCL,1),8,12,"<12周-不适用CL-03"])
    ws.append(["FW-80","婴儿湿巾80抽",onhand('FW-80'),transit('FW-80'),weekly('FW-80'),
               round(FW80_COVER,1),round(FW80_COVER,1),8,12,"≥12周-适用CL-03"])
    ws.append(["NB-Pull","拉拉裤NB",onhand('NB-Pull'),transit('NB-Pull'),weekly('NB-Pull'),
               round(NPULL_COVER,1),round(NPULL_COVER,1),8,12,"已完成-不适用"])
    ws.append([])
    ws.append(["口径","覆盖周数=(可售库存4仓+在途量+未交付PO承诺量)/周均销量；库存快照2025-10-31","","","","","","","",""])
    autowidth(ws,[12,20,14,9,10,20,20,12,14,22]); wrap_all(ws,3)
    wb.save(os.path.join(ATT,"附件03_库存与覆盖周数测算.xlsx"))

# ============ 附件04 PO关闭与质量索赔规则 ============
def build_att04():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "PO关闭规则"
    write_title(ws,"采购订单关闭规则 PO-CL-2025（2025-11版，与附件引用一致）",5)
    ws.append([]); ws.append(["规则编号","规则内容","适用条件","权威参数","违反后果"])
    style_header(ws, ws.max_row, 5)
    for r in [
     ("PO-CL-01","PO状态机：OPEN→PARTIAL→CLOSED/COMPLETED；CLOSED终态不可重开，剩余量作废","全部PO","本PO当前=PARTIAL","—"),
     ("PO-CL-02","尾差关闭：单行剩余量≤该行订单量5%","余量占比≤5%","NB-DB02余25%、FW-80余60%，不适用","—"),
     ("PO-CL-03","超储关闭：覆盖周数≥目标8周×1.5=12周时可关闭未交付量","覆盖≥12周","见附件03","跌破阈值须回购"),
     ("PO-CL-04","停售/砍单关闭","停售清单","本PO不涉及","—"),
     ("PO-CL-05","供应商无法交付关闭：供应商书面确认无法按期交付且我方无继续履约必要","须书面确认函","见附件05","无书面确认不得关闭"),
     ("PO-CL-06","混合适用：同行可多理由，按主因归类并全部列明","—","—","—"),
     ("PO-CL-07","预付款按已交付合格金额×30%核销，未交付/拒收部分对应预付30日内退回或转抵","全部PO","预付30%","未处理不得关闭"),
     ("PO-CL-08","关闭申请材料：剩余量、覆盖测算、供应商确认、财务影响、索赔测算、签核","本申请","6项","缺失退回"),
    ]: ws.append(list(r))
    autowidth(ws,[12,56,22,28,22]); wrap_all(ws,3)

    ws2 = wb.create_sheet("质量索赔规则")
    write_title(ws2,"质量验收与索赔规则 VB-2025（2025-11版）",5)
    ws2.append([]); ws2.append(["规则编号","规则内容","适用条件","权威参数","违反后果"])
    style_header(ws2, ws2.max_row, 5)
    for r in [
     ("VB-01","抽样口径：批量20%抽样上限200件，批量<500全检","全部到货批次","见附件02","—"),
     ("VB-02","缺陷限值：致命0件/严重≤1.0%/一般≤2.5%（占抽样数）","全部批次","B-082严重6.0%超标","—"),
     ("VB-03","任一级超标→整批拒收退回供应商，不得部分入库","B-082","1,000件整批拒收","—"),
     ("VB-04","拒收批次货款全额拒付，供应商承担往返运费","B-082","货款3,800USD拒付","—"),
     ("VB-05","质量违约金：拒收批次按合同价5%赔付","B-082","3,800×5%=190USD","—"),
     ("VB-06","索赔流程：验收报告+物流凭证→采购经理审核→财务总监审批→供应商对账","本次索赔","金额4,610USD","流程缺失不予受理"),
     ("VB-07","已预付对应拒收批次部分于拒收确认后30日内退回","B-082","3,800×30%=1,140USD","—"),
    ]: ws2.append(list(r))
    autowidth(ws2,[12,56,18,30,22]); wrap_all(ws2,3)

    ws3 = wb.create_sheet("审批链")
    write_title(ws3,"关闭与索赔审批链",5)
    ws3.append([]); ws3.append(["事项","金额USD","审批层级","角色","SLA"])
    style_header(ws3, ws3.max_row, 5)
    for r in [
     ("PO关闭(未交付量)",CLOSE_TOTAL,"C2","采购经理复核→采购总监","2个工作日"),
     ("质量索赔",CLAIM_TOTAL,"F2","采购经理审核→财务总监审批","3个工作日"),
    ]: ws3.append(list(r))
    autowidth(ws3,[18,12,10,34,14]); wrap_all(ws3,3)
    wb.save(os.path.join(ATT,"附件04_PO关闭与质量索赔规则.xlsx"))

# ============ 附件05 供应商整改确认与物流凭证 ============
def build_att05():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "供应商确认函"
    write_title(ws,"供应商整改与剩余量确认函（SUP-01宁波禾享纸品）",5)
    ws2_ = ws
    ws.append([]); ws.append(["日期","事项","内容","","",""])
    style_header(ws, ws.max_row, 6)
    for r in [
     ("2025-10-20","质量整改通知","B-082批次抽检不合格（缺陷率8.5%），我司启动产线异味源排查与整改","","",""),
     ("2025-10-28","整改进展","纸尿裤产线杀菌工艺与背胶供应商批次已更换，预计11月中旬恢复正常排产","","",""),
     ("2025-11-01","剩余量确认函","确认NB-DB02剩余600件无法在2025-12-25前交付；同意我方取消剩余量且不主张违约责任（供应商原因）；B-082拒收批次货款拒付+违约金5%+退货运费620USD我司确认承担","","",""),
    ]: ws.append(list(r))
    autowidth(ws,[12,16,100,4,4,4]); wrap_all(ws,3)

    ws2 = wb.create_sheet("退货物流凭证")
    write_title(ws2,"B-082批次退货物流凭证",5)
    ws2.append([]); ws2.append(["凭证号","承运商","退货数量","运费USD","日期"])
    style_header(ws2, ws2.max_row, 5)
    ws2.append(["RT-2025-1188","顺丰国际","1,000件(约1,200kg)",620.00,"2025-10-25"])
    autowidth(ws2,[14,14,20,10,12]); wrap_all(ws2,3)

    ws3 = wb.create_sheet("替代采购备忘")
    write_title(ws3,"采购部替代采购备忘（另案跟进，不影响本关闭申请）",3)
    ws3.append([]); ws3.append(["事项","内容",""])
    style_header(ws3, ws3.max_row, 3)
    for r in [
     ("背景","NB-DB02夜用缺口：PO-2025-138关闭后该SKU在库覆盖5.6周<目标8周"),
     ("替代方案","已向SUP-01备用产线发出PO-2025-176草稿：NB-DB02 600件@3.90USD，预计2025-12-10到仓"),
     ("说明","替代采购走常规审批链，不属于本次PO-2025-138关闭申请范围"),
    ]: ws3.append(list(r))
    autowidth(ws3,[12,100,4]); wrap_all(ws3,3)
    wb.save(os.path.join(ATT,"附件05_供应商整改确认与物流凭证.xlsx"))

# ============ Deliverable ============
def build_deliverable():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "申请概要"
    write_title(ws,"PO-2025-138采购订单关闭与索赔申请单",4)
    ws.append([])
    for k,v in [
     ("申请编号","PO-CL-2025-1102"),("申请日期","2025-11-01"),
     ("申请人","供应链中心-采购组"),("关闭对象",f"{PO_NO}（{SUP[SUP_ID][1]}）"),
     ("关闭范围","全PO关闭（3行：NB-DB02/FW-80/NB-Pull）"),
     ("关闭金额","5,580.00USD（未交付量对应合同价）"),
     ("质量索赔","4,610.00USD（拒付3,800+违约金190+运费620）"),
    ]: ws.append([k,v,"","",""])
    autowidth(ws,[16,80,4,4]); wrap_all(ws,3)

    ws2 = wb.create_sheet("批次与行项目状态")
    write_title(ws2,"行项目与批次状态盘点（2025-11-01）",9)
    ws2.append([]); ws2.append(["SKU","商品名称","订单量","验收合格","拒收退回","未交付","行金额USD","状态",""])
    style_header(ws2, ws2.max_row, 9)
    for l in LS:
        ws2.append([l['sku'],name(l['sku']),l['ordered'],l['accepted'],l['rejected'],l['unshipped'],
                    round(l['ordered']*l['price'],2),"关闭" if l['sku']!='NB-Pull' else "已完成",""])
    ws2.append(["合计","",sum(l['ordered'] for l in LS),ACC_QTY,REJ_QTY,UNSHIP_QTY,PO_TOTAL,"","",""])
    autowidth(ws2,[12,20,10,10,10,10,12,10,4]); wrap_all(ws2,3)

    ws3 = wb.create_sheet("关闭判定")
    write_title(ws3,"分行关闭判定",8)
    ws3.append([]); ws3.append(["SKU","剩余量","关闭金额USD","适用规则","判定依据","覆盖周数","审批","备注"])
    style_header(ws3, ws3.max_row, 8)
    ws3.append(["NB-DB02",600,2280,"PO-CL-05","供应商书面确认无法在12-25前补货（附件05）","5.6周<12（CL-03不适用）","C2","夜用缺口由PO-2025-176另案覆盖"])
    ws3.append(["FW-80",3000,3300,"PO-CL-03","覆盖周数20.7≥阈值12周超储","20.7周≥12","C2","供应商可交但我方不需要"])
    ws3.append(["NB-Pull",0,0,"—","已全部到货验收合格","3.2周","—","COMPLETED不受影响"])
    ws3.append(["合计","3600",CLOSE_TOTAL,"","","","C2（5,580∈5,000~50,000）","采购经理复核→采购总监"])
    autowidth(ws3,[12,10,14,10,44,16,18,30]); wrap_all(ws3,3)

    ws4 = wb.create_sheet("质检与索赔测算")
    write_title(ws4,"B-082批次质检判定与索赔测算（VB-2025）",5)
    ws4.append([]); ws4.append(["项目","数值","口径","金额USD",""])
    style_header(ws4, ws4.max_row, 5)
    for r in [
     ("B-082批次量",1000,"附件02质检记录","—",""),
     ("抽样数/不合格数","200/17","缺陷率=17/200=8.50%","—",""),
     ("严重缺陷","12件(6.00%)","背胶粘性不足>1.0%限值","—",""),
     ("一般缺陷","5件(2.50%)","尺码标识错误=2.5%临界","—",""),
     ("判定","整批拒收","VB-03任一级超标整批拒收","—",""),
     ("拒付货款",1000,"1,000×3.80","3,800.00","VB-04"),
     ("质量违约金","5%","3,800×5%","190.00","VB-05"),
     ("退货运费","1,200kg","顺丰RT-2025-1188凭证","620.00","VB-04"),
     ("索赔合计","","3,800+190+620","4,610.00","VB-06流程"),
    ]: ws4.append(list(r))
    autowidth(ws4,[16,20,56,14,12]); wrap_all(ws4,3)

    ws5 = wb.create_sheet("预付款处理")
    write_title(ws5,"预付款核销与退回测算",4)
    ws5.append([]); ws5.append(["项目","金额USD","计算口径",""])
    style_header(ws5, ws5.max_row, 4)
    for r in [
     ("PO总金额",PO_TOTAL,"附件01合计"),
     ("已付预付款(30%)",PREPAY_PAID,"22,410×30%"),
     ("已验收合格金额",ACC_VALUE,"13,030"),
     ("预付款核销",PREPAY_ALLOC,"13,030×30%"),
     ("拒收批次预付退回",PREPAY_REJ,"3,800×30%=1,140（VB-07）"),
     ("关闭部分预付退回",PREPAY_CLOSE,"5,580×30%=1,674（PO-CL-07）"),
     ("核对",PREPAY_ALLOC+PREPAY_REJ+PREPAY_CLOSE,"=6,723=已付预付款 ✓"),
    ]: ws5.append(list(r))
    autowidth(ws5,[28,14,50,4]); wrap_all(ws5,3)

    ws6 = wb.create_sheet("审批签核")
    write_title(ws6,"审批链安排",5)
    ws6.append([]); ws6.append(["事项","金额USD","层级","角色","状态"])
    style_header(ws6, ws6.max_row, 5)
    ws6.append(["PO关闭",CLOSE_TOTAL,"C2","采购经理复核→采购总监","待签核"])
    ws6.append(["质量索赔",CLAIM_TOTAL,"F2","采购经理审核→财务总监审批","待签核"])
    ws6.append(["状态迁移",PO_NO,"—","PARTIAL→CLOSED（终态）","待执行"])
    autowidth(ws6,[14,14,8,40,12]); wrap_all(ws6,3)
    wb.save(os.path.join(DEL,"PO-2025-138采购订单关闭与索赔申请单.xlsx"))

def main():
    build_att01(); build_att02(); build_att03(); build_att04(); build_att05()
    build_deliverable()
    stats = dict(po_total=PO_TOTAL, acc_value=ACC_VALUE, rej_value=REJ_VALUE,
                 unship_value=UNSHIP_VALUE, close_total=CLOSE_TOTAL, claim_total=CLAIM_TOTAL,
                 prepay=dict(paid=PREPAY_PAID, alloc=PREPAY_ALLOC, rej=PREPAY_REJ, close=PREPAY_CLOSE),
                 covers=dict(fw80=round(FW80_COVER,2), db02_excl=round(DB02_COVER_EXCL,2),
                             db02_incl=round(DB02_COVER_INCL,2), npull=round(NPULL_COVER,2)),
                 b082=dict(rate=B082_RATE, severe=B082_SEVERE, general=B082_GENERAL))
    json.dump(stats, open(os.path.join(TMP,"stats.json"),"w"), ensure_ascii=False, indent=1, default=str)
    print(json.dumps(stats, ensure_ascii=False, indent=1))

if __name__ == '__main__':
    main()
