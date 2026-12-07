#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7705056070725472015 采购订单管理工作流 > 关闭采购订单
场景：PO-2025-152（SUP-03中山妙眠家居，家居三线）部分到货后，
      库存覆盖周数超阈值→剩余未交付量申请关闭（CL-03超储关闭）
生成 attachments 5份 + deliverables 1份 + tmp/stats.json
"""
import json, os, sys
sys.path.insert(0, "/Users/pray/project/xpert/tmp")
sys.path.insert(0, "/Users/pray/project/xpert/tmp/wave20")
import openpyxl
from xlsx_common import style_header, autowidth, write_title, wrap_all
from po_common import onhand, transit, weekly, cost, name, unit, SNAP, SUP

BASE = "/Users/pray/project/xpert/answers/7705056070725472015"
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

ASOF = "2025-11-01"
PO_NO = "PO-2025-152"; SUP_ID = "SUP-03"

# ============ PO-2025-152 行项目 ============
# (sku, ordered, accepted_received, unit_price, last_eta, line_note)
LINES = [
 ('NP-01', 500, 320, 12.00, "2025-11-15", "供应商注塑模具损坏，剩余180延至12月中旬"),
 ('BS-4P', 600, 380, 11.00, "2025-11-12", "面料供应商延迟，剩余220延至12月上旬"),
 ('MP-60', 1200, 1200, 2.80, "2025-10-28", "已全部到货验收合格"),
]
ORDERED_TOTAL = sum(l[1]*l[3] for l in LINES)          # 15,960
RECV_VALUE = sum(l[2]*l[3] for l in LINES)             # 11,380
REMAIN = {l[0]: l[1]-l[2] for l in LINES}              # NP-01 180 / BS-4P 220 / MP-60 0
REMAIN_VALUE = sum(REMAIN[l[0]]*l[3] for l in LINES)   # 4,580
PREPAY_RATE = 0.30
PREPAY_PAID = round(ORDERED_TOTAL*PREPAY_RATE,2)       # 4,788
PREPAY_ALLOC = round(RECV_VALUE*PREPAY_RATE,2)         # 3,414
PREPAY_REFUND = round(REMAIN_VALUE*PREPAY_RATE,2)      # 1,374

# ============ 覆盖周数（含未交付PO承诺量） ============
def cover(code, unshipped):
    return (onhand(code)+transit(code)+unshipped)/weekly(code)

COVER = {l[0]: cover(l[0], REMAIN[l[0]]) for l in LINES}
COVER_EXCL = {l[0]: cover(l[0], 0) for l in LINES}     # 关闭后口径
TARGET_W, THRESH = 8, 12   # 目标8周×1.5=12周阈值（附件04 CL-03）

# ============ 附件01 PO台账与行项目 ============
def build_att01():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "PO台账"
    write_title(ws,"采购订单台账（PO-2025-152）",10)
    ws.append([])
    for k,v in [
     ("PO编号",PO_NO),("供应商","SUP-03 中山妙眠家居有限公司"),
     ("采购类别","家居备货（双11前置单）"),("下单日期","2025-09-18"),
     ("合同价有效期","2025-10-01~2026-03-31"),("付款条款","发货前预付30%+到货验收后付70%（账期45天）"),
     ("当前状态","部分到货（PARTIAL）"),("原预计完成","2025-11-15"),
    ]:
        ws.append([k,v,"","","","","","","","",""])
    ws.append([])
    ws.append(["PO总金额USD","",ORDERED_TOTAL,"","已到货合格金额USD","",RECV_VALUE,"","未交付金额USD","",REMAIN_VALUE])
    autowidth(ws,[16,44,14,4,20,4,14,4,16,4,14]); wrap_all(ws,3)

    ws2 = wb.create_sheet("行项目明细")
    write_title(ws2,"PO行项目明细（2025-11-01状态）",10)
    ws2.append([]); ws2.append(["行号","SKU编码","商品名称","单位","订单数量","已到货合格","剩余未交付","合同单价USD","行金额USD","备注"])
    style_header(ws2, ws2.max_row, 10)
    for i,l in enumerate(LINES,1):
        sku,q,recv,p,eta,note = l
        ws2.append([i,sku,name(sku),unit(sku),q,recv,q-recv,p,round(q*p,2),note])
    ws2.append([])
    ws2.append(["合计","","","",sum(l[1] for l in LINES),sum(l[2] for l in LINES),
                sum(l[1]-l[2] for l in LINES),"",ORDERED_TOTAL,""])
    autowidth(ws2,[6,12,20,8,10,12,12,13,12,40]); wrap_all(ws2,3)
    wb.save(os.path.join(ATT,"附件01_PO-2025-152订单台账与行项目.xlsx"))

# ============ 附件02 到货与验收记录 ============
def build_att02():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "到货验收记录"
    write_title(ws,"PO-2025-152到货与验收记录（2025-09~10）",8)
    ws.append([]); ws.append(["收货批次","SKU编码","商品名称","到货日期","验收数量","抽检结果","合格入库","备注"])
    style_header(ws, ws.max_row, 8)
    recv = [
     ("R-0912","NP-01","婴儿床围护栏","2025-09-12",160,"抽检32件，外观/结构合格",160,"第一批"),
     ("R-0926","NP-01","婴儿床围护栏","2025-09-26",160,"抽检32件，合格",160,"第二批"),
     ("R-0918","BS-4P","婴儿床品4件套","2025-09-18",190,"抽检38件，缝制/套件齐全合格",190,"第一批"),
     ("R-1008","BS-4P","婴儿床品4件套","2025-10-08",190,"抽检38件，合格",190,"第二批"),
     ("R-0920","MP-60","隔尿床笠60×80","2025-09-20",600,"抽检60件，防水层合格",600,"第一批"),
     ("R-1002","MP-60","隔尿床笠60×80","2025-10-02",600,"抽检60件，合格",600,"第二批-全部到齐"),
    ]
    for r in recv: ws.append(list(r))
    ws.append([])
    ws.append(["合计","","","",sum(r[4] for r in recv),"","",sum(r[6] for r in recv)])
    autowidth(ws,[12,12,20,12,10,26,10,14]); wrap_all(ws,3)

    ws2 = wb.create_sheet("验收口径")
    write_title(ws2,"验收口径",2)
    ws2.append([]); ws2.append(["项目","口径"])
    style_header(ws2, ws2.max_row, 2)
    for k,v in [
     ("抽检比例","每批次抽样量=到货数量的20%（不足50件按全检）"),
     ("合格判定","外观/结构/功能抽检全部合格→整批合格入库"),
     ("已到货合格","=验收记录合格入库数量合计，与附件01行项目'已到货合格'一致"),
     ("剩余未交付","=订单数量−已到货合格，均为供应商未发货部分（不含在途）"),
    ]: ws2.append([k,v])
    autowidth(ws2,[14,80]); wrap_all(ws2,3)
    wb.save(os.path.join(ATT,"附件02_到货与验收记录.xlsx"))

# ============ 附件03 库存与覆盖周数测算 ============
def build_att03():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "覆盖测算"
    write_title(ws,"PO-2025-152涉及SKU库存与覆盖周数测算（基准日2025-11-01）",10)
    ws.append([]); ws.append(["SKU编码","商品名称","可售库存(4仓)","在途量","本PO未交付量","周均销量","覆盖周数(含未交付)","覆盖周数(不含未交付)","目标覆盖周数","关闭阈值周数"])
    style_header(ws, ws.max_row, 10)
    for l in LINES:
        sku = l[0]; un = REMAIN[sku]
        ws.append([sku,name(sku),onhand(sku),transit(sku),un,weekly(sku),
                   round(COVER[sku],1),round(COVER_EXCL[sku],1),TARGET_W,THRESH])
    ws.append([])
    ws.append(["口径","覆盖周数=(可售库存4仓+在途量+未交付PO承诺量)/周均销量；不含未交付口径=关闭后剩余覆盖","","","","","","","",""])
    autowidth(ws,[12,20,14,9,14,10,16,16,12,12]); wrap_all(ws,3)

    ws2 = wb.create_sheet("全SKU参照")
    write_title(ws2,"同期其他SKU覆盖周数参照（库存快照2025-10-31）",8)
    ws2.append([]); ws2.append(["SKU编码","商品名称","可售库存","在途量","周均销量","覆盖周数","库龄>90天占比","备注"])
    style_header(ws2, ws2.max_row, 8)
    refs = [('CM-90','护脊婴儿床垫'),('BB-1000','轻便婴儿车'),('MP-60','隔尿床笠60×80'),
            ('BS-300','二类婴儿洗发沐浴'),('TK-100','早教积木100pcs')]
    for sku,nm in refs:
        h,f,e,m,t,w = SNAP[sku]
        ws2.append([sku,nm,h+f+e+m,t,w,round((h+f+e+m+t)/w,1),'见库存快照','参照'])
    autowidth(ws2,[12,20,10,8,10,10,14,10]); wrap_all(ws2,3)
    wb.save(os.path.join(ATT,"附件03_库存与覆盖周数测算.xlsx"))

# ============ 附件04 PO关闭规则与审批链 ============
def build_att04():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "关闭规则"
    write_title(ws,"采购订单关闭规则 PO-CL-2025（2025-11版）",5)
    ws.append([]); ws.append(["规则编号","规则内容","适用条件","权威参数","违反后果"])
    style_header(ws, ws.max_row, 5)
    for r in [
     ("PO-CL-01","PO状态机：OPEN(未开始交付)→PARTIAL(部分到货)→CLOSED(关闭)或COMPLETED(全部交付完成)；CLOSED为终态不可重开，剩余量作废","全部PO","本PO当前=PARTIAL","—"),
     ("PO-CL-02","尾差关闭：单行剩余量≤该行订单量5%可申请关闭尾差","剩余量占比≤5%","本PO：NP-01余36.0%、BS-4P余36.7%，均不适用","—"),
     ("PO-CL-03","超储关闭：SKU覆盖周数≥目标覆盖周数×1.5（=8×1.5=12周）时，可关闭该SKU未交付PO量","覆盖周数≥12周","覆盖口径见附件03","库存跌破阈值须回购"),
     ("PO-CL-04","停售/砍单关闭：SKU停售或渠道砍单时关闭未交付量","停售清单","本PO不涉及","—"),
     ("PO-CL-05","供应商无法交付关闭：供应商书面确认无法按期交付且我方无继续履约必要时可关闭","须供应商书面确认函","见附件05","无书面确认不得关闭"),
     ("PO-CL-06","混合适用：同行项目可同时满足多条关闭理由，按主因归类并全部列明","—","—","—"),
     ("PO-CL-07","预付款处理：已付预付款按已交付合格金额比例核销，未交付部分对应预付（默认30%）30日内退回或经财务确认转抵下期PO","全部PO","预付比例见合同条款","未处理预付款不得关闭"),
     ("PO-CL-08","关闭申请材料：行项目剩余量、覆盖测算、供应商确认函、财务影响测算、审批签核","本申请","5项齐全","材料缺失退回"),
    ]: ws.append(list(r))
    autowidth(ws,[12,56,22,26,24]); wrap_all(ws,3)

    ws2 = wb.create_sheet("审批链")
    write_title(ws2,"PO关闭审批链（按关闭金额定级）",5)
    ws2.append([]); ws2.append(["关闭金额USD","审批层级","审批角色","SLA","说明"])
    style_header(ws2, ws2.max_row, 5)
    for r in [
     ("<5,000","C1","采购经理","1个工作日","常规关闭"),
     ("5,000~50,000","C2","采购经理复核→采购总监","2个工作日","需附财务影响测算"),
     ("≥50,000","C3","采购总监→财务总监→总经理","3个工作日","大额关闭"),
    ]: ws2.append(list(r))
    autowidth(ws2,[14,8,30,14,26]); wrap_all(ws2,3)

    ws3 = wb.create_sheet("付款条款")
    write_title(ws3,"合同付款条款（PO-2025-152项下）",3)
    ws3.append([]); ws3.append(["条款","内容",""])
    style_header(ws3, ws3.max_row, 3)
    for r in [
     ("预付款","发货前支付合同金额30%（PO-2025-152已付4,788.00USD）"),
     ("到货款","到货验收合格后支付70%，账期45天"),
     ("延期条款","供应商原因延迟>45天，我方有权取消剩余未交付量且不承担违约责任；已付款对应未交付部分30日内退回"),
     ("核销口径","预付款按已交付合格金额×30%逐批核销"),
    ]: ws3.append(list(r))
    autowidth(ws3,[12,90,4]); wrap_all(ws3,3)
    wb.save(os.path.join(ATT,"附件04_PO关闭规则与审批链.xlsx"))

# ============ 附件05 供应商沟通记录与合同条款 ============
def build_att05():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "供应商沟通记录"
    write_title(ws,"供应商沟通记录（SUP-03中山妙眠家居）",5)
    ws.append([]); ws.append(["日期","方式","事项","内容摘要","我方回应"])
    style_header(ws, ws.max_row, 5)
    for r in [
     ("2025-10-28","邮件","NP-01交期预警","注塑模具损坏，剩余180件预计12月中旬才能恢复生产","要求书面确认并评估替代方案"),
     ("2025-10-30","邮件","BS-4P交期预警","面料供应商延迟，剩余220套预计12月上旬交付","同上"),
     ("2025-10-30","正式函件","剩余量处理方案","方案A：延期至12月交付；方案B：取消剩余量，供应商不主张违约金（属供应商原因延迟>45天）","评估库存覆盖后决定"),
     ("2025-11-01","内部纪要","关闭评估结论","NP-01覆盖15.1周、BS-4P覆盖20.8周，均≥12周阈值；选择方案B关闭剩余量","待提交关闭申请"),
    ]: ws.append(list(r))
    autowidth(ws,[12,10,16,70,30]); wrap_all(ws,3)

    ws2 = wb.create_sheet("合同关键条款")
    write_title(ws2,"采购合同关键条款摘录（PO-2025-152适用）",3)
    ws2.append([]); ws2.append(["条款号","条款内容",""])
    style_header(ws2, ws2.max_row, 3)
    for r in [
     ("5.2","交付延迟超过45天的，我方有权取消剩余未交付数量，供应商不得主张违约责任"),
     ("5.4","因供应商原因取消的剩余量，已付款对应部分于取消确认后30日内原路退回"),
     ("6.1","验收合格数量为付款与核销唯一依据；拒收部分不计入已交付"),
     ("8.3","争议先协商，协商不成提交杭州仲裁委员会仲裁"),
    ]: ws2.append(list(r))
    autowidth(ws2,[8,100,4]); wrap_all(ws2,3)
    wb.save(os.path.join(ATT,"附件05_供应商沟通记录与合同条款.xlsx"))

# ============ Deliverable ============
def build_deliverable():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "申请概要"
    write_title(ws,"PO-2025-152采购订单关闭申请单",4)
    ws.append([])
    for k,v in [
     ("申请编号","PO-CL-2025-1101"),("申请日期","2025-11-01"),
     ("申请人","供应链中心-采购组"),("关闭对象",f"{PO_NO}（{SUP[SUP_ID][1]}）"),
     ("关闭原因","PO-CL-03超储关闭（辅以PO-CL-05供应商无法交付）"),
     ("关闭金额","4,580.00USD（未交付量对应合同价）"),
     ("审批层级","C1（<5,000USD）→采购经理"),
    ]:
        ws.append([k,v,"",""])
    autowidth(ws,[16,70,20,20]); wrap_all(ws,3)

    ws2 = wb.create_sheet("行项目关闭分析")
    write_title(ws2,"行项目关闭分析（基准日2025-11-01）",9)
    ws2.append([]); ws2.append(["SKU","商品名称","订单量","已到货合格","剩余未交付","覆盖周数(含未交付)","阈值周数","关闭判定","关闭金额USD"])
    style_header(ws2, ws2.max_row, 9)
    for l in LINES:
        sku,q,recv,p,eta,note = l
        un = q-recv
        if un == 0:
            ws2.append([sku,name(sku),q,recv,un,round(COVER[sku],1),THRESH,"已完成-不关闭",0])
        else:
            verdict = "关闭(PO-CL-03超储)" if COVER[sku]>=THRESH else "保留OPEN"
            ws2.append([sku,name(sku),q,recv,un,round(COVER[sku],1),THRESH,verdict,round(un*p,2) if verdict.startswith("关闭") else 0])
    ws2.append(["合计","",sum(l[1] for l in LINES),sum(l[2] for l in LINES),sum(REMAIN.values()),
                "","","",REMAIN_VALUE])
    autowidth(ws2,[12,20,10,12,12,18,10,20,14]); wrap_all(ws2,3)

    ws3 = wb.create_sheet("预付款处理")
    write_title(ws3,"预付款核销与退回测算（合同条款5.4/PO-CL-07）",4)
    ws2b = ws3
    ws3.append([]); ws3.append(["项目","金额USD","计算口径",""])
    style_header(ws3, ws3.max_row, 4)
    for r in [
     ("PO总金额",ORDERED_TOTAL,"附件01行项目合计"),
     ("已付预付款(30%)",PREPAY_PAID,"15,960×30%"),
     ("已交付合格金额",RECV_VALUE,"附件01已到货合格合计"),
     ("预付款核销(已交付×30%)",PREPAY_ALLOC,"11,380×30%"),
     ("关闭部分对应预付",PREPAY_REFUND,"4,580×30%=1,374（退回或转抵下期PO，财务确认）"),
     ("核对",PREPAY_ALLOC+PREPAY_REFUND,"=4,788=已付预付款 ✓"),
    ]: ws3.append(list(r))
    autowidth(ws3,[30,14,50,4]); wrap_all(ws3,3)

    ws4 = wb.create_sheet("依据与审批链")
    write_title(ws4,"关闭依据与审批链",4)
    ws4.append([]); ws4.append(["项目","内容","","",""])
    style_header(ws4, ws4.max_row, 5)
    for r in [
     ("关闭规则","PO-CL-03：覆盖周数≥12周（8周×1.5）可关闭未交付量；NP-01=15.1周、BS-4P=20.8周均满足","","",""),
     ("辅助依据","PO-CL-05：供应商2025-10-30书面确认剩余量延迟至12月且不主张违约金，书面确认函在附件05","","",""),
     ("不适用规则","PO-CL-02尾差：剩余占比36.0%/36.7%>5%","","",""),
     ("关闭后覆盖","NP-01=13.4周、BS-4P=18.5周，仍≥12周阈值","","",""),
     ("审批链","C1级：采购经理签批（关闭金额4,580<5,000）","","",""),
     ("状态迁移","PARTIAL→CLOSED（终态）；MP-60行已COMPLETED不受影响","","",""),
    ]: ws4.append(list(r))
    autowidth(ws4,[14,100,4,4,4]); wrap_all(ws4,3)
    wb.save(os.path.join(DEL,"PO-2025-152采购订单关闭申请单.xlsx"))

def main():
    build_att01(); build_att02(); build_att03(); build_att04(); build_att05()
    build_deliverable()
    stats = dict(
        po_total=ORDERED_TOTAL, recv_value=RECV_VALUE, remain_value=REMAIN_VALUE,
        remain=REMAIN, cover={k:round(v,2) for k,v in COVER.items()},
        cover_excl={k:round(v,2) for k,v in COVER_EXCL.items()},
        prepay=dict(paid=PREPAY_PAID, alloc=PREPAY_ALLOC, refund=PREPAY_REFUND),
    )
    json.dump(stats, open(os.path.join(TMP,"stats.json"),"w"), ensure_ascii=False, indent=1, default=str)
    print(json.dumps(stats, ensure_ascii=False, indent=1))

if __name__ == '__main__':
    main()
