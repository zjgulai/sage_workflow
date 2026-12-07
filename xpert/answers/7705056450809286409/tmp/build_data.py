#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056450809286409 · 客户咨询处理工作流/匹配客服处理规则（B3）
场景：棉朵BloomBaby客服售后审批岗，2025-11-05与11-10收到12张退款/补偿申请单。
须按《售后退款处理规则》AR-01~AR-10逐单匹配处理规则、按订单费用底表核算
应退/应补金额、按审批权限矩阵定审批层级与时效。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, random
from datetime import datetime, timedelta, date
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============ 汇率（附件04给定，2025-10均值） ============
FX = {'USD':1.0, 'EUR':7.80/7.10, 'MXN':0.41/7.10}   # 原币→USD
FX_NOTE = 'USD/CNY 7.10、EUR/CNY 7.80、MXN/CNY 0.41（2025-10均值）'

# ============ 附件02 售后退款处理规则 AR-01~AR-10 ============
# (编号, 名称, 适用情形, 应退/应补核算公式, 凭证要求, 特殊条款)
RULES = [
 ('AR-01','未发货订单取消','订单状态=待付款/已付款待发货/已拣货待发货，客户申请取消',
  '应退=实付合计（全额，含运费）；无需退货','订单号+取消原因',
  '已拣货大件取消另收拆托费，见OC-07口径（本任务订单均未达该情形）'),
 ('AR-02','已发货/运输中取消','订单已发货或运输中，客户申请取消',
  '不予取消，应退=0；引导签收后走退货流程或拒收','—',
  '签收后30天内可按AR-03/AR-04退货'),
 ('AR-03','客户原因退货退款（窗口内）','签收后30天内申请退货退款，非质量/安全问题',
  '应退=商品小计-退货运费标准（按件数）；运费实付不退','退货物流单号+订单截图',
  '窗口=签收日+30天，申请日≤截止日为窗口内'),
 ('AR-04','质量/破损/发错货退货退款','产品质量问题、运输破损、发错货/与描述不符',
  '应退=商品小计+运费实付（全额退）','产品照片+退货物流单号',
  '质量问题不受30天窗口限制，须在保修期内；保修期见附件03'),
 ('AR-05','运费补偿（超时效）','签收日晚于发货日+渠道物流时效上限',
  '应补=运费实付×50%，封顶$15（USD折算）','物流轨迹截图',
  '仅补偿运费，不涉及商品退款'),
 ('AR-06','换货差价/补偿金','换货后商品价格变动或协商补偿',
  '应补=差价金额+固定安抚金$5（差价>0时）','换货订单号+差价截图',
  '差价≤0时不予补偿'),
 ('AR-07','重复退款申请','同一订单已存在退款/补偿申请记录',
  '核查前次退款记录：已退过→本次应退=0，驳回重复部分','系统自动带出前次记录',
  '一律客服主管复核，不论金额；不得重复退款'),
 ('AR-08','安全类退款','涉及产品安全风险（卡扣/材质/吞咽/结构）',
  '应退=实付合计（全额）','安全问题照片+文字描述',
  '质量安全组+总监会签；4小时内处理；同步冻结相关SKU并启动排查；不受窗口限制'),
 ('AR-09','退货窗口外（个人原因）','签收超30天申请退货，非质量/安全问题',
  '不予退货，应退=0；可提供一次性挽留优惠券（≤$10）','无需凭证',
  '客服专员可直接答复驳回；客户争议升级主管'),
 ('AR-10','凭证缺失暂缓','任一申请类型所需凭证不齐',
  '暂缓受理，不计算应退；补件后按对应AR规则核算','补件清单见附件05',
  '补件时限7个自然日，逾期驳回'),
]

# ============ 附件04 审批权限矩阵 ============
# (档位, 应退/应补USD金额条件, 审批层级, 说明)
APPROVAL = [
 ('A档','≤$50.00','客服专员直批','常规金额'),
 ('B档','$50.00<金额≤$200.00','客服主管审批','常规金额'),
 ('C档','>$200.00','财务经理+客服总监双批','大额退款'),
 ('S档','安全类（AR-08）不论金额','质量安全组+总监会签','安全类强制层级'),
 ('D档','重复申请（AR-07）不论金额','客服主管复核','强制升一级起批'),
 ('E档','凭证缺失（AR-10）','暂缓，不进入审批','补件后按金额档审批'),
]
APPROVAL_NOTE = [
 '审批时效：常规申请自创建时间起24小时内完成审批；大促期（2025-11-08~11-21）创建的申请12小时内；安全类（AR-08）4小时内。',
 'USD折算：EUR金额×7.80÷7.10、MXN金额×0.41÷7.10、USD金额×1.00（汇率2025-10均值）。',
 '应退/应补金额按原币计算，审批档位按USD折算金额判定。',
]

# ============ 附件03 订单费用明细底表（12目标单+干扰单） ============
# (订单号,渠道,下单时间,SKU,数量,商品单价,商品小计,运费实付,实付合计,币种,签收日期,履约状态,发货时间,前次退款记录,客户邮箱,客户姓氏)
TARGET_ORDERS = [
 ('O-3001','Amazon US','2025-10-30 10:22','NB-DB01',4,9.90,39.60,0.00,39.60,'USD','—','已付款待发货','—','无','li.wei@gmail.com','Wei'),
 ('O-3002','Amazon US','2025-10-12 15:41','BF-150',2,8.90,17.80,5.99,23.79,'USD','2025-10-20','已签收','2025-10-14','无','sarah.miller@outlook.com','Miller'),
 ('O-3003','独立站 Shopify DE','2025-09-28 18:05','BS-4P',2,36.90,73.80,8.90,82.70,'EUR','2025-10-15','已签收','2025-10-02','无','jonas.k@web.de','Keller'),
 ('O-3004','TikTok Shop US','2025-10-28 20:14','SC-250',1,12.90,12.90,2.09,14.99,'USD','2025-11-01','已签收','2025-10-30','无','mike.t@ymail.com','Turner'),
 ('O-3005','Mercado Libre','2025-09-10 09:33','TK-100',1,463.00,463.00,80.00,543.00,'MXN','2025-09-25','已签收','2025-09-15','无','carlos.ramirez@hotmail.com','Ramirez'),
 ('O-3006','Mercado Libre','2025-10-15 12:47','MP-60',1,203.00,203.00,80.00,283.00,'MXN','2025-11-03','已签收','2025-10-20','无','ana.gomez@gmail.com','Gomez'),
 ('O-3007','Amazon US','2025-09-25 11:18','CM-90',1,99.00,99.00,15.00,114.00,'USD','2025-10-12','已签收','2025-09-28','无','emma.davis2@gmail.com','Davis'),
 ('O-3008','Amazon US','2025-10-05 14:36','BB-1000',2,199.00,398.00,40.00,438.00,'USD','2025-10-18','已签收','2025-10-07','无','peter.hall@yahoo.com','Hall'),
 ('O-3009','Amazon US','2025-09-20 16:52','CS-200',1,139.00,139.00,10.00,149.00,'USD','2025-10-05','已签收','2025-09-23','无','jenny.wu@gmail.com','Wu'),
 ('O-3010','Amazon DE','2025-10-20 13:29','FW-80',3,4.50,13.50,3.00,16.50,'EUR','2025-10-28','已签收','2025-10-23','无','lisa.bauer@web.de','Bauer'),
 ('O-3011','Amazon US','2025-10-08 09:15','NB-DB02',3,11.90,35.70,6.00,41.70,'USD','2025-10-15','已签收','2025-10-10','AP-3011-001|2025-10-30|AR-03退货退款|应退$26.75|状态：已退款（2025-10-30）','tom.brown2@yahoo.com','Brown'),
 ('O-3012','Amazon US','2025-09-22 10:44','FM-02',1,69.00,69.00,10.99,79.99,'USD','2025-10-08','已签收','2025-09-25','无','amy.chen@gmail.com','Chen'),
]

# 干扰订单（约28条）
random.seed(20251105)
FIRST=['anna','ben','chloe','daniel','finn','grace','henry','isla','jack','kate','liam','mia','noah','olivia','peter2','quinn','ruby','sam','tina','uma','victor','wendy','xander','yara','zoe']
LAST=['Adams','Baker','Clark','Diaz','Evans','Ford','Green','Hall2','Irwin','Jones','King','Lane','Moss','Nash','Owens','Price','Quinn2','Reed','Stone','Tyler','Urban','Vance','White','York','Zane']
SKU_P={'NB-DB01':9.9,'NB-DB02':11.9,'NB-Pull':12.9,'FW-80':4.9,'BF-150':8.9,'FM-02':69,'SC-250':12.9,'BS-4P':39.9,'CM-90':99,'MP-60':10.9,'BS-300':8.9,'CM-50':7.9,'TK-100':24.9,'SW-60':19.9,'BB-1000':199,'CS-200':139,'MB-300':119}
CHS=[('Amazon US','USD',4.95),('独立站 Shopify US','USD',5.99),('独立站 Shopify DE','EUR',6.90),('TikTok Shop US','USD',2.99),('Amazon DE','EUR',3.00),('Mercado Libre','MXN',80.00)]

def gen(i):
    ch,cur,ship=CHS[random.randrange(len(CHS))]
    sku=random.choice(list(SKU_P.keys())); qty=random.choice([1,1,2,3])
    f={'USD':1.0,'EUR':0.92,'MXN':18.6}[cur]
    merch=round(SKU_P[sku]*qty*f,2)
    d0=date(2025,9,10)+timedelta(days=random.randint(0,55))
    sd=d0+timedelta(days=random.randint(3,14))
    sign=sd.isoformat() if sd<=date(2025,11,3) else '—'
    oid='O-%04d'%(3000+i)
    prior='无'
    if random.random()<0.12:
        prior='AP-%04d-001|%s|AR-03|已退款'% (3000+i, (d0+timedelta(days=5)).isoformat())
    return [oid,ch,'%s %02d:%02d'%(d0.isoformat(),random.randint(8,22),random.randint(0,59)),sku,qty,
            round(SKU_P[sku]*qty,2),merch,ship,round(merch+ship,2),cur,sign,'已签收',
            (d0+timedelta(days=2)).isoformat(),prior,'%s.%s@gmail.com'%(FIRST[random.randrange(len(FIRST))],LAST[random.randrange(len(LAST))].lower()),
            LAST[random.randrange(len(LAST))]]

DISTRACTORS=[gen(i) for i in range(28)]
ALL_ORDERS=TARGET_ORDERS+DISTRACTORS
print('订单总数',len(ALL_ORDERS))

# ============ 12张退款/补偿申请单 ============
# (申请单号,渠道,订单号,SKU,申请类型,申请类型名,客户主张金额,申请理由,凭证状态,前次申请单号,创建时间)
APPS = [
 ('AP-20251105-001','Amazon US','O-3001','NB-DB01','T1','取消未发货订单','实付$39.60','拍错尺码想取消','齐全（订单截图）','—','2025-11-05 09:30'),
 ('AP-20251105-002','Amazon US','O-3002','BF-150','T3','质量问题退货退款','实付$23.79','奶瓶底部开裂漏水','齐全（产品照片+物流单）','—','2025-11-05 10:15'),
 ('AP-20251105-003','独立站 Shopify DE','O-3003','BS-4P','T2','客户原因退货退款','商品€73.80','颜色不喜欢','齐全（订单截图+退货单）','—','2025-11-05 11:00'),
 ('AP-20251105-004','TikTok Shop US','O-3004','SC-250','T3','发错货退货退款','实付$14.99','订粉色收到蓝色','齐全（产品照片）','—','2025-11-05 11:45'),
 ('AP-20251105-005','Mercado Libre','O-3005','TK-100','T2','客户原因退货退款','实付MX$543.00','孩子不喜欢','齐全','—','2025-11-05 14:20'),
 ('AP-20251105-006','Mercado Libre','O-3006','MP-60','T4','运费补偿','运费MX$80.00','物流12天才送到','齐全（物流轨迹截图）','—','2025-11-05 15:10'),
 ('AP-20251105-007','Amazon US','O-3007','CM-90','T5','换货差价补偿','差价$12.00','换货时床垫涨价','齐全（换货单+截图）','—','2025-11-05 16:00'),
 ('AP-20251110-008','Amazon US','O-3008','BB-1000','T2','客户原因退货退款','实付$438.00','婴儿车太重推不动','齐全（订单截图+退货单）','—','2025-11-10 09:00'),
 ('AP-20251110-009','Amazon US','O-3009','CS-200','T7','安全问题退款','实付$149.00','卡扣疑似松动担心安全','齐全（安全问题照片）','—','2025-11-10 10:30'),
 ('AP-20251110-010','Amazon DE','O-3010','FW-80','T2','客户原因退货退款','商品€13.50','湿巾太湿用着不舒服','缺失（无退货单号/照片）','—','2025-11-10 11:15'),
 ('AP-20251110-011','Amazon US','O-3011','NB-DB02','T6','重复退款申请','实付$41.70','上次退款还没到账再退一次','齐全','AP-3011-001','2025-11-10 13:40'),
 ('AP-20251110-012','Amazon US','O-3012','FM-02','T3','质量问题退货退款','实付$79.99','开机报错E3无法使用','齐全（产品照片）','—','2025-11-10 14:20'),
]

# ============ 逐单核算 ============
def usd(amount, cur): return round(amount*FX[cur],2)
def window_ok(sign, cdate):
    if sign in ('—',''): return None
    return cdate <= (datetime.strptime(sign,'%Y-%m-%d').date()+timedelta(days=30))

# 退货运费标准
def return_ship(sku, ch):
    # 退货运费按退货包裹计（单包裹退货）
    big = sku.startswith(('BB-','CS-','MB-'))
    if 'Mercado' in ch: return 150.00
    if ch in ('独立站 Shopify DE','Amazon DE'): return 30.00 if big else 7.50
    return 25.00 if big else 8.95

LARGE_SKU = lambda s: s.startswith(('BB-','CS-','MB-'))

calc = []
for a in APPS:
    (apid,ch,oid,sku,atype,aname,claim,reason,evid,prior,ctime) = a
    o = next(x for x in ALL_ORDERS if x[0]==oid)
    (oid2,och,otime,osku,oqty,oprice,merch,shipfee,total,cur,sign,status,ship_t,prior_rec,email,lastname) = o
    created = datetime.strptime(ctime,'%Y-%m-%d %H:%M')
    rec = dict(apid=apid, order=oid, ch=ch, sku=sku, atype=atype, aname=aname,
               claim=claim, reason=reason, evid=evid, prior=prior, created=ctime,
               merch=merch, shipfee=shipfee, total=total, cur=cur, sign=sign,
               status=status, ship_t=ship_t, prior_rec=prior_rec)
    calc.append(rec)

# 逐单判定（含计算）
for r in calc:
    sku,ch,cur = r['sku'],r['ch'],r['cur']
    sign_dt = datetime.strptime(r['sign'],'%Y-%m-%d').date() if r['sign'] not in ('—','') else None
    apply_d = datetime.strptime(r['created'][:10],'%Y-%m-%d').date()
    win = window_ok(r['sign'], apply_d) if sign_dt else None
    # 判定规则与金额
    if r['atype']=='T1':   # 取消未发货
        r['rule']='AR-01'; r['refund']=r['total']; r['note']='未发货取消全额退实付合计'
    elif r['atype']=='T2':  # 客户原因退货
        if r['prior']!='—' or 'AP-' in (r['prior_rec'] or ''):
            r['rule']='AR-07'; r['refund']=0.0; r['note']='存在前次退款记录→重复申请'
        elif win is False:
            r['rule']='AR-09'; r['refund']=0.0; r['note']='窗口外个人原因不予退货'
        elif r['evid'].startswith('缺失'):
            r['rule']='AR-10'; r['refund']=None; r['note']='凭证缺失暂缓，预估应退=%.2f-%.2f=%.2f%s'%(r['merch'],return_ship(sku,ch),r['merch']-return_ship(sku,ch),cur)
        else:
            r['rule']='AR-03'
            rs = return_ship(sku,ch)
            r['refund']=round(r['merch']-rs,2); r['note']='应退=商品小计%.2f-退货运费%.2f'%(r['merch'],rs)
    elif r['atype']=='T3':  # 质量/破损/发错
        if r['prior']!='—' or 'AP-' in (r['prior_rec'] or ''):
            r['rule']='AR-07'; r['refund']=0.0; r['note']='重复申请'
        elif r['atype']=='T3' and r['reason'].find('安全')>=0:
            r['rule']='AR-08'; r['refund']=r['total']; r['note']='安全类全额退'
        else:
            r['rule']='AR-04'; r['refund']=r['total']; r['note']='质量/破损/发错全额退=商品+运费'
    elif r['atype']=='T4':  # 运费补偿
        # 判定签收是否超时效上限
        transit={'Amazon US':(3,5),'独立站 Shopify US':(4,7),'独立站 Shopify DE':(5,9),'TikTok Shop US':(5,9),'Amazon DE':(5,8),'Mercado Libre':(7,12)}
        tl=transit.get(ch,(3,9))
        ship_d=datetime.strptime(r['ship_t'],'%Y-%m-%d').date()
        due=ship_d+timedelta(days=tl[1]+(2 if ship_d>=date(2025,11,8) else 0))
        if sign_dt and sign_dt>due:
            r['rule']='AR-05'; comp=min(r['shipfee']*0.5, 15.0/FX[cur] if cur!='USD' else 15.0)
            # 封顶$15按USD折算→原币上限
            cap_orig = 15.0/FX[cur]
            comp = min(r['shipfee']*0.5, cap_orig)
            r['refund']=round(comp,2); r['note']='签收%s超时效上限%s→补偿=运费%.2f×50%%=%.2f%s（封顶$15）'%(r['sign'],due.isoformat(),r['shipfee'],comp,cur)
        else:
            r['rule']='AR-05'; r['refund']=0.0; r['note']='未超时效上限，不补偿'
    elif r['atype']=='T5':  # 换货差价
        diff=12.00
        r['rule']='AR-06'; r['refund']=round(diff+5.0,2); r['note']='应补=差价$12.00+安抚金$5.00=$17.00'
    elif r['atype']=='T6':  # 重复申请
        r['rule']='AR-07'; r['refund']=0.0; r['note']='前次AP-3011-001已退$26.75→本次应退=0'
    elif r['atype']=='T7':  # 安全类
        r['rule']='AR-08'; r['refund']=r['total']; r['note']='安全类全额退=实付合计'
    # 审批层级
    if r['rule']=='AR-10':
        r['tier']='E档（暂缓补件）'; r['tier_note']='补件后按金额档审批'
    elif r['rule']=='AR-08':
        r['tier']='S档'; r['tier_note']='质量安全组+总监会签'
    elif r['rule']=='AR-07':
        r['tier']='D档'; r['tier_note']='客服主管复核（强制）'
    else:
        amt_usd = usd(r['refund'],cur) if r['refund'] is not None else 0
        if amt_usd<=50: r['tier']='A档'; r['tier_note']='客服专员直批'
        elif amt_usd<=200: r['tier']='B档'; r['tier_note']='客服主管审批'
        else: r['tier']='C档'; r['tier_note']='财务经理+客服总监双批'
    # 审批时效
    cd=datetime.strptime(r['created'][:10],'%Y-%m-%d').date()
    if r['rule']=='AR-08': hrs=4
    elif date(2025,11,8)<=cd<=date(2025,11,21): hrs=12
    else: hrs=24
    if r['rule']=='AR-10':
        r['sla_h']='7日补件'; r['deadline']='2025-11-17（补件截止）'
    else:
        r['sla_h']=hrs
        r['deadline']=(datetime.strptime(r['created'],'%Y-%m-%d %H:%M')+timedelta(hours=hrs)).strftime('%Y-%m-%d %H:%M')
    r['amt_usd']=usd(r['refund'],cur) if r['refund'] is not None else None
    print(r['apid'],r['order'],r['rule'],r['tier'],'refund=%s%s usd=%s'%(r['refund'],cur,r['amt_usd']),r['deadline'])

for r in calc:
    print(r)

# ============ xlsx 样式 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78'); HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13); NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4); WRAP = Alignment(wrap_text=True, vertical='top')

def style_sheet(ws, headers, rows_data, widths, title, notes=None):
    rr = 1
    ws.cell(rr, 1, title).font = TITLE_FONT; rr += 1
    if notes:
        for n in notes:
            ws.cell(rr, 1, n).font = NOTE_FONT; rr += 1
        rr += 1
    for j, h in enumerate(headers, 1):
        c = ws.cell(rr, j, h); c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN; c.alignment = WRAP
    rr += 1
    for row in rows_data:
        for j, v in enumerate(row, 1):
            c = ws.cell(rr, j, v); c.border = THIN; c.alignment = WRAP
        rr += 1
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(4, 1)

# ---------- 附件01 退款申请单导出 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '退款申请单'
hdr = ['申请单号','渠道','订单号','SKU','申请类型','客户主张金额','申请理由','凭证状态','前次申请单号','创建时间']
data = [[a[0],a[1],a[2],a[3],a[4]+' '+a[5],a[6],a[7],a[8],a[9],a[10]] for a in APPS]
style_sheet(ws, hdr, data, [18,20,10,10,22,16,40,26,14,17],
 '棉朵BloomBaby · 附件01 退款/补偿申请单导出（2025-11-05与11-10两批）',
 notes=['口径说明：①申请类型：T1取消未发货/T2客户原因退货/T3质量破损发错/T4运费补偿/T5换货差价/T6重复申请/T7安全类；②客户主张金额为客户填写金额，非核定金额；③凭证状态"缺失"表示所需凭证不齐；④前次申请单号非"—"表示同订单存在历史申请。'])
wb.save(os.path.join(ATT, '附件01_退款申请单导出.xlsx'))

# ---------- 附件02 售后退款处理规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '处理规则明细'
hdr = ['规则编号','规则名称','适用情形','应退/应补核算公式','凭证要求','特殊条款']
data = [[r[0],r[1],r[2],r[3],r[4],r[5]] for r in RULES]
style_sheet(ws, hdr, data, [9,20,44,52,30,52],
 '棉朵BloomBaby · 附件02 售后退款处理规则手册（AR-01~AR-10，2025-11-05版）',
 notes=['口径说明：①应退/应补金额按订单实付明细计算（附件03），非客户主张金额；②退货运费标准按退货包裹计：美国站非大件$8.95/包裹、大件$25.00/包裹；欧洲站（DE/UK）非大件€7.50/包裹、大件€30.00/包裹；墨西哥站MX$150/包裹；大件=出行类（BB-/CS-/MB-前缀）或重量≥3kg；③窗口=签收日+30天。'])
ws2 = wb.create_sheet('退货窗口与保修')
hdr2 = ['判定项','规则','说明']
data2 = [
 ['退货窗口','签收日+30天','申请日≤截止日为窗口内（AR-03）；>截止日为窗口外（AR-09）；质量/安全问题不受窗口限制（AR-04/AR-08）'],
 ['品类保修期','喂养/家居/玩具/健康=12个月；出行大件=24个月；服饰/配件=6个月；消耗品无保修','保修期自签收日起算'],
 ['运费补偿判定','签收日>发货日+渠道物流时效上限→AR-05','渠道时效见附件05；2025-11-08起发货订单上限+2天'],
]
style_sheet(ws2, hdr2, data2, [16,60,80],
 '棉朵BloomBaby · 附件02 退货窗口与保修口径',
 notes=['口径说明：窗口与保修判定须结合附件03订单签收日期逐单计算。'])
wb.save(os.path.join(ATT, '附件02_售后退款处理规则.xlsx'))

# ---------- 附件03 订单费用明细底表 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '订单费用底表'
hdr = ['订单号','渠道','下单时间','SKU','数量','商品单价','商品小计','运费实付','实付合计','币种','签收日期','履约状态','发货时间','前次退款记录','客户邮箱','客户姓氏']
data = [list(o) for o in ALL_ORDERS]
style_sheet(ws, hdr, data, [10,19,17,10,6,10,10,9,10,6,12,13,12,44,28,10],
 '棉朵BloomBaby · 附件03 订单费用明细底表（40单，2025-09~11）',
 notes=['口径说明：①实付合计=商品小计+运费实付；②前次退款记录格式：申请单号|日期|规则|金额|状态；③待发货/未发货订单运费实付=0；④签收日期"—"表示未签收。'])
wb.save(os.path.join(ATT, '附件03_订单费用明细底表.xlsx'))

# ---------- 附件04 审批权限与时效矩阵 ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '审批权限矩阵'
hdr = ['档位','金额条件（USD折算）','审批层级','适用情形']
data = [[a,b,c,d] for a,b,c,d in APPROVAL]
style_sheet(ws, hdr, data, [8,34,30,26],
 '棉朵BloomBaby · 附件04 审批权限矩阵（2025-11-05版）',
 notes=['口径说明：①档位判定按应退/应补金额的USD折算值；②S/D/E档为强制档位，不受金额条件影响；③EUR×7.80÷7.10、MXN×0.41÷7.10折算USD（2025-10均值）。']+[n for n in APPROVAL_NOTE])
ws2 = wb.create_sheet('审批时效')
hdr2 = ['申请创建时间','审批时效','说明']
data2 = [
 ['2025-11-05~11-07（常规期）','24小时','自创建时间起算'],
 ['2025-11-08~11-21（双11大促期）','12小时','大促期间审批时效收紧'],
 ['安全类AR-08（任意时间）','4小时','安全类最高优先'],
 ['凭证缺失AR-10','不进入审批','补件时限7个自然日，逾期驳回'],
]
style_sheet(ws2, hdr2, data2, [30,14,60],
 '棉朵BloomBaby · 附件04 审批时效规则',
 notes=['口径说明：审批截止时间=申请创建时间+对应审批时效。'])
wb.save(os.path.join(ATT, '附件04_审批权限与时效矩阵.xlsx'))

# ---------- 附件05 退款凭证与材料清单 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '凭证材料清单'
hdr = ['申请类型','必需凭证','补充说明','缺失处理']
data = [
 ['T1取消未发货','订单号+取消原因说明','—','缺订单号→请客户补充'],
 ['T2客户原因退货','订单截图+退货物流单号（寄出后补充）','破损类另需现场照片','凭证不齐→AR-10暂缓7日补件'],
 ['T3质量/破损/发错','产品照片+退货物流单号','发错货需订单SKU与实收SKU对比照片','凭证不齐→AR-10暂缓'],
 ['T4运费补偿','物流轨迹截图（显示签收时间）','—','缺轨迹→请客户提供承运商单号'],
 ['T5换货差价','换货订单号+差价截图','—','缺换货单→核实后补件'],
 ['T6重复申请','系统自动带出前次退款记录','—','无需客户凭证'],
 ['T7安全类','安全问题照片+文字描述','立即冻结相关SKU','缺照片→仍按AR-08受理但标注待补'],
 ['T9窗口外驳回','无需凭证','—','直接答复'],
]
style_sheet(ws, hdr, data, [18,52,40,34],
 '棉朵BloomBaby · 附件05 退款凭证与材料清单（2025-11-05版）',
 notes=['口径说明：①凭证状态以附件01导出为准；②AR-10暂缓后补件时限7个自然日，逾期自动驳回；③安全类缺照片不阻断受理但须标注。'])
wb.save(os.path.join(ATT, '附件05_退款凭证与材料清单.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '逐单审批匹配明细'
hdr = ['申请单号','订单号','SKU','申请类型','匹配规则','应退/应补金额(原币)','USD折算($)','审批层级','审批时效(h)','审批截止时间','凭证状态','处置结论']
data = []
for r in calc:
    amt = '%.2f %s'%(r['refund'],r['cur']) if r['refund'] is not None else '暂缓（预估%.2f %s）'%(r['merch']-return_ship(r['sku'],r['ch']),r['cur'])
    usd_s = '%.2f'%r['amt_usd'] if r['amt_usd'] is not None else '—'
    concl = {'AR-01':'全额退款，专员直批','AR-02':'不予取消','AR-03':'按公式退款','AR-04':'全额退款','AR-05':'运费补偿','AR-06':'差价+安抚金补偿','AR-07':'驳回重复部分','AR-08':'安全类全额退+冻结SKU','AR-09':'窗口外驳回','AR-10':'暂缓补件'}[r['rule']]
    data.append([r['apid'],r['order'],r['sku'],r['aname'],r['rule'],amt,usd_s,r['tier'],r['sla_h'],r['deadline'],r['evid'],concl+'｜'+r['note']])
style_sheet(ws, hdr, data, [18,10,10,20,9,18,10,20,10,17,22,60],
 '棉朵BloomBaby · 退款申请审批匹配报告（基准日2025-11-10）· 逐单审批匹配明细',
 notes=['口径说明：①应退/应补按附件02公式+附件03订单明细计算，非客户主张金额；②USD折算按附件04汇率；③审批档位按USD金额+强制档位（S/D/E）判定；④审批截止=创建时间+时效（常规24h/大促12h/安全4h）。'])

ws2 = wb.create_sheet('金额核算明细')
hdr2 = ['申请单号','订单号','币种','商品小计','运费实付','退货运费标准','核算公式','应退/应补(原币)','USD折算']
data2 = []
for r in calc:
    if r['rule']=='AR-03':
        rs=return_ship(r['sku'],r['ch'])
        formula='商品小计%.2f-退货运费%.2f'%(r['merch'],rs)
        data2.append([r['apid'],r['order'],r['cur'],'%.2f'%r['merch'],'%.2f'%r['shipfee'],'%.2f'%rs,formula,'%.2f'%r['refund'],'%.2f'%r['amt_usd']])
    elif r['rule']=='AR-04':
        data2.append([r['apid'],r['order'],r['cur'],'%.2f'%r['merch'],'%.2f'%r['shipfee'],'—','商品小计+运费实付（全额）','%.2f'%r['refund'],'%.2f'%r['amt_usd']])
    elif r['rule']=='AR-01':
        data2.append([r['apid'],r['order'],r['cur'],'%.2f'%r['merch'],'%.2f'%r['shipfee'],'—','实付合计全额','%.2f'%r['refund'],'%.2f'%r['amt_usd']])
    elif r['rule']=='AR-05':
        data2.append([r['apid'],r['order'],r['cur'],'—','%.2f'%r['shipfee'],'—','运费实付×50%%=%.2f（封顶$15）'%(r['refund'] if r['refund'] else 0),'%.2f'%r['refund'],'%.2f'%r['amt_usd']])
    elif r['rule']=='AR-06':
        data2.append([r['apid'],r['order'],r['cur'],'—','—','—','差价$12.00+安抚金$5.00','%.2f'%r['refund'],'%.2f'%r['amt_usd']])
    elif r['rule']=='AR-08':
        data2.append([r['apid'],r['order'],r['cur'],'%.2f'%r['merch'],'%.2f'%r['shipfee'],'—','实付合计全额（安全类）','%.2f'%r['refund'],'%.2f'%r['amt_usd']])
    elif r['rule']=='AR-10':
        est=r['merch']-return_ship(r['sku'],r['ch'])
        data2.append([r['apid'],r['order'],r['cur'],'%.2f'%r['merch'],'%.2f'%r['shipfee'],'%.2f'%return_ship(r['sku'],r['ch']),'预估=商品小计-退货运费（暂缓）','%.2f(预估)'%est,'%.2f'%(usd(est,r['cur']))])
    else:
        data2.append([r['apid'],r['order'],r['cur'],'%.2f'%r['merch'],'%.2f'%r['shipfee'],'—','前次已退，本次应退=0','0.00','0.00'])
style_sheet(ws2, hdr2, data2, [18,10,7,11,10,14,44,14,10],
 '棉朵BloomBaby · 金额核算明细',
 notes=['口径说明：①退货运费标准按包裹：US非大件$8.95/大件$25.00、EU非大件€7.50/大件€30.00、MX站MX$150；②AR-05封顶$15按USD折算原币；③AR-10为预估金额，补件后按正式规则核算。'])

ws3 = wb.create_sheet('审批权限与时效')
hdr3 = ['申请单号','匹配规则','应退/应补USD','档位判定依据','审批层级','审批时效','审批截止']
data3 = []
for r in calc:
    if r['rule'] in ('AR-08','AR-07','AR-10'):
        basis = {'AR-08':'安全类强制S档','AR-07':'重复申请强制D档','AR-10':'凭证缺失E档暂缓'}[r['rule']]
    elif r['amt_usd'] is not None and r['amt_usd']<=50:
        basis='%.2f≤50→A档'%r['amt_usd']
    elif r['amt_usd'] is not None and r['amt_usd']<=200:
        basis='%.2f∈(50,200]→B档'%r['amt_usd']
    else:
        basis='%.2f>200→C档'%r['amt_usd']
    data3.append([r['apid'],r['rule'],'%.2f'%r['amt_usd'] if r['amt_usd'] is not None else '—',basis,r['tier'],r['sla_h'],r['deadline']])
style_sheet(ws3, hdr3, data3, [18,9,11,26,26,10,17],
 '棉朵BloomBaby · 审批权限与时效判定',
 notes=['口径说明：①档位按USD折算金额判定，S/D/E强制档位优先于金额档；②审批时效：常规24h/大促12h/安全4h。'])

ws4 = wb.create_sheet('边界与异常说明')
hdr4 = ['申请单号','异常类型','说明']
data4 = [
 ['AP-20251105-005','窗口外驳回','签收09-25+30天=截止10-25，申请11-05窗口外41天；理由"孩子不喜欢"属个人原因→AR-09不予退货，应退=0；可给≤$10挽留券'],
 ['AP-20251110-009','安全类豁免窗口','签收10-05已超30天窗口（36天），但卡扣安全隐患属AR-08安全类→不受窗口限制；应退=实付$149.00；S档会签+4h+冻结SKU排查'],
 ['AP-20251110-010','凭证缺失暂缓','申请类型T2但凭证"缺失"→AR-10暂缓7日补件（截止11-17）；预估应退=€13.50-€7.50=€6.00→$6.59，补件后按A档专员直批'],
 ['AP-20251110-011','重复申请+逾期退款','前次AP-3011-001已于10-30退$26.75（=35.70-8.95）；本次应退=0；客户称未到账→退款预计11-04~11-06已逾期→同步升级支付专员核查到账'],
 ['AP-20251110-012','质量问题豁免窗口','签收10-08已超30天窗口（33天），但FM-02保修12个月内质量故障→AR-04不受窗口限制；应退=实付$79.99→B档主管12h'],
 ['AP-20251110-008','大件退货运费','BB-1000属大件→退货运费$25.00/包裹；应退=398.00-25.00=$373.00→C档双批'],
]
style_sheet(ws4, hdr4, data4, [18,18,110],
 '棉朵BloomBaby · 边界与异常说明',
 notes=['口径说明：本表覆盖窗口外、安全豁免、凭证暂缓、重复逾期、大件运费6类边界。'])
wb.save(os.path.join(DEL, '退款申请审批匹配报告.xlsx'))

# ---------- derived.json ----------
json.dump(dict(apps=[list(a) for a in APPS], orders=[list(o) for o in ALL_ORDERS],
               calc=[{k:(str(v) if isinstance(v,(date,datetime)) else v) for k,v in r.items()} for r in calc],
               fx=FX),
          open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1, default=str)
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
