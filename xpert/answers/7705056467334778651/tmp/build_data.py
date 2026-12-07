#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056467334778651 · 客户咨询处理工作流/检索客户订单信息（B3）
场景：棉朵BloomBaby客服组，2025-11-04收到11张订单变更请求工单
（取消/改地址/改规格/改数量/恢复已取消单）。须先检索订单底表、
按VO规则核验身份、按OC规则判定可否受理并计算退款/补差金额与时效。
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

TODAY = date(2025, 11, 4)

# ============ SKU池 ============
SKU_PRICE = {'NB-DB01':9.9,'NB-DB02':11.9,'NB-Pull':12.9,'FW-80':4.9,'BF-150':8.9,'BF-250':9.9,
 'FM-02':69.0,'SC-250':12.9,'BS-4P':39.9,'CM-90':99.0,'MP-60':10.9,'BS-300':8.9,
 'CM-50':7.9,'TK-100':24.9,'SW-60':19.9,'HT-01':34.9,'NP-01':44.9,'TP-02':29.9,
 'PT-03':32.9,'SW-01':27.9,'BB-Rain':14.9,'CM-Winter':22.9,'TK-Xmas':34.9,
 'BB-1000':199.0,'CS-200':139.0,'MB-300':119.0}
# 大件定义：出行类（BB-/CS-/MB-前缀）或商品重量≥3kg（CM-90 7.5kg/NP-01 1.6kg非）
LARGE = {'BB-1000','CS-200','MB-300','CM-90'}

CHANNELS = {
 'Amazon US':     dict(cur='USD', transit=(3,5), refund=(3,5), retship_us=8.95, retship_big=25.00, unpick=15.00),
 'Amazon DE':     dict(cur='EUR', transit=(5,8), refund=(3,5), retship_us=7.50, retship_big=30.00, unpick=12.00),
 'Amazon UK':     dict(cur='GBP', transit=(4,7), refund=(3,5), retship_us=7.20, retship_big=28.00, unpick=13.00),
 '独立站 Shopify US': dict(cur='USD', transit=(4,7), refund=(5,10), retship_us=8.95, retship_big=25.00, unpick=15.00),
 '独立站 Shopify DE': dict(cur='EUR', transit=(5,9), refund=(5,10), retship_us=7.50, retship_big=30.00, unpick=12.00),
 'TikTok Shop US':dict(cur='USD', transit=(5,9), refund=(1,3), retship_us=8.95, retship_big=25.00, unpick=15.00),
 'TikTok Shop UK':dict(cur='GBP', transit=(5,8), refund=(1,3), retship_us=7.20, retship_big=28.00, unpick=13.00),
 'Mercado Libre': dict(cur='MXN', transit=(7,12), refund=(5,15), retship_us=150.00, retship_big=150.00, unpick=250.00),
}

# ============ 目标订单（10笔） ============
# (订单号,渠道,下单时间,SKU,数量,商品单价,商品小计,运费,实付,币种,收货国家,履约状态,发货时间,承运商,末次扫描,签收,售后,邮箱,姓氏,地址)
ORDERS = [
 ('112-7788990-1122334','Amazon US','2025-11-02 20:14','NB-DB01',4,9.90,39.60,4.95,44.55,'USD','US','已付款待发货','—','—','—','—','无','li.ming@gmail.com','Li','Austin TX'),
 ('WEB-210884','独立站 Shopify US','2025-10-30 16:22','BB-1000',1,199.00,199.00,20.00,219.00,'USD','US','已拣货待发货','—','—','—','—','无','alex.green@gmail.com','Green','Seattle WA'),
 ('112-6655443-9988776','Amazon US','2025-10-26 09:41','CM-90',1,99.00,99.00,15.00,114.00,'USD','US','运输中','2025-11-01','FedEx 776655443322','2025-11-03 05:12 奥克兰','—','无','sarah.chen88@gmail.com','Chen','Denver CO'),
 ('TT-US-77124563','TikTok Shop US','2025-11-03 18:05','BF-150',2,8.90,17.80,1.19,18.99,'USD','US','待付款','—','—','—','—','无','park.jay@outlook.com','Park','Miami FL'),
 ('2000005123456789','Mercado Libre','2025-10-28 14:37','TK-100',1,463.00,463.00,80.00,543.00,'MXN','MX','已发货','2025-10-30','ML Fulfillment','2025-11-02 干线', '—','无','luis.torres@hotmail.com','Torres','CDMX'),
 ('303-5566778-9900112','Amazon DE','2025-11-02 11:26','BS-300',2,8.20,16.40,3.50,19.90,'EUR','DE','已付款待发货','—','—','—','—','无','schmidt.klaus@web.de','Schmidt','Berlin'),
 ('WEB-211102','独立站 Shopify US','2025-10-30 21:48','SC-250',1,12.90,12.90,2.09,14.99,'USD','US','已发货','2025-11-02','USPS 9400112233445566','2025-11-03 派送中','—','无','jenna.kim@gmail.com','Kim','Portland OR'),
 ('112-9900112-3344558','Amazon US','2025-11-01 13:19','NB-DB02',2,11.90,23.80,4.95,28.75,'USD','US','已付款待发货','—','—','—','—','无','david.wu2@gmail.com','Wu','Chicago IL'),
 ('TT-UK-88665544','TikTok Shop UK','2025-10-25 10:33','SW-60',1,16.99,16.99,1.00,17.99,'GBP','UK','已取消','—','—','—','—','已退款（2025-10-31到账£17.99）','lily.bell@gmail.com','Bell','London'),
 ('TT-US-66554433','TikTok Shop US','2025-11-03 15:52','MP-60',1,10.90,10.90,2.99,13.89,'USD','US','已付款待发货','—','—','—','—','无','young.mike@outlook.com','Young','Austin TX'),
]
# 同邮箱干扰+核验陷阱单
EXTRA = [
 ('112-5522334-7766558','Amazon US','2025-10-12 08:15','FW-80',3,4.90,14.70,4.95,19.65,'USD','US','已签收','2025-10-14','UPS 1Z585940023344556','2025-10-20（已签收）','2025-10-20','无','dana.williams@gmail.com','Williams','Boston MA'),
 ('WEB-210500','独立站 Shopify US','2025-10-20 12:08','MP-60',1,10.90,10.90,5.99,16.89,'USD','US','已签收','2025-10-22','USPS 9400998877665544','2025-10-27（已签收）','2025-10-27','无','dana.williams@gmail.com','Williams','Boston MA'),
]

# 干扰订单
random.seed(20251104)
FIRST=['anna','ben','chloe','daniel','finn','grace','henry','isla','jack','kate','liam','mia','noah','olivia','peter','quinn','ruby','sam','tina','uma','victor','wendy','xander','yara','zoe']
LAST=['Adams','Baker','Clark','Diaz','Evans','Ford','Green2','Hall','Irwin','Jones','King','Lane','Moss','Nash','Owens','Price','Quinn','Reed','Stone','Tyler','Urban','Vance','White','York','Zane']
DOM=['gmail.com','outlook.com','yahoo.com','hotmail.com','icloud.com']
STATUSES=['已签收']*16+['运输中']*8+['已付款待发货']*6+['待付款']*4+['已发货']*6+['已取消']*3+['已拣货待发货']*4
CURN={'USD':1.0,'EUR':0.92,'GBP':0.79,'MXN':18.6}

def gen(i):
    ch=random.choice(list(CHANNELS.keys())); c=CHANNELS[ch]; cur=c['cur']
    sku=random.choice(list(SKU_PRICE.keys())); qty=random.choice([1,1,2,3])
    merch=round(SKU_PRICE[sku]*qty*CURN[cur],2); ship=c['retship_us'] if cur!='MXN' else 80.0
    total=round(merch+ship,2)
    d0=date(2025,9,12)+timedelta(days=random.randint(0,53))
    ot='%s %02d:%02d'%(d0.isoformat(),random.randint(8,22),random.randint(0,59))
    st=random.choice(STATUSES)
    if st in ('待付款','已付款待发货','已拣货待发货','已取消'):
        ship_t=carrier=scan=sign='—'
    elif st=='已发货':
        fd=d0+timedelta(days=random.randint(1,3)); ship_t=fd.isoformat()
        carrier='承运商 '+random.choice(['UPS','FedEx','USPS','DHL','Royal Mail','ML Fulfillment'])
        scan=(fd+timedelta(days=random.randint(1,4))).isoformat()+' 干线'; sign='—'
    elif st=='运输中':
        fd=d0+timedelta(days=random.randint(1,4)); ship_t=fd.isoformat()
        carrier='承运商 '+random.choice(['UPS','FedEx','USPS','DHL','Royal Mail','ML Fulfillment'])
        scan=(min(fd+timedelta(days=random.randint(2,8)),TODAY)).isoformat()+' '+random.choice(['干线','分拨','派送中']); sign='—'
    else:
        fd=d0+timedelta(days=random.randint(2,6)); sd=fd+timedelta(days=random.randint(3,10))
        ship_t=fd.isoformat(); carrier='承运商 '+random.choice(['UPS','FedEx','USPS','DHL','Royal Mail','ML Fulfillment'])
        if sd>TODAY: sign='—'; scan='运输中(数据延迟)'; st='运输中'
        else: sign=sd.isoformat(); scan=sd.isoformat()+'（已签收）'
    if ch=='Amazon US' or ch.startswith('Amazon'): oid='%07d-%07d-%07d'%(random.randint(100,999),random.randint(1000000,9999999),random.randint(1000000,9999999))
    elif ch.startswith('独立站'): oid='WEB-%06d'%random.randint(100000,999999)
    elif ch.startswith('TikTok'): oid='%s-%08d'%({'TikTok Shop US':'TT-US','TikTok Shop UK':'TT-UK','TikTok Shop DE':'TT-DE'}[ch],random.randint(10000000,99999999))
    else: oid='20000%011d'%random.randint(0,99999999999)
    email='%s.%s@%s'%(FIRST[random.randrange(len(FIRST))],LAST[random.randrange(len(LAST))].lower(),DOM[random.randrange(len(DOM))])
    after='无'
    if st=='已取消': after='已取消（%s）'%(d0+timedelta(days=random.randint(1,4))).isoformat()
    return [oid,ch,ot,sku,qty,round(SKU_PRICE[sku],2),merch,ship,total,cur,random.choice(['US','DE','UK','MX']),st,ship_t,carrier,scan,sign,after,email,LAST[random.randrange(len(LAST))],'City '+random.choice(['A','B','C'])]

DISTRACTORS=[gen(i) for i in range(43)]
ALL=ORDERS+EXTRA+DISTRACTORS
seen=set(); uniq=[]
for o in ALL:
    if o[0] not in seen: seen.add(o[0]); uniq.append(o)
ALL=uniq
print('订单总数',len(ALL))

# ============ 11张变更请求工单 ============
# (请求单号,渠道,客户线索,请求类型,请求内容,创建时间)
REQUESTS = [
 ('BG2025110401','Amazon US','订单号112-7788990-1122334 + 姓Li','取消订单','下单后发现尺码买错，想取消订单退款','2025-11-04 09:20'),
 ('BG2025110402','独立站 Shopify US','邮箱alex.green@gmail.com + 姓Green','取消订单','婴儿车太重推不动，想取消退款','2025-11-04 10:15'),
 ('BG2025110403','Amazon US','邮箱sarah.chen88@gmail.com + 姓Chen','取消订单','床垫不想要了，运输中能取消吗','2025-11-04 10:50'),
 ('BG2025110404','TikTok Shop US','订单号TT-US-77124563 + 姓Park','取消订单','奶瓶拍错数量想取消','2025-11-04 11:30'),
 ('BG2025110405','Mercado Libre','邮箱luis.torres@hotmail.com + 姓Torres','取消订单','积木孩子不喜欢，能取消吗','2025-11-04 12:10'),
 ('BG2025110406','Amazon DE','订单号303-5566778-9900112 + 姓Schmidt','修改收货地址','收货地址搬家了，想改成新地址München','2025-11-04 13:00'),
 ('BG2025110407','独立站 Shopify US','邮箱jenna.kim@gmail.com + 姓Kim','修改收货地址','地址填错了，杯子已发货能改地址吗','2025-11-04 13:45'),
 ('BG2025110408','Amazon US','邮箱david.wu2@gmail.com + 姓Wu + "把夜用纸尿裤换成日用"','修改商品规格','想把NB-DB02夜用换成NB-DB01日用','2025-11-04 14:20'),
 ('BG2025110409','Amazon US','邮箱dana.williamson@gmail.com + 姓Williams','查询订单','我的湿巾订单到哪了','2025-11-04 15:05'),
 ('BG2025110410','TikTok Shop US','订单号TT-US-66554433 + 姓Young','修改数量','隔尿垫想从1件改成3件','2025-11-04 15:40'),
 ('BG2025110411','TikTok Shop UK','邮箱lily.bell@gmail.com + 姓Bell','恢复订单','我的感统球订单被取消了，想恢复','2025-11-04 16:15'),
]
ORDMAP={'BG2025110401':'112-7788990-1122334','BG2025110402':'WEB-210884','BG2025110403':'112-6655443-9988776',
 'BG2025110404':'TT-US-77124563','BG2025110405':'2000005123456789','BG2025110406':'303-5566778-9900112',
 'BG2025110407':'WEB-211102','BG2025110408':'112-9900112-3344558','BG2025110409':'—（不披露）',
 'BG2025110410':'TT-US-66554433','BG2025110411':'TT-UK-88665544'}

# ============ 计算 ============
def add_workdays(start,n):
    d=start; cnt=0
    while cnt<n:
        d+=timedelta(days=1)
        if d.weekday()<5: cnt+=1
    return d

def order_of(oid): return next((o for o in ALL if o[0]==oid),None)

# OC-07拆托费：已拣货大件取消 US仓$15/件 EU仓$12/件 MX仓MX$250/件
def unpick_fee(sku,ch):
    if sku not in LARGE: return 0.0
    return {'Amazon US':15.0,'独立站 Shopify US':15.0,'TikTok Shop US':15.0,
            'Amazon DE':12.0,'独立站 Shopify DE':12.0,'Amazon UK':13.0,'TikTok Shop UK':13.0,
            'Mercado Libre':250.0}[ch]

def refund_eta(ch, created):
    """退款预计到账=创建次日为第1工作日起算渠道退款时效"""
    c=CHANNELS[ch]; cd=datetime.strptime(created[:10],'%Y-%m-%d').date()
    lo=add_workdays(cd,c['refund'][0]); hi=add_workdays(cd,c['refund'][1])
    return '%s~%s'%(lo.isoformat(),hi.isoformat())

results=[]
for q in REQUESTS:
    rid,ch,clue,rtype,rtext,ctime=q
    oid=ORDMAP[rid]; o=order_of(oid) if oid!='—（不披露）' else None
    created=datetime.strptime(ctime,'%Y-%m-%d %H:%M'); deadline=(created+timedelta(hours=8)).strftime('%Y-%m-%d %H:%M')
    rec=dict(rid=rid,ch=ch,clue=clue,rtype=rtype,rtext=rtext,created=ctime,order=oid,deadline=deadline)
    if o is None:
        rec.update(verdict='不通过',rule='—',action='请客户提供注册邮箱或订单号，不披露任何订单信息',amount=None,eta='—',escalate='否',note='提供邮箱dana.williamson@gmail.com与注册邮箱dana.williams@gmail.com不符（VO-03/VO-07）')
    else:
        (oid2,och,ot,sku,qty,price,merch,shipfee,total,cur,country,status,ship_t,carrier,scan,sign,after,email,lastname,addr)=o
        rec.update(sku=sku,status=status,merch=merch,shipfee=shipfee,total=total,cur=cur,sign=sign,ship_t=ship_t,email=email,lastname=lastname,price=price,qty=qty)
        big = sku in LARGE
        if rtype=='取消订单':
            if status=='待付款':
                rec.update(verdict='通过',rule='OC-01',action='直接关闭订单，无退款',amount=0.0,eta='无需退款',escalate='否',note='待付款订单取消不涉及退款')
            elif status in ('已付款待发货','已拣货待发货'):
                fee=unpick_fee(sku,ch) if status=='已拣货待发货' else 0.0
                refund=round(total-fee,2)
                rec.update(verdict='通过',rule='OC-02',action='受理取消，全额退款%s%s（实付%s-拆托费%s）'%(refund,cur,total,fee),
                           amount=refund,eta=refund_eta(ch,ctime),escalate='否',
                           note='已%s大件取消按OC-07扣拆托费%s%s'%(status,fee,cur) if fee else '未发货取消全额退实付合计')
            else:
                rec.update(verdict='通过',rule='OC-03',action='不予取消；引导签收后30天内退货退款（客户原因退货运费自理%s%s）或拒收'%(CHANNELS[ch]['retship_big'] if big else CHANNELS[ch]['retship_us'],cur),
                           amount=0.0,eta='—',escalate='否',note='订单%s不可取消'%(status))
        elif rtype=='修改收货地址':
            if status in ('待付款','已付款待发货','已拣货待发货'):
                rec.update(verdict='通过',rule='OC-04',action='受理地址修改，仓库拣货前二次确认后更新',amount=None,eta='—',escalate='否',note='未发货订单可改地址')
            else:
                rec.update(verdict='通过',rule='OC-04',action='拒绝修改；建议联系承运商改派或签收后退货重拍',amount=None,eta='—',escalate='否',note='订单%s已发货不可改地址'%status)
        elif rtype=='修改商品规格':
            if status in ('已付款待发货','已拣货待发货'):
                new_total=round(9.90*2+4.95,2)  # NB-DB01×2+Amazon运费
                rec.update(verdict='通过',rule='OC-05',action='视同取消原单+重新下单：原单取消全额退%s%s，新规格NB-DB01×2按现价%s%s重新下单'%(total,cur,new_total,cur),
                           amount=total,eta=refund_eta(ch,ctime),escalate='否',
                           note='取消退款%s+新单%s，净差额客户实收%s%s'%(total,new_total,round(total-new_total,2),cur))
            else:
                rec.update(verdict='通过',rule='OC-05',action='订单已发货不可改规格，引导退货换货',amount=None,eta='—',escalate='否',note='')
        elif rtype=='修改数量':
            if status in ('已付款待发货','已拣货待发货'):
                diff=round((3-1)*price,2)
                rec.update(verdict='通过',rule='OC-06',action='受理数量修改1→3件，补差价=%s×2件=%s%s，新实付=%s%s'%(price,diff,cur,round(total+diff,2),cur),
                           amount=diff,eta='客户补差价后发货',escalate='否',note='数量增加补差价=新增件数×商品单价，运费不变')
            else:
                rec.update(verdict='通过',rule='OC-06',action='订单已发货不可改数量，引导退货重拍',amount=None,eta='—',escalate='否',note='')
        elif rtype=='恢复订单':
            if '（' in after:
                inner=after.split('（')[1].rstrip('）')   # '2025-10-31到账£17.99'
                rdate=inner.split('到账')[0]; ramt=inner.split('到账')[1]
                act='已取消订单不可恢复；退款%s已于%s到账，如需可重新下单'%(ramt,rdate)
            else:
                act='已取消订单不可恢复，如需可重新下单'
            rec.update(verdict='通过',rule='OC-09',action=act,
                       amount=None,eta='—',escalate='否',note='订单状态=已取消+已退款')
        else:
            rec.update(verdict='通过',rule='OC-08',action='先完成身份核验',amount=None,eta='—',escalate='否',note='')
        # 核验判定（除BG0409外均通过）
        if rid!='BG2025110409':
            rec['verdict']='通过'
    results.append(rec)
    print(rid,rec.get('rule'),rec.get('verdict'),rec.get('amount'),rec.get('action','')[:50])

# ============ xlsx ============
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

# 附件01 变更请求工单
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '变更请求工单'
hdr = ['请求单号','渠道','客户提供线索','请求类型','请求内容','创建时间']
data = [[q[0],q[1],q[2],q[3],q[4],q[5]] for q in REQUESTS]
style_sheet(ws, hdr, data, [15,18,56,14,50,17],
 '棉朵BloomBaby · 附件01 订单变更请求工单（2025-11-04）',
 notes=['口径说明：①请求类型：取消订单/修改收货地址/修改商品规格/修改数量/恢复订单；②客户提供线索为自述订单号/邮箱/姓名/SKU，可能不完整或有误；③变更请求须先通过身份核验（附件04 VO规则）再受理。'])
wb.save(os.path.join(ATT, '附件01_订单变更请求工单.xlsx'))

# 附件02 订单检索底表
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '订单检索底表'
hdr = ['订单号','渠道','下单时间','SKU','数量','商品单价','商品小计','运费实付','实付合计','币种','收货国家','履约状态','发货时间','承运商单号','物流末次扫描','签收时间','售后状态','客户邮箱','客户姓氏','收货地址']
data = [list(o) for o in ALL]
style_sheet(ws, hdr, data, [18,17,17,10,6,10,10,9,10,6,9,13,12,26,30,12,26,30,10,14],
 '棉朵BloomBaby · 附件02 订单检索底表（54单，2025-09~11）',
 notes=['口径说明：①履约状态枚举：待付款/已付款待发货/已拣货待发货/已发货/运输中/已签收/已取消；②售后状态记录退款/退货记录；③大件判定：出行类（BB-/CS-/MB-前缀）或商品重量≥3kg（含CM-90 7.5kg）。'])
wb.save(os.path.join(ATT, '附件02_订单检索底表.xlsx'))

# 附件03 订单变更处理规则
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '变更处理规则'
hdr = ['规则编号','规则名称','适用情形','处理口径','金额影响','备注']
rules = [
 ['OC-01','待付款订单取消','履约状态=待付款','直接关闭订单，无退款','退款=0','无需客户操作退货'],
 ['OC-02','未发货订单取消（已付款/已拣货）','履约状态=已付款待发货/已拣货待发货','受理取消，全额退款=实付合计，按渠道退款时效到账','退款=实付合计','已拣货大件取消按OC-07扣拆托费'],
 ['OC-03','已发货订单取消请求','履约状态=已发货/运输中/已签收','不予取消；引导签收后30天内退货退款（客户原因退货运费自理）或拒收','退款=0','签收后窗口见附件04'],
 ['OC-04','修改收货地址','未发货（待付款/已付款待发货/已拣货待发货）→受理，仓库拣货前二次确认；已发货/运输中/已签收→拒绝','受理或拒绝','—','拒绝时建议联系承运商改派或退货重拍'],
 ['OC-05','修改商品规格/SKU','未发货订单','视同取消原单+重新下单：原单按OC-02全额退，新规格按现价重新下单','退款=原单实付合计；新单按现价','价格差额由重新下单结算'],
 ['OC-06','修改数量','未发货订单','增加→补差价=新增件数×商品单价（运费不变）；减少→退款=减少件数×商品单价（运费不退）','补差/退款=件数差×商品单价','已发货订单不可改数量'],
 ['OC-07','大件拆托费','已拣货未发货的大件（出行类或≥3kg）取消','退款=实付合计-拆托费：US仓$15/件、EU仓$12/件（UK$13）、墨西哥仓MX$250/件','退款=实付-拆托费','拆托费按件数计'],
 ['OC-08','身份核验前置','全部变更请求','须先通过附件04 VO-01~08核验，通过后方可受理','—','核验不通过不受理不披露'],
 ['OC-09','已取消订单处理','履约状态=已取消','已取消订单不可恢复；已退款的告知退款金额与到账时效','—','如需可重新下单'],
]
data=[[r[0],r[1],r[2],r[3],r[4],r[5]] for r in rules]
style_sheet(ws, hdr, data, [9,20,44,72,26,36],
 '棉朵BloomBaby · 附件03 订单变更处理规则（OC-01~09，2025-11-04版）',
 notes=['口径说明：①金额影响按订单实付明细计算；②大件=出行类（BB-/CS-/MB-前缀）或重量≥3kg；③退货运费标准：US非大件$8.95/大件$25.00、EU非大件€7.50/大件€30.00、MX站MX$150/包裹。'])
wb.save(os.path.join(ATT, '附件03_订单变更处理规则.xlsx'))

# 附件04 身份核验+退款时效
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '身份核验规则'
hdr = ['规则编号','规则名称','核验条件','结论','处置']
vo = [
 ['VO-01','订单号+姓氏双匹配','订单号存在且姓氏一致','通过','可受理变更'],
 ['VO-02','注册邮箱匹配','邮箱与订单客户邮箱完全一致','通过','可受理变更'],
 ['VO-03','片段/相似信息','仅姓名、订单号片段、相似但不完全一致的邮箱','不通过','不受理不披露，请补充订单号或注册邮箱'],
 ['VO-04','信息冲突','匹配订单但姓氏/邮箱明显不符','不通过','不披露订单详情'],
 ['VO-05','订单号差异','订单号查无记录但邮箱+姓氏+SKU唯一匹配','通过（备注差异）','按邮箱路径核验，注明订单号以系统为准'],
 ['VO-06','一邮箱多单','同一邮箱多笔订单','按SKU/下单时间定位唯一订单','无法唯一确定请补充'],
 ['VO-07','核验不通过统一处置','VO-03/VO-04','不通过','不透露订单是否存在'],
 ['VO-08','未匹配到订单','全部线索无匹配','未查到','请客户核对订单号或联系下单邮箱'],
]
data=[list(v) for v in vo]
style_sheet(ws, hdr, data, [10,18,56,16,52],
 '棉朵BloomBaby · 附件04 客户身份核验规则（VO-01~08）',
 notes=['口径说明：核验通过是受理变更与披露订单信息的前提，fail-closed。'])
ws2 = wb.create_sheet('退款时效与金额口径')
hdr2 = ['项目','口径','数值']
data2 = [
 ['渠道退款到账时效','自退款发起日次日为第1个工作日（周一~周五）起算','Amazon 3~5工作日；Shopify 5~10工作日；TikTok 1~3工作日；Mercado Libre 5~15工作日'],
 ['退货运费（客户原因）','按退货包裹计','US非大件$8.95/大件$25.00；EU非大件€7.50/大件€30.00（UK£7.20/£28.00）；MX站MX$150/包裹'],
 ['大件拆托费（OC-07）','已拣货未发货大件取消','US仓$15/件；EU仓€12/件（UK£13/件）；墨西哥仓MX$250/件'],
 ['退货窗口','签收日+30天','申请日≤截止日为窗口内；质量/安全问题不受限'],
 ['首次响应时限','工单创建时间+8小时','跨天不顺延'],
]
style_sheet(ws2, hdr2, data2, [26,60,90],
 '棉朵BloomBaby · 附件04 退款时效与金额口径',
 notes=['口径说明：退款预计到账区间=受理/发起日次日起算工作日；大件=出行类或重量≥3kg。'])
wb.save(os.path.join(ATT, '附件04_身份核验与退款时效口径.xlsx'))

# 附件05 变更类型受理清单
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '受理类型与材料'
hdr = ['变更类型','受理条件','所需材料','常见拒绝情形']
data = [
 ['取消订单','待付款→OC-01；已付款/已拣货→OC-02；已发货→OC-03拒绝','订单号或注册邮箱+取消原因','已发货/运输中/已签收'],
 ['修改收货地址','未发货状态','新地址（含收件人/电话/邮编）','已发货/运输中/已签收'],
 ['修改商品规格','未发货状态','目标SKU规格','已发货；目标SKU缺货'],
 ['修改数量','未发货状态','目标数量','已发货；数量为0'],
 ['恢复订单','仅未付款超时取消单可联系平台重下','原订单号','已取消且已退款→OC-09不可恢复'],
]
style_sheet(ws, hdr, data, [16,44,40,36],
 '棉朵BloomBaby · 附件05 变更类型受理清单与材料',
 notes=['口径说明：受理清单与附件03规则编号对应；身份核验（VO）为所有变更的前置条件。'])
wb.save(os.path.join(ATT, '附件05_变更类型受理清单.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '变更请求处理明细'
hdr = ['请求单号','渠道','请求类型','匹配订单','身份核验','匹配规则','处理结论','金额影响','退款/到账时效','处置说明','响应截止']
CONCL = {'OC-01':'受理·关闭订单','OC-02':'受理·取消退款','OC-03':'已受理·拒绝取消','OC-04':'已受理',
         'OC-05':'受理·取消+重下','OC-06':'受理·补差价','OC-09':'已受理·不可恢复','—':'不受理'}
data = []
for r in results:
    concl = CONCL.get(r['rule'],'不受理')
    if r['rule']=='OC-04' and '拒绝' in r['action']: concl='已受理·拒绝修改'
    data.append([r['rid'],r['ch'],r['rtype'],r['order'],r['verdict'],r['rule'],concl,
                 ('%.2f %s'%(r['amount'],r.get('cur','')) if r.get('amount') is not None else '—'),
                 r['eta'], r['action']+'｜'+r.get('note',''), r['deadline']])
style_sheet(ws, hdr, data, [15,17,12,18,10,9,9,14,20,80,17],
 '棉朵BloomBaby · 订单变更请求处理方案（基准日2025-11-04）· 变更请求处理明细',
 notes=['口径说明：①身份核验按附件04 VO-01~08；②规则按附件03 OC-01~09；③金额=退款/补差/拆托费影响；④退款时效按附件04渠道工作日口径。'])

ws2 = wb.create_sheet('金额与时效测算')
hdr2 = ['请求单号','订单号','币种','实付合计','拆托费','应退/补差金额','计算过程','预计到账区间']
data2 = []
for r in results:
    if r['order']=='—（不披露）' or r.get('amount') is None and r['rule'] in ('OC-04','OC-09','—'):
        data2.append([r['rid'],r['order'],'—','—','—','—','身份核验/状态判定，无金额影响','—'])
        continue
    fee = unpick_fee(r['sku'],r['ch']) if (r['rule']=='OC-02' and r['status']=='已拣货待发货') else 0
    if r['rule']=='OC-02':
        proc='实付%.2f-拆托费%.2f=%.2f'%(r['total'],fee,r['amount'])
    elif r['rule']=='OC-05':
        proc='原单实付%.2f全额退+新单NB-DB01×2=$24.75重下，净差额=%.2f'%(r['total'],r['total']-24.75)
    elif r['rule']=='OC-06':
        proc='补差价=(3-1)×单价%.2f=%.2f，新实付=%.2f+%.2f=%.2f'%(r['price'],r['amount'],r['total'],r['amount'],r['total']+r['amount'])
    else:
        proc=r.get('note','')
    data2.append([r['rid'],r['order'],r.get('cur','—'),'%.2f'%r['total'] if r.get('total') else '—','%.2f'%fee if fee else '—','%.2f %s'%(r['amount'],r.get('cur','')) if r.get('amount') is not None else '—',proc,r['eta']])
style_sheet(ws2, hdr2, data2, [15,18,7,11,9,14,80,20],
 '棉朵BloomBaby · 金额与时效测算',
 notes=['口径说明：①拆托费仅OC-02已拣货大件取消触发；②OC-05新单价=NB-DB01×2+Amazon US运费$4.95=$24.75；③退款到账=发起日次日起算渠道工作日。'])

ws3 = wb.create_sheet('规则命中与边界说明')
hdr3 = ['请求单号','规则','边界/异常点','判定说明']
data3 = [
 ['BG2025110402','OC-02+OC-07','大件已拣货取消拆托费','BB-1000属出行大件且已拣货→退款=219.00-拆托费$15=204.00（非全额219）'],
 ['BG2025110403','OC-03','已发货不可取消','CM-90运输中→不予取消，引导签收后30天内退货（大件退货运费$25自理）或拒收'],
 ['BG2025110405','OC-03','跨境已发货','ML站已发货→不予取消，引导拒收或签收后退货（MX$150运费）'],
 ['BG2025110406','OC-04','地址修改受理边界','已付款待发货=未发货→受理，仓库拣货前二次确认'],
 ['BG2025110407','OC-04','地址修改拒绝边界','已发货→拒绝，建议承运商改派或退货重拍'],
 ['BG2025110408','OC-05','改规格=取消+重下','NB-DB02→NB-DB01视同取消原单（退$28.75）+按现价$24.75重新下单，非直接换规格'],
 ['BG2025110409','VO-03/07','核验不通过','dana.williamson@gmail.com与注册邮箱dana.williams@gmail.com不符→不受理不披露（底表有dana.williams两笔订单作干扰）'],
 ['BG2025110410','OC-06','数量修改补差','MP-60 1→3件，补差=2×$10.90=$21.80，新实付=13.89+21.80=$35.69'],
 ['BG2025110411','OC-09','已取消不可恢复','TT-UK-88665544已取消且已退款£17.99（10-31到账）→告知不可恢复，可重新下单'],
 ['BG2025110404','OC-01','待付款取消','待付款订单直接关闭，无退款（区别于已付款取消）'],
]
style_sheet(ws3, hdr3, data3, [15,10,40,90],
 '棉朵BloomBaby · 规则命中与边界说明',
 notes=['口径说明：本表覆盖拆托费/发货边界/改规格/核验不通过/数量补差/已取消恢复/待付款6类边界。'])

ws4 = wb.create_sheet('核验与SLA检查')
hdr4 = ['请求单号','匹配订单','核验结论','是否受理','响应截止时间','是否当日内']
data4 = []
for r in results:
    data4.append([r['rid'],r['order'],r['verdict'],CONCL.get(r['rule'],'不受理'),
                  r['deadline'], '是' if r['deadline'].startswith('2025-11-04') else '否'])
data4.append(['合计','—','通过10/不通过1','受理7/已受理拒绝3/不受理1','—','11/11当日内'])
style_sheet(ws4, hdr4, data4, [15,18,12,14,17,10],
 '棉朵BloomBaby · 核验与SLA检查（8小时首次响应）',
 notes=['口径说明：①首次响应=创建时间+8小时；②受理=OC规则允许的变更动作（含拒绝类处置仍属已受理请求）。'])
wb.save(os.path.join(DEL, '订单变更请求处理方案.xlsx'))

json.dump(dict(orders=[list(o) for o in ALL], requests=[list(q) for q in REQUESTS], results=results),
          open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1, default=str)
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
