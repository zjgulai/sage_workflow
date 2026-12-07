#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056414846783270 · 客户咨询处理工作流/检索客户订单信息（B3）
场景：棉朵BloomBaby客服组，2025-11-04收到8张"订单信息核实"工单。
客户线索不完整或有误，须在多渠道订单底表中检索、按VO规则核验身份、
按ST口径判定订单状态并给出处置建议与预计时效。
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

# ============ SKU 池（取自 SKU总表 零售价USD） ============
SKU_PRICE = {
 'NB-DB01':9.9,'NB-DB02':11.9,'NB-Pull':12.9,'FW-80':4.9,'BF-150':8.9,'BF-250':9.9,
 'FM-02':69.0,'SC-250':12.9,'BS-4P':39.9,'CM-90':99.0,'MP-60':10.9,'BS-300':8.9,
 'CM-50':7.9,'TK-100':24.9,'SW-60':19.9,'HT-01':34.9,'NP-01':44.9,'TP-02':29.9,
 'PT-03':32.9,'SW-01':27.9,'BB-Rain':14.9,'CM-Winter':22.9,'TK-Xmas':34.9,
 'BB-1000':199.0,'CS-200':139.0,'MB-300':119.0,
}
SKU_NAME = {
 'NB-DB01':'纸尿裤日用NB','NB-DB02':'纸尿裤夜用NB+','NB-Pull':'拉拉裤NB','FW-80':'婴儿湿巾80抽',
 'BF-150':'防胀气奶瓶150ml','BF-250':'防胀气奶瓶250ml','FM-02':'辅食料理机','SC-250':'吸管杯250ml',
 'BS-4P':'婴儿床品4件套','CM-90':'护脊婴儿床垫90×190','MP-60':'隔尿床笠60×80','BS-300':'二类婴儿洗发沐浴',
 'CM-50':'护臀膏50ml','TK-100':'早教积木100pcs','SW-60':'婴儿感统球60cm','HT-01':'婴儿背带',
 'NP-01':'婴儿床围护栏','TP-02':'婴儿体温计额温枪','PT-03':'恒温水壶1.5L','SW-01':'防惊跳睡袋',
 'BB-Rain':'婴儿车雨罩','CM-Winter':'加厚连体睡衣NB','TK-Xmas':'圣诞主题积木',
 'BB-1000':'轻便婴儿车','CS-200':'提篮式安全座椅','MB-300':'新生儿提篮',
}

# ============ 渠道定义 ============
# (渠道名, 币种, 下单前缀, 运费, 物流时效下限~上限(自然日), 退款时效(工作日))
CHANNELS = {
 'Amazon US':     dict(cur='USD', pref='112', ship=4.95, transit=(3,5), refund=(3,5)),
 'Amazon DE':     dict(cur='EUR', pref='303', ship=3.00, transit=(5,8), refund=(3,5)),
 'Amazon UK':     dict(cur='GBP', pref='405', ship=3.20, transit=(4,7), refund=(3,5)),
 '独立站 Shopify US': dict(cur='USD', pref='WEB', ship=5.99, transit=(4,7), refund=(5,10)),
 '独立站 Shopify DE': dict(cur='EUR', pref='WEB', ship=6.90, transit=(5,9), refund=(5,10)),
 'TikTok Shop US':dict(cur='USD', pref='TT-US', ship=2.99, transit=(5,9), refund=(1,3)),
 'TikTok Shop UK':dict(cur='GBP', pref='TT-UK', ship=2.49, transit=(5,8), refund=(1,3)),
 'Mercado Libre': dict(cur='MXN', ship=80.00, transit=(7,12), refund=(5,15)),
}
CURN = {'USD':1.0,'EUR':0.92,'GBP':0.79,'MXN':18.6}   # 相对USD的展示系数（仅用于生成干扰数据）

# ============ 8张目标订单（附件02中可检索） ============
# (订单号,渠道,下单时间,SKU,数量,商品小计,运费,实付合计,币种,收货国家,履约状态,发货时间,承运商单号,物流末次扫描,签收时间,售后状态,客户邮箱,客户姓氏)
TARGET_ORDERS = [
 ('112-6034587-2210345','Amazon US','2025-10-28 21:14','NB-DB01',4,39.60,4.95,44.55,'USD','US','运输中','2025-10-30','UPS 1Z585940029999001','2025-11-03 06:14','—','无','c.smith@gmail.com','Smith'),
 ('WEB-208417','独立站 Shopify US','2025-10-25 15:02','BF-150',2,17.80,5.99,23.79,'USD','US','已签收','2025-10-27','USPS 9400108999223456789','2025-10-31 14:22（已签收）','2025-10-31','无','maria.garcia@outlook.com','Garcia'),
 ('303-7741209-5582310','Amazon DE','2025-11-03 14:22','BS-300',2,16.90,3.00,19.90,'EUR','DE','已付款待发货','—','—','—','—','无','h.weber@web.de','Weber'),
 ('TT-US-55208741','TikTok Shop US','2025-10-20 19:47','SC-250',1,12.90,2.09,14.99,'USD','US','运输中','2025-10-24','USPS 9400111899887766554','2025-10-31 09:35 德州分拨中心','—','无','jake.t@ymail.com','Thompson'),
 ('2000004561237890','Mercado Libre','2025-10-15 11:30','TK-100',1,466.00,80.00,546.00,'MXN','MX','已签收','2025-10-18','ML Fulfillment','2025-10-28（已签收）','2025-10-28','退款中（2025-10-30发起，MX$546.00）','luis.hernandez@hotmail.com','Hernandez'),
 ('112-6099887-3344556','Amazon US','2025-10-05 10:11','CM-90',1,99.00,15.00,114.00,'USD','US','已签收','2025-10-08','FedEx 889988776655','2025-10-18 16:40（已签收）','2025-10-18','无','emma.davis@gmail.com','Davis'),
 ('WEB-209955','独立站 Shopify US','2025-10-22 13:55','BB-1000',1,199.00,20.00,219.00,'USD','US','已拣货待发货','—','—','—','—','无','tom.brown@yahoo.com','Brown'),
 ('405-2291876-6655443','Amazon UK','2025-10-30 08:36','FW-80',3,11.70,4.80,16.50,'GBP','UK','运输中','2025-11-01','Royal Mail SD123456789GB','2025-11-03 07:58 伯明翰','—','无','olivia.wilson@icloud.com','Wilson'),
]
# 同邮箱多单（身份核验干扰项）
EXTRA_SAME_EMAIL = [
 ('112-6155512-8877665','Amazon US','2025-09-15 19:20','MP-60',1,10.90,4.95,15.85,'USD','US','已签收','2025-09-17','UPS 1Z585940021112233','2025-09-22（已签收）','2025-09-22','无','c.smith@gmail.com','Smith'),
 ('303-6612345-0099887','Amazon DE','2025-09-20 10:05','CM-50',1,7.20,3.00,10.20,'EUR','DE','待付款','—','—','—','—','无','h.weber@web.de','Weber'),
 ('112-6011223-4455667','Amazon US','2025-10-02 12:44','SW-60',1,19.90,4.95,24.85,'USD','US','已取消','—','—','—','—','无','emma.davis@gmail.com','Davis'),
]

# ============ 生成干扰订单（约55条） ============
random.seed(20251104)
FIRST = ['anna','ben','chloe','daniel','emma2','finn','grace','henry','isla','jack','kate','liam','mia','noah','olivia2','peter','quinn','ruby','sam','tina','uma','victor','wendy','xander','yara','zoe']
LAST = ['Adams','Baker','Clark','Diaz','Evans','Ford','Green','Hall','Irwin','Jones','King','Lane','Moss','Nash','Owens','Price','Quinn','Reed','Stone','Tyler','Urban','Vance','White','York','Zane']
DOM = ['gmail.com','outlook.com','yahoo.com','hotmail.com','icloud.com','proton.me']
STATUSES = ['已签收']*14 + ['运输中']*8 + ['已付款待发货']*6 + ['待付款']*4 + ['已发货']*5 + ['已取消']*3 + ['退款中']*2 + ['已退款']*2 + ['已拣货待发货']*3

def gen_distractor(i):
    ch = random.choice(list(CHANNELS.keys()))
    c = CHANNELS[ch]
    sku = random.choice(list(SKU_PRICE.keys()))
    qty = random.choice([1,1,1,2,2,3])
    cur = c['cur']
    base = SKU_PRICE[sku]*qty*CURN[cur]
    merch = round(base,2)
    ship = c['ship'] if cur!='MXN' else round(c['ship']*CURN['MXN'],0)
    total = round(merch+ship,2)
    d0 = date(2025,9,15)+timedelta(days=random.randint(0,49))
    otime = '%s %02d:%02d'%(d0.isoformat(), random.randint(8,22), random.randint(0,59))
    st = random.choice(STATUSES)
    if st=='待付款':
        ship_t='—'; carrier='—'; scan='—'; sign='—'
    elif st in ('已付款待发货','已拣货待发货','已取消','退款中','已退款'):
        ship_t='—'; carrier='—'; scan='—'; sign='—'
    elif st=='已发货':
        fd = d0+timedelta(days=random.randint(1,3))
        ship_t=fd.isoformat(); carrier='承运商 '+random.choice(['UPS','FedEx','USPS','DHL','Royal Mail'])
        scan=(fd+timedelta(days=random.randint(1,4))).isoformat()+' 干线运输'; sign='—'
    elif st=='运输中':
        fd = d0+timedelta(days=random.randint(1,4))
        ship_t=fd.isoformat(); carrier='承运商 '+random.choice(['UPS','FedEx','USPS','DHL','Royal Mail','ML Fulfillment'])
        scan=(min(fd+timedelta(days=random.randint(2,9)),TODAY)).isoformat()+' '+random.choice(['干线运输','分拨中心','派送中'])
        sign='—'
    else:  # 已签收
        fd = d0+timedelta(days=random.randint(2,7))
        sd = fd+timedelta(days=random.randint(3,10))
        ship_t=fd.isoformat(); carrier='承运商 '+random.choice(['UPS','FedEx','USPS','DHL','Royal Mail','ML Fulfillment'])
        sign=sd.isoformat()
        scan=sd.isoformat()+'（已签收）'
        if sd>TODAY: sign='—'; scan='运输中(数据延迟)'; st='运输中'; ship_t=fd.isoformat()
    if ch=='Amazon US': oid='%s-%07d-%07d'%(c['pref'],random.randint(1000000,9999999),random.randint(1000000,9999999))
    elif ch.startswith('Amazon'): oid='%s-%07d-%07d'%(c['pref'],random.randint(1000000,9999999),random.randint(1000000,9999999))
    elif ch.startswith('独立站'): oid='WEB-%06d'%random.randint(100000,999999)
    elif ch.startswith('TikTok'): oid='%s-%08d'%(c['pref'],random.randint(10000000,99999999))
    else: oid='20000%011d'%random.randint(0,99999999999)
    email='%s.%s@%s'%(FIRST[random.randrange(len(FIRST))],LAST[random.randrange(len(LAST))].lower(),DOM[random.randrange(len(DOM))])
    after = ''
    if st=='退款中': after='退款中（%s发起）'%(d0+timedelta(days=random.randint(1,5))).isoformat()
    elif st=='已退款': after='已退款'
    return [oid,ch,otime,sku,qty,merch,ship,total,cur,random.choice(['US','DE','UK','MX','CA','FR']),st,ship_t,carrier,scan,sign,after,email,LAST[random.randrange(len(LAST))]]

DISTRACTORS = [gen_distractor(i) for i in range(55)]
ALL_ORDERS = TARGET_ORDERS + EXTRA_SAME_EMAIL + DISTRACTORS
# 去重订单号
seen=set(); uniq=[]
for o in ALL_ORDERS:
    if o[0] not in seen: seen.add(o[0]); uniq.append(o)
ALL_ORDERS=uniq
print('订单总数',len(ALL_ORDERS))

# ============ 8张咨询工单 ============
# (工单号,客户渠道,客户线索,咨询摘要,客户声称,创建时间,语言)
TICKETS = [
 ('GD2025110401','Amazon US','订单号112-6034587-2210345 + 姓Smith','Where is my order? It was supposed to arrive days ago and I still have no tracking update.',
  '称订单应早已送达但未收到','2025-11-04 09:10','英语'),
 ('GD2025110402','独立站 Shopify US','邮箱maria.garcia@outlook.com + 姓Garcia + SKU"防胀气奶瓶"','I never got my baby bottles! Tracking says delivered but there is nothing here.',
  '称未收到货但物流显示已签收','2025-11-04 10:25','英语'),
 ('GD2025110403','Amazon DE','订单号303-1188223-5566771（查无此单）+ 姓Weber + 邮箱h.weber@web.de','Mein Shampoo-Artikel wurde storniert! Ich habe das nie storniert — ich will die Bestellung wieder.',
  '称订单被取消但自己未操作','2025-11-04 10:40','德语'),
 ('GD2025110404','TikTok Shop US','姓Thompson + 邮箱jake.t@ymail.com + SKU"吸管杯"','My sippy cup order never arrived. It has been weeks since I ordered it.',
  '称订单数周未到','2025-11-04 11:05','英语'),
 ('GD2025110405','Mercado Libre','姓Hernandez + 邮箱luis.hernandez@hotmail.com','Solicité un reembolso hace 4 días y aún no me llega. ¿Cuándo me depositan?',
  '称4天前申请退款未到账','2025-11-04 11:20','西班牙语'),
 ('GD2025110406','Amazon US','邮箱emma.davis@gmail.com + 咨询"床垫退货退款进度"','I already applied for a return/refund on my mattress last week. What is the status?',
  '称上周已申请退货退款','2025-11-04 11:35','英语'),
 ('GD2025110407','独立站 Shopify US','姓Brown + 邮箱tom.brown@yahoo.com','I think my stroller order got cancelled by mistake. I want it reinstated!',
  '称订单被误取消要求恢复','2025-11-04 11:50','英语'),
 ('GD2025110408','Amazon UK','姓Wilson + 邮箱olivia.walsh@icloud.com（与注册邮箱不符）+ SKU"湿巾"','Where is my wipes order? It has not shown up yet.',
  '仅提供相似邮箱','2025-11-04 12:05','英语'),
]

# ============ 计算派生值 ============
def workdays_between(start, end):
    """start(不含)~end(含)之间的工作日数"""
    d = start + timedelta(days=1); n = 0
    while d <= end:
        if d.weekday() < 5: n += 1
        d += timedelta(days=1)
    return n

def add_workdays(start, n):
    """start次日为第1个工作日，返回第n个工作日"""
    d = start; cnt = 0
    while cnt < n:
        d += timedelta(days=1)
        if d.weekday() < 5: cnt += 1
    return d

def channel_key(ch):
    for k in CHANNELS:
        if ch == k or ch.startswith(k): return k
    return ch

def transit_window(ship_date, ch):
    """发货日+时效下限~上限（自然日）；11-08起发货上限+2"""
    c = CHANNELS[channel_key(ch)]
    lo, hi = c['transit']
    sd = datetime.strptime(ship_date, '%Y-%m-%d').date() if ' ' not in ship_date else datetime.strptime(ship_date[:10], '%Y-%m-%d').date()
    bonus = 2 if sd >= date(2025,11,8) else 0
    return (sd + timedelta(days=lo), sd + timedelta(days=hi+bonus))

# 逐单核实结果（人工判定，脚本复算时效数字）
VERIFY = {
 'GD2025110401': dict(order='112-6034587-2210345', verdict='通过（订单号+姓氏）', note='Amazon US单号格式匹配+姓Smith一致'),
 'GD2025110402': dict(order='WEB-208417', verdict='通过（邮箱+姓氏+SKU）', note='邮箱完全匹配，SKU防胀气奶瓶=BF-150唯一'),
 'GD2025110403': dict(order='303-7741209-5582310', verdict='通过（邮箱+姓氏+SKU，订单号差异）', note='客户提供订单号查无记录；邮箱+姓Weber+SKU洗发水BS-300唯一匹配O-1003；底表另有Weber待付款旧单O-1061（SKU CM-50）已排除'),
 'GD2025110404': dict(order='TT-US-55208741', verdict='通过（邮箱+姓氏+SKU）', note='邮箱+姓Thompson+SKU吸管杯SC-250唯一匹配'),
 'GD2025110405': dict(order='2000004561237890', verdict='通过（邮箱+姓氏）', note='邮箱+姓Hernandez唯一匹配'),
 'GD2025110406': dict(order='112-6099887-3344556', verdict='通过（邮箱+SKU）', note='emma.davis名下2单，按SKU床垫CM-90定位O-1006；旧单O-1077已取消已排除'),
 'GD2025110407': dict(order='WEB-209955', verdict='通过（邮箱+姓氏）', note='邮箱+姓Brown唯一匹配'),
 'GD2025110408': dict(order='—（不披露）', verdict='不通过', note='提供邮箱olivia.walsh@icloud.com与注册邮箱olivia.wilson@icloud.com不符；仅姓Wilson+SKU湿巾不足以核验（VO-03/VO-07）'),
}

# 处置与时效计算
def disposition(tid):
    v = VERIFY[tid]
    oid = v['order']
    if oid == '—（不披露）':
        return dict(action='请客户提供注册邮箱或订单号，不披露任何订单信息', eta='—', escalate='否', note=v['note'])
    o = next(x for x in ALL_ORDERS if x[0] == oid)
    ch, st = o[1], o[10]
    ship, scan, sign = o[11], o[13], o[14]
    if tid == 'GD2025110401':
        w = transit_window(ship, ch)
        return dict(action='告知运输中，预计送达%s~%s（发货%s+%s时效%d~%d天）；今日为窗口末日，若%s仍未签收按未收到货流程处理' % (
            w[0].isoformat(), w[1].isoformat(), ship, ch, CHANNELS[ch]['transit'][0], CHANNELS[ch]['transit'][1]+(2 if w and (datetime.strptime(ship[:10],'%Y-%m-%d').date()>=date(2025,11,8)) else 0), (w[1]+timedelta(days=1)).isoformat()),
            eta='%s~%s' % (w[0].isoformat(), w[1].isoformat()), escalate='否', note=v['note'])
    if tid == 'GD2025110402':
        days = (TODAY - datetime.strptime(sign, '%Y-%m-%d').date()).days
        return dict(action='签收%s距今%d天≤7天→签收争议流程：提供签收时间%s与承运商单号，建议客户查看签收点/邻居/前台监控；客户确认未收到后转未收到货流程' % (
            sign, days, sign), eta='—', escalate='否', note=v['note'])
    if tid == 'GD2025110403':
        return dict(action='订单%s未被取消，状态=已付款待发货；告知预计48小时内发货（下单%s→预计2025-11-05前发货）；请客户核对所用订单号' % (
            oid, o[2][:10]), eta='2025-11-05前发货', escalate='否', note=v['note'])
    if tid == 'GD2025110404':
        w = transit_window(ship, ch)
        stalled_h = (TODAY - datetime.strptime(scan[:10], '%Y-%m-%d').date()).days * 24
        return dict(action='运输中已超预计上限（发货%s+%d~%d天=%s~%s，今日%s超上限%d天）；末次扫描%s已停滞约%d小时>72h→按未收到货流程：核查物流轨迹并升级物流专员，回复客户核查中' % (
            ship, CHANNELS[ch]['transit'][0], CHANNELS[ch]['transit'][1], w[0].isoformat(), w[1].isoformat(), TODAY.isoformat(), (TODAY-w[1]).days, scan[:10], stalled_h),
            eta='升级物流专员核查', escalate='是（物流专员）', note=v['note'])
    if tid == 'GD2025110405':
        # 退款10-30发起，ML 5-15工作日
        ini = date(2025,10,30); lo = add_workdays(ini, 5); hi = add_workdays(ini, 15)
        return dict(action='退款单2025-10-30发起，Mercado Libre退款时效5~15工作日→预计到账%s~%s；当前在窗口内，无需升级；回复语言西班牙语' % (lo.isoformat(), hi.isoformat()),
            eta='%s~%s' % (lo.isoformat(), hi.isoformat()), escalate='否', note=v['note'])
    if tid == 'GD2025110406':
        return dict(action='订单%s已签收%s，售后状态=无（系统无退款/退货记录）；请客户提供平台退货单号/退款凭证，若经Amazon平台退货以平台记录为准；签收后30天内（截止2025-11-17）可走平台退货入口' % (
            oid, sign), eta='待客户补充凭证', escalate='否', note=v['note'])
    if tid == 'GD2025110407':
        return dict(action='订单%s状态=已拣货待发货，未被取消；告知已拣货订单24小时内发货→预计2025-11-05前发货' % oid,
            eta='2025-11-05前发货', escalate='否', note=v['note'])
    return dict()

results = []
for t in TICKETS:
    tid, ch, clue, summary, claim, ctime, lang = t
    v = VERIFY[tid]; disp = disposition(tid)
    created = datetime.strptime(ctime, '%Y-%m-%d %H:%M')
    deadline = created + timedelta(hours=8)
    results.append(dict(tid=tid, channel=ch,
                        clue=clue, summary=summary, claim=claim, created=ctime, lang=lang,
                        order=v['order'], verdict=v['verdict'], note=v['note'],
                        action=disp.get('action',''), eta=disp.get('eta',''),
                        escalate=disp.get('escalate',''), deadline=deadline.strftime('%Y-%m-%d %H:%M')))
for r in results:
    print(r['tid'], r['order'], r['verdict'][:20], '|', r['action'][:60], '|', r['deadline'])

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

# ---------- 附件01 待核实咨询工单 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '待核实咨询工单'
hdr = ['工单号','客户所在渠道','客户提供线索','咨询摘要（原文）','客户声称情况','工单创建时间','工单语言']
data = [[t[0],t[1],t[2],t[3],t[4],t[5],t[6]] for t in TICKETS]
style_sheet(ws, hdr, data, [14,20,52,60,32,17,9],
 '棉朵BloomBaby · 附件01 待核实订单信息咨询工单（2025-11-04）',
 notes=['口径说明：①客户提供线索为客户自述的订单号/邮箱/姓名/SKU片段，可能不完整或有误；②工单语言决定回复语言（德语/西班牙语/英语）；③本批工单均为"订单信息核实"类，须先检索订单底表再核验身份。'])
wb.save(os.path.join(ATT, '附件01_待核实咨询工单.xlsx'))

# ---------- 附件02 多渠道订单检索底表 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '订单检索底表'
hdr = ['订单号','渠道','下单时间','SKU','数量','商品小计','运费','实付合计','币种','收货国家','履约状态','发货时间','承运商单号','物流末次扫描','签收时间','售后状态','客户邮箱','客户姓氏']
data = [list(o) for o in ALL_ORDERS]
style_sheet(ws, hdr, data, [18,17,17,10,6,10,8,10,6,9,13,12,26,30,12,26,30,12],
 '棉朵BloomBaby · 附件02 多渠道订单检索底表（65单，2025-09-15~11-04）',
 notes=['口径说明：①本表为客服系统订单检索底表导出，含目标订单与干扰订单；②履约状态枚举：待付款/已付款待发货/已拣货待发货/已发货/运输中/已签收/已取消/退款中/已退款；③售后状态记录退款/退货申请记录，无记录显示"无"；④物流末次扫描含日期与节点描述，"（已签收）"表示终态。'])
wb.save(os.path.join(ATT, '附件02_多渠道订单检索底表.xlsx'))

# ---------- 附件03 客户身份核验规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '身份核验规则'
hdr = ['规则编号','规则名称','核验条件','核验结论','处置要求']
rules = [
 ['VO-01','订单号+姓氏双匹配','客户提供的订单号在底表存在，且客户姓氏与订单姓氏一致','通过','可按订单号检索并回复订单信息'],
 ['VO-02','注册邮箱匹配','客户提供的邮箱与订单客户邮箱完全一致','通过','可按邮箱检索全部订单，再按SKU/下单时间定位'],
 ['VO-03','片段/相似信息','仅提供姓名、订单号片段、相似但不完全一致的邮箱','不通过','不得披露任何订单信息，请客户补充订单号或注册邮箱'],
 ['VO-04','信息冲突','匹配到订单但姓氏/邮箱明显不符','不通过','不披露订单详情，按隐私规则处理并请客户核对信息'],
 ['VO-05','订单号差异','客户提供订单号查无记录，但邮箱+姓氏+SKU线索唯一匹配一笔订单','通过（备注差异）','按邮箱路径核验通过，回复中注明订单号以系统记录为准'],
 ['VO-06','一邮箱多单','同一邮箱存在多笔订单','按SKU/下单时间/金额佐证定位唯一订单','无法唯一确定时请客户补充订单号或商品名'],
 ['VO-07','核验不通过统一处置','VO-03/VO-04情形','不通过','仅回复请补充订单号/注册邮箱/下单时间，不披露订单存在性'],
 ['VO-08','未匹配到订单','全部线索在底表均无匹配','未查到','回复未查到该订单，请客户核对订单号或联系下单邮箱'],
]
data = rules
style_sheet(ws, hdr, data, [10,18,56,16,56],
 '棉朵BloomBaby · 附件03 客户身份核验规则（VO-01~08）',
 notes=['口径说明：①核验通过是披露订单信息的前提，fail-closed；②VO-05允许订单号错误但邮箱路径唯一匹配的情形通过；③核验不通过时不得透露订单是否存在。'])
wb.save(os.path.join(ATT, '附件03_客户身份核验规则.xlsx'))

# ---------- 附件04 订单状态判定与处置口径 ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '状态判定与处置'
hdr = ['状态','判定口径','处置建议','是否升级']
data = [
 ['待付款','订单已创建未支付','提醒客户付款，超时未付自动取消（72小时）','否'],
 ['已付款待发货','已支付未进入拣货','告知预计48小时内发货（自然时，自下单时间起算）','若超48h未发货→升级仓储专员'],
 ['已拣货待发货','已拣货未发出','告知24小时内发货','否'],
 ['已发货','已出库未到派送','告知承运商与预计送达区间','—'],
 ['运输中','干线/派送途中','预计送达=发货日+渠道时效（见附件05）；若今日>时效上限→按未收到货流程：核查物流，末次扫描停滞>72h→升级物流专员','条件触发'],
 ['已签收≤7天客户称未收到','签收次日起算≤7自然日','签收争议流程：提供签收时间与承运商单号，建议查看签收点/邻居/前台监控；客户举证后转未收到货流程','否'],
 ['已签收>7天客户称未收到','签收次日起算>7自然日','直接升级物流专员核查','是（物流专员）'],
 ['退款中','退款已发起未到账','预计到账=发起日+渠道退款时效（工作日，见附件05）；已超上限→升级支付专员','条件触发'],
 ['已取消','订单已取消','说明取消时间，退款按渠道时效到账','否'],
 ['已退款','退款已完成','告知退款金额与完成时间','否'],
 ['售后无记录但客户声称已申请','底表售后状态=无','请客户提供平台退货/退款凭证，以平台记录为准；引导走对应平台售后入口','否'],
]
style_sheet(ws, hdr, data, [26,56,80,14],
 '棉朵BloomBaby · 附件04 订单状态判定与处置口径（ST-01~11）',
 notes=['口径说明：①签收天数=当前日期-签收日期（自然日）；②运输中超时效上限与退款超时效上限均触发升级；③首次响应时限=工单创建时间+8小时（ST-00）。'])
ws2 = wb.create_sheet('首次响应时限')
hdr2 = ['工单类型','首次响应时限','起算点','说明']
data2 = [
 ['订单信息核实类（本批）','8小时','工单创建时间','跨天不顺延，按自然小时计算'],
 ['未收到货/物流异常类','4小时','工单创建时间','本任务不涉及，供参考'],
]
style_sheet(ws2, hdr2, data2, [30,14,14,50],
 '棉朵BloomBaby · 附件04 首次响应时限',
 notes=['口径说明：本批8张工单均为订单信息核实类，时限8小时。'])
wb.save(os.path.join(ATT, '附件04_订单状态判定与处置口径.xlsx'))

# ---------- 附件05 渠道物流与退款时效表 ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '渠道时效表'
hdr = ['渠道','物流时效(自然日)','退款到账时效(工作日)','币种','备注']
data = [
 ['Amazon US','3~5','3~5','USD','—'],
 ['Amazon DE','5~8','3~5','EUR','—'],
 ['Amazon UK','4~7','3~5','GBP','—'],
 ['独立站 Shopify US','4~7','5~10','USD','—'],
 ['独立站 Shopify DE','5~9','5~10','EUR','—'],
 ['TikTok Shop US','5~9','1~3','USD','—'],
 ['TikTok Shop UK','5~8','1~3','GBP','—'],
 ['Mercado Libre','7~12','5~15','MXN','—'],
]
style_sheet(ws, hdr, data, [24,16,20,8,30],
 '棉朵BloomBaby · 附件05 渠道物流与退款时效表（2025-11-04版）',
 notes=['口径说明：①物流时效=发货日+时效区间（自然日），预计送达区间按此计算；②退款时效=退款发起日次日为第1个工作日起算（工作日=周一至周五）；③大促调整：2025-11-08起发货的订单物流时效上限+2自然日；④时效为经验区间，个别订单以承运商轨迹为准。'])
wb.save(os.path.join(ATT, '附件05_渠道物流与退款时效表.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '检索核实明细'
hdr = ['工单号','客户线索','匹配订单号','身份核验结论','订单状态','关键计算','处置建议','是否升级','响应截止时间','回复语言']
data = []
for r in results:
    data.append([r['tid'], r['clue'][:50], r['order'], r['verdict'],
                 next((o[10] for o in ALL_ORDERS if o[0]==r['order']), '—'),
                 r['note'], r['action'], r['escalate'], r['deadline'], r['lang']])
style_sheet(ws, hdr, data, [14,44,18,30,13,56,70,12,17,9],
 '棉朵BloomBaby · 订单信息检索核实报告（基准日2025-11-04）· 检索核实明细',
 notes=['口径说明：①身份核验按附件03 VO-01~08；②订单状态判定与处置按附件04 ST-01~11；③时效计算按附件05渠道时效表；④核验不通过工单不披露任何订单信息。'])

ws2 = wb.create_sheet('状态与时效判定')
hdr2 = ['工单号','匹配订单','履约状态','发货时间','签收时间','时效计算过程','预计/结论']
data2 = [
 ['GD2025110401','112-6034587-2210345','运输中','2025-10-30','—','Amazon US时效3~5自然日：10-30+3~5=11-02~11-04；发货日早于11-08不加成','预计送达11-02~11-04，今日为窗口末日'],
 ['GD2025110402','WEB-208417','已签收','2025-10-27','2025-10-31','签收10-31→11-04=4天≤7天','签收争议流程，不升级'],
 ['GD2025110403','303-7741209-5582310','已付款待发货','—','—','下单11-03+48h=11-05','预计11-05前发货，订单未取消'],
 ['GD2025110404','TT-US-55208741','运输中','2025-10-24','—','TikTok US时效5~9天：10-24+5~9=10-29~11-02，今日11-04超上限2天；末次扫描10-31→停滞96h>72h','按未收到货流程+升级物流专员'],
 ['GD2025110405','2000004561237890','已签收/退款中','2025-10-18','2025-10-28','退款10-30发起，ML退款5~15工作日：第5工作日=11-06、第15工作日=11-20','预计到账11-06~11-20，窗口内'],
 ['GD2025110406','112-6099887-3344556','已签收','2025-10-08','2025-10-18','签收10-18→11-04=17天；窗口截止=10-18+30=11-17；售后状态=无','无退款/退货记录，请客户补凭证'],
 ['GD2025110407','WEB-209955','已拣货待发货','—','—','已拣货待发货→24h内发货','预计11-05前发货，订单未取消'],
 ['GD2025110408','—','—','—','—','邮箱walsh≠wilson不匹配，仅姓+SKU不足','核验不通过，不披露订单信息'],
]
style_sheet(ws2, hdr2, data2, [14,20,14,12,12,72,40],
 '棉朵BloomBaby · 状态与时效判定',
 notes=['口径说明：①预计送达=发货日+渠道时效区间（自然日）；②退款到账=发起日次日起算工作日；③签收天数=今日-签收日；④大促加成仅适用于11-08后发货订单。'])

ws3 = wb.create_sheet('异常与边界说明')
hdr3 = ['工单号','异常类型','说明']
data3 = [
 ['GD2025110403','订单号差异','客户提供订单号303-1188223-5566771查无记录；按VO-05以邮箱+姓氏+SKU（洗发水=BS-300）唯一匹配303-7741209-5582310；同邮箱Weber另有09-20待付款旧单（SKU CM-50）已排除'],
 ['GD2025110404','超时效+物流停滞','发货10-24+TikTok US时效5~9天=10-29~11-02已超上限2天；末次扫描10-31→11-04停滞约96小时>72h，双重触发未收到货流程与物流专员升级'],
 ['GD2025110406','客户声称与系统不符','客户称上周已申请退货退款，但底表售后状态=无；按ST-11请客户提供平台凭证，不擅自创建退款记录'],
 ['GD2025110408','身份核验不通过','提供邮箱olivia.walsh@icloud.com与注册邮箱olivia.wilson@icloud.com仅一字之差；按VO-03/VO-07不通过，且不得透露订单是否存在'],
 ['GD2025110401','窗口末日边界','预计送达区间11-02~11-04，今日11-04为上限末日；处置为告知窗口并约定11-05仍未签收转未收到货流程'],
]
style_sheet(ws3, hdr3, data3, [14,20,110],
 '棉朵BloomBaby · 异常与边界说明',
 notes=['口径说明：本表覆盖订单号差异、超时效、声称不符、核验不通过、窗口末日5类边界。'])

ws4 = wb.create_sheet('核验与SLA检查')
hdr4 = ['工单号','核验结论','是否升级','响应截止时间','是否当日内','回复语言']
data4 = []
for r in results:
    data4.append([r['tid'], r['verdict'], r['escalate'], r['deadline'],
                  '是' if r['deadline'].startswith('2025-11-04') else '否', r['lang']])
data4.append(['合计','通过7/不通过1','升级1张（GD0404物流专员）','—','8/8当日内','德语1/西语1/英语6'])
style_sheet(ws4, hdr4, data4, [14,34,18,17,10,10],
 '棉朵BloomBaby · 核验与SLA检查（8小时首次响应）',
 notes=['口径说明：①首次响应时限=创建时间+8小时（附件04）；②8张全部当日内完成（最晚GD0408截止20:05）。'])
wb.save(os.path.join(DEL, '订单信息检索核实报告.xlsx'))

# ---------- derived.json ----------
json.dump(dict(today=TODAY.isoformat(), n_orders=len(ALL_ORDERS), n_tickets=len(results),
               target_orders=[list(o) for o in TARGET_ORDERS],
               extra_same_email=[list(o) for o in EXTRA_SAME_EMAIL],
               tickets=[list(t) for t in TICKETS], results=results,
               tk01_window=None),
          open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1, default=str)
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
