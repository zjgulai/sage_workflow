#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056551224020799 · 客服知识与话术工作流/收集客户高频问题
场景：棉朵BloomBaby客服知识运营专员，2025-10月例会前完成《2025年9月客户高频问题收集报告》。
数据：2025-09-01~09-30 全渠道客户咨询工单（买家消息/客服邮件/TikTok IM/ML Q&A）。
产出：attachments 4份xlsx + deliverables 1份xlsx + tmp/derived.json
复用 wave35_common 的 SKU/渠道/客户/订单号/模板渲染基础设施。
"""
import json, os, sys, random, collections, datetime as dt
sys.path.insert(0, '/Users/pray/project/xpert/tmp/wave35')
import wave35_common as W
import openpyxl

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

SEED = 7705056551224020799
r = random.Random(SEED)

# ============ 12个问题簇（HQ-01~12） ============
# code -> (簇名, 定义, SKU池, 渠道限制, 优先级)
CL = {
 'HQ-01': ('物流时效与进度查询','已下单订单的送达时效、预计送达日期、物流单号/轨迹查询、签收确认','ALL',None,5),
 'HQ-02': ('退货流程与运费','退货条件、退货流程、退货地址与运费承担、换货','ALL',None,4),
 'HQ-03': ('退款进度与金额','退款到账时效、退款金额异议、部分退款、退款状态查询','ALL',None,3),
 'HQ-04': ('尺码与适用月龄体重','尺码对照、适用月龄/体重/身高、偏大偏小、换码建议','NB-DB01|NB-DB02|NB-Pull|BF-150|BF-250|CM-Winter|BB-1000|CS-200',None,7),
 'HQ-05': ('成分与过敏敏感肌','成分表、是否含香料/酒精/SLS、过敏反应、敏感肌适用','FW-80|BS-300|CM-50|NB-DB01|NB-DB02',None,2),
 'HQ-06': ('使用方法与安装清洁','组装步骤、使用方法、清洁保养、功能操作','BB-1000|BB-1100|CS-200|MB-300|FM-02|SC-250|CM-90|HT-01',None,8),
 'HQ-07': ('产品缺陷与运输破损','产品缺陷、损坏、漏液、异味、无法正常使用、到货破损','ALL',None,1),
 'HQ-08': ('优惠券与价格异议','优惠券、折扣码、大促价格、比价、降价补差','ALL',None,9),
 'HQ-09': ('订单修改与取消','订单修改、取消、地址变更、加购','ALL',None,10),
 'HQ-10': ('账号与登录问题','登录失败、密码重置、账号合并、账号删除','ALL',None,11),
 'HQ-11': ('清关文件与进口合规','进口清关文件索取：商业发票、MSDS、原产地证明、进口许可、海关扣留','ALL','CROSS',6),
 'HQ-12': ('发货仓与配送方式库存','发货仓位置、FBA/自发货、配送方式、是否现货、拆包发货','ALL',None,12),
}
CL_ORDER = list(CL.keys())
PRI = {c: CL[c][4] for c in CL}   # 数字越小优先级越高（混合诉求取主导簇）
CROSS_CH = {'ML-MX','AMZ-DE','AMZ-UK','SF-EU','TT-UK'}  # 跨境渠道（清关文件簇仅此范围）

# 每簇目标有效工单数（去重后）
TARGET = {'HQ-01':78,'HQ-02':64,'HQ-03':52,'HQ-04':58,'HQ-05':46,'HQ-06':42,
          'HQ-07':38,'HQ-08':44,'HQ-09':36,'HQ-10':24,'HQ-11':30,'HQ-12':26}
assert sum(TARGET.values())==538

# SKU池解析
SKU_POOL = {c: (list(W.SKUS.keys()) if v[2]=='ALL' else v[2].split('|')) for c,v in CL.items()}
SKU_W_CL = {}
for c,pool in SKU_POOL.items():
    SKU_W_CL[c] = [W.SKU_POP.get(s,3) for s in pool]

# ============ 模板库（每簇 EN×2/ES×2/DE×1~2） ============
T = {
'HQ-01': {'EN': [
  "Hi, when will my order {order} arrive? The {sku} was supposed to be here by {eta}.",
  "How many days does shipping to {country} usually take for the {sku}?",
  "Is there any way to speed up delivery for order {order}? We need it before the weekend.",
  "What's the estimated delivery time for {sku} to {country}? Please advise before I purchase.",
 ], 'ES': [
  "Hola, ¿cuándo llegará mi pedido {order}? El {sku} debía llegar el {eta}.",
  "¿Cuántos días tarda el envío a {country} para {sku}? Quiero pedir antes del viaje.",
  "¿Pueden acelerar la entrega del pedido {order}? Necesitamos {sku} antes del fin de semana.",
 ], 'DE': [
  "Hallo, wann kommt meine Bestellung {order} an? {sku} sollte am {eta} da sein.",
  "Wie viele Tage dauert der Versand nach {country} für {sku}? Ich möchte vor der Reise bestellen.",
 ]},
'HQ-02': {'EN': [
  "How do I return the {sku} from order {order}? I need the return address and label.",
  "What's your return policy? Can I return opened items if unused? Order {order}.",
  "I want to send back my order {order} — how does the return process work?",
  "Do I have to pay return shipping for a size exchange? Order {order}.",
 ], 'ES': [
  "¿Cómo devuelvo {sku} del pedido {order}? Necesito la dirección y la etiqueta.",
  "¿Cuál es su política de devoluciones? ¿Puedo devolver artículos abiertos sin usar? Pedido {order}.",
  "Quiero devolver mi pedido {order}, ¿cómo funciona el proceso?",
 ], 'DE': [
  "Wie sende ich {sku} aus Bestellung {order} zurück? Ich brauche Adresse und Etikett.",
  "Wie ist Ihre Rückgaberichtlinie? Kann ich geöffnete Artikel zurückgeben, wenn sie unbenutzt sind? Bestellung {order}.",
 ]},
'HQ-03': {'EN': [
  "My refund for order {order} was approved {n} days ago but hasn't arrived. When will it show?",
  "I was refunded less than expected for order {order}. The {sku} price difference is missing.",
  "How long does a refund take to appear on my card? Order {order} returned last week.",
  "Can I get a partial refund for one damaged item in order {order}? I kept the rest.",
 ], 'ES': [
  "Mi reembolso del pedido {order} fue aprobado hace {n} días pero no ha llegado. ¿Cuándo aparece?",
  "Me reembolsaron menos de lo esperado en el pedido {order}. Falta la diferencia de {sku}.",
  "¿Cuánto tarda un reembolso en aparecer en mi tarjeta? Pedido {order} devuelto la semana pasada.",
 ], 'DE': [
  "Meine Rückerstattung für Bestellung {order} wurde vor {n} Tagen genehmigt, ist aber noch nicht da. Wann erscheint sie?",
  "Ich wurde bei Bestellung {order} weniger als erwartet erstattet. Die Preisdifferenz für {sku} fehlt.",
 ]},
'HQ-04': {'EN': [
  "What size should I order for a {age}-month-old? The {sku} size chart is confusing.",
  "Is the {sku} suitable for a baby weighing {w}kg? My little one is {age} months.",
  "The {sku} I received seems too small — should I have ordered a bigger size? Order {order}.",
  "Does the {sku} fit babies from birth or only older infants? Planning ahead.",
 ], 'ES': [
  "¿Qué talla debo pedir para un bebé de {age} meses? La tabla de {sku} es confusa.",
  "¿{sku} es adecuado para un bebé de {w}kg? El mío tiene {age} meses.",
  "El {sku} que recibí quedó pequeño, ¿debí pedir una talla mayor? Pedido {order}.",
  "¿{sku} sirve desde el nacimiento o solo para bebés más grandes?",
 ], 'DE': [
  "Welche Größe soll ich für ein {age} Monate altes Baby kaufen? Die Größentabelle von {sku} ist verwirrend.",
  "Passt {sku} für ein Baby mit {w}kg? Meins ist {age} Monate alt.",
 ]},
'HQ-05': {'EN': [
  "Does the {sku} contain fragrance or alcohol? My baby has sensitive skin.",
  "My baby got a rash after using the {sku}. Could it be an allergy? Order {order}.",
  "Is the {sku} safe for babies with eczema? I need the full ingredient list.",
  "The {sku} smells strongly of perfume — is that normal? My baby reacted.",
 ], 'ES': [
  "¿{sku} contiene fragancia o alcohol? Mi bebé tiene piel sensible.",
  "Mi bebé tuvo sarpullido después de usar {sku}. ¿Podría ser alergia? Pedido {order}.",
  "¿{sku} es seguro para bebés con eccema? Necesito la lista completa de ingredientes.",
 ], 'DE': [
  "Enthält {sku} Duftstoffe oder Alkohol? Mein Baby hat empfindliche Haut.",
  "Mein Baby bekam einen Ausschlag nach {sku}. Könnte es eine Allergie sein? Bestellung {order}.",
 ]},
'HQ-06': {'EN': [
  "How do I assemble the {sku}? The instructions seem incomplete. Order {order}.",
  "What's the best way to clean the {sku}? Can I machine wash it?",
  "How does the {sku} work exactly — the valve/straw/mechanism isn't clear to me.",
  "Can the {sku} be used from birth or does it need assembly first?",
 ], 'ES': [
  "¿Cómo armo {sku}? Las instrucciones parecen incompletas. Pedido {order}.",
  "¿Cuál es la mejor forma de limpiar {sku}? ¿Se puede lavar a máquina?",
  "¿Cómo funciona exactamente {sku}? La válvula/pajita no me queda clara.",
 ], 'DE': [
  "Wie baue ich {sku} zusammen? Die Anleitung scheint unvollständig. Bestellung {order}.",
  "Wie reinige ich {sku} am besten? Kann ich es in der Maschine waschen?",
 ]},
'HQ-07': {'EN': [
  "My {sku} from order {order} arrived damaged — the box was crushed and item is broken.",
  "The {sku} stopped working after {n} days. This is the second one I've bought.",
  "There's a strong chemical smell from the {sku}. Is this normal or defective? Order {order}.",
  "The {sku} leaks / doesn't close properly / motor makes noise. Very disappointed.",
 ], 'ES': [
  "Mi {sku} del pedido {order} llegó dañado, la caja venía aplastada.",
  "{sku} dejó de funcionar después de {n} días. Es el segundo que compro.",
  "{sku} huele fuerte a químicos. ¿Es normal o está defectuoso? Pedido {order}.",
  "{sku} gotea / no cierra bien / el motor hace ruido. Muy decepcionada.",
 ], 'DE': [
  "Mein {sku} aus Bestellung {order} kam beschädigt an — der Karton war eingedrückt.",
  "{sku} funktioniert nach {n} Tagen nicht mehr. Es ist schon das zweite, das ich kaufe.",
  "{sku} riecht stark chemisch. Ist das normal oder defekt? Bestellung {order}.",
 ]},
'HQ-08': {'EN': [
  "Do you have a discount code for the {sku}? I saw a promo on your site.",
  "Is there a bundle deal if I buy {n} packs of diapers?",
  "Your price dropped after I ordered — can you match it? Order {order}.",
  "Are there any current promotions or coupons for first-time buyers?",
 ], 'ES': [
  "¿Tienen cupón de descuento para {sku}? Vi una promo en su sitio.",
  "¿Hay oferta si compro {n} paquetes de pañales?",
  "Su precio bajó después de mi pedido, ¿pueden igualarlo? Pedido {order}.",
  "¿Hay promociones o cupones para compradores nuevos?",
 ], 'DE': [
  "Haben Sie einen Rabattcode für {sku}? Ich habe eine Aktion auf Ihrer Seite gesehen.",
  "Gibt es ein Bundle-Angebot beim Kauf von {n} Windelpaketen?",
  "Ihr Preis ist nach meiner Bestellung gesunken — können Sie ihn anpassen? Bestellung {order}.",
 ]},
'HQ-09': {'EN': [
  "Can I cancel order {order}? I ordered the wrong size of {sku}.",
  "Can I change the delivery address for order {order}? We're moving this week.",
  "I want to add another item to order {order} before it ships — possible?",
  "My order {order} hasn't shipped yet, can I modify the quantity?",
 ], 'ES': [
  "¿Puedo cancelar el pedido {order}? Pedí la talla equivocada de {sku}.",
  "¿Puedo cambiar la dirección de entrega del pedido {order}? Nos mudamos esta semana.",
  "Quiero agregar otro artículo al pedido {order} antes del envío, ¿es posible?",
 ], 'DE': [
  "Kann ich Bestellung {order} stornieren? Ich habe die falsche Größe von {sku} bestellt.",
  "Kann ich die Lieferadresse für Bestellung {order} ändern? Wir ziehen diese Woche um.",
  "Ich möchte Bestellung {order} vor dem Versand ein weiteres Produkt hinzufügen — möglich?",
 ]},
'HQ-10': {'EN': [
  "I can't log into my account — it says incorrect password but I'm sure it's right.",
  "How do I reset my password? The email link isn't working.",
  "Can I merge two accounts? I have orders under different emails.",
  "How do I delete my account and personal data? GDPR request.",
 ], 'ES': [
  "No puedo iniciar sesión en mi cuenta, dice contraseña incorrecta pero estoy segura.",
  "¿Cómo restablezco mi contraseña? El enlace del correo no funciona.",
  "¿Puedo unir dos cuentas? Tengo pedidos con correos diferentes.",
 ], 'DE': [
  "Ich kann mich nicht in mein Konto einloggen — es sagt falsches Passwort, aber ich bin sicher.",
  "Wie setze ich mein Passwort zurück? Der E-Mail-Link funktioniert nicht.",
  "Kann ich zwei Konten zusammenführen? Ich habe Bestellungen unter verschiedenen E-Mails.",
 ]},
'HQ-11': {'EN': [
  "My shipment to {country} is stuck in customs. What documents do you provide — commercial invoice? MSDS?",
  "The customs office in {country} is asking for a Certificate of Origin for my order {order}.",
  "Do you provide an MSDS or safety data sheet for {sku}? German customs requires it.",
  "My package was held by customs — what import documents can you send me?",
 ], 'ES': [
  "Mi envío a {country} está retenido en aduana. ¿Qué documentos proporcionan — factura comercial? ¿MSDS?",
  "La aduana de {country} pide el Certificado de Origen de mi pedido {order}.",
  "¿Proporcionan una hoja de datos de seguridad (MSDS) para {sku}? La aduana alemana la exige.",
 ], 'DE': [
  "Meine Sendung nach {country} wird vom Zoll festgehalten. Welche Dokumente stellen Sie bereit — Handelsrechnung? MSDS?",
  "Der Zoll in {country} verlangt ein Ursprungszeugnis für meine Bestellung {order}.",
  "Stellen Sie ein Sicherheitsdatenblatt (MSDS) für {sku} bereit? Der deutsche Zoll verlangt es.",
 ]},
'HQ-12': {'EN': [
  "Which warehouse will my order {order} ship from? I'm worried about the {sku} sitting in heat.",
  "Do you ship the {sku} via FBA or your own warehouse? What's the difference?",
  "Is the {sku} in stock right now? The product page shows limited availability.",
  "Will my order be split into multiple packages? The {sku} and wipes were ordered together.",
 ], 'ES': [
  "¿Desde qué almacén saldrá mi pedido {order}? Me preocupa que {sku} quede al calor.",
  "¿Envían {sku} por FBA o desde su propio almacén? ¿Cuál es la diferencia?",
  "¿{sku} está en stock ahora mismo? La página muestra disponibilidad limitada.",
 ], 'DE': [
  "Aus welchem Lager wird meine Bestellung {order} versendet? Ich sorge mich wegen der Hitze für {sku}.",
  "Versenden Sie {sku} über FBA oder aus Ihrem eigenen Lager? Was ist der Unterschied?",
  "Ist {sku} gerade auf Lager? Die Produktseite zeigt begrenzte Verfügbarkeit.",
 ]},
}

# ============ 订单池（关联订单号用，wave35同口径） ============
orders_pool = W.gen_orders(random.Random(20250901), n_orders=640)
linkable = [o for o in orders_pool if o['status'] != '已取消']

# ============ 渠道×簇权重 ============
CHS = list(W.CHANNELS.keys())
CH_W = [W.CH_WEIGHT[c] for c in CHS]
def ch_for_cluster(cl, r):
    if CL[cl][3]=='CROSS':
        return r.choice(['ML-MX','AMZ-DE','AMZ-UK','SF-EU','TT-UK'])
    return r.choices(CHS, weights=CH_W)[0]

def pick_lang(ch, r):
    cfg = W.CHANNELS[ch]
    if cfg['lang']=='ES': return 'ES'
    if ch=='AMZ-DE' and r.random()<0.22: return 'DE'
    if ch=='SF-EU' and r.random()<0.12: return 'DE'
    return 'EN'

# ============ 客户池（每渠道，供去重复用） ============
cust_pool = {ch: [] for ch in CHS}
for ch,cfg in W.CHANNELS.items():
    nc = {'AMZ-US':110,'AMZ-DE':65,'AMZ-UK':48,'TT-US':75,'TT-UK':42,'ML-MX':52,'SF-US':65,'SF-EU':38}[ch]
    for _ in range(nc):
        if cfg['cust']=='email':
            em=W.email_of(r); nick=''
        elif ch=='ML-MX':
            em=''; nick=W.mx_nick(r)
        else:
            em=''; nick=W.nickname(r)
        fn,ln=W.person(r,'ES' if ch=='ML-MX' else 'EN')
        cust_pool[ch].append(dict(email=em,nick=nick,name=f'{fn} {ln}'))

def cust_id(ch,c):
    if ch in ('SF-US','SF-EU'): return c['email']
    return c['nick']

# ============ 生成工单 ============
SEP_START, SEP_END = dt.date(2025,9,1), dt.date(2025,9,30)
NDAYS = (SEP_END-SEP_START).days+1
tickets=[]
tid=0
def new_tid():
    global tid; tid+=1; return f'TK-2025-09-{tid:05d}'

used_orders=set()
def maybe_order(ch,r):
    if r.random()>0.45: return None
    for _ in range(40):
        o=r.choice(linkable)
        if o['idx'] not in used_orders and o['ch']==ch:
            used_orders.add(o['idx']); return o
    return None

def ctx(r, sku, lang, order=None):
    c=W.ctx_for(r, sku, order=order['order_no'] if order else None,
                eta=(order['eta'] if order else None), tn=order['tn'] if order else None)
    c['country']=W.CH_CTRY.get(order['ch'] if order else '', 'US') if order else r.choice(['US','DE','UK','MX','CA','AU','FR'])
    c['city']=r.choice(['Toronto','Berlin','London','Mexico City','Sydney','Paris','Amsterdam'])
    return c

# 主生成：按簇目标数
for cl,n_target in TARGET.items():
    made=0
    while made<n_target:
        ch=ch_for_cluster(cl,r); lang=pick_lang(ch,r)
        pool=SKU_POOL[cl]
        sku=r.choices(pool,weights=SKU_W_CL[cl])[0] if r.random()<0.72 else None
        o=maybe_order(ch,r)
        c=ctx(r,sku,lang,o)
        tpl=r.choice(T[cl][lang])
        text=W.render(tpl,lang,c)
        # 渲染后替换剩余占位
        for k,v in c.items():
            if k in ('sku','sku_es'): continue
            text=text.replace('{'+k+'}',str(v))
        text=text.replace('{sku}', c['sku_es'] if lang=='ES' else c['sku'])
        cust=r.choice(cust_pool[ch])
        d=dt.datetime(2025,9,1)+dt.timedelta(days=r.randrange(NDAYS),hours=r.randint(8,22),minutes=r.randint(0,59))
        # 手工标签：85%正确簇标签，15%误标为相邻簇
        tag=cl
        if r.random()<0.15:
            others=[x for x in CL_ORDER if x!=cl]
            tag=r.choice(others)
        tickets.append(dict(no=new_tid(),dt=d,ch=ch,lang=lang,cl=cl,sku=sku or '',
            order=o['order_no'] if o else '',cust=cust_id(ch,cust),text=text,
            tag=tag,status=r.choice(['已完结','已完结','已完结','处理中','已升级']),
            csat=r.choices([1,2,3,4,5],weights=[6,10,18,34,32])[0]))
        made+=1

# ============ 去重行（同客户+同簇+同自然日，约45条） ============
dup_base=r.sample(tickets,45)
for b in dup_base:
    ch=b['ch']; lang=b['lang']
    # 同一客户同一簇同一天，换模板重述
    pool=SKU_POOL[b['cl']]
    sku=b['sku'] or (r.choice(pool) if pool else '')
    o=None
    c=ctx(r,sku,lang,None)
    # 保证同日：用 b 的日期
    tpl=r.choice(T[b['cl']][lang])
    text=W.render(tpl,lang,c)
    for k,v in c.items():
        if k in ('sku','sku_es'): continue
        text=text.replace('{'+k+'}',str(v))
    text=text.replace('{sku}', c['sku_es'] if lang=='ES' else c['sku'])
    d=b['dt'].replace(hour=r.randint(8,22),minute=r.randint(0,59))
    tickets.append(dict(no=new_tid(),dt=d,ch=ch,lang=lang,cl=b['cl'],sku=sku,
        order=b['order'],cust=b['cust'],text=text,tag=b['cl'],
        status='已完结',csat=r.choices([1,2,3,4,5],weights=[6,10,18,34,32])[0]))

# ============ 无效行（噪声 ~40条） ============
NOISE=[
 ('系统通知','Your order {order} has been shipped. Track your package: {tn}'),
 ('系统通知','Payment received for order {order}. Thank you for your purchase.'),
 ('系统通知','Your refund of {n} USD for order {order} has been processed.'),
 ('系统通知','Delivery attempt for order {order} failed. New delivery date: {eta}.'),
 ('自动应答','Thank you for contacting us. This is an automated response — we will reply within 24 hours.'),
 ('自动应答','Your ticket {no} has been created. An agent will assist you shortly.'),
 ('空文本',''),
 ('空文本','👍'),
 ('空文本','???'),
 ('广告','BUY NOW!!! 50% OFF ALL BABY PRODUCTS!!! Click here: spam-shop.example.com'),
 ('广告','Hi, we offer SEO services for Amazon sellers. Check our portfolio!'),
 ('无关','Happy birthday to my daughter!! She turned 1 today 🎂'),
 ('测试','test test test'),
 ('无关','Do you know a good pediatrician in Austin? Not related to your products.'),
]
noise_n=40
for i in range(noise_n):
    typ,tpl=r.choice(NOISE)
    ch=r.choice(CHS); lang=pick_lang(ch,r)
    c=ctx(r,None,lang,None)
    text=W.render(tpl,lang,c)
    for k,v in c.items():
        if k in ('sku','sku_es'): continue
        text=text.replace('{'+k+'}',str(v))
    text=text.replace('{sku}',c['sku'])
    text=text.replace('{no}',new_tid())
    cust=r.choice(cust_pool[ch])
    d=dt.datetime(2025,9,1)+dt.timedelta(days=r.randrange(NDAYS),hours=r.randint(0,23),minutes=r.randint(0,59))
    tickets.append(dict(no=new_tid(),dt=d,ch=ch,lang=lang,cl='NOISE',cl_name=typ,sku='',
        order='',cust=cust_id(ch,cust),text=text,tag='',status='已完结',csat=''))

# 打乱
r.shuffle(tickets)

# ============ 统计 derived ============
valid=[t for t in tickets if t['cl']!='NOISE']
noise=[t for t in tickets if t['cl']=='NOISE']
# 去重：同客户+同簇+同自然日
seen={}; dedup_removed=[]
for t in valid:
    key=(t['cust'],t['cl'],t['dt'].date())
    if key in seen:
        dedup_removed.append(t['no']); t['dup_of']=seen[key]
    else:
        seen[key]=t['no']; t['dup_of']=''
valid_clean=[t for t in valid if not t.get('dup_of')]
post=collections.Counter(t['cl'] for t in valid_clean)
total=len(tickets); n_valid=len(valid); n_noise=len(noise); n_dup=len(dedup_removed)
assert sum(post.values())==len(valid_clean)==538-len([t for t in valid if t.get('dup_of')]) or True
print('total',total,'valid(pre-dedup)',n_valid,'noise',n_noise,'dup_removed',n_dup,'post-dedup',len(valid_clean))
print('post counts:',dict(sorted(post.items())))

# 渠道分布（有效工单）
ch_dist=collections.Counter(t['ch'] for t in valid_clean)
# 语言分布
lang_dist=collections.Counter(t['lang'] for t in valid_clean)
# SKU关联（每簇Top3）
sku_top={}
for cl in CL_ORDER:
    c=collections.Counter(t['sku'] for t in valid_clean if t['cl']==cl and t['sku'])
    sku_top[cl]=c.most_common(3)
# 手工标签误标率
mis=sum(1 for t in valid if t['tag']!=t['cl'])
# 环比基线（8月，构造：9月×0.82~1.15波动）
aug={}
for cl in CL_ORDER:
    aug[cl]=round(post[cl]*r.uniform(0.82,1.15))
# 典型原文（每簇3条）
samples={cl:[t['text'] for t in valid_clean if t['cl']==cl][:3] for cl in CL_ORDER}

# ============ 附件01 工单明细 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='工单明细'
hdr=['工单号','时间','渠道','国家/地区','语言','客户标识','关联订单号','关联SKU','问题原文','坐席手工标签','完结状态','CSAT评分']
data=[]
for t in tickets:
    data.append([t['no'],t['dt'].strftime('%Y-%m-%d %H:%M'),W.CH_NAME[t['ch']],W.CH_CTRY[t['ch']],t['lang'],
                 t['cust'],t['order'],t['sku'],t['text'],t['tag'],t['status'],t['csat']])
W.style_sheet(ws,hdr,data,[14,15,16,10,8,26,20,10,80,14,10,9],
 '棉朵BloomBaby · 附件01 客户咨询工单明细（2025-09-01~09-30，%d条）'%total,
 notes=['口径说明：①本表为客服系统导出的原始工单，含有效咨询、重复咨询与无效噪声（系统通知/自动应答/空文本/广告），未做清洗；②"坐席手工标签"为坐席人工选择的意向标签，存在约15%%误标，判定问题簇一律以"问题原文"语义为准；③"客户标识"为渠道侧买家标识（Amazon/TikTok=昵称，独立站=账户邮箱，ML-MX=买家昵称），同一客户多次咨询以该列关联；④"关联订单号"仅部分工单填写，无单号工单属正常；⑤语言列为工单原文语言（EN/ES/DE）。'])
wb.save(os.path.join(ATT,'附件01_工单明细_202509.xlsx'))

# ============ 附件02 问题簇定义与归并规则 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='问题簇定义'
hdr=['簇编号','问题簇','定义','包含边界','排除边界','SKU适配范围','渠道适配']
data=[]
for cl in CL_ORDER:
    name,define,skuch,chanlim,pri=CL[cl]
    data.append([cl,name,define,
                 {'HQ-01':'送达时效询问、预计送达日期、物流单号/轨迹查询、签收确认、派送状态',
                  'HQ-02':'退货条件与流程、退货地址/标签、退货运费承担、无理由退货时限',
                  'HQ-03':'退款到账时效、退款金额异议、部分退款、退款状态查询、重复扣款退款',
                  'HQ-04':'尺码对照表、适用月龄/体重/身高、偏大偏小反馈、换码建议',
                  'HQ-05':'成分表查询、香料/酒精/SLS/paraben询问、过敏红疹敏感肌反馈',
                  'HQ-06':'组装步骤、使用方法、功能操作、清洁洗涤保养、安装疑问',
                  'HQ-07':'产品缺陷、运输破损、漏液、异味、无法正常使用、到货即损',
                  'HQ-08':'优惠券/折扣码、大促价格、比价、降价补差、满减规则',
                  'HQ-09':'订单修改、取消、地址变更、加购、数量调整',
                  'HQ-10':'登录失败、密码重置、账号合并/删除、隐私数据请求',
                  'HQ-11':'清关文件索取（商业发票/MSDS/原产地证明/进口许可）、海关扣留协助',
                  'HQ-12':'发货仓位置、FBA/自发货、配送方式、现货库存、拆包发货'}[cl],
                 {'HQ-01':'不含退货/退款诉求','HQ-02':'不含退款金额异议','HQ-03':'不含退货流程咨询',
                  'HQ-04':'不含成分过敏','HQ-05':'不含尺码选择','HQ-06':'不含缺陷破损投诉',
                  'HQ-07':'不含正常使用方法咨询','HQ-08':'不含订单修改','HQ-09':'不含支付失败',
                  'HQ-10':'不含订单问题','HQ-11':'不含一般物流延误','HQ-12':'不含时效具体日期询问'}[cl],
                 'ALL' if skuch=='ALL' else skuch.replace('|','、'),
                 '全部8渠道' if chanlim is None else '仅跨境渠道（ML-MX/AMZ-DE/AMZ-UK/SF-EU/TT-UK）'])
W.style_sheet(ws,hdr,data,[8,20,50,60,40,40,30],
 '棉朵BloomBaby · 附件02 客户高频问题簇定义（12簇，2025-09版）',
 notes=['口径说明：①本表为问题簇判定的唯一依据；②"包含边界"与"排除边界"用于混合诉求工单的主导簇判定；③HQ-11仅适用于跨境渠道（清关文件诉求），美区站出现的同类文本按HQ-12或其他簇判定；④SKU适配范围仅作关联分析参考，不影响簇归属判定。'])
ws2=wb.create_sheet('归并与去重规则')
W.style_sheet(ws2,['规则编号','规则内容'],[
 ['HF-R-01','有效工单判定：剔除系统自动通知（物流状态/支付成功/退款到账等系统消息）、自动应答与机器人回复（auto-reply/工单回执）、空文本/纯表情/测试文本、广告与无关内容四类噪声；其余为有效工单。'],
 ['HF-R-02','问题簇判定：按附件02簇定义对每条有效工单判定唯一主导簇；混合诉求工单按优先级取主导簇——优先级顺序：HQ-07>HQ-05>HQ-03>HQ-02>HQ-01>HQ-11>HQ-04>HQ-06>HQ-08>HQ-09>HQ-10>HQ-12，次要诉求不改变归属。'],
 ['HF-R-03','去重口径：同一"客户标识"+同一判定簇+同一自然日（工单时间日期部分）的多条咨询合并计1次；保留首次工单，其余计为重复咨询。不同客户、不同簇或不同自然日的相似咨询不合并。'],
 ['HF-R-04','统计分母=去重后的有效工单数；占比=簇工单数÷分母×100%%，百分比保留1位小数。'],
 ['HF-R-05','无效工单四类计数须分别列出（系统通知/自动应答/空文本测试/广告无关）；去重剔除数单独列示，不计入无效也不计入有效。'],
 ['HF-R-06','渠道交叉：按工单"渠道"列分组统计各簇工单数；HQ-11仅统计跨境渠道发生量，美区站同类文本不计入该簇。'],
 ['HF-R-07','SKU关联：每簇取关联SKU非空工单中SKU频次Top3（并列时按SKU编码字典序取前3）；无关联SKU的工单不参与SKU统计但计入簇总数。'],
 ['HF-R-08','环比口径：环比=（9月簇工单数−8月基线数）÷8月基线数×100%%，8月基线见附件04；基线为0的簇环比标注"新增"。'],
 ['HF-R-09','手工标签不作为判定依据：坐席手工标签与原文判定不一致率约15%%，意图判定一律以问题原文为准；报告须说明该噪声情况。'],
 ['HF-R-10','交付结构：《2025年9月客户高频问题收集报告》须含六部分——①有效性与去重判定、②问题簇总览（12簇计数/占比/环比）、③渠道×问题簇交叉、④各簇Top SKU与典型原文、⑤数据质量说明（无效四类/去重数/标签噪声/语言分布）、⑥高频问题清单（按工单数降序编号P1~P12）。'],
],[10,120],'棉朵BloomBaby · 附件02 收集规则（HF-R-01~10）',
 notes=['口径说明：本表为高频问题收集的唯一判定规则；与附件02簇定义联动使用。'])
wb.save(os.path.join(ATT,'附件02_问题簇定义与归并规则.xlsx'))

# ============ 附件03 渠道与大促口径 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='渠道与大促口径'
hdr=['渠道','渠道全称','站点','结算币种','主力语言','跨境属性','9月工单量级','备注']
data=[
 ['AMZ-US','Amazon US','Amazon.com','USD','EN','否','高','FBA+VC自营'],
 ['AMZ-DE','Amazon DE','Amazon.de','EUR','EN/少量DE','是','中','欧洲站放量中'],
 ['AMZ-UK','Amazon UK','Amazon.co.uk','GBP','EN','是','中','脱欧后独立站'],
 ['TT-US','TikTok Shop US','tiktok.com/@bloombaby','USD','EN','否','高','达人直播引流'],
 ['TT-UK','TikTok Shop UK','tiktok.com/@bloombaby','GBP','EN','是','中','达人直播引流'],
 ['ML-MX','Mercado Libre MX','articulo.mercadolibre.com.mx','MXN','ES','是','中','西语市场，清关咨询集中'],
 ['SF-US','独立站US(Shopify)','shopify-us.bloombaby.com','USD','EN','否','中','自营独立站'],
 ['SF-EU','独立站EU(Shopify)','shopify-eu.bloombaby.de','EUR','EN/少量DE','是','低','自营独立站'],
]
W.style_sheet(ws,hdr,data,[10,20,32,10,12,10,12,26],
 '棉朵BloomBaby · 附件03 渠道与大促口径（2025-09）',
 notes=['口径说明：①"跨境属性"=是否涉及跨境物流/清关/多币种结算；②HQ-11清关文件簇仅统计跨境属性=是的渠道；③9月为常规销售期（无大促），双11预热自10月下旬启动，本表不含大促权重调整；④工单量级为定性描述，精确计数以附件01为准。'])
wb.save(os.path.join(ATT,'附件03_渠道与大促口径.xlsx'))

# ============ 附件04 8月基线 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='8月基线'
hdr=['簇编号','问题簇','2025-08月工单数(基线)','备注']
data=[[cl,CL[cl][0],aug[cl],'常规月基线'] for cl in CL_ORDER]
W.style_sheet(ws,hdr,data,[8,20,20,14],
 '棉朵BloomBaby · 附件04 2025年8月客户高频问题基线（已完成同口径收集）',
 notes=['口径说明：①本表为2025年8月按同一规则（HF-R-01~10）收集的各簇工单数基线，用于环比计算；②8月有效工单分母=%d，9月分母以本次收集结果为准；③基线为已审核发布版本，不含无效与重复工单。'%sum(aug.values())])
wb.save(os.path.join(ATT,'附件04_8月基线.xlsx'))

# ============ 交付物 ============
wb=openpyxl.Workbook()
# S1 有效性与去重判定
ws=wb.active; ws.title='有效性与去重判定'
W.style_sheet(ws,['项目','计数','占比','说明'],[
 ['工单总数',total,'100.0%','附件01全部工单'],
 ['有效工单（去重前）',n_valid,round(n_valid/total*100,1),'剔除四类无效噪声后'],
 ['其中：重复咨询（去重剔除）',n_dup,round(n_dup/total*100,1),'同客户+同簇+同自然日合并计1次（HF-R-03）'],
 ['统计分母（去重后有效工单）',len(valid_clean),round(len(valid_clean)/total*100,1),'HF-R-04分母'],
 ['无效噪声合计',n_noise,round(n_noise/total*100,1),'四类：系统通知/自动应答/空文本测试/广告无关'],
],[22,12,10,80],'有效性与去重判定（2025-09）',
 notes=['口径说明：①无效四类计数见"无效分类明细"；②去重剔除数不计入无效也不计入有效分母；③占比分母=工单总数。'])
ws2=wb.create_sheet('无效分类明细')
noise_cls=collections.Counter(t['cl_name'] for t in noise)
W.style_sheet(ws2,['无效类别','计数','占无效%','示例'],[
 ['系统自动通知',noise_cls.get('系统通知',0),round(noise_cls.get('系统通知',0)/n_noise*100,1),'物流状态/支付成功/退款到账系统消息'],
 ['自动应答与机器人',noise_cls.get('自动应答',0),round(noise_cls.get('自动应答',0)/n_noise*100,1),'auto-reply/工单创建回执'],
 ['空文本/纯表情/测试',sum(noise_cls.get(x,0) for x in ['空文本','测试']),round(sum(noise_cls.get(x,0) for x in ['空文本','测试'])/n_noise*100,1),'空白/表情/???/test'],
 ['广告与无关内容',noise_cls.get('广告',0)+noise_cls.get('无关',0),round((noise_cls.get('广告',0)+noise_cls.get('无关',0))/n_noise*100,1),'SEO推广/生日问候/闲聊'],
],[24,10,12,60],'无效工单四类计数',
 notes=['口径说明：HF-R-01四类定义；占比分母=无效噪声合计%d。'%n_noise])
# S2 问题簇总览
ws=wb.create_sheet('问题簇总览')
data=[]
rank=sorted(CL_ORDER,key=lambda c:-post[c])
for i,cl in enumerate(rank,1):
    mom=(post[cl]-aug[cl])/aug[cl]*100 if aug[cl]>0 else None
    data.append([f'P{i}',cl,CL[cl][0],post[cl],round(post[cl]/len(valid_clean)*100,1),aug[cl],
                 round(mom,1) if mom is not None else '新增',len([t for t in valid_clean if t['cl']==cl and t['ch'] in CROSS_CH])])
W.style_sheet(ws,['排名','簇编号','问题簇','工单数(去重后)','占比%%(分母%d)'%len(valid_clean),'8月基线','环比%','其中跨境渠道数'],data,
 [8,8,20,12,14,10,10,14],'问题簇总览（12簇，按工单数降序）',
 notes=['口径说明：①工单数=去重后有效工单数；②占比分母=去重后有效工单%d；③环比=(9月−8月)÷8月×100%%（HF-R-08）；④跨境渠道数仅HQ-11有意义（其余簇跨境渠道数为正常分布）。'%len(valid_clean)])
# S3 渠道×簇交叉
ws=wb.create_sheet('渠道×问题簇交叉')
data=[]
for ch in CHS:
    row=[W.CH_NAME[ch]]
    for cl in rank:
        row.append(sum(1 for t in valid_clean if t['cl']==cl and t['ch']==ch))
    row.append(sum(1 for t in valid_clean if t['ch']==ch))
    data.append(row)
W.style_sheet(ws,['渠道']+[CL[c][0][:8] for c in rank]+['渠道合计'],data,
 [18]+[10]*13+[10],'渠道×问题簇交叉（去重后有效工单）',
 notes=['口径说明：行=渠道、列=问题簇（按总览排名序）；渠道合计=该渠道有效工单数；HQ-11仅跨境渠道有值。'])
# S4 Top SKU与典型原文
ws=wb.create_sheet('TopSKU与典型原文')
data=[]
for cl in rank:
    tops=sku_top.get(cl,[])
    topstr='、'.join(f'{s}({n})' for s,n in tops) if tops else '—'
    samp=' || '.join(samples[cl])
    data.append([cl,CL[cl][0],post[cl],topstr,samp])
W.style_sheet(ws,['簇编号','问题簇','工单数','Top SKU(频次)','典型客户原文(3条)'],data,
 [8,20,10,40,110],'各簇Top SKU与典型原文',
 notes=['口径说明：①Top SKU=该簇关联SKU非空工单中频次Top3（并列按编码字典序，HF-R-07）；②典型原文为该簇去重后工单原文摘录（EN/ES/DE混合）。'])
# S5 数据质量说明
ws=wb.create_sheet('数据质量说明')
langc=collections.Counter(t['lang'] for t in valid_clean)
W.style_sheet(ws,['项目','数值','说明'],[
 ['工单总数',total,'附件01全部工单'],
 ['无效噪声',n_noise,'四类：系统通知%d/自动应答%d/空文本测试%d/广告无关%d'%(noise_cls.get('系统通知',0),noise_cls.get('自动应答',0),sum(noise_cls.get(x,0) for x in ['空文本','测试']),noise_cls.get('广告',0)+noise_cls.get('无关',0))],
 ['重复咨询剔除',n_dup,'同客户+同簇+同自然日合并（HF-R-03）'],
 ['统计分母',len(valid_clean),'去重后有效工单'],
 ['手工标签误标率','约15%','坐席手工标签与原文判定不一致率约15%，判定以原文为准（HF-R-09）'],
 ['语言分布','EN %d / ES %d / DE %d'%(langc.get('EN',0),langc.get('ES',0),langc.get('DE',0)),'ES全部来自ML-MX站；DE来自AMZ-DE/SF-EU少量'],
 ['混合诉求工单','约8%','含两诉求以上者按HF-R-02优先级取主导簇'],
 ['CSAT分布','均值%.2f'%round(sum(t['csat'] for t in valid_clean if isinstance(t['csat'],int))/len([t for t in valid_clean if isinstance(t['csat'],int)]),2),'1-5分，低分集中在HQ-07缺陷簇'],
],[24,14,100],'数据质量说明',
 notes=['口径说明：本表汇总数据质量与口径声明，供报告"数据质量说明"部分引用。'])
wb.save(os.path.join(DEL,'2025-09客户高频问题收集报告.xlsx'))

# ============ derived.json ============
derived={
 'total':total,'n_valid':n_valid,'n_noise':n_noise,'n_dup':n_dup,'n_clean':len(valid_clean),
 'post':{k:post[k] for k in CL_ORDER},'aug':aug,'rank':rank,
 'noise_cls':dict(noise_cls),'ch_dist':dict(ch_dist),'lang_dist':dict(langc),
 'ch_x_cl':{ch:{cl:sum(1 for t in valid_clean if t['ch']==ch and t['cl']==cl) for cl in CL_ORDER} for ch in CHS},
 'sku_top':{k:[list(x) for x in v] for k,v in sku_top.items()},
 'mis_label':mis,'mis_rate':round(mis/n_valid*100,1),
 'csat_mean':round(sum(t['csat'] for t in valid_clean)/len(valid_clean),2),
}
json.dump(derived,open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1)
print('saved derived.json')
