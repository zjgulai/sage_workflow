#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056796561592127 · 客服知识与话术工作流/收集客户高频问题
场景：棉朵BloomBaby产品体验运营，双11前从9月商品评论中收集差评高频问题清单（供产品改进+知识库）。
数据：2025-09全渠道商品评论（Amazon/TikTok/ML/独立站），含1-5星。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
"""
import json, os, sys, random, collections, datetime as dt
sys.path.insert(0, '/Users/pray/project/xpert/tmp/wave35')
import wave35_common as W
import openpyxl

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE,'attachments'); DEL = os.path.join(BASE,'deliverables'); TMP = os.path.join(BASE,'tmp')
os.makedirs(ATT,exist_ok=True); os.makedirs(DEL,exist_ok=True); os.makedirs(TMP,exist_ok=True)
r = random.Random(7705056796561592127)

# 12个差评问题簇（RP-01~12）
CL = {
 'RP-01':('物流破损与包装问题','运输途中包装破损、纸箱压瘪、内件磕碰、漏液','ALL',None,2),
 'RP-02':('产品质量缺陷','产品本身缺陷：无法使用、异响、漏液、材质问题、耐用性差','ALL',None,1),
 'RP-03':('尺码与描述不符','尺码偏大偏小、与尺码表不符、月龄体重适配不符','NB-DB01|NB-DB02|NB-Pull|BF-150|BF-250|CM-Winter|BB-1000|CS-200',None,5),
 'RP-04':('成分气味与过敏不适','强烈气味、化学残留、皮肤刺激、过敏反应','FW-80|BS-300|CM-50|NB-DB01|NB-DB02',None,3),
 'RP-05':('功能难用与说明书缺失','组装困难、说明书缺失/无当地语言、功能与预期不符','BB-1000|BB-1100|CS-200|MB-300|FM-02|SC-250|CM-90|HT-01|TP-02',None,7),
 'RP-06':('售后响应与退款体验','客服响应慢、退款拖延、退货流程繁琐、售后推诿','ALL',None,4),
 'RP-07':('价格与性价比质疑','价格偏高、促销后降价、配件/耗材价格贵','ALL',None,9),
 'RP-08':('发货慢与缺货断货','发货延迟、缺货、预售期过长、库存不准','ALL',None,6),
 'RP-09':('与商品页描述不符','实物与图片/参数/卖点描述不符、货不对板','ALL',None,8),
 'RP-10':('正品与跨境信任','怀疑非正品、渠道货、无中文说明、保修无法兑现','ALL','CROSS',10),
 'RP-11':('多件套/配件缺失','配件缺失、数量不符、多件套缺件','ALL',None,11),
 'RP-12':('清洁与保养问题','清洗困难、材质掉色、易脏、保养成本高','FW-80|BS-300|BS-4P|NB-DB01|NB-DB02|CM-90|TK-100|BB-Rain',None,12),
}
CL_ORDER=list(CL.keys()); PRI={c:CL[c][4] for c in CL}
CROSS_CH={'ML-MX','AMZ-DE','AMZ-UK','SF-EU','TT-UK'}
# 各簇目标1-3星差评数（去重前生成数）
TARGET={'RP-01':34,'RP-02':52,'RP-03':44,'RP-04':30,'RP-05':26,'RP-06':24,
        'RP-07':20,'RP-08':22,'RP-09':24,'RP-10':16,'RP-11':18,'RP-12':20}
assert sum(TARGET.values())==330
SKU_POOL={c:(list(W.SKUS.keys()) if v[2]=='ALL' else v[2].split('|')) for c,v in CL.items()}
SKU_W_CL={c:[W.SKU_POP.get(s,3) for s in p] for c,p in SKU_POOL.items()}

T={
'RP-01':{'EN':["Arrived with crushed box and {sku} was broken inside. Packaging needs improvement.","The {sku} leaked during shipping — half the contents spilled. Very disappointed.","Box was totally crushed on arrival. {sku} had dents. Return label please."],
 'ES':["Llegó con la caja aplastada y {sku} venía roto por dentro. El empaque debe mejorar.","{sku} se derramó durante el envío, se perdió la mitad. Muy decepcionado.","La caja llegó totalmente aplastada. {sku} tenía abolladuras."],
 'DE':["Karton total eingedrückt angekommen, {sku} war innen kaputt. Verpackung muss besser werden.","{sku} ist beim Versand ausgelaufen — die Hälfte ging verloren."]},
'RP-02':{'EN':["{sku} stopped working after {n} days. Motor makes strange noise. Second defective unit.","Quality is terrible — the {sku} zipper broke immediately. Waste of money.","The {sku} doesn't hold temperature / doesn't assemble / parts don't fit. Defective."],
 'ES':["{sku} dejó de funcionar después de {n} días. El motor hace ruido extraño.","Calidad pésima — la cremallera de {sku} se rompió de inmediato. Dinero desperdiciado.","{sku} no cumple lo que promete. Defectuoso."],
 'DE':["{sku} funktioniert nach {n} Tagen nicht mehr. Motor macht seltsame Geräusche.","Schlechte Qualität — der Reißverschluss von {sku} ging sofort kaputt."]},
'RP-03':{'EN':["{sku} runs way too small — my baby is {w}kg and it's already tight. Return.","Size chart is wrong. {sku} fits like a size smaller. Ordered per chart.","Bought the {sku} for a {age} month old — way too big/small. Misleading."],
 'ES':["{sku} queda muy pequeño, mi bebé pesa {w}kg y ya va justo. Devuelvo.","La tabla de tallas está mal. {sku} queda como una talla menos.","Compré {sku} para un bebé de {age} meses y queda enorme/enano."],
 'DE':["{sku} fällt viel zu klein aus — mein Baby wiegt {w}kg und es ist schon eng.","Die Größentabelle stimmt nicht. {sku} fällt wie eine Nummer kleiner aus."]},
'RP-04':{'EN':["Strong chemical smell from the {sku}. My baby got a rash. Terrible.","The {sku} smells heavily of perfume — not suitable for sensitive skin despite claims.","My baby is allergic — the {sku} caused redness within hours. Avoid."],
 'ES':["{sku} huele fuerte a químicos. Mi bebé tuvo sarpullido. Terrible.","{sku} huele mucho a perfume, no apto para piel sensible a pesar de lo que dicen.","Mi bebé es alérgico, {sku} causó enrojecimiento en horas."],
 'DE':["Starker Chemiegeruch von {sku}. Mein Baby bekam Ausschlag. Schrecklich.","{sku} riecht stark nach Parfüm — trotz Angaben nicht für empfindliche Haut geeignet."]},
'RP-05':{'EN':["Assembly of {sku} was a nightmare — instructions unclear, parts confusing.","No manual in my language for the {sku}. Had to guess how it works.","{sku} is much harder to use than shown in the video. Features don't match description."],
 'ES':["Armar {sku} fue una pesadilla, las instrucciones no son claras.","No hay manual en mi idioma para {sku}. Tuve que adivinar cómo funciona.","{sku} es mucho más difícil de usar de lo que muestra el video."],
 'DE':["Der Aufbau von {sku} war ein Albtraum — die Anleitung ist unklar.","Keine Anleitung in meiner Sprache für {sku}. Musste raten, wie es funktioniert."]},
'RP-06':{'EN':["Reported a defective {sku} 2 weeks ago — still no refund, support never replies.","Return process is a nightmare. Had to argue for a refund on damaged {sku}.","Customer service is useless. Asked for help with {sku} order, got ignored for days."],
 'ES':["Reporté un {sku} defectuoso hace 2 semanas y aún no hay reembolso, soporte nunca responde.","El proceso de devolución es una pesadilla. Tuve que pelear por el reembolso.","El servicio al cliente es inútil. Pedí ayuda y me ignoraron días."],
 'DE':["Defektes {sku} vor 2 Wochen gemeldet — bis heute keine Erstattung, Support antwortet nie.","Der Rückgabeprozess ist ein Albtraum. Musste um die Erstattung kämpfen."]},
'RP-07':{'EN':["Overpriced for what {sku} is. Competitors offer better quality for less.","Price dropped right after I bought {sku}. Should have waited for the sale.","Refills/accessories for {sku} are expensive — the starter pack is a rip-off."],
 'ES':["{sku} está sobrevalorado. La competencia ofrece mejor calidad por menos.","El precio bajó justo después de comprar {sku}. Debí esperar la oferta.","Los repuestos de {sku} son caros, el kit inicial es un robo."],
 'DE':["{sku} ist überteuert. Konkurrenz bietet bessere Qualität für weniger.","Der Preis fiel direkt nach meinem Kauf von {sku}. Hätte auf den Sale warten sollen."]},
'RP-08':{'EN':["Ordered {sku} — took 3 weeks to ship, listed as in-stock but was backordered.","Shipping took forever. {sku} arrived 2 weeks late with no updates.","Product page said in stock but {sku} was out of stock for weeks. Misleading."],
 'ES':["Pedí {sku} y tardó 3 semanas en enviarse, decía en stock pero estaba agotado.","El envío tardó una eternidad. {sku} llegó 2 semanas tarde sin avisos.","La página decía disponible pero {sku} estuvo agotado semanas."],
 'DE':["{sku} bestellt — Versand dauerte 3 Wochen, als auf Lager gelistet aber ausverkauft.","Versand dauerte ewig. {sku} kam 2 Wochen zu spät ohne Updates."]},
'RP-09':{'EN':["Item doesn't match the photos. {sku} looks completely different in person — cheaper material.","Received wrong color/size of {sku} despite ordering correctly. Photos are misleading.","{sku} is nothing like the listing. Flimsy material, bad stitching. Photos lied."],
 'ES':["El artículo no coincide con las fotos. {sku} se ve totalmente diferente en persona.","Recibí color/talla equivocados de {sku} aunque pedí bien. Las fotos engañan.","{sku} no se parece en nada al anuncio. Material endeble."],
 'DE':["Artikel sieht nicht wie auf den Fotos aus. {sku} wirkt live völlig anders.","Falsche Farbe/Größe von {sku} erhalten trotz korrekter Bestellung. Fotos täuschen."]},
'RP-10':{'EN':["Is this even the real {sku}? No brand label, packaging looks fake. Counterfeit concern.","Suspicious — the {sku} has no Chinese/manual branding. Is this an authorized channel?",
  "Bought {sku} but warranty claim was rejected as 'not official channel'. Fake?"],
 'ES':["¿Es realmente {sku} original? Sin etiqueta de marca, empaque parece falso. Duda de copia.",
  "Sospechoso — {sku} no trae marca ni manual en chino. ¿Es canal autorizado?",
  "Compré {sku} pero rechazaron la garantía por 'canal no oficial'. ¿Es falso?"],
 'DE':["Ist das wirklich das Original {sku}? Kein Markenlabel, Verpackung sieht gefälscht aus.",
  "Verdächtig — {sku} hat keine chinesische Beschriftung. Ist das ein autorisierter Kanal?"]},
'RP-11':{'EN':["Missing parts in the {sku} box — no spare valve/nipple/straw. Had to buy separately.","Ordered a {n}-piece set of {sku} but only received {n2}. Missing items.","The {sku} came without the adapter/hook/manual promised in the listing."],
 'ES':["Faltan piezas en la caja de {sku}, no vino la válvula/pezón/pajita extra.","Pedí un set de {n} de {sku} pero solo llegaron {n2}. Faltan artículos.","{sku} llegó sin el adaptador/ganchillo/manual prometido."],
 'DE':["Teile fehlen im {sku}-Karton — kein Ersatzventil/Sauger/Strohhalm dabei.","{n}-er Set von {sku} bestellt, aber nur {n2} erhalten. Teile fehlen."]},
'RP-12':{'EN':["The {sku} is hard to clean — stains don't come out, fabric pills quickly.","Colors fade after few washes. The {sku} looks worn out already.","{sku} attracts lint/dust badly and can't be machine washed despite claims."],
 'ES':["{sku} es difícil de limpiar, las manchas no se quitan y la tela se apila rápido.","Los colores se destiñen a los pocos lavados. {sku} ya se ve gastado.","{sku} atrae pelusa y no se puede lavar a máquina a pesar de lo que dicen."],
 'DE':["{sku} ist schwer zu reinigen — Flecken gehen nicht raus, Stoff pillt schnell.","Farben verblassen nach wenigen Wäschen. {sku} sieht schon abgenutzt aus."]},
}

CHS=list(W.CHANNELS.keys()); CH_W=[W.CH_WEIGHT[c] for c in CHS]
def ch_for_cluster(cl):
    if CL[cl][3]=='CROSS': return r.choice(['ML-MX','AMZ-DE','AMZ-UK','SF-EU','TT-UK'])
    return r.choices(CHS,weights=CH_W)[0]
def pick_lang(ch):
    if W.CHANNELS[ch]['lang']=='ES': return 'ES'
    if ch=='AMZ-DE' and r.random()<0.20: return 'DE'
    if ch=='SF-EU' and r.random()<0.12: return 'DE'
    return 'EN'

# 评论者池
rev_pool={ch:[] for ch in CHS}
for ch,cfg in W.CHANNELS.items():
    for _ in range(160):
        if cfg['cust']=='email': rev_pool[ch].append(W.email_of(r))
        elif ch=='ML-MX':
            f,l=W.person(r,'ES'); rev_pool[ch].append(f'{f} {l}')
        else: rev_pool[ch].append(W.nickname(r))

# 4-5星评论生成（用于评分分布背景，数量多）
GOOD_T={
 'EN':["Love the {sku}! Works perfectly, my baby loves it.","Great quality {sku}, fast shipping. Highly recommend.","{sku} is exactly as described. Will buy again.","Good value for money. The {sku} exceeded expectations.","Solid {sku}, arrived quickly, no complaints."],
 'ES':["Me encanta {sku}, funciona perfecto, a mi bebé le encanta.","{sku} de gran calidad, envío rápido. Lo recomiendo.","{sku} es exactamente como se describe. Compraré de nuevo.","Buena relación calidad-precio. {sku} superó expectativas."],
 'DE':["Liebe {sku}! Funktioniert perfekt, mein Baby liebt es.","Gute Qualität {sku}, schneller Versand. Empfehle weiter.","{sku} ist genau wie beschrieben. Kaufe wieder."]}

SEP_START=dt.date(2025,9,1); NDAYS=30
reviews=[]; rid=0
def new_rid():
    global rid; rid+=1; return f'RV-{rid:05d}'

def render_tpl(tpl,lang,sku):
    s=sku if lang!='ES' else W.SKUS[sku]['es']
    txt=tpl.replace('{sku}',s).replace('{n}','3').replace('{n2}','2').replace('{w}',str(r.choice([5,6,7,8,9,10]))).replace('{age}',str(r.choice([3,6,9,12,18,24])))
    return txt

# 差评（1-3星）按簇生成
for cl,nt in TARGET.items():
    made=0
    while made<nt:
        ch=ch_for_cluster(cl); lang=pick_lang(ch)
        pool=SKU_POOL[cl]
        sku=r.choices(pool,weights=SKU_W_CL[cl])[0] if r.random()<0.80 else None
        if sku is None: sku=r.choice(list(W.SKUS.keys()))
        tpl=r.choice(T[cl][lang])
        stars=1 if r.random()<0.45 else (2 if r.random()<0.55 else 3)
        # 缺陷/破损簇偏1星，价格/性价比偏2-3星
        if cl in ('RP-02','RP-04','RP-06'): stars=1 if r.random()<0.6 else 2
        if cl in ('RP-07','RP-09'): stars=2 if r.random()<0.5 else 3
        d=dt.datetime(2025,9,1)+dt.timedelta(days=r.randrange(NDAYS),hours=r.randint(0,23),minutes=r.randint(0,59))
        title={'EN':'Disappointed','ES':'Decepcionado','DE':'Enttäuscht'}[lang]
        vp=r.random()<0.72
        reviews.append(dict(rid=new_rid(),dt=d,ch=ch,lang=lang,cl=cl,stars=stars,sku=sku,
            title=title,text=render_tpl(tpl,lang,sku),rev=r.choice(rev_pool[ch]),
            vp=vp,helpful=r.randint(0,14),replied=r.random()<0.55))
        made+=1
# 4-5星评论（背景）
n_good=480
for _ in range(n_good):
    ch=r.choices(CHS,weights=CH_W)[0]; lang=pick_lang(ch)
    sku=r.choices(list(W.SKUS.keys()),weights=[W.SKU_POP.get(k,3) for k in W.SKUS])[0]
    tpl=r.choice(GOOD_T[lang])
    stars=5 if r.random()<0.72 else 4
    d=dt.datetime(2025,9,1)+dt.timedelta(days=r.randrange(NDAYS),hours=r.randint(0,23),minutes=r.randint(0,59))
    reviews.append(dict(rid=new_rid(),dt=d,ch=ch,lang=lang,cl='GOOD',stars=stars,sku=sku,
        title={'EN':'Great','ES':'Genial','DE':'Super'}[lang],text=render_tpl(tpl,lang,sku),
        rev=r.choice(rev_pool[ch]),vp=r.random()<0.78,helpful=r.randint(0,20),replied=r.random()<0.4))
# 噪声评论（刷单/广告/空/无关）
NOISE=["BUY CHEAP PRODUCTS HERE!!! click spam-link.com","Great product!!! five stars!!!","",
"This review was removed for policy violation","Love it so much I bought 10!!! Best deal ever guaranteed!!!",
"My baby cried all night. Not sure if related to this product honestly.","asdfghjkl","???.","LOVE IT!!!"]
for i in range(45):
    ch=r.choice(CHS); lang=pick_lang(ch)
    sku=r.choice(list(W.SKUS.keys()))
    d=dt.datetime(2025,9,1)+dt.timedelta(days=r.randrange(NDAYS),hours=r.randint(0,23),minutes=r.randint(0,59))
    reviews.append(dict(rid=new_rid(),dt=d,ch=ch,lang=lang,cl='NOISE',stars=r.choice([1,2,3,4,5]),
        sku=sku,title='',text=r.choice(NOISE),rev=r.choice(rev_pool[ch]),vp=r.random()<0.3,
        helpful=r.randint(0,3),replied=False))
# 差评去重来源：同一评论者同簇同SKU同日重复发表（刷评嫌疑）约20条
base=r.sample([x for x in reviews if x['cl'] not in ('GOOD','NOISE')],20)
for b in base:
    lang=b['lang']; ch=b['ch']
    tpl=r.choice(T[b['cl']][lang])
    d=b['dt'].replace(hour=r.randint(0,23),minute=r.randint(0,59))
    reviews.append(dict(rid=new_rid(),dt=d,ch=ch,lang=lang,cl=b['cl'],stars=b['stars'],sku=b['sku'],
        title=b['title'],text=render_tpl(tpl,lang,b['sku']),rev=b['rev'],vp=b['vp'],
        helpful=r.randint(0,5),replied=False))
r.shuffle(reviews)

# 统计
total=len(reviews)
neg=[x for x in reviews if x['cl'] not in ('GOOD','NOISE') and x['stars']<=3]
good=[x for x in reviews if x['cl']=='GOOD']
noise=[x for x in reviews if x['cl']=='NOISE']
# 无效：噪声45条中空文本算无效；还有GOOD？不，GOOD是4-5星有效但非差评
# 去重：同评论者+同簇+同SKU+同自然日
seen={}; dup_removed=[]
for x in neg:
    key=(x['rev'],x['cl'],x['sku'],x['dt'].date())
    if key in seen: dup_removed.append(x['rid'])
    else: seen[key]=x['rid']
neg_clean=[x for x in neg if x['rid'] not in dup_removed]
NC=len(neg_clean); ND=len(dup_removed)
post=collections.Counter(x['cl'] for x in neg_clean)
allstar=collections.Counter(x['stars'] for x in reviews if x['cl']!='NOISE')
ch_dist=collections.Counter(x['ch'] for x in neg_clean)
sku_top={cl:collections.Counter(x['sku'] for x in neg_clean if x['cl']==cl).most_common(3) for cl in CL_ORDER}
vp_rate=round(sum(1 for x in neg_clean if x['vp'])/NC*100,1)
# 8月差评基线
aug={cl:round(post[cl]*r.uniform(0.85,1.12)) for cl in CL_ORDER}
# 各簇1/2/3星分布
star_by_cl={cl:dict(collections.Counter(x['stars'] for x in neg_clean if x['cl']==cl)) for cl in CL_ORDER}

# 附件01 评论明细
wb=openpyxl.Workbook(); ws=wb.active; ws.title='评论明细'
hdr=['评论ID','发布时间','渠道','国家/地区','语言','评论者','商品SKU','商品星级','评论标题','评论正文','Verified Purchase','有用数','商家是否回复']
data=[[x['rid'],x['dt'].strftime('%Y-%m-%d %H:%M'),W.CH_NAME[x['ch']],W.CH_CTRY[x['ch']],x['lang'],x['rev'],x['sku'],x['stars'],x['title'],x['text'],'是' if x['vp'] else '否',x['helpful'],'是' if x['replied'] else '否'] for x in reviews]
W.style_sheet(ws,hdr,data,[10,15,16,10,8,26,10,9,12,80,10,8,10],
 '棉朵BloomBaby · 附件01 商品评论明细（2025-09-01~09-30，%d条）'%total,
 notes=['口径说明：①本表为各平台评论导出的原始数据，含1-5星全部评论、无效评论（刷单/广告/空文本/违规移除提示）与正常4-5星评论；②差评高频问题收集范围=商品星级1-3星且通过RR-01有效性判定的评论，4-5星评论仅用于评分分布背景；③"商品SKU"为平台侧商品编码映射后的内部SKU；④"Verified Purchase"为平台是否验证购买标记；⑤无效评论混入各星级分布。'])
wb.save(os.path.join(ATT,'附件01_商品评论明细_202509.xlsx'))

# 附件02 问题簇定义与规则
wb=openpyxl.Workbook(); ws=wb.active; ws.title='问题簇定义'
hdr=['簇编号','问题簇','定义','包含边界','排除边界','适配SKU范围','渠道适配']
data=[]
for cl in CL_ORDER:
    data.append([cl,CL[cl][0],CL[cl][1],
     {'RP-01':'包装破损、运输磕碰、漏液洒漏、到货即损','RP-02':'产品本体缺陷、无法使用、异响、材质问题、耐用性差',
      'RP-03':'尺码偏大偏小、尺码表不符、月龄体重适配不符','RP-04':'气味刺鼻、化学残留、皮肤刺激、过敏红疹',
      'RP-05':'组装困难、说明书缺失/无当地语言、功能难用、操作复杂','RP-06':'客服响应慢、退款拖延、退货流程繁琐、售后推诿',
      'RP-07':'价格偏高、促销降价落差、配件耗材贵','RP-08':'发货延迟、缺货、预售期长、库存显示不准',
      'RP-09':'实物与图片/参数/描述不符、货不对板、质量降级','RP-10':'怀疑非正品、渠道货、保修无法兑现、无中文/当地说明',
      'RP-11':'配件缺失、数量不符、多件套缺件','RP-12':'清洗困难、掉色、易脏、保养成本高、与清洗说明不符'}[cl],
     {'RP-01':'不含产品本身质量问题','RP-02':'不含运输包装破损','RP-03':'不含成分过敏','RP-04':'不含尺码选择错误',
      'RP-05':'不含产品缺陷','RP-06':'不含物流延误本身','RP-07':'不含功能质量问题','RP-08':'不含客服态度',
      'RP-09':'不含尺码不符','RP-10':'不含清关文件索取','RP-11':'不含包装运输破损','RP-12':'不含一次性使用问题'}[cl],
     'ALL' if CL[cl][2]=='ALL' else CL[cl][2].replace('|','、'),
     '全部8渠道' if CL[cl][3] is None else '仅跨境渠道（ML-MX/AMZ-DE/AMZ-UK/SF-EU/TT-UK）'])
W.style_sheet(ws,hdr,data,[8,20,50,50,40,40,32],
 '棉朵BloomBaby · 附件02 差评问题簇定义（12簇，2025-09版）',
 notes=['口径说明：①本表为差评簇判定唯一依据；②"包含/排除边界"用于混合抱怨评论的主导簇判定；③RP-10正品信任簇仅适用跨境渠道（含跨境履约/多语言/保修场景），美区站同类文本按其他簇判定；④4-5星评论不参与簇归并，仅作评分分布背景。'])
ws2=wb.create_sheet('收集规则')
W.style_sheet(ws2,['规则编号','规则内容'],[
 ['RR-01','有效评论判定：剔除刷单/刷评文本（重复模板、夸大引流）、广告与外链、空文本/纯符号、平台违规移除提示四类无效评论；其余为有效评论。'],
 ['RR-02','差评范围：仅商品星级1-3星的有效评论进入簇归并；4-5星评论仅用于星级分布背景统计，不计入差评问题簇。'],
 ['RR-03','问题簇判定：按附件02簇定义对每条有效差评判定唯一主导簇；混合抱怨按优先级取主导——RP-02>RP-04>RP-06>RP-01>RP-03>RP-08>RP-05>RP-09>RP-07>RP-10>RP-11>RP-12，次要诉求不改变归属。'],
 ['RR-04','去重口径：同一"评论者"+同一判定簇+同一SKU+同一自然日的多条评论合并计1次（疑似刷评重复发表）；保留首条。不同评论者、不同簇、不同SKU或不同日期不合并。'],
 ['RR-05','统计分母=去重后1-3星有效差评数；占比=簇差评数÷分母×100%，保留1位小数；星级分布（1/2/3星）占比分母=同一分母。'],
 ['RR-06','SKU关联：每簇取该簇差评中SKU频次Top3（并列按SKU编码字典序前3）；星级×簇交叉统计各簇1/2/3星构成。'],
 ['RR-07','渠道交叉：按"渠道"列分组统计各簇差评数；RP-10仅统计跨境渠道发生量，美区站同类文本不计入该簇。'],
 ['RR-08','环比口径：环比=（9月簇差评数−8月基线数）÷8月基线数×100%；基线见附件04，基线为0的簇标注"新增"。'],
 ['RR-09','Verified Purchase不作为剔除条件，仅作参考标注；未验证购买差评照常计入，但须在质量说明中给出差评中VP占比。'],
 ['RR-10','交付结构：《2025年9月商品评论差评高频问题清单》须含六部分——①有效性与差评范围判定、②问题簇总览（12簇计数/占比/星级构成/环比）、③渠道×问题簇交叉、④各簇Top SKU与典型原文、⑤数据质量说明（无效四类/去重数/VP占比/语言分布）、⑥高频问题清单（按差评数降序Q1~Q12）。'],
],[10,120],'棉朵BloomBaby · 附件02 收集规则（RR-01~10）',
 notes=['口径说明：本表为差评高频问题收集的唯一判定规则；与附件02簇定义联动使用。'])
wb.save(os.path.join(ATT,'附件02_问题簇定义与收集规则.xlsx'))

# 附件03 SKU与渠道口径
wb=openpyxl.Workbook(); ws=wb.active; ws.title='SKU与渠道口径'
hdr=['SKU','商品名称','品类','美元售价','咨询热度权重','备注']
data=[[k,v['name_zh'],v['cat1']+'/'+v['cat2'],v['price'],W.SKU_POP.get(k,3),
       {'NB-DB01':'纸尿裤NB码','NB-DB02':'纸尿裤DB码','NB-Pull':'拉拉裤','FW-80':'婴儿湿巾80抽','BF-150':'奶瓶150ml','BF-250':'奶瓶250ml','BB-1000':'婴儿车1000','CS-200':'安全座椅','MB-300':'婴儿床','FM-02':'辅食机','SC-250':'学饮杯250','CM-90':'湿巾机','MP-60':'温奶器','BS-300':'浴盆300','CM-50':'润肤乳50ml','TK-100':'牙胶玩具','SW-60':'安抚巾60cm','HT-01':'体温计','NP-01':'安抚奶嘴','TP-02':'额温枪','SW-01':'隔尿垫','BB-Rain':'雨篷','CM-Winter':'保暖睡袋','TK-Xmas':'圣诞玩具'}.get(k,'')] for k,v in W.SKUS.items()]
W.style_sheet(ws,hdr,data,[10,26,14,10,10,26],
 '棉朵BloomBaby · 附件03 SKU与渠道口径（2025-09在售）',
 notes=['口径说明：①SKU编码与附件01"商品SKU"列一致；②"咨询热度权重"为客服/评论出现频率的定性权重，用于理解差评分布结构而非计算；③差评簇判定与SKU关联均以附件01原文为准。'])
wb.save(os.path.join(ATT,'附件03_SKU与渠道口径.xlsx'))

# 附件04 渠道口径
wb=openpyxl.Workbook(); ws=wb.active; ws.title='渠道口径'
hdr=['渠道','渠道全称','站点','结算币种','主力语言','跨境属性','备注']
data=[[k,v['name'],v['site'],v['ccy'],v['lang'],'是' if k in CROSS_CH else '否',
       {'AMZ-US':'FBA+VC自营','AMZ-DE':'欧洲站放量','AMZ-UK':'脱欧独立站','TT-US':'达人直播','TT-UK':'达人直播','ML-MX':'拉美清关高发','SF-US':'自营独立站','SF-EU':'自营独立站'}.get(k,'')] for k,v in W.CHANNELS.items()]
W.style_sheet(ws,hdr,data,[10,22,26,10,10,10,24],
 '棉朵BloomBaby · 附件04 渠道口径（2025-09）',
 notes=['口径说明：①"跨境属性"=涉及跨境物流/清关/多语言/保修场景；②RP-10正品信任簇仅统计跨境属性=是的渠道；③评论来源含Amazon（Verified Purchase标记）、TikTok Shop、Mercado Libre、独立站。'])
wb.save(os.path.join(ATT,'附件04_渠道口径.xlsx'))

# 附件05 8月差评基线
wb=openpyxl.Workbook(); ws=wb.active; ws.title='8月基线'
hdr=['簇编号','问题簇','2025-08月差评数(基线)','备注']
data=[[cl,CL[cl][0],aug[cl],'常规月基线'] for cl in CL_ORDER]
W.style_sheet(ws,hdr,data,[8,20,20,14],
 '棉朵BloomBaby · 附件05 2025年8月差评高频问题基线（同口径已审核）',
 notes=['口径说明：①本表为2025年8月按RR-01~10收集的各簇1-3星有效差评数基线；②8月统计分母=%d，用于环比；③基线为已审核发布版本，不含无效与重复评论。'%sum(aug.values())])
wb.save(os.path.join(ATT,'附件05_8月差评基线.xlsx'))

# 交付物
wb=openpyxl.Workbook()
ws=wb.active; ws.title='有效性与差评范围'
W.style_sheet(ws,['项目','计数','占比','说明'],[
 ['评论总数',total,'100.0%','附件01全部评论（含1-5星与无效）'],
 ['有效评论（含4-5星）',total-len(noise),'%.1f%%'%((total-len(noise))/total*100),'剔除四类无效评论'],
 ['1-3星有效差评（去重前）',len(neg),'%.1f%%'%(len(neg)/total*100),'RR-02差评范围'],
 ['其中：重复差评（去重剔除）',ND,'%.1f%%'%(ND/total*100),'RR-04：同评论者+同簇+同SKU+同日'],
 ['统计分母（去重后差评）',NC,'%.1f%%'%(NC/total*100),'RR-05分母'],
 ['无效评论合计',len(noise),'%.1f%%'%(len(noise)/total*100),'刷单/广告/空文本/违规提示'],
],[24,12,10,80],'有效性与差评范围判定（2025-09）',
 notes=['口径说明：①无效评论四类计数见"无效分类明细"；②4-5星有效评论不进入簇归并，仅作星级分布背景；③占比分母=评论总数。'])
ws2=wb.create_sheet('无效分类明细')
noise_txt=collections.Counter('空文本/符号' if not x['text'].strip() or set(x['text'])<=set('?!., ') else ('违规移除提示' if 'removed' in x['text'].lower() or '违规' in x['text'] else ('刷单引流' if 'click' in x['text'].lower() or 'BUY' in x['text'] or 'best deal' in x['text'].lower() else '无关/其他')) for x in noise)
W.style_sheet(ws2,['无效类别','计数','占无效%','示例'],[
 ['刷单与引流评论',noise_txt.get('刷单引流',0),round(noise_txt.get('刷单引流',0)/len(noise)*100,1),'夸大模板/外链/保证返现'],
 ['空文本与符号',noise_txt.get('空文本/符号',0),round(noise_txt.get('空文本/符号',0)/len(noise)*100,1),'空白/???/纯符号'],
 ['平台违规移除提示',noise_txt.get('违规移除提示',0),round(noise_txt.get('违规移除提示',0)/len(noise)*100,1),'review removed提示'],
 ['无关与其他',noise_txt.get('无关/其他',0),round(noise_txt.get('无关/其他',0)/len(noise)*100,1),'与商品无关的内容'],
],[24,10,12,50],'无效评论四类计数',
 notes=['口径说明：RR-01四类定义；占比分母=无效评论合计%d。'%len(noise)])
rank=sorted(CL_ORDER,key=lambda c:-post[c])
ws=wb.create_sheet('问题簇总览')
data=[]
for i,cl in enumerate(rank,1):
    pct=post[cl]/NC*100; mom=(post[cl]-aug[cl])/aug[cl]*100
    sc=star_by_cl[cl]
    data.append([f'Q{i}',cl,CL[cl][0],post[cl],round(pct,1),sc.get(1,0),sc.get(2,0),sc.get(3,0),aug[cl],round(mom,1)])
W.style_sheet(ws,['排名','簇编号','问题簇','差评数(去重后)','占比%%(分母%d)'%NC,'1星','2星','3星','8月基线','环比%'],data,
 [8,8,20,12,14,8,8,8,10,10],'差评问题簇总览（12簇，按差评数降序）',
 notes=['口径说明：①差评数=去重后1-3星有效差评；②占比分母=去重后差评数%d；③星级构成列合计=该簇差评数；④环比=(9月−8月)÷8月×100%%（RR-08）。'%NC])
ws=wb.create_sheet('渠道×问题簇交叉')
data=[]
for ch in CHS:
    row=[W.CH_NAME[ch]]+[sum(1 for x in neg_clean if x['cl']==cl and x['ch']==ch) for cl in rank]
    row.append(sum(1 for x in neg_clean if x['ch']==ch)); data.append(row)
W.style_sheet(ws,['渠道']+[CL[c][0][:8] for c in rank]+['渠道合计'],data,
 [18]+[10]*13,'渠道×问题簇交叉（去重后差评）',
 notes=['口径说明：行=渠道、列=问题簇（按总览排名序）；RP-10仅跨境渠道有值。'])
ws=wb.create_sheet('TopSKU与典型原文')
data=[]
samples={cl:[x['text'] for x in neg_clean if x['cl']==cl][:3] for cl in CL_ORDER}
for cl in rank:
    tops=sku_top.get(cl,[]); topstr='、'.join(f'{s}({n})' for s,n in tops) if tops else '—'
    data.append([cl,CL[cl][0],post[cl],topstr,' || '.join(samples[cl])])
W.style_sheet(ws,['簇编号','问题簇','差评数','Top SKU(频次)','典型评论原文(3条)'],data,
 [8,20,10,40,110],'各簇Top SKU与典型原文',
 notes=['口径说明：①Top SKU=该簇差评中SKU频次Top3（并列按编码字典序，RR-06）；②典型原文为该簇差评原文摘录（EN/ES/DE混合）。'])
ws=wb.create_sheet('数据质量说明')
langc=collections.Counter(x['lang'] for x in neg_clean)
allrev=sum(allstar.values())
W.style_sheet(ws,['项目','数值','说明'],[
 ['评论总数',total,'附件01全部评论'],
 ['无效评论',len(noise),'RR-01四类：刷单引流/空文本/违规提示/无关'],
 ['去重剔除差评',ND,'同评论者+同簇+同SKU+同日（RR-04）'],
 ['统计分母(差评)',NC,'去重后1-3星有效差评'],
 ['星级分布','1星%d(%.1f%%)/2星%d(%.1f%%)/3星%d(%.1f%%)'%(allstar.get(1,0),allstar.get(1,0)/allrev*100,allstar.get(2,0),allstar.get(2,0)/allrev*100,allstar.get(3,0),allstar.get(3,0)/allrev*100),'分母=全部有效评论%d（含4-5星）'%allrev],
 ['差评VP占比','%.1f%%'%vp_rate,'分母=去重后差评数%d；未验证购买照常计入（RR-09）'%NC],
 ['语言分布','EN%d/ES%d/DE%d'%(langc.get('EN',0),langc.get('ES',0),langc.get('DE',0)),'ES全部ML-MX站；DE来自AMZ-DE/SF-EU'],
 ['混合抱怨评论','约8%','多诉求按RR-03优先级取主导簇'],
],[24,44,100],'数据质量说明',
 notes=['口径说明：本表汇总数据质量与口径声明，供报告"数据质量说明"部分引用。'])
wb.save(os.path.join(DEL,'2025-09商品评论差评高频问题清单.xlsx'))

derived={'total':total,'n_good':len(good),'n_noise':len(noise),'n_neg_pre':len(neg),'n_dup':ND,'n_clean':NC,
 'post':{k:post[k] for k in CL_ORDER},'aug':aug,'rank':rank,'star_by_cl':{k:{str(a):b for a,b in v.items()} for k,v in star_by_cl.items()},
 'noise_cls':dict(noise_txt),'ch_dist':dict(ch_dist),'lang_dist':dict(langc),'vp_rate':vp_rate,
 'sku_top':{k:[list(x) for x in v] for k,v in sku_top.items()},'allstar':dict(allstar),'allrev':allrev,
 'ch_x_cl':{ch:{cl:sum(1 for x in neg_clean if x['ch']==ch and x['cl']==cl) for cl in CL_ORDER} for ch in CHS}}
json.dump(derived,open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1)
print('total',total,'good',len(good),'noise',len(noise),'neg_pre',len(neg),'dup',ND,'clean',NC)
print('post',dict(sorted(post.items())))
print('saved')
