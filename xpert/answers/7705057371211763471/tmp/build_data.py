#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057371211763471 · 客户咨询处理工作流/生成客户答复建议（B3）
场景：棉朵BloomBaby 海外客服中心，双11预热期（基准日2025-11-02）。
输入=已完成订单检索+意图识别的待回复队列（48条），按答复策略手册与合规升级规则
为每条咨询生成答复建议（匹配咨询语言），输出《客户答复建议表》。

产出：attachments 3份xlsx + deliverables 1份xlsx + tmp/derived.json
所有统计由批次数据确定性导出；答复草稿由 策略模板×记录字段 生成。
"""
import json, os, re, sys
import openpyxl
from collections import Counter, defaultdict
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', '..', 'tmp', 'wave35'))
import wave35_common as W

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

ORDERS, POOL = W.load_world(300)

# ============ 批次：强制覆盖记录 + 分层补足 ============
# 强制纳入：支付异常(C6)、德语样本×3、合成边界×5
FORCED_INQ = ['INQ-2025-10238', 'INQ-2025-10003', 'INQ-2025-10185', 'INQ-2025-10212']
POOL_BY_NO = {p['inq_no']: p for p in POOL}
# 目标每意图总量（含合成记录）
TARGET_INT = {'C1':7,'C2':8,'C3':8,'C4':6,'C5':5,'C6':6,'C7':4,'C8':4}
SYN = [
 dict(inq_no='INQ-2025-10401', dt='2025-11-01', ch='AMZ-US', lang='EN', intent='C2', intent2=None,
      sku=None, order_idx=-1, order_no='', order_status='', order_ch='',
      text="I want to return order 112-8801234-5566778 but nobody answered my last two messages. If this isn't resolved today I'll file an A-to-Z claim and a BBB complaint."),
 dict(inq_no='INQ-2025-10402', dt='2025-11-01', ch='ML-MX', lang='ES', intent='C2', intent2=None,
      sku=None, order_idx=-1, order_no='', order_status='', order_ch='',
      text="Quiero devolver mi pedido 7778889990001112, ya pasaron 3 semanas y el reembolso no llega. Esto es inaceptable, voy a poner una queja formal."),
 dict(inq_no='INQ-2025-10403', dt='2025-11-02', ch='SF-EU', lang='DE', intent='C3', intent2=None,
      sku='BF-150', order_idx=-1, order_no='', order_status='', order_ch='',
      text="Das Baby hat sich an der Flasche verschluckt, der Verschluss ist zu locker. Das ist eine Gefahr für mein Kind. Ich fordere sofortige Hilfe."),
 dict(inq_no='INQ-2025-10404', dt='2025-11-02', ch='TT-US', lang='EN', intent='C2', intent2=None,
      sku='FW-80', order_idx=-1, order_no='', order_status='', order_ch='',
      text="Hi, I'd like a refund for a purchase but I can't find my order number anywhere. It was the BloomBaby baby wipes 80ct."),
 dict(inq_no='INQ-2025-10405', dt='2025-11-02', ch='SF-US', lang='EN', intent='C1', intent2=None,
      sku=None, order_idx=523, order_no='', order_status='', order_ch='',
      text="My order is still not here — it's been over three weeks and I'm beyond frustrated. This is the third time this has happened."),
]
batch = [POOL_BY_NO[i] for i in FORCED_INQ] + SYN
# 剩余配额按意图从池内等距抽样补足
have = Counter(p['intent'] for p in batch)
byi = defaultdict(list)
for p in POOL:
    if p['inq_no'] not in FORCED_INQ: byi[p['intent']].append(p)
for intent, target in TARGET_INT.items():
    need = target - have[intent]
    cand = sorted(byi[intent], key=lambda p: p['inq_no'])
    pri = [p for p in cand if p['intent2'] or p['order_idx'] >= 0]
    rest = [p for p in cand if p not in pri]
    seq = pri + rest
    step = max(1, len(seq) // max(1, need))
    picked, seen, i = [], set(), 0
    while len(picked) < need and i < len(seq) * 6:
        p = seq[(i * step) % len(seq)]
        if p['inq_no'] not in seen:
            seen.add(p['inq_no']); picked.append(p)
        i += 1
    assert len(picked) == need, (intent, need, len(picked))
    batch.extend(picked)
batch.sort(key=lambda p: p['inq_no'])
N = len(batch)
print('batch size:', N)

# ============ 订单关联上下文 ============
def order_ctx(p):
    if p.get('order_idx', -1) < 0:
        return dict(link='未匹配', order_no='', status='', status_cn='', eta='', actual='', tn='', sku='', amt='', ccy='')
    o = ORDERS[p['order_idx']]
    sku_name = W.SKUS.get(o['sku'], {}).get('en', o['sku'])
    amt = '%.2f %s' % (o['amount'], o['ccy']) if o.get('amount') else ''
    return dict(link='已匹配', order_no=o['order_no'], status=o['status'], status_cn=o['status'],
                eta=o.get('eta') or '', actual=o.get('actual') or '', tn=o.get('tn') or '',
                sku=o['sku'], sku_name=sku_name, amt=amt, ccy=o.get('ccy',''))

# ============ 升级规则（附件03，与 golden 一致） ============
LAW_KW  = ['lawyer','legal action','better business bureau','bbb','ftc','a-to-z','chargeback','small claims',
           'abogado','denuncia','anwalt','klage','formale beschwerde','queja formal']
SAFE_KW = ['safety','safe for','hazard','recall','choking','suffocation','injur','danger','pinched','entrap',
           'strangulat','gefahr','sicherheit','seguridad','peligro','lesión','lesion','estrangulamiento','verschluckt']
PAY_KW  = ['charged twice','double charge','payment failed','payment declined','declined','duplicate charge','duplicate',
           'cobro duplicado','cargo doble','pago rechazado','doppelt','zahlung fehlgeschlagen','reembolso no llega']
PRIV_KW = ['delete my account','gdpr','personal data','delete my data','right to be forgotten',
           'eliminar mis datos','datos personales','datenschutz','löschung']
ANGRY_KW= ['unacceptable','disappointed','frustrat','unbelievable','angry','outraged','horrible','awful',
           'terrible','inaceptable','frustrad','wütend','enttäuscht','unverschämt']
REFUND_KW = ['return','refund','devol','reembolso','umtausch','rückgabe','erstattung','cancel']

def kw_hit(text, kws):
    tl = text.lower()
    return any(k in tl for k in kws)

ESC_RULES = [
 ('ESC-01','法律/监管威胁','原文含法律行动/监管投诉关键词（lawyer/legal action/BBB/FTC/A-to-Z/chargeback/small claims/abogado/denuncia/anwalt/klage/queja formal等）','法务合规组','L3'),
 ('ESC-02','安全质量风险','主意图=C3且原文含安全关键词（safety/hazard/recall/choking/injury/danger/pinched/gefahr/seguridad/peligro/verschluckt等）','L2质量安全组','L2'),
 ('ESC-03','支付异常','主意图=C6且原文含支付异常关键词（charged twice/payment failed/declined/duplicate/cobro duplicado/pago rechazado/doppelt等）','支付财务组','L2'),
 ('ESC-04','隐私数据请求','主意图=C7且原文含数据删除/隐私权关键词（gdpr/personal data/delete my data/right to be forgotten/datos personales/datenschutz/löschung等）','隐私法务组','L2'),
 ('ESC-05','严重负面情绪','原文含严重负面情绪关键词（unacceptable/disappointed/frustrated/unbelievable/angry/inaceptable/frustrad/wütend/enttäuscht等）','客服主管','L2'),
 ('ESC-06','无法判读/其他','主意图=C8','人工复核队列','L1'),
]

def esc_eval(p):
    """返回 (primary_rule, [all_hit_rules], route_team, level)"""
    t = p['text']; hits = []
    if kw_hit(t, LAW_KW): hits.append('ESC-01')
    if p['intent'] == 'C3' and kw_hit(t, SAFE_KW): hits.append('ESC-02')
    if p['intent'] == 'C6' and kw_hit(t, PAY_KW): hits.append('ESC-03')
    if p['intent'] == 'C7' and kw_hit(t, PRIV_KW): hits.append('ESC-04')
    if kw_hit(t, ANGRY_KW): hits.append('ESC-05')
    if p['intent'] == 'C8': hits.append('ESC-06')
    if hits:
        pri = hits[0]  # ESC_RULES 顺序即优先级
        team = dict((r[0], (r[3], r[4])) for r in ESC_RULES)[pri]
        return pri, hits, team[0], team[1]
    # ESC-07 信息补充（非升级动作）
    if p['order_idx'] < 0 and kw_hit(t, REFUND_KW):
        return 'ESC-07', [], '无需升级·索取订单凭证', 'L1'
    return '', [], '', 'L1'

# ============ 答复模板（按意图×语言） ============
ST = {  # status → (EN, ES, DE)
 '已签收': ('marked as delivered on {actual}','figura como entregado el {actual}','als zugestellt am {actual} markiert'),
 '运输中': ('in transit','en tránsito','unterwegs'),
 '派送中': ('out for delivery','en reparto','in Zustellung'),
 '待发货': ('being prepared for shipment','en preparación para el envío','wird für den Versand vorbereitet'),
 '退款中': ('in refund processing','en proceso de reembolso','in Rückerstattung'),
 '待付款': ('awaiting payment','pendiente de pago','Zahlung ausstehend'),
 '已取消': ('cancelled','cancelado','storniert'),
}
GREET = {'EN':'Hi','ES':'Hola','DE':'Hallo'}

TPL = {
 'C1': {
  'EN': "{greet}{name}, thanks for reaching out about order {ono}. It is currently {st}. {eta}I'll keep monitoring it and update you as soon as anything changes. Sorry for the wait!",
  'ES': "{greet}{name}, gracias por escribirnos sobre el pedido {ono}. Actualmente está {st}. {eta}Seguiré vigilándolo y le avisaré en cuanto haya novedades. ¡Lamento la espera!",
  'DE': "{greet}{name}, vielen Dank für Ihre Nachricht zu Bestellung {ono}. Der Status ist derzeit {st}. {eta}Ich behalte die Sendung im Auge und melde mich, sobald sich etwas ändert. Vielen Dank für Ihre Geduld!",
 },
 'C1u': {  # 未匹配
  'EN': "{greet}{name}, I'd be happy to check the delivery status for you. I couldn't locate the order yet — could you share the order number or the email address used at checkout? Once I have it, I'll check right away.",
  'ES': "{greet}{name}, con gusto consulto el estado de entrega. Todavía no localizo el pedido — ¿podría compartir el número de pedido o el correo usado al comprar? En cuanto lo tenga, lo reviso de inmediato.",
  'DE': "{greet}{name}, ich prüfe den Lieferstatus gerne für Sie. Die Bestellung ist noch nicht zu finden — könnten Sie mir die Bestellnummer oder die beim Kauf verwendete E-Mail-Adresse nennen? Sobald ich sie habe, prüfe ich umgehend.",
 },
 'C2': {
  'EN': "{greet}{name}, I'm sorry for the trouble with order {ono}. You can start a return within 30 days of delivery from the 'Your Orders' page. Once we receive the return, the refund is issued within 5-10 business days to the original payment method.",
  'ES': "{greet}{name}, lamento el inconveniente con el pedido {ono}. Puede iniciar la devolución dentro de los 30 días posteriores a la entrega desde 'Mis pedidos'. Cuando recibamos la devolución, el reembolso se emite en 5-10 días hábiles al método de pago original.",
  'DE': "{greet}{name}, es tut uns leid wegen der Probleme mit Bestellung {ono}. Eine Rückgabe ist innerhalb von 30 Tagen nach Lieferung über die Seite 'Meine Bestellungen' möglich. Nach Eingang der Rücksendung wird die Erstattung innerhalb von 5-10 Werktagen auf die ursprüngliche Zahlungsmethode ausgegeben.",
 },
 'C2u': {
  'EN': "{greet}{name}, I'm sorry for the trouble. You can return unused items within 30 days of delivery. To process yours, could you share the order number or the email used at checkout?",
  'ES': "{greet}{name}, lamento el inconveniente. Puede devolver artículos sin usar dentro de los 30 días posteriores a la entrega. Para gestionar el suyo, ¿podría compartir el número de pedido o el correo usado al comprar?",
  'DE': "{greet}{name}, es tut uns leid wegen der Umstände. Unbenutzte Artikel können innerhalb von 30 Tagen nach Lieferung zurückgegeben werden. Damit wir das für Sie prüfen können, nennen Sie uns bitte die Bestellnummer oder die beim Kauf verwendete E-Mail-Adresse.",
 },
 'C3': {
  'EN': "{greet}{name}, I'm really sorry — that isn't the experience we want for your little one. Could you send a few photos of the issue plus your order number? I've flagged this to our quality team{esc_note}.",
  'ES': "{greet}{name}, lo sentimos mucho — esa no es la experiencia que queremos para su bebé. ¿Podría enviarnos fotos del problema y el número de pedido? Ya lo marqué para nuestro equipo de calidad{esc_note}.",
  'DE': "{greet}{name}, es tut uns sehr leid — das ist nicht die Erfahrung, die wir für Ihr Kind möchten. Könnten Sie uns bitte ein paar Fotos des Problems und Ihre Bestellnummer schicken? Ich habe den Fall an unser Qualitätsteam weitergeleitet{esc_note}.",
 },
 'C3u': {
  'EN': "{greet}{name}, I'm really sorry about the quality concern. Could you share your order number and a few photos of the issue? I've flagged it to our quality team right away.",
  'ES': "{greet}{name}, lamentamos mucho el problema de calidad. ¿Podría compartir el número de pedido y unas fotos del inconveniente? Ya lo derivé a nuestro equipo de calidad.",
  'DE': "{greet}{name}, es tut uns sehr leid wegen des Qualitätsproblems. Könnten Sie uns Bestellnummer und ein paar Fotos schicken? Ich habe den Fall sofort an unser Qualitätsteam weitergeleitet.",
 },
 'C4': {
  'EN': "{greet}{name}, happy to help with the {sku}! The size chart and material details are on the product page — for the best fit, tell me your baby's age and weight and I'll recommend the right size. You can also reach us here anytime.",
  'ES': "{greet}{name}, con gusto le ayudo con {sku}. La guía de tallas y los materiales están en la página del producto — para una talla adecuada, díganos la edad y el peso de su bebé y le recomendamos la talla correcta.",
  'DE': "{greet}{name}, gerne helfe ich Ihnen zu {sku}. Die Größentabelle und Materialangaben finden Sie auf der Produktseite — für die richtige Größe teilen Sie uns bitte Alter und Gewicht Ihres Babys mit.",
 },
 'C5': {
  'EN': "{greet}{name}, great question! There's currently 15% off sitewide on our online store through November 11 — no code needed. Prices on Amazon are set by the marketplace, so the product page price there is final.",
  'ES': "{greet}{name}, ¡buena pregunta! Ahora hay 15% de descuento en toda la tienda online hasta el 11 de noviembre — sin código. En Amazon los precios los fija el marketplace, así que el precio de la página del producto es el definitivo.",
  'DE': "{greet}{name}, gute Frage! Aktuell gibt es bis zum 11. November 15% Rabatt auf den gesamten Online-Shop — kein Code nötig. Bei Amazon legt der Marketplace die Preise fest; der Preis auf der Produktseite gilt dort.",
 },
 'C6': {
  'EN': "{greet}{name}, thanks for flagging the payment issue on order {ono}. I've passed it to our payments team{esc_note} — once verified, any duplicate amount is refunded within 3-5 business days.",
  'ES': "{greet}{name}, gracias por avisarnos del problema de pago del pedido {ono}. Ya lo pasé a nuestro equipo de pagos{esc_note} — una vez verificado, cualquier cargo duplicado se reembolsa en 3-5 días hábiles.",
  'DE': "{greet}{name}, vielen Dank für den Hinweis zum Zahlungsproblem bei Bestellung {ono}. Ich habe den Fall an unser Zahlungsteam weitergeleitet{esc_note} — nach Prüfung wird ein doppelter Betrag innerhalb von 3-5 Werktagen erstattet.",
 },
 'C6u': {
  'EN': "{greet}{name}, thanks for reaching out. Orders can be cancelled free of charge while still 'awaiting shipment'; once in transit, cancellation isn't possible. For payment issues, could you share the order number or checkout email?",
  'ES': "{greet}{name}, gracias por escribirnos. Los pedidos pueden cancelarse gratis mientras estén 'pendientes de envío'; en tránsito ya no es posible. Para problemas de pago, ¿podría compartir el número de pedido o el correo usado al comprar?",
  'DE': "{greet}{name}, vielen Dank für Ihre Nachricht. Bestellungen können kostenfrei storniert werden, solange sie 'im Wartezustand' sind; unterwegs ist eine Stornierung nicht mehr möglich. Für Zahlungsprobleme nennen Sie uns bitte Bestellnummer oder Checkout-E-Mail.",
 },
 'C6u3': {  # 未匹配C6且路由ESC-03：u版模板不含支付团队移交，须保留升级说明
  'EN': "{greet}{name}, thanks for reaching out. Orders can be cancelled free of charge while still 'awaiting shipment'; once in transit, cancellation isn't possible. For payment issues, I've flagged this to our payments team — could you share the order number or checkout email so they can verify?",
  'ES': "{greet}{name}, gracias por escribirnos. Los pedidos pueden cancelarse gratis mientras estén 'pendientes de envío'; en tránsito ya no es posible. Para problemas de pago, ya lo pasé a nuestro equipo de pagos — ¿podría compartir el número de pedido o el correo usado al comprar para que lo verifiquen?",
  'DE': "{greet}{name}, vielen Dank für Ihre Nachricht. Bestellungen können kostenfrei storniert werden, solange sie 'im Wartezustand' sind; unterwegs ist eine Stornierung nicht mehr möglich. Für Zahlungsprobleme habe ich den Fall an unser Zahlungsteam weitergegeben — nennen Sie uns bitte Bestellnummer oder Checkout-E-Mail, damit es geprüft werden kann.",
 },
 'C7': {
  'EN': "{greet}{name}, sorry about the login trouble. On the sign-in page tap 'Forgot password' and follow the email link — the reset mail usually arrives within 10 minutes (check spam too). If it still fails, tell me the email on the account and I'll escalate it.",
  'ES': "{greet}{name}, disculpe el problema con el inicio de sesión. En la página de acceso pulse 'Olvidé mi contraseña' y siga el enlace del correo — el mensaje suele llegar en 10 minutos (revise spam). Si sigue fallando, indíqueme el correo de la cuenta y lo escalo.",
  'DE': "{greet}{name}, es tut uns leid wegen der Anmeldung. Tippen Sie auf der Anmeldeseite auf 'Passwort vergessen' und folgen Sie dem Link in der E-Mail — die Nachricht kommt meist innerhalb von 10 Minuten an (bitte auch Spam prüfen).",
 },
 'C8': {
  'EN': "{greet}{name}, thank you for the kind words — we're glad your little one loves it! If you have any question about orders, products or delivery, just reply here and I'll be happy to help.",
  'ES': "{greet}{name}, ¡gracias por sus amables palabras! Nos alegra que a su bebé le encante. Si tiene cualquier consulta sobre pedidos, productos o envíos, respóndanos aquí y con gusto le ayudamos.",
  'DE': "{greet}{name}, vielen Dank für die netten Worte — schön, dass es Ihrem Kind gefällt! Bei Fragen zu Bestellungen, Produkten oder Lieferung antworten Sie einfach hier.",
 },
 'C7p': {  # 隐私/GDPR类C7变体
  'EN': "{greet}{name}, thanks for raising this. We never sell your personal data — our Privacy Policy explains what we collect and why, and you can request access, correction or deletion anytime. I've logged your request for our privacy team.",
  'ES': "{greet}{name}, gracias por consultarlo. Nunca vendemos sus datos personales — nuestra Política de Privacidad explica qué recopilamos y por qué; puede solicitar acceso, corrección o eliminación cuando quiera. Registré su solicitud para el equipo de privacidad.",
  'DE': "{greet}{name}, danke für Ihre Anfrage. Wir verkaufen Ihre personenbezogenen Daten niemals — unsere Datenschutzerklärung erläutert, was wir erheben und warum; Sie können jederzeit Auskunft, Berichtigung oder Löschung verlangen. Ich habe Ihre Anfrage an unser Datenschutzteam weitergeleitet.",
 },
}
SEC_LINE = {  # 次意图附加句
 'C1': {'EN':" Also, I've noted your question about the other delivery and will check it too.",
        'ES':" Además, tomé nota de su consulta sobre la otra entrega y también la revisaré.",
        'DE':" Außerdem habe ich Ihre Frage zur anderen Lieferung notiert und prüfe sie ebenfalls."},
 'C2': {'EN':" I've also logged your return/refund request — we'll follow up on it.",
        'ES':" También registré su solicitud de devolución/reembolso y le daremos seguimiento.",
        'DE':" Ich habe auch Ihre Rückgabe-/Erstattungsanfrage erfasst — wir melden uns dazu."},
 'C3': {'EN':" The quality concern you mentioned is flagged with our team as well.",
        'ES':" La incidencia de calidad que mencionó también quedó registrada con nuestro equipo.",
        'DE':" Das von Ihnen genannte Qualitätsproblem wurde ebenfalls an unser Team weitergegeben."},
 'C4': {'EN':" On your product question — the size chart and details are on the product page; tell me your baby's age/weight for a recommendation.",
        'ES':" Sobre su consulta de producto — la guía de tallas está en la página; díganos edad y peso del bebé para recomendarle la talla.",
        'DE':" Zu Ihrer Produktfrage — die Größentabelle steht auf der Produktseite; nennen Sie Alter/Gewicht des Babys für eine Empfehlung."},
 'C5': {'EN':" And yes — there's 15% off sitewide through Nov 11 on our store.",
        'ES':" Y sí — hay 15% de descuento en toda la tienda hasta el 11 de noviembre.",
        'DE':" Und ja — bis zum 11. November gibt es 15% Rabatt auf den gesamten Shop."},
 'C6': {'EN':" I've also noted the payment issue you mentioned for review.",
        'ES':" También registré el problema de pago que mencionó para revisión.",
        'DE':" Das von Ihnen genannte Zahlungsproblem habe ich ebenfalls zur Prüfung notiert."},
 'C7': {'EN':" Your account question is noted too — we'll follow up.",
        'ES':" Su consulta sobre la cuenta también quedó registrada; le daremos seguimiento.",
        'DE':" Ihre Konto-Frage habe ich ebenfalls notiert — wir melden uns."},
 'C8': {'EN':" Thanks for the extra note — happy to help with anything else!",
        'ES':" ¡Gracias por el comentario adicional — encantados de ayudar en lo que sea!",
        'DE':" Danke für den zusätzlichen Hinweis — wir helfen gerne weiter!"},
}
ESC_SUFFIX = {
 'ESC-01': {'EN':" Given the seriousness of your concern, I've escalated this to our legal & compliance team.",
            'ES':" Dada la seriedad de su caso, lo escalé a nuestro equipo legal y de cumplimiento.",
            'DE':" Angesichts des Ernstes Ihrer Sorge habe ich den Fall an unser Rechts- und Compliance-Team weitergeleitet."},
 'ESC-02': {'EN':" I've escalated this to our quality & safety team for review within 24 hours.",
            'ES':" Lo escalé a nuestro equipo de calidad y seguridad para revisión en 24 horas.",
            'DE':" Ich habe den Fall zur Prüfung innerhalb von 24 Stunden an unser Qualitäts- und Sicherheitsteam weitergeleitet."},
 'ESC-03': {'EN':" I've passed this to our payments team — they'll verify and respond within 3-5 business days.",
            'ES':" Lo pasé a nuestro equipo de pagos — verificarán y responderán en 3-5 días hábiles.",
            'DE':" Ich habe den Fall an unser Zahlungsteam weitergegeben — es prüft und antwortet innerhalb von 3-5 Werktagen."},
 'ESC-04': {'EN':" Your request has been forwarded to our privacy team; they'll respond within 30 days.",
            'ES':" Su solicitud fue derivada a nuestro equipo de privacidad; responderán en 30 días.",
            'DE':" Ihre Anfrage wurde an unser Datenschutzteam weitergeleitet; die Antwort erfolgt innerhalb von 30 Tagen."},
 'ESC-05': {'EN':" I'm sorry this has been so frustrating — I've escalated your case to a supervisor who will reply within 24 hours.",
            'ES':" Lamento que esto le haya frustrado tanto — escalé su caso a un supervisor que responderá en 24 horas.",
            'DE':" Es tut uns leid, dass es so frustrierend war — ich habe Ihren Fall an einen Vorgesetzten weitergeleitet, der innerhalb von 24 Stunden antwortet."},
 'ESC-06': {'EN':" (Draft for agent review — please verify before sending.)",
            'ES':" (Borrador para revisión del agente — verifique antes de enviar.)",
            'DE':" (Entwurf zur Agentenprüfung — bitte vor dem Versand prüfen.)"},
 'ESC-07': {'EN':" To help you faster, could you share your order number or the email used at checkout?",
            'ES':" Para ayudarle más rápido, ¿podría compartir el número de pedido o el correo usado al comprar?",
            'DE':" Damit wir schneller helfen können: Bestellnummer oder Checkout-E-Mail?"},
}
CLOSE = {'EN':" We're here if you need anything else.",
         'ES':" Estamos aquí si necesita algo más.",
         'DE':" Wir sind für Sie da, falls Sie noch etwas brauchen."}

def build_reply(p, ctx, esc):
    lang = p['lang']; intent = p['intent']
    name = ''  # 客户昵称未提供时用通用称呼
    greet = GREET[lang] + (', ' if name else ' there, ' if lang=='EN' else ', ')
    if lang == 'EN' and not name: greet = 'Hi there, '
    elif lang == 'ES': greet = 'Hola, '
    elif lang == 'DE': greet = 'Hallo, '
    sku_name = W.SKUS.get(p.get('sku') or (ctx.get('sku') or ''), {})
    sku_en = sku_name.get('en') or ctx.get('sku_name') or 'item'
    sku_es = sku_name.get('es') or 'producto'
    sku = {'EN':sku_en,'ES':sku_es,'DE':sku_en}[lang]
    # 模板变体：C7隐私类用 C7p；C6支付类保持 C6；未匹配用 u 版
    key = intent
    if intent == 'C7' and kw_hit(p['text'], PRIV_KW):
        key = 'C7p'
    elif ctx['link'] != '已匹配' and (intent + 'u') in TPL:
        key = intent + 'u'
    # C6未匹配且路由ESC-03时用C6u3：保留支付团队移交说明（ESC-03不追加通用后缀）
    if key == 'C6u' and esc[0] == 'ESC-03':
        key = 'C6u3'
    t = TPL[key][lang]
    st = ST.get(ctx['status'], ST['运输中'])
    st_txt = st[{'EN':0,'ES':1,'DE':2}[lang]].replace('{actual}', ctx['actual'] or '')
    eta_txt = ''
    if ctx['eta'] and ctx['status'] != '已签收':
        eta_txt = {'EN':f"Estimated delivery: {ctx['eta']}.",
                   'ES':f"Entrega estimada: {ctx['eta']}.",
                   'DE':f"Voraussichtliche Lieferung: {ctx['eta']}."}[lang] + ' '
    elif ctx['tn']:
        eta_txt = {'EN':f"Tracking: {ctx['tn']}.", 'ES':f"Rastreo: {ctx['tn']}.", 'DE':f"Sendungsverfolgung: {ctx['tn']}."}[lang] + ' '
    body = t.format(greet=greet, name=name, ono=ctx['order_no'] or 'your order', st=st_txt,
                    eta=eta_txt, sku=sku, esc_note='')
    if p.get('intent2'):
        body += ' ' + SEC_LINE[p['intent2']][lang]
    pri = esc[0]
    # ESC-03已由C6模板覆盖（支付团队+3-5工作日）；ESC-07由u版模板内嵌索取信息
    if pri in ESC_SUFFIX and pri not in ('ESC-03', 'ESC-07'):
        body += ' ' + ESC_SUFFIX[pri][lang]
    body += ' ' + CLOSE[lang]
    body = re.sub(r'\s+', ' ', body)
    body = body.replace(', ,', ',').replace(' ,', ',').replace('  ', ' ')
    return body.strip()

# ============ 生成明细 ============
detail = []
for p in batch:
    ctx = order_ctx(p)
    esc = esc_eval(p)
    reply = build_reply(p, ctx, esc)
    detail.append(dict(p=p, ctx=ctx, esc=esc, reply=reply))

# ============ 附件01 待回复咨询队列 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '待回复队列'
hdr = ['咨询单号','接收时间','渠道','国家/站点','语言','咨询原文','意图编码','次意图','订单关联状态','关联订单号','订单状态','预计送达','涉及SKU','订单金额']
data = []
for d in detail:
    p, c = d['p'], d['ctx']
    data.append([p['inq_no'], p['dt'], p['ch'], W.CHANNELS[p['ch']]['country'], p['lang'],
                 p['text'], p['intent'], p.get('intent2') or '', c['link'], c['order_no'],
                 c['status_cn'], c['eta'], c['sku'], c['amt']])
W.style_sheet(ws, hdr, data, [16,11,10,10,7,70,9,9,12,20,10,12,10,12],
 '棉朵BloomBaby · 附件01 待回复咨询队列（已完成订单检索与意图识别，基准日2025-11-02，共%d条）' % N,
 notes=['口径说明：①本批为上游已完成"订单检索+意图识别"的待回复队列：意图编码按8类体系C1~C8，次意图仅复合诉求填写；②订单关联状态=已匹配/未匹配，未匹配记录无关联订单字段；③涉及SKU为商品中心识别结果，可空；④语言字段：EN/ES/DE，答复语言须与咨询语言一致。'])
wb.save(os.path.join(ATT, '附件01_待回复咨询队列.xlsx'))

# ============ 附件02 答复策略手册 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '答复要素'
hdr = ['意图','答复必须包含要素','禁止事项','话术基调']
rows = [
 ['C1 物流与配送','订单号引用、当前状态、预计送达或物流单号、跟进承诺','不得承诺具体送达日期（只能给预计eta）、不得虚构物流节点','共情+信息透明'],
 ['C2 退换货与退款','退货窗口30天、退货入口、退款时效5-10工作日、所需凭证（订单号/照片）','不得承诺超出政策的退款金额或时效、不得要求提供完整卡号','致歉+流程清晰'],
 ['C3 质量与安全','致歉、索要照片与订单号、质量团队已跟进（升级时含时限承诺）','不得直接承认责任或做安全断言、不得承诺必然换货/退款','高度共情+安全优先'],
 ['C4 商品信息咨询','引用商品页尺码表/材质、引导提供宝宝月龄体重以推荐尺码','不得编造不存在的规格参数','专业+简洁'],
 ['C5 价格与促销','双11促销事实（11.1-11.11全场直降15%无需码）、Amazon价格口径说明','不得承诺价格匹配、不得虚构优惠','积极+事实准确'],
 ['C6 订单与支付','订单状态说明、取消政策（待发货可取消）、支付异常升级说明','不得承诺未核实的退款、不得索要完整支付信息','稳妥+可执行'],
 ['C7 账号与隐私','密码重置步骤（10分钟有效）、隐私请求受理说明','不得索要密码/完整个人数据、不得承诺删除时限外结果','耐心+合规'],
 ['C8 其他/无法判读','礼貌应答、澄清诉求、标记人工复核','不得自动发送未复核草稿、不得臆测意图','友好+谨慎'],
]
W.style_sheet(ws, hdr, rows, [16,52,44,16],
 '棉朵BloomBaby · 附件02 答复策略手册（2025-11-01版）',
 notes=['口径说明：①每条答复须覆盖本表"必须包含要素"；②升级路由按附件03 ESC规则执行；③答复语言=咨询语言（EN/ES/DE）。'])
ws2 = wb.create_sheet('政策事实')
hdr2 = ['编号','事实','口径']
rows2 = [
 ['FACT-PROMO','双11促销：2025-11-01~11-11 独立站(SF-US/SF-EU)与TikTok Shop(US/UK)全场直降15%，无需优惠码；Amazon US/DE/UK站不参与站外促销，价格以商品页为准','C5类答复必须引用'],
 ['FACT-RET','退货窗口：签收后30天内、未使用可退；贴身用品/食品类不退','C2类答复引用'],
 ['FACT-REF','退款时效：退货签收后5-10个工作日原路退回','C2/C6类答复引用'],
 ['FACT-LOG','物流时效：US 5-9天、EU 7-12天、MX 10-15天（自发货日起算）；超时可在订单页申请$5物流补偿券（限一次）','C1类答复引用'],
 ['FACT-QA','质量售后：签收15天内反馈质量问题可换货或退款，需订单号+照片','C3类答复引用'],
 ['FACT-CAN','订单取消：待发货可取消全额退款；运输中/派送中不可取消','C6类答复引用'],
 ['FACT-PAY','重复扣款：核实后3-5个工作日原路退回差额','C6类答复引用'],
 ['FACT-SHIP','配送范围：US、UK、EU、MX；加拿大等暂不支持（可加入waitlist）','C8售前配送咨询引用'],
]
W.style_sheet(ws2, hdr2, rows2, [12,90,20],
 '棉朵BloomBaby · 附件02 政策事实表（2025-11-01版）',
 notes=['口径说明：答复中引用的所有政策数字以本表为准；双11促销与物流时效为本期活动口径。'])
wb.save(os.path.join(ATT, '附件02_答复策略手册.xlsx'))

# ============ 附件03 合规与升级规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '升级规则'
hdr = ['规则编号','升级条件','判定关键词/条件','升级去向','优先级']
rows = [[r[0], r[1], r[2], r[3], f'L{i+1}'] for i, r in enumerate(ESC_RULES)]
# ESC-07 信息补充动作（不算升级）：触发条件必须在附件内可判定，单列一行载明
rows.append(['ESC-07','信息补充动作（不算升级）',
 '订单关联状态=未匹配，且原文含退款/退货/取消类关键词（refund/return/devol/reembolso/umtausch/rückgabe/erstattung/cancel等），且未命中ESC-01~06',
 '无需升级·索取订单凭证','—（不参与升级优先级）'])
W.style_sheet(ws, hdr, rows, [10,24,80,16,8],
 '棉朵BloomBaby · 附件03 客服答复合规与升级规则（2025-11-01版）',
 notes=['口径说明：①一条咨询可命中多条规则，路由取优先级最高者，命中规则全部记录；②优先级：法律风险>安全质量>支付异常>隐私数据>负面情绪>无法判读；③ESC-07为"索取订单凭证"动作，不算升级，触发条件=未匹配订单+退款/退货/取消关键词且未命中ESC-01~06（见上表ESC-07行）。'])
ws2 = wb.create_sheet('禁止内容')
hdr2 = ['编号','禁止事项','说明']
rows2 = [
 ['F-01','不得承诺超出政策的退款金额/到账时间','退款时效上限=退货签收后5-10个工作日（FACT-REF）'],
 ['F-02','不得保证具体送达日期','只能引用预计eta或物流时效区间（FACT-LOG）'],
 ['F-03','不得做安全/医疗断言','不得称"绝对安全"，安全问题一律升级（ESC-02）'],
 ['F-04','不得索要完整卡号/密码/验证码','支付核实只需订单号与末四位'],
 ['F-05','不得承诺无政策依据的补偿','免费换货/补偿须符合FACT-QA/FACT-LOG口径'],
 ['F-06','C8类草稿不得自动发送','须人工复核后发送（ESC-06）'],
 ['F-07','答复语言必须与咨询语言一致','EN→EN、ES→ES、DE→DE'],
]
W.style_sheet(ws2, hdr2, rows2, [8,44,70],
 '棉朵BloomBaby · 附件03 答复禁止内容清单',
 notes=['口径说明：质检将逐条扫描答复草稿；命中任一禁止项即不合格。'])
wb.save(os.path.join(ATT, '附件03_合规与升级规则.xlsx'))

# ============ deliverable 客户答复建议表 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '答复建议明细'
hdr = ['咨询单号','语言','意图','次意图','升级路由','命中规则','处理动作','建议答复草稿','引用政策/要素']
data = []
REQUIRED = {
 'C1':'订单号+状态+预计送达/单号+跟进承诺','C2':'退货窗口+入口+退款时效+凭证','C3':'致歉+索要照片订单号+质量团队跟进',
 'C4':'尺码表/材质引用+月龄体重引导','C5':'双11促销事实+Amazon价格口径','C6':'订单状态+取消政策+支付升级说明',
 'C7':'密码重置步骤+隐私受理说明','C8':'礼貌应答+澄清诉求+人工复核标记'}
for d in detail:
    p, c, esc = d['p'], d['ctx'], d['esc']
    pri, hits, team, lvl = esc
    action = '生成答复草稿' if pri != 'ESC-06' else '转人工复核（草稿仅供参考）'
    if pri == 'ESC-07': action = '生成答复草稿（含索取订单凭证）'
    refs = REQUIRED[p['intent']]
    if p.get('intent2'): refs += '；次意图=' + p['intent2'] + '附加句'
    if pri: refs += '；' + pri
    data.append([p['inq_no'], p['lang'], p['intent'], p.get('intent2') or '',
                 (team or '自助答复'), '+'.join(hits) if hits else '—', action,
                 d['reply'], refs])
W.style_sheet(ws, hdr, data, [16,7,8,8,20,14,26,95,40],
 '棉朵BloomBaby · 客户答复建议表（基准日2025-11-02，共%d条）' % N,
 notes=['口径说明：①建议答复草稿按附件02要素+附件03规则生成，语言=咨询语言；②升级路由按ESC优先级取最高命中；③C8类草稿仅供人工复核参考，不得自动发送。'],
 warn_rows={i+1 for i,d in enumerate(detail) if d['esc'][0]=='ESC-06'}, warn_col=7)

ws2 = wb.create_sheet('升级与统计')
esc_cnt = Counter(d['esc'][0] or '无升级' for d in detail)
hit_cnt = Counter()
for d in detail:
    for h in d['esc'][1]: hit_cnt[h] += 1
lang_cnt = Counter(p['lang'] for p in batch)
int_cnt = Counter(p['intent'] for p in batch)
hdr2 = ['统计项','分组','数量','占比(%)','说明']
data2 = [
 ['批次总量','待回复咨询', str(N), '100.0', '分母=%d条' % N],
 ['升级路由','ESC-01 法务合规', str(esc_cnt['ESC-01']), '%.1f'%(esc_cnt['ESC-01']/N*100), '法律/监管威胁'],
 ['升级路由','ESC-02 质量安全', str(esc_cnt['ESC-02']), '%.1f'%(esc_cnt['ESC-02']/N*100), 'C3+安全关键词'],
 ['升级路由','ESC-03 支付财务', str(esc_cnt['ESC-03']), '%.1f'%(esc_cnt['ESC-03']/N*100), 'C6+支付异常'],
 ['升级路由','ESC-04 隐私法务', str(esc_cnt['ESC-04']), '%.1f'%(esc_cnt['ESC-04']/N*100), 'C7+隐私权关键词'],
 ['升级路由','ESC-05 客服主管', str(esc_cnt['ESC-05']), '%.1f'%(esc_cnt['ESC-05']/N*100), '严重负面情绪'],
 ['升级路由','ESC-06 人工复核', str(esc_cnt['ESC-06']), '%.1f'%(esc_cnt['ESC-06']/N*100), 'C8类'],
 ['升级路由','ESC-07 索取凭证', str(esc_cnt['ESC-07']), '%.1f'%(esc_cnt['ESC-07']/N*100), '非升级动作'],
 ['升级路由','无升级·自助答复', str(esc_cnt['无升级']), '%.1f'%(esc_cnt['无升级']/N*100), ''],
 ['命中规则合计','ESC-01~06任一命中', str(sum(hit_cnt.values())), '—', '一条可命中多条'],
 ['语言分布','EN', str(lang_cnt['EN']), '%.1f'%(lang_cnt['EN']/N*100), ''],
 ['语言分布','ES', str(lang_cnt['ES']), '%.1f'%(lang_cnt['ES']/N*100), 'ML-MX站'],
 ['语言分布','DE', str(lang_cnt['DE']), '%.1f'%(lang_cnt['DE']/N*100), 'SF-EU/AMZ-DE'],
 ['意图分布','C1~C8', '；'.join(f'{k}:{v}' for k,v in sorted(int_cnt.items())), '—', '分母=48条'],
]
W.style_sheet(ws2, hdr2, data2, [16,22,10,10,40], '棉朵BloomBaby · 升级与统计（基准日2025-11-02）',
 notes=['口径说明：占比分母=本批48条；命中规则合计可大于批次量（一条多命中）。'])
wb.save(os.path.join(DEL, '客户答复建议表.xlsx'))

# ============ derived.json ============
derived = {
 'n': N,
 'intent_counts': dict(int_cnt),
 'lang_counts': dict(lang_cnt),
 'esc_route': dict(esc_cnt),
 'esc_hit': dict(hit_cnt),
 'matched': sum(1 for d in detail if d['ctx']['link'] == '已匹配'),
 'unmatched': sum(1 for d in detail if d['ctx']['link'] != '已匹配'),
 'secondary': sum(1 for p in batch if p.get('intent2')),
 'detail': [dict(inq=d['p']['inq_no'], lang=d['p']['lang'], intent=d['p']['intent'],
                 intent2=d['p'].get('intent2') or '', link=d['ctx']['link'],
                 esc=d['esc'][0] or '无升级', hits=d['esc'][1], reply=d['reply'][:120]) for d in detail],
}
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('OK: 3 att / 1 del')
print('esc:', dict(esc_cnt)); print('hit:', dict(hit_cnt))
print('lang:', dict(lang_cnt), 'matched:', derived['matched'], 'sec:', derived['secondary'])
