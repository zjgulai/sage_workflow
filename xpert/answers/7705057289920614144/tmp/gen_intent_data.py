#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057289920614144 · 客服知识与话术工作流/提炼客户问题意图
场景：棉朵BloomBaby 客服知识运营专员，双11前基于2025-10全月工单做意图提炼。

产出：attachments 4份xlsx + deliverables 1份xlsx + tmp/derived.json
工单原文由模板生成；意图真值由构造写入；规则附件给判定口径。
"""
import json, os, random, sys
from datetime import date, timedelta
from collections import Counter, defaultdict
import openpyxl
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
sys.path.insert(0, '/Users/pray/project/xpert/tmp/wave35')
import wave35_common as W

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

SEED = 7705057289920614144
r = random.Random(SEED)

# ============ 意图体系（10个一级：8现行+2新发现；30个二级簇） ============
# code -> (一级code, 一级名, 二级名, 定义摘要)
CLUSTERS = {
 # D1 物流履约
 'D1-1': ('D1','物流履约','配送时效咨询','已下单订单的送达时效、预计送达日期、能否加急'),
 'D1-2': ('D1','物流履约','物流进度查询','物流单号/轨迹查询、签收确认、派送状态'),
 'D1-3': ('D1','物流履约','延误丢件','包裹延误、丢件、破损在途、派送失败'),
 'D1-4': ('D1','物流履约','发货仓与配送方式','发货仓位置、FBA/自发货、配送方式与包装'),
 # D2 售后权益
 'D2-1': ('D2','售后权益','退货流程','退货条件、退货流程、退货地址与运费'),
 'D2-2': ('D2','售后权益','退款进度金额','退款到账时效、退款金额异议、部分退款'),
 'D2-3': ('D2','售后权益','换货与尺码','换货申请、尺码更换、颜色更换'),
 'D2-4': ('D2','售后权益','质保与保修','质保期、保修范围、过保处理'),
 # D3 商品适配
 'D3-1': ('D3','商品适配','适用年龄体重','适用月龄/体重/身高、从出生可用否'),
 'D3-2': ('D3','商品适配','尺码选择','尺码对照表、偏大偏小、换码建议'),
 'D3-3': ('D3','商品适配','使用方法安装','组装、使用步骤、清洁、功能操作'),
 'D3-4': ('D3','商品适配','兼容性配件','与婴儿车/汽车座椅/配件兼容性'),
 # D4 商品事实
 'D4-1': ('D4','商品事实','材质成分','面料材质、成分表、是否含香料/酒精'),
 'D4-2': ('D4','商品事实','认证标识','消费品认证标识与检测报告：CE/ASTM/ECE/RF等消费品安全认证（不含医疗器械法规备案）'),
 'D4-3': ('D4','商品事实','洗护保养','洗涤方式、水温、烘干、寿命'),
 'D4-4': ('D4','商品事实','规格参数','尺寸、容量、重量、续航等参数'),
 # D5 安全健康
 'D5-1': ('D5','安全健康','使用安全','使用安全隐患、小零件、稳定性担忧'),
 'D5-2': ('D5','安全健康','过敏敏感肌','过敏反应、敏感肌、红疹、刺激'),
 'D5-3': ('D5','安全健康','缺陷与召回','产品缺陷反馈、召回咨询、批次问题'),
 # D6 交易促销
 'D6-1': ('D6','交易促销','优惠券促销','优惠券、折扣码、满减、组合优惠'),
 'D6-2': ('D6','交易促销','订单修改取消','订单修改、取消、地址变更、加购'),
 'D6-3': ('D6','交易促销','支付扣款','支付失败、重复扣款、扣款金额异议'),
 'D6-4': ('D6','交易促销','价格异议比价','价格异议、比价、降价补差'),
 # D7 账户合规
 'D7-1': ('D7','账户合规','登录账号','登录失败、密码重置、账号合并'),
 'D7-2': ('D7','账户合规','隐私数据','个人数据、GDPR、账号删除、营销邮件'),
 # D8 内容互动
 'D8-1': ('D8','内容互动','好评互动','好评、晒图、使用反馈、表扬'),
 'D8-2': ('D8','内容互动','新市场配送范围','是否配送到某国家/地区、跨境范围'),
 'D8-3': ('D8','内容互动','催办闲聊','催单无实质内容、打招呼、无关闲聊'),
 # N1/N2 新意图（现行标签库未覆盖）
 'N1-1': ('N1','清关文件','清关文件索取','进口清关所需文件：商业发票、MSDS、原产地证明、进口许可'),
 'N2-1': ('N2','医疗备案认证','二类医疗器械备案与精度认证','二类医疗器械法规备案（NMPA/FDA 510(k)）与医疗级测量精度认证'),
}
GROUP_ORDER = ['D1','D2','D3','D4','D5','D6','D7','D8','N1','N2']
GROUP_NAME = {g: CLUSTERS[[k for k,v in CLUSTERS.items() if v[0]==g][0]][1] for g in GROUP_ORDER}
PRI = {'D5':1,'N2':2,'D2':3,'D1':4,'N1':5,'D3':6,'D4':7,'D6':8,'D7':9,'D8':10}
COVERED = set(GROUP_ORDER[:8])  # N1/N2 为新意图

# 每个二级簇的目标工单数（合计600有效）
TARGET = {
 'D1-1':26,'D1-2':34,'D1-3':30,'D1-4':18,
 'D2-1':28,'D2-2':26,'D2-3':24,'D2-4':18,
 'D3-1':24,'D3-2':22,'D3-3':22,'D3-4':16,
 'D4-1':22,'D4-2':20,'D4-3':18,'D4-4':12,
 'D5-1':22,'D5-2':18,'D5-3':14,
 'D6-1':30,'D6-2':24,'D6-3':18,'D6-4':15,
 'D7-1':18,'D7-2':12,
 'D8-1':16,'D8-2':18,'D8-3':8,
 'N1-1':15,'N2-1':12,
}
assert sum(TARGET.values()) == 600, sum(TARGET.values())

# ============ 模板库：每簇 EN×2 / ES×2 / DE×2 ============
SKU_EN = {k: v['en'] for k, v in W.SKUS.items()}
SKU_ES = {k: v['es'] for k, v in W.SKUS.items()}
SKU_ZH = {k: v['name_zh'] for k, v in W.SKUS.items()}

T = {
# ---- D1 物流履约 ----
'D1-1': {'EN': [
  "Hi, when will my order {order} arrive? The {sku} was supposed to be here by {eta}.",
  "How many days does shipping to {city} usually take for the {sku}? I want to order before our trip.",
  "Is there any way to speed up delivery for order {order}? We need the {sku} before the weekend.",
  "What's the estimated delivery time for the {sku} to {country}? Please advise before I purchase.",
 ], 'ES': [
  "Hola, ¿cuándo llegará mi pedido {order}? El {sku} debía llegar el {eta}.",
  "¿Cuántos días tarda el envío a {country} para {sku}? Quiero pedir antes del viaje.",
  "¿Pueden acelerar la entrega del pedido {order}? Necesitamos {sku} antes del fin de semana.",
  "¿Cuál es el tiempo estimado de entrega de {sku} a {country}? Consulto antes de comprar.",
 ], 'DE': [
  "Hallo, wann kommt meine Bestellung {order} an? {sku} sollte am {eta} da sein.",
  "Wie viele Tage dauert der Versand nach {country} für {sku}? Ich möchte vor der Reise bestellen.",
 ]},
'D1-2': {'EN': [
  "Can you check the tracking for order {order}? My tracking {tn} hasn't updated since {date}.",
  "Where is my package right now? Order {order}, tracking {tn}.",
  "The tracking says 'in transit' but it's been stuck for days. Order {order}.",
  "Has my {sku} been delivered? I can't find a delivery confirmation for order {order}.",
 ], 'ES': [
  "¿Pueden revisar el rastreo del pedido {order}? Mi rastreo {tn} no se actualiza desde {date}.",
  "¿Dónde está mi paquete ahora mismo? Pedido {order}, rastreo {tn}.",
  "El rastreo dice 'en tránsito' pero lleva días igual. Pedido {order}.",
  "¿Ya llegó mi {sku}? No encuentro confirmación de entrega del pedido {order}.",
 ], 'DE': [
  "Können Sie das Tracking für Bestellung {order} prüfen? Mein Tracking {tn} wurde seit {date} nicht aktualisiert.",
  "Wo ist mein Paket gerade? Bestellung {order}, Sendungsnummer {tn}.",
 ]},
'D1-3': {'EN': [
  "My order {order} is {n} days overdue and tracking shows no movement. What can you do?",
  "The courier marked my package as delivered but I never received it. Order {order}.",
  "My parcel seems lost — no updates for {n} days. Order {order}, {sku} inside.",
  "Delivery failed twice and now it's 'returned to sender'. Order {order}. Please help!",
 ], 'ES': [
  "Mi pedido {order} lleva {n} días de retraso y el rastreo no se mueve. ¿Qué pueden hacer?",
  "La paquetería marcó mi paquete como entregado pero nunca lo recibí. Pedido {order}.",
  "Mi paquete parece perdido, sin actualizaciones desde hace {n} días. Pedido {order}.",
  "La entrega falló dos veces y ahora dice 'devuelto al remitente'. Pedido {order}.",
 ], 'DE': [
  "Meine Bestellung {order} ist seit {n} Tagen verspätet und das Tracking bewegt sich nicht. Was können Sie tun?",
  "Der Kurier hat mein Paket als zugestellt markiert, aber ich habe es nie erhalten. Bestellung {order}.",
 ]},
'D1-4': {'EN': [
  "Which warehouse will my order {order} ship from? I'm worried about the {sku} sitting in heat.",
  "Do you ship the {sku} via FBA or your own warehouse? What's the difference in packaging?",
  "Will my order be split into multiple packages? The {sku} and wipes were ordered together.",
  "What shipping carrier do you use for orders to {country}? I need to know for customs.",
 ], 'ES': [
  "¿Desde qué almacén saldrá mi pedido {order}? Me preocupa que {sku} quede al calor.",
  "¿Envían {sku} por FBA o desde su propio almacén? ¿Cuál es la diferencia en el empaque?",
  "¿Mi pedido se dividirá en varios paquetes? Pedí {sku} y toallitas juntas.",
  "¿Qué transportista usan para pedidos a {country}? Lo necesito para la aduana.",
 ], 'DE': [
  "Aus welchem Lager wird meine Bestellung {order} versendet? Ich sorge mich wegen der Hitze für {sku}.",
  "Versenden Sie {sku} über FBA oder aus Ihrem eigenen Lager? Was ist der Unterschied bei der Verpackung?",
 ]},
# ---- D2 售后权益 ----
'D2-1': {'EN': [
  "How do I return the {sku} from order {order}? I need the return address and label.",
  "What's your return policy? Can I return opened diapers if they're unused? Order {order}.",
  "I want to send back my order {order} — how does the return process work?",
  "Do I have to pay return shipping for a size exchange? Order {order}.",
 ], 'ES': [
  "¿Cómo devuelvo {sku} del pedido {order}? Necesito la dirección y la etiqueta.",
  "¿Cuál es su política de devoluciones? ¿Puedo devolver pañales abiertos si no se usaron? Pedido {order}.",
  "Quiero devolver mi pedido {order}, ¿cómo funciona el proceso?",
  "¿Debo pagar el envío de devolución para un cambio de talla? Pedido {order}.",
 ], 'DE': [
  "Wie sende ich {sku} aus Bestellung {order} zurück? Ich brauche Adresse und Etikett.",
  "Wie ist Ihre Rückgaberichtlinie? Kann ich geöffnete Windeln zurückgeben, wenn sie unbenutzt sind? Bestellung {order}.",
 ]},
'D2-2': {'EN': [
  "My refund for order {order} was approved {n} days ago but hasn't arrived. When will it show?",
  "I was refunded less than expected for order {order}. The {sku} price difference is missing.",
  "How long does a refund take to appear on my card? Order {order} returned last week.",
  "Can I get a partial refund for one damaged item in order {order}? I kept the rest.",
 ], 'ES': [
  "Mi reembolso del pedido {order} fue aprobado hace {n} días pero no ha llegado. ¿Cuándo aparece?",
  "Me reembolsaron menos de lo esperado en el pedido {order}. Falta la diferencia de precio de {sku}.",
  "¿Cuánto tarda un reembolso en aparecer en mi tarjeta? Pedido {order} devuelto la semana pasada.",
  "¿Puedo obtener un reembolso parcial por un artículo dañado del pedido {order}? Me quedé el resto.",
 ], 'DE': [
  "Meine Rückerstattung für Bestellung {order} wurde vor {n} Tagen genehmigt, ist aber noch nicht da. Wann erscheint sie?",
  "Ich wurde bei Bestellung {order} weniger als erwartet erstattet. Die Preisdifferenz für {sku} fehlt.",
 ]},
'D2-3': {'EN': [
  "Can I exchange the {sku} for a bigger size? Order {order} — my baby is {age} months now.",
  "I ordered the wrong color of the {sku}. Can I swap it? Order {order}.",
  "How does exchange work for the {sku}? Do I pay shipping both ways?",
  "My {sku} from order {order} is too small — can I exchange for size up?",
 ], 'ES': [
  "¿Puedo cambiar {sku} por una talla más grande? Pedido {order}, mi bebé tiene {age} meses.",
  "Pedí el color equivocado de {sku}. ¿Puedo cambiarlo? Pedido {order}.",
  "¿Cómo funciona el cambio de {sku}? ¿Pago el envío en ambos sentidos?",
  "Mi {sku} del pedido {order} quedó pequeña, ¿puedo cambiar por una talla mayor?",
 ], 'DE': [
  "Kann ich {sku} gegen eine größere Größe umtauschen? Bestellung {order} — mein Baby ist {age} Monate alt.",
  "Ich habe die falsche Farbe von {sku} bestellt. Kann ich sie tauschen? Bestellung {order}.",
 ]},
'D2-4': {'EN': [
  "What's the warranty on the {sku}? My {age}-month-old's crib mattress has a sagging spot.",
  "Is there a warranty for the {sku}? It stopped working after {n} months.",
  "How do I claim warranty for order {order}? The {sku} motor makes a noise.",
  "Does the {sku} come with a manufacturer warranty? What's covered?",
 ], 'ES': [
  "¿Cuál es la garantía de {sku}? El colchón de cuna de mi bebé de {age} meses tiene una marca.",
  "¿{sku} tiene garantía? Dejó de funcionar después de {n} meses.",
  "¿Cómo reclamo la garantía del pedido {order}? {sku} hace un ruido en el motor.",
  "¿{sku} incluye garantía del fabricante? ¿Qué cubre?",
 ], 'DE': [
  "Welche Garantie hat {sku}? Die Matratze meines {age} Monate alten Babys hat eine Delle.",
  "Hat {sku} eine Garantie? Nach {n} Monaten ging nichts mehr.",
 ]},
# ---- D3 商品适配 ----
'D3-1': {'EN': [
  "Is the {sku} suitable for a {age}-month-old? What age range does it cover?",
  "My baby is {age} months and {w}kg — will the {sku} fit?",
  "From what age can I use the {sku}? Is it safe for newborns?",
  "Does the {sku} work for a preemie? My baby was born {n} weeks early.",
 ], 'ES': [
  "¿{sku} es adecuado para un bebé de {age} meses? ¿Qué rango de edad cubre?",
  "Mi bebé tiene {age} meses y {w}kg, ¿{sku} le queda?",
  "¿Desde qué edad puedo usar {sku}? ¿Es seguro para recién nacidos?",
  "¿{sku} sirve para un bebé prematuro? Mi bebé nació {n} semanas antes.",
 ], 'DE': [
  "Ist {sku} für ein {age} Monate altes Baby geeignet? Welchen Altersbereich deckt es ab?",
  "Mein Baby ist {age} Monate und {w}kg alt — passt {sku}?",
 ]},
'D3-2': {'EN': [
  "Does the {sku} run true to size? Should I size up for my {age}-month-old?",
  "What size {sku} should I get for a baby who weighs {w}kg?",
  "Is the {sku} size chart accurate? Reviews say it runs small.",
  "Which size of the {sku} fits a {w}kg baby best?",
 ], 'ES': [
  "¿{sku} talla normal? ¿Debo pedir una talla más para mi bebé de {age} meses?",
  "¿Qué talla de {sku} recomiendan para un bebé de {w}kg?",
  "¿La tabla de tallas de {sku} es precisa? Las reseñas dicen que queda pequeña.",
  "¿Qué talla de {sku} le queda mejor a un bebé de {w}kg?",
 ], 'DE': [
  "Fällt {sku} normal aus? Soll ich für mein {age} Monate altes Baby eine Nummer größer nehmen?",
  "Welche Größe von {sku} passt einem Baby mit {w}kg am besten?",
 ]},
'D3-3': {'EN': [
  "How do I assemble the {sku}? The instructions are only pictures.",
  "Can the {sku} be used in a car seat? How do I attach it?",
  "What settings does the {sku} have? I can't figure out the {n} modes.",
  "How often should I clean the {sku}? Is it dishwasher safe?",
 ], 'ES': [
  "¿Cómo se arma {sku}? Las instrucciones son solo dibujos.",
  "¿{sku} se puede usar en la silla de auto? ¿Cómo se fija?",
  "¿Qué modos tiene {sku}? No entiendo los {n} modos.",
  "¿Cada cuánto se limpia {sku}? ¿Se puede lavar en lavavajillas?",
 ], 'DE': [
  "Wie setze ich {sku} zusammen? Die Anleitung besteht nur aus Bildern.",
  "Kann man {sku} im Autositz verwenden? Wie wird er befestigt?",
 ]},
'D3-4': {'EN': [
  "Is the {sku} compatible with the Uppababy Vista stroller?",
  "Will the {sku} fit my {city}-brand stroller? What adapters do I need?",
  "Does the {sku} work with Britax car seats? I need the right adapter.",
  "What strollers is the {sku} compatible with? Is there an adapter list?",
 ], 'ES': [
  "¿{sku} es compatible con el cochecito Uppababy Vista?",
  "¿{sku} le queda a mi cochecito de {city}? ¿Qué adaptadores necesito?",
  "¿{sku} funciona con sillas de auto Britax? Necesito el adaptador correcto.",
  "¿Con qué cochecitos es compatible {sku}? ¿Hay una lista de adaptadores?",
 ], 'DE': [
  "Ist {sku} mit dem Uppababy Vista Kinderwagen kompatibel?",
  "Passt {sku} auf meinen {city}-Kinderwagen? Welche Adapter brauche ich?",
 ]},
# ---- D4 商品事实 ----
'D4-1': {'EN': [
  "What material is the {sku} made of? Is it organic cotton or synthetic?",
  "Does the {sku} contain fragrance or alcohol? My baby has sensitive skin.",
  "What's the ingredient list for {sku}? I need to check for parabens.",
  "Is the {sku} made from bamboo fabric? How does it feel compared to cotton?",
 ], 'ES': [
  "¿De qué material está hecho {sku}? ¿Algodón orgánico o sintético?",
  "¿{sku} contiene fragancia o alcohol? Mi bebé tiene piel sensible.",
  "¿Cuál es la lista de ingredientes de {sku}? Debo revisar si tiene parabenos.",
  "¿{sku} es de tela de bambú? ¿Cómo se siente comparado con el algodón?",
 ], 'DE': [
  "Aus welchem Material besteht {sku}? Bio-Baumwolle oder Synthetik?",
  "Enthält {sku} Duftstoffe oder Alkohol? Mein Baby hat empfindliche Haut.",
 ]},
'D4-2': {'EN': [
  "Does the {sku} have CE certification? Can you share the test report?",
  "What safety certifications does the {sku} carry? Is it ASTM F963 compliant?",
  "Is the {sku} certified for the EU market? I need the declaration of conformity.",
  "Does the {sku} meet EN 1888 standards? Please confirm before I buy.",
 ], 'ES': [
  "¿{sku} tiene certificación CE? ¿Pueden compartir el informe de pruebas?",
  "¿Qué certificaciones de seguridad tiene {sku}? ¿Cumple ASTM F963?",
  "¿{sku} está certificado para el mercado europeo? Necesito la declaración de conformidad.",
  "¿{sku} cumple la norma EN 1888? Confirmen antes de comprar.",
 ], 'DE': [
  "Hat {sku} eine CE-Zertifizierung? Können Sie den Prüfbericht teilen?",
  "Welche Sicherheitszertifizierungen hat {sku}? Ist es ASTM F963-konform?",
 ]},
'D4-3': {'EN': [
  "How should I wash the {sku}? Can it go in the dryer?",
  "What's the best way to clean the {sku} bottles? Do I need a sterilizer?",
  "How long does the {sku} last? Should I replace it every few months?",
  "Can I machine wash the {sku} crib sheets on hot? Will colors bleed?",
 ], 'ES': [
  "¿Cómo se lava {sku}? ¿Se puede meter a la secadora?",
  "¿Cuál es la mejor forma de limpiar los biberones {sku}? ¿Necesito esterilizador?",
  "¿Cuánto dura {sku}? ¿Debo cambiarlo cada pocos meses?",
  "¿Puedo lavar las sábanas de cuna {sku} a máquina en caliente? ¿Destiñen?",
 ], 'DE': [
  "Wie wasche ich {sku}? Kann es in den Trockner?",
  "Wie reinige ich die {sku}-Fläschchen am besten? Brauche ich einen Sterilisator?",
 ]},
'D4-4': {'EN': [
  "What are the exact dimensions of the {sku} folded? I need it for my carry-on.",
  "How much does the {sku} weigh? I'm checking airline baggage limits.",
  "What's the capacity of the {sku}? How many ml does it hold?",
  "What are the battery specs of the {sku}? How long does it last on one charge?",
 ], 'ES': [
  "¿Cuáles son las medidas exactas de {sku} plegado? Lo necesito para la maleta de mano.",
  "¿Cuánto pesa {sku}? Reviso los límites de equipaje de la aerolínea.",
  "¿Cuál es la capacidad de {sku}? ¿Cuántos ml contiene?",
  "¿Cuáles son las especificaciones de batería de {sku}? ¿Cuánto dura con una carga?",
 ], 'DE': [
  "Wie groß ist {sku} genau gefaltet? Ich brauche es für das Handgepäck.",
  "Wie viel wiegt {sku}? Ich prüfe die Gepäcklimits der Airline.",
 ]},
# ---- D5 安全健康 ----
'D5-1': {'EN': [
  "I'm worried about the {sku} safety — is the {n}-point harness secure enough?",
  "Can the {sku} tip over? My toddler keeps climbing on it.",
  "Are there small parts in the {sku} that could be a choking hazard?",
  "The {sku} feels flimsy compared to photos. Is it safe for daily use?",
 ], 'ES': [
  "Me preocupa la seguridad de {sku} — ¿el arnés de {n} puntos es suficiente?",
  "¿{sku} se puede volcar? Mi hijo mayor se sube todo el tiempo.",
  "¿{sku} tiene piezas pequeñas que puedan ser riesgo de atragantamiento?",
  "{sku} se siente endeble comparado con las fotos. ¿Es seguro para uso diario?",
 ], 'DE': [
  "Ich mache mir Sorgen um die Sicherheit von {sku} — ist der {n}-Punkt-Gurt sicher genug?",
  "Kann {sku} umkippen? Mein Kleinkind klettert ständig darauf.",
 ]},
'D5-2': {'EN': [
  "My baby broke out in a rash after using the {sku}. Could it be an allergy?",
  "Is the {sku} safe for babies with eczema? Any known allergens?",
  "My baby got red patches after wipes — does {sku} contain alcohol?",
  "Does the {sku} contain essential oils? My baby is very sensitive.",
 ], 'ES': [
  "Mi bebé tuvo sarpullido después de usar {sku}. ¿Podría ser alergia?",
  "¿{sku} es seguro para bebés con eccema? ¿Algún alérgeno conocido?",
  "Mi bebé tuvo manchas rojas tras las toallitas — ¿{sku} contiene alcohol?",
  "¿{sku} contiene aceites esenciales? Mi bebé es muy sensible.",
 ], 'DE': [
  "Mein Baby bekam einen Ausschlag nach der Benutzung von {sku}. Könnte das eine Allergie sein?",
  "Ist {sku} sicher für Babys mit Ekzem? Bekannte Allergene?",
 ]},
'D5-3': {'EN': [
  "I think there's a defect in my {sku} from order {order}. Who do I report it to?",
  "Has there been a recall on the {sku}? I want to check my batch number.",
  "The {sku} I bought seems to have the same issue others reported online.",
  "I want to report a safety issue with the {sku} — the buckle failed.",
 ], 'ES': [
  "Creo que hay un defecto en mi {sku} del pedido {order}. ¿A quién lo reporto?",
  "¿Ha habido una retirada de {sku}? Quiero revisar mi número de lote.",
  "El {sku} que compré parece tener el mismo problema que otros reportaron.",
  "Quiero reportar un problema de seguridad con {sku}, la hebilla falló.",
 ], 'DE': [
  "Ich glaube, mein {sku} aus Bestellung {order} hat einen Defekt. An wen melde ich das?",
  "Gab es einen Rückruf für {sku}? Ich möchte meine Chargennummer prüfen.",
 ]},
# ---- D6 交易促销 ----
'D6-1': {'EN': [
  "Do you have a discount code for the {sku}? I saw a promo on your site.",
  "Is there a coupon for first-time buyers? Planning a big {sku} order.",
  "Are there any bundle deals for diapers and wipes together?",
  "When is your next sale? I want to stock up on the {sku}.",
 ], 'ES': [
  "¿Tienen código de descuento para {sku}? Vi una promo en su página.",
  "¿Hay cupón para compradores nuevos? Voy a hacer un pedido grande de {sku}.",
  "¿Hay ofertas de paquete para pañales y toallitas juntas?",
  "¿Cuándo es su próxima oferta? Quiero abastecerme de {sku}.",
 ], 'DE': [
  "Haben Sie einen Rabattcode für {sku}? Ich habe eine Aktion auf Ihrer Seite gesehen.",
  "Gibt es einen Gutschein für Erstbesteller? Ich plane eine große {sku}-Bestellung.",
 ]},
'D6-2': {'EN': [
  "Can I cancel order {order}? I ordered the wrong {sku} size.",
  "I need to change the shipping address on order {order} — we moved.",
  "Can I add an item to order {order} before it ships?",
  "Please cancel my recent order — I found it cheaper elsewhere.",
 ], 'ES': [
  "¿Puedo cancelar el pedido {order}? Pedí la talla equivocada de {sku}.",
  "Necesito cambiar la dirección de envío del pedido {order}, nos mudamos.",
  "¿Puedo agregar un artículo al pedido {order} antes de que salga?",
  "Por favor cancelen mi pedido reciente, lo encontré más barato en otro lado.",
 ], 'DE': [
  "Kann ich Bestellung {order} stornieren? Ich habe die falsche {sku}-Größe bestellt.",
  "Ich muss die Lieferadresse von Bestellung {order} ändern — wir sind umgezogen.",
 ]},
'D6-3': {'EN': [
  "My payment for order {order} was declined but I see a pending charge. What now?",
  "I was charged twice for order {order}. Please refund the duplicate.",
  "The total charged for order {order} is higher than the listed price of {sku}.",
  "My card was charged but no order confirmation came through.",
 ], 'ES': [
  "Mi pago del pedido {order} fue rechazado pero veo un cargo pendiente. ¿Qué hago?",
  "Me cobraron dos veces por el pedido {order}. Devuelvan el duplicado.",
  "El total cobrado del pedido {order} es mayor que el precio de {sku}.",
  "Me cobraron en la tarjeta pero no llegó confirmación del pedido.",
 ], 'DE': [
  "Meine Zahlung für Bestellung {order} wurde abgelehnt, aber ich sehe eine ausstehende Abbuchung. Was nun?",
  "Mir wurde Bestellung {order} doppelt berechnet. Bitte erstatten Sie die Doppelbelastung.",
 ]},
'D6-4': {'EN': [
  "I saw the {sku} cheaper on Amazon. Can you match the price on order {order}?",
  "Why did the price of {sku} go up? It was {n}% less last month.",
  "Is there a student or military discount for the {sku}?",
  "Can I get a price adjustment if it drops within {n} days?",
 ], 'ES': [
  "Vi {sku} más barato en Amazon. ¿Pueden igualar el precio del pedido {order}?",
  "¿Por qué subió el precio de {sku}? Estaba {n}% menos el mes pasado.",
  "¿Hay descuento para estudiantes o militares para {sku}?",
  "¿Puedo obtener ajuste de precio si baja en {n} días?",
 ], 'DE': [
  "Ich habe {sku} auf Amazon günstiger gesehen. Können Sie den Preis von Bestellung {order} anpassen?",
  "Warum ist der Preis von {sku} gestiegen? Letzten Monat war er {n}% günstiger.",
 ]},
# ---- D7 账户合规 ----
'D7-1': {'EN': [
  "I can't log into my account — the reset password email never arrives.",
  "How do I merge two accounts? I have orders under both emails.",
  "My account was locked after several login attempts. How do I unlock it?",
  "Can I change the phone number on my account? The old one is disconnected.",
 ], 'ES': [
  "No puedo iniciar sesión en mi cuenta, el correo de restablecer contraseña nunca llega.",
  "¿Cómo uno dos cuentas? Tengo pedidos en ambos correos.",
  "Mi cuenta fue bloqueada tras varios intentos de inicio de sesión. ¿Cómo la desbloqueo?",
  "¿Puedo cambiar el número de teléfono de mi cuenta? El anterior está desconectado.",
 ], 'DE': [
  "Ich kann mich nicht in mein Konto einloggen — die Passwort-Reset-Mail kommt nie an.",
  "Wie führe ich zwei Konten zusammen? Ich habe Bestellungen unter beiden E-Mails.",
 ]},
'D7-2': {'EN': [
  "Do you share my personal data with third parties? GDPR question.",
  "I want to delete my account and all personal data. How do I do that?",
  "How do I unsubscribe from your marketing emails? I keep getting promos.",
  "What data do you store about me and my baby? Can I request a copy?",
 ], 'ES': [
  "¿Comparten mis datos personales con terceros? Pregunta sobre GDPR.",
  "Quiero eliminar mi cuenta y todos mis datos personales. ¿Cómo lo hago?",
  "¿Cómo me doy de baja de sus correos de marketing? Sigo recibiendo promos.",
  "¿Qué datos guardan sobre mí y mi bebé? ¿Puedo solicitar una copia?",
 ], 'DE': [
  "Teilen Sie meine persönlichen Daten mit Dritten? DSGVO-Frage.",
  "Ich möchte mein Konto und alle persönlichen Daten löschen. Wie geht das?",
 ]},
# ---- D8 内容互动 ----
'D8-1': {'EN': [
  "Just wanted to say the {sku} is amazing — my baby loves it! Thank you!",
  "Sharing photos of the {sku} we bought — best purchase this year!",
  "Love your products! The {sku} arrived perfectly packed. Great job team!",
  "Five stars for the {sku}. Already recommended to all my mom friends.",
 ], 'ES': [
  "Solo quería decir que {sku} es increíble, ¡a mi bebé le encanta! ¡Gracias!",
  "Les comparto fotos de {sku} que compramos, ¡la mejor compra del año!",
  "¡Me encantan sus productos! {sku} llegó perfectamente empacado. ¡Buen trabajo!",
  "Cinco estrellas para {sku}. Ya lo recomendé a todas mis amigas mamás.",
 ], 'DE': [
  "Ich wollte nur sagen, {sku} ist toll — mein Baby liebt es! Danke!",
  "Ich teile Fotos von {sku} — der beste Kauf dieses Jahr!",
 ]},
'D8-2': {'EN': [
  "Do you ship the {sku} to Canada? Planning to order next week.",
  "Are you planning to sell in Australia/EU? I can't find the {sku} locally.",
  "Do you deliver to {country}? I saw your ad but can't find shipping info.",
  "Will you launch on Mercado Libre US? I prefer buying there.",
 ], 'ES': [
  "¿Envían {sku} a Guatemala? Pienso hacer un pedido la próxima semana.",
  "¿Planean vender en Europa? No encuentro {sku} localmente.",
  "¿Entregan en {country}? Vi su anuncio pero no encuentro info de envío.",
  "¿Venderán en Mercado Libre US? Prefiero comprar ahí.",
 ], 'DE': [
  "Versenden Sie {sku} nach Österreich? Ich möchte nächste Woche bestellen.",
  "Planen Sie den Verkauf in der Schweiz? Ich finde {sku} lokal nicht.",
 ]},
'D8-3': {'EN': [
  "Hello?? I sent a message yesterday about order {order} and got no reply.",
  "Just checking in — any update on my inquiry?",
  "Hi there! Quick question about your brand story — love what you do!",
  "Bumping this — still waiting for an answer about {sku}.",
 ], 'ES': [
  "¿Hola? Envié un mensaje ayer sobre el pedido {order} y no obtuve respuesta.",
  "Solo consulto, ¿alguna novedad sobre mi consulta?",
  "¡Hola! Pregunta rápida sobre la historia de su marca, ¡me encanta lo que hacen!",
  "Subo esto de nuevo, sigo esperando respuesta sobre {sku}.",
 ], 'DE': [
  "Hallo?? Ich habe gestern eine Nachricht zu Bestellung {order} geschickt und keine Antwort erhalten.",
  "Kurze Nachfrage — gibt es Neuigkeiten zu meiner Anfrage?",
 ]},
# ---- N1 清关文件 ----
'N1-1': {'EN': [
  "My shipment from Mexico is stuck in customs. What documents do you provide — commercial invoice? MSDS?",
  "Customs in Germany is asking for the Certificate of Origin for my order. Can you send it?",
  "Do you provide the MSDS sheet for the {sku}? My freight forwarder needs it for import clearance.",
  "What import documents come with orders to {country}? I need the invoice and packing list for customs.",
  "The package was held by customs — they want proof of ingredients for the wipes. What can you provide?",
 ], 'ES': [
  "Mi envío desde México está detenido en aduana. ¿Qué documentos proporcionan — factura comercial? ¿MSDS?",
  "La aduana de Alemania pide el Certificado de Origen de mi pedido. ¿Pueden enviarlo?",
  "¿Proporcionan la ficha MSDS de {sku}? Mi agente de carga la necesita para el despacho.",
  "¿Qué documentos de importación acompañan los pedidos a {country}? Necesito factura y lista de empaque.",
  "La aduana retuvo mi paquete, piden prueba de ingredientes de las toallitas. ¿Qué pueden dar?",
 ], 'DE': [
  "Meine Sendung aus Mexiko wird vom Zoll zurückgehalten. Welche Dokumente stellen Sie bereit — Handelsrechnung? MSDS?",
  "Der Zoll in Deutschland verlangt das Ursprungszeugnis für meine Bestellung. Können Sie es schicken?",
 ]},
# ---- N2 医疗备案认证 ----
'N2-1': {'EN': [
  "Is the {sku} a Class II medical device? What's your China NMPA filing number?",
  "I need the FDA 510(k) clearance for the forehead thermometer — my clinic requires it.",
  "Does the {sku} thermometer have CE certification as a medical device? Can you share the certificate?",
  "What accuracy certification does the {sku} have? I need ±0.2°C documentation for my hospital.",
  "Can you provide the 二类医疗器械备案凭证 for the thermometer? My distributor asked for it.",
 ], 'ES': [
  "¿{sku} es un dispositivo médico clase II? ¿Cuál es su número de registro NMPA de China?",
  "Necesito la autorización FDA 510(k) del termómetro de frente — mi clínica la exige.",
  "¿{sku} termómetro tiene certificación CE como dispositivo médico? ¿Pueden compartir el certificado?",
  "¿Qué certificación de precisión tiene {sku}? Necesito documentación de ±0.2°C para mi hospital.",
 ], 'DE': [
  "Ist {sku} ein Medizinprodukt der Klasse II? Wie lautet Ihre chinesische NMPA-Registrierungsnummer?",
  "Ich brauche die FDA-510(k)-Freigabe für das Stirnthermometer — meine Klinik verlangt sie.",
 ]},
}

# ============ 无效工单文本（40条） ============
INVALID_POOL = {
 'SYS': [
  "Your order {order} has been delivered. Signature: J. Smith. Thank you for shopping with us!",
  "Shipping update: your package is out for delivery today. Track at {tn}.",
  "Payment successful — your order {order} total of ${amt} was charged.",
  "Your refund of ${amt} has been issued to your original payment method.",
  "Delivery attempt failed for order {order}. New delivery date: {date}.",
  "Your order {order} has shipped! Estimated delivery {eta}.",
  "Package ready for pickup at the carrier facility. Order {order}.",
  "Your return label for order {order} has been emailed to you.",
  "Order {order} confirmed. We'll notify you when it ships.",
  "Your subscription renewal for {sku} was processed successfully.",
  "Shipment notification: {sku} is on its way via {carrier}.",
  "Your package will arrive between {date} and {date2}. Order {order}.",
  "Delivery photo available for order {order}. View in your account.",
  "Your review reward of 50 points has been credited to your account.",
 ],
 'AUTO': [
  "This is an automated response. Your inquiry has been received and ticket #{tnum} created. We will reply within 24 hours.",
  "Thank you for contacting us. This mailbox is not monitored — please use the contact form.",
  "Auto-reply: our team is offline. Leave a message and we'll get back to you.",
  "We've received your message. For faster help, please include your order number.",
  "This conversation has been transferred to a specialist. Please hold.",
  "Your chat with agent M. has ended. Rate your experience: [link]",
  "Reminder: your ticket #{tnum} is still open. Reply to keep it active.",
  "Your message was flagged as spam and moved to quarantine. Contact support if this is a mistake.",
  "You are receiving this because you subscribed to shipping notifications.",
  "Case #{tnum} updated: status changed to 'pending customer reply'.",
 ],
 'EMPTY': [
  "", " ", "???", "👍", "🙏", "hello??", "test", ".", "!", "…",
  "asdfgh", "ok", "thanks", "hi", "?", "…", "lol", "👍👍", "🙏🙏", "123",
 ],
 'SPAM': [
  "Buy cheap followers and likes — 50% off this week only! Visit our site now.",
  "Congratulations! You've won a $500 gift card. Click here to claim your prize.",
  "We offer SEO services for Amazon sellers. Guaranteed page 1 rankings. Free audit.",
  "Hello, I'm a student doing research on baby products. Can you fill out my survey for $10?",
  "Get rich quick with dropshipping! Join our mastermind group — only $299/month.",
  "Your account will be suspended unless you verify your password immediately: bit.ly/verify-now",
  "Wholesale baby products direct from factory — MOQ 10 pieces, best prices guaranteed.",
  "I can help you optimize your Amazon listing. Guaranteed sales increase. DM me.",
 ],
}
INVALID_N = {'SYS':14,'AUTO':10,'EMPTY':8,'SPAM':8}
assert sum(INVALID_N.values())==40

# ============ 次意图附加句（混合工单用，仅追加低优先级诉求） ============
SECONDARY = {
 'D1': {'EN':[" By the way, when will it arrive?"," Also, is there a discount if I order two?"],
        'ES':[" Por cierto, ¿cuándo llega?"," Además, ¿hay descuento por dos unidades?"],
        'DE':[" Übrigens, wann kommt es an?"," Außerdem, gibt es Rabatt ab zwei Stück?"]},
 'D2': {'EN':[" And how long does the refund take?"," Btw can I exchange instead?"],
        'ES':[" ¿Y cuánto tarda el reembolso?"," ¿Puedo cambiar en vez de devolver?"],
        'DE':[" Und wie lange dauert die Erstattung?"," Kann ich stattdessen umtauschen?"]},
 'D3': {'EN':[" Does it run true to size?"," What age is it for?"],
        'ES':[" ¿Talla normal?"," ¿Para qué edad es?"],
        'DE':[" Fällt es normal aus?"," Für welches Alter ist es?"]},
 'D4': {'EN':[" Is it machine washable?"," What material is it made of?"],
        'ES':[" ¿Se lava a máquina?"," ¿De qué material es?"],
        'DE':[" Ist es maschinenwaschbar?"," Aus welchem Material ist es?"]},
 'D6': {'EN':[" Do you have a promo code?"," When is the next sale?"],
        'ES':[" ¿Tienen cupón?"," ¿Cuándo es la próxima oferta?"],
        'DE':[" Haben Sie einen Gutscheincode?"," Wann ist der nächste Sale?"]},
 'D7': {'EN':[" I also can't log into my account."," And how do I update my email?"],
        'ES':[" Tampoco puedo entrar a mi cuenta."," ¿Cómo actualizo mi correo?"],
        'DE':[" Außerdem kann ich mich nicht einloggen."," Wie ändere ich meine E-Mail?"]},
 'D8': {'EN':[" Do you ship to my country?"," Thanks for the great products!"],
        'ES':[" ¿Envían a mi país?"," ¡Gracias por los grandes productos!"],
        'DE':[" Versenden Sie in mein Land?"," Danke für die tollen Produkte!"]},
}

# ============ 生成工单 ============
DAYS = [date(2025,10,1)+timedelta(days=i) for i in range(31)]
# 日期权重：双11预热前递增
day_w = [1.0+0.55*(i/30) for i in range(31)]
CHS = list(W.CHANNELS.keys()); CHW=[W.CH_WEIGHT[c] for c in CHS]
SKU_KEYS=list(W.SKU_POP.keys()); SKU_W=[W.SKU_POP[k] for k in SKU_KEYS]

cluster_pool = []
for cl,k in TARGET.items():
    cluster_pool += [cl]*k
r.shuffle(cluster_pool)

ORDERS,_ = W.load_world(300)
linkable=[o for o in ORDERS if o['status']!='已取消']
used_o=set()

def pick_lang(ch):
    if W.CHANNELS[ch]['lang']=='ES': return 'ES'
    if ch=='AMZ-DE' and r.random()<0.22: return 'DE'
    if ch=='SF-EU' and r.random()<0.12: return 'DE'
    return 'EN'

# SKU候选池：按簇收敛，避免"湿巾电机坏了"式违和（真实噪声仅少量）
SKU_POOL = {
 'D4-1': ['NB-DB01','NB-DB02','NB-Pull','FW-80','BS-300','CM-50','BF-150','BF-250','PT-03'],
 'D4-2': ['CS-200','BB-1000','BB-1100','MB-300','TP-02','BS-300','CM-90','TK-100','SW-60'],
 'D4-3': ['BS-4P','CM-90','MP-60','BS-300','CM-Winter','SW-01','BB-Rain','TK-100','BF-150','BF-250'],
 'D4-4': ['BB-1000','BB-1100','CS-200','MB-300','CM-90','FM-02','PT-03','TP-02','SC-250','NB-DB01'],
 'D3-4': ['BB-Rain','MB-300','HT-01','CS-200','BB-1000','BB-1100','MP-60','SW-01'],
 'D5-1': ['BB-1000','BB-1100','CS-200','MB-300','HT-01','NP-01','CM-90','SW-60','TK-100','FM-02'],
 'D5-2': ['BS-300','CM-50','FW-80','NB-DB01','NB-DB02','NB-Pull','BS-4P','CM-Winter','MP-60'],
 'D5-3': ['BB-1000','BB-1100','CS-200','MB-300','FM-02','CM-90','TP-02','PT-03','TK-100','SW-60'],
 'D2-4': ['BB-1000','BB-1100','CS-200','MB-300','FM-02','CM-90','TP-02','PT-03','TK-100','SW-60','BF-150','BF-250'],
 'N2-1': ['TP-02','TP-02','TP-02','BS-300','BS-300','CM-50'],
}
CARRIERS_ALL=['UPS','FedEx','USPS','DHL','DPD','GLS','Yanwen','Estafeta']

def ctx_for(sku, order=None, ch=None):
    # 订单号/物流单号/ETA：有关联订单用真实值，否则生成渠道格式的合理值（客户常粘贴单号）
    if order:
        ono=order['order_no']; tn=order['tn'] or W.tracking_no(r.choice(CARRIERS_ALL), r)
        eta=order['eta'] or str(date(2025,11,2)+timedelta(days=r.randint(3,12)))
    else:
        ono=W.order_no(ch,r) if ch else '112-'+str(r.randint(1000000,9999999))+'-'+str(r.randint(1000000,9999999))
        tn=W.tracking_no(r.choice(CARRIERS_ALL), r)
        eta=str(date(2025,11,2)+timedelta(days=r.randint(3,12)))
    return dict(
        sku=(SKU_EN.get(sku) or 'item'), sku_es=(SKU_ES.get(sku) or 'producto'),
        sku_de=('Produkt' if sku is None else (SKU_EN.get(sku) or 'Produkt')),
        order=ono, eta=eta, tn=tn,
        date=(date(2025,10,31)-timedelta(days=r.randint(1,15))).isoformat(),
        n=r.randint(3,9), city=r.choice(['UppaBaby','Britax','Bugaboo','Cybex','Joolz','Silver Cross']),
        country=r.choice(['Germany','France','Spain','Australia','Canada','the US','Italy','the UK','the Netherlands','Belgium']),
        age=r.choice([1,2,3,4,5,6,8,9,10,11,12,15,18,24]),
        w=r.choice([4,5,6,7,8,9,10,11,12]),
        carrier=r.choice(CARRIERS_ALL))

def render(tpl, lang, c):
    t = tpl.replace('{sku}', c['sku_es'] if lang=='ES' else (c['sku_de'] if lang=='DE' else c['sku']))
    for k,v in c.items():
        if k in ('sku','sku_es'): continue
        t=t.replace('{'+k+'}', str(v))
    return t

# 混合工单：48条，主导意图不翻转（只追加低优先级簇的次诉求）
# 候选=非N1/N2且非D8（D8优先级最低，无更低优先级组可追加）
mixed_cand=[i for i,cl in enumerate(cluster_pool) if not cl.startswith('N') and CLUSTERS[cl][0]!='D8']
mixed_idx=set(r.sample(mixed_cand,48))

VALID=[]
for i,cl in enumerate(cluster_pool):
    # N1清关文件咨询集中于跨境渠道（ML-MX/AMZ-DE/SF-EU）
    if cl=='N1-1':
        ch=r.choices(['ML-MX','AMZ-DE','SF-EU','AMZ-UK','TT-UK'],weights=[45,25,15,10,5])[0]
    else:
        ch=r.choices(CHS,weights=CHW)[0]
    lang=pick_lang(ch)
    g1=CLUSTERS[cl][0]
    # SKU：簇级候选池优先，否则按组概率
    pool=SKU_POOL.get(cl) or SKU_POOL.get(g1)
    if pool:
        sku=r.choice(pool) if r.random()<0.85 else None
    else:
        sku_p = 0.8 if g1 in ('D3','D4','D8','N1','N2') else (0.55 if g1 in ('D1','D2','D5') else 0.35)
        sku = r.choices(SKU_KEYS,weights=SKU_W)[0] if r.random()<sku_p else None
    # 订单链接：35%
    order=None
    if r.random()<0.35 and linkable:
        for _ in range(30):
            o=r.choice(linkable)
            if o['idx'] not in used_o and o['ch']==ch:
                order=o; used_o.add(o['idx']); break
    c=ctx_for(sku, order, ch)
    tpls=T[cl].get(lang) or T[cl]['EN']
    text=render(r.choice(tpls), lang, c)
    intent2=None
    if i in mixed_idx:
        # 选一个优先级更低的组做次诉求
        lower=[g for g in GROUP_ORDER if PRI[g]>PRI[g1] and g not in ('N1','N2')]
        g2=r.choice(lower)
        sec_pool=SECONDARY.get(g2,{}).get(lang) or SECONDARY[g2]['EN']
        text+=r.choice(sec_pool)
        intent2=g2
    d=r.choices(DAYS,weights=day_w)[0]
    dt=f'{d.isoformat()} {r.randint(8,22):02d}:{r.randint(0,59):02d}'
    # 手工标签：仅覆盖现行8类；N1/N2在标签库中无对应项，坐席只能就近误标
    if g1=='N1': base_tag='D1'
    elif g1=='N2': base_tag=r.choice(['D4','D5','D4'])
    else: base_tag=g1
    tag_ok = r.random()<0.85
    covered=list(GROUP_ORDER[:8])
    tag_code = base_tag if tag_ok else r.choice([x for x in covered if x!=base_tag])
    tag = GROUP_NAME[tag_code]
    turns=r.randint(1,6); solved=r.random()<0.82; csat=r.choice([1,2,3,4,5,'']) if solved else r.choice([1,2,''])
    VALID.append(dict(cl=cl,g1=g1,intent2=intent2,ch=ch,lang=lang,sku=sku,order=order,
                      text=text,dt=dt,tag=tag,turns=turns,solved=solved,csat=csat))

# ============ 无效工单 40 条 ============
INVALID=[]
for typ,k in INVALID_N.items():
    pool=INVALID_POOL[typ]
    for j in range(k):
        tpl=r.choice(pool)
        text=tpl
        for _ in range(6):
            text=text.replace('{order}', r.choice(['','my order','order 112-1234567-1234567']))
            text=text.replace('{tn}', r.choice(['','1Z999AA10123456784']))
            text=text.replace('{amt}', str(r.randint(10,200)))
            text=text.replace('{date}', (date(2025,10,31)-timedelta(days=r.randint(1,10))).isoformat())
            text=text.replace('{eta}', (date(2025,11,5)+timedelta(days=r.randint(0,5))).isoformat())
            text=text.replace('{date2}', (date(2025,11,8)+timedelta(days=r.randint(0,4))).isoformat())
            text=text.replace('{sku}', r.choice(list(SKU_EN.values())))
            text=text.replace('{carrier}', r.choice(['UPS','FedEx','DHL','Yanwen']))
            text=text.replace('{tnum}', str(r.randint(10000,99999)))
        ch=r.choices(CHS,weights=CHW)[0]
        lang='EN'
        d=r.choices(DAYS,weights=day_w)[0]
        dt=f'{d.isoformat()} {r.randint(8,22):02d}:{r.randint(0,59):02d}'
        INVALID.append(dict(typ=typ,ch=ch,lang=lang,text=text,dt=dt,
                            tag=r.choice(['系统通知','未分类','其他','']),turns=0,solved='',csat=''))

# ============ 合并排序 ============
ALL=[]
for i,v in enumerate(VALID):
    ALL.append(dict(kind='valid',idx=i,**v))
for j,v in enumerate(INVALID):
    ALL.append(dict(kind='invalid',idx=j,**v))
ALL.sort(key=lambda x: x['dt'])
for i,a in enumerate(ALL):
    a['no']=f'CS-2025-10-{i+1:05d}'

# ============ 统计（golden 真值） ============
g_cnt=Counter(); c_cnt=Counter(); g2_cnt=Counter()
ch_g=defaultdict(Counter); sku_g=defaultdict(Counter); lang_cnt=Counter()
mixed=0
for a in ALL:
    if a['kind']!='valid': continue
    g_cnt[a['g1']]+=1; c_cnt[a['cl']]+=1; ch_g[a['ch']][a['g1']]+=1; lang_cnt[a['lang']]+=1
    if a['sku']: sku_g[a['g1']][a['sku']]+=1
    if a['intent2']: mixed+=1
inv_cnt=Counter(a['typ'] for a in ALL if a['kind']=='invalid')
N_VALID=len(VALID); N_ALL=len(ALL)
print('valid',N_VALID,'invalid',len(INVALID),'total',N_ALL,'mixed',mixed)
print('groups',dict(g_cnt)); print('invalid',dict(inv_cnt))

# ============ 附件01 工单明细 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='工单明细'
hdr=['工单号','接收时间','渠道','国家/站点','语言','客服手工标签','涉及SKU','会话轮数','是否已解决','CSAT评分','原文摘要']
rows=[]
for a in ALL:
    ch_name=W.CHANNELS[a['ch']]['name'] if a['ch'] in W.CHANNELS else a['ch']
    rows.append([a['no'],a['dt'],ch_name,W.CHANNELS[a['ch']]['country'] if a['ch'] in W.CHANNELS else '',
                 a['lang'],a['tag'],a.get('sku') or '',a['turns'],a['solved'],a['csat'],a['text']])
W.style_sheet(ws,hdr,rows,[15,17,16,9,7,14,10,9,10,9,90],
 '棉朵BloomBaby · 附件01 客服工单明细（2025-10-01~10-31全月，客服系统导出，共%d条）'%N_ALL,
 notes=['口径说明：①"原文摘要"为客户首条消息截断至200字符，买家后续回复不在本表；②"客服手工标签"为坐席完结时手工选择的一级分类，仅作参考、允许存在误标，意图判定以原文为准（见附件03 R9）；③"涉及SKU"为商品中心按文本识别的SKU编码，可为空；④"是否已解决/CSAT"为工单完结字段，空值表示未完结或未评价；⑤本表含系统通知、自动应答、空文本、广告等非客户咨询记录，需按附件03 R1判定有效性；⑥语言：EN=英语、ES=西班牙语（ML-MX站）、DE=德语（AMZ-DE/SF-EU少量）。'])
wb.save(os.path.join(ATT,'附件01_客服工单明细_202510.xlsx'))

# ============ 附件02 现行意图标签库 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='现行意图标签库'
hdr=['一级意图编码','一级意图名称','二级意图编码','二级意图名称','定义','当前覆盖说明']
rows=[]
defs={
 'D1-1':'已下单订单的送达时效、预计送达日期、能否加急','D1-2':'物流单号/轨迹查询、签收确认、派送状态',
 'D1-3':'包裹延误、丢件、破损在途、派送失败','D1-4':'发货仓位置、FBA/自发货、配送方式与包装',
 'D2-1':'退货条件、退货流程、退货地址与运费','D2-2':'退款到账时效、退款金额异议、部分退款',
 'D2-3':'换货申请、尺码更换、颜色更换','D2-4':'质保期、保修范围、过保处理',
 'D3-1':'适用月龄/体重/身高、从出生可用否','D3-2':'尺码对照表、偏大偏小、换码建议',
 'D3-3':'组装、使用步骤、清洁、功能操作','D3-4':'与婴儿车/汽车座椅/配件兼容性',
 'D4-1':'面料材质、成分表、是否含香料/酒精','D4-2':'CE/ASTM/ECE等认证标识、检测报告',
 'D4-3':'洗涤方式、水温、烘干、寿命','D4-4':'尺寸、容量、重量、续航等参数',
 'D5-1':'使用安全隐患、小零件、稳定性担忧','D5-2':'过敏反应、敏感肌、红疹、刺激',
 'D5-3':'产品缺陷反馈、召回咨询、批次问题','D6-1':'优惠券、折扣码、满减、组合优惠',
 'D6-2':'订单修改、取消、地址变更、加购','D6-3':'支付失败、重复扣款、扣款金额异议',
 'D6-4':'价格异议、比价、降价补差','D7-1':'登录失败、密码重置、账号合并',
 'D7-2':'个人数据、GDPR、账号删除、营销邮件','D8-1':'好评、晒图、使用反馈、表扬',
 'D8-2':'是否配送到某国家/地区、跨境范围','D8-3':'催单无实质内容、打招呼、无关闲聊'}
covered_note={'D1':'10月工单高频域，知识条目覆盖率约82%','D2':'高频域，覆盖率约78%','D3':'中高频，覆盖率约75%',
 'D4':'中频，覆盖率约70%','D5':'低频但高风险，覆盖率约65%','D6':'高频，覆盖率约80%',
 'D7':'低频，覆盖率约60%','D8':'低价值域，原则上不建知识条目'}
for cl in CLUSTERS:
    g1,gname,clname,df=CLUSTERS[cl]
    if g1 in ('N1','N2'): continue
    rows.append([g1,gname,cl,gname+'-'+cl.split('-')[1]+' '+clname,df,covered_note[g1]])
W.style_sheet(ws,hdr,rows,[12,12,10,26,52,26],
 '棉朵BloomBaby · 附件02 现行客服意图标签库（客服知识库 v2025.06 版，共8个一级意图/28个二级意图）',
 notes=['口径说明：①本表为现行客服知识库的意图标签全集，2025-06版上线；②意图提炼若发现标签库未覆盖的成规模主题簇，按附件03 R3判定为候选新意图；③"当前覆盖说明"为知识运营2025-09评估的条目覆盖率估计，仅供参考。'])
ws2=wb.create_sheet('使用说明')
W.style_sheet(ws2,['项目','说明'],[
 ['版本','客服知识库意图标签库 v2025.06（2025-06-15发布）'],
 ['用途','客服工单打标、知识条目归属、意图统计口径'],
 ['维护','知识运营团队；新增意图须经知识委员会评审'],
 ['与本次任务关系','本次10月工单提炼需对照本表识别未覆盖主题；若某簇主题不在本表任何一级/二级定义内且规模达标，按附件03 R3列为新意图候选'],
 ['已知缺口','2025-09评估提示：清关文件类咨询与医疗器械备案类咨询在10月ML-MX/AMZ-DE工单中开始出现，但标签库尚无对应意图'],
], [16,100],'棉朵BloomBaby · 附件02 标签库使用说明',notes=['口径说明：本页为标签库背景说明，不含判定规则；判定规则以附件03为准。'])
wb.save(os.path.join(ATT,'附件02_现行意图标签库.xlsx'))

# ============ 附件03 意图提炼规则 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='提炼规则'
hdr=['规则编号','规则名称','规则内容']
rows=[
 ['R1','有效工单判定','有效工单=客户真实咨询。以下4类记为无效工单不计入意图统计：①系统自动通知（物流状态/支付成功/退款到账等系统消息）；②自动应答与机器人回复（含"automated response""auto-reply""ticket created"等）；③空文本/纯表情/乱码/测试文本；④广告、调查、钓鱼、无关推销。无效工单须在报告中按类型给出计数。'],
 ['R2','主导意图判定','每条有效工单判定一个主导意图（=所属二级意图簇的一级意图）。含两个及以上独立诉求时，主导意图按优先级取最高者：D5安全健康 > N2医疗备案认证 > D2售后权益 > D1物流履约 > N1清关文件 > D3商品适配 > D4商品事实 > D6交易促销 > D7账户合规 > D8内容互动。次要诉求不改变主导意图归属，但须在报告中统计混合诉求工单数。'],
 ['R3','新意图判定','若某主题簇的有效工单数≥10条且占有效工单总数≥1.5%，且其主题不被附件02现行标签库任何一级/二级意图定义覆盖，则列为"新意图候选"，须给出簇规模、占比、典型原文证据与建议命名。'],
 ['R4','二级归并','同一二级意图定义覆盖的不同表述归并为同一簇；表述差异但诉求实质相同的归并；不得为凑数拆分同义表述。'],
 ['R5','占比口径','所有占比=该意图有效工单数÷有效工单总数（不含无效工单）。同时给出占全部工单（含无效）的比例供参考。'],
 ['R6','渠道交叉口径','渠道×意图交叉按工单自身渠道统计；同一客户跨渠道咨询分别计数。'],
 ['R7','SKU关联','每个一级意图给出其工单中"涉及SKU"列出现频次最高的SKU（并列时取SKU编码字典序小者）。'],
 ['R8','交付结构','《2025-10客户问题意图提炼报告》须含：①有效性判定汇总；②一级意图总览；③二级意图明细；④新意图识别；⑤渠道×一级意图交叉；⑥口径与规则对照。'],
 ['R9','手工标签口径','"客服手工标签"仅为坐席参考，允许误标；意图判定以原文为准。报告须说明标签与判定结果的不一致情况（抽样说明即可）。'],
 ['R10','时间窗','统计窗口=2025-10-01~10-31全部工单；不含11月数据。'],
]
W.style_sheet(ws,hdr,rows,[10,18,110],
 '棉朵BloomBaby · 附件03 客服工单意图提炼规则与口径（2025-11-01版，知识运营部发布）',
 notes=['口径说明：①本表为意图提炼的唯一判定依据，与附件02标签库、附件04渠道口径配合使用；②规则中"有效工单""主导意图""新意图候选"定义均以上表为准。'])
wb.save(os.path.join(ATT,'附件03_意图提炼规则.xlsx'))

# ============ 附件04 渠道与大促口径 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='渠道与大促口径'
rows=[
 ['渠道','站点','语言','10月工单占比参考','客服SLA','双11备注'],
 ['Amazon US','US','EN','约22%','首响<12h','大促冻结期订单激增，物流类咨询预计+40%'],
 ['Amazon DE','DE','EN/DE','约12%','首响<12h','欧盟VAT与清关文件咨询高发'],
 ['Amazon UK','UK','EN','约8%','首响<12h','脱欧后清关文件要求提高'],
 ['TikTok Shop US','US','EN','约15%','首响<8h','直播带货咨询碎片化，混合诉求比例高'],
 ['TikTok Shop UK','UK','EN','约8%','首响<8h','同上'],
 ['Mercado Libre MX','MX','ES','约10%','首响<8h','西语站；清关/进口文件与物流延误咨询集中'],
 ['独立站US(Shopify)','US','EN','约12%','首响<12h','自营渠道，退款政策解释需求高'],
 ['独立站EU(Shopify)','EU','EN/DE','约8%','首响<12h','多国配送，清关与配送范围咨询高发'],
]
W.style_sheet(ws,['渠道','站点','语言','10月工单占比参考','客服SLA','双11备注'],rows[1:],[18,8,9,15,11,44],
 '棉朵BloomBaby · 附件04 渠道与大促口径（2025-11-01版）',
 notes=['口径说明：①"10月工单占比参考"为知识运营9月预估，仅供渠道权重参考，不作为本次统计分母；②本次提炼的渠道分布以附件01实际工单为准；③双11大促期2025-11-08~11-21，预热期10-20起，客服排班与知识更新须在11-07前完成首轮覆盖。'])
ws2=wb.create_sheet('大促日历')
W.style_sheet(ws2,['活动','起','止','客服影响'],[
 ['双11预热','2025-10-20','2025-11-07','咨询量环比+25%，新意图需在本期沉淀'],
 ['双11大促','2025-11-08','2025-11-21','咨询量环比+60%，物流/退款/促销三类高峰'],
 ['黑五','2025-11-28','2025-12-02','欧美站促销高峰'],
 ['圣诞季','2025-12-15','2025-12-25','玩具/套装类咨询上升'],
], [12,12,12,52],'棉朵BloomBaby · 附件04 大促日历',notes=['口径说明：本表为客服资源规划背景，意图提炼统计仅含10月数据。'])
wb.save(os.path.join(ATT,'附件04_渠道与大促口径.xlsx'))

# ============ 交付物 ============
wb=openpyxl.Workbook()
# S1 有效性判定汇总
ws=wb.active; ws.title='有效性判定汇总'
rows=[['指标','数值','说明'],
 ['导出工单总数',N_ALL,'附件01全部工单'],
 ['有效工单数',N_VALID,'占全部工单 %.2f%%'%(N_VALID/N_ALL*100)],
 ['无效工单数',len(INVALID),'占全部工单 %.2f%%'%(len(INVALID)/N_ALL*100)],
 ['其中：系统自动通知',inv_cnt['SYS'],'物流/支付/退款等系统消息'],
 ['其中：自动应答与机器人',inv_cnt['AUTO'],'auto-reply/工单创建回执等'],
 ['其中：空文本/纯表情/测试',inv_cnt['EMPTY'],'含空串、???、emoji、test等'],
 ['其中：广告与无关内容',inv_cnt['SPAM'],'推销/调查/钓鱼/SEO服务'],
 ['意图统计分母',N_VALID,'全部占比以有效工单数为分母（R5）']]
W.style_sheet(ws,['指标','数值','说明'],rows[1:],[30,12,70],
 '2025-10客户问题意图提炼 · 有效性判定汇总（R1/R5口径）',
 notes=['口径说明：无效工单4类定义见附件03 R1；占比分母=有效工单数，不含无效工单。'])
# S2 一级意图总览
ws=wb.create_sheet('一级意图总览')
gsum=sorted([(g,g_cnt[g]) for g in GROUP_ORDER],key=lambda x:-x[1])
rows=[['一级意图编码','一级意图名称','是否现行标签库覆盖','有效工单数','占有效工单%','占全部工单%','Top二级意图簇','Top二级工单数']]
for g,n in gsum:
    top=sorted([(c,c_cnt[c]) for c in c_cnt if CLUSTERS[c][0]==g],key=lambda x:-x[1])[0]
    rows.append([g,GROUP_NAME[g],'是' if g in COVERED else '否（新意图候选）',n,
                 round(n/N_VALID*100,2),round(n/N_ALL*100,2),top[0]+' '+CLUSTERS[top[0]][2],top[1]])
rows.append(['合计','—','—',N_VALID,100.0,round(N_VALID/N_ALL*100,2),'—','—'])
W.style_sheet(ws,rows[0],rows[1:],[12,14,16,12,13,13,26,12],
 '一级意图总览（分母=有效工单%d条）'%N_VALID,
 notes=['口径说明：占比按R5以有效工单为分母；"是否现行标签库覆盖"对照附件02。'])
# S3 二级意图明细
ws=wb.create_sheet('二级意图明细')
rows=[['二级意图编码','所属一级','二级意图名称','定义','有效工单数','占有效工单%','Top SKU','Top SKU工单数']]
for cl in sorted(c_cnt,key=lambda c:(GROUP_ORDER.index(CLUSTERS[c][0]),c)):
    g1=CLUSTERS[cl][0]
    top=sku_g[g1].most_common(1)
    top_sku,top_n=(top[0][0],top[0][1]) if top else ('—',0)
    # 并列取字典序小者
    mx=sku_g[g1].most_common()
    if len(mx)>1 and mx[0][1]==mx[1][1]:
        cand=[s for s,n in sku_g[g1].items() if n==mx[0][1]]
        top_sku=sorted(cand)[0]; top_n=mx[0][1]
    rows.append([cl,g1,CLUSTERS[cl][2],CLUSTERS[cl][3],c_cnt[cl],round(c_cnt[cl]/N_VALID*100,2),top_sku,top_n])
W.style_sheet(ws,rows[0],rows[1:],[12,8,18,44,12,13,10,13],
 '二级意图明细（30个簇，R4归并口径）',
 notes=['口径说明：Top SKU按R7取该一级意图工单中出现频次最高的SKU；并列取编码字典序小者。'])
# S4 新意图识别
ws=wb.create_sheet('新意图识别')
rows=[['候选意图','建议命名','所属建议一级','簇规模','占有效工单%','是否达R3阈值','典型原文证据','现行库对应']]
for g in ('N1','N2'):
    cls=[c for c in c_cnt if CLUSTERS[c][0]==g]
    n=sum(c_cnt[c] for c in cls)
    samples=[a['text'][:80] for a in ALL if a['kind']=='valid' and a['g1']==g][:3]
    rows.append([g,GROUP_NAME[g],GROUP_NAME[g],n,round(n/N_VALID*100,2),'是（≥10条且≥1.5%）',' / '.join(samples),'无对应一级/二级定义'])
W.style_sheet(ws,rows[0],rows[1:],[10,20,20,10,13,18,80,20],
 '新意图候选识别（R3判定）',
 notes=['口径说明：R3阈值=簇规模≥10条且占有效工单≥1.5%；N1/N2主题不被附件02任何意图定义覆盖。'])
# S5 渠道×一级交叉
ws=wb.create_sheet('渠道×一级意图交叉')
chans=sorted(set(a['ch'] for a in ALL if a['kind']=='valid'))
hdr=['渠道']+[GROUP_NAME[g] for g in GROUP_ORDER]+['合计']
rows=[hdr]
for ch in chans:
    row=[W.CHANNELS[ch]['name']]
    tot=0
    for g in GROUP_ORDER:
        n=ch_g[ch][g]; row.append(n); tot+=n
    row.append(tot); rows.append(row)
W.style_sheet(ws,rows[0],rows[1:],[20]+[12]*10+[8],
 '渠道×一级意图交叉（有效工单，R6口径）',
 notes=['口径说明：按工单自身渠道统计；合计=该渠道有效工单数。'])
# S6 口径与规则对照
ws=wb.create_sheet('口径与规则对照')
rows=[['项目','说明'],
 ['统计窗口','2025-10-01~10-31（R10）'],
 ['有效工单判定','R1四类无效：系统通知/自动应答/空文本/广告'],
 ['主导意图规则','R2优先级 D5>N2>D2>D1>N1>D3>D4>D6>D7>D8'],
 ['混合诉求工单数',mixed,'含两个及以上独立诉求；主导意图按R2取最高优先级'],
 ['占比分母','有效工单数%d（R5）'%N_VALID],
 ['新意图阈值','R3：≥10条且≥1.5%'],
 ['手工标签噪声','坐席手工标签与原文判定存在不一致（约15%标签为误标），判定以原文为准（R9）'],
 ['语言分布','EN %d / ES %d / DE %d'%(lang_cnt['EN'],lang_cnt['ES'],lang_cnt['DE'])]]
W.style_sheet(ws,['项目','说明'],rows[1:],[22,110],'口径与规则对照（R1~R10）')
wb.save(os.path.join(DEL,'2025-10客户问题意图提炼报告.xlsx'))

# ============ derived.json ============
derived={
 'n_all':N_ALL,'n_valid':N_VALID,'n_invalid':len(INVALID),'mixed':mixed,
 'invalid':dict(inv_cnt),'groups':{g:{'n':g_cnt[g],'pct_valid':round(g_cnt[g]/N_VALID*100,2),
   'pct_all':round(g_cnt[g]/N_ALL*100,2)} for g in GROUP_ORDER},
 'clusters':{c:{'n':c_cnt[c],'pct':round(c_cnt[c]/N_VALID*100,2),'g1':CLUSTERS[c][0]} for c in sorted(c_cnt)},
 'ch_group':{ch:{g:ch_g[ch][g] for g in GROUP_ORDER if ch_g[ch][g]} for ch in ch_g},
 'lang':dict(lang_cnt),
 'new_intents':{g:{'n':sum(c_cnt[c] for c in c_cnt if CLUSTERS[c][0]==g),
   'pct':round(sum(c_cnt[c] for c in c_cnt if CLUSTERS[c][0]==g)/N_VALID*100,2)} for g in ('N1','N2')},
 'top_sku':{g:(sorted([s for s,n in sku_g[g].items() if n==max(sku_g[g].values())])[0] if sku_g[g] else None) for g in GROUP_ORDER},
}
json.dump(derived,open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1)
print('deliverable saved. clusters:',len(c_cnt))
print(json.dumps({g:v['n'] for g,v in derived['groups'].items()},ensure_ascii=False))
