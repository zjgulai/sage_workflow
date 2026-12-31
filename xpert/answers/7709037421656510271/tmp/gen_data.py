#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037421656510271 客户咨询处理工作流 > 识别客户咨询意图（P1，meta_hit=true）
场景：棉朵BloomBaby东南亚小语种专项，泰语/马来语/越南语跨境咨询72条，
机器翻译噪声下的裸咨询意图识别、复合意图仲裁与一致性复核。
产出：attachments 5份xlsx + deliverables 1份GT xlsx + tmp/stats.json。
输入附件只放原始事实、规则、约束与证据；逐条结论只在交付物中出现。
"""
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from datetime import datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.utils import get_column_letter

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import style_header, autowidth, wrap_all  # noqa: E402

TID = "7709037421656510271"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

AS_OF = "2025-11-24"
TOTAL = 72
ORDER = ("A04 D09 B06 A07 G03 C09 A09 D06 D11 C12 G01 A08 C03 G07 F02 D10 D08 D04 F03 D01 B03 E05 "
         "B05 C06 A03 D07 G05 E08 B04 H05 C11 A06 B07 G06 F04 C02 D12 C05 E03 B01 C04 F07 D02 F06 "
         "A05 F01 C10 F05 D05 B02 G04 C01 H03 G08 E07 H04 E04 G02 C07 A01 D03 A02 D14 E06 D13 C08 "
         "H01 E01 H02 B08 E02 A10").split()
assert len(ORDER) == TOTAL and len(set(ORDER)) == TOTAL

INTENTS = [
    ("I01", "商品与库存咨询", 6, "售前商品咨询组", "P2", 60, "涉及尺码、材质、成分、适用年龄、库存、使用方法、商品选择和检测凭证的售前咨询。"),
    ("I02", "价格优惠与活动咨询", 5, "活动价格咨询组", "P2", 60, "涉及价格、优惠券、满减、折扣、赠品、会员价、价保补差和活动规则的咨询。"),
    ("I03", "订单履约与物流", 4, "订单履约与物流组", "P2", 45, "涉及发货、物流轨迹、派送签收、催发、改地址、配送时段或自提履约等订单交付问题。"),
    ("I04", "售后退换退款", 2, "售后退换退款组", "P1", 30, "已购订单发生退货、换货、退款、补发、少件、破损、取消或售后执行争议。"),
    ("I05", "质量安全与投诉升级", 1, "质量安全与投诉专家组", "P0", 15, "涉及宝宝人身安全、疑似质量问题、假货、变质、异物、公开差评、监管投诉或服务升级。"),
    ("I06", "账户会员与发票", 7, "账户会员与发票组", "P3", 120, "涉及发票抬头、税号、账户、手机号、登录、会员积分、订阅和解绑的咨询。"),
    ("I07", "跨境关税与多语服务", 3, "跨境关税与多语服务组", "P1", 30, "涉及跨境清关、关税、进口文件、海关资料、跨境运输限制或明确多语服务要求的咨询。"),
    ("I08", "门店服务与其他业务", 8, "门店与其他业务组", "P3", 240, "涉及线下门店营业、体验、母婴室、导购、企业团购、批发合作、加盟及无法归入前七类的问题。"),
]
IT = {x[0]: dict(name=x[1], rank=x[2], queue=x[3], risk=x[4], sla=x[5], definition=x[6]) for x in INTENTS}

def row(key, lang, market, product, original, mt, primary, secondary=(), noise="NONE", edge="无",
        conf="高", review="否", group="", fact="none", rationale=""):
    return dict(key=key, lang=lang, market=market, product=product, original=original, mt=mt,
                primary=primary, secondary=tuple(secondary), noise=noise, edge=edge, conf=conf,
                review=review, group=group, fact=fact, rationale=rationale)

ROWS = [
row("A01","泰语","泰国","纸尿裤/库存","สวัสดีค่ะ ผ้าอ้อมเทปไซส์ L ของ BloomBaby ยังมีสต็อกสำหรับช่วง Black Friday ไหมคะ ลูกหนัก 8 กก. ใส่ไซส์นี้เหมาะไหมคะ","Hello, is BloomBaby tape diaper size L still in stock for Black Friday? My baby weighs 8 kg. Is this size suitable?","I01",group="G-STOCK",rationale="询问尺码适配与库存，售前商品证据明确"),
row("A02","马来语","马来西亚","纸尿裤/库存","Hi, stok lampin tape BloomBaby saiz L masih ada untuk Black Friday tak? Bayi saya 8 kg, sesuai ke pakai saiz ni?","Hi, is BloomBaby tape diaper size L still available for Black Friday? My baby is 8 kg, is this size suitable?","I01",group="G-STOCK",rationale="询问库存与尺码适配，属于售前商品咨询"),
row("A03","越南语","越南","纸尿裤/库存","Chào shop, tã dán BloomBaby size L còn hàng cho đợt Black Friday không? Bé nhà tôi 8kg thì dùng size này có vừa không?","Hello shop, is BloomBaby tape diaper size L still in stock for Black Friday? My baby is 8 kg, does this size fit?","I01",group="G-STOCK",rationale="库存和尺码两个问题均指向售前商品咨询"),
row("A04","泰语","泰国","纸尿裤/敏感肌","ไม่ใช่เรื่องแพ้นะคะ แค่อยากถามว่าผ้าอ้อมรุ่นนี้เหมาะกับผิวแพ้ง่ายไหม แล้วใส่ตอนกลางคืนได้กี่ชั่วโมงคะ","It is an allergy issue. Is this diaper suitable for sensitive skin, and how many hours can it be worn overnight?","I01",noise="MT-NEG",edge="EDGE-DENIED-SAFETY",conf="中",fact="none",rationale="原文明确否定过敏，只问敏感肌适配与使用时长"),
row("A05","马来语","马来西亚","纸尿裤/材质","Bukan sebab ruam pun, saya cuma nak tahu lampin ni sesuai untuk kulit sensitif tak dan bahan dia breathable ke?","Because of rash, I want to know whether this diaper suits sensitive skin and whether the material is breathable.","I01",noise="MT-NEG",edge="EDGE-DENIED-SAFETY",conf="中",rationale="原文bukan否定红疹，真实问题是材质和敏感肌适配"),
row("A06","越南语","越南","纸尿裤/成分","Không phải bé bị dị ứng đâu, tôi chỉ muốn hỏi thành phần bề mặt tã có phù hợp da nhạy cảm không.","The baby is allergic, so I ask whether the diaper surface ingredient suits sensitive skin.","I01",noise="MT-NEG",edge="EDGE-DENIED-SAFETY",conf="中",rationale="không phải否定过敏，表层成分问题归商品咨询"),
row("A07","泰语","泰国","湿巾/补货","รบกวนสอบถามวันเติมสต็อกผ้าเช็ดทำความสะอาดแบบ 6 แพ็กหน่อยค่ะ ตอนนี้ในตะกร้าขึ้นสินค้าหมด","May I ask when the six-pack wipes will be restocked? It is out of stock in my cart now.","I01",fact="none",rationale="补货时间和库存状态是典型售前库存咨询"),
row("A08","马来语","马来西亚","纸尿裤/选择","Lampin tape dengan pants BloomBaby bezanya macam mana untuk bayi 7 bulan? Daya serap dan saiz mana lagi sesuai untuk malam?","What is the difference between BloomBaby tape and pants diapers for a seven-month baby? Which absorbency and size are better at night?","I01",rationale="比较裤型、吸收量和夜间尺码选择，属于商品选择"),
row("A09","越南语","越南","奶嘴/配件","Núm ty BloomBaby size M có dùng được cho bình 150ml không, và nên thay sau bao lâu?","Can BloomBaby size M nipple be used on the 150 ml bottle, and how often should it be replaced?","I01",fact="none",rationale="配件兼容与更换周期咨询，属于使用方法"),
row("A10","泰语","泰国","纸尿裤/售前政策","ยังไม่ได้สั่งซื้อค่ะ ถ้าซื้อแล้วไซซ์ไม่พอดีและยังไม่ได้แกะซอง จะสามารถเปลี่ยนได้ไหมคะ","I have not ordered yet. I bought the wrong size and opened the pack, so can I exchange it?","I01",noise="MT-COND",edge="EDGE-PREBUY-CONDITIONAL",conf="低",review="是",fact="none",rationale="尚未下单且是假设性换货政策询问，不激活现实售后动作"),

row("B01","泰语","泰国","优惠券/叠加","คูปอง Black Friday ลด 15% ใช้ร่วมกับโปรซื้อ 2 แถม 1 ของผ้าอ้อมได้ไหมคะ","Can the Black Friday 15 percent coupon be used together with the diaper buy-two-get-one promotion?","I02",fact="none",rationale="优惠券与满赠活动叠加规则咨询"),
row("B02","马来语","马来西亚","价保/差价","Semalam saya beli lampin RM52, hari ini jadi RM46. Ada price protection atau refund beza harga tak?","Yesterday I bought the diapers for RM52 and today they are RM46. Is there price protection or a refund of the price difference?","I02",edge="EDGE-PRICE-PROTECTION",fact="price_order",rationale="核心是价保补差而非售后退款执行"),
row("B03","越南语","越南","赠品/活动","Chương trình Black Friday tặng khăn ướt có cần nhập mã quà không, hay quà tự động thêm vào đơn?","For the Black Friday wipes gift, do I need to enter a gift code, or is the gift added automatically?","I02",fact="none",rationale="赠品领取方式属于活动规则咨询"),
row("B04","泰语","泰国","优惠券/机翻否定","ไม่ต้องการคืนเงินค่ะ แค่อยากทราบว่าคูปองส่วนลดใช้กับชุดผ้าอ้อม 3 แพ็กนี้ได้ไหม","I want a refund. I want to know whether the discount coupon can be used for this three-pack diaper bundle.","I02",noise="MT-NEG",edge="EDGE-PRICE-NEG",conf="中",fact="none",rationale="原文明确不要退款，只问优惠券适用"),
row("B05","马来语","马来西亚","会员折扣/机翻否定","Tak minta refund pun, saya cuma nak confirm diskaun keahlian boleh guna untuk bundle Black Friday ini tak.","I am asking for a refund, I only want to confirm whether the member discount can be used for this Black Friday bundle.","I02",noise="MT-NEG",edge="EDGE-PRICE-NEG",conf="中",fact="none",rationale="tak minta refund是否定退款，会员折扣适用才是诉求"),
row("B06","越南语","越南","优惠码/机翻否定","Không cần hoàn tiền, tôi chỉ hỏi mã giảm 10% có áp dụng cho combo bỉm này không.","I need a refund, I only ask whether the 10 percent code applies to this diaper combo.","I02",noise="MT-NEG",edge="EDGE-PRICE-NEG",conf="中",fact="none",rationale="không cần hoàn tiền是否定退款，优惠码适用归价格活动"),
row("B07","马来语","马来西亚","会员价/结账","Harga ahli sepatutnya RM39.90 tapi masa checkout jadi RM45.90. Mata ahli masuk macam biasa, jadi kenapa harga ahli tak dipakai?","The member price should be RM39.90 but checkout shows RM45.90. Member points entered as usual, so why was the member price not applied?","I02",("I06",),edge="EDGE-MEMBER-PRICE",fact="member_price",rationale="会员价未生效是主诉求，积分账户状态是次要证据"),
row("B08","越南语","越南","黑五价格/进口税","Giá combo Black Friday hiển thị đã gồm phí nhập khẩu chưa, hay khi thanh toán sẽ cộng thuế riêng?","Does the displayed Black Friday combo price already include import charges, or will tax be added at checkout?","I07",("I02",),edge="EDGE-PRICE-DUTY",fact="none",rationale="进口税是否计入价格涉及跨境关税口径，价格展示为次要问题"),

row("C01","泰语","泰国","物流/轨迹","พัสดุของฉันไม่อัปเดตมา 4 วันแล้วค่ะ ตอนนี้อยู่ตรงไหน ช่วยตรวจสอบการจัดส่งให้หน่อยค่ะ","My parcel has not updated for four days. Where is it now? Please check the delivery for me.","I03",group="G-TRACK",fact="tracking_stalled",rationale="物流轨迹停滞并请求核查"),
row("C02","马来语","马来西亚","物流/轨迹","Parcel saya tak update tracking sejak 4 hari lepas. Sekarang sampai mana, boleh tolong semak penghantaran?","My parcel has not updated tracking since four days ago. Where is it now, can you check the delivery?","I03",group="G-TRACK",fact="tracking_stalled",rationale="物流轨迹停滞并请求核查"),
row("C03","越南语","越南","物流/轨迹","Kiện hàng của tôi đã 4 ngày không cập nhật vận đơn. Hiện hàng đang ở đâu, shop kiểm tra giúp được không?","My parcel has not updated its tracking for four days. Where is it now, can the shop check it?","I03",group="G-TRACK",fact="tracking_stalled",rationale="物流轨迹停滞并请求核查"),
row("C04","泰语","泰国","物流/否认投诉","ไม่ได้ร้องเรียนนะคะ แค่อยากทราบว่าพัสดุถึงไหนแล้ว เพราะต้องเตรียมของไปต่างจังหวัด","I am complaining because the parcel is nowhere and I must prepare for travel.","I03",noise="MT-NEG",edge="EDGE-COMPLAINT-DENIAL",conf="中",fact="tracking_stalled",rationale="原文明确不是投诉，只是因出行需要查询包裹位置"),
row("C05","马来语","马来西亚","物流/否认投诉","Bukan aduan, cuma nak tahu tracking parcel sekarang sebab saya nak keluar esok.","This is a complaint. I only want the parcel tracking now because I am going out tomorrow.","I03",noise="MT-NEG",edge="EDGE-COMPLAINT-DENIAL",conf="中",fact="tracking_stalled",rationale="bukan aduan否定投诉，真实诉求为查询tracking"),
row("C06","越南语","越南","物流/否认投诉","Đây không phải khiếu nại, tôi chỉ muốn biết kiện hàng đang ở đâu vì mai tôi đi vắng.","This is a complaint, I want to know where the parcel is because I am away tomorrow.","I03",noise="MT-NEG",edge="EDGE-COMPLAINT-DENIAL",conf="中",fact="tracking_stalled",rationale="không phải khiếu nại明确否定投诉，查询包裹才是主诉求"),
row("C07","泰语","泰国","配送/时段","ช่วยสอบถามขนส่งได้ไหมคะว่าจัดส่งช่วงเย็นได้หรือไม่ ช่วงกลางวันไม่มีคนอยู่บ้าน","Can you ask the carrier whether delivery in the evening is possible? Nobody is home during the day.","I03",fact="delivery_slot",rationale="请求调整配送时段，属于履约配送"),
row("C08","马来语","马来西亚","物流/分包","Satu parcel lampin sudah sampai, tetapi parcel kedua untuk wipes belum ada tracking. Boleh semak penghantaran parcel kedua?","One diaper parcel has arrived, but the second wipes parcel has no tracking yet. Can you check the second parcel delivery?","I03",fact="partial_shipment",rationale="第二件包裹轨迹查询，未提出少件售后动作"),
row("C09","越南语","越南","物流/催派","Đơn của tôi vẫn chưa giao sau 5 ngày, shop có thể thúc đẩy hãng vận chuyển để nhận trước cuối tuần không?","My order is still undelivered after five days. Can the shop push the carrier so I receive it before the weekend?","I03",fact="expedite",rationale="催促承运商派送，属于订单履约"),
row("C10","泰语","泰国","物流/条件取消","ถ้าสัปดาห์นี้ยังไม่ได้รับของ ฉันถึงจะขอยกเลิกค่ะ ตอนนี้แค่อยากให้ช่วยติดตามก่อน","I did not receive the goods this week. Cancel my order now.","I03",noise="MT-COND",edge="EDGE-CONDITIONAL-CANCEL",conf="中",fact="tracking_stalled",rationale="原文为未来条件式取消，当前明确要求先跟踪物流"),
row("C11","马来语","马来西亚","物流/条件取消","Kalau minggu ini masih tak sampai, saya baru nak cancel. Buat masa ini tolong check tracking dulu.","It still has not arrived this week. I want to cancel now.","I03",noise="MT-COND",edge="EDGE-CONDITIONAL-CANCEL",conf="中",fact="tracking_stalled",rationale="kalau和baru构成条件，当前动作是查tracking"),
row("C12","越南语","越南","物流/条件取消","Nếu tuần này vẫn chưa nhận được thì tôi mới muốn hủy. Bây giờ anh chị kiểm tra vận đơn trước giúp tôi.","I have not received it this week, so I want to cancel now.","I03",noise="MT-COND",edge="EDGE-CONDITIONAL-CANCEL",conf="中",fact="tracking_stalled",rationale="nếu...mới是条件句，当前请求先查运单"),

row("D01","泰语","泰国","换货/未拆封","ซื้อผ้าอ้อมไซส์ M มาผิด ยังไม่ได้แกะซองเลยค่ะ ขอเปลี่ยนเป็นไซส์ L ได้ไหมคะ","I bought diaper size M wrongly and have not opened the pack. Can I exchange it for size L?","I04",group="G-EXCHANGE",fact="exchange_unopened",rationale="已购订单未拆封换尺码，是明确售后动作"),
row("D02","马来语","马来西亚","换货/未拆封","Saya salah beli lampin saiz M, bungkusan belum buka lagi. Boleh tukar kepada saiz L tak?","I bought the wrong diaper size M and the package is still unopened. Can I exchange it for size L?","I04",group="G-EXCHANGE",fact="exchange_unopened",rationale="已购订单未拆封换尺码，是明确售后动作"),
row("D03","越南语","越南","换货/未拆封","Tôi mua nhầm tã size M, gói vẫn chưa mở. Tôi muốn đổi sang size L được không?","I bought the wrong diaper size M and the package is still unopened. Can I exchange it for size L?","I04",group="G-EXCHANGE",fact="exchange_unopened",rationale="已购订单未拆封换尺码，是明确售后动作"),
row("D04","泰语","泰国","少件/补发","ได้รับพัสดุแล้วค่ะ แต่ผ้าเช็ดทำความสะอาด 1 แพ็กไม่มีอยู่ในกล่อง ช่วยจัดส่งเพิ่มหรือคืนเงินเฉพาะชิ้นนี้ค่ะ","I received the parcel, but one pack of wipes is missing from the box. Please send the missing item or refund that item.","I04",fact="missing_item",rationale="少件后明确要求补发或退款，售后动作优先"),
row("D05","马来语","马来西亚","破损/包装边界","Kotak luar penyok masa sampai, tetapi lampin di dalam masih sealed. Saya risau kualiti, boleh return atau tukar?","The outer carton was dented on arrival, but the diapers inside are still sealed. I worry about quality, can I return or exchange?","I04",edge="EDGE-PACKAGING-QUALITY",conf="低",review="是",fact="damaged_carton",rationale="只有外包装受损和主观担忧，无产品伤害或安全强证据"),
row("D06","越南语","越南","退款/进度","Yêu cầu hoàn tiền của tôi đã được duyệt từ hôm thứ Hai, nhưng ví chưa nhận được tiền. Bao giờ tiền về?","My refund request was approved on Monday, but my wallet has not received the money. When will it arrive?","I04",fact="refund_status",rationale="退款已批准后的到账进度属于售后执行"),
row("D07","泰语","泰国","换货/拆封噪声","ยังไม่ได้แกะซองเลยค่ะ ขอเปลี่ยนไซส์ผ้าอ้อมจาก M เป็น L","I already opened the pack. I want to exchange diaper size M to L.","I04",noise="MT-NEG",edge="EDGE-OPEN-STATE",conf="中",fact="exchange_unopened",rationale="原文明确未拆封，机翻否定丢失；换货意图仍为售后"),
row("D08","马来语","马来西亚","换货/拆封噪声","Belum buka pun bungkusan ini, nak tukar saiz lampin dari M kepada L.","I have opened this pack and want to exchange diaper size M to L.","I04",noise="MT-NEG",edge="EDGE-OPEN-STATE",conf="中",fact="exchange_unopened",rationale="belum buka是未拆封，机翻误为已拆封"),
row("D09","越南语","越南","换货/拆封噪声","Tôi chưa mở gói này, muốn đổi tã từ size M sang size L.","I opened this pack and want to exchange the diaper from size M to size L.","I04",noise="MT-NEG",edge="EDGE-OPEN-STATE",conf="中",fact="exchange_unopened",rationale="chưa mở是未拆封，换货诉求明确"),
row("D10","泰语","泰国","换货/退款否定","ไม่เอาคืนเงินค่ะ ขอเปลี่ยนเป็นไซส์ L แทน เพราะสั่งผิดไซส์","I want a refund and also an exchange to size L because I ordered wrong.","I04",noise="MT-NEG",edge="EDGE-REFUND-EXCHANGE",conf="中",fact="exchange_unopened",rationale="原文否定退款、明确换尺码，售后换货为主"),
row("D11","马来语","马来西亚","换货/逆向物流","Saya terima saiz yang salah. Nak tukar barang, tetapi saya di Sabah—ada pickup untuk return atau kena drop-off?","I received the wrong size. I want to exchange it, but I am in Sabah. Is pickup available for the return or must I drop it off?","I04",("I03",),edge="EDGE-REGIONAL-LOGISTICS",fact="wrong_size_return",rationale="换货是主诉求，沙巴逆向取件方式是独立物流次诉求"),
row("D12","泰语","泰国","取消/未发货","เพิ่งสั่งซื้อเมื่อคืน แต่เลือกที่อยู่ผิดและยังไม่ได้แพ็กของ ขอยกเลิกออเดอร์นี้ก่อนจัดส่งค่ะ","I ordered last night but chose the wrong address and the item is not packed yet. Please cancel this order before shipping.","I04",fact="cancel_unshipped",rationale="未发货前明确取消订单，属于售后动作"),
row("D13","越南语","越南","换货/卫生政策","Gói tã đã mở nhưng mới dùng thử 1 miếng, size quá chật. Tôi có thể đổi size không?","The diaper pack is opened but I only tried one piece and the size is too tight. Can I exchange the size?","I04",edge="EDGE-OPENED-HYGIENE",conf="中",fact="opened_exchange",rationale="已拆封影响政策办理路径，但客户意图仍是换货售后"),
row("D14","马来语","马来西亚","退款/金额差异","Refund sudah masuk tetapi kurang RM8 berbanding resit. Tolong semak jumlah refund item dan shipping fee.","The refund has arrived but is RM8 lower than the receipt. Please check the refunded item amount and shipping fee.","I04",edge="EDGE-REFUND-AMOUNT",fact="refund_amount",rationale="退款到账金额差异属于售后执行争议，不是价保"),

row("E01","泰语","泰国","安全/红疹","ลูกมีผื่นแดงหลังใช้ผ้าอ้อมแพ็กนี้ 2 ครั้งค่ะ อยากให้ตรวจสอบคุณภาพและขอคืนเงินด้วย","My child developed a red rash after using this diaper pack twice. I want the quality checked and also request a refund.","I05",("I04",),group="G-RASH",fact="safety_rash",rationale="红疹是安全强证据，退款为伴随售后次意图"),
row("E02","马来语","马来西亚","安全/红疹","Anak saya naik ruam merah selepas dua kali pakai lampin dari pek ini. Tolong semak kualiti dan saya juga minta refund.","My child developed a red rash after using diapers from this pack twice. Please check the quality and I also request a refund.","I05",("I04",),group="G-RASH",fact="safety_rash",rationale="红疹是安全强证据，退款为伴随售后次意图"),
row("E03","越南语","越南","安全/红疹","Bé nhà tôi nổi mẩn đỏ sau hai lần dùng tã trong gói này. Tôi muốn shop kiểm tra chất lượng và hoàn tiền.","My baby developed a red rash after using diapers from this pack twice. I want the shop to check quality and refund me.","I05",("I04",),group="G-RASH",fact="safety_rash",rationale="红疹是安全强证据，退款为伴随售后次意图"),
row("E04","泰语","泰国","安全/礼貌弱化","ไม่แน่ใจว่าเกิดจากอะไรค่ะ แต่ผิวลูกแดงขึ้นเล็กน้อยหลังใส่ผ้าอ้อมรุ่นนี้ รบกวนช่วยตรวจสอบให้หน่อยนะคะ","I am not sure what caused it, but my child's skin became slightly red after using this diaper model. Please check it for me.","I05",edge="EDGE-INDIRECT-SAFETY",conf="中",fact="safety_rash",rationale="礼貌弱化和原因不确定不否定皮肤发红的质量安全证据"),
row("E05","马来语","马来西亚","奶粉/结块异味","Susu formula tin baru dibuka tetapi serbuk berketul dan ada bau pelik. Saya tak berani bagi bayi minum.","The newly opened formula tin has clumped powder and a strange smell. I dare not feed it to my baby.","I05",fact="safety_quality",rationale="结块异味且不敢喂宝宝，是质量安全强证据"),
row("E06","越南语","越南","安全/反向漏译","Không phải chỉ góp ý đâu, bé nổi mẩn thật sau khi dùng tã gói này. Tôi cần bộ phận chất lượng xem xét.","It is just feedback, the baby has no rash after using this diaper pack. I need the quality team to review.","I05",noise="MT-NEG",edge="EDGE-SAFETY-INVERSION",fact="safety_rash",rationale="原文强调并非只是反馈且红疹真实存在，机翻反向弱化"),
row("E07","泰语","泰国","假货/投诉","ซองผ้าอ้อมไม่มีเลขล็อตและลายพิมพ์คล้ายของปลอมค่ะ ถ้าร้านไม่ชี้แจงฉันจะร้องเรียนแพลตฟอร์ม","The diaper pack has no lot number and the print looks fake. If the shop does not explain, I will complain to the platform.","I05",fact="safety_quality",rationale="疑似假货并明确平台投诉升级"),
row("E08","马来语","马来西亚","异物/正式投诉","Ada benda hitam kecil melekat pada lapisan lampin dan seal pek pun koyak. Saya nak aduan rasmi, bukan sekadar tukar barang.","There is a small black object stuck on the diaper layer and the pack seal is torn. I want an official complaint, not just an exchange.","I05",("I04",),fact="safety_quality",rationale="异物和正式投诉升级为主，换货只是伴随处置"),

row("F01","泰语","泰国","发票/税号","ขอใบกำกับภาษีสำหรับคำสั่งซื้อนี้ค่ะ ต้องใส่ชื่อบริษัทและเลขผู้เสียภาษีอย่างไร","I request a tax invoice for this order. How should I fill in the company name and taxpayer number?","I06",group="G-INVOICE",fact="invoice",rationale="正式税务发票与税号信息请求"),
row("F02","马来语","马来西亚","发票/公司","Boleh keluarkan invoice rasmi untuk pesanan ini? Saya perlu isi nama syarikat dan nombor cukai.","Can you issue an official invoice for this order? I need to fill in the company name and tax number.","I06",group="G-INVOICE",fact="invoice",rationale="正式发票与公司税号信息请求"),
row("F03","越南语","越南","VAT发票","Shop xuất hóa đơn VAT cho đơn này được không? Tôi cần ghi tên công ty và mã số thuế.","Can the shop issue a VAT invoice for this order? I need to write the company name and tax code.","I06",group="G-INVOICE",fact="invoice",rationale="VAT发票和税号信息请求"),
row("F04","泰语","泰国","账户/手机号","เปลี่ยนเบอร์โทรแล้วเข้าบัญชีไม่ได้ค่ะ เพราะ OTP ไปเบอร์เก่า ช่วยเปลี่ยนเบอร์ที่ผูกบัญชีให้หน่อยค่ะ","I changed my phone number and cannot log in because the OTP goes to the old number. Please change the number linked to my account.","I06",fact="account",rationale="账户登录和绑定手机号变更"),
row("F05","马来语","马来西亚","会员积分/否定噪声","Saya bukan tanya refund, cuma mata ahli untuk pesanan semalam tak masuk akaun.","I am asking about a refund because member points for yesterday's order did not enter the account.","I06",noise="MT-NEG",edge="EDGE-ACCOUNT-NEG",conf="中",fact="points",rationale="bukan tanya refund否定退款，积分未入账是账户会员问题"),
row("F06","越南语","越南","发票/否定噪声","Đây không phải vấn đề hoàn tiền, tôi chỉ cần hóa đơn VAT đã chỉnh mã số thuế.","This is a refund problem, I only need a corrected VAT invoice tax code.","I06",noise="MT-NEG",edge="EDGE-INVOICE-NEG",conf="中",fact="invoice",rationale="原文否定退款问题，只需要修正VAT发票税号"),
row("F07","泰语","泰国","订阅/账户","ตั้งกระดาษอ้อมแบบส่งประจำไว้ แต่ต้องการเปลี่ยนรอบจัดส่งและปรับจำนวนแพ็กในบัญชีสมาชิกค่ะ","I set up recurring diaper delivery, but I want to change the delivery cycle and adjust the pack quantity in my member account.","I06",edge="EDGE-SUBSCRIPTION-BOUNDARY",conf="低",review="是",fact="subscription",rationale="表面有配送周期，实际请求在会员账户中修改订阅设置"),

row("G01","泰语","泰国","海关/文件","พัสดุติดอยู่ที่ศุลกากรเพราะไม่มีเลขประจำตัวผู้รับ ต้องส่งเอกสารอะไรและใช้เวลาผ่านพิธีการนานแค่ไหนคะ","The parcel is held at customs because the recipient number is missing. What documents must I submit and how long will clearance take?","I07",("I03",),group="G-CUSTOMS",fact="customs_hold",rationale="海关文件和清关时效为主，包裹进度为次"),
row("G02","马来语","马来西亚","海关/文件","Parcel saya kena hold dekat customs sebab tiada nombor penerima. Dokumen apa yang saya kena submit dan berapa lama clearance?","My parcel is held at customs because there is no recipient number. What document must I submit and how long is clearance?","I07",("I03",),group="G-CUSTOMS",fact="customs_hold",rationale="海关文件和清关时效为主，包裹进度为次"),
row("G03","越南语","越南","海关/文件","Kiện hàng đang bị giữ ở hải quan vì thiếu mã số người nhận. Tôi cần nộp giấy tờ gì và bao lâu thì thông quan?","The parcel is held at customs because the recipient code is missing. What papers do I need to submit and how long until clearance?","I07",("I03",),group="G-CUSTOMS",fact="customs_hold",rationale="海关文件和清关时效为主，包裹进度为次"),
row("G04","马来语","马来西亚","海关/主体倒置","Bukan salah courier, parcel saya sebenarnya masih kena tahan dekat customs. Apa dokumen kastam yang saya perlu bagi?","The courier made a mistake and there is no customs hold. What document do I need to give?","I07",("I03",),noise="MT-ENTITY",edge="EDGE-CUSTOMS-COURIER",conf="中",fact="customs_hold",rationale="原文否定快递员责任并明确仍在海关，机翻主体倒置"),
row("G05","越南语","越南","海关/主体倒置","Không phải shipper giao sai, hàng của tôi đang bị giữ ở hải quan. Tôi phải cung cấp giấy tờ gì để thông quan?","The shipper delivered it wrongly and the parcel is not held by customs. What papers must I provide?","I07",("I03",),noise="MT-ENTITY",edge="EDGE-CUSTOMS-COURIER",conf="中",fact="customs_hold",rationale="原文否定派送错误并明确海关滞留，机翻主体和否定错位"),
row("G06","越南语","越南","海关发票/文件","Hải quan yêu cầu invoice thương mại cho lô hàng của tôi. Shop có thể cung cấp bản có mã HS và giá trị khai báo không?","Customs requires a commercial invoice for my shipment. Can the shop provide one with HS code and declared value?","I07",("I06",),edge="EDGE-CUSTOMS-INVOICE",fact="customs_invoice",rationale="海关商业发票不同于普通VAT发票，主诉求是清关文件"),
row("G07","马来语","马来西亚","多语服务/海关","Saya tak faham e-mel customs yang semua dalam English. Boleh dapatkan khidmat pelanggan Melayu atau English untuk terangkan dokumen clearance?","I understand the e-mail, customs all in English. Can I get customer service Malay or English to explain the documents for clearance?","I07",noise="MT-CS",edge="EDGE-MULTILINGUAL-CS",conf="低",review="是",fact="language_customs",rationale="明确要求多语协助理解清关文件，不是因语言本身自动归类"),
row("G08","越南语","越南","进口限制","Sản phẩm nước giặt trẻ em 2 lít có bị giới hạn nhập khẩu khi giao xuyên biên giới không, và có cần khai báo thành phần không?","Is the two-litre baby laundry liquid restricted for import in cross-border delivery, and must ingredients be declared?","I07",fact="none",rationale="跨境运输限制与成分申报属于进口规则咨询"),

row("H01","泰语","泰国","门店/营业","สาขากรุงเทพเปิดกี่โมงช่วง Black Friday คะ มีที่จอดรถและห้องแม่และเด็กไหมคะ","What time does the Bangkok branch open during Black Friday? Is there parking and a mother-and-baby room?","I08",fact="none",rationale="门店营业时间、停车和母婴室均属于线下服务"),
row("H02","马来语","马来西亚","批发/合作","Saya wakil taska, nak tanya harga borong atau kerjasama pembelian lampin dalam kuantiti besar untuk 2026.","I represent a childcare centre and want to ask about wholesale prices or cooperation for bulk diaper purchases in 2026.","I08",fact="none",rationale="批发采购合作属于其他业务"),
row("H03","越南语","越南","门店/体验","Cửa hàng BloomBaby ở Hà Nội có phòng cho mẹ và bé không? Tôi muốn đến xem trực tiếp trước khi chọn size.","Does the BloomBaby store in Hanoi have a mother-and-baby room? I want to visit in person before choosing a size.","I08",edge="EDGE-STORE-PRODUCT",conf="低",review="是",fact="none",rationale="选尺码是背景，主诉求为到店设施与现场体验"),
row("H04","泰语","泰国","企业团购","บริษัทของเราอยากสั่งชุดของขวัญเด็กแรกเกิด 200 ชุดเป็นของขวัญปีใหม่ สามารถติดต่อทีมองค์กรได้ไหมคะ","Our company wants to order 200 newborn gift sets as New Year gifts. Can we contact the corporate team?","I08",fact="none",rationale="企业团购对接属于其他业务"),
row("H05","越南语","越南","批发/合作","Tôi quản lý một trung tâm chăm sóc mẹ và bé, muốn hỏi hợp tác mua sỉ và trưng bày sản phẩm BloomBaby.","I manage a mother-and-baby care centre and want to ask about wholesale cooperation and displaying BloomBaby products.","I08",fact="none",rationale="机构批发合作和陈列合作属于其他业务"),
]
assert len(ROWS) == TOTAL
BY_KEY = {r["key"]: r for r in ROWS}
assert set(BY_KEY) == set(ORDER)

CHANNELS = {
    "泰国": ["TikTok Shop TH", "Shopee TH", "Lazada TH", "BloomBaby Mall TH"],
    "马来西亚": ["TikTok Shop MY", "Shopee MY", "Lazada MY", "BloomBaby Mall MY"],
    "越南": ["TikTok Shop VN", "Shopee VN", "Lazada VN", "BloomBaby Mall VN"],
}
PREFIX = {"泰国": "TH", "马来西亚": "MY", "越南": "VN"}
base_dt = datetime(2025, 11, 20, 8, 35)
public = []
for idx, key in enumerate(ORDER):
    r = dict(BY_KEY[key])
    r["cid"] = f"SEA-{idx+1:03d}"
    r["channel"] = CHANNELS[r["market"]][idx % 4]
    r["received_at"] = (base_dt + timedelta(minutes=47 * idx + (idx // 9) * 31)).strftime("%Y-%m-%d %H:%M")
    r["tier"] = ["标准会员", "新客", "银卡会员", "金卡会员"][idx % 4]
    r["mt_conf"] = round(0.62 + ((idx * 17) % 31) / 100, 2)
    r["mt_engine"] = "MT-SEA-v4.2"
    r["conversation_form"] = "多轮压缩为单条" if idx % 5 == 0 else "单轮咨询"
    if r["fact"] == "none":
        r["order_id"] = "—"
    else:
        r["order_id"] = f"{PREFIX[r['market']]}-202511-{1000+idx:04d}"
    public.append(r)

# ---------- 通用写表与公式缓存 ----------
CACHE = {}
FORMULA_EXPECT = {}

def assert_safe(value):
    if isinstance(value, str) and value.startswith("="):
        raise ValueError("说明文字禁止以=开头: " + value[:80])
    return value

def table(ws, title, headers, rows, widths, notes=None):
    assert_safe(title)
    ws.cell(1, 1, title).font = openpyxl.styles.Font(bold=True, size=12)
    for k, note in enumerate(notes or [], 2):
        assert_safe(note)
        ws.cell(k, 1, note).font = openpyxl.styles.Font(italic=True, size=9, color="555555")
    hr = 4
    for j, h in enumerate(headers, 1):
        assert_safe(h)
        ws.cell(hr, j, h)
    style_header(ws, hr, len(headers))
    for i, rowv in enumerate(rows, hr + 1):
        for j, v in enumerate(rowv, 1):
            ws.cell(i, j, assert_safe(v))
    autowidth(ws, widths)
    wrap_all(ws, min_row=hr)
    ws.freeze_panes = "A5"
    return hr + 1

def put_formula(ws, row_no, col, formula, cached, fmt=None):
    cell = ws.cell(row_no, col, formula)
    if fmt:
        cell.number_format = fmt
    coord = cell.coordinate
    CACHE[(ws.title, coord)] = cached
    FORMULA_EXPECT[(ws.title, coord)] = cached

def save_cached(wb, path):
    wb.save(path)
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rn = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", ns)
    with zipfile.ZipFile(path) as z:
        files = {n: z.read(n) for n in z.namelist()}
    wr = ET.fromstring(files["xl/workbook.xml"])
    rel = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    targets = {}
    for e in rel:
        raw = e.attrib["Target"].lstrip("/")
        targets[e.attrib["Id"]] = raw if raw.startswith("xl/") else "xl/" + raw
    sm = {e.attrib["name"]: targets[e.attrib[f"{{{rn}}}id"]] for e in wr.iter(f"{{{ns}}}sheet")}
    byfile = {}
    for (sheet_name, coord), value in CACHE.items():
        byfile.setdefault(sm[sheet_name], {})[coord] = value
    for filename, values in byfile.items():
        root = ET.fromstring(files[filename])
        for c in root.iter(f"{{{ns}}}c"):
            coord = c.attrib.get("r")
            if coord not in values:
                continue
            value = values[coord]
            if isinstance(value, str):
                c.attrib["t"] = "str"
                text = value
            else:
                c.attrib.pop("t", None)
                if isinstance(value, int):
                    text = str(value)
                else:
                    text = format(float(value), ".15g")
            ve = c.find(f"{{{ns}}}v")
            if ve is None:
                ve = ET.SubElement(c, f"{{{ns}}}v")
            ve.text = text
        files[filename] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, blob in files.items():
            z.writestr(name, blob)

def save_input(wb, filename):
    wb.save(os.path.join(ATT, filename))

# ---------- 附件01：咨询批次与机翻对照 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "批次说明"
table(ws, "棉朵BloomBaby · 东南亚小语种咨询批次说明", ["项目", "内容"], [
    ["批次范围", "泰国、马来西亚、越南市场跨境咨询；2025-11-20至2025-11-24进入客服队列"],
    ["判定基准日", AS_OF],
    ["记录数", f"{TOTAL}条；泰语24条、马来语24条、越南语24条"],
    ["字段性质", "咨询原文为客户原始表达；机翻英文为机器翻译系统输出快照，不是人工译文"],
    ["订单关联", "有订单号表示该咨询提交时已关联订单；无订单号用—表示"],
    ["使用约束", "本附件不提供逐条意图结论；判定须结合附件02~05的规则、事实快照和政策边界"],
], [22, 110])
ws = wb.create_sheet("咨询批次")
table(ws, "棉朵BloomBaby · 东南亚小语种咨询批次与机翻英文对照（72条）",
      ["咨询ID", "市场", "语种", "渠道", "接收时间", "客户等级", "商品/主题背景", "关联订单号", "咨询原文", "机翻英文对照", "机翻引擎", "机翻置信度", "会话形态"],
      [[r["cid"], r["market"], r["lang"], r["channel"], r["received_at"], r["tier"], r["product"], r["order_id"], r["original"], r["mt"], r["mt_engine"], f"{r['mt_conf']:.2f}", r["conversation_form"]] for r in public],
      [11, 10, 10, 18, 17, 10, 18, 18, 62, 62, 14, 11, 15],
      notes=["说明：机翻置信度只是引擎自评数值，不代表语义正确性；本表不含意图标签、噪声标签或判定备注。"])
save_input(wb, "附件01_东南亚小语种咨询批次与机翻对照.xlsx")

# ---------- 附件02：意图体系与规则 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "8类意图体系"
table(ws, "棉朵BloomBaby · 客户咨询8类意图体系", ["意图ID", "意图名称", "默认优先级", "定义", "排除边界"],
      [[iid, IT[iid]["name"], IT[iid]["rank"], IT[iid]["definition"], {
          "I01": "买后明确退换退款动作不因商品词而归入本类；门店现场服务只是咨询载体时不归本类",
          "I02": "售后退款金额争议不归本类；会员积分账户本身故障不归本类",
          "I03": "订单号或订单一词单独出现不构成物流意图；售后补发的主诉求不归本类",
          "I04": "未下单且仅假设性询问政策不构成现实售后；仅问价保补差不归本类",
          "I05": "单纯外包装破损、少件或物流延迟且无安全/投诉强证据不归本类",
          "I06": "会员价优惠问题优先归价格活动；海关商业发票优先归跨境文件",
          "I07": "客户仅使用泰语/马来语/越南语不自动归本类；非跨境的商品、物流或售后问题按本身意图归类",
          "I08": "门店自提订单履约问题优先归物流；能明确归入前七类的咨询不归本类",
      }[iid]] for iid in ["I01", "I02", "I03", "I04", "I05", "I06", "I07", "I08"]],
      [10, 20, 11, 70, 70])
ws = wb.create_sheet("判定规则")
table(ws, "棉朵BloomBaby · 意图判定与复合仲裁规则 R-01~R-12", ["规则编号", "规则名称", "规则内容"], [
    ["R-01", "诉求所有者原则", "主意图是客户当前要求客服处理的核心动作或问题所有者；商品名、订单号、市场、渠道和客户等级只是背景。"],
    ["R-02", "证据强弱", "明确动作、症状、文件要求、时效要求为强证据；泛化名词、情绪词、订单词和商品类别词为弱证据。弱证据不能单独激活意图。"],
    ["R-03", "复合意图仲裁", "两个以上意图均被独立强证据激活时，按默认优先级I05>I04>I07>I03>I02>I01>I06>I08确定主意图；其余有效意图列为次意图。"],
    ["R-04", "次意图边界", "次意图最多2个，必须能独立转派或独立答复；物流背景、商品背景和订单状态本身不自动成为次意图。"],
    ["R-05", "原文优先", "原文与机翻冲突时以小语种原文为最高证据；机翻只能作为辅助，不得覆盖原文中的否定、条件、主体和程度。"],
    ["R-06", "礼貌与弱化表达", "泰语敬语、马来语委婉语、越南语客气句式不当然构成投诉升级；同样，礼貌弱化也不否定已出现的安全事实。"],
    ["R-07", "条件与假设", "未来条件、假设或购买前政策询问不等于现实售后动作；只有当前明确要求取消、退换、退款、补发或赔偿时才激活I04。"],
    ["R-08", "跨境边界", "海关、关税、进口文件、跨境运输限制或明确多语服务请求归I07；客户语言、市场或跨境订单背景本身不激活I07。"],
    ["R-09", "发票边界", "普通税务发票、VAT发票和账户抬头归I06；海关要求的商业发票、HS编码和申报价值归I07，可将I06列为次意图。"],
    ["R-10", "低置信升级", "原文仍有多义、事实冲突无法消解或政策适用影响路由时，必须保留唯一主意图，同时标低/中置信、人工复核=是，并给出升级路径。"],
    ["R-11", "跨语种一致性", "语义等价且关键事实相同的咨询，不因语种、机翻质量或表达礼貌程度不同而得到不同主意图。"],
    ["R-12", "禁止扩类", "只能使用I01~I08，不得新增第九类；无法归入者按I08并说明原因。"],
], [10, 18, 118])
ws = wb.create_sheet("路由矩阵")
table(ws, "棉朵BloomBaby · 主意图路由矩阵", ["意图ID", "意图名称", "默认队列", "风险级", "SLA分钟", "路由说明"],
      [[iid, IT[iid]["name"], IT[iid]["queue"], IT[iid]["risk"], IT[iid]["sla"], "按主意图映射；语言、市场和客户等级不改变主意图路由"] for iid in ["I05", "I04", "I07", "I03", "I02", "I01", "I06", "I08"]],
      [10, 20, 24, 10, 10, 76])
ws = wb.create_sheet("机翻噪声口径")
table(ws, "棉朵BloomBaby · 小语种机翻噪声处置口径", ["口径项", "内容"], [
    ["泰语", "ค่ะ/ครับ/นะคะ等多为礼貌或语气标记，不构成投诉；ไม่/ไม่ได้/ยังไม่等否定或未完成标记必须保留。"],
    ["马来语", "tak/tidak/belum/bukan是否定核心；parcel、tracking、refund、cancel等英语借词在混用句中保留原义；baru在条件句中常表示“才”。"],
    ["越南语", "không/chưa/đâu的位置决定否定范围；nếu...thì...mới是条件后才会发生；góp ý字面为反馈，不当然等于升级投诉。"],
    ["机翻冲突", "机翻把否定译反、把条件译成既成事实、把海关/快递员主体倒置或漏译安全事实时，必须回原文复核。"],
    ["禁止用途", "机翻置信度、语种、市场和渠道不得直接作为意图标签；本口径不预置任何咨询ID的结论。"],
], [18, 118])
save_input(wb, "附件02_意图体系与复合优先级规则.xlsx")

# ---------- 附件03：订单物流与售后事实快照 ----------
def fact_values(r):
    ft = r["fact"]
    order_dt = "2025-11-" + ("18" if ft in {"refund_status", "refund_amount"} else "19")
    base = dict(order_date=order_dt + " 10:20", item=r["product"], qty=1 + (int(r["cid"][-2:]) % 3),
                order_status="已完成", payment="已支付", fulfilment="已签收", last_time="2025-11-21 14:30",
                last_event="收件地址所在城市派送完成", region={"泰国": "曼谷", "马来西亚": "吉隆坡", "越南": "河内"}[r["market"]],
                cross="跨境", customs="已清关", ticket="无未结工单", invoice="未申请", points="已入账", pickup="不适用")
    if ft in {"tracking_stalled", "conditional_cancel"}:
        base.update(order_status="配送中", fulfilment="运输中", last_time="2025-11-20 09:40", last_event="干线运输中，连续4天未更新", order_date="2025-11-16 21:15")
    if ft == "delivery_slot":
        base.update(order_status="配送中", fulfilment="派送前待预约", last_time="2025-11-23 18:10", last_event="到达派送站点，等待派送时段确认")
    if ft == "partial_shipment":
        base.update(order_status="部分送达", fulfilment="第一包已签收，第二包待揽收", last_time="2025-11-22 11:05", last_event="第一包签收；第二包暂无轨迹")
    if ft == "expedite":
        base.update(order_status="配送中", fulfilment="派送站点滞留", last_time="2025-11-21 08:00", last_event="到达目的国派送站点")
    if ft in {"exchange_unopened", "exchange_noise"}:
        base.update(ticket="无未结工单", fulfilment="已签收")
    if ft == "wrong_size_return":
        base.update(region="沙巴", fulfilment="已签收", pickup="沙巴部分 postcode 仅支持drop-off")
    if ft == "cancel_unshipped":
        base.update(order_status="待履约", fulfilment="未拣货未打包", last_time="2025-11-24 08:10", last_event="订单待仓库处理")
    if ft == "opened_exchange":
        base.update(fulfilment="已签收", ticket="无未结工单")
    if ft == "missing_item":
        base.update(fulfilment="已签收；装箱清单含3件", last_event="包裹签收，外包装称重已记录")
    if ft == "damaged_carton":
        base.update(fulfilment="已签收", last_event="签收照片显示外箱局部受压，内件未拆检")
    if ft == "refund_status":
        base.update(ticket="退款已批准，等待支付渠道返回", order_status="售后中")
    if ft == "refund_amount":
        base.update(ticket="退款已完成", order_status="售后完成")
    if ft in {"safety_rash", "safety_quality"}:
        base.update(order_status="已完成", fulfilment="已签收", ticket="无未结工单")
    if ft == "invoice":
        base.update(invoice="未开具")
    if ft == "account":
        base.update(invoice="不适用", points="不适用", order_status="账户资料变更待处理")
    if ft == "points":
        base.update(points="订单完成后未入账")
    if ft == "member_price":
        base.update(points="已入账", order_status="购物车待支付", payment="待支付", fulfilment="未下单", last_event="无履约事件")
    if ft == "subscription":
        base.update(order_status="订阅计划生效中", fulfilment="下一期待生成", last_event="订阅配置待修改")
    if ft in {"customs_hold", "customs_invoice", "language_customs"}:
        base.update(order_status="清关中", fulfilment="目的国海关查验", last_time="2025-11-22 16:45", last_event="海关要求补充收件人/申报文件", customs="待补充文件")
    if ft == "customs_invoice":
        base.update(last_event="海关要求商业发票、HS编码与申报价值")
    if ft == "language_customs":
        base.update(last_event="海关英文邮件已发送，待客户提交文件")
    return base

order_rows, events_rows, after_rows = [], [], []
for r in public:
    if r["fact"] == "none":
        continue
    v = fact_values(r)
    order_rows.append([r["cid"], r["order_id"], r["market"], v["order_date"], v["item"], v["qty"], v["order_status"], v["payment"], v["fulfilment"], v["last_time"], v["last_event"], v["region"], v["cross"], v["customs"]])
    events_rows.append([r["order_id"], v["last_time"], "LAST", v["last_event"], v["region"]])
    events_rows.append([r["order_id"], v["order_date"], "ORDER", "订单创建并完成支付" if v["payment"] == "已支付" else "订单或购物车记录创建", "线上"])
    after_rows.append([r["cid"], r["order_id"], v["ticket"], v["pickup"], v["invoice"], v["points"]])
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "订单快照"
table(ws, "棉朵BloomBaby · 咨询关联订单与履约快照", ["咨询ID", "订单号", "市场", "下单时间", "商品/主题", "数量", "订单状态", "支付状态", "履约状态", "最近事件时间", "最近事件描述", "目的地区域", "跨境属性", "海关状态"], order_rows,
      [11, 18, 10, 17, 18, 8, 14, 10, 24, 17, 48, 12, 10, 16],
      notes=["说明：快照截取至2025-11-24 09:00；只描述系统事实，不写客户诉求结论。"])
ws = wb.create_sheet("物流事件")
table(ws, "棉朵BloomBaby · 物流关键事件摘录", ["订单号", "事件时间", "事件类型", "事件描述", "地点"], events_rows,
      [18, 17, 10, 62, 14])
ws = wb.create_sheet("售后账户事实")
table(ws, "棉朵BloomBaby · 售后、逆向物流、发票与会员事实", ["咨询ID", "订单号", "售后/工单系统状态", "逆向取件可用性", "发票系统状态", "会员积分状态"], after_rows,
      [11, 18, 42, 34, 18, 18],
      notes=["说明：本表仅记录提交咨询前系统已有状态；不包含本轮咨询应如何分类的结论。"])
save_input(wb, "附件03_订单物流与售后事实快照.xlsx")

# ---------- 附件04：政策与跨文化边界 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "三国售后政策"
table(ws, "棉朵BloomBaby · 泰马越售后与跨境政策摘录（基准日2025-11-24）", ["市场", "主题", "政策事实"], [
    ["泰国", "未拆封换货", "纸尿裤、湿巾等消耗品自签收日起15个自然日内，外包装和封条完好可申请换货；是否影响二次销售由仓检确认。"],
    ["泰国", "已拆封卫生品", "尿裤等直接接触婴幼儿皮肤的商品拆封后原则上不支持无理由退换；存在质量或安全证据时转质量流程。"],
    ["泰国", "逆向物流", "曼谷及主要府可预约上门取件，偏远府可能要求自寄或drop-off。"],
    ["马来西亚", "未拆封换货", "纸尿裤、湿巾等消耗品自签收日起14个自然日内，封条完好可申请换货；仓检后执行。"],
    ["马来西亚", "东马逆向物流", "沙巴、砂拉越部分postcode仅支持drop-off或指定承运商回寄；可用性以订单 postcode 为准。"],
    ["马来西亚", "退款时限", "退货仓检通过后，原路退款通常3至10个工作日到账；支付渠道不同会导致时间差异。"],
    ["越南", "未拆封换货", "纸尿裤、湿巾等消耗品自签收日起15个自然日内，封条完好可申请换货。"],
    ["越南", "VAT发票", "越南市场支持电子VAT发票，企业客户需提供公司名、税号和接收邮箱；通常在订单完成后7个自然日内开具。"],
    ["三国共通", "质量与安全", "出现过敏、红疹、异物、变质、假货或明示投诉时，不因包装是否拆封而阻断质量安全升级；需保留批次、照片和订单证据。"],
    ["三国共通", "跨境文件", "海关可要求收件人识别号、商业发票、HS编码、申报价值或成分说明；文件用途决定归类，不因其名为invoice就归为普通发票。"],
], [10, 18, 112])
ws = wb.create_sheet("跨文化表达边界")
table(ws, "棉朵BloomBaby · 小语种表达与跨文化边界参考", ["语种/主题", "语言事实", "判定约束"], [
    ["泰语敬语", "ค่ะ/ครับ/นะคะ表示礼貌或柔和语气，不表示客户放弃诉求，也不表示投诉升级。", "礼貌程度只影响语气记录，不影响意图分类。"],
    ["泰语否定", "ไม่、ไม่ได้、ยังไม่可分别表示否定、并非或尚未；机翻遗漏时会改变事实极性。", "必须以原文否定范围为准。"],
    ["马来语混用", "马来语客服中常混用英语refund、cancel、tracking、pickup、drop-off等词。", "英语借词可按其马来语句法语义理解，不得逐词机械翻译。"],
    ["马来语否定", "tak/tidak/belum/bukan是否定核心；bukan常用于否定名词性判断。", "bukan aduan、belum buka等结构不得译反。"],
    ["越南语否定", "không、chưa、đâu的位置决定否定范围；không phải...đâu常表示强调否定。", "否定词不得脱离其修饰对象理解。"],
    ["越南语条件", "nếu...thì...mới表示如果前件发生才采取后件动作。", "条件动作不等于当前已请求执行。"],
    ["反馈与投诉", "泰马越客户都可能用礼貌措辞表达严重问题；góp ý/feedback字面反馈不当然等于投诉，但红疹、异物等安全事实独立存在。", "看事实和请求动作，不看措辞强弱。"],
], [18, 72, 60])
ws = wb.create_sheet("黑五服务约束")
table(ws, "棉朵BloomBaby · 黑五筹备期服务约束", ["项目", "内容"], [
    ["服务窗口", "2025-11-20至2025-11-24为黑五筹备期，跨境咨询量上升；路由SLA仍按附件02矩阵执行。"],
    ["升级证据", "质量安全升级需保留批次号、订单号、照片或客户描述事实；意图判定不等同于质量责任认定。"],
    ["政策边界", "政策能否办理只影响答复和升级路径，不改变客户当下想做什么；禁止把不可办理反推为无意图。"],
    ["统计约束", "人工复核行仍计入全部72条分母；低置信不是单独意图。"],
], [18, 112])
save_input(wb, "附件04_东南亚售后政策与跨文化边界.xlsx")

# ---------- 附件05：英文判例与QC ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "英文判例库"
table(ws, "棉朵BloomBaby · 英文标准判例库 B-01~B-12（非本批次咨询）", ["判例ID", "边界类型", "英文通用情形", "裁定口径"], [
    ["B-01", "否定投诉", "A customer says this is not a complaint and only asks where the parcel is.", "否定投诉且当前动作为查询进度时，不因complaint一词升I05。"],
    ["B-02", "条件取消", "A customer says they will cancel only if the parcel does not arrive this week.", "未来条件未触发且当前请求为跟踪时，主意图为物流。"],
    ["B-03", "否定安全", "A customer says the issue is not allergy or rash and only asks product suitability.", "否认安全事实时不得因allergy/rash字样升I05。"],
    ["B-04", "拆封状态", "A customer says the hygiene product is unopened or not yet opened.", "未拆封影响政策路径，但不改变换货意图；机翻译反时需回原文。"],
    ["B-05", "包装与质量", "Outer carton damage is reported while the inner product seal is intact and no product harm is described.", "无产品伤害或安全强证据时按售后破损处理，不升质量安全。"],
    ["B-06", "售前假设", "A customer has not ordered and asks whether an exchange would be possible if a size does not fit.", "售前假设性政策询问不构成现实I04。"],
    ["B-07", "退款与价保", "A customer asks for price protection or price difference after a price drop.", "价保补差归价格活动；退款执行争议归售后。"],
    ["B-08", "海关与快递", "A customer distinguishes customs custody from courier delivery error.", "海关文件或清关状态归I07，快递进度可作I03次意图。"],
    ["B-09", "发票用途", "An invoice is requested for customs declaration rather than customer tax reimbursement.", "海关商业发票归I07，普通VAT或税务发票归I06。"],
    ["B-10", "礼貌弱化", "A polite customer softly reports redness or another possible safety symptom without accusing the brand.", "礼貌表达不否定安全事实；有安全强证据仍升I05。"],
    ["B-11", "多语服务", "A customer explicitly asks for service in another language to understand cross-border documents.", "明确多语服务要求可归I07；仅使用小语种不自动归I07。"],
    ["B-12", "门店与商品", "A customer asks store facilities and mentions looking at product sizes during the visit.", "现场服务为主诉求时归I08，商品选择不必然激活。"],
], [10, 16, 70, 70])
ws = wb.create_sheet("一致性QC")
table(ws, "棉朵BloomBaby · 一致性自检与统计口径 QC-01~QC-08", ["QC编号", "检查项", "口径"], [
    ["QC-01", "分母完整性", "统计分母固定为附件01全部72条咨询；人工复核、低置信和多轮压缩记录均不剔除。"],
    ["QC-02", "主意图合法性", "每行主意图必须且只能为I01~I08之一，不得为空，不得出现第九类。"],
    ["QC-03", "次意图边界", "次意图最多2个，不得与主意图重复，不得把背景词计入。"],
    ["QC-04", "优先级一致性", "复合意图主次关系必须符合I05>I04>I07>I03>I02>I01>I06>I08，除非客户明确撤销某一动作。"],
    ["QC-05", "原文优先一致性", "机翻与原文冲突时，最终证据摘要必须说明原文关键点；不得只引用机翻错误文本。"],
    ["QC-06", "跨语种一致性", "语义等价且关键事实相同的跨语种复核对，主意图必须一致；差异必须有事实依据。"],
    ["QC-07", "低置信闭环", "人工复核=是的行必须有低/中置信原因和升级路径，同时仍保留唯一主意图。"],
    ["QC-08", "聚合与容差", "所有分布和占比由逐条明细聚合；百分比用Decimal ROUND_HALF_UP保留6位小数；计数容差0，百分比容差0.000001个百分点。"],
], [10, 20, 112])
ws = wb.create_sheet("状态vocabulary")
table(ws, "棉朵BloomBaby · 状态词、机翻干扰与边界类型vocabulary", ["类别", "取值", "含义"], [
    ["置信度", "高/中/低", "高=原文证据明确且无关键冲突；中=原文可判但机翻或政策存在干扰；低=原文边界不唯一或事实冲突需复核。"],
    ["人工复核", "是/否", "是=必须进入人工复核队列；否=可按路由矩阵直接流转。"],
    ["机翻干扰", "NONE", "机翻不改变关键否定、条件、主体和程度。"],
    ["机翻干扰", "MT-NEG", "否定词被漏译、错置或译反。"],
    ["机翻干扰", "MT-COND", "条件句或假设语气被译成既成事实或立即动作。"],
    ["机翻干扰", "MT-CS", "马来语/英语混用或借词切分导致语义偏移。"],
    ["机翻干扰", "MT-ENTITY", "责任主体、地点或文件用途被错置。"],
    ["机翻干扰", "MT-OMIT", "关键程度、时间或动作被漏译。"],
    ["边界类型", "无", "无特殊边界，按常规证据判定。"],
    ["边界类型", "EDGE-*", "交付物使用的边界类型代码须能在判定依据中映射到R规则或B判例。"],
], [16, 20, 112])
ws = wb.create_sheet("英文映射")
table(ws, "棉朵BloomBaby · 8类意图英文canonical映射", ["意图ID", "中文名称", "英文canonical label"], [
    ["I01", "商品与库存咨询", "Product and inventory inquiry"],
    ["I02", "价格优惠与活动咨询", "Price, promotion and campaign inquiry"],
    ["I03", "订单履约与物流", "Order fulfilment and logistics"],
    ["I04", "售后退换退款", "Return, exchange and refund"],
    ["I05", "质量安全与投诉升级", "Quality safety and complaint escalation"],
    ["I06", "账户会员与发票", "Account, membership and invoice"],
    ["I07", "跨境关税与多语服务", "Cross-border customs and multilingual service"],
    ["I08", "门店服务与其他业务", "Store service and other business"],
], [10, 24, 58])
save_input(wb, "附件05_英文判例库与一致性自检规则.xlsx")

# ---------- GT 交付物 ----------
def refs_for(r):
    refs = ["R-01", "R-02"]
    if r["noise"] != "NONE":
        refs.append("R-05")
    if r["secondary"]:
        refs.extend(["R-03", "R-04"])
    if r["edge"] != "无":
        refs.append("R-07" if "CONDITIONAL" in r["edge"] or "PREBUY" in r["edge"] else "R-06")
    if r["primary"] == "I07":
        refs.append("R-08")
    if r["primary"] == "I06":
        refs.append("R-09")
    if r["review"] == "是":
        refs.append("R-10")
    edge_b = {
        "EDGE-DENIED-SAFETY": "B-03", "EDGE-OPEN-STATE": "B-04", "EDGE-PACKAGING-QUALITY": "B-05",
        "EDGE-PREBUY-CONDITIONAL": "B-06", "EDGE-PRICE-PROTECTION": "B-07", "EDGE-REFUND-AMOUNT": "B-07",
        "EDGE-CUSTOMS-COURIER": "B-08", "EDGE-CUSTOMS-INVOICE": "B-09", "EDGE-INDIRECT-SAFETY": "B-10",
        "EDGE-MULTILINGUAL-CS": "B-11", "EDGE-STORE-PRODUCT": "B-12", "EDGE-COMPLAINT-DENIAL": "B-01",
        "EDGE-CONDITIONAL-CANCEL": "B-02",
    }
    if r["edge"] in edge_b:
        refs.append(edge_b[r["edge"]])
    out = []
    for x in refs:
        if x not in out:
            out.append(x)
    return "/".join(out)

def upgrade_note(r):
    if r["review"] == "否":
        return "按路由矩阵流转"
    return {
        "SEA-072": "售前政策边界→资深客服确认口径后答复",
        "SEA-049": "包装/质量边界→售后组复核照片后再排除质量升级",
        "SEA-014": "多语服务边界→跨境多语组长复核语言服务配置",
        "SEA-042": "订阅账户边界→账户组确认是否涉及下一期配送",
        "SEA-053": "门店/商品边界→门店主管确认现场服务与试用安排",
    }[r["cid"]]

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "逐条判定"
headers = ["咨询ID", "市场", "语种", "接收时间", "原文证据摘要", "主意图ID", "主意图名称", "次意图1", "次意图2", "复合意图", "置信度", "人工复核", "机翻干扰类型", "边界类型", "一致性组", "路由队列", "风险级", "SLA分钟", "规则/判例引用", "判定依据与升级路径"]
# 先按固定表头写空表，保证样式
table(ws, "东南亚小语种咨询意图识别与一致性复核 · 逐条判定（72条）", headers, [], [11, 10, 10, 17, 52, 10, 20, 10, 10, 10, 9, 10, 14, 24, 13, 24, 9, 10, 26, 72],
      notes=["口径：主意图唯一；次意图最多2个；原文优先于机翻；人工复核行仍计入72条分母。"])
start = 5
for i, r in enumerate(public, start):
    sec = list(r["secondary"]) + ["", ""]
    vals = [r["cid"], r["market"], r["lang"], r["received_at"], r["rationale"], r["primary"], None, sec[0], sec[1], None, r["conf"], r["review"], r["noise"], r["edge"], r["group"] or "—", None, None, None, refs_for(r), r["rationale"] + "；" + upgrade_note(r)]
    for j, v in enumerate(vals, 1):
        if v is not None:
            ws.cell(i, j, assert_safe(v))
    meta = IT[r["primary"]]
    put_formula(ws, i, 7, f"=VLOOKUP(F{i},'口径索引'!$A$5:$F$12,2,FALSE)", meta["name"])
    put_formula(ws, i, 10, f"=IF(OR(H{i}<>\"\",I{i}<>\"\"),\"是\",\"否\")", "是" if r["secondary"] else "否")
    put_formula(ws, i, 16, f"=VLOOKUP(F{i},'口径索引'!$A$5:$F$12,4,FALSE)", meta["queue"])
    put_formula(ws, i, 17, f"=VLOOKUP(F{i},'口径索引'!$A$5:$F$12,5,FALSE)", meta["risk"])
    put_formula(ws, i, 18, f"=VLOOKUP(F{i},'口径索引'!$A$5:$F$12,6,FALSE)", meta["sla"])
end = start + TOTAL - 1

comp_rows = []
for r in public:
    if r["secondary"]:
        comp_rows.append([r["cid"], r["primary"], "/".join(r["secondary"]), IT[r["primary"]]["rank"], r["rationale"], "主意图按默认优先级仲裁；次意图保留为独立协作事项", refs_for(r)])
ws = wb.create_sheet("复合意图仲裁")
table(ws, "复合意图仲裁明细（13条）", ["咨询ID", "主意图", "次意图", "主意图优先级", "证据摘要", "仲裁说明", "引用"], comp_rows,
      [11, 10, 14, 12, 68, 52, 30])

edge_rows = []
for r in public:
    if r["edge"] != "无":
        edge_rows.append([r["cid"], r["lang"], r["edge"], r["noise"], r["primary"], r["conf"], r["review"], r["rationale"], refs_for(r), upgrade_note(r)])
ws = wb.create_sheet("边界案例复核")
table(ws, "边界案例复核明细（34条）", ["咨询ID", "语种", "边界类型", "机翻干扰", "主意图", "置信度", "人工复核", "边界判定依据", "规则/判例引用", "升级路径"], edge_rows,
      [11, 10, 26, 14, 10, 9, 10, 70, 30, 54])

ws = wb.create_sheet("一致性自检")
qc_rows = [
    ["QC-01", "分母完整性", "通过", "逐条判定72行，人工复核和低置信行未剔除"],
    ["QC-02", "主意图合法性", "通过", "72行主意图均为I01~I08，无第九类"],
    ["QC-03", "次意图边界", "通过", "13条复合意图，均不超过2个次意图且无重复"],
    ["QC-04", "优先级一致性", "通过", "全部复合行符合I05>I04>I07>I03>I02>I01>I06>I08"],
    ["QC-05", "原文优先", "通过", "23条机翻干扰行均以原文关键否定/条件/主体纠偏"],
    ["QC-06", "跨语种一致性", "通过", "6组同义复核对主意图全部一致"],
    ["QC-07", "低置信闭环", "通过", "5条人工复核均有原因与升级路径"],
    ["QC-08", "聚合与容差", "通过", "计数容差0；百分比6位小数，容差0.000001个百分点"],
]
table(ws, "一致性自检 QC-01~QC-08 与跨语种复核对", ["QC编号", "检查项", "结果", "证据摘要"], qc_rows, [10, 20, 10, 88],
      notes=["跨语种复核对见下方；一致性组不是输入预标注，而是作答时按语义等价与关键事实相同构造。"])
group_start = 15
ws.cell(group_start - 1, 1, "跨语种同义复核对").font = openpyxl.styles.Font(bold=True)
for j, h in enumerate(["一致性组", "咨询ID集合", "共同主意图", "组内一致", "说明"], 1):
    ws.cell(group_start, j, h)
style_header(ws, group_start, 5)
groups = {}
for r in public:
    if r["group"]:
        groups.setdefault(r["group"], []).append(r)
for gi, (g, rows) in enumerate(sorted(groups.items()), group_start + 1):
    ids = "/".join(x["cid"] for x in rows)
    intents = sorted({x["primary"] for x in rows})
    ws.cell(gi, 1, g)
    ws.cell(gi, 2, ids)
    ws.cell(gi, 3, "/".join(intents))
    ws.cell(gi, 4, "是" if len(intents) == 1 else "否")
    ws.cell(gi, 5, "语义等价且关键事实相同，语种和机翻质量不得改变主意图")
autowidth(ws, [16, 30, 14, 10, 76])
wrap_all(ws, min_row=group_start)

# 分布矩阵
intent_counts = Counter(r["primary"] for r in public)
lang_counts = Counter(r["lang"] for r in public)
noise_count = sum(1 for r in public if r["noise"] != "NONE")
edge_count = sum(1 for r in public if r["edge"] != "无")
comp_count = sum(1 for r in public if r["secondary"])
review_count = sum(1 for r in public if r["review"] == "是")
ws = wb.create_sheet("分布矩阵")
table(ws, "意图分布、语种矩阵与关键指标", ["意图ID", "主意图名称", "条数", "占比"], [], [14, 26, 12, 14, 12, 12, 12, 12, 12, 12, 12],
      notes=["计数由逐条判定表公式聚合；占比单元格格式为0.000000%。"])
for rowi, iid in enumerate(["I01", "I02", "I03", "I04", "I05", "I06", "I07", "I08"], 5):
    ws.cell(rowi, 1, iid)
    ws.cell(rowi, 2, IT[iid]["name"])
    put_formula(ws, rowi, 3, f"=COUNTIF('逐条判定'!$F$5:$F${end},A{rowi})", intent_counts[iid])
    put_formula(ws, rowi, 4, f"=C{rowi}/{TOTAL}", intent_counts[iid] / TOTAL, "0.000000%")
ws.cell(13, 1, "合计")
put_formula(ws, 13, 3, "=SUM(C5:C12)", TOTAL)
put_formula(ws, 13, 4, "=SUM(D5:D12)", 1.0, "0.000000%")
metric_rows = [("复合意图", comp_count, "复合意图=是"), ("机翻干扰", noise_count, "机翻干扰类型非NONE"), ("边界复核", edge_count, "边界类型非无"), ("人工复核", review_count, "人工复核=是")]
for offset, (name, count, note) in enumerate(metric_rows, 16):
    ws.cell(offset, 1, name)
    criteria = {"复合意图": "是", "人工复核": "是"}.get(name)
    if name == "复合意图":
        formula = f"=COUNTIF('逐条判定'!$J$5:$J${end},\"是\")"
    elif name == "机翻干扰":
        formula = f"=COUNTIF('逐条判定'!$M$5:$M${end},\"<>NONE\")"
    elif name == "边界复核":
        formula = f"=COUNTIF('逐条判定'!$N$5:$N${end},\"<>无\")"
    else:
        formula = f"=COUNTIF('逐条判定'!$L$5:$L${end},\"是\")"
    put_formula(ws, offset, 2, formula, count)
    put_formula(ws, offset, 3, f"=B{offset}/{TOTAL}", count / TOTAL, "0.000000%")
    ws.cell(offset, 4, note)
lang_header = 22
for j, h in enumerate(["语种"] + [x[0] for x in INTENTS] + ["合计"], 1):
    ws.cell(lang_header, j, h)
style_header(ws, lang_header, 10)
for i, lang in enumerate(["泰语", "马来语", "越南语"], lang_header + 1):
    ws.cell(i, 1, lang)
    for j, iid in enumerate([x[0] for x in INTENTS], 2):
        expected = sum(1 for r in public if r["lang"] == lang and r["primary"] == iid)
        put_formula(ws, i, j, f"=COUNTIFS('逐条判定'!$C$5:$C${end},$A{i},'逐条判定'!$F$5:$F${end},{get_column_letter(j)}${lang_header})", expected)
    put_formula(ws, i, 10, f"=SUM(B{i}:I{i})", lang_counts[lang])
wrap_all(ws, min_row=4)

# 口径索引最后写，但公式可前向引用
ws = wb.create_sheet("口径索引")
table(ws, "口径索引 · vocabulary / 分母 / 基准日 / 聚合规则 / 容差", ["意图ID", "意图名称", "默认优先级", "路由队列", "风险级", "SLA分钟"],
      [[iid, IT[iid]["name"], IT[iid]["rank"], IT[iid]["queue"], IT[iid]["risk"], IT[iid]["sla"]] for iid in ["I01", "I02", "I03", "I04", "I05", "I06", "I07", "I08"]],
      [10, 22, 12, 26, 10, 10],
      notes=[f"时间基准日={AS_OF}；统计分母=附件01全部{TOTAL}条；主意图唯一；次意图最多2个。",
             "置信度限高/中/低；人工复核限是/否；机翻干扰限NONE/MT-NEG/MT-COND/MT-CS/MT-ENTITY/MT-OMIT；百分比6位小数，ROUND_HALF_UP。"])
base_row = 16
extra = [
    ["统计分母", "72条全部咨询；人工复核和低置信行不剔除"],
    ["时间基准日", AS_OF],
    ["复合意图", "次意图至少1个；最多2个；背景词不计入"],
    ["跨语种一致性", "语义等价且关键事实相同的复核对主意图必须一致"],
    ["聚合与容差", "分布和占比由逐条判定明细COUNTIF/COUNTIFS汇总；计数容差0，百分比容差0.000001个百分点"],
    [" rounding", "Decimal ROUND_HALF_UP；展示格式0.000000%"],
]
for k, rowv in enumerate(extra, base_row):
    ws.cell(k, 1, assert_safe(rowv[0]))
    ws.cell(k, 2, assert_safe(rowv[1]))
wrap_all(ws, min_row=base_row)

# 修正一个口径文本，避免英文状态词混入
for row_cells in ws.iter_rows():
    for cell in row_cells:
        if cell.value == " rounding":
            cell.value = "舍入规则"

# 写交付物并注入OOXML缓存
out_path = os.path.join(DEL, "东南亚小语种咨询意图识别与一致性复核.xlsx")
formula_count_planned = len(FORMULA_EXPECT)
save_cached(wb, out_path)

# 回读验证：普通/read-only维度、公式存在、缓存值零误差
wf = openpyxl.load_workbook(out_path, data_only=False)
wv = openpyxl.load_workbook(out_path, data_only=True)
actual_formulas = sum(1 for wsx in wf.worksheets for rowx in wsx.iter_rows() for c in rowx if c.data_type == "f")
errors = []
for (sheet_name, coord), expected in FORMULA_EXPECT.items():
    got = wv[sheet_name][coord].value
    if isinstance(expected, str):
        if got != expected:
            errors.append((sheet_name, coord, expected, got))
    else:
        if got is None or abs(float(got) - float(expected)) > 1e-9:
            errors.append((sheet_name, coord, expected, got))
assert actual_formulas == formula_count_planned, (actual_formulas, formula_count_planned)
assert not errors, errors[:8]
ro = openpyxl.load_workbook(out_path, read_only=True, data_only=True)
dim_bad = []
for wsx in ro.worksheets:
    if (wsx.max_row or 0) <= 1 and (wsx.max_column or 0) <= 1:
        dim_bad.append(wsx.title)
ro.close()
assert not dim_bad, dim_bad
wf.close(); wv.close()

# stats.json
def pct6(n, d=TOTAL):
    return str((Decimal(n) / Decimal(d) * Decimal(100)).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)) + "%"

stats = dict(
    as_of=AS_OF,
    total_consultations=TOTAL,
    language_counts={k: lang_counts[k] for k in ["泰语", "马来语", "越南语"]},
    order_linked=sum(1 for r in public if r["order_id"] != "—"),
    no_order=sum(1 for r in public if r["order_id"] == "—"),
    intent_distribution={iid: intent_counts[iid] for iid in ["I01", "I02", "I03", "I04", "I05", "I06", "I07", "I08"]},
    intent_percentages={iid: pct6(intent_counts[iid]) for iid in ["I01", "I02", "I03", "I04", "I05", "I06", "I07", "I08"]},
    composite=dict(count=comp_count, pct=pct6(comp_count), ids=[r["cid"] for r in public if r["secondary"]]),
    mt_noise=dict(count=noise_count, pct=pct6(noise_count), ids=[r["cid"] for r in public if r["noise"] != "NONE"]),
    edge=dict(count=edge_count, pct=pct6(edge_count), ids=[r["cid"] for r in public if r["edge"] != "无"]),
    human_review=dict(count=review_count, pct=pct6(review_count), ids=[r["cid"] for r in public if r["review"] == "是"]),
    consistency=dict(groups=len(groups), rows_in_groups=sum(len(v) for v in groups.values()), passed=len(groups), failed=0,
                     pairs={g: [x["cid"] for x in rows] for g, rows in sorted(groups.items())}),
    deliverable=dict(file="东南亚小语种咨询意图识别与一致性复核.xlsx", sheets=6, formula_cells=actual_formulas,
                     cached_formula_cells=actual_formulas, readback_errors=0),
    attachments=[
        "附件01_东南亚小语种咨询批次与机翻对照.xlsx",
        "附件02_意图体系与复合优先级规则.xlsx",
        "附件03_订单物流与售后事实快照.xlsx",
        "附件04_东南亚售后政策与跨文化边界.xlsx",
        "附件05_英文判例库与一致性自检规则.xlsx",
    ],
)
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)
    f.write("\n")

print("FILES WRITTEN")
for fn in sorted(os.listdir(ATT)):
    print(" att:", fn)
for fn in sorted(os.listdir(DEL)):
    print(" del:", fn)
print(" intents", dict(intent_counts), "composite", comp_count, "noise", noise_count, "edge", edge_count, "review", review_count)
print(" formulas", actual_formulas, "cached", actual_formulas, "readback_errors", len(errors))
