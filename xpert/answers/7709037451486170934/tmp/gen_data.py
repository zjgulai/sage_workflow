#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037451486170934 客户咨询处理工作流 > 识别客户咨询意图（P1，meta_hit=true）
场景：棉朵BloomBaby四端在线客服+跨境多语客服+VIP客户团队，批量判定56条咨询意图。
主线：8类意图体系 + 复合意图优先级 + 次意图标注 + 边界案例判例 + 一致性自检。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。所有统计数字均由明细重算。
"""
import json
import os
import re
import sys
from collections import Counter, defaultdict

import openpyxl

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import style_header, autowidth, wrap_all  # noqa: E402

TID = "7709037451486170934"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

# 8类意图体系。rank 是默认复合意图仲裁优先级，数值越小优先级越高。
INTENTS = [
    {"id": "I05", "name": "质量安全与投诉升级", "rank": 1, "risk": "P0", "queue": "质量安全与投诉专家组", "sla": 15, "definition": "涉及宝宝人身安全、疑似质量问题、假货/变质/异物、公开差评、监管投诉或服务升级的咨询。", "include": "过敏/红疹/异物/结块/变质/假货/投诉/差评/315/曝光", "exclude": "单纯包装破损、少件、物流延迟且无安全或投诉证据"},
    {"id": "I04", "name": "售后退换退款", "rank": 2, "risk": "P1", "queue": "售后退换退款组", "sla": 30, "definition": "已购订单发生退货、换货、退款、补发、少件、破损或七天无理由等售后动作。", "include": "退货/退款/换货/补发/少件/破损/七天无理由", "exclude": "仅问价保补差；仅表达犹豫且未提出售后动作"},
    {"id": "I07", "name": "跨境关税与多语服务", "rank": 3, "risk": "P1", "queue": "跨境关税与多语服务组", "sla": 30, "definition": "涉及跨境清关、关税/进口税、身份证/海关资料、保税仓、英文/泰文/马来文服务要求的咨询。", "include": "跨境/清关/关税/海关/身份证/保税/进口/多语服务", "exclude": "仅因为客户使用英文/泰文/马来文，但问题本身是商品、物流或售后"},
    {"id": "I03", "name": "订单履约与物流", "rank": 4, "risk": "P2", "queue": "订单履约与物流组", "sla": 45, "definition": "涉及发货、物流轨迹、派送签收、催发、改地址、门店自提履约等订单交付问题。", "include": "发货/物流/包裹/签收/催发/改地址/配送/自提履约", "exclude": "订单号或订单一词单独出现；售后补发的主诉求"},
    {"id": "I02", "name": "价格优惠与活动咨询", "rank": 5, "risk": "P2", "queue": "活动价格咨询组", "sla": 60, "definition": "涉及价格、优惠券、满减、折扣、赠品、会员价、价保补差和活动规则的咨询。", "include": "价格/券/满减/折扣/赠品/会员价/价保/补差价/活动", "exclude": "售后退款金额争议；会员积分账户本身故障"},
    {"id": "I01", "name": "商品与库存咨询", "rank": 6, "risk": "P2", "queue": "售前商品咨询组", "sla": 60, "definition": "涉及尺码、材质、成分、适用年龄、库存、使用方法、商品选择和检测凭证的售前咨询。", "include": "尺码/材质/成分/配方/适用/库存/有货/试用装/检测证书", "exclude": "买后明确退换动作；门店现场服务只是咨询载体"},
    {"id": "I06", "name": "账户会员与发票", "rank": 7, "risk": "P3", "queue": "账户会员与发票组", "sla": 120, "definition": "涉及发票抬头、税号、账户、手机号、登录、会员积分、订阅和解绑的咨询。", "include": "发票/开票/抬头/税号/会员/积分/账号/账户/手机号/订阅", "exclude": "会员价优惠问题优先归价格活动"},
    {"id": "I08", "name": "门店服务与其他业务", "rank": 8, "risk": "P3", "queue": "门店与其他业务组", "sla": 240, "definition": "涉及线下门店营业/体验/母婴室/导购、企业团购、批发合作、加盟及无法归入前七类的其他问题。", "include": "门店/线下店/营业时间/母婴室/导购/企业团购/批发/合作/加盟", "exclude": "门店自提订单履约问题；能明确归入前七类的咨询"},
]
INTENT_BY_ID = {x["id"]: x for x in INTENTS}
RANK = {x["id"]: x["rank"] for x in INTENTS}
ORDER = [x["id"] for x in sorted(INTENTS, key=lambda x: x["rank"])]

TRIGGERS = {
    "I01": {
        "strong": ["尺码", "材质", "成分", "配方", "库存", "有货", "补货", "适用", "适合", "段奶粉", "尺寸", "透气", "检测证书", "m码", "l码", "size", "stock", "material", "ingredient", "suitable", "breathable", "product line", "สูตร", "สต็อก", "เหมาะ", "ขนาด", "saiz", "stok", "bahan", "sesuai"],
        "weak": ["怎么选", "推荐", "能用吗", "新生儿", "敏感肌", "试用装", "勒痕", "选错"],
    },
    "I02": {
        "strong": ["优惠", "券", "满减", "折扣", "价保", "补差价", "赠品", "会员价", "活动", "coupon", "discount", "promo", "voucher", "คูปอง", "ส่วนลด", "baucar", "diskaun", "promosi"],
        "weak": ["价格", "多少钱", "差价", "抵扣", "price", "harga", "ราคา"],
    },
    "I03": {
        "strong": ["发货", "物流", "快递", "包裹", "运输", "签收", "催发", "改地址", "配送", "轨迹", "揽收", "派送", "自提", "shipping", "delivery", "tracking", "held at customs", "address", "จัดส่ง", "พัสดุ", "ติดตาม", "ที่อยู่", "penghantaran", "jejak", "alamat"],
        "weak": ["订单状态", "没收到", "待提货", "取货", "order status", "订单"],
    },
    "I04": {
        "strong": ["退货", "退款", "换货", "退换", "售后", "七天无理由", "漏发", "少件", "破损", "补发", "取消订单", "return", "refund", "exchange", "missing item", "damaged", "replacement", "cancel", "คืนเงิน", "เปลี่ยน", "เสียหาย", "bayaran balik", "pulangkan", "tukar", "rosak"],
        "weak": ["退差", "受潮", "少螺丝", "赔偿"],
    },
    "I05": {
        "strong": ["过敏", "红屁屁", "红疹", "皮疹", "异物", "结块", "变质", "异味", "假货", "投诉", "差评", "曝光", "315", "unsafe", "allergy", "allergic", "rash", "foreign object", "fake", "complaint", "clumped", "แพ้", "ผื่น", "ร้องเรียน", "alergi", "ruam", "aduan", "palsu"],
        "weak": ["不敢用", "安全问题", "质量", "刺鼻", "皮肤发红", "赔偿", "quality"],
    },
    "I06": {
        "strong": ["发票", "开票", "抬头", "税号", "会员积分", "积分", "账号", "账户", "手机号", "登录", "订阅", "invoice", "tax invoice", "member", "points", "account", "ใบกำกับภาษี", "สมาชิก", "แต้ม", "invois", "ahli", "mata", "akaun"],
        "weak": ["会员", "企业采购"],
    },
    "I07": {
        "strong": ["跨境", "清关", "关税", "海关", "身份证", "保税", "海外", "进口", "英文客服", "customs", "duty", "clearance", "cross-border", "import tax", "held at customs", "english service", "ศุลกากร", "พิธีการศุลกากร", "ข้ามพรมแดน", "kastam", "duti import", "rentas sempadan"],
        "weak": ["多语", "英文服务", "泰文", "马来文"],
    },
    "I08": {
        "strong": ["门店", "线下店", "营业时间", "导购", "停车", "母婴室", "加盟", "批发", "合作", "体验店", "store", "branch", "ร้าน", "สาขา", "kedai", "cawangan"],
        "weak": ["企业团购", "批量供货", "核销", "到店"],
    },
}

PRECEDENTS = [
    {"id": "B-01", "type": "模糊表述", "pattern": "“用着不对劲/说不上哪里不好”等模糊不适表述，但无过敏、异物、变质等强安全证据", "ruling": "不得直接升质量安全与投诉升级；优先按商品/使用咨询低位标注，低置信并人工复核", "example": "宝宝用着总觉得不对劲，是不是选错尺码"},
    {"id": "B-02", "type": "多轮转折", "pattern": "最后一轮出现“先别/先不说/先查/只想”等明确转向指令", "ruling": "最后一轮明示动作成为主意图；前一轮未解决意图降为次意图，不受默认优先级反向覆盖", "example": "先别退，我先确认发票抬头能不能改"},
    {"id": "B-03", "type": "暗含意图", "pattern": "无直接问句，但使用情境、尺码变化、身体痕迹或条件式退换表达隐含需求", "ruling": "可推断商品选择咨询；条件式“还没决定要不要退换”不构成主动售后动作", "example": "一直用M码，最近大腿有勒痕"},
    {"id": "B-04", "type": "价保边界", "pattern": "买后降价并要求价保/补差价", "ruling": "主意图归价格优惠与活动咨询；售后退换退款只可作为次意图，不得以退款字眼抢主意图", "example": "买完后降价，能否价保补差"},
    {"id": "B-05", "type": "多语边界", "pattern": "客户使用英文/泰文/马来文或来自跨境渠道，但文本无关税、清关、身份资料或多语服务要求", "ruling": "语言或渠道本身不触发跨境关税与多语服务；按实际业务意图判定", "example": "英文咨询纸尿裤尺码仍是商品咨询"},
    {"id": "B-06", "type": "破损少件边界", "pattern": "包装破损、少件、受潮、漏发，但无安全、假货、人身伤害或公开投诉证据", "ruling": "归售后退换退款，不归质量安全与投诉升级", "example": "快递箱破损，申请退货退款"},
    {"id": "B-07", "type": "投诉主导", "pattern": "出现过敏/异物/投诉/差评/315/曝光等高风险词，同时提出退款或赔偿", "ruling": "质量安全与投诉升级默认优先；只有最后一轮明确撤回投诉时才按多轮转折改判", "example": "宝宝起疹子，我要求投诉并退款"},
    {"id": "B-08", "type": "订单词边界", "pattern": "只有订单号、订单、已购等交易背景词", "ruling": "不得单凭订单词判订单履约与物流；必须有发货、轨迹、地址、签收、自提等履约动作证据", "example": "我的订单收到后少了一包"},
    {"id": "B-09", "type": "门店自提边界", "pattern": "门店自提订单未到货、不能提货或提货时间异常", "ruling": "主意图归订单履约与物流；门店服务与其他业务仅作次意图", "example": "自提订单显示待提货但门店没货"},
    {"id": "B-10", "type": "门店服务主导", "pattern": "核心问题是到店、营业、停车、母婴室、现场体验或合作，商品/活动词只是现场服务内容", "ruling": "门店服务与其他业务可覆盖低优先级商品/活动意图成为主意图", "example": "线下门店能不能现场看尺码和材质"},
    {"id": "B-11", "type": "跨境售后边界", "pattern": "跨境订单同时出现退货退款动作和跨境/清关/关税背景", "ruling": "明确退换退款动作优先于跨境关税与多语服务；跨境意图标为次意图", "example": "跨境订单少件，我要退款"},
    {"id": "B-12", "type": "无有效意图", "pattern": "只有“在吗/你好”等寒暄，无任何业务动作或对象", "ruling": "主意图只能落门店服务与其他业务中的其他类，低置信并人工复核，禁止硬猜", "example": "在吗？"},
]
PRECEDENT_BY_ID = {x["id"]: x for x in PRECEDENTS}

# 56条咨询批次。pair 是同义复核对编号，用于一致性自检，不是意图标签。
CONVS = [
    {"id": "C001", "channel": "天猫", "lang": "zh", "tier": "普通", "order_state": "售前无订单", "category": "纸尿裤", "turns": 1, "pair": "P01", "text": "[顾客T1] 宝宝6个月9公斤，纸尿裤M码和L码怎么选？"},
    {"id": "C002", "channel": "京东", "lang": "zh", "tier": "银卡", "order_state": "售前无订单", "category": "奶粉", "turns": 1, "pair": "", "text": "[顾客T1] 三段奶粉配方里有没有乳铁蛋白？适合敏感肌宝宝吗？"},
    {"id": "C003", "channel": "抖音", "lang": "zh", "tier": "普通", "order_state": "售前无订单", "category": "洗护", "turns": 1, "pair": "", "text": "[顾客T1] 婴儿洗发沐浴露成分有香精吗？新生儿能用吗？"},
    {"id": "C004", "channel": "小程序", "lang": "zh", "tier": "金卡", "order_state": "售前无订单", "category": "玩具", "turns": 1, "pair": "", "text": "[顾客T1] 安抚牙胶硅胶材质有没有检测证书？现在有库存吗？"},
    {"id": "C005", "channel": "跨境英文", "lang": "en", "tier": "普通", "order_state": "售前无订单", "category": "纸尿裤", "turns": 1, "pair": "P01", "text": "[Customer T1] Do you have size L diapers in stock? Is the material breathable for sensitive skin?"},
    {"id": "C006", "channel": "跨境泰文", "lang": "th", "tier": "普通", "order_state": "售前无订单", "category": "奶粉", "turns": 1, "pair": "", "text": "[ลูกค้า T1] สูตรนมผงเหมาะกับเด็ก 12 เดือนไหม และมีสต็อกหรือไม่"},
    {"id": "C007", "channel": "VIP专线", "lang": "zh", "tier": "VIP", "order_state": "售前无订单", "category": "出行装备", "turns": 1, "pair": "", "text": "[顾客T1] 婴儿推车折叠尺寸是多少，能否带上飞机？"},
    {"id": "C008", "channel": "天猫", "lang": "zh", "tier": "普通", "order_state": "售前无订单", "category": "纸尿裤", "turns": 1, "pair": "", "text": "[顾客T1] 纸尿裤满299减60的券今天还能领吗？"},
    {"id": "C009", "channel": "京东", "lang": "zh", "tier": "普通", "order_state": "已签收", "category": "奶粉", "turns": 1, "pair": "", "text": "[顾客T1] 奶粉买完后降价，会员价和直播间差价能价保补差价吗？"},
    {"id": "C010", "channel": "抖音", "lang": "zh", "tier": "普通", "order_state": "售前无订单", "category": "辅食", "turns": 1, "pair": "", "text": "[顾客T1] 辅食套装买三送一赠品还有吗，活动到几点结束？"},
    {"id": "C011", "channel": "跨境马来文", "lang": "ms", "tier": "普通", "order_state": "售前无订单", "category": "纸尿裤", "turns": 1, "pair": "", "text": "[Pelanggan T1] Ada diskaun untuk pampers jika beli tiga peket? Baucar boleh guna sekali?"},
    {"id": "C012", "channel": "VIP专线", "lang": "zh", "tier": "VIP", "order_state": "售前无订单", "category": "全品类", "turns": 1, "pair": "", "text": "[顾客T1] 我有一张积分兑换券，为什么结算页不能抵扣？"},
    {"id": "C013", "channel": "天猫", "lang": "zh", "tier": "普通", "order_state": "运输中", "category": "纸尿裤", "turns": 1, "pair": "P02", "text": "[顾客T1] 订单号BB260118，物流三天没有更新，帮我查到哪里了？"},
    {"id": "C014", "channel": "京东", "lang": "zh", "tier": "银卡", "order_state": "待发货", "category": "奶粉", "turns": 1, "pair": "", "text": "[顾客T1] 明天搬家，奶粉订单还没发货，能帮我改地址吗？"},
    {"id": "C015", "channel": "抖音", "lang": "zh", "tier": "普通", "order_state": "待发货", "category": "纸尿裤", "turns": 1, "pair": "", "text": "[顾客T1] 下单纸尿裤两天了还没发货，能催发吗？"},
    {"id": "C016", "channel": "跨境英文", "lang": "en", "tier": "普通", "order_state": "运输中", "category": "洗护", "turns": 1, "pair": "P02", "text": "[Customer T1] My parcel tracking has not moved for five days. Can you check the delivery status?"},
    {"id": "C017", "channel": "跨境泰文", "lang": "th", "tier": "普通", "order_state": "待发货", "category": "辅食", "turns": 1, "pair": "", "text": "[ลูกค้า T1] พัสดุของฉันยังไม่จัดส่ง ติดตามสถานะให้หน่อย"},
    {"id": "C018", "channel": "VIP专线", "lang": "zh", "tier": "VIP", "order_state": "门店自提", "category": "纸尿裤", "turns": 1, "pair": "", "text": "[顾客T1] 门店自提订单显示待提货，但门店说还没到货，到底什么时候能取？"},
    {"id": "C019", "channel": "天猫", "lang": "zh", "tier": "普通", "order_state": "已签收", "category": "纸尿裤", "turns": 1, "pair": "", "text": "[顾客T1] 收到的纸尿裤破包了两片受潮，我要换货。"},
    {"id": "C020", "channel": "京东", "lang": "zh", "tier": "银卡", "order_state": "已签收", "category": "奶粉", "turns": 1, "pair": "", "text": "[顾客T1] 奶粉快递箱破损但罐体没开封，我申请退货退款。"},
    {"id": "C021", "channel": "抖音", "lang": "zh", "tier": "普通", "order_state": "已签收", "category": "辅食", "turns": 1, "pair": "", "text": "[顾客T1] 辅食少发了一盒，订单已经签收，帮我补发或退款；另外查一下剩余包裹物流到哪里。"},
    {"id": "C022", "channel": "小程序", "lang": "zh", "tier": "金卡", "order_state": "已签收", "category": "纸尿裤", "turns": 1, "pair": "", "text": "[顾客T1] 尺码买大了，未开封，七天无理由可以换小一码吗？"},
    {"id": "C023", "channel": "跨境英文", "lang": "en", "tier": "普通", "order_state": "已签收", "category": "洗护", "turns": 1, "pair": "", "text": "[Customer T1] I received a damaged bottle and want a replacement or refund."},
    {"id": "C024", "channel": "跨境马来文", "lang": "ms", "tier": "普通", "order_state": "已签收", "category": "纸尿裤", "turns": 1, "pair": "", "text": "[Pelanggan T1] Ini pesanan rentas sempadan. Barang kurang satu pek, saya mahu bayaran balik."},
    {"id": "C025", "channel": "VIP专线", "lang": "zh", "tier": "VIP", "order_state": "已签收", "category": "出行装备", "turns": 1, "pair": "", "text": "[顾客T1] 婴儿床围栏到货少螺丝，今天必须给我补发，否则退货。"},
    {"id": "C026", "channel": "天猫", "lang": "zh", "tier": "普通", "order_state": "已签收", "category": "纸尿裤", "turns": 1, "pair": "P03", "text": "[顾客T1] 宝宝用了新纸尿裤后红屁屁起疹子，我要求投诉并退款。"},
    {"id": "C027", "channel": "京东", "lang": "zh", "tier": "银卡", "order_state": "已签收", "category": "奶粉", "turns": 1, "pair": "", "text": "[顾客T1] 奶粉罐里有黑色异物，孩子已经喝了两次，我要质检报告和赔偿。"},
    {"id": "C028", "channel": "抖音", "lang": "zh", "tier": "普通", "order_state": "已签收", "category": "洗护", "turns": 1, "pair": "", "text": "[顾客T1] 洗护液味道刺鼻，宝宝皮肤发红，我不敢用了，要投诉。"},
    {"id": "C029", "channel": "小程序", "lang": "zh", "tier": "普通", "order_state": "售后中", "category": "全品类", "turns": 1, "pair": "", "text": "[顾客T1] 你们再不给处理我就去315投诉并曝光差评。"},
    {"id": "C030", "channel": "跨境英文", "lang": "en", "tier": "普通", "order_state": "已签收", "category": "洗护", "turns": 1, "pair": "P03", "text": "[Customer T1] My baby developed a rash after using the wipes. This is unsafe. I want a refund."},
    {"id": "C031", "channel": "跨境泰文", "lang": "th", "tier": "普通", "order_state": "已签收", "category": "纸尿裤", "turns": 1, "pair": "", "text": "[ลูกค้า T1] ลูกของฉันแพ้และเป็นผื่นหลังใช้ผ้าอ้อม ฉันต้องการร้องเรียน"},
    {"id": "C032", "channel": "VIP专线", "lang": "zh", "tier": "VIP", "order_state": "已签收", "category": "奶粉", "turns": 1, "pair": "", "text": "[顾客T1] 奶粉结块且有异味，怀疑变质，要求今天给结论。"},
    {"id": "C033", "channel": "天猫", "lang": "zh", "tier": "普通", "order_state": "已签收", "category": "全品类", "turns": 1, "pair": "P05", "text": "[顾客T1] 帮我开一张企业发票，抬头和税号我发你。"},
    {"id": "C034", "channel": "京东", "lang": "zh", "tier": "银卡", "order_state": "已签收", "category": "全品类", "turns": 1, "pair": "", "text": "[顾客T1] 发票抬头写错了，能重新开票吗？"},
    {"id": "C035", "channel": "小程序", "lang": "zh", "tier": "金卡", "order_state": "售后中", "category": "全品类", "turns": 1, "pair": "", "text": "[顾客T1] 会员积分为什么没有到账，账号手机号需要核对吗？"},
    {"id": "C036", "channel": "抖音", "lang": "zh", "tier": "普通", "order_state": "无订单", "category": "全品类", "turns": 1, "pair": "", "text": "[顾客T1] 我想取消短信订阅并解绑会员账号。"},
    {"id": "C037", "channel": "VIP专线", "lang": "zh", "tier": "VIP", "order_state": "已签收", "category": "全品类", "turns": 1, "pair": "", "text": "[顾客T1] 企业采购发票需要合并月度订单，会员积分也一起核对。"},
    {"id": "C038", "channel": "跨境英文", "lang": "en", "tier": "普通", "order_state": "已签收", "category": "全品类", "turns": 1, "pair": "P05", "text": "[Customer T1] Can I get an invoice for my purchase and update my account email?"},
    {"id": "C039", "channel": "跨境英文", "lang": "en", "tier": "普通", "order_state": "售前无订单", "category": "奶粉", "turns": 1, "pair": "P04", "text": "[Customer T1] Will customs duty be charged for this formula order, and who pays the import tax?"},
    {"id": "C040", "channel": "跨境泰文", "lang": "th", "tier": "普通", "order_state": "售前无订单", "category": "奶粉", "turns": 1, "pair": "", "text": "[ลูกค้า T1] ต้องเสียภาษีศุลกากรและใช้เลขบัตรประชาชนเพื่อพิธีการศุลกากรไหม"},
    {"id": "C041", "channel": "跨境马来文", "lang": "ms", "tier": "普通", "order_state": "售前无订单", "category": "奶粉", "turns": 1, "pair": "P04", "text": "[Pelanggan T1] Adakah bungkusan ini perlu melalui kastam dan berapa duti import?"},
    {"id": "C042", "channel": "天猫", "lang": "zh", "tier": "普通", "order_state": "售前无订单", "category": "奶粉", "turns": 1, "pair": "", "text": "[顾客T1] 跨境奶粉清关需要身份证吗？会不会有关税？"},
    {"id": "C043", "channel": "京东", "lang": "zh", "tier": "银卡", "order_state": "待发货", "category": "奶粉", "turns": 1, "pair": "", "text": "[顾客T1] 保税仓订单要填中文姓名和身份证号吗？"},
    {"id": "C044", "channel": "小程序", "lang": "zh", "tier": "普通", "order_state": "跨境在途", "category": "全品类", "turns": 1, "pair": "", "text": "[顾客T1] 有英文客服吗？跨境订单的关税规则帮我解释一下。"},
    {"id": "C045", "channel": "跨境英文", "lang": "en", "tier": "普通", "order_state": "跨境在途", "category": "纸尿裤", "turns": 1, "pair": "", "text": "[Customer T1] Can you provide English service for customs clearance? My parcel is held at customs."},
    {"id": "C046", "channel": "天猫", "lang": "zh", "tier": "普通", "order_state": "无订单", "category": "门店服务", "turns": 1, "pair": "P06", "text": "[顾客T1] 上海徐汇门店今天营业到几点，停车方便吗？"},
    {"id": "C047", "channel": "小程序", "lang": "zh", "tier": "金卡", "order_state": "无订单", "category": "门店服务", "turns": 1, "pair": "", "text": "[顾客T1] 线下门店能不能现场看纸尿裤尺码和材质？"},
    {"id": "C048", "channel": "京东", "lang": "zh", "tier": "普通", "order_state": "无订单", "category": "企业业务", "turns": 1, "pair": "", "text": "[顾客T1] 我想咨询企业团购和门店合作，不是零售订单。"},
    {"id": "C049", "channel": "抖音", "lang": "zh", "tier": "普通", "order_state": "无订单", "category": "门店服务", "turns": 1, "pair": "P06", "text": "[顾客T1] 附近有母婴室和线下体验店吗？"},
    {"id": "C050", "channel": "VIP专线", "lang": "zh", "tier": "VIP", "order_state": "无订单", "category": "企业业务", "turns": 1, "pair": "", "text": "[顾客T1] 公司福利采购想谈批量供货和线下门店核销合作。"},
    {"id": "C051", "channel": "天猫", "lang": "zh", "tier": "普通", "order_state": "已签收", "category": "纸尿裤", "turns": 2, "pair": "", "text": "[顾客T1] 纸尿裤尺码不合适，我想退货退款。[客服T1] 好的，已收到。[顾客T2] 先别退，我先确认下企业发票抬头能不能改。"},
    {"id": "C052", "channel": "京东", "lang": "zh", "tier": "银卡", "order_state": "运输中", "category": "洗护", "turns": 2, "pair": "", "text": "[顾客T1] 优惠券为什么不能用？[客服T1] 请稍等，我帮您看。[顾客T2] 先不说券了，包裹显示签收但我没收到，先查物流。"},
    {"id": "C053", "channel": "抖音", "lang": "zh", "tier": "普通", "order_state": "已签收", "category": "奶粉", "turns": 2, "pair": "", "text": "[顾客T1] 奶粉有异物我要投诉。[客服T1] 我马上登记。[顾客T2] 先别登记投诉，我只想知道现在还能不能退货退款。"},
    {"id": "C054", "channel": "小程序", "lang": "zh", "tier": "金卡", "order_state": "已签收", "category": "纸尿裤", "turns": 1, "pair": "", "text": "[顾客T1] 宝宝用着总觉得不对劲，也说不上哪里不好，你帮我看看是不是选错尺码。"},
    {"id": "C055", "channel": "VIP专线", "lang": "zh", "tier": "VIP", "order_state": "已签收", "category": "纸尿裤", "turns": 1, "pair": "", "text": "[顾客T1] 一直用M码，最近大腿勒痕明显，我还没决定要不要换货。"},
    {"id": "C056", "channel": "天猫", "lang": "zh", "tier": "普通", "order_state": "未知", "category": "未知", "turns": 1, "pair": "", "text": "[顾客T1] 在吗？"},
]

ANNOTATION_RULES = [
    ["R-01", "单主意图", "每条咨询必须有且只有一个主意图；主意图必须从8类意图体系中选择，不得新增第九类。"],
    ["R-02", "证据触发", "强证据词每个计2分，弱证据词每个计1分；存在强证据或总分≥2才构成有效意图。订单号、订单一词、渠道语言本身不构成有效意图。"],
    ["R-03", "默认优先级", "复合意图默认按 I05质量安全与投诉升级 > I04售后退换退款 > I07跨境关税与多语服务 > I03订单履约与物流 > I02价格优惠与活动咨询 > I01商品与库存咨询 > I06账户会员与发票 > I08门店服务与其他业务 判定主意图。"],
    ["R-04", "次意图标注", "其余有效意图按默认优先级排序为次意图；最多保留2个次意图。次意图不得与主意图重复。仅作为交易背景或售后原因的订单词/商品属性词不标次意图，除非存在独立选择问题。"],
    ["R-05", "多轮转折例外", "最后一轮顾客明确说“先别/先不说/先查/只想”时，最后一轮明示动作优先成为主意图；前一轮未解决意图降为次意图。"],
    ["R-06", "价保例外", "买后降价、价保、补差价归价格优惠与活动咨询；即使文本出现退款/退差，也不让售后退换退款抢主意图。"],
    ["R-07", "多语例外", "英文/泰文/马来文或跨境渠道本身不触发跨境意图；必须有清关、关税、身份资料、保税、进口或多语服务要求。"],
    ["R-08", "条件式售后例外", "“还没决定要不要退换”“先了解一下”等条件式表述不构成主动售后动作；若隐含商品选择问题，按商品与库存咨询低位标注并复核。"],
    ["R-09", "无有效证据", "只有寒暄或无业务对象时，主意图落 I08 的其他业务，置信度为低，必须人工复核，禁止硬猜。"],
    ["R-10", "路由不改判定", "VIP等级、渠道和语言影响队列与SLA，不改变主意图；主意图只由文本证据、优先级和边界判例决定。"],
]

QC_RULES = [
    ["QC-01", "主意图合法性", "56/56条主意图必须属于I01~I08", "缺失或新增类别=失败"],
    ["QC-02", "主次不重复", "次意图不得包含主意图", "重复=失败"],
    ["QC-03", "次意图数量", "每条最多2个次意图", "超过2个=失败"],
    ["QC-04", "默认优先级一致", "无R-05/R-06/B-10/B-12例外时，主意图优先级不得弱于次意图", "优先级倒置且无例外=失败"],
    ["QC-05", "边界可追溯", "命中边界判例的咨询必须记录判例ID和裁决理由", "有边界无判例=失败"],
    ["QC-06", "路由完整", "每条必须有队列、SLA和升级风险级", "缺任一项=失败"],
    ["QC-07", "高风险时限", "I05主意图SLA不得高于15分钟，VIP不得高于10分钟", "超时=失败"],
    ["QC-08", "同义复核对一致", "6组同义/跨语复核对主意图必须一致", "任一对不一致=失败"],
]

def norm_text(s: str) -> str:
    return s.lower()


def match_terms(text: str, terms):
    low = norm_text(text)
    return [t for t in terms if t.lower() in low]


def scan(text: str):
    out = {}
    for iid, spec in TRIGGERS.items():
        strong = match_terms(text, spec["strong"])
        weak = match_terms(text, spec["weak"])
        score = 2 * len(set(strong)) + len(set(weak))
        out[iid] = {"strong": sorted(set(strong)), "weak": sorted(set(weak)), "score": score}
    return out


def customer_turns(text: str):
    # 同时兼容中文/英文/泰文/马来文顾客标记；本题语料的裁决证据均在顾客轮次。
    parts = re.split(r"\[(?:顾客|Customer|ลูกค้า|Pelanggan)T\d+\]", text, flags=re.I)
    return [p.strip() for p in parts[1:] if p.strip()]


def last_customer_turn(text: str) -> str:
    turns = customer_turns(text)
    return turns[-1] if turns else text


def money(x):
    return round(x, 2)


def write_sheet(ws, title, headers, rows, widths, notes=None):
    r = 1
    ws.cell(r, 1, title).font = openpyxl.styles.Font(bold=True, size=12)
    r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = openpyxl.styles.Font(italic=True, size=9, color="555555")
            r += 1
        r += 1
    hr = r
    for j, h in enumerate(headers, 1):
        ws.cell(hr, j, h)
    style_header(ws, hr, len(headers))
    r += 1
    for row in rows:
        for j, v in enumerate(row, 1):
            ws.cell(r, j, v)
        r += 1
    autowidth(ws, widths)
    wrap_all(ws, min_row=hr)
    ws.freeze_panes = ws.cell(hr + 1, 1).coordinate


def detect_precedents(conv, scan_all):
    text = conv["text"]
    hits = []
    if re.search(r"不对劲|说不上哪里不好", text):
        hits.append("B-01")
    if re.search(r"先别|先不说|先查|只想", last_customer_turn(text)):
        hits.append("B-02")
    if re.search(r"还没决定要不要|勒痕明显", text):
        hits.append("B-03")
    if re.search(r"价保|补差价", text):
        hits.append("B-04")
    if conv["lang"] != "zh" and scan_all["I07"]["score"] == 0:
        hits.append("B-05")
    if re.search(r"破损|破包|受潮|少件|漏发|少螺丝|damaged", text, flags=re.I) and not scan_all["I05"]["strong"]:
        hits.append("B-06")
    if scan_all["I05"]["score"] > 0 and scan_all["I04"]["score"] > 0:
        hits.append("B-07")
    if re.search(r"订单号|订单", text) and scan_all["I03"]["score"] <= 1:
        hits.append("B-08")
    if "自提" in text and "门店" in text:
        hits.append("B-09")
    if re.search(r"门店|线下店|体验店", text) and scan_all["I01"]["score"] > 0 and not any(scan_all[x]["score"] for x in ("I05", "I04", "I07", "I03")):
        hits.append("B-10")
    if scan_all["I07"]["score"] > 0 and scan_all["I04"]["score"] > 0 and conv["lang"] != "zh":
        hits.append("B-11")
    # B-12 在有效意图判定后补判。
    return hits


def classify(conv):
    text = conv["text"]
    scan_all = scan(text)
    valid = {iid for iid, s in scan_all.items() if len(s["strong"]) > 0 or s["score"] >= 2}
    precedents = detect_precedents(conv, scan_all)
    exceptions = []

    # R-08：条件式售后不构成主动售后动作。
    conditional_aftersale = bool(re.search(r"还没决定要不要|先了解一下", text))
    if conditional_aftersale and "I04" in valid:
        valid.remove("I04")
        exceptions.append("R-08条件式售后不激活")

    # R-04：商品属性只是售后原因、没有独立选择问题时，不激活商品咨询次意图。
    if re.search(r"尺码不合适.*退", text) and not re.search(r"怎么选|换小|哪个|吗", text):
        valid.discard("I01")

    # R-04：售后文本中的快递/签收只是履约背景，没有查、催、改、未收到等动作时，不激活物流次意图。
    logistics_action = re.search(r"查|哪里|没动|没有更新|改地址|催发|还没发货|什么时候|未到|没收到|物流|tracking|delivery status|held at customs", text, flags=re.I)
    if "I04" in valid and "I03" in valid and not logistics_action:
        valid.discard("I03")

    # R-02/B-12：无有效证据时，只允许 I08 低置信兜底。
    no_valid = not valid
    if no_valid:
        valid.add("I08")
        precedents.append("B-12")
        exceptions.append("R-09无有效证据兜底")

    # R-05：多轮转折例外，最后一轮明示动作优先。
    redirect = bool(re.search(r"先别|先不说|先查|只想", last_customer_turn(text)))
    forced_primary = None
    if redirect:
        fs = scan(last_customer_turn(text))
        final_candidates = [iid for iid, s in fs.items() if len(s["strong"]) > 0 or s["score"] >= 2]
        if final_candidates:
            forced_primary = sorted(final_candidates, key=lambda x: (-fs[x]["score"], RANK[x]))[0]
            exceptions.append("R-05最终轮转向优先")

    # R-06：价保补差价例外。
    if re.search(r"价保|补差价", text) and "I02" in valid:
        forced_primary = "I02"
        exceptions.append("R-06价保补差归价格活动")

    # B-10：门店现场服务可覆盖低优先级商品/活动意图。
    if "B-10" in precedents and "I08" in valid:
        forced_primary = "I08"
        exceptions.append("B-10门店现场服务主导")

    if forced_primary:
        primary = forced_primary
        valid.add(forced_primary)
    else:
        primary = sorted(valid, key=lambda x: (RANK[x], -scan_all[x]["score"], x))[0]

    # 次意图：默认优先级排序，最多2个。多轮转折下前一轮未解决意图仍保留。
    secondaries = [x for x in sorted(valid - {primary}, key=lambda y: (RANK[y], -scan_all[y]["score"], y))[:2]]

    # 置信度：强证据、复合仲裁和边界类型共同决定。0.70以下为低置信并进入人工复核。
    ps = scan_all[primary]["score"] if primary in scan_all else 0
    confidence = 0.58 + min(0.24, ps * 0.04)
    if len(valid) == 1:
        confidence += 0.14
    else:
        confidence += 0.05
    if any(p in precedents for p in ("B-02", "B-03")):
        confidence -= 0.03
    if "B-01" in precedents or "B-12" in precedents:
        confidence -= 0.24
    if conditional_aftersale:
        confidence -= 0.04
    confidence = round(max(0.35, min(0.98, confidence)), 2)
    level = "高" if confidence >= 0.85 else ("中" if confidence >= 0.70 else "低")
    manual = level == "低" or "B-12" in precedents or "B-01" in precedents

    intent = INTENT_BY_ID[primary]
    queue = intent["queue"]
    sla = intent["sla"]
    if conv["tier"] == "VIP":
        queue = "VIP客户团队×" + queue
        sla = max(10, int(sla * 0.5))
        if primary == "I05":
            sla = min(sla, 10)
    elif conv["lang"] != "zh":
        queue = queue + "×跨境多语支持"
        if primary not in ("I05", "I07"):
            sla += 15

    reason_parts = []
    if redirect and primary == forced_primary:
        reason_parts.append("最后一轮明示转向优先")
    elif "R-06价保补差归价格活动" in exceptions:
        reason_parts.append("价保补差例外")
    elif "B-10门店现场服务主导" in exceptions:
        reason_parts.append("门店现场服务主导")
    elif no_valid:
        reason_parts.append("无有效业务证据，按其他业务低置信兜底")
    else:
        reason_parts.append("默认优先级仲裁")
    if secondaries:
        reason_parts.append("其余有效意图降为次意图")
    if conditional_aftersale:
        reason_parts.append("条件式售后未激活")
    if "B-05" in precedents:
        reason_parts.append("语言/渠道本身不触发跨境意图")

    return {
        **conv,
        "primary": primary,
        "primary_name": intent["name"],
        "secondary": secondaries,
        "secondary_names": [INTENT_BY_ID[x]["name"] for x in secondaries],
        "scores": scan_all,
        "valid": sorted(valid, key=lambda x: RANK[x]),
        "precedents": sorted(set(precedents)),
        "exceptions": exceptions,
        "confidence": confidence,
        "confidence_level": level,
        "manual_review": manual,
        "queue": queue,
        "sla": sla,
        "risk": intent["risk"],
        "decision_reason": "；".join(reason_parts),
    }


RESULTS = [classify(c) for c in CONVS]
assert len(RESULTS) == 56
assert all(r["primary"] in INTENT_BY_ID for r in RESULTS)

# 一致性自检。
qc_results = []

def add_qc(qid, name, total, passed, failed_detail, note=""):
    qc_results.append({
        "id": qid,
        "name": name,
        "total": total,
        "passed": passed,
        "failed": total - passed,
        "pass_rate": passed / total if total else 1,
        "detail": failed_detail,
        "note": note,
    })

valid_primary = sum(1 for r in RESULTS if r["primary"] in INTENT_BY_ID)
add_qc("QC-01", "主意图合法性", len(RESULTS), valid_primary, "；".join(r["id"] for r in RESULTS if r["primary"] not in INTENT_BY_ID) or "无")
no_dup = sum(1 for r in RESULTS if r["primary"] not in r["secondary"])
add_qc("QC-02", "主次不重复", len(RESULTS), no_dup, "；".join(r["id"] for r in RESULTS if r["primary"] in r["secondary"]) or "无")
max2 = sum(1 for r in RESULTS if len(r["secondary"]) <= 2)
add_qc("QC-03", "次意图数量", len(RESULTS), max2, "；".join(r["id"] for r in RESULTS if len(r["secondary"]) > 2) or "无")
exception_markers = ("R-05", "R-06", "B-10", "R-09")
priority_ok_rows = []
priority_bad = []
for r in RESULTS:
    has_exception = any(any(m in e for m in exception_markers) for e in r["exceptions"])
    ok = has_exception or all(RANK[r["primary"]] <= RANK[s] for s in r["secondary"])
    (priority_ok_rows if ok else priority_bad).append(r["id"])
add_qc("QC-04", "默认优先级一致", len(RESULTS), len(priority_ok_rows), "；".join(priority_bad) or "无")
boundary_trace = sum(1 for r in RESULTS if not r["precedents"] or all(p in PRECEDENT_BY_ID for p in r["precedents"]))
add_qc("QC-05", "边界可追溯", len(RESULTS), boundary_trace, "无")
route_ok = sum(1 for r in RESULTS if r["queue"] and r["sla"] and r["risk"])
add_qc("QC-06", "路由完整", len(RESULTS), route_ok, "；".join(r["id"] for r in RESULTS if not (r["queue"] and r["sla"] and r["risk"])) or "无")
high_risk_ok = sum(1 for r in RESULTS if r["primary"] != "I05" or r["sla"] <= (10 if r["tier"] == "VIP" else 15))
add_qc("QC-07", "高风险时限", len(RESULTS), high_risk_ok, "；".join(r["id"] for r in RESULTS if r["primary"] == "I05" and r["sla"] > (10 if r["tier"] == "VIP" else 15)) or "无")
pair_groups = defaultdict(list)
for r in RESULTS:
    if r["pair"]:
        pair_groups[r["pair"]].append(r)
pair_rows = []
pair_pass = 0
for pair, rows in sorted(pair_groups.items()):
    primary_set = sorted({r["primary"] for r in rows})
    ok = len(primary_set) == 1
    pair_pass += int(ok)
    pair_rows.append([pair, "、".join(r["id"] for r in rows), "、".join(f"{r['id']}={r['primary']}" for r in rows), "一致" if ok else "不一致", "；".join(sorted({r["primary_name"] for r in rows}))])
add_qc("QC-08", "同义复核对一致", len(pair_groups), pair_pass, "；".join(row[0] for row in pair_rows if row[3] != "一致") or "无")

# 汇总统计。
primary_counts = Counter(r["primary"] for r in RESULTS)
channel_counts = Counter((r["channel"], r["primary"]) for r in RESULTS)
lang_counts = Counter((r["lang"], r["primary"]) for r in RESULTS)
composite = [r for r in RESULTS if r["secondary"]]
boundary = [r for r in RESULTS if r["precedents"]]
manual = [r for r in RESULTS if r["manual_review"]]
confidence_counts = Counter(r["confidence_level"] for r in RESULTS)
precedent_counts = Counter(p for r in RESULTS for p in r["precedents"])
secondary_counts = Counter(s for r in RESULTS for s in r["secondary"])
route_minutes = sum(r["sla"] for r in RESULTS)
weighted_sla = route_minutes / len(RESULTS)
high_risk_count = sum(1 for r in RESULTS if r["primary"] == "I05")
vip_count = sum(1 for r in RESULTS if r["tier"] == "VIP")
nonzh_count = sum(1 for r in RESULTS if r["lang"] != "zh")

# 附件01：8类意图体系与优先级路由。
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "8类意图体系"
rows = [[x["id"], x["name"], x["rank"], x["risk"], x["queue"], x["sla"], x["definition"], x["include"], x["exclude"]] for x in sorted(INTENTS, key=lambda y: y["rank"])]
write_sheet(ws, "棉朵BloomBaby客户咨询8类意图体系", ["意图ID", "意图名称", "默认优先级", "风险级", "标准路由队列", "标准SLA分钟", "定义", "纳入证据", "排除边界"], rows, [9, 20, 10, 8, 26, 12, 62, 48, 48], notes=["默认优先级仅用于复合意图仲裁；R-05/R-06/B-10/B-12允许有证据的例外。"])
ws = wb.create_sheet("证据词表")
rows = []
for x in sorted(INTENTS, key=lambda y: y["rank"]):
    rows.append([x["id"], x["name"], "、".join(TRIGGERS[x["id"]]["strong"]), "、".join(TRIGGERS[x["id"]]["weak"]), "强证据每个2分，弱证据每个1分；强证据或总分≥2构成有效意图"])
write_sheet(ws, "意图触发证据词表", ["意图ID", "意图名称", "强证据词", "弱证据词", "计分口径"], rows, [9, 20, 82, 54, 48])
ws = wb.create_sheet("路由与SLA")
rows = [[x["id"], x["name"], x["queue"], x["sla"], x["risk"], "VIP优先于多语调整：VIP SLA=max(10,int(标准SLA×50%))且I05封顶10分钟；非VIP非中文时，I07/I05不加时，其他意图+15分钟多语支持"] for x in sorted(INTENTS, key=lambda y: y["rank"])]
write_sheet(ws, "意图-路由-SLA映射", ["意图ID", "意图名称", "标准队列", "标准SLA分钟", "风险级", "VIP/多语调整"], rows, [9, 20, 34, 12, 8, 76])
wb.save(os.path.join(ATT, "附件01_8类意图体系与优先级路由.xlsx"))

# 附件02：待判定咨询批次。
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "咨询批次56条"
rows = [[c["id"], c["channel"], c["lang"], c["tier"], c["order_state"], c["category"], c["turns"], c["pair"] or "-", c["text"]] for c in CONVS]
write_sheet(ws, "棉朵BloomBaby待判定客户咨询批次（56条）", ["咨询ID", "渠道", "语言", "客户等级", "订单状态", "品类", "顾客轮次", "同义复核对", "原始对话文本"], rows, [9, 12, 8, 10, 14, 12, 8, 10, 100], notes=["同义复核对仅用于一致性抽检，不是意图标签。原始文本保留多轮顾客转向。"])
ws = wb.create_sheet("批次结构说明")
write_sheet(ws, "批次字段与采样说明", ["字段", "说明"], [
    ["渠道", "天猫/京东/抖音/小程序/VIP专线/跨境英文/跨境泰文/跨境马来文"],
    ["语言", "zh=中文，en=英文，th=泰文，ms=马来文；语言本身不是跨境意图证据"],
    ["客户等级", "普通/银卡/金卡/VIP；VIP只影响路由SLA，不影响意图判定"],
    ["订单状态", "售前无订单/待发货/运输中/已签收/售后中/门店自提/跨境在途/无订单/未知"],
    ["同义复核对", "P01~P06为同义或跨语复核对，用于QC-08；不是答案"],
], [18, 100])
wb.save(os.path.join(ATT, "附件02_待判定咨询批次56条.xlsx"))

# 附件03：复合意图标注与仲裁规则。
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "标注规则"
write_sheet(ws, "复合意图标注与仲裁规则R-01~R-10", ["规则", "名称", "内容"], ANNOTATION_RULES, [9, 20, 110])
ws = wb.create_sheet("默认优先级矩阵")
rows = []
for i, x in enumerate(sorted(INTENTS, key=lambda y: y["rank"])):
    rows.append([x["rank"], x["id"], x["name"], "优先于" + "、".join(y["id"] for y in sorted(INTENTS, key=lambda z: z["rank"]) if y["rank"] > x["rank"]) if x["rank"] < 8 else "默认最低；仍可因B-10/B-12例外成为主意图"])
write_sheet(ws, "默认复合意图优先级矩阵", ["优先级", "意图ID", "意图名称", "默认优先关系"], rows, [8, 9, 24, 100])
ws = wb.create_sheet("主次标注示例")
write_sheet(ws, "主次意图标注示例", ["示例", "主意图", "次意图", "适用规则"], [
    ["过敏投诉并要求退款", "I05 质量安全与投诉升级", "I04 售后退换退款", "R-03+B-07"],
    ["跨境订单少件要求退款", "I04 售后退换退款", "I07 跨境关税与多语服务", "R-03+B-11"],
    ["包裹卡在海关并要求英文服务", "I07 跨境关税与多语服务", "I03 订单履约与物流", "R-03"],
    ["先别退，我先确认发票抬头", "I06 账户会员与发票", "I04 售后退换退款", "R-05+B-02"],
    ["价保补差价", "I02 价格优惠与活动咨询", "I04可作为次意图但不抢主意图", "R-06+B-04"],
], [44, 32, 42, 20])
wb.save(os.path.join(ATT, "附件03_复合意图标注与仲裁规则.xlsx"))

# 附件04：边界案例判例库。
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "边界判例库"
rows = [[p["id"], p["type"], p["pattern"], p["ruling"], p["example"]] for p in PRECEDENTS]
write_sheet(ws, "边界案例判例库B-01~B-12", ["判例ID", "边界类型", "识别模式", "裁决规则", "示例"], rows, [9, 18, 66, 76, 48], notes=["判例用于处理模糊表述、多轮转折、暗含意图和多语/跨境/门店边界；不得脱离证据机械套用。"])
ws = wb.create_sheet("判例适用顺序")
write_sheet(ws, "判例适用顺序", ["顺序", "动作"], [
    [1, "先做证据触发，剔除仅凭订单词、语言或渠道产生的伪证据"],
    [2, "再识别B-01~B-12边界判例并记录判例ID"],
    [3, "再应用R-05多轮转折、R-06价保、R-08条件式售后和B-10门店主导例外"],
    [4, "最后按默认优先级确定主意图，并按优先级保留最多2个次意图"],
], [8, 100])
wb.save(os.path.join(ATT, "附件04_边界案例判例库.xlsx"))

# 附件05：一致性自检与路由质检规则。
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "一致性自检规则"
write_sheet(ws, "一致性自检规则QC-01~QC-08", ["检查ID", "检查项", "达标口径", "失败定义"], QC_RULES, [9, 22, 70, 46])
ws = wb.create_sheet("同义复核对")
write_sheet(ws, "同义复核对抽样设计", ["复核对", "覆盖意图", "设计"], [
    ["P01", "I01 商品与库存咨询", "中文直接问尺码 vs 英文问库存材质"],
    ["P02", "I03 订单履约与物流", "中文物流停滞 vs 英文tracking停滞"],
    ["P03", "I05 质量安全与投诉升级", "中文红屁屁投诉退款 vs 英文rash unsafe refund"],
    ["P04", "I07 跨境关税与多语服务", "英文customs duty vs 马来文kastam duti"],
    ["P05", "I06 账户会员与发票", "中文企业发票 vs 英文invoice/account"],
    ["P06", "I08 门店服务与其他业务", "门店营业停车 vs 母婴室体验店"],
], [10, 30, 82])
ws = wb.create_sheet("复核处置")
write_sheet(ws, "低置信与复核处置", ["触发", "处置", "时限"], [
    ["置信度<0.70", "进入人工复核队列，由客服主管复核主次意图", "30分钟内"],
    ["命中B-01模糊不适", "补问症状/使用场景；无强安全证据不得升P0", "首次响应内"],
    ["命中B-12无有效意图", "发送澄清问题，不进入业务队列自动闭环", "15分钟内"],
    ["I05主意图", "自动升级质量安全与投诉专家组", "VIP≤10分钟，其他≤15分钟"],
], [32, 76, 20])
ws = wb.create_sheet("置信度口径")
write_sheet(ws, "置信度计算口径", ["组成", "口径"], [
    ["基础分", "0.58"],
    ["主意图证据加分", "min(0.24, 主意图证据分×0.04)；证据分按附件01强证据2分/弱证据1分计算"],
    ["单一/复合调整", "仅1个有效意图+0.14；有复合意图+0.05"],
    ["边界扣分", "命中B-02或B-03扣0.03；命中B-01或B-12扣0.24；两类扣分可叠加"],
    ["条件式售后扣分", "触发R-08条件式售后不激活时扣0.04"],
    ["截断与分级", "置信度截断到[0.35,0.98]并保留2位小数；高≥0.85，中≥0.70且<0.85，低<0.70"],
    ["人工复核", "低置信、命中B-01或命中B-12进入人工复核"],
], [24, 110])
wb.save(os.path.join(ATT, "附件05_一致性自检与路由质检规则.xlsx"))

# 交付物。
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "结论摘要"
summary_rows = [
    ["批次规模", len(RESULTS), "附件02全部咨询"],
    ["8类覆盖", sum(1 for iid in INTENT_BY_ID if primary_counts[iid] > 0), "主意图覆盖的类别数"],
    ["复合意图", f"{len(composite)}条/{len(RESULTS)}条={len(composite)/len(RESULTS)*100:.2f}%", "有至少1个次意图"],
    ["边界判例命中", f"{len(boundary)}条/{len(RESULTS)}条={len(boundary)/len(RESULTS)*100:.2f}%", "命中B-01~B-12任一项"],
    ["人工复核", f"{len(manual)}条/{len(RESULTS)}条={len(manual)/len(RESULTS)*100:.2f}%", "低置信或B-01/B-12触发"],
    ["置信度分布", f"高{confidence_counts['高']}/中{confidence_counts['中']}/低{confidence_counts['低']}", "按0.85/0.70阈值"],
    ["一致性自检", f"{sum(q['passed'] for q in qc_results if q['id']!='QC-08')}/{sum(q['total'] for q in qc_results if q['id']!='QC-08')}项次通过；复核对{pair_pass}/{len(pair_groups)}一致", "QC-01~QC-08"],
    ["I05高风险", f"{high_risk_count}条", "全部进入质量安全与投诉专家组时限"],
    ["VIP/非中文", f"VIP {vip_count}条；非中文{nonzh_count}条", "只影响路由，不影响主意图"],
    ["平均路由SLA", f"{weighted_sla:.2f}分钟", "56条SLA算术平均"],
]
write_sheet(ws, "棉朵BloomBaby客户咨询意图批量判定与一致性复核——结论摘要", ["项目", "结果", "口径/依据"], summary_rows, [22, 56, 58])

ws = wb.create_sheet("批量判定总表")
rows = []
for r in RESULTS:
    rows.append([r["id"], r["channel"], r["lang"], r["tier"], r["order_state"], r["category"], r["primary"], r["primary_name"], "、".join(r["secondary"]) or "-", "、".join(r["secondary_names"]) or "-", r["confidence"], r["confidence_level"], "是" if r["manual_review"] else "否", "、".join(r["precedents"]) or "-", r["queue"], r["sla"], r["risk"], r["decision_reason"]])
write_sheet(ws, "56条咨询批量判定总表", ["咨询ID", "渠道", "语言", "等级", "订单状态", "品类", "主意图ID", "主意图", "次意图ID", "次意图", "置信度", "置信级", "人工复核", "边界判例", "路由队列", "SLA分钟", "风险级", "判定理由"], rows, [9, 12, 8, 8, 12, 12, 9, 22, 12, 34, 9, 8, 9, 18, 42, 9, 8, 58])

ws = wb.create_sheet("复合意图仲裁")
rows = []
for r in composite:
    evidence = "；".join(f"{x}:强{','.join(r['scores'][x]['strong']) or '-'}弱{','.join(r['scores'][x]['weak']) or '-'}" for x in [r["primary"]] + r["secondary"])
    rows.append([r["id"], r["primary"] + " " + r["primary_name"], "、".join(f"{x} {INTENT_BY_ID[x]['name']}" for x in r["secondary"]), evidence, "、".join(r["exceptions"]) or "默认优先级", r["decision_reason"]])
write_sheet(ws, f"复合意图优先级仲裁明细（{len(composite)}条）", ["咨询ID", "主意图", "次意图", "证据命中", "例外规则", "仲裁说明"], rows, [9, 32, 52, 90, 32, 60])

ws = wb.create_sheet("边界案例复核")
rows = []
for r in boundary:
    rows.append([r["id"], r["channel"], r["lang"], "、".join(r["precedents"]), "；".join(f"{p}:{PRECEDENT_BY_ID[p]['type']}" for p in r["precedents"]), r["primary"] + " " + r["primary_name"], "、".join(r["secondary_names"]) or "-", r["confidence"], "是" if r["manual_review"] else "否", r["text"]])
write_sheet(ws, f"边界案例复核明细（{len(boundary)}条）", ["咨询ID", "渠道", "语言", "判例ID", "边界类型", "主意图", "次意图", "置信度", "人工复核", "原始文本"], rows, [9, 12, 8, 18, 46, 32, 38, 9, 9, 100])

ws = wb.create_sheet("意图分布")
rows = []
for x in sorted(INTENTS, key=lambda y: y["rank"]):
    rows.append([x["id"], x["name"], primary_counts[x["id"]], f"{primary_counts[x['id']]/len(RESULTS)*100:.2f}%", secondary_counts[x["id"]], x["queue"], x["sla"]])
rows.append(["合计", "-", len(RESULTS), "100.00%", sum(secondary_counts.values()), "-", "-"])
write_sheet(ws, "8类意图主次分布", ["意图ID", "意图名称", "主意图条数", "主意图占比", "作为次意图次数", "标准队列", "标准SLA"], rows, [9, 24, 12, 12, 14, 34, 10])
ws2 = wb.create_sheet("渠道语言矩阵")
rows = []
for ch in sorted({r["channel"] for r in RESULTS}):
    row = [ch]
    for x in sorted(INTENTS, key=lambda y: y["rank"]):
        row.append(channel_counts[(ch, x["id"])])
    row.append(sum(channel_counts[(ch, x["id"])] for x in INTENTS))
    rows.append(row)
write_sheet(ws2, "渠道×主意图矩阵", ["渠道"] + [x["id"] for x in sorted(INTENTS, key=lambda y: y["rank"])] + ["合计"], rows, [14] + [8] * 8 + [8])
rows = []
for lang in sorted({r["lang"] for r in RESULTS}):
    row = [lang]
    for x in sorted(INTENTS, key=lambda y: y["rank"]):
        row.append(lang_counts[(lang, x["id"])])
    row.append(sum(lang_counts[(lang, x["id"])] for x in INTENTS))
    rows.append(row)
start = ws2.max_row + 3
ws2.cell(start, 1, "语言×主意图矩阵").font = openpyxl.styles.Font(bold=True)
for j, h in enumerate(["语言"] + [x["id"] for x in sorted(INTENTS, key=lambda y: y["rank"])] + ["合计"], 1):
    ws2.cell(start + 1, j, h)
style_header(ws2, start + 1, 10)
for i, row in enumerate(rows, start + 2):
    for j, v in enumerate(row, 1):
        ws2.cell(i, j, v)
wrap_all(ws2, min_row=start + 1)

ws = wb.create_sheet("一致性自检")
rows = [[q["id"], q["name"], q["total"], q["passed"], q["failed"], f"{q['pass_rate']*100:.2f}%", q["detail"], q["note"]] for q in qc_results]
write_sheet(ws, "一致性自检结果QC-01~QC-08", ["检查ID", "检查项", "总数", "通过", "失败", "通过率", "失败明细", "备注"], rows, [9, 24, 8, 8, 8, 10, 52, 30])

ws = wb.create_sheet("同义复核对")
write_sheet(ws, "同义/跨语复核对一致性", ["复核对", "咨询ID", "主意图判定", "一致性", "主意图名称"], pair_rows, [10, 22, 40, 10, 50])

ws = wb.create_sheet("判例命中统计")
rows = []
for p in PRECEDENTS:
    ids = [r["id"] for r in RESULTS if p["id"] in r["precedents"]]
    rows.append([p["id"], p["type"], len(ids), "、".join(ids) or "-", p["ruling"]])
write_sheet(ws, "边界判例命中统计", ["判例ID", "边界类型", "命中条数", "咨询ID", "裁决规则"], rows, [9, 18, 10, 70, 90])

ws = wb.create_sheet("复算索引")
write_sheet(ws, "关键数字复算索引", ["数字", "公式/来源", "结果"], [
    ["批次规模", "附件02咨询批次行数", len(RESULTS)],
    ["主意图分布", "批量判定总表按主意图ID计数", json.dumps({k: primary_counts[k] for k in ORDER}, ensure_ascii=False)],
    ["复合意图", "次意图非空的咨询行数/56", f"{len(composite)}/56={len(composite)/len(RESULTS)*100:.2f}%"],
    ["边界案例", "边界判例列非'-'的咨询行数/56", f"{len(boundary)}/56={len(boundary)/len(RESULTS)*100:.2f}%"],
    ["人工复核", "人工复核=是的咨询行数/56", f"{len(manual)}/56={len(manual)/len(RESULTS)*100:.2f}%"],
    ["置信度", "附件05置信度口径逐条计算后按高/中/低计数", f"高{confidence_counts['高']}/中{confidence_counts['中']}/低{confidence_counts['低']}"],
    ["同义复核对", "QC-08复核对主意图一致数/6", f"{pair_pass}/{len(pair_groups)}"],
    ["平均SLA", "56条路由SLA分钟算术平均", f"{weighted_sla:.2f}分钟"],
], [20, 92, 80])
wb.save(os.path.join(DEL, "棉朵BloomBaby客户咨询意图批量判定与一致性复核.xlsx"))

# stats.json。
stats = {
    "tid": TID,
    "scene": "棉朵BloomBaby客户咨询8类意图体系批量判定：复合意图优先级+次意图标注+边界案例判例+一致性自检",
    "batch": {
        "total": len(RESULTS),
        "channels": dict(Counter(r["channel"] for r in RESULTS)),
        "languages": dict(Counter(r["lang"] for r in RESULTS)),
        "tiers": dict(Counter(r["tier"] for r in RESULTS)),
    },
    "intent_system": {x["id"]: {"name": x["name"], "rank": x["rank"], "queue": x["queue"], "sla": x["sla"], "risk": x["risk"]} for x in INTENTS},
    "primary_distribution": {k: primary_counts[k] for k in ORDER},
    "secondary_distribution": {k: secondary_counts[k] for k in ORDER},
    "composite": {
        "count": len(composite),
        "rate": len(composite) / len(RESULTS),
        "ids": [r["id"] for r in composite],
        "priority_exception_ids": [r["id"] for r in RESULTS if r["exceptions"]],
    },
    "boundary": {
        "count": len(boundary),
        "rate": len(boundary) / len(RESULTS),
        "ids": [r["id"] for r in boundary],
        "precedent_counts": dict(precedent_counts),
    },
    "confidence": {
        "counts": dict(confidence_counts),
        "manual_review_count": len(manual),
        "manual_review_ids": [r["id"] for r in manual],
        "average": sum(r["confidence"] for r in RESULTS) / len(RESULTS),
        "formula": "0.58+min(0.24,primary_score*0.04)+(0.14 if single else 0.05)-(0.03 if B-02/B-03)-(0.24 if B-01/B-12)-(0.04 if R-08), clipped to [0.35,0.98] and rounded to 2 decimals",
    },
    "routing": {
        "high_risk_i05_count": high_risk_count,
        "vip_count": vip_count,
        "nonzh_count": nonzh_count,
        "average_sla_minutes": weighted_sla,
    },
    "consistency": {
        "checks": qc_results,
        "pair_total": len(pair_groups),
        "pair_pass": pair_pass,
        "pair_rows": pair_rows,
    },
    "results": [{
        "id": r["id"], "primary": r["primary"], "secondary": r["secondary"], "confidence": r["confidence"],
        "level": r["confidence_level"], "manual_review": r["manual_review"], "precedents": r["precedents"],
        "exceptions": r["exceptions"], "queue": r["queue"], "sla": r["sla"], "reason": r["decision_reason"],
    } for r in RESULTS],
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)
print(f"{TID}: attachments=5 deliverable=1 total={len(RESULTS)} composite={len(composite)} boundary={len(boundary)} manual={len(manual)} pair={pair_pass}/{len(pair_groups)} avg_sla={weighted_sla:.2f}")
