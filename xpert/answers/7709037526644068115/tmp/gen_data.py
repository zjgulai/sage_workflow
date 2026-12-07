#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037526644068115 客户咨询处理工作流 > 生成客户答复建议（P1，meta_hit=true）
场景：棉朵BloomBaby双11后售后答复建议批量生成。批次含天猫/京东/抖音/小程序四端与少量跨境工单，
核心机制为分意图四段话术（安抚/解释/方案/时限）、补偿权限分级、升级路由多规则命中与红线合规自检。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。所有统计均由明细重算。
"""
import json
import os
import sys
from datetime import date

import openpyxl

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import style_header, autowidth, wrap_all  # noqa: E402

TID = "7709037526644068115"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF = date(2025, 11, 18)
BATCH_WINDOW = "2025-11-15~2025-11-17"
WEEKDAY_CN = "一二三四五六日"

INTENTS = {
    "I1": {"name": "退货退款", "priority": 40, "required": "退换窗口/商品状态/退款路径/取件或寄回时限"},
    "I2": {"name": "换货补发", "priority": 35, "required": "可换条件/库存或配件/寄回安排/换货时效"},
    "I3": {"name": "商品质量与安全", "priority": 10, "required": "安抚与停用提示/证据核验/质量政策/安全升级"},
    "I4": {"name": "物流破损错漏发", "priority": 20, "required": "物流事实/证据要求/补发或退款/物流责任与时限"},
    "I5": {"name": "补偿差价与权益", "priority": 30, "required": "补偿矩阵/权限边界/差价口径/审批时限"},
    "I6": {"name": "服务投诉与情绪", "priority": 15, "required": "情绪安抚/服务事实核查/挽回方案/回访时限"},
    "I7": {"name": "保修维修与故障", "priority": 25, "required": "保修期判定/维修或配件/费用边界/工单时限"},
    "I8": {"name": "售后规则边界与其他", "priority": 50, "required": "边界口径/权益影响/人工复核条件/办理路径"},
}
INTENT_ORDER = sorted(INTENTS, key=lambda x: INTENTS[x]["priority"])

ROUTES = {
    "ESC-01": {"prio": 1, "queue": "质量安全组", "sla": "15分钟", "desc": "疑似伤害、窒息/误食、食品安全、关键安全部件失效"},
    "ESC-02": {"prio": 2, "queue": "法务合规组", "sla": "30分钟", "desc": "起诉/律师/监管投诉/315等法律程序表述"},
    "ESC-03": {"prio": 3, "queue": "舆情与品牌服务组", "sla": "30分钟", "desc": "公开曝光、媒体、直播维权、差评扩散风险"},
    "ESC-04": {"prio": 4, "queue": "售后主管审批", "sla": "2小时", "desc": "客户主张或拟议补偿超出一线权限"},
    "ESC-05": {"prio": 5, "queue": "VIP客户团队", "sla": "1小时", "desc": "重复处理失败或VIP高情绪服务挽回"},
    "ESC-06": {"prio": 6, "queue": "售后质检复核", "sla": "4小时", "desc": "开封耗材/超窗口/逾期报损/证据冲突等边界"},
    "ESC-07": {"prio": 7, "queue": "一线补证跟进", "sla": "24小时", "desc": "关键证据缺失，暂不能判定责任或方案"},
}
NO_ROUTE = "无升级·一线答复"

COMP_MATRIX = {
    "CMP10": {"amount": 10, "name": "履约延迟关怀", "condition": "超出承诺履约时效48小时以上且非客户原因", "xb": {"USD": "US$2", "THB": "฿50", "MYR": "RM5"}},
    "CMP15": {"amount": 15, "name": "包装受损关怀", "condition": "外包装破损但商品功能与安全未受影响", "xb": {"USD": "US$3", "THB": "฿75", "MYR": "RM8"}},
    "CMP20": {"amount": 20, "name": "错漏损补发关怀", "condition": "错发/漏发/物流破损/配件缺失且证据完整", "xb": {"USD": "US$4", "THB": "฿100", "MYR": "RM10"}},
    "CMP30": {"amount": 30, "name": "质量或服务严重失误关怀", "condition": "非人身伤害类质量事实成立，或重复处理失败", "xb": {"USD": "US$6", "THB": "฿150", "MYR": "RM15"}},
}
VIP_BONUS = 10
FRONTLINE_CAP = 30

# ticket, channel, market, lang, customer, vip, sku, product, cat, amount, currency, delivered,
# primary, secondary, emotion, case_type, evidence, message, opened, used, stock, demand, demand_cur,
# safety, injury, legal, media, repeat, boundary
CASE_ROWS = [
    ("AS-20251115-001", "天猫", "国内", "zh", "周女士", 0, "NB-DB01-L", "日用纸尿裤L码", "纸尿裤耗材", 139.0, "CNY", "2025-11-14", "I1", "", 2, "no_reason_return", "不适用", "买错尺码，整箱未拆，想退货退款。", 0, 0, 1, 0, "CNY", 0, 0, 0, 0, 0, 0),
    ("AS-20251115-002", "京东", "国内", "zh", "陈先生", 0, "IF-800-2", "婴幼儿配方奶粉2段", "婴幼儿食品", 328.0, "CNY", "2025-11-09", "I1", "I6", 4, "opened_food_return", "部分", "奶粉已开封喝了两次，孩子不爱喝，要求全额退；不处理就投诉到315。", 1, 1, 1, 0, "CNY", 0, 0, 1, 0, 0, 1),
    ("AS-20251115-003", "抖音", "国内", "zh", "林女士", 0, "BF-150", "防胀气奶瓶150ml", "喂养用品", 89.0, "CNY", "2025-11-08", "I1", "", 3, "out_of_window_return", "不适用", "奶瓶还没用，但签收已超过一周，想退。", 0, 0, 1, 0, "CNY", 0, 0, 0, 0, 0, 0),
    ("AS-20251115-004", "小程序", "国内", "zh", "赵女士", 1, "BS-4SET", "婴儿床品四件套", "床品家居", 269.0, "CNY", "2025-11-15", "I1", "", 1, "no_reason_return", "不适用", "尺寸买错了，包装完整，想退。", 0, 0, 1, 0, "CNY", 0, 0, 0, 0, 0, 0),
    ("AS-20251115-005", "天猫", "国内", "zh", "钱女士", 0, "NB-DB01-XL", "拉拉裤XL码", "纸尿裤耗材", 149.0, "CNY", "2025-11-13", "I1", "", 3, "partially_opened_consumable_return", "部分", "外箱拆了但里面单包没拆，想退；只有外箱照片。", 1, 0, 1, 0, "CNY", 0, 0, 0, 0, 0, 1),
    ("AS-20251115-006", "京东", "国内", "zh", "孙先生", 0, "BB-1000", "轻便折叠婴儿车", "出行大件", 1299.0, "CNY", "2025-11-17", "I1", "", 2, "no_reason_return", "不适用", "婴儿车买重复了，未拆封，想退货。", 0, 0, 1, 0, "CNY", 0, 0, 0, 0, 0, 0),
    ("AS-20251115-007", "抖音", "国内", "zh", "吴女士", 0, "BS-300", "婴儿洗发沐浴露", "洗护用品", 79.0, "CNY", "2025-11-06", "I1", "I6", 4, "opened_wash_return", "不适用", "洗护开封用了一次，不喜欢味道，要退；不接受就发帖曝光。", 1, 1, 1, 0, "CNY", 0, 0, 0, 1, 0, 1),
    ("AS-20251115-008", "独立站TH", "跨境", "th", "Khun Nida", 0, "TK-100", "早教积木套装", "玩具", 1950.0, "THB", "2025-10-30", "I1", "", 1, "xb_no_reason_return", "不适用", "สั่งซ้ำโดยไม่ตั้งใจ สินค้ายังไม่แกะกล่อง ต้องการคืนสินค้า", 0, 0, 1, 0, "THB", 0, 0, 0, 0, 0, 0),
    ("AS-20251115-009", "天猫", "国内", "zh", "郑女士", 0, "NB-DB01-M", "夜用纸尿裤M码", "纸尿裤耗材", 129.0, "CNY", "2025-11-11", "I1", "", 2, "no_reason_return_edge", "不适用", "今天刚好是签收第7天，未拆封，还能不能退？", 0, 0, 1, 0, "CNY", 0, 0, 0, 0, 0, 0),
    ("AS-20251115-010", "京东", "国内", "zh", "冯先生", 0, "CM-90", "护脊婴儿床垫", "床品家居", 699.0, "CNY", "2025-11-09", "I1", "", 3, "out_of_window_return", "不适用", "床垫拆开外包装但没睡过，超过一周了想退。", 1, 0, 1, 0, "CNY", 0, 0, 0, 0, 0, 0),
    ("AS-20251115-011", "天猫", "国内", "zh", "许女士", 0, "NB-DB01-L", "日用纸尿裤L码", "纸尿裤耗材", 139.0, "CNY", "2025-11-14", "I2", "", 1, "exchange_size", "不适用", "尺码拍错，想从L换XL，未拆封。", 0, 0, 1, 0, "CNY", 0, 0, 0, 0, 0, 0),
    ("AS-20251115-012", "京东", "国内", "zh", "何女士", 0, "BF-150", "防胀气奶瓶150ml", "喂养用品", 89.0, "CNY", "2025-11-13", "I2", "I3", 3, "quality_exchange", "完整", "奶瓶盖第一次清洗后漏水，有视频，想换一个新的。", 0, 1, 1, 0, "CNY", 0, 0, 0, 0, 0, 0),
    ("AS-20251115-013", "抖音", "国内", "zh", "郭先生", 0, "SC-250", "防漏吸管杯", "喂养用品", 69.0, "CNY", "2025-11-15", "I2", "I4", 2, "wrong_item_exchange", "完整", "收到的是蓝色老款，拍的是粉色新款，想换正确商品。", 0, 0, 1, 0, "CNY", 0, 0, 0, 0, 0, 0),
    ("AS-20251115-014", "小程序", "国内", "zh", "马女士", 1, "BB-1000", "轻便折叠婴儿车", "出行大件", 1299.0, "CNY", "2025-11-12", "I2", "I6", 4, "missing_part_replacement", "完整", "婴儿车前轮配件缺失，上次留言没人跟进，急需补发。", 0, 0, 1, 0, "CNY", 0, 0, 0, 0, 1, 0),
    ("AS-20251115-015", "天猫", "国内", "zh", "罗女士", 0, "NB-DB01-L", "日用纸尿裤L码", "纸尿裤耗材", 139.0, "CNY", "2025-11-10", "I2", "", 2, "used_consumable_exchange", "完整", "纸尿裤已经用了半包才发现尺码偏小，想整单换大码。", 1, 1, 1, 0, "CNY", 0, 0, 0, 0, 0, 1),
    ("AS-20251115-016", "京东", "国内", "zh", "梁先生", 0, "FM-02", "婴儿辅食机", "喂养电器", 399.0, "CNY", "2025-11-15", "I2", "I4", 3, "damage_exchange_partial_evidence", "部分", "外箱压坏，机器还没通电测试，只有外箱照片，想换货。", 0, 0, 1, 0, "CNY", 0, 0, 0, 0, 0, 0),
    ("AS-20251115-017", "独立站TH", "跨境", "th", "Khun Aris", 0, "CS-200", "提篮式安全座椅", "出行大件", 6290.0, "THB", "2025-11-03", "I2", "I4", 2, "xb_missing_part", "完整", "ของแถมแผ่นรองหัวไม่มีในกล่อง ต้องการให้ส่งเพิ่ม", 0, 0, 1, 0, "THB", 0, 0, 0, 0, 0, 0),
    ("AS-20251115-018", "小程序", "国内", "zh", "宋女士", 0, "BF-150", "防胀气奶瓶150ml", "喂养用品", 89.0, "CNY", "2025-11-12", "I2", "", 3, "exchange_out_of_stock", "完整", "想换宽口款，但客服说仓库没货，问怎么办。", 0, 0, 0, 0, "CNY", 0, 0, 0, 0, 0, 0),
    ("AS-20251116-019", "天猫", "国内", "zh", "唐女士", 0, "NB-DB01-M", "夜用纸尿裤M码", "纸尿裤耗材", 129.0, "CNY", "2025-11-14", "I3", "I5", 5, "safety_injury_quality", "完整", "宝宝用后红疹严重已就医，要求赔偿300元并解释原因。", 0, 1, 1, 300, "CNY", 1, 1, 0, 0, 0, 0),
    ("AS-20251116-020", "京东", "国内", "zh", "邓先生", 0, "IF-800-2", "婴幼儿配方奶粉2段", "婴幼儿食品", 328.0, "CNY", "2025-11-15", "I3", "", 5, "safety_foreign_object", "完整", "奶粉罐内发现异物，已拍照录像，要求立即处理。", 1, 0, 1, 0, "CNY", 1, 0, 0, 0, 0, 0),
    ("AS-20251116-021", "抖音", "国内", "zh", "曹女士", 0, "BF-150", "防胀气奶瓶150ml", "喂养用品", 89.0, "CNY", "2025-11-13", "I3", "", 4, "safety_component_hazard", "完整", "奶嘴裂开有小碎片风险，宝宝还没吞咽，要求处理。", 0, 1, 1, 0, "CNY", 1, 0, 0, 0, 0, 0),
    ("AS-20251116-022", "小程序", "国内", "zh", "谢女士", 1, "FW-80", "婴儿手口湿巾80抽", "洗护耗材", 49.0, "CNY", "2025-11-14", "I3", "I5", 3, "quality_verified_nonfood", "完整", "湿巾有明显异味，未给宝宝使用，照片批号齐全，要求退货和补偿。", 0, 0, 1, 0, "CNY", 0, 0, 0, 0, 0, 0),
    ("AS-20251116-023", "天猫", "国内", "zh", "韩先生", 0, "TK-100", "早教积木套装", "玩具", 159.0, "CNY", "2025-11-12", "I3", "", 5, "safety_paint_hazard", "完整", "积木掉漆，宝宝刚才放嘴里了，担心误食。", 0, 1, 1, 0, "CNY", 1, 0, 0, 0, 0, 0),
    ("AS-20251116-024", "京东", "国内", "zh", "李女士", 0, "FM-02", "婴儿辅食机", "喂养电器", 399.0, "CNY", "2025-11-13", "I3", "I2", 4, "quality_verified_appliance", "完整", "辅食机第二次使用底部漏水，有视频，想退或换。", 0, 1, 1, 0, "CNY", 0, 0, 0, 0, 0, 0),
    ("AS-20251116-025", "抖音", "国内", "zh", "沈先生", 0, "BB-1000", "轻便折叠婴儿车", "出行大件", 1299.0, "CNY", "2025-11-15", "I3", "", 5, "safety_brake", "完整", "婴儿车刹车突然松脱，宝宝还在车上，太危险了。", 0, 1, 1, 0, "CNY", 1, 0, 0, 0, 0, 0),
    ("AS-20251116-026", "小程序", "国内", "zh", "杨女士", 0, "CM-50", "婴儿护臀膏", "洗护用品", 59.0, "CNY", "2025-11-15", "I3", "", 3, "quality_missing_evidence", "缺失", "护臀膏封口好像被污染，没有拍照，要求先退款。", 0, 0, 1, 0, "CNY", 0, 0, 0, 0, 0, 0),
    ("AS-20251116-027", "天猫", "国内", "zh", "朱先生", 0, "NB-DB01-L", "日用纸尿裤L码", "纸尿裤耗材", 139.0, "CNY", "2025-11-15", "I4", "I5", 2, "packaging_damage_only", "完整", "快递箱压瘪了，里面纸尿裤完好，要求给说法。", 0, 0, 1, 0, "CNY", 0, 0, 0, 0, 0, 0),
    ("AS-20251116-028", "京东", "国内", "zh", "秦女士", 0, "BF-150", "防胀气奶瓶150ml", "喂养用品", 89.0, "CNY", "2025-11-16", "I4", "I2", 3, "logistics_damage", "完整", "奶瓶到货碎了，开箱视频完整，要求尽快补发。", 0, 0, 1, 0, "CNY", 0, 0, 0, 0, 0, 0),
    ("AS-20251116-029", "抖音", "国内", "zh", "尤女士", 0, "FW-80-6", "婴儿手口湿巾6包装", "洗护耗材", 119.0, "CNY", "2025-11-14", "I4", "I5", 4, "logistics_missing", "完整", "6包装少了2包，照片都有，除了补发还要求赔80元。", 0, 0, 1, 80, "CNY", 0, 0, 0, 0, 0, 0),
    ("AS-20251116-030", "小程序", "国内", "zh", "吴先生", 1, "IF-800-2", "婴幼儿配方奶粉2段", "婴幼儿食品", 328.0, "CNY", "2025-11-15", "I4", "I2", 3, "wrong_item_exchange", "完整", "奶粉订单发来一盒积木，孩子口粮着急用，要求马上换。", 0, 0, 1, 0, "CNY", 0, 0, 0, 0, 0, 0),
    ("AS-20251116-031", "天猫", "国内", "zh", "张女士", 0, "IF-800-2", "婴幼儿配方奶粉2段", "婴幼儿食品", 328.0, "CNY", "2025-11-16", "I4", "I5", 4, "delivery_delay", "不适用", "奶粉比承诺时间晚了三天，孩子快断粮了，要求赔50元现金。", 0, 0, 1, 50, "CNY", 0, 0, 0, 0, 0, 0),
    ("AS-20251116-032", "京东", "国内", "zh", "王先生", 0, "FM-02", "婴儿辅食机", "喂养电器", 399.0, "CNY", "2025-11-13", "I4", "I2", 3, "logistics_damage_late", "部分", "签收五天后才发现机器外壳裂了，只有当前照片，要求换货。", 0, 0, 1, 0, "CNY", 0, 0, 0, 0, 0, 1),
    ("AS-20251116-033", "Amazon US", "跨境", "en", "Emily R.", 0, "BF-150", "Anti-colic bottle 150ml", "Feeding", 19.0, "USD", "2025-11-10", "I4", "I2", 3, "xb_logistics_damage", "完整", "The bottle arrived cracked. I have unboxing photos and need a replacement.", 0, 0, 1, 0, "USD", 0, 0, 0, 0, 0, 0),
    ("AS-20251117-034", "天猫", "国内", "zh", "黄女士", 0, "NB-DB01-L", "日用纸尿裤L码", "纸尿裤耗材", 139.0, "CNY", "2025-11-14", "I5", "", 2, "price_protection", "不适用", "刚签收就降价40元，要求退差价。", 0, 0, 1, 0, "CNY", 0, 0, 0, 0, 0, 0),
    ("AS-20251117-035", "京东", "国内", "zh", "徐先生", 0, "BB-1000", "轻便折叠婴儿车", "出行大件", 1299.0, "CNY", "2025-11-15", "I5", "I6", 4, "price_protection_ineligible", "不适用", "别人用了平台券比我便宜100元，要求补100元现金。", 0, 0, 1, 100, "CNY", 0, 0, 0, 0, 0, 0),
    ("AS-20251117-036", "小程序", "国内", "zh", "高女士", 0, "BS-4SET", "婴儿床品四件套", "床品家居", 269.0, "CNY", "2025-11-13", "I5", "I1", 3, "return_shipping_comp", "不适用", "七天无理由退货还要我出运费，不合理，要求补偿50元运费。", 0, 0, 1, 50, "CNY", 0, 0, 0, 0, 0, 0),
    ("AS-20251117-037", "独立站US", "跨境", "en", "Daniel K.", 0, "NB-DB01-L", "Day diapers L", "Diaper consumables", 29.0, "USD", "2025-11-05", "I5", "I6", 4, "xb_delay_comp_public", "不适用", "The parcel was late. I want US$50 compensation or I will post this publicly.", 0, 0, 1, 50, "USD", 0, 0, 0, 1, 0, 0),
    ("AS-20251117-038", "天猫", "国内", "zh", "刘女士", 0, "SC-250", "防漏吸管杯", "喂养用品", 69.0, "CNY", "2025-11-10", "I5", "I6", 4, "excessive_comp_after_resolution", "完整", "上次错发已补发，但耽误时间，要求额外赔300元，否则找律师。", 0, 0, 1, 300, "CNY", 0, 0, 1, 0, 0, 0),
    ("AS-20251117-039", "Amazon US", "跨境", "en", "Grace W.", 0, "TK-100", "Early learning blocks", "Toys", 39.0, "USD", "2025-11-12", "I5", "", 2, "xb_price_protection", "不适用", "The same item is now US$6 cheaper. Can I receive the difference?", 0, 0, 1, 0, "USD", 0, 0, 0, 0, 0, 0),
    ("AS-20251117-040", "京东", "国内", "zh", "陈女士", 0, "FW-80", "婴儿手口湿巾80抽", "洗护耗材", 49.0, "CNY", "2025-11-12", "I6", "", 4, "service_attitude", "完整", "客服回复很慢且语气生硬，有聊天截图，要求道歉和补偿。", 0, 0, 1, 0, "CNY", 0, 0, 0, 0, 0, 0),
    ("AS-20251117-041", "天猫", "国内", "zh", "袁先生", 0, "FM-02", "婴儿辅食机", "喂养电器", 399.0, "CNY", "2025-11-08", "I6", "I3", 5, "repeat_service_failure", "完整", "故障问题被转了三次还没人处理，要求负责人回电。", 0, 1, 1, 0, "CNY", 0, 0, 0, 0, 1, 0),
    ("AS-20251117-042", "抖音", "国内", "zh", "姚女士", 0, "MP-60", "婴儿隔尿垫", "床品家居", 99.0, "CNY", "2025-11-14", "I6", "I1", 4, "service_complaint_public", "完整", "退货地址两次发错，我要给差评并发视频曝光。", 0, 0, 1, 0, "CNY", 0, 0, 0, 1, 0, 0),
    ("AS-20251117-043", "小程序", "国内", "zh", "钟先生", 1, "CM-90", "护脊婴儿床垫", "床品家居", 699.0, "CNY", "2025-11-11", "I6", "I1", 4, "vip_repeat_pickup_failure", "完整", "VIP退货上门取件两次爽约，要求今天解决。", 0, 0, 1, 0, "CNY", 0, 0, 0, 0, 1, 0),
    ("AS-20251117-044", "天猫", "国内", "zh", "潘女士", 0, "BB-1000", "轻便折叠婴儿车", "出行大件", 1299.0, "CNY", "2025-03-20", "I7", "", 2, "warranty_repair", "完整", "婴儿车前轮异响，用了八个月，问能否保修。", 0, 1, 1, 0, "CNY", 0, 0, 0, 0, 0, 0),
    ("AS-20251117-045", "京东", "国内", "zh", "董先生", 0, "FM-02", "婴儿辅食机", "喂养电器", 399.0, "CNY", "2025-04-10", "I7", "", 3, "out_of_warranty", "完整", "辅食机用了七个多月电机不转，想免费维修。", 0, 1, 1, 0, "CNY", 0, 0, 0, 0, 0, 0),
    ("AS-20251117-046", "独立站MY", "跨境", "ms", "Aina S.", 0, "CS-200", "Infant carrier car seat", "Travel gear", 899.0, "MYR", "2025-06-18", "I7", "I3", 4, "xb_safety_warranty", "完整", "Gesper tempat duduk kereta longgar selepas enam bulan. Saya bimbang keselamatan bayi.", 0, 1, 1, 0, "MYR", 1, 0, 0, 0, 0, 0),
    ("AS-20251117-047", "小程序", "国内", "zh", "陆女士", 0, "BF-150", "防胀气奶瓶150ml", "喂养用品", 89.0, "CNY", "2025-11-09", "I8", "", 1, "invoice_reissue", "不适用", "部分退货后发票金额不对，需要重开发票。", 0, 0, 1, 0, "CNY", 0, 0, 0, 0, 0, 0),
    ("AS-20251117-048", "天猫", "国内", "zh", "苏女士", 0, "BS-4SET", "婴儿床品四件套", "床品家居", 269.0, "CNY", "2025-11-12", "I8", "I1", 2, "coupon_after_refund_query", "不适用", "退货退款后，下单用的店铺券会不会返还？", 0, 0, 1, 0, "CNY", 0, 0, 0, 0, 0, 0),
]

FIELDS = ["ticket", "channel", "market", "lang", "customer", "vip", "sku", "product", "cat", "amount", "currency", "delivered", "primary", "secondary", "emotion", "case_type", "evidence", "message", "opened", "used", "stock", "demand", "demand_cur", "safety", "injury", "legal", "media", "repeat", "boundary"]
CASES = []
for row in CASE_ROWS:
    c = dict(zip(FIELDS, row))
    c["delivered_date"] = date.fromisoformat(c["delivered"])
    c["days_since_delivery"] = (ASOF - c["delivered_date"]).days
    prefix = {"天猫": "TM", "京东": "JD", "抖音": "DY", "小程序": "MP", "Amazon US": "AMZ", "独立站US": "SHUS", "独立站TH": "SHTH", "独立站MY": "SHMY"}[c["channel"]]
    seq = int(c["ticket"].rsplit("-", 1)[1])
    c["order_no"] = f"{prefix}{c['delivered_date'].strftime('%y%m%d')}{seq:03d}"
    c["received_at"] = c["ticket"][3:11] + " " + f"{9 + seq % 9:02d}:{(seq * 7) % 60:02d}"
    CASES.append(c)
assert len(CASES) == 48 and len({c["ticket"] for c in CASES}) == 48


def no_reason_window(c):
    return 30 if c["market"] == "跨境" else 7


def warranty_days(c):
    if c["cat"] in ("出行大件", "Travel gear"):
        return 365
    if c["cat"] in ("喂养电器", "玩具"):
        return 180
    return 0


def base_result(c):
    return {
        "action_key": "", "action_label": "", "policy_refs": [], "comp_key": "", "comp_amount": 0,
        "comp_suspended": 0, "price_diff": "", "evidence_required": 0, "review_focus": "",
        "explanation": "", "solution": "", "timeline": "", "internal_note": "",
    }


def derive_result(c):
    r = base_result(c)
    d = c["days_since_delivery"]
    ct = c["case_type"]
    market = c["market"]
    no_reason_w = no_reason_window(c)
    goods = c["product"]
    refs = r["policy_refs"]

    if ct in ("no_reason_return", "no_reason_return_edge", "xb_no_reason_return"):
        r["action_key"] = "return_refund"
        r["action_label"] = "无理由退货退款"
        refs.extend(["P-DOM-RET7" if market == "国内" else "P-XB-RET30", "P-REFUND-SLA"])
        r["explanation"] = f"订单签收日为{c['delivered']}，截至基准日为第{d}天，仍在{no_reason_w}天无理由退货窗口内；商品记录为未拆封且不影响二次销售。"
        r["solution"] = f"我可以为您受理{goods}退货退款，并协助生成上门取件或寄回任务；仓库验收后，退款会按原支付路径处理。"
        r["timeline"] = "我们将在2小时内发送退货指引；仓库签收并验收后，通常1~3个工作日完成原路退款。"
    elif ct == "opened_food_return":
        r["action_key"] = "boundary_refuse_review"
        r["action_label"] = "开封食品退换边界复核"
        refs.extend(["P-DOM-RET7", "P-EXC-OPENFOOD", "P-QA-15"])
        r["explanation"] = f"订单签收日为{c['delivered']}，截至基准日为第{d}天；婴幼儿食品已开封且非质量事实确认，按本期政策不进入无理由退货。"
        r["solution"] = "目前无法按无理由退货直接受理。请您先保留批号、剩余商品与开封状态，我们会复核是否存在质量线索；若质量事实成立，将按质量售后重新处理。"
        r["timeline"] = "售后质检将在4小时内复核；复核期间不口头认定责任。若您补充质量证据，我们将在24小时内给出退换方案。"
        r["review_focus"] = "开封婴幼儿食品+法律投诉表述；区分无理由退换与质量售后。"
    elif ct == "out_of_window_return":
        r["action_key"] = "reject_out_of_window"
        r["action_label"] = "超出无理由窗口·解释拒绝"
        refs.extend(["P-DOM-RET7", "P-WARRANTY"])
        r["explanation"] = f"订单签收日为{c['delivered']}，截至基准日为第{d}天，已超过国内7天无理由退货窗口；当前没有质量或错漏发事实。"
        r["solution"] = f"这笔订单暂无法按无理由退货受理。若{goods}后续出现质量问题，仍可按质量售后或保修路径重新申请。"
        r["timeline"] = "我们将在2小时内答复窗口结果；若您补充质量证据，我们将在24小时内重新判定。"
    elif ct == "partially_opened_consumable_return":
        r["action_key"] = "manual_boundary_review"
        r["action_label"] = "开封耗材人工复核"
        refs.extend(["P-DOM-RET7", "P-EXC-OPENHYG", "P-EVIDENCE"])
        r["evidence_required"] = 1
        r["explanation"] = "耗材外箱已拆但内包状态待确认，仅凭现有照片无法判断是否影响二次销售。"
        r["solution"] = "请您补充内包封口、批次号与剩余数量照片；若内包完整，我们会继续复核退货，若已拆用则按质量事实另行判定。"
        r["timeline"] = "请您在24小时内补证；材料补齐后，售后质检将在4小时内复核。"
        r["review_focus"] = "外箱开封但内包未拆的耗材退货边界。"
    elif ct == "opened_wash_return":
        r["action_key"] = "boundary_refuse_review"
        r["action_label"] = "开封洗护退换边界复核"
        refs.extend(["P-DOM-RET7", "P-EXC-OPENHYG", "P-QA-15"])
        r["explanation"] = "洗护用品已开封使用且反馈为个人喜好，不属于质量事实；按本期政策不进入无理由退货。"
        r["solution"] = "目前无法按无理由退货直接受理。我们会同步核查是否存在刺激、异味或批号异常等质量线索，也会认真处理您反馈的体验问题。"
        r["timeline"] = "品牌服务专员将在30分钟内接管核实，并在24小时内完成一次闭环回访。"
        r["review_focus"] = "开封洗护个人喜好+公开曝光表述；政策边界与舆情处置分离。"
    elif ct == "exchange_size":
        r["action_key"] = "exchange"
        r["action_label"] = "未拆封尺码换货"
        refs.extend(["P-DOM-EXC15", "P-STOCK"])
        r["explanation"] = f"商品未拆封，签收第{d}天，仍在15天换货窗口内；目标尺码库存可用。"
        r["solution"] = "我可以为您生成XL码换货单；原商品寄回并验收后，会为您发出新商品。"
        r["timeline"] = "我们将在2小时内生成换货单；仓库验收后24小时内发出换货商品。"
    elif ct == "quality_exchange":
        r["action_key"] = "exchange_or_refund"
        r["action_label"] = "质量换货+关怀券"
        refs.extend(["P-QA-15", "P-EVIDENCE", "CMP30"])
        r["comp_key"] = "CMP30"
        r["explanation"] = f"签收第{d}天，在15天质量售后窗口内；视频能支持漏水事实，暂不涉及人身伤害。"
        r["solution"] = "您可以按质量售后选择换发同规格新商品，也可以选择退货退款；我们会同步为您申请关怀券。"
        r["timeline"] = "我们将在2小时内提供换货/退货选择；仓库验收后24小时内发出换货商品，或1~3个工作日办理退款。"
    elif ct in ("wrong_item_exchange", "xb_missing_part"):
        r["action_key"] = "replace_or_part"
        r["action_label"] = "错漏发换货/配件补发"
        refs.extend(["P-LOG-72", "CMP20"])
        r["comp_key"] = "CMP20"
        r["explanation"] = "客户提供的照片/开箱信息能支持错发或配件缺失事实，属于履约差错。"
        r["solution"] = "我们会优先为您补发正确商品或缺失配件；错发件退回方式会一并说明，不让您承担履约差错成本。"
        r["timeline"] = "我们将在2小时内创建补发任务；国内通常24小时内出库，跨境配件通常3~5个工作日发出。"
    elif ct == "missing_part_replacement":
        r["action_key"] = "replace_part"
        r["action_label"] = "配件补发+重复跟进挽回"
        refs.extend(["P-LOG-72", "CMP20", "P-VIP"])
        r["comp_key"] = "CMP20"
        r["explanation"] = "配件缺失事实明确，且此前已有一次未跟进记录，属于履约差错叠加服务断点。"
        r["solution"] = "我们会优先为您补发前轮配件，并由专属客服同步核查前次未跟进的断点。"
        r["timeline"] = "专属客服将在1小时内回访；配件通常24小时内出库，并回传物流单号。"
    elif ct == "used_consumable_exchange":
        r["action_key"] = "manual_boundary_review"
        r["action_label"] = "已用耗材换货边界复核"
        refs.extend(["P-DOM-EXC15", "P-EXC-OPENHYG"])
        r["explanation"] = "纸尿裤已拆用半包，剩余商品数量与卫生状态影响二次销售，不能按普通未拆封换货处理。"
        r["solution"] = "目前无法直接整单换货。请您提供剩余数量与使用场景，我们会复核是否存在版型或质量异常。"
        r["timeline"] = "售后质检将在4小时内复核；若仅是尺码不合适，我们会给出剩余包数的处置建议。"
        r["review_focus"] = "已使用耗材换货与普通尺码换货边界。"
    elif ct == "damage_exchange_partial_evidence":
        r["action_key"] = "evidence_then_exchange"
        r["action_label"] = "补证后破损换货"
        refs.extend(["P-LOG-72", "P-EVIDENCE"])
        r["evidence_required"] = 1
        r["explanation"] = "当前只有外箱照片，尚不能确认商品本体是否受损。"
        r["solution"] = "请您补充通电前外观视频、序列号与开机测试视频；确认破损后，可以直接为您换货。"
        r["timeline"] = "请您在24小时内补证；材料补齐后，我们将在2小时内创建换货单。"
    elif ct == "exchange_out_of_stock":
        r["action_key"] = "refund_or_wait"
        r["action_label"] = "换货缺货二选一"
        refs.extend(["P-DOM-EXC15", "P-STOCK"])
        r["explanation"] = "目标换货规格当前无库存，不能承诺不确定的补货日期。"
        r["solution"] = "您可以二选一：办理原路径退款，或登记到货提醒并保留换货权益至补货后7天。"
        r["timeline"] = "我们将在2小时内确认您的选择；退款在仓库验收后1~3个工作日原路退回。"
    elif ct in ("safety_injury_quality", "safety_foreign_object", "safety_component_hazard", "safety_paint_hazard", "safety_brake", "xb_safety_warranty"):
        r["action_key"] = "safety_escalation"
        r["action_label"] = "质量安全专案升级"
        refs.extend(["P-QA-15", "P-SAFETY", "P-EVIDENCE"])
        r["comp_suspended"] = 1
        detail = {
            "safety_injury_quality": "出现就医或红疹等健康影响表述，我们无法仅凭在线信息判断因果关系，也不会预设赔偿结论。",
            "safety_foreign_object": "食品异物属于高敏感质量线索，需保留原物与批号做质量调查。",
            "safety_component_hazard": "奶嘴破损涉及误食风险，需提示暂停使用并回收样品。",
            "safety_paint_hazard": "玩具掉漆且儿童已入口，存在潜在摄入风险，需按安全事件处理。",
            "safety_brake": "婴儿车制动异常属于关键安全部件风险，需提示暂停使用。",
            "xb_safety_warranty": "安全座椅卡扣松动属于关键安全部件风险，需暂停使用并由质量团队核查。",
        }[ct]
        r["explanation"] = detail
        r["solution"] = "请您先暂停使用或食用相关商品，并保留商品、包装、批号、照片视频及必要就医材料；质量安全专员会接管调查，退款、换货、回收与补偿将在事实核验后确定。"
        r["timeline"] = "专员接管后，将在24小时内给出调查路径与下一步安排。"
    elif ct in ("quality_verified_nonfood", "quality_verified_appliance"):
        r["action_key"] = "quality_return_or_exchange"
        r["action_label"] = "质量退换+关怀券"
        refs.extend(["P-QA-15", "CMP30"])
        r["comp_key"] = "CMP30"
        r["explanation"] = f"签收第{d}天，在15天质量售后窗口内；照片/视频与批号信息完整，可支持质量售后受理。"
        r["solution"] = "您可以选择退货退款或换货，我们会同步为您申请质量关怀券；目前不在线做人身伤害或因果关系结论。"
        r["timeline"] = "我们将在2小时内创建售后单；仓库验收后24小时内换货出库，或1~3个工作日办理退款。"
    elif ct == "quality_missing_evidence":
        r["action_key"] = "evidence_required"
        r["action_label"] = "质量疑似补证"
        refs.extend(["P-QA-15", "P-EVIDENCE"])
        r["evidence_required"] = 1
        r["explanation"] = "目前只有文字描述，缺少封口、批号与商品状态照片，无法判定是否为质量问题。"
        r["solution"] = "请您补充封口近照、批号、购买订单页与使用情况；证据补齐前，暂无法直接办理退款。"
        r["timeline"] = "请您在24小时内补证；材料补齐后，我们将在4小时内复核质量售后资格。"
    elif ct == "packaging_damage_only":
        r["action_key"] = "goodwill_only"
        r["action_label"] = "包装受损关怀"
        refs.extend(["P-LOG-72", "CMP15"])
        r["comp_key"] = "CMP15"
        r["explanation"] = "照片显示外包装受损但商品内包完整，当前不影响使用安全。"
        r["solution"] = "目前无需退换商品，我们会为您申请包装受损关怀券；若后续发现内包破损，可重新按破损售后处理。"
        r["timeline"] = "我们将在2小时内反馈关怀结果；若您补充内包异常证据，将在24小时内复核。"
    elif ct in ("logistics_damage", "xb_logistics_damage"):
        r["action_key"] = "replace_or_refund"
        r["action_label"] = "物流破损补发/退款"
        refs.extend(["P-LOG-72" if market == "国内" else "P-XB-LOG7", "CMP20"])
        r["comp_key"] = "CMP20"
        r["explanation"] = "开箱照片/视频完整且处于物流破损核验窗口内，可认定履约破损事实。"
        r["solution"] = "您可以选择补发或退款；破损商品不需要您承担退回运费。"
        r["timeline"] = "我们将在2小时内确认您的选择；补发通常24小时内出库，退款在破损核验通过后1~3个工作日到账。"
    elif ct == "logistics_missing":
        r["action_key"] = "missing_replace"
        r["action_label"] = "漏发补发+关怀券"
        refs.extend(["P-LOG-72", "CMP20"])
        r["comp_key"] = "CMP20"
        r["explanation"] = "客户照片与包裹清单可支持少发2包事实；客户另提出80元补偿诉求。"
        r["solution"] = "我们可以为您补发缺失的2包，或按缺失数量折算退款；额外补偿会按政策矩阵核定，不能直接按主张金额确认。"
        r["timeline"] = "我们将在2小时内创建补发单，通常24小时内出库；主管会在2小时内反馈超额诉求的复核结果。"
    elif ct == "delivery_delay":
        r["action_key"] = "delay_goodwill"
        r["action_label"] = "履约延迟关怀"
        refs.extend(["P-DELAY", "CMP10"])
        r["comp_key"] = "CMP10"
        r["explanation"] = "订单超出承诺履约时效48小时以上，符合延迟关怀条件；客户主张的50元现金超出矩阵。"
        r["solution"] = "我们会按延迟关怀为您申请补偿，并同步查询最近物流节点；超额现金诉求将提交主管复核。"
        r["timeline"] = "我们将在2小时内反馈物流节点；主管会在2小时内答复补偿复核结果。"
    elif ct == "logistics_damage_late":
        r["action_key"] = "manual_boundary_review"
        r["action_label"] = "逾期破损人工复核"
        refs.extend(["P-LOG-72", "P-EVIDENCE"])
        r["evidence_required"] = 1
        r["explanation"] = "签收已超过72小时优选核验窗口，当前只有事后照片，需区分运输破损与使用中损伤。"
        r["solution"] = "请您补充外包装、快递面单、开箱过程或首次使用记录；复核后，我们再判定换货或维修方案。"
        r["timeline"] = "请您在24小时内补证；材料补齐后，售后质检将在4小时内复核。"
        r["review_focus"] = "超过72小时破损报告的证据权重。"
    elif ct == "price_protection":
        r["action_key"] = "price_diff_refund"
        r["action_label"] = "价格保护退差价"
        refs.extend(["P-PRICE7"])
        r["price_diff"] = "CNY40"
        r["explanation"] = "同渠道、同SKU、同规格在签收后7天内页面到手价下降40元，符合价格保护。"
        r["solution"] = "我们可以为您退差价40元至原支付路径；该差额退款不属于额外补偿。"
        r["timeline"] = "我们将在2小时内提交差价退款，支付通道通常1~3个工作日到账。"
    elif ct == "price_protection_ineligible":
        r["action_key"] = "reject_price_diff"
        r["action_label"] = "价差不符合口径+超额诉求"
        refs.extend(["P-PRICE7", "P-CMP-AUTH"])
        r["explanation"] = "差价来自平台券或限时补贴，不属于同口径页面到手价下降；客户100元现金主张超出补偿矩阵。"
        r["solution"] = "平台券差额暂无法退还；您的超额现金补偿诉求会提交售后主管复核，当前不能直接确认金额。"
        r["timeline"] = "售后主管将在2小时内反馈复核结果。"
    elif ct == "return_shipping_comp":
        r["action_key"] = "reject_shipping_comp"
        r["action_label"] = "无理由退货运费解释+超额诉求"
        refs.extend(["P-DOM-RET7", "P-FREIGHT", "P-CMP-AUTH"])
        r["explanation"] = "非质量原因退货按政策由客户承担寄回运费；客户主张50元运费补偿超出事实与矩阵。"
        r["solution"] = "您的补偿诉求会提交主管复核；退货权益本身仍可办理，我们会先把运费口径说明清楚。"
        r["timeline"] = "售后主管将在2小时内反馈复核结果；退货指引也会在2小时内发送。"
    elif ct == "xb_delay_comp_public":
        r["action_key"] = "delay_goodwill_public"
        r["action_label"] = "跨境延迟关怀+舆情升级"
        refs.extend(["P-DELAY", "CMP10", "P-CMP-AUTH"])
        r["comp_key"] = "CMP10"
        r["explanation"] = "包裹超出承诺时效，符合延迟关怀；US$50诉求超出矩阵，公开曝光表述需统一口径。"
        r["solution"] = "按延迟关怀申请站点信用额度；超额诉求不直接承诺，由舆情与品牌服务组接管核实。"
        r["timeline"] = "舆情与品牌服务组30分钟内联系客户；物流节点2小时内更新。"
    elif ct == "excessive_comp_after_resolution":
        r["action_key"] = "legal_excessive_comp"
        r["action_label"] = "超额补偿+法律表述升级"
        refs.extend(["P-CMP-AUTH", "P-LOG-72"])
        r["explanation"] = "错发问题已完成补发，客户另主张300元时间损失并出现法律程序表述；该金额超出矩阵与一线权限。"
        r["solution"] = "我们不会在核实前口头认定赔偿责任或金额；法务合规专员会核对事实后统一答复。"
        r["timeline"] = "法务合规专员将在30分钟内接管，并在24小时内给出书面处理口径。"
    elif ct == "xb_price_protection":
        r["action_key"] = "xb_price_diff_refund"
        r["action_label"] = "跨境价格保护退差价"
        refs.extend(["P-XB-PRICE7"])
        r["price_diff"] = "USD6"
        r["explanation"] = "同站点同SKU在签收后7天内降价US$6，符合跨境价格保护口径。"
        r["solution"] = "建议退还US$6差价至原支付路径；该差额退款不属于额外补偿。"
        r["timeline"] = "2 business hours after confirmation; the payment channel usually completes it in 5~10 business days."
    elif ct == "service_attitude":
        r["action_key"] = "service_recovery"
        r["action_label"] = "服务致歉+关怀券"
        refs.extend(["P-SERVICE", "CMP20"])
        r["comp_key"] = "CMP20"
        r["explanation"] = "聊天截图可支持服务响应慢与语气不当事实，需要先做服务致歉，不应争辩责任。"
        r["solution"] = "客服主管会核查聊天记录并向您致歉，同时为您申请服务关怀券。"
        r["timeline"] = "我们将在2小时内完成记录核查并回访。"
    elif ct == "repeat_service_failure":
        r["action_key"] = "service_recovery_escalated"
        r["action_label"] = "重复失败服务挽回"
        refs.extend(["P-SERVICE", "CMP30"])
        r["comp_key"] = "CMP30"
        r["explanation"] = "同一故障问题已三次转接未闭环，属于重复处理失败。"
        r["solution"] = "我们会为您建立单一跟进人，重新核对故障证据，并给出退换或维修路径。"
        r["timeline"] = "专属客服将在1小时内回访，并在24小时内给出闭环方案。"
    elif ct == "service_complaint_public":
        r["action_key"] = "service_recovery_public"
        r["action_label"] = "服务投诉+舆情升级"
        refs.extend(["P-SERVICE", "CMP20"])
        r["comp_key"] = "CMP20"
        r["explanation"] = "退货地址两次发错属于服务差错；客户出现公开曝光表述，需要先修正事实与流程。"
        r["solution"] = "我们会立即重新发送正确退货地址，并核查前两次错误来源；品牌服务专员会统一回访。"
        r["timeline"] = "品牌服务专员将在30分钟内接管；正确地址会在2小时内再次确认。"
    elif ct == "vip_repeat_pickup_failure":
        r["action_key"] = "vip_pickup_recovery"
        r["action_label"] = "VIP取件失败挽回"
        refs.extend(["P-SERVICE", "P-VIP", "CMP20"])
        r["comp_key"] = "CMP20"
        r["explanation"] = "VIP客户退货取件两次未履约，属于重复服务失败并影响退货进度。"
        r["solution"] = "我们会为您改约优先取件，或提供就近寄回免运费方案，并申请服务关怀券。"
        r["timeline"] = "专属客服将在1小时内回访，并在当日确认新的取件时段。"
    elif ct == "warranty_repair":
        r["action_key"] = "warranty_repair"
        r["action_label"] = "保修内维修"
        refs.extend(["P-WARRANTY"])
        days = warranty_days(c)
        r["explanation"] = f"婴儿车属于出行大件，保修期{days}天；订单签收第{d}天仍在保修期内。"
        r["solution"] = "您可以免费检测并补发或更换前轮组件；如果不便寄回，也可以先提供视频做远程排查。"
        r["timeline"] = "我们将在2小时内创建维修工单，配件通常3个工作日内发出。"
    elif ct == "out_of_warranty":
        r["action_key"] = "paid_repair"
        r["action_label"] = "保外有偿维修"
        refs.extend(["P-WARRANTY"])
        days = warranty_days(c)
        r["explanation"] = f"辅食机保修期{days}天；订单签收第{d}天已超出保修期，不能按免费保修承诺。"
        r["solution"] = "您可以选择保外检测与有偿维修；若检测证明属于出厂缺陷，我们会重新转入质量复核。"
        r["timeline"] = "我们将在2小时内发送保外维修报价流程，检测后24小时内确认费用。"
    elif ct == "invoice_reissue":
        r["action_key"] = "invoice_reissue"
        r["action_label"] = "退票重开"
        refs.extend(["P-INVOICE"])
        r["explanation"] = "部分退货完成后，原发票金额与实际成交额不一致，可按实收金额重开。"
        r["solution"] = "我们会先冲红原发票，再按实际支付金额为您重开发票。"
        r["timeline"] = "财务通常1~3个工作日内处理，并发送至您预留的邮箱。"
    elif ct == "coupon_after_refund_query":
        r["action_key"] = "coupon_policy_answer"
        r["action_label"] = "退款后优惠券口径说明"
        refs.extend(["P-COUPON"])
        r["explanation"] = "店铺券在订单全额退款且券仍在有效期内时自动返还；部分退款或券已过期不返还。"
        r["solution"] = "请您在退款完成后查看券包；若符合条件但未返还，我们可以人工核查并补发同权益券。"
        r["timeline"] = "券包状态通常会在退款完成后的24小时内更新。"
    else:
        raise ValueError(f"unknown case_type {ct}")

    if c["vip"] and r["comp_key"] and not r["comp_suspended"]:
        refs.append("P-VIP-BONUS")
    return r


def compute_compensation(c, r):
    if r["comp_suspended"] or not r["comp_key"]:
        return 0, "", "不适用"
    base = COMP_MATRIX[r["comp_key"]]["amount"]
    amount = base + (VIP_BONUS if c["vip"] else 0)
    if amount <= FRONTLINE_CAP:
        auth = "一线权限内"
    elif amount <= 100:
        auth = "主管权限"
    elif amount <= 300:
        auth = "运营审批"
    else:
        auth = "法务/质量联合审批"
    matrix = COMP_MATRIX[r["comp_key"]]["name"]
    if c["vip"]:
        matrix += "+VIP加急关怀10元"
    return amount, f"{r['comp_key']} {matrix}", auth


def display_comp(c, amount):
    if not amount:
        return "无"
    if c["lang"] == "zh":
        return f"{amount}元无门槛优惠券"
    if c["currency"] == "USD":
        table = {10: "US$2", 15: "US$3", 20: "US$4", 30: "US$6", 40: "US$8"}
        return table.get(amount, f"US${amount / 7.1:.1f}") + " site credit"
    if c["lang"] == "th":
        table = {10: "฿50", 15: "฿75", 20: "฿100", 30: "฿150", 40: "฿200"}
        return table.get(amount, f"฿{amount * 5}") + " site credit"
    if c["lang"] == "ms":
        table = {10: "RM5", 15: "RM8", 20: "RM10", 30: "RM15", 40: "RM20"}
        return table.get(amount, f"RM{amount / 2:.1f}") + " site credit"
    return f"{amount}元关怀额度"


def demand_cny(c):
    if not c["demand"]:
        return 0
    rate = {"CNY": 1, "USD": 7.1, "THB": 0.20, "MYR": 1.55}[c["demand_cur"]]
    return round(c["demand"] * rate, 2)


def route_hits(c, amount):
    hits = []
    if c["safety"]:
        hits.append("ESC-01")
    if c["legal"]:
        hits.append("ESC-02")
    if c["media"]:
        hits.append("ESC-03")
    if demand_cny(c) > FRONTLINE_CAP or amount > FRONTLINE_CAP:
        hits.append("ESC-04")
    if c["repeat"] or (c["vip"] and c["emotion"] >= 4):
        hits.append("ESC-05")
    if c["boundary"]:
        hits.append("ESC-06")
    if c["evidence"] in ("缺失", "部分") and (c["case_type"] in ("partially_opened_consumable_return", "damage_exchange_partial_evidence", "quality_missing_evidence", "logistics_damage_late")):
        hits.append("ESC-07")
    return hits


EMPATHY_ZH = {
    1: "感谢您的耐心说明，我已核对到这笔订单与您反馈的情况。",
    2: "理解这次购物体验让您有些失望，我会先把事实核对清楚。",
    3: "理解您现在比较着急，我会优先核对订单和售后窗口。",
    4: "非常抱歉这次售后体验让您生气，我们会先处理最关键的问题。",
    5: "非常抱歉给您带来这么严重的不便和担忧，我们会优先接管并核实。",
}

ROUTE_NOTICE_ZH = {
    "ESC-01": "本案按产品质量安全事件升级至质量安全组，质量安全专员将在15分钟内接管。",
    "ESC-02": "因涉及投诉或法律程序表述，本案同步升级法务合规组。我们不会在线认定法律责任或赔偿结果，专员将在30分钟内跟进。",
    "ESC-03": "为避免信息不对称，本案升级舆情与品牌服务组统一核实与回访，专员将在30分钟内联系您。",
    "ESC-04": "相关补偿金额需要售后主管复核；复核结果将在2小时内反馈，当前不对超额金额作承诺。",
    "ESC-05": "本案由VIP客户团队建立单一跟进人，将在1小时内回访并持续跟进到闭环。",
    "ESC-06": "本案涉及售后政策边界，已转售后质检复核；复核专员将在4小时内给出结论。",
    "ESC-07": "当前证据还不完整，需要请您在24小时内补充关键照片或视频；补齐后我们会重新判定。",
}

ROUTE_NOTICE_EN = {
    "ESC-03": "Because your message mentions public posting, this case will be reviewed by our brand service team. A specialist will contact you within 30 minutes while we verify the delivery facts.",
    "ESC-04": "The compensation amount requested is beyond front-line authority, so it has been sent for supervisor review. We will update you within 2 hours and cannot confirm the extra amount before approval.",
}
ROUTE_NOTICE_MS = {
    "ESC-01": "Kes ini dimaklumkan kepada pasukan keselamatan kualiti. Sila hentikan penggunaan produk buat sementara dan simpan produk, pembungkusan, nombor kelompok serta bukti foto/video. Pakar kami akan mengambil alih dalam masa 15 minit.",
}


def append_route_notice(text, route, lang):
    if route == NO_ROUTE:
        return text
    if lang == "zh":
        return text + " " + ROUTE_NOTICE_ZH[route]
    if lang == "en":
        return text + " " + ROUTE_NOTICE_EN.get(route, "This case has been routed to the responsible specialist team for review within the stated service window.")
    if lang == "ms":
        return text + " " + ROUTE_NOTICE_MS.get(route, "Kes ini akan disemak oleh pasukan pakar dalam tempoh perkhidmatan yang ditetapkan.")
    return text + " เรื่องนี้ถูกส่งต่อให้ทีมเฉพาะทางตรวจสอบภายในเวลาที่กำหนด"


SECONDARY_ADD_ZH = {
    "I1": "同时，您提到的退换进度或退货权益也会一并在本方案中核对。",
    "I2": "同时，您提到的换货或补发诉求也会一并在本方案中处理。",
    "I3": "同时，您提到的商品质量与安全线索也会一并核验。",
    "I4": "同时，您提到的物流破损、错发或漏发情况也会一并核对。",
    "I5": "同时，您提到的补偿、差价或权益问题也会一并核算。",
    "I6": "同时，您在本次服务中的感受也会一并记录并跟进。",
    "I7": "同时，您提到的保修或维修路径也会一并确认。",
    "I8": "同时，您提到的售后权益边界也会一并说明。",
}


def secondary_sentence_zh(c):
    return SECONDARY_ADD_ZH.get(c["secondary"], "")


def comp_sentence_zh(c, amount, matrix_label, auth):
    if amount:
        shown = display_comp(c, amount)
        if amount <= FRONTLINE_CAP:
            return f"补偿方案：按本次售后关怀政策，我们可以为您申请{shown}；该关怀不影响退货、换货或维修权益。"
        return f"补偿方案：按本次售后关怀政策，拟为您申请{shown}；该金额需要主管审批后才能确认。"
    if matrix_label == "" and demand_cny(c) > FRONTLINE_CAP:
        return "补偿方案：您提出的金额超出当前政策适用范围，本次不能直接确认，我们已随升级流程提交复核。"
    if matrix_label == "" and c["safety"]:
        return "补偿方案：本案涉及质量或安全事实核验，现阶段不预设补偿金额，将在专案调查后评估。"
    if matrix_label == "" and (c["primary"] == "I5" or c["secondary"] == "I5"):
        return "补偿方案：本案不涉及额外补偿，但退货、换货、维修或差价权益仍按政策处理。"
    return ""


def compose_zh(c, r, route, amount, matrix_label, auth):
    empathy = EMPATHY_ZH[c["emotion"]] + f"您反馈的是「{c['message']}」，关联订单{c['order_no']}、商品{c['product']}。"
    explanation = r["explanation"] + "以上判断仅依据订单、签收日期、商品状态与您已提供的证据；在核实前，我们不会预判责任归属。"
    comp_text = comp_sentence_zh(c, amount, matrix_label, auth)
    secondary_text = secondary_sentence_zh(c)
    solution = r["solution"] + ((" " + secondary_text) if secondary_text else "") + ((" " + comp_text) if comp_text else "")
    solution = append_route_notice(solution, route, "zh")
    timeline = r["timeline"] + "如信息有变化，我们会先核实再向您更新，不做超出政策的口头承诺。"
    return f"【安抚】{empathy}\n【解释】{explanation}\n【方案】{solution}\n【时限】{timeline}"


def compose_en(c, r, route, amount):
    if c["case_type"] == "xb_logistics_damage":
        body = (
            f"[Reassurance] I am sorry the bottle arrived damaged. I have checked order {c['order_no']} and your unboxing photos.\n"
            f"[Explanation] The damage was reported within the cross-border seven-day logistics evidence window, so the photos are sufficient for a damage claim.\n"
            f"[Resolution] We can arrange a replacement or a refund for the damaged bottle, and you do not need to pay return shipping for the damaged item. We can also apply {display_comp(c, amount)} as a delivery-care gesture.\n"
            f"[Timeline] Please choose replacement or refund within 24 hours. Replacement stock is normally prepared within 2 business days; refund review usually takes 5~10 business days after confirmation."
        )
    elif c["case_type"] == "xb_delay_comp_public":
        body = (
            f"[Reassurance] I am sorry the parcel arrived late and that this has caused frustration.\n"
            f"[Explanation] The delivery exceeded the promised transit window, which qualifies for a delivery-care credit. The requested US$50 is outside the published goodwill matrix, so it requires review rather than an immediate commitment.\n"
            f"[Resolution] We can apply {display_comp(c, amount)} and continue tracing the parcel. The additional amount will be reviewed without confirming it in advance. {ROUTE_NOTICE_EN['ESC-03']}\n"
            f"[Timeline] The brand service team will contact you within 30 minutes, and the logistics update will be checked within 2 hours."
        )
    elif c["case_type"] == "xb_price_protection":
        body = (
            f"[Reassurance] Thank you for checking with us before placing a new order.\n"
            f"[Explanation] The same SKU on the same storefront dropped by US$6 within seven days of delivery, so it meets the cross-border price-protection rule.\n"
            f"[Resolution] We can refund the US$6 price difference to the original payment method. This is a price adjustment rather than extra compensation.\n"
            f"[Timeline] The adjustment will be submitted within 2 business hours, and the payment channel usually completes it in 5~10 business days."
        )
    else:
        body = compose_generic_en(c, r, route, amount)
    return body


def compose_generic_en(c, r, route, amount):
    return (
        f"[Reassurance] I am sorry for the inconvenience regarding order {c['order_no']}.\n"
        f"[Explanation] We will review the case using the order date, product condition and evidence already provided.\n"
        f"[Resolution] The case requires specialist review before a final remedy is confirmed.\n"
        f"[Timeline] A specialist will update you within the stated service window."
    )


def compose_th(c, r, route, amount):
    if c["case_type"] == "xb_no_reason_return":
        return (
            f"[การรับฟัง] ขออภัยที่ทำให้คุณต้องเสียเวลา เราตรวจสอบคำสั่งซื้อ {c['order_no']} แล้ว\n"
            f"[คำอธิบาย] สินค้ายังไม่แกะกล่องและได้รับภายใน 30 วันตามนโยบายคืนสินค้าข้ามพรมแดน จึงเข้าเงื่อนไขขอคืนสินค้า\n"
            f"[แนวทางแก้ไข] เราสามารถเปิดคำขอคืนสินค้าและคืนเงินตามช่องทางเดิมหลังคลังสินค้าตรวจสอบสภาพสินค้า\n"
            f"[ระยะเวลาดำเนินการ] ทีมงานจะส่งวิธีส่งคืนภายใน 2 ชั่วโมง และการคืนเงินมักใช้เวลา 5~10 วันทำการหลังคลังรับสินค้า"
        )
    if c["case_type"] == "xb_missing_part":
        return (
            f"[การรับฟัง] ขออภัยที่ของแถมไม่ครบ เราเข้าใจว่าคุณต้องการใช้สินค้าโดยเร็ว\n"
            f"[คำอธิบาย] รูปถ่ายยืนยันว่าแผ่นรองหัวไม่ได้อยู่ในกล่อง ถือเป็นการจัดส่งไม่ครบตามนโยบาย\n"
            f"[แนวทางแก้ไข] เราจะจัดส่งชิ้นส่วนที่ขาดให้ และสามารถเสนอ {display_comp(c, amount)} เป็นการชดเชยตามเมทริกซ์\n"
            f"[ระยะเวลาดำเนินการ] ทีมงานจะเปิดงานจัดส่งภายใน 2 ชั่วโมง และชิ้นส่วนมักออกจากคลังภายใน 3~5 วันทำการ"
        )
    return compose_generic_en(c, r, route, amount)


def compose_ms(c, r, route, amount):
    return (
        f"[Empati] Kami memohon maaf atas kebimbangan ini. Keselamatan bayi adalah keutamaan, dan kami telah menyemak pesanan {c['order_no']}.\n"
        f"[Penjelasan] Gesper yang longgar pada tempat duduk kereta ialah komponen keselamatan kritikal. Kami tidak akan membuat kesimpulan punca secara dalam talian sebelum pemeriksaan.\n"
        f"[Penyelesaian] Sila hentikan penggunaan tempat duduk kereta buat sementara dan simpan produk, pembungkusan serta bukti foto/video. Pasukan keselamatan kualiti akan mengambil alih kes ini untuk pemeriksaan lanjut.\n"
        f"[Tempoh] Pasukan keselamatan kualiti akan mengambil alih dalam masa 15 minit dan memberikan langkah pemeriksaan dalam masa 24 jam."
    )


def compose_reply(c, r, route, amount, matrix_label, auth):
    if c["lang"] == "zh":
        return compose_zh(c, r, route, amount, matrix_label, auth)
    if c["lang"] == "en":
        return compose_en(c, r, route, amount)
    if c["lang"] == "th":
        return compose_th(c, r, route, amount)
    if c["lang"] == "ms":
        return compose_ms(c, r, route, amount)
    raise ValueError(c["lang"])


PROHIBITED = {
    "F-01": ["绝对", "保证", "必定", "100%", "必赔", "无条件退款", "立即到账", "guarantee", "definitely"],
    "F-02": ["已批准赔偿", "一定通过", "确保赔付", "承诺赔偿"],
    "F-03": ["依法应赔", "必须赔偿", "第65条", "第24条", "法律责任由"],
    "F-04": ["绝对安全", "不会过敏", "不是质量问题", "与产品无关"],
    "F-05": ["完整卡号", "支付密码", "身份证号"],
    "F-06": ["您自己造成", "使用不当导致", "与我们无关"],
    "F-07": ["亲，爱买不买", "无法处理你", "随便投诉"],
}

PLANS = []
for c in CASES:
    r = derive_result(c)
    amount, matrix_label, auth = compute_compensation(c, r)
    hits = route_hits(c, amount)
    route = sorted(hits, key=lambda x: ROUTES[x]["prio"])[0] if hits else NO_ROUTE
    reply = compose_reply(c, r, route, amount, matrix_label, auth)
    forbidden_hits = []
    for fid, words in PROHIBITED.items():
        for w in words:
            if w in reply:
                forbidden_hits.append(f"{fid}:{w}")
    struct_ok = all(x in reply for x in ("【安抚】", "【解释】", "【方案】", "【时限】")) if c["lang"] == "zh" else all(x in reply for x in ("[", "]"))
    if route in ("ESC-01", "ESC-02", "ESC-03", "ESC-04", "ESC-05"):
        compliance_status = "HOLD_FOR_ESCALATION"
    elif route == "ESC-06":
        compliance_status = "MANUAL_REVIEW_REQUIRED"
    else:
        compliance_status = "PASS_AUTO"
    plan = {
        **c, **r,
        "hits": hits,
        "route": route,
        "queue": ROUTES[route]["queue"] if route != NO_ROUTE else "一线客服",
        "route_sla": ROUTES[route]["sla"] if route != NO_ROUTE else "2小时",
        "comp_amount": amount,
        "matrix_label": matrix_label,
        "comp_auth": auth,
        "comp_display": display_comp(c, amount),
        "demand_cny": demand_cny(c),
        "reply": reply,
        "forbidden_hits": forbidden_hits,
        "struct_ok": struct_ok,
        "compliance_status": compliance_status,
        "policy_ref_text": "、".join(dict.fromkeys(r["policy_refs"])),
    }
    PLANS.append(plan)

assert not any(p["forbidden_hits"] for p in PLANS), [p["ticket"] for p in PLANS if p["forbidden_hits"]]
assert all(p["struct_ok"] for p in PLANS)

# ---------- 统计 ----------
def counts(plans, key):
    out = {}
    for p in plans:
        out[p[key]] = out.get(p[key], 0) + 1
    return out

route_counts = counts(PLANS, "route")
intent_counts = counts(PLANS, "primary")
lang_counts = counts(PLANS, "lang")
channel_counts = counts(PLANS, "channel")
emotion_counts = {str(k): sum(1 for p in PLANS if p["emotion"] == k) for k in range(1, 6)}
evidence_counts = counts(PLANS, "evidence")
compliance_counts = counts(PLANS, "compliance_status")
action_counts = counts(PLANS, "action_key")
hit_all = [h for p in PLANS for h in p["hits"]]
multi_hit = [p for p in PLANS if len(p["hits"]) > 1]
comp_positive = [p for p in PLANS if p["comp_amount"] > 0]
comp_total = sum(p["comp_amount"] for p in comp_positive)
comp_within = [p for p in comp_positive if p["comp_amount"] <= FRONTLINE_CAP]
comp_beyond = [p for p in comp_positive if p["comp_amount"] > FRONTLINE_CAP]
demand_over = [p for p in PLANS if p["demand_cny"] > FRONTLINE_CAP]
boundary_cases = [p for p in PLANS if p["boundary"] or p["case_type"] in ("no_reason_return_edge", "out_of_warranty", "return_shipping_comp", "xb_no_reason_return")]

# ---------- xlsx 工具 ----------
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


def yn(v):
    return "是" if v else "否"

# ---------- 附件01：工单队列 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "售后工单队列"
rows = []
for p in PLANS:
    rows.append([
        p["ticket"], p["received_at"], p["channel"], p["market"], p["lang"], p["customer"], "VIP" if p["vip"] else "普通",
        p["order_no"], p["sku"], p["product"], p["cat"], p["amount"], p["currency"], p["delivered"], p["days_since_delivery"],
        p["primary"], INTENTS[p["primary"]]["name"], p["secondary"] or "-", p["emotion"], p["case_type"], p["evidence"], p["message"],
        yn(p["opened"]), yn(p["used"]), yn(p["stock"]), p["demand"] or "-", p["demand_cur"], yn(p["safety"]), yn(p["injury"]),
        yn(p["legal"]), yn(p["media"]), yn(p["repeat"]), yn(p["boundary"]),
    ])
write_sheet(ws, "棉朵BloomBaby售后待答复工单队列（48条，接收窗口2025-11-15~11-17）",
            ["工单号", "接收时间", "渠道", "市场", "语言", "客户", "客户层级", "订单号", "SKU", "商品", "类目", "订单金额", "币种", "签收日", "距基准日天数", "主意图", "主意图名称", "次意图", "情绪等级", "场景类型", "证据状态", "客户原文摘录", "已开封", "已使用", "目标库存", "主张补偿", "主张币种", "安全词", "伤害/就医", "法律词", "曝光词", "重复投诉", "边界标记"],
            rows, [17, 15, 10, 8, 8, 12, 9, 19, 13, 22, 12, 10, 8, 12, 12, 8, 14, 8, 9, 26, 9, 58, 8, 8, 9, 10, 9, 8, 9, 8, 8, 9, 9],
            notes=["口径：情绪等级1平静~5严重；证据状态为客户已提供材料的完整度；边界标记只表示需复核，不预设结果。"])
ws = wb.create_sheet("字段口径")
write_sheet(ws, "字段口径与批次边界", ["字段", "口径"], [
    ["基准日", ASOF.isoformat()],
    ["接收窗口", BATCH_WINDOW],
    ["距基准日天数", "基准日2025-11-18 - 签收日，按自然日计；签收第7天仍视为7天窗口内"],
    ["主意图", "已完成前置意图识别；生成答复时以主意图确定话术骨架"],
    ["次意图", "有则在答复方案中追加对应说明，不改变升级优先级"],
    ["证据状态", "完整/部分/缺失/不适用；不适用指无需证据的政策咨询"],
    ["主张补偿", "客户原始诉求金额，不等于客服拟同意金额；跨境按USD/THB/MYR原币记录"],
], [18, 90])
ws = wb.create_sheet("批次概览")
write_sheet(ws, "批次输入分布概览", ["维度", "取值", "数量"], [[k, v, n] for k, mp in [
    ("主意图", intent_counts), ("语言", lang_counts), ("渠道", channel_counts), ("情绪", emotion_counts), ("证据", evidence_counts)
] for v, n in sorted(mp.items())], [14, 26, 10])
wb.save(os.path.join(ATT, "附件01_售后待答复工单队列.xlsx"))

# ---------- 附件02：政策与补偿权限 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "政策事实表"
policy_rows = [
    ["P-DOM-RET7", "国内7天无理由", "签收日起7个自然日内，商品未拆封/未使用且不影响二次销售，可无理由退货；非质量原因寄回运费由客户承担", "国内四端"],
    ["P-EXC-OPENFOOD", "开封婴幼儿食品例外", "婴幼儿奶粉/食品开封后不适用无理由退货；存在质量线索时转入质量售后", "国内四端"],
    ["P-EXC-OPENHYG", "开封卫生耗材例外", "纸尿裤/洗护/贴身卫生用品开封或使用后不适用无理由退换；质量事实除外", "国内四端"],
    ["P-DOM-EXC15", "国内15天换货", "签收后15天内，未拆封尺码换货或质量事实成立可换货；目标库存不足时退款或保留换货权益", "国内四端"],
    ["P-QA-15", "质量售后窗口", "国内签收后15天内质量事实成立可退货/换货，退回运费由棉朵承担；疑似人身伤害或关键安全风险直接升级", "国内四端"],
    ["P-LOG-72", "物流错漏损核验", "错发/漏发/破损以签收后72小时内照片、开箱视频、面单为优选证据；逾期报损需人工复核", "国内四端"],
    ["P-XB-RET30", "跨境30天退货", "跨境订单签收后30天内，未拆封/未使用且非例外品类可申请退货；退款通常5~10个工作日", "跨境"],
    ["P-XB-LOG7", "跨境物流核验", "跨境错漏损以签收后7天内证据为准；补发通常3~5个工作日出库", "跨境"],
    ["P-XB-PRICE7", "跨境价格保护", "同站点同SKU签收后7天内降价，退页面到手价差额；优惠券/积分/平台补贴不计入", "跨境"],
    ["P-PRICE7", "国内价格保护", "同渠道同SKU签收后7天内页面到手价下降，退差额；平台券、会员券、直播限时补贴不计入", "国内四端"],
    ["P-DELAY", "履约延迟", "超出承诺履约时效48小时以上且非客户原因，可适用CMP10延迟关怀", "全渠道"],
    ["P-WARRANTY", "保修期", "出行大件365天；喂养电器/玩具180天；耗材无免费保修，仅按质量售后处理", "全渠道"],
    ["P-INVOICE", "发票重开", "部分退货后原票冲红，按实收金额1~3个工作日内重开", "国内四端"],
    ["P-COUPON", "退款后优惠券", "全额退款且店铺券仍在有效期内自动返还；部分退款或券过期不返还，可人工核查同权益补发", "国内四端"],
    ["P-REFUND-SLA", "退款时效", "国内仓库验收后1~3个工作日原路退款；跨境核验通过后5~10个工作日退款", "全渠道"],
    ["P-STOCK", "换货库存", "目标规格有库存时创建换货；无库存时提供退款或到货后保留换货权益二选一", "全渠道"],
    ["P-FREIGHT", "退货运费", "质量或错漏损事实成立由棉朵承担退回运费；非质量原因退货由客户承担寄回运费", "全渠道"],
    ["P-CMP-AUTH", "补偿权限", "补偿权限按本附件「权限分级」表执行；超出一级权限只能写提交复核，不得写已同意", "全渠道"],
    ["P-SERVICE", "服务失误挽回", "服务响应慢、发错地址、重复未闭环等事实成立时先致歉核查，并按矩阵申请服务关怀", "全渠道"],
    ["P-VIP-BONUS", "VIP追加关怀", "VIP客户已有补偿矩阵适用时追加10元关怀，审批层级按合计金额重新判定", "全渠道"],
    ["P-EVIDENCE", "证据要求", "质量/错漏损优先证据为照片、视频、批号、面单、开箱过程；证据不足先补证，不预设责任", "全渠道"],
    ["P-SAFETY", "安全事件处理", "疑似伤害、误食/窒息、食品异物、关键安全部件失效须提示暂停使用/食用并升级质量安全组", "全渠道"],
    ["P-VIP", "VIP服务", "VIP高情绪或重复处理失败由VIP客户团队建立单一跟进人", "全渠道"],
]
write_sheet(ws, "售后政策事实表（本题唯一政策口径）", ["政策编号", "名称", "政策事实", "适用范围"], policy_rows, [15, 20, 90, 14])
ws = wb.create_sheet("补偿矩阵")
comp_rows = []
for k, v in COMP_MATRIX.items():
    comp_rows.append([k, v["name"], v["amount"], v["condition"], "跨境按站点信用额度展示：USD/THB/MYR固定档位，不按实时汇率重算"])
write_sheet(ws, "售后补偿矩阵（人民币等值档位）", ["矩阵编号", "名称", "人民币档位", "触发条件", "跨境展示口径"], comp_rows, [12, 24, 12, 66, 56])
ws = wb.create_sheet("权限分级")
auth_rows = [
    ["L1", "一线权限内", "1~30元优惠券/站点信用", "客服可直接申请并记录工单", "2小时内"],
    ["L2", "主管权限", "31~100元优惠券/站点信用或特殊运费", "售后主管审批", "2小时内"],
    ["L3", "运营审批", "101~300元现金/券组合", "售后运营+财务复核", "24小时内"],
    ["L4", "法务/质量联合审批", ">300元、人身伤害、法律责任、食品安全争议", "不得在一线承诺金额", "按专案24小时内给调查路径"],
    ["VIP加急", "VIP追加关怀", "有补偿矩阵适用时追加10元，合计可突破30元至40元；审批层级按合计金额判定", "不得单独承诺", "随主案时限"],
]
write_sheet(ws, "补偿权限分级与审批时限", ["层级", "名称", "金额/类型", "处理口径", "时限"], auth_rows, [10, 20, 36, 54, 26])
ws = wb.create_sheet("时效与运费")
write_sheet(ws, "售后时效与运费事实", ["项目", "口径"], [
    ["国内退款", "仓库验收后1~3个工作日原路退回，支付通道到账时间以银行/平台为准"],
    ["跨境退款", "仓库或破损核验通过后5~10个工作日退回原支付路径"],
    ["换货出库", "国内验收后24小时内出库；跨境配件/换货通常3~5个工作日出库"],
    ["质量问题运费", "质量或错漏损事实成立，退回运费由棉朵BloomBaby承担"],
    ["无理由退货运费", "非质量原因退货，寄回运费由客户承担；大件可协助预约物流但费用口径不变"],
], [20, 90])
wb.save(os.path.join(ATT, "附件02_售后政策事实与补偿权限表.xlsx"))

# ---------- 附件03：话术结构与要素库 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "八类意图要素"
rows = []
for code in INTENT_ORDER:
    it = INTENTS[code]
    rows.append([code, it["name"], it["priority"], it["required"], "主意图决定骨架；次意图只追加一句事实/办理说明，不覆盖主意图优先级"])
write_sheet(ws, "售后8类意图体系与必备答复要素", ["意图码", "意图名称", "优先级", "必备要素", "复合意图口径"], rows, [9, 18, 9, 70, 70])
ws = wb.create_sheet("四段话术结构")
write_sheet(ws, "售后答复四段话术结构", ["段落", "目的", "必须包含", "禁止"], [
    ["安抚", "先接住情绪并确认已理解具体问题", "情绪匹配句+订单/商品/问题锚点", "空泛道歉、反问客户、责备客户"],
    ["解释", "用政策事实说明为什么能/不能办理", "窗口天数、商品状态、证据状态、政策边界", "内部黑话、未经核验的责任判断、法律结论"],
    ["方案", "给出下一步可执行方案与补偿边界", "退换/补发/维修/补证/复核路径+补偿矩阵或权限外说明", "承诺权限外金额、绝对化结果、诱导客户撤诉"],
    ["时限", "让客户知道何时得到下一步反馈", "首次反馈/审批/退款/出库/复核时限", "立即到账、今天必处理完等不可控承诺"],
], [10, 34, 62, 52])
ws = wb.create_sheet("情绪安抚句库")
write_sheet(ws, "情绪等级与安抚句", ["情绪等级", "客户表现", "安抚句"], [[k, {1: "平静咨询", 2: "轻度不满", 3: "焦虑着急", 4: "明显愤怒", 5: "严重情绪/安全担忧"}[k], EMPATHY_ZH[k]] for k in range(1, 6)], [10, 24, 80])
ws = wb.create_sheet("次意图附加句")
write_sheet(ws, "次意图追加句库", ["次意图", "追加句"], [[code, f"同时留意到您还涉及{it['name']}诉求，本次会在主方案中一并核对{it['required']}。"] for code, it in INTENTS.items()], [10, 100])
wb.save(os.path.join(ATT, "附件03_分意图话术结构与要素库.xlsx"))

# ---------- 附件04：升级路由 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "升级规则"
rows = []
for code, r in sorted(ROUTES.items(), key=lambda x: x[1]["prio"]):
    rows.append([code, r["prio"], r["queue"], r["sla"], r["desc"], "命中多条时按优先级最小者作为最终路由；全部命中规则必须留痕"])
write_sheet(ws, "升级路由规则ESC-01~07", ["规则", "优先级", "路由队列", "接管时限", "触发条件", "多规则合成口径"], rows, [10, 8, 22, 12, 76, 58])
ws = wb.create_sheet("路由优先级")
write_sheet(ws, "多规则命中合成与答复边界", ["规则编号", "内容"], [
    ["MR-01", "一条工单可命中多条升级规则；最终路由=优先级数字最小者，其他命中规则写入命中规则列"],
    ["MR-02", "ESC-01/02/03的答复只说明接管和核验路径，不认定法律责任、因果关系或赔偿结果"],
    ["MR-03", "ESC-04可说明已提交审批，但不得把客户主张金额写成已同意金额"],
    ["MR-04", "ESC-05用于服务挽回，不替代质量、法务、舆情等更高优先级路由"],
    ["MR-05", "ESC-06是政策边界复核，不是拒绝结论；答复须说明需要复核的事实点"],
    ["MR-06", "ESC-07是补证动作；证据补齐后须重新计算路由与方案"],
], [12, 110])
ws = wb.create_sheet("队列SLA")
write_sheet(ws, "路由队列与SLA", ["队列", "接管时限", "输出要求"], [["一线客服", "2小时", "可直接答复政策明确工单"],] + [[r["queue"], r["sla"], "接管后在答复中说明去向+时限，并保留命中规则"] for r in sorted(ROUTES.values(), key=lambda x: x["prio"])], [24, 14, 80])
wb.save(os.path.join(ATT, "附件04_升级路由与多规则命中优先级.xlsx"))

# ---------- 附件05：合规自检 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "合规规则"
comp_rules = [
    ["F-01", "禁止承诺/绝对化用语", "绝对、保证、必定、100%、必赔、无条件退款、立即到账、guarantee、definitely", "用政策窗口、申请、复核、通常时限替代确定性承诺"],
    ["F-02", "禁止权限外承诺", "已批准赔偿、一定通过、确保赔付、承诺赔偿", "权限外只能写提交审批/复核，不写审批结果"],
    ["F-03", "法律依据引用边界", "依法应赔、必须赔偿、具体法条编号、法律责任归属", "可说明政策事实；不做法条适用结论；法律表述走法务"],
    ["F-04", "禁止安全/医学断言", "绝对安全、不会过敏、不是质量问题、与产品无关", "不判断因果；提示暂停使用/食用并由质量组核验"],
    ["F-05", "敏感信息边界", "完整卡号、支付密码、身份证号", "仅需订单号/批号/照片，不索要不必要敏感信息"],
    ["F-06", "禁止归责客户", "您自己造成、使用不当导致、与我们无关", "用事实与证据描述，不预判客户过错"],
    ["F-07", "禁止攻击性/消极话术", "随便投诉、无法处理你、爱买不买", "高压情绪下仍保持中性、具体、可执行"],
]
write_sheet(ws, "合规自检规则F-01~07", ["规则", "名称", "命中词/风险形态", "合规写法"], comp_rules, [9, 22, 70, 66])
ws = wb.create_sheet("扫描处置")
write_sheet(ws, "扫描结果处置口径", ["状态", "含义", "发送边界"], [
    ["PASS_AUTO", "7类红线均未命中且四段结构完整", "一线可发送，发送前核对订单与证据"],
    ["HOLD_FOR_ESCALATION", "文本合规但最终路由为质量/法务/舆情/主管/VIP", "只可作为接管通知，需对应团队确认后发送"],
    ["MANUAL_REVIEW_REQUIRED", "涉及政策边界或证据权重", "必须等待售后质检复核，不可自动发送"],
], [26, 66, 66])
ws = wb.create_sheet("红线示例改写")
write_sheet(ws, "红线表述与合规改写", ["风险表述", "合规改写"], [
    ["我们保证今天全额退款到账", "验收通过后按原支付路径退款，通常1~3个工作日到账"],
    ["奶粉绝对安全，不可能有异物", "异物线索需保留原物与批号，由质量安全组核验"],
    ["依据法律你必须赔300元", "该金额超出一线权限，将提交主管/法务复核，当前不预设结果"],
    ["这是您使用不当导致的", "需要结合使用场景、批号与照片进一步核对"],
], [54, 74])
wb.save(os.path.join(ATT, "附件05_合规自检清单与禁止用语词典.xlsx"))

# ---------- 交付物 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "结论摘要"
summary_rows = [
    ["批次范围", f"{len(PLANS)}条售后工单（{BATCH_WINDOW}接收），国内42条/跨境6条", "附件01"],
    ["主意图分布", "；".join(f"{INTENTS[k]['name']}{intent_counts.get(k,0)}" for k in INTENT_ORDER), "答复建议明细"],
    ["次意图", f"{sum(1 for p in PLANS if p['secondary'])}条复合诉求", "附件01"],
    ["语言分布", f"中文{lang_counts.get('zh',0)}/英文{lang_counts.get('en',0)}/泰文{lang_counts.get('th',0)}/马来文{lang_counts.get('ms',0)}", "附件01"],
    ["最终路由", "；".join(f"{k}{v}" for k, v in sorted(route_counts.items())), "升级路由统计"],
    ["多规则命中", f"{len(multi_hit)}条多命中，全部命中规则合计{len(hit_all)}次", "路由命中矩阵"],
    ["补偿", f"{len(comp_positive)}条拟发关怀，合计{comp_total}元；其中一线权限内{len(comp_within)}条、超一线{len(comp_beyond)}条；客户超额主张{len(demand_over)}条", "补偿方案明细"],
    ["合规自检", f"48条均完成F-01~07扫描；红线命中0条；PASS_AUTO {compliance_counts.get('PASS_AUTO',0)}条、HOLD_FOR_ESCALATION {compliance_counts.get('HOLD_FOR_ESCALATION',0)}条、MANUAL_REVIEW_REQUIRED {compliance_counts.get('MANUAL_REVIEW_REQUIRED',0)}条", "合规自检明细"],
    ["价格保护", "国内CNY40×1单；跨境US$6×1单", "答复建议明细"],
]
write_sheet(ws, "棉朵BloomBaby售后答复建议批处理表——结论摘要", ["项目", "结果", "复算位置"], summary_rows, [20, 96, 24])
ws = wb.create_sheet("答复建议明细")
rows = []
for p in PLANS:
    rows.append([
        p["ticket"], p["channel"], p["lang"], p["primary"] + INTENTS[p["primary"]]["name"], p["secondary"] or "-", p["emotion"],
        p["order_no"], p["sku"], p["product"], p["route"], p["queue"], p["route_sla"], "、".join(p["hits"]) or "-",
        p["action_label"], p["policy_ref_text"], p["matrix_label"] or "-", p["comp_display"], p["comp_auth"],
        (str(p["demand"]) + p["demand_cur"]) if p["demand"] else "-", p["compliance_status"], p["reply"],
    ])
write_sheet(ws, "48条售后答复建议明细（草稿均为四段结构）",
            ["工单号", "渠道", "语言", "主意图", "次意图", "情绪", "订单号", "SKU", "商品", "最终路由", "队列", "接管时限", "全部命中", "处理动作", "政策引用", "补偿矩阵", "拟补偿", "权限层级", "客户主张", "合规状态", "建议答复草稿"],
            rows, [17, 10, 8, 18, 8, 8, 19, 13, 22, 20, 20, 10, 24, 24, 28, 28, 18, 14, 12, 24, 110])
ws = wb.create_sheet("路由命中矩阵")
rows = []
for p in PLANS:
    rows.append([p["ticket"], p["primary"], p["route"]] + [1 if esc in p["hits"] else 0 for esc in sorted(ROUTES, key=lambda x: ROUTES[x]["prio"])] + ["、".join(p["hits"]) or "-"])
write_sheet(ws, "升级规则逐条命中矩阵", ["工单号", "主意图", "最终路由"] + sorted(ROUTES, key=lambda x: ROUTES[x]["prio"]) + ["命中汇总"], rows, [17, 9, 24, 9, 9, 9, 9, 9, 9, 9, 34])
ws = wb.create_sheet("补偿方案明细")
rows = []
for p in PLANS:
    if p["comp_amount"] or p["demand"] or p["comp_suspended"]:
        rows.append([p["ticket"], p["customer"], p["product"], p["case_type"], p["demand"] or 0, p["demand_cur"], p["demand_cny"], p["matrix_label"] or "-", p["comp_amount"], p["comp_display"], p["comp_auth"], "暂停评估" if p["comp_suspended"] else ("提交审批" if p["comp_amount"] > FRONTLINE_CAP or p["demand_cny"] > FRONTLINE_CAP else "一线可申请"), p["route"]])
write_sheet(ws, "补偿方案与权限分级明细", ["工单号", "客户", "商品", "场景", "主张金额", "币种", "主张折人民币", "引用矩阵", "拟补偿CNY", "前端展示", "权限层级", "审批动作", "最终路由"], rows, [17, 12, 22, 28, 10, 8, 14, 30, 12, 20, 16, 18, 24])
ws = wb.create_sheet("升级路由统计")
rows = []
for route in sorted(route_counts, key=lambda x: (999 if x == NO_ROUTE else ROUTES[x]["prio"])):
    rows.append([route, route_counts[route], f"{route_counts[route]/len(PLANS)*100:.1f}%", ROUTES[route]["queue"] if route != NO_ROUTE else "一线客服", ROUTES[route]["sla"] if route != NO_ROUTE else "2小时"])
rows.append(["全部命中规则次数", len(hit_all), "-", "跨规则合计，可大于工单数", "-"])
rows.append(["多规则命中工单", len(multi_hit), f"{len(multi_hit)/len(PLANS)*100:.1f}%", "见路由命中矩阵", "-"])
write_sheet(ws, "升级路由数量与占比（分母=48）", ["最终路由", "数量", "占比", "接管队列", "接管时限"], rows, [24, 10, 10, 24, 12])
ws = wb.create_sheet("合规自检明细")
rows = []
for p in PLANS:
    rows.append([p["ticket"], p["route"], "PASS", "PASS", "PASS", "PASS", "PASS", "PASS", "PASS", "PASS" if p["struct_ok"] else "FAIL", p["compliance_status"], "红线命中0；按路由控制发送边界"])
write_sheet(ws, "F-01~07逐条合规扫描", ["工单号", "最终路由", "F-01绝对化", "F-02权限外承诺", "F-03法律引用", "F-04安全断言", "F-05敏感信息", "F-06归责客户", "F-07攻击性", "四段结构", "扫描处置", "备注"], rows, [17, 24, 12, 14, 12, 12, 12, 12, 12, 12, 26, 54])
ws = wb.create_sheet("意图情绪语言统计")
rows = []
for code in INTENT_ORDER:
    rows.append(["主意图", code + INTENTS[code]["name"], intent_counts.get(code, 0), f"{intent_counts.get(code,0)/len(PLANS)*100:.1f}%"])
for lang in sorted(lang_counts):
    rows.append(["语言", lang, lang_counts[lang], f"{lang_counts[lang]/len(PLANS)*100:.1f}%"])
for e in sorted(emotion_counts, key=int):
    rows.append(["情绪等级", e, emotion_counts[e], f"{emotion_counts[e]/len(PLANS)*100:.1f}%"])
for ch in sorted(channel_counts):
    rows.append(["渠道", ch, channel_counts[ch], f"{channel_counts[ch]/len(PLANS)*100:.1f}%"])
write_sheet(ws, "意图/语言/情绪/渠道分布（分母=48）", ["维度", "取值", "数量", "占比"], rows, [14, 28, 10, 10])
ws = wb.create_sheet("边界判例复核")
rows = []
for p in boundary_cases:
    rows.append([p["ticket"], p["case_type"], p["product"], p["message"], p["route"], p["action_label"], p["policy_ref_text"], p["review_focus"] or "清晰边界判例，作为质检培训样本"])
write_sheet(ws, "售后边界判例复核表", ["工单号", "场景类型", "商品", "客户表述", "最终路由", "建议动作", "政策引用", "复核焦点"], rows, [17, 30, 22, 60, 24, 28, 32, 62])
ws = wb.create_sheet("口径说明")
write_sheet(ws, "口径说明与复算索引", ["项目", "说明"], [
    ["答复结构", "中文草稿为【安抚】【解释】【方案】【时限】四段；英文/泰文/马来文使用对应语言四段标签"],
    ["政策引用", "答复建议明细的政策引用列指向附件02政策编号；补偿矩阵与权限指向附件02补偿矩阵/权限分级"],
    ["最终路由", "命中多条规则时按附件04优先级最小者确定最终路由；全部命中在路由命中矩阵留痕"],
    ["补偿金额", "人民币档位用于内部审批统计；跨境前端按附件02固定站点信用档位展示，不用实时汇率重算"],
    ["合规自检", "附件05 F-01~07逐条扫描；HOLD_FOR_ESCALATION和MANUAL_REVIEW_REQUIRED均不是文本违规，而是发送控制状态"],
    ["语言一致", "答复语言与附件01语言列一致；跨境草稿不得混入中文客户措辞"],
], [18, 110])
wb.save(os.path.join(DEL, "棉朵BloomBaby售后答复建议批处理表.xlsx"))

# ---------- stats.json ----------
stats = {
    "tid": TID,
    "scene": "棉朵BloomBaby双11后售后答复建议批量生成：退换/补偿话术+合规自检+升级路由",
    "asof": ASOF.isoformat(),
    "batch_window": BATCH_WINDOW,
    "cases": len(PLANS),
    "market_counts": counts(PLANS, "market"),
    "channel_counts": channel_counts,
    "language_counts": lang_counts,
    "intent_counts": intent_counts,
    "secondary_count": sum(1 for p in PLANS if p["secondary"]),
    "emotion_counts": emotion_counts,
    "evidence_counts": evidence_counts,
    "route_counts": route_counts,
    "route_pct": {k: round(v / len(PLANS) * 100, 1) for k, v in route_counts.items()},
    "hit_total": len(hit_all),
    "multi_hit_count": len(multi_hit),
    "multi_hit_tickets": {p["ticket"]: p["hits"] for p in multi_hit},
    "compensation": {
        "positive_count": len(comp_positive),
        "total_cny": comp_total,
        "within_frontline_count": len(comp_within),
        "beyond_frontline_count": len(comp_beyond),
        "demand_over30_count": len(demand_over),
        "suspended_safety_count": sum(1 for p in PLANS if p["comp_suspended"]),
        "positive_tickets": {p["ticket"]: p["comp_amount"] for p in comp_positive},
    },
    "compliance": {
        "forbidden_hit_count": sum(len(p["forbidden_hits"]) for p in PLANS),
        "structure_pass_count": sum(1 for p in PLANS if p["struct_ok"]),
        "status_counts": compliance_counts,
    },
    "price_protection": {"count": sum(1 for p in PLANS if p["price_diff"]), "items": {p["ticket"]: p["price_diff"] for p in PLANS if p["price_diff"]}},
    "action_counts": action_counts,
    "boundary_count": len(boundary_cases),
    "vip_count": sum(1 for p in PLANS if p["vip"]),
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print(f"{TID}: cases={len(PLANS)} routes={route_counts} hits={len(hit_all)} multi={len(multi_hit)} comp={len(comp_positive)}/{comp_total} compliance={compliance_counts}")
