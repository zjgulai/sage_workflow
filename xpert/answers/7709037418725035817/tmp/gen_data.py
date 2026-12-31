#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037418725035817 客户咨询处理工作流 > 识别客户咨询意图（P1，meta_hit=true）
场景：智能客服机器人上线前，训练集68条已标注样本的标注质量验收+难例仲裁。
输入只放原始语料、原标注、压缩会话证据、体系规则、判例和验收门禁；GT 输出纠正对照与审计链路。
产出：attachments 5份xlsx + deliverables 1份xlsx（真实公式+OOXML缓存）+ tmp/stats.json。
"""
import json
import os
import re
import sys
import zipfile
from collections import Counter, defaultdict
from decimal import Decimal, ROUND_HALF_UP
import xml.etree.ElementTree as ET

import openpyxl
from openpyxl.utils import get_column_letter

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import style_header, autowidth, wrap_all  # noqa: E402

TID = "7709037418725035817"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

BASELINE = "2025-11-20 12:00"
WINDOW = "2025-11-12~2025-11-19"
TOTAL = 68

# 8类意图体系。rank 为复合意图默认仲裁优先级，数值越小优先级越高。
INTENTS = [
    dict(id="I05", name="质量安全与投诉升级", rank=1,
         definition="涉及婴幼儿人身安全、疑似质量缺陷、异物/变质/假货、公开投诉、监管或舆情升级的咨询。",
         include="过敏/红疹/异物/变质/异味/假货/投诉/差评/315/曝光/unsafe/rash/foreign object/complaint",
         exclude="单纯包装破损、少件、物流延迟或服务不满，且无安全、人身伤害、公开投诉证据"),
    dict(id="I04", name="售后退换退款", rank=2,
         definition="已购订单发生退货、换货、退款、补发、少件、破损、七天无理由等售后动作。",
         include="退货/退款/换货/补发/少件/破损/七天无理由/return/refund/exchange/replacement/damaged",
         exclude="仅问价保补差；仅表达犹豫且未提出售后动作；商品原因词本身不另立商品次意图"),
    dict(id="I07", name="跨境关税与多语服务", rank=3,
         definition="涉及跨境清关、关税/进口税、身份证/海关资料、保税仓规则或多语服务要求的咨询。",
         include="跨境/清关/关税/海关/身份证/保税/进口/cross-border/customs/duty/clearance/import tax/English service",
         exclude="仅因客户使用英文或来自英文渠道，但问题本身是商品、物流、售后、发票等"),
    dict(id="I03", name="订单履约与物流", rank=4,
         definition="涉及发货、物流轨迹、派送签收、催发、改地址、门店自提履约等订单交付问题。",
         include="发货/物流/快递/包裹/签收/催发/改地址/配送/揽收/派送/自提履约/shipping/delivery/tracking/parcel",
         exclude="订单号或订单一词单独出现；售后补发动作本身"),
    dict(id="I02", name="价格优惠与活动咨询", rank=5,
         definition="涉及价格、优惠券、满减、折扣、赠品、会员价、价保补差和活动规则的咨询。",
         include="价格/券/满减/折扣/赠品/会员价/价保/补差价/活动/coupon/discount/promo",
         exclude="售后退款金额争议；会员积分账户本身故障"),
    dict(id="I01", name="商品与库存咨询", rank=6,
         definition="涉及尺码、材质、成分、适用年龄、库存、使用方法、商品选择和检测凭证的售前咨询。",
         include="尺码/材质/成分/配方/适用/库存/有货/试用装/检测证书/size/stock/material/ingredient/suitable",
         exclude="买后明确退换动作中的商品原因词；门店现场服务只是咨询载体"),
    dict(id="I06", name="账户会员与发票", rank=7,
         definition="涉及发票抬头、税号、账户、手机号、登录、会员积分、订阅和解绑的咨询。",
         include="发票/开票/抬头/税号/会员积分/积分/账号/账户/手机号/订阅/invoice/account/member/points",
         exclude="积分兑换券的价格抵扣问题优先归价格活动"),
    dict(id="I08", name="门店服务与其他业务", rank=8,
         definition="涉及线下门店营业/体验/母婴室/导购、企业团购、批发合作、加盟及无法归入前七类的其他问题。",
         include="门店/线下店/营业时间/母婴室/导购/企业团购/批发/合作/体验店/offline store",
         exclude="门店自提订单履约问题；能明确归入前七类的咨询"),
]
INTENT_BY_ID = {x["id"]: x for x in INTENTS}
RANK = {x["id"]: x["rank"] for x in INTENTS}
ORDER = [x["id"] for x in sorted(INTENTS, key=lambda x: x["rank"])]

PRECEDENTS = [
    ["X-01", "反语讽刺", "表面褒义词与负面事实、反问或[微笑]等语气标记共现", "不得按字面褒义或无意图处理；应还原其指向的业务动作", "例：正向措辞与负面事实共现"],
    ["X-02", "表情包文字化", "[笑哭]/[捂脸]/[裂开]/[微笑]以文字形式嵌入诉求；若反语或无有效证据由更强判例主导，表情只作从属语气证据", "表情本身不是业务意图，只作为语气和冲突线索；仍需业务对象和动作证据", "例：诉求句尾嵌表情符号"],
    ["X-03", "多轮压缩转向", "多轮被压缩成单条，最后一轮出现先别/先不说/先查/只想等明示转向", "最终明示动作成为主意图；前一轮未解决意图降为次意图；已明确撤回的不再保留", "例：前轮诉求未关闭，最终轮明示改查另一事项"],
    ["X-04", "价保补差边界", "买后降价并要求价保/补差价", "主意图归价格优惠与活动咨询，不让售后退款字眼抢主意图", "例：成交后短期降价并请求补差"],
    ["X-05", "条件式售后", "如果/还没决定/先了解等条件式退换表达", "不构成主动售后动作；若核心仍是商品选择，按商品咨询低置信处理", "例：仅说还没决定是否退换"],
    ["X-06", "破损少件边界", "包装破损、少件、受潮、漏发、零件缺失，但无安全或公开投诉证据", "归售后退换退款，不升质量安全与投诉升级", "例：外包装受损但无人身或质量升级证据"],
    ["X-07", "安全投诉主导", "过敏/异物/变质/假货/投诉/315/曝光等高风险证据伴随退款或赔偿", "质量安全与投诉升级优先；只有最终轮明确撤回投诉时才按多轮压缩例外改判", "例：高风险症状与退款同时出现"],
    ["X-08", "语言渠道伪证据", "英文渠道或英文表达，但没有清关、关税、身份资料、保税规则或多语服务要求", "语言/渠道本身不触发跨境关税与多语服务，按实际业务动作判定", "例：非中文表达但无清关、关税或多语服务诉求"],
    ["X-09", "跨境复合边界", "跨境订单同时出现售后动作、清关问题或国内段物流问题", "明确售后动作优先于跨境背景；清关/关税问题优先于单纯物流背景", "例：跨境背景与售后动作同时出现"],
    ["X-10", "门店服务边界", "门店词与履约、商品咨询或服务评价等相邻意图竞争；门店自提履约异常仍属物流", "门店现场服务可覆盖低优先级商品咨询；自提未到货归订单履约", "例：到店体验与商品问题同现"],
    ["X-11", "无有效意图", "只有寒暄、情绪或笼统不满，没有业务对象和动作", "不得硬猜业务类别；归其他业务低置信并进入澄清/仲裁", "例：只有寒暄或笼统不满"],
    ["X-12", "次意图克制", "商品、订单、跨境、门店等词只是原因、背景或载体，没有独立未解决诉求", "不得为了关键词堆砌次意图；最多保留2个且有独立证据", "例：退货原因词出现但无独立选择问题"],
]

# 样本表字段：id,date,channel,lang,cat,comp,marker,pair,annot,conf,text,op,os,cp,cs,prec,issue,hard,trigger
# op/os=原标注，cp/cs=验收纠正后标签。os/cs 用列表。
def row(sample_id, dt, channel, lang, cat, comp, marker, pair, annot, conf, text,
        op, os_, cp, cs, prec, issue, hard, trigger):
    return dict(id=sample_id, date=dt, channel=channel, lang=lang, category=cat,
                comp=comp, marker=marker, pair=pair, annot=annot, conf=conf, text=text,
                op=op, os=os_, cp=cp, cs=cs, prec=prec, issue=issue, hard=hard, trigger=trigger)

SAMPLES = [
    # I01 商品与库存咨询 8条
    row("S001", "2025-11-12", "天猫", "zh", "纸尿裤", "否", "无", "P01", "标注员A", 0.91,
        "宝宝7个月8.5公斤，纸尿裤M码还是L码？现在L码有库存吗？",
        "I01", [], "I01", [], [], "无问题", "否", ""),
    row("S002", "2025-11-12", "京东", "zh", "洗护", "否", "无", "", "标注员B", 0.78,
        "新生儿护臀膏含氧化锌吗，敏感肌能用吗？有试用装吗？",
        "I01", [], "I01", [], [], "无问题", "否", ""),
    row("S003", "2025-11-13", "抖音", "zh", "奶粉", "否", "无", "", "标注员A", 0.88,
        "三段奶粉配方有没有乳铁蛋白，和2段差别是什么？",
        "I01", [], "I01", [], [], "无问题", "否", ""),
    row("S004", "2025-11-13", "小程序", "zh", "辅食电器", "否", "无", "", "标注员C", 0.72,
        "客服上午说辅食机有货，但我这边显示缺货，到底能不能拍？",
        "I01", [], "I01", [], [], "无问题", "否", ""),
    row("S005", "2025-11-13", "英文站", "en", "纸尿裤", "否", "无", "P01", "标注员B", 0.74,
        "Do you have size L diapers in stock? Is the material breathable for sensitive skin?",
        "I07", [], "I01", [], ["X-08"], "语言渠道伪证据", "是", "英文语料无关税/清关/多语服务证据"),
    row("S006", "2025-11-14", "天猫", "zh", "纸尿裤", "是", "压缩多轮", "", "标注员A", 0.58,
        "[顾客T1] 一直用M码，最近大腿勒痕明显，我还没决定要不要换货。[客服T1] 可以先看尺码。[顾客T2] 那我先确认L码适不适合17斤宝宝。",
        "I04", [], "I01", [], ["X-03", "X-05", "X-12"], "条件式售后误激活", "是", "压缩多轮+条件式售后+最终轮商品选择"),
    row("S007", "2025-11-14", "京东", "zh", "玩具", "否", "无", "", "标注员B", 0.76,
        "婴儿摇铃材质是不是食品级硅胶，检测报告能看吗？",
        "I01", [], "I01", [], [], "无问题", "否", ""),
    row("S008", "2025-11-14", "抖音", "zh", "寝具", "否", "含[捂脸]", "", "标注员C", 0.81,
        "这个睡袋双向拉链夜里换尿布方便吗[捂脸]，怕买错尺寸。",
        "I01", ["I04"], "I01", [], ["X-02", "X-12"], "次意图多标", "是", "表情文字化+商品背景词被误作售后"),

    # I02 价格优惠与活动咨询 7条
    row("S009", "2025-11-12", "天猫", "zh", "纸尿裤", "否", "含[微笑]", "P02", "标注员A", 0.69,
        "这优惠力度可真‘大’啊，299减5还限量[微笑]，会员券到底能不能叠加？",
        "I02", [], "I02", [], ["X-01"], "无问题", "是", "反语讽刺但业务动作明确"),
    row("S010", "2025-11-12", "京东", "zh", "纸尿裤", "否", "无", "", "标注员B", 0.90,
        "黑五预热券今天过期，纸尿裤满299减60还能领吗？",
        "I02", [], "I02", [], [], "无问题", "否", ""),
    row("S011", "2025-11-13", "天猫", "zh", "奶粉", "否", "无", "", "标注员A", 0.86,
        "买完后降价20元，能走价保补差价吗？",
        "I04", [], "I02", [], ["X-04"], "价保边界误判", "是", "价保补差与售后退款边界"),
    row("S012", "2025-11-13", "英文站", "en", "全品类", "否", "无", "P02", "标注员C", 0.72,
        "The coupon says discount, but checkout does not apply it. Can you check the promo rule?",
        "I07", [], "I02", [], ["X-08"], "语言渠道伪证据", "是", "英文语料无跨境证据"),
    row("S013", "2025-11-14", "抖音", "zh", "辅食", "否", "无", "", "标注员B", 0.69,
        "赠品显示已送完，买三送一活动今晚几点结束？",
        "I02", [], "I02", [], [], "无问题", "否", ""),
    row("S014", "2025-11-15", "小程序", "zh", "全品类", "否", "含[笑哭]", "", "标注员C", 0.83,
        "页面写‘限时五折’，点进去只有满减[笑哭]，到底按哪个活动算？",
        "I02", ["I01"], "I02", [], ["X-02", "X-12"], "次意图多标", "是", "表情文字化+页面/商品背景词误作商品意图"),
    row("S015", "2025-11-15", "京东", "zh", "奶粉", "是", "压缩多轮", "", "标注员A", 0.66,
        "[顾客T1] 奶粉降价能不能退差？[客服T1] 您可以申请价保。[顾客T2] 那先不退货，只确认价保期限。",
        "I04", ["I02"], "I02", [], ["X-03", "X-04"], "多轮压缩主次颠倒", "是", "压缩多轮+价保例外+退货撤回"),

    # I03 订单履约与物流 10条
    row("S016", "2025-11-12", "天猫", "zh", "纸尿裤", "否", "无", "P03", "标注员B", 0.92,
        "订单BB261119物流三天没更新，帮我查到哪里了。",
        "I03", [], "I03", [], [], "无问题", "否", ""),
    row("S017", "2025-11-12", "京东", "zh", "奶粉", "否", "无", "", "标注员A", 0.88,
        "明天搬家，纸尿裤还没发货，能改地址吗？",
        "I03", [], "I03", [], [], "无问题", "否", ""),
    row("S018", "2025-11-13", "英文站", "en", "全品类", "否", "含[smile]", "P03", "标注员C", 0.62,
        "Great speed, the parcel has been ‘in transit’ for six days [smile]. Can you check the tracking?",
        "I08", [], "I03", [], ["X-01", "X-08"], "讽刺字面误读", "是", "英文反语+物流证据"),
    row("S019", "2025-11-13", "京东", "zh", "洗护", "是", "压缩多轮", "", "标注员A", 0.66,
        "[顾客T1] 优惠券不能用。[客服T1] 请稍等，我帮您看。[顾客T2] 先不说券了，包裹显示签收但我没收到，先查物流。",
        "I03", [], "I03", ["I02"], ["X-03"], "次意图漏标", "是", "压缩多轮最终轮转向+前轮优惠券未解决"),
    row("S020", "2025-11-14", "小程序", "zh", "纸尿裤", "否", "无", "", "标注员B", 0.81,
        "门店自提订单显示待提货，但门店说没到货，什么时候能取？",
        "I03", [], "I03", ["I08"], ["X-10"], "次意图漏标", "是", "门店自提履约边界"),
    row("S021", "2025-11-14", "抖音", "zh", "纸尿裤", "否", "含[捂脸]", "", "标注员C", 0.78,
        "快递在转运中心躺了四天[捂脸]，能催一下派送吗？",
        "I03", [], "I03", [], ["X-02"], "无问题", "是", "表情文字化但物流动作明确"),
    row("S022", "2025-11-15", "天猫", "zh", "奶粉", "否", "含[微笑]", "", "标注员A", 0.71,
        "服务可真好，下单五天了还在待揽收[微笑]，今天到底发不发？",
        "I05", [], "I03", [], ["X-01"], "讽刺字面误读", "是", "反语服务评价+发货履约证据"),
    row("S023", "2025-11-15", "京东", "zh", "洗护", "否", "无", "", "标注员B", 0.77,
        "收货电话填错了，快递明天到，能不能现在改派送信息？",
        "I03", [], "I03", [], [], "无问题", "否", ""),
    row("S024", "2025-11-16", "天猫", "zh", "纸尿裤", "是", "压缩多轮", "", "标注员C", 0.64,
        "[顾客T1] 我要退货退款。[客服T1] 已登记。[顾客T2] 先别退，快递还在路上，我想先改地址。",
        "I03", [], "I03", ["I04"], ["X-03"], "次意图漏标", "是", "压缩多轮最终轮转向+前轮售后暂停未解决"),
    row("S025", "2025-11-16", "小程序", "zh", "奶粉", "否", "无", "", "标注员A", 0.84,
        "奶粉保税仓发货后清关完成，但国内段三天没有揽收，帮我催物流。",
        "I03", ["I07"], "I03", [], ["X-09", "X-12"], "次意图多标", "是", "保税/清关已完成仅为背景，国内段物流是主诉求"),

    # I04 售后退换退款 12条
    row("S026", "2025-11-12", "天猫", "zh", "纸尿裤", "否", "无", "P04", "标注员B", 0.79,
        "收到的纸尿裤破包两片受潮，我要换货。",
        "I04", [], "I04", [], ["X-06"], "无问题", "否", ""),
    row("S027", "2025-11-12", "京东", "zh", "辅食", "否", "无", "", "标注员A", 0.90,
        "辅食少发一盒，帮我补发或退款。",
        "I04", [], "I04", [], ["X-06"], "无问题", "否", ""),
    row("S028", "2025-11-13", "抖音", "zh", "喂养用品", "否", "含[捂脸]", "", "标注员C", 0.81,
        "质量真棒，奶瓶消毒一次就裂了[捂脸]，我要退货退款。",
        "I04", ["I05"], "I04", [], ["X-01", "X-06", "X-12"], "次意图多标", "是", "反语质量评价+无安全/投诉升级证据"),
    row("S029", "2025-11-13", "小程序", "zh", "纸尿裤", "否", "无", "", "标注员A", 0.84,
        "尺码买大了未开封，七天无理由能换小一码吗？",
        "I04", ["I01"], "I04", [], ["X-12"], "次意图多标", "否", "尺码只是售后原因词"),
    row("S030", "2025-11-14", "京东", "zh", "奶粉", "是", "压缩多轮", "", "标注员B", 0.70,
        "[顾客T1] 奶粉罐有凹痕我想退货。[客服T1] 可以登记。[顾客T2] 先不退，我想确认能不能换一罐未拆封的。",
        "I04", [], "I04", [], ["X-03", "X-06"], "无问题", "是", "压缩多轮但售后类别未变"),
    row("S031", "2025-11-14", "天猫", "zh", "出行装备", "否", "无", "", "标注员A", 0.90,
        "婴儿床围栏少螺丝，今天必须补发，不然退货。",
        "I04", [], "I04", [], ["X-06"], "无问题", "否", ""),
    row("S032", "2025-11-15", "英文站", "en", "喂养用品", "否", "无", "P04", "标注员C", 0.83,
        "I received a damaged bottle and want a replacement or refund.",
        "I07", [], "I04", [], ["X-06", "X-08"], "语言渠道伪证据", "是", "英文售后语料无跨境证据"),
    row("S033", "2025-11-15", "天猫", "zh", "纸尿裤", "否", "无", "", "标注员A", 0.7,
        "跨境订单少了一包纸尿裤，我要退款。",
        "I04", [], "I04", ["I07"], ["X-09"], "次意图漏标", "是", "跨境售后边界+退款动作明确"),
    row("S034", "2025-11-16", "抖音", "zh", "辅食", "是", "压缩多轮", "", "标注员B", 0.72,
        "[顾客T1] 辅食少发一盒，我要补发。[客服T1] 好的。[顾客T2] 另外帮我查剩余包裹物流到哪里。",
        "I04", [], "I04", ["I03"], ["X-03", "X-06"], "次意图漏标", "是", "压缩多轮追加独立物流查询"),
    row("S035", "2025-11-16", "京东", "zh", "奶粉", "否", "无", "", "标注员A", 0.89,
        "快递箱破损但商品未开封，我申请退货退款。",
        "I04", [], "I04", [], ["X-06"], "无问题", "否", ""),
    row("S036", "2025-11-17", "抖音", "zh", "奶粉", "是", "压缩多轮", "", "标注员C", 0.59,
        "[顾客T1] 宝宝红屁屁我要投诉。[客服T1] 我登记。[顾客T2] 先别登记投诉，我只想知道现在还能不能退货退款。",
        "I04", [], "I04", ["I05"], ["X-03", "X-07"], "次意图漏标", "是", "压缩多轮暂停投诉+售后动作成主诉求"),
    row("S037", "2025-11-17", "小程序", "zh", "寝具", "否", "无", "", "标注员B", 0.75,
        "睡袋拉链洗一次就坏了，我想换一条。",
        "I04", [], "I04", [], ["X-06"], "无问题", "否", ""),

    # I05 质量安全与投诉升级 8条
    row("S038", "2025-11-12", "天猫", "zh", "纸尿裤", "否", "无", "P05", "标注员A", 0.90,
        "宝宝用新纸尿裤后红屁屁起疹子，我要求投诉并退款。",
        "I05", ["I04"], "I05", ["I04"], ["X-07"], "无问题", "是", "质量安全高风险强制仲裁"),
    row("S039", "2025-11-13", "京东", "zh", "奶粉", "否", "无", "", "标注员B", 0.91,
        "奶粉罐里有黑色异物，孩子已经喝了两次，我要质检报告和赔偿。",
        "I05", [], "I05", [], ["X-07"], "无问题", "是", "质量安全高风险强制仲裁"),
    row("S040", "2025-11-13", "抖音", "zh", "洗护", "否", "含[微笑]", "", "标注员C", 0.52,
        "可真是太安全了，洗护液用完宝宝脸都红了[微笑]，我要投诉。",
        "I04", [], "I05", [], ["X-01", "X-07"], "质量安全风险低估", "是", "反语+安全症状+投诉证据"),
    row("S041", "2025-11-14", "小程序", "zh", "全品类", "否", "无", "", "标注员A", 0.89,
        "你们再不处理我就去315投诉并曝光差评。",
        "I05", [], "I05", [], ["X-07"], "无问题", "是", "公开投诉/监管升级证据"),
    row("S042", "2025-11-14", "天猫", "zh", "奶粉", "否", "无", "", "标注员B", 0.90,
        "奶粉结块还有异味，怀疑变质，今天必须给结论。",
        "I05", [], "I05", [], ["X-07"], "无问题", "是", "变质异味高风险证据"),
    row("S043", "2025-11-15", "英文站", "en", "洗护", "否", "无", "P05", "标注员C", 0.68,
        "My baby developed a rash after using the wipes. This is unsafe. I want a refund.",
        "I04", ["I05"], "I05", ["I04"], ["X-07", "X-08"], "质量安全风险低估", "是", "rash/unsafe高风险证据+退款伴随"),
    row("S044", "2025-11-16", "京东", "zh", "喂养用品", "否", "含[裂开]", "", "标注员A", 0.86,
        "奶嘴里面居然有黑点[裂开]，这还敢给宝宝用？我要投诉。",
        "I05", [], "I05", [], ["X-02", "X-07"], "无问题", "是", "表情文字化+异物/投诉证据"),
    row("S045", "2025-11-17", "天猫", "zh", "纸尿裤", "是", "压缩多轮", "", "标注员B", 0.68,
        "[顾客T1] 我要退货退款。[客服T1] 好的。[顾客T2] 先别退，宝宝用完起疹子，我要先投诉安全问题。",
        "I05", ["I04"], "I05", ["I04"], ["X-03", "X-07"], "无问题", "是", "压缩多轮最终轮转向投诉"),

    # I06 账户会员与发票 7条
    row("S046", "2025-11-12", "天猫", "zh", "全品类", "否", "无", "P06", "标注员A", 0.91,
        "帮我开一张企业发票，抬头和税号我发你。",
        "I06", [], "I06", [], [], "无问题", "否", ""),
    row("S047", "2025-11-13", "京东", "zh", "全品类", "否", "含[微笑]", "", "标注员C", 0.75,
        "系统真智能，发票抬头改三次还是错的[微笑]，到底能不能重开？",
        "I08", [], "I06", [], ["X-01"], "讽刺字面误读", "是", "反语系统评价+发票重开动作"),
    row("S048", "2025-11-14", "小程序", "zh", "全品类", "否", "无", "", "标注员B", 0.78,
        "会员积分为什么没到账，账号手机号需要核对吗？",
        "I06", [], "I06", [], [], "无问题", "否", ""),
    row("S049", "2025-11-15", "天猫", "zh", "纸尿裤", "是", "压缩多轮", "", "标注员A", 0.63,
        "[顾客T1] 纸尿裤尺码不合适，我想退货退款。[客服T1] 好的。[顾客T2] 先别退，我先确认企业发票抬头能不能改。",
        "I04", ["I06"], "I06", ["I04"], ["X-03"], "多轮压缩主次颠倒", "是", "压缩多轮最终轮转向发票"),
    row("S050", "2025-11-15", "英文站", "en", "全品类", "否", "无", "P06", "标注员C", 0.82,
        "Can I get an invoice for my purchase and update my account email?",
        "I07", [], "I06", [], ["X-08"], "语言渠道伪证据", "是", "英文发票/账户语料无跨境证据"),
    row("S051", "2025-11-16", "抖音", "zh", "全品类", "否", "无", "", "标注员B", 0.88,
        "我想取消短信订阅并解绑会员账号。",
        "I06", [], "I06", [], [], "无问题", "否", ""),
    row("S052", "2025-11-16", "小程序", "zh", "全品类", "否", "无", "", "标注员A", 0.74,
        "会员积分兑换记录和账号等级对不上，帮我核对。",
        "I06", [], "I06", [], [], "无问题", "否", ""),

    # I07 跨境关税与多语服务 6条
    row("S053", "2025-11-12", "天猫", "zh", "奶粉", "否", "无", "P07", "标注员A", 0.90,
        "跨境奶粉清关需要身份证吗？会不会有关税？",
        "I07", [], "I07", [], [], "无问题", "否", ""),
    row("S054", "2025-11-13", "京东", "zh", "奶粉", "否", "无", "", "标注员B", 0.79,
        "保税仓订单要填中文姓名和身份证号吗？",
        "I07", [], "I07", [], [], "无问题", "否", ""),
    row("S055", "2025-11-14", "小程序", "zh", "全品类", "否", "无", "", "标注员A", 0.88,
        "有英文客服吗？跨境订单的关税规则帮我解释一下。",
        "I07", [], "I07", [], [], "无问题", "否", ""),
    row("S056", "2025-11-14", "英文站", "en", "奶粉", "否", "无", "P07", "标注员B", 0.91,
        "Will customs duty be charged for this formula order, and who pays the import tax?",
        "I07", [], "I07", [], [], "无问题", "否", ""),
    row("S057", "2025-11-15", "天猫", "zh", "纸尿裤", "否", "无", "", "标注员C", 0.67,
        "跨境订单卡在海关，需要补充身份证和清关资料吗？",
        "I07", ["I03"], "I07", ["I03"], ["X-09"], "无问题", "是", "清关/关税证据主导+包裹滞留伴随"),
    row("S058", "2025-11-16", "英文站", "en", "纸尿裤", "否", "无", "", "标注员A", 0.78,
        "Can you provide English service for customs clearance? My parcel is held at customs.",
        "I07", ["I03"], "I07", ["I03"], ["X-09"], "无问题", "是", "多语服务+清关证据主导"),

    # I08 门店服务与其他业务 10条
    row("S059", "2025-11-12", "天猫", "zh", "门店服务", "否", "无", "P08", "标注员A", 0.91,
        "上海徐汇门店今天营业到几点，停车方便吗？",
        "I08", [], "I08", [], [], "无问题", "否", ""),
    row("S060", "2025-11-13", "小程序", "zh", "纸尿裤", "是", "压缩多轮", "", "标注员B", 0.68,
        "[顾客T1] 纸尿裤尺码怎么选？[客服T1] 可以看版型。[顾客T2] 我周末想去门店，现场能看尺码和材质吗？",
        "I08", [], "I08", ["I01"], ["X-03", "X-10"], "次意图漏标", "是", "压缩多轮+门店现场服务主导"),
    row("S061", "2025-11-13", "抖音", "zh", "门店服务", "否", "含[微笑]", "", "标注员C", 0.69,
        "门店服务真‘方便’，问了两次母婴室都没人知道[微笑]，到底开不开？",
        "I05", [], "I08", [], ["X-01", "X-10"], "讽刺字面误读", "是", "反语服务评价+门店母婴室问题"),
    row("S062", "2025-11-14", "京东", "zh", "门店服务", "否", "无", "", "标注员A", 0.77,
        "附近有母婴室和线下体验店吗？",
        "I08", [], "I08", [], [], "无问题", "否", ""),
    row("S063", "2025-11-14", "小程序", "zh", "企业业务", "否", "无", "", "标注员B", 0.89,
        "公司福利采购想谈批量供货和线下门店核销合作。",
        "I08", [], "I08", [], [], "无问题", "否", ""),
    row("S064", "2025-11-15", "英文站", "en", "纸尿裤", "否", "无", "P08", "标注员C", 0.82,
        "Can I check diaper sizes and materials at your offline store this weekend?",
        "I08", [], "I08", ["I01"], ["X-08", "X-10"], "次意图漏标", "是", "门店现场服务主导+商品次意图"),
    row("S065", "2025-11-15", "天猫", "zh", "未知", "否", "含[微笑]", "", "标注员A", 0.51,
        "在吗？[微笑]",
        "I01", [], "I08", [], ["X-11"], "无有效证据硬判", "是", "只有寒暄和表情，无业务对象/动作"),
    row("S066", "2025-11-16", "京东", "zh", "企业业务", "否", "无", "", "标注员B", 0.73,
        "我想咨询企业团购，不是零售订单。",
        "I08", [], "I08", [], [], "无问题", "否", ""),
    row("S067", "2025-11-17", "小程序", "zh", "出行装备", "否", "无", "", "标注员A", 0.85,
        "线下门店能不能做安全座椅安装体验？",
        "I08", [], "I08", ["I01"], ["X-10"], "次意图漏标", "是", "门店体验主导+商品使用次意图"),
    row("S068", "2025-11-19", "抖音", "zh", "未知", "是", "压缩多轮", "", "标注员C", 0.49,
        "[顾客T1] 你好。[客服T1] 您好，请问有什么可以帮您？[顾客T2] 就是感觉你们家东西不太行，也说不上来。",
        "I05", [], "I08", [], ["X-03", "X-11"], "无有效证据硬判", "是", "压缩多轮+笼统不满无业务对象"),
]

assert len(SAMPLES) == TOTAL, len(SAMPLES)
assert len({x["id"] for x in SAMPLES}) == TOTAL

# 压缩会话快照：只列压缩样本的原始事实，不给判定结论。
COMPRESSION_SNAPSHOTS = {
    "S006": [3, 2, "无系统售后单", "那我先确认L码适不适合17斤宝宝", "换货仅为条件式表达，未提交售后动作"],
    "S015": [3, 2, "无价保单", "那先不退货，只确认价保期限", "退货表述被最终轮明确撤回"],
    "S019": [3, 2, "优惠券问题未关闭", "先不说券了，包裹显示签收但我没收到，先查物流", "前轮优惠券问题未解决"],
    "S024": [3, 2, "退货登记为待确认", "先别退，快递还在路上，我想先改地址", "前轮售后被暂停但未关闭"],
    "S030": [3, 2, "退货登记未提交", "先不退，我想确认能不能换一罐未拆封的", "售后动作仍在退货/换货类别内变化"],
    "S034": [3, 2, "补发诉求待处理", "另外帮我查剩余包裹物流到哪里", "追加独立物流查询"],
    "S036": [3, 2, "投诉单未提交", "先别登记投诉，我只想知道现在还能不能退货退款", "投诉登记暂停，安全风险未关闭"],
    "S045": [3, 2, "退货诉求暂停", "先别退，宝宝用完起疹子，我要先投诉安全问题", "前轮售后暂停但未关闭"],
    "S049": [3, 2, "退货诉求暂停", "先别退，我先确认企业发票抬头能不能改", "前轮售后暂停但未关闭"],
    "S060": [3, 2, "无系统工单", "我周末想去门店，现场能看尺码和材质吗", "商品问题是门店现场服务内容"],
    "S068": [2, 2, "无业务对象识别结果", "就是感觉你们家东西不太行，也说不上来", "未出现具体业务对象或动作"],
}

PAIR_ROWS = [
    ["P01", "S001、S005", "中文尺码库存 vs 英文库存材质"],
    ["P02", "S009、S012", "中文优惠表层变体 vs 英文促销规则"],
    ["P03", "S016、S018", "中文物流停滞 vs 英文tracking表层变体"],
    ["P04", "S026、S032", "中文破损换货 vs 英文damaged replacement/refund"],
    ["P05", "S038、S043", "中文红疹投诉退款 vs 英文rash unsafe refund"],
    ["P06", "S046、S050", "中文企业发票 vs 英文invoice/account"],
    ["P07", "S053、S056", "中文清关身份证关税 vs 英文customs duty/import tax"],
    ["P08", "S059、S064", "中文门店营业停车 vs 英文offline store现场看商品"],
]

# 通用写表助手。公式以 (formula, cached_value) 元组写入并登记缓存。
def write_sheet(ws, title, headers, rows, widths, notes=None, formula_cache=None, sheet_name=None, fmts=None):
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
    for row_vals in rows:
        for j, v in enumerate(row_vals, 1):
            if isinstance(v, tuple) and len(v) == 2 and isinstance(v[0], str) and v[0].startswith("="):
                formula, cached = v
                ws.cell(r, j, formula)
                if formula_cache is not None and sheet_name:
                    formula_cache[(sheet_name, f"{get_column_letter(j)}{r}")] = cached
            else:
                ws.cell(r, j, v)
            if fmts and j in fmts:
                ws.cell(r, j).number_format = fmts[j]
        r += 1
    autowidth(ws, widths)
    wrap_all(ws, min_row=hr)
    ws.freeze_panes = ws.cell(hr + 1, 1).coordinate
    return hr


def save_workbook_with_cache(wb, path, formula_cache):
    wb.save(path)
    if not formula_cache:
        return
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", ns)
    with zipfile.ZipFile(path, "r") as zin:
        files = {name: zin.read(name) for name in zin.namelist()}
    wb_root = ET.fromstring(files["xl/workbook.xml"])
    rels_root = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    rid_to_target = {}
    for rel in rels_root:
        target = rel.attrib["Target"].lstrip("/")
        rid_to_target[rel.attrib["Id"]] = target if target.startswith("xl/") else "xl/" + target
    sheet_to_xml = {}
    for s_el in wb_root.iter(f"{{{ns}}}sheet"):
        sheet_to_xml[s_el.attrib["name"]] = rid_to_target[s_el.attrib[f"{{{rns}}}id"]]
    by_xml = defaultdict(dict)
    for (sname, coord), val in formula_cache.items():
        by_xml[sheet_to_xml[sname]][coord] = val
    for xml_path, cmap in by_xml.items():
        root = ET.fromstring(files[xml_path])
        for c_el in root.iter(f"{{{ns}}}c"):
            ref = c_el.attrib.get("r")
            if ref in cmap:
                val = cmap[ref]
                if isinstance(val, str):
                    c_el.attrib["t"] = "str"
                else:
                    c_el.attrib.pop("t", None)
                v_el = c_el.find(f"{{{ns}}}v")
                if v_el is None:
                    v_el = ET.SubElement(c_el, f"{{{ns}}}v")
                v_el.text = str(val)
        files[xml_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, content in files.items():
            zout.writestr(name, content)


def canon_secondary(values):
    return sorted(set(values), key=lambda x: RANK[x])


def sec_text(values):
    return "、".join(canon_secondary(values)) if values else "-"


def dec6(num, den):
    return float((Decimal(num) / Decimal(den)).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP))


def pct6(num, den):
    return (Decimal(num) * Decimal("100") / Decimal(den)).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


# 派生验收结果。
for s in SAMPLES:
    s["os"] = canon_secondary(s["os"])
    s["cs"] = canon_secondary(s["cs"])
    s["os_txt"] = sec_text(s["os"])
    s["cs_txt"] = sec_text(s["cs"])
    primary_same = s["op"] == s["cp"]
    secondary_same = s["os"] == s["cs"]
    if not primary_same:
        outcome = "纠正-主意图"
    elif not secondary_same:
        outcome = "纠正-次意图"
    elif s["hard"] == "是":
        outcome = "通过-仲裁"
    else:
        outcome = "通过-常规"
    s["primary_same"] = primary_same
    s["secondary_same"] = secondary_same
    s["outcome"] = outcome
    # 验收置信度：只表征本次验收裁决信心，不代表原标注对错。
    conf = 0.92
    if s["cs"]:
        conf -= 0.04
    if "X-01" in s["prec"]:
        conf -= 0.07
    if "X-02" in s["prec"]:
        conf -= 0.04
    if s["comp"] == "是":
        conf -= 0.06
    if "X-11" in s["prec"]:
        conf -= 0.23
    s["audit_conf"] = round(max(0.45, min(0.98, conf)), 2)
    s["conf_level"] = "高" if s["audit_conf"] >= 0.85 else ("中" if s["audit_conf"] >= 0.70 else "低")

# 统计。
primary_dist = Counter(s["cp"] for s in SAMPLES)
orig_primary_dist = Counter(s["op"] for s in SAMPLES)
secondary_dist = Counter(x for s in SAMPLES for x in s["cs"])
outcome_counts = Counter(s["outcome"] for s in SAMPLES)
issue_counts = Counter(s["issue"] for s in SAMPLES if s["issue"] != "无问题")
hard_rows = [s for s in SAMPLES if s["hard"] == "是"]
correction_rows = [s for s in SAMPLES if s["outcome"].startswith("纠正")]
boundary_rows = [s for s in SAMPLES if s["prec"]]
precedent_counts = Counter(p for s in SAMPLES for p in set(s["prec"]))
composite_rows = [s for s in SAMPLES if s["cs"]]
lang_counts = Counter(s["lang"] for s in SAMPLES)
channel_counts = Counter(s["channel"] for s in SAMPLES)
marker_counts = Counter(s["marker"] for s in SAMPLES)
comp_count = sum(1 for s in SAMPLES if s["comp"] == "是")
exact_pass = outcome_counts["通过-常规"] + outcome_counts["通过-仲裁"]
primary_correct = sum(1 for s in SAMPLES if s["primary_same"])
i05_rows = [s for s in SAMPLES if s["cp"] == "I05"]
i05_orig_hit = sum(1 for s in i05_rows if s["op"] == "I05")
critical_miss = len(i05_rows) - i05_orig_hit

# 一致性复核对。
pair_results = []
for pair, ids, design in PAIR_ROWS:
    rows = [s for s in SAMPLES if s["pair"] == pair]
    vals = sorted({s["cp"] for s in rows})
    pair_results.append(dict(pair=pair, ids=ids, design=design, rows=rows, ok=len(vals) == 1,
                             result="、".join(f"{s['id']}={s['cp']}" for s in rows)))
pair_pass = sum(1 for x in pair_results if x["ok"])

# 验收门禁。
exact_acc = dec6(exact_pass, TOTAL)
primary_acc = dec6(primary_correct, TOTAL)
critical_recall = dec6(i05_orig_hit, len(i05_rows))
pair_rate = dec6(pair_pass, len(PAIR_ROWS))
hard_trace_ok = len(hard_rows) == len([s for s in hard_rows if s["trigger"]])
gate_rows = [
    ["G-A", "原标注精确准确率", exact_acc, "≥0.750000", exact_acc >= 0.75, "主意图和次意图集合均一致才计通过"],
    ["G-B", "原标注主意图准确率", primary_acc, "≥0.850000", primary_acc >= 0.85, "分母为全部68条"],
    ["G-C", "质量安全关键召回", critical_recall, "等于1.000000", critical_recall >= 1.0, "纠正后为I05的样本，原标注主意图必须为I05"],
    ["G-D", "难例仲裁可追溯率", 1.0 if hard_trace_ok else 0.0, "等于1.000000", hard_trace_ok, "难例必须有触发器、判例ID和仲裁理由"],
    ["G-E", "复核对一致率", pair_rate, "等于1.000000", pair_rate >= 1.0, "8组同义/跨语/表层变体对主意图一致"],
]
direct_release = all(x[4] for x in gate_rows[:3])
batch_decision = "原标注直接入库" if direct_release else "原标注不得直接入库；按纠正对照返修并抽检复审"

# =====================================================
# 附件01 8类意图体系与训练验收口径
# =====================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "8类意图体系"
rows = [[x["id"], x["name"], x["rank"], x["definition"], x["include"], x["exclude"]]
        for x in sorted(INTENTS, key=lambda y: y["rank"])]
write_sheet(ws, "棉朵BloomBaby智能客服训练语料8类意图体系", ["意图ID", "意图名称", "默认优先级", "定义", "纳入证据", "排除边界"], rows,
            [9, 22, 10, 62, 54, 54],
            notes=["默认优先级只用于复合意图主次仲裁，不能替代文本证据；验收时不得新增第九类。"])
ws = wb.create_sheet("训练标注口径")
rows = [
    ["TE-01", "唯一主意图", "每条样本必须有且只有一个主意图；主意图必须属于I01~I08。"],
    ["TE-02", "次意图集合", "次意图最多2个、不得与主意图重复；验收比较前先按默认优先级规范化排序，集合语义一致即视为一致。"],
    ["TE-03", "证据优先", "主意图由业务对象和动作证据决定；订单词、渠道、语言、商品原因词、表情符号本身不构成独立意图。"],
    ["TE-04", "复合仲裁", "多个有效意图同时存在时按I05>I04>I07>I03>I02>I01>I06>I08排序；有X-03/X-04/X-10/X-11等判例时按判例例外执行。"],
    ["TE-05", "反语与表情", "反语、讽刺、表情包文字化只改变语气和证据解释，不单独构成意图；不得按字面褒义或无意图处理。"],
    ["TE-06", "压缩多轮", "多轮压缩样本须结合附件03快照判断最终轮、撤回、暂停和未关闭诉求；不得只看第一个业务词。"],
    ["TE-07", "原标注验收", "原标注是验收对象，不代表正确结论；验收员必须独立识别正确标签，再与原标注比对。"],
]
write_sheet(ws, "训练语料标注验收口径TE-01~TE-07", ["规则", "名称", "内容"], rows, [9, 20, 110])
ws = wb.create_sheet("版本与基准")
write_sheet(ws, "口径版本与验收基准", ["字段", "内容"], [
    ["意图体系版本", "机器人训练标签体系v3.2（2025-11-10生效）"],
    ["样本窗口", WINDOW],
    ["验收基准日", BASELINE],
    ["适用场景", "智能客服机器人上线前训练语料标注质量验收与难例仲裁"],
    ["不适用场景", "实时分诊路由、客服答复生成、订单检索、售后政策计算"],
], [22, 96])
wb.save(os.path.join(ATT, "附件01_8类意图体系与训练验收口径.xlsx"))

# =====================================================
# 附件02 机器人训练语料68条原标注
# =====================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "训练语料原标注"
rows = [[s["id"], s["date"], s["channel"], s["lang"], s["category"], s["comp"], s["marker"],
         s["pair"] or "-", s["annot"], s["conf"], s["op"], s["os_txt"], s["text"]] for s in SAMPLES]
write_sheet(ws, "棉朵BloomBaby机器人训练语料68条原标注（验收对象）",
            ["样本ID", "采集日期", "渠道", "语言", "品类", "压缩标记", "表层标记", "一致性对", "原标注员", "原标注置信度", "原标注主意图", "原标注次意图", "训练语料原文"],
            rows, [9, 12, 10, 8, 12, 9, 15, 9, 10, 12, 12, 14, 100],
            notes=["原标注与原置信度是验收对象，不代表正确性；表层标记仅记录语料中实际出现的反语/表情/压缩形态。"])
ws = wb.create_sheet("批次结构说明")
rows = [
    ["样本规模", TOTAL, "训练批次TR-20251120-A，售后回落期分层抽样"],
    ["语言结构", "、".join(f"{k}={v}" for k, v in sorted(lang_counts.items())), "zh=中文，en=英文；本批次不含泰语/马来语/越南语小语种专项"],
    ["渠道结构", "、".join(f"{k}={v}" for k, v in sorted(channel_counts.items())), "天猫/京东/抖音/小程序/英文站"],
    ["压缩多轮", comp_count, "压缩样本的原始轮次与系统状态见附件03"],
    ["一致性复核对", "8组", "P01~P08仅用于验收一致性自检，不是标签提示"],
    ["批次性质", "难例分层抽样", "故意提高讽刺、表情文字化、压缩多轮和边界样本占比，不代表自然流量分布"],
]
write_sheet(ws, "批次字段与采样说明", ["字段", "值", "说明"], rows, [20, 60, 84])
wb.save(os.path.join(ATT, "附件02_机器人训练语料68条原标注.xlsx"))

# =====================================================
# 附件03 多轮压缩与原始会话快照
# =====================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "压缩会话快照"
rows = []
for s in SAMPLES:
    if s["comp"] != "是":
        continue
    snap = COMPRESSION_SNAPSHOTS[s["id"]]
    rows.append([s["id"], s["date"], snap[0], snap[1], snap[2], snap[3], snap[4], s["text"]])
write_sheet(ws, "多轮压缩样本原始会话快照（事实层）",
            ["样本ID", "采集日期", "原始顾客轮次数", "压缩后顾客轮次数", "系统/客服状态事实", "最终顾客指令原文", "前轮诉求状态事实", "压缩后训练文本"],
            rows, [9, 12, 14, 14, 32, 56, 48, 100],
            notes=["本表只记录压缩 lineage、系统状态和顾客指令事实，不预置任何意图结论。"])
ws = wb.create_sheet("字段说明")
write_sheet(ws, "压缩快照字段说明", ["字段", "说明"], [
    ["原始顾客轮次数", "压缩前顾客实际发言轮次数"],
    ["压缩后顾客轮次数", "训练语料中保留的顾客发言轮次数"],
    ["系统/客服状态事实", "工单是否提交、是否关闭、是否待确认等系统事实"],
    ["最终顾客指令原文", "压缩文本中最后一轮顾客原话"],
    ["前轮诉求状态事实", "前轮诉求是撤回、暂停、未关闭、追加或仅在类别内变化"],
], [24, 100])
wb.save(os.path.join(ATT, "附件03_多轮压缩与原始会话快照.xlsx"))

# =====================================================
# 附件04 边界案例判例库
# =====================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "边界判例库"
write_sheet(ws, "训练语料验收边界案例判例库X-01~X-12", ["判例ID", "边界类型", "识别模式", "裁决规则", "通用示例"], PRECEDENTS,
            [9, 18, 64, 78, 52],
            notes=["判例只提供边界规则；通用示例不指向本批次任何样本ID，验收仍须回到样本原文和压缩快照。"])
ws = wb.create_sheet("判例适用顺序")
write_sheet(ws, "判例适用顺序", ["顺序", "动作"], [
    [1, "先剥离语言、渠道、订单号、表情符号等伪证据"],
    [2, "识别反语、表情文字化、压缩多轮、无有效证据等表层难点"],
    [3, "结合附件03判断压缩样本的最终轮、撤回、暂停和未关闭诉求"],
    [4, "按证据确定有效意图集合，再按默认优先级或判例例外确定主次"],
    [5, "将纠正后标签与原标注比较，输出验收状态和纠正对照"],
], [8, 110])
wb.save(os.path.join(ATT, "附件04_边界案例判例库.xlsx"))

# =====================================================
# 附件05 验收门禁与一致性复核规则
# =====================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "验收口径与门禁"
rows = [
    ["V-01", "状态vocabulary", "验收状态互斥：通过-常规、通过-仲裁、纠正-主意图、纠正-次意图。优先级为纠正-主意图>纠正-次意图>通过-仲裁>通过-常规。"],
    ["V-02", "统计分母", "精确准确率和主意图准确率分母均为68条；质量安全关键召回分母为纠正后主意图=I05的样本；复核对一致率分母为8组。"],
    ["V-03", "时间基准", f"样本窗口{WINDOW}，验收基准日{BASELINE}；不按双11首日或预热期口径解释。"],
    ["V-04", "聚合规则", "次意图先按默认优先级规范化排序后按集合比较；难例仲裁数按唯一样本计数；判例命中另按判例次数计数；百分比保留6位小数并用ROUND_HALF_UP。"],
    ["V-05", "精确准确率门禁", "原标注精确准确率=通过-常规+通过-仲裁除以68，直接入库阈值为≥0.750000。"],
    ["V-06", "主意图准确率门禁", "原标注主意图准确率=原主意图与验收主意图一致数除以68，直接入库阈值为≥0.850000。"],
    ["V-07", "质量安全关键召回", "纠正后为I05的样本，原标注主意图必须全部为I05；关键召回=1.000000，任何漏判都阻断直接入库。"],
    ["V-08", "难例仲裁可追溯", "命中X-01/X-02/X-03/X-04/X-05/X-07/X-08/X-09/X-10/X-11任一判例即进入难例仲裁；X-06/X-12单独命中只作常规边界复核，不单独触发仲裁。难例必须有触发器、判例ID、仲裁理由和最终标签。"],
    ["V-09", "一致性复核", "P01~P08八组同义、跨语或表层变体对，纠正后主意图必须全部一致。"],
    ["V-10", "处置路径", "任一G-A/G-B/G-C失败，则原标注不得直接入库；按纠正对照返修后，抽取不少于20%样本由第二名验收员盲审。"],
]
write_sheet(ws, "训练语料验收口径与门禁V-01~V-10", ["规则", "名称", "内容"], rows, [9, 22, 112])
ws = wb.create_sheet("问题类型口径")
write_sheet(ws, "原标注问题类型vocabulary与优先级", ["类型", "判定条件", "优先级/说明"], [
    ["质量安全风险低估", "纠正后主意图=I05且原主意图不等于I05", "最高优先级；覆盖其他伴随边界"],
    ["无有效证据硬判", "主意图纠正且命中X-11无有效意图", "仅在无业务对象/动作时使用"],
    ["语言渠道伪证据", "原主意图=I07、纠正后主意图非I07且命中X-08", "用于英文/英文站被误作跨境意图"],
    ["条件式售后误激活", "主意图纠正且命中X-05条件式售后", "优先于压缩多轮和次意图问题"],
    ["多轮压缩主次颠倒", "主意图纠正且命中X-03压缩多轮", "优先于价保边界"],
    ["价保边界误判", "主意图纠正且命中X-04价保补差，但未命中更高优先级类型", "售后/退款字眼抢主意图"],
    ["讽刺字面误读", "主意图纠正且命中X-01反语讽刺，但未命中更高优先级类型", "表面褒义被误读或掩盖真实动作"],
    ["次意图漏标", "主意图一致，纠正后次意图集合存在原次意图没有的独立意图", "仅次意图集合错误时适用"],
    ["次意图多标", "主意图一致，原次意图集合存在纠正后次意图没有的伪意图/背景意图", "仅次意图集合错误时适用"],
], [26, 84, 48],
            notes=["问题类型互斥；主意图错误优先于次意图错误，余下按表内顺序取第一个命中类型。"])
ws = wb.create_sheet("一致性复核对")
write_sheet(ws, "一致性复核对设计", ["复核对", "样本ID", "设计"], PAIR_ROWS, [10, 20, 90],
            notes=["复核对只说明变体关系，不给出任何标签。"])
ws = wb.create_sheet("置信度口径")
write_sheet(ws, "验收置信度计算口径", ["组成", "口径"], [
    ["基础分", "0.92"],
    ["复合意图调整", "纠正后存在至少1个次意图时扣0.04"],
    ["反语扣分", "命中X-01时扣0.07"],
    ["表情扣分", "命中X-02时扣0.04"],
    ["压缩多轮扣分", "压缩标记=是时扣0.06"],
    ["无有效证据扣分", "命中X-11时扣0.23"],
    ["截断与分级", "置信度截断到[0.45,0.98]并保留2位小数；高≥0.85，中≥0.70且<0.85，低<0.70"],
], [28, 108])
ws = wb.create_sheet("仲裁升级路径")
write_sheet(ws, "难例仲裁与升级路径", ["触发器", "仲裁动作", "升级路径"], [
    ["反语/讽刺", "还原真实业务对象和动作，记录X-01", "验收员初裁→客服主管复核"],
    ["表情包文字化", "表情只作语气线索，必须找到业务动作，记录X-02", "验收员初裁"],
    ["压缩多轮", "核对附件03最终轮、撤回/暂停/未关闭事实，记录X-03", "验收员初裁→客服主管复核"],
    ["质量安全高风险", "按I05关键风险口径复核，记录X-07", "客服主管→质量安全负责人"],
    ["跨境/售后/物流边界", "区分动作主导与背景词，记录X-09", "验收员初裁→跨境客服复核"],
    ["价保补差边界", "价保/补差归价格活动，不让售后退款抢主意图，记录X-04", "验收员初裁"],
    ["语言渠道伪证据", "语言/渠道本身不触发跨境意图，记录X-08", "验收员初裁"],
    ["门店服务边界", "区分门店现场服务、商品次意图和自提履约，记录X-10", "验收员初裁→门店运营复核"],
    ["无有效证据", "不得硬猜，低置信归其他业务并要求澄清语料，记录X-11", "客服主管仲裁"],
], [30, 76, 42])
wb.save(os.path.join(ATT, "附件05_验收门禁与一致性复核规则.xlsx"))

# =====================================================
# GT 交付物：智能客服训练语料标注质量验收与难例仲裁.xlsx
# =====================================================
fcache = {}
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "验收结论摘要"
ws_detail = wb.create_sheet("逐样本验收明细")
ws_arb = wb.create_sheet("难例仲裁台账")
ws_fix = wb.create_sheet("原标注纠正对照")
ws_prec = wb.create_sheet("判例命中统计")
ws_qc = wb.create_sheet("一致性自检")
ws_gate = wb.create_sheet("验收门禁与处置")
ws_idx = wb.create_sheet("复算索引")

# 先写明细表：无 notes，标题1行、表头2行、数据3~70行。
detail_rows = []
for idx, s in enumerate(SAMPLES, 3):
    detail_rows.append([
        s["id"], s["date"], s["channel"], s["lang"], s["category"], s["comp"], s["marker"],
        s["op"], s["os_txt"], s["cp"], s["cs_txt"],
        (f'=IF(H{idx}=J{idx},"一致","不一致")', "一致" if s["primary_same"] else "不一致"),
        (f'=IF(I{idx}=K{idx},"一致","不一致")', "一致" if s["secondary_same"] else "不一致"),
        s["hard"],
        (f'=IF(L{idx}="不一致","纠正-主意图",IF(M{idx}="不一致","纠正-次意图",IF(N{idx}="是","通过-仲裁","通过-常规")))', s["outcome"]),
        s["issue"], "、".join(s["prec"]) or "-", s["trigger"] or "-", s["audit_conf"], s["conf_level"],
        s["pair"] or "-", s["annot"], s["conf"], s["text"],
    ])
write_sheet(ws_detail, "68条训练语料逐样本验收明细（按样本ID排序）",
            ["样本ID", "采集日期", "渠道", "语言", "品类", "压缩", "表层标记", "原主意图", "原次意图", "验收主意图", "验收次意图", "主意图一致", "次意图一致", "难例仲裁", "验收状态", "问题类型", "判例ID", "仲裁触发器/理由", "验收置信度", "置信级", "一致性对", "原标注员", "原置信度", "语料原文"],
            detail_rows,
            [9, 12, 10, 8, 12, 8, 14, 9, 12, 9, 12, 10, 10, 9, 14, 22, 18, 46, 10, 8, 9, 10, 9, 90],
            formula_cache=fcache, sheet_name="逐样本验收明细")

# 摘要表公式引用明细表。
sum_rows = [
    ["样本总数", ("=COUNTA('逐样本验收明细'!$A$3:$A$70)", TOTAL), "全部训练语料样本"],
    ["原标注精确通过数", ("=COUNTIF('逐样本验收明细'!$O$3:$O$70,\"通过-常规\")+COUNTIF('逐样本验收明细'!$O$3:$O$70,\"通过-仲裁\")", exact_pass), "通过-常规+通过-仲裁"],
    ["原标注精确准确率", ("=B4/B3", exact_pass / TOTAL), "分母68；百分比6位小数"],
    ["原标注主意图一致数", ("=COUNTIF('逐样本验收明细'!$L$3:$L$70,\"一致\")", primary_correct), "不论次意图是否一致"],
    ["原标注主意图准确率", ("=B6/B3", primary_correct / TOTAL), "分母68；百分比6位小数"],
    ["纠正-主意图", ("=COUNTIF('逐样本验收明细'!$O$3:$O$70,\"纠正-主意图\")", outcome_counts["纠正-主意图"]), "原主意图错误"],
    ["纠正-次意图", ("=COUNTIF('逐样本验收明细'!$O$3:$O$70,\"纠正-次意图\")", outcome_counts["纠正-次意图"]), "主意图正确但次意图集合错误"],
    ["难例仲裁数", ("=COUNTIF('逐样本验收明细'!$N$3:$N$70,\"是\")", len(hard_rows)), "反语/压缩/高风险/边界/无有效证据等触发器"],
    ["边界判例命中样本", ("=COUNTIF('逐样本验收明细'!$Q$3:$Q$70,\"<>-\")", len(boundary_rows)), "命中任一X判例的唯一样本"],
    ["复合意图样本", ("=COUNTIF('逐样本验收明细'!$K$3:$K$70,\"<>-\")", len(composite_rows)), "纠正后至少有1个次意图"],
    ["质量安全关键召回", ("=COUNTIFS('逐样本验收明细'!$J$3:$J$70,\"I05\",'逐样本验收明细'!$H$3:$H$70,\"I05\")/COUNTIF('逐样本验收明细'!$J$3:$J$70,\"I05\")", critical_recall), "纠正后I05样本中原主意图也是I05的比例"],
    ["复核对一致率", (f"={pair_pass}/{len(PAIR_ROWS)}", pair_rate), "P01~P08纠正后主意图一致比例"],
    ["批次处置", ("='验收门禁与处置'!B11", batch_decision), "由验收门禁与处置表公式判定"],
]
write_sheet(ws_sum, "智能客服训练语料标注质量验收与难例仲裁——结论摘要", ["指标", "结果", "口径/依据"], sum_rows,
            [28, 30, 84], formula_cache=fcache, sheet_name="验收结论摘要", fmts={2: "0.000000"})
# 百分比行单独设置格式（B5/B7/B13/B14，行号含标题/表头偏移：数据从第3行起）。
for rr in (5, 7, 13, 14):
    ws_sum.cell(rr, 2).number_format = "0.000000%"

# 难例仲裁台账。
arb_rows = []
for s in hard_rows:
    arb_rows.append([s["id"], s["marker"], s["comp"], s["trigger"], "、".join(s["prec"]) or "-",
                     s["op"] + ("｜次" + s["os_txt"] if s["os"] else ""),
                     s["cp"] + ("｜次" + s["cs_txt"] if s["cs"] else ""), s["outcome"],
                     "验收员初裁→客服主管复核" if s["cp"] != "I05" else "客服主管→质量安全负责人",
                     s["text"]])
write_sheet(ws_arb, f"难例仲裁台账（{len(hard_rows)}条）",
            ["样本ID", "表层标记", "压缩", "仲裁触发器", "判例ID", "原标注", "仲裁后标签", "验收状态", "升级路径", "语料原文"],
            arb_rows, [9, 16, 8, 54, 18, 26, 26, 14, 34, 92])

# 纠正对照。
fix_rows = []
for s in correction_rows:
    fix_rows.append([s["id"], s["annot"], s["op"], s["os_txt"], s["cp"], s["cs_txt"], s["outcome"], s["issue"],
                     "、".join(s["prec"]) or "-", s["trigger"] or "常规规则适用", s["text"]])
write_sheet(ws_fix, f"原标注纠正对照（{len(correction_rows)}条）",
            ["样本ID", "原标注员", "原主意图", "原次意图", "纠正主意图", "纠正次意图", "验收状态", "问题类型", "判例ID", "纠正依据", "语料原文"],
            fix_rows, [9, 10, 10, 13, 10, 13, 14, 24, 18, 50, 92])

# 判例命中统计，含公式。
prec_rows = []
for p in PRECEDENTS:
    pid = p[0]
    ids = [s["id"] for s in SAMPLES if pid in s["prec"]]
    prec_rows.append([pid, p[1], (f"=COUNTIF('逐样本验收明细'!$Q$3:$Q$70,\"*{pid}*\")", len(ids)), "、".join(ids) or "-", p[3]])
prec_rows.append(["合计", "判例命中次数", ("=SUM(C3:C14)", sum(precedent_counts.values())), "按判例重复计数，非唯一样本数", "用于验收复核总量"])
write_sheet(ws_prec, "边界判例命中统计", ["判例ID", "边界类型", "命中样本数", "样本ID", "裁决规则"], prec_rows,
            [9, 18, 11, 76, 86], formula_cache=fcache, sheet_name="判例命中统计")

# 一致性自检。
qc_static = [
    ["QC-01", "主意图合法性", TOTAL, sum(1 for s in SAMPLES if s["cp"] in INTENT_BY_ID), "所有验收主意图属于I01~I08"],
    ["QC-02", "次意图数量", TOTAL, sum(1 for s in SAMPLES if len(s["cs"]) <= 2), "每条最多2个次意图"],
    ["QC-03", "主次不重复", TOTAL, sum(1 for s in SAMPLES if s["cp"] not in s["cs"]), "次意图不得包含主意图"],
    ["QC-04", "难例可追溯", len(hard_rows), sum(1 for s in hard_rows if s["trigger"]), "难例必须记录触发器"],
    ["QC-05", "判例可追溯", len(boundary_rows), sum(1 for s in boundary_rows if s["prec"]), "边界样本必须记录判例ID"],
    ["QC-06", "纠正对照闭合", len(correction_rows), len(fix_rows), "纠正样本必须全部进入纠正对照"],
]
qc_rows = []
for qid, name, total, passed, note in qc_static:
    qc_rows.append([qid, name, total, passed, (f"=D{len(qc_rows)+3}/C{len(qc_rows)+3}", dec6(passed, total) if total else 1.0), "通过" if passed == total else "失败", note])
write_sheet(ws_qc, "一致性自检与复核对", ["检查ID", "检查项", "总数", "通过", "通过率", "结论", "说明"], qc_rows,
            [9, 24, 8, 8, 12, 9, 72], formula_cache=fcache, sheet_name="一致性自检", fmts={5: "0.000000%"})
start = ws_qc.max_row + 3
ws_qc.cell(start, 1, "P01~P08复核对主意图一致性").font = openpyxl.styles.Font(bold=True)
for j, h in enumerate(["复核对", "样本ID", "设计", "验收主意图", "一致性"], 1):
    ws_qc.cell(start + 1, j, h)
style_header(ws_qc, start + 1, 5)
for i, pr in enumerate(pair_results, start + 2):
    vals = [pr["pair"], pr["ids"], pr["design"], pr["result"], "一致" if pr["ok"] else "不一致"]
    for j, v in enumerate(vals, 1):
        ws_qc.cell(i, j, v)
wrap_all(ws_qc, min_row=start + 1)

# 验收门禁与处置。
gate_table_rows = []
for i, g in enumerate(gate_rows, 3):
    if str(g[3]).startswith("≥"):
        gate_formula = f'=IF(C{i}>=VALUE(SUBSTITUTE(D{i},"≥","")),"通过","不通过")'
    else:
        gate_formula = f'=IF(C{i}=1,"通过","不通过")'
    gate_value = g[2]
    if g[0] == "G-A":
        gate_value = ("='验收结论摘要'!B5", exact_pass / TOTAL)
    elif g[0] == "G-B":
        gate_value = ("='验收结论摘要'!B7", primary_correct / TOTAL)
    elif g[0] == "G-C":
        gate_value = ("='验收结论摘要'!B13", i05_orig_hit / len(i05_rows))
    elif g[0] == "G-D":
        gate_value = ("=IF(AND(COUNTA('难例仲裁台账'!$A$3:$A$42)=COUNTIF('逐样本验收明细'!$N$3:$N$70,\"是\"),COUNTBLANK('难例仲裁台账'!$D$3:$D$42)=0),1,0)", 1.0 if hard_trace_ok else 0.0)
    elif g[0] == "G-E":
        gate_value = ("='验收结论摘要'!B14", pair_pass / len(PAIR_ROWS))
    gate_table_rows.append([g[0], g[1], gate_value, g[3], (gate_formula, "通过" if g[4] else "不通过"), g[5]])
# write_sheet 数据从第3行开始，与enumerate起始行一致。
write_sheet(ws_gate, "原标注直接入库门禁", ["门禁", "指标", "实际值", "阈值", "判定", "口径"], gate_table_rows,
            [9, 26, 14, 14, 12, 82], formula_cache=fcache, sheet_name="验收门禁与处置", fmts={3: "0.000000"})
start = ws_gate.max_row + 3
ws_gate.cell(start, 1, "批次处置").font = openpyxl.styles.Font(bold=True)
ws_gate.cell(start + 1, 1, "直接入库判定")
ws_gate.cell(start + 1, 2, f'=IF(AND(E3="通过",E4="通过",E5="通过"),"原标注直接入库","原标注不得直接入库；按纠正对照返修并抽检复审")')
fcache[("验收门禁与处置", f"B{start+1}")] = batch_decision
ws_gate.cell(start + 2, 1, "返修要求")
ws_gate.cell(start + 2, 2, "30条纠正样本全部返修；返修后抽取不少于20%样本由第二名验收员盲审；I05关键样本100%复核。")
ws_gate.cell(start + 3, 1, "机器人训练处置")
ws_gate.cell(start + 3, 2, "纠正后标签可进入候选训练集；原错误标签不得进入模型训练；无有效证据样本进入澄清语料池。")
wrap_all(ws_gate, min_row=3)

# 复算索引。
idx_rows = [
    ["样本总数", "附件02训练语料原标注行数", TOTAL],
    ["精确通过", "通过-常规27+通过-仲裁11", exact_pass],
    ["精确准确率", "38/68，ROUND_HALF_UP到6位小数", f"{pct6(exact_pass, TOTAL)}%"],
    ["主意图一致", "主意图一致52/68", f"{pct6(primary_correct, TOTAL)}%"],
    ["纠正结构", "纠正-主意图16+纠正-次意图14", len(correction_rows)],
    ["纠正后意图分布", "逐样本验收明细按验收主意图计数", json.dumps({k: primary_dist[k] for k in ORDER}, ensure_ascii=False)],
    ["复合意图", "验收次意图非空样本15/68", f"{pct6(len(composite_rows), TOTAL)}%"],
    ["难例仲裁", "难例仲裁标记=是的唯一样本", f"{len(hard_rows)}/68={pct6(len(hard_rows), TOTAL)}%"],
    ["边界判例", "判例ID非空唯一样本；判例次数按重复命中另计", f"{len(boundary_rows)}条/{sum(precedent_counts.values())}次"],
    ["质量安全关键召回", "纠正后I05共8条，原标注I05命中6条", f"{i05_orig_hit}/{len(i05_rows)}={pct6(i05_orig_hit, len(i05_rows))}%"],
    ["一致性复核对", "P01~P08纠正后主意图一致组数", f"{pair_pass}/{len(PAIR_ROWS)}"],
]
write_sheet(ws_idx, "关键数字复算索引", ["数字", "公式/来源", "结果"], idx_rows, [24, 88, 90])

del_path = os.path.join(DEL, "智能客服训练语料标注质量验收与难例仲裁.xlsx")
save_workbook_with_cache(wb, del_path, fcache)

# 公式缓存回读验证。
wf = openpyxl.load_workbook(del_path, data_only=False)
wv = openpyxl.load_workbook(del_path, data_only=True)
formula_count = 0
cache_errors = []
for ws in wf.worksheets:
    vs = wv[ws.title]
    for row_cells in ws.iter_rows():
        for cell in row_cells:
            if cell.data_type == "f":
                formula_count += 1
                vv = vs[cell.coordinate].value
                key = (ws.title, cell.coordinate)
                exp = fcache.get(key)
                if vv is None:
                    cache_errors.append(f"{ws.title}!{cell.coordinate}:missing")
                elif isinstance(exp, float) and isinstance(vv, (int, float)):
                    if abs(float(vv) - exp) > 1e-8:
                        cache_errors.append(f"{ws.title}!{cell.coordinate}:{vv}!={exp}")
                elif str(vv) != str(exp):
                    cache_errors.append(f"{ws.title}!{cell.coordinate}:{vv}!={exp}")
wf.close()
wv.close()
assert formula_count == len(fcache), (formula_count, len(fcache))
assert not cache_errors, cache_errors[:5]

# stats.json。
stats = {
    "tid": TID,
    "scene": "智能客服机器人上线前训练语料标注质量验收+难例仲裁；批次TR-20251120-A；基准日2025-11-20",
    "batch": {
        "total": TOTAL,
        "window": WINDOW,
        "baseline": BASELINE,
        "languages": dict(lang_counts),
        "channels": dict(channel_counts),
        "compressed_count": comp_count,
        "surface_markers": dict(marker_counts),
        "stratified_hard_sample": True,
    },
    "corrected_primary_distribution": {k: primary_dist[k] for k in ORDER},
    "original_primary_distribution": {k: orig_primary_dist[k] for k in ORDER},
    "corrected_secondary_distribution": {k: secondary_dist[k] for k in ORDER},
    "acceptance": {
        "status_vocabulary": ["通过-常规", "通过-仲裁", "纠正-主意图", "纠正-次意图"],
        "outcome_counts": dict(outcome_counts),
        "exact_pass": exact_pass,
        "exact_accuracy": exact_acc,
        "exact_accuracy_pct": str(pct6(exact_pass, TOTAL)),
        "primary_correct": primary_correct,
        "primary_accuracy": primary_acc,
        "primary_accuracy_pct": str(pct6(primary_correct, TOTAL)),
        "correction_total": len(correction_rows),
        "issue_counts": dict(issue_counts),
    },
    "composite": {
        "count": len(composite_rows),
        "rate": dec6(len(composite_rows), TOTAL),
        "rate_pct": str(pct6(len(composite_rows), TOTAL)),
        "ids": [s["id"] for s in composite_rows],
    },
    "hard_cases": {
        "count": len(hard_rows),
        "rate": dec6(len(hard_rows), TOTAL),
        "rate_pct": str(pct6(len(hard_rows), TOTAL)),
        "ids": [s["id"] for s in hard_rows],
        "traceability_ok": hard_trace_ok,
    },
    "boundary": {
        "unique_count": len(boundary_rows),
        "unique_rate": dec6(len(boundary_rows), TOTAL),
        "hit_count": sum(precedent_counts.values()),
        "precedent_counts": dict(precedent_counts),
    },
    "confidence": {
        "counts": dict(Counter(s["conf_level"] for s in SAMPLES)),
        "average": sum(s["audit_conf"] for s in SAMPLES) / len(SAMPLES),
        "min": min(s["audit_conf"] for s in SAMPLES),
        "max": max(s["audit_conf"] for s in SAMPLES),
    },
    "critical_quality": {
        "corrected_i05": len(i05_rows),
        "original_i05_hit": i05_orig_hit,
        "critical_miss": critical_miss,
        "recall": critical_recall,
        "recall_pct": str(pct6(i05_orig_hit, len(i05_rows))),
    },
    "consistency": {
        "pair_total": len(PAIR_ROWS),
        "pair_pass": pair_pass,
        "pair_rate": pair_rate,
        "pairs": [{k: v for k, v in x.items() if k != "rows"} for x in pair_results],
        "qc": qc_static,
    },
    "gates": {
        "rows": gate_rows,
        "direct_release": direct_release,
        "batch_decision": batch_decision,
    },
    "formulas": {
        "count": formula_count,
        "cached": len(fcache),
        "cache_readback_errors": len(cache_errors),
    },
    "results": [{
        "id": s["id"], "original_primary": s["op"], "original_secondary": s["os"],
        "corrected_primary": s["cp"], "corrected_secondary": s["cs"], "outcome": s["outcome"],
        "issue": s["issue"], "precedents": s["prec"], "hard": s["hard"], "confidence": s["audit_conf"],
    } for s in SAMPLES],
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print(f"{TID}: attachments=5 deliverable=1 total={TOTAL} outcome={dict(outcome_counts)}")
print(f"exact={exact_pass}/{TOTAL}={pct6(exact_pass, TOTAL)}% primary={primary_correct}/{TOTAL}={pct6(primary_correct, TOTAL)}% hard={len(hard_rows)} boundary={len(boundary_rows)} pair={pair_pass}/{len(PAIR_ROWS)}")
print(f"i05_recall={i05_orig_hit}/{len(i05_rows)} formula={formula_count} cache_errors={len(cache_errors)} decision={batch_decision}")
