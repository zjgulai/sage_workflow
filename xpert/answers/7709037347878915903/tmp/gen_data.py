#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037347878915903 棉朵BloomBaby 一季度客服工单意图聚类复盘。"""
import json
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all

TID = "7709037347878915903"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
QUARTER_START = date(2026, 1, 1)
QUARTER_END = date(2026, 3, 31)
DATA_START = date(2026, 1, 5)
DATA_END = date(2026, 3, 30)
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)

D = lambda x: Decimal(str(x))
def money(x):
    return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def pct6(x):
    return f"{float(x)*100:.6f}%"
def q2f(x):
    return float(money(x))

# ---------- 规则常量：附件01/05的输入规则，不是计算结果 ----------
DUP_INVALID_MINUTES = 1440
TEXT_MIN_CHARS = 10
ROBOT_INVALID_SCORE = Decimal("0.90")
CANDIDATE_MIN_TICKETS = 5
CANDIDATE_MIN_PURITY = Decimal("0.80")
CANDIDATE_MIN_USERS = 4
CANDIDATE_MIN_CHANNELS = 2
MERGE_SIMILARITY_THRESHOLD = Decimal("0.80")

CHANNELS = ["微信小程序商城", "天猫旗舰店", "抖音旗舰店", "京东自营店", "线下门店企微"]
SKU_ROWS = [
    ("NB-DB01", "纸尿裤日用NB", "纸尿裤", "69.00"),
    ("NB-DB02", "纸尿裤夜用NB", "纸尿裤", "79.00"),
    ("CM-90", "护脊婴儿床垫90×190", "睡眠家居", "399.00"),
    ("MB-300", "新生儿提篮", "出行用品", "449.00"),
    ("FM-02", "辅食机", "喂养电器", "329.00"),
    ("BT-240", "PPSU奶瓶240ml", "喂养用品", "129.00"),
    ("ST-01", "婴儿推车", "出行用品", "899.00"),
    ("LT-06", "婴儿洗衣液", "洗护用品", "49.00"),
]
SKU_NAME = {x[0]: x[1] for x in SKU_ROWS}
SKU_CATEGORY = {x[0]: x[2] for x in SKU_ROWS}
SKUS = [x[0] for x in SKU_ROWS]

CLUSTER_ROWS = [
    ("I01", "尺码选择与穿戴适配", "既有意图"),
    ("I02", "产品质量与破损瑕疵", "既有意图"),
    ("I03", "物流配送时效与包装破损", "既有意图"),
    ("I04", "退换货与退款进度", "既有意图"),
    ("I05", "价格优惠与活动规则", "既有意图"),
    ("I06", "使用方法与操作指导", "既有意图"),
    ("I07", "成分安全与适用年龄", "既有意图"),
    ("I08", "发票订单与账户服务", "既有意图"),
    ("I09", "夜间漏尿与防漏场景", "新意图"),
    ("I10", "直播赠品权益核销", "新意图"),
    ("I99", "其他零散咨询", "兜底簇"),
]
CLUSTER_NAME = {x[0]: x[1] for x in CLUSTER_ROWS}
CLUSTER_TYPE = {x[0]: x[2] for x in CLUSTER_ROWS}
CLUSTER_IDS = [x[0] for x in CLUSTER_ROWS]
SEMANTIC_BASE = {
    "尺码适配": "I01",
    "质量瑕疵": "I02",
    "物流履约": "I03",
    "退换退款": "I04",
    "活动优惠": "I05",
    "使用指导": "I06",
    "安全适用": "I07",
    "账户发票": "I08",
    "零散杂项": "I99",
    "夜间漏尿": "I01",
    "直播赠品": "I05",
    "换货差价": "I04",
    "批次气味": "I02",
}

# 候选信号证据为输入，不写最终票数或结论。
CANDIDATE_META = [
    dict(cid="N01", name="夜间漏尿与防漏场景", semantic="夜间漏尿", nearest="I01", nearest_name=CLUSTER_NAME["I01"],
         similarity=0.62, split_votes=3, merge_votes=0,
         definition="夜间连续睡眠、翻身或月龄增长导致的漏尿/防漏诉求，解决动作偏向尺码与穿戴场景"),
    dict(cid="N02", name="直播赠品权益核销", semantic="直播赠品", nearest="I05", nearest_name=CLUSTER_NAME["I05"],
         similarity=0.64, split_votes=2, merge_votes=1,
         definition="直播间承诺赠品、加赠权益或口令权益未随单/无法核销，客体是权益履约而非价格规则"),
    dict(cid="N03", name="换货差价补退", semantic="换货差价", nearest="I04", nearest_name=CLUSTER_NAME["I04"],
         similarity=0.82, split_votes=1, merge_votes=2,
         definition="换码换货过程中产生的差价补退与进度查询，争议点是应独立成簇还是并入退换退款"),
    dict(cid="N04", name="批次气味差异反馈", semantic="批次气味", nearest="I02", nearest_name=CLUSTER_NAME["I02"],
         similarity=0.58, split_votes=2, merge_votes=1,
         definition="同SKU不同批次气味差异的安全疑虑，当前主要检验样本量与纯度是否足够"),
]

# ---------- 原始工单生成：60个有效语义样本 + 12个无效边界/噪声样本 ----------
ROWS = []

def split_refund(amount, mode):
    amount = money(amount)
    zero = Decimal("0.00")
    if amount == zero:
        return zero, zero, zero
    mode = mode % 4
    if mode == 0:
        return amount, zero, zero
    if mode == 1:
        return zero, amount, zero
    if mode == 2:
        return zero, zero, amount
    paid = money(amount / D(2))
    pending = money(amount - paid)
    return paid, pending, zero

TEXT_TEMPLATE = {
    "尺码适配": [
        "{sku}宝宝{age}个月该选什么尺码，夜里翻身会不会勒",
        "{sku}现在穿偏紧，是否需要换大一码",
        "{sku}腰围和腿围怎么判断合身，怕买错尺码",
        "{sku}体重接近上限，直接换码还是继续用",
    ],
    "质量瑕疵": [
        "{sku}收到后发现外观瑕疵，担心影响使用",
        "{sku}拆封后有明显做工问题，请核实质量",
    ],
    "批次气味": [
        "{sku}这一批气味和上一批不一样，担心宝宝使用安全",
        "{sku}新拆封批次有异味，想确认是否为正常现象",
    ],
    "物流履约": [
        "{sku}物流好几天没有更新，想知道什么时候送达",
        "{sku}外包装运输中破损，担心里面商品受影响",
        "{sku}配送显示签收但本人没有收到，请核查",
    ],
    "退换退款": [
        "{sku}退货已经寄回，退款什么时候到账",
        "{sku}不想要了，申请退货退款流程怎么走",
    ],
    "换货差价": [
        "{sku}换大一码后差价什么时候退给我",
        "{sku}换货价差显示待处理，想查询补退进度",
        "{sku}同SKU换码产生差价，能否原路退回",
    ],
    "活动优惠": [
        "{sku}下单时优惠没有生效，能否补差价",
        "{sku}活动规则和结算页不一致，请确认优惠口径",
        "{sku}会员券无法叠加使用，想知道原因",
    ],
    "使用指导": [
        "{sku}第一次使用不知道怎么操作，需要指导",
        "{sku}配件安装后不稳定，想确认正确用法",
        "{sku}清洗或消毒步骤怎么做，怕操作错误",
    ],
    "安全适用": [
        "{sku}成分是否适合新生儿，宝宝皮肤比较敏感",
        "{sku}这个月龄能不能使用，有没有安全注意事项",
        "{sku}材质接触宝宝皮肤是否安全，请提供说明",
    ],
    "账户发票": [
        "{sku}订单发票抬头需要修改，麻烦协助",
        "{sku}账户里看不到订单，想补开发票",
        "{sku}积分没有到账，想核对会员账户",
    ],
    "夜间漏尿": [
        "{sku}夜里连续睡六小时总漏尿，是否需要换夜用穿法",
        "{sku}宝宝夜间翻身后排尿量大，后背经常漏",
        "{sku}夜用还是会侧漏，想确认尺码还是穿戴问题",
    ],
    "直播赠品": [
        "{sku}直播间说有加赠但包裹里没有，怎么补发",
        "{sku}直播口令赠品没有核销成功，请核查权益",
        "{sku}下单符合直播加赠条件，赠品一直没随单",
    ],
    "零散杂项": [
        "想咨询线下门店营业时间",
        "包装盒上的二维码用途是什么",
    ],
}

def norm_len(text):
    return len(re.sub(r"[\s，。？！、；：,.!?;:'\"“”‘’（）()\-]", "", text))

def add_valid_rows(group_key, semantic, candidate, count, channels, skus, refunds, core_flags):
    first_customer = None
    start_len = len(ROWS)
    for idx in range(count):
        n = len(ROWS) + 1
        sku = skus[idx]
        age = 2 + ((n + idx) % 10)
        template = TEXT_TEMPLATE[semantic][idx % len(TEXT_TEMPLATE[semantic])]
        text = template.format(sku=SKU_NAME[sku], age=age)
        if group_key == "I08" and idx == 0:
            text = "发票抬头应该怎么修改"
        if group_key == "I99" and idx == 0:
            text = "想咨询线下门店营业时间"
        channel = channels[idx]
        refund_requested = money(refunds[idx])
        paid, pending, rejected = split_refund(refund_requested, n)
        day = DATA_START + timedelta(days=((n - 1) * 5 + idx * 2) % 84)
        if group_key == "I99" and idx == 1:
            day = DATA_END
        customer = f"C-{3100 + n:04d}"
        if group_key == "N01":
            if idx == 0:
                first_customer = customer
            elif idx == 2:
                customer = first_customer
        row = dict(
            ticket_id=f"T-26{n:04d}", received_date=day, channel=channel,
            customer_id=customer, order_id=f"O-77{n:05d}", sku=sku,
            semantic=semantic, candidate=candidate, core_hit=core_flags[idx],
            text=text, text_len=norm_len(text), duplicate_of="", duplicate_minutes=0,
            source_type="真实工单", robot_score=round(0.22 + ((n * 7) % 43) / 100, 2),
            evidence_status="无需补证" if semantic not in ("质量瑕疵", "批次气味") else "首轮已补齐",
            out_scope=0, refund_requested=refund_requested,
            refund_paid=paid, refund_pending=pending, refund_rejected=rejected,
        )
        if group_key == "I01" and idx == 1 and ROWS:
            src = ROWS[0]
            row.update(customer_id=src["customer_id"], order_id=src["order_id"],
                       received_date=min(DATA_END, src["received_date"] + timedelta(days=1)),
                       duplicate_of=src["ticket_id"], duplicate_minutes=DUP_INVALID_MINUTES + 1)
        if group_key == "N02" and idx == 1:
            row["robot_score"] = 0.89
        if group_key == "G02" and idx == 0:
            row["evidence_status"] = "第二轮补齐"
        ROWS.append(row)
    assert len(ROWS) == start_len + count

# group_key, semantic, candidate, count, channels, skus, refunds, core flags
GROUPS = [
    ("I01", "尺码适配", "", 8,
     ["微信小程序商城", "天猫旗舰店", "抖音旗舰店", "微信小程序商城", "天猫旗舰店", "抖音旗舰店", "京东自营店", "微信小程序商城"],
     ["NB-DB01", "NB-DB01", "NB-DB02", "NB-DB01", "NB-DB02", "NB-DB01", "NB-DB02", "MB-300"],
     ["0", "0", "0", "0", "0", "0", "0", "0"], [0] * 8),
    ("G02", "质量瑕疵", "", 2,
     ["天猫旗舰店", "京东自营店"], ["BT-240", "NB-DB01"], ["129", "0"], [0, 0]),
    ("N04", "批次气味", "N04", 4,
     ["天猫旗舰店", "京东自营店", "天猫旗舰店", "京东自营店"],
     ["BT-240", "BT-240", "FM-02", "BT-240"], ["0", "129", "0", "0"], [1, 1, 1, 0]),
    ("I03", "物流履约", "", 6,
     ["京东自营店", "天猫旗舰店", "微信小程序商城", "京东自营店", "天猫旗舰店", "线下门店企微"],
     ["ST-01", "CM-90", "MB-300", "ST-01", "CM-90", "FM-02"],
     ["0", "50", "0", "80", "0", "0"], [0] * 6),
    ("R02", "退换退款", "", 2,
     ["微信小程序商城", "天猫旗舰店"], ["NB-DB01", "NB-DB02"], ["69", "79"], [0, 0]),
    ("N03", "换货差价", "N03", 5,
     ["微信小程序商城", "天猫旗舰店", "抖音旗舰店", "微信小程序商城", "京东自营店"],
     ["NB-DB01", "NB-DB02", "CM-90", "BT-240", "FM-02"],
     ["30", "20", "15", "25", "10"], [1, 1, 1, 1, 0]),
    ("I05", "活动优惠", "", 5,
     ["抖音旗舰店", "微信小程序商城", "天猫旗舰店", "抖音旗舰店", "微信小程序商城"],
     ["NB-DB01", "LT-06", "CM-90", "MB-300", "NB-DB01"],
     ["10", "0", "20", "0", "15"], [0] * 5),
    ("I06", "使用指导", "", 6,
     ["微信小程序商城", "线下门店企微", "天猫旗舰店", "抖音旗舰店", "微信小程序商城", "线下门店企微"],
     ["FM-02", "FM-02", "BT-240", "ST-01", "MB-300", "FM-02"],
     ["0", "0", "0", "0", "0", "0"], [0] * 6),
    ("I07", "安全适用", "", 5,
     ["微信小程序商城", "天猫旗舰店", "京东自营店", "线下门店企微", "微信小程序商城"],
     ["LT-06", "LT-06", "BT-240", "NB-DB01", "FM-02"],
     ["0", "0", "0", "0", "0"], [0] * 5),
    ("I08", "账户发票", "", 4,
     ["微信小程序商城", "天猫旗舰店", "线下门店企微", "微信小程序商城"],
     ["ST-01", "CM-90", "NB-DB01", "MB-300"],
     ["0", "0", "0", "0"], [0] * 4),
    ("N01", "夜间漏尿", "N01", 6,
     ["抖音旗舰店", "微信小程序商城", "天猫旗舰店", "抖音旗舰店", "微信小程序商城", "天猫旗舰店"],
     ["NB-DB02", "NB-DB02", "NB-DB02", "NB-DB02", "NB-DB02", "NB-DB01"],
     ["0", "0", "0", "0", "0", "0"], [1, 1, 1, 1, 1, 0]),
    ("N02", "直播赠品", "N02", 5,
     ["抖音旗舰店", "抖音旗舰店", "微信小程序商城", "抖音旗舰店", "微信小程序商城"],
     ["NB-DB01", "CM-90", "NB-DB01", "MB-300", "LT-06"],
     ["0", "0", "0", "0", "0"], [1, 1, 1, 1, 1]),
    ("I99", "零散杂项", "", 2,
     ["线下门店企微", "微信小程序商城"], ["LT-06", "ST-01"], ["0", "0"], [0, 0]),
]
for spec in GROUPS:
    add_valid_rows(*spec)
assert len(ROWS) == 60


def append_invalid(source_index=None, minutes=None, source_type=None, text=None,
                   robot=None, evidence=None, out_scope=None, semantic="零散杂项", candidate=""):
    n = len(ROWS) + 1
    if source_index is not None:
        src = ROWS[source_index]
        row = dict(src)
        row.update(ticket_id=f"T-26{n:04d}", received_date=min(DATA_END, src["received_date"] + timedelta(days=1)),
                   duplicate_of=src["ticket_id"], duplicate_minutes=minutes,
                   refund_requested=Decimal("0.00"), refund_paid=Decimal("0.00"),
                   refund_pending=Decimal("0.00"), refund_rejected=Decimal("0.00"))
    else:
        sku = "LT-06"
        row = dict(
            ticket_id=f"T-26{n:04d}", received_date=DATA_START + timedelta(days=(n * 3) % 80),
            channel=CHANNELS[n % len(CHANNELS)], customer_id=f"C-99{n:03d}", order_id=f"O-99{n:05d}",
            sku=sku, semantic=semantic, candidate=candidate, core_hit=0,
            text=text or "嗯嗯啊嗯嗯啊嗯嗯啊", text_len=norm_len(text or "嗯嗯啊嗯嗯啊嗯嗯啊"),
            duplicate_of="", duplicate_minutes=0, source_type=source_type or "真实工单",
            robot_score=robot if robot is not None else 0.31,
            evidence_status=evidence or "无需补证", out_scope=out_scope or 0,
            refund_requested=Decimal("0.00"), refund_paid=Decimal("0.00"),
            refund_pending=Decimal("0.00"), refund_rejected=Decimal("0.00"),
        )
    ROWS.append(row)

# 重复无效2条，其中一条恰为1440分钟压线。
append_invalid(0, 720)
append_invalid(9, DUP_INVALID_MINUTES)
# 系统测试/内部演练2条。
append_invalid(source_type="系统测试", text="系统测试工单请勿处理", semantic="账户发票")
append_invalid(source_type="内部演练", text="内部演练触发自动生成", semantic="物流履约")
# 标准化字数9的无效边界2条。
append_invalid(text="嗯嗯啊嗯嗯啊嗯嗯啊", semantic="零散杂项")
append_invalid(text="啊啊嗯嗯啊啊嗯嗯啊", semantic="零散杂项")
# 营销/机器人2条，均达到0.90阈值。
append_invalid(text="低价加盟代理合作请联系", robot=0.95, semantic="活动优惠")
append_invalid(text="批量刷单返利渠道合作", robot=0.90, semantic="活动优惠")
# 两轮催补仍缺失2条。
append_invalid(text="商品有问题但不提供照片", evidence="两轮催补仍缺失", semantic="质量瑕疵")
append_invalid(text="快递破损但拒绝补充面单", evidence="两轮催补仍缺失", semantic="物流履约")
# 非客户售后越界2条。
append_invalid(text="供应商想结算货款请转财务", out_scope=1, semantic="零散杂项")
append_invalid(text="应聘者咨询客服岗位招聘", out_scope=1, semantic="零散杂项")
assert len(ROWS) == 72

# ---------- Python 实算层：所有数字的唯一来源 ----------
def classify_row(row):
    duplicate_invalid = bool(row["duplicate_of"]) and row["duplicate_minutes"] <= DUP_INVALID_MINUTES
    test_invalid = row["source_type"] in ("系统测试", "内部演练")
    short_invalid = row["text_len"] < TEXT_MIN_CHARS
    spam_invalid = D(row["robot_score"]) >= ROBOT_INVALID_SCORE
    evidence_invalid = row["evidence_status"] == "两轮催补仍缺失"
    outscope_invalid = row["out_scope"] == 1
    invalid = any([duplicate_invalid, test_invalid, short_invalid, spam_invalid, evidence_invalid, outscope_invalid])
    if duplicate_invalid:
        reason = "重复工单"
    elif test_invalid:
        reason = "测试/演练"
    elif short_invalid:
        reason = "短文本无信息"
    elif spam_invalid:
        reason = "营销/机器人"
    elif evidence_invalid:
        reason = "证据缺失"
    elif outscope_invalid:
        reason = "越界非售后"
    else:
        reason = "有效"
    return dict(duplicate_invalid=int(duplicate_invalid), test_invalid=int(test_invalid),
                short_invalid=int(short_invalid), spam_invalid=int(spam_invalid),
                evidence_invalid=int(evidence_invalid), outscope_invalid=int(outscope_invalid),
                invalid=int(invalid), invalid_reason=reason, valid=int(not invalid),
                refund_bridge_diff=money(row["refund_requested"] - row["refund_paid"] - row["refund_pending"] - row["refund_rejected"]),
                valid_refund_requested=row["refund_requested"] if not invalid else Decimal("0.00"),
                valid_refund_paid=row["refund_paid"] if not invalid else Decimal("0.00"),
                valid_refund_pending=row["refund_pending"] if not invalid else Decimal("0.00"),
                valid_refund_rejected=row["refund_rejected"] if not invalid else Decimal("0.00"))

for row in ROWS:
    row.update(classify_row(row))

# 候选首见客户/渠道标记，仅对有效工单计数。
seen_user, seen_channel = set(), set()
for row in ROWS:
    user_key = (row["candidate"], row["customer_id"])
    channel_key = (row["candidate"], row["channel"])
    row["candidate_first_user"] = 0
    row["candidate_first_channel"] = 0
    if row["candidate"] and row["valid"]:
        if user_key not in seen_user:
            row["candidate_first_user"] = 1
            seen_user.add(user_key)
        if channel_key not in seen_channel:
            row["candidate_first_channel"] = 1
            seen_channel.add(channel_key)

RAW_TOTAL = len(ROWS)
INVALID_TOTAL = sum(r["invalid"] for r in ROWS)
VALID_TOTAL = sum(r["valid"] for r in ROWS)
INVALID_REASON_COUNT = Counter(r["invalid_reason"] for r in ROWS if r["invalid"])
assert RAW_TOTAL == VALID_TOTAL + INVALID_TOTAL
assert all(r["refund_bridge_diff"] == Decimal("0.00") for r in ROWS)

# 候选判定。
CANDIDATES = {}
for meta in CANDIDATE_META:
    cid = meta["cid"]
    rows = [r for r in ROWS if r["candidate"] == cid and r["valid"]]
    ticket_count = len(rows)
    core_hits = sum(r["core_hit"] for r in rows)
    users = len({r["customer_id"] for r in rows})
    channels = len({r["channel"] for r in rows})
    purity = D(core_hits) / D(ticket_count) if ticket_count else D(0)
    count_gate = int(ticket_count >= CANDIDATE_MIN_TICKETS)
    purity_gate = int(purity >= CANDIDATE_MIN_PURITY)
    user_gate = int(users >= CANDIDATE_MIN_USERS)
    channel_gate = int(channels >= CANDIDATE_MIN_CHANNELS)
    merge_guard = int(D(meta["similarity"]) < MERGE_SIMILARITY_THRESHOLD)
    adjudication = "归并" if meta["merge_votes"] > meta["split_votes"] else "拆分" if meta["split_votes"] > meta["merge_votes"] else "复核"
    accepted = all([count_gate, purity_gate, user_gate, channel_gate, merge_guard]) and adjudication == "拆分"
    if accepted:
        disposition = "接受为新意图"
    elif merge_guard == 0 or adjudication == "归并":
        disposition = "归并既有意图"
    else:
        disposition = "证据不足拒绝"
    if accepted:
        final_cluster = "I09" if cid == "N01" else "I10"
    else:
        final_cluster = meta["nearest"]
    CANDIDATES[cid] = dict(meta, ticket_count=ticket_count, core_hits=core_hits, users=users,
                           channels=channels, purity=purity, count_gate=count_gate,
                           purity_gate=purity_gate, user_gate=user_gate, channel_gate=channel_gate,
                           merge_guard=merge_guard, adjudication=adjudication,
                           disposition=disposition, final_cluster=final_cluster)

for row in ROWS:
    base = SEMANTIC_BASE[row["semantic"]]
    row["base_cluster"] = base
    row["candidate_target_cluster"] = CANDIDATES[row["candidate"]]["final_cluster"] if row["candidate"] else ""
    row["final_cluster"] = "排除" if not row["valid"] else (row["candidate_target_cluster"] if row["candidate"] else base)
    row["cluster_count_flag"] = int(row["valid"] and row["final_cluster"] != "排除")
    row["refund_positive"] = int(row["valid"] and row["refund_requested"] > 0)
    if row["duplicate_minutes"] == DUP_INVALID_MINUTES and row["invalid"]:
        boundary = "重复间隔恰为1440分钟，按规则无效"
    elif row["duplicate_minutes"] == DUP_INVALID_MINUTES + 1 and row["valid"]:
        boundary = "重复间隔1441分钟，超过窗口按有效"
    elif row["text_len"] == TEXT_MIN_CHARS and row["valid"]:
        boundary = "标准化字数恰为10，按有效"
    elif row["text_len"] == TEXT_MIN_CHARS - 1 and row["invalid"]:
        boundary = "标准化字数9，低于阈值无效"
    elif D(row["robot_score"]) == Decimal("0.89") and row["valid"]:
        boundary = "营销得分0.89，未达0.90阈值按有效"
    elif D(row["robot_score"]) == ROBOT_INVALID_SCORE and row["invalid"]:
        boundary = "营销得分恰为0.90，按无效"
    else:
        boundary = "常规样本"
    row["boundary_note"] = boundary

FINAL_COUNT = Counter(r["final_cluster"] for r in ROWS if r["cluster_count_flag"])
assert sum(FINAL_COUNT.values()) == VALID_TOTAL
assert set(FINAL_COUNT) == set(CLUSTER_IDS)
CHANNEL_CROSS = Counter((r["final_cluster"], r["channel"]) for r in ROWS if r["cluster_count_flag"])
SKU_CROSS = Counter((r["final_cluster"], r["sku"]) for r in ROWS if r["cluster_count_flag"])
CHANNEL_TOTALS = Counter(r["channel"] for r in ROWS if r["cluster_count_flag"])
SKU_TOTALS = Counter(r["sku"] for r in ROWS if r["cluster_count_flag"])
REFUND = dict(
    requested=sum((r["valid_refund_requested"] for r in ROWS), Decimal("0.00")),
    paid=sum((r["valid_refund_paid"] for r in ROWS), Decimal("0.00")),
    pending=sum((r["valid_refund_pending"] for r in ROWS), Decimal("0.00")),
    rejected=sum((r["valid_refund_rejected"] for r in ROWS), Decimal("0.00")),
)
REFUND_POSITIVE = sum(r["refund_positive"] for r in ROWS)
assert REFUND["requested"] == REFUND["paid"] + REFUND["pending"] + REFUND["rejected"]

CANDIDATE_DISPOSITION_COUNT = Counter(c["disposition"] for c in CANDIDATES.values())
TYPE_COUNT = Counter()
for cid in CLUSTER_IDS:
    TYPE_COUNT[CLUSTER_TYPE[cid]] += FINAL_COUNT[cid]
VALID_RATE = D(VALID_TOTAL) / D(RAW_TOTAL)
MAX_CLUSTER_COUNT = max(FINAL_COUNT.values())
MAX_CLUSTER_SHARE = D(MAX_CLUSTER_COUNT) / D(VALID_TOTAL)
MIN_TICKET_DATE = min(r["received_date"] for r in ROWS)
MAX_TICKET_DATE = max(r["received_date"] for r in ROWS)
CLUSTER_SHARES = {cid: D(FINAL_COUNT[cid]) / D(VALID_TOTAL) for cid in CLUSTER_IDS}
share_mean = sum(CLUSTER_SHARES.values()) / D(len(CLUSTER_IDS))
CLUSTER_SHARE_STDEV = (sum((float(CLUSTER_SHARES[cid]) - float(share_mean)) ** 2 for cid in CLUSTER_IDS) / (len(CLUSTER_IDS) - 1)) ** 0.5
BOUNDARY = {
    "duplicate_invalid_exact": sum(1 for r in ROWS if r["duplicate_minutes"] == DUP_INVALID_MINUTES and r["invalid"]),
    "duplicate_valid_after": sum(1 for r in ROWS if r["duplicate_minutes"] == DUP_INVALID_MINUTES + 1 and r["valid"]),
    "text_valid_exact": sum(1 for r in ROWS if r["text_len"] == TEXT_MIN_CHARS and r["valid"]),
    "text_invalid_below": sum(1 for r in ROWS if r["text_len"] == TEXT_MIN_CHARS - 1 and r["invalid"]),
    "robot_valid_below": sum(1 for r in ROWS if D(r["robot_score"]) == Decimal("0.89") and r["valid"]),
    "robot_invalid_exact": sum(1 for r in ROWS if D(r["robot_score"]) == ROBOT_INVALID_SCORE and r["invalid"]),
}
CLOSURE_DIFFS = {
    "cleaning_count": RAW_TOTAL - VALID_TOTAL - INVALID_TOTAL,
    "cluster_count": sum(FINAL_COUNT.values()) - VALID_TOTAL,
    "refund_bridge": float(REFUND["requested"] - REFUND["paid"] - REFUND["pending"] - REFUND["rejected"]),
    "row_refund_bridge_sum": float(sum((r["refund_bridge_diff"] for r in ROWS), Decimal("0.00"))),
    "channel_cross": sum(CHANNEL_CROSS.values()) - VALID_TOTAL,
    "sku_cross": sum(SKU_CROSS.values()) - VALID_TOTAL,
    "candidate_dispositions": sum(CANDIDATE_DISPOSITION_COUNT.values()) - len(CANDIDATES),
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()), CLOSURE_DIFFS

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT = '0.00', '0.000000%', '#,##0'
SCOREFMT = '0.00'

def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    c = ws.cell(row, col)
    if isinstance(val, tuple) and isinstance(val[0], str) and val[0].startswith("="):
        c.value = val[0]
        key = (ws.title, f"{get_column_letter(col)}{row}")
        CACHE[key] = val[1]
        EXPECT[key] = val[1]
    else:
        c.value = val
    if fmt:
        c.number_format = fmt
    if bold:
        c.font = HF if fill else Font(bold=True)
    if fill:
        c.fill = fill
    c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    return c

def sheet_table(wb, name, title, headers, rows, widths=None, fmts=None, notes=None):
    ws = wb.create_sheet(name)
    ws.cell(1, 1, title).font = TF
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1):
        put(ws, 3, j, h, bold=True, fill=HDR)
    ws.row_dimensions[3].height = 32
    for i, row in enumerate(rows, 4):
        for j, v in enumerate(row, 1):
            put(ws, i, j, v, fmt=(fmts or {}).get(j))
    if widths:
        autowidth(ws, widths)
    if notes:
        for k, n in enumerate(notes, 5 + len(rows)):
            ws.cell(k, 1, n).font = NF
            ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=len(headers))
    wrap_all(ws, 1)
    ws.freeze_panes = "A4"
    return ws

def save_cached(wb, path):
    wb.save(path)
    if not CACHE:
        return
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
    for (s, coord), v in CACHE.items():
        byfile.setdefault(sm[s], {})[coord] = v
    for fn, vals in byfile.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") not in vals:
                continue
            v = vals[c.attrib["r"]]
            if isinstance(v, str):
                c.attrib["t"] = "str"
            else:
                c.attrib.pop("t", None)
            ve = c.find(f"{{{ns}}}v")
            if ve is None:
                ve = ET.SubElement(c, f"{{{ns}}}v")
            ve.text = str(v) if isinstance(v, str) else repr(float(v))
        files[fn] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, v in files.items():
            z.writestr(n, v)
    CACHE.clear()

# ---------- independent formula semantics validator ----------
class XRange:
    def __init__(self, rows):
        self.rows = rows
        self.flat = [v for row in rows for v in row]

def flatten(value):
    if isinstance(value, XRange):
        return list(value.flat)
    if isinstance(value, (list, tuple)):
        out = []
        for item in value:
            out.extend(flatten(item))
        return out
    return [value]

def xl_round(value, ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum, rounding=ROUND_HALF_UP))

def xcountif(rng, criteria):
    return sum(1 for value in flatten(rng) if value == criteria)

def xcountifs(*args):
    ranges = [flatten(x) for x in args[0::2]]
    criteria = args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(values[i] == criterion for values, criterion in zip(ranges, criteria)))

def xsumif(rng, criteria, sumrng):
    values = flatten(rng)
    sums = flatten(sumrng)
    return sum((s for value, s in zip(values, sums) if value == criteria), 0)

def xsumifs(*args):
    sumrng = flatten(args[0])
    ranges = [flatten(x) for x in args[1::2]]
    criteria = args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(values[i] == criterion for values, criterion in zip(ranges, criteria))), 0)

def xvlookup(key, table, col_index, exact=False):
    # Excel 的 IF 分支具有惰性；本验证器用 Python eval 会先求值两个分支。
    # 空白键只出现在未触发候选的惰性分支中，按空结果处理以保持分支语义一致。
    if key == "":
        return ""
    if key == "无候选":
        return "非候选"
    if key == "排除":
        return "排除"
    for row in table.rows:
        if row and row[0] == key:
            return row[int(col_index) - 1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")

def excel_text(value):
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (int, float)) and float(value).is_integer():
        return str(int(value))
    return str(value)

def split_concat(expr):
    parts, depth, in_string, start, i = [], 0, False, 0, 0
    while i < len(expr):
        ch = expr[i]
        if ch == '"':
            if in_string and i + 1 < len(expr) and expr[i + 1] == '"':
                i += 2
                continue
            in_string = not in_string
        elif not in_string:
            if ch == '(':
                depth += 1
            elif ch == ')':
                depth -= 1
            elif ch == '&' and depth == 0:
                parts.append(expr[start:i])
                start = i + 1
        i += 1
    parts.append(expr[start:])
    return parts

def eval_excel_formula(formula, wb, cache, stack=(), current_sheet=None):
    expr = formula[1:].strip()
    parts = split_concat(expr)
    if len(parts) > 1:
        return ''.join(excel_text(eval_excel_expr(part, wb, cache, stack, current_sheet)) for part in parts)
    return eval_excel_expr(expr, wb, cache, stack, current_sheet)

def eval_excel_expr(expr, wb, cache, stack=(), current_sheet=None):
    literals = []
    def hold(match):
        literals.append(match.group(0))
        return f'__L{len(literals)-1}__'
    expr = re.sub(r'"(?:[^"]|"")*"', hold, expr)
    expr = expr.replace('_xlfn.STDEV.S', 'STDEV_S')
    pattern = r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet = match.group(1)
        first = (match.group(2) or match.group(4)).replace('$', '')
        last = match.group(3) or match.group(5)
        if last:
            return f'CELL({sheet!r},{first!r},{last.replace("$","")!r})'
        return f'CELL({sheet!r},{first!r})'
    expr = re.sub(pattern, ref, expr)
    expr = expr.replace('<>', '!=')
    expr = re.sub(r'(?<![<>!])=(?!=)', '==', expr)
    expr = re.sub(r'\bFALSE\b', 'False', expr)
    expr = re.sub(r'\bTRUE\b', 'True', expr)
    for i, literal in enumerate(literals):
        expr = expr.replace(f'__L{i}__', literal)
    def cell_value(sheet, address):
        sheet = sheet or current_sheet or wb.active.title
        key = (sheet, address)
        if key in cache:
            return cache[key]
        raw = wb[sheet][address].value
        if isinstance(raw, str) and raw.startswith('='):
            if key in stack:
                raise ValueError('circular formula ' + repr(key))
            value = eval_excel_formula(raw, wb, cache, stack + (key,), sheet)
            cache[key] = value
            return value
        if isinstance(raw, (date, datetime)):
            return float(to_excel(raw))
        return raw
    def cell(sheet, address, end=None):
        sheet = sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet, c.coordinate) for c in row] for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet, address)
    def stdev_s(*args):
        values = [float(v) for v in flatten(args)]
        mean = sum(values) / len(values)
        return (sum((v - mean) ** 2 for v in values) / (len(values) - 1)) ** 0.5
    env = {
        'CELL': cell,
        'IF': lambda condition, yes, no: yes if condition else no,
        'IFERROR': lambda value, fallback: value,
        'AND': lambda *args: all(flatten(args)),
        'OR': lambda *args: any(flatten(args)),
        'ROUND': xl_round,
        'SUM': lambda *args: sum((float(v) for v in flatten(args)), 0.0),
        'COUNTIF': xcountif,
        'COUNTIFS': xcountifs,
        'SUMIF': xsumif,
        'SUMIFS': xsumifs,
        'COUNTA': lambda *args: sum(1 for v in flatten(args) if v not in (None, '')),
        'AVERAGE': lambda *args: sum(float(v) for v in flatten(args)) / len(flatten(args)),
        'MIN': lambda *args: min(flatten(args)),
        'MAX': lambda *args: max(flatten(args)),
        'STDEV_S': stdev_s,
        'ABS': abs,
        'VLOOKUP': xvlookup,
        'LEN': lambda value: len(excel_text(value)),
    }
    return eval(expr, {'__builtins__': {}}, env)

def validate_formula_semantics(wb):
    formulas = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws for c in row if c.data_type == 'f']
    expected_keys = {(s, coord) for (s, coord) in EXPECT}
    actual_keys = {(s, coord) for s, coord, _ in formulas}
    assert actual_keys == expected_keys, (sorted(actual_keys - expected_keys)[:5], sorted(expected_keys - actual_keys)[:5])
    cache, errors, max_error = {}, [], 0.0
    for sheet, coord, formula in formulas:
        got = eval_excel_formula(formula, wb, cache, current_sheet=sheet)
        expected = EXPECT[(sheet, coord)]
        if isinstance(got, str) or isinstance(expected, str):
            if got != expected:
                errors.append((sheet, coord, expected, got, formula))
            continue
        diff = abs(float(got) - float(expected))
        max_error = max(max_error, diff)
        if diff > 1e-7:
            errors.append((sheet, coord, expected, got, formula))
    assert not errors, errors[:10]
    return max_error

def nested_text_map(col, mapping, fallback):
    expr = f'"{fallback}"'
    for key, value in reversed(list(mapping.items())):
        expr = f'IF({col}="{key}","{value}",{expr})'
    return "=" + expr

def qstr(s):
    return str(s).replace('"', '""')

# ---------- attachments ----------
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "复盘任务书", f"{ENTITY} · 2026Q1客户问题意图聚类复盘任务书", ["项目", "内容"], [
    ["复盘主体", f"{COMPANY}（平台品牌：{ENTITY}）"],
    ["复盘期间", "2026年第一季度；数据窗口以附件02工单接收日期为准"],
    ["复盘对象", "附件02全部原始客服工单；先清洗、后聚类、再交叉统计"],
    ["输出", "2026Q1客户问题意图聚类复盘报告.xlsx"],
    ["核心链路", "无效工单识别与清洗→既有意图映射→新意图候选判定→意图簇归并→渠道交叉→SKU关联→退款金额勾稽"],
    ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"],
], [24, 110])
sheet_table(wb, "清洗规则", f"{ENTITY} · 无效工单识别与清洗规则", ["规则ID", "规则", "优先级", "边界口径"], [
    ["W1", "同一客户同一订单重复进线且间隔≤1440分钟", "1", "1440分钟含本数无效；1441分钟起保留"],
    ["W2", "来源类型为系统测试或内部演练", "2", "无论文本是否完整均剔除"],
    ["W3", "标准化字数<10", "3", "剔除标点、空格和重复填充字符后计数；恰10字保留"],
    ["W4", "营销/机器人得分≥0.90", "4", "0.90含本数无效；0.89保留"],
    ["W5", "证据状态为两轮催补仍缺失", "5", "第二轮补齐或首轮已补齐均不因此剔除"],
    ["W6", "越界标记=1的非客户售后事项", "6", "供应商结算、招聘咨询等不进入客户问题意图"],
    ["闭合", "清洗前工单数=有效工单数+无效工单数", "硬约束", "任一工单只能有一个首要无效原因"],
], [12, 70, 12, 78])
sheet_table(wb, "候选与归并规则", f"{ENTITY} · 新意图候选与意图簇归并规则", ["规则", "阈值/口径", "判定作用"], [
    ["候选数量门槛", f"有效工单数≥{CANDIDATE_MIN_TICKETS}", "低于阈值不得新建意图"],
    ["核心纯度门槛", "核心命中数/有效工单数≥80.000000%", "防止把杂项误作新意图"],
    ["独立客户门槛", f"独立客户数≥{CANDIDATE_MIN_USERS}", "排除单一客户反复进线造成的伪热点"],
    ["渠道覆盖门槛", f"渠道覆盖数≥{CANDIDATE_MIN_CHANNELS}", "确认不是单渠道操作事故"],
    ["自动归并线", "与既有意图相似度≥0.80时不得直接拆分", "进入归并仲裁"],
    ["人工仲裁", "拆分票与归并票比较；归并占优则并入最近既有意图", "解决意图簇归并分歧"],
    ["兜底簇", "不属于既有意图且未形成新意图的有效工单进入其他零散咨询", "保证聚类簇合计=有效工单数"],
], [22, 82, 68])
wb.save(os.path.join(ATT, "附件01_季度复盘任务书与判定规则.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
raw_headers = ["工单号", "接收日期", "渠道", "客户ID", "订单号", "SKU", "商品名称", "语义标签", "候选信号", "候选核心命中", "原始诉求", "标准化字数", "重复原单", "重复间隔分钟", "来源类型", "营销得分", "证据状态", "越界标记", "退款申请金额", "已退金额", "待退金额", "拒退金额"]
raw_rows = [[r["ticket_id"], r["received_date"], r["channel"], r["customer_id"], r["order_id"], r["sku"], SKU_NAME[r["sku"]], r["semantic"], r["candidate"] or "无候选", r["core_hit"], r["text"], r["text_len"], r["duplicate_of"], r["duplicate_minutes"], r["source_type"], r["robot_score"], r["evidence_status"], r["out_scope"], float(r["refund_requested"]), float(r["refund_paid"]), float(r["refund_pending"]), float(r["refund_rejected"])] for r in ROWS]
sheet_table(wb, "原始工单", f"{ENTITY} · 2026Q1客服工单原始明细", raw_headers, raw_rows,
            [14, 14, 18, 14, 16, 12, 24, 14, 12, 14, 66, 12, 14, 14, 12, 12, 18, 10, 14, 14, 14, 14],
            {2: "yyyy-mm-dd", 10: INT, 12: INT, 14: INT, 16: SCOREFMT, 18: INT, 19: NUM2, 20: NUM2, 21: NUM2, 22: NUM2},
            ["本表只提供原始输入与证据字段，不提供清洗结论、最终意图簇或汇总数。"])
sheet_table(wb, "字段口径", f"{ENTITY} · 原始工单字段口径", ["字段", "说明"], [
    ["语义标签", "转写质检后的客户诉求核心标签，是聚类输入，不等于最终意图簇"],
    ["候选信号", "上游初筛发现的潜在新意图信号；空值表示未触发候选"],
    ["候选核心命中", "该工单是否命中候选定义中的核心语义，1为命中"],
    ["标准化字数", "剔除标点、空格与重复填充符后的有效字符数"],
    ["重复原单/重复间隔分钟", "同客户同订单重复进线关系；空重复原单表示非重复样本"],
    ["退款金额三态", "已退+待退+拒退必须等于退款申请金额"],
], [22, 112])
wb.save(os.path.join(ATT, "附件02_Q1客服工单原始明细.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "既有意图词库", f"{ENTITY} · 既有意图词库与映射边界", ["意图ID", "意图名称", "语义标签", "核心问题", "排除边界"], [
    ["I01", CLUSTER_NAME["I01"], "尺码适配", "尺码选择、穿戴合身、换码建议", "夜间漏尿若以防漏场景为核心，不直接并入"],
    ["I02", CLUSTER_NAME["I02"], "质量瑕疵", "破损、做工、异物、批次差异疑虑", "仅气味反馈先观察样本量与纯度"],
    ["I03", CLUSTER_NAME["I03"], "物流履约", "时效、签收、包装运输破损", "商品自身质量不并入"],
    ["I04", CLUSTER_NAME["I04"], "退换退款", "退货、换货、退款进度和差价补退", "换货差价是否独立需走归并仲裁"],
    ["I05", CLUSTER_NAME["I05"], "活动优惠", "价格、券、满减、活动规则解释", "直播赠品权益履约不直接并入"],
    ["I06", CLUSTER_NAME["I06"], "使用指导", "安装、操作、清洗、消毒和保养", "纯安全成分咨询不并入"],
    ["I07", CLUSTER_NAME["I07"], "安全适用", "成分、材质、月龄和皮肤敏感性", "质量问题证据不足的批次反馈先候选"],
    ["I08", CLUSTER_NAME["I08"], "账户发票", "订单、发票、积分、会员账户", "商品使用问题不并入"],
    ["I99", CLUSTER_NAME["I99"], "零散杂项", "不能稳定归入既有意图的零散咨询", "只作兜底，不参与新意图命名"],
], [12, 26, 16, 66, 66])
sheet_table(wb, "候选信号证据", f"{ENTITY} · 新意图候选输入证据", ["候选ID", "候选名称", "语义标签", "最近既有簇", "相似度", "拆分票", "归并票", "候选定义"], [
    [c["cid"], c["name"], c["semantic"], c["nearest"], c["similarity"], c["split_votes"], c["merge_votes"], c["definition"]]
    for c in CANDIDATE_META
], [12, 28, 16, 24, 12, 10, 10, 86], {5: '0.00', 6: INT, 7: INT})
sheet_table(wb, "归并分歧记录", f"{ENTITY} · 意图簇归并分歧仲裁输入", ["记录", "分歧点", "拆分理由", "归并理由", "仲裁要求"], [
    ["N03-仲裁", "换货差价补退是否独立于退换退款", "差价补退有独立金额字段和进度节点", "客户目标仍是换退货/退款闭环，解决链路和负责人一致", "按相似度、票数与解决链路共同判定"],
    ["N01-边界", "夜间漏尿是否属于尺码适配", "触发场景为夜间长时间穿戴，知识动作包含防漏穿法", "部分样本表象仍是尺码不合", "只有量、纯度、客户与渠道门槛均通过才可拆分"],
    ["N02-边界", "直播赠品是否属于活动优惠", "权益履约客体是赠品而非价格规则", "入口来自直播活动，表象与优惠规则相近", "不得仅因渠道相同而归并"],
], [14, 42, 58, 58, 56])
wb.save(os.path.join(ATT, "附件03_意图词库与候选证据.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "SKU主数据", f"{ENTITY} · SKU主数据", ["SKU", "商品名称", "品类", "标准价"], [list(x) for x in SKU_ROWS], [14, 30, 18, 12], {4: NUM2})
sheet_table(wb, "渠道维度", f"{ENTITY} · 渠道维度", ["渠道", "渠道属性", "复盘关注"], [
    ["微信小程序商城", "私域自营", "会员复购、直播后履约与发票账户服务"],
    ["天猫旗舰店", "平台电商", "活动规则、物流与退换退款"],
    ["抖音旗舰店", "内容电商", "直播承诺、赠品权益和新客尺码咨询"],
    ["京东自营店", "平台自营", "履约时效、售后进度与质量反馈"],
    ["线下门店企微", "门店私域", "使用指导、门店服务和零星咨询"],
], [22, 16, 82])
sheet_table(wb, "关联口径", f"{ENTITY} · 意图-SKU关联分析口径", ["项目", "口径"], [
    ["关联单元", "每张有效工单只计入一个最终意图簇和一个SKU"],
    ["簇内集中度", "某簇内最大SKU工单数/该簇有效工单数"],
    ["交叉闭合", "意图×渠道矩阵合计=有效工单数；意图×SKU矩阵合计=有效工单数"],
    ["退款关联", "只统计有效工单的退款申请、已退、待退、拒退金额"],
], [22, 112])
wb.save(os.path.join(ATT, "附件04_SKU与渠道维度.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "退款勾稽口径", f"{ENTITY} · 退款金额三态勾稽口径", ["项目", "口径", "硬约束"], [
    ["退款申请金额", "有效工单关联售后单中客户申请或平台认定的应退金额", "无效工单不纳入统计"],
    ["已退金额", "截至2026-03-31已完成原路退回的金额", "三态之一"],
    ["待退金额", "已审核通过但尚未到账的金额", "三态之一"],
    ["拒退金额", "审核拒绝或转为补偿券不退现的金额", "三态之一"],
    ["逐单桥接", "申请金额-已退-待退-拒退", "逐单差异必须为0.00"],
], [22, 78, 42])
sheet_table(wb, "统计闭合规则", f"{ENTITY} · 统计闭合与精度规则", ["校验项", "闭合关系", "精度"], [
    ["清洗闭合", "清洗前工单数=有效工单数+无效工单数", "整数容差±0"],
    ["聚类闭合", "全部最终意图簇工单数合计=有效工单数", "整数容差±0"],
    ["渠道闭合", "意图×渠道矩阵合计=有效工单数", "整数容差±0"],
    ["SKU闭合", "意图×SKU矩阵合计=有效工单数", "整数容差±0"],
    ["金额勾稽", "退款申请=已退+待退+拒退", "Decimal+ROUND_HALF_UP，两位小数，差=0.00"],
    ["百分比", "数量/有效工单数或数量/对应簇工单数", "0.000000%"],
], [24, 76, 54])
sheet_table(wb, "边界判例清单", f"{ENTITY} · 需在交付物显式复算的边界判例", ["判例", "输入条件", "预期处理"], [
    ["重复压线", "重复间隔恰为1440分钟 vs 1441分钟", "1440无效；1441有效"],
    ["字数压线", "标准化字数9 vs 10", "9无效；10有效"],
    ["营销压线", "营销得分0.90 vs 0.89", "0.90无效；0.89有效"],
    ["证据补齐", "第二轮补齐 vs 两轮催补仍缺失", "补齐有效；仍缺失无效"],
    ["候选压线", "有效工单数恰为5或核心纯度恰为80.000000%", "门槛含本数，但仍须通过归并仲裁"],
    ["归并分歧", "换货差价补退与退换退款相似度0.82", "先按自动归并线和仲裁票判定"],
], [18, 66, 72])
wb.save(os.path.join(ATT, "附件05_退款与统计勾稽口径.xlsx"))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "复盘结论总览"
ws.cell(1, 1, f"{ENTITY} · 2026Q1客户问题意图聚类复盘报告").font = TF
ws.merge_cells("A1:F1")
static_info = [
    (3, "复盘季度", "2026Q1", None),
    (4, "季度开始", QUARTER_START, "yyyy-mm-dd"),
    (5, "季度结束", QUARTER_END, "yyyy-mm-dd"),
]
for row, label, val, fmt in static_info:
    put(ws, row, 1, label, bold=True)
    put(ws, row, 2, val, fmt=fmt)
put(ws, 6, 1, "实际最早工单", bold=True)
put(ws, 6, 2, ("=MIN('工单清洗复算'!B4:B75)", float(to_excel(MIN_TICKET_DATE))), fmt="yyyy-mm-dd")
put(ws, 7, 1, "实际最晚工单", bold=True)
put(ws, 7, 2, ("=MAX('工单清洗复算'!B4:B75)", float(to_excel(MAX_TICKET_DATE))), fmt="yyyy-mm-dd")
for j, h in enumerate(["指标", "结果", "说明"], 1):
    put(ws, 10, j, h, bold=True, fill=HDR)
summary_rows = [
    ("原始工单数", "=COUNTA('工单清洗复算'!A4:A75)", RAW_TOTAL, INT, "清洗前总量"),
    ("有效工单数", "=SUM('工单清洗复算'!AC4:AC75)", VALID_TOTAL, INT, "进入聚类"),
    ("无效工单数", "=SUM('工单清洗复算'!AA4:AA75)", INVALID_TOTAL, INT, "按首要原因归类"),
    ("清洗闭合差", "=B11-B12-B13", 0, INT, "清洗前=有效+无效"),
    ("有效率", "=B12/B11", float(VALID_RATE), PCT6, "有效/原始"),
    ("聚类簇工单合计", "=SUM('聚类分布统计'!D4:D14)", VALID_TOTAL, INT, "全部有效工单互斥入簇"),
    ("聚类闭合差", "=B12-B16", 0, INT, "簇合计=有效工单数"),
    ("既有意图簇工单", '=SUMIF(\'聚类分布统计\'!C4:C14,"既有意图",\'聚类分布统计\'!D4:D14)', TYPE_COUNT["既有意图"], INT, "8个既有意图"),
    ("新意图簇工单", '=SUMIF(\'聚类分布统计\'!C4:C14,"新意图",\'聚类分布统计\'!D4:D14)', TYPE_COUNT["新意图"], INT, "N01/N02形成的新意图"),
    ("兜底簇工单", '=SUMIF(\'聚类分布统计\'!C4:C14,"兜底簇",\'聚类分布统计\'!D4:D14)', TYPE_COUNT["兜底簇"], INT, "零散咨询"),
    ("候选总数", "=COUNTA('新意图候选判定'!A4:A7)", len(CANDIDATES), INT, "本批候选信号"),
    ("接受为新意图", '=COUNTIF(\'新意图候选判定\'!T4:T7,"接受为新意图")', CANDIDATE_DISPOSITION_COUNT["接受为新意图"], INT, "门槛+仲裁均通过"),
    ("归并既有意图", '=COUNTIF(\'新意图候选判定\'!T4:T7,"归并既有意图")', CANDIDATE_DISPOSITION_COUNT["归并既有意图"], INT, "相似度/仲裁触发"),
    ("证据不足拒绝", '=COUNTIF(\'新意图候选判定\'!T4:T7,"证据不足拒绝")', CANDIDATE_DISPOSITION_COUNT["证据不足拒绝"], INT, "量或纯度不足"),
    ("退款申请金额", "=SUM('工单清洗复算'!AE4:AE75)", q2f(REFUND["requested"]), NUM2, "仅有效工单"),
    ("退款三态合计", "=SUM('工单清洗复算'!AF4:AH75)", q2f(REFUND["paid"] + REFUND["pending"] + REFUND["rejected"]), NUM2, "已退+待退+拒退"),
    ("金额勾稽差", "=ROUND(B25-B26,2)", 0.0, NUM2, "必须为0.00"),
    ("最大意图簇工单数", "=MAX('聚类分布统计'!D4:D14)", MAX_CLUSTER_COUNT, INT, "单簇最大值"),
    ("最大意图簇占比", "=B28/B12", float(MAX_CLUSTER_SHARE), PCT6, "单簇最大/有效"),
    ("1440分钟重复无效边界", '=COUNTIFS(\'工单清洗复算\'!L4:L75,1440,\'工单清洗复算\'!AA4:AA75,1)', BOUNDARY["duplicate_invalid_exact"], INT, "压线无效"),
    ("1441分钟重复有效边界", '=COUNTIFS(\'工单清洗复算\'!L4:L75,1441,\'工单清洗复算\'!AC4:AC75,1)', BOUNDARY["duplicate_valid_after"], INT, "越过窗口保留"),
    ("10字短文本有效边界", '=COUNTIFS(\'工单清洗复算\'!J4:J75,10,\'工单清洗复算\'!AC4:AC75,1)', BOUNDARY["text_valid_exact"], INT, "阈值含本数"),
    ("0.89营销分有效边界", '=COUNTIFS(\'工单清洗复算\'!N4:N75,0.89,\'工单清洗复算\'!AC4:AC75,1)', BOUNDARY["robot_valid_below"], INT, "低于0.90"),
    ("簇占比样本标准差", "=_xlfn.STDEV.S('聚类分布统计'!E4:E14)", CLUSTER_SHARE_STDEV, PCT6, "衡量簇分布离散度"),
]
for i, (label, formula, expected, fmt, note) in enumerate(summary_rows, 11):
    put(ws, i, 1, label)
    put(ws, i, 2, (formula, expected), fmt=fmt)
    put(ws, i, 3, note)
autowidth(ws, [30, 22, 58]); wrap_all(ws, 1)

# Sheet: cleaning recalculation
ws = wb.create_sheet("工单清洗复算")
headers = ["工单号", "接收日期", "渠道", "客户ID", "订单号", "SKU", "语义标签", "候选信号", "核心命中", "标准化字数", "重复原单", "重复间隔分钟", "来源类型", "营销得分", "证据状态", "越界标记", "退款申请", "已退", "待退", "拒退", "重复无效", "测试无效", "短文本无效", "营销无效", "证据无效", "越界无效", "无效标记", "首要无效原因", "有效标记", "退款桥差", "有效申请", "有效已退", "有效待退", "有效拒退", "候选客户首见", "候选渠道首见"]
ws.cell(1, 1, f"{ENTITY} · 无效工单识别与清洗复算").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for j, h in enumerate(headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
for idx, r in enumerate(ROWS, 4):
    vals = [
        r["ticket_id"], r["received_date"], r["channel"], r["customer_id"], r["order_id"], r["sku"], r["semantic"], r["candidate"] or "无候选", r["core_hit"], r["text_len"], r["duplicate_of"], r["duplicate_minutes"], r["source_type"], r["robot_score"], r["evidence_status"], r["out_scope"], float(r["refund_requested"]), float(r["refund_paid"]), float(r["refund_pending"]), float(r["refund_rejected"]),
        (f'=IF(AND(K{idx}<>"",L{idx}<=1440),1,0)', r["duplicate_invalid"]),
        (f'=IF(OR(M{idx}="系统测试",M{idx}="内部演练"),1,0)', r["test_invalid"]),
        (f'=IF(J{idx}<10,1,0)', r["short_invalid"]),
        (f'=IF(N{idx}>=0.9,1,0)', r["spam_invalid"]),
        (f'=IF(O{idx}="两轮催补仍缺失",1,0)', r["evidence_invalid"]),
        (f'=IF(P{idx}=1,1,0)', r["outscope_invalid"]),
        (f'=IF(SUM(U{idx}:Z{idx})>0,1,0)', r["invalid"]),
        (f'=IF(U{idx}=1,"重复工单",IF(V{idx}=1,"测试/演练",IF(W{idx}=1,"短文本无信息",IF(X{idx}=1,"营销/机器人",IF(Y{idx}=1,"证据缺失",IF(Z{idx}=1,"越界非售后","有效"))))))', r["invalid_reason"]),
        (f'=IF(AA{idx}=0,1,0)', r["valid"]),
        (f'=ROUND(Q{idx}-R{idx}-S{idx}-T{idx},2)', float(r["refund_bridge_diff"])),
        (f'=IF(AC{idx}=1,Q{idx},0)', float(r["valid_refund_requested"])),
        (f'=IF(AC{idx}=1,R{idx},0)', float(r["valid_refund_paid"])),
        (f'=IF(AC{idx}=1,S{idx},0)', float(r["valid_refund_pending"])),
        (f'=IF(AC{idx}=1,T{idx},0)', float(r["valid_refund_rejected"])),
        (f'=IF(OR(H{idx}="无候选",AC{idx}=0),0,IF(COUNTIFS($H$4:H{idx},"{r["candidate"] or "无候选"}",$D$4:D{idx},"{r["customer_id"]}",$AC$4:AC{idx},1)=1,1,0))', r["candidate_first_user"]),
        (f'=IF(OR(H{idx}="无候选",AC{idx}=0),0,IF(COUNTIFS($H$4:H{idx},"{r["candidate"] or "无候选"}",$C$4:C{idx},"{r["channel"]}",$AC$4:AC{idx},1)=1,1,0))', r["candidate_first_channel"]),
    ]
    fmts = {2: "yyyy-mm-dd", 9: INT, 10: INT, 12: INT, 14: SCOREFMT, 16: INT, 17: NUM2, 18: NUM2, 19: NUM2, 20: NUM2,
            21: INT, 22: INT, 23: INT, 24: INT, 25: INT, 26: INT, 27: INT, 29: INT, 30: NUM2, 31: NUM2, 32: NUM2, 33: NUM2, 34: NUM2, 35: INT, 36: INT}
    for j, v in enumerate(vals, 1):
        put(ws, idx, j, v, fmt=fmts.get(j))
put(ws, 77, 1, "合计", bold=True)
for col, expected in [(21, sum(r["duplicate_invalid"] for r in ROWS)), (22, sum(r["test_invalid"] for r in ROWS)), (23, sum(r["short_invalid"] for r in ROWS)), (24, sum(r["spam_invalid"] for r in ROWS)), (25, sum(r["evidence_invalid"] for r in ROWS)), (26, sum(r["outscope_invalid"] for r in ROWS)), (27, INVALID_TOTAL), (29, VALID_TOTAL), (31, q2f(REFUND["requested"])), (32, q2f(REFUND["paid"])), (33, q2f(REFUND["pending"])), (34, q2f(REFUND["rejected"]))]:
    L = get_column_letter(col)
    put(ws, 77, col, (f"=SUM({L}4:{L}75)", expected), fmt=NUM2 if col >= 31 else INT, bold=True)
for j, h in enumerate(["校验项", "左侧值", "右侧值", "差异", "结果", "说明"], 1):
    put(ws, 80, j, h, bold=True, fill=HDR)
checks = [
    ("清洗计数闭合", "=COUNTA(A4:A75)", RAW_TOTAL, "=SUM(AA4:AA75)+SUM(AC4:AC75)", RAW_TOTAL, "清洗前=无效+有效"),
    ("退款桥差合计", "=SUM(AD4:AD75)", 0.0, "=0", 0.0, "逐单申请-已退-待退-拒退"),
    ("有效退款闭合", "=SUM(AE4:AE75)", q2f(REFUND["requested"]), "=SUM(AF4:AH75)", q2f(REFUND["requested"]), "申请=三态合计"),
    ("首要原因互斥", "=COUNTIF(AB4:AB75,\"有效\")+COUNTIF(AB4:AB75,\"重复工单\")+COUNTIF(AB4:AB75,\"测试/演练\")+COUNTIF(AB4:AB75,\"短文本无信息\")+COUNTIF(AB4:AB75,\"营销/机器人\")+COUNTIF(AB4:AB75,\"证据缺失\")+COUNTIF(AB4:AB75,\"越界非售后\")", RAW_TOTAL, "=COUNTA(A4:A75)", RAW_TOTAL, "每张工单只有一个首要原因"),
]
for row, (name, lf, lv, rf, rv, note) in enumerate(checks, 81):
    put(ws, row, 1, name)
    put(ws, row, 2, (lf, lv), fmt=NUM2 if row in (82, 83) else INT)
    put(ws, row, 3, (rf, rv), fmt=NUM2 if row in (82, 83) else INT)
    put(ws, row, 4, (f"=ROUND(B{row}-C{row},2)", 0.0), fmt=NUM2)
    put(ws, row, 5, (f'=IF(ABS(D{row})<0.005,"通过","失败")', "通过"))
    put(ws, row, 6, note)
autowidth(ws, [14, 14, 18, 14, 16, 12, 14, 12, 10, 12, 14, 14, 12, 12, 18, 10, 12, 12, 12, 12, 10, 10, 12, 10, 10, 10, 10, 18, 10, 12, 12, 12, 12, 12, 14, 14])
wrap_all(ws, 1); ws.freeze_panes = "A4"

# Sheet: candidate-level ticket mapping
ws = wb.create_sheet("候选工单逐项判定")
headers = ["工单号", "渠道", "SKU", "语义标签", "候选信号", "有效标记", "基础映射簇", "候选归处簇", "最终簇ID", "最终簇名称", "簇类型", "候选处置", "聚类计数", "有效退款申请", "退款正数标记", "边界备注"]
ws.cell(1, 1, f"{ENTITY} · 有效工单逐项意图映射").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for j, h in enumerate(headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
base_formula_map = {k: v for k, v in SEMANTIC_BASE.items()}
for out_row, r in enumerate(ROWS, 4):
    src = out_row
    basef = nested_text_map(f"D{out_row}", base_formula_map, "I99")
    vals = [
        (f"='工单清洗复算'!A{src}", r["ticket_id"]),
        (f"='工单清洗复算'!C{src}", r["channel"]),
        (f"='工单清洗复算'!F{src}", r["sku"]),
        (f"='工单清洗复算'!G{src}", r["semantic"]),
        (f"='工单清洗复算'!H{src}", r["candidate"] or "无候选"),
        (f"='工单清洗复算'!AC{src}", r["valid"]),
        (basef, r["base_cluster"]),
        (f'=IF(E{out_row}="无候选","非候选",IFERROR(VLOOKUP(E{out_row},\'新意图候选判定\'!$A$4:$U$7,21,FALSE),"非候选"))', r["candidate_target_cluster"] or "非候选"),
        (f'=IF(F{out_row}=0,"排除",IF(E{out_row}<>"无候选",H{out_row},G{out_row}))', r["final_cluster"]),
        (f'=IF(I{out_row}="排除","排除",IFERROR(VLOOKUP(I{out_row},\'口径说明与快照\'!$A$22:$B$32,2,FALSE),""))', "排除" if r["final_cluster"] == "排除" else CLUSTER_NAME[r["final_cluster"]]),
        (f'=IF(I{out_row}="排除","排除",IFERROR(VLOOKUP(I{out_row},\'口径说明与快照\'!$A$22:$C$32,3,FALSE),""))', "排除" if r["final_cluster"] == "排除" else CLUSTER_TYPE[r["final_cluster"]]),
        (f'=IF(E{out_row}="无候选","非候选",IFERROR(VLOOKUP(E{out_row},\'新意图候选判定\'!$A$4:$T$7,20,FALSE),""))', CANDIDATES[r["candidate"]]["disposition"] if r["candidate"] else "非候选"),
        (f'=IF(AND(F{out_row}=1,I{out_row}<>"排除"),1,0)', r["cluster_count_flag"]),
        (f"='工单清洗复算'!AE{src}", float(r["valid_refund_requested"])),
        (f'=IF(N{out_row}>0,1,0)', r["refund_positive"]),
        r["boundary_note"],
    ]
    fmts = {6: INT, 13: INT, 14: NUM2, 15: INT}
    for j, v in enumerate(vals, 1):
        put(ws, out_row, j, v, fmt=fmts.get(j))
autowidth(ws, [14, 18, 12, 14, 12, 10, 12, 12, 12, 28, 12, 18, 12, 14, 14, 46])
wrap_all(ws, 1); ws.freeze_panes = "A4"

# Sheet: candidate judgement
ws = wb.create_sheet("新意图候选判定")
headers = ["候选ID", "候选名称", "语义标签", "最近既有簇ID", "最近既有簇", "相似度", "拆分票", "归并票", "有效工单数", "核心命中数", "核心纯度", "独立客户数", "渠道覆盖数", "数量门槛", "纯度门槛", "客户门槛", "渠道门槛", "防归并门槛", "仲裁倾向", "处置结论", "归处簇ID", "判定说明"]
ws.cell(1, 1, f"{ENTITY} · 新意图候选判定").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for j, h in enumerate(headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
for row, meta in enumerate(CANDIDATE_META, 4):
    c = CANDIDATES[meta["cid"]]
    cid = meta["cid"]
    vals = [
        meta["cid"], meta["name"], meta["semantic"], meta["nearest"], meta["nearest_name"], meta["similarity"], meta["split_votes"], meta["merge_votes"],
        (f'=COUNTIFS(\'工单清洗复算\'!$H$4:$H$75,"{cid}",\'工单清洗复算\'!$AC$4:$AC$75,1)', c["ticket_count"]),
        (f'=SUMIFS(\'工单清洗复算\'!$I$4:$I$75,\'工单清洗复算\'!$H$4:$H$75,"{cid}",\'工单清洗复算\'!$AC$4:$AC$75,1)', c["core_hits"]),
        (f'=IF(I{row}=0,0,J{row}/I{row})', float(c["purity"])),
        (f'=SUMIFS(\'工单清洗复算\'!$AI$4:$AI$75,\'工单清洗复算\'!$H$4:$H$75,"{cid}")', c["users"]),
        (f'=SUMIFS(\'工单清洗复算\'!$AJ$4:$AJ$75,\'工单清洗复算\'!$H$4:$H$75,"{cid}")', c["channels"]),
        (f'=IF(I{row}>=5,1,0)', c["count_gate"]),
        (f'=IF(K{row}>=0.8,1,0)', c["purity_gate"]),
        (f'=IF(L{row}>=4,1,0)', c["user_gate"]),
        (f'=IF(M{row}>=2,1,0)', c["channel_gate"]),
        (f'=IF(F{row}<0.8,1,0)', c["merge_guard"]),
        (f'=IF(H{row}>G{row},"归并",IF(G{row}>H{row},"拆分","复核"))', c["adjudication"]),
        (f'=IF(AND(N{row}=1,O{row}=1,P{row}=1,Q{row}=1,R{row}=1,S{row}="拆分"),"接受为新意图",IF(OR(R{row}=0,S{row}="归并"),"归并既有意图","证据不足拒绝"))', c["disposition"]),
        (f'=IF(T{row}="接受为新意图",IF(A{row}="N01","I09","I10"),D{row})', c["final_cluster"]),
        ("阈值含本数；数量、纯度、客户、渠道、相似度和仲裁全部决定最终处置"),
    ]
    fmts = {6: '0.00', 7: INT, 8: INT, 9: INT, 10: INT, 11: PCT6, 12: INT, 13: INT, 14: INT, 15: INT, 16: INT, 17: INT, 18: INT}
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=fmts.get(j))
autowidth(ws, [12, 28, 14, 14, 28, 10, 10, 10, 12, 12, 14, 12, 12, 10, 10, 10, 10, 12, 12, 18, 12, 70])
wrap_all(ws, 1); ws.freeze_panes = "A4"

# Sheet: cluster distribution
ws = wb.create_sheet("聚类分布统计")
headers = ["意图簇ID", "意图簇名称", "簇类型", "工单数", "有效占比", "退款申请", "已退", "待退", "拒退", "户均退款申请"]
ws.cell(1, 1, f"{ENTITY} · 最终意图簇分布").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for j, h in enumerate(headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
cluster_refund = {cid: dict(requested=Decimal("0.00"), paid=Decimal("0.00"), pending=Decimal("0.00"), rejected=Decimal("0.00")) for cid in CLUSTER_IDS}
for r in ROWS:
    if r["cluster_count_flag"]:
        cid = r["final_cluster"]
        cluster_refund[cid]["requested"] += r["valid_refund_requested"]
        cluster_refund[cid]["paid"] += r["valid_refund_paid"]
        cluster_refund[cid]["pending"] += r["valid_refund_pending"]
        cluster_refund[cid]["rejected"] += r["valid_refund_rejected"]
for row, cid in enumerate(CLUSTER_IDS, 4):
    vals = [
        cid, CLUSTER_NAME[cid], CLUSTER_TYPE[cid],
        (f'=COUNTIFS(\'候选工单逐项判定\'!$I$4:$I$75,"{cid}",\'候选工单逐项判定\'!$M$4:$M$75,1)', FINAL_COUNT[cid]),
        (f'=D{row}/$D$16', float(CLUSTER_SHARES[cid])),
        (f'=SUMIFS(\'工单清洗复算\'!$AE$4:$AE$75,\'候选工单逐项判定\'!$I$4:$I$75,"{cid}",\'候选工单逐项判定\'!$M$4:$M$75,1)', q2f(cluster_refund[cid]["requested"])),
        (f'=SUMIFS(\'工单清洗复算\'!$AF$4:$AF$75,\'候选工单逐项判定\'!$I$4:$I$75,"{cid}",\'候选工单逐项判定\'!$M$4:$M$75,1)', q2f(cluster_refund[cid]["paid"])),
        (f'=SUMIFS(\'工单清洗复算\'!$AG$4:$AG$75,\'候选工单逐项判定\'!$I$4:$I$75,"{cid}",\'候选工单逐项判定\'!$M$4:$M$75,1)', q2f(cluster_refund[cid]["pending"])),
        (f'=SUMIFS(\'工单清洗复算\'!$AH$4:$AH$75,\'候选工单逐项判定\'!$I$4:$I$75,"{cid}",\'候选工单逐项判定\'!$M$4:$M$75,1)', q2f(cluster_refund[cid]["rejected"])),
        (f'=IF(D{row}=0,0,F{row}/D{row})', float(cluster_refund[cid]["requested"] / D(FINAL_COUNT[cid])) if FINAL_COUNT[cid] else 0.0),
    ]
    fmts = {4: INT, 5: PCT6, 6: NUM2, 7: NUM2, 8: NUM2, 9: NUM2, 10: NUM2}
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=fmts.get(j))
put(ws, 16, 1, "合计", bold=True)
for col, expected in [(4, VALID_TOTAL), (5, 1.0), (6, q2f(REFUND["requested"])), (7, q2f(REFUND["paid"])), (8, q2f(REFUND["pending"])), (9, q2f(REFUND["rejected"]))]:
    L = get_column_letter(col)
    put(ws, 16, col, (f"=SUM({L}4:{L}14)", expected), fmt=PCT6 if col == 5 else NUM2 if col >= 6 else INT, bold=True)
for j, h in enumerate(["校验项", "左侧值", "右侧值", "差异", "结果", "说明"], 1):
    put(ws, 19, j, h, bold=True, fill=HDR)
cluster_checks = [
    ("聚类计数闭合", "=SUM(D4:D14)", VALID_TOTAL, "='复盘结论总览'!B12", VALID_TOTAL, "簇合计=有效工单数"),
    ("退款申请闭合", "=SUM(F4:F14)", q2f(REFUND["requested"]), "=SUM('工单清洗复算'!AE4:AE75)", q2f(REFUND["requested"]), "簇分布=清洗明细"),
    ("退款三态闭合", "=SUM(G4:I14)", q2f(REFUND["requested"]), "=SUM('工单清洗复算'!AF4:AH75)", q2f(REFUND["requested"]), "三态合计=申请"),
]
for row, (name, lf, lv, rf, rv, note) in enumerate(cluster_checks, 20):
    put(ws, row, 1, name)
    put(ws, row, 2, (lf, lv), fmt=NUM2 if row > 20 else INT)
    put(ws, row, 3, (rf, rv), fmt=NUM2 if row > 20 else INT)
    put(ws, row, 4, (f"=ROUND(B{row}-C{row},2)", 0.0), fmt=NUM2)
    put(ws, row, 5, (f'=IF(ABS(D{row})<0.005,"通过","失败")', "通过"))
    put(ws, row, 6, note)
autowidth(ws, [12, 30, 12, 10, 14, 14, 14, 14, 14, 16])
wrap_all(ws, 1)

# Sheet: channel cross stats
ws = wb.create_sheet("渠道交叉统计")
ws.cell(1, 1, f"{ENTITY} · 意图分布×渠道交叉统计").font = TF
ws.merge_cells("A1:K1")
ch_headers = ["意图簇ID", "意图簇名称"] + CHANNELS + ["行合计", "有效占比", "最大渠道数", "最大渠道占比"]
for j, h in enumerate(ch_headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
for row, cid in enumerate(CLUSTER_IDS, 4):
    vals = [cid, CLUSTER_NAME[cid]]
    for ch in CHANNELS:
        vals.append((f'=COUNTIFS(\'候选工单逐项判定\'!$I$4:$I$75,"{cid}",\'候选工单逐项判定\'!$B$4:$B$75,"{ch}",\'候选工单逐项判定\'!$M$4:$M$75,1)', CHANNEL_CROSS[(cid, ch)]))
    vals += [
        (f'=SUM(C{row}:G{row})', FINAL_COUNT[cid]),
        (f'=H{row}/$H$16', float(CLUSTER_SHARES[cid])),
        (f'=MAX(C{row}:G{row})', max(CHANNEL_CROSS[(cid, ch)] for ch in CHANNELS)),
        (f'=IF(H{row}=0,0,J{row}/H{row})', max(CHANNEL_CROSS[(cid, ch)] for ch in CHANNELS) / FINAL_COUNT[cid] if FINAL_COUNT[cid] else 0.0),
    ]
    fmts = {3: INT, 4: INT, 5: INT, 6: INT, 7: INT, 8: INT, 9: PCT6, 10: INT, 11: PCT6}
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=fmts.get(j))
put(ws, 16, 1, "合计", bold=True)
put(ws, 16, 2, "全部意图簇", bold=True)
for col, ch in enumerate(CHANNELS, 3):
    L = get_column_letter(col)
    put(ws, 16, col, (f"=SUM({L}4:{L}14)", CHANNEL_TOTALS[ch]), fmt=INT, bold=True)
put(ws, 16, 8, ("=SUM(C16:G16)", VALID_TOTAL), fmt=INT, bold=True)
put(ws, 16, 9, ("=H16/H16", 1.0), fmt=PCT6, bold=True)
put(ws, 19, 1, "行内渠道占比矩阵", bold=True); ws.merge_cells("A19:K19")
for j, h in enumerate(ch_headers, 1):
    put(ws, 20, j, h, bold=True, fill=HDR)
for out_row, cid in enumerate(CLUSTER_IDS, 21):
    src = out_row - 17
    vals = [cid, CLUSTER_NAME[cid]]
    for col in range(3, 8):
        L = get_column_letter(col)
        expected = CHANNEL_CROSS[(cid, CHANNELS[col - 3])] / FINAL_COUNT[cid] if FINAL_COUNT[cid] else 0.0
        vals.append((f'=IF(H{src}=0,0,{L}{src}/H{src})', expected))
    vals += [(f'=SUM(C{out_row}:G{out_row})', 1.0), "", "", ""]
    fmts = {3: PCT6, 4: PCT6, 5: PCT6, 6: PCT6, 7: PCT6, 8: PCT6}
    for j, v in enumerate(vals, 1):
        put(ws, out_row, j, v, fmt=fmts.get(j))
for j, h in enumerate(["校验项", "左侧值", "右侧值", "差异", "结果", "说明"], 1):
    put(ws, 34, j, h, bold=True, fill=HDR)
put(ws, 35, 1, "渠道矩阵闭合")
put(ws, 35, 2, ("=SUM(C4:G14)", VALID_TOTAL), fmt=INT)
put(ws, 35, 3, ("='复盘结论总览'!B12", VALID_TOTAL), fmt=INT)
put(ws, 35, 4, ("=ROUND(B35-C35,2)", 0.0), fmt=NUM2)
put(ws, 35, 5, ('=IF(ABS(D35)<0.005,"通过","失败")', "通过"))
put(ws, 35, 6, "意图×渠道矩阵合计=有效工单数")
autowidth(ws, [12, 30, 18, 18, 18, 18, 18, 12, 14, 14, 16])
wrap_all(ws, 1); ws.freeze_panes = "A4"

# Sheet: SKU association
ws = wb.create_sheet("SKU关联分析")
ws.cell(1, 1, f"{ENTITY} · 意图-SKU关联分析").font = TF
ws.merge_cells("A1:M1")
sku_headers = ["意图簇ID", "意图簇名称"] + SKUS + ["行合计", "最大SKU数", "簇内集中度"]
for j, h in enumerate(sku_headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
for row, cid in enumerate(CLUSTER_IDS, 4):
    vals = [cid, CLUSTER_NAME[cid]]
    for sku in SKUS:
        vals.append((f'=COUNTIFS(\'候选工单逐项判定\'!$I$4:$I$75,"{cid}",\'候选工单逐项判定\'!$C$4:$C$75,"{sku}",\'候选工单逐项判定\'!$M$4:$M$75,1)', SKU_CROSS[(cid, sku)]))
    vals += [
        (f'=SUM(C{row}:J{row})', FINAL_COUNT[cid]),
        (f'=MAX(C{row}:J{row})', max(SKU_CROSS[(cid, sku)] for sku in SKUS)),
        (f'=IF(K{row}=0,0,L{row}/K{row})', max(SKU_CROSS[(cid, sku)] for sku in SKUS) / FINAL_COUNT[cid] if FINAL_COUNT[cid] else 0.0),
    ]
    fmts = {3: INT, 4: INT, 5: INT, 6: INT, 7: INT, 8: INT, 9: INT, 10: INT, 11: INT, 12: INT, 13: PCT6}
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=fmts.get(j))
put(ws, 16, 1, "合计", bold=True)
put(ws, 16, 2, "全部意图簇", bold=True)
for col, sku in enumerate(SKUS, 3):
    L = get_column_letter(col)
    put(ws, 16, col, (f"=SUM({L}4:{L}14)", SKU_TOTALS[sku]), fmt=INT, bold=True)
put(ws, 16, 11, ("=SUM(C16:J16)", VALID_TOTAL), fmt=INT, bold=True)
put(ws, 19, 1, "重点关联组合", bold=True); ws.merge_cells("A19:H19")
for j, h in enumerate(["意图簇ID", "意图簇名称", "SKU", "商品名称", "组合工单数", "簇工单数", "簇内占比", "组合退款申请"], 1):
    put(ws, 20, j, h, bold=True, fill=HDR)
top_pairs = sorted(((cnt, cid, sku) for (cid, sku), cnt in SKU_CROSS.items() if cnt > 0), reverse=True)[:8]
pair_refund = Counter()
for r in ROWS:
    if r["cluster_count_flag"]:
        pair_refund[(r["final_cluster"], r["sku"])] += float(r["valid_refund_requested"])
for out_row, (_cnt, cid, sku) in enumerate(top_pairs, 21):
    vals = [
        cid, CLUSTER_NAME[cid], sku, SKU_NAME[sku],
        (f'=COUNTIFS(\'候选工单逐项判定\'!$I$4:$I$75,"{cid}",\'候选工单逐项判定\'!$C$4:$C$75,"{sku}",\'候选工单逐项判定\'!$M$4:$M$75,1)', SKU_CROSS[(cid, sku)]),
        (f'=IFERROR(VLOOKUP(A{out_row},$A$4:$K$14,11,FALSE),0)', FINAL_COUNT[cid]),
        (f'=IF(F{out_row}=0,0,E{out_row}/F{out_row})', SKU_CROSS[(cid, sku)] / FINAL_COUNT[cid]),
        (f'=SUMIFS(\'工单清洗复算\'!$AE$4:$AE$75,\'候选工单逐项判定\'!$I$4:$I$75,"{cid}",\'候选工单逐项判定\'!$C$4:$C$75,"{sku}",\'候选工单逐项判定\'!$M$4:$M$75,1)', pair_refund[(cid, sku)]),
    ]
    fmts = {5: INT, 6: INT, 7: PCT6, 8: NUM2}
    for j, v in enumerate(vals, 1):
        put(ws, out_row, j, v, fmt=fmts.get(j))
for j, h in enumerate(["校验项", "左侧值", "右侧值", "差异", "结果", "说明"], 1):
    put(ws, 32, j, h, bold=True, fill=HDR)
put(ws, 33, 1, "SKU矩阵闭合")
put(ws, 33, 2, ("=SUM(C4:J14)", VALID_TOTAL), fmt=INT)
put(ws, 33, 3, ("='复盘结论总览'!B12", VALID_TOTAL), fmt=INT)
put(ws, 33, 4, ("=ROUND(B33-C33,2)", 0.0), fmt=NUM2)
put(ws, 33, 5, ('=IF(ABS(D33)<0.005,"通过","失败")', "通过"))
put(ws, 33, 6, "意图×SKU矩阵合计=有效工单数")
autowidth(ws, [12, 30, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 16])
wrap_all(ws, 1); ws.freeze_panes = "A4"

# Sheet: refund reconciliation
ws = wb.create_sheet("退款金额勾稽")
headers = ["意图簇ID", "意图簇名称", "有效工单数", "退款正数工单", "退款申请", "已退", "待退", "拒退", "桥接差异", "闭合结果"]
ws.cell(1, 1, f"{ENTITY} · 退款金额三态勾稽").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for j, h in enumerate(headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
cluster_refund_positive = Counter()
for r in ROWS:
    if r["cluster_count_flag"]:
        cluster_refund_positive[r["final_cluster"]] += r["refund_positive"]
for row, cid in enumerate(CLUSTER_IDS, 4):
    vals = [
        cid, CLUSTER_NAME[cid],
        (f'=COUNTIFS(\'候选工单逐项判定\'!$I$4:$I$75,"{cid}",\'候选工单逐项判定\'!$M$4:$M$75,1)', FINAL_COUNT[cid]),
        (f'=SUMIFS(\'候选工单逐项判定\'!$O$4:$O$75,\'候选工单逐项判定\'!$I$4:$I$75,"{cid}",\'候选工单逐项判定\'!$M$4:$M$75,1)', cluster_refund_positive[cid]),
        (f'=SUMIFS(\'工单清洗复算\'!$AE$4:$AE$75,\'候选工单逐项判定\'!$I$4:$I$75,"{cid}",\'候选工单逐项判定\'!$M$4:$M$75,1)', q2f(cluster_refund[cid]["requested"])),
        (f'=SUMIFS(\'工单清洗复算\'!$AF$4:$AF$75,\'候选工单逐项判定\'!$I$4:$I$75,"{cid}",\'候选工单逐项判定\'!$M$4:$M$75,1)', q2f(cluster_refund[cid]["paid"])),
        (f'=SUMIFS(\'工单清洗复算\'!$AG$4:$AG$75,\'候选工单逐项判定\'!$I$4:$I$75,"{cid}",\'候选工单逐项判定\'!$M$4:$M$75,1)', q2f(cluster_refund[cid]["pending"])),
        (f'=SUMIFS(\'工单清洗复算\'!$AH$4:$AH$75,\'候选工单逐项判定\'!$I$4:$I$75,"{cid}",\'候选工单逐项判定\'!$M$4:$M$75,1)', q2f(cluster_refund[cid]["rejected"])),
        (f'=ROUND(E{row}-F{row}-G{row}-H{row},2)', 0.0),
        (f'=IF(ABS(I{row})<0.005,"通过","失败")', "通过"),
    ]
    fmts = {3: INT, 4: INT, 5: NUM2, 6: NUM2, 7: NUM2, 8: NUM2, 9: NUM2}
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=fmts.get(j))
put(ws, 16, 1, "合计", bold=True)
for col, expected in [(3, VALID_TOTAL), (4, REFUND_POSITIVE), (5, q2f(REFUND["requested"])), (6, q2f(REFUND["paid"])), (7, q2f(REFUND["pending"])), (8, q2f(REFUND["rejected"])), (9, 0.0)]:
    L = get_column_letter(col)
    put(ws, 16, col, (f"=SUM({L}4:{L}14)", expected), fmt=NUM2 if col >= 5 else INT, bold=True)
for j, h in enumerate(["校验项", "左侧值", "右侧值", "差异", "结果", "说明"], 1):
    put(ws, 19, j, h, bold=True, fill=HDR)
refund_checks = [
    ("退款申请闭合", "=E16", q2f(REFUND["requested"]), "=SUM('工单清洗复算'!AE4:AE75)", q2f(REFUND["requested"]), "簇汇总=明细汇总"),
    ("三态合计闭合", "=F16+G16+H16", q2f(REFUND["requested"]), "=E16", q2f(REFUND["requested"]), "已退+待退+拒退=申请"),
    ("逐单桥差闭合", "=SUM('工单清洗复算'!AD4:AD75)", 0.0, "=0", 0.0, "逐单桥差合计为0"),
]
for row, (name, lf, lv, rf, rv, note) in enumerate(refund_checks, 20):
    put(ws, row, 1, name)
    put(ws, row, 2, (lf, lv), fmt=NUM2)
    put(ws, row, 3, (rf, rv), fmt=NUM2)
    put(ws, row, 4, (f"=ROUND(B{row}-C{row},2)", 0.0), fmt=NUM2)
    put(ws, row, 5, (f'=IF(ABS(D{row})<0.005,"通过","失败")', "通过"))
    put(ws, row, 6, note)
autowidth(ws, [12, 30, 12, 14, 14, 14, 14, 14, 14, 12])
wrap_all(ws, 1)

# Sheet: notes and lookup directory. Rows 22:32 are contractual lookup positions.
ws = wb.create_sheet("口径说明与快照")
ws.cell(1, 1, f"{ENTITY} · 口径说明、规则快照与簇目录").font = TF
ws.merge_cells("A1:H1")
for j, h in enumerate(["规则", "说明"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
notes = [
    ("清洗优先级", "重复工单→测试/演练→短文本→营销/机器人→证据缺失→越界非售后；首要原因互斥"),
    ("重复窗口", "同一客户同一订单重复进线间隔≤1440分钟无效；1441分钟起保留"),
    ("文本阈值", "标准化字数<10无效；恰10字保留"),
    ("营销阈值", "营销/机器人得分≥0.90无效；0.89保留"),
    ("候选门槛", "有效工单≥5、核心纯度≥80.000000%、独立客户≥4、渠道覆盖≥2；阈值均含本数"),
    ("归并规则", "相似度≥0.80触发防归并拦截；仲裁归并占优时并入最近既有意图"),
    ("聚类闭合", "每张有效工单只进入一个最终意图簇；簇合计=有效工单数"),
    ("金额口径", "Decimal+ROUND_HALF_UP两位小数；退款申请=已退+待退+拒退"),
    ("百分比", "0.000000%；渠道与SKU矩阵均闭合到有效工单数"),
    ("平台能力选项数量/顺序以领取时为准", "按form_extra.json索引核对"),
]
for row, (a, b) in enumerate(notes, 4):
    put(ws, row, 1, a)
    put(ws, row, 2, b)
ws.cell(20, 1, "最终意图簇目录（VLOOKUP契约区）").font = TF
ws.merge_cells("A20:H20")
for j, h in enumerate(["意图簇ID", "意图簇名称", "簇类型", "形成来源"], 1):
    put(ws, 21, j, h, bold=True, fill=HDR)
source_map = {
    "I01": "既有意图词库", "I02": "既有意图词库", "I03": "既有意图词库", "I04": "既有意图词库",
    "I05": "既有意图词库", "I06": "既有意图词库", "I07": "既有意图词库", "I08": "既有意图词库",
    "I09": "N01接受为新意图", "I10": "N02接受为新意图", "I99": "兜底簇",
}
for row, (cid, name, typ) in enumerate(CLUSTER_ROWS, 22):
    put(ws, row, 1, cid); put(ws, row, 2, name); put(ws, row, 3, typ); put(ws, row, 4, source_map[cid])
ws.cell(35, 1, "候选输入快照").font = TF
ws.merge_cells("A35:H35")
for j, h in enumerate(["候选ID", "候选名称", "最近簇", "相似度", "拆分票", "归并票", "候选定义"], 1):
    put(ws, 36, j, h, bold=True, fill=HDR)
for row, c in enumerate(CANDIDATE_META, 37):
    vals = [c["cid"], c["name"], c["nearest"], c["similarity"], c["split_votes"], c["merge_votes"], c["definition"]]
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt='0.00' if j == 4 else INT if j in (5, 6) else None)
autowidth(ws, [28, 84, 18, 24, 12, 12, 90, 20])
wrap_all(ws, 1)

# Save and independent readback validation.
DELIVERABLE_NAME = "2026Q1客户问题意图聚类复盘报告.xlsx"
path = os.path.join(DEL, DELIVERABLE_NAME)
formula_count = len(EXPECT)
formula_semantics_max_error = validate_formula_semantics(wb)
save_cached(wb, path)
wv = openpyxl.load_workbook(path, data_only=True)
wf = openpyxl.load_workbook(path, data_only=False)
actual_formulas = sum(1 for s in wf for row in s for c in row if c.data_type == "f")
assert actual_formulas == formula_count, (actual_formulas, formula_count)
errors = []
for (s, coord), exp in EXPECT.items():
    got = wv[s][coord].value
    if isinstance(got, datetime):
        got = float(to_excel(got.date()))
    elif isinstance(got, date):
        got = float(to_excel(got))
    ok = (got == exp) if isinstance(exp, str) else (got is not None and abs(float(got) - float(exp)) < 1e-8)
    if not ok:
        errors.append((s, coord, exp, got))
assert not errors, errors[:10]
# Closure readback assertions.
assert wv["复盘结论总览"]["B14"].value == 0
assert wv["复盘结论总览"]["B17"].value == 0
assert wv["复盘结论总览"]["B27"].value == 0
assert sum(wv["聚类分布统计"].cell(r, 4).value for r in range(4, 15)) == VALID_TOTAL
assert all(wv["退款金额勾稽"].cell(r, 9).value == 0 for r in range(4, 15))
# XML cache presence.
ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
cached = 0
with zipfile.ZipFile(path) as z:
    for fn in z.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root = ET.fromstring(z.read(fn))
            for c in root.iter(f"{{{ns}}}c"):
                if c.find(f"{{{ns}}}f") is not None:
                    assert c.find(f"{{{ns}}}v") is not None, (fn, c.attrib)
                    cached += 1
assert cached == formula_count, (cached, formula_count)

# ---------- stats, spec, docs and forbidden-brand scan ----------
TODAY = date.today().isoformat()
cluster_ids_text = {cid: "、".join(r["ticket_id"] for r in ROWS if r["cluster_count_flag"] and r["final_cluster"] == cid) for cid in CLUSTER_IDS}
invalid_ids_text = {reason: "、".join(r["ticket_id"] for r in ROWS if r["invalid_reason"] == reason) for reason in ["重复工单", "测试/演练", "短文本无信息", "营销/机器人", "证据缺失", "越界非售后"]}
RESULT_PCT = {cid: pct6(D(FINAL_COUNT[cid]) / D(VALID_TOTAL)) for cid in CLUSTER_IDS}
CANDIDATE_STATS = {
    cid: dict(name=c["name"], semantic=c["semantic"], ticket_count=c["ticket_count"], core_hits=c["core_hits"],
              purity=float(c["purity"]), purity_pct6=pct6(c["purity"]), users=c["users"], channels=c["channels"],
              similarity=c["similarity"], split_votes=c["split_votes"], merge_votes=c["merge_votes"],
              adjudication=c["adjudication"], disposition=c["disposition"], final_cluster=c["final_cluster"])
    for cid, c in CANDIDATES.items()
}
CHANNEL_MATRIX = {cid: {ch: CHANNEL_CROSS[(cid, ch)] for ch in CHANNELS} for cid in CLUSTER_IDS}
SKU_MATRIX = {cid: {sku: SKU_CROSS[(cid, sku)] for sku in SKUS} for cid in CLUSTER_IDS}
TOP_PAIR_ROWS = [dict(cluster=cid, cluster_name=CLUSTER_NAME[cid], sku=sku, sku_name=SKU_NAME[sku], count=SKU_CROSS[(cid, sku)], share=SKU_CROSS[(cid, sku)] / FINAL_COUNT[cid], refund=float(pair_refund[(cid, sku)])) for _cnt, cid, sku in top_pairs]

stats_core = {
    "raw_ticket_total": RAW_TOTAL,
    "valid_ticket_total": VALID_TOTAL,
    "invalid_ticket_total": INVALID_TOTAL,
    "valid_rate_pct6": pct6(VALID_RATE),
    "invalid_reason_counts": {k: INVALID_REASON_COUNT[k] for k in ["重复工单", "测试/演练", "短文本无信息", "营销/机器人", "证据缺失", "越界非售后"]},
    "invalid_reason_ids": {k: invalid_ids_text[k].split("、") if invalid_ids_text[k] else [] for k in invalid_ids_text},
    "cluster_counts": {cid: FINAL_COUNT[cid] for cid in CLUSTER_IDS},
    "cluster_pct6": RESULT_PCT,
    "cluster_ticket_ids": {cid: cluster_ids_text[cid].split("、") if cluster_ids_text[cid] else [] for cid in CLUSTER_IDS},
    "cluster_type_counts": dict(TYPE_COUNT),
    "candidate_stats": CANDIDATE_STATS,
    "candidate_disposition_counts": dict(CANDIDATE_DISPOSITION_COUNT),
    "channel_totals": dict(CHANNEL_TOTALS),
    "channel_matrix": CHANNEL_MATRIX,
    "sku_totals": dict(SKU_TOTALS),
    "sku_matrix": SKU_MATRIX,
    "top_sku_pairs": TOP_PAIR_ROWS,
    "refund_requested_total": float(REFUND["requested"]),
    "refund_paid_total": float(REFUND["paid"]),
    "refund_pending_total": float(REFUND["pending"]),
    "refund_rejected_total": float(REFUND["rejected"]),
    "refund_positive_ticket_count": REFUND_POSITIVE,
    "boundary_counts": BOUNDARY,
    "ticket_date_min": MIN_TICKET_DATE.isoformat(),
    "ticket_date_max": MAX_TICKET_DATE.isoformat(),
    "cluster_share_stdev": CLUSTER_SHARE_STDEV,
}

skill_desc = "客服知识与话术工作流是“客户服务与售后体验”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“商品、政策或高频问题变化”启动，编排原子Skill并交付“形成准确、可用、可追溯的客服知识”。"
roles = "客服知识运营专员、客服质检专员、客户之声经理、客服培训师、工单运营专员、知识库管理员"
ability_options = "客户问题意图聚类提炼 ||| 无效工单识别与清洗 ||| 新意图候选判定 ||| 意图分布与渠道交叉统计 ||| 意图-SKU关联分析"

cluster_summary = "、".join(f"{CLUSTER_NAME[cid]}共{FINAL_COUNT[cid]}张" for cid in CLUSTER_IDS)
cluster_pct_summary = "、".join(f"{CLUSTER_NAME[cid]}{RESULT_PCT[cid]}" for cid in CLUSTER_IDS)
invalid_summary = "、".join(f"{k}{INVALID_REASON_COUNT[k]}张" for k in ["重复工单", "测试/演练", "短文本无信息", "营销/机器人", "证据缺失", "越界非售后"])
channel_summary = "、".join(f"{ch}{CHANNEL_TOTALS[ch]}张" for ch in CHANNELS)
candidate_summary = "；".join(f"{cid}{CANDIDATES[cid]['name']}：{CANDIDATES[cid]['disposition']}，有效{CANDIDATES[cid]['ticket_count']}张、纯度{pct6(CANDIDATES[cid]['purity'])}、客户{CANDIDATES[cid]['users']}、渠道{CANDIDATES[cid]['channels']}、相似度{CANDIDATES[cid]['similarity']:.2f}" for cid in ["N01", "N02", "N03", "N04"])
top_pair_text = "；".join(f"{x['cluster_name']}×{x['sku_name']}共{x['count']}张（簇内{x['share']*100:.6f}%）" for x in TOP_PAIR_ROWS[:5])
i09_channels_text = "、".join(ch for ch in CHANNELS if CHANNEL_CROSS[("I09", ch)] > 0)
i10_channels_text = "、".join(ch for ch in CHANNELS if CHANNEL_CROSS[("I10", ch)] > 0)

prompt = f"""你是{ENTITY}客服知识运营专员。2026年第一季度客服工单已完成转写质检，现在需要做季度客户问题意图聚类复盘，输出《2026Q1客户问题意图聚类复盘报告.xlsx》，供知识库补全、客服培训和渠道运营复盘使用。

现提供：附件01季度复盘任务书与判定规则；附件02Q1客服工单原始明细（含渠道、SKU、语义标签、候选信号、重复关系、文本长度、营销得分、证据状态与退款三态金额）；附件03意图词库与候选证据；附件04SKU与渠道维度；附件05退款与统计勾稽口径。

请完成：①按附件01规则执行无效工单识别与清洗，重复、测试/演练、短文本、营销/机器人、证据缺失、越界非售后按优先级只记一个首要原因，闭合“清洗前=有效+无效”；②将有效工单映射到既有意图，处理夜间漏尿、直播赠品、换货差价、批次气味四类候选信号；③按数量、核心纯度、独立客户、渠道覆盖、相似度和仲裁票判定新意图候选，尤其复核恰压线候选和换货差价归并分歧；④保证每张有效工单互斥进入一个最终意图簇，聚类簇合计=有效工单数；⑤输出意图分布×渠道交叉矩阵和意图-SKU关联矩阵，识别高集中组合；⑥按有效工单汇总退款申请、已退、待退、拒退金额，逐单和总额勾稽差均为0.00。

注意：本题只做客户问题意图提炼与复盘，不编写新知识条目、不修改知识库、不评价客服个人绩效。百分比保留6位小数；金额用Decimal与ROUND_HALF_UP保留2位；COUNTIFS/SUMIFS须逐项复算；附件中的原始明细不得直接当作已清洗结论。"""
prompt = prompt.replace("{RAW_TOTAL}", str(RAW_TOTAL))

golden = f"""《2026Q1客户问题意图聚类复盘报告》目标结论
（{ENTITY} · 2026Q1 · 数据窗口{MIN_TICKET_DATE.isoformat()}至{MAX_TICKET_DATE.isoformat()}）

一、总体结论
本批清洗前工单{RAW_TOTAL}张，清洗后有效{VALID_TOTAL}张、无效{INVALID_TOTAL}张，有效率{pct6(VALID_RATE)}；计数闭合为{RAW_TOTAL}={VALID_TOTAL}+{INVALID_TOTAL}。有效工单全部互斥进入{len(CLUSTER_IDS)}个最终意图簇，簇合计{sum(FINAL_COUNT.values())}张，与有效工单数闭合差为0。既有意图簇工单{TYPE_COUNT['既有意图']}张、新意图簇工单{TYPE_COUNT['新意图']}张、兜底簇工单{TYPE_COUNT['兜底簇']}张。

二、无效工单清洗
无效{INVALID_TOTAL}张，按首要原因为{invalid_summary}。边界判例必须显式复核：重复间隔恰为1440分钟的工单按无效处理，1441分钟样本保留；标准化字数9的填充文本无效，恰10字的“发票抬头应该怎么修改”保留；营销得分0.90无效，0.89样本保留；“第二轮补齐”不视为证据缺失。

三、最终意图簇分布
{cluster_summary}。簇占比依次为{cluster_pct_summary}。所有有效工单只进入一个最终簇，意图×渠道矩阵与意图×SKU矩阵均闭合到{VALID_TOTAL}张。

四、新意图候选与归并判例
{candidate_summary}。N02有效工单数恰为{CANDIDATE_MIN_TICKETS}张，压线但门槛含本数，且纯度、客户、渠道与仲裁均通过，接受为“直播赠品权益核销”。N03数量和核心纯度均压线，但与退换退款相似度0.82达到自动归并线且归并票2票高于拆分票1票，应并入I04；不得因数量达标而新建簇。N04样本量和纯度不足，拒绝新建，其有效样本回到I02质量簇。

五、渠道交叉
渠道总量为{channel_summary}。直播赠品权益核销分布在{i10_channels_text}；夜间漏尿与防漏场景分布在{i09_channels_text}，说明不是单渠道操作事故。行内占比矩阵每行合计100.000000%，全矩阵合计{VALID_TOTAL}张。

六、SKU关联与退款勾稽
重点关联组合为{top_pair_text}。退款只统计有效工单，申请金额{REFUND['requested']:.2f}元、已退{REFUND['paid']:.2f}元、待退{REFUND['pending']:.2f}元、拒退{REFUND['rejected']:.2f}元；{REFUND['requested']:.2f}={REFUND['paid']:.2f}+{REFUND['pending']:.2f}+{REFUND['rejected']:.2f}，逐单桥差与总额勾稽差均为0.00。

七、交付要求
交付物须保留清洗复算、逐项意图映射、候选判定、聚类分布、渠道交叉、SKU关联、退款勾稽和口径说明。所有统计须能从附件01~05独立复算，公式含OOXML缓存；不得把候选信号直接当最终意图，不得遗漏边界判例，不得让无效工单进入聚类、渠道、SKU或退款统计。"""

steps = [
    "锁定清洗口径：读取附件01规则，以重复1440分钟、标准化字数10、营销得分0.90等含本数边界为准，并按首要原因互斥归类。",
    "复算清洗结果：逐张检查重复关系、来源类型、文本长度、营销得分、证据状态和越界标记，闭合清洗前=有效+无效。",
    "执行意图映射：将有效工单按语义标签映射到既有意图；候选信号先进入新意图判定，不得直接新建或归并。",
    "判定候选与归并：逐项复算有效工单数、核心纯度、独立客户、渠道覆盖、相似度和仲裁票，处理压线接受、压线归并与样本不足拒绝。",
    "编制交叉矩阵：按最终意图簇输出渠道交叉和SKU关联，核对两张矩阵合计均等于有效工单数，并识别高集中组合。",
    "完成退款勾稽与报告：只统计有效工单退款三态，复核逐单桥差、簇汇总和总额勾稽差均为0.00，输出复盘结论与知识治理建议。",
]

rubrics = [
    ["清洗规则执行完整且首要原因互斥", f"清洗前{RAW_TOTAL}张必须拆成有效{VALID_TOTAL}张、无效{INVALID_TOTAL}张；六类首要原因为{invalid_summary}；任一工单不得重复计入多个原因", "无效清洗决定后续聚类分母，原因互斥才能审计和复盘", "附件01清洗规则、附件02原始工单、交付物工单清洗复算", f"闭合式{RAW_TOTAL}={VALID_TOTAL}+{INVALID_TOTAL}；各类原因计数容差±0", "允许调整无效原因展示顺序，但优先级和含本数边界不得变化", "只做关键词过滤、不判重复/测试/证据/越界，或一张工单计入多个原因——清洗失败"],
    ["重复、短文本、营销和证据边界判定正确", f"1440分钟重复无效{BOUNDARY['duplicate_invalid_exact']}例、1441分钟有效{BOUNDARY['duplicate_valid_after']}例；10字有效{BOUNDARY['text_valid_exact']}例；0.89营销分有效{BOUNDARY['robot_valid_below']}例；第二轮补齐不得误判", "边界值是本题专门设计的判例，直接影响有效工单分母和知识样本质量", "附件01清洗规则、附件05边界判例清单、交付物工单清洗复算/候选工单逐项判定", "1440含本数、1441保留；字数<10无效；营销分≥0.90无效；容差±0例", "允许增加解释列，但不得用自然语言时长估算替代分钟数和标准化字数", "把1440分钟当有效、把恰10字剔除、把0.89当机器人或漏看第二轮补齐——边界判定错误"],
    ["最终意图聚类完整且互斥闭合", f"有效{VALID_TOTAL}张全部进入{len(CLUSTER_IDS)}个最终簇；分布为{cluster_summary}；簇合计必须等于有效工单数", "意图簇是知识库复盘的主键，漏分、重复分或把无效工单入簇都会污染后续统计", "附件03既有意图词库、交付物候选工单逐项判定/聚类分布统计", f"簇合计{VALID_TOTAL}张；闭合差0；各簇计数容差±0", "允许改变簇排序和命名展示格式，但簇ID、互斥归属和兜底簇口径不得变化", "只列Top意图、不收尾兜底簇、把无效工单计入簇或簇合计不等于有效数——聚类失败"],
    ["新意图候选门槛计算正确", f"N01接受、N02接受、N03归并、N04拒绝；N02有效工单数恰为{CANDIDATE_MIN_TICKETS}，N03纯度恰为80.000000%但仍需过归并规则", "新意图判定决定知识库是否新增主题，必须同时看量、纯度、客户、渠道、相似度和仲裁", "附件01候选与归并规则、附件03候选信号证据、交付物新意图候选判定", f"N01/N02/N03/N04有效数为{CANDIDATES['N01']['ticket_count']}/{CANDIDATES['N02']['ticket_count']}/{CANDIDATES['N03']['ticket_count']}/{CANDIDATES['N04']['ticket_count']}；纯度为{pct6(CANDIDATES['N01']['purity'])}/{pct6(CANDIDATES['N02']['purity'])}/{pct6(CANDIDATES['N03']['purity'])}/{pct6(CANDIDATES['N04']['purity'])}；容差±0", "允许使用表格或清单表达门槛，但每个门槛必须有显式通过/未通过", "只看工单数、不算独立客户/渠道/纯度，或把压线当作不达标——候选判定错误"],
    ["意图簇归并分歧处理正确", "N03换货差价补退与I04相似度0.82达到自动归并线，且归并票2票高于拆分票1票，最终并入退换退款；N01/N02不得仅因表象接近既有意图而归并", "归并分歧决定簇粒度，过粗会隐藏新知识需求，过细会造成知识库碎片化", "附件03归并分歧记录、交付物新意图候选判定/口径说明与快照", "N03处置=归并既有意图、归处I04；N01归处I09、N02归处I10；容差±0", "允许补充仲裁说明，但必须保留相似度0.82、2票归并1票拆分的证据链", "因为N03数量/纯度达标就新建簇，或把N01/N02一概并入尺码/优惠——归并失败"],
    ["意图分布×渠道交叉统计正确", f"五渠道合计为{channel_summary}；每个最终簇×渠道矩阵全量展开，矩阵合计{VALID_TOTAL}张；行内占比合计100.000000%", "渠道交叉能识别问题是全域知识缺口还是单渠道履约事故，直接影响培训和渠道动作", "附件04渠道维度、交付物渠道交叉统计", f"矩阵合计{VALID_TOTAL}；渠道总计容差±0；百分比6位小数", "允许增加渠道占比热力或排序，但不得遗漏线下门店企微等低频渠道", "只按渠道汇总不看意图、漏低频渠道、矩阵合计与有效工单不一致——交叉统计错误"],
    ["意图-SKU关联分析正确", f"必须输出{len(CLUSTER_IDS)}个簇×{len(SKUS)}个SKU的完整矩阵并识别重点组合；重点组合包括{top_pair_text}", "SKU关联把抽象意图落到商品知识、尺码指导和售后政策，支撑知识库补全优先级", "附件04SKU主数据、交付物SKU关联分析", f"SKU矩阵合计{VALID_TOTAL}；重点组合计数容差±0；簇内占比6位小数", "允许按业务意义选择其他等价重点组合，但计数和分母必须来自完整矩阵", "只统计SKU总销量、不交叉意图，或只用候选原始标签代替最终簇——关联失败"],
    ["退款金额三态与精度勾稽正确", f"有效工单退款申请{REFUND['requested']:.2f}元、已退{REFUND['paid']:.2f}元、待退{REFUND['pending']:.2f}元、拒退{REFUND['rejected']:.2f}元；申请=三态合计；逐单桥差合计0.00", "退款金额暴露售后痛点财务影响，三态不闭合会使报告无法审计", "附件02退款字段、附件05退款勾稽口径、交付物退款金额勾稽", f"金额容差±0.01；总勾稽差必须0.00；Decimal+ROUND_HALF_UP保留2位", "允许增加责任方或账龄分析，但不得改变申请/已退/待退/拒退三态定义", "把无效工单金额计入、漏拒退金额、使用浮点随意舍入或勾稽差非零——金额错误"],
    ["统计闭合、公式与报告可追溯性正确", "交付物须保留清洗、逐项映射、候选、聚类、渠道、SKU、退款和口径说明；所有汇总可由COUNTIFS/SUMIFS/明细复算；百分比0.000000%，缓存回读零误差", "季度复盘是知识治理证据，不只是结论文档；缺少可追溯链路就无法复核", "附件05统计闭合规则、交付物全部工作表", f"清洗闭合差0、聚类闭合差0、渠道/SKU闭合差0、金额差0.00；公式缓存覆盖率{pct6(D(cached)/D(formula_count))}、回读误差0", "允许增加图表或管理层摘要，但不得删除明细、公式、校验表或口径快照", "只给静态截图/文字结论、公式无缓存、附件数字与交付物不一致——不可追溯"],
    ["季度知识治理洞察与执行建议（加分项）", f"至少提出1条基于实算结果的治理建议，例如围绕夜间漏尿{FINAL_COUNT['I09']}张、直播赠品{FINAL_COUNT['I10']}张、退款{REFUND['requested']:.2f}元或N03归并判例制定知识库动作", "加分项考察把聚类复盘转化为知识库补全、培训和渠道协同动作的能力", "交付物复盘结论总览、渠道交叉统计、SKU关联分析", "建议必须引用具体簇、渠道、SKU、工单数、纯度或金额，不得为空泛表述", "允许提出其他等价建议，如先补夜用防漏知识、直播赠品权益SOP或换货差价FAQ", "只复述统计结果、无数据支撑，或建议绕过清洗/归并规则直接改知识库——不构成加分"],
]

spec = {
    "tid": TID, "s2": "客服知识与话术工作流", "s3": "提炼客户问题意图", "industry": "零售电商", "meta_hit": True,
    "skill_desc": skill_desc, "roles": roles, "ability_options": ability_options, "ability_pick": [0, 1, 2, 3, 4],
    "qualification": "8年客服知识运营、客户之声分析与工单质检经验，主导过季度意图聚类复盘和母婴品类知识库治理；熟悉无效工单清洗、重复/短文本/营销边界判定、新意图候选门槛、意图簇归并仲裁、渠道×意图交叉统计、意图-SKU关联分析和退款三态勾稽；能够把工单级证据转化为可审计、可复算、可执行的客服知识复盘报告。",
    "prompt": prompt,
    "attach_list": "附件01_季度复盘任务书与判定规则.xlsx；附件02_Q1客服工单原始明细.xlsx；附件03_意图词库与候选证据.xlsx；附件04_SKU与渠道维度.xlsx；附件05_退款与统计勾稽口径.xlsx（5份）",
    "long_attach1": "本题需要5份附件，因为季度意图复盘不是单表分类。附件01固化清洗、候选和归并阈值；附件02提供工单级原始明细、重复关系、证据状态和退款三态；附件03提供既有意图词库、候选定义、相似度和归并分歧仲裁输入；附件04提供SKU与渠道维度，支撑两类交叉统计；附件05提供退款桥接、统计闭合、百分比精度和边界判例核对口径。缺任一附件，清洗分母、候选处置、归并方向、交叉矩阵或金额勾稽均不能唯一复算。",
    "steps": steps,
    "golden": golden,
    "deliverable": "2026Q1客户问题意图聚类复盘报告.xlsx（deliverables/，9个工作表：复盘结论总览/工单清洗复算/候选工单逐项判定/新意图候选判定/聚类分布统计/渠道交叉统计/SKU关联分析/退款金额勾稽/口径说明与快照，真实公式含OOXML缓存）",
    "long_attach2": "交付物含9张工作表：总览汇总关键计数、边界和金额；清洗复算保留每张工单的六类无效原因、首要原因和退款桥差；逐项判定保留基础映射、候选归处、最终簇和边界备注；候选判定复算数量、纯度、客户、渠道、相似度和仲裁；聚类分布闭合有效工单；渠道与SKU两张矩阵支撑交叉复盘；退款表完成三态勾稽；说明表固化规则和簇目录。压缩会丢失边界判例、归并证据和审计链路。",
    "rubrics": rubrics,
    "online": False, "difficulty": "high", "position": "客服知识运营专员"
}
json.dump(spec, open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

ability_text = ability_options.replace("|||", "\\|\\|\\|") + " [5/5]"
cluster_line = "、".join(f"{cid}={FINAL_COUNT[cid]}张" for cid in CLUSTER_IDS)
task_md = f'''---
title: 提炼客户问题意图 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 提炼客户问题意图 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 客服知识与话术工作流 |
| 三级Skill | 提炼客户问题意图 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 2026年第一季度客服工单意图聚类复盘。任务链路为无效工单识别与清洗→既有意图映射→新意图候选判定→意图簇归并→意图分布×渠道交叉统计→意图-SKU关联分析→退款三态勾稽。

## 边界判例

- 重复进线：1440分钟恰压线无效，1441分钟保留。
- 短文本：标准化字数9无效，恰10字保留。
- 营销得分：0.90恰压线无效，0.89保留。
- 新意图：N02有效工单数恰为{CANDIDATE_MIN_TICKETS}，门槛含本数；N03数量和纯度压线但因相似度0.82及归并票占优并入I04。
- 聚类闭合：清洗前{RAW_TOTAL}张=有效{VALID_TOTAL}张+无效{INVALID_TOTAL}张；最终簇合计{sum(FINAL_COUNT.values())}张=有效工单数。

## meta 说明

`skill_desc`、`roles` 逐字采用权威 brief 的 P1 组二契约；`ability_options` 写剥掉旧 `[5/6]` 后缀的5项原文，`ability_pick=[0,1,2,3,4]`，构建器自动合成 `[5/5]`。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 工单：清洗前{RAW_TOTAL}张；有效{VALID_TOTAL}张；无效{INVALID_TOTAL}张；有效率{pct6(VALID_RATE)}。
- 无效原因：{invalid_summary}。
- 最终簇：{cluster_line}；合计{sum(FINAL_COUNT.values())}张。
- 候选：N01接受、N02接受、N03归并、N04拒绝；候选处置计数为接受{CANDIDATE_DISPOSITION_COUNT['接受为新意图']}、归并{CANDIDATE_DISPOSITION_COUNT['归并既有意图']}、拒绝{CANDIDATE_DISPOSITION_COUNT['证据不足拒绝']}。
- 渠道：{channel_summary}。
- 退款：申请{REFUND['requested']:.2f}元=已退{REFUND['paid']:.2f}+待退{REFUND['pending']:.2f}+拒退{REFUND['rejected']:.2f}；勾稽差0.00。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_季度复盘任务书与判定规则.xlsx、附件02_Q1客服工单原始明细.xlsx、附件03_意图词库与候选证据.xlsx、附件04_SKU与渠道维度.xlsx、附件05_退款与统计勾稽口径.xlsx
- `deliverables/`（1）：2026Q1客户问题意图聚类复盘报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 提炼客户问题意图 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 提炼客户问题意图

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 客服知识与话术工作流 |
| 三级Skill | 提炼客户问题意图 |
| 场景 | 2026Q1季度客服工单意图聚类复盘：清洗、候选判定、归并、渠道交叉、SKU关联、退款勾稽 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：客户问题意图聚类提炼、无效工单识别与清洗、新意图候选判定、意图分布与渠道交叉统计、意图-SKU关联分析。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 数据窗口：{MIN_TICKET_DATE.isoformat()}至{MAX_TICKET_DATE.isoformat()}，复盘季度为2026Q1。
- 清洗优先级：重复工单→测试/演练→短文本→营销/机器人→证据缺失→越界非售后。
- 候选门槛：有效工单≥{CANDIDATE_MIN_TICKETS}、核心纯度≥80.000000%、独立客户≥{CANDIDATE_MIN_USERS}、渠道覆盖≥{CANDIDATE_MIN_CHANNELS}；相似度≥0.80触发归并拦截。
- 最终簇必须互斥且穷尽有效工单；无效工单不得进入渠道、SKU或退款统计。
- 本题只提炼客户问题意图，不编写知识条目、不发布知识版本、不评价客服个人绩效。

## 与同波题目的实质区隔

本题是组二“提炼客户问题意图”，核心在季度复盘和聚类证据链；不是发布客服知识版本的准入/灰度/回滚，不是收集高频问题的月度去重环比，也不是编写具体知识条目。N02压线接受、N03压线但归并、N04样本不足、重复/字数/营销边界是本题特有判例。

## 关键数字（stats.json实算）

- 清洗：{RAW_TOTAL}张=有效{VALID_TOTAL}+无效{INVALID_TOTAL}，闭合差{CLOSURE_DIFFS['cleaning_count']}。
- 无效原因：{invalid_summary}。
- 聚类：{cluster_summary}；合计{sum(FINAL_COUNT.values())}张，闭合差{CLOSURE_DIFFS['cluster_count']}。
- 候选：{candidate_summary}。
- 渠道矩阵：{channel_summary}；矩阵闭合差{CLOSURE_DIFFS['channel_cross']}。
- SKU矩阵：闭合差{CLOSURE_DIFFS['sku_cross']}；重点组合{top_pair_text}。
- 退款：申请{REFUND['requested']:.2f}元、已退{REFUND['paid']:.2f}元、待退{REFUND['pending']:.2f}元、拒退{REFUND['rejected']:.2f}元；勾稽差{CLOSURE_DIFFS['refund_bridge']:.2f}。
- 边界：{BOUNDARY}。
- 公式：{formula_count}个；OOXML缓存{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_季度复盘任务书与判定规则.xlsx、附件02_Q1客服工单原始明细.xlsx、附件03_意图词库与候选证据.xlsx、附件04_SKU与渠道维度.xlsx、附件05_退款与统计勾稽口径.xlsx
- deliverables/：2026Q1客户问题意图聚类复盘报告.xlsx（{len(wb.sheetnames)}表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- attempt_input/：不创建

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
'''
doc_dir = os.path.join(ROOT, "docs", "tasks")
os.makedirs(doc_dir, exist_ok=True)
doc_path = os.path.join(doc_dir, f"{TID}.md")
open(doc_path, "w", encoding="utf-8").write(doc_md)

BANNED = ['朵' + '芽', 'Do' + 'oya', 'do' + 'oya', '乐' + '购' + '优' + '品']
def scan_forbidden():
    hits, paths = [], []
    for base, dirs, files in os.walk(PKG):
        dirs[:] = [d for d in dirs if d != '__pycache__']
        for fn in files:
            paths.append(os.path.join(base, fn))
    if os.path.exists(doc_path):
        paths.append(doc_path)
    for p in dict.fromkeys(paths):
        if p.endswith('.xlsx'):
            with zipfile.ZipFile(p) as z:
                text = '\n'.join(z.read(n).decode('utf-8', 'ignore') for n in z.namelist() if n.endswith('.xml'))
        else:
            text = open(p, encoding='utf-8', errors='ignore').read()
        for word in BANNED:
            if word in text:
                hits.append((os.path.relpath(p, PKG), word))
    return hits
brand_hits = scan_forbidden()
assert not brand_hits, brand_hits

stats = dict(stats_core)
stats.update({
    "tid": TID,
    "generated_date": TODAY,
    "quarter_start": QUARTER_START.isoformat(),
    "quarter_end": QUARTER_END.isoformat(),
    "rules": {
        "duplicate_invalid_minutes": DUP_INVALID_MINUTES,
        "text_min_chars": TEXT_MIN_CHARS,
        "robot_invalid_score": float(ROBOT_INVALID_SCORE),
        "candidate_min_tickets": CANDIDATE_MIN_TICKETS,
        "candidate_min_purity": float(CANDIDATE_MIN_PURITY),
        "candidate_min_users": CANDIDATE_MIN_USERS,
        "candidate_min_channels": CANDIDATE_MIN_CHANNELS,
        "merge_similarity_threshold": float(MERGE_SIMILARITY_THRESHOLD),
    },
    "row_summary": {
        r["ticket_id"]: dict(channel=r["channel"], sku=r["sku"], semantic=r["semantic"], candidate=r["candidate"],
                             invalid_reason=r["invalid_reason"], valid=r["valid"], final_cluster=r["final_cluster"],
                             boundary_note=r["boundary_note"], refund_requested=float(r["refund_requested"]))
        for r in ROWS
    },
    "closure_differences": {k: float(v) for k, v in CLOSURE_DIFFS.items()},
    "formula_count": formula_count,
    "formula_cached_count": cached,
    "formula_readback_errors": 0,
    "formula_semantics_max_error": formula_semantics_max_error,
    "formula_semantics_errors": 0,
    "deliverable_sheet_count": len(wb.sheetnames),
    "deliverable_sheets": wb.sheetnames,
    "percentage_precision": 6,
    "money_rounding": "Decimal+ROUND_HALF_UP, 2dp",
    "brand_scan_hits": brand_hits,
})
json.dump(stats, open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=2)
print(json.dumps({
    "formulas": formula_count,
    "cached": cached,
    "readback_errors": 0,
    "formula_semantics_errors": 0,
    "stats": "tmp/stats.json",
    "raw": RAW_TOTAL,
    "valid": VALID_TOTAL,
    "invalid": INVALID_TOTAL,
    "cluster_counts": stats["cluster_counts"],
    "refund_requested_total": stats["refund_requested_total"],
}, ensure_ascii=False))
