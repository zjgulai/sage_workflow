#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037393491660585 月度客服工单高频问题收集统计。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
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

TID = "7709037393491660585"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
PERIOD_START = date(2026, 11, 1)
PERIOD_END = date(2026, 11, 30)
BASELINE_MONTH = "2026-10"
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def pct6(x): return f"{(Decimal(str(x)) * Decimal('100')).quantize(Decimal('0.000001'), rounding=ROUND_HALF_UP)}%"
def safe_text(x):
    if isinstance(x, str) and x.startswith("="):
        return x[1:]
    return x

CHANNELS = ["天猫", "京东", "抖音", "微信小程序", "线下门店"]
CLUSTERS = [
    "漏尿与吸收不足",
    "皮肤刺激与红屁屁",
    "尺码不适与换码",
    "包装破损与脏污",
    "物流配送异常",
    "少发漏发与错发",
    "退款退货进度",
    "价保与优惠争议",
    "赠品积分未到账",
    "产品异味与批次疑问",
]
CURRENT_MATRIX = {
    "漏尿与吸收不足": [6, 4, 3, 2, 2],
    "皮肤刺激与红屁屁": [5, 4, 3, 2, 1],
    "尺码不适与换码": [4, 4, 3, 2, 1],
    "包装破损与脏污": [4, 2, 2, 2, 1],
    "物流配送异常": [3, 3, 2, 1, 1],
    "少发漏发与错发": [3, 2, 2, 1, 1],
    "退款退货进度": [3, 2, 1, 1, 1],
    "价保与优惠争议": [2, 2, 2, 1, 0],
    "赠品积分未到账": [1, 1, 2, 1, 1],
    "产品异味与批次疑问": [1, 1, 0, 2, 1],
}
BASELINE_MATRIX = {
    "漏尿与吸收不足": ("有效", [5, 4, 2, 2, 1]),
    "皮肤刺激与红屁屁": ("有效", [6, 4, 3, 2, 1]),
    "尺码不适与换码": ("有效", [4, 3, 2, 2, 1]),
    "包装破损与脏污": ("有效", [3, 2, 2, 1, 1]),
    "物流配送异常": ("有效", [4, 3, 2, 2, 1]),
    "少发漏发与错发": ("有效", [3, 2, 1, 1, 1]),
    "退款退货进度": ("有效", [4, 2, 2, 1, 1]),
    "价保与优惠争议": ("有效", [2, 1, 1, 1, 0]),
    "赠品积分未到账": ("缺失", [None, None, None, None, None]),
    "产品异味与批次疑问": ("有效", [0, 0, 0, 0, 0]),
}
ALIAS = {
    "漏尿与吸收不足": "漏尿/侧漏",
    "皮肤刺激与红屁屁": "红屁屁/皮疹",
    "尺码不适与换码": "换码/尺码不合",
    "包装破损与脏污": "包裹破损/内袋脏污",
    "物流配送异常": "物流延迟/签收异常",
    "少发漏发与错发": "漏发/错发",
    "退款退货进度": "退货退款进度",
    "价保与优惠争议": "价保/优惠券争议",
    "赠品积分未到账": "赠品/积分未到账",
    "产品异味与批次疑问": "异味/批次疑问",
}
MAPPING_ROWS = []
for cl in CLUSTERS:
    MAPPING_ROWS.append((cl, cl, "标准簇原名直接保留"))
    MAPPING_ROWS.append((ALIAS[cl], cl, "近义表述归并到标准簇"))
MAPPING_ROWS.extend([
    ("尺码/皮肤归因争议", "按归因证据判定", "特殊歧义簇；不得脱离归因证据直接归并"),
    ("漏尿/尺码归因争议", "按归因证据判定", "特殊歧义簇；不得脱离归因证据直接归并"),
    ("无效工单", "不纳入", "测试、内部、广告、空白或非售后工单不进入问题簇"),
])
CLUSTER_SET = set(CLUSTERS)
PRODUCTS = {
    "漏尿与吸收不足": ["纸尿裤", "拉拉裤"],
    "皮肤刺激与红屁屁": ["纸尿裤", "拉拉裤"],
    "尺码不适与换码": ["纸尿裤", "拉拉裤", "婴童服饰"],
    "包装破损与脏污": ["棉柔巾", "婴儿湿巾", "纸尿裤"],
    "物流配送异常": ["纸尿裤", "棉柔巾", "婴儿湿巾", "喂养用品"],
    "少发漏发与错发": ["纸尿裤", "棉柔巾", "婴儿湿巾", "喂养用品"],
    "退款退货进度": ["纸尿裤", "棉柔巾", "婴童服饰"],
    "价保与优惠争议": ["纸尿裤", "棉柔巾", "喂养用品"],
    "赠品积分未到账": ["纸尿裤", "棉柔巾", "婴童服饰"],
    "产品异味与批次疑问": ["婴儿湿巾", "棉柔巾"],
}
TEXTS = {
    "漏尿与吸收不足": [
        "夜里睡醒后背都湿了，纸尿裤吸收量好像不够，想问怎么处理",
        "宝宝侧睡时从腿围漏尿，已经按要求穿好还是会漏",
        "连续两晚尿液渗到睡袋，吸收层很快就像饱和了",
    ],
    "皮肤刺激与红屁屁": [
        "用了两片后屁屁发红，暂停后缓解，想确认是否和材质有关",
        "宝宝大腿内侧有红印并伴有小红点，担心纸尿裤刺激",
        "换尿布时发现皮肤泛红，宝宝哭闹明显，需要客服解释",
    ],
    "尺码不适与换码": [
        "L码腰围偏紧，宝宝肚子有勒痕，想换XL码",
        "按体重买M码但腿围偏松，想问是否需要换小一码",
        "尺码表和实际穿着不一致，希望确认换码流程",
    ],
    "包装破损与脏污": [
        "收到的棉柔巾外箱完好但内包装封口开裂，担心受潮",
        "纸尿裤内袋有脏污，不敢给宝宝用，要求换货",
        "湿巾盖子断裂，剩余部分没法密封保存",
    ],
    "物流配送异常": [
        "订单显示签收但没有收到包裹，快递电话也联系不上",
        "物流四天没有更新，宝宝急着用，想催派送",
        "包裹被放到驿站但没有取件码，客服能否帮忙核实",
    ],
    "少发漏发与错发": [
        "拍了六包只收到五包，少了一包纸尿裤",
        "订单里湿巾规格发错，收到的是便携装不是家庭装",
        "组合装里少了一包棉柔巾，仓库能否补发",
    ],
    "退款退货进度": [
        "退货已经签收三天，退款还没有到账，想问进度",
        "商家同意退货后系统一直显示待审核，不知道还要等多久",
        "快递单号已上传但退款状态没有变化，请帮忙催一下",
    ],
    "价保与优惠争议": [
        "下单后第二天直播间降价，申请价保被拒，想了解规则",
        "优惠券结算时没有抵扣，客服说订单不满足但页面没写清楚",
        "会员价和页面展示价不一致，想知道能否补差价",
    ],
    "赠品积分未到账": [
        "会员节下单满赠的浴巾没有随包裹收到，积分也没有到账",
        "活动页说返双倍积分，付款后积分明细没有记录",
        "订单满足满赠门槛但赠品清单为空，想确认补发时间",
    ],
    "产品异味与批次疑问": [
        "新拆开的湿巾有明显酸味，批次号是BN2610，想确认能否继续使用",
        "棉柔巾有类似油墨味，担心批次质量，需要解释",
        "同批次两包味道不一样，想查询质检批次记录",
    ],
}
MERGE_TEXT = {
    ("尺码/皮肤归因争议", "尺码摩擦"): "纸尿裤后腰勒得紧，宝宝皮肤被磨出红印，想换大一码",
    ("尺码/皮肤归因争议", "皮肤敏感"): "宝宝皮肤敏感，穿多久都红，尺码其实合适，想确认材质",
    ("漏尿/尺码归因争议", "尺码偏大"): "漏尿是在换大一号后出现的，裤腰围太松，想问是否换小",
    ("漏尿/尺码归因争议", "吸收不足"): "按尺码表穿仍漏尿，吸收层很快就饱和，担心吸收量不足",
}

# ---------- 工单原声数据生成 ---------
def mk_ticket(ticket_id, created, channel, customer, order, product, ticket_type, customer_type,
              text, initial, evidence, dispute, thread, tag):
    return dict(ticket_id=ticket_id, created=created, channel=channel, customer=customer, order=order,
                product=product, ticket_type=ticket_type, customer_type=customer_type, text=safe_text(text),
                initial=initial, evidence=evidence, dispute=dispute, thread=thread, tag=tag)

episodes = []
seq = 0
for cl in CLUSTERS:
    for ch_idx, ch in enumerate(CHANNELS):
        for _ in range(CURRENT_MATRIX[cl][ch_idx]):
            seq += 1
            day = 1 + ((seq * 7) % 24)
            created = date(2026, 11, day)
            product_pool = PRODUCTS[cl]
            initial = cl if seq % 2 else ALIAS[cl]
            template = TEXTS[cl][seq % len(TEXTS[cl])]
            episodes.append(dict(
                episode=f"E{seq:03d}", ticket_id=f"T-11-{seq:04d}", created=created, channel=ch,
                customer=f"C-{8000+seq}", order=f"O-{26000+seq}", product=product_pool[seq % len(product_pool)],
                text=template, initial=initial, evidence="无争议", dispute="无", thread=f"TH-{1000+seq}",
                tag="常规", cluster=cl,
            ))

# 归并分歧判例：最终簇不变，但初始标签必须先按归因证据归并。
merge_specs = [
    ("皮肤刺激与红屁屁", "尺码/皮肤归因争议", "皮肤敏感", "尺码vs皮肤", 4),
    ("尺码不适与换码", "尺码/皮肤归因争议", "尺码摩擦", "尺码vs皮肤", 3),
    ("漏尿与吸收不足", "漏尿/尺码归因争议", "吸收不足", "漏尿vs尺码", 3),
    ("尺码不适与换码", "漏尿/尺码归因争议", "尺码偏大", "漏尿vs尺码", 2),
]
for final_cl, initial, evidence, dispute, count in merge_specs:
    chosen = [e for e in episodes if e["cluster"] == final_cl and e["tag"] == "常规"][:count]
    assert len(chosen) == count
    for e in chosen:
        e["initial"] = initial
        e["evidence"] = evidence
        e["dispute"] = dispute
        e["tag"] = "归并分歧-" + dispute
        e["text"] = MERGE_TEXT[(initial, evidence)]

case_ids = defaultdict(list)
used_boundary = set()
def pick_regular(cluster, n):
    out = []
    for e in episodes:
        if e["cluster"] == cluster and e["tag"] == "常规" and e["ticket_id"] not in used_boundary:
            out.append(e)
            if len(out) == n:
                break
    assert len(out) == n, (cluster, n, len(out))
    for e in out:
        used_boundary.add(e["ticket_id"])
    return out

# 去重边界一：同客户、同订单、同问题簇，但间隔超过7天且系统为新线程，两个工单都计问题次。
new_thread_pair = pick_regular("漏尿与吸收不足", 2)
for i, e in enumerate(new_thread_pair):
    e["customer"] = "C-9001"
    e["order"] = "O-9001"
    e["thread"] = f"TH-9001-{i+1}"
    e["created"] = date(2026, 11, 5 if i == 0 else 14)
    e["tag"] = "去重边界-新线程"
    e["text"] = "同一订单换码后仍询问漏尿问题，上次会话已关闭超过七天，需要重新核实"
case_ids["新线程同问题"] = [e["ticket_id"] for e in new_thread_pair]

# 去重边界二：同客户、不同订单、同问题簇，线程独立，两个工单都计问题次。
diff_order_pair = pick_regular("尺码不适与换码", 2)
for i, e in enumerate(diff_order_pair):
    e["customer"] = "C-9002"
    e["order"] = f"O-910{i+1}"
    e["thread"] = f"TH-910{i+1}"
    e["created"] = date(2026, 11, 6 + i)
    e["tag"] = "去重边界-不同订单"
    e["text"] = "两个不同订单都遇到尺码不合，需要分别确认换码尺码"
case_ids["不同订单"] = [e["ticket_id"] for e in diff_order_pair]

# 去重边界三：同客户、同订单、不同问题簇，分别计数。
cross_cluster_pair = [pick_regular("物流配送异常", 1)[0], pick_regular("退款退货进度", 1)[0]]
for i, e in enumerate(cross_cluster_pair):
    e["customer"] = "C-9003"
    e["order"] = "O-9201"
    e["thread"] = f"TH-920{i+1}"
    e["created"] = date(2026, 11, 8 + i)
    e["tag"] = "去重边界-不同问题簇"
case_ids["不同问题簇"] = [e["ticket_id"] for e in cross_cluster_pair]

# 同线程重复触点：22条重复工单，不改变问题次。
dup_quota = {
    "漏尿与吸收不足": 3, "皮肤刺激与红屁屁": 3, "尺码不适与换码": 3,
    "包装破损与脏污": 2, "物流配送异常": 2, "少发漏发与错发": 2,
    "退款退货进度": 2, "价保与优惠争议": 2, "赠品积分未到账": 2, "产品异味与批次疑问": 1,
}
duplicate_rows = []
dup_seq = 0
for cl in CLUSTERS:
    candidates = [e for e in episodes if e["cluster"] == cl and not e["tag"].startswith("去重边界")]
    assert len(candidates) >= dup_quota[cl]
    for e in candidates[:dup_quota[cl]]:
        dup_seq += 1
        dup_date = e["created"] + timedelta(days=2 + (dup_seq % 3))
        if dup_date > PERIOD_END:
            dup_date = PERIOD_END
        ch2 = CHANNELS[(CHANNELS.index(e["channel"]) + 1) % len(CHANNELS)] if dup_seq % 4 == 0 else e["channel"]
        row = mk_ticket(
            f"T-11-D{dup_seq:03d}", dup_date, ch2, e["customer"], e["order"], e["product"], "售后咨询", "消费者",
            "补充追问：" + e["text"], e["initial"], e["evidence"], e["dispute"], e["thread"], "去重边界-同线程重复",
        )
        row["cluster"] = cl
        duplicate_rows.append(row)
        case_ids["同线程重复"].append(row["ticket_id"])

# 跨月接续：10月已计基期问题次，11月续问不再计当月问题次。
cross_rows = []
cross_specs = [
    ("物流配送异常", "天猫", date(2026, 10, 30), date(2026, 11, 2), "TH-XM-001"),
    ("退款退货进度", "京东", date(2026, 10, 31), date(2026, 11, 3), "TH-XM-002"),
    ("皮肤刺激与红屁屁", "抖音", date(2026, 10, 29), date(2026, 11, 4), "TH-XM-003"),
]
for idx, (cl, ch, pre_day, cur_day, th) in enumerate(cross_specs, 1):
    customer, order = f"C-930{idx}", f"O-930{idx}"
    base_text = TEXTS[cl][0]
    pre = mk_ticket(f"T-XM-{idx:02d}A", pre_day, ch, customer, order, PRODUCTS[cl][0], "售后咨询", "消费者",
                    base_text, cl, "无争议", "无", th, "去重边界-跨月首发")
    cur = mk_ticket(f"T-XM-{idx:02d}B", cur_day, ch, customer, order, PRODUCTS[cl][0], "售后咨询", "消费者",
                    "继续追问：" + base_text, cl, "无争议", "无", th, "去重边界-跨月接续")
    pre["cluster"] = cur["cluster"] = cl
    cross_rows.extend([pre, cur])
    case_ids["跨月接续"].append(cur["ticket_id"])

# 周期外真实工单：用于检验统计周期边界。
out_rows = []
out_specs = [
    ("T-OUT-01", date(2026, 10, 30), "天猫", "包装破损与脏污"),
    ("T-OUT-02", date(2026, 10, 31), "京东", "价保与优惠争议"),
    ("T-OUT-03", date(2026, 12, 1), "抖音", "物流配送异常"),
    ("T-OUT-04", date(2026, 12, 1), "微信小程序", "尺码不适与换码"),
]
for i, (tid, day, ch, cl) in enumerate(out_specs, 1):
    row = mk_ticket(tid, day, ch, f"C-94{i:02d}", f"O-94{i:02d}", PRODUCTS[cl][0], "售后咨询", "消费者",
                    TEXTS[cl][1], ALIAS[cl], "无争议", "无", f"TH-OUT-{i:02d}", "周期外真实工单")
    row["cluster"] = cl
    out_rows.append(row)

# 无效工单：测试、内部、空白/过短、广告、非售后业务。
invalid_specs = [
    ("T-INV-01", date(2026, 11, 2), "天猫", "测试", "内部员工", "测试工单勿处理"),
    ("T-INV-02", date(2026, 11, 5), "京东", "测试", "内部员工", "系统联调测试"),
    ("T-INV-03", date(2026, 11, 7), "抖音", "内部协作", "内部员工", "请客服知识库同事同步会场口径"),
    ("T-INV-04", date(2026, 11, 9), "微信小程序", "内部协作", "内部员工", "内部排班调整，无客户问题"),
    ("T-INV-05", date(2026, 11, 11), "天猫", "广告骚扰", "未知", "代运营推广服务，保证销量"),
    ("T-INV-06", date(2026, 11, 13), "京东", "广告骚扰", "未知", "刷好评渠道合作，请加联系方式"),
    ("T-INV-07", date(2026, 11, 15), "抖音", "售后咨询", "消费者", ""),
    ("T-INV-08", date(2026, 11, 17), "微信小程序", "售后咨询", "消费者", "嗯"),
    ("T-INV-09", date(2026, 11, 19), "线下门店", "非售后业务", "消费者", "供应商开票信息确认"),
    ("T-INV-10", date(2026, 11, 21), "天猫", "非售后业务", "消费者", "平台财务结算接口联调"),
    ("T-INV-11", date(2026, 11, 23), "京东", "测试", "内部员工", "大促前工单链路压测"),
    ("T-INV-12", date(2026, 11, 25), "线下门店", "内部协作", "内部员工", "门店培训签到提醒"),
]
invalid_rows = []
for i, (tid, day, ch, typ, ctype, text) in enumerate(invalid_specs, 1):
    row = mk_ticket(tid, day, ch, f"C-INV-{i:02d}", f"O-INV-{i:02d}", "全品类", typ, ctype,
                    text, "无效工单", "无", "无", f"TH-INV-{i:02d}", "无效边界-" + typ)
    row["cluster"] = "不纳入"
    invalid_rows.append(row)
    if i in (1, 7, 9):
        case_ids["无效边界"].append(tid)

episode_rows = []
for e in episodes:
    row = mk_ticket(e["ticket_id"], e["created"], e["channel"], e["customer"], e["order"], e["product"],
                    "售后咨询", "消费者", e["text"], e["initial"], e["evidence"], e["dispute"], e["thread"], e["tag"])
    row["cluster"] = e["cluster"]
    episode_rows.append(row)

TICKETS = episode_rows + duplicate_rows + cross_rows + out_rows + invalid_rows
TICKETS.sort(key=lambda x: (x["created"], x["ticket_id"]))

INVALID_PRIORITY = ["测试工单", "内部工单", "文本过短", "广告骚扰", "非售后业务", "周期外", "有效"]
def invalid_reason(t):
    if t["ticket_type"] == "测试":
        return "测试工单"
    if t["ticket_type"] == "内部协作" or t["customer_type"] == "内部员工":
        return "内部工单"
    if len(t["text"]) < 4:
        return "文本过短"
    if t["ticket_type"] == "广告骚扰":
        return "广告骚扰"
    if t["ticket_type"] == "非售后业务":
        return "非售后业务"
    if not (PERIOD_START <= t["created"] <= PERIOD_END):
        return "周期外"
    return "有效"

MAP_LOOKUP = {a: b for a, b, _n in MAPPING_ROWS}
def final_cluster(t, voice):
    if not voice:
        return "不纳入"
    if t["initial"] == "尺码/皮肤归因争议":
        return "尺码不适与换码" if t["evidence"] == "尺码摩擦" else "皮肤刺激与红屁屁"
    if t["initial"] == "漏尿/尺码归因争议":
        return "尺码不适与换码" if t["evidence"] == "尺码偏大" else "漏尿与吸收不足"
    return MAP_LOOKUP[t["initial"]]

thread_seen = Counter()
for t in TICKETS:
    t["text_len"] = len(t["text"])
    t["invalid_reason"] = invalid_reason(t)
    t["voice"] = 1 if t["invalid_reason"] in ("有效", "周期外") else 0
    t["in_period"] = 1 if PERIOD_START <= t["created"] <= PERIOD_END else 0
    t["valid"] = 1 if t["voice"] and t["in_period"] else 0
    t["final_cluster"] = final_cluster(t, bool(t["voice"]))
    if t["voice"]:
        thread_seen[t["thread"]] += 1
        t["thread_seq"] = thread_seen[t["thread"]]
    else:
        t["thread_seq"] = 0
    t["duplicate"] = 1 if t["valid"] and t["thread_seq"] > 1 else 0
    t["unique"] = 1 if t["valid"] and not t["duplicate"] else 0
    if not t["valid"]:
        t["note"] = t["invalid_reason"]
    elif t["duplicate"]:
        t["note"] = "重复/接续，不计问题次"
    else:
        t["note"] = "首次问题次，计入"

N = len(TICKETS)
ROW0, ROWEND = 4, 3 + N
VALID_TICKETS = [t for t in TICKETS if t["valid"]]
UNIQUE_TICKETS = [t for t in TICKETS if t["unique"]]
DUP_TICKETS = [t for t in TICKETS if t["duplicate"]]
INVALID_TICKETS = [t for t in TICKETS if t["invalid_reason"] not in ("有效", "周期外")]
PERIOD_OUT_TICKETS = [t for t in TICKETS if t["invalid_reason"] == "周期外"]
raw_count = len(TICKETS)
invalid_count = len(INVALID_TICKETS)
period_out_count = len(PERIOD_OUT_TICKETS)
valid_count = len(VALID_TICKETS)
duplicate_count = len(DUP_TICKETS)
unique_count = len(UNIQUE_TICKETS)
invalid_by_reason = Counter(t["invalid_reason"] for t in INVALID_TICKETS)
cluster_valid = Counter(t["final_cluster"] for t in VALID_TICKETS)
cluster_unique = Counter(t["final_cluster"] for t in UNIQUE_TICKETS)
cluster_duplicate = Counter(t["final_cluster"] for t in DUP_TICKETS)
cluster_channel_unique = {cl: Counter() for cl in CLUSTERS}
cluster_channel_valid = {cl: Counter() for cl in CLUSTERS}
channel_unique = Counter()
channel_valid = Counter()
channel_duplicate = Counter()
for t in VALID_TICKETS:
    cluster_channel_valid[t["final_cluster"]][t["channel"]] += 1
    channel_valid[t["channel"]] += 1
for t in UNIQUE_TICKETS:
    cluster_channel_unique[t["final_cluster"]][t["channel"]] += 1
    channel_unique[t["channel"]] += 1
for t in DUP_TICKETS:
    channel_duplicate[t["channel"]] += 1
merge_dispute_valid = sum(1 for t in VALID_TICKETS if t["dispute"] != "无")
merge_dispute_unique = sum(1 for t in UNIQUE_TICKETS if t["dispute"] != "无")
assert set(cluster_unique) == set(CLUSTERS)
assert {cl: sum(CURRENT_MATRIX[cl]) for cl in CLUSTERS} == dict(cluster_unique)
assert raw_count == invalid_count + period_out_count + valid_count
assert valid_count == duplicate_count + unique_count
assert sum(cluster_unique.values()) == unique_count
assert sum(channel_unique.values()) == unique_count

baseline_cluster_total = {}
baseline_channel_total = Counter()
for cl in CLUSTERS:
    status, vals = BASELINE_MATRIX[cl]
    nums = [v or 0 for v in vals]
    baseline_cluster_total[cl] = sum(nums)
    if status == "有效":
        for ch, v in zip(CHANNELS, nums):
            baseline_channel_total[ch] += v
baseline_missing_clusters = [cl for cl in CLUSTERS if BASELINE_MATRIX[cl][0] == "缺失"]
missing_cluster = baseline_missing_clusters[0]
baseline_total = sum(baseline_cluster_total[cl] for cl in CLUSTERS if BASELINE_MATRIX[cl][0] == "有效")
comparable_current = sum(cluster_unique[cl] for cl in CLUSTERS if BASELINE_MATRIX[cl][0] == "有效")
missing_current = unique_count - comparable_current
comparable_delta = comparable_current - baseline_total
comparable_growth = comparable_current / baseline_total - 1 if baseline_total else None
channel_comparable_current = {ch: channel_unique[ch] - cluster_channel_unique[missing_cluster][ch] for ch in CHANNELS}

cluster_compare = {}
for cl in CLUSTERS:
    status = BASELINE_MATRIX[cl][0]
    cur = cluster_unique[cl]
    base = baseline_cluster_total[cl]
    if status == "缺失":
        delta = None; growth = None; growth_label = "基线缺失"; decision = "基线缺失，不判升降"
    elif base == 0:
        delta = cur; growth = None; growth_label = "基线为零"; decision = "基线为零，按新增问题次观察"
    else:
        delta = cur - base; growth = cur / base - 1
        growth_label = growth
        decision = "上升" if growth > 0 else "下降" if growth < 0 else "持平"
    cluster_compare[cl] = dict(status=status, current=cur, baseline=base, delta=delta, growth=growth,
                               growth_label=growth_label, decision=decision)

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT = '0.00', '0.000000%', '#,##0'

def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    c = ws.cell(row, col)
    if isinstance(val, tuple) and isinstance(val[0], str) and val[0].startswith("="):
        c.value = val[0]
        key = (ws.title, f"{get_column_letter(col)}{row}")
        CACHE[key] = val[1]
        EXPECT[key] = val[1]
    else:
        c.value = safe_text(val)
    if fmt: c.number_format = fmt
    if bold: c.font = HF if fill else Font(bold=True)
    if fill: c.fill = fill
    c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    return c

def sheet_table(wb, name, title, headers, rows, widths=None, fmts=None, notes=None):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet": ws.title = name
    ws.cell(1, 1, title).font = TF
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1): put(ws, 3, j, h, bold=True, fill=HDR)
    ws.row_dimensions[3].height = 32
    for i, row in enumerate(rows, 4):
        for j, v in enumerate(row, 1): put(ws, i, j, v, fmt=(fmts or {}).get(j))
    if widths: autowidth(ws, widths)
    if notes:
        for k, n in enumerate(notes, 5 + len(rows)):
            ws.cell(k, 1, n).font = NF
            ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=len(headers))
    wrap_all(ws, 1)
    ws.freeze_panes = "A4"
    return ws

def save_cached(wb, path):
    wb.save(path)
    if not CACHE: return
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
    for (s, coord), v in CACHE.items(): byfile.setdefault(sm[s], {})[coord] = v
    for fn, vals in byfile.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") not in vals: continue
            v = vals[c.attrib["r"]]
            if isinstance(v, str): c.attrib["t"] = "str"
            else: c.attrib.pop("t", None)
            ve = c.find(f"{{{ns}}}v")
            if ve is None: ve = ET.SubElement(c, f"{{{ns}}}v")
            ve.text = str(v) if isinstance(v, str) else repr(float(v))
        files[fn] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, v in files.items(): z.writestr(n, v)
    CACHE.clear()

# ---------- independent formula semantics validator ----------
class XRange:
    def __init__(self, rows): self.rows = rows; self.flat = [v for row in rows for v in row]
def flatten(value):
    if isinstance(value, XRange): return list(value.flat)
    if isinstance(value, (list, tuple)):
        out = []
        for item in value: out.extend(flatten(item))
        return out
    return [value]
def xl_round(value, ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum, rounding=ROUND_HALF_UP))
def numeric_values(args):
    vals = []
    for v in flatten(args):
        if v in (None, ""): continue
        if isinstance(v, bool): vals.append(1.0 if v else 0.0)
        elif isinstance(v, (int, float)): vals.append(float(v))
    return vals
def criterion_match(value, criteria):
    if isinstance(criteria, str):
        for op in ("<>", ">=", "<=", ">", "<"):
            if criteria.startswith(op):
                raw = criteria[len(op):]
                try:
                    comp = float(raw)
                    val = float(value) if value not in (None, "") else 0.0
                except Exception:
                    comp = raw
                    val = value
                if op == "<>": return val != comp
                if op == ">=": return val >= comp
                if op == "<=": return val <= comp
                if op == ">": return val > comp
                if op == "<": return val < comp
        if criteria.startswith("=") and len(criteria) > 1:
            return value == criteria[1:]
    return value == criteria
def xcountif(rng, criteria): return sum(1 for value in flatten(rng) if criterion_match(value, criteria))
def xcountifs(*args):
    ranges = [flatten(x) for x in args[0::2]]; criteria = args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(values[i] == criterion if not isinstance(criterion, str) else criterion_match(values[i], criterion) for values, criterion in zip(ranges, criteria)))
def xsumif(rng, criteria, sumrng):
    values = flatten(rng); sums = flatten(sumrng)
    total = 0.0
    for value, s in zip(values, sums):
        if criterion_match(value, criteria) and isinstance(s, (int, float)): total += float(s)
    return total
def xsumifs(*args):
    sumrng = flatten(args[0]); ranges = [flatten(x) for x in args[1::2]]; criteria = args[2::2]
    total = 0.0
    for i in range(len(sumrng)):
        if all(values[i] == criterion if not isinstance(criterion, str) else criterion_match(values[i], criterion) for values, criterion in zip(ranges, criteria)):
            if isinstance(sumrng[i], (int, float)): total += float(sumrng[i])
    return total
def xvlookup(key, table, col_index, exact=False):
    for row in table.rows:
        if row and row[0] == key: return row[int(col_index) - 1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")
def excel_text(value):
    if value is None: return ""
    if isinstance(value, bool): return "TRUE" if value else "FALSE"
    if isinstance(value, (int, float)) and float(value).is_integer(): return str(int(value))
    return str(value)
def split_concat(expr):
    parts = []; depth = 0; in_string = False; start = 0; i = 0
    while i < len(expr):
        ch = expr[i]
        if ch == '"':
            if in_string and i + 1 < len(expr) and expr[i + 1] == '"': i += 2; continue
            in_string = not in_string
        elif not in_string:
            if ch == '(': depth += 1
            elif ch == ')': depth -= 1
            elif ch == '&' and depth == 0: parts.append(expr[start:i]); start = i + 1
        i += 1
    parts.append(expr[start:])
    return parts
def eval_excel_formula(formula, wb, cache, stack=(), current_sheet=None):
    expr = formula[1:].strip(); parts = split_concat(expr)
    if len(parts) > 1: return ''.join(excel_text(eval_excel_expr(part, wb, cache, stack, current_sheet)) for part in parts)
    return eval_excel_expr(expr, wb, cache, stack, current_sheet)
def eval_excel_expr(expr, wb, cache, stack=(), current_sheet=None):
    literals = []
    def hold(match): literals.append(match.group(0)); return f'__L{len(literals)-1}__'
    expr = re.sub(r'"(?:[^"]|"")*"', hold, expr)
    expr = expr.replace('_xlfn.STDEV.S', 'STDEV_S')
    pattern = r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet = match.group(1); first = (match.group(2) or match.group(4)).replace('$', ''); last = match.group(3) or match.group(5)
        if last: return f'CELL({sheet!r},{first!r},{last.replace("$", "")!r})'
        return f'CELL({sheet!r},{first!r})'
    expr = re.sub(pattern, ref, expr)
    expr = expr.replace('<>', '!=')
    expr = re.sub(r'(?<![<>!])=(?!=)', '==', expr)
    expr = re.sub(r'\bFALSE\b', 'False', expr); expr = re.sub(r'\bTRUE\b', 'True', expr)
    for i, literal in enumerate(literals): expr = expr.replace(f'__L{i}__', literal)
    def cell_value(sheet, address):
        sheet = sheet or current_sheet or wb.active.title; key = (sheet, address)
        if key in cache: return cache[key]
        raw = wb[sheet][address].value
        if isinstance(raw, str) and raw.startswith('='):
            if key in stack: raise ValueError('circular formula ' + repr(key))
            value = eval_excel_formula(raw, wb, cache, stack + (key,), sheet); cache[key] = value; return value
        if isinstance(raw, (date, datetime)): return float(to_excel(raw))
        return raw
    def cell(sheet, address, end=None):
        sheet = sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet, c.coordinate) for c in row] for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet, address)
    def stdev_s(*args):
        values = numeric_values(args); mean = sum(values) / len(values)
        return (sum((v - mean) ** 2 for v in values) / (len(values) - 1)) ** 0.5
    def xmax(*args):
        vals = numeric_values(args)
        return max(vals)
    def xmin(*args):
        vals = numeric_values(args)
        return min(vals)
    def xavg(*args):
        vals = numeric_values(args)
        return sum(vals) / len(vals)
    env = {
        'CELL': cell, 'IF': lambda condition, yes, no: yes if condition else no,
        'IFERROR': lambda value, fallback: value,
        'AND': lambda *args: all(flatten(args)), 'OR': lambda *args: any(flatten(args)),
        'ROUND': xl_round, 'SUM': lambda *args: sum(numeric_values(args)),
        'COUNTIF': xcountif, 'COUNTIFS': xcountifs, 'SUMIF': xsumif, 'SUMIFS': xsumifs,
        'COUNTA': lambda *args: sum(1 for v in flatten(args) if v not in (None, '')),
        'AVERAGE': xavg, 'MIN': xmin, 'MAX': xmax, 'STDEV_S': stdev_s,
        'ABS': abs, 'VLOOKUP': xvlookup, 'LEN': lambda value: len(excel_text(value)),
    }
    return eval(expr, {'__builtins__': {}}, env)
def validate_formula_semantics(wb):
    formulas = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws for c in row if c.data_type == 'f']
    expected_keys = {(s, coord) for (s, coord) in EXPECT}
    actual_keys = {(s, coord) for s, coord, _ in formulas}
    assert actual_keys == expected_keys, (sorted(actual_keys - expected_keys)[:5], sorted(expected_keys - actual_keys)[:5])
    cache = {}; errors = []; max_error = 0.0
    for sheet, coord, formula in formulas:
        got = eval_excel_formula(formula, wb, cache, current_sheet=sheet); expected = EXPECT[(sheet, coord)]
        if isinstance(got, str) or isinstance(expected, str):
            if got != expected: errors.append((sheet, coord, expected, got, formula))
            continue
        diff = abs(float(got) - float(expected)); max_error = max(max_error, diff)
        if diff > 1e-7: errors.append((sheet, coord, expected, got, formula))
    assert not errors, errors[:10]
    return max_error

# ---------- attachments ----------
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "收集任务书", f"{ENTITY} · 月度高频问题收集任务书", ["项目", "内容"], [
    ["统计主体", f"{COMPANY}（品牌：{ENTITY}）"],
    ["统计月份", "2026-11-01至2026-11-30"],
    ["环比基线", "2026-10月度去重后问题次"],
    ["对象范围", "客服系统导出的全量工单原声，含周期外与无效样本用于边界复核"],
    ["输出", "月度高频问题收集统计报告.xlsx"],
    ["任务边界", "工单原声高频问题收集统计；不做新意图候选判定"],
    ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"],
], [24, 110])
sheet_table(wb, "清洗规则", f"{ENTITY} · 无效工单识别与清洗规则", ["顺序", "剔除类型", "执行口径", "处理后状态"], [
    [1, "测试工单", "工单类型为测试，或文本明确为链路/压测", "剔除，不作为客户原声"],
    [2, "内部工单", "工单类型为内部协作或客户类型为内部员工", "剔除，不作为客户原声"],
    [3, "文本过短", "原文长度少于4个字符，无法识别问题", "剔除，不作为客户原声"],
    [4, "广告骚扰", "推广、代运营、刷好评等非客户求助", "剔除，不作为客户原声"],
    [5, "非售后业务", "供应商、开票、接口联调等非客服售后问题", "剔除，不作为客户原声"],
    [6, "周期外", "真实客户原声但创建日期不在统计月内", "不计当月有效工单；可用于跨月接续识别"],
    [7, "有效", "非无效且在统计月内", "进入归并与去重统计"],
], [10, 18, 84, 34])
sheet_table(wb, "去重与环比口径", f"{ENTITY} · 去重、归并与环比口径", ["主题", "口径", "边界处理"], [
    ["统计单位", "去重后问题次=同一会话线程在统计月内首次计入一次", "重复追问、跨渠道补充和同线程续问不重复计数"],
    ["跨月接续", "同线程已在基期出现，当月续问记为重复/接续", "不把基期问题次重复计入当月"],
    ["新线程", "同客户同订单同问题，但前次会话关闭或间隔超过7天形成新线程", "按新问题次计入"],
    ["订单边界", "同客户不同订单，即使用户描述相似", "分别计入"],
    ["问题簇边界", "同客户同订单但问题簇不同", "分别计入"],
    ["归并分歧", "先按主诉求和归因证据归并，再执行线程去重", "尺码vs皮肤、漏尿vs尺码必须保留判例"],
    ["环比基线", "基线状态为有效才计算升降；基线为0不计算倍率", "基线缺失只列示当月问题次，不判升降，不做新意图候选判定"],
], [20, 84, 72])
wb.save(os.path.join(ATT, "附件01_高频问题收集任务书与统计口径.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
att2_headers = ["工单ID", "创建日期", "渠道", "客户ID", "订单ID", "产品线", "工单类型", "客户类型", "问题原文", "初始问题簇", "归因证据", "归并分歧对", "会话线程ID", "判例标签"]
sheet_table(wb, "工单原声明细", f"{ENTITY} · 客服工单原声导出明细", att2_headers,
    [[t["ticket_id"], t["created"], t["channel"], t["customer"], t["order"], t["product"], t["ticket_type"], t["customer_type"], t["text"], t["initial"], t["evidence"], t["dispute"], t["thread"], t["tag"]] for t in TICKETS],
    [14, 13, 12, 12, 12, 12, 12, 12, 76, 22, 14, 18, 14, 24], {2: "yyyy-mm-dd"},
    ["本附件只提供原始工单、系统线程和标注证据，不提供清洗结论、归并结果、去重结果或统计数字。"])
sheet_table(wb, "字段说明", f"{ENTITY} · 工单字段说明", ["字段", "说明"], [
    ["创建日期", "客服系统工单创建日期；统计月边界按自然日判断"],
    ["初始问题簇", "一线客服或路由系统给出的初始标签，可能是近义表述或歧义标签"],
    ["归因证据", "歧义判例中的显式归因，如归因于尺码摩擦、皮肤敏感、尺码偏大或吸收不足"],
    ["会话线程ID", "客服系统按客户、订单和问题会话生成的线程标识；重复追问进入同一线程"],
    ["判例标签", "用于审计边界样本来源，不代表最终统计结论"],
], [22, 112])
wb.save(os.path.join(ATT, "附件02_客服工单原声明细.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "问题簇映射", f"{ENTITY} · 问题簇映射表", ["初始问题簇", "归并后问题簇", "映射说明"],
    [list(x) for x in MAPPING_ROWS], [28, 28, 72], notes=["特殊歧义簇不得只按标签字面归并，必须结合归因证据。"])
sheet_table(wb, "归并优先级", f"{ENTITY} · 问题簇归并判定优先级", ["优先级", "规则", "边界判例"], [
    [1, "无效或周期外工单先清洗；清洗后再做问题簇归并", "周期外真实工单可保留最终簇用于跨月接续识别"],
    [2, "存在归因证据时，按主诉求归因归并", "尺码摩擦导致的红印归尺码不适；皮肤敏感导致的泛红归皮肤刺激"],
    [3, "漏尿与尺码同时出现时，先判断是否为尺码不合造成", "尺码偏大导致漏尿归尺码；按尺码表穿着仍漏尿归漏尿与吸收"],
    [4, "单工单只进入一个最终问题簇", "不为追求覆盖率把一个工单重复拆入多个问题簇"],
    [5, "归并后再按会话线程去重", "同线程重复追问即使更换渠道也不重复计问题次"],
], [10, 80, 76])
sheet_table(wb, "标准簇定义", f"{ENTITY} · 标准问题簇定义", ["最终问题簇", "定义", "非本簇边界"], [[
    cl, {
        "漏尿与吸收不足": "吸收速度、吸收量或防漏表现不足的工单原声",
        "皮肤刺激与红屁屁": "皮肤泛红、红疹、刺激或材质敏感相关原声",
        "尺码不适与换码": "尺码偏大偏小、勒痕、穿着不合或换码咨询",
        "包装破损与脏污": "内包装封口、脏污、破损、密封保存问题",
        "物流配送异常": "延迟、签收异常、驿站、派送或物流轨迹问题",
        "少发漏发与错发": "件数缺失、规格错误、组合装漏发错发",
        "退款退货进度": "退货审核、退款到账、退货进度查询",
        "价保与优惠争议": "价保、优惠券、会员价、补差价争议",
        "赠品积分未到账": "满赠、赠品、积分返还和会员权益未到账",
        "产品异味与批次疑问": "异味、批次号、质检记录和继续使用安全性疑问",
    }[cl],
    "不得因出现次生症状就直接换簇；必须看主诉求归因" if cl in ("皮肤刺激与红屁屁", "尺码不适与换码", "漏尿与吸收不足") else "按标准定义归并"
] for cl in CLUSTERS], [24, 76, 66])
wb.save(os.path.join(ATT, "附件03_问题簇映射与归并判例.xlsx"))

thread_rows = []
thread_first = {}
for t in TICKETS:
    thread_first.setdefault(t["thread"], t)
for th, t in sorted(thread_first.items()):
    linked = sum(1 for x in TICKETS if x["thread"] == th)
    link_reason = "同客户同订单问题会话续问" if linked > 1 else "单触点会话"
    thread_rows.append([th, t["customer"], t["order"], t["channel"], t["created"], link_reason, "单触点会话" if linked == 1 else "多触点会话"])
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "会话线程台账", f"{ENTITY} · 客服会话线程台账", ["会话线程ID", "客户ID", "订单ID", "首发渠道", "首发日期", "线程链接依据", "线程状态"],
    thread_rows, [16, 14, 14, 12, 14, 58, 20], {5: "yyyy-mm-dd"},
    ["线程台账只提供系统链接证据，不直接给出当月重复、接续或去重后问题次结论。"])
sheet_table(wb, "渠道对照", f"{ENTITY} · 渠道对照与统计顺序", ["渠道", "渠道类型", "统计口径"], [
    ["天猫", "货架电商", "按首次计入问题次的工单渠道归属"],
    ["京东", "货架电商", "按首次计入问题次的工单渠道归属"],
    ["抖音", "内容电商", "按首次计入问题次的工单渠道归属"],
    ["微信小程序", "私域小程序", "按首次计入问题次的工单渠道归属"],
    ["线下门店", "门店服务", "按首次计入问题次的工单渠道归属"],
], [18, 20, 84])
sheet_table(wb, "去重边界说明", f"{ENTITY} · 去重口径边界说明", ["边界", "计入口径"], [
    ["同线程重复追问", "只保留统计月内首次客户原声为问题次，后续为重复/接续"],
    ["跨渠道补充", "只要仍是同一线程，不因渠道变化重复计数"],
    ["跨月接续", "基期已出现的问题次，当月续问不重复计数"],
    ["新线程", "前次会话关闭或间隔超过7天形成新会话线程时，作为新问题次"],
    ["不同订单/不同问题簇", "不因客户相同而合并"],
], [30, 104])
wb.save(os.path.join(ATT, "附件04_渠道与会话线程台账.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
base_rows = []
for cl in CLUSTERS:
    status, vals = BASELINE_MATRIX[cl]
    base_rows.append([cl, status] + vals + [None if status == "缺失" else sum(v or 0 for v in vals)])
sheet_table(wb, "基线簇渠道明细", f"{ENTITY} · 2026-10去重后问题次基线", ["最终问题簇", "基线状态"] + CHANNELS + ["合计"],
    base_rows, [26, 12, 10, 10, 10, 12, 12, 12], {3: INT, 4: INT, 5: INT, 6: INT, 7: INT, 8: INT},
    ["基线状态缺失表示上月无可用同口径基线；空白单元格不得当作0参与可比总量。"])
sheet_table(wb, "基线处理规则", f"{ENTITY} · 环比基线处理规则", ["情形", "处理"], [
    ["基线有效且大于0", "计算增减量与环比增长率"],
    ["基线有效且等于0", "只列示增减量，标记基线为零，不计算倍率"],
    ["基线缺失", "只列示当月问题次，标记基线缺失；不判升降、不补0、不做新意图候选判定"],
    ["可比总量", "只汇总基线状态为有效的问题簇；当月可比口径同步剔除基线缺失簇"],
], [30, 104])
sheet_table(wb, "渠道基线校验", f"{ENTITY} · 渠道基线来源说明", ["渠道", "基线来源", "注意"], [[
    ch, "2026-10客服知识运营月度台账", "渠道基线仅用于可比口径；缺失簇的渠道空白不得补0"
] for ch in CHANNELS], [18, 58, 76])
wb.save(os.path.join(ATT, "附件05_环比基线与渠道对照表.xlsx"))

# ---------- deliverable ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "统计结论总览"
ws.cell(1, 1, f"{ENTITY} · 2026年11月客服工单高频问题收集统计报告").font = TF; ws.merge_cells("A1:F1")
for row, label, val, fmt in [
    (3, "统计月起点", PERIOD_START, "yyyy-mm-dd"), (4, "统计月终点", PERIOD_END, "yyyy-mm-dd"),
    (5, "环比基线月份", BASELINE_MONTH, None), (6, "去重单位", "同会话线程首次计入；跨月接续不重复计入", None),
    (7, "品牌主体", f"{ENTITY} / {COMPANY}", None), (8, "任务边界", "工单原声高频问题收集统计；不做新意图候选判定", None),
]:
    put(ws, row, 1, label, bold=True); put(ws, row, 2, val, fmt=fmt)
for j, h in enumerate(["指标", "数值", "复算依据"], 1): put(ws, 11, j, h, bold=True, fill=HDR)
invalid_formula = "+".join([f'COUNTIF(\'工单清洗明细\'!$P$4:$P${ROWEND},"{x}")' for x in INVALID_PRIORITY[:-2]])
overview = [
    ["原始导出工单", (f"=COUNTA('工单清洗明细'!$A$4:$A${ROWEND})", raw_count), "附件02全量导出"],
    ["无效/清洗剔除", ("=" + invalid_formula, invalid_count), "测试/内部/文本过短/广告/非售后"],
    ["周期外真实工单", (f'=COUNTIF(\'工单清洗明细\'!$P$4:$P${ROWEND},"周期外")', period_out_count), "不计当月但用于跨月接续"],
    ["当月有效工单", (f"=SUM('工单清洗明细'!$S$4:$S${ROWEND})", valid_count), "清洗后且在统计月内"],
    ["重复/接续工单", (f"=SUM('工单清洗明细'!$V$4:$V${ROWEND})", duplicate_count), "同线程后续或跨月接续"],
    ["去重后问题次", (f"=SUM('工单清洗明细'!$W$4:$W${ROWEND})", unique_count), "高频问题统计主单位"],
    ["归并分歧工单", (f'=COUNTIFS(\'工单清洗明细\'!$S$4:$S${ROWEND},1,\'工单清洗明细\'!$L$4:$L${ROWEND},"<>无")', merge_dispute_valid), "尺码vs皮肤、漏尿vs尺码"],
    ["归并分歧问题次", (f'=COUNTIFS(\'工单清洗明细\'!$W$4:$W${ROWEND},1,\'工单清洗明细\'!$L$4:$L${ROWEND},"<>无")', merge_dispute_unique), "按最终问题簇去重后"],
    ["涉及问题簇数", ("=COUNTA('问题簇归并判定'!$A$33:$A$42)", len(CLUSTERS)), "标准问题簇"],
    ["覆盖渠道数", ("=COUNTA('渠道问题交叉'!$B$3:$F$3)", len(CHANNELS)), "渠道交叉列"],
    ["基线缺失簇数", ("=COUNTIF('环比基线对比'!$C$4:$C$13,\"缺失\")", len(baseline_missing_clusters)), "缺失不补0"],
    ["可比当月问题次", (f'=COUNTIFS(\'工单清洗明细\'!$W$4:$W${ROWEND},1,\'工单清洗明细\'!$T$4:$T${ROWEND},"<>{missing_cluster}")', comparable_current), "剔除基线缺失簇"],
    ["可比上月问题次", ("=SUMIF('环比基线对比'!$C$4:$C$13,\"有效\",'环比基线对比'!$D$4:$D$13)", baseline_total), "只含基线有效簇"],
    ["可比增减量", ("=B23-B24", comparable_delta), "当月可比-上月可比"],
    ["可比环比增长率", ("=IF(B24>0,B23/MAX(B24,1)-1,\"不适用\")", comparable_growth), "百分比6位小数"],
]
for i, row in enumerate(overview, 12):
    for j, v in enumerate(row, 1):
        fmt = PCT6 if i == 26 and j == 2 else INT if j == 2 and isinstance(row[1], tuple) and not isinstance(row[1][1], str) else None
        put(ws, i, j, v, fmt=fmt)
notes = [
    f"高频前三问题簇：" + "、".join(f"{cl}{cluster_unique[cl]}次" for cl in CLUSTERS[:3]),
    f"渠道问题次最高为{CHANNELS[0]}{channel_unique[CHANNELS[0]]}次；最低为{CHANNELS[-1]}{channel_unique[CHANNELS[-1]]}次。",
    f"{missing_cluster}基线缺失，当月{cluster_unique[missing_cluster]}次只列示不判升降；产品异味与批次疑问基线为0，当月{cluster_unique['产品异味与批次疑问']}次按新增观察。",
    "本题只统计工单原声高频问题，不输出新意图候选、意图-SKU关联或T4式意图提炼结论。",
]
for r, note in enumerate(notes, 30):
    put(ws, r, 1, note); ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
autowidth(ws, [28, 32, 72]); wrap_all(ws, 1)

# Cleaning detail sheet
ws = wb.create_sheet("工单清洗明细")
headers = ["工单ID", "创建日期", "渠道", "客户ID", "订单ID", "产品线", "工单类型", "客户类型", "问题原文", "初始问题簇", "归因证据", "归并分歧对", "会话线程ID", "判例标签", "文本长度", "清洗结论", "客户原声标记", "周期内标记", "统计有效工单", "最终问题簇", "线程原声序号", "重复/接续标记", "问题次标记", "执行说明"]
ws.cell(1, 1, f"{ENTITY} · 工单清洗、归并与去重逐行明细").font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for j, h in enumerate(headers, 1): put(ws, 3, j, h, bold=True, fill=HDR)
map_end = 4 + len(MAPPING_ROWS)
for idx, t in enumerate(TICKETS):
    row = ROW0 + idx
    vals = [
        t["ticket_id"], t["created"], t["channel"], t["customer"], t["order"], t["product"], t["ticket_type"], t["customer_type"], t["text"], t["initial"], t["evidence"], t["dispute"], t["thread"], t["tag"],
        (f"=LEN(I{row})", t["text_len"]),
        (f'=IF(G{row}="测试","测试工单",IF(OR(G{row}="内部协作",H{row}="内部员工"),"内部工单",IF(O{row}<4,"文本过短",IF(G{row}="广告骚扰","广告骚扰",IF(G{row}="非售后业务","非售后业务",IF(OR(B{row}<\'统计结论总览\'!$B$3,B{row}>\'统计结论总览\'!$B$4),"周期外","有效"))))))', t["invalid_reason"]),
        (f'=IF(OR(P{row}="有效",P{row}="周期外"),1,0)', t["voice"]),
        (f'=IF(AND(B{row}>=\'统计结论总览\'!$B$3,B{row}<=\'统计结论总览\'!$B$4),1,0)', t["in_period"]),
        (f'=IF(AND(Q{row}=1,R{row}=1),1,0)', t["valid"]),
        (f'=IF(Q{row}=0,"不纳入",IF(J{row}="尺码/皮肤归因争议",IF(K{row}="尺码摩擦","尺码不适与换码","皮肤刺激与红屁屁"),IF(J{row}="漏尿/尺码归因争议",IF(K{row}="尺码偏大","尺码不适与换码","漏尿与吸收不足"),IFERROR(VLOOKUP(J{row},\'问题簇归并判定\'!$A$5:$B${map_end},2,FALSE),"未映射"))))', t["final_cluster"]),
        (f'=IF(Q{row}=0,0,COUNTIFS($M$4:$M{row},"{t["thread"]}",$Q$4:$Q{row},1))', t["thread_seq"]),
        (f'=IF(S{row}=0,0,IF(U{row}>1,1,0))', t["duplicate"]),
        (f'=IF(AND(S{row}=1,V{row}=0),1,0)', t["unique"]),
        (f'=IF(S{row}=0,P{row},IF(V{row}=1,"重复/接续，不计问题次","首次问题次，计入"))', t["note"]),
    ]
    fmts = {2: "yyyy-mm-dd", 15: INT, 17: INT, 18: INT, 19: INT, 21: INT, 22: INT, 23: INT}
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=fmts.get(j))
autowidth(ws, [14, 13, 12, 12, 12, 12, 12, 12, 70, 24, 14, 18, 14, 24, 10, 14, 12, 10, 12, 24, 12, 12, 10, 24]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# Cluster merge and statistics
ws = wb.create_sheet("问题簇归并判定")
ws.cell(1, 1, f"{ENTITY} · 问题簇归并判定与高频统计").font = TF; ws.merge_cells("A1:H1")
put(ws, 3, 1, "映射表（特殊歧义簇按归因证据优先）", bold=True); ws.merge_cells("A3:C3")
for j, h in enumerate(["初始问题簇", "归并后问题簇", "映射说明"], 1): put(ws, 4, j, h, bold=True, fill=HDR)
for row, vals in enumerate(MAPPING_ROWS, 5):
    for j, v in enumerate(vals, 1): put(ws, row, j, v)
# 数据行固定为33-42，供总览、交叉表和口径闭合公式稳定引用。
stats_head_row = 33
put(ws, stats_head_row - 2, 1, "最终问题簇统计", bold=True); ws.merge_cells(start_row=stats_head_row - 2, start_column=1, end_row=stats_head_row - 2, end_column=8)
for j, h in enumerate(["最终问题簇", "有效工单量", "去重后问题次", "重复/接续工单", "问题次占比", "归并分歧工单", "高频顺位", "统计说明"], 1): put(ws, stats_head_row - 1, j, h, bold=True, fill=HDR)
cluster_rows = {}
for i, cl in enumerate(CLUSTERS):
    row = stats_head_row + i
    cluster_rows[cl] = row
    vals = [
        cl,
        (f'=COUNTIFS(\'工单清洗明细\'!$T$4:$T${ROWEND},\"{cl}\",\'工单清洗明细\'!$S$4:$S${ROWEND},1)', cluster_valid[cl]),
        (f'=COUNTIFS(\'工单清洗明细\'!$T$4:$T${ROWEND},\"{cl}\",\'工单清洗明细\'!$W$4:$W${ROWEND},1)', cluster_unique[cl]),
        (f'=B{row}-C{row}', cluster_duplicate[cl]),
        (f"=C{row}/'统计结论总览'!$B$17", cluster_unique[cl] / unique_count),
        (f'=COUNTIFS(\'工单清洗明细\'!$T$4:$T${ROWEND},"{cl}",\'工单清洗明细\'!$S$4:$S${ROWEND},1,\'工单清洗明细\'!$L$4:$L${ROWEND},"<>无")', sum(1 for t in VALID_TICKETS if t["final_cluster"] == cl and t["dispute"] != "无")),
        i + 1,
        "按去重后问题次降序排列" if i == 0 else "标准问题簇",
    ]
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=PCT6 if j == 5 else INT if j in (2, 3, 4, 6, 7) else None)
total_row = stats_head_row + len(CLUSTERS) + 1
put(ws, total_row, 1, "合计", bold=True)
for col, val in [(2, valid_count), (3, unique_count), (4, duplicate_count)]:
    L = get_column_letter(col)
    put(ws, total_row, col, (f"=SUM({L}{stats_head_row}:{L}{stats_head_row+len(CLUSTERS)-1})", val), fmt=INT, bold=True)
put(ws, total_row, 5, (f"=SUM(E{stats_head_row}:E{stats_head_row+len(CLUSTERS)-1})", 1.0), fmt=PCT6, bold=True)
closure_row = total_row + 3
for j, h in enumerate(["校验项", "左侧值", "右侧值", "差异", "结果", "说明"], 1): put(ws, closure_row, j, h, bold=True, fill=HDR)
cluster_checks = [
    ("有效工单闭合", f"=B{total_row}", valid_count, "='统计结论总览'!B15", valid_count, "有效工单=逐簇有效工单合计"),
    ("问题次闭合", f"=C{total_row}", unique_count, "='统计结论总览'!B17", unique_count, "问题次=逐簇问题次合计"),
    ("重复接续闭合", f"=D{total_row}", duplicate_count, "='统计结论总览'!B16", duplicate_count, "重复/接续=有效-问题次"),
]
for row, (name, lf, lv, rf, rv, note) in enumerate(cluster_checks, closure_row + 1):
    put(ws, row, 1, name); put(ws, row, 2, (lf, lv), fmt=INT); put(ws, row, 3, (rf, rv), fmt=INT)
    put(ws, row, 4, (f"=ROUND(B{row}-C{row},2)", 0), fmt=INT); put(ws, row, 5, (f'=IF(ABS(D{row})<0.005,"通过","失败")', "通过")); put(ws, row, 6, note)
ratio_values = [cluster_unique[cl] / unique_count for cl in CLUSTERS]
ratio_mean = sum(ratio_values) / len(ratio_values)
ratio_stdev = (sum((x - ratio_mean) ** 2 for x in ratio_values) / (len(ratio_values) - 1)) ** 0.5
put(ws, closure_row + 6, 1, "问题次占比样本标准差", bold=True)
put(ws, closure_row + 6, 2, (f"=_xlfn.STDEV.S(E{stats_head_row}:E{stats_head_row+len(CLUSTERS)-1})", ratio_stdev), fmt=PCT6)
autowidth(ws, [28, 14, 14, 14, 14, 14, 10, 58]); wrap_all(ws, 1)

# Dedupe execution sheet
ws = wb.create_sheet("去重口径执行")
ws.cell(1, 1, f"{ENTITY} · 无效清洗与去重口径执行").font = TF; ws.merge_cells("A1:H1")
for j, h in enumerate(["指标", "数值", "复算公式/说明"], 1): put(ws, 3, j, h, bold=True, fill=HDR)
metrics = [
    ("原始导出工单", f"=COUNTA('工单清洗明细'!$A$4:$A${ROWEND})", raw_count, "全量导出口径"),
    ("当月有效工单", f"=SUM('工单清洗明细'!$S$4:$S${ROWEND})", valid_count, "真实客户原声且在统计月内"),
    ("重复/接续工单", f"=SUM('工单清洗明细'!$V$4:$V${ROWEND})", duplicate_count, "线程原声序号大于1"),
    ("去重后问题次", f"=SUM('工单清洗明细'!$W$4:$W${ROWEND})", unique_count, "统计月内首次问题次"),
    ("有效工单闭合", "=B5-B6", valid_count - duplicate_count, "有效-重复/接续"),
    ("问题次闭合校验", "=IF(B8=B7,\"通过\",\"失败\")", "通过", "有效-重复/接续=问题次"),
]
for row, (name, formula, expected, note) in enumerate(metrics, 4):
    put(ws, row, 1, name); put(ws, row, 2, (formula, expected), fmt=INT if isinstance(expected, (int, float)) else None); put(ws, row, 3, note)
put(ws, 12, 1, "无效工单分类", bold=True); ws.merge_cells("A12:D12")
for j, h in enumerate(["清洗结论", "工单数", "占比", "处理"], 1): put(ws, 13, j, h, bold=True, fill=HDR)
invalid_actions = {"测试工单": "剔除", "内部工单": "剔除", "文本过短": "剔除", "广告骚扰": "剔除", "非售后业务": "剔除"}
for row, reason in enumerate(INVALID_PRIORITY[:-2], 14):
    cnt = invalid_by_reason[reason]
    vals = [reason, (f'=COUNTIF(\'工单清洗明细\'!$P$4:$P${ROWEND},\"{reason}\")', cnt), (f"=B{row}/'统计结论总览'!$B$12", cnt / raw_count), invalid_actions[reason]]
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=PCT6 if j == 3 else INT if j == 2 else None)
put(ws, 19, 1, "周期外真实工单"); put(ws, 19, 2, (f'=COUNTIF(\'工单清洗明细\'!$P$4:$P${ROWEND},"周期外")', period_out_count), fmt=INT); put(ws, 19, 3, (f"=B19/'统计结论总览'!$B$12", period_out_count / raw_count), fmt=PCT6); put(ws, 19, 4, "不计当月，保留跨月接续证据")
put(ws, 22, 1, "判例复核索引", bold=True); ws.merge_cells("A22:H22")
for j, h in enumerate(["边界判例", "对象", "实际值1", "实际值2", "期望", "复核", "口径说明", "证据位置"], 1): put(ws, 23, j, h, bold=True, fill=HDR)
case_rows = []
def vref(tid, col):
    return f'VLOOKUP("{tid}",\'工单清洗明细\'!$A$4:$X${ROWEND},{col},FALSE)'
for tid in case_ids["新线程同问题"]:
    case_rows.append(("去重边界-新线程", tid, (f"=IFERROR({vref(tid,23)},0)", 1), (f"=IFERROR({vref(tid,22)},0)", 0), "计问题次", (f'=IF(C{len(case_rows)+24}=1,"通过","失败")', "通过"), "新线程不随旧线程去重", "工单清洗明细W列"))
for tid in case_ids["同线程重复"][:2]:
    case_rows.append(("去重边界-同线程重复", tid, (f"=IFERROR({vref(tid,22)},0)", 1), (f"=IFERROR({vref(tid,23)},0)", 0), "重复/接续", (f'=IF(AND(C{len(case_rows)+24}=1,D{len(case_rows)+24}=0),"通过","失败")', "通过"), "同线程后续触点不计问题次", "工单清洗明细V/W列"))
for tid in case_ids["跨月接续"]:
    case_rows.append(("去重边界-跨月接续", tid, (f"=IFERROR({vref(tid,21)},1)", 2), (f"=IFERROR({vref(tid,23)},1)", 0), "跨月接续不计", (f'=IF(AND(C{len(case_rows)+24}>1,D{len(case_rows)+24}=0),"通过","失败")', "通过"), "基期已出现的问题次当月不重复计入", "工单清洗明细U/W列"))
for row, vals in enumerate(case_rows, 24):
    # 修正行内公式引用为实际行号。
    fixed = []
    for v in vals:
        if isinstance(v, tuple):
            formula = re.sub(r'([CD])2[4-9](?=\D|$)', lambda m: m.group(1) + str(row), v[0])
            fixed.append((formula, v[1]))
        else: fixed.append(v)
    for j, v in enumerate(fixed, 1): put(ws, row, j, v, fmt=INT if j in (3, 4) and isinstance(v, tuple) and isinstance(v[1], (int, float)) else None)
autowidth(ws, [28, 16, 14, 14, 18, 12, 58, 24]); wrap_all(ws, 1)

# Channel x issue cross sheet
ws = wb.create_sheet("渠道问题交叉")
ws.cell(1, 1, f"{ENTITY} · 渠道×问题交叉统计").font = TF; ws.merge_cells("A1:H1")
for j, h in enumerate(["最终问题簇"] + CHANNELS + ["合计", "占比"], 1): put(ws, 3, j, h, bold=True, fill=HDR)
for i, cl in enumerate(CLUSTERS):
    row = 4 + i
    put(ws, row, 1, cl)
    for j, ch in enumerate(CHANNELS, 2):
        put(ws, row, j, (f'=COUNTIFS(\'工单清洗明细\'!$T$4:$T${ROWEND},\"{cl}\",\'工单清洗明细\'!$C$4:$C${ROWEND},\"{ch}\",\'工单清洗明细\'!$W$4:$W${ROWEND},1)', cluster_channel_unique[cl][ch]), fmt=INT)
    put(ws, row, 7, (f"=SUM(B{row}:F{row})", cluster_unique[cl]), fmt=INT)
    put(ws, row, 8, (f"=G{row}/'统计结论总览'!$B$17", cluster_unique[cl] / unique_count), fmt=PCT6)
put(ws, 14, 1, "合计", bold=True)
for j, ch in enumerate(CHANNELS, 2):
    L = get_column_letter(j); put(ws, 14, j, (f"=SUM({L}4:{L}13)", channel_unique[ch]), fmt=INT, bold=True)
put(ws, 14, 7, ("=SUM(G4:G13)", unique_count), fmt=INT, bold=True); put(ws, 14, 8, ("=SUM(H4:H13)", 1.0), fmt=PCT6, bold=True)
put(ws, 17, 1, "有效工单量对照（未去重）", bold=True); ws.merge_cells("A17:H17")
for j, h in enumerate(["最终问题簇"] + CHANNELS + ["合计", "去重抑制量"], 1): put(ws, 18, j, h, bold=True, fill=HDR)
for i, cl in enumerate(CLUSTERS):
    row = 19 + i
    put(ws, row, 1, cl)
    for j, ch in enumerate(CHANNELS, 2):
        put(ws, row, j, (f'=COUNTIFS(\'工单清洗明细\'!$T$4:$T${ROWEND},\"{cl}\",\'工单清洗明细\'!$C$4:$C${ROWEND},\"{ch}\",\'工单清洗明细\'!$S$4:$S${ROWEND},1)', cluster_channel_valid[cl][ch]), fmt=INT)
    put(ws, row, 7, (f"=SUM(B{row}:F{row})", cluster_valid[cl]), fmt=INT)
    put(ws, row, 8, (f"=G{row}-'问题簇归并判定'!C{cluster_rows[cl]}", cluster_duplicate[cl]), fmt=INT)
put(ws, 29, 1, "合计", bold=True)
for j, ch in enumerate(CHANNELS, 2):
    L = get_column_letter(j); put(ws, 29, j, (f"=SUM({L}19:{L}28)", channel_valid[ch]), fmt=INT, bold=True)
put(ws, 29, 7, ("=SUM(G19:G28)", valid_count), fmt=INT, bold=True); put(ws, 29, 8, ("=SUM(H19:H28)", duplicate_count), fmt=INT, bold=True)
put(ws, 32, 1, "渠道汇总", bold=True); ws.merge_cells("A32:F32")
for j, h in enumerate(["渠道", "问题次", "有效工单", "重复/接续", "问题次占比", "渠道顺位"], 1): put(ws, 33, j, h, bold=True, fill=HDR)
for i, ch in enumerate(CHANNELS):
    row = 34 + i
    vals = [ch,
        (f'=COUNTIFS(\'工单清洗明细\'!$C$4:$C${ROWEND},\"{ch}\",\'工单清洗明细\'!$W$4:$W${ROWEND},1)', channel_unique[ch]),
        (f'=COUNTIFS(\'工单清洗明细\'!$C$4:$C${ROWEND},\"{ch}\",\'工单清洗明细\'!$S$4:$S${ROWEND},1)', channel_valid[ch]),
        (f'=C{row}-B{row}', channel_duplicate[ch]),
        (f"=B{row}/'统计结论总览'!$B$17", channel_unique[ch] / unique_count), i + 1]
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=PCT6 if j == 5 else INT if j in (2, 3, 4, 6) else None)
put(ws, 39, 1, "合计", bold=True); put(ws, 39, 2, ("=SUM(B34:B38)", unique_count), fmt=INT, bold=True); put(ws, 39, 3, ("=SUM(C34:C38)", valid_count), fmt=INT, bold=True); put(ws, 39, 4, ("=SUM(D34:D38)", duplicate_count), fmt=INT, bold=True); put(ws, 39, 5, ("=SUM(E34:E38)", 1.0), fmt=PCT6, bold=True)
autowidth(ws, [28, 12, 12, 12, 14, 12, 12, 14]); wrap_all(ws, 1)

# Baseline comparison sheet
ws = wb.create_sheet("环比基线对比")
ws.cell(1, 1, f"{ENTITY} · 环比基线对比与缺失基线处理").font = TF; ws.merge_cells("A1:H1")
for j, h in enumerate(["最终问题簇", "当月问题次", "基线状态", "上月问题次", "增减量", "环比增长率", "对比结论", "处理说明"], 1): put(ws, 3, j, h, bold=True, fill=HDR)
for i, cl in enumerate(CLUSTERS):
    row = 4 + i; cp = cluster_compare[cl]
    delta_expected = "不适用" if cp["status"] == "缺失" else cp["delta"]
    growth_expected = cp["growth_label"] if isinstance(cp["growth_label"], str) else cp["growth"]
    vals = [cl,
        (f'=COUNTIFS(\'工单清洗明细\'!$T$4:$T${ROWEND},\"{cl}\",\'工单清洗明细\'!$W$4:$W${ROWEND},1)', cp["current"]),
        cp["status"],
        (f'=SUMIF($A$28:$A$37,\"{cl}\",$H$28:$H$37)', cp["baseline"]),
        (f'=IF(C{row}="缺失","不适用",B{row}-D{row})', delta_expected),
        (f'=IF(C{row}="缺失","基线缺失",IF(D{row}=0,"基线为零",B{row}/MAX(D{row},1)-1))', growth_expected),
        (f'=IF(C{row}="缺失","基线缺失，不判升降",IF(D{row}=0,"基线为零，按新增问题次观察",IF(B{row}/MAX(D{row},1)-1>0,"上升",IF(B{row}/MAX(D{row},1)-1<0,"下降","持平"))))', cp["decision"]),
        "缺失不补0；为零不算倍率" if cp["status"] == "缺失" or cp["baseline"] == 0 else "按有效基线计算"]
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=PCT6 if j == 6 and not isinstance(v, tuple) else PCT6 if j == 6 and isinstance(v, tuple) and not isinstance(v[1], str) else INT if j in (2, 4) else None)
put(ws, 15, 1, "全部问题次合计", bold=True); put(ws, 15, 2, ("=SUM(B4:B13)", unique_count), fmt=INT, bold=True); put(ws, 15, 4, ("=SUM(D4:D13)", baseline_total), fmt=INT, bold=True)
put(ws, 16, 1, "可比口径合计", bold=True)
put(ws, 16, 2, ('=SUMIF($C$4:$C$13,"有效",B4:B13)', comparable_current), fmt=INT, bold=True)
put(ws, 16, 4, ('=SUMIF($C$4:$C$13,"有效",D4:D13)', baseline_total), fmt=INT, bold=True)
put(ws, 16, 5, ("=B16-D16", comparable_delta), fmt=INT, bold=True)
put(ws, 16, 6, ("=B16/MAX(D16,1)-1", comparable_growth), fmt=PCT6, bold=True)
put(ws, 16, 7, (f'=IF(B16/MAX(D16,1)-1>0,"上升",IF(B16/MAX(D16,1)-1<0,"下降","持平"))', "上升" if comparable_growth > 0 else "下降" if comparable_growth < 0 else "持平"), bold=True)
put(ws, 19, 1, "渠道可比环比", bold=True); ws.merge_cells("A19:F19")
for j, h in enumerate(["渠道", "可比当月问题次", "上月基线", "增减量", "环比增长率", "说明"], 1): put(ws, 20, j, h, bold=True, fill=HDR)
for i, ch in enumerate(CHANNELS):
    row = 21 + i
    base_ch = baseline_channel_total[ch]
    cur_comp = channel_comparable_current[ch]
    growth = cur_comp / base_ch - 1 if base_ch else None
    vals = [ch,
        (f'=COUNTIFS(\'工单清洗明细\'!$C$4:$C${ROWEND},\"{ch}\",\'工单清洗明细\'!$W$4:$W${ROWEND},1,\'工单清洗明细\'!$T$4:$T${ROWEND},"<>{missing_cluster}")', cur_comp),
        (f"=SUM({get_column_letter(3+i)}28:{get_column_letter(3+i)}37)", base_ch),
        (f"=B{row}-C{row}", cur_comp - base_ch),
        (f"=B{row}/MAX(C{row},1)-1", growth),
        "当月与基线均剔除基线缺失簇"]
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=PCT6 if j == 5 else INT if j in (2, 3, 4) else None)
put(ws, 26, 1, "上月基线源数据快照", bold=True); ws.merge_cells("A26:H26")
for j, h in enumerate(["最终问题簇", "基线状态"] + CHANNELS + ["合计"], 1): put(ws, 27, j, h, bold=True, fill=HDR)
for i, cl in enumerate(CLUSTERS):
    row = 28 + i; status, vals0 = BASELINE_MATRIX[cl]
    total_expected = "不适用" if status == "缺失" else baseline_cluster_total[cl]
    vals = [cl, status] + vals0 + [(f'=IF(B{row}="缺失","不适用",SUM(C{row}:G{row}))', total_expected)]
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=INT if j in (3, 4, 5, 6, 7, 8) else None)
autowidth(ws, [28, 14, 12, 12, 12, 14, 34, 42]); wrap_all(ws, 1)

# Boundary audit sheet
ws = wb.create_sheet("边界判例复核")
ws.cell(1, 1, f"{ENTITY} · 归并、去重、清洗与基线边界判例复核").font = TF; ws.merge_cells("A1:H1")
for j, h in enumerate(["判例类型", "对象", "实际值1", "实际值2", "期望", "复核", "规则说明", "证据位置"], 1): put(ws, 3, j, h, bold=True, fill=HDR)
boundary_rows = []
# 归并分歧：各取一个尺码摩擦、皮肤敏感、尺码偏大、吸收不足样本。
merge_samples = []
for evidence in ("尺码摩擦", "皮肤敏感", "尺码偏大", "吸收不足"):
    hit = next(t for t in UNIQUE_TICKETS if t["evidence"] == evidence)
    merge_samples.append(hit)
for t in merge_samples:
    boundary_rows.append(("归并分歧-" + t["dispute"], t["ticket_id"],
        (f"=IFERROR({vref(t['ticket_id'],20)},\"\")", t["final_cluster"]), t["evidence"], t["final_cluster"],
        (f'=IF(C{len(boundary_rows)+4}=E{len(boundary_rows)+4},"通过","失败")', "通过"),
        "歧义标签按主诉归因归并", "工单清洗明细T列"))
for tid in case_ids["同线程重复"][:2]:
    boundary_rows.append(("去重-同线程重复", tid,
        (f"=IFERROR({vref(tid,22)},0)", 1), (f"=IFERROR({vref(tid,23)},0)", 0), "重复不计",
        (f'=IF(AND(C{len(boundary_rows)+4}=1,D{len(boundary_rows)+4}=0),"通过","失败")', "通过"),
        "同线程后续触点不计问题次", "工单清洗明细V/W列"))
for tid in case_ids["跨月接续"]:
    boundary_rows.append(("去重-跨月接续", tid,
        (f"=IFERROR({vref(tid,21)},0)", 2), (f"=IFERROR({vref(tid,23)},0)", 0), "接续不计",
        (f'=IF(AND(C{len(boundary_rows)+4}>1,D{len(boundary_rows)+4}=0),"通过","失败")', "通过"),
        "基期已计问题次，当月续问不重复", "工单清洗明细U/W列"))
for tid in case_ids["新线程同问题"]:
    boundary_rows.append(("去重-新线程", tid,
        (f"=IFERROR({vref(tid,23)},0)", 1), (f"=IFERROR({vref(tid,21)},0)", 1), "新问题次",
        (f'=IF(AND(C{len(boundary_rows)+4}=1,D{len(boundary_rows)+4}=1),"通过","失败")', "通过"),
        "新线程独立于旧会话", "工单清洗明细U/W列"))
for tid, reason in zip(case_ids["无效边界"], ["测试工单", "文本过短", "非售后业务"]):
    boundary_rows.append(("无效清洗", tid,
        (f"=IFERROR({vref(tid,16)},\"\")", reason), (f"=IFERROR({vref(tid,19)},1)", 0), reason,
        (f'=IF(AND(C{len(boundary_rows)+4}=E{len(boundary_rows)+4},D{len(boundary_rows)+4}=0),"通过","失败")', "通过"),
        "无效工单不进入有效工单", "工单清洗明细P/S列"))
missing_row = 4 + CLUSTERS.index(missing_cluster)
boundary_rows.append(("基线缺失", missing_cluster,
    (f"='环比基线对比'!G{missing_row}", "基线缺失，不判升降"), (f"='环比基线对比'!B{missing_row}", cluster_unique[missing_cluster]), "只列示不判升降",
    (f'=IF(C{len(boundary_rows)+4}="基线缺失，不判升降","通过","失败")', "通过"),
    "缺失基线不补0、不判升降、不做新意图候选", "环比基线对比G列"))
for row, vals in enumerate(boundary_rows, 4):
    fixed = []
    for v in vals:
        if isinstance(v, tuple) and isinstance(v[0], str) and v[0].startswith("="):
            formula = re.sub(r'([CDE])4(?=\D|$)', lambda m: m.group(1) + str(row), v[0])
            # 上面对行号的替换只处理首行；通用替换按创建时的占位行号重写到当前行。
            formula = re.sub(r'([CDE])(' + str(row) + r')(?=\D|$)', lambda m: m.group(1) + str(row), formula)
            fixed.append((formula, v[1]))
        else: fixed.append(v)
    # 逐条重写复核公式，避免字符串占位替换歧义。
    typ = vals[0]
    if typ.startswith("归并分歧"):
        fixed[5] = (f'=IF(C{row}=E{row},"通过","失败")', "通过")
    elif typ in ("去重-同线程重复", "去重-跨月接续", "去重-新线程"):
        if typ == "去重-跨月接续": fixed[5] = (f'=IF(AND(C{row}>1,D{row}=0),"通过","失败")', "通过")
        elif typ == "去重-同线程重复": fixed[5] = (f'=IF(AND(C{row}=1,D{row}=0),"通过","失败")', "通过")
        else: fixed[5] = (f'=IF(AND(C{row}=1,D{row}=1),"通过","失败")', "通过")
    elif typ == "无效清洗":
        fixed[5] = (f'=IF(AND(C{row}=E{row},D{row}=0),"通过","失败")', "通过")
    elif typ == "基线缺失":
        fixed[5] = (f'=IF(C{row}="基线缺失，不判升降","通过","失败")', "通过")
    for j, v in enumerate(fixed, 1): put(ws, row, j, v, fmt=INT if j in (3, 4) and isinstance(v, tuple) and isinstance(v[1], (int, float)) else None)
summary_row = 5 + len(boundary_rows)
put(ws, summary_row, 1, "复核结果合计", bold=True)
put(ws, summary_row, 2, (f'=COUNTIF(F4:F{3+len(boundary_rows)},"通过")', len(boundary_rows)), fmt=INT)
put(ws, summary_row, 3, (f"=COUNTA(A4:A{3+len(boundary_rows)})", len(boundary_rows)), fmt=INT)
put(ws, summary_row, 4, (f"=ROUND(B{summary_row}-C{summary_row},2)", 0), fmt=INT)
put(ws, summary_row, 5, (f'=IF(ABS(D{summary_row})<0.005,"全部通过","存在失败")', "全部通过"))
autowidth(ws, [24, 18, 22, 18, 20, 12, 58, 26]); wrap_all(ws, 1)

# Method notes and closure sheet
ws = wb.create_sheet("口径说明")
ws.cell(1, 1, f"{ENTITY} · 统计口径说明与闭合校验").font = TF; ws.merge_cells("A1:F1")
for j, h in enumerate(["主题", "口径"], 1): put(ws, 3, j, h, bold=True, fill=HDR)
notes2 = [
    ("统计单位", "去重后问题次；同会话线程在统计月内首次客户原声计一次"),
    ("清洗顺序", "先剔除测试、内部、文本过短、广告、非售后，再区分周期外与当月有效"),
    ("归并顺序", "先按归因证据归并最终问题簇，再执行线程级去重"),
    ("渠道归属", "按计入问题次的首次工单渠道归属；后续跨渠道重复不改变归属"),
    ("环比口径", "基线有效才比较；基线缺失不补0、不判升降；基线为0不计算倍率"),
    ("任务边界", "本题是工单原声高频问题收集统计，不做新意图候选判定"),
    ("精度", "百分比0.000000%；计数全部闭合；金额指标不适用，勾稽差按0.00控制"),
    ("平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"),
]
for row, (a, b) in enumerate(notes2, 4): put(ws, row, 1, a); put(ws, row, 2, b)
for j, h in enumerate(["校验项", "左侧值", "右侧值", "差异", "结果", "说明"], 1): put(ws, 14, j, h, bold=True, fill=HDR)
closure_checks = [
    ("原始工单拆分", "='统计结论总览'!B12", raw_count, "='统计结论总览'!B13+'统计结论总览'!B14+'统计结论总览'!B15", raw_count, "原始=无效+周期外+当月有效"),
    ("有效工单拆分", "='统计结论总览'!B15", valid_count, "='统计结论总览'!B16+'统计结论总览'!B17", valid_count, "有效=重复/接续+问题次"),
    ("问题簇闭合", f"='问题簇归并判定'!C{total_row}", unique_count, "='统计结论总览'!B17", unique_count, "逐簇问题次合计=总问题次"),
    ("渠道闭合", "='渠道问题交叉'!G14", unique_count, "='统计结论总览'!B17", unique_count, "渠道×问题合计=总问题次"),
    ("可比口径闭合", "='统计结论总览'!B23", comparable_current, f"='统计结论总览'!B17-'环比基线对比'!B{4+CLUSTERS.index(missing_cluster)}", comparable_current, "可比当月=全部问题次-基线缺失簇当月"),
    ("基线合计闭合", "=SUMIF('环比基线对比'!$B$28:$B$37,\"有效\",'环比基线对比'!$H$28:$H$37)", baseline_total, "='统计结论总览'!B24", baseline_total, "基线快照有效簇合计=可比上月问题次"),
]
for row, (name, lf, lv, rf, rv, note) in enumerate(closure_checks, 15):
    put(ws, row, 1, name); put(ws, row, 2, (lf, lv), fmt=INT); put(ws, row, 3, (rf, rv), fmt=INT)
    put(ws, row, 4, (f"=ROUND(B{row}-C{row},2)", 0), fmt=INT); put(ws, row, 5, (f'=IF(ABS(D{row})<0.005,"通过","失败")', "通过")); put(ws, row, 6, note)
autowidth(ws, [26, 28, 28, 12, 12, 70]); wrap_all(ws, 1)

# Save and independent readback validation.
deliverable_name = "月度高频问题收集统计报告.xlsx"
path = os.path.join(DEL, deliverable_name)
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
    if isinstance(got, datetime): got = float(to_excel(got.date()))
    elif isinstance(got, date): got = float(to_excel(got))
    ok = (got == exp) if isinstance(exp, str) else (got is not None and abs(float(got) - float(exp)) < 1e-8)
    if not ok: errors.append((s, coord, exp, got))
assert not errors, errors[:10]
# Independent readback closure assertions.
detail = wv["工单清洗明细"]
assert sum(detail.cell(r, 23).value for r in range(ROW0, ROWEND + 1)) == unique_count
assert sum(detail.cell(r, 22).value for r in range(ROW0, ROWEND + 1)) == duplicate_count
assert sum(detail.cell(r, 19).value for r in range(ROW0, ROWEND + 1)) == valid_count
assert wv["渠道问题交叉"]["G14"].value == unique_count
assert wv["环比基线对比"]["B16"].value == comparable_current
assert all(wv["口径说明"].cell(r, 4).value == 0 for r in range(15, 21))
# XML cache presence.
ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"; cached = 0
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
cluster_pct = {cl: pct6(D(cluster_unique[cl]) / D(unique_count)) for cl in CLUSTERS}
channel_pct = {ch: pct6(D(channel_unique[ch]) / D(unique_count)) for ch in CHANNELS}
compare_text = []
for cl in CLUSTERS:
    cp = cluster_compare[cl]
    if cp["status"] == "缺失":
        compare_text.append(f"{cl}基线缺失，当月{cp['current']}次仅列示")
    elif cp["baseline"] == 0:
        compare_text.append(f"{cl}基线为0，当月{cp['current']}次按新增观察")
    else:
        compare_text.append(f"{cl}{pct6(cp['growth'])}")
channel_cross_text = "；".join(f"{ch}{channel_unique[ch]}次/{channel_pct[ch]}" for ch in CHANNELS)
cluster_rank_text = "；".join(f"{cl}{cluster_unique[cl]}次/{cluster_pct[cl]}" for cl in CLUSTERS)
invalid_text = "；".join(f"{reason}{invalid_by_reason[reason]}件" for reason in INVALID_PRIORITY[:-2])

stats_core = {
    "raw_ticket_count": raw_count,
    "invalid_ticket_count": invalid_count,
    "invalid_by_reason": {k: invalid_by_reason[k] for k in INVALID_PRIORITY[:-2]},
    "period_out_count": period_out_count,
    "valid_ticket_count": valid_count,
    "duplicate_or_continuation_count": duplicate_count,
    "unique_issue_episode_count": unique_count,
    "cluster_unique_counts": dict(cluster_unique),
    "cluster_valid_counts": dict(cluster_valid),
    "cluster_duplicate_counts": dict(cluster_duplicate),
    "cluster_unique_pct6": cluster_pct,
    "channel_unique_counts": dict(channel_unique),
    "channel_valid_counts": dict(channel_valid),
    "channel_duplicate_counts": {ch: channel_duplicate[ch] for ch in CHANNELS},
    "channel_unique_pct6": channel_pct,
    "cluster_channel_unique": {cl: {ch: cluster_channel_unique[cl][ch] for ch in CHANNELS} for cl in CLUSTERS},
    "merge_dispute_valid_count": merge_dispute_valid,
    "merge_dispute_unique_count": merge_dispute_unique,
    "baseline_cluster_counts": baseline_cluster_total,
    "baseline_status": {cl: BASELINE_MATRIX[cl][0] for cl in CLUSTERS},
    "baseline_missing_clusters": baseline_missing_clusters,
    "baseline_zero_clusters": [cl for cl in CLUSTERS if BASELINE_MATRIX[cl][0] == "有效" and baseline_cluster_total[cl] == 0],
    "baseline_total": baseline_total,
    "comparable_current_count": comparable_current,
    "comparable_delta": comparable_delta,
    "comparable_growth": comparable_growth,
    "comparable_growth_pct6": pct6(comparable_growth),
    "channel_baseline_totals": dict(baseline_channel_total),
    "channel_comparable_current": channel_comparable_current,
    "money_reconciliation_difference": float(money(Decimal("0.00") - Decimal("0.00"))),
}
CLOSURE_DIFFS = {
    "raw_split": invalid_count + period_out_count + valid_count - raw_count,
    "valid_split": duplicate_count + unique_count - valid_count,
    "cluster_unique_sum": sum(cluster_unique.values()) - unique_count,
    "channel_unique_sum": sum(channel_unique.values()) - unique_count,
    "cluster_channel_sum": sum(cluster_channel_unique[cl][ch] for cl in CLUSTERS for ch in CHANNELS) - unique_count,
    "comparable_split": comparable_current + missing_current - unique_count,
    "baseline_channel_sum": sum(baseline_channel_total.values()) - baseline_total,
    "money_bridge": float(Decimal("0.00") - Decimal("0.00")),
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()), CLOSURE_DIFFS

skill_desc = "客服知识与话术工作流是“客户服务与售后体验”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“商品、政策或高频问题变化”启动，编排原子Skill并交付“形成准确、可用、可追溯的客服知识”。"
roles = "客服知识运营专员、客服质检专员、客户之声经理、工单运营专员、知识库管理员"
ability_options = "客户高频问题收集 ||| 无效工单识别与清洗 ||| 问题簇归并判定 ||| 去重口径执行 ||| 渠道×问题交叉统计 ||| 环比基线对比 [6/6]"

prompt = f"""你是{ENTITY}客服知识运营专员。客服系统已导出2026年11月全量工单原声，需完成月度高频问题收集，输出《月度高频问题收集统计报告.xlsx》，供知识库选题、客服培训和运营复盘使用。

现提供：附件01高频问题收集任务书与统计口径；附件02客服工单原声明细；附件03问题簇映射与归并判例；附件04渠道与会话线程台账；附件05环比基线与渠道对照表。

请完成：①按附件01执行无效工单识别与清洗，区分测试、内部协作、文本过短、广告骚扰、非售后业务和周期外真实工单；②按附件03执行问题簇归并，尤其是“尺码/皮肤归因争议”“漏尿/尺码归因争议”两类分歧，必须依据归因证据确定唯一最终问题簇；③按会话线程执行去重口径，区分同线程重复、跨月接续、前次会话关闭或间隔超过7天形成的新线程、不同订单、不同问题簇等边界；④以去重后问题次为主单位，输出最终问题簇分布和渠道×问题交叉统计，并保留有效工单量与重复/接续量对照；⑤按附件05执行2026-10基线对比，区分基线有效、基线为0、基线缺失三种处理；⑥输出边界判例复核、计数闭合校验、环比结论和可用于知识库选题的高频问题洞察。

注意：本题是工单原声高频问题收集统计，不做新意图候选判定；不得把基线缺失的问题簇自动补0、判定升降或改写成T4式意图提炼结论。百分比保留6位小数；原始工单、有效工单、重复/接续、去重后问题次、问题簇合计、渠道合计和可比基线必须全部闭合，所有数字须可由附件01~05独立复算。"""

golden = f"""《月度高频问题收集统计报告》目标结论
（{ENTITY} · 2026年11月 · 工单原声高频问题收集）

一、总体结论
本期共导出原始工单{raw_count}件。清洗后剔除无效工单{invalid_count}件，另识别周期外真实工单{period_out_count}件；当月有效工单{valid_count}件，其中重复/接续工单{duplicate_count}件，去重后问题次{unique_count}次。计数链条为{raw_count}={invalid_count}+{period_out_count}+{valid_count}，{valid_count}={duplicate_count}+{unique_count}，两边闭合差均为0。

二、无效工单识别与清洗
无效工单分类为{invalid_text}。周期外真实工单{period_out_count}件不计入当月有效工单，但保留为客户原声证据，用于识别跨月接续。测试、内部协作、广告骚扰、文本过短和非售后业务均不得进入问题簇归并。

三、问题簇归并结果
去重后问题次分布为：{cluster_rank_text}。归并分歧涉及有效工单{merge_dispute_valid}件、去重后问题次{merge_dispute_unique}次。尺码摩擦导致红印的样本归“尺码不适与换码”，皮肤敏感导致泛红的样本归“皮肤刺激与红屁屁”；尺码偏大导致漏尿的样本归“尺码不适与换码”，按尺码表穿着仍漏尿的样本归“漏尿与吸收不足”。每个工单只进入一个最终问题簇。

四、去重口径执行
同线程重复追问只保留统计月内首次客户原声为问题次；即使后续跨渠道补充，只要仍是同一线程也不重复计数。{len(case_ids['跨月接续'])}件跨月接续工单因基期线程已出现，当月不计新问题次；同客户同订单同问题但前次会话关闭或间隔超过7天形成新线程的{len(case_ids['新线程同问题'])}个边界样本分别计入；不同订单和不同问题簇不因客户相同而合并。

五、渠道×问题交叉
渠道去重后问题次为：{channel_cross_text}。{CHANNELS[0]}仍是最大来源，{CHANNELS[-1]}最低。高频前三问题簇为{CLUSTERS[0]}{cluster_unique[CLUSTERS[0]]}次、{CLUSTERS[1]}{cluster_unique[CLUSTERS[1]]}次、{CLUSTERS[2]}{cluster_unique[CLUSTERS[2]]}次；渠道交叉表各行列合计必须等于{unique_count}次。

六、环比基线对比
可比口径剔除基线缺失簇后，当月可比问题次{comparable_current}次，上月基线{baseline_total}次，增加{comparable_delta}次，环比增长{pct6(comparable_growth)}。{missing_cluster}基线缺失，当月{cluster_unique[missing_cluster]}次只列示，不补0、不判升降、不计算增长率；产品异味与批次疑问基线为0，当月{cluster_unique['产品异味与批次疑问']}次按新增问题次观察，也不计算倍率。其余簇中{compare_text[0]}、{compare_text[1]}、{compare_text[2]}。

七、交付要求
交付物须保留逐工单清洗结论、最终问题簇、线程原声序号、重复/接续标记和问题次标记；须输出问题簇归并统计、渠道×问题交叉、环比基线对比、边界判例复核和口径闭合校验。所有百分比保留6位小数，所有计数勾稽差为0，公式缓存回读零误差。"""

steps = [
    "锁定统计口径：统计月为2026-11-01至2026-11-30，基线为2026-10；主统计单位是去重后问题次，不是原始工单量。",
    "执行清洗：按测试、内部、文本过短、广告骚扰、非售后业务的优先顺序剔除无效工单，再把真实但周期外工单单独标记，保留跨月接续证据。",
    "执行归并：按映射表归并近义问题簇；遇到尺码/皮肤、漏尿/尺码分歧时，先读归因证据，再确定唯一最终问题簇。",
    "执行去重：按会话线程归集客户原声；统计月内首次线程计问题次，同线程后续和跨月接续记重复/接续，前次会话关闭或间隔超过7天形成的新线程、不同订单、不同问题簇分别计入。",
    "执行交叉统计：以计入问题次的首次工单渠道归属，编制问题簇×渠道矩阵，并用有效工单量、重复/接续量解释去重抑制。",
    "执行环比与闭合：只对基线有效簇计算可比环比；基线缺失不补0、不判升降，基线为0不计算倍率；最后复核原始、有效、重复、问题次、渠道、簇和基线全部勾稽。",
]

rubrics = [
    ["无效工单识别与清洗完整正确", f"原始工单{raw_count}件必须拆分为无效{invalid_count}件、周期外{period_out_count}件、当月有效{valid_count}件；无效分类为{invalid_text}", "清洗顺序决定后续客户原声是否真实，测试、内部协作、广告、空白和非售后业务不得混入高频问题", "附件01清洗规则、附件02工单原声明细、交付物工单清洗明细/去重口径执行", f"无效{invalid_count}件、周期外{period_out_count}件、有效{valid_count}件，合计{raw_count}件，容差±0", "允许调整无效类型列示顺序，但必须说明优先级并保留逐工单清洗结论", "把周期外工单当无效、把测试或内部工单计入高频、只给清洗后总数不留分类——清洗失败"],
    ["问题簇归并判定正确", f"去重后问题次分布为{cluster_rank_text}；每个有效工单只进入一个最终问题簇", "问题簇归并决定高频排序，近义标签和歧义标签必须先统一到标准簇", "附件03映射表、交付物问题簇归并判定", f"10个标准簇问题次合计{unique_count}次，逐簇计数容差±0", "允许增加子标签说明，但不得把一个工单重复拆入多个最终簇", "直接使用初始标签统计、漏掉近义映射、让同一工单同时进入多个簇——归并失败"],
    ["归并分歧边界判例处理正确", f"归并分歧涉及有效工单{merge_dispute_valid}件、问题次{merge_dispute_unique}次；尺码摩擦归尺码，皮肤敏感归皮肤，尺码偏大导致漏尿归尺码，吸收不足归漏尿", "分歧判例考察主诉归因，不是看文本中出现了哪个词就机械分类", "附件03归并优先级、交付物边界判例复核", "四类归因证据的最终簇必须与规则一致，容差±0", "允许用文字补充理由，但最终簇必须唯一且与归因证据一致", "出现红印一律归皮肤、出现漏尿一律归漏尿，或不保留判例复核——边界处理失败"],
    ["去重口径执行正确", f"当月有效工单{valid_count}件拆分为重复/接续{duplicate_count}件和问题次{unique_count}次；同线程重复不计，前次会话关闭或间隔超过7天形成的新线程、不同订单、不同问题簇分别计入", "高频问题收集的单位是问题次，重复追问会放大真实频率，必须按线程去重", "附件01去重口径、附件04线程台账、交付物工单清洗明细/去重口径执行", f"{valid_count}={duplicate_count}+{unique_count}，容差±0", "允许用客户-订单-问题簇复核线程，但不得改变同线程不重复、跨月接续不重复口径", "按原始工单量排名、把跨渠道补充另计、把新线程误并或把不同订单误并——去重失败"],
    ["跨月接续与周期外边界处理正确", f"周期外真实工单{period_out_count}件不计当月有效；{len(case_ids['跨月接续'])}件当月跨月接续因基期线程已出现而不计新问题次", "月度统计要防止把上月已计问题次在本月重复计入，同时不能把周期外证据误删", "附件04线程台账、交付物去重口径执行/边界判例复核", f"跨月接续样本{len(case_ids['跨月接续'])}件的线程序号均大于1且问题次为0，容差±0", "允许在附注中列示上月首发日期，但本月问题次必须为0", "把跨月接续当本月新增、把周期外真实工单直接删除或计入当月——周期边界失败"],
    ["渠道×问题交叉统计正确", f"渠道问题次为{channel_cross_text}；渠道×问题矩阵行列合计均等于{unique_count}次", "交叉统计用于识别渠道化问题，不是只给一个全店总榜", "附件04渠道对照、交付物渠道问题交叉", f"5渠道合计{unique_count}次；{CHANNELS[0]}{channel_unique[CHANNELS[0]]}次，容差±0", "允许按渠道或问题簇排序，但首计渠道归属和去重单位不得改变", "用有效工单量冒充问题次、重复工单跨渠道重复计数、行列合计不闭合——交叉统计失败"],
    ["环比基线对比正确", f"可比当月{comparable_current}次、基线{baseline_total}次、增加{comparable_delta}次、环比{pct6(comparable_growth)}；只对基线有效簇计算", "环比必须同口径可比，缺失基线不能补0，零基线不能计算倍率", "附件05基线明细、交付物环比基线对比", f"可比当月{comparable_current}、基线{baseline_total}、环比{pct6(comparable_growth)}，容差±0.000001个百分点", "允许同时列示全量当月问题次，但可比总量必须剔除基线缺失簇", "把缺失基线补0、对零基线计算无穷大或不剔除缺失簇直接总比——环比失败"],
    ["高频问题洞察忠于工单原声且与T4区隔", f"结论应围绕高频问题簇排序、渠道集中度和环比变化；{missing_cluster}只列示当月{cluster_unique[missing_cluster]}次，不做新意图候选判定", "本题是工单原声高频问题收集统计，意图提炼和新意图候选属于另一项任务", "附件01任务边界、交付物统计结论总览/口径说明", "不得出现“新意图候选”“意图聚类”“意图-SKU关联”等T4交付物结论，容差±0", "允许提出知识库选题建议，但必须引用已归并的问题簇和实算数字", "把基线缺失包装成新意图、输出意图候选清单或意图-SKU关联——任务边界错误"],
    ["计数闭合、舍入与精度正确", f"原始{raw_count}=无效{invalid_count}+周期外{period_out_count}+有效{valid_count}；有效{valid_count}=重复{duplicate_count}+问题次{unique_count}；簇、渠道、基线闭合差均为0；百分比6位小数", "统计报告必须可复算，闭合差和精度直接影响运营复盘可信度", "交付物口径说明、问题簇归并判定、渠道问题交叉", f"所有闭合差=0；占比示例{cluster_pct[CLUSTERS[0]]}，环比{pct6(comparable_growth)}，容差±0", "允许增加更多校验项，但不得改变分母、去重单位或精度", "百分比只保留2位、类别重叠、行列合计不等或勾稽差非零——统计失败"],
    ["高频问题治理洞察与知识库选题建议（加分项）", f"提出至少1条基于实算结果的建议，如优先更新{CLUSTERS[0]}知识条目、复盘{CHANNELS[0]}渠道{channel_unique[CHANNELS[0]]}次问题次、跟踪{missing_cluster}缺失基线的下月补基线", "加分项考察把统计底稿转化为知识库运营和客服培训动作的能力", "交付物统计结论总览、渠道问题交叉、环比基线对比", "建议必须引用具体问题簇、渠道、次数、占比或环比，不得空泛", "允许其他等价洞察，如按渠道定制FAQ或按环比增长排序选题", "只复述结论、无数据支撑，或建议把缺失基线补0强行排名——不构成加分"],
]

spec = {
    "tid": TID, "s2": "客服知识与话术工作流", "s3": "收集客户高频问题", "industry": "零售电商", "meta_hit": True,
    "skill_desc": skill_desc, "roles": roles, "ability_options": ability_options, "ability_pick": [0, 1, 2, 3, 4, 5],
    "qualification": "8年客服知识运营、客户之声分析和工单数据治理经验，主导过月度高频问题收集、无效工单清洗、问题簇归并、会话线程去重、渠道交叉统计和环比基线复盘；熟悉母婴用品客服场景中的尺码、皮肤刺激、吸收漏尿、包装、物流、退款和会员权益问题；能够把工单原声转化为可审计、可复算、可用于知识库选题的统计报告，并严格区分高频问题收集与意图提炼任务。",
    "prompt": prompt,
    "attach_list": "附件01_高频问题收集任务书与统计口径.xlsx；附件02_客服工单原声明细.xlsx；附件03_问题簇映射与归并判例.xlsx；附件04_渠道与会话线程台账.xlsx；附件05_环比基线与渠道对照表.xlsx（5份）",
    "long_attach1": "本题需要5份附件，因为高频问题收集不是简单词频统计。附件01固化统计月、清洗优先级、归并顺序、去重单位和缺失基线处理；附件02提供逐工单原声、渠道、客户、订单、初始标签、归因证据和线程标识；附件03提供标准问题簇映射与歧义判例规则；附件04提供渠道归属和会话线程链接依据；附件05提供2026-10基线簇渠道明细及缺失/零基线口径。缺任一附件，清洗、归并、去重、渠道交叉或环比可比口径都不能唯一复算。",
    "steps": steps,
    "golden": golden,
    "deliverable": f"{deliverable_name}（deliverables/，8个工作表：统计结论总览/工单清洗明细/问题簇归并判定/去重口径执行/渠道问题交叉/环比基线对比/边界判例复核/口径说明，真实公式含OOXML缓存）",
    "long_attach2": "交付物含8张工作表：总览给出统计月、清洗、去重、归并和可比环比核心指标；工单清洗明细保留逐工单从原始字段到清洗结论、最终簇、线程序号、重复标记和问题次标记的证据链；归并表闭合标准簇分布；去重表复核无效分类与线程边界；交叉表分别列示问题次和未去重有效工单量；环比表区分有效、零基线与缺失基线；判例表验证归并、去重、清洗和基线边界；口径表保存闭合校验。压缩会丢失工单级证据链和审计轨迹。",
    "rubrics": rubrics,
    "online": False, "difficulty": "high", "position": "客服知识运营专员"
}
json.dump(spec, open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

ability_text = ability_options.replace("|||", "\\|\\|\\|")
task_md = f'''---
title: 收集客户高频问题 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 收集客户高频问题 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 客服知识与话术工作流 |
| 三级Skill | 收集客户高频问题 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 2026年11月客服工单月度高频问题收集。任务链路为无效工单识别与清洗→问题簇归并判定→会话线程去重→渠道×问题交叉统计→环比基线对比→边界判例复核与计数闭合。

## 与同波其他题区隔

- 本题只做**工单原声高频问题收集统计**，不做新意图候选判定。
- 与T4“提炼客户问题意图”区隔：本题不输出新意图候选清单、不做意图聚类提炼、不做意图-SKU关联分析。
- 核心证据是工单原声、初始问题簇、归因证据、会话线程、渠道和上月基线。
- 基线缺失只列示当月问题次，不补0、不判升降，也不能包装成“新意图”。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组三契约；`ability_pick=[0,1,2,3,4,5]`。能力串保持原文 `[6/6]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 原始工单：{raw_count}件；无效{invalid_count}件；周期外{period_out_count}件；当月有效{valid_count}件。
- 有效工单拆分：重复/接续{duplicate_count}件；去重后问题次{unique_count}次。
- 高频前三：{CLUSTERS[0]}{cluster_unique[CLUSTERS[0]]}次、{CLUSTERS[1]}{cluster_unique[CLUSTERS[1]]}次、{CLUSTERS[2]}{cluster_unique[CLUSTERS[2]]}次。
- 归并分歧：有效工单{merge_dispute_valid}件、问题次{merge_dispute_unique}次。
- 渠道问题次：{channel_cross_text}。
- 可比环比：当月{comparable_current}次、基线{baseline_total}次、增长{pct6(comparable_growth)}；{missing_cluster}基线缺失。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_高频问题收集任务书与统计口径.xlsx、附件02_客服工单原声明细.xlsx、附件03_问题簇映射与归并判例.xlsx、附件04_渠道与会话线程台账.xlsx、附件05_环比基线与渠道对照表.xlsx
- `deliverables/`（1）：{deliverable_name}（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 收集客户高频问题 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 收集客户高频问题

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 客服知识与话术工作流 |
| 三级Skill | 收集客户高频问题 |
| 场景 | 月度客服工单高频问题收集：无效清洗、问题簇归并、线程去重、渠道交叉、环比基线 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：客户高频问题收集、无效工单识别与清洗、问题簇归并判定、去重口径执行、渠道×问题交叉统计、环比基线对比。
- ability_pick=[0,1,2,3,4,5]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 统计月：2026-11-01至2026-11-30；基线：2026-10。
- 主统计单位：去重后问题次，不是原始工单量。
- 清洗优先级：测试、内部、文本过短、广告骚扰、非售后业务，再区分周期外与当月有效。
- 归并边界：尺码/皮肤、漏尿/尺码必须按归因证据进入唯一最终问题簇。
- 去重边界：同线程重复、跨渠道补充、跨月接续不重复；前次会话关闭或间隔超过7天形成的新线程、不同订单、不同问题簇分别计入。
- 环比边界：基线缺失不补0、不判升降；基线为0不计算倍率。

## 与同波题目的实质区隔

本题是“收集客户高频问题”P1题，聚焦工单原声的清洗、归并、去重和统计。与T4“提炼客户问题意图”相比，本题不做新意图候选判定、不输出意图聚类、不做意图-SKU关联；即使遇到基线缺失，也只能按缺失基线处理，不能把它解释成新意图。

## 关键数字（stats.json实算）

- 拆分：原始{raw_count}=无效{invalid_count}+周期外{period_out_count}+有效{valid_count}；有效{valid_count}=重复{duplicate_count}+问题次{unique_count}，闭合差{CLOSURE_DIFFS['raw_split']}与{CLOSURE_DIFFS['valid_split']}。
- 问题簇：{cluster_rank_text}。
- 渠道：{channel_cross_text}。
- 归并分歧：有效工单{merge_dispute_valid}件、问题次{merge_dispute_unique}次。
- 环比：可比当月{comparable_current}次、基线{baseline_total}次、增加{comparable_delta}次、增长{pct6(comparable_growth)}。
- 缺失/零基线：{missing_cluster}缺失；产品异味与批次疑问基线为0。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_高频问题收集任务书与统计口径.xlsx、附件02_客服工单原声明细.xlsx、附件03_问题簇映射与归并判例.xlsx、附件04_渠道与会话线程台账.xlsx、附件05_环比基线与渠道对照表.xlsx
- deliverables/：{deliverable_name}（{len(wb.sheetnames)}表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- attempt_input/：不创建

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
'''
doc_dir = os.path.join(ROOT, "docs", "tasks"); os.makedirs(doc_dir, exist_ok=True)
doc_path = os.path.join(doc_dir, f"{TID}.md")
open(doc_path, "w", encoding="utf-8").write(doc_md)

BANNED = ['朵'+'芽', 'Do'+'oya', 'do'+'oya', '乐'+'购'+'优'+'品']
def scan_forbidden():
    hits = []; paths = []
    for base, dirs, files in os.walk(PKG):
        dirs[:] = [d for d in dirs if d != '__pycache__']
        for fn in files: paths.append(os.path.join(base, fn))
    if os.path.exists(doc_path): paths.append(doc_path)
    for p in dict.fromkeys(paths):
        if p.endswith('.xlsx'):
            with zipfile.ZipFile(p) as z:
                text = '\n'.join(z.read(n).decode('utf-8', 'ignore') for n in z.namelist() if n.endswith('.xml'))
        else:
            text = open(p, encoding='utf-8', errors='ignore').read()
        for word in BANNED:
            if word in text: hits.append((os.path.relpath(p, PKG), word))
    return hits
brand_hits = scan_forbidden()
assert not brand_hits, brand_hits

stats = dict(stats_core)
stats.update({
    "tid": TID, "generated_date": TODAY,
    "period_start": PERIOD_START.isoformat(), "period_end": PERIOD_END.isoformat(), "baseline_month": BASELINE_MONTH,
    "dedupe_unit": "同会话线程在统计月内首次客户原声计一次",
    "boundary_case_ids": {k: v for k, v in case_ids.items()},
    "thread_count": len(thread_rows),
    "closure_differences": {k: float(v) for k, v in CLOSURE_DIFFS.items()},
    "formula_count": formula_count, "formula_cached_count": cached, "formula_readback_errors": 0,
    "formula_semantics_max_error": formula_semantics_max_error, "formula_semantics_errors": 0,
    "deliverable_sheet_count": len(wb.sheetnames), "deliverable_sheets": wb.sheetnames,
    "percentage_precision": 6, "money_rounding": "Decimal+ROUND_HALF_UP, 2dp; 本题无金额指标", "brand_scan_hits": brand_hits,
})
json.dump(stats, open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=2)
print(json.dumps({
    "formulas": formula_count, "cached": cached, "readback_errors": 0, "formula_semantics_errors": 0,
    "stats": "tmp/stats.json", "raw": raw_count, "valid": valid_count, "duplicates": duplicate_count,
    "unique_issue_episodes": unique_count, "comparable_growth_pct6": pct6(comparable_growth),
    "top_clusters": {cl: cluster_unique[cl] for cl in CLUSTERS[:3]},
}, ensure_ascii=False))
