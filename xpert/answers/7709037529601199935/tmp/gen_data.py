#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
tid=7709037529601199935 提交销售订单审批（P2，meta_hit=false）
场景：棉朵BloomBaby 双11备货审批批次——12张B端销售订单草稿（9张新提交+3张重提v2）
      走「受理→资料核查→信用额度占用校验→金额分级审批」链路。
规则体系AP-01~08：金额分级(<5万L1/5-20万L2/≥20万L3) + 信用占用=订单总额×(1-预付比例)
      同客户批内累计 + 特殊条款两级判定(轻度超限+1级封顶L3/严重越界不得提交)
      + 退回重提三类判例 + 节点SLA(工作时间口径,剔除审批人假期)。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。
所有关键数字由本脚本从生成数据重算写入 stats.json，不硬编码。
"""
import json
import os
import sys
import random
from datetime import datetime, timedelta, date

sys.dont_write_bytecode = True
import openpyxl  # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import style_header, autowidth, wrap_all, write_title  # noqa: E402

TID = "7709037529601199935"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

BRAND = "棉朵BloomBaby"
BASE_DATE = date(2025, 11, 3)          # 审批基准日（周一）
BIG_TIER_LO, BIG_TIER_HI = 50000.0, 200000.0   # AP-01 分档界（元）
CLAUSE_DISC_PT, CLAUSE_TERMS_D, CLAUSE_PRE_PT = 5, 30, 10  # AP-03 升级区间半宽
NODE_SLA = {"N1": 4.0, "N2": 8.0, "L1": 24.0, "L2": 48.0, "L3": 72.0}  # 工作小时
APPROVER = {"L1": ("销售主管", "王磊"), "L2": ("销售总监", "李明"), "L3": ("销售总经理", "张伟")}
LEVEL_ORDER = ["L1", "L2", "L3"]
rng = random.Random(20251103)

# ---------------- 工作时间口径（工作日 9:00-12:00 / 13:00-18:00，共8h/日） ----------------
LEAVE = {"L3": {date(2025, 11, 4)}}    # 张伟 2025-11-04 全天休假


def _workday(d):
    return d.weekday() < 5


def add_business_hours(start, hours, leave=frozenset()):
    """自 start 起累计 hours 个工作小时（剔除周末与 leave 日期），返回 datetime。"""
    rem = float(hours)
    t = start
    while rem > 1e-9:
        d = t.date()
        if not _workday(d) or d in leave:
            t = datetime(d.year, d.month, d.day) + timedelta(days=1)
            continue
        segs = [(datetime(d.year, d.month, d.day, 9, 0), datetime(d.year, d.month, d.day, 12, 0)),
                (datetime(d.year, d.month, d.day, 13, 0), datetime(d.year, d.month, d.day, 18, 0))]
        progressed = False
        for ss, se in segs:
            if t >= se:
                continue
            if t < ss:
                t = ss
                progressed = True
                break
            avail = (se - t).total_seconds() / 3600.0
            if rem <= avail + 1e-9:
                return t + timedelta(hours=rem)
            rem -= avail
            t = se
            progressed = True
            break
        if not progressed:
            t = datetime(d.year, d.month, d.day) + timedelta(days=1)
    return t


# ---------------- 客户授信档案（附件02，敞口为2025-11-03基准） ----------------
# code, name, ctype, limit, occupied, terms_std, disc_cap_pct, prepay_floor_pct, contract, manager, note
CUSTOMERS = [
    ("C-1001", "童颜母婴批发城", "B端批发", 300000.00, 185000.00, 30, 8, 20, "合同有效", "周敏", "双11主力批发客户"),
    ("C-1002", "星贝儿KA经销", "KA经销", 500000.00, 310000.00, 45, 12, 15, "合同有效", "吴凯", "年框KA客户"),
    ("C-1003", "锦程母婴生活馆", "线下门店", 280000.00, 120000.00, 15, 6, 30, "合同有效", "郑爽", "新开门店首批备货"),
    ("C-1004", "悦苗婴童用品城", "B端批发", 200000.00, 150000.00, 30, 8, 20, "合同有效", "冯佳", "区域批发商"),
    ("C-1005", "蓝松母婴欧洲分销", "跨境分销", 400000.00, 260000.00, 60, 10, 25, "合同有效", "沈拓", "欧盟B2B分销"),
    ("C-1006", "小鹿家KA旗舰", "KA经销", 150000.00, 88000.00, 30, 8, 20, "合同有效", "韩冰", "单店KA"),
    ("C-1007", "乐苗母婴生活馆", "线下门店", 120000.00, 45000.00, 15, 5, 30, "合同有效", "唐静", "社区门店"),
    ("C-1008", "童趣汇批发中心", "B端批发", 250000.00, 100000.00, 30, 8, 20, "合同有效", "曹阳", "含2025-11-01回款140,000.00抵减"),
    ("C-1009", "欧贝儿跨境代采", "跨境分销", 380000.00, 95000.00, 45, 9, 20, "合同有效", "彭博", "跨境代采商"),
    ("C-10010", "幸孕宝KA连锁", "KA经销", 600000.00, 480000.00, 60, 15, 10, "合同有效", "董倩", "连锁KA"),
]
CUST = {c[0]: dict(zip(
    ["code", "name", "ctype", "limit", "occupied", "terms_std", "disc_cap", "prepay_floor",
     "contract", "manager", "note"], c)) for c in CUSTOMERS}

# ---------------- 订单草稿（附件03，12单：9新提交v1 + 3重提v2） ----------------
# no, cust, amount, disc_pct, terms_d, prepay_pct, version, submit, note, n_items_hint
ORDERS = [
    ("SO-2025-1101", "C-1001", 46800.00, 5, 30, 25, "v1", datetime(2025, 11, 3, 9, 30), "B端批发双11常规补货", 4),
    ("SO-2025-1102", "C-1002", 168000.00, 8, 45, 20, "v1", datetime(2025, 11, 3, 9, 45), "KA经销奶粉纸尿裤组合备货", 5),
    ("SO-2025-1103", "C-1003", 235000.00, 12, 60, 10, "v1", datetime(2025, 11, 3, 10, 0), "门店开业大单-条款与额度双异常", 6),
    ("SO-2025-1104", "C-1006", 52300.00, 9, 30, 20, "v1", datetime(2025, 11, 3, 10, 15), "KA折扣超限升级申请", 4),
    ("SO-2025-1105", "C-1005", 196000.00, 7, 60, 30, "v1", datetime(2025, 11, 3, 10, 30), "跨境分销欧盟备货", 5),
    ("SO-2025-1106", "C-1007", 36900.00, 4, 15, 30, "v1", datetime(2025, 11, 3, 10, 45), "门店常规进货", 4),
    ("SO-2025-1107", "C-1009", 245000.00, 8, 60, 25, "v1", datetime(2025, 11, 3, 11, 0), "跨境大额订单账期申请", 6),
    ("SO-2025-1108", "C-1004", 52400.00, 6, 30, 20, "v2", datetime(2025, 11, 3, 13, 30), "批发商重提-补合同与开票函", 4),
    ("SO-2025-1109", "C-1008", 186000.00, 5, 30, 20, "v2", datetime(2025, 11, 3, 14, 0), "批发商重提-回款后额度恢复", 5),
    ("SO-2025-1110", "C-1003", 89000.00, 5, 15, 30, "v2", datetime(2025, 11, 3, 14, 30), "门店重提-条款修正", 4),
    ("SO-2025-1111", "C-10010", 128000.00, 10, 60, 15, "v1", datetime(2025, 11, 3, 11, 15), "KA连锁季度备货", 5),
    ("SO-2025-1112", "C-1001", 58600.00, 7, 45, 25, "v1", datetime(2025, 11, 3, 11, 30), "批发城二次补货账期申请", 4),
]
ORDER = {o[0]: dict(zip(
    ["no", "cust", "amount", "disc", "terms", "prepay", "version", "submit", "note", "n"], o)) for o in ORDERS}
ORDER_SEQ = [o[0] for o in ORDERS]  # 保持草稿包顺序（=订单号升序）

# ---------------- 退回重提判例（附件04） ----------------
# no, v1_submit, reject_node, reject_date, reason_cat, reason_detail, v1_disc/terms/prepay, v1_amount, v1_occupied_snapshot, fix
RESUB = [
    ("SO-2025-1108", datetime(2025, 10, 28, 10, 0), "N1资料完整性核查", date(2025, 10, 29),
     "资料缺失", "缺加盖公章销售合同扫描件与开票信息确认函", 6, 30, 20, 52400.00, 150000.00,
     "v2已补合同扫描件与开票信息确认函"),
    ("SO-2025-1109", datetime(2025, 10, 30, 14, 0), "N2信用额度占用校验", date(2025, 10, 31),
     "额度不足", "v1时点敞口240,000.00+本单占用148,800.00=388,800.00>授信额度250,000.00", 5, 30, 20, 186000.00, 240000.00,
     "客户2025-11-01回款140,000.00，敞口降至100,000.00"),
    ("SO-2025-1110", datetime(2025, 10, 30, 11, 0), "提交受理条款预检", date(2025, 10, 31),
     "条款不合规", "折扣12%>上限6%+5pct、账期60天>常规15+30天、预付15%<下限30%-10pct三项严重越界", 12, 60, 15, 89000.00, 120000.00,
     "v2条款修正为折扣5%/账期15天/预付30%"),
]
RESUB_I = {r[0]: dict(zip(
    ["no", "v1_submit", "reject_node", "reject_date", "reason_cat", "reason_detail",
     "v1_disc", "v1_terms", "v1_prepay", "v1_amount", "v1_occupied", "fix"], r)) for r in RESUB}

# ---------------- SKU 行项目（附件03 Sheet2） ----------------
SKUS = [
    ("BB-MF-3S", "棉朵BloomBaby金装婴幼儿奶粉3段900g", "奶粉", 398.00),
    ("BB-MF-2S", "棉朵BloomBaby舒适御护奶粉2段800g", "奶粉", 428.00),
    ("BB-DP-M", "棉朵BloomBaby云感纸尿裤M码72片", "纸尿裤", 139.00),
    ("BB-DP-L", "棉朵BloomBaby云感纸尿裤L码68片", "纸尿裤", 149.00),
    ("BB-DP-XL", "棉朵BloomBaby夜用纸尿裤XL码56片", "纸尿裤", 169.00),
    ("BB-SP-R", "棉朵BloomBaby高铁米粉6月+250g", "辅食", 46.00),
    ("BB-SP-B", "棉朵BloomBaby果泥吸吸果泥12月+120g", "辅食", 35.00),
    ("BB-WH-B", "棉朵BloomBaby二合一洗发沐浴露500ml", "洗护", 72.00),
    ("BB-WI-L", "棉朵BloomBaby柔湿巾80抽×6包", "洗护", 59.00),
    ("BB-BB-B", "棉朵BloomBaby安抚棉柔巾100抽", "喂养用品", 45.00),
    ("BB-TP-S", "棉朵BloomBaby硅胶餐垫套装3件", "喂养用品", 89.00),
    ("BB-TY-R", "棉朵BloomBaby益智积木套装48粒", "玩具", 158.00),
    ("BB-SE-C", "棉朵BloomBaby安全座椅0-12岁ISOFIX", "出行装备", 2680.00),
    ("BB-PR-U", "棉朵BloomBaby高景观婴儿推车", "出行装备", 3299.00),
    ("BB-CR-W", "棉朵BloomBaby实木婴儿床白色", "出行装备", 2180.00),
]
BIG_TICKET = {"BB-SE-C", "BB-PR-U", "BB-CR-W"}


def _pick_sku(amount_left, allow_big):
    cands = [s for s in SKUS if allow_big or s[0] not in BIG_TICKET]
    # 大额尾量优先匹配高价SKU，避免小 SKU 数量爆炸
    cands.sort(key=lambda s: abs(s[3] - amount_left / 30))
    return rng.choice(cands[:4])


def _qty_range(price):
    if price >= 2000:
        return 1, 4
    if price >= 500:
        return 3, 30
    if price >= 150:
        return 10, 120
    return 30, 400


def make_lines(order_no, total, n):
    """生成 n 行行项目，行金额之和=订单总额（分位精确）。"""
    lines = []
    remaining = round(total, 2)
    allow_big = total >= 100000.00
    for i in range(n - 1):
        sku = _pick_sku(remaining, allow_big)
        lo, hi = _qty_range(sku[3])
        qty = rng.randint(lo, min(hi, max(lo, int(remaining * 0.55 / sku[3]))))
        price = round(sku[3] * rng.uniform(0.95, 1.06), 2)
        amt = round(qty * price, 2)
        if amt > remaining - 200:
            qty = min(qty, max(1, int((remaining - 200) / price)))
            amt = round(qty * price, 2)
        lines.append([order_no, i + 1, sku[0], sku[1], sku[2], qty, price, amt])
        remaining = round(remaining - amt, 2)
    # 末行：SKU×qty，单价=remaining/qty（2dp），尾差由价格调整行吸收
    sku = _pick_sku(remaining, allow_big)
    lo, hi = _qty_range(sku[3])
    qty = max(1, min(hi, int(round(remaining / sku[3]))))
    price = round(remaining / qty, 2)
    amt = round(qty * price, 2)
    diff = round(remaining - amt, 2)
    lines.append([order_no, n, sku[0], sku[1], sku[2], qty, price, amt])
    if abs(diff) >= 0.005:
        lines.append([order_no, n + 1, "BB-ADJ", "订单价格调整/抹零", "价格调整", 1, diff, diff])
    return lines


# ---------------- 计算引擎 ----------------
def credit_check_all():
    """AP-02：占用=金额×(1-预付)；同客户按订单号升序累计；返回 per-order dict。"""
    res = {}
    cum = {c: 0.0 for c in CUST}   # 批内已通过单的累计占用
    for no in ORDER_SEQ:
        o = ORDER[no]
        cust = CUST[o["cust"]]
        occ = round(o["amount"] * (1 - o["prepay"] / 100.0), 2)
        prior = cum[o["cust"]]
        total_occ = round(cust["occupied"] + prior + occ, 2)
        margin = round(cust["limit"] - total_occ, 2)
        ok = total_occ <= cust["limit"] + 1e-9
        if ok:
            cum[o["cust"]] = round(prior + occ, 2)   # 通过单计入批内占用
        res[no] = dict(occ=occ, prior=prior, total=total_occ, margin=margin, ok=ok,
                       limit=cust["limit"], base_occ=cust["occupied"])
    return res


def clause_check(no):
    """AP-03：返回 (disc_st, terms_st, prepay_st, light_n, severe_n)。"""
    o, c = ORDER[no], CUST[ORDER[no]["cust"]]
    # 折扣：>上限 且 ≤上限+5pct → 轻度；>上限+5pct → 严重；≤上限 → 合规
    if o["disc"] > c["disc_cap"] + CLAUSE_DISC_PT:
        ds = "严重越界"
    elif o["disc"] > c["disc_cap"]:
        ds = "轻度超限"
    else:
        ds = "合规"
    # 账期：>常规 且 ≤常规+30天 → 轻度；>常规+30 → 严重；≤常规 → 合规
    if o["terms"] > c["terms_std"] + CLAUSE_TERMS_D:
        ts = "严重越界"
    elif o["terms"] > c["terms_std"]:
        ts = "轻度超限"
    else:
        ts = "合规"
    # 预付：<下限-10pct → 严重；[下限-10pct, 下限) → 轻度；≥下限 → 合规
    if o["prepay"] < c["prepay_floor"] - CLAUSE_PRE_PT:
        ps = "严重越界"
    elif o["prepay"] < c["prepay_floor"]:
        ps = "轻度超限"
    else:
        ps = "合规"
    sts = [ds, ts, ps]
    light = sum(1 for s in sts if s == "轻度超限")
    severe = sum(1 for s in sts if s == "严重越界")
    return ds, ts, ps, light, severe


def base_level(amount):
    if amount < BIG_TIER_LO:
        return "L1"
    if amount < BIG_TIER_HI:
        return "L2"
    return "L3"


def build_flow(no, credit, clause):
    """返回 (nodes, status, final_level)。nodes: list of dict。"""
    o = ORDER[no]
    ds, ts, ps, light, severe = clause
    cc = credit[no]
    bl = base_level(o["amount"])
    fl = LEVEL_ORDER[min(LEVEL_ORDER.index(bl) + light, 2)] if not severe else None
    # 状态判定：严重越界或信用不通过 → 不可提交
    if severe > 0 and not cc["ok"]:
        status = "不予提交（额度不足+条款严重越界）"
    elif severe > 0:
        status = "不予提交（条款严重越界）"
    elif not cc["ok"]:
        status = "HOLD（额度不足，转授信额度调整通道）"
    else:
        status = "可提交"
    # 节点编排
    nodes = []
    nodes.append(dict(seq=0, name="提交受理", handler="订单运营专员（提交人）", level="-",
                      sla=0.0, status="已受理"))
    nodes.append(dict(seq=1, name="N1资料完整性核查", handler="订单运营专员·刘洋", level="-",
                      sla=NODE_SLA["N1"], status="通过"))
    n2_status = "通过" if cc["ok"] else "不通过→HOLD"
    nodes.append(dict(seq=2, name="N2信用额度占用校验", handler="财务信用专员·陈静", level="-",
                      sla=NODE_SLA["N2"], status=n2_status))
    if status == "可提交":
        role, name = APPROVER[fl]
        nodes.append(dict(seq=3, name=f"{fl}{role}审批", handler=f"{role}·{name}", level=fl,
                          sla=NODE_SLA[fl], status="待审批"))
    # 截止时点：顺接累加（受理即时）
    t = o["submit"]
    for nd in nodes:
        if nd["sla"] > 0:
            leave = LEAVE.get(nd["level"], set()) if nd["level"] in LEAVE else set()
            t = add_business_hours(t, nd["sla"], leave=leave)
        nd["deadline"] = t
    return nodes, status, fl, bl, light, severe


# ---------------- 运行计算 ----------------
CREDIT = credit_check_all()
CLAUSES = {no: clause_check(no) for no in ORDER_SEQ}
FLOWS = {}
for no in ORDER_SEQ:
    FLOWS[no] = build_flow(no, CREDIT, CLAUSES[no])

# ---------------- xlsx 写入辅助 ----------------
def new_sheet(wb, title, headers, rows, widths=None):
    ws = wb.create_sheet(title)
    write_title(ws, title, len(headers))
    for j, h in enumerate(headers, 1):
        ws.cell(row=2, column=j, value=h)
    style_header(ws, 2, len(headers))
    for i, r in enumerate(rows, 3):
        for j, v in enumerate(r, 1):
            ws.cell(row=i, column=j, value=v)
    if widths:
        autowidth(ws, widths)
    wrap_all(ws, 3)
    return ws


def fmt_pct_str(p):
    return f"{p}%"


# ============ 附件01 审批规则与审批链 ============
def build_att01():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ("AP-01", "金额分级审批", "订单金额（含税、折后）<50,000元→L1销售主管审批；50,000≤金额<200,000元→L2销售总监审批；金额≥200,000元→L3销售总经理审批。"),
        ("AP-02", "信用额度占用校验", "本单信用占用=订单总额×(1-预付比例)；同一客户本批次多单按订单号升序累计占用；在途应收敞口+累计占用≤授信额度→通过；不通过→HOLD转授信额度调整通道，不进入分级审批。"),
        ("AP-03", "特殊条款两级判定", "轻度超限（每项+1级、封顶L3）：折扣率>客户折扣上限且≤上限+5个百分点；账期>客户常规账期且≤常规+30天；预付比例<客户预付下限且≥下限-10个百分点。严重越界（不得提交）：折扣率>上限+5pct、或账期>常规+30天、或预付<下限-10pct，任一即触发。"),
        ("AP-04", "多项触发叠加", "每项轻度超限条款独立计数，最终层级=min(基准层级+触发项数, L3)；严重越界不计升级项数，直接判定不可提交。"),
        ("AP-05", "退回与重提", "退回原因三类：资料缺失/额度不足/条款不合规。重提版次递增（v1→v2…）、须修复对应退回原因、重新走完整审批链、SLA自重提时点重算；v1退回记录保留衔接。"),
        ("AP-06", "审批流转记录", "每单记录：节点序/节点名/处理人/审批层级/SLA时限/节点截止时点/节点状态；不可提交单流转止于阻断节点。"),
        ("AP-07", "不可提交订单处置", "信用校验不通过→HOLD并转授信额度调整申请；条款严重越界→退回客户修正条款后重提；两类阻断并存时并列列示阻断原因。"),
        ("AP-08", "口径说明", "订单金额=含税订单总额（折后）；信用占用按赊销部分（1-预付比例）计，预付100%或现结订单占用为0；预付比例等于下限视为合规；敞口基准日=2025-11-03。"),
    ]
    new_sheet(wb, "审批规则总表", ["规则编号", "规则名称", "规则内容"], rules,
              [10, 16, 110])
    nodes = [
        ("N0", "提交受理", "订单运营专员（提交人）", "-", 0, "即时受理，不计SLA"),
        ("N1", "资料完整性核查", "订单运营专员·刘洋", "-", 4, "合同/资质/开票信息/订单明细必备资料核对；重提单核验补件"),
        ("N2", "信用额度占用校验", "财务信用专员·陈静", "-", 8, "按AP-02复核敞口+累计占用；不通过→HOLD"),
        ("N3-L1", "主管审批", "销售主管·王磊", "L1", 24, "金额<50,000元或升级至L1的订单"),
        ("N3-L2", "总监审批", "销售总监·李明", "L2", 48, "金额50,000~200,000元或升级至L2的订单"),
        ("N3-L3", "总经理审批", "销售总经理·张伟", "L3", 72, "金额≥200,000元或升级至L3的订单；2025-11-04休假"),
    ]
    new_sheet(wb, "节点与SLA参数", ["节点", "节点名称", "处理人", "审批层级", "SLA（工作小时）", "说明"],
              nodes, [10, 18, 22, 10, 14, 60])
    ret = [
        ("资料缺失", "合同/资质/开票信息/订单明细等必备资料不全", "补齐全部必备资料扫描件后重提，N1节点重新核验"),
        ("额度不足", "在途敞口+本单占用>授信额度", "客户回款降敞口、压缩订单金额或先办授信额度调整，N2节点重新校验"),
        ("条款不合规", "折扣/账期/预付任一条款严重越界", "条款修正至常规范围或申请特批后重提，受理预检重新判定"),
    ]
    new_sheet(wb, "退回原因与重提要求", ["退回原因分类", "典型情形", "重提要求"], ret, [14, 50, 60])
    wb.save(os.path.join(ATT, "附件01_销售订单审批规则与审批链.xlsx"))


# ============ 附件02 客户授信与账期档案 ============
def build_att02():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rows = []
    for c in CUST.values():
        rows.append([c["code"], c["name"], c["ctype"], c["limit"], c["occupied"],
                     c["terms_std"], c["disc_cap"], c["prepay_floor"], c["contract"],
                     c["manager"], c["note"]])
    new_sheet(wb, "客户授信档案",
              ["客户编码", "客户名称", "客户类型", "授信额度（元）", "在途应收敞口-基准日2025-11-03（元）",
               "常规账期（天）", "折扣上限（%）", "预付下限（%）", "合同状态", "客户经理", "备注"],
              rows, [10, 18, 10, 14, 22, 12, 12, 12, 10, 10, 40])
    pol = [
        ("口径", "敞口=截至2025-11-03在途应收账款余额；授信额度为授信协议约定上限；常规账期为合同约定结算账期；折扣上限为该客户等级可享最大折扣；预付下限为赊销订单最低预付比例。"),
        ("类型说明", "B端批发=批发市场/批发城客户；KA经销=关键客户年度经销；线下门店=单店/社区门店进货；跨境分销=海外或跨境分销客户。"),
        ("校验口径", "本单信用占用=订单总额×(1-预付比例)；同一客户本批次多单按订单号升序累计占用；敞口+累计占用≤授信额度为通过。"),
        ("条款口径", "折扣率/账期/预付比例任一偏离客户档案参数即进入AP-03两级判定；等于上限/下限视为合规。"),
    ]
    new_sheet(wb, "折扣与账期政策说明", ["项目", "说明"], pol, [14, 110])
    wb.save(os.path.join(ATT, "附件02_客户授信与账期档案.xlsx"))


# ============ 附件03 双11订单草稿包 ============
def build_att03():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rows, items = [], []
    for no in ORDER_SEQ:
        o = ORDER[no]
        c = CUST[o["cust"]]
        prepay_amt = round(o["amount"] * o["prepay"] / 100.0, 2)
        rows.append([no, o["cust"], c["name"], c["ctype"], o["amount"], o["disc"],
                     o["terms"], o["prepay"], prepay_amt, o["version"],
                     o["submit"].strftime("%Y-%m-%d %H:%M"), o["note"]])
        items.extend(make_lines(no, o["amount"], o["n"]))
    new_sheet(wb, "订单草稿总表",
              ["订单号", "客户编码", "客户名称", "客户类型", "订单金额（含税，元）", "折扣率（%）",
               "账期（天）", "预付比例（%）", "预付金额（元）", "版本", "提交时点", "申请备注"],
              rows, [14, 10, 18, 10, 16, 10, 10, 12, 14, 8, 18, 40])
    new_sheet(wb, "行项目明细",
              ["订单号", "行号", "SKU", "品名", "品类", "数量", "含税单价（元）", "行金额（元）"],
              items, [14, 6, 12, 40, 10, 8, 12, 12])
    # 行金额合计校验
    from collections import defaultdict
    s = defaultdict(float)
    for it in items:
        s[it[0]] += it[7]
    for no in ORDER_SEQ:
        assert abs(s[no] - ORDER[no]["amount"]) < 0.005, f"{no} 行合计{sum(1 for i in items if i[0]==no)}={s[no]} != {ORDER[no]['amount']}"
    wb.save(os.path.join(ATT, "附件03_双11订单草稿包.xlsx"))
    return items


# ============ 附件04 审批历史与退回记录 ============
def build_att04():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rows = []
    for r in RESUB_I.values():
        rows.append([r["no"], "v1", r["v1_submit"].strftime("%Y-%m-%d %H:%M"), r["reject_node"],
                     r["reject_date"].isoformat(), r["reason_cat"], r["reason_detail"],
                     "订单运营专员"])
    new_sheet(wb, "退回记录",
              ["订单号", "版本", "v1提交时点", "退回节点", "退回日期", "退回原因分类", "退回原因明细", "处理人"],
              rows, [14, 8, 18, 20, 12, 12, 70, 14])
    snap = []
    for r in RESUB_I.values():
        o = ORDER[r["no"]]
        c = CUST[o["cust"]]
        occ = round(r["v1_amount"] * (1 - r["v1_prepay"] / 100.0), 2)
        tot = round(r["v1_occupied"] + occ, 2)
        snap.append([r["no"], r["v1_amount"], r["v1_disc"], r["v1_terms"], r["v1_prepay"],
                     r["v1_occupied"], occ, tot, c["limit"],
                     "通过" if tot <= c["limit"] else "不通过", r["reason_cat"]])
    new_sheet(wb, "v1条款与敞口快照",
              ["订单号", "v1订单金额（元）", "v1折扣率（%）", "v1账期（天）", "v1预付比例（%）",
               "v1时点敞口（元）", "v1本单占用（元）", "v1校验合计（元）", "授信额度（元）",
               "v1信用校验", "v1退回原因分类"],
              snap, [14, 16, 12, 12, 14, 16, 14, 16, 14, 12, 16])
    pay = [
        ["PAY-2025-1101", "C-1008", "童趣汇批发中心", "应收账款回款", 140000.00,
         "2025-11-01", "财务共享中心", "v1额度不足退回后客户提前回款，敞口由240,000.00降至100,000.00"],
    ]
    new_sheet(wb, "回款流水",
              ["回款单号", "客户编码", "客户名称", "款项类型", "金额（元）", "到账日期", "经办", "备注"],
              pay, [16, 10, 18, 14, 14, 12, 14, 60])
    wb.save(os.path.join(ATT, "附件04_审批历史与退回记录.xlsx"))


# ============ 附件05 审批人与SLA参数 ============
def build_att05():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ppl = [
        ("N1", "资料完整性核查", "订单运营专员", "刘洋", 4, "工作日9:00-18:00", "无"),
        ("N2", "信用额度占用校验", "财务信用专员", "陈静", 8, "工作日9:00-18:00", "无"),
        ("L1", "主管审批", "销售主管", "王磊", 24, "工作日9:00-18:00", "无"),
        ("L2", "总监审批", "销售总监", "李明", 48, "工作日9:00-18:00", "无"),
        ("L3", "总经理审批", "销售总经理", "张伟", 72, "工作日9:00-18:00", "2025-11-04全天休假"),
    ]
    new_sheet(wb, "审批人名册", ["节点", "节点名称", "岗位", "姓名", "SLA（工作小时）", "工作时段", "假期"],
              ppl, [8, 20, 14, 10, 14, 18, 22])
    sla = [
        ("工作时间口径", "工作日（周一至周五）9:00-12:00、13:00-18:00，共8工作小时/日；周末与审批人假期不计入SLA"),
        ("节点SLA", "N1资料核查4h + N2信用校验8h + 审批（L1 24h/L2 48h/L3 72h），节点截止时点自提交时点起按工作时间顺接累加"),
        ("总SLA", "L1单合计36工作小时、L2单合计60工作小时、L3单合计84工作小时；不可提交单流转止于N2，计12工作小时"),
        ("重提口径", "重提单v2自重提时点重算SLA并重走完整链路；v1退回记录保留衔接"),
        ("休假剔除", "张伟（L3）2025-11-04休假，其审批节点SLA时钟在该日不走表"),
    ]
    new_sheet(wb, "SLA参数表", ["项目", "参数"], sla, [16, 110])
    cal = []
    d = date(2025, 11, 3)
    while d <= date(2025, 11, 17):
        wd = "工作日" if _workday(d) else "周末"
        note = "张伟休假" if d == date(2025, 11, 4) else ""
        cal.append([d.isoformat(), "周" + "一二三四五六日"[d.weekday()], wd, note])
        d += timedelta(days=1)
    new_sheet(wb, "工作日历与假期", ["日期", "星期", "类型", "备注"], cal, [12, 10, 10, 20])
    wb.save(os.path.join(ATT, "附件05_审批人与SLA参数.xlsx"))


# ============ 交付物 ============
def build_deliverable(items):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    # Sheet1 结论总览
    rows = []
    for no in ORDER_SEQ:
        o, c = ORDER[no], CUST[ORDER[no]["cust"]]
        nodes, status, fl, bl, light, severe = FLOWS[no]
        cc, cl = CREDIT[no], CLAUSES[no]
        chain = "→".join(n["name"] for n in nodes)
        sla_total = round(sum(n["sla"] for n in nodes), 1)
        rows.append([no, o["cust"], c["name"], c["ctype"], o["amount"], o["version"],
                     o["submit"].strftime("%Y-%m-%d %H:%M"),
                     "通过", "通过" if cc["ok"] else "不通过",
                     f"{cl[0]}/{cl[1]}/{cl[2]}", bl, light, fl or "-", chain, status,
                     sla_total, nodes[-1]["deadline"].strftime("%Y-%m-%d %H:%M")])
    new_sheet(wb, "审批提交结论总览",
              ["订单号", "客户编码", "客户名称", "客户类型", "订单金额（含税，元）", "版本", "提交时点",
               "资料核查", "信用校验", "条款判定(折扣/账期/预付)", "基准层级", "升级项数",
               "最终审批层级", "审批链", "提交状态", "总SLA（工作小时）", "预计完成时点"],
              rows, [14, 10, 18, 10, 15, 7, 17, 9, 9, 22, 10, 9, 12, 46, 26, 13, 17])
    # Sheet2 逐单审批流转安排
    rows = []
    for no in ORDER_SEQ:
        for nd in FLOWS[no][0]:
            rows.append([no, ORDER[no]["version"], nd["seq"], nd["name"], nd["handler"],
                         nd["level"], nd["sla"], nd["deadline"].strftime("%Y-%m-%d %H:%M"), nd["status"]])
    new_sheet(wb, "逐单审批流转安排",
              ["订单号", "版本", "节点序", "节点名", "处理人", "审批层级", "SLA（工作小时）",
               "节点截止时点", "节点状态"],
              rows, [14, 7, 8, 22, 20, 10, 13, 18, 14])
    # Sheet3 信用额度占用校验明细
    rows = []
    for no in ORDER_SEQ:
        o, c = ORDER[no], CUST[ORDER[no]["cust"]]
        cc = CREDIT[no]
        prior_txt = f"{cc['prior']:,.2f}" if cc["prior"] else "0.00"
        rows.append([no, o["cust"], c["name"], cc["limit"], cc["base_occ"], cc["occ"],
                     cc["prior"], cc["total"], cc["margin"], "通过" if cc["ok"] else "不通过",
                     "敞口+前序占用+本单占用" if cc["prior"] else "敞口+本单占用"])
    new_sheet(wb, "信用额度占用校验明细",
              ["订单号", "客户编码", "客户名称", "授信额度（元）", "在途敞口（元）", "本单信用占用（元）",
               "批内前序累计占用（元）", "占用后敞口合计（元）", "额度余量（元）", "校验结论", "占用口径"],
              rows, [14, 10, 18, 14, 14, 16, 18, 18, 14, 10, 26])
    # Sheet4 特殊条款判定明细
    rows = []
    for no in ORDER_SEQ:
        o, c = ORDER[no], CUST[ORDER[no]["cust"]]
        ds, ts, ps, light, severe = CLAUSES[no]
        concl = "严重越界-不得提交" if severe else ("轻度超限-触发升级" if light else "合规")
        rows.append([no, o["cust"], o["disc"], c["disc_cap"], ds,
                     o["terms"], c["terms_std"], ts, o["prepay"], c["prepay_floor"], ps,
                     light, severe, concl])
    new_sheet(wb, "特殊条款判定明细",
              ["订单号", "客户编码", "折扣率(%)", "折扣上限(%)", "折扣判定",
               "账期(天)", "常规账期(天)", "账期判定", "预付比例(%)", "预付下限(%)", "预付判定",
               "轻度超限项数", "严重越界项数", "条款结论"],
              rows, [14, 10, 11, 12, 11, 10, 13, 11, 12, 12, 11, 13, 13, 20])
    # Sheet5 退回重提判例处理
    rows = []
    for r in RESUB_I.values():
        no = r["no"]
        o, c = ORDER[no], CUST[ORDER[no]["cust"]]
        occ = round(r["v1_amount"] * (1 - r["v1_prepay"] / 100.0), 2)
        v1_tot = round(r["v1_occupied"] + occ, 2)
        nodes, status, fl, bl, light, severe = FLOWS[no]
        rows.append([no, "v1", r["v1_submit"].strftime("%Y-%m-%d %H:%M"), r["reject_node"],
                     r["reject_date"].isoformat(), r["reason_cat"], r["reason_detail"],
                     r["v1_disc"], r["v1_terms"], r["v1_prepay"], r["v1_amount"],
                     r["v1_occupied"], occ, v1_tot, c["limit"],
                     o["version"], o["disc"], o["terms"], o["prepay"],
                     o["submit"].strftime("%Y-%m-%d %H:%M"), r["fix"], status, fl or "-"])
    new_sheet(wb, "退回重提判例处理",
              ["订单号", "历史版本", "v1提交时点", "v1退回节点", "v1退回日期", "退回原因分类", "退回原因明细",
               "v1折扣率(%)", "v1账期(天)", "v1预付比例(%)", "v1订单金额(元)", "v1时点敞口(元)",
               "v1本单占用(元)", "v1校验合计(元)", "授信额度(元)",
               "重提版本", "v2折扣率(%)", "v2账期(天)", "v2预付比例(%)", "v2重提时点",
               "修复核对", "v2流转结论", "v2最终层级"],
              rows, [14, 12, 16, 14, 12, 14, 16, 14, 14, 14, 12, 14, 30, 16, 30, 12, 12])
    # Sheet6 口径与规则说明
    notes = [
        ("基准日", "审批基准日=2025-11-03（周一），双11备货窗口2025-11-08~12-25"),
        ("金额口径", "订单金额=含税订单总额（折后）；金额分级界点50,000/200,000元，边界值50,000属L2、200,000属L3"),
        ("信用占用", "本单信用占用=订单总额×(1-预付比例)；同一客户本批次多单按订单号升序累计占用（通过单计入）；敞口基准日2025-11-03"),
        ("条款判定", "轻度超限区间：折扣(上限,上限+5pct]、账期(常规,常规+30天]、预付[下限-10pct,下限)；严重越界=任一条款超出升级区间；等于上限/下限视为合规"),
        ("升级规则", "每项轻度超限条款+1级、封顶L3；严重越界不进入升级直接判不可提交"),
        ("SLA口径", "工作时间=工作日9:00-12:00/13:00-18:00共8h/日；节点截止=前序截止+本节点SLA顺接累加；张伟2025-11-04休假不计入其节点时钟；重提单自重提时点重算"),
        ("阻断处置", "额度不足→HOLD转授信额度调整通道；条款严重越界→退回客户修正条款；双重阻断并列列示"),
        ("重提衔接", "v1退回记录（节点/日期/原因/敞口快照）保留，v2重走完整链路，版次v1→v2递增"),
    ]
    new_sheet(wb, "口径与规则说明", ["项目", "说明"], notes, [16, 110])
    wb.save(os.path.join(DEL, "双11销售订单审批提交与流转安排表.xlsx"))


# ============ stats.json ============
def build_stats(items):
    lvl = {"L1": 0, "L2": 0, "L3": 0}
    status_cnt = {}
    per_order = {}
    for no in ORDER_SEQ:
        nodes, status, fl, bl, light, severe = FLOWS[no]
        cc, cl = CREDIT[no], CLAUSES[no]
        status_cnt[status] = status_cnt.get(status, 0) + 1
        if fl:
            lvl[fl] += 1
        per_order[no] = {
            "amount": ORDER[no]["amount"], "version": ORDER[no]["version"],
            "credit_ok": cc["ok"], "occ": cc["occ"], "total_occ": cc["total"],
            "margin": cc["margin"], "base_level": bl, "light": light, "severe": severe,
            "final_level": fl, "status": status,
            "sla_hours": round(sum(n["sla"] for n in nodes), 1),
            "finish": nodes[-1]["deadline"].strftime("%Y-%m-%d %H:%M"),
        }
    stats = {
        "tid": TID, "base_date": "2025-11-03", "base_weekday": "周一",
        "campaign": "双11备货窗口2025-11-08~12-25",
        "orders_total": len(ORDER_SEQ),
        "orders_new": sum(1 for n in ORDER_SEQ if ORDER[n]["version"] == "v1"),
        "orders_resubmit": sum(1 for n in ORDER_SEQ if ORDER[n]["version"] == "v2"),
        "docs_check": {"pass": len(ORDER_SEQ)},
        "credit": {
            "pass": sum(1 for n in ORDER_SEQ if CREDIT[n]["ok"]),
            "fail": [n for n in ORDER_SEQ if not CREDIT[n]["ok"]],
            "formula": "占用=订单总额×(1-预付比例)；同客户按订单号升序累计",
            "tight_margins": {n: CREDIT[n]["margin"] for n in ORDER_SEQ
                              if CREDIT[n]["ok"] and CREDIT[n]["margin"] < 15000},
        },
        "clauses": {
            "clean": sum(1 for n in ORDER_SEQ if CLAUSES[n][4] == 0 and CLAUSES[n][3] == 0),
            "light_escalated": [n for n in ORDER_SEQ if CLAUSES[n][3] > 0],
            "severe": [n for n in ORDER_SEQ if CLAUSES[n][4] > 0],
            "escalation_areas": {n: [CLAUSES[n][0], CLAUSES[n][1], CLAUSES[n][2]] for n in ORDER_SEQ},
        },
        "levels": {"L1": lvl["L1"], "L2": lvl["L2"], "L3": lvl["L3"],
                   "submittable": sum(lvl.values()), "blocked": len(ORDER_SEQ) - sum(lvl.values())},
        "sla_hours": {"N1": 4, "N2": 8, "L1": 24, "L2": 48, "L3": 72,
                      "total": {"L1": 36, "L2": 60, "L3": 84, "blocked": 12}},
        "work_calendar": "工作日9:00-12:00/13:00-18:00共8h/日；张伟2025-11-04休假",
        "resubmit_cases": [
            {"no": r["no"], "reason": r["reason_cat"], "reject_node": r["reject_node"],
             "reject_date": r["reject_date"].isoformat(), "fix": r["fix"]} for r in RESUB_I.values()],
        "per_order": per_order,
        "line_items_total": len(items),
    }
    with open(os.path.join(TMP, "stats.json"), "w") as f:
        json.dump(stats, f, ensure_ascii=False, indent=1)
    return stats


def main():
    items = build_att03()          # 先生成行项目（内部有合计断言）
    build_att01()
    build_att02()
    build_att04()
    build_att05()
    build_deliverable(items)
    stats = build_stats(items)
    print(f"{TID}: 附件5+交付物1+stats.json 完成")
    print(f"  订单{stats['orders_total']}（新{stats['orders_new']}/重提{stats['orders_resubmit']}）"
          f" 信用通过{stats['credit']['pass']}/不通过{len(stats['credit']['fail'])}"
          f" 层级L1={stats['levels']['L1']} L2={stats['levels']['L2']} L3={stats['levels']['L3']}"
          f" 阻断={stats['levels']['blocked']} 行项目={stats['line_items_total']}")


if __name__ == "__main__":
    main()
