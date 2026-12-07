#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
tid=7709037508731359017 匹配交易处置规则（P2，meta_hit=false）
场景：棉朵BloomBaby 风控运营组处置基准日2025-11-20，对2025-11-18~11-20
      国内全渠道（自营APP/自营小程序/天猫旗舰店/抖音小店/快手小店/线下门店）
      24笔交易执行处置规则库匹配引擎（国内通用口径，不含跨境/保税/直邮/海外支付）。
规则体系DL-01~13：名单类(DL-01黑名单→拦截/DL-02可疑→复核)、金额类
      (DL-03≥5000→拦截/DL-04≥2000→复核/DL-05高客单品类≥1500→限额)、
      行为类(DL-06近24h≥5单→延迟/DL-07深夜批量→观察/DL-08跨省收货→观察)、
      新客类(DL-09首单≥800→复核/DL-10首单≥2000→拦截)、支付类(DL-11新绑<7天→限额)、
      历史类(DL-12退款率>20%→限额/DL-13纠纷≥1→复核)。
仲裁AR-01~04：剔除豁免后取严厉度最高(拦截5>延迟4>复核3>限额2>观察1)；
      豁免EX-01 VIP→观察类DL-07/08、EX-02申诉通过≤90天→历史类DL-12/13，
      拦截类永不豁免；全豁免/零命中→无处置。
判例：8条豁免命中(VIP观察4+申诉历史4)+1条豁免不适用(B-4002申诉97天>90)；
      8笔冲突仲裁判例；边界=恰5单触发/恰4不触发、退款率恰20.0%不触发、
      注册恰7天不触发、深夜须0-6点且当日≥3单。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。
所有关键数字由本脚本从生成数据重算写入 stats.json，不硬编码。
"""
import json
import os
import sys
from datetime import date, timedelta

sys.dont_write_bytecode = True
import openpyxl  # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import style_header, autowidth, wrap_all, write_title  # noqa: E402

TID = "7709037508731359017"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

BRAND = "棉朵BloomBaby"
BASE_DATE = date(2025, 11, 20)          # 处置基准日（周四）
APPEAL_WINDOW_DAYS = 90                # 申诉通过豁免窗口（含当日）

# 严厉度序：动作 -> rank（从严到宽）
ACTION_RANK = {"拦截": 5, "延迟结算": 4, "人工复核": 3, "限额": 2, "观察": 1}
ACTION_ORDER = ["拦截", "延迟结算", "人工复核", "限额", "观察"]
HIGH_TICKET_CATS = {"奶粉", "出行装备"}   # DL-05 高客单品类
NIGHT_HOURS = range(0, 6)                 # DL-07 深夜时段 [00:00,06:00)

# ---------------- 处置规则库 DL-01~13（附件01） ----------------
# rid, 名称, 触发条件(判定函数key), 处置动作, 严厉度, 豁免类别(none/observe/history), 版本, 生效日期
RULES = [
    ("DL-01", "黑名单拦截", "blacklist", "拦截", 5, "none", "v1.2", "2025-11-01"),
    ("DL-02", "可疑名单复核", "suspicious", "人工复核", 3, "none", "v1.2", "2025-11-01"),
    ("DL-03", "高危金额拦截", "amt5000", "拦截", 5, "none", "v1.2", "2025-11-01"),
    ("DL-04", "大额人工复核", "amt2000", "人工复核", 3, "none", "v1.2", "2025-11-01"),
    ("DL-05", "高客单品类限额", "highticket", "限额", 2, "none", "v1.2", "2025-11-01"),
    ("DL-06", "高频下单延迟", "freq24h", "延迟结算", 4, "none", "v1.2", "2025-11-01"),
    ("DL-07", "深夜批量观察", "nightbatch", "观察", 1, "observe", "v1.2", "2025-11-01"),
    ("DL-08", "跨省收货观察", "crossprov", "观察", 1, "observe", "v1.2", "2025-11-01"),
    ("DL-09", "新客首单复核", "newcust800", "人工复核", 3, "none", "v1.2", "2025-11-01"),
    ("DL-10", "新客首单拦截", "newcust2000", "拦截", 5, "none", "v1.2", "2025-11-01"),
    ("DL-11", "新绑支付限额", "newpay", "限额", 2, "none", "v1.2", "2025-11-01"),
    ("DL-12", "高退款率限额", "refundrate", "限额", 2, "history", "v1.2", "2025-11-01"),
    ("DL-13", "历史纠纷复核", "disputes", "人工复核", 3, "history", "v1.2", "2025-11-01"),
]
RULE = {r[0]: dict(zip(
    ["rid", "name", "cond", "action", "rank", "exempt_cls", "ver", "eff"], r))
    for r in RULES}
RULE_ORDER = [r[0] for r in RULES]

# 规则触发条件文字（附件01展示用）
COND_TEXT = {
    "blacklist": "买家ID∈交易黑名单（附件03）",
    "suspicious": "买家ID∈可疑名单（附件03）",
    "amt5000": "单笔金额≥5000元",
    "amt2000": "单笔金额≥2000元",
    "highticket": "品类∈{奶粉,出行装备}且单笔金额≥1500元",
    "freq24h": "买家近24h成交订单数≥5单（含本笔）",
    "nightbatch": "下单时间∈[00:00,06:00)且买家当日订单数≥3单（含本笔）",
    "crossprov": "收货省份≠买家常用收货省份且单笔金额≥300元",
    "newcust800": "买家注册<7天且为首单（历史成交0单）且单笔金额≥800元",
    "newcust2000": "买家注册<7天且为首单（历史成交0单）且单笔金额≥2000元",
    "newpay": "支付方式绑定<7天且单笔金额≥500元",
    "refundrate": "买家近90天退款率>20%",
    "disputes": "买家历史交易纠纷/拒付次数≥1次",
}

# ---------------- 买家画像（附件02 sheet2） ----------------
# buyer -> dict(register_days, hist_orders, refund_rate_pct, disputes_cnt,
#               vip, appeal_status, appeal_date, usual_province, note)
BUYERS = {
    "B-1001": dict(register_days=400, hist_orders=12, refund_rate_pct=2.0,
                   disputes_cnt=0, vip="否", appeal_status="无", appeal_date=None,
                   usual_province="浙江", note="常规复购买家"),
    "B-1002": dict(register_days=200, hist_orders=8, refund_rate_pct=5.0,
                   disputes_cnt=0, vip="否", appeal_status="无", appeal_date=None,
                   usual_province="江苏", note="常规买家"),
    "B-1003": dict(register_days=5, hist_orders=0, refund_rate_pct=0.0,
                   disputes_cnt=0, vip="否", appeal_status="无", appeal_date=None,
                   usual_province="广东", note="新注册买家（首单）"),
    "B-1004": dict(register_days=3, hist_orders=0, refund_rate_pct=0.0,
                   disputes_cnt=0, vip="否", appeal_status="无", appeal_date=None,
                   usual_province="四川", note="新注册买家（首单）"),
    "B-1005": dict(register_days=600, hist_orders=30, refund_rate_pct=8.0,
                   disputes_cnt=0, vip="否", appeal_status="无", appeal_date=None,
                   usual_province="浙江", note="高频复购买家"),
    "B-1006": dict(register_days=500, hist_orders=25, refund_rate_pct=6.0,
                   disputes_cnt=0, vip="否", appeal_status="无", appeal_date=None,
                   usual_province="浙江", note="常规买家"),
    "B-1007": dict(register_days=350, hist_orders=15, refund_rate_pct=12.0,
                   disputes_cnt=0, vip="否", appeal_status="无", appeal_date=None,
                   usual_province="湖北", note="常规买家"),
    "B-1008": dict(register_days=280, hist_orders=10, refund_rate_pct=20.0,
                   disputes_cnt=0, vip="否", appeal_status="无", appeal_date=None,
                   usual_province="河南", note="退款率边界值买家"),
    "B-1009": dict(register_days=450, hist_orders=20, refund_rate_pct=25.0,
                   disputes_cnt=0, vip="否", appeal_status="无", appeal_date=None,
                   usual_province="河北", note="高退款率买家"),
    "B-1010": dict(register_days=380, hist_orders=18, refund_rate_pct=10.0,
                   disputes_cnt=2, vip="否", appeal_status="无", appeal_date=None,
                   usual_province="山东", note="有历史纠纷买家"),
    "B-1011": dict(register_days=60, hist_orders=6, refund_rate_pct=15.0,
                   disputes_cnt=0, vip="否", appeal_status="无", appeal_date=None,
                   usual_province="福建", note="可疑名单买家"),
    "B-1012": dict(register_days=7, hist_orders=0, refund_rate_pct=0.0,
                   disputes_cnt=0, vip="否", appeal_status="无", appeal_date=None,
                   usual_province="重庆", note="新注册买家（注册恰7天边界）"),
    "B-1013": dict(register_days=320, hist_orders=14, refund_rate_pct=4.0,
                   disputes_cnt=0, vip="否", appeal_status="无", appeal_date=None,
                   usual_province="安徽", note="常规买家"),
    "B-1014": dict(register_days=290, hist_orders=9, refund_rate_pct=7.0,
                   disputes_cnt=0, vip="否", appeal_status="无", appeal_date=None,
                   usual_province="浙江", note="常规买家"),
    "B-2001": dict(register_days=90, hist_orders=5, refund_rate_pct=8.0,
                   disputes_cnt=0, vip="否", appeal_status="无", appeal_date=None,
                   usual_province="辽宁", note="交易黑名单买家（确认盗刷）"),
    "B-2002": dict(register_days=45, hist_orders=4, refund_rate_pct=18.0,
                   disputes_cnt=0, vip="否", appeal_status="无", appeal_date=None,
                   usual_province="云南", note="可疑名单买家"),
    "B-3001": dict(register_days=800, hist_orders=60, refund_rate_pct=3.0,
                   disputes_cnt=0, vip="是", appeal_status="无", appeal_date=None,
                   usual_province="浙江", note="VIP白名单买家"),
    "B-3002": dict(register_days=700, hist_orders=45, refund_rate_pct=5.0,
                   disputes_cnt=0, vip="是", appeal_status="无", appeal_date=None,
                   usual_province="江苏", note="VIP白名单买家"),
    "B-3003": dict(register_days=650, hist_orders=50, refund_rate_pct=4.0,
                   disputes_cnt=0, vip="是", appeal_status="无", appeal_date=None,
                   usual_province="广东", note="VIP白名单买家"),
    "B-4001": dict(register_days=500, hist_orders=22, refund_rate_pct=30.0,
                   disputes_cnt=1, vip="否", appeal_status="申诉通过",
                   appeal_date="2025-10-25", usual_province="湖南",
                   note="已申诉通过买家（距基准日26天）"),
    "B-4002": dict(register_days=480, hist_orders=19, refund_rate_pct=22.0,
                   disputes_cnt=0, vip="否", appeal_status="申诉通过",
                   appeal_date="2025-08-15", usual_province="广西",
                   note="已申诉通过买家（距基准日97天>90天窗口）"),
    "B-4003": dict(register_days=460, hist_orders=16, refund_rate_pct=28.0,
                   disputes_cnt=1, vip="否", appeal_status="申诉通过",
                   appeal_date="2025-09-10", usual_province="贵州",
                   note="已申诉通过买家（距基准日71天）"),
}

# 名单归属（附件03）：buyer_id -> 名单类别
BLACKLIST = {"B-2001": "确认盗刷团伙关联账号"}
SUSPICIOUS = {"B-2002": "羊毛党疑似账号", "B-1011": "批量退货异常账号"}
VIP_LIST = {"B-3001": "钻石会员·累计消费12.6万", "B-3002": "铂金会员·累计消费8.2万",
            "B-3003": "钻石会员·累计消费15.1万"}
APPEAL_LIST = {"B-4001": ("2025-10-25", "恶意退款申诉核实非本人"),
               "B-4002": ("2025-08-15", "账号接管申诉核实非本人"),
               "B-4003": ("2025-09-10", "恶意退款申诉核实非本人")}

# ---------------- 交易批次（附件02 sheet1） ----------------
# tx -> dict(buyer, channel, pay, pay_bind_days, cat, amount, time, ship_prov,
#            orders_24h, orders_today)
CHANNELS = ["自营APP", "自营小程序", "天猫旗舰店", "抖音小店", "快手小店", "线下门店"]
TXS = [
    # tx_id, buyer, channel, pay, card_bind_days, cat, amount, time, ship_prov, o24h, today
    ("TX-20251118-001", "B-1001", "自营APP", "微信支付", 400, "纸尿裤", 268.00,
     "2025-11-18 14:20", "浙江", 2, 1),
    ("TX-20251118-002", "B-1002", "天猫旗舰店", "支付宝", 200, "奶粉", 458.00,
     "2025-11-18 10:05", "江苏", 6, 2),
    ("TX-20251118-003", "B-2001", "抖音小店", "花呗", 90, "纸尿裤", 199.00,
     "2025-11-18 20:15", "辽宁", 1, 1),
    ("TX-20251118-004", "B-2002", "快手小店", "微信支付", 45, "玩具", 320.00,
     "2025-11-18 09:40", "云南", 5, 2),
    ("TX-20251119-005", "B-1003", "自营小程序", "支付宝", 5, "奶粉", 950.00,
     "2025-11-19 15:30", "广东", 1, 1),
    ("TX-20251119-006", "B-1004", "自营APP", "微信支付", 3, "出行装备", 2600.00,
     "2025-11-19 11:00", "四川", 1, 1),
    ("TX-20251119-007", "B-1005", "天猫旗舰店", "信用卡", 600, "奶粉", 5200.00,
     "2025-11-19 16:45", "浙江", 3, 1),
    ("TX-20251119-008", "B-1006", "抖音小店", "支付宝", 500, "玩具", 2100.00,
     "2025-11-19 19:20", "浙江", 2, 1),
    ("TX-20251120-009", "B-1007", "自营APP", "微信支付", 350, "纸尿裤", 299.00,
     "2025-11-20 08:15", "湖北", 5, 3),
    ("TX-20251120-010", "B-1008", "天猫旗舰店", "支付宝", 280, "纸尿裤", 188.00,
     "2025-11-20 10:30", "河南", 4, 1),
    ("TX-20251120-011", "B-1009", "自营APP", "微信支付", 420, "奶粉", 366.00,
     "2025-11-20 13:00", "河北", 2, 1),
    ("TX-20251120-012", "B-1010", "快手小店", "微信支付", 380, "洗护", 89.00,
     "2025-11-20 15:40", "山东", 1, 1),
    ("TX-20251119-013", "B-3001", "自营APP", "微信支付", 800, "纸尿裤", 299.00,
     "2025-11-19 01:30", "浙江", 1, 3),
    ("TX-20251119-014", "B-3001", "自营APP", "支付宝", 800, "奶粉", 520.00,
     "2025-11-19 02:10", "浙江", 6, 4),
    ("TX-20251120-015", "B-3002", "天猫旗舰店", "信用卡", 700, "出行装备", 1580.00,
     "2025-11-20 03:00", "广东", 2, 2),
    ("TX-20251120-016", "B-4001", "自营小程序", "支付宝", 500, "纸尿裤", 276.00,
     "2025-11-20 09:00", "湖南", 1, 1),
    ("TX-20251120-017", "B-4002", "天猫旗舰店", "微信支付", 450, "奶粉", 342.00,
     "2025-11-20 11:20", "广西", 5, 2),
    ("TX-20251120-018", "B-4003", "抖音小店", "花呗", 60, "辅食", 68.00,
     "2025-11-20 14:00", "贵州", 6, 1),
    ("TX-20251120-019", "B-3003", "自营APP", "信用卡", 650, "出行装备", 5600.00,
     "2025-11-20 02:30", "广东", 1, 3),
    ("TX-20251118-020", "B-1011", "自营小程序", "支付宝", 5, "纸尿裤", 520.00,
     "2025-11-18 23:50", "福建", 6, 2),
    ("TX-20251119-021", "B-1012", "自营APP", "支付宝", 200, "奶粉", 780.00,
     "2025-11-19 14:00", "重庆", 1, 1),
    ("TX-20251119-022", "B-1013", "天猫旗舰店", "支付宝", 300, "纸尿裤", 158.00,
     "2025-11-19 02:20", "安徽", 1, 3),
    ("TX-20251119-023", "B-1014", "快手小店", "微信支付", 290, "玩具", 320.00,
     "2025-11-19 03:40", "江西", 2, 3),
    ("TX-20251120-024", "B-1001", "天猫旗舰店", "支付宝", 400, "奶粉", 1320.00,
     "2025-11-20 12:30", "浙江", 5, 2),
]
TX = {}
for t in TXS:
    TX[t[0]] = dict(zip(
        ["tx", "buyer", "channel", "pay", "card_bind", "cat", "amount",
         "time", "ship", "o24h", "today"], t))
TX_ORDER = [t[0] for t in TXS]


def _d(s):
    return date.fromisoformat(s) if s else None


def eval_tx(tx):
    """逐条判定13条规则命中 + 豁免判定。返回 dict。"""
    buyer = BUYERS[tx["buyer"]]
    dt = tx["time"]
    hour = int(dt[11:13])
    amount = tx["amount"]
    hits, exempt_notes = [], []
    for rid in RULE_ORDER:
        r = RULE[rid]
        c = r["cond"]
        hit = False
        if c == "blacklist":
            hit = tx["buyer"] in BLACKLIST
        elif c == "suspicious":
            hit = tx["buyer"] in SUSPICIOUS
        elif c == "amt5000":
            hit = amount >= 5000
        elif c == "amt2000":
            hit = amount >= 2000
        elif c == "highticket":
            hit = tx["cat"] in HIGH_TICKET_CATS and amount >= 1500
        elif c == "freq24h":
            hit = tx["o24h"] >= 5
        elif c == "nightbatch":
            hit = hour in NIGHT_HOURS and tx["today"] >= 3
        elif c == "crossprov":
            hit = tx["ship"] != buyer["usual_province"] and amount >= 300
        elif c == "newcust800":
            hit = (buyer["register_days"] < 7 and buyer["hist_orders"] == 0
                   and amount >= 800)
        elif c == "newcust2000":
            hit = (buyer["register_days"] < 7 and buyer["hist_orders"] == 0
                   and amount >= 2000)
        elif c == "newpay":
            hit = tx["card_bind"] < 7 and amount >= 500
        elif c == "refundrate":
            hit = buyer["refund_rate_pct"] > 20
        elif c == "disputes":
            hit = buyer["disputes_cnt"] >= 1
        if hit:
            hits.append(rid)
    # 豁免判定：EX-01 VIP→observe类；EX-02 申诉通过≤90天→history类
    active, exempted, exempt_eval = [], [], []
    vip = tx["buyer"] in VIP_LIST or buyer["vip"] == "是"
    appeal_ok = False
    appeal_days = None
    if buyer["appeal_status"] == "申诉通过" and buyer["appeal_date"]:
        appeal_days = (BASE_DATE - _d(buyer["appeal_date"])).days
        appeal_ok = appeal_days <= APPEAL_WINDOW_DAYS
    for rid in hits:
        cls = RULE[rid]["exempt_cls"]
        ex = None
        if cls == "observe" and vip:
            ex = "EX-01"
        elif cls == "history" and appeal_ok:
            ex = "EX-02"
        if ex:
            exempted.append((rid, ex))
        else:
            active.append(rid)
            if cls in ("observe", "history"):
                # 记录豁免判定但不适用（供判例说明）
                if cls == "history" and buyer["appeal_status"] == "申诉通过":
                    exempt_eval.append((rid, f"申诉通过距基准日{appeal_days}天>90天窗口"))
    # AR-01 合成：取严厉度最高动作
    if active:
        top = max(ACTION_RANK[RULE[r]["action"]] for r in active)
        actions = [r for r in active if ACTION_RANK[RULE[r]["action"]] == top]
        final_action = RULE[actions[0]]["action"]
        covered = [r for r in active if r not in actions]
        parts = [f"命中{len(hits)}条规则"]
        if exempted:
            parts.append(f"豁免{len(exempted)}条")
        parts.append(f"取严厉度{top}的{final_action}")
        if covered:
            parts.append("被覆盖=" + "、".join(
                f"{r}{RULE[r]['action']}" for r in covered))
        compose_note = "；".join(parts)
    else:
        top = None
        actions = []
        if hits and exempted:
            final_action = "无处置（豁免）"
            compose_note = f"命中{len(hits)}条规则全部被豁免（{len(exempted)}条）"
        else:
            final_action = "无处置"
            compose_note = "无命中规则"
    return dict(tx=tx["tx"], buyer=tx["buyer"], channel=tx["channel"],
                pay=tx["pay"], cat=tx["cat"], amount=tx["amount"],
                time=dt, ship=tx["ship"], o24h=tx["o24h"], today=tx["today"],
                card_bind=tx["card_bind"], hits=hits, active=active,
                exempted=exempted, exempt_eval=exempt_eval,
                final_action=final_action, compose_actions=actions,
                compose_note=compose_note,
                vip=vip, appeal_ok=appeal_ok, appeal_days=appeal_days)


EVAL = {t[0]: eval_tx(TX[t[0]]) for t in TXS}


# ============ xlsx 写入辅助 ============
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


# ============ 附件01 交易处置规则库 ============
def build_att01():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rows = [[rid, RULE[rid]["name"], COND_TEXT[RULE[rid]["cond"]],
             RULE[rid]["action"], RULE[rid]["rank"],
             {"none": "不可豁免", "observe": "EX-01 VIP豁免", "history": "EX-02申诉豁免"}[
                 RULE[rid]["exempt_cls"]],
             RULE[rid]["ver"], RULE[rid]["eff"]]
            for rid in RULE_ORDER]
    new_sheet(wb, "规则总表",
              ["规则编号", "规则名称", "触发条件", "处置动作", "严厉度",
               "豁免属性", "版本", "生效日期"],
              rows, [10, 16, 52, 10, 8, 16, 8, 12])
    acts = [
        ("拦截", "严厉度5（最高）", "订单不予成交、交易冻结；触发买家黑名单复核流程；执行时限=实时", "风控中台自动执行"),
        ("延迟结算", "严厉度4", "订单正常履约，货款结算延迟至签收后第3日（T+3）", "支付中台自动执行"),
        ("人工复核", "严厉度3", "订单挂起待审，进入人工复核队列，48小时内出结论（放行/拦截/降级观察）", "风控运营人工执行"),
        ("限额", "严厉度2", "本笔订单按500元限额成交，超出部分自动转入延迟结算（T+3）", "支付中台自动执行"),
        ("观察", "严厉度1（最低）", "不产生即时动作；买家/订单打标进入30天观察名单", "风控中台自动打标"),
    ]
    new_sheet(wb, "处置动作定义",
              ["处置动作", "严厉度", "执行口径", "执行方"], acts,
              [12, 14, 66, 18])
    notes = [
        ("规则适用范围", "国内通用规则口径：覆盖自营APP/自营小程序/天猫旗舰店/抖音小店/快手小店/线下门店，支付通道=微信支付/支付宝/花呗/信用卡；不含跨境/保税/直邮/海外支付通道规则（跨境特殊场景由姊妹规则库另行覆盖）。"),
        ("版本效力", "本库为DL-v1.2，2025-11-01生效；处置基准日2025-11-20在效力期内，全部13条规则适用。"),
        ("判定数据源", "名单类→附件03；金额/品类/支付绑定→附件02交易明细；注册/首单/退款率/纠纷/常用省份→附件02买家画像；近24h订单/当日订单→交易明细快照字段。"),
    ]
    new_sheet(wb, "规则适用说明", ["项目", "说明"], notes, [14, 110])
    wb.save(os.path.join(ATT, "附件01_交易处置规则库.xlsx"))


# ============ 附件02 交易批次与买家画像 ============
def build_att02():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rows = []
    for txid in TX_ORDER:
        t = TX[txid]
        b = BUYERS[t["buyer"]]
        rows.append([txid, t["buyer"], t["channel"], t["pay"], t["card_bind"],
                     t["cat"], t["amount"], t["time"], t["ship"], t["o24h"],
                     t["today"]])
    new_sheet(wb, "交易明细",
              ["交易号", "买家ID", "渠道", "支付方式", "支付方式绑定天数",
               "品类", "金额(元)", "下单时间", "收货省份", "近24h订单数(含本笔)",
               "当日订单数(含本笔)"],
              rows, [17, 10, 11, 10, 14, 10, 11, 17, 10, 18, 16])
    brows = []
    for bid in BUYERS:
        b = BUYERS[bid]
        brows.append([bid, b["register_days"], b["hist_orders"],
                      b["refund_rate_pct"], b["disputes_cnt"], b["vip"],
                      b["appeal_status"], b["appeal_date"] or "—",
                      b["usual_province"], b["note"]])
    new_sheet(wb, "买家画像",
              ["买家ID", "注册天数", "历史成交订单数", "近90天退款率(%)",
               "历史纠纷次数", "VIP标识", "申诉状态", "申诉通过日期",
               "常用收货省份", "备注"],
              brows, [10, 10, 14, 16, 14, 10, 12, 14, 14, 34])
    wb.save(os.path.join(ATT, "附件02_交易批次与买家画像.xlsx"))


# ============ 附件03 名单与豁免库 ============
def build_att03():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    new_sheet(wb, "交易黑名单",
              ["买家ID", "名单归属", "纳入日期", "备注"],
              [[bid, "交易黑名单", "2025-10-28", note] for bid, note in BLACKLIST.items()],
              [10, 12, 12, 40])
    new_sheet(wb, "可疑名单",
              ["买家ID", "名单归属", "纳入日期", "备注"],
              [[bid, "可疑名单", "2025-11-05", note] for bid, note in SUSPICIOUS.items()],
              [10, 12, 12, 40])
    new_sheet(wb, "VIP白名单",
              ["买家ID", "名单归属", "会员等级", "备注"],
              [[bid, "VIP白名单", VIP_LIST[bid].split("·")[0], VIP_LIST[bid]]
               for bid in VIP_LIST],
              [10, 12, 12, 44])
    app_rows = []
    for bid, (dtxt, note) in APPEAL_LIST.items():
        days = (BASE_DATE - _d(dtxt)).days
        app_rows.append([bid, "已申诉通过", dtxt, days,
                         "≤90天" if days <= APPEAL_WINDOW_DAYS else ">90天", note])
    new_sheet(wb, "已申诉通过名单",
              ["买家ID", "名单归属", "申诉通过日期", "距基准日天数",
               "豁免窗口判定", "申诉事由"],
              app_rows, [10, 12, 14, 14, 14, 40])
    wb.save(os.path.join(ATT, "附件03_名单与豁免库.xlsx"))


# ============ 附件04 仲裁与合成规则 ============
def build_att04():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    arb = [
        ("AR-01", "命中合成规则", "对每笔交易先按DL-01~13判定命中集，再按EX-01/EX-02剔除豁免命中；对剩余命中规则取严厉度最高者（拦截5>延迟结算4>人工复核3>限额2>观察1）作为最终处置动作；全部命中规则ID（含被豁免）留痕输出。若剔除豁免后无剩余命中→最终处置=无处置；若本无命中→无处置。"),
        ("AR-02", "从严优先", "多规则命中一律取严厉度最高动作；拦截命中一律覆盖其他一切动作且不可被任何规则降级（安全红线）；同严厉度多规则并列记录、不产生冲突。"),
        ("AR-03", "从宽优先边界", "从宽仅限白名单豁免一条通道：豁免按「买家×规则类型」粒度在合成前剔除，不影响该买家其他规则命中；豁免不扩大——VIP不豁免限额/复核/延迟/拦截，申诉通过不豁免观察/名单/金额/支付类规则。"),
        ("AR-04", "兜底与留痕", "观察动作严厉度最低，永不单独升级为拦截；豁免判定不适用的命中（如申诉超90天）按原规则参与合成；每笔交易输出命中规则集/豁免规则/合成动作/最终处置四要素留痕。"),
    ]
    new_sheet(wb, "仲裁规则总表", ["规则编号", "规则名称", "规则内容"], arb,
              [10, 18, 110])
    ex = [
        ("EX-01", "VIP观察豁免", "买家∈VIP白名单（附件03）→其命中观察类规则DL-07/DL-08不生效（豁免剔除）；仅当该买家无其他非豁免命中时最终处置=无处置。拦截类/名单类/金额类/行为延迟类/新客类/支付类/历史类规则不受EX-01影响。"),
        ("EX-02", "申诉通过历史豁免", "买家∈已申诉通过名单且申诉通过日距处置基准日≤90天（含当日，附件05参数）→其命中历史类规则DL-12/DL-13不生效；超出90天窗口→豁免不适用，命中保留参与合成。其他规则类型不受EX-02影响。"),
        ("EX-03", "豁免边界", "豁免粒度=买家×规则类型，不按交易整体豁免；同一买家不同交易独立判定；VIP与申诉通过可叠加（分属不同规则类型）；名单类DL-01黑名单/DL-02可疑名单命中永不豁免（含VIP买家命中拦截类规则的红线判例）。"),
    ]
    new_sheet(wb, "豁免规则总表", ["豁免编号", "豁免名称", "豁免内容"], ex,
              [10, 20, 110])
    cases = [
        ("从严合成判例", "TX-006命中DL-10拦截+DL-04复核+DL-09复核+DL-05限额+DL-11限额五规则→拦截；TX-005命中DL-09复核+DL-11限额→人工复核；TX-004命中DL-02复核+DL-06延迟→延迟结算",
         "严厉度最高者胜出，被覆盖动作留痕不执行", "风控中台"),
        ("拦截红线判例", "TX-019 VIP买家命中DL-03拦截+DL-04复核+DL-05限额，DL-07观察豁免仍拦截——白名单不是黑名单的反向名单，拦截类永不豁免", "安全红线优先于一切豁免", "风控中台"),
        ("部分豁免判例", "TX-014 VIP命中DL-07观察（豁免）+DL-06延迟（保留）→延迟结算；TX-015 VIP命中DL-08观察（豁免）+DL-05限额（保留）→限额；TX-018申诉通过命中DL-12/13历史类（豁免）+DL-06延迟（保留）→延迟结算", "豁免仅剔除对应规则类型，剩余命中仍从严合成", "风控中台"),
        ("全豁免判例", "TX-013 VIP仅命中DL-07观察→豁免后无剩余→无处置；TX-016申诉通过仅命中DL-12/13历史类→豁免后无剩余→无处置", "全部命中被豁免视同无命中", "风控中台"),
        ("豁免时效判例", "TX-017买家B-4002申诉通过日2025-08-15距基准日97天>90天窗口→EX-02不适用，DL-12限额命中保留参与合成（与DL-06延迟取延迟结算）", "豁免窗口按申诉通过日起算含当日", "风控中台"),
    ]
    new_sheet(wb, "仲裁判例口径", ["判例类型", "判例说明", "口径", "责任方"], cases,
              [14, 80, 40, 12])
    wb.save(os.path.join(ATT, "附件04_仲裁与合成规则.xlsx"))


# ============ 附件05 处置参数与规则版本 ============
def build_att05():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    params = [
        ("处置基准日", "2025-11-20（双11后首个常规处置批次，周四）"),
        ("批次窗口", "2025-11-18~2025-11-20 国内全渠道交易24笔"),
        ("规则库版本", "DL-v1.2，2025-11-01生效，处置基准日在效力期内"),
        ("严厉度序", "拦截5>延迟结算4>人工复核3>限额2>观察1（从严到宽）"),
        ("拦截阈值", "单笔金额≥5000元（DL-03）；新客首单≥2000元（DL-10）；黑名单命中（DL-01）"),
        ("复核阈值", "单笔金额≥2000元（DL-04）；新客首单≥800元（DL-09）；可疑名单（DL-02）；纠纷≥1次（DL-13）"),
        ("限额口径", "本笔按500元限额成交，超出部分转延迟结算（T+3）；触发=高客单品类≥1500元/新绑支付<7天且≥500元/退款率>20%"),
        ("延迟结算口径", "订单正常履约，货款延至签收后第3日（T+3）结算；触发=近24h订单≥5单"),
        ("观察口径", "打标进入30天观察名单不即时处置；触发=深夜0-6点下单且当日≥3单/跨省收货且≥300元"),
        ("人工复核时限", "订单挂起后48小时内出结论（放行/拦截/降级观察）"),
        ("豁免窗口", "申诉通过日起≤90天（含当日）豁免历史类规则DL-12/DL-13；距基准日天数=基准日-申诉通过日"),
        ("新客口径", "注册<7天且历史成交订单数=0（首单）；边界=注册恰7天不触发"),
        ("深夜口径", "下单时间∈[00:00,06:00)且当日订单数≥3单（含本笔）同时满足"),
        ("退款率口径", "近90天退款率>20%触发；边界=恰20.0%不触发"),
        ("名单匹配", "按buyer_id精确匹配附件03四类名单；名单外买家不产生名单类命中与豁免"),
    ]
    new_sheet(wb, "处置参数总表", ["项目", "参数/口径"], params, [16, 110])
    ver = [[rid, RULE[rid]["name"], RULE[rid]["ver"], RULE[rid]["eff"],
            "生效中" if _d(RULE[rid]["eff"]) <= BASE_DATE else "未生效"]
           for rid in RULE_ORDER]
    new_sheet(wb, "规则版本效力表",
              ["规则编号", "规则名称", "版本", "生效日期", "效力状态"], ver,
              [10, 16, 8, 12, 10])
    wb.save(os.path.join(ATT, "附件05_处置参数与规则版本.xlsx"))


# ============ 交付物 ============
def build_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    # Sheet1 规则命中明细（长表：每笔交易×每条命中规则）
    rows = []
    for txid in TX_ORDER:
        e = EVAL[txid]
        if not e["hits"]:
            rows.append([txid, e["buyer"], "—", "无命中", "—", "—", "—"])
        for rid in e["hits"]:
            r = RULE[rid]
            ex = ""
            for erid, exid in e["exempted"]:
                if erid == rid:
                    ex = exid
            if not ex and any(erid == rid for erid, _ in e["exempt_eval"]):
                ex = "判定不适用"
            elif not ex:
                ex = "—"
            rows.append([txid, e["buyer"], rid, r["name"], r["action"],
                         r["rank"], ex])
    new_sheet(wb, "规则命中明细",
              ["交易号", "买家ID", "规则编号", "规则名称", "处置动作", "严厉度",
               "豁免判定"],
              rows, [17, 10, 10, 16, 10, 8, 12])
    # Sheet2 处置合成结果总览（24行）
    rows = []
    for txid in TX_ORDER:
        e = EVAL[txid]
        hit_txt = "、".join(e["hits"]) if e["hits"] else "—"
        ex_txt = "、".join(f"{r}({x})" for r, x in e["exempted"]) or "—"
        ne_txt = "、".join(f"{r}" for r, _ in e["exempt_eval"]) or "—"
        win_txt = "、".join(f"{r}→{RULE[r]['action']}" for r in e["compose_actions"]) or "—"
        rows.append([txid, e["buyer"], e["channel"], e["cat"], e["amount"],
                     e["time"], hit_txt, ex_txt, ne_txt,
                     win_txt, e["final_action"], e["compose_note"]])
    new_sheet(wb, "处置合成结果总览",
              ["交易号", "买家ID", "渠道", "品类", "金额(元)", "下单时间",
               "命中规则集", "豁免规则", "豁免不适用", "合成动作(严厉度最高)",
               "最终处置", "仲裁说明"],
              rows, [17, 10, 11, 10, 10, 17, 40, 24, 14, 18, 12, 30])
    # Sheet3 冲突仲裁判例（豁免后仍≥2条存活命中，动作不全相同或含同动作并列）
    rows = []
    for txid in TX_ORDER:
        e = EVAL[txid]
        if len(e["active"]) >= 2:
            detail = "、".join(
                f"{r}{RULE[r]['name']}→{RULE[r]['action']}({RULE[r]['rank']})"
                for r in e["hits"])
            win_txt = "、".join(f"{r}→{RULE[r]['action']}" for r in e["compose_actions"]) or "—"
            rows.append([txid, detail,
                         "、".join(f"{r}({x})" for r, x in e["exempted"]) or "—",
                         win_txt, e["final_action"], e["compose_note"]])
    new_sheet(wb, "冲突仲裁判例",
              ["交易号", "命中规则明细(编号/名称/动作/严厉度)", "豁免规则",
               "合成动作", "最终处置", "仲裁说明"],
              rows, [17, 70, 22, 14, 12, 30])
    # Sheet4 例外白名单处理
    rows = []
    for txid in TX_ORDER:
        e = EVAL[txid]
        for rid, exid in e["exempted"]:
            r = RULE[rid]
            rows.append([txid, e["buyer"], rid, r["name"], r["action"],
                         exid, "豁免剔除", e["final_action"]])
        for rid, why in e["exempt_eval"]:
            r = RULE[rid]
            rows.append([txid, e["buyer"], rid, r["name"], r["action"],
                         "—", f"豁免判定不适用：{why}", e["final_action"]])
    new_sheet(wb, "例外白名单处理",
              ["交易号", "买家ID", "规则编号", "规则名称", "原动作", "豁免类型",
               "豁免结果", "最终处置"],
              rows, [17, 10, 10, 16, 10, 14, 40, 12])
    # Sheet5 处置动作分布统计
    act_cnt = {a: 0 for a in ACTION_ORDER}
    act_cnt["无处置"] = 0
    rule_cnt = {rid: 0 for rid in RULE_ORDER}
    exempt_cnt = {"EX-01": 0, "EX-02": 0}
    for txid in TX_ORDER:
        e = EVAL[txid]
        act_cnt[e["final_action"] if e["final_action"] in act_cnt
                else "无处置"] += 1
        for rid in e["hits"]:
            rule_cnt[rid] += 1
        for _, exid in e["exempted"]:
            exempt_cnt[exid] += 1
    rows = [[a, act_cnt.get(a, 0), f"{act_cnt.get(a,0)}/24={act_cnt.get(a,0)/24*100:.1f}%"]
            for a in ACTION_ORDER] + [["无处置", act_cnt["无处置"],
            f"{act_cnt['无处置']}/24={act_cnt['无处置']/24*100:.1f}%"]]
    new_sheet(wb, "处置动作分布统计", ["处置动作", "交易笔数", "占比(分母24笔)"],
              rows, [14, 10, 20])
    rows = [[rid, RULE[rid]["name"], RULE[rid]["action"], rule_cnt[rid]]
            for rid in RULE_ORDER]
    new_sheet(wb, "规则命中分布", ["规则编号", "规则名称", "处置动作", "命中笔数"],
              rows, [10, 18, 10, 10])
    # Sheet6 口径与规则说明
    act_txt = "/".join(f"{a}{act_cnt.get(a,0)}笔" for a in ACTION_ORDER) + \
        f"/无处置{act_cnt['无处置']}笔"
    rule_txt = "/".join(f"{rid}={rule_cnt[rid]}" for rid in RULE_ORDER)
    hit_total = sum(rule_cnt.values())
    na_cnt = sum(len(e["exempt_eval"]) for e in EVAL.values())
    notes = [
        ("处置基准日", "2025-11-20；批次窗口2025-11-18~11-20国内全渠道24笔；规则版本DL-v1.2（2025-11-01生效）"),
        ("规则体系", "DL-01~13：名单类2条/金额类3条/行为类3条/新客类2条/支付类1条/历史类2条；国内通用口径，不含跨境/保税/直邮/海外支付通道规则"),
        ("合成仲裁", "AR-01剔除豁免后取严厉度最高动作；AR-02从严优先拦截5>延迟4>复核3>限额2>观察1，拦截不可降级；AR-03从宽仅限白名单豁免粒度=买家×规则类型；AR-04全豁免/零命中→无处置"),
        ("豁免规则", f"EX-01 VIP白名单→豁免观察类DL-07/DL-08（命中{exempt_cnt['EX-01']}条）；EX-02申诉通过≤90天→豁免历史类DL-12/DL-13（命中{exempt_cnt['EX-02']}条豁免+{na_cnt}条不适用）；拦截类永不豁免"),
        ("处置分布", f"{act_txt}，合计{sum(act_cnt.values())}笔"),
        ("命中分布", f"命中合计{hit_total}条：{rule_txt}"),
        ("边界判例", "近24h恰5单触发/恰4不触发；退款率恰20.0%不触发；注册恰7天不触发；申诉97天>90天豁免不适用；VIP命中拦截不豁免；深夜批量须0-6点且当日≥3单同时满足"),
        ("统计口径", f"占比分母=24笔交易；命中明细含豁免标记；冲突仲裁判例=豁免后≥2条存活命中{sum(1 for t in TX_ORDER if len(EVAL[t]['active'])>=2)}笔；豁免处理={exempt_cnt['EX-01']+exempt_cnt['EX-02']}条豁免+{na_cnt}条不适用"),
    ]
    new_sheet(wb, "口径与规则说明", ["项目", "说明"], notes, [16, 110])
    wb.save(os.path.join(DEL, "交易处置规则匹配结果表.xlsx"))
    return act_cnt, rule_cnt, exempt_cnt


# ============ stats.json ============
def build_stats(act_cnt, rule_cnt, exempt_cnt):
    per = {}
    hit_total = 0
    for txid in TX_ORDER:
        e = EVAL[txid]
        hit_total += len(e["hits"])
        per[txid] = {
            "buyer": e["buyer"], "channel": e["channel"], "cat": e["cat"],
            "amount": e["amount"], "time": e["time"],
            "hits": e["hits"], "active": e["active"],
            "exempted": e["exempted"], "exempt_eval": e["exempt_eval"],
            "compose_actions": e["compose_actions"],
            "final_action": e["final_action"], "compose_note": e["compose_note"],
        }
    # 冲突仲裁判例数（与deliverable sheet3同口径：豁免后≥2条存活命中）
    conflict = []
    for txid in TX_ORDER:
        e = EVAL[txid]
        if len(e["active"]) >= 2:
            conflict.append(txid)
    stats = {
        "tid": TID,
        "base_date": BASE_DATE.isoformat(),
        "base_date_weekday": "周四",
        "window": "2025-11-18~2025-11-20",
        "scenario": "棉朵BloomBaby处置规则库匹配引擎（国内全渠道24笔/13条规则/国内通用口径）",
        "rule_version": "DL-v1.2",
        "tx_total": len(TXS),
        "buyer_total": len(BUYERS),
        "hit_total": hit_total,
        "rule_hit_dist": rule_cnt,
        "exempt_hit": {"EX-01": exempt_cnt["EX-01"], "EX-02": exempt_cnt["EX-02"],
                       "not_applicable": sum(len(e["exempt_eval"]) for e in EVAL.values())},
        "action_dist": act_cnt,
        "conflict_cases": conflict,
        "conflict_count": len(conflict),
        "boundary_cases": {
            "o24h_eq5_trigger": [t for t in TX_ORDER if TX[t]["o24h"] == 5],
            "o24h_eq4_no_trigger": [t for t in TX_ORDER if TX[t]["o24h"] == 4],
            "refund_eq20_no_trigger": [t for t in TX_ORDER
                                       if BUYERS[TX[t]["buyer"]]["refund_rate_pct"] == 20.0],
            "register_eq7_no_trigger": [t for t in TX_ORDER
                                        if BUYERS[TX[t]["buyer"]]["register_days"] == 7],
            "appeal_over90": ["TX-20251120-017"],
            "vip_block_not_exempt": ["TX-20251120-019"],
        },
        "per_tx": per,
        "hit_detail_rows": sum(len(e["hits"]) for e in EVAL.values()),
        "overview_rows": len(TX_ORDER),
    }
    with open(os.path.join(TMP, "stats.json"), "w") as f:
        json.dump(stats, f, ensure_ascii=False, indent=1)
    return stats


def main():
    build_att02()                  # 先生成交易/画像（规则判定的数据底座）
    build_att01()
    build_att03()
    build_att04()
    build_att05()
    act_cnt, rule_cnt, exempt_cnt = build_deliverable()
    stats = build_stats(act_cnt, rule_cnt, exempt_cnt)
    print(f"{TID}: 附件5+交付物1+stats.json 完成")
    print(f"  交易{stats['tx_total']} 买家{stats['buyer_total']} 命中{stats['hit_total']}"
          f" 豁免{stats['exempt_hit']} 处置{stats['action_dist']}"
          f" 冲突判例{stats['conflict_count']}行={stats['hit_detail_rows']}")


if __name__ == "__main__":
    main()
