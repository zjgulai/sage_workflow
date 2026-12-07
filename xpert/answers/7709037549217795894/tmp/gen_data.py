#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037549217795894 更新履约异常状态（棉朵BloomBaby 订单履约异常状态机监控）。

场景：棉朵（上海）母婴科技有限公司（品牌棉朵BloomBaby，母婴快消）履约异常状态机管理。
异常登记→状态流转（待处理/处理中/已升级/已关闭）+SLA超时判定+复发与纠错处理+
状态更新台账输出+分布与清单汇总。监控窗口2026-09-01~2026-11-29（90天台账），
报告基准时刻2026-11-30 18:00。
"""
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

TID = "7709037549217795894"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
BASE_DT = datetime(2026, 11, 30, 18, 0)     # 监控基准时刻
WIN_S = date(2026, 9, 1)                    # 台账窗口起
WIN_E = date(2026, 11, 29)                  # 最近登记日（窗口止）
AGING_H = Decimal("168")                    # 在途未关闭时限（小时）=7天
N_EVENTS = 200
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def h2(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt_(y, m, d, hh=0, mm=0): return datetime(y, m, d, hh, mm)

# ---------- 领域常量 ----------
# (代码, 名称, 责任域, 首处理SLA小时, 关闭SLA小时)
TYPES = [
    ("A", "拣货超时",     "仓储履约",   4.0, 24.0),
    ("B", "发货延误",     "仓储履约",   6.0, 36.0),
    ("C", "地址信息异常", "客服履约",   8.0, 48.0),
    ("D", "库存缺货",     "供应链协同", 8.0, 72.0),
    ("E", "物流派送异常", "物流履约",   6.0, 48.0),
]
TYPE_MAP = {t[0]: t for t in TYPES}
CHANNELS = ["自营旗舰店", "京东POP", "抖音小店", "拼多多"]
SEVS = ["P1", "P2", "P3"]
SRCS = ["客服登记", "仓储上报", "物流上报", "系统自动"]
STATES = ["待处理", "处理中", "已升级", "已关闭"]
LEGAL = {("待处理", "处理中"), ("处理中", "已升级"),
         ("处理中", "已关闭"), ("已升级", "已关闭")}
# 处置结论（互斥，按优先级）与建议映射
CONCLUSIONS = ["状态异常待纠错", "SLA超时处置", "状态待更新", "复发关注", "在途正常", "正常闭环"]
ADVICE = {
    "状态异常待纠错": ("暂停自动流转，履约主管核查非法流转并补录纠错；纠错完成前不回写台账状态",
                 "履约主管", "24小时内"),
    "SLA超时处置":   ("超时事件升级处理：首处理超时由履约监控专员催办，关闭/在途超时由履约主管督办",
                 "履约主管", "4小时内响应，24小时内反馈"),
    "状态待更新":     ("以有效流转终态回写事件台账状态，标注更新人与更新时间",
                 "履约监控专员", "当日完成"),
    "复发关注":       ("同一订单复发异常纳入根因跟踪，关联首次事件闭环结论",
                 "客服组长", "3个工作日内完成归因"),
    "在途正常":       ("在途事件按SLA持续监控，未超时无需动作，跟踪至关闭",
                 "履约监控专员", "持续监控"),
    "正常闭环":       ("状态一致且SLA达标，归档关闭，无需追加动作",
                 "—", "—"),
}
# 订单金额基准（母婴快消AOV量级，元）
AMT_BASE = {"A": 360.0, "B": 430.0, "C": 290.0, "D": 520.0, "E": 400.0}
CHAN_F = {"自营旗舰店": 1.15, "京东POP": 1.00, "抖音小店": 0.85, "拼多多": 0.72}
SEV_F = {"P1": 1.6, "P2": 1.0, "P3": 0.7}
# ---------- 事件登记生成（200条，含复发结构） ----------
# 订单结构：125个单发 + 30个双发 + 5个三发 = 125+60+15=200事件；
# 复发事件=非首次出现=30+10=40条。
STUBS = []
def _add(order, rank, total):
    STUBS.append(dict(order=order, rank=rank, total=total, idx=len(STUBS)))
for n in range(1, 126):
    _add(f"ORD-2026-{n:04d}", 0, 1)                      # 单发订单
for n in range(1, 31):
    o = f"ORD-2026-{n + 200:04d}"
    _add(o, 0, 2); _add(o, 1, 2)                        # 双发订单×30
for n in range(1, 6):
    o = f"ORD-2026-{n + 300:04d}"
    for r in range(3):
        _add(o, r, 3)                                   # 三发订单×5
assert len(STUBS) == N_EVENTS == 200

REG_LATE = date(2026, 11, 25)     # 晚于此必须走在途路径（无关闭流转余量）
OPEN_OLD = date(2026, 11, 8)      # 在途路径可登记的最早日期（制造在途超期样本）

def _reg_dt(st):
    """确定性登记时间：同一订单各次出现严格递增，全部落在窗口内。"""
    i, total, rank = st["idx"], st["total"], st["rank"]
    if total == 1:
        rem = i % 10
        if rem in (3, 7):                               # 25个单发 → 11-24~11-29 在途主力段
            d = date(2026, 11, 24) + timedelta(days=(i * 5 + i // 10) % 6)
        elif rem in (4, 9):                             # 24个单发 → 11-08~11-23 超期在途段
            d = date(2026, 11, 8) + timedelta(days=(i * 7) % 16)
        else:                                           # 76个单发 → 09-01~11-17 关闭主段
            d = WIN_S + timedelta(days=(i * 41) % 78)
    elif total == 2:
        d1 = WIN_S + timedelta(days=15 + (i * 17) % 55)            # ~09-16~11-09
        gap = 24 + (i * 5) % 30                                  # 间隔24~53天
        d = d1 if rank == 0 else d1 + timedelta(days=gap)
        cap = date(2026, 11, 26)
        if d > cap:
            d = cap - timedelta(days=(i % 4) * 2 + rank)
        if rank == 1 and d <= d1:
            d = min(d1 + timedelta(days=3), cap)
    else:                                                # 三发
        base = date(2026, 9, 20) + timedelta(days=(i * 3) % 25)
        step = 40 + (i % 3) * 8
        d = base + timedelta(days=rank * step)
        cap = date(2026, 11, 26)
        if d > cap:
            d = cap - timedelta(days=(2 - rank) * 2)
        prev = base + timedelta(days=(rank - 1) * step) if rank else None
        if prev is not None and d <= prev:
            d = min(prev + timedelta(days=2), cap)
    hh = 8 + (i * 5) % 14                                  # 08:00~21:00
    mm = (i * 17) % 60
    return datetime(d.year, d.month, d.day, hh, mm)

for st in STUBS:
    st["reg"] = _reg_dt(st)
    st["type"] = TYPES[st["idx"] % 5][0]
# 渠道权重：自营35%/京东25%/抖音25%/拼多多15%（确定性散列）
def _chan_idx(i):
    r = (i * 11 + 3) % 20
    return 0 if r < 7 else (1 if r < 12 else (2 if r < 17 else 3))
for st in STUBS:
    st["chan"] = CHANNELS[_chan_idx(st["idx"])]
    r = (st["idx"] * 13) % 20
    st["sev"] = "P1" if r < 3 else ("P2" if r < 11 else "P3")   # 15/45/40
    st["src"] = SRCS[(st["idx"] * 5 + 1) % 4]
    t = TYPE_MAP[st["type"]]
    amt = (AMT_BASE[st["type"]] * CHAN_F[st["chan"]] * SEV_F[st["sev"]]
           * (0.90 + ((st["idx"] * 29) % 21) / 100.0))
    st["amt"] = money(amt)

# 同一订单各次出现登记时间必须严格递增（防御性修复）
_by_order = defaultdict(list)
for st in STUBS:
    _by_order[st["order"]].append(st)
for o, grp in _by_order.items():
    grp.sort(key=lambda s: s["rank"])
    for k in range(1, len(grp)):
        if grp[k]["reg"] <= grp[k - 1]["reg"]:
            grp[k]["reg"] = grp[k - 1]["reg"] + timedelta(hours=6 + k)

# 按登记时间排序 → 分配事件ID；复发标记=非首次出现(rank>0)
STUBS.sort(key=lambda s: (s["reg"], s["order"], s["rank"]))
for n, st in enumerate(STUBS, 1):
    st["eid"] = f"JT-{n:04d}"
    st["rec"] = 1 if st["rank"] > 0 else 0
STUBS.sort(key=lambda s: s["eid"])

# ---------- 路径形态判定 ----------
def _path_kind(st):
    """返回有效路径模板：TC/TUC/TP/TPU/T。登记过晚或抽中的在途样本走在途路径。"""
    i = st["idx"]
    d = st["reg"].date()
    open_designated = (d >= date(2026, 11, 22)) or \
        (d >= OPEN_OLD and (i * 7) % 6 == 0)
    r = (i * 7 + st["total"]) % 100
    if open_designated:
        if st["sev"] == "P1":
            return "TPU" if r < 50 else ("TP" if r < 82 else "T")
        return "TP" if r < 58 else ("TPU" if r < 88 else "T")
    p = 45 if st["sev"] == "P1" else (30 if st["sev"] == "P2" else 18)
    return "TUC" if r < p else "TC"

# ---------- 流转时间生成 ----------
def _delays(st):
    """返回 (首处理延迟h, 升级延迟h, 关闭总时长h)；部分样本故意超SLA。"""
    i = st["idx"]
    sla1 = TYPE_MAP[st["type"]][3]
    sla2 = TYPE_MAP[st["type"]][4]
    x = (i * 37 + st["total"] * 11) % 100
    if x < 8:                                            # ~8%首处理超时
        f_fd = 1.10 + ((i * 13) % 30) / 100.0 * 0.9      # 1.10~1.37倍
    else:
        f_fd = 0.15 + (x / 100.0) * 0.72                 # 0.15~0.87倍
    fd = sla1 * f_fd
    esc = 0.8 + ((i * 11) % 40) / 10.0                   # 0.8~4.7h
    y = (i * 53 + st["rank"] * 7) % 100
    if y < 10:                                           # ~10%关闭超时
        f_ct = 1.06 + ((i * 7) % 25) / 100.0 * 0.7       # 1.06~1.23倍
    else:
        f_ct = 0.35 + (y / 100.0) * 0.58                 # 0.35~0.93倍
    ct = sla2 * f_ct
    return fd, esc, ct

def _build_transitions(st):
    """按路径模板生成有效流转行；返回 list[dict]（未排序）。"""
    kind = st["path"]
    t0 = st["reg"]
    fd, esc, ct = _delays(st)
    sla1 = TYPE_MAP[st["type"]][3]
    sla2 = TYPE_MAP[st["type"]][4]
    rows = []
    seq = [0]
    def add(h_from_t0, frm, to, rtype="正常流转", rstatus="有效", corr=""):
        seq[0] += 1
        rows.append(dict(seq=seq[0], eid=st["eid"], time=t0 + timedelta(hours=h_from_t0),
                         frm=frm, to=to, rtype=rtype, rstatus=rstatus, corr=corr))
    if kind == "T":
        return rows
    add(fd, "待处理", "处理中")
    if kind in ("TUC", "TPU"):
        add(fd + esc, "处理中", "已升级")
    if kind in ("TC", "TUC"):
        # 关闭总时长从登记起算，保证晚于各前置节点
        min_ct = fd + (esc if kind == "TUC" else 0.0) + 1.0
        ct_use = max(ct, min_ct)
        latest = (BASE_DT - t0).total_seconds() / 3600.0 - 0.5
        if ct_use > latest:
            ct_use = latest
        if ct_use <= min_ct - 0.01:
            st["path"] = "TP" if kind == "TC" else "TPU"   # 兜底改在途
            return _build_transitions(st)
        add(ct_use, "处理中" if kind == "TC" else "已升级", "已关闭")
    return rows
# ---------- 组装全部事件 ----------
for st in STUBS:
    st["path"] = _path_kind(st)
    st["trans"] = _build_transitions(st)

# ---------- 违规样本（未纠错的非法有效流转，5条） ----------
VIOL_TEMPLATES = {
    "回退未纠":   [("待处理", "处理中"), ("处理中", "待处理"), ("待处理", "处理中"), ("处理中", "已关闭")],
    "跳级未纠":   [("待处理", "已升级"), ("已升级", "已关闭")],
    "关后重开":   [("待处理", "处理中"), ("处理中", "已关闭"), ("已关闭", "处理中"), ("处理中", "已关闭")],
    "直跳关闭":   [("待处理", "已关闭")],
    "自回环未纠": [("待处理", "处理中"), ("处理中", "处理中"), ("处理中", "已关闭")],
}
def _violation_times(st, nhops):
    t0 = st["reg"]
    fd, esc, ct = _delays(st)
    times = [fd]
    if nhops >= 4:
        times += [fd + 3, fd + 5]
    elif nhops == 3:
        times += [fd + 4]
    times.append(max(ct, fd + nhops + 1))
    return [t0 + timedelta(hours=h) for h in times[:nhops]]

# 在已关闭路径中均匀挑选5条做违规覆盖
closed_cands = [st for st in STUBS if st["path"] in ("TC", "TUC")]
vnames = ["回退未纠", "跳级未纠", "关后重开", "直跳关闭", "自回环未纠"]
viol_events = []
for k, vn in enumerate(vnames):
    pos = (k * 37 + 11) % len(closed_cands)
    st = closed_cands[pos]
    if st in viol_events:
        st = closed_cands[(pos + 1) % len(closed_cands)]
    viol_events.append(st)
    hops = VIOL_TEMPLATES[vn]
    times = _violation_times(st, len(hops))
    st["trans"] = [dict(seq=j + 1, eid=st["eid"], time=times[j], frm=h[0], to=h[1],
                        rtype="正常流转", rstatus="有效", corr="") for j, h in enumerate(hops)]
    st["viol_kind"] = vn
for st in STUBS:
    st.setdefault("viol_kind", "")

# ---------- 纠错注入（作废误流转 / 漏登补录标记） ----------
# 候选：合规事件（无违规），按索引散列挑选
corr_pool = [st for st in STUBS if not st["viol_kind"]]
corr_pick = []
step = max(1, len(corr_pool) // 30)
for k in range(0, len(corr_pool), step):
    corr_pick.append(corr_pool[k])
    if len(corr_pick) >= 26:
        break
# 前4条做“漏登补录”标记（已关闭TC路径），其余做作废误流转
BOGUS = [
    ("状态跳转纠错", ("待处理", "已关闭")),     # 直接跳关闭（非法对）
    ("状态回退纠错", ("处理中", "待处理")),     # 回退（非法对）
    ("重复流转纠错", ("待处理", "处理中")),     # 重复首跳（合法对但语义重复）
    ("状态回退纠错", ("已升级", "处理中")),     # 升级回退（非法对）
]
CORRECTIONS = []   # 纠错记录
zg_n = 0
def _mk_zg(st, ztype, link, note):
    global zg_n
    zg_n += 1
    zid = f"ZG-{zg_n:02d}"
    CORRECTIONS.append(dict(id=zid, eid=st["eid"], ztype=ztype, link=link, note=note))
    return zid

for k, st in enumerate(corr_pick):
    eff = sorted([t for t in st["trans"] if t["rstatus"] == "有效"], key=lambda t: t["time"])
    if k < 4 and st["path"] == "TC" and len(eff) == 2:
        # 漏登补录：把“处理中→已关闭”行标记为纠错补录
        row = eff[1]
        for t in st["trans"]:
            if t["seq"] == row["seq"]:
                t["rtype"] = "纠错补录"
        zid = _mk_zg(st, "漏登补录纠错", f"{st['eid']}-L{row['seq']:02d}",
                     "关闭流转漏登，监控巡检发现后补录有效流转")
        for t in st["trans"]:
            if t["seq"] == row["seq"]:
                t["corr"] = zid
        st["corr_n"] = st.get("corr_n", 0) + 1
        CORRECTIONS[-1]["ctime"] = row["time"] + timedelta(hours=5 + k)
        continue
    ztype, hop = BOGUS[k % len(BOGUS)]
    # 作废行时间插在路径中部
    if eff:
        base_t = eff[len(eff) // 2]["time"]
        bt = base_t + timedelta(hours=1 + k % 5)
    else:
        bt = st["reg"] + timedelta(hours=30 + k)
    seq_new = max(t["seq"] for t in st["trans"]) + 1
    zid = _mk_zg(st, ztype, f"{st['eid']}-L{seq_new:02d}",
                 f"{hop[0]}→{hop[1]}流转登记有误，经核实作废")
    st["trans"].append(dict(seq=seq_new, eid=st["eid"], time=bt, frm=hop[0], to=hop[1],
                            rtype="异常流转", rstatus="已作废", corr=zid))
    st["corr_n"] = st.get("corr_n", 0) + 1
    # 纠错时间=作废行时间+2~8h
    CORRECTIONS[-1]["ctime"] = bt + timedelta(hours=2 + k % 7)
for c in CORRECTIONS:
    c.setdefault("ctime", None)

# ---------- 台账状态滞后样本（claimed≠有效终态，约12条） ----------
STALE_OK = [st for st in STUBS if not st["viol_kind"] and st.get("corr_n", 0) == 0]
stale_pick = []
step2 = max(1, len(STALE_OK) // 14)
for k in range(0, len(STALE_OK), step2):
    stale_pick.append(STALE_OK[k])
    if len(stale_pick) >= 12:
        break
# ---------- 每事件聚合（有效路径/时点/计数） ----------
def _agg(st):
    eff = sorted([t for t in st["trans"] if t["rstatus"] == "有效"],
                 key=lambda t: (t["time"], t["seq"]))
    void = [t for t in st["trans"] if t["rstatus"] == "已作废"]
    # 连续性与起点断言（构造保证）
    if eff:
        assert eff[0]["frm"] == "待处理", (st["eid"], "path must start 待处理")
        for a, b in zip(eff, eff[1:]):
            assert a["to"] == b["frm"], (st["eid"], "path gap", a, b)
    illegal = sum(1 for t in eff if (t["frm"], t["to"]) not in LEGAL)
    first_proc = next((t for t in eff if t["to"] == "处理中"), None)
    esc_t = next((t for t in eff if t["to"] == "已升级"), None)
    close_t = next((t for t in eff if t["to"] == "已关闭"), None)
    st["eff"], st["void"] = eff, void
    st["illegal"] = illegal
    st["final"] = eff[-1]["to"] if eff else "待处理"
    st["t_proc"], st["t_esc"], st["t_close"] = \
        (first_proc["time"] if first_proc else None,
         esc_t["time"] if esc_t else None,
         close_t["time"] if close_t else None)
    st["t_last"] = eff[-1]["time"] if eff else None
    st["eff_n"] = len(eff)
    st["void_n"] = len(void)
    st["entered"] = 1 if first_proc else 0
    st["is_closed"] = 1 if close_t else 0
    st["fd_h"] = h2((first_proc["time"] - st["reg"]).total_seconds() / 3600.0) if first_proc else D("0")
    st["cd_h"] = h2((close_t["time"] - st["reg"]).total_seconds() / 3600.0) if close_t else D("0")
    st["age_h"] = h2((BASE_DT - st["reg"]).total_seconds() / 3600.0)
    t = TYPE_MAP[st["type"]]
    # SLA判定（与交付物公式同规则）
    if st["entered"]:
        st["sla1"] = "超时" if st["fd_h"] > D(str(t[3])) else "达标"
    else:
        st["sla1"] = "超时" if st["age_h"] > D(str(t[3])) else "在途"
    if st["is_closed"]:
        st["sla2"] = "超时" if st["cd_h"] > D(str(t[4])) else "达标"
    else:
        st["sla2"] = "超时" if st["age_h"] > AGING_H else "在途"
    st["sla_breach"] = (st["sla1"] == "超时" or st["sla2"] == "超时")

for st in STUBS:
    _agg(st)

# ---------- 台账状态滞后（claimed≠有效终态） ----------
STALE_PREV = {"已关闭": {"TC": "处理中", "TUC": "已升级", "TP": "处理中", "TPU": "已升级", "T": "待处理"},
              "处理中": {"TC": "待处理", "TUC": "待处理", "TP": "待处理", "TPU": "待处理", "T": "待处理"},
              "已升级": {"TC": "处理中", "TUC": "处理中", "TP": "处理中", "TPU": "处理中", "T": "待处理"},
              "待处理": {}}
stale_cands = [st for st in STUBS
               if not st["viol_kind"] and st.get("corr_n", 0) == 0
               and st["illegal"] == 0 and not st["sla_breach"] and st["final"] != "待处理"]
stale_pick = []
step3 = max(1, len(stale_cands) // 13)
for k in range(0, len(stale_cands), step3):
    stale_pick.append(stale_cands[k])
    if len(stale_pick) >= 12:
        break
for st in stale_pick:
    st["stale"] = 1
    st["claimed"] = STALE_PREV[st["final"]][st["path"]]
for st in STUBS:
    st.setdefault("stale", 0)
    if st["stale"] == 0:
        st["claimed"] = st["final"]

# ---------- 处置结论（Python镜像，供断言与stats） ----------
def _concl(st):
    if st["illegal"] > 0:
        return "状态异常待纠错"
    if st["sla_breach"]:
        return "SLA超时处置"
    if st["claimed"] != st["final"]:
        return "状态待更新"
    if st["rec"]:
        return "复发关注"
    return "正常闭环" if st["is_closed"] else "在途正常"

for st in STUBS:
    st["concl"] = _concl(st)
    st["upd_status"] = "待纠错" if st["illegal"] > 0 else st["final"]
    st["upd_mark"] = "是" if st["upd_status"] != st["claimed"] else "否"
    adv = ADVICE[st["concl"]]
    st["advice"], st["owner"], st["deadline"] = adv

# ---------- 汇总与断言 ----------
CNT_CONCL = Counter(st["concl"] for st in STUBS)
CNT_FINAL = Counter(st["final"] for st in STUBS)
CNT_CLAIMED = Counter(st["claimed"] for st in STUBS)
CNT_TYPE = Counter(st["type"] for st in STUBS)
CNT_CHAN = Counter(st["chan"] for st in STUBS)
CNT_SEV = Counter(st["sev"] for st in STUBS)
CNT_SLA1 = Counter(st["sla1"] for st in STUBS)
CNT_SLA2 = Counter(st["sla2"] for st in STUBS)
N_TRANS = sum(len(st["trans"]) for st in STUBS)
N_EFF = sum(st["eff_n"] for st in STUBS)
N_VOID = sum(st["void_n"] for st in STUBS)
N_ILLEGAL = sum(st["illegal"] for st in STUBS)
N_REC = sum(st["rec"] for st in STUBS)
N_CORR_EV = sum(1 for st in STUBS if st.get("corr_n", 0) > 0)
N_ZG = len(CORRECTIONS)
N_STALE = sum(st["stale"] for st in STUBS)
GRAND_AMT = sum((st["amt"] for st in STUBS), D("0"))
assert len(STUBS) == N_EVENTS
assert N_REC == 40 and N_ILLEGAL == len(viol_events) == 5
assert N_ZG == len(corr_pick) == N_CORR_EV
assert sum(CNT_CONCL.values()) == 200
assert all(v == 40 for v in CNT_TYPE.values())
# 金额分项合计=总计（按结论/类型/渠道三个维度各自闭合）
for dim in ("concl", "type", "chan", "sev"):
    parts = defaultdict(lambda: D("0"))
    for st in STUBS:
        parts[st[dim] if dim != "concl" else st["concl"]] += st["amt"]
    assert sum(parts.values(), D("0")) == GRAND_AMT
# 边界安全：SLA判定量距阈值>0.05h；滞留距168h>0.05h
for st in STUBS:
    t = TYPE_MAP[st["type"]]
    if st["entered"]:
        assert abs(float(st["fd_h"]) - t[3]) > 0.05, (st["eid"], st["fd_h"], t[3])
    else:
        assert abs(float(st["age_h"]) - t[3]) > 0.05, (st["eid"], st["age_h"], t[3])
    if st["is_closed"]:
        assert abs(float(st["cd_h"]) - t[4]) > 0.05, (st["eid"], st["cd_h"], t[4])
    else:
        assert abs(float(st["age_h"]) - 168.0) > 0.05, (st["eid"], st["age_h"])
print("events=200 trans=", N_TRANS, "eff=", N_EFF, "void=", N_VOID,
      "illegal_events=", N_ILLEGAL, "illegal_hops=", N_ILLEGAL)
print("conclusions:", dict(CNT_CONCL))
print("final_states:", dict(CNT_FINAL), "claimed:", dict(CNT_CLAIMED))
print("recurring=", N_REC, "corr_events=", N_CORR_EV, "zg=", N_ZG, "stale=", N_STALE)
print("sla1:", dict(CNT_SLA1), "sla2:", dict(CNT_SLA2))
print("types:", dict(CNT_TYPE), "channels:", dict(CNT_CHAN), "sevs:", dict(CNT_SEV))
print("grand_amt=", GRAND_AMT)
# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, INTG = '0.00', '0.000000%', '#,##0', '0.000000'
HRS = '0.00'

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
    c.alignment = Alignment(wrap_text=True, vertical="center",
                            horizontal="right" if fmt else "left")
    return c

def sheet_table(wb, name, title, headers, rows, widths=None, fmts=None, notes=None, start=4):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet":
        ws.title = name
    ws.cell(1, 1, title).font = TF
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1):
        put(ws, 3, j, h, bold=True, fill=HDR)
    ws.row_dimensions[3].height = 32
    for i, row in enumerate(rows, start):
        for j, v in enumerate(row, 1):
            put(ws, i, j, v, fmt=(fmts or {}).get(j))
    if widths:
        autowidth(ws, widths)
    if notes:
        for k, n in enumerate(notes, start + len(rows)):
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
    return sum(1 for i in range(len(ranges[0]))
               if all(values[i] == criterion for values, criterion in zip(ranges, criteria)))
def xsumif(rng, criteria, sumrng):
    values = flatten(rng); sums = flatten(sumrng)
    return sum((s for value, s in zip(values, sums) if value == criteria), 0)
def xsumifs(*args):
    sumrng = flatten(args[0]); ranges = [flatten(x) for x in args[1::2]]
    criteria = args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng))
                if all(values[i] == criterion for values, criterion in zip(ranges, criteria))), 0)
def xvlookup(key, table, col_index, exact=False):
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
    parts = []; depth = 0; in_string = False; start = 0; i = 0
    while i < len(expr):
        ch = expr[i]
        if ch == '"':
            if in_string and i + 1 < len(expr) and expr[i + 1] == '"':
                i += 2; continue
            in_string = not in_string
        elif not in_string:
            if ch == '(':
                depth += 1
            elif ch == ')':
                depth -= 1
            elif ch == '&' and depth == 0:
                parts.append(expr[start:i]); start = i + 1
        i += 1
    parts.append(expr[start:])
    return parts
def eval_excel_formula(formula, wb, cache, stack=(), current_sheet=None):
    expr = formula[1:].strip()
    parts = split_concat(expr)
    if len(parts) > 1:
        return ''.join(excel_text(eval_excel_expr(part, wb, cache, stack, current_sheet))
                       for part in parts)
    return eval_excel_expr(expr, wb, cache, stack, current_sheet)
def eval_excel_expr(expr, wb, cache, stack=(), current_sheet=None):
    literals = []
    def hold(match):
        literals.append(match.group(0)); return f'__L{len(literals)-1}__'
    expr = re.sub(r'"(?:[^"]|"")*"', hold, expr)
    expr = expr.replace('_xlfn.STDEV.S', 'STDEV_S')
    pattern = (r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
               r"|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?")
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
            return XRange([[cell_value(sheet, c.coordinate) for c in row]
                           for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet, address)
    def stdev_s(*args):
        values = [float(v) for v in flatten(args)]
        mean = sum(values) / len(values)
        return (sum((v - mean) ** 2 for v in values) / (len(values) - 1)) ** 0.5
    env = {'CELL': cell, 'IF': lambda condition, yes, no: yes if condition else no,
           'IFERROR': lambda value, fallback: value,
           'AND': lambda *args: all(flatten(args)), 'OR': lambda *args: any(flatten(args)),
           'ROUND': xl_round,
           'SUM': lambda *args: sum((float(v) for v in flatten(args)), 0.0),
           'COUNTIF': xcountif, 'COUNTIFS': xcountifs,
           'SUMIF': xsumif, 'SUMIFS': xsumifs,
           'COUNTA': lambda *args: sum(1 for v in flatten(args) if v not in (None, '')),
           'AVERAGE': lambda *args: sum(float(v) for v in flatten(args)) / len(flatten(args)),
           'MIN': lambda *args: min(flatten(args)), 'MAX': lambda *args: max(flatten(args)),
           'STDEV_S': stdev_s, 'ABS': abs, 'VLOOKUP': xvlookup, 'LEN': lambda value: len(excel_text(value))}
    return eval(expr, {'__builtins__': {}}, env)
def validate_formula_semantics(wb):
    formulas = [(ws.title, c.coordinate, c.value) for ws in wb
                for row in ws for c in row if c.data_type == 'f']
    expected_keys = {(s, coord) for (s, coord) in EXPECT}
    actual_keys = {(s, coord) for s, coord, _ in formulas}
    assert actual_keys == expected_keys, (sorted(actual_keys - expected_keys)[:5],
                                          sorted(expected_keys - actual_keys)[:5])
    cache = {}
    errors = []
    max_error = 0.0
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
# ---------- 流转全量列表（附件与交付物共用） ----------
EID_POS = {st["eid"]: i for i, st in enumerate(STUBS)}
ALL_TRANS = []
for st in STUBS:
    for t in st["trans"]:
        ALL_TRANS.append((st, t))
ALL_TRANS.sort(key=lambda x: (EID_POS[x[0]["eid"]], x[1]["time"], x[1]["seq"]))
N_TR = len(ALL_TRANS)

# ---------- 附件01：监控任务书与口径规则 ----------
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "监控任务书", f"{ENTITY} · 履约异常状态更新监控任务书",
    ["项目", "内容"], [
    ["监控主体", f"{COMPANY}（品牌：{ENTITY}）订单履约监控条线"],
    ["监控对象", "履约异常事件台账：异常登记、状态流转、SLA时效、复发与纠错全链路"],
    ["监控窗口", f"{WIN_S.isoformat()} 至 {WIN_E.isoformat()}（90天台账）"],
    ["报告基准时刻", BASE_DT.strftime("%Y-%m-%d %H:%M")],
    ["异常类型", "拣货超时/发货延误/地址信息异常/库存缺货/物流派送异常 五类互斥"],
    ["状态机", "待处理→处理中→已升级→已关闭；有效流转按时间序构成路径"],
    ["输出", "履约异常状态更新监控报告.xlsx（状态更新台账+分布与清单汇总）"],
    ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"]],
    [30, 110])
sheet_table(wb, "状态机与流转口径", f"{ENTITY} · 状态机与流转口径", ["口径项", "规则", "说明"], [
    ["状态集合", "待处理/处理中/已升级/已关闭 四态互斥", "事件任一时刻只处于一个状态"],
    ["合法流转", "待处理→处理中；处理中→已升级；处理中→已关闭；已升级→已关闭", "其余状态对一律为非法流转"],
    ["有效路径", "记录状态=有效的流转按流转时间升序构成", "已作废记录不参与路径判定"],
    ["路径起点", "有效路径首条流转原状态必须为待处理", "事件登记即处于待处理"],
    ["最终有效状态", "有效路径最后一条流转的新状态；无有效流转时为待处理", "与台账登记状态比对判定是否需更新"],
    ["纠错口径", "误流转登记为异常流转并置已作废，纠错记录留痕", "漏登流转补录为纠错补录类型"],
    ["复发口径", "同一订单号在窗口内出现≥2条异常事件，除首次外均标记复发", "按订单号+登记时间判定"],
    ["精度口径", "时长保留2位小数（小时）；金额Decimal+ROUND_HALF_UP保留2位", "勾稽差必须为0"]],
    [16, 56, 72])
sheet_table(wb, "SLA与判定口径", f"{ENTITY} · SLA时效与处置判定口径", ["口径项", "规则", "说明"], [
    ["首处理SLA", "登记时间→首次进入处理中时长≤该类型首处理SLA", "分类型阈值见附件02"],
    ["未处理判定", "未进入处理的事件以登记起滞留时长对首处理SLA判定", "滞留超限即超时"],
    ["关闭SLA", "登记时间→关闭时长≤该类型关闭SLA", "仅对已关闭事件适用"],
    ["在途时限", f"未关闭事件滞留时长≤{AGING_H}小时为在途，超时为超期未关闭", "在途时限统一168小时"],
    ["滞留时长", "报告基准时刻-登记时间", "未关闭事件的时效分母"],
    ["SLA超时", "首处理或关闭任一判定为超时", "在途/达标均不算超时"],
    ["处置结论优先级", "状态异常待纠错→SLA超时处置→状态待更新→复发关注→在途正常→正常闭环", "互斥判定，先命中先定"],
    ["统计闭合", "事件数=各结论合计=各状态合计；金额分项合计=总计", "所有勾稽差必须为0"]],
    [18, 60, 72])
wb.save(os.path.join(ATT, "附件01_履约异常监控任务书与口径规则.xlsx"))

# ---------- 附件02：异常类型与主数据 ----------
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "异常类型表", f"{ENTITY} · 履约异常类型与SLA主数据",
    ["类型代码", "异常类型", "责任域", "首处理SLA(小时)", "关闭SLA(小时)", "类型说明"], [
    [t[0], t[1], t[2], t[3], t[4],
     {"A": "仓内拣货环节超出承诺时效未完成", "B": "仓库未按承诺时效完成发货",
      "C": "收货地址/联系方式信息缺失或错误需核实", "D": "销售库存不足导致订单无法履约",
      "E": "干线/派送环节出现延误、丢件或拒收"}[t[0]]] for t in TYPES],
    [12, 18, 14, 16, 16, 60])
sheet_table(wb, "渠道主数据", f"{ENTITY} · 销售渠道主数据",
    ["渠道", "渠道类型", "履约模式", "备注"], [
    ["自营旗舰店", "自营APP/小程序", "自营仓发货", "官方渠道，售后优先级最高"],
    ["京东POP", "平台POP", "商家仓/京东仓", "平台考核时效"],
    ["抖音小店", "内容电商", "商家仓发货", "大促期间单量波动大"],
    ["拼多多", "平台特卖", "商家仓发货", "价格敏感用户占比高"]],
    [14, 16, 18, 60])
sheet_table(wb, "严重度与来源", f"{ENTITY} · 严重度分级与登记来源口径", ["项目", "取值", "判定说明"], [
    ["严重度P1", "重大", "影响履约承诺或涉及资损风险，需优先处理"],
    ["严重度P2", "一般", "常规履约异常，按SLA处理"],
    ["严重度P3", "轻微", "信息类异常，批量处理即可"],
    ["登记来源-客服登记", "客服工单触发", "顾客咨询/投诉转履约异常"],
    ["登记来源-仓储上报", "仓内系统上报", "拣货/发货/库存环节触发"],
    ["登记来源-物流上报", "承运商回传", "干线/派送异常触发"],
    ["登记来源-系统自动", "规则引擎触发", "时效超限自动生成异常单"]],
    [22, 18, 70])
wb.save(os.path.join(ATT, "附件02_异常类型与主数据.xlsx"))

# ---------- 附件03：事件登记台账 ----------
wb = openpyxl.Workbook(); wb.remove(wb.active)
reg_rows = [[st["eid"], st["order"], st["chan"], st["type"], st["sev"],
             st["reg"], st["src"], float(st["amt"]), st["claimed"]] for st in STUBS]
sheet_table(wb, "事件登记明细", f"{ENTITY} · 履约异常事件登记台账（{WIN_S}~{WIN_E}）",
    ["事件ID", "订单号", "渠道", "类型代码", "严重度", "登记时间", "登记来源", "订单金额(元)", "台账状态"],
    reg_rows, [12, 18, 12, 10, 10, 18, 12, 14, 12],
    {6: "yyyy-mm-dd hh:mm", 8: NUM2},
    ["台账状态为登记口径记录的状态，可能滞后于实际流转终态；金额单位元。"])
sheet_table(wb, "口径说明", f"{ENTITY} · 事件登记台账口径", ["字段", "说明"], [
    ["事件ID", "履约异常事件唯一编号，按登记时间排序"],
    ["订单号", "电商订单编号；同一订单可多次触发异常（复发）"],
    ["类型代码", "A拣货超时/B发货延误/C地址信息异常/D库存缺货/E物流派送异常"],
    ["登记时间", "异常首次登记时刻，SLA与滞留时长的统一起点"],
    ["台账状态", "登记系统记录的当前状态，未经流转流水核对"],
    ["订单金额", "该笔订单含税金额（元），用于超时/复发金额汇总"]],
    [16, 110])
wb.save(os.path.join(ATT, "附件03_履约异常事件登记台账.xlsx"))

# ---------- 附件04：流转流水与纠错台账 ----------
wb = openpyxl.Workbook(); wb.remove(wb.active)
tr_rows = []
for st, t in ALL_TRANS:
    tr_rows.append([f"{t['eid']}-L{t['seq']:02d}", t["eid"], t["time"], t["frm"], t["to"],
                    t["rtype"], t["rstatus"], t["corr"] or "—"])
sheet_table(wb, "流转流水明细", f"{ENTITY} · 履约异常状态流转流水（全量）",
    ["流水ID", "事件ID", "流转时间", "原状态", "新状态", "记录类型", "记录状态", "关联纠错ID"],
    tr_rows, [16, 12, 18, 10, 10, 12, 10, 14],
    {3: "yyyy-mm-dd hh:mm"},
    ["记录状态=已作废的行不参与有效路径判定；异常流转为误登记记录。"])
corr_rows = [[c["id"], c["eid"], c["ctime"], c["ztype"], c["link"], c["note"]]
             for c in CORRECTIONS]
sheet_table(wb, "纠错记录明细", f"{ENTITY} · 履约异常状态纠错台账",
    ["纠错ID", "事件ID", "纠错时间", "纠错类型", "关联流水ID", "纠错说明"],
    corr_rows, [12, 12, 18, 16, 18, 70],
    {3: "yyyy-mm-dd hh:mm"},
    ["纠错类型：状态跳转纠错/状态回退纠错/重复流转纠错/漏登补录纠错。"])
wb.save(os.path.join(ATT, "附件04_状态流转流水与纠错台账.xlsx"))

# ---------- 附件05：状态机规则与判定矩阵 ----------
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "合法流转矩阵", f"{ENTITY} · 状态机合法流转矩阵", ["原状态", "新状态", "判定", "说明"], [
    ["待处理", "处理中", "合法", "首次处理流转"],
    ["处理中", "已升级", "合法", "升级至履约主管"],
    ["处理中", "已关闭", "合法", "直接关闭"],
    ["已升级", "已关闭", "合法", "升级后关闭"],
    ["待处理", "已升级", "非法", "跳过处理中直接升级"],
    ["待处理", "已关闭", "非法", "跳过处理中直接关闭"],
    ["处理中", "待处理", "非法", "状态回退"],
    ["已升级", "处理中", "非法", "升级后回退"],
    ["已关闭", "处理中", "非法", "关闭后重开"],
    ["已关闭", "已升级", "非法", "关闭后重开"],
    ["已关闭", "待处理", "非法", "关闭后重开"],
    ["处理中", "处理中", "非法", "同态自回环"],
    ["待处理", "待处理", "非法", "同态自回环"],
    ["已升级", "已升级", "非法", "同态自回环"],
    ["已关闭", "已关闭", "非法", "同态自回环"]],
    [14, 14, 10, 50])
sheet_table(wb, "SLA判定矩阵", f"{ENTITY} · SLA超时判定矩阵", ["判定项", "适用条件", "阈值", "结果"], [
    ["首处理-已处理", "有效路径含进入处理中流转", "首处理时长≤类型首处理SLA", "达标/超时"],
    ["首处理-未处理", "有效路径无进入处理中流转", "滞留时长≤类型首处理SLA", "在途/超时"],
    ["关闭-已关闭", "有效路径含关闭流转", "关闭时长≤类型关闭SLA", "达标/超时"],
    ["关闭-未关闭", "有效路径无关闭流转", "滞留时长≤168小时", "在途/超期未关闭"],
    ["SLA超时", "首处理或关闭任一超时", "—", "是/否"],
    ["类型SLA", "A4h/24h B6h/36h C8h/48h D8h/72h E6h/48h", "首处理/关闭", "见附件02"]],
    [18, 44, 40, 30])
sheet_table(wb, "结论判定矩阵", f"{ENTITY} · 处置结论判定矩阵（互斥，按优先级）",
    ["处置结论", "适用条件", "含义"], [
    ["状态异常待纠错", "有效路径存在非法流转", "状态机被破坏，须先纠错再谈更新"],
    ["SLA超时处置", "状态机合规但SLA超时", "时效违约，须升级催办/督办"],
    ["状态待更新", "路径合规、SLA正常、台账状态≠有效终态", "登记状态滞后，须回写更新"],
    ["复发关注", "同一订单窗口内≥2条异常（非首次）", "复发信号，纳入根因跟踪"],
    ["在途正常", "未关闭且SLA/状态均正常", "在途监控，无需动作"],
    ["正常闭环", "已关闭且全部合规", "归档关闭"]],
    [16, 66, 56])
sheet_table(wb, "统计闭合口径", f"{ENTITY} · 统计闭合与核验口径", ["项目", "口径", "闭合要求"], [
    ["事件覆盖", "登记台账全量事件", "逐项判定行数=事件总数"],
    ["流转闭合", "有效流转+已作废流转=流水总数", "差异=0"],
    ["纠错闭合", "纠错记录数=含纠错标记事件数", "差异=0"],
    ["结论闭合", "六类处置结论互斥", "合计=事件总数"],
    ["状态闭合", "四态分布互斥", "合计=事件总数"],
    ["复发闭合", "复发标记事件=同订单非首次事件", "合计一致"],
    ["金额勾稽", "按结论/类型/渠道/严重度分项合计=订单金额总计", "差异=0.00元"],
    ["精度", "时长2位小数(小时)、金额2位小数(元)", "无浮点尾差"]],
    [18, 52, 52])
wb.save(os.path.join(ATT, "附件05_状态机规则与判定矩阵.xlsx"))
print("attachments saved:", [f for f in os.listdir(ATT)])
# ---------- deliverable ----------
EV0, EV1 = 4, 3 + N_EVENTS                      # 事件逐项判定数据区 4..203
TR0, TR1 = 4, 3 + N_TR                          # 流转明细核验数据区 4..430
REC_D0, REC_D1 = 6, 5 + N_REC                   # 复发清单数据区
ZG_SEC0, ZG_SEC1 = 49, 48 + N_ZG                # 纠错清单数据区（标题47/表头48）
ZG_ROWS = [(c["id"], c["eid"], c["ctime"], c["ztype"], c["link"], c["note"]) for c in CORRECTIONS]
FIRST_REG = {}
for st in STUBS:
    FIRST_REG[st["order"]] = min(FIRST_REG.get(st["order"], st["reg"]), st["reg"])
ORDER_CNT = Counter(st["order"] for st in STUBS)
TYPE_RANGE = "'监控说明'!$A$14:$E$18"
EV = "'事件逐项判定'"
TRS = "'流转明细核验'"
MS = "'监控说明'"

# 金额期望值按求值器同序浮点累加（SUM/SUMIFS 左到右、行序=STUBS序）
def _fsum(pred):
    return float(sum((float(s["amt"]) for s in STUBS if pred(s)), 0.0))
AMT_SEQ = float(sum((float(s["amt"]) for s in STUBS), 0.0))
EXP_AMT_SLA = _fsum(lambda s: s["sla_breach"])
EXP_AMT_REC = _fsum(lambda s: s["rec"])
EXP_AMT_STALE = _fsum(lambda s: s["claimed"] != s["final"])
EXP_AMT_CONC = 0.0
for _c in CONCLUSIONS:
    EXP_AMT_CONC += _fsum(lambda s, _c=_c: s["concl"] == _c)
EXP_AMT_TYPE = 0.0
for _t in TYPES:
    EXP_AMT_TYPE += _fsum(lambda s, _t=_t: s["type"] == _t[0])

wb = openpyxl.Workbook(); ws = wb.active; ws.title = "状态更新总览"
ws.cell(1, 1, f"{ENTITY} · 履约异常状态更新监控报告").font = TF
ws.merge_cells("A1:D1")
ws.cell(3, 1, "监控窗口2026-09-01~2026-11-29（90天台账）；报告基准时刻2026-11-30 18:00；"
              "状态机四态：待处理/处理中/已升级/已关闭。阈值与口径见附件01/02/05。").font = NF
ws.merge_cells("A3:D3"); ws.row_dimensions[3].height = 30
put(ws, 5, 1, "指标", bold=True, fill=HDR); put(ws, 5, 2, "结果", bold=True, fill=HDR)
put(ws, 5, 3, "说明", bold=True, fill=HDR)
metrics = [
    ("异常事件总数", (f"=COUNTA({EV}!A{EV0}:A{EV1})", N_EVENTS), INT, "登记台账全量"),
    ("最终状态-已关闭", (f'=COUNTIF({EV}!P{EV0}:P{EV1},"已关闭")', CNT_FINAL["已关闭"]), INT, "有效终态"),
    ("最终状态-处理中", (f'=COUNTIF({EV}!P{EV0}:P{EV1},"处理中")', CNT_FINAL["处理中"]), INT, "有效终态"),
    ("最终状态-已升级", (f'=COUNTIF({EV}!P{EV0}:P{EV1},"已升级")', CNT_FINAL["已升级"]), INT, "有效终态"),
    ("最终状态-待处理", (f'=COUNTIF({EV}!P{EV0}:P{EV1},"待处理")', CNT_FINAL["待处理"]), INT, "有效终态"),
    ("台账状态-已关闭", (f'=COUNTIF({EV}!I{EV0}:I{EV1},"已关闭")', CNT_CLAIMED["已关闭"]), INT, "登记口径"),
    ("台账状态-处理中", (f'=COUNTIF({EV}!I{EV0}:I{EV1},"处理中")', CNT_CLAIMED["处理中"]), INT, "登记口径"),
    ("台账状态-已升级", (f'=COUNTIF({EV}!I{EV0}:I{EV1},"已升级")', CNT_CLAIMED["已升级"]), INT, "登记口径"),
    ("台账状态-待处理", (f'=COUNTIF({EV}!I{EV0}:I{EV1},"待处理")', CNT_CLAIMED["待处理"]), INT, "登记口径"),
    ("状态机违规事件数", (f'=COUNTIF({EV}!AF{EV0}:AF{EV1},"违规")', N_ILLEGAL), INT, "有效路径含非法流转"),
    ("SLA超时事件数", (f"=COUNTIF({EV}!AD{EV0}:AD{EV1},1)", sum(1 for s in STUBS if s['sla_breach'])), INT, "首处理或关闭超时"),
    ("SLA1超时数", (f'=COUNTIF({EV}!AB{EV0}:AB{EV1},"超时")', CNT_SLA1["超时"]), INT, "首处理维度"),
    ("SLA2超时数", (f'=COUNTIF({EV}!AC{EV0}:AC{EV1},"超时")', CNT_SLA2["超时"]), INT, "关闭/在途维度"),
    ("复发事件数", (f"=COUNTIF({EV}!J{EV0}:J{EV1},1)", N_REC), INT, "同订单非首次"),
    ("纠错事件数", (f"=COUNTIF({EV}!AJ{EV0}:AJ{EV1},1)", N_CORR_EV), INT, "含纠错标记"),
    ("纠错记录数", (f"=COUNTA('复发与纠错清单'!A{ZG_SEC0}:A{ZG_SEC1})", N_ZG), INT, "纠错台账"),
    ("状态待更新事件数", (f'=COUNTIF({EV}!AG{EV0}:AG{EV1},"状态待更新")', CNT_CONCL["状态待更新"]), INT, "台账状态滞后"),
    ("更新标记数", (f'=COUNTIF({EV}!AI{EV0}:AI{EV1},"是")', sum(1 for s in STUBS if s['upd_mark'] == '是')), INT, "更新后状态≠台账状态"),
    ("订单金额总计(元)", (f"=SUM({EV}!H{EV0}:H{EV1})", AMT_SEQ), NUM2, "含税订单金额"),
    ("SLA超时涉及金额(元)", (f"=SUMIFS({EV}!H{EV0}:H{EV1},{EV}!AD{EV0}:AD{EV1},1)",
        EXP_AMT_SLA), NUM2, "超时事件金额"),
    ("复发涉及金额(元)", (f"=SUMIFS({EV}!H{EV0}:H{EV1},{EV}!J{EV0}:J{EV1},1)",
        EXP_AMT_REC), NUM2, "复发事件金额"),
    ("需更新涉及金额(元)", (f'=SUMIFS({EV}!H{EV0}:H{EV1},{EV}!AE{EV0}:AE{EV1},"需更新")',
        EXP_AMT_STALE), NUM2, "状态滞后金额"),
]
for i, (name, (fml, exp), fmt, note) in enumerate(metrics, 6):
    put(ws, i, 1, name); put(ws, i, 2, (fml, exp), fmt=fmt); put(ws, i, 3, note)
# 处置结论分布块（metrics占6-27行）
put(ws, 29, 1, "处置结论分布", bold=True); ws.merge_cells("A29:C29")
for j, h in enumerate(["处置结论", "事件数", "占比"], 1):
    put(ws, 30, j, h, bold=True, fill=HDR)
for k, cc in enumerate(CONCLUSIONS):
    r = 31 + k
    put(ws, r, 1, cc)
    put(ws, r, 2, (f'=COUNTIF({EV}!AG{EV0}:AG{EV1},"{cc}")', CNT_CONCL[cc]), fmt=INT)
    put(ws, r, 3, (f"=B{r}/B6", CNT_CONCL[cc] / N_EVENTS), fmt=PCT6)
put(ws, 37, 1, "合计", bold=True)
put(ws, 37, 2, ("=SUM(B31:B36)", N_EVENTS), fmt=INT, bold=True)
put(ws, 37, 3, ("=SUM(C31:C36)", 1.0), fmt=PCT6, bold=True)
# 最终状态分布块
put(ws, 40, 1, "最终有效状态分布", bold=True); ws.merge_cells("A40:C40")
for j, h in enumerate(["状态", "事件数", "占比"], 1):
    put(ws, 41, j, h, bold=True, fill=HDR)
for k, sname in enumerate(STATES):
    r = 42 + k
    put(ws, r, 1, sname)
    put(ws, r, 2, (f'=COUNTIF({EV}!P{EV0}:P{EV1},"{sname}")', CNT_FINAL[sname]), fmt=INT)
    put(ws, r, 3, (f"=B{r}/B6", CNT_FINAL[sname] / N_EVENTS), fmt=PCT6)
put(ws, 46, 1, "合计", bold=True)
put(ws, 46, 2, ("=SUM(B42:B45)", N_EVENTS), fmt=INT, bold=True)
put(ws, 46, 3, ("=SUM(C42:C45)", 1.0), fmt=PCT6, bold=True)
autowidth(ws, [24, 18, 60]); wrap_all(ws, 1); ws.freeze_panes = "A6"

# 事件逐项判定
ws = wb.create_sheet("事件逐项判定")
eh = ["事件ID", "订单号", "渠道", "类型代码", "严重度", "登记时间", "登记来源", "订单金额(元)",
      "台账状态", "复发标记", "纠错次数", "首次进入处理中时间", "已升级时间", "关闭时间",
      "最后流转时间", "最终有效状态", "有效流转数", "作废流转数", "首处理时长(h)", "关闭时长(h)",
      "是否进入处理", "是否已关闭", "处置建议", "责任岗位", "处置时限",
      "滞留时长(h)", "非法流转数", "SLA1判定", "SLA2判定", "SLA超时", "状态一致性",
      "状态机判定", "处置结论", "更新后状态", "更新标记", "是否已纠错"]
ws.cell(1, 1, f"{ENTITY} · 履约异常事件逐项判定（{N_EVENTS}条）").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(eh))
for j, h in enumerate(eh, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 42
SLA1_F = (f'=IF(U{{r}}=1,IF(S{{r}}>VLOOKUP(D{{r}},{TYPE_RANGE},3,FALSE),"超时","达标"),'
          f'IF(Z{{r}}>VLOOKUP(D{{r}},{TYPE_RANGE},3,FALSE),"超时","在途"))')
SLA2_F = (f'=IF(V{{r}}=1,IF(T{{r}}>VLOOKUP(D{{r}},{TYPE_RANGE},4,FALSE),"超时","达标"),'
          f'IF(Z{{r}}>{MS}!$B$8,"超时","在途"))')
CONCL_F = ('=IF(AF{r}="违规","状态异常待纠错",IF(AD{r}=1,"SLA超时处置",'
           'IF(AE{r}="需更新","状态待更新",IF(J{r}=1,"复发关注",'
           'IF(V{r}=1,"正常闭环","在途正常")))))')
for i, st in enumerate(STUBS):
    r = EV0 + i
    lits = [st["eid"], st["order"], st["chan"], st["type"], st["sev"], st["reg"], st["src"],
            float(st["amt"]), st["claimed"], st["rec"], st.get("corr_n", 0),
            st["t_proc"], st["t_esc"], st["t_close"], st["t_last"], st["final"],
            st["eff_n"], st["void_n"], float(st["fd_h"]), float(st["cd_h"]),
            st["entered"], st["is_closed"], st["advice"], st["owner"], st["deadline"]]
    forms = [
        (f"=ROUND(({MS}!$B$5-F{r})*24,2)", float(xl_round((to_excel(BASE_DT) - to_excel(st["reg"])) * 24, 2))),
        (f"=COUNTIFS({TRS}!$B${TR0}:$B${TR1},A{r},{TRS}!$I${TR0}:$I${TR1},\"非法\")", st["illegal"]),
        (SLA1_F.format(r=r), st["sla1"]),
        (SLA2_F.format(r=r), st["sla2"]),
        (f'=IF(OR(AB{r}="超时",AC{r}="超时"),1,0)', 1 if st["sla_breach"] else 0),
        (f'=IF(I{r}=P{r},"一致","需更新")', "一致" if st["claimed"] == st["final"] else "需更新"),
        (f'=IF(AA{r}>0,"违规","合规")', "违规" if st["illegal"] > 0 else "合规"),
        (CONCL_F.format(r=r), st["concl"]),
        (f'=IF(AF{r}="违规","待纠错",P{r})', st["upd_status"]),
        (f'=IF(AH{r}<>I{r},"是","否")', st["upd_mark"]),
        (f"=IF(K{r}>0,1,0)", 1 if st.get("corr_n", 0) > 0 else 0),
    ]
    fmts = {6: "yyyy-mm-dd hh:mm", 8: NUM2, 11: INT, 12: "yyyy-mm-dd hh:mm",
            13: "yyyy-mm-dd hh:mm", 14: "yyyy-mm-dd hh:mm", 15: "yyyy-mm-dd hh:mm",
            19: HRS, 20: HRS, 26: HRS, 27: INT, 30: INT, 36: INT}
    for j, v in enumerate(lits, 1):
        put(ws, r, j, v, fmt=fmts.get(j))
    for j, (fml, exp) in enumerate(forms, 26):
        put(ws, r, j, (fml, exp), fmt=fmts.get(j))
put(ws, EV1 + 2, 1, "校验汇总", bold=True); ws.merge_cells(start_row=EV1 + 2, start_column=1, end_row=EV1 + 2, end_column=6)
for j, h in enumerate(["校验项", "左侧值", "右侧值", "差异", "结果", "说明"], 1):
    put(ws, EV1 + 3, j, h, bold=True, fill=HDR)
dchecks = [
    ("状态异常待纠错数", f'=COUNTIF(AF{EV0}:AF{EV1},"违规")', N_ILLEGAL,
     f'={N_ILLEGAL}', N_ILLEGAL, INT, "有效路径含非法流转"),
    ("SLA超时事件数", f"=COUNTIF(AD{EV0}:AD{EV1},1)", sum(1 for s in STUBS if s['sla_breach']),
     f"={sum(1 for s in STUBS if s['sla_breach'])}", sum(1 for s in STUBS if s['sla_breach']), INT, "首处理或关闭超时"),
    ("状态待更新数", f'=COUNTIF(AG{EV0}:AG{EV1},"状态待更新")', CNT_CONCL["状态待更新"],
     f'={CNT_CONCL["状态待更新"]}', CNT_CONCL["状态待更新"], INT, "台账状态滞后"),
    ("复发关注数", f'=COUNTIF(AG{EV0}:AG{EV1},"复发关注")', CNT_CONCL["复发关注"],
     f'={CNT_CONCL["复发关注"]}', CNT_CONCL["复发关注"], INT, "同订单复发"),
    ("在途正常数", f'=COUNTIF(AG{EV0}:AG{EV1},"在途正常")', CNT_CONCL["在途正常"],
     f'={CNT_CONCL["在途正常"]}', CNT_CONCL["在途正常"], INT, "未关闭且合规"),
    ("正常闭环数", f'=COUNTIF(AG{EV0}:AG{EV1},"正常闭环")', CNT_CONCL["正常闭环"],
     f'={CNT_CONCL["正常闭环"]}', CNT_CONCL["正常闭环"], INT, "已关闭且合规"),
    ("结论合计", f"=SUM(AG{EV0}:AG{EV1})", 0, "=COUNTA(A" + str(EV0) + ":A" + str(EV1) + ")", N_EVENTS, INT, "占位"),
]
# 结论合计行用COUNTIF求和替代（文本列不能SUM）
dchecks[-1] = ("结论合计",
               f'=COUNTIF(AG{EV0}:AG{EV1},"状态异常待纠错")+COUNTIF(AG{EV0}:AG{EV1},"SLA超时处置")'
               f'+COUNTIF(AG{EV0}:AG{EV1},"状态待更新")+COUNTIF(AG{EV0}:AG{EV1},"复发关注")'
               f'+COUNTIF(AG{EV0}:AG{EV1},"在途正常")+COUNTIF(AG{EV0}:AG{EV1},"正常闭环")',
               N_EVENTS, f"=COUNTA(A{EV0}:A{EV1})", N_EVENTS, INT, "六类互斥合计")
for row, (name, lf, lv, rf, rv, fmt, note) in enumerate(dchecks, EV1 + 4):
    put(ws, row, 1, name); put(ws, row, 2, (lf, lv), fmt=fmt); put(ws, row, 3, (rf, rv), fmt=fmt)
    put(ws, row, 4, (f"=ROUND(B{row}-C{row},0)", 0), fmt=INT)
    put(ws, row, 5, (f'=IF(ABS(D{row})<0.5,"通过","失败")', "通过"))
    put(ws, row, 6, note)
autowidth(ws, [12, 18, 10, 10, 10, 18, 12, 13, 10, 9, 9, 20, 18, 18, 18, 12, 9, 10, 12, 12,
               10, 10, 60, 14, 14, 11, 10, 10, 10, 10, 11, 10, 12, 20, 12, 9, 10])
wrap_all(ws, 1); ws.freeze_panes = "A4"

# 流转明细核验
ws = wb.create_sheet("流转明细核验")
th = ["流水ID", "事件ID", "流转时间", "原状态", "新状态", "记录类型", "记录状态", "关联纠错ID", "单步判定"]
ws.cell(1, 1, f"{ENTITY} · 状态流转明细核验（{N_TR}条流水）").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(th))
for j, h in enumerate(th, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 30
for i, (st, t) in enumerate(ALL_TRANS):
    r = TR0 + i
    verdict = "已作废" if t["rstatus"] == "已作废" else \
        ("合法" if (t["frm"], t["to"]) in LEGAL else "非法")
    lits = [f"{t['eid']}-L{t['seq']:02d}", t["eid"], t["time"], t["frm"], t["to"],
            t["rtype"], t["rstatus"], t["corr"] or "—"]
    fml = (f'=IF(G{r}="已作废","已作废",IF(OR(AND(D{r}="待处理",E{r}="处理中"),'
           f'AND(D{r}="处理中",E{r}="已升级"),AND(D{r}="处理中",E{r}="已关闭"),'
           f'AND(D{r}="已升级",E{r}="已关闭")),"合法","非法"))')
    for j, v in enumerate(lits, 1):
        put(ws, r, j, v, fmt="yyyy-mm-dd hh:mm" if j == 3 else None)
    put(ws, r, 9, (fml, verdict))
sr = TR1 + 2
put(ws, sr, 1, "流转核验汇总", bold=True); ws.merge_cells(start_row=sr, start_column=1, end_row=sr, end_column=5)
for j, h in enumerate(["项目", "数量", "占比", "说明", ""], 1):
    put(ws, sr + 1, j, h, bold=True, fill=HDR)
tsum = [("有效流转", f'=COUNTIF(G{TR0}:G{TR1},"有效")', N_EFF, "参与有效路径判定"),
        ("已作废流转", f'=COUNTIF(G{TR0}:G{TR1},"已作废")', N_VOID, "误登记已作废"),
        ("非法有效流转", f'=COUNTIF(I{TR0}:I{TR1},"非法")', N_ILLEGAL, "未纠错的非法跳转"),
        ("流转总数", f"=COUNTA(A{TR0}:A{TR1})", N_TR, "有效+作废")]
for k, (name, fml, exp, note) in enumerate(tsum):
    r = sr + 2 + k
    put(ws, r, 1, name); put(ws, r, 2, (fml, exp), fmt=INT)
    put(ws, r, 3, (f"=B{r}/B{sr+5}", exp / N_TR), fmt=PCT6); put(ws, r, 4, note)
autowidth(ws, [16, 12, 18, 10, 10, 12, 10, 14, 10, 60]); wrap_all(ws, 1); ws.freeze_panes = "A4"
# 复发与纠错清单
ws = wb.create_sheet("复发与纠错清单")
ws.cell(1, 1, f"{ENTITY} · 复发事件与状态纠错清单").font = TF
ws.merge_cells("A1:H1")
ws.cell(3, 1, "复发口径：同一订单号在监控窗口内出现≥2条异常事件，除首次登记外均标记复发；"
              "纠错口径：误流转置已作废并留痕纠错记录，漏登流转补录为纠错补录。").font = NF
ws.merge_cells("A3:H3"); ws.row_dimensions[3].height = 30
rh = ["事件ID", "订单号", "类型代码", "登记时间", "同订单事件数", "复发序号", "首次事件登记时间", "处置结论"]
for j, h in enumerate(rh, 1):
    put(ws, 5, j, h, bold=True, fill=HDR)
ws.row_dimensions[5].height = 28
REC_EV = [st for st in STUBS if st["rec"]]
assert len(REC_EV) == REC_D1 - REC_D0 + 1
for i, st in enumerate(REC_EV):
    r = REC_D0 + i
    order_cnt = ORDER_CNT[st["order"]]
    first_reg = FIRST_REG[st["order"]]
    lits = [st["eid"], st["order"], st["type"], st["reg"], order_cnt,
            f"第{st['rank'] + 1}次", first_reg]
    forms = [
        (f"=COUNTIFS({EV}!$B${EV0}:$B${EV1},B{r})", order_cnt),
        (f"=VLOOKUP(A{r},{EV}!$A${EV0}:$AJ${EV1},33,FALSE)", st["concl"]),
    ]
    for j, v in enumerate(lits, 1):
        put(ws, r, j, v, fmt="yyyy-mm-dd hh:mm" if j in (4, 7) else INT if j == 5 else None)
    put(ws, r, 5, (forms[0][0], forms[0][1]), fmt=INT)
    put(ws, r, 8, (forms[1][0], forms[1][1]))
put(ws, 47, 1, "纠错记录清单", bold=True); ws.merge_cells("A47:H47")
zh = ["纠错ID", "事件ID", "纠错时间", "纠错类型", "关联流水ID", "事件类型", "处置结论", "纠错说明"]
for j, h in enumerate(zh, 1):
    put(ws, 48, j, h, bold=True, fill=HDR)
ws.row_dimensions[48].height = 28
EV_TYPE = {st["eid"]: st["type"] for st in STUBS}
for i, c in enumerate(CORRECTIONS):
    r = ZG_SEC0 + i
    st = next(s for s in STUBS if s["eid"] == c["eid"])
    lits = [c["id"], c["eid"], c["ctime"], c["ztype"], c["link"]]
    forms = [
        (f"=VLOOKUP(B{r},{EV}!$A${EV0}:$D${EV1},4,FALSE)", st["type"]),
        (f"=VLOOKUP(B{r},{EV}!$A${EV0}:$AJ${EV1},33,FALSE)", st["concl"]),
    ]
    for j, v in enumerate(lits, 1):
        put(ws, r, j, v, fmt="yyyy-mm-dd hh:mm" if j == 3 else None)
    put(ws, r, 6, (forms[0][0], forms[0][1]))
    put(ws, r, 7, (forms[1][0], forms[1][1]))
    put(ws, r, 8, c["note"])
autowidth(ws, [12, 18, 10, 18, 12, 14, 18, 14, 60]); wrap_all(ws, 1); ws.freeze_panes = "A6"

# 状态更新台账
ws = wb.create_sheet("状态更新台账")
lh = ["事件ID", "订单号", "渠道", "类型代码", "严重度", "登记时间", "原台账状态",
      "更新后状态", "更新标记", "处置结论", "处置建议", "最近流转时间"]
ws.cell(1, 1, f"{ENTITY} · 履约异常状态更新台账（{N_EVENTS}条）").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(lh))
for j, h in enumerate(lh, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 30
for i, st in enumerate(STUBS):
    r = EV0 + i
    lits = [st["eid"], st["order"], st["chan"], st["type"], st["sev"], st["reg"], st["claimed"]]
    forms = [
        (f"=VLOOKUP(A{r},{EV}!$A${EV0}:$AJ${EV1},34,FALSE)", st["upd_status"]),
        (f"=VLOOKUP(A{r},{EV}!$A${EV0}:$AJ${EV1},35,FALSE)", st["upd_mark"]),
        (f"=VLOOKUP(A{r},{EV}!$A${EV0}:$AJ${EV1},33,FALSE)", st["concl"]),
        (f"=VLOOKUP(A{r},{EV}!$A${EV0}:$AJ${EV1},23,FALSE)", st["advice"]),
    ]
    for j, v in enumerate(lits, 1):
        put(ws, r, j, v, fmt="yyyy-mm-dd hh:mm" if j == 6 else None)
    for j, (fml, exp) in enumerate(forms, 8):
        put(ws, r, j, (fml, exp))
    put(ws, r, 12, st["t_last"], fmt="yyyy-mm-dd hh:mm")
autowidth(ws, [12, 18, 12, 10, 10, 18, 12, 12, 10, 16, 60, 18]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 监控说明（参数/类型表/枚举/口径备注）
ws = wb.create_sheet("监控说明")
ws.cell(1, 1, f"{ENTITY} · 状态更新监控计算参数与口径").font = TF
ws.merge_cells("A1:L1")
ws.cell(3, 1, "本表为复算公式参数与口径对照：基准时刻、窗口、在途时限、异常类型SLA表；"
              "事件/流转/纠错明细见「事件逐项判定」「流转明细核验」「复发与纠错清单」。").font = NF
ws.merge_cells("A3:L3"); ws.row_dimensions[3].height = 30
params = [("报告基准时刻", BASE_DT, "yyyy-mm-dd hh:mm"),
          ("监控窗口起", WIN_S, "yyyy-mm-dd"),
          ("监控窗口止", WIN_E, "yyyy-mm-dd"),
          ("在途未关闭时限(小时)", float(AGING_H), HRS)]
for i, (label, val, fmt) in enumerate(params):
    r = 5 + i
    put(ws, r, 1, label, bold=True); put(ws, r, 2, val, fmt=fmt)
put(ws, 9, 1, "状态集合", bold=True); put(ws, 9, 2, "待处理/处理中/已升级/已关闭")
th2 = ["类型代码", "类型名称", "首处理SLA(小时)", "关闭SLA(小时)", "责任域"]
for j, h in enumerate(th2, 1):
    put(ws, 13, j, h, bold=True, fill=HDR)
for i, t in enumerate(TYPES):
    r = 14 + i
    for j, v in enumerate([t[0], t[1], t[3], t[4], t[2]], 1):
        put(ws, r, j, v, fmt=HRS if j in (3, 4) else None)
notes = ["口径备注：",
 "1. 有效路径=记录状态为有效的流转按时间升序；首条原状态必须为待处理，逐跳须命中合法流转对。",
 "2. 首处理时长=登记→首次进入处理中；关闭时长=登记→关闭；滞留时长=基准时刻-登记。",
 "3. SLA1：已处理比首处理时长vs类型SLA，未处理比滞留vs类型SLA；SLA2：已关闭比关闭时长vs类型SLA，未关闭比滞留vs168h。",
 "4. 复发：同一订单窗口内≥2条异常，除首次外标记；纠错：作废误流转+补录漏登，均留痕。",
 "5. 处置结论互斥优先级：状态异常待纠错→SLA超时处置→状态待更新→复发关注→在途正常→正常闭环。",
 "6. 更新后状态：违规事件置待纠错，其余取有效终态；台账状态滞后时以有效终态回写。"]
for k, n in enumerate(notes, 21):
    ws.cell(k, 1, n).font = NF
    ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=8)
autowidth(ws, [30, 18, 16, 16, 14, 40, 14, 14]); wrap_all(ws, 1); ws.freeze_panes = "A5"

# 统计与核验
ws = wb.create_sheet("统计与核验")
ws.cell(1, 1, f"{ENTITY} · 统计闭合与核验").font = TF
ws.merge_cells("A1:F1")
for j, h in enumerate(["核验项", "公式结果", "期望值", "差异", "结果", "说明"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
SN = "'监控说明'"
N_STALE_UPD = sum(1 for s in STUBS if s["upd_mark"] == "是")
FD_VALS = [float(s["fd_h"]) for s in STUBS]
CD_VALS = [float(s["cd_h"]) for s in STUBS]
def _stdev(vals):
    m = sum(vals) / len(vals)
    return (sum((v - m) ** 2 for v in vals) / (len(vals) - 1)) ** 0.5
AMT_CONC = "".join(
    f"+SUMIFS({EV}!H{EV0}:H{EV1},{EV}!AG{EV0}:AG{EV1},\"{c}\")" for c in CONCLUSIONS[1:])
AMT_TYPE = "".join(
    f"+SUMIFS({EV}!H{EV0}:H{EV1},{EV}!D{EV0}:D{EV1},\"{t[0]}\")" for t in TYPES[1:])
_SLA_N = sum(1 for s in STUBS if s["sla_breach"])
checks = [
    ("事件逐项判定行数", (f"=COUNTA({EV}!A{EV0}:A{EV1})", N_EVENTS), N_EVENTS, "登记台账全量"),
    ("流转流水总数", (f"=COUNTA({TRS}!A{TR0}:A{TR1})", N_TR), N_TR, "有效+作废"),
    ("有效流转数", (f'=COUNTIF({TRS}!G{TR0}:G{TR1},"有效")', N_EFF), N_EFF, "参与路径判定"),
    ("已作废流转数", (f'=COUNTIF({TRS}!G{TR0}:G{TR1},"已作废")', N_VOID), N_VOID, "误登记作废"),
    ("非法有效流转数", (f'=COUNTIF({TRS}!I{TR0}:I{TR1},"非法")', N_ILLEGAL), N_ILLEGAL, "未纠错非法"),
    ("纠错记录数", (f"=COUNTA('复发与纠错清单'!A{ZG_SEC0}:A{ZG_SEC1})", N_ZG), N_ZG, "纠错台账"),
    ("复发事件数", (f"=COUNTIF({EV}!J{EV0}:J{EV1},1)", N_REC), N_REC, "同订单非首次"),
    ("纠错事件数", (f"=COUNTIF({EV}!AJ{EV0}:AJ{EV1},1)", N_CORR_EV), N_CORR_EV, "含纠错标记"),
    ("违规事件数", (f'=COUNTIF({EV}!AF{EV0}:AF{EV1},"违规")', N_ILLEGAL), N_ILLEGAL, "状态机违规"),
    ("SLA超时事件数", (f"=COUNTIF({EV}!AD{EV0}:AD{EV1},1)", _SLA_N), _SLA_N, "SLA超时"),
    ("处置结论合计", (f'=COUNTIF({EV}!AG{EV0}:AG{EV1},"状态异常待纠错")'
      f'+COUNTIF({EV}!AG{EV0}:AG{EV1},"SLA超时处置")+COUNTIF({EV}!AG{EV0}:AG{EV1},"状态待更新")'
      f'+COUNTIF({EV}!AG{EV0}:AG{EV1},"复发关注")+COUNTIF({EV}!AG{EV0}:AG{EV1},"在途正常")'
      f'+COUNTIF({EV}!AG{EV0}:AG{EV1},"正常闭环")', N_EVENTS), N_EVENTS, "六类互斥"),
    ("最终状态合计", (f'=COUNTIF({EV}!P{EV0}:P{EV1},"待处理")+COUNTIF({EV}!P{EV0}:P{EV1},"处理中")'
      f'+COUNTIF({EV}!P{EV0}:P{EV1},"已升级")+COUNTIF({EV}!P{EV0}:P{EV1},"已关闭")', N_EVENTS),
     N_EVENTS, "四态互斥"),
    ("更新标记数", (f'=COUNTIF({EV}!AI{EV0}:AI{EV1},"是")', N_STALE_UPD), N_STALE_UPD, "需回写状态"),
    ("金额-按结论分项合计",
     (f"=SUMIFS({EV}!H{EV0}:H{EV1},{EV}!AG{EV0}:AG{EV1},\"状态异常待纠错\"){AMT_CONC}",
      EXP_AMT_CONC), float(GRAND_AMT), "六类分项=总计"),
    ("金额-按类型分项合计",
     (f"=SUMIFS({EV}!H{EV0}:H{EV1},{EV}!D{EV0}:D{EV1},\"A\"){AMT_TYPE}",
      EXP_AMT_TYPE), float(GRAND_AMT), "五类分项=总计"),
    ("首处理时长样本标准差",
     (f"=_xlfn.STDEV.S({EV}!S{EV0}:S{EV1})", _stdev(FD_VALS)), _stdev(FD_VALS),
     "小时，含未处理0值"),
    ("关闭时长样本标准差",
     (f"=_xlfn.STDEV.S({EV}!T{EV0}:T{EV1})", _stdev(CD_VALS)), _stdev(CD_VALS),
     "小时，含未关闭0值"),
]
for i, (name, (fml, exp), expv, note) in enumerate(checks, 4):
    put(ws, i, 1, name); put(ws, i, 2, (fml, exp))
    put(ws, i, 3, expv); put(ws, i, 4, ("=ROUND(B" + str(i) + "-C" + str(i) + ",6)", 0.0))
    put(ws, i, 5, ('=IF(ABS(D' + str(i) + ')<0.000001,"通过","失败")', "通过"))
    put(ws, i, 6, note)
notes2 = ["勾稽要求：事件/流转/纠错计数闭合；金额按结论与类型分项合计=总计，差异=0.00元。",
 "有效路径=记录状态为有效的流转按时间升序；已作废与纠错补录口径见附件01/04。",
 "SLA超时=首处理或关闭任一维度超时；在途未关闭时限168小时；复发=同订单非首次事件。",
 "更新后状态：状态机违规置待纠错，其余取有效终态；台账状态滞后时以有效终态回写。"]
for k, n in enumerate(notes2, 4 + len(checks) + 2):
    ws.cell(k, 1, n).font = NF; ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=6)
autowidth(ws, [24, 14, 14, 12, 8, 56]); wrap_all(ws, 1); ws.freeze_panes = "A4"

err = validate_formula_semantics(wb)
print("formula_semantics_max_error=", err)
out = os.path.join(DEL, "履约异常状态更新监控报告.xlsx")
save_cached(wb, out)
print("saved", out)

# ---------- stats.json ----------
stats = {
    "tid": TID, "entity": ENTITY, "company": COMPANY,
    "base_dt": BASE_DT.strftime("%Y-%m-%d %H:%M"),
    "window": [WIN_S.isoformat(), WIN_E.isoformat()], "aging_h": float(AGING_H),
    "events": N_EVENTS, "transitions": N_TR, "eff_transitions": N_EFF,
    "void_transitions": N_VOID, "illegal_hops": N_ILLEGAL,
    "recurring": N_REC, "corr_events": N_CORR_EV, "zg_records": N_ZG, "stale": N_STALE,
    "upd_mark_count": N_STALE_UPD,
    "sla_breach_count": sum(1 for s in STUBS if s["sla_breach"]),
    "conclusions": {k: CNT_CONCL[k] for k in CONCLUSIONS},
    "final_states": {k: CNT_FINAL[k] for k in STATES},
    "claimed_states": {k: CNT_CLAIMED[k] for k in STATES},
    "sla1": {k: CNT_SLA1[k] for k in ["达标", "超时", "在途"]},
    "sla2": {k: CNT_SLA2[k] for k in ["达标", "超时", "在途"]},
    "types": {t[0]: {"name": t[1], "domain": t[2], "sla1_h": t[3], "sla2_h": t[4],
                     "count": CNT_TYPE[t[0]]} for t in TYPES},
    "channels": dict(CNT_CHAN), "severities": dict(CNT_SEV),
    "grand_amt": float(GRAND_AMT),
    "amt_by_conclusion": {c: float(sum((s["amt"] for s in STUBS if s["concl"] == c), D("0")))
                          for c in CONCLUSIONS},
    "amt_by_type": {t[0]: float(sum((s["amt"] for s in STUBS if s["type"] == t[0]), D("0")))
                    for t in TYPES},
    "amt_sla_breach": float(sum((s["amt"] for s in STUBS if s["sla_breach"]), D("0"))),
    "amt_recurring": float(sum((s["amt"] for s in STUBS if s["rec"]), D("0"))),
    "amt_stale": float(sum((s["amt"] for s in STUBS if s["claimed"] != s["final"]), D("0"))),
    "fd_hours_stdev": _stdev(FD_VALS), "cd_hours_stdev": _stdev(CD_VALS),
    "per_event": [{"eid": s["eid"], "order": s["order"], "chan": s["chan"], "type": s["type"],
                   "sev": s["sev"], "reg": s["reg"].strftime("%Y-%m-%d %H:%M"),
                   "amt": float(s["amt"]), "claimed": s["claimed"], "final": s["final"],
                   "rec": s["rec"], "corr_n": s.get("corr_n", 0), "illegal": s["illegal"],
                   "eff_n": s["eff_n"], "void_n": s["void_n"], "entered": s["entered"],
                   "is_closed": s["is_closed"], "fd_h": float(s["fd_h"]), "cd_h": float(s["cd_h"]),
                   "age_h": float(s["age_h"]), "sla1": s["sla1"], "sla2": s["sla2"],
                   "sla_breach": s["sla_breach"], "concl": s["concl"],
                   "upd_status": s["upd_status"], "upd_mark": s["upd_mark"],
                   "advice": s["advice"], "owner": s["owner"], "deadline": s["deadline"],
                   "viol_kind": s["viol_kind"]} for s in STUBS],
    "corrections": [{**c, "ctime": c["ctime"].strftime("%Y-%m-%d %H:%M") if c.get("ctime") else None}
                    for c in CORRECTIONS],
    "attachments": ["附件01_履约异常监控任务书与口径规则.xlsx", "附件02_异常类型与主数据.xlsx",
                    "附件03_履约异常事件登记台账.xlsx", "附件04_状态流转流水与纠错台账.xlsx",
                    "附件05_状态机规则与判定矩阵.xlsx"],
    "deliverable": "履约异常状态更新监控报告.xlsx",
    "formula_semantics_max_error": err,
}
with open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8") as fo:
    json.dump(stats, fo, ensure_ascii=False, indent=1)
print("stats.json written")
