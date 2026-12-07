#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037520256077604 棉朵BloomBaby 618大促售后洪峰状态机专项监控。

场景：618/双11类大促售后洪峰期间，退货退款/换货/仅退款/维修四类售后单在
「已受理→审核中→退货中→质检中→退款中/换货发货中/维修中→已完成」状态机上的
流转积压监控、SLA超时分级、异常边界（超时未退货/质检争议/部分退款）判定与
状态更新结果结构化输出。与 T1 常态状态机区隔：本题聚焦洪峰积压与超时分级。
"""
import json
import os
import random
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter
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

TID = "7709037520256077604"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
rng = random.Random(7709037520)
SNAPSHOT = datetime(2026, 7, 27, 12, 0)      # 监控基准时点（洪峰消化期）
W0 = datetime(2026, 6, 22, 0, 0)            # 洪峰窗口起（618大促起量）
W1_DATE = date(2026, 7, 27)                 # 洪峰窗口止（申请受理覆盖至快照日）
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)

D = lambda x: Decimal(str(x))
def money(x):
    return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def pct6(x):
    return f"{float(x)*100:.6f}%"
def f2(x):
    return float(money(x))
def r6(x):
    return float(D(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP))

# ---------- 状态机模型（输入规则，非计算结果） ----------
S_ACC, S_REV, S_RET, S_QC, S_REF, S_EXC, S_REP = "已受理", "审核中", "退货中", "质检中", "退款中", "换货发货中", "维修中"
T_DONE, T_REJ, T_CLS = "已完成", "已拒绝", "已关闭"
TYPES = ["退货退款", "换货", "仅退款", "维修"]
PATHS = {
    "退货退款": [S_ACC, S_REV, S_RET, S_QC, S_REF, T_DONE],
    "换货":     [S_ACC, S_REV, S_RET, S_QC, S_EXC, T_DONE],
    "仅退款":   [S_ACC, S_REV, S_REF, T_DONE],
    "维修":     [S_ACC, S_REV, S_REP, T_DONE],
}
SLA_HOURS = {S_ACC: 12, S_REV: 24, S_RET: 120, S_QC: 48, S_REF: 72, S_EXC: 72, S_REP: 168}
NON_TERM = [S_ACC, S_REV, S_RET, S_QC, S_REF, S_EXC, S_REP]
# 超时分级界（停留时长/SLA小时）
RATIO_L1, RATIO_L2 = 1.0, 2.0
# 建议动作优先级：异常边界 > 二级超时 > 一级超时 > 正常

# ---------- 售后单生成 ----------
# 每票: type, visited(进入的状态序列，末位=当前状态或终态), fly(在途)/term,
#       grade(SLA分级目标,仅在途), special(dict: qc_dispute/refund_case/dirty)
ROSTER = []
GRADE_CYCLE = ["正常", "一级超时", "二级超时", "正常", "一级超时", "二级超时", "二级超时", "正常", "一级超时", "二级超时"]
_gc = [0]

def _grade():
    g = GRADE_CYCLE[_gc[0] % len(GRADE_CYCLE)]
    _gc[0] += 1
    return g

def add_fly(typ, state, grade=None, special=None):
    idx = PATHS[typ].index(state)
    ROSTER.append(dict(type=typ, visited=PATHS[typ][:idx + 1], fly=True,
                       state=state, grade=grade or _grade(), special=special or {}))

def add_done(typ):
    ROSTER.append(dict(type=typ, visited=list(PATHS[typ]), fly=False, term=T_DONE, special={}))

def add_reject(typ, frm):
    idx = PATHS[typ].index(frm)
    ROSTER.append(dict(type=typ, visited=PATHS[typ][:idx + 1] + [T_REJ], fly=False, term=T_REJ, special={}))

def add_close(typ, frm):
    idx = PATHS[typ].index(frm)
    ROSTER.append(dict(type=typ, visited=PATHS[typ][:idx + 1] + [T_CLS], fly=False, term=T_CLS, special={}))

# ---- 退货退款 A ----
for _ in range(9):  add_done("退货退款")
add_reject("退货退款", S_REV); add_reject("退货退款", S_REV); add_reject("退货退款", S_QC)
add_close("退货退款", S_RET); add_close("退货退款", S_QC)
for _ in range(5):  add_fly("退货退款", S_ACC)
for _ in range(6):  add_fly("退货退款", S_REV)
# 退货中：前4张超SLA未退货边界(等级>=一级超时)，其余正常/一级
for g in ["一级超时", "二级超时", "一级超时", "二级超时", "正常", "正常", "一级超时", "正常", "正常"]:
    add_fly("退货退款", S_RET, grade=g)
# 质检中：3张质检争议边界
for i in range(7):
    add_fly("退货退款", S_QC, special={"qc_dispute": True} if i < 3 else {})
# 退款中：3张部分退款边界 + 未付/已付待完结混合
for i in range(7):
    case = "部分" if i < 3 else ("普通" if i % 2 == 1 else "已付")
    add_fly("退货退款", S_REF, special={"refund_case": case})

# ---- 换货 B ----
for _ in range(5):  add_done("换货")
add_reject("换货", S_REV); add_reject("换货", S_REV); add_reject("换货", S_QC)
add_close("换货", S_RET)
for _ in range(2):  add_fly("换货", S_ACC)
for _ in range(3):  add_fly("换货", S_REV)
for g in ["一级超时", "二级超时", "正常", "正常", "正常"]:
    add_fly("换货", S_RET, grade=g)
for i in range(4):
    add_fly("换货", S_QC, special={"qc_dispute": True} if i == 0 else {})
for _ in range(3):  add_fly("换货", S_EXC)

# ---- 仅退款 C ----
for _ in range(6):  add_done("仅退款")
add_reject("仅退款", S_REV); add_reject("仅退款", S_REV)
add_close("仅退款", S_REV)
for _ in range(3):  add_fly("仅退款", S_ACC)
for _ in range(4):  add_fly("仅退款", S_REV)
for i in range(14):
    case = "部分" if i < 5 else ("普通" if i % 2 == 1 else "已付")
    add_fly("仅退款", S_REF, special={"refund_case": case})

# ---- 维修 D ----
for _ in range(4):  add_done("维修")
add_reject("维修", S_REV)
add_close("维修", S_REP)
for _ in range(2):  add_fly("维修", S_ACC)
for _ in range(3):  add_fly("维修", S_REV)
for _ in range(8):  add_fly("维修", S_REP)

# ---- 脏事件注入（4张票末尾追加非法流转，核验须捕获） ----
DIRTY = {
    "退货退款": (S_REF, S_REV),   # 退款中→审核中 倒流
    "仅退款":   (S_REF, S_RET),   # 退款中→退货中 仅退款不可达
    "换货":     (T_DONE, S_EXC),  # 已完成→换货发货中 终态重开
    "维修":     (S_REP, S_REF),   # 维修中→退款中 维修不可达
}
_dirty_assigned = set()
for t in ROSTER:
    typ = t["type"]
    if typ in DIRTY and typ not in _dirty_assigned:
        # 选一张当前状态匹配 dirty from_state 的在途票（换货选终态票）
        want_from = DIRTY[typ][0]
        if t["fly"] and t["state"] == want_from or (not t["fly"] and t["term"] == want_from):
            t["special"]["dirty"] = DIRTY[typ]
            _dirty_assigned.add(typ)
assert len(_dirty_assigned) == 4, _dirty_assigned

# ---------- 时序分配 ----------
GRADE_RATIO = {"正常": (0.30, 0.92), "一级超时": (1.06, 1.88), "二级超时": (2.10, 3.60)}
MAX_LEAD_H = 720

def _hour_floor(dt):
    return dt.replace(minute=0, second=0, microsecond=0)

def distribute_hours(total_h, states):
    """整数小时按 SLA 权重分摊，和=total_h，每项>=1。"""
    n = len(states)
    assert total_h >= n, (total_h, states)
    w = [SLA_HOURS[s] for s in states]
    tw = sum(w)
    base = [max(1, int(total_h * x / tw)) for x in w]
    diff = total_h - sum(base)
    order = sorted(range(n), key=lambda i: -w[i])
    i = 0
    while diff > 0:
        base[order[i % n]] += 1
        diff -= 1
        i += 1
    while diff < 0:
        cand = [k for k in order if base[k] > 1]
        if not cand:
            break
        base[cand[0]] -= 1
        diff += 1
    assert sum(base) == total_h and all(b >= 1 for b in base), (total_h, states, base)
    return base

def assign_fly(t):
    state = t["state"]
    sla = SLA_HOURS[state]
    lo, hi = GRADE_RATIO[t["grade"]]
    dwell = max(1, int(round(sla * rng.uniform(lo, hi))))
    n_prev = len(t["visited"]) - 1
    last_enter = SNAPSHOT - timedelta(hours=dwell)
    if n_prev == 0:
        # 首状态（已受理）：申请时间=进入时间=SNAPSHOT-dwell，无前序停留
        apply_dt = _hour_floor(last_enter)
        assert W0 <= apply_dt <= SNAPSHOT - timedelta(hours=1), (apply_dt, dwell)
        return apply_dt, last_enter, dwell, 0
    for _ in range(400):
        apply_dt = _hour_floor(W0 + timedelta(hours=rng.uniform(0, (SNAPSHOT - W0).total_seconds() / 3600 - 2)))
        if apply_dt < W0:
            apply_dt = W0
        span_h = int(round((last_enter - apply_dt).total_seconds() / 3600))
        if span_h < n_prev * 2 or span_h > MAX_LEAD_H:
            continue
        return apply_dt, last_enter, dwell, span_h
    raise AssertionError(f"no timing fit: {t['type']} {state} {t['grade']} dwell={dwell}")

def assign_term(t):
    n = len(t["visited"]) - 1
    for _ in range(400):
        apply_dt = _hour_floor(W0 + timedelta(hours=rng.uniform(0, (SNAPSHOT - W0).total_seconds() / 3600 - 2)))
        if apply_dt < W0:
            apply_dt = W0
        span_h = rng.randint(max(6, n * 3), 620)
        comp = apply_dt + timedelta(hours=span_h)
        if comp > SNAPSHOT - timedelta(hours=1):
            continue
        return apply_dt, comp, span_h
    raise AssertionError(f"no term timing fit: {t['type']} {t['term']}")

# ---------- 建单 ----------
TICKETS = []
EVENTS = []
eid_n = 0
TRIGGER = {
    ("新建", S_ACC): "客户申请",
    (S_ACC, S_REV): "受理流转",
    (S_REV, S_RET): "退货申请",
    (S_REV, S_REF): "退款发起",
    (S_REV, S_REP): "寄修受理",
    (S_RET, S_QC): "退货签收",
    (S_QC, S_REF): "质检通过",
    (S_QC, S_EXC): "质检通过",
    (S_QC, T_REJ): "质检不合格",
    (S_REV, T_REJ): "审核拒绝",
    (S_REF, T_DONE): "退款完成",
    (S_EXC, T_DONE): "换货完成",
    (S_REP, T_DONE): "维修完成",
}

def trigger_of(frm, to):
    if to == T_CLS:
        return "系统超时关闭"
    return TRIGGER[(frm, to)]

for i, t in enumerate(ROSTER):
    tid = f"AS-{i + 1:04d}"
    oid = f"SO-{640000 + i * 7}"
    typ = t["type"]
    visited = t["visited"]
    if t["fly"]:
        apply_dt, last_enter, dwell, span_h = assign_fly(t)
        dwell_states = visited[:-1]
        dwells = distribute_hours(span_h, dwell_states) if dwell_states else []
        enters = {}
        cur = apply_dt
        for k, s in enumerate(visited):
            if k == 0:
                enters[s] = apply_dt
            else:
                cur = cur + timedelta(hours=dwells[k - 1])
                enters[s] = cur
        assert enters[visited[-1]] == last_enter, (enters[visited[-1]], last_enter)
        current = visited[-1]
        state_enter = enters[current]
        dwell_actual = (SNAPSHOT - state_enter).total_seconds() / 3600
        assert abs(dwell_actual - dwell) < 0.01, (dwell_actual, dwell)
        is_term = 0
        term_state = None
        completion = None
    else:
        apply_dt, comp, span_h = assign_term(t)
        dwell_states = visited[:-1]
        dwells = distribute_hours(span_h, dwell_states)
        enters = {}
        cur = apply_dt
        for k, s in enumerate(visited):
            if k == 0:
                enters[s] = apply_dt
            else:
                cur = cur + timedelta(hours=dwells[k - 1])
                enters[s] = cur
        assert enters[visited[-1]] == comp, (enters[visited[-1]], comp)
        current = visited[-1]
        state_enter = enters[current]
        is_term = 1
        term_state = current
        completion = comp
        dwell_actual = None
    # events
    evs = []
    for k, s in enumerate(visited):
        frm = "新建" if k == 0 else visited[k - 1]
        eid_n += 1
        evs.append(dict(id=f"EV-{eid_n:04d}", ticket=tid, typ=typ, seq=k + 1,
                        frm=frm, to=s, ts=enters[s], trig=trigger_of(frm, s)))
    # dirty event appended（标记 dirty，时间在本票末条真实事件之后、基准时点之前）
    if "dirty" in t["special"]:
        df, dt_ = t["special"]["dirty"]
        eid_n += 1
        base_ts = evs[-1]["ts"]
        dts = min(SNAPSHOT - timedelta(hours=1), base_ts + timedelta(hours=rng.randint(6, 72)))
        evs.append(dict(id=f"EV-{eid_n:04d}", ticket=tid, typ=typ, seq=len(visited) + 1,
                        frm=df, to=dt_, ts=dts, trig="异常流转", dirty=True))
    EVENTS.extend(evs)
    # amounts
    order_amt = money(rng.uniform(120, 1800) if typ in ("退货退款", "仅退款") else rng.uniform(200, 2500))
    due = order_amt if typ in ("退货退款", "仅退款") else money(0)
    # refund paid
    paid = money(0)
    if typ in ("退货退款", "仅退款"):
        if t["fly"] and current == S_REF:
            case = t["special"].get("refund_case", "普通")
            if case == "部分":
                paid = money(due * D(str(rng.choice(["0.35", "0.50", "0.65"]))))
                assert 0 < paid < due
            elif case == "已付":
                paid = due
        elif term_state == T_DONE:
            paid = due
    # qc_result
    if typ not in ("退货退款", "换货"):
        qc = "不适用"
    else:
        qc_idx = PATHS[typ].index(S_QC)
        if S_QC not in visited:
            qc = "未质检"
        elif visited[-1] == S_QC:
            qc = "质检争议" if t["special"].get("qc_dispute") else "质检中"
        elif term_state == T_REJ and len(visited) >= 2 and visited[-2] == S_QC:
            qc = "不合格"
        else:
            # moved past QC or closed after QC
            after = PATHS[typ][qc_idx + 1:]
            qc = "合格" if any(s in visited for s in after) else "质检中"
    # return_status
    if typ not in ("退货退款", "换货"):
        rs = "不适用"
    else:
        r_idx = PATHS[typ].index(S_RET)
        if S_RET not in visited:
            rs = "未发起退货"
        elif visited[-1] == S_RET:
            rs = "退货在途"
        elif term_state == T_CLS and visited[-2] == S_RET:
            rs = "退货在途"
        else:
            rs = "已签收入库"
    rec = dict(id=tid, oid=oid, typ=typ, apply=apply_dt, visited=visited, fly=t["fly"],
               current=current, state_enter=state_enter, is_term=is_term, term=term_state,
               completion=completion, due=due, paid=paid, qc=qc, rs=rs,
               special=t["special"], grade=t.get("grade"), dwell=dwell_actual, enters=enters)
    TICKETS.append(rec)

# ---------- SLA 分级与边界（Python 侧实算，供 stats/断言；交付物用公式重算） ----------
def sla_grade(dwell_h, sla_h):
    r = dwell_h / sla_h
    if r <= RATIO_L1: return "正常"
    if r <= RATIO_L2: return "一级超时"
    return "二级超时"

for t in TICKETS:
    if t["fly"]:
        t["sla_h"] = SLA_HOURS[t["current"]]
        t["dwell_h"] = (SNAPSHOT - t["state_enter"]).total_seconds() / 3600
        t["ratio"] = t["dwell_h"] / t["sla_h"]
        t["grade_calc"] = sla_grade(t["dwell_h"], t["sla_h"])
        # 边界
        b = []
        if t["typ"] in ("退货退款", "换货") and t["current"] == S_RET and t["dwell_h"] > SLA_HOURS[S_RET]:
            b.append("超时未退货")
        if t["qc"] == "质检争议":
            b.append("质检争议")
        if t["typ"] in ("退货退款", "仅退款") and t["due"] > 0 and 0 < t["paid"] < t["due"]:
            b.append("部分退款")
        t["boundary"] = b
        t["boundary_primary"] = b[0] if b else "无"
    else:
        t["sla_h"] = None; t["dwell_h"] = None; t["ratio"] = None
        t["grade_calc"] = "终态"; t["boundary"] = []; t["boundary_primary"] = "无"
    # 建议动作（优先级：边界>二级>一级>正常）
    if not t["fly"]:
        t["action"] = "终态无需更新"
    elif t["boundary"]:
        t["action"] = {"超时未退货": "退货超时催办", "质检争议": "质检争议复核", "部分退款": "部分退款补足"}[t["boundary_primary"]]
    elif t["grade_calc"] == "二级超时":
        t["action"] = "人工介入升级"
    elif t["grade_calc"] == "一级超时":
        t["action"] = "加急催办"
    else:
        t["action"] = "正常流转监控"

INFLIGHT = [t for t in TICKETS if t["fly"]]
TERMINAL = [t for t in TICKETS if not t["fly"]]

# ---------- 汇总与断言 ----------
CNT_TYPE = Counter(t["typ"] for t in TICKETS)
CNT_STATE = Counter(t["current"] for t in TICKETS)
CNT_GRADE = Counter(t["grade_calc"] for t in INFLIGHT)
CNT_BOUNDARY = Counter(b for t in INFLIGHT for b in t["boundary"])
CNT_BOUNDARY_PRIMARY = Counter(t["boundary_primary"] for t in INFLIGHT)
CNT_ACTION = Counter(t["action"] for t in INFLIGHT)
CNT_TERM = Counter(t["term"] for t in TERMINAL)
DIRTY_EVENTS = [e for e in EVENTS if e.get("dirty")]
LEGAL_EVENTS = [e for e in EVENTS if not e.get("dirty")]

assert len(TICKETS) == len(ROSTER)
assert len(INFLIGHT) + len(TERMINAL) == len(TICKETS)
assert all(t["apply"] >= W0 and t["apply"] <= SNAPSHOT - timedelta(hours=1) for t in TICKETS)
assert all(t["state_enter"] < SNAPSHOT for t in TICKETS)
assert all(t["paid"] <= t["due"] for t in TICKETS)
assert len(DIRTY_EVENTS) == 4, len(DIRTY_EVENTS)
# 事件数 = 各票 visited 长度 + dirty 数
exp_events = sum(len(t["visited"]) for t in TICKETS) + len(DIRTY_EVENTS)
assert len(EVENTS) == exp_events, (len(EVENTS), exp_events)
# 在途/终态闭合
assert CNT_GRADE["正常"] + CNT_GRADE["一级超时"] + CNT_GRADE["二级超时"] == len(INFLIGHT)
assert sum(CNT_ACTION.values()) == len(INFLIGHT)
assert sum(CNT_TERM.values()) == len(TERMINAL)
# 金额闭合：已退<=应退 已在上；应退合计
total_due = sum((t["due"] for t in TICKETS), D("0.00"))
total_paid = sum((t["paid"] for t in TICKETS), D("0.00"))
partial_cnt = sum(1 for t in TICKETS if t["typ"] in ("退货退款", "仅退款") and 0 < t["paid"] < t["due"])
# 异常边界互斥（退货中/质检中/退款中状态互斥 → 三类边界天然互斥）
assert all(len(t["boundary"]) <= 1 for t in INFLIGHT), [t["id"] for t in INFLIGHT if len(t["boundary"]) > 1]
assert sum(CNT_BOUNDARY.values()) == sum(1 for t in INFLIGHT if t["boundary"]), (CNT_BOUNDARY, sum(1 for t in INFLIGHT if t["boundary"]))

print("tickets=", len(TICKETS), "inflight=", len(INFLIGHT), "terminal=", len(TERMINAL), "events=", len(EVENTS))
print("types:", dict(CNT_TYPE))
print("states:", dict(CNT_STATE))
print("grades:", dict(CNT_GRADE))
print("boundary:", dict(CNT_BOUNDARY), "primary:", dict(CNT_BOUNDARY_PRIMARY))
print("actions:", dict(CNT_ACTION))
print("terminal:", dict(CNT_TERM))
print("due_total=", total_due, "paid_total=", total_paid, "partial=", partial_cnt)
print("apply range:", min(t["apply"] for t in TICKETS), "->", max(t["apply"] for t in TICKETS))

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, INTG = '0.00', '0.000000%', '#,##0', '0.000000'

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

def sheet_table(wb, name, title, headers, rows, widths=None, fmts=None, notes=None, start=4):
    ws = wb.create_sheet(name)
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

def xcountif(rng_, criteria):
    return sum(1 for value in flatten(rng_) if value == criteria)

def xcountifs(*args):
    ranges = [flatten(x) for x in args[0::2]]
    criteria = args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(values[i] == criterion for values, criterion in zip(ranges, criteria)))

def xsumif(rng_, criteria, sumrng):
    values = flatten(rng_); sums = flatten(sumrng)
    return sum((s for value, s in zip(values, sums) if value == criteria), 0)

def xsumifs(*args):
    sumrng = flatten(args[0])
    ranges = [flatten(x) for x in args[1::2]]
    criteria = args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(values[i] == criterion for values, criterion in zip(ranges, criteria))), 0)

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

formula_count = 0
def count_formulas(wb):
    global formula_count
    formula_count = sum(1 for ws in wb for row in ws for c in row if c.data_type == 'f')
    return formula_count

# ================= attachments =================
# 附件01：任务书 + 状态机模型 + 流转规则 + SLA + 建议规则 + 统计口径
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "监控任务书", f"{ENTITY} · 618大促售后洪峰状态机专项监控任务书", ["项目", "内容"], [
    ["监控主体", f"{COMPANY}（品牌：{ENTITY}）售后运营"],
    ["监控对象", "618大促售后洪峰期间受理的退货退款/换货/仅退款/维修四类售后单"],
    ["监控基准时点", SNAPSHOT.strftime("%Y-%m-%d %H:%M")],
    ["洪峰窗口", f"{W0.date().isoformat()} 至 {W1_DATE.isoformat()}（申请受理口径）"],
    ["监控性质", "状态机专项：流转积压、SLA超时分级、异常边界判定、状态更新建议"],
    ["输出", "售后洪峰状态机监控报告.xlsx"],
    ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"],
], [16, 96])
sheet_table(wb, "状态机模型", f"{ENTITY} · 售后状态机模型与流转规则", ["售后类型", "状态路径（按序）", "说明"], [
    ["退货退款", "已受理→审核中→退货中→质检中→退款中→已完成", "退货签收后质检，通过则退款"],
    ["换货", "已受理→审核中→退货中→质检中→换货发货中→已完成", "质检通过后安排换货发货"],
    ["仅退款", "已受理→审核中→退款中→已完成", "无需退货物流与质检"],
    ["维修", "已受理→审核中→维修中→已完成", "寄修检测后维修完结"],
    ["终态", "已完成/已拒绝/已关闭", "终态无后续流转；已关闭=系统超时自动关闭"],
    ["合法流转", "①沿路径向下一状态；②审核中→已拒绝；③质检中→已拒绝（质检不合格，仅退货退款/换货）；④任一非终态→已关闭（超时自动关闭）；⑤新建→已受理", "其余流转（含倒流、跳状态、终态重开）判为非法"],
], [14, 60, 60])
sheet_table(wb, "口径说明", f"{ENTITY} · 监控口径", ["口径项", "规则", "说明"], [
    ["监控基准时点", "所有在途单停留时长以该时点为截止", "datetime，精确到小时"],
    ["停留时长", "当前状态停留时长=监控基准时点-进入当前状态时间", "单位小时，可为小数"],
    ["SLA小时", "按当前状态查SLA时效表", "见附件04 SLA时效标准"],
    ["超时倍数", "停留时长/SLA小时", "≤1.0正常；>1.0且≤2.0一级超时；>2.0二级超时"],
    ["异常边界", "超时未退货/质检争议/部分退款三类", "判定规则见附件04"],
    ["金额精度", "Decimal+ROUND_HALF_UP保留2位", "比率保留6位小数"],
    ["勾稽要求", "售后单总数=在途+终态；事件数=合法+非法；分项合计=合计", "所有勾稽差必须为0"],
], [16, 52, 72])
wb.save(os.path.join(ATT, "附件01_售后洪峰监控任务书与状态机规则.xlsx"))

# 附件02：售后单台账
wb = openpyxl.Workbook(); wb.remove(wb.active)
tkt_rows = [[t["id"], t["oid"], t["typ"], t["apply"], t["current"], t["state_enter"],
             t["is_term"], f2(t["due"]), f2(t["paid"]), t["qc"], t["rs"]] for t in TICKETS]
sheet_table(wb, "售后单主数据", f"{ENTITY} · 售后单主数据台账（洪峰窗口受理）",
    ["售后单号", "订单号", "售后类型", "申请时间", "当前状态", "当前状态进入时间", "是否终态", "应退金额", "已退金额", "质检结果", "退货状态"],
    tkt_rows, [12, 14, 12, 18, 14, 18, 10, 12, 12, 12, 14],
    {4: "yyyy-mm-dd hh:mm", 6: "yyyy-mm-dd hh:mm", 8: NUM2, 9: NUM2, 7: INT},
    ["是否终态：1=终态（已完成/已拒绝/已关闭），0=在途；金额单位元；质检结果/退货状态仅对退货退款与换货有值，其余为不适用。"])
sheet_table(wb, "字段口径", f"{ENTITY} · 售后单字段口径", ["字段", "说明"], [
    ["申请时间", "客户发起售后申请并进入已受理状态的时间"],
    ["当前状态", "监控基准时点该单所处状态机节点"],
    ["当前状态进入时间", "最近一次状态流转到达当前状态的时间"],
    ["应退金额", "退货退款/仅退款单的申请退款金额；换货/维修为0"],
    ["已退金额", "已实际退回金额；部分退款=0<已退<应退"],
    ["质检结果", "未质检/质检中/合格/不合格/质检争议/不适用"],
    ["退货状态", "未发起退货/退货在途/已签收入库/不适用"],
], [16, 100])
wb.save(os.path.join(ATT, "附件02_售后单台账.xlsx"))

# 附件03：状态流转事件流水
wb = openpyxl.Workbook(); wb.remove(wb.active)
ev_rows = [[e["id"], e["ticket"], e["typ"], e["seq"], e["frm"], e["to"], e["ts"], e["trig"]] for e in EVENTS]
sheet_table(wb, "流转事件明细", f"{ENTITY} · 售后状态流转事件流水（含异常记录）",
    ["事件ID", "售后单号", "售后类型", "序号", "原状态", "目标状态", "事件时间", "触发方式"],
    ev_rows, [12, 12, 12, 8, 12, 14, 18, 14],
    {7: "yyyy-mm-dd hh:mm", 4: INT},
    ["序号为该单内流转次序；原状态=新建表示受理建单；触发方式异常流转为待核验记录。"])
sheet_table(wb, "流转口径", f"{ENTITY} · 流转事件口径", ["项目", "口径"], [
    ["合法流转", "沿状态路径向下一状态；审核中→已拒绝；质检中→已拒绝（仅退货退款/换货）；任一非终态→已关闭；新建→已受理"],
    ["非法流转", "倒流、跳状态、终态重开、类型不可达状态等一律判非法"],
    ["末事件一致", "售后单当前状态应等于其序号最大事件的目标状态"],
], [16, 100])
wb.save(os.path.join(ATT, "附件03_状态流转事件流水.xlsx"))

# 附件04：SLA阈值与异常边界规则矩阵
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "SLA时效标准", f"{ENTITY} · 各状态SLA时效标准（小时）",
    ["状态", "SLA小时", "说明"],
    [[s, SLA_HOURS[s], {S_ACC: "客户申请受理时效", S_REV: "审核处理时效", S_RET: "退货回传时效", S_QC: "质检出结果时效", S_REF: "退款打款时效", S_EXC: "换货发货时效", S_REP: "维修完结时效"}[s]] for s in NON_TERM],
    [14, 10, 60], {2: INT})
sheet_table(wb, "超时分级", f"{ENTITY} · SLA超时分级规则", ["分级", "判定", "处置含义"], [
    ["正常", "停留时长/SLA小时 ≤ 1.0", "按正常流程流转"],
    ["一级超时", "1.0 < 停留时长/SLA小时 ≤ 2.0", "加急催办"],
    ["二级超时", "停留时长/SLA小时 > 2.0", "人工介入升级"],
], [14, 40, 60])
sheet_table(wb, "异常边界规则", f"{ENTITY} · 异常边界判定规则", ["边界类型", "适用类型", "判定条件", "处置方向"], [
    ["超时未退货", "退货退款/换货", "当前状态=退货中 且 停留时长>120小时（退货中SLA）", "退货超时催办，评估超时关闭"],
    ["质检争议", "退货退款/换货", "质检结果=质检争议", "质检争议专项复核"],
    ["部分退款", "退货退款/仅退款", "应退>0 且 0<已退<应退", "部分退款补足审批"],
], [14, 16, 60, 40])
sheet_table(wb, "状态更新建议规则", f"{ENTITY} · 状态更新建议判定规则（互斥，按优先级）", ["优先级", "建议动作", "触发条件", "责任岗位", "时限"], [
    [1, "退货超时催办", "命中边界=超时未退货", "售后客服专员+物流专员", "48小时内并评估超时关闭"],
    [2, "质检争议复核", "命中边界=质检争议", "质检主管", "24小时内"],
    [3, "部分退款补足", "命中边界=部分退款", "财务退款专员", "48小时内"],
    [4, "人工介入升级", "无边界 且 SLA分级=二级超时", "售后主管", "12小时内"],
    [5, "加急催办", "无边界 且 SLA分级=一级超时", "售后客服专员", "24小时内"],
    [6, "正常流转监控", "无边界 且 SLA分级=正常", "客服运营", "下个监控周期（48小时）"],
], [8, 16, 40, 26, 40])
wb.save(os.path.join(ATT, "附件04_SLA阈值与异常边界规则矩阵.xlsx"))

# 附件05：统计与核验口径
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "统计闭合规则", f"{ENTITY} · 统计闭合与核验口径", ["校验项", "闭合关系", "精度"], [
    ["售后单覆盖", "售后单总数=在途单数+终态单数", "计数容差±0"],
    ["终态分布", "已完成+已拒绝+已关闭=终态单数", "计数容差±0"],
    ["流转事件", "事件总数=合法事件数+非法事件数", "计数容差±0"],
    ["流转一致", "末事件一致票数+不一致票数=售后单总数", "计数容差±0"],
    ["SLA分级", "正常+一级超时+二级超时=在途单数", "计数容差±0"],
    ["异常边界", "三类边界命中数合计=边界命中总数", "计数容差±0"],
    ["建议分布", "六类建议动作合计=在途单数", "计数容差±0"],
    ["金额", "逐单已退≤应退；应退/已退合计勾稽", "金额容差±0.01"],
    ["积压矩阵", "售后类型×当前状态矩阵合计=售后单总数", "计数容差±0"],
], [16, 56, 24])
sheet_table(wb, "边界判例清单", f"{ENTITY} · 需在交付物显式复核的边界判例", ["判例", "输入条件", "预期处理"], [
    ["停留时长=SLA", "停留时长/SLA=1.0", "判为正常（含本数）"],
    ["停留时长=2×SLA", "停留时长/SLA=2.0", "判为一级超时（含本数）"],
    ["退货中恰120小时", "退货中停留=120小时", "未超时，不判超时未退货"],
    ["已退=应退", "应退>0且已退=应退", "不判部分退款"],
    ["质检中→已完成", "跳过退款中直达终态", "非法流转，须捕获"],
    ["终态后再流转", "已完成/已拒绝/已关闭后出现新事件", "非法流转，须捕获"],
], [20, 44, 56])
wb.save(os.path.join(ATT, "附件05_统计与核验口径.xlsx"))

# 合法流转表（先算行数，再定底稿行位）
TR_ROWS = []
for typ in TYPES:
    path = PATHS[typ]
    TR_ROWS.append((typ, "新建", S_ACC))
    for a, b in zip(path, path[1:]):
        TR_ROWS.append((typ, a, b))
    TR_ROWS.append((typ, S_REV, T_REJ))
    if S_QC in path:
        TR_ROWS.append((typ, S_QC, T_REJ))
    for s in path[:-1]:
        TR_ROWS.append((typ, s, T_CLS))
N_TR = len(TR_ROWS)
assert N_TR == 42, N_TR

# ================= deliverable =================
N_TKT = len(TICKETS)
N_EVT = len(EVENTS)
N_FLY = len(INFLIGHT)
SN = "'监控说明'"
# 监控说明行位
TKT_HDR_ROW = 16
TKT_D0 = TKT_HDR_ROW + 1                     # 17
EVT_NOTE_ROW = TKT_D0 + N_TKT + 2             # 事件快照标题行
EVT_HDR_ROW = EVT_NOTE_ROW + 1
EVT_D0 = EVT_HDR_ROW + 1
SLA_NOTE_ROW = EVT_D0 + N_EVT + 2
SLA_HDR_ROW = SLA_NOTE_ROW + 1
SLA_D0 = SLA_HDR_ROW + 1                      # 7行 SLA
TR_NOTE_ROW = SLA_D0 + len(NON_TERM) + 2
TR_HDR_ROW = TR_NOTE_ROW + 1
TR_D0 = TR_HDR_ROW + 1
ACT_NOTE_ROW = TR_D0 + N_TR + 2
ACT_HDR_ROW = ACT_NOTE_ROW + 1
ACT_D0 = ACT_HDR_ROW + 1
# 快照列区间（监控说明）
SN_T_ID = f"{SN}!$A${TKT_D0}:$A${TKT_D0 + N_TKT - 1}"
SN_T_TYPE = f"{SN}!$C${TKT_D0}:$C${TKT_D0 + N_TKT - 1}"
SN_T_STATE = f"{SN}!$E${TKT_D0}:$E${TKT_D0 + N_TKT - 1}"
SN_T_TERM = f"{SN}!$G${TKT_D0}:$G${TKT_D0 + N_TKT - 1}"
SN_T_DUE = f"{SN}!$H${TKT_D0}:$H${TKT_D0 + N_TKT - 1}"
SN_T_PAID = f"{SN}!$I${TKT_D0}:$I${TKT_D0 + N_TKT - 1}"
SN_T_QC = f"{SN}!$J${TKT_D0}:$J${TKT_D0 + N_TKT - 1}"
SN_T_RS = f"{SN}!$K${TKT_D0}:$K${TKT_D0 + N_TKT - 1}"
SN_E_ID = f"{SN}!$A${EVT_D0}:$A${EVT_D0 + N_EVT - 1}"
SN_E_TKT = f"{SN}!$B${EVT_D0}:$B${EVT_D0 + N_EVT - 1}"
SN_E_TYPE = f"{SN}!$C${EVT_D0}:$C${EVT_D0 + N_EVT - 1}"
SN_E_SEQ = f"{SN}!$D${EVT_D0}:$D${EVT_D0 + N_EVT - 1}"
SN_E_FRM = f"{SN}!$E${EVT_D0}:$E${EVT_D0 + N_EVT - 1}"
SN_E_TO = f"{SN}!$F${EVT_D0}:$F${EVT_D0 + N_EVT - 1}"
SN_SLA = f"{SN}!$A${SLA_D0}:$B${SLA_D0 + len(NON_TERM) - 1}"
SN_TR = f"{SN}!$A${TR_D0}:$C${TR_D0 + N_TR - 1}"
SN_ACT = f"{SN}!$A${ACT_D0}:$C${ACT_D0 + 5}"

G = "'监控结论总览'"
SLA_SHEET = "'SLA超时分级'"
BND_SHEET = "'异常边界判定'"
EVT_SHEET = "'流转事件核验'"
# 流转事件核验 Part2（逐票末事件一致性）行位：事件数据4..3+N_EVT，间隔2行后标题
PC2 = 4 + N_EVT + 2                 # Part2 标题行
CONS_D0 = PC2 + 3                   # Part2 数据首行
CONS_D1 = PC2 + 2 + N_TKT           # Part2 数据末行
CONS_COL = "D"                      # 末事件一致性列

# ---------- 监控说明（快照底稿） ----------
wb = openpyxl.Workbook(); wb.remove(wb.active)
ws = wb.create_sheet("监控说明")
ws.cell(1, 1, f"{ENTITY} · 监控计算底稿快照").font = TF
ws.merge_cells("A1:L1")
ws.cell(3, 1, "本表为复算公式唯一数据源：售后单快照（行17起）、状态流转事件快照、SLA时效表、"
              "合法流转表、状态更新建议动作表。快照取自附件02/03/04，口径见附件01。")
ws.merge_cells("A3:L3"); ws.row_dimensions[3].height = 30
th = ["售后单号", "订单号", "售后类型", "申请时间", "当前状态", "当前状态进入时间", "是否终态",
      "应退金额", "已退金额", "质检结果", "退货状态"]
for j, h in enumerate(th, 1):
    put(ws, TKT_HDR_ROW, j, h, bold=True, fill=HDR)
ws.row_dimensions[TKT_HDR_ROW].height = 30
for i, t in enumerate(TICKETS):
    r = TKT_D0 + i
    vals = [t["id"], t["oid"], t["typ"], t["apply"], t["current"], t["state_enter"], t["is_term"],
            f2(t["due"]), f2(t["paid"]), t["qc"], t["rs"]]
    fmts = {4: "yyyy-mm-dd hh:mm", 6: "yyyy-mm-dd hh:mm", 8: NUM2, 9: NUM2, 7: INT}
    for j, v in enumerate(vals, 1):
        put(ws, r, j, v, fmt=fmts.get(j))
ws.cell(EVT_NOTE_ROW, 1, "状态流转事件快照（含异常流转记录；合法性以合法流转表核验）").font = HF
for j, h in enumerate(["事件ID", "售后单号", "售后类型", "序号", "原状态", "目标状态", "事件时间", "触发方式"], 1):
    put(ws, EVT_HDR_ROW, j, h, bold=True, fill=HDR)
ws.row_dimensions[EVT_HDR_ROW].height = 30
for i, e in enumerate(EVENTS):
    r = EVT_D0 + i
    vals = [e["id"], e["ticket"], e["typ"], e["seq"], e["frm"], e["to"], e["ts"], e["trig"]]
    fmts = {4: INT, 7: "yyyy-mm-dd hh:mm"}
    for j, v in enumerate(vals, 1):
        put(ws, r, j, v, fmt=fmts.get(j))
ws.cell(SLA_NOTE_ROW, 1, "SLA时效标准（小时）").font = HF
for j, h in enumerate(["状态", "SLA小时"], 1):
    put(ws, SLA_HDR_ROW, j, h, bold=True, fill=HDR)
for i, s in enumerate(NON_TERM):
    r = SLA_D0 + i
    put(ws, r, 1, s); put(ws, r, 2, SLA_HOURS[s], fmt=INT)
ws.cell(TR_NOTE_ROW, 1, "合法流转表（售后类型×原状态×目标状态）").font = HF
for j, h in enumerate(["售后类型", "原状态", "目标状态"], 1):
    put(ws, TR_HDR_ROW, j, h, bold=True, fill=HDR)
for i, (a, b, c) in enumerate(TR_ROWS):
    r = TR_D0 + i
    put(ws, r, 1, a); put(ws, r, 2, b); put(ws, r, 3, c)
ws.cell(ACT_NOTE_ROW, 1, "状态更新建议动作→责任岗位/时限").font = HF
for j, h in enumerate(["建议动作", "责任岗位", "时限"], 1):
    put(ws, ACT_HDR_ROW, j, h, bold=True, fill=HDR)
ACTIONS = [
    ("退货超时催办", "售后客服专员+物流专员", "48小时内并评估超时关闭"),
    ("质检争议复核", "质检主管", "24小时内"),
    ("部分退款补足", "财务退款专员", "48小时内"),
    ("人工介入升级", "售后主管", "12小时内"),
    ("加急催办", "售后客服专员", "24小时内"),
    ("正常流转监控", "客服运营", "下个监控周期（48小时）"),
]
for i, (a, o, dln) in enumerate(ACTIONS):
    r = ACT_D0 + i
    put(ws, r, 1, a); put(ws, r, 2, o); put(ws, r, 3, dln)
autowidth(ws, [16, 14, 12, 18, 14, 18, 10, 12, 12, 12, 14, 14]); wrap_all(ws, 1)
ws.freeze_panes = "A16"
SN_SHEET = "'监控说明'"

# ---------- 监控结论总览 ----------
wb.create_sheet("监控结论总览", 0)
ov = wb["监控结论总览"]
ov.cell(1, 1, f"{ENTITY} · 售后洪峰状态机监控报告").font = TF
ov.merge_cells("A1:D1")
params = [
    (3, "监控基准时点", SNAPSHOT, "yyyy-mm-dd hh:mm"),
    (4, "洪峰窗口起", W0, "yyyy-mm-dd hh:mm"),
    (5, "洪峰窗口止", datetime(2026, 7, 27, 23, 59), "yyyy-mm-dd hh:mm"),
    (6, "SLA一级超时界", RATIO_L1, INTG),
    (7, "SLA二级超时界", RATIO_L2, INTG),
    (8, "在途单数", (f"=COUNTIF({SN_T_TERM},0)", N_FLY), INT),
    (9, "终态单数", (f"=COUNTIF({SN_T_TERM},1)", len(TERMINAL)), INT),
]
for row, label, val, fmt in params:
    put(ov, row, 1, label, bold=True)
    put(ov, row, 2, val, fmt=fmt)
for j, h in enumerate(["模块", "结果", "说明"], 1):
    put(ov, 12, j, h, bold=True, fill=HDR)
F = "'流转事件核验'"; B = "'异常边界判定'"; SL = "'SLA超时分级'"; SJ = "'状态更新建议'"; JB = "'状态积压复算'"
overview = [
    ["售后单总数", (f"=COUNTA({SN_T_ID})", N_TKT), "售后单快照全量"],
    ["在途单数", (f"=COUNTIF({SN_T_TERM},0)", N_FLY), "当前状态为非终态"],
    ["终态单数", (f"=COUNTIF({SN_T_TERM},1)", len(TERMINAL)), "已完成/已拒绝/已关闭"],
    ["已完成", (f'=COUNTIF({SN_T_STATE},"{T_DONE}")', CNT_TERM.get(T_DONE, 0)), "终态"],
    ["已拒绝", (f'=COUNTIF({SN_T_STATE},"{T_REJ}")', CNT_TERM.get(T_REJ, 0)), "终态"],
    ["已关闭", (f'=COUNTIF({SN_T_STATE},"{T_CLS}")', CNT_TERM.get(T_CLS, 0)), "终态"],
    ["SLA正常", (f'=COUNTIF({SL}!$H$4:$H${3 + N_FLY},"正常")', CNT_GRADE["正常"]), "在途单分级"],
    ["SLA一级超时", (f'=COUNTIF({SL}!$H$4:$H${3 + N_FLY},"一级超时")', CNT_GRADE["一级超时"]), "在途单分级"],
    ["SLA二级超时", (f'=COUNTIF({SL}!$H$4:$H${3 + N_FLY},"二级超时")', CNT_GRADE["二级超时"]), "在途单分级"],
    ["超时未退货", (f'=COUNTIF({B}!$I$4:$I${3 + N_FLY},1)', CNT_BOUNDARY["超时未退货"]), "异常边界"],
    ["质检争议", (f'=COUNTIF({B}!$J$4:$J${3 + N_FLY},1)', CNT_BOUNDARY["质检争议"]), "异常边界"],
    ["部分退款", (f'=COUNTIF({B}!$K$4:$K${3 + N_FLY},1)', CNT_BOUNDARY["部分退款"]), "异常边界"],
    ["命中任一边界", (f'=COUNTIF({B}!$L$4:$L${3 + N_FLY},1)', sum(1 for t in INFLIGHT if t["boundary"])), "边界合计"],
    ["流转事件总数", (f"=COUNTA({SN_E_ID})", N_EVT), "事件快照全量"],
    ["非法流转事件", (f'=COUNTIF({F}!$I$4:$I${3 + N_EVT},"非法")', len(DIRTY_EVENTS)), "须人工核验"],
    ["末事件不一致票", (f'=COUNTIF({F}!${CONS_COL}${CONS_D0}:${CONS_COL}${CONS_D1},"不一致")', len(DIRTY_EVENTS)), "当前状态与末事件目标状态不符"],
    ["积压矩阵合计", (f"={JB}!$L$8", N_TKT), "类型×状态矩阵合计"],
]
for i, row in enumerate(overview, 13):
    for j, v in enumerate(row, 1):
        fmt = INT if j == 2 else None
        put(ov, i, j, v, fmt=fmt)
autowidth(ov, [22, 16, 56]); wrap_all(ov, 1); ov.freeze_panes = "A4"

# ---------- 状态积压复算 ----------
ws = wb.create_sheet("状态积压复算")
ws.cell(1, 1, f"{ENTITY} · 售后类型×当前状态积压复算").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=12)
state_cols = NON_TERM + [T_DONE, T_REJ, T_CLS]
ph = ["售后类型"] + state_cols + ["合计", "在途", "终态"]
for j, h in enumerate(ph, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 30
for i, typ in enumerate(TYPES):
    r = 4 + i
    put(ws, r, 1, typ)
    for j, st in enumerate(state_cols):
        col = 2 + j
        put(ws, r, col, (f'=COUNTIFS({SN_T_TYPE},$A{r},{SN_T_STATE},"{st}")',
                         sum(1 for t in TICKETS if t["typ"] == typ and t["current"] == st)), fmt=INT)
    put(ws, r, 12, (f"=SUM(B{r}:K{r})", sum(1 for t in TICKETS if t["typ"] == typ)), fmt=INT, bold=True)
    put(ws, r, 13, (f'=COUNTIFS({SN_T_TYPE},$A{r},{SN_T_TERM},0)',
                    sum(1 for t in TICKETS if t["typ"] == typ and t["fly"])), fmt=INT)
    put(ws, r, 14, (f'=COUNTIFS({SN_T_TYPE},$A{r},{SN_T_TERM},1)',
                    sum(1 for t in TICKETS if t["typ"] == typ and not t["fly"])), fmt=INT)
put(ws, 8, 1, "合计", bold=True)
for j in range(2, 15):
    L = get_column_letter(j)
    put(ws, 8, j, (f"=SUM({L}4:{L}7)", sum(CNT_STATE.values()) if j == 12 else (N_FLY if j == 13 else (len(TERMINAL) if j == 14 else sum(1 for t in TICKETS if t["current"] == state_cols[j - 2])))), fmt=INT, bold=True)
put(ws, 10, 1, "校验", bold=True); ws.merge_cells("A10:F10")
for j, h in enumerate(["校验项", "公式结果", "期望值", "差异", "结果", "说明"], 1):
    put(ws, 11, j, h, bold=True, fill=HDR)
checks = [
    ("售后单总数", "=L8", N_TKT, "=L8", N_TKT, INT, "矩阵合计=售后单总数"),
    ("在途单数", "=M8", N_FLY, f"=COUNTIF({SN_T_TERM},0)", N_FLY, INT, "在途列合计"),
    ("终态单数", "=N8", len(TERMINAL), f"=COUNTIF({SN_T_TERM},1)", len(TERMINAL), INT, "终态列合计"),
    ("类型覆盖", "=COUNTA(A4:A7)", 4, "=4", 4, INT, "四类售后全覆盖"),
]
for row, (name, lf, lv, rf, rv, fmt, note) in enumerate(checks, 12):
    put(ws, row, 1, name); put(ws, row, 2, (lf, lv), fmt=fmt); put(ws, row, 3, (rf, rv), fmt=fmt)
    put(ws, row, 4, (f"=ROUND(B{row}-C{row},2)", 0), fmt=NUM2)
    put(ws, row, 5, (f'=IF(ABS(D{row})<0.005,"通过","失败")', "通过")); put(ws, row, 6, note)
autowidth(ws, [12] + [10] * 13 + [60]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ---------- SLA超时分级（在途单，行序=INFLIGHT） ----------
ws = wb.create_sheet("SLA超时分级")
ws.cell(1, 1, f"{ENTITY} · 在途售后单SLA超时分级（{N_FLY}单）").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=10)
sh = ["售后单号", "售后类型", "当前状态", "状态进入时间", "停留时长h", "SLA小时", "超时倍数", "SLA分级", "应退金额", "已退金额"]
for j, h in enumerate(sh, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 30
SNAP_REF = f"{G}!$B$3"
for i, t in enumerate(INFLIGHT):
    r = 4 + i
    vals = [
        t["id"], t["typ"], t["current"], t["state_enter"],
        (f"=({SNAP_REF}-$D{r})*24", round(t["dwell_h"], 2)),
        (f"=VLOOKUP($C{r},{SN_SLA},2,FALSE)", t["sla_h"]),
        (f"=IF(F{r}=0,0,ROUND(E{r}/F{r},6))", r6(t["ratio"])),
        (f'=IF(G{r}<={G}!$B$6,"正常",IF(G{r}<={G}!$B$7,"一级超时","二级超时"))', t["grade_calc"]),
        f2(t["due"]), f2(t["paid"]),
    ]
    fmts = {4: "yyyy-mm-dd hh:mm", 5: NUM2, 6: INT, 7: INTG, 8: INTG, 9: NUM2, 10: NUM2}
    for j, v in enumerate(vals, 1):
        put(ws, r, j, v, fmt=fmts.get(j))
put(ws, 4 + N_FLY, 1, "分级汇总", bold=True); ws.merge_cells(start_row=4 + N_FLY, start_column=1, end_row=4 + N_FLY, end_column=5)
for k, g in enumerate(["正常", "一级超时", "二级超时"]):
    r = 5 + N_FLY + k
    put(ws, r, 1, g)
    put(ws, r, 2, (f'=COUNTIF($H$4:$H${3 + N_FLY},"{g}")', CNT_GRADE[g]), fmt=INT)
put(ws, 9 + N_FLY, 1, "停留时长合计h", bold=True)
put(ws, 9 + N_FLY, 2, (f"=SUM(E4:E{3 + N_FLY})", round(sum(t['dwell_h'] for t in INFLIGHT), 2)), fmt=NUM2)
put(ws, 10 + N_FLY, 1, "最长停留h", bold=True)
put(ws, 10 + N_FLY, 2, (f"=MAX(E4:E{3 + N_FLY})", round(max(t['dwell_h'] for t in INFLIGHT), 2)), fmt=NUM2)
autowidth(ws, [12, 12, 12, 18, 12, 10, 12, 12, 12, 12]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ---------- 异常边界判定（在途单，行序=INFLIGHT） ----------
ws = wb.create_sheet("异常边界判定")
ws.cell(1, 1, f"{ENTITY} · 在途售后单异常边界判定（{N_FLY}单）").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=14)
bh = ["售后单号", "售后类型", "当前状态", "停留时长h", "SLA小时", "应退金额", "已退金额", "质检结果",
      "边界-超时未退货", "边界-质检争议", "边界-部分退款", "边界命中数", "首要边界", "退货状态"]
for j, h in enumerate(bh, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 30
for i, t in enumerate(INFLIGHT):
    r = 4 + i
    dwell_ref = f"{SLA_SHEET}!E{r}"
    sla_ref = f"{SLA_SHEET}!F{r}"
    # bh列位：A单号 B类型 C状态 D停留 E SLA F应退 G已退 H质检 I超时未退货 J质检争议 K部分退款 L命中数 M首要边界 N退货状态
    vals = [
        t["id"], t["typ"], t["current"],
        (f"={dwell_ref}", round(t["dwell_h"], 2)),
        (f"={sla_ref}", t["sla_h"]),
        f2(t["due"]), f2(t["paid"]), t["qc"],
        (f'=IF(AND(OR(B{r}="{TYPES[0]}",B{r}="{TYPES[1]}"),C{r}="{S_RET}",D{r}>E{r}),1,0)', 1 if "超时未退货" in t["boundary"] else 0),
        (f'=IF(AND(OR(B{r}="{TYPES[0]}",B{r}="{TYPES[1]}"),H{r}="质检争议"),1,0)', 1 if "质检争议" in t["boundary"] else 0),
        (f'=IF(AND(OR(B{r}="{TYPES[0]}",B{r}="{TYPES[2]}"),F{r}>0,G{r}>0,G{r}<F{r}),1,0)', 1 if "部分退款" in t["boundary"] else 0),
        (f"=I{r}+J{r}+K{r}", len(t["boundary"])),
        (f'=IF(I{r}=1,"超时未退货",IF(J{r}=1,"质检争议",IF(K{r}=1,"部分退款","无")))', t["boundary_primary"]),
        t["rs"],
    ]
    fmts = {4: NUM2, 5: INT, 6: NUM2, 7: NUM2, 9: INT, 10: INT, 11: INT, 12: INT}
    for j, v in enumerate(vals, 1):
        put(ws, r, j, v, fmt=fmts.get(j))
put(ws, 4 + N_FLY, 1, "边界命中汇总", bold=True); ws.merge_cells(start_row=4 + N_FLY, start_column=1, end_row=4 + N_FLY, end_column=4)
for k, (name, colL) in enumerate([("超时未退货", "I"), ("质检争议", "J"), ("部分退款", "K")]):
    r = 5 + N_FLY + k
    put(ws, r, 1, name)
    put(ws, r, 2, (f'=COUNTIF(${colL}$4:${colL}${3 + N_FLY},1)', CNT_BOUNDARY[{"超时未退货": "超时未退货", "质检争议": "质检争议", "部分退款": "部分退款"}[name]]), fmt=INT)
put(ws, 9 + N_FLY, 1, "命中任一边界", bold=True)
put(ws, 9 + N_FLY, 2, (f'=COUNTIF($L$4:$L${3 + N_FLY},1)', sum(1 for t in INFLIGHT if t["boundary"])), fmt=INT)
put(ws, 10 + N_FLY, 1, "无边界", bold=True)
put(ws, 10 + N_FLY, 2, (f'=COUNTIF($L$4:$L${3 + N_FLY},0)', sum(1 for t in INFLIGHT if not t["boundary"])), fmt=INT)
autowidth(ws, [12, 12, 12, 12, 10, 12, 12, 12, 14, 12, 12, 12, 14, 14]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ---------- 流转事件核验 ----------
ws = wb.create_sheet("流转事件核验")
ws.cell(1, 1, f"{ENTITY} · 状态流转事件合法性核验（{N_EVT}条）").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
eh = ["事件ID", "售后单号", "售后类型", "序号", "原状态", "目标状态", "事件时间", "触发方式", "合法性"]
for j, h in enumerate(eh, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 30
for i, e in enumerate(EVENTS):
    r = 4 + i
    legal = "合法" if not e.get("dirty") else "非法"
    vals = [e["id"], e["ticket"], e["typ"], e["seq"], e["frm"], e["to"], e["ts"], e["trig"],
            (f'=IF(COUNTIFS({SN}!$A${TR_D0}:$A${TR_D0 + N_TR - 1},C{r},'
             f'{SN}!$B${TR_D0}:$B${TR_D0 + N_TR - 1},E{r},'
             f'{SN}!$C${TR_D0}:$C${TR_D0 + N_TR - 1},F{r})>0,"合法","非法")', legal)]
    fmts = {4: INT, 7: "yyyy-mm-dd hh:mm"}
    for j, v in enumerate(vals, 1):
        put(ws, r, j, v, fmt=fmts.get(j))
# Part2: 逐票末事件一致性
pc = PC2
ws.cell(pc, 1, "逐票末事件一致性核验").font = HF
ws.merge_cells(start_row=pc, start_column=1, end_row=pc, end_column=6)
ph2 = ["售后单号", "当前状态", "事件总数", "末事件一致性", "核验结果", "说明"]
for j, h in enumerate(ph2, 1):
    put(ws, pc + 2, j, h, bold=True, fill=HDR)
for i, t in enumerate(TICKETS):
    r = CONS_D0 + i
    n_ev = len(t["visited"]) + (1 if "dirty" in t["special"] else 0)
    consistent = "dirty" not in t["special"]   # 末事件(序号最大)目标状态=当前状态
    vals = [
        t["id"], t["current"],
        (f"=COUNTIF({SN_E_TKT},A{r})", n_ev),
        (f'=IF(COUNTIFS({SN_E_TKT},A{r},{SN_E_SEQ},C{r},{SN_E_TO},B{r})>0,"一致","不一致")', "一致" if consistent else "不一致"),
        (f'=IF(D{r}="一致","通过","失败")', "通过" if consistent else "失败"),
        "末事件目标状态=当前状态" if consistent else "存在非法流转或状态未更新",
    ]
    fmts = {3: INT}
    for j, v in enumerate(vals, 1):
        put(ws, r, j, v, fmt=fmts.get(j))
# 汇总
sr = pc + 3 + N_TKT + 1
put(ws, sr, 1, "核验汇总", bold=True); ws.merge_cells(start_row=sr, start_column=1, end_row=sr, end_column=5)
for j, h in enumerate(["项目", "公式结果", "期望值", "说明", ""], 1):
    put(ws, sr + 1, j, h, bold=True, fill=HDR)
srows = [
    ("事件总数", f"=COUNTA({SN_E_ID})", N_EVT, "事件快照全量"),
    ("合法事件数", f'=COUNTIF(I4:I{3 + N_EVT},"合法")', len(LEGAL_EVENTS), "合法流转表命中"),
    ("非法事件数", f'=COUNTIF(I4:I{3 + N_EVT},"非法")', len(DIRTY_EVENTS), "须人工核验"),
    ("一致票数", f'=COUNTIF(D{CONS_D0}:D{CONS_D1},"一致")', N_TKT - len(DIRTY_EVENTS), "末事件目标状态=当前状态"),
    ("不一致票数", f'=COUNTIF(D{CONS_D0}:D{CONS_D1},"不一致")', len(DIRTY_EVENTS), "流转异常票"),
]
for k, (name, fml, exp, note) in enumerate(srows):
    r = sr + 2 + k
    put(ws, r, 1, name); put(ws, r, 2, (fml, exp), fmt=INT); put(ws, r, 3, exp, fmt=INT); put(ws, r, 4, note)
autowidth(ws, [12, 12, 12, 8, 12, 14, 18, 14, 12, 60]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ---------- 状态更新建议 ----------
ws = wb.create_sheet("状态更新建议")
ws.cell(1, 1, f"{ENTITY} · 在途售后单状态更新建议（{N_FLY}单）").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
jh = ["售后单号", "售后类型", "当前状态", "SLA分级", "首要边界", "建议动作", "责任岗位", "处理时限"]
for j, h in enumerate(jh, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 30
for i, t in enumerate(INFLIGHT):
    r = 4 + i
    grade_ref = f"{SLA_SHEET}!H{r}"
    bnd_ref = f"{BND_SHEET}!M{r}"
    action_f = (f'=IF({bnd_ref}="超时未退货","退货超时催办",'
                f'IF({bnd_ref}="质检争议","质检争议复核",'
                f'IF({bnd_ref}="部分退款","部分退款补足",'
                f'IF({grade_ref}="二级超时","人工介入升级",'
                f'IF({grade_ref}="一级超时","加急催办","正常流转监控")))))')
    vals = [
        t["id"], t["typ"], t["current"],
        (f"={grade_ref}", t["grade_calc"]),
        (f"={bnd_ref}", t["boundary_primary"]),
        (action_f, t["action"]),
        (f"=VLOOKUP(F{r},{SN_ACT},2,FALSE)", next(o for a, o, d in ACTIONS if a == t["action"])),
        (f"=VLOOKUP(F{r},{SN_ACT},3,FALSE)", next(d for a, o, d in ACTIONS if a == t["action"])),
    ]
    fmts = {}
    for j, v in enumerate(vals, 1):
        put(ws, r, j, v, fmt=fmts.get(j))
put(ws, 4 + N_FLY, 1, "建议动作分布", bold=True); ws.merge_cells(start_row=4 + N_FLY, start_column=1, end_row=4 + N_FLY, end_column=3)
for k, a in enumerate(["退货超时催办", "质检争议复核", "部分退款补足", "人工介入升级", "加急催办", "正常流转监控"]):
    r = 5 + N_FLY + k
    put(ws, r, 1, a)
    put(ws, r, 2, (f'=COUNTIF($F$4:$F${3 + N_FLY},"{a}")', CNT_ACTION[a]), fmt=INT)
put(ws, 11 + N_FLY, 1, "建议合计", bold=True)
put(ws, 11 + N_FLY, 2, (f"=SUM(B{5 + N_FLY}:B{10 + N_FLY})", N_FLY), fmt=INT)
autowidth(ws, [12, 12, 12, 12, 14, 16, 30, 40]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ---------- 统计与核验 ----------
ws = wb.create_sheet("统计与核验")
ws.cell(1, 1, f"{ENTITY} · 统计闭合与核验说明").font = TF
ws.merge_cells("A1:D1")
for j, h in enumerate(["核验项", "公式结果", "期望值", "说明"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
stats_rows = [
    ("售后单总数", (f"=COUNTA({SN_T_ID})", N_TKT), "售后单快照全量"),
    ("在途单数", (f"=COUNTIF({SN_T_TERM},0)", N_FLY), "非终态"),
    ("终态单数", (f"=COUNTIF({SN_T_TERM},1)", len(TERMINAL)), "已完成+已拒绝+已关闭"),
    ("流转事件总数", (f"=COUNTA({SN_E_ID})", N_EVT), "事件快照全量"),
    ("合法事件数", (f'=COUNTIF({F}!I4:I{3 + N_EVT},"合法")', len(LEGAL_EVENTS)), "合法流转表命中"),
    ("非法事件数", (f'=COUNTIF({F}!I4:I{3 + N_EVT},"非法")', len(DIRTY_EVENTS)), "异常流转记录"),
    ("末事件一致票", (f'=COUNTIF({F}!D{CONS_D0}:D{CONS_D1},"一致")', N_TKT - len(DIRTY_EVENTS)), "当前状态=末事件目标状态"),
    ("末事件不一致票", (f'=COUNTIF({F}!D{CONS_D0}:D{CONS_D1},"不一致")', len(DIRTY_EVENTS)), "流转异常票"),
    ("SLA正常", (f'=COUNTIF({SL}!H4:H{3 + N_FLY},"正常")', CNT_GRADE["正常"]), "在途分级"),
    ("SLA一级超时", (f'=COUNTIF({SL}!H4:H{3 + N_FLY},"一级超时")', CNT_GRADE["一级超时"]), "在途分级"),
    ("SLA二级超时", (f'=COUNTIF({SL}!H4:H{3 + N_FLY},"二级超时")', CNT_GRADE["二级超时"]), "在途分级"),
    ("超时未退货", (f'=COUNTIF({B}!I4:I{3 + N_FLY},1)', CNT_BOUNDARY["超时未退货"]), "异常边界"),
    ("质检争议", (f'=COUNTIF({B}!J4:J{3 + N_FLY},1)', CNT_BOUNDARY["质检争议"]), "异常边界"),
    ("部分退款", (f'=COUNTIF({B}!K4:K{3 + N_FLY},1)', CNT_BOUNDARY["部分退款"]), "异常边界"),
    ("积压矩阵合计", ("='状态积压复算'!$L$8", N_TKT), "类型×状态矩阵"),
    ("应退金额合计", (f"=SUM({SN_T_DUE})", float(total_due)), "退货退款/仅退款申请额"),
    ("已退金额合计", (f"=SUM({SN_T_PAID})", float(total_paid)), "实际已退"),
]
for i, (name, (fml, exp), note) in enumerate(stats_rows, 4):
    put(ws, i, 1, name); put(ws, i, 2, (fml, exp))
    fmt = NUM2 if "金额" in name else INT
    ws.cell(i, 2).number_format = fmt
    put(ws, i, 3, exp, fmt=fmt); put(ws, i, 4, note)
notes_txt = [
    "勾稽要求：售后单总数=在途+终态；事件总数=合法+非法；末事件一致+不一致=售后单总数；SLA三级合计=在途单数；积压矩阵合计=售后单总数。",
    "异常边界三类互斥判定：超时未退货（退货中>120h）、质检争议（质检结果=质检争议）、部分退款（0<已退<应退）；命中任一即列入专项处置。",
    "SLA分级：停留时长/SLA≤1.0正常、>1.0且≤2.0一级超时、>2.0二级超时；停留时长=监控基准时点-当前状态进入时间。",
    "状态更新建议按优先级互斥判定：异常边界>二级超时>一级超时>正常；终态单不更新。",
    "本报告基准时点2026-07-27 12:00，覆盖618大促售后洪峰窗口（2026-06-22至2026-07-27）受理的全部售后单；双11洪峰沿用同一口径。",
]
for k, n in enumerate(notes_txt, 4 + len(stats_rows) + 2):
    ws.cell(k, 1, n).font = NF; ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=4)
autowidth(ws, [22, 16, 16, 60]); wrap_all(ws, 1); ws.freeze_panes = "A4"

err = validate_formula_semantics(wb)
print("formula_semantics_max_error=", err)
nf = count_formulas(wb)
formula_cached = 0
out = os.path.join(DEL, "售后洪峰状态机监控报告.xlsx")
save_cached(wb, out)
print("saved", out)

# ---------- 回读校验：缓存公式数 ----------
ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
with zipfile.ZipFile(out) as z:
    for fn in z.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root = ET.fromstring(z.read(fn))
            for c in root.iter(f"{{{ns}}}c"):
                if c.find(f"{{{ns}}}f") is not None:
                    assert c.find(f"{{{ns}}}v") is not None, (fn, c.attrib)
                    formula_cached += 1
assert formula_cached == nf, (formula_cached, nf)

# ---------- stats.json ----------
TODAY = date.today().isoformat()
stats = {
    "tid": TID, "entity": ENTITY, "company": COMPANY,
    "snapshot": SNAPSHOT.isoformat(), "window_start": W0.isoformat(), "window_end": W1_DATE.isoformat(),
    "tickets_total": N_TKT, "inflight": N_FLY, "terminal": len(TERMINAL),
    "events_total": N_EVT, "legal_events": len(LEGAL_EVENTS), "dirty_events": len(DIRTY_EVENTS),
    "by_type": {k: CNT_TYPE[k] for k in TYPES},
    "by_state": {s: CNT_STATE[s] for s in NON_TERM + [T_DONE, T_REJ, T_CLS]},
    "terminal_states": {k: CNT_TERM[k] for k in [T_DONE, T_REJ, T_CLS]},
    "sla_grades": {k: CNT_GRADE[k] for k in ["正常", "一级超时", "二级超时"]},
    "boundary_counts": {k: CNT_BOUNDARY[k] for k in ["超时未退货", "质检争议", "部分退款"]},
    "boundary_primary": {k: CNT_BOUNDARY_PRIMARY[k] for k in ["超时未退货", "质检争议", "部分退款", "无"]},
    "any_boundary": sum(1 for t in INFLIGHT if t["boundary"]),
    "actions": {k: CNT_ACTION[k] for k in ["退货超时催办", "质检争议复核", "部分退款补足", "人工介入升级", "加急催办", "正常流转监控"]},
    "total_due": float(total_due), "total_paid": float(total_paid), "partial_refund_count": partial_cnt,
    "apply_min": min(t["apply"] for t in TICKETS).isoformat(),
    "apply_max": max(t["apply"] for t in TICKETS).isoformat(),
    "dwell_max_h": max(t["dwell_h"] for t in INFLIGHT),
    "dwell_mean_h": sum(t["dwell_h"] for t in INFLIGHT) / N_FLY,
    "ratio_max": max(t["ratio"] for t in INFLIGHT),
    "per_ticket": [{"id": t["id"], "type": t["typ"], "current": t["current"], "fly": t["fly"],
                    "apply": t["apply"].isoformat(), "state_enter": t["state_enter"].isoformat(),
                    "due": float(t["due"]), "paid": float(t["paid"]), "qc": t["qc"], "rs": t["rs"],
                    "dwell_h": t["dwell_h"], "ratio": t["ratio"], "grade": t["grade_calc"],
                    "boundary": t["boundary"], "action": t["action"]} for t in TICKETS],
    "formula_count": nf, "formula_cached_count": formula_cached,
    "formula_semantics_max_error": err,
    "deliverable": "售后洪峰状态机监控报告.xlsx",
    "deliverable_sheets": wb.sheetnames,
    "attachments": [
        "附件01_售后洪峰监控任务书与状态机规则.xlsx",
        "附件02_售后单台账.xlsx",
        "附件03_状态流转事件流水.xlsx",
        "附件04_SLA阈值与异常边界规则矩阵.xlsx",
        "附件05_统计与核验口径.xlsx",
    ],
}
with open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8") as fo:
    json.dump(stats, fo, ensure_ascii=False, indent=1)

# ================= spec.json / TASK.md / docs =================
skill_desc = "退换货与退款工作流是「售后服务」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖退换货受理、审核、退货物流、质检、退款执行与状态流转的全链路售后管理。"
roles = "售后客服专员、退换货处理专员、客服运营、财务退款专员、跨境电商运营"
ability_options = "售后状态机建模 ||| 事件触发流转匹配 ||| SLA时效核算 ||| 终态与异常边界判定 ||| 状态更新结果结构化输出"

prompt = f"""你是棉朵BloomBaby售后运营专员。棉朵BloomBaby 2026年618大促售后洪峰期间，退货退款/换货/仅退款/维修四类售后单在「已受理→审核中→退货中→质检中→退款中/换货发货中/维修中→已完成」状态机上出现流转积压。需在监控基准时点{SNAPSHOT.strftime('%Y-%m-%d %H:%M')}对洪峰窗口（{W0.date().isoformat()}至{W1_DATE.isoformat()}）受理的全部售后单做状态机专项监控，输出《售后洪峰状态机监控报告.xlsx》，供售后例会、积压处置与状态更新使用。

现提供：附件01监控任务书与状态机规则（状态路径、合法流转、口径与勾稽）；附件02售后单台账（{N_TKT}张售后单主数据：类型、申请时间、当前状态、状态进入时间、应退/已退金额、质检结果、退货状态）；附件03状态流转事件流水（{N_EVT}条流转事件，含异常记录）；附件04 SLA阈值与异常边界规则矩阵（各状态SLA小时、超时分级、三类异常边界、状态更新建议规则）；附件05统计与核验口径（闭合关系与边界判例）。

请完成：①按附件01/04建立售后状态机模型与口径，明确四类售后单的状态路径、合法流转（含审核拒绝/质检不合格拒绝/超时自动关闭/新建受理）与终态定义；②核算状态流转积压：按售后类型×当前状态输出积压矩阵并闭合到{N_TKT}张；③对{N_FLY}张在途单做SLA时效核算：停留时长=基准时点-当前状态进入时间，超时倍数=停留时长÷SLA小时，按≤1.0正常、>1.0且≤2.0一级超时、>2.0二级超时分级；④判定异常边界：超时未退货（退货退款/换货在退货中且停留>120小时）、质检争议（质检结果=质检争议）、部分退款（应退>0且0<已退<应退）；⑤核验{N_EVT}条流转事件合法性并逐票核对末事件目标状态与当前状态一致性；⑥按「异常边界>二级超时>一级超时>正常」优先级输出{N_FLY}张在途单的状态更新建议（建议动作、责任岗位、时限）；⑦全部计数、金额与比率勾稽闭合，差异为0。

注意：本题只做售后状态机监控与状态更新建议，不执行实际退款/关单/流转操作，不评价客服个人绩效。金额用Decimal与ROUND_HALF_UP保留2位；比率保留6位小数；COUNTIFS/SUMIFS须逐项复算；附件中的台账与事件流水不得直接当作已核验结论。"""

golden = f"""《售后洪峰状态机监控报告》目标结论
（棉朵BloomBaby · 618大促售后洪峰 · 监控基准时点{SNAPSHOT.strftime('%Y-%m-%d %H:%M')}）

一、总体结论
洪峰窗口（{W0.date().isoformat()}至{W1_DATE.isoformat()}）共受理售后单{N_TKT}张，其中在途{N_FLY}张、终态{len(TERMINAL)}张（已完成{CNT_TERM.get(T_DONE,0)}、已拒绝{CNT_TERM.get(T_REJ,0)}、已关闭{CNT_TERM.get(T_CLS,0)}）。在途单SLA分级：正常{CNT_GRADE['正常']}张、一级超时{CNT_GRADE['一级超时']}张、二级超时{CNT_GRADE['二级超时']}张。异常边界命中：超时未退货{CNT_BOUNDARY['超时未退货']}张、质检争议{CNT_BOUNDARY['质检争议']}张、部分退款{CNT_BOUNDARY['部分退款']}张，命中任一边界{sum(1 for t in INFLIGHT if t['boundary'])}张。状态流转事件{N_EVT}条中合法{len(LEGAL_EVENTS)}条、非法{len(DIRTY_EVENTS)}条；末事件不一致票{len(DIRTY_EVENTS)}张。

二、状态机模型与积压
四类售后单路径：退货退款=已受理→审核中→退货中→质检中→退款中→已完成；换货=已受理→审核中→退货中→质检中→换货发货中→已完成；仅退款=已受理→审核中→退款中→已完成；维修=已受理→审核中→维修中→已完成。合法流转含路径顺推、审核中→已拒绝、质检中→已拒绝（仅退货退款/换货）、任一非终态→已关闭、新建→已受理。积压矩阵合计{N_TKT}张闭合。

三、SLA时效核算与超时分级
在途单停留时长=基准时点-当前状态进入时间，超时倍数=停留时长÷SLA小时。最长停留{max(t['dwell_h'] for t in INFLIGHT):.2f}小时，最高超时倍数{max(t['ratio'] for t in INFLIGHT):.6f}。二级超时{CNT_GRADE['二级超时']}张集中在受理/审核/退货等前端环节，提示洪峰涌入后前端处理能力不足。

四、异常边界判定
超时未退货{CNT_BOUNDARY['超时未退货']}张：退货退款/换货滞留退货中超120小时未回传；质检争议{CNT_BOUNDARY['质检争议']}张：质检结果=质检争议待复核；部分退款{CNT_BOUNDARY['部分退款']}张：应退{float(sum((t['due'] for t in INFLIGHT if '部分退款' in t['boundary']), D('0'))):.2f}元仅退部分待补足。

五、流转事件核验
{N_EVT}条事件中{len(DIRTY_EVENTS)}条非法：倒流、类型不可达状态、终态重开等；对应{len(DIRTY_EVENTS)}张票末事件目标状态与当前状态不一致，须人工核验修正。

六、状态更新建议
按「异常边界>二级超时>一级超时>正常」优先级输出{N_FLY}张在途单建议：{ '、'.join(f'{k}{v}' for k,v in CNT_ACTION.items() if v) }。责任岗位与时限逐单明确，终态{len(TERMINAL)}张无需更新。

七、勾稽
售后单{N_TKT}=在途{N_FLY}+终态{len(TERMINAL)}；事件{N_EVT}=合法{len(LEGAL_EVENTS)}+非法{len(DIRTY_EVENTS)}；末事件一致{N_TKT - len(DIRTY_EVENTS)}+不一致{len(DIRTY_EVENTS)}={N_TKT}；SLA三级合计={N_FLY}；积压矩阵合计={N_TKT}；应退合计{float(total_due):.2f}元、已退合计{float(total_paid):.2f}元，逐单已退≤应退，勾稽差0。"""

rubrics = [
    ["售后状态机模型与口径建立完整正确", f"四类售后单路径、合法流转（路径顺推/审核拒绝/质检不合格拒绝/超时关闭/新建受理）、终态定义完整；{N_TKT}张售后单按类型×当前状态积压矩阵闭合", "状态机是本题唯一口径，路径与流转规则错一即全盘失真", "附件01状态机模型、附件04规则矩阵、交付物状态积压复算", f"四类路径与{N_TR}条合法流转完整；矩阵合计{N_TKT}张；容差±0", "允许调整列顺序与说明措辞，但路径、流转规则与终态定义必须可追溯", "漏掉质检不合格拒绝或超时关闭流转、把仅退款/维修塞进退货质检路径——状态机建模失败"],
    ["状态流转积压核算正确", f"售后类型×当前状态积压矩阵全部正确，合计{N_TKT}张；在途{N_FLY}张、终态{len(TERMINAL)}张（已完成{CNT_TERM.get(T_DONE,0)}/已拒绝{CNT_TERM.get(T_REJ,0)}/已关闭{CNT_TERM.get(T_CLS,0)}）", "积压矩阵定位洪峰卡点，是后续SLA与建议的分母基础", "附件02售后单台账、交付物状态积压复算", f"矩阵合计{N_TKT}；在途{N_FLY}/终态{len(TERMINAL)}；容差±0", "允许矩阵行列转置或合并展示，但每格计数与合计必须一致", "只按类型汇总不拆状态、终态与在途混算、矩阵合计≠{N_TKT}——积压核算失败"],
    ["SLA时效核算与超时分级正确", f"{N_FLY}张在途单停留时长、SLA小时、超时倍数、分级全部正确：正常{CNT_GRADE['正常']}、一级超时{CNT_GRADE['一级超时']}、二级超时{CNT_GRADE['二级超时']}；停留=基准时点-状态进入时间", "停留时长与超时倍数是分级唯一依据，时点或分母错一即错级", "附件04 SLA时效标准、交付物SLA超时分级", f"停留时长=基准时点-进入时间；超时倍数=停留÷SLA；三级计数{CNT_GRADE['正常']}/{CNT_GRADE['一级超时']}/{CNT_GRADE['二级超时']}；容差±0", "允许停留时长显示小时或分钟，但超时倍数与分级边界（1.0/2.0含本数）必须一致", "用申请时间代替状态进入时间、SLA查错状态、超时界含混——SLA核算失败"],
    ["异常边界判定正确", f"三类边界全部正确：超时未退货{CNT_BOUNDARY['超时未退货']}（退货中>120h）、质检争议{CNT_BOUNDARY['质检争议']}、部分退款{CNT_BOUNDARY['部分退款']}（0<已退<应退）；互斥且不漏判", "异常边界是洪峰专项的核心判定，涉及资金与争议，漏判即风险", "附件04异常边界规则、附件02台账、交付物异常边界判定", f"三类计数{CNT_BOUNDARY['超时未退货']}/{CNT_BOUNDARY['质检争议']}/{CNT_BOUNDARY['部分退款']}；容差±0", "允许边界命名同义替换，但三类判定条件与适用类型必须一致", "把质检中当质检争议、已退=应退误判部分退款、退货中≤120h误判超时未退货——边界判定失败"],
    ["事件触发流转匹配与末事件一致性正确", f"{N_EVT}条流转事件合法性核验正确：合法{len(LEGAL_EVENTS)}、非法{len(DIRTY_EVENTS)}；{len(DIRTY_EVENTS)}条非法含倒流/类型不可达/终态重开；{N_TKT}票末事件目标状态与当前状态一致性核验：一致{N_TKT - len(DIRTY_EVENTS)}、不一致{len(DIRTY_EVENTS)}；终态{len(TERMINAL)}张正确识别且不参与SLA分级", "事件流转匹配是状态机可信度底线，非法流转与末事件不一致必须显式捕获而非放过", "附件03事件流水、附件02台账、交付物流转事件核验", f"合法{len(LEGAL_EVENTS)}/非法{len(DIRTY_EVENTS)}；一致{N_TKT - len(DIRTY_EVENTS)}/不一致{len(DIRTY_EVENTS)}；容差±0", "允许合法性/一致性判定列命名不同，但每条事件与每票必须给出结论", "漏判非法流转、把新建→已受理当非法、末事件不一致票当一致、或终态票纳入SLA分级——流转匹配失败"],
    ["状态更新建议结构化输出正确", f"{N_FLY}张在途单建议动作全部正确，按边界>二级>一级>正常优先级互斥；分布：{ '、'.join(f'{k}{v}' for k,v in CNT_ACTION.items() if v) }；每条含责任岗位与时限", "建议是监控闭环输出端，须把判定结论转化为可执行动作并落实责任时限", "附件04建议规则、交付物状态更新建议", f"六类建议计数合计{N_FLY}；容差±0；责任岗位与时限不得为空", "允许建议措辞差异，但触发优先级、责任岗位与时限须与规则矩阵对应", "建议与判定脱节（如二级超时给正常流转）、漏掉边界专项动作、责任时限为空——建议输出失败"],
    ["数据勾稽与闭合正确", f"全部计数、金额与比率勾稽闭合：{N_TKT}=在途{N_FLY}+终态{len(TERMINAL)}；事件{N_EVT}=合法{len(LEGAL_EVENTS)}+非法{len(DIRTY_EVENTS)}；末事件一致{N_TKT - len(DIRTY_EVENTS)}+不一致{len(DIRTY_EVENTS)}={N_TKT}；SLA三级合计={N_FLY}；积压矩阵合计={N_TKT}；逐单已退≤应退", "勾稽闭合是结果可信度底线，分项合计与总计不符即证据链断裂", "附件05统计口径、交付物统计与核验/各表校验区", "全部计数容差±0；金额勾稽差=0.00元", "允许校验区位置不同，但每项闭合关系必须有公式或可复算路径", "分项合计与总计不符、在途与终态混算、事件合法非法合计≠{N_EVT}——数据勾稽失败"],
    ["金额与比率精度正确", "金额Decimal计算并ROUND_HALF_UP保留2位小数；停留时长、超时倍数、占比保留6位小数；无浮点尾差与单位错配（元/小时/倍）", "金额与比率精度全程一致是可审计复算前提，2dp金额与6dp比率是本题口径", "附件01口径说明、交付物各表数值格式", "金额容差±0.01元；比率容差±0.000001", "允许显示格式差异（千分位/百分号），但底层精度与舍入规则必须一致", "金额留多位小数、比率不足6位或把超时倍数当百分比——精度失败"],
    ["交付物完整性与可追溯", f"交付物8表完整、公式真实且附件不泄漏结果：监控结论总览/状态积压复算/SLA超时分级/异常边界判定/流转事件核验/状态更新建议/监控说明/统计与核验8表齐全；关键结论有公式联动，源数据快照可独立复算；5份附件不含监控结论数字", "交付物是售后例会与积压处置执行依据，公式与快照缺一即不可复核", "附件01~05、deliverables/售后洪峰状态机监控报告.xlsx", "8表齐全容差±0；核心结论须可由附件独立复算", "允许工作表命名与列序调整，但八大模块功能与数据追溯链不得缺失", "附件直接给出结论数字、交付物无公式全为硬编码、或缺监控说明快照——交付物完整性失败"],
    ["售后洪峰治理洞察与处置建议（加分项）", f"提出至少1条基于实算结果的治理洞察，如：二级超时{CNT_GRADE['二级超时']}张集中在{'、'.join(f'{k}{v}' for k,v in sorted(CNT_STATE.items(), key=lambda kv:-kv[1])[:3])}等前端环节，建议洪峰期增设受理/审核临时产能或预警前置；或{len(DIRTY_EVENTS)}条非法流转暴露事件流水质量问题，建议上线流转合法性前置校验", "治理洞察把监控结果转化为机制改进，体现从状态监控到售后治理的闭环思维", "stats.json per_ticket实算结果、交付物状态更新建议", "洞察须引用实算数值且与判定结果一致", "允许洞察方向不同，但数值引用必须可由附件复算且逻辑成立", "给出无数据支撑的泛泛建议——加分项不成立"],
]

spec = {
    "tid": TID, "s2": "退换货与退款工作流", "s3": "更新售后处理状态", "industry": "零售电商", "meta_hit": True,
    "skill_desc": skill_desc, "roles": roles, "ability_options": ability_options, "ability_pick": [0, 1, 2, 3, 4],
    "qualification": "8年电商售后运营与退换货退款管理经验，主导过618/双11大促售后洪峰的状态机监控与积压处置；熟悉售后状态机建模（退货退款/换货/仅退款/维修路径与合法流转）、事件触发流转匹配、SLA时效核算与超时分级、终态与异常边界（超时未退货/质检争议/部分退款）判定、状态更新结果结构化输出；能够把售后单台账、状态流转事件流水与规则矩阵转化为可审计、可复算的洪峰监控报告。",
    "prompt": prompt,
    "attach_list": "附件01_售后洪峰监控任务书与状态机规则.xlsx；附件02_售后单台账.xlsx；附件03_状态流转事件流水.xlsx；附件04_SLA阈值与异常边界规则矩阵.xlsx；附件05_统计与核验口径.xlsx（5份）",
    "long_attach1": "本题需要5份附件，因为售后洪峰状态机监控不是单表统计。附件01固化状态机模型、合法流转、口径与勾稽规则；附件02提供" + str(N_TKT) + "张售后单主数据支撑类型×状态积压与金额口径；附件03提供" + str(N_EVT) + "条状态流转事件支撑流转合法性与末事件一致性核验；附件04提供SLA时效、超时分级、三类异常边界与状态更新建议规则；附件05提供统计闭合与边界判例核对口径。缺任一附件，积压矩阵、SLA分级、边界判定、流转核验或建议输出均不能唯一复算。",
    "steps": [
        "锁定状态机与口径：按附件01/04建立四类售后单状态路径、合法流转（顺推/审核拒绝/质检不合格拒绝/超时关闭/新建受理）、终态定义与监控基准时点。",
        "核算状态流转积压：按附件02的" + str(N_TKT) + "张售后单输出售后类型×当前状态积压矩阵，闭合在途" + str(N_FLY) + "张、终态" + str(len(TERMINAL)) + "张。",
        "SLA时效核算与超时分级：对" + str(N_FLY) + "张在途单计算停留时长=基准时点-状态进入时间、超时倍数=停留÷SLA小时，按≤1.0正常、>1.0且≤2.0一级超时、>2.0二级超时分级。",
        "异常边界判定：判定超时未退货（退货中>120h）、质检争议、部分退款（0<已退<应退）三类边界，互斥且不漏判。",
        "事件触发流转匹配：核验" + str(N_EVT) + "条流转事件对合法流转表的命中，识别非法流转；逐票核对末事件目标状态与当前状态一致性。",
        "状态更新结果结构化输出：按异常边界>二级超时>一级超时>正常优先级输出" + str(N_FLY) + "张在途单建议动作、责任岗位与时限；复核全部计数、金额与比率勾稽差为0。",
    ],
    "golden": golden,
    "deliverable": "售后洪峰状态机监控报告.xlsx（deliverables/，8个工作表：监控结论总览/状态积压复算/SLA超时分级/异常边界判定/流转事件核验/状态更新建议/监控说明/统计与核验，真实公式含OOXML缓存）",
    "long_attach2": "交付物含8张工作表：监控结论总览给出基准时点、分级界与各模块汇总；状态积压复算保留售后类型×当前状态全矩阵与合计；SLA超时分级保留" + str(N_FLY) + "张在途单的停留时长、SLA、超时倍数与分级；异常边界判定保留三类边界逐单标记与首要边界；流转事件核验保留" + str(N_EVT) + "条事件合法性与" + str(N_TKT) + "票末事件一致性；状态更新建议输出" + str(N_FLY) + "条建议动作、责任岗位与时限；监控说明保存售后单/事件/规则三类底稿快照供公式唯一引用；统计与核验说明闭合关系。该底稿是售后例会与积压处置的执行依据，压缩会丢失证据链。",
    "rubrics": rubrics,
    "online": False, "difficulty": "high", "position": "售后运营专员",
}
json.dump(spec, open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

ability_text = ability_options.replace("|||", "\\|\\|\\|") + " [5/5]"
task_md = f'''---
title: 更新售后处理状态 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 更新售后处理状态 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 退换货与退款工作流 |
| 三级Skill | 更新售后处理状态 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 618大促售后洪峰状态机专项监控。{N_TKT}张售后单（退货退款/换货/仅退款/维修）在监控基准时点{SNAPSHOT.strftime('%Y-%m-%d %H:%M')}的状态流转积压、SLA超时分级、异常边界（超时未退货/质检争议/部分退款）判定与状态更新建议输出。与同波T1常态状态机区隔：本题聚焦洪峰积压与超时分级。

## 边界判例

- 超时分级：停留/SLA≤1.0正常、>1.0且≤2.0一级超时、>2.0二级超时（1.0/2.0含本数）。
- 超时未退货：退货退款/换货当前状态=退货中且停留>120小时。
- 质检争议：退货退款/换货质检结果=质检争议。
- 部分退款：退货退款/仅退款应退>0且0<已退<应退（已退=应退不判）。
- 流转合法：路径顺推/审核拒绝/质检不合格拒绝/任一非终态→已关闭/新建→已受理；倒流、跳状态、终态重开判非法。

## meta 说明

`skill_desc`、`roles` 逐字采用权威 brief 的 P1 组「更新售后处理状态」契约（与T1共享meta）；`ability_options` 写剥掉旧 `[5/6]` 后缀的5项原文，`ability_pick=[0,1,2,3,4]`，构建器自动合成 `[5/5]`。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 售后单：{N_TKT}张=在途{N_FLY}+终态{len(TERMINAL)}（已完成{CNT_TERM.get(T_DONE,0)}/已拒绝{CNT_TERM.get(T_REJ,0)}/已关闭{CNT_TERM.get(T_CLS,0)}）。
- 类型分布：{ '、'.join(f'{k}{v}' for k,v in CNT_TYPE.items()) }。
- SLA分级：正常{CNT_GRADE['正常']}、一级超时{CNT_GRADE['一级超时']}、二级超时{CNT_GRADE['二级超时']}。
- 异常边界：超时未退货{CNT_BOUNDARY['超时未退货']}、质检争议{CNT_BOUNDARY['质检争议']}、部分退款{CNT_BOUNDARY['部分退款']}，命中任一{sum(1 for t in INFLIGHT if t['boundary'])}。
- 流转事件：{N_EVT}条=合法{len(LEGAL_EVENTS)}+非法{len(DIRTY_EVENTS)}；末事件不一致{len(DIRTY_EVENTS)}票。
- 建议动作：{ '、'.join(f'{k}{v}' for k,v in CNT_ACTION.items() if v) }。
- 金额：应退合计{float(total_due):.2f}元、已退合计{float(total_paid):.2f}元、部分退款{partial_cnt}张。
- 交付物：{len(wb.sheetnames)}个工作表，公式{nf}个，OOXML缓存{formula_cached}个，回读零误差；公式语义独立复算最大误差{err}。

## 产物清单

- `attachments/`（5）：附件01_售后洪峰监控任务书与状态机规则.xlsx、附件02_售后单台账.xlsx、附件03_状态流转事件流水.xlsx、附件04_SLA阈值与异常边界规则矩阵.xlsx、附件05_统计与核验口径.xlsx
- `deliverables/`（1）：售后洪峰状态机监控报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 更新售后处理状态 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 更新售后处理状态

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 退换货与退款工作流 |
| 三级Skill | 更新售后处理状态 |
| 场景 | 618大促售后洪峰状态机专项：流转积压、SLA超时分级、异常边界判定、状态更新建议 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：售后状态机建模、事件触发流转匹配、SLA时效核算、终态与异常边界判定、状态更新结果结构化输出。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 监控基准时点：{SNAPSHOT.strftime('%Y-%m-%d %H:%M')}；洪峰窗口：{W0.date().isoformat()}至{W1_DATE.isoformat()}。
- 四类售后单：退货退款/换货（含退货中+质检中）、仅退款（受理→审核→退款）、维修（受理→审核→维修）。
- SLA：受理12h/审核24h/退货120h/质检48h/退款72h/换货发货72h/维修168h；超时倍数≤1.0正常、≤2.0一级、>2.0二级。
- 异常边界：超时未退货（退货中>120h）、质检争议、部分退款（0<已退<应退）。
- 流转合法：路径顺推/审核拒绝/质检不合格拒绝/任一非终态→已关闭/新建→已受理；{len(DIRTY_EVENTS)}条脏事件须捕获。
- 建议优先级：异常边界>二级超时>一级超时>正常；终态不更新。
- 本题只做状态机监控与状态更新建议，不执行实际退款/关单/流转操作。

## 与同波题目的实质区隔

本题是组内「更新售后处理状态」P1，与T1 `7709037487876280127`共享meta但场景区隔：T1为常规售后状态机更新（退货退款/换货/维修三类常态流转），本题为618/双11大促售后洪峰专项——聚焦状态流转积压监控、SLA超时分级、异常边界（超时未退货/质检争议/部分退款）判定与状态更新建议。meta的skill_desc/roles/ability_options逐字采用brief内联契约。

## 关键数字（stats.json实算）

- 售后单：{N_TKT}张=在途{N_FLY}+终态{len(TERMINAL)}；类型分布{dict(CNT_TYPE)}。
- SLA分级：正常{CNT_GRADE['正常']}、一级超时{CNT_GRADE['一级超时']}、二级超时{CNT_GRADE['二级超时']}。
- 异常边界：超时未退货{CNT_BOUNDARY['超时未退货']}、质检争议{CNT_BOUNDARY['质检争议']}、部分退款{CNT_BOUNDARY['部分退款']}。
- 流转事件：{N_EVT}条=合法{len(LEGAL_EVENTS)}+非法{len(DIRTY_EVENTS)}；末事件不一致{len(DIRTY_EVENTS)}票。
- 建议动作：{dict(CNT_ACTION)}。
- 金额：应退{float(total_due):.2f}元、已退{float(total_paid):.2f}元、部分退款{partial_cnt}张。
- 公式：{nf}个；OOXML缓存{formula_cached}个；缓存回读误差0；公式语义独立复算最大误差{err}。

## 产物清单

- attachments/：附件01_售后洪峰监控任务书与状态机规则.xlsx、附件02_售后单台账.xlsx、附件03_状态流转事件流水.xlsx、附件04_SLA阈值与异常边界规则矩阵.xlsx、附件05_统计与核验口径.xlsx
- deliverables/：售后洪峰状态机监控报告.xlsx（{len(wb.sheetnames)}表）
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

# ---------- 品牌红线扫描 ----------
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
print("brand_scan_hits=", brand_hits)
print("DONE")
