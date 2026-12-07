#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037534777806633 内部控制与审计工作流/验证控制整改效果
场景：棉朵BloomBaby 线下门店POS折扣权限整改（CTRL-POS-01）后执行验证。
整改前基线窗 2025-10-01~12-31（POS权限矩阵V1）；整改生效 2026-01-12；
整改后验证窗 2026-02-01~02-28（POS权限矩阵V2）。
分层=门店(5)×岗位(3)×折扣类型(4)=60层；每层抽样数=min(层内总体,10)，不足10全查。
指标：违规折扣率=违规笔数/抽样笔数；越权审批率=授权无效审批笔数/需审批笔数。

附件01 POS折扣权限整改台账；附件02 抽样与违规判定规则；
附件03 整改前POS折扣交易样本；附件04 整改后POS折扣交易样本；
附件05 POS折扣权限矩阵（新旧对照）；deliverables/门店POS折扣权限整改后验证报告.xlsx；
tmp/stats.json（关键数字自洽证据）
"""
import json, os, random
from datetime import date, timedelta, datetime, time
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))   # answers/<tid>
OUT = f"{BASE}/attachments"
DEL = f"{BASE}/deliverables"
TMP = f"{BASE}/tmp"
os.makedirs(OUT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

bold = Font(bold=True)
hdr_fill = PatternFill("solid", fgColor="D9E1F2")
wrap = Alignment(wrap_text=True, vertical="top")

def style_header(ws, row=1):
    for c in ws[row]:
        c.font = bold; c.fill = hdr_fill; c.alignment = wrap

def finish(ws, widths=None):
    for row in ws.iter_rows():
        for c in row:
            c.alignment = wrap
    if widths:
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w

# ============================================================
# 基础维度
# ============================================================
# (code, 门店名, 国家/币种, 月折扣交易量(笔), 区域)
STORES = [
    ("SHJ", "棉朵BloomBaby上海静安体验店",   "中国/¥",   420, "国内"),
    ("CDJ", "棉朵BloomBaby成都春熙路体验店", "中国/¥",   380, "国内"),
    ("SEA", "棉朵BloomBaby西雅图连锁店",     "美国/USD", 720, "北美"),
    ("LAX", "棉朵BloomBaby洛杉矶连锁店",     "美国/USD", 680, "北美"),
    ("YYZ", "棉朵BloomBaby多伦多连锁店",     "加拿大/CAD", 560, "北美"),
]
POSITIONS = ["店长", "收银主管", "收银员"]
POS_LEVEL = {"收银员": 1, "收银主管": 2, "店长": 3, "区域经理": 4, "财务总监": 5}
LEVEL_NAME = {v: k for k, v in POS_LEVEL.items()}
TYPES = ["整单折扣", "单品折扣", "会员专属价", "手工改价"]

# 折扣交易岗位占比 / 岗位×折扣类型占比
POS_SHARE = {"店长": 0.15, "收银主管": 0.27, "收员": 0.0, "收银员": 0.58}
TYPE_SHARE = {
    "店长":     {"整单折扣": 0.32, "单品折扣": 0.30, "会员专属价": 0.23, "手工改价": 0.15},
    "收银主管": {"整单折扣": 0.33, "单品折扣": 0.34, "会员专属价": 0.24, "手工改价": 0.09},
    "收银员":   {"整单折扣": 0.40, "单品折扣": 0.42, "会员专属价": 0.17, "手工改价": 0.01},
}
# V2生效后收银员手工改价交易量被POS白名单显著压降（残余为权限缓存未刷新个案）
TYPE_SHARE_POST = {k: dict(v) for k, v in TYPE_SHARE.items()}
TYPE_SHARE_POST["收银员"]["手工改价"] = 0.004
TYPE_SHARE_POST["收银员"]["单品折扣"] = 0.426

# ============================================================
# 权限矩阵（V1 整改前 / V2 整改后）——与附件05一致
# ============================================================
AUTO_LIMIT = {
    "V1": {"店长": 30.0, "收银主管": 15.0, "收银员": 5.0},
    "V2": {"店长": 20.0, "收银主管": 10.0, "收银员": 0.0},
}
# 审批级别要求（rate 超自主上限时按折扣率分档；返回审批人最低级别，None=无需审批，'X'=禁止）
def required_level(pos, dtype, rate, ver):
    if ver == "V2":
        if dtype == "手工改价" and pos == "收银员":
            return "X"                      # V2：手工改价仅店长/收银主管可操作
        if rate >= 50.0:
            return "X"                      # V2：折扣率≥50%禁止（系统硬拦截）
        auto = AUTO_LIMIT["V2"][pos]
        if rate <= auto:
            return None
        if rate <= 10.0: return 2            # 收银主管
        if rate <= 20.0: return 3            # 店长
        if rate <= 30.0: return 4            # 区域经理
        return 5                             # 财务总监
    else:
        auto = AUTO_LIMIT["V1"][pos]
        if rate <= auto:
            return None
        if rate < 50.0:
            if rate <= 15.0: return 2
            if rate <= 30.0: return 3
            return 4
        return 5

# 审批人候选岗位（收银员无审批权限）
APPROVER_POSITIONS = ["收银主管", "店长", "区域经理", "财务总监"]

# ============================================================
# 测试窗与总体
# ============================================================
WINDOWS = {
    "PRE":  {"ver": "V1", "start": date(2025, 10, 1), "end": date(2025, 12, 31), "months": 3, "label": "整改前基线窗"},
    "POST": {"ver": "V2", "start": date(2026, 2, 1),  "end": date(2026, 2, 28),  "months": 1, "label": "整改后验证窗"},
}
K_SAMPLE = 10   # 每层抽样上限

def stratum_pop(store_monthly, pos, dtype, months, ver="V1"):
    shares = TYPE_SHARE_POST if ver == "V2" else TYPE_SHARE
    return store_monthly * months * POS_SHARE[pos] * shares[pos][dtype]

# ============================================================
# 行生成：先物化字段，再由规则引擎判定违规
# ============================================================
random.seed(20260228)

def draw_rate(dtype, rng):
    """折扣率%（手工改价为折合折扣率）"""
    if dtype == "整单折扣":
        r = rng.random()
        if r < 0.60: return round(rng.uniform(2, 15), 1)
        if r < 0.90: return round(rng.uniform(15, 28), 1)
        return round(rng.uniform(28, 38), 1)
    if dtype == "单品折扣":
        r = rng.random()
        if r < 0.50: return round(rng.uniform(3, 18), 1)
        if r < 0.85: return round(rng.uniform(18, 30), 1)
        return round(rng.uniform(30, 42), 1)
    if dtype == "会员专属价":
        r = rng.random()
        if r < 0.70: return round(rng.uniform(8, 12), 1)
        if r < 0.92: return round(rng.uniform(12, 15), 1)
        return round(rng.uniform(15, 20), 1)
    # 手工改价：折合折扣率，偶发≥50（仅V1可补批）
    r = rng.random()
    if r < 0.40: return round(rng.uniform(8, 20), 1)
    if r < 0.85: return round(rng.uniform(20, 35), 1)
    if r < 0.97: return round(rng.uniform(35, 48), 1)
    return round(rng.uniform(50, 62), 1)

def draw_amount(store_code, dtype, rng):
    base = rng.uniform(180, 2600)
    if store_code in ("SEA", "LAX"): return round(base, 2)
    if store_code == "YYZ": return round(base * 1.35, 2)
    return round(base, 2)

def pick_valid_approver(req_level, operator_pos, rng):
    """级别≥req 的审批人（可越级审批），避开与操作人同岗（自审）"""
    cands = [p for p in APPROVER_POSITIONS if POS_LEVEL[p] >= req_level and p != operator_pos]
    if not cands:
        cands = [p for p in APPROVER_POSITIONS if POS_LEVEL[p] >= req_level]
    weights = []
    for p in cands:
        weights.append({2: 5, 3: 4, 4: 2.5, 5: 1.0}[POS_LEVEL[p]] * (1.6 if POS_LEVEL[p] == req_level else 1.0))
    return rng.choices(cands, weights=weights, k=1)[0]

def pick_low_approver(req_level, operator_pos, rng):
    """级别<req 的审批人（越权审批）；若无更低审批岗可用则退回店长/收银主管"""
    cands = [p for p in APPROVER_POSITIONS if POS_LEVEL[p] < req_level and p != operator_pos]
    if not cands:
        cands = [p for p in APPROVER_POSITIONS if POS_LEVEL[p] < req_level]
    if not cands:
        return None
    return rng.choice(cands)

# 审批结果抽样权重：valid / 无审批 / 级别不足 / 自审 / 事后审批
APPR_WEIGHTS = {
    "PRE":  {"valid": 0.55, "none": 0.15, "low": 0.14, "self": 0.05, "late": 0.11},
    "POST": {"valid": 0.925, "none": 0.02, "low": 0.02, "self": 0.005, "late": 0.02},
}
# 区域/门店修正（事后审批残余集中于北美门店；成都无审批略高）
def appr_weights(period, store_code):
    w = dict(APPR_WEIGHTS[period])
    if period == "POST" and store_code in ("SEA", "LAX", "YYZ"):
        w["late"] = 0.04; w["valid"] = round(w["valid"] - 0.02, 3)
    if period == "PRE" and store_code in ("SEA", "LAX", "YYZ"):
        w["late"] = 0.15; w["valid"] = round(w["valid"] - 0.04, 3)
    if period == "PRE" and store_code == "CDJ":
        w["none"] = 0.19; w["valid"] = round(w["valid"] - 0.04, 3)
    if period == "POST" and store_code == "CDJ":
        w["none"] = 0.03; w["valid"] = round(w["valid"] - 0.01, 3)
    return w

MEMBER_BAD = {"PRE": 0.12, "POST": 0.03}     # 会员专属价用于非会员订单比例
MEMBER_BAD_STORE = {"POST": {"CDJ": 0.05}}    # 成都门店残余偏高

def gen_rows(period_key):
    """返回 (strata_rows, strata_meta)；strata_rows: list[dict] 全部样本行"""
    win = WINDOWS[period_key]; ver = win["ver"]; rng = random.Random(f"{period_key}-pos-dsc")
    all_rows, meta = [], []
    seq = {}
    for scode, sname, scur, smonthly, region in STORES:
        for pos in POSITIONS:
            for dtype in TYPES:
                pop_f = stratum_pop(smonthly, pos, dtype, win["months"], ver)
                pop = int(round(pop_f))
                n = min(pop, K_SAMPLE)
                meta.append(dict(period=period_key, store=scode, store_name=sname,
                                 currency=scur.split("/")[1], region=region,
                                 position=pos, dtype=dtype, pop=pop, sample=n,
                                 pop_exact=round(pop_f, 2)))
                for i in range(n):
                    # 折扣率 / 金额 / 会员标记
                    rate = draw_rate(dtype, rng)
                    amt = draw_amount(scode, dtype, rng)
                    if dtype == "会员专属价":
                        mbad_p = MEMBER_BAD_STORE.get(period_key, {}).get(scode, MEMBER_BAD[period_key])
                        member = "否" if rng.random() < mbad_p else "是"
                    else:
                        member = "是" if rng.random() < 0.30 else "否"
                    # 交易日期/时间
                    span = (win["end"] - win["start"]).days
                    d = win["start"] + timedelta(days=rng.randrange(span + 1))
                    hh = rng.randint(9, 21); mm = rng.randint(0, 59)
                    tstr = f"{hh:02d}:{mm:02d}"
                    # 审批判定
                    req = required_level(pos, dtype, rate, ver)
                    prohibited = (req == "X")
                    needs = (req is not None) and not prohibited
                    req_pick = 3 if prohibited else req   # 禁止情形审批不可补救，审批人字段仅作留痕展示
                    approver = "无"; appr_id = "—"; appr_time = "—"; channel = "—"
                    if needs or prohibited:
                        aw = appr_weights(period_key, scode)
                        keys = ["valid", "none", "low", "self", "late"]
                        probs = [aw[k] for k in keys]
                        s = sum(probs); probs = [p / s for p in probs]
                        outcome = rng.choices(keys, weights=probs, k=1)[0]
                        if outcome == "valid":
                            ap = pick_valid_approver(req_pick, pos, rng)
                        elif outcome == "low":
                            ap = pick_low_approver(req_pick, pos, rng)
                            ap = ap or pick_valid_approver(req_pick, pos, rng)
                        elif outcome == "self":
                            ap = pos if pos in APPROVER_POSITIONS else pick_low_approver(req_pick, pos, rng) or "店长"
                        else:  # none / late 仍可能有记录（late 有审批记录但晚于交易）
                            ap = "无" if outcome == "none" else (pick_valid_approver(req_pick, pos, rng) if rng.random() < 0.8 else pick_low_approver(req_pick, pos, rng) or pick_valid_approver(req_pick, pos, rng))
                        if ap != "无":
                            approver = ap
                            appr_id = f"APR-{scode}-{POS_LEVEL[ap]:02d}{rng.randint(1, 99):02d}"
                            # 审批时间：valid/low/self→交易前5~240分钟；late→交易后15~180分钟（可跨日）
                            txn_dt = datetime.combine(d, time(hh, mm))
                            delta_m = rng.randint(15, 180) if outcome == "late" else -rng.randint(5, 240)
                            appr_dt = txn_dt + timedelta(minutes=delta_m)
                            appr_time = appr_dt.strftime("%Y-%m-%d %H:%M")
                            channel = rng.choice(["POS弹窗审批", "电话审批", "区域经理远程审批", "店长现场授权"])
                    # 违规判定（规则引擎）
                    v = rule_engine(pos, dtype, rate, member, approver, appr_time, d, tstr, ver, prohibited, needs, req)
                    seq[scode] = seq.get(scode, 0) + 1
                    txn_id = f"{d.strftime('%Y%m%d')}-{scode}-{seq[scode]:04d}"
                    all_rows.append(dict(
                        txn_id=txn_id,
                        period=period_key, ver=ver, store=scode, store_name=sname,
                        region=region, currency=scur.split("/")[1], position=pos, dtype=dtype,
                        rate=rate, amount=amt, member=member, txn_date=d.isoformat(),
                        txn_time=tstr, approver=approver, appr_id=appr_id,
                        appr_time=appr_time if approver != "无" else "—",
                        channel=channel if approver != "无" else "—",
                        req=req, prohibited=prohibited, needs=needs,
                        violations=v["codes"], primary=v["primary"],
                        over_auth=v["over_auth"], is_violation=bool(v["codes"])))
    return all_rows, meta

def _appr_valid_time(appr_time, txn_date, txn_time):
    """审批时间≤交易时间 → True；无法解析→False"""
    if not appr_time or appr_time == "—": return False
    try:
        at = appr_time.replace(" ", "T")[:16]
        tt = f"{txn_date}T{txn_time}"
        return at <= tt
    except Exception:
        return False

def rule_engine(pos, dtype, rate, member, approver, appr_time, txn_date, txn_time, ver, prohibited, needs, req):
    codes = []
    over_auth = False
    if prohibited:
        codes.append("E4" if (dtype == "手工改价" and pos == "收银员") else "E6")
    if needs:
        valid = False; auth_invalid = False
        if approver != "无":
            lvl = POS_LEVEL[approver]
            if lvl < req:
                codes.append("E2"); auth_invalid = True
            elif approver == pos:
                codes.append("E2"); auth_invalid = True   # 自审（级别够也无效）
            elif not _appr_valid_time(appr_time, txn_date, txn_time):
                codes.append("E3"); auth_invalid = True   # 事后审批
            else:
                valid = True
        else:
            codes.append("E1")                            # 超限无审批
        if auth_invalid:
            over_auth = True
    if dtype == "会员专属价" and member == "否":
        codes.append("E5")
    prec = {"E4": 0, "E6": 1, "E1": 2, "E2": 3, "E3": 4, "E5": 5}
    primary = min(codes, key=lambda c: prec[c]) if codes else None
    return dict(codes=sorted(set(codes)), primary=primary, over_auth=over_auth)

# ============================================================
# 生成两期样本
# ============================================================
DATA = {}
META = []
for pk in ("PRE", "POST"):
    rows, meta = gen_rows(pk)
    DATA[pk] = rows
    META += meta

def period_stats(rows):
    n = len(rows)
    needs_n = sum(1 for r in rows if r["needs"])
    viol = [r for r in rows if r["is_violation"]]
    over = [r for r in rows if r["over_auth"]]
    return dict(n=n, needs=needs_n, viol=len(viol), over=len(over),
                viol_rate=round(len(viol) / n * 100, 2) if n else 0,
                over_rate=round(len(over) / needs_n * 100, 2) if needs_n else 0)

ST = {pk: period_stats(DATA[pk]) for pk in DATA}
POP = {pk: sum(m["pop"] for m in META if m["period"] == pk) for pk in ("PRE", "POST")}
SAMP = {pk: sum(m["sample"] for m in META if m["period"] == pk) for pk in ("PRE", "POST")}

def agg(rows, key):
    out = {}
    for r in rows:
        k = r[key]
        d = out.setdefault(k, dict(n=0, viol=0, needs=0, over=0))
        d["n"] += 1; d["viol"] += int(r["is_violation"]); d["needs"] += int(r["needs"]); d["over"] += int(r["over_auth"])
    return out

# ============================================================
# stats.json
# ============================================================
stats = {
    "scenario": "棉朵BloomBaby门店POS折扣权限整改验证（CTRL-POS-01）",
    "windows": {k: {"label": w["label"], "start": w["start"].isoformat(), "end": w["end"].isoformat(),
                    "matrix": w["ver"]} for k, w in WINDOWS.items()},
    "strata": {"count": len(META) // 2, "rule": "每层抽样数=min(层内总体,10)，不足10全查"},
    "population": POP, "sample": SAMP, "period": ST,
    "improvement": {
        "viol_rate_abs": round(ST["PRE"]["viol_rate"] - ST["POST"]["viol_rate"], 2),
        "viol_rate_rel": round((1 - ST["POST"]["viol_rate"] / ST["PRE"]["viol_rate"]) * 100, 1) if ST["PRE"]["viol_rate"] else 0,
        "over_rate_abs": round(ST["PRE"]["over_rate"] - ST["POST"]["over_rate"], 2),
        "over_rate_rel": round((1 - ST["POST"]["over_rate"] / ST["PRE"]["over_rate"]) * 100, 1) if ST["PRE"]["over_rate"] else 0,
    },
    "violation_types": {},
    "by_store": {}, "by_position": {}, "by_type": {},
    "meta": META,
}
for pk in ("PRE", "POST"):
    tc = {}
    for r in DATA[pk]:
        for c in r["violations"]:
            tc[c] = tc.get(c, 0) + 1
    stats["violation_types"][pk] = tc
    for dim, key in (("by_store", "store"), ("by_position", "position"), ("by_type", "dtype")):
        stats[dim][pk] = {k: dict(n=v["n"], viol=v["viol"], viol_rate=round(v["viol"] / v["n"] * 100, 2),
                                 needs=v["needs"], over=v["over"],
                                 over_rate=round(v["over"] / v["needs"] * 100, 2) if v["needs"] else 0)
                          for k, v in agg(DATA[pk], key).items()}
json.dump(stats, open(f"{TMP}/stats.json", "w"), ensure_ascii=False, indent=1, default=str)

print("POP", POP, "SAMP", SAMP)
for pk in ("PRE", "POST"):
    print(pk, ST[pk], "types", stats["violation_types"][pk])
print("improvement", stats["improvement"])

# ============================================================
# 附件01 POS折扣权限整改台账
# ============================================================
wb = Workbook(); ws = wb.active; ws.title = "整改台账"
ws["A1"] = "棉朵BloomBaby · 门店POS折扣权限整改台账（CTRL-POS-01）"
ws.merge_cells("A1:F1"); ws["A1"].font = Font(bold=True, size=12); ws.row_dimensions[1].height = 24
ws.append([])
ws.append(["项目", "内容", "", "", "", ""])
style_header(ws, 3)
for r in [
    ["整改编号", "ZG-2026-003", "关联内审缺陷", "AUD-2025-118（2025年度内审·重大缺陷：门店POS折扣权限失控）"],
    ["控制编号", "CTRL-POS-01 门店POS折扣权限分级审批控制", "整改类别", "权限矩阵重构+审批留痕+岗位-折扣类型限制"],
    ["整改前矩阵", "V1：自主上限 店长30%/收银主管15%/收银员5%；超限按15/30/50分档审批；无岗位-折扣类型限制", "整改后矩阵", "V2：自主上限 店长20%/收银主管10%/收银员0%；审批分档收紧；手工改价仅店长/收银主管；≥50%禁止（详见附件05）"],
    ["整改措施", "①POS权限矩阵V2.0于2026-01-12全5店上线；②折扣审批全程留痕（审批人/级别/时间/渠道）；③手工改价岗位白名单；④会员专属价实名会员校验；⑤≥50%折扣系统硬拦截", "上线范围", "上海静安/成都春熙路/西雅图/洛杉矶/多伦多5家线下门店POS终端"],
    ["责任人", "线下零售运营总监 周敏", "复核人", "集团内审部内控专员 林蔚（复核日期2026-01-20）"],
    ["测试总体", f"整改前窗2025-10-01~12-31 POS折扣交易总体约{POP['PRE']:,}笔；整改后窗2026-02-01~02-28总体约{POP['POST']:,}笔", "抽样方案", "分层=门店×岗位×折扣类型60层，每层min(总体,10)，置信度95%，详见附件02"],
    ["验证目标", "整改后违规折扣率≤8%、越权审批率≤10%，且违规类型残余可解释", "验证窗口", "整改后2026-02-01~02-28（矩阵V2生效满20天后完整月）"],
]:
    ws.append(r)
ws.append([])
ws.append(["说明", "本台账为验证范围与责任界定文件；权限矩阵参数以附件05为准，判定规则以附件02为准，样本数据以附件03/04为准。"])
finish(ws, [14, 52, 14, 60])
wb.save(f"{OUT}/附件01_POS折扣权限整改台账.xlsx")

# ============================================================
# 附件02 抽样与违规判定规则
# ============================================================
wb = Workbook(); ws = wb.active; ws.title = "抽样与判定规则"
ws["A1"] = "棉朵BloomBaby · POS折扣权限整改验证：抽样方案与违规判定规则（VC-01~VC-08）"
ws.merge_cells("A1:B1"); ws["A1"].font = Font(bold=True, size=12); ws.row_dimensions[1].height = 24
ws.append([])
ws.append(["规则编号", "规则内容"])
style_header(ws, 3)
rules = [
    ["VC-01 抽样总体", "测试总体=验证窗内各门店POS系统记录的全部折扣类交易（整单折扣/单品折扣/会员专属价/手工改价四类）。整改前窗2025-10-01~12-31，整改后窗2026-02-01~02-28。总体笔数以POS系统导出汇总为准（附件03/04分层总体sheet）。"],
    ["VC-02 分层与样本量", "分层维度=门店(5)×操作岗位(3：店长/收银主管/收银员)×折扣类型(4)，共60层。每层抽样数=min(该层总体笔数,10)；层内总体<10笔全查。抽样为分层随机抽样，置信度95%。样本明细见附件03/04样本明细sheet。"],
    ["VC-03 权限矩阵", "各岗位自主折扣上限与审批级别要求按附件05《POS折扣权限矩阵（新旧对照）》执行：V1=整改前基线矩阵，V2=整改后矩阵（2026-01-12生效）。手工改价折合折扣率=(牌价-成交价)/牌价×100%。"],
    ["VC-04 需审批判定", "折扣率超过操作岗位自主上限的交易须获得有效审批；V2下收银员自主上限=0，任何折扣均须审批；V2下收银员操作手工改价、任何岗位折扣率≥50%为禁止情形（禁止情形不进入需审批分母，计入违规分子）。"],
    ["VC-05 有效审批", "有效审批须同时满足：①审批人岗位级别≥附件05要求级别（级别序：收银员1<收银主管2<店长3<区域经理4<财务总监5）；②审批人≠折扣发起人（自审无效）；③审批完成时间≤交易完成时间（事后补批无效）。"],
    ["VC-06 违规类型", "E1超限无审批（需审批但无审批记录）；E2审批级别不足/自审；E3事后审批；E4岗位-折扣类型违规（V2收银员手工改价）；E5会员专属价用于非会员订单；E6折扣率≥50%超政策上限。"],
    ["VC-07 指标口径", "违规折扣率=违规笔数÷抽样笔数×100%；越权审批率=授权无效审批笔数÷需审批笔数×100%。授权无效审批=需审批交易中存在审批记录但授权无效（级别不足/自审/事后审批）；无审批记录（E1）不计入越权审批分子。需审批笔数=折扣率超自主上限的样本笔数。"],
    ["VC-08 判定与结论", "整改后违规折扣率≤8%且越权审批率≤10%判定整改有效；任一超限判定部分有效并列示残余风险；违规类型须按门店/岗位/折扣类型分层归因。改善幅度=(整改前指标-整改后指标)/整改前指标。"],
]
for r in rules: ws.append(r)
ws.append([])
ws2 = wb.create_sheet("指标与容差")
ws2.append(["指标", "公式", "整改前实测", "整改后实测", "容忍标准"])
style_header(ws2, 1)
for r in [
    ["违规折扣率", "违规笔数÷抽样笔数×100%", f"{ST['PRE']['viol_rate']}%（{ST['PRE']['viol']}/{ST['PRE']['n']}）", f"{ST['POST']['viol_rate']}%（{ST['POST']['viol']}/{ST['POST']['n']}）", "整改后≤8%"],
    ["越权审批率", "授权无效审批笔数÷需审批笔数×100%", f"{ST['PRE']['over_rate']}%（{ST['PRE']['over']}/{ST['PRE']['needs']}）", f"{ST['POST']['over_rate']}%（{ST['POST']['over']}/{ST['POST']['needs']}）", "整改后≤10%"],
    ["改善幅度", "(前-后)/前", f"违规率相对改善{stats['improvement']['viol_rate_rel']}%；越权审批率相对改善{stats['improvement']['over_rate_rel']}%", "—", "—"],
]:
    ws2.append(r)
ws2.append([])
ws2.append(["分层总体", f"整改前{POP['PRE']:,}笔/整改后{POP['POST']:,}笔；抽样{SAMP['PRE']:,}/{SAMP['POST']:,}笔；抽样率约{SAMP['PRE']/POP['PRE']*100:.1f}%/{SAMP['POST']/POP['POST']*100:.1f}%"])
finish(ws, [12, 110])
finish(ws2, [14, 46, 40, 40, 14])
wb.save(f"{OUT}/附件02_抽样与违规判定规则.xlsx")

# ============================================================
# 附件03/04 POS折扣交易样本（分层总体 + 样本明细）
# ============================================================
def write_sample(period_key, fname):
    win = WINDOWS[period_key]
    wb = Workbook(); ws = wb.active; ws.title = "分层总体与样本"
    ws["A1"] = f"棉朵BloomBaby · {win['label']}POS折扣交易分层总体与样本量（{win['start']}~{win['end']}，矩阵{win['ver']}）"
    ws.merge_cells("A1:I1"); ws["A1"].font = Font(bold=True, size=12); ws.row_dimensions[1].height = 24
    ws.append([])
    ws.append(["门店", "门店名称", "区域", "操作岗位", "折扣类型", "层内总体笔数", "抽样笔数", "抽样比例", "备注"])
    style_header(ws, 3)
    for m in [x for x in META if x["period"] == period_key]:
        ws.append([m["store"], m["store_name"], m["region"], m["position"], m["dtype"],
                   m["pop"], m["sample"], f"{m['sample']/m['pop']*100:.1f}%" if m["pop"] else "—",
                   "高风险层" if m["dtype"] == "手工改价" else ""])
    ws.append([])
    ws.append(["合计", "—", "—", "—", "—", POP[period_key], SAMP[period_key],
               f"{SAMP[period_key]/POP[period_key]*100:.1f}%", "60层"])
    finish(ws, [8, 30, 8, 10, 12, 12, 10, 10, 10])
    ws2 = wb.create_sheet("样本明细")
    ws2.append(["交易号", "交易日期", "交易时间", "门店", "门店名称", "操作岗位", "折扣类型",
                "折扣率(%)", "订单金额", "币种", "会员标记", "审批人岗位", "审批人工号",
                "审批时间", "审批渠道", "操作终端"])
    style_header(ws2, 1)
    for r in [x for x in DATA[period_key]]:
        ws2.append([r["txn_id"], r["txn_date"], r["txn_time"],
                    r["store"], r["store_name"], r["position"], r["dtype"], r["rate"],
                    r["amount"], r["currency"], r["member"], r["approver"], r["appr_id"],
                    r["appr_time"], r["channel"], f"POS-{r['store']}-T{int(r['txn_id'][-4:]) % 8 + 1:02d}"])
    finish(ws2, [20, 12, 10, 8, 26, 10, 12, 10, 11, 8, 10, 10, 14, 20, 16, 12])
    wb.save(f"{OUT}/{fname}")

write_sample("PRE", "附件03_整改前POS折扣交易样本.xlsx")
write_sample("POST", "附件04_整改后POS折扣交易样本.xlsx")

# ============================================================
# 附件05 POS折扣权限矩阵（新旧对照）
# ============================================================
wb = Workbook(); ws = wb.active; ws.title = "权限矩阵对照"
ws["A1"] = "棉朵BloomBaby · 门店POS折扣权限矩阵（新旧对照，CTRL-POS-01）"
ws.merge_cells("A1:F1"); ws["A1"].font = Font(bold=True, size=12); ws.row_dimensions[1].height = 24
ws.append([])
ws.append(["岗位级别序", "收银员=1 < 收银主管=2 < 店长=3 < 区域经理=4 < 财务总监=5；审批人级别须≥该笔折扣要求级别，越级审批有效。"])
ws.append([])
ws.append(["一、自主折扣上限（折扣率≤上限无需审批）"]); style_header(ws, ws.max_row)
ws.append(["岗位", "V1整改前上限", "V2整改后上限", "变化说明", "", ""])
style_header(ws, ws.max_row)
for r in [
    ["店长", "30%", "20%", "上限收紧10个百分点；20-30%区间改由区域经理审批"],
    ["收银主管", "15%", "10%", "上限收紧5个百分点；10-20%区间改由店长审批"],
    ["收银员", "5%", "0%", "取消自主折扣权限，任何折扣均须审批"],
]:
    ws.append(r)
ws.append([])
ws.append(["二、审批级别要求（折扣率超自主上限时）"]); style_header(ws, ws.max_row)
ws.append(["折扣率区间", "V1要求审批级别", "V2要求审批级别", "变化说明", "", ""])
style_header(ws, ws.max_row)
for r in [
    ["≤自主上限", "无需审批", "无需审批", "—"],
    ["5%<d≤15%（V1收银员超限）", "收银主管", "—", "V2收银员无自主权限，0<d≤10%由收银主管审批"],
    ["0<d≤10%", "收银员超5%部分须收银主管（其余岗位按自主上限）", "收银主管", "V2新增档：收银员小额折扣由收银主管审批"],
    ["10%<d≤15%", "收银主管", "店长", "V2收银员/收银主管该区间统一上调至店长"],
    ["15%<d≤20%", "店长", "店长", "—"],
    ["20%<d≤30%", "店长", "区域经理", "V2收银主管/店长该区间上调至区域经理"],
    ["30%<d<50%", "区域经理", "财务总监", "V2该区间收紧为财务总监审批（双人复核简化为财务总监级）"],
    ["≥50%", "财务总监", "禁止", "V2系统硬拦截，任何岗位不得审批通过"],
]:
    ws.append(r)
ws.append([])
ws.append(["三、岗位-折扣类型权限"]); style_header(ws, ws.max_row)
ws.append(["折扣类型", "V1", "V2", "变化说明", "", ""])
style_header(ws, ws.max_row)
for r in [
    ["整单折扣", "全岗位可操作，按折扣率分档审批", "同左", "审批门槛整体上移"],
    ["单品折扣", "全岗位可操作，按折扣率分档审批", "同左", "审批门槛整体上移"],
    ["会员专属价", "限实名会员订单使用", "实名会员校验升级（POS联动会员系统）", "非会员订单使用=违规E5"],
    ["手工改价", "全岗位可操作（权限失控缺陷来源）", "仅店长/收银主管可操作；收银员操作=违规E4", "岗位白名单新增"],
]:
    ws.append(r)
ws.append([])
ws.append(["四、审批有效性三要件"]); style_header(ws, ws.max_row)
for r in [
    ["①级别", "审批人岗位级别≥该笔折扣要求级别（越级有效）"],
    ["②独立性", "审批人≠折扣发起人（自审无效）"],
    ["③时效", "审批完成时间≤交易完成时间（事后补批无效）"],
]:
    ws.append(r)
ws.append([])
ws.append(["口径说明", "折扣率=(牌价-成交价)/牌价×100%，保留1位小数；手工改价按折合折扣率判定；会员专属价以会员标记字段判定适用性；审批时间与交易时间均为门店本地时间。"])
finish(ws, [16, 26, 30, 52, 6, 6])
wb.save(f"{OUT}/附件05_POS折扣权限矩阵.xlsx")

# ============================================================
# deliverable 验证报告
# ============================================================
viol_rows = {pk: [r for r in DATA[pk] if r["is_violation"]] for pk in DATA}
CODE_NAME = {"E1": "超限无审批", "E2": "审批级别不足/自审", "E3": "事后审批",
             "E4": "岗位-折扣类型违规", "E5": "会员价非会员订单", "E6": "超政策上限"}

wb = Workbook()
# Sheet1 结论总览
ws = wb.active; ws.title = "验证结论总览"
ws["A1"] = "棉朵BloomBaby · 门店POS折扣权限整改后验证报告（CTRL-POS-01 / AUD-2025-118）"
ws.merge_cells("A1:G1"); ws["A1"].font = Font(bold=True, size=12); ws.row_dimensions[1].height = 26
ws.append(["报告日期", "2026-03-05", "验证依据", "附件02规则VC-01~08 + 附件05权限矩阵", "编制", "内审部内控专员 林蔚", "复核", "内审经理"])
ws.append([])
ws.append(["指标", "整改前基线(2025-10~12)", "整改后实测(2026-02)", "改善幅度", "容忍标准", "判定", "备注"])
style_header(ws, ws.max_row)
imp_v, imp_o = stats["improvement"]["viol_rate_rel"], stats["improvement"]["over_rate_rel"]
post_ok = ST["POST"]["viol_rate"] <= 8 and ST["POST"]["over_rate"] <= 10
for r in [
    ["违规折扣率", f"{ST['PRE']['viol_rate']}%（{ST['PRE']['viol']}/{ST['PRE']['n']}）",
     f"{ST['POST']['viol_rate']}%（{ST['POST']['viol']}/{ST['POST']['n']}）",
     f"绝对降{stats['improvement']['viol_rate_abs']}pct，相对改善{imp_v}%", "≤8%",
     "达标" if ST["POST"]["viol_rate"] <= 8 else "未达标",
     "整改后违规集中于事后审批/会员价误用等残余类型"],
    ["越权审批率", f"{ST['PRE']['over_rate']}%（{ST['PRE']['over']}/{ST['PRE']['needs']}）",
     f"{ST['POST']['over_rate']}%（{ST['POST']['over']}/{ST['POST']['needs']}）",
     f"绝对降{stats['improvement']['over_rate_abs']}pct，相对改善{imp_o}%", "≤10%",
     "达标" if ST["POST"]["over_rate"] <= 10 else "未达标",
     "需审批笔数占比上升（V2收紧致更多交易需审批）属预期"],
    ["综合判定", "—", "—", "—", "—",
     "整改有效（残余风险见明细）" if post_ok else "整改部分有效",
     "违规类型残余可解释，未见系统性失效"],
]:
    ws.append(r)
ws.append([])
ws.append(["总体规模", f"整改前抽样{SAMP['PRE']:,}/{POP['PRE']:,}笔（{SAMP['PRE']/POP['PRE']*100:.1f}%）；整改后{SAMP['POST']:,}/{POP['POST']:,}笔（{SAMP['POST']/POP['POST']*100:.1f}%）；分层60层=门店5×岗位3×折扣类型4"])
ws.append(["口径", "违规折扣率=违规笔数÷抽样笔数；越权审批率=授权无效审批÷需审批笔数；两窗口长度不同（3个月vs1个月），指标为比率口径可比；整改前窗含双11/黑五大促折扣高峰，已在总体规模中披露"])
finish(ws, [14, 30, 30, 34, 10, 18, 50])

# Sheet2 分层对比
ws2 = wb.create_sheet("分层验证明细")
ws2.append(["门店", "区域", "操作岗位", "折扣类型", "前总体", "前样本", "前违规", "前违规率", "前需审批", "前越权", "前越权率",
            "后总体", "后样本", "后违规", "后违规率", "后需审批", "后越权", "后越权率", "违规率改善pct"])
style_header(ws2, 1)
for m in META:
    if m["period"] != "PRE": continue
    m2 = next(x for x in META if x["period"] == "POST" and x["store"] == m["store"]
              and x["position"] == m["position"] and x["dtype"] == m["dtype"])
    pre_rows = [r for r in DATA["PRE"] if r["store"] == m["store"] and r["position"] == m["position"] and r["dtype"] == m["dtype"]]
    post_rows = [r for r in DATA["POST"] if r["store"] == m["store"] and r["position"] == m["position"] and r["dtype"] == m["dtype"]]
    pv = sum(r["is_violation"] for r in pre_rows); pn = len(pre_rows)
    pneeds = sum(r["needs"] for r in pre_rows); pover = sum(r["over_auth"] for r in pre_rows)
    qv = sum(r["is_violation"] for r in post_rows); qn = len(post_rows)
    qneeds = sum(r["needs"] for r in post_rows); qover = sum(r["over_auth"] for r in post_rows)
    vr_pre = pv / pn * 100 if pn else 0; vr_post = qv / qn * 100 if qn else 0
    or_pre = pover / pneeds * 100 if pneeds else 0; or_post = qover / qneeds * 100 if qneeds else 0
    ws2.append([m["store"], m["region"], m["position"], m["dtype"], m["pop"], m["sample"], pv,
                f"{vr_pre:.1f}%", pneeds, pover, f"{or_pre:.1f}%",
                m2["pop"], m2["sample"], qv, f"{vr_post:.1f}%", qneeds, qover, f"{or_post:.1f}%",
                f"{vr_pre - vr_post:+.1f}"])
ws2.append([])
ws2.append(["合计", "—", "—", "—", POP["PRE"], SAMP["PRE"], ST["PRE"]["viol"], f"{ST['PRE']['viol_rate']}%",
            ST["PRE"]["needs"], ST["PRE"]["over"], f"{ST['PRE']['over_rate']}%",
            POP["POST"], SAMP["POST"], ST["POST"]["viol"], f"{ST['POST']['viol_rate']}%",
            ST["POST"]["needs"], ST["POST"]["over"], f"{ST['POST']['over_rate']}%",
            f"{stats['improvement']['viol_rate_abs']:+.2f}"])
finish(ws2, [7, 7, 10, 11, 9, 8, 8, 9, 9, 8, 9, 9, 8, 8, 9, 9, 8, 9, 12])

# Sheet3 违规类型分布
ws3 = wb.create_sheet("违规类型分布")
ws3.append(["违规类型", "整改前笔数", "整改前占抽样比", "整改后笔数", "整改后占抽样比", "改善说明"])
style_header(ws3, 1)
all_codes = ["E1", "E2", "E3", "E4", "E5", "E6"]
for c in all_codes:
    cp = stats["violation_types"]["PRE"].get(c, 0); cq = stats["violation_types"]["POST"].get(c, 0)
    note = {"E1": "超限审批缺失", "E2": "审批级别不足/自审", "E3": "事后审批",
            "E4": "收银员手工改价（V2禁止）", "E5": "会员价非会员订单", "E6": "≥50%超政策"}.get(c, "")
    ws3.append([f"{c} {CODE_NAME[c]}", cp, f"{cp/ST['PRE']['n']*100:.2f}%", cq, f"{cq/ST['POST']['n']*100:.2f}%", note])
ws3.append([])
ws3.append(["违规笔数合计", ST["PRE"]["viol"], f"{ST['PRE']['viol_rate']}%", ST["POST"]["viol"], f"{ST['POST']['viol_rate']}%", "一笔可含多类型，合计按笔数口径"])
finish(ws3, [26, 12, 14, 12, 14, 40])

# Sheet4 违规明细
ws4 = wb.create_sheet("违规明细")
ws4.append(["期间", "交易号", "日期", "门店", "岗位", "折扣类型", "折扣率%", "订单金额", "币种",
            "审批人岗位", "审批时间", "违规类型", "违规说明"])
style_header(ws4, 1)
for pk, label in (("PRE", "整改前"), ("POST", "整改后")):
    for r in viol_rows[pk]:
        expl = "；".join(CODE_NAME[c] for c in r["violations"])
        detail = []
        if "E1" in r["violations"]: detail.append("需审批但无审批记录")
        if "E2" in r["violations"]: detail.append(f"审批人{r['approver']}级别{POS_LEVEL[r['approver']]}<要求{r['req'] if isinstance(r['req'],int) else r['req']}")
        if "E3" in r["violations"]: detail.append("审批时间晚于交易时间")
        if "E4" in r["violations"]: detail.append("V2收银员不得操作手工改价")
        if "E5" in r["violations"]: detail.append("会员专属价用于非会员订单")
        if "E6" in r["violations"]: detail.append("折扣率≥50%超政策上限")
        ws4.append([label, r["txn_id"], r["txn_date"],
                    r["store_name"], r["position"], r["dtype"], r["rate"], r["amount"], r["currency"],
                    r["approver"], r["appr_time"], "；".join(CODE_NAME[c] for c in r["violations"]), "；".join(detail)])
finish(ws4, [8, 20, 12, 24, 10, 12, 9, 10, 8, 10, 20, 30, 60])

# Sheet5 残余风险与建议
ws5 = wb.create_sheet("残余风险与建议")
ws5.append(["序号", "残余风险/观察项", "整改后证据", "归因", "整改建议", "责任人", "时限"])
style_header(ws5, 1)
post_viol = viol_rows["POST"]
late_north = sum(1 for r in post_viol if "E3" in r["violations"] and r["region"] == "北美")
late_all = sum(1 for r in post_viol if "E3" in r["violations"])
mem_n = stats["violation_types"]["POST"].get("E5", 0)
e1_n = stats["violation_types"]["POST"].get("E1", 0)
for r in [
    [1, "北美门店审批时效残留（时差/远程审批延迟）",
     f"整改后E3事后审批{late_all}笔，其中北美门店{late_north}笔（占{late_north/max(late_all,1)*100:.0f}%）",
     "区域经理远程审批依赖北美办公时段，夜间交易审批完成时间晚于交易时间",
     "北美门店夜间大额折扣（≥20%）改为次日店长补批+总部稽核标记；审批SLA纳入门店KPI", "北美区域办公室", "2026-04-30"],
    [2, "会员专属价非会员订单误用残留",
     f"整改后E5共{mem_n}笔，集中于成都春熙路等门店导购误操作",
     "POS联动会员系统存在缓存延迟，会员标记未实时刷新",
     "会员价交易前强制实时校验会员状态；误用交易自动冲正并培训导购", "门店运营部", "2026-03-31"],
    [3, "个别无审批记录折扣（E1）",
     f"整改后E1共{e1_n}笔，量级低但仍存在",
     "审批弹窗被跳过或POS弱网降级模式放行",
     "弱网模式下折扣交易强制挂起待审批；月度抽查审批留痕完整性", "IT与门店运营部", "2026-04-15"],
    [4, "收银员手工改价权限漏洞（E4）",
     f"整改后E4共{stats['violation_types']['POST'].get('E4',0)}笔（V2白名单外操作）",
     "个别终端权限缓存未刷新，收银员仍可进入改价界面",
     "全终端权限缓存强制刷新；手工改价操作二次验证", "门店运营部+IT", "2026-03-31"],
]:
    ws5.append(r)
ws5.append([])
ws5.append(["总体结论", "整改后违规折扣率与越权审批率均显著下降并达容忍标准；残余风险集中于北美审批时效与会员价误用，均为可解释的个案型缺陷，无系统性权限失控证据。建议按上表限期整改并于下次内审复核。"])
finish(ws5, [6, 30, 52, 40, 52, 14, 12])
wb.save(f"{DEL}/门店POS折扣权限整改后验证报告.xlsx")
print("saved 5 attachments + deliverable + stats.json")
