#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037498101911332 业务实验与因果评估工作流 > 监控实验运行质量（P2，meta_hit=false）
场景：棉朵BloomBaby 同一流量域内 12 个实验并行运行，对用户级互斥污染、bucket 冲突、
      流量争夺、实验间干扰矩阵与降权/暂停/重切流量处置做截面监控。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import os
import random
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from itertools import combinations

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037498101911332"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
BATCH = "2026-04并行实验质量监控"
TRAFFIC_DOMAIN = "APP商品详情-交易主链路"
OBS_START = datetime(2026, 4, 20, 0, 0)
OBS_END = datetime(2026, 4, 22, 23, 59)
SNAPSHOT_TIME = datetime(2026, 4, 23, 9, 0)
TOTAL_USERS = 200
TOTAL_EXPERIMENTS = 12

HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}

DATE_FMT = "yyyy-mm-dd"
DATETIME_FMT = "yyyy-mm-dd hh:mm"
INT_FMT = "#,##0"
NUM2_FMT = "#,##0.00"
NUM4_FMT = "0.0000"
RATIO6_FMT = "0.000000"
PCT6_FMT = "0.000000%"


def D(x):
    return Decimal(str(x))


def q2(x):
    return Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q6(x):
    return Decimal(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


def pct6_ratio(a, b):
    return float(q6(D(a) / D(b))) if b else 0.0


def pct6_percent(a, b):
    return f"{q6(D(a) * D(100) / D(b)):.6f}%"


def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    """写单元格；val=(公式, 缓存值) 时记录 OOXML 缓存。"""
    cell = ws.cell(row=row, column=col)
    if isinstance(val, tuple) and len(val) == 2 and isinstance(val[0], str) and val[0].startswith("="):
        cell.value = val[0]
        FORMULA_CACHE[(ws.title, f"{get_column_letter(col)}{row}")] = fnum(val[1])
    else:
        cell.value = fnum(val)
    cell.border = THIN
    if fmt:
        cell.number_format = fmt
    if bold:
        cell.font = HDR_FONT if fill else Font(bold=True)
    if fill:
        cell.fill = fill
    cell.alignment = Alignment(wrap_text=True, vertical="center",
                               horizontal="right" if fmt else "left")
    return cell


def write_table(ws, start_row, headers, rows, fmts=None, widths=None, title=None, notes=None,
                bold_last=False):
    """按固定版式写表。返回 (header_row, first_data_row, last_data_row)。"""
    r = start_row
    if title:
        ws.cell(row=r, column=1, value=title).font = TITLE_FONT
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(headers))
        r += 2
    header_row = r
    for c, h in enumerate(headers, 1):
        put(ws, header_row, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[header_row].height = 30
    first_data_row = header_row + 1
    for ri, row in enumerate(rows):
        rr = first_data_row + ri
        for c, v in enumerate(row, 1):
            fmt = fmts.get(c) if fmts else None
            put(ws, rr, c, v, fmt=fmt, bold=(bold_last and ri == len(rows) - 1))
    last_data_row = first_data_row + len(rows) - 1 if rows else header_row
    if widths:
        autowidth(ws, widths)
    if notes:
        nr = last_data_row + 2
        for n in notes:
            ws.cell(row=nr, column=1, value=n).font = NOTE_FONT
            ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=len(headers))
            nr += 1
    return header_row, first_data_row, last_data_row


def save_with_cache(wb, path):
    """保存 xlsx，并把公式计算结果写入 OOXML cached value。"""
    wb.save(path)
    expected = dict(FORMULA_CACHE)
    if not expected:
        return expected
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", ns)
    with zipfile.ZipFile(path, "r") as zin:
        files = {n: zin.read(n) for n in zin.namelist()}
    wb_root = ET.fromstring(files["xl/workbook.xml"])
    rels_root = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    rid_to_target = {}
    for rel in rels_root:
        tgt = rel.attrib["Target"].lstrip("/")
        rid_to_target[rel.attrib["Id"]] = tgt if tgt.startswith("xl/") else "xl/" + tgt
    sheet_to_xml = {}
    for sheet_el in wb_root.iter(f"{{{ns}}}sheet"):
        sheet_to_xml[sheet_el.attrib["name"]] = rid_to_target[sheet_el.attrib[f"{{{rel_ns}}}id"]]
    by_xml = defaultdict(dict)
    for (sheet_name, coord), cached_val in expected.items():
        by_xml[sheet_to_xml[sheet_name]][coord] = cached_val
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
    FORMULA_CACHE.clear()
    return expected


def verify_formula_cache(path, expected):
    """回读公式与缓存值，要求零误差。"""
    wbf = openpyxl.load_workbook(path, data_only=False, read_only=True)
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=True)
    errors = []
    for (sheet, coord), exp in expected.items():
        fval = wbf[sheet][coord].value
        cval = wbv[sheet][coord].value
        if not (isinstance(fval, str) and fval.startswith("=")):
            errors.append(f"{sheet}!{coord} 未保留公式: {fval!r}")
            continue
        if isinstance(exp, (int, float)) and isinstance(cval, (int, float)):
            if abs(float(cval) - float(exp)) > 1e-7:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
        elif cval != exp:
            errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
    return errors


# ============================================================
# 一、实验台账、bucket 配置与互斥规则
# ============================================================
EXPERIMENTS = [
    dict(eid="E01", name="详情页信息架构实验", scene="详情页体验", layer="详情层", owner="体验策略组", priority=2,
         planned_share=32, configured_share=33, salt="detail-main", start=0, control_width=16,
         primary_metric="详情页加购率", guardrail="页面退出率", min_clean=20, can_pause="是", can_rerandomize="是"),
    dict(eid="E02", name="优惠券门槛策略实验", scene="交易转化", layer="交易层", owner="交易增长组", priority=1,
         planned_share=28, configured_share=29, salt="commerce-main", start=0, control_width=14,
         primary_metric="券后下单转化率", guardrail="补贴率", min_clean=20, can_pause="否", can_rerandomize="是"),
    dict(eid="E03", name="推送文案与频控实验", scene="触达召回", layer="触达层", owner="触达运营组", priority=2,
         planned_share=24, configured_share=24, salt="growth-main", start=0, control_width=12,
         primary_metric="推送召回转化率", guardrail="退订率", min_clean=16, can_pause="是", can_rerandomize="是"),
    dict(eid="E04", name="搜索权重调优实验", scene="搜索发现", layer="发现层", owner="搜索算法组", priority=1,
         planned_share=30, configured_share=31, salt="discovery-main", start=0, control_width=15,
         primary_metric="搜索引导成交率", guardrail="搜索无结果率", min_clean=20, can_pause="否", can_rerandomize="是"),
    dict(eid="E05", name="推荐位场景化实验", scene="推荐发现", layer="发现层", owner="推荐算法组", priority=3,
         planned_share=22, configured_share=22, salt="discovery-main", start=12, control_width=11,
         primary_metric="推荐位点击成交率", guardrail="推荐负反馈率", min_clean=15, can_pause="是", can_rerandomize="是"),
    dict(eid="E06", name="结算页安心提示实验", scene="交易转化", layer="交易层", owner="交易体验组", priority=2,
         planned_share=18, configured_share=18, salt="commerce-main", start=24, control_width=9,
         primary_metric="结算页支付完成率", guardrail="结算放弃率", min_clean=12, can_pause="是", can_rerandomize="是"),
    dict(eid="E07", name="会员入会入口实验", scene="会员转化", layer="交易层", owner="会员运营组", priority=4,
         planned_share=16, configured_share=17, salt="commerce-main", start=38, control_width=8,
         primary_metric="入会转化率", guardrail="入会页退出率", min_clean=10, can_pause="是", can_rerandomize="是"),
    dict(eid="E08", name="商品主图视觉实验", scene="详情页体验", layer="详情层", owner="视觉体验组", priority=3,
         planned_share=20, configured_share=20, salt="detail-main", start=20, control_width=10,
         primary_metric="详情页停留转化率", guardrail="首屏跳出率", min_clean=14, can_pause="是", can_rerandomize="是"),
    dict(eid="E09", name="到手价展示实验", scene="价格表达", layer="交易层", owner="价格策略组", priority=3,
         planned_share=20, configured_share=22, salt="commerce-main", start=10, control_width=11,
         primary_metric="价格确认后下单率", guardrail="价格争议工单率", min_clean=15, can_pause="是", can_rerandomize="是"),
    dict(eid="E10", name="物流时效承诺实验", scene="履约表达", layer="交易层", owner="履约体验组", priority=4,
         planned_share=14, configured_share=14, salt="commerce-main", start=45, control_width=7,
         primary_metric="履约承诺后下单率", guardrail="履约投诉率", min_clean=10, can_pause="是", can_rerandomize="是"),
    dict(eid="E11", name="新客引导路径实验", scene="新客激活", layer="触达层", owner="新客增长组", priority=4,
         planned_share=12, configured_share=13, salt="growth-main", start=10, control_width=6,
         primary_metric="新客首单转化率", guardrail="引导跳过率", min_clean=8, can_pause="是", can_rerandomize="是"),
    dict(eid="E12", name="评价模块排序实验", scene="详情页体验", layer="详情层", owner="内容体验组", priority=4,
         planned_share=18, configured_share=19, salt="detail-main", start=34, control_width=9,
         primary_metric="评价浏览后加购率", guardrail="评价负反馈率", min_clean=12, can_pause="是", can_rerandomize="是"),
]
EXP = {e["eid"]: e for e in EXPERIMENTS}
EXP_IDS = [e["eid"] for e in EXPERIMENTS]
EXP_POS = {eid: i for i, eid in enumerate(EXP_IDS)}
assert len(EXP_IDS) == TOTAL_EXPERIMENTS

for e in EXPERIMENTS:
    e["width"] = e["configured_share"]  # 1个bucket对应1%域内流量；本快照200用户=每bucket约2用户。
    e["control_start"] = e["start"]
    e["control_end"] = e["start"] + e["control_width"] - 1
    e["treatment_start"] = e["control_end"] + 1
    e["treatment_end"] = e["start"] + e["width"] - 1
    e["end"] = e["treatment_end"]
    assert e["treatment_end"] - e["start"] + 1 == e["width"]
    assert 0 <= e["start"] <= e["end"] <= 99

# pair_key 使用实验编号顺序；强互斥=原则上不得共同暴露，软互斥=需标注并控制重叠。
RULE_PAIRS = [
    dict(a="E01", b="E08", level="强互斥", mechanism="详情页信息架构与主图视觉共同争夺首屏视觉注意"),
    dict(a="E01", b="E12", level="强互斥", mechanism="详情页模块顺序改变评价模块曝光位置"),
    dict(a="E08", b="E12", level="强互斥", mechanism="主图视觉与评价排序共同改变信任线索"),
    dict(a="E02", b="E09", level="强互斥", mechanism="优惠券门槛与到手价展示共同改变价格感知"),
    dict(a="E02", b="E06", level="强互斥", mechanism="优惠券利益点与结算安心提示共同影响下单决策"),
    dict(a="E02", b="E07", level="强互斥", mechanism="优惠券与会员入会权益共同影响让利归因"),
    dict(a="E06", b="E09", level="强互斥", mechanism="结算页提示与到手价展示共同影响价格确定性"),
    dict(a="E07", b="E09", level="强互斥", mechanism="会员入会入口与到手价展示共同影响会员价归因"),
    dict(a="E09", b="E10", level="软互斥", mechanism="到手价与物流时效承诺共同影响总成本感知"),
    dict(a="E03", b="E11", level="强互斥", mechanism="推送文案承诺与新客引导路径共同塑造新手预期"),
    dict(a="E04", b="E05", level="强互斥", mechanism="搜索权重与推荐位共同改变商品发现路径"),
    dict(a="E01", b="E02", level="强互斥", mechanism="详情页信息架构改变优惠券入口可见性"),
    dict(a="E02", b="E03", level="软互斥", mechanism="推送文案利益点与优惠券门槛相互影响"),
    dict(a="E01", b="E04", level="软互斥", mechanism="搜索权重改变流量着陆组合并放大详情页版式差异"),
    dict(a="E05", b="E12", level="软互斥", mechanism="推荐位场景与评价排序共同影响社会证明"),
    dict(a="E06", b="E10", level="软互斥", mechanism="物流时效承诺与结算安心提示共同影响履约信任"),
]
for i, rp in enumerate(RULE_PAIRS, 1):
    a, b = sorted((rp["a"], rp["b"]), key=lambda x: EXP_POS[x])
    rp["a"], rp["b"] = a, b
    rp["pair_key"] = f"{a}-{b}"
    rp["rule_id"] = f"MX-{i:02d}"
assert len(RULE_PAIRS) == 16
assert len({r["pair_key"] for r in RULE_PAIRS}) == 16

# ============================================================
# 二、用户 hash bucket、曝光快照与输入指标
# ============================================================
base_slots = []
for b in range(100):
    base_slots.extend([b, b])
assert len(base_slots) == TOTAL_USERS
SALTS = ["detail-main", "commerce-main", "growth-main", "discovery-main"]
salt_bucket_maps = {}
for si, salt in enumerate(SALTS):
    arr = base_slots[:]
    random.Random(260400 + si).shuffle(arr)
    salt_bucket_maps[salt] = arr

users = []
segments = ["新客", "老客", "会员", "高意向"]
devices = ["iOS", "Android", "iOS", "Android"]
entry_sources = ["搜索进入", "推荐进入", "推送召回", "收藏复访", "分享进入"]
for u in range(TOTAL_USERS):
    users.append(dict(
        idx=u,
        user_id=f"U26-{u + 1:04d}",
        segment=segments[u % len(segments)],
        device=devices[(u + 1) % len(devices)],
        cohort=f"2026-W{16 + (u % 2)}",
        entry_source=entry_sources[(u * 2 + 1) % len(entry_sources)],
    ))

assignments = {eid: set() for eid in EXP_IDS}
assignment_detail = {}
for user in users:
    u = user["idx"]
    for e in EXPERIMENTS:
        bucket = salt_bucket_maps[e["salt"]][u]
        if e["start"] <= bucket <= e["end"]:
            variant = "对照组" if e["control_start"] <= bucket <= e["control_end"] else "实验组"
            assignments[e["eid"]].add(u)
            assignment_detail[(u, e["eid"])] = dict(bucket=bucket, variant=variant, salt=e["salt"])

# bucket 数×2名用户，保证每个实验观察流量与配置流量精确一致。
for e in EXPERIMENTS:
    assert len(assignments[e["eid"]]) == e["configured_share"] * 2, (e["eid"], len(assignments[e["eid"]]))

user_load = {u["idx"]: sum(1 for eid in EXP_IDS if u["idx"] in assignments[eid]) for u in users}
load_counts = Counter(user_load.values())
assignment_rows_total = sum(len(v) for v in assignments.values())
assert assignment_rows_total == sum(user_load.values()) == 524
assert sum(load_counts.values()) == TOTAL_USERS

# 业务指标是输入事实，不参与污染判定；用于量化测量收入当量。
conv_rate = {
    "E01": Decimal("0.118"), "E02": Decimal("0.142"), "E03": Decimal("0.084"), "E04": Decimal("0.126"),
    "E05": Decimal("0.096"), "E06": Decimal("0.109"), "E07": Decimal("0.071"), "E08": Decimal("0.104"),
    "E09": Decimal("0.132"), "E10": Decimal("0.082"), "E11": Decimal("0.066"), "E12": Decimal("0.091"),
}
aov_yuan = {
    "E01": Decimal("286"), "E02": Decimal("312"), "E03": Decimal("238"), "E04": Decimal("325"),
    "E05": Decimal("276"), "E06": Decimal("341"), "E07": Decimal("356"), "E08": Decimal("268"),
    "E09": Decimal("334"), "E10": Decimal("291"), "E11": Decimal("226"), "E12": Decimal("247"),
}
performance = {}
for pos, e in enumerate(EXPERIMENTS, 1):
    n = len(assignments[e["eid"]])
    base_orders = (D(n) * conv_rate[e["eid"]]).quantize(Decimal("1"), rounding=ROUND_HALF_UP)
    orders = int(base_orders + (pos % 3) - 1)
    revenue = q2(D(orders) * aov_yuan[e["eid"]])
    performance[e["eid"]] = dict(orders=orders, revenue_yuan=revenue,
                                 guardrail_cases=max(1, (n + pos * 3) % 9))

exposure_rows = []
seq = 1
for user in users:
    u = user["idx"]
    for e in EXPERIMENTS:
        key = (u, e["eid"])
        if key not in assignment_detail:
            continue
        ad = assignment_detail[key]
        minute_offset = (u * 37 + int(e["eid"][1:]) * 71) % (71 * 60)
        first_seen = OBS_START + timedelta(minutes=minute_offset)
        exposure_rows.append(dict(
            exposure_id=f"XP26-{seq:04d}", user_idx=u, user_id=user["user_id"], segment=user["segment"],
            experiment_id=e["eid"], experiment_name=e["name"], salt=e["salt"], bucket=ad["bucket"],
            variant=ad["variant"], first_seen=first_seen,
            events=1 + ((u + 1) * 5 + ad["bucket"] + int(e["eid"][1:])) % 5,
            app_version=["8.21.0", "8.21.1", "8.22.0"][(u + int(e["eid"][1:])) % 3],
            entry_source=user["entry_source"], locator=f"exp-log/{e['eid']}/{user['user_id']}",
        ))
        seq += 1
assert len(exposure_rows) == assignment_rows_total

# ============================================================
# 三、互斥污染、bucket 冲突、流量争夺与处置计算
# ============================================================
def overlap_width(a1, a2, b1, b2):
    return max(0, min(a2, b2) - max(a1, b1) + 1)


def pair_key(a, b):
    x, y = sorted((a, b), key=lambda z: EXP_POS[z])
    return f"{x}-{y}"


# 同 salt 的全部候选 pair 都做 bucket 冲突检测，不限于互斥规则 pair。
bucket_candidates = []
for salt in SALTS:
    ids = [e["eid"] for e in EXPERIMENTS if e["salt"] == salt]
    for a, b in combinations(sorted(ids, key=lambda x: EXP_POS[x]), 2):
        ea, eb = EXP[a], EXP[b]
        same = (overlap_width(ea["control_start"], ea["control_end"], eb["control_start"], eb["control_end"]) +
                overlap_width(ea["treatment_start"], ea["treatment_end"], eb["treatment_start"], eb["treatment_end"]))
        cross = (overlap_width(ea["control_start"], ea["control_end"], eb["treatment_start"], eb["treatment_end"]) +
                 overlap_width(ea["treatment_start"], ea["treatment_end"], eb["control_start"], eb["control_end"]))
        width = same + cross
        if width == 0:
            level = "无冲突"
        elif width >= 10:
            level = "高冲突"
        elif width >= 5:
            level = "中冲突"
        else:
            level = "低冲突"
        bucket_candidates.append(dict(
            pair_key=pair_key(a, b), a=a, b=b, salt=salt,
            a_control_start=ea["control_start"], a_control_end=ea["control_end"],
            a_treatment_start=ea["treatment_start"], a_treatment_end=ea["treatment_end"],
            b_control_start=eb["control_start"], b_control_end=eb["control_end"],
            b_treatment_start=eb["treatment_start"], b_treatment_end=eb["treatment_end"],
            same_width=same, cross_width=cross, width=width, level=level,
            is_conflict="是" if width > 0 else "否",
        ))
assert len(bucket_candidates) == 15
bucket_by_key = {r["pair_key"]: r for r in bucket_candidates}
bucket_conflict_counts = Counter(r["level"] for r in bucket_candidates if r["width"] > 0)
bucket_conflict_total = sum(1 for r in bucket_candidates if r["width"] > 0)
assert bucket_conflict_total == 9
assert sum(bucket_conflict_counts.values()) == bucket_conflict_total

pair_records = []
rule_neighbors = defaultdict(set)
for rp in RULE_PAIRS:
    a, b = rp["a"], rp["b"]
    rule_neighbors[a].add(b)
    rule_neighbors[b].add(a)

for rp in RULE_PAIRS:
    a, b = rp["a"], rp["b"]
    set_a, set_b = assignments[a], assignments[b]
    overlap_users = len(set_a & set_b)
    exposure_a, exposure_b = len(set_a), len(set_b)
    smaller = min(exposure_a, exposure_b)
    coeff = float(q6(D(overlap_users) / D(smaller))) if smaller else 0.0
    expected_overlap = float(D(exposure_a) * D(exposure_b) / D(TOTAL_USERS))
    lift = float(q6(D(overlap_users) / D(expected_overlap))) if expected_overlap else 0.0
    width = bucket_by_key.get(rp["pair_key"], {}).get("width", 0)
    if overlap_users == 0:
        severity = "无污染"
    elif rp["level"] == "强互斥" and (coeff >= 0.35 or overlap_users >= 20 or (lift >= 1.5 and overlap_users >= 10)):
        severity = "高污染"
    elif (rp["level"] == "强互斥" and (coeff >= 0.15 or overlap_users >= 8)) or \
            (rp["level"] == "软互斥" and (coeff >= 0.25 or overlap_users >= 12)):
        severity = "中污染"
    else:
        severity = "低污染"
    if overlap_users == 0:
        action = "保持互斥"
    elif severity == "高污染":
        action = "重切流量" if width >= 8 else "暂停低优先级实验"
    elif severity == "中污染":
        action = "降权低优先级实验"
    else:
        action = "监控标注"
    target = a if EXP[a]["priority"] > EXP[b]["priority"] else b
    if action == "重切流量":
        execution = "为低优先级实验启用独立salt和互斥bucket段，切换前冻结新增曝光"
    elif action == "暂停低优先级实验":
        execution = "暂停低优先级实验新增流量，保留已曝光用户只读观察"
    elif action == "降权低优先级实验":
        execution = "把低优先级实验配置流量降至60%，并登记bucket修复任务"
    elif action == "监控标注":
        execution = "不打断实验；在指标解读中标注污染窗口和重叠用户"
    else:
        execution = "维持当前互斥状态，纳入下一轮快照复核"
    pair_records.append(dict(
        **rp, exposure_a=exposure_a, exposure_b=exposure_b, overlap_users=overlap_users,
        smaller=smaller, coeff=coeff, expected_overlap=expected_overlap, lift=lift,
        bucket_width=width, severity=severity, target=target, action=action, execution=execution,
    ))

severity_counts = Counter(r["severity"] for r in pair_records)
pair_action_counts = Counter(r["action"] for r in pair_records)
assert sum(severity_counts.values()) == len(RULE_PAIRS)
assert sum(pair_action_counts.values()) == len(RULE_PAIRS)
overlap_user_hits = sum(r["overlap_users"] for r in pair_records)
high_overlap_user_hits = sum(r["overlap_users"] for r in pair_records if r["severity"] == "高污染")

contaminated_users = set()
high_contaminated_users = set()
for r in pair_records:
    both = assignments[r["a"]] & assignments[r["b"]]
    contaminated_users |= both
    if r["severity"] == "高污染":
        high_contaminated_users |= both

# 实验视角流量争夺。
traffic_records = []
for e in EXPERIMENTS:
    eid = e["eid"]
    exposed = len(assignments[eid])
    neighbor_ids = sorted(rule_neighbors[eid], key=lambda x: EXP_POS[x])
    polluted = sum(1 for u in assignments[eid] if any(u in assignments[o] for o in neighbor_ids))
    clean = exposed - polluted
    clean_gap = clean - e["min_clean"]
    avg_parallel = float(q6(D(sum(user_load[u] for u in assignments[eid])) / D(exposed))) if exposed else 0.0
    struct_conflict = any((eid in {r["a"], r["b"]}) and r["width"] > 0 for r in bucket_candidates)
    high_count = sum(1 for r in pair_records if eid in {r["a"], r["b"]} and r["severity"] == "高污染")
    medium_count = sum(1 for r in pair_records if eid in {r["a"], r["b"]} and r["severity"] == "中污染")
    orders = performance[eid]["orders"]
    revenue = performance[eid]["revenue_yuan"]
    polluted_order_eq = q2(D(polluted) * D(orders) / D(exposed)) if exposed else Decimal("0.00")
    polluted_revenue_wan = q2(D(polluted) * revenue / D(exposed) / D(10000)) if exposed else Decimal("0.00")
    if clean == 0 and high_count > 0:
        conclusion = "清洁流量归零，需立即处置"
    elif clean_gap < 0:
        conclusion = "清洁样本不足"
    elif pct6_ratio(polluted, exposed) >= 0.6:
        conclusion = "流量争夺高"
    elif pct6_ratio(polluted, exposed) >= 0.3:
        conclusion = "流量争夺中"
    else:
        conclusion = "流量争夺低"
    traffic_records.append(dict(
        **e, neighbor_ids=neighbor_ids, observed_users=exposed,
        observed_share=pct6_ratio(exposed, TOTAL_USERS), allocation_gap_pp=float(D(e["configured_share"]) - D(e["planned_share"])),
        polluted_users=polluted, pollution_rate=pct6_ratio(polluted, exposed), clean_users=clean,
        clean_gap=clean_gap, avg_parallel=avg_parallel, struct_conflict="是" if struct_conflict else "否",
        high_count=high_count, medium_count=medium_count, orders=orders, revenue_yuan=revenue,
        polluted_order_eq=polluted_order_eq, polluted_revenue_wan=polluted_revenue_wan,
        conclusion=conclusion,
    ))

# pair 动作汇总为实验级处置。优先级：暂停 > 重切 > 降权 > 监控 > 观察。
pair_to_final = {
    "暂停低优先级实验": "暂停实验",
    "重切流量": "重切流量",
    "降权低优先级实验": "降权",
    "监控标注": "监控标注",
    "保持互斥": "保持观察",
}
final_rank = {"暂停实验": 5, "重切流量": 4, "降权": 3, "监控标注": 2, "保持观察": 1}
target_actions = defaultdict(list)
for r in pair_records:
    target_actions[r["target"]].append(pair_to_final[r["action"]])
action_records = []
for e in EXPERIMENTS:
    eid = e["eid"]
    acts = target_actions.get(eid, ["保持观察"])
    final_action = max(acts, key=lambda x: final_rank[x])
    if final_action == "暂停实验":
        target_share = 0
        window = "T+0 12:00前停止新增流量"
        rollback = "清洁样本恢复且高污染pair解除后，按10%灰度恢复"
    elif final_action == "重切流量":
        target_share = max(10, e["configured_share"] - 8)
        window = "T+1 02:00低峰切换独立salt与bucket段"
        rollback = "重切后SRM或桶内空窗异常时回退旧配置并暂停新增"
    elif final_action == "降权":
        target_share = int((D(e["configured_share"]) * Decimal("0.6")).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
        window = "T+0 18:00前降至目标流量"
        rollback = "污染率降至中污染以下且清洁样本达标后恢复原流量"
    elif final_action == "监控标注":
        target_share = e["configured_share"]
        window = "本轮不打断，T+1快照复核"
        rollback = "污染升级为中污染及以上时立即降权"
    else:
        target_share = e["configured_share"]
        window = "维持当前配置，下一轮例检"
        rollback = "出现非零重叠或bucket重叠时升级处置"
    high_target = sum(1 for r in pair_records if r["target"] == eid and r["severity"] == "高污染")
    medium_target = sum(1 for r in pair_records if r["target"] == eid and r["severity"] == "中污染")
    low_target = sum(1 for r in pair_records if r["target"] == eid and r["severity"] == "低污染")
    struct_flag = next(t["struct_conflict"] for t in traffic_records if t["eid"] == eid)
    rationale = f"高污染目标pair {high_target} 个、中污染目标pair {medium_target} 个、bucket冲突{struct_flag}；按业务优先级数值较大者优先承担处置。"
    action_records.append(dict(
        eid=eid, name=e["name"], owner=e["owner"], priority=e["priority"],
        configured_share=e["configured_share"], high_target=high_target, medium_target=medium_target,
        low_target=low_target, struct_conflict=struct_flag, final_action=final_action,
        target_share=target_share, window=window, rollback=rollback, rationale=rationale,
        approver="实验平台负责人+业务owner双签" if final_action in {"暂停实验", "重切流量"} else "实验平台负责人审批",
    ))
final_action_counts = Counter(r["final_action"] for r in action_records)
assert sum(final_action_counts.values()) == TOTAL_EXPERIMENTS
assert final_action_counts["暂停实验"] >= 1 and final_action_counts["重切流量"] >= 1 and final_action_counts["降权"] >= 1

polluted_revenue_total = sum((t["polluted_revenue_wan"] for t in traffic_records), Decimal("0.00"))
polluted_order_total = sum((t["polluted_order_eq"] for t in traffic_records), Decimal("0.00"))
revenue_by_action = {}
for act in ["暂停实验", "重切流量", "降权", "监控标注", "保持观察"]:
    ids = {r["eid"] for r in action_records if r["final_action"] == act}
    revenue_by_action[act] = sum((t["polluted_revenue_wan"] for t in traffic_records if t["eid"] in ids), Decimal("0.00"))
assert q2(sum(revenue_by_action.values())) == q2(polluted_revenue_total)

# ============================================================
# 四、附件01 并行实验登记与流量域台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "并行实验登记"
rows = []
for e in EXPERIMENTS:
    rows.append([e["eid"], e["name"], e["scene"], e["layer"], "运行中", e["owner"], e["priority"],
                 date(2026, 4, 13), date(2026, 5, 3), e["planned_share"], e["configured_share"],
                 e["primary_metric"], e["guardrail"], e["min_clean"], e["can_pause"], e["can_rerandomize"],
                 f"exp-registry/{e['eid']}"])
write_table(ws, 1,
            ["实验ID", "实验名称", "业务场景", "实验层", "运行状态", "业务owner", "业务优先级", "开始日期", "计划结束日期",
             "计划流量%", "配置流量%", "主指标", "护栏指标", "最低清洁样本", "允许暂停", "允许重切", "证据位置"],
            rows, fmts={7: INT_FMT, 8: DATE_FMT, 9: DATE_FMT, 10: NUM2_FMT, 11: NUM2_FMT, 14: INT_FMT},
            widths=[10, 22, 14, 12, 10, 16, 10, 12, 12, 10, 10, 20, 18, 12, 10, 10, 24],
            title=f"{ENTITY} · 附件01 {TRAFFIC_DOMAIN}并行实验登记（12个）",
            notes=["口径：业务优先级1最高、4最低；配置流量%来自实验平台当前bucket配置，不代表监控结论。"])
ws2 = wb.create_sheet("流量域与观察窗口")
domain_rows = [
    ["流量域", TRAFFIC_DOMAIN, "同一批域内用户可同时被多个实验命中"],
    ["快照用户量", TOTAL_USERS, "按2026-04-20至2026-04-22活跃且进入流量域的用户去重"],
    ["观察开始", OBS_START, "本轮为并行关系截面，不做小时级熔断"],
    ["观察结束", OBS_END, "本轮不评估长周期成熟度"],
    ["快照时间", SNAPSHOT_TIME, "配置、曝光和处置约束冻结时间"],
]
write_table(ws2, 1, ["项目", "取值", "说明"], domain_rows,
            widths=[18, 30, 90], title=f"{ENTITY} · 附件01 流量域与观察窗口")
ws3 = wb.create_sheet("并行监控口径")
scope_rows = [
    ["监控对象", "同一流量域内并行实验之间的用户级共同暴露、bucket结构冲突和流量争夺"],
    ["非目标1", "不是大促小时级实时分流稳定性、SRM漂移或护栏熔断监控"],
    ["非目标2", "不是长周期实验周度成熟度、样本流失或外部冲击巡检"],
    ["证据粒度", "用户×实验分配记录、实验×bucket配置、pair互斥规则、业务处置约束"],
]
write_table(ws3, 1, ["口径项", "定义"], scope_rows,
            widths=[18, 110], title=f"{ENTITY} · 附件01 并行实验质量监控口径")
wb.save(os.path.join(ATT, "附件01_并行实验登记与流量域台账.xlsx"))
print("att01 done")

# ============================================================
# 五、附件02 互斥规则与污染分级处置矩阵
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "互斥规则矩阵"
rows = []
for rp in RULE_PAIRS:
    rows.append([rp["rule_id"], rp["pair_key"], rp["a"], rp["b"], rp["level"], rp["mechanism"],
                 "共同暴露会混淆主指标归因" if rp["level"] == "强互斥" else "共同暴露需在解读中标注"])
write_table(ws, 1, ["规则编号", "pair_key", "实验A", "实验B", "互斥级别", "干扰机制", "归因风险"], rows,
            widths=[10, 14, 10, 10, 10, 72, 42],
            title=f"{ENTITY} · 附件02 多实验互斥规则矩阵（16对）",
            notes=["口径：强互斥要求原则上零共同暴露；软互斥允许小规模重叠但必须量化并标注。本表只提供规则，不给出本轮污染结果。"])
ws2 = wb.create_sheet("污染分级阈值")
threshold_rows = [
    ["重叠用户", "同时出现在实验A与实验B分配快照中的去重用户数", "pair级", "由用户×实验证据复算"],
    ["重叠系数", "重叠用户 ÷ min(实验A暴露用户,实验B暴露用户)", "比例，6位小数", "衡量较小实验被侵蚀程度"],
    ["期望重叠用户", "实验A暴露用户 × 实验B暴露用户 ÷ 域内快照用户", "用户，4位小数", "独立随机分配下的基准"],
    ["重叠lift", "重叠用户 ÷ 期望重叠用户", "比例，6位小数", "识别结构性共分配"],
    ["强互斥高污染", "重叠系数≥0.350000，或重叠用户≥20，或lift≥1.500000且重叠用户≥10", "任一满足", "触发暂停或重切"],
    ["强互斥中污染", "未达高污染，但重叠系数≥0.150000或重叠用户≥8", "任一满足", "触发降权"],
    ["软互斥中污染", "重叠系数≥0.250000或重叠用户≥12", "任一满足", "触发降权"],
    ["低污染", "重叠用户>0但未达中污染", "全部满足", "监控标注"],
    ["无污染", "重叠用户=0", "硬条件", "保持互斥"],
]
write_table(ws2, 1, ["指标/等级", "计算或触发口径", "精度/条件", "用途"], threshold_rows,
            widths=[20, 86, 22, 42], title=f"{ENTITY} · 附件02 污染分级阈值")
ws3 = wb.create_sheet("处置动作矩阵")
action_rows = [
    ["高污染", "bucket重叠宽度≥8", "重切流量", "为低优先级实验启用独立salt和互斥bucket段", "T+1低峰"],
    ["高污染", "bucket重叠宽度<8或无结构冲突", "暂停低优先级实验", "停止新增流量，保留已曝光用户只读观察", "T+0 12:00前"],
    ["中污染", "任意", "降权低优先级实验", "低优先级实验配置流量降至60%，并登记bucket修复任务", "T+0 18:00前"],
    ["低污染", "任意", "监控标注", "不中断实验，指标解读标注污染窗口与重叠用户", "T+1复核"],
    ["无污染", "任意", "保持互斥", "维持当前配置，下一轮例检", "例行"],
]
write_table(ws3, 1, ["污染等级", "结构条件", "pair处置动作", "执行要求", "时限"], action_rows,
            widths=[12, 30, 20, 74, 20], title=f"{ENTITY} · 附件02 污染处置动作矩阵")
ws4 = wb.create_sheet("流量争夺口径")
traffic_rows = [
    ["污染暴露用户", "实验E的暴露用户中，同时暴露于至少一个互斥规则邻居实验的用户数", "用户"],
    ["清洁用户", "实验E暴露用户-污染暴露用户", "用户"],
    ["污染暴露率", "污染暴露用户 ÷ 实验E暴露用户", "比例，6位小数"],
    ["清洁样本缺口", "清洁用户-最低清洁样本", "用户"],
    ["污染收入当量", "污染暴露用户 ÷ 实验E暴露用户 × 观察期收入 ÷ 10000", "万元，2位小数；仅表示测量风险当量"],
]
write_table(ws4, 1, ["指标", "计算口径", "单位/精度"], traffic_rows,
            widths=[20, 100, 36], title=f"{ENTITY} · 附件02 流量争夺分析口径")
wb.save(os.path.join(ATT, "附件02_互斥规则与污染分级处置矩阵.xlsx"))
print("att02 done")

# ============================================================
# 六、附件03 用户实验曝光明细快照
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "用户实验曝光明细"
rows = []
for x in exposure_rows:
    rows.append([x["exposure_id"], x["user_id"], x["segment"], x["experiment_id"], x["experiment_name"],
                 x["salt"], x["bucket"], x["variant"], x["first_seen"], x["events"], x["app_version"],
                 x["entry_source"], x["locator"]])
write_table(ws, 1,
            ["曝光编号", "用户ID", "用户分层", "实验ID", "实验名称", "哈希salt", "bucket", "变体", "首次曝光时间",
             "曝光事件数", "APP版本", "入口来源", "证据位置"],
            rows, fmts={7: INT_FMT, 9: DATETIME_FMT, 10: INT_FMT},
            widths=[12, 12, 10, 10, 22, 18, 10, 10, 18, 10, 12, 14, 30],
            title=f"{ENTITY} · 附件03 用户×实验曝光明细快照（{len(exposure_rows)}行）",
            notes=["口径：一行表示一个用户进入一个实验的分配事实；本表不预计算pair重叠、污染等级或处置建议。"])
ws2 = wb.create_sheet("域内用户目录")
user_rows = []
for u in users:
    user_rows.append([u["user_id"], u["segment"], u["device"], u["cohort"], u["entry_source"], "快照内活跃用户"])
write_table(ws2, 1, ["用户ID", "用户分层", "设备", "周 cohort", "入口来源", "快照状态"], user_rows,
            widths=[12, 10, 12, 12, 14, 18], title=f"{ENTITY} · 附件03 域内用户目录（200人）")
ws3 = wb.create_sheet("快照提取质量控制")
qc_rows = [
    ["域内快照用户", TOTAL_USERS, "人", "用户目录计数"],
    ["用户×实验分配记录", len(exposure_rows), "行", "曝光明细行数；不是去重用户数"],
    ["快照时间", SNAPSHOT_TIME, "时间", "分配与配置冻结时点"],
]
write_table(ws3, 1, ["指标", "数值", "单位", "说明"], qc_rows,
            fmts={2: INT_FMT}, widths=[24, 16, 10, 72], title=f"{ENTITY} · 附件03 快照提取质量控制")
ws3.cell(row=6, column=2).value = SNAPSHOT_TIME
ws3.cell(row=6, column=2).number_format = DATETIME_FMT
wb.save(os.path.join(ATT, "附件03_用户实验曝光明细快照.xlsx"))
print("att03 done")

# ============================================================
# 七、附件04 bucket分配与哈希配置台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "变体bucket配置"
rows = []
for e in EXPERIMENTS:
    for variant, s, en in [("对照组", e["control_start"], e["control_end"]), ("实验组", e["treatment_start"], e["treatment_end"] )]:
        rows.append([e["eid"], e["name"], e["salt"], variant, s, en, en - s + 1,
                     f"user_id+{e['salt']}", "实验平台bucket配置表"])
write_table(ws, 1,
            ["实验ID", "实验名称", "哈希salt", "变体", "起始bucket", "结束bucket", "bucket宽度", "hash键", "配置来源"],
            rows, fmts={5: INT_FMT, 6: INT_FMT, 7: INT_FMT}, widths=[10, 22, 18, 10, 12, 12, 12, 28, 24],
            title=f"{ENTITY} · 附件04 变体bucket分配配置（24段）",
            notes=["口径：bucket范围为闭区间；同salt实验复用重叠bucket段会形成结构化共分配风险。本表不给出冲突结论。"])
ws2 = wb.create_sheet("hash salt登记")
salt_rows = []
for salt in SALTS:
    ids = [e["eid"] for e in EXPERIMENTS if e["salt"] == salt]
    salt_rows.append([salt, len(ids), "、".join(ids), "用户ID哈希", "同一用户在同一salt下只有一个bucket值"])
write_table(ws2, 1, ["哈希salt", "使用实验数", "实验ID列表", "hash对象", "一致性说明"], salt_rows,
            fmts={2: INT_FMT}, widths=[18, 12, 48, 18, 66], title=f"{ENTITY} · 附件04 hash salt登记")
ws3 = wb.create_sheet("bucket治理规则")
bucket_rules = [
    ["闭区间", "起始bucket与结束bucket均包含在分配范围内"],
    ["同salt冲突", "同一salt下两个实验的任一变体bucket段重叠，即进入候选冲突检测"],
    ["同向重叠", "对照组-对照组或实验组-实验组bucket重叠，会造成同向分配相关"],
    ["反向重叠", "对照组-实验组或实验组-对照组bucket重叠，会造成反向分配相关"],
    ["跨salt", "不同salt不作结构化bucket冲突判定，但仍需用用户级共同暴露检测互斥污染"],
]
write_table(ws3, 1, ["规则", "定义"], bucket_rules,
            widths=[18, 110], title=f"{ENTITY} · 附件04 bucket治理规则")
wb.save(os.path.join(ATT, "附件04_bucket分配与哈希配置台账.xlsx"))
print("att04 done")

# ============================================================
# 八、附件05 实验处置约束与业务指标台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "处置约束"
rows = []
for e in EXPERIMENTS:
    freeze = "交易锁定不可暂停" if e["can_pause"] == "否" else "常规审批后可暂停"
    rows.append([e["eid"], e["name"], e["owner"], e["priority"], e["can_pause"], e["can_rerandomize"],
                 e["min_clean"], freeze, "重切需T+1低峰", "实验平台负责人+业务owner" if e["priority"] <= 2 else "实验平台负责人",
                 f"constraint/{e['eid']}"])
write_table(ws, 1,
            ["实验ID", "实验名称", "业务owner", "业务优先级", "允许暂停", "允许重切", "最低清洁样本", "暂停约束", "重切约束", "审批链", "证据位置"],
            rows, fmts={4: INT_FMT, 7: INT_FMT}, widths=[10, 22, 16, 10, 10, 10, 12, 28, 24, 32, 24],
            title=f"{ENTITY} · 附件05 实验处置约束台账")
ws2 = wb.create_sheet("业务指标输入")
perf_rows = []
for t in traffic_records:
    perf_rows.append([t["eid"], t["name"], t["observed_users"], t["orders"], t["revenue_yuan"],
                      performance[t["eid"]]["guardrail_cases"], t["primary_metric"], t["guardrail"], "实验指标宽表"])
write_table(ws2, 1,
            ["实验ID", "实验名称", "观察暴露用户", "观察订单量", "观察收入元", "护栏事件数", "主指标", "护栏指标", "指标来源"],
            perf_rows, fmts={3: INT_FMT, 4: INT_FMT, 5: NUM2_FMT, 6: INT_FMT}, widths=[10, 22, 12, 12, 14, 12, 20, 18, 20],
            title=f"{ENTITY} · 附件05 观察窗口业务指标输入",
            notes=["口径：订单量和收入是实验测量对象，不用于判断污染有无；污染收入当量只表示测量风险规模，不代表实际损失。"])
ws3 = wb.create_sheet("处置日历")
calendar_rows = [
    ["T+0 12:00", "暂停类处置截止", "暂停低优先级实验新增流量"],
    ["T+0 18:00", "降权类处置截止", "目标流量降至配置流量60%"],
    ["T+1 02:00", "重切低峰窗口", "独立salt与互斥bucket段切换"],
    ["T+1 09:00", "复核快照", "复核SRM、空桶、重叠用户和清洁样本"],
]
write_table(ws3, 1, ["时点", "节点", "要求"], calendar_rows,
            widths=[16, 24, 86], title=f"{ENTITY} · 附件05 处置执行日历")
wb.save(os.path.join(ATT, "附件05_实验处置约束与业务指标台账.xlsx"))
print("att05 done")

# ============================================================
# 九、交付物：并行实验互斥污染与流量争夺监控报告（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "监控结论总览"
ws_pair = wb.create_sheet("互斥污染pair明细")
ws_bucket = wb.create_sheet("bucket冲突检测")
ws_traffic = wb.create_sheet("流量争夺分析")
ws_matrix = wb.create_sheet("实验间干扰矩阵")
ws_action = wb.create_sheet("处置建议台账")
ws_umap = wb.create_sheet("用户实验分配矩阵")
ws_expo = wb.create_sheet("用户曝光证据")
ws_report = wb.create_sheet("监控报告与后续动作")

EXPO_FIRST = 4
EXPO_LAST = EXPO_FIRST + len(exposure_rows) - 1
MATRIX_FIRST = 4
MATRIX_LAST = MATRIX_FIRST + TOTAL_USERS - 1
PAIR_FIRST = 4
PAIR_LAST = PAIR_FIRST + len(pair_records) - 1
BUCKET_FIRST = 4
BUCKET_LAST = BUCKET_FIRST + len(bucket_candidates) - 1
TRAFFIC_FIRST = 4
TRAFFIC_LAST = TRAFFIC_FIRST + len(traffic_records) - 1
ACTION_FIRST = 4
ACTION_LAST = ACTION_FIRST + len(action_records) - 1

# ---- 用户曝光证据 ----
expo_headers = ["曝光编号", "用户ID", "用户分层", "实验ID", "实验名称", "哈希salt", "bucket", "变体", "首次曝光时间",
                "曝光事件数", "APP版本", "入口来源", "证据位置"]
for c, h in enumerate(expo_headers, 1):
    put(ws_expo, 3, c, h, bold=True, fill=HDR_FILL)
ws_expo.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 用户×实验曝光证据").font = TITLE_FONT
ws_expo.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(expo_headers))
for r, x in enumerate(exposure_rows, EXPO_FIRST):
    vals = [x["exposure_id"], x["user_id"], x["segment"], x["experiment_id"], x["experiment_name"], x["salt"],
            x["bucket"], x["variant"], x["first_seen"], x["events"], x["app_version"], x["entry_source"], x["locator"]]
    for c, val in enumerate(vals, 1):
        fmt = INT_FMT if c in {7, 10} else DATETIME_FMT if c == 9 else None
        put(ws_expo, r, c, val, fmt=fmt)
autowidth(ws_expo, [12, 12, 10, 10, 22, 18, 10, 10, 18, 10, 12, 14, 30])
wrap_all(ws_expo)

# ---- 用户实验分配矩阵 ----
matrix_headers = ["用户ID", "用户分层"] + EXP_IDS + ["并行实验数", "规则污染标记"]
for c, h in enumerate(matrix_headers, 1):
    put(ws_umap, 3, c, h, bold=True, fill=HDR_FILL)
ws_umap.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 用户实验分配矩阵").font = TITLE_FONT
ws_umap.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(matrix_headers))
exp_matrix_col = {eid: 3 + i for i, eid in enumerate(EXP_IDS)}
load_col = 3 + len(EXP_IDS)
contam_col = load_col + 1
load_col_letter = get_column_letter(load_col)

def flag_range(eid):
    col = get_column_letter(exp_matrix_col[eid])
    return f"'用户实验分配矩阵'!${col}${MATRIX_FIRST}:${col}${MATRIX_LAST}"

for r, user in enumerate(users, MATRIX_FIRST):
    u = user["idx"]
    put(ws_umap, r, 1, user["user_id"])
    put(ws_umap, r, 2, user["segment"])
    for eid in EXP_IDS:
        col = exp_matrix_col[eid]
        col_letter = get_column_letter(col)
        cache = 1 if u in assignments[eid] else 0
        formula = (f"=IF(COUNTIFS('用户曝光证据'!$B${EXPO_FIRST}:$B${EXPO_LAST},$A{r},"
                   f"'用户曝光证据'!$D${EXPO_FIRST}:$D${EXPO_LAST},{col_letter}$3)>0,1,0)")
        put(ws_umap, r, col, (formula, cache), fmt=INT_FMT)
    put(ws_umap, r, load_col, (f"=SUM(C{r}:{get_column_letter(load_col - 1)}{r})", user_load[u]), fmt=INT_FMT)
    terms = []
    for rp in pair_records:
        ca = get_column_letter(exp_matrix_col[rp["a"]])
        cb = get_column_letter(exp_matrix_col[rp["b"]])
        terms.append(f"AND({ca}{r}=1,{cb}{r}=1)")
    contaminated_cache = 1 if u in contaminated_users else 0
    put(ws_umap, r, contam_col, (f"=IF(OR({','.join(terms)}),1,0)", contaminated_cache), fmt=INT_FMT)
autowidth(ws_umap, [12, 10] + [9] * len(EXP_IDS) + [12, 12])
wrap_all(ws_umap)

# ---- bucket冲突检测 ----
bucket_headers = ["pair_key", "实验A", "实验B", "哈希salt", "A对照起", "A对照止", "A实验起", "A实验止",
                  "B对照起", "B对照止", "B实验起", "B实验止", "同向重叠宽度", "反向重叠宽度",
                  "重叠bucket宽度", "冲突等级", "是否冲突", "冲突说明"]
for c, h in enumerate(bucket_headers, 1):
    put(ws_bucket, 3, c, h, bold=True, fill=HDR_FILL)
ws_bucket.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} bucket冲突检测").font = TITLE_FONT
ws_bucket.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(bucket_headers))
for r, bc in enumerate(bucket_candidates, BUCKET_FIRST):
    same_formula = (f"=MAX(0,MIN(F{r},J{r})-MAX(E{r},I{r})+1)+MAX(0,MIN(H{r},L{r})-MAX(G{r},K{r})+1)")
    cross_formula = (f"=MAX(0,MIN(F{r},L{r})-MAX(E{r},K{r})+1)+MAX(0,MIN(H{r},J{r})-MAX(G{r},I{r})+1)")
    vals = [
        bc["pair_key"], bc["a"], bc["b"], bc["salt"], bc["a_control_start"], bc["a_control_end"],
        bc["a_treatment_start"], bc["a_treatment_end"], bc["b_control_start"], bc["b_control_end"],
        bc["b_treatment_start"], bc["b_treatment_end"],
        (same_formula, bc["same_width"]), (cross_formula, bc["cross_width"]),
        (f"=M{r}+N{r}", bc["width"]),
        (f"=IF(O{r}=0,\"无冲突\",IF(O{r}>=10,\"高冲突\",IF(O{r}>=5,\"中冲突\",\"低冲突\")))", bc["level"]),
        (f"=IF(O{r}>0,\"是\",\"否\")", bc["is_conflict"]),
        f"同向{bc['same_width']}桶、反向{bc['cross_width']}桶；同salt复用需检测分配相关性",
    ]
    for c, val in enumerate(vals, 1):
        fmt = INT_FMT if c in set(range(5, 16)) else None
        put(ws_bucket, r, c, val, fmt=fmt)
autowidth(ws_bucket, [14, 9, 9, 18] + [10] * 8 + [12, 12, 12, 12, 10, 52])
wrap_all(ws_bucket)

# ---- 互斥污染pair明细 ----
pair_headers = ["pair_key", "规则编号", "实验A", "实验B", "互斥级别", "干扰机制", "A暴露用户", "B暴露用户",
                "重叠用户", "较小暴露用户", "重叠系数", "期望重叠用户", "重叠lift", "bucket重叠宽度",
                "污染等级", "A优先级", "B优先级", "低优先级实验", "pair处置动作", "执行要点", "证据定位"]
for c, h in enumerate(pair_headers, 1):
    put(ws_pair, 3, c, h, bold=True, fill=HDR_FILL)
ws_pair.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 互斥污染pair明细").font = TITLE_FONT
ws_pair.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(pair_headers))
for r, p in enumerate(pair_records, PAIR_FIRST):
    range_a, range_b = flag_range(p["a"]), flag_range(p["b"])
    vals = [
        p["pair_key"], p["rule_id"], p["a"], p["b"], p["level"], p["mechanism"],
        (f"=SUM({range_a})", p["exposure_a"]),
        (f"=SUM({range_b})", p["exposure_b"]),
        (f"=SUMPRODUCT({range_a},{range_b})", p["overlap_users"]),
        (f"=MIN(G{r},H{r})", p["smaller"]),
        (f"=IF(J{r}=0,0,ROUND(I{r}/J{r},6))", p["coeff"]),
        (f"=ROUND(G{r}*H{r}/{TOTAL_USERS},4)", round(p["expected_overlap"], 4)),
        (f"=IF(L{r}=0,0,ROUND(I{r}/L{r},6))", p["lift"]),
        (f"=IFERROR(VLOOKUP(A{r},'bucket冲突检测'!$A${BUCKET_FIRST}:$O${BUCKET_LAST},15,0),0)", p["bucket_width"]),
        (f"=IF(I{r}=0,\"无污染\",IF(E{r}=\"强互斥\",IF(OR(K{r}>=0.35,I{r}>=20,AND(M{r}>=1.5,I{r}>=10)),\"高污染\",IF(OR(K{r}>=0.15,I{r}>=8),\"中污染\",\"低污染\")),IF(OR(K{r}>=0.25,I{r}>=12),\"中污染\",\"低污染\")))", p["severity"]),
        EXP[p["a"]]["priority"], EXP[p["b"]]["priority"],
        (f"=IF(P{r}>Q{r},C{r},D{r})", p["target"]),
        (f"=IF(I{r}=0,\"保持互斥\",IF(O{r}=\"高污染\",IF(N{r}>=8,\"重切流量\",\"暂停低优先级实验\"),IF(O{r}=\"中污染\",\"降权低优先级实验\",\"监控标注\")))", p["action"]),
        p["execution"], f"附件03曝光明细+附件04 {p['a']}/{p['b']} bucket段",
    ]
    for c, val in enumerate(vals, 1):
        fmt = None
        if c in {7, 8, 9, 10, 14, 16, 17}:
            fmt = INT_FMT
        elif c in {11, 13}:
            fmt = RATIO6_FMT
        elif c == 12:
            fmt = NUM4_FMT
        put(ws_pair, r, c, val, fmt=fmt)
autowidth(ws_pair, [14, 10, 9, 9, 10, 56, 10, 10, 10, 12, 12, 12, 10, 12, 10, 9, 9, 12, 18, 72, 34])
wrap_all(ws_pair)

# ---- 流量争夺分析 ----
traffic_headers = ["实验ID", "实验名称", "业务场景", "业务优先级", "计划流量%", "配置流量%", "观察暴露用户", "观察流量占比",
                   "配置-计划pp", "污染暴露用户", "污染暴露率", "清洁用户", "最低清洁样本", "清洁样本缺口",
                   "人均并行实验数", "结构化bucket冲突", "高污染pair数", "中污染pair数", "观察订单量", "观察收入元",
                   "污染订单当量", "污染收入当量万元", "流量争夺结论"]
for c, h in enumerate(traffic_headers, 1):
    put(ws_traffic, 3, c, h, bold=True, fill=HDR_FILL)
ws_traffic.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 流量争夺分析").font = TITLE_FONT
ws_traffic.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(traffic_headers))
for r, t in enumerate(traffic_records, TRAFFIC_FIRST):
    erange = flag_range(t["eid"])
    neighbor_expr = "+".join(flag_range(o) for o in t["neighbor_ids"]) if t["neighbor_ids"] else "0"
    pollution_formula = f"=SUMPRODUCT(({erange})*(({neighbor_expr})>0))" if t["neighbor_ids"] else "=0"
    vals = [
        t["eid"], t["name"], t["scene"], t["priority"], t["planned_share"], t["configured_share"],
        (f"=SUM({erange})", t["observed_users"]),
        (f"=ROUND(G{r}/{TOTAL_USERS},6)", t["observed_share"]),
        (f"=ROUND(F{r}-E{r},2)", t["allocation_gap_pp"]),
        (pollution_formula, t["polluted_users"]),
        (f"=IF(G{r}=0,0,ROUND(J{r}/G{r},6))", t["pollution_rate"]),
        (f"=G{r}-J{r}", t["clean_users"]),
        t["min_clean"],
        (f"=L{r}-M{r}", t["clean_gap"]),
        (f"=IF(G{r}=0,0,ROUND(SUMPRODUCT({erange},'用户实验分配矩阵'!${load_col_letter}${MATRIX_FIRST}:${load_col_letter}${MATRIX_LAST})/G{r},6))", t["avg_parallel"]),
        (f"=IF(COUNTIFS('bucket冲突检测'!$A${BUCKET_FIRST}:$A${BUCKET_LAST},\"*\"&A{r}&\"*\",'bucket冲突检测'!$Q${BUCKET_FIRST}:$Q${BUCKET_LAST},\"是\")>0,\"是\",\"否\")", t["struct_conflict"]),
        (f"=COUNTIFS('互斥污染pair明细'!$C${PAIR_FIRST}:$C${PAIR_LAST},A{r},'互斥污染pair明细'!$O${PAIR_FIRST}:$O${PAIR_LAST},\"高污染\")+COUNTIFS('互斥污染pair明细'!$D${PAIR_FIRST}:$D${PAIR_LAST},A{r},'互斥污染pair明细'!$O${PAIR_FIRST}:$O${PAIR_LAST},\"高污染\")", t["high_count"]),
        (f"=COUNTIFS('互斥污染pair明细'!$C${PAIR_FIRST}:$C${PAIR_LAST},A{r},'互斥污染pair明细'!$O${PAIR_FIRST}:$O${PAIR_LAST},\"中污染\")+COUNTIFS('互斥污染pair明细'!$D${PAIR_FIRST}:$D${PAIR_LAST},A{r},'互斥污染pair明细'!$O${PAIR_FIRST}:$O${PAIR_LAST},\"中污染\")", t["medium_count"]),
        t["orders"], t["revenue_yuan"],
        (f"=IF(G{r}=0,0,ROUND(J{r}*S{r}/G{r},2))", t["polluted_order_eq"]),
        (f"=IF(G{r}=0,0,ROUND(J{r}*T{r}/G{r}/10000,2))", t["polluted_revenue_wan"]),
        (f"=IF(AND(L{r}=0,Q{r}>0),\"清洁流量归零，需立即处置\",IF(N{r}<0,\"清洁样本不足\",IF(K{r}>=0.6,\"流量争夺高\",IF(K{r}>=0.3,\"流量争夺中\",\"流量争夺低\"))))", t["conclusion"]),
    ]
    for c, val in enumerate(vals, 1):
        fmt = None
        if c in {4, 7, 10, 12, 13, 14, 17, 18, 19}:
            fmt = INT_FMT
        elif c in {5, 6, 9, 20}:
            fmt = NUM2_FMT
        elif c in {8, 11, 15}:
            fmt = PCT6_FMT if c in {8, 11} else RATIO6_FMT
        elif c in {21, 22}:
            fmt = NUM2_FMT
        put(ws_traffic, r, c, val, fmt=fmt)
# 合计行
tr = TRAFFIC_LAST + 1
total_vals = ["合计", "", "", "",
              (f"=SUM(E{TRAFFIC_FIRST}:E{TRAFFIC_LAST})", sum(t["planned_share"] for t in traffic_records)),
              (f"=SUM(F{TRAFFIC_FIRST}:F{TRAFFIC_LAST})", sum(t["configured_share"] for t in traffic_records)),
              (f"=SUM(G{TRAFFIC_FIRST}:G{TRAFFIC_LAST})", assignment_rows_total), "",
              (f"=ROUND(F{tr}-E{tr},2)", sum(t["configured_share"] for t in traffic_records) - sum(t["planned_share"] for t in traffic_records)),
              (f"=SUM(J{TRAFFIC_FIRST}:J{TRAFFIC_LAST})", sum(t["polluted_users"] for t in traffic_records)), "",
              (f"=SUM(L{TRAFFIC_FIRST}:L{TRAFFIC_LAST})", sum(t["clean_users"] for t in traffic_records)),
              (f"=SUM(M{TRAFFIC_FIRST}:M{TRAFFIC_LAST})", sum(t["min_clean"] for t in traffic_records)),
              (f"=SUM(N{TRAFFIC_FIRST}:N{TRAFFIC_LAST})", sum(t["clean_gap"] for t in traffic_records)),
              "", "", "", "",
              (f"=SUM(S{TRAFFIC_FIRST}:S{TRAFFIC_LAST})", sum(t["orders"] for t in traffic_records)),
              (f"=SUM(T{TRAFFIC_FIRST}:T{TRAFFIC_LAST})", sum(t["revenue_yuan"] for t in traffic_records)),
              (f"=SUM(U{TRAFFIC_FIRST}:U{TRAFFIC_LAST})", polluted_order_total),
              (f"=SUM(V{TRAFFIC_FIRST}:V{TRAFFIC_LAST})", polluted_revenue_total), ""]
for c, val in enumerate(total_vals, 1):
    fmt = NUM2_FMT if c in {5, 6, 9, 20, 21, 22} else INT_FMT if c in {7, 10, 12, 13, 14, 19} else None
    put(ws_traffic, tr, c, val, fmt=fmt, bold=True)
autowidth(ws_traffic, [10, 22, 14, 10, 10, 10, 12, 12, 12, 12, 12, 10, 12, 12, 14, 14, 12, 12, 12, 14, 12, 14, 26])
wrap_all(ws_traffic)

# ---- 实验间干扰矩阵 ----
ws_matrix.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 实验间污染等级矩阵").font = TITLE_FONT
ws_matrix.merge_cells(start_row=1, start_column=1, end_row=1, end_column=13)
put(ws_matrix, 3, 1, "实验ID", bold=True, fill=HDR_FILL)
for j, eid in enumerate(EXP_IDS, 2):
    put(ws_matrix, 3, j, eid, bold=True, fill=HDR_FILL)
for i, row_eid in enumerate(EXP_IDS, 4):
    put(ws_matrix, i, 1, row_eid, bold=True)
    for j, col_eid in enumerate(EXP_IDS, 2):
        if row_eid == col_eid:
            cache = "—"
            formula = "=\"—\""
        else:
            key = pair_key(row_eid, col_eid)
            rec = next((x for x in pair_records if x["pair_key"] == key), None)
            cache = rec["severity"] if rec else "独立"
            formula = f"=IFERROR(VLOOKUP(\"{key}\",'互斥污染pair明细'!$A${PAIR_FIRST}:$U${PAIR_LAST},15,0),\"独立\")"
        put(ws_matrix, i, j, (formula, cache))
# 重叠用户矩阵
matrix2_title_row = 20
ws_matrix.cell(row=matrix2_title_row, column=1, value=f"{ENTITY} · {BATCH} 实验间重叠用户矩阵").font = TITLE_FONT
ws_matrix.merge_cells(start_row=matrix2_title_row, start_column=1, end_row=matrix2_title_row, end_column=13)
hdr2 = matrix2_title_row + 2
put(ws_matrix, hdr2, 1, "实验ID", bold=True, fill=HDR_FILL)
for j, eid in enumerate(EXP_IDS, 2):
    put(ws_matrix, hdr2, j, eid, bold=True, fill=HDR_FILL)
for ri, row_eid in enumerate(EXP_IDS, hdr2 + 1):
    put(ws_matrix, ri, 1, row_eid, bold=True)
    for j, col_eid in enumerate(EXP_IDS, 2):
        if row_eid == col_eid:
            cache = 0
            formula = "=0"
        else:
            key = pair_key(row_eid, col_eid)
            rec = next((x for x in pair_records if x["pair_key"] == key), None)
            cache = rec["overlap_users"] if rec else 0
            formula = f"=IFERROR(VLOOKUP(\"{key}\",'互斥污染pair明细'!$A${PAIR_FIRST}:$U${PAIR_LAST},9,0),0)"
        put(ws_matrix, ri, j, (formula, cache), fmt=INT_FMT)
legend_row = hdr2 + len(EXP_IDS) + 3
legend_rows = [
    ("高污染pair数", (f"=COUNTIF(B4:M15,\"高污染\")/2", severity_counts["高污染"]), "对", "矩阵对称，除以2"),
    ("中污染pair数", (f"=COUNTIF(B4:M15,\"中污染\")/2", severity_counts["中污染"]), "对", "矩阵对称，除以2"),
    ("低污染pair数", (f"=COUNTIF(B4:M15,\"低污染\")/2", severity_counts["低污染"]), "对", "矩阵对称，除以2"),
    ("无污染pair数", (f"=COUNTIF(B4:M15,\"无污染\")/2", severity_counts["无污染"]), "对", "矩阵对称，除以2"),
    ("规则pair计数闭合", (f"=IF(SUM(B{legend_row}:B{legend_row + 3})=16,\"闭合\",\"不闭合\")", "闭合"), "校验", "16对互斥规则"),
]
put(ws_matrix, legend_row - 1, 1, "等级", bold=True, fill=HDR_FILL)
put(ws_matrix, legend_row - 1, 2, "数量", bold=True, fill=HDR_FILL)
put(ws_matrix, legend_row - 1, 3, "单位", bold=True, fill=HDR_FILL)
put(ws_matrix, legend_row - 1, 4, "口径", bold=True, fill=HDR_FILL)
for rr, row in enumerate(legend_rows, legend_row):
    for c, val in enumerate(row, 1):
        put(ws_matrix, rr, c, val, fmt=INT_FMT if c == 2 and rr < legend_row + 4 else None)
autowidth(ws_matrix, [12] + [11] * 12 + [12, 12, 20])
wrap_all(ws_matrix)

# ---- 处置建议台账 ----
action_headers = ["实验ID", "实验名称", "业务owner", "业务优先级", "当前配置流量%", "高污染目标pair数", "中污染目标pair数",
                  "低污染目标pair数", "结构化bucket冲突", "实验级处置动作", "目标流量%", "执行窗口", "回退条件", "处置依据", "审批要求"]
for c, h in enumerate(action_headers, 1):
    put(ws_action, 3, c, h, bold=True, fill=HDR_FILL)
ws_action.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 处置建议台账").font = TITLE_FONT
ws_action.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(action_headers))
for r, a in enumerate(action_records, ACTION_FIRST):
    vals = [
        a["eid"], a["name"], a["owner"], a["priority"], a["configured_share"],
        (f"=COUNTIFS('互斥污染pair明细'!$R${PAIR_FIRST}:$R${PAIR_LAST},A{r},'互斥污染pair明细'!$O${PAIR_FIRST}:$O${PAIR_LAST},\"高污染\")", a["high_target"]),
        (f"=COUNTIFS('互斥污染pair明细'!$R${PAIR_FIRST}:$R${PAIR_LAST},A{r},'互斥污染pair明细'!$O${PAIR_FIRST}:$O${PAIR_LAST},\"中污染\")", a["medium_target"]),
        (f"=COUNTIFS('互斥污染pair明细'!$R${PAIR_FIRST}:$R${PAIR_LAST},A{r},'互斥污染pair明细'!$O${PAIR_FIRST}:$O${PAIR_LAST},\"低污染\")", a["low_target"]),
        (f"=IF(COUNTIFS('bucket冲突检测'!$A${BUCKET_FIRST}:$A${BUCKET_LAST},\"*\"&A{r}&\"*\",'bucket冲突检测'!$Q${BUCKET_FIRST}:$Q${BUCKET_LAST},\"是\")>0,\"是\",\"否\")", a["struct_conflict"]),
        (f"=IF(COUNTIFS('互斥污染pair明细'!$R${PAIR_FIRST}:$R${PAIR_LAST},A{r},'互斥污染pair明细'!$S${PAIR_FIRST}:$S${PAIR_LAST},\"暂停低优先级实验\")>0,\"暂停实验\",IF(COUNTIFS('互斥污染pair明细'!$R${PAIR_FIRST}:$R${PAIR_LAST},A{r},'互斥污染pair明细'!$S${PAIR_FIRST}:$S${PAIR_LAST},\"重切流量\")>0,\"重切流量\",IF(COUNTIFS('互斥污染pair明细'!$R${PAIR_FIRST}:$R${PAIR_LAST},A{r},'互斥污染pair明细'!$S${PAIR_FIRST}:$S${PAIR_LAST},\"降权低优先级实验\")>0,\"降权\",IF(COUNTIFS('互斥污染pair明细'!$R${PAIR_FIRST}:$R${PAIR_LAST},A{r},'互斥污染pair明细'!$S${PAIR_FIRST}:$S${PAIR_LAST},\"监控标注\")>0,\"监控标注\",\"保持观察\"))))", a["final_action"]),
        (f"=IF(J{r}=\"暂停实验\",0,IF(J{r}=\"重切流量\",MAX(10,E{r}-8),IF(J{r}=\"降权\",ROUND(E{r}*0.6,0),E{r})))", a["target_share"]),
        a["window"], a["rollback"], a["rationale"], a["approver"],
    ]
    for c, val in enumerate(vals, 1):
        fmt = INT_FMT if c in {4, 6, 7, 8, 11} else NUM2_FMT if c == 5 else None
        put(ws_action, r, c, val, fmt=fmt)
summary_start = ACTION_LAST + 3
put(ws_action, summary_start - 1, 1, "处置动作", bold=True, fill=HDR_FILL)
put(ws_action, summary_start - 1, 2, "实验数", bold=True, fill=HDR_FILL)
put(ws_action, summary_start - 1, 3, "口径", bold=True, fill=HDR_FILL)
for i, act in enumerate(["暂停实验", "重切流量", "降权", "监控标注", "保持观察"], summary_start):
    put(ws_action, i, 1, act)
    put(ws_action, i, 2, (f"=COUNTIF(J{ACTION_FIRST}:J{ACTION_LAST},\"{act}\")", final_action_counts[act]), fmt=INT_FMT)
    put(ws_action, i, 3, "实验级最终动作")
closure_row = summary_start + 5
put(ws_action, closure_row, 1, "动作计数闭合")
put(ws_action, closure_row, 2, (f"=IF(SUM(B{summary_start}:B{summary_start + 4})={TOTAL_EXPERIMENTS},\"闭合\",\"不闭合\")", "闭合"))
put(ws_action, closure_row, 3, "五类动作合计=12个实验")
autowidth(ws_action, [10, 22, 16, 10, 12, 14, 14, 14, 14, 16, 10, 34, 52, 76, 30])
wrap_all(ws_action)

# ---- 监控结论总览 ----
summary_rows = [
    ("并行实验数", (f"=COUNTA('流量争夺分析'!$A${TRAFFIC_FIRST}:$A${TRAFFIC_LAST})", TOTAL_EXPERIMENTS), "个", "同一流量域内运行中的实验"),
    ("快照用户", (f"=COUNTA('用户实验分配矩阵'!$A${MATRIX_FIRST}:$A${MATRIX_LAST})", TOTAL_USERS), "人", "观察窗口进入流量域的去重用户"),
    ("曝光分配记录", (f"=COUNTA('用户曝光证据'!$A${EXPO_FIRST}:$A${EXPO_LAST})", len(exposure_rows)), "行", "用户×实验分配记录"),
    ("有实验暴露用户", (f"=COUNTIF('用户实验分配矩阵'!${load_col_letter}${MATRIX_FIRST}:${load_col_letter}${MATRIX_LAST},\">0\")", TOTAL_USERS - load_counts[0]), "人", "并行实验数大于0"),
    ("并行2个及以上用户", (f"=COUNTIF('用户实验分配矩阵'!${load_col_letter}${MATRIX_FIRST}:${load_col_letter}${MATRIX_LAST},\">=2\")", sum(v for k, v in load_counts.items() if k >= 2)), "人", "同一用户进入至少2个实验"),
    ("并行3个及以上用户", (f"=COUNTIF('用户实验分配矩阵'!${load_col_letter}${MATRIX_FIRST}:${load_col_letter}${MATRIX_LAST},\">=3\")", sum(v for k, v in load_counts.items() if k >= 3)), "人", "同一用户进入至少3个实验"),
    ("人均并行实验数", ("=ROUND(B6/B5,6)", float(q6(D(assignment_rows_total) / D(TOTAL_USERS)))), "个/人", "曝光分配记录/快照用户"),
    ("互斥规则pair数", (f"=COUNTA('互斥污染pair明细'!$A${PAIR_FIRST}:$A${PAIR_LAST})", len(pair_records)), "对", "附件02定义的互斥规则"),
    ("高污染pair数", (f"=COUNTIF('互斥污染pair明细'!$O${PAIR_FIRST}:$O${PAIR_LAST},\"高污染\")", severity_counts["高污染"]), "对", "强/软互斥统一分级"),
    ("中污染pair数", (f"=COUNTIF('互斥污染pair明细'!$O${PAIR_FIRST}:$O${PAIR_LAST},\"中污染\")", severity_counts["中污染"]), "对", "强/软互斥统一分级"),
    ("低污染pair数", (f"=COUNTIF('互斥污染pair明细'!$O${PAIR_FIRST}:$O${PAIR_LAST},\"低污染\")", severity_counts["低污染"]), "对", "强/软互斥统一分级"),
    ("无污染pair数", (f"=COUNTIF('互斥污染pair明细'!$O${PAIR_FIRST}:$O${PAIR_LAST},\"无污染\")", severity_counts["无污染"]), "对", "重叠用户为0"),
    ("pair分级计数闭合", ("=IF(B11=B12+B13+B14+B15,\"闭合\",\"不闭合\")", "闭合"), "校验", "规则pair=高+中+低+无"),
    ("规则pair重叠用户项次", (f"=SUM('互斥污染pair明细'!$I${PAIR_FIRST}:$I${PAIR_LAST})", overlap_user_hits), "项次", "同一用户可在多个pair重复计数"),
    ("去重污染暴露用户", (f"=SUM('用户实验分配矩阵'!${get_column_letter(contam_col)}${MATRIX_FIRST}:${get_column_letter(contam_col)}${MATRIX_LAST})", len(contaminated_users)), "人", "命中任一互斥规则pair重叠"),
    ("污染用户覆盖率", ("=ROUND(B18/B5,6)", pct6_ratio(len(contaminated_users), TOTAL_USERS)), "比例", "去重污染暴露用户/快照用户"),
    ("bucket候选pair数", (f"=COUNTA('bucket冲突检测'!$A${BUCKET_FIRST}:$A${BUCKET_LAST})", len(bucket_candidates)), "对", "同salt全部实验两两组合"),
    ("bucket冲突pair数", (f"=COUNTIF('bucket冲突检测'!$Q${BUCKET_FIRST}:$Q${BUCKET_LAST},\"是\")", bucket_conflict_total), "对", "重叠bucket宽度>0"),
    ("高冲突pair数", (f"=COUNTIF('bucket冲突检测'!$P${BUCKET_FIRST}:$P${BUCKET_LAST},\"高冲突\")", bucket_conflict_counts["高冲突"]), "对", "重叠宽度≥10"),
    ("中冲突pair数", (f"=COUNTIF('bucket冲突检测'!$P${BUCKET_FIRST}:$P${BUCKET_LAST},\"中冲突\")", bucket_conflict_counts["中冲突"]), "对", "重叠宽度5-9"),
    ("低冲突pair数", (f"=COUNTIF('bucket冲突检测'!$P${BUCKET_FIRST}:$P${BUCKET_LAST},\"低冲突\")", bucket_conflict_counts["低冲突"]), "对", "重叠宽度1-4"),
    ("bucket冲突计数闭合", ("=IF(B21=B22+B23+B24,\"闭合\",\"不闭合\")", "闭合"), "校验", "冲突pair=高+中+低"),
    ("计划流量合计", (f"=SUM('流量争夺分析'!$E${TRAFFIC_FIRST}:$E${TRAFFIC_LAST})", sum(t["planned_share"] for t in traffic_records)), "%", "12个实验计划流量直接相加"),
    ("配置流量合计", (f"=SUM('流量争夺分析'!$F${TRAFFIC_FIRST}:$F${TRAFFIC_LAST})", sum(t["configured_share"] for t in traffic_records)), "%", "12个实验当前配置流量直接相加"),
    ("配置超出计划", ("=ROUND(B27-B26,2)", sum(t["configured_share"] for t in traffic_records) - sum(t["planned_share"] for t in traffic_records)), "pp", "配置流量合计-计划流量合计"),
    ("实验暴露分配总数", (f"=SUM('流量争夺分析'!$G${TRAFFIC_FIRST}:$G${TRAFFIC_LAST})", assignment_rows_total), "行", "各实验暴露用户合计，与曝光记录对应"),
    ("分配计数勾稽差", ("=B6-B29", 0), "行", "曝光分配记录-实验暴露分配总数，应为0"),
    ("污染暴露用户合计", (f"=SUM('流量争夺分析'!$J${TRAFFIC_FIRST}:$J${TRAFFIC_LAST})", sum(t["polluted_users"] for t in traffic_records)), "实验视角人", "实验视角可重复计数"),
    ("清洁用户合计", (f"=SUM('流量争夺分析'!$L${TRAFFIC_FIRST}:$L${TRAFFIC_LAST})", sum(t["clean_users"] for t in traffic_records)), "实验视角人", "实验视角可重复计数"),
    ("实验视角计数勾稽差", ("=B29-B31-B32", 0), "行", "暴露分配总数=污染暴露+清洁用户"),
    ("暂停实验数", (f"=COUNTIF('处置建议台账'!$J${ACTION_FIRST}:$J${ACTION_LAST},\"暂停实验\")", final_action_counts["暂停实验"]), "个", "实验级最终动作"),
    ("重切流量数", (f"=COUNTIF('处置建议台账'!$J${ACTION_FIRST}:$J${ACTION_LAST},\"重切流量\")", final_action_counts["重切流量"]), "个", "实验级最终动作"),
    ("降权实验数", (f"=COUNTIF('处置建议台账'!$J${ACTION_FIRST}:$J${ACTION_LAST},\"降权\")", final_action_counts["降权"]), "个", "实验级最终动作"),
    ("监控标注数", (f"=COUNTIF('处置建议台账'!$J${ACTION_FIRST}:$J${ACTION_LAST},\"监控标注\")", final_action_counts["监控标注"]), "个", "实验级最终动作"),
    ("保持观察数", (f"=COUNTIF('处置建议台账'!$J${ACTION_FIRST}:$J${ACTION_LAST},\"保持观察\")", final_action_counts["保持观察"]), "个", "实验级最终动作"),
    ("处置动作计数闭合", ("=IF(B34+B35+B36+B37+B38=B4,\"闭合\",\"不闭合\")", "闭合"), "校验", "五类动作合计=12个实验"),
    ("污染收入当量合计", (f"=SUM('流量争夺分析'!$V${TRAFFIC_FIRST}:$V${TRAFFIC_LAST})", polluted_revenue_total), "万元", "测量风险当量，不代表实际损失"),
    ("暂停实验收入当量", (f"=SUMIFS('流量争夺分析'!$V${TRAFFIC_FIRST}:$V${TRAFFIC_LAST},'处置建议台账'!$J${ACTION_FIRST}:$J${ACTION_LAST},\"暂停实验\")", revenue_by_action["暂停实验"]), "万元", "按最终动作分组"),
    ("重切流量收入当量", (f"=SUMIFS('流量争夺分析'!$V${TRAFFIC_FIRST}:$V${TRAFFIC_LAST},'处置建议台账'!$J${ACTION_FIRST}:$J${ACTION_LAST},\"重切流量\")", revenue_by_action["重切流量"]), "万元", "按最终动作分组"),
    ("降权实验收入当量", (f"=SUMIFS('流量争夺分析'!$V${TRAFFIC_FIRST}:$V${TRAFFIC_LAST},'处置建议台账'!$J${ACTION_FIRST}:$J${ACTION_LAST},\"降权\")", revenue_by_action["降权"]), "万元", "按最终动作分组"),
    ("监控标注收入当量", (f"=SUMIFS('流量争夺分析'!$V${TRAFFIC_FIRST}:$V${TRAFFIC_LAST},'处置建议台账'!$J${ACTION_FIRST}:$J${ACTION_LAST},\"监控标注\")", revenue_by_action["监控标注"]), "万元", "按最终动作分组"),
    ("保持观察收入当量", (f"=SUMIFS('流量争夺分析'!$V${TRAFFIC_FIRST}:$V${TRAFFIC_LAST},'处置建议台账'!$J${ACTION_FIRST}:$J${ACTION_LAST},\"保持观察\")", revenue_by_action["保持观察"]), "万元", "按最终动作分组"),
    ("金额勾稽差", ("=ROUND(B40-SUM(B41:B45),2)", Decimal("0.00")), "万元", "合计-五类动作分项合计，应为0.00"),
    ("金额分项闭合", ("=IF(B46=0,\"闭合\",\"不闭合\")", "闭合"), "校验", "污染收入当量分项闭合"),
]
for c, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws_sum, 3, c, h, bold=True, fill=HDR_FILL)
ws_sum.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 监控结论总览").font = TITLE_FONT
ws_sum.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ri, row in enumerate(summary_rows, 4):
    for c, val in enumerate(row, 1):
        fmt = None
        if c == 2 and isinstance(val, tuple):
            if ri in {19, 42, 43, 44, 45, 46}:
                fmt = PCT6_FMT if ri == 19 else NUM2_FMT
            elif ri in {25, 26, 27, 40, 41, 42, 43, 44, 45, 46, 47}:
                fmt = NUM2_FMT
            elif ri == 10:
                fmt = RATIO6_FMT
            elif isinstance(val[1], int):
                fmt = INT_FMT
        put(ws_sum, ri, c, val, fmt=fmt)
autowidth(ws_sum, [30, 18, 16, 86])
wrap_all(ws_sum)

# ---- 监控报告与后续动作 ----
fmt_money = lambda x: f"{q2(x):.2f}"
report_rows = [
    ["批次结论", f"{TRAFFIC_DOMAIN}并行运行{len(EXPERIMENTS)}个实验，快照用户{TOTAL_USERS}人，用户×实验分配记录{len(exposure_rows)}行；人均并行{q6(D(assignment_rows_total) / D(TOTAL_USERS)):.6f}个实验。", "监控结论总览"],
    ["互斥污染", f"16对互斥规则中：高污染{severity_counts['高污染']}对、中污染{severity_counts['中污染']}对、低污染{severity_counts['低污染']}对、无污染{severity_counts['无污染']}对；去重污染暴露用户{len(contaminated_users)}人，覆盖率{pct6_percent(len(contaminated_users), TOTAL_USERS)}。", "互斥污染pair明细"],
    ["bucket冲突", f"同salt候选pair {len(bucket_candidates)}对，发现冲突{bucket_conflict_total}对：高冲突{bucket_conflict_counts['高冲突']}对、中冲突{bucket_conflict_counts['中冲突']}对、低冲突{bucket_conflict_counts['低冲突']}对；冲突计数闭合。", "bucket冲突检测"],
    ["流量争夺", f"计划流量合计{sum(t['planned_share'] for t in traffic_records)}%，配置流量合计{sum(t['configured_share'] for t in traffic_records)}%，超出{sum(t['configured_share'] for t in traffic_records) - sum(t['planned_share'] for t in traffic_records)}pp；实验视角污染暴露{sum(t['polluted_users'] for t in traffic_records)}人、清洁用户{sum(t['clean_users'] for t in traffic_records)}人，计数勾稽差0。", "流量争夺分析"],
    ["干扰矩阵", "污染等级矩阵和重叠用户矩阵覆盖12×12全部实验组合；矩阵对称计数除以2后与16对规则pair闭合。", "实验间干扰矩阵"],
    ["处置建议", f"实验级最终动作：暂停实验{final_action_counts['暂停实验']}个、重切流量{final_action_counts['重切流量']}个、降权{final_action_counts['降权']}个、监控标注{final_action_counts['监控标注']}个、保持观察{final_action_counts['保持观察']}个；动作计数闭合。", "处置建议台账"],
    ["测量收入当量", f"污染收入当量合计{fmt_money(polluted_revenue_total)}万元；按暂停/重切/降权/监控/观察五类动作分项合计闭合，金额勾稽差0.00万元。", "监控结论总览"],
    ["后续动作", "先执行暂停与降权以停止新增污染，再在T+1低峰重切高冲突bucket；重切后复核SRM、空桶、用户重叠和清洁样本缺口。", "处置建议台账"],
    ["区隔说明", "本题是同一流量域多实验并行互斥污染监控；不是大促小时级实时分流稳定性/SRM漂移/护栏熔断，也不是长周期周度成熟度、样本流失或外部冲击巡检。", "流量域与观察窗口"],
]
write_table(ws_report, 1, ["监控主题", "结论与动作", "依据位置"], report_rows,
            widths=[18, 128, 36], title=f"{ENTITY} · {BATCH} 监控报告与后续动作",
            notes=[f"出具主体：{LEGAL_ENTITY}实验平台治理组；快照时间{SNAPSHOT_TIME.strftime('%Y-%m-%d %H:%M')}。"])

deliverable_name = f"{ENTITY}_2026-04并行实验互斥污染与流量争夺监控报告.xlsx"
deliverable_path = os.path.join(DEL, deliverable_name)
expected_cache = save_with_cache(wb, deliverable_path)
formula_errors = verify_formula_cache(deliverable_path, expected_cache)
assert not formula_errors, formula_errors[:8]

# 所有带 <f> 的公式格都必须有缓存值。
ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
cached_formula_nodes = 0
with zipfile.ZipFile(deliverable_path) as zf:
    for fn in zf.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root = ET.fromstring(zf.read(fn))
            for c_el in root.iter(f"{{{ns}}}c"):
                if c_el.find(f"{{{ns}}}f") is not None:
                    assert c_el.find(f"{{{ns}}}v") is not None, (fn, c_el.attrib)
                    cached_formula_nodes += 1
assert cached_formula_nodes == len(expected_cache), (cached_formula_nodes, len(expected_cache))
print(f"deliverable done: formulas={len(expected_cache)} cache_errors={len(formula_errors)}")


def validate_deliverable_semantics(path):
    """独立回读交付物缓存，复算矩阵、pair、bucket、流量、处置和勾稽。"""
    errors = []
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=True)
    wbf = openpyxl.load_workbook(path, data_only=False, read_only=True)
    wsm = wbv["用户实验分配矩阵"]
    wsp = wbv["互斥污染pair明细"]
    wsb = wbv["bucket冲突检测"]
    wst = wbv["流量争夺分析"]
    wsa = wbv["处置建议台账"]
    wss = wbv["监控结论总览"]
    wsx = wbv["实验间干扰矩阵"]

    user_by_row = {MATRIX_FIRST + i: users[i] for i in range(TOTAL_USERS)}
    for r, user in user_by_row.items():
        u = user["idx"]
        for eid in EXP_IDS:
            c = exp_matrix_col[eid]
            expv = 1 if u in assignments[eid] else 0
            if int(wsm.cell(r, c).value) != expv:
                errors.append(f"{user['user_id']} {eid} 分配矩阵缓存错误")
        if int(wsm.cell(r, load_col).value) != user_load[u]:
            errors.append(f"{user['user_id']} 并行实验数缓存错误")
        if int(wsm.cell(r, contam_col).value) != (1 if u in contaminated_users else 0):
            errors.append(f"{user['user_id']} 规则污染标记错误")

    for r, p in enumerate(pair_records, PAIR_FIRST):
        checks = [(7, p["exposure_a"]), (8, p["exposure_b"]), (9, p["overlap_users"]), (10, p["smaller"]), (14, p["bucket_width"])]
        for c, expv in checks:
            if int(wsp.cell(r, c).value) != expv:
                errors.append(f"{p['pair_key']} pair列{c}缓存错误")
        if abs(float(wsp.cell(r, 11).value) - p["coeff"]) > 1e-7:
            errors.append(f"{p['pair_key']} 重叠系数缓存错误")
        if abs(float(wsp.cell(r, 13).value) - p["lift"]) > 1e-7:
            errors.append(f"{p['pair_key']} lift缓存错误")
        if wsp.cell(r, 15).value != p["severity"]:
            errors.append(f"{p['pair_key']} 污染等级缓存错误")
        if wsp.cell(r, 18).value != p["target"]:
            errors.append(f"{p['pair_key']} 低优先级目标缓存错误")
        if wsp.cell(r, 19).value != p["action"]:
            errors.append(f"{p['pair_key']} pair动作缓存错误")

    for r, bc in enumerate(bucket_candidates, BUCKET_FIRST):
        for c, key in [(13, "same_width"), (14, "cross_width"), (15, "width")]:
            if int(wsb.cell(r, c).value) != bc[key]:
                errors.append(f"{bc['pair_key']} bucket列{c}缓存错误")
        if wsb.cell(r, 16).value != bc["level"] or wsb.cell(r, 17).value != bc["is_conflict"]:
            errors.append(f"{bc['pair_key']} bucket冲突等级/标记错误")

    for r, t in enumerate(traffic_records, TRAFFIC_FIRST):
        checks = [(7, t["observed_users"]), (10, t["polluted_users"]), (12, t["clean_users"]),
                  (14, t["clean_gap"]), (17, t["high_count"]), (18, t["medium_count"])]
        for c, expv in checks:
            if int(wst.cell(r, c).value) != expv:
                errors.append(f"{t['eid']} 流量列{c}缓存错误")
        if abs(float(wst.cell(r, 11).value) - t["pollution_rate"]) > 1e-7:
            errors.append(f"{t['eid']} 污染暴露率缓存错误")
        if q2(D(wst.cell(r, 21).value)) != q2(t["polluted_order_eq"]):
            errors.append(f"{t['eid']} 污染订单当量错误")
        if q2(D(wst.cell(r, 22).value)) != q2(t["polluted_revenue_wan"]):
            errors.append(f"{t['eid']} 污染收入当量错误")
        if wst.cell(r, 23).value != t["conclusion"]:
            errors.append(f"{t['eid']} 流量争夺结论错误")

    for r, a in enumerate(action_records, ACTION_FIRST):
        if int(wsa.cell(r, 6).value) != a["high_target"]:
            errors.append(f"{a['eid']} 高污染目标pair数错误")
        if wsa.cell(r, 10).value != a["final_action"]:
            errors.append(f"{a['eid']} 最终动作错误")
        if int(wsa.cell(r, 11).value) != a["target_share"]:
            errors.append(f"{a['eid']} 目标流量错误")

    # 干扰矩阵逐格复核。
    for i, row_eid in enumerate(EXP_IDS, 4):
        for j, col_eid in enumerate(EXP_IDS, 2):
            if row_eid == col_eid:
                expv = "—"
            else:
                key = pair_key(row_eid, col_eid)
                rec = next((x for x in pair_records if x["pair_key"] == key), None)
                expv = rec["severity"] if rec else "独立"
            if wsx.cell(i, j).value != expv:
                errors.append(f"污染矩阵{row_eid}/{col_eid}错误")
    hdr2 = 22
    for i, row_eid in enumerate(EXP_IDS, hdr2 + 1):
        for j, col_eid in enumerate(EXP_IDS, 2):
            if row_eid == col_eid:
                expv = 0
            else:
                key = pair_key(row_eid, col_eid)
                rec = next((x for x in pair_records if x["pair_key"] == key), None)
                expv = rec["overlap_users"] if rec else 0
            if int(wsx.cell(i, j).value) != expv:
                errors.append(f"重叠矩阵{row_eid}/{col_eid}错误")

    expected_summary = {
        "B4": TOTAL_EXPERIMENTS, "B5": TOTAL_USERS, "B6": len(exposure_rows),
        "B11": len(pair_records), "B12": severity_counts["高污染"], "B13": severity_counts["中污染"],
        "B14": severity_counts["低污染"], "B15": severity_counts["无污染"], "B17": overlap_user_hits,
        "B18": len(contaminated_users), "B20": len(bucket_candidates), "B21": bucket_conflict_total,
        "B29": assignment_rows_total, "B30": 0, "B33": 0,
        "B34": final_action_counts["暂停实验"], "B35": final_action_counts["重切流量"],
        "B36": final_action_counts["降权"], "B37": final_action_counts["监控标注"], "B38": final_action_counts["保持观察"],
    }
    for coord, expv in expected_summary.items():
        if int(wss[coord].value) != expv:
            errors.append(f"总览{coord}缓存错误")
    for coord in ["B16", "B25", "B39", "B47"]:
        if wss[coord].value != "闭合":
            errors.append(f"总览{coord}闭合标记错误")
    if q2(D(wss["B46"].value)) != Decimal("0.00"):
        errors.append("金额勾稽差不为0")
    expected_key_formulas = {
        ("监控结论总览", "B28"): "=ROUND(B27-B26,2)",
        ("监控结论总览", "B30"): "=B6-B29",
        ("监控结论总览", "B33"): "=B29-B31-B32",
        ("监控结论总览", "B46"): "=ROUND(B40-SUM(B41:B45),2)",
        ("互斥污染pair明细", "I4"): "=SUMPRODUCT('用户实验分配矩阵'!$C$4:$C$203,'用户实验分配矩阵'!$J$4:$J$203)",
        ("bucket冲突检测", "O4"): "=M4+N4",
    }
    for (sheet, coord), formula in expected_key_formulas.items():
        if wbf[sheet][coord].value != formula:
            errors.append(f"{sheet}!{coord} 关键公式漂移: {wbf[sheet][coord].value!r}")
    return errors


semantic_errors = validate_deliverable_semantics(deliverable_path)
assert not semantic_errors, semantic_errors[:10]
print(f"deliverable semantic validation: errors={len(semantic_errors)}")

# ============================================================
# 十、附件公式误存扫描、spec、TASK、docs、禁用词与 stats
# ============================================================
attachment_paths = sorted(os.path.join(ATT, f) for f in os.listdir(ATT) if f.endswith(".xlsx"))
assert len(attachment_paths) == 5
for p in attachment_paths:
    wb_check = openpyxl.load_workbook(p, data_only=False, read_only=True)
    accidental = []
    for wsx in wb_check.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    accidental.append(f"{wsx.title}!{cell.coordinate}")
    assert not accidental, f"{p} 存在意外公式单元格: {accidental[:5]}"

TODAY = date.today().isoformat()
attach_list = "；".join(os.path.basename(p) for p in attachment_paths)
planned_total = sum(t["planned_share"] for t in traffic_records)
configured_total = sum(t["configured_share"] for t in traffic_records)
polluted_experiment_view = sum(t["polluted_users"] for t in traffic_records)
clean_experiment_view = sum(t["clean_users"] for t in traffic_records)

prompt = f"""你是{ENTITY}实验平台治理组的资深实验运行质量监控专家。公司在 {TRAFFIC_DOMAIN} 同一流量域内并行运行12个实验，覆盖详情页、优惠券、推送、搜索权重、推荐位、结算、会员、价格、物流、新客引导和评价模块。请仅依据附件01-05，对2026-04-20至2026-04-22的用户×实验分配快照做多实验并行运行质量监控，并输出完整Excel报告。不要使用外部资料。

必须完成的工作：
1. 建立12个并行实验索引，核对业务场景、owner、业务优先级、计划流量%、配置流量%、主指标、护栏指标、最低清洁样本和处置约束。
2. 以200名域内快照用户×524行实验分配记录为基础，逐pair复算16对互斥规则的共同暴露用户、重叠系数、期望重叠用户和重叠lift。
3. 按附件02规则区分强互斥/软互斥，并判定高污染、中污染、低污染、无污染；禁止把重叠用户数简单相加后当成去重用户数。
4. 对同salt实验的全部候选pair做bucket冲突检测，区分同向重叠、反向重叠、重叠宽度与高/中/低冲突；跨salt pair不得误判为结构化bucket冲突。
5. 输出12×12实验间干扰矩阵，既给污染等级矩阵，也给重叠用户矩阵；矩阵计数必须与16对规则pair闭合。
6. 逐实验输出流量争夺分析：观察暴露用户、观察流量占比、配置-计划偏差、污染暴露用户、污染暴露率、清洁用户、清洁样本缺口、人均并行实验数、污染订单当量和污染收入当量。
7. 按低优先级实验承担处置的原则输出降权、暂停、重切流量、监控标注或保持观察建议，给出目标流量%、执行窗口、回退条件和审批要求。

硬性要求：所有计数必须可由附件复算；16对规则pair=高污染+中污染+低污染+无污染；同salt候选pair的冲突计数闭合；曝光分配记录=12个实验观察暴露用户合计；每个实验暴露用户=污染暴露用户+清洁用户；实验级处置动作计数=12；污染收入当量按暂停/重切/降权/监控/观察分项闭合，金额勾稽差=0.00万元。比例保留6位小数，金额用Decimal与ROUND_HALF_UP保留2位。交付物中关键汇总、pair重叠、bucket宽度、流量争夺、干扰矩阵、实验级处置和金额勾稽使用真实Excel公式，并保留可回读的计算结果。"""

steps = [
    "读取附件01实验登记、流量域与监控口径，锁定12个并行实验、200名快照用户、业务优先级和最低清洁样本。",
    "读取附件03用户×实验曝光明细，构建200×12用户实验分配矩阵，并核对524行分配记录闭合。",
    "读取附件02互斥规则，对16对规则pair复算共同暴露用户、重叠系数、期望重叠用户、重叠lift和污染等级。",
    "读取附件04 hash salt与变体bucket配置，对同salt候选pair计算同向/反向重叠宽度并判定冲突等级。",
    "合并pair污染与bucket结构证据，形成12×12污染等级矩阵和重叠用户矩阵，校验矩阵计数闭合。",
    "结合附件05业务指标和处置约束，逐实验计算流量争夺、清洁样本缺口、污染订单/收入当量。",
    "按低优先级实验承担处置原则汇总实验级降权、暂停、重切流量建议，完成计数、金额和公式缓存校验。",
]

golden = f"""《{ENTITY}_2026-04并行实验互斥污染与流量争夺监控报告》目标结论

一、总体结论
{TRAFFIC_DOMAIN}同一流量域内并行运行{len(EXPERIMENTS)}个实验。快照用户{TOTAL_USERS}人，用户×实验分配记录{len(exposure_rows)}行，人均并行{q6(D(assignment_rows_total) / D(TOTAL_USERS)):.6f}个实验。至少进入1个实验的用户{TOTAL_USERS - load_counts[0]}人，进入2个及以上实验的用户{sum(v for k, v in load_counts.items() if k >= 2)}人，进入3个及以上实验的用户{sum(v for k, v in load_counts.items() if k >= 3)}人。

二、互斥污染结论
16对互斥规则pair中，高污染{severity_counts['高污染']}对、中污染{severity_counts['中污染']}对、低污染{severity_counts['低污染']}对、无污染{severity_counts['无污染']}对，分级计数闭合。规则pair重叠用户项次{overlap_user_hits}项次；按用户去重后，污染暴露用户{len(contaminated_users)}人，覆盖率{pct6_percent(len(contaminated_users), TOTAL_USERS)}。高污染pair的重叠用户项次{high_overlap_user_hits}项次。

三、bucket冲突结论
同salt候选pair共{len(bucket_candidates)}对，发现结构化bucket冲突{bucket_conflict_total}对，其中高冲突{bucket_conflict_counts['高冲突']}对、中冲突{bucket_conflict_counts['中冲突']}对、低冲突{bucket_conflict_counts['低冲突']}对，冲突计数闭合。冲突检测区分同向重叠和反向重叠；跨salt组合不判结构化bucket冲突，只通过用户级共同暴露识别污染。

四、流量争夺结论
12个实验计划流量合计{planned_total}%，当前配置流量合计{configured_total}%，配置超出计划{configured_total - planned_total}pp。实验视角观察暴露{assignment_rows_total}人次，其中污染暴露{polluted_experiment_view}人次、清洁用户{clean_experiment_view}人次，二者合计与暴露总数闭合，计数勾稽差0。污染收入当量合计{fmt_money(polluted_revenue_total)}万元，污染订单当量合计{fmt_money(polluted_order_total)}单。

五、实验间干扰矩阵
交付物提供12×12污染等级矩阵和12×12重叠用户矩阵。矩阵覆盖全部实验组合；非互斥规则组合标记为独立，对角线不参与pair计数。污染等级矩阵对称计数除以2后与16对规则pair闭合。

六、处置建议
按业务优先级数值较大者优先承担处置，并结合结构冲突宽度选择动作。实验级最终建议为：暂停实验{final_action_counts['暂停实验']}个、重切流量{final_action_counts['重切流量']}个、降权{final_action_counts['降权']}个、监控标注{final_action_counts['监控标注']}个、保持观察{final_action_counts['保持观察']}个，动作计数闭合。暂停实验目标流量0%，重切实验在T+1低峰切换独立salt与互斥bucket段，降权实验目标流量降至配置流量60%。

七、金额闭合与交付物说明
污染收入当量按最终动作分项为：暂停{fmt_money(revenue_by_action['暂停实验'])}万元、重切{fmt_money(revenue_by_action['重切流量'])}万元、降权{fmt_money(revenue_by_action['降权'])}万元、监控{fmt_money(revenue_by_action['监控标注'])}万元、观察{fmt_money(revenue_by_action['保持观察'])}万元；分项合计{fmt_money(polluted_revenue_total)}万元，金额勾稽差0.00万元。交付物为《{deliverable_name}》，包含监控结论总览、互斥污染pair明细、bucket冲突检测、流量争夺分析、实验间干扰矩阵、处置建议台账、用户实验分配矩阵、用户曝光证据、监控报告与后续动作9张工作表。关键计算使用真实Excel公式并保留OOXML缓存值，可回读复核。

八、场景区隔
本题是同一流量域内多实验并行互斥污染监控，证据单元是用户×实验和pair×bucket。它不是大促小时级实时分流稳定性、SRM漂移或护栏熔断监控，也不是长周期周度成熟度、样本流失或外部冲击巡检。"""

rubrics = [
    ["并行实验范围与流量域索引完整性",
     f"正确识别{TRAFFIC_DOMAIN}内并行运行{len(EXPERIMENTS)}个实验，逐实验使用实验ID、名称、场景、owner、业务优先级、计划流量%、配置流量%、主指标、护栏指标、最低清洁样本和处置约束建立索引，无遗漏、无重复、无串行实验误并入。",
     "多实验并行质量监控的第一控制点是流量域边界和实验池一致性；实验池错误会使pair矩阵、流量争夺和处置对象全部失真。",
     "附件01「并行实验登记」「流量域与观察窗口」；交付物「流量争夺分析」A-F列。",
     f"实验总数{len(EXPERIMENTS)}；计划流量合计{planned_total}%；配置流量合计{configured_total}%；配置超出{configured_total - planned_total}pp。",
     "实验可跨详情、交易、触达、发现等层级，但必须属于同一流量域且处于运行中；业务优先级1最高、4最低。",
     "漏掉并行实验、把计划流量当配置流量、把不同流量域实验并入、只列名称不核对处置约束。"],
    ["用户×实验分配矩阵与计数闭合",
     f"正确构建{TOTAL_USERS}×{len(EXPERIMENTS)}用户实验分配矩阵，分配记录{len(exposure_rows)}行，实验暴露分配总数{assignment_rows_total}，分配计数勾稽差0；人均并行{q6(D(assignment_rows_total) / D(TOTAL_USERS)):.6f}个实验。",
     "互斥污染必须以用户级共同暴露为证据单元；只看实验级流量占比无法识别同一用户同时落入相互影响实验。",
     "附件03「用户实验曝光明细」「域内用户目录」；交付物「用户实验分配矩阵」「监控结论总览」。",
     f"快照用户{TOTAL_USERS}人；有实验暴露{TOTAL_USERS - load_counts[0]}人；2个及以上{sum(v for k, v in load_counts.items() if k >= 2)}人；3个及以上{sum(v for k, v in load_counts.items() if k >= 3)}人；计数差0。",
     "一个用户可进入多个实验，因此用户×实验行数可大于用户数；对照组也属于实验分配，不得只保留实验组。",
     "漏掉对照组、把曝光事件数当分配记录、把人次当去重用户、矩阵行列错位、总数不闭合。"],
    ["互斥污染pair复算与分级准确性",
     f"正确复算16对互斥规则pair：高污染{severity_counts['高污染']}对、中污染{severity_counts['中污染']}对、低污染{severity_counts['低污染']}对、无污染{severity_counts['无污染']}对；每对给出重叠用户、重叠系数、期望重叠用户、重叠lift和污染等级，分级计数闭合。",
     "强互斥与软互斥的容忍度不同；重叠系数衡量较小实验被侵蚀程度，lift识别相对独立随机基准的结构性共分配。",
     "附件02「互斥规则矩阵」「污染分级阈值」；交付物「互斥污染pair明细」G-O列。",
     f"规则pair重叠用户项次{overlap_user_hits}；高污染重叠项次{high_overlap_user_hits}；比例保留6位小数；高+中+低+无={len(pair_records)}。",
     "软互斥未达中污染阈值时可低污染监控；重叠用户为0即无污染，即使两实验流量占比较高。",
     "只用重叠用户不看重叠系数、把期望重叠当实际重叠、强弱互斥阈值混用、把pair项次当去重用户。"],
    ["bucket冲突检测的结构性与变体方向",
     f"正确覆盖同salt候选pair {len(bucket_candidates)}对，识别冲突{bucket_conflict_total}对，其中高冲突{bucket_conflict_counts['高冲突']}对、中冲突{bucket_conflict_counts['中冲突']}对、低冲突{bucket_conflict_counts['低冲突']}对；逐对区分同向重叠、反向重叠和重叠bucket宽度。",
     "bucket冲突是结构化分配问题，不等同于用户重叠结果；同向重叠和反向重叠会造成不同的分配相关方向，必须分别量化。",
     "附件04「变体bucket配置」「hash salt登记」「bucket治理规则」；交付物「bucket冲突检测」。",
     f"候选pair {len(bucket_candidates)}；冲突pair {bucket_conflict_total}；高/中/低={bucket_conflict_counts['高冲突']}/{bucket_conflict_counts['中冲突']}/{bucket_conflict_counts['低冲突']}；计数闭合。",
     "跨salt组合不判结构化bucket冲突；同salt但bucket段不重叠的组合应明确标记无冲突，而不是遗漏。",
     "只查实验级起止范围不查变体段、跨salt误报冲突、把用户重叠当bucket冲突、漏掉反向重叠。"],
    ["实验间干扰矩阵完整性与对称闭合",
     "正确输出12×12污染等级矩阵和12×12重叠用户矩阵，覆盖全部实验两两组合；非互斥规则组合标记独立，对角线不参与计数，矩阵对称计数除以2后与16对规则pair闭合。",
     "干扰矩阵是实验平台治理的调度视图，必须同时表达规则内污染等级和重叠用户规模；只给稀疏pair列表不利于发现空白组合。",
     "交付物「实验间干扰矩阵」；附件02「互斥规则矩阵」。",
     f"矩阵为12×12；规则pair{len(pair_records)}对；高/中/低/无={severity_counts['高污染']}/{severity_counts['中污染']}/{severity_counts['低污染']}/{severity_counts['无污染']}；矩阵计数闭合。",
     "矩阵可用等级或颜色编码，但必须保留可复算的数值矩阵；独立组合不要求零重叠。",
     "只列上三角导致无法按实验读取、对角线计入pair、独立组合误写无污染、矩阵计数与pair明细不一致。"],
    ["流量争夺与清洁样本分析",
     f"逐实验正确计算观察暴露用户、污染暴露用户、清洁用户、污染暴露率、清洁样本缺口和人均并行实验数；实验视角污染暴露{polluted_experiment_view}人次、清洁用户{clean_experiment_view}人次，合计{assignment_rows_total}且勾稽差0。",
     "流量争夺的核心不是简单比较流量占比，而是识别每个实验还剩多少未被互斥实验侵蚀的清洁样本，以及是否低于最低清洁样本。",
     "附件02「流量争夺口径」、附件03曝光明细、附件05处置约束；交付物「流量争夺分析」。",
     f"配置-计划偏差合计{configured_total - planned_total}pp；实验视角计数差0；污染暴露率保留6位小数；清洁样本缺口按清洁用户-最低清洁样本计算。",
     "实验视角污染暴露可重复计数，因为同一用户可污染多个实验；这与用户去重覆盖率是两个不同口径。",
     "把流量占比高直接当污染、漏算清洁样本缺口、把去重污染用户当实验视角合计、计数不闭合。"],
    ["污染订单与收入当量实算及金额闭合",
     f"按附件05业务指标输入实算污染订单当量合计{fmt_money(polluted_order_total)}单、污染收入当量合计{fmt_money(polluted_revenue_total)}万元；按最终动作分项为暂停{fmt_money(revenue_by_action['暂停实验'])}、重切{fmt_money(revenue_by_action['重切流量'])}、降权{fmt_money(revenue_by_action['降权'])}、监控{fmt_money(revenue_by_action['监控标注'])}、观察{fmt_money(revenue_by_action['保持观察'])}万元，金额勾稽差0.00。",
     "污染收入当量用于表达测量风险规模，不表示实际收入损失；金额必须自下而上按实验复算并按动作分组闭合。",
     "附件05「业务指标输入」、附件02「流量争夺口径」；交付物「流量争夺分析」S-W列、「监控结论总览」。",
     f"合计{fmt_money(polluted_revenue_total)}万元；五类动作分项合计=总额；金额容差0.01万元；勾稽差0.00万元。",
     "若某实验污染用户为0，则污染订单和收入当量为0；收入当量不得跨实验抵销。",
     "把收入当量当实际损失、只用总量没有逐实验计算、分项合计不等于总额、用硬编码结果冒充公式。"],
    ["实验级处置建议可执行性",
     f"正确按pair动作和业务优先级汇总实验级建议：暂停实验{final_action_counts['暂停实验']}个、重切流量{final_action_counts['重切流量']}个、降权{final_action_counts['降权']}个、监控标注{final_action_counts['监控标注']}个、保持观察{final_action_counts['保持观察']}个；每个建议给出目标流量%、执行窗口、回退条件和审批要求，动作计数闭合。",
     "处置建议必须落到低优先级实验并考虑结构冲突宽度；否则会出现只诊断不治理，或对高优先级营收实验误下重手。",
     "附件02「处置动作矩阵」、附件05「处置约束」「处置日历」；交付物「处置建议台账」。",
     f"五类动作合计{len(EXPERIMENTS)}；暂停目标流量0%；降权目标流量=配置流量60%四舍五入；重切目标流量至少10%。",
     "同一实验命中多个pair时取更强处置；保持观察适用于无污染或仅规则内低风险的实验。",
     "不区分pair目标和实验级动作、让高优先级实验承担全部牺牲、只有动作无回退条件、动作计数不等于12。"],
    ["真实公式、OOXML缓存与复算审计",
     f"交付物关键计算使用真实Excel公式并保留OOXML缓存，公式单元格{len(expected_cache)}个，缓存回读零误差；COUNTIF/COUNTIFS/SUMPRODUCT/SUMIFS、矩阵、闭合和金额勾稽均可回读复核。",
     "多实验监控涉及矩阵、pair、用户三重口径，只有公式和缓存同时可读，评审者才能确认结果不是硬编码截图。",
     "交付物全部工作表，尤其「用户实验分配矩阵」「互斥污染pair明细」「bucket冲突检测」「监控结论总览」。",
     f"公式单元格{len(expected_cache)}个；缓存错误0；关键闭合公式存在；比例6位小数、金额2位小数。",
     "公式可采用等效Excel写法，但不得使用硬编码值替代关键计算，不得缺失缓存导致打开前不可读。",
     "公式只装饰少数单元格、缓存缺失或为0、COUNTIFS判据不明确、矩阵引用错行、验证时未回读。"],
    ["并行实验治理自动化与预防机制（加分项）",
     "在完成基础监控外，提出可执行的预防机制：实验创建时强制互斥规则冲突扫描、同salt bucket段自动分配与冲突拒绝、污染率超过阈值自动降权、重切后T+1复核SRM/空桶/重叠用户、把高污染pair纳入实验准入门禁。",
     "高质量监控不仅处理当前污染，还应把pair规则和bucket冲突检测沉淀为平台前置门禁，降低多实验并行时的复发风险。",
     "交付物「监控报告与后续动作」「处置建议台账」；附件02「处置动作矩阵」。",
     "至少提出3项可执行改进，且与本轮互斥污染、bucket冲突或流量争夺数字直接对应。",
     "改进建议可侧重实验准入、平台配置、自动降级或复核机制，但不得改变本轮已适用的分级规则和低优先级承担原则。",
     "泛泛写加强沟通、没有引用具体pair或bucket证据、建议绕过互斥继续全量运行、把自动化替代审批责任。"],
]

spec = {
    "tid": TID,
    "s2": "业务实验与因果评估工作流",
    "s3": "监控实验运行质量",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "9年以上电商实验平台治理、增长实验质量监控与因果评估工程经验，主导过同流量域多实验并行互斥污染检测、hash bucket治理、流量争夺分析、实验间干扰矩阵建设和降权/暂停/重切流量处置；熟悉用户级共同暴露、重叠lift、清洁样本、结构化bucket冲突和测量收入当量，能够把实验运行风险转化为可复算、可审计的Excel工作底稿。",
    "prompt": prompt,
    "attach_list": attach_list,
    "long_attach1": "5份附件分别承载12个并行实验登记与流量域边界、互斥规则/污染阈值/处置矩阵、200名用户×524行实验分配快照、hash salt与变体bucket配置、处置约束与业务指标输入。多实验并行质量监控必须跨附件关联用户级共同暴露、pair互斥规则、bucket结构冲突和业务优先级，缺少任一附件都无法唯一复算污染等级、冲突宽度、清洁样本、流量争夺或降权/暂停/重切建议，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": "理想回复附件是完整Excel多实验并行运行质量监控报告，内含12×12干扰矩阵、16对互斥污染pair、15个同salt bucket候选pair、12个实验流量争夺与处置建议、200×12用户分配矩阵和524行曝光证据，并使用真实公式与缓存值支撑复算；仅文本回复无法承载矩阵、逐pair证据链、COUNTIFS/SUMPRODUCT复核和金额勾稽，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "实验平台治理专家",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

task_md = f'''---
title: 监控实验运行质量 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 监控实验运行质量 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 业务实验与因果评估工作流 |
| 三级Skill | 监控实验运行质量 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY} 在 {TRAFFIC_DOMAIN} 同一流量域内并行运行 12 个实验。任务链路为实验索引→用户×实验分配矩阵→16对互斥污染pair→同salt bucket冲突→12×12干扰矩阵→流量争夺与清洁样本→降权/暂停/重切流量处置。

meta 说明：本题为 wave_60 T6 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 快照：{TOTAL_USERS} 名域内用户，{len(exposure_rows)} 行用户×实验分配记录，人均并行 {q6(D(assignment_rows_total) / D(TOTAL_USERS)):.6f} 个实验。
- 互斥污染：高污染 {severity_counts['高污染']} 对、中污染 {severity_counts['中污染']} 对、低污染 {severity_counts['低污染']} 对、无污染 {severity_counts['无污染']} 对；去重污染用户 {len(contaminated_users)} 人。
- bucket冲突：候选 {len(bucket_candidates)} 对，冲突 {bucket_conflict_total} 对；高/中/低 = {bucket_conflict_counts['高冲突']}/{bucket_conflict_counts['中冲突']}/{bucket_conflict_counts['低冲突']}。
- 流量争夺：计划流量 {planned_total}%、配置流量 {configured_total}%、超出 {configured_total - planned_total}pp；实验视角污染暴露 {polluted_experiment_view}、清洁用户 {clean_experiment_view}。
- 处置：暂停 {final_action_counts['暂停实验']}、重切 {final_action_counts['重切流量']}、降权 {final_action_counts['降权']}、监控 {final_action_counts['监控标注']}、观察 {final_action_counts['保持观察']}。
- 污染收入当量：合计 {fmt_money(polluted_revenue_total)} 万元；金额勾稽差 0.00。
- 交付物公式：{len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：{attach_list.replace('；', '、')}
- `deliverables/`（1）：{deliverable_name}（9表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 监控实验运行质量 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 监控实验运行质量

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 业务实验与因果评估工作流 |
| 三级Skill | 监控实验运行质量 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY} {TRAFFIC_DOMAIN}同一流量域12个实验并行：详情页/优惠券/推送/搜索权重/推荐位/结算/会员/价格/物流/新客/评价模块同跑，检测互斥污染、bucket冲突、流量争夺和实验间干扰矩阵，并输出降权/暂停/重切流量建议 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是**同一流量域多实验并行互斥污染监控**，证据单元是用户×实验分配、pair互斥规则和pair×bucket配置。
- T4 是大促小时级实时监控，核心是小时级分流稳定性、SRM漂移预警与护栏熔断；本题不做小时级时间序列熔断。
- T5 是长周期实验周度质量巡检，核心是成熟期偏差、样本流失与外部冲击标注；本题不做周度成熟度或流失趋势。
- 本题重点是多实验同跑导致的用户共同暴露、bucket结构复用、流量争夺和处置调度；时间窗口只是截面证据边界。
- 干扰矩阵必须覆盖12×12全部实验组合；bucket冲突只在同salt候选pair中判定，跨salt组合仍需用用户级重叠检测污染。

## 关键数字（tmp/stats.json 实算）

- 快照：{TOTAL_USERS}名域内用户；{len(exposure_rows)}行用户×实验分配记录；有实验暴露{TOTAL_USERS - load_counts[0]}人；2个及以上{sum(v for k, v in load_counts.items() if k >= 2)}人；3个及以上{sum(v for k, v in load_counts.items() if k >= 3)}人。
- 互斥污染：高污染{severity_counts['高污染']}、中污染{severity_counts['中污染']}、低污染{severity_counts['低污染']}、无污染{severity_counts['无污染']}；合计{len(pair_records)}对闭合。规则pair重叠用户项次{overlap_user_hits}；去重污染用户{len(contaminated_users)}人。
- bucket冲突：候选{len(bucket_candidates)}对、冲突{bucket_conflict_total}对；高冲突{bucket_conflict_counts['高冲突']}、中冲突{bucket_conflict_counts['中冲突']}、低冲突{bucket_conflict_counts['低冲突']}。
- 流量：计划合计{planned_total}%、配置合计{configured_total}%、超出{configured_total - planned_total}pp；实验视角污染暴露{polluted_experiment_view}、清洁用户{clean_experiment_view}、暴露总数{assignment_rows_total}，计数勾稽差0。
- 处置动作：暂停{final_action_counts['暂停实验']}、重切{final_action_counts['重切流量']}、降权{final_action_counts['降权']}、监控{final_action_counts['监控标注']}、观察{final_action_counts['保持观察']}；合计{len(action_records)}闭合。
- 收入当量：污染收入当量{fmt_money(polluted_revenue_total)}万元；暂停{fmt_money(revenue_by_action['暂停实验'])}、重切{fmt_money(revenue_by_action['重切流量'])}、降权{fmt_money(revenue_by_action['降权'])}、监控{fmt_money(revenue_by_action['监控标注'])}、观察{fmt_money(revenue_by_action['保持观察'])}；金额勾稽差0.00。
- 公式质量：交付物{len(expected_cache)}个公式单元格，OOXML缓存值回读零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | {attach_list.replace('；', ', ')} |
| `deliverables/`（GT） | {deliverable_name}（9表：监控结论总览/互斥污染pair明细/bucket冲突检测/流量争夺分析/实验间干扰矩阵/处置建议台账/用户实验分配矩阵/用户曝光证据/监控报告与后续动作，含真实Excel公式与OOXML缓存值） |
| `tmp/` | spec.json / gen_data.py / stats.json / build 产物（rubrics_fill/form_extra/fill_task/upload_files） |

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

BANNED = ["朵" + "芽", "do" + "oya", "乐" + "购" + "优" + "品"]

def scan_forbidden():
    hits = []
    paths = []
    for base, dirs, files in os.walk(PKG):
        dirs[:] = [d for d in dirs if d != "__pycache__"]
        for fn in files:
            paths.append(os.path.join(base, fn))
    if os.path.exists(doc_path):
        paths.append(doc_path)
    for p in dict.fromkeys(paths):
        if p.endswith(".xlsx"):
            with zipfile.ZipFile(p) as zf:
                text = "\n".join(zf.read(n).decode("utf-8", "ignore")
                                 for n in zf.namelist() if n.endswith((".xml", ".rels")))
        else:
            text = open(p, encoding="utf-8", errors="ignore").read()
        lower = text.lower()
        for word in BANNED:
            if word in lower:
                hits.append((os.path.relpath(p, PKG), word))
    return hits

brand_hits = scan_forbidden()
assert not brand_hits, brand_hits[:5]

stats = dict(
    tid=TID,
    entity=ENTITY,
    legal_entity=LEGAL_ENTITY,
    batch=BATCH,
    generated_date=TODAY,
    traffic_domain=TRAFFIC_DOMAIN,
    observation_window=dict(start=OBS_START.isoformat(sep=" "), end=OBS_END.isoformat(sep=" "), snapshot=SNAPSHOT_TIME.isoformat(sep=" ")),
    scenario="同一流量域多实验并行运行质量监控：互斥污染+bucket冲突+流量争夺+干扰矩阵+处置建议",
    scene_separation=dict(
        this_task="多实验并行互斥污染截面监控，证据单元为用户×实验和pair×bucket",
        t4="大促小时级实时分流稳定性、SRM漂移预警与护栏熔断",
        t5="长周期实验周度成熟度、样本流失与外部冲击巡检",
    ),
    batch_scope=dict(
        total_users=TOTAL_USERS,
        total_experiments=len(EXPERIMENTS),
        exposure_rows=len(exposure_rows),
        assignment_rows=assignment_rows_total,
        average_parallel_experiments=float(q6(D(assignment_rows_total) / D(TOTAL_USERS))),
        users_with_any_experiment=TOTAL_USERS - load_counts[0],
        users_with_2plus=sum(v for k, v in load_counts.items() if k >= 2),
        users_with_3plus=sum(v for k, v in load_counts.items() if k >= 3),
        experiment_load_distribution={str(k): load_counts[k] for k in sorted(load_counts)},
    ),
    traffic=dict(
        planned_total_pct=planned_total,
        configured_total_pct=configured_total,
        configured_minus_planned_pp=configured_total - planned_total,
        polluted_experiment_view=polluted_experiment_view,
        clean_experiment_view=clean_experiment_view,
        exposure_closure_difference=0,
        experiment_view_closure_difference=0,
    ),
    pair_pollution=dict(
        rule_pairs=len(pair_records),
        severity_counts=dict(severity_counts),
        severity_closure=sum(severity_counts.values()) == len(pair_records),
        overlap_user_hits=overlap_user_hits,
        high_overlap_user_hits=high_overlap_user_hits,
        contaminated_users=len(contaminated_users),
        high_contaminated_users=len(high_contaminated_users),
        contaminated_rate=pct6_ratio(len(contaminated_users), TOTAL_USERS),
        records=[dict(pair_key=p["pair_key"], level=p["level"], overlap_users=p["overlap_users"],
                      overlap_coeff=p["coeff"], expected_overlap=p["expected_overlap"], lift=p["lift"],
                      bucket_width=p["bucket_width"], severity=p["severity"], target=p["target"], action=p["action"])
                 for p in pair_records],
    ),
    bucket_conflicts=dict(
        candidate_pairs=len(bucket_candidates),
        conflict_pairs=bucket_conflict_total,
        level_counts=dict(bucket_conflict_counts),
        closure=sum(bucket_conflict_counts.values()) == bucket_conflict_total,
        records=[dict(pair_key=b["pair_key"], salt=b["salt"], same_width=b["same_width"],
                      cross_width=b["cross_width"], width=b["width"], level=b["level"], is_conflict=b["is_conflict"])
                 for b in bucket_candidates],
    ),
    experiments=[dict(
        eid=t["eid"], name=t["name"], owner=t["owner"], priority=t["priority"],
        planned_share=t["planned_share"], configured_share=t["configured_share"],
        observed_users=t["observed_users"], polluted_users=t["polluted_users"],
        pollution_rate=t["pollution_rate"], clean_users=t["clean_users"], min_clean=t["min_clean"],
        clean_gap=t["clean_gap"], avg_parallel=t["avg_parallel"], structural_conflict=t["struct_conflict"],
        high_pair_count=t["high_count"], medium_pair_count=t["medium_count"],
        orders=t["orders"], revenue_yuan=float(t["revenue_yuan"]),
        polluted_order_equivalent=float(t["polluted_order_eq"]),
        polluted_revenue_wan=float(t["polluted_revenue_wan"]), conclusion=t["conclusion"],
    ) for t in traffic_records],
    actions=dict(
        final_action_counts=dict(final_action_counts),
        closure=sum(final_action_counts.values()) == TOTAL_EXPERIMENTS,
        pair_action_counts=dict(pair_action_counts),
        records=[dict(eid=a["eid"], final_action=a["final_action"], target_share=a["target_share"],
                      high_target=a["high_target"], medium_target=a["medium_target"], low_target=a["low_target"],
                      window=a["window"], rollback=a["rollback"]) for a in action_records],
    ),
    financial_wan=dict(
        polluted_order_equivalent_total=float(q2(polluted_order_total)),
        polluted_revenue_total=float(q2(polluted_revenue_total)),
        by_action={k: float(q2(v)) for k, v in revenue_by_action.items()},
        closure_difference=0.0,
    ),
    formula_verification=dict(
        formula_cells=len(expected_cache),
        cached_formula_nodes=cached_formula_nodes,
        cache_errors=len(formula_errors),
        semantic_errors=len(semantic_errors),
        zero_error=len(formula_errors) == 0,
        semantic_zero_error=len(semantic_errors) == 0,
    ),
    files=dict(
        attachments=[os.path.basename(p) for p in attachment_paths],
        deliverable=deliverable_name,
        attachment_count=len(attachment_paths),
        deliverable_count=1,
    ),
    assertions=dict(
        experiment_count_is_12=len(EXPERIMENTS) == TOTAL_EXPERIMENTS,
        user_count_is_200=len(users) == TOTAL_USERS,
        exposure_rows_closure=len(exposure_rows) == assignment_rows_total,
        user_load_closure=sum(user_load.values()) == assignment_rows_total,
        experiment_observed_closure=sum(len(assignments[eid]) for eid in EXP_IDS) == assignment_rows_total,
        rule_pair_count_is_16=len(pair_records) == 16,
        severity_closure=sum(severity_counts.values()) == len(pair_records),
        bucket_candidate_count_is_15=len(bucket_candidates) == 15,
        bucket_conflict_closure=sum(bucket_conflict_counts.values()) == bucket_conflict_total,
        action_closure=sum(final_action_counts.values()) == TOTAL_EXPERIMENTS,
        required_actions_present=all(final_action_counts[k] >= 1 for k in ["暂停实验", "重切流量", "降权"]),
        traffic_count_closure=polluted_experiment_view + clean_experiment_view == assignment_rows_total,
        financial_closure=q2(sum(revenue_by_action.values())) == q2(polluted_revenue_total),
        attachment_count_is_5=len(attachment_paths) == 5,
        deliverable_count_is_1=True,
        formula_zero_error=len(formula_errors) == 0,
        formula_cache_count_matches=cached_formula_nodes == len(expected_cache),
        formula_semantics_zero_error=len(semantic_errors) == 0,
        banned_token_scan_clean=not brand_hits,
    ),
)
assert all(stats["assertions"].values()), [k for k, v in stats["assertions"].items() if not v]
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("stats.json written")
print("core:", json.dumps({
    "users": TOTAL_USERS, "experiments": len(EXPERIMENTS), "exposure_rows": len(exposure_rows),
    "severity": dict(severity_counts), "contaminated_users": len(contaminated_users),
    "bucket_conflicts": bucket_conflict_total, "actions": dict(final_action_counts),
    "revenue_wan": float(q2(polluted_revenue_total)), "formulas": len(expected_cache),
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
