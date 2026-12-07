#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037487876935487 业务实验与因果评估工作流 > 监控实验运行质量（P2，meta_hit=false）
场景：棉朵BloomBaby 会员体系长周期实验（计划12周）周度运行质量巡检，覆盖成熟期偏差评估、
      样本流失监测、竞品大促/平台规则变更/季节性外部冲击标注、周度质量评分与继续/暂停/提前终止建议。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037487876935487"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
EXP_ID = "EXP-MBR-2026-01"
EXP_NAME = "会员体系长周期实验"
EXP_BATCH = "2026-W01-W10周度巡检"
START_DATE = date(2026, 1, 5)
PLANNED_END = date(2026, 3, 29)
ACTUAL_END = date(2026, 3, 15)
REVIEW_DATE = date(2026, 3, 16)
WEEK_COUNT = 10
PLANNED_WEEKS = 12
MIN_WEEKS = 8
MATURITY_DAYS = 21
REQUIRED_MATURE_PER_ARM = 2400
TARGET_ALLOCATION_PCT = Decimal("50")
ARMS = ["对照组", "实验组"]
CHANNELS = ["APP", "微信小程序", "网页会员中心"]
LOSS_REASONS = ["撤回授权", "账号合并", "触达失败", "重复样本剔除"]

# ============================================================
# 一、样式、Decimal、公式缓存与通用写表工具
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}

DATE_FMT = "yyyy-mm-dd"
INT_FMT = "#,##0"
NUM2_FMT = "#,##0.00"
PCTPTS_FMT = "0.000000"
RATE_FMT = "0.000000"


def D(x):
    return Decimal(str(x))


def q2(x):
    return Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q6(x):
    return Decimal(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


def dec_pct(numer, denom):
    """返回百分比点数值，保留6位。例如 0.5 -> 50.000000。"""
    if not denom:
        return Decimal("0.000000")
    return q6(D(numer) * D(100) / D(denom))


def pct_ratio(numer, denom):
    if not denom:
        return 0.0
    return float(q6(D(numer) / D(denom)))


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
# 二、输入数据：周度分流、成熟测量、样本流失、外部冲击、护栏指标
# ============================================================
weeks = []
for idx in range(1, WEEK_COUNT + 1):
    st = START_DATE + timedelta(days=(idx - 1) * 7)
    weeks.append(dict(idx=idx, week_id=f"W{idx:02d}", start=st, end=st + timedelta(days=6)))

planned_new_c = [550, 550, 550, 550, 550, 550, 550, 550, 550, 550]
planned_new_t = [550, 550, 550, 550, 550, 550, 550, 550, 550, 550]
new_c = [520, 535, 548, 560, 552, 545, 538, 542, 530, 525]
new_t = [518, 532, 551, 558, 555, 542, 540, 545, 532, 528]

# W04 起才有完成21天成熟窗口的样本。应成熟数由前3周及更早曝光队列实算。
due_c = []
due_t = []
for idx in range(1, WEEK_COUNT + 1):
    mature_upto = max(0, idx - 3)
    due_c.append(sum(new_c[:mature_upto]))
    due_t.append(sum(new_t[:mature_upto]))

obs_c = [0, 0, 0, 508, 1028, 1410, 2088, 2640, 3192, 3730]
obs_t = [0, 0, 0, 505, 1015, 1408, 2081, 2638, 3195, 3728]
conv_c = [0, 0, 0, 98, 204, 271, 408, 525, 638, 748]
conv_t = [0, 0, 0, 121, 244, 337, 501, 640, 776, 905]
loss_c = [1, 2, 3, 7, 8, 31, 12, 9, 8, 7]
loss_t = [1, 2, 4, 6, 9, 38, 13, 10, 8, 8]
for i in range(WEEK_COUNT):
    assert obs_c[i] <= due_c[i] and obs_t[i] <= due_t[i]
    assert conv_c[i] <= obs_c[i] and conv_t[i] <= obs_t[i]


def split3(total):
    """按55/30/15拆分三渠道，余数归入网页会员中心，确保合计闭合。"""
    if total == 0:
        return [0, 0, 0]
    a = total * 55 // 100
    b = total * 30 // 100
    return [a, b, total - a - b]


def split_loss(total):
    """按45/20/25/10用最大余数法拆分四类样本流失原因，确保合计闭合。"""
    if total == 0:
        return [0, 0, 0, 0]
    weights = [Decimal("0.45"), Decimal("0.20"), Decimal("0.25"), Decimal("0.10")]
    raw = [D(total) * w for w in weights]
    base = [int(x) for x in raw]
    remainder = total - sum(base)
    order = sorted(range(4), key=lambda i: (raw[i] - base[i], weights[i]), reverse=True)
    for i in order[:remainder]:
        base[i] += 1
    return base


exposure_detail = []
for i, w in enumerate(weeks):
    for arm_idx, arm in enumerate(ARMS):
        actual_total = (new_c if arm_idx == 0 else new_t)[i]
        planned_total = (planned_new_c if arm_idx == 0 else planned_new_t)[i]
        actual_parts = split3(actual_total)
        planned_parts = split3(planned_total)
        assert sum(actual_parts) == actual_total
        for ch_idx, ch in enumerate(CHANNELS):
            exposure_detail.append(dict(
                week=w["week_id"], arm=arm, channel=ch,
                planned=planned_parts[ch_idx], actual=actual_parts[ch_idx],
                batch_id=f"EXB-{w['week_id']}-{arm_idx + 1}{ch_idx + 1}",
                source="实验分流平台每日流水",
            ))
assert len(exposure_detail) == WEEK_COUNT * 2 * 3

mature_detail = []
for i, w in enumerate(weeks):
    for arm_idx, arm in enumerate(ARMS):
        due_total = (due_c if arm_idx == 0 else due_t)[i]
        obs_total = (obs_c if arm_idx == 0 else obs_t)[i]
        conv_total = (conv_c if arm_idx == 0 else conv_t)[i]
        due_parts = split3(due_total)
        obs_parts = split3(obs_total)
        conv_parts = split3(conv_total)
        assert sum(due_parts) == due_total
        assert sum(obs_parts) == obs_total
        assert sum(conv_parts) == conv_total
        for ch_idx, ch in enumerate(CHANNELS):
            conv = conv_parts[ch_idx]
            unit_price = Decimal("178.60") + Decimal((w["idx"] * 13 + arm_idx * 17 + ch_idx * 19) % 35) + Decimal("0.37")
            gmv = q2(D(conv) * unit_price)
            mature_detail.append(dict(
                week=w["week_id"], arm=arm, channel=ch,
                due=due_parts[ch_idx], observed=obs_parts[ch_idx], conversions=conv,
                gmv=gmv, cutoff=w["end"] + timedelta(days=1),
                source="会员行为宽表21天成熟队列",
            ))
assert len(mature_detail) == WEEK_COUNT * 2 * 3

loss_detail = []
for i, w in enumerate(weeks):
    for arm_idx, arm in enumerate(ARMS):
        total = (loss_c if arm_idx == 0 else loss_t)[i]
        parts = split_loss(total)
        assert sum(parts) == total
        for reason_idx, reason in enumerate(LOSS_REASONS):
            loss_detail.append(dict(
                week=w["week_id"], arm=arm, reason=reason, events=parts[reason_idx],
                source="实验样本资格流水", batch_id=f"LOS-{w['week_id']}-{arm_idx + 1}{reason_idx + 1}",
            ))
assert len(loss_detail) == WEEK_COUNT * 2 * len(LOSS_REASONS)

# 护栏输入事实。预警/阻断不由附件预先判定，而在交付物中按阈值公式计算。
payment_c = [98.2, 98.1, 98.4, 97.9, 98.2, 95.7, 97.8, 98.0, 98.3, 98.4]
payment_t = [98.3, 98.0, 98.5, 97.8, 98.1, 95.6, 97.9, 98.1, 98.2, 98.5]
complaint_c = [1.2, 1.4, 1.1, 2.8, 1.5, 3.9, 2.1, 2.6, 1.4, 1.2]
complaint_t = [1.3, 1.4, 1.2, 2.9, 1.6, 4.2, 2.0, 2.7, 1.5, 1.3]
p95_latency = [1450, 1520, 1480, 1660, 1500, 2260, 1720, 1810, 1490, 1460]
logging_complete = [99.8, 99.7, 99.9, 99.6, 99.8, 97.6, 99.4, 99.7, 99.8, 99.9]
data_latency = [8, 14, 9, 10, 11, 30, 13, 10, 8, 7]

severity_rank = {"无": 0, "低": 1, "中": 2, "高": 3}
shock_events = [
    dict(event_id="SHK-01", event_type="竞品大促", severity="中", rank=2,
         start=date(2026, 1, 28), end=date(2026, 2, 1),
         affected_arms="对照组+实验组", affected_metrics="转化、客单、流量结构",
         evidence="同类婴童会员权益包连续5天满减，站内搜索词与跨平台比价投诉同步上升",
         handling="仅做时间窗标注与敏感性复核，不剔除样本"),
    dict(event_id="SHK-02", event_type="平台规则变更", severity="高", rank=3,
         start=date(2026, 2, 11), end=date(2026, 2, 13),
         affected_arms="对照组+实验组", affected_metrics="授权、曝光日志、数据回传",
         evidence="平台隐私授权弹窗规则更新，曝光日志完整率和数据回传时效同步恶化",
         handling="标注为高风险干扰，先修复授权与日志链路再恢复评估"),
    dict(event_id="SHK-03", event_type="季节性", severity="低", rank=1,
         start=date(2026, 2, 23), end=date(2026, 3, 1),
         affected_arms="对照组+实验组", affected_metrics="婴童寝居与喂养品类需求",
         evidence="开学季前后婴童用品搜索需求自然上行，无单边实验组定向曝光",
         handling="标注季节背景，保留样本并做组间均衡检查"),
]
# 事件与巡检周的重叠周次、重叠天数由自然日起止和周起止实算，不在输入中预置。
for ev in shock_events:
    overlap_weeks = {}
    for w in weeks:
        overlap_start = max(ev["start"], w["start"])
        overlap_end = min(ev["end"], w["end"])
        overlap_days = (overlap_end - overlap_start).days + 1
        if overlap_days > 0:
            overlap_weeks[w["week_id"]] = overlap_days
    ev["overlap_weeks"] = overlap_weeks
assert [ev["overlap_weeks"] for ev in shock_events] == [{"W04": 5}, {"W06": 3}, {"W08": 7}]

weekly_shock = {}
for w in weeks:
    hits = []
    overlap = 0
    for ev in shock_events:
        if w["week_id"] in ev["overlap_weeks"]:
            hits.append(ev)
            overlap += ev["overlap_weeks"][w["week_id"]]
    rank = max([ev["rank"] for ev in hits], default=0)
    weekly_shock[w["week_id"]] = dict(
        events=hits, rank=rank, overlap_days=overlap,
        severity={0: "无", 1: "低", 2: "中", 3: "高"}[rank],
        types="、".join(ev["event_type"] for ev in hits) if hits else "无",
    )


def guardrail_statuses(i):
    vals = []
    min_pay = min(payment_c[i], payment_t[i])
    vals.append("阻断" if min_pay < 96 else "预警" if min_pay < 97 else "正常")
    max_complaint = max(complaint_c[i], complaint_t[i])
    vals.append("阻断" if max_complaint > 4 else "预警" if max_complaint > 2.5 else "正常")
    vals.append("阻断" if p95_latency[i] > 2200 else "预警" if p95_latency[i] > 1800 else "正常")
    vals.append("阻断" if logging_complete[i] < 98 else "预警" if logging_complete[i] < 99.5 else "正常")
    vals.append("阻断" if data_latency[i] > 24 else "预警" if data_latency[i] > 12 else "正常")
    return vals


def allocation_score(dev_pp):
    if dev_pp <= 1:
        return 20
    if dev_pp <= 2:
        return 16
    if dev_pp <= 3:
        return 10
    return 0


def maturity_score(capture_pct, due_total):
    if due_total == 0:
        return 25
    if capture_pct >= 97:
        return 25
    if capture_pct >= 95:
        return 21
    if capture_pct >= 90:
        return 15
    return 5


def attrition_score(rate_pct, imbalance_pp):
    if rate_pct <= Decimal("0.25") and imbalance_pp <= Decimal("0.10"):
        return 20
    if rate_pct <= Decimal("0.50") and imbalance_pp <= Decimal("0.20"):
        return 16
    if rate_pct <= Decimal("0.80") and imbalance_pp <= Decimal("0.35"):
        return 10
    return 0


def shock_score(rank):
    return {0: 15, 1: 12, 2: 8, 3: 3}[rank]


weekly = []
cum_c = 0
cum_t = 0
for i, w in enumerate(weeks):
    cum_c += new_c[i]
    cum_t += new_t[i]
    total_cum = cum_c + cum_t
    alloc_share_pct = dec_pct(cum_t, total_cum)
    alloc_dev_pp = q6(abs(alloc_share_pct - TARGET_ALLOCATION_PCT))
    due_total = due_c[i] + due_t[i]
    obs_total = obs_c[i] + obs_t[i]
    capture_pct = dec_pct(obs_total, due_total) if due_total else Decimal("0.000000")
    rate_c = dec_pct(conv_c[i], obs_c[i]) if obs_c[i] else Decimal("0.000000")
    rate_t = dec_pct(conv_t[i], obs_t[i]) if obs_t[i] else Decimal("0.000000")
    effect_diff = q6(rate_t - rate_c) if obs_c[i] and obs_t[i] else Decimal("0.000000")
    sufficiency_pct = dec_pct(min(obs_c[i], obs_t[i]), REQUIRED_MATURE_PER_ARM)
    total_loss = loss_c[i] + loss_t[i]
    loss_rate_pct = dec_pct(total_loss, total_cum)
    loss_rate_c = D(loss_c[i]) / D(cum_c)
    loss_rate_t = D(loss_t[i]) / D(cum_t)
    loss_imbalance_pp = q6(abs(loss_rate_c - loss_rate_t) * D(100))
    statuses = guardrail_statuses(i)
    warn_n = statuses.count("预警")
    crit_n = statuses.count("阻断")
    guard_score = max(0, 20 - 3 * warn_n - 10 * crit_n)
    shock = weekly_shock[w["week_id"]]
    comp_scores = dict(
        allocation=allocation_score(float(alloc_dev_pp)),
        maturity=maturity_score(float(capture_pct), due_total),
        attrition=attrition_score(loss_rate_pct, loss_imbalance_pp),
        guardrail=guard_score,
        shock=shock_score(shock["rank"]),
    )
    total_score = sum(comp_scores.values())
    critical_reasons = []
    if crit_n > 0:
        critical_reasons.append(f"护栏阻断{crit_n}项")
    if due_total > 0 and capture_pct < 90:
        critical_reasons.append(f"成熟完成率{float(capture_pct):.6f}%低于90%")
    if loss_rate_pct > Decimal("0.8"):
        critical_reasons.append(f"周流失率{float(loss_rate_pct):.6f}%高于0.8%")
    if loss_imbalance_pp > Decimal("0.35"):
        critical_reasons.append(f"组间流失失衡{float(loss_imbalance_pp):.6f}pp高于0.35pp")
    row = dict(
        idx=w["idx"], week_id=w["week_id"], start=w["start"], end=w["end"],
        new_c=new_c[i], new_t=new_t[i], cum_c=cum_c, cum_t=cum_t, cum_total=total_cum,
        alloc_share_pct=alloc_share_pct, alloc_dev_pp=alloc_dev_pp,
        due_c=due_c[i], due_t=due_t[i], due_total=due_total,
        obs_c=obs_c[i], obs_t=obs_t[i], obs_total=obs_total, capture_pct=capture_pct,
        conv_c=conv_c[i], conv_t=conv_t[i], rate_c=rate_c, rate_t=rate_t,
        effect_diff=effect_diff, sufficiency_pct=sufficiency_pct,
        loss_c=loss_c[i], loss_t=loss_t[i], total_loss=total_loss,
        loss_rate_pct=loss_rate_pct, loss_imbalance_pp=loss_imbalance_pp,
        guardrail_statuses=statuses, guardrail_warnings=warn_n, guardrail_criticals=crit_n,
        shock_rank=shock["rank"], shock_overlap_days=shock["overlap_days"],
        shock_type=shock["types"], shock_severity=shock["severity"],
        component_scores=comp_scores, quality_score=total_score,
        critical=len(critical_reasons) > 0, critical_reasons=critical_reasons,
        effect_stable=False,
    )
    weekly.append(row)

# 效应稳定门：最近4个有效成熟周均为正效应、效应差范围不超过0.5pp，且这些周无严重质量门/高等级冲击。
for row in weekly:
    r = row["idx"]
    if r < 4:
        row["effect_stable"] = False
        continue
    window = weekly[max(0, r - 4):r]
    valid = (
        len(window) == 4
        and all(x["due_total"] > 0 for x in window)
        and all(x["capture_pct"] >= 95 for x in window)
        and all(not x["critical"] for x in window)
        and all(x["shock_rank"] < 3 for x in window)
        and all(x["effect_diff"] > 0 for x in window)
    )
    if valid:
        diffs = [x["effect_diff"] for x in window]
        valid = max(diffs) - min(diffs) <= Decimal("0.5")
    row["effect_stable"] = bool(valid)

for row in weekly:
    if row["critical"]:
        row["recommendation"] = "暂停新增分流"
        row["recommendation_reason"] = "触发严重质量门：" + "；".join(row["critical_reasons"])
    elif row["idx"] >= 8 and row["sufficiency_pct"] >= 100 and row["effect_stable"] and row["quality_score"] >= 80:
        row["recommendation"] = "提前终止"
        row["recommendation_reason"] = (
            f"成熟充足率{float(row['sufficiency_pct']):.6f}%，最近4个有效成熟周效应方向稳定，"
            f"质量总分{row['quality_score']}，可在计划12周前终止并进入决策复核")
    else:
        row["recommendation"] = "继续观察"
        parts = [f"质量总分{row['quality_score']}"]
        if row["shock_rank"]:
            parts.append(f"{row['shock_type']}{row['shock_severity']}冲击需标注")
        if row["idx"] < 8:
            parts.append("未达到最短8周或成熟样本仍不足")
        elif not row["effect_stable"]:
            parts.append("效应稳定门尚未满足")
        row["recommendation_reason"] = "；".join(parts)

recommendation_counts = Counter(row["recommendation"] for row in weekly)
assert sum(recommendation_counts.values()) == WEEK_COUNT
assert recommendation_counts == {"继续观察": 8, "暂停新增分流": 1, "提前终止": 1}, recommendation_counts
assert [row["week_id"] for row in weekly if row["recommendation"] == "暂停新增分流"] == ["W06"]
assert [row["week_id"] for row in weekly if row["recommendation"] == "提前终止"] == ["W10"]

# 金额与计数输入闭合。
for w in weeks:
    for arm in ARMS:
        exp_sum = sum(x["actual"] for x in exposure_detail if x["week"] == w["week_id"] and x["arm"] == arm)
        expected = (new_c if arm == "对照组" else new_t)[w["idx"] - 1]
        assert exp_sum == expected, (w["week_id"], arm, exp_sum, expected)
        mat_obs_sum = sum(x["observed"] for x in mature_detail if x["week"] == w["week_id"] and x["arm"] == arm)
        expected_obs = (obs_c if arm == "对照组" else obs_t)[w["idx"] - 1]
        assert mat_obs_sum == expected_obs, (w["week_id"], arm, mat_obs_sum, expected_obs)
        loss_sum = sum(x["events"] for x in loss_detail if x["week"] == w["week_id"] and x["arm"] == arm)
        expected_loss = (loss_c if arm == "对照组" else loss_t)[w["idx"] - 1]
        assert loss_sum == expected_loss, (w["week_id"], arm, loss_sum, expected_loss)

gmv_weekly = []
for row in weekly:
    gc = sum((x["gmv"] for x in mature_detail if x["week"] == row["week_id"] and x["arm"] == "对照组"), Decimal("0.00"))
    gt = sum((x["gmv"] for x in mature_detail if x["week"] == row["week_id"] and x["arm"] == "实验组"), Decimal("0.00"))
    gmv_weekly.append(dict(week=row["week_id"], control=q2(gc), treatment=q2(gt), total=q2(gc + gt)))
gmv_control_total = q2(sum((x["control"] for x in gmv_weekly), Decimal("0.00")))
gmv_treatment_total = q2(sum((x["treatment"] for x in gmv_weekly), Decimal("0.00")))
gmv_grand_total = q2(sum((x["total"] for x in gmv_weekly), Decimal("0.00")))
gmv_recon_diff = q2(gmv_grand_total - (gmv_control_total + gmv_treatment_total))
assert gmv_recon_diff == Decimal("0.00")

# ============================================================
# 三、附件01 实验设计与周度分流台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "实验设计基线"
design_rows = [
    ["实验编号", EXP_ID, "会员体系长周期实验唯一标识"],
    ["实验名称", EXP_NAME, "新版会员权益、积分任务与会员等级提醒组合干预"],
    ["实验对象", "2026-01-05起符合条件的活跃会员", "排除员工号、测试号、黑名单账号"],
    ["分组机制", "用户ID哈希50/50", "对照组保留旧会员体系，实验组启用新版会员体系"],
    ["计划周期", f"{START_DATE.isoformat()}至{PLANNED_END.isoformat()}，共{PLANNED_WEEKS}周", "最短运行8周，最长不超过12周"],
    ["成熟窗口", f"{MATURITY_DAYS}天", "用户进入实验后观察21天会员复购行为"],
    ["每组成熟样本要求", REQUIRED_MATURE_PER_ARM, "每组至少2400个完成21天测量的样本才可进入终止评估"],
    ["主指标", "21天会员复购转化率", "完成21天测量且有至少1笔会员复购订单的人数占比"],
    ["质量巡检频率", "周度", "每周结束后冻结一次周度质量证据"],
]
write_table(ws, 1, ["设计项", "取值", "说明"], design_rows,
            widths=[22, 54, 84], title=f"{ENTITY} · 附件01 {EXP_NAME}实验设计基线",
            notes=[f"出具主体：{LEGAL_ENTITY}增长实验组。本附件只提供实验设计和分流输入事实，不提供质量评分或实验建议。"])
ws2 = wb.create_sheet("周度分流台账")
weekly_exp_rows = []
for i, w in enumerate(weeks):
    weekly_exp_rows.append([w["week_id"], w["start"], w["end"], planned_new_c[i], new_c[i], planned_new_t[i], new_t[i],
                            f"EXB-{w['week_id']}", "实验分流平台"])
write_table(ws2, 1,
            ["周次", "周开始日", "周结束日", "对照组计划新增暴露", "对照组实际新增暴露",
             "实验组计划新增暴露", "实验组实际新增暴露", "分流批次", "证据来源"],
            weekly_exp_rows, fmts={2: DATE_FMT, 3: DATE_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT},
            widths=[10, 12, 12, 16, 16, 16, 16, 14, 20],
            title=f"{ENTITY} · 附件01 周度分流台账",
            notes=["口径：实际新增暴露以用户首次进入实验分组的日志为准；同一用户跨周不重复计入新增暴露。"])
ws3 = wb.create_sheet("渠道分流明细")
exp_rows = []
for x in exposure_detail:
    exp_rows.append([x["week"], x["arm"], x["channel"], x["planned"], x["actual"], x["batch_id"], x["source"]])
write_table(ws3, 1, ["周次", "组别", "渠道", "计划新增暴露", "实际新增暴露", "批次号", "证据来源"], exp_rows,
            fmts={4: INT_FMT, 5: INT_FMT}, widths=[10, 10, 16, 14, 14, 16, 24],
            title=f"{ENTITY} · 附件01 渠道分流明细",
            notes=["渠道明细用于核对周度分流台账；渠道合计应与周度实际新增暴露闭合。"])
ws4 = wb.create_sheet("分流口径说明")
def_rows = [
    ["新增暴露", "用户在该周首次进入实验分组的日志记录；同一用户只计入首次暴露周"],
    ["计划新增暴露", "分流配置按周下发的目标样本量，不代表质量结论"],
    ["累计暴露", "截至当周结束所有周新增暴露的累计值，由交付物计算"],
    ["分流偏差", "实验组累计占比与50%目标占比的差值，由交付物计算"],
]
write_table(ws4, 1, ["术语", "定义"], def_rows, widths=[18, 104], title=f"{ENTITY} · 附件01 分流口径说明")
wb.save(os.path.join(ATT, "附件01_实验设计与周度分流台账.xlsx"))
print("att01 done")

# ============================================================
# 四、附件02 成熟样本测量台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "周度成熟台账"
mat_rows = []
for i, w in enumerate(weeks):
    mat_rows.append([w["week_id"], due_c[i], obs_c[i], conv_c[i], due_t[i], obs_t[i], conv_t[i],
                     w["end"] + timedelta(days=1), "会员行为宽表"])
write_table(ws, 1,
            ["周次", "对照组应成熟人数", "对照组完成测量人数", "对照组21天复购人数",
             "实验组应成熟人数", "实验组完成测量人数", "实验组21天复购人数", "测量截止日", "证据来源"],
            mat_rows, fmts={2: INT_FMT, 3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: DATE_FMT},
            widths=[10, 16, 16, 16, 16, 16, 16, 12, 20],
            title=f"{ENTITY} · 附件02 周度成熟样本测量台账",
            notes=["口径：应成熟人数指截至当周结束已进入实验满21天的用户；完成测量人数指21天行为结果成功回传并可用于分析的样本。"])
ws2 = wb.create_sheet("渠道成熟明细")
md_rows = []
for x in mature_detail:
    md_rows.append([x["week"], x["arm"], x["channel"], x["due"], x["observed"], x["conversions"], x["gmv"], x["cutoff"], x["source"]])
write_table(ws2, 1,
            ["周次", "组别", "渠道", "应成熟人数", "完成测量人数", "21天复购人数", "21天复购GMV元", "测量截止日", "证据来源"],
            md_rows, fmts={4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: NUM2_FMT, 8: DATE_FMT},
            widths=[10, 10, 16, 14, 14, 14, 16, 12, 26],
            title=f"{ENTITY} · 附件02 渠道成熟明细",
            notes=["渠道成熟明细用于计数与金额勾稽；GMV为完成21天测量样本的会员复购订单金额，不做组间因果抵扣。"])
ws3 = wb.create_sheet("成熟口径规则")
rules = [
    ["成熟窗口", "用户首次进入实验分组后满21天"],
    ["应成熟人数", "截至周结束日，首次暴露时间已达21天的用户"],
    ["完成测量人数", "21天行为结果成功回传、主键完整且通过重复样本校验的用户"],
    ["21天复购人数", "完成测量用户在成熟窗口内至少产生1笔会员复购订单"],
    ["成熟完成率", "完成测量人数/应成熟人数，由交付物计算"],
    ["成熟充足率", "min(对照组完成测量人数,实验组完成测量人数)/2400，由交付物计算"],
]
write_table(ws3, 1, ["术语", "定义"], rules, widths=[20, 108], title=f"{ENTITY} · 附件02 成熟口径规则")
wb.save(os.path.join(ATT, "附件02_成熟样本测量台账.xlsx"))
print("att02 done")

# ============================================================
# 五、附件03 样本流失事件明细
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "流失事件明细"
loss_rows = []
for x in loss_detail:
    loss_rows.append([x["week"], x["arm"], x["reason"], x["events"], x["batch_id"], x["source"]])
write_table(ws, 1, ["周次", "组别", "流失原因", "事件数", "批次号", "证据来源"], loss_rows,
            fmts={4: INT_FMT}, widths=[10, 10, 18, 10, 18, 24],
            title=f"{ENTITY} · 附件03 样本流失事件明细",
            notes=["事件数按周归集；同一用户如同周触发多个原因，以最高优先级原因计入一次。优先级：撤回授权、账号合并、触达失败、重复样本剔除。"])
ws2 = wb.create_sheet("流失口径定义")
reason_rows = [
    ["撤回授权", "用户撤回实验或会员行为追踪授权，后续行为不可完整测量"],
    ["账号合并", "同一自然人多个账号合并，原实验身份不再独立存在"],
    ["触达失败", "短信、push、站内信连续不可用，无法确认会员权益触达"],
    ["重复样本剔除", "设备、手机号或会员ID重复导致样本资格被剔除"],
    ["周流失率", "当周两类组别流失事件合计 ÷ 截至当周结束累计总暴露人数"],
    ["组间流失失衡pp", "对照组当周流失事件/对照组累计暴露 与 实验组当周流失事件/实验组累计暴露 的差值绝对值，以pp表示"],
]
write_table(ws2, 1, ["术语", "定义"], reason_rows, widths=[18, 108], title=f"{ENTITY} · 附件03 流失口径定义")
ws3 = wb.create_sheet("流失阈值规则")
loss_rules = [
    ["健康", "周流失率≤0.25%且组间流失失衡≤0.10pp", "流失得分20"],
    ["关注", "周流失率≤0.50%且组间流失失衡≤0.20pp", "流失得分16"],
    ["异常", "周流失率≤0.80%且组间流失失衡≤0.35pp", "流失得分10"],
    ["严重", "周流失率>0.80%或组间流失失衡>0.35pp", "流失得分0并触发严重质量门"],
]
write_table(ws3, 1, ["等级", "阈值", "质量含义"], loss_rules, widths=[12, 76, 42],
            title=f"{ENTITY} · 附件03 样本流失阈值规则")
wb.save(os.path.join(ATT, "附件03_样本流失事件明细.xlsx"))
print("att03 done")

# ============================================================
# 六、附件04 外部冲击事件登记
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "冲击事件登记"
ev_rows = []
for ev in shock_events:
    ev_rows.append([ev["event_id"], ev["event_type"], ev["severity"], ev["start"], ev["end"],
                    ev["affected_arms"], ev["affected_metrics"], ev["evidence"], ev["handling"]])
write_table(ws, 1,
            ["事件编号", "事件类型", "严重度", "开始日", "结束日", "影响组别", "影响指标", "证据摘记", "预设处理"],
            ev_rows, fmts={4: DATE_FMT, 5: DATE_FMT}, widths=[10, 14, 10, 12, 12, 18, 30, 78, 54],
            title=f"{ENTITY} · 附件04 外部冲击事件登记",
            notes=["外部冲击只作为运行质量与解释性风险证据；本附件不预置重叠周次或重叠天数，需结合巡检周历与事件起止日复算。"])
ws2 = wb.create_sheet("巡检周历")
cal_rows = []
for w in weeks:
    cal_rows.append([w["week_id"], w["start"], w["end"], 7])
write_table(ws2, 1, ["周次", "周开始日", "周结束日", "自然日天数"], cal_rows,
            fmts={2: DATE_FMT, 3: DATE_FMT, 4: INT_FMT}, widths=[10, 12, 12, 12],
            title=f"{ENTITY} · 附件04 巡检周历",
            notes=["周历只提供时间窗，不给出冲击是否存在、最高严重度或重叠天数。"])
ws3 = wb.create_sheet("冲击标注规则")
shock_rules = [
    ["无", "无已登记外部冲击", "冲击得分15"],
    ["低", "季节性或弱外部扰动，影响双组且无可证伪单边暴露", "冲击得分12"],
    ["中", "竞品大促或平台活动持续3-7天，可能改变转化基线", "冲击得分8"],
    ["高", "平台规则、埋点、授权或交易链路变化，影响测量完整性", "冲击得分3并进入严重质量复核"],
]
write_table(ws3, 1, ["严重度", "判定口径", "质量含义"], shock_rules, widths=[10, 84, 48],
            title=f"{ENTITY} · 附件04 冲击标注规则")
wb.save(os.path.join(ATT, "附件04_外部冲击事件登记.xlsx"))
print("att04 done")

# ============================================================
# 七、附件05 护栏指标与数据质量台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "周度护栏原始指标"
gr_rows = []
for i, w in enumerate(weeks):
    gr_rows.append([w["week_id"], payment_c[i], payment_t[i], complaint_c[i], complaint_t[i],
                    p95_latency[i], logging_complete[i], data_latency[i], w["end"] + timedelta(days=1)])
write_table(ws, 1,
            ["周次", "对照组支付成功率%", "实验组支付成功率%", "对照组投诉率/千次", "实验组投诉率/千次",
             "页面P95延迟ms", "曝光日志完整率%", "指标数据延迟小时", "数据截止日"],
            gr_rows, fmts={2: NUM2_FMT, 3: NUM2_FMT, 4: NUM2_FMT, 5: NUM2_FMT, 6: INT_FMT, 7: NUM2_FMT, 8: INT_FMT, 9: DATE_FMT},
            widths=[10, 16, 16, 16, 16, 14, 16, 16, 12],
            title=f"{ENTITY} · 附件05 周度护栏原始指标",
            notes=["本附件只提供护栏与数据质量原始观测；预警/阻断状态由交付物根据阈值规则计算。"])
ws2 = wb.create_sheet("护栏阈值规则")
gr_rules = [
    ["支付成功率", "任一组<96%为阻断；96%至97%之间为预警"],
    ["投诉率", "任一组>4.0/千次为阻断；2.5至4.0/千次之间为预警"],
    ["页面P95延迟", ">2200ms为阻断；1800至2200ms之间为预警"],
    ["曝光日志完整率", "<98%为阻断；98%至99.5%之间为预警"],
    ["指标数据延迟", ">24小时为阻断；12至24小时之间为预警"],
    ["护栏得分", "20-3×预警数-10×阻断数，最低0分"],
]
write_table(ws2, 1, ["检查项", "阈值口径"], gr_rules, widths=[22, 108], title=f"{ENTITY} · 附件05 护栏阈值规则")
ws3 = wb.create_sheet("数据批次质量")
qc_rows = []
for i, w in enumerate(weeks):
    rows_n = new_c[i] + new_t[i]
    missing = 1 if i not in {5, 6} else (42 if i == 5 else 3)
    dup = 0 if i not in {5, 8} else (18 if i == 5 else 1)
    qc_rows.append([w["week_id"], f"DQB-{w['week_id']}", rows_n, missing, dup, w["end"] + timedelta(days=1)])
write_table(ws3, 1, ["周次", "数据批次号", "曝光行数", "主键缺失行数", "重复行数", "批次截止日"], qc_rows,
            fmts={3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: DATE_FMT}, widths=[10, 16, 12, 14, 12, 12],
            title=f"{ENTITY} · 附件05 数据批次质量")
wb.save(os.path.join(ATT, "附件05_护栏指标与数据质量台账.xlsx"))
print("att05 done")

# ============================================================
# 八、交付物：长周期实验周度质量巡检报告（真实公式+OOXML缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_main = wb.active
ws_main.title = "周度质量总览"
ws_loss = wb.create_sheet("样本流失监控")
ws_shock = wb.create_sheet("外部冲击标注")
ws_guard = wb.create_sheet("护栏数据质量")
ws_recon = wb.create_sheet("分流成熟勾稽")
ws_money = wb.create_sheet("金额勾稽与计数闭合")
ws_rules = wb.create_sheet("评分规则复核")
ws_report = wb.create_sheet("终审报告建议")

DATA_FIRST = 4
DATA_LAST = DATA_FIRST + WEEK_COUNT - 1

# ---- 护栏数据质量（先写，供总览引用） ----
guard_headers = ["周次", "对照支付成功率%", "实验支付成功率%", "对照投诉率/千次", "实验投诉率/千次",
                 "页面P95延迟ms", "曝光日志完整率%", "指标数据延迟小时", "支付状态", "投诉状态",
                 "延迟状态", "日志状态", "回传状态", "预警数", "阻断数"]
for c, h in enumerate(guard_headers, 1):
    put(ws_guard, 3, c, h, bold=True, fill=HDR_FILL)
ws_guard.cell(row=1, column=1, value=f"{ENTITY} · {EXP_BATCH} 护栏指标与数据质量判定").font = TITLE_FONT
ws_guard.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(guard_headers))
for i, row in enumerate(weekly, DATA_FIRST):
    vals = [
        row["week_id"], payment_c[i - DATA_FIRST], payment_t[i - DATA_FIRST], complaint_c[i - DATA_FIRST], complaint_t[i - DATA_FIRST],
        p95_latency[i - DATA_FIRST], logging_complete[i - DATA_FIRST], data_latency[i - DATA_FIRST],
        (f"=IF(MIN(B{i},C{i})<96,\"阻断\",IF(MIN(B{i},C{i})<97,\"预警\",\"正常\"))", row["guardrail_statuses"][0]),
        (f"=IF(MAX(D{i},E{i})>4,\"阻断\",IF(MAX(D{i},E{i})>2.5,\"预警\",\"正常\"))", row["guardrail_statuses"][1]),
        (f"=IF(F{i}>2200,\"阻断\",IF(F{i}>1800,\"预警\",\"正常\"))", row["guardrail_statuses"][2]),
        (f"=IF(G{i}<98,\"阻断\",IF(G{i}<99.5,\"预警\",\"正常\"))", row["guardrail_statuses"][3]),
        (f"=IF(H{i}>24,\"阻断\",IF(H{i}>12,\"预警\",\"正常\"))", row["guardrail_statuses"][4]),
        (f"=COUNTIF(I{i}:M{i},\"预警\")", row["guardrail_warnings"]),
        (f"=COUNTIF(I{i}:M{i},\"阻断\")", row["guardrail_criticals"]),
    ]
    for col, val in enumerate(vals, 1):
        fmt = INT_FMT if col in {6, 8, 14, 15} else NUM2_FMT if col in {2, 3, 4, 5, 7} else None
        put(ws_guard, i, col, val, fmt=fmt)
autowidth(ws_guard, [10, 15, 15, 15, 15, 14, 16, 14, 10, 10, 10, 10, 10, 10, 10])
wrap_all(ws_guard)
ws_guard.freeze_panes = "A4"

# ---- 外部冲击标注 ----
shock_headers = ["事件编号", "事件类型", "严重度", "开始日", "结束日", "影响组别", "影响指标", "证据摘记", "预设处理"]
for c, h in enumerate(shock_headers, 1):
    put(ws_shock, 3, c, h, bold=True, fill=HDR_FILL)
ws_shock.cell(row=1, column=1, value=f"{ENTITY} · {EXP_BATCH} 外部冲击事件标注").font = TITLE_FONT
ws_shock.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
for r, ev in enumerate(shock_events, 4):
    vals = [ev["event_id"], ev["event_type"], ev["severity"], ev["start"], ev["end"], ev["affected_arms"],
            ev["affected_metrics"], ev["evidence"], ev["handling"]]
    for col, val in enumerate(vals, 1):
        put(ws_shock, r, col, val, fmt=DATE_FMT if col in {4, 5} else None)
ws_shock.cell(row=10, column=1, value="周度冲击标注矩阵").font = TITLE_FONT
cal_headers = ["周次", "是否有冲击", "事件类型", "冲击等级数值", "重叠天数", "最高严重度", "巡检标注", "周开始日", "周结束日"]
for c, h in enumerate(cal_headers, 1):
    put(ws_shock, 12, c, h, bold=True, fill=HDR_FILL)
for i, row in enumerate(weekly, DATA_FIRST):
    rr = i + 9  # W01 -> row13
    annotation = (
        f"{row['shock_type']}{row['shock_severity']}冲击重叠{row['shock_overlap_days']}天，需纳入解释性敏感性复核"
        if row["shock_rank"] else "无已登记外部冲击，按常规周度巡检"
    )
    overlap_formula = (
        f"=MAX(0,MIN(I{rr},$E$4)-MAX(H{rr},$D$4)+1)"
        f"+MAX(0,MIN(I{rr},$E$5)-MAX(H{rr},$D$5)+1)"
        f"+MAX(0,MIN(I{rr},$E$6)-MAX(H{rr},$D$6)+1)"
    )
    vals = [
        row["week_id"],
        (f"=IF(D{rr}>0,\"是\",\"否\")", "是" if row["shock_rank"] else "否"),
        row["shock_type"],
        (f"=IF(F{rr}=\"高\",3,IF(F{rr}=\"中\",2,IF(F{rr}=\"低\",1,0)))", row["shock_rank"]),
        (overlap_formula, row["shock_overlap_days"]),
        row["shock_severity"],
        annotation,
        row["start"],
        row["end"],
    ]
    for col, val in enumerate(vals, 1):
        fmt = INT_FMT if col in {4, 5} else DATE_FMT if col in {8, 9} else None
        put(ws_shock, rr, col, val, fmt=fmt)
# 周度矩阵的重叠天数由事件起止日和周起止日公式实算；冲击等级由严重度文本公式映射。
autowidth(ws_shock, [12, 14, 22, 12, 12, 12, 86, 12, 12])
wrap_all(ws_shock)

# ---- 样本流失监控 ----
summary_headers = ["周次", "对照组流失", "实验组流失", "周流失合计", "撤回授权", "账号合并", "触达失败", "重复样本剔除", "计数闭合"]
for c, h in enumerate(summary_headers, 1):
    put(ws_loss, 3, c, h, bold=True, fill=HDR_FILL)
ws_loss.cell(row=1, column=1, value=f"{ENTITY} · {EXP_BATCH} 样本流失监控").font = TITLE_FONT
ws_loss.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(summary_headers))
LOSS_DETAIL_FIRST = 20
LOSS_DETAIL_LAST = LOSS_DETAIL_FIRST + len(loss_detail) - 1
for row in weekly:
    r = DATA_FIRST + row["idx"] - 1
    wid = row["week_id"]
    reason_totals = {reason: sum(x["events"] for x in loss_detail if x["week"] == wid and x["reason"] == reason) for reason in LOSS_REASONS}
    vals = [
        wid,
        (f"=SUMIFS($D${LOSS_DETAIL_FIRST}:$D${LOSS_DETAIL_LAST},$A${LOSS_DETAIL_FIRST}:$A${LOSS_DETAIL_LAST},\"{wid}\",$B${LOSS_DETAIL_FIRST}:$B${LOSS_DETAIL_LAST},\"对照组\")", row["loss_c"]),
        (f"=SUMIFS($D${LOSS_DETAIL_FIRST}:$D${LOSS_DETAIL_LAST},$A${LOSS_DETAIL_FIRST}:$A${LOSS_DETAIL_LAST},\"{wid}\",$B${LOSS_DETAIL_FIRST}:$B${LOSS_DETAIL_LAST},\"实验组\")", row["loss_t"]),
        (f"=B{r}+C{r}", row["total_loss"]),
    ]
    for reason in LOSS_REASONS:
        vals.append((f"=SUMIFS($D${LOSS_DETAIL_FIRST}:$D${LOSS_DETAIL_LAST},$A${LOSS_DETAIL_FIRST}:$A${LOSS_DETAIL_LAST},\"{wid}\",$C${LOSS_DETAIL_FIRST}:$C${LOSS_DETAIL_LAST},\"{reason}\")", reason_totals[reason]))
    vals.append((f"=IF(D{r}=SUM(E{r}:H{r}),\"闭合\",\"不闭合\")", "闭合"))
    for col, val in enumerate(vals, 1):
        put(ws_loss, r, col, val, fmt=INT_FMT if col in {2, 3, 4, 5, 6, 7, 8} else None)
ws_loss.cell(row=17, column=1, value="样本流失原始事件明细").font = TITLE_FONT
loss_detail_headers = ["周次", "组别", "流失原因", "事件数", "批次号", "证据来源"]
for c, h in enumerate(loss_detail_headers, 1):
    put(ws_loss, 19, c, h, bold=True, fill=HDR_FILL)
for rr, x in enumerate(loss_detail, LOSS_DETAIL_FIRST):
    vals = [x["week"], x["arm"], x["reason"], x["events"], x["batch_id"], x["source"]]
    for col, val in enumerate(vals, 1):
        put(ws_loss, rr, col, val, fmt=INT_FMT if col == 4 else None)
autowidth(ws_loss, [10, 12, 12, 12, 12, 12, 12, 14, 10])
wrap_all(ws_loss)
ws_loss.freeze_panes = "A4"

# ---- 分流成熟勾稽：先写原始明细区，再写周度闭合区 ----
ws_recon.cell(row=1, column=1, value=f"{ENTITY} · {EXP_BATCH} 分流与成熟计数勾稽").font = TITLE_FONT
recon_headers = ["周次", "台账对照新增", "明细对照新增", "对照新增差", "台账实验新增", "明细实验新增", "实验新增差",
                 "台账对照成熟", "明细对照成熟", "对照成熟差", "台账实验成熟", "明细实验成熟", "实验成熟差", "闭合状态"]
for c, h in enumerate(recon_headers, 1):
    put(ws_recon, 3, c, h, bold=True, fill=HDR_FILL)
EXP_DETAIL_FIRST = 22
EXP_DETAIL_LAST = EXP_DETAIL_FIRST + len(exposure_detail) - 1
MAT_DETAIL_FIRST = 90
MAT_DETAIL_LAST = MAT_DETAIL_FIRST + len(mature_detail) - 1
for row in weekly:
    r = DATA_FIRST + row["idx"] - 1
    wid = row["week_id"]
    exp_detail_c = sum(x["actual"] for x in exposure_detail if x["week"] == wid and x["arm"] == "对照组")
    exp_detail_t = sum(x["actual"] for x in exposure_detail if x["week"] == wid and x["arm"] == "实验组")
    mat_detail_c = sum(x["observed"] for x in mature_detail if x["week"] == wid and x["arm"] == "对照组")
    mat_detail_t = sum(x["observed"] for x in mature_detail if x["week"] == wid and x["arm"] == "实验组")
    vals = [
        wid,
        row["new_c"],
        (f"=SUMIFS($E${EXP_DETAIL_FIRST}:$E${EXP_DETAIL_LAST},$A${EXP_DETAIL_FIRST}:$A${EXP_DETAIL_LAST},\"{wid}\",$B${EXP_DETAIL_FIRST}:$B${EXP_DETAIL_LAST},\"对照组\")", exp_detail_c),
        (f"=B{r}-C{r}", row["new_c"] - exp_detail_c),
        row["new_t"],
        (f"=SUMIFS($E${EXP_DETAIL_FIRST}:$E${EXP_DETAIL_LAST},$A${EXP_DETAIL_FIRST}:$A${EXP_DETAIL_LAST},\"{wid}\",$B${EXP_DETAIL_FIRST}:$B${EXP_DETAIL_LAST},\"实验组\")", exp_detail_t),
        (f"=E{r}-F{r}", row["new_t"] - exp_detail_t),
        row["obs_c"],
        (f"=SUMIFS($E${MAT_DETAIL_FIRST}:$E${MAT_DETAIL_LAST},$A${MAT_DETAIL_FIRST}:$A${MAT_DETAIL_LAST},\"{wid}\",$B${MAT_DETAIL_FIRST}:$B${MAT_DETAIL_LAST},\"对照组\")", mat_detail_c),
        (f"=H{r}-I{r}", row["obs_c"] - mat_detail_c),
        row["obs_t"],
        (f"=SUMIFS($E${MAT_DETAIL_FIRST}:$E${MAT_DETAIL_LAST},$A${MAT_DETAIL_FIRST}:$A${MAT_DETAIL_LAST},\"{wid}\",$B${MAT_DETAIL_FIRST}:$B${MAT_DETAIL_LAST},\"实验组\")", mat_detail_t),
        (f"=K{r}-L{r}", row["obs_t"] - mat_detail_t),
        (f"=IF(AND(D{r}=0,G{r}=0,J{r}=0,M{r}=0),\"闭合\",\"不闭合\")", "闭合"),
    ]
    for col, val in enumerate(vals, 1):
        put(ws_recon, r, col, val, fmt=INT_FMT if col in set(range(2, 14)) else None)
ws_recon.cell(row=18, column=1, value="分流渠道原始明细").font = TITLE_FONT
for c, h in enumerate(["周次", "组别", "渠道", "计划新增", "实际新增", "批次号"], 1):
    put(ws_recon, 20, c, h, bold=True, fill=HDR_FILL)
for rr, x in enumerate(exposure_detail, EXP_DETAIL_FIRST):
    vals = [x["week"], x["arm"], x["channel"], x["planned"], x["actual"], x["batch_id"]]
    for col, val in enumerate(vals, 1):
        put(ws_recon, rr, col, val, fmt=INT_FMT if col in {4, 5} else None)
ws_recon.cell(row=86, column=1, value="成熟渠道原始明细").font = TITLE_FONT
for c, h in enumerate(["周次", "组别", "渠道", "应成熟", "完成测量", "21天复购", "复购GMV元"], 1):
    put(ws_recon, 88, c, h, bold=True, fill=HDR_FILL)
for rr, x in enumerate(mature_detail, MAT_DETAIL_FIRST):
    vals = [x["week"], x["arm"], x["channel"], x["due"], x["observed"], x["conversions"], x["gmv"]]
    for col, val in enumerate(vals, 1):
        put(ws_recon, rr, col, val, fmt=INT_FMT if col in {4, 5, 6} else NUM2_FMT if col == 7 else None)
autowidth(ws_recon, [10] + [13] * 13)
wrap_all(ws_recon)
ws_recon.freeze_panes = "A4"

# ---- 周度质量总览 ----
main_headers = ["周次", "开始日期", "结束日期", "对照新增暴露", "实验新增暴露", "对照累计暴露", "实验累计暴露",
                "累计总暴露", "实验组累计占比%", "分流偏差pp", "对照应成熟", "实验应成熟", "对照已成熟", "实验已成熟",
                "成熟完成率%", "对照转化人数", "实验转化人数", "对照转化率%", "实验转化率%", "效应差pp", "成熟充足率%",
                "对照流失事件", "实验流失事件", "周流失事件合计", "周流失率%", "组间流失失衡pp", "护栏预警数", "护栏阻断数",
                "冲击等级", "冲击影响天数", "分流得分", "成熟得分", "流失得分", "护栏得分", "冲击得分", "质量总分",
                "严重质量门", "效应稳定门", "周建议", "建议依据"]
main_col = {h: i + 1 for i, h in enumerate(main_headers)}
CL = {h: get_column_letter(i) for h, i in main_col.items()}
for c, h in enumerate(main_headers, 1):
    put(ws_main, 3, c, h, bold=True, fill=HDR_FILL)
ws_main.cell(row=1, column=1, value=f"{ENTITY} · {EXP_BATCH} 长周期实验周度质量巡检总览").font = TITLE_FONT
ws_main.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(main_headers))

percent_cols = {"实验组累计占比%", "分流偏差pp", "成熟完成率%", "对照转化率%", "实验转化率%", "效应差pp", "成熟充足率%", "周流失率%", "组间流失失衡pp"}
int_cols = {"对照新增暴露", "实验新增暴露", "对照累计暴露", "实验累计暴露", "累计总暴露", "对照应成熟", "实验应成熟",
            "对照已成熟", "实验已成熟", "对照转化人数", "实验转化人数", "对照流失事件", "实验流失事件", "周流失事件合计",
            "护栏预警数", "护栏阻断数", "冲击等级", "冲击影响天数", "分流得分", "成熟得分", "流失得分", "护栏得分", "冲击得分", "质量总分"}

for row in weekly:
    r = DATA_FIRST + row["idx"] - 1
    stable_start = max(DATA_FIRST, r - 3)
    stable_formula = (
        f"=IF(AND(COUNTIFS(${CL['对照应成熟']}${stable_start}:${CL['对照应成熟']}${r},\">0\","
        f"${CL['实验应成熟']}${stable_start}:${CL['实验应成熟']}${r},\">0\","
        f"${CL['成熟完成率%']}${stable_start}:${CL['成熟完成率%']}${r},\">=95\","
        f"${CL['严重质量门']}${stable_start}:${CL['严重质量门']}${r},\"否\","
        f"${CL['冲击等级']}${stable_start}:${CL['冲击等级']}${r},\"<3\")=4,"
        f"COUNTIF(${CL['效应差pp']}${stable_start}:${CL['效应差pp']}${r},\">0\")=4,"
        f"MAX(${CL['效应差pp']}${stable_start}:${CL['效应差pp']}${r})-MIN(${CL['效应差pp']}${stable_start}:${CL['效应差pp']}${r})<=0.5),\"是\",\"否\")"
    )
    values = {
        "周次": row["week_id"],
        "开始日期": row["start"],
        "结束日期": row["end"],
        "对照新增暴露": row["new_c"],
        "实验新增暴露": row["new_t"],
        "对照累计暴露": (f"=SUM(${CL['对照新增暴露']}$4:${CL['对照新增暴露']}{r})", row["cum_c"]),
        "实验累计暴露": (f"=SUM(${CL['实验新增暴露']}$4:${CL['实验新增暴露']}{r})", row["cum_t"]),
        "累计总暴露": (f"={CL['对照累计暴露']}{r}+{CL['实验累计暴露']}{r}", row["cum_total"]),
        "实验组累计占比%": (f"=ROUND({CL['实验累计暴露']}{r}/{CL['累计总暴露']}{r}*100,6)", row["alloc_share_pct"]),
        "分流偏差pp": (f"=ROUND(ABS({CL['实验组累计占比%']}{r}-50),6)", row["alloc_dev_pp"]),
        "对照应成熟": row["due_c"],
        "实验应成熟": row["due_t"],
        "对照已成熟": row["obs_c"],
        "实验已成熟": row["obs_t"],
        "成熟完成率%": (f"=IF({CL['对照应成熟']}{r}+{CL['实验应成熟']}{r}=0,0,ROUND(({CL['对照已成熟']}{r}+{CL['实验已成熟']}{r})/({CL['对照应成熟']}{r}+{CL['实验应成熟']}{r})*100,6))", row["capture_pct"]),
        "对照转化人数": row["conv_c"],
        "实验转化人数": row["conv_t"],
        "对照转化率%": (f"=IF({CL['对照已成熟']}{r}=0,0,ROUND({CL['对照转化人数']}{r}/{CL['对照已成熟']}{r}*100,6))", row["rate_c"]),
        "实验转化率%": (f"=IF({CL['实验已成熟']}{r}=0,0,ROUND({CL['实验转化人数']}{r}/{CL['实验已成熟']}{r}*100,6))", row["rate_t"]),
        "效应差pp": (f"=IF(OR({CL['对照已成熟']}{r}=0,{CL['实验已成熟']}{r}=0),0,ROUND({CL['实验转化率%']}{r}-{CL['对照转化率%']}{r},6))", row["effect_diff"]),
        "成熟充足率%": (f"=ROUND(MIN({CL['对照已成熟']}{r},{CL['实验已成熟']}{r})/{REQUIRED_MATURE_PER_ARM}*100,6)", row["sufficiency_pct"]),
        "对照流失事件": (f"='样本流失监控'!B{r}", row["loss_c"]),
        "实验流失事件": (f"='样本流失监控'!C{r}", row["loss_t"]),
        "周流失事件合计": (f"={CL['对照流失事件']}{r}+{CL['实验流失事件']}{r}", row["total_loss"]),
        "周流失率%": (f"=ROUND({CL['周流失事件合计']}{r}/{CL['累计总暴露']}{r}*100,6)", row["loss_rate_pct"]),
        "组间流失失衡pp": (f"=ROUND(ABS({CL['对照流失事件']}{r}/{CL['对照累计暴露']}{r}-{CL['实验流失事件']}{r}/{CL['实验累计暴露']}{r})*100,6)", row["loss_imbalance_pp"]),
        "护栏预警数": (f"='护栏数据质量'!N{r}", row["guardrail_warnings"]),
        "护栏阻断数": (f"='护栏数据质量'!O{r}", row["guardrail_criticals"]),
        "冲击等级": (f"='外部冲击标注'!D{r + 9}", row["shock_rank"]),
        "冲击影响天数": (f"='外部冲击标注'!E{r + 9}", row["shock_overlap_days"]),
        "分流得分": (f"=IF({CL['分流偏差pp']}{r}<=1,20,IF({CL['分流偏差pp']}{r}<=2,16,IF({CL['分流偏差pp']}{r}<=3,10,0)))", row["component_scores"]["allocation"]),
        "成熟得分": (f"=IF({CL['对照应成熟']}{r}+{CL['实验应成熟']}{r}=0,25,IF({CL['成熟完成率%']}{r}>=97,25,IF({CL['成熟完成率%']}{r}>=95,21,IF({CL['成熟完成率%']}{r}>=90,15,5))))", row["component_scores"]["maturity"]),
        "流失得分": (f"=IF(AND({CL['周流失率%']}{r}<=0.25,{CL['组间流失失衡pp']}{r}<=0.1),20,IF(AND({CL['周流失率%']}{r}<=0.5,{CL['组间流失失衡pp']}{r}<=0.2),16,IF(AND({CL['周流失率%']}{r}<=0.8,{CL['组间流失失衡pp']}{r}<=0.35),10,0)))", row["component_scores"]["attrition"]),
        "护栏得分": (f"=MAX(0,20-3*{CL['护栏预警数']}{r}-10*{CL['护栏阻断数']}{r})", row["component_scores"]["guardrail"]),
        "冲击得分": (f"=IF({CL['冲击等级']}{r}=0,15,IF({CL['冲击等级']}{r}=1,12,IF({CL['冲击等级']}{r}=2,8,3)))", row["component_scores"]["shock"]),
        "质量总分": (f"=SUM({CL['分流得分']}{r}:{CL['冲击得分']}{r})", row["quality_score"]),
        "严重质量门": (f"=IF(OR({CL['护栏阻断数']}{r}>0,AND({CL['对照应成熟']}{r}+{CL['实验应成熟']}{r}>0,{CL['成熟完成率%']}{r}<90),{CL['周流失率%']}{r}>0.8,{CL['组间流失失衡pp']}{r}>0.35),\"是\",\"否\")", "是" if row["critical"] else "否"),
        "效应稳定门": (stable_formula, "是" if row["effect_stable"] else "否"),
        "周建议": (f"=IF({CL['严重质量门']}{r}=\"是\",\"暂停新增分流\",IF(AND(ROW()-3>=8,{CL['成熟充足率%']}{r}>=100,{CL['效应稳定门']}{r}=\"是\",{CL['质量总分']}{r}>=80),\"提前终止\",\"继续观察\"))", row["recommendation"]),
        "建议依据": row["recommendation_reason"],
    }
    for name in main_headers:
        col = main_col[name]
        fmt = DATE_FMT if name in {"开始日期", "结束日期"} else INT_FMT if name in int_cols else PCTPTS_FMT if name in percent_cols else None
        put(ws_main, r, col, values[name], fmt=fmt)
autowidth(ws_main, [10, 12, 12, 12, 12, 12, 12, 12, 14, 12, 12, 12, 12, 12, 13, 12, 12, 12, 12, 12, 13,
                    12, 12, 13, 12, 14, 11, 11, 10, 12, 10, 10, 10, 10, 10, 10, 11, 11, 14, 78])
wrap_all(ws_main)
ws_main.freeze_panes = "D4"

# ---- 金额勾稽与计数闭合 ----
money_headers = ["周次", "对照组GMV元", "实验组GMV元", "周GMV合计元", "对照转化人数", "实验转化人数", "转化合计", "成熟样本合计"]
for c, h in enumerate(money_headers, 1):
    put(ws_money, 3, c, h, bold=True, fill=HDR_FILL)
ws_money.cell(row=1, column=1, value=f"{ENTITY} · {EXP_BATCH} 金额勾稽与计数闭合").font = TITLE_FONT
ws_money.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(money_headers))
for row in weekly:
    r = DATA_FIRST + row["idx"] - 1
    wid = row["week_id"]
    gm = gmv_weekly[row["idx"] - 1]
    vals = [
        wid,
        (f"=SUMIFS('分流成熟勾稽'!$G${MAT_DETAIL_FIRST}:$G${MAT_DETAIL_LAST},'分流成熟勾稽'!$A${MAT_DETAIL_FIRST}:$A${MAT_DETAIL_LAST},\"{wid}\",'分流成熟勾稽'!$B${MAT_DETAIL_FIRST}:$B${MAT_DETAIL_LAST},\"对照组\")", gm["control"]),
        (f"=SUMIFS('分流成熟勾稽'!$G${MAT_DETAIL_FIRST}:$G${MAT_DETAIL_LAST},'分流成熟勾稽'!$A${MAT_DETAIL_FIRST}:$A${MAT_DETAIL_LAST},\"{wid}\",'分流成熟勾稽'!$B${MAT_DETAIL_FIRST}:$B${MAT_DETAIL_LAST},\"实验组\")", gm["treatment"]),
        (f"=B{r}+C{r}", gm["total"]),
        (f"='周度质量总览'!{CL['对照转化人数']}{r}", row["conv_c"]),
        (f"='周度质量总览'!{CL['实验转化人数']}{r}", row["conv_t"]),
        (f"=E{r}+F{r}", row["conv_c"] + row["conv_t"]),
        (f"='周度质量总览'!{CL['对照已成熟']}{r}+'周度质量总览'!{CL['实验已成熟']}{r}", row["obs_total"]),
    ]
    for col, val in enumerate(vals, 1):
        put(ws_money, r, col, val, fmt=NUM2_FMT if col in {2, 3, 4} else INT_FMT if col > 4 else None)
summary_rows = [
    ("对照组GMV合计元", (f"=SUM(B{DATA_FIRST}:B{DATA_LAST})", gmv_control_total)),
    ("实验组GMV合计元", (f"=SUM(C{DATA_FIRST}:C{DATA_LAST})", gmv_treatment_total)),
    ("周GMV总计元", (f"=SUM(D{DATA_FIRST}:D{DATA_LAST})", gmv_grand_total)),
    ("分组勾稽合计元", ("=B17+B18", q2(gmv_control_total + gmv_treatment_total))),
    ("金额勾稽差元", ("=ROUND(B19-B20,2)", gmv_recon_diff)),
    ("金额勾稽状态", ("=IF(B21=0,\"闭合\",\"不闭合\")", "闭合")),
]
for rr, (label, val) in enumerate(summary_rows, 17):
    put(ws_money, rr, 1, label, bold=True)
    put(ws_money, rr, 2, val, fmt=NUM2_FMT if rr <= 21 else None)
count_rows = [
    ("分流新增计数勾稽差", (f"=SUM('分流成熟勾稽'!D{DATA_FIRST}:D{DATA_LAST})+SUM('分流成熟勾稽'!G{DATA_FIRST}:G{DATA_LAST})", 0), "应为0"),
    ("成熟样本计数勾稽差", (f"=SUM('分流成熟勾稽'!J{DATA_FIRST}:J{DATA_LAST})+SUM('分流成熟勾稽'!M{DATA_FIRST}:M{DATA_LAST})", 0), "应为0"),
    ("周建议计数闭合", ("='评分规则复核'!B33", 0), "10周=继续+暂停+提前终止时此差为0"),
]
for rr, (label, val, note) in enumerate(count_rows, 25):
    put(ws_money, rr, 1, label, bold=True)
    put(ws_money, rr, 2, val, fmt=INT_FMT)
    put(ws_money, rr, 3, note)
autowidth(ws_money, [22, 16, 16, 16, 14, 14, 12, 14])
wrap_all(ws_money)

# ---- 评分规则复核 ----
ws_rules.cell(row=1, column=1, value=f"{ENTITY} · {EXP_BATCH} 周度质量评分规则与决策复核").font = TITLE_FONT
rule_rows = [
    ["分流稳定性", 20, "实验组累计占比与50%偏差≤1pp得20；≤2pp得16；≤3pp得10；否则0"],
    ["成熟期样本质量", 25, "无到期成熟样本不扣分；完成率≥97%得25；≥95%得21；≥90%得15；否则5"],
    ["样本流失控制", 20, "周流失率与组间失衡同时满足≤0.25%/≤0.10pp得20；≤0.50%/≤0.20pp得16；≤0.80%/≤0.35pp得10；否则0"],
    ["护栏与数据质量", 20, "20-3×预警数-10×阻断数，最低0分"],
    ["外部冲击控制", 15, "无冲击15；低冲击12；中冲击8；高冲击3"],
    ["严重质量门", "门禁", "护栏阻断、成熟完成率<90%、周流失率>0.8%或组间失衡>0.35pp任一项触发即暂停新增分流"],
    ["提前终止门", "门禁", "第8周以后、成熟充足率≥100%、最近4个有效成熟周效应方向稳定且总分≥80"],
]
write_table(ws_rules, 3, ["评分维度", "分值/类型", "规则"], rule_rows, widths=[20, 12, 112])
score_headers = ["周次", "分流得分", "成熟得分", "流失得分", "护栏得分", "冲击得分", "质量总分", "严重质量门", "效应稳定门", "周建议"]
for c, h in enumerate(score_headers, 1):
    put(ws_rules, 15, c, h, bold=True, fill=HDR_FILL)
for row in weekly:
    r = DATA_FIRST + row["idx"] - 1
    rr = 15 + row["idx"]
    vals = [
        row["week_id"],
        (f"='周度质量总览'!{CL['分流得分']}{r}", row["component_scores"]["allocation"]),
        (f"='周度质量总览'!{CL['成熟得分']}{r}", row["component_scores"]["maturity"]),
        (f"='周度质量总览'!{CL['流失得分']}{r}", row["component_scores"]["attrition"]),
        (f"='周度质量总览'!{CL['护栏得分']}{r}", row["component_scores"]["guardrail"]),
        (f"='周度质量总览'!{CL['冲击得分']}{r}", row["component_scores"]["shock"]),
        (f"='周度质量总览'!{CL['质量总分']}{r}", row["quality_score"]),
        (f"='周度质量总览'!{CL['严重质量门']}{r}", "是" if row["critical"] else "否"),
        (f"='周度质量总览'!{CL['效应稳定门']}{r}", "是" if row["effect_stable"] else "否"),
        (f"='周度质量总览'!{CL['周建议']}{r}", row["recommendation"]),
    ]
    for col, val in enumerate(vals, 1):
        put(ws_rules, rr, col, val, fmt=INT_FMT if col in {2, 3, 4, 5, 6, 7} else None)
# 计数区固定在28-33行：29继续、30暂停、31提前终止、32合计、33闭合差。
put(ws_rules, 28, 1, "建议类型", bold=True, fill=HDR_FILL)
put(ws_rules, 28, 2, "周数", bold=True, fill=HDR_FILL)
rec_rows = [
    ("继续观察", recommendation_counts["继续观察"]),
    ("暂停新增分流", recommendation_counts["暂停新增分流"]),
    ("提前终止", recommendation_counts["提前终止"]),
]
for rr, (label, cnt) in enumerate(rec_rows, 29):
    put(ws_rules, rr, 1, label)
    put(ws_rules, rr, 2, (f"=COUNTIF('周度质量总览'!${CL['周建议']}${DATA_FIRST}:${CL['周建议']}${DATA_LAST},\"{label}\")", cnt), fmt=INT_FMT)
put(ws_rules, 32, 1, "周数合计", bold=True)
put(ws_rules, 32, 2, ("=B29+B30+B31", WEEK_COUNT), fmt=INT_FMT, bold=True)
put(ws_rules, 33, 1, "计数闭合差", bold=True)
put(ws_rules, 33, 2, ("=10-B32", 0), fmt=INT_FMT, bold=True)
autowidth(ws_rules, [18, 12, 12, 12, 12, 12, 12, 12, 12, 16])
wrap_all(ws_rules)

# ---- 终审报告建议 ----
fmt_money_wan = lambda x: f"{q2(D(x) / D(10000)):.2f}"
final = weekly[-1]
pause_weeks = "、".join(row["week_id"] for row in weekly if row["recommendation"] == "暂停新增分流")
terminate_weeks = "、".join(row["week_id"] for row in weekly if row["recommendation"] == "提前终止")
stable_window = weekly[6:10]
stable_diffs = [row["effect_diff"] for row in stable_window]
stable_range = q6(max(stable_diffs) - min(stable_diffs))
avg_score = q6(D(sum(row["quality_score"] for row in weekly)) / D(WEEK_COUNT))
max_alloc_dev = max(row["alloc_dev_pp"] for row in weekly)
report_rows = [
    ["巡检结论", f"W01-W10完成10周巡检：继续观察{recommendation_counts['继续观察']}周、暂停新增分流{recommendation_counts['暂停新增分流']}周、提前终止{recommendation_counts['提前终止']}周；周建议计数闭合。", "周度质量总览/评分规则复核"],
    ["分流稳定性", f"累计暴露对照组{final['cum_c']}人、实验组{final['cum_t']}人；最大分流偏差{float(max_alloc_dev):.6f}pp，未超过1pp健康阈值。", "周度质量总览D-J列"],
    ["成熟期偏差", f"W10应成熟{final['due_total']}人、完成测量{final['obs_total']}人，成熟完成率{float(final['capture_pct']):.6f}%；W06完成率{float(weekly[5]['capture_pct']):.6f}%触发严重质量门。", "周度质量总览K-U列"],
    ["样本流失", f"累计流失事件{sum(loss_c)+sum(loss_t)}起；W06周流失{weekly[5]['total_loss']}起、周流失率{float(weekly[5]['loss_rate_pct']):.6f}%，为本期唯一流失严重周。", "样本流失监控"],
    ["外部冲击", "W04竞品大促中冲击5天、W06平台规则变更高冲击3天、W08季节性低冲击7天；均按周度事件标注并纳入解释性敏感性复核。", "外部冲击标注"],
    ["效应稳定", f"W07-W10成熟效应差分别为{float(stable_window[0]['effect_diff']):.6f}/{float(stable_window[1]['effect_diff']):.6f}/{float(stable_window[2]['effect_diff']):.6f}/{float(stable_window[3]['effect_diff']):.6f}pp，全为正且范围{float(stable_range):.6f}pp。", "周度质量总览R-U列"],
    ["提前终止", f"W10成熟充足率{float(final['sufficiency_pct']):.6f}%，质量总分{final['quality_score']}，满足提前终止门；建议实验在{ACTUAL_END.isoformat()}停止新增暴露，较计划{PLANNED_END.isoformat()}提前2周进入决策复核，已暴露样本继续完成21天追踪。", "周度质量总览AK-AN列"],
    ["金额勾稽", f"21天复购GMV对照组{fmt_money_wan(gmv_control_total)}万元、实验组{fmt_money_wan(gmv_treatment_total)}万元，总计{fmt_money_wan(gmv_grand_total)}万元；分组合计与周合计勾稽差0.00元。", "金额勾稽与计数闭合"],
    ["后续动作", "先冻结W10新增分流并保留已暴露用户21天成熟追踪，再完成因果评估复核；W06平台规则变更窗口只做敏感性分析，不作为单独删除样本的充分理由；恢复或放量前保留授权与日志链路修复证据。", "终审报告建议"],
]
write_table(ws_report, 1, ["主题", "结论与动作", "依据位置"], report_rows,
            widths=[18, 126, 38], title=f"{ENTITY} · {EXP_BATCH} 终审报告与实验建议",
            notes=[f"出具主体：{LEGAL_ENTITY}增长实验与数据治理联合组；证据冻结日{REVIEW_DATE.isoformat()}。"])

# 保存、注入缓存并回读验证。
deliverable_name = f"{ENTITY}_{EXP_ID}会员体系长周期实验周度质量巡检报告.xlsx"
deliverable_path = os.path.join(DEL, deliverable_name)
expected_cache = save_with_cache(wb, deliverable_path)
formula_errors = verify_formula_cache(deliverable_path, expected_cache)
assert not formula_errors, formula_errors[:8]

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
    """独立回读交付物缓存，复算周度质量、计数闭合、金额勾稽和建议门禁。"""
    errors = []
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=True)
    wbf = openpyxl.load_workbook(path, data_only=False, read_only=True)
    ws_m = wbv["周度质量总览"]
    ws_g = wbv["护栏数据质量"]
    ws_l = wbv["样本流失监控"]
    ws_s = wbv["外部冲击标注"]
    ws_y = wbv["金额勾稽与计数闭合"]
    ws_r = wbv["评分规则复核"]
    for row in weekly:
        r = DATA_FIRST + row["idx"] - 1
        checks = [
            ("对照累计暴露", row["cum_c"]), ("实验累计暴露", row["cum_t"]), ("累计总暴露", row["cum_total"]),
            ("对照应成熟", row["due_c"]), ("实验应成熟", row["due_t"]),
            ("对照已成熟", row["obs_c"]), ("实验已成熟", row["obs_t"]),
            ("对照转化人数", row["conv_c"]), ("实验转化人数", row["conv_t"]),
            ("对照流失事件", row["loss_c"]), ("实验流失事件", row["loss_t"]), ("周流失事件合计", row["total_loss"]),
            ("护栏预警数", row["guardrail_warnings"]), ("护栏阻断数", row["guardrail_criticals"]),
            ("冲击等级", row["shock_rank"]), ("冲击影响天数", row["shock_overlap_days"]),
            ("分流得分", row["component_scores"]["allocation"]), ("成熟得分", row["component_scores"]["maturity"]),
            ("流失得分", row["component_scores"]["attrition"]), ("护栏得分", row["component_scores"]["guardrail"]),
            ("冲击得分", row["component_scores"]["shock"]), ("质量总分", row["quality_score"]),
        ]
        for name, exp in checks:
            got = ws_m.cell(r, main_col[name]).value
            if int(got) != int(exp):
                errors.append(f"{row['week_id']} {name}缓存{got}!={exp}")
        dec_checks = [
            ("实验组累计占比%", row["alloc_share_pct"]), ("分流偏差pp", row["alloc_dev_pp"]),
            ("成熟完成率%", row["capture_pct"]), ("对照转化率%", row["rate_c"]), ("实验转化率%", row["rate_t"]),
            ("效应差pp", row["effect_diff"]), ("成熟充足率%", row["sufficiency_pct"]),
            ("周流失率%", row["loss_rate_pct"]), ("组间流失失衡pp", row["loss_imbalance_pp"]),
        ]
        for name, exp in dec_checks:
            got = D(ws_m.cell(r, main_col[name]).value)
            if abs(got - D(exp)) > Decimal("0.000001"):
                errors.append(f"{row['week_id']} {name}缓存{got}!={exp}")
        if ws_m.cell(r, main_col["严重质量门"]).value != ("是" if row["critical"] else "否"):
            errors.append(f"{row['week_id']} 严重质量门缓存错误")
        if ws_m.cell(r, main_col["效应稳定门"]).value != ("是" if row["effect_stable"] else "否"):
            errors.append(f"{row['week_id']} 效应稳定门缓存错误")
        if ws_m.cell(r, main_col["周建议"]).value != row["recommendation"]:
            errors.append(f"{row['week_id']} 周建议缓存错误")
        if int(ws_g.cell(r, 14).value) != row["guardrail_warnings"] or int(ws_g.cell(r, 15).value) != row["guardrail_criticals"]:
            errors.append(f"{row['week_id']} 护栏预警/阻断计数错误")
        if ws_l.cell(r, 9).value != "闭合":
            errors.append(f"{row['week_id']} 样本流失计数不闭合")
        shock_row = r + 9
        if int(ws_s.cell(shock_row, 4).value) != row["shock_rank"] or int(ws_s.cell(shock_row, 5).value) != row["shock_overlap_days"]:
            errors.append(f"{row['week_id']} 外部冲击等级/重叠天数缓存错误")
    if q2(D(ws_y["B21"].value)) != Decimal("0.00"):
        errors.append("金额勾稽差不为0")
    if ws_y["B22"].value != "闭合":
        errors.append("金额勾稽状态不是闭合")
    if int(ws_y["B25"].value) != 0 or int(ws_y["B26"].value) != 0 or int(ws_y["B27"].value) != 0:
        errors.append("分流/成熟/周建议计数勾稽差不为0")
    if int(ws_r["B32"].value) != WEEK_COUNT or int(ws_r["B33"].value) != 0:
        errors.append("周建议计数闭合错误")
    expected_key_formulas = {
        ("周度质量总览", f"{CL['质量总分']}4"): f"=SUM({CL['分流得分']}4:{CL['冲击得分']}4)",
        ("周度质量总览", f"{CL['周建议']}13"): f"=IF({CL['严重质量门']}13=\"是\",\"暂停新增分流\",IF(AND(ROW()-3>=8,{CL['成熟充足率%']}13>=100,{CL['效应稳定门']}13=\"是\",{CL['质量总分']}13>=80),\"提前终止\",\"继续观察\"))",
        ("金额勾稽与计数闭合", "B21"): "=ROUND(B19-B20,2)",
        ("金额勾稽与计数闭合", "B27"): "='评分规则复核'!B33",
        ("护栏数据质量", "N4"): "=COUNTIF(I4:M4,\"预警\")",
        ("外部冲击标注", "E13"): "=MAX(0,MIN(I13,$E$4)-MAX(H13,$D$4)+1)+MAX(0,MIN(I13,$E$5)-MAX(H13,$D$5)+1)+MAX(0,MIN(I13,$E$6)-MAX(H13,$D$6)+1)",
    }
    for (sheet, coord), formula in expected_key_formulas.items():
        if wbf[sheet][coord].value != formula:
            errors.append(f"{sheet}!{coord} 关键公式漂移: {wbf[sheet][coord].value!r}")
    return errors


semantic_errors = validate_deliverable_semantics(deliverable_path)
assert not semantic_errors, semantic_errors[:10]
print(f"deliverable semantic validation: errors={len(semantic_errors)}")

# ============================================================
# 九、附件公式误存扫描、spec/TASK/docs
# ============================================================
attachment_paths = sorted(os.path.join(ATT, f) for f in os.listdir(ATT) if f.endswith(".xlsx"))
assert len(attachment_paths) == 5
for p in attachment_paths:
    wb_check = openpyxl.load_workbook(p, data_only=False, read_only=True)
    accidental = []
    for wsx in wb_check.worksheets:
        for rowx in wsx.iter_rows():
            for cell in rowx:
                if cell.data_type == "f":
                    accidental.append(f"{wsx.title}!{cell.coordinate}")
    assert not accidental, f"{p} 存在意外公式单元格: {accidental[:5]}"

TODAY = date.today().isoformat()
loss_total = sum(loss_c) + sum(loss_t)
mature_total_final = final["obs_total"]
conv_total_c = sum(conv_c)
conv_total_t = sum(conv_t)
conv_total = conv_total_c + conv_total_t
avg_quality_score = q6(D(sum(row["quality_score"] for row in weekly)) / D(WEEK_COUNT))
min_quality_score = min(row["quality_score"] for row in weekly)
max_quality_score = max(row["quality_score"] for row in weekly)
shock_week_counts = Counter(row["shock_type"] for row in weekly if row["shock_rank"])


def pct_text(x):
    return f"{float(x):.6f}%"


prompt = f"""你是{ENTITY}增长实验与数据治理联合组的资深实验运行质量监控专家。公司会员体系长周期实验{EXP_ID}自2026-01-05开始，计划运行12周、最短8周，采用用户ID哈希50/50分流，主指标为21天会员复购转化率。请仅依据附件01-05独立完成W01-W10周度运行质量巡检，并输出完整Excel报告，不要使用外部资料。

必须完成的工作：
1. 建立实验设计、周度分流、渠道分流、成熟样本、样本流失、外部冲击、护栏指标和数据质量的证据索引，核对周次、组别、渠道、批次与测量截止口径。
2. 计算每周累计暴露、实验组累计占比、分流偏差pp、应成熟人数、完成测量人数、成熟完成率、成熟充足率、21天复购转化率和成熟效应差。
3. 监测样本流失：按撤回授权、账号合并、触达失败、重复样本剔除四类原因汇总周流失事件，计算周流失率与组间流失失衡pp，并核对原因计数闭合。
4. 标注外部冲击事件：识别竞品大促、平台规则变更、季节性三类事件的严重度、影响周、重叠天数、影响指标和预设处理，不得把外部冲击简单等同于实验无效。
5. 按附件03/04/05规则计算分流稳定性20分、成熟期样本质量25分、样本流失控制20分、护栏与数据质量20分、外部冲击控制15分，形成每周质量总分。
6. 应用严重质量门与提前终止门，逐周给出继续观察、暂停新增分流或提前终止建议；说明W06平台规则变更窗口、W04竞品大促和W08季节性背景对解释性的影响。
7. 输出一份Excel周度质量巡检报告，至少包含周度质量总览、样本流失监控、外部冲击标注、护栏数据质量、分流成熟勾稽、金额勾稽与计数闭合、评分规则复核、终审报告建议。

硬性要求：所有总数、分项数、比例、分数和建议必须由附件复算；10周建议计数=继续观察+暂停新增分流+提前终止；分流/成熟/流失明细计数闭合；21天复购GMV分组合计与周合计的勾稽差=0.00元。比例与pp保留6位小数，金额用Decimal与ROUND_HALF_UP保留2位。交付物中关键汇总、逐周质量评分、护栏判定、冲击等级、计数勾稽、金额勾稽和周建议使用真实Excel公式，并保留可回读的计算结果。"""

steps = [
    "读取附件01实验设计与分流台账，锁定50/50目标分流、21天成熟窗口、最短8周/计划12周和每组2400个成熟样本要求。",
    "读取附件02成熟样本测量台账，按周计算应成熟、完成测量、成熟完成率、成熟充足率、21天复购转化率和效应差。",
    "读取附件03样本流失事件明细，按四类原因汇总周流失事件，计算周流失率和组间流失失衡pp并验证计数闭合。",
    "读取附件04外部冲击登记，把竞品大促、平台规则变更、季节性映射到W01-W10周度日历并量化严重度和重叠天数。",
    "读取附件05护栏指标与数据质量台账，按阈值判定支付、投诉、页面延迟、日志完整率、数据延迟的预警和阻断。",
    "按五项评分规则计算每周质量总分，应用严重质量门和提前终止门，形成逐周继续、暂停或提前终止建议。",
    "完成分流、成熟、流失、金额和公式缓存复核，输出可审计Excel周度质量巡检报告。",
]

golden = f"""《{ENTITY}_{EXP_ID}会员体系长周期实验周度质量巡检报告》目标结论

一、总体结论
W01-W10共完成10周巡检。逐周建议为：继续观察{recommendation_counts['继续观察']}周、暂停新增分流{recommendation_counts['暂停新增分流']}周、提前终止{recommendation_counts['提前终止']}周，合计10周闭合。W06建议暂停新增分流，W10建议提前终止。平均质量总分{float(avg_quality_score):.6f}分，最低{min_quality_score}分，最高{max_quality_score}分。

二、分流稳定性
截至W10，对照组累计暴露{final['cum_c']}人、实验组累计暴露{final['cum_t']}人、总累计暴露{final['cum_total']}人；实验组累计占比{float(final['alloc_share_pct']):.6f}%，最大分流偏差{float(max_alloc_dev):.6f}pp，低于1pp健康阈值。分流得分每周均为20分，未发现需要按分流漂移暂停的证据。

三、成熟期偏差评估
实验要求用户进入后满{MATURITY_DAYS}天才纳入主指标成熟测量。W10应成熟{final['due_total']}人、完成测量{final['obs_total']}人，成熟完成率{float(final['capture_pct']):.6f}%；对照组完成{final['obs_c']}人、实验组完成{final['obs_t']}人，成熟充足率{float(final['sufficiency_pct']):.6f}%。W06成熟完成率仅{float(weekly[5]['capture_pct']):.6f}%，低于90%严重质量门，是本期最主要成熟期偏差。

四、样本流失监测
全期样本流失事件{loss_total}起，其中对照组{sum(loss_c)}起、实验组{sum(loss_t)}起。W06流失事件{weekly[5]['total_loss']}起，周流失率{float(weekly[5]['loss_rate_pct']):.6f}%、组间流失失衡{float(weekly[5]['loss_imbalance_pp']):.6f}pp，周流失率超过0.8%严重阈值。其余周未触发严重流失门，但W04-W05和W07仍按关注级计入质量分。

五、外部冲击事件标注
W04竞品大促为中冲击，重叠5天；W06平台规则变更为高冲击，重叠3天，同时伴随曝光日志完整率97.6%、数据延迟30小时和支付成功率下降；W08季节性为低冲击，重叠7天。三类事件均影响双组，不得简单删除样本；应在解释效应时做时间窗标注和敏感性复核。

六、护栏与质量评分
W06护栏阻断5项，护栏得分0分，叠加成熟完成率不足、流失率冲高和高等级平台规则冲击，质量总分{weekly[5]['quality_score']}分，必须暂停新增分流。W07护栏与成熟指标回落后质量总分回升至{weekly[6]['quality_score']}分，建议继续观察。W08-W10无严重质量门，质量总分分别为{weekly[7]['quality_score']}/{weekly[8]['quality_score']}/{weekly[9]['quality_score']}分。

七、成熟效应与提前终止
W07-W10成熟效应差分别为{float(stable_window[0]['effect_diff']):.6f}pp、{float(stable_window[1]['effect_diff']):.6f}pp、{float(stable_window[2]['effect_diff']):.6f}pp、{float(stable_window[3]['effect_diff']):.6f}pp，全为正且最大值减最小值仅{float(stable_range):.6f}pp。W10成熟充足率{float(final['sufficiency_pct']):.6f}%，质量总分{final['quality_score']}分，满足第8周以后、成熟样本充足、最近4个有效成熟周效应方向稳定且总分不低于80分的提前终止门。建议在{ACTUAL_END.isoformat()}停止新增暴露，较计划{PLANNED_END.isoformat()}提前2周进入因果评估和放量决策复核；已暴露样本继续完成21天成熟追踪。

八、金额与计数闭合
21天复购GMV对照组{fmt_money_wan(gmv_control_total)}万元、实验组{fmt_money_wan(gmv_treatment_total)}万元，总计{fmt_money_wan(gmv_grand_total)}万元；分组合计与周合计勾稽差0.00元。分流新增、成熟样本、流失原因和周建议计数均闭合。

九、交付物说明
交付物为《{deliverable_name}》，包含周度质量总览、样本流失监控、外部冲击标注、护栏数据质量、分流成熟勾稽、金额勾稽与计数闭合、评分规则复核、终审报告建议8张工作表。关键汇总、逐周评分、护栏判定、冲击等级、计数勾稽、金额勾稽和周建议使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

rubrics = [
    ["实验边界与周度证据索引完整性",
     "正确识别实验编号、50/50分流、21天成熟窗口、最短8周/计划12周、每组2400个成熟样本要求和W01-W10巡检范围，建立分流、成熟、流失、冲击、护栏五类证据索引，无周次、组别、渠道或批次串项。",
     "长周期实验质量控制的首要前提是固定实验边界和测量时钟；周期、成熟窗口或样本要求错误会使继续、暂停和提前终止建议全部失真。",
     "附件01「实验设计基线」「周度分流台账」；交付物「周度质量总览」A-U列、「分流成熟勾稽」。",
     f"周数{WEEK_COUNT}；对照/实验累计暴露分别为{final['cum_c']}/{final['cum_t']}；渠道明细合计与周度台账勾稽差为0。",
     "可以使用等效证据索引结构，但必须保留周次、组别、渠道、批次号和测量截止日；不得把计划12周误写为已运行12周。",
     "把W10当成计划结束、漏掉21天成熟窗口、只看汇总不核渠道明细、把新增暴露当累计暴露。"],
    ["分流稳定性与累计偏差计算",
     f"逐周计算累计暴露、实验组累计占比和分流偏差pp；截至W10对照组累计{final['cum_c']}人、实验组累计{final['cum_t']}人，实验组累计占比{float(final['alloc_share_pct']):.6f}%，最大分流偏差{float(max_alloc_dev):.6f}pp。",
     "长周期实验的分流问题通常表现为累计占比缓慢漂移而不是单日突变；必须用累计口径监控，不能只看当周新增。",
     "附件01「周度分流台账」「渠道分流明细」；交付物「周度质量总览」D-J列、「分流成熟勾稽」。",
     "W01-W10分流得分均为20；分流偏差阈值≤1pp得20、≤2pp得16、≤3pp得10、否则0；比例保留6位小数。",
     "分流稳定性只评价运行质量，不替代SRM显著性检验；本题不做大促小时级漂移熔断，也不做跨实验bucket污染检验。",
     f"只用当周新增占比、把{float(final['alloc_share_pct']):.6f}%写成50%、漏掉累计口径、把分流稳定误判为实验有效。"],
    ["成熟期偏差与成熟样本充足性评估",
     f"按21天成熟窗口逐周计算应成熟、完成测量、成熟完成率和成熟充足率；W10应成熟{final['due_total']}人、完成测量{final['obs_total']}人，成熟完成率{float(final['capture_pct']):.6f}%，成熟充足率{float(final['sufficiency_pct']):.6f}%；识别W06成熟完成率{float(weekly[5]['capture_pct']):.6f}%低于90%严重门。",
     "会员体系实验的主指标需要成熟窗口，未成熟样本不能直接解释；成熟完成率不足会造成选择性测量偏差，必须先评估运行质量再谈因果效应。",
     "附件02「周度成熟台账」「成熟口径规则」；交付物「周度质量总览」K-U列。",
     "成熟得分规则：无到期成熟样本不扣分，完成率≥97%得25、≥95%得21、≥90%得15、否则5；每组成熟样本要求2400人。",
     "W01-W03没有完成21天窗口的样本，不应因成熟样本为0扣分；W04之后才进入实质性成熟偏差评估。",
     "把全部曝光当成熟样本、把未完成测量当转化失败、忽略W06低于90%、只报完成人数不报充足率。"],
    ["样本流失监测与原因计数闭合",
     f"按撤回授权、账号合并、触达失败、重复样本剔除四类原因汇总流失；全期{loss_total}起，对照组{sum(loss_c)}起、实验组{sum(loss_t)}起；W06流失{weekly[5]['total_loss']}起、周流失率{float(weekly[5]['loss_rate_pct']):.6f}%、组间失衡{float(weekly[5]['loss_imbalance_pp']):.6f}pp。",
     "样本流失会破坏实验组与对照组的可比性，尤其在长周期会员实验中可能累积放大；必须同时看总量率和组间失衡。",
     "附件03「流失事件明细」「流失阈值规则」；交付物「样本流失监控」与「周度质量总览」V-Z列。",
     "流失得分规则：≤0.25%/≤0.10pp得20，≤0.50%/≤0.20pp得16，≤0.80%/≤0.35pp得10，否则0；四类原因计数每周闭合。",
     "流失事件是运行质量信号，不必然等于分析剔除；是否剔除应在因果评估阶段按预注册口径另行决定。",
     "只看总流失不看组间差、漏掉重复样本剔除、把W06当普通波动、原因合计与周合计不闭合。"],
    ["外部冲击事件标注与场景区隔",
     "正确标注W04竞品大促中冲击5天、W06平台规则变更高冲击3天、W08季节性低冲击7天；说明影响组别、影响指标、证据和预设处理，并明确本题是长周期周度巡检，不是大促小时级实时监控，也不是多实验并行污染监控。",
     "外部冲击会改变实验解释背景，但只要影响双组且测量链路可用，就不能简单等同于实验无效；标注质量决定后续敏感性分析是否可复算。",
     "附件04「冲击事件登记」「巡检周历」「冲击标注规则」；交付物「外部冲击标注」。",
     "冲击得分：无15、低12、中8、高3；三类事件类型必须分别出现；重叠天数为5/3/7。",
     "竞品大促、平台规则变更和季节性可分别处理；高冲击需要严重复核，但是否暂停仍要看严重质量门和护栏/成熟/流失证据。",
     "漏掉三类事件之一、把季节性当实验污染、把所有冲击周样本直接删除、写成小时级熔断或多实验流量争夺。"],
    ["护栏指标与数据质量判定",
     f"按支付成功率、投诉率、页面P95延迟、曝光日志完整率、指标数据延迟五项检查逐周判定预警/阻断；W06五项全部阻断，W07预警{weekly[6]['guardrail_warnings']}项，W08预警{weekly[7]['guardrail_warnings']}项，W02和W04各预警{weekly[1]['guardrail_warnings']}项。",
     "护栏反映实验是否伤害用户体验和测量链路；数据质量阻断时，即使效应方向为正也不能直接推进放量。",
     "附件05「周度护栏原始指标」「护栏阈值规则」；交付物「护栏数据质量」。",
     f"护栏得分=20-3×预警数-10×阻断数且最低0分；W06预警{weekly[5]['guardrail_warnings']}/阻断{weekly[5]['guardrail_criticals']}/得分{weekly[5]['component_scores']['guardrail']}，W07预警{weekly[6]['guardrail_warnings']}/阻断{weekly[6]['guardrail_criticals']}/得分{weekly[6]['component_scores']['guardrail']}，W08预警{weekly[7]['guardrail_warnings']}/阻断{weekly[7]['guardrail_criticals']}/得分{weekly[7]['component_scores']['guardrail']}。",
     "预警和阻断不重复计数；同一周多项指标恶化应分别计数，因为它们代表不同测量或体验风险。",
     "只看转化率不看护栏、把阻断当预警、五项检查漏项、数据延迟30小时仍判正常。"],
    ["周度质量评分与严重质量门应用",
     f"逐项计算分流20、成熟25、流失20、护栏20、冲击15的合成质量分；W06总分{weekly[5]['quality_score']}并触发严重质量门，W10总分{final['quality_score']}；平均质量总分{float(avg_quality_score):.6f}。",
     "周度评分是把多维运行风险转为实验治理动作的统一语言；必须先算分项再合成，不能用主观印象直接给总分。",
     "附件03/04/05阈值规则；交付物「评分规则复核」与「周度质量总览」AE-AJ列。",
     "五项分值合计100；严重质量门包括护栏阻断、成熟完成率<90%、周流失率>0.8%或组间失衡>0.35pp；分数为整数。",
     "无成熟样本的W01-W03成熟项按不扣分处理；外部冲击只影响冲击分项，是否暂停由严重质量门决定。",
     "分项加总错误、漏用严重质量门、把高冲击单独当暂停充分条件、用平均分代替逐周分。"],
    ["继续、暂停与提前终止建议",
     f"逐周输出继续观察{recommendation_counts['继续观察']}周、暂停新增分流{recommendation_counts['暂停新增分流']}周、提前终止{recommendation_counts['提前终止']}周；W06暂停新增分流，W10提前终止，建议计数合计10周闭合。",
     "质量巡检的价值在于形成可执行实验治理动作；继续、暂停、提前终止必须由预先声明的门禁和数据共同触发，不能事后择数。",
     "交付物「周度质量总览」AK-AN列、「评分规则复核」计数区、「终审报告建议」。",
     f"提前终止门：第8周以后、成熟充足率≥100%、最近4个有效成熟周效应方向稳定且总分≥80；W10成熟充足率{float(final['sufficiency_pct']):.6f}%，总分{final['quality_score']}。",
     "暂停新增分流不等于永久终止；W07可在严重质量门解除后继续观察。提前终止也不等于直接放量，仍需因果评估复核。",
     "只给最终建议不给逐周建议、W06仍建议继续、W10仍机械跑满12周、把提前终止写成立即全量上线。"],
    ["金额勾稽、计数闭合与公式可审计性",
     f"正确计算21天复购GMV对照组{fmt_money_wan(gmv_control_total)}万元、实验组{fmt_money_wan(gmv_treatment_total)}万元、总计{fmt_money_wan(gmv_grand_total)}万元；分组合计与周合计勾稽差0.00元；分流、成熟、流失、建议计数闭合；交付物使用真实Excel公式且OOXML缓存回读零误差。",
     "长周期实验报告必须可被财务、数据和业务三方复核；计数和金额勾稽是防止明细漏行、重复行、硬编码篡改的基础控制。",
     "附件02「渠道成熟明细」；交付物「分流成熟勾稽」「金额勾稽与计数闭合」。",
     f"GMV勾稽差0.00元；分流新增计数勾稽差0；成熟样本计数勾稽差0；建议计数闭合差0；交付物公式单元格{len(expected_cache)}个。",
     "公式写法可以等效，但必须保留真实公式和缓存值；金额可用元或万元展示，底层勾稽必须统一单位并保留2位小数。",
     "把硬编码结果冒充公式、明细与汇总不闭合、金额单位混用、缓存缺失导致打开前不可读、勾稽差用约等于零掩盖。"],
    ["长周期实验质量治理前置化（加分项）",
     "在完成基础巡检外，提出可执行的前置治理改进：成熟完成率低于95%自动预警、平台规则变更前建立实验影响评估清单、流失原因按周自动生成组间失衡看板、外部冲击事件进入实验日历并强制标注、W06类日志阻断恢复后保留修复证据链。",
     "高质量巡检不仅复盘本期，还应把复发风险沉淀为门禁，避免下一轮的成熟测量缺口、授权变更和流失失衡再次靠人工发现。",
     "交付物「终审报告建议」「评分规则复核」；附件04/05规则矩阵。",
     "至少提出3项可执行改进，且每项能映射到本题具体周次、阈值或事件，不得泛泛写加强监控。",
     "改进可侧重流程、系统或证据治理，但不得改变本题已经声明的严重质量门和提前终止门。",
     "泛泛写加强培训、建议删除所有冲击周样本、绕过暂停门禁继续扩量、把自动化告警替代实验复核责任。"],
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
    "qualification": "10年以上零售电商增长实验、会员体系评估与实验数据治理经验，主导过长周期A/B实验周度质量巡检、成熟窗口管理、样本流失监测、外部冲击标注、护栏熔断和提前终止评审；熟悉50/50分流稳定性、21天成熟样本充足率、组间流失失衡、实验质量评分和OOXML公式化审计工作底稿，能够把运行质量证据转化为继续、暂停或提前终止建议。",
    "prompt": prompt,
    "attach_list": "附件01_实验设计与周度分流台账.xlsx；附件02_成熟样本测量台账.xlsx；附件03_样本流失事件明细.xlsx；附件04_外部冲击事件登记.xlsx；附件05_护栏指标与数据质量台账.xlsx",
    "long_attach1": "5份附件分别承载实验设计与分流输入、21天成熟样本测量、四类样本流失事件、外部冲击登记、护栏指标与数据质量台账。长周期实验质量巡检必须跨附件关联分流时钟、成熟窗口、流失原因、冲击日历和护栏阈值，缺少任一附件都无法唯一复算周度质量评分、严重质量门、提前终止门、计数闭合或GMV勾稽，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": "理想回复附件是完整Excel长周期实验周度质量巡检报告，内含W01-W10分流稳定性、成熟期偏差、样本流失、外部冲击标注、护栏数据质量、五项质量评分、逐周继续/暂停/提前终止建议、计数闭合和GMV勾稽，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐周证据链、门禁判定、公式缓存和勾稽关系，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "实验运行质量监控专家",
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

{ENTITY} 会员体系长周期实验 {EXP_ID}：计划12周、最短8周，W01-W10进行周度运行质量巡检。任务链路为实验边界→周度分流稳定性→21天成熟期偏差→样本流失监测→竞品大促/平台规则变更/季节性外部冲击标注→五项质量评分→继续观察/暂停新增分流/提前终止建议。

meta 说明：本题为 wave_60 T5 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 周度范围：10周；逐周建议为继续观察{recommendation_counts['继续观察']}周、暂停新增分流{recommendation_counts['暂停新增分流']}周、提前终止{recommendation_counts['提前终止']}周。
- 累计暴露：对照组{final['cum_c']}人、实验组{final['cum_t']}人；最大分流偏差{float(max_alloc_dev):.6f}pp。
- W10成熟：应成熟{final['due_total']}人、完成测量{final['obs_total']}人、成熟完成率{float(final['capture_pct']):.6f}%、成熟充足率{float(final['sufficiency_pct']):.6f}%。
- W06严重质量门：成熟完成率{float(weekly[5]['capture_pct']):.6f}%、周流失率{float(weekly[5]['loss_rate_pct']):.6f}%、护栏阻断5项、质量总分{weekly[5]['quality_score']}。
- 外部冲击：W04竞品大促中冲击5天、W06平台规则变更高冲击3天、W08季节性低冲击7天。
- W07-W10效应差：{float(stable_window[0]['effect_diff']):.6f}/{float(stable_window[1]['effect_diff']):.6f}/{float(stable_window[2]['effect_diff']):.6f}/{float(stable_window[3]['effect_diff']):.6f}pp，范围{float(stable_range):.6f}pp。
- 21天复购GMV：对照组{fmt_money_wan(gmv_control_total)}万元、实验组{fmt_money_wan(gmv_treatment_total)}万元；金额勾稽差0.00元。
- 交付物公式：{len(expected_cache)}个公式单元格，OOXML缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_实验设计与周度分流台账.xlsx、附件02_成熟样本测量台账.xlsx、附件03_样本流失事件明细.xlsx、附件04_外部冲击事件登记.xlsx、附件05_护栏指标与数据质量台账.xlsx
- `deliverables/`（1）：{deliverable_name}（8表，真实Excel公式+OOXML缓存）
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
| 场景 | {ENTITY}会员体系长周期实验{EXP_ID}：计划12周、最短8周，W01-W10周度巡检成熟期偏差、样本流失、外部冲击、护栏数据质量并输出继续/暂停/提前终止建议 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是长周期实验的**周度运行质量巡检**，时间粒度为周，核心判例为成熟期偏差、样本流失、外部冲击事件标注和提前终止门禁。
- 与T4区隔：T4是大促期间小时级实时监控，强调分流漂移、SRM预警和护栏熔断的即时处置；本题不做小时级熔断。
- 与T6区隔：T6是多实验并行运行质量监控，强调互斥污染、bucket冲突和流量争夺；本题只有一个会员体系长周期实验，不做跨实验污染判定。
- 外部冲击包括竞品大促、平台规则变更、季节性三类；冲击需要标注和敏感性复核，不能简单删除样本或直接宣告实验无效。
- 提前终止只表示实验运行质量已满足停止新增暴露的门禁，不等同于直接放量上线；已暴露样本继续完成21天成熟追踪，后续仍需因果评估复核。

## 关键数字（tmp/stats.json 实算）

- 周度巡检：W01-W10共10周；继续观察{recommendation_counts['继续观察']}周、暂停新增分流{recommendation_counts['暂停新增分流']}周、提前终止{recommendation_counts['提前终止']}周，合计10闭合。
- 分流：累计暴露对照组{final['cum_c']}、实验组{final['cum_t']}；实验组累计占比{float(final['alloc_share_pct']):.6f}%；最大分流偏差{float(max_alloc_dev):.6f}pp。
- 成熟：W10应成熟{final['due_total']}、完成测量{final['obs_total']}、成熟完成率{float(final['capture_pct']):.6f}%、成熟充足率{float(final['sufficiency_pct']):.6f}%。
- 效应：W10对照转化率{float(final['rate_c']):.6f}%、实验转化率{float(final['rate_t']):.6f}%、效应差{float(final['effect_diff']):.6f}pp。
- 样本流失：全期{loss_total}起；W06流失{weekly[5]['total_loss']}起、周流失率{float(weekly[5]['loss_rate_pct']):.6f}%、组间失衡{float(weekly[5]['loss_imbalance_pp']):.6f}pp。
- 外部冲击：W04竞品大促中冲击5天；W06平台规则变更高冲击3天；W08季节性低冲击7天。
- 质量评分：平均{float(avg_quality_score):.6f}分，最低{min_quality_score}分（W06），最高{max_quality_score}分；W06护栏阻断5项。
- 金额：21天复购GMV对照组{fmt_money_wan(gmv_control_total)}万元、实验组{fmt_money_wan(gmv_treatment_total)}万元、总计{fmt_money_wan(gmv_grand_total)}万元；金额勾稽差0.00元。
- 公式质量：交付物{len(expected_cache)}个公式单元格，OOXML缓存值回读零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_实验设计与周度分流台账.xlsx, 附件02_成熟样本测量台账.xlsx, 附件03_样本流失事件明细.xlsx, 附件04_外部冲击事件登记.xlsx, 附件05_护栏指标与数据质量台账.xlsx |
| `deliverables/`（GT） | {deliverable_name}（8表：周度质量总览/样本流失监控/外部冲击标注/护栏数据质量/分流成熟勾稽/金额勾稽与计数闭合/评分规则复核/终审报告建议，含真实Excel公式与OOXML缓存值） |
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

# ============================================================
# 十、禁用词扫描与 stats.json
# ============================================================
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

weekly_stats = []
for row in weekly:
    weekly_stats.append(dict(
        week=row["week_id"], start=row["start"].isoformat(), end=row["end"].isoformat(),
        new_control=row["new_c"], new_treatment=row["new_t"], cum_control=row["cum_c"], cum_treatment=row["cum_t"],
        allocation_share_pct=float(row["alloc_share_pct"]), allocation_deviation_pp=float(row["alloc_dev_pp"]),
        due_control=row["due_c"], due_treatment=row["due_t"], observed_control=row["obs_c"], observed_treatment=row["obs_t"],
        maturity_capture_pct=float(row["capture_pct"]), control_rate_pct=float(row["rate_c"]), treatment_rate_pct=float(row["rate_t"]),
        effect_diff_pp=float(row["effect_diff"]), maturity_sufficiency_pct=float(row["sufficiency_pct"]),
        loss_control=row["loss_c"], loss_treatment=row["loss_t"], loss_rate_pct=float(row["loss_rate_pct"]),
        loss_imbalance_pp=float(row["loss_imbalance_pp"]), guardrail_warnings=row["guardrail_warnings"],
        guardrail_criticals=row["guardrail_criticals"], shock_type=row["shock_type"], shock_rank=row["shock_rank"],
        shock_overlap_days=row["shock_overlap_days"], component_scores=dict(row["component_scores"]),
        quality_score=row["quality_score"], critical=row["critical"], effect_stable=row["effect_stable"],
        recommendation=row["recommendation"], recommendation_reason=row["recommendation_reason"],
    ))

stats = dict(
    tid=TID,
    entity=ENTITY,
    legal_entity=LEGAL_ENTITY,
    experiment_id=EXP_ID,
    experiment_name=EXP_NAME,
    batch=EXP_BATCH,
    generated_date=TODAY,
    review_date=REVIEW_DATE.isoformat(),
    scenario="会员体系长周期实验周度运行质量巡检：成熟期偏差、样本流失、外部冲击标注、质量评分与继续/暂停/提前终止建议",
    design=dict(
        start_date=START_DATE.isoformat(), planned_end=PLANNED_END.isoformat(), actual_end=ACTUAL_END.isoformat(),
        planned_weeks=PLANNED_WEEKS, actual_weeks=WEEK_COUNT, min_weeks=MIN_WEEKS,
        maturity_days=MATURITY_DAYS, required_mature_per_arm=REQUIRED_MATURE_PER_ARM,
        target_allocation_pct=float(TARGET_ALLOCATION_PCT), primary_metric="21天会员复购转化率",
    ),
    exposure=dict(
        total_control=final["cum_c"], total_treatment=final["cum_t"], total=final["cum_total"],
        final_treatment_share_pct=float(final["alloc_share_pct"]), max_allocation_deviation_pp=float(max_alloc_dev),
        channel_counts={
            ch: sum(x["actual"] for x in exposure_detail if x["channel"] == ch) for ch in CHANNELS
        },
        detail_rows=len(exposure_detail),
    ),
    maturity=dict(
        final_due_total=final["due_total"], final_observed_total=final["obs_total"],
        final_observed_control=final["obs_c"], final_observed_treatment=final["obs_t"],
        final_capture_pct=float(final["capture_pct"]), final_sufficiency_pct=float(final["sufficiency_pct"]),
        final_control_conversion_rate_pct=float(final["rate_c"]), final_treatment_conversion_rate_pct=float(final["rate_t"]),
        final_effect_diff_pp=float(final["effect_diff"]), stable_window="W07-W10",
        stable_window_diffs_pp=[float(x) for x in stable_diffs], stable_window_range_pp=float(stable_range),
        detail_rows=len(mature_detail),
    ),
    attrition=dict(
        total_events=loss_total, control_events=sum(loss_c), treatment_events=sum(loss_t),
        w06_events=weekly[5]["total_loss"], w06_rate_pct=float(weekly[5]["loss_rate_pct"]),
        w06_imbalance_pp=float(weekly[5]["loss_imbalance_pp"]),
        reason_counts={reason: sum(x["events"] for x in loss_detail if x["reason"] == reason) for reason in LOSS_REASONS},
        detail_rows=len(loss_detail),
    ),
    external_shocks=dict(
        events=[dict(event_id=ev["event_id"], type=ev["event_type"], severity=ev["severity"],
                     start=ev["start"].isoformat(), end=ev["end"].isoformat(), overlap_weeks=ev["overlap_weeks"])
                for ev in shock_events],
        weekly_counts=dict(shock_week_counts),
    ),
    quality=dict(
        weekly_scores={row["week_id"]: row["quality_score"] for row in weekly},
        average_score=float(avg_quality_score), min_score=min_quality_score, max_score=max_quality_score,
        component_totals={k: sum(row["component_scores"][k] for row in weekly) for k in ["allocation", "maturity", "attrition", "guardrail", "shock"]},
        critical_weeks=[row["week_id"] for row in weekly if row["critical"]],
        stable_weeks=[row["week_id"] for row in weekly if row["effect_stable"]],
    ),
    recommendations=dict(
        counts=dict(recommendation_counts),
        closure=sum(recommendation_counts.values()) == WEEK_COUNT,
        pause_weeks=[row["week_id"] for row in weekly if row["recommendation"] == "暂停新增分流"],
        early_termination_weeks=[row["week_id"] for row in weekly if row["recommendation"] == "提前终止"],
    ),
    financial=dict(
        gmv_control_yuan=float(gmv_control_total), gmv_treatment_yuan=float(gmv_treatment_total),
        gmv_total_yuan=float(gmv_grand_total), gmv_control_wan=float(q2(gmv_control_total / D(10000))),
        gmv_treatment_wan=float(q2(gmv_treatment_total / D(10000))), gmv_total_wan=float(q2(gmv_grand_total / D(10000))),
        reconciliation_difference_yuan=float(gmv_recon_diff),
    ),
    formula_verification=dict(
        formula_cells=len(expected_cache), cached_formula_nodes=cached_formula_nodes,
        cache_errors=len(formula_errors), semantic_errors=len(semantic_errors),
        zero_error=len(formula_errors) == 0, semantic_zero_error=len(semantic_errors) == 0,
    ),
    files=dict(
        attachments=[os.path.basename(p) for p in attachment_paths], deliverable=deliverable_name,
        attachment_count=len(attachment_paths), deliverable_count=1,
    ),
    weekly=weekly_stats,
    assertions=dict(
        weeks_is_10=len(weekly) == WEEK_COUNT,
        exposure_detail_rows_closed=len(exposure_detail) == WEEK_COUNT * 2 * 3,
        mature_detail_rows_closed=len(mature_detail) == WEEK_COUNT * 2 * 3,
        loss_detail_rows_closed=len(loss_detail) == WEEK_COUNT * 2 * len(LOSS_REASONS),
        exposure_channel_reconciliation_zero=all(
            sum(x["actual"] for x in exposure_detail if x["week"] == row["week_id"] and x["arm"] == "对照组") == row["new_c"]
            and sum(x["actual"] for x in exposure_detail if x["week"] == row["week_id"] and x["arm"] == "实验组") == row["new_t"]
            for row in weekly),
        mature_channel_reconciliation_zero=all(
            sum(x["observed"] for x in mature_detail if x["week"] == row["week_id"] and x["arm"] == "对照组") == row["obs_c"]
            and sum(x["observed"] for x in mature_detail if x["week"] == row["week_id"] and x["arm"] == "实验组") == row["obs_t"]
            for row in weekly),
        loss_reason_reconciliation_zero=all(
            sum(x["events"] for x in loss_detail if x["week"] == row["week_id"]) == row["total_loss"] for row in weekly),
        recommendation_counts_closed=sum(recommendation_counts.values()) == WEEK_COUNT,
        recommendation_counts_match_plan=recommendation_counts == {"继续观察": 8, "暂停新增分流": 1, "提前终止": 1},
        pause_week_is_w06=[row["week_id"] for row in weekly if row["recommendation"] == "暂停新增分流"] == ["W06"],
        early_termination_week_is_w10=[row["week_id"] for row in weekly if row["recommendation"] == "提前终止"] == ["W10"],
        shock_types_cover_required=set(ev["event_type"] for ev in shock_events) == {"竞品大促", "平台规则变更", "季节性"},
        mature_sufficiency_reached=final["sufficiency_pct"] >= 100,
        stable_window_range_within_half_pp=stable_range <= Decimal("0.5"),
        financial_reconciliation_zero=gmv_recon_diff == Decimal("0.00"),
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
    "weeks": WEEK_COUNT,
    "recommendations": dict(recommendation_counts),
    "cum_control": final["cum_c"], "cum_treatment": final["cum_t"],
    "max_allocation_deviation_pp": float(max_alloc_dev),
    "w10_capture_pct": float(final["capture_pct"]),
    "w10_sufficiency_pct": float(final["sufficiency_pct"]),
    "w10_effect_diff_pp": float(final["effect_diff"]),
    "gmv_total_wan": float(q2(gmv_grand_total / D(10000))),
    "formulas": len(expected_cache),
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
