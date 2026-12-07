#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037488170635044 商家清退工作流 > 关闭商家经营权限（P2，meta_hit=false）
场景：棉朵BloomBaby 2026-Q1 清退执行权限关闭批次。36 个商家按商品下架、店铺冻结、
      权限回收、API 密钥吊销四环节执行关闭，复核强制顺序依赖，识别重试成功、
      最终失败、阻断未执行、已回滚与回滚失败判例，并实算对象级关闭率。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date, datetime, time, timedelta
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037488170635044"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
BATCH = "2026-Q1-CLOSE"
BATCH_LABEL = "2026-Q1"
EXECUTION_START = date(2026, 2, 9)
REVIEW_DATE = date(2026, 2, 12)
TOTAL_MERCHANTS = 36
MAX_ATTEMPTS = 3
ROLLBACK_SLA_HOURS = 4

# ============================================================
# 一、样式、公式缓存与通用写表工具
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}

DATE_FMT = "yyyy-mm-dd"
DT_FMT = "yyyy-mm-dd hh:mm"
INT_FMT = "#,##0"
NUM2_FMT = "#,##0.00"
RATIO_FMT = "0.000000"


def q6(x):
    return Decimal(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def ratio6(a, b):
    if not b:
        return Decimal("0.000000")
    return q6(Decimal(a) / Decimal(b))


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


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


def pct_num(a, b):
    return float(ratio6(a, b)) if b else 0.0


def step_is_closed(state):
    return state in {SUCCESS, RETRY_SUCCESS}


def step_close_text(state):
    return "已关闭" if step_is_closed(state) else "未关闭"


def dt_or_blank(x):
    return x if x else ""


# ============================================================
# 二、关闭规则、输入维度与 36 个商家执行数据
# ============================================================
SUCCESS = "首次成功"
RETRY_SUCCESS = "重试成功"
FAILED = "失败未关闭"
ROLLBACK_DONE = "已回滚"
ROLLBACK_FAILED = "回滚失败"
BLOCKED = "阻断未执行"

STEP_ORDER = ["listing", "freeze", "permission", "api"]
STEP_LABEL = {
    "listing": "商品下架",
    "freeze": "店铺冻结",
    "permission": "权限回收",
    "api": "API密钥吊销",
}
EDGE_DEFS = {
    "listing_freeze": ("listing", "freeze", "商品下架→店铺冻结"),
    "freeze_permission": ("freeze", "permission", "店铺冻结→权限回收"),
    "permission_api": ("permission", "api", "权限回收→API密钥吊销"),
}

# 指定判例：重试成功、最终失败、回滚与顺序违规。回滚失败表示回滚动作本身未成功，
# 平台不能证明对象仍处于关闭状态，因此按未关闭处理并阻断下游。
RETRY_STEP = {3: "listing", 8: "freeze", 13: "permission", 19: "api", 27: "listing"}
FINAL_FAILURE_STEP = {6: "listing", 18: "permission", 31: "api"}
ROLLBACK_SPEC = {
    12: dict(step="freeze", result=ROLLBACK_FAILED, trigger="冻结状态被旧定时任务回写", code="FREEZE_ROLLBACK_WRITE"),
    25: dict(step="api", result=ROLLBACK_DONE, trigger="应急密钥被破窗流程重新启用", code="API_BREAKGLASS_REENABLE"),
}
SEQUENCE_VIOLATIONS = {
    4: ["listing_freeze"],
    9: ["freeze_permission"],
    16: ["permission_api"],
    24: ["listing_freeze", "permission_api"],
}

CATEGORIES = [
    dict(code="FEED", name="喂养用品", risk="中"),
    dict(code="TOY", name="玩具教具", risk="中高"),
    dict(code="TEXTILE", name="寝居纺织", risk="中"),
    dict(code="CARE", name="洗护用品", risk="高"),
    dict(code="GEAR", name="出行用品", risk="中高"),
    dict(code="BOOK", name="早教图书", risk="低"),
]
CLOSURE_TYPES = ["强制清退", "协商退出", "违规累积清退"]
TRIGGER_REASONS = {
    "强制清退": "售假或严重违规终审通过",
    "协商退出": "商家主动退出且清算完成",
    "违规累积清退": "12个月违规积分达到清退线",
}
PREFIXES = ["澄星", "沐禾", "蓝湾", "启棉", "柔杉", "暖屿", "星浦", "禾润"]
ERROR_CODES = {
    ("listing", RETRY_SUCCESS): "LISTING_SYNC_TIMEOUT",
    ("freeze", RETRY_SUCCESS): "STORE_LOCK_CONFLICT",
    ("permission", RETRY_SUCCESS): "ROLE_SCOPE_MISMATCH",
    ("api", RETRY_SUCCESS): "KEY_REVOKE_TIMEOUT",
    ("listing", FAILED): "LISTING_BATCH_PARTIAL",
    ("permission", FAILED): "ROLE_OWNER_LOCKED",
    ("api", FAILED): "API_KEY_REVOKE_DENIED",
}


def base_time_for_idx(idx):
    day = EXECUTION_START + timedelta(days=(idx - 1) // 12)
    minute = ((idx - 1) % 12) * 17
    return datetime.combine(day, time(9, 0)) + timedelta(minutes=minute)


def initial_state(idx, step):
    if RETRY_STEP.get(idx) == step:
        return RETRY_SUCCESS
    if FINAL_FAILURE_STEP.get(idx) == step:
        return FAILED
    rb = ROLLBACK_SPEC.get(idx)
    if rb and rb["step"] == step:
        return rb["result"]
    return SUCCESS


def duration_minutes(idx, step, state):
    base = {
        "listing": 28 + (idx % 5) * 4,
        "freeze": 14 + (idx % 4) * 3,
        "permission": 18 + (idx % 3) * 4,
        "api": 12 + (idx % 4) * 2,
    }[step]
    if state == RETRY_SUCCESS:
        return base + 24
    if state == FAILED:
        return base + 56
    return base


def build_step_times(idx):
    """按上游关闭后才启动下游生成时间；未关闭则下游阻断。"""
    out = {}
    cursor = base_time_for_idx(idx)
    upstream_open = True
    for pos, step in enumerate(STEP_ORDER):
        state = initial_state(idx, step)
        if not upstream_open:
            out[step] = dict(state=BLOCKED, attempts=0, start=None, finish=None,
                             rollback_start=None, rollback_finish=None, error_code="UPSTREAM_NOT_CLOSED")
            continue
        dur = duration_minutes(idx, step, state)
        start = cursor
        finish = start + timedelta(minutes=dur)
        attempts = 1
        if state == RETRY_SUCCESS:
            attempts = 2
        elif state == FAILED:
            attempts = MAX_ATTEMPTS
        rollback_start = None
        rollback_finish = None
        error_code = ERROR_CODES.get((step, state), "无")
        if state in {ROLLBACK_DONE, ROLLBACK_FAILED}:
            rollback_start = finish + timedelta(minutes=16 + (idx % 3) * 4)
            rb = ROLLBACK_SPEC.get(idx, {})
            if rb.get("step") == step:
                error_code = rb["code"]
            if state == ROLLBACK_DONE:
                rollback_finish = rollback_start + timedelta(minutes=22)
        out[step] = dict(state=state, attempts=attempts, start=start, finish=finish,
                         rollback_start=rollback_start, rollback_finish=rollback_finish,
                         error_code=error_code)
        if step_is_closed(state):
            cursor = finish + timedelta(minutes=[8, 10, 8, 0][pos])
        else:
            upstream_open = False

    # 只对最终全关闭商家制造顺序重叠判例；不改变执行成败，只改变下游启动时间。
    for edge in SEQUENCE_VIOLATIONS.get(idx, []):
        upstream, downstream, _ = EDGE_DEFS[edge]
        up_finish = out[upstream]["finish"]
        down = out[downstream]
        if up_finish and down["start"] and step_is_closed(down["state"]):
            overlap = 5 + (idx % 3)
            new_start = up_finish - timedelta(minutes=overlap)
            shift = down["start"] - new_start
            down["start"] = new_start
            down["finish"] = down["finish"] - shift
    return out


def sequence_minutes(step_times, upstream, downstream):
    up_finish = step_times[upstream]["finish"]
    down_start = step_times[downstream]["start"]
    if not up_finish or not down_start:
        return 0
    minutes = int(round((up_finish - down_start).total_seconds() / 60))
    return max(0, minutes)


def processed_units(step, state, required, idx):
    if step_is_closed(state):
        return required
    if state == FAILED:
        if step == "listing":
            return max(0, required - (5 + idx % 5))
        if step in {"permission", "api"}:
            return max(0, required - 2)
        return 0
    return 0


merchants = []
for idx in range(1, TOTAL_MERCHANTS + 1):
    cat = CATEGORIES[(idx - 1) % len(CATEGORIES)]
    closure_type = CLOSURE_TYPES[(idx - 1) % len(CLOSURE_TYPES)]
    active_listings = 18 + (idx * 7) % 42
    role_accounts = 3 + (idx * 2) % 6
    api_keys = 1 + (idx * 3) % 5
    step_times = build_step_times(idx)
    seq_edge_minutes = {}
    seq_count = 0
    for edge_key, (up, down, _label) in EDGE_DEFS.items():
        mins = sequence_minutes(step_times, up, down)
        seq_edge_minutes[edge_key] = mins
        seq_count += int(mins > 0)

    units = {}
    required_map = {"listing": active_listings, "freeze": 1, "permission": role_accounts, "api": api_keys}
    for step in STEP_ORDER:
        st = step_times[step]["state"]
        required = required_map[step]
        units[step] = dict(required=required,
                           processed=processed_units(step, st, required, idx))
    closed_steps = sum(1 for step in STEP_ORDER if step_is_closed(step_times[step]["state"]))
    rollback_count = sum(1 for step in STEP_ORDER if step_times[step]["state"] in {ROLLBACK_DONE, ROLLBACK_FAILED})
    failure_count = sum(1 for step in STEP_ORDER if step_times[step]["state"] == FAILED)
    retry_count = sum(1 for step in STEP_ORDER if step_times[step]["state"] == RETRY_SUCCESS)
    blocked_count = sum(1 for step in STEP_ORDER if step_times[step]["state"] == BLOCKED)
    if rollback_count or failure_count or closed_steps < len(STEP_ORDER):
        outcome = "未完成关闭"
    elif seq_count:
        outcome = "条件关闭"
    else:
        outcome = "关闭完成"

    issues = []
    for step in STEP_ORDER:
        st = step_times[step]["state"]
        if st != SUCCESS:
            issues.append(f"{STEP_LABEL[step]}:{st}")
    if seq_count:
        edge_names = [EDGE_DEFS[k][2] for k, v in seq_edge_minutes.items() if v > 0]
        issues.append("顺序违规:" + "/".join(edge_names))
    if not issues:
        issues.append("无异常")

    merchants.append(dict(
        idx=idx,
        merchant_id=f"MD26-{idx:03d}",
        shop_id=f"SH26-{idx:04d}",
        merchant_name=f"{PREFIXES[(idx - 1) % len(PREFIXES)]}母婴{cat['name']}{idx:02d}店",
        category_code=cat["code"],
        category=cat["name"],
        category_risk=cat["risk"],
        closure_type=closure_type,
        trigger_reason=TRIGGER_REASONS[closure_type],
        approval_no=f"CLR-2026-{idx:04d}",
        order_zero="是",
        settlement_zero="是",
        evidence_ready="是",
        active_listings=active_listings,
        role_accounts=role_accounts,
        api_keys=api_keys,
        planned_date=EXECUTION_START + timedelta(days=(idx - 1) // 12),
        step_times=step_times,
        seq_edge_minutes=seq_edge_minutes,
        seq_count=seq_count,
        units=units,
        closed_steps=closed_steps,
        rollback_count=rollback_count,
        failure_count=failure_count,
        retry_count=retry_count,
        blocked_count=blocked_count,
        outcome=outcome,
        issue_summary="；".join(issues),
    ))

# ============================================================
# 三、事件流水、判例、工单与聚合闭合
# ============================================================
def event_rows_for_step(m, step, start_seq):
    st = m["step_times"][step]
    rows = []
    seq = start_seq
    label = STEP_LABEL[step]
    start = st["start"]
    finish = st["finish"]
    state = st["state"]
    if state == BLOCKED:
        rows.append(dict(event_id=f"EV26-{seq:04d}", merchant_id=m["merchant_id"], step=label,
                         event_type="阻断", attempt_no=0, start=None, finish=None,
                         result=BLOCKED, error_code="UPSTREAM_NOT_CLOSED", operator="close-orchestrator",
                         ticket_id=""))
        return rows, seq + 1
    if state == SUCCESS:
        rows.append(dict(event_id=f"EV26-{seq:04d}", merchant_id=m["merchant_id"], step=label,
                         event_type="执行", attempt_no=1, start=start, finish=finish,
                         result="成功", error_code="无", operator="close-orchestrator", ticket_id=""))
        return rows, seq + 1
    if state == RETRY_SUCCESS:
        fail_end = start + timedelta(minutes=max(6, int((finish - start).total_seconds() // 60 // 3)))
        retry_start = fail_end + timedelta(minutes=9)
        rows.append(dict(event_id=f"EV26-{seq:04d}", merchant_id=m["merchant_id"], step=label,
                         event_type="首次执行", attempt_no=1, start=start, finish=fail_end,
                         result="失败", error_code=st["error_code"], operator="close-orchestrator",
                         ticket_id=f"INC26-{m['idx']:03d}-{step[:2].upper()}"))
        rows.append(dict(event_id=f"EV26-{seq + 1:04d}", merchant_id=m["merchant_id"], step=label,
                         event_type="重试", attempt_no=2, start=retry_start, finish=finish,
                         result="成功", error_code="无", operator="close-orchestrator",
                         ticket_id=f"INC26-{m['idx']:03d}-{step[:2].upper()}"))
        return rows, seq + 2
    if state == FAILED:
        span = max(8, int((finish - start).total_seconds() // 60 // 4))
        t1 = start + timedelta(minutes=span)
        t2 = t1 + timedelta(minutes=span + 5)
        for attempt, (s, e) in enumerate([(start, t1), (t1 + timedelta(minutes=5), t2),
                                          (t2 + timedelta(minutes=5), finish)], 1):
            rows.append(dict(event_id=f"EV26-{seq:04d}", merchant_id=m["merchant_id"], step=label,
                             event_type="最终失败重试" if attempt > 1 else "首次执行", attempt_no=attempt,
                             start=s, finish=e, result="失败", error_code=st["error_code"],
                             operator="close-orchestrator", ticket_id=f"INC26-{m['idx']:03d}-{step[:2].upper()}"))
            seq += 1
        return rows, seq
    if state in {ROLLBACK_DONE, ROLLBACK_FAILED}:
        rows.append(dict(event_id=f"EV26-{seq:04d}", merchant_id=m["merchant_id"], step=label,
                         event_type="执行", attempt_no=1, start=start, finish=finish,
                         result="成功", error_code="无", operator="close-orchestrator", ticket_id=""))
        rows.append(dict(event_id=f"EV26-{seq + 1:04d}", merchant_id=m["merchant_id"], step=label,
                         event_type="回滚触发", attempt_no=0, start=st["rollback_start"], finish=st["rollback_start"],
                         result="触发", error_code=st["error_code"], operator="state-reconciler",
                         ticket_id=f"INC26-{m['idx']:03d}-{step[:2].upper()}"))
        rb_finish = st["rollback_finish"] or st["rollback_start"] + timedelta(minutes=ROLLBACK_SLA_HOURS * 60)
        rows.append(dict(event_id=f"EV26-{seq + 2:04d}", merchant_id=m["merchant_id"], step=label,
                         event_type="回滚执行", attempt_no=0, start=st["rollback_start"], finish=rb_finish,
                         result=state, error_code=st["error_code"], operator="state-reconciler",
                         ticket_id=f"INC26-{m['idx']:03d}-{step[:2].upper()}"))
        return rows, seq + 3
    raise AssertionError(f"unknown state {state}")


event_rows = []
event_seq = 1
for m in merchants:
    for step in STEP_ORDER:
        rows, event_seq = event_rows_for_step(m, step, event_seq)
        event_rows.extend(rows)

# 判例表：重试、最终失败、回滚、顺序违规均逐条列示。
incident_rows = []
incident_seq = 1
for m in merchants:
    for step in STEP_ORDER:
        st = m["step_times"][step]["state"]
        if st in {RETRY_SUCCESS, FAILED, ROLLBACK_DONE, ROLLBACK_FAILED}:
            typ = st
            impact = "是" if st in {FAILED, ROLLBACK_DONE, ROLLBACK_FAILED} else "否"
            severity = "高" if impact == "是" else "中"
            action = {
                RETRY_SUCCESS: "重试已成功，保留错误码并纳入容量复盘",
                FAILED: "重试次数耗尽，阻断下游并生成重关工单",
                ROLLBACK_DONE: "回滚完成，恢复事前状态，重新走关闭审批",
                ROLLBACK_FAILED: "回滚失败且状态不可证，升级平台值班经理",
            }[st]
            incident_rows.append(dict(
                incident_id=f"CASE26-{incident_seq:03d}", merchant_id=m["merchant_id"], step=STEP_LABEL[step],
                incident_type=typ, edge="", trigger_or_error=m["step_times"][step]["error_code"],
                attempts=m["step_times"][step]["attempts"], final_state=st, impact_closure=impact,
                severity=severity, ticket_id=f"INC26-{m['idx']:03d}-{step[:2].upper()}", action=action,
            ))
            incident_seq += 1
    for edge_key, mins in m["seq_edge_minutes"].items():
        if mins > 0:
            up, down, edge_label = EDGE_DEFS[edge_key]
            incident_rows.append(dict(
                incident_id=f"CASE26-{incident_seq:03d}", merchant_id=m["merchant_id"], step=STEP_LABEL[down],
                incident_type="顺序违规", edge=edge_label, trigger_or_error=f"下游提前{mins}分钟启动",
                attempts=0, final_state="已关闭但需复盘", impact_closure="否", severity="中",
                ticket_id=f"INC26-{m['idx']:03d}-SEQ", action="补偿复核通过后方可归档；修改编排锁防止提前启动",
            ))
            incident_seq += 1

# 工单台账与判例一一对应。
ticket_rows = []
for i, row in enumerate(incident_rows, 1):
    status = "已关闭" if row["incident_type"] in {RETRY_SUCCESS, "顺序违规"} else "处理中"
    if row["incident_type"] == ROLLBACK_FAILED:
        status = "升级处理中"
    ticket_rows.append([
        row["ticket_id"], row["incident_id"], row["merchant_id"], row["step"], row["incident_type"],
        row["severity"], status, REVIEW_DATE, "平台治理值班组", row["action"],
    ])

# 聚合。
outcome_counts = Counter(m["outcome"] for m in merchants)
state_counts = {step: Counter(m["step_times"][step]["state"] for m in merchants) for step in STEP_ORDER}
closed_step_counts = {step: sum(1 for m in merchants if step_is_closed(m["step_times"][step]["state"])) for step in STEP_ORDER}
closed_step_instances = sum(closed_step_counts.values())
not_closed_instances = sum(1 for m in merchants for step in STEP_ORDER if not step_is_closed(m["step_times"][step]["state"]))
total_step_instances = TOTAL_MERCHANTS * len(STEP_ORDER)
blocked_events = sum(1 for m in merchants for step in STEP_ORDER if m["step_times"][step]["state"] == BLOCKED)
retry_events = sum(1 for m in merchants for step in STEP_ORDER if m["step_times"][step]["state"] == RETRY_SUCCESS)
final_failure_events = sum(1 for m in merchants for step in STEP_ORDER if m["step_times"][step]["state"] == FAILED)
rollback_events = sum(1 for m in merchants for step in STEP_ORDER if m["step_times"][step]["state"] in {ROLLBACK_DONE, ROLLBACK_FAILED})
rollback_completed = sum(1 for m in merchants for step in STEP_ORDER if m["step_times"][step]["state"] == ROLLBACK_DONE)
rollback_failed = sum(1 for m in merchants for step in STEP_ORDER if m["step_times"][step]["state"] == ROLLBACK_FAILED)
sequence_violation_events = sum(m["seq_count"] for m in merchants)
sequence_violation_merchants = sum(1 for m in merchants if m["seq_count"] > 0)
unit_totals = {
    step: dict(
        required=sum(m["units"][step]["required"] for m in merchants),
        processed=sum(m["units"][step]["processed"] for m in merchants),
    ) for step in STEP_ORDER
}
for step in STEP_ORDER:
    unit_totals[step]["rate"] = ratio6(unit_totals[step]["processed"], unit_totals[step]["required"])

total_required_objects = sum(v["required"] for v in unit_totals.values())
total_processed_objects = sum(v["processed"] for v in unit_totals.values())
object_closure_rate = ratio6(total_processed_objects, total_required_objects)
close_ready_merchants = outcome_counts["关闭完成"] + outcome_counts["条件关闭"]
close_ready_rate = ratio6(close_ready_merchants, TOTAL_MERCHANTS)
closure_type_counts = Counter(m["closure_type"] for m in merchants)
category_counts = Counter(m["category"] for m in merchants)
event_type_counts = Counter(r["event_type"] for r in event_rows)
incident_type_counts = Counter(r["incident_type"] for r in incident_rows)

assert len(merchants) == TOTAL_MERCHANTS
assert outcome_counts == {"关闭完成": 27, "条件关闭": 4, "未完成关闭": 5}, outcome_counts
assert sum(outcome_counts.values()) == TOTAL_MERCHANTS
assert closed_step_counts == {"listing": 35, "freeze": 34, "permission": 33, "api": 31}, closed_step_counts
assert closed_step_instances == 133
assert not_closed_instances == 11
assert closed_step_instances + not_closed_instances == total_step_instances
assert retry_events == 5
assert final_failure_events == 3
assert rollback_events == 2
assert rollback_completed == 1 and rollback_failed == 1
assert blocked_events == 6
assert sequence_violation_events == 5
assert sequence_violation_merchants == 4
assert len(incident_rows) == retry_events + final_failure_events + rollback_events + sequence_violation_events
assert len(ticket_rows) == len(incident_rows)
assert len(event_rows) == (
    sum(1 for m in merchants for step in STEP_ORDER if m["step_times"][step]["state"] == SUCCESS)
    + retry_events * 2 + final_failure_events * MAX_ATTEMPTS + rollback_events * 3 + blocked_events
)

# ============================================================
# 四、附件01 清退执行批次商家总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "清退批次总账"
ledger_rows = []
for m in merchants:
    ledger_rows.append([
        m["merchant_id"], m["shop_id"], m["merchant_name"], m["category"], m["category_risk"],
        m["closure_type"], m["trigger_reason"], m["approval_no"], m["order_zero"], m["settlement_zero"],
        m["active_listings"], m["role_accounts"], m["api_keys"], m["planned_date"], "待执行关闭",
    ])
write_table(ws, 1,
            ["商家编号", "店铺编号", "商家名称", "经营类目", "类目风险", "清退类型", "触发原因", "审批单号",
             "未结订单清零", "待结款项清零", "在售商品数", "权限账号数", "API密钥数", "计划执行日期", "批次状态"],
            ledger_rows,
            fmts={11: INT_FMT, 12: INT_FMT, 13: INT_FMT, 14: DATE_FMT},
            widths=[12, 12, 28, 14, 10, 14, 34, 16, 14, 14, 12, 12, 12, 14, 14],
            title=f"{ENTITY} · 附件01 {BATCH_LABEL}清退执行权限关闭批次商家总账（36个商家）",
            notes=["口径：仅纳入审批终判通过、未结订单清零、待结款项清零的商家；关闭对象含在售商品、店铺、权限账号与API密钥。"])
ws2 = wb.create_sheet("执行前置核验")
pre_rows = []
for m in merchants:
    pre_rows.append([
        m["merchant_id"], m["approval_no"], "终审通过", m["order_zero"], m["settlement_zero"], m["evidence_ready"],
        "消费者赔付已冻结" if m["closure_type"] == "强制清退" else "无赔付争议",
        "通过", "进入关闭执行队列",
    ])
write_table(ws2, 1,
            ["商家编号", "审批单号", "审批状态", "订单清零", "结算清零", "证据包齐备", "消费者处置", "前置结论", "队列动作"],
            pre_rows,
            widths=[12, 16, 12, 10, 10, 12, 22, 10, 20],
            title=f"{ENTITY} · 附件01 权限关闭执行前置核验",
            notes=["口径：任一前置项不通过即不得进入关闭队列；本批次36个商家前置核验全部通过。"])
ws3 = wb.create_sheet("类目与清退结构")
cat_rows = []
for cat in CATEGORIES:
    ms = [m for m in merchants if m["category_code"] == cat["code"]]
    cat_rows.append([cat["code"], cat["name"], len(ms), sum(x["active_listings"] for x in ms),
                     sum(x["role_accounts"] for x in ms), sum(x["api_keys"] for x in ms), cat["risk"]])
write_table(ws3, 1,
            ["类目代码", "经营类目", "商家数", "在售商品数", "权限账号数", "API密钥数", "类目风险"],
            cat_rows,
            fmts={3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT},
            widths=[12, 16, 10, 14, 14, 12, 10],
            title=f"{ENTITY} · 附件01 批次类目与关闭对象结构")
wb.save(os.path.join(ATT, "附件01_清退执行批次商家总账.xlsx"))
print("att01 done")

# ============================================================
# 五、附件02 商品下架与店铺冻结执行日志
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "商品下架执行日志"
listing_rows = []
for m in merchants:
    st = m["step_times"]["listing"]
    listing_rows.append([
        m["merchant_id"], m["merchant_name"], m["active_listings"], m["units"]["listing"]["processed"],
        st["state"], st["attempts"], dt_or_blank(st["start"]), dt_or_blank(st["finish"]),
        st["error_code"], "全量在售商品" if step_is_closed(st["state"]) else "存在未闭环商品",
    ])
write_table(ws, 1,
            ["商家编号", "商家名称", "应下架商品数", "已核验下架数", "执行状态", "尝试次数", "开始时间", "完成/失败时间",
             "错误码", "关闭对象口径"],
            listing_rows,
            fmts={3: INT_FMT, 4: INT_FMT, 6: INT_FMT, 7: DT_FMT, 8: DT_FMT},
            widths=[12, 28, 14, 14, 14, 10, 18, 18, 24, 22],
            title=f"{ENTITY} · 附件02 商品下架执行日志",
            notes=["口径：只有执行状态为首次成功或重试成功且已核验下架数=应下架商品数，商品下架环节才视为已关闭。"])
ws2 = wb.create_sheet("店铺冻结执行日志")
freeze_rows = []
for m in merchants:
    st = m["step_times"]["freeze"]
    rb = ROLLBACK_SPEC.get(m["idx"]) if ROLLBACK_SPEC.get(m["idx"], {}).get("step") == "freeze" else None
    freeze_rows.append([
        m["merchant_id"], m["shop_id"], 1, m["units"]["freeze"]["processed"], st["state"], st["attempts"],
        dt_or_blank(st["start"]), dt_or_blank(st["finish"]), dt_or_blank(st["rollback_start"]),
        dt_or_blank(st["rollback_finish"]), rb["trigger"] if rb else "无", st["error_code"],
    ])
write_table(ws2, 1,
            ["商家编号", "店铺编号", "应冻结店铺数", "已核验冻结数", "执行状态", "尝试次数", "开始时间", "完成/失败时间",
             "回滚触发时间", "回滚完成时间", "回滚触发原因", "错误码"],
            freeze_rows,
            fmts={3: INT_FMT, 4: INT_FMT, 6: INT_FMT, 7: DT_FMT, 8: DT_FMT, 9: DT_FMT, 10: DT_FMT},
            widths=[12, 12, 14, 14, 14, 10, 18, 18, 18, 18, 34, 24],
            title=f"{ENTITY} · 附件02 店铺冻结执行日志",
            notes=["口径：店铺冻结必须在商品下架完成后启动；冻结被回滚或回滚失败均不得认定为已关闭。"])
ws3 = wb.create_sheet("执行口径说明")
notes_rows = [
    ["商品下架", "首次成功/重试成功", "全部在售商品不可售且搜索、推荐、详情购买链路均关闭", "失败未关闭/阻断未执行"],
    ["店铺冻结", "首次成功/重试成功", "店铺后台只读、不可新增商品、不可修改价格库存、不可发起营销活动", "已回滚/回滚失败/阻断未执行"],
    ["阻断规则", "任一上游未关闭", "下游环节不得启动，事件流水记录阻断未执行", "人工绕过即记顺序违规"],
]
write_table(ws3, 1,
            ["环节", "可认定关闭状态", "核验口径", "不可认定关闭状态"], notes_rows,
            widths=[14, 24, 72, 34],
            title=f"{ENTITY} · 附件02 商品与店铺关闭口径")
wb.save(os.path.join(ATT, "附件02_商品下架与店铺冻结执行日志.xlsx"))
print("att02 done")

# ============================================================
# 六、附件03 权限回收与API密钥吊销台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "权限回收台账"
perm_rows = []
for m in merchants:
    st = m["step_times"]["permission"]
    perm_rows.append([
        m["merchant_id"], m["merchant_name"], m["role_accounts"], m["units"]["permission"]["processed"],
        st["state"], st["attempts"], dt_or_blank(st["start"]), dt_or_blank(st["finish"]),
        "店主账号+员工账号+财务只读账号", st["error_code"],
    ])
write_table(ws, 1,
            ["商家编号", "商家名称", "应回收账号数", "已核验回收数", "执行状态", "尝试次数", "开始时间", "完成/失败时间",
             "权限范围", "错误码"],
            perm_rows,
            fmts={3: INT_FMT, 4: INT_FMT, 6: INT_FMT, 7: DT_FMT, 8: DT_FMT},
            widths=[12, 28, 14, 14, 14, 10, 18, 18, 42, 24],
            title=f"{ENTITY} · 附件03 商家权限回收台账",
            notes=["口径：权限回收必须在店铺冻结完成后启动；回收范围包括登录、商品、订单、营销、财务与客服权限。"])
ws2 = wb.create_sheet("API密钥吊销台账")
api_rows = []
for m in merchants:
    st = m["step_times"]["api"]
    rb = ROLLBACK_SPEC.get(m["idx"]) if ROLLBACK_SPEC.get(m["idx"], {}).get("step") == "api" else None
    api_rows.append([
        m["merchant_id"], m["merchant_name"], m["api_keys"], m["units"]["api"]["processed"],
        st["state"], st["attempts"], dt_or_blank(st["start"]), dt_or_blank(st["finish"]),
        dt_or_blank(st["rollback_start"]), dt_or_blank(st["rollback_finish"]),
        rb["trigger"] if rb else "无", st["error_code"],
    ])
write_table(ws2, 1,
            ["商家编号", "商家名称", "应吊销密钥数", "已核验吊销数", "执行状态", "尝试次数", "开始时间", "完成/失败时间",
             "回滚触发时间", "回滚完成时间", "回滚触发原因", "错误码"],
            api_rows,
            fmts={3: INT_FMT, 4: INT_FMT, 6: INT_FMT, 7: DT_FMT, 8: DT_FMT, 9: DT_FMT, 10: DT_FMT},
            widths=[12, 28, 14, 14, 14, 10, 18, 18, 18, 18, 34, 24],
            title=f"{ENTITY} · 附件03 API密钥吊销台账",
            notes=["口径：API密钥吊销必须在权限回收完成后启动；破窗流程重新启用密钥属于回滚判例，必须重新关闭。"])
ws3 = wb.create_sheet("权限对象明细")
object_rows = []
for m in merchants:
    for n in range(1, m["role_accounts"] + 1):
        object_rows.append([f"ROLE-{m['idx']:03d}-{n:02d}", m["merchant_id"], "权限账号",
                            "店主账号" if n == 1 else "员工账号", m["step_times"]["permission"]["state"]])
    for n in range(1, m["api_keys"] + 1):
        object_rows.append([f"KEY-{m['idx']:03d}-{n:02d}", m["merchant_id"], "API密钥",
                            "开放平台读写密钥" if n == 1 else "开放平台只读密钥", m["step_times"]["api"]["state"]])
write_table(ws3, 1,
            ["对象编号", "商家编号", "对象类型", "对象说明", "所属环节执行状态"], object_rows,
            widths=[18, 12, 12, 30, 20],
            title=f"{ENTITY} · 附件03 权限账号与API密钥对象明细（{len(object_rows)}个对象）")
wb.save(os.path.join(ATT, "附件03_权限回收与API密钥吊销台账.xlsx"))
print("att03 done")

# ============================================================
# 七、附件04 关闭顺序依赖与回滚重试规则矩阵
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "关闭顺序依赖矩阵"
dep_rows = [
    ["ORD-01", "商品下架→店铺冻结", "商品下架完成前不得冻结店铺，避免商家仍在售但店铺状态不一致", "下游开始时间≥上游完成时间", "提前启动即顺序违规"],
    ["ORD-02", "店铺冻结→权限回收", "店铺冻结完成前不得回收权限，保留执行值守与证据导出能力", "下游开始时间≥上游完成时间", "提前启动即顺序违规"],
    ["ORD-03", "权限回收→API密钥吊销", "权限回收完成前不得仅吊销API密钥，防止人机权限状态割裂", "下游开始时间≥上游完成时间", "提前启动即顺序违规"],
    ["ORD-04", "上游未关闭阻断", "任一上游失败、回滚或状态不可证，下游必须阻断未执行", "无下游开始时间", "绕过阻断即重大缺陷"],
]
write_table(ws, 1,
            ["规则编号", "依赖边", "控制目标", "判定口径", "违例处理"], dep_rows,
            widths=[10, 28, 72, 34, 28],
            title=f"{ENTITY} · 附件04 关闭顺序依赖矩阵")
ws2 = wb.create_sheet("重试与回滚规则")
retry_rows = [
    ["RET-01", "瞬时冲突", "同一环节最多自动重试2次；首次+2次重试共3次尝试", "重试成功不改变最终关闭结论，但形成判例"],
    ["RET-02", "重试耗尽", "第3次仍失败即失败未关闭", "阻断下游并生成高优先级重关工单"],
    ["RBK-01", "状态回写", "关闭后被旧任务、人工破窗或异常作业恢复事前状态即触发回滚", "已回滚商家不得归档"],
    ["RBK-02", "回滚失败", "回滚动作失败或最终状态不可证即回滚失败", "升级值班经理，冻结后续自动化"],
    ["RBK-03", "回滚时限", "回滚复核与处置须在4小时内完成", "超过时限升级重大运营事故"],
]
write_table(ws2, 1,
            ["规则编号", "规则名称", "规则口径", "处置要求"], retry_rows,
            widths=[10, 18, 76, 58],
            title=f"{ENTITY} · 附件04 重试与回滚规则")
ws3 = wb.create_sheet("关闭结论矩阵")
conclusion_rows = [
    ["关闭完成", "四环节均已关闭；顺序违规事件=0；最终失败事件=0；回滚事件=0", "归档并进入30天复核"],
    ["条件关闭", "四环节均已关闭；存在顺序违规但补偿复核通过；无失败和回滚", "完成顺序偏差复盘后归档"],
    ["未完成关闭", "任一环节失败未关闭、阻断未执行、已回滚或回滚失败", "阻断下游并启动重关/回滚工单"],
]
write_table(ws3, 1,
            ["关闭结论", "判定条件", "后续动作"], conclusion_rows,
            widths=[14, 96, 44],
            title=f"{ENTITY} · 附件04 商家关闭结论矩阵")
ws4 = wb.create_sheet("判例索引")
case_index_rows = []
for row in incident_rows:
    case_index_rows.append([row["incident_id"], row["merchant_id"], row["incident_type"], row["step"],
                            row["edge"] or row["trigger_or_error"], row["impact_closure"], row["ticket_id"]])
write_table(ws4, 1,
            ["判例编号", "商家编号", "判例类型", "环节", "触发/依赖边", "影响关闭", "工单号"], case_index_rows,
            widths=[14, 12, 14, 16, 40, 10, 18],
            title=f"{ENTITY} · 附件04 关闭执行判例索引（{len(case_index_rows)}件）")
wb.save(os.path.join(ATT, "附件04_关闭顺序依赖与回滚重试规则矩阵.xlsx"))
print("att04 done")

# ============================================================
# 八、附件05 执行事件流水与补偿工单台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "执行事件流水"
ev_rows = []
for r in event_rows:
    ev_rows.append([
        r["event_id"], r["merchant_id"], r["step"], r["event_type"], r["attempt_no"],
        dt_or_blank(r["start"]), dt_or_blank(r["finish"]), r["result"], r["error_code"], r["operator"], r["ticket_id"],
    ])
write_table(ws, 1,
            ["事件ID", "商家编号", "环节", "事件类型", "尝试次数", "开始时间", "结束时间", "事件结果", "错误码", "执行主体", "关联工单"],
            ev_rows,
            fmts={5: INT_FMT, 6: DT_FMT, 7: DT_FMT},
            widths=[14, 12, 16, 14, 10, 18, 18, 14, 24, 18, 18],
            title=f"{ENTITY} · 附件05 权限关闭执行事件流水（{len(ev_rows)}条）",
            notes=["口径：事件流水含首次执行、自动重试、最终失败、阻断未执行、回滚触发与回滚执行；不允许省略失败尝试。"])
ws2 = wb.create_sheet("补偿工单台账")
write_table(ws2, 1,
            ["工单号", "判例编号", "商家编号", "环节", "类型", "严重度", "工单状态", "登记日期", "责任组", "处置口径"],
            ticket_rows,
            widths=[18, 14, 12, 16, 14, 10, 14, 12, 18, 68],
            title=f"{ENTITY} · 附件05 补偿与重关工单台账（{len(ticket_rows)}件）")
ws3 = wb.create_sheet("批次执行日历")
calendar_rows = []
for day in sorted(set(m["planned_date"] for m in merchants)):
    ms = [m for m in merchants if m["planned_date"] == day]
    calendar_rows.append([day, len(ms), f"{day.isoformat()} 09:00-18:00", "close-orchestrator", "执行完成" if day < REVIEW_DATE else "复核完成"])
write_table(ws3, 1,
            ["执行日期", "商家数", "执行窗口", "编排服务", "窗口状态"], calendar_rows,
            fmts={1: DATE_FMT, 2: INT_FMT},
            widths=[14, 10, 26, 22, 14],
            title=f"{ENTITY} · 附件05 批次执行日历")
wb.save(os.path.join(ATT, "附件05_执行事件流水与补偿工单台账.xlsx"))
print("att05 done")

# ============================================================
# 九、交付物：商家经营权限关闭执行报告（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "关闭执行总览"
ws_step = wb.create_sheet("四环节执行明细")
ws_order = wb.create_sheet("顺序依赖复核")
ws_case = wb.create_sheet("回滚与失败重试判例")
ws_close = wb.create_sheet("关闭结论明细")
ws_rep = wb.create_sheet("治理报告与后续动作")

FIRST_DATA_ROW = 4
LAST_DATA_ROW = FIRST_DATA_ROW + len(merchants) - 1

# ---- Sheet2 四环节执行明细 ----
step_header = ["商家编号", "商家名称", "商品下架状态", "商品下架关闭", "在售商品数", "已下架商品数", "商品下架率",
               "店铺冻结状态", "店铺冻结关闭", "店铺数", "已冻结店铺数", "权限回收状态", "权限回收关闭",
               "权限账号数", "已回收账号数", "API吊销状态", "API吊销关闭", "API密钥数", "已吊销密钥数",
               "已关闭环节数", "异常摘要"]
for c, h in enumerate(step_header, 1):
    put(ws_step, 3, c, h, bold=True, fill=HDR_FILL)
ws_step.cell(row=1, column=1, value=f"{ENTITY} · {BATCH_LABEL} 商家权限关闭四环节执行明细").font = TITLE_FONT
ws_step.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(step_header))
for i, m in enumerate(merchants, FIRST_DATA_ROW):
    vals = [
        m["merchant_id"], m["merchant_name"], m["step_times"]["listing"]["state"],
        (f"=IF(OR(C{i}=\"首次成功\",C{i}=\"重试成功\"),\"已关闭\",\"未关闭\")", step_close_text(m["step_times"]["listing"]["state"])),
        m["units"]["listing"]["required"], m["units"]["listing"]["processed"],
        (f"=IF(E{i}=0,1,F{i}/E{i})", float(ratio6(m["units"]["listing"]["processed"], m["units"]["listing"]["required"]))),
        m["step_times"]["freeze"]["state"],
        (f"=IF(OR(H{i}=\"首次成功\",H{i}=\"重试成功\"),\"已关闭\",\"未关闭\")", step_close_text(m["step_times"]["freeze"]["state"])),
        m["units"]["freeze"]["required"], m["units"]["freeze"]["processed"],
        m["step_times"]["permission"]["state"],
        (f"=IF(OR(L{i}=\"首次成功\",L{i}=\"重试成功\"),\"已关闭\",\"未关闭\")", step_close_text(m["step_times"]["permission"]["state"])),
        m["units"]["permission"]["required"], m["units"]["permission"]["processed"],
        m["step_times"]["api"]["state"],
        (f"=IF(OR(P{i}=\"首次成功\",P{i}=\"重试成功\"),\"已关闭\",\"未关闭\")", step_close_text(m["step_times"]["api"]["state"])),
        m["units"]["api"]["required"], m["units"]["api"]["processed"],
        (f"=COUNTIF(D{i},\"已关闭\")+COUNTIF(I{i},\"已关闭\")+COUNTIF(M{i},\"已关闭\")+COUNTIF(Q{i},\"已关闭\")", m["closed_steps"]),
        m["issue_summary"],
    ]
    for col, val in enumerate(vals, 1):
        fmt = INT_FMT if col in {5, 6, 10, 11, 14, 15, 18, 19, 20} else RATIO_FMT if col == 7 else None
        put(ws_step, i, col, val, fmt=fmt)
autowidth(ws_step, [12, 28, 14, 12, 12, 12, 12, 14, 12, 10, 12, 14, 12, 12, 12, 14, 12, 12, 12, 12, 82])
wrap_all(ws_step)

# ---- Sheet3 顺序依赖复核 ----
order_header = ["商家编号", "商品下架完成", "店铺冻结开始", "店铺冻结完成", "权限回收开始", "权限回收完成",
                "API吊销开始", "API吊销完成", "商品→店铺违规分钟", "店铺→权限违规分钟", "权限→API违规分钟",
                "顺序违规事件数", "顺序复核结论", "补偿复核单号"]
for c, h in enumerate(order_header, 1):
    put(ws_order, 3, c, h, bold=True, fill=HDR_FILL)
ws_order.cell(row=1, column=1, value=f"{ENTITY} · {BATCH_LABEL} 关闭顺序依赖复核").font = TITLE_FONT
ws_order.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(order_header))
for i, m in enumerate(merchants, FIRST_DATA_ROW):
    st = m["step_times"]
    seq_ticket = f"INC26-{m['idx']:03d}-SEQ" if m["seq_count"] else "无"
    vals = [
        m["merchant_id"], dt_or_blank(st["listing"]["finish"]), dt_or_blank(st["freeze"]["start"]),
        dt_or_blank(st["freeze"]["finish"]), dt_or_blank(st["permission"]["start"]), dt_or_blank(st["permission"]["finish"]),
        dt_or_blank(st["api"]["start"]), dt_or_blank(st["api"]["finish"]),
        (f"=IF(OR(B{i}=\"\",C{i}=\"\"),0,MAX(0,ROUND((B{i}-C{i})*1440,0)))", m["seq_edge_minutes"]["listing_freeze"]),
        (f"=IF(OR(D{i}=\"\",E{i}=\"\"),0,MAX(0,ROUND((D{i}-E{i})*1440,0)))", m["seq_edge_minutes"]["freeze_permission"]),
        (f"=IF(OR(F{i}=\"\",G{i}=\"\"),0,MAX(0,ROUND((F{i}-G{i})*1440,0)))", m["seq_edge_minutes"]["permission_api"]),
        (f"=IF(I{i}>0,1,0)+IF(J{i}>0,1,0)+IF(K{i}>0,1,0)", m["seq_count"]),
        (f"=IF(L{i}>0,\"存在违规\",\"通过\")", "存在违规" if m["seq_count"] else "通过"),
        seq_ticket,
    ]
    for col, val in enumerate(vals, 1):
        fmt = DT_FMT if col in set(range(2, 9)) and val else INT_FMT if col in {9, 10, 11, 12} else None
        put(ws_order, i, col, val, fmt=fmt)
autowidth(ws_order, [12, 18, 18, 18, 18, 18, 18, 18, 18, 18, 18, 14, 14, 18])
wrap_all(ws_order)

# ---- Sheet4 回滚与失败重试判例 ----
case_header = ["判例编号", "商家编号", "环节", "判例类型", "依赖边/触发", "尝试次数", "最终状态", "影响关闭",
               "严重度", "工单号", "处置动作", "升级判断"]
for c, h in enumerate(case_header, 1):
    put(ws_case, 3, c, h, bold=True, fill=HDR_FILL)
ws_case.cell(row=1, column=1, value=f"{ENTITY} · {BATCH_LABEL} 回滚、失败重试与顺序违规判例").font = TITLE_FONT
ws_case.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(case_header))
for i, row in enumerate(incident_rows, FIRST_DATA_ROW):
    upgrade = "升级" if row["severity"] == "高" else "复盘"
    vals = [
        row["incident_id"], row["merchant_id"], row["step"], row["incident_type"],
        row["edge"] or row["trigger_or_error"], row["attempts"], row["final_state"], row["impact_closure"],
        row["severity"], row["ticket_id"], row["action"],
        (f"=IF(OR(I{i}=\"高\",H{i}=\"是\"),\"升级\",\"复盘\")", upgrade),
    ]
    for col, val in enumerate(vals, 1):
        fmt = INT_FMT if col == 6 else None
        put(ws_case, i, col, val, fmt=fmt)
case_summary_start = FIRST_DATA_ROW + len(incident_rows) + 2
case_summary = [
    ("判例总数", (f"=COUNTA($A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + len(incident_rows) - 1})", len(incident_rows)), "件", "重试、失败、回滚与顺序违规判例合计"),
    ("重试成功判例", (f"=COUNTIF($D${FIRST_DATA_ROW}:$D${FIRST_DATA_ROW + len(incident_rows) - 1},\"重试成功\")", retry_events), "件", "首次失败后自动重试成功"),
    ("失败未关闭判例", (f"=COUNTIF($D${FIRST_DATA_ROW}:$D${FIRST_DATA_ROW + len(incident_rows) - 1},\"失败未关闭\")", final_failure_events), "件", "重试次数耗尽"),
    ("回滚判例", (f"=COUNTIF($D${FIRST_DATA_ROW}:$D${FIRST_DATA_ROW + len(incident_rows) - 1},\"已回滚\")+COUNTIF($D${FIRST_DATA_ROW}:$D${FIRST_DATA_ROW + len(incident_rows) - 1},\"回滚失败\")", rollback_events), "件", "含已回滚与回滚失败"),
    ("顺序违规判例", (f"=COUNTIF($D${FIRST_DATA_ROW}:$D${FIRST_DATA_ROW + len(incident_rows) - 1},\"顺序违规\")", sequence_violation_events), "件", "下游提前启动"),
    ("影响关闭判例", (f"=COUNTIF($H${FIRST_DATA_ROW}:$H${FIRST_DATA_ROW + len(incident_rows) - 1},\"是\")", sum(1 for r in incident_rows if r["impact_closure"] == "是")), "件", "最终失败或回滚"),
    ("高严重度且影响关闭", (f"=COUNTIFS($H${FIRST_DATA_ROW}:$H${FIRST_DATA_ROW + len(incident_rows) - 1},\"是\",$I${FIRST_DATA_ROW}:$I${FIRST_DATA_ROW + len(incident_rows) - 1},\"高\")", sum(1 for r in incident_rows if r["impact_closure"] == "是" and r["severity"] == "高")), "件", "COUNTIFS多条件复算"),
]
for c, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws_case, case_summary_start - 1, c, h, bold=True, fill=HDR_FILL)
for ri, row in enumerate(case_summary, case_summary_start):
    for col, val in enumerate(row, 1):
        fmt = INT_FMT if col == 2 else None
        put(ws_case, ri, col, val, fmt=fmt)
autowidth(ws_case, [14, 12, 16, 14, 38, 10, 18, 10, 10, 18, 68, 12])
wrap_all(ws_case)

# ---- Sheet5 关闭结论明细 ----
close_header = ["商家编号", "店铺编号", "清退类型", "经营类目", "商品下架", "店铺冻结", "权限回收", "API吊销",
                "已关闭环节数", "顺序违规事件数", "回滚事件数", "最终失败事件数", "关闭结论", "环节关闭率",
                "应关闭对象数", "已核验关闭对象数", "对象关闭率", "建议动作", "结论依据"]
for c, h in enumerate(close_header, 1):
    put(ws_close, 3, c, h, bold=True, fill=HDR_FILL)
ws_close.cell(row=1, column=1, value=f"{ENTITY} · {BATCH_LABEL} 商家经营权限关闭结论明细").font = TITLE_FONT
ws_close.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(close_header))
for i, m in enumerate(merchants, FIRST_DATA_ROW):
    required_objects = sum(m["units"][step]["required"] for step in STEP_ORDER)
    processed_objects = sum(m["units"][step]["processed"] for step in STEP_ORDER)
    action = ("归档并进入30天复核" if m["outcome"] == "关闭完成" else
              "完成顺序偏差复盘后归档" if m["outcome"] == "条件关闭" else
              "阻断下游并启动重关/回滚工单")
    vals = [
        m["merchant_id"], m["shop_id"], m["closure_type"], m["category"],
        (f"='四环节执行明细'!D{i}", step_close_text(m["step_times"]["listing"]["state"])),
        (f"='四环节执行明细'!I{i}", step_close_text(m["step_times"]["freeze"]["state"])),
        (f"='四环节执行明细'!M{i}", step_close_text(m["step_times"]["permission"]["state"])),
        (f"='四环节执行明细'!Q{i}", step_close_text(m["step_times"]["api"]["state"])),
        (f"='四环节执行明细'!T{i}", m["closed_steps"]),
        (f"='顺序依赖复核'!L{i}", m["seq_count"]),
        m["rollback_count"], m["failure_count"],
        (f"=IF(OR(K{i}>0,L{i}>0,I{i}<4),\"未完成关闭\",IF(J{i}>0,\"条件关闭\",\"关闭完成\"))", m["outcome"]),
        (f"=I{i}/4", float(ratio6(m["closed_steps"], 4))),
        required_objects, processed_objects,
        (f"=IF(O{i}=0,1,P{i}/O{i})", float(ratio6(processed_objects, required_objects))),
        (f"=IF(M{i}=\"关闭完成\",\"归档并进入30天复核\",IF(M{i}=\"条件关闭\",\"完成顺序偏差复盘后归档\",\"阻断下游并启动重关/回滚工单\"))", action),
        m["issue_summary"],
    ]
    for col, val in enumerate(vals, 1):
        fmt = INT_FMT if col in {9, 10, 11, 12, 15, 16} else RATIO_FMT if col in {14, 17} else None
        put(ws_close, i, col, val, fmt=fmt)
autowidth(ws_close, [12, 12, 14, 14, 12, 12, 12, 12, 12, 14, 12, 14, 14, 12, 14, 16, 12, 42, 88])
wrap_all(ws_close)

# ---- Sheet1 关闭执行总览 ----
ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · {BATCH_LABEL} 商家经营权限关闭执行总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
summary_rows = [
    ("商家总量", (f"=COUNTA('关闭结论明细'!$A$4:$A$39)", len(merchants)), "个", "纳入2026-Q1清退执行权限关闭批次的商家"),
    ("关闭完成", (f"=COUNTIF('关闭结论明细'!$M$4:$M$39,\"关闭完成\")", outcome_counts["关闭完成"]), "个", "四环节关闭且无顺序违规、失败、回滚"),
    ("条件关闭", (f"=COUNTIF('关闭结论明细'!$M$4:$M$39,\"条件关闭\")", outcome_counts["条件关闭"]), "个", "四环节关闭但存在顺序违规补偿判例"),
    ("未完成关闭", (f"=COUNTIF('关闭结论明细'!$M$4:$M$39,\"未完成关闭\")", outcome_counts["未完成关闭"]), "个", "任一环节失败、阻断、回滚或状态不可证"),
    ("关闭计数闭合", ("=IF(B4=B5+B6+B7,\"闭合\",\"不闭合\")", "闭合"), "校验", "商家总量=关闭完成+条件关闭+未完成关闭"),
    ("商品下架关闭商家", (f"=COUNTIF('四环节执行明细'!$D$4:$D$39,\"已关闭\")", closed_step_counts["listing"]), "个", "商品下架状态为首次成功或重试成功"),
    ("店铺冻结关闭商家", (f"=COUNTIF('四环节执行明细'!$I$4:$I$39,\"已关闭\")", closed_step_counts["freeze"]), "个", "店铺冻结状态为首次成功或重试成功"),
    ("权限回收关闭商家", (f"=COUNTIF('四环节执行明细'!$M$4:$M$39,\"已关闭\")", closed_step_counts["permission"]), "个", "权限回收状态为首次成功或重试成功"),
    ("API密钥吊销关闭商家", (f"=COUNTIF('四环节执行明细'!$Q$4:$Q$39,\"已关闭\")", closed_step_counts["api"]), "个", "API吊销状态为首次成功或重试成功"),
    ("环节关闭实例合计", ("=SUM(B9:B12)", closed_step_instances), "个", "四环节关闭实例合计"),
    ("顺序违规商家", (f"=COUNTIF('顺序依赖复核'!$M$4:$M$39,\"存在违规\")", sequence_violation_merchants), "个", "任一依赖边下游提前启动"),
    ("顺序违规事件", (f"=SUM('顺序依赖复核'!$L$4:$L$39)", sequence_violation_events), "件", "三条依赖边逐条计数"),
    ("重试成功判例", (f"=COUNTIF('回滚与失败重试判例'!$D$4:$D$18,\"重试成功\")", retry_events), "件", "首次失败后自动重试成功"),
    ("失败未关闭判例", (f"=COUNTIF('回滚与失败重试判例'!$D$4:$D$18,\"失败未关闭\")", final_failure_events), "件", "重试次数耗尽"),
    ("回滚判例", (f"=COUNTIF('回滚与失败重试判例'!$D$4:$D$18,\"已回滚\")+COUNTIF('回滚与失败重试判例'!$D$4:$D$18,\"回滚失败\")", rollback_events), "件", "含已回滚与回滚失败"),
    ("阻断未执行事件", (f"=COUNTIF('四环节执行明细'!$C$4:$C$39,\"阻断未执行\")+COUNTIF('四环节执行明细'!$H$4:$H$39,\"阻断未执行\")+COUNTIF('四环节执行明细'!$L$4:$L$39,\"阻断未执行\")+COUNTIF('四环节执行明细'!$P$4:$P$39,\"阻断未执行\")", blocked_events), "件", "上游未关闭导致下游阻断"),
    ("在售商品下架率", (f"=SUM('四环节执行明细'!$F$4:$F$39)/SUM('四环节执行明细'!$E$4:$E$39)", float(unit_totals["listing"]["rate"])), "比例", "已核验下架商品数/应下架商品数"),
    ("店铺冻结完成率", (f"=B10/B4", pct_num(closed_step_counts["freeze"], len(merchants))), "比例", "店铺冻结关闭商家/商家总量"),
    ("权限账号回收率", (f"=SUM('四环节执行明细'!$O$4:$O$39)/SUM('四环节执行明细'!$N$4:$N$39)", float(unit_totals["permission"]["rate"])), "比例", "已核验回收账号/应回收账号"),
    ("API密钥吊销率", (f"=SUM('四环节执行明细'!$S$4:$S$39)/SUM('四环节执行明细'!$R$4:$R$39)", float(unit_totals["api"]["rate"])), "比例", "已核验吊销密钥/应吊销密钥"),
    ("对象关闭率", (f"=(SUM('四环节执行明细'!$F$4:$F$39)+SUM('四环节执行明细'!$K$4:$K$39)+SUM('四环节执行明细'!$O$4:$O$39)+SUM('四环节执行明细'!$S$4:$S$39))/(SUM('四环节执行明细'!$E$4:$E$39)+SUM('四环节执行明细'!$J$4:$J$39)+SUM('四环节执行明细'!$N$4:$N$39)+SUM('四环节执行明细'!$R$4:$R$39))", float(object_closure_rate)), "比例", "商品+店铺+账号+API密钥对象级关闭率"),
    ("关闭到位率", ("=(B5+B6)/B4", float(close_ready_rate)), "比例", "关闭完成+条件关闭，占商家总量"),
    ("未完成率", ("=B7/B4", pct_num(outcome_counts["未完成关闭"], len(merchants))), "比例", "未完成关闭/商家总量"),
    ("顺序违规率", ("=B14/B4", pct_num(sequence_violation_merchants, len(merchants))), "比例", "顺序违规商家/商家总量"),
]
for c, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
for ri, row in enumerate(summary_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = None
        if col == 2 and isinstance(val, tuple):
            if ri in {4, 5, 6, 7, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19}:
                fmt = INT_FMT
            elif ri in {20, 21, 22, 23, 24, 25, 26, 27}:
                fmt = RATIO_FMT
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws, [28, 18, 12, 86])
wrap_all(ws)

# ---- Sheet6 治理报告与后续动作 ----
report_rows = [
    ["批次结论", f"{BATCH_LABEL}清退执行权限关闭批次共{len(merchants)}个商家：关闭完成{outcome_counts['关闭完成']}个、条件关闭{outcome_counts['条件关闭']}个、未完成关闭{outcome_counts['未完成关闭']}个；关闭计数闭合。", "关闭结论明细"],
    ["四环节执行", f"商品下架关闭{closed_step_counts['listing']}个、店铺冻结关闭{closed_step_counts['freeze']}个、权限回收关闭{closed_step_counts['permission']}个、API密钥吊销关闭{closed_step_counts['api']}个；环节关闭实例合计{closed_step_instances}个。", "四环节执行明细"],
    ["顺序依赖", f"顺序违规商家{sequence_violation_merchants}个、违规事件{sequence_violation_events}件；全部发生在下游提前启动场景，已形成补偿复核工单。", "顺序依赖复核"],
    ["重试与失败", f"重试成功判例{retry_events}件、失败未关闭判例{final_failure_events}件、阻断未执行事件{blocked_events}件；失败对象不得绕过依赖直接执行下游。", "回滚与失败重试判例"],
    ["回滚判例", f"回滚事件{rollback_events}件，其中已回滚{rollback_completed}件、回滚失败{rollback_failed}件；回滚失败按状态不可证处理并升级。", "回滚与失败重试判例"],
    ["对象级关闭", f"应关闭对象{total_required_objects}个，已核验关闭{total_processed_objects}个，对象关闭率{object_closure_rate}；商品、店铺、账号和密钥均纳入分母。", "四环节执行明细"],
    ["立即动作", "5个未完成关闭商家继续阻断下游自动化；3件失败未关闭工单按重试耗尽路径重建关闭任务；2件回滚工单先完成状态取证再重关。", "关闭结论明细"],
    ["编排修复", "把下游开始时间必须不早于上游完成时间写入编排锁；对4个条件关闭商家完成顺序偏差复盘，禁止人工绕过阻断。", "关闭顺序依赖矩阵"],
    ["下月控制", "对旧定时任务与破窗密钥流程建立 reconciler 对照；每日复核回滚触发、回滚完成时限和API密钥重启用日志。", "重试与回滚规则"],
]
write_table(ws_rep, 1,
            ["审核主题", "结论与动作", "依据位置"], report_rows,
            widths=[20, 118, 34],
            title=f"{ENTITY} · {BATCH_LABEL} 商家经营权限关闭治理报告与后续动作",
            notes=[f"出具主体：{LEGAL_ENTITY} 平台治理组；复核基准日{REVIEW_DATE.isoformat()}。"])

deliverable_name = f"{ENTITY}_{BATCH_LABEL}商家经营权限关闭执行报告.xlsx"
deliverable_path = os.path.join(DEL, deliverable_name)
expected_cache = save_with_cache(wb, deliverable_path)
formula_errors = verify_formula_cache(deliverable_path, expected_cache)
assert not formula_errors, formula_errors[:5]
print(f"deliverable done: formulas={len(expected_cache)} cache_errors={len(formula_errors)}")

# ============================================================
# 十、禁用词扫描、附件公式误存扫描、stats.json
# ============================================================
BAD_TOKENS = ["朵" + "芽", "doo" + "ya", "乐购" + "优品"]


def scan_text_blob(text, label):
    hits = []
    lower = text.lower()
    for token in BAD_TOKENS:
        if token in lower:
            hits.append((label, token))
    return hits


def scan_xlsx(path):
    hits = []
    with zipfile.ZipFile(path, "r") as zf:
        for name in zf.namelist():
            if name.endswith((".xml", ".rels")):
                hits.extend(scan_text_blob(zf.read(name).decode("utf-8", "ignore"), f"{os.path.basename(path)}:{name}"))
    return hits


all_xlsx = sorted(os.path.join(ATT, f) for f in os.listdir(ATT) if f.endswith(".xlsx")) + [deliverable_path]
brand_hits = []
for p in all_xlsx:
    brand_hits.extend(scan_xlsx(p))
brand_hits.extend(scan_text_blob(open(__file__, encoding="utf-8").read(), "gen_data.py"))
assert not brand_hits, brand_hits[:5]

# 附件不允许出现被 openpyxl 误认为公式的中文说明；交付物公式数必须等于缓存注入数。
for p in all_xlsx[:-1]:
    wb_check = openpyxl.load_workbook(p, data_only=False, read_only=True)
    accidental = []
    for wsx in wb_check.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    accidental.append(f"{wsx.title}!{cell.coordinate}")
    assert not accidental, f"{p} 存在意外公式单元格: {accidental[:5]}"

assert sum(closure_type_counts.values()) == TOTAL_MERCHANTS
assert sum(category_counts.values()) == TOTAL_MERCHANTS

stats = dict(
    tid=TID,
    entity=ENTITY,
    legal_entity=LEGAL_ENTITY,
    batch=BATCH,
    review_date=REVIEW_DATE.isoformat(),
    scenario="清退执行权限关闭批次：商品下架/店铺冻结/权限回收/API密钥吊销",
    rules=dict(
        step_order=[STEP_LABEL[s] for s in STEP_ORDER],
        max_attempts=MAX_ATTEMPTS,
        rollback_sla_hours=ROLLBACK_SLA_HOURS,
        dependency_edges=[v[2] for v in EDGE_DEFS.values()],
        closed_states=[SUCCESS, RETRY_SUCCESS],
        not_closed_states=[FAILED, ROLLBACK_DONE, ROLLBACK_FAILED, BLOCKED],
    ),
    batch_scope=dict(
        total_merchants=len(merchants),
        closure_types=dict(closure_type_counts),
        categories=dict(category_counts),
        active_listings=sum(m["active_listings"] for m in merchants),
        stores=TOTAL_MERCHANTS,
        role_accounts=sum(m["role_accounts"] for m in merchants),
        api_keys=sum(m["api_keys"] for m in merchants),
        permission_objects=len(object_rows),
    ),
    outcomes=dict(
        counts=dict(outcome_counts),
        closure=sum(outcome_counts.values()) == len(merchants),
        close_ready_merchants=close_ready_merchants,
        close_ready_rate=float(close_ready_rate),
        rates={k: float(ratio6(v, len(merchants))) for k, v in outcome_counts.items()},
    ),
    step_execution=dict(
        closed_counts=closed_step_counts,
        closed_instances=closed_step_instances,
        not_closed_instances=not_closed_instances,
        total_instances=total_step_instances,
        state_counts={step: dict(state_counts[step]) for step in STEP_ORDER},
        unit_totals={step: dict(required=unit_totals[step]["required"],
                                processed=unit_totals[step]["processed"],
                                rate=float(unit_totals[step]["rate"])) for step in STEP_ORDER},
        total_required_objects=total_required_objects,
        total_processed_objects=total_processed_objects,
        object_closure_rate=float(object_closure_rate),
    ),
    sequence=dict(
        violation_merchants=sequence_violation_merchants,
        violation_events=sequence_violation_events,
        violation_rate=float(ratio6(sequence_violation_merchants, len(merchants))),
        edge_counts={EDGE_DEFS[k][2]: sum(1 for m in merchants if m["seq_edge_minutes"][k] > 0) for k in EDGE_DEFS},
        violation_cases=[dict(
            merchant_id=m["merchant_id"], edge=EDGE_DEFS[k][2], early_start_minutes=m["seq_edge_minutes"][k],
        ) for m in merchants for k in EDGE_DEFS if m["seq_edge_minutes"][k] > 0],
    ),
    incidents=dict(
        retry_success=retry_events,
        final_failure=final_failure_events,
        rollback_events=rollback_events,
        rollback_completed=rollback_completed,
        rollback_failed=rollback_failed,
        blocked_events=blocked_events,
        incident_rows=len(incident_rows),
        incident_type_counts=dict(incident_type_counts),
        ticket_rows=len(ticket_rows),
        retry_cases=[dict(merchant_id=r["merchant_id"], step=r["step"], attempts=r["attempts"], ticket_id=r["ticket_id"])
                     for r in incident_rows if r["incident_type"] == RETRY_SUCCESS],
        failure_cases=[dict(merchant_id=r["merchant_id"], step=r["step"], attempts=r["attempts"], error=r["trigger_or_error"], ticket_id=r["ticket_id"])
                       for r in incident_rows if r["incident_type"] == FAILED],
        rollback_cases=[dict(merchant_id=r["merchant_id"], step=r["step"], result=r["incident_type"], error=r["trigger_or_error"], ticket_id=r["ticket_id"])
                        for r in incident_rows if r["incident_type"] in {ROLLBACK_DONE, ROLLBACK_FAILED}],
    ),
    events=dict(
        total_rows=len(event_rows),
        event_type_counts=dict(event_type_counts),
    ),
    formula_verification=dict(
        formula_cells=len(expected_cache),
        cache_errors=len(formula_errors),
        zero_error=len(formula_errors) == 0,
    ),
    files=dict(
        attachments=sorted(os.path.basename(p) for p in all_xlsx[:-1]),
        deliverable=deliverable_name,
        attachment_count=len(all_xlsx) - 1,
        deliverable_count=1,
    ),
    merchants=[dict(
        merchant_id=m["merchant_id"], category=m["category"], closure_type=m["closure_type"],
        active_listings=m["active_listings"], role_accounts=m["role_accounts"], api_keys=m["api_keys"],
        step_states={step: m["step_times"][step]["state"] for step in STEP_ORDER},
        closed_steps=m["closed_steps"], sequence_events=m["seq_count"], outcome=m["outcome"],
        object_processed=sum(m["units"][step]["processed"] for step in STEP_ORDER),
        object_required=sum(m["units"][step]["required"] for step in STEP_ORDER),
    ) for m in merchants],
    assertions=dict(
        total_is_36=len(merchants) == TOTAL_MERCHANTS,
        outcome_closure=sum(outcome_counts.values()) == len(merchants),
        outcome_counts_match_plan=outcome_counts == {"关闭完成": 27, "条件关闭": 4, "未完成关闭": 5},
        step_instance_closure=closed_step_instances + not_closed_instances == total_step_instances,
        closed_step_counts_match=closed_step_counts == {"listing": 35, "freeze": 34, "permission": 33, "api": 31},
        retry_failure_rollback_cases_present=retry_events == 5 and final_failure_events == 3 and rollback_events == 2,
        rollback_split_present=rollback_completed == 1 and rollback_failed == 1,
        blocked_closure=blocked_events == 6,
        sequence_cases_present=sequence_violation_merchants == 4 and sequence_violation_events == 5,
        sequence_case_rows=sum(1 for m in merchants for k in EDGE_DEFS if m["seq_edge_minutes"][k] > 0) == sequence_violation_events,
        incident_count_closure=len(incident_rows) == retry_events + final_failure_events + rollback_events + sequence_violation_events,
        ticket_count_closure=len(ticket_rows) == len(incident_rows),
        object_unit_closure=all(unit_totals[step]["processed"] <= unit_totals[step]["required"] for step in STEP_ORDER),
        event_rows_positive=len(event_rows) > 0,
        attachment_count_is_5=len(all_xlsx) - 1 == 5,
        deliverable_count_is_1=True,
        formula_zero_error=len(formula_errors) == 0,
        banned_token_scan_clean=not brand_hits,
    ),
)
assert all(stats["assertions"].values())
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
print("stats.json written")
print("core:", json.dumps({
    "total": len(merchants), "outcomes": dict(outcome_counts), "closed_steps": closed_step_counts,
    "sequence_merchants": sequence_violation_merchants, "sequence_events": sequence_violation_events,
    "retry": retry_events, "failed": final_failure_events, "rollback": rollback_events,
    "blocked": blocked_events, "objects": {"required": total_required_objects, "processed": total_processed_objects},
    "event_rows": len(event_rows), "incident_rows": len(incident_rows),
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
