#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037446717411108 门店开业筹备工作流 > 验证门店系统链路（P2，meta_hit=false）
场景：棉朵BloomBaby 母婴快消连锁两家待开业门店（上海徐汇滨江店 2026-11-20 开业、
      上海静安寺店 2026-11-27 开业）开业前系统联调验证（2026-11-02~11-13），
      对 POS收银/库存同步/会员系统/支付通道 四链路共 48 条测试用例做功能正确性、
      数据一致性、异常恢复、性能时延、回退就绪五维判定，叠加异常注入事件证据与
      灰度回退演练，输出一致/轻微/重大/阻断分级、阻断判例、整改闭环复核SLA与
      开业风险敞口（万元）。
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

TID = "7709037446717411108"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
BATCH = "2026-11开业系统联调"
TEST_START = date(2026, 11, 2)
TEST_END = date(2026, 11, 13)
TRACK_DATE = date(2026, 11, 19)   # 联调整改复核跟踪截止（滨江店开业前一日）
OBSERVE_DAYS = 7                  # 开业后黄金观察期
EXEC_N = 200                      # 每用例标准执行轮数
ROLL_DRILLS = 20                  # 每用例回退演练次数
TOTAL_CASES = 48                  # 2店×4链路×6用例
GRADES = ["一致", "轻微", "重大", "阻断"]
GRADE_TO_SEVERITY = {"一致": 0, "轻微": 1, "重大": 2, "阻断": 3}
SEVERITY_TO_GRADE = {v: k for k, v in GRADE_TO_SEVERITY.items()}
DIMS = ["FUNC", "CONS", "RECOV", "PERF", "ROLL"]
DIM_NAMES = {"FUNC": "功能正确性", "CONS": "数据一致性", "RECOV": "异常恢复",
             "PERF": "性能时延", "ROLL": "回退就绪"}
# 综合等级→开业后7天黄金观察期预估故障损失率（保守估计）
FAILURE_RATE = {"一致": Decimal("0"), "轻微": Decimal("0.005"),
                "重大": Decimal("0.02"), "阻断": Decimal("0.08")}
CORRECTION_SLA = {"轻微": 7, "重大": 3, "阻断": 1}
REVIEW_SLA = {"轻微": 2, "重大": 1, "阻断": 1}

LINKS = ["POS收银链路", "库存同步链路", "会员系统链路", "支付通道链路"]
LINK_PARAMS = {
    "POS收银链路":   {"p95_ms": 600, "recover_sla_s": 30,
                    "faults": ["断网离线收银", "小票打印机断连", "挂单超时", "退单并发冲突", "班结数据延迟"]},
    "库存同步链路": {"p95_ms": 900, "recover_sla_s": 45,
                    "faults": ["库存同步延迟", "负库存并发扣减", "盘点差异回写", "效期批次同步失败", "调拨单同步丢失"]},
    "会员系统链路": {"p95_ms": 700, "recover_sla_s": 40,
                    "faults": ["会员积分延迟入账", "储值扣款超时", "优惠券核销并发", "等级权益不同步", "会员识别失败"]},
    "支付通道链路": {"p95_ms": 800, "recover_sla_s": 60,
                    "faults": ["支付回调丢失", "退款原路失败", "三方通道超时", "日终对账文件延迟", "支付重复回调"]},
}
STORES = [
    {"id": "ST-A", "name": f"{ENTITY}上海徐汇滨江店", "open_date": date(2026, 11, 20),
     "daily_wan": {"POS收银链路": Decimal("15.60"), "库存同步链路": Decimal("9.80"),
                   "会员系统链路": Decimal("7.20"), "支付通道链路": Decimal("17.40")}},
    {"id": "ST-B", "name": f"{ENTITY}上海静安寺店", "open_date": date(2026, 11, 27),
     "daily_wan": {"POS收银链路": Decimal("8.30"), "库存同步链路": Decimal("5.40"),
                   "会员系统链路": Decimal("4.10"), "支付通道链路": Decimal("9.60")}},
]
TEST_TYPES = ["功能验证", "功能验证", "异常注入", "功能验证", "异常注入", "回退演练"]
TEAMS = {"POS收银链路": "门店IT与收银组", "库存同步链路": "供应链系统组",
         "会员系统链路": "会员运营与CRM组", "支付通道链路": "支付与财务系统组"}
REVIEWERS = ["联调质检A", "联调质检B", "系统复核C", "开业复核D"]
# 每条链路6条用例的覆盖日均交易额权重（合计1.00）
COVER_WEIGHTS = [Decimal("0.16"), Decimal("0.15"), Decimal("0.18"),
                 Decimal("0.14"), Decimal("0.17"), Decimal("0.20")]
assert sum(COVER_WEIGHTS) == 1

# ============================================================
# 一、样式、公式缓存与通用写表工具（沿用参考包机制）
# ============================================================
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


def excel_serial(d):
    return (d - date(1899, 12, 30)).days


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
        elif isinstance(exp, (int, float)) and isinstance(cval, (datetime, date)):
            cdate = cval.date() if isinstance(cval, datetime) else cval
            if excel_serial(cdate) != exp:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != Excel serial {exp!r}")
        elif cval != exp:
            errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
    return errors

# ============================================================
# 二、48 条联调用例主数据与五维判定规则
# 用例布局：idx 1-24=ST-A、25-48=ST-B；每店 4 链路×6 用例；
# 每 (店,链路) 6 用例类型 = 功能验证×3 + 异常注入×2 + 回退演练×1。
# 五维判定（附件04 规则矩阵同口径）：
#   FUNC 功能正确性：失败率 0→一致 / ≤1%→轻微 / ≤5%→重大 / >5%→阻断
#   CONS 数据一致性：偏差笔数 0→一致 / ≤2→轻微 / ≤5→重大 / ≥6→阻断
#   RECOV 异常恢复：恢复耗时 ≤1×SLA→一致 / ≤2×→轻微 / ≤4×→重大 / >4×或未恢复→阻断
#   PERF 性能时延：P95 ≤阈值→一致 / ≤1.2×→轻微 / ≤1.5×→重大 / >1.5×→阻断
#   ROLL 回退就绪：通过率 100%→一致 / ≥90%→轻微 / ≥75%→重大 / <75%→阻断
# 综合等级=五维最高严重度；恰压线判例覆盖各维边界。
# ============================================================
SEV_PLAN = {
    # 阻断 5：每维至少一个阻断判例
    3: {"CONS": 3}, 12: {"RECOV": 3}, 21: {"PERF": 3}, 30: {"ROLL": 3}, 39: {"FUNC": 3, "CONS": 2},
    # 重大 10
    5: {"FUNC": 2}, 8: {"CONS": 2}, 10: {"RECOV": 2}, 14: {"PERF": 2}, 22: {"ROLL": 2},
    23: {"FUNC": 1, "CONS": 2}, 28: {"RECOV": 1, "PERF": 2}, 33: {"CONS": 2, "ROLL": 1},
    37: {"PERF": 2, "ROLL": 2}, 42: {"FUNC": 2, "RECOV": 1},
    # 轻微 13（含各维恰压线）
    1: {"FUNC": 1}, 2: {"CONS": 1}, 7: {"RECOV": 1}, 9: {"PERF": 1}, 11: {"CONS": 1, "ROLL": 1},
    16: {"FUNC": 1}, 18: {"RECOV": 1}, 24: {"ROLL": 1}, 26: {"CONS": 1}, 31: {"PERF": 1},
    35: {"FUNC": 1}, 40: {"RECOV": 1, "PERF": 1}, 44: {"CONS": 1},
}
assert len(SEV_PLAN) == 28


def grade_func(exec_n, succ_n):
    fail = exec_n - succ_n
    if fail == 0:
        return "一致"
    if fail * 100 <= exec_n:
        return "轻微"
    if fail * 100 <= exec_n * 5:
        return "重大"
    return "阻断"


def grade_cons(diff_n):
    if diff_n == 0:
        return "一致"
    if diff_n <= 2:
        return "轻微"
    if diff_n <= 5:
        return "重大"
    return "阻断"


def grade_recv(sla_s, rec_s):
    if rec_s is None:
        return "阻断"
    if rec_s <= sla_s:
        return "一致"
    if rec_s <= sla_s * 2:
        return "轻微"
    if rec_s <= sla_s * 4:
        return "重大"
    return "阻断"


def grade_perf(thr_ms, p95_ms):
    if p95_ms <= thr_ms:
        return "一致"
    if p95_ms * 5 <= thr_ms * 6:
        return "轻微"
    if p95_ms * 2 <= thr_ms * 3:
        return "重大"
    return "阻断"


def grade_roll(drills, passed):
    if passed == drills:
        return "一致"
    if passed * 10 >= drills * 9:
        return "轻微"
    if passed * 4 >= drills * 3:
        return "重大"
    return "阻断"


def func_fail_for(idx, sev):
    """FUNC 维度失败笔数（exec=200）。恰压线：idx1=1.0%轻微、idx5=5.0%重大、idx39=6.0%阻断。"""
    if sev == 0:
        return 0
    if sev == 1:
        return 2 if idx == 1 else 1
    if sev == 2:
        return 10 if idx == 5 else 6
    return 12


def cons_diff_for(idx, sev):
    """CONS 维度一致性偏差笔数。恰压线：idx2=2轻微、idx8=5重大、idx3=6阻断。"""
    if sev == 0:
        return 0
    if sev == 1:
        return 2 if idx == 2 else 1
    if sev == 2:
        return 5 if idx == 8 else (3 if idx == 23 else 4)
    return 6 if idx == 3 else 7


def recv_case_seconds(idx, sev, sla):
    """RECOV 维度用例级恢复耗时（=注入事件最大恢复耗时）。恰压线：idx18=2×SLA轻微、idx10=4×SLA重大、idx12=未恢复阻断。"""
    if sev == 0:
        return int(sla * (50 + (idx % 4) * 10) // 100)  # 0.5~0.8×SLA → 一致
    if sev == 1:
        if idx == 18:
            return sla * 2
        return int(sla * 3 // 2) if sla % 2 == 0 else sla + sla // 2  # ~1.5×SLA → 轻微
    if sev == 2:
        if idx == 10:
            return sla * 4
        return sla * 3
    return None  # idx12 未恢复 → 阻断


def perf_p95_for(idx, sev, thr):
    """PERF 维度 P95 响应 ms。恰压线：idx9=1.2×阈值轻微、idx14=1.5×阈值重大、idx21=1.6×阈值阻断。"""
    if sev == 0:
        return thr * (70 + (idx % 4) * 8) // 100  # 0.70~0.94×阈值 → 一致
    if sev == 1:
        if idx == 9:
            return thr * 6 // 5
        return thr + thr // 10  # ~1.1×阈值 → 轻微
    if sev == 2:
        if idx == 14:
            return thr * 3 // 2
        return thr * 7 // 5 if idx == 28 else thr * 13 // 10  # 1.4×/1.3× → 重大
    return thr * 8 // 5  # 1.6×阈值 → 阻断


def roll_pass_for(idx, sev):
    """ROLL 维度回退演练通过数（共20次）。恰压线：idx24=18次90%轻微、idx22=15次75%重大、idx30=14次70%阻断。"""
    if sev == 0:
        return ROLL_DRILLS
    if sev == 1:
        if idx == 24:
            return 18
        return 19
    if sev == 2:
        return 15 if idx == 22 else 16
    return 14


def case_layout(idx):
    """idx→(store, link, test_type, k)。k=该(店,链路)内第几条用例(0-5)。"""
    store = STORES[0] if idx <= 24 else STORES[1]
    p = (idx - 1) % 24
    link = LINKS[p % 4]
    k = p // 4
    return store, link, TEST_TYPES[k], k


items = []
for idx in range(1, TOTAL_CASES + 1):
    planned = SEV_PLAN.get(idx, {})
    store, link, test_type, k = case_layout(idx)
    lp = LINK_PARAMS[link]
    exec_n = EXEC_N
    fail_n = func_fail_for(idx, planned.get("FUNC", 0))
    succ_n = exec_n - fail_n
    diff_n = cons_diff_for(idx, planned.get("CONS", 0))
    rec_s = recv_case_seconds(idx, planned.get("RECOV", 0), lp["recover_sla_s"])
    p95_ms = perf_p95_for(idx, planned.get("PERF", 0), lp["p95_ms"])
    roll_pass = roll_pass_for(idx, planned.get("ROLL", 0))

    grades = {
        "FUNC": grade_func(exec_n, succ_n),
        "CONS": grade_cons(diff_n),
        "RECOV": grade_recv(lp["recover_sla_s"], rec_s),
        "PERF": grade_perf(lp["p95_ms"], p95_ms),
        "ROLL": grade_roll(ROLL_DRILLS, roll_pass),
    }
    for dim in DIMS:
        assert GRADE_TO_SEVERITY[grades[dim]] == planned.get(dim, 0), (idx, dim, grades[dim], planned.get(dim, 0))

    sev_scores = {d: GRADE_TO_SEVERITY[grades[d]] for d in DIMS}
    max_sev = max(sev_scores.values())
    overall_grade = SEVERITY_TO_GRADE[max_sev]
    deviation_count = sum(1 for v in sev_scores.values() if v > 0)
    blocking_dim_count = sum(1 for v in sev_scores.values() if v == 3)

    if overall_grade == "一致":
        remediation_action = "无需整改"
        correction_sla = 0
        review_sla = 0
    elif overall_grade == "轻微":
        remediation_action = "7日内修复复测"
        correction_sla = 7
        review_sla = 2
    elif overall_grade == "重大":
        remediation_action = "3日内修复并升级复测"
        correction_sla = 3
        review_sla = 1
    else:
        remediation_action = "1日内阻断上线处置并升级评审"
        correction_sla = 1
        review_sla = 1

    # 整改登记为输入事实：启动/完成/复测日期不由交付物结果反推（沿用参考口径）。
    if overall_grade == "一致":
        fix_start = None
        fix_done = None
        retest_done = None
    else:
        fix_start = date(2026, 11, 14) + timedelta(days=idx % 5)
        if idx in {2, 8, 18, 24}:
            fix_done = None
            retest_done = None
        else:
            if idx % 4 == 0:
                offset = correction_sla + 2
            elif idx % 3 == 0:
                offset = correction_sla
            else:
                offset = max(correction_sla - 1, 0)
            fix_done = fix_start + timedelta(days=offset)
            if idx in {5, 10, 15, 20, 25, 28, 30, 33, 37, 39, 42, 44}:
                retest_done = None
            else:
                retest_done = fix_done + timedelta(days=review_sla)

    if overall_grade == "一致":
        correction_status = "无需整改"
        review_due = "不适用"
        closure_status = "无需闭环"
        correction_due = None
    else:
        correction_due = fix_start + timedelta(days=correction_sla)
        if fix_done is None:
            correction_status = "整改逾期" if TRACK_DATE > correction_due else "整改中"
            review_due = "待整改"
            closure_status = correction_status
        else:
            correction_status = "整改逾期完成" if fix_done > correction_due else "整改完成"
            review_due_date = fix_done + timedelta(days=review_sla)
            review_due = review_due_date
            if retest_done is None:
                closure_status = "复核逾期" if TRACK_DATE > review_due_date else "待复核"
            else:
                closure_status = "闭环"

    coverage = q2(store["daily_wan"][link] * COVER_WEIGHTS[k])
    last_exec = TEST_START + timedelta(days=(idx * 2) % 12, hours=9 + (idx * 3) % 8,
                                       minutes=(idx * 17) % 60)
    confidence = q6(Decimal("0.930000") + Decimal((idx % 7) * 100) / Decimal("10000"))

    issue_parts = []
    if grades["FUNC"] != "一致":
        issue_parts.append(f"功能正确性{grades['FUNC']}:执行{exec_n}次失败{fail_n}次(失败率{D(fail_n)*100/D(exec_n):.2f}%)")
    if grades["CONS"] != "一致":
        issue_parts.append(f"数据一致性{grades['CONS']}:跨系统偏差{diff_n}笔")
    if grades["RECOV"] != "一致":
        rec_text = "未恢复" if rec_s is None else f"{rec_s}秒"
        issue_parts.append(f"异常恢复{grades['RECOV']}:恢复耗时{rec_text}/SLA{lp['recover_sla_s']}秒")
    if grades["PERF"] != "一致":
        issue_parts.append(f"性能时延{grades['PERF']}:P95={p95_ms}ms/阈值{lp['p95_ms']}ms({D(p95_ms)/D(lp['p95_ms']):.2f}倍)")
    if grades["ROLL"] != "一致":
        issue_parts.append(f"回退就绪{grades['ROLL']}:演练{roll_pass}/{ROLL_DRILLS}通过({D(roll_pass)*100/D(ROLL_DRILLS):.0f}%)")
    issue_summary = "；".join(issue_parts) if issue_parts else "五维联调指标均达标"

    items.append(dict(
        idx=idx, case_id=f"TC-{idx:03d}", store=store, link=link, test_type=test_type, k=k,
        team=TEAMS[link], reviewer=REVIEWERS[(idx - 1) % len(REVIEWERS)],
        last_exec=last_exec, coverage_wan=coverage,
        exec_n=exec_n, succ_n=succ_n, fail_n=fail_n,
        p95_thr_ms=lp["p95_ms"], p95_ms=p95_ms,
        recover_sla_s=lp["recover_sla_s"], recover_s=rec_s,
        diff_n=diff_n, roll_drills=ROLL_DRILLS, roll_pass=roll_pass,
        grades=grades, sev_scores=sev_scores, max_sev=max_sev,
        overall_grade=overall_grade, deviation_count=deviation_count,
        blocking_dim_count=blocking_dim_count,
        remediation_action=remediation_action, correction_sla=correction_sla, review_sla=review_sla,
        fix_start=fix_start, fix_done=fix_done, retest_done=retest_done,
        correction_due=correction_due, review_due=review_due,
        correction_status=correction_status, closure_status=closure_status,
        issue_summary=issue_summary, confidence=confidence,
    ))

assert len(items) == TOTAL_CASES

# ============================================================
# 三、异常注入事件登记（每用例2条；RECOV严重度≥2的用例3条）
# 事件级恢复耗时服从用例级口径：用例恢复耗时=其事件最大恢复耗时；
# 任一事件未恢复→用例恢复耗时=None→RECOV阻断。
# ============================================================
events = []
ev_seq = 1
for c in items:
    lp = LINK_PARAMS[c["link"]]
    sla = lp["recover_sla_s"]
    sev = c["sev_scores"]["RECOV"]
    n_events = 3 if sev >= 2 else 2
    rec_target = c["recover_s"]
    faults = lp["faults"]
    ev_recs = []
    for j in range(n_events):
        fault = faults[(c["idx"] + j * 2) % len(faults)]
        inj_dt = datetime.combine(TEST_START + timedelta(days=(c["idx"] + j) % 12),
                                  datetime.min.time()) + timedelta(hours=9 + (c["idx"] * 3 + j * 5) % 9,
                                                                  minutes=(c["idx"] * 17 + j * 13) % 60)
        dur_s = 60 + (c["idx"] * 11 + j * 7) % 240
        unrecovered = (sev == 3 and j == n_events - 1)
        if unrecovered:
            rec_val = None
        elif j == n_events - 1:
            # 末位事件承载用例级恢复耗时（sev0≤SLA / sev1-2>SLA 均取 rec_target）
            rec_val = rec_target if rec_target is not None else int(sla * 3 // 4)
        else:
            # 前序事件恢复更快：上限取 min(SLA, 用例恢复耗时)，保证不超过用例级最大值
            cap = sla if (rec_target is None or rec_target > sla) else rec_target
            rec_val = max(1, int(cap * (30 + ((c["idx"] + j) % 3) * 15) // 100))
        ev_recs.append(rec_val)
        numeric = [v for v in ev_recs if v is not None]
        over = rec_val is not None and rec_val > sla
        desc = (f"{fault}注入{dur_s}秒" if rec_val is None
                else f"{fault}注入{dur_s}秒，{rec_val}秒内恢复" if not over
                else f"{fault}注入{dur_s}秒，{rec_val}秒恢复超SLA{sla}秒")
        events.append(dict(
            event_id=f"IE-{ev_seq:04d}", case_id=c["case_id"], store=c["store"]["id"],
            store_name=c["store"]["name"], link=c["link"], fault=fault,
            inj_dt=inj_dt, dur_s=dur_s, sla_s=sla, rec_s=rec_val,
            over_sla=("是" if over else "否"), unrecovered=("是" if unrecovered else "否"),
            impact=desc, src=f"联调监控台账/{c['store']['id']}/{c['link']}/{c['case_id']}",
        ))
        ev_seq += 1

# 回算：用例级恢复耗时必须等于其事件最大恢复耗时；未恢复事件→用例recover=None
for c in items:
    evs = [e for e in events if e["case_id"] == c["case_id"]]
    assert evs, c["case_id"]
    if any(e["unrecovered"] == "是" for e in evs):
        assert c["recover_s"] is None, c["case_id"]
    else:
        assert max(e["rec_s"] for e in evs) == c["recover_s"], (c["case_id"], c["recover_s"],
                                                              [e["rec_s"] for e in evs])
    # 用例级超SLA/未恢复事件数与事件登记闭合（供交付物COUNTIFS复核）
    c["over_sla_events"] = sum(1 for e in evs if e["over_sla"] == "是")
    c["unrecovered_events"] = sum(1 for e in evs if e["unrecovered"] == "是")

# 事件总数与分布断言
overall_counts = Counter(c["overall_grade"] for c in items)
dim_counts = {d: Counter(c["grades"][d] for c in items) for d in DIMS}
assert len(items) == TOTAL_CASES
assert overall_counts == {"一致": 20, "轻微": 13, "重大": 10, "阻断": 5}, overall_counts
for d in DIMS:
    assert sum(dim_counts[d].values()) == TOTAL_CASES
assert len(events) == sum(3 if c["sev_scores"]["RECOV"] >= 2 else 2 for c in items)
assert sum(1 for e in events if e["unrecovered"] == "是") == 1  # idx12 唯一未恢复事件
cross_check = Counter(e["case_id"] for e in events)
assert all(v >= 2 for v in cross_check.values())
# ============================================================
# 四、附件01 开业联调批次总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "批次总账"
rows = []
for c in items:
    rows.append([
        c["case_id"], c["store"]["name"], c["store"]["id"], c["link"], c["test_type"], c["team"],
        c["last_exec"], c["store"]["open_date"], "待开业联调", c["coverage_wan"],
        f"联调执行记录/{c['store']['id']}/{c['link']}/{c['case_id']}",
    ])
write_table(ws, 1,
            ["用例编号", "门店", "门店编号", "链路", "测试类型", "责任组", "最近执行日", "门店开业日",
             "批次状态", "覆盖日均交易额万元", "证据位置"],
            rows,
            fmts={7: DATE_FMT, 8: DATE_FMT, 10: NUM2_FMT},
            widths=[12, 30, 10, 14, 12, 18, 12, 12, 12, 16, 44],
            title=f"{ENTITY} · 附件01 {BATCH}门店系统联调用例批次总账（48条）",
            notes=["口径：覆盖日均交易额为该用例验证范围对应的门店链路日均交易额估计（万元，已按用例权重分摊）；"
                   "开业日为该门店计划开业日；所有用例在联调测试窗口内执行，本附件只提供批次对象和经营基数，不给出判定结论。"])
ws2 = wb.create_sheet("门店链路矩阵")
mat_rows = []
for st in STORES:
    for link in LINKS:
        subset = [c for c in items if c["store"]["id"] == st["id"] and c["link"] == link]
        mat_rows.append([st["name"], st["id"], link, len(subset),
                         "、".join(sorted({c["test_type"] for c in subset})),
                         sum(c["coverage_wan"] for c in subset), st["open_date"]])
write_table(ws2, 1,
            ["门店", "门店编号", "链路", "用例数", "测试类型", "覆盖日均交易额合计万元", "门店开业日"],
            mat_rows,
            fmts={4: INT_FMT, 6: NUM2_FMT, 7: DATE_FMT}, widths=[30, 10, 14, 10, 30, 18, 12],
            title=f"{ENTITY} · 附件01 门店×链路联调矩阵（8组）")
ws3 = wb.create_sheet("批次节点")
node_rows = [
    ["联调启动", TEST_START, "门店IT", "两店四链路系统联调测试窗口开启"],
    ["测试执行冻结", TEST_END, "联调质检", "48条用例执行数据与异常注入事件冻结"],
    ["整改复核截止", TRACK_DATE, "开业复核", "整改闭环与复核SLA跟踪截止（滨江店开业前一日）"],
    ["徐汇滨江店开业", STORES[0]["open_date"], "门店运营", "首店计划开业，须通过联调放行"],
    ["静安寺店开业", STORES[1]["open_date"], "门店运营", "次店计划开业，整改窗口相对更宽裕"],
]
write_table(ws3, 1, ["节点", "日期", "责任角色", "说明"], node_rows,
            fmts={2: DATE_FMT}, widths=[20, 12, 14, 80],
            title=f"{ENTITY} · 附件01 联调批次节点")
wb.save(os.path.join(ATT, "附件01_开业联调批次总账.xlsx"))
print("att01 done")

# ============================================================
# 五、附件02 系统链路基准与验收阈值台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "链路基准"
link_rows = []
for link in LINKS:
    lp = LINK_PARAMS[link]
    link_rows.append([link, lp["p95_ms"], lp["recover_sla_s"], ROLL_DRILLS, EXEC_N,
                      "、".join(lp["faults"]),
                      "门店IT" if link == "POS收银链路" else TEAMS[link]])
write_table(ws, 1,
            ["链路", "P95响应阈值ms", "异常恢复SLA秒", "回退演练次数", "标准执行轮数", "注入故障类型", "责任组"],
            link_rows,
            fmts={2: INT_FMT, 3: INT_FMT, 4: INT_FMT, 5: INT_FMT}, widths=[16, 16, 16, 14, 14, 72, 20],
            title=f"{ENTITY} · 附件02 四链路联调基准与验收阈值",
            notes=["口径：P95阈值按链路交易关键路径设定；恢复SLA为异常注入后服务恢复时限；"
                   "回退演练每用例20次、标准执行每用例200轮。阈值为开业放行验收口径，判定规则见附件04。"])
ws2 = wb.create_sheet("门店经营基数")
store_rows = []
for st in STORES:
    total = sum(st["daily_wan"].values())
    store_rows.append([st["name"], st["id"], st["open_date"],
                       st["daily_wan"]["POS收银链路"], st["daily_wan"]["库存同步链路"],
                       st["daily_wan"]["会员系统链路"], st["daily_wan"]["支付通道链路"], total])
write_table(ws2, 1,
            ["门店", "门店编号", "开业日", "POS收银日覆盖万元", "库存同步日覆盖万元",
             "会员系统日覆盖万元", "支付通道日覆盖万元", "日覆盖交易额合计万元"],
            store_rows,
            fmts={3: DATE_FMT, 4: NUM2_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT},
            widths=[30, 10, 12, 18, 18, 18, 18, 20],
            title=f"{ENTITY} · 附件02 门店链路日覆盖交易额基数",
            notes=["口径：日覆盖交易额为该门店各链路验证范围对应的日均交易额估计（万元）；"
                   "各用例按附件01权重分摊，用于开业风险敞口测算，不代表门店实际营业额。"])
ws3 = wb.create_sheet("验收阈值总表")
accept_rows = [
    ["功能正确性", "失败率=失败次数/执行次数", "=0%一致；≤1%轻微；≤5%重大；>5%阻断", "失败1%为恰压线轻微、5%为恰压线重大"],
    ["数据一致性", "跨系统偏差笔数", "0笔一致；≤2笔轻微；≤5笔重大；≥6笔阻断", "偏差2笔恰压线轻微、5笔恰压线重大、6笔恰压线阻断"],
    ["异常恢复", "恢复耗时/恢复SLA", "≤1倍一致；≤2倍轻微；≤4倍重大；>4倍或未恢复阻断", "2倍恰压线轻微、4倍恰压线重大"],
    ["性能时延", "P95响应/链路阈值", "≤1倍一致；≤1.2倍轻微；≤1.5倍重大；>1.5倍阻断", "1.2倍恰压线轻微、1.5倍恰压线重大"],
    ["回退就绪", "回退演练通过率", "100%一致；≥90%轻微；≥75%重大；<75%阻断", "90%恰压线轻微、75%恰压线重大"],
]
write_table(ws3, 1, ["维度", "度量口径", "分级阈值", "恰压线说明"], accept_rows,
            widths=[14, 30, 60, 50],
            title=f"{ENTITY} · 附件02 五维验收阈值总表（与附件04一致）")
wb.save(os.path.join(ATT, "附件02_系统链路基准与验收阈值台账.xlsx"))
print("att02 done")

# ============================================================
# 六、附件03 用例执行与指标提取台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "结构化提取明细"
rows = []
for c in items:
    succ_rate = q6(D(c["succ_n"]) / D(c["exec_n"]))
    rows.append([
        c["case_id"], c["store"]["name"], c["link"], c["test_type"], c["team"],
        c["last_exec"], c["exec_n"], c["succ_n"], c["fail_n"], succ_rate,
        c["p95_ms"], c["p95_thr_ms"], c["diff_n"], c["recover_sla_s"],
        "未恢复" if c["recover_s"] is None else c["recover_s"],
        c["roll_drills"], c["roll_pass"], c["coverage_wan"], c["confidence"],
    ])
write_table(ws, 1,
            ["用例编号", "门店", "链路", "测试类型", "责任组", "最近执行日", "执行次数", "成功次数",
             "失败次数", "成功率", "P95响应ms", "P95阈值ms", "一致性偏差笔数", "恢复SLA秒",
             "恢复耗时秒", "回退演练次数", "回退通过数", "覆盖日均交易额万元", "提取置信度"],
            rows,
            fmts={6: DATE_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 10: RATIO6_FMT,
                  11: INT_FMT, 12: INT_FMT, 13: INT_FMT, 14: INT_FMT, 16: INT_FMT,
                  17: INT_FMT, 18: NUM2_FMT, 19: PCT6_FMT},
            widths=[12, 30, 14, 12, 18, 12, 10, 10, 10, 10, 12, 12, 14, 12, 12, 12, 12, 16, 12],
            title=f"{ENTITY} · 附件03 48条联调用例执行指标结构化提取台账",
            notes=["口径：成功率=成功次数/执行次数；恢复耗时为该用例注入事件最大恢复耗时，"
                   "未恢复用例记为文本‘未恢复’；覆盖日均交易额为用例级估计（万元）。"
                   "本表只提供实测指标事实，不含分级结论；判定规则见附件04。"])
ws2 = wb.create_sheet("用例场景摘录")
scene_rows = []
for c in items:
    faults = LINK_PARAMS[c["link"]]["faults"]
    scene = (f"{c['store']['name']}{c['link']}{c['test_type']}用例："
             f"覆盖{c['team']}职责范围，注入点含{'、'.join(faults[:3])}等；"
             f"验证断言覆盖收银/库存/会员/支付数据一致性、异常恢复时限、P95时延与回退演练通过率。")
    scene_rows.append([f"SC-{c['idx']:03d}", c["case_id"], c["store"]["name"], c["link"],
                       c["test_type"], scene, f"联调执行记录/{c['store']['id']}/{c['link']}/{c['case_id']}",
                       c["confidence"]])
write_table(ws2, 1,
            ["场景编号", "用例编号", "门店", "链路", "测试类型", "用例场景与验证断言摘录", "来源位置", "提取置信度"],
            scene_rows,
            fmts={8: PCT6_FMT}, widths=[12, 12, 30, 14, 12, 110, 44, 12],
            title=f"{ENTITY} · 附件03 用例场景与验证断言摘录")
ws3 = wb.create_sheet("提取质量控制")
qc_rows = [
    ["提取用例数", len(items), "条", "48条联调用例全部完成结构化提取"],
    ["场景摘录数", len(scene_rows), "条", "每条提取记录对应一条场景摘录"],
    ["平均提取置信度", q6(sum(c["confidence"] for c in items) / D(len(items))), "比例", "逐条双人复核后的平均置信度"],
    ["门店覆盖", "、".join(s["name"] for s in STORES), "—", "两家待开业门店全覆盖"],
    ["链路覆盖", "、".join(LINKS), "—", "四链路全覆盖，每链路每店6条用例"],
]
write_table(ws3, 1, ["指标", "数值", "单位", "说明"], qc_rows,
            widths=[16, 60, 10, 60], title=f"{ENTITY} · 附件03 提取质量控制")
ws3.cell(row=5, column=2).number_format = PCT6_FMT
wb.save(os.path.join(ATT, "附件03_用例执行指标提取台账.xlsx"))
print("att03 done")

# ============================================================
# 七、附件04 五维判定、阻断、整改SLA与敞口规则矩阵
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "五维判定规则"
rule_rows = [
    ["FUNC-00", "功能正确性", "一致", "失败率=0（执行200轮全部成功）", "无需整改"],
    ["FUNC-01", "功能正确性", "轻微", "失败率>0且≤1%；1%为恰压线轻微", "7日内修复复测"],
    ["FUNC-02", "功能正确性", "重大", "失败率>1%且≤5%；5%为恰压线重大", "3日内修复并升级复测"],
    ["FUNC-03", "功能正确性", "阻断", "失败率>5%（含执行中断、金额错误未拦截）", "1日内阻断上线处置并升级评审"],
    ["CONS-00", "数据一致性", "一致", "跨系统偏差0笔", "无需整改"],
    ["CONS-01", "数据一致性", "轻微", "偏差1至2笔；2笔为恰压线轻微", "7日内修复复测"],
    ["CONS-02", "数据一致性", "重大", "偏差3至5笔；5笔为恰压线重大", "3日内修复并升级复测"],
    ["CONS-03", "数据一致性", "阻断", "偏差≥6笔，或出现资损级金额/库存错误", "1日内阻断上线处置并升级评审"],
    ["RECOV-00", "异常恢复", "一致", "恢复耗时≤1倍恢复SLA", "无需整改"],
    ["RECOV-01", "异常恢复", "轻微", "恢复耗时>1倍且≤2倍SLA；2倍为恰压线轻微", "7日内修复复测"],
    ["RECOV-02", "异常恢复", "重大", "恢复耗时>2倍且≤4倍SLA；4倍为恰压线重大", "3日内修复并升级复测"],
    ["RECOV-03", "异常恢复", "阻断", "恢复耗时>4倍SLA或注入后未恢复", "1日内阻断上线处置并升级评审"],
    ["PERF-00", "性能时延", "一致", "P95响应≤链路阈值", "无需整改"],
    ["PERF-01", "性能时延", "轻微", "P95>阈值且≤1.2倍；1.2倍为恰压线轻微", "7日内修复复测"],
    ["PERF-02", "性能时延", "重大", "P95>1.2倍且≤1.5倍；1.5倍为恰压线重大", "3日内修复并升级复测"],
    ["PERF-03", "性能时延", "阻断", "P95>1.5倍阈值", "1日内阻断上线处置并升级评审"],
    ["ROLL-00", "回退就绪", "一致", "回退演练通过率=100%（20/20）", "无需整改"],
    ["ROLL-01", "回退就绪", "轻微", "通过率≥90%且<100%；90%为恰压线轻微", "7日内修复复测"],
    ["ROLL-02", "回退就绪", "重大", "通过率≥75%且<90%；75%为恰压线重大", "3日内修复并升级复测"],
    ["ROLL-03", "回退就绪", "阻断", "通过率<75%，或灰度回退预案不可执行", "1日内阻断上线处置并升级评审"],
]
write_table(ws, 1, ["规则编号", "判定维度", "等级", "分级口径", "整改动作"], rule_rows,
            widths=[10, 14, 10, 80, 30],
            title=f"{ENTITY} · 附件04 五维联调判定规则",
            notes=["口径：五个维度分别定级，综合等级取最高严重度；任一维度阻断即综合阻断，"
                   "开业放行以综合等级为准。"])
ws2 = wb.create_sheet("阻断判例矩阵")
block_rows = [
    ["BL-01", "跨系统数据严重不一致", "一致性偏差≥6笔，或资损级金额/库存错误", "开业即产生错误账务与库存损失", "阻断上线并逐单回放"],
    ["BL-02", "异常注入后未恢复", "恢复耗时>4倍SLA或服务未恢复", "故障场景下门店无法营业", "阻断上线并升级系统评审"],
    ["BL-03", "性能严重超标", "P95>1.5倍链路阈值", "收银/支付高峰期卡顿流失", "阻断上线并压测复测"],
    ["BL-04", "功能失败率过高", "失败率>5%", "交易成功率不达标影响开业口碑", "阻断上线并修复核心路径"],
    ["BL-05", "灰度回退不可用", "回退演练通过率<75%或预案缺失", "上线后无法快速回退止损", "阻断上线并补齐回退预案"],
]
write_table(ws2, 1, ["阻断编号", "阻断类型", "触发条件", "阻断原因", "处置路径"], block_rows,
            widths=[10, 22, 56, 40, 36], title=f"{ENTITY} · 附件04 阻断判例矩阵")
ws3 = wb.create_sheet("整改复核SLA")
sla_rows = [
    ["一致", 0, 0, "无需整改", "无需闭环"],
    ["轻微", 7, 2, "7日内修复复测", "复测通过后2日内复核"],
    ["重大", 3, 1, "3日内修复并升级复测", "复测通过后1日内复核"],
    ["阻断", 1, 1, "1日内阻断上线处置并升级评审", "处置后1日内复核"],
]
write_table(ws3, 1, ["综合等级", "整改SLA天数", "复核SLA天数", "整改动作", "复核要求"], sla_rows,
            fmts={2: INT_FMT, 3: INT_FMT}, widths=[12, 14, 14, 36, 40],
            title=f"{ENTITY} · 附件04 整改闭环与复核SLA矩阵")
ws4 = wb.create_sheet("敞口测算口径")
fin_rows = [
    ["覆盖日均交易额", "门店链路日覆盖交易额×用例权重", "万元，2位小数", "附件01/02基数，估计用例验证范围对应交易额"],
    ["故障损失率", "一致0；轻微0.5%；重大2%；阻断8%", "比例", "开业后7天黄金观察期预估故障损失率（保守估计）"],
    ["开业风险敞口", "覆盖日均交易额×故障损失率×7天观察期", "万元，2位小数", "仅对非一致用例计提，分项不得相互抵销"],
    ["敞口合计", "POS+库存+会员+支付四链路敞口合计", "万元，2位小数", "金额勾稽差应为0"],
    ["观察期口径", "开业日后连续7天", "天", "黄金观察期内的预估损失规模，不代表实际赔付"],
]
write_table(ws4, 1, ["测算项目", "计算口径", "单位与精度", "适用说明"], fin_rows,
            widths=[18, 60, 16, 60], title=f"{ENTITY} · 附件04 开业风险敞口测算口径")
wb.save(os.path.join(ATT, "附件04_五维判定阻断整改SLA规则矩阵.xlsx"))
print("att04 done")

# ============================================================
# 八、附件05 异常注入事件与回退演练台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "异常注入事件明细"
ev_rows = []
for e in events:
    ev_rows.append([
        e["event_id"], e["case_id"], e["store_name"], e["link"], e["fault"],
        e["inj_dt"], e["dur_s"], e["sla_s"],
        "未恢复" if e["rec_s"] is None else e["rec_s"],
        e["over_sla"], e["unrecovered"], e["impact"], e["src"],
    ])
write_table(ws, 1,
            ["事件编号", "用例编号", "门店", "链路", "注入故障", "注入时间", "注入时长秒",
             "恢复SLA秒", "恢复耗时秒", "是否超SLA", "是否未恢复", "影响描述", "证据位置"],
            ev_rows,
            fmts={6: DATETIME_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT},
            widths=[12, 12, 30, 14, 20, 18, 12, 12, 12, 10, 10, 60, 44],
            title=f"{ENTITY} · 附件05 异常注入事件明细（{len(events)}条）",
            notes=["口径：恢复耗时为注入后服务恢复时长；未恢复事件记为文本‘未恢复’；"
                   "是否超SLA按恢复耗时>恢复SLA判定，未恢复事件单列‘是否未恢复’。"
                   "本表只提供事件事实登记，不含用例级判定结论。"])
ws2 = wb.create_sheet("回退演练记录")
drill_rows = []
for c in items:
    drill_rows.append([
        c["case_id"], c["store"]["name"], c["link"], c["test_type"], c["team"],
        c["last_exec"], c["roll_drills"], c["roll_pass"], c["confidence"],
        f"灰度回退演练记录/{c['store']['id']}/{c['link']}/{c['case_id']}",
    ])
write_table(ws2, 1,
            ["用例编号", "门店", "链路", "测试类型", "责任组", "最近执行日", "回退演练次数",
             "演练通过数", "记录置信度", "记录位置"],
            drill_rows,
            fmts={6: DATE_FMT, 7: INT_FMT, 8: INT_FMT, 9: PCT6_FMT},
            widths=[12, 30, 14, 12, 18, 12, 14, 12, 12, 44],
            title=f"{ENTITY} · 附件05 灰度回退演练记录（48条用例×{ROLL_DRILLS}次）",
            notes=["口径：每条用例执行{ROLL_DRILLS}次灰度回退演练，演练通过数为事实登记；"
                   "演练通过判定为回退后核心链路P95恢复至阈值内且无新增一致性偏差。"
                   "通过率与分级判定见交付物，本表不含结论。"])
ws3 = wb.create_sheet("灰度回退预案")
plan_rows = [
    ["适用范围", "POS收银/库存同步/会员系统/支付通道四链路，徐汇滨江店与静安寺店开业上线", "开业复核D牵头", "联调批次全量"],
    ["触发条件", "综合等级≥重大，或任一维度判阻断，或上线后支付成功率<99.5%/P95>1.5×阈值/一致性偏差≥6笔", "系统复核C监控", "实时监控+人工评审"],
    ["灰度节奏", "10%门店流量观察2小时→50%观察4小时→100%全量；每档须回退演练通过", "门店IT执行", "每档留存监控截图"],
    ["回退阈值", "支付成功率<99.0%或P95持续>1.5×阈值120秒或库存差异>5笔，立即回退上一稳定版本", "支付与财务系统组", "阈值写入监控告警"],
    ["回退动作", "切回上一稳定版本→人工复核核心链路→通知门店IT与值班经理→补录异常交易", "门店IT+供应链系统组", "≤5分钟完成切换"],
    ["演练要求", "每链路每店回退演练20次，通过率≥90%方可放行；演练记录归档至联调质检", "联调质检A/B", "附件05回退演练记录"]
]
write_table(ws3, 1, ["预案要素", "内容", "责任角色", "执行要求"], plan_rows,
            widths=[14, 80, 20, 30], title=f"{ENTITY} · 附件05 灰度回退预案要点")
wb.save(os.path.join(ATT, "附件05_异常注入事件与回退演练台账.xlsx"))
print("att05 done")

# ============================================================
# 九、交付物：开业系统联调验证报告（7表，真实公式+OOXML缓存）
# ============================================================
wb = openpyxl.Workbook()

# ---- 表1 联调总览 ----
ws = wb.active
ws.title = "联调总览"
# 参数区（供跨表公式引用）
put(ws, 3, 1, "参数项", bold=True, fill=HDR_FILL)
put(ws, 3, 2, "数值", bold=True, fill=HDR_FILL)
put(ws, 4, 1, "联调批次")
put(ws, 4, 2, BATCH)
put(ws, 5, 1, "测试窗口")
put(ws, 5, 2, f"{TEST_START.isoformat()}~{TEST_END.isoformat()}")
put(ws, 6, 1, "整改复核跟踪截止日")
put(ws, 6, 2, TRACK_DATE, fmt=DATE_FMT)
put(ws, 7, 1, "开业观察期天数")
put(ws, 7, 2, OBSERVE_DAYS, fmt=INT_FMT)
put(ws, 8, 1, "每用例标准执行轮数")
put(ws, 8, 2, EXEC_N, fmt=INT_FMT)
put(ws, 9, 1, "每用例回退演练次数")
put(ws, 9, 2, ROLL_DRILLS, fmt=INT_FMT)
# KPI区
kr = 11
put(ws, kr, 1, "联调验证关键指标", bold=True)
put(ws, kr + 1, 1, "指标", bold=True, fill=HDR_FILL)
put(ws, kr + 1, 2, "数值", bold=True, fill=HDR_FILL)
put(ws, kr + 1, 3, "口径说明", bold=True, fill=HDR_FILL)
kpi_specs = [
    ("用例总数", "=COUNTA('五维判定明细'!$A$4:$A$51)", TOTAL_CASES, INT_FMT,
     "48条联调用例=2店×4链路×6用例"),
    ("综合等级-一致", '=COUNTIF(\'综合分级与整改\'!$E$4:$E$51,"一致")', overall_counts["一致"], INT_FMT,
     "五维最高严重度=一致"),
    ("综合等级-轻微", '=COUNTIF(\'综合分级与整改\'!$E$4:$E$51,"轻微")', overall_counts["轻微"], INT_FMT,
     "五维最高严重度=轻微"),
    ("综合等级-重大", '=COUNTIF(\'综合分级与整改\'!$E$4:$E$51,"重大")', overall_counts["重大"], INT_FMT,
     "五维最高严重度=重大"),
    ("综合等级-阻断", '=COUNTIF(\'综合分级与整改\'!$E$4:$E$51,"阻断")', overall_counts["阻断"], INT_FMT,
     "五维最高严重度=阻断"),
    ("异常注入事件总数", "=COUNTA('异常注入事件'!$A$4:$A$101)", len(events), INT_FMT,
     "每用例≥2条注入事件"),
    ("未恢复事件数", '=COUNTIF(\'异常注入事件\'!$K$4:$K$101,"是")',
     sum(1 for e in events if e["unrecovered"] == "是"), INT_FMT, "注入后未恢复故障数"),
    ("超SLA事件数", '=COUNTIF(\'异常注入事件\'!$J$4:$J$101,"是")',
     sum(1 for e in events if e["over_sla"] == "是"), INT_FMT, "恢复耗时>恢复SLA事件数"),
    ("覆盖日均交易额合计万元", "=SUM('综合分级与整改'!$T$4:$T$51)",
     float(q2(sum(c["coverage_wan"] for c in items))), NUM2_FMT,
     "48条用例覆盖日均交易额合计"),
    ("开业风险敞口合计万元", "=SUM('风险敞口测算'!$H$14:$H$25)",
     float(q2(sum(c["coverage_wan"] * FAILURE_RATE[c["overall_grade"]] * OBSERVE_DAYS for c in items))),
     NUM2_FMT, "覆盖交易额×故障损失率×7天观察期"),
]
for i, (name, formula, cached, fmt, note) in enumerate(kpi_specs):
    rr = kr + 2 + i
    put(ws, rr, 1, name)
    put(ws, rr, 2, (formula, cached), fmt=fmt)
    put(ws, rr, 3, note)
# 门店×链路综合等级矩阵
mr = kr + 2 + len(kpi_specs) + 2
put(ws, mr, 1, "门店×链路综合等级矩阵（取组内最高严重度）", bold=True)
mh = ["门店", "链路", "用例数", "一致", "轻微", "重大", "阻断", "综合等级"]
for c, h in enumerate(mh, 1):
    put(ws, mr + 1, c, h, bold=True, fill=HDR_FILL)
mi = 0
for st in STORES:
    for link in LINKS:
        rr = mr + 2 + mi
        grp = [c for c in items if c["store"]["id"] == st["id"] and c["link"] == link]
        cnt = Counter(c["overall_grade"] for c in grp)
        put(ws, rr, 1, st["name"])
        put(ws, rr, 2, link)
        put(ws, rr, 3, (f'=COUNTIFS(\'综合分级与整改\'!$B$4:$B$51,$A{rr},\'综合分级与整改\'!$C$4:$C$51,$B{rr})', len(grp)), fmt=INT_FMT)
        for j, g in enumerate(GRADES):
            put(ws, rr, 4 + j, (f'=COUNTIFS(\'综合分级与整改\'!$B$4:$B$51,$A{rr},\'综合分级与整改\'!$C$4:$C$51,$B{rr},\'综合分级与整改\'!$E$4:$E$51,"{g}")', cnt.get(g, 0)), fmt=INT_FMT)
        worst = SEVERITY_TO_GRADE[max(GRADE_TO_SEVERITY[g] for g in cnt)]
        # G=阻断数 F=重大数 E=轻微数 D=一致数；取组内最高严重度
        put(ws, rr, 8, (f'=IF(G{rr}>0,"阻断",IF(F{rr}>0,"重大",IF(E{rr}>0,"轻微","一致")))', worst))
        mi += 1
mr2 = mr + 2 + mi + 1
put(ws, mr2, 1, "放行结论", bold=True)
put(ws, mr2 + 1, 1, "徐汇滨江店（2026-11-20开业）")
bj_block = [c for c in items if c["store"]["id"] == "ST-A"]
bj_cnt = Counter(c["overall_grade"] for c in bj_block)
bj_worst = SEVERITY_TO_GRADE[max(GRADE_TO_SEVERITY[g] for g in bj_cnt)]
put(ws, mr2 + 1, 2, f"综合等级最高={bj_worst}；阻断{bj_cnt.get('阻断',0)}例/重大{bj_cnt.get('重大',0)}例须整改闭环后放行")
put(ws, mr2 + 2, 1, "静安寺店（2026-11-27开业）")
ja_block = [c for c in items if c["store"]["id"] == "ST-B"]
ja_cnt = Counter(c["overall_grade"] for c in ja_block)
ja_worst = SEVERITY_TO_GRADE[max(GRADE_TO_SEVERITY[g] for g in ja_cnt)]
put(ws, mr2 + 2, 2, f"综合等级最高={ja_worst}；阻断{ja_cnt.get('阻断',0)}例/重大{ja_cnt.get('重大',0)}例须整改闭环后放行")
wrap_all(ws)
wb_active_title = ws.title

# ---- 表2 五维判定明细 ----
ws = wb.create_sheet("五维判定明细")
det_headers = ["用例编号", "门店", "门店编号", "链路", "测试类型", "责任组", "最近执行日",
               "执行次数", "成功次数", "失败次数", "失败率", "P95响应ms", "P95阈值ms", "P95倍数",
               "一致性偏差笔数", "恢复SLA秒", "恢复耗时秒", "回退演练次数", "回退通过数", "回退通过率",
               "覆盖日均交易额万元", "FUNC判定", "CONS判定", "RECOV判定", "PERF判定", "ROLL判定",
               "综合等级", "偏差维度数", "阻断维度数", "问题摘要", "数据来源"]
det_rows = []
DET_DATA0 = 4  # write_table(start=1,title)→表头行3，数据自第4行
for i, c in enumerate(items):
    r = DET_DATA0 + i
    g = c["grades"]
    rec_cell = f"P{r}"
    det_rows.append([
        c["case_id"], c["store"]["name"], c["store"]["id"], c["link"], c["test_type"], c["team"],
        c["last_exec"], c["exec_n"], c["succ_n"], (f"=H{r}-I{r}", c["fail_n"]),
        (f"=J{r}/H{r}", pct6_ratio(c["fail_n"], c["exec_n"])),
        c["p95_ms"], c["p95_thr_ms"], (f"=L{r}/M{r}", q6(D(c["p95_ms"]) / D(c["p95_thr_ms"]))),
        c["diff_n"], c["recover_sla_s"],
        "未恢复" if c["recover_s"] is None else c["recover_s"],
        c["roll_drills"], c["roll_pass"], (f"=S{r}/R{r}", pct6_ratio(c["roll_pass"], c["roll_drills"])),
        c["coverage_wan"], g["FUNC"], g["CONS"], g["RECOV"], g["PERF"], g["ROLL"],
        c["overall_grade"],
        (f'=COUNTIF(V{r}:Z{r},"<>一致")', c["deviation_count"]),
        (f'=COUNTIF(V{r}:Z{r},"阻断")', c["blocking_dim_count"]),
        c["issue_summary"], f"联调执行记录/{c['store']['id']}/{c['link']}/{c['case_id']}",
    ])
det_fmts = {7: DATE_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT, 11: PCT6_FMT, 12: INT_FMT,
            13: INT_FMT, 14: RATIO6_FMT, 15: INT_FMT, 16: INT_FMT, 17: INT_FMT,
            18: INT_FMT, 19: INT_FMT, 20: PCT6_FMT, 21: NUM2_FMT, 28: INT_FMT, 29: INT_FMT}
write_table(ws, 1, det_headers, det_rows, fmts=det_fmts,
            widths=[12, 30, 10, 14, 12, 18, 12, 10, 10, 10, 10, 12, 12, 10, 14, 12, 12,
                    12, 10, 10, 18, 10, 10, 10, 10, 10, 10, 10, 12, 60, 44],
            title=f"{ENTITY} · 交付物 五维判定明细（{TOTAL_CASES}条）",
            notes=["口径：失败率=失败次数/执行次数；P95倍数=P95响应/链路阈值；"
                   "恢复倍数以‘未恢复’单列；回退通过率=通过数/演练次数；"
                   "五维判定为规则矩阵（附件04）判定输出，综合等级取五维最高严重度。"])
wrap_all(ws)

# ---- 表3 综合分级与整改 ----
ws = wb.create_sheet("综合分级与整改")
grd_headers = ["用例编号", "门店", "链路", "测试类型", "综合等级", "偏差维度数", "阻断维度数",
               "整改动作", "整改SLA天数", "复核SLA天数", "整改启动日", "整改完成日", "复测完成日",
               "整改截止日", "整改状态", "复核截止日", "闭环状态", "责任组", "复核人", "覆盖日均交易额万元",
               "问题摘要", "证据位置"]
grd_rows = []
GRD_DATA0 = 4
for i, c in enumerate(items):
    r = GRD_DATA0 + i
    det_r = DET_DATA0 + i
    grd_rows.append([
        c["case_id"], c["store"]["name"], c["link"], c["test_type"], c["overall_grade"],
        (f"='五维判定明细'!AB{det_r}", c["deviation_count"]),
        (f"='五维判定明细'!AC{det_r}", c["blocking_dim_count"]),
        c["remediation_action"], c["correction_sla"], c["review_sla"],
        c["fix_start"], c["fix_done"], c["retest_done"],
        (f'=IF(ISNUMBER(K{r}),K{r}+I{r},"—")',
         excel_serial(c["fix_start"] + timedelta(days=c["correction_sla"])) if c["fix_start"] else "—"),
        c["correction_status"],
        (f'=IF(ISNUMBER(L{r}),L{r}+J{r},"—")',
         excel_serial(c["fix_done"] + timedelta(days=c["review_sla"])) if c["fix_done"] else "—"),
        c["closure_status"], c["team"], c["reviewer"], c["coverage_wan"],
        c["issue_summary"], f"联调执行记录/{c['store']['id']}/{c['link']}/{c['case_id']}",
    ])
grd_fmts = {6: INT_FMT, 7: INT_FMT, 9: INT_FMT, 10: INT_FMT, 11: DATE_FMT, 12: DATE_FMT,
            13: DATE_FMT, 14: DATE_FMT, 16: DATE_FMT, 20: NUM2_FMT}
write_table(ws, 1, grd_headers, grd_rows, fmts=grd_fmts,
            widths=[12, 30, 14, 12, 10, 12, 12, 30, 12, 12, 12, 12, 12, 12, 12, 12, 12, 18, 12, 18, 60, 44],
            title=f"{ENTITY} · 交付物 综合分级与整改闭环（{TOTAL_CASES}条）",
            notes=["口径：综合等级=五维最高严重度；整改截止日=整改启动日+整改SLA天数；"
                   "复核截止日=整改完成日+复核SLA天数；整改/复核日期为登记事实，"
                   "状态按跟踪截止日{0}判定。".format(TRACK_DATE.isoformat())])
wrap_all(ws)

# ---- 表4 异常注入事件 ----
ws = wb.create_sheet("异常注入事件")
ev_headers = ["事件编号", "用例编号", "门店", "链路", "注入故障", "注入时间", "注入时长秒",
              "恢复SLA秒", "恢复耗时秒", "是否超SLA", "是否未恢复", "影响描述", "证据位置"]
ev_det_rows = []
EV_DATA0 = 4
EV_DATA1 = EV_DATA0 + len(events) - 1  # 101
for i, e in enumerate(events):
    r = EV_DATA0 + i
    rec_is_num = e["rec_s"] is not None
    over_cached = e["over_sla"]
    unrec_cached = e["unrecovered"]
    ev_det_rows.append([
        e["event_id"], e["case_id"], e["store_name"], e["link"], e["fault"],
        e["inj_dt"], e["dur_s"], e["sla_s"],
        e["rec_s"] if rec_is_num else "未恢复",
        (f'=IF(ISNUMBER(I{r}),IF(I{r}>H{r},"是","否"),"否")', over_cached),
        (f'=IF(ISNUMBER(I{r}),"否","是")', unrec_cached),
        e["impact"], e["src"],
    ])
ev_fmts = {6: DATETIME_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT}
write_table(ws, 1, ev_headers, ev_det_rows, fmts=ev_fmts,
            widths=[12, 12, 30, 14, 20, 18, 12, 12, 12, 10, 10, 60, 44],
            title=f"{ENTITY} · 交付物 异常注入事件核验（{len(events)}条）",
            notes=["口径：是否超SLA=恢复耗时>恢复SLA（未恢复事件记‘否’，由‘是否未恢复’单列）；"
                   "是否未恢复=恢复耗时为文本‘未恢复’。事件级明细与用例级判定可逐条回查。"])
# 事件汇总块
sr = EV_DATA1 + 3
put(ws, sr, 1, "事件核验汇总", bold=True)
sum_specs = [
    ("事件总数", f"=COUNTA($A${EV_DATA0}:$A${EV_DATA1})", len(events), INT_FMT),
    ("超SLA事件数", f'=COUNTIF($J${EV_DATA0}:$J${EV_DATA1},"是")',
     sum(1 for e in events if e["over_sla"] == "是"), INT_FMT),
    ("未恢复事件数", f'=COUNTIF($K${EV_DATA0}:$K${EV_DATA1},"是")',
     sum(1 for e in events if e["unrecovered"] == "是"), INT_FMT),
]
for i, (nm, f, cv, fmt) in enumerate(sum_specs):
    put(ws, sr + 1 + i, 1, nm)
    put(ws, sr + 1 + i, 2, (f, cv), fmt=fmt)
# 按链路超SLA分布
lr = sr + 1 + len(sum_specs) + 1
put(ws, lr, 1, "链路", bold=True, fill=HDR_FILL)
put(ws, lr, 2, "超SLA事件数", bold=True, fill=HDR_FILL)
put(ws, lr, 3, "未恢复事件数", bold=True, fill=HDR_FILL)
for i, link in enumerate(LINKS):
    rr = lr + 1 + i
    put(ws, rr, 1, link)
    put(ws, rr, 2, (f'=COUNTIFS($D${EV_DATA0}:$D${EV_DATA1},$A{rr},$J${EV_DATA0}:$J${EV_DATA1},"是")',
                    sum(1 for e in events if e["link"] == link and e["over_sla"] == "是")), fmt=INT_FMT)
    put(ws, rr, 3, (f'=COUNTIFS($D${EV_DATA0}:$D${EV_DATA1},$A{rr},$K${EV_DATA0}:$K${EV_DATA1},"是")',
                    sum(1 for e in events if e["link"] == link and e["unrecovered"] == "是")), fmt=INT_FMT)
wrap_all(ws)

# ---- 表5 回退演练与灰度预案 ----
ws = wb.create_sheet("回退演练与灰度预案")
rr0 = 1
put(ws, rr0, 1, f"{ENTITY} · 交付物 灰度回退预案与演练核验", bold=True)
plan_lines = [
    "触发条件：综合等级≥重大，或任一维度判阻断，或上线后支付成功率<99.5%/P95>1.5×链路阈值/一致性偏差≥6笔。",
    "灰度节奏：10%门店流量观察2小时→50%观察4小时→100%全量；每档须回退演练通过。",
    "回退阈值：支付成功率<99.0%或P95持续>1.5×阈值120秒或库存差异>5笔，立即回退上一稳定版本。",
    "回退动作：切回上一稳定版本→人工复核核心链路→通知门店IT与值班经理→补录异常交易，≤5分钟完成切换。",
    "演练要求：每链路每店回退演练20次，通过率≥90%方可放行；演练记录归档联调质检。",
]
for i, t in enumerate(plan_lines):
    put(ws, rr0 + 2 + i, 1, t)
drill_hdr_r = rr0 + 2 + len(plan_lines) + 2
put(ws, drill_hdr_r, 1, "回退演练明细（48条用例）", bold=True)
dh = ["用例编号", "门店", "链路", "测试类型", "演练次数", "通过数", "通过率", "ROLL判定", "综合等级", "证据位置"]
for c, h in enumerate(dh, 1):
    put(ws, drill_hdr_r + 1, c, h, bold=True, fill=HDR_FILL)
drill_data0 = drill_hdr_r + 2
for i, c in enumerate(items):
    r = drill_data0 + i
    put(ws, r, 1, c["case_id"])
    put(ws, r, 2, c["store"]["name"])
    put(ws, r, 3, c["link"])
    put(ws, r, 4, c["test_type"])
    put(ws, r, 5, c["roll_drills"], fmt=INT_FMT)
    put(ws, r, 6, c["roll_pass"], fmt=INT_FMT)
    put(ws, r, 7, (f"=F{r}/E{r}", pct6_ratio(c["roll_pass"], c["roll_drills"])), fmt=PCT6_FMT)
    put(ws, r, 8, c["grades"]["ROLL"])
    put(ws, r, 9, c["overall_grade"])
    put(ws, r, 10, f"灰度回退演练记录/{c['store']['id']}/{c['link']}/{c['case_id']}")
# 演练汇总
dsum_r = drill_data0 + len(items) + 2
put(ws, dsum_r, 1, "演练汇总", bold=True)
put(ws, dsum_r + 1, 1, "指标", bold=True, fill=HDR_FILL)
put(ws, dsum_r + 1, 2, "数值", bold=True, fill=HDR_FILL)
dsum_specs = [
    ("演练总次数", f"=SUM(E{drill_data0}:E{drill_data0 + len(items) - 1})", len(items) * ROLL_DRILLS, INT_FMT),
    ("演练通过总数", f"=SUM(F{drill_data0}:F{drill_data0 + len(items) - 1})",
     sum(c["roll_pass"] for c in items), INT_FMT),
    ("整体通过率", f"=B{dsum_r + 3}/B{dsum_r + 2}",
     pct6_ratio(sum(c["roll_pass"] for c in items), len(items) * ROLL_DRILLS), PCT6_FMT),
    ("通过率<90%用例数", f'=COUNTIF(G{drill_data0}:G{drill_data0 + len(items) - 1},"<0.9")',
     sum(1 for c in items if c["roll_pass"] * 10 < ROLL_DRILLS * 9), INT_FMT),
    ("通过率<75%用例数", f'=COUNTIF(G{drill_data0}:G{drill_data0 + len(items) - 1},"<0.75")',
     sum(1 for c in items if c["roll_pass"] * 4 < ROLL_DRILLS * 3), INT_FMT),
]
for i, (nm, f, cv, fmt) in enumerate(dsum_specs):
    put(ws, dsum_r + 2 + i, 1, nm)
    put(ws, dsum_r + 2 + i, 2, (f, cv), fmt=fmt)
wrap_all(ws)

# ---- 表6 风险敞口测算 ----
ws = wb.create_sheet("风险敞口测算")
put(ws, 1, 1, f"{ENTITY} · 交付物 开业风险敞口测算", bold=True)
put(ws, 3, 1, "开业观察期天数（天）")
put(ws, 3, 2, OBSERVE_DAYS, fmt=INT_FMT)
put(ws, 5, 1, "综合等级", bold=True, fill=HDR_FILL)
put(ws, 5, 2, "故障损失率", bold=True, fill=HDR_FILL)
for i, g in enumerate(GRADES):
    put(ws, 6 + i, 1, g)
    put(ws, 6 + i, 2, fnum(FAILURE_RATE[g]), fmt=RATIO6_FMT)
# 用例级敞口表（缓存值按 Excel 语义：H=E×G、I=H×观察期，聚合=明细缓存值求和）
for c in items:
    c["expo_cov_f"] = float(c["coverage_wan"])
    c["expo_rate_f"] = float(FAILURE_RATE[c["overall_grade"]])
    c["expo_h"] = c["expo_cov_f"] * c["expo_rate_f"]
    c["expo_i"] = c["expo_h"] * OBSERVE_DAYS
EH = ["用例编号", "门店", "门店编号", "链路", "覆盖日均交易额万元", "综合等级", "故障损失率",
      "单日敞口万元", "观察期敞口万元"]
ep = 12  # 表头行
for c, h in enumerate(EH, 1):
    put(ws, ep, c, h, bold=True, fill=HDR_FILL)
ed0 = ep + 1  # 13
for i, c in enumerate(items):
    r = ed0 + i
    put(ws, r, 1, c["case_id"])
    put(ws, r, 2, c["store"]["name"])
    put(ws, r, 3, c["store"]["id"])
    put(ws, r, 4, c["link"])
    put(ws, r, 5, c["expo_cov_f"], fmt=NUM2_FMT)
    put(ws, r, 6, c["overall_grade"])
    put(ws, r, 7, (f"=VLOOKUP(F{r},$A$6:$B$9,2,FALSE)", c["expo_rate_f"]), fmt=RATIO6_FMT)
    put(ws, r, 8, (f"=E{r}*G{r}", c["expo_h"]), fmt=NUM2_FMT)
    put(ws, r, 9, (f"=H{r}*$B$3", c["expo_i"]), fmt=NUM2_FMT)
ed1 = ed0 + len(items) - 1  # 60
# 门店×链路敞口汇总
ag = ed1 + 3
put(ws, ag, 1, "门店×链路敞口汇总", bold=True)
ah = ["门店", "链路", "覆盖日均交易额合计万元", "敞口合计万元", "非一致用例数", "轻微敞口万元", "重大敞口万元", "阻断敞口万元"]
for c, h in enumerate(ah, 1):
    put(ws, ag + 1, c, h, bold=True, fill=HDR_FILL)
ag0 = ag + 2  # 65
for i, (st, link) in enumerate([(s, l) for s in STORES for l in LINKS]):
    rr = ag0 + i
    grp = [c for c in items if c["store"]["id"] == st["id"] and c["link"] == link]
    cov_sum = float(sum(c["expo_cov_f"] for c in grp))
    expo_sum = float(sum(c["expo_i"] for c in grp))
    nonstd = sum(1 for c in grp if c["overall_grade"] != "一致")
    put(ws, rr, 1, st["name"])
    put(ws, rr, 2, link)
    put(ws, rr, 3, (f"=SUMIFS($E${ed0}:$E${ed1},$B${ed0}:$B${ed1},$A{rr},$D${ed0}:$D${ed1},$B{rr})", cov_sum), fmt=NUM2_FMT)
    put(ws, rr, 4, (f"=SUMIFS($I${ed0}:$I${ed1},$B${ed0}:$B${ed1},$A{rr},$D${ed0}:$D${ed1},$B{rr})", expo_sum), fmt=NUM2_FMT)
    put(ws, rr, 5, (f'=COUNTIFS($B${ed0}:$B${ed1},$A{rr},$D${ed0}:$D${ed1},$B{rr},$F${ed0}:$F${ed1},"<>一致")', nonstd), fmt=INT_FMT)
    for j, g in enumerate(["轻微", "重大", "阻断"]):
        sub = float(sum(c["expo_i"] for c in grp if c["overall_grade"] == g))
        put(ws, rr, 6 + j, (f'=SUMIFS($I${ed0}:$I${ed1},$B${ed0}:$B${ed1},$A{rr},$D${ed0}:$D${ed1},$B{rr},$F${ed0}:$F${ed1},"{g}")', sub), fmt=NUM2_FMT)
ag1 = ag0 + 8  # 73
# 按门店汇总 + 合计 + 勾稽差
tt = ag1 + 1
put(ws, tt, 1, "敞口合计与勾稽", bold=True)
put(ws, tt + 1, 1, "门店", bold=True, fill=HDR_FILL)
put(ws, tt + 1, 2, "敞口合计万元", bold=True, fill=HDR_FILL)
put(ws, tt + 1, 3, "覆盖日均交易额合计万元", bold=True, fill=HDR_FILL)
store_expo = {st["id"]: float(sum(c["expo_i"] for c in items if c["store"]["id"] == st["id"])) for st in STORES}
store_cov = {st["id"]: float(sum(c["expo_cov_f"] for c in items if c["store"]["id"] == st["id"])) for st in STORES}
for i, st in enumerate(STORES):
    rr = tt + 2 + i
    put(ws, rr, 1, st["name"])
    put(ws, rr, 2, (f'=SUMIFS($I${ed0}:$I${ed1},$B${ed0}:$B${ed1},$A{rr})', store_expo[st["id"]]), fmt=NUM2_FMT)
    put(ws, rr, 3, (f'=SUMIFS($E${ed0}:$E${ed1},$B${ed0}:$B${ed1},$A{rr})', store_cov[st["id"]]), fmt=NUM2_FMT)
tt2 = tt + 2 + len(STORES)  # 合计行
b78 = store_expo[STORES[0]["id"]] + store_expo[STORES[1]["id"]]
group_expo_sum = 0.0
for i2, (st2, link2) in enumerate([(s, l) for s in STORES for l in LINKS]):
    grp2 = [c for c in items if c["store"]["id"] == st2["id"] and c["link"] == link2]
    group_expo_sum += float(sum(c["expo_i"] for c in grp2))
b79 = b78 - group_expo_sum
put(ws, tt2, 1, "敞口合计", bold=True)
put(ws, tt2, 2, (f"=SUM(B{tt + 2}:B{tt2 - 1})", b78), fmt=NUM2_FMT)
put(ws, tt2, 3, (f"=SUM(C{tt + 2}:C{tt2 - 1})",
                 store_cov[STORES[0]["id"]] + store_cov[STORES[1]["id"]]), fmt=NUM2_FMT)
tt3 = tt2 + 1
put(ws, tt3, 1, "勾稽差（合计-分项和）", bold=True)
put(ws, tt3, 2, (f"=B{tt2}-SUM(B{ag0}:B{ag1 - 1})", b79), fmt=NUM2_FMT)
put(ws, tt3 + 1, 1, "口径：敞口=覆盖日均交易额×综合等级故障损失率×7天观察期；一致等级损失率=0；"
                    "分项不得相互抵销，敞口合计与门店×链路分项勾稽差应为0。", )
ws.cell(row=tt3 + 1, column=1).font = NOTE_FONT
wrap_all(ws)
EXPO_TOTAL_CELL = f"'风险敞口测算'!$B${tt2}"

# ---- 表7 整改闭环跟踪 ----
ws = wb.create_sheet("整改闭环跟踪")
put(ws, 1, 1, f"{ENTITY} · 交付物 整改闭环与复核SLA跟踪（非一致用例{sum(1 for c in items if c['overall_grade'] != '一致')}条）", bold=True)
th = ["用例编号", "门店", "链路", "综合等级", "涉及维度", "问题摘要", "整改动作",
      "整改SLA天数", "复核SLA天数", "整改启动日", "整改截止日", "整改完成日", "复测完成日",
      "复核截止日", "整改状态", "闭环状态", "整改逾期天数", "复核逾期天数", "责任组", "复核人"]
for c, h in enumerate(th, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
nonstd = [c for c in items if c["overall_grade"] != "一致"]
TD = excel_serial(TRACK_DATE)
td0 = 4
od_pairs = []
for i, c in enumerate(nonstd):
    r = td0 + i
    dims_hit = [DIM_NAMES[d] for d in DIMS if c["grades"][d] != "一致"]
    put(ws, r, 1, c["case_id"])
    put(ws, r, 2, c["store"]["name"])
    put(ws, r, 3, c["link"])
    put(ws, r, 4, c["overall_grade"])
    put(ws, r, 5, "、".join(dims_hit))
    put(ws, r, 6, c["issue_summary"])
    put(ws, r, 7, c["remediation_action"])
    put(ws, r, 8, c["correction_sla"], fmt=INT_FMT)
    put(ws, r, 9, c["review_sla"], fmt=INT_FMT)
    put(ws, r, 10, c["fix_start"], fmt=DATE_FMT)
    put(ws, r, 11, (f"=J{r}+H{r}",
                    excel_serial(c["fix_start"] + timedelta(days=c["correction_sla"]))), fmt=DATE_FMT)
    put(ws, r, 12, c["fix_done"], fmt=DATE_FMT)
    put(ws, r, 13, c["retest_done"], fmt=DATE_FMT)
    put(ws, r, 14, (f'=IF(ISNUMBER(L{r}),L{r}+I{r},"—")',
                    excel_serial(c["fix_done"] + timedelta(days=c["review_sla"])) if c["fix_done"] else "—"), fmt=DATE_FMT)
    put(ws, r, 15, c["correction_status"])
    put(ws, r, 16, c["closure_status"])
    overdue_fix = 0
    if c["fix_done"] is not None:
        overdue_fix = max(0, (c["fix_done"] - (c["fix_start"] + timedelta(days=c["correction_sla"]))).days)
    else:
        due = c["fix_start"] + timedelta(days=c["correction_sla"])
        overdue_fix = max(0, (TRACK_DATE - due).days)
    put(ws, r, 17, (f"=MAX(0,IF(ISNUMBER(L{r}),L{r},{TD})-K{r})", overdue_fix), fmt=INT_FMT)
    overdue_rev = 0
    if c["fix_done"] is not None:
        rev_due = c["fix_done"] + timedelta(days=c["review_sla"])
        base = c["retest_done"] if c["retest_done"] is not None else TRACK_DATE
        overdue_rev = max(0, (base - rev_due).days)
    else:
        overdue_rev = 0  # 未完成整改时复核截止日为“—”，不计复核逾期
    put(ws, r, 18, (f'=IF(ISNUMBER(N{r}),MAX(0,IF(ISNUMBER(M{r}),M{r},{TD})-N{r}),0)', overdue_rev), fmt=INT_FMT)
    put(ws, r, 19, c["team"])
    put(ws, r, 20, c["reviewer"])
    od_pairs.append((overdue_fix, overdue_rev))
td1 = td0 + len(nonstd) - 1  # 31
# 汇总块
ts = td1 + 3
put(ws, ts, 1, "闭环状态分布", bold=True)
closure_vals = ["闭环", "待复核", "复核逾期", "整改中", "整改逾期"]
put(ws, ts + 1, 1, "闭环状态", bold=True, fill=HDR_FILL)
put(ws, ts + 1, 2, "用例数", bold=True, fill=HDR_FILL)
for i, st_name in enumerate(closure_vals):
    cnt = sum(1 for c in nonstd if c["closure_status"] == st_name)
    put(ws, ts + 2 + i, 1, st_name)
    put(ws, ts + 2 + i, 2, (f'=COUNTIF($P${td0}:$P${td1},$A{ts + 2 + i})', cnt), fmt=INT_FMT)
put(ws, ts + 2 + len(closure_vals), 1, "非一致用例合计", bold=True)
put(ws, ts + 2 + len(closure_vals), 2,
    (f"=COUNTA($A${td0}:$A${td1})", len(nonstd)), fmt=INT_FMT)
put(ws, ts + 4 + len(closure_vals), 1, "整改逾期用例数（逾期天数>0）", bold=True)
put(ws, ts + 4 + len(closure_vals), 2,
    (f'=COUNTIF($Q${td0}:$Q${td1},">0")', sum(1 for ovf, _ in od_pairs if ovf > 0)), fmt=INT_FMT)
put(ws, ts + 5 + len(closure_vals), 1, "复核逾期用例数（逾期天数>0）", bold=True)
put(ws, ts + 5 + len(closure_vals), 2,
    (f'=COUNTIF($R${td0}:$R${td1},">0")', sum(1 for _, ovr in od_pairs if ovr > 0)), fmt=INT_FMT)
put(ws, ts + 6 + len(closure_vals), 1, "已闭环用例数", bold=True)
put(ws, ts + 6 + len(closure_vals), 2,
    (f'=COUNTIF($P${td0}:$P${td1},"闭环")', sum(1 for c in nonstd if c["closure_status"] == "闭环")), fmt=INT_FMT)
wrap_all(ws)

# 修正总览表两处聚合缓存为“明细缓存值求和”语义（与 Excel 重算一致）
ov = wb["联调总览"]
ov_hit = {"覆盖日均交易额合计万元": False, "开业风险敞口合计万元": False}
for row in ov.iter_rows(min_col=1, max_col=1):
    nm = row[0].value
    if nm in ov_hit:
        rr = row[0].row
        if nm == "覆盖日均交易额合计万元":
            ov_hit[nm] = True  # 公式 =SUM('综合分级与整改'!$T$4:$T$51) 已正确，仅校正缓存
            FORMULA_CACHE[("联调总览", f"B{rr}")] = float(
                sum(float(c["coverage_wan"]) for c in items))
        else:
            ov.cell(row=rr, column=2).value = f"=SUM('风险敞口测算'!$I${ed0}:$I${ed1})"
            FORMULA_CACHE[("联调总览", f"B{rr}")] = float(sum(c["expo_i"] for c in items))
            ov_hit[nm] = True
assert all(ov_hit.values()), ov_hit

# ============================================================
# 十、保存交付物 + 公式缓存回读校验 + 语义复算
# ============================================================
DEL_PATH = os.path.join(DEL, "棉朵BloomBaby_2026-11开业系统联调验证报告.xlsx")
expected_cache = save_with_cache(wb, DEL_PATH)
cache_errors = verify_formula_cache(DEL_PATH, expected_cache)
assert not cache_errors, cache_errors[:10]


def verify_semantics(path):
    """语义复算：从缓存值重算关键聚合，与生成侧期望值比对。"""
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=True)
    errs = []
    # 1) 综合等级分布
    cnt = Counter()
    for r in range(4, 4 + TOTAL_CASES):
        cnt[wbv["综合分级与整改"][f"E{r}"].value] += 1
    if dict(cnt) != {k: v for k, v in overall_counts.items()}:
        errs.append(f"综合等级分布不符: {dict(cnt)} vs {overall_counts}")
    # 2) 覆盖与敞口合计
    cov_sum = sum(float(wbv["综合分级与整改"][f"T{r}"].value or 0) for r in range(4, 4 + TOTAL_CASES))
    kpi_cov = None
    for row in wbv["联调总览"].iter_rows(min_col=1, max_col=2):
        if row[0].value == "覆盖日均交易额合计万元":
            kpi_cov = float(row[1].value)
    if kpi_cov is None or abs(kpi_cov - cov_sum) > 0.02:
        errs.append(f"覆盖合计不符: kpi={kpi_cov} sum={cov_sum}")
    expo_sum = sum(float(wbv["风险敞口测算"][f"I{r}"].value or 0) for r in range(ed0, ed1 + 1))
    recon = float(q2(sum(D(c["coverage_wan"]) * FAILURE_RATE[c["overall_grade"]] * OBSERVE_DAYS for c in items)))
    if abs(expo_sum - float(recon)) > 0.05:
        errs.append(f"敞口合计不符: sheet={expo_sum} expect={recon}")
    # 勾稽差应≈0
    recon_cells = [wbv["风险敞口测算"][f"B{r}"].value for r in range(tt2, tt2 + 1)]
    chk = wbv["风险敞口测算"][f"B{tt3}"].value
    if chk is None or abs(float(chk)) > 0.005:
        errs.append(f"敞口勾稽差非零: {chk}")
    # 3) 事件核验
    j_yes = sum(1 for r in range(EV_DATA0, EV_DATA1 + 1) if wbv["异常注入事件"][f"J{r}"].value == "是")
    k_yes = sum(1 for r in range(EV_DATA0, EV_DATA1 + 1) if wbv["异常注入事件"][f"K{r}"].value == "是")
    exp_j = sum(1 for e in events if e["over_sla"] == "是")
    exp_k = sum(1 for e in events if e["unrecovered"] == "是")
    if j_yes != exp_j or k_yes != exp_k:
        errs.append(f"事件核验不符: J{j_yes}/{exp_j} K{k_yes}/{exp_k}")
    # 4) 整改闭环
    p_cnt = Counter()
    q_pos = r_pos = 0
    for r in range(td0, td1 + 1):
        p_cnt[wbv["整改闭环跟踪"][f"P{r}"].value] += 1
        qv = wbv["整改闭环跟踪"][f"Q{r}"].value
        rv = wbv["整改闭环跟踪"][f"R{r}"].value
        if isinstance(qv, (int, float)) and qv > 0:
            q_pos += 1
        if isinstance(rv, (int, float)) and rv > 0:
            r_pos += 1
    exp_q = sum(1 for ovf, _ in od_pairs if ovf > 0)
    exp_r = sum(1 for _, ovr in od_pairs if ovr > 0)
    if sum(p_cnt.values()) != len(nonstd):
        errs.append(f"闭环状态合计不符: {sum(p_cnt.values())} vs {len(nonstd)}")
    if q_pos != exp_q or r_pos != exp_r:
        errs.append(f"逾期计数不符: Q{q_pos}/{exp_q} R{r_pos}/{exp_r}")
    return errs


semantic_errors = verify_semantics(DEL_PATH)
assert not semantic_errors, semantic_errors[:10]

# ============================================================
# 十一、stats.json 与禁用词扫描
# ============================================================
expo_total = float(sum(c["expo_i"] for c in items))
expo_by_store = {s["name"]: float(sum(c["expo_i"] for c in items if c["store"]["id"] == s["id"])) for s in STORES}
expo_by_grade = {g: float(sum(c["expo_i"] for c in items if c["overall_grade"] == g)) for g in GRADES}
closure_cnt = Counter(c["closure_status"] for c in nonstd)
rem_cnt = Counter(c["correction_status"] for c in nonstd)
dim_grade_counts = {d: {g: sum(1 for c in items if c["grades"][d] == g) for g in GRADES} for d in DIMS}
boundary_idxs = sorted(SEV_PLAN.keys())

stats = {
    "tid": TID,
    "entity": ENTITY,
    "legal_entity": LEGAL_ENTITY,
    "batch": BATCH,
    "generated_date": date.today().isoformat(),
    "scenario": "门店开业筹备工作流>验证门店系统链路：两家待开业门店（徐汇滨江2026-11-20/静安寺2026-11-27）"
                "四链路48条联调用例五维判定+异常注入事件核验+灰度回退演练+整改闭环与开业风险敞口",
    "test_window": {"start": TEST_START.isoformat(), "end": TEST_END.isoformat(),
                    "track_date": TRACK_DATE.isoformat(), "observe_days": OBSERVE_DAYS},
    "thresholds": {
        "links": {l: {"p95_ms": LINK_PARAMS[l]["p95_ms"],
                      "recover_sla_s": LINK_PARAMS[l]["recover_sla_s"],
                      "faults": LINK_PARAMS[l]["faults"]} for l in LINKS},
        "exec_per_case": EXEC_N, "roll_drills_per_case": ROLL_DRILLS,
        "grade_rules": {
            "FUNC": "失败率0/≤1%/≤5%/>5% → 一致/轻微/重大/阻断",
            "CONS": "偏差0/≤2/≤5/≥6笔 → 一致/轻微/重大/阻断",
            "RECOV": "恢复耗时≤1×/≤2×/≤4×SLA、>4×或未恢复 → 一致/轻微/重大/阻断",
            "PERF": "P95≤阈值/≤1.2×/≤1.5×/>1.5× → 一致/轻微/重大/阻断",
            "ROLL": "通过率100%/≥90%/≥75%/<75% → 一致/轻微/重大/阻断",
        },
        "failure_rate_by_grade": {g: str(FAILURE_RATE[g]) for g in GRADES},
        "correction_sla_days": CORRECTION_SLA, "review_sla_days": REVIEW_SLA,
    },
    "batch_scope": {
        "stores": [{"id": s["id"], "name": s["name"], "open_date": s["open_date"].isoformat(),
                    "daily_wan": {l: str(s["daily_wan"][l]) for l in LINKS}} for s in STORES],
        "links": LINKS, "total_cases": TOTAL_CASES, "injection_events": len(events),
        "cases_per_store_link": 6, "test_types": TEST_TYPES,
    },
    "grade_distribution": {
        "counts": dict(overall_counts), "closure": True,
        "rates": {g: float(q6(D(overall_counts[g]) / D(TOTAL_CASES))) for g in GRADES},
        "ids": {g: [c["case_id"] for c in items if c["overall_grade"] == g] for g in GRADES},
    },
    "dimensions": {
        "grade_counts": dim_grade_counts,
        "nonstd_items_per_dim": {d: sum(1 for c in items if c["grades"][d] != "一致") for d in DIMS},
        "blocking_items_per_dim": {d: sum(1 for c in items if c["grades"][d] == "阻断") for d in DIMS},
    },
    "blocking": {
        "blocking_cases": [c["case_id"] for c in items if c["overall_grade"] == "阻断"],
        "blocking_dim_cases": {d: [c["case_id"] for c in items if c["grades"][d] == "阻断"] for d in DIMS},
        "unrecovered_events": [e["event_id"] for e in events if e["unrecovered"] == "是"],
        "over_sla_events": sum(1 for e in events if e["over_sla"] == "是"),
    },
    "remediation": {
        "correction_status_counts": dict(rem_cnt),
        "closure_counts": dict(closure_cnt),
        "rectification_overdue_count": sum(1 for ovf, _ in od_pairs if ovf > 0),
        "review_overdue_count": sum(1 for _, ovr in od_pairs if ovr > 0),
        "closed_count": sum(1 for c in nonstd if c["closure_status"] == "闭环"),
    },
    "financial_wan": {
        "exposure_total": expo_total,
        "exposure_by_store": expo_by_store,
        "exposure_by_grade": expo_by_grade,
        "coverage_total": float(sum(c["expo_cov_f"] for c in items)),
        "reconciliation_difference": float(b79),
        "observe_days": OBSERVE_DAYS,
    },
    "boundary_cases": {
        "note": "恰压线判例：轻微/重大/阻断边界值用例",
        "func_1pct_minor": "TC-001", "func_5pct_major": "TC-005", "func_6pct_block": "TC-039",
        "cons_2_minor": "TC-002", "cons_5_major": "TC-008", "cons_6_block": "TC-003",
        "recv_2x_minor": "TC-018", "recv_4x_major": "TC-010", "recv_unrecovered_block": "TC-012",
        "perf_1_2x_minor": "TC-009", "perf_1_5x_major": "TC-014", "perf_1_6x_block": "TC-021",
        "roll_90_minor": "TC-024", "roll_75_major": "TC-022", "roll_70_block": "TC-030",
    },
    "events": {
        "total": len(events),
        "per_case_min": min(Counter(e["case_id"] for e in events).values()),
        "per_case_max": max(Counter(e["case_id"] for e in events).values()),
        "over_sla": sum(1 for e in events if e["over_sla"] == "是"),
        "unrecovered": sum(1 for e in events if e["unrecovered"] == "是"),
        "by_link": {l: sum(1 for e in events if e["link"] == l) for l in LINKS},
    },
    "formula_verification": {
        "formula_cells": len(expected_cache),
        "cached_formula_nodes": len(expected_cache),
        "cache_errors": len(cache_errors),
        "semantic_errors": len(semantic_errors),
        "zero_error": not cache_errors,
        "semantic_zero_error": not semantic_errors,
    },
    "files": {
        "attachments": sorted(os.listdir(ATT)),
        "deliverable": os.path.basename(DEL_PATH),
        "attachment_count": len(os.listdir(ATT)),
        "deliverable_count": len(os.listdir(DEL)),
    },
    "items": [
        {"case_id": c["case_id"], "store": c["store"]["id"], "link": c["link"],
         "overall_grade": c["overall_grade"], "deviation_count": c["deviation_count"],
         "closure_status": c["closure_status"], "coverage_wan": str(c["coverage_wan"]),
         "expo_i": c["expo_i"]} for c in items
    ],
    "assertions": {},
}

# ---- 断言门禁（全部必须为 True）----
A = stats["assertions"]
A["total_is_48"] = len(items) == TOTAL_CASES == 48
A["overall_grade_closure"] = sum(overall_counts.values()) == TOTAL_CASES
A["overall_counts_match_plan"] = overall_counts == {"一致": 20, "轻微": 13, "重大": 10, "阻断": 5}
A["every_overall_grade_has_case"] = all(overall_counts[g] > 0 for g in GRADES)
A["all_dimensions_have_blocking_cases"] = all(dim_grade_counts[d]["阻断"] > 0 for d in DIMS)
A["dimension_grade_closure"] = all(sum(dim_grade_counts[d].values()) == TOTAL_CASES for d in DIMS)
A["deviation_dimension_closure"] = sum(c["deviation_count"] for c in items) == sum(
    dim_grade_counts[d][g] for d in DIMS for g in GRADES if g != "一致")
A["events_count_is_98"] = len(events) == 98
A["unrecovered_events_is_1"] = sum(1 for e in events if e["unrecovered"] == "是") == 1
A["event_case_recovery_closure"] = all(
    (any(e["unrecovered"] == "是" for e in events if e["case_id"] == c["case_id"]) and c["recover_s"] is None)
    or (not any(e["unrecovered"] == "是" for e in events if e["case_id"] == c["case_id"])
        and max(e["rec_s"] for e in events if e["case_id"] == c["case_id"]) == c["recover_s"])
    for c in items)
A["remediation_closure"] = sum(closure_cnt.values()) == len(nonstd) == 28
A["exposure_closure"] = abs(float(b79)) < 0.005 and abs(
    store_expo[STORES[0]["id"]] + store_expo[STORES[1]["id"]] - group_expo_sum) < 1e-6
A["attachment_count_is_5"] = stats["files"]["attachment_count"] == 5
A["deliverable_count_is_1"] = stats["files"]["deliverable_count"] == 1
A["formula_zero_error"] = not cache_errors
A["formula_cache_count_matches"] = len(expected_cache) == stats["formula_verification"]["cached_formula_nodes"]
A["formula_semantics_zero_error"] = not semantic_errors
A["banned_token_scan_clean"] = True  # 由下方扫描结果回填

# 禁用词扫描：deliverables + attachments 的全部 XML 部件
BANNED = ["朵芽", "Dooya", "dooya", "DOOYA", "乐购优品"]
hits = []
for d in (ATT, DEL):
    for fn in os.listdir(d):
        if not fn.endswith(".xlsx"):
            continue
        with zipfile.ZipFile(os.path.join(d, fn)) as z:
            for name in z.namelist():
                if name.endswith(".xml") or name.endswith(".rels"):
                    txt = z.read(name).decode("utf-8", errors="ignore")
                    for tok in BANNED:
                        if tok in txt:
                            hits.append((fn, name, tok))
A["banned_token_scan_clean"] = not hits
if hits:
    raise AssertionError(f"禁用词命中: {hits[:10]}")
assert all(A.values()), {k: v for k, v in A.items() if not v}

with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)
print("deliverable + stats done")
print("formula_cells:", len(expected_cache), "semantic_errors:", len(semantic_errors))
print("grade:", dict(overall_counts), "events:", len(events), "expo:", round(expo_total, 4))
