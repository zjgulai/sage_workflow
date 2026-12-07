#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037519275740964 商家风险治理工作流 > 计算商家风险等级（P1，meta_hit=true）
场景：棉朵BloomBaby 618大促资格核定专项。42个报名商家按四维度加权计算风险分，
      应用申诉缓冲期规则与临界复核规则，输出S/A/B/C等级，并把等级翻译为活动位、
      资源包与流量扶持资格。等级不是终点，而是618招商准入的输入。
产出：attachments/ 5份xlsx + deliverables/ 1份7-Sheet含真实Excel公式与OOXML缓存值的xlsx + tmp/stats.json
"""
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037519275740964"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
COMPANY = "棉朵（上海）母婴科技有限公司"
WINDOW_START = date(2025, 11, 26)
WINDOW_END = date(2026, 5, 24)
CUTOFF = "2026-05-24 18:00"
REVIEW_DATE = "2026-05-24"
TOTAL_MERCHANTS = 42

# ============================================================
# 一、模型口径与输入数据
# ============================================================
WEIGHTS = {"违规合规": 0.35, "履约售后": 0.25, "经营异常": 0.20, "消费体验": 0.20}
assert abs(sum(WEIGHTS.values()) - 1.0) < 1e-12
GRADE_BOUNDARIES = [25.0, 45.0, 65.0]
CRITICAL_DISTANCE = 1.0
VIOLATION_POINTS = {"轻微": 6.0, "一般": 18.0, "严重": 40.0}

# 目标画像只用于生成四维输入分；最终所有结果均由四维分实算，不直接引用目标分。
TARGET_PROFILE = [
    10.5, 12.8, 15.2, 17.6, 24.2, 31.4, 19.4, 21.0, 26.0, 28.5,
    31.8, 33.5, 36.0, 43.9, 38.2, 40.5, 42.8, 46.1, 27.3, 30.8,
    34.6, 47.95, 37.9, 41.1, 43.7, 63.8, 48.5, 71.0, 51.0, 53.5,
    65.9, 56.0, 26.8, 58.5, 60.5, 62.8, 47.2, 50.6, 57.3, 59.8,
    68.5, 58.0,
]
assert len(TARGET_PROFILE) == TOTAL_MERCHANTS
LOW_PATTERNS = [(2, -1, 1), (-1, 2, -1), (1, 1, -2), (0, -2, 2)]
MID_PATTERNS = [(6, -4, 3), (-3, 5, -2), (4, 2, -5), (-5, -2, 4), (2, 6, -3)]
HIGH_PATTERNS = [(8, -5, 3), (-4, 6, -2), (5, 2, -6), (-7, -3, 5), (2, 8, -4)]
CATEGORIES = ["纸尿裤", "婴童服饰", "喂养用品", "婴童洗护", "玩具早教", "母婴食品", "寝居用品"]
APPLY_SLOTS = ["主会场核心位", "主会场普通位", "品类会场", "新品会场", "直播会场"]


def half_step(x):
    return round(x * 2) / 2


def make_dimensions(idx, target):
    patterns = LOW_PATTERNS if target < 20 else MID_PATTERNS if target < 55 else HIGH_PATTERNS
    p = patterns[(idx - 1) % len(patterns)]
    comp = max(0.0, min(100.0, half_step(target + p[0])))
    fulfil = max(0.0, min(100.0, half_step(target + p[1])))
    operation = max(0.0, min(100.0, half_step(target + p[2])))
    consumer_exact = (target - 0.35 * comp - 0.25 * fulfil - 0.20 * operation) / 0.20
    consumer = round(consumer_exact * 10) / 10
    vals = [comp, fulfil, operation, consumer]
    assert all(0.0 <= v <= 100.0 for v in vals), (idx, target, vals)
    return vals


def grade_of(score):
    if score < 25.0:
        return "S"
    if score < 45.0:
        return "A"
    if score < 65.0:
        return "B"
    return "C"


def nearest_boundary(score):
    return min(GRADE_BOUNDARIES, key=lambda b: abs(score - b))


# 申诉案件：relief_ratio 是申诉缓冲规则确认的违规分值剔除比例；待终审案件按50%暂剔除。
APPEAL_CASES = [
    dict(case_id="AP-0520-01", idx=6, severity="严重", status="终审完成·部分成立", relief=0.50,
         filed="2026-05-20 10:20", decided="2026-05-22 16:30",
         issue="母婴食品批次质检报告引用错误；部分批次证据不足，严重违规责任按50%剔除，其余批次维持",
         treatment="剔除严重违规分值50%，终审后纳入等级"),
    dict(case_id="AP-0520-02", idx=11, severity="一般", status="终审完成·成立", relief=1.00,
         filed="2026-05-20 14:05", decided="2026-05-21 18:10",
         issue="平台重复归并两条物流违规工单，商家举证链路完整",
         treatment="剔除一般违规分值100%"),
    dict(case_id="AP-0521-01", idx=17, severity="轻微", status="终审完成·不成立", relief=0.00,
         filed="2026-05-21 09:15", decided="2026-05-22 11:40",
         issue="价签误导投诉，商家未能提供页面留痕反证",
         treatment="维持原分值，不调整"),
    dict(case_id="AP-0521-02", idx=22, severity="一般", status="申诉缓冲期待终审", relief=0.50,
         filed="2026-05-21 16:55", decided="待终审（不晚于2026-05-27）",
         issue="大促凑单退款率异常争议，初步证据通过形式审查但责任归属未终审",
         treatment="缓冲期暂剔除一般违规分值50%，资格与资源冻结"),
    dict(case_id="AP-0522-01", idx=28, severity="严重", status="申诉缓冲期待终审", relief=0.50,
         filed="2026-05-22 11:35", decided="待终审（不晚于2026-05-28）",
         issue="寝居用品填充物异物投诉，商家提交第三方检测初稿，终审未完成",
         treatment="缓冲期暂剔除严重违规分值50%，资格与资源冻结"),
    dict(case_id="AP-0522-02", idx=33, severity="轻微", status="终审完成·成立", relief=1.00,
         filed="2026-05-22 15:20", decided="2026-05-23 10:05",
         issue="客服超时工单因系统时间同步错误误记",
         treatment="剔除轻微违规分值100%"),
    dict(case_id="AP-0523-01", idx=39, severity="一般", status="终审完成·部分成立", relief=0.50,
         filed="2026-05-23 09:40", decided="2026-05-24 09:30",
         issue="缺货预警未及时同步，部分订单属于平台仓调拨延迟",
         treatment="剔除一般违规分值50%"),
    dict(case_id="AP-0523-02", idx=41, severity="严重", status="终审完成·不成立", relief=0.00,
         filed="2026-05-23 13:10", decided="2026-05-24 11:20",
         issue="母婴食品资质挂靠争议，监管核验证据链完整",
         treatment="维持严重违规分值，触发硬准出"),
]
for c in APPEAL_CASES:
    c["points"] = VIOLATION_POINTS[c["severity"]]
    c["delta"] = round(-c["points"] * WEIGHTS["违规合规"] * c["relief"], 2)
APPEAL_BY_IDX = {c["idx"]: c for c in APPEAL_CASES}
PENDING_IDX = {c["idx"] for c in APPEAL_CASES if c["status"] == "申诉缓冲期待终审"}
assert len(APPEAL_CASES) == 8
assert len(APPEAL_BY_IDX) == 8
assert len(PENDING_IDX) == 2

# 临界复核修正：键必须与计算出的临界候选完全一致，后文断言。
REVIEW_INPUT = {
    5: dict(delta=-0.60, issue="售后工单重复归并", conclusion="剔除重复工单影响，风险分下调", action="确认修正"),
    6: dict(delta=0.00, issue="严重违规部分成立后的等级边界", conclusion="申诉计量无误，维持缓冲后分", action="确认不修正"),
    9: dict(delta=0.30, issue="物流延迟记录漏记与恶意差评剔除相抵", conclusion="漏记影响略大，风险分上调", action="确认修正"),
    11: dict(delta=0.20, issue="申诉成立后仍贴近S/A边界", conclusion="补记一笔客服超时，风险分上调", action="确认修正"),
    22: dict(delta=0.50, issue="待终审退款异常且售后工单归属少计", conclusion="少计部分加回，等级回到B", action="确认修正"),
    28: dict(delta=0.70, issue="严重违规待终审且仓储破损记录未入账", conclusion="仓储破损记录加回，仍处B/C边界", action="确认修正"),
    31: dict(delta=-1.00, issue="两条一般违规同源重复计费", conclusion="同源事件去重，等级由C修正为B", action="确认修正"),
    33: dict(delta=0.10, issue="轻微违规撤销后的舍入口径", conclusion="四维分舍入低估，轻微上调但仍为S", action="确认修正"),
}

# 严重违规硬准出：M618-041申诉不成立；M618-042逾期未申诉。M618-006部分成立降级，M618-028仍待终审，均不触发硬准出。
HARD_EXCLUDE_IDX = {41, 42}
ORIGINAL_SEVERE_IDX = {6, 28, 41, 42}

MERCHANTS = []
for idx, target in enumerate(TARGET_PROFILE, 1):
    comp, fulfil, operation, consumer = make_dimensions(idx, target)
    months = 8 + ((idx * 7) % 49)
    gmv = round(180 + ((idx * 37) % 850) + (idx % 5) * 12.4, 1)
    m = dict(
        idx=idx,
        merchant_id=f"M618-{idx:03d}",
        category=CATEGORIES[(idx - 1) % len(CATEGORIES)],
        months=months,
        gmv_wan=gmv,
        apply_slot=APPLY_SLOTS[(idx - 1) % len(APPLY_SLOTS)],
        comp=comp,
        fulfil=fulfil,
        operation=operation,
        consumer=consumer,
        original_severe=1 if idx in ORIGINAL_SEVERE_IDX else 0,
        hard_exclude=1 if idx in HARD_EXCLUDE_IDX else 0,
    )
    m["base_score"] = round(
        comp * WEIGHTS["违规合规"] + fulfil * WEIGHTS["履约售后"]
        + operation * WEIGHTS["经营异常"] + consumer * WEIGHTS["消费体验"], 2
    )
    m["base_grade"] = grade_of(m["base_score"])
    ap = APPEAL_BY_IDX.get(idx)
    m["appeal_delta"] = ap["delta"] if ap else 0.0
    m["appeal_score"] = round(m["base_score"] + m["appeal_delta"], 2)
    m["appeal_grade"] = grade_of(m["appeal_score"])
    m["boundary"] = nearest_boundary(m["appeal_score"])
    m["boundary_distance"] = round(abs(m["appeal_score"] - m["boundary"]), 2)
    m["critical"] = m["boundary_distance"] <= CRITICAL_DISTANCE + 1e-9
    MERCHANTS.append(m)

critical_idx = {m["idx"] for m in MERCHANTS if m["critical"]}
assert critical_idx == set(REVIEW_INPUT), (sorted(critical_idx), sorted(REVIEW_INPUT))

for m in MERCHANTS:
    rv = REVIEW_INPUT.get(m["idx"])
    m["review_delta"] = rv["delta"] if rv else 0.0
    m["final_score"] = round(min(100.0, max(0.0, m["appeal_score"] + m["review_delta"])), 2)
    m["final_grade"] = grade_of(m["final_score"])
    m["pending_appeals"] = 1 if m["idx"] in PENDING_IDX else 0
    if m["final_grade"] == "C" or m["hard_exclude"] == 1:
        q = "不准入"
    elif m["pending_appeals"]:
        q = "申诉缓冲待终审"
    elif m["final_grade"] == "S":
        q = "核心准入"
    elif m["final_grade"] == "A":
        q = "标准准入"
    else:
        q = "条件准入"
    m["qualification"] = q
    if q == "核心准入":
        m["activity"] = "主会场核心位+品类会场+新品首发位"
        m["package"] = "P1全量资源包"
        m["exposure"] = 120.0
        m["search_weight"] = 1.20
        m["coupon_ratio"] = 0.12
        m["traffic"] = "A+级扶持"
    elif q == "标准准入":
        m["activity"] = "主会场普通位+品类会场"
        m["package"] = "P2标准资源包"
        m["exposure"] = 80.0
        m["search_weight"] = 1.10
        m["coupon_ratio"] = 0.08
        m["traffic"] = "A级扶持"
    elif q == "条件准入":
        m["activity"] = "仅品类会场+店铺自播位"
        m["package"] = "P3基础资源包"
        m["exposure"] = 30.0
        m["search_weight"] = 1.00
        m["coupon_ratio"] = 0.05
        m["traffic"] = "B级条件扶持"
    elif q == "申诉缓冲待终审":
        m["activity"] = "保留申报资格，活动位与资源冻结"
        m["package"] = "暂缓发放"
        m["exposure"] = 0.0
        m["search_weight"] = 1.00
        m["coupon_ratio"] = 0.0
        m["traffic"] = "终审后按最终等级补位"
    else:
        m["activity"] = "无618活动位"
        m["package"] = "无资源包"
        m["exposure"] = 0.0
        m["search_weight"] = 0.0
        m["coupon_ratio"] = 0.0
        m["traffic"] = "不扶持"

GRADE_CNT = Counter(m["final_grade"] for m in MERCHANTS)
BASE_GRADE_CNT = Counter(m["base_grade"] for m in MERCHANTS)
APPEAL_GRADE_CNT = Counter(m["appeal_grade"] for m in MERCHANTS)
QUAL_CNT = Counter(m["qualification"] for m in MERCHANTS)
assert sum(GRADE_CNT.values()) == TOTAL_MERCHANTS
assert sum(QUAL_CNT.values()) == TOTAL_MERCHANTS
assert len(MERCHANTS) == TOTAL_MERCHANTS
assert len(PENDING_IDX) == QUAL_CNT["申诉缓冲待终审"]

NET_GRADE_CHANGE = [m for m in MERCHANTS if m["base_grade"] != m["final_grade"]]
APPEAL_GRADE_CHANGE = [m for m in MERCHANTS if m["base_grade"] != m["appeal_grade"]]
NONZERO_APPEAL = [c for c in APPEAL_CASES if abs(c["delta"]) > 1e-12]
NONZERO_REVIEW = [m for m in MERCHANTS if m["critical"] and abs(m["review_delta"]) > 1e-12]
TOTAL_APPEAL_RELIEF = round(-sum(c["delta"] for c in APPEAL_CASES), 2)
TOTAL_EXPOSURE = round(sum(m["exposure"] for m in MERCHANTS), 2)
GRADE_EXPOSURE = {"S": 120.0, "A": 80.0, "B": 30.0, "C": 0.0}
PENDING_POTENTIAL_EXPOSURE = round(sum(GRADE_EXPOSURE[m["final_grade"]] for m in MERCHANTS if m["qualification"] == "申诉缓冲待终审"), 2)
QUOTAS = {"核心准入": 10, "标准准入": 18, "条件准入": 20}
for q, limit in QUOTAS.items():
    assert QUAL_CNT[q] <= limit, (q, QUAL_CNT[q], limit)

# ============================================================
# 二、样式与公式缓存工具
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}
FORMULA_EXPECTED = {}
NUM2 = '0.00'
NUM1 = '0.0'
INT = '#,##0'
PCT6 = '0.000000%'
PCT2 = '0.00%'


def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    cell = ws.cell(row=row, column=col)
    if isinstance(val, tuple) and len(val) == 2 and isinstance(val[0], str) and val[0].startswith("="):
        cell.value = val[0]
        coord = f"{get_column_letter(col)}{row}"
        FORMULA_CACHE[(ws.title, coord)] = val[1]
        FORMULA_EXPECTED[(ws.title, coord)] = val[1]
    else:
        cell.value = val
    cell.border = THIN
    if fmt:
        cell.number_format = fmt
    if bold:
        cell.font = HDR_FONT if fill else Font(bold=True)
    if fill:
        cell.fill = fill
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    return cell


def table(ws, start_row, headers, rows, fmts=None, widths=None, title=None, notes=None, bold_last=False):
    r = start_row
    if title:
        ws.cell(row=r, column=1, value=title).font = TITLE_FONT
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(headers))
        r += 2
    for c, h in enumerate(headers, 1):
        put(ws, r, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[r].height = 30
    for ri, row in enumerate(rows, 1):
        rr = r + ri
        for c, v in enumerate(row, 1):
            put(ws, rr, c, v, fmt=(fmts or {}).get(c), bold=(bold_last and ri == len(rows)))
    if widths:
        autowidth(ws, widths)
    if notes:
        nr = r + len(rows) + 1
        for n in notes:
            ws.cell(row=nr, column=1, value=n).font = NOTE_FONT
            ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=len(headers))
            nr += 1
    return r + len(rows)


def save_with_cache(wb, path):
    wb.save(path)
    if not FORMULA_CACHE:
        return
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    r_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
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
    for s_el in wb_root.iter(f"{{{ns}}}sheet"):
        sheet_to_xml[s_el.attrib["name"]] = rid_to_target[s_el.attrib[f"{{{r_ns}}}id"]]
    by_xml = defaultdict(dict)
    for (sname, coord), value in FORMULA_CACHE.items():
        by_xml[sheet_to_xml[sname]][coord] = value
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
                v_el.text = repr(float(val)) if isinstance(val, float) else str(val)
        files[xml_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for n, content in files.items():
            zout.writestr(n, content)
    FORMULA_CACHE.clear()


# ============================================================
# 三、附件01 618大促招商与资格门槛
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "核定任务书"
table(ws, 1, ["项目", "内容"], [
    ["专项名称", "618大促商家风险等级与招商资格核定专项"],
    ["发布主体", f"{COMPANY}（品牌：{ENTITY}）"],
    ["核定时点", f"{CUTOFF}；风险取数窗口{WINDOW_START.isoformat()}至{WINDOW_END.isoformat()}（180天）"],
    ["核定对象", f"已完成618报名的{TOTAL_MERCHANTS}个平台商家"],
    ["专项目标", "把S/A/B/C风险等级翻译为活动位、资源包与流量扶持资格；等级不是终点，而是大促准入输入"],
    ["与月度例行测算差异", "月度测算输出风险分布与环比；本专项增加招商门槛映射、名额约束、申诉缓冲期处理与临界商家复核"],
    ["输入附件", "附件01资格门槛、附件02四维评分、附件03模型规则、附件04申诉与复核台账、附件05资源映射与统计口径"],
    ["输出交付物", "《618大促商家风险等级与资格核定报告.xlsx》"],
], widths=[20, 112], title=f"{ENTITY} · 附件01 618大促资格核定任务书",
      notes=["说明：资格核定以2026-05-24 18:00冻结快照为准；之后申诉终审或整改完成只影响补位，不回改本次冻结口径。"])
ws2 = wb.create_sheet("等级资格门槛")
table(ws2, 1,
      ["风险等级", "分数区间", "资格分档", "活动位资格", "资源包资格", "流量扶持资格", "准出/限制"],
      [
          ["S", "0≤分值<25", "核心准入", "主会场核心位+品类会场+新品首发位", "P1全量资源包", "A+级扶持：120万曝光/商家", "无"],
          ["A", "25≤分值<45", "标准准入", "主会场普通位+品类会场", "P2标准资源包", "A级扶持：80万曝光/商家", "无"],
          ["B", "45≤分值<65", "条件准入", "仅品类会场+店铺自播位", "P3基础资源包", "B级条件扶持：30万曝光/商家", "须提交整改计划；不进主会场"],
          ["C", "65≤分值≤100", "不准入", "无618活动位", "无资源包", "不扶持", "移出本届618招商池"],
          ["申诉缓冲待终审", "覆盖任意等级", "申诉缓冲待终审", "保留申报资格，活动位与资源冻结", "暂缓发放", "终审后按最终等级补位", "终审失败则按原违规分值回算"],
      ],
      widths=[12, 16, 16, 42, 24, 28, 38],
      title=f"{ENTITY} · 618大促等级→招商门槛映射",
      notes=["说明：S/A/B/C等级由附件03模型计算；申诉缓冲待终审是资格状态覆盖层，不改变风险等级本身。"])
ws3 = wb.create_sheet("名额与资源约束")
table(ws3, 1,
      ["资格分档", "活动位名额上限", "单商曝光包（万曝光）", "搜索加权", "消费券平台配比", "约束说明"],
      [
          ["核心准入", 10, 120.0, 1.20, 0.12, "主会场核心位不得超过10个"],
          ["标准准入", 18, 80.0, 1.10, 0.08, "主会场普通位不得超过18个"],
          ["条件准入", 20, 30.0, 1.00, 0.05, "仅品类会场；整改计划审核通过后释放流量"],
          ["申诉缓冲待终审", 2, 0.0, 1.00, 0.0, "最多预留2个缓冲名额；终审前不发放曝光"],
          ["不准入", 0, 0.0, 0.0, 0.0, "不得进入任何618活动位"],
      ],
      fmts={3: NUM1, 4: NUM2, 5: PCT2},
      widths=[18, 16, 20, 12, 18, 56],
      title=f"{ENTITY} · 618活动位名额与资源约束",
      notes=["说明：名额约束只校验资格数量，不按GMV或类目再排序；本题重点是等级到资格的门槛映射。"])
wb.save(os.path.join(ATT, "附件01_618大促招商与资格门槛.xlsx"))
print("att01 done")

# ============================================================
# 四、附件02 商家风险指标明细
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "商家四维评分明细"
rows = []
for m in MERCHANTS:
    ap = APPEAL_BY_IDX.get(m["idx"])
    rows.append([
        m["merchant_id"], m["category"], m["months"], m["gmv_wan"], m["apply_slot"],
        m["comp"], m["fulfil"], m["operation"], m["consumer"],
        m["original_severe"], m["hard_exclude"], ap["case_id"] if ap else "—",
    ])
table(ws, 1,
      ["商家ID", "类目", "入驻月数", "近180天GMV(万元)", "618申报活动位", "违规合规分", "履约售后分", "经营异常分", "消费体验分", "原始严重违规标记", "硬准出标记", "申诉案件ID"],
      rows,
      fmts={3: INT, 4: NUM1, 6: NUM1, 7: NUM1, 8: NUM1, 9: NUM1, 10: INT, 11: INT},
      widths=[14, 14, 10, 18, 16, 12, 12, 12, 12, 16, 12, 16],
      title=f"{ENTITY} · 附件02 618报名商家四维评分明细（{TOTAL_MERCHANTS}户）",
      notes=["口径：四个维度分均为0-100的风险分，分值越高风险越高；维度分已包含已确认违规、履约、经营异常与消费体验事实，但未应用申诉缓冲调整和临界复核修正。"])
ws2 = wb.create_sheet("字段口径")
table(ws2, 1, ["字段", "口径", "来源"], [
    ["违规合规分", "违规次数、严重度、整改逾期、资质完整性综合形成的0-100风险分；严重违规原始标记单独列示", "风控规则引擎180天窗口"],
    ["履约售后分", "延迟发货、缺货、退款纠纷、售后超时综合形成的0-100风险分", "订单履约与售后系统"],
    ["经营异常分", "异常退款、价格波动、库存异常、刷单套利预警综合形成的0-100风险分", "经营异常监控"],
    ["消费体验分", "负评、投诉、客服响应、退换体验综合形成的0-100风险分", "消费者体验看板"],
    ["原始严重违规标记", "窗口内是否存在原始严重违规记录；不等同于最终硬准出", "违规案件库"],
    ["硬准出标记", "严重违规终审不成立或逾期未申诉时置1；待终审或部分成立降级时不置1", "附件04申诉结论"],
], widths=[18, 82, 34], title=f"{ENTITY} · 附件02 字段口径说明")
wb.save(os.path.join(ATT, "附件02_商家风险指标明细.xlsx"))
print("att02 done")

# ============================================================
# 五、附件03 风险评分模型与等级规则
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "模型权重与等级边界"
table(ws, 1, ["规则编号", "规则项", "口径", "参数/公式", "适用说明"], [
    ["RQ-01", "四维加权", "基础风险分按四个维度加权", "基础分=违规合规×35%+履约售后×25%+经营异常×20%+消费体验×20%，保留2位小数", "全部42户适用"],
    ["RQ-02", "等级边界", "S：0≤分值<25；A：25≤分值<45；B：45≤分值<65；C：65≤分值≤100", "边界25/45/65归入较高风险一侧", "四档互斥且全覆盖"],
    ["RQ-03", "申诉缓冲", "终审完成按结论剔除；待终审且形式审查通过的违规按50%暂剔除", "违规分值口径为轻微6/一般18/严重40；申诉调整分=负的违规分值×35%×剔除比例", "只调整分值，不删除原始案件"],
    ["RQ-04", "临界复核", "缓冲后分距任一等级边界不超过1.00分", "临界距离=min(|分-25|,|分-45|,|分-65|)", "必须人工复核，不得直接入池"],
    ["RQ-05", "复核修正", "复核只修正已证实的数据归属、重复计费、漏记或舍入问题", "修正分可正可负；最终分=缓冲后分+复核修正分", "修正后重新判级"],
    ["RQ-06", "严重违规硬准出", "严重违规终审不成立或逾期未申诉", "无论加权分如何均不准入", "待终审或部分成立降级时不触发"],
], widths=[12, 18, 58, 52, 36], title=f"{ENTITY} · 附件03 风险评分模型与等级规则RQ-01~06",
      notes=["说明：本题计算链为基础分→申诉调整→缓冲后分→临界复核修正→最终等级→资格映射；不得跳级直接用四维分确定活动位。"])
ws2 = wb.create_sheet("申诉缓冲细则")
table(ws2, 1, ["规则编号", "情形", "剔除比例", "资格处理", "终审后处理"], [
    ["AB-01", "申诉成立", "100%", "按剔除后分值核定", "无回补"],
    ["AB-02", "申诉部分成立", "50%", "按剔除后分值核定", "无回补"],
    ["AB-03", "申诉不成立", "0%", "维持原分值", "无回补"],
    ["AB-04", "缓冲期截止仍待终审且形式审查通过", "50%", "资格与资源冻结，标注申诉缓冲待终审", "终审失败则取消暂剔除并回算；终审成立则按终审比例重算"],
    ["AB-05", "逾期未申诉", "0%", "严重违规触发硬准出", "不再进入本届申诉缓冲"],
], widths=[12, 52, 12, 44, 62], title=f"{ENTITY} · 申诉缓冲期处理细则")
ws3 = wb.create_sheet("临界复核细则")
table(ws3, 1, ["规则编号", "复核事项", "允许修正", "禁止事项"], [
    ["BR-01", "同一违规或售后工单重复归并", "按重复部分下调", "不得因商家体量或招商需求放宽"],
    ["BR-02", "履约/客服记录漏记", "按漏记影响上调", "不得只做单向调低"],
    ["BR-03", "申诉结论与分值衔接口径", "校验剔除比例与权重是否一致", "不得以申诉待审为由直接放行"],
    ["BR-04", "边界±1.00分", "全部人工复核并留痕", "不得抽样复核"],
    ["BR-05", "修正后等级", "按最终分重新判级", "不得沿用复核前等级"],
], widths=[12, 48, 42, 54], title=f"{ENTITY} · 临界复核细则")
wb.save(os.path.join(ATT, "附件03_风险评分模型与等级规则.xlsx"))
print("att03 done")

# ============================================================
# 六、附件04 申诉与复核台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "申诉案件台账"
appeal_rows = []
for c in APPEAL_CASES:
    mid = f"M618-{c['idx']:03d}"
    appeal_rows.append([c["case_id"], mid, c["severity"], c["points"], c["filed"], c["status"],
                        c["relief"], c["decided"], c["delta"], c["issue"], c["treatment"]])
table(ws, 1,
      ["案件ID", "商家ID", "违规严重度", "违规分值", "申诉提交时间", "申诉状态", "剔除比例", "终审/缓冲截止", "申诉调整分", "证据摘要", "缓冲处理"],
      appeal_rows,
      fmts={4: NUM1, 7: PCT2, 9: NUM2},
      widths=[14, 14, 12, 10, 20, 20, 12, 26, 12, 62, 46],
      title=f"{ENTITY} · 附件04 618申诉缓冲案件台账（{len(APPEAL_CASES)}件）",
      notes=["口径：违规分值为轻微6/一般18/严重40；申诉调整分=负的违规分值×35%×剔除比例。M618-042逾期未申诉，未形成申诉案件且触发硬准出。"])
ws2 = wb.create_sheet("临界复核台账")
review_rows = []
for i, idx in enumerate(sorted(REVIEW_INPUT), 1):
    m = MERCHANTS[idx - 1]
    rv = REVIEW_INPUT[idx]
    review_rows.append([f"RV-0524-{i:02d}", m["merchant_id"], m["boundary"], m["appeal_score"], m["boundary_distance"],
                        rv["issue"], rv["conclusion"], rv["delta"], rv["action"], m["final_score"], m["final_grade"]])
table(ws2, 1,
      ["复核ID", "商家ID", "触发边界", "缓冲后分", "临界距离", "复核事项", "证据结论", "复核修正分", "复核动作", "修正后分", "最终等级"],
      review_rows,
      fmts={3: NUM1, 4: NUM2, 5: NUM2, 8: NUM2, 10: NUM2},
      widths=[14, 14, 10, 12, 10, 44, 50, 12, 16, 12, 10],
      title=f"{ENTITY} · 附件04 临界商家复核台账（{len(REVIEW_INPUT)}户）",
      notes=["口径：缓冲后分距25/45/65任一边界≤1.00分即强制复核；复核修正可正可负，修正后重新判级。"])
ws3 = wb.create_sheet("逾期未申诉与硬准出")
table(ws3, 1, ["商家ID", "情形", "处理", "依据"], [
    ["M618-041", "严重违规申诉终审不成立", "硬准出；移出本届618招商池", "AB-03+RQ-06"],
    ["M618-042", "严重违规逾期未申诉", "硬准出；移出本届618招商池", "AB-05+RQ-06"],
    ["M618-028", "严重违规申诉仍待终审", "不触发硬准出；资格与资源冻结", "AB-04"],
    ["M618-006", "严重违规部分成立且责任按50%剔除", "不触发硬准出；按剔除后分值核定", "AB-02"],
], widths=[14, 48, 44, 22], title=f"{ENTITY} · 附件04 严重违规硬准出判例")
wb.save(os.path.join(ATT, "附件04_申诉与复核台账.xlsx"))
print("att04 done")

# ============================================================
# 七、附件05 活动位资源包与流量扶持映射
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "资格资源映射"
table(ws, 1,
      ["资格分档", "对应等级/状态", "活动位", "资源包", "单商曝光（万曝光）", "搜索加权", "消费券平台配比", "释放条件"],
      [
          ["核心准入", "S", "主会场核心位+品类会场+新品首发位", "P1全量资源包", 120.0, 1.20, 0.12, "名单冻结后立即释放"],
          ["标准准入", "A", "主会场普通位+品类会场", "P2标准资源包", 80.0, 1.10, 0.08, "名单冻结后立即释放"],
          ["条件准入", "B", "仅品类会场+店铺自播位", "P3基础资源包", 30.0, 1.00, 0.05, "提交整改计划并审核通过后释放"],
          ["申诉缓冲待终审", "任意等级的待终审申诉商家", "保留申报资格，活动位与资源冻结", "暂缓发放", 0.0, 1.00, 0.0, "终审完成后按最终等级补位"],
          ["不准入", "C或严重违规硬准出", "无618活动位", "无资源包", 0.0, 0.0, 0.0, "不释放"],
      ],
      fmts={5: NUM1, 6: NUM2, 7: PCT2},
      widths=[18, 26, 42, 22, 18, 12, 16, 46],
      title=f"{ENTITY} · 附件05 活动位、资源包与流量扶持映射",
      notes=["说明：流量扶持以万曝光计量；消费券平台配比为平台承担比例，不与商家让利叠加重复计算。"])
ws2 = wb.create_sheet("统计口径")
table(ws2, 1, ["统计项", "分母/口径", "闭合要求"], [
    ["核定商家数", f"{TOTAL_MERCHANTS}户报名商家", "各等级合计必须等于42"],
    ["等级分布", "最终风险分对应的S/A/B/C", "S+A+B+C=42"],
    ["资格分档分布", "核心准入/标准准入/条件准入/申诉缓冲待终审/不准入", "五类合计必须等于42"],
    ["申诉缓冲判例", "附件04申诉案件台账", "案件数=8，其中待终审=2"],
    ["临界复核", "缓冲后分距任一等级边界≤1.00分", "复核候选=8，复核台账=8"],
    ["流量曝光", "核定资格状态对应的单商曝光包求和", "待终审与不准入为0"],
], widths=[20, 62, 48], title=f"{ENTITY} · 附件05 统计口径与闭合要求")
ws3 = wb.create_sheet("类目申报分布")
cat_cnt = Counter(m["category"] for m in MERCHANTS)
table(ws3, 1, ["类目", "报名商家数", "占比", "说明"],
      [[cat, cat_cnt[cat], cat_cnt[cat] / TOTAL_MERCHANTS, "618报名池类目构成"] for cat in CATEGORIES],
      fmts={2: INT, 3: PCT2}, widths=[18, 14, 12, 48],
      title=f"{ENTITY} · 附件05 报名商家类目构成",
      notes=["说明：类目不构成风险加权因子，仅用于资格落地时的会场组织；类目计数合计必须等于42。"])
assert sum(cat_cnt.values()) == TOTAL_MERCHANTS
wb.save(os.path.join(ATT, "附件05_活动位资源包与流量扶持映射.xlsx"))
print("att05 done")

# ============================================================
# 八、交付物：618大促商家风险等级与资格核定报告
# ============================================================
wb = openpyxl.Workbook()

# ---- Sheet1 核定结论总览 ----
ws = wb.active
ws.title = "核定结论总览"
table(ws, 1, ["模块", "核定结论", "依据"], [
    ["核定范围", f"{TOTAL_MERCHANTS}户618报名商家；取数窗口{WINDOW_START.isoformat()}至{WINDOW_END.isoformat()}；冻结时点{CUTOFF}", "附件01任务书、附件02商家明细"],
    ["最终等级分布", f"S{GRADE_CNT['S']}户、A{GRADE_CNT['A']}户、B{GRADE_CNT['B']}户、C{GRADE_CNT['C']}户", "四维加权+申诉缓冲+临界复核"],
    ["资格分档分布", f"核心准入{QUAL_CNT['核心准入']}户、标准准入{QUAL_CNT['标准准入']}户、条件准入{QUAL_CNT['条件准入']}户、申诉缓冲待终审{QUAL_CNT['申诉缓冲待终审']}户、不准入{QUAL_CNT['不准入']}户", "等级→招商门槛映射"],
    ["申诉缓冲", f"申诉案件{len(APPEAL_CASES)}件；待终审{len(PENDING_IDX)}件；申诉分值剔除合计{TOTAL_APPEAL_RELIEF:.2f}分", "附件04申诉台账"],
    ["临界复核", f"临界复核{len(REVIEW_INPUT)}户；非零修正{len(NONZERO_REVIEW)}户；净跨级商家{len(NET_GRADE_CHANGE)}户", "附件04复核台账"],
    ["资源承诺", f"核定流量扶持合计{TOTAL_EXPOSURE:.1f}万曝光；待终审商家按缓冲后B级暂估的潜在补位曝光{PENDING_POTENTIAL_EXPOSURE:.1f}万曝光", "附件05资源映射"],
    ["硬准出", "M618-041严重违规申诉不成立、M618-042严重违规逾期未申诉，均移出本届618招商池", "RQ-06"],
], widths=[18, 96, 46], title=f"{ENTITY} · 618大促商家风险等级与资格核定报告（冻结时点{CUTOFF}）",
      notes=["说明：本报告把风险等级作为招商准入输入；资格分档在等级基础上叠加申诉缓冲状态与严重违规硬准出规则。"])
wrap_all(ws, 1)

# ---- Sheet2 商家风险评分明细 ----
ws = wb.create_sheet("商家风险评分明细")
headers = ["商家ID", "类目", "入驻月数", "近180天GMV(万元)", "违规合规分", "履约售后分", "经营异常分", "消费体验分",
           "加权基础分", "申诉调整分", "缓冲后分", "临界距离", "触发临界复核", "复核修正分", "最终风险分", "最终等级",
           "待终审申诉数", "硬准出标记", "资格核定", "活动位资格", "资源包", "流量扶持(万曝光)", "核定说明"]
# 手写表头以精确控制行号：title row1, header row3, data rows 4-45
ws.cell(row=1, column=1, value=f"{ENTITY} · 618报名商家风险评分与资格核定明细（{TOTAL_MERCHANTS}户）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for c, h in enumerate(headers, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[3].height = 36
for ri, m in enumerate(MERCHANTS, 4):
    idx = m["idx"]
    put(ws, ri, 1, m["merchant_id"])
    put(ws, ri, 2, m["category"])
    put(ws, ri, 3, m["months"], fmt=INT)
    put(ws, ri, 4, m["gmv_wan"], fmt=NUM1)
    put(ws, ri, 5, m["comp"], fmt=NUM1)
    put(ws, ri, 6, m["fulfil"], fmt=NUM1)
    put(ws, ri, 7, m["operation"], fmt=NUM1)
    put(ws, ri, 8, m["consumer"], fmt=NUM1)
    put(ws, ri, 9, (f"=ROUND(E{ri}*0.35+F{ri}*0.25+G{ri}*0.2+H{ri}*0.2,2)", m["base_score"]), fmt=NUM2)
    put(ws, ri, 10, (f"=ROUND(SUMIFS('申诉缓冲处理'!$J$4:$J$11,'申诉缓冲处理'!$B$4:$B$11,A{ri}),2)", round(m["appeal_delta"], 2)), fmt=NUM2)
    put(ws, ri, 11, (f"=ROUND(I{ri}+J{ri},2)", m["appeal_score"]), fmt=NUM2)
    put(ws, ri, 12, (f"=ROUND(MIN(ABS(K{ri}-25),ABS(K{ri}-45),ABS(K{ri}-65)),2)", m["boundary_distance"]), fmt=NUM2)
    put(ws, ri, 13, (f"=IF(L{ri}<=1,\"是\",\"否\")", "是" if m["critical"] else "否"))
    put(ws, ri, 14, (f"=ROUND(SUMIFS('临界复核判定'!$J$4:$J$11,'临界复核判定'!$B$4:$B$11,A{ri}),2)", round(m["review_delta"], 2)), fmt=NUM2)
    put(ws, ri, 15, (f"=ROUND(MIN(100,MAX(0,K{ri}+N{ri})),2)", m["final_score"]), fmt=NUM2)
    put(ws, ri, 16, (f"=IF(O{ri}<25,\"S\",IF(O{ri}<45,\"A\",IF(O{ri}<65,\"B\",\"C\")))", m["final_grade"]))
    put(ws, ri, 17, (f"=COUNTIFS('申诉缓冲处理'!$B$4:$B$11,A{ri},'申诉缓冲处理'!$F$4:$F$11,\"申诉缓冲期待终审\")", m["pending_appeals"]), fmt=INT)
    put(ws, ri, 18, m["hard_exclude"], fmt=INT)
    qual_formula = (f"=IF(P{ri}=\"C\",\"不准入\",IF(R{ri}=1,\"不准入\",IF(Q{ri}>0,\"申诉缓冲待终审\","
                    f"IF(P{ri}=\"S\",\"核心准入\",IF(P{ri}=\"A\",\"标准准入\",\"条件准入\")))))")
    put(ws, ri, 19, (qual_formula, m["qualification"]))
    activity_formula = (f"=IF(S{ri}=\"核心准入\",\"主会场核心位+品类会场+新品首发位\",IF(S{ri}=\"标准准入\",\"主会场普通位+品类会场\","
                        f"IF(S{ri}=\"条件准入\",\"仅品类会场+店铺自播位\",IF(S{ri}=\"申诉缓冲待终审\",\"保留申报资格，活动位与资源冻结\",\"无618活动位\"))))")
    put(ws, ri, 20, (activity_formula, m["activity"]))
    package_formula = (f"=IF(S{ri}=\"核心准入\",\"P1全量资源包\",IF(S{ri}=\"标准准入\",\"P2标准资源包\","
                       f"IF(S{ri}=\"条件准入\",\"P3基础资源包\",IF(S{ri}=\"申诉缓冲待终审\",\"暂缓发放\",\"无资源包\"))))")
    put(ws, ri, 21, (package_formula, m["package"]))
    exposure_formula = f"=IF(S{ri}=\"核心准入\",120,IF(S{ri}=\"标准准入\",80,IF(S{ri}=\"条件准入\",30,0)))"
    put(ws, ri, 22, (exposure_formula, m["exposure"]), fmt=NUM1)
    notes = []
    if m["idx"] in APPEAL_BY_IDX:
        notes.append(APPEAL_BY_IDX[m["idx"]]["case_id"])
    if m["critical"]:
        notes.append("临界复核")
    if m["hard_exclude"]:
        notes.append("严重违规硬准出")
    if not notes:
        notes.append("常规核定")
    put(ws, ri, 23, "；".join(notes))
autowidth(ws, [14, 12, 10, 16, 11, 11, 11, 11, 12, 12, 12, 10, 12, 12, 12, 10, 12, 12, 16, 38, 20, 16, 32])
wrap_all(ws, 1)

# ---- Sheet3 等级分布与资格映射 ----
ws = wb.create_sheet("等级分布与资格映射")
ws.cell(row=1, column=1, value=f"{ENTITY} · 等级分布与资格名额校验").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=10)
for c, h in enumerate(["等级", "商家数", "占比", "分数区间", "默认资格", "资格含义"], 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
grade_rows = [
    ("S", "0≤分值<25", "核心准入", "低风险，获得最高活动位与资源包"),
    ("A", "25≤分值<45", "标准准入", "中低风险，获得主会场普通位"),
    ("B", "45≤分值<65", "条件准入", "中高风险，仅品类会场并须整改"),
    ("C", "65≤分值≤100", "不准入", "高风险，移出本届618招商池"),
]
for i, (g, interval, default_q, desc) in enumerate(grade_rows, 4):
    put(ws, i, 1, g)
    put(ws, i, 2, (f"=COUNTIF('商家风险评分明细'!$P$4:$P$45,A{i})", GRADE_CNT[g]), fmt=INT)
    put(ws, i, 3, (f"=B{i}/42", GRADE_CNT[g] / TOTAL_MERCHANTS), fmt=PCT6)
    put(ws, i, 4, interval)
    put(ws, i, 5, default_q)
    put(ws, i, 6, desc)
for c, h in enumerate(["资格分档", "商家数", "占比", "活动位名额上限", "名额占用", "名额余量", "名额校验", "资源包", "单商曝光(万)", "流量释放"], 1):
    put(ws, 11, c, h, bold=True, fill=HDR_FILL)
qual_rows = [
    ("核心准入", 10, "P1全量资源包", 120.0, "立即释放"),
    ("标准准入", 18, "P2标准资源包", 80.0, "立即释放"),
    ("条件准入", 20, "P3基础资源包", 30.0, "整改审核通过后释放"),
    ("申诉缓冲待终审", 2, "暂缓发放", 0.0, "终审后补位"),
    ("不准入", 0, "无资源包", 0.0, "不释放"),
]
for i, (q, quota, pkg, exp, release) in enumerate(qual_rows, 12):
    put(ws, i, 1, q)
    put(ws, i, 2, (f"=COUNTIF('商家风险评分明细'!$S$4:$S$45,A{i})", QUAL_CNT[q]), fmt=INT)
    put(ws, i, 3, (f"=B{i}/42", QUAL_CNT[q] / TOTAL_MERCHANTS), fmt=PCT6)
    put(ws, i, 4, quota, fmt=INT)
    put(ws, i, 5, (f"=B{i}", QUAL_CNT[q]), fmt=INT)
    rem = quota - QUAL_CNT[q] if quota else 0
    put(ws, i, 6, (f"=D{i}-E{i}" if quota else "=0", rem), fmt=INT)
    if quota:
        ok = "通过" if QUAL_CNT[q] <= quota else "失败"
        put(ws, i, 7, (f"=IF(E{i}<=D{i},\"通过\",\"失败\")", ok))
    else:
        put(ws, i, 7, "不适用")
    put(ws, i, 8, pkg)
    put(ws, i, 9, exp, fmt=NUM1)
    put(ws, i, 10, release)
autowidth(ws, [18, 12, 12, 16, 12, 12, 12, 22, 16, 28])
wrap_all(ws, 1)

# ---- Sheet4 临界复核判定 ----
ws = wb.create_sheet("临界复核判定")
ws.cell(row=1, column=1, value=f"{ENTITY} · 临界商家复核判定（触发阈值：距离等级边界≤1.00分）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=12)
review_headers = ["复核ID", "商家ID", "触发边界", "缓冲后分", "临界距离", "复核事项", "证据结论", "复核动作", "复核结论", "复核修正分", "修正后分", "最终等级"]
for c, h in enumerate(review_headers, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
for rr, idx in enumerate(sorted(REVIEW_INPUT), 4):
    m = MERCHANTS[idx - 1]
    rv = REVIEW_INPUT[idx]
    put(ws, rr, 1, f"RV-0524-{rr-3:02d}")
    put(ws, rr, 2, m["merchant_id"])
    put(ws, rr, 3, m["boundary"], fmt=NUM1)
    put(ws, rr, 4, m["appeal_score"], fmt=NUM2)
    put(ws, rr, 5, m["boundary_distance"], fmt=NUM2)
    put(ws, rr, 6, rv["issue"])
    put(ws, rr, 7, rv["conclusion"])
    put(ws, rr, 8, rv["action"])
    put(ws, rr, 9, "修正后跨级" if m["base_grade"] != m["final_grade"] else "未跨级")
    put(ws, rr, 10, rv["delta"], fmt=NUM2)
    put(ws, rr, 11, (f"=ROUND(D{rr}+J{rr},2)", m["final_score"]), fmt=NUM2)
    put(ws, rr, 12, (f"=IF(K{rr}<25,\"S\",IF(K{rr}<45,\"A\",IF(K{rr}<65,\"B\",\"C\")))", m["final_grade"]))
autowidth(ws, [14, 14, 10, 12, 10, 38, 46, 14, 14, 12, 12, 10])
wrap_all(ws, 1)

# ---- Sheet5 申诉缓冲处理 ----
ws = wb.create_sheet("申诉缓冲处理")
ws.cell(row=1, column=1, value=f"{ENTITY} · 申诉缓冲期处理明细（截止{CUTOFF}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=12)
appeal_headers = ["案件ID", "商家ID", "违规严重度", "违规分值", "提交时间", "申诉状态", "剔除比例", "终审/缓冲截止", "处理规则", "申诉调整分", "证据摘要", "缓冲结论"]
for c, h in enumerate(appeal_headers, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
for rr, cse in enumerate(APPEAL_CASES, 4):
    mid = f"M618-{cse['idx']:03d}"
    m = MERCHANTS[cse["idx"] - 1]
    put(ws, rr, 1, cse["case_id"])
    put(ws, rr, 2, mid)
    put(ws, rr, 3, cse["severity"])
    put(ws, rr, 4, cse["points"], fmt=NUM1)
    put(ws, rr, 5, cse["filed"])
    put(ws, rr, 6, cse["status"])
    put(ws, rr, 7, cse["relief"], fmt=PCT2)
    put(ws, rr, 8, cse["decided"])
    put(ws, rr, 9, cse["treatment"])
    put(ws, rr, 10, (f"=ROUND(-D{rr}*0.35*G{rr},2)", cse["delta"]), fmt=NUM2)
    put(ws, rr, 11, cse["issue"])
    if cse["status"] == "申诉缓冲期待终审":
        concl = "资格与资源冻结，终审后补位或回算"
    elif abs(cse["delta"]) > 1e-12:
        concl = f"终审完成，调整分{cse['delta']:.2f}已纳入"
    else:
        concl = "申诉不成立，原分值维持"
    put(ws, rr, 12, concl)
autowidth(ws, [14, 14, 12, 10, 20, 20, 12, 26, 44, 12, 58, 42])
wrap_all(ws, 1)

# ---- Sheet6 资源包与流量扶持 ----
ws = wb.create_sheet("资源包与流量扶持")
ws.cell(row=1, column=1, value=f"{ENTITY} · 618资源包与流量扶持核定").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
for c, h in enumerate(["资格分档", "商家数", "单商曝光(万)", "核定曝光合计(万)", "搜索加权", "消费券平台配比", "活动位", "释放条件", "备注"], 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
res_rows = [
    ("核心准入", 120.0, 1.20, 0.12, "主会场核心位+品类会场+新品首发位", "名单冻结后立即释放", "S级全部占用核心名额"),
    ("标准准入", 80.0, 1.10, 0.08, "主会场普通位+品类会场", "名单冻结后立即释放", "A级全部占用标准名额"),
    ("条件准入", 30.0, 1.00, 0.05, "仅品类会场+店铺自播位", "整改计划审核通过后释放", "B级中非待终审商家"),
    ("申诉缓冲待终审", 0.0, 1.00, 0.0, "保留申报资格，活动位与资源冻结", "终审后按最终等级补位", f"按缓冲后B级暂估潜在补位曝光{PENDING_POTENTIAL_EXPOSURE:.1f}万"),
    ("不准入", 0.0, 0.0, 0.0, "无618活动位", "不释放", "含严重违规硬准出"),
]
res_counts = {q: QUAL_CNT[q] for q, *_ in res_rows}
for rr, (q, exp, sw, cr, act, release, note) in enumerate(res_rows, 4):
    put(ws, rr, 1, q)
    put(ws, rr, 2, (f"=COUNTIF('商家风险评分明细'!$S$4:$S$45,A{rr})", QUAL_CNT[q]), fmt=INT)
    put(ws, rr, 3, exp, fmt=NUM1)
    put(ws, rr, 4, (f"=B{rr}*C{rr}", QUAL_CNT[q] * exp), fmt=NUM1)
    put(ws, rr, 5, sw, fmt=NUM2)
    put(ws, rr, 6, cr, fmt=PCT2)
    put(ws, rr, 7, act)
    put(ws, rr, 8, release)
    put(ws, rr, 9, note)
put(ws, 9, 1, "合计", bold=True)
put(ws, 9, 2, ("=SUM(B4:B8)", TOTAL_MERCHANTS), fmt=INT, bold=True)
put(ws, 9, 3, "—", bold=True)
put(ws, 9, 4, ("=SUM(D4:D8)", TOTAL_EXPOSURE), fmt=NUM1, bold=True)
put(ws, 9, 5, "—", bold=True)
put(ws, 9, 6, "—", bold=True)
put(ws, 9, 7, "—", bold=True)
put(ws, 9, 8, "—", bold=True)
put(ws, 9, 9, "曝光合计不含待终审潜在补位", bold=True)
autowidth(ws, [20, 12, 16, 20, 12, 16, 44, 34, 34])
wrap_all(ws, 1)

# ---- Sheet7 口径与勾稽校验 ----
ws = wb.create_sheet("口径与勾稽校验")
ws.cell(row=1, column=1, value=f"{ENTITY} · 口径与勾稽校验").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
for c, h in enumerate(["校验项", "左侧值", "右侧值", "差异", "结果", "口径说明"], 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
checks = [
    ("商家总数", "=COUNTA('商家风险评分明细'!A4:A45)", TOTAL_MERCHANTS, "=42", TOTAL_MERCHANTS, "报名商家42户"),
    ("等级分布闭合", "=SUM('等级分布与资格映射'!B4:B7)", TOTAL_MERCHANTS, "=42", TOTAL_MERCHANTS, "S+A+B+C=42"),
    ("资格分档闭合", "=SUM('等级分布与资格映射'!B12:B16)", TOTAL_MERCHANTS, "=42", TOTAL_MERCHANTS, "五类资格合计=42"),
    ("申诉案件数", "=COUNTA('申诉缓冲处理'!A4:A11)", len(APPEAL_CASES), "=8", len(APPEAL_CASES), "申诉台账8件"),
    ("待终审申诉数", "=COUNTIF('申诉缓冲处理'!F4:F11,\"申诉缓冲期待终审\")", len(PENDING_IDX), "=2", len(PENDING_IDX), "M618-022与M618-028"),
    ("临界复核台账数", "=COUNTA('临界复核判定'!A4:A11)", len(REVIEW_INPUT), "=8", len(REVIEW_INPUT), "复核台账8户"),
    ("临界触发数", "=COUNTIF('商家风险评分明细'!M4:M45,\"是\")", len(REVIEW_INPUT), "=8", len(REVIEW_INPUT), "明细表触发数=复核台账数"),
    ("核心名额占用", "=COUNTIF('商家风险评分明细'!S4:S45,\"核心准入\")", QUAL_CNT["核心准入"], "=10", QUOTAS["核心准入"], "核心准入不超过10户；差异列为名额余量", "le"),
    ("标准名额占用", "=COUNTIF('商家风险评分明细'!S4:S45,\"标准准入\")", QUAL_CNT["标准准入"], "=18", QUOTAS["标准准入"], "标准准入不超过18户；差异列为名额余量", "le"),
    ("条件名额占用", "=COUNTIF('商家风险评分明细'!S4:S45,\"条件准入\")", QUAL_CNT["条件准入"], "=20", QUOTAS["条件准入"], "条件准入不超过20户；差异列为名额余量", "le"),
    ("曝光合计", "='资源包与流量扶持'!D9", TOTAL_EXPOSURE, "=SUM('商家风险评分明细'!V4:V45)", TOTAL_EXPOSURE, "核定曝光合计闭合"),
]
row = 4
for item in checks:
    name, lf, lv, rf, rv, note = item[:6]
    mode = item[6] if len(item) > 6 else "eq"
    put(ws, row, 1, name)
    put(ws, row, 2, (lf, lv), fmt=NUM2 if isinstance(lv, float) else INT)
    put(ws, row, 3, (rf, rv), fmt=NUM2 if isinstance(rv, float) else INT)
    if mode == "le":
        diff = rv - lv
        put(ws, row, 4, (f"=C{row}-B{row}", diff), fmt=INT)
        put(ws, row, 5, (f"=IF(B{row}<=C{row},\"通过\",\"失败\")", "通过"))
    else:
        put(ws, row, 4, (f"=B{row}-C{row}", round(lv - rv, 8)), fmt=NUM2)
        put(ws, row, 5, (f"=IF(ABS(D{row})<0.000001,\"通过\",\"失败\")", "通过"))
    put(ws, row, 6, note)
    row += 1
autowidth(ws, [24, 22, 22, 14, 12, 64])
wrap_all(ws, 1)

# 保存交付物并回读验证公式缓存
deliverable_name = "618大促商家风险等级与资格核定报告.xlsx"
formula_cell_count = len(FORMULA_CACHE)
expected_copy = dict(FORMULA_EXPECTED)
deliverable_path = os.path.join(DEL, deliverable_name)
save_with_cache(wb, deliverable_path)

wbv = openpyxl.load_workbook(deliverable_path, data_only=True, read_only=False)
readback_errors = []
for (sname, coord), exp in expected_copy.items():
    got = wbv[sname][coord].value
    if isinstance(exp, (int, float)) and not isinstance(exp, bool):
        try:
            ok = got is not None and abs(float(got) - float(exp)) <= 1e-8
        except Exception:
            ok = False
    else:
        ok = got == exp
    if not ok:
        readback_errors.append(dict(sheet=sname, cell=coord, expected=exp, got=got))
assert not readback_errors, readback_errors[:10]
print(f"deliverable done; formula_cache={formula_cell_count}; readback_errors=0")

# ============================================================
# 九、禁用品牌词扫描与 stats.json
# ============================================================
def forbidden_terms():
    return ["朵" + "芽", "Doo" + "ya", "乐购" + "优品"]


def scan_xlsx_forbidden(paths):
    hits = []
    terms = forbidden_terms()
    for path in paths:
        with zipfile.ZipFile(path, "r") as zf:
            for name in zf.namelist():
                if not name.endswith((".xml", ".rels")):
                    continue
                text = zf.read(name).decode("utf-8", errors="ignore")
                for term in terms:
                    if term in text:
                        hits.append((path, name, term))
    return hits


xlsx_paths = [os.path.join(ATT, p) for p in sorted(os.listdir(ATT)) if p.endswith(".xlsx")]
xlsx_paths += [deliverable_path]
brand_hits = scan_xlsx_forbidden(xlsx_paths)
assert not brand_hits, brand_hits

stats = dict(
    tid=TID,
    entity=ENTITY,
    company=COMPANY,
    scenario="618大促资格核定专项",
    asof=CUTOFF,
    window=dict(start=WINDOW_START.isoformat(), end=WINDOW_END.isoformat(), days=(WINDOW_END - WINDOW_START).days + 1),
    model=dict(weights=WEIGHTS, boundaries=GRADE_BOUNDARIES, critical_distance=CRITICAL_DISTANCE,
               violation_points=VIOLATION_POINTS, chain="基础分→申诉调整→缓冲后分→临界复核修正→最终等级→资格映射"),
    merchants=dict(total=TOTAL_MERCHANTS,
                   base_grade_counts=dict(sorted(BASE_GRADE_CNT.items())),
                   appeal_grade_counts=dict(sorted(APPEAL_GRADE_CNT.items())),
                   final_grade_counts=dict(sorted(GRADE_CNT.items())),
                   qualification_counts=dict(sorted(QUAL_CNT.items()))),
    appeal=dict(cases=len(APPEAL_CASES), pending=len(PENDING_IDX), nonzero_adjustments=len(NONZERO_APPEAL),
                relief_points_total=TOTAL_APPEAL_RELIEF,
                pending_merchants=[f"M618-{i:03d}" for i in sorted(PENDING_IDX)],
                case_deltas={c["case_id"]: c["delta"] for c in APPEAL_CASES}),
    review=dict(candidates=len(REVIEW_INPUT), nonzero_corrections=len(NONZERO_REVIEW),
                correction_total=round(sum(REVIEW_INPUT[i]["delta"] for i in REVIEW_INPUT), 2),
                candidate_merchants=[f"M618-{i:03d}" for i in sorted(REVIEW_INPUT)],
                net_grade_change_merchants=[m["merchant_id"] for m in NET_GRADE_CHANGE],
                appeal_grade_change_merchants=[m["merchant_id"] for m in APPEAL_GRADE_CHANGE]),
    qualification=dict(quotas=QUOTAS,
                       core_count=QUAL_CNT["核心准入"], standard_count=QUAL_CNT["标准准入"],
                       conditional_count=QUAL_CNT["条件准入"], pending_count=QUAL_CNT["申诉缓冲待终审"],
                       rejected_count=QUAL_CNT["不准入"],
                       exposure_total_wan=TOTAL_EXPOSURE,
                       pending_potential_exposure_wan=PENDING_POTENTIAL_EXPOSURE,
                       hard_excluded=[m["merchant_id"] for m in MERCHANTS if m["hard_exclude"] == 1]),
    inputs=[dict(merchant_id=m["merchant_id"], category=m["category"], months=m["months"], gmv_wan=m["gmv_wan"],
                 comp=m["comp"], fulfil=m["fulfil"], operation=m["operation"], consumer=m["consumer"],
                 base_score=m["base_score"], appeal_delta=m["appeal_delta"], appeal_score=m["appeal_score"],
                 boundary=m["boundary"], boundary_distance=m["boundary_distance"], critical=m["critical"],
                 review_delta=m["review_delta"], final_score=m["final_score"], final_grade=m["final_grade"],
                 qualification=m["qualification"], exposure=m["exposure"]) for m in MERCHANTS],
    validation=dict(
        grade_count_sum=sum(GRADE_CNT.values()),
        qualification_count_sum=sum(QUAL_CNT.values()),
        appeal_cases=len(APPEAL_CASES),
        pending_cases=len(PENDING_IDX),
        review_candidates=len(REVIEW_INPUT),
        category_count_sum=sum(cat_cnt.values()),
        formula_cells=formula_cell_count,
        cached_formula_cells=formula_cell_count,
        readback_errors=len(readback_errors),
        forbidden_brand_hits=len(brand_hits),
    ),
    deliverable=dict(file=deliverable_name, sheets=7),
)
# 计数闭合断言：任何分项合计不等于总数即失败。
assert stats["validation"]["grade_count_sum"] == TOTAL_MERCHANTS
assert stats["validation"]["qualification_count_sum"] == TOTAL_MERCHANTS
assert stats["validation"]["category_count_sum"] == TOTAL_MERCHANTS
assert stats["validation"]["appeal_cases"] == 8
assert stats["validation"]["pending_cases"] == 2
assert stats["validation"]["review_candidates"] == 8
assert stats["validation"]["readback_errors"] == 0
assert stats["validation"]["forbidden_brand_hits"] == 0
assert abs(sum(WEIGHTS.values()) - 1.0) < 1e-12
assert abs(sum(m["exposure"] for m in MERCHANTS) - TOTAL_EXPOSURE) < 1e-9

with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)
print("stats.json written")
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
print("summary:", json.dumps(stats["merchants"], ensure_ascii=False), json.dumps(stats["appeal"], ensure_ascii=False), json.dumps(stats["review"], ensure_ascii=False))
