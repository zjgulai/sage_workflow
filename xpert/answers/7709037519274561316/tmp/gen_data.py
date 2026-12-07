#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037519274561316 品牌定位与传播规划工作流 > 定义品牌目标受众（P2，meta_hit=false）
场景：棉朵BloomBaby 拓展婴童出行品类（推车/安全座椅/背带），定义增量受众、
      分析纸尿裤老客迁移、识别一二线与下沉市场差异，并输出受众规模、优先级和预算配置。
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

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037519274561316"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
BATCH = "2026婴童出行品类拓展"
CATEGORY_SCOPE = "推车/安全座椅/背带"
AS_OF_DATE = date(2026, 3, 31)
OBS_START = date(2025, 9, 1)
MIGRATION_CUTOFF = OBS_START + timedelta(days=180)
OBS_END = date(2026, 3, 31)
LAUNCH_BUDGET_WAN = Decimal("120.00")
HIGH_TIER = "一二线"
LOW_TIER = "下沉市场"
OLD_SOURCE = "纸尿裤老客"
NEW_SOURCE = "品类新客"
REGIONS = ["华东", "华南", "华北", "中西部"]
PRIORITIES = ["P0", "P1", "P2", "P3"]

# ============================================================
# 一、样式、公式缓存与通用写表工具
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
RATIO6_FMT = "0.000000"
PCT6_FMT = "0.000000%"


def D(x):
    return Decimal(str(x))


def q2(x):
    return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q6(x):
    return D(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


def ratio6(a, b):
    return q6(D(a) / D(b)) if b else Decimal("0.000001") * 0


def xlq(text):
    return str(text).replace('"', '""')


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
# 二、受众细分规则、区域基盘与 deterministic 样本生成
# ============================================================
SEGMENTS = [
    dict(code="M1", name="高线老客·自驾安全座椅迁移", source=OLD_SOURCE, tier=HIGH_TIER,
         scenario="自驾长途", product="安全座椅", migration_category="安全座椅", quota=12, qualified_target=9,
         benchmark_price=Decimal("2200"), intent_base=79,
         definition="一二线纸尿裤老客中，孩子0-3岁、家庭高频自驾且尚未完成品牌出行品类迁移的安全座椅高意向家庭。",
         need="ISOFIX稳固安装、侧撞防护、适龄段清晰和安装复核服务。",
         barrier="担心安装错误、占车空间和安全认证信息不对称。",
         strategy="CRM纸尿裤复购节点触达+安全座椅安装内容+门店安装体验预约。"),
    dict(code="M2", name="高线老客·城市轻便推车迁移", source=OLD_SOURCE, tier=HIGH_TIER,
         scenario="城市通勤", product="轻便推车", migration_category="推车", quota=10, qualified_target=7,
         benchmark_price=Decimal("1300"), intent_base=76,
         definition="一二线纸尿裤老客中，以地铁、商场、社区通勤为主，追求轻量折叠和单手收纳的推车迁移家庭。",
         need="轻量折叠、单手收车、避震和可登机尺寸。",
         barrier="担心推车笨重、楼道/车尾箱收纳困难和重复购买。",
         strategy="老客私域推送折叠演示短视频+以旧换新权益+线下折叠挑战。"),
    dict(code="M3", name="下沉老客·推车升级迁移", source=OLD_SOURCE, tier=LOW_TIER,
         scenario="装备升级", product="升级推车", migration_category="推车", quota=12, qualified_target=8,
         benchmark_price=Decimal("1500"), intent_base=72,
         definition="下沉市场纸尿裤老客中，已有基础推车但存在避震、耐用、双向乘坐等升级需求的家庭。",
         need="耐用避震、双向乘坐、大轮通过性和售后维修便利。",
         barrier="价格敏感、担心升级幅度不足和县域售后半径长。",
         strategy="纸尿裤高复购老客分层券+升级对比内容+县域母婴店试用。"),
    dict(code="M4", name="下沉老客·背带便携迁移", source=OLD_SOURCE, tier=LOW_TIER,
         scenario="祖辈便携", product="背带", migration_category="背带", quota=10, qualified_target=6,
         benchmark_price=Decimal("700"), intent_base=68,
         definition="下沉市场纸尿裤老客中，祖辈协同照护、短距离高频抱娃出行，需要省力背带的家庭。",
         need="腰椎分压、透气、易穿脱和祖辈可理解的使用说明。",
         barrier="担心闷热、穿戴复杂和低价替代品质量参差。",
         strategy="老客社群短视频教学+祖辈试用装体验+纸尿裤订单随箱券。"),
    dict(code="N1", name="高线新客·自驾安全首购", source=NEW_SOURCE, tier=HIGH_TIER,
         scenario="自驾长途", product="安全座椅", migration_category="安全座椅", quota=20, qualified_target=13,
         benchmark_price=Decimal("2400"), intent_base=77,
         definition="一二线非纸尿裤老客中，私家车渗透高、节假日跨城自驾频繁、首次形成安全座椅品牌需求的家庭。",
         need="权威认证、分龄选购、安装服务和碰撞安全证据。",
         barrier="安全标准认知分散、价格高且担心孩子拒坐。",
         strategy="搜索电商安全认证内容+汽车品牌/母婴门店联合体验+专家直播答疑。"),
    dict(code="N2", name="高线新客·城市通勤首购", source=NEW_SOURCE, tier=HIGH_TIER,
         scenario="城市通勤", product="轻便推车", migration_category="推车", quota=18, qualified_target=11,
         benchmark_price=Decimal("1400"), intent_base=74,
         definition="一二线非纸尿裤老客中，以城市公共交通、商场和社区高频通勤为主，首次购买轻便推车的家庭。",
         need="轻量化、折叠效率、避震、颜值和收纳体积。",
         barrier="同质化严重、线上参数难以感知真实重量。",
         strategy="短视频实测重量/折叠+核心城市快闪体验+搜索词承接。"),
    dict(code="N3", name="下沉新客·县域自驾首购", source=NEW_SOURCE, tier=LOW_TIER,
         scenario="县域自驾", product="安全座椅", migration_category="安全座椅", quota=16, qualified_target=9,
         benchmark_price=Decimal("1800"), intent_base=70,
         definition="下沉市场非纸尿裤老客中，县域/乡镇私家车出行增加、逢年过节长途返乡，需要首购安全座椅的家庭。",
         need="基础安全防护、安装简单、适配车型广和可承受价格。",
         barrier="使用频率感知低、价格敏感、长辈认为抱坐即可。",
         strategy="县域门店演示+拼车/返乡场景内容+分期与组合价。"),
    dict(code="N4", name="下沉新客·乡镇多用首购", source=NEW_SOURCE, tier=LOW_TIER,
         scenario="乡镇多用", product="背带", migration_category="背带", quota=22, qualified_target=12,
         benchmark_price=Decimal("800"), intent_base=68,
         definition="下沉市场非纸尿裤老客中，乡镇短途、赶集、农活/家务与带娃并行，需要背带优先且兼顾入门推车的家庭。",
         need="省力、透气、耐脏、多场景切换和清晰尺码。",
         barrier="低价白牌替代、质量信任不足和线上尺码不准。",
         strategy="县域母婴店陈列+本地生活短视频+背带/推车组合试用。"),
]
SEGMENT_BY_CODE = {s["code"]: s for s in SEGMENTS}
assert len(SEGMENTS) == 8
assert sum(s["quota"] for s in SEGMENTS) == 120


def classify_sample(row):
    src, tier, sc = row["source"], row["tier"], row["scenario"]
    if src == OLD_SOURCE:
        if tier == HIGH_TIER:
            return {"自驾长途": "M1", "城市通勤": "M2"}.get(sc, "非目标")
        return {"装备升级": "M3", "祖辈便携": "M4"}.get(sc, "非目标")
    if tier == HIGH_TIER:
        return {"自驾长途": "N1", "城市通勤": "N2"}.get(sc, "非目标")
    return {"县域自驾": "N3", "乡镇多用": "N4"}.get(sc, "非目标")


def sample_flags(row):
    equipment_gap = row["equipment_status"] != "装备齐全"
    high_intent = row["intent_score"] >= 70
    digital = row["content_preference"] != "线下门店"
    reachable = row["store_reachable"] == "是" or digital
    qualified = equipment_gap and high_intent and reachable
    return dict(equipment_gap=equipment_gap, high_intent=high_intent, digital=digital,
                reachable=reachable, qualified=qualified)


def pick(seq, idx):
    return seq[idx % len(seq)]


def make_sample_rows():
    rows = []
    rng = random.Random(20260318)
    for si, seg in enumerate(SEGMENTS):
        for j in range(seg["quota"]):
            qualified = j < seg["qualified_target"]
            variation = ((j * 7 + si * 3) % 13) - 6
            if qualified:
                intent = max(70, min(95, seg["intent_base"] + variation))
            else:
                failure = (j - seg["qualified_target"] + si) % 3
                if failure == 0:
                    intent = 52 + ((j * 5 + si) % 15)
                else:
                    intent = max(70, min(92, seg["intent_base"] + variation))
            if not qualified and failure == 1:
                equipment = "装备齐全"
            elif seg["migration_category"] == "安全座椅":
                equipment = pick(["有推车无安全座椅", "无出行装备", "有背带无安全座椅"], j + si)
            elif seg["code"] == "M3":
                equipment = "基础推车待升级"
            elif seg["migration_category"] == "推车":
                equipment = pick(["无出行装备", "有背带无推车", "基础推车待升级"], j + si)
            else:
                equipment = pick(["有推车无背带", "无出行装备", "简易腰凳待升级"], j + si)

            if not qualified and failure == 2:
                content_pref = "线下门店"
                store_reachable = "否"
            else:
                if seg["tier"] == HIGH_TIER:
                    content_pref = pick(["短视频", "母婴社区", "搜索电商", "社群私域", "短视频"], j + si)
                    store_reachable = "是" if (j + si) % 3 else "否"
                else:
                    content_pref = pick(["短视频", "母婴社区", "线下门店", "社群私域", "搜索电商"], j + si)
                    store_reachable = "是" if (j + si) % 2 == 0 or content_pref == "线下门店" else "否"

            child_ranges = {
                "安全座椅": (3, 36), "轻便推车": (6, 30), "升级推车": (12, 36), "背带": (3, 18),
            }
            lo, hi = child_ranges[seg["product"]] if seg["product"] in child_ranges else (3, 24)
            child_age = lo + ((j * 5 + si * 2) % (hi - lo + 1))
            high = seg["tier"] == HIGH_TIER
            income = pick(["2万以上", "1.2-2万", "0.8-1.2万"], j + si) if high else pick(["0.8-1.2万", "0.5-0.8万", "1.2-2万"], j + si)
            if seg["migration_category"] == "安全座椅":
                car_owner = "是" if (j + si) % 5 else "否"
                trips = 5 + ((j + si) % 5)
            else:
                car_owner = "是" if (j + si) % 3 == 0 else "否"
                trips = 4 + ((j * 2 + si) % 6)
            tier_factor = Decimal("1.10") if high else Decimal("0.90")
            price_factor = Decimal("0.86") + Decimal((j * 5 + si * 2) % 8) * Decimal("0.05")
            price_ceiling = int((seg["benchmark_price"] * tier_factor * price_factor / Decimal("50")).quantize(Decimal("1"), rounding=ROUND_HALF_UP) * Decimal("50"))
            sensitivity_base = 48 if high else 68
            price_sensitivity = min(95, max(20, sensitivity_base + ((j * 7 + si) % 21) - 10))
            safety_awareness = pick(["高", "中", "中", "低"], j + si) if high or seg["migration_category"] == "安全座椅" else pick(["中", "低", "中", "高"], j + si)
            city_type = pick(["一线", "二线"], j + si) if high else pick(["三线", "县域乡镇"], j + si)
            rows.append(dict(
                region=pick(REGIONS, j + si), tier=seg["tier"], city_type=city_type, source=seg["source"],
                child_age=child_age, income_band=income, car_owner=car_owner, trips_per_week=trips,
                scenario=seg["scenario"], equipment_status=equipment, product_preference=seg["product"],
                intent_score=intent, price_ceiling=price_ceiling, price_sensitivity=price_sensitivity,
                safety_awareness=safety_awareness, content_preference=content_pref,
                store_reachable=store_reachable, evidence_topic=seg["need"].split("、")[0],
                segment_truth=seg["code"],
            ))
    rng.shuffle(rows)
    for i, row in enumerate(rows, 1):
        row["sample_id"] = f"HB26-{i:03d}"
    # 恰压线判例：第一条 N2 合格样本购买意愿为70分。
    for row in rows:
        if row["segment_truth"] == "N2" and sample_flags(row)["qualified"]:
            row["intent_score"] = 70
            break
    return rows


sample_rows = make_sample_rows()
assert len(sample_rows) == 120
assert all(classify_sample(r) == r["segment_truth"] for r in sample_rows)

# ============================================================
# 三、纸尿裤老客迁移观察样本生成
# ============================================================
def migration_band(score):
    return "高" if score >= 70 else "中" if score >= 50 else "低"


def build_migration_rows():
    rng = random.Random(20250901)
    tier_specs = {
        HIGH_TIER: dict(
            affinity_quotas={"安全座椅": 20, "推车": 16, "背带": 12},
            migrated_by_affinity={"安全座椅": 9, "推车": 7, "背带": 3},
            band_plan={"高": (24, 15), "中": (16, 4), "低": (8, 0)},
        ),
        LOW_TIER: dict(
            affinity_quotas={"安全座椅": 12, "推车": 20, "背带": 16},
            migrated_by_affinity={"安全座椅": 3, "推车": 5, "背带": 4},
            band_plan={"高": (18, 8), "中": (18, 3), "低": (12, 1)},
        ),
    }
    rows = []
    late_boundary_used = False
    exact_180_used = False
    for tier, spec in tier_specs.items():
        slots = []
        for affinity, count in spec["affinity_quotas"].items():
            for _ in range(count):
                slots.append({"tier": tier, "affinity": affinity, "want_migrated": False})
        by_aff = defaultdict(list)
        for slot in slots:
            by_aff[slot["affinity"]].append(slot)
        for affinity, need in spec["migrated_by_affinity"].items():
            rng.shuffle(by_aff[affinity])
            for slot in by_aff[affinity][:need]:
                slot["want_migrated"] = True
        remaining_migrated = [s for s in slots if s["want_migrated"]]
        remaining_non = [s for s in slots if not s["want_migrated"]]
        rng.shuffle(remaining_migrated)
        rng.shuffle(remaining_non)
        for band in ["高", "中", "低"]:
            total_need, migrated_need = spec["band_plan"][band]
            chosen = []
            for _ in range(migrated_need):
                chosen.append(remaining_migrated.pop())
            for _ in range(total_need - migrated_need):
                chosen.append(remaining_non.pop())
            for slot in chosen:
                slot["band"] = band
        assert not remaining_migrated and not remaining_non
        rng.shuffle(slots)

        for j, slot in enumerate(slots):
            band = slot["band"]
            if band == "高":
                score = 72 + ((j * 5 + (0 if tier == HIGH_TIER else 3)) % 21)
                engagement = 72 + ((j * 7 + 2) % 24)
                diaper_orders = 6 + ((j + 2) % 5)
                browsing = 4 + ((j * 2 + 1) % 7)
                clicks = 8 + ((j * 3) % 12)
            elif band == "中":
                score = 52 + ((j * 5 + (1 if tier == HIGH_TIER else 4)) % 17)
                engagement = 50 + ((j * 7 + 1) % 21)
                diaper_orders = 4 + ((j + 1) % 4)
                browsing = 1 + ((j * 2) % 4)
                clicks = 3 + ((j * 3) % 7)
            else:
                score = 28 + ((j * 5 + (2 if tier == HIGH_TIER else 5)) % 20)
                engagement = 28 + ((j * 7 + 4) % 21)
                diaper_orders = 1 + (j % 4)
                browsing = j % 2
                clicks = j % 4
            if tier == HIGH_TIER and band == "高" and score < 70:
                score = 70
            if band == "高" and not any(r.get("propensity_score") == 70 for r in rows):
                score = 70
            diaper_spend = diaper_orders * (118 if tier == HIGH_TIER else 96) + ((j * 37) % 160)
            child_age = 3 + ((j * 5 + (2 if tier == HIGH_TIER else 7)) % 31)
            car_owner = "是" if slot["affinity"] == "安全座椅" or (j % 3 == 0) else "否"
            trips = 3 + ((j * 2) % 7)
            equipment_gap = "是" if (j % 5 != 0 or slot["want_migrated"]) else "否"
            order_date = None
            first_category = ""
            order_amount = None
            if slot["want_migrated"]:
                interval = 24 + ((j * 11 + (5 if tier == HIGH_TIER else 13)) % 145)
                if not exact_180_used:
                    interval = 180
                    exact_180_used = True
                order_date = OBS_START + timedelta(days=interval)
                first_category = slot["affinity"]
                base = {"安全座椅": 1800, "推车": 950, "背带": 420}[slot["affinity"]]
                step = {"安全座椅": 90, "推车": 65, "背带": 45}[slot["affinity"]]
                order_amount = base + ((j * 3 + len(first_category)) % 8) * step
            elif not late_boundary_used and tier == LOW_TIER and band == "低":
                order_date = OBS_START + timedelta(days=181)
                first_category = slot["affinity"]
                order_amount = {"安全座椅": 1680, "推车": 990, "背带": 430}[slot["affinity"]]
                late_boundary_used = True
            rows.append(dict(
                region=pick(REGIONS, j + (0 if tier == HIGH_TIER else 1)), tier=tier,
                city_type=pick(["一线", "二线"], j) if tier == HIGH_TIER else pick(["三线", "县域乡镇"], j),
                child_age=child_age, diaper_orders=diaper_orders, diaper_spend=diaper_spend,
                engagement=engagement, content_clicks=clicks, car_owner=car_owner,
                trips_per_week=trips, equipment_gap=equipment_gap, affinity=slot["affinity"],
                browse_count=browsing, propensity_score=score, obs_start=OBS_START,
                first_order_date=order_date, obs_end=OBS_END, first_category=first_category,
                order_amount=order_amount, want_migrated=slot["want_migrated"],
            ))
    assert exact_180_used and late_boundary_used
    rng.shuffle(rows)
    for i, row in enumerate(rows, 1):
        row["customer_id"] = f"CRM26-{i:03d}"
    return rows


migration_rows = build_migration_rows()
assert len(migration_rows) == 96


def migration_interval(row):
    if not row["first_order_date"]:
        return 9999
    return (row["first_order_date"] - row["obs_start"]).days


def migrated_180(row):
    return bool(row["first_order_date"]) and migration_interval(row) <= 180


# ============================================================
# 四、区域基盘、定性证据与派生指标
# ============================================================
MARKET_ROWS = []
_market_seed = [
    ("华东", HIGH_TIER, OLD_SOURCE, "8.60", "1.08", 88, 91, 86, 52, 78),
    ("华南", HIGH_TIER, OLD_SOURCE, "6.40", "1.04", 84, 89, 84, 55, 75),
    ("华北", HIGH_TIER, OLD_SOURCE, "5.20", "0.98", 81, 86, 79, 57, 72),
    ("中西部", HIGH_TIER, OLD_SOURCE, "7.80", "1.00", 76, 84, 74, 61, 69),
    ("华东", HIGH_TIER, NEW_SOURCE, "22.50", "1.08", 88, 91, 86, 52, 78),
    ("华南", HIGH_TIER, NEW_SOURCE, "17.20", "1.04", 84, 89, 84, 55, 75),
    ("华北", HIGH_TIER, NEW_SOURCE, "13.80", "0.98", 81, 86, 79, 57, 72),
    ("中西部", HIGH_TIER, NEW_SOURCE, "18.60", "1.00", 76, 84, 74, 61, 69),
    ("华东", LOW_TIER, OLD_SOURCE, "7.40", "1.00", 69, 78, 68, 72, 66),
    ("华南", LOW_TIER, OLD_SOURCE, "5.80", "0.96", 66, 75, 65, 75, 63),
    ("华北", LOW_TIER, OLD_SOURCE, "4.90", "0.92", 61, 71, 62, 78, 60),
    ("中西部", LOW_TIER, OLD_SOURCE, "9.30", "1.06", 64, 73, 70, 74, 58),
    ("华东", LOW_TIER, NEW_SOURCE, "24.80", "1.00", 69, 78, 68, 72, 66),
    ("华南", LOW_TIER, NEW_SOURCE, "19.60", "0.96", 66, 75, 65, 75, 63),
    ("华北", LOW_TIER, NEW_SOURCE, "15.40", "0.92", 61, 71, 62, 78, 60),
    ("中西部", LOW_TIER, NEW_SOURCE, "31.20", "1.06", 64, 73, 70, 74, 58),
]
for region, tier, source, base, coef, offline, digital, car_idx, price_idx, competition in _market_seed:
    MARKET_ROWS.append(dict(region=region, tier=tier, source=source, base_wan=D(base), demand_coef=D(coef),
                            offline_index=offline, digital_index=digital, car_index=car_idx,
                            price_sensitive_index=price_idx, competition_index=competition))
assert len(MARKET_ROWS) == 16
market_lookup = {(r["region"], r["tier"], r["source"]): r for r in MARKET_ROWS}

EVIDENCE_QUOTAS = {"M1": 4, "M2": 4, "M3": 3, "M4": 3, "N1": 8, "N2": 7, "N3": 6, "N4": 9}
EVIDENCE_TYPES = ["深度访谈", "焦点小组", "门店观察", "社群讨论", "售后工单", "电商评论"]
BARRIERS = {
    "M1": "安装信任和旧客权益感知不足", "M2": "轻便参数难以线上感知",
    "M3": "升级价值与县域售后顾虑", "M4": "低价替代和穿戴学习成本",
    "N1": "认证信息分散和首购价格高", "N2": "同质化严重和真实重量不可感知",
    "N3": "使用频率感知低和长辈观念阻力", "N4": "低价白牌替代和尺码信任不足",
}

def make_evidence_rows():
    rows = []
    seq = 1
    for seg in SEGMENTS:
        for j in range(EVIDENCE_QUOTAS[seg["code"]]):
            rows.append(dict(
                evidence_id=f"EV26-{seq:03d}", evidence_type=pick(EVIDENCE_TYPES, j + seq),
                region=pick(REGIONS, j + seq), tier=seg["tier"], source=seg["source"], scenario=seg["scenario"],
                pain_point=seg["need"], trigger=seg["definition"].split("，")[0],
                barrier=BARRIERS[seg["code"]],
                quote=f"受访者围绕{seg['scenario']}反复提到{seg['need'].split('、')[0]}，购买前最大阻碍是{BARRIERS[seg['code']]}。",
                segment_truth=seg["code"],
            ))
            seq += 1
    return rows


evidence_rows = make_evidence_rows()
assert len(evidence_rows) == sum(EVIDENCE_QUOTAS.values()) == 44
evidence_counts = Counter(r["segment_truth"] for r in evidence_rows)

sample_by_segment = defaultdict(list)
for row in sample_rows:
    row["derived_segment"] = classify_sample(row)
    row["flags"] = sample_flags(row)
    sample_by_segment[row["derived_segment"]].append(row)

cell_sample_totals = Counter()
for seg in SEGMENTS:
    cell_sample_totals[(seg["tier"], seg["source"])] += seg["quota"]

# 迁移指标。
for row in migration_rows:
    row["interval_days"] = migration_interval(row)
    row["migrated"] = migrated_180(row)
    row["band"] = migration_band(row["propensity_score"])
    row["nonmigrated_high_potential"] = (not row["migrated"]) and row["band"] == "高"

migration_total = len(migration_rows)
migrated_total = sum(1 for r in migration_rows if r["migrated"])
migration_rate = ratio6(migrated_total, migration_total)
tier_migration = {}
for tier in (HIGH_TIER, LOW_TIER):
    subset = [r for r in migration_rows if r["tier"] == tier]
    mig = sum(1 for r in subset if r["migrated"])
    tier_migration[tier] = dict(total=len(subset), migrated=mig, rate=ratio6(mig, len(subset)))
band_migration = {}
for band in ["高", "中", "低"]:
    subset = [r for r in migration_rows if r["band"] == band]
    mig = sum(1 for r in subset if r["migrated"])
    band_migration[band] = dict(total=len(subset), migrated=mig, rate=ratio6(mig, len(subset)))
assert [(band_migration[b]["total"], band_migration[b]["migrated"]) for b in ["高", "中", "低"]] == [(42, 23), (34, 7), (20, 1)]
category_migrated_counts = Counter(r["first_category"] for r in migration_rows if r["migrated"])
assert category_migrated_counts == {"安全座椅": 12, "推车": 12, "背带": 7}
category_tier_totals = Counter((r["tier"], r["affinity"]) for r in migration_rows)
category_tier_migrated = Counter((r["tier"], r["affinity"]) for r in migration_rows if r["migrated"])
nonmigrated_high_total = sum(1 for r in migration_rows if r["nonmigrated_high_potential"])
avg_migration_days = q2(D(sum(r["interval_days"] for r in migration_rows if r["migrated"])) / D(migrated_total))
exact_180_count = sum(1 for r in migration_rows if r["interval_days"] == 180 and r["migrated"])
late_181_count = sum(1 for r in migration_rows if r["interval_days"] == 181 and not r["migrated"])
assert exact_180_count >= 1 and late_181_count >= 1

# 区域×细分规模：先算区域行并保留2位，细分规模为区域行自下而上求和。
region_segment_rows = []
sample_metrics = {}
for seg in SEGMENTS:
    rows = sample_by_segment[seg["code"]]
    n = len(rows)
    qn = sum(1 for r in rows if r["flags"]["qualified"])
    assert n == seg["quota"] and qn == seg["qualified_target"]
    sample_metrics[seg["code"]] = dict(
        sample_count=n, qualified_count=qn, qualified_rate=ratio6(qn, n),
        avg_intent=q2(D(sum(r["intent_score"] for r in rows)) / D(n)),
        high_intent_rate=ratio6(sum(1 for r in rows if r["flags"]["high_intent"]), n),
        equipment_gap_rate=ratio6(sum(1 for r in rows if r["flags"]["equipment_gap"]), n),
        reachable_rate=ratio6(sum(1 for r in rows if r["flags"]["reachable"]), n),
        digital_rate=ratio6(sum(1 for r in rows if r["flags"]["digital"]), n),
        avg_price=q2(D(sum(r["price_ceiling"] for r in rows)) / D(n)),
    )
    cell_total = cell_sample_totals[(seg["tier"], seg["source"])]
    share = ratio6(n, cell_total)
    qual_rate = sample_metrics[seg["code"]]["qualified_rate"]
    for region in REGIONS:
        mk = market_lookup[(region, seg["tier"], seg["source"])]
        raw_size = mk["base_wan"] * share * qual_rate * mk["demand_coef"]
        size = q2(raw_size)
        region_segment_rows.append(dict(
            region=region, tier=seg["tier"], source=seg["source"], code=seg["code"], name=seg["name"],
            product=seg["product"], base_wan=mk["base_wan"], demand_coef=mk["demand_coef"],
            sample_count=n, cell_sample_total=cell_total, qualified_count=qn,
            share=share, qualified_rate=qual_rate, size_wan=size,
            car_index=mk["car_index"], price_sensitive_index=mk["price_sensitive_index"],
            competition_index=mk["competition_index"],
        ))

segment_sizes = {code: sum(r["size_wan"] for r in region_segment_rows if r["code"] == code) for code in SEGMENT_BY_CODE}
max_segment_size = max(segment_sizes.values())
migration_rates_for_segments = {}
for seg in SEGMENTS:
    if seg["source"] == OLD_SOURCE:
        key = (seg["tier"], seg["migration_category"])
        migration_rates_for_segments[seg["code"]] = ratio6(category_tier_migrated[key], category_tier_totals[key])
    else:
        migration_rates_for_segments[seg["code"]] = Decimal("0")
max_migration_rate = max(migration_rates_for_segments[c] for c in ["M1", "M2", "M3", "M4"])
max_new_evidence = max(evidence_counts[c] for c in ["N1", "N2", "N3", "N4"])

segment_metrics = {}
for seg in SEGMENTS:
    code = seg["code"]
    sm = sample_metrics[code]
    size = segment_sizes[code]
    if seg["source"] == OLD_SOURCE:
        verification = q2(D(100) * migration_rates_for_segments[code] / max_migration_rate)
    else:
        verification = q2(D(100) * D(evidence_counts[code]) / D(max_new_evidence))
    fit = q2(sm["qualified_rate"] * D(100) * D("0.6") + verification * D("0.4"))
    demand = sm["avg_intent"]
    scale = q2(D(100) * size / max_segment_size)
    reach = q2(sm["reachable_rate"] * D(100))
    value_ratio = sm["avg_price"] / seg["benchmark_price"]
    value = q2(min(value_ratio, D("1.2")) / D("1.2") * D(100))
    total_score = q2((fit + demand + scale + reach + value) / D(5))
    priority = "P0" if total_score >= 75 else "P1" if total_score >= 65 else "P2" if total_score >= 55 else "P3"
    segment_metrics[code] = dict(
        **sm, size_wan=size, migration_observed_total=category_tier_totals[(seg["tier"], seg["migration_category"])] if seg["source"] == OLD_SOURCE else 0,
        migration_observed_migrated=category_tier_migrated[(seg["tier"], seg["migration_category"])] if seg["source"] == OLD_SOURCE else 0,
        migration_rate=migration_rates_for_segments[code], evidence_count=evidence_counts[code],
        verification_score=verification, fit_score=fit, demand_score=demand, scale_score=scale,
        reach_score=reach, value_score=value, priority_score=total_score, priority=priority,
    )

priority_counts_raw = Counter(m["priority"] for m in segment_metrics.values())
priority_counts = {p: priority_counts_raw[p] for p in PRIORITIES}
priority_weight = {"P0": D("1.00"), "P1": D("0.75"), "P2": D("0.50"), "P3": D("0.25")}
weighted_sizes = {c: q2(segment_metrics[c]["size_wan"] * priority_weight[segment_metrics[c]["priority"]]) for c in SEGMENT_BY_CODE}
weighted_total = sum(weighted_sizes.values())
raw_budgets = {c: q2(LAUNCH_BUDGET_WAN * weighted_sizes[c] / weighted_total) for c in SEGMENT_BY_CODE}
budget_adjust_code = max(weighted_sizes, key=lambda c: weighted_sizes[c])
budget_tail = q2(LAUNCH_BUDGET_WAN - sum(raw_budgets.values()))
final_budgets = {}
for code in SEGMENT_BY_CODE:
    final_budgets[code] = q2(raw_budgets[code] + (budget_tail if code == budget_adjust_code else D("0.00")))
assert q2(sum(final_budgets.values())) == q2(LAUNCH_BUDGET_WAN)
assert abs(budget_tail) <= D("0.05")

total_audience_wan = q2(sum(segment_sizes.values()))
migration_audience_wan = q2(sum(segment_sizes[c] for c in ["M1", "M2", "M3", "M4"]))
acquisition_audience_wan = q2(sum(segment_sizes[c] for c in ["N1", "N2", "N3", "N4"]))
high_audience_wan = q2(sum(segment_sizes[c] for c in ["M1", "M2", "N1", "N2"]))
low_audience_wan = q2(sum(segment_sizes[c] for c in ["M3", "M4", "N3", "N4"]))
assert q2(migration_audience_wan + acquisition_audience_wan) == total_audience_wan
assert q2(high_audience_wan + low_audience_wan) == total_audience_wan
qualified_sample_total = sum(m["qualified_count"] for m in sample_metrics.values())
sample_qualified_rate = ratio6(qualified_sample_total, len(sample_rows))
seat_audience_wan = q2(sum(segment_sizes[c] for c in ["M1", "N1", "N3"]))
stroller_audience_wan = q2(sum(segment_sizes[c] for c in ["M2", "M3", "N2"]))
carrier_audience_wan = q2(sum(segment_sizes[c] for c in ["M4", "N4"]))
assert q2(seat_audience_wan + stroller_audience_wan + carrier_audience_wan) == total_audience_wan
high_seat_wan = q2(segment_sizes["M1"] + segment_sizes["N1"])
low_seat_wan = q2(segment_sizes["M3"] * 0 + segment_sizes["N3"])
high_seat_share = ratio6(high_seat_wan, high_audience_wan)
low_seat_share = ratio6(low_seat_wan, low_audience_wan)
high_carrier_entry_wan = q2(segment_sizes["M4"] + segment_sizes["N4"] * 0)
low_carrier_entry_wan = q2(segment_sizes["M4"] + segment_sizes["N4"])
high_avg_price = q2(sum(segment_metrics[c]["avg_price"] * segment_sizes[c] for c in ["M1", "M2", "N1", "N2"]) / high_audience_wan)
low_avg_price = q2(sum(segment_metrics[c]["avg_price"] * segment_sizes[c] for c in ["M3", "M4", "N3", "N4"]) / low_audience_wan)

# ============================================================
# 五、附件01-05（只放输入、规则与证据，不预置结果汇总）
# ============================================================
def save_simple_wb(path, sheet_specs):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for title, headers, rows, widths, fmts, notes in sheet_specs:
        ws = wb.create_sheet(title)
        write_table(ws, 1, headers, rows, fmts=fmts, widths=widths, title=title, notes=notes)
        wrap_all(ws)
    wb.save(path)


sample_headers = ["样本编号", "区域", "区域层级", "客户来源", "城市类型", "孩子月龄", "家庭月收入带", "私家车拥有",
                  "每周带娃出行次数", "主要出行场景", "现有出行装备状态", "首选品类倾向", "12个月购买意愿分",
                  "可接受价格上限元", "价格敏感度", "安全认证认知", "内容触达偏好", "门店可触达", "证据主题"]
sample_out_rows = [[r["sample_id"], r["region"], r["tier"], r["source"], r["city_type"], r["child_age"], r["income_band"],
                    r["car_owner"], r["trips_per_week"], r["scenario"], r["equipment_status"], r["product_preference"],
                    r["intent_score"], r["price_ceiling"], r["price_sensitivity"], r["safety_awareness"],
                    r["content_preference"], r["store_reachable"], r["evidence_topic"]] for r in sample_rows]
field_rows = [
    ["客户来源", "纸尿裤老客=近12个月有棉朵BloomBaby纸尿裤复购记录；品类新客=无该记录的市场面板家庭。"],
    ["区域层级", "一二线=一线/二线城市；下沉市场=三线、县域及乡镇。"],
    ["12个月购买意愿分", "0-100分，附件04规定70分及以上为高意向。"],
    ["现有出行装备状态", "装备齐全表示推车、安全座椅、背带核心装备均已覆盖；其余状态视为存在至少一个装备缺口。"],
    ["内容触达偏好/门店可触达", "附件04规定数字内容偏好或门店可触达任一为真即为可触达。"],
]
quota_rows = [
    ["样本总量", "120户", "按客户来源×区域层级配额抽样；附件不预置细分结果。"],
    ["基础纳入条件", "孩子0-36个月且家庭有婴童出行场景", "样本只用于结构占比与合格率估计。"],
    ["排除条件", "已购买棉朵BloomBaby出行品类或无法触达且无意向的家庭", "最终合格目标仍需按附件04三项条件计算。"],
]
save_simple_wb(os.path.join(ATT, "附件01_婴童出行品类受众筛查样本总账.xlsx"), [
    ("筛查样本明细", sample_headers, sample_out_rows,
     [12, 10, 12, 14, 12, 10, 14, 12, 14, 16, 18, 14, 14, 14, 12, 14, 14, 12, 34],
     {6: INT_FMT, 9: INT_FMT, 13: INT_FMT, 14: INT_FMT, 15: INT_FMT}, None),
    ("字段口径", ["字段", "口径说明"], field_rows, [24, 110], None, None),
    ("采集配额说明", ["项目", "配额/规则", "说明"], quota_rows, [24, 58, 70], None, None),
])
print("att01 done")

migration_headers = ["老客编号", "区域", "区域层级", "城市类型", "孩子月龄", "纸尿裤订单数12M", "纸尿裤消费金额12M元",
                     "活跃度分", "内容点击次数90天", "私家车拥有", "每周出行次数", "装备缺口", "首选倾向品类",
                     "出行品类浏览次数30天", "迁移倾向原始分", "观察开始日期", "首次出行订单日期", "观察截止日期",
                     "首次购买品类", "订单金额元"]
migration_out_rows = [[r["customer_id"], r["region"], r["tier"], r["city_type"], r["child_age"], r["diaper_orders"],
                       r["diaper_spend"], r["engagement"], r["content_clicks"], r["car_owner"], r["trips_per_week"],
                       r["equipment_gap"], r["affinity"], r["browse_count"], r["propensity_score"], r["obs_start"],
                       r["first_order_date"], r["obs_end"], r["first_category"], r["order_amount"]] for r in migration_rows]
mig_field_rows = [
    ["迁移观察窗口", "观察开始日为2025-09-01，180天截止日为2026-02-28，观察截止日为2026-03-31。"],
    ["180天内迁移", "首次出行品类订单日期减观察开始日期小于等于180天；恰好180天计入迁移，181天不计入。"],
    ["迁移倾向原始分", "CRM在观察开始日前生成的0-100分老客迁移倾向分；70分及以上为高倾向，50-69分为中倾向。"],
    ["首次购买品类", "仅记录安全座椅、推车、背带之一；空白表示观察截止日前无出行品类订单。"],
]
save_simple_wb(os.path.join(ATT, "附件02_纸尿裤老客迁移观察明细.xlsx"), [
    ("迁移观察明细", migration_headers, migration_out_rows,
     [12, 10, 12, 12, 10, 14, 16, 10, 14, 12, 12, 10, 14, 16, 14, 12, 14, 12, 14, 12],
     {5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 11: INT_FMT, 14: INT_FMT, 15: INT_FMT,
      16: DATE_FMT, 17: DATE_FMT, 18: DATE_FMT, 20: NUM2_FMT}, None),
    ("字段口径", ["字段", "口径说明"], mig_field_rows, [24, 116], None, None),
])
print("att02 done")

market_headers = ["区域", "区域层级", "客户来源", "基础合格家庭万户", "需求系数", "线下门店覆盖指数", "数字触达指数",
                  "私家车渗透指数", "价格敏感指数", "竞争强度指数", "数据口径"]
market_out_rows = [[r["region"], r["tier"], r["source"], r["base_wan"], r["demand_coef"], r["offline_index"],
                    r["digital_index"], r["car_index"], r["price_sensitive_index"], r["competition_index"],
                    "2026Q1品牌CRM+市场面板基线，基础合格家庭已排除已购棉朵BloomBaby出行品类家庭"] for r in MARKET_ROWS]
market_note_rows = [
    ["基础合格家庭万户", "孩子0-36个月、存在婴童出行场景且未购买棉朵BloomBaby出行品类的家庭规模，单位为万户。"],
    ["需求系数", "按区域自驾/通勤场景、季节、渠道供给和家庭出行频率校准；只用于规模测算，不改变细分互斥规则。"],
    ["指数字段", "线下门店覆盖、数字触达、私家车渗透、价格敏感、竞争强度均为0-100指数，越高表示程度越强。"],
]
save_simple_wb(os.path.join(ATT, "附件03_区域市场基盘与需求系数.xlsx"), [
    ("区域市场基盘", market_headers, market_out_rows, [10, 12, 14, 16, 10, 14, 14, 14, 14, 14, 82],
     {4: NUM2_FMT, 5: NUM2_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT}, None),
    ("口径说明", ["字段", "口径说明"], market_note_rows, [24, 118], None, None),
])
print("att03 done")

seg_rule_rows = [[s["code"], s["name"], s["source"], s["tier"], s["scenario"], s["product"], s["definition"],
                  "同一家庭按客户来源×区域层级×主场景唯一归入一个细分，不得重复计数。"] for s in SEGMENTS]
qual_rule_rows = [
    ["高意向", "12个月购买意愿分>=70", "恰好70分计入高意向。"],
    ["装备缺口", "现有出行装备状态<>装备齐全", "有任一核心装备缺口即可。"],
    ["可触达", "内容触达偏好为数字渠道或门店可触达=是", "两者满足其一即可。"],
    ["合格目标", "高意向、装备缺口、可触达三项同时成立", "用于受众规模测算。"],
    ["老客迁移", "首次出行订单距观察开始<=180天", "恰好180天计入；181天不计入。"],
    ["互斥", "先按客户来源，再按区域层级，再按主场景唯一映射", "不允许同一家庭进入多个细分。"],
]
score_rule_rows = [
    ["需求强度得分", "20%", "样本平均购买意愿分，0-100。"],
    ["受众契合得分", "20%", "60%×目标合格率×100 + 40%×验证得分。"],
    ["规模潜力得分", "20%", "细分受众规模/最大细分受众规模×100。"],
    ["触达可行得分", "20%", "样本可触达率×100。"],
    ["商业质量得分", "20%", "平均可接受价格上限/品类价格基准，封顶1.2后归一到0-100。"],
    ["验证得分", "中间指标", "迁移细分采用对应层级×品类180天迁移率相对最高分归一；拉新细分采用定性证据条数相对最高值归一。"],
    ["P0", "综合得分>=75", "优先启动规模化投放与渠道共建。"],
    ["P1", "65<=综合得分<75", "优先验证转化效率后放量。"],
    ["P2", "55<=综合得分<65", "小规模测试，观察边际成本。"],
    ["P3", "综合得分<55", "暂缓进入首轮资源池。"],
    ["首90天测试预算", "120.00万元", "按优先级权重×受众规模加权分配；P0/P1/P2/P3权重为1.00/0.75/0.50/0.25。"],
]
save_simple_wb(os.path.join(ATT, "附件04_受众定义评分与优先级规则矩阵.xlsx"), [
    ("细分定义规则", ["细分编号", "细分名称", "客户来源", "区域层级", "主场景", "主攻品类", "受众定义", "互斥规则"],
     seg_rule_rows, [10, 28, 14, 12, 14, 12, 88, 58], None, None),
    ("合格与迁移口径", ["规则项", "判定口径", "边界说明"], qual_rule_rows, [20, 58, 70], None, None),
    ("评分权重优先级", ["规则项", "权重/阈值", "计算或动作说明"], score_rule_rows, [24, 22, 100], None, None),
])
print("att04 done")

evidence_headers = ["证据编号", "证据类型", "区域", "区域层级", "客户来源", "出行场景", "核心需求", "触发背景", "主要阻碍", "证据摘要"]
evidence_out_rows = [[r["evidence_id"], r["evidence_type"], r["region"], r["tier"], r["source"], r["scenario"],
                      r["pain_point"], r["trigger"], r["barrier"], r["quote"]] for r in evidence_rows]
evidence_rule_rows = [
    ["证据使用", "只用于验证需求真实性、场景语义和阻碍因素，不直接替代样本规模测算。"],
    ["证据编码", "证据编号唯一；区域层级、客户来源、出行场景可与附件01样本口径关联。"],
    ["禁忌", "不得把单条访谈语录直接外推为总体规模；规模必须来自附件01合格率与附件03基盘。"],
]
save_simple_wb(os.path.join(ATT, "附件05_定性访谈与行为证据索引.xlsx"), [
    ("定性证据明细", evidence_headers, evidence_out_rows, [12, 14, 10, 12, 14, 14, 58, 44, 46, 110], None, None),
    ("证据使用口径", ["规则项", "说明"], evidence_rule_rows, [24, 118], None, None),
])
print("att05 done")

# ============================================================
# 六、交付物：目标受众定义报告（真实公式+OOXML缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_summary = wb.active
ws_summary.title = "受众定义总览"
ws_segment = wb.create_sheet("细分受众测算")
ws_sample = wb.create_sheet("样本明细测算")
ws_migration = wb.create_sheet("老客迁移分析")
ws_migdetail = wb.create_sheet("迁移样本明细")
ws_region = wb.create_sheet("区域差异矩阵")
ws_priority = wb.create_sheet("优先级资源配置")
ws_check = wb.create_sheet("口径复核与行动")

SAMPLE_FIRST = 4
SAMPLE_LAST = SAMPLE_FIRST + len(sample_rows) - 1
MIG_FIRST = 4
MIG_LAST = MIG_FIRST + len(migration_rows) - 1
REGION_FIRST = 4
REGION_LAST = REGION_FIRST + len(region_segment_rows) - 1
SEG_FIRST = 4
SEG_LAST = SEG_FIRST + len(SEGMENTS) - 1
PRI_FIRST = 4
PRI_LAST = PRI_FIRST + len(SEGMENTS) - 1

# ---- 样本明细测算 ----
sample_detail_headers = ["样本编号", "区域", "区域层级", "客户来源", "城市类型", "孩子月龄", "家庭月收入带", "私家车拥有",
                         "每周出行次数", "主要出行场景", "现有装备状态", "首选品类倾向", "购买意愿分", "价格上限元",
                         "价格敏感度", "安全认证认知", "内容触达偏好", "门店可触达", "证据主题", "细分受众编号",
                         "装备缺口", "高意向", "数字触达", "可触达", "合格目标"]
for c, h in enumerate(sample_detail_headers, 1):
    put(ws_sample, 3, c, h, bold=True, fill=HDR_FILL)
ws_sample.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 受众筛查样本明细测算").font = TITLE_FONT
ws_sample.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(sample_detail_headers))
for i, r in enumerate(sample_rows, SAMPLE_FIRST):
    flags = r["flags"]
    seg_formula = (
        f"=IF(D{i}=\"{OLD_SOURCE}\",IF(C{i}=\"{HIGH_TIER}\",IF(J{i}=\"自驾长途\",\"M1\",IF(J{i}=\"城市通勤\",\"M2\",\"非目标\")),"
        f"IF(J{i}=\"装备升级\",\"M3\",IF(J{i}=\"祖辈便携\",\"M4\",\"非目标\"))),"
        f"IF(C{i}=\"{HIGH_TIER}\",IF(J{i}=\"自驾长途\",\"N1\",IF(J{i}=\"城市通勤\",\"N2\",\"非目标\")),"
        f"IF(J{i}=\"县域自驾\",\"N3\",IF(J{i}=\"乡镇多用\",\"N4\",\"非目标\"))))"
    )
    vals = [
        r["sample_id"], r["region"], r["tier"], r["source"], r["city_type"], r["child_age"], r["income_band"],
        r["car_owner"], r["trips_per_week"], r["scenario"], r["equipment_status"], r["product_preference"],
        r["intent_score"], r["price_ceiling"], r["price_sensitivity"], r["safety_awareness"],
        r["content_preference"], r["store_reachable"], r["evidence_topic"],
        (seg_formula, r["derived_segment"]),
        (f"=IF(K{i}=\"装备齐全\",\"否\",\"是\")", "是" if flags["equipment_gap"] else "否"),
        (f"=IF(M{i}>=70,\"是\",\"否\")", "是" if flags["high_intent"] else "否"),
        (f"=IF(Q{i}<>\"线下门店\",\"是\",\"否\")", "是" if flags["digital"] else "否"),
        (f"=IF(OR(R{i}=\"是\",W{i}=\"是\"),\"是\",\"否\")", "是" if flags["reachable"] else "否"),
        (f"=IF(AND(U{i}=\"是\",V{i}=\"是\",X{i}=\"是\"),\"是\",\"否\")", "是" if flags["qualified"] else "否"),
    ]
    for col, val in enumerate(vals, 1):
        fmt = INT_FMT if col in {6, 9, 13, 14, 15} else None
        put(ws_sample, i, col, val, fmt=fmt)
autowidth(ws_sample, [12, 10, 12, 14, 12, 10, 14, 12, 12, 14, 18, 14, 12, 12, 12, 14, 14, 12, 36, 12, 10, 10, 10, 10, 10])
wrap_all(ws_sample)

# ---- 迁移样本明细 ----
mig_detail_headers = ["老客编号", "区域", "区域层级", "城市类型", "孩子月龄", "纸尿裤订单数12M", "纸尿裤消费金额元",
                      "活跃度分", "内容点击次数", "私家车", "每周出行次数", "装备缺口", "首选品类", "浏览次数",
                      "迁移倾向原始分", "观察开始日期", "首次出行订单日期", "观察截止日期", "首次购买品类", "订单金额元",
                      "迁移间隔天数", "180天内迁移", "迁移倾向分层", "未迁移高潜"]
for c, h in enumerate(mig_detail_headers, 1):
    put(ws_migdetail, 3, c, h, bold=True, fill=HDR_FILL)
ws_migdetail.cell(row=1, column=1, value=f"{ENTITY} · 纸尿裤老客180天迁移样本明细").font = TITLE_FONT
ws_migdetail.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(mig_detail_headers))
for i, r in enumerate(migration_rows, MIG_FIRST):
    vals = [
        r["customer_id"], r["region"], r["tier"], r["city_type"], r["child_age"], r["diaper_orders"], r["diaper_spend"],
        r["engagement"], r["content_clicks"], r["car_owner"], r["trips_per_week"], r["equipment_gap"], r["affinity"],
        r["browse_count"], r["propensity_score"], r["obs_start"], r["first_order_date"], r["obs_end"],
        r["first_category"], r["order_amount"],
        (f"=IF(Q{i}=\"\",9999,Q{i}-P{i})", r["interval_days"]),
        (f"=IF(AND(Q{i}<>\"\",U{i}<=180),\"是\",\"否\")", "是" if r["migrated"] else "否"),
        (f"=IF(O{i}>=70,\"高\",IF(O{i}>=50,\"中\",\"低\"))", r["band"]),
        (f"=IF(AND(V{i}=\"否\",W{i}=\"高\"),\"是\",\"否\")", "是" if r["nonmigrated_high_potential"] else "否"),
    ]
    for col, val in enumerate(vals, 1):
        fmt = None
        if col in {5, 6, 8, 9, 11, 14, 15, 21}:
            fmt = INT_FMT
        elif col in {7, 20}:
            fmt = NUM2_FMT
        elif col in {16, 17, 18}:
            fmt = DATE_FMT
        put(ws_migdetail, i, col, val, fmt=fmt)
autowidth(ws_migdetail, [12, 10, 12, 12, 10, 14, 14, 10, 12, 10, 12, 10, 12, 10, 14, 12, 14, 12, 12, 12, 12, 12, 12, 12])
wrap_all(ws_migdetail)

# ---- 区域差异矩阵 ----
region_headers = ["区域", "区域层级", "客户来源", "细分编号", "细分名称", "主攻品类", "基础合格家庭万户", "需求系数",
                  "样本数", "层内样本总数", "合格样本数", "样本结构占比", "目标合格率", "受众规模万户",
                  "私家车渗透指数", "价格敏感指数", "竞争强度指数"]
for c, h in enumerate(region_headers, 1):
    put(ws_region, 3, c, h, bold=True, fill=HDR_FILL)
ws_region.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 区域×细分受众规模测算矩阵").font = TITLE_FONT
ws_region.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(region_headers))
for i, rr in enumerate(region_segment_rows, REGION_FIRST):
    code = rr["code"]
    tier_lit = xlq(rr["tier"])
    source_lit = xlq(rr["source"])
    vals = [
        rr["region"], rr["tier"], rr["source"], code, rr["name"], rr["product"], rr["base_wan"], rr["demand_coef"],
        (f"=COUNTIF('样本明细测算'!$T${SAMPLE_FIRST}:$T${SAMPLE_LAST},\"{code}\")", rr["sample_count"]),
        (f"=COUNTIFS('样本明细测算'!$C${SAMPLE_FIRST}:$C${SAMPLE_LAST},\"{tier_lit}\",'样本明细测算'!$D${SAMPLE_FIRST}:$D${SAMPLE_LAST},\"{source_lit}\")", rr["cell_sample_total"]),
        (f"=COUNTIFS('样本明细测算'!$T${SAMPLE_FIRST}:$T${SAMPLE_LAST},\"{code}\",'样本明细测算'!$Y${SAMPLE_FIRST}:$Y${SAMPLE_LAST},\"是\")", rr["qualified_count"]),
        (f"=ROUND(I{i}/J{i},6)", rr["share"]),
        (f"=ROUND(K{i}/I{i},6)", rr["qualified_rate"]),
        (f"=ROUND(G{i}*L{i}*M{i}*H{i},2)", rr["size_wan"]),
        rr["car_index"], rr["price_sensitive_index"], rr["competition_index"],
    ]
    for col, val in enumerate(vals, 1):
        fmt = NUM2_FMT if col in {7, 8, 14} else RATIO6_FMT if col in {12, 13} else INT_FMT if col in {9, 10, 11, 15, 16, 17} else None
        put(ws_region, i, col, val, fmt=fmt)
autowidth(ws_region, [10, 12, 14, 10, 30, 12, 16, 10, 10, 12, 12, 12, 12, 14, 14, 14, 14])
wrap_all(ws_region)

# ---- 细分受众测算 ----
segment_headers = ["细分编号", "细分名称", "客户来源", "区域层级", "主场景", "主攻品类", "样本数", "合格样本数", "目标合格率",
                   "平均购买意愿", "高意向率", "装备缺口率", "可触达率", "平均价格上限元", "受众规模万户",
                   "迁移观察数", "已迁移数", "观察迁移率", "定性证据条数", "验证得分", "受众契合得分", "需求强度得分",
                   "规模潜力得分", "触达可行得分", "价格基准元", "商业质量得分", "综合优先级得分", "优先级",
                   "受众定义", "核心需求", "主要阻碍", "首选触达策略"]
for c, h in enumerate(segment_headers, 1):
    put(ws_segment, 3, c, h, bold=True, fill=HDR_FILL)
ws_segment.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 细分受众测算与优先级").font = TITLE_FONT
ws_segment.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(segment_headers))
for idx, seg in enumerate(SEGMENTS, SEG_FIRST):
    code = seg["code"]
    m = segment_metrics[code]
    if seg["source"] == OLD_SOURCE:
        mig_total_formula = (f"=COUNTIFS('迁移样本明细'!$C${MIG_FIRST}:$C${MIG_LAST},\"{xlq(seg['tier'])}\","
                             f"'迁移样本明细'!$M${MIG_FIRST}:$M${MIG_LAST},\"{seg['migration_category']}\")")
        mig_count_formula = (f"=COUNTIFS('迁移样本明细'!$C${MIG_FIRST}:$C${MIG_LAST},\"{xlq(seg['tier'])}\","
                             f"'迁移样本明细'!$M${MIG_FIRST}:$M${MIG_LAST},\"{seg['migration_category']}\","
                             f"'迁移样本明细'!$V${MIG_FIRST}:$V${MIG_LAST},\"是\")")
    else:
        mig_total_formula = "=0"
        mig_count_formula = "=0"
    vals = [
        code, seg["name"], seg["source"], seg["tier"], seg["scenario"], seg["product"],
        (f"=COUNTIF('样本明细测算'!$T${SAMPLE_FIRST}:$T${SAMPLE_LAST},\"{code}\")", m["sample_count"]),
        (f"=COUNTIFS('样本明细测算'!$T${SAMPLE_FIRST}:$T${SAMPLE_LAST},\"{code}\",'样本明细测算'!$Y${SAMPLE_FIRST}:$Y${SAMPLE_LAST},\"是\")", m["qualified_count"]),
        (f"=ROUND(H{idx}/G{idx},6)", m["qualified_rate"]),
        (f"=ROUND(AVERAGEIF('样本明细测算'!$T${SAMPLE_FIRST}:$T${SAMPLE_LAST},\"{code}\",'样本明细测算'!$M${SAMPLE_FIRST}:$M${SAMPLE_LAST}),2)", m["avg_intent"]),
        (f"=ROUND(COUNTIFS('样本明细测算'!$T${SAMPLE_FIRST}:$T${SAMPLE_LAST},\"{code}\",'样本明细测算'!$V${SAMPLE_FIRST}:$V${SAMPLE_LAST},\"是\")/G{idx},6)", m["high_intent_rate"]),
        (f"=ROUND(COUNTIFS('样本明细测算'!$T${SAMPLE_FIRST}:$T${SAMPLE_LAST},\"{code}\",'样本明细测算'!$U${SAMPLE_FIRST}:$U${SAMPLE_LAST},\"是\")/G{idx},6)", m["equipment_gap_rate"]),
        (f"=ROUND(COUNTIFS('样本明细测算'!$T${SAMPLE_FIRST}:$T${SAMPLE_LAST},\"{code}\",'样本明细测算'!$X${SAMPLE_FIRST}:$X${SAMPLE_LAST},\"是\")/G{idx},6)", m["reachable_rate"]),
        (f"=ROUND(AVERAGEIF('样本明细测算'!$T${SAMPLE_FIRST}:$T${SAMPLE_LAST},\"{code}\",'样本明细测算'!$N${SAMPLE_FIRST}:$N${SAMPLE_LAST}),2)", m["avg_price"]),
        (f"=ROUND(SUMIF('区域差异矩阵'!$D${REGION_FIRST}:$D${REGION_LAST},\"{code}\",'区域差异矩阵'!$N${REGION_FIRST}:$N${REGION_LAST}),2)", m["size_wan"]),
        (mig_total_formula, m["migration_observed_total"]),
        (mig_count_formula, m["migration_observed_migrated"]),
        (f"=IF(P{idx}=0,0,ROUND(Q{idx}/P{idx},6))", m["migration_rate"]),
        m["evidence_count"],
        (f"=IF(C{idx}=\"{OLD_SOURCE}\",ROUND(100*R{idx}/MAX($R$4:$R$7),2),ROUND(100*S{idx}/MAX($S$8:$S$11),2))", m["verification_score"]),
        (f"=ROUND(0.6*I{idx}*100+0.4*T{idx},2)", m["fit_score"]),
        (f"=ROUND(J{idx},2)", m["demand_score"]),
        (f"=ROUND(100*O{idx}/MAX($O$4:$O$11),2)", m["scale_score"]),
        (f"=ROUND(M{idx}*100,2)", m["reach_score"]),
        seg["benchmark_price"],
        (f"=ROUND(MIN(N{idx}/Y{idx},1.2)/1.2*100,2)", m["value_score"]),
        (f"=ROUND(0.2*(U{idx}+V{idx}+W{idx}+X{idx}+Z{idx}),2)", m["priority_score"]),
        (f"=IF(AA{idx}>=75,\"P0\",IF(AA{idx}>=65,\"P1\",IF(AA{idx}>=55,\"P2\",\"P3\")))", m["priority"]),
        seg["definition"], seg["need"], seg["barrier"], seg["strategy"],
    ]
    for col, val in enumerate(vals, 1):
        fmt = None
        if col in {7, 8, 16, 17, 19, 25}:
            fmt = INT_FMT
        elif col in {9, 11, 12, 13, 18}:
            fmt = RATIO6_FMT
        elif col in {10, 14, 15, 20, 21, 22, 23, 24, 26, 27}:
            fmt = NUM2_FMT
        put(ws_segment, idx, col, val, fmt=fmt)
autowidth(ws_segment, [10, 30, 14, 12, 14, 12, 10, 10, 12, 12, 12, 12, 12, 14, 14, 12, 10, 12, 12,
                       12, 12, 12, 12, 12, 12, 12, 14, 10, 72, 56, 48, 56])
wrap_all(ws_segment)

# ---- 老客迁移分析 ----
for c, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws_migration, 3, c, h, bold=True, fill=HDR_FILL)
ws_migration.cell(row=1, column=1, value=f"{ENTITY} · 纸尿裤老客向婴童出行品类180天迁移分析").font = TITLE_FONT
ws_migration.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)

def mf_count(criteria_pairs):
    parts = []
    cols = {"tier": "C", "band": "W", "migrated": "V", "category": "S", "highpot": "X"}
    for key, val in criteria_pairs:
        col = cols[key]
        parts.append(f"'迁移样本明细'!${col}${MIG_FIRST}:${col}${MIG_LAST},\"{xlq(val)}\"")
    return "=COUNTIFS(" + ",".join(parts) + ")"

migration_metric_rows = []
def add_mig_metric(label, formula, cache, unit, note):
    migration_metric_rows.append((label, (formula, cache), unit, note))

add_mig_metric("观察老客数", f"=COUNTA('迁移样本明细'!$A${MIG_FIRST}:$A${MIG_LAST})", migration_total, "人", "附件02全部观察老客")
add_mig_metric("180天迁移人数", f"=COUNTIF('迁移样本明细'!$V${MIG_FIRST}:$V${MIG_LAST},\"是\")", migrated_total, "人", "首次出行订单间隔<=180天")
# 行号从4开始，先占位后修正引用。
for tier in (HIGH_TIER, LOW_TIER):
    tm = tier_migration[tier]
    add_mig_metric(f"{tier}观察老客数", mf_count([("tier", tier)]), tm["total"], "人", "区域层级计数")
    add_mig_metric(f"{tier}180天迁移人数", mf_count([("tier", tier), ("migrated", "是")]), tm["migrated"], "人", "区域层级×迁移标记")
for band in ["高", "中", "低"]:
    bm = band_migration[band]
    add_mig_metric(f"{band}倾向老客数", mf_count([("band", band)]), bm["total"], "人", "迁移倾向分层")
    add_mig_metric(f"{band}倾向迁移人数", mf_count([("band", band), ("migrated", "是")]), bm["migrated"], "人", "迁移倾向×迁移标记")
for cat in ["安全座椅", "推车", "背带"]:
    add_mig_metric(f"{cat}首购迁移人数", mf_count([("migrated", "是"), ("category", cat)]), category_migrated_counts[cat], "人", "首次购买品类")
add_mig_metric("未迁移高潜老客", mf_count([("highpot", "是")]), nonmigrated_high_total, "人", "未迁移且迁移倾向为高")
add_mig_metric("恰180天迁移判例", f"=COUNTIF('迁移样本明细'!$U${MIG_FIRST}:$U${MIG_LAST},180)", exact_180_count, "人", "间隔恰180天计入迁移")
add_mig_metric("181天未迁移判例", f"=COUNTIFS('迁移样本明细'!$U${MIG_FIRST}:$U${MIG_LAST},181,'迁移样本明细'!$V${MIG_FIRST}:$V${MIG_LAST},\"否\")", late_181_count, "人", "间隔181天不计入180天迁移")

# 写基础计数行，再写依赖这些计数的比例行。
for ri, row in enumerate(migration_metric_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = INT_FMT if col == 2 else None
        put(ws_migration, ri, col, val, fmt=fmt)
row_map = {ws_migration.cell(r, 1).value: r for r in range(4, 4 + len(migration_metric_rows))}
rate_rows = [
    ("整体180天迁移率", f"=ROUND(B{row_map['180天迁移人数']}/B{row_map['观察老客数']},6)", migration_rate, "比例", "迁移人数/观察老客数"),
    ("一二线180天迁移率", f"=ROUND(B{row_map['一二线180天迁移人数']}/B{row_map['一二线观察老客数']},6)", tier_migration[HIGH_TIER]["rate"], "比例", "一二线迁移人数/一二线观察老客"),
    ("下沉市场180天迁移率", f"=ROUND(B{row_map['下沉市场180天迁移人数']}/B{row_map['下沉市场观察老客数']},6)", tier_migration[LOW_TIER]["rate"], "比例", "下沉迁移人数/下沉观察老客"),
    ("迁移率层级差", f"=ROUND(B{4 + len(migration_metric_rows) + 1}-B{4 + len(migration_metric_rows) + 2},6)", q6(tier_migration[HIGH_TIER]["rate"] - tier_migration[LOW_TIER]["rate"]), "百分点比例", "一二线迁移率-下沉市场迁移率"),
    ("高倾向迁移率", f"=ROUND(B{row_map['高倾向迁移人数']}/B{row_map['高倾向老客数']},6)", band_migration["高"]["rate"], "比例", "高倾向迁移人数/高倾向老客"),
    ("中倾向迁移率", f"=ROUND(B{row_map['中倾向迁移人数']}/B{row_map['中倾向老客数']},6)", band_migration["中"]["rate"], "比例", "中倾向迁移人数/中倾向老客"),
    ("低倾向迁移率", f"=ROUND(B{row_map['低倾向迁移人数']}/B{row_map['低倾向老客数']},6)", band_migration["低"]["rate"], "比例", "低倾向迁移人数/低倾向老客"),
    ("平均迁移间隔", f"=ROUND(AVERAGEIF('迁移样本明细'!$V${MIG_FIRST}:$V${MIG_LAST},\"是\",'迁移样本明细'!$U${MIG_FIRST}:$U${MIG_LAST}),2)", avg_migration_days, "天", "仅统计180天内迁移者"),
    ("迁移品类计数闭合差", f"=B{row_map['180天迁移人数']}-B{row_map['安全座椅首购迁移人数']}-B{row_map['推车首购迁移人数']}-B{row_map['背带首购迁移人数']}", 0, "人", "迁移人数-三品类首购人数，应为0"),
]
rate_start = 4 + len(migration_metric_rows)
# 修正“迁移率层级差”引用：整体/一二线/下沉三行依次在 rate_start、rate_start+1、rate_start+2。
for offset, (label, formula, cache, unit, note) in enumerate(rate_rows):
    ri = rate_start + offset
    if label == "迁移率层级差":
        formula = f"=ROUND(B{rate_start + 1}-B{rate_start + 2},6)"
    vals = [label, (formula, cache), unit, note]
    for col, val in enumerate(vals, 1):
        fmt = RATIO6_FMT if col == 2 and unit in {"比例", "百分点比例"} else NUM2_FMT if col == 2 and unit == "天" else INT_FMT if col == 2 else None
        put(ws_migration, ri, col, val, fmt=fmt)
autowidth(ws_migration, [28, 16, 12, 82])
wrap_all(ws_migration)

# ---- 优先级资源配置 ----
priority_headers = ["细分编号", "细分名称", "优先级", "受众规模万户", "优先级权重", "加权规模万户", "预算原始万元",
                    "尾差调整万元", "预算配置万元", "预算占比", "首90天动作", "核心KPI"]
for c, h in enumerate(priority_headers, 1):
    put(ws_priority, 3, c, h, bold=True, fill=HDR_FILL)
ws_priority.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 受众优先级与首90天资源配置").font = TITLE_FONT
ws_priority.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(priority_headers))
actions = {
    "P0": "规模化投放+渠道共建+每周复盘", "P1": "转化效率验证+分区域放量",
    "P2": "小规模A/B测试+控制获客成本", "P3": "暂缓投放，仅保留自然转化观测",
}
kpis = {
    "M1": "老客迁移率/安装预约率", "M2": "老客迁移率/折叠内容互动率",
    "M3": "升级转化率/县域试用率", "M4": "背带券核销率/教学完成率",
    "N1": "首购转化率/认证内容完播率", "N2": "首购转化率/快闪到店率",
    "N3": "县域首购转化率/门店演示率", "N4": "组合试用率/背带首购转化率",
}
for idx, seg in enumerate(SEGMENTS, PRI_FIRST):
    code = seg["code"]
    m = segment_metrics[code]
    tail_val = budget_tail if code == budget_adjust_code else D("0.00")
    tail_formula = f"=ROUND({LAUNCH_BUDGET_WAN}-SUM($G$4:$G$11),2)" if code == budget_adjust_code else "=0"
    vals = [
        code, seg["name"],
        (f"='细分受众测算'!AB{idx}", m["priority"]),
        (f"='细分受众测算'!O{idx}", m["size_wan"]),
        (f"=IF(C{idx}=\"P0\",1,IF(C{idx}=\"P1\",0.75,IF(C{idx}=\"P2\",0.5,0.25)))", priority_weight[m["priority"]]),
        (f"=ROUND(D{idx}*E{idx},2)", weighted_sizes[code]),
        (f"=ROUND({LAUNCH_BUDGET_WAN}*F{idx}/SUM($F$4:$F$11),2)", raw_budgets[code]),
        (tail_formula, tail_val),
        (f"=ROUND(G{idx}+H{idx},2)", final_budgets[code]),
        (f"=ROUND(I{idx}/{LAUNCH_BUDGET_WAN},6)", ratio6(final_budgets[code], LAUNCH_BUDGET_WAN)),
        actions[m["priority"]], kpis[code],
    ]
    for col, val in enumerate(vals, 1):
        fmt = NUM2_FMT if col in {4, 5, 6, 7, 8, 9} else RATIO6_FMT if col == 10 else None
        put(ws_priority, idx, col, val, fmt=fmt)
priority_total_row = PRI_LAST + 1
priority_total_vals = [
    "合计", "8个细分", "-",
    (f"=SUM(D{PRI_FIRST}:D{PRI_LAST})", total_audience_wan), "-",
    (f"=SUM(F{PRI_FIRST}:F{PRI_LAST})", weighted_total),
    (f"=SUM(G{PRI_FIRST}:G{PRI_LAST})", sum(raw_budgets.values())),
    (f"=SUM(H{PRI_FIRST}:H{PRI_LAST})", budget_tail),
    (f"=SUM(I{PRI_FIRST}:I{PRI_LAST})", LAUNCH_BUDGET_WAN),
    (f"=ROUND(I{priority_total_row}/{LAUNCH_BUDGET_WAN},6)", Decimal("1")),
    "预算配置闭合", "勾稽差0.00万元",
]
for col, val in enumerate(priority_total_vals, 1):
    fmt = NUM2_FMT if col in {4, 6, 7, 8, 9} else RATIO6_FMT if col == 10 else None
    put(ws_priority, priority_total_row, col, val, fmt=fmt, bold=True)
autowidth(ws_priority, [10, 30, 10, 14, 12, 14, 14, 12, 14, 12, 42, 42])
wrap_all(ws_priority)

# ---- 受众定义总览 ----
for c, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws_summary, 3, c, h, bold=True, fill=HDR_FILL)
ws_summary.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 目标受众定义结论总览").font = TITLE_FONT
ws_summary.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
summary_specs = [
    ("筛查样本总数", (f"=COUNTA('样本明细测算'!$A${SAMPLE_FIRST}:$A${SAMPLE_LAST})", len(sample_rows)), "户", "附件01筛查样本"),
    ("合格目标样本数", (f"=COUNTIF('样本明细测算'!$Y${SAMPLE_FIRST}:$Y${SAMPLE_LAST},\"是\")", qualified_sample_total), "户", "高意向×装备缺口×可触达"),
    ("样本目标合格率", ("=ROUND(B5/B4,6)", sample_qualified_rate), "比例", "合格目标样本/筛查样本"),
    ("细分受众数", (f"=COUNTA('细分受众测算'!$A${SEG_FIRST}:$A${SEG_LAST})", len(SEGMENTS)), "个", "互斥细分数量"),
    ("目标受众总规模", (f"=SUM('细分受众测算'!$O${SEG_FIRST}:$O${SEG_LAST})", total_audience_wan), "万户", "8个细分区域行自下而上求和"),
    ("老客迁移受众规模", (f"=SUMIF('细分受众测算'!$C${SEG_FIRST}:$C${SEG_LAST},\"{OLD_SOURCE}\",'细分受众测算'!$O${SEG_FIRST}:$O${SEG_LAST})", migration_audience_wan), "万户", "M1-M4"),
    ("增量拉新受众规模", (f"=SUMIF('细分受众测算'!$C${SEG_FIRST}:$C${SEG_LAST},\"{NEW_SOURCE}\",'细分受众测算'!$O${SEG_FIRST}:$O${SEG_LAST})", acquisition_audience_wan), "万户", "N1-N4"),
    ("迁移+拉新闭合差", ("=B8-B9-B10", Decimal("0.00")), "万户", "总规模-迁移受众-拉新受众，应为0"),
    ("一二线受众规模", (f"=SUMIF('细分受众测算'!$D${SEG_FIRST}:$D${SEG_LAST},\"{HIGH_TIER}\",'细分受众测算'!$O${SEG_FIRST}:$O${SEG_LAST})", high_audience_wan), "万户", "M1/M2/N1/N2"),
    ("下沉市场受众规模", (f"=SUMIF('细分受众测算'!$D${SEG_FIRST}:$D${SEG_LAST},\"{LOW_TIER}\",'细分受众测算'!$O${SEG_FIRST}:$O${SEG_LAST})", low_audience_wan), "万户", "M3/M4/N3/N4"),
    ("区域层级闭合差", ("=B8-B12-B13", Decimal("0.00")), "万户", "总规模-一二线-下沉，应为0"),
    ("安全座椅受众规模", (f"=SUMIF('细分受众测算'!$F${SEG_FIRST}:$F${SEG_LAST},\"安全座椅\",'细分受众测算'!$O${SEG_FIRST}:$O${SEG_LAST})", seat_audience_wan), "万户", "M1/N1/N3"),
    ("推车受众规模", (f"=SUMIF('细分受众测算'!$F${SEG_FIRST}:$F${SEG_LAST},\"轻便推车\",'细分受众测算'!$O${SEG_FIRST}:$O${SEG_LAST})+SUMIF('细分受众测算'!$F${SEG_FIRST}:$F${SEG_LAST},\"升级推车\",'细分受众测算'!$O${SEG_FIRST}:$O${SEG_LAST})", stroller_audience_wan), "万户", "M2/M3/N2"),
    ("背带受众规模", (f"=SUMIF('细分受众测算'!$F${SEG_FIRST}:$F${SEG_LAST},\"背带\",'细分受众测算'!$O${SEG_FIRST}:$O${SEG_LAST})", carrier_audience_wan), "万户", "M4/N4"),
    ("品类规模闭合差", ("=B8-B15-B16-B17", Decimal("0.00")), "万户", "总规模-安全座椅-推车-背带，应为0"),
    ("纸尿裤老客观察数", ("='老客迁移分析'!B4", migration_total), "人", "附件02观察样本"),
    ("180天迁移人数", ("='老客迁移分析'!B5", migrated_total), "人", "观察期内迁移者"),
    ("整体180天迁移率", (f"='老客迁移分析'!B{rate_start}", migration_rate), "比例", "迁移人数/观察老客"),
    ("一二线迁移率", (f"='老客迁移分析'!B{rate_start + 1}", tier_migration[HIGH_TIER]["rate"]), "比例", "一二线迁移率"),
    ("下沉市场迁移率", (f"='老客迁移分析'!B{rate_start + 2}", tier_migration[LOW_TIER]["rate"]), "比例", "下沉市场迁移率"),
    ("迁移率层级差", (f"='老客迁移分析'!B{rate_start + 3}", q6(tier_migration[HIGH_TIER]["rate"] - tier_migration[LOW_TIER]["rate"])), "比例", "一二线-下沉，正值表示一二线更高"),
    ("未迁移高潜老客", (f"='老客迁移分析'!B{row_map['未迁移高潜老客']}", nonmigrated_high_total), "人", "老客迁移运营优先池"),
    ("P0细分数量", (f"=COUNTIF('细分受众测算'!$AB${SEG_FIRST}:$AB${SEG_LAST},\"P0\")", priority_counts["P0"]), "个", "综合得分>=75"),
    ("P1细分数量", (f"=COUNTIF('细分受众测算'!$AB${SEG_FIRST}:$AB${SEG_LAST},\"P1\")", priority_counts["P1"]), "个", "65<=综合得分<75"),
    ("P2细分数量", (f"=COUNTIF('细分受众测算'!$AB${SEG_FIRST}:$AB${SEG_LAST},\"P2\")", priority_counts["P2"]), "个", "55<=综合得分<65"),
    ("P3细分数量", (f"=COUNTIF('细分受众测算'!$AB${SEG_FIRST}:$AB${SEG_LAST},\"P3\")", priority_counts["P3"]), "个", "综合得分<55"),
    ("优先级计数闭合差", ("=B8*0+COUNTA('细分受众测算'!$A$4:$A$11)-B27-B28-B29-B30", 0), "个", "细分数量-四优先级合计，应为0"),
    ("首90天预算", (f"='优先级资源配置'!I{priority_total_row}", LAUNCH_BUDGET_WAN), "万元", "P0/P1/P2/P3加权配置"),
    ("预算勾稽差", (f"='优先级资源配置'!I{priority_total_row}-{LAUNCH_BUDGET_WAN}", Decimal("0.00")), "万元", "预算合计-120，应为0"),
    ("一二线平均价格上限", ("=ROUND(('细分受众测算'!N4*'细分受众测算'!O4+'细分受众测算'!N5*'细分受众测算'!O5+'细分受众测算'!N8*'细分受众测算'!O8+'细分受众测算'!N9*'细分受众测算'!O9)/B12,2)", high_avg_price), "元", "按细分受众规模加权"),
    ("下沉市场平均价格上限", ("=ROUND(('细分受众测算'!N6*'细分受众测算'!O6+'细分受众测算'!N7*'细分受众测算'!O7+'细分受众测算'!N10*'细分受众测算'!O10+'细分受众测算'!N11*'细分受众测算'!O11)/B13,2)", low_avg_price), "元", "按细分受众规模加权"),
    ("一二线安全座椅受众占比", ("=ROUND(('细分受众测算'!O4+'细分受众测算'!O8)/B12,6)", high_seat_share), "比例", "一二线安全座椅受众/一二线总受众"),
    ("下沉安全座椅受众占比", ("=ROUND('细分受众测算'!O10/B13,6)", low_seat_share), "比例", "下沉安全座椅受众/下沉总受众"),
]
for ri, row in enumerate(summary_specs, 4):
    vals = list(row)
    if vals[1][0] == "":
        vals[1] = vals[1][1]
    for col, val in enumerate(vals, 1):
        fmt = None
        if col == 2:
            if row[2] in {"万户", "万元", "元"}:
                fmt = NUM2_FMT
            elif row[2] == "比例":
                fmt = RATIO6_FMT
            elif row[2] in {"户", "人", "个"}:
                fmt = INT_FMT
        put(ws_summary, ri, col, val, fmt=fmt)
autowidth(ws_summary, [30, 18, 12, 86])
wrap_all(ws_summary)

# ---- 口径复核与行动 ----
check_rows = [
    ["计数闭合", "120户样本=8个细分样本数合计；96名老客=高/中/低倾向合计；迁移人数=三品类首购迁移合计。", "通过", "样本明细测算/迁移样本明细"],
    ["规模闭合", "目标受众总规模=老客迁移受众+增量拉新受众=一二线受众+下沉受众=三类品类受众；勾稽差均为0.00万户。", "通过", "受众定义总览"],
    ["边界判例", "购买意愿恰好70分计入高意向；迁移间隔恰好180天计入迁移，181天不计入；优先级阈值75/65/55含下界。", "通过", "样本明细测算/迁移样本明细/附件04"],
    ["T6区隔", "T6定义为核心品类存量受众精细化；本题为婴童出行新品类拓展的增量受众定义，重点是老客迁移、拉新人群、区域差异和优先级资源分配。", "通过", "docs/tasks题目档案"],
    ["P0动作", "对P0细分执行规模化投放、渠道共建和每周复盘；预算按优先级权重×受众规模配置。", "执行", "优先级资源配置"],
    ["P1动作", "对P1细分先验证转化效率，达到CAC与转化率门槛后分区域放量。", "执行", "优先级资源配置"],
    ["P2动作", "对P2细分只做小规模A/B测试；未达门槛不得进入规模化投放。", "执行", "优先级资源配置"],
    ["治理动作", "每月刷新迁移率、合格率、需求系数和价格上限；样本配额或区域基盘变化超过10%时重跑受众规模。", "执行", "受众定义总览"],
]
write_table(ws_check, 1, ["复核/行动主题", "结论或动作", "状态", "依据位置"], check_rows,
            widths=[20, 118, 10, 42], title=f"{ENTITY} · {BATCH} 口径复核与行动",
            notes=[f"出具主体：{LEGAL_ENTITY}品牌策略与消费者洞察联合工作组；证据截止{AS_OF_DATE.isoformat()}。"])
wrap_all(ws_check)

# 保存并验证公式缓存。
deliverable_name = f"{ENTITY}_{BATCH}目标受众定义报告.xlsx"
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
    """独立回读交付物缓存，复算样本标记、迁移判定、规模、优先级和预算。"""
    errors = []
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=True)
    wbf = openpyxl.load_workbook(path, data_only=False, read_only=True)
    ws_s = wbv["样本明细测算"]
    ws_m = wbv["迁移样本明细"]
    ws_r = wbv["区域差异矩阵"]
    ws_g = wbv["细分受众测算"]
    ws_p = wbv["优先级资源配置"]
    ws_o = wbv["受众定义总览"]

    sample_by_id = {r["sample_id"]: r for r in sample_rows}
    for row_i in range(SAMPLE_FIRST, SAMPLE_LAST + 1):
        sid = ws_s.cell(row_i, 1).value
        src = sample_by_id[sid]
        if ws_s.cell(row_i, 20).value != src["derived_segment"]:
            errors.append(f"{sid} 细分编号缓存错误")
        flags = src["flags"]
        expected_vals = {
            21: "是" if flags["equipment_gap"] else "否",
            22: "是" if flags["high_intent"] else "否",
            23: "是" if flags["digital"] else "否",
            24: "是" if flags["reachable"] else "否",
            25: "是" if flags["qualified"] else "否",
        }
        for col, exp in expected_vals.items():
            if ws_s.cell(row_i, col).value != exp:
                errors.append(f"{sid} 第{col}列标记缓存错误")

    mig_by_id = {r["customer_id"]: r for r in migration_rows}
    for row_i in range(MIG_FIRST, MIG_LAST + 1):
        cid = ws_m.cell(row_i, 1).value
        src = mig_by_id[cid]
        if int(ws_m.cell(row_i, 21).value) != src["interval_days"]:
            errors.append(f"{cid} 迁移间隔缓存错误")
        if ws_m.cell(row_i, 22).value != ("是" if src["migrated"] else "否"):
            errors.append(f"{cid} 迁移标记缓存错误")
        if ws_m.cell(row_i, 23).value != src["band"]:
            errors.append(f"{cid} 倾向分层缓存错误")
        if ws_m.cell(row_i, 24).value != ("是" if src["nonmigrated_high_potential"] else "否"):
            errors.append(f"{cid} 未迁移高潜缓存错误")

    for row_i in range(REGION_FIRST, REGION_LAST + 1):
        key = (ws_r.cell(row_i, 4).value, ws_r.cell(row_i, 1).value)
        expected = next(r for r in region_segment_rows if (r["code"], r["region"]) == key)
        if q2(D(ws_r.cell(row_i, 14).value)) != expected["size_wan"]:
            errors.append(f"{key} 区域受众规模错误")
        if int(ws_r.cell(row_i, 9).value) != expected["sample_count"]:
            errors.append(f"{key} 区域样本数错误")
        if int(ws_r.cell(row_i, 11).value) != expected["qualified_count"]:
            errors.append(f"{key} 区域合格样本数错误")

    for row_i in range(SEG_FIRST, SEG_LAST + 1):
        code = ws_g.cell(row_i, 1).value
        m = segment_metrics[code]
        checks = [(7, m["sample_count"]), (8, m["qualified_count"]), (15, m["size_wan"]),
                  (16, m["migration_observed_total"]), (17, m["migration_observed_migrated"]),
                  (20, m["verification_score"]), (21, m["fit_score"]), (27, m["priority_score"])]
        for col, exp in checks:
            got = ws_g.cell(row_i, col).value
            if q2(D(got)) != q2(D(exp)):
                errors.append(f"{code} 第{col}列指标错误: {got!r}!={exp!r}")
        if ws_g.cell(row_i, 28).value != m["priority"]:
            errors.append(f"{code} 优先级错误")

    for row_i in range(PRI_FIRST, PRI_LAST + 1):
        code = ws_p.cell(row_i, 1).value
        if q2(D(ws_p.cell(row_i, 9).value)) != final_budgets[code]:
            errors.append(f"{code} 预算配置错误")
    if q2(D(ws_p.cell(priority_total_row, 9).value)) != q2(LAUNCH_BUDGET_WAN):
        errors.append("预算合计不闭合")
    if q2(D(ws_o["B8"].value)) != total_audience_wan:
        errors.append("总览受众总规模错误")
    if q2(D(ws_o["B11"].value)) != D("0.00") or q2(D(ws_o["B14"].value)) != D("0.00") or q2(D(ws_o["B18"].value)) != D("0.00"):
        errors.append("总览规模闭合差非零")
    if q2(D(ws_o["B33"].value)) != high_avg_price or q2(D(ws_o["B34"].value)) != low_avg_price:
        errors.append("总览区域平均价格上限错误")
    if q6(D(ws_o["B35"].value)) != high_seat_share or q6(D(ws_o["B36"].value)) != low_seat_share:
        errors.append("总览区域安全座椅占比错误")
    expected_key_formulas = {
        ("受众定义总览", "B11"): "=B8-B9-B10",
        ("受众定义总览", "B14"): "=B8-B12-B13",
        ("受众定义总览", "B18"): "=B8-B15-B16-B17",
        ("受众定义总览", "B21"): f"='老客迁移分析'!B{rate_start}",
        ("受众定义总览", "B22"): f"='老客迁移分析'!B{rate_start + 1}",
        ("受众定义总览", "B23"): f"='老客迁移分析'!B{rate_start + 2}",
        ("受众定义总览", "B24"): f"='老客迁移分析'!B{rate_start + 3}",
        ("受众定义总览", "B25"): f"='老客迁移分析'!B{row_map['未迁移高潜老客']}",
        ("受众定义总览", "B33"): "=ROUND(('细分受众测算'!N4*'细分受众测算'!O4+'细分受众测算'!N5*'细分受众测算'!O5+'细分受众测算'!N8*'细分受众测算'!O8+'细分受众测算'!N9*'细分受众测算'!O9)/B12,2)",
        ("受众定义总览", "B34"): "=ROUND(('细分受众测算'!N6*'细分受众测算'!O6+'细分受众测算'!N7*'细分受众测算'!O7+'细分受众测算'!N10*'细分受众测算'!O10+'细分受众测算'!N11*'细分受众测算'!O11)/B13,2)",
        ("受众定义总览", "B35"): "=ROUND(('细分受众测算'!O4+'细分受众测算'!O8)/B12,6)",
        ("受众定义总览", "B36"): "=ROUND('细分受众测算'!O10/B13,6)",
        ("细分受众测算", "AA4"): "=ROUND(0.2*(U4+V4+W4+X4+Z4),2)",
        ("优先级资源配置", "I4"): "=ROUND(G4+H4,2)",
    }
    for (sheet, coord), formula in expected_key_formulas.items():
        if wbf[sheet][coord].value != formula:
            errors.append(f"{sheet}!{coord} 关键公式漂移: {wbf[sheet][coord].value!r}")
    return errors


semantic_errors = validate_deliverable_semantics(deliverable_path)
assert not semantic_errors, semantic_errors[:12]
print(f"deliverable semantic validation: errors={len(semantic_errors)}")

# ============================================================
# 七、附件公式误存扫描、spec/TASK/docs、禁用词扫描与 stats.json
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


def pct6_percent(a, b):
    return f"{q6(D(a) * D(100) / D(b)):.6f}%"


def fmt_money(x):
    return f"{q2(x):.2f}"


def fmt_num(x):
    return f"{q2(x):.2f}"


TODAY = date.today().isoformat()
p0_codes = [c for c in SEGMENT_BY_CODE if segment_metrics[c]["priority"] == "P0"]
p1_codes = [c for c in SEGMENT_BY_CODE if segment_metrics[c]["priority"] == "P1"]
p2_codes = [c for c in SEGMENT_BY_CODE if segment_metrics[c]["priority"] == "P2"]
p3_codes = [c for c in SEGMENT_BY_CODE if segment_metrics[c]["priority"] == "P3"]
top_segments = sorted(SEGMENT_BY_CODE, key=lambda c: segment_metrics[c]["priority_score"], reverse=True)[:3]
max_size_segment = max(segment_sizes, key=lambda c: segment_sizes[c])
segment_detail_lines = "\n".join(
    f"- {code} {SEGMENT_BY_CODE[code]['name']}：规模{fmt_num(segment_sizes[code])}万户，综合得分{segment_metrics[code]['priority_score']:.2f}，优先级{segment_metrics[code]['priority']}，首90天预算{fmt_money(final_budgets[code])}万元；核心需求：{SEGMENT_BY_CODE[code]['need'].rstrip('。')}；首选策略：{SEGMENT_BY_CODE[code]['strategy'].rstrip('。')}。"
    for code in SEGMENT_BY_CODE
)
attach_list = "附件01_婴童出行品类受众筛查样本总账.xlsx；附件02_纸尿裤老客迁移观察明细.xlsx；附件03_区域市场基盘与需求系数.xlsx；附件04_受众定义评分与优先级规则矩阵.xlsx；附件05_定性访谈与行为证据索引.xlsx"

prompt = f"""你是{ENTITY}品牌策略与消费者洞察联合工作组的资深品牌目标受众定义专家。公司计划在2026年拓展婴童出行新品类（{CATEGORY_SCOPE}），需要基于附件01-05独立完成新品类拓展目标受众定义，并输出完整Excel报告。请仅依据附件，不要使用外部资料。

必须完成的工作：
1. 建立120户受众筛查样本的互斥细分框架：先按纸尿裤老客/品类新客，再按一二线/下沉市场，再按主场景唯一映射到8个细分，不得重复或遗漏。
2. 按附件04口径计算高意向（购买意愿分>=70）、装备缺口、可触达和合格目标；说明恰好70分的边界处理。
3. 基于96名纸尿裤老客观察明细计算180天迁移人数、整体迁移率、一二线与下沉市场迁移率、倾向分层迁移率、首购品类结构、未迁移高潜老客；说明恰好180天计入、181天不计入。
4. 结合附件03区域基盘和需求系数，按“基础合格家庭×样本结构占比×目标合格率×需求系数”自下而上测算区域×细分受众规模，单位万户。
5. 输出8个细分受众的定义、画像、核心需求、主要阻碍、主攻品类、规模、评分、优先级和首90天触达策略。
6. 对比一二线与下沉市场在受众规模、品类结构、迁移率、价格上限和触达方式上的差异。
7. 按附件04评分权重和阈值计算P0/P1/P2/P3，配置120.00万元首90天测试预算，预算合计勾稽差=0.00万元。

硬性要求：所有总数、比例、规模和金额必须可由附件复算；120户样本计数闭合，96名老客计数闭合，8个细分样本合计闭合；目标受众总规模=老客迁移受众+增量拉新受众=一二线受众+下沉受众=安全座椅+推车+背带受众，勾稽差=0.00万户。比例保留6位小数，规模和金额用Decimal与ROUND_HALF_UP保留2位。交付物中样本标记、迁移判定、区域规模、细分评分、优先级、预算配置和闭合校验必须使用真实Excel公式，并保留可回读的计算结果。"""

steps = [
    "读取附件04细分定义、合格目标、迁移窗口、评分权重和优先级阈值，锁定互斥映射与边界口径。",
    "读取附件01筛查样本，逐户判定细分编号、装备缺口、高意向、数字/门店可触达和合格目标标记。",
    "读取附件02老客迁移观察明细，计算迁移间隔、180天内迁移、迁移倾向分层和未迁移高潜标记。",
    "读取附件03区域基盘，按区域、层级、客户来源和细分计算样本结构占比、目标合格率和区域受众规模。",
    "汇总8个细分的样本、合格率、受众规模、迁移验证、需求强度、触达可行性、商业质量和综合优先级得分。",
    "对比一二线与下沉市场的规模、品类结构、迁移率、价格上限和触达差异，并识别P0/P1/P2/P3。",
    "按优先级权重×受众规模配置120.00万元首90天预算，完成计数闭合、规模闭合、预算勾稽和公式缓存校验。",
]

golden = f"""《{ENTITY}_{BATCH}目标受众定义报告》目标结论

一、总体受众结论
本次新品类拓展共识别8个互斥目标细分，目标受众总规模{fmt_num(total_audience_wan)}万户。其中纸尿裤老客迁移受众{fmt_num(migration_audience_wan)}万户，占{pct6_percent(migration_audience_wan, total_audience_wan)}；增量拉新受众{fmt_num(acquisition_audience_wan)}万户，占{pct6_percent(acquisition_audience_wan, total_audience_wan)}。迁移+拉新与总规模闭合，勾稽差0.00万户。

二、受众规模与优先级
P0细分为{'、'.join(p0_codes) if p0_codes else '无'}，P1细分为{'、'.join(p1_codes) if p1_codes else '无'}，P2细分为{'、'.join(p2_codes) if p2_codes else '无'}，P3细分为{'、'.join(p3_codes) if p3_codes else '无'}。综合得分前三位为{'、'.join(top_segments)}。最大细分为{max_size_segment}{SEGMENT_BY_CODE[max_size_segment]['name']}，规模{fmt_num(segment_sizes[max_size_segment])}万户。8个细分的规模、得分、优先级、预算和首轮策略如下：
{segment_detail_lines}

三、纸尿裤老客迁移
96名纸尿裤老客中，180天内迁移{migrated_total}人，整体迁移率{q6(migration_rate * D(100)):.6f}%。一二线迁移率{q6(tier_migration[HIGH_TIER]['rate'] * D(100)):.6f}%（{tier_migration[HIGH_TIER]['migrated']}/{tier_migration[HIGH_TIER]['total']}），下沉市场迁移率{q6(tier_migration[LOW_TIER]['rate'] * D(100)):.6f}%（{tier_migration[LOW_TIER]['migrated']}/{tier_migration[LOW_TIER]['total']}），一二线高{q6((tier_migration[HIGH_TIER]['rate'] - tier_migration[LOW_TIER]['rate']) * D(100)):.6f}个百分点。高倾向老客迁移率{q6(band_migration['高']['rate'] * D(100)):.6f}%，中倾向{q6(band_migration['中']['rate'] * D(100)):.6f}%，低倾向{q6(band_migration['低']['rate'] * D(100)):.6f}%。首购品类迁移结构为安全座椅{category_migrated_counts['安全座椅']}人、推车{category_migrated_counts['推车']}人、背带{category_migrated_counts['背带']}人，合计{migrated_total}人闭合。未迁移高潜老客{nonmigrated_high_total}人，应作为CRM第一波迁移运营池。

四、品类与区域差异
安全座椅受众{fmt_num(seat_audience_wan)}万户，推车受众{fmt_num(stroller_audience_wan)}万户，背带受众{fmt_num(carrier_audience_wan)}万户，品类合计与总规模闭合。一二线受众{fmt_num(high_audience_wan)}万户，下沉市场受众{fmt_num(low_audience_wan)}万户；一二线平均可接受价格上限{fmt_num(high_avg_price)}元，下沉市场{fmt_num(low_avg_price)}元。一二线安全座椅受众占比{q6(high_seat_share * D(100)):.6f}%，下沉市场为{q6(low_seat_share * D(100)):.6f}%；下沉市场背带/入门出行需求更重，触达更依赖县域门店、本地短视频和性价比组合。

五、边界判例
购买意愿恰好70分计入高意向；迁移间隔恰好180天计入迁移，181天不计入；优先级阈值75/65/55均含下界。交付物已在样本明细和迁移明细中保留这些边界判例。

六、首90天资源配置
首90天测试预算120.00万元，按优先级权重（P0/P1/P2/P3=1.00/0.75/0.50/0.25）×受众规模加权配置。预算原始分项、尾差调整和最终配置见交付物「优先级资源配置」，预算合计{fmt_money(sum(final_budgets.values()))}万元，勾稽差0.00万元。

七、交付物说明
交付物为《{deliverable_name}》，包含受众定义总览、细分受众测算、样本明细测算、老客迁移分析、迁移样本明细、区域差异矩阵、优先级资源配置、口径复核与行动8张工作表。样本标记、迁移判定、区域规模、评分、优先级、预算和闭合校验使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

rubrics = [
    ["互斥受众细分框架完整性",
     "正确按客户来源（纸尿裤老客/品类新客）×区域层级（一二线/下沉市场）×主场景建立8个互斥细分，逐户映射120户样本，无遗漏、无重复、无串项，并清楚说明每个细分的定义边界。",
     "新品类受众定义的第一控制点是互斥性；如果同一家庭可同时进入多个细分，规模、优先级和预算都会被重复计算。",
     "附件01「筛查样本明细」、附件04「细分定义规则」；交付物「样本明细测算」T列、「细分受众测算」A-F列。",
     "样本总数120户；8个细分样本数合计120；每个细分样本数与交付物缓存一致。",
     "细分命名可略有差异，但必须保留客户来源、区域层级和主场景三维互斥逻辑；不得只用单一人口属性分组。",
     "只按年龄段或收入分组、未区分老客与新客、把同一家庭重复计入多个场景、样本计数不闭合。"],
    ["合格目标判定与边界口径",
     f"严格按高意向、装备缺口、可触达三项同时成立判定合格目标；识别合格目标样本{qualified_sample_total}户，样本目标合格率{q6(sample_qualified_rate * D(100)):.6f}%，购买意愿恰好70分计入高意向。",
     "合格目标是把泛人群转化为可运营受众的关键门槛；三项条件缺一不可，边界必须一致，否则区域规模无法复算。",
     "附件01「筛查样本明细」「字段口径」、附件04「合格与迁移口径」；交付物「样本明细测算」U-Y列。",
     f"合格目标{qualified_sample_total}/120户；合格率{q6(sample_qualified_rate * D(100)):.6f}%；70分边界判例为计入。",
     "内容触达偏好为数字渠道或门店可触达任一成立即算可触达；装备齐全以外状态均算有缺口。",
     "把70分排除、把装备齐全仍算缺口、要求数字和门店同时可触达、只给汇总不保留逐户判定。"],
    ["纸尿裤老客180天迁移分析",
     f"正确计算96名纸尿裤老客中180天内迁移{migrated_total}人，整体迁移率{q6(migration_rate * D(100)):.6f}%；一二线{tier_migration[HIGH_TIER]['migrated']}/{tier_migration[HIGH_TIER]['total']}，下沉{tier_migration[LOW_TIER]['migrated']}/{tier_migration[LOW_TIER]['total']}；恰好180天计入、181天不计入。",
     "迁移率是老客跨品类运营优先级的核心验证指标；观察窗口边界不一致会直接改变老客迁移受众规模和CRM名单。",
     "附件02「迁移观察明细」「字段口径」；交付物「迁移样本明细」U-X列、「老客迁移分析」。",
     f"整体迁移率{q6(migration_rate * D(100)):.6f}%；一二线{q6(tier_migration[HIGH_TIER]['rate'] * D(100)):.6f}%；下沉{q6(tier_migration[LOW_TIER]['rate'] * D(100)):.6f}%；180/181天边界判例正确。",
     "首次出行订单日期空白按未迁移处理；181天及以后可在观察期备注，但不得计入180天迁移。",
     "按下单支付外的无关日期计算、把181天误算迁移、只算整体率不拆分层级、忽略老客观察总数闭合。"],
    ["迁移倾向分层与未迁移高潜识别",
     f"正确按70/50分阈值划分高/中/低倾向：高倾向{band_migration['高']['total']}人、中倾向{band_migration['中']['total']}人、低倾向{band_migration['低']['total']}人；迁移率分别为{q6(band_migration['高']['rate'] * D(100)):.6f}%/{q6(band_migration['中']['rate'] * D(100)):.6f}%/{q6(band_migration['低']['rate'] * D(100)):.6f}%；识别未迁移高潜老客{nonmigrated_high_total}人。",
     "倾向分层的价值在于验证迁移模型是否单调，并把未迁移高潜老客转化为先发运营池；只看已迁移人群会漏掉增量运营机会。",
     "附件02「迁移观察明细」迁移倾向原始分；交付物「迁移样本明细」W-X列、「老客迁移分析」。",
     f"高/中/低人数42/34/20；未迁移高潜{nonmigrated_high_total}人；倾向人数合计96。",
     "迁移倾向原始分是观察开始日前已有输入，不得用后续是否购买反推分层。",
     "把已迁移结果当成分层依据、未验证单调性、漏掉未迁移高潜、三层人数合计不等于96。"],
    ["区域×细分受众规模测算",
     f"按基础合格家庭×样本结构占比×目标合格率×需求系数自下而上测算32个区域×细分单元，并汇总目标受众总规模{fmt_num(total_audience_wan)}万户；老客迁移{fmt_num(migration_audience_wan)}万户、增量拉新{fmt_num(acquisition_audience_wan)}万户。",
     "受众规模必须从区域基盘自下而上计算，不能用全国均值一次性摊派；否则会掩盖一二线和下沉市场的需求系数与结构差异。",
     "附件01「筛查样本明细」、附件03「区域市场基盘」、附件04「合格与迁移口径」；交付物「区域差异矩阵」「细分受众测算」O列。",
     f"总规模{fmt_num(total_audience_wan)}万户；迁移{fmt_num(migration_audience_wan)}万户；拉新{fmt_num(acquisition_audience_wan)}万户；规模勾稽差0.00万户；单位必须为万户。",
     "区域需求系数只用于规模校准，不改变样本互斥归属；规模保留2位小数，比例保留6位小数。",
     "直接用样本数当市场规模、漏乘合格率或需求系数、把人和万户混用、从总规模倒挤区域数导致无法审计。"],
    ["跨区域差异解读",
     f"正确对比一二线受众{fmt_num(high_audience_wan)}万户与下沉市场受众{fmt_num(low_audience_wan)}万户；一二线迁移率{q6(tier_migration[HIGH_TIER]['rate'] * D(100)):.6f}%高于下沉{q6(tier_migration[LOW_TIER]['rate'] * D(100)):.6f}%；一二线平均价格上限{fmt_num(high_avg_price)}元，下沉{fmt_num(low_avg_price)}元，并解释品类结构和触达方式差异。",
     "跨区域差异不是简单规模排名，必须同时解释迁移效率、品类结构、价格承受力和触达渠道，否则无法指导新品类进入策略。",
     "附件02「迁移观察明细」、附件03「区域市场基盘」；交付物「受众定义总览」「区域差异矩阵」「细分受众测算」。",
     f"层级规模差{fmt_num(abs(high_audience_wan - low_audience_wan))}万户；迁移率层级差{q6((tier_migration[HIGH_TIER]['rate'] - tier_migration[LOW_TIER]['rate']) * D(100)):.6f}个百分点；价格上限差{fmt_num(high_avg_price - low_avg_price)}元。",
     "一二线与下沉市场可分别存在高价值和高规模优势，结论不应简化为单一市场优先。",
     "只比较总人口、不看老客迁移率、忽略价格敏感度、把一二线经验无调整复制到下沉市场。"],
    ["细分画像、需求场景与证据链",
     "8个细分均需给出清晰定义、画像、核心需求、主要阻碍、主攻品类和首选触达策略，并用附件05定性证据解释场景动机；不得只输出数字表格。",
     "品牌目标受众定义必须能指导产品卖点、内容创意和渠道动作；定性证据用于解释为什么存在需求，而不是替代规模测算。",
     "附件05「定性证据明细」、附件04「细分定义规则」；交付物「细分受众测算」AC-AF列、「口径复核与行动」。",
     "8个细分全部具备定义/需求/阻碍/策略四要素；证据引用与区域层级、客户来源、场景一致。",
     "措辞可不同，但必须区分自驾安全、城市通勤、装备升级、祖辈便携、县域自驾和乡镇多用等核心场景。",
     "只写年龄收入标签、所有细分共用同一套卖点、证据与场景不匹配、把访谈语录直接外推为规模。"],
    ["评分、优先级与资源分配",
     f"按需求强度、受众契合、规模潜力、触达可行、商业质量五项各20%实算综合得分；正确输出P0={priority_counts['P0']}个、P1={priority_counts['P1']}个、P2={priority_counts['P2']}个、P3={priority_counts['P3']}个，并按优先级权重×受众规模配置120.00万元预算，勾稽差0.00万元。",
     "优先级必须同时反映需求、验证、规模、触达和商业质量；预算分配必须落到细分层，不能只在文本中写‘重点投入’。",
     "附件04「评分权重优先级」；交付物「细分受众测算」U-AB列、「优先级资源配置」。",
     f"P0/P1/P2/P3计数={priority_counts['P0']}/{priority_counts['P1']}/{priority_counts['P2']}/{priority_counts['P3']}；预算合计120.00万元；尾差调整后勾稽差0.00万元。",
     "优先级阈值75/65/55含下界；尾差可归入加权规模最大的细分，但必须单独列示。",
     "评分权重缺失或合计不是100%、只按规模排序、预算合计不等于120万元、尾差不透明。"],
    ["计数闭合、公式与缓存可复算性",
     "交付物必须保留样本标记、迁移判定、区域规模、细分评分、优先级、预算和闭合校验的真实Excel公式；OOXML缓存回读零误差；120户样本、96名老客、8个细分、品类规模、区域规模和预算均闭合。",
     "可复算性是本题底线；品牌受众定义涉及多层推算，硬编码结果无法审计，也无法在输入更新后复用。",
     "交付物全部工作表，尤其「受众定义总览」「细分受众测算」「区域差异矩阵」「优先级资源配置」。",
     "规模和预算勾稽差均为0.00；比例6位小数；规模/金额2位小数；公式缓存零误差；COUNTIFS判据使用显式字面量。",
     "公式可采用等效Excel写法，但必须能从表内输入追溯到结果，且打开文件前缓存值可回读。",
     "用静态值冒充公式、缺少缓存、区域或品类合计不等于总规模、预算勾稽差非零、样本计数不闭合。"],
    ["新品类拓展治理与T6区隔（加分项）",
     "明确说明本题是婴童出行新品类拓展的增量受众定义，区别于T6核心品类存量受众精细化；提出月度刷新迁移率、合格率、需求系数和价格上限，样本或区域基盘变化超过10%时重跑规模，并把未迁移高潜老客接入CRM运营。",
     "高质量答案不仅完成一次测算，还把新品类受众定义沉淀为可刷新治理机制，避免与核心品类存量精细化混用口径。",
     "交付物「口径复核与行动」「受众定义总览」；docs/tasks题目档案的场景区隔。",
     "至少提出3项可执行治理动作，其中1项必须明确T6/T7区隔，1项必须覆盖未迁移高潜老客运营。",
     "治理建议可按流程或系统实现，但不得改变本题已规定的互斥细分和180天迁移口径。",
     "把本题写成纸尿裤存量人群精细化、只泛泛写定期复盘、未说明刷新触发条件、未处理老客迁移与新客拉新的差异。"],
]

spec = {
    "tid": TID,
    "s2": "品牌定位与传播规划工作流",
    "s3": "定义品牌目标受众",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "10年以上母婴品牌消费者洞察、品类拓展受众定义与CRM分层运营经验，主导过婴童出行、纸尿裤、喂养用品等品类的人群细分、老客跨品类迁移、区域市场进入和新客拉新优先级评估；熟悉互斥人群框架、样本配额、迁移窗口、区域规模自下而上测算、评分优先级和预算加权配置，能够把定性证据与可复算Excel底稿转化为品牌增长决策。",
    "prompt": prompt,
    "attach_list": attach_list,
    "long_attach1": "5份附件分别承载120户受众筛查样本、96名纸尿裤老客180天迁移观察、16个区域×层级×客户来源市场基盘、细分/合格/迁移/评分/优先级规则、44条定性访谈与行为证据。新品类目标受众定义必须跨附件关联样本结构、迁移验证、区域基盘、需求系数和定性证据，缺少任一附件都无法唯一复算合格目标、迁移率、区域受众规模、优先级或预算配置，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": "理想回复附件是完整Excel新品类目标受众定义报告，内含120户样本逐户标记、96名老客迁移判定、32个区域×细分规模测算、8个细分画像与评分、一二线/下沉差异、P0/P1/P2/P3和120万元首90天预算配置，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐户证据链、COUNTIFS复核、规模自下而上汇总和预算勾稽，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "品牌目标受众定义专家",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

task_md = f'''---
title: 定义品牌目标受众 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 定义品牌目标受众 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 品牌定位与传播规划工作流 |
| 三级Skill | 定义品牌目标受众 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY} 品牌策略与消费者洞察联合工作组：2026年拓展婴童出行新品类（{CATEGORY_SCOPE}）。任务链路为互斥细分→合格目标判定→纸尿裤老客180天迁移→区域×细分规模自下而上测算→一二线/下沉差异→8个细分画像与优先级→120万元首90天预算配置。

meta 说明：本题为 wave_58 T7 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 样本与细分：120户筛查样本，合格目标{qualified_sample_total}户，合格率{q6(sample_qualified_rate * D(100)):.6f}%；8个互斥细分样本合计120闭合。
- 目标受众：总规模{fmt_num(total_audience_wan)}万户；老客迁移{fmt_num(migration_audience_wan)}万户，增量拉新{fmt_num(acquisition_audience_wan)}万户；勾稽差0.00万户。
- 区域结构：一二线{fmt_num(high_audience_wan)}万户，下沉市场{fmt_num(low_audience_wan)}万户；区域闭合差0.00万户。
- 老客迁移：96名纸尿裤老客，180天迁移{migrated_total}人，整体迁移率{q6(migration_rate * D(100)):.6f}%；一二线{q6(tier_migration[HIGH_TIER]['rate'] * D(100)):.6f}%，下沉{q6(tier_migration[LOW_TIER]['rate'] * D(100)):.6f}%。
- 倾向分层：高/中/低倾向42/34/20人，迁移率{q6(band_migration['高']['rate'] * D(100)):.6f}%/{q6(band_migration['中']['rate'] * D(100)):.6f}%/{q6(band_migration['低']['rate'] * D(100)):.6f}%；未迁移高潜{nonmigrated_high_total}人。
- 品类规模：安全座椅{fmt_num(seat_audience_wan)}万户、推车{fmt_num(stroller_audience_wan)}万户、背带{fmt_num(carrier_audience_wan)}万户；品类闭合差0.00万户。
- 优先级：P0/P1/P2/P3={priority_counts['P0']}/{priority_counts['P1']}/{priority_counts['P2']}/{priority_counts['P3']}；预算120.00万元，勾稽差0.00万元。
- 交付物公式：{len(expected_cache)}个公式单元格，OOXML缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_婴童出行品类受众筛查样本总账.xlsx、附件02_纸尿裤老客迁移观察明细.xlsx、附件03_区域市场基盘与需求系数.xlsx、附件04_受众定义评分与优先级规则矩阵.xlsx、附件05_定性访谈与行为证据索引.xlsx
- `deliverables/`（1）：{deliverable_name}（8表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 定义品牌目标受众 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 定义品牌目标受众

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 品牌定位与传播规划工作流 |
| 三级Skill | 定义品牌目标受众 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY}拓展婴童出行新品类（{CATEGORY_SCOPE}）：识别增量人群、分析纸尿裤老客180天迁移、比较一二线与下沉市场、测算8个互斥细分受众规模并确定P0/P1/P2/P3和首90天预算 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是**新品类拓展的增量受众定义**：目标是把棉朵BloomBaby从纸尿裤等核心品类延伸到婴童出行品类，回答“哪些新客要拉新、哪些纸尿裤老客可迁移、先做什么区域和细分”。
- T6是**核心品类存量受众精细化**：围绕既有纸尿裤核心人群做存量分层、画像量化和需求场景映射，不以新品类迁移/拉新为主要决策目标。
- 本题核心证据是120户新品类筛查样本、96名纸尿裤老客180天迁移观察、区域市场基盘和定性证据；不可把它写成纸尿裤存量人群运营报告。
- 迁移与拉新必须分开：M1-M4是老客迁移受众，N1-N4是增量拉新受众；总规模只在汇总层相加，细分层互斥。
- 一二线与下沉市场差异必须同时覆盖迁移率、品类结构、价格承受力和触达方式，不得只比较人口规模。

## 关键数字（tmp/stats.json 实算）

- 样本：120户筛查样本；合格目标{qualified_sample_total}户，合格率{q6(sample_qualified_rate * D(100)):.6f}%。
- 细分样本：M1/M2/M3/M4={sample_metrics['M1']['sample_count']}/{sample_metrics['M2']['sample_count']}/{sample_metrics['M3']['sample_count']}/{sample_metrics['M4']['sample_count']}户；N1/N2/N3/N4={sample_metrics['N1']['sample_count']}/{sample_metrics['N2']['sample_count']}/{sample_metrics['N3']['sample_count']}/{sample_metrics['N4']['sample_count']}户；合计120闭合。
- 目标受众：总规模{fmt_num(total_audience_wan)}万户；老客迁移{fmt_num(migration_audience_wan)}万户；增量拉新{fmt_num(acquisition_audience_wan)}万户；迁移+拉新勾稽差0.00万户。
- 区域：一二线{fmt_num(high_audience_wan)}万户；下沉市场{fmt_num(low_audience_wan)}万户；层级勾稽差0.00万户。
- 品类：安全座椅{fmt_num(seat_audience_wan)}万户；推车{fmt_num(stroller_audience_wan)}万户；背带{fmt_num(carrier_audience_wan)}万户；品类勾稽差0.00万户。
- 老客迁移：96名纸尿裤老客；180天迁移{migrated_total}人，迁移率{q6(migration_rate * D(100)):.6f}%；平均迁移间隔{avg_migration_days}天。
- 区域迁移：一二线{tier_migration[HIGH_TIER]['migrated']}/{tier_migration[HIGH_TIER]['total']}={q6(tier_migration[HIGH_TIER]['rate'] * D(100)):.6f}%；下沉{tier_migration[LOW_TIER]['migrated']}/{tier_migration[LOW_TIER]['total']}={q6(tier_migration[LOW_TIER]['rate'] * D(100)):.6f}%；层级差{q6((tier_migration[HIGH_TIER]['rate'] - tier_migration[LOW_TIER]['rate']) * D(100)):.6f}个百分点。
- 倾向迁移：高倾向{band_migration['高']['migrated']}/{band_migration['高']['total']}={q6(band_migration['高']['rate'] * D(100)):.6f}%；中倾向{q6(band_migration['中']['rate'] * D(100)):.6f}%；低倾向{q6(band_migration['低']['rate'] * D(100)):.6f}%；未迁移高潜{nonmigrated_high_total}人。
- 首购品类迁移：安全座椅{category_migrated_counts['安全座椅']}人、推车{category_migrated_counts['推车']}人、背带{category_migrated_counts['背带']}人，合计{migrated_total}闭合。
- 优先级：P0={priority_counts['P0']}个（{'、'.join(p0_codes) if p0_codes else '无'}），P1={priority_counts['P1']}个（{'、'.join(p1_codes) if p1_codes else '无'}），P2={priority_counts['P2']}个（{'、'.join(p2_codes) if p2_codes else '无'}），P3={priority_counts['P3']}个（{'、'.join(p3_codes) if p3_codes else '无'}）。
- 预算：首90天120.00万元；尾差调整细分{budget_adjust_code}，调整{fmt_money(budget_tail)}万元；最终合计{fmt_money(sum(final_budgets.values()))}万元，勾稽差0.00万元。
- 公式质量：交付物{len(expected_cache)}个公式单元格，OOXML缓存值回读零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_婴童出行品类受众筛查样本总账.xlsx, 附件02_纸尿裤老客迁移观察明细.xlsx, 附件03_区域市场基盘与需求系数.xlsx, 附件04_受众定义评分与优先级规则矩阵.xlsx, 附件05_定性访谈与行为证据索引.xlsx |
| `deliverables/`（GT） | {deliverable_name}（8表：受众定义总览/细分受众测算/样本明细测算/老客迁移分析/迁移样本明细/区域差异矩阵/优先级资源配置/口径复核与行动，含真实Excel公式与OOXML缓存值） |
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
    category_scope=CATEGORY_SCOPE,
    as_of_date=AS_OF_DATE.isoformat(),
    scenario="婴童出行新品类拓展的增量受众定义、现有纸尿裤老客迁移分析、跨区域差异与受众优先级",
    meta_contract=dict(meta_hit=False, skill_desc_blank=True, roles_blank=True, ability_options_blank=True,
                       ability_pick_empty=True, difficulty="high", online=False),
    scope=dict(
        sample_households=len(sample_rows), migration_customers=migration_total, segments=len(SEGMENTS),
        regions=REGIONS, market_cells=len(MARKET_ROWS), qualitative_evidence_rows=len(evidence_rows),
        migration_obs_start=OBS_START.isoformat(), migration_cutoff=MIGRATION_CUTOFF.isoformat(), obs_end=OBS_END.isoformat(),
    ),
    segmentation=dict(
        definitions=[{k: seg[k] for k in ["code", "name", "source", "tier", "scenario", "product", "quota", "qualified_target"]} for seg in SEGMENTS],
        sample_counts={c: sample_metrics[c]["sample_count"] for c in SEGMENT_BY_CODE},
        qualified_counts={c: sample_metrics[c]["qualified_count"] for c in SEGMENT_BY_CODE},
        qualified_rates={c: float(sample_metrics[c]["qualified_rate"]) for c in SEGMENT_BY_CODE},
        sample_count_closure=sum(m["sample_count"] for m in sample_metrics.values()) == len(sample_rows),
        qualified_sample_total=qualified_sample_total,
        sample_qualified_rate=float(sample_qualified_rate),
    ),
    audience_size_wan=dict(
        total=float(total_audience_wan), migration=float(migration_audience_wan), acquisition=float(acquisition_audience_wan),
        high_tier=float(high_audience_wan), low_tier=float(low_audience_wan),
        by_segment={c: float(segment_sizes[c]) for c in SEGMENT_BY_CODE},
        by_region_segment=[{k: (float(v) if isinstance(v, Decimal) else v) for k, v in r.items()} for r in region_segment_rows],
        seat=float(seat_audience_wan), stroller=float(stroller_audience_wan), carrier=float(carrier_audience_wan),
        closure_migration_acquisition=0.0, closure_tier=0.0, closure_category=0.0,
    ),
    migration=dict(
        total_customers=migration_total, migrated_180=migrated_total, migration_rate=float(migration_rate),
        avg_migration_days=float(avg_migration_days),
        tier={tier: dict(total=tier_migration[tier]["total"], migrated=tier_migration[tier]["migrated"], rate=float(tier_migration[tier]["rate"])) for tier in (HIGH_TIER, LOW_TIER)},
        tier_rate_gap=float(q6(tier_migration[HIGH_TIER]["rate"] - tier_migration[LOW_TIER]["rate"])),
        bands={band: dict(total=band_migration[band]["total"], migrated=band_migration[band]["migrated"], rate=float(band_migration[band]["rate"])) for band in ["高", "中", "低"]},
        category_migrated_counts=dict(category_migrated_counts),
        category_closure=migrated_total == sum(category_migrated_counts.values()),
        nonmigrated_high_potential=nonmigrated_high_total,
        exact_180_count=exact_180_count, late_181_count=late_181_count,
    ),
    regional_difference=dict(
        high_avg_price_ceiling=float(high_avg_price), low_avg_price_ceiling=float(low_avg_price),
        price_gap=float(high_avg_price - low_avg_price),
        high_seat_audience_wan=float(high_seat_wan), low_seat_audience_wan=float(low_seat_wan),
        high_seat_share=float(high_seat_share), low_seat_share=float(low_seat_share),
        migration_rate_gap=float(q6(tier_migration[HIGH_TIER]["rate"] - tier_migration[LOW_TIER]["rate"])),
    ),
    scoring_priority=dict(
        weights={"需求强度": 0.2, "受众契合": 0.2, "规模潜力": 0.2, "触达可行": 0.2, "商业质量": 0.2},
        metrics={c: {k: (float(v) if isinstance(v, Decimal) else v) for k, v in segment_metrics[c].items()} for c in SEGMENT_BY_CODE},
        priority_counts=dict(priority_counts), priority_ids={"P0": p0_codes, "P1": p1_codes, "P2": p2_codes, "P3": p3_codes},
        top_segments=top_segments,
    ),
    budget_wan=dict(
        total_budget=float(LAUNCH_BUDGET_WAN), weights={k: float(v) for k, v in priority_weight.items()},
        weighted_sizes={c: float(weighted_sizes[c]) for c in SEGMENT_BY_CODE}, weighted_total=float(weighted_total),
        raw_budgets={c: float(raw_budgets[c]) for c in SEGMENT_BY_CODE}, tail_adjust_code=budget_adjust_code,
        tail_adjustment=float(budget_tail), final_budgets={c: float(final_budgets[c]) for c in SEGMENT_BY_CODE},
        closure_difference=0.0,
    ),
    boundary_cases=dict(
        intent_exact_70="购买意愿恰好70分计入高意向",
        migration_exact_180="首次出行订单间隔恰好180天计入迁移",
        migration_late_181="首次出行订单间隔181天不计入180天迁移",
        priority_thresholds="P0>=75，P1>=65，P2>=55，均含下界",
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
    assertions=dict(
        sample_total_is_120=len(sample_rows) == 120,
        migration_total_is_96=len(migration_rows) == 96,
        segment_count_is_8=len(SEGMENTS) == 8,
        sample_count_closure=sum(m["sample_count"] for m in sample_metrics.values()) == len(sample_rows),
        sample_qualified_closure=sum(m["qualified_count"] for m in sample_metrics.values()) == qualified_sample_total,
        audience_closure_migration_acquisition=q2(migration_audience_wan + acquisition_audience_wan) == total_audience_wan,
        audience_closure_tier=q2(high_audience_wan + low_audience_wan) == total_audience_wan,
        audience_closure_category=q2(seat_audience_wan + stroller_audience_wan + carrier_audience_wan) == total_audience_wan,
        migration_count_closure=migrated_total == sum(category_migrated_counts.values()),
        migration_band_closure=sum(band_migration[b]["total"] for b in ["高", "中", "低"]) == migration_total,
        migration_tier_closure=sum(tier_migration[t]["total"] for t in (HIGH_TIER, LOW_TIER)) == migration_total,
        migration_rate_monotonic=band_migration["高"]["rate"] > band_migration["中"]["rate"] > band_migration["低"]["rate"],
        priority_closure=sum(priority_counts.values()) == len(SEGMENTS),
        budget_closure=q2(sum(final_budgets.values())) == q2(LAUNCH_BUDGET_WAN),
        evidence_count_closure=sum(evidence_counts.values()) == len(evidence_rows),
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
    "sample": len(sample_rows), "qualified": qualified_sample_total,
    "segments": len(SEGMENTS), "audience_wan": float(total_audience_wan),
    "migration_wan": float(migration_audience_wan), "acquisition_wan": float(acquisition_audience_wan),
    "high_wan": float(high_audience_wan), "low_wan": float(low_audience_wan),
    "migrated": migrated_total, "migration_rate": float(migration_rate),
    "priority_counts": dict(priority_counts), "budget_wan": float(LAUNCH_BUDGET_WAN),
    "formulas": len(expected_cache),
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
