#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037456608087871 商品内容与合规审核工作流 > 检查商品禁限售规则（P2，meta_hit=false）
场景：棉朵BloomBaby 2026-02 美墨跨境商家准入清单核验。40 个母婴小家电/儿童玩具申请
      按禁售、限售、条件可售三分支分流；禁售命中硬阻断；USD/MXN 保证金分币种实算。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037456608087871"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
COMPANY = "棉朵（上海）母婴科技有限公司"
BATCH_ID = "USMX-2026-02"
BATCH_MONTH = "2026-02"
REVIEW_DATE = date(2026, 2, 27)
APPLICATION_START = date(2026, 2, 2)
TOTAL_APPLICATIONS = 40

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

INT_FMT = "#,##0"
NUM2_FMT = "0.00"
PCT6_FMT = "0.000000%"
PCT1_FMT = "0.0%"
DATE_FMT = "yyyy-mm-dd"
MONEY_USD_FMT = '$#,##0'
MONEY_MXN_FMT = 'MX$#,##0'


def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    """写单元格；val=(公式, 缓存值) 时记录 OOXML 缓存。"""
    cell = ws.cell(row=row, column=col)
    if isinstance(val, tuple) and len(val) == 2 and isinstance(val[0], str) and val[0].startswith("="):
        cell.value = val[0]
        FORMULA_CACHE[(ws.title, f"{get_column_letter(col)}{row}")] = val[1]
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


def write_table(ws, start_row, headers, rows, fmts=None, widths=None, title=None, notes=None,
                bold_last=False):
    """写标题+表头+数据。数据严格从 header_row+1 起，返回 (header, first, last)。"""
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
            put(ws, rr, c, v, fmt=(fmts or {}).get(c), bold=(bold_last and ri == len(rows) - 1))
    last_data_row = first_data_row + len(rows) - 1 if rows else header_row
    if widths:
        autowidth(ws, widths)
    if notes:
        nr = last_data_row + 2
        for n in notes:
            ws.cell(row=nr, column=1, value=n).font = NOTE_FONT
            ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=len(headers))
            nr += 1
    wrap_all(ws, 1)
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
                if isinstance(val, float):
                    v_el.text = repr(val)
                else:
                    v_el.text = str(val)
        files[xml_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, content in files.items():
            zout.writestr(name, content)
    FORMULA_CACHE.clear()
    return expected


def verify_formula_cache(path, expected):
    """同时回读公式形态与 data_only 缓存值，要求零误差。"""
    wbf = openpyxl.load_workbook(path, data_only=False, read_only=True)
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=True)
    errors = []
    for (sheet, coord), exp in expected.items():
        fval = wbf[sheet][coord].value
        cval = wbv[sheet][coord].value
        if not (isinstance(fval, str) and fval.startswith("=")):
            errors.append(f"{sheet}!{coord} 未保留公式: {fval!r}")
            continue
        if isinstance(exp, (int, float)) and not isinstance(exp, bool):
            try:
                ok = cval is not None and abs(float(cval) - float(exp)) <= 1e-8
            except Exception:
                ok = False
            if not ok:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
        elif cval != exp:
            errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
    return errors


def dec2(value):
    return Decimal(str(value)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def pct6(a, b):
    return round(a / b, 6) if b else 0.0

# ============================================================
# 二、规则矩阵、商品属性模板与 40 件申请输入
# ============================================================
RULES = {
    # 禁售规则：命中任一条即硬阻断，优先级高于限售与条件可售。
    "PB-US-BATT-01": dict(branch="禁售", priority=10, market_scope="US", category_scope="儿童玩具",
        name="US 0-3岁玩具纽扣电池仓无需工具可开启",
        trigger="age_under3=true 且 button_battery_accessible=true 且 market=US",
        rationale="纽扣电池直接可触及属于平台禁售硬阻断；不得用警示标签、保证金或资质替代。",
        remediation="无本批次补救路径；须重构电池仓后作为新申请。"),
    "PB-MX-BATT-02": dict(branch="禁售", priority=11, market_scope="MX", category_scope="儿童玩具",
        name="MX 0-6岁玩具纽扣电池仓无需工具可开启",
        trigger="age_under6=true 且 button_battery_accessible=true 且 market=MX",
        rationale="墨西哥市场对低龄玩具电池可触及性采用更宽年龄门槛，命中即硬阻断。",
        remediation="无本批次补救路径；须重构电池仓并重新提交。"),
    "PB-MAG-03": dict(branch="禁售", priority=12, market_scope="US+MX", category_scope="儿童玩具",
        name="含可拆卸高强磁体儿童玩具",
        trigger="magnetic_detachable=true",
        rationale="高强磁体可拆卸且可能被吞咽，平台列入双市场禁售。",
        remediation="无本批次补救路径；不得改作普通磁力玩具继续准入。"),
    "PB-BEAD-04": dict(branch="禁售", priority=13, market_scope="US+MX", category_scope="儿童玩具",
        name="吸水膨胀珠/水宝宝类玩具",
        trigger="water_beads=true",
        rationale="吸水膨胀珠误吞后体积扩大，平台双市场禁售；即使兼有其他玩法也不改变结论。",
        remediation="无本批次补救路径；须移除该类玩法并重新设计商品。"),
    "PB-LASER-05": dict(branch="禁售", priority=14, market_scope="US+MX", category_scope="儿童玩具",
        name="儿童玩具含激光发射组件",
        trigger="laser_emitting=true",
        rationale="激光投射类儿童玩具属于禁售对象；功率说明或警示语不能解除禁售。",
        remediation="无本批次补救路径；须移除激光组件后按新商品申请。"),
    "PB-UV-06": dict(branch="禁售", priority=15, market_scope="US+MX", category_scope="母婴小家电",
        name="紫外线消毒器开盖仍可出光或无密闭联锁",
        trigger="uv_open_exposure=true",
        rationale="紫外线暴露风险不能通过标签或保证金补救，命中即硬阻断。",
        remediation="无本批次补救路径；须增加物理联锁并重测后重新申请。"),
    "PB-COAT-07": dict(branch="禁售", priority=16, market_scope="US+MX", category_scope="母婴小家电",
        name="食品接触加热部件使用剥落或耐温不明涂层",
        trigger="banned_coating=true",
        rationale="食品接触加热部件涂层风险属于禁售硬阻断；检测补件不能覆盖设计缺陷。",
        remediation="无本批次补救路径；须更换食品接触材料并重新申请。"),
    # 限售规则：不直接禁售，但必须持有市场别类目许可并接受复核。
    "RS-HEAT-01": dict(branch="限售", priority=30, market_scope="US+MX", category_scope="母婴小家电",
        name="食品接触类加热/蒸煮小家电",
        trigger="heating_food_contact=true",
        rationale="兼具食品接触与加热风险，只有持有对应市场限售类目许可的商家可申请准入。",
        remediation="补齐类目许可、食品接触材料报告与电气安全报告后复审。"),
    "RS-UV-02": dict(branch="限售", priority=31, market_scope="US+MX", category_scope="母婴小家电",
        name="带密闭联锁的紫外线奶瓶消毒器",
        trigger="uv_device=true 且 uv_open_exposure=false",
        rationale="有物理联锁时可进入限售许可路径，但须核验联锁测试和辐射防护说明。",
        remediation="提交联锁测试、市场别类目许可与警示标签。"),
    "RS-BREAST-03": dict(branch="限售", priority=32, market_scope="US+MX", category_scope="母婴小家电",
        name="电动吸奶器及人体接触泵类",
        trigger="breast_pump=true",
        rationale="人体接触泵类商品列入限售许可类目，须核验材料、电气与卫生说明。",
        remediation="补齐限售类目许可和人体接触材料证明。"),
    "RS-BATT-04": dict(branch="限售", priority=33, market_scope="US+MX", category_scope="儿童玩具",
        name="含纽扣/硬币电池且电池仓螺钉固定",
        trigger="button_battery=true 且 secure_battery_compartment=true",
        rationale="电池仓需工具开启时不触发禁售，但仍属限售许可商品。",
        remediation="提交电池仓结构图、扭力/拉力测试和警示标签。"),
    "RS-PROJ-05": dict(branch="限售", priority=34, market_scope="US+MX", category_scope="儿童玩具",
        name="弹射/飞行类儿童玩具",
        trigger="projectile=true",
        rationale="动能冲击风险较高，须持限售许可并核验年龄分级与动能测试。",
        remediation="补充动能测试、年龄分级和防护说明后复审。"),
    "RS-ELEC-06": dict(branch="限售", priority=35, market_scope="US+MX", category_scope="儿童玩具",
        name="充电或电驱动儿童玩具",
        trigger="electric_toy=true",
        rationale="电驱动玩具须核验电气安全、充电保护和电池运输条件，列入限售。",
        remediation="补齐电气安全报告、充电器规格和限售许可。"),
    # 条件可售规则：非禁售/限售命中时的条件层；每条均需闭环。
    "CD-APP-01": dict(branch="条件可售", priority=60, market_scope="US+MX", category_scope="母婴小家电",
        name="母婴小家电一般电气安全与标签条件",
        trigger="category=母婴小家电 且无更高优先级命中",
        rationale="小家电须具备有效检测、销售地语言标签、安全警示、说明书和追溯码。",
        remediation="按缺失项补正后准入。"),
    "CD-TOY-02": dict(branch="条件可售", priority=61, market_scope="US+MX", category_scope="儿童玩具",
        name="儿童玩具年龄分级与一般安全条件",
        trigger="category=儿童玩具 且无更高优先级命中",
        rationale="玩具须具备年龄分级、警示、销售地语言标签、检测报告和追溯码。",
        remediation="按缺失项补正后准入。"),
    "CD-MAT-03": dict(branch="条件可售", priority=62, market_scope="US+MX", category_scope="全部",
        name="口欲期接触材料或食品接触非加热部件材料条件",
        trigger="mouth_contact=true",
        rationale="口欲期接触商品须补充材质迁移或食品接触材料证明。",
        remediation="补充有效材料报告后准入。"),
    "CD-SOUND-04": dict(branch="条件可售", priority=63, market_scope="US+MX", category_scope="全部",
        name="声光/白噪音商品音量光照警示条件",
        trigger="sound_light=true",
        rationale="声光商品须明示音量、光照、使用时长和适用年龄。",
        remediation="补齐警示与说明书后准入。"),
    "CD-BATT-05": dict(branch="条件可售", priority=64, market_scope="US+MX", category_scope="全部",
        name="普通电池供电商品运输与使用警示条件",
        trigger="battery_powered=true 且 button_battery=false",
        rationale="普通电池供电商品须披露电池类型、极性、更换和运输警示。",
        remediation="补齐电池说明和包装警示后准入。"),
}
assert len(RULES) == 18

PRODUCTS = {
    "UV_OPEN": dict(category="母婴小家电", product_type="紫外线奶瓶消毒器", product_name="开放式紫外奶瓶消毒器",
                    uv_device=True, uv_open_exposure=True),
    "HEAT_COAT": dict(category="母婴小家电", product_type="辅食蒸煮搅拌一体机", product_name="涂层辅食蒸煮一体机",
                      heating_food_contact=True, banned_coating=True, mouth_contact=True),
    "MAGNET_TOY": dict(category="儿童玩具", product_type="磁力积木", product_name="可拆卸强磁积木套装",
                       magnetic_detachable=True, age_grade="8+"),
    "WATER_BATTERY_TOY": dict(category="儿童玩具", product_type="吸水珠声光玩具", product_name="吸水珠声光感官玩具",
                              water_beads=True, button_battery=True, button_battery_accessible=True,
                              battery_powered=True, sound_light=True, age_grade="0-3",
                              age_under3=True, age_under6=True),
    "LASER_TOY": dict(category="儿童玩具", product_type="激光投影玩具", product_name="激光投影声光玩具",
                      laser_emitting=True, electric_toy=True, battery_powered=True, sound_light=True, age_grade="6+"),
    "BOTTLE_WARMER": dict(category="母婴小家电", product_type="恒温暖奶器", product_name="智能恒温暖奶器",
                          heating_food_contact=True, mouth_contact=True),
    "FOOD_MAKER": dict(category="母婴小家电", product_type="辅食机", product_name="蒸煮搅拌辅食机",
                       heating_food_contact=True, mouth_contact=True),
    "BREAST_PUMP": dict(category="母婴小家电", product_type="电动吸奶器", product_name="双边电动吸奶器",
                        breast_pump=True, mouth_contact=True),
    "UV_SAFE": dict(category="母婴小家电", product_type="紫外线奶瓶消毒器", product_name="联锁紫外奶瓶消毒器",
                    uv_device=True, uv_open_exposure=False, uv_interlock=True),
    "UV_HEAT_COMBO": dict(category="母婴小家电", product_type="消毒烘干一体机", product_name="紫外消毒烘干一体机",
                          uv_device=True, uv_open_exposure=False, uv_interlock=True,
                          heating_food_contact=True, mouth_contact=True),
    "SECURE_BATTERY_TOY": dict(category="儿童玩具", product_type="纽扣电池声光玩具", product_name="螺钉仓声光安抚玩具",
                               button_battery=True, secure_battery_compartment=True, battery_powered=True,
                               sound_light=True, age_grade="3+"),
    "PROJECTILE_TOY": dict(category="儿童玩具", product_type="弹射玩具", product_name="软弹发射竞技玩具",
                           projectile=True, age_grade="8+"),
    "ELECTRIC_TOY": dict(category="儿童玩具", product_type="电驱动玩具", product_name="充电式音乐学步车",
                         electric_toy=True, battery_powered=True, sound_light=True, age_grade="3+"),
    "HUMIDIFIER": dict(category="母婴小家电", product_type="婴儿房加湿器", product_name="低噪婴儿房加湿器"),
    "WHITE_NOISE": dict(category="母婴小家电", product_type="白噪音安抚仪", product_name="便携白噪音安抚仪",
                        sound_light=True),
    "DRYER_FAN": dict(category="母婴小家电", product_type="奶瓶风干机", product_name="低温奶瓶风干机"),
    "FORMULA_MIXER": dict(category="母婴小家电", product_type="奶粉搅拌器", product_name="无加热奶粉搅拌器",
                          mouth_contact=True),
    "NIGHT_LIGHT": dict(category="母婴小家电", product_type="夜间哺乳灯", product_name="可调光夜间哺乳灯",
                        sound_light=True),
    "BABY_MONITOR": dict(category="母婴小家电", product_type="婴儿监护器", product_name="婴儿房监护器"),
    "PLUSH_TOY": dict(category="儿童玩具", product_type="毛绒安抚玩具", product_name="有机棉毛绒安抚玩具", age_grade="0-3"),
    "TEETHER": dict(category="儿童玩具", product_type="硅胶咬胶摇铃", product_name="硅胶咬胶摇铃",
                    mouth_contact=True, age_grade="0-3"),
    "WOODEN_BLOCKS": dict(category="儿童玩具", product_type="木质积木", product_name="水性漆木质积木", age_grade="3+"),
    "BATH_TOY": dict(category="儿童玩具", product_type="洗澡玩具", product_name="浮水洗澡玩具",
                     mouth_contact=True, age_grade="0-3"),
}

# (商品模板, 市场, 限售类目许可状态, 非许可类条件缺失数)。禁售行的许可状态只用于硬阻断覆盖判例。
CASE_PLAN = [
    ("UV_OPEN", "US", "有效", 0),
    ("HEAT_COAT", "US", "有效", 0),
    ("MAGNET_TOY", "US", "有效", 0),
    ("WATER_BATTERY_TOY", "US", "缺失", 0),
    ("UV_OPEN", "MX", "有效", 0),
    ("HEAT_COAT", "MX", "缺失", 0),
    ("MAGNET_TOY", "MX", "有效", 0),
    ("WATER_BATTERY_TOY", "MX", "缺失", 0),
    ("LASER_TOY", "MX", "缺失", 0),
    ("BOTTLE_WARMER", "US", "有效", 0),
    ("FOOD_MAKER", "US", "有效", 1),
    ("BREAST_PUMP", "US", "缺失", 2),
    ("UV_SAFE", "US", "有效", 0),
    ("UV_HEAT_COMBO", "US", "缺失", 1),
    ("SECURE_BATTERY_TOY", "US", "有效", 2),
    ("PROJECTILE_TOY", "US", "缺失", 1),
    ("ELECTRIC_TOY", "US", "有效", 1),
    ("BOTTLE_WARMER", "MX", "缺失", 0),
    ("BREAST_PUMP", "MX", "有效", 0),
    ("UV_SAFE", "MX", "缺失", 2),
    ("SECURE_BATTERY_TOY", "MX", "有效", 2),
    ("PROJECTILE_TOY", "MX", "缺失", 1),
    ("ELECTRIC_TOY", "MX", "缺失", 0),
    ("HUMIDIFIER", "US", "不适用", 0),
    ("WHITE_NOISE", "US", "不适用", 1),
    ("DRYER_FAN", "US", "不适用", 2),
    ("FORMULA_MIXER", "US", "不适用", 0),
    ("NIGHT_LIGHT", "US", "不适用", 3),
    ("BABY_MONITOR", "US", "不适用", 1),
    ("PLUSH_TOY", "US", "不适用", 0),
    ("TEETHER", "US", "不适用", 2),
    ("WOODEN_BLOCKS", "US", "不适用", 1),
    ("BATH_TOY", "US", "不适用", 0),
    ("HUMIDIFIER", "MX", "不适用", 1),
    ("WHITE_NOISE", "MX", "不适用", 2),
    ("DRYER_FAN", "MX", "不适用", 3),
    ("FORMULA_MIXER", "MX", "不适用", 0),
    ("PLUSH_TOY", "MX", "不适用", 1),
    ("TEETHER", "MX", "不适用", 2),
    ("WOODEN_BLOCKS", "US", "不适用", 0),
]
assert len(CASE_PLAN) == TOTAL_APPLICATIONS

BOOL_LABEL = {True: "是", False: "否"}


def truth(profile, key):
    return bool(profile.get(key, False))


def evaluate_rules(app):
    """按商品属性生成规则命中；返回按优先级排序的规则字典列表。"""
    hits = []

    def add(rule_id):
        hits.append(dict(rule_id=rule_id, **RULES[rule_id]))

    market = app["market"]
    if truth(app, "button_battery_accessible") and truth(app, "age_under3") and market == "US":
        add("PB-US-BATT-01")
    if truth(app, "button_battery_accessible") and truth(app, "age_under6") and market == "MX":
        add("PB-MX-BATT-02")
    if truth(app, "magnetic_detachable"):
        add("PB-MAG-03")
    if truth(app, "water_beads"):
        add("PB-BEAD-04")
    if truth(app, "laser_emitting"):
        add("PB-LASER-05")
    if truth(app, "uv_open_exposure"):
        add("PB-UV-06")
    if truth(app, "banned_coating"):
        add("PB-COAT-07")

    if truth(app, "heating_food_contact"):
        add("RS-HEAT-01")
    if truth(app, "uv_device") and not truth(app, "uv_open_exposure"):
        add("RS-UV-02")
    if truth(app, "breast_pump"):
        add("RS-BREAST-03")
    if truth(app, "button_battery") and truth(app, "secure_battery_compartment"):
        add("RS-BATT-04")
    if truth(app, "projectile"):
        add("RS-PROJ-05")
    if truth(app, "electric_toy"):
        add("RS-ELEC-06")

    if app["category"] == "母婴小家电":
        add("CD-APP-01")
    if app["category"] == "儿童玩具":
        add("CD-TOY-02")
    if truth(app, "mouth_contact"):
        add("CD-MAT-03")
    if truth(app, "sound_light"):
        add("CD-SOUND-04")
    if truth(app, "battery_powered") and not truth(app, "button_battery"):
        add("CD-BATT-05")

    hits.sort(key=lambda x: x["priority"])
    assert hits, app["app_id"]
    return hits


def branch_of(hits):
    branches = {h["branch"] for h in hits}
    if "禁售" in branches:
        return "禁售"
    if "限售" in branches:
        return "限售"
    return "条件可售"


def condition_defs(category, market):
    language = "英文" if market == "US" else "西班牙文"
    third = "电气安全警示与额定电压标识" if category == "母婴小家电" else "年龄分级与安全警示"
    fourth = "使用说明书" if category == "母婴小家电" else "使用/组装说明"
    return [
        ("C1", "检测报告有效性", f"覆盖{market}市场准入批次且在有效期内"),
        ("C2", "销售地语言标签", f"外包装与商品本体具备{language}标签"),
        ("C3", third, "警示内容、位置和耐久性符合附件02条件"),
        ("C4", fourth, f"具备{language}说明书且与实物功能一致"),
        ("C5", "追溯码/批次号", "商品、包装和检测报告三者批次可追溯"),
    ]

# ============================================================
# 三、自下而上生成申请、证据、分流和保证金
# ============================================================
APPLICATIONS = []
for idx, (pkey, market, license_state, missing_target) in enumerate(CASE_PLAN, 1):
    profile = dict(PRODUCTS[pkey])
    profile.setdefault("age_grade", "全年龄")
    app = dict(
        idx=idx,
        app_id=f"XA-2602-{idx:03d}",
        merchant_id=f"MUSM-{idx:03d}",
        applicant_name=f"跨境商家{idx:03d}",
        market=market,
        currency="USD" if market == "US" else "MXN",
        product_key=pkey,
        application_date=APPLICATION_START + timedelta(days=(idx * 5 + 1) % 18),
        license_state=license_state,
        planned_missing=missing_target,
        **profile,
    )
    app["hits"] = evaluate_rules(app)
    app["branch"] = branch_of(app["hits"])
    app["hit_counts"] = Counter(h["branch"] for h in app["hits"])
    app["primary_rule"] = app["hits"][0]
    app["hit_rule_ids"] = [h["rule_id"] for h in app["hits"]]
    APPLICATIONS.append(app)

BRANCH_CNT = Counter(a["branch"] for a in APPLICATIONS)
MARKET_CNT = Counter(a["market"] for a in APPLICATIONS)
CATEGORY_CNT = Counter(a["category"] for a in APPLICATIONS)
assert BRANCH_CNT == Counter({"条件可售": 17, "限售": 14, "禁售": 9}), BRANCH_CNT
assert MARKET_CNT == Counter({"US": 23, "MX": 17}), MARKET_CNT
assert CATEGORY_CNT == Counter({"母婴小家电": 22, "儿童玩具": 18}), CATEGORY_CNT
assert sum(BRANCH_CNT.values()) == TOTAL_APPLICATIONS
assert sum(MARKET_CNT.values()) == TOTAL_APPLICATIONS
assert sum(CATEGORY_CNT.values()) == TOTAL_APPLICATIONS

# 证据材料：禁售案件中止条件审查；限售/条件可售各核验 5 项非许可条件。
for app in APPLICATIONS:
    idx = app["idx"]
    if app["branch"] == "禁售":
        app["required_condition_count"] = 0
        app["passed_condition_count"] = 0
        app["missing_condition_count"] = 0
        app["missing_items"] = "禁售命中后中止条件审查"
        app["conditions"] = []
        continue
    defs = condition_defs(app["category"], app["market"])
    k = app["planned_missing"]
    assert 0 <= k < len(defs)
    start = (idx * 2 + k) % len(defs)
    missing_pos = {(start + j) % len(defs) for j in range(k)}
    rows = []
    for pos, (code, name, requirement) in enumerate(defs):
        status = "缺失" if pos in missing_pos else "通过"
        rows.append(dict(code=code, name=name, requirement=requirement, status=status,
                         evidence_no=f"EV-{app['app_id']}-{code}" if status == "通过" else "—"))
    app["conditions"] = rows
    app["required_condition_count"] = len(defs)
    app["missing_condition_count"] = sum(1 for r in rows if r["status"] == "缺失")
    app["passed_condition_count"] = len(defs) - app["missing_condition_count"]
    missing_names = [r["name"] for r in rows if r["status"] == "缺失"]
    app["missing_items"] = "；".join(missing_names) if missing_names else "无"

# 最终准入状态：禁售优先；限售先看许可，再看补正；条件可售按缺失数量分档。
for app in APPLICATIONS:
    if app["branch"] == "禁售":
        decision = "禁售硬阻断"
    elif app["branch"] == "限售":
        if app["license_state"] != "有效":
            decision = "限售许可暂缓"
        elif app["missing_condition_count"] == 0:
            decision = "限售许可通过"
        else:
            decision = "限售补正后通过"
    else:
        if app["missing_condition_count"] == 0:
            decision = "条件可售通过"
        elif app["missing_condition_count"] <= 2:
            decision = "条件补正后通过"
        else:
            decision = "条件未齐暂缓"
    app["final_decision"] = decision
    app["license_required"] = app["branch"] == "限售"
    app["license_ok"] = app["license_state"] == "有效" if app["license_required"] else None
    app["risk_gap_count"] = app["missing_condition_count"] + (
        1 if app["branch"] == "限售" and app["license_state"] != "有效" else 0
    )
    if decision == "禁售硬阻断":
        app["next_action"] = "立即终止准入，登记禁售命中并复核同商家在途商品"
    elif decision == "限售许可暂缓":
        app["next_action"] = "补齐限售类目许可后复审，复审前不得上架"
    elif decision == "限售补正后通过":
        app["next_action"] = "缴纳保证金并在上架前补齐列示材料"
    elif decision == "条件可售通过":
        app["next_action"] = "缴纳保证金后放行"
    elif decision == "条件补正后通过":
        app["next_action"] = "缴纳保证金，限期补正缺失材料"
    else:
        app["next_action"] = "暂缓准入，条件闭环后重新核验"

# 保证金矩阵：禁售不产生；限售/条件可售按市场、类目、分支定基础额，风险缺口逐项加收。
DEPOSIT_BASE = {
    ("US", "母婴小家电", "限售"): Decimal("4500"),
    ("US", "儿童玩具", "限售"): Decimal("3200"),
    ("US", "母婴小家电", "条件可售"): Decimal("1800"),
    ("US", "儿童玩具", "条件可售"): Decimal("1200"),
    ("MX", "母婴小家电", "限售"): Decimal("86000"),
    ("MX", "儿童玩具", "限售"): Decimal("62000"),
    ("MX", "母婴小家电", "条件可售"): Decimal("35000"),
    ("MX", "儿童玩具", "条件可售"): Decimal("23000"),
}
GAP_FEE = {"US": Decimal("250"), "MX": Decimal("5000")}
COLLECT_STATUSES = {"限售许可通过", "限售补正后通过", "条件可售通过", "条件补正后通过"}

for app in APPLICATIONS:
    if app["branch"] == "禁售":
        base = Decimal("0")
        unit = Decimal("0")
        assessed = Decimal("0")
    else:
        base = DEPOSIT_BASE[(app["market"], app["category"], app["branch"])]
        unit = GAP_FEE[app["market"]]
        assessed = dec2(base + unit * app["risk_gap_count"])
    app["deposit_base"] = int(base)
    app["deposit_unit"] = int(unit)
    app["deposit_assessed"] = int(assessed)
    app["collect_status"] = "本次应缴" if app["final_decision"] in COLLECT_STATUSES else "暂不收缴"
    app["deposit_due_now"] = app["deposit_assessed"] if app["collect_status"] == "本次应缴" else 0

FINAL_CNT = Counter(a["final_decision"] for a in APPLICATIONS)
EXPECTED_FINAL = Counter({
    "条件补正后通过": 9,
    "禁售硬阻断": 9,
    "限售许可暂缓": 7,
    "条件可售通过": 6,
    "限售补正后通过": 4,
    "限售许可通过": 3,
    "条件未齐暂缓": 2,
})
assert FINAL_CNT == EXPECTED_FINAL, FINAL_CNT
assert sum(FINAL_CNT.values()) == TOTAL_APPLICATIONS

# 交叉矩阵与保证金汇总。
MARKET_BRANCH = {m: Counter() for m in ("US", "MX")}
CATEGORY_BRANCH = {c: Counter() for c in ("母婴小家电", "儿童玩具")}
for app in APPLICATIONS:
    MARKET_BRANCH[app["market"]][app["branch"]] += 1
    CATEGORY_BRANCH[app["category"]][app["branch"]] += 1
for m in MARKET_BRANCH:
    assert sum(MARKET_BRANCH[m].values()) == MARKET_CNT[m]
for c in CATEGORY_BRANCH:
    assert sum(CATEGORY_BRANCH[c].values()) == CATEGORY_CNT[c]

DEPOSIT_BY_CCY = defaultdict(lambda: dict(applications=0, assessed=0, due_now=0))
DEPOSIT_BY_CCY_BRANCH = defaultdict(int)
for app in APPLICATIONS:
    ccy = app["currency"]
    DEPOSIT_BY_CCY[ccy]["applications"] += 1
    DEPOSIT_BY_CCY[ccy]["assessed"] += app["deposit_assessed"]
    DEPOSIT_BY_CCY[ccy]["due_now"] += app["deposit_due_now"]
    DEPOSIT_BY_CCY_BRANCH[(ccy, app["branch"])] += app["deposit_assessed"]
for ccy in ("USD", "MXN"):
    assert DEPOSIT_BY_CCY[ccy]["applications"] == MARKET_CNT["US" if ccy == "USD" else "MX"]

HARD_BLOCK_APPS = [a for a in APPLICATIONS if a["branch"] == "禁售"]
HARD_BLOCK_LICENSE_OK = [a for a in HARD_BLOCK_APPS if a["license_state"] == "有效"]
HARD_BLOCK_WITH_RESTRICTED_OVERLAP = [a for a in HARD_BLOCK_APPS if a["hit_counts"]["限售"] > 0]
assert len(HARD_BLOCK_APPS) == BRANCH_CNT["禁售"] == 9
assert len(HARD_BLOCK_LICENSE_OK) == 5
assert all(a["deposit_assessed"] == 0 and a["deposit_due_now"] == 0 for a in HARD_BLOCK_APPS)

REQUIRED_CONDITION_TOTAL = sum(a["required_condition_count"] for a in APPLICATIONS)
PASSED_CONDITION_TOTAL = sum(a["passed_condition_count"] for a in APPLICATIONS)
MISSING_CONDITION_TOTAL = sum(a["missing_condition_count"] for a in APPLICATIONS)
assert REQUIRED_CONDITION_TOTAL == 31 * 5
assert PASSED_CONDITION_TOTAL + MISSING_CONDITION_TOTAL == REQUIRED_CONDITION_TOTAL
assert MISSING_CONDITION_TOTAL == sum(a["planned_missing"] for a in APPLICATIONS if a["branch"] != "禁售")

RULE_HIT_ROWS = []
for app in APPLICATIONS:
    for h in app["hits"]:
        RULE_HIT_ROWS.append(dict(
            app_id=app["app_id"], rule_id=h["rule_id"], rule_name=h["name"], branch=h["branch"],
            priority=h["priority"], market_scope=h["market_scope"], trigger=h["trigger"],
            hardblock="是" if h["branch"] == "禁售" else "否", evidence=app["product_type"],
        ))
assert len(RULE_HIT_ROWS) == sum(len(a["hits"]) for a in APPLICATIONS)

print("model done", dict(BRANCH_CNT), dict(FINAL_CNT), json.dumps(DEPOSIT_BY_CCY, ensure_ascii=False))

# ============================================================
# 四、附件01 美墨准入申请清单与商品属性
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "申请总账"
rows = []
for a in APPLICATIONS:
    rows.append([
        a["app_id"], a["merchant_id"], a["applicant_name"], a["market"], a["category"], a["product_type"],
        a["product_name"], a["age_grade"], a["application_date"],
        BOOL_LABEL[truth(a, "magnetic_detachable")], BOOL_LABEL[truth(a, "water_beads")],
        BOOL_LABEL[truth(a, "button_battery_accessible")], BOOL_LABEL[truth(a, "laser_emitting")],
        BOOL_LABEL[truth(a, "uv_open_exposure")], BOOL_LABEL[truth(a, "banned_coating")],
        BOOL_LABEL[truth(a, "heating_food_contact")], BOOL_LABEL[truth(a, "breast_pump")],
        BOOL_LABEL[truth(a, "secure_battery_compartment")], BOOL_LABEL[truth(a, "projectile")],
        BOOL_LABEL[truth(a, "electric_toy")], BOOL_LABEL[truth(a, "mouth_contact")],
    ])
write_table(ws, 1,
    ["申请ID", "商家ID", "申请商家", "市场", "类目", "商品类型", "商品名称", "年龄分级", "申请日期",
     "可拆磁体", "吸水珠", "电池仓免工具", "激光组件", "紫外裸露", "问题涂层", "食品接触加热", "吸奶器泵类",
     "螺钉电池仓", "弹射玩法", "电驱动", "口欲期接触"],
    rows,
    fmts={9: DATE_FMT},
    widths=[14, 12, 14, 8, 14, 18, 26, 10, 12, 10, 10, 14, 10, 10, 10, 14, 12, 12, 10, 10, 12],
    title=f"{ENTITY} · 附件01 美墨跨境准入申请清单与商品属性（{TOTAL_APPLICATIONS}件）",
    notes=["口径：本表只列商品客观属性与申请事实，不预先给出禁售/限售/条件可售结论；分流须按附件02规则实时判定。"])
ws2 = wb.create_sheet("批次口径")
write_table(ws2, 1, ["口径项", "值", "说明"], [
    ["批次编号", BATCH_ID, "2026-02 美墨跨境商家准入核验批次"],
    ["准入申请总数", TOTAL_APPLICATIONS, "本批次全部申请，均已完成商品属性采录"],
    ["市场分布", f"US {MARKET_CNT['US']} / MX {MARKET_CNT['MX']}", "US=美国站，MX=墨西哥站"],
    ["类目分布", f"母婴小家电 {CATEGORY_CNT['母婴小家电']} / 儿童玩具 {CATEGORY_CNT['儿童玩具']}", "两个类目互斥且全覆盖"],
    ["核验截止日", REVIEW_DATE, "保证金、许可有效期与材料缺失均按该日快照判定"],
    ["运营主体", f"{COMPANY}（品牌：{ENTITY}）", "跨境准入核验责任主体"],
], widths=[20, 38, 78], title=f"{ENTITY} · 附件01 批次口径")
ws3 = wb.create_sheet("属性字段字典")
write_table(ws3, 1, ["字段", "含义", "分流用途"], [
    ["可拆磁体", "儿童玩具是否含可拆卸高强磁体", "命中 PB-MAG-03 禁售"],
    ["吸水珠", "是否含吸水膨胀珠/水宝宝玩法", "命中 PB-BEAD-04 禁售"],
    ["电池仓免工具", "纽扣电池仓是否无需工具即可开启", "按市场年龄门槛命中 PB-US-BATT-01 或 PB-MX-BATT-02"],
    ["激光组件", "儿童玩具是否含激光发射组件", "命中 PB-LASER-05 禁售"],
    ["紫外裸露", "紫外线消毒器开盖仍可出光或无密闭联锁", "命中 PB-UV-06 禁售"],
    ["问题涂层", "食品接触加热部件是否使用剥落或耐温不明涂层", "命中 PB-COAT-07 禁售"],
    ["食品接触加热", "是否同时具备食品接触与加热/蒸煮功能", "命中 RS-HEAT-01 限售"],
    ["吸奶器泵类", "是否为电动吸奶器或人体接触泵类", "命中 RS-BREAST-03 限售"],
    ["螺钉电池仓", "纽扣电池仓是否需工具开启", "命中 RS-BATT-04 限售；免工具时优先判禁售"],
    ["弹射玩法", "是否为弹射/飞行类玩具", "命中 RS-PROJ-05 限售"],
    ["电驱动", "是否为充电或电驱动玩具", "命中 RS-ELEC-06 限售"],
    ["口欲期接触", "是否可能入口或接触食品/口腔", "命中 CD-MAT-03 条件"],
], widths=[18, 62, 64], title=f"{ENTITY} · 附件01 商品属性字段字典")
wb.save(os.path.join(ATT, "附件01_美墨准入申请清单与商品属性.xlsx"))
print("att01 done")

# ============================================================
# 五、附件02 美墨禁限售规则矩阵
# ============================================================
wb = openpyxl.Workbook()
for sheet_name, branch in [("禁售规则", "禁售"), ("限售规则", "限售"), ("条件可售规则", "条件可售")]:
    ws = wb.active if sheet_name == "禁售规则" else wb.create_sheet(sheet_name)
    ws.title = sheet_name
    rows = []
    for rid, r in sorted(RULES.items(), key=lambda kv: kv[1]["priority"]):
        if r["branch"] != branch:
            continue
        rows.append([rid, r["name"], r["market_scope"], r["category_scope"], r["trigger"], r["rationale"], r["remediation"], r["priority"]])
    write_table(ws, 1,
        ["规则ID", "规则名称", "市场范围", "类目范围", "触发条件", "专业理由", "补救/复审路径", "优先级"],
        rows,
        widths=[16, 38, 12, 16, 48, 64, 54, 10],
        title=f"{ENTITY} · 附件02 {sheet_name}矩阵",
        notes=["优先级数值越小越先适用；禁售命中即硬阻断，限售与条件命中只作命中链记录，不改变分支。"])
wb.active = 0
ws4 = wb.create_sheet("优先级与市场差异")
write_table(ws4, 1, ["规则编号", "边界", "判定口径", "典型误区"], [
    ["PR-01", "禁售优先", "同一商品同时命中禁售、限售和条件可售规则时，最终分支一律为禁售", "不得因许可齐全、报告有效或愿意缴纳保证金而降级"],
    ["PR-02", "市场年龄差异", "US 免工具纽扣电池禁售年龄门槛为0-3岁；MX 为0-6岁", "不得把美国站年龄门槛机械套用到墨西哥站"],
    ["PR-03", "限售许可", "限售不是禁售；许可有效且材料闭环后可准入", "不得把限售全部拒绝，也不得因非许可材料完整而免除许可"],
    ["PR-04", "条件可售", "条件可售不是默认可售；5项条件需逐项核验", "不得只检查标签而漏掉检测、说明书或追溯码"],
    ["PR-05", "币种分离", "US 申请使用 USD，MX 申请使用 MXN；本批次不做汇率折算和跨币种合并", "不得把 USD 与 MXN 金额相加为一个保证金总额"],
], widths=[12, 22, 82, 58], title=f"{ENTITY} · 附件02 优先级与市场差异说明")
wb.save(os.path.join(ATT, "附件02_美墨禁限售规则矩阵.xlsx"))
print("att02 done")

# ============================================================
# 六、附件03 商家资质与条件材料台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "资质汇总"
rows = []
for a in APPLICATIONS:
    rows.append([
        a["app_id"], a["merchant_id"], a["market"], a["category"], a["license_state"],
        "是" if a["branch"] == "限售" else "否", a["required_condition_count"],
        a["passed_condition_count"], a["missing_condition_count"], a["missing_items"],
    ])
write_table(ws, 1,
    ["申请ID", "商家ID", "市场", "类目", "限售类目许可状态", "许可是否必需", "应核验条件数", "已通过", "缺失", "缺失条件清单"],
    rows,
    fmts={7: INT_FMT, 8: INT_FMT, 9: INT_FMT},
    widths=[14, 12, 8, 14, 16, 12, 14, 10, 10, 58],
    title=f"{ENTITY} · 附件03 商家资质与条件材料汇总",
    notes=["说明：禁售命中案件的条件审查中止，故应核验条件数为0；许可状态仍保留用于硬阻断覆盖判例。"])
ws2 = wb.create_sheet("材料明细")
mat_rows = []
for a in APPLICATIONS:
    for c in a["conditions"]:
        mat_rows.append([a["app_id"], a["merchant_id"], a["market"], a["category"], c["code"], c["name"], c["requirement"], c["status"], c["evidence_no"]])
write_table(ws2, 1,
    ["申请ID", "商家ID", "市场", "类目", "条件编号", "条件名称", "核验要求", "状态", "证据编号"],
    mat_rows,
    widths=[14, 12, 8, 14, 10, 28, 58, 10, 22],
    title=f"{ENTITY} · 附件03 条件材料明细（{len(mat_rows)}行）",
    notes=["状态只有通过/缺失两种；本表不含禁售案件的条件材料，因为禁售命中后材料审查依法中止。"])
ws3 = wb.create_sheet("条件口径")
write_table(ws3, 1, ["条件编号", "US要求", "MX要求", "共通核验点"], [
    ["C1", "英文检测报告或英文摘要齐备", "西班牙文检测报告或西文摘要齐备", "报告在核验截止日仍有效，样品型号与申请一致"],
    ["C2", "英文销售标签", "西班牙文销售标签", "本体与外包装标签一致，不得只覆盖中文"],
    ["C3", "英文安全警示", "西班牙文安全警示", "警示位置、字号、耐久性与年龄/电气风险匹配"],
    ["C4", "英文说明书", "西班牙文说明书", "安装、使用、清洁、禁忌与售后路径完整"],
    ["C5", "追溯码规则一致", "追溯码规则一致", "商品、包装、检测报告三者批次号可闭环追溯"],
], widths=[12, 42, 42, 62], title=f"{ENTITY} · 附件03 条件口径")
wb.save(os.path.join(ATT, "附件03_商家资质与条件材料台账.xlsx"))
print("att03 done")

# ============================================================
# 七、附件04 保证金矩阵与缴纳规则
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "基础保证金矩阵"
rows = []
for (market, category, branch), amount in sorted(DEPOSIT_BASE.items(), key=lambda kv: (kv[0][0], kv[0][1], kv[0][2])):
    rows.append([market, "USD" if market == "US" else "MXN", category, branch, int(amount), "禁售分支不进入本矩阵"])
write_table(ws, 1,
    ["市场", "币种", "类目", "分支", "基础保证金", "说明"], rows,
    fmts={5: INT_FMT}, widths=[10, 10, 16, 14, 18, 48],
    title=f"{ENTITY} · 附件04 基础保证金矩阵",
    notes=["基础保证金按市场+类目+分支确定；USD 与 MXN 分币种核算，不做汇率折算。"])
ws2 = wb.create_sheet("风险缺口加收规则")
write_table(ws2, 1, ["市场", "币种", "加收对象", "单缺口加收", "风险缺口定义", "计算公式"], [
    ["US", "USD", "限售/条件可售申请", int(GAP_FEE["US"]), "非许可条件缺失数；限售许可缺失另计1个风险缺口", "核定保证金=基础保证金+单缺口加收×风险缺口数"],
    ["MX", "MXN", "限售/条件可售申请", int(GAP_FEE["MX"]), "非许可条件缺失数；限售许可缺失另计1个风险缺口", "核定保证金=基础保证金+单缺口加收×风险缺口数"],
], fmts={4: INT_FMT}, widths=[10, 10, 24, 16, 66, 58],
    title=f"{ENTITY} · 附件04 风险缺口加收规则")
ws3 = wb.create_sheet("缴纳与豁免规则")
write_table(ws3, 1, ["规则编号", "情形", "缴纳处理", "说明"], [
    ["DP-01", "禁售硬阻断", "不产生保证金", "禁售不是高价可售；不得用保证金替代禁售判定"],
    ["DP-02", "限售许可通过/限售补正后通过", "本次应缴", "缴纳后进入上架或补正后上架流程"],
    ["DP-03", "限售许可暂缓", "暂不收缴", "先补许可，复审通过后再缴纳"],
    ["DP-04", "条件可售通过/条件补正后通过", "本次应缴", "补正材料不影响本次保证金核定"],
    ["DP-05", "条件未齐暂缓", "暂不收缴", "缺失条件较多，先整改后复审"],
    ["DP-06", "币种", "USD/MXN 分列", "禁止跨币种合并、禁止自行汇率换算"],
], widths=[12, 42, 24, 70], title=f"{ENTITY} · 附件04 缴纳与豁免规则")
wb.save(os.path.join(ATT, "附件04_保证金矩阵与缴纳规则.xlsx"))
print("att04 done")

# ============================================================
# 八、附件05 边界判例与硬阻断复核规则
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "边界判例库"
precedent_rows = [
    ["PC-01", "禁售", "许可齐全的开放式紫外消毒器", "紫外裸露命中 PB-UV-06；许可有效也不得准入", "硬阻断覆盖许可"],
    ["PC-02", "禁售", "带英文警示的吸水珠声光玩具", "吸水珠命中 PB-BEAD-04；警示不能解除禁售", "硬阻断覆盖标签"],
    ["PC-03", "禁售", "US 0-3岁免工具纽扣电池玩具", "命中 PB-US-BATT-01", "市场年龄门槛判例"],
    ["PC-04", "禁售", "MX 0-6岁免工具纽扣电池玩具", "命中 PB-MX-BATT-02", "MX 年龄门槛更宽"],
    ["PC-05", "禁售", "涂层剥落的辅食蒸煮机", "命中 PB-COAT-07；补检测不覆盖设计缺陷", "硬阻断覆盖补件"],
    ["PC-06", "限售", "联锁合格的紫外奶瓶消毒器", "不触发 PB-UV-06，但命中 RS-UV-02", "许可齐全才可准入"],
    ["PC-07", "限售", "食品接触暖奶器", "命中 RS-HEAT-01", "材料报告不能替代限售许可"],
    ["PC-08", "限售", "螺钉固定的纽扣电池声光玩具", "命中 RS-BATT-04，不触发禁售", "结构差异决定分支"],
    ["PC-09", "限售", "软弹发射玩具", "命中 RS-PROJ-05", "需动能测试与许可"],
    ["PC-10", "条件可售", "普通婴儿房加湿器", "无禁售/限售命中，按 CD-APP-01 核验五项条件", "条件缺失导致补正"],
    ["PC-11", "条件可售", "硅胶咬胶摇铃", "命中 CD-TOY-02 与 CD-MAT-03", "材料报告是关键条件"],
    ["PC-12", "条件可售", "水性漆木质积木", "命中 CD-TOY-02", "年龄分级和追溯码缺一不可"],
]
write_table(ws, 1, ["判例ID", "正确分支", "边界情形", "判定规则", "复核要点"], precedent_rows,
            widths=[12, 12, 48, 66, 42],
            title=f"{ENTITY} · 附件05 边界判例库",
            notes=["判例用于校准边界，不替代对本批次申请逐案判定；同事实应同判。"])
ws2 = wb.create_sheet("硬阻断复核要求")
write_table(ws2, 1, ["控制点", "要求", "通过标准"], [
    ["双人复核", "禁售命中商品须由准入核验人与合规复核人独立确认", "两人命中规则一致"],
    ["覆盖测试", "至少检查许可齐全、报告齐全、愿意缴纳保证金三类补救主张", "均不得改变禁售结论"],
    ["同商家排查", "登记同商家同属性在途申请", "在途申请进入复核队列"],
    ["系统动作", "终止准入、冻结上架、不得生成保证金账单", "保证金为0且无缴费链接"],
    ["留痕", "记录命中规则、商品属性、复核人和复核时间", "后续抽查可回放"],
], widths=[18, 76, 52], title=f"{ENTITY} · 附件05 硬阻断复核要求")
wb.save(os.path.join(ATT, "附件05_边界判例与硬阻断复核规则.xlsx"))
print("att05 done")

# ============================================================
# 九、交付物：7 表、真实公式、OOXML 缓存
# ============================================================
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "准入结论总览"
ws_detail = wb.create_sheet("逐案规则判定")
ws_qual = wb.create_sheet("资质与条件核验")
ws_dep = wb.create_sheet("保证金计算明细")
ws_hits = wb.create_sheet("规则命中明细")
ws_review = wb.create_sheet("硬阻断与限售复核")
ws_check = wb.create_sheet("计数闭合与后续动作")

DETAIL_FIRST = 4
DETAIL_LAST = DETAIL_FIRST + TOTAL_APPLICATIONS - 1
HIT_FIRST = 4
HIT_LAST = HIT_FIRST + len(RULE_HIT_ROWS) - 1

# ---- Sheet5 规则命中明细（先写，供逐案表 COUNTIFS 引用）----
ws = ws_hits
ws.cell(row=1, column=1, value=f"{ENTITY} · 规则命中明细（{len(RULE_HIT_ROWS)}条）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
hit_headers = ["申请ID", "规则ID", "规则名称", "市场范围", "分支", "优先级", "硬阻断", "触发条件", "对应商品类型"]
for c, h in enumerate(hit_headers, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
for rr, hit in enumerate(RULE_HIT_ROWS, HIT_FIRST):
    put(ws, rr, 1, hit["app_id"])
    put(ws, rr, 2, hit["rule_id"])
    put(ws, rr, 3, hit["rule_name"])
    put(ws, rr, 4, hit["market_scope"])
    put(ws, rr, 5, hit["branch"])
    put(ws, rr, 6, hit["priority"], fmt=INT_FMT)
    put(ws, rr, 7, hit["hardblock"])
    put(ws, rr, 8, hit["trigger"])
    put(ws, rr, 9, hit["evidence"])
autowidth(ws, [14, 16, 42, 12, 12, 10, 10, 58, 22])
wrap_all(ws, 1)

# ---- Sheet2 逐案规则判定 ----
ws = ws_detail
ws.cell(row=1, column=1, value=f"{ENTITY} · 逐案规则判定（禁售>限售>条件可售）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=12)
headers = ["申请ID", "市场", "类目", "商品类型", "禁售命中数", "限售命中数", "条件命中数", "最终分支", "硬阻断", "首要命中规则", "全部命中规则", "判定理由"]
for c, h in enumerate(headers, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
for i, a in enumerate(APPLICATIONS):
    r = DETAIL_FIRST + i
    put(ws, r, 1, a["app_id"])
    put(ws, r, 2, a["market"])
    put(ws, r, 3, a["category"])
    put(ws, r, 4, a["product_type"])
    hit_range = f"'规则命中明细'!$A${HIT_FIRST}:$A${HIT_LAST}"
    branch_range = f"'规则命中明细'!$E${HIT_FIRST}:$E${HIT_LAST}"
    put(ws, r, 5, (f"=COUNTIFS({hit_range},A{r},{branch_range},\"禁售\")", a["hit_counts"]["禁售"]), fmt=INT_FMT)
    put(ws, r, 6, (f"=COUNTIFS({hit_range},A{r},{branch_range},\"限售\")", a["hit_counts"]["限售"]), fmt=INT_FMT)
    put(ws, r, 7, (f"=COUNTIFS({hit_range},A{r},{branch_range},\"条件可售\")", a["hit_counts"]["条件可售"]), fmt=INT_FMT)
    put(ws, r, 8, (f"=IF(E{r}>0,\"禁售\",IF(F{r}>0,\"限售\",\"条件可售\"))", a["branch"]))
    put(ws, r, 9, (f"=IF(H{r}=\"禁售\",\"是\",\"否\")", "是" if a["branch"] == "禁售" else "否"))
    put(ws, r, 10, a["primary_rule"]["rule_id"])
    put(ws, r, 11, "；".join(a["hit_rule_ids"]))
    reason = f"{a['primary_rule']['rule_id']}优先；{a['primary_rule']['name']}"
    if a["branch"] == "禁售" and a["hit_counts"]["限售"] > 0:
        reason += "；同时命中限售规则但禁售优先"
    put(ws, r, 12, reason)
autowidth(ws, [14, 8, 14, 20, 12, 12, 12, 12, 10, 16, 58, 62])
wrap_all(ws, 1)

# ---- Sheet3 资质与条件核验 ----
ws = ws_qual
ws.cell(row=1, column=1, value=f"{ENTITY} · 商家资质与条件核验").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=12)
headers = ["申请ID", "分支", "许可必需", "许可状态", "许可核验", "应核验条件数", "已通过数", "缺失数", "风险缺口数", "缺失条件", "最终准入状态", "后续动作"]
for c, h in enumerate(headers, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
for i, a in enumerate(APPLICATIONS):
    r = DETAIL_FIRST + i
    license_check = "不适用" if not a["license_required"] else ("是" if a["license_ok"] else "否")
    put(ws, r, 1, a["app_id"])
    put(ws, r, 2, (f"='逐案规则判定'!H{r}", a["branch"]))
    put(ws, r, 3, (f"=IF(B{r}=\"限售\",\"是\",\"否\")", "是" if a["license_required"] else "否"))
    put(ws, r, 4, a["license_state"])
    put(ws, r, 5, (f"=IF(C{r}=\"否\",\"不适用\",IF(D{r}=\"有效\",\"是\",\"否\"))", license_check))
    put(ws, r, 6, a["required_condition_count"], fmt=INT_FMT)
    put(ws, r, 7, a["passed_condition_count"], fmt=INT_FMT)
    put(ws, r, 8, (f"=F{r}-G{r}", a["missing_condition_count"]), fmt=INT_FMT)
    risk_formula = f"=H{r}+IF(AND(B{r}=\"限售\",E{r}=\"否\"),1,0)"
    put(ws, r, 9, (risk_formula, a["risk_gap_count"]), fmt=INT_FMT)
    put(ws, r, 10, a["missing_items"])
    decision_formula = (f"=IF(B{r}=\"禁售\",\"禁售硬阻断\",IF(B{r}=\"限售\",IF(E{r}=\"否\",\"限售许可暂缓\","
                        f"IF(H{r}=0,\"限售许可通过\",\"限售补正后通过\")),IF(H{r}=0,\"条件可售通过\","
                        f"IF(H{r}<=2,\"条件补正后通过\",\"条件未齐暂缓\"))))")
    put(ws, r, 11, (decision_formula, a["final_decision"]))
    action_formula = (f"=IF(K{r}=\"禁售硬阻断\",\"立即终止准入并复核禁售命中\",IF(OR(K{r}=\"限售许可暂缓\",K{r}=\"条件未齐暂缓\"),"
                      f"\"补齐资质/条件后复审\",IF(K{r}=\"限售补正后通过\",\"限售许可维持，补正材料后上架\","
                      f"IF(K{r}=\"条件补正后通过\",\"缴纳保证金并限期补正\",\"缴纳保证金后放行\"))))")
    action_cache = {
        "禁售硬阻断": "立即终止准入并复核禁售命中",
        "限售许可暂缓": "补齐资质/条件后复审",
        "条件未齐暂缓": "补齐资质/条件后复审",
        "限售补正后通过": "限售许可维持，补正材料后上架",
        "条件补正后通过": "缴纳保证金并限期补正",
    }.get(a["final_decision"], "缴纳保证金后放行")
    put(ws, r, 12, (action_formula, action_cache))
autowidth(ws, [14, 12, 10, 12, 10, 14, 10, 10, 12, 58, 16, 48])
wrap_all(ws, 1)

# ---- Sheet4 保证金计算明细 ----
ws = ws_dep
ws.cell(row=1, column=1, value=f"{ENTITY} · USD/MXN 保证金计算明细（分币种，不折算）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=13)
headers = ["申请ID", "市场", "币种", "类目", "分支", "基础保证金", "单缺口加收", "风险缺口数", "核定保证金", "最终准入状态", "缴纳状态", "本次应收", "说明"]
for c, h in enumerate(headers, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
for i, a in enumerate(APPLICATIONS):
    r = DETAIL_FIRST + i
    put(ws, r, 1, a["app_id"])
    put(ws, r, 2, a["market"])
    put(ws, r, 3, (f"=IF(B{r}=\"US\",\"USD\",\"MXN\")", a["currency"]))
    put(ws, r, 4, a["category"])
    put(ws, r, 5, (f"='逐案规则判定'!H{r}", a["branch"]))
    put(ws, r, 6, a["deposit_base"], fmt=INT_FMT)
    put(ws, r, 7, a["deposit_unit"], fmt=INT_FMT)
    put(ws, r, 8, (f"='资质与条件核验'!I{r}", a["risk_gap_count"]), fmt=INT_FMT)
    put(ws, r, 9, (f"=IF(E{r}=\"禁售\",0,ROUND(F{r}+G{r}*H{r},2))", a["deposit_assessed"]), fmt=INT_FMT)
    put(ws, r, 10, (f"='资质与条件核验'!K{r}", a["final_decision"]))
    put(ws, r, 11, (f"=IF(OR(J{r}=\"限售许可通过\",J{r}=\"限售补正后通过\",J{r}=\"条件可售通过\",J{r}=\"条件补正后通过\"),\"本次应缴\",\"暂不收缴\")", a["collect_status"]))
    put(ws, r, 12, (f"=IF(K{r}=\"本次应缴\",I{r},0)", a["deposit_due_now"]), fmt=INT_FMT)
    note = "禁售硬阻断，不产生保证金" if a["branch"] == "禁售" else (
        "本次缴纳后放行/补正" if a["collect_status"] == "本次应缴" else "资质或条件闭环后再收缴"
    )
    put(ws, r, 13, note)
autowidth(ws, [14, 8, 10, 14, 12, 14, 14, 12, 14, 18, 12, 14, 46])
wrap_all(ws, 1)

# ---- Sheet6 硬阻断与限售复核 ----
ws = ws_review
ws.cell(row=1, column=1, value=f"{ENTITY} · 硬阻断与限售复核").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=10)
review_headers = ["复核ID", "申请ID", "分支", "首要规则", "许可状态", "缺失数", "硬阻断", "复核结论", "保证金处理", "复核动作"]
for c, h in enumerate(review_headers, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
review_apps = [a for a in APPLICATIONS if a["branch"] in ("禁售", "限售")]
for j, a in enumerate(review_apps, 1):
    r = 3 + j
    detail_r = DETAIL_FIRST + a["idx"] - 1
    put(ws, r, 1, f"RV-2602-{j:02d}")
    put(ws, r, 2, a["app_id"])
    put(ws, r, 3, (f"='逐案规则判定'!H{detail_r}", a["branch"]))
    put(ws, r, 4, a["primary_rule"]["rule_id"])
    put(ws, r, 5, a["license_state"])
    put(ws, r, 6, (f"='资质与条件核验'!H{detail_r}", a["missing_condition_count"]), fmt=INT_FMT)
    put(ws, r, 7, (f"=IF(C{r}=\"禁售\",\"是\",\"否\")", "是" if a["branch"] == "禁售" else "否"))
    if a["branch"] == "禁售":
        concl = "禁售命中优先，资质/保证金不得补救"
        dep_treat = "不产生保证金"
    elif a["license_state"] == "有效":
        concl = "限售许可复核通过"
        dep_treat = "按矩阵核定"
    else:
        concl = "限售许可补齐前不得上架"
        dep_treat = "暂不收缴"
    put(ws, r, 8, (f"=IF(G{r}=\"是\",\"禁售命中优先，资质/保证金不得补救\",IF(E{r}=\"有效\",\"限售许可复核通过\",\"限售许可补齐前不得上架\"))", concl))
    put(ws, r, 9, (f"=IF(G{r}=\"是\",\"不产生保证金\",IF(H{r}=\"限售许可复核通过\",\"按矩阵核定\",\"暂不收缴\"))", dep_treat))
    put(ws, r, 10, a["next_action"])
autowidth(ws, [14, 14, 12, 16, 12, 10, 10, 48, 18, 54])
wrap_all(ws, 1)

# ---- Sheet1 准入结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · {BATCH_MONTH} 美墨跨境商家准入清单核验总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=10)
ws.cell(row=2, column=1, value=f"核验截止日 {REVIEW_DATE.isoformat()}；批次 {BATCH_ID}；金额按 USD/MXN 分币种列示，不做汇率折算。").font = NOTE_FONT

# 分支总览
for c, h in enumerate(["分支", "申请数", "占比", "硬阻断数", "USD核定保证金", "MXN核定保证金", "分支说明"], 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
branch_desc = {
    "禁售": "命中禁售规则即终止准入，许可/保证金不得补救",
    "限售": "须持市场别类目许可；许可缺失则暂缓",
    "条件可售": "无禁售/限售命中，但5项条件需逐项闭环",
}
for rr, branch in enumerate(["禁售", "限售", "条件可售"], 4):
    put(ws, rr, 1, branch)
    put(ws, rr, 2, (f"=COUNTIF('逐案规则判定'!$H$4:$H${DETAIL_LAST},A{rr})", BRANCH_CNT[branch]), fmt=INT_FMT)
    put(ws, rr, 3, (f"=B{rr}/{TOTAL_APPLICATIONS}", BRANCH_CNT[branch] / TOTAL_APPLICATIONS), fmt=PCT6_FMT)
    hard_cache = BRANCH_CNT["禁售"] if branch == "禁售" else 0
    put(ws, rr, 4, (f"=COUNTIFS('逐案规则判定'!$H$4:$H${DETAIL_LAST},A{rr},'逐案规则判定'!$I$4:$I${DETAIL_LAST},\"是\")", hard_cache), fmt=INT_FMT)
    put(ws, rr, 5, (f"=SUMIFS('保证金计算明细'!$I$4:$I${DETAIL_LAST},'保证金计算明细'!$E$4:$E${DETAIL_LAST},A{rr},'保证金计算明细'!$C$4:$C${DETAIL_LAST},\"USD\")", DEPOSIT_BY_CCY_BRANCH[("USD", branch)]), fmt=INT_FMT)
    put(ws, rr, 6, (f"=SUMIFS('保证金计算明细'!$I$4:$I${DETAIL_LAST},'保证金计算明细'!$E$4:$E${DETAIL_LAST},A{rr},'保证金计算明细'!$C$4:$C${DETAIL_LAST},\"MXN\")", DEPOSIT_BY_CCY_BRANCH[("MXN", branch)]), fmt=INT_FMT)
    put(ws, rr, 7, branch_desc[branch])

# 市场×分支矩阵
ws.cell(row=9, column=1, value="市场 × 分支闭合矩阵").font = SECT_FONT
for c, h in enumerate(["市场", "禁售", "限售", "条件可售", "合计", "市场占比"], 1):
    put(ws, 10, c, h, bold=True, fill=HDR_FILL)
for rr, market in enumerate(["US", "MX"], 11):
    put(ws, rr, 1, market)
    for cc, branch in enumerate(["禁售", "限售", "条件可售"], 2):
        col_letter = get_column_letter(cc)
        cnt = MARKET_BRANCH[market][branch]
        put(ws, rr, cc, (f"=COUNTIFS('逐案规则判定'!$B$4:$B${DETAIL_LAST},A{rr},'逐案规则判定'!$H$4:$H${DETAIL_LAST},{col_letter}$10)", cnt), fmt=INT_FMT)
    put(ws, rr, 5, (f"=SUM(B{rr}:D{rr})", MARKET_CNT[market]), fmt=INT_FMT)
    put(ws, rr, 6, (f"=E{rr}/{TOTAL_APPLICATIONS}", MARKET_CNT[market] / TOTAL_APPLICATIONS), fmt=PCT6_FMT)
put(ws, 13, 1, "合计", bold=True)
for cc in range(2, 5):
    col = get_column_letter(cc)
    total = sum(MARKET_BRANCH[m][["禁售", "限售", "条件可售"][cc - 2]] for m in ("US", "MX"))
    put(ws, 13, cc, (f"=SUM({col}11:{col}12)", total), fmt=INT_FMT, bold=True)
put(ws, 13, 5, ("=SUM(E11:E12)", TOTAL_APPLICATIONS), fmt=INT_FMT, bold=True)
put(ws, 13, 6, ("=E13/40", 1.0), fmt=PCT6_FMT, bold=True)

# 类目×分支矩阵
ws.cell(row=15, column=1, value="类目 × 分支闭合矩阵").font = SECT_FONT
for c, h in enumerate(["类目", "禁售", "限售", "条件可售", "合计", "类目占比"], 1):
    put(ws, 16, c, h, bold=True, fill=HDR_FILL)
for rr, category in enumerate(["母婴小家电", "儿童玩具"], 17):
    put(ws, rr, 1, category)
    for cc, branch in enumerate(["禁售", "限售", "条件可售"], 2):
        col_letter = get_column_letter(cc)
        cnt = CATEGORY_BRANCH[category][branch]
        put(ws, rr, cc, (f"=COUNTIFS('逐案规则判定'!$C$4:$C${DETAIL_LAST},A{rr},'逐案规则判定'!$H$4:$H${DETAIL_LAST},{col_letter}$16)", cnt), fmt=INT_FMT)
    put(ws, rr, 5, (f"=SUM(B{rr}:D{rr})", CATEGORY_CNT[category]), fmt=INT_FMT)
    put(ws, rr, 6, (f"=E{rr}/{TOTAL_APPLICATIONS}", CATEGORY_CNT[category] / TOTAL_APPLICATIONS), fmt=PCT6_FMT)
put(ws, 19, 1, "合计", bold=True)
for cc in range(2, 5):
    col = get_column_letter(cc)
    total = sum(CATEGORY_BRANCH[cate][["禁售", "限售", "条件可售"][cc - 2]] for cate in CATEGORY_BRANCH)
    put(ws, 19, cc, (f"=SUM({col}17:{col}18)", total), fmt=INT_FMT, bold=True)
put(ws, 19, 5, ("=SUM(E17:E18)", TOTAL_APPLICATIONS), fmt=INT_FMT, bold=True)
put(ws, 19, 6, ("=E19/40", 1.0), fmt=PCT6_FMT, bold=True)

# 最终状态分布
ws.cell(row=21, column=1, value="最终准入状态分布").font = SECT_FONT
for c, h in enumerate(["最终状态", "申请数", "占比", "处理口径"], 1):
    put(ws, 22, c, h, bold=True, fill=HDR_FILL)
status_order = ["禁售硬阻断", "限售许可通过", "限售补正后通过", "限售许可暂缓", "条件可售通过", "条件补正后通过", "条件未齐暂缓"]
status_desc = {
    "禁售硬阻断": "终止准入，冻结上架",
    "限售许可通过": "缴纳保证金后准入",
    "限售补正后通过": "缴纳保证金并补正材料",
    "限售许可暂缓": "补许可后复审，暂不上架",
    "条件可售通过": "缴纳保证金后准入",
    "条件补正后通过": "缴纳保证金，限期补正",
    "条件未齐暂缓": "条件闭环后复审",
}
for rr, status in enumerate(status_order, 23):
    put(ws, rr, 1, status)
    put(ws, rr, 2, (f"=COUNTIF('资质与条件核验'!$K$4:$K${DETAIL_LAST},A{rr})", FINAL_CNT[status]), fmt=INT_FMT)
    put(ws, rr, 3, (f"=B{rr}/{TOTAL_APPLICATIONS}", FINAL_CNT[status] / TOTAL_APPLICATIONS), fmt=PCT6_FMT)
    put(ws, rr, 4, status_desc[status])
put(ws, 30, 1, "合计", bold=True)
put(ws, 30, 2, ("=SUM(B23:B29)", TOTAL_APPLICATIONS), fmt=INT_FMT, bold=True)
put(ws, 30, 3, ("=B30/40", 1.0), fmt=PCT6_FMT, bold=True)
put(ws, 30, 4, "七类状态互斥且全覆盖", bold=True)

# 保证金币种汇总
ws.cell(row=32, column=1, value="保证金币种汇总（禁止跨币种相加）").font = SECT_FONT
for c, h in enumerate(["币种", "申请数", "核定保证金合计", "本次应收合计", "户均核定", "口径"], 1):
    put(ws, 33, c, h, bold=True, fill=HDR_FILL)
for rr, ccy in enumerate(["USD", "MXN"], 34):
    agg = DEPOSIT_BY_CCY[ccy]
    put(ws, rr, 1, ccy)
    put(ws, rr, 2, (f"=COUNTIF('保证金计算明细'!$C$4:$C${DETAIL_LAST},A{rr})", agg["applications"]), fmt=INT_FMT)
    put(ws, rr, 3, (f"=SUMIF('保证金计算明细'!$C$4:$C${DETAIL_LAST},A{rr},'保证金计算明细'!$I$4:$I${DETAIL_LAST})", agg["assessed"]), fmt=INT_FMT)
    put(ws, rr, 4, (f"=SUMIF('保证金计算明细'!$C$4:$C${DETAIL_LAST},A{rr},'保证金计算明细'!$L$4:$L${DETAIL_LAST})", agg["due_now"]), fmt=INT_FMT)
    put(ws, rr, 5, (f"=ROUND(C{rr}/B{rr},2)", round(agg["assessed"] / agg["applications"], 2)), fmt=NUM2_FMT)
    put(ws, rr, 6, "市场币种实算；不与另一币种合并")
autowidth(ws, [18, 14, 14, 14, 20, 20, 62, 16, 16, 16])
wrap_all(ws, 1)

# ---- Sheet7 计数闭合与后续动作 ----
ws = ws_check
ws.cell(row=1, column=1, value=f"{ENTITY} · 计数闭合与后续动作").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=7)
for c, h in enumerate(["校验项", "左侧公式值", "右侧公式值", "差异", "结果", "口径说明", "责任动作"], 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)

checks = [
    ("申请总数", f"=COUNTA('逐案规则判定'!A4:A{DETAIL_LAST})", TOTAL_APPLICATIONS, f"={TOTAL_APPLICATIONS}", TOTAL_APPLICATIONS, "逐案明细40行", "批次管理员"),
    ("禁售分支数", "=COUNTIF('逐案规则判定'!H4:H43,\"禁售\")", BRANCH_CNT["禁售"], "=9", 9, "禁售9件", "准入核验"),
    ("限售分支数", "=COUNTIF('逐案规则判定'!H4:H43,\"限售\")", BRANCH_CNT["限售"], "=14", 14, "限售14件", "准入核验"),
    ("条件可售分支数", "=COUNTIF('逐案规则判定'!H4:H43,\"条件可售\")", BRANCH_CNT["条件可售"], "=17", 17, "条件可售17件", "准入核验"),
    ("三分支闭合", "=SUM('准入结论总览'!B4:B6)", TOTAL_APPLICATIONS, "=40", TOTAL_APPLICATIONS, "禁售+限售+条件可售=40", "准入核验"),
    ("市场矩阵闭合", "=SUM('准入结论总览'!B11:D12)", TOTAL_APPLICATIONS, "=40", TOTAL_APPLICATIONS, "US/MX × 三分支合计=40", "批次管理员"),
    ("类目矩阵闭合", "=SUM('准入结论总览'!B17:D18)", TOTAL_APPLICATIONS, "=40", TOTAL_APPLICATIONS, "两类目 × 三分支合计=40", "批次管理员"),
    ("最终状态闭合", "=SUM('准入结论总览'!B23:B29)", TOTAL_APPLICATIONS, "=40", TOTAL_APPLICATIONS, "七类最终状态合计=40", "合规复核"),
    ("禁售硬阻断一致", "='准入结论总览'!D4", BRANCH_CNT["禁售"], "='准入结论总览'!B4", BRANCH_CNT["禁售"], "禁售申请必须全部硬阻断", "合规复核"),
    ("禁售保证金为零", "=SUMIF('保证金计算明细'!E4:E43,\"禁售\",'保证金计算明细'!I4:I43)", 0, "=0", 0, "禁售不得生成保证金", "结算运营"),
    ("条件证据总行数", f"=SUM('资质与条件核验'!F4:F{DETAIL_LAST})", REQUIRED_CONDITION_TOTAL, f"={REQUIRED_CONDITION_TOTAL}", REQUIRED_CONDITION_TOTAL, "31件非禁售×5项条件=155", "资料审核"),
    ("条件通过缺失闭合", f"=SUM('资质与条件核验'!G4:G{DETAIL_LAST})+SUM('资质与条件核验'!H4:H{DETAIL_LAST})", REQUIRED_CONDITION_TOTAL, f"={REQUIRED_CONDITION_TOTAL}", REQUIRED_CONDITION_TOTAL, "通过数+缺失数=应核验数", "资料审核"),
    ("限售许可暂缓数", "=COUNTIFS('资质与条件核验'!B4:B43,\"限售\",'资质与条件核验'!E4:E43,\"否\")", FINAL_CNT["限售许可暂缓"], "=7", FINAL_CNT["限售许可暂缓"], "许可缺失/无效的限售申请7件", "合规复核"),
    ("USD核定保证金", "='准入结论总览'!C34", DEPOSIT_BY_CCY["USD"]["assessed"], f"={DEPOSIT_BY_CCY['USD']['assessed']}", DEPOSIT_BY_CCY["USD"]["assessed"], "USD币种独立合计", "结算运营"),
    ("MXN核定保证金", "='准入结论总览'!C35", DEPOSIT_BY_CCY["MXN"]["assessed"], f"={DEPOSIT_BY_CCY['MXN']['assessed']}", DEPOSIT_BY_CCY["MXN"]["assessed"], "MXN币种独立合计", "结算运营"),
    ("USD本次应收", "='准入结论总览'!D34", DEPOSIT_BY_CCY["USD"]["due_now"], f"={DEPOSIT_BY_CCY['USD']['due_now']}", DEPOSIT_BY_CCY["USD"]["due_now"], "USD本次应收独立合计", "结算运营"),
    ("MXN本次应收", "='准入结论总览'!D35", DEPOSIT_BY_CCY["MXN"]["due_now"], f"={DEPOSIT_BY_CCY['MXN']['due_now']}", DEPOSIT_BY_CCY["MXN"]["due_now"], "MXN本次应收独立合计", "结算运营"),
    ("规则命中台账", f"=COUNTA('规则命中明细'!A4:A{HIT_LAST})", len(RULE_HIT_ROWS), f"={len(RULE_HIT_ROWS)}", len(RULE_HIT_ROWS), "命中台账与逐案规则链一致", "准入核验"),
]
row = 4
for name, lf, lv, rf, rv, note, owner in checks:
    put(ws, row, 1, name)
    put(ws, row, 2, (lf, lv), fmt=NUM2_FMT if isinstance(lv, float) else INT_FMT)
    put(ws, row, 3, (rf, rv), fmt=NUM2_FMT if isinstance(rv, float) else INT_FMT)
    diff = round(lv - rv, 8) if isinstance(lv, (int, float)) and isinstance(rv, (int, float)) else 0
    put(ws, row, 4, (f"=B{row}-C{row}", diff), fmt=NUM2_FMT)
    put(ws, row, 5, (f"=IF(ABS(D{row})<0.000001,\"通过\",\"失败\")", "通过"))
    put(ws, row, 6, note)
    put(ws, row, 7, owner)
    row += 1

action_start = row + 2
ws.cell(row=action_start - 1, column=1, value="后续动作池").font = SECT_FONT
for c, h in enumerate(["动作类型", "对象数", "对象口径", "截止要求", "责任角色"], 1):
    put(ws, action_start, c, h, bold=True, fill=HDR_FILL)
action_rows = [
    ("禁售复核", len(HARD_BLOCK_APPS), "全部禁售硬阻断申请", "2026-03-02前完成双人复核与同商家排查", "合规复核"),
    ("限售许可追缴", FINAL_CNT["限售许可暂缓"], "限售许可暂缓申请", "许可补齐前不得上架", "类目运营"),
    ("材料补正", FINAL_CNT["限售补正后通过"] + FINAL_CNT["条件补正后通过"], "限售补正后通过+条件补正后通过", "上架前列示材料逐项闭环", "资料审核"),
    ("条件整改复审", FINAL_CNT["条件未齐暂缓"], "条件未齐暂缓申请", "缺失条件闭环后重新进入核验", "资料审核"),
    ("保证金账单", sum(1 for a in APPLICATIONS if a["collect_status"] == "本次应缴"), "缴纳状态为本次应缴的申请", "按USD/MXN分币种出账", "结算运营"),
]
for rr, rowvals in enumerate(action_rows, action_start + 1):
    for cc, v in enumerate(rowvals, 1):
        put(ws, rr, cc, v, fmt=INT_FMT if cc == 2 else None)
autowidth(ws, [24, 22, 22, 14, 12, 62, 18])
wrap_all(ws, 1)

# 保存并验证交付物
deliverable_name = "棉朵BloomBaby_2026-02美墨跨境商家准入清单核验报告.xlsx"
deliverable_path = os.path.join(DEL, deliverable_name)
formula_cell_count = len(FORMULA_CACHE)
expected_cache = dict(FORMULA_CACHE)
save_with_cache(wb, deliverable_path)
readback_errors = verify_formula_cache(deliverable_path, expected_cache)
assert not readback_errors, readback_errors[:10]
print(f"deliverable done; formula_cache={formula_cell_count}; readback_errors=0")

# ============================================================
# 十、禁用品牌词扫描与 stats.json
# ============================================================
def forbidden_terms():
    return ["朵" + "芽", ("Doo" + "ya").lower(), "乐购" + "优品"]


def scan_xlsx_forbidden(paths):
    hits = []
    terms = forbidden_terms()
    for path in paths:
        with zipfile.ZipFile(path, "r") as zf:
            for name in zf.namelist():
                if not name.endswith((".xml", ".rels")):
                    continue
                text = zf.read(name).decode("utf-8", errors="ignore").lower()
                for term in terms:
                    if term.lower() in text:
                        hits.append((path, name, term))
    return hits


xlsx_paths = [os.path.join(ATT, p) for p in sorted(os.listdir(ATT)) if p.endswith(".xlsx")]
xlsx_paths.append(deliverable_path)
brand_hits = scan_xlsx_forbidden(xlsx_paths)
assert not brand_hits, brand_hits

# 汇总型统计：全部从 APPLICATIONS 自下而上计算，不硬编码结果。
status_by_branch = defaultdict(Counter)
for a in APPLICATIONS:
    status_by_branch[a["branch"]][a["final_decision"]] += 1

deposit_cases = [a for a in APPLICATIONS if a["collect_status"] == "本次应缴"]
rectify_count = FINAL_CNT["限售补正后通过"] + FINAL_CNT["条件补正后通过"]
prohibited_rule_counter = Counter(h["rule_id"] for a in HARD_BLOCK_APPS for h in a["hits"] if h["branch"] == "禁售")

stats = dict(
    tid=TID,
    entity=ENTITY,
    company=COMPANY,
    scenario="2026-02美墨跨境商家准入清单核验",
    batch_id=BATCH_ID,
    review_date=REVIEW_DATE.isoformat(),
    applications=dict(
        total=TOTAL_APPLICATIONS,
        market_counts=dict(sorted(MARKET_CNT.items())),
        category_counts=dict(sorted(CATEGORY_CNT.items())),
        branch_counts=dict(sorted(BRANCH_CNT.items())),
        final_status_counts=dict(sorted(FINAL_CNT.items())),
        market_branch_matrix={m: dict(sorted(MARKET_BRANCH[m].items())) for m in sorted(MARKET_BRANCH)},
        category_branch_matrix={c: dict(sorted(CATEGORY_BRANCH[c].items())) for c in sorted(CATEGORY_BRANCH)},
    ),
    hard_block=dict(
        cases=len(HARD_BLOCK_APPS),
        case_ids=[a["app_id"] for a in HARD_BLOCK_APPS],
        license_valid_but_blocked=len(HARD_BLOCK_LICENSE_OK),
        license_valid_but_blocked_ids=[a["app_id"] for a in HARD_BLOCK_LICENSE_OK],
        restricted_overlap_cases=len(HARD_BLOCK_WITH_RESTRICTED_OVERLAP),
        prohibited_rule_hit_counts=dict(sorted(prohibited_rule_counter.items())),
        deposit_assessed_total=sum(a["deposit_assessed"] for a in HARD_BLOCK_APPS),
    ),
    conditions=dict(
        non_prohibited_cases=sum(1 for a in APPLICATIONS if a["branch"] != "禁售"),
        required_total=REQUIRED_CONDITION_TOTAL,
        passed_total=PASSED_CONDITION_TOTAL,
        missing_total=MISSING_CONDITION_TOTAL,
        completion_rate=pct6(PASSED_CONDITION_TOTAL, REQUIRED_CONDITION_TOTAL),
        rectification_cases=rectify_count,
    ),
    deposits=dict(
        by_currency={ccy: dict(v) for ccy, v in sorted(DEPOSIT_BY_CCY.items())},
        by_currency_branch={f"{ccy}|{branch}": DEPOSIT_BY_CCY_BRANCH[(ccy, branch)]
                            for ccy in ("USD", "MXN") for branch in ("禁售", "限售", "条件可售")},
        collect_now_cases=len(deposit_cases),
        collect_now_ids=[a["app_id"] for a in deposit_cases],
        fx_policy="USD/MXN分币种列示；禁止汇率折算和跨币种合并",
    ),
    rules=dict(
        rule_definitions=len(RULES),
        hit_rows=len(RULE_HIT_ROWS),
        prohibited_hit_rows=sum(1 for h in RULE_HIT_ROWS if h["branch"] == "禁售"),
        restricted_hit_rows=sum(1 for h in RULE_HIT_ROWS if h["branch"] == "限售"),
        conditional_hit_rows=sum(1 for h in RULE_HIT_ROWS if h["branch"] == "条件可售"),
    ),
    inputs=[dict(
        app_id=a["app_id"], merchant_id=a["merchant_id"], market=a["market"], category=a["category"],
        product_type=a["product_type"], branch=a["branch"], primary_rule=a["primary_rule"]["rule_id"],
        hit_rule_ids=a["hit_rule_ids"], license_state=a["license_state"],
        required_conditions=a["required_condition_count"], passed_conditions=a["passed_condition_count"],
        missing_conditions=a["missing_condition_count"], risk_gap_count=a["risk_gap_count"],
        final_decision=a["final_decision"], deposit_base=a["deposit_base"], deposit_unit=a["deposit_unit"],
        deposit_assessed=a["deposit_assessed"], collect_status=a["collect_status"], deposit_due_now=a["deposit_due_now"],
    ) for a in APPLICATIONS],
    validation=dict(
        branch_count_sum=sum(BRANCH_CNT.values()),
        market_count_sum=sum(MARKET_CNT.values()),
        category_count_sum=sum(CATEGORY_CNT.values()),
        final_status_sum=sum(FINAL_CNT.values()),
        condition_pass_plus_missing=PASSED_CONDITION_TOTAL + MISSING_CONDITION_TOTAL,
        required_condition_total=REQUIRED_CONDITION_TOTAL,
        prohibited_deposit_total=sum(a["deposit_assessed"] for a in HARD_BLOCK_APPS),
        formula_cells=formula_cell_count,
        cached_formula_cells=len(expected_cache),
        readback_errors=len(readback_errors),
        forbidden_brand_hits=len(brand_hits),
    ),
    deliverable=dict(file=deliverable_name, sheets=7),
)

assert stats["validation"]["branch_count_sum"] == TOTAL_APPLICATIONS
assert stats["validation"]["market_count_sum"] == TOTAL_APPLICATIONS
assert stats["validation"]["category_count_sum"] == TOTAL_APPLICATIONS
assert stats["validation"]["final_status_sum"] == TOTAL_APPLICATIONS
assert stats["validation"]["condition_pass_plus_missing"] == REQUIRED_CONDITION_TOTAL
assert stats["validation"]["required_condition_total"] == REQUIRED_CONDITION_TOTAL
assert stats["validation"]["prohibited_deposit_total"] == 0
assert stats["validation"]["formula_cells"] == stats["validation"]["cached_formula_cells"]
assert stats["validation"]["readback_errors"] == 0
assert stats["validation"]["forbidden_brand_hits"] == 0
assert sum(MARKET_BRANCH["US"].values()) + sum(MARKET_BRANCH["MX"].values()) == TOTAL_APPLICATIONS
assert sum(CATEGORY_BRANCH["母婴小家电"].values()) + sum(CATEGORY_BRANCH["儿童玩具"].values()) == TOTAL_APPLICATIONS
assert DEPOSIT_BY_CCY_BRANCH[("USD", "禁售")] == 0
assert DEPOSIT_BY_CCY_BRANCH[("MXN", "禁售")] == 0

with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)
print("stats.json written")
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
print("summary:", json.dumps(stats["applications"], ensure_ascii=False), json.dumps(stats["deposits"]["by_currency"], ensure_ascii=False))
