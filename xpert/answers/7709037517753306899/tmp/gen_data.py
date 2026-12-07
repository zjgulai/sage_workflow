#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037517753306899 商品内容与合规审核工作流 > 编写商品详情文案（P2，meta_hit=false）
场景：棉朵BloomBaby 婴儿辅食机在 Mercado Libre 墨西哥站发布前的西语详情页编制。
      以 127V/60Hz 墨西哥 SKU 为唯一目标版本，完成六模块本地化、容量与清洗边界、
      功效宣称降级、USD 成本到 MXN 售价联动及术语一致性校验。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from decimal import Decimal, ROUND_CEILING, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037517753306899"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
SKU = "BB-BF127-MX"
FREEZE_DATE = "2026-02-20"
MARKETPLACE = "Mercado Libre México"
CATEGORY = "婴儿辅食机 / procesador de alimentos para bebé"
TITLE_TEXT = "Procesador de alimentos para bebé 棉朵BloomBaby vapor puré"
TITLE_LIMIT = 60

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
NUM1_FMT = "0.0"
NUM2_FMT = "0.00"
NUM4_FMT = "0.0000"
MONEY_FMT = '#,##0.00'
PCT2_FMT = "0.00%"
PCT6_FMT = "0.000000%"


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


def D(x):
    return Decimal(str(x))


def dec_float(x):
    return float(x)


def round6(x):
    return float(D(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP))


def price_round_up_99(p):
    """按定价规则：在理论最低含税价基础上向上取最近100整数段后再减1，形成99结尾价。"""
    return int(((D(p) + Decimal("1")) / Decimal("100")).to_integral_value(rounding=ROUND_CEILING) * Decimal("100") - Decimal("1"))

# ============================================================
# 二、SKU、测试、本地化、宣称、术语、价格输入数据
# ============================================================
SKU_VARIANTS = [
    dict(sku="BB-BF127-MX", market="墨西哥", voltage=127, frequency=60, plug="Type A / NEMA 1-15 两扁插", power=300,
         cup_total_ml=600, food_min_ml=120, food_max_ml=450, water_tank_ml=180, target="是",
         cert="NOMX-EL-2481", exclusion="目标SKU；证书覆盖墨西哥127V版本"),
    dict(sku="BB-BF120-CO", market="哥伦比亚", voltage=120, frequency=60, plug="Type A / NEMA 1-15 两扁插", power=295,
         cup_total_ml=600, food_min_ml=120, food_max_ml=450, water_tank_ml=180, target="否",
         cert="CO-EL-1042", exclusion="非墨西哥证书与铭版；不得用于MX发布"),
    dict(sku="BB-BF220-CL", market="智利", voltage=220, frequency=50, plug="Type C 两圆插", power=320,
         cup_total_ml=600, food_min_ml=120, food_max_ml=450, water_tank_ml=180, target="否",
         cert="CL-EL-3310", exclusion="220V/50Hz；用于墨西哥会造成电气不匹配"),
    dict(sku="BB-BF220-AR", market="阿根廷", voltage=220, frequency=50, plug="Type I 三斜插", power=320,
         cup_total_ml=600, food_min_ml=120, food_max_ml=450, water_tank_ml=180, target="否",
         cert="AR-EL-7716", exclusion="220V/50Hz且插型不同；禁止混用"),
    dict(sku="BB-BF230-EU", market="欧盟", voltage=230, frequency=50, plug="Type C/E 欧规插", power=320,
         cup_total_ml=600, food_min_ml=120, food_max_ml=450, water_tank_ml=180, target="否",
         cert="EU-CE-8812", exclusion="非拉美目标版本；不得进入MX文案"),
]
assert len([v for v in SKU_VARIANTS if v["target"] == "是"]) == 1
TARGET = [v for v in SKU_VARIANTS if v["target"] == "是"][0]

FUNCTIONAL_TESTS = [
    ["FT-01", "蒸搅一体功能", "蒸汽烹饪后同一杯体完成搅打", "连续10个循环无功能失效", "通过", "支撑『同杯蒸搅』"],
    ["FT-02", "胡萝卜循环时间", "300g、约2cm切块、180mL水", "12分钟达到内部熟化判定", "通过", "支撑具体时间写法"],
    ["FT-03", "苹果循环时间", "350g、约2cm切块、180mL水", "13分钟达到内部熟化判定", "通过", "用于容量/负载边界"],
    ["FT-04", "噪声实测", "距机1m、搅打档、空半载水声修正", "64.7 dB(A)", "通过", "支撑64.7 dB(A)，不支持『超静音』"],
    ["FT-05", "缺水自动停机", "水箱耗尽后观察", "25秒内自动停机", "通过", "支撑缺水停机；不支持绝对安全"],
    ["FT-06", "负载质地均匀度", "300g胡萝卜测试批次", "无明显未熟硬芯；仅限测试条件", "通过", "需写测试条件，不支持绝对均匀"],
    ["FT-07", "洗碗机耐久", "杯体/杯盖/蒸篮50循环", "外观与密封合格；刀组未纳入", "通过", "支撑分部件清洗边界"],
    ["FT-08", "除垢流程", "10g柠檬酸+200mL水、空机循环", "水垢残留判定合格", "通过", "支撑每10循环除垢"],
]

CERTIFICATIONS = [
    ["CERT-01", "NOMX-EL-2481", "NOM-001-SCFI-2018家用电气安全", "BB-BF127-MX", "有效至2027-11-30", "可写证书事实，不扩展为全市场通用"],
    ["CERT-02", "FC-2026-018", "食品接触PP部件BPA未检出", "杯体/杯盖/蒸篮", "2026-01-30签发", "可写『食品接触部件BPA未检出』"],
    ["CERT-03", "FCM-2026-021", "刀组304不锈钢材质核验", "刀组", "2026-01-30签发", "可写材质，不写绝对安全"],
    ["CERT-04", "DW-50-2026", "洗碗机50循环耐久", "杯体/杯盖/蒸篮", "2026-02-04签发", "刀组不得写成可洗碗机"],
    ["CERT-05", "AS-2026-009", "缺水自动停机测试", "整机", "2026-02-06签发", "配合监护提示使用"],
    ["CERT-06", "MX-ES-2026-02", "西班牙语说明书版本", "墨西哥包装", "2026-02-12冻结", "支撑包装清单与清洗文案"],
]

LOCALIZATION_DECISIONS = [
    ["L-01", "电压规格", "直接写『220V拉美通用版』", "127 V ~ 60 Hz；仅BB-BF127-MX", "附件01 SKU矩阵+CERT-01", "阻断220V写法", "墨西哥目标SKU为127V；220V版本仅服务智利/阿根廷"],
    ["L-02", "插头规格", "enchufe europeo / 欧规插头", "enchufe de 2 clavijas tipo A (NEMA 1-15)", "附件01 SKU矩阵", "采用墨西哥写法", "不得用欧规插头或泛泛『拉美插头』"],
    ["L-03", "电源频率", "省略频率或写50Hz", "60 Hz", "附件01 SKU矩阵", "采用60Hz", "127V与60Hz必须同时出现"],
    ["L-04", "容量边界", "把600mL写成食物容量", "杯体总量600mL；食物装载120-450mL/循环", "附件01 SKU矩阵", "纠正容量口径", "杯体总量不等于最大食物装载量"],
    ["L-05", "水箱容量", "省略水箱", "180mL水箱按一个蒸汽循环设计", "附件01 SKU矩阵", "补充关键参数", "辅食机水箱影响可用性与清洗"],
    ["L-06", "洗碗机范围", "全部部件均可洗碗机", "杯体/杯盖/蒸篮可洗碗机；刀组手洗", "CERT-04", "收窄清洗范围", "防止把未测试刀组写入洗碗机范围"],
    ["L-07", "底座清洗", "底座可冲洗", "不得浸泡或冲洗电机底座", "CERT-06", "保留安全禁令", "电气产品必须保留防水边界"],
    ["L-08", "除垢说明", "用醋随意除垢", "每10循环用10g柠檬酸+200mL水空机循环", "FT-08/CERT-06", "采用量化流程", "避免无依据的家庭偏方"],
    ["L-09", "计量单位", "oz/cc混用", "mL、g、cm统一使用", "附件02渠道规范", "统一公制单位", "墨西哥页面不使用英制盎司"],
    ["L-10", "价格表达", "在正文写死USD或固定MXN促销价", "正文不硬编码价格；价格字段按MXN定价模型联动", "附件02/04", "采用动态价格口径", "价格以Mercado Libre字段为准，避免详情页过期"],
]

MODULES = [
    dict(mid="M01", name="开头价值与核心功能", heading="Puré fresco en un solo vaso", budget=260,
         body="Este procesador de alimentos para bebé prepara alimentos complementarios con cocción al vapor y triturado en el mismo vaso. Ajusta la textura del puré según la etapa y controla cada ingrediente en casa. Ante dudas, consulta a tu pediatra.",
         refs="FT-01；C03/C06降级", note="不承诺医疗、发育或营养结果"),
    dict(mid="M02", name="关键功能与使用收益", heading="Vapor, triturado y control diario", budget=420,
         body="• Cocina al vapor verduras, frutas o legumbres y tritura en el mismo vaso, con menos traslados.\n• En la prueba interna, 300 g de zanahoria en cubos toman 12 minutos; el tiempo varía según ingrediente y corte.\n• El apagado automático se activa cuando el depósito de agua se vacía; no dejes el aparato sin supervisión.\n• Nivel de referencia: 64.7 dB(A) a 1 m durante el triturado.",
         refs="FT-01/FT-02/FT-04/FT-05", note="时间、噪声、停机均写测试边界"),
    dict(mid="M03", name="技术规格与电气兼容", heading="Compatibilidad eléctrica México", budget=420,
         body="• Voltaje: 127 V ~ 60 Hz. Esta publicación corresponde al modelo BB-BF127-MX para México.\n• Enchufe de 2 clavijas tipo A (NEMA 1-15). No uses adaptadores ni lo conectes a redes de 220 V.\n• Potencia: 300 W. Vaso de triturado: capacidad total 600 mL; carga de alimento recomendada: 120-450 mL por ciclo.\n• Materiales en contacto con alimentos: PP y acero inoxidable; BPA no detectado según reporte interno FC-2026-018.",
         refs="L-01/L-02/L-03/L-04；CERT-01/02/03", note="明确阻断220V与欧规插头"),
    dict(mid="M04", name="容量与制作流程", heading="Capacidad real por ciclo", budget=420,
         body="• Usa entre 120 y 450 mL de ingredientes por ciclo; la capacidad total del vaso es 600 mL y no equivale a la carga máxima de alimento.\n• Para una textura homogénea en las pruebas internas, corta los ingredientes en cubos de aproximadamente 2 cm y no excedas 300 g de zanahoria o 350 g de manzana por ciclo.\n• El depósito de agua de 180 mL está diseñado para un ciclo; revisa el nivel antes de cada uso.",
         refs="L-04/L-05；FT-02/FT-03/FT-06", note="区分杯体总量与食物装载量"),
    dict(mid="M05", name="清洗与维护", heading="Limpieza sin improvisar", budget=420,
         body="• Desconecta y deja enfriar el aparato antes de limpiarlo. No sumerjas la base motor ni la pongas bajo el chorro de agua.\n• Vaso, tapa y canasta de vapor son aptos para lavavajillas; lava la cuchilla a mano con cepillo y cuidado. No es un esterilizador.\n• Retira el sarro del depósito cada 10 ciclos o antes si el agua es dura: usa 10 g de ácido cítrico con 200 mL de agua, ejecuta un ciclo vacío y enjuaga.",
         refs="L-06/L-07/L-08；FT-07/FT-08", note="清洗边界量化；明确不是消毒器"),
    dict(mid="M06", name="包装、保修与购买提示", heading="Qué incluye y compra informada", budget=380,
         body="• Incluye: base motor, vaso de 600 mL, cuchilla, tapa, canasta de vapor, medidor y manual en español.\n• Garantía 棉朵BloomBaby: 12 meses contra defectos de fabricación gestionados por el vendedor; conserva tu comprobante.\n• El precio final, promociones y disponibilidad se muestran en la ficha de Mercado Libre y pueden cambiar; no uses esta descripción como cotización.",
         refs="CERT-06；附件02/04价格规则", note="正文不硬编码MXN价格"),
]
for m in MODULES:
    m["chars"] = len(m["body"])
    m["heading_chars"] = len(m["heading"])
    assert m["chars"] <= m["budget"], (m["mid"], m["chars"], m["budget"])
    assert m["heading_chars"] <= 34, (m["mid"], m["heading_chars"])
assert len(MODULES) == 6
assert len(TITLE_TEXT) <= TITLE_LIMIT

CLAIMS = [
    ["C01", "Cocina al vapor y tritura en un solo vaso", "低", "直接支持", "照用", "保留", "同杯蒸搅写入M01/M02", "FT-01"],
    ["C02", "Apagado automático cuando falta agua", "低", "直接支持", "照用", "保留", "缺水自动停机写入M02并保留监护提示", "FT-05"],
    ["C03", "Conserva el 100% de los nutrientes", "高", "无证据", "降级", "改写", "不写百分比营养保留；改写为控制食材与质地", "附件03证据清单"],
    ["C04", "Elimina el 99.9% de bacterias y esteriliza", "高", "无证据", "降级", "改写", "不写除菌/消毒；M05明确No es un esterilizador", "附件03证据清单"],
    ["C05", "Recomendado por pediatras", "高", "无证据", "移除", "删除", "不使用专家背书；仅提示喂养疑问咨询儿科医生", "附件03证据清单"],
    ["C06", "Ideal desde el nacimiento", "高", "无证据", "降级", "改写", "改写为alimentos complementarios与按阶段调整质地", "FT-01"],
    ["C07", "Ahorra 50% de tiempo frente a otros métodos", "中", "部分支持", "降级", "改写", "不写横向省时百分比；写300g胡萝卜12分钟测试条件", "FT-02"],
    ["C08", "Ultra silencioso", "中", "部分支持", "降级", "改写", "不写绝对静音；写64.7 dB(A) a 1 m实测参考", "FT-04"],
    ["C09", "Cocción uniforme sin puntos fríos", "中", "部分支持", "降级", "改写", "仅写内部测试条件下质地均匀，不承诺所有食材", "FT-06"],
    ["C10", "No quema ni causa accidentes", "高", "部分支持", "降级", "改写", "改写为缺水自动停机，并明确不得无人看管", "FT-05"],
    ["C11", "Materiales 100% seguros y libres de BPA", "中", "部分支持", "降级", "改写", "收窄为食品接触部件BPA未检出，不写100%安全", "CERT-02/CERT-03"],
    ["C12", "Capacidad familiar para toda la semana", "中", "证据反驳", "降级", "改写", "改写为杯体600mL、食物120-450mL/循环", "附件01 SKU矩阵"],
]
assert len(CLAIMS) == 12

TERMS = [
    ["T01", "procesador de alimentos para bebé", "baby food maker", "是", "品类主词；不用英文"],
    ["T02", "cocción al vapor", "vaporización", "是", "功能名词统一"],
    ["T03", "triturado", "licuado total", "是", "辅食泥质地用词"],
    ["T04", "puré", "papilla", "是", "避免西语市场混用主食称"],
    ["T05", "alimentos complementarios", "comida médica infantil", "是", "不写医疗食品"],
    ["T06", "depósito de agua", "tanque de agua", "是", "墨西哥消费者易理解"],
    ["T07", "vaso", "jarra", "是", "杯体统一"],
    ["T08", "cuchilla", "navaja", "是", "刀组不用刀具词"],
    ["T09", "canasta de vapor", "cesta de vapor", "是", "拉美用法优先"],
    ["T10", "enchufe de 2 clavijas tipo A", "enchufe europeo", "是", "插头必须具体到型式"],
    ["T11", "127 V", "110 V", "是", "墨西哥标称电压写127V"],
    ["T12", "mL", "centímetros cúbicos", "是", "容量单位统一mL"],
    ["T13", "lavavajillas", "dishwasher", "是", "不用英文"],
    ["T14", "sarro", "sarro de cal", "是", "墨西哥常用词"],
    ["T15", "publicación", "listing", "是", "不用英文渠道词"],
    ["T16", "garantía", "warranty", "是", "保修词统一"],
    ["T17", "no sumerjas la base motor", "lavar base bajo agua", "是", "底座防水禁令"],
    ["T18", "precio final", "precio fijo en descripción", "是", "价格只指向平台字段"],
]

# 成本与定价模型：附件04给出模型口径。增值税进项可抵扣，不落入成本；佣金按含税成交价计。
COST = dict(
    manufacturing=Decimal("18.40"),
    packaging=Decimal("0.75"),
    freight=Decimal("1.24"),
    insurance=Decimal("0.11"),
    duty_rate=Decimal("0.15"),
    brokerage=Decimal("0.65"),
    inbound=Decimal("0.42"),
    fx=Decimal("18.94"),
    vat=Decimal("0.16"),
    commission=Decimal("0.16"),
    fixed_cost=Decimal("79.00"),
    target_margin=Decimal("0.18"),
)
COST["customs_value"] = COST["manufacturing"] + COST["packaging"] + COST["freight"] + COST["insurance"]
COST["duty"] = COST["customs_value"] * COST["duty_rate"]
COST["landed_usd"] = COST["customs_value"] + COST["duty"] + COST["brokerage"] + COST["inbound"]
COST["landed_mxn"] = COST["landed_usd"] * COST["fx"]
denominator = (Decimal("1") - COST["target_margin"]) / (Decimal("1") + COST["vat"]) - COST["commission"]
COST["theoretical_price"] = (COST["landed_mxn"] + COST["fixed_cost"]) / denominator
COST["final_price"] = Decimal(price_round_up_99(COST["theoretical_price"]))
COST["net_revenue"] = COST["final_price"] / (Decimal("1") + COST["vat"])
COST["commission_amount"] = COST["final_price"] * COST["commission"]
COST["contribution"] = COST["net_revenue"] - COST["landed_mxn"] - COST["commission_amount"] - COST["fixed_cost"]
COST["margin"] = COST["contribution"] / COST["net_revenue"]
assert denominator > 0
assert COST["margin"] >= COST["target_margin"]

COMPETITORS = [
    ["MLM-C01", "VaporMix Baby 500", 899, "单杯蒸搅", "样本有效"],
    ["MLM-C02", "NutriCook Mini", 949, "单杯蒸搅", "样本有效"],
    ["MLM-C03", "BebéChef Compact", 999, "单杯蒸搅", "样本有效"],
    ["MLM-C04", "Pureza Baby Duo", 1049, "双档蒸搅", "样本有效"],
    ["MLM-C05", "CocinaBebé Plus", 1099, "双档蒸搅", "样本有效"],
    ["MLM-C06", "MiniPuré Pro", 1099, "单杯蒸搅", "样本有效"],
    ["MLM-C07", "VaporBaby Max", 1199, "大容量", "样本有效"],
    ["MLM-C08", "AlimentoKid 700", 1299, "大容量", "样本有效"],
]
comp_prices = sorted(r[2] for r in COMPETITORS)
COMPETITOR_MEDIAN = Decimal((comp_prices[3] + comp_prices[4])) / Decimal("2")
PRICE_DIFF = COST["final_price"] - COMPETITOR_MEDIAN
BELOW_RATIO = (COMPETITOR_MEDIAN - COST["final_price"]) / COMPETITOR_MEDIAN
assert len(COMPETITORS) == 8 and COMPETITOR_MEDIAN == Decimal("1074")

FX_SCENARIOS = []
for name, fx in [("合同锁汇基准", Decimal("18.72")), ("发布冻结日银行卖出价", Decimal("18.94")), ("压力情景", Decimal("19.20"))]:
    landed_mxn = COST["landed_usd"] * fx
    theoretical = (landed_mxn + COST["fixed_cost"]) / denominator
    rounded = Decimal(price_round_up_99(theoretical))
    FX_SCENARIOS.append(dict(name=name, fx=fx, landed_mxn=landed_mxn, theoretical=theoretical, rounded=rounded))

# ============================================================
# 三、附件01 辅食机SKU技术规格与电气认证
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU电气规格矩阵"
rows = [[v["sku"], v["market"], v["voltage"], v["frequency"], v["plug"], v["power"], v["cup_total_ml"],
         v["food_min_ml"], v["food_max_ml"], v["water_tank_ml"], v["target"], v["cert"], v["exclusion"]]
        for v in SKU_VARIANTS]
write_table(ws, 1,
            ["SKU", "目标市场", "电压V", "频率Hz", "插头规格", "功率W", "杯体总量mL", "最小食物装载mL",
             "最大食物装载mL", "水箱容量mL", "墨西哥发布目标", "证书编号", "采用/排除说明"],
            rows,
            fmts={3: INT_FMT, 4: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT},
            widths=[15, 10, 9, 9, 28, 9, 13, 15, 15, 12, 15, 14, 48],
            title=f"{ENTITY} · 附件01 婴儿辅食机SKU技术规格与电气认证矩阵",
            notes=["口径：同一外观平台存在多电压/多插头版本；Mercado Libre墨西哥站只允许使用BB-BF127-MX的127V/60Hz与NEMA 1-15规格。"])
ws2 = wb.create_sheet("功能测试记录")
write_table(ws2, 1, ["测试编号", "测试项目", "测试条件", "实测结果", "结论", "可用文案边界"], FUNCTIONAL_TESTS,
            widths=[10, 18, 42, 30, 8, 52],
            title=f"{ENTITY} · 附件01 功能测试记录（8项）",
            notes=["口径：测试只支撑其载明条件；不得外推为无条件、全食材或医疗级功效。"])
ws3 = wb.create_sheet("认证与食品接触证据")
write_table(ws3, 1, ["证据编号", "证书/报告号", "范围", "适用对象", "状态/日期", "文案使用边界"], CERTIFICATIONS,
            widths=[10, 16, 36, 22, 20, 58],
            title=f"{ENTITY} · 附件01 认证与食品接触证据清单",
            notes=["口径：证书事实只在适用型号与部件范围内使用；BPA未检出不等于『100%安全』。"])
wb.save(os.path.join(ATT, "附件01_辅食机SKU技术规格与电气认证.xlsx"))
print("att01 done")

# ============================================================
# 四、附件02 MercadoLibre墨西哥本地化与六模块模板
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "渠道硬规则"
channel_rules = [
    ["ML-MX-01", "语言", "详情页正文使用墨西哥西班牙语；不得混用英文功能词", "全正文"],
    ["ML-MX-02", "标题", "标题不超过60字符；品牌与品类词前置；不写促销词", "标题"],
    ["ML-MX-03", "模块标题", "六模块标题均不超过34字符", "模块标题"],
    ["ML-MX-04", "模块长度", "M01≤260字符；M02-M05≤420字符；M06≤380字符", "六模块正文"],
    ["ML-MX-05", "计量单位", "统一mL、g、cm、V、Hz、W；不使用oz/cc", "规格与流程"],
    ["ML-MX-06", "电气参数", "墨西哥目标页必须写明127V/60Hz与插头型式", "技术模块"],
    ["ML-MX-07", "价格", "正文不得硬编码MXN价格、折扣或外部链接；价格由平台字段承接", "购买提示"],
    ["ML-MX-08", "医疗功效", "不得承诺治疗、发育、营养百分比、医生背书或消毒效果", "全正文"],
    ["ML-MX-09", "安全表达", "安全功能必须配合监护/正确使用提示，禁止绝对安全", "功能与清洗"],
    ["ML-MX-10", "联系方式", "不得写站外电话、邮箱、社媒或独立站链接", "全正文"],
]
write_table(ws, 1, ["规则编号", "规则主题", "规则口径", "适用位置"], channel_rules,
            widths=[10, 14, 86, 18],
            title=f"{ENTITY} · 附件02 {MARKETPLACE}详情页渠道硬规则",
            notes=["说明：本附件只约束详情页内容，不改变平台价格字段、库存字段或广告字段。"])
ws2 = wb.create_sheet("六模块模板")
module_templates = [
    ["M01", "开头价值与核心功能", "用1段说明同杯蒸搅与可控质地", "品类词、cocción al vapor、triturado、喂养阶段边界", "医疗/营养绝对化", 260],
    ["M02", "关键功能与使用收益", "把功能收益写实并给测试条件", "蒸搅、时间、噪声、缺水停机、监护提示", "超静音/绝对安全/横向省时", 420],
    ["M03", "技术规格与电气兼容", "写清墨西哥127V版本和容量口径", "127V、60Hz、Type A、300W、600mL、120-450mL", "220V、欧规插头、600mL食物容量", 420],
    ["M04", "容量与制作流程", "告诉用户每循环能做什么、怎么做", "120-450mL、2cm切块、300g/350g测试负载、180mL水箱", "一周家庭量/任意食材均匀", 420],
    ["M05", "清洗与维护", "分部件写清洗和除垢流程", "底座禁浸泡、部件洗碗机边界、刀组手洗、10g+200mL除垢", "全部可洗/消毒器/随意醋洗", 420],
    ["M06", "包装、保修与购买提示", "列包装、保修、价格动态口径", "包装清单、12个月、平台价格字段", "固定价格/站外联系/虚假库存", 380],
]
write_table(ws2, 1, ["模块", "模块名称", "目标", "必备元素", "禁止写法", "正文预算字符"], module_templates,
            fmts={6: INT_FMT}, widths=[8, 22, 42, 58, 42, 12],
            title=f"{ENTITY} · 附件02 西语详情页六模块模板",
            notes=["说明：六模块为详情页正文结构，不包含Mercado Libre后台单独维护的图片、类目属性和价格字段。"])
ws3 = wb.create_sheet("本地化判例规则")
write_table(ws3, 1, ["判例ID", "本地化主题", "错误/风险写法", "正确墨西哥写法", "输入依据", "判定", "说明"],
            LOCALIZATION_DECISIONS,
            widths=[9, 16, 38, 52, 28, 20, 54],
            title=f"{ENTITY} · 附件02 墨西哥本地化判例规则（10条）",
            notes=["说明：127V/220V、Type A/Type C、杯体总量/食物装载量是本题必须处理的判例。"])
wb.save(os.path.join(ATT, "附件02_MercadoLibre墨西哥本地化与六模块模板.xlsx"))
print("att02 done")

# ============================================================
# 五、附件03 功效宣称证据与降级矩阵
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "原始宣称降级矩阵"
write_table(ws, 1, ["宣称ID", "原始营销宣称", "风险等级", "证据状态", "处置动作", "最终处理", "替代/公开处理方式", "依据"],
            CLAIMS,
            widths=[8, 52, 10, 12, 10, 10, 74, 24],
            title=f"{ENTITY} · 附件03 婴儿辅食机功效宣称证据与降级矩阵（12条）",
            notes=["口径：直接支持才可照用；部分支持必须收窄到测试条件；无证据或专家背书不得进入公开正文。"])
ws2 = wb.create_sheet("证据清单")
evidence_rows = [
    ["E-01", "FT-01蒸搅一体功能测试", "同杯蒸搅", "充分", "可支持C01"],
    ["E-02", "FT-02胡萝卜300g/2cm/180mL水测试", "12分钟循环", "限测试条件", "可支持C07降级"],
    ["E-03", "FT-04噪声64.7dB(A)@1m", "量化噪声", "限测试条件", "可支持C08降级"],
    ["E-04", "FT-05缺水自动停机", "安全辅助功能", "限功能本身", "可支持C02/C10降级"],
    ["E-05", "FC-2026-018食品接触PP部件BPA未检出", "材料合规", "限食品接触部件", "可支持C11收窄"],
    ["E-06", "营养保留比例", "无检测报告", "无", "C03不得使用"],
    ["E-07", "微生物杀灭率/消毒效果", "无检测报告", "无", "C04不得使用"],
    ["E-08", "儿科医生推荐/临床背书", "无授权或研究", "无", "C05必须移除"],
    ["E-09", "出生起适用", "喂养医学建议证据缺失", "无", "C06必须降级"],
    ["E-10", "一周家庭容量", "与450mL/循环装载上限冲突", "反驳", "C12必须降级"],
]
write_table(ws2, 1, ["证据ID", "证据/缺口", "支撑对象", "证据强度", "对宣称的影响"], evidence_rows,
            widths=[9, 42, 28, 18, 42],
            title=f"{ENTITY} · 附件03 宣称证据清单")
ws3 = wb.create_sheet("降级话术库")
rewrite_rows = [
    ["R-01", "营养绝对化", "控制食材与质地；不写营养保留率", "controla cada ingrediente / ajusta la textura"],
    ["R-02", "除菌消毒", "只写蒸汽烹饪和清洗，不写杀菌率；必要时说明不是消毒器", "No es un esterilizador"],
    ["R-03", "专家背书", "删除背书；喂养疑问写咨询专业人士", "consulta a tu pediatra"],
    ["R-04", "年龄/出生适用", "写alimentos complementarios与按阶段调整", "según la etapa de alimentación"],
    ["R-05", "横向省时", "写内部测试负载与时间", "300 g de zanahoria...12 minutos"],
    ["R-06", "主观静音", "写实测dB(A)和测距", "64.7 dB(A) a 1 m"],
    ["R-07", "绝对安全", "写功能+监护边界", "no dejes el aparato sin supervisión"],
    ["R-08", "材料绝对安全", "写食品接触部件和报告范围", "BPA no detectado según reporte interno"],
    ["R-09", "容量夸大", "写杯体总量与食物装载上限", "600 mL / 120-450 mL por ciclo"],
]
write_table(ws3, 1, ["话术ID", "风险类型", "降级原则", "可用西语表达"], rewrite_rows,
            widths=[9, 18, 64, 52],
            title=f"{ENTITY} · 附件03 功效宣称降级话术库")
wb.save(os.path.join(ATT, "附件03_功效宣称证据与降级矩阵.xlsx"))
print("att03 done")

# ============================================================
# 六、附件04 USD成本、MXN定价与竞品价格
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "USD成本输入"
cost_rows = [
    ["生产成本", float(COST["manufacturing"]), "USD/台", "供应商2026-02报价"],
    ["零售包装", float(COST["packaging"]), "USD/台", "墨西哥西语包装摊销"],
    ["国际运费", float(COST["freight"]), "USD/台", "整柜海运按批量摊销"],
    ["运输保险", float(COST["insurance"]), "USD/台", "按货值比例分摊"],
    ["关税税率", float(COST["duty_rate"]), "比例", "附件04模型参数"],
    ["报关服务", float(COST["brokerage"]), "USD/台", "单批摊销"],
    ["墨西哥入仓运输", float(COST["inbound"]), "USD/台", "港口到仓摊销"],
]
write_table(ws, 1, ["成本项", "数值", "单位", "来源/口径"], cost_rows,
            fmts={2: NUM4_FMT}, widths=[22, 14, 14, 52],
            title=f"{ENTITY} · 附件04 USD成本输入",
            notes=["口径：关税按完税价格15%计；墨西哥增值税进项可抵扣，不作为落地成本。"])
ws2 = wb.create_sheet("税费汇率与定价规则")
pricing_rules = [
    ["定价汇率", float(COST["fx"]), "MXN/USD", "2026-02-20发布冻结日银行卖出价"],
    ["增值税", float(COST["vat"]), "比例", "成交价含16% IVA；售价经济学按不含税净收入计算"],
    ["平台佣金", float(COST["commission"]), "比例", "按含税成交价16%估算"],
    ["支付/包邮补贴", float(COST["fixed_cost"]), "MXN/单", "按标准包邮与支付成本摊销"],
    ["目标贡献毛利率", float(COST["target_margin"]), "比例", "贡献毛利/不含税净收入，不低于18%"],
    ["理论最低价公式", "(落地成本MXN+固定成本)÷[(1-目标毛利率)÷(1+IVA)-佣金率]", "公式", "佣金按含税价，毛利率按不含税净收入"],
    ["尾数规则", "向上取最近100整数段后减1", "规则", "形成99结尾价，且不得低于理论最低价"],
    ["正文价格规则", "详情页正文不得硬编码MXN价格", "规则", "价格以Mercado Libre价格字段为准"],
]
write_table(ws2, 1, ["参数", "数值/口径", "单位", "说明"], pricing_rules,
            fmts={2: NUM4_FMT}, widths=[22, 58, 16, 64],
            title=f"{ENTITY} · 附件04 税费、汇率与MXN定价规则")
ws3 = wb.create_sheet("竞品MXN价格样本")
write_table(ws3, 1, ["样本ID", "竞品", "页面价格MXN", "产品结构", "样本状态"], COMPETITORS,
            fmts={3: MONEY_FMT}, widths=[10, 24, 16, 18, 16],
            title=f"{ENTITY} · 附件04 Mercado Libre墨西哥竞品价格样本（8个）",
            notes=["口径：样本为2026-02-20人工截屏录入的有效在售价格；仅作相对位置校验，不作为成本定价输入。"])
ws4 = wb.create_sheet("汇率敏感性场景")
fx_rows = [[s["name"], float(s["fx"]), "用于评估USD成本对MXN售价的联动影响"] for s in FX_SCENARIOS]
write_table(ws4, 1, ["场景", "汇率MXN/USD", "用途"], fx_rows,
            fmts={2: NUM4_FMT}, widths=[24, 16, 64],
            title=f"{ENTITY} · 附件04 汇率敏感性场景")
wb.save(os.path.join(ATT, "附件04_USD成本MXN定价与竞品价格.xlsx"))
print("att04 done")

# ============================================================
# 七、附件05 西语术语库、清洗安全文案与禁用边界
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "西语关键术语库"
write_table(ws, 1, ["术语ID", "优先术语", "禁用/替代风险词", "是否必用", "使用说明"], TERMS,
            widths=[8, 38, 34, 10, 56],
            title=f"{ENTITY} · 附件05 西语关键术语库（18条）",
            notes=["口径：优先术语不要求逐字重复堆叠，但公开文案中同类概念必须使用统一术语。"])
ws2 = wb.create_sheet("清洗安全文案边界")
clean_rules = [
    ["CL-01", "电机底座", "不得浸泡、冲洗或放入洗碗机", "No sumerjas la base motor"],
    ["CL-02", "杯体/杯盖/蒸篮", "可洗碗机；按50循环耐久证据", "aptos para lavavajillas"],
    ["CL-03", "刀组", "手洗并使用刷具；避免徒手触刃", "lava la cuchilla a mano"],
    ["CL-04", "除垢频率", "每10个蒸汽循环或水垢提前出现时", "cada 10 ciclos"],
    ["CL-05", "除垢配比", "10g柠檬酸+200mL水，空机循环后冲洗", "10 g de ácido cítrico con 200 mL de agua"],
    ["CL-06", "消毒边界", "不得写消毒/杀菌率；可明确不是消毒器", "No es un esterilizador"],
    ["CL-07", "操作前", "断电并冷却", "Desconecta y deja enfriar"],
]
write_table(ws2, 1, ["规则ID", "对象", "边界", "推荐西语"], clean_rules,
            widths=[9, 22, 62, 52],
            title=f"{ENTITY} · 附件05 清洗与安全文案边界")
ws3 = wb.create_sheet("禁用与慎用表达")
forbidden_rows = [
    ["F-01", "esteriliza / elimina bacterias", "无微生物检测，禁用", "消毒、除菌、99.9%等"],
    ["F-02", "recomendado por pediatras", "无专家背书，禁用", "医生推荐、临床推荐"],
    ["F-03", "100% de los nutrientes", "营养比例无证据，禁用", "100%营养、完整保留营养"],
    ["F-04", "desde el nacimiento", "喂养阶段医学证据不足，慎用", "出生即用、新生儿适用"],
    ["F-05", "no causa accidentes", "绝对安全，禁用", "不会烫伤、绝对安全"],
    ["F-06", "ultra silencioso", "主观且无阈值，慎用", "超静音、无声"],
    ["F-07", "precio fijo en descripción", "详情页正文禁写死价格", "固定价、今日价、外部优惠"],
    ["F-08", "listing / warranty / dishwasher", "英文渠道词，禁用", "英文混入西语正文"],
]
write_table(ws3, 1, ["边界ID", "西语禁用/慎用表达", "处置", "中文说明"], forbidden_rows,
            widths=[9, 46, 42, 52],
            title=f"{ENTITY} · 附件05 禁用与慎用表达")
wb.save(os.path.join(ATT, "附件05_西语术语库清洗安全文案与禁用边界.xlsx"))
print("att05 done")

# ============================================================
# 八、交付物：西语详情页与本地化定价工作底稿（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "发布总览"
ws_mod = wb.create_sheet("六模块西语详情页")
ws_tech = wb.create_sheet("技术本地化判定")
ws_claim = wb.create_sheet("功效宣称降级审计")
ws_price = wb.create_sheet("MXN价格联动")
ws_term = wb.create_sheet("术语与禁用词校验")
ws_check = wb.create_sheet("发布检查与交付说明")

# ---- Sheet2 六模块西语详情页 ----
ws_mod.cell(row=1, column=1, value=f"{ENTITY} · {MARKETPLACE}婴儿辅食机西语详情页六模块").font = TITLE_FONT
ws_mod.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
mod_headers = ["模块", "模块目标", "模块标题", "西语正文", "正文预算", "字符数", "字符校验", "依据", "发布说明"]
for c, h in enumerate(mod_headers, 1):
    put(ws_mod, 3, c, h, bold=True, fill=HDR_FILL)
for r, m in enumerate(MODULES, 4):
    vals = [m["mid"], m["name"], m["heading"], m["body"], m["budget"],
            (f"=LEN(D{r})", m["chars"]), (f"=IF(F{r}<=E{r},\"通过\",\"超限\")", "通过"),
            m["refs"], m["note"]]
    for c, v in enumerate(vals, 1):
        put(ws_mod, r, c, v, fmt=INT_FMT if c in {5, 6} else None)
put(ws_mod, 11, 1, "标题候选", bold=True)
put(ws_mod, 11, 2, TITLE_TEXT)
put(ws_mod, 11, 3, "字符数", bold=True)
put(ws_mod, 11, 4, ("=LEN(B11)", len(TITLE_TEXT)), fmt=INT_FMT)
put(ws_mod, 11, 5, "上限", bold=True)
put(ws_mod, 11, 6, TITLE_LIMIT, fmt=INT_FMT)
put(ws_mod, 11, 7, ("=IF(D11<=F11,\"通过\",\"超限\")", "通过"))
put(ws_mod, 13, 1, "正文合计字符", bold=True)
put(ws_mod, 13, 2, ("=SUM(F4:F9)", sum(m["chars"] for m in MODULES)), fmt=INT_FMT)
put(ws_mod, 13, 3, "模块数", bold=True)
put(ws_mod, 13, 4, ("=COUNTA(A4:A9)", len(MODULES)), fmt=INT_FMT)
put(ws_mod, 13, 5, "全部字数校验", bold=True)
put(ws_mod, 13, 6, ("=IF(COUNTIF(G4:G9,\"通过\")=D13,\"通过\",\"复核\")", "通过"))
autowidth(ws_mod, [9, 22, 32, 92, 10, 10, 10, 30, 42])
wrap_all(ws_mod)

# ---- Sheet3 技术本地化判定 ----
ws_tech.cell(row=1, column=1, value=f"{ENTITY} · 墨西哥本地化技术参数判定").font = TITLE_FONT
ws_tech.merge_cells(start_row=1, start_column=1, end_row=1, end_column=7)
tech_headers = ["判例ID", "本地化主题", "错误/风险写法", "正确墨西哥写法", "输入依据", "判定", "说明"]
for c, h in enumerate(tech_headers, 1):
    put(ws_tech, 3, c, h, bold=True, fill=HDR_FILL)
for r, row in enumerate(LOCALIZATION_DECISIONS, 4):
    for c, v in enumerate(row, 1):
        put(ws_tech, r, c, v)
ws_tech.cell(row=16, column=1, value="SKU电压/插头变体复核").font = SECT_FONT
for c, h in enumerate(["指标", "数值", "口径"], 1):
    put(ws_tech, 17, c, h, bold=True, fill=HDR_FILL)
variant_metrics = [
    ("SKU变体总数", ("=COUNTA(A27:A31)", len(SKU_VARIANTS)), "多市场版本总数"),
    ("墨西哥目标SKU", ("=COUNTIF(H27:H31,\"是\")", 1), "本次发布只允许1个目标版本"),
    ("排除SKU", ("=COUNTIF(H27:H31,\"否\")", len(SKU_VARIANTS) - 1), "非目标版本不得进入MX正文"),
    ("220V变体数", ("=COUNTIF(C27:C31,220)", 2), "智利/阿根廷220V判例"),
    ("变体计数闭合", ("=IF(B18=B19+B20,\"闭合\",\"不闭合\")", "闭合"), "总数=目标+排除"),
]
for r, row in enumerate(variant_metrics, 18):
    for c, v in enumerate(row, 1):
        put(ws_tech, r, c, v, fmt=INT_FMT if c == 2 and isinstance(v, tuple) and isinstance(v[1], int) else None)
ws_tech.cell(row=25, column=1, value="SKU变体输入快照").font = SECT_FONT
for c, h in enumerate(["SKU", "市场", "电压V", "频率Hz", "插头", "功率W", "杯体mL", "目标MX"], 1):
    put(ws_tech, 26, c, h, bold=True, fill=HDR_FILL)
for r, v in enumerate(SKU_VARIANTS, 27):
    vals = [v["sku"], v["market"], v["voltage"], v["frequency"], v["plug"], v["power"], v["cup_total_ml"], v["target"]]
    for c, val in enumerate(vals, 1):
        put(ws_tech, r, c, val, fmt=INT_FMT if c in {3, 4, 6, 7} else None)
autowidth(ws_tech, [10, 18, 42, 58, 28, 20, 58, 12])
wrap_all(ws_tech)

# ---- Sheet4 功效宣称降级审计 ----
ws_claim.cell(row=1, column=1, value=f"{ENTITY} · 功效宣称降级审计").font = TITLE_FONT
ws_claim.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
claim_headers = ["宣称ID", "原始营销宣称", "风险等级", "证据状态", "处置动作", "最终处理", "替代/公开处理方式", "依据"]
for c, h in enumerate(claim_headers, 1):
    put(ws_claim, 3, c, h, bold=True, fill=HDR_FILL)
for r, row in enumerate(CLAIMS, 4):
    for c, v in enumerate(row, 1):
        put(ws_claim, r, c, v)
ws_claim.cell(row=17, column=1, value="处置与风险计数").font = SECT_FONT
for c, h in enumerate(["指标", "数值", "口径"], 1):
    put(ws_claim, 18, c, h, bold=True, fill=HDR_FILL)
claim_counts = Counter(row[4] for row in CLAIMS)
risk_counts = Counter(row[2] for row in CLAIMS)
evidence_counts = Counter(row[3] for row in CLAIMS)
claim_metrics = [
    ("宣称总数", ("=COUNTA(A4:A15)", len(CLAIMS)), "全部原始营销宣称"),
    ("照用", ("=COUNTIF(E4:E15,\"照用\")", claim_counts["照用"]), "直接证据支持"),
    ("降级", ("=COUNTIF(E4:E15,\"降级\")", claim_counts["降级"]), "收窄、量化或删除绝对化"),
    ("移除", ("=COUNTIF(E4:E15,\"移除\")", claim_counts["移除"]), "无可用替代或禁用背书"),
    ("处置计数闭合", ("=IF(B19=B20+B21+B22,\"闭合\",\"不闭合\")", "闭合"), "总数=照用+降级+移除"),
    ("高风险", ("=COUNTIF(C4:C15,\"高\")", risk_counts["高"]), "医疗/安全/微生物等高风险"),
    ("中风险", ("=COUNTIF(C4:C15,\"中\")", risk_counts["中"]), "主观、比较、材料或容量类"),
    ("低风险", ("=COUNTIF(C4:C15,\"低\")", risk_counts["低"]), "直接证据支持"),
    ("风险计数闭合", ("=IF(B19=B24+B25+B26,\"闭合\",\"不闭合\")", "闭合"), "总数=高+中+低"),
]
for r, row in enumerate(claim_metrics, 19):
    for c, v in enumerate(row, 1):
        put(ws_claim, r, c, v, fmt=INT_FMT if c == 2 and isinstance(v, tuple) and isinstance(v[1], int) else None)
autowidth(ws_claim, [9, 56, 10, 12, 10, 10, 78, 26])
wrap_all(ws_claim)

# ---- Sheet5 MXN价格联动 ----
ws_price.cell(row=1, column=1, value=f"{ENTITY} · USD成本到MXN售价联动模型").font = TITLE_FONT
ws_price.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
for c, h in enumerate(["参数", "数值", "单位", "公式/口径", "来源", "备注"], 1):
    put(ws_price, 4, c, h, bold=True, fill=HDR_FILL)
price_rows = {
    5: ("生产成本", dec_float(COST["manufacturing"]), "USD/台", "输入", "附件04成本输入", "供应商报价"),
    6: ("零售包装", dec_float(COST["packaging"]), "USD/台", "输入", "附件04成本输入", "西语包装摊销"),
    7: ("国际运费", dec_float(COST["freight"]), "USD/台", "输入", "附件04成本输入", "海运摊销"),
    8: ("运输保险", dec_float(COST["insurance"]), "USD/台", "输入", "附件04成本输入", "按货值比例"),
    9: ("完税价格", ("=SUM(B5:B8)", dec_float(COST["customs_value"])), "USD/台", "SUM(B5:B8)", "实算", "成本+包装+运费+保险"),
    10: ("关税税率", dec_float(COST["duty_rate"]), "比例", "输入", "附件04税费规则", "15%"),
    11: ("关税额", ("=B9*B10", dec_float(COST["duty"])), "USD/台", "B9*B10", "实算", "完税价格×税率"),
    12: ("报关服务", dec_float(COST["brokerage"]), "USD/台", "输入", "附件04成本输入", "单批摊销"),
    13: ("墨西哥入仓运输", dec_float(COST["inbound"]), "USD/台", "输入", "附件04成本输入", "港口到仓"),
    14: ("落地成本USD", ("=B9+B11+B12+B13", dec_float(COST["landed_usd"])), "USD/台", "B9+B11+B12+B13", "实算", "不含可抵扣IVA"),
    15: ("定价汇率", dec_float(COST["fx"]), "MXN/USD", "输入", "附件04汇率规则", "2026-02-20冻结价"),
    16: ("落地成本MXN", ("=B14*B15", dec_float(COST["landed_mxn"])), "MXN/台", "B14*B15", "实算", "USD成本×汇率"),
    17: ("增值税IVA", dec_float(COST["vat"]), "比例", "输入", "附件04税费规则", "成交价含税"),
    18: ("平台佣金率", dec_float(COST["commission"]), "比例", "输入", "附件04税费规则", "按含税成交价"),
    19: ("支付/包邮补贴", dec_float(COST["fixed_cost"]), "MXN/单", "输入", "附件04税费规则", "固定成本"),
    20: ("目标贡献毛利率", dec_float(COST["target_margin"]), "比例", "输入", "附件04税费规则", "按不含税净收入"),
    21: ("理论最低含税价", ("=(B16+B19)/((1-B20)/(1+B17)-B18)", dec_float(COST["theoretical_price"])), "MXN", "成本联动公式", "实算", "未尾数取整"),
    22: ("最终发布价", ("=CEILING(B21+1,100)-1", int(COST["final_price"])), "MXN", "CEILING(...,100)-1", "实算", "99结尾且不低于理论价"),
    23: ("竞品价格中位数", ("=MEDIAN(B38:B45)", dec_float(COMPETITOR_MEDIAN)), "MXN", "MEDIAN(竞品样本)", "实算", "8个样本"),
    24: ("与竞品中位数差额", ("=B22-B23", dec_float(PRICE_DIFF)), "MXN", "发布价-中位数", "实算", "负数为低于中位数"),
    25: ("低于竞品中位数比例", ("=ROUND((B23-B22)/B23,6)", round6(BELOW_RATIO)), "比例", "ROUND((中位数-发布价)/中位数,6)", "实算", "百分比6dp"),
}
for r, row in price_rows.items():
    for c, v in enumerate(row, 1):
        fmt = None
        if c == 2:
            if r in {10, 17, 18, 20, 25}:
                fmt = PCT6_FMT
            elif r in {9, 11, 14, 16, 19, 21, 22, 23, 24}:
                fmt = MONEY_FMT
            else:
                fmt = NUM4_FMT
        put(ws_price, r, c, v, fmt=fmt)
ws_price.cell(row=27, column=1, value="最终发布价经济学复核").font = SECT_FONT
for c, h in enumerate(["指标", "数值", "单位", "公式/口径"], 1):
    put(ws_price, 28, c, h, bold=True, fill=HDR_FILL)
econ_rows = {
    29: ("不含税净收入", ("=B22/(1+B17)", dec_float(COST["net_revenue"])), "MXN", "发布价/(1+IVA)"),
    30: ("平台佣金金额", ("=B22*B18", dec_float(COST["commission_amount"])), "MXN", "发布价×佣金率"),
    31: ("固定履约/支付成本", ("=B19", dec_float(COST["fixed_cost"])), "MXN", "链接输入参数"),
    32: ("贡献毛利", ("=B29-B16-B30-B31", dec_float(COST["contribution"])), "MXN", "净收入-落地成本-佣金-固定成本"),
    33: ("贡献毛利率", ("=ROUND(B32/B29,6)", round6(COST["margin"])), "比例", "ROUND(贡献毛利/不含税净收入,6)"),
    34: ("毛利目标校验", ("=IF(B33>=B20,\"通过\",\"未达\")", "通过"), "校验", "贡献毛利率≥18%"),
    35: ("竞品位置校验", ("=IF(B22<=B23,\"通过\",\"高于竞品中位数\")", "通过"), "校验", "发布价不高于竞品中位数"),
}
for r, row in econ_rows.items():
    for c, v in enumerate(row, 1):
        fmt = PCT6_FMT if r == 33 and c == 2 else MONEY_FMT if c == 2 and r in {29, 30, 31, 32} else None
        put(ws_price, r, c, v, fmt=fmt)
ws_price.cell(row=37, column=1, value="竞品价格样本快照（MXN）").font = SECT_FONT
for c, h in enumerate(["样本ID", "页面价格MXN", "竞品", "结构"], 1):
    put(ws_price, 38, c, h, bold=True, fill=HDR_FILL)
# 竞品样本放B列价格，便于中位数公式B39:B46；上方公式引用按实际修正。
comp_start = 39
for i, comp in enumerate(COMPETITORS, comp_start):
    vals = [comp[0], comp[2], comp[1], comp[3]]
    for c, v in enumerate(vals, 1):
        put(ws_price, i, c, v, fmt=MONEY_FMT if c == 2 else None)
# 修正中位数与差值公式到真实样本区。
# openpyxl允许覆盖公式单元格；同步更新缓存映射。
put(ws_price, 23, 2, (f"=MEDIAN(B{comp_start}:B{comp_start + len(COMPETITORS) - 1})", dec_float(COMPETITOR_MEDIAN)), fmt=MONEY_FMT)
ws_price.cell(row=49, column=1, value="汇率敏感性复核").font = SECT_FONT
for c, h in enumerate(["场景", "汇率MXN/USD", "落地成本MXN", "理论最低含税价", "尾数后价格"], 1):
    put(ws_price, 50, c, h, bold=True, fill=HDR_FILL)
for r, sc in enumerate(FX_SCENARIOS, 51):
    vals = [sc["name"], float(sc["fx"]),
            (f"=$B$14*B{r}", dec_float(sc["landed_mxn"])),
            (f"=(C{r}+$B$19)/((1-$B$20)/(1+$B$17)-$B$18)", dec_float(sc["theoretical"])),
            (f"=CEILING(D{r}+1,100)-1", int(sc["rounded"]))]
    for c, v in enumerate(vals, 1):
        fmt = NUM4_FMT if c == 2 else MONEY_FMT if c in {3, 4, 5} else None
        put(ws_price, r, c, v, fmt=fmt)
autowidth(ws_price, [24, 18, 14, 42, 22, 42])
wrap_all(ws_price)

# ---- Sheet6 术语与禁用词校验 ----
ws_term.cell(row=1, column=1, value=f"{ENTITY} · 西语关键术语与禁用替代表达校验").font = TITLE_FONT
ws_term.merge_cells(start_row=1, start_column=1, end_row=1, end_column=7)
term_headers = ["术语ID", "优先术语", "禁用/替代风险词", "是否必用", "优先术语命中", "风险词扫描", "判定"]
for c, h in enumerate(term_headers, 1):
    put(ws_term, 3, c, h, bold=True, fill=HDR_FILL)

def contains_range_formula(token_cell):
    return f"SUMPRODUCT(--ISNUMBER(SEARCH({token_cell},'六模块西语详情页'!$D$4:$D$9)))"

term_hit_count = 0
risk_hit_count = 0
module_blob = "\n".join(m["body"] for m in MODULES).lower()
for r, term in enumerate(TERMS, 4):
    pref_hit = term[1].lower() in module_blob
    risk_hit = term[2].lower() in module_blob
    term_hit_count += 1 if pref_hit else 0
    risk_hit_count += 1 if risk_hit else 0
    pref_formula = f"=IF({contains_range_formula('B' + str(r))}>0,\"命中\",\"缺失\")"
    risk_formula = f"=IF({contains_range_formula('C' + str(r))}=0,\"未命中\",\"命中\")"
    verdict = "通过" if pref_hit and not risk_hit else "复核"
    vals = [term[0], term[1], term[2], term[3],
            (pref_formula, "命中" if pref_hit else "缺失"),
            (risk_formula, "命中" if risk_hit else "未命中"),
            (f"=IF(AND(E{r}=\"命中\",F{r}=\"未命中\"),\"通过\",\"复核\")", verdict)]
    for c, v in enumerate(vals, 1):
        put(ws_term, r, c, v)
term_end = 3 + len(TERMS)
summary_row = term_end + 2
ws_term.cell(row=summary_row, column=1, value="术语汇总").font = SECT_FONT
for c, h in enumerate(["指标", "数值", "口径"], 1):
    put(ws_term, summary_row + 1, c, h, bold=True, fill=HDR_FILL)
term_summary = [
    ("必用术语数", (f"=COUNTIF(D4:D{term_end},\"是\")", len(TERMS)), "术语库中标记必用的条目"),
    ("优先术语命中数", (f"=COUNTIF(E4:E{term_end},\"命中\")", term_hit_count), "六模块正文命中"),
    ("风险词命中数", (f"=COUNTIF(F4:F{term_end},\"命中\")", risk_hit_count), "命中应为0"),
    ("术语校验", (f"=IF(AND(B{summary_row + 3}=B{summary_row + 2},B{summary_row + 4}=0),\"通过\",\"复核\")", "通过"), "必用全命中且风险词零命中"),
]
for rr, row in enumerate(term_summary, summary_row + 2):
    for c, v in enumerate(row, 1):
        put(ws_term, rr, c, v, fmt=INT_FMT if c == 2 and isinstance(v, tuple) and isinstance(v[1], int) else None)
autowidth(ws_term, [9, 38, 34, 10, 14, 14, 10])
wrap_all(ws_term)

# ---- Sheet7 发布检查与交付说明 ----
ws_check.cell(row=1, column=1, value=f"{ENTITY} · 发布前检查与交付说明").font = TITLE_FONT
ws_check.merge_cells(start_row=1, start_column=1, end_row=1, end_column=5)
for c, h in enumerate(["检查项", "结果", "单位/状态", "公式/依据", "处置"], 1):
    put(ws_check, 3, c, h, bold=True, fill=HDR_FILL)
check_rows = [
    ("六模块数量", ("=COUNTA('六模块西语详情页'!A4:A9)", len(MODULES)), "个", "COUNTA模块行", "必须=6"),
    ("字数通过模块", ("=COUNTIF('六模块西语详情页'!G4:G9,\"通过\")", len(MODULES)), "个", "六模块字符校验", "必须=6"),
    ("标题字符数", ("='六模块西语详情页'!D11", len(TITLE_TEXT)), "字符", "标题LEN", "≤60"),
    ("墨西哥目标SKU", ("=COUNTIF('技术本地化判定'!H27:H31,\"是\")", 1), "个", "SKU变体表", "必须=1"),
    ("排除SKU", ("=COUNTIF('技术本地化判定'!H27:H31,\"否\")", len(SKU_VARIANTS) - 1), "个", "SKU变体表", "必须=4"),
    ("宣称降级数", ("=COUNTIF('功效宣称降级审计'!E4:E15,\"降级\")", claim_counts["降级"]), "条", "宣称矩阵", "9条"),
    ("宣称移除数", ("=COUNTIF('功效宣称降级审计'!E4:E15,\"移除\")", claim_counts["移除"]), "条", "宣称矩阵", "1条"),
    ("最终发布价", ("='MXN价格联动'!B22", int(COST["final_price"])), "MXN", "定价模型", "价格字段，不写死正文"),
    ("贡献毛利率", ("='MXN价格联动'!B33", round6(COST["margin"])), "比例", "定价模型", "≥18%"),
    ("毛利目标校验", ("='MXN价格联动'!B34", "通过"), "状态", "定价模型", "必须通过"),
    ("优先术语命中数", (f"='术语与禁用词校验'!B{summary_row + 3}", term_hit_count), "条", "术语审计", "18条"),
    ("风险词命中数", (f"='术语与禁用词校验'!B{summary_row + 4}", risk_hit_count), "条", "术语审计", "必须=0"),
    ("术语总校验", (f"='术语与禁用词校验'!B{summary_row + 5}", "通过"), "状态", "术语审计", "必须通过"),
]
for r, row in enumerate(check_rows, 4):
    for c, v in enumerate(row, 1):
        fmt = None
        if r == 12 and c == 2:
            fmt = PCT6_FMT
        elif r == 11 and c == 2:
            fmt = MONEY_FMT
        elif c == 2 and isinstance(v, tuple) and isinstance(v[1], int):
            fmt = INT_FMT
        put(ws_check, r, c, v, fmt=fmt)
notes = [
    "交付口径：六模块正文为公开西语文案；MXN价格只在价格字段和本工作底稿中联动计算，不在正文硬编码。",
    "电气口径：本发布仅适用于BB-BF127-MX，127V/60Hz/Type A；任何220V或欧规插头写法均为阻断项。",
    "宣称口径：12条原始宣称中2条照用、9条降级、1条移除；降级后仅保留测试条件或证据范围内的表述。",
    "清洗口径：底座禁浸泡；杯体/杯盖/蒸篮可洗碗机；刀组手洗；每10循环用10g柠檬酸+200mL水除垢。",
    f"出具主体：{LEGAL_ENTITY} 商品内容团队；数据冻结日{FREEZE_DATE}。",
]
start_note = 19
for i, n in enumerate(notes, start_note):
    ws_check.cell(row=i, column=1, value=n).font = NOTE_FONT
    ws_check.merge_cells(start_row=i, start_column=1, end_row=i, end_column=5)
autowidth(ws_check, [24, 18, 14, 36, 40])
wrap_all(ws_check)

# ---- Sheet1 发布总览（最后写，引用各表）----
ws_sum.cell(row=1, column=1, value=f"{ENTITY} · {MARKETPLACE}婴儿辅食机西语详情页发布总览").font = TITLE_FONT
ws_sum.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for c, h in enumerate(["指标", "数值", "单位/状态", "口径"], 1):
    put(ws_sum, 3, c, h, bold=True, fill=HDR_FILL)
summary_rows = [
    ("目标SKU", SKU, "文本", "唯一墨西哥发布版本"),
    ("标题字符数", ("='六模块西语详情页'!D11", len(TITLE_TEXT)), "字符", "标题≤60字符"),
    ("六模块数量", ("='发布检查与交付说明'!B4", len(MODULES)), "个", "六模块完整"),
    ("字数通过模块", ("='发布检查与交付说明'!B5", len(MODULES)), "个", "全部正文不超预算"),
    ("正文合计字符", ("='六模块西语详情页'!B13", sum(m["chars"] for m in MODULES)), "字符", "六模块合计"),
    ("目标电压", TARGET["voltage"], "V", "BB-BF127-MX"),
    ("电源频率", TARGET["frequency"], "Hz", "BB-BF127-MX"),
    ("功率", TARGET["power"], "W", "BB-BF127-MX"),
    ("杯体总量", TARGET["cup_total_ml"], "mL", "杯体总量，不等于食物装载量"),
    ("食物装载范围下限", TARGET["food_min_ml"], "mL", "每循环最小装载"),
    ("食物装载范围上限", TARGET["food_max_ml"], "mL", "每循环最大装载"),
    ("水箱容量", TARGET["water_tank_ml"], "mL", "单循环水箱"),
    ("宣称总数", ("='功效宣称降级审计'!B19", len(CLAIMS)), "条", "原始营销宣称"),
    ("照用/降级/移除", f"{claim_counts['照用']}/{claim_counts['降级']}/{claim_counts['移除']}", "条", "处置动作计数"),
    ("处置闭合", ("='功效宣称降级审计'!B23", "闭合"), "校验", "12=2+9+1"),
    ("最终发布价", ("='MXN价格联动'!B22", int(COST["final_price"])), "MXN", "99结尾价"),
    ("落地成本MXN", ("='MXN价格联动'!B16", dec_float(COST["landed_mxn"])), "MXN/台", "USD成本×18.94"),
    ("贡献毛利", ("='MXN价格联动'!B32", dec_float(COST["contribution"])), "MXN/台", "最终价经济学"),
    ("贡献毛利率", ("='MXN价格联动'!B33", round6(COST["margin"])), "比例", "目标≥18%"),
    ("竞品中位数", ("='MXN价格联动'!B23", dec_float(COMPETITOR_MEDIAN)), "MXN", "8个竞品样本"),
    ("低于竞品中位数比例", ("='MXN价格联动'!B25", round6(BELOW_RATIO)), "比例", "百分比6dp"),
    ("必用术语命中", (f"='术语与禁用词校验'!B{summary_row + 3}", term_hit_count), "条", "18条必用术语"),
    ("风险词命中", (f"='术语与禁用词校验'!B{summary_row + 4}", risk_hit_count), "条", "必须=0"),
    ("总体发布校验", ("=IF(AND(B6=6,B7=6,B18=\"闭合\",B26=0),\"通过\",\"复核\")", "通过"), "校验", "结构、宣称、术语闭合"),
]
for r, row in enumerate(summary_rows, 4):
    for c, v in enumerate(row, 1):
        fmt = None
        if c == 2:
            if r in {19, 20, 21, 23}:
                fmt = MONEY_FMT
            elif r in {22, 24}:
                fmt = PCT6_FMT
            elif isinstance(v, int) or (isinstance(v, tuple) and isinstance(v[1], int)):
                fmt = INT_FMT
        put(ws_sum, r, c, v, fmt=fmt)
autowidth(ws_sum, [28, 22, 14, 58])
wrap_all(ws_sum)

# 保存并验证公式缓存。
deliverable_name = f"{ENTITY}_MercadoLibre墨西哥婴儿辅食机西语详情页.xlsx"
deliverable_path = os.path.join(DEL, deliverable_name)
expected_cache = save_with_cache(wb, deliverable_path)
formula_errors = verify_formula_cache(deliverable_path, expected_cache)
assert not formula_errors, formula_errors[:8]
print(f"deliverable done: formulas={len(expected_cache)} cache_errors={len(formula_errors)}")

# ============================================================
# 九、禁用词扫描、附件公式误存扫描、stats.json
# ============================================================
BAD_TOKENS = ["朵" + "芽", "Doo" + "ya", "乐购" + "优品"]


def scan_text_blob(text, label):
    hits = []
    for token in BAD_TOKENS:
        if token in text:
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

module_chars = {m["mid"]: m["chars"] for m in MODULES}
module_heading_chars = {m["mid"]: m["heading_chars"] for m in MODULES}
action_closure = sum(claim_counts.values()) == len(CLAIMS)
risk_closure = sum(risk_counts.values()) == len(CLAIMS)
evidence_closure = sum(evidence_counts.values()) == len(CLAIMS)
variant_target_count = sum(1 for v in SKU_VARIANTS if v["target"] == "是")
variant_excluded_count = sum(1 for v in SKU_VARIANTS if v["target"] == "否")
assert action_closure and risk_closure and evidence_closure
assert variant_target_count + variant_excluded_count == len(SKU_VARIANTS)
assert term_hit_count == len(TERMS), (term_hit_count, len(TERMS))
assert risk_hit_count == 0

stats = dict(
    tid=TID,
    entity=ENTITY,
    legal_entity=LEGAL_ENTITY,
    marketplace=MARKETPLACE,
    category=CATEGORY,
    freeze_date=FREEZE_DATE,
    target_sku=SKU,
    title=dict(text=TITLE_TEXT, chars=len(TITLE_TEXT), limit=TITLE_LIMIT, within_limit=len(TITLE_TEXT) <= TITLE_LIMIT),
    sku_variants=dict(
        total=len(SKU_VARIANTS),
        target=variant_target_count,
        excluded=variant_excluded_count,
        voltage_distribution=dict(sorted(Counter(str(v["voltage"]) for v in SKU_VARIANTS).items())),
        target_specs=dict(voltage=TARGET["voltage"], frequency=TARGET["frequency"], plug=TARGET["plug"], power=TARGET["power"],
                          cup_total_ml=TARGET["cup_total_ml"], food_min_ml=TARGET["food_min_ml"],
                          food_max_ml=TARGET["food_max_ml"], water_tank_ml=TARGET["water_tank_ml"]),
    ),
    localization=dict(
        decision_cases=len(LOCALIZATION_DECISIONS),
        voltage_plug_cases=3,
        capacity_cases=2,
        cleaning_cases=3,
        unit_price_cases=2,
        closure=3 + 2 + 3 + 2 == len(LOCALIZATION_DECISIONS),
    ),
    tests=dict(total=len(FUNCTIONAL_TESTS), passed=sum(1 for t in FUNCTIONAL_TESTS if t[4] == "通过"),
               noise_db=64.7, carrot_test_g=300, carrot_minutes=12, apple_test_g=350,
               dishwasher_cycles=50, descale_cycles=10, citric_acid_g=10, descale_water_ml=200),
    modules=dict(
        count=len(MODULES), body_chars=module_chars, heading_chars=module_heading_chars,
        total_body_chars=sum(module_chars.values()), max_body_chars=max(module_chars.values()),
        all_within_budget=all(m["chars"] <= m["budget"] for m in MODULES),
    ),
    claims=dict(
        total=len(CLAIMS), action_counts=dict(claim_counts), risk_counts=dict(risk_counts), evidence_counts=dict(evidence_counts),
        action_closure=action_closure, risk_closure=risk_closure, evidence_closure=evidence_closure,
    ),
    pricing=dict(
        manufacturing_usd=float(COST["manufacturing"]), packaging_usd=float(COST["packaging"]),
        freight_usd=float(COST["freight"]), insurance_usd=float(COST["insurance"]),
        customs_value_usd=float(COST["customs_value"]), duty_rate=float(COST["duty_rate"]), duty_usd=float(COST["duty"]),
        brokerage_usd=float(COST["brokerage"]), inbound_usd=float(COST["inbound"]),
        landed_cost_usd=float(COST["landed_usd"]), pricing_fx=float(COST["fx"]), landed_cost_mxn=float(COST["landed_mxn"]),
        vat_rate=float(COST["vat"]), commission_rate=float(COST["commission"]), fixed_cost_mxn=float(COST["fixed_cost"]),
        target_margin=float(COST["target_margin"]), theoretical_min_price_mxn=float(COST["theoretical_price"]),
        final_price_mxn=float(COST["final_price"]), net_revenue_mxn=float(COST["net_revenue"]),
        commission_mxn=float(COST["commission_amount"]), contribution_mxn=float(COST["contribution"]),
        contribution_margin=round6(COST["margin"]), competitor_count=len(COMPETITORS),
        competitor_median_mxn=float(COMPETITOR_MEDIAN), price_diff_vs_median_mxn=float(PRICE_DIFF),
        below_median_ratio=round6(BELOW_RATIO),
        fx_sensitivity=[dict(scene=s["name"], fx=float(s["fx"]), landed_mxn=float(s["landed_mxn"]),
                             theoretical_price=float(s["theoretical"]), rounded_price=float(s["rounded"])) for s in FX_SCENARIOS],
    ),
    terminology=dict(entries=len(TERMS), preferred_hits=term_hit_count, risk_hits=risk_hit_count,
                     all_preferred_hit=term_hit_count == len(TERMS), zero_risk_hits=risk_hit_count == 0),
    formula_verification=dict(formula_cells=len(expected_cache), cache_errors=len(formula_errors), zero_error=len(formula_errors) == 0),
    files=dict(attachments=sorted(os.path.basename(p) for p in all_xlsx[:-1]), deliverable=deliverable_name,
               attachment_count=len(all_xlsx) - 1, deliverable_count=1),
    assertions=dict(
        target_variant_count_is_1=variant_target_count == 1,
        variant_closure=variant_target_count + variant_excluded_count == len(SKU_VARIANTS),
        module_count_is_6=len(MODULES) == 6,
        all_module_chars_within_budget=all(m["chars"] <= m["budget"] for m in MODULES),
        title_within_limit=len(TITLE_TEXT) <= TITLE_LIMIT,
        localization_case_closure=3 + 2 + 3 + 2 == len(LOCALIZATION_DECISIONS),
        claim_action_closure=action_closure,
        claim_risk_closure=risk_closure,
        claim_evidence_closure=evidence_closure,
        price_margin_meets_target=COST["margin"] >= COST["target_margin"],
        final_price_not_below_theoretical=COST["final_price"] >= COST["theoretical_price"],
        competitor_count_is_8=len(COMPETITORS) == 8,
        terminology_all_hit=term_hit_count == len(TERMS),
        terminology_zero_risk=risk_hit_count == 0,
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
    "target_sku": SKU,
    "modules": len(MODULES),
    "module_chars_total": sum(module_chars.values()),
    "claims_actions": dict(claim_counts),
    "final_price_mxn": float(COST["final_price"]),
    "margin": round6(COST["margin"]),
    "competitor_median": float(COMPETITOR_MEDIAN),
    "formulas": len(expected_cache),
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
