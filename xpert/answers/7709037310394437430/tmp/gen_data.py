#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037310394437430 转化率优化工作流 > 识别页面转化障碍（P1，meta_hit=true）
场景：棉朵BloomBaby独立站黑五前上漏斗专项——首页/分类导航/站内搜索/活动落地页
「发现→浏览→加购」链路，数据窗口 2025-11-10~2025-11-16，报告基准日 2025-11-17。

与同 s3 两题区隔：
- 7705057129632665359：独立站 Shopify 8 页面全漏斗，含商详/购物车/结算；
- 7709037519275314980：移动端结算链路专项；
- 本题：上漏斗发现→浏览→加购专项，不碰商详/购物车/结算；难点是搜索零结果意图
  分类、导航深度归因混杂、分设备判定再合并、黑五窗口弹性测算。

输入：附件01分析口径与基准规则、附件02页面流量漏斗明细、附件03站内搜索日志与商品索引、
附件04分类导航路径与落地结构、附件05性能信号与黑五约束。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。
所有 golden 数字由本脚本数据直接生成；GT 公式写盘后立即回读校验缓存零误差。
"""
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP, getcontext

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

getcontext().prec = 28

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037310394437430"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

HDR_FILL = PatternFill("solid", fgColor="D9E1F2")
SUB_FILL = PatternFill("solid", fgColor="EAF2F8")
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
HDR_FONT = Font(bold=True)
NOTE_FONT = Font(italic=True, size=9, color="595959")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
PCT6 = '0.000000%'
NUM6 = '0.000000'
NUM2 = '0.00'
INT = '#,##0'
D6 = Decimal('0.000001')
D0 = Decimal('1')
FORMULA_CACHE = {}


def q6_ratio(a, b):
    return (Decimal(a) / Decimal(b)).quantize(D6, rounding=ROUND_HALF_UP)


def q6_dec(x):
    return Decimal(x).quantize(D6, rounding=ROUND_HALF_UP)


def dec_float(x):
    return float(x)


def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    """写单元格；(formula, cache) 二元组用于真实公式+OOXML缓存。普通说明文字禁止 '=' 开头。"""
    cell = ws.cell(row=row, column=col)
    if isinstance(val, tuple) and len(val) == 2 and isinstance(val[0], str) and val[0].startswith('='):
        cell.value = val[0]
        cache = val[1]
        if isinstance(cache, Decimal):
            cache = float(cache)
        FORMULA_CACHE[(ws.title, f"{get_column_letter(col)}{row}")] = cache
    else:
        if isinstance(val, str) and val.startswith('='):
            raise ValueError(f'说明文字不得以=开头: {ws.title}!{cell.coordinate}')
        cell.value = val
    cell.border = THIN
    if fmt:
        cell.number_format = fmt
    if bold:
        cell.font = HDR_FONT if fill else Font(bold=True)
    if fill:
        cell.fill = fill
    cell.alignment = Alignment(wrap_text=True, vertical='center', horizontal='right' if fmt else 'left')
    return cell


def table(ws, start_row, headers, rows, fmts=None, widths=None, title=None, notes=None,
          bold_last=False, fill=HDR_FILL):
    # 兼容旧式位置参数 table(..., rows, widths, title)：避免误把列宽list当fmts。
    if isinstance(fmts, list):
        if title is None and isinstance(widths, str):
            title = widths
        widths = fmts
        fmts = None
    r = start_row
    if title:
        ws.cell(row=r, column=1, value=title).font = TITLE_FONT
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(headers))
        r += 2
    header_row = r
    for c, h in enumerate(headers, 1):
        put(ws, r, c, h, bold=True, fill=fill)
    ws.row_dimensions[r].height = 28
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
    wrap_all(ws, min_row=header_row)
    return r + len(rows)


def save_with_cache(wb, path):
    wb.save(path)
    expected = dict(FORMULA_CACHE)
    if not expected:
        return expected
    ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    r_ns = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    ET.register_namespace('', ns)
    with zipfile.ZipFile(path, 'r') as zin:
        files = {n: zin.read(n) for n in zin.namelist()}
    wb_root = ET.fromstring(files['xl/workbook.xml'])
    rels_root = ET.fromstring(files['xl/_rels/workbook.xml.rels'])
    rid_to_target = {}
    for rel in rels_root:
        tgt = rel.attrib['Target'].lstrip('/')
        rid_to_target[rel.attrib['Id']] = tgt if tgt.startswith('xl/') else 'xl/' + tgt
    sheet_to_xml = {}
    for s_el in wb_root.iter(f'{{{ns}}}sheet'):
        sheet_to_xml[s_el.attrib['name']] = rid_to_target[s_el.attrib[f'{{{r_ns}}}id']]
    by_xml = defaultdict(dict)
    for (sname, coord), value in expected.items():
        by_xml[sheet_to_xml[sname]][coord] = value
    for xml_path, cmap in by_xml.items():
        root = ET.fromstring(files[xml_path])
        for c_el in root.iter(f'{{{ns}}}c'):
            ref = c_el.attrib.get('r')
            if ref not in cmap:
                continue
            val = cmap[ref]
            if isinstance(val, str):
                c_el.attrib['t'] = 'str'
            else:
                c_el.attrib.pop('t', None)
            v_el = c_el.find(f'{{{ns}}}v')
            if v_el is None:
                v_el = ET.SubElement(c_el, f'{{{ns}}}v')
            v_el.text = repr(float(val)) if isinstance(val, float) else str(val)
        files[xml_path] = ET.tostring(root, encoding='utf-8', xml_declaration=True)
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as zout:
        for n, content in files.items():
            zout.writestr(n, content)
    FORMULA_CACHE.clear()
    return expected


def verify_formula_caches(path, expected):
    wf = openpyxl.load_workbook(path, data_only=False)
    wv = openpyxl.load_workbook(path, data_only=True)
    mismatches = []
    for (sheet, coord), exp in expected.items():
        if sheet not in wf.sheetnames:
            mismatches.append((sheet, coord, exp, 'missing-sheet'))
            continue
        formula = wf[sheet][coord].value
        got = wv[sheet][coord].value
        if not (isinstance(formula, str) and formula.startswith('=')):
            mismatches.append((sheet, coord, exp, f'not-formula:{formula}'))
        elif got != exp:
            mismatches.append((sheet, coord, exp, got))
    wf.close()
    wv.close()
    if mismatches:
        raise AssertionError('公式缓存回读非零误差: ' + repr(mismatches[:8]))
    return len(expected)


# =====================================================
# 核心原始数据（输入附件只写事实/规则/约束/证据；分类与结论只进入GT）
# =====================================================
START = date(2025, 11, 10)
END = date(2025, 11, 16)
REPORT_DATE = date(2025, 11, 17)
FREEZE_TEXT = '2025-11-24 18:00'
BF_TEXT = '2025-11-28~2025-12-01'
DAYS = [START + timedelta(days=i) for i in range(7)]
DAY_WEIGHTS = [Decimal('0.128'), Decimal('0.132'), Decimal('0.136'), Decimal('0.139'),
               Decimal('0.145'), Decimal('0.155'), Decimal('0.165')]

FUNNEL = [
    dict(device='Mobile', entry='首页', sessions=16000, browse=9600, addcart=1312, bench_browse=Decimal('0.61'), bench_add=Decimal('0.080')),
    dict(device='Mobile', entry='分类导航', sessions=14200, browse=7700, addcart=842, bench_browse=Decimal('0.56'), bench_add=Decimal('0.064')),
    dict(device='Mobile', entry='站内搜索', sessions=3600, browse=1900, addcart=216, bench_browse=Decimal('0.55'), bench_add=Decimal('0.068')),
    dict(device='Mobile', entry='活动落地页', sessions=22800, browse=9250, addcart=968, bench_browse=Decimal('0.48'), bench_add=Decimal('0.060')),
    dict(device='PC', entry='首页', sessions=9800, browse=6500, addcart=760, bench_browse=Decimal('0.66'), bench_add=Decimal('0.076')),
    dict(device='PC', entry='分类导航', sessions=10600, browse=6350, addcart=702, bench_browse=Decimal('0.60'), bench_add=Decimal('0.068')),
    dict(device='PC', entry='站内搜索', sessions=2600, browse=1600, addcart=182, bench_browse=Decimal('0.62'), bench_add=Decimal('0.074')),
    dict(device='PC', entry='活动落地页', sessions=5220, browse=2910, addcart=350, bench_browse=Decimal('0.58'), bench_add=Decimal('0.070')),
]

TEMPLATE_ROWS = [
    dict(device='Mobile', template='LP-BF-hero-v3', sessions=15100, browse=5780, addcart=570,
         paid=Decimal('0.78'), email=Decimal('0.12'), direct=Decimal('0.10')),
    dict(device='Mobile', template='LP-BF-list-v2', sessions=7700, browse=3470, addcart=398,
         paid=Decimal('0.76'), email=Decimal('0.13'), direct=Decimal('0.11')),
]

SEARCH_SUMMARY = {
    'Mobile': dict(search_sessions=9200, searches=12680, zero=2025, reformulated=1378, nonzero_quickadd=540),
    'PC': dict(search_sessions=6100, searches=8120, zero=825, reformulated=476, nonzero_quickadd=406),
}

# query_id, query, mobile_zero, pc_zero, reformulated, post_clicks, post_quickadds, rewrite, GT分类, GT证据
QUERY_ROWS = [
    ('QZ01', 'diper', 150, 70, 110, 78, 12, 'diaper / diapers', '拼写错误', '商品索引含diaper/diapers；改写回到纸尿裤 canonical 词'),
    ('QZ02', 'pacifer', 120, 55, 86, 61, 9, 'pacifier', '拼写错误', '商品索引含pacifier；少一个字母的拼写变体'),
    ('QZ03', 'botle warmer', 95, 40, 64, 44, 7, 'bottle warmer', '拼写错误', '商品索引含bottle warmer；botle为字母缺失'),
    ('QZ04', 'stroler', 80, 30, 52, 34, 5, 'stroller', '拼写错误', '商品索引含stroller；改写高度集中'),
    ('QZ05', 'breastmilk storag bags', 100, 40, 66, 45, 6, 'breast milk storage bags', '拼写错误', '商品索引含breast milk storage bags；storag为拼写残缺'),
    ('QZ06', 'watter wipes', 70, 30, 45, 29, 4, 'water wipes / baby wipes', '拼写错误', '商品索引含wet wipes/baby wipes；watter为近音拼写错误'),
    ('QZ07', 'newborn diapers size 0 hypoallergenic', 130, 50, 74, 38, 4, 'newborn diapers', '长尾需求', '纸尿裤在架且索引含size 0/hypoallergenic属性词'),
    ('QZ08', 'organic baby snacks no added sugar', 120, 45, 68, 34, 4, 'baby snacks', '长尾需求', '辅食零食在架且索引含organic/no added sugar属性词'),
    ('QZ09', 'silicone bib food catcher waterproof', 85, 30, 43, 22, 3, 'silicone bib', '长尾需求', '围兜在架且索引含food catcher/waterproof属性词'),
    ('QZ10', 'portable bottle warmer usb c', 100, 35, 49, 25, 3, 'bottle warmer', '长尾需求', '暖奶器在架且索引含portable/USB-C属性词'),
    ('QZ11', 'fragrance free baby wipes refill pack', 75, 30, 38, 18, 2, 'baby wipes refill', '长尾需求', '湿巾在架且索引含fragrance-free/refill属性词'),
    ('QZ12', 'blackout sleep sack 0.5 tog', 60, 20, 31, 15, 2, 'sleep sack', '长尾需求', '睡袋在架且索引含blackout/0.5 tog属性词'),
    ('QZ13', 'baby crib mattress organic', 80, 40, 41, 17, 1, 'baby bedding', '类目缺失', '商品索引中crib mattress active_skus=0'),
    ('QZ14', 'toddler shoes size 5', 90, 35, 45, 19, 2, 'baby shoes', '类目缺失', '商品索引中toddler shoes active_skus=0'),
    ('QZ15', 'ergonomic baby carrier newborn', 110, 45, 52, 23, 2, 'carrier', '类目缺失', '商品索引中baby carrier active_skus=0'),
    ('QZ16', 'kids sunscreen spf 50', 70, 30, 29, 11, 1, 'sunscreen', '类目缺失', '商品索引中kids sunscreen active_skus=0'),
    ('QZ17', 'baby monitor camera', 60, 30, 23, 8, 0, 'monitor', '类目缺失', '商品索引中baby monitor active_skus=0'),
    ('QZ18', 'baby bathtub foldable', 65, 25, 27, 10, 1, 'bathtub', '类目缺失', '商品索引中baby bathtub active_skus=0'),
    ('QZ19', 'nursing pillow washable cover', 50, 20, 21, 9, 1, 'pillow', '类目缺失', '商品索引中nursing pillow active_skus=0'),
    ('QZ20', 'baby', 110, 50, 32, 9, 1, 'baby clothes / baby toys', '宽泛/噪声', '单词过宽，改写方向分散，不能映射到单一商品需求'),
    ('QZ21', 'black friday deals', 70, 30, 28, 10, 1, 'black friday', '宽泛/噪声', '促销信息需求，不是具体商品检索'),
    ('QZ22', 'free shipping', 50, 20, 18, 5, 0, 'shipping', '宽泛/噪声', '服务政策需求，不是商品检索'),
    ('QZ23', 'coupon code', 40, 15, 12, 3, 0, 'coupon', '宽泛/噪声', '优惠码需求，不是商品检索'),
    ('QZ24', 'test', 25, 5, 2, 0, 0, '-', '宽泛/噪声', '测试样输入，无商品语义'),
    ('QZ25', 'asdf', 20, 5, 1, 0, 0, '-', '宽泛/噪声', '无意义键入，无商品语义'),
]

CATALOG_ROWS = [
    ('diapers', '纸尿裤与拉拉裤', 18, 'newborn,size 0,hypoallergenic,overnight', 'nappies,baby diapers'),
    ('pacifier', '喂养与安抚', 12, 'newborn,orthodontic,silicone', 'binky,soother'),
    ('bottle warmer', '喂养与安抚', 8, 'portable,USB-C,fast warming', 'milk warmer'),
    ('stroller', '外出出行', 6, 'lightweight,travel,compact fold', 'pushchair,baby carriage'),
    ('breast milk storage bags', '喂养与安抚', 9, 'leak proof,pre sterilized', 'milk storage pouch'),
    ('baby wipes', '纸尿裤与拉拉裤', 21, 'fragrance-free,refill,water based', 'wet wipes,water wipes'),
    ('organic baby snacks', '辅食零食', 14, 'organic,no added sugar,6m+', 'baby snacks'),
    ('silicone bib', '喂养与安抚', 7, 'food catcher,waterproof,adjustable', 'feeding bib'),
    ('sleep sack', '睡眠寝居', 8, 'blackout,0.5 tog,wearable blanket', 'sleeping bag'),
    ('crib mattress', '睡眠寝居', 0, '-', '-'),
    ('toddler shoes', '童装服饰', 0, '-', '-'),
    ('baby carrier', '外出出行', 0, '-', '-'),
    ('kids sunscreen', '婴儿洗护', 0, '-', '-'),
    ('baby monitor', '智能用品', 0, '-', '-'),
    ('baby bathtub', '婴儿洗护', 0, '-', '-'),
    ('nursing pillow', '孕产用品', 0, '-', '-'),
]

NAV_ROWS = []
def add_nav(dev, ent, depth, sessions, bounce, browse, quickadd):
    NAV_ROWS.append(dict(device=dev, entry_type=ent, depth=depth, sessions=sessions,
                         bounce=bounce, browse=browse, quickadd=quickadd))

for ent, vals in {
    '首页菜单': [(3200, 900, 2100, 180), (2600, 760, 1700, 150), (700, 220, 430, 35)],
    '搜索后筛选': [(1200, 390, 720, 70), (1800, 590, 1080, 105), (1100, 375, 650, 62)],
    '外部深链': [(500, 260, 210, 12), (900, 470, 380, 25), (3200, 1680, 1320, 88)],
    '活动模块': [(2100, 650, 1300, 90), (1000, 320, 600, 42), (300, 100, 170, 14)],
}.items():
    for depth, x in enumerate(vals, 1):
        add_nav('Mobile', ent, depth, *x)
for ent, vals in {
    '首页菜单': [(2800, 760, 1850, 160), (2400, 650, 1550, 145), (600, 165, 380, 32)],
    '搜索后筛选': [(1000, 280, 650, 65), (1500, 430, 980, 95), (900, 265, 570, 55)],
    '外部深链': [(700, 300, 350, 28), (1100, 470, 560, 43), (2300, 990, 1150, 90)],
    '活动模块': [(1900, 520, 1220, 105), (900, 255, 570, 50), (250, 72, 155, 15)],
}.items():
    for depth, x in enumerate(vals, 1):
        add_nav('PC', ent, depth, *x)
for r in NAV_ROWS:
    assert r['bounce'] + r['browse'] <= r['sessions'] and r['quickadd'] <= r['browse']

NAV_EVENT_ROWS = [
    ('Mobile', '新生儿精选', 4200, 980, 310, 126),
    ('Mobile', '喂养与安抚', 3900, 860, 278, 109),
    ('Mobile', '纸尿裤与拉拉裤', 5200, 1450, 260, 188),
    ('Mobile', '辅食零食', 3600, 950, 164, 142),
    ('Mobile', '外出出行', 2400, 500, 150, 61),
    ('Mobile', '睡眠寝居', 2100, 410, 121, 48),
    ('PC', '新生儿精选', 3600, 910, 190, 132),
    ('PC', '喂养与安抚', 3300, 790, 176, 118),
    ('PC', '纸尿裤与拉拉裤', 4700, 1380, 218, 176),
    ('PC', '辅食零食', 3100, 860, 132, 128),
    ('PC', '外出出行', 2100, 470, 112, 55),
    ('PC', '睡眠寝居', 1900, 390, 92, 45),
]

PERFORMANCE_ROWS = [
    ('Mobile', '首页', '标准首页H2', 2.4, 0.05, 920, 0.68, 0.61, 0.003, None, None),
    ('Mobile', '分类导航', '分类模板C1', 2.6, 0.07, 760, 0.55, 0.54, 0.004, 0.22, None),
    ('Mobile', '站内搜索', '搜索结果S2', 2.5, 0.04, 420, 0.72, 0.58, 0.005, None, 620),
    ('Mobile', '活动落地页', 'LP-BF-hero-v3', 4.8, 0.12, 2860, 0.18, 0.31, 0.011, None, None),
    ('Mobile', '活动落地页', 'LP-BF-list-v2', 2.6, 0.06, 940, 0.64, 0.52, 0.005, None, None),
    ('PC', '首页', '标准首页H2', 1.9, 0.03, 860, 0.78, 0.69, 0.002, None, None),
    ('PC', '分类导航', '分类模板C1', 2.1, 0.04, 720, 0.69, 0.62, 0.002, 0.68, None),
    ('PC', '站内搜索', '搜索结果S2', 2.0, 0.03, 390, 0.81, 0.66, 0.003, None, 480),
    ('PC', '活动落地页', 'LP-BF-hero-v3', 2.3, 0.06, 980, 0.74, 0.63, 0.003, None, None),
]

FORECAST_ROWS = [
    ('活动落地页', 'Mobile', '发现会话', 35600, '黑五4天媒体计划量，未含修复后弹性'),
    ('活动落地页', 'PC', '发现会话', 8200, '黑五4天媒体计划量，未含修复后弹性'),
    ('站内搜索', 'Mobile', '规范化查询', 24600, '按近7日搜索需求乘黑五峰值系数'),
    ('站内搜索', 'PC', '规范化查询', 15800, '按近7日搜索需求乘黑五峰值系数'),
    ('外部深链分类落地', 'Mobile', '路径会话', 8200, '按外部投放/社媒深链计划量'),
    ('外部深链分类落地', 'PC', '路径会话', 4200, '按外部投放/社媒深链计划量'),
    ('首页', 'Mobile', '发现会话', 25000, '背景量，不纳入本次冲刺测算'),
    ('首页', 'PC', '发现会话', 14200, '背景量，不纳入本次冲刺测算'),
]

ELASTICITY_ROWS = [
    ('spellcheck_tolerance', '检索查询容错', Decimal('0.48'), Decimal('0.44'), '零结果量恢复系数', Decimal('0.90'), 3, 4, 1, 3, '近4次站内搜索小流量实验均值'),
    ('attribute_synonym_indexing', '属性与同义词索引', Decimal('0.32'), Decimal('0.30'), '零结果量恢复系数', Decimal('0.80'), 4, 6, 4, 4, '近3次检索索引扩建实验均值'),
    ('media_compression_firstviewport', '活动页性能与首屏', Decimal('0.12'), Decimal('0.03'), '浏览率相对提升', Decimal('0.85'), 4, 8, 0, 3, '近6次落地页性能优化实验均值'),
    ('category_orientation_context', '分类落地定向', Decimal('0.09'), Decimal('0.06'), '浏览率相对提升', Decimal('0.80'), 3, 6, 0, 2, '近5次面包屑/上下文改造实验均值'),
    ('zero_result_assortment_guidance', '零结果替代引导', Decimal('0.10'), Decimal('0.08'), '零结果量恢复系数', Decimal('0.65'), 2, 4, 6, 2, '近2次零结果页引导实验均值'),
    ('information_architecture_labels', '导航标签信息架构', Decimal('0.04'), Decimal('0.03'), '浏览率相对提升', Decimal('0.55'), 6, 16, 4, 6, '历史改标实验方差较大'),
    ('assortment_expansion', '类目供给扩充', Decimal('0.35'), Decimal('0.35'), '零结果量恢复系数', Decimal('0.50'), 2, 6, 24, 30, '采购/上架长周期，不适用于黑五前窗口'),
]

TEAM_CAPACITY = dict(dev_points=14, ux_hours=36, merch_hours=24)

# 汇总与校验
TOTAL_SESSIONS = sum(r['sessions'] for r in FUNNEL)
TOTAL_BROWSE = sum(r['browse'] for r in FUNNEL)
TOTAL_ADD = sum(r['addcart'] for r in FUNNEL)
assert (TOTAL_SESSIONS, TOTAL_BROWSE, TOTAL_ADD) == (84820, 45810, 5332)
assert sum(r['sessions'] for r in TEMPLATE_ROWS) == 22800
assert sum(r['browse'] for r in TEMPLATE_ROWS) == 9250
assert sum(r['addcart'] for r in TEMPLATE_ROWS) == 968
assert sum(q[2] for q in QUERY_ROWS) == SEARCH_SUMMARY['Mobile']['zero']
assert sum(q[3] for q in QUERY_ROWS) == SEARCH_SUMMARY['PC']['zero']
assert sum(q[2] + q[3] for q in QUERY_ROWS) == 2850


def allocate(total, weights):
    raw = [Decimal(total) * w for w in weights]
    base = [int(x) for x in raw]
    rem = total - sum(base)
    order = sorted(range(len(raw)), key=lambda i: raw[i] - int(raw[i]), reverse=True)
    out = base[:]
    for i in order[:rem]:
        out[i] += 1
    assert sum(out) == total
    return out


# =====================================================
# 附件01 分析口径与基准规则
# =====================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '分析口径'
table(ws, 1, ['项目', '口径/约束'], [
    ['项目主体', '棉朵BloomBaby独立站'],
    ['数据窗口', '2025-11-10~2025-11-16（含首尾，站点本地时间）'],
    ['报告基准日', '2025-11-17'],
    ['黑五档期', BF_TEXT],
    ['发布冻结点', FREEZE_TEXT + '；冻结点后仅允许紧急安全修复'],
    ['分析范围', '首页、分类导航、站内搜索、活动落地页构成的上漏斗；不分析商品详情页、购物车、结算链路'],
    ['发现', '进入四类上漏斗页面之一的去重会话，按会话首次上漏斗落地页归口'],
    ['浏览', '列表或内容模块产生有效浏览行为的会话；浏览步分母为发现会话'],
    ['加购', '上漏斗页面quick-add事件归属会话；不等待商详、购物车或结算事件'],
    ['搜索零结果率', '零结果规范化查询次数/全部规范化查询次数；同一查询文本在同一会话内去重'],
    ['导航路径', '分类导航交互路径的去重路径会话；与入口漏斗是不同观察分母，禁止直接拼接'],
    ['数值精度', '百分比计算保留6位小数；最终黑五增量按整数四舍五入，中间量保持小数'],
], [24, 104], '棉朵BloomBaby 上漏斗转化障碍诊断 · 分析口径')

ws = wb.create_sheet('规则CRO-U-01~10')
table(ws, 1, ['规则编号', '规则名称', '规则内容'], [
    ['CRO-U-01', '范围与漏斗定义', '上漏斗=首页/分类导航/站内搜索/活动落地页的发现→浏览→加购。发现按首次上漏斗落地页归口；浏览与加购沿用同一去重会话。商品详情页、购物车、结算不得进入本题结论。'],
    ['CRO-U-02', '统计分母与去重', '入口漏斗以会话为分母；搜索分析以规范化查询次数为分母；导航归因以路径会话为分母。日期按站点本地时间，跨日会话计入会话开始日。'],
    ['CRO-U-03', '断点等级', '入口在设备内流量占比≥5%且浏览率或加购率相对基准下降≥15%判重大断点；相对下降5%~15%判次级断点；流量占比不足5%或样本<1000判非断点，证据链不全时仅作观察。相对下降=(实际/基准)-1。'],
    ['CRO-U-04', '基准使用', '基准只能按同设备×同入口页使用；不得用全站均值替代设备基准。基准来自2025-09-01~10-31滚动窗口，已剔除缺数小时。'],
    ['CRO-U-05', '导航因果校正', '解释导航深度与跳出关系前，必须按设备×入口类型分层，并以该设备全窗口入口类型路径会话占比作为固定权重做标准化。原始深度梯度不能直接作为深度因果证据。'],
    ['CRO-U-06', '搜索意图分类口径', '拼写错误=现有canonical商品词明确且查询为拼写/空格/近音变体；长尾需求=现有在架商品可承接但查询叠加属性/同义表达；类目缺失=对应商品域active_skus=0；宽泛/噪声=服务、促销、测试或过宽输入。四类互斥，优先级按上述顺序判定。'],
    ['CRO-U-07', '障碍三维归因', '每项障碍须归入UX、技术、信号之一或多个主维度。高置信度至少两条相互独立证据；只有单一行为信号时降置信度或列观察项。'],
    ['CRO-U-08', '设备分判再合并', '移动端与PC先分别判定严重度和证据，再按影响量、置信度、可行性合并优先级；不得用合并均值抹平单设备重大断点。'],
    ['CRO-U-09', '优先级状态词表', 'P0=高价值/高置信/黑五前可交付；P1=价值或置信次高但黑五前可交付；P2=有价值但受供给、周期或证据约束，黑五前仅做缓解；观察项=证据不足以进入修复组合。'],
    ['CRO-U-10', '黑五弹性测算', '风险调整增量=预测量×基线转化率×基准弹性×置信系数。浏览类干预基线转化率用受影响范围会话到quick-add（入口页=发现会话，导航=路径会话）；搜索恢复类用非零结果查询quick-add率。只计入与干预机制匹配的意图类别；模块分母不同的组合按模块归属增量算术相加，除非输入另给交互或重叠系数。组合不得超工程/UX/商品内容容量，且须在冻结点前完成。'],
], [12, 18, 112], '棉朵BloomBaby 上漏斗CRO规则（CRO-U-01~10，2025-11-01版）')

ws = wb.create_sheet('漏斗基准')
table(ws, 1, ['设备', '入口页', '基准浏览率', '基准加购率', '基准窗口', '样本量'], [
    [r['device'], r['entry'], float(r['bench_browse']), float(r['bench_add']), '2025-09-01~2025-10-31', 120000 + i * 7300]
    for i, r in enumerate(FUNNEL)
], fmts={3: PCT6, 4: PCT6}, widths=[12, 16, 14, 14, 28, 12], title='上漏斗入口页基准（只允许同设备×同入口页比较）')

ws = wb.create_sheet('通用阈值')
table(ws, 1, ['指标', '阈值', '单位/方向', '用途说明'], [
    ['LCP p75', 2.5, '秒，越低越好', '页面性能基础阈值'],
    ['CLS p75', 0.10, '无量纲，越低越好', '视觉稳定性阈值'],
    ['hero图片体积', 1200, 'KB，越低越好', '移动端首屏媒体预算'],
    ['首屏主CTA可见占比', 0.60, '占比，越高越好', '首屏可行动性测量'],
    ['分类上下文/面包屑可见占比', 0.80, '占比，越高越好', '分类落地定向测量'],
    ['搜索零结果率基准-Mobile', 0.08, '占比，越低越好', '移动端站内搜索基准'],
    ['搜索零结果率基准-PC', 0.075, '占比，越低越好', 'PC站内搜索基准'],
], fmts={3: None}, widths=[28, 12, 24, 58], title='性能/UX/搜索通用阈值')
# 占比类阈值按6位小数百分比显示；LCP/CLS/图片体积保留原单位数值。
for rr in range(7, 11):
    ws.cell(rr, 2).number_format = PCT6

ws = wb.create_sheet('状态词表')
table(ws, 1, ['类别', '状态词', '使用条件', '互斥关系'], [
    ['断点', '重大断点', '满足CRO-U-03流量占比与相对下降≥15%', '与次级断点、非断点互斥'],
    ['断点', '次级断点', '相对下降5%~15%且样本充足', '与重大断点、非断点互斥'],
    ['断点', '非断点', '未达到次级断点、流量占比不足或样本不足', '与重大/次级断点互斥'],
    ['搜索意图', '拼写错误', '现有canonical商品词明确，输入为变体', '四类搜索意图互斥'],
    ['搜索意图', '长尾需求', '现有商品可承接但表达含属性/同义词', '四类搜索意图互斥'],
    ['搜索意图', '类目缺失', '对应商品域active_skus=0', '四类搜索意图互斥'],
    ['搜索意图', '宽泛/噪声', '服务、促销、测试或过宽输入', '四类搜索意图互斥'],
    ['优先级', 'P0', '高价值、高置信、黑五前可交付', 'P0/P1/P2/观察项互斥'],
    ['优先级', 'P1', '价值或置信次高，黑五前可交付', 'P0/P1/P2/观察项互斥'],
    ['优先级', 'P2', '受周期/供给/证据约束，黑五前仅缓解', 'P0/P1/P2/观察项互斥'],
    ['优先级', '观察项', '证据不足以进入修复组合', 'P0/P1/P2/观察项互斥'],
    ['置信度', '高', '至少两条相互独立证据且作用机制清晰', '高/中高/中/低互斥'],
    ['置信度', '中高', '至少两条独立证据，但弹性或归因仍有部分不确定性', '高/中高/中/低互斥'],
    ['置信度', '中', '证据链基本完整，但价值弹性或外部约束不确定较大', '高/中高/中/低互斥'],
    ['置信度', '低', '只有单一行为信号或缺少可控验证证据', '高/中高/中/低互斥'],
    ['可行性', '黑五前可交付', '容量满足且lead time不晚于冻结点', '与部分交付/黑五后互斥'],
    ['可行性', '部分交付/缓解', '完整方案受周期或供给约束，但低风险缓解动作可在冻结点前交付', '与黑五前可交付/黑五后互斥'],
    ['可行性', '黑五后', 'lead time、依赖或证据不足导致冻结点前不能交付', '与黑五前可交付/部分交付互斥'],
], [14, 18, 72, 32], '状态词表与互斥口径')
wb.save(os.path.join(ATT, '附件01_分析口径与基准规则.xlsx'))

# =====================================================
# 附件02 页面流量漏斗明细
# =====================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '入口漏斗日明细'
daily_rows = []
for seg in FUNNEL:
    ss = allocate(seg['sessions'], DAY_WEIGHTS)
    bb = allocate(seg['browse'], DAY_WEIGHTS)
    aa = allocate(seg['addcart'], DAY_WEIGHTS)
    for d, s, b, a in zip(DAYS, ss, bb, aa):
        assert a <= b <= s
        daily_rows.append([d.isoformat(), seg['device'], seg['entry'], s, b, a])
table(ws, 1, ['日期', '设备', '入口页', '发现会话', '浏览会话', 'quick-add会话'], daily_rows,
      fmts={4: INT, 5: INT, 6: INT}, widths=[14, 10, 16, 14, 14, 14],
      title='上漏斗入口流量日明细（2025-11-10~2025-11-16）',
      notes=['说明：计数为去重会话；同一用户跨设备会分别计数。'])

ws = wb.create_sheet('入口漏斗汇总')
table(ws, 1, ['设备', '入口页', '发现会话', '浏览会话', 'quick-add会话'],
      [[r['device'], r['entry'], r['sessions'], r['browse'], r['addcart']] for r in FUNNEL],
      fmts={3: INT, 4: INT, 5: INT}, widths=[12, 16, 14, 14, 16],
      title='入口漏斗汇总（由日明细加总）')

ws = wb.create_sheet('活动模板行为对照')
table(ws, 1, ['设备', '模板', '发现会话', '浏览会话', 'quick-add会话', 'PaidSocial占比', 'Email占比', 'Direct占比'],
      [[r['device'], r['template'], r['sessions'], r['browse'], r['addcart'], float(r['paid']), float(r['email']), float(r['direct'])]
       for r in TEMPLATE_ROWS],
      fmts={3: INT, 4: INT, 5: INT, 6: PCT6, 7: PCT6, 8: PCT6}, widths=[12, 22, 14, 14, 16, 16, 12, 12],
      title='移动端黑五活动模板行为对照（同窗口自然分流）',
      notes=['说明：两模板承接同一黑五活动，商品模块与价格一致、流量来源结构相近，仅模板版式和媒体资源不同；本表为行为计数和来源结构，不含判定结论。'])
wb.save(os.path.join(ATT, '附件02_页面流量漏斗明细.xlsx'))

# =====================================================
# 附件03 站内搜索日志与商品索引
# =====================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '搜索使用汇总'
table(ws, 1, ['设备', '搜索会话', '规范化查询次数', '零结果查询次数', '改写查询次数', '非零结果quick-add次数'],
      [[dev, x['search_sessions'], x['searches'], x['zero'], x['reformulated'], x['nonzero_quickadd']]
       for dev, x in SEARCH_SUMMARY.items()],
      fmts={2: INT, 3: INT, 4: INT, 5: INT, 6: INT}, widths=[10, 12, 18, 18, 16, 22],
      title='站内搜索使用汇总（2025-11-10~2025-11-16）',
      notes=['口径：同一查询文本在同一会话内去重；改写次数为零结果后同会话再次查询次数；非零结果quick-add只归属非零结果查询。'])

ws = wb.create_sheet('零结果查询明细')
table(ws, 1, ['查询ID', '规范化查询', 'Mobile零结果次数', 'PC零结果次数', '改写次数', '改写后点击次数', '改写后quick-add次数', '观察到的同会话改写示例'],
      [[q[0], q[1], q[2], q[3], q[4], q[5], q[6], q[7]] for q in QUERY_ROWS],
      fmts={3: INT, 4: INT, 5: INT, 6: INT, 7: INT}, widths=[10, 42, 16, 14, 12, 16, 20, 34],
      title='零结果查询明细（按规范化查询聚合）',
      notes=['说明：本表为零结果查询事实日志和同会话改写示例，不包含意图分类。'])

ws = wb.create_sheet('商品索引与同义词')
table(ws, 1, ['canonical_term', '所属类目', 'active_skus', '可检索属性词', '已部署同义词'], CATALOG_ROWS,
      fmts={3: INT}, widths=[30, 18, 12, 44, 34],
      title='商品索引覆盖与同义词表快照（相关查询canonical词节选，2025-11-16 23:59）',
      notes=['说明：本表覆盖与本批零结果查询相关的canonical词，不是全量商品索引；active_skus为当前可售SKU数；属性词列表示商品后台已维护的检索相关文本。'])

ws = wb.create_sheet('搜索系统配置')
table(ws, 1, ['配置项', '当前值', '生效时间', '备注'], [
    ['query_normalization', 'lowercase + trim + 多空格合并', '2025-09-28', '查询日志已按此规范化'],
    ['token_match_policy', '所有token须命中标题或已部署同义词', '2025-09-28', '检索召回策略'],
    ['attribute_indexing_scope', '标题关键词与人工同义词表；商品属性字段未纳入召回', '2025-09-28', '索引覆盖范围'],
    ['spell_correction_scope', '仅品牌词表；通用类目词未启用自动纠错', '2025-09-28', '纠错覆盖范围'],
    ['synonym_table_version', '42组同义词，版本2025-09-28', '2025-09-28', '人工维护'],
    ['zero_result_fallback', '展示空结果页和热门分类入口，无自动替换查询', '2025-10-12', '零结果页行为'],
    ['search_latency_p75_ms', 'Mobile 620 / PC 480', '2025-11-10~2025-11-16', '搜索服务监控'],
], [30, 62, 22, 34], '站内搜索系统配置快照')
wb.save(os.path.join(ATT, '附件03_站内搜索日志与商品索引.xlsx'))

# =====================================================
# 附件04 分类导航路径与落地结构
# =====================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '导航路径明细'
table(ws, 1, ['设备', '入口类型', '导航深度', '路径会话', '跳出会话', '有效浏览会话', 'quick-add会话'],
      [[r['device'], r['entry_type'], r['depth'], r['sessions'], r['bounce'], r['browse'], r['quickadd']] for r in NAV_ROWS],
      fmts={4: INT, 5: INT, 6: INT, 7: INT}, widths=[10, 16, 12, 12, 12, 14, 14],
      title='分类导航路径明细（按设备×入口类型×导航深度）',
      notes=['口径：路径会话按一次分类导航交互最深路径归组；跳出会话为无有效浏览且离开上漏斗；本表分母与入口漏斗不同。'])

ws = wb.create_sheet('导航元素事件')
table(ws, 1, ['设备', '导航标签', '曝光次数', '点击次数', '点击后10秒返回次数', '筛选点击次数'],
      [list(r) for r in NAV_EVENT_ROWS], fmts={3: INT, 4: INT, 5: INT, 6: INT},
      widths=[10, 20, 12, 12, 20, 14], title='分类导航标签元素事件（原始计数）')

ws = wb.create_sheet('落地结构快照')
table(ws, 1, ['设备', '入口类型', '模板', '父类目上下文可见占比', '面包屑可见占比', '3层及以上路径占比', '结构事实'],
      [
       ['Mobile', '首页菜单', '分类模板C1', 0.76, 0.71, 0.1077, '移动端菜单默认收起一级分组'],
       ['Mobile', '搜索后筛选', '分类模板C1', 0.69, 0.64, 0.2683, '筛选状态在首屏保留'],
       ['Mobile', '外部深链', '分类模板C1', 0.31, 0.22, 0.6957, '外部投放多指向深层类目'],
       ['Mobile', '活动模块', '分类模板C1', 0.66, 0.59, 0.0882, '活动模块多指向一级/二级类目'],
       ['PC', '首页菜单', '分类模板C1', 0.91, 0.88, 0.1034, 'PC面包屑常驻'],
       ['PC', '搜索后筛选', '分类模板C1', 0.86, 0.82, 0.2647, '筛选状态在左侧栏保留'],
       ['PC', '外部深链', '分类模板C1', 0.57, 0.68, 0.5610, 'PC深链落地页父类目文本位于次要导航行'],
       ['PC', '活动模块', '分类模板C1', 0.83, 0.81, 0.0792, '活动模块多指向一级/二级类目'],
      ], fmts={4: PCT6, 5: PCT6, 6: PCT6}, widths=[10, 16, 16, 22, 18, 18, 46],
      title='分类落地页结构快照（2025-11-16前端埋点测量）')
wb.save(os.path.join(ATT, '附件04_分类导航路径与落地结构.xlsx'))

# =====================================================
# 附件05 性能信号与黑五约束
# =====================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '性能与UX信号'
table(ws, 1, ['设备', '页面', '模板', 'LCP_p75秒', 'CLS_p75', 'hero图片KB', '首屏主CTA可见占比', 'scroll50会话占比', 'JS错误率', '面包屑可见占比', '搜索延迟p75毫秒'],
      [list(r) for r in PERFORMANCE_ROWS],
      fmts={4: NUM2, 5: NUM2, 6: INT, 7: PCT6, 8: PCT6, 9: PCT6, 10: PCT6, 11: INT},
      widths=[10, 16, 20, 12, 10, 14, 20, 16, 12, 18, 18],
      title='页面性能与UX信号测量（p75/窗口期占比）',
      notes=['说明：空值表示该指标不适用于对应页面；测量为2025-11-10~2025-11-16前端真实用户监控。'])

ws = wb.create_sheet('黑五流量预测')
table(ws, 1, ['模块', '设备', '预测单位', '黑五4天预测量', '预测依据'],
      [list(r) for r in FORECAST_ROWS], fmts={4: INT}, widths=[22, 10, 16, 18, 58],
      title='黑五档期流量预测（2025-11-28~2025-12-01）',
      notes=['窗口参数：报告基准日2025-11-17；发布冻结点2025-11-24 18:00；预测为4天总量。'])

ws = wb.create_sheet('修复弹性基准')
table(ws, 1, ['干预类型', '适用证据域', 'Mobile基准弹性', 'PC基准弹性', '弹性方向', '置信系数', '工程点', 'UX小时', '商品/内容小时', 'lead天数', '证据来源'],
      [[r[0], r[1], float(r[2]), float(r[3]), r[4], float(r[5]), r[6], r[7], r[8], r[9], r[10]] for r in ELASTICITY_ROWS],
      fmts={3: NUM6, 4: NUM6, 6: NUM6, 7: INT, 8: INT, 9: INT, 10: INT},
      widths=[30, 24, 16, 14, 22, 12, 10, 10, 16, 10, 46],
      title='修复弹性基准与交付成本（内部历史实验参考）',
      notes=['说明：弹性为相对基线的净增量系数，不预先映射到当前障碍；使用时须乘以置信系数并校验适用类别。'])

ws = wb.create_sheet('团队容量')
table(ws, 1, ['资源/约束', '可用量/时间', '说明'], [
    ['工程点', TEAM_CAPACITY['dev_points'], '2025-11-17至冻结点前可用于上漏斗修复'],
    ['UX小时', TEAM_CAPACITY['ux_hours'], '同一窗口内可用设计/研究小时'],
    ['商品/内容小时', TEAM_CAPACITY['merch_hours'], '同一窗口内可用商品与内容小时'],
    ['发布冻结点', FREEZE_TEXT, '冻结点后仅允许紧急安全修复'],
    ['黑五档期', BF_TEXT, '价值测算只覆盖该4天增量quick-add'],
], widths=[22, 24, 64], title='黑五前团队容量与窗口约束')
wb.save(os.path.join(ATT, '附件05_性能信号与黑五约束.xlsx'))

# =====================================================
# 计算层：供GT公式缓存、stats和文本使用
# =====================================================
def funnel_metrics(r):
    br = q6_ratio(r['browse'], r['sessions'])
    ar = q6_ratio(r['addcart'], r['sessions'])
    ab = q6_ratio(r['addcart'], r['browse'])
    rel_b = q6_dec(br / r['bench_browse'] - 1)
    rel_a = q6_dec(ar / r['bench_add'] - 1)
    dev_total = sum(x['sessions'] for x in FUNNEL if x['device'] == r['device'])
    share = q6_ratio(r['sessions'], dev_total)
    if share < Decimal('0.05') or r['sessions'] < 1000:
        bp = '非断点'
    elif rel_b <= Decimal('-0.15') or rel_a <= Decimal('-0.15'):
        bp = '重大断点'
    elif rel_b <= Decimal('-0.05') or rel_a <= Decimal('-0.05'):
        bp = '次级断点'
    else:
        bp = '非断点'
    return dict(br=br, ar=ar, ab=ab, rel_b=rel_b, rel_a=rel_a, share=share, bp=bp, dev_total=dev_total)

FM = {(r['device'], r['entry']): funnel_metrics(r) for r in FUNNEL}
DEVICE_TOTALS = {}
for dev in ('Mobile', 'PC'):
    rows = [r for r in FUNNEL if r['device'] == dev]
    s = sum(r['sessions'] for r in rows); b = sum(r['browse'] for r in rows); a = sum(r['addcart'] for r in rows)
    DEVICE_TOTALS[dev] = dict(sessions=s, browse=b, addcart=a, br=q6_ratio(b, s), ar=q6_ratio(a, s), ab=q6_ratio(a, b))
OVERALL = dict(sessions=TOTAL_SESSIONS, browse=TOTAL_BROWSE, addcart=TOTAL_ADD,
               br=q6_ratio(TOTAL_BROWSE, TOTAL_SESSIONS), ar=q6_ratio(TOTAL_ADD, TOTAL_SESSIONS),
               ab=q6_ratio(TOTAL_ADD, TOTAL_BROWSE))

INTENT_ORDER = ['拼写错误', '长尾需求', '类目缺失', '宽泛/噪声']
INTENT_COUNTS = {k: sum(q[2] + q[3] for q in QUERY_ROWS if q[8] == k) for k in INTENT_ORDER}
INTENT_DEVICE_COUNTS = {dev: {k: sum((q[2] if dev == 'Mobile' else q[3]) for q in QUERY_ROWS if q[8] == k)
                              for k in INTENT_ORDER} for dev in ('Mobile', 'PC')}
ZERO_TOTAL = sum(INTENT_COUNTS.values())
SEARCH_TOTAL = sum(x['searches'] for x in SEARCH_SUMMARY.values())
assert INTENT_COUNTS == {'拼写错误': 880, '长尾需求': 780, '类目缺失': 750, '宽泛/噪声': 440}

# 导航计算
ENTRY_TYPES = ['首页菜单', '搜索后筛选', '外部深链', '活动模块']
NAV_TOTAL_BY_DEV = {dev: sum(r['sessions'] for r in NAV_ROWS if r['device'] == dev) for dev in ('Mobile', 'PC')}
NAV_ENTRY_SESSIONS = {(dev, ent): sum(r['sessions'] for r in NAV_ROWS if r['device'] == dev and r['entry_type'] == ent)
                      for dev in ('Mobile', 'PC') for ent in ENTRY_TYPES}
NAV_WEIGHTS = {k: Decimal(v) / Decimal(NAV_TOTAL_BY_DEV[k[0]]) for k, v in NAV_ENTRY_SESSIONS.items()}
NAV_STRAT = {(r['device'], r['depth'], r['entry_type']): r for r in NAV_ROWS}
NAV_DEPTH_SUM = {}
NAV_STD = {}
for dev in ('Mobile', 'PC'):
    for depth in (1, 2, 3):
        subset = [r for r in NAV_ROWS if r['device'] == dev and r['depth'] == depth]
        s = sum(r['sessions'] for r in subset); b = sum(r['bounce'] for r in subset)
        ext_s = sum(r['sessions'] for r in subset if r['entry_type'] == '外部深链')
        NAV_DEPTH_SUM[(dev, depth)] = dict(sessions=s, bounce=b, raw=q6_ratio(b, s), ext_share=q6_ratio(ext_s, s))
        std = Decimal('0')
        for ent in ENTRY_TYPES:
            rr = NAV_STRAT[(dev, depth, ent)]
            rate = q6_ratio(rr['bounce'], rr['sessions'])
            std += Decimal(rate) * NAV_WEIGHTS[(dev, ent)]
        NAV_STD[(dev, depth)] = std.quantize(D6, rounding=ROUND_HALF_UP)
NAV_EXT = {}
for dev in ('Mobile', 'PC'):
    ext = [r for r in NAV_ROWS if r['device'] == dev and r['entry_type'] == '外部深链']
    non = [r for r in NAV_ROWS if r['device'] == dev and r['entry_type'] != '外部深链']
    es = sum(r['sessions'] for r in ext); eb = sum(r['bounce'] for r in ext)
    ns = sum(r['sessions'] for r in non); nb = sum(r['bounce'] for r in non)
    NAV_EXT[dev] = dict(ext_sessions=es, ext_bounce=eb, ext_rate=q6_ratio(eb, es),
                        non_rate=q6_ratio(nb, ns), gap=q6_dec(Decimal(q6_ratio(eb, es)) - Decimal(q6_ratio(nb, ns))))

# 黑五价值测算
elasticity = {r[0]: r for r in ELASTICITY_ROWS}
VALUE_ROWS = []
def add_value_row(fix_id, name, dev, denom, numerator, projected_formula, projected_value, elast, conf, note):
    baseline_exact = Decimal(numerator) / Decimal(denom)
    baseline6 = q6_ratio(numerator, denom)
    inc = (Decimal(projected_value) * baseline_exact * Decimal(elast) * Decimal(conf)).quantize(D6, rounding=ROUND_HALF_UP)
    VALUE_ROWS.append(dict(fix_id=fix_id, name=name, device=dev, denom=denom, numerator=numerator,
                           baseline=baseline6, projected_formula=projected_formula,
                           projected=Decimal(projected_value), elasticity=Decimal(elast), confidence=Decimal(conf),
                           increment=inc, note=note))

add_value_row('FIX-CAMP', '移动端活动页首屏修复', 'Mobile', 22800, 968, '35600', Decimal('35600'), '0.12', '0.85',
              'PC端未达同等断点，保守只计Mobile增量')
for dev in ('Mobile', 'PC'):
    ss = SEARCH_SUMMARY[dev]
    nz = ss['searches'] - ss['zero']
    forecast = 24600 if dev == 'Mobile' else 15800
    for intent, fix_id, name in [('拼写错误', 'FIX-TYP', '搜索拼写容错'), ('长尾需求', 'FIX-LONG', '长尾属性/同义索引'), ('类目缺失', 'FIX-GUIDE', '类目缺失零结果引导')]:
        elastic_row = {'FIX-TYP': elasticity['spellcheck_tolerance'], 'FIX-LONG': elasticity['attribute_synonym_indexing'],
                       'FIX-GUIDE': elasticity['zero_result_assortment_guidance']}[fix_id]
        cnt = INTENT_DEVICE_COUNTS[dev][intent]
        projected = Decimal(forecast) * Decimal(cnt) / Decimal(ss['searches'])
        elast = elastic_row[2] if dev == 'Mobile' else elastic_row[3]
        add_value_row(fix_id, name, dev, nz, ss['nonzero_quickadd'], f'{forecast}*{cnt}/{ss["searches"]}',
                      projected, str(elast), str(elastic_row[5]), f'{intent}按当前窗口结构外推')
    ext = [r for r in NAV_ROWS if r['device'] == dev and r['entry_type'] == '外部深链']
    es = sum(r['sessions'] for r in ext); ea = sum(r['quickadd'] for r in ext)
    forecast_ext = Decimal('8200') if dev == 'Mobile' else Decimal('4200')
    erow = elasticity['category_orientation_context']
    add_value_row('FIX-ORIENT', '外部深链定向修复', dev, es, ea, str(forecast_ext), forecast_ext,
                  str(erow[2] if dev == 'Mobile' else erow[3]), str(erow[5]), '外部深链quick-add率作为基线')
# 排序成报告顺序
order = {'FIX-CAMP': 1, 'FIX-TYP': 2, 'FIX-LONG': 3, 'FIX-ORIENT': 4, 'FIX-GUIDE': 5}
VALUE_ROWS.sort(key=lambda x: (order[x['fix_id']], x['device']))
VALUE_SUMMARY = {}
for fid in order:
    rows = [r for r in VALUE_ROWS if r['fix_id'] == fid]
    raw = sum(r['increment'] for r in rows)
    final = int(raw.quantize(D0, rounding=ROUND_HALF_UP))
    VALUE_SUMMARY[fid] = dict(raw=raw, final=final)
FIX_COSTS = {
    'FIX-CAMP': dict(name='移动端活动页首屏修复', dev=4, ux=8, merch=0, lead=3, include='纳入黑五冲刺'),
    'FIX-TYP': dict(name='搜索拼写容错', dev=3, ux=4, merch=1, lead=3, include='纳入黑五冲刺'),
    'FIX-LONG': dict(name='长尾属性/同义索引', dev=4, ux=6, merch=4, lead=4, include='纳入黑五冲刺'),
    'FIX-ORIENT': dict(name='外部深链定向修复', dev=3, ux=6, merch=0, lead=2, include='纳入黑五冲刺'),
    'FIX-GUIDE': dict(name='类目缺失零结果引导', dev=2, ux=4, merch=6, lead=2, include='不纳入：容量让位，黑五后迭代'),
}
PORTFOLIO_IDS = ['FIX-CAMP', 'FIX-TYP', 'FIX-LONG', 'FIX-ORIENT']
PORTFOLIO = dict(
    increment=sum(VALUE_SUMMARY[f]['final'] for f in PORTFOLIO_IDS),
    dev=sum(FIX_COSTS[f]['dev'] for f in PORTFOLIO_IDS),
    ux=sum(FIX_COSTS[f]['ux'] for f in PORTFOLIO_IDS),
    merch=sum(FIX_COSTS[f]['merch'] for f in PORTFOLIO_IDS),
)
assert PORTFOLIO == {'increment': 235, 'dev': 14, 'ux': 24, 'merch': 5}
assert VALUE_SUMMARY['FIX-CAMP']['final'] == 154
assert VALUE_SUMMARY['FIX-TYP']['final'] == 37
assert VALUE_SUMMARY['FIX-LONG']['final'] == 20
assert VALUE_SUMMARY['FIX-ORIENT']['final'] == 24
assert VALUE_SUMMARY['FIX-GUIDE']['final'] == 5

# =====================================================
# 交付物：上漏斗转化障碍诊断报告.xlsx
# =====================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '口径与结论'
table(ws, 1, ['项目', '结论/口径'], [
    ['报告对象', '棉朵BloomBaby独立站上漏斗转化障碍诊断'],
    ['数据窗口/基准日', '2025-11-10~2025-11-16；报告基准日2025-11-17'],
    ['范围', '首页/分类导航/站内搜索/活动落地页的“发现→浏览→加购”；不含商详、购物车、结算'],
    ['总体结果', f'发现{TOTAL_SESSIONS:,}、浏览{TOTAL_BROWSE:,}、quick-add{TOTAL_ADD:,}；浏览率{OVERALL["br"]*100:.6f}%、加购率{OVERALL["ar"]*100:.6f}%'],
    ['第一断点', '移动端活动落地页为唯一重大断点；移动端分类导航与站内搜索为次级断点'],
    ['核心障碍组合', '移动端活动页重hero首屏摩擦、搜索拼写容错不足、长尾属性/同义索引不足、外部深链定向不足、类目缺失信号断层'],
    ['黑五冲刺组合', '前四项修复风险调整增量235次quick-add，工程点14/14、UX 24/36、商品/内容5/24，冻结点前可交付'],
    ['延期项', '类目完整扩品、信息架构重构、宽泛词需求挖掘转入黑五后专项；零结果引导仅保留为低成本备选'],
], [24, 110], '上漏斗转化障碍诊断报告 · 口径与结论')

ws = wb.create_sheet('漏斗分层')
ws.cell(1, 1, '漏斗分层与基准比对（公式含缓存）').font = TITLE_FONT
ws.cell(2, 1, '断点等级按CRO-U-03：设备内流量占比≥5%且相对基准下降≥15%为重大断点；5%~15%为次级断点。').font = NOTE_FONT
headers = ['设备', '入口页', '发现会话', '浏览会话', 'quick-add会话', '浏览率', '加购率', '浏览到加购', '基准浏览率', '基准加购率', '浏览相对差', '加购相对差', '设备内流量占比', '断点等级']
for c, h in enumerate(headers, 1):
    put(ws, 6, c, h, bold=True, fill=HDR_FILL)
for i, r in enumerate(FUNNEL, 7):
    m = FM[(r['device'], r['entry'])]
    vals = [r['device'], r['entry'], r['sessions'], r['browse'], r['addcart'],
            (f'=ROUND(D{i}/C{i},6)', dec_float(m['br'])),
            (f'=ROUND(E{i}/C{i},6)', dec_float(m['ar'])),
            (f'=ROUND(E{i}/D{i},6)', dec_float(m['ab'])),
            float(r['bench_browse']), float(r['bench_add']),
            (f'=ROUND(F{i}/I{i}-1,6)', dec_float(m['rel_b'])),
            (f'=ROUND(G{i}/J{i}-1,6)', dec_float(m['rel_a'])),
            (f'=ROUND(C{i}/SUMIF($A$7:$A$14,A{i},$C$7:$C$14),6)', dec_float(m['share'])),
            ((f'=IF(OR(M{i}<0.05,C{i}<1000),"非断点",IF(OR(K{i}<=-0.15,L{i}<=-0.15),"重大断点",IF(OR(K{i}<=-0.05,L{i}<=-0.05),"次级断点","非断点")))'), m['bp'])]
    fmts = {3: INT, 4: INT, 5: INT, 6: PCT6, 7: PCT6, 8: PCT6, 9: PCT6, 10: PCT6, 11: PCT6, 12: PCT6, 13: PCT6}
    for c, v in enumerate(vals, 1):
        put(ws, i, c, v, fmt=fmts.get(c))
summary_specs = [
    (16, 'Mobile合计', 7, 10, DEVICE_TOTALS['Mobile']),
    (17, 'PC合计', 11, 14, DEVICE_TOTALS['PC']),
    (18, '全站合计', 7, 14, OVERALL),
]
for row, label, r1, r2, data in summary_specs:
    put(ws, row, 1, label, bold=True, fill=SUB_FILL)
    put(ws, row, 2, '—', bold=True, fill=SUB_FILL)
    put(ws, row, 3, (f'=SUM(C{r1}:C{r2})', data['sessions']), fmt=INT, bold=True)
    put(ws, row, 4, (f'=SUM(D{r1}:D{r2})', data['browse']), fmt=INT, bold=True)
    put(ws, row, 5, (f'=SUM(E{r1}:E{r2})', data['addcart']), fmt=INT, bold=True)
    put(ws, row, 6, (f'=ROUND(D{row}/C{row},6)', dec_float(data['br'])), fmt=PCT6, bold=True)
    put(ws, row, 7, (f'=ROUND(E{row}/C{row},6)', dec_float(data['ar'])), fmt=PCT6, bold=True)
    put(ws, row, 8, (f'=ROUND(E{row}/D{row},6)', dec_float(data['ab'])), fmt=PCT6, bold=True)
# 活动模板对照：关键行为率也在GT中用公式固化，避免只在文字中引用。
ws.cell(20, 1, '移动端活动模板对照（同一黑五活动）').font = TITLE_FONT
for c, h in enumerate(['模板', '发现会话', '浏览会话', 'quick-add会话', '浏览率', '加购率', '浏览到加购', 'PaidSocial占比', 'Email占比', 'Direct占比'], 1):
    put(ws, 21, c, h, bold=True, fill=HDR_FILL)
for row, tr in zip((22, 23), TEMPLATE_ROWS):
    put(ws, row, 1, tr['template'])
    put(ws, row, 2, tr['sessions'], fmt=INT)
    put(ws, row, 3, tr['browse'], fmt=INT)
    put(ws, row, 4, tr['addcart'], fmt=INT)
    put(ws, row, 5, (f'=ROUND(C{row}/B{row},6)', dec_float(q6_ratio(tr['browse'], tr['sessions']))), fmt=PCT6)
    put(ws, row, 6, (f'=ROUND(D{row}/B{row},6)', dec_float(q6_ratio(tr['addcart'], tr['sessions']))), fmt=PCT6)
    put(ws, row, 7, (f'=ROUND(D{row}/C{row},6)', dec_float(q6_ratio(tr['addcart'], tr['browse']))), fmt=PCT6)
    put(ws, row, 8, float(tr['paid']), fmt=PCT6)
    put(ws, row, 9, float(tr['email']), fmt=PCT6)
    put(ws, row, 10, float(tr['direct']), fmt=PCT6)
autowidth(ws, [10, 16, 13, 13, 14, 12, 12, 13, 13, 13, 13, 13, 16, 13])
wrap_all(ws, min_row=6)

ws = wb.create_sheet('搜索意图')
ws.cell(1, 1, '站内搜索零结果意图分类（GT结论层；输入附件仅给日志/索引/配置）').font = TITLE_FONT
ws.cell(2, 1, '分类遵循CRO-U-06互斥顺序；宽泛/噪声不进入商品需求修复量。').font = NOTE_FONT
headers = ['查询ID', '规范化查询', 'Mobile零结果', 'PC零结果', '合计零结果', '同会话改写示例', 'GT意图分类', '分类证据', '处置口径']
for c, h in enumerate(headers, 1):
    put(ws, 6, c, h, bold=True, fill=HDR_FILL)
for idx, q in enumerate(QUERY_ROWS, 7):
    treatment = '现有商品可承接' if q[8] in ('拼写错误', '长尾需求') else ('供给约束，不计搜索修复全量' if q[8] == '类目缺失' else '剔除出商品需求')
    vals = [q[0], q[1], q[2], q[3], (f'=C{idx}+D{idx}', q[2] + q[3]), q[7], q[8], q[9], treatment]
    for c, v in enumerate(vals, 1):
        put(ws, idx, c, v, fmt=INT if c in (3, 4, 5) else None)
# 汇总区
ws.cell(33, 1, '意图汇总').font = TITLE_FONT
for c, h in enumerate(['意图分类', '零结果次数', '占全部零结果', '可承接判断', '说明'], 1):
    put(ws, 34, c, h, bold=True, fill=HDR_FILL)
for row, intent in zip(range(35, 39), INTENT_ORDER):
    cnt = INTENT_COUNTS[intent]
    share = q6_ratio(cnt, ZERO_TOTAL)
    put(ws, row, 1, intent)
    put(ws, row, 2, (f'=SUMIF($G$7:$G$31,A{row},$E$7:$E$31)', cnt), fmt=INT)
    put(ws, row, 3, (f'=ROUND(B{row}/$B$39,6)', dec_float(share)), fmt=PCT6)
    put(ws, row, 4, '可检索修复' if intent in ('拼写错误', '长尾需求') else ('黑五前仅缓解' if intent == '类目缺失' else '不计商品需求'))
    put(ws, row, 5, {'拼写错误': '现有canonical词明确，适合容错', '长尾需求': '现有商品属性可承接，适合索引扩建', '类目缺失': 'active_skus=0，受供给约束', '宽泛/噪声': '服务/促销/测试/过宽输入'}[intent])
put(ws, 39, 1, '合计', bold=True, fill=SUB_FILL)
put(ws, 39, 2, ('=SUM(B35:B38)', ZERO_TOTAL), fmt=INT, bold=True)
put(ws, 39, 3, ('=ROUND(B39/B39,6)', 1.0), fmt=PCT6, bold=True)
put(ws, 40, 1, '拼写+长尾可承接', bold=True, fill=SUB_FILL)
put(ws, 40, 2, ('=B35+B36', INTENT_COUNTS['拼写错误'] + INTENT_COUNTS['长尾需求']), fmt=INT, bold=True)
put(ws, 40, 3, ('=ROUND(B40/B39,6)', dec_float(q6_ratio(1660, ZERO_TOTAL))), fmt=PCT6, bold=True)
# 搜索汇总
ws.cell(42, 1, '搜索使用与非零结果quick-add基线').font = TITLE_FONT
for c, h in enumerate(['设备', '规范化查询', '零结果查询', '零结果率', '非零结果查询', '非零结果quick-add', '非零结果quick-add率'], 1):
    put(ws, 43, c, h, bold=True, fill=HDR_FILL)
for row, dev in [(44, 'Mobile'), (45, 'PC')]:
    x = SEARCH_SUMMARY[dev]
    nz = x['searches'] - x['zero']
    put(ws, row, 1, dev)
    put(ws, row, 2, x['searches'], fmt=INT)
    put(ws, row, 3, x['zero'], fmt=INT)
    put(ws, row, 4, (f'=ROUND(C{row}/B{row},6)', dec_float(q6_ratio(x['zero'], x['searches']))), fmt=PCT6)
    put(ws, row, 5, (f'=B{row}-C{row}', nz), fmt=INT)
    put(ws, row, 6, x['nonzero_quickadd'], fmt=INT)
    put(ws, row, 7, (f'=ROUND(F{row}/E{row},6)', dec_float(q6_ratio(x['nonzero_quickadd'], nz))), fmt=PCT6)
put(ws, 46, 1, '合计', bold=True, fill=SUB_FILL)
put(ws, 46, 2, ('=SUM(B44:B45)', SEARCH_TOTAL), fmt=INT, bold=True)
put(ws, 46, 3, ('=SUM(C44:C45)', ZERO_TOTAL), fmt=INT, bold=True)
put(ws, 46, 4, ('=ROUND(C46/B46,6)', dec_float(q6_ratio(ZERO_TOTAL, SEARCH_TOTAL))), fmt=PCT6, bold=True)
put(ws, 46, 5, ('=SUM(E44:E45)', SEARCH_TOTAL - ZERO_TOTAL), fmt=INT, bold=True)
put(ws, 46, 6, ('=SUM(F44:F45)', 946), fmt=INT, bold=True)
put(ws, 46, 7, ('=ROUND(F46/E46,6)', dec_float(q6_ratio(946, SEARCH_TOTAL - ZERO_TOTAL))), fmt=PCT6, bold=True)
autowidth(ws, [10, 46, 14, 13, 13, 30, 16, 52, 30])
wrap_all(ws, min_row=6)

ws = wb.create_sheet('导航归因')
ws.cell(1, 1, '分类导航深度归因：原始梯度、结构标准化与外部深链对照').font = TITLE_FONT
ws.cell(2, 1, '结论：深度本身不是主因；外部深链落地定向不足才是可归因障碍。').font = NOTE_FONT
for c, h in enumerate(['设备', '入口类型', '导航深度', '路径会话', '跳出会话', '有效浏览会话', 'quick-add会话'], 1):
    put(ws, 6, c, h, bold=True, fill=HDR_FILL)
for i, r in enumerate(NAV_ROWS, 7):
    for c, v in enumerate([r['device'], r['entry_type'], r['depth'], r['sessions'], r['bounce'], r['browse'], r['quickadd']], 1):
        put(ws, i, c, v, fmt=INT if c >= 4 else None)
ws.cell(32, 1, '固定结构权重').font = TITLE_FONT
for c, h in enumerate(['设备', '入口类型', '路径会话', '固定权重'], 1):
    put(ws, 33, c, h, bold=True, fill=HDR_FILL)
row = 34
weight_row_map = {}
for dev in ('Mobile', 'PC'):
    for ent in ENTRY_TYPES:
        cnt = NAV_ENTRY_SESSIONS[(dev, ent)]
        weight = NAV_WEIGHTS[(dev, ent)]
        put(ws, row, 1, dev)
        put(ws, row, 2, ent)
        put(ws, row, 3, (f'=SUMIFS($D$7:$D$30,$A$7:$A$30,A{row},$B$7:$B$30,B{row})', cnt), fmt=INT)
        put(ws, row, 4, (f'=C{row}/SUMIFS($D$7:$D$30,$A$7:$A$30,A{row})', float(weight)), fmt=PCT6)
        weight_row_map[(dev, ent)] = row
        row += 1
ws.cell(43, 1, '分设备×深度×入口类型跳出率').font = TITLE_FONT
for c, h in enumerate(['设备', '导航深度', '入口类型', '路径会话', '跳出会话', '跳出率', '固定权重'], 1):
    put(ws, 44, c, h, bold=True, fill=HDR_FILL)
row = 45
detail_row_map = {}
for dev in ('Mobile', 'PC'):
    for depth in (1, 2, 3):
        for ent in ENTRY_TYPES:
            rr = NAV_STRAT[(dev, depth, ent)]
            rate = q6_ratio(rr['bounce'], rr['sessions'])
            weight = NAV_WEIGHTS[(dev, ent)]
            put(ws, row, 1, dev)
            put(ws, row, 2, depth)
            put(ws, row, 3, ent)
            put(ws, row, 4, (f'=SUMIFS($D$7:$D$30,$A$7:$A$30,A{row},$B$7:$B$30,C{row},$C$7:$C$30,B{row})', rr['sessions']), fmt=INT)
            put(ws, row, 5, (f'=SUMIFS($E$7:$E$30,$A$7:$A$30,A{row},$B$7:$B$30,C{row},$C$7:$C$30,B{row})', rr['bounce']), fmt=INT)
            put(ws, row, 6, (f'=ROUND(E{row}/D{row},6)', dec_float(rate)), fmt=PCT6)
            put(ws, row, 7, (f'=SUMIFS($D$34:$D$41,$A$34:$A$41,A{row},$B$34:$B$41,C{row})', float(weight)), fmt=PCT6)
            detail_row_map[(dev, depth, ent)] = row
            row += 1
ws.cell(70, 1, '原始深度梯度 vs 固定结构标准化').font = TITLE_FONT
for c, h in enumerate(['设备', '导航深度', '路径会话', '跳出会话', '原始跳出率', '外部深链占比', '标准化跳出率', '较1层差值'], 1):
    put(ws, 71, c, h, bold=True, fill=HDR_FILL)
summary_rows = []
row = 72
for dev in ('Mobile', 'PC'):
    for depth in (1, 2, 3):
        ds = NAV_DEPTH_SUM[(dev, depth)]
        std = NAV_STD[(dev, depth)]
        anchor = 72 if dev == 'Mobile' else 75
        delta = Decimal('0') if depth == 1 else q6_dec(std - NAV_STD[(dev, 1)])
        put(ws, row, 1, dev)
        put(ws, row, 2, depth)
        put(ws, row, 3, (f'=SUMIFS($D$7:$D$30,$A$7:$A$30,A{row},$C$7:$C$30,B{row})', ds['sessions']), fmt=INT)
        put(ws, row, 4, (f'=SUMIFS($E$7:$E$30,$A$7:$A$30,A{row},$C$7:$C$30,B{row})', ds['bounce']), fmt=INT)
        put(ws, row, 5, (f'=ROUND(D{row}/C{row},6)', dec_float(ds['raw'])), fmt=PCT6)
        ext_s = sum(r['sessions'] for r in NAV_ROWS if r['device'] == dev and r['depth'] == depth and r['entry_type'] == '外部深链')
        put(ws, row, 6, (f'=ROUND(SUMIFS($D$7:$D$30,$A$7:$A$30,A{row},$C$7:$C$30,B{row},$B$7:$B$30,"外部深链")/C{row},6)', dec_float(q6_ratio(ext_s, ds['sessions']))), fmt=PCT6)
        put(ws, row, 7, (f'=ROUND(SUMPRODUCT(($A$45:$A$68=A{row})*($B$45:$B$68=B{row})*$F$45:$F$68*$G$45:$G$68),6)', dec_float(std)), fmt=PCT6)
        put(ws, row, 8, (f'=ROUND(G{row}-$G${anchor},6)', float(delta)), fmt=PCT6)
        summary_rows.append(row)
        row += 1
ws.cell(80, 1, '外部深链 vs 非外部深链').font = TITLE_FONT
for c, h in enumerate(['设备', '外部深链会话', '外部跳出会话', '外部深链跳出率', '非外部深链跳出率', '绝对差'], 1):
    put(ws, 81, c, h, bold=True, fill=HDR_FILL)
for row, dev in [(82, 'Mobile'), (83, 'PC')]:
    x = NAV_EXT[dev]
    put(ws, row, 1, dev)
    put(ws, row, 2, (f'=SUMIFS($D$7:$D$30,$A$7:$A$30,A{row},$B$7:$B$30,"外部深链")', x['ext_sessions']), fmt=INT)
    put(ws, row, 3, (f'=SUMIFS($E$7:$E$30,$A$7:$A$30,A{row},$B$7:$B$30,"外部深链")', x['ext_bounce']), fmt=INT)
    put(ws, row, 4, (f'=ROUND(C{row}/B{row},6)', dec_float(x['ext_rate'])), fmt=PCT6)
    non = [r for r in NAV_ROWS if r['device'] == dev and r['entry_type'] != '外部深链']
    ns = sum(r['sessions'] for r in non); nb = sum(r['bounce'] for r in non)
    put(ws, row, 5, (f'=ROUND(SUMIFS($E$7:$E$30,$A$7:$A$30,A{row},$B$7:$B$30,"<>外部深链")/SUMIFS($D$7:$D$30,$A$7:$A$30,A{row},$B$7:$B$30,"<>外部深链"),6)', dec_float(q6_ratio(nb, ns))), fmt=PCT6)
    put(ws, row, 6, (f'=ROUND(D{row}-E{row},6)', float(x['gap'])), fmt=PCT6)
autowidth(ws, [10, 16, 11, 12, 12, 14, 14, 12])
wrap_all(ws, min_row=6)

ws = wb.create_sheet('障碍清单')
table(ws, 1, ['障碍ID', '障碍名称', '主维度', '移动端证据判断', 'PC证据判断', '合并优先级', '置信度', '黑五前可行性', '核心证据链', '边界/反证', '修复方向'], [
    ['OBS-01', '移动端活动落地页重hero首屏摩擦', '技术+UX', '重大断点', '非断点', 'P0', '高', '黑五前可交付',
     '浏览率40.570200% vs 48.000000%；加购率4.245600% vs 6.000000%；同一活动商品/价格一致且来源结构相近时，v3模板38.278100%/3.774800%低于v2的45.064900%/5.168800%；LCP4.8秒、hero 2860KB、首屏CTA 18.000000%',
     'PC活动页为非断点；不计PC增量', '压缩首屏媒体、首屏主CTA前置、冻结前灰度'],
    ['OBS-02', '搜索拼写容错不足', '技术', '影响更高', '影响次高', 'P0', '高', '黑五前可交付',
     '拼写错误880次；Mobile零结果率15.970000%、PC10.160100%；系统通用类目词未启用自动纠错',
     '只覆盖拼写错误，不承诺类目缺失恢复', '通用词纠错与canonical词映射'],
    ['OBS-03', '长尾属性/同义索引不足', '技术+UX', '影响更高', '影响次高', 'P1', '中高', '黑五前可交付',
     '长尾需求780次；商品属性已维护但未纳入召回；改写后退回更短canonical词',
     '长尾表达开放，弹性置信度低于拼写容错', '属性字段召回与同义词扩建'],
    ['OBS-04', '外部深链分类落地定向不足', 'UX+信号', '影响更高', '影响次高', 'P1', '中高', '黑五前可交付',
     '深度梯度标准化后大幅收窄；Mobile外部深链跳出52.391300% vs 非外部30.750000%，PC42.926800% vs 27.730600%；上下文/面包屑可见不足',
     '不能建议单纯减少导航层级', '深层落地页父类目上下文、面包屑与相关类目锚点'],
    ['OBS-05', '类目缺失造成需求信号断层', '信号', '受供给约束', '受供给约束', 'P2', '中', '部分交付/缓解',
     '类目缺失750次；对应商品域active_skus=0；完整扩品lead 30天超过黑五窗口',
     '不得按搜索技术修复全量回收', '零结果替代引导；黑五后扩品评估'],
    ['OBS-06', '导航标签语义重叠疑似摩擦', '信号+UX', '证据不足', '证据不足', '观察项', '低', '黑五后',
     '新生儿精选/喂养与安抚点击后10秒返回计数偏高，但缺少可控实验和明确混淆归因',
     '单一行为信号，按CRO-U-07不得升级为核心障碍', '黑五后做标签树测试与搜索词映射复盘'],
], widths=[10, 30, 14, 15, 15, 24, 10, 18, 78, 42, 40], title='上漏斗障碍清单（分设备判定后合并）')

ws = wb.create_sheet('价值测算')
ws.cell(1, 1, '黑五窗口修复价值弹性测算（风险调整）').font = TITLE_FONT
ws.cell(2, 1, '公式口径：预测量×基线转化率×基准弹性×置信系数；中间量保留小数，最终增量四舍五入为整数quick-add。').font = NOTE_FONT
headers = ['修复ID', '修复项', '设备', '基线分母', '基线分子', '基线转化率', '黑五预测量', '基准弹性', '置信系数', '风险调整增量', '口径说明']
for c, h in enumerate(headers, 1):
    put(ws, 6, c, h, bold=True, fill=HDR_FILL)
for row, vr in enumerate(VALUE_ROWS, 7):
    if isinstance(vr['projected_formula'], str) and '*' in vr['projected_formula'] and '/' in vr['projected_formula']:
        projected_cell = ('=' + vr['projected_formula'], float(vr['projected']))
    else:
        projected_cell = float(vr['projected'])
    vals = [vr['fix_id'], vr['name'], vr['device'], vr['denom'], vr['numerator'],
            (f'=ROUND(E{row}/D{row},6)', dec_float(vr['baseline'])),
            projected_cell,
            float(vr['elasticity']), float(vr['confidence']),
            (f'=ROUND(G{row}*(E{row}/D{row})*H{row}*I{row},6)', float(vr['increment'])),
            vr['note']]
    fmts = {4: INT, 5: INT, 6: PCT6, 7: NUM6, 8: NUM6, 9: NUM6, 10: NUM6}
    for c, v in enumerate(vals, 1):
        put(ws, row, c, v, fmt=fmts.get(c))
ws.cell(19, 1, '干预汇总与容量决策').font = TITLE_FONT
sum_headers = ['修复ID', '修复项', '分项增量合计', '最终整数增量', '工程点', 'UX小时', '商品/内容小时', 'lead天数', '冻结点可行性', '冲刺决策', '增量/工程点', '说明']
for c, h in enumerate(sum_headers, 1):
    put(ws, 20, c, h, bold=True, fill=HDR_FILL)
for row, fid in zip(range(21, 26), order):
    cost = FIX_COSTS[fid]
    summary = VALUE_SUMMARY[fid]
    feasible = '黑五前可交付'
    note = '价值最高/容量内' if fid in PORTFOLIO_IDS else '价值低且工程容量被前四项占满；黑五后迭代'
    vals = [fid, cost['name'], (f'=SUMIF($A$7:$A$15,A{row},$J$7:$J$15)', float(summary['raw'])),
            (f'=ROUND(C{row},0)', summary['final']), cost['dev'], cost['ux'], cost['merch'], cost['lead'],
            feasible, cost['include'], (f'=ROUND(D{row}/E{row},2)', round(summary['final'] / cost['dev'], 2)), note]
    for c, v in enumerate(vals, 1):
        fmt = NUM6 if c in (3, 11) else (INT if c in (4, 5, 6, 7, 8) else None)
        put(ws, row, c, v, fmt=fmt)
# portfolio rows
put(ws, 27, 1, '黑五冲刺组合', bold=True, fill=SUB_FILL)
put(ws, 27, 2, '前四项纳入', bold=True, fill=SUB_FILL)
put(ws, 27, 4, ('=D21+D22+D23+D24', PORTFOLIO['increment']), fmt=INT, bold=True)
put(ws, 27, 5, ('=E21+E22+E23+E24', PORTFOLIO['dev']), fmt=INT, bold=True)
put(ws, 27, 6, ('=F21+F22+F23+F24', PORTFOLIO['ux']), fmt=INT, bold=True)
put(ws, 27, 7, ('=G21+G22+G23+G24', PORTFOLIO['merch']), fmt=INT, bold=True)
put(ws, 28, 1, '容量上限', bold=True, fill=SUB_FILL)
put(ws, 28, 5, TEAM_CAPACITY['dev_points'], fmt=INT, bold=True)
put(ws, 28, 6, TEAM_CAPACITY['ux_hours'], fmt=INT, bold=True)
put(ws, 28, 7, TEAM_CAPACITY['merch_hours'], fmt=INT, bold=True)
put(ws, 29, 1, '容量利用率', bold=True, fill=SUB_FILL)
put(ws, 29, 5, ('=ROUND(E27/E28,6)', dec_float(q6_ratio(PORTFOLIO['dev'], TEAM_CAPACITY['dev_points']))), fmt=PCT6, bold=True)
put(ws, 29, 6, ('=ROUND(F27/F28,6)', dec_float(q6_ratio(PORTFOLIO['ux'], TEAM_CAPACITY['ux_hours']))), fmt=PCT6, bold=True)
put(ws, 29, 7, ('=ROUND(G27/G28,6)', dec_float(q6_ratio(PORTFOLIO['merch'], TEAM_CAPACITY['merch_hours']))), fmt=PCT6, bold=True)
put(ws, 31, 1, '延期与边界')
put(ws, 31, 2, '完整类目扩品lead 30天超过黑五窗口；信息架构标签改造证据置信度低且工程点6点，不进入黑五冲刺。宽泛/噪声不计商品需求。')
autowidth(ws, [13, 28, 10, 13, 13, 14, 15, 12, 12, 15, 34, 18])
wrap_all(ws, min_row=6)

ws = wb.create_sheet('实验与复盘')
table(ws, 1, ['修复项', '实验假设', '实验设计', '核心指标', '护栏指标', '上线/复盘节奏', '负责人', '回滚条件'], [
    ['移动端活动页首屏修复', '压缩hero媒体并前置主CTA可提升Mobile活动页浏览率和quick-add', 'Mobile活动流量50/50 A-B；PC作为观察层不外推', '浏览率、发现到quick-add、scroll50占比', 'LCP p75、CLS、JS错误率、quick-add误触率', '11-17启动A-B，11-20冻结前按胜出版本全量；黑五结束后按设备复盘', '增长产品经理+前端负责人', 'LCP恶化、JS错误率翻倍或quick-add误触率上升>20%即回滚'],
    ['搜索拼写容错', '通用类目词纠错可降低拼写错误零结果并恢复quick-add', '按查询hash分桶A-B，Mobile/PC分层报告', '零结果率、纠错后点击率、非零结果quick-add率', '搜索延迟p75、误纠率、无结果页退出率', '11-18上线实验，11-20冻结前扩量；黑五期间每日监控', '搜索工程负责人', '误纠率>3%或延迟p75超过700ms即回滚'],
    ['长尾属性/同义索引', '属性字段召回可承接长尾需求并减少有效需求零结果', '先灰度20%查询流量，48小时无护栏恶化后扩量', '长尾零结果量、改写率、quick-add率', '召回噪声率、搜索延迟、热门词挤压', '11-17灰度，11-21冻结前完成扩量；黑五后按意图复盘', '搜索工程+商品内容负责人', '噪声率超过实验组基线2倍即降级'],
    ['外部深链定向修复', '补强父类目上下文与面包屑可降低外部深链跳出', '外部深链 landing 50/50 A-B，按Mobile/PC与深度分层', '外部深链跳出率、浏览率、quick-add率', '页面停留异常、返回率、CLS', '11-17启动，11-19冻结前全量；黑五后按入口类型复盘', 'UX研究员+前端负责人', 'CLS超过0.10或浏览率负向>3%即回滚'],
    ['类目缺失零结果引导（备选）', '相关类目引导可少量缓解类目缺失零结果退出', '仅在零结果页灰度，不改变搜索结果排序', '零结果页退出率、引导点击率、quick-add', '误导点击、商品投诉、搜索延迟', '黑五后若扩容则补充实验', '商品运营负责人', '误导投诉或低质量点击上升即下线'],
    ['黑五后专项', '类目扩品与信息架构标签重构需独立论证', '用黑五期间零结果与导航复盘数据做需求分层，不进冻结窗口', '类目缺失需求分布、标签回退率、搜索转化', '供给毛利、库存履约、内容质量', '黑五后一周立项', '增长产品经理', '无冻结窗口内上线动作'],
], widths=[24, 48, 44, 38, 40, 32, 24, 44], title='实验假设与黑五复盘闭环')

deliverable_name = '上漏斗转化障碍诊断报告.xlsx'
deliverable_path = os.path.join(DEL, deliverable_name)
expected = save_with_cache(wb, deliverable_path)
formula_cells_verified = verify_formula_caches(deliverable_path, expected)

# =====================================================
# stats.json：关键数字自洽证据
# =====================================================
stats = dict(
    tid=TID,
    brand='棉朵BloomBaby',
    scope='首页/分类导航/站内搜索/活动落地页上漏斗，不含商详/购物车/结算',
    window=dict(start=START.isoformat(), end=END.isoformat(), report_date=REPORT_DATE.isoformat(),
                black_friday=BF_TEXT, freeze=FREEZE_TEXT),
    funnel=dict(
        total_sessions=TOTAL_SESSIONS, total_browse=TOTAL_BROWSE, total_quickadd=TOTAL_ADD,
        browse_rate=str(OVERALL['br']), quickadd_rate=str(OVERALL['ar']), browse_to_add=str(OVERALL['ab']),
        mobile=dict(DEVICE_TOTALS['Mobile'], br=str(DEVICE_TOTALS['Mobile']['br']), ar=str(DEVICE_TOTALS['Mobile']['ar'])),
        pc=dict(DEVICE_TOTALS['PC'], br=str(DEVICE_TOTALS['PC']['br']), ar=str(DEVICE_TOTALS['PC']['ar'])),
        mobile_campaign=dict(sessions=22800, browse=9250, quickadd=968,
                             browse_rate=str(FM[('Mobile', '活动落地页')]['br']),
                             add_rate=str(FM[('Mobile', '活动落地页')]['ar']),
                             browse_rel_gap=str(FM[('Mobile', '活动落地页')]['rel_b']),
                             add_rel_gap=str(FM[('Mobile', '活动落地页')]['rel_a']),
                             breakpoint=FM[('Mobile', '活动落地页')]['bp']),
        template=dict(v3_browse_rate=str(q6_ratio(5780, 15100)), v3_add_rate=str(q6_ratio(570, 15100)),
                      v2_browse_rate=str(q6_ratio(3470, 7700)), v2_add_rate=str(q6_ratio(398, 7700))),
    ),
    search=dict(
        searches=SEARCH_TOTAL, zero=ZERO_TOTAL, zero_rate=str(q6_ratio(ZERO_TOTAL, SEARCH_TOTAL)),
        mobile_zero_rate=str(q6_ratio(2025, 12680)), pc_zero_rate=str(q6_ratio(825, 8120)),
        nonzero_quickadd_rate_mobile=str(q6_ratio(540, 10655)), nonzero_quickadd_rate_pc=str(q6_ratio(406, 7295)),
        intent_counts=INTENT_COUNTS,
        intent_shares={k: str(q6_ratio(v, ZERO_TOTAL)) for k, v in INTENT_COUNTS.items()},
        recoverable_existing=1660, recoverable_share=str(q6_ratio(1660, ZERO_TOTAL)),
    ),
    navigation=dict(
        raw_depth_mobile=[str(NAV_DEPTH_SUM[('Mobile', d)]['raw']) for d in (1, 2, 3)],
        std_depth_mobile=[str(NAV_STD[('Mobile', d)]) for d in (1, 2, 3)],
        raw_depth_pc=[str(NAV_DEPTH_SUM[('PC', d)]['raw']) for d in (1, 2, 3)],
        std_depth_pc=[str(NAV_STD[('PC', d)]) for d in (1, 2, 3)],
        external_mobile={k: str(v) if isinstance(v, Decimal) else v for k, v in NAV_EXT['Mobile'].items()},
        external_pc={k: str(v) if isinstance(v, Decimal) else v for k, v in NAV_EXT['PC'].items()},
    ),
    value=dict(
        increments={fid: dict(raw=str(VALUE_SUMMARY[fid]['raw']), final=VALUE_SUMMARY[fid]['final']) for fid in order},
        portfolio=PORTFOLIO,
        capacity=TEAM_CAPACITY,
    ),
    deliverable=dict(file=deliverable_name, sheets=7, formula_cells=formula_cells_verified,
                     cache_readback_errors=0),
    validation=dict(
        attachment_count=5, deliverable_count=1,
        query_rows=len(QUERY_ROWS), nav_rows=len(NAV_ROWS),
        template_recon=sum(r['sessions'] for r in TEMPLATE_ROWS) - 22800,
        zero_query_recon=sum(q[2] + q[3] for q in QUERY_ROWS) - ZERO_TOTAL,
    ),
)
def json_safe(obj):
    if isinstance(obj, Decimal):
        return str(obj)
    if isinstance(obj, dict):
        return {k: json_safe(v) for k, v in obj.items()}
    if isinstance(obj, (list, tuple)):
        return [json_safe(v) for v in obj]
    return obj


json.dump(json_safe(stats), open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)

print('\nFILES WRITTEN')
for f in sorted(os.listdir(ATT)):
    print(' att:', f)
for f in sorted(os.listdir(DEL)):
    print(' del:', f)
print(' stats:', os.path.join(TMP, 'stats.json'))
print(' KEY funnel:', TOTAL_SESSIONS, TOTAL_BROWSE, TOTAL_ADD, str(OVERALL['br']), str(OVERALL['ar']))
print(' KEY search:', ZERO_TOTAL, INTENT_COUNTS, 'recoverable', 1660)
print(' KEY nav std mobile:', [str(NAV_STD[('Mobile', d)]) for d in (1, 2, 3)])
print(' KEY value:', {k: v['final'] for k, v in VALUE_SUMMARY.items()}, 'portfolio', PORTFOLIO)
print(' formula cache verified:', formula_cells_verified, 'cells, 0 mismatch')
