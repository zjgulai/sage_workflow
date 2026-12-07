#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037476781756196 客户体验洞察工作流 > 识别客户体验根因（P1，meta_hit=true）
场景：棉朵BloomBaby 2026年2月「商品描述不符/尺码偏差」类差评专项根因下钻
      VOC文本聚类（三源：差评评论/退货理由/客服工单互证）→ 按SKU/供应商/详情页要素
      （尺码表/面料描述/实物对比图/渠道尺码口径）下钻 → 5Why根因链 + 证据链 + 纠正措施。
      与同s3姊妹题T2（7709037448730677035，全渠道宏观指标贡献度归因）彻底区隔：
      本题为单一问题域VOC文本下钻口径，不做全渠道NPS/CSAT分解。
产出：attachments/ 5份xlsx + deliverables/ 1份7-Sheet含真实Excel公式与OOXML缓存值的xlsx + tmp/stats.json
"""
import json
import os
import random
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from xlsx_common import autowidth, write_title

TID = "7709037476781756196"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

rng = random.Random(20260248)

WIN_START, WIN_END = "2026-02-01", "2026-02-28"
JAN_LABEL = "2026-01"
ENTITY = "棉朵BloomBaby"

HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
TOTAL_FILL = PatternFill("solid", fgColor="F2F2F2")
CLUSTER_FILLS = {
    "RC-1": PatternFill("solid", fgColor="FCE4D6"),
    "RC-2": PatternFill("solid", fgColor="FFF2CC"),
    "RC-3": PatternFill("solid", fgColor="DDEBF7"),
    "RC-4": PatternFill("solid", fgColor="E2EFDA"),
    "RC-5": PatternFill("solid", fgColor="EDEDED"),
    "RC-9": PatternFill("solid", fgColor="F3F3F3"),
}
THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)


def put_note(ws, row, text, ncol=10):
    ws.cell(row=row, column=1, value=text).font = NOTE_FONT
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)


def write_sheet_table(ws, start_row, headers, rows, widths=None, fmts=None, bold_last=False,
                      formula_cache=None, sheet_name=None, freeze=True, cluster_col=None):
    for c_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=start_row, column=c_idx, value=h)
        cell.font = HDR_FONT
        cell.fill = HDR_FILL
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        cell.border = THIN_BORDER
    ws.row_dimensions[start_row].height = 30

    for r_off, row_vals in enumerate(rows, 1):
        r = start_row + r_off
        is_last = bold_last and (r_off == len(rows))
        row_cluster = None
        for c_idx, val in enumerate(row_vals, 1):
            if isinstance(val, tuple) and len(val) == 2 and isinstance(val[0], str) and val[0].startswith("="):
                formula_str, cached_val = val
                cell = ws.cell(row=r, column=c_idx, value=formula_str)
                if formula_cache is not None and sheet_name is not None:
                    coord = f"{get_column_letter(c_idx)}{r}"
                    formula_cache[(sheet_name, coord)] = cached_val
            else:
                cell = ws.cell(row=r, column=c_idx, value=val)
            cell.border = THIN_BORDER
            if is_last:
                cell.font = HDR_FONT
                cell.fill = TOTAL_FILL
            if fmts and c_idx in fmts:
                cell.number_format = fmts[c_idx]
            cell.alignment = Alignment(
                wrap_text=True,
                vertical="center",
                horizontal="right" if (fmts and c_idx in fmts) else "left",
            )
        if cluster_col is not None:
            cl = row_vals[cluster_col - 1]
            if isinstance(cl, str) and cl in CLUSTER_FILLS:
                for c_idx in range(1, len(row_vals) + 1):
                    ws.cell(row=r, column=c_idx).fill = CLUSTER_FILLS[cl]
    if widths:
        autowidth(ws, widths)
    if freeze:
        ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + len(rows)


def save_workbook_with_cache(wb, path, formula_cache):
    wb.save(path)
    if not formula_cache:
        return
    NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", NS)

    with zipfile.ZipFile(path, "r") as zin:
        files = {name: zin.read(name) for name in zin.namelist()}

    wb_root = ET.fromstring(files["xl/workbook.xml"])
    rels_root = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    rid_to_target = {}
    for rel in rels_root:
        tgt = rel.attrib["Target"].lstrip("/")
        rid_to_target[rel.attrib["Id"]] = tgt if tgt.startswith("xl/") else "xl/" + tgt

    sheet_to_xml = {}
    for s_el in wb_root.iter(f"{{{NS}}}sheet"):
        name = s_el.attrib["name"]
        rid = s_el.attrib[f"{{{R_NS}}}id"]
        sheet_to_xml[name] = rid_to_target[rid]

    by_xml = defaultdict(dict)
    for (sname, coord), cval in formula_cache.items():
        xml_path = sheet_to_xml[sname]
        by_xml[xml_path][coord] = cval

    for xml_path, cmap in by_xml.items():
        root = ET.fromstring(files[xml_path])
        for c_el in root.iter(f"{{{NS}}}c"):
            ref = c_el.attrib.get("r")
            if ref in cmap:
                val = cmap[ref]
                if isinstance(val, str):
                    c_el.attrib["t"] = "str"
                else:
                    c_el.attrib.pop("t", None)
                v_el = c_el.find(f"{{{NS}}}v")
                if v_el is None:
                    v_el = ET.SubElement(c_el, f"{{{NS}}}v")
                v_el.text = str(val)
        files[xml_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, content in files.items():
            zout.writestr(name, content)


# ============================================================
# 一、聚类规则权威定义（与附件05完全一致，生成与判定共用）
# ============================================================
# 缺陷要素（由附件04原始字段经附件05规则推导）：
#   E-SIZE-ERR    尺码表标注错误（供应商尺码对照表失真）
#   E-SIZE-LAG    尺码表/规格参数换版后未同步
#   E-FABRIC      面料成分/功能宣称与实物不符
#   E-IMAGE       实物对比图缺失/过期或尺码参照信息缺失
#   E-CHANNEL     跨渠道尺码口径不一致
# 根因簇：
CLUSTERS = {
    "RC-1": {"name": "尺码表标注错误（供应商尺码对照失真）", "owner": "供应链中心+商品中心",
             "elements": ["E-SIZE-ERR"]},
    "RC-2": {"name": "尺码表与规格参数换版后未同步", "owner": "商品运营+内容运营",
             "elements": ["E-SIZE-LAG"]},
    "RC-3": {"name": "面料成分与功能宣称不实", "owner": "商品中心+品牌营销中心",
             "elements": ["E-FABRIC"]},
    "RC-4": {"name": "实物对比图与尺码参照信息缺失/失真", "owner": "品牌营销中心+内容运营",
             "elements": ["E-IMAGE"]},
    "RC-5": {"name": "跨渠道尺码口径不一致", "owner": "海外运营中心+平台运营",
             "elements": ["E-CHANNEL"]},
    "RC-9": {"name": "表述歧义与待核（未命中详情页要素缺陷）", "owner": "VOC团队+客服质量",
             "elements": []},
}

# 子主题 → 判定链（缺陷要素→根因簇，按优先级取首个命中）
THEME_CHAIN = {
    "T-SIZE-NUM": [("E-SIZE-ERR", "RC-1"), ("E-SIZE-LAG", "RC-2"), ("E-CHANNEL", "RC-5"), ("E-IMAGE", "RC-4")],
    "T-SIZE-REF": [("E-IMAGE", "RC-4"), ("E-SIZE-LAG", "RC-2")],
    "T-FABRIC": [("E-FABRIC", "RC-3")],
    "T-IMAGE-COLOR": [("E-IMAGE", "RC-4")],
    "T-CHANNEL": [("E-CHANNEL", "RC-5")],
    "T-PARAM": [("E-SIZE-LAG", "RC-2"), ("E-SIZE-ERR", "RC-1")],
}
THEME_NAME = {
    "T-SIZE-NUM": "尺码/码数标注与实物不符",
    "T-SIZE-REF": "尺码参照信息缺失",
    "T-FABRIC": "面料成分与功能宣称不实",
    "T-IMAGE-COLOR": "图片呈现与实物色差",
    "T-CHANNEL": "跨渠道尺码口径不一致",
    "T-PARAM": "规格参数描述不符",
}
# 分类优先级：先匹配更具体的子主题
THEME_PRIORITY = ["T-CHANNEL", "T-SIZE-REF", "T-SIZE-NUM", "T-FABRIC", "T-IMAGE-COLOR", "T-PARAM"]

THEME_KEYWORDS = {
    "T-SIZE-NUM": ["码数对不上", "标的是", "实物像", "尺码偏小", "偏大一码", "尺码表标错",
                   "标注错误", "码数不对", "码数偏差", "穿上像", "尺码不对"],
    "T-SIZE-REF": ["不知道选多大", "身高体重对照", "对比图", "选码困难", "没有对比",
                   "买多大", "参考身高", "参照缺失", "尺码参照"],
    "T-FABRIC": ["不纯棉", "宣称纯棉", "成分与描述不符", "面料偏薄", "不是棉", "混纺不标注",
                 "A类不达标", "含硅油", "功效不符", "宣称无", "与描述不符"],
    "T-IMAGE-COLOR": ["图片颜色不符", "实物颜色更深", "色差", "与图片不符", "实物比图片",
                      "图片是浅色", "实物深两个色号", "颜色对不上"],
    "T-CHANNEL": ["各渠道码数不一致", "跨渠道", "码数标注混乱", "渠道尺码", "Amazon是",
                  "独立站是", "月龄段对不上", "各平台码数", "换算表"],
    "T-PARAM": ["流速描述不符", "规格参数不符", "尺寸小于标注", "容量不符", "参数与实物不符",
                "档位不符", "标称", "实测只有", "参数不符"],
}

# D1 本域词典（附件05权威）：差评文本命中任一词 → 进入本域候选
D1_KEYWORDS = sorted(set(
    ["尺码", "码数", "偏小", "偏大", "对不上", "码表", "标的是", "实物是", "描述不符",
     "与实物不符", "与图片不符", "图片不符", "颜色不符", "色差", "面料", "成分", "不纯棉",
     "混纺", "对比图", "身高体重", "选码", "虚假宣传", "尺寸不符", "规格不符", "流速",
     "EU码", "US码", "UK码", "月龄", "参照", "实物对比"]
    + [kw for kws in THEME_KEYWORDS.values() for kw in kws]
))


def classify_theme(text):
    """按优先级返回命中的子主题；未命中返回 None。"""
    for theme in THEME_PRIORITY:
        for kw in THEME_KEYWORDS[theme]:
            if kw in text:
                return theme
    return None


def resolve_cluster(theme, de_set):
    """子主题×SKU缺陷要素集合 → 根因簇（附件05判定链）。"""
    for el, cl in THEME_CHAIN[theme]:
        if el in de_set:
            return cl
    return "RC-9"


def is_domain_text(text):
    return any(kw in text for kw in D1_KEYWORDS)


# ============================================================
# 二、SKU 主数据（30个：23个含详情页要素缺陷 + 7个对照组）
# ============================================================
SUPPLIERS = {
    "SUP-01": "杭州恒彩纺织有限公司",
    "SUP-02": "佛山婴棉家纺有限公司",
    "SUP-03": "宁波海川塑胶制品有限公司",
    "SUP-04": "苏州精工母婴用品有限公司",
    "SUP-05": "义乌童乐制衣有限公司",
    "SUP-06": "青岛蓝海包装制品有限公司",
    "SUP-07": "东莞智创电子科技有限公司",
    "SUP-08": "上海美沐日化有限公司",
}

ALL_CHANNELS = ["Amazon US", "Amazon DE", "Amazon UK", "Amazon JP", "Amazon EU",
                "Shopify独立站", "TikTok Shop US", "TikTok Shop UK", "Mercado Libre MX",
                "天猫官方旗舰店", "京东自营", "京东POP", "微信小程序私域", "O2O即时零售"]
CH_WEIGHT = {
    "Amazon US": 16, "Amazon EU": 13, "Amazon UK": 9, "Amazon DE": 6, "Amazon JP": 4,
    "Shopify独立站": 9, "TikTok Shop US": 10, "TikTok Shop UK": 6, "Mercado Libre MX": 3,
    "天猫官方旗舰店": 8, "京东自营": 7, "京东POP": 4, "微信小程序私域": 3, "O2O即时零售": 2,
}
CHANNEL_POOL = [c for c, _ in sorted(CH_WEIGHT.items(), key=lambda x: -x[1])]
CHANNEL_W = [w for _, w in sorted(CH_WEIGHT.items(), key=lambda x: -x[1])]

# de: 缺陷要素集合；weight: VOC热度权重；ver: (实物版本, 最近换版日期)；extra: 附件04补充字段
SKUS = [
    # ---- RC-1 尺码表标注错误（E-SIZE-ERR）----
    dict(sku="SH-01", name="婴儿学步鞋·软底护足", cat="鞋帽", sup="SUP-05", de={"E-SIZE-ERR"}, weight=1.4,
         ver=("V3.2", "2026-01-08"), size_tab=("ST-2025-11", "供应商尺码对照核验异常",
             "供应商2026-01换版提供之EU码↔US码↔月龄对照表未经双人复核即上线，EU38被误标为US4对应月龄"),
         fab=("宣称全真皮软底", "相符", "皮革检测报告与宣称一致"),
         img=("完整且为现行版", "2026-01-05拍摄现行版"), ref="有", cal=("统一换算表", "已建立EU/US/UK/月龄四码换算表")),
    dict(sku="YC-04", name="婴儿纯棉裤·两件装", cat="服饰", sup="SUP-05", de={"E-SIZE-ERR"}, weight=1.8,
         ver=("V2.0", "2026-01-12"), size_tab=("ST-2025-09", "供应商尺码对照核验异常",
             "供应商尺码段标注（80/90/100码）与实物腰围实测错位约2cm，换算表未复核"),
         fab=("宣称100%棉A类", "相符", "成分检测与宣称一致"),
         img=("完整且为现行版", "2025-12-20拍摄"), ref="有", cal=("统一换算表", "码段口径统一")),
    dict(sku="CP-01", name="婴儿毛线帽·护耳款", cat="服饰", sup="SUP-01", de={"E-SIZE-ERR"}, weight=0.8,
         ver=("V1.5", "2025-12-28"), size_tab=("ST-2025-08", "供应商尺码对照核验异常",
             "帽围码数（44-48cm）与月龄段对照表标注错误，新生儿段偏大一码"),
         fab=("宣称羊毛混纺保暖", "相符", "成分与宣称一致"),
         img=("完整且为现行版", "2025-12-10拍摄"), ref="无", cal=("统一换算表", "帽围cm口径统一")),
    dict(sku="NB-DB01", name="日用纸尿裤·云朵款", cat="纸尿裤", sup="SUP-06", de={"E-SIZE-ERR"}, weight=3.2,
         ver=("V5.1", "2026-01-18"), size_tab=("ST-2026-01", "供应商尺码对照核验异常",
             "2026-01换版后L码/XL码腰围标注沿用旧版，新生儿段NB/S码段边界标注错位，买家反馈'L码偏小像M码'"),
         fab=("宣称纯棉表层", "相符", "表层材质检测相符"),
         img=("完整且为现行版", "2026-01-20拍摄"), ref="有", cal=("统一换算表", "码段口径统一")),
    dict(sku="CS-200", name="安全提篮式汽车安全座椅", cat="出行安全", sup="SUP-04", de={"E-SIZE-ERR"}, weight=1.1,
         ver=("V4.0", "2026-01-05"), size_tab=("ST-2025-10", "供应商尺码对照核验异常",
             "适用体重段（9-18kg）与身高段（74-105cm）对照表标注错误，9kg下限实物更接近12kg"),
         fab=("宣称EPP缓冲棉", "相符", "材质检测相符"),
         img=("完整且为现行版", "2026-01-02拍摄"), ref="有", cal=("统一换算表", "体重kg口径统一")),
    # ---- RC-2 尺码表/规格参数换版后未同步（E-SIZE-LAG）----
    dict(sku="SW-01", name="婴儿睡袋·云朵小熊0-6月", cat="服饰", sup="SUP-05", de={"E-SIZE-LAG"}, weight=2.6,
         ver=("V4.2", "2026-01-20"), size_tab=("ST-2025-08", "换版后未同步",
             "2026-01-20实物换代为加长版（身长+4cm），详情页尺码表仍为旧版身长段，月龄适用段未更新"),
         fab=("宣称A类婴幼儿面料", "相符", "面料检测相符"),
         img=("完整且为现行版", "2026-01-25拍摄"), ref="有", cal=("统一换算表", "月龄段口径统一")),
    dict(sku="SW-02", name="婴儿睡袋·星月小兔6-12月", cat="服饰", sup="SUP-05", de={"E-SIZE-LAG"}, weight=2.4,
         ver=("V3.8", "2026-01-15"), size_tab=("ST-2025-07", "换版后未同步",
             "2026-01-15换代新增防惊跳翼，详情页未更新袖长/身长对照，买家反馈'标6-9月穿着拖地'"),
         fab=("宣称A类婴幼儿面料", "相符", "面料检测相符"),
         img=("完整且为现行版", "2026-01-18拍摄"), ref="有", cal=("统一换算表", "月龄段口径统一")),
    dict(sku="SW-03", name="婴儿睡袋·森林历险12-24月", cat="服饰", sup="SUP-05", de={"E-SIZE-LAG"}, weight=1.9,
         ver=("V2.9", "2026-02-02"), size_tab=("ST-2025-09", "换版后未同步",
             "2026-02-02换代改为分腿款，详情页尺码表与'连体款'描述未同步更新"),
         fab=("宣称A类婴幼儿面料", "相符", "面料检测相符"),
         img=("完整且为现行版", "2026-02-05拍摄"), ref="有", cal=("统一换算表", "月龄段口径统一")),
    dict(sku="MP-60", name="隔尿床笠·四件套", cat="床品", sup="SUP-01", de={"E-SIZE-LAG"}, weight=1.5,
         ver=("V2.3", "2026-01-10"), size_tab=("ST-2025-12", "换版后未同步",
             "2026-01-10床品尺寸由120×150cm改为135×200cm，详情页尺寸参数仍为旧版"),
         fab=("宣称纯棉针织", "相符", "成分检测相符"),
         img=("完整且为现行版", "2026-01-15拍摄"), ref="无", cal=("统一换算表", "cm尺寸口径统一")),
    dict(sku="NB-Pull", name="夜用拉拉裤·安睡裤", cat="纸尿裤", sup="SUP-06", de={"E-SIZE-LAG", "E-SIZE-ERR"}, weight=2.8,
         ver=("V6.0", "2026-01-25"), size_tab=("ST-2025-10", "换版后未同步；供应商尺码对照核验异常",
             "2026-01-25换版为加厚夜用版，详情页吸水时长参数未更新；且L/XL码段标注沿用有误旧表（供应商对照表未复核）"),
         fab=("宣称纯棉表层", "相符", "表层材质检测相符"),
         img=("完整且为现行版", "2026-01-28拍摄"), ref="有", cal=("统一换算表", "码段口径统一")),
    dict(sku="BF-150", name="防胀气奶瓶·双阀120ml", cat="喂养", sup="SUP-03", de={"E-SIZE-LAG", "E-IMAGE"}, weight=2.9,
         ver=("V3.5", "2026-01-28"), size_tab=("ST-2025-11", "换版后未同步",
             "2026-01-28奶嘴由Y孔换为十字孔并调整流速档位，详情页流速档位描述仍为旧版S/M/L"),
         fab=("宣称PPSU安全材质", "相符", "材质检测相符"),
         img=("过期旧版", "主图奶嘴孔型为旧版Y孔"), ref="有", cal=("统一换算表", "月龄段口径统一")),
    # ---- RC-3 面料成分与功能宣称不实（E-FABRIC）----
    dict(sku="YC-01", name="婴儿连体衣·A类纯棉", cat="服饰", sup="SUP-02", de={"E-FABRIC", "E-IMAGE"}, weight=2.2,
         ver=("V3.0", "2026-01-06"), size_tab=("ST-2025-10", "正常", "尺码表与实物一致"),
         fab=("宣称100%新疆长绒棉/A类婴幼儿", "不符",
              "2026-01第三方抽检实测棉含量62%、含38%涤纶，不达A类宣称；供应商换代工厂未更新BOM"),
         img=("过期旧版", "主图为2025版植物染色工艺图，实物已改常规染色"), ref="有", cal=("统一换算表", "码段口径统一")),
    dict(sku="YC-02", name="婴儿哈衣·两件装", cat="服饰", sup="SUP-02", de={"E-FABRIC"}, weight=1.7,
         ver=("V1.8", "2025-12-15"), size_tab=("ST-2025-08", "正常", "尺码表与实物一致"),
         fab=("宣称60支长绒棉", "不符", "实测支数与成分标注不符，成分中棉占比低于宣称"),
         img=("完整且为现行版", "2025-12-18拍摄"), ref="有", cal=("统一换算表", "码段口径统一")),
    dict(sku="PT-03", name="恒温水壶·48小时", cat="喂养", sup="SUP-07", de={"E-FABRIC"}, weight=0.9,
         ver=("V2.2", "2026-01-03"), size_tab=("ST-2025-09", "正常", "容量规格标注一致"),
         fab=("宣称恒温48小时±2℃", "不符", "第三方恒温实测约26小时达标边缘，功效宣称无检测支撑"),
         img=("完整且为现行版", "2026-01-05拍摄"), ref="无", cal=("不适用", "单一规格无尺码")),
    dict(sku="BS-300", name="婴儿洗发沐浴露·温和款", cat="洗护", sup="SUP-08", de={"E-FABRIC"}, weight=1.3,
         ver=("V5.0", "2026-01-09"), size_tab=("ST-2025-12", "不适用", "洗护品无尺码"),
         fab=("宣称0硅油/无添加", "不符", "成分表检出硅油衍生物，'无添加'宣称与实测不符"),
         img=("完整且为现行版", "2026-01-12拍摄"), ref="不适用", cal=("不适用", "单一规格无尺码")),
    # ---- RC-4 实物对比图与尺码参照信息缺失/失真（E-IMAGE）----
    dict(sku="BS-401", name="婴儿床品四件套·云朵印花", cat="床品", sup="SUP-01", de={"E-IMAGE", "E-SIZE-LAG"}, weight=1.6,
         ver=("V2.6", "2026-01-14"), size_tab=("ST-2025-11", "换版后未同步",
             "2026-01-14床品改为四件套加大码，详情页尺寸参数未同步"),
         fab=("宣称100%棉", "相符", "成分检测相符"),
         img=("缺失", "详情页无实物铺床对比图与尺寸对照，只有单张平铺图"), ref="无", cal=("统一换算表", "cm尺寸口径统一")),
    dict(sku="BB-Rain", name="婴儿车雨罩·通用款", cat="出行配件", sup="SUP-04", de={"E-IMAGE"}, weight=0.7,
         ver=("V1.9", "2025-12-20"), size_tab=("ST-2025-08", "正常", "适配车型表与实物一致"),
         fab=("宣称防水UPF50+", "相符", "检测相符"),
         img=("过期旧版", "对比图为2024版灰色罩，实物已改藏青色"), ref="无", cal=("不适用", "按车型适配")),
    dict(sku="FM-02", name="辅食机·一键蒸煮", cat="喂养", sup="SUP-03", de={"E-IMAGE"}, weight=1.0,
         ver=("V3.1", "2026-01-02"), size_tab=("ST-2025-10", "正常", "容量参数一致"),
         fab=("宣称食品级PP", "相符", "材质检测相符"),
         img=("缺失", "详情页无实物尺寸对比图，买家不确定是否放得下婴儿椅"), ref="无", cal=("不适用", "单一规格")),
    dict(sku="SC-250", name="吸管杯·防漏款", cat="喂养", sup="SUP-03", de={"E-IMAGE"}, weight=0.8,
         ver=("V2.0", "2025-12-26"), size_tab=("ST-2025-09", "正常", "容量标注一致"),
         fab=("宣称PPSU材质", "相符", "材质检测相符"),
         img=("过期旧版", "实物奶黄色，详情页主图为薄荷绿旧版"), ref="无", cal=("不适用", "单一规格")),
    # ---- RC-5 跨渠道尺码口径不一致（E-CHANNEL）----
    dict(sku="HT-01", name="婴儿背带·腰凳款", cat="服饰", sup="SUP-02", de={"E-CHANNEL", "E-SIZE-LAG"}, weight=1.5,
         ver=("V2.7", "2026-01-11"), size_tab=("ST-2025-09", "换版后未同步",
             "2026-01-11腰围围兜加宽2cm，详情页身高体重段未更新"),
         fab=("宣称纯棉面料", "相符", "成分检测相符"),
         img=("完整且为现行版", "2026-01-15拍摄"), ref="有", cal=("不一致",
             "Amazon EU按身高cm、TikTok Shop UK按体重kg、独立站按月龄段，无统一换算表")),
    dict(sku="BB-1000", name="婴儿推车·可坐可躺", cat="出行", sup="SUP-04", de={"E-CHANNEL"}, weight=2.0,
         ver=("V5.5", "2025-12-30"), size_tab=("ST-2025-10", "正常", "适用月龄段标注一致"),
         fab=("宣称铝合金车架", "相符", "材质检测相符"),
         img=("完整且为现行版", "2026-01-08拍摄"), ref="有", cal=("不一致",
             "Amazon EU按身高cm、Mercado Libre MX按月龄、西语站按体重kg，无换算表")),
    dict(sku="SW-60", name="感统训练球·早教款", cat="玩具", sup="SUP-05", de={"E-CHANNEL"}, weight=0.9,
         ver=("V1.4", "2025-12-08"), size_tab=("ST-2025-07", "正常", "直径参数一致"),
         fab=("宣称环保TPE", "相符", "材质检测相符"),
         img=("完整且为现行版", "2025-12-12拍摄"), ref="无", cal=("不一致",
             "TikTok按月龄段、独立站按直径cm、天猫按适用年龄，无换算表")),
    dict(sku="TK-100", name="早教积木·100粒装", cat="玩具", sup="SUP-05", de={"E-CHANNEL"}, weight=1.2,
         ver=("V2.1", "2025-12-18"), size_tab=("ST-2025-08", "正常", "粒数与尺寸一致"),
         fab=("宣称无毒水性漆", "相符", "检测相符"),
         img=("完整且为现行版", "2025-12-22拍摄"), ref="无", cal=("不一致",
             "TikTok Shop US按年龄段、Amazon EU按月龄、独立站按cm，无统一换算")),
    # ---- 对照组（无详情页要素缺陷，DE=∅）----
    dict(sku="CM-90", name="护脊婴儿床垫·椰棕款", cat="床品", sup="SUP-01", de=set(), weight=1.3,
         ver=("V3.3", "2025-11-20"), size_tab=("ST-2025-10", "正常", "尺寸表与实物一致"),
         fab=("宣称椰棕+乳胶", "相符", "材质检测相符"),
         img=("完整且为现行版", "2025-12-05拍摄"), ref="有", cal=("统一换算表", "尺寸口径统一")),
    dict(sku="MB-300", name="安全提篮·睡眠版", cat="出行安全", sup="SUP-04", de=set(), weight=0.9,
         ver=("V1.6", "2025-11-28"), size_tab=("ST-2025-09", "正常", "适用月龄与尺寸一致"),
         fab=("宣称透气网布", "相符", "材质检测相符"),
         img=("完整且为现行版", "2025-12-02拍摄"), ref="有", cal=("统一换算表", "月龄口径统一")),
    dict(sku="FW-80", name="婴儿湿巾·80抽装", cat="耗材", sup="SUP-06", de=set(), weight=2.5,
         ver=("V4.4", "2026-01-07"), size_tab=("ST-2025-12", "不适用", "湿巾无尺码"),
         fab=("宣称无酒精无香精", "相符", "成分检测相符"),
         img=("完整且为现行版", "2026-01-10拍摄"), ref="不适用", cal=("不适用", "单一规格")),
    dict(sku="CM-50", name="护臀膏·氧化锌修护", cat="洗护", sup="SUP-08", de=set(), weight=1.1,
         ver=("V2.8", "2025-12-22"), size_tab=("ST-2025-11", "不适用", "膏剂无尺码"),
         fab=("宣称含氧化锌10%", "相符", "成分检测相符"),
         img=("完整且为现行版", "2026-01-03拍摄"), ref="不适用", cal=("不适用", "单一规格")),
    dict(sku="NB-DB02", name="夜用纸尿裤·长夜款", cat="纸尿裤", sup="SUP-06", de=set(), weight=2.7,
         ver=("V4.9", "2026-01-16"), size_tab=("ST-2026-01", "正常", "码段标注经复核一致"),
         fab=("宣称纯棉表层", "相符", "表层材质检测相符"),
         img=("完整且为现行版", "2026-01-22拍摄"), ref="有", cal=("统一换算表", "码段口径统一")),
    dict(sku="YC-06", name="婴儿纯棉帽·新生儿", cat="服饰", sup="SUP-02", de=set(), weight=0.6,
         ver=("V1.2", "2025-12-05"), size_tab=("ST-2025-08", "正常", "帽围码数与实物一致"),
         fab=("宣称A类棉", "相符", "成分检测相符"),
         img=("完整且为现行版", "2025-12-10拍摄"), ref="无", cal=("统一换算表", "帽围口径统一")),
    dict(sku="BB-1100", name="双人婴儿推车·龙凤胎", cat="出行", sup="SUP-04", de=set(), weight=0.7,
         ver=("V1.3", "2025-12-12"), size_tab=("ST-2025-09", "正常", "适用月龄段一致"),
         fab=("宣称铝合金车架", "相符", "材质检测相符"),
         img=("完整且为现行版", "2025-12-18拍摄"), ref="有", cal=("统一换算表", "月龄口径统一")),
]
SKU_BY_CODE = {s["sku"]: s for s in SKUS}

# SKU在售渠道（按品类合理分配，覆盖14渠道）
for s in SKUS:
    if s["cat"] in ("纸尿裤", "耗材", "洗护"):
        s["channels"] = ["Amazon US", "Amazon EU", "Amazon UK", "Amazon DE", "天猫官方旗舰店",
                         "京东自营", "京东POP", "TikTok Shop US", "TikTok Shop UK", "Shopify独立站",
                         "O2O即时零售", "微信小程序私域"]
    elif s["cat"] in ("出行", "出行安全", "出行配件"):
        s["channels"] = ["Amazon US", "Amazon EU", "Amazon UK", "Amazon JP", "天猫官方旗舰店",
                         "京东自营", "TikTok Shop US", "TikTok Shop UK", "Mercado Libre MX",
                         "Shopify独立站", "线下门店"]
    else:
        s["channels"] = ["Amazon US", "Amazon EU", "Amazon UK", "Amazon DE", "Amazon JP",
                         "TikTok Shop US", "TikTok Shop UK", "Mercado Libre MX",
                         "天猫官方旗舰店", "京东自营", "京东POP", "Shopify独立站",
                         "微信小程序私域", "O2O即时零售"]
# 修正：去掉非标准渠道名
for s in SKUS:
    s["channels"] = [c for c in s["channels"] if c in CH_WEIGHT]

# ---------- 缺陷要素一致性自检：de 必须等于附件04原始字段经附件05规则推导结果 ----------
def derive_de(s):
    """按附件05规则从原始字段推导缺陷要素集合。"""
    de = set()
    st = s["size_tab"][1]
    if "核验异常" in st:
        de.add("E-SIZE-ERR")
    if "未同步" in st:
        de.add("E-SIZE-LAG")
    if s["fab"][1] == "不符":
        de.add("E-FABRIC")
    if s["img"][0] in ("缺失", "过期旧版"):
        de.add("E-IMAGE")
    if s["cal"][0] == "不一致":
        de.add("E-CHANNEL")
    return de


for _s in SKUS:
    assert derive_de(_s) == _s["de"], f"{_s['sku']} de={_s['de']} != derived={derive_de(_s)}"

# 详情页最近更新日期：含换版滞后/图片失真缺陷的SKU取换版前旧日期，其余取近期
_LP_OLD = ["2025-12-10", "2025-12-18", "2025-12-26", "2026-01-02", "2026-01-06"]
for _i, _s in enumerate(SKUS):
    if _s["de"] & {"E-SIZE-LAG", "E-IMAGE"}:
        _s["lp_u"] = _LP_OLD[_i % len(_LP_OLD)]
    else:
        _s["lp_u"] = "2026-01-30"

# ============================================================
# 三、VOC 文本模板库
# ============================================================
SIZE_A = ["NB", "S", "M", "L", "XL", "80码", "90码", "100码", "110码", "120码", "EU62", "EU68", "EU74", "EU80"]
SIZE_B = ["NB", "S", "M", "L", "XL", "80码", "90码", "100码", "110码", "EU62", "EU68", "EU74"]
AGE_TXT = ["新生儿", "3-6月龄", "6-9月龄", "9-12月龄", "12-18月龄", "18-24月龄", "2岁段", "3岁段"]
CM_TXT = ["42", "48", "56", "62", "68", "74", "80", "86", "92", "98"]
KG_TXT = ["3.5", "5.0", "7.2", "9.5", "12.0", "15.0"]
EU_TXT = ["EU56", "EU62", "EU68", "EU74", "EU80", "EU86"]
US_TXT = ["US0-3M", "US3-6M", "US6-9M", "US9-12M", "US12-18M", "US18-24M"]
UK_TXT = ["UK3", "UK6", "UK9", "UK12", "UK18", "UK24"]
PCT_TXT = ["50", "62", "68", "75", "82", "90", "95"]
COLOR_PAIRS = [("浅粉色", "深粉色"), ("奶白色", "米黄色"), ("天蓝色", "藏青色"),
               ("薄荷绿", "墨绿色"), ("浅灰色", "深灰色"), ("米色", "棕色")]
CAP_TXT = ["120", "150", "180", "200", "250", "300"]
PARAM_TXT = ["流速档位", "容量", "尺寸", "档位数", "适用月龄段", "净含量"]


def pick(xs):
    return xs[rng.randrange(len(xs))]


def T_SIZE_NUM(sku):
    a, b = pick(SIZE_A), pick(SIZE_B)
    if a == b:
        b = pick([x for x in SIZE_B if x != a])
    t = rng.random()
    if t < 0.22:
        return f"详情页标的是{a}，实物穿上去像{b}，码数对不上，怀疑尺码表标错了"
    if t < 0.40:
        return f"买的{a}，肩宽和裤长都差一截，{pick(AGE_TXT)}宝宝穿着偏小，码数偏差太大"
    if t < 0.56:
        return f"标注{a}码对应{pick(AGE_TXT)}，实物实测更接近{b}，标注错误没跑了"
    if t < 0.72:
        return f"尺码表写{pick(EU_TXT)}，收货后量了下只有{pick(CM_TXT)}cm，码数不对"
    if t < 0.86:
        return f"客服说{pick(AGE_TXT)}适穿，结果宝宝{pick(CM_TXT)}cm长的穿着拖地，尺码偏小一码"
    return f"同款朋友买{a}合适，我这个{a}穿上像{b}，码数对不上，怀疑这批标错码了"


def T_SIZE_REF(sku):
    t = rng.random()
    if t < 0.30:
        return f"详情页没有身高体重对照表，不知道该选多大，怕买错只能猜"
    if t < 0.52:
        return f"只有一张平铺图，没有实物对比图，选码全靠运气，参照缺失"
    if t < 0.70:
        return f"尺码参照缺失，详情页既没有身高体重段也没有对比图，不敢下单又怕买错"
    if t < 0.86:
        return f"宝宝{pick(CM_TXT)}cm/{pick(KG_TXT)}kg，不知道买多大，客服也说不准"
    return f"详情页没有任何选码参照，买大了能退吗？选码困难"


def T_FABRIC(sku):
    t = rng.random()
    claim = pick(["100%纯棉", "100%新疆长绒棉", "A类婴幼儿面料", "60支长绒棉", "无添加配方"])
    if t < 0.26:
        return f"宣称{claim}，摸起来偏硬发涩，怀疑混纺不标注，成分与描述不符"
    if t < 0.46:
        return f"详情页写{claim}，收到的水洗标成分是{pick(PCT_TXT)}%棉，成分与描述不符"
    if t < 0.64:
        return f"面料偏薄，和详情页'厚实亲肤'的描述不符，像化纤不像棉"
    if t < 0.80:
        return f"宣称{claim}，实测成分对不上，功效不符"
    if "洗" in sku["name"] or "洗护" in sku["cat"]:
        return f"详情页宣称'0硅油无添加'，成分表里含硅油衍生物，功效宣称不实"
    if "恒温" in sku["name"]:
        return f"宣称恒温48小时，实测不到一天就回温，功效不符"
    return f"{claim}的宣传与实物不符，面料成分与描述不符"


def T_IMAGE_COLOR(sku):
    c1, c2 = pick(COLOR_PAIRS)
    t = rng.random()
    if t < 0.30:
        return f"图片是{c1}，实物是{c2}，色差太大了，实物比图片深两个色号"
    if t < 0.52:
        return f"详情页主图{c1}，收到是{c2}，与图片不符，感觉被误导"
    if t < 0.70:
        return f"实物颜色和图片完全不一样，{c1}变{c2}，图片颜色不符"
    if t < 0.86:
        return f"配图还是旧版颜色，实物已改色，详情页没更新，色差明显"
    return f"买家秀和详情页图色差大，实物偏{c2}，宣传图美化过度"


def T_CHANNEL(sku):
    pair = pick([
        ("Amazon EU", "Shopify独立站", "EU码", "US码"),
        ("Amazon US", "天猫官方旗舰店", "US码", "EU码"),
        ("TikTok Shop UK", "Amazon UK", "月龄段", "UK码"),
        ("Amazon EU", "Mercado Libre MX", "EU码", "月龄段"),
        ("TikTok Shop US", "Shopify独立站", "月龄段", "US码"),
        ("京东自营", "Amazon US", "码段", "US码"),
    ])
    ch_a, ch_b, code_a, code_b = pair
    t = rng.random()
    if t < 0.34:
        return f"{ch_a}标{code_a}，{ch_b}标{code_b}，同一个SKU码数标注混乱，跨渠道对不上"
    if t < 0.58:
        return f"各渠道尺码口径不一致：{ch_a}用{code_a}、{ch_b}用{code_b}，没有统一换算表，买错了"
    if t < 0.78:
        return f"在{ch_a}看是{code_a}，到{ch_b}变成{code_b}，码数对不上，跨渠道没有统一换算表"
    return f"跨渠道买同款尺码对不上，{ch_a}和{ch_b}标注体系不同，换算表缺失"


def T_PARAM(sku):
    p = pick(PARAM_TXT)
    t = rng.random()
    if t < 0.30:
        return f"详情页写{p}参数{pick(CAP_TXT)}，实物实测只有{pick(CAP_TXT)}，参数与实物不符"
    if t < 0.52:
        return f"标称{p}与实物不符，宣传页和实物差了一截"
    if t < 0.70:
        return f"{p}规格参数不符，买回来量了和标注对不上"
    if t < 0.86:
        return f"规格参数不符：详情页写的{p}档位和实物不一致"
    return f"实测{p}比标称小，参数描述不实"


THEME_TEXT_FN = {
    "T-SIZE-NUM": T_SIZE_NUM,
    "T-SIZE-REF": T_SIZE_REF,
    "T-FABRIC": T_FABRIC,
    "T-IMAGE-COLOR": T_IMAGE_COLOR,
    "T-CHANNEL": T_CHANNEL,
    "T-PARAM": T_PARAM,
}

# 非本域主题（差评但不属于本域）
ND_THEMES = {
    "ND-QUALITY": [
        "衣服起球严重，穿了两次就起毛球，质量不行",
        "有明显异味，收到就闻到了，晾了几天还有味",
        "拉链很快就坏了，质量太差",
        "做工粗糙，线头很多，车线不齐",
        "漏水了，根本防不住，质量问题",
        "发货的就是瑕疵品，污渍都没洗干净",
    ],
    "ND-LOGISTICS": [
        "物流太慢，等了一个多星期才到",
        "快递包装破损，里面的东西都压扁了",
        "说好三天达，拖了快一周",
        "丢件了，物流显示签收但我没收到",
        "包装简陋，快递盒都瘪了",
    ],
    "ND-SERVICE": [
        "客服响应太慢，等了两天才回复",
        "退款处理拖了一周还没到账",
        "客服态度差，问题也没解决",
        "售后客服踢皮球，不知道找谁",
    ],
    "ND-PRICE": [
        "比别家贵好多，同款便宜一半",
        "没有任何优惠，价格虚高",
        "满减门槛太高，根本用不上券",
        "双11价格比平时还贵",
    ],
    "ND-WRONGITEM": [
        "发错货了，买的A款发来的是B款",
        "少发了配件，少了一个零件",
        "发的颜色和下单的不一样",
        "漏发了礼盒包装",
    ],
    "ND-OTHER": [
        "第一次买这个牌子，不知道好不好用，先评一下",
        "宝贝很可爱，物流也快，五星好评",
        "还没用呢，先来占个坑",
        "跟卖家沟通很愉快，服务态度好",
    ],
}

ND_LABEL = {
    "ND-QUALITY": "质量问题", "ND-LOGISTICS": "物流问题", "ND-SERVICE": "服务问题",
    "ND-PRICE": "价格问题", "ND-WRONGITEM": "发错漏发", "ND-OTHER": "其他",
}

# 退货非本域一级原因
RET_ND_REASONS = {
    "质量问题": ["起球/脱线", "异味/脏污", "功能失效", "做工缺陷", "材质破损"],
    "物流问题": ["运输破损", "延误超期", "丢件", "包装受潮"],
    "效期/临期": ["临期/过期", "效期标注不清"],
    "发错货/漏发": ["发错SKU", "漏发配件", "颜色发错"],
    "主观退货": ["不想要了", "拍错后放弃", "使用后不喜欢"],
    "其他": ["重复下单", "赠品不符", "发票问题"],
}
# 退货本域一级原因 → 二级原因（由主题决定）
RET_DOMAIN_L1 = {
    "T-SIZE-NUM": ("尺码偏差", "码数标注与实物不符"),
    "T-SIZE-REF": ("尺码偏差", "尺码参照信息不足"),
    "T-FABRIC": ("描述与实物不符", "面料成分宣称不实"),
    "T-IMAGE-COLOR": ("图片与实物色差不符", "图片呈现与实物色差"),
    "T-CHANNEL": ("尺码偏差", "跨渠道码数口径不一致"),
    "T-PARAM": ("描述与实物不符", "规格参数描述不符"),
}

# 工单非本域问题类型
TK_ND_TYPES = {
    "物流查询": ["包裹到哪了", "物流显示异常", "派送进度咨询"],
    "退款进度咨询": ["退款什么时候到账", "退货退款进度", "退款金额疑问"],
    "发票与凭证": ["开发票", "补开发票", "订单凭证下载"],
    "产品使用咨询": ["怎么清洗", "使用方法咨询", "保养说明"],
    "订单与账号问题": ["修改收货地址", "订单取消", "账号登录问题"],
    "其他": ["合作咨询", "售后政策咨询", "其他杂项"],
}
# 工单本域问题类型（由主题决定）
TK_DOMAIN_TYPE = {
    "T-SIZE-NUM": ["尺码咨询", "尺码退换诉求"],
    "T-SIZE-REF": ["尺码咨询", "描述与实物咨询"],
    "T-FABRIC": ["描述与实物咨询", "描述不符投诉"],
    "T-IMAGE-COLOR": ["色差与图片投诉", "描述与实物咨询"],
    "T-CHANNEL": ["尺码咨询", "描述不符投诉"],
    "T-PARAM": ["描述与实物咨询", "描述不符投诉"],
}
TK_DOMAIN_TYPES = {"尺码咨询", "尺码退换诉求", "描述与实物咨询", "描述不符投诉", "色差与图片投诉"}
RET_DOMAIN_L1S = {"尺码偏差", "描述与实物不符", "图片与实物色差不符"}

# ============================================================
# 四、生成三源 VOC 记录
# ============================================================
def pick_channel(sku):
    return rng.choices(sku["channels"], weights=[CH_WEIGHT[c] for c in sku["channels"]])[0]


def rand_day():
    return f"2026-02-{rng.randint(1, 28):02d}"


def build_domain_pair():
    """按簇权重抽样 (sku_idx, theme)，返回保证 resolve(theme, sku.de)==cluster。"""
    # 簇权重（目标占比，实际由样本数体现）
    cl = rng.choices(
        ["RC-1", "RC-2", "RC-3", "RC-4", "RC-5", "RC-9"],
        weights=[27, 25, 17, 16, 10, 5])[0]
    cands = []
    for i, s in enumerate(SKUS):
        for th in THEME_CHAIN:
            if resolve_cluster(th, s["de"]) == cl:
                cands.append((i, th, s["weight"] * (1.6 if s["de"] else 0.5)))
    if not cands:
        return build_domain_pair()
    tot = sum(w for _, _, w in cands)
    x = rng.random() * tot
    for i, th, w in cands:
        x -= w
        if x <= 0:
            return i, th, cl
    return cands[-1][0], cands[-1][1], cl


# ---------- 附件01 差评评论 ----------
def gen_reviews():
    rows = []
    domain_rows = []
    N = 1500
    n_domain_target = 705
    idx = 0
    # 先生成本域
    for _ in range(n_domain_target):
        si, th, cl = build_domain_pair()
        sku = SKUS[si]
        text = THEME_TEXT_FN[th](sku)
        # 自检：必须命中本域词典且子主题一致
        assert is_domain_text(text), f"domain text miss D1: {text}"
        assert classify_theme(text) == th, f"theme mismatch {classify_theme(text)} != {th}: {text}"
        assert resolve_cluster(th, sku["de"]) == cl
        idx += 1
        rid = f"RV-202602-{idx:05d}"
        ch = pick_channel(sku)
        star = rng.choice([1, 1, 1, 2, 2, 3])
        helpful = int(min(180, max(0, rng.expovariate(1 / 18))))
        buyer = rng.choices(["Verified Purchase", "非Verified", "老客回购", "首次购买"],
                            weights=[62, 18, 12, 8])[0]
        has_img = "是" if rng.random() < 0.38 else "否"
        # 平台初筛标签（含噪声）
        label_pool = [THEME_NAME[th], "尺码问题", "描述不符", "图片色差", "面料问题",
                      "物流问题", "质量问题", "服务问题", "其他"]
        label = THEME_NAME[th] if rng.random() < 0.82 else pick(label_pool)
        rec = dict(src="差评", rid=rid, date=rand_day(), ch=ch, sku=sku["sku"], star=star,
                   text=text, label=label, helpful=helpful, buyer=buyer, has_img=has_img,
                   theme=th, cluster=cl)
        domain_rows.append(rec)
    # 非本域
    n_nd = N - n_domain_target
    for _ in range(n_nd):
        nd = pick(list(ND_THEMES.keys()))
        text = pick(ND_THEMES[nd])
        assert not is_domain_text(text), f"non-domain text hits D1: {text}"
        idx += 1
        rid = f"RV-202602-{idx:05d}"
        sku = SKUS[rng.choices(range(len(SKUS)), weights=[s["weight"] for s in SKUS])[0]]
        ch = pick_channel(sku)
        star = rng.choice([1, 1, 2, 2, 3])
        helpful = int(min(120, max(0, rng.expovariate(1 / 15))))
        buyer = rng.choices(["Verified Purchase", "非Verified", "老客回购", "首次购买"],
                            weights=[62, 18, 12, 8])[0]
        has_img = "是" if rng.random() < 0.30 else "否"
        rec = dict(src="差评", rid=rid, date=rand_day(), ch=ch, sku=sku["sku"], star=star,
                   text=text, label=ND_LABEL[nd], helpful=helpful, buyer=buyer, has_img=has_img,
                   theme=None, cluster=None)
        rows.append(rec)
    all_rows = domain_rows + rows
    rng.shuffle(all_rows)
    return all_rows, domain_rows


# ---------- 附件02 退货退款 ----------
def gen_returns():
    rows = []
    domain_rows = []
    N = 2400
    n_domain_target = 600
    idx = 0
    for _ in range(n_domain_target):
        si, th, cl = build_domain_pair()
        sku = SKUS[si]
        text = THEME_TEXT_FN[th](sku)
        # 退货说明用变体文案（避免与评论完全重复）
        text = "退货原因：" + text
        assert is_domain_text(text)
        assert classify_theme(text) == th, f"ret theme mismatch {classify_theme(text)} != {th}: {text}"
        l1, l2 = RET_DOMAIN_L1[th]
        idx += 1
        rid = f"RT-202602-{idx:05d}"
        ch = pick_channel(sku)
        order_amt = round(rng.uniform(89, 1299), 2)
        refund_amt = round(order_amt * rng.uniform(0.72, 1.0), 2)
        status = rng.choices(["已退款", "退货在途", "换货处理中", "已拒绝"], weights=[78, 10, 8, 4])[0]
        exchange = "是" if rng.random() < 0.12 else "否"
        cs_touch = "是" if rng.random() < 0.55 else "否"
        rec = dict(src="退货", rid=rid, date=rand_day(), ch=ch, sku=sku["sku"],
                   order_amt=order_amt, refund_amt=refund_amt, l1=l1, l2=l2, text=text,
                   status=status, exchange=exchange, cs=cs_touch,
                   theme=th, cluster=cl)
        domain_rows.append(rec)
    n_nd = N - n_domain_target
    for _ in range(n_nd):
        l1 = pick(list(RET_ND_REASONS.keys()))
        l2 = pick(RET_ND_REASONS[l1])
        nd_text = pick(ND_THEMES["ND-QUALITY"] if l1 == "质量问题" else
                       ND_THEMES["ND-LOGISTICS"] if l1 == "物流问题" else
                       ND_THEMES["ND-WRONGITEM"] if l1 == "发错货/漏发" else
                       ND_THEMES["ND-OTHER"])
        text = f"退货原因：{l2}；{nd_text}"
        assert not is_domain_text(text), f"non-domain ret hits D1: {text}"
        idx += 1
        rid = f"RT-202602-{idx:05d}"
        sku = SKUS[rng.choices(range(len(SKUS)), weights=[s["weight"] for s in SKUS])[0]]
        ch = pick_channel(sku)
        order_amt = round(rng.uniform(59, 1599), 2)
        refund_amt = round(order_amt * rng.uniform(0.7, 1.0), 2)
        status = rng.choices(["已退款", "退货在途", "换货处理中", "已拒绝"], weights=[80, 9, 7, 4])[0]
        exchange = "是" if rng.random() < 0.10 else "否"
        cs_touch = "是" if rng.random() < 0.45 else "否"
        rec = dict(src="退货", rid=rid, date=rand_day(), ch=ch, sku=sku["sku"],
                   order_amt=order_amt, refund_amt=refund_amt, l1=l1, l2=l2, text=text,
                   status=status, exchange=exchange, cs=cs_touch,
                   theme=None, cluster=None)
        rows.append(rec)
    all_rows = domain_rows + rows
    rng.shuffle(all_rows)
    return all_rows, domain_rows


# ---------- 附件03 客服工单 ----------
def gen_tickets():
    rows = []
    domain_rows = []
    N = 1500
    n_domain_target = 405
    idx = 0
    for _ in range(n_domain_target):
        si, th, cl = build_domain_pair()
        sku = SKUS[si]
        text = "工单摘要：" + THEME_TEXT_FN[th](sku)
        assert is_domain_text(text)
        assert classify_theme(text) == th, f"tk theme mismatch {classify_theme(text)} != {th}: {text}"
        # 约8%工单无SKU关联（售前咨询/未指明商品）→ RC-9
        no_sku = rng.random() < 0.08
        tk_type = pick(TK_DOMAIN_TYPE[th])
        idx += 1
        rid = f"TK-202602-{idx:05d}"
        ch = pick_channel(sku)
        sku_code = "" if no_sku else sku["sku"]
        first_min = int(rng.expovariate(1 / 42)) + 3
        solve_h = round(rng.uniform(0.4, 26.0), 1)
        escalate = "是" if rng.random() < 0.16 else "否"
        csat = rng.choices([1, 2, 3, 4, 5], weights=[14, 22, 26, 22, 16])[0]
        close_how = rng.choices(["已解决", "已关闭", "升级处理中", "待客户回复"], weights=[70, 15, 8, 7])[0]
        final_cluster = "RC-9" if no_sku else cl
        rec = dict(src="工单", rid=rid, date=rand_day(), ch=ch, sku=sku_code,
                   ttype=tk_type, text=text, first_min=first_min, solve_h=solve_h,
                   esc=escalate, csat=csat, close=close_how,
                   theme=th, cluster=final_cluster)
        domain_rows.append(rec)
    n_nd = N - n_domain_target
    for _ in range(n_nd):
        ttype = pick(list(TK_ND_TYPES.keys()))
        nd_text = pick(TK_ND_TYPES[ttype])
        text = f"工单摘要：{nd_text}"
        assert not is_domain_text(text), f"non-domain tk hits D1: {text}"
        idx += 1
        rid = f"TK-202602-{idx:05d}"
        sku = SKUS[rng.choices(range(len(SKUS)), weights=[s["weight"] for s in SKUS])[0]]
        ch = pick_channel(sku)
        sku_code = sku["sku"] if rng.random() < 0.55 else ""
        first_min = int(rng.expovariate(1 / 38)) + 2
        solve_h = round(rng.uniform(0.3, 20.0), 1)
        escalate = "是" if rng.random() < 0.08 else "否"
        csat = rng.choices([1, 2, 3, 4, 5], weights=[8, 14, 28, 30, 20])[0]
        close_how = rng.choices(["已解决", "已关闭", "升级处理中", "待客户回复"], weights=[76, 14, 5, 5])[0]
        rec = dict(src="工单", rid=rid, date=rand_day(), ch=ch, sku=sku_code,
                   ttype=ttype, text=text, first_min=first_min, solve_h=solve_h,
                   esc=escalate, csat=csat, close=close_how,
                   theme=None, cluster=None)
        rows.append(rec)
    all_rows = domain_rows + rows
    rng.shuffle(all_rows)
    return all_rows, domain_rows


print("generating VOC records...")
REV_ALL, REV_DOM = gen_reviews()
RET_ALL, RET_DOM = gen_returns()
TK_ALL, TK_DOM = gen_tickets()
DOMAIN_ALL = REV_DOM + RET_DOM + TK_DOM
print(f"reviews={len(REV_ALL)} domain={len(REV_DOM)}; returns={len(RET_ALL)} domain={len(RET_DOM)}; tickets={len(TK_ALL)} domain={len(TK_DOM)}")

# ============================================================
# 五、聚合统计（簇/SKU/供应商/渠道/主题）
# ============================================================
def cluster_stats():
    stats = {}
    for cl in CLUSTERS:
        recs = [r for r in DOMAIN_ALL if r["cluster"] == cl]
        stats[cl] = {
            "review": sum(1 for r in recs if r["src"] == "差评"),
            "return": sum(1 for r in recs if r["src"] == "退货"),
            "ticket": sum(1 for r in recs if r["src"] == "工单"),
            "total": len(recs),
            "refund_cny": round(sum(r.get("refund_amt", 0) for r in recs if r["src"] == "退货"), 2),
            "skus": sorted({r["sku"] for r in recs if r["sku"]}),
            "suppliers": sorted({SKU_BY_CODE[r["sku"]]["sup"] for r in recs if r["sku"]}),
            "themes": sorted({r["theme"] for r in recs if r["theme"]}),
        }
    return stats


CL_STATS = cluster_stats()
DOM_TOTAL = len(DOMAIN_ALL)
ALL_VOC = len(REV_ALL) + len(RET_ALL) + len(TK_ALL)

# SKU 级聚合
sku_agg = {}
for s in SKUS:
    code = s["sku"]
    dom_recs = [r for r in DOMAIN_ALL if r["sku"] == code]
    sku_agg[code] = {
        "review_dom": sum(1 for r in dom_recs if r["src"] == "差评"),
        "return_dom": sum(1 for r in dom_recs if r["src"] == "退货"),
        "ticket_dom": sum(1 for r in dom_recs if r["src"] == "工单"),
        "dom_total": len(dom_recs),
        "ret_all": sum(1 for r in RET_ALL if r["sku"] == code),
        "tk_all": sum(1 for r in TK_ALL if r["sku"] == code),
        "rv_all": sum(1 for r in REV_ALL if r["sku"] == code),
        "refund_dom": round(sum(r.get("refund_amt", 0) for r in dom_recs if r["src"] == "退货"), 2),
        "clusters": defaultdict(int),
    }
    for r in dom_recs:
        sku_agg[code]["clusters"][r["cluster"]] += 1

# SKU 订单数/评价总数（参数，保证分母>分子）
for s in SKUS:
    code = s["sku"]
    w = s["weight"]
    agg = sku_agg[code]
    # 2月订单数：热度加权，覆盖退货量
    s["orders_feb"] = int(round(w * rng.uniform(2600, 4200), -1))
    s["orders_jan"] = int(round(s["orders_feb"] * rng.uniform(0.90, 1.10), -1))
    # 2月评价总数：覆盖该SKU全部低分评论数
    need = agg["rv_all"]
    s["reviews_feb"] = int(round(need * rng.uniform(5.5, 9.5) + w * 120, -1))
    s["reviews_jan"] = int(round(s["reviews_feb"] * rng.uniform(0.92, 1.08), -1))
    assert s["reviews_feb"] >= need, f"{code} reviews_feb < review count"
    # 1月本域基线（由2月实际数回推，体现2月恶化）
    s["jan_dom_neg"] = int(round(agg["review_dom"] * rng.uniform(0.52, 0.78)))
    s["jan_dom_ret"] = int(round(agg["return_dom"] * rng.uniform(0.55, 0.80)))

# 全渠道工单总量参数（附件05口径）
TOTAL_TICKETS_FEB = 18642
TOTAL_ORDERS_FEB = sum(s["orders_feb"] for s in SKUS)
TOTAL_REVIEWS_FEB = sum(s["reviews_feb"] for s in SKUS)

# ============================================================
# 六、写入 attachments/ 5份工作簿
# ============================================================
def new_wb(title, note, ncol):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "明细"
    write_title(ws, title, ncol)
    put_note(ws, 2, note, ncol)
    return wb, ws


def save_att(wb, name):
    path = os.path.join(ATT, name)
    wb.save(path)
    return path, os.path.getsize(path)


# ---- 附件01 ----
wb1, ws1 = new_wb(
    "棉朵BloomBaby 2026年2月全渠道低分评论明细（1-3星，VOC工作台多语种归一中文译文口径）",
    f"窗口：{WIN_START}~{WIN_END} | 渠道：14个全渠道 | 记录{len(REV_ALL)}条 | "
    "文本已由VOC工作台完成多语种归一译文；『平台初筛标签』为平台侧标注存在噪声，以附件05词典为准。", 11)
h1 = ["评论ID", "日期", "渠道", "SKU编码", "星级", "评论文本（中文译文）", "平台初筛标签",
      "有用数", "买家类型", "是否含图", "评论原文语种"]
rows1 = []
for r in REV_ALL:
    lang = "中文" if r["ch"] in ("天猫官方旗舰店", "京东自营", "京东POP", "微信小程序私域", "O2O即时零售") else pick(["EN", "EN", "DE", "JA", "ES", "EN-GB"])
    rows1.append([r["rid"], r["date"], r["ch"], r["sku"], r["star"], r["text"], r["label"],
                  r["helpful"], r["buyer"], r["has_img"], lang])
write_sheet_table(ws1, 3, h1, rows1, widths=[15, 11, 16, 11, 6, 62, 12, 8, 12, 8, 12],
                  fmts={5: "0", 8: "0"})
sz1 = save_att(wb1, "附件01_2026年2月全渠道低分评论明细.xlsx")

# ---- 附件02 ----
wb2, ws2 = new_wb(
    "棉朵BloomBaby 2026年2月全渠道退货退款明细（退款金额已折算CNY）",
    f"窗口：{WIN_START}~{WIN_END} | 退货{len(RET_ALL)}单 | 金额口径：CNY（跨境已按2026-02平均汇率折算，USD/CNY=7.10、EUR/CNY=7.80、JPY/CNY=0.048、MXN/CNY=0.41）", 12)
h2 = ["退货ID", "日期", "渠道", "SKU编码", "订单金额(CNY)", "退款金额(CNY)", "一级原因", "二级原因",
      "退货说明", "退货状态", "是否换货", "客服介入"]
rows2 = []
for r in RET_ALL:
    rows2.append([r["rid"], r["date"], r["ch"], r["sku"], r["order_amt"], r["refund_amt"],
                  r["l1"], r["l2"], r["text"], r["status"], r["exchange"], r["cs"]])
write_sheet_table(ws2, 3, h2, rows2, widths=[15, 11, 16, 11, 13, 13, 16, 18, 55, 12, 9, 9],
                  fmts={5: "#,##0.00", 6: "#,##0.00"})
sz2 = save_att(wb2, "附件02_2026年2月退货退款明细.xlsx")

# ---- 附件03 ----
wb3, ws3 = new_wb(
    "棉朵BloomBaby 2026年2月全渠道客服工单明细（含售前/售后全类型）",
    f"窗口：{WIN_START}~{WIN_END} | 工单{len(TK_ALL)}件 | SKU编码为空=售前咨询或未关联具体商品", 12)
h3 = ["工单ID", "日期", "渠道", "SKU编码", "问题类型", "工单摘要", "首响(分钟)", "解决时长(小时)",
      "是否升级", "CSAT评分", "结案方式"]
rows3 = []
for r in TK_ALL:
    rows3.append([r["rid"], r["date"], r["ch"], r["sku"] or "（未关联）", r["ttype"], r["text"],
                  r["first_min"], r["solve_h"], r["esc"], r["csat"], r["close"]])
write_sheet_table(ws3, 3, h3, rows3, widths=[15, 11, 16, 11, 15, 55, 10, 12, 9, 9, 12],
                  fmts={7: "0", 8: "0.0", 10: "0"})
sz3 = save_att(wb3, "附件03_2026年2月客服工单明细.xlsx")

# ---- 附件04 SKU×供应商×详情页要素台账 ----
wb4 = openpyxl.Workbook()
ws4a = wb4.active
ws4a.title = "SKU要素台账"
write_title(ws4a, "棉朵BloomBaby 2026年2月 VOC涉及SKU×供应商×详情页要素台账", 22)
put_note(ws4a, 2, f"窗口：{WIN_START}~{WIN_END} | SKU池{len(SKUS)}个（覆盖14渠道动销TOP SKU） | "
        "本表为原始事实字段，缺陷要素判定规则见附件05", 22)
h4 = ["SKU编码", "品名", "类目", "供应商编码", "供应商名称", "在售渠道数", "在售渠道",
      "实物版本", "最近换版日期", "详情页版本", "详情页最近更新", "尺码表版本", "尺码表核验状态", "尺码表核验备注",
      "面料宣称摘要", "面料实测核验", "面料核验备注", "实物对比图状态", "对比图备注",
      "身高体重对照表", "渠道尺码口径", "渠道口径备注",
      "2026-01订单数", "2026-02订单数", "2026-01评价总数", "2026-02评价总数",
      "2026-02全原因退货数", "2026-02全类型工单数"]
rows4 = []
for s in SKUS:
    rows4.append([
        s["sku"], s["name"], s["cat"], s["sup"], SUPPLIERS[s["sup"]], len(s["channels"]),
        "；".join(s["channels"]),
        s["ver"][0], s["ver"][1], f"LP-{s['ver'][0]}-2026", s["lp_u"], *s["size_tab"],
        *s["fab"], *s["img"], s["ref"], *s["cal"],
        s["orders_jan"], s["orders_feb"], s["reviews_jan"], s["reviews_feb"],
        sku_agg[s["sku"]]["ret_all"], sku_agg[s["sku"]]["tk_all"],
    ])
write_sheet_table(ws4a, 3, h4, rows4,
                  widths=[10, 24, 9, 10, 22, 9, 46, 9, 12, 14, 12, 11, 14, 40,
                          22, 9, 34, 12, 30, 10, 12, 40, 11, 11, 11, 11, 12, 12],
                  fmts={23: "#,##0", 24: "#,##0", 25: "#,##0", 26: "#,##0", 27: "0", 28: "0"})

ws4b = wb4.create_sheet("口径说明")
write_title(ws4b, "附件04 口径说明", 2)
notes4 = [
    ["项目", "说明"],
    ["SKU池范围", "2026年2月VOC涉及SKU池30个，覆盖14个全渠道动销TOP SKU；非全量SKU"],
    ["缺陷要素判定", "尺码表核验状态=供应商尺码对照核验异常→E-SIZE-ERR；=换版后未同步→E-SIZE-LAG；面料实测核验=不符→E-FABRIC；实物对比图状态∈{缺失,过期旧版}→E-IMAGE；渠道尺码口径=不一致→E-CHANNEL。判定规则详见附件05"],
    ["订单/评价口径", "订单数=2月全渠道成交订单数；评价总数=2月全渠道全部星级评价数（含5星），为差评率分母"],
    ["退货/工单口径", "2026-02全原因退货数/全类型工单数为该SKU全部原因/类型合计，与附件02/03可勾稽"],
    ["换版与版本", "实物版本=供应商产线版本号；详情页版本=前台展示版本；两者版本差即信息滞后证据"],
]
for i, (k, v) in enumerate(notes4):
    ws4b.cell(row=3 + i, column=1, value=k).font = HDR_FONT if i == 0 else Font(bold=True)
    ws4b.cell(row=3 + i, column=2, value=v).alignment = Alignment(wrap_text=True, vertical="top")
    ws4b.cell(row=3 + i, column=1).fill = HDR_FILL if i == 0 else PatternFill()
    ws4b.cell(row=3 + i, column=1).font = HDR_FONT if i == 0 else Font(bold=True)
autowidth(ws4b, [16, 110])
sz4 = save_att(wb4, "附件04_SKU供应商与详情页要素台账.xlsx")

# ---- 附件05 口径与聚类规则标准 ----
wb5 = openpyxl.Workbook()
ws5a = wb5.active
ws5a.title = "本域界定"
write_title(ws5a, "附件05 专项口径与聚类规则标准 —— 本域界定与数据范围", 4)
rows5a = [
    ["项目", "口径", "数值/规则", "备注"],
    ["专项名称", "2026年2月「商品描述不符/尺码偏差」类差评专项", "—", "单一问题域VOC文本下钻"],
    ["数据窗口", "VOC记录日期", f"{WIN_START} ~ {WIN_END}", "环比基线=2026-01（附件04基线列）"],
    ["VOC三源", "差评评论/退货理由/客服工单", "附件01/02/03", "三源互证是根因判定前提"],
    ["差评范围", "附件01全部1-3星评论", f"{len(REV_ALL)}条", "含非本域差评，需按词典筛选"],
    ["退货范围", "附件02全部退货退款单", f"{len(RET_ALL)}单", "本域=一级原因∈{尺码偏差,描述与实物不符,图片与实物色差不符}"],
    ["工单范围", "附件03全部客服工单", f"{len(TK_ALL)}件", "本域=问题类型∈{尺码咨询,尺码退换诉求,描述与实物咨询,描述不符投诉,色差与图片投诉}"],
    ["SKU池", "本专项涉及SKU", f"{len(SKUS)}个", "见附件04，覆盖14渠道动销TOP SKU"],
    ["渠道", "全渠道统一口径", "14个渠道", "渠道名以附件01渠道列为准"],
    ["金额口径", "退款金额", "CNY", "跨境已按2026-02平均汇率折算"],
    ["汇率锚点", "USD/CNY=7.10 EUR/CNY=7.80 JPY/CNY=0.048 MXN/CNY=0.41", "—", "折算基准"],
    ["文本口径", "VOC文本", "中文译文", "多语种已由VOC工作台归一译文，词典基于中文执行"],
    ["工单总量参数", "2026-02全渠道客服工单总量", f"{TOTAL_TICKETS_FEB}件", "工单占比分母"],
    ["订单总量参数", "SKU池2026-02订单总量", f"{TOTAL_ORDERS_FEB:,}单", "=附件04订单数合计"],
    ["评价总量参数", "SKU池2026-02评价总量", f"{TOTAL_REVIEWS_FEB:,}条", "=附件04评价数合计，差评率分母"],
]
write_sheet_table(ws5a, 3, rows5a[0], rows5a[1:], widths=[14, 30, 40, 40])
autowidth(ws5a, [14, 30, 40, 40])

ws5b = wb5.create_sheet("聚类词典")
write_title(ws5b, "VOC文本聚类词典（D1本域词 + D2子主题词）", 4)
rows5b = [["层级", "编码", "名称", "关键词（命中任一即归入）"]]
rows5b.append(["D1本域词", "D1", "本域候选词", "、".join(D1_KEYWORDS)])
for th in THEME_PRIORITY:
    rows5b.append(["D2子主题", th, THEME_NAME[th], "、".join(THEME_KEYWORDS[th])])
rows5b.append(["匹配规则", "—", "子主题判定", "文本按优先级 T-CHANNEL→T-SIZE-REF→T-SIZE-NUM→T-FABRIC→T-IMAGE-COLOR→T-PARAM 取首个命中子主题；D1命中但D2未命中者不计入本域"])
rows5b.append(["非本域", "ND", "排除项", "质量/物流/客服响应/价格/发错漏发/使用咨询等不命中D1词典的差评与工单"])
write_sheet_table(ws5b, 3, rows5b[0], rows5b[1:], widths=[10, 10, 22, 120])
for rr in range(4, 4 + len(rows5b) - 1):
    ws5b.row_dimensions[rr].height = 60

ws5c = wb5.create_sheet("缺陷要素与簇映射")
write_title(ws5c, "缺陷要素判定与根因簇映射规则", 5)
rows5c = [
    ["缺陷要素", "判定来源（附件04字段）", "判定条件", "对应根因簇", "说明"],
    ["E-SIZE-ERR", "尺码表核验状态", "=供应商尺码对照核验异常", "RC-1", "供应商尺码对照表失真"],
    ["E-SIZE-LAG", "尺码表核验状态", "=换版后未同步", "RC-2", "详情页尺码表/规格参数滞后"],
    ["E-FABRIC", "面料实测核验", "=不符", "RC-3", "面料成分/功能宣称与实物不符"],
    ["E-IMAGE", "实物对比图状态", "∈{缺失, 过期旧版}", "RC-4", "对比图缺失/过期或参照信息缺失"],
    ["E-CHANNEL", "渠道尺码口径", "=不一致", "RC-5", "跨渠道尺码口径无统一换算"],
]
write_sheet_table(ws5c, 3, rows5c[0], rows5c[1:], widths=[12, 18, 26, 10, 40])
ws5c.cell(row=10, column=1, value="子主题→簇判定链（按优先级取首个命中缺陷要素）").font = SECT_FONT
rows5c2 = [
    ["子主题", "判定链（缺陷要素→簇）", "未命中缺陷要素时", "备注"],
    ["T-SIZE-NUM 尺码标注类", "E-SIZE-ERR→RC-1；否则E-SIZE-LAG→RC-2；否则E-CHANNEL→RC-5；否则E-IMAGE→RC-4", "RC-9", "直接要素优先"],
    ["T-SIZE-REF 参照缺失类", "E-IMAGE→RC-4；否则E-SIZE-LAG→RC-2", "RC-9", "参照信息归属对比图/尺码表要素"],
    ["T-FABRIC 面料功效类", "E-FABRIC→RC-3", "RC-9", ""],
    ["T-IMAGE-COLOR 图片色差类", "E-IMAGE→RC-4", "RC-9", ""],
    ["T-CHANNEL 渠道口径类", "E-CHANNEL→RC-5", "RC-9", ""],
    ["T-PARAM 规格参数类", "E-SIZE-LAG→RC-2；否则E-SIZE-ERR→RC-1", "RC-9", ""],
]
write_sheet_table(ws5c, 11, rows5c2[0], rows5c2[1:], widths=[20, 62, 12, 30])
ws5c.cell(row=19, column=1, value="RC-9 归集规则").font = SECT_FONT
put_note(ws5c, 20, "①SKU无任何命中缺陷要素（对照组SKU上的本域文本）；②工单SKU编码为空（售前咨询/未关联商品）；③文本子主题与SKU缺陷要素不匹配的边界案例。RC-9须人工复核，不计入五大根因簇。", 5)

ws5d = wb5.create_sheet("指标口径与验收")
write_title(ws5d, "指标口径、根因簇判定阈值与验收标准", 4)
rows5d = [
    ["指标", "公式/口径", "分母", "备注"],
    ["本域差评数", "附件01文本命中D1且D2子主题", "—", "排除非本域差评"],
    ["本域退货数", "附件02一级原因∈{尺码偏差,描述与实物不符,图片与实物色差不符}", "—", ""],
    ["本域工单数", "附件03问题类型∈本域5类", "—", ""],
    ["专项差评率", "本域差评数 / SKU池评价总数", "附件04『2026-02评价总数』合计", "全渠道汇总口径"],
    ["本域退货率", "本域退货数 / SKU池订单数", "附件04『2026-02订单数』合计", "全渠道汇总口径"],
    ["工单占比", "本域工单数 / 全渠道工单总量", "18,642件（上方参数）", "参数见本域界定"],
    ["退款影响", "Σ本域退货退款金额(CNY)", "—", "按根因簇分摊"],
    ["簇占比", "簇VOC合计 / 本域VOC合计", "本域VOC合计", "分母须标注"],
    ["三源互证", "同一簇在差评/退货/工单≥2源出现", "—", "单源簇须降级为待核"],
]
write_sheet_table(ws5d, 3, rows5d[0], rows5d[1:], widths=[14, 52, 30, 36])
ws5d.cell(row=14, column=1, value="验收标准（AC）").font = SECT_FONT
rows5d2 = [
    ["AC-01", "本域筛选须同时覆盖三源：差评按D1+D2词典、退货按一级原因码、工单按问题类型码，缺一不可"],
    ["AC-02", "根因簇归属须走『子主题×SKU缺陷要素』判定链，不得仅凭评论文本罗列"],
    ["AC-03", "每个根因簇须给出≥2个VOC来源的互证计数（差评/退货/工单）"],
    ["AC-04", "5Why根因链每簇不少于4层，且末层须落到可治理的流程/机制缺陷"],
    ["AC-05", "证据链须引用附件编号+记录量级+典型记录ID/摘录，不得空泛"],
    ["AC-06", "纠正措施每条须含责任部门+验收KPI+时限三要素"],
    ["AC-07", "差评率/退货率/工单占比/退款金额分母口径与本表一致"],
    ["AC-08", "RC-9待核簇须单独说明归集原因，不得并入五大根因簇"],
]
write_sheet_table(ws5d, 15, ["编号", "验收标准"], rows5d2, widths=[8, 110])
sz5 = save_att(wb5, "附件05_专项口径与聚类规则标准.xlsx")

print("attachments done:", sz1, sz2, sz3, sz4, sz5)

# ============================================================
# 七、deliverable 多Sheet工作簿（含真实公式+缓存值）
# ============================================================
wb_del = openpyxl.Workbook()
fcache = {}
DETAIL_SHEET = "簇归属明细"

# Sheet: 簇归属明细（全部本域VOC记录）
wsd = wb_del.active
wsd.title = DETAIL_SHEET
write_title(wsd, "本域VOC记录·根因簇归属明细（差评/退货/工单三源，判定链=附件05）", 10)
put_note(wsd, 2, f"窗口：{WIN_START}~{WIN_END} | 本域记录{len(DOMAIN_ALL)}条 | "
        "子主题=词典命中结果；根因簇=子主题×SKU缺陷要素判定链结果；SKU为空=售前/未关联", 10)
hd = ["来源", "记录ID", "日期", "渠道", "SKU编码", "子主题", "命中缺陷要素", "根因簇",
      "退款金额(CNY)", "问题摘要"]
rowsd = []
for r in DOMAIN_ALL:
    sku = SKU_BY_CODE.get(r["sku"]) if r["sku"] else None
    hit_el = ""
    if sku is not None and r["theme"]:
        for el, cl in THEME_CHAIN[r["theme"]]:
            if el in sku["de"]:
                hit_el = el
                break
        else:
            hit_el = "（无命中→RC-9）"
    elif r["theme"] and r["sku"] == "":
        hit_el = "（SKU未关联→RC-9）"
    summary = r["text"].replace("退货原因：", "").replace("工单摘要：", "")[:60]
    rowsd.append([r["src"], r["rid"], r["date"], r["ch"], r["sku"] or "（未关联）", r["theme"] or "—",
                  hit_el or "—", r["cluster"], r.get("refund_amt", 0) if r["src"] == "退货" else "",
                  summary])
write_sheet_table(wsd, 3, hd, rowsd,
                  widths=[8, 15, 11, 16, 11, 14, 18, 8, 14, 60],
                  fmts={9: "#,##0.00"}, freeze=True)
DET_LAST = 3 + len(rowsd)

# Sheet: VOC聚类总览
wsc = wb_del.create_sheet("VOC聚类总览")
write_title(wsc, "根因簇聚类总览（本域VOC三源计数与量化占比）", 11)
put_note(wsc, 2, "簇占比分母=本域VOC合计；三源互证=差评/退货/工单≥2源；单源簇降级待核", 11)
hc = ["根因簇", "根因簇名称", "对应缺陷要素", "主责环节", "差评数", "退货数", "工单数", "VOC合计",
      "簇占比", "退款金额(CNY)", "主责供应商/典型SKU"]
rows_c = []
for cl in ["RC-1", "RC-2", "RC-3", "RC-4", "RC-5", "RC-9"]:
    st = CL_STATS[cl]
    meta = CLUSTERS[cl]
    sup_txt = "、".join(SUPPLIERS[s] for s in sorted({SKU_BY_CODE[c]["sup"] for c in st["skus"]})) or "—"
    top_sku = max(st["skus"], key=lambda c: sku_agg[c]["dom_total"]) if st["skus"] else "—"
    rows_c.append([
        cl, meta["name"], "、".join(meta["elements"]) or "—", meta["owner"],
        (f'=COUNTIFS({DETAIL_SHEET}!$H$4:$H${DET_LAST},A{4 + len(rows_c)},{DETAIL_SHEET}!$A$4:$A${DET_LAST},"差评")', st["review"]),
        (f'=COUNTIFS({DETAIL_SHEET}!$H$4:$H${DET_LAST},A{4 + len(rows_c)},{DETAIL_SHEET}!$A$4:$A${DET_LAST},"退货")', st["return"]),
        (f'=COUNTIFS({DETAIL_SHEET}!$H$4:$H${DET_LAST},A{4 + len(rows_c)},{DETAIL_SHEET}!$A$4:$A${DET_LAST},"工单")', st["ticket"]),
        (f'=SUM(E{4 + len(rows_c)}:G{4 + len(rows_c)})', st["total"]),
        (f'=H{4 + len(rows_c)}/$H$10', st["total"] / DOM_TOTAL),
        (f'=SUMIF({DETAIL_SHEET}!$H$4:$H${DET_LAST},A{4 + len(rows_c)},{DETAIL_SHEET}!$I$4:$I${DET_LAST})', st["refund_cny"]),
        f"{sup_txt}｜{top_sku}",
    ])
# 合计行
rr_total = 4 + len(rows_c)
rows_c.append([
    "合计", "本域VOC合计", "—", "—",
    (f'=SUM(E4:E{rr_total - 1})', sum(CL_STATS[c]["review"] for c in CL_STATS)),
    (f'=SUM(F4:F{rr_total - 1})', sum(CL_STATS[c]["return"] for c in CL_STATS)),
    (f'=SUM(G4:G{rr_total - 1})', sum(CL_STATS[c]["ticket"] for c in CL_STATS)),
    (f'=SUM(H4:H{rr_total - 1})', DOM_TOTAL),
    (f'=SUM(I4:I{rr_total - 1})', 1.0),
    (f'=SUM(J4:J{rr_total - 1})', sum(CL_STATS[c]["refund_cny"] for c in CL_STATS)),
    "三源合计",
])
end_c = write_sheet_table(wsc, 3, hc, rows_c,
                          widths=[9, 30, 16, 20, 9, 9, 9, 9, 9, 15, 40],
                          fmts={5: "0", 6: "0", 7: "0", 8: "0", 9: "0.0%", 10: "#,##0.00"},
                          bold_last=True, formula_cache=fcache, sheet_name="VOC聚类总览", freeze=True,
                          cluster_col=1)
# 修正合计行 E 列公式（写复杂了，直接重写该行E公式为SUM）
# （在write_sheet_table已写入，改为在下方直接处理：合计行第5列用SUM）
# 简化：直接定位最后一行
last_row = end_c
wsc.cell(row=last_row, column=5).value = f"=SUM(E4:E{last_row - 1})"
wsc.cell(row=last_row, column=6).value = f"=SUM(F4:F{last_row - 1})"
wsc.cell(row=last_row, column=7).value = f"=SUM(G4:G{last_row - 1})"
wsc.cell(row=last_row, column=8).value = f"=SUM(H4:H{last_row - 1})"
wsc.cell(row=last_row, column=9).value = f"=SUM(I4:I{last_row - 1})"
wsc.cell(row=last_row, column=10).value = f"=SUM(J4:J{last_row - 1})"
# 刷新缓存值
fcache[("VOC聚类总览", f"E{last_row}")] = sum(CL_STATS[c]["review"] for c in CL_STATS)
fcache[("VOC聚类总览", f"F{last_row}")] = sum(CL_STATS[c]["return"] for c in CL_STATS)
fcache[("VOC聚类总览", f"G{last_row}")] = sum(CL_STATS[c]["ticket"] for c in CL_STATS)
fcache[("VOC聚类总览", f"H{last_row}")] = DOM_TOTAL
fcache[("VOC聚类总览", f"I{last_row}")] = 1.0
fcache[("VOC聚类总览", f"J{last_row}")] = sum(CL_STATS[c]["refund_cny"] for c in CL_STATS)

# Sheet: SKU×供应商×详情页要素下钻
wss = wb_del.create_sheet("SKU供应商下钻")
write_title(wss, "SKU×供应商×详情页要素下钻（按本域VOC量排序）", 17)
put_note(wss, 2, "差评率=本域差评数/2月评价总数；本域退货率=本域退货数/2月订单数；归属簇=该SKU本域VOC最多的簇", 17)
hs = ["SKU编码", "品名", "类目", "供应商", "缺陷要素", "在售渠道数", "差评数(本域)", "退货数(本域)",
      "工单数(本域)", "本域VOC合计", "簇分布", "主归属簇", "专项差评率", "本域退货率",
      "2月订单数", "2月评价总数", "退款金额(CNY)", "环比1月本域差评"]
# SKU按本域VOC降序
sku_sorted = sorted(SKUS, key=lambda s: -sku_agg[s["sku"]]["dom_total"])
rows_s = []
for s in sku_sorted:
    code = s["sku"]
    agg = sku_agg[code]
    r_idx = 4 + len(rows_s)
    cl_dist = agg["clusters"]
    cl_txt = "、".join(f"{c}×{n}" for c, n in sorted(cl_dist.items(), key=lambda x: -x[1])) or "—"
    main_cl = max(cl_dist.items(), key=lambda x: x[1])[0] if cl_dist else "—"
    de_txt = "、".join(sorted(s["de"])) or "无缺陷(对照组)"
    rows_s.append([
        code, s["name"], s["cat"], SUPPLIERS[s["sup"]], de_txt, len(s["channels"]),
        (f'=COUNTIFS({DETAIL_SHEET}!$E$4:$E${DET_LAST},A{r_idx},{DETAIL_SHEET}!$A$4:$A${DET_LAST},"差评")', agg["review_dom"]),
        (f'=COUNTIFS({DETAIL_SHEET}!$E$4:$E${DET_LAST},A{r_idx},{DETAIL_SHEET}!$A$4:$A${DET_LAST},"退货")', agg["return_dom"]),
        (f'=COUNTIFS({DETAIL_SHEET}!$E$4:$E${DET_LAST},A{r_idx},{DETAIL_SHEET}!$A$4:$A${DET_LAST},"工单")', agg["ticket_dom"]),
        (f'=SUM(G{r_idx}:I{r_idx})', agg["dom_total"]),
        cl_txt, main_cl,
        (f'=G{r_idx}/P{r_idx}', agg["review_dom"] / s["reviews_feb"]),
        (f'=H{r_idx}/O{r_idx}', agg["return_dom"] / s["orders_feb"]),
        s["orders_feb"], s["reviews_feb"], agg["refund_dom"],
        (f'=IF({s["jan_dom_neg"]}=0,"",G{r_idx}/{s["jan_dom_neg"]}-1)',
         round(agg["review_dom"] / s["jan_dom_neg"] - 1, 4) if s["jan_dom_neg"] > 0 else ""),
    ])
end_s = write_sheet_table(wss, 3, hs, rows_s,
                         widths=[10, 24, 9, 20, 18, 9, 10, 10, 10, 11, 26, 9, 10, 10, 11, 12, 14, 13],
                         fmts={7: "0", 8: "0", 9: "0", 10: "0", 13: "0.00%", 14: "0.00%",
                               15: "#,##0", 16: "#,##0", 17: "#,##0.00", 18: "0.0%"},
                         formula_cache=fcache, sheet_name="SKU供应商下钻", freeze=True)
# 合计行
last_s = end_s + 1
wss.cell(row=last_s, column=1, value="合计").font = HDR_FONT
tot_map = [
    (7, f'=SUM(G4:G{end_s})', sum(a["review_dom"] for a in sku_agg.values())),
    (8, f'=SUM(H4:H{end_s})', sum(a["return_dom"] for a in sku_agg.values())),
    (9, f'=SUM(I4:I{end_s})', sum(a["ticket_dom"] for a in sku_agg.values())),
    (10, f'=SUM(J4:J{end_s})', DOM_TOTAL),
    (17, f'=SUM(Q4:Q{end_s})', sum(a["refund_dom"] for a in sku_agg.values())),
    (15, f'=SUM(O4:O{end_s})', TOTAL_ORDERS_FEB),
    (16, f'=SUM(P4:P{end_s})', TOTAL_REVIEWS_FEB),
]
for col, f, v in tot_map:
    cell = wss.cell(row=last_s, column=col, value=f)
    cell.font = HDR_FONT
    cell.fill = TOTAL_FILL
    cell.border = THIN_BORDER
    cell.number_format = "#,##0.00" if col == 17 else ("#,##0" if col in (15, 16) else "0")
    fcache[("SKU供应商下钻", f"{get_column_letter(col)}{last_s}")] = v

# Sheet: 5Why根因链与证据链
wsy = wb_del.create_sheet("5Why根因链")
write_title(wsy, "5Why根因链与证据链（每簇：表象→Why1-5→根因→证据→纠正方向）", 9)
put_note(wsy, 2, "证据链引用附件01/02/03/04编号+记录量级；Why层数≥4；末层落到可治理机制缺陷", 9)
hy = ["根因簇", "表象（VOC原声概括）", "Why1 直接原因", "Why2 上游环节", "Why3 流程缺口",
      "Why4 管理缺口", "Why5 根因（机制层）", "证据链（附件+量级）", "纠正方向"]
WHY_ROWS = [
    ["RC-1", "'码数对不上/标的是L码实物像M码'类差评与尺码退货集中爆发",
     "详情页尺码表标注与实物不符（EU码↔月龄/码段错位）",
     "供应商2026-01换版提供的尺码对照表未经双人复核即被详情页采用",
     "换版SOP必检清单只覆盖面料成分/色牢度/包装，未把尺码对照表列为强制复核字段",
     "SKU主数据变更管理缺少尺码表联动校验节点，换版通知模板未含尺码字段",
     "商品中心SKU换版变更管理未建立尺码表强制复核与版本绑定机制",
     f"附件01本簇差评{CL_STATS['RC-1']['review']}条（例：NB-DB01'标L码偏小像M码'）；附件02尺码退货{CL_STATS['RC-1']['return']}单；附件03尺码类工单{CL_STATS['RC-1']['ticket']}件；附件04 SUP-05/SUP-06尺码表核验状态=供应商尺码对照核验异常",
     "存量SKU尺码对照表双人复核+上架前尺码表校验节点+换版SOP增列尺码字段"],
    ["RC-2", "'标6-9月穿着拖地/流速档位不符'类描述不符投诉",
     "详情页尺码表/规格参数未随2026-01换版同步（睡袋/床品/奶瓶/拉拉裤）",
     "商品运营换版上架流程未含详情页要素复核节点",
     "换版通知只覆盖实物BOM与包装，未同步详情页尺码表/流速参数清单",
     "版本管理台账未把尺码表/规格参数列为强制同步项，无版本-实物绑定校验",
     "详情页要素变更管理缺失：实物换版与内容更新无强制联动机制",
     f"附件01本簇差评{CL_STATS['RC-2']['review']}条；附件02退货{CL_STATS['RC-2']['return']}单；附件03工单{CL_STATS['RC-2']['ticket']}件；附件04 SW-01/02/03、MP-60、NB-Pull、BF-150、BS-401、HT-01尺码表核验状态=换版后未同步",
     "存量SKU详情页要素补同步+换版-详情页联动清单+要素版本与实物版本绑定校验"],
    ["RC-3", "'宣称纯棉/无硅油实测不符'类面料功效投诉",
     "详情页面料成分/功能宣称与实测不符（换代工厂BOM未更新）",
     "供应商换代工/改配方未走宣称复核流程",
     "商品宣称审核只查违禁词与绝对化用语，不核对成分检测报告一致性",
     "商品中心缺少面料宣称与检测报告绑定机制，宣称话术无实测数据支撑",
     "商品宣称管理未建立'宣称-检测-详情页'三方一致性校验",
     f"附件01本簇差评{CL_STATS['RC-3']['review']}条；附件02退货{CL_STATS['RC-3']['return']}单；附件03工单{CL_STATS['RC-3']['ticket']}件；附件04 YC-01/YC-02/PT-03/BS-300面料实测核验=不符",
     "面料宣称与检测报告绑定复核+宣称话术整改+供应商BOM核对"],
    ["RC-4", "'图片颜色不符/没有对比图不知道买多大'类投诉",
     "详情页实物对比图缺失或为旧版，尺码参照信息不足",
     "视觉物料更新依赖手工排期，未设换版后强制更新节点",
     "图片资产管理无'图片版本-实物版本'绑定校验，旧图未随换版下架",
     "内容运营排期未覆盖详情页要素完整性审查（对比图/身高体重对照）",
     "视觉物料资产管理缺失版本-实物一致性机制",
     f"附件01本簇差评{CL_STATS['RC-4']['review']}条；附件02退货{CL_STATS['RC-4']['return']}单；附件03工单{CL_STATS['RC-4']['ticket']}件；附件04 BS-401/BB-Rain/FM-02/SC-250/YC-01/BF-150对比图状态=缺失或过期旧版",
     "补拍实物对比图+身高体重对照表补齐+图片资产-实物版本绑定"],
    ["RC-5", "'各渠道码数不一致/EU码US码对不上'类跨渠道投诉",
     "同一SKU在Amazon EU/独立站/TikTok等渠道尺码标注体系不一致",
     "渠道上新模板未内置尺码换算映射，运营按渠道习惯各自标注",
     "尺码主数据无'渠道口径映射表'资产，各渠道页面独立维护",
     "上新SOP只审单渠道页面，不审跨渠道尺码一致性",
     "跨渠道商品信息治理缺失：无统一尺码口径映射与一致性审查机制",
     f"附件01本簇差评{CL_STATS['RC-5']['review']}条；附件02退货{CL_STATS['RC-5']['return']}单；附件03工单{CL_STATS['RC-5']['ticket']}件；附件04 HT-01/BB-1000/SW-60/TK-100渠道尺码口径=不一致",
     "建立跨渠道尺码口径映射表+渠道标注统一改造+上新跨渠道一致性审查节点"],
    ["RC-9", "边界案例：买家预期差异/版型个人差异/未关联SKU售前咨询",
     "VOC文本命中本域词典但SKU无对应详情页要素缺陷",
     "部分为真实产品个体差异（版型/染色批次），部分为信息不足",
     "RC-9须人工复核判定：版型差异→归供应商品控；信息不足→归RC-4",
     "VOC边界判定规则未固化，边界案例混入五大簇会稀释根因",
     "VOC分类治理缺失：缺少边界案例复核池与再归类机制",
     "VOC边界案例治理机制缺失，需建立人工复核池与词典迭代",
     f"附件01/02/03本簇合计{CL_STATS['RC-9']['total']}条（含{sum(1 for r in TK_DOM if r['cluster']=='RC-9' and not r['sku'])}件未关联SKU工单）",
     "建立RC-9人工复核池（每周）+版型差异反馈供应商+词典季度迭代"],
]
write_sheet_table(wsy, 3, hy, WHY_ROWS,
                  widths=[8, 26, 30, 30, 30, 30, 30, 52, 34],
                  cluster_col=1, freeze=True)

# Sheet: 纠正措施与验收
wsm = wb_del.create_sheet("纠正措施")
write_title(wsm, "纠正措施清单（责任部门+验收KPI+时限）", 8)
put_note(wsm, 2, "措施与根因簇一一对应；KPI为可核查量化指标；时限以2026-03为整改窗口", 8)
hm = ["措施ID", "关联根因簇", "责任部门", "具体措施", "关联SKU/供应商", "验收KPI", "时限", "预期效果"]
MEASURES = [
    ["A-01", "RC-1", "商品中心", "存量SKU尺码对照表双人复核：对SUP-05/SUP-06全部在售SKU重核EU码↔月龄/码段对照并抽检3件/款", "SH-01/YC-04/CP-01/NB-DB01/CS-200/NB-Pull；SUP-05/SUP-06", "尺码标注类差评环比下降≥50%；码数退货率≤0.8%", "2026-03-15", "消除尺码表标注失真"],
    ["A-02", "RC-1", "商品中心+供应链中心", "SKU换版SOP必检清单增列『尺码对照表』强制复核字段，上线前双人签字", "全部换版SKU", "换版单尺码表复核覆盖率100%", "2026-03-10", "防止新失真进入"],
    ["A-03", "RC-1", "供应链中心", "向SUP-05/SUP-06下发标准尺码对照表模板，换版必须随附双人复核记录", "SUP-05/SUP-06", "供应商尺码表模板签署率100%", "2026-03-31", "供应商侧前置控制"],
    ["B-01", "RC-2", "商品运营", "存量SKU详情页尺码表/规格参数补同步：SW系列、MP-60、NB-Pull、BF-150、BS-401、HT-01按实物版本重制", "8个滞后SKU", "详情页要素版本=实物版本一致率100%", "2026-03-20", "消除信息滞后"],
    ["B-02", "RC-2", "商品中心", "建立『换版-详情页联动清单』：实物换版必同步尺码表/面料参数/对比图/渠道口径四类要素", "全部在售SKU", "联动清单执行率100%", "2026-03-15", "流程固化"],
    ["B-03", "RC-2", "商品运营", "详情页要素版本号与实物版本号绑定校验，上线前系统强制比对", "全部在售SKU", "版本不一致SKU=0", "2026-04-10", "机制防复发"],
    ["C-01", "RC-3", "商品中心+质检", "面料宣称与检测报告绑定复核：YC-01/YC-02/PT-03/BS-300宣称逐条对照第三方检测报告", "4个宣称不符SKU", "宣称-检测一致率100%", "2026-03-31", "宣称合规"],
    ["C-02", "RC-3", "品牌营销中心", "详情页宣称话术整改：删除/修正无检测支撑的功效与成分宣称，改用可验证表述", "4个SKU详情页", "违规宣称词=0", "2026-03-25", "消除虚假宣传风险"],
    ["C-03", "RC-3", "供应链中心", "供应商BOM核对：YC-01换代工厂BOM与详情页宣称对齐，纳入来料检验", "SUP-02", "BOM-宣称一致率100%", "2026-03-31", "供应商侧控制"],
    ["D-01", "RC-4", "内容运营", "补拍实物对比图：BS-401铺床对比、BB-Rain现行色、FM-02尺寸对比、SC-250现行色、BF-150新奶嘴孔型", "6个图片缺陷SKU", "对比图覆盖率100%；图片-实物版本一致", "2026-03-31", "消除图片失真"],
    ["D-02", "RC-4", "商品运营", "身高体重对照表补齐：BS-401/HT-01等参照缺失SKU补身高体重/尺寸对照模块", "参照缺失SKU", "身高体重对照覆盖率100%", "2026-03-20", "消除参照缺失"],
    ["D-03", "RC-4", "品牌营销中心", "图片资产-实物版本绑定：换版SKU旧图自动标记下架，图片版本与实物版本绑定校验", "全部在售SKU", "过期图片=0", "2026-04-15", "机制防复发"],
    ["E-01", "RC-5", "海外运营中心", "建立跨渠道尺码口径映射表：HT-01/BB-1000/SW-60/TK-100统一EU/US/UK/月龄/身高体重换算", "4个口径不一致SKU", "跨渠道尺码口径一致率100%", "2026-03-31", "消除口径混乱"],
    ["E-02", "RC-5", "平台运营", "渠道尺码标注统一改造：按映射表改造Amazon EU/独立站/TikTok/天猫/京东标注", "4个SKU全渠道页面", "各渠道码数标注一致", "2026-04-15", "页面一致"],
    ["E-03", "RC-5", "商品中心", "上新SOP增列『跨渠道尺码一致性审查』节点，跨渠道新品必检", "全部新品", "审查节点执行率100%", "2026-04-01", "前置控制"],
    ["F-01", "RC-9", "VOC团队", "RC-9边界案例人工复核池：每周复核待核VOC，判定归入五大簇/版型差异/词典迭代", "RC-9全部记录", "RC-9周复核覆盖率100%；再归类率≥80%", "2026-03-31起持续", "边界治理"],
    ["F-02", "RC-9", "客服", "买家预期管理话术库：版型/染色批次差异说明话术，减少误投诉", "客服话术库", "边界类工单一次解决率≥85%", "2026-03-31", "降低无效投诉"],
]
write_sheet_table(wsm, 3, hm, MEASURES,
                  widths=[9, 10, 18, 56, 30, 34, 14, 22],
                  cluster_col=2, freeze=True)

# Sheet: 数据口径与局限
wso = wb_del.create_sheet("数据口径")
write_title(wso, "数据口径、分母定义与局限说明", 2)
notes_o = [
    ["项目", "说明"],
    ["时间窗", f"{WIN_START} ~ {WIN_END}，环比基线=2026-01（附件04基线列为上月管理报表口径）"],
    ["本域判定", "差评=D1词典+D2子主题双命中；退货=一级原因3码；工单=问题类型5类；判定规则以附件05为准"],
    ["SKU池", "30个SKU覆盖14渠道动销TOP，非全量SKU；SKU池外SKU不在本专项射程"],
    ["分母口径", "专项差评率分母=附件04『2026-02评价总数』合计（全渠道全部星级）；本域退货率分母=『2026-02订单数』合计；工单占比分母=18,642件全渠道工单总量参数"],
    ["金额口径", "退款金额CNY=跨境已按2026-02平均汇率折算（USD/CNY=7.10、EUR/CNY=7.80、JPY/CNY=0.048、MXN/CNY=0.41）"],
    ["三源互证", "同一簇≥2源计数互证为有效根因；单源簇降级待核（本专项未出现单源主导簇）"],
    ["RC-9处理", "未命中详情页要素缺陷的边界案例单列，不并入五大根因簇；含未关联SKU工单"],
    ["平台初筛标签噪声", "附件01『平台初筛标签』为平台标注存在约15%噪声，以附件05词典为准"],
    ["文本口径", "VOC文本为VOC工作台多语种归一中文译文；原文语种见附件01末列"],
    ["局限", "①SKU池为动销TOP非全量；②版型/染色批次个体差异无法从文本完全区分，RC-9人工复核兜底；③退货在途/拒绝单的最终退款额可能微调"],
]
for i, (k, v) in enumerate(notes_o):
    ws_o_cell1 = wso.cell(row=3 + i, column=1, value=k)
    ws_o_cell2 = wso.cell(row=3 + i, column=2, value=v)
    ws_o_cell2.alignment = Alignment(wrap_text=True, vertical="top")
    if i == 0:
        ws_o_cell1.font = HDR_FONT
        ws_o_cell1.fill = HDR_FILL
        ws_o_cell2.font = HDR_FONT
        ws_o_cell2.fill = HDR_FILL
    else:
        ws_o_cell1.font = Font(bold=True)
autowidth(wso, [14, 120])
for rr in range(4, 3 + len(notes_o)):
    wso.row_dimensions[rr].height = 42

# Sheet1 汇总指标（放最前）
ws1d = wb_del.active  # placeholder, will reorder below
# 先创建汇总指标到一个新sheet再调整顺序
ws_sum = wb_del.create_sheet("汇总指标")
write_title(ws_sum, "2026年2月「商品描述不符/尺码偏差」差评专项根因分析 —— 汇总指标", 5)
put_note(ws_sum, 2, f"主体：{ENTITY} | 窗口：{WIN_START}~{WIN_END} | 基线：2026-01 | 全部指标公式联动本簿工作表", 5)
ws_sum.cell(row=3, column=1, value="一、VOC总量与本域筛选").font = SECT_FONT
kpi1 = [
    ["指标", "数值", "口径", "勾稽", "备注"],
    ["差评评论总数(1-3星)", len(REV_ALL), "附件01全量", "—", "14渠道"],
    ["本域差评数", len(REV_DOM), "D1+D2词典命中", f'=COUNTIF({DETAIL_SHEET}!$A$4:$A${DET_LAST},"差评")', "占比" + f"{len(REV_DOM)/len(REV_ALL)*100:.1f}%"],
    ["退货退款总数", len(RET_ALL), "附件02全量", "—", "14渠道"],
    ["本域退货数", len(RET_DOM), "一级原因3码", f'=COUNTIF({DETAIL_SHEET}!$A$4:$A${DET_LAST},"退货")', "占比" + f"{len(RET_DOM)/len(RET_ALL)*100:.1f}%"],
    ["客服工单总数", len(TK_ALL), "附件03全量", "—", "14渠道"],
    ["本域工单数", len(TK_DOM), "问题类型5类", f'=COUNTIF({DETAIL_SHEET}!$A$4:$A${DET_LAST},"工单")', "占比" + f"{len(TK_DOM)/len(TK_ALL)*100:.1f}%"],
    ["本域VOC合计", DOM_TOTAL, "三源合计", f'=COUNTA({DETAIL_SHEET}!$B$4:$B${DET_LAST})', "专项分析对象"],
    ["专项差评率", len(REV_DOM) / TOTAL_REVIEWS_FEB, "本域差评/评价总数", f'=G{8}/\'SKU供应商下钻\'!P{last_s + 1}', f"分母={TOTAL_REVIEWS_FEB:,}"],
    ["本域退货率", len(RET_DOM) / TOTAL_ORDERS_FEB, "本域退货/订单数", f'=F{9}/\'SKU供应商下钻\'!O{last_s + 1}', f"分母={TOTAL_ORDERS_FEB:,}"],
    ["工单占比", len(TK_DOM) / TOTAL_TICKETS_FEB, "本域工单/全渠道工单", f'=H{10}/{TOTAL_TICKETS_FEB}', "分母=18,642"],
]
# 修正：上面第9-11行公式引用需要重排，直接重写这三行
kpi1[8][3] = f'=B9/\'SKU供应商下钻\'!P{last_s + 1}'
kpi1[9][3] = f'=B10/\'SKU供应商下钻\'!O{last_s + 1}'
kpi1[10][3] = f'=B11/{TOTAL_TICKETS_FEB}'
# 行号对齐：表头row4，数据从row5
# 实际上 write_sheet_table 从 start_row=4 写表头？不——start_row 是表头行
# 重新设计：直接写
ws_sum.cell(row=3, column=1, value="一、VOC总量与本域筛选").font = SECT_FONT
hdr = kpi1[0]
for c, h in enumerate(hdr, 1):
    cell = ws_sum.cell(row=4, column=c, value=h)
    cell.font = HDR_FONT
    cell.fill = HDR_FILL
    cell.border = THIN_BORDER
# 数据行 row5..row13（9行）
data_rows = kpi1[1:]
for i, r in enumerate(data_rows):
    rr = 5 + i
    for c, v in enumerate(r, 1):
        if isinstance(v, tuple):
            cell = ws_sum.cell(row=rr, column=c, value=v)
        else:
            cell = ws_sum.cell(row=rr, column=c, value=v)
        cell.border = THIN_BORDER
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        if c == 2 and isinstance(v, (int, float)):
            cell.number_format = "#,##0.00" if isinstance(v, float) else "#,##0"
    # 数值列格式
    ws_sum.cell(row=rr, column=2).number_format = "#,##0.00" if isinstance(data_rows[i][1], float) else "#,##0"
# 公式单元格（勾稽列 c=4）需要缓存值 —— 但这些公式引用其他sheet，手写缓存
# 行5: B=差评总数? 重新对齐：data_rows[0]=差评总数...
# data_rows 顺序: [0]差评总数 [1]本域差评数 [2]退货总数 [3]本域退货数 [4]工单总数 [5]本域工单数 [6]本域VOC合计 [7]专项差评率 [8]本域退货率 [9]工单占比
# 等等——kpi1[1:] 有10行? 数一下: kpi1[1..10] = 10行数据
# 修正公式引用（基于实际行号 rr=5..14）
# rr5=差评总数, rr6=本域差评数, rr7=退货总数, rr8=本域退货数, rr9=工单总数, rr10=本域工单数, rr11=本域VOC合计, rr12=专项差评率, rr13=本域退货率, rr14=工单占比
formula_map = {
    6: (f'=COUNTIF({DETAIL_SHEET}!$A$4:$A${DET_LAST},"差评")', len(REV_DOM)),
    8: (f'=COUNTIF({DETAIL_SHEET}!$A$4:$A${DET_LAST},"退货")', len(RET_DOM)),
    10: (f'=COUNTIF({DETAIL_SHEET}!$A$4:$A${DET_LAST},"工单")', len(TK_DOM)),
    11: (f'=COUNTA({DETAIL_SHEET}!$B$4:$B${DET_LAST})', DOM_TOTAL),
    12: (f'=B6/\'SKU供应商下钻\'!P{last_s}', len(REV_DOM) / TOTAL_REVIEWS_FEB),
    13: (f'=B8/\'SKU供应商下钻\'!O{last_s}', len(RET_DOM) / TOTAL_ORDERS_FEB),
    14: (f'=B10/{TOTAL_TICKETS_FEB}', len(TK_DOM) / TOTAL_TICKETS_FEB),
}
for rr, (f, v) in formula_map.items():
    ws_sum.cell(row=rr, column=4, value=f)
    fcache[("汇总指标", f"D{rr}")] = v
# B列数值也作为公式缓存（静态值无需缓存，但rate行B列是小数——保持静态）
# rate行B列格式
for rr in (12, 13, 14):
    ws_sum.cell(row=rr, column=2).number_format = "0.000%"

ws_sum.cell(row=16, column=1, value="二、根因簇分布（公式联动VOC聚类总览）").font = SECT_FONT
hdr2 = ["根因簇", "VOC合计", "簇占比", "退款金额(CNY)", "三源覆盖"]
for c, h in enumerate(hdr2, 1):
    cell = ws_sum.cell(row=17, column=c, value=h)
    cell.font = HDR_FONT
    cell.fill = HDR_FILL
    cell.border = THIN_BORDER
for i, cl in enumerate(["RC-1", "RC-2", "RC-3", "RC-4", "RC-5", "RC-9"]):
    rr = 18 + i
    st = CL_STATS[cl]
    ws_sum.cell(row=rr, column=1, value=cl).border = THIN_BORDER
    for cc, (f, v) in {2: (f"='VOC聚类总览'!H{4 + i}", st["total"]),
                       3: (f"='VOC聚类总览'!I{4 + i}", st["total"] / DOM_TOTAL),
                       4: (f"='VOC聚类总览'!J{4 + i}", st["refund_cny"])}.items():
        cell = ws_sum.cell(row=rr, column=cc, value=f)
        cell.border = THIN_BORDER
        fcache[("汇总指标", f"{get_column_letter(cc)}{rr}")] = v
    nsrc = sum(1 for k in ("review", "return", "ticket") if st[k] > 0)
    ws_sum.cell(row=rr, column=5, value=f"{nsrc}/3源").border = THIN_BORDER
    ws_sum.cell(row=rr, column=3).number_format = "0.0%"
    ws_sum.cell(row=rr, column=4).number_format = "#,##0.00"
ws_sum.cell(row=24, column=1, value="合计").font = HDR_FONT
ws_sum.cell(row=24, column=2, value="=SUM(B18:B23)").font = HDR_FONT
ws_sum.cell(row=24, column=3, value="=SUM(C18:C23)").font = HDR_FONT
ws_sum.cell(row=24, column=4, value="=SUM(D18:D23)").font = HDR_FONT
for cc, v in [(2, DOM_TOTAL), (3, 1.0), (4, sum(CL_STATS[c]["refund_cny"] for c in CL_STATS))]:
    fcache[("汇总指标", f"{get_column_letter(cc)}24")] = v
ws_sum.cell(row=24, column=2).number_format = "0"
ws_sum.cell(row=24, column=3).number_format = "0.0%"
ws_sum.cell(row=24, column=4).number_format = "#,##0.00"

ws_sum.cell(row=26, column=1, value="三、头部发现").font = SECT_FONT
# 找头部簇/SKU/供应商
top_cl = max(CL_STATS.items(), key=lambda x: x[1]["total"])
top_sku_code = max(sku_agg.items(), key=lambda x: x[1]["dom_total"])
top_sup_code = max({s["sup"]: sum(sku_agg[s["sku"]]["dom_total"] for s in SKUS if s["sup"] == s2) for s2 in SUPPLIERS},
                   key=lambda k: {s["sup"]: sum(sku_agg[s["sku"]]["dom_total"] for s in SKUS if s["sup"] == s2) for s2 in SUPPLIERS}[k])
findings = [
    ["头部根因簇", f"{top_cl[0]} {CLUSTERS[top_cl[0]]['name']}（{top_cl[1]['total']}条，占{top_cl[1]['total']/DOM_TOTAL*100:.1f}%）"],
    ["头部SKU", f"{top_sku_code[0]} {SKU_BY_CODE[top_sku_code[0]]['name']}（本域VOC {top_sku_code[1]['dom_total']}条）"],
    ["头部供应商", f"{top_sup_code} {SUPPLIERS[top_sup_code]}（本域VOC {sum(sku_agg[s['sku']]['dom_total'] for s in SKUS if s['sup']==top_sup_code)}条）"],
    ["退款影响", f"本域退货退款合计 ¥{sum(CL_STATS[c]['refund_cny'] for c in CL_STATS):,.2f} CNY"],
    ["环比信号", f"2月本域差评合计{len(REV_DOM)}条 vs 1月基线{sum(s['jan_dom_neg'] for s in SKUS)}条（+{(len(REV_DOM)/sum(s['jan_dom_neg'] for s in SKUS)-1)*100:.1f}%）"],
]
for i, (k, v) in enumerate(findings):
    ws_sum.cell(row=27 + i, column=1, value=k).font = Font(bold=True)
    ws_sum.cell(row=27 + i, column=2, value=v)
autowidth(ws_sum, [22, 14, 14, 20, 60])
for rr in range(5, 15):
    ws_sum.row_dimensions[rr].height = 30

# 调整sheet顺序：汇总指标放第一个
wb_del.move_sheet("汇总指标", offset=-(wb_del.sheetnames.index("汇总指标")))
del_path = os.path.join(DEL, "2026年2月商品描述不符与尺码偏差差评专项根因分析报告.xlsx")
save_workbook_with_cache(wb_del, del_path, fcache)
print("deliverable sheets:", wb_del.sheetnames)

# ============================================================
# 八、回读验证
# ============================================================
def verify_deliverable():
    wd_val = openpyxl.load_workbook(del_path, data_only=True)
    wd_frm = openpyxl.load_workbook(del_path, data_only=False)
    expected = ["汇总指标", DETAIL_SHEET, "VOC聚类总览", "SKU供应商下钻", "5Why根因链", "纠正措施", "数据口径"]
    assert wd_val.sheetnames == expected, wd_val.sheetnames
    # 公式存在性
    assert str(wd_frm["VOC聚类总览"]["E4"].value).startswith("=COUNTIFS(")
    assert str(wd_frm["SKU供应商下钻"]["G4"].value).startswith("=COUNTIFS(")
    assert str(wd_frm["汇总指标"]["D6"].value).startswith("=COUNTIF(")
    # 缓存值核验
    assert int(wd_val["VOC聚类总览"]["H10"].value) == DOM_TOTAL
    assert abs(wd_val["VOC聚类总览"]["J10"].value - sum(CL_STATS[c]["refund_cny"] for c in CL_STATS)) < 0.01
    assert int(wd_val["SKU供应商下钻"]["J4"].value) == max(sku_agg[s["sku"]]["dom_total"] for s in SKUS)
    assert len(list(wd_val[DETAIL_SHEET].iter_rows(min_row=4, max_row=DET_LAST))) == DOM_TOTAL
    # SKU合计行
    assert int(wd_val["SKU供应商下钻"]["J" + str(end_s + 1)].value) == DOM_TOTAL
    print("verify OK: sheets=7, domain_total=", DOM_TOTAL)


verify_deliverable()

# ============================================================
# 九、stats.json
# ============================================================
def pct(a, b):
    return round(a / b * 100, 2) if b else 0.0


stats = {
    "scenario": {
        "brand": ENTITY,
        "entity": "棉朵BloomBaby（棉朵科技有限公司/棉朵（上海）母婴科技有限公司）",
        "window": {"start": WIN_START, "end": WIN_END, "baseline": JAN_LABEL},
        "task": "2026年2月「商品描述不符/尺码偏差」类差评专项根因（单一问题域VOC文本下钻）",
        "differentiation": "与T2(7709037448730677035)全渠道宏观指标贡献度归因区隔：本题为VOC文本聚类+SKU/供应商/详情页要素下钻口径",
        "sku_pool": len(SKUS),
        "channels": len(ALL_CHANNELS),
        "suppliers": len(SUPPLIERS),
    },
    "voc_summary": {
        "reviews_total": len(REV_ALL),
        "reviews_domain": len(REV_DOM),
        "reviews_domain_pct": pct(len(REV_DOM), len(REV_ALL)),
        "returns_total": len(RET_ALL),
        "returns_domain": len(RET_DOM),
        "returns_domain_pct": pct(len(RET_DOM), len(RET_ALL)),
        "tickets_total": len(TK_ALL),
        "tickets_domain": len(TK_DOM),
        "tickets_domain_pct": pct(len(TK_DOM), len(TK_ALL)),
        "domain_total": DOM_TOTAL,
        "all_voc_total": ALL_VOC,
        "domain_share_of_voc": pct(DOM_TOTAL, ALL_VOC),
        "total_orders_feb": TOTAL_ORDERS_FEB,
        "total_reviews_feb": TOTAL_REVIEWS_FEB,
        "total_tickets_channel_feb": TOTAL_TICKETS_FEB,
        "special_neg_rate": round(len(REV_DOM) / TOTAL_REVIEWS_FEB * 100, 4),
        "domain_return_rate": round(len(RET_DOM) / TOTAL_ORDERS_FEB * 100, 4),
        "ticket_share": round(len(TK_DOM) / TOTAL_TICKETS_FEB * 100, 4),
        "refund_cny_total": round(sum(CL_STATS[c]["refund_cny"] for c in CL_STATS), 2),
        "mom_signal": {
            "feb_domain_neg": len(REV_DOM),
            "jan_domain_neg_baseline": sum(s["jan_dom_neg"] for s in SKUS),
            "mom_growth_pct": round((len(REV_DOM) / sum(s["jan_dom_neg"] for s in SKUS) - 1) * 100, 2),
            "feb_domain_ret": len(RET_DOM),
            "jan_domain_ret_baseline": sum(s["jan_dom_ret"] for s in SKUS),
        },
    },
    "clusters": {
        cl: {
            "name": CLUSTERS[cl]["name"],
            "owner": CLUSTERS[cl]["owner"],
            "defect_elements": CLUSTERS[cl]["elements"],
            "review": CL_STATS[cl]["review"],
            "return": CL_STATS[cl]["return"],
            "ticket": CL_STATS[cl]["ticket"],
            "total": CL_STATS[cl]["total"],
            "share_pct": pct(CL_STATS[cl]["total"], DOM_TOTAL),
            "refund_cny": CL_STATS[cl]["refund_cny"],
            "sku_count": len(CL_STATS[cl]["skus"]),
            "suppliers": CL_STATS[cl]["suppliers"],
            "themes": CL_STATS[cl]["themes"],
            "sources_covered": sum(1 for k in ("review", "return", "ticket") if CL_STATS[cl][k] > 0),
        } for cl in CLUSTERS
    },
    "sub_themes": {
        th: {
            "name": THEME_NAME[th],
            "count": sum(1 for r in DOMAIN_ALL if r["theme"] == th),
        } for th in THEME_NAME
    },
    "skus": [
        {
            "sku": s["sku"], "name": s["name"], "cat": s["cat"], "sup": s["sup"],
            "sup_name": SUPPLIERS[s["sup"]], "de": sorted(s["de"]),
            "channels_n": len(s["channels"]),
            "review_dom": sku_agg[s["sku"]]["review_dom"],
            "return_dom": sku_agg[s["sku"]]["return_dom"],
            "ticket_dom": sku_agg[s["sku"]]["ticket_dom"],
            "dom_total": sku_agg[s["sku"]]["dom_total"],
            "cluster_dist": dict(sku_agg[s["sku"]]["clusters"]),
            "main_cluster": max(sku_agg[s["sku"]]["clusters"].items(), key=lambda x: x[1])[0] if sku_agg[s["sku"]]["clusters"] else None,
            "orders_feb": s["orders_feb"], "reviews_feb": s["reviews_feb"],
            "special_neg_rate": round(sku_agg[s["sku"]]["review_dom"] / s["reviews_feb"] * 100, 4),
            "return_rate": round(sku_agg[s["sku"]]["return_dom"] / s["orders_feb"] * 100, 4),
            "refund_dom_cny": sku_agg[s["sku"]]["refund_dom"],
            "rv_all": sku_agg[s["sku"]]["rv_all"], "ret_all": sku_agg[s["sku"]]["ret_all"],
            "tk_all": sku_agg[s["sku"]]["tk_all"],
            "jan_dom_neg": s["jan_dom_neg"], "jan_dom_ret": s["jan_dom_ret"],
        } for s in sku_sorted
    ],
    "suppliers": {
        sup: {
            "name": SUPPLIERS[sup],
            "dom_voc": sum(sku_agg[s["sku"]]["dom_total"] for s in SKUS if s["sup"] == sup),
            "sku_count": sum(1 for s in SKUS if s["sup"] == sup),
            "defect_skus": [s["sku"] for s in SKUS if s["sup"] == sup and s["de"]],
        } for sup in SUPPLIERS
    },
    "findings": {
        "top_cluster": {"id": top_cl[0], "name": CLUSTERS[top_cl[0]]["name"], "total": top_cl[1]["total"],
                        "share_pct": pct(top_cl[1]["total"], DOM_TOTAL)},
        "top_sku": {"sku": top_sku_code[0], "name": SKU_BY_CODE[top_sku_code[0]]["name"],
                    "dom_total": top_sku_code[1]["dom_total"],
                    "main_cluster": max(sku_agg[top_sku_code[0]]["clusters"].items(), key=lambda x: x[1])[0]},
        "top_supplier": {"sup": top_sup_code, "name": SUPPLIERS[top_sup_code],
                         "dom_voc": sum(sku_agg[s["sku"]]["dom_total"] for s in SKUS if s["sup"] == top_sup_code)},
    },
    "rule_reference": {
        "d1_keywords_count": len(D1_KEYWORDS),
        "sub_themes": list(THEME_NAME.keys()),
        "clusters": list(CLUSTERS.keys()),
        "domain_return_l1": sorted(RET_DOMAIN_L1S),
        "domain_ticket_types": sorted(TK_DOMAIN_TYPES),
    },
}

stats_path = os.path.join(TMP, "stats.json")
with open(stats_path, "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

# ============================================================
# 十、打印摘要
# ============================================================
print("\n===== STATS SUMMARY =====")
print(f"domain_total={DOM_TOTAL} (reviews {len(REV_DOM)}/{len(REV_ALL)}, returns {len(RET_DOM)}/{len(RET_ALL)}, tickets {len(TK_DOM)}/{len(TK_ALL)})")
for cl in ["RC-1", "RC-2", "RC-3", "RC-4", "RC-5", "RC-9"]:
    st = CL_STATS[cl]
    print(f"{cl}: total={st['total']} ({st['total']/DOM_TOTAL*100:.1f}%) rv={st['review']} ret={st['return']} tk={st['ticket']} refund=¥{st['refund_cny']:,.0f} skus={len(st['skus'])}")
print(f"special_neg_rate={len(REV_DOM)/TOTAL_REVIEWS_FEB*100:.3f}% return_rate={len(RET_DOM)/TOTAL_ORDERS_FEB*100:.3f}% ticket_share={len(TK_DOM)/TOTAL_TICKETS_FEB*100:.3f}%")
print(f"refund_total=¥{sum(CL_STATS[c]['refund_cny'] for c in CL_STATS):,.2f}")
print(f"top_cluster={top_cl[0]} top_sku={top_sku_code[0]} top_sup={top_sup_code}")
print("files:", [os.path.basename(p) for p in [sz1[0], sz2[0], sz3[0], sz4[0], sz5[0], del_path]],
      "sizes:", [sz1[1], sz2[1], sz3[1], sz4[1], sz5[1], os.path.getsize(del_path)])
