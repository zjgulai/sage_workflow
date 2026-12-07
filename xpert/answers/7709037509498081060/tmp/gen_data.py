#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037509498081060 采购谈判与合同工作流 > 比较供应商商务条款（P1，meta_hit=true）
场景：2026 婴童有机棉睡袋(SW-01)与喂养水具(SC-250) 6家候选供应商多币种(USD/EUR/CNY，USD/CNY=7.10、EUR/CNY=7.80)
      与多贸易术语(EXW/FOB/CIF/含税到仓)统一换算至 DDP LA-DC 美西仓完税到仓口径、TCO五要素测算、
      HT-01~06资质履约门槛核验、C1~C5加权评分、RK-01~05风险评级及70%/30%双源定标谈判建议。
产出：attachments/ 5份xlsx + deliverables/ 1份6-Sheet公式驱动xlsx + tmp/stats.json
"""
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from xlsx_common import autowidth, wrap_all, write_title

TID = "7709037509498081060"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF = "2026-01-12"
ASOF_DATE = date(2026, 1, 12)

# ============ 样式与精度工具 ============
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
NOTE_FONT = Font(size=9, color="595959", italic=True)
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
TOTAL_FILL = PatternFill("solid", fgColor="EAF1FB")
THIN_BORDER = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP_TOP = Alignment(wrap_text=True, vertical="top")


def d2(val):
    return Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def d4(val):
    return Decimal(str(val)).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


def f2(val):
    return float(d2(val))


def f4(val):
    return float(d4(val))


def put_note(ws, row, text, ncol=8):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = WRAP_TOP
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)
    return row + 1


def write_table(ws, start_row, headers, rows, widths=None, fmts=None, bold_last=False,
                formula_cache=None, sheet_name=None):
    """写标准带框表头与数据行，支持 (formula_str, cached_val) 元组写真实公式并记录缓存值"""
    for c_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=start_row, column=c_idx, value=h)
        cell.fill = HDR_FILL
        cell.font = HDR_FONT
        cell.border = THIN_BORDER
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    ws.row_dimensions[start_row].height = 28

    for r_off, row_vals in enumerate(rows, 1):
        r = start_row + r_off
        is_last = bold_last and (r_off == len(rows))
        for c_idx, val in enumerate(row_vals, 1):
            if isinstance(val, tuple) and len(val) == 2 and isinstance(val[0], str) and val[0].startswith("="):
                f_str, c_val = val
                cell = ws.cell(row=r, column=c_idx, value=f_str)
                if formula_cache is not None and sheet_name is not None:
                    formula_cache[(sheet_name, f"{get_column_letter(c_idx)}{r}")] = c_val
            else:
                cell = ws.cell(row=r, column=c_idx, value=val)
            cell.border = THIN_BORDER
            if is_last:
                cell.font = Font(bold=True, size=10, color="1F4E78")
                cell.fill = TOTAL_FILL
            if fmts and c_idx in fmts:
                cell.number_format = fmts[c_idx]
            cell.alignment = Alignment(
                wrap_text=True,
                vertical="center",
                horizontal="right" if (fmts and c_idx in fmts) else "left",
            )
    if widths:
        autowidth(ws, widths)
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + len(rows)


def save_workbook_with_cache(wb, path, formula_cache):
    """保存 openpyxl 工作簿并将计算缓存值注入 OOXML <v> 节点，确保 data_only=True/False 双模式可读"""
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
        by_xml[sheet_to_xml[sname]][coord] = cval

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


# ============ 1. 构造 5 份原始输入附件 ============

# --- 附件01：2026 睡袋与水具采购需求单 ---
LOTS_RAW = [
    ["LOT-1", "SW-01", "防惊跳有机棉睡袋(0.5-1.5TOG)", "婴童家居睡袋", "LA-DC 美西仓",
     120000, 0.55, 66000, 0.50, 60000, 0.50, 0.008, 960.0, "SUP-01", "浙江棉语婴童织造有限公司"],
    ["LOT-2", "SC-250", "食品级硅胶吸管杯250ml", "婴童喂养水具", "LA-DC 美西仓",
     180000, 0.55, 99000, 0.50, 90000, 0.30, 0.002, 360.0, "SUP-04", "宁波润童硅胶制品有限公司"],
]

CHANNELS_RAW = [
    ["LOT-1", "SW-01", "Amazon US", 54000, 29700, 6800, 38, "FBA美西备货主力，旺季5-8月爆发期占比55%"],
    ["LOT-1", "SW-01", "TikTok Shop US", 33600, 18480, 3600, 32, "达人矩阵专场增量，需5-8月弹性保障"],
    ["LOT-1", "SW-01", "Shopify 独立站", 18000, 9900, 2400, 41, "有机棉品牌高毛利礼盒主力"],
    ["LOT-1", "SW-01", "北美合作门店(LA-P01/NY-P01/SEA-P01)", 14400, 7920, 1700, 39, "线下陈列首单需CPSC/GOTS随货证明"],
    ["LOT-2", "SC-250", "Amazon US", 81000, 44550, 9600, 35, "美亚婴童饮水具类目Top3常青款"],
    ["LOT-2", "SC-250", "TikTok Shop US", 52200, 28710, 5800, 30, "短视频防漏吸管评测高频爆单"],
    ["LOT-2", "SC-250", "Shopify 独立站", 27000, 14850, 3300, 36, "配套辅食喂养套装复购引流"],
    ["LOT-2", "SC-250", "北美合作门店(LA-P01/NY-P01/SEA-P01)", 19800, 10890, 2300, 37, "商超货架须FDA+EN14350+CPSIA追踪标签"],
]

wb1 = openpyxl.Workbook()
ws1 = wb1.active
ws1.title = "口径说明"
write_title(ws1, "附件01 · 棉朵BloomBaby 2026 Q2-Q3 婴童睡袋与水具采购需求单", 7)
r = put_note(ws1, 3, f"采购主体：棉朵（上海）母婴科技有限公司（棉朵BloomBaby） | 评估基准日：{ASOF} | 定标截止日：2026-01-31。", 7)
r = put_note(ws1, r, "备货周期：2026-04 至 2026-09（共6个月，其中旺季5-8月占采购总量55%）；统一交付目标仓：LA-DC 美西洛杉矶海外仓。", 7)
r = put_note(ws1, r, "MOQ上限规则：单一候选供应商最小起订量（MOQ）不得超过对应标段年度采购总量的 50%（LOT-1 <= 60,000件；LOT-2 <= 90,000个）。", 7)

ws1_lot = wb1.create_sheet("标段采购需求汇总")
write_table(ws1_lot, 1,
            ["标段ID", "SKU编码", "品名与规格", "品类", "目标交付仓", "年度采购总量(件)", "旺季占比",
             "旺季采购量(件)", "MOQ上限比例", "MOQ上限(件)", "单件毛重(kg)", "单件体积(m³)", "总体积(m³)",
             "现役主供ID", "现役主供名称"],
            LOTS_RAW,
            fmts={6: "#,##0", 7: "0%", 8: "#,##0", 9: "0%", 10: "#,##0", 11: "0.00", 12: "0.000", 13: "#,##0.0"},
            widths=[9, 10, 28, 14, 15, 16, 10, 15, 12, 13, 12, 12, 12, 11, 26])

ws1_ch = wb1.create_sheet("分渠道需求与库存缺口")
write_table(ws1_ch, 1,
            ["标段ID", "SKU编码", "渠道名称", "年度净采购需求(件)", "旺季5-8月需求(件)", "LA-DC现有可用库存(件)", "可售覆盖天数(DOS)", "渠道备货约束说明"],
            CHANNELS_RAW,
            fmts={4: "#,##0", 5: "#,##0", 6: "#,##0", 7: "#,##0"},
            widths=[9, 10, 34, 18, 18, 20, 16, 40])
wb1.save(os.path.join(ATT, "附件01_2026睡袋与水具采购需求单.xlsx"))


# --- 附件02：6家供应商商务条款报价单 ---
QUOTES_RAW = [
    ["SUP-01", "浙江棉语婴童织造有限公司", "LOT-1", "SW-01", "中国-浙江绍兴", "绍兴柯桥工厂", "是",
     "CNY", "EXW", 46.86, 45, 0.15, 30000, 38, 1.20, 0.04, 60000, 0.020, 1.5, 0.15, "2026-03-31"],
    ["SUP-02", "越棉佳品纺织厂(VietCotton)", "LOT-1", "SW-01", "越南-同奈", "胡志明港(FOB)", "否",
     "USD", "FOB", 6.85, 30, 0.20, 45000, 52, 1.10, 0.02, 60000, 0.025, 2.5, 0.12, "2026-03-31"],
    ["SUP-03", "卢西塔尼亚有机棉工坊(LusoBaby)", "LOT-1", "SW-01", "葡萄牙-波尔图", "洛杉矶港(CIF)", "否",
     "EUR", "CIF", 7.80, 30, 0.40, 40000, 48, 1.08, 0.03, 50000, 0.010, 1.5, 0.10, "2026-03-31"],
    ["SUP-04", "宁波润童硅胶制品有限公司", "LOT-2", "SC-250", "中国-浙江宁波", "宁波港(FOB)", "是",
     "USD", "FOB", 3.05, 60, 0.10, 50000, 35, 1.25, 0.05, 90000, 0.020, 1.5, 0.15, "2026-03-31"],
    ["SUP-05", "泰马恒润精密母婴制造(马来西亚厂)", "LOT-2", "SC-250", "马来西亚-槟城", "LA-DC美西仓(含税到仓)", "否",
     "CNY", "含税到仓", 26.27, 30, 0.25, 70000, 62, 1.12, 0.00, 90000, 0.030, 2.5, 0.12, "2026-03-31"],
    ["SUP-06", "巴伐利亚优贝塑胶科技(BavariaCare)", "LOT-2", "SC-250", "德国-纽伦堡", "纽伦堡工厂(EXW)", "否",
     "EUR", "EXW", 3.25, 15, 0.30, 110000, 55, 1.05, 0.04, 120000, 0.010, 1.5, 0.10, "2026-03-31"],
]

wb2 = openpyxl.Workbook()
ws2 = wb2.active
ws2.title = "口径说明"
write_title(ws2, "附件02 · 6家候选供应商多币种多贸易术语商务条款报价单", 7)
r = put_note(ws2, 3, f"评估基准日：{ASOF}。LOT-1（SW-01 防惊跳有机棉睡袋）3家候选：SUP-01/02/03；LOT-2（SC-250 硅胶吸管杯）3家候选：SUP-04/05/06。", 7)
r = put_note(ws2, r, "币种与术语混合口径：含 CNY/USD/EUR 三类币种与 EXW/FOB/CIF/含税到仓 四类术语，严禁直接按原始单价排序比选。", 7)
r = put_note(ws2, r, "税费边界声明：中国产区 EXW 报价为出口离厂净价（不含国内销项增值税）；SUP-05「含税到仓」报价为马来西亚产区双清包税直达 LA-DC 美西仓全包价。", 7)
r = put_note(ws2, r, "返利与旺季加价：仅当实际下单量 >= 年量返利门槛时触发返利（按原始折USD采购额计提）；旺季加价仅作用于5-8月旺季订单（占总量55%）。", 7)

ws2_q = wb2.create_sheet("供应商报价明细")
write_table(ws2_q, 1,
            ["供应商ID", "供应商名称", "所属标段", "SKU编码", "原产地", "交货/装运节点", "是否现役主供",
             "报价币种", "贸易术语", "原始单价(原币)", "账期(天)", "预付比例", "MOQ(件)", "交期(天)",
             "旺季产能保障率", "旺季加价率", "年量返利门槛(件)", "年量返利率", "AQL标准(Major)", "重大质量赔付比例", "报价有效期"],
            QUOTES_RAW,
            fmts={10: "#,##0.00", 11: "#,##0", 12: "0%", 13: "#,##0", 14: "#,##0",
                  15: "0%", 16: "0.0%", 17: "#,##0", 18: "0.0%", 19: "0.0", 20: "0%"},
            widths=[10, 32, 9, 9, 15, 22, 12, 9, 11, 14, 9, 9, 11, 9, 14, 11, 16, 11, 14, 16, 12])
wb2.save(os.path.join(ATT, "附件02_6家供应商商务条款报价单.xlsx"))


# --- 附件03：多币种汇率与贸易术语物流税费表 ---
FX_PARAMS_RAW = [
    ["USD/CNY", 7.10, "美元对人民币统一汇率锚点（品牌标准口径）"],
    ["EUR/CNY", 7.80, "欧元对人民币统一汇率锚点（EUR折USD按 7.80/7.10 交叉运算，严禁提前截断交叉比）"],
    ["CNY/CNY", 1.00, "人民币本位锚点（CNY折USD按 1/7.10 运算）"],
    ["年化资金成本率(WACC)", 0.06, "集团供应链加权资金成本率 6.0%/年"],
    ["备货到回款基准周期(天)", 90, "从货权/海运入库到北美全渠道回款平均占用周期 90 天"],
    ["年计息天数(天)", 365, "资金占用日利率分母 365 天"],
    ["旺季订单占比", 0.55, "5-8月旺季备货占年度采购总量比例 55%（与附件01一致）"],
]

LOGISTICS_TAX_RAW = [
    ["ROUTE-CN-SX", "中国-浙江绍兴", "LOT-1", "EXW", 22.50, 110.00, 0.008, 0.285, 35.00,
     "EXW绍兴工厂交货：需叠加出口内陆报关$22.50/CBM + 美西海运$110/CBM + 0.8%保险 + 美进口关税28.5%(MFN16%+301条款12.5%) + LA清关派送$35/CBM"],
    ["ROUTE-VN-HCM", "越南-同奈", "LOT-1", "FOB", 0.00, 95.00, 0.008, 0.160, 35.00,
     "FOB胡志明：已含越南出口报关；需叠加美西海运$95/CBM + 0.8%保险 + 美MFN关税16.0%(无301加征) + LA清关派送$35/CBM"],
    ["ROUTE-PT-OPO", "葡萄牙-波尔图", "LOT-1", "CIF", 0.00, 0.00, 0.000, 0.160, 35.00,
     "CIF洛杉矶：已含海运及保险；需叠加美MFN关税16.0%(按CIF完税基数) + LA清关派送$35/CBM"],
    ["ROUTE-CN-NB", "中国-浙江宁波", "LOT-2", "FOB", 0.00, 110.00, 0.008, 0.250, 35.00,
     "FOB宁波：已含中国出口报关；需叠加美西海运$110/CBM + 0.8%保险 + 美进口关税25.0%(301条款) + LA清关派送$35/CBM"],
    ["ROUTE-MY-PEN", "马来西亚-槟城", "LOT-2", "含税到仓", 0.00, 0.00, 0.000, 0.000, 0.00,
     "含税到仓(DDP LA-DC)：马来西亚产区双清包税直达棉朵美西洛杉矶仓，海运/保险/美国关税/目的港派送已全包在报价内"],
    ["ROUTE-DE-NUE", "德国-纽伦堡", "LOT-2", "EXW", 40.00, 130.00, 0.008, 0.065, 35.00,
     "EXW纽伦堡：需叠加德国出口内陆与报关$40/CBM + 跨大西洋/美西海运$130/CBM + 0.8%保险 + 美MFN关税6.5% + LA清关派送$35/CBM"],
]

wb3 = openpyxl.Workbook()
ws3 = wb3.active
ws3.title = "口径说明"
write_title(ws3, "附件03 · 多币种汇率锚点、资金参数与分产区贸易术语物流税费表", 7)
r = put_note(ws3, 3, "汇率锚点：USD/CNY = 7.10、EUR/CNY = 7.80。EUR折算USD须通过 7.80/7.10 运算，单价四舍五入保留4位小数（ROUND(..., 4)）。", 7)
r = put_note(ws3, r, "海运及清关费按单件体积（LOT-1 0.008 m³/件；LOT-2 0.002 m³/个）分摊至单件，保留4位小数。", 7)
r = put_note(ws3, r, "海运保险费基数：EXW术语为 (原始折USD单价 + 出口段单件费用)，FOB术语为 原始折USD单价；CIF与含税到仓不重复计提。", 7)

ws3_fx = wb3.create_sheet("汇率与资金参数")
write_table(ws3_fx, 1, ["参数名称", "参数数值", "口径与适用说明"], FX_PARAMS_RAW,
            fmts={2: "0.0000"}, widths=[28, 14, 72])

ws3_log = wb3.create_sheet("分产区国际物流与清关税费")
write_table(ws3_log, 1,
            ["路线ID", "原产地", "适用标段", "贸易术语", "出口内陆报关(USD/CBM)", "国际海运费(USD/CBM)",
             "海运保险费率", "美国进口关税率", "目的港清关派送(USD/CBM)", "路线与税费口径说明"],
            LOGISTICS_TAX_RAW,
            fmts={5: "#,##0.00", 6: "#,##0.00", 7: "0.0%", 8: "0.0%", 9: "#,##0.00"},
            widths=[14, 15, 9, 11, 20, 18, 13, 14, 21, 56])
wb3.save(os.path.join(ATT, "附件03_多币种汇率与贸易术语物流税费表.xlsx"))


# --- 附件04：供应商资质履约与风险台账 ---
CERTS_RAW = [
    ["SUP-01", "浙江棉语婴童织造有限公司", "LOT-1", "GOTS + CPSIA + GB31701 A类",
     "GOTS有机棉认证", "2027-03-15", "CPSIA婴童睡袋合规", "2027-06-30", "GB 31701 A类", "2027-08-20",
     "已具备", "BSCI B级(2026-11复审)", "全部有效且剩余>90天"],
    ["SUP-02", "越棉佳品纺织厂(VietCotton)", "LOT-1", "GOTS + CPSIA + OEKO-TEX 100",
     "GOTS有机棉认证", "2026-09-15", "CPSIA婴童睡袋合规", "2027-01-15", "OEKO-TEX 100", "2026-12-01",
     "已书面承诺Q3续证", "SEDEX 4-Pillar合格", "全部有效且剩余>90天(246天须Q3续证)"],
    ["SUP-03", "卢西塔尼亚有机棉工坊(LusoBaby)", "LOT-1", "GOTS + CPSIA + OEKO-TEX 100",
     "GOTS有机棉认证", "2026-02-28", "CPSIA婴童睡袋合规", "2026-11-10", "OEKO-TEX 100", "2026-10-15",
     "未提交续证回执", "BSCI A级", "不合规：GOTS距基准日仅剩47天(<90天)且未交续证"],
    ["SUP-04", "宁波润童硅胶制品有限公司", "LOT-2", "FDA + EN14350 + CPSIA追踪标签",
     "FDA食品接触认证", "2027-05-01", "EN 14350饮水具标准", "2027-04-10", "CPSIA追踪标签与邻苯", "2027-02-20",
     "已具备", "BSCI A级(2027-01复审)", "全部有效且剩余>90天"],
    ["SUP-05", "泰马恒润精密母婴制造(马来西亚厂)", "LOT-2", "FDA + EN14350 + CPSIA追踪标签",
     "FDA食品接触认证", "2026-11-30", "EN 14350饮水具标准", "2026-12-15", "CPSIA追踪标签与邻苯", "2026-09-30",
     "已书面承诺Q3续证", "SEDEX合格(2025-10投产)", "全部有效且剩余>90天(261天须Q3续证)"],
    ["SUP-06", "巴伐利亚优贝塑胶科技(BavariaCare)", "LOT-2", "FDA + EN14350 + CPSIA追踪标签",
     "FDA食品接触认证", "2027-08-01", "EN 14350饮水具标准", "2027-08-01", "CPSIA追踪标签与邻苯", "2026-12-20",
     "已具备", "BSCI A级", "全部有效且剩余>90天"],
]

PERF_RAW = [
    ["SUP-01", "浙江棉语婴童织造有限公司", "LOT-1", "A", 0.978, 1200, 0.78, 1.5, "现役主力睡袋厂，良率稳定，交期38天最快，受中国28.5%美关税压制"],
    ["SUP-02", "越棉佳品纺织厂(VietCotton)", "LOT-1", "B+", 0.952, 2400, 0.82, 2.5, "越南GOTS棉纺新厂，享16% MFN关税，但AQL 2.5及Net 30略紧"],
    ["SUP-03", "卢西塔尼亚有机棉工坊(LusoBaby)", "LOT-1", "A", 0.960, 1400, 0.75, 1.5, "葡国工艺优良但GOTS证书将于2026-02-28到期未续，且预付40%超限"],
    ["SUP-04", "宁波润童硅胶制品有限公司", "LOT-2", "A", 0.982, 950, 0.74, 1.5, "现役主力喂养硅胶厂，Net 60账期与OTIF 98.2%最佳，受25%关税拖累"],
    ["SUP-05", "泰马恒润精密母婴制造(马来西亚厂)", "LOT-2", "B+", 0.956, 2100, 0.89, 2.5, "中资槟城双清包税DDP直达LA-DC，产能利用率89%且交期62天偏长"],
    ["SUP-06", "巴伐利亚优贝塑胶科技(BavariaCare)", "LOT-2", "A", 0.968, 1100, 0.80, 1.5, "德国精密注塑品质高，但要求Net 15账期与11万个MOQ均触碰硬门槛"],
]

AQL_LOSS_RAW = [
    [1.5, 0.005, "AQL 1.5 (Major) 预期质量与抽检损耗率 0.50%（计提基数为DDP到岸总额）"],
    [2.5, 0.011, "AQL 2.5 (Major) 预期质量与抽检损耗率 1.10%（计提基数为DDP到岸总额）"],
]

wb4 = openpyxl.Workbook()
ws4 = wb4.active
ws4.title = "口径说明"
write_title(ws4, "附件04 · 6家候选供应商资质认证核验与历史履约绩效台账", 7)
r = put_note(ws4, 3, f"资质核验基准日：{ASOF}。必备认证须齐全且最短剩余有效期 >= 90天（即全部认证到期日须 >= 2026-04-12），否则命中 HT-01 淘汰。", 7)
r = put_note(ws4, r, "质量预期损失率由历史 AQL 标准确定性映射（1.5 -> 0.5%；2.5 -> 1.1%），计提基数为 DDP 到岸总额。", 7)

ws4_cert = wb4.create_sheet("资质与合规认证核验")
cert_rows_xl = []
for row in CERTS_RAW:
    d1 = (datetime.strptime(row[5], "%Y-%m-%d").date() - ASOF_DATE).days
    d2_days = (datetime.strptime(row[7], "%Y-%m-%d").date() - ASOF_DATE).days
    d3 = (datetime.strptime(row[9], "%Y-%m-%d").date() - ASOF_DATE).days
    min_d = min(d1, d2_days, d3)
    cert_rows_xl.append(row[:10] + [min_d] + row[10:])
write_table(ws4_cert, 1,
            ["供应商ID", "供应商名称", "所属标段", "必备认证组合", "认证1", "认证1到期日", "认证2", "认证2到期日",
             "认证3", "认证3到期日", "最短剩余天数", "续期承诺/受理回执", "社会责任验厂", "台账核验备注"],
            cert_rows_xl,
            fmts={11: "#,##0"},
            widths=[10, 30, 9, 25, 16, 12, 18, 12, 18, 12, 13, 18, 20, 36])

ws4_perf = wb4.create_sheet("历史履约与质量绩效")
r4_end = write_table(ws4_perf, 1,
                     ["供应商ID", "供应商名称", "所属标段", "质量评级", "近12月OTIF率", "来料不良PPM",
                      "产能利用率", "AQL(Major)", "履约与产线备注"],
                     PERF_RAW,
                     fmts={5: "0.0%", 6: "#,##0", 7: "0%", 8: "0.0"},
                     widths=[10, 32, 9, 10, 14, 13, 12, 12, 48])
ws4_perf.cell(row=r4_end + 2, column=1, value="AQL 预期质量损失率映射表（R-04 TCO 参数）").font = SECT_FONT
write_table(ws4_perf, r4_end + 3,
            ["AQL标准(Major)", "预期质量损失率", "口径说明"],
            AQL_LOSS_RAW, fmts={1: "0.0", 2: "0.0%"}, widths=[15, 16, 56])
wb4.save(os.path.join(ATT, "附件04_供应商资质履约与风险台账.xlsx"))


# --- 附件05：商务评审口径与规则标准 ---
RULES_RAW = [
    ("R-01", "评估范围与双标段基准",
     "覆盖 LOT-1（SW-01 防惊跳有机棉睡袋，120,000件，单件0.008 m³）与 LOT-2（SC-250 食品级硅胶吸管杯，180,000个，单件0.002 m³）共 6 家候选供应商。"
     "统一交货地为棉朵BloomBaby 美西洛杉矶仓（LA-DC），旺季5-8月采购占比 55%，MOQ 上限为对应标段年度总量的 50%（LOT-1 <= 60,000件，LOT-2 <= 90,000个）。",
     "全量 6 家供应商"),
    ("R-02", "多币种折算与DDP统一口径公式",
     "① 原始折USD单价 = ROUND(原币单价 × (原币对CNY汇率 / 7.10), 4)，其中 USD/CNY=7.10、EUR/CNY=7.80、CNY/CNY=1.00，严禁提前截断 7.80/7.10 交叉比；\n"
     "② 出口段费用(USD/件) = IF(术语='EXW', ROUND(出口CBM费率 × 单件CBM, 4), 0)；\n"
     "③ 海运费(USD/件) = IF(术语∈{'EXW','FOB'}, ROUND(海运CBM费率 × 单件CBM, 4), 0)；\n"
     "④ 海运保险(USD/件) = IF(术语∈{'EXW','FOB'}, ROUND((原始折USD单价 + 出口段费用) × 0.8%, 4), 0)；\n"
     "⑤ 美国进口关税(USD/件) = IF(术语='含税到仓', 0, ROUND(IF(术语='CIF', 原始折USD单价, 原始折USD单价 + 出口段费用) × 关税率, 4))；\n"
     "⑥ 目的港清关派送(USD/件) = IF(术语='含税到仓', 0, ROUND(目的港CBM费率 × 单件CBM, 4))；\n"
     "⑦ DDP到仓单价(USD) = ROUND(②+③+④+⑤+⑥+原始折USD单价, 4)；DDP到仓单价(CNY) = ROUND(DDP_USD × 7.10, 2)；\n"
     "⑧ 原始折USD总额 = ROUND(原始折USD单价 × 数量, 2)；DDP到仓总额(USD) = ROUND(DDP_USD × 数量, 2)。",
     "6 家全部执行"),
    ("R-03", "硬性门槛判定(HT-01~06)与归因守恒",
     "按 HT-01→HT-06 顺序逐项核验：HT-01 必备认证齐全且最短剩余有效期>=90天；HT-02 账期>=30天；HT-03 MOQ<=标段总量50%；"
     "HT-04 旺季产能保障率>=105%；HT-05 预付款比例<=30%；HT-06 AQL<=2.5且重大质量赔付>=10%且OTIF>=93%。"
     "命中任一项即判定「淘汰」，但仍输出其 DDP 与 TCO 参考值以支撑口径反转分析；严格满足「通过数 + 淘汰数 = 6 家」。",
     "6 家顺序核验"),
    ("R-04", "TCO五要素全生命周期成本公式",
     "TCO(USD) = ROUND(DDP到仓总额 + 旺季加价 + 资金占用成本 + 预期质量成本 - 年量返利, 2)，TCO(CNY) = ROUND(TCO_USD × 7.10, 2)。\n"
     "各要素公式：① 旺季加价 = ROUND(原始折USD总额 × 55% × 旺季加价率, 2)；\n"
     "② 净资金占用天数 = 90 - 账期(天) + 预付比例 × 交期(天)，资金占用成本 = ROUND(DDP到仓总额 × (净资金占用天数 / 365) × 6.0%, 2)；\n"
     "③ 预期质量成本 = ROUND(DDP到仓总额 × AQL映射损失率, 2)（AQL 1.5->0.5%，AQL 2.5->1.1%）；\n"
     "④ 年量返利 = IF(采购数量 >= 返利门槛, ROUND(原始折USD总额 × 返利率, 2), 0)。",
     "全量 6 家（通过者正式排序，淘汰者参考）"),
    ("R-05", "C1~C5加权评分与标段排名",
     "仅对各标段通过门槛者评分并排名（权重：C1 35% / C2 15% / C3 20% / C4 15% / C5 15%）：\n"
     "• C1 TCO成本竞争力(35%) = MAX(0, ROUND(100 - (供应商TCO / 标段通过者最低TCO - 1) × 500, 2))；\n"
     "• C2 账期与现金流(15%) = 0.7×账期分(>=60→100,>=45→80,>=30→55,<30→20) + 0.3×预付分(<=10%→100,<=20%→80,<=30%→55,>30%→20)；\n"
     "• C3 资质履约与质量(20%) = 0.5×评级分(A=100,B+=85,B=70) + 0.3×OTIF分(>=98%→100,>=96%→85,>=94%→70,<94%→50) + 0.2×AQL赔付分(AQL<=1.5且赔付>=15%→100,AQL<=2.5且赔付>=12%→75,其余55)；\n"
     "• C4 交期敏捷与旺季产能(15%) = 0.5×交期分(<=40→100,<=55→75,<=65→55,>65→35) + 0.5×旺季分(>=120%→100,>=110%→80,>=105%→65,<105%→30)；\n"
     "• C5 商务灵活性(15%) = 0.5×返利分(>=3%→100,>=2%→80,>=1%→60,<1%→40) + 0.5×旺季加价分(0%→100,<=3%→75,<=5%→55,>5%→30)。",
     "通过门槛者（4家）"),
    ("R-06", "商务条款风险评估(RK-01~05)",
     "对全部6家供应商逐一判定5维风险等级（高/中/低）：\n"
     "• RK-01 资质有效期风险：最短剩余<90天→高；90~270天→中；>270天→低；\n"
     "• RK-02 资金与账期风险：账期<30天或预付>30%→高；账期=30天且预付>=20%→中；其余→低；\n"
     "• RK-03 产区关税与术语敞口：关税>=25%或术语='EXW'→高；术语='CIF'或关税10%~24.9%或EUR结算→中；其余(含税到仓直结)→低；\n"
     "• RK-04 交期与产能瓶颈：交期>55天或旺季<105%或产能利用率>=88%→高；交期45~55天或旺季105%~115%→中；其余→低；\n"
     "• RK-05 质量稳定性风险：AQL>2.5或OTIF<94%→高；AQL=2.5或OTIF<96%→中；其余→低。\n"
     "综合风险评级：未过门槛→极高风险(不准入)；过门槛且高风险>=1项→高风险(限额控量)；无高风险且中风险>=2项→中风险(谈判缓释)；其余→低风险。",
     "全量 6 家供应商"),
    ("R-07", "70%/30%双源定标与谈判建议",
     "各标段综合总分第1名作为「主推供应商（分配70%份额）」，第2名且具备快反/A级质量优势者作为「备选供应商（分配30%份额）」，确保双方配额均 >= 各自MOQ。"
     "按实际配额数量重算70%/30%组合 TCO（含检查配额是否跌破现役返利门槛而产生返利折损），对比100%现役主供基线量化净节降额，并针对性输出各供应商ZOPA谈判清单。",
     "LOT-1 / LOT-2 定标"),
]

PARAMS_HT_RAW = [
    ["HT-01", "资质认证有效性门槛", "最短剩余有效期 >= 90 天且认证齐全", "90 天", "不达标即淘汰"],
    ["HT-02", "结算账期底线", "账期 >= 30 天（Net 30 起）", "30 天", "不达标即淘汰"],
    ["HT-03", "最小起订量(MOQ)上限", "MOQ <= 标段年度总量 × 50%（LOT-1 <=60,000；LOT-2 <=90,000）", "50%", "超上限即淘汰"],
    ["HT-04", "旺季产能保障率底线", "旺季（5-8月）产能保障率 >= 105%", "105%", "不足即淘汰"],
    ["HT-05", "预付款比例上限", "预付款比例 <= 30%", "30%", "超上限即淘汰"],
    ["HT-06", "质量检验与赔付底线", "AQL(Major) <= 2.5 且 重大质量赔付 >= 10% 且 OTIF >= 93%", "2.5 / 10% / 93%", "不达标即淘汰"],
]

ACCS_RAW = [
    ("AC-01", "需求基准一致", "双标段需求(LOT-1 120,000件 / LOT-2 180,000个)、旺季55%、MOQ上限(60k/90k)与附件01完全一致"),
    ("AC-02", "多币种与DDP换算精确", "6家供应商USD/EUR/CNY与EXW/FOB/CIF/含税到仓均按R-02精确换算至DDP LA-DC，单价4位小数零偏差"),
    ("AC-03", "口径反转定量揭示", "明确揭示LOT-1(SUP-01 vs SUP-02)与LOT-2(SUP-04 vs SUP-05)原始报价排序与DDP/TCO排序的完全反转"),
    ("AC-04", "门槛判定与归因守恒", "严格按HT-01~06输出通过4家+淘汰2家=6家，精确锁定SUP-03(HT-01/HT-05)与SUP-06(HT-02/HT-03)归因"),
    ("AC-05", "TCO五要素全覆盖", "DDP总额+旺季加价+资金占用(90-账期+预付×交期)+质量损率-返利5要素完整且无基数错配"),
    ("AC-06", "C1~C5评分及公式可审计", "通过4家按35/15/20/15/15权重计算并保留2位小数，Excel工作簿使用真实公式实时重算"),
    ("AC-07", "RK-01~05风险矩阵闭环", "全量6家均输出5维风险评级及综合风险，识别出主推SUP-05交期62天高风险并制定对冲策略"),
    ("AC-08", "70%/30%定标与谈判落地", "量化100%现役基线、100%理论切源与70%/30%双源落地节省额，点出$8,046.00返利门槛折损与ZOPA靶点"),
]

wb5 = openpyxl.Workbook()
ws5 = wb5.active
ws5.title = "口径说明"
write_title(ws5, "附件05 · 供应商商务条款评审口径与规则标准（R-01~R-07）", 6)
r = put_note(ws5, 3, f"评估基准日：{ASOF} | 主核算币种：USD（按 USD/CNY=7.10 同步折算 CNY 对照，EUR/CNY=7.80）。", 6)
r = put_note(ws5, r, "本附件为全部汇率折算、贸易术语DDP还原、HT门槛、TCO五要素、C1~C5评分、RK风险评级及定标建议的唯一权威定义。", 6)

ws5_r = wb5.create_sheet("评审规则(R-01~R-07)")
write_table(ws5_r, 1, ["规则编号", "规则名称", "公式、阈值与判定细则", "适用范围"], RULES_RAW,
            widths=[9, 24, 118, 22])

ws5_p = wb5.create_sheet("硬性门槛参数(HT-01~06)")
write_table(ws5_p, 1, ["门槛编号", "核验维度", "权威判定规则", "阈值", "触发后果"], PARAMS_HT_RAW,
            widths=[10, 22, 62, 16, 18])

ws5_a = wb5.create_sheet("验收标准(AC-01~AC-08)")
write_table(ws5_a, 1, ["验收编号", "验收项", "验收标准"], ACCS_RAW, widths=[10, 20, 96])
wb5.save(os.path.join(ATT, "附件05_商务评审口径与规则标准.xlsx"))


# ============ 2. 严格从落盘的 5 份附件回读并执行全量计算引擎 ============
def run_engine_from_disk():
    w1 = openpyxl.load_workbook(os.path.join(ATT, "附件01_2026睡袋与水具采购需求单.xlsx"), data_only=True)
    w2 = openpyxl.load_workbook(os.path.join(ATT, "附件02_6家供应商商务条款报价单.xlsx"), data_only=True)
    w3 = openpyxl.load_workbook(os.path.join(ATT, "附件03_多币种汇率与贸易术语物流税费表.xlsx"), data_only=True)
    w4 = openpyxl.load_workbook(os.path.join(ATT, "附件04_供应商资质履约与风险台账.xlsx"), data_only=True)

    # 读取标段需求
    lots = {}
    for row in w1["标段采购需求汇总"].iter_rows(min_row=2, values_only=True):
        lots[row[0]] = {
            "lot_id": row[0], "sku": row[1], "sku_name": row[2], "category": row[3], "wh": row[4],
            "qty": int(row[5]), "peak_share": Decimal(str(row[6])), "peak_qty": int(row[7]),
            "moq_cap_ratio": Decimal(str(row[8])), "moq_limit": int(row[9]),
            "unit_kg": Decimal(str(row[10])), "unit_cbm": Decimal(str(row[11])),
            "total_cbm": Decimal(str(row[12])), "incumbent_id": row[13], "incumbent_name": row[14],
        }

    # 读取汇率与资金参数
    fx_params = {}
    for row in w3["汇率与资金参数"].iter_rows(min_row=2, values_only=True):
        fx_params[row[0]] = Decimal(str(row[1]))
    usd_cny = fx_params["USD/CNY"]
    eur_cny = fx_params["EUR/CNY"]
    wacc = fx_params["年化资金成本率(WACC)"]
    base_days = fx_params["备货到回款基准周期(天)"]
    year_days = fx_params["年计息天数(天)"]
    peak_share = fx_params["旺季订单占比"]

    # 读取物流与税费路线
    routes = {}
    for row in w3["分产区国际物流与清关税费"].iter_rows(min_row=2, values_only=True):
        routes[(row[1], row[2], row[3])] = {
            "route_id": row[0],
            "exp_cbm": Decimal(str(row[4])),
            "sea_cbm": Decimal(str(row[5])),
            "ins_rate": Decimal(str(row[6])),
            "duty_rate": Decimal(str(row[7])),
            "dst_cbm": Decimal(str(row[8])),
        }

    # 读取资质认证
    certs = {}
    for row in w4["资质与合规认证核验"].iter_rows(min_row=2, values_only=True):
        certs[row[0]] = {
            "combo": row[3],
            "c1_name": row[4], "c1_exp": row[5],
            "c2_name": row[6], "c2_exp": row[7],
            "c3_name": row[8], "c3_exp": row[9],
            "min_days": int(row[10]),
            "renewal_note": row[11],
            "audit_note": row[12],
        }

    # 读取履约绩效与 AQL 映射表
    perfs = {}
    aql_map = {}
    for row in w4["历史履约与质量绩效"].iter_rows(min_row=2, max_row=7, values_only=True):
        perfs[row[0]] = {
            "rating": row[3],
            "otif": Decimal(str(row[4])),
            "ppm": int(row[5]),
            "cap_util": Decimal(str(row[6])),
            "aql": Decimal(str(row[7])),
            "note": row[8],
        }
    for row in w4["历史履约与质量绩效"].iter_rows(min_row=11, max_row=12, values_only=True):
        aql_map[Decimal(str(row[0]))] = Decimal(str(row[1]))

    # 读取 6 家供应商报价并逐项按 R-02~R-06 计算
    suppliers = []
    for row in w2["供应商报价明细"].iter_rows(min_row=2, values_only=True):
        sid = row[0]
        lot_id = row[2]
        lot = lots[lot_id]
        origin = row[4]
        term = row[8]
        ccy = row[7]
        raw_price = Decimal(str(row[9]))
        net_days = int(row[10])
        prepay = Decimal(str(row[11]))
        moq = int(row[12])
        lead_days = int(row[13])
        peak_cap = Decimal(str(row[14]))
        surge_rate = Decimal(str(row[15]))
        reb_min = int(row[16])
        reb_rate = Decimal(str(row[17]))
        aql = Decimal(str(row[18]))
        penalty = Decimal(str(row[19]))

        rt = routes[(origin, lot_id, term)]
        ct = certs[sid]
        pf = perfs[sid]
        aql_loss = aql_map[aql]
        cbm_u = lot["unit_cbm"]
        qty = lot["qty"]

        # R-02: 汇率折算与 DDP 到仓单价拆解
        if ccy == "USD":
            q_usd = d4(raw_price)
        elif ccy == "CNY":
            q_usd = d4(raw_price / usd_cny)
        else:
            q_usd = d4(raw_price * eur_cny / usd_cny)

        exp_u = d4(rt["exp_cbm"] * cbm_u) if term == "EXW" else Decimal("0.0000")
        sea_u = d4(rt["sea_cbm"] * cbm_u) if term in ("EXW", "FOB") else Decimal("0.0000")
        ins_u = d4((q_usd + exp_u) * rt["ins_rate"]) if term in ("EXW", "FOB") else Decimal("0.0000")
        duty_base = q_usd if term == "CIF" else (q_usd + exp_u)
        duty_u = Decimal("0.0000") if term == "含税到仓" else d4(duty_base * rt["duty_rate"])
        dst_u = Decimal("0.0000") if term == "含税到仓" else d4(rt["dst_cbm"] * cbm_u)
        ddp_u_usd = d4(q_usd + exp_u + sea_u + ins_u + duty_u + dst_u)
        ddp_u_cny = d2(ddp_u_usd * usd_cny)

        q_tot_usd = d2(q_usd * qty)
        ddp_tot_usd = d2(ddp_u_usd * qty)
        ddp_tot_cny = d2(ddp_tot_usd * usd_cny)

        # R-04: TCO 五要素
        surge_usd = d2(q_tot_usd * peak_share * surge_rate)
        fin_days = base_days - Decimal(net_days) + prepay * Decimal(lead_days)
        fin_usd = d2(ddp_tot_usd * (fin_days / year_days) * wacc)
        qual_usd = d2(ddp_tot_usd * aql_loss)
        reb_usd = d2(q_tot_usd * reb_rate) if qty >= reb_min else Decimal("0.00")
        tco_usd = d2(ddp_tot_usd + surge_usd + fin_usd + qual_usd - reb_usd)
        tco_cny = d2(tco_usd * usd_cny)

        # R-03: 硬性门槛 HT-01 ~ HT-06
        ht_01 = ct["min_days"] >= 90
        ht_02 = net_days >= 30
        ht_03 = moq <= lot["moq_limit"]
        ht_04 = peak_cap >= Decimal("1.05")
        ht_05 = prepay <= Decimal("0.30")
        ht_06 = (aql <= Decimal("2.5")) and (penalty >= Decimal("0.10")) and (pf["otif"] >= Decimal("0.93"))
        ht_list = [("HT-01", ht_01), ("HT-02", ht_02), ("HT-03", ht_03),
                   ("HT-04", ht_04), ("HT-05", ht_05), ("HT-06", ht_06)]
        failed_hts = [k for k, ok in ht_list if not ok]
        passed = (len(failed_hts) == 0)

        # R-06: 风险矩阵 RK-01 ~ RK-05
        rk1 = "高" if ct["min_days"] < 90 else ("中" if ct["min_days"] <= 270 else "低")
        rk2 = "高" if (net_days < 30 or prepay > Decimal("0.30")) else ("中" if (net_days == 30 and prepay >= Decimal("0.20")) else "低")
        rk3 = "高" if (rt["duty_rate"] >= Decimal("0.25") or term == "EXW") else ("中" if (term == "CIF" or rt["duty_rate"] >= Decimal("0.10") or ccy == "EUR") else "低")
        rk4 = "高" if (lead_days > 55 or peak_cap < Decimal("1.05") or pf["cap_util"] >= Decimal("0.88")) else ("中" if (lead_days >= 45 or peak_cap <= Decimal("1.15")) else "低")
        rk5 = "高" if (aql > Decimal("2.5") or pf["otif"] < Decimal("0.94")) else ("中" if (aql == Decimal("2.5") or pf["otif"] < Decimal("0.96")) else "低")
        rks = [rk1, rk2, rk3, rk4, rk5]
        high_rk_cnt = sum(1 for x in rks if x == "高")
        med_rk_cnt = sum(1 for x in rks if x == "中")
        if not passed:
            overall_risk = "极高风险(淘汰)"
        elif high_rk_cnt >= 1:
            overall_risk = "高风险(控量限额)"
        elif med_rk_cnt >= 2:
            overall_risk = "中风险(条款缓释)"
        else:
            overall_risk = "低风险"

        suppliers.append({
            "sid": sid, "name": row[1], "lot_id": lot_id, "sku": row[3],
            "origin": origin, "node": row[5], "is_incumbent": row[6],
            "ccy": ccy, "term": term, "raw_price": raw_price,
            "net_days": net_days, "prepay": prepay, "moq": moq, "lead_days": lead_days,
            "peak_cap": peak_cap, "surge_rate": surge_rate, "reb_min": reb_min, "reb_rate": reb_rate,
            "aql": aql, "penalty": penalty, "quote_valid": row[20],
            "qty": qty, "cbm_u": cbm_u, "moq_limit": lot["moq_limit"],
            "route_id": rt["route_id"], "exp_cbm": rt["exp_cbm"], "sea_cbm": rt["sea_cbm"],
            "ins_rate": rt["ins_rate"], "duty_rate": rt["duty_rate"], "dst_cbm": rt["dst_cbm"],
            "min_cert_days": ct["min_days"], "renewal_note": ct["renewal_note"], "audit_note": ct["audit_note"],
            "rating": pf["rating"], "otif": pf["otif"], "ppm": pf["ppm"], "cap_util": pf["cap_util"],
            "aql_loss": aql_loss,
            "q_usd": q_usd, "exp_u": exp_u, "sea_u": sea_u, "ins_u": ins_u, "duty_u": duty_u, "dst_u": dst_u,
            "ddp_u_usd": ddp_u_usd, "ddp_u_cny": ddp_u_cny,
            "q_tot_usd": q_tot_usd, "ddp_tot_usd": ddp_tot_usd, "ddp_tot_cny": ddp_tot_cny,
            "surge_usd": surge_usd, "fin_days": fin_days, "fin_usd": fin_usd,
            "qual_usd": qual_usd, "reb_usd": reb_usd, "tco_usd": tco_usd, "tco_cny": tco_cny,
            "ht_01": ht_01, "ht_02": ht_02, "ht_03": ht_03, "ht_04": ht_04, "ht_05": ht_05, "ht_06": ht_06,
            "failed_hts": failed_hts, "passed": passed,
            "primary_fail": failed_hts[0] if failed_hts else "全部通过",
            "rk1": rk1, "rk2": rk2, "rk3": rk3, "rk4": rk4, "rk5": rk5,
            "high_rk_cnt": high_rk_cnt, "med_rk_cnt": med_rk_cnt, "overall_risk": overall_risk,
        })

    # 标段内排名（原始单价折USD vs DDP到仓 vs TCO）
    for lot_id in ("LOT-1", "LOT-2"):
        lot_sups = [s for s in suppliers if s["lot_id"] == lot_id]
        raw_sorted = sorted(lot_sups, key=lambda x: x["q_usd"])
        ddp_sorted = sorted(lot_sups, key=lambda x: x["ddp_u_usd"])
        tco_sorted = sorted(lot_sups, key=lambda x: x["tco_usd"])
        for idx, s in enumerate(raw_sorted, 1):
            s["rank_raw"] = idx
        for idx, s in enumerate(ddp_sorted, 1):
            s["rank_ddp"] = idx
        for idx, s in enumerate(tco_sorted, 1):
            s["rank_tco"] = idx
        for s in lot_sups:
            s["rank_reversed"] = (s["rank_raw"] != s["rank_ddp"])

        # R-05: 仅对标段内通过门槛者计算 C1~C5 评分
        passed_sups = [s for s in lot_sups if s["passed"]]
        min_tco = min(s["tco_usd"] for s in passed_sups)
        for s in passed_sups:
            c1 = max(Decimal("0.00"), d2(Decimal("100") - (s["tco_usd"] / min_tco - Decimal("1")) * Decimal("500")))
            net_s = Decimal("100") if s["net_days"] >= 60 else (Decimal("80") if s["net_days"] >= 45 else (Decimal("55") if s["net_days"] >= 30 else Decimal("20")))
            pre_s = Decimal("100") if s["prepay"] <= Decimal("0.10") else (Decimal("80") if s["prepay"] <= Decimal("0.20") else (Decimal("55") if s["prepay"] <= Decimal("0.30") else Decimal("20")))
            c2 = d2(Decimal("0.7") * net_s + Decimal("0.3") * pre_s)
            rat_s = {"A": Decimal("100"), "B+": Decimal("85"), "B": Decimal("70")}[s["rating"]]
            otif_s = Decimal("100") if s["otif"] >= Decimal("0.98") else (Decimal("85") if s["otif"] >= Decimal("0.96") else (Decimal("70") if s["otif"] >= Decimal("0.94") else Decimal("50")))
            aql_s = Decimal("100") if (s["aql"] <= Decimal("1.5") and s["penalty"] >= Decimal("0.15")) else (Decimal("75") if (s["aql"] <= Decimal("2.5") and s["penalty"] >= Decimal("0.12")) else Decimal("55"))
            c3 = d2(Decimal("0.5") * rat_s + Decimal("0.3") * otif_s + Decimal("0.2") * aql_s)
            lead_s = Decimal("100") if s["lead_days"] <= 40 else (Decimal("75") if s["lead_days"] <= 55 else (Decimal("55") if s["lead_days"] <= 65 else Decimal("35")))
            pcap_s = Decimal("100") if s["peak_cap"] >= Decimal("1.20") else (Decimal("80") if s["peak_cap"] >= Decimal("1.10") else (Decimal("65") if s["peak_cap"] >= Decimal("1.05") else Decimal("30")))
            c4 = d2(Decimal("0.5") * lead_s + Decimal("0.5") * pcap_s)
            reb_s = Decimal("100") if s["reb_rate"] >= Decimal("0.03") else (Decimal("80") if s["reb_rate"] >= Decimal("0.02") else (Decimal("60") if s["reb_rate"] >= Decimal("0.01") else Decimal("40")))
            sur_s = Decimal("100") if s["surge_rate"] == Decimal("0") else (Decimal("75") if s["surge_rate"] <= Decimal("0.03") else (Decimal("55") if s["surge_rate"] <= Decimal("0.05") else Decimal("30")))
            c5 = d2(Decimal("0.5") * reb_s + Decimal("0.5") * sur_s)
            tot_score = d2(Decimal("0.35") * c1 + Decimal("0.15") * c2 + Decimal("0.20") * c3 + Decimal("0.15") * c4 + Decimal("0.15") * c5)
            s.update({
                "lot_min_tco": min_tco,
                "c1": c1, "net_s": net_s, "pre_s": pre_s, "c2": c2,
                "rat_s": rat_s, "otif_s": otif_s, "aql_s": aql_s, "c3": c3,
                "lead_s": lead_s, "pcap_s": pcap_s, "c4": c4,
                "reb_s": reb_s, "sur_s": sur_s, "c5": c5,
                "tot_score": tot_score,
            })
        scored_sorted = sorted(passed_sups, key=lambda x: -x["tot_score"])
        for rank_idx, s in enumerate(scored_sorted, 1):
            s["score_rank"] = rank_idx
            s["award_role"] = "主推(70%份额)" if rank_idx == 1 else "备选(30%份额)"

    # R-07: 计算 70%/30% 双源稳健配额组合 TCO 与三情景对比
    alloc_details = []
    sup_map = {s["sid"]: s for s in suppliers}
    alloc_plan = [
        ("LOT-1", "SUP-02", Decimal("0.70")),
        ("LOT-1", "SUP-01", Decimal("0.30")),
        ("LOT-2", "SUP-05", Decimal("0.70")),
        ("LOT-2", "SUP-04", Decimal("0.30")),
    ]
    for lot_id, sid, share in alloc_plan:
        s = sup_map[sid]
        alloc_qty = int(Decimal(s["qty"]) * share)
        assert alloc_qty >= s["moq"], f"{sid} alloc {alloc_qty} < MOQ {s['moq']}"
        q_tot_a = d2(s["q_usd"] * alloc_qty)
        ddp_tot_a = d2(s["ddp_u_usd"] * alloc_qty)
        surge_a = d2(q_tot_a * peak_share * s["surge_rate"])
        fin_a = d2(ddp_tot_a * (s["fin_days"] / year_days) * wacc)
        qual_a = d2(ddp_tot_a * s["aql_loss"])
        reb_triggered = (alloc_qty >= s["reb_min"])
        reb_a = d2(q_tot_a * s["reb_rate"]) if reb_triggered else Decimal("0.00")
        reb_potential = d2(q_tot_a * s["reb_rate"])
        reb_leak = reb_potential - reb_a
        tco_a = d2(ddp_tot_a + surge_a + fin_a + qual_a - reb_a)
        tco_a_cny = d2(tco_a * usd_cny)
        alloc_details.append({
            "lot_id": lot_id, "sku": s["sku"], "sid": sid, "name": s["name"],
            "role": s["award_role"], "share": share, "alloc_qty": alloc_qty, "moq": s["moq"],
            "reb_min": s["reb_min"], "reb_triggered": reb_triggered,
            "q_tot_usd": q_tot_a, "ddp_tot_usd": ddp_tot_a,
            "surge_usd": surge_a, "fin_usd": fin_a, "qual_usd": qual_a,
            "reb_usd": reb_a, "reb_leak_usd": reb_leak,
            "tco_usd": tco_a, "tco_cny": tco_a_cny,
        })

    lot1_inc_tco = sup_map["SUP-01"]["tco_usd"]
    lot1_100_tco = sup_map["SUP-02"]["tco_usd"]
    lot1_7030_tco = sum((a["tco_usd"] for a in alloc_details if a["lot_id"] == "LOT-1"), Decimal("0.00"))
    lot2_inc_tco = sup_map["SUP-04"]["tco_usd"]
    lot2_100_tco = sup_map["SUP-05"]["tco_usd"]
    lot2_7030_tco = sum((a["tco_usd"] for a in alloc_details if a["lot_id"] == "LOT-2"), Decimal("0.00"))

    port_inc_tco = lot1_inc_tco + lot2_inc_tco
    port_100_tco = lot1_100_tco + lot2_100_tco
    port_7030_tco = lot1_7030_tco + lot2_7030_tco
    tot_reb_leak = sum((a["reb_leak_usd"] for a in alloc_details), Decimal("0.00"))

    return {
        "lots": lots, "fx_params": fx_params, "suppliers": suppliers, "sup_map": sup_map,
        "alloc_details": alloc_details,
        "summary": {
            "usd_cny": usd_cny, "eur_cny": eur_cny, "wacc": wacc,
            "base_days": base_days, "year_days": year_days, "peak_share": peak_share,
            "lot1_inc_tco": lot1_inc_tco, "lot1_100_tco": lot1_100_tco, "lot1_7030_tco": lot1_7030_tco,
            "lot2_inc_tco": lot2_inc_tco, "lot2_100_tco": lot2_100_tco, "lot2_7030_tco": lot2_7030_tco,
            "port_inc_tco": port_inc_tco, "port_100_tco": port_100_tco, "port_7030_tco": port_7030_tco,
            "save_100_usd": port_inc_tco - port_100_tco,
            "save_7030_usd": port_inc_tco - port_7030_tco,
            "tot_reb_leak_usd": tot_reb_leak,
        }
    }


E = run_engine_from_disk()
SUPS = E["suppliers"]
SUP_MAP = E["sup_map"]
ALLOCS = E["alloc_details"]
SUMM = E["summary"]
USD_CNY = SUMM["usd_cny"]


# ============ 3. 构建 6-Sheet 真实 Excel 公式交付工作簿 ============
def build_deliverable():
    wb = openpyxl.Workbook()
    fcache = {}

    # ------------------------------------------------------------
    # Sheet 2: DDP口径换算与TCO明细 (Param row 4, Supplier rows 7..12)
    # ------------------------------------------------------------
    s2_name = "DDP口径换算与TCO明细"
    ws2 = wb.create_sheet(s2_name)
    write_title(ws2, "多币种(USD/EUR/CNY)与多贸易术语(EXW/FOB/CIF/含税到仓)统一换算DDP LA-DC及TCO明细表", 27)
    put_note(ws2, 2, "统一口径：目标仓 LA-DC 美西仓（USD主核算 + USD/CNY=7.10对照；EUR/CNY=7.80）。所有换算与TCO五要素均使用Excel公式自动重算。", 27)

    # 参数锚点行 (row 4 headers, row 5 values)
    p_hdrs = ["USD/CNY", "EUR/CNY", "旺季占比", "保险费率(EXW/FOB)", "年化WACC", "基准周期(天)", "年计息天数"]
    p_vals = [7.10, 7.80, 0.55, 0.008, 0.06, 90, 365]
    write_table(ws2, 3, p_hdrs, [p_vals], fmts={1: "0.00", 2: "0.00", 3: "0%", 4: "0.0%", 5: "0.0%", 6: "0", 7: "0"})

    ws2.cell(row=6, column=1, value="一、6家候选供应商DDP LA-DC统一口径还原与TCO五要素明细（基准采购量：LOT-1 120,000件 / LOT-2 180,000个）").font = SECT_FONT

    # Columns A..AA (1..27):
    # A(1):SID B(2):Name C(3):Lot D(4):Qty E(5):CBM_u F(6):CCY G(7):Term H(8):RawPrice
    # I(9):Q_USD J(10):ExpCBM K(11):SeaCBM L(12):DutyR M(13):DstCBM
    # N(14):ExpU O(15):SeaU P(16):InsU Q(17):DutyU R(18):DstU S(19):DDP_USD T(20):DDP_CNY
    # U(21):Q_TOT V(22):DDP_TOT W(23):Surge X(24):FinDays Y(25):FinCost Z(26):QualCost AA(27):Rebate AB(28):TCO_USD AC(29):TCO_CNY
    # Let's include NetDays/Prepay/Lead/SurgeR/AQLLoss/RebMin/RebR cleanly in adjacent columns or explicit columns so formulas have ZERO hardcoded hidden values!
    h2 = [
        "供应商ID", "供应商名称", "标段", "采购量(件)", "单件CBM", "币种", "贸易术语", "原始单价",
        "原始折USD", "出口CBM费", "海运CBM费", "美国关税率", "清关CBM费",
        "出口段($/件)", "海运费($/件)", "保险费($/件)", "美国关税($/件)", "清关派送($/件)",
        "DDP单价(USD)", "DDP单价(CNY)", "原始折USD总额", "DDP到仓总额(USD)",
        "账期(天)", "预付比例", "交期(天)", "旺季加价率", "AQL损率", "返利门槛", "返利率",
        "旺季加价(USD)", "净占资天数", "资金占用(USD)", "预期质量(USD)", "年量返利(USD)",
        "TCO合计(USD)", "TCO合计(CNY)", "原价标段排名", "DDP标段排名", "口径是否反转"
    ]
    # Col mapping:
    # A1:SID, B2:Name, C3:Lot, D4:Qty, E5:CBM, F6:CCY, G7:Term, H8:Raw
    # I9:Q_USD, J10:ExpCBM, K11:SeaCBM, L12:DutyR, M13:DstCBM
    # N14:ExpU, O15:SeaU, P16:InsU, Q17:DutyU, R18:DstU, S19:DDP_USD, T20:DDP_CNY
    # U21:Q_TOT, V22:DDP_TOT, W23:NetDays, X24:Prepay, Y25:Lead, Z26:SurgeR, AA27:AQLLoss, AB28:RebMin, AC29:RebR
    # AD30:Surge, AE31:FinDays, AF32:FinCost, AG33:QualCost, AH34:Reb, AI35:TCO_USD, AJ36:TCO_CNY
    # AK37:RankRaw, AL38:RankDDP, AM39:Reversed
    r2_rows = []
    for idx, s in enumerate(SUPS):
        r = 8 + idx
        r2_rows.append([
            s["sid"], s["name"], s["lot_id"], s["qty"], float(s["cbm_u"]), s["ccy"], s["term"], float(s["raw_price"]),
            (f'=ROUND(IF(F{r}="USD",H{r},IF(F{r}="CNY",H{r}/$A$4,H{r}*$B$4/$A$4)),4)', float(s["q_usd"])),
            float(s["exp_cbm"]), float(s["sea_cbm"]), float(s["duty_rate"]), float(s["dst_cbm"]),
            (f'=IF(G{r}="EXW",ROUND(J{r}*E{r},4),0)', float(s["exp_u"])),
            (f'=IF(OR(G{r}="EXW",G{r}="FOB"),ROUND(K{r}*E{r},4),0)', float(s["sea_u"])),
            (f'=IF(OR(G{r}="EXW",G{r}="FOB"),ROUND((I{r}+N{r})*$D$4,4),0)', float(s["ins_u"])),
            (f'=IF(G{r}="含税到仓",0,ROUND(IF(G{r}="CIF",I{r},I{r}+N{r})*L{r},4))', float(s["duty_u"])),
            (f'=IF(G{r}="含税到仓",0,ROUND(M{r}*E{r},4))', float(s["dst_u"])),
            (f'=ROUND(I{r}+N{r}+O{r}+P{r}+Q{r}+R{r},4)', float(s["ddp_u_usd"])),
            (f'=ROUND(S{r}*$A$4,2)', float(s["ddp_u_cny"])),
            (f'=ROUND(I{r}*D{r},2)', float(s["q_tot_usd"])),
            (f'=ROUND(S{r}*D{r},2)', float(s["ddp_tot_usd"])),
            s["net_days"], float(s["prepay"]), s["lead_days"], float(s["surge_rate"]), float(s["aql_loss"]), s["reb_min"], float(s["reb_rate"]),
            (f'=ROUND(U{r}*$C$4*Z{r},2)', float(s["surge_usd"])),
            (f'=$F$4-W{r}+X{r}*Y{r}', float(s["fin_days"])),
            (f'=ROUND(V{r}*(AE{r}/$G$4)*$E$4,2)', float(s["fin_usd"])),
            (f'=ROUND(V{r}*AA{r},2)', float(s["qual_usd"])),
            (f'=IF(D{r}>=AB{r},ROUND(U{r}*AC{r},2),0)', float(s["reb_usd"])),
            (f'=ROUND(V{r}+AD{r}+AF{r}+AG{r}-AH{r},2)', float(s["tco_usd"])),
            (f'=ROUND(AI{r}*$A$4,2)', float(s["tco_cny"])),
            (f'=COUNTIFS($C$8:$C$13,C{r},$I$8:$I$13,"<"&I{r})+1', s["rank_raw"]),
            (f'=COUNTIFS($C$8:$C$13,C{r},$S$8:$S$13,"<"&S{r})+1', s["rank_ddp"]),
            (f'=IF(AK{r}<>AL{r},"是(反转)","否")', "是(反转)" if s["rank_reversed"] else "否"),
        ])
    write_table(ws2, 7, h2, r2_rows,
                widths=[9, 28, 8, 10, 9, 7, 10, 10,
                        10, 10, 10, 10, 10,
                        11, 11, 11, 11, 11,
                        12, 12, 14, 15,
                        8, 9, 8, 10, 9, 10, 8,
                        13, 10, 13, 13, 13,
                        15, 16, 11, 11, 11],
                fmts={4: "#,##0", 5: "0.000", 8: "#,##0.00", 9: "0.0000", 10: "0.00", 11: "0.00", 12: "0.0%", 13: "0.00",
                      14: "0.0000", 15: "0.0000", 16: "0.0000", 17: "0.0000", 18: "0.0000", 19: "0.0000", 20: "#,##0.00",
                      21: "#,##0.00", 22: "#,##0.00", 23: "0", 24: "0%", 25: "0", 26: "0.0%", 27: "0.0%", 28: "#,##0", 29: "0.0%",
                      30: "#,##0.00", 31: "0.0", 32: "#,##0.00", 33: "#,##0.00", 34: "#,##0.00", 35: "#,##0.00", 36: "#,##0.00",
                      37: "0", 38: "0"},
                formula_cache=fcache, sheet_name=s2_name)

    # ------------------------------------------------------------
    # Sheet 3: 硬性门槛与淘汰归因 (rows 5..10)
    # ------------------------------------------------------------
    s3_name = "硬性门槛与淘汰归因"
    ws3 = wb.create_sheet(s3_name)
    write_title(ws3, "6家候选供应商硬性门槛逐项核验(HT-01~06)与淘汰归因守恒表", 16)
    put_note(ws3, 2, "按 R-03 规则顺序核验 HT-01~06；命中任一红线即判定淘汰；底部检验「通过数 + 淘汰数 = 6 家」守恒。", 16)
    ws3.cell(row=3, column=1, value="一、6家候选供应商门槛逐项核验明细").font = SECT_FONT

    h3 = [
        "供应商ID", "供应商名称", "标段", "最短认证剩余(天)", "账期(天)", "MOQ(件)", "MOQ上限(件)",
        "旺季保障率", "预付比例", "AQL(Major)", "赔付比例", "OTIF率",
        "HT-01资质>=90d", "HT-02账期>=30d", "HT-03 MOQ<=上限", "HT-04旺季>=105%",
        "HT-05预付<=30%", "HT-06质量底线", "最终结论", "命中门槛及归因说明"
    ]
    r3_rows = []
    for idx, s in enumerate(SUPS):
        r = 5 + idx
        sr = 8 + idx
        fail_str = "全部通过" if s["passed"] else f"命中 {' + '.join(s['failed_hts'])}（首要：{s['primary_fail']}）"
        r3_rows.append([
            s["sid"], s["name"], s["lot_id"], s["min_cert_days"],
            (f"='{s2_name}'!W{sr}", s["net_days"]),
            s["moq"], s["moq_limit"],
            float(s["peak_cap"]), (f"='{s2_name}'!X{sr}", float(s["prepay"])),
            float(s["aql"]), float(s["penalty"]), float(s["otif"]),
            (f'=IF(D{r}>=90,"通过","未通过")', "通过" if s["ht_01"] else "未通过"),
            (f'=IF(E{r}>=30,"通过","未通过")', "通过" if s["ht_02"] else "未通过"),
            (f'=IF(F{r}<=G{r},"通过","未通过")', "通过" if s["ht_03"] else "未通过"),
            (f'=IF(H{r}>=1.05,"通过","未通过")', "通过" if s["ht_04"] else "未通过"),
            (f'=IF(I{r}<=0.3,"通过","未通过")', "通过" if s["ht_05"] else "未通过"),
            (f'=IF(AND(J{r}<=2.5,K{r}>=0.1,L{r}>=0.93),"通过","未通过")', "通过" if s["ht_06"] else "未通过"),
            (f'=IF(AND(M{r}="通过",N{r}="通过",O{r}="通过",P{r}="通过",Q{r}="通过",R{r}="通过"),"通过","淘汰")', "通过" if s["passed"] else "淘汰"),
            fail_str,
        ])
    write_table(ws3, 4, h3, r3_rows,
                widths=[9, 28, 8, 15, 9, 10, 11, 11, 9, 11, 10, 10, 14, 14, 14, 14, 14, 13, 10, 38],
                fmts={4: "0", 5: "0", 6: "#,##0", 7: "#,##0", 8: "0%", 9: "0%", 10: "0.0", 11: "0%", 12: "0.0%"},
                formula_cache=fcache, sheet_name=s3_name)

    ws3.cell(row=12, column=1, value="二、门槛核验守恒统计（分母 = 6 家候选供应商）").font = SECT_FONT
    cons3 = [
        ["候选供应商总家数（分母）", ('=COUNTA(A5:A10)', 6), "LOT-1 3家 + LOT-2 3家"],
        ["通过硬性门槛家数", ('=COUNTIF(S5:S10,"通过")', 4), "LOT-1：SUP-01、SUP-02；LOT-2：SUP-04、SUP-05"],
        ["淘汰家数", ('=COUNTIF(S5:S10,"淘汰")', 2), "SUP-03（HT-01资质临期47d + HT-05预付40%）；SUP-06（HT-02账期15d + HT-03 MOQ 11万）"],
        ["守恒校验（通过+淘汰=6）", ('=IF(B15+B16=B14,"守恒通过(4+2=6)","异常")', "守恒通过(4+2=6)"), "零遗漏可审计"],
    ]
    write_table(ws3, 13, ["统计项", "公式核验值", "明细归因"], cons3, widths=[26, 22, 68], formula_cache=fcache, sheet_name=s3_name)

    # ------------------------------------------------------------
    # Sheet 4: C1~C5加权评分与排名 (4 qualified rows 5..8, 2 ref rows 12..13)
    # ------------------------------------------------------------
    s4_name = "C1~C5加权评分与排名"
    ws4 = wb.create_sheet(s4_name)
    write_title(ws4, "通过门槛供应商 C1~C5 五维加权评分与分标段定标排名（权重 35/15/20/15/15）", 17)
    put_note(ws4, 2, "依据 R-05 规则仅对通过门槛的 4 家供应商评分排序；淘汰供应商（SUP-03/SUP-06）单列底部TCO参考而不纳入正式授标排名。", 17)
    ws4.cell(row=3, column=1, value="一、4家准入供应商 C1~C5 评分明细（Real Excel Formulas）").font = SECT_FONT

    qual_sups = [SUP_MAP["SUP-02"], SUP_MAP["SUP-01"], SUP_MAP["SUP-05"], SUP_MAP["SUP-04"]]
    sup_row_in_s2 = {s["sid"]: 8 + idx for idx, s in enumerate(SUPS)}
    sup_row_in_s3 = {s["sid"]: 5 + idx for idx, s in enumerate(SUPS)}
    h4 = [
        "供应商ID", "供应商名称", "标段", "TCO合计(USD)", "标段最低TCO(USD)",
        "C1成本(35%)", "账期(天)", "预付比例", "C2账期现金(15%)",
        "评级", "OTIF率", "AQL/赔付", "C3履约质量(20%)",
        "交期(天)", "旺季保障", "C4交期产能(15%)", "返利率", "旺季加价", "C5灵活度(15%)",
        "综合总分", "标段排名", "定标推荐角色"
    ]
    # Col mapping:
    # A1:SID, B2:Name, C3:Lot, D4:TCO, E5:MinTCO, F6:C1
    # G7:NetD, H8:Prepay, I9:C2, J10:Rating, K11:OTIF, L12:AQLPenStr, M13:C3
    # N14:Lead, O15:PeakCap, P16:C4, Q17:RebR, R18:SurgeR, S19:C5, T20:TotalScore, U21:Rank, V22:Role
    r4_rows = []
    for idx, s in enumerate(qual_sups):
        r = 5 + idx
        sr = sup_row_in_s2[s["sid"]]
        sr3 = sup_row_in_s3[s["sid"]]
        lot_range_rows = "$D$5:$D$6" if s["lot_id"] == "LOT-1" else "$D$7:$D$8"
        lot_t_rows = "$T$5:$T$6" if s["lot_id"] == "LOT-1" else "$T$7:$T$8"
        r4_rows.append([
            s["sid"], s["name"], s["lot_id"],
            (f"='{s2_name}'!AI{sr}", float(s["tco_usd"])),
            (f"=MIN({lot_range_rows})", float(s["lot_min_tco"])),
            (f"=MAX(0,ROUND(100-(D{r}/E{r}-1)*500,2))", float(s["c1"])),
            (f"='{s2_name}'!W{sr}", s["net_days"]),
            (f"='{s2_name}'!X{sr}", float(s["prepay"])),
            (f"=ROUND(0.7*IF(G{r}>=60,100,IF(G{r}>=45,80,IF(G{r}>=30,55,20)))+0.3*IF(H{r}<=0.1,100,IF(H{r}<=0.2,80,IF(H{r}<=0.3,55,20))),2)", float(s["c2"])),
            s["rating"], float(s["otif"]), f"AQL{float(s['aql'])}/赔{int(s['penalty']*100)}%",
            (f'=ROUND(0.5*IF(J{r}="A",100,IF(J{r}="B+",85,70))+0.3*IF(K{r}>=0.98,100,IF(K{r}>=0.96,85,IF(K{r}>=0.94,70,50)))+0.2*IF(AND(\'{s2_name}\'!AA{sr}=0.005,\'{s3_name}\'!K{sr3}>=0.15),100,75),2)', float(s["c3"])),
            (f"='{s2_name}'!Y{sr}", s["lead_days"]),
            float(s["peak_cap"]),
            (f"=ROUND(0.5*IF(N{r}<=40,100,IF(N{r}<=55,75,IF(N{r}<=65,55,35)))+0.5*IF(O{r}>=1.2,100,IF(O{r}>=1.1,80,IF(O{r}>=1.05,65,30))),2)", float(s["c4"])),
            (f"='{s2_name}'!AC{sr}", float(s["reb_rate"])),
            (f"='{s2_name}'!Z{sr}", float(s["surge_rate"])),
            (f"=ROUND(0.5*IF(Q{r}>=0.03,100,IF(Q{r}>=0.02,80,IF(Q{r}>=0.01,60,40)))+0.5*IF(R{r}=0,100,IF(R{r}<=0.03,75,IF(R{r}<=0.05,55,30))),2)", float(s["c5"])),
            (f"=ROUND(0.35*F{r}+0.15*I{r}+0.20*M{r}+0.15*P{r}+0.15*S{r},2)", float(s["tot_score"])),
            (f'=COUNTIF({lot_t_rows},">"&T{r})+1', s["score_rank"]),
            (f'=IF(U{r}=1,"主推(70%份额)","备选(30%份额)")', s["award_role"]),
        ])
    write_table(ws4, 4, h4, r4_rows,
                widths=[9, 28, 8, 14, 15, 11, 8, 9, 13, 7, 9, 13, 13, 8, 9, 13, 9, 9, 13, 11, 9, 15],
                fmts={4: "#,##0.00", 5: "#,##0.00", 6: "0.00", 7: "0", 8: "0%", 9: "0.00", 11: "0.0%", 13: "0.00",
                      14: "0", 15: "0%", 16: "0.00", 17: "0.0%", 18: "0.0%", 19: "0.00", 20: "0.00", 21: "0"},
                formula_cache=fcache, sheet_name=s4_name)

    ws4.cell(row=10, column=1, value="二、淘汰供应商口径参考（不参与授标，仅作反向对比与重启条件备查）").font = SECT_FONT
    elim_sups = [SUP_MAP["SUP-03"], SUP_MAP["SUP-06"]]
    el_rows = []
    for s in elim_sups:
        sr = sup_row_in_s2[s["sid"]]
        el_rows.append([
            s["sid"], s["name"], s["lot_id"], s["ccy"], s["term"], float(s["raw_price"]),
            (f"='{s2_name}'!S{sr}", float(s["ddp_u_usd"])),
            (f"='{s2_name}'!AI{sr}", float(s["tco_usd"])),
            (f"='{s2_name}'!AJ{sr}", float(s["tco_cny"])),
            f"命中 {'+'.join(s['failed_hts'])} 淘汰"
        ])
    write_table(ws4, 11,
                ["供应商ID", "供应商名称", "标段", "币种", "术语", "原币单价", "DDP单价(USD)", "参考TCO(USD)", "参考TCO(CNY)", "淘汰归因"],
                el_rows, fmts={6: "#,##0.00", 7: "0.0000", 8: "#,##0.00", 9: "#,##0.00"},
                formula_cache=fcache, sheet_name=s4_name)

    # ------------------------------------------------------------
    # Sheet 5: 商务条款与资质风险评估 (rows 5..10)
    # ------------------------------------------------------------
    s5_name = "商务条款与资质风险评估"
    ws5 = wb.create_sheet(s5_name)
    write_title(ws5, "6家供应商五维商务条款与资质履约风险矩阵（RK-01 ~ RK-05）", 13)
    put_note(ws5, 2, "严格按 R-06 规则利用公式自动评定 RK-01~05 风险等级（高/中/低），并逐家输出针对性风险缓释抓手。", 13)
    ws5.cell(row=3, column=1, value="一、五维风险自动识别与综合等级判定").font = SECT_FONT

    mitigations = {
        "SUP-01": "关税成本风险高：作30%备选快反保供；谈判改FOB宁波报价并阶梯降价4%~6%，稳步向东南亚分散产能",
        "SUP-02": "5项中风险需条款锁定：合同强制要求Q3前提交GOTS续证、账期由Net30延至Net45、AQL收严至1.5（或赔付提至15%）",
        "SUP-03": "极高风险淘汰：不予准入；须先补交GOTS续期官方受理回执并把预付由40%降至<=25%方可重启下轮评估",
        "SUP-04": "关税风险高但履约最佳：作30%备选承接爆单补货与新品；要求降低90,000件返利门槛并取消5%旺季加价",
        "SUP-05": "交期62天+产能89%双高风险：严禁100%单源！70%配额须按MOQ 70,000首单试产+逾期每日0.3%违约金+锁死双清税费封顶",
        "SUP-06": "极高风险淘汰：账期15天及MOQ 11万双双触雷；除非接受Net30+MOQ降至<=70,000+下调EXW欧元报价>=12%，否则不重启",
    }
    h5 = [
        "供应商ID", "供应商名称", "标段", "产能利用率", "RK-01资质效期", "RK-02资金账期",
        "RK-03关税术语", "RK-04交期产能", "RK-05质量稳定",
        "高风险数", "中风险数", "综合风险等级", "针对性风险缓释与风控要求"
    ]
    r5_rows = []
    for idx, s in enumerate(SUPS):
        r = 5 + idx
        sr2 = 8 + idx
        sr3 = 5 + idx
        f_rk1 = f'=IF(\'{s3_name}\'!D{sr3}<90,"高",IF(\'{s3_name}\'!D{sr3}<=270,"中","低"))'
        f_rk2 = f'=IF(OR(\'{s2_name}\'!W{sr2}<30,\'{s2_name}\'!X{sr2}>0.3),"高",IF(AND(\'{s2_name}\'!W{sr2}=30,\'{s2_name}\'!X{sr2}>=0.2),"中","低"))'
        f_rk3 = f'=IF(OR(\'{s2_name}\'!L{sr2}>=0.25,\'{s2_name}\'!G{sr2}="EXW"),"高",IF(OR(\'{s2_name}\'!G{sr2}="CIF",\'{s2_name}\'!L{sr2}>=0.10,\'{s2_name}\'!F{sr2}="EUR"),"中","低"))'
        f_rk4 = f'=IF(OR(\'{s2_name}\'!Y{sr2}>55,\'{s3_name}\'!H{sr3}<1.05,D{r}>=0.88),"高",IF(OR(\'{s2_name}\'!Y{sr2}>=45,\'{s3_name}\'!H{sr3}<=1.15),"中","低"))'
        f_rk5 = f'=IF(OR(\'{s3_name}\'!J{sr3}>2.5,\'{s3_name}\'!L{sr3}<0.94),"高",IF(OR(\'{s3_name}\'!J{sr3}=2.5,\'{s3_name}\'!L{sr3}<0.96),"中","低"))'
        f_hi = f'=COUNTIF(E{r}:I{r},"高")'
        f_md = f'=COUNTIF(E{r}:I{r},"中")'
        f_tot = f'=IF(\'{s3_name}\'!S{sr3}="淘汰","极高风险(淘汰)",IF(J{r}>=1,"高风险(控量限额)",IF(K{r}>=2,"中风险(条款缓释)","低风险")))'
        r5_rows.append([
            s["sid"], s["name"], s["lot_id"], float(s["cap_util"]),
            (f_rk1, s["rk1"]), (f_rk2, s["rk2"]), (f_rk3, s["rk3"]), (f_rk4, s["rk4"]), (f_rk5, s["rk5"]),
            (f_hi, s["high_rk_cnt"]), (f_md, s["med_rk_cnt"]), (f_tot, s["overall_risk"]),
            mitigations[s["sid"]],
        ])
    write_table(ws5, 4, h5, r5_rows,
                widths=[9, 28, 8, 11, 13, 13, 13, 13, 13, 10, 10, 16, 54],
                fmts={4: "0%", 10: "0", 11: "0"},
                formula_cache=fcache, sheet_name=s5_name)

    # ------------------------------------------------------------
    # Sheet 6: 定标配额与谈判建议
    # ------------------------------------------------------------
    s6_name = "定标配额与谈判建议"
    ws6 = wb.create_sheet(s6_name)
    write_title(ws6, "2026 睡袋与水具 70%/30% 双源定标配额测算、情景对比与靶向谈判建议", 15)
    put_note(ws6, 2, "推荐采用 70%/30% 双源稳健配额：兼顾主推降本与现役快反防线，避免 SUP-05 62天长交期与 SUP-02 AQL 2.5 单源断链风险。", 15)
    ws6.cell(row=3, column=1, value="一、70% / 30% 推荐双源定标配额与实算TCO明细（自动校验 MOQ 与返利门槛）").font = SECT_FONT

    h6_a = [
        "标段", "SKU", "供应商ID", "供应商名称", "定标定位", "份额", "分配数量(件)", "MOQ(件)",
        "MOQ校验", "返利门槛(件)", "返利是否触发", "DDP总额(USD)", "TCO合计(USD)", "TCO合计(CNY)", "返利折损预警(USD)"
    ]
    r6_a = []
    for idx, a in enumerate(ALLOCS):
        r = 5 + idx
        sr2 = sup_row_in_s2[a["sid"]]
        r6_a.append([
            a["lot_id"], a["sku"], a["sid"], a["name"], a["role"], float(a["share"]),
            a["alloc_qty"], a["moq"],
            (f'=IF(G{r}>=H{r},"满足MOQ","低于MOQ")', "满足MOQ"),
            a["reb_min"],
            (f'=IF(G{r}>=J{r},"触发","未达门槛")', "触发" if a["reb_triggered"] else "未达门槛"),
            (f"=ROUND(G{r}*'{s2_name}'!S{sr2},2)", float(a["ddp_tot_usd"])),
            (f"=ROUND(L{r}+ROUND(G{r}*'{s2_name}'!I{sr2}*'{s2_name}'!$C$4*'{s2_name}'!Z{sr2},2)+ROUND(L{r}*('{s2_name}'!AE{sr2}/'{s2_name}'!$G$4)*'{s2_name}'!$E$4,2)+ROUND(L{r}*'{s2_name}'!AA{sr2},2)-IF(G{r}>=J{r},ROUND(G{r}*'{s2_name}'!I{sr2}*'{s2_name}'!AC{sr2},2),0),2)", float(a["tco_usd"])),
            (f"=ROUND(M{r}*'{s2_name}'!$A$4,2)", float(a["tco_cny"])),
            (f"=IF(G{r}>=J{r},0,ROUND(G{r}*'{s2_name}'!I{sr2}*'{s2_name}'!AC{sr2},2))", float(a["reb_leak_usd"])),
        ])
    tot_7030_ddp = sum((a["ddp_tot_usd"] for a in ALLOCS), Decimal("0.00"))
    tot_7030_cny = sum((a["tco_cny"] for a in ALLOCS), Decimal("0.00"))
    r6_a.append([
        "双标段合计", "SW-01+SC-250", "-", "推荐70%/30%双源组合", "主推+备选", 1.0,
        ("=SUM(G5:G8)", 300000), "-", "全部满足", "-", "2触发/2未触发",
        ("=SUM(L5:L8)", float(tot_7030_ddp)),
        ("=SUM(M5:M8)", float(SUMM["port_7030_tco"])),
        ("=SUM(N5:N8)", float(tot_7030_cny)),
        ("=SUM(O5:O8)", float(SUMM["tot_reb_leak_usd"])),
    ])
    write_table(ws6, 4, h6_a, r6_a,
                widths=[10, 12, 9, 28, 14, 8, 13, 11, 10, 12, 12, 14, 15, 16, 16],
                fmts={6: "0%", 7: "#,##0", 8: "#,##0", 10: "#,##0", 12: "#,##0.00", 13: "#,##0.00", 14: "#,##0.00", 15: "#,##0.00"},
                bold_last=True, formula_cache=fcache, sheet_name=s6_name)

    ws6.cell(row=11, column=1, value="二、三情景采购成本对比（100%现役基线 vs 推荐70%/30%双源 vs 100%理论全切）").font = SECT_FONT
    scen_rows = [
        ["LOT-1 有机棉睡袋(120,000件)",
         (f"='{s2_name}'!AI8", float(SUMM["lot1_inc_tco"])),
         ("=M5+M6", float(SUMM["lot1_7030_tco"])),
         (f"='{s2_name}'!AI9", float(SUMM["lot1_100_tco"])),
         ("=B13-C13", float(SUMM["lot1_inc_tco"] - SUMM["lot1_7030_tco"])),
         ("=E13/B13", float((SUMM["lot1_inc_tco"] - SUMM["lot1_7030_tco"]) / SUMM["lot1_inc_tco"])),
         ("=B13-D13", float(SUMM["lot1_inc_tco"] - SUMM["lot1_100_tco"]))],
        ["LOT-2 喂养吸管杯(180,000个)",
         (f"='{s2_name}'!AI11", float(SUMM["lot2_inc_tco"])),
         ("=M7+M8", float(SUMM["lot2_7030_tco"])),
         (f"='{s2_name}'!AI12", float(SUMM["lot2_100_tco"])),
         ("=B14-C14", float(SUMM["lot2_inc_tco"] - SUMM["lot2_7030_tco"])),
         ("=E14/B14", float((SUMM["lot2_inc_tco"] - SUMM["lot2_7030_tco"]) / SUMM["lot2_inc_tco"])),
         ("=B14-D14", float(SUMM["lot2_inc_tco"] - SUMM["lot2_100_tco"]))],
        ["全组合计(USD)",
         ("=SUM(B13:B14)", float(SUMM["port_inc_tco"])),
         ("=SUM(C13:C14)", float(SUMM["port_7030_tco"])),
         ("=SUM(D13:D14)", float(SUMM["port_100_tco"])),
         ("=B15-C15", float(SUMM["save_7030_usd"])),
         ("=E15/B15", float(SUMM["save_7030_usd"] / SUMM["port_inc_tco"])),
         ("=B15-D15", float(SUMM["save_100_usd"]))],
        ["全组合计(CNY对照 @7.10)",
         ("=ROUND(B15*'DDP口径换算与TCO明细'!$A$4,2)", float(d2(SUMM["port_inc_tco"] * USD_CNY))),
         ("=N9", float(tot_7030_cny)),
         ("=ROUND(D15*'DDP口径换算与TCO明细'!$A$4,2)", float(d2(SUMM["port_100_tco"] * USD_CNY))),
         ("=B16-C16", float(d2(SUMM["port_inc_tco"] * USD_CNY) - tot_7030_cny)),
         ("=E16/B16", float(SUMM["save_7030_usd"] / SUMM["port_inc_tco"])),
         ("=ROUND(G15*'DDP口径换算与TCO明细'!$A$4,2)", float(d2(SUMM["save_100_usd"] * USD_CNY)))],
    ]
    write_table(ws6, 12,
                ["标段/组合", "100%现役主供基线", "推荐70%/30%双源组合", "100%理论全切最低", "70%/30%立省金额", "70%/30%降幅", "100%全切最大理论节省"],
                scen_rows,
                widths=[26, 18, 18, 18, 16, 12, 20],
                fmts={2: "#,##0.00", 3: "#,##0.00", 4: "#,##0.00", 5: "#,##0.00", 6: "0.00%", 7: "#,##0.00"},
                bold_last=True, formula_cache=fcache, sheet_name=s6_name)

    ws6.cell(row=18, column=1, value="三、靶向商务谈判策略与 ZOPA 目标矩阵").font = SECT_FONT
    neg_rows = [
        ["SUP-02 越棉佳品", "LOT-1 主推(70%)", "FOB $6.85 / Net30 / 预付20% / AQL2.5 / 旺季+2%",
         "目标FOB $6.65 / Net45 / 预付15% / AQL1.5 / 旺季0% / Q3交GOTS续证",
         "以84,000件(70%核心大单+全年锁量)换取账期延15天、取消2%旺季加价(立省$6,329.40)并收严至AQL 1.5"],
        ["SUP-01 浙江棉语", "LOT-1 备选(30%)", "EXW ¥46.86 / 返利门槛6万(折损$4,752) / 旺季+4%",
         "切换FOB宁波 $6.40 / 返利门槛降至3万 / 取消4%旺季加价(立省$5,227.20)",
         "以现役主供A级质保+30%高毛利快反订单为筹码，谈判将返利门槛调至MOQ=3万追回$4,752返利并降EXW 4%~5%"],
        ["SUP-05 泰马恒润", "LOT-2 主推(70%)", "含税到仓 ¥26.27 / Net30 / 预付25% / 交期62d / AQL2.5",
         "锁价¥25.90 / Net45 / 预付15% / 交期压至<=52d / 逾期0.3%/日违约金 / 锁定关税调价封顶",
         "首批按MOQ 70,000个试单验证产能与AQL；以126,000个大单换取交期SLA罚则与双清包税税率波动包干条款"],
        ["SUP-04 宁波润童", "LOT-2 备选(30%)", "FOB $3.05 / Net60 / 返利门槛9万(折损$3,294) / 旺季+5%",
         "FOB降至$2.92 / 返利门槛降至5万 / 旺季加价5%→2%以下",
         "以54,000个稳定备选+集团硅胶新品优先导入换取返利门槛降至MOQ=5万追回$3,294返利，保住35天快反防线"],
        ["SUP-03 / SUP-06", "淘汰池重启门槛", "SUP-03缺GOTS续证+40%预付；SUP-06 Net15+MOQ 11万",
         "SUP-03须交GOTS续期回执+预付<=25%+CIF<=€7.10；SUP-06须Net30+MOQ<=7万+EXW<=€2.80",
         "留作2026 Q4年度复审备选池，暂不授标"],
    ]
    write_table(ws6, 19, ["供应商", "定位", "现状商务条款", "ZOPA谈判底线与目标条款", "核心筹码与增效测算"], neg_rows,
                widths=[18, 15, 36, 44, 52])

    # ------------------------------------------------------------
    # Sheet 1: 汇总指标 (置于首位，全部公式联动 Sheets 2-6)
    # ------------------------------------------------------------
    s1_name = "汇总指标"
    ws1 = wb.active
    ws1.title = s1_name
    write_title(ws1, "棉朵BloomBaby 2026 睡袋与水具供应商商务条款比较与定标汇总指标", 4)
    put_note(ws1, 2, f"评估基准日：{ASOF} | 主核算币种：USD（USD/CNY=7.10、EUR/CNY=7.80）。本表核心指标全部通过 Excel 公式联动下游 5 张工作表。", 4)

    sum_rows = [
        ["标段与采购规模", "LOT-1 SW-01 (120,000件) / LOT-2 SC-250 (180,000个)",
         ("=SUM('DDP口径换算与TCO明细'!D8:D13)/3", 300000), "旺季5-8月占比55%，MOQ上限50%(60k/90k)"],
        ["候选与门槛守恒", "分母=6家：通过4家 + 淘汰2家",
         ("='硬性门槛与淘汰归因'!B15&\"通过 / \"&'硬性门槛与淘汰归因'!B16&\"淘汰\"", "4通过 / 2淘汰"),
         "SUP-03(HT-01/HT-05)、SUP-06(HT-02/HT-03)淘汰"],
        ["口径反转命中数", "双标段头名均易主（原始单价≠DDP到仓排序）",
         ("=COUNTIF('DDP口径换算与TCO明细'!AM8:AM13,\"是(反转)\")", sum(1 for s in SUPS if s["rank_reversed"])),
         "LOT-1：SUP-01($6.60→$9.9265)被SUP-02($6.85→$9.0408)反超；LOT-2：SUP-05($3.70含税直达)反超SUP-04($3.05→$4.1269)与SUP-06($3.5704→$4.2469)"],
        ["LOT-1 主推(70%) & 备选(30%)", "主推 SUP-02越棉佳品(83.33分) / 备选 SUP-01浙江棉语(73.57分)",
         ("='C1~C5加权评分与排名'!T5", float(SUP_MAP["SUP-02"]["tot_score"])),
         "100%切源TCO降$110,770.56(-9.16%)；70/30稳健组合TCO $1,135,860.10(立省$72,787.39)"],
        ["LOT-2 主推(70%) & 备选(30%)", "主推 SUP-05泰马恒润(84.08分) / 备选 SUP-04宁波润童(70.49分)",
         ("='C1~C5加权评分与排名'!T7", float(SUP_MAP["SUP-05"]["tot_score"])),
         "100%切源TCO降$93,152.73(-12.34%)；70/30稳健组合TCO $692,851.52(立省$61,912.91)"],
        ["100%现役主供基线TCO(USD)", "SUP-01(100%) + SUP-04(100%)",
         ("='定标配额与谈判建议'!B15", float(SUMM["port_inc_tco"])),
         f"折CNY ¥{float(d2(SUMM['port_inc_tco']*USD_CNY)):,.2f}"],
        ["推荐70%/30%双源组合TCO(USD)", "300,000件全量稳健配额落地总成本",
         ("='定标配额与谈判建议'!C15", float(SUMM["port_7030_tco"])),
         f"折CNY ¥{float(sum((a['tco_cny'] for a in ALLOCS), Decimal('0.00'))):,.2f}"],
        ["70%/30%立省净额(USD / 降幅)", "相对100%现役主供基线立即节降",
         ("='定标配额与谈判建议'!E15", float(SUMM["save_7030_usd"])),
         f"降幅6.86%（折CNY ¥{float(d2(SUMM['port_inc_tco']*USD_CNY) - sum((a['tco_cny'] for a in ALLOCS), Decimal('0.00'))):,.2f}）"],
        ["100%理论切源最大节省(USD)", "相对100%现役主供基线(不考虑风险缓冲)",
         ("='定标配额与谈判建议'!G15", float(SUMM["save_100_usd"])),
         f"降幅10.39%（折CNY ¥{float(d2(SUMM['save_100_usd']*USD_CNY)):,.2f}）"],
        ["现役备选返利折损预警(USD)", "30%配额跌破原返利门槛(SUP-01 6万 / SUP-04 9万)",
         ("='定标配额与谈判建议'!O9", float(SUMM["tot_reb_leak_usd"])),
         "谈判目标：将备选返利门槛下调至MOQ(3万/5万)追回$8,046.00"],
    ]
    write_table(ws1, 4, ["核心指标", "结论摘要", "实时联动数值", "口径与决策说明"],
                sum_rows, widths=[28, 44, 20, 58],
                fmts={3: "#,##0.00"}, formula_cache=fcache, sheet_name=s1_name)
    # 数量行格式微调为整数
    ws1.cell(row=5, column=3).number_format = "#,##0"

    del_path = os.path.join(DEL, "供应商商务条款比较与定标报告.xlsx")
    save_workbook_with_cache(wb, del_path, fcache)
    return del_path, fcache


del_path, fcache = build_deliverable()


# ============ 4. 落盘验证（公式存在性 + 缓存值一致性 + 文件体积 >= 3000B） ============
def verify_from_disk():
    for fn in sorted(os.listdir(ATT)):
        p = os.path.join(ATT, fn)
        sz = os.path.getsize(p)
        assert sz >= 3000, f"Attachment {fn} too small: {sz}B"
    dsz = os.path.getsize(del_path)
    assert dsz >= 3000, f"Deliverable too small: {dsz}B"

    wb_f = openpyxl.load_workbook(del_path, data_only=False)
    wb_v = openpyxl.load_workbook(del_path, data_only=True)
    assert len(wb_f.sheetnames) == 6
    formula_cnt = 0
    for sname in wb_f.sheetnames:
        ws_f = wb_f[sname]
        ws_v = wb_v[sname]
        for r_idx, (rf, rv) in enumerate(zip(ws_f.iter_rows(values_only=True), ws_v.iter_rows(values_only=True)), 1):
            for c_idx, (vf, vv) in enumerate(zip(rf, rv), 1):
                if isinstance(vf, str) and vf.startswith("="):
                    formula_cnt += 1
                    assert vv is not None, f"Missing cache at {sname}!{get_column_letter(c_idx)}{r_idx}: {vf}"
    assert formula_cnt >= 140, f"Too few formulas: {formula_cnt}"

    # 抽检关键计算表与汇总表落盘一致性
    ws2_v = wb_v["DDP口径换算与TCO明细"]
    for idx, s in enumerate(SUPS):
        rv = list(ws2_v.iter_rows(min_row=8 + idx, max_row=8 + idx, values_only=True))[0]
        assert rv[0] == s["sid"]
        assert abs(rv[18] - float(s["ddp_u_usd"])) < 0.0001
        assert abs(rv[34] - float(s["tco_usd"])) < 0.01

    ws6_v = wb_v["定标配额与谈判建议"]
    tot_row = list(ws6_v.iter_rows(min_row=15, max_row=15, values_only=True))[0]
    assert abs(tot_row[1] - float(SUMM["port_inc_tco"])) < 0.01
    assert abs(tot_row[2] - float(SUMM["port_7030_tco"])) < 0.01
    assert abs(tot_row[3] - float(SUMM["port_100_tco"])) < 0.01
    assert abs(tot_row[4] - float(SUMM["save_7030_usd"])) < 0.01
    assert abs(tot_row[6] - float(SUMM["save_100_usd"])) < 0.01

    ws1_v = wb_v["汇总指标"]
    assert ws1_v["C5"].value == 300000
    assert ws1_v["C6"].value == "4通过 / 2淘汰"
    assert ws1_v["C7"].value == sum(1 for s in SUPS if s["rank_reversed"])
    assert abs(ws1_v["C11"].value - float(SUMM["port_7030_tco"])) < 0.01
    assert abs(ws1_v["C12"].value - float(SUMM["save_7030_usd"])) < 0.01

    return formula_cnt


formula_cnt = verify_from_disk()


# ============ 5. 输出权威 stats.json ============
def dec_clean(obj):
    if isinstance(obj, Decimal):
        return float(obj)
    if isinstance(obj, dict):
        return {k: dec_clean(v) for k, v in obj.items()}
    if isinstance(obj, list):
        return [dec_clean(x) for x in obj]
    return obj


stats = {
    "scenario": {
        "brand": "棉朵BloomBaby",
        "entity": "棉朵（上海）母婴科技有限公司",
        "asof": ASOF,
        "target_warehouse": "LA-DC 美西洛杉矶海外仓",
        "fx_usd_cny": 7.10,
        "fx_eur_cny": 7.80,
        "peak_share": 0.55,
        "wacc": 0.06,
        "base_cycle_days": 90,
        "lots": {
            "LOT-1": {"sku": "SW-01", "name": "防惊跳有机棉睡袋", "qty": 120000, "moq_limit": 60000, "unit_cbm": 0.008, "total_cbm": 960.0},
            "LOT-2": {"sku": "SC-250", "name": "食品级硅胶吸管杯250ml", "qty": 180000, "moq_limit": 90000, "unit_cbm": 0.002, "total_cbm": 360.0},
        },
        "total_suppliers": 6,
        "passed_count": sum(1 for s in SUPS if s["passed"]),
        "eliminated_count": sum(1 for s in SUPS if not s["passed"]),
        "formula_count_in_deliverable": formula_cnt,
    },
    "suppliers": [dec_clean({
        "sid": s["sid"], "name": s["name"], "lot_id": s["lot_id"], "sku": s["sku"],
        "origin": s["origin"], "is_incumbent": s["is_incumbent"],
        "ccy": s["ccy"], "term": s["term"], "raw_price": s["raw_price"],
        "q_usd": s["q_usd"], "exp_u": s["exp_u"], "sea_u": s["sea_u"], "ins_u": s["ins_u"],
        "duty_u": s["duty_u"], "dst_u": s["dst_u"],
        "ddp_u_usd": s["ddp_u_usd"], "ddp_u_cny": s["ddp_u_cny"],
        "q_tot_usd": s["q_tot_usd"], "ddp_tot_usd": s["ddp_tot_usd"], "ddp_tot_cny": s["ddp_tot_cny"],
        "surge_usd": s["surge_usd"], "fin_days": s["fin_days"], "fin_usd": s["fin_usd"],
        "qual_usd": s["qual_usd"], "reb_usd": s["reb_usd"],
        "tco_usd": s["tco_usd"], "tco_cny": s["tco_cny"],
        "rank_raw": s["rank_raw"], "rank_ddp": s["rank_ddp"], "rank_tco": s["rank_tco"],
        "rank_reversed": s["rank_reversed"],
        "passed": s["passed"], "failed_hts": s["failed_hts"], "primary_fail": s["primary_fail"],
        "scores": None if not s["passed"] else {
            "c1": s["c1"], "c2": s["c2"], "c3": s["c3"], "c4": s["c4"], "c5": s["c5"],
            "total": s["tot_score"], "rank": s["score_rank"], "role": s["award_role"],
        },
        "risks": {
            "rk1_cert": s["rk1"], "rk2_fin": s["rk2"], "rk3_tariff_term": s["rk3"],
            "rk4_lead_cap": s["rk4"], "rk5_quality": s["rk5"],
            "high_cnt": s["high_rk_cnt"], "med_cnt": s["med_rk_cnt"], "overall": s["overall_risk"],
        },
    }) for s in SUPS],
    "allocation_70_30": dec_clean(ALLOCS),
    "portfolio_comparison": dec_clean({
        "lot1_incumbent_tco_usd": SUMM["lot1_inc_tco"],
        "lot1_100pct_winner_tco_usd": SUMM["lot1_100_tco"],
        "lot1_100pct_save_usd": SUMM["lot1_inc_tco"] - SUMM["lot1_100_tco"],
        "lot1_100pct_save_pct": round(float((SUMM["lot1_inc_tco"] - SUMM["lot1_100_tco"]) / SUMM["lot1_inc_tco"]) * 100, 2),
        "lot1_7030_tco_usd": SUMM["lot1_7030_tco"],
        "lot1_7030_save_usd": SUMM["lot1_inc_tco"] - SUMM["lot1_7030_tco"],
        "lot1_7030_save_pct": round(float((SUMM["lot1_inc_tco"] - SUMM["lot1_7030_tco"]) / SUMM["lot1_inc_tco"]) * 100, 2),
        "lot2_incumbent_tco_usd": SUMM["lot2_inc_tco"],
        "lot2_100pct_winner_tco_usd": SUMM["lot2_100_tco"],
        "lot2_100pct_save_usd": SUMM["lot2_inc_tco"] - SUMM["lot2_100_tco"],
        "lot2_100pct_save_pct": round(float((SUMM["lot2_inc_tco"] - SUMM["lot2_100_tco"]) / SUMM["lot2_inc_tco"]) * 100, 2),
        "lot2_7030_tco_usd": SUMM["lot2_7030_tco"],
        "lot2_7030_save_usd": SUMM["lot2_inc_tco"] - SUMM["lot2_7030_tco"],
        "lot2_7030_save_pct": round(float((SUMM["lot2_inc_tco"] - SUMM["lot2_7030_tco"]) / SUMM["lot2_inc_tco"]) * 100, 2),
        "portfolio_incumbent_tco_usd": SUMM["port_inc_tco"],
        "portfolio_incumbent_tco_cny": d2(SUMM["port_inc_tco"] * USD_CNY),
        "portfolio_100pct_tco_usd": SUMM["port_100_tco"],
        "portfolio_100pct_tco_cny": d2(SUMM["port_100_tco"] * USD_CNY),
        "portfolio_100pct_save_usd": SUMM["save_100_usd"],
        "portfolio_100pct_save_cny": d2(SUMM["save_100_usd"] * USD_CNY),
        "portfolio_100pct_save_pct": round(float(SUMM["save_100_usd"] / SUMM["port_inc_tco"]) * 100, 2),
        "portfolio_7030_tco_usd": SUMM["port_7030_tco"],
        "portfolio_7030_tco_cny": sum((a["tco_cny"] for a in ALLOCS), Decimal("0.00")),
        "portfolio_7030_save_usd": SUMM["save_7030_usd"],
        "portfolio_7030_save_cny": d2(SUMM["port_inc_tco"] * USD_CNY) - sum((a["tco_cny"] for a in ALLOCS), Decimal("0.00")),
        "portfolio_7030_save_pct": round(float(SUMM["save_7030_usd"] / SUMM["port_inc_tco"]) * 100, 2),
        "rebate_leakage_total_usd": SUMM["tot_reb_leak_usd"],
        "rebate_leakage_total_cny": d2(SUMM["tot_reb_leak_usd"] * USD_CNY),
    }),
}

with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("Attachments:", sorted(os.listdir(ATT)))
print("Deliverable:", sorted(os.listdir(DEL)), f"formulas={formula_cnt}")
for s in SUPS:
    sc = s.get("tot_score", "-")
    print(f"  {s['sid']} ({s['lot_id']} {s['term']} {s['ccy']}): q_usd={s['q_usd']} -> ddp_u={s['ddp_u_usd']} (¥{s['ddp_u_cny']}) | TCO=${s['tco_usd']:,.2f} (¥{s['tco_cny']:,.2f}) | pass={s['passed']} {s['failed_hts']} | score={sc} | risk={s['overall_risk']}")
print(f"Portfolio Incumbent=${SUMM['port_inc_tco']:,.2f} | 70/30=${SUMM['port_7030_tco']:,.2f} (save=${SUMM['save_7030_usd']:,.2f}) | 100%=${SUMM['port_100_tco']:,.2f} (save=${SUMM['save_100_usd']:,.2f}) | reb_leak=${SUMM['tot_reb_leak_usd']:,.2f}")
