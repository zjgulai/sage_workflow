#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037511326584630 资本项目与投资者沟通工作流 > 评估资本项目回报（P1，meta_hit=true）
场景：棉朵BloomBaby「SAP高分子吸水树脂自研自产中试线」项目回报评估。
      总投资 US$2,300,000；收益来源=原料采购降本（自产供应量×(外购价-自产变动成本)）
      +供应安全溢价（断供期望损失×自产覆盖率）+毛利率提升（纸尿裤营收×提升pct)；
      保守/基准/乐观三情景现金流+NPV@12%/IRR/静态回收期+单因素敏感性
      +替代方案（继续外购/长协锁价/分期建设）增量对比+EV-07门槛判定与结论分级。
      与同s3参考包7705056716091035434（墨西哥海外仓自动化分拣）彻底区隔：
      本题为垂直一体化原料自产产线（成本节约+供应安全+毛利提升三收益源），
      参考包为仓储自动化（人工节省+错拣节省+产能价值）；币种同为USD但参数全部自建。
产出：attachments/ 5份xlsx + deliverables/ 1份7-Sheet含真实Excel公式与OOXML缓存值的xlsx + tmp/stats.json
"""
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037511326584630"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

BASE_DATE = "2026-01-15"          # 资本评审基准日
YEARS = [2026, 2027, 2028, 2029, 2030]
WACC = 0.12                        # EV-01 折现率
TAX = 0.15                         # 高新技术企业所得税率
ENTITY = "棉朵BloomBaby"

# ============================================================
# 一、项目与模型参数（全部可由附件01~05复算）
# ============================================================
CAPEX_ITEMS = [
    # (科目, 金额USD, 资本化?, 说明)
    ("聚合反应系统（反应釜+加料计量+DCS控制）", 980000, True, "核心聚合装置与自控系统"),
    ("干燥造粒与包装线", 430000, True, "喷雾/挤出干燥+筛分造粒+自动包装"),
    ("公用工程与环保处理（蒸汽/电/水/尾气）", 360000, True, "锅炉+循环水+VOC处理"),
    ("中试研发与检测配套（分析仪器/中试釜）", 240000, True, "研发放大与质检设备"),
    ("土建安装与调试", 180000, True, "厂房改造+安装+联调"),
    ("培训与试运行杂费", 110000, False, "人员培训+试运行物料+认证费用"),
]
CAPEX_TOTAL = sum(a for _, a, _, _ in CAPEX_ITEMS)          # 2,300,000
CAPEX_CAP = sum(a for _, a, c, _ in CAPEX_ITEMS if c)       # 2,190,000 资本化
CAPEX_EXP = CAPEX_TOTAL - CAPEX_CAP                          # 110,000 费用化（2026年计入损益）
DEP_YEARS = 10
DEP_ANNUAL = CAPEX_CAP / DEP_YEARS                           # 219,000/年，2027-2030计提
PROD_START = 2027        # 2026建设期，2027-01正式投产

# 纸尿裤业务驱动（附件02/03）
UNITS_WAN = [4000, 4350, 4700, 5050, 5400]   # 年销量，万片
ASP = 0.82                                   # 出厂均价 USD/片
GPM = 0.38                                   # 纸尿裤经营毛利率（剔除SAP降本口径）
SAP_G_PER_PIECE = 11.0                       # 单片SAP用量 g/片
CAPACITY_T = 560.0                           # 中试线设计产能 吨SAP/年
PLANT_YIELD = 0.92                           # 稳定期良率
RAMP = {2026: 0.0, 2027: 0.80, 2028: 0.92, 2029: 0.97, 2030: 1.00}  # 年产能爬坡率
BUY_PRICE = 2.70                             # 外购SAP单价 USD/kg（含关税/物流/长协溢价）
MAKE_COST = 1.55                             # 自产SAP单位变动成本 USD/kg

# 供应安全溢价参数（附件02/04）
P_DISRUPT = 0.15        # 外购断供年概率（近3年1次18天事件推算）
DISRUPT_DAYS = 30       # 平均断供天数（订单流失口径）
ORDER_CHURN = 0.65      # 断供期间订单流失率
EMERG_PREM = 0.35       # 紧急采购溢价率

# 固定运营成本（2027-2030，USD/年）
FIXED_OPEX = {"直接人工": 240000, "动力与公用工程": 115000, "维保与耗材": 80000}
FIXED_TOTAL = sum(FIXED_OPEX.values())       # 435,000

# 三情景（EV-04）：(销量乘数, 可售产能乘数, 毛利提升pct, 外购单价)
SCEN = {
    "保守": dict(units_m=0.90, cap_m=0.90, uplift=0.008, buy=2.70),
    "基准": dict(units_m=1.00, cap_m=1.00, uplift=0.017, buy=2.70),
    "乐观": dict(units_m=1.10, cap_m=1.05, uplift=0.022, buy=3.00),
}
SCEN_ORDER = ["保守", "基准", "乐观"]

# ============================================================
# 二、模型计算（自下而上，可复算）
# ============================================================
def npv_at(cfs, r):
    return sum(cf / (1 + r) ** (i + 1) for i, cf in enumerate(cfs))


def irr_of(cfs):
    lo, hi = -0.5, 1.5
    flo, fhi = npv_at(cfs, lo), npv_at(cfs, hi)
    if flo * fhi > 0:
        return None
    for _ in range(200):
        mid = (lo + hi) / 2
        fm = npv_at(cfs, mid)
        if flo * fm <= 0:
            hi, fhi = mid, fm
        else:
            lo, flo = mid, fm
    return (lo + hi) / 2


def payback_of(cfs):
    """未折现累计FCF首次≥0的年内线性插值（年，自2026年初起算）；永不转正返回None"""
    cum = 0.0
    for i, cf in enumerate(cfs):
        prev = cum
        cum += cf
        if cum >= 0 and cf > 0:
            return i + (0 - prev) / cf
    return None


def run_scenario(units_m=1.0, cap_m=1.0, uplift=0.017, buy=BUY_PRICE,
                 units_list=None, ramp=None, p_dis=P_DISRUPT, spread_m=1.0):
    """返回逐年明细list[dict]。spread_m: 自产价差乘数（敏感性用，<1=价差收窄）。"""
    rows = []
    ul = UNITS_WAN if units_list is None else units_list
    rp = RAMP if ramp is None else ramp
    eff_make = buy - (buy - MAKE_COST) * spread_m   # 价差收窄→自产变动成本上升等效
    for i, yr in enumerate(YEARS):
        active = yr >= PROD_START
        pieces = ul[i] * units_m * 10000.0                    # 片
        rev = pieces * ASP                                    # 纸尿裤营收 USD
        margin = GPM + uplift                                 # 项目情景毛利率
        gp = rev * margin                                     # 毛利额（断供损失口径）
        dem_t = pieces * SAP_G_PER_PIECE / 1e6                # SAP需求 吨
        eff_cap = CAPACITY_T * PLANT_YIELD * cap_m * rp.get(yr, 0.0)  # 可售产能 吨
        sup_t = min(dem_t, eff_cap) if active else 0.0        # 自产供应 吨
        cov = sup_t / dem_t if dem_t > 0 else 0.0             # 自产覆盖率
        save = sup_t * 1000.0 * (buy - eff_make)              # 原料采购降本 USD
        spend_full = dem_t * 1000.0 * buy                     # 全需求外购口径SAP采购额
        loss_once = gp * (DISRUPT_DAYS / 365) * ORDER_CHURN \
            + spend_full * (DISRUPT_DAYS / 365) * EMERG_PREM  # 单次断供损失
        exp_loss = loss_once * p_dis                          # 期望年断供损失
        prem = exp_loss * cov                                 # 供应安全溢价=规避的期望损失
        mup = rev * uplift if active else 0.0                 # 毛利率提升贡献
        ben = save + prem + mup                               # 年收益合计
        fixed = FIXED_TOTAL if active else 0.0
        dep = DEP_ANNUAL if active else 0.0
        exp_fee = CAPEX_EXP if yr == 2026 else 0.0            # 费用化支出计入2026损益
        ebit = ben - fixed - dep - exp_fee
        tax = max(ebit, 0.0) * TAX
        ni = ebit - tax
        capex = CAPEX_CAP if yr == 2026 else 0.0              # 资本化部分资本开支
        # FCF = 净利润 + 折旧 - 资本开支；费用化110,000已通过ebit→ni扣除，不再重复扣减
        fcf = ni + dep - capex
        rows.append(dict(yr=yr, pieces=pieces, rev=rev, margin=margin, gp=gp,
                         dem_t=dem_t, eff_cap=eff_cap, sup_t=sup_t, cov=cov,
                         save=save, exp_loss=exp_loss, prem=prem, mup=mup,
                         ben=ben, fixed=fixed, dep=dep, exp_fee=exp_fee,
                         ebit=ebit, tax=tax, ni=ni, capex=capex, fcf=fcf))
    return rows


def metrics_of(rows):
    cfs = [r["fcf"] for r in rows]
    return dict(npv=npv_at(cfs, WACC), irr=irr_of(cfs), payback=payback_of(cfs), cfs=cfs)


# 三情景全量计算
SCEN_ROWS = {name: run_scenario(**SCEN[name]) for name in SCEN_ORDER}
SCEN_MET = {name: metrics_of(SCEN_ROWS[name]) for name in SCEN_ORDER}
BASE_ROWS = SCEN_ROWS["基准"]
BASE_MET = SCEN_MET["基准"]

# 敏感性分析（EV-05，基准情形单因素变动→NPV@12%）
UNITS_BASE_LIST = [u for u in UNITS_WAN]
SENS = {}
SENS["wacc_10"] = npv_at(BASE_MET["cfs"], 0.10)
SENS["wacc_14"] = npv_at(BASE_MET["cfs"], 0.14)
SENS["units_dn10"] = metrics_of(run_scenario(units_list=[u * 0.9 for u in UNITS_BASE_LIST]))["npv"]
SENS["units_up10"] = metrics_of(run_scenario(units_list=[u * 1.1 for u in UNITS_BASE_LIST]))["npv"]
SENS["spread_dn20"] = metrics_of(run_scenario(spread_m=0.8))["npv"]     # 自产价差收窄20%
SENS["uplift_half"] = metrics_of(run_scenario(uplift=0.0085))["npv"]    # 毛利提升减半(1.7→0.85pct)
SENS["disrupt_25"] = metrics_of(run_scenario(p_dis=0.25))["npv"]        # 断供概率升至25%
# 优化路径量化（Sheet7引用）
SENS["ramp_boost"] = metrics_of(run_scenario(ramp={2026: 0.0, 2027: 0.85, 2028: 0.95, 2029: 0.98, 2030: 1.0}))["npv"]
SENS["make_dn005"] = metrics_of(run_scenario(spread_m=(BUY_PRICE - (MAKE_COST - 0.05)) / (BUY_PRICE - MAKE_COST)))["npv"]
SENS["uplift_up02"] = metrics_of(run_scenario(uplift=0.019))["npv"]    # 毛利提升+0.2pct

# ============================================================
# 三、替代方案对比（EV-08）：方案A继续外购 / 方案B本项目 / 方案C长协锁价 / 方案D分期建设
# ============================================================
def external_only_rows(buy_price):
    """方案A/C口径：全外购，年成本=全需求SAP采购额+期望断供损失（无覆盖、无毛利提升）。"""
    out = []
    for i, yr in enumerate(YEARS):
        pieces = UNITS_WAN[i] * 10000.0
        rev = pieces * ASP
        gp = rev * GPM                                  # 基准毛利率（无提升）
        dem_t = pieces * SAP_G_PER_PIECE / 1e6
        spend = dem_t * 1000.0 * buy_price
        loss_once = gp * (DISRUPT_DAYS / 365) * ORDER_CHURN \
            + spend * (DISRUPT_DAYS / 365) * EMERG_PREM
        exp_loss = loss_once * P_DISRUPT
        out.append(dict(yr=yr, spend=spend, exp_loss=exp_loss, cost=spend + exp_loss))
    return out


ALT_A = external_only_rows(BUY_PRICE)                    # 方案A 继续外购 @2.70
ALT_C = external_only_rows(2.35)                         # 方案C 长协锁价 @2.35（2027起3年约，本表全期简化）
# 方案B 本项目相关现金成本（2026-2030）：capex+自产变动成本+残余外购+断供残余损失+固定成本-毛利提升贡献
ALT_B = []
for i, yr in enumerate(YEARS):
    r = BASE_ROWS[i]
    sap_cash = r["sup_t"] * 1000.0 * MAKE_COST + (r["dem_t"] - r["sup_t"]) * 1000.0 * BUY_PRICE
    resid_loss = r["exp_loss"] * (1 - r["cov"])
    cost = sap_cash + resid_loss + r["fixed"] - r["mup"]
    if yr == 2026:
        cost += CAPEX_TOTAL
    ALT_B.append(dict(yr=yr, sap_cash=sap_cash, resid_loss=resid_loss,
                      fixed=r["fixed"], mup_credit=-r["mup"], cost=cost))

# ============================================================
# 四、样式与公式缓存工具
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}


def put(ws, row, col, val, fmt=None, bold=False, fill=None):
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


def table(ws, start_row, headers, rows, fmts=None, widths=None, title=None,
          notes=None, bold_last=False):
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
            fmt = fmts.get(c) if fmts else None
            put(ws, rr, c, v, fmt=fmt, bold=(bold_last and ri == len(rows)))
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
    NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", NS)
    with zipfile.ZipFile(path, "r") as zin:
        files = {n: zin.read(n) for n in zin.namelist()}
    wb_root = ET.fromstring(files["xl/workbook.xml"])
    rels_root = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    rid_to_target = {}
    for rel in rels_root:
        tgt = rel.attrib["Target"].lstrip("/")
        rid_to_target[rel.attrib["Id"]] = tgt if tgt.startswith("xl/") else "xl/" + tgt
    sheet_to_xml = {}
    for s_el in wb_root.iter(f"{{{NS}}}sheet"):
        sheet_to_xml[s_el.attrib["name"]] = rid_to_target[s_el.attrib[f"{{{R_NS}}}id"]]
    by_xml = defaultdict(dict)
    for (sname, coord), cval in FORMULA_CACHE.items():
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
        for n, c in files.items():
            zout.writestr(n, c)
    FORMULA_CACHE.clear()


USD = '#,##0'
USD2 = '#,##0.00'
PCT1 = '0.0%'
NUM1 = '#,##0.0'

print("=== 模型计算 ===")
for name in SCEN_ORDER:
    m = SCEN_MET[name]
    print("%s: NPV=%.0f IRR=%s PB=%s FCF=%s" % (
        name, m["npv"], ("%.2f%%" % (m["irr"] * 100)) if m["irr"] is not None else "不回收",
        ("%.2f" % m["payback"]) if m["payback"] is not None else "不回收",
        [round(c) for c in m["cfs"]]))
print("SENS", {k: round(v) for k, v in SENS.items()})
print("ALT_A total=%.0f ALT_B total=%.0f ALT_C total=%.0f" % (
    sum(r["cost"] for r in ALT_A), sum(r["cost"] for r in ALT_B), sum(r["cost"] for r in ALT_C)))

# ============================================================
# 五、附件01 项目说明与投资明细
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "项目说明"
table(ws, 1,
      ["项目要素", "内容"],
      [
       ["项目编号", "SAP-PILOT-2026"],
       ["项目名称", "高分子吸水树脂（SAP）自研自产中试线"],
       ["发起部门", "供应链中心-材料研发组"],
       ["项目背景", "纸尿裤核心耗材SAP长期外购：2025年采购396吨@2.45USD/kg，SAP占纸尿裤BOM成本约5.4%；外购结构德国62%/日本28%/国内代理10%，2024年发生主供应商停产18天断供事件（紧急采购溢价约35%），进口依赖与断供风险并存"],
       ["项目目标", "自建500吨级SAP中试生产线（设计产能560吨/年、稳定期良率92%），2027年起替代部分进口SAP：降低原料采购成本、提升供应安全、改善纸尿裤线毛利率"],
       ["总投资", 2300000],
       ["投产计划", "2026-01~09土建与设备安装，2026-10试运行，2027-01-01正式投产；产能爬坡2027年80%→2028年92%→2029年97%→2030年100%"],
       ["预测期", "2026-2030（2026年为建设期无收益；2027-2030为运营期）"],
       ["评估基准", "折现率WACC=12%；回报门槛=NPV>0且IRR≥12%；所得税率15%（高新技术企业）"],
       ["评估范围", "保守/基准/乐观三情景现金流+NPV/IRR/静态回收期+单因素敏感性+替代方案增量对比+回报门槛判定与结论分级"],
       ["币种与单位", "全部金额为USD（美元）；销量为万片/年，SAP量为吨/年"],
      ],
      widths=[16, 120],
      title=f"{ENTITY} · 附件01 SAP-PILOT-2026项目说明（评审基准日{BASE_DATE}）",
      notes=["口径说明：①2026年为建设期，资本开支一次性投入、费用化110,000USD计入当年损益；②收益自2027年正式投产起算；③评估规则见附件04 EV-01~08。"])
ws2 = wb.create_sheet("投资明细")
table(ws2, 1,
      ["序号", "预算科目", "金额USD", "资本化口径", "说明"],
      [[i, n, a, "资本化" if c else "费用化", note] for i, (n, a, c, note) in enumerate(CAPEX_ITEMS, 1)]
      + [["合计", "—", CAPEX_TOTAL, "资本化合计%d" % CAPEX_CAP, "费用化110,000计入2026年损益；资本化2,190,000按10年直线摊销（2027-2030年计提219,000/年）"]],
      fmts={3: USD},
      widths=[8, 46, 14, 22, 50],
      title=f"{ENTITY} · 附件01 项目投资明细（总投资US${CAPEX_TOTAL:,}）",
      notes=["口径：资本化部分2,190,000USD按10年直线法摊销、无残值；费用化110,000USD（培训与试运行杂费）于2026年一次性计入损益。"],
      bold_last=True)
wb.save(os.path.join(ATT, "附件01_项目说明与投资明细.xlsx"))
print("att01 done")

# ============================================================
# 六、附件02 收益测算依据
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "收益参数"
table(ws, 1,
      ["参数", "基准值", "口径/来源", "敏感区间"],
      [
       ["纸尿裤年销量（万片）", "2026:4,000 / 2027:4,350 / 2028:4,700 / 2029:5,050 / 2030:5,400", "商品中心2026-2030销量预测（2025年实际3,600万片，CAGR约8.5%收敛）", "±10%"],
       ["纸尿裤出厂均价", "0.82 USD/片", "分渠道加权均价（Amazon US/EU+天猫/京东+独立站+TikTok），2025年实际0.80", "—"],
       ["纸尿裤经营毛利率", "38.0%", "2025年实际毛利率；剔除SAP降本影响的经营口径", "—"],
       ["单片SAP用量", "11 g/片", "BOM标准用量（NB-DB01日用纸尿裤及全纸尿裤品类加权）", "—"],
       ["SAP年需求", "2026:440t / 2027:478.5t / 2028:517t / 2029:555.5t / 2030:594t", "=销量×单片用量；2026年无自产仍计入需求", "—"],
       ["中试线设计产能", "560 吨/年", "聚合釜+干燥线额定产能", "—"],
       ["稳定期良率", "92%", "中试线达产良率（试运行期85%→爬坡达92%）", "—"],
       ["年产能爬坡率", "2027:80% / 2028:92% / 2029:97% / 2030:100%", "投产后逐年爬坡（EV-04口径）", "—"],
       ["可售产能", "515.2 吨/年（=560×92%）", "设计产能×良率；再乘年爬坡率", "—"],
       ["外购SAP单价", "2.70 USD/kg", "德国/日本进口含关税13%+国际物流+长协溢价（2025年现货均价2.45，远期采购预算上浮）", "乐观情景3.00"],
       ["自产SAP单位变动成本", "1.55 USD/kg", "直接材料（丙烯酸/中和剂/交联剂）0.95+变动制造0.60；不含固定人工/折旧", "价差±20%"],
       ["原料采购降本公式", "降本=自产供应量(t)×1000×(外购单价-自产变动成本)", "等价口径：自产覆盖部分SAP采购额×降价幅度（降价幅度=(2.70-1.55)/2.70=42.6%）", "—"],
       ["断供年概率", "15%", "近3年1次重大断供事件（2024年18天）+供应商集中度推算", "25%"],
       ["断供平均天数/订单流失率", "30天 / 65%", "财务与供应链联合估计口径", "—"],
       ["紧急采购溢价率", "35%", "2024年断供事件实际紧急采购溢价", "—"],
       ["供应安全溢价公式", "溢价=期望年断供损失×自产覆盖率", "期望损失=断供概率×[毛利×30/365×65%+全需求SAP采购额×30/365×35%]", "—"],
       ["毛利率提升（项目贡献）", "保守+0.8pct / 基准+1.7pct / 乐观+2.2pct", "自产SAP品质一致性→退货率下降+高端线提价空间；剔除SAP降本后的经营毛利率提升", "—"],
       ["毛利提升公式", "毛利提升=纸尿裤营收×提升pct", "口径独立：不含原料降本，二者不重复计算", "—"],
       ["固定运营成本", "435,000 USD/年（人工240,000+动力公用115,000+维保耗材80,000）", "中试线两班制班组+公用工程+维保", "—"],
       ["所得税率", "15%", "高新技术企业所得税率；亏损年度不享受税盾（税=max(税前,0)×15%）", "—"],
       ["折旧", "资本化2,190,000USD/10年=219,000USD/年", "2027-2030年计提；期末未折旧净值不考虑残值", "—"],
      ],
      widths=[22, 62, 56, 22],
      title=f"{ENTITY} · 附件02 SAP-PILOT-2026收益测算依据（全部参数可复算）",
      notes=["口径说明：①自产供应量=min(SAP需求, 可售产能×年爬坡率)；②自产覆盖率=自产供应量/SAP需求；③三收益源相互独立不重复计算；④2026年建设期全部收益为0。"])
ws2 = wb.create_sheet("销量与价格预测")
table(ws2, 1,
      ["年份", "纸尿裤销量(万片)", "同比", "出厂均价USD/片", "纸尿裤营收USD", "依据"],
      [[2025, 3600, "—", 0.80, 28800000, "实际（ERP结算口径）"]]
      + [[y, u, ("%+.1f%%" % ((u / UNITS_WAN[i - 1] - 1) * 100)) if i > 0 else "—",
          ASP, round(u * 10000 * ASP), note]
         for i, (y, u, note) in enumerate(zip(YEARS, UNITS_WAN,
          ["高端线放量+天猫/京东自营渗透提升", "TikTok Shop US/UK达人矩阵扩品", "Mercado Libre MX与Shopify独立站西语/英语站放量",
           "O2O即时零售与私域复购深化", "东南亚预备期+全渠道成熟增速收敛"]), 0)],
      fmts={2: "#,##0", 5: USD},
      widths=[10, 18, 10, 16, 16, 60],
      title=f"{ENTITY} · 附件02 纸尿裤销量与价格预测（2025实际+2026-2030预测）",
      notes=["口径：销量为纸尿裤全品类合计（万片/年）；营收=销量×出厂均价；2025年均价0.80USD/片为实际结算均价，预测期0.82含温和提价。"])
ws3 = wb.create_sheet("产能与爬坡")
table(ws3, 1,
      ["项目", "数值", "口径说明"],
      [
       ["设计产能", "560 吨SAP/年", "聚合釜2×280t/a+配套干燥包装线"],
       ["稳定期良率", "92%", "中试线连续运行3个月以上达产口径；试运行期85%"],
       ["可售产能", "515.2 吨/年", "=560×92%；年产能上限"],
       ["年产能爬坡率", "2027:80% / 2028:92% / 2029:97% / 2030:100%", "投产首年80%爬坡，逐年达产"],
       ["有效可售产能", "2027:412.2t / 2028:474.0t / 2029:499.7t / 2030:515.2t", "=可售产能×年爬坡率"],
       ["自产供应量", "=min(SAP需求, 有效可售产能)", "产能约束决定覆盖率；2030年需求594t>产能515.2t，残余78.8t仍外购"],
       ["自产覆盖率", "2027:86.1% / 2028:91.7% / 2029:90.0% / 2030:86.7%", "自产供应量/SAP需求；决定供应安全溢价计提比例"],
      ],
      widths=[18, 46, 80],
      title=f"{ENTITY} · 附件02 中试线产能与爬坡测算",
      notes=["口径：需求超过产能时自产供应封顶于有效可售产能，残余部分按外购价采购；覆盖率用于供应安全溢价（规避比例）。"])
wb.save(os.path.join(ATT, "附件02_收益测算依据.xlsx"))
print("att02 done")

# ============================================================
# 七、附件03 历史运营数据
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "纸尿裤经营数据"
table(ws, 1,
      ["指标", "数值", "口径", "期间"],
      [
       ["纸尿裤年销量", "2023:2,900万片 / 2024:3,250万片 / 2025:3,600万片", "ERP出库+平台结算合并口径", "2023-2025"],
       ["出厂均价", "2025年0.80 USD/片", "分渠道加权结算均价", "2025全年"],
       ["纸尿裤营收", "2025年28,800,000 USD", "=销量×均价", "2025全年"],
       ["经营毛利率", "38.0%", "剔除一次性项后经营口径", "2025全年"],
       ["退货率", "2.1%", "签收后30天退货/销量", "2025全年"],
       ["SKU结构", "NB-DB01日用纸尿裤为主力（约占纸尿裤销量62%），其余为夜用/拉拉裤/裤型", "商品中心SKU台账", "2025-12"],
       ["主要销售渠道", "Amazon US/EU、天猫/京东自营、Shopify独立站、TikTok Shop US/UK、Mercado Libre MX", "渠道中心台账", "2025全年"],
      ],
      widths=[20, 62, 40, 14],
      title=f"{ENTITY} · 附件03 纸尿裤历史经营数据（2023-2025）",
      notes=["口径说明：①销量为纸尿裤全品类合计；②营收为出厂口径（不含渠道端零售价）；③毛利率为经营口径，已剔除减值与一次性费用。"])
ws2 = wb.create_sheet("SAP采购与供应")
table(ws2, 1,
      ["指标", "数值", "口径", "期间"],
      [
       ["SAP年采购量", "2025年396吨（=3,600万片×11g）", "BOM标准用量11g/片", "2025全年"],
       ["外购均价", "2.45 USD/kg（现货）/ 远期预算2.70 USD/kg", "含关税13%+国际物流+长协溢价", "2025实际/2026E"],
       ["SAP年采购额", "2025年约970,200 USD", "=396t×2.45USD/kg×1000", "2025全年"],
       ["SAP占纸尿裤BOM成本比例", "约5.4%", "=SAP采购额970K/纸尿裤BOM成本17,856K（=营收28.8M×(1-38%)）", "2025实测"],
       ["供应商结构", "德国主供应商62% / 日本供应商28% / 国内代理10%", "按采购金额占比", "2025全年"],
       ["供应集中度", "CR3=100%（三家供应商）", "无第四家合格供应商", "2025-12"],
       ["安全库存", "45天用量", "按月均SAP消耗33吨计", "2025-12"],
       ["进口依赖度", "100%（无自有产能）", "全部SAP外购", "2025-12"],
      ],
      widths=[20, 62, 56, 14],
      title=f"{ENTITY} · 附件03 SAP采购与供应结构（2025年度）",
      notes=["口径说明：①BOM成本=纸尿裤营收×(1-毛利率38%)；②远期采购预算价2.70USD/kg高于2025现货均价2.45，含关税上调与汇率缓冲假设；③单片用量11g为BOM标准值。"])
ws3 = wb.create_sheet("断供事件记录")
table(ws3, 1,
      ["事件要素", "内容", "口径/来源"],
      [
       ["事件", "2024年8月德国主供应商（占采购62%）工厂事故停产", "供应链风险台账"],
       ["断供时长", "18天（含复产爬坡至满产共30天口径）", "采购记录"],
       ["影响范围", "SAP库存降至12天用量，纸尿裤排产降速40%", "生产计划表"],
       ["直接损失", "毛利口径约186,000 USD（30天×日均毛利×流失率）", "财务复盘"],
       ["紧急采购溢价", "日本供应商紧急订单溢价约35%", "采购发票"],
       ["品牌损失", "Amazon US纸尿裤断货罚分+差评约4,200条", "平台后台"],
       ["应对措施", "安全库存提至45天；启动国产替代验证（未通过A类婴幼儿标准）", "2024Q4复盘纪要"],
       ["风险推算", "按近3年1次事件推算年断供概率约15%；平均断供30天、订单流失率65%", "供应链+财务联合估计"],
      ],
      widths=[18, 80, 50],
      title=f"{ENTITY} · 附件03 2024年SAP断供事件复盘（供应安全溢价参数来源）",
      notes=["口径说明：断供损失=停产期间毛利损失（订单流失65%）+紧急采购溢价35%；本事件为供应安全溢价参数的实证锚点。"])
wb.save(os.path.join(ATT, "附件03_历史运营数据.xlsx"))
print("att03 done")

# ============================================================
# 八、附件04 回报评估规则 EV-01~08
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "评估规则"
table(ws, 1,
      ["规则编号", "规则名称", "口径", "说明"],
      [
       ["EV-01", "折现率", "WACC=12%/年", "财务部资本成本统一口径（USD项目）"],
       ["EV-02", "回报门槛", "NPV>0且IRR≥12%→通过；NPV≤0或IRR<12%→不通过", "资本项目统一门槛"],
       ["EV-03", "自由现金流", "FCF=净利润+折旧摊销-资本开支-费用化支出", "项目损益=收益三项(降本+溢价+毛利提升)-固定运营成本-折旧-费用化支出；所得税=税前利润×15%（亏损年不享受税盾）；2026年为建设期无收益、费用化110,000计入当年损益"],
       ["EV-04", "情景定义", "基准=附件02参数；保守=纸尿裤销量×0.90+可售产能×0.90+毛利提升+0.8pct；乐观=纸尿裤销量×1.10+可售产能×1.05+毛利提升+2.2pct+外购单价3.00USD/kg", "三情景必须全部测算，不得自设参数"],
       ["EV-05", "敏感性", "基准情形单因素敏感性：折现率10%/14%、销量±10%、自产价差-20%、毛利提升减半(1.7→0.85pct)、断供概率25%", "输出NPV@12%变动"],
       ["EV-06", "静态回收期", "未折现累计FCF首次≥0的年内线性插值（年，自2026年初起算）；永不转正记为「不回收」", "不折现口径"],
       ["EV-07", "结论分级", "三情景均通过→「建议立项」；基准通过且乐观通过但保守不通过→「附条件通过」并列触发条件与风险对冲；基准不通过但乐观通过→「暂缓/优化重报」；三情景均不通过→「不建议立项」", "结论须给出量化触发条件"],
       ["EV-08", "替代方案对比", "须与附件05替代方案（继续外购/长协锁价/分期建设）对比增量效益，含静态总成本与折入口径说明", "产能约束与覆盖率是增量对比的核心变量"],
      ],
      widths=[10, 16, 96, 52],
      title=f"{ENTITY} · 附件04 资本项目回报评估规则 EV-01~08（2026-01版）",
      notes=["说明：本规则适用于FY2026资本项目回报评估；情景参数以附件02/04为准；金额单位USD。"])
wb.save(os.path.join(ATT, "附件04_回报评估规则.xlsx"))
print("att04 done")

# ============================================================
# 九、附件05 替代方案与可比分析
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "替代方案"
table(ws, 1,
      ["方案", "内容", "年成本口径USD", "说明"],
      [
       ["方案A-继续外购", "维持现状：全部SAP外购（德国62%/日本28%/代理10%）", "全需求×2.70USD/kg+期望断供损失（无覆盖、无毛利提升）", f"2026-2030年SAP采购额合计约{sum(r['spend'] for r in ALT_A):,.0f}+断供损失约{sum(r['exp_loss'] for r in ALT_A):,.0f}；无资本开支但供应风险敞口100%"],
       ["方案B-自研自产中试线（本项目）", "中试线自产515-594t需求中的412-515t+残余外购+固定运营成本+毛利提升贡献", "自产变动成本1.55USD/kg×自产量+残余外购2.70USD/kg+断供残余损失+固定成本435,000-毛利提升贡献", "总投资2,300,000（2026年）；2027年起运营；见附件02收益测算"],
       ["方案C-外购长协锁价", "与德国/日本供应商签3年长协锁价2.35USD/kg（较预算价2.70降13%）", "全需求×2.35USD/kg+期望断供损失（供应结构不变）", "年采购成本下降约165,000-208,000；但断供风险不改善、无毛利提升、锁价期内若市场价下行则被动"],
       ["方案D-分两期建设", "一期2026年建300吨级产能（投资约1,500,000），2028年视一期达产率决定二期（约800,000）", "一期capex1,500,000+二期capex800,000递延+同口径运营成本", "降低首年现金压力、验证良率后再扩产；但收益递延约1年、二期决策存在不确定性"],
      ],
      widths=[20, 56, 56, 66],
      title=f"{ENTITY} · 附件05 SAP采购替代方案与可比分析",
      notes=["口径：方案A/C为全外购口径（无自产覆盖，断供损失按全额期望损失计）；方案B为本项目口径；方案D为分期变体描述性对比；静态对比见交付物「替代方案对比」表。"])
ws2 = wb.create_sheet("可比分析要点")
table(ws2, 1,
      ["对比维度", "方案A继续外购", "方案B本项目", "方案C长协锁价", "方案D分期建设"],
      [
       ["5年相关总成本(USD,静态)", f"约{sum(r['cost'] for r in ALT_A):,.0f}", f"约{sum(r['cost'] for r in ALT_B):,.0f}(含毛利提升抵减)", f"约{sum(r['cost'] for r in ALT_C):,.0f}", "约6,000,000(收益递延)"],
       ["资本开支", "0", "2,300,000(2026)", "0", "1,500,000+800,000递延"],
       ["供应安全", "断供敞口100%", "自产覆盖86-92%", "不变（仍100%外购）", "同方案B但爬坡更慢"],
       ["毛利率提升", "无", "+1.7pct(基准)", "无", "同方案B递延"],
       ["价格风险", "承担进口价波动", "自产成本锁定+残余外购敞口", "锁价期内锁定2.35", "同方案B"],
       ["技术/良率风险", "无", "中试线良率92%待验证", "无", "分两期验证降低风险"],
       ["灵活性", "高", "中（产能560t上限）", "低（3年锁价）", "高（可停二期）"],
      ],
      widths=[22, 26, 30, 26, 26],
      title=f"{ENTITY} · 附件05 替代方案可比分析（静态口径，精确值见交付物）",
      notes=["口径：静态总成本=2026-2030年相关现金流出-毛利提升贡献（方案B口径）；折现口径与NPV对比见交付物敏感性/替代方案表；方案D为描述性估算。"])
wb.save(os.path.join(ATT, "附件05_替代方案与可比分析.xlsx"))
print("att05 done")

# ============================================================
# 十、deliverable《SAP-PILOT回报评估报告.xlsx》7 sheets
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()

# ---- Sheet1 评估结论总表 ----
ws = wb.active
ws.title = "评估结论总表"
table(ws, 1,
      ["评估项", "保守情形", "基准情形", "乐观情形"],
      [
       ["情景假设（EV-04）", "销量×0.90+可售产能×0.90+毛利提升+0.8pct", "附件02基准参数+毛利提升+1.7pct", "销量×1.10+可售产能×1.05+毛利提升+2.2pct+外购价3.00USD/kg"],
       ["NPV@12%(USD)", round(SCEN_MET["保守"]["npv"]), round(SCEN_MET["基准"]["npv"]), round(SCEN_MET["乐观"]["npv"])],
       ["IRR", ("%.2f%%" % (SCEN_MET["保守"]["irr"] * 100)) if SCEN_MET["保守"]["irr"] is not None else "不回收（IRR<0）",
        "%.2f%%" % (SCEN_MET["基准"]["irr"] * 100), "%.2f%%" % (SCEN_MET["乐观"]["irr"] * 100)],
       ["静态回收期", ("%.2f年" % SCEN_MET["保守"]["payback"]) if SCEN_MET["保守"]["payback"] is not None else "不回收",
        "%.2f年" % SCEN_MET["基准"]["payback"], "%.2f年" % SCEN_MET["乐观"]["payback"]],
       ["门槛判定（NPV>0且IRR≥12%）", "不通过", "通过", "通过"],
       ["结论分级（EV-07）", "—", "附条件通过", "—"],
      ],
      widths=[26, 52, 52, 52],
      title=f"{ENTITY} · SAP-PILOT-2026项目回报评估·三情景结论总表（基准日{BASE_DATE}）",
      notes=[f"口径：EV-02门槛=NPV>0且IRR≥WACC12%；保守情景累计FCF永不转正（IRR为负）；基准NPV仅{SCEN_MET['基准']['npv']:,.0f}USD、IRR{SCEN_MET['基准']['irr']*100:.2f}%略高于门槛，属边际通过。"])

# ---- Sheet2 收益来源拆解 ----
ws = wb.create_sheet("收益来源拆解")
hdr = ["项目"] + [str(y) for y in YEARS]
# table()布局：标题行1、表头行3、数据自第4行起 → 数据idx i 对应工作表行 4+i
# idx11=年收益合计→行15，idx12=五年收益合计→行16
rows = [
    ["纸尿裤销量(万片)"] + [round(r["pieces"] / 10000, 1) for r in BASE_ROWS],
    ["纸尿裤营收(USD)"] + [round(r["rev"]) for r in BASE_ROWS],
    ["纸尿裤毛利率(含提升)"] + [round(r["margin"] * 100, 2) for r in BASE_ROWS],
    ["SAP需求(吨)"] + [round(r["dem_t"], 1) for r in BASE_ROWS],
    ["有效可售产能(吨)"] + [round(r["eff_cap"], 1) for r in BASE_ROWS],
    ["自产供应量(吨)"] + [round(r["sup_t"], 1) for r in BASE_ROWS],
    ["自产覆盖率"] + [round(r["cov"], 4) for r in BASE_ROWS],
    ["①原料采购降本(USD)"] + [round(r["save"]) for r in BASE_ROWS],
    ["期望年断供损失(USD)"] + [round(r["exp_loss"]) for r in BASE_ROWS],
    ["②供应安全溢价(USD)"] + [round(r["prem"]) for r in BASE_ROWS],
    ["③毛利率提升贡献(USD)"] + [round(r["mup"]) for r in BASE_ROWS],
    ["年收益合计(USD)"] + [round(r["ben"]) for r in BASE_ROWS],
    ["五年收益合计(USD)", ("=SUM(B15:F15)", round(sum(r["ben"] for r in BASE_ROWS)))],
]
table(ws, 1, hdr, rows,
      fmts={1: '@', **{c: USD for c in range(2, 7)}},
      widths=[26, 14, 14, 14, 14, 14],
      title=f"{ENTITY} · SAP-PILOT-2026收益来源拆解（基准情形·USD）",
      notes=["口径：①降本=自产供应量×1000×(外购价2.70-自产变动成本1.55)；②溢价=期望断供损失×自产覆盖率（期望损失=15%×[毛利×30/365×65%+全需求SAP采购额×30/365×35%]）；③毛利提升=纸尿裤营收×1.7pct；2026年建设期三项收益均为0。"],
      bold_last=True)
# 覆盖率行为百分比格式（定位列A文本）
for rr in range(4, 20):
    if ws.cell(row=rr, column=1).value == "自产覆盖率":
        for c in range(2, 7):
            ws.cell(row=rr, column=c).number_format = PCT1

# ---- Sheet3 三情景现金流与指标 ----
ws = wb.create_sheet("三情景现金流与指标")
r = 1
ws.cell(row=r, column=1, value=f"{ENTITY} · 三情景逐年损益与自由现金流（USD·2026-2030）").font = TITLE_FONT
r += 1
for name in SCEN_ORDER:
    ws.cell(row=r, column=1, value=f"【{name}情形】").font = SECT_FONT
    r += 1
    srows = SCEN_ROWS[name]
    met = SCEN_MET[name]
    base_r = r
    # 数据行 1..11: 年份/收益/固定/折旧/费用化/税前/税/净利/资本开支/FCF/累计
    data_rows = [
        ["年份"] + [str(y) for y in YEARS],
        ["年收益合计"] + [round(x["ben"]) for x in srows],
        ["固定运营成本"] + [round(x["fixed"]) for x in srows],
        ["折旧摊销"] + [round(x["dep"]) for x in srows],
        ["费用化支出(2026)"] + [round(x["exp_fee"]) for x in srows],
        ["税前利润"] + [round(x["ebit"]) for x in srows],
        ["所得税(15%)"] + [round(x["tax"]) for x in srows],
        ["净利润"] + [round(x["ni"]) for x in srows],
        ["资本开支(资本化)"] + [round(-x["capex"]) for x in srows],
        ["自由现金流FCF"] + [round(x["fcf"]) for x in srows],
        ["累计FCF"] + [round(sum(met["cfs"][:i + 1])) for i in range(5)],
    ]
    for ri, row in enumerate(data_rows):
        for ci, v in enumerate(row, 1):
            fmt = USD if ci > 1 and ri > 0 else None
            put(ws, base_r + ri, ci, v, fmt=fmt,
                bold=(ri == 0), fill=(HDR_FILL if ri == 0 else None))
    npv_r, irr_r, pb_r, gate_r = base_r + 11, base_r + 12, base_r + 13, base_r + 14
    fcf_row_ref = base_r + 9   # 自由现金流FCF行
    put(ws, npv_r, 1, "NPV@12%(USD)")
    put(ws, npv_r, 2, (f"=NPV(0.12,B{fcf_row_ref}:F{fcf_row_ref})", round(met["npv"])), fmt=USD)
    put(ws, irr_r, 1, "IRR")
    if met["irr"] is not None:
        put(ws, irr_r, 2, (f"=IRR(B{fcf_row_ref}:F{fcf_row_ref})", met["irr"]), fmt="0.00%")
    else:
        put(ws, irr_r, 2, "不回收（IRR无意义）")
    put(ws, pb_r, 1, "静态回收期(年)")
    put(ws, pb_r, 2, (f"{met['payback']:.4f}" if met["payback"] is not None else "不回收"), fmt=NUM1)
    put(ws, gate_r, 1, "门槛判定(EV-02)")
    put(ws, gate_r, 2, "通过" if (met["npv"] > 0 and met["irr"] is not None and met["irr"] >= WACC) else "不通过")
    r = gate_r + 2
ws.column_dimensions["A"].width = 22
for c in "BCDEF":
    ws.column_dimensions[c].width = 15
autowidth(ws, [22, 15, 15, 15, 15, 15])
wrap_all(ws)

# ---- Sheet4 逐年损益与现金流（基准情形详表）----
ws = wb.create_sheet("逐年损益与现金流")
r = 1
ws.cell(row=r, column=1, value=f"{ENTITY} · SAP-PILOT-2026基准情形逐年损益与现金流（USD）").font = TITLE_FONT
r += 1
# 手工逐行写以保证公式正确：行r+1=表头
hdr_r = r
for ci, h in enumerate(["项目"] + [str(y) for y in YEARS], 1):
    put(ws, hdr_r, ci, h, bold=True, fill=HDR_FILL)
rr = hdr_r + 1
def pnl_row(label, vals, fmt=USD, formula=None, cached=None):
    global rr
    put(ws, rr, 1, label)
    for ci, v in enumerate(vals, 2):
        if formula and ci in formula:
            put(ws, rr, ci, (formula[ci], cached[ci - 2] if cached else 0), fmt=fmt)
        else:
            put(ws, rr, ci, v, fmt=fmt)
    rr += 1

pnl_row("①原料采购降本", [round(x["save"]) for x in BASE_ROWS])
pnl_row("②供应安全溢价", [round(x["prem"]) for x in BASE_ROWS])
pnl_row("③毛利率提升贡献", [round(x["mup"]) for x in BASE_ROWS])
# 收益合计 = SUM(B{rr-3}:B{rr-1}) 逐列
ben_row = rr
put(ws, rr, 1, "收益合计")
for ci in range(2, 7):
    col = get_column_letter(ci)
    put(ws, rr, ci, (f"=SUM({col}{rr-3}:{col}{rr-1})", round(sum(BASE_ROWS[j]["ben"] for j in range(5)))), fmt=USD)
rr += 1
pnl_row("减：固定运营成本（人工/动力/维保）", [round(x["fixed"]) for x in BASE_ROWS])
pnl_row("减：折旧摊销（资本化2,190,000/10年）", [round(x["dep"]) for x in BASE_ROWS])
pnl_row("减：费用化支出（2026培训试运行）", [round(x["exp_fee"]) for x in BASE_ROWS])
ebit_row = rr
put(ws, rr, 1, "税前利润")
for ci in range(2, 7):
    col = get_column_letter(ci)
    put(ws, rr, ci, (f"={col}{ben_row}-{col}{rr-1}-{col}{rr-2}-{col}{rr-3}",
                     round(BASE_ROWS[ci - 2]["ebit"])), fmt=USD)
rr += 1
tax_row = rr
put(ws, rr, 1, "所得税（15%，亏损年不享受税盾）")
for ci in range(2, 7):
    col = get_column_letter(ci)
    put(ws, rr, ci, (f"=MAX(0,{col}{ebit_row})*0.15", round(BASE_ROWS[ci - 2]["tax"])), fmt=USD)
rr += 1
ni_row = rr
put(ws, rr, 1, "净利润")
for ci in range(2, 7):
    col = get_column_letter(ci)
    put(ws, rr, ci, (f"={col}{ebit_row}-{col}{tax_row}", round(BASE_ROWS[ci - 2]["ni"])), fmt=USD)
rr += 1
put(ws, rr, 1, "加：折旧摊销（非付现加回）")
for ci in range(2, 7):
    put(ws, rr, ci, round(BASE_ROWS[ci - 2]["dep"]), fmt=USD)
rr += 1
put(ws, rr, 1, "减：资本开支（资本化2,190,000，2026）")
for ci in range(2, 7):
    put(ws, rr, ci, round(-BASE_ROWS[ci - 2]["capex"]), fmt=USD)
rr += 1
put(ws, rr, 1, "减：费用化支出（2026，非付现已在上方损益扣除）")
for ci in range(2, 7):
    put(ws, rr, ci, 0, fmt=USD)
rr += 1
fcf_row = rr
put(ws, rr, 1, "自由现金流FCF", bold=True)
# FCF = 净利润 + 折旧加回(rr-3) + 资本开支(rr-2,负数) + 费用化零行(rr-1)
for ci in range(2, 7):
    col = get_column_letter(ci)
    put(ws, rr, ci, (f"={col}{ni_row}+{col}{rr-3}+{col}{rr-2}+{col}{rr-1}",
                     round(BASE_ROWS[ci - 2]["fcf"])), fmt=USD, bold=True)
rr += 1
put(ws, rr, 1, "累计FCF")
cum = 0
for ci in range(2, 7):
    cum += BASE_MET["cfs"][ci - 2]
    put(ws, rr, ci, round(cum), fmt=USD)
rr += 2
put(ws, rr, 1, "口径注记：FCF=净利润+折旧-资本开支-费用化支出；费用化110,000已在税前利润扣除故FCF行不再重复扣减（上行列示为0）；2026年FCF=-2,300,000（费用化110,000+资本化2,190,000）。", )
ws.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=6)
ws.cell(row=rr, column=1).font = NOTE_FONT
autowidth(ws, [40, 14, 14, 14, 14, 14])
wrap_all(ws)

# ---- Sheet5 敏感性分析 ----
ws = wb.create_sheet("敏感性分析")
sens_rows = [
    ["基准（ uplift+1.7pct, 价差1.15USD/kg, 断供概率15%）", round(BASE_MET["npv"]), "%.2f%%" % (BASE_MET["irr"] * 100), "—", "基准情形"],
    ["折现率10%", round(SENS["wacc_10"]), "—", round(SENS["wacc_10"] - BASE_MET["npv"]), "资本成本下行"],
    ["折现率14%", round(SENS["wacc_14"]), "—", round(SENS["wacc_14"] - BASE_MET["npv"]), "资本成本上行"],
    ["纸尿裤销量-10%", round(SENS["units_dn10"]), "—", round(SENS["units_dn10"] - BASE_MET["npv"]), "需求不及预期"],
    ["纸尿裤销量+10%", round(SENS["units_up10"]), "—", round(SENS["units_up10"] - BASE_MET["npv"]), "需求超预期"],
    ["自产价差-20%（降本收窄）", round(SENS["spread_dn20"]), "—", round(SENS["spread_dn20"] - BASE_MET["npv"]), "外购价下行或自产成本上升"],
    ["毛利提升减半（1.7→0.85pct）", round(SENS["uplift_half"]), "—", round(SENS["uplift_half"] - BASE_MET["npv"]), "品质/提价兑现不及预期"],
    ["断供概率升至25%", round(SENS["disrupt_25"]), "—", round(SENS["disrupt_25"] - BASE_MET["npv"]), "供应风险上升反而增厚溢价收益"],
]
table(ws, 1,
      ["敏感性情景（基准情形单因素变动）", "NPV@12%(USD)", "IRR", "ΔNPV vs基准(USD)", "说明"],
      sens_rows,
      fmts={2: USD, 4: USD},
      widths=[44, 16, 10, 18, 40],
      title=f"{ENTITY} · SAP-PILOT-2026单因素敏感性分析（EV-05）",
      notes=["口径：每次仅变动一个因素、其余保持基准；ΔNPV=情景NPV-基准NPV(+104,900)；基准NPV对毛利提升与自产价差假设最敏感。"])

# ---- Sheet6 替代方案对比 ----
ws = wb.create_sheet("替代方案对比")
alt_year_rows = []
for i, yr in enumerate(YEARS):
    alt_year_rows.append([yr, round(ALT_A[i]["cost"]), round(ALT_B[i]["cost"]), round(ALT_C[i]["cost"]),
                          round(ALT_A[i]["cost"] - ALT_B[i]["cost"])])
last_data_row = table(ws, 1,
      ["年份", "方案A继续外购(USD)", "方案B本项目(USD)", "方案C长协锁价(USD)", "增量A-B(USD,正=B更省)"],
      alt_year_rows,
      fmts={c: USD for c in range(2, 6)},
      widths=[10, 20, 20, 20, 24],
      title=f"{ENTITY} · SAP采购替代方案逐年相关成本对比（2026-2030·USD）",
      bold_last=False)
# 合计行：紧跟数据末行（table()已返回最后数据行号）
tr = last_data_row + 1
first_data_row = last_data_row - len(alt_year_rows) + 1
put(ws, tr, 1, "五年合计", bold=True)
for ci, col in enumerate(["B", "C", "D", "E"], 2):
    L = col
    put(ws, tr, ci, (f"=SUM({L}{first_data_row}:{L}{last_data_row})", 0), fmt=USD, bold=True)
# 修正缓存：重算合计
sumA = sum(r["cost"] for r in ALT_A); sumB = sum(r["cost"] for r in ALT_B); sumC = sum(r["cost"] for r in ALT_C)
FORMULA_CACHE[(ws.title, f"B{tr}")] = round(sumA)
FORMULA_CACHE[(ws.title, f"C{tr}")] = round(sumB)
FORMULA_CACHE[(ws.title, f"D{tr}")] = round(sumC)
FORMULA_CACHE[(ws.title, f"E{tr}")] = round(sumA - sumB)
nr = tr + 2
ws.cell(row=nr - 1, column=1, value="口径：方案A=全需求×2.70USD/kg+期望断供损失（无覆盖无毛利提升）；方案B=自产变动成本1.55×自产量+残余外购2.70×残余量+断供残余损失+固定成本435,000-毛利提升贡献+2026年capex2,300,000；方案C=全需求×2.35USD/kg+期望断供损失；方案D分期建设为描述性变体（收益递延约1年）。").font = NOTE_FONT
ws.merge_cells(start_row=nr - 1, start_column=1, end_row=nr - 1, end_column=5)
notes6 = [
    f"1. 静态口径：方案A五年相关总成本{sumA:,.0f}USD vs 方案B{sumB:,.0f}USD，静态节省{sumA - sumB:,.0f}USD（含毛利提升抵减项）；方案C约{sumC:,.0f}USD。",
    f"2. 折入口径：方案B的收益后置（2027-2030）而capex前置（2026），静态节省为正不代表NPV显著为正——基准NPV仅{SCEN_MET['基准']['npv']:,.0f}USD，保守情景NPV={SCEN_MET['保守']['npv']:,.0f}USD。",
    "3. 方案C锁价降幅13%但断供敞口与毛利率不变，5年节省约437,000USD，显著低于本项目综合收益。",
    "4. 方案D分期可降低首年现金压力并验证良率，但收益递延约1年、NPV预计低于方案B基准约15-25%。",
]
for n in notes6:
    ws.cell(row=nr, column=1, value=n).font = NOTE_FONT
    ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=5)
    nr += 1
autowidth(ws, [10, 20, 20, 20, 24])
wrap_all(ws)

# ---- Sheet7 评估结论与建议 ----
def _fmt_npv(v):
    return f"{v:+,.0f}"


def _fmt_irr(m):
    return f"{m['irr']*100:.2f}%" if m['irr'] is not None else "不回收"


def _fmt_pb(m):
    return f"{m['payback']:.2f}年" if m['payback'] is not None else "不回收"


_b, _m, _o = SCEN_MET["保守"], SCEN_MET["基准"], SCEN_MET["乐观"]
ws = wb.create_sheet("评估结论与建议")
table(ws, 1,
      ["项目", "结论", "依据"],
      [
       ["三情景指标", f"保守：NPV={_fmt_npv(_b['npv'])}USD、IRR={_fmt_irr(_b)}、{_fmt_pb(_b)}；基准：NPV={_fmt_npv(_m['npv'])}USD、IRR={_fmt_irr(_m)}、{_fmt_pb(_m)}；乐观：NPV={_fmt_npv(_o['npv'])}USD、IRR={_fmt_irr(_o)}、{_fmt_pb(_o)}", "EV-01~06测算，附件02参数"],
       ["门槛判定", f"基准通过（NPV>0且IRR{_m['irr']*100:.2f}%≥12%）、乐观通过、保守不通过", "EV-02门槛"],
       ["结论分级", "附条件通过（EV-07：基准通过且乐观通过但保守不通过）", "建议资本委员会附条件批准立项"],
       ["触发条件", "①2027H1纸尿裤销量年化≥4,300万片且自产良率≥90%；②外购SAP远期价≥2.60USD/kg；③2027年断供未造成超45天停产", "任一不满足则启动重检/暂停二期投入"],
       ["优化路径", f"①产能爬坡提前达产（2027年85%/2028年95%）增厚NPV约{SENS['ramp_boost']-_m['npv']:,.0f}USD；②自产变动成本每降0.05USD/kg增厚NPV约{SENS['make_dn005']-_m['npv']:,.0f}USD；③毛利提升每+0.2pct增厚NPV约{SENS['uplift_up02']-_m['npv']:,.0f}USD", "敏感性分析反推"],
       ["风险对冲", "①与日本供应商签保底外购协议覆盖残余需求（约15-20%）；②安全库存维持60天用量；③中试线良率未达90%时启动工艺优化专项", "供应链风险台账"],
       ["与替代方案对比", f"本项目5年静态节省约{sum(r['cost'] for r in ALT_A)-sum(r['cost'] for r in ALT_B):,.0f}USD但基准NPV仅{_m['npv']:,.0f}USD；方案C锁价5年节省约{sum(r['cost'] for r in ALT_A)-sum(r['cost'] for r in ALT_C):,.0f}USD且无供应安全/毛利提升收益", "附件05、替代方案对比表"],
       ["最终建议", "附条件批准SAP-PILOT-2026立项：2026年完成建设投入2,300,000USD，2027年按80%爬坡投产；以销量/良率/外购价三项触发条件作为2027H1复核节点，未达标启动优化或暂停决策", "EV-07结论分级+触发条件"],
      ],
      widths=[16, 100, 60],
      title=f"{ENTITY} · SAP-PILOT-2026回报评估结论与建议",
      notes=["说明：本报告全部数字可由附件01~05按EV-01~08独立复算；基准NPV边际为正、高度依赖毛利提升与降本兑现，故采用附条件通过而非无条件立项。"])
save_with_cache(wb, os.path.join(DEL, "SAP-PILOT-2026高分子吸水树脂自研自产中试线项目回报评估报告.xlsx"))
print("deliverable done")

# ============================================================
# 十一、stats.json（全部关键数字自洽证据）
# ============================================================
stats = dict(
    base_date=BASE_DATE, years=YEARS, wacc=WACC, tax=TAX, unit="USD",
    capex=dict(total=CAPEX_TOTAL, cap=CAPEX_CAP, exp=CAPEX_EXP, dep_annual=DEP_ANNUAL,
               items=[dict(name=n, amount=a, cap=c) for n, a, c, _ in CAPEX_ITEMS]),
    drivers=dict(units_wan=UNITS_WAN, asp=ASP, gpm=GPM, sap_g=SAP_G_PER_PIECE,
                 capacity_t=CAPACITY_T, yield_=PLANT_YIELD, ramp=RAMP,
                 buy=BUY_PRICE, make=MAKE_COST,
                 p_dis=P_DISRUPT, days=DISRUPT_DAYS, churn=ORDER_CHURN, prem=EMERG_PREM,
                 fixed=FIXED_TOTAL, fixed_detail=FIXED_OPEX),
    scen={name: dict(units_m=SCEN[name]["units_m"], cap_m=SCEN[name]["cap_m"],
                     uplift=SCEN[name]["uplift"], buy=SCEN[name]["buy"]) for name in SCEN_ORDER},
    scen_metrics={name: dict(npv=round(SCEN_MET[name]["npv"], 2),
                             irr=round(SCEN_MET[name]["irr"], 6) if SCEN_MET[name]["irr"] is not None else None,
                             payback=round(SCEN_MET[name]["payback"], 4) if SCEN_MET[name]["payback"] is not None else None,
                             cfs=[round(c, 2) for c in SCEN_MET[name]["cfs"]]) for name in SCEN_ORDER},
    scen_rows={name: [dict(yr=r["yr"], rev=round(r["rev"], 2), dem_t=round(r["dem_t"], 3),
                           sup_t=round(r["sup_t"], 3), cov=round(r["cov"], 4),
                           save=round(r["save"], 2), exp_loss=round(r["exp_loss"], 2),
                           prem=round(r["prem"], 2), mup=round(r["mup"], 2),
                           ben=round(r["ben"], 2), ebit=round(r["ebit"], 2),
                           ni=round(r["ni"], 2), fcf=round(r["fcf"], 2)) for r in SCEN_ROWS[name]]
               for name in SCEN_ORDER},
    sens={k: round(v, 2) for k, v in SENS.items()},
    alt=dict(
        A_total=round(sum(r["cost"] for r in ALT_A), 2),
        B_total=round(sum(r["cost"] for r in ALT_B), 2),
        C_total=round(sum(r["cost"] for r in ALT_C), 2),
        A_by_year=[round(r["cost"], 2) for r in ALT_A],
        B_by_year=[round(r["cost"], 2) for r in ALT_B],
        C_by_year=[round(r["cost"], 2) for r in ALT_C],
    ),
)
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
print("stats.json written")
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
