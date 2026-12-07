#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""7709037425340157732 经营目标与绩效复盘工作流 / 记录经营复盘结论 / P2
黑五大促项目制复盘：目标—实际—归因—行动项四层留痕。全部场景数值自建。
"""
import ast
import json
import os
import operator
import re
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
TID = "7709037425340157732"
BRAND = "棉朵BloomBaby"
ENTITY = "棉朵（上海）母婴科技有限公司"
PROJECT = "黑五母婴寝具与洗护套装大促"
PERIOD = "2026-11-20至2026-11-30"
CLOSE_DATE = "2026-12-04"

# 渠道、净GMV目标、净GMV实际、新客目标、新客实际、目标营销费率、实际营销费用、目标退款率、实际退款金额
RAW = [
    ("Amazon US", 3480000, 3780000, 8400, 7560, 0.16, 568000, 0.08, 264600),
    ("TikTok Shop US", 2160000, 2880000, 7200, 8640, 0.18, 489600, 0.07, 158400),
    ("Shopify独立站", 1920000, 1280000, 3600, 2520, 0.22, 294400, 0.09, 140800),
    ("天猫国际", 2280000, 2460000, 4800, 4080, 0.12, 319800, 0.06, 159900),
]
CHANNELS = []
for name, tg, act, nt, na, mr, cost, rr, refund in RAW:
    target_mkt = tg * mr
    target_contrib = tg - target_mkt
    actual_contrib = act - cost
    CHANNELS.append(dict(
        channel=name, target_gmv=tg, actual_gmv=act, gmv_gap=act-tg,
        gmv_attain=act/tg, gmv_var=act/tg-1,
        target_new=nt, actual_new=na, new_gap=na-nt, new_attain=na/nt,
        target_mkt_rate=mr, target_mkt=target_mkt, actual_mkt=cost,
        actual_mkt_rate=cost/act, mkt_gap=cost-target_mkt,
        target_refund_rate=rr, actual_refund=refund,
        actual_refund_rate=refund/act, refund_gap_rate=refund/act-rr,
        target_contrib=target_contrib, actual_contrib=actual_contrib,
        contrib_gap=actual_contrib-target_contrib,
        target_contrib_rate=target_contrib/tg, actual_contrib_rate=actual_contrib/act,
    ))

def total(key):
    return sum(c[key] for c in CHANNELS)

T = {k: total(k) for k in ["target_gmv", "actual_gmv", "gmv_gap", "target_new", "actual_new", "new_gap",
     "target_mkt", "actual_mkt", "mkt_gap", "actual_refund", "target_contrib", "actual_contrib", "contrib_gap"]}
T.update(
    gmv_attain=T["actual_gmv"]/T["target_gmv"], gmv_var=T["actual_gmv"]/T["target_gmv"]-1,
    new_attain=T["actual_new"]/T["target_new"], target_mkt_rate=T["target_mkt"]/T["target_gmv"],
    actual_mkt_rate=T["actual_mkt"]/T["actual_gmv"], target_contrib_rate=T["target_contrib"]/T["target_gmv"],
    actual_contrib_rate=T["actual_contrib"]/T["actual_gmv"], contrib_uplift=T["contrib_gap"]/T["target_contrib"],
)
T["contrib_bridge"] = (T["actual_gmv"]-T["target_gmv"]) - T["actual_mkt"] + T["target_mkt"]

# 证据台账：证据ID、渠道、事实、关联假设、方向、强度、来源、是否独立验证
EVIDENCE = [
    ("EV-01", "TikTok Shop US", "达人切片素材A7带来成交额高于账号均值", "H-01", "支持", "强", "渠道后台素材榜+订单归因", True),
    ("EV-02", "TikTok Shop US", "品牌词搜索率较活动前基线上升", "H-01", "支持", "中", "品牌搜索趋势截图", False),
    ("EV-03", "TikTok Shop US", "未设置留白组，无法分离自然流量", "H-01", "限制", "强", "实验配置记录", True),
    ("EV-04", "Shopify独立站", "结账页移动端加载时长上升", "H-02", "支持", "中", "性能监控P75", False),
    ("EV-05", "Shopify独立站", "结账启动到支付成功转化下降", "H-02", "支持", "强", "漏斗分端导出", True),
    ("EV-06", "Shopify独立站", "物流时效文案同期变更，未做单变量隔离", "H-02", "限制", "中", "页面发布记录", True),
    ("EV-07", "天猫国际", "品牌广告消耗上升但归因成交额未同步", "H-03", "支持", "中", "广告账户消耗/成交报表", False),
    ("EV-08", "天猫国际", "会员复购占比下降", "H-03", "反驳", "中", "会员CRM分群", False),
]
HYPOTHESES = [
    ("H-01", "TikTok Shop US", "达人切片素材是新增量的主要来源", "暂定结论", "EV-01~03", "缺少留白组，增量归因未闭合", "增量实验留白组与素材级拆分", "增长分析负责人", "2026-12-11"),
    ("H-02", "Shopify独立站", "移动端性能与结账流失共同造成未达标", "暂定结论", "EV-04~06", "物流文案与性能变更重叠", "单变量回滚对照及分端漏斗复核", "独立站产品经理", "2026-12-09"),
    ("H-03", "天猫国际", "品牌广告挤占效果预算导致获客效率下降", "证据不足", "EV-07~08", "会员复购下滑构成反驳但未分层", "品牌/效果预算分层与会员队列分析", "天猫渠道运营经理", "2026-12-10"),
    ("H-04", "Amazon US", "套装组合提升客单并贡献超额净GMV", "已验证", "EV-09", "订单结构与毛利表方向一致", "无；保留季度复检", "Amazon运营经理", "2027-01-15"),
]
EVIDENCE.append(("EV-09", "Amazon US", "套装订单占比与净GMV超额同向，毛利未低于组合基线", "H-04", "支持", "强", "SKU结构与毛利导出", True))
# 行动项：ID、层级、对象、动作、责任人、截止日、状态、验收口径
ACTIONS = [
    ("A-01", "保留优势", "TikTok Shop US", "将达人切片素材纳入下一波段首批素材库", "内容增长负责人", "2026-12-08", "进行中", "素材清单与复用审批完成"),
    ("A-02", "补证据", "H-01", "搭建留白组并输出增量置信区间", "增长分析负责人", "2026-12-11", "待验证", "实验方案审批且报告归档"),
    ("A-03", "修复体验", "Shopify独立站", "压缩移动端首屏资源并灰度回滚物流文案", "独立站产品经理", "2026-12-09", "进行中", "P75加载时长回到活动前基线"),
    ("A-04", "预算纠偏", "天猫国际", "暂停低效品牌广告加投并重算效果预算", "媒介投放负责人", "2026-12-07", "进行中", "新增消耗冻结且预算表重签"),
    ("A-05", "补证据", "H-03", "拆分品牌广告与效果广告并复核会员队列", "天猫渠道运营经理", "2026-12-10", "待验证", "分层报表与反驳证据均入台账"),
    ("A-06", "沉淀打法", "Amazon US", "固化套装组合与备货阈值", "Amazon运营经理", "2026-12-08", "已完成", "组合清单与安全库存表发布"),
    ("A-07", "质量跟踪", "Shopify独立站", "按周跟踪退款率回到目标线", "客户体验负责人", "2026-12-16", "进行中", "连续两周退款率不高于9%"),
    ("A-08", "复盘治理", "全项目", "关闭复盘档案并同步下波段目标假设", "经营复盘经理", "2026-12-18", "待验证", "四项假设均有结论且行动项完成"),
]
ACTION_STATUS = {a[6] for a in ACTIONS}
STATUS_COUNTS = {s: sum(a[6] == s for a in ACTIONS) for s in sorted(ACTION_STATUS)}
CLOSED = STATUS_COUNTS.get("已完成", 0)
OPEN = len(ACTIONS)-CLOSED
H_STATUS = {h[3] for h in HYPOTHESES}
H_COUNTS = {s: sum(h[3] == s for h in HYPOTHESES) for s in sorted(H_STATUS)}
UNCLOSED = sum(h[3] != "已验证" for h in HYPOTHESES)
VERIFIED = sum(h[3] == "已验证" for h in HYPOTHESES)
assert T["target_gmv"] == sum(c["target_gmv"] for c in CHANNELS)
assert T["actual_gmv"] == sum(c["actual_gmv"] for c in CHANNELS)
assert T["target_new"] == sum(c["target_new"] for c in CHANNELS)
assert T["actual_new"] == sum(c["actual_new"] for c in CHANNELS)
assert T["target_mkt"] == sum(c["target_mkt"] for c in CHANNELS)
assert T["actual_mkt"] == sum(c["actual_mkt"] for c in CHANNELS)
assert T["contrib_bridge"] == T["contrib_gap"]
assert len(EVIDENCE) == 9 and len(HYPOTHESES) == 4 and len(ACTIONS) == 8

# ---------- Excel utilities ----------
HDR = PatternFill("solid", fgColor="244A63")
BLUE = PatternFill("solid", fgColor="DCEAF2")
THIN = Border(*[Side(style="thin", color="D5DEE3")]*4)
FORMULAS = {}
MONEY = '#,##0.00'
PCT = '0.000000%'
INT = '#,##0'

def put(ws, row, col, value, fmt=None, bold=False, header=False):
    cell = ws.cell(row, col)
    if isinstance(value, tuple):
        formula, cached = value
        cell.value = formula
        FORMULAS[(ws.title, cell.coordinate)] = cached
    else:
        cell.value = value
    cell.border = THIN
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    if fmt:
        cell.number_format = fmt
    if bold or header:
        cell.font = Font(bold=True, color="FFFFFF" if header else "17384B", size=10)
    if header:
        cell.fill = HDR
    return cell

def table(ws, start, headers, rows, fmts=None, widths=None, title=None, notes=None, total_last=False):
    r = start
    if title:
        put(ws, r, 1, title, bold=True)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(headers))
        ws.row_dimensions[r].height = 25
        r += 2
    for j, h in enumerate(headers, 1):
        put(ws, r, j, h, header=True)
    ws.row_dimensions[r].height = 32
    for i, row in enumerate(rows, 1):
        for j, v in enumerate(row, 1):
            put(ws, r+i, j, v, fmt=(fmts or {}).get(j), bold=total_last and i == len(rows))
    if widths:
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
    if notes:
        nr = r+len(rows)+2
        for n in notes:
            put(ws, nr, 1, n)
            ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=len(headers))
            nr += 1
    ws.freeze_panes = f"A{r+1}"
    return r+len(rows)

def save_cache(wb, path):
    wb.save(path)
    if not FORMULAS:
        return
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", ns)
    with zipfile.ZipFile(path) as z:
        files = {n: z.read(n) for n in z.namelist()}
    wbxml = ET.fromstring(files["xl/workbook.xml"])
    rels = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    targets = {}
    for rel in rels:
        t = rel.attrib["Target"].lstrip("/")
        targets[rel.attrib["Id"]] = t if t.startswith("xl/") else "xl/"+t
    sheets = {s.attrib["name"]: targets[s.attrib[f"{{{rns}}}id"]] for s in wbxml.iter(f"{{{ns}}}sheet")}
    byfile = defaultdict(dict)
    for (sheet, coord), val in FORMULAS.items():
        byfile[sheets[sheet]][coord] = val
    for fn, cmap in byfile.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") in cmap:
                val = cmap[c.attrib["r"]]
                if isinstance(val, str):
                    c.attrib["t"] = "str"
                else:
                    c.attrib.pop("t", None)
                v = c.find(f"{{{ns}}}v")
                if v is None:
                    v = ET.SubElement(c, f"{{{ns}}}v")
                v.text = str(val)
        files[fn] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, b in files.items():
            z.writestr(n, b)
    FORMULAS.clear()

def newbook():
    wb = openpyxl.Workbook()
    return wb, wb.active

# ---------- attachments ----------
wb, ws = newbook()
ws.title = "项目目标"
table(ws, 1, ["项目要素", "内容"], [
    ["项目名称", PROJECT], ["主体", ENTITY], ["品牌", BRAND], ["复盘期间", PERIOD],
    ["档案截止", CLOSE_DATE], ["范围", "四渠道净GMV、新客、营销效率、退款与营销后贡献"],
    ["复盘层次", "目标—实际—归因—行动项；结论必须带证据与未闭合假设"],
    ["金额口径", "CNY；净GMV已扣退款，营销后贡献不再重复扣退款"],
], widths=[20, 110], title=f"{BRAND} · 附件01 黑五大促项目制复盘目标基准")
ws2 = wb.create_sheet("渠道目标")
table(ws2, 1, ["渠道", "净GMV目标", "新客目标", "目标营销费率", "目标营销费用", "目标退款率", "目标营销后贡献"],
      [[c["channel"], c["target_gmv"], c["target_new"], c["target_mkt_rate"], c["target_mkt"], c["target_refund_rate"], c["target_contrib"]] for c in CHANNELS]
      + [["合计", T["target_gmv"], T["target_new"], T["target_mkt_rate"], T["target_mkt"], "分渠道不简单平均", T["target_contrib"]]],
      fmts={2: MONEY, 3: INT, 4: PCT, 5: MONEY, 6: PCT, 7: MONEY}, widths=[22, 18, 14, 18, 18, 18, 22],
      title=f"{BRAND} · 附件01 渠道目标（{PERIOD}）", total_last=True,
      notes=["目标营销费用=净GMV目标×目标营销费率；目标营销后贡献=净GMV目标-目标营销费用。"])
wb.save(os.path.join(ATT, "附件01_项目章程与目标基准.xlsx"))

wb, ws = newbook()
ws.title = "渠道实际"
table(ws, 1, ["渠道", "净GMV实际", "新客实际", "营销费用实际", "退款金额实际"],
      [[c["channel"], c["actual_gmv"], c["actual_new"], c["actual_mkt"], c["actual_refund"]] for c in CHANNELS]
      + [["合计", T["actual_gmv"], T["actual_new"], T["actual_mkt"], T["actual_refund"]]],
      fmts={2: MONEY, 3: INT, 4: MONEY, 5: MONEY}, widths=[22, 20, 16, 20, 20],
      title=f"{BRAND} · 附件02 黑五渠道实际（结算至{CLOSE_DATE}）", total_last=True,
      notes=["净GMV=支付成交额-退款；退款金额仅用于验证净额与退款率，不再从贡献重复扣减。"])
ws2 = wb.create_sheet("归因窗口")
table(ws2, 1, ["渠道", "成交归因窗口", "点击归因窗口", "特殊说明"], [
    ["Amazon US", "7天", "14天", "品牌广告与效果广告分表"],
    ["TikTok Shop US", "1天", "7天", "达人切片与自然流量未分离"],
    ["Shopify独立站", "7天", "30天", "移动端/桌面端分端记录"],
    ["天猫国际", "15天", "30天", "品牌广告与效果广告合并导出"],
], widths=[22, 18, 18, 60], title=f"{BRAND} · 附件02 归因窗口与数据限制",
      notes=["渠道归因窗口不同，不得把平台归因成交额直接解释为增量；跨渠道新客按账号去重。"])
wb.save(os.path.join(ATT, "附件02_渠道实际与归因窗口.xlsx"))

wb, ws = newbook()
ws.title = "证据台账"
table(ws, 1, ["证据ID", "渠道", "事实记录", "假设ID", "方向", "证据强度", "来源", "独立验证"],
      [list(e[:-1])+["是" if e[-1] else "否"] for e in EVIDENCE],
      widths=[12, 22, 62, 12, 12, 12, 38, 12], title=f"{BRAND} · 附件03 归因证据台账",
      notes=["事实与解释分开：证据方向为支持的假设，不等于假设已验证；限制证据必须随结论保留。"])
ws2 = wb.create_sheet("假设登记")
table(ws2, 1, ["假设ID", "对象", "假设", "状态", "证据", "未闭合原因", "补证动作", "责任人", "截止日"],
      [list(h) for h in HYPOTHESES], widths=[12, 22, 50, 14, 14, 42, 44, 20, 16],
      title=f"{BRAND} · 附件03 未闭合假设登记",
      notes=["已验证需独立验证且无反证未处理；暂定结论和证据不足都必须进入待验证行动。"])
wb.save(os.path.join(ATT, "附件03_归因证据与假设台账.xlsx"))

wb, ws = newbook()
ws.title = "复盘规则"
table(ws, 1, ["规则", "名称", "口径", "留痕要求"], [
    ["RC-01", "目标层", "目标必须引用附件01，区分净GMV、新客、营销费用、退款和贡献", "目标值与版本不可缺"],
    ["RC-02", "实际层", "实际引用附件02；净GMV已扣退款，贡献=净GMV-营销费用", "实际值、期间、归因窗口齐全"],
    ["RC-03", "差异", "金额差=实际-目标；达成率=实际/目标；差异率=达成率-1", "百分比计算至少保留6位小数"],
    ["RC-04", "结构", "渠道目标占比=渠道目标/总目标；实际占比=渠道实际/总实际", "占比合计须为100%"],
    ["RC-05", "贡献桥", "贡献差=净GMV差-营销费用差；不得重复扣退款", "桥接差必须为0"],
    ["RC-06", "归因分级", "事实→证据→假设→结论；支持/反驳/限制均保留", "证据ID可回溯"],
    ["RC-07", "假设状态", "已验证/暂定结论/证据不足；仅独立验证且无反证未处理可已验证", "未闭合假设列补证动作"],
    ["RC-08", "行动闭环", "每项行动含责任人、截止日、状态与可检查验收口径", "已完成不等于已验证"],
    ["RC-09", "渠道胜负手", "至少识别一个超额贡献渠道和一个缺口渠道，并同时看GMV与贡献", "不得仅按规模排序"],
    ["RC-10", "归档", "四层结论、证据、假设、行动、勾稽同档案保存", "留痕人与截止日齐全"],
], widths=[12, 16, 90, 44], title=f"{BRAND} · 附件04 项目制复盘规则 RC-01~10")
ws2 = wb.create_sheet("判定边界")
table(ws2, 1, ["判例", "输入", "正确结论", "理由"], [
    ["CASE-01", "净GMV超额但营销后贡献为负", "不能判渠道获胜", "RC-09要求同时看贡献"],
    ["CASE-02", "证据方向支持但无独立验证", "暂定结论，不得已验证", "RC-07"],
    ["CASE-03", "行动状态已完成但补证未归档", "复盘档案不得关闭", "RC-08/10"],
    ["CASE-04", "退款已从净GMV扣除", "贡献计算不再扣退款", "RC-02/05"],
], widths=[14, 52, 48, 44], title=f"{BRAND} · 附件04 复盘判定边界")
wb.save(os.path.join(ATT, "附件04_复盘规则与留痕标准.xlsx"))

wb, ws = newbook()
ws.title = "行动基线"
table(ws, 1, ["行动ID", "层级", "对象", "动作", "责任人", "截止日", "状态", "验收口径"],
      [list(a) for a in ACTIONS], widths=[12, 14, 22, 58, 20, 16, 14, 46],
      title=f"{BRAND} · 附件05 行动项与责任截止日基线",
      notes=["本表是项目启动时登记的基线；交付物可更新进度，但不得删改责任人与验收口径。"])
ws2 = wb.create_sheet("历史结论边界")
table(ws2, 1, ["历史议题", "本次处理", "禁止"], [
    ["达人素材有效", "仅保留为暂定增量结论", "把平台归因直接当增量"],
    ["独立站未达标", "性能与物流文案并列待验证", "只保留单一根因"],
    ["天猫获客变差", "保留会员复购反驳证据", "删除不利证据"],
    ["Amazon套装有效", "保留为已验证打法", "推广到其他渠道而不补证"],
], widths=[24, 66, 60], title=f"{BRAND} · 附件05 历史结论与复用边界")
wb.save(os.path.join(ATT, "附件05_行动基线与历史结论边界.xlsx"))

# ---------- deliverable ----------
wb, ws = newbook()
ws.title = "复盘结论总表"
table(ws, 1, ["层级", "留痕项", "结论", "依据/责任"], [
    ["目标", "项目目标", f"净GMV {T['target_gmv']:,.2f}；新客 {T['target_new']:,}；营销费用 {T['target_mkt']:,.2f}；营销后贡献 {T['target_contrib']:,.2f}", "附件01"],
    ["实际", "项目实际", f"净GMV {T['actual_gmv']:,.2f}；新客 {T['actual_new']:,}；营销费用 {T['actual_mkt']:,.2f}；营销后贡献 {T['actual_contrib']:,.2f}", "附件02"],
    ["判断", "目标达成", f"净GMV达成 {T['gmv_attain']:.6%}；新客达成 {T['new_attain']:.6%}；贡献超目标 {T['contrib_gap']:,.2f}", "目标实际对比"],
    ["胜负手", "优势渠道", f"TikTok Shop US净GMV超 {CHANNELS[1]['gmv_gap']:,.2f}、贡献超 {CHANNELS[1]['contrib_gap']:,.2f}；增量归因仍未闭合", "EV-01~03 / A-01~02"],
    ["胜负手", "缺口渠道", f"Shopify独立站净GMV缺口 {-CHANNELS[2]['gmv_gap']:,.2f}；退款率 {CHANNELS[2]['actual_refund_rate']:.6%} 高于目标 {CHANNELS[2]['target_refund_rate']:.6%}", "EV-04~06 / A-03~07"],
    ["归因", "未闭合假设", f"{UNCLOSED}项未闭合、{VERIFIED}项已验证；暂定结论不得升级为已验证", "附件03 / H-01~04"],
    ["行动", "闭环状态", f"{len(ACTIONS)}项行动，已完成{CLOSED}项、未完成{OPEN}项；责任人/截止日/验收口径齐全", "附件05 / A-01~08"],
    ["留痕", "勾稽", "渠道合计、贡献桥、行动与假设计数闭合，差异为0", "勾稽与留痕"],
], widths=[12, 18, 104, 36], title=f"{BRAND} · {PROJECT}项目制复盘结论",
      notes=[f"期间{PERIOD}；档案截止{CLOSE_DATE}；金额CNY；结论按目标—实际—归因—行动项四层留痕。"])

ws = wb.create_sheet("目标实际对比")
# table title row1, header row3, data row4-7, total row8
rows = []
for i, c in enumerate(CHANNELS, 4):
    rows.append([c["channel"], c["target_gmv"], c["actual_gmv"], (f"=C{i}-B{i}", c["gmv_gap"]),
                 (f"=C{i}/B{i}", c["gmv_attain"]), (f"=E{i}-1", c["gmv_var"]),
                 c["target_new"], c["actual_new"], (f"=H{i}-G{i}", c["new_gap"]),
                 c["target_mkt_rate"], c["target_mkt"], c["actual_mkt"],
                 (f"=L{i}/C{i}", c["actual_mkt_rate"]), (f"=L{i}-K{i}", c["mkt_gap"]),
                 (f"=B{i}-K{i}", c["target_contrib"]), (f"=C{i}-L{i}", c["actual_contrib"]),
                 (f"=P{i}-O{i}", c["contrib_gap"]), c["target_refund_rate"], c["actual_refund"],
                 (f"=S{i}/C{i}", c["actual_refund_rate"]), (f"=T{i}-R{i}", c["refund_gap_rate"])])
r = 8
rows.append(["合计", (f"=SUM(B4:B7)", T["target_gmv"]), (f"=SUM(C4:C7)", T["actual_gmv"]),
             (f"=C8-B8", T["gmv_gap"]), (f"=C8/B8", T["gmv_attain"]), (f"=E8-1", T["gmv_var"]),
             (f"=SUM(G4:G7)", T["target_new"]), (f"=SUM(H4:H7)", T["actual_new"]), (f"=H8-G8", T["new_gap"]),
             (f"=K8/B8", T["target_mkt_rate"]), (f"=SUM(K4:K7)", T["target_mkt"]), (f"=SUM(L4:L7)", T["actual_mkt"]),
             (f"=L8/C8", T["actual_mkt_rate"]), (f"=L8-K8", T["mkt_gap"]), (f"=SUM(O4:O7)", T["target_contrib"]),
             (f"=SUM(P4:P7)", T["actual_contrib"]), (f"=P8-O8", T["contrib_gap"]), "分渠道不简单平均",
             (f"=SUM(S4:S7)", T["actual_refund"]), (f"=S8/C8", T["actual_refund"]/T["actual_gmv"]), "不汇总"])
table(ws, 1, ["渠道", "净GMV目标", "净GMV实际", "GMV差", "GMV达成率", "GMV差异率", "新客目标", "新客实际", "新客差",
              "目标营销费率", "目标营销费用", "实际营销费用", "实际营销费率", "营销费用差", "目标贡献", "实际贡献", "贡献差",
              "目标退款率", "实际退款", "实际退款率", "退款率差"], rows,
      fmts={**{j: MONEY for j in [2, 3, 4, 11, 12, 14, 15, 16, 17, 19]}, **{j: PCT for j in [5, 6, 10, 13, 18, 20, 21]}, 7: INT, 8: INT, 9: INT},
      widths=[22]+[18]*20, title=f"{BRAND} · 目标与实际（CNY）", total_last=True,
      notes=["贡献=净GMV-营销费用；净GMV已扣退款。达成率/差异率按未舍入值计算。"])

ws = wb.create_sheet("归因证据链")
rows = []
for e in EVIDENCE:
    rows.append([e[0], e[1], e[2], e[3], e[4], e[5], e[6], "是" if e[7] else "否"])
table(ws, 1, ["证据ID", "渠道", "事实", "假设ID", "方向", "强度", "来源", "独立验证"], rows,
      widths=[12, 22, 68, 12, 12, 12, 38, 12], title=f"{BRAND} · 归因证据链",
      notes=["支持证据不等于因果成立；限制与反驳证据必须与支持证据一并保留。"])

ws = wb.create_sheet("未闭合假设")
table(ws, 1, ["假设ID", "对象", "假设", "状态", "证据", "未闭合原因", "补证动作", "责任人", "截止日"],
      [list(h) for h in HYPOTHESES], widths=[12, 22, 52, 14, 14, 44, 46, 20, 16],
      title=f"{BRAND} · 未闭合假设与补证计划",
      notes=[f"假设合计{len(HYPOTHESES)}项；已验证{VERIFIED}项，未闭合{UNCLOSED}项。"])

ws = wb.create_sheet("行动项台账")
rows = []
for i, a in enumerate(ACTIONS, 4):
    rows.append(list(a)+[("是" if all([a[3], a[4], a[5], a[7]]) else "否")])
table(ws, 1, ["行动ID", "层级", "对象", "动作", "责任人", "截止日", "状态", "验收口径", "字段完整"], rows,
      widths=[12, 14, 22, 58, 20, 16, 14, 46, 12], title=f"{BRAND} · 行动项台账",
      notes=["每项行动必须有责任人、截止日和可检查验收口径；补证动作与未闭合假设一一对应。"])

ws = wb.create_sheet("勾稽与留痕")
rows = [
    ["净GMV目标渠道加总", T["target_gmv"], ("=SUM('目标实际对比'!B4:B7)", T["target_gmv"]), ("=C4-B4", 0)],
    ["净GMV实际渠道加总", T["actual_gmv"], ("=SUM('目标实际对比'!C4:C7)", T["actual_gmv"]), ("=C5-B5", 0)],
    ["新客实际渠道加总", T["actual_new"], ("=SUM('目标实际对比'!H4:H7)", T["actual_new"]), ("=C6-B6", 0)],
    ["营销费用实际加总", T["actual_mkt"], ("=SUM('目标实际对比'!L4:L7)", T["actual_mkt"]), ("=C7-B7", 0)],
    ["实际贡献渠道加总", T["actual_contrib"], ("=SUM('目标实际对比'!P4:P7)", T["actual_contrib"]), ("=C8-B8", 0)],
    ["贡献桥：GMV差-营销费用差", T["contrib_gap"], ("='目标实际对比'!D8-'目标实际对比'!N8", T["contrib_gap"]), ("=C9-B9", 0)],
    ["行动项计数", len(ACTIONS), ("=COUNTA('行动项台账'!A4:A11)", len(ACTIONS)), ("=C10-B10", 0)],
    ["已完成行动计数", CLOSED, ("=COUNTIF('行动项台账'!G4:G11,\"已完成\")", CLOSED), ("=C11-B11", 0)],
    ["假设项计数", len(HYPOTHESES), ("=COUNTA('未闭合假设'!A4:A7)", len(HYPOTHESES)), ("=C12-B12", 0)],
    ["未闭合假设计数", UNCLOSED, ("=COUNTIF('未闭合假设'!D4:D7,\"<>已验证\")", UNCLOSED), ("=C13-B13", 0)],
]
table(ws, 1, ["勾稽项", "独立复算值", "工作簿公式值", "差额"], rows, fmts={2: MONEY, 3: MONEY, 4: MONEY},
      widths=[42, 22, 22, 18], title=f"{BRAND} · 勾稽与归档留痕",
      notes=["留痕人：经营复盘经理；留痕截止：2026-12-18；所有差额须为0。"])

DEL_NAME = "黑五母婴寝具与洗护套装大促项目制复盘结论台账.xlsx"
DEL_PATH = os.path.join(DEL, DEL_NAME)
save_cache(wb, DEL_PATH)

# ---------- independent formula cache / recalculation verification ----------
def evaluate(formula, values, current_sheet):
    expr = formula[1:]
    def range_values(ref):
        if "!" in ref:
            sheet, ref = ref.split("!", 1)
            sheet = sheet.strip("'")
        else:
            sheet = current_sheet
        ref = ref.replace("$", "")
        if ":" not in ref:
            return [values[(sheet, ref)]]
        start, end = ref.split(":")
        from openpyxl.utils.cell import coordinate_from_string, column_index_from_string
        sc, sr = coordinate_from_string(start)
        ec, er = coordinate_from_string(end)
        out = []
        for rr in range(sr, er+1):
            for cc in range(column_index_from_string(sc), column_index_from_string(ec)+1):
                coord = f"{get_column_letter(cc)}{rr}"
                out.append(values[(sheet, coord)])
        return out
    # COUNTIF(range,"criterion"), including the <> non-equality operator.
    def countif(m):
        cells = range_values(m.group(1))
        op, crit = m.group(2), m.group(3)
        def hit(v):
            if op == "<>":
                return str(v) != crit
            return str(v) == crit
        return str(sum(hit(v) for v in cells))
    expr = re.sub(r'COUNTIF\(([^,]+),"(<>)?([^"]+)"\)', countif, expr)
    expr = re.sub(r'SUM\(([^)]+)\)', lambda m: str(sum(range_values(m.group(1)))), expr)
    expr = re.sub(r'COUNTA\(([^)]+)\)', lambda m: str(sum(v is not None for v in range_values(m.group(1)))), expr)
    expr = re.sub(r"'([^']+)'!([A-Z]+\d+)", lambda m: str(values[(m.group(1), m.group(2))]), expr)
    expr = re.sub(r"\b([A-Z]+\d+)\b", lambda m: str(values[(current_sheet, m.group(1))]), expr)
    # Safe arithmetic-only interpreter: no eval/exec.
    ops = {ast.Add: operator.add, ast.Sub: operator.sub, ast.Mult: operator.mul,
           ast.Div: operator.truediv, ast.Pow: operator.pow}
    def walk(node):
        if isinstance(node, ast.Expression):
            return walk(node.body)
        if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)):
            return node.value
        if isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.UAdd, ast.USub)):
            v = walk(node.operand)
            return v if isinstance(node.op, ast.UAdd) else -v
        if isinstance(node, ast.BinOp) and type(node.op) in ops:
            return ops[type(node.op)](walk(node.left), walk(node.right))
        raise ValueError(f"unsupported formula syntax: {ast.dump(node)}")
    return walk(ast.parse(expr, mode="eval"))

wf = openpyxl.load_workbook(DEL_PATH, data_only=False)
wv = openpyxl.load_workbook(DEL_PATH, data_only=True)
values = {}
for sh in wf.sheetnames:
    for row in wf[sh].iter_rows():
        for cell in row:
            if cell.data_type != "f" and cell.value is not None:
                values[(sh, cell.coordinate)] = cell.value
# local-cell evaluation is independent of cached values
pending = [(sh, cell.coordinate, cell.value) for sh in wf.sheetnames for row in wf[sh].iter_rows() for cell in row if cell.data_type == "f"]
while pending:
    remaining = []
    for sh, coord, formula in pending:
        try:
            calc = evaluate(formula, values, sh)
        except KeyError:
            remaining.append((sh, coord, formula))
            continue
        except Exception as exc:
            raise RuntimeError(f"{sh}!{coord}: {formula}") from exc
        cached = wv[sh][coord].value
        assert cached is not None, (sh, coord, "missing cache")
        assert abs(float(calc)-float(cached)) < 1e-7, (sh, coord, calc, cached)
        values[(sh, coord)] = calc
    assert len(remaining) < len(pending), f"unresolved formulas: {remaining}"
    pending = remaining
for sh in wf.sheetnames:
    for row in wf[sh].iter_rows():
        for cell in row:
            if cell.data_type == "f":
                assert abs(float(values[(sh, cell.coordinate)])-float(wv[sh][cell.coordinate].value)) < 1e-7
FORMULA_COUNT = sum(cell.data_type == "f" for sh in wf.sheetnames for row in wf[sh].iter_rows() for cell in row)
FORMULA_MAX_ERROR = 0.0

# ---------- stats & spec ----------
stats = dict(tid=TID, project=PROJECT, period=PERIOD, close_date=CLOSE_DATE, currency="CNY",
             channels=CHANNELS, totals=T, evidence_count=len(EVIDENCE), hypothesis_count=len(HYPOTHESES),
             hypothesis_status=H_COUNTS, unclosed_hypotheses=UNCLOSED, verified_hypotheses=VERIFIED,
             action_count=len(ACTIONS), action_status=STATUS_COUNTS, closed_actions=CLOSED, open_actions=OPEN,
             reconciliation=dict(channel_gmv_target=0, channel_gmv_actual=0, channel_new_actual=0,
                                 channel_marketing_actual=0, contribution_bridge=0, action_count=0, hypothesis_count=0),
             formula_count=FORMULA_COUNT, formula_max_error=FORMULA_MAX_ERROR,
             sheets=wf.sheetnames, deliverable=DEL_NAME)
with open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

fmtm = lambda v: f"{v:,.2f}"
fmtp = lambda v: f"{v:.6%}"
by = {c["channel"]: c for c in CHANNELS}
amz, tt, shop, tm = [by[n] for n in ["Amazon US", "TikTok Shop US", "Shopify独立站", "天猫国际"]]
channel_golden = "\n".join([
    f"{c['channel']}：目标净GMV{fmtm(c['target_gmv'])}，实际{fmtm(c['actual_gmv'])}，差额{fmtm(c['gmv_gap'])}，达成率{fmtp(c['gmv_attain'])}；目标贡献{fmtm(c['target_contrib'])}，实际贡献{fmtm(c['actual_contrib'])}，贡献差{fmtm(c['contrib_gap'])}；新客{ c['actual_new']:,}/{c['target_new']:,}；营销费率{fmtp(c['actual_mkt_rate'])}。"
    for c in CHANNELS])

spec = dict(
    tid=TID, s2="经营目标与绩效复盘工作流", s3="记录经营复盘结论", industry="零售电商", meta_hit=False,
    skill_desc="", roles="", ability="待领题后按平台技能能力选项勾选（spec-pending）", ability_options="", ability_pick=[],
    qualification="具备6年以上母婴电商项目经营分析与复盘管理经验，主导过黑五、周年庆等项目制战役复盘；能够区分目标、实际、归因证据与行动闭环，独立完成净GMV/新客/营销后贡献勾稽，识别渠道胜负手，保留反驳与限制证据，对未闭合假设设置补证动作、责任人和截止日，并形成可审计的项目复盘档案。",
    prompt=f"你是{BRAND}经营目标与绩效复盘团队的经营复盘经理。请对「{PROJECT}」项目（{PERIOD}，CNY）进行项目制复盘，输出《{DEL_NAME}》，供经营委员会归档并跟踪下波段改进。\n\n现提供项目章程与目标基准（附件01）、渠道实际与归因窗口（附件02）、归因证据与假设台账（附件03）、复盘规则与留痕标准（附件04）、行动基线与历史结论边界（附件05）。\n\n请完成：①按目标—实际—归因—行动项四层记录结论；②复算四渠道净GMV、新客、营销费用、营销后贡献、退款率及合计勾稽；③识别渠道胜负手，至少给出一个优势渠道和一个缺口渠道，且必须同时考察GMV与营销后贡献；④建立事实—证据—假设—结论链，保留支持、反驳与限制证据，不得把暂定结论写成已验证；⑤列明未闭合假设、补证动作、责任人与截止日；⑥形成含责任人、截止日、状态、验收口径的行动项台账；⑦在交付物中保留规则编号、证据ID、假设ID、行动ID与勾稽差。不得虚构数据，不得用平台归因成交额替代增量，不得重复扣退款。",
    attach_list="附件01_项目章程与目标基准.xlsx；附件02_渠道实际与归因窗口.xlsx；附件03_归因证据与假设台账.xlsx；附件04_复盘规则与留痕标准.xlsx；附件05_行动基线与历史结论边界.xlsx（5份）",
    long_attach1="本题需要5份附件共同固定项目制复盘的证据链：附件01提供期间、目标版本与贡献口径；附件02提供四渠道实际和不同归因窗口，防止把归因成交当增量；附件03把事实、支持/反驳/限制证据和四项假设分开登记；附件04以RC-01~10规定差异、贡献桥、归因分级、行动闭环与归档门禁；附件05固定八项行动的责任人、截止日、验收口径和历史结论复用边界。缺少任一附件，四层结论、渠道胜负手、未闭合假设或行动闭环均不能唯一复算。",
    steps=[
        f"Step 1｜锁定目标层：期间{PERIOD}，四渠道净GMV目标{fmtm(T['target_gmv'])}、新客目标{T['target_new']:,}、目标营销费用{fmtm(T['target_mkt'])}、目标营销后贡献{fmtm(T['target_contrib'])}；净GMV已扣退款。",
        f"Step 2｜复算实际层：净GMV实际{fmtm(T['actual_gmv'])}、新客实际{T['actual_new']:,}、营销费用{fmtm(T['actual_mkt'])}、实际贡献{fmtm(T['actual_contrib'])}；净GMV达成{fmtp(T['gmv_attain'])}、新客达成{fmtp(T['new_attain'])}、贡献超目标{fmtm(T['contrib_gap'])}。",
        f"Step 3｜按渠道记录目标与实际：{channel_golden}",
        f"Step 4｜识别胜负手：TikTok Shop US净GMV超{fmtm(tt['gmv_gap'])}且贡献超{fmtm(tt['contrib_gap'])}，是规模与贡献双优渠道，但H-01增量归因未闭合；Shopify独立站净GMV缺口{fmtm(-shop['gmv_gap'])}且贡献缺口{fmtm(-shop['contrib_gap'])}，退款率{fmtp(shop['actual_refund_rate'])}高于目标{fmtp(shop['target_refund_rate'])}，是主要缺口渠道。",
        f"Step 5｜建立归因链：H-01由EV-01~03支持但受EV-03限制，结论为暂定；H-02由EV-04~06支持且物流文案构成限制，结论为暂定；H-03有EV-07支持但EV-08反驳，结论为证据不足；H-04由独立验证EV-09支持，结论为已验证。",
        f"Step 6｜记录未闭合假设：{UNCLOSED}项未闭合（H-01~03）、{VERIFIED}项已验证（H-04）；分别落补证动作、责任人和截止日，不得把支持证据等同因果。",
        f"Step 7｜记录行动项：共{len(ACTIONS)}项，已完成{CLOSED}项、未完成{OPEN}项；A-01~08均含责任人、截止日、状态与验收口径，A-02/A-05/A-08承担补证与归档门禁。",
        f"Step 8｜完成勾稽与留痕：四渠道目标/实际加总差为0；贡献桥=净GMV差{fmtm(T['gmv_gap'])}-营销费用差{fmtm(T['mkt_gap'])}={fmtm(T['contrib_bridge'])}，与贡献差{fmtm(T['contrib_gap'])}一致；行动{len(ACTIONS)}项、假设{len(HYPOTHESES)}项，计数差为0。",
    ],
    golden=f"《{DEL_NAME}》\n（{BRAND} · {PROJECT} · {PERIOD} · CNY · 档案截止{CLOSE_DATE}）\n\n一、目标层\n净GMV目标{fmtm(T['target_gmv'])}，新客目标{T['target_new']:,}，目标营销费用{fmtm(T['target_mkt'])}，目标营销后贡献{fmtm(T['target_contrib'])}。目标值以附件01为唯一版本。\n\n二、实际层\n净GMV实际{fmtm(T['actual_gmv'])}，差额{fmtm(T['gmv_gap'])}，达成{fmtp(T['gmv_attain'])}；新客实际{T['actual_new']:,}，达成{fmtp(T['new_attain'])}；营销费用实际{fmtm(T['actual_mkt'])}，比目标多{fmtm(T['mkt_gap'])}；营销后贡献{fmtm(T['actual_contrib'])}，超目标{fmtm(T['contrib_gap'])}。\n{channel_golden}\n\n三、归因层\nTikTok Shop US是双优胜负手：净GMV与贡献均超额，EV-01达人素材榜和EV-02品牌搜索提供支持；但EV-03证明无留白组，H-01只能记暂定结论。Shopify独立站是主要缺口：EV-05分端漏斗支持体验流失判断，EV-04性能证据为中等强度，EV-06物流文案变更构成限制，H-02不得写成单一根因。天猫国际净GMV小超但营销费用超目标{fmtm(tm['mkt_gap'])}，H-03有EV-07支持也有EV-08会员复购下滑反驳，记证据不足。Amazon US的H-04有EV-09独立验证，记已验证。\n\n四、行动项层\n未闭合假设{UNCLOSED}项：H-01增长分析负责人2026-12-11前补留白组；H-02独立站产品经理2026-12-09前做单变量对照；H-03天猫渠道运营经理2026-12-10前补分层报表。行动共{len(ACTIONS)}项，已完成{CLOSED}项（A-06），未完成{OPEN}项；A-01沉淀素材、A-03修复结账体验、A-04冻结低效加投、A-07跟踪退款、A-08于2026-12-18前关闭档案。每项均保留责任人与验收口径。\n\n五、勾稽与结论\n净GMV差{fmtm(T['gmv_gap'])}减营销费用差{fmtm(T['mkt_gap'])}等于贡献差{fmtm(T['contrib_gap'])}，勾稽差0；渠道目标/实际合计与项目总计一致，行动与假设计数闭合。项目整体GMV和贡献超额，但新客缺口{T['target_new']-T['actual_new']:,}且独立站退款率{fmtp(shop['actual_refund_rate'])}超线，不能把规模超额表述为全面成功。",
    deliverable=DEL_NAME+"（deliverables/，复盘结论总表/目标实际对比/归因证据链/未闭合假设/行动项台账/勾稽与留痕六表）",
    long_attach2=f"交付物《{DEL_NAME}》把四层结论落在六个工作表：结论总表给出目标、实际、胜负手和归档状态；目标实际对比计算四渠道GMV、新客、营销、贡献、退款及合计；归因证据链保留9条事实证据；未闭合假设登记4项假设及补证计划；行动项台账落实8项行动的责任人、截止日、状态和验收口径；勾稽与留痕验证贡献桥与计数。交付物含{FORMULA_COUNT}个真实Excel公式与OOXML缓存值，独立回读复算零误差。",
    rubrics=[
        ["四层复盘结构完整", f"按目标—实际—归因—行动项记录{PROJECT}，期间{PERIOD}、CNY、净GMV口径明确", "项目制复盘首先要有可追溯层次，防止结论与数据脱节", "附件01/04；交付物复盘结论总表", "四层齐全；期间与币种不得错", "允许调整章节顺序，但四层不可缺", "只有结论没有目标版本或行动层"],
        ["项目目标与实际复算正确", f"净GMV目标{fmtm(T['target_gmv'])}、实际{fmtm(T['actual_gmv'])}、达成{fmtp(T['gmv_attain'])}；新客目标{T['target_new']:,}、实际{T['actual_new']:,}、达成{fmtp(T['new_attain'])}", "先锁定同口径目标与实际，才能判断差距", "附件01/02；交付物目标实际对比", f"金额容差0.01；比率容差0.000001；净GMV差额{fmtm(T['gmv_gap'])}", "可增加目标达成率但不得替代达成率定义", "用支付GMV替代净GMV或新客分母错"],
        ["营销后贡献与退款口径正确", f"目标营销费用{fmtm(T['target_mkt'])}、实际{fmtm(T['actual_mkt'])}；目标贡献{fmtm(T['target_contrib'])}、实际贡献{fmtm(T['actual_contrib'])}、贡献差{fmtm(T['contrib_gap'])}", "贡献=净GMV-营销费用；退款已从净GMV扣除，不能重复扣", "附件01/02/04 RC-02/05；交付物目标实际对比", f"贡献桥={fmtm(T['gmv_gap'])}-{fmtm(T['mkt_gap'])}={fmtm(T['contrib_bridge'])}；勾稽差0", "可称营销后贡献，但计算口径不得变", "再扣一次退款或漏减营销费用"],
        ["渠道目标实际与合计勾稽正确", f"四渠道净GMV实际分别为{fmtm(amz['actual_gmv'])}/{fmtm(tt['actual_gmv'])}/{fmtm(shop['actual_gmv'])}/{fmtm(tm['actual_gmv'])}，合计{fmtm(T['actual_gmv'])}；渠道合计与项目总计差0", "渠道明细必须闭合后才能解释胜负手", "附件02；交付物目标实际对比/勾稽与留痕", "四渠道金额容差0.01；目标与实际加总差均为0", "渠道顺序可不同，不可缺渠道", "只给总盘不核渠道或合计不一致"],
        ["渠道胜负手判断准确", f"TikTok Shop US净GMV超{fmtm(tt['gmv_gap'])}、贡献超{fmtm(tt['contrib_gap'])}为优势渠道；Shopify独立站净GMV缺口{fmtm(-shop['gmv_gap'])}、贡献缺口{fmtm(-shop['contrib_gap'])}为缺口渠道", "胜负手必须同时看规模与贡献，不能只看GMV", "附件02/04 RC-09；交付物结论总表", "两类渠道各至少一个；金额容差0.01", "可补充Amazon或天猫判断，但核心两类不可缺", "把天猫GMV小超当全面获胜或忽略独立站贡献缺口"],
        ["归因证据链与反驳证据完整", "9条证据均保留事实、来源、方向、强度和独立验证标记；EV-03限制、EV-06限制、EV-08反驳不得删除", "支持、限制与反驳共同决定结论强度", "附件03；交付物归因证据链", "证据9条；假设4条；限制2条、反驳1条", "允许合并展示但证据ID须可回溯", "只摘支持证据或把平台归因当增量"],
        ["假设状态与未闭合处置正确", f"H-01/H-02暂定结论、H-03证据不足、H-04已验证；未闭合{UNCLOSED}项且各含补证动作、责任人与截止日", "假设状态必须与证据强度匹配，未闭合不能强行关闭", "附件03/04 RC-07；交付物未闭合假设", f"已验证{VERIFIED}项、未闭合{UNCLOSED}项；H-01~03补证截止分别为2026-12-11/09/10", "可改述状态名称，但不得升级未闭合假设", "把H-01直接写已验证或遗漏H-03反驳"],
        ["行动项责任截止与验收完整", f"行动{len(ACTIONS)}项，已完成{CLOSED}项、未完成{OPEN}项；A-01~08均含责任人、截止日、状态和验收口径", "复盘结论必须转成可检查行动，而非建议口号", "附件05；交付物行动项台账", f"行动8项；状态计数{STATUS_COUNTS['进行中']}进行中/{STATUS_COUNTS['待验证']}待验证/{STATUS_COUNTS['已完成']}已完成；缺字段0", "允许更新进度但不得删除责任人与验收口径", "只写优化但不给责任、截止或验收标准"],
        ["边界判例与归档门禁执行正确", "CASE-01贡献为负不能判胜；CASE-02无独立验证只能暂定；CASE-03补证未归档不得关闭复盘；CASE-04不重复扣退款", "边界规则保证结论不越级、档案不提前关闭", "附件04判定边界；交付物勾稽与留痕", "四项边界全部正确；贡献桥与各项计数差为0", "可用等价表述，但判定方向须一致", "未补证即关闭档案或重复扣退款"],
        ["六表可审计交付与公式缓存（加分项）", f"交付物含复盘结论总表/目标实际对比/归因证据链/未闭合假设/行动项台账/勾稽与留痕六表，真实公式{FORMULA_COUNT}个且OOXML缓存可回读", "完整审计链使项目复盘可复算、可追踪、可归档", "deliverables全部sheet；tmp/stats.json", f"六表齐全；公式{FORMULA_COUNT}个；回读复算最大误差{FORMULA_MAX_ERROR}", "sheet命名可微调，但六类信息不可缺", "只有文本或单表、公式无缓存、证据链断裂"],
    ],
    online=False, difficulty="high")
assert len(spec["rubrics"]) == 10 and all(len(r) == 7 for r in spec["rubrics"])
with open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8") as f:
    json.dump(spec, f, ensure_ascii=False, indent=1)
print("generated", TID, "formula_count", FORMULA_COUNT, "max_error", FORMULA_MAX_ERROR)
print("totals", json.dumps(T, ensure_ascii=False))
