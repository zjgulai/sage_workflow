#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037446718099236 品牌定位与传播规划工作流 > 制定品牌传播主题（P2，meta_hit=false）
场景：棉朵BloomBaby 2027 年度品牌传播大主题制定。以 30 项品牌资产盘点为基础，对 12 个年度主题候选
      进行六维加权评分，执行广告法/母婴宣称合规红线校验，衍生 8 个渠道变体，并形成全年落地口径。
      本题是年度级品牌大主题，全年贯穿、资产沉淀导向；不是大促节点 campaign 短周期主题。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import os
import shutil
import sys
import zipfile
import xml.etree.ElementTree as ET
from calendar import monthrange
from collections import Counter, defaultdict
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth  # noqa: E402

TID = "7709037446718099236"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

# 生成目录内的系统残留不属于答案资产；生成前后均清理。
for base, dirs, files in os.walk(PKG):
    if "__pycache__" in dirs:
        shutil.rmtree(os.path.join(base, "__pycache__"))
        dirs.remove("__pycache__")
    for fn in files:
        if fn == ".DS_Store":
            os.remove(os.path.join(base, fn))

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
THEME_YEAR = 2027
PLAN_BATCH = "2027年度品牌大主题"
PLAN_FREEZE_DATE = date(2026, 12, 3)
TOTAL_ASSETS = 30
TOTAL_CANDIDATES = 12
TOTAL_CHANNELS = 8
TOTAL_VARIANTS = 12
APPROVED_VARIANTS = 8
REJECTED_VARIANTS = 4
TOTAL_BUDGET_WAN = Decimal("80.00")
SCORE_WEIGHTS = {
    "战略契合": Decimal("0.20"),
    "资产承接": Decimal("0.20"),
    "人群共鸣": Decimal("0.18"),
    "差异化": Decimal("0.16"),
    "年度延展": Decimal("0.16"),
    "执行可行": Decimal("0.10"),
}
ASSET_WEIGHTS = {
    "消费者识别": Decimal("0.25"),
    "差异化": Decimal("0.20"),
    "年度相关性": Decimal("0.25"),
    "跨场景延展": Decimal("0.20"),
    "合规适配": Decimal("0.10"),
}
CHANNEL_FIT_WEIGHTS = {
    "受众契合": Decimal("0.35"),
    "内容适配": Decimal("0.35"),
    "资产承载": Decimal("0.30"),
}
GRADES = ["核心资产", "重点资产", "培育资产", "观察资产"]
GATE_STATUSES = ["通过", "改写后通过", "阻断"]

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
NUM6_FMT = "0.000000"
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


def pct6_percent(a, b):
    return f"{q6(D(a) * D(100) / D(b)):.6f}%"


def fmt_money(x):
    return f"{q2(x):.2f}"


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


def weighted_score(values, weights):
    return q6(sum(D(v) * w for v, w in zip(values, weights)))


# ============================================================
# 二、品牌资产、主题候选、合规规则与渠道约束主数据
# ============================================================
asset_types = ["品牌理念", "产品利益", "用户洞察", "视觉符号", "内容IP", "服务体验"]

def asset(asset_id, asset_type, name, desc, owner, scores, touchpoints, evidence):
    return dict(asset_id=asset_id, asset_type=asset_type, name=name, desc=desc, owner=owner,
                recognition=scores[0], distinctiveness=scores[1], relevance=scores[2],
                scalability=scores[3], compliance_fit=scores[4], touchpoints=touchpoints,
                evidence=evidence)

assets = [
    asset("A01", "品牌理念", "柔护初心", "以柔软材质与照护细节回应新生儿家庭安全感需求", "品牌策略组", [4, 4, 5, 5, 5], 96, "品牌手册2026版P08"),
    asset("A02", "品牌理念", "分龄照护理念", "按月龄、尺码、场景拆分照护建议与产品选择路径", "品牌策略组", [4, 4, 5, 4, 5], 88, "产品线规划会纪要2026-09"),
    asset("A03", "品牌理念", "陪伴式育儿", "不替父母做决定，以证据和工具陪伴日常照护", "品牌策略组", [3, 4, 5, 4, 5], 72, "消费者访谈合集I-17"),
    asset("A04", "品牌理念", "科学安心", "以可验证信息降低新手家庭不确定感", "品牌策略组", [4, 3, 4, 4, 4], 66, "内容中台词云2026-10"),
    asset("A05", "品牌理念", "成长伙伴定位", "品牌角色从单品供应者转为成长阶段伙伴", "品牌策略组", [3, 4, 4, 4, 5], 58, "品牌资产复盘2026Q3"),
    asset("A06", "产品利益", "云感棉柔表层", "纸尿裤与棉柔巾共享的柔触材质利益点", "产品线营销组", [5, 4, 5, 4, 5], 118, "产品宣称证据包PC-11"),
    asset("A07", "产品利益", "分龄剪裁", "按月龄与体型差异设计贴合剪裁", "产品线营销组", [4, 4, 5, 4, 5], 92, "产品设计说明PD-07"),
    asset("A08", "产品利益", "透气干爽", "透气结构与吸收体组合带来的干爽体验", "产品线营销组", [4, 3, 5, 4, 4], 86, "实验室测试摘要LT-31"),
    asset("A09", "产品利益", "弱酸亲肤", "表层弱酸环境设计，需要完整测试限定语", "产品线营销组", [3, 4, 4, 3, 4], 49, "皮肤刺激测试ST-04"),
    asset("A10", "产品利益", "夜间吸收", "夜间长时间使用场景的吸收与反渗控制", "产品线营销组", [4, 3, 4, 3, 4], 61, "夜用场景测试NT-12"),
    asset("A11", "产品利益", "敏感肌适用测试", "完成指定敏感肌适用测试，表达必须保留测试边界", "质量与法规组", [3, 4, 4, 3, 4], 44, "检测报告TR-2026-18"),
    asset("A12", "用户洞察", "新手妈妈不确定感", "0-12个月宝宝家庭对尺码、肤质、夜间照护存在高频求证需求", "消费者洞察组", [4, 4, 5, 5, 5], 104, "母婴访谈样本N=86"),
    asset("A13", "用户洞察", "夜间连续睡眠需求", "家庭把夜间少打扰视为照护质量关键指标", "消费者洞察组", [4, 3, 5, 4, 5], 79, "睡眠场景日记研究S-09"),
    asset("A14", "用户洞察", "成分安全求证", "用户主动查找成分、检测、适用边界信息", "消费者洞察组", [5, 4, 4, 4, 4], 91, "搜索词与客服问题合并样本"),
    asset("A15", "用户洞察", "成长里程碑记录", "翻身、爬行、学步等节点适合承载陪伴叙事", "消费者洞察组", [3, 4, 4, 5, 5], 67, "社区内容语义聚类C-22"),
    asset("A16", "用户洞察", "祖辈照护协同", "祖辈参与照护时需要统一分龄口径", "消费者洞察组", [3, 4, 4, 4, 5], 46, "家庭协同访谈F-13"),
    asset("A17", "用户洞察", "户外出行场景", "出行更换、收纳、应急是年度可延展场景", "消费者洞察组", [3, 3, 4, 4, 5], 39, "出行场景观察O-06"),
    asset("A18", "视觉符号", "棉朵花瓣图形", "品牌核心识别图形，已在包装与详情页稳定使用", "品牌设计组", [5, 5, 4, 5, 5], 132, "视觉资产库VA-01"),
    asset("A19", "视觉符号", "柔蓝主色", "低饱和柔蓝色系，适用于母婴家庭沟通", "品牌设计组", [4, 4, 4, 5, 5], 105, "视觉资产库VA-02"),
    asset("A20", "视觉符号", "成长刻度线", "可承载月龄、身高、成长节点的线性视觉元素", "品牌设计组", [3, 5, 4, 5, 5], 74, "视觉资产库VA-09"),
    asset("A21", "视觉符号", "云朵轮廓", "柔软感辅助图形，适合社媒轻内容", "品牌设计组", [4, 3, 4, 4, 5], 68, "视觉资产库VA-05"),
    asset("A22", "视觉符号", "宝宝足迹icon", "用于成长节点与线下物料点缀", "品牌设计组", [3, 4, 4, 4, 5], 52, "视觉资产库VA-13"),
    asset("A23", "内容IP", "柔护实验室", "以测试、拆解、证据解释为核心的内容栏目", "内容营销组", [4, 4, 4, 5, 4], 83, "内容栏目复盘CR-2026-10"),
    asset("A24", "内容IP", "成长每一步栏目", "围绕月龄里程碑的连续栏目，名称与年度主题天然承接", "内容营销组", [3, 5, 5, 5, 5], 77, "内容栏目复盘CR-2026-11"),
    asset("A25", "内容IP", "妈妈求证笔记", "把用户高频问题转成可验证问答", "内容营销组", [4, 4, 4, 4, 4], 69, "内容栏目复盘CR-2026-08"),
    asset("A26", "内容IP", "分龄育儿日历", "按月龄组织照护提醒和产品使用边界", "内容营销组", [3, 4, 4, 5, 5], 57, "私域内容排期PM-2026"),
    asset("A27", "服务体验", "棉柔试用服务", "新客可申请指定规格试用，表达不得承诺结果", "会员运营组", [3, 3, 4, 4, 4], 43, "会员服务SOP SV-03"),
    asset("A28", "服务体验", "育儿顾问答疑", "顾问提供尺码选择与护理信息参考，不替代医疗建议", "会员运营组", [4, 3, 4, 4, 4], 75, "顾问知识库K-18"),
    asset("A29", "服务体验", "尺码更换指导", "依据月龄、体重、腿围帮助用户判断尺码", "会员运营组", [3, 3, 4, 3, 5], 51, "尺码咨询工单样本"),
    asset("A30", "服务体验", "会员成长档案", "会员可记录月龄、尺码偏好和试用反馈", "会员运营组", [3, 4, 4, 5, 5], 63, "会员系统功能说明MF-05"),
]
assert len(assets) == TOTAL_ASSETS
assert Counter(a["asset_type"] for a in assets) == {"品牌理念": 5, "产品利益": 6, "用户洞察": 6, "视觉符号": 5, "内容IP": 4, "服务体验": 4}
asset_weight_values = list(ASSET_WEIGHTS.values())
for a in assets:
    vals = [a["recognition"], a["distinctiveness"], a["relevance"], a["scalability"], a["compliance_fit"]]
    a["strength"] = weighted_score(vals, asset_weight_values)
    if a["strength"] >= Decimal("4.5"):
        a["tier"] = "核心资产"
    elif a["strength"] >= Decimal("4.0"):
        a["tier"] = "重点资产"
    elif a["strength"] >= Decimal("3.5"):
        a["tier"] = "培育资产"
    else:
        a["tier"] = "观察资产"
asset_by_id = {a["asset_id"]: a for a in assets}
asset_type_counts = Counter(a["asset_type"] for a in assets)
asset_tier_counts = Counter(a["tier"] for a in assets)
asset_strength_avg = q6(sum(a["strength"] for a in assets) / D(len(assets)))


def candidate(candidate_id, theme, support, insight, source, asset_ids, segment, scores, owner):
    return dict(candidate_id=candidate_id, theme=theme, support=support, insight=insight,
                source=source, asset_ids=asset_ids, segment=segment,
                strategy=scores[0], asset_carry=scores[1], audience=scores[2],
                differentiation=scores[3], annual=scores[4], feasibility=scores[5], owner=owner)

candidates = [
    candidate("C01", "柔护成长每一步", "以分龄棉柔照护，陪伴宝宝成长每一步", "新手家庭需要在连续成长节点中获得稳定、可验证的照护支持", "品牌资产盘点+内容IP复用", ["A01", "A06", "A24"], "0-36个月宝宝家庭", [5, 5, 5, 4, 5, 4], "品牌策略组"),
    candidate("C02", "安心感看得见", "100%安心，妈妈放心选", "用户希望安全承诺可被看见和验证", "成分求证洞察", ["A14", "A23", "A28"], "0-24个月宝宝家庭", [4, 4, 4, 3, 4, 4], "消费者洞察组"),
    candidate("C03", "第一道温柔防线", "宝宝第一道温柔防线", "纸尿裤被视为宝宝皮肤接触的第一层日常防护", "产品利益联想", ["A06", "A11", "A18"], "0-12个月宝宝家庭", [5, 4, 4, 5, 3, 4], "产品线营销组"),
    candidate("C04", "宝宝敏感修护力", "修护湿疹，舒缓红痒", "敏感肌家庭关注红痒与舒缓", "敏感肌场景提案", ["A09", "A11", "A23"], "敏感肌关注家庭", [3, 4, 4, 5, 3, 3], "产品线营销组"),
    candidate("C05", "一起成长的小柔软", "把日常照护做得更柔软", "柔软既是材质利益，也是亲子关系情绪价值", "用户共创工作坊", ["A03", "A15", "A21"], "0-36个月宝宝家庭", [4, 4, 4, 3, 4, 5], "内容营销组"),
    candidate("C06", "科学育儿不焦虑", "用可验证知识减少育儿不确定", "信息过载下，父母需要简洁可信的求证路径", "求证行为洞察", ["A02", "A12", "A25"], "新手父母", [4, 3, 4, 3, 4, 4], "消费者洞察组"),
    candidate("C07", "零刺激纯净守护", "零刺激零风险，纯净守护", "对刺激与风险的担忧驱动安全类表达", "安全承诺提案", ["A08", "A09", "A19"], "0-12个月宝宝家庭", [4, 4, 4, 4, 3, 4], "产品线营销组"),
    candidate("C08", "百万妈妈的柔护选择", "百万妈妈的选择", "从众背书可降低首次购买决策成本", "渠道销售提议", ["A06", "A10", "A27"], "首购母婴家庭", [4, 4, 3, 3, 4, 5], "电商运营组"),
    candidate("C09", "比妈妈更懂宝宝", "比妈妈更懂宝宝的细腻需要", "品牌希望表达专业理解力", "创意代理提案", ["A12", "A13", "A23"], "新手父母", [3, 3, 4, 4, 3, 4], "外部创意复盘"),
    candidate("C10", "小月龄安心研究所", "把分龄证据讲清楚", "小月龄家庭更依赖证据化、分龄化内容", "内容IP延展", ["A02", "A23", "A26"], "0-12个月宝宝家庭", [4, 4, 4, 4, 4, 3], "内容营销组"),
    candidate("C11", "全天候宝宝护盾", "全天候护盾级防护", "出行与夜间场景需要持续保护感", "场景化提案", ["A08", "A10", "A17"], "出行与夜间照护家庭", [3, 3, 3, 4, 3, 4], "渠道运营组"),
    candidate("C12", "棉柔陪伴成长季", "这一季，棉柔陪伴成长", "柔软陪伴适合季节性内容，但年度延展不足", "季节主题沿用", ["A03", "A15", "A22"], "0-36个月宝宝家庭", [3, 4, 4, 3, 2, 5], "内容营销组"),
]
assert len(candidates) == TOTAL_CANDIDATES
score_weight_values = list(SCORE_WEIGHTS.values())
for c in candidates:
    vals = [c["strategy"], c["asset_carry"], c["audience"], c["differentiation"], c["annual"], c["feasibility"]]
    c["weighted_score"] = weighted_score(vals, score_weight_values)
    c["linked_asset_avg"] = q6(sum(asset_by_id[x]["strength"] for x in c["asset_ids"]) / D(3))
for c in candidates:
    higher = sum(1 for o in candidates if o["weighted_score"] > c["weighted_score"])
    c["rank"] = higher + 1

# 合规触发词一行一条，便于交付物和复核脚本逐字匹配。
def rule(rule_id, category, trigger, severity, disposition, guidance, evidence, basis):
    return dict(rule_id=rule_id, category=category, trigger=trigger, severity=severity,
                disposition=disposition, guidance=guidance, evidence=evidence, basis=basis)

compliance_rules = [
    rule("R01", "绝对化用语", "第一", "阻断", "阻断出局", "删除序位/绝对化表达，改为可验证场景利益", "不得使用未证实序位", "广告法第九条"),
    rule("R01", "绝对化用语", "首选", "阻断", "阻断出局", "删除首选，改为适合某类场景", "不得使用绝对化推荐", "广告法第九条"),
    rule("R01", "绝对化用语", "顶级", "阻断", "阻断出局", "删除顶级，改用客观设计描述", "不得使用绝对化评价", "广告法第九条"),
    rule("R01", "绝对化用语", "最佳", "阻断", "阻断出局", "删除最佳，改用测试边界内表达", "不得使用绝对化评价", "广告法第九条"),
    rule("R01", "绝对化用语", "极致", "阻断", "阻断出局", "删除极致，避免不可证实最高级", "不得使用绝对化评价", "广告法第九条"),
    rule("R02", "零风险承诺", "零刺激", "阻断", "阻断出局", "改为经指定测试的边界化表述", "测试报告不足以支持零风险", "广告法第四条、母婴用品宣称审查口径"),
    rule("R02", "零风险承诺", "零风险", "阻断", "阻断出局", "删除零风险，补充使用注意事项", "不得排除全部使用风险", "广告法第四条、母婴用品宣称审查口径"),
    rule("R02", "零风险承诺", "无风险", "阻断", "阻断出局", "删除无风险，改为风险提示", "不得排除全部使用风险", "广告法第四条"),
    rule("R02", "零风险承诺", "绝对安全", "阻断", "阻断出局", "删除绝对安全，改为检测项目与适用范围", "不得使用绝对安全承诺", "广告法第九条"),
    rule("R03", "医疗功效宣称", "治疗", "阻断", "阻断出局", "删除治疗，必要时提示就医", "普通母婴用品不得宣称治疗", "广告法第十七条"),
    rule("R03", "医疗功效宣称", "治愈", "阻断", "阻断出局", "删除治愈，必要时提示就医", "普通母婴用品不得宣称治愈", "广告法第十七条"),
    rule("R03", "医疗功效宣称", "消炎", "阻断", "阻断出局", "删除消炎，不得暗示药理作用", "普通母婴用品不得宣称医疗作用", "广告法第十七条"),
    rule("R03", "医疗功效宣称", "抗病毒", "阻断", "阻断出局", "删除抗病毒，不得暗示药理作用", "普通母婴用品不得宣称医疗作用", "广告法第十七条"),
    rule("R03", "医疗功效宣称", "修护湿疹", "阻断", "阻断出局", "删除湿疹修护，改为皮肤护理场景提示", "湿疹属于医疗相关表述", "广告法第十七条、母婴宣称审查口径"),
    rule("R03", "医疗功效宣称", "修复湿疹", "阻断", "阻断出局", "删除湿疹修复，改为皮肤护理场景提示", "湿疹属于医疗相关表述", "广告法第十七条、母婴宣称审查口径"),
    rule("R03", "医疗功效宣称", "预防疾病", "阻断", "阻断出局", "删除预防疾病，必要时提示就医", "普通母婴用品不得宣称疾病预防", "广告法第十七条"),
    rule("R03", "医疗功效宣称", "舒缓红痒", "阻断", "阻断出局", "删除红痒舒缓，避免暗示症状改善", "症状改善属于医疗相关表述", "广告法第十七条、母婴宣称审查口径"),
    rule("R04", "未经证实数据背书", "百万妈妈", "改写", "改写后复核", "补充真实统计口径、时间范围和来源，或删除数量背书", "需销售/会员数据证明", "广告法第十一条"),
    rule("R04", "未经证实数据背书", "99%", "改写", "改写后复核", "补充数据来源、样本、期限，或删除百分比", "需统计口径证明", "广告法第十一条"),
    rule("R04", "未经证实数据背书", "100%", "改写", "改写后复核", "删除100%或改为可验证限定条件", "百分比承诺需完整证据", "广告法第十一条"),
    rule("R04", "未经证实数据背书", "销量领先", "改写", "改写后复核", "补充第三方口径与期限，或删除领先", "需市场数据证明", "广告法第十一条"),
    rule("R05", "比较与贬损", "比所有", "改写", "改写后复核", "删除全域比较，改为自身设计特点", "不得无依据比较", "广告法第十三条"),
    rule("R05", "比较与贬损", "优于所有", "改写", "改写后复核", "删除全域比较，改为自身设计特点", "不得无依据比较", "广告法第十三条"),
    rule("R05", "比较与贬损", "比妈妈更懂", "改写", "改写后复核", "改为理解妈妈照护难题，避免贬损照护者", "比较关系不得制造贬损", "广告法第十三条、母婴传播伦理口径"),
    rule("R05", "比较与贬损", "超越所有", "改写", "改写后复核", "删除全域比较，改为客观设计描述", "不得无依据比较", "广告法第十三条"),
    rule("R06", "过度功效泛化", "全天候", "改写", "改写后复核", "改为夜间/出行等限定场景，不承诺全天无例外", "功效表达需限定场景", "广告法第四条、母婴宣称审查口径"),
    rule("R06", "过度功效泛化", "护盾级", "改写", "改写后复核", "删除护盾级，改为具体材质或结构设计", "不得用抽象等级替代证据", "广告法第四条"),
    rule("R06", "过度功效泛化", "全方位保护", "改写", "改写后复核", "改为限定场景照护支持", "全方位属于不可验证泛化", "广告法第四条"),
    rule("R06", "过度功效泛化", "免疫力", "改写", "改写后复核", "普通用品不得关联免疫力提升", "免疫功能需医疗证据", "广告法第十七条"),
    rule("R07", "焦虑操纵", "不买就落后", "阻断", "阻断出局", "删除威胁式表达", "不得利用育儿焦虑施压", "母婴传播伦理口径"),
    rule("R07", "焦虑操纵", "错过后悔", "阻断", "阻断出局", "删除威胁式表达", "不得利用育儿焦虑施压", "母婴传播伦理口径"),
    rule("R07", "焦虑操纵", "焦虑妈妈必备", "阻断", "阻断出局", "删除焦虑标签和必备压力", "不得给母婴人群贴负面标签", "母婴传播伦理口径"),
]

for c in candidates:
    text = c["theme"] + "｜" + c["support"]
    hits = []
    for r in compliance_rules:
        if r["trigger"] in text:
            hits.append(dict(candidate_id=c["candidate_id"], theme=c["theme"], rule_id=r["rule_id"],
                             category=r["category"], trigger=r["trigger"], matched_text=r["trigger"],
                             severity=r["severity"], disposition=r["disposition"], guidance=r["guidance"],
                             evidence=r["evidence"], basis=r["basis"]))
    c["compliance_hits"] = hits
    if any(h["severity"] == "阻断" for h in hits):
        c["gate_status"] = "阻断"
    elif hits:
        c["gate_status"] = "改写后通过"
    else:
        c["gate_status"] = "通过"

compliance_hits = [h for c in candidates for h in c["compliance_hits"]]
status_counts = Counter(c["gate_status"] for c in candidates)
hit_severity_counts = Counter(h["severity"] for h in compliance_hits)
hit_rule_counts = Counter(h["rule_id"] for h in compliance_hits)
hit_candidates = sorted({h["candidate_id"] for h in compliance_hits})
assert sum(status_counts.values()) == TOTAL_CANDIDATES
assert status_counts == {"通过": 5, "改写后通过": 4, "阻断": 3}
assert len(compliance_hits) == 10
assert hit_severity_counts == {"阻断": 5, "改写": 5}

pass_scores = [c["weighted_score"] for c in candidates if c["gate_status"] == "通过"]
winner_score = max(pass_scores)
for c in candidates:
    if c["gate_status"] == "通过" and c["weighted_score"] == winner_score:
        c["decision"] = "年度主题"
    elif c["gate_status"] == "通过" and c["weighted_score"] >= Decimal("3.8"):
        c["decision"] = "备选主题"
    elif c["gate_status"] == "改写后通过":
        c["decision"] = "改写后复核"
    elif c["gate_status"] == "阻断":
        c["decision"] = "阻断出局"
    else:
        c["decision"] = "观察"
winner = next(c for c in candidates if c["decision"] == "年度主题")
alternates = [c for c in candidates if c["decision"] == "备选主题"]
blocked_candidates = [c for c in candidates if c["gate_status"] == "阻断"]
rewrite_candidates = [c for c in candidates if c["gate_status"] == "改写后通过"]
assert winner["candidate_id"] == "C01"
assert [c["candidate_id"] for c in alternates] == ["C05", "C10"]
winner_asset_avg = winner["linked_asset_avg"]

channels = [
    dict(channel="天猫旗舰店", role="货架心智与详情页首屏", max_chars=16, audience=4, content=4, asset=5, note="首屏标题需完整保留年度主题核心词"),
    dict(channel="抖音电商", role="短视频内容与直播承接", max_chars=24, audience=5, content=5, asset=4, note="口播开头3秒内出现核心词"),
    dict(channel="小红书", role="种草笔记与搜索承接", max_chars=24, audience=5, content=5, asset=4, note="标题可使用生活化语序，但不得删减核心词"),
    dict(channel="微信私域", role="社群、公众号与顾问转发", max_chars=20, audience=4, content=4, asset=5, note="顾问转发版必须带证据限定语"),
    dict(channel="京东自营", role="货架搜索与品质背书", max_chars=16, audience=4, content=4, asset=4, note="不叠加促销机制，避免与大促主题混用"),
    dict(channel="线下母婴店", role="门店陈列与导购话术", max_chars=22, audience=3, content=4, asset=5, note="导购话术需保留服务边界"),
    dict(channel="视频号", role="栏目化内容与直播回放", max_chars=28, audience=4, content=4, asset=4, note="栏目名可与主题用分隔符组合"),
    dict(channel="会员CRM", role="会员月龄旅程与复访提醒", max_chars=26, audience=5, content=3, asset=5, note="按宝宝月龄触发，不使用焦虑施压措辞"),
]
assert len(channels) == TOTAL_CHANNELS
channel_by_name = {c["channel"]: c for c in channels}
channel_weight_values = list(CHANNEL_FIT_WEIGHTS.values())
for ch in channels:
    ch["fit_score"] = weighted_score([ch["audience"], ch["content"], ch["asset"]], channel_weight_values)

variant_specs = [
    ("V01", "天猫旗舰店", "棉朵柔护成长每一步", "正式变体"),
    ("V02", "抖音电商", "柔护成长每一步，分龄照护看得见", "正式变体"),
    ("V03", "小红书", "把柔护做对，陪宝宝成长每一步", "正式变体"),
    ("V04", "微信私域", "分龄柔护，陪伴成长每一步", "正式变体"),
    ("V05", "京东自营", "专业柔护成长每一步", "正式变体"),
    ("V06", "线下母婴店", "到店感受棉朵柔护成长每一步", "正式变体"),
    ("V07", "视频号", "柔护成长每一步｜棉朵年度育儿观察", "正式变体"),
    ("V08", "会员CRM", "你的宝宝成长每一步，都值得柔护", "正式变体"),
    ("X01", "抖音电商", "零刺激柔护成长每一步", "退回草稿"),
    ("X02", "小红书", "柔护每一步", "退回草稿"),
    ("X03", "微信私域", "微信私域超长版本柔护成长每一步分龄照护陪伴宝宝安心成长", "退回草稿"),
    ("X04", "京东自营", "宝宝第一道柔护成长每一步", "退回草稿"),
]
variant_block_triggers = ["零刺激", "零风险", "100%", "第一", "修护湿疹", "舒缓红痒"]
variants = []
for vid, channel, text, kind in variant_specs:
    ch = channel_by_name[channel]
    core_count = sum(1 for token in ["柔护", "成长", "每一步"] if token in text)
    prohibited_hits = sum(text.count(t) for t in variant_block_triggers)
    length_ok = len(text) <= ch["max_chars"]
    core_ok = core_count == 3
    compliance_ok = prohibited_hits == 0
    fit = ch["fit_score"]
    approved = kind == "正式变体" and length_ok and core_ok and compliance_ok and fit >= Decimal("3.5")
    reasons = []
    if not length_ok:
        reasons.append("超渠道字符上限")
    if not core_ok:
        reasons.append("核心词不完整")
    if not compliance_ok:
        reasons.append("触发合规红线")
    if fit < Decimal("3.5"):
        reasons.append("渠道适配不足")
    variants.append(dict(variant_id=vid, channel=channel, text=text, kind=kind, max_chars=ch["max_chars"],
                         char_len=len(text), length_pass=1 if length_ok else 0,
                         core_count=core_count, core_pass=1 if core_ok else 0,
                         prohibited_hits=prohibited_hits, compliance_pass=1 if compliance_ok else 0,
                         audience=ch["audience"], content=ch["content"], asset=ch["asset"],
                         fit_score=fit, validation="通过" if approved else "退回",
                         note="进入年度口径库" if approved else "；".join(reasons)))
assert len(variants) == TOTAL_VARIANTS
variant_validation_counts = Counter(v["validation"] for v in variants)
variant_kind_counts = Counter(v["kind"] for v in variants)
approved_channels = sorted({v["channel"] for v in variants if v["validation"] == "通过"})
assert variant_validation_counts == {"通过": APPROVED_VARIANTS, "退回": REJECTED_VARIANTS}
assert len(approved_channels) == TOTAL_CHANNELS
fit_scores = [v["fit_score"] for v in variants if v["kind"] == "正式变体"]
fit_min = min(fit_scores)
fit_max = max(fit_scores)

monthly_focus = [
    (1, "主题发布与核心视觉启用", "A01/A06/A18/A24", "天猫旗舰店", "年度主题主视觉、详情页首屏、品牌宣言", "主视觉与宣称法务双人复核"),
    (2, "分龄照护证据科普", "A02/A12/A25", "微信私域", "分龄照护图文与顾问转发素材", "证据限定语完整"),
    (3, "柔护实验室第一轮", "A06/A23", "抖音电商", "材质触感与透气性可视化内容", "测试结果不得外推"),
    (4, "成长里程碑内容", "A15/A20/A24", "小红书", "翻身、爬行、学步节点笔记模板", "不制造发育焦虑"),
    (5, "会员试用反馈沉淀", "A27/A30", "会员CRM", "试用反馈收集与尺码建议口径", "试用不承诺结果"),
    (6, "年中资产复盘", "A01/A18/A24", "视频号", "半年度资产使用盘点与主题回顾", "复盘只调整素材不改主主题"),
    (7, "夜间睡眠场景内容", "A10/A13", "小红书", "夜间照护场景内容与FAQ", "不承诺睡眠时长"),
    (8, "出行照护场景内容", "A17/A21", "抖音电商", "出行更换与收纳场景短视频", "场景表述限定"),
    (9, "育儿顾问答疑专题", "A28/A29", "微信私域", "顾问答疑脚本与尺码选择卡片", "服务边界提示完整"),
    (10, "妈妈求证笔记专题", "A14/A25", "小红书", "成分求证、检测边界、常见误读内容", "引用检测报告编号"),
    (11, "年度资产复用强化", "A07/A19/A26", "京东自营", "分龄剪裁和视觉资产货架化复用", "不叠加促销机制"),
    (12, "年度资产沉淀封存", "A01/A18/A20/A24", "天猫旗舰店", "年度主题资产包、口径库和复盘证据归档", "归档版本与合规证据一致"),
]
assert len(monthly_focus) == 12

budget_modules = [
    dict(module="核心视觉资产系统", weight=Decimal("0.30"), purpose="主视觉、花瓣图形、成长刻度线和渠道模板母版"),
    dict(module="主题文案与证据口径", weight=Decimal("0.20"), purpose="年度主口径、证据限定语、顾问话术与FAQ"),
    dict(module="渠道变体模板", weight=Decimal("0.35"), purpose="8个渠道的标题、首屏、短视频封面与导购物料适配"),
    dict(module="合规复核与测试", weight=Decimal("0.15"), purpose="广告法复核、母婴宣称证据留存、上线前抽检"),
]
assert q2(sum(m["weight"] for m in budget_modules)) == Decimal("1.00")
for m in budget_modules:
    m["amount"] = q2(TOTAL_BUDGET_WAN * m["weight"])
budget_total_allocated = q2(sum(m["amount"] for m in budget_modules))
budget_difference = q2(budget_total_allocated - TOTAL_BUDGET_WAN)
assert budget_difference == Decimal("0.00")

# ============================================================
# 三、附件01-05：只放输入、规则、约束和证据，不放结果汇总
# ============================================================
def save_input_wb(wb, filename):
    path = os.path.join(ATT, filename)
    wb.save(path)
    return path

attachment_paths = []

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "品牌资产明细"
headers = ["资产编号", "资产类型", "资产名称", "资产说明", "责任组", "消费者识别(1-5)", "差异化(1-5)", "年度相关性(1-5)", "跨场景延展(1-5)", "合规适配(1-5)", "年度触点数", "证据位置"]
rows = [[a["asset_id"], a["asset_type"], a["name"], a["desc"], a["owner"], a["recognition"], a["distinctiveness"], a["relevance"], a["scalability"], a["compliance_fit"], a["touchpoints"], a["evidence"]] for a in assets]
write_table(ws, 1, headers, rows, fmts={6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT, 11: INT_FMT}, widths=[12, 12, 18, 42, 16, 13, 12, 14, 14, 12, 12, 24], title="棉朵BloomBaby 2027年度品牌资产盘点明细")
ws2 = wb.create_sheet("资产类型定义")
write_table(ws2, 1, ["资产类型", "定义", "盘点口径", "年度使用要求"], [
    ["品牌理念", "品牌长期主张、角色与价值承诺", "必须已写入品牌手册或年度策略", "全年稳定使用，不随单节点改口"],
    ["产品利益", "可由产品设计、测试或成分证据支持的利益点", "必须有证据编号或测试摘要", "只保留可验证利益，不外推功效"],
    ["用户洞察", "来自访谈、搜索、客服或社区数据的人群需求", "样本来源与日期可追溯", "用于主题洞察与内容选题"],
    ["视觉符号", "可跨渠道复用的图形、色彩、栏目化视觉元素", "已进入视觉资产库", "保持核心识别一致"],
    ["内容IP", "可持续更新的栏目、专题或内容机制", "至少有连续两期复盘", "承担年度资产沉淀"],
    ["服务体验", "会员、顾问、试用与售后形成的服务资产", "有SOP或系统说明", "不得承诺医疗或确定结果"],
], widths=[14, 42, 34, 36], title="品牌资产类型与盘点口径")
ws3 = wb.create_sheet("评分口径")
write_table(ws3, 1, ["评分维度", "权重", "5分锚点", "3分锚点", "1分锚点"], [
    ["消费者识别", float(ASSET_WEIGHTS["消费者识别"]), "用户可稳定识别并主动联想品牌", "部分触点可识别", "基本无法识别"],
    ["差异化", float(ASSET_WEIGHTS["差异化"]), "与同类母婴品牌表达明显区隔", "有一定区隔", "通用化表达"],
    ["年度相关性", float(ASSET_WEIGHTS["年度相关性"]), "能贯穿全年核心场景", "只适合部分季度", "只适合单次节点"],
    ["跨场景延展", float(ASSET_WEIGHTS["跨场景延展"]), "可覆盖货架、内容、私域、线下", "可覆盖两类渠道", "只能单点使用"],
    ["合规适配", float(ASSET_WEIGHTS["合规适配"]), "证据完整且表达边界清晰", "需补限定语", "存在高风险宣称"],
], fmts={2: NUM6_FMT}, widths=[16, 12, 34, 30, 30], title="品牌资产五维评分口径")
attachment_paths.append(save_input_wb(wb, "附件01_年度品牌资产盘点总账.xlsx"))

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "主题候选池"
headers = ["候选编号", "主题名称", "支撑语", "核心洞察", "来源", "资产1", "资产2", "资产3", "目标人群", "战略契合(1-5)", "资产承接(1-5)", "人群共鸣(1-5)", "差异化(1-5)", "年度延展(1-5)", "执行可行(1-5)", "提案责任组"]
rows = [[c["candidate_id"], c["theme"], c["support"], c["insight"], c["source"], *c["asset_ids"], c["segment"], c["strategy"], c["asset_carry"], c["audience"], c["differentiation"], c["annual"], c["feasibility"], c["owner"]] for c in candidates]
write_table(ws, 1, headers, rows, fmts={10: INT_FMT, 11: INT_FMT, 12: INT_FMT, 13: INT_FMT, 14: INT_FMT, 15: INT_FMT}, widths=[12, 20, 34, 46, 24, 10, 10, 10, 22, 13, 13, 13, 12, 12, 13, 18], title="棉朵BloomBaby 2027年度传播主题候选池")
ws2 = wb.create_sheet("候选语素说明")
write_table(ws2, 1, ["候选编号", "主题语素", "支撑语素", "审查提示"], [
    [c["candidate_id"], c["theme"], c["support"], "主题与支撑语须合并审查；不得只审主题不审支撑语"] for c in candidates
], widths=[12, 24, 42, 48], title="候选主题语素与合并审查提示")
ws3 = wb.create_sheet("候选来源说明")
write_table(ws3, 1, ["来源类型", "说明", "使用约束"], [
    ["品牌资产盘点", "从既有品牌理念、产品利益、内容IP中提取", "不得脱离资产证据空造概念"],
    ["消费者洞察", "来自访谈、搜索、客服与社区样本", "不得把单条访谈当全量事实"],
    ["渠道销售提议", "渠道基于转化经验提出的表达", "必须经合规与品牌双重复核"],
    ["外部创意复盘", "历史代理创意或未采用方向", "沿用前必须重查合规和资产承接"],
], widths=[18, 46, 42], title="主题候选来源与使用约束")
attachment_paths.append(save_input_wb(wb, "附件02_年度传播主题候选池.xlsx"))

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "评分权重"
write_table(ws, 1, ["评分维度", "权重", "权重性质", "使用说明"], [
    ["战略契合", float(SCORE_WEIGHTS["战略契合"]), "加权维度", "是否承接年度品牌角色与业务重点"],
    ["资产承接", float(SCORE_WEIGHTS["资产承接"]), "加权维度", "是否能复用并沉淀既有品牌资产"],
    ["人群共鸣", float(SCORE_WEIGHTS["人群共鸣"]), "加权维度", "是否回应目标母婴家庭真实需求"],
    ["差异化", float(SCORE_WEIGHTS["差异化"]), "加权维度", "是否与泛母婴柔软/安全表达区隔"],
    ["年度延展", float(SCORE_WEIGHTS["年度延展"]), "加权维度", "是否覆盖全年场景而不是短促节点"],
    ["执行可行", float(SCORE_WEIGHTS["执行可行"]), "加权维度", "是否能跨渠道稳定落地"],
], fmts={2: NUM6_FMT}, widths=[16, 12, 16, 48], title="主题候选六维评分权重")
ws2 = wb.create_sheet("评分锚点")
write_table(ws2, 1, ["评分维度", "5分锚点", "3分锚点", "1分锚点"], [
    ["战略契合", "直接承接年度品牌角色并能指导全年传播", "只承接部分品牌任务", "与年度方向无关"],
    ["资产承接", "可同时承接3项以上高强度资产", "承接少量资产", "基本无资产承接"],
    ["人群共鸣", "高频、真实、跨月龄需求", "局部人群有共鸣", "人群需求弱或虚构"],
    ["差异化", "表达、资产、机制均有明显区隔", "表达有小区隔", "通用口号"],
    ["年度延展", "可覆盖四季、月龄与多渠道", "可覆盖部分周期", "只适合单节点"],
    ["执行可行", "现有素材与渠道机制即可落地", "需部分新增制作", "落地成本高或不可控"],
], widths=[16, 42, 34, 34], title="主题候选评分锚点")
ws3 = wb.create_sheet("决策规则")
write_table(ws3, 1, ["规则编号", "规则", "判定要求"], [
    ["D01", "六维权重合计必须为1.000000", "权重闭合差为0才允许评分"],
    ["D02", "综合分保留6位小数", "按Decimal与ROUND_HALF_UP口径复算"],
    ["D03", "合规阻断候选不得成为年度主题", "无论综合分多高均出局"],
    ["D04", "改写后通过候选不得直接上线", "完成改写、证据补齐和复核后才可进入储备"],
    ["D05", "年度主题优先从通过候选中选综合分最高者", "同分时依次比较年度延展、资产承接、执行可行"],
    ["D06", "年度主题必须能沉淀全年资产", "不得采用只服务单个大促或季节节点的主题"],
], widths=[12, 48, 48], title="主题决策与门槛规则")
attachment_paths.append(save_input_wb(wb, "附件03_主题评分权重与决策规则.xlsx"))

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "红线触发词"
headers = ["规则编号", "红线类别", "触发词", "严重度", "处置", "改写指引", "证据要求", "依据"]
rows = [[r["rule_id"], r["category"], r["trigger"], r["severity"], r["disposition"], r["guidance"], r["evidence"], r["basis"]] for r in compliance_rules]
write_table(ws, 1, headers, rows, widths=[10, 18, 16, 10, 14, 46, 34, 34], title="广告法与母婴宣称合规红线触发词矩阵")
ws2 = wb.create_sheet("严重度处置")
write_table(ws2, 1, ["严重度", "判定含义", "主题决策影响", "后续动作"], [
    ["阻断", "存在绝对化、零风险、医疗功效或焦虑操纵等不可接受表达", "候选主题直接出局", "不得上线；如需保留概念必须重写并重新立项"],
    ["改写", "存在可修正的数据、比较或泛化表达", "不得直接成为年度主题", "删除或补证后由法务与品牌复核"],
    ["通过", "未命中触发词且证据边界完整", "可进入评分排序", "上线前仍按渠道素材复核"],
], widths=[12, 46, 34, 46], title="合规严重度与处置口径")
ws3 = wb.create_sheet("母婴宣称证据要求")
write_table(ws3, 1, ["宣称类型", "允许表达边界", "必要证据", "禁止表达"], [
    ["材质触感", "可描述材质结构、触感设计与使用场景", "产品设计说明、测试摘要", "不得承诺零刺激或绝对安全"],
    ["皮肤敏感", "可说明已完成指定测试及适用边界", "检测报告、样本与测试条件", "不得宣称治疗、修护湿疹或改善症状"],
    ["数据背书", "可使用有来源、期限、口径的数据", "销售/会员/第三方统计证明", "不得使用无来源百分比或人数背书"],
    ["服务建议", "可提供尺码、护理、使用信息参考", "顾问SOP与知识库", "不得替代医生诊断或制造育儿焦虑"],
], widths=[16, 48, 34, 44], title="母婴用品常见宣称证据边界")
attachment_paths.append(save_input_wb(wb, "附件04_广告法与母婴宣称合规红线矩阵.xlsx"))

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "渠道触点约束"
headers = ["渠道", "渠道角色", "字符上限", "受众契合(1-5)", "内容适配(1-5)", "资产承载(1-5)", "落地约束"]
rows = [[c["channel"], c["role"], c["max_chars"], c["audience"], c["content"], c["asset"], c["note"]] for c in channels]
write_table(ws, 1, headers, rows, fmts={3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT}, widths=[14, 28, 12, 14, 14, 14, 48], title="年度主题分渠道触点与变体约束")
ws2 = wb.create_sheet("年度节奏边界")
write_table(ws2, 1, ["季度", "年度阶段任务", "边界要求", "资产沉淀要求"], [
    ["Q1", "主题发布、核心视觉启用、证据科普启动", "只做年度主题，不绑定大促机制", "形成主视觉、主口径和首轮证据包"],
    ["Q2", "成长里程碑内容、会员反馈沉淀、年中复盘", "月度节奏可优化素材，不改年度主主题", "沉淀里程碑模板和会员反馈证据"],
    ["Q3", "夜间、出行等高频场景扩展", "场景延展不得外推功效", "沉淀场景化内容资产"],
    ["Q4", "顾问答疑、求证专题、资产复用与年度封存", "不得把年末大促主题替代年度主题", "归档口径库、资产包和复盘证据"],
], widths=[10, 44, 44, 44], title="2027年度主题落地节奏边界")
ws3 = wb.create_sheet("落地资源约束")
write_table(ws3, 1, ["项目", "数值", "单位", "说明"], [
    ["年度主题落地总预算", float(TOTAL_BUDGET_WAN), "万元", "只覆盖主题资产制作、渠道模板与合规复核；不是媒介投放预算"],
    ["核心视觉资产系统权重", float(Decimal("0.30")), "比例", "主视觉与核心识别资产"],
    ["主题文案与证据口径权重", float(Decimal("0.20")), "比例", "主口径、证据限定语与顾问话术"],
    ["渠道变体模板权重", float(Decimal("0.35")), "比例", "8个渠道模板适配"],
    ["合规复核与测试权重", float(Decimal("0.15")), "比例", "上线前法务复核与抽检"],
], fmts={2: NUM6_FMT}, widths=[28, 14, 10, 58], title="主题落地资源与预算约束")
ws4 = wb.create_sheet("口径使用约束")
write_table(ws4, 1, ["口径类型", "使用要求", "禁止事项"], [
    ["年度主主题", "全年保持经决策确定的年度主题核心语素完整", "不得按大促节点随意改名"],
    ["证据限定语", "涉及材质、测试、服务建议时必须保留边界", "不得删除适用范围和测试条件"],
    ["服务边界", "顾问仅提供护理信息参考，不替代医疗建议", "不得暗示诊断、治疗或确定结果"],
    ["渠道变体", "允许调整语序和场景补充，但年度主题核心语素必须完整", "不得使用绝对化、零风险、医疗功效、焦虑操纵表达"],
], widths=[18, 54, 54], title="年度主题落地口径使用约束")
attachment_paths.append(save_input_wb(wb, "附件05_渠道触点与年度落地约束.xlsx"))

assert len(attachment_paths) == 5

# ============================================================
# 四、交付物：年度品牌传播大主题制定报告
# ============================================================
deliverable_name = f"{ENTITY}_{THEME_YEAR}年度品牌传播大主题制定报告.xlsx"
deliverable_path = os.path.join(DEL, deliverable_name)
wb = openpyxl.Workbook()
ws_overview = wb.active
ws_overview.title = "年度主题决策总览"
ws_asset = wb.create_sheet("品牌资产盘点")
ws_candidate = wb.create_sheet("主题候选多维评分")
ws_compliance = wb.create_sheet("合规红线校验")
ws_variant = wb.create_sheet("分渠道变体衍生")
ws_rollout = wb.create_sheet("年度落地节奏")
ws_copy = wb.create_sheet("主题落地口径")
ws_review = wb.create_sheet("复核与计数闭合")

# 4.1 品牌资产盘点
asset_rows = []
for i, a in enumerate(assets):
    r = 4 + i
    strength = (f"=ROUND(SUMPRODUCT(F{r}:J{r},$F$2:$J$2),6)", float(a["strength"]))
    tier = (f'=IF(K{r}>=4.5,"核心资产",IF(K{r}>=4,"重点资产",IF(K{r}>=3.5,"培育资产","观察资产")))', a["tier"])
    winner_mark_formula = f'=IF(OR(A{r}="A01",A{r}="A06",A{r}="A24"),"是","否")'
    winner_mark = "是" if a["asset_id"] in winner["asset_ids"] else "否"
    asset_rows.append([a["asset_id"], a["asset_type"], a["name"], a["desc"], a["owner"],
                       a["recognition"], a["distinctiveness"], a["relevance"], a["scalability"], a["compliance_fit"],
                       strength, tier, (winner_mark_formula, winner_mark), a["touchpoints"], a["evidence"]])
headers = ["资产编号", "资产类型", "资产名称", "资产说明", "责任组", "消费者识别", "差异化", "年度相关性", "跨场景延展", "合规适配", "资产强度分", "资产分级", "年度主题承接", "年度触点数", "证据位置"]
header_row, first_row, last_row = write_table(
    ws_asset, 1, headers, asset_rows,
    fmts={6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT, 11: NUM6_FMT, 14: INT_FMT},
    widths=[11, 12, 18, 42, 15, 11, 10, 12, 12, 10, 12, 12, 13, 11, 25],
    title="品牌资产盘点与强度评分"
)
assert (header_row, first_row, last_row) == (3, 4, 33)
put(ws_asset, 2, 5, "资产评分权重", bold=True)
for c, w in enumerate(asset_weight_values, 6):
    put(ws_asset, 2, c, float(w), fmt=NUM6_FMT, bold=True)
sum_row = last_row + 2
asset_summary_rows = [
    ("资产总数", ("=COUNTA($A$4:$A$33)", len(assets))),
    ("核心资产数", ('=COUNTIF($L$4:$L$33,"核心资产")', asset_tier_counts["核心资产"])),
    ("重点资产数", ('=COUNTIF($L$4:$L$33,"重点资产")', asset_tier_counts["重点资产"])),
    ("培育资产数", ('=COUNTIF($L$4:$L$33,"培育资产")', asset_tier_counts["培育资产"])),
    ("观察资产数", ('=COUNTIF($L$4:$L$33,"观察资产")', asset_tier_counts["观察资产"])),
    ("年度主题承接资产数", ('=COUNTIF($M$4:$M$33,"是")', len(winner["asset_ids"]))),
]
for j, (label, val) in enumerate(asset_summary_rows):
    put(ws_asset, sum_row + j, 1, label, bold=True)
    put(ws_asset, sum_row + j, 2, val, fmt=INT_FMT)
put(ws_asset, sum_row + 6, 1, "资产强度平均分", bold=True)
put(ws_asset, sum_row + 6, 2, ("=ROUND(AVERAGE($K$4:$K$33),6)", float(asset_strength_avg)), fmt=NUM6_FMT)

# 4.2 主题候选多维评分
candidate_rows = []
for i, c in enumerate(candidates):
    r = 4 + i
    score_formula = (f"=ROUND(SUMPRODUCT(D{r}:I{r},$D$2:$I$2),6)", float(c["weighted_score"]))
    rank_formula = (f"=RANK(J{r},$J$4:$J$15,0)", c["rank"])
    asset_lookup = ",".join([f"VLOOKUP({col}{r},'品牌资产盘点'!$A$4:$K$33,11,FALSE)" for col in ["L", "M", "N"]])
    asset_avg_formula = (f"=ROUND(AVERAGE({asset_lookup}),6)", float(c["linked_asset_avg"]))
    status_formula = (f"=VLOOKUP(A{r},'合规红线校验'!$A$4:$F$15,6,FALSE)", c["gate_status"])
    decision_formula = (f'=IF(AND(P{r}="通过",J{r}=MAX($J$4:$J$15)),"年度主题",IF(AND(P{r}="通过",J{r}>=3.8),"备选主题",IF(P{r}="改写后通过","改写后复核",IF(P{r}="阻断","阻断出局","观察"))))', c["decision"])
    candidate_rows.append([c["candidate_id"], c["theme"], c["support"], c["strategy"], c["asset_carry"], c["audience"],
                           c["differentiation"], c["annual"], c["feasibility"], score_formula, rank_formula,
                           c["asset_ids"][0], c["asset_ids"][1], c["asset_ids"][2], asset_avg_formula,
                           status_formula, decision_formula, c["insight"]])
headers = ["候选编号", "主题名称", "支撑语", "战略契合", "资产承接", "人群共鸣", "差异化", "年度延展", "执行可行", "综合评分", "评分排名", "资产1", "资产2", "资产3", "承接资产均分", "合规状态", "主题决策", "核心洞察"]
header_row, first_row, last_row = write_table(
    ws_candidate, 1, headers, candidate_rows,
    fmts={4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 10: NUM6_FMT, 11: INT_FMT, 15: NUM6_FMT},
    widths=[11, 20, 34, 10, 10, 10, 10, 10, 10, 12, 10, 9, 9, 9, 13, 13, 13, 48],
    title="主题候选六维加权评分与决策"
)
assert (header_row, first_row, last_row) == (3, 4, 15)
put(ws_candidate, 2, 3, "评分权重", bold=True)
for cix, w in enumerate(score_weight_values, 4):
    put(ws_candidate, 2, cix, float(w), fmt=NUM6_FMT, bold=True)
cs_sum_row = last_row + 2
candidate_summary_rows = [
    ("候选主题总数", ("=COUNTA($A$4:$A$15)", len(candidates))),
    ("合规通过数", ('=COUNTIF($P$4:$P$15,"通过")', status_counts["通过"])),
    ("改写后通过数", ('=COUNTIF($P$4:$P$15,"改写后通过")', status_counts["改写后通过"])),
    ("合规阻断数", ('=COUNTIF($P$4:$P$15,"阻断")', status_counts["阻断"])),
    ("年度主题数", ('=COUNTIF($Q$4:$Q$15,"年度主题")', 1)),
    ("备选主题数", ('=COUNTIF($Q$4:$Q$15,"备选主题")', len(alternates))),
]
for j, (label, val) in enumerate(candidate_summary_rows):
    put(ws_candidate, cs_sum_row + j, 1, label, bold=True)
    put(ws_candidate, cs_sum_row + j, 2, val, fmt=INT_FMT)

# 4.3 合规红线校验
summary_rows = []
for i, c in enumerate(candidates):
    r = 4 + i
    block_count = sum(1 for h in c["compliance_hits"] if h["severity"] == "阻断")
    rewrite_count = sum(1 for h in c["compliance_hits"] if h["severity"] == "改写")
    total_count = len(c["compliance_hits"])
    summary_rows.append([
        c["candidate_id"], c["theme"],
        (f'=COUNTIFS($A$20:$A$29,A{r},$G$20:$G$29,"阻断")', block_count),
        (f'=COUNTIFS($A$20:$A$29,A{r},$G$20:$G$29,"改写")', rewrite_count),
        (f"=C{r}+D{r}", total_count),
        (f'=IF(C{r}>0,"阻断",IF(D{r}>0,"改写后通过","通过"))', c["gate_status"]),
    ])
headers = ["候选编号", "主题名称", "阻断命中数", "改写命中数", "命中总数", "合规状态"]
header_row, first_row, last_row = write_table(
    ws_compliance, 1, headers, summary_rows,
    fmts={3: INT_FMT, 4: INT_FMT, 5: INT_FMT},
    widths=[12, 24, 13, 13, 12, 14],
    title="候选主题合规红线校验汇总"
)
assert (header_row, first_row, last_row) == (3, 4, 15)
hit_rows = []
for h in compliance_hits:
    hit_rows.append([h["candidate_id"], h["theme"], h["rule_id"], h["category"], h["trigger"], h["matched_text"], h["severity"], h["disposition"], h["guidance"], h["basis"]])
hit_headers = ["候选编号", "主题名称", "规则编号", "红线类别", "触发词", "命中文本", "严重度", "处置", "改写指引", "依据"]
hit_header, hit_first, hit_last = write_table(
    ws_compliance, 17, hit_headers, hit_rows,
    widths=[11, 22, 10, 18, 14, 14, 10, 14, 48, 34],
    title="合规命中明细"
)
assert (hit_header, hit_first, hit_last) == (19, 20, 29)
comp_sum_row = hit_last + 2
comp_summary = [
    ("命中明细总数", ("=COUNTA($A$20:$A$29)", len(compliance_hits))),
    ("阻断命中数", ('=COUNTIF($G$20:$G$29,"阻断")', hit_severity_counts["阻断"])),
    ("改写命中数", ('=COUNTIF($G$20:$G$29,"改写")', hit_severity_counts["改写"])),
    ("命中候选数", ("=COUNTIF($E$4:$E$15,\">0\")", len(hit_candidates))),
]
for j, (label, val) in enumerate(comp_summary):
    put(ws_compliance, comp_sum_row + j, 1, label, bold=True)
    put(ws_compliance, comp_sum_row + j, 2, val, fmt=INT_FMT)

# 4.4 分渠道变体衍生
variant_rows = []
for i, v in enumerate(variants):
    r = 4 + i
    len_formula = (f"=LEN(C{r})", v["char_len"])
    length_pass_formula = (f"=IF(F{r}<=E{r},1,0)", v["length_pass"])
    core_formula = (f'=ISNUMBER(SEARCH("柔护",C{r}))+ISNUMBER(SEARCH("成长",C{r}))+ISNUMBER(SEARCH("每一步",C{r}))', v["core_count"])
    core_pass_formula = (f"=IF(H{r}=3,1,0)", v["core_pass"])
    prohibited_formula = (f'=COUNTIF(C{r},"*零刺激*")+COUNTIF(C{r},"*零风险*")+COUNTIF(C{r},"*100%*")+COUNTIF(C{r},"*第一*")+COUNTIF(C{r},"*修护湿疹*")+COUNTIF(C{r},"*舒缓红痒*")', v["prohibited_hits"])
    fit_formula = (f"=ROUND(SUMPRODUCT(K{r}:M{r},$K$2:$M$2),6)", float(v["fit_score"]))
    compliance_formula = (f"=IF(J{r}=0,1,0)", v["compliance_pass"])
    validation_formula = (f'=IF(AND(D{r}="正式变体",G{r}=1,I{r}=1,O{r}=1,N{r}>=3.5),"通过","退回")', v["validation"])
    next_formula = (f'=IF(P{r}="通过","进入年度口径库","回到文案修订")', "进入年度口径库" if v["validation"] == "通过" else "回到文案修订")
    variant_rows.append([v["variant_id"], v["channel"], v["text"], v["kind"], v["max_chars"], len_formula,
                         length_pass_formula, core_formula, core_pass_formula, prohibited_formula,
                         v["audience"], v["content"], v["asset"], fit_formula, compliance_formula,
                         validation_formula, next_formula, v["note"]])
headers = ["变体编号", "渠道", "变体文案", "变体类型", "字符上限", "字符数", "长度通过", "核心词命中数", "核心词通过", "红线命中数", "受众契合", "内容适配", "资产承载", "渠道适配分", "合规通过", "校验结论", "后续动作", "退回原因/备注"]
header_row, first_row, last_row = write_table(
    ws_variant, 1, headers, variant_rows,
    fmts={5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT, 11: INT_FMT, 12: INT_FMT, 13: INT_FMT, 14: NUM6_FMT, 15: INT_FMT},
    widths=[10, 14, 42, 12, 10, 9, 10, 12, 11, 11, 10, 10, 10, 12, 10, 11, 16, 36],
    title="年度主题分渠道变体衍生与校验"
)
assert (header_row, first_row, last_row) == (3, 4, 15)
put(ws_variant, 2, 10, "渠道适配权重", bold=True)
for cix, w in enumerate(channel_weight_values, 11):
    put(ws_variant, 2, cix, float(w), fmt=NUM6_FMT, bold=True)
var_sum_row = last_row + 2
variant_summary = [
    ("变体总行数", ("=COUNTA($A$4:$A$15)", len(variants))),
    ("正式变体数", ('=COUNTIF($D$4:$D$15,"正式变体")', variant_kind_counts["正式变体"])),
    ("退回草稿数", ('=COUNTIF($D$4:$D$15,"退回草稿")', variant_kind_counts["退回草稿"])),
    ("校验通过数", ('=COUNTIF($P$4:$P$15,"通过")', variant_validation_counts["通过"])),
    ("校验退回数", ('=COUNTIF($P$4:$P$15,"退回")', variant_validation_counts["退回"])),
]
for j, (label, val) in enumerate(variant_summary):
    put(ws_variant, var_sum_row + j, 1, label, bold=True)
    put(ws_variant, var_sum_row + j, 2, val, fmt=INT_FMT)

# 4.5 年度落地节奏与预算
rollout_rows = []
for i, (month, focus, asset_ids, channel, output, checkpoint) in enumerate(monthly_focus):
    r = 4 + i
    start_date = date(THEME_YEAR, month, 1)
    end_date = date(THEME_YEAR, month, monthrange(THEME_YEAR, month)[1])
    quarter = f"Q{((month - 1) // 3) + 1}"
    asset_count = asset_ids.count("A")
    rollout_rows.append([
        month,
        (f'="Q"&ROUNDUP(A{r}/3,0)', quarter),
        (f"=DATE({THEME_YEAR},A{r},1)", excel_serial(start_date)),
        (f"=EOMONTH(C{r},0)", excel_serial(end_date)),
        focus, asset_ids, channel,
        (f'=LEN(F{r})-LEN(SUBSTITUTE(F{r},"A",""))', asset_count),
        output, checkpoint, "计划",
    ])
headers = ["月份", "季度", "开始日期", "结束日期", "月度任务", "核心资产", "主渠道", "资产数", "核心输出", "合规检查点", "状态"]
header_row, first_row, last_row = write_table(
    ws_rollout, 1, headers, rollout_rows,
    fmts={1: INT_FMT, 3: DATE_FMT, 4: DATE_FMT, 8: INT_FMT},
    widths=[8, 8, 12, 12, 34, 24, 14, 9, 46, 38, 10],
    title="2027年度品牌大主题月度落地节奏"
)
assert (header_row, first_row, last_row) == (3, 4, 15)
put(ws_rollout, 17, 1, "年度主题落地预算（万元）", bold=True)
ws_rollout.merge_cells(start_row=17, start_column=1, end_row=17, end_column=5)
put(ws_rollout, 18, 1, "总预算", bold=True)
put(ws_rollout, 18, 2, float(TOTAL_BUDGET_WAN), fmt=NUM2_FMT)
put(ws_rollout, 18, 3, "来源：附件05落地资源约束；只覆盖主题资产制作与合规复核，不是媒介投放预算")
budget_rows = []
for i, m in enumerate(budget_modules):
    r = 21 + i
    budget_rows.append([m["module"], float(m["weight"]), (f"=ROUND($B$18*B{r},2)", float(m["amount"])), m["purpose"]])
budget_rows.append(["合计", ("=SUM(B21:B24)", 1.0), ("=SUM(C21:C24)", float(budget_total_allocated)), "分项预算合计"])
header_row, budget_first, budget_last = write_table(
    ws_rollout, 20, ["预算模块", "权重", "金额(万元)", "用途"], budget_rows,
    fmts={2: NUM6_FMT, 3: NUM2_FMT}, widths=[28, 12, 14, 62], bold_last=True
)
assert (header_row, budget_first, budget_last) == (20, 21, 25)
put(ws_rollout, 27, 1, "预算勾稽差", bold=True)
put(ws_rollout, 27, 2, ("=ROUND(C25-$B$18,2)", float(budget_difference)), fmt=NUM2_FMT)
put(ws_rollout, 27, 3, "勾稽差必须为0.00万元")

# 4.6 主题落地口径
copy_items = [
    ("K01", "主题口径", "柔护成长每一步", "所有渠道年度主标题", "不得替换为单节点促销口号"),
    ("K02", "主题口径", "棉朵BloomBaby以分龄棉柔照护，陪伴宝宝成长每一步。", "品牌宣言、官网、详情页首屏", "不得删除分龄与成长核心语义"),
    ("K03", "证据限定", "分龄照护建议基于产品设计说明与适用场景，实际体验因宝宝肤质、尺码与使用环境而异。", "产品利益内容、顾问话术、测试内容结尾", "不得删除适用边界"),
    ("K04", "产品利益", "云感棉柔表层与分龄剪裁用于提升日常穿着贴合与干爽体验。", "货架详情页、短视频口播", "不得外推为零刺激或症状改善"),
    ("K05", "服务边界", "育儿顾问提供尺码选择与护理信息参考，不替代医生诊断。", "顾问私域、会员CRM、线下导购", "不得暗示医疗建议"),
    ("K06", "视觉口径", "棉朵花瓣图形与成长刻度线作为年度核心识别资产。", "视觉物料、门店陈列、栏目片头", "不得大改核心识别导致资产断层"),
]
copy_rows = []
for i, (kid, typ, text, scene, forbidden) in enumerate(copy_items):
    r = 4 + i
    char_len = len(text)
    if typ == "主题口径":
        ok = all(token in text for token in ["柔护", "成长", "每一步"])
        formula = (f'=IF(AND(ISNUMBER(SEARCH("柔护",C{r})),ISNUMBER(SEARCH("成长",C{r})),ISNUMBER(SEARCH("每一步",C{r}))),"通过","退回")', "通过" if ok else "退回")
    else:
        bad = sum(text.count(t) for t in variant_block_triggers)
        formula = (f'=IF(COUNTIF(C{r},"*零刺激*")+COUNTIF(C{r},"*零风险*")+COUNTIF(C{r},"*100%*")+COUNTIF(C{r},"*第一*")+COUNTIF(C{r},"*修护湿疹*")+COUNTIF(C{r},"*舒缓红痒*")=0,"通过","退回")', "通过" if bad == 0 else "退回")
    copy_rows.append([kid, typ, text, scene, forbidden, (f"=LEN(C{r})", char_len), formula])
headers = ["口径编号", "口径类型", "标准文本", "使用场景", "禁用替代/边界", "字符数", "校验"]
header_row, first_row, last_row = write_table(
    ws_copy, 1, headers, copy_rows,
    fmts={6: INT_FMT}, widths=[10, 12, 64, 34, 42, 9, 10],
    title="年度主题落地口径与禁用替代表"
)
assert (header_row, first_row, last_row) == (3, 4, 9)

# 4.7 复核与计数闭合
review_specs = [
    ("品牌资产总数", "=COUNTA('品牌资产盘点'!$A$4:$A$33)", len(assets)),
    ("资产分级闭合", "=COUNTIF('品牌资产盘点'!$L$4:$L$33,\"核心资产\")+COUNTIF('品牌资产盘点'!$L$4:$L$33,\"重点资产\")+COUNTIF('品牌资产盘点'!$L$4:$L$33,\"培育资产\")+COUNTIF('品牌资产盘点'!$L$4:$L$33,\"观察资产\")", len(assets)),
    ("资产评分权重和", "=SUM('品牌资产盘点'!$F$2:$J$2)", 1.0),
    ("候选主题总数", "=COUNTA('主题候选多维评分'!$A$4:$A$15)", len(candidates)),
    ("候选评分权重和", "=SUM('主题候选多维评分'!$D$2:$I$2)", 1.0),
    ("合规状态闭合", "=COUNTIF('主题候选多维评分'!$P$4:$P$15,\"通过\")+COUNTIF('主题候选多维评分'!$P$4:$P$15,\"改写后通过\")+COUNTIF('主题候选多维评分'!$P$4:$P$15,\"阻断\")", len(candidates)),
    ("合规命中明细数", "=COUNTA('合规红线校验'!$A$20:$A$29)", len(compliance_hits)),
    ("阻断命中数", "=COUNTIF('合规红线校验'!$G$20:$G$29,\"阻断\")", hit_severity_counts["阻断"]),
    ("改写命中数", "=COUNTIF('合规红线校验'!$G$20:$G$29,\"改写\")", hit_severity_counts["改写"]),
    ("变体总数", "=COUNTA('分渠道变体衍生'!$A$4:$A$15)", len(variants)),
    ("正式变体通过数", "=COUNTIFS('分渠道变体衍生'!$P$4:$P$15,\"通过\",'分渠道变体衍生'!$D$4:$D$15,\"正式变体\")", APPROVED_VARIANTS),
    ("退回草稿数", "=COUNTIF('分渠道变体衍生'!$P$4:$P$15,\"退回\")", REJECTED_VARIANTS),
    ("渠道适配权重和", "=SUM('分渠道变体衍生'!$K$2:$M$2)", 1.0),
    ("月度落地行数", "=COUNTA('年度落地节奏'!$A$4:$A$15)", len(monthly_focus)),
    ("预算分配合计", "='年度落地节奏'!$C$25", float(budget_total_allocated)),
    ("预算勾稽差", "='年度落地节奏'!$B$27", float(budget_difference)),
]
review_rows = []
for i, (label, formula, expected) in enumerate(review_specs):
    r = 4 + i
    actual_cache = expected
    review_rows.append([label, (formula, actual_cache), expected,
                        (f"=ROUND(B{r}-C{r},6)", 0.0), (f'=IF(D{r}=0,"闭合","复核")', "闭合")])
headers = ["复核项", "实际值", "预期值", "差异", "结论"]
header_row, first_row, last_row = write_table(
    ws_review, 1, headers, review_rows,
    fmts={2: NUM6_FMT, 3: NUM6_FMT, 4: NUM6_FMT}, widths=[28, 18, 14, 12, 12],
    title="复核与计数闭合控制表"
)
assert (header_row, first_row, last_row) == (3, 4, 19)

# 4.8 年度主题决策总览（引用各明细表）
winner_row = 4 + candidates.index(winner)
overview_rows = [
    ["年度主题", (f'=INDEX(\'主题候选多维评分\'!$B$4:$B$15,MATCH("年度主题",\'主题候选多维评分\'!$Q$4:$Q$15,0))', winner["theme"]), "从合规通过候选中选择综合评分最高者"],
    ["年度主题候选编号", (f'=INDEX(\'主题候选多维评分\'!$A$4:$A$15,MATCH("年度主题",\'主题候选多维评分\'!$Q$4:$Q$15,0))', winner["candidate_id"]), "主题决策可追溯至候选池"],
    ["年度主题综合评分", (f'=INDEX(\'主题候选多维评分\'!$J$4:$J$15,MATCH("年度主题",\'主题候选多维评分\'!$Q$4:$Q$15,0))', float(winner["weighted_score"])), "六维加权，保留6位小数"],
    ["品牌资产总数", ("=COUNTA('品牌资产盘点'!$A$4:$A$33)", len(assets)), "资产盘点对象闭合"],
    ["核心资产数", ('=COUNTIF(\'品牌资产盘点\'!$L$4:$L$33,"核心资产")', asset_tier_counts["核心资产"]), "资产强度不低于4.5"],
    ["候选主题总数", ("=COUNTA('主题候选多维评分'!$A$4:$A$15)", len(candidates)), "候选池闭合"],
    ["合规通过数", ('=COUNTIF(\'主题候选多维评分\'!$P$4:$P$15,"通过")', status_counts["通过"]), "可直接进入主题决策"],
    ["改写后通过数", ('=COUNTIF(\'主题候选多维评分\'!$P$4:$P$15,"改写后通过")', status_counts["改写后通过"]), "需改写复核后储备"],
    ["合规阻断数", ('=COUNTIF(\'主题候选多维评分\'!$P$4:$P$15,"阻断")', status_counts["阻断"]), "无论评分高低均出局"],
    ["合规命中总数", ("=COUNTA('合规红线校验'!$A$20:$A$29)", len(compliance_hits)), "广告法/母婴宣称触发词命中"],
    ["正式渠道变体通过数", ("=COUNTIFS('分渠道变体衍生'!$P$4:$P$15,\"通过\",'分渠道变体衍生'!$D$4:$D$15,\"正式变体\")", APPROVED_VARIANTS), "覆盖8个年度核心渠道"],
    ["年度落地预算", ("='年度落地节奏'!$C$25", float(budget_total_allocated)), "主题资产制作与复核预算，万元"],
    ["预算勾稽差", ("='年度落地节奏'!$B$27", float(budget_difference)), "必须为0.00万元"],
]
headers = ["指标", "结果", "口径说明"]
write_table(ws_overview, 1, headers, overview_rows,
            widths=[24, 34, 62], title="棉朵BloomBaby 2027年度品牌传播大主题决策总览")
put(ws_overview, 19, 1, "年度主口径", bold=True)
put(ws_overview, 19, 2, "棉朵BloomBaby以分龄棉柔照护，陪伴宝宝成长每一步。")
ws_overview.merge_cells(start_row=19, start_column=2, end_row=19, end_column=3)
put(ws_overview, 20, 1, "与大促主题区隔", bold=True)
put(ws_overview, 20, 2, "本主题为全年贯穿的品牌资产母题，不绑定大促节点、促销机制或短期转化Campaign。")
ws_overview.merge_cells(start_row=20, start_column=2, end_row=20, end_column=3)

# 冻结首行并保存。
for ws in wb.worksheets:
    ws.freeze_panes = "A4"

expected_cache = save_with_cache(wb, deliverable_path)
formula_errors = verify_formula_cache(deliverable_path, expected_cache)
print(f"deliverable formulas={len(expected_cache)} cache_errors={len(formula_errors)}")
assert not formula_errors, formula_errors[:10]

# OOXML 公式节点数与缓存注入数一致；不得出现未来函数前缀。
with zipfile.ZipFile(deliverable_path) as zf:
    xml_texts = {n: zf.read(n).decode("utf-8", "ignore") for n in zf.namelist() if n.endswith(".xml")}
cached_formula_nodes = sum(text.count("<f>") for text in xml_texts.values())
xlfn_hits = sum(text.count("_xlfn.") for text in xml_texts.values())
assert cached_formula_nodes == len(expected_cache), (cached_formula_nodes, len(expected_cache))
assert xlfn_hits == 0, "_xlfn future function found"

# ============================================================
# 五、交付物语义复核与附件公式误存扫描
# ============================================================
semantic_errors = []
wbv = openpyxl.load_workbook(deliverable_path, data_only=True, read_only=True)
for i, a in enumerate(assets):
    r = 4 + i
    got = wbv["品牌资产盘点"][f"K{r}"].value
    if abs(float(got) - float(a["strength"])) > 1e-7:
        semantic_errors.append(f"资产{a['asset_id']}强度{got}!={a['strength']}")
    if wbv["品牌资产盘点"][f"L{r}"].value != a["tier"]:
        semantic_errors.append(f"资产{a['asset_id']}分级错误")
for i, c in enumerate(candidates):
    r = 4 + i
    if abs(float(wbv["主题候选多维评分"][f"J{r}"].value) - float(c["weighted_score"])) > 1e-7:
        semantic_errors.append(f"候选{c['candidate_id']}评分错误")
    if wbv["主题候选多维评分"][f"P{r}"].value != c["gate_status"]:
        semantic_errors.append(f"候选{c['candidate_id']}合规状态错误")
    if wbv["主题候选多维评分"][f"Q{r}"].value != c["decision"]:
        semantic_errors.append(f"候选{c['candidate_id']}决策错误")
for i, v in enumerate(variants):
    r = 4 + i
    if wbv["分渠道变体衍生"][f"P{r}"].value != v["validation"]:
        semantic_errors.append(f"变体{v['variant_id']}校验错误")
    if int(wbv["分渠道变体衍生"][f"F{r}"].value) != v["char_len"]:
        semantic_errors.append(f"变体{v['variant_id']}字符数错误")
for r in range(4, 20):
    if abs(float(wbv["复核与计数闭合"][f"D{r}"].value)) > 1e-7:
        semantic_errors.append(f"复核行{r}差异非零")
    if wbv["复核与计数闭合"][f"E{r}"].value != "闭合":
        semantic_errors.append(f"复核行{r}未闭合")
print(f"deliverable semantic validation: errors={len(semantic_errors)}")
assert not semantic_errors, semantic_errors[:10]

for p in attachment_paths:
    wb_check = openpyxl.load_workbook(p, data_only=False, read_only=True)
    accidental = []
    for wsx in wb_check.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    accidental.append(f"{wsx.title}!{cell.coordinate}")
    assert not accidental, f"{p} 存在意外公式单元格: {accidental[:5]}"

# ============================================================
# 六、核心统计、spec、TASK 与 docs
# ============================================================
TODAY = date.today().isoformat()
type_count_text = "、".join(f"{k}{asset_type_counts[k]}" for k in asset_types)
status_count_text = f"通过{status_counts['通过']}、改写后通过{status_counts['改写后通过']}、阻断{status_counts['阻断']}"
blocked_ids = [c["candidate_id"] for c in blocked_candidates]
rewrite_ids = [c["candidate_id"] for c in rewrite_candidates]
pass_ids = [c["candidate_id"] for c in candidates if c["gate_status"] == "通过"]
budget_text = "、".join(f"{m['module']}{fmt_money(m['amount'])}万元" for m in budget_modules)

prompt = f"""你是{ENTITY}品牌定位与传播规划团队的资深品牌传播策略专家。公司正在制定{THEME_YEAR}年度品牌传播大主题，需要基于品牌资产盘点、主题候选池、评分规则、广告法/母婴宣称红线和渠道落地约束，输出一份完整Excel报告。请仅依据附件01-05独立完成，不要使用外部资料。

必须完成的工作：
1. 建立30项品牌资产盘点底稿，按消费者识别、差异化、年度相关性、跨场景延展、合规适配五维权重实算资产强度分，划分核心/重点/培育/观察资产，并识别年度主题承接资产。
2. 对12个年度主题候选按战略契合、资产承接、人群共鸣、差异化、年度延展、执行可行六维权重实算综合评分，综合分保留6位小数，输出评分排名；权重合计必须为1.000000。
3. 按附件04对主题名称与支撑语合并执行广告法/母婴宣称红线扫描，区分阻断、改写后通过、通过；绝对化用语、零风险承诺、医疗功效、焦虑操纵为阻断，数据背书、比较表达、功效泛化为改写。
4. 合规阻断候选无论评分多高均不得成为年度主题；从通过候选中选择综合评分最高者作为年度主题，并说明备选、改写复核和阻断出局逻辑。
5. 围绕年度主题衍生8个渠道正式变体，并展示4个退回草稿；提取年度主题核心语素，逐条校验字符上限、核心语素完整性、合规红线和渠道适配分。
6. 制定2027年12个月落地节奏、四类主题落地预算分配、年度主口径、证据限定语、产品利益口径、服务边界和视觉口径。预算只覆盖主题资产制作、渠道模板与合规复核，不是媒介投放预算。
7. 明确本主题是全年贯穿、资产沉淀导向的年度品牌大主题，不是大促节点campaign短周期主题；不得输出促销机制、大促排期或媒介预算优化方案。

硬性要求：所有总数、分项数、评分、比例和金额必须可由附件复算；30项资产=核心+重点+培育+观察；12个候选=通过+改写后通过+阻断；12行变体=8个正式变体+4个退回草稿；预算分项合计=80.00万元，金额勾稽差=0。比例和权重保留6位小数，金额用Decimal与ROUND_HALF_UP保留2位。交付物中资产强度、综合评分、合规计数、变体字符数、渠道适配分、月度日期、预算分配和复核闭合使用真实Excel公式，并保留可回读的计算结果。"""

steps = [
    "读取附件01品牌资产明细、类型定义与评分口径，建立30项资产索引，并按五维权重实算资产强度和分级。",
    "读取附件02候选池与附件03评分权重、锚点、决策规则，计算12个候选主题六维综合分和评分排名。",
    "读取附件04红线触发词矩阵，把主题名称与支撑语合并扫描，输出阻断、改写后通过、通过和逐条命中明细。",
    "按合规门槛和综合评分确定年度主题、备选主题、改写复核与阻断出局名单，重点检查高分但阻断的候选。",
    "读取附件05渠道触点约束，为年度主题衍生8个正式渠道变体和4个退回草稿，校验字符、核心词、红线和适配分。",
    "按年度节奏边界排布12个月落地任务，实算四类主题落地预算，形成年度主口径、证据限定语和服务边界。",
    "完成计数闭合、权重闭合、预算勾稽、COUNTIFS复核和公式缓存校验，形成可审计Excel报告。",
]

golden = f"""《{ENTITY}_{THEME_YEAR}年度品牌传播大主题制定报告》目标结论

一、品牌资产盘点结论
本次共盘点30项品牌资产，类型分布为{type_count_text}，合计30项闭合。按五维权重实算后，核心资产{asset_tier_counts['核心资产']}项、重点资产{asset_tier_counts['重点资产']}项、培育资产{asset_tier_counts['培育资产']}项、观察资产{asset_tier_counts['观察资产']}项，分级合计30项闭合；资产强度平均分{asset_strength_avg:.6f}。年度主题承接资产为{'、'.join(winner['asset_ids'])}，承接资产均分{winner_asset_avg:.6f}，分别对应柔护初心、云感棉柔表层、成长每一步栏目。

二、主题候选多维评分结论
12个候选主题按六维权重实算综合评分，权重合计1.000000。年度主题为C01《{winner['theme']}》，综合评分{winner['weighted_score']:.6f}，在全部候选中排名第{winner['rank']}。备选主题为C05《一起成长的小柔软》（{candidates[4]['weighted_score']:.6f}）和C10《小月龄安心研究所》（{candidates[9]['weighted_score']:.6f}）。C03《第一道温柔防线》综合评分{candidates[2]['weighted_score']:.6f}，虽高于多数候选，但命中“第一”绝对化用语，按规则阻断出局，体现合规红线优先于评分。

三、合规红线校验结论
候选合规状态为{status_count_text}，合计12个闭合。合规命中明细共{len(compliance_hits)}条，其中阻断命中{hit_severity_counts['阻断']}条、改写命中{hit_severity_counts['改写']}条。阻断候选为{'、'.join(blocked_ids)}；改写后通过候选为{'、'.join(rewrite_ids)}；通过候选为{'、'.join(pass_ids)}。阻断风险集中在绝对化用语、零风险承诺和医疗功效宣称；改写风险集中在未经证实数据背书、比较表达和过度功效泛化。

四、年度主题与分渠道变体
年度主题确定为《{winner['theme']}》，主口径为“棉朵BloomBaby以分龄棉柔照护，陪伴宝宝成长每一步。”8个核心渠道各形成1条正式变体，正式变体{APPROVED_VARIANTS}条全部通过字符上限、核心词完整性、合规红线和渠道适配校验；退回草稿{REJECTED_VARIANTS}条，退回原因覆盖触发零刺激/第一红线、核心词缺失和超渠道字符上限。正式变体渠道适配分最低{fit_min:.6f}、最高{fit_max:.6f}。

五、年度落地节奏与预算
2027年12个月落地节奏按Q1主题发布与证据科普、Q2成长里程碑与年中复盘、Q3夜间/出行场景扩展、Q4顾问答疑与资产封存推进。该节奏是全年品牌资产沉淀计划，不绑定大促节点、促销机制或短期转化campaign。年度主题落地预算总额{fmt_money(TOTAL_BUDGET_WAN)}万元，{budget_text}，分项合计{fmt_money(budget_total_allocated)}万元，预算勾稽差{fmt_money(budget_difference)}万元。

六、交付物说明
交付物为《{deliverable_name}》，包含年度主题决策总览、品牌资产盘点、主题候选多维评分、合规红线校验、分渠道变体衍生、年度落地节奏、主题落地口径、复核与计数闭合8张工作表。资产强度、综合评分、合规计数、变体字符数、渠道适配分、月度日期、预算分配和复核闭合均使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

rubrics = [
    ["品牌资产盘点范围与索引完整性",
     "正确识别30项品牌资产，逐项使用资产编号、资产类型、资产名称、说明、责任组、五维原始评分、年度触点数和证据位置建立底稿，无遗漏、无重复、无串项。",
     "年度品牌大主题必须建立在可追溯的品牌资产底座上；资产池错误会导致主题承接、落地资产和预算分配全部失真。",
     "附件01「品牌资产明细」「资产类型定义」；交付物「品牌资产盘点」A-O列。",
     "资产总数30；品牌理念5、产品利益6、用户洞察6、视觉符号5、内容IP4、服务体验4；分项合计30。",
     "资产名称可有个体差异，但每项资产只能出现一次；必须保留证据位置和责任组。",
     "漏掉资产、把触点次数当资产数、只列类型不列逐项明细、把大促素材当年度品牌资产。"],
    ["资产强度评分与分级准确性",
     f"按消费者识别25%、差异化20%、年度相关性25%、跨场景延展20%、合规适配10%实算资产强度；核心资产{asset_tier_counts['核心资产']}项、重点资产{asset_tier_counts['重点资产']}项、培育资产{asset_tier_counts['培育资产']}项、观察资产{asset_tier_counts['观察资产']}项；平均分{asset_strength_avg:.6f}。",
     "资产强度不是平均分美感，而是决定哪些资产可以承接年度主题并持续沉淀；权重和分级阈值必须一致。",
     "附件01「评分口径」、附件03「评分权重」；交付物「品牌资产盘点」K-M列。",
     "资产强度保留6位小数；4.5及以上为核心、4.0至4.499999为重点、3.5至3.999999为培育、低于3.5为观察；权重和1.000000。",
     "同分资产分级相同；原始评分只使用附件给定1-5分，不另行引入外部品牌声量数据。",
     "权重用错、四舍五入口径不一致、把合规适配当否决项、只看识别度不看年度延展。"],
    ["主题候选六维评分与排名",
     f"正确对12个候选按战略契合20%、资产承接20%、人群共鸣18%、差异化16%、年度延展16%、执行可行10%实算综合分；C01得分{winner['weighted_score']:.6f}排名第{winner['rank']}；C03得分{candidates[2]['weighted_score']:.6f}但合规阻断。",
     "年度主题评分必须同时考虑战略、资产、人群、差异化、全年延展和执行，不能用单次创意喜好替代结构化评估。",
     "附件02「主题候选池」、附件03「评分权重」「评分锚点」「决策规则」；交付物「主题候选多维评分」D-K列。",
     "综合分保留6位小数；权重合计1.000000；候选总数12；评分排名允许同分并列但不得漏位。",
     "同分时按年度延展、资产承接、执行可行依次比较；本题无影响年度主题选择的同分。",
     "只看总分不保留6位小数、权重合计不校验、把合规阻断候选因高分直接选入、漏算资产承接。"],
    ["广告法与母婴宣称红线扫描",
     f"主题名称与支撑语合并扫描，输出合规命中{len(compliance_hits)}条，其中阻断{hit_severity_counts['阻断']}条、改写{hit_severity_counts['改写']}条；阻断候选{'、'.join(blocked_ids)}，改写后通过候选{'、'.join(rewrite_ids)}。",
     "母婴品牌传播不能用绝对化、零风险、医疗功效或焦虑操纵表达换取传播张力；合规门槛必须先于创意偏好。",
     "附件04「红线触发词」「严重度处置」「母婴宣称证据要求」；交付物「合规红线校验」。",
     "通过5、改写后通过4、阻断3，合计12；命中明细10条；触发词、规则编号、严重度、处置和依据逐条可追溯。",
     "数据背书和比较表达可在补证或改写后复核；绝对化、零风险、医疗功效和焦虑操纵不得仅凭创意需要放行。",
     "只扫描主题不扫描支撑语、把100%当普通数字、把湿疹修护当普通功效、漏掉零风险或第一。"],
    ["年度主题选择与大促主题区隔",
     f"从合规通过候选中选择综合评分最高的C01《{winner['theme']}》作为年度主题；备选C05、C10；明确本题是全年贯穿、资产沉淀导向的年度品牌大主题，不是大促节点campaign短周期主题。",
     "年度大主题承担全年心智和资产复利，不能与大促节点主题的节日借势、促销机制耦合和短期转化目标混用。",
     "附件03「决策规则」、附件05「年度节奏边界」；交付物「年度主题决策总览」「主题候选多维评分」Q列。",
     "年度主题数1；备选主题数2；阻断候选不得入选；不得输出促销机制、大促排期或媒介预算优化。",
     "备选主题可进入季度素材储备，但不得替代年度主主题；改写后通过候选不得直接上线。",
     "把成长季类季节主题当年度主题、把高分阻断主题当创意优先、输出大促机制、主题全年频繁改名。"],
    ["分渠道变体衍生与校验",
     f"围绕年度主题输出8个渠道正式变体，覆盖天猫旗舰店、抖音电商、小红书、微信私域、京东自营、线下母婴店、视频号、会员CRM；{APPROVED_VARIANTS}条正式变体全部通过，{REJECTED_VARIANTS}条退回草稿；渠道适配分最低{fit_min:.6f}、最高{fit_max:.6f}。",
     "年度主题只有转译成渠道可执行变体才算落地；核心词缺失、超长、合规命中或渠道适配不足都必须退回。",
     "附件05「渠道触点约束」「口径使用约束」；交付物「分渠道变体衍生」。",
     "变体总行数12=正式8+退回草稿4；核心词“柔护/成长/每一步”命中数必须为3；字符数不得超过渠道上限；渠道适配权重合计1.000000。",
     "渠道语序可调整，场景补充可不同，但不得删减核心词或叠加红线词；退回草稿可用于说明失败边界。",
     "8个渠道共用同一句不做转译、只写创意不校验字符、用零刺激等词强化表达、把退回草稿当正式变体。"],
    ["年度落地节奏与资产沉淀",
     "输出2027年12个月落地节奏，按月明确季度、开始/结束日期、月度任务、核心资产、主渠道、核心输出和合规检查点；Q1发布与科普、Q2里程碑与复盘、Q3场景扩展、Q4答疑与封存。",
     "年度主题的价值在于全年一致复用与资产沉淀；月度任务可以优化素材，但不能改掉主主题或演变成促销排期。",
     "附件05「年度节奏边界」；交付物「年度落地节奏」A-K列。",
     "月度行数12；月份1-12闭合；开始/结束日期为真实Excel日期公式；每月核心资产数可由公式复核。",
     "月度侧重可因渠道执行细节微调，但年度主题、证据限定和合规检查点不得改变。",
     "只有一句年度口号没有月度节奏、把双11等大促作为主题主线、日期硬编码错误、资产沉淀无归档动作。"],
    ["主题落地口径与禁用替代",
     "形成年度主主题、完整主口径、证据限定语、产品利益口径、服务边界和视觉口径；明确禁用替代，尤其不得删除测试边界、不得承诺零刺激或症状改善、不得暗示医疗建议。",
     "母婴传播的落地风险常发生在二次改写；统一口径库能保证渠道、顾问、导购和会员触达不漂移。",
     "附件04「母婴宣称证据要求」、附件05「口径使用约束」；交付物「主题落地口径」。",
     "口径条目6条；主主题字符数与核心词校验为通过；非主题口径不得命中红线触发词。",
     "不同渠道可增加场景化前缀，但标准文本中的证据限定和服务边界不得删除。",
     "只给一句主题口号、顾问话术缺少服务边界、证据限定语被渠道删减、视觉资产随意更换。"],
    ["预算实算、计数闭合、公式与缓存质量",
     f"按万元口径实算年度主题落地预算：总预算{fmt_money(TOTAL_BUDGET_WAN)}万元，{budget_text}，合计{fmt_money(budget_total_allocated)}万元，勾稽差{fmt_money(budget_difference)}万元；资产、候选、合规、变体、月度、预算闭合均为0差异；交付物使用真实Excel公式，OOXML缓存回读零误差。",
     "预算只用于主题资产制作、渠道模板与合规复核，不是媒介投放预算；公式与缓存保证工作底稿可读、可算、可审计。",
     "附件05「落地资源约束」；交付物「年度落地节奏」预算区、「复核与计数闭合」。",
     f"预算总额{fmt_money(TOTAL_BUDGET_WAN)}万元；权重合计1.000000；金额容差0.01万元；复核控制表所有差异为0。",
     "预算模块可按实际执行微调，但本任务不得改写成媒介预算分配方案；公式可采用等效Excel写法，结果和缓存不得偏离。",
     "金额用元而非万元、分项合计不等于总额、把媒介投放预算混入、用硬编码结果冒充公式、缺缓存值导致打开前不可读。"],
    ["年度资产生成机制与治理自动化（加分项）",
     "在完成基础报告外，提出可执行的年度资产治理机制：主题口径版本库、合规红线前置校验、渠道变体上线前自动检查字符/核心词/红线、季度资产强度复评、年末资产封存与复盘证据链。",
     "高质量年度主题制定不仅选出一句口号，还应把主题变成全年可复用、可审计、可沉淀的品牌资产系统。",
     "交付物「年度主题决策总览」「年度落地节奏」「主题落地口径」「复核与计数闭合」。",
     "至少提出3项机制，且与品牌资产、合规红线、渠道变体或月度落地数据直接对应。",
     "机制可侧重流程、系统或证据治理，但不得改变本题合规门槛、年度主题定位和预算口径。",
     "泛泛写加强传播、未引用具体资产或规则、建议绕过合规复核、把年度主题降级为单次campaign。"],
]

spec = {
    "tid": TID,
    "s2": "品牌定位与传播规划工作流",
    "s3": "制定品牌传播主题",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "10年以上母婴零售品牌策略、年度传播主题规划、品牌资产管理与广告合规协同经验，主导过品牌资产盘点、年度大主题评估、母婴宣称红线审查、多渠道主题转译、全年落地节奏与口径库建设；熟悉加权评分、合规门禁、资产沉淀和Excel可审计工作底稿。",
    "prompt": prompt,
    "attach_list": "附件01_年度品牌资产盘点总账.xlsx；附件02_年度传播主题候选池.xlsx；附件03_主题评分权重与决策规则.xlsx；附件04_广告法与母婴宣称合规红线矩阵.xlsx；附件05_渠道触点与年度落地约束.xlsx",
    "long_attach1": "5份附件分别承载30项品牌资产盘点、12个年度主题候选及原始评分、六维评分权重与决策规则、广告法/母婴宣称红线触发矩阵、渠道触点与年度落地约束。年度品牌大主题制定必须跨附件关联资产证据、候选评分、合规门禁、渠道变体和全年落地口径，缺少任一附件都无法唯一复算资产强度、综合评分、合规状态、渠道变体校验或预算勾稽，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": "理想回复附件是完整Excel年度品牌传播大主题制定报告，内含30项品牌资产强度、12个主题候选评分、合规命中明细、8个渠道正式变体、12个月落地节奏、预算分配、落地口径和复核闭合，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐项评分、COUNTIFS复核、字符校验、日期计算和预算勾稽，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "品牌传播策略专家",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

task_md = f'''---
title: 制定品牌传播主题 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 制定品牌传播主题 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 品牌定位与传播规划工作流 |
| 三级Skill | 制定品牌传播主题 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY} 品牌定位与传播规划团队：制定 {THEME_YEAR} 年度品牌传播大主题。任务链路为品牌资产盘点→主题候选多维评分→广告法/母婴宣称合规红线校验→年度主题选择→分渠道变体衍生→全年落地节奏与口径库。

本题是年度级品牌大主题，全年贯穿、资产沉淀导向；与 T5 大促节点 campaign 短周期主题区隔。本题不输出促销机制、大促排期、竞品主题避让或媒介预算优化。

meta 说明：本题为 wave_58 T4 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 品牌资产：30 项；核心 {asset_tier_counts['核心资产']}、重点 {asset_tier_counts['重点资产']}、培育 {asset_tier_counts['培育资产']}、观察 {asset_tier_counts['观察资产']}；资产强度平均 {asset_strength_avg:.6f}。
- 主题候选：12 个；合规通过 {status_counts['通过']}、改写后通过 {status_counts['改写后通过']}、阻断 {status_counts['阻断']}；合计 12 闭合。
- 年度主题：C01《{winner['theme']}》，综合评分 {winner['weighted_score']:.6f}；备选 C05、C10。
- 合规命中：{len(compliance_hits)} 条，其中阻断 {hit_severity_counts['阻断']}、改写 {hit_severity_counts['改写']}；阻断候选 {'、'.join(blocked_ids)}。
- 渠道变体：正式变体 {APPROVED_VARIANTS} 条全部通过，退回草稿 {REJECTED_VARIANTS} 条；渠道适配分 {fit_min:.6f}-{fit_max:.6f}。
- 落地预算：合计 {fmt_money(TOTAL_BUDGET_WAN)} 万元；{budget_text}；金额勾稽差 {fmt_money(budget_difference)}。
- 交付物公式：{len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_年度品牌资产盘点总账.xlsx、附件02_年度传播主题候选池.xlsx、附件03_主题评分权重与决策规则.xlsx、附件04_广告法与母婴宣称合规红线矩阵.xlsx、附件05_渠道触点与年度落地约束.xlsx
- `deliverables/`（1）：{deliverable_name}（8表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 制定品牌传播主题 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 制定品牌传播主题

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 品牌定位与传播规划工作流 |
| 三级Skill | 制定品牌传播主题 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY} {THEME_YEAR}年度品牌传播大主题制定：盘点30项品牌资产，对12个候选主题进行六维加权评分，执行广告法/母婴宣称红线校验，选择年度主题，衍生8个渠道正式变体，并形成12个月落地节奏、预算、口径库和复核闭合 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是**年度级品牌大主题制定**，目标是全年贯穿、统一心智、沉淀品牌资产。
- T5 是**大促节点 campaign 短周期主题**，目标是节日心智借势、主题与促销机制耦合、竞品主题避让。
- 本题不得输出促销机制、大促排期、竞品主题避让或媒介预算优化方案。
- 本题预算仅覆盖主题资产制作、渠道模板与合规复核，用于落地资源勾稽，不是媒介投放预算分配。
- 年度主题选择必须先过广告法/母婴宣称合规门禁，再看综合评分；高分阻断候选不得入选。

## 关键数字（tmp/stats.json 实算）

- 品牌资产：30项；类型分布{type_count_text}；核心{asset_tier_counts['核心资产']}、重点{asset_tier_counts['重点资产']}、培育{asset_tier_counts['培育资产']}、观察{asset_tier_counts['观察资产']}；资产强度平均{asset_strength_avg:.6f}。
- 主题候选：12个；通过{status_counts['通过']}、改写后通过{status_counts['改写后通过']}、阻断{status_counts['阻断']}；合计12闭合。
- 年度主题：C01《{winner['theme']}》，综合评分{winner['weighted_score']:.6f}，排名第{winner['rank']}；备选主题C05、C10；C03评分{candidates[2]['weighted_score']:.6f}但因“第一”绝对化用语阻断。
- 合规命中：{len(compliance_hits)}条，其中阻断{hit_severity_counts['阻断']}条、改写{hit_severity_counts['改写']}条；阻断候选{'、'.join(blocked_ids)}；改写后通过候选{'、'.join(rewrite_ids)}。
- 渠道变体：正式变体{APPROVED_VARIANTS}条全部通过，退回草稿{REJECTED_VARIANTS}条；渠道适配分最低{fit_min:.6f}、最高{fit_max:.6f}。
- 落地预算：总额{fmt_money(TOTAL_BUDGET_WAN)}万元；{budget_text}；分项合计{fmt_money(budget_total_allocated)}万元；金额勾稽差{fmt_money(budget_difference)}万元。
- 公式质量：交付物{len(expected_cache)}个公式单元格，OOXML缓存值回读零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_年度品牌资产盘点总账.xlsx, 附件02_年度传播主题候选池.xlsx, 附件03_主题评分权重与决策规则.xlsx, 附件04_广告法与母婴宣称合规红线矩阵.xlsx, 附件05_渠道触点与年度落地约束.xlsx |
| `deliverables/`（GT） | {deliverable_name}（8表：年度主题决策总览/品牌资产盘点/主题候选多维评分/合规红线校验/分渠道变体衍生/年度落地节奏/主题落地口径/复核与计数闭合，含真实Excel公式与OOXML缓存值） |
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

# ============================================================
# 七、禁用词扫描与 stats.json
# ============================================================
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
        lower_name = os.path.basename(p).lower()
        for word in BANNED:
            if word in lower_name:
                hits.append((os.path.relpath(p, PKG), word, "filename"))
        if p.endswith(".xlsx"):
            with zipfile.ZipFile(p) as zf:
                text = "\n".join(zf.read(n).decode("utf-8", "ignore")
                                 for n in zf.namelist() if n.endswith((".xml", ".rels")))
        else:
            text = open(p, encoding="utf-8", errors="ignore").read()
        lower = text.lower()
        for word in BANNED:
            if word in lower:
                hits.append((os.path.relpath(p, PKG), word, "content"))
    return hits

brand_hits = scan_forbidden()
assert not brand_hits, brand_hits[:5]

# 生成后再次清理系统残留。
for base, dirs, files in os.walk(PKG):
    if "__pycache__" in dirs:
        shutil.rmtree(os.path.join(base, "__pycache__"))
        dirs.remove("__pycache__")
    for fn in files:
        if fn == ".DS_Store":
            os.remove(os.path.join(base, fn))

assert sum(asset_type_counts.values()) == TOTAL_ASSETS
assert sum(asset_tier_counts.values()) == TOTAL_ASSETS
assert sum(status_counts.values()) == TOTAL_CANDIDATES
assert sum(variant_validation_counts.values()) == TOTAL_VARIANTS
assert sum(variant_kind_counts.values()) == TOTAL_VARIANTS
assert q2(sum(m["weight"] for m in budget_modules)) == Decimal("1.00")
assert q6(sum(score_weight_values)) == Decimal("1.000000")
assert q6(sum(asset_weight_values)) == Decimal("1.000000")
assert q6(sum(channel_weight_values)) == Decimal("1.000000")

stats = dict(
    tid=TID,
    entity=ENTITY,
    legal_entity=LEGAL_ENTITY,
    batch=PLAN_BATCH,
    generated_date=TODAY,
    theme_year=THEME_YEAR,
    plan_freeze_date=PLAN_FREEZE_DATE.isoformat(),
    scenario="年度品牌传播大主题制定：品牌资产盘点、候选主题评分、合规红线校验、渠道变体衍生与全年落地口径",
    scenario_boundary="年度级品牌大主题，全年贯穿、资产沉淀导向；不是大促节点campaign短周期主题",
    weights=dict(
        theme_score={k: float(v) for k, v in SCORE_WEIGHTS.items()},
        theme_score_sum=float(q6(sum(score_weight_values))),
        asset_strength={k: float(v) for k, v in ASSET_WEIGHTS.items()},
        asset_strength_sum=float(q6(sum(asset_weight_values))),
        channel_fit={k: float(v) for k, v in CHANNEL_FIT_WEIGHTS.items()},
        channel_fit_sum=float(q6(sum(channel_weight_values))),
    ),
    brand_assets=dict(
        total=len(assets),
        type_counts=dict(asset_type_counts),
        tier_counts=dict(asset_tier_counts),
        average_strength=float(asset_strength_avg),
        closure=sum(asset_type_counts.values()) == len(assets) and sum(asset_tier_counts.values()) == len(assets),
        winner_asset_ids=winner["asset_ids"],
        winner_asset_avg=float(winner_asset_avg),
    ),
    candidates=dict(
        total=len(candidates),
        status_counts=dict(status_counts),
        status_closure=sum(status_counts.values()) == len(candidates),
        winner_id=winner["candidate_id"],
        winner_theme=winner["theme"],
        winner_score=float(winner["weighted_score"]),
        winner_rank=winner["rank"],
        alternate_ids=[c["candidate_id"] for c in alternates],
        blocked_ids=blocked_ids,
        rewrite_ids=rewrite_ids,
        pass_ids=pass_ids,
        scores={c["candidate_id"]: float(c["weighted_score"]) for c in candidates},
    ),
    compliance=dict(
        hit_total=len(compliance_hits),
        hit_candidates=hit_candidates,
        severity_counts=dict(hit_severity_counts),
        rule_counts=dict(hit_rule_counts),
        blocked_candidates=blocked_ids,
        rewrite_candidates=rewrite_ids,
        gate_priority="合规阻断优先于综合评分",
    ),
    channel_variants=dict(
        total=len(variants),
        formal_count=variant_kind_counts["正式变体"],
        rejected_draft_count=variant_kind_counts["退回草稿"],
        validation_counts=dict(variant_validation_counts),
        approved_channels=approved_channels,
        channel_coverage=len(approved_channels),
        fit_min=float(fit_min),
        fit_max=float(fit_max),
        core_tokens=["柔护", "成长", "每一步"],
    ),
    rollout=dict(
        months=len(monthly_focus),
        quarters=4,
        budget_total_wan=float(TOTAL_BUDGET_WAN),
        budget_modules={m["module"]: float(m["amount"]) for m in budget_modules},
        budget_allocated_wan=float(budget_total_allocated),
        budget_difference_wan=float(budget_difference),
        budget_scope="主题资产制作、渠道模板与合规复核；非媒介投放预算",
    ),
    formula_verification=dict(
        formula_cells=len(expected_cache),
        cached_formula_nodes=cached_formula_nodes,
        cache_errors=len(formula_errors),
        semantic_errors=len(semantic_errors),
        xlfn_hits=xlfn_hits,
        zero_error=len(formula_errors) == 0,
        semantic_zero_error=len(semantic_errors) == 0,
    ),
    files=dict(
        attachments=[os.path.basename(p) for p in attachment_paths],
        deliverable=deliverable_name,
        attachment_count=len(attachment_paths),
        deliverable_count=1,
    ),
    asset_details=[dict(
        asset_id=a["asset_id"], asset_type=a["asset_type"], name=a["name"],
        strength=float(a["strength"]), tier=a["tier"], touchpoints=a["touchpoints"],
        winner_asset=a["asset_id"] in winner["asset_ids"],
    ) for a in assets],
    candidate_details=[dict(
        candidate_id=c["candidate_id"], theme=c["theme"], weighted_score=float(c["weighted_score"]),
        rank=c["rank"], linked_asset_avg=float(c["linked_asset_avg"]), gate_status=c["gate_status"],
        decision=c["decision"], hit_count=len(c["compliance_hits"]),
    ) for c in candidates],
    compliance_hit_details=[dict(
        candidate_id=h["candidate_id"], rule_id=h["rule_id"], category=h["category"],
        trigger=h["trigger"], severity=h["severity"], disposition=h["disposition"],
    ) for h in compliance_hits],
    variant_details=[dict(
        variant_id=v["variant_id"], channel=v["channel"], kind=v["kind"], char_len=v["char_len"],
        core_count=v["core_count"], prohibited_hits=v["prohibited_hits"],
        fit_score=float(v["fit_score"]), validation=v["validation"], note=v["note"],
    ) for v in variants],
    assertions=dict(
        asset_total_is_30=len(assets) == TOTAL_ASSETS,
        asset_type_closure=sum(asset_type_counts.values()) == len(assets),
        asset_tier_closure=sum(asset_tier_counts.values()) == len(assets),
        candidate_total_is_12=len(candidates) == TOTAL_CANDIDATES,
        candidate_status_closure=sum(status_counts.values()) == len(candidates),
        winner_is_c01=winner["candidate_id"] == "C01",
        one_winner=sum(1 for c in candidates if c["decision"] == "年度主题") == 1,
        blocked_not_selected=all(c["decision"] == "阻断出局" for c in blocked_candidates),
        compliance_hit_closure=hit_severity_counts["阻断"] + hit_severity_counts["改写"] == len(compliance_hits),
        variant_total_closure=variant_validation_counts["通过"] + variant_validation_counts["退回"] == len(variants),
        formal_variant_count_is_8=variant_kind_counts["正式变体"] == APPROVED_VARIANTS,
        rejected_variant_count_is_4=variant_validation_counts["退回"] == REJECTED_VARIANTS,
        approved_channel_coverage_is_8=len(approved_channels) == TOTAL_CHANNELS,
        month_count_is_12=len(monthly_focus) == 12,
        budget_closure=budget_difference == Decimal("0.00"),
        theme_weight_closure=q6(sum(score_weight_values)) == Decimal("1.000000"),
        asset_weight_closure=q6(sum(asset_weight_values)) == Decimal("1.000000"),
        channel_weight_closure=q6(sum(channel_weight_values)) == Decimal("1.000000"),
        attachment_count_is_5=len(attachment_paths) == 5,
        deliverable_count_is_1=True,
        formula_zero_error=len(formula_errors) == 0,
        formula_cache_count_matches=cached_formula_nodes == len(expected_cache),
        formula_semantics_zero_error=len(semantic_errors) == 0,
        no_xlfn=xlfn_hits == 0,
        banned_token_scan_clean=not brand_hits,
    ),
)
assert all(stats["assertions"].values()), [k for k, v in stats["assertions"].items() if not v]
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("stats.json written")
print("core:", json.dumps({
    "assets": len(assets),
    "asset_tiers": dict(asset_tier_counts),
    "candidates": len(candidates),
    "statuses": dict(status_counts),
    "winner": winner["candidate_id"],
    "winner_score": float(winner["weighted_score"]),
    "compliance_hits": len(compliance_hits),
    "approved_variants": APPROVED_VARIANTS,
    "budget_wan": float(TOTAL_BUDGET_WAN),
    "formulas": len(expected_cache),
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
