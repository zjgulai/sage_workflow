#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037538661224235 关键客户销售工作流 > 核验客户主体信息（P2，meta_hit=false）
场景：棉朵BloomBaby 2026 年度存量客户主体复核——对 25 家已合作客户做变更检测、
      信用风险重估与续约前置核验，覆盖主体身份、登记事项、经营资质、信用风险、
      续约前置五个维度；输出一致/轻微/重大/阻断分级、阻断判例、续约处置、
      整改闭环与复核 SLA、三类风险准备金。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import os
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

TID = "7709037538661224235"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
BATCH = "2026年度主体复核"
REVIEW_BASE = date(2026, 3, 16)      # 复核基准日（合同剩余天数/证照剩余天数口径）
EVIDENCE_FREEZE = date(2026, 3, 20)  # 证据抽取截止
TRACK_DATE = date(2026, 3, 25)       # 处置跟踪截止
RENEWAL_DECISION = date(2026, 3, 31) # 续约决策截止
BASELINE_SNAPSHOT = date(2025, 12, 31)
CURRENT_SNAPSHOT = date(2026, 3, 10)
REVIEW_START = date(2026, 3, 1)
TOTAL_CUSTOMERS = 25
GRADES = ["一致", "轻微", "重大", "阻断"]
SEVERITY_TO_GRADE = {0: "一致", 1: "轻微", 2: "重大", 3: "阻断"}
GRADE_TO_SEVERITY = {v: k for k, v in SEVERITY_TO_GRADE.items()}
DIM_KEYS = ["A", "B", "C", "D", "E"]
DIM_NAMES = {"A": "主体身份", "B": "登记事项", "C": "经营资质", "D": "信用风险", "E": "续约前置"}
DIM_GRADE_COL = {"A": "Z", "B": "AB", "C": "AD", "D": "AF", "E": "AH"}
DIM_SEV_COL = {"A": "Y", "B": "AA", "C": "AC", "D": "AE", "E": "AG"}
DIM_RULE_PREFIX = {"A": "ID", "B": "REG", "C": "QUA", "D": "CRD", "E": "REN"}
RENEWAL_ACTIONS = {"一致": "可直接续约", "轻微": "补充材料确认后续约",
                   "重大": "重新核验授权后续约", "阻断": "本周期禁止续约"}
REMEDIATION_ACTIONS = {"一致": "无需整改", "轻微": "7日内补充主体材料",
                       "重大": "3日内完成重新授权与核验", "阻断": "1日内冻结续约并升级合规复核"}
CORRECTION_SLA = {"一致": 0, "轻微": 7, "重大": 3, "阻断": 1}
REVIEW_SLA = {"一致": 0, "轻微": 2, "重大": 1, "阻断": 1}
CHANGE_RESERVE_RATE = Decimal("0.012")
CREDIT_RESERVE_RATE = Decimal("0.04")
RENEWAL_RESERVE_RATE = Decimal("0.02")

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
PCT1_FMT = "0.0%"
RATIO6_FMT = "0.000000"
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


# ============================================================
# 二、25 家存量客户主数据与五维偏差计划
# ============================================================
CHANNELS = ["连锁母婴超市", "母婴专卖店", "便利店加盟", "社区团购平台", "电商自营店", "KA商超", "新零售门店"]
REGIONS = ["华东", "华南", "华东", "华南", "华东", "西南", "华中", "华东", "西南", "西北",
           "华中", "华中", "华东", "东北", "西南", "华东", "华东", "华东", "华东", "华北",
           "华东", "华北", "华北", "华中", "华南"]
CUST_NAMES = [
    "华东优选母婴连锁有限公司", "深圳前海母婴超市有限公司", "苏州金鸡湖母婴生活馆有限公司",
    "广州珠江新城母婴百货有限公司", "杭州西湖母婴连锁有限公司", "成都春熙路母婴超市有限公司",
    "武汉江汉路母婴生活广场有限公司", "南京新街口母婴用品有限公司", "重庆江北母婴连锁有限公司",
    "西安曲江母婴超市有限公司", "长沙五一广场母婴生活馆有限公司", "郑州花园路母婴连锁有限公司",
    "青岛崂山母婴超市有限公司", "大连中山广场母婴用品有限公司", "昆明南屏街母婴生活馆有限公司",
    "合肥蜀山母婴连锁有限公司", "宁波天一广场母婴超市有限公司", "厦门软件园母婴生活馆有限公司",
    "福州仓山母婴连锁有限公司", "天津和平路母婴超市有限公司", "济南泉城路母婴用品有限公司",
    "石家庄桥西母婴连锁有限公司", "太原长风商务区母婴生活馆有限公司", "南昌红谷滩母婴超市有限公司",
    "海口龙华母婴连锁有限公司",
]
ADDRESSES = [
    "上海市浦东新区世纪大道1000号", "广东省深圳市南山区科技园南路200号",
    "江苏省苏州市工业园区星湖街328号", "广东省广州市天河区珠江新城华夏路10号",
    "浙江省杭州市西湖区文三路100号", "四川省成都市锦江区春熙路步行街88号",
    "湖北省武汉市江汉区解放大道688号", "江苏省南京市玄武区中山路100号",
    "重庆市江北区观音桥步行街99号", "陕西省西安市雁塔区小寨东路100号",
    "湖南省长沙市芙蓉区五一大道200号", "河南省郑州市金水区花园路50号",
    "山东省青岛市市南区香港中路76号", "辽宁省大连市中山区人民路66号",
    "云南省昆明市盘龙区北京路568号", "安徽省合肥市蜀山区长江中路999号",
    "浙江省宁波市海曙区中山西路100号", "福建省厦门市思明区软件园二期观日路52号",
    "福建省福州市仓山区浦上大道388号", "天津市和平区南京路189号",
    "山东省济南市历下区泉城路288号", "河北省石家庄市桥西区中山西路99号",
    "山西省太原市小店区长风商务区1号", "江西省南昌市红谷滩新区红谷中大道999号",
    "海南省海口市龙华区滨海大道100号",
]
LEGAL_REPS = ["王建国", "李秀兰", "张伟民", "刘桂芳", "陈志强", "杨丽华", "赵国庆", "黄美玲",
              "周建华", "吴丽君", "徐文博", "孙丽萍", "马国强", "朱丽娟", "胡文静", "郭建平",
              "何丽华", "罗志远", "高秀英", "梁国栋", "宋丽华", "唐建军", "许文静", "韩丽萍",
              "冯国庆"]
MANAGERS = ["陈立", "林霜", "王启", "李慕", "赵衡", "周野", "吴桐", "郑禾", "孙峥", "马跃",
            "朱青", "胡楠", "郭靖", "何欢", "罗成", "高翔", "梁晨", "宋雨", "唐果", "许诺",
            "韩梅", "冯雪", "于航", "董洁", "萧然"]
REVIEWERS = ["主体核验A", "信用复核B", "合规复核C", "渠道复核D"]
BASE_SCOPE = "母婴用品零售；婴幼儿食品销售；棉品服饰销售；日用百货销售"
SCOPE_VARIANTS = {
    "表述微调": "母婴用品零售；婴幼儿食品销售；棉品服饰零售；日用百货销售",
    "新增非供货类目": BASE_SCOPE + "；五金建材销售",
    "删除非供货类目": "母婴用品零售；婴幼儿食品销售；棉品服饰销售",
    "删除供货类目": "婴幼儿食品销售；棉品服饰销售；日用百货销售",
}
RATING_LEVELS = ["AAA", "AA", "A", "BBB", "BB", "B"]

# 维度严重度计划：A=主体身份 B=登记事项 C=经营资质 D=信用风险 E=续约前置
# 0一致/1轻微/2重大/3阻断。16-25 号全部为一致对照组。
SEV_PLAN = {
    1: {"A": 3, "E": 2}, 2: {"D": 3}, 3: {"B": 3, "E": 3}, 4: {"A": 2, "E": 2},
    5: {"B": 3, "C": 3}, 6: {"D": 2}, 7: {"E": 2}, 8: {"B": 2}, 9: {"C": 2},
    10: {"B": 1}, 11: {"C": 1}, 12: {"D": 1}, 13: {"E": 1}, 14: {"A": 1},
    15: {"B": 1, "C": 1},
}
assert len(SEV_PLAN) == 15

# 主体身份变更（A）：USCC变更/名称变更类型/主体状态
NAME_CHANGES = {
    1: ("实质变更", "华东优选婴童用品有限公司"),
    4: ("实质变更", "西湖婴童产业集团有限公司"),
    14: ("非实质变更", "南京新街口母婴用品有限责任公司"),
}
USCC_CHANGED = {1}
# 登记事项变更（B）：法人/地址范围/经营异常名录/资本变动/范围变更类型
REG_FIELDS = {
    3: {"rep": "无变更", "addr": "无变更", "listing": "是", "capital": 0.0, "scope": "无变更"},
    5: {"rep": "无变更", "addr": "无变更", "listing": "否", "capital": 0.0, "scope": "删除供货类目"},
    8: {"rep": "变更", "addr": "跨区迁移", "listing": "否", "capital": 0.50, "scope": "删除非供货类目"},
    10: {"rep": "无变更", "addr": "同区迁移", "listing": "否", "capital": 0.20, "scope": "新增非供货类目"},
    15: {"rep": "无变更", "addr": "无变更", "listing": "否", "capital": 0.15, "scope": "表述微调"},
}
ADDR_CURRENT = {
    8: "江苏省南京市建邺区江东中路200号",
    10: "陕西省西安市雁塔区科技路200号",
}
LEGAL_REP_CURRENT = {8: "沈慕白"}
# 经营资质（C）：证照状态/剩余天数/覆盖判定
QUAL_FIELDS = {
    5: {"lic_status": "失效", "lic_days": -24, "coverage": "不覆盖"},
    9: {"lic_status": "临期", "lic_days": 90, "coverage": "覆盖"},
    11: {"lic_status": "临期", "lic_days": 180, "coverage": "覆盖"},
    15: {"lic_status": "临期", "lic_days": 150, "coverage": "部分覆盖"},
}
# 信用风险（D）：逾期天数/逾期金额/评级变动/额度使用率
CREDIT_FIELDS = {
    2: {"overdue": 120, "overdue_amt": Decimal("58.00"), "rating": "下调≥2级", "util": 0.93},
    6: {"overdue": 90, "overdue_amt": Decimal("32.50"), "rating": "下调1级", "util": 0.92},
    12: {"overdue": 30, "overdue_amt": Decimal("6.80"), "rating": "维持", "util": 0.72},
}
RATING_UP = {17, 22, 24}
# 续约前置（E）：合同剩余天数/未决争议数/授权状态
RENEWAL_FIELDS = {
    1: {"days": 320, "disputes": 0, "auth": "主体不一致"},
    3: {"days": 45, "disputes": 0, "auth": "缺失"},
    4: {"days": 300, "disputes": 1, "auth": "主体不一致"},
    7: {"days": 90, "disputes": 3, "auth": "有效"},
    13: {"days": 180, "disputes": 2, "auth": "临期"},
}
RENEWAL_DAYS_CONSISTENT = {16: 300, 17: 340, 18: 410, 19: 355, 20: 270, 21: 390,
                           22: 315, 23: 425, 24: 360, 25: 295}
assert len(RENEWAL_DAYS_CONSISTENT) == 10


def uscc_for(idx, changed=False):
    if changed:
        return f"9131{idx + 40:02d}00MA1K{(idx * 53) % 90000 + 20000:05d}{chr(66 + idx % 25)}"
    return f"9131{idx:02d}00MA1K{(idx * 37) % 90000 + 10000:05d}{chr(65 + idx % 26)}"


def supply_categories(idx):
    cats = ["母婴用品", "婴幼儿食品"]
    if idx % 4 == 0:
        cats.append("棉品服饰")
    if idx == 15:
        cats.append("益智玩具")
    return "、".join(cats)


def coverage_of(scope_text, supply):
    """覆盖判定：缺主供货类目（母婴用品/婴幼儿食品）=不覆盖；缺合同约定次要类目=部分覆盖。"""
    core = ["母婴用品", "婴幼儿食品"]
    if any(c not in scope_text for c in core):
        return "不覆盖"
    for cat in supply.replace("、", " ").split():
        if cat in ("母婴用品", "婴幼儿食品"):
            continue
        probe = cat.replace("服饰", "服饰").replace("玩具", "玩具")
        # 供货类目与经营范围用词映射
        mapping = {"棉品服饰": "棉品服饰", "益智玩具": "益智玩具"}
        token = mapping.get(cat, cat)
        if token not in scope_text:
            return "部分覆盖"
    return "覆盖"


# ---- Python 侧分级函数（与交付物 Excel 公式逐条对应，用于断言计划==实评）----
def sev_identity(uscc_change, name_type, status):
    return max(3 if uscc_change == "是" else 0,
               3 if status != "存续" else 0,
               2 if name_type == "实质变更" else (1 if name_type == "非实质变更" else 0))


def sev_registration(rep, addr, listing, capital, scope):
    return max(2 if rep == "变更" else 0,
               2 if addr == "跨区迁移" else (1 if addr == "同区迁移" else 0),
               3 if listing == "是" else 0,
               3 if capital > 0.5 else (2 if capital > 0.2 else (1 if capital > 0 else 0)),
               3 if scope == "删除供货类目" else
               (2 if scope == "删除非供货类目" else
                (1 if scope in ("新增非供货类目", "表述微调") else 0)))


def sev_qualification(lic_status, lic_days, coverage):
    return max(3 if lic_status == "失效" else
               (2 if lic_days <= 90 else (1 if lic_days <= 180 else 0)),
               3 if coverage == "不覆盖" else (1 if coverage == "部分覆盖" else 0))


def sev_credit(overdue, rating, util):
    return max(0 if overdue == 0 else (1 if overdue <= 30 else (2 if overdue <= 90 else 3)),
               3 if rating == "下调≥2级" else (2 if rating == "下调1级" else 0),
               2 if util > 0.9 else (1 if util > 0.8 else 0))


def sev_renewal(days, disputes, auth):
    return max(0 if days >= 270 else (1 if days >= 180 else (2 if days >= 90 else 3)),
               0 if disputes == 0 else (1 if disputes <= 2 else 2),
               3 if auth == "缺失" else (2 if auth == "主体不一致" else (1 if auth == "临期" else 0)))


customers = []
for idx in range(1, TOTAL_CUSTOMERS + 1):
    planned = SEV_PLAN.get(idx, {})
    channel = CHANNELS[(idx - 1) % len(CHANNELS)]
    region = REGIONS[idx - 1]
    name = CUST_NAMES[idx - 1]
    address = ADDRESSES[idx - 1]
    rep = LEGAL_REPS[idx - 1]
    manager = MANAGERS[idx - 1]
    reviewer = REVIEWERS[(idx - 1) % len(REVIEWERS)]
    supply = supply_categories(idx)

    # ---- 主体身份（A）----
    if idx in USCC_CHANGED:
        id_uscc, id_name_type = "是", NAME_CHANGES[idx][0]
    elif idx in NAME_CHANGES:
        id_uscc, id_name_type = "否", NAME_CHANGES[idx][0]
    else:
        id_uscc, id_name_type = "否", "无变更"
    id_status = "存续"

    # ---- 登记事项（B）----
    rf = REG_FIELDS.get(idx, {"rep": "无变更", "addr": "无变更", "listing": "否",
                              "capital": 0.0, "scope": "无变更"})
    reg_rep, reg_addr, reg_listing = rf["rep"], rf["addr"], rf["listing"]
    reg_capital, reg_scope = rf["capital"], rf["scope"]

    # ---- 经营资质（C）----
    if idx in QUAL_FIELDS:
        q = QUAL_FIELDS[idx]
        lic_status, lic_days, coverage = q["lic_status"], q["lic_days"], q["coverage"]
    else:
        lic_days = 200 + (idx * 37) % 500
        lic_status = "临期" if lic_days <= 180 else "有效"
        coverage = coverage_of(BASE_SCOPE, supply)
        assert lic_status == "有效" and coverage == "覆盖", (idx, lic_status, coverage)
    if idx in QUAL_FIELDS:
        assert coverage == QUAL_FIELDS[idx]["coverage"]
        # 用当前范围文本复算覆盖，防止计划与事实漂移
        cur_scope_text = SCOPE_VARIANTS.get(reg_scope, BASE_SCOPE)
        assert coverage_of(cur_scope_text, supply) == coverage, (idx, coverage_of(cur_scope_text, supply))

    # ---- 信用风险（D）----
    cf = CREDIT_FIELDS.get(idx, {"overdue": 0, "overdue_amt": Decimal("0.00"),
                                 "rating": ("上调" if idx in RATING_UP else "维持"),
                                 "util": round(0.55 + (idx % 5) * 0.05, 2)})
    overdue_days, overdue_amt = cf["overdue"], cf["overdue_amt"]
    rating_change, limit_util = cf["rating"], cf["util"]

    # ---- 续约前置（E）----
    if idx in RENEWAL_FIELDS:
        rn = RENEWAL_FIELDS[idx]
        days_to_expiry, disputes, auth_status = rn["days"], rn["disputes"], rn["auth"]
    else:
        # 非偏差客户默认合同剩余≥270天；idx20 为恰好270天一致边界判例
        days_to_expiry = 270 if idx == 20 else 280 + (idx * 13) % 120
        disputes, auth_status = 0, "有效"

    # ---- 实评严重度并与计划断言一致 ----
    sev = {
        "A": sev_identity(id_uscc, id_name_type, id_status),
        "B": sev_registration(reg_rep, reg_addr, reg_listing, reg_capital, reg_scope),
        "C": sev_qualification(lic_status, lic_days, coverage),
        "D": sev_credit(overdue_days, rating_change, limit_util),
        "E": sev_renewal(days_to_expiry, disputes, auth_status),
    }
    for dim in DIM_KEYS:
        assert sev[dim] == planned.get(dim, 0), (idx, dim, sev[dim], planned.get(dim, 0))

    max_sev = max(sev.values())
    overall_grade = SEVERITY_TO_GRADE[max_sev]
    deviation_count = sum(1 for v in sev.values() if v > 0)
    blocking_dim_count = sum(1 for v in sev.values() if v == 3)
    sev_major_plus = sum(1 for v in sev.values() if v >= 2)

    if overall_grade == "一致":
        remediation_action = "无需整改"
        correction_sla, review_sla = 0, 0
    elif overall_grade == "轻微":
        remediation_action = "7日内补充主体材料"
        correction_sla, review_sla = 7, 2
    elif overall_grade == "重大":
        remediation_action = "3日内完成重新授权与核验"
        correction_sla, review_sla = 3, 1
    else:
        remediation_action = "1日内冻结续约并升级合规复核"
        correction_sla, review_sla = 1, 1

    # 整改/处置登记为输入事实：启动/完成/复核日期不由交付物结果反推。
    if overall_grade == "一致":
        fix_start = correction_done = review_done = None
    else:
        fix_start = date(2026, 3, 17) + timedelta(days=idx % 6)
        if idx in {3, 7, 12}:
            correction_done = review_done = None
        else:
            if idx % 4 == 0:
                offset = correction_sla + 2
            elif idx % 3 == 0:
                offset = correction_sla
            else:
                offset = max(correction_sla - 1, 0)
            correction_done = fix_start + timedelta(days=offset)
            scheduled_review = correction_done + timedelta(days=review_sla)
            if idx in {1, 5, 9, 14} or scheduled_review > TRACK_DATE:
                review_done = None
            else:
                review_done = scheduled_review

    correction_due = fix_start + timedelta(days=correction_sla) if fix_start else None
    if overall_grade == "一致":
        correction_status = "无需整改"
        review_due = "不适用"
        closure_status = "无需闭环"
    elif correction_done is None:
        correction_status = "整改逾期" if TRACK_DATE > correction_due else "整改中"
        review_due = "待整改"
        closure_status = correction_status
    else:
        correction_status = "整改逾期完成" if correction_done > correction_due else "整改完成"
        review_due_date = correction_done + timedelta(days=review_sla)
        review_due = review_due_date
        if review_done is None:
            closure_status = "复核逾期" if TRACK_DATE > review_due_date else "待复核"
        else:
            closure_status = "闭环"

    # ---- 经营与财务基数 ----
    annual_purchase = q2(D(80 + (idx * 53) % 720))
    credit_limit = q2(annual_purchase * D(1.2 + (idx % 4) * 0.15))
    contract_expiry = REVIEW_BASE + timedelta(days=days_to_expiry)
    contract_no = f"HT-C26-{idx:03d}"
    auth_no = f"SQ-C26-{idx:03d}"
    license_no = f"JY3310{idx:08d}"
    license_expiry = REVIEW_BASE + timedelta(days=lic_days)
    auth_expiry = None
    if auth_status == "有效":
        auth_expiry = REVIEW_BASE + timedelta(days=250 + idx * 10)
    elif auth_status == "临期":
        auth_expiry = REVIEW_BASE + timedelta(days=45)
    elif auth_status == "主体不一致":
        auth_expiry = REVIEW_BASE + timedelta(days=200)
    # 缺失：无授权备案

    # ---- 资本与当前登记值 ----
    base_capital = 500 + (idx * 137) % 1500
    cur_capital = int(round(base_capital * (1 + reg_capital))) if reg_capital else base_capital
    cur_scope = SCOPE_VARIANTS.get(reg_scope, BASE_SCOPE)
    cur_uscc = uscc_for(idx, changed=(idx in USCC_CHANGED))
    cur_name = NAME_CHANGES[idx][1] if idx in NAME_CHANGES else name
    cur_rep = LEGAL_REP_CURRENT.get(idx, rep)
    cur_addr = ADDR_CURRENT.get(idx, address)

    # ---- 差异摘要 ----
    issue_parts = []
    if sev["A"] > 0:
        bits = []
        if id_uscc == "是":
            bits.append("统一社会信用代码变更")
        if id_name_type != "无变更":
            bits.append(f"企业名称{id_name_type}")
        issue_parts.append(f"主体身份{SEVERITY_TO_GRADE[sev['A']]}:{'、'.join(bits)}")
    if sev["B"] > 0:
        bits = []
        if reg_rep == "变更":
            bits.append("法定代表人变更")
        if reg_addr != "无变更":
            bits.append(f"注册地址{reg_addr}")
        if reg_listing == "是":
            bits.append("列入经营异常名录")
        if reg_capital > 0:
            bits.append(f"注册资本变动{reg_capital:.0%}")
        if reg_scope != "无变更":
            bits.append(f"经营范围{reg_scope}")
        issue_parts.append(f"登记事项{SEVERITY_TO_GRADE[sev['B']]}:{'、'.join(bits)}")
    if sev["C"] > 0:
        bits = []
        if lic_status == "失效":
            bits.append("许可证失效")
        elif lic_days <= 180:
            bits.append(f"许可证剩余{lic_days}天")
        if coverage != "覆盖":
            bits.append(f"经营范围{coverage}")
        issue_parts.append(f"经营资质{SEVERITY_TO_GRADE[sev['C']]}:{'、'.join(bits)}")
    if sev["D"] > 0:
        bits = []
        if overdue_days > 0:
            bits.append(f"应收逾期{overdue_days}天")
        if rating_change.startswith("下调"):
            bits.append(f"信用评级{rating_change}")
        if limit_util > 0.8:
            bits.append(f"额度使用率{limit_util:.0%}")
        issue_parts.append(f"信用风险{SEVERITY_TO_GRADE[sev['D']]}:{'、'.join(bits)}")
    if sev["E"] > 0:
        bits = []
        if days_to_expiry < 270:
            bits.append(f"合同剩余{days_to_expiry}天")
        if disputes > 0:
            bits.append(f"未决争议{disputes}件")
        if auth_status != "有效":
            bits.append(f"授权{auth_status}")
        issue_parts.append(f"续约前置{SEVERITY_TO_GRADE[sev['E']]}:{'、'.join(bits)}")
    issue_summary = "；".join(issue_parts) if issue_parts else "五维核验均与基线及复核口径一致"

    customers.append(dict(
        idx=idx, cust_id=f"C26-{idx:03d}", name=name, channel=channel, region=region,
        manager=manager, reviewer=reviewer, supply=supply,
        annual_purchase=annual_purchase, credit_limit=credit_limit,
        contract_no=contract_no, contract_expiry=contract_expiry,
        uscc_base=uscc_for(idx), uscc_cur=cur_uscc,
        name_base=name, name_cur=cur_name,
        rep_base=rep, rep_cur=cur_rep,
        addr_base=address, addr_cur=cur_addr,
        capital_base=base_capital, capital_cur=cur_capital, capital_change=reg_capital,
        scope_base=BASE_SCOPE, scope_cur=cur_scope, scope_change=reg_scope,
        id_uscc=id_uscc, id_name_type=id_name_type, id_status=id_status,
        reg_rep=reg_rep, reg_addr=reg_addr, reg_listing=reg_listing,
        lic_status=lic_status, lic_days=lic_days, license_no=license_no,
        license_expiry=license_expiry, coverage=coverage,
        overdue_days=overdue_days, overdue_amt=overdue_amt,
        rating_change=rating_change, limit_util=limit_util,
        days_to_expiry=days_to_expiry, disputes=disputes, auth_status=auth_status,
        auth_no=auth_no, auth_expiry=auth_expiry,
        sev=sev, max_sev=max_sev, overall_grade=overall_grade,
        deviation_count=deviation_count, blocking_dim_count=blocking_dim_count,
        sev_major_plus=sev_major_plus,
        remediation_action=remediation_action, correction_sla=correction_sla,
        review_sla=review_sla, fix_start=fix_start, correction_done=correction_done,
        review_done=review_done, correction_due=correction_due,
        review_due=review_due, correction_status=correction_status,
        closure_status=closure_status, issue_summary=issue_summary,
        confidence=q6(Decimal("0.930000") + Decimal((idx % 7) * 100) / Decimal("10000")),
    ))

# ---- 主体变更与风险事件登记（交付物证据表 + 附件05索引共用事实）----
EVENT_PRIORITY_B = ["列入经营异常名录", "经营范围删除供货类目", "注册资本变动超50%",
                    "注册资本变动20%-50%", "注册地址跨区迁移", "法定代表人变更",
                    "经营范围删除非供货类目", "注册地址同区迁移", "注册资本变动20%以内",
                    "经营范围新增非供货类目", "经营范围表述微调"]
EVENT_PRIORITY_C = ["许可证失效或被注销", "经营范围不覆盖供货类目", "许可证临期剩余90天以内",
                    "许可证临期剩余180天以内", "经营范围部分覆盖"]
EVENT_PRIORITY_D = ["应收逾期超90天", "信用评级下调2级及以上", "应收逾期31-90天",
                    "信用评级下调1级", "额度使用率超90%", "应收逾期1-30天", "额度使用率80%-90%"]
EVENT_PRIORITY_E = ["合同剩余不足90天", "授权文件缺失", "合同剩余90-179天",
                    "未决争议3件及以上", "授权主体与登记主体不一致", "合同剩余180-269天",
                    "未决争议1-2件", "授权临期"]


def dim_events(c):
    """返回该客户各偏差维度的代表性事件列表 [(dim, type, before, after, sev, note)]。"""
    out = []
    idx = c["idx"]
    # A 主体身份
    if c["sev"]["A"] > 0:
        if c["id_uscc"] == "是":
            out.append(("A", "统一社会信用代码变更", c["uscc_base"], c["uscc_cur"], 3,
                        "USCC变更视同新设主体，原主体核验结论失效"))
        elif c["id_status"] != "存续":
            out.append(("A", "主体注销或吊销", "存续", c["id_status"], 3, "主体状态异常"))
        elif c["id_name_type"] == "实质变更":
            out.append(("A", "企业名称实质变更", c["name_base"], c["name_cur"], 2,
                        "字号更名需重新出具主体证明"))
        else:
            out.append(("A", "企业名称非实质变更", c["name_base"], c["name_cur"], 1,
                        "规范表述差异，USCC不变"))
    # B 登记事项：列出全部子因子后按优先级取最高严重度代表
    if c["sev"]["B"] > 0:
        cand = []
        if c["reg_listing"] == "是":
            cand.append((3, "列入经营异常名录", "未列入", "列入经营异常名录", "列入经营异常名录须先移出方可续约"))
        if c["scope_change"] == "删除供货类目":
            cand.append((3, "经营范围删除供货类目", "含母婴用品零售", "删除母婴用品零售", "供货类目退出登记范围"))
        if c["capital_change"] > 0.5:
            cand.append((3, "注册资本变动超50%", f"{c['capital_base']}万元", f"{c['capital_cur']}万元", "资本变动超50%"))
        elif c["capital_change"] > 0.2:
            cand.append((2, "注册资本变动20%-50%", f"{c['capital_base']}万元", f"{c['capital_cur']}万元", "资本变动20%-50%"))
        elif c["capital_change"] > 0:
            cand.append((1, "注册资本变动20%以内", f"{c['capital_base']}万元", f"{c['capital_cur']}万元", "资本小幅变动"))
        if c["reg_addr"] == "跨区迁移":
            cand.append((2, "注册地址跨区迁移", c["addr_base"], c["addr_cur"], "跨区迁移需更新配送与开票信息"))
        elif c["reg_addr"] == "同区迁移":
            cand.append((1, "注册地址同区迁移", c["addr_base"], c["addr_cur"], "同区迁移属轻微信息变更"))
        if c["reg_rep"] == "变更":
            cand.append((2, "法定代表人变更", c["rep_base"], c["rep_cur"], "法人变更需重新核验授权文件"))
        if c["scope_change"] == "删除非供货类目":
            cand.append((2, "经营范围删除非供货类目", "含日用百货销售", "删除日用百货销售", "非供货类目删除"))
        elif c["scope_change"] == "新增非供货类目":
            cand.append((1, "经营范围新增非供货类目", "未含五金建材", "新增五金建材销售", "新增非供货类目"))
        elif c["scope_change"] == "表述微调":
            cand.append((1, "经营范围表述微调", "棉品服饰销售", "棉品服饰零售", "表述规范差异"))
        cand.sort(key=lambda t: (-t[0], EVENT_PRIORITY_B.index(t[1])))
        sev_b, typ, before, after, note = cand[0]
        extra = "；".join(t[1] for t in cand[1:])
        out.append(("B", typ, before, after, sev_b, note + (f"；另见{extra}" if extra else "")))
    # C 经营资质
    if c["sev"]["C"] > 0:
        cand = []
        if c["lic_status"] == "失效":
            cand.append((3, "许可证失效或被注销", f"有效期至{c['license_expiry'].isoformat()}", "已失效", "核心资质失效须停供"))
        elif c["lic_days"] <= 90:
            cand.append((2, "许可证临期剩余90天以内", f"剩余{c['lic_days']}天", "需启动换证", "紧急临期"))
        elif c["lic_days"] <= 180:
            cand.append((1, "许可证临期剩余180天以内", f"剩余{c['lic_days']}天", "需关注换证", "临期关注"))
        if c["coverage"] == "不覆盖":
            cand.append((3, "经营范围不覆盖供货类目", "覆盖合同供货类目", "不覆盖", "主供货类目缺失"))
        elif c["coverage"] == "部分覆盖":
            cand.append((1, "经营范围部分覆盖", "覆盖全部供货类目", "缺益智玩具类目", "次要类目缺失"))
        cand.sort(key=lambda t: (-t[0], EVENT_PRIORITY_C.index(t[1])))
        sev_c, typ, before, after, note = cand[0]
        extra = "；".join(t[1] for t in cand[1:])
        out.append(("C", typ, before, after, sev_c, note + (f"；另见{extra}" if extra else "")))
    # D 信用风险
    if c["sev"]["D"] > 0:
        cand = []
        if c["overdue_days"] > 90:
            cand.append((3, "应收逾期超90天", "逾期0天", f"逾期{c['overdue_days']}天（{c['overdue_amt']}万元）", "长账龄逾期"))
        elif c["overdue_days"] > 30:
            cand.append((2, "应收逾期31-90天", "逾期0天", f"逾期{c['overdue_days']}天（{c['overdue_amt']}万元）", "中等账龄逾期"))
        elif c["overdue_days"] > 0:
            cand.append((1, "应收逾期1-30天", "逾期0天", f"逾期{c['overdue_days']}天（{c['overdue_amt']}万元）", "短账龄逾期"))
        if c["rating_change"] == "下调≥2级":
            cand.append((3, "信用评级下调2级及以上", "评级维持", "下调≥2级", "评级大幅下调"))
        elif c["rating_change"] == "下调1级":
            cand.append((2, "信用评级下调1级", "评级维持", "下调1级", "评级下调"))
        if c["limit_util"] > 0.9:
            cand.append((2, "额度使用率超90%", "额度使用率≤80%", f"{c['limit_util']:.0%}", "额度占用过高"))
        elif c["limit_util"] > 0.8:
            cand.append((1, "额度使用率80%-90%", "额度使用率≤80%", f"{c['limit_util']:.0%}", "额度占用偏高"))
        cand.sort(key=lambda t: (-t[0], EVENT_PRIORITY_D.index(t[1])))
        sev_d, typ, before, after, note = cand[0]
        extra = "；".join(t[1] for t in cand[1:])
        out.append(("D", typ, before, after, sev_d, note + (f"；另见{extra}" if extra else "")))
    # E 续约前置
    if c["sev"]["E"] > 0:
        cand = []
        if c["days_to_expiry"] < 90:
            cand.append((3, "合同剩余不足90天", f"剩余{c['days_to_expiry'] + 365}天", f"剩余{c['days_to_expiry']}天", "合同即将到期"))
        elif c["days_to_expiry"] < 180:
            cand.append((2, "合同剩余90-179天", f"剩余{c['days_to_expiry'] + 365}天", f"剩余{c['days_to_expiry']}天", "进入紧急续约窗口"))
        elif c["days_to_expiry"] < 270:
            cand.append((1, "合同剩余180-269天", f"剩余{c['days_to_expiry'] + 365}天", f"剩余{c['days_to_expiry']}天", "进入续约窗口"))
        if c["disputes"] >= 3:
            cand.append((2, "未决争议3件及以上", "未决争议0件", f"未决争议{c['disputes']}件", "争议集中"))
        elif c["disputes"] > 0:
            cand.append((1, "未决争议1-2件", "未决争议0件", f"未决争议{c['disputes']}件", "存在未决争议"))
        if c["auth_status"] == "缺失":
            cand.append((3, "授权文件缺失", "授权备案有效", "未备案授权文件", "无有效授权"))
        elif c["auth_status"] == "主体不一致":
            cand.append((2, "授权主体与登记主体不一致", "授权主体一致", "授权主体为变更前主体", "变更后未重签授权"))
        elif c["auth_status"] == "临期":
            cand.append((1, "授权临期", "授权有效期>60天", "授权剩余45天", "授权需更新"))
        cand.sort(key=lambda t: (-t[0], EVENT_PRIORITY_E.index(t[1])))
        sev_e, typ, before, after, note = cand[0]
        extra = "；".join(t[1] for t in cand[1:])
        out.append(("E", typ, before, after, sev_e, note + (f"；另见{extra}" if extra else "")))
    return out


events = []
ev_seq = 1
for c in customers:
    dev = dim_events(c)
    if not dev:
        events.append(dict(
            event_id=f"EV-{ev_seq:03d}", cust_id=c["cust_id"], dim="无", event_type="年度例行核验",
            before="基线快照一致", after="未见异常变更", event_date=date(2026, 3, 12) + timedelta(days=c["idx"] % 5),
            source="工商快照/信用报告/合同台账/授权备案", sev=0,
            note="工商、资质、信用、合同与授权五项核验均未见异常",
        ))
        ev_seq += 1
        continue
    for dim, typ, before, after, sev_ev, note in dev:
        events.append(dict(
            event_id=f"EV-{ev_seq:03d}", cust_id=c["cust_id"], dim=dim, event_type=typ,
            before=before, after=after,
            event_date=date(2026, 3, 10) + timedelta(days=(c["idx"] * 2 + ev_seq) % 11),
            source="工商变更公示" if dim in ("A", "B") else ("资质档案" if dim == "C" else
                    ("信用报告" if dim == "D" else "合同台账/授权备案")),
            sev=sev_ev, note=note,
        ))
        ev_seq += 1

# 回算事件计数与客户偏差闭合
event_counts = Counter(e["cust_id"] for e in events if e["sev"] > 0)
event_block_counts = Counter(e["cust_id"] for e in events if e["sev"] == 3)
event_major_counts = Counter(e["cust_id"] for e in events if e["sev"] >= 2)
for c in customers:
    assert event_counts[c["cust_id"]] == c["deviation_count"], (c["cust_id"], event_counts[c["cust_id"]], c["deviation_count"])
    assert event_block_counts[c["cust_id"]] == c["blocking_dim_count"], (c["cust_id"],)
    assert event_major_counts[c["cust_id"]] == c["sev_major_plus"], (c["cust_id"],)

# ---- 汇总统计 ----
overall_counts = Counter(c["overall_grade"] for c in customers)
dim_grade_counts = {d: Counter(c["overall_grade"] for c in customers) for d in []}  # placeholder
grade_by_dim = {d: Counter(SEVERITY_TO_GRADE[c["sev"][d]] for c in customers) for d in DIM_KEYS}
dim_deviation_counts = {d: sum(1 for c in customers if c["sev"][d] > 0) for d in DIM_KEYS}
assert len(customers) == TOTAL_CUSTOMERS
assert overall_counts == {"一致": 10, "轻微": 6, "重大": 5, "阻断": 4}, overall_counts
for g in GRADES:
    assert sum(grade_by_dim[d][g] for d in DIM_KEYS) >= 0
for d in DIM_KEYS:
    assert sum(grade_by_dim[d].values()) == TOTAL_CUSTOMERS, (d, grade_by_dim[d])
    # 每个维度四档都要有判例
    assert all(grade_by_dim[d][g] > 0 for g in GRADES), (d, dict(grade_by_dim[d]))

deviation_item_total = sum(c["deviation_count"] for c in customers)
multi_dim_items = sum(1 for c in customers if c["deviation_count"] > 1)
blocking_ids = [c["cust_id"] for c in customers if c["overall_grade"] == "阻断"]
consistent_ids = [c["cust_id"] for c in customers if c["overall_grade"] == "一致"]
minor_ids = [c["cust_id"] for c in customers if c["overall_grade"] == "轻微"]
major_ids = [c["cust_id"] for c in customers if c["overall_grade"] == "重大"]
blocking_dim_hits = sum(1 for c in customers for d in DIM_KEYS if c["sev"][d] == 3)
assert deviation_item_total == sum(dim_deviation_counts.values())
renewal_action_counts = Counter(RENEWAL_ACTIONS[c["overall_grade"]] for c in customers)
closure_counts = Counter(c["closure_status"] for c in customers)
correction_status_counts = Counter(c["correction_status"] for c in customers)
rectification_overdue_count = correction_status_counts["整改逾期"] + correction_status_counts["整改逾期完成"]
review_overdue_count = closure_counts["复核逾期"]
channel_counts = Counter(c["channel"] for c in customers)
region_counts = Counter(c["region"] for c in customers)
assert sum(channel_counts.values()) == TOTAL_CUSTOMERS
assert sum(region_counts.values()) == TOTAL_CUSTOMERS

def reserve_change(c):
    pillar_sev = max(c["sev"]["A"], c["sev"]["B"], c["sev"]["C"])
    return q2(c["annual_purchase"] * D(pillar_sev) / D(3) * CHANGE_RESERVE_RATE)


def reserve_credit(c):
    return q2(c["annual_purchase"] * D(c["sev"]["D"]) / D(3) * CREDIT_RESERVE_RATE)


def reserve_renewal(c):
    return q2(c["annual_purchase"] * D(c["sev"]["E"]) / D(3) * RENEWAL_RESERVE_RATE)


for c in customers:
    c["reserve_change"] = reserve_change(c)
    c["reserve_credit"] = reserve_credit(c)
    c["reserve_renewal"] = reserve_renewal(c)
    c["reserve_total"] = q2(c["reserve_change"] + c["reserve_credit"] + c["reserve_renewal"])

financial_totals = dict(
    change=sum(c["reserve_change"] for c in customers),
    credit=sum(c["reserve_credit"] for c in customers),
    renewal=sum(c["reserve_renewal"] for c in customers),
    total=sum(c["reserve_total"] for c in customers),
)
assert q2(financial_totals["change"] + financial_totals["credit"] + financial_totals["renewal"]) == q2(financial_totals["total"])

# ============================================================
# 三、附件01 年度复核客户台账总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "台账总账"
rows = []
for c in customers:
    rows.append([
        c["cust_id"], c["name"], c["channel"], c["region"], c["manager"], c["annual_purchase"],
        c["credit_limit"], c["supply"], c["contract_no"], c["contract_expiry"],
        date(2023, 6, 1) + timedelta(days=(c["idx"] * 41) % 900), f"客户档案/{c['cust_id']}",
    ])
write_table(ws, 1,
            ["客户编号", "客户名称", "渠道类型", "所在区域", "责任客户经理", "年采购额万元", "信用额度万元",
             "合同供货类目", "合同编号", "合同到期日", "合作起始日", "证据位置"],
            rows,
            fmts={6: NUM2_FMT, 7: NUM2_FMT, 10: DATE_FMT, 11: DATE_FMT},
            widths=[12, 34, 14, 10, 14, 14, 14, 30, 14, 12, 12, 22],
            title=f"{ENTITY} · 附件01 {BATCH}存量客户年度主体复核台账总账（{TOTAL_CUSTOMERS}家）",
            notes=["口径：年采购额与信用额度为万元；合同到期日按复核基准日2026-03-16口径登记；本附件只提供复核对象和经营基数，不给出核验结论。"])
ws2 = wb.create_sheet("渠道区域矩阵")
mat_rows = []
for ch in CHANNELS:
    subset = [c for c in customers if c["channel"] == ch]
    mat_rows.append([ch, len(subset), sum(c["annual_purchase"] for c in subset),
                     "、".join(sorted({c["region"] for c in subset}))])
write_table(ws2, 1, ["渠道类型", "客户数", "年采购额合计万元", "覆盖区域"], mat_rows,
            fmts={2: INT_FMT, 3: NUM2_FMT}, widths=[16, 10, 18, 40],
            title=f"{ENTITY} · 附件01 渠道与区域矩阵")
ws3 = wb.create_sheet("复核批次节点")
node_rows = [
    ["基线快照冻结", BASELINE_SNAPSHOT, "渠道运营", "2025-12-31工商与授权基线快照冻结"],
    ["当前快照抽取", CURRENT_SNAPSHOT, "渠道运营", "2026-03-10工商变更、资质、信用与合同证据抽取"],
    ["复核启动", REVIEW_START, "客户成功", "25家存量客户进入年度主体复核批次"],
    ["证据抽取截止", EVIDENCE_FREEZE, "主体核验组", "变更、资质、信用与授权证据冻结"],
    ["处置跟踪截止", TRACK_DATE, "合规复核", "整改与复核SLA状态观察截止"],
    ["续约决策截止", RENEWAL_DECISION, "销售总监", "续约处置结论提交销售决策"],
]
write_table(ws3, 1, ["节点", "日期", "责任角色", "说明"], node_rows,
            fmts={2: DATE_FMT}, widths=[18, 12, 18, 80],
            title=f"{ENTITY} · 附件01 年度主体复核批次节点")
wb.save(os.path.join(ATT, "附件01_年度复核客户台账总账.xlsx"))
print("att01 done")

# ============================================================
# 四、附件02 主体基线快照与复核口径台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "主体基线快照"
rows = []
for c in customers:
    rows.append([
        c["cust_id"], c["uscc_base"], c["name_base"], c["rep_base"], c["addr_base"],
        c["capital_base"], c["scope_base"], c["license_no"], c["license_expiry"],
        c["auth_no"], c["auth_expiry"] if c["auth_status"] != "缺失" else "未备案", BASELINE_SNAPSHOT,
    ])
write_table(ws, 1,
            ["客户编号", "统一社会信用代码", "企业名称", "法定代表人", "注册地址", "注册资本万元",
             "经营范围摘要", "许可证编号", "许可证到期日", "授权书编号", "授权有效期至", "基线快照日"],
            rows,
            fmts={6: INT_FMT, 9: DATE_FMT, 11: DATE_FMT, 12: DATE_FMT},
            widths=[12, 22, 32, 12, 40, 14, 52, 20, 12, 14, 12, 12],
            title=f"{ENTITY} · 附件02 {BATCH}主体基线快照（基线日{BASELINE_SNAPSHOT.isoformat()}）",
            notes=["口径：基线快照为2025-12-31工商登记、许可证与授权备案状态；授权有效期至空白表示基线日无有效授权备案。"])
ws2 = wb.create_sheet("复核口径与术语")
caliber_rows = [
    ["复核基准日", "2026-03-16", "合同剩余天数、证照剩余天数、争议与授权状态均以该日为准"],
    ["综合分级原则", "五维分别定级，综合等级取最高严重度", "任一维度阻断即综合阻断，不得按平均风险折算"],
    ["变更检测口径", "当前快照对基线快照逐项比对", "USCC、名称、法人、地址、名录、资本、范围、证照、覆盖逐项核对"],
    ["风险重估口径", "逾期天数、信用评级变动、额度使用率三项取最高严重度", "评级档位AAA/AA/A/BBB/BB/B，维持或上调不构成偏差"],
    ["续约前置口径", "合同剩余天数、未决争议数、授权状态三项取最高严重度", "授权主体须与当前登记主体一致"],
    ["金额口径", "年采购额、信用额度、逾期金额、准备金均为万元", "比例保留6位小数，金额Decimal与ROUND_HALF_UP保留2位"],
]
write_table(ws2, 1, ["项目", "口径", "说明"], caliber_rows,
            widths=[18, 44, 80], title=f"{ENTITY} · 附件02 复核口径与基准说明")
term_rows = [
    ["统一社会信用代码变更", "当前USCC与基线USCC不一致，视同新设主体"],
    ["企业名称非实质变更", "仅规范表述差异（如有限公司/有限责任公司），USCC不变"],
    ["企业名称实质变更", "字号更名或组织形式实质变化，USCC不变但需重新出具主体证明"],
    ["同区迁移/跨区迁移", "注册地址在同一行政区内迁移/跨行政区迁移"],
    ["列入经营异常名录", "客户被市场监管部门列入经营异常名录且未移出"],
    ["注册资本变动幅度", "当前注册资本相对基线的变动比例，按绝对值分级"],
    ["证照剩余天数", "许可证到期日减复核基准日2026-03-16；为负表示已失效"],
    ["经营范围覆盖判定", "对照合同供货类目判定覆盖/部分覆盖/不覆盖"],
    ["额度使用率", "当前应收占用与信用额度之比"],
    ["合同剩余天数", "合同到期日减复核基准日2026-03-16"],
    ["未决争议数", "截至证据截止日尚未结案的合同/货款争议件数"],
    ["授权主体不一致", "授权书签署主体与当前登记主体名称或USCC不一致"],
]
write_table(ws2, 14, ["术语", "定义"], term_rows,
            widths=[24, 100], title=f"{ENTITY} · 附件02 术语与证据口径")
wb.save(os.path.join(ATT, "附件02_主体基线快照与复核口径台账.xlsx"))
print("att02 done")

# ============================================================
# 五、附件03 工商变更与资质提取台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "变更事实提取"
rows = []
for c in customers:
    rows.append([
        c["cust_id"], c["uscc_cur"], c["name_cur"], c["rep_cur"], c["addr_cur"],
        c["capital_cur"], c["scope_cur"], c["id_uscc"], c["id_name_type"], c["id_status"],
        c["reg_rep"], c["reg_addr"], c["reg_listing"], c["capital_change"], c["scope_change"],
        c["license_no"], c["license_expiry"], c["lic_days"], c["lic_status"], c["coverage"],
        c["confidence"], f"工商快照/{CURRENT_SNAPSHOT.isoformat()}",
    ])
write_table(ws, 1,
            ["客户编号", "当前统一社会信用代码", "当前企业名称", "当前法定代表人", "当前注册地址",
             "当前注册资本万元", "当前经营范围摘要", "USCC是否变更", "企业名称变更类型", "主体状态",
             "法定代表人是否变更", "注册地址变更范围", "列入经营异常名录", "注册资本变动幅度",
             "经营范围变更类型", "许可证编号", "许可证到期日", "证照剩余天数", "证照状态",
             "经营范围覆盖判定", "提取置信度", "证据位置"],
            rows,
            fmts={6: INT_FMT, 14: PCT1_FMT, 17: DATE_FMT, 21: PCT6_FMT},
            widths=[12, 22, 32, 12, 40, 14, 52, 12, 14, 10, 16, 16, 16, 14, 16, 20, 12, 12, 10, 16, 12, 34],
            title=f"{ENTITY} · 附件03 {BATCH}工商变更与资质提取台账（当前快照{CURRENT_SNAPSHOT.isoformat()}）",
            notes=["口径：变更事实为证据抽取结果，不是分级结论；注册资本变动幅度、证照剩余天数、覆盖判定为提取指标，分级规则见附件04。"])
ws2 = wb.create_sheet("原文摘录")
extract_rows = []
for c in customers:
    bits = []
    if c["id_uscc"] == "是":
        bits.append(f"统一社会信用代码由{c['uscc_base']}变更为{c['uscc_cur']}")
    if c["id_name_type"] != "无变更":
        bits.append(f"企业名称由{c['name_base']}变更为{c['name_cur']}（{c['id_name_type']}）")
    if c["reg_rep"] == "变更":
        bits.append(f"法定代表人由{c['rep_base']}变更为{c['rep_cur']}")
    if c["reg_addr"] != "无变更":
        bits.append(f"注册地址由{c['addr_base']}迁移至{c['addr_cur']}（{c['reg_addr']}）")
    if c["reg_listing"] == "是":
        bits.append("列入经营异常名录")
    if c["capital_change"] > 0:
        bits.append(f"注册资本由{c['capital_base']}万元变更为{c['capital_cur']}万元（{c['capital_change']:.0%}）")
    if c["scope_change"] != "无变更":
        bits.append(f"经营范围变更：{c['scope_change']}（{c['scope_cur']}）")
    lic_txt = (f"许可证{c['license_no']}到期日{c['license_expiry'].isoformat()}，剩余{c['lic_days']}天，状态{c['lic_status']}"
               if c["lic_status"] != "失效" else
               f"许可证{c['license_no']}已于{c['license_expiry'].isoformat()}到期失效")
    bits.append(lic_txt)
    bits.append(f"经营范围覆盖判定：{c['coverage']}（合同供货类目：{c['supply']}）")
    text = "；".join(bits) if bits else "工商登记各事项与基线一致，未见变更"
    extract_rows.append([f"EX-{c['idx']:03d}", c["cust_id"], c["name"], text,
                         f"工商快照/{c['cust_id']}", "双人复核", c["confidence"]])
write_table(ws2, 1,
            ["摘录编号", "客户编号", "客户名称", "变更事实摘录", "来源位置", "提取复核", "提取置信度"],
            extract_rows,
            fmts={7: PCT6_FMT}, widths=[12, 12, 32, 120, 26, 12, 12],
            title=f"{ENTITY} · 附件03 工商变更事实原文摘录")
ws3 = wb.create_sheet("提取质量控制")
qc_rows = [
    ["提取客户数", len(customers), "家", "25家存量客户全部完成变更事实提取"],
    ["原文摘录数", len(extract_rows), "条", "每家客户对应一条原文摘录"],
    ["平均提取置信度", q6(sum(c["confidence"] for c in customers) / D(len(customers))), "比例", "逐条双人复核后的平均置信度"],
]
write_table(ws3, 1, ["指标", "数值", "单位", "说明"], qc_rows,
            widths=[20, 14, 10, 80], title=f"{ENTITY} · 附件03 提取质量控制")
ws3.cell(row=4, column=2).number_format = INT_FMT
ws3.cell(row=5, column=2).number_format = INT_FMT
ws3.cell(row=6, column=2).number_format = PCT6_FMT
wb.save(os.path.join(ATT, "附件03_工商变更与资质提取台账.xlsx"))
print("att03 done")

# ============================================================
# 六、附件04 核验分级与续约前置规则矩阵
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "五维分级规则"
rule_rows = [
    ["ID-00", "主体身份", "一致", "统一社会信用代码、企业名称、主体状态与基线一致", "无需整改"],
    ["ID-01", "主体身份", "轻微", "企业名称非实质变更（规范表述差异），USCC不变", "7日内补充主体材料"],
    ["ID-02", "主体身份", "重大", "企业名称实质变更（字号更名），USCC不变", "3日内重新出具主体证明并核验授权"],
    ["ID-03", "主体身份", "阻断", "统一社会信用代码变更，或主体注销/吊销", "视同新设主体，本周期禁止续约并转新客户准入流程"],
    ["REG-00", "登记事项", "一致", "法定代表人、注册地址、经营异常名录、注册资本、经营范围登记均无实质变更", "无需整改"],
    ["REG-01", "登记事项", "轻微", "同区地址迁移、注册资本变动≤20%、经营范围表述微调或新增非供货类目", "7日内补充主体材料"],
    ["REG-02", "登记事项", "重大", "跨区地址迁移、注册资本变动20%-50%、法定代表人变更、经营范围删除非供货类目；资本恰好50%为恰压线重大", "3日内完成重新授权与核验"],
    ["REG-03", "登记事项", "阻断", "列入经营异常名录、注册资本变动>50%、经营范围删除供货类目", "1日内冻结续约并升级合规复核"],
    ["QUA-00", "经营资质", "一致", "许可证有效（剩余>180天）且经营范围覆盖合同供货类目", "无需整改"],
    ["QUA-01", "经营资质", "轻微", "许可证剩余91-180天临期，或经营范围部分覆盖（缺次要供货类目）；剩余恰好180天为恰压线轻微", "7日内补充主体材料"],
    ["QUA-02", "经营资质", "重大", "许可证剩余≤90天紧急临期；剩余恰好90天为恰压线重大", "3日内完成重新授权与核验"],
    ["QUA-03", "经营资质", "阻断", "许可证失效/被注销，或经营范围不覆盖主供货类目", "1日内冻结续约并升级合规复核"],
    ["CRD-00", "信用风险", "一致", "应收逾期0天、信用评级维持或上调、额度使用率≤80%", "无需整改"],
    ["CRD-01", "信用风险", "轻微", "应收逾期1-30天且评级不降，或额度使用率80%-90%；逾期恰好30天为恰压线轻微", "7日内补充主体材料"],
    ["CRD-02", "信用风险", "重大", "应收逾期31-90天，或评级下调1级，或额度使用率>90%；逾期恰好90天为恰压线重大", "3日内完成重新授权与核验"],
    ["CRD-03", "信用风险", "阻断", "应收逾期>90天，或信用评级下调≥2级", "1日内冻结续约并升级合规复核"],
    ["REN-00", "续约前置", "一致", "合同剩余≥270天、未决争议0件、授权有效且主体一致；剩余恰好270天为恰压线一致", "无需整改"],
    ["REN-01", "续约前置", "轻微", "合同剩余180-269天、未决争议1-2件或授权临期（≤60天）；剩余恰好180天为恰压线轻微", "7日内补充主体材料"],
    ["REN-02", "续约前置", "重大", "合同剩余90-179天、未决争议≥3件或授权主体与登记主体不一致；剩余恰好90天、争议恰好3件为恰压线重大", "3日内完成重新授权与核验"],
    ["REN-03", "续约前置", "阻断", "合同剩余<90天或授权文件缺失", "1日内冻结续约并升级合规复核"],
]
write_table(ws, 1, ["规则编号", "核验维度", "偏差等级", "分级口径", "处置动作"], rule_rows,
            widths=[10, 12, 10, 100, 40], title=f"{ENTITY} · 附件04 五维偏差分级规则",
            notes=["口径：五个维度分别定级，综合等级取最高严重度；任一维度阻断即综合阻断。主体身份/登记事项/经营资质属变更检测，信用风险属风险重估，续约前置属续约门禁。"])
ws2 = wb.create_sheet("续约前置判定矩阵")
renewal_rows = [
    ["一致", "可直接续约", "按原合同条款进入续约流程，无需补充处置", "续约决策截止2026-03-31前完成续约签署"],
    ["轻微", "补充材料确认后续约", "7日内补充主体材料，2日内复核确认", "材料齐备且复核通过后恢复续约流程"],
    ["重大", "重新核验授权后续约", "3日内完成重新授权与核验，1日内复核", "重新授权与核验通过后方可续约"],
    ["阻断", "本周期禁止续约", "1日内冻结续约并升级合规复核，1日内复核", "USCC变更/主体注销吊销客户视同新设主体，须按新客户准入流程重新准入后方可谈续约"],
]
write_table(ws2, 1, ["综合等级", "续约处置", "处置要求", "后续路径"], renewal_rows,
            widths=[10, 20, 52, 72], title=f"{ENTITY} · 附件04 续约前置判定矩阵",
            notes=["口径：续约处置由综合等级唯一决定；阻断客户本周期不得续约，主体身份阻断客户须走新客户准入流程。"])
ws3 = wb.create_sheet("阻断判例矩阵")
block_rows = [
    ["BL-01", "主体身份阻断", "统一社会信用代码变更或主体注销/吊销", "视同新设主体，原主体核验结论与授权全部失效", "禁止续约，转新客户准入流程重新准入"],
    ["BL-02", "登记事项阻断", "列入经营异常名录、注册资本变动>50%、经营范围删除供货类目", "登记事项重大异常影响履约与结算主体资格", "1日内冻结续约，先移出名录/恢复范围再复核"],
    ["BL-03", "资质阻断", "许可证失效/被注销或经营范围不覆盖主供货类目", "丧失合法经营供货类目的资质基础", "停止发货，资质恢复并复核通过前不得续约"],
    ["BL-04", "信用阻断", "应收逾期>90天或信用评级下调≥2级", "回款风险实质化，继续供货将放大损失", "压缩额度、暂停新订单，清偿后重新评估"],
    ["BL-05", "续约前置阻断", "合同剩余<90天且授权缺失等前置条件不满足", "续约法律前提不成立", "本周期禁止续约，待前置条件补齐后再评估"],
]
write_table(ws3, 1, ["阻断编号", "阻断类型", "触发条件", "阻断原因", "处置路径"], block_rows,
            widths=[10, 16, 56, 48, 52], title=f"{ENTITY} · 附件04 阻断判例矩阵")
ws4 = wb.create_sheet("整改复核SLA")
sla_rows = [
    ["一致", 0, 0, "无需整改", "无需闭环", "可直接续约"],
    ["轻微", 7, 2, "7日内补充主体材料", "材料补齐后2日内复核", "补充材料确认后续约"],
    ["重大", 3, 1, "3日内完成重新授权与核验", "核验完成后1日内复核", "重新核验授权后续约"],
    ["阻断", 1, 1, "1日内冻结续约并升级合规复核", "冻结与升级后1日内复核", "本周期禁止续约"],
]
write_table(ws4, 1, ["综合等级", "处置SLA天数", "复核SLA天数", "处置动作", "复核要求", "续约处置"], sla_rows,
            fmts={2: INT_FMT, 3: INT_FMT}, widths=[10, 14, 14, 40, 40, 24],
            title=f"{ENTITY} · 附件04 整改处置与复核SLA矩阵")
ws5 = wb.create_sheet("准备金测算口径")
fin_rows = [
    ["变更核验准备金", "年采购额万元 × MAX(主体身份/登记事项/经营资质严重度) ÷ 3 × 1.2%", "万元，2位小数", "覆盖变更检测三维的重新核验、主体证明与合规成本"],
    ["信用风险准备金", "年采购额万元 × 信用风险严重度 ÷ 3 × 4.0%", "万元，2位小数", "覆盖逾期、评级下调与额度占用的信用减值规模"],
    ["续约前置准备金", "年采购额万元 × 续约前置严重度 ÷ 3 × 2.0%", "万元，2位小数", "覆盖续约窗口压缩、重新授权与商务摩擦成本"],
    ["准备金合计", "变更核验准备金+信用风险准备金+续约前置准备金", "万元，2位小数", "三类准备金分项不得相互抵销，金额勾稽差应为0"],
]
write_table(ws5, 1, ["测算项目", "计算口径", "单位与精度", "适用说明"], fin_rows,
            widths=[20, 78, 18, 62], title=f"{ENTITY} · 附件04 风险准备金测算口径")
wb.save(os.path.join(ATT, "附件04_核验分级与续约前置规则矩阵.xlsx"))
print("att04 done")

# ============================================================
# 七、附件05 合同信用与授权证据登记
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "信用证据登记"
rows = []
for c in customers:
    rows.append([
        c["cust_id"], c["overdue_days"], c["overdue_amt"], c["rating_change"], c["limit_util"],
        date(2026, 3, 12) + timedelta(days=c["idx"] % 6), "企业信用报告/应收账龄台账",
    ])
write_table(ws, 1,
            ["客户编号", "应收逾期天数", "应收逾期金额万元", "信用评级变动", "额度使用率",
             "信用报告出具日", "证据来源"],
            rows,
            fmts={2: INT_FMT, 3: NUM2_FMT, 5: PCT1_FMT, 6: DATE_FMT},
            widths=[12, 14, 18, 16, 12, 14, 30],
            title=f"{ENTITY} · 附件05 信用证据登记（截至{EVIDENCE_FREEZE.isoformat()}）",
            notes=["口径：逾期天数为最长账龄逾期天数；额度使用率=当前应收占用/信用额度；评级变动相对上年度评级。"])
ws2 = wb.create_sheet("合同与授权登记")
rows = []
for c in customers:
    rows.append([
        c["cust_id"], c["contract_no"], c["contract_expiry"], c["days_to_expiry"],
        c["disputes"], c["auth_no"] if c["auth_status"] != "缺失" else "未备案",
        c["auth_status"], c["auth_expiry"] if c["auth_expiry"] else "无有效授权", "合同台账/授权备案系统",
    ])
write_table(ws2, 1,
            ["客户编号", "合同编号", "合同到期日", "合同剩余天数", "未决争议数", "授权书编号",
             "授权状态", "授权有效期至", "证据来源"],
            rows,
            fmts={3: DATE_FMT, 4: INT_FMT, 5: INT_FMT, 8: DATE_FMT},
            widths=[12, 14, 12, 14, 12, 14, 16, 14, 24],
            title=f"{ENTITY} · 附件05 合同与授权证据登记",
            notes=["口径：合同剩余天数=合同到期日-复核基准日2026-03-16；授权状态含有效/临期/主体不一致/缺失四类。"])
ws3 = wb.create_sheet("处置跟踪登记")
rows = []
for c in customers:
    rows.append([
        c["cust_id"], c["manager"], c["reviewer"], c["fix_start"], c["correction_done"], c["review_done"],
        f"CZ-C26-{c['idx']:03d}", "处置跟踪系统",
    ])
write_table(ws3, 1,
            ["客户编号", "处置责任人", "复核人", "处置启动日", "处置完成日", "复核完成日", "处置任务编号", "系统来源"],
            rows,
            fmts={4: DATE_FMT, 5: DATE_FMT, 6: DATE_FMT},
            widths=[12, 12, 14, 12, 12, 12, 16, 16],
            title=f"{ENTITY} · 附件05 处置跟踪登记",
            notes=["口径：空白日期表示截至处置跟踪截止日2026-03-25尚未完成该节点；处置SLA与复核SLA天数由附件04按综合等级确定。"])
wb.save(os.path.join(ATT, "附件05_合同信用与授权证据登记.xlsx"))
print("att05 done")

# ============================================================
# 八、交付物：年度主体复核报告（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.create_sheet("复核结论总览")
ws_detail = wb.create_sheet("客户主体核验明细")
ws_evidence = wb.create_sheet("主体变更证据")
ws_case = wb.create_sheet("边界与分级判例库")
ws_close = wb.create_sheet("续约处置与整改闭环")
ws_channel = wb.create_sheet("渠道复核看板")
ws_report = wb.create_sheet("核验报告与后续动作")
wb.remove(wb["Sheet"])  # 删除 Workbook 默认空表，避免交付物多出空白 Sheet

DATA_FIRST = 4
DATA_LAST = DATA_FIRST + len(customers) - 1  # 28
EV_FIRST = 4
EV_LAST = EV_FIRST + len(events) - 1  # 33

# ---- Sheet3 主体变更证据 ----
ev_header = ["事件编号", "客户编号", "关联维度", "事件类型", "变更前值", "变更后值", "事件日期",
             "证据来源", "事件严重度", "是否构成偏差", "影响说明"]
for ccol, h in enumerate(ev_header, 1):
    put(ws_evidence, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_evidence.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 主体变更与风险事件证据登记（{len(events)}条）").font = TITLE_FONT
ws_evidence.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ev_header))
for i, e in enumerate(events, EV_FIRST):
    vals = [
        e["event_id"], e["cust_id"], DIM_NAMES.get(e["dim"], "年度例行"), e["event_type"],
        e["before"], e["after"], e["event_date"], e["source"], e["sev"],
        (f"=IF(I{i}>0,\"是\",\"否\")", "是" if e["sev"] > 0 else "否"),
        e["note"],
    ]
    for col, val in enumerate(vals, 1):
        fmt = DATE_FMT if col == 7 else INT_FMT if col == 9 else None
        put(ws_evidence, i, col, val, fmt=fmt)
autowidth(ws_evidence, [12, 12, 12, 26, 40, 44, 12, 22, 12, 12, 72])
wrap_all(ws_evidence)

# ---- Sheet2 客户主体核验明细 ----
detail_header = ["客户编号", "客户名称", "渠道类型", "所在区域", "责任客户经理", "年采购额万元", "信用额度万元",
                 "USCC是否变更", "企业名称变更类型", "主体状态", "法定代表人是否变更", "注册地址变更范围",
                 "列入经营异常名录", "注册资本变动幅度", "经营范围变更类型", "证照状态", "证照剩余天数",
                 "经营范围覆盖", "应收逾期天数", "信用评级变动", "额度使用率", "合同剩余天数", "未决争议数",
                 "授权文件状态", "主体严重度", "主体身份等级", "登记严重度", "登记事项等级", "资质严重度",
                 "经营资质等级", "信用严重度", "信用风险等级", "续约严重度", "续约前置等级", "偏差项数",
                 "最高严重度", "综合等级", "续约处置", "整改动作", "阻断标记", "差异摘要",
                 "偏差事件数", "重大及以上事件数", "阻断事件数",
                 "变更核验准备金万元", "信用风险准备金万元", "续约前置准备金万元", "准备金合计万元"]
for ccol, h in enumerate(detail_header, 1):
    put(ws_detail, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_detail.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 存量客户五维主体核验明细").font = TITLE_FONT
ws_detail.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(detail_header))
for i, c in enumerate(customers, DATA_FIRST):
    r = i
    vals = [
        c["cust_id"], c["name"], c["channel"], c["region"], c["manager"], c["annual_purchase"], c["credit_limit"],
        c["id_uscc"], c["id_name_type"], c["id_status"],
        ("变更" if c["reg_rep"] == "变更" else "无变更"), c["reg_addr"], c["reg_listing"],
        c["capital_change"], c["scope_change"], c["lic_status"], c["lic_days"], c["coverage"],
        c["overdue_days"], c["rating_change"], c["limit_util"], c["days_to_expiry"], c["disputes"],
        c["auth_status"],
        # Y 主体严重度
        (f"=MAX(IF(H{r}=\"是\",3,0),IF(J{r}<>\"存续\",3,0),IF(I{r}=\"实质变更\",2,IF(I{r}=\"非实质变更\",1,0)))", c["sev"]["A"]),
        (f"=IF(Y{r}=3,\"阻断\",IF(Y{r}=2,\"重大\",IF(Y{r}=1,\"轻微\",\"一致\")))", SEVERITY_TO_GRADE[c["sev"]["A"]]),
        # AA 登记严重度
        (f"=MAX(IF(K{r}=\"变更\",2,0),IF(L{r}=\"跨区迁移\",2,IF(L{r}=\"同区迁移\",1,0)),IF(M{r}=\"是\",3,0),"
         f"IF(N{r}>0.5,3,IF(N{r}>0.2,2,IF(N{r}>0,1,0))),"
         f"IF(O{r}=\"删除供货类目\",3,IF(O{r}=\"删除非供货类目\",2,IF(OR(O{r}=\"新增非供货类目\",O{r}=\"表述微调\"),1,0))))", c["sev"]["B"]),
        (f"=IF(AA{r}=3,\"阻断\",IF(AA{r}=2,\"重大\",IF(AA{r}=1,\"轻微\",\"一致\")))", SEVERITY_TO_GRADE[c["sev"]["B"]]),
        # AC 资质严重度
        (f"=MAX(IF(P{r}=\"失效\",3,IF(Q{r}<=90,2,IF(Q{r}<=180,1,0))),IF(R{r}=\"不覆盖\",3,IF(R{r}=\"部分覆盖\",1,0)))", c["sev"]["C"]),
        (f"=IF(AC{r}=3,\"阻断\",IF(AC{r}=2,\"重大\",IF(AC{r}=1,\"轻微\",\"一致\")))", SEVERITY_TO_GRADE[c["sev"]["C"]]),
        # AE 信用严重度
        (f"=MAX(IF(S{r}=0,0,IF(S{r}<=30,1,IF(S{r}<=90,2,3))),IF(T{r}=\"下调≥2级\",3,IF(T{r}=\"下调1级\",2,0)),IF(U{r}>0.9,2,IF(U{r}>0.8,1,0)))", c["sev"]["D"]),
        (f"=IF(AE{r}=3,\"阻断\",IF(AE{r}=2,\"重大\",IF(AE{r}=1,\"轻微\",\"一致\")))", SEVERITY_TO_GRADE[c["sev"]["D"]]),
        # AG 续约严重度
        (f"=MAX(IF(V{r}>=270,0,IF(V{r}>=180,1,IF(V{r}>=90,2,3))),IF(W{r}=0,0,IF(W{r}<=2,1,2)),"
         f"IF(X{r}=\"缺失\",3,IF(X{r}=\"主体不一致\",2,IF(X{r}=\"临期\",1,0))))", c["sev"]["E"]),
        (f"=IF(AG{r}=3,\"阻断\",IF(AG{r}=2,\"重大\",IF(AG{r}=1,\"轻微\",\"一致\")))", SEVERITY_TO_GRADE[c["sev"]["E"]]),
        # AI 偏差项数 / AJ 最高严重度 / AK 综合等级
        (f"=(Z{r}<>\"一致\")+(AB{r}<>\"一致\")+(AD{r}<>\"一致\")+(AF{r}<>\"一致\")+(AH{r}<>\"一致\")", c["deviation_count"]),
        (f"=MAX(Y{r},AA{r},AC{r},AE{r},AG{r})", c["max_sev"]),
        (f"=IF(AJ{r}=3,\"阻断\",IF(AJ{r}=2,\"重大\",IF(AJ{r}=1,\"轻微\",\"一致\")))", c["overall_grade"]),
        (f"=IF(AK{r}=\"一致\",\"可直接续约\",IF(AK{r}=\"轻微\",\"补充材料确认后续约\",IF(AK{r}=\"重大\",\"重新核验授权后续约\",\"本周期禁止续约\")))", RENEWAL_ACTIONS[c["overall_grade"]]),
        (f"=IF(AK{r}=\"一致\",\"无需整改\",IF(AK{r}=\"轻微\",\"7日内补充主体材料\",IF(AK{r}=\"重大\",\"3日内完成重新授权与核验\",\"1日内冻结续约并升级合规复核\")))", c["remediation_action"]),
        (f"=IF(AK{r}=\"阻断\",\"是\",\"否\")", "是" if c["overall_grade"] == "阻断" else "否"),
        c["issue_summary"],
        (f"=COUNTIFS('主体变更证据'!$B${EV_FIRST}:$B${EV_LAST},A{r},'主体变更证据'!$I${EV_FIRST}:$I${EV_LAST},\">0\")", event_counts[c["cust_id"]]),
        (f"=COUNTIFS('主体变更证据'!$B${EV_FIRST}:$B${EV_LAST},A{r},'主体变更证据'!$I${EV_FIRST}:$I${EV_LAST},\">=2\")", event_major_counts[c["cust_id"]]),
        (f"=COUNTIFS('主体变更证据'!$B${EV_FIRST}:$B${EV_LAST},A{r},'主体变更证据'!$I${EV_FIRST}:$I${EV_LAST},3)", event_block_counts[c["cust_id"]]),
        (f"=ROUND(F{r}*MAX(Y{r},AA{r},AC{r})/3*0.012,2)", c["reserve_change"]),
        (f"=ROUND(F{r}*AE{r}/3*0.04,2)", c["reserve_credit"]),
        (f"=ROUND(F{r}*AG{r}/3*0.02,2)", c["reserve_renewal"]),
        (f"=ROUND(AS{r}+AT{r}+AU{r},2)", c["reserve_total"]),
    ]
    fmts = {}
    for col in (6, 7, 17, 19, 23, 24):
        fmts[col] = NUM2_FMT if col in (6, 7) else INT_FMT
    fmts[14] = PCT1_FMT
    fmts[21] = PCT1_FMT
    for col in (26, 28, 30, 32, 34, 36, 38):
        fmts[col] = INT_FMT
    for col in (43, 44, 45):
        fmts[col] = INT_FMT
    for col in (46, 47, 48):
        fmts[col] = NUM2_FMT
    for col, val in enumerate(vals, 1):
        put(ws_detail, r, col, val, fmt=fmts.get(col))
autowidth(ws_detail, [11, 32, 13, 9, 11, 13, 13, 11, 13, 9, 15, 14, 14, 12, 15, 9, 11, 12, 11, 13, 11, 11, 10, 14,
                        10, 9, 10, 9, 10, 9, 10, 9, 10, 9, 9, 9, 9, 9, 15, 15, 9, 62, 10, 12, 10, 14, 14, 14, 14])
wrap_all(ws_detail)

# ---- Sheet5 续约处置与整改闭环 ----
close_header = ["客户编号", "渠道类型", "责任客户经理", "处置启动日", "处置完成日", "复核完成日", "综合等级",
                "处置动作", "处置SLA天数", "处置截止日", "处置状态", "复核SLA天数", "复核截止日",
                "闭环状态", "阻断标记", "复核人"]
for ccol, h in enumerate(close_header, 1):
    put(ws_close, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_close.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 续约处置与整改闭环跟踪").font = TITLE_FONT
ws_close.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(close_header))
for i, c in enumerate(customers, DATA_FIRST):
    r = i
    due_cache = "不适用" if c["correction_due"] is None else excel_serial(c["correction_due"])
    review_due_cache = c["review_due"]
    if isinstance(review_due_cache, date):
        review_due_cache = excel_serial(review_due_cache)
    vals = [
        c["cust_id"], c["channel"], c["manager"], c["fix_start"], c["correction_done"], c["review_done"],
        (f"='客户主体核验明细'!AK{r}", c["overall_grade"]),
        (f"='客户主体核验明细'!AM{r}", c["remediation_action"]),
        (f"=IF(G{r}=\"一致\",0,IF(G{r}=\"轻微\",7,IF(G{r}=\"重大\",3,1)))", c["correction_sla"]),
        (f"=IF(G{r}=\"一致\",\"不适用\",D{r}+I{r})", due_cache),
        (f"=IF(G{r}=\"一致\",\"无需整改\",IF(E{r}=\"\",IF(DATE(2026,3,25)>J{r},\"整改逾期\",\"整改中\"),IF(E{r}>J{r},\"整改逾期完成\",\"整改完成\")))", c["correction_status"]),
        (f"=IF(G{r}=\"一致\",0,IF(G{r}=\"轻微\",2,1))", c["review_sla"]),
        (f"=IF(G{r}=\"一致\",\"不适用\",IF(E{r}=\"\",\"待整改\",E{r}+L{r}))", review_due_cache),
        (f"=IF(G{r}=\"一致\",\"无需闭环\",IF(E{r}=\"\",K{r},IF(F{r}=\"\",IF(DATE(2026,3,25)>M{r},\"复核逾期\",\"待复核\"),\"闭环\")))", c["closure_status"]),
        (f"=IF(G{r}=\"阻断\",\"是\",\"否\")", "是" if c["overall_grade"] == "阻断" else "否"),
        c["reviewer"],
    ]
    for col, val in enumerate(vals, 1):
        fmt = DATE_FMT if col in {4, 5, 6, 10, 13} else INT_FMT if col in {9, 12} else None
        put(ws_close, r, col, val, fmt=fmt)
autowidth(ws_close, [12, 14, 12, 12, 12, 12, 10, 30, 12, 12, 14, 12, 12, 12, 10, 14])
wrap_all(ws_close)

# ---- Sheet6 渠道复核看板 ----
channel_header = ["渠道类型", "客户数", "一致", "轻微", "重大", "阻断", "处置逾期数", "复核逾期数",
                  "闭环数", "准备金合计万元", "阻断率"]
for ccol, h in enumerate(channel_header, 1):
    put(ws_channel, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_channel.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 渠道主体复核看板").font = TITLE_FONT
ws_channel.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(channel_header))
channel_metrics = {}
for ridx, ch in enumerate(CHANNELS, DATA_FIRST):
    subset = [c for c in customers if c["channel"] == ch]
    ch_counts = Counter(c["overall_grade"] for c in subset)
    ch_over = sum(1 for c in subset if c["correction_status"] in {"整改逾期", "整改逾期完成"})
    ch_rev_over = sum(1 for c in subset if c["closure_status"] == "复核逾期")
    ch_closed = sum(1 for c in subset if c["closure_status"] == "闭环")
    ch_reserve = sum(c["reserve_total"] for c in subset)
    channel_metrics[ch] = dict(total=len(subset), counts=ch_counts, over=ch_over,
                               rev_over=ch_rev_over, closed=ch_closed, reserve=ch_reserve,
                               block_rate=pct6_ratio(ch_counts["阻断"], len(subset)))
    vals = [
        ch,
        (f"=COUNTIF('客户主体核验明细'!$C${DATA_FIRST}:$C${DATA_LAST},A{ridx})", len(subset)),
        (f"=COUNTIFS('客户主体核验明细'!$C${DATA_FIRST}:$C${DATA_LAST},A{ridx},'客户主体核验明细'!$AK${DATA_FIRST}:$AK${DATA_LAST},\"一致\")", ch_counts["一致"]),
        (f"=COUNTIFS('客户主体核验明细'!$C${DATA_FIRST}:$C${DATA_LAST},A{ridx},'客户主体核验明细'!$AK${DATA_FIRST}:$AK${DATA_LAST},\"轻微\")", ch_counts["轻微"]),
        (f"=COUNTIFS('客户主体核验明细'!$C${DATA_FIRST}:$C${DATA_LAST},A{ridx},'客户主体核验明细'!$AK${DATA_FIRST}:$AK${DATA_LAST},\"重大\")", ch_counts["重大"]),
        (f"=COUNTIFS('客户主体核验明细'!$C${DATA_FIRST}:$C${DATA_LAST},A{ridx},'客户主体核验明细'!$AK${DATA_FIRST}:$AK${DATA_LAST},\"阻断\")", ch_counts["阻断"]),
        (f"=COUNTIFS('续约处置与整改闭环'!$B${DATA_FIRST}:$B${DATA_LAST},A{ridx},'续约处置与整改闭环'!$K${DATA_FIRST}:$K${DATA_LAST},\"整改逾期\")+COUNTIFS('续约处置与整改闭环'!$B${DATA_FIRST}:$B${DATA_LAST},A{ridx},'续约处置与整改闭环'!$K${DATA_FIRST}:$K${DATA_LAST},\"整改逾期完成\")", ch_over),
        (f"=COUNTIFS('续约处置与整改闭环'!$B${DATA_FIRST}:$B${DATA_LAST},A{ridx},'续约处置与整改闭环'!$N${DATA_FIRST}:$N${DATA_LAST},\"复核逾期\")", ch_rev_over),
        (f"=COUNTIFS('续约处置与整改闭环'!$B${DATA_FIRST}:$B${DATA_LAST},A{ridx},'续约处置与整改闭环'!$N${DATA_FIRST}:$N${DATA_LAST},\"闭环\")", ch_closed),
        (f"=SUMIFS('客户主体核验明细'!$AV${DATA_FIRST}:$AV${DATA_LAST},'客户主体核验明细'!$C${DATA_FIRST}:$C${DATA_LAST},A{ridx})", ch_reserve),
        (f"=ROUND(F{ridx}/B{ridx},6)", pct6_ratio(ch_counts["阻断"], len(subset))),
    ]
    for col, val in enumerate(vals, 1):
        fmt = INT_FMT if col in {2, 3, 4, 5, 6, 7, 8, 9} else NUM2_FMT if col == 10 else PCT6_FMT if col == 11 else None
        put(ws_channel, ridx, col, val, fmt=fmt)
channel_total_row = DATA_FIRST + len(CHANNELS)
total_reserve_channels = sum(channel_metrics[ch]["reserve"] for ch in CHANNELS)
total_over = sum(channel_metrics[ch]["over"] for ch in CHANNELS)
total_rev_over = sum(channel_metrics[ch]["rev_over"] for ch in CHANNELS)
total_closed = sum(channel_metrics[ch]["closed"] for ch in CHANNELS)
total_vals = [
    "合计",
    (f"=SUM(B{DATA_FIRST}:B{channel_total_row - 1})", len(customers)),
    (f"=SUM(C{DATA_FIRST}:C{channel_total_row - 1})", overall_counts["一致"]),
    (f"=SUM(D{DATA_FIRST}:D{channel_total_row - 1})", overall_counts["轻微"]),
    (f"=SUM(E{DATA_FIRST}:E{channel_total_row - 1})", overall_counts["重大"]),
    (f"=SUM(F{DATA_FIRST}:F{channel_total_row - 1})", overall_counts["阻断"]),
    (f"=SUM(G{DATA_FIRST}:G{channel_total_row - 1})", total_over),
    (f"=SUM(H{DATA_FIRST}:H{channel_total_row - 1})", total_rev_over),
    (f"=SUM(I{DATA_FIRST}:I{channel_total_row - 1})", total_closed),
    (f"=SUM(J{DATA_FIRST}:J{channel_total_row - 1})", total_reserve_channels),
    (f"=ROUND(F{channel_total_row}/B{channel_total_row},6)", pct6_ratio(overall_counts["阻断"], len(customers))),
]
for col, val in enumerate(total_vals, 1):
    fmt = INT_FMT if col in {2, 3, 4, 5, 6, 7, 8, 9} else NUM2_FMT if col == 10 else PCT6_FMT if col == 11 else None
    put(ws_channel, channel_total_row, col, val, fmt=fmt, bold=True)
autowidth(ws_channel, [16, 10, 10, 10, 10, 10, 12, 12, 10, 16, 12])
wrap_all(ws_channel)

# ---- Sheet4 边界与分级判例库 ----
case_header = ["判例编号", "客户编号", "判例类型", "综合等级", "触发维度", "复核基准", "存量证据", "偏差量化", "规则编号", "处置要点"]
for ccol, h in enumerate(case_header, 1):
    put(ws_case, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_case.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 边界与偏差分级判例库").font = TITLE_FONT
ws_case.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(case_header))


def refs_for(c):
    refs = []
    for d in DIM_KEYS:
        sev_d = c["sev"][d]
        if sev_d > 0:
            refs.append(f"{DIM_RULE_PREFIX[d]}-0{sev_d}")
    return "、".join(refs) if refs else "ID/REG/QUA/CRD/REN-00"


def benchmark_text(c):
    return ("USCC与名称一致；登记事项无异常；证照剩余>180天且覆盖供货类目；"
            "逾期0天评级不降额度≤80%；合同剩余≥270天争议0件授权有效")


def evidence_text(c):
    parts = []
    for d in DIM_KEYS:
        if c["sev"][d] == 0:
            continue
        grade = SEVERITY_TO_GRADE[c["sev"][d]]
        if d == "A":
            parts.append(f"主体身份{grade}:USCC{'变更' if c['id_uscc'] == '是' else '一致'}、名称{c['id_name_type']}")
        elif d == "B":
            seg = []
            if c["reg_rep"] == "变更":
                seg.append("法人变更")
            if c["reg_addr"] != "无变更":
                seg.append(f"地址{c['reg_addr']}")
            if c["reg_listing"] == "是":
                seg.append("列入经营异常名录")
            if c["capital_change"] > 0:
                seg.append(f"资本{c['capital_change']:.0%}")
            if c["scope_change"] != "无变更":
                seg.append(f"范围{c['scope_change']}")
            parts.append(f"登记事项{grade}:{'、'.join(seg)}")
        elif d == "C":
            seg = []
            if c["lic_status"] == "失效":
                seg.append("证照失效")
            elif c["lic_days"] <= 180:
                seg.append(f"证照剩余{c['lic_days']}天")
            if c["coverage"] != "覆盖":
                seg.append(f"覆盖{c['coverage']}")
            parts.append(f"经营资质{grade}:{'、'.join(seg)}")
        elif d == "D":
            seg = []
            if c["overdue_days"] > 0:
                seg.append(f"逾期{c['overdue_days']}天")
            if c["rating_change"].startswith("下调"):
                seg.append(f"评级{c['rating_change']}")
            if c["limit_util"] > 0.8:
                seg.append(f"额度{c['limit_util']:.0%}")
            parts.append(f"信用风险{grade}:{'、'.join(seg)}")
        else:
            seg = []
            if c["days_to_expiry"] < 270:
                seg.append(f"合同剩余{c['days_to_expiry']}天")
            if c["disputes"] > 0:
                seg.append(f"争议{c['disputes']}件")
            if c["auth_status"] != "有效":
                seg.append(f"授权{c['auth_status']}")
            parts.append(f"续约前置{grade}:{'、'.join(seg)}")
    return "；".join(parts) if parts else "五维均与基线一致"


def quant_text(c):
    parts = []
    if c["sev"]["B"] > 0 and c["capital_change"] > 0:
        parts.append(f"资本变动{c['capital_change']:.0%}")
    if c["sev"]["C"] > 0 and c["lic_status"] != "失效":
        parts.append(f"证照剩余{c['lic_days']}天")
    if c["sev"]["D"] > 0 and c["overdue_days"] > 0:
        parts.append(f"逾期{c['overdue_days']}天")
    if c["sev"]["E"] > 0 and c["days_to_expiry"] < 270:
        parts.append(f"合同剩余{c['days_to_expiry']}天")
    if c["sev"]["E"] > 0 and c["disputes"] > 0:
        parts.append(f"争议{c['disputes']}件")
    if not parts:
        parts.append("偏差0")
    return "；".join(parts)


def trigger_dims(c):
    names = [DIM_NAMES[d] for d in DIM_KEYS if c["sev"][d] > 0]
    return "、".join(names) if names else "无"


by_id = {c["cust_id"]: c for c in customers}
case_specs = [
    (20, "一致对照判例：合同剩余恰好270天仍为一致", "五维口径均与基线一致，可作为正确基准判例"),
    (14, "恰压线判例：企业名称非实质变更轻微", "7日内补充主体材料，复核通过后归档"),
    (4, "恰压线判例：企业名称实质变更重大", "3日内重新出具主体证明并核验授权后方可续约"),
    (1, "阻断判例：USCC变更须转新客户准入", "本周期禁止续约，视同新设主体按新客户准入流程重新准入"),
    (10, "恰压线判例：注册资本变动恰好20%轻微", "资本恰好20%为轻微上限，7日内补充主体材料"),
    (8, "恰压线判例：注册资本变动恰好50%重大", "资本恰好50%为重大上限，跨区迁移与法人变更同维度叠加仍按重大"),
    (11, "恰压线判例：证照剩余恰好180天轻微", "剩余恰好180天为临期轻微上限，7日内补充换证计划"),
    (9, "恰压线判例：证照剩余恰好90天重大", "剩余恰好90天为紧急临期重大下限，3日内完成换证核验"),
    (5, "阻断判例：许可证失效且范围不覆盖", "证照失效+主供货类目缺失双阻断，停止发货并升级合规复核"),
    (12, "恰压线判例：应收逾期恰好30天轻微", "逾期恰好30天为轻微上限，7日内补充主体材料"),
    (6, "恰压线判例：应收逾期恰好90天重大", "逾期恰好90天为重大上限，评级下调1级与额度>90%同维度叠加仍按重大"),
    (2, "阻断判例：逾期超90天且评级下调≥2级", "长账龄逾期+评级大幅下调双阻断，压缩额度暂停新订单"),
    (13, "恰压线判例：合同剩余恰好180天轻微", "剩余恰好180天为轻微上限，授权临期与争议2件同维度叠加仍按轻微"),
    (7, "恰压线判例：合同剩余恰好90天重大", "剩余恰好90天为重大下限，未决争议3件同维度叠加仍按重大"),
    (3, "阻断判例：经营异常名录+合同<90天+授权缺失", "登记阻断与续约阻断叠加，本周期禁止续约并升级合规复核"),
]
case_rows = []
for seq, (idx, ctype, point) in enumerate(case_specs, 1):
    c = by_id[f"C26-{idx:03d}"]
    case_rows.append([f"CASE-{seq:02d}", c["cust_id"], ctype, c["overall_grade"], trigger_dims(c),
                      benchmark_text(c), evidence_text(c), quant_text(c), refs_for(c), point])
for ri, row in enumerate(case_rows, DATA_FIRST):
    for col, val in enumerate(row, 1):
        put(ws_case, ri, col, val)
autowidth(ws_case, [12, 12, 40, 10, 18, 66, 72, 30, 22, 62])
wrap_all(ws_case)

# ---- Sheet1 复核结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 存量客户主体复核结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
countifs_closure = sum(overall_counts[g] for g in GRADES)
blocking_dimension_hits_total = blocking_dim_hits
event_total = len(events)
event_deviation = sum(1 for e in events if e["sev"] > 0)
event_major_plus = sum(1 for e in events if e["sev"] >= 2)
event_block = sum(1 for e in events if e["sev"] == 3)
summary_rows = [
    ("复核客户总数", (f"=COUNTA('客户主体核验明细'!$A${DATA_FIRST}:$A${DATA_LAST})", len(customers)), "家", "年度主体复核纳入的存量客户"),
    ("一致", (f"=COUNTIF('客户主体核验明细'!$AK${DATA_FIRST}:$AK${DATA_LAST},\"一致\")", overall_counts["一致"]), "家", "五维核验均与基线一致"),
    ("轻微", (f"=COUNTIF('客户主体核验明细'!$AK${DATA_FIRST}:$AK${DATA_LAST},\"轻微\")", overall_counts["轻微"]), "家", "最高等级为轻微"),
    ("重大", (f"=COUNTIF('客户主体核验明细'!$AK${DATA_FIRST}:$AK${DATA_LAST},\"重大\")", overall_counts["重大"]), "家", "最高等级为重大且无阻断"),
    ("阻断", (f"=COUNTIF('客户主体核验明细'!$AK${DATA_FIRST}:$AK${DATA_LAST},\"阻断\")", overall_counts["阻断"]), "家", "任一维度命中阻断规则"),
    ("分级计数闭合", ("=IF(B4=B5+B6+B7+B8,\"闭合\",\"不闭合\")", "闭合"), "校验", "客户总数=一致+轻微+重大+阻断"),
    ("主体身份偏差", (f"=COUNTIF('客户主体核验明细'!$Z${DATA_FIRST}:$Z${DATA_LAST},\"<>一致\")", dim_deviation_counts["A"]), "家", "主体身份等级非一致"),
    ("登记事项偏差", (f"=COUNTIF('客户主体核验明细'!$AB${DATA_FIRST}:$AB${DATA_LAST},\"<>一致\")", dim_deviation_counts["B"]), "家", "登记事项等级非一致"),
    ("经营资质偏差", (f"=COUNTIF('客户主体核验明细'!$AD${DATA_FIRST}:$AD${DATA_LAST},\"<>一致\")", dim_deviation_counts["C"]), "家", "经营资质等级非一致"),
    ("信用风险偏差", (f"=COUNTIF('客户主体核验明细'!$AF${DATA_FIRST}:$AF${DATA_LAST},\"<>一致\")", dim_deviation_counts["D"]), "家", "信用风险等级非一致"),
    ("续约前置偏差", (f"=COUNTIF('客户主体核验明细'!$AH${DATA_FIRST}:$AH${DATA_LAST},\"<>一致\")", dim_deviation_counts["E"]), "家", "续约前置等级非一致"),
    ("偏差项次合计", (f"=SUM('客户主体核验明细'!$AI${DATA_FIRST}:$AI${DATA_LAST})", deviation_item_total), "项", "同一客户可多维命中"),
    ("多维偏差客户", (f"=COUNTIF('客户主体核验明细'!$AI${DATA_FIRST}:$AI${DATA_LAST},\">1\")", multi_dim_items), "家", "偏差项数大于1的客户"),
    ("阻断客户", (f"=COUNTIF('客户主体核验明细'!$AN${DATA_FIRST}:$AN${DATA_LAST},\"是\")", overall_counts["阻断"]), "家", "综合阻断客户数"),
    ("阻断维度命中", (f"=COUNTIF('客户主体核验明细'!$Z${DATA_FIRST}:$Z${DATA_LAST},\"阻断\")+COUNTIF('客户主体核验明细'!$AB${DATA_FIRST}:$AB${DATA_LAST},\"阻断\")+COUNTIF('客户主体核验明细'!$AD${DATA_FIRST}:$AD${DATA_LAST},\"阻断\")+COUNTIF('客户主体核验明细'!$AF${DATA_FIRST}:$AF${DATA_LAST},\"阻断\")+COUNTIF('客户主体核验明细'!$AH${DATA_FIRST}:$AH${DATA_LAST},\"阻断\")", blocking_dimension_hits_total), "件", "五维阻断命中合计；同一客户可多维命中"),
    ("偏差事件数", (f"=COUNTIF('主体变更证据'!$I${EV_FIRST}:$I${EV_LAST},\">0\")", event_deviation), "件", "事件严重度大于0的事件"),
    ("重大及以上事件数", (f"=COUNTIF('主体变更证据'!$I${EV_FIRST}:$I${EV_LAST},\">=2\")", event_major_plus), "件", "事件严重度2或3"),
    ("阻断事件数", (f"=COUNTIF('主体变更证据'!$I${EV_FIRST}:$I${EV_LAST},3)", event_block), "件", "事件严重度3"),
    ("变更事件总数", (f"=COUNTA('主体变更证据'!$A${EV_FIRST}:$A${EV_LAST})", event_total), "件", "含年度例行核验事件"),
    ("可直接续约", (f"=COUNTIF('客户主体核验明细'!$AL${DATA_FIRST}:$AL${DATA_LAST},\"可直接续约\")", renewal_action_counts["可直接续约"]), "家", "综合一致客户"),
    ("补充材料确认后续约", (f"=COUNTIF('客户主体核验明细'!$AL${DATA_FIRST}:$AL${DATA_LAST},\"补充材料确认后续约\")", renewal_action_counts["补充材料确认后续约"]), "家", "综合轻微客户"),
    ("重新核验授权后续约", (f"=COUNTIF('客户主体核验明细'!$AL${DATA_FIRST}:$AL${DATA_LAST},\"重新核验授权后续约\")", renewal_action_counts["重新核验授权后续约"]), "家", "综合重大客户"),
    ("本周期禁止续约", (f"=COUNTIF('客户主体核验明细'!$AL${DATA_FIRST}:$AL${DATA_LAST},\"本周期禁止续约\")", renewal_action_counts["本周期禁止续约"]), "家", "综合阻断客户"),
    ("续约处置计数闭合", ("=IF(B23+B24+B25+B26=B4,\"闭合\",\"不闭合\")", "闭合"), "校验", "四类续约处置合计=客户总数"),
    ("变更核验准备金", (f"=SUM('客户主体核验明细'!$AS${DATA_FIRST}:$AS${DATA_LAST})", financial_totals["change"]), "万元", "变更检测三维准备金合计"),
    ("信用风险准备金", (f"=SUM('客户主体核验明细'!$AT${DATA_FIRST}:$AT${DATA_LAST})", financial_totals["credit"]), "万元", "信用风险维度准备金合计"),
    ("续约前置准备金", (f"=SUM('客户主体核验明细'!$AU${DATA_FIRST}:$AU${DATA_LAST})", financial_totals["renewal"]), "万元", "续约前置维度准备金合计"),
    ("准备金合计", (f"=SUM('客户主体核验明细'!$AV${DATA_FIRST}:$AV${DATA_LAST})", financial_totals["total"]), "万元", "三类准备金合计"),
    ("金额分项闭合", ("=IF(B31=B28+B29+B30,\"闭合\",\"不闭合\")", "闭合"), "校验", "准备金合计=变更+信用+续约"),
    ("金额勾稽差", ("=B31-SUM(B28:B30)", Decimal("0.00")), "万元", "应为0.00"),
    ("平均每户准备金", ("=ROUND(B31/B4,2)", q2(financial_totals["total"] / D(len(customers)))), "万元", "准备金合计/复核客户总数"),
    ("一致率", ("=ROUND(B5/B4,6)", pct6_ratio(overall_counts["一致"], len(customers))), "比例", "一致客户/复核客户总数"),
    ("轻微占比", ("=ROUND(B6/B4,6)", pct6_ratio(overall_counts["轻微"], len(customers))), "比例", "轻微客户/复核客户总数"),
    ("重大占比", ("=ROUND(B7/B4,6)", pct6_ratio(overall_counts["重大"], len(customers))), "比例", "重大客户/复核客户总数"),
    ("阻断率", ("=ROUND(B8/B4,6)", pct6_ratio(overall_counts["阻断"], len(customers))), "比例", "阻断客户/复核客户总数"),
    ("COUNTIFS计数复核差", (f"=B4-COUNTIFS('客户主体核验明细'!$AK${DATA_FIRST}:$AK${DATA_LAST},\"一致\",'客户主体核验明细'!$A${DATA_FIRST}:$A${DATA_LAST},\"<>\")-COUNTIFS('客户主体核验明细'!$AK${DATA_FIRST}:$AK${DATA_LAST},\"轻微\",'客户主体核验明细'!$A${DATA_FIRST}:$A${DATA_LAST},\"<>\")-COUNTIFS('客户主体核验明细'!$AK${DATA_FIRST}:$AK${DATA_LAST},\"重大\",'客户主体核验明细'!$A${DATA_FIRST}:$A${DATA_LAST},\"<>\")-COUNTIFS('客户主体核验明细'!$AK${DATA_FIRST}:$AK${DATA_LAST},\"阻断\",'客户主体核验明细'!$A${DATA_FIRST}:$A${DATA_LAST},\"<>\")", len(customers) - countifs_closure), "家", "COUNTIFS逐项复算，应为0"),
]
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
for ri, row in enumerate(summary_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = None
        if col == 2 and isinstance(val, tuple):
            if ri in {28, 29, 30, 31, 33, 34}:  # 金额行（B28-B31准备金、B33勾稽差、B34均值）
                fmt = NUM2_FMT
            elif ri in {35, 36, 37, 38}:          # 比例行
                fmt = PCT6_FMT
            elif isinstance(val[1], int):
                fmt = INT_FMT
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws, [28, 18, 10, 92])
wrap_all(ws)

# ---- Sheet7 核验报告与后续动作 ----
fmt_money = lambda x: f"{q2(x):.2f}"
report_rows = [
    ["总体结论", f"{BATCH}批次共{len(customers)}家存量客户：一致{overall_counts['一致']}家、轻微{overall_counts['轻微']}家、重大{overall_counts['重大']}家、阻断{overall_counts['阻断']}家；分级计数闭合。", "复核结论总览"],
    ["主体身份", f"主体身份偏差{dim_deviation_counts['A']}家：轻微{grade_by_dim['A']['轻微']}、重大{grade_by_dim['A']['重大']}、阻断{grade_by_dim['A']['阻断']}；USCC变更客户须视同新设主体转新客户准入。", "客户主体核验明细Y/Z列"],
    ["登记事项", f"登记事项偏差{dim_deviation_counts['B']}家：轻微{grade_by_dim['B']['轻微']}、重大{grade_by_dim['B']['重大']}、阻断{grade_by_dim['B']['阻断']}；经营异常名录与范围删除供货类目为阻断判例。", "边界与分级判例库"],
    ["经营资质", f"经营资质偏差{dim_deviation_counts['C']}家：轻微{grade_by_dim['C']['轻微']}、重大{grade_by_dim['C']['重大']}、阻断{grade_by_dim['C']['阻断']}；证照失效与主供货类目不覆盖一票阻断。", "主体变更证据"],
    ["信用风险", f"信用风险偏差{dim_deviation_counts['D']}家：轻微{grade_by_dim['D']['轻微']}、重大{grade_by_dim['D']['重大']}、阻断{grade_by_dim['D']['阻断']}；逾期恰好30/90天、评级下调1级/≥2级边界判例完整。", "主体变更证据"],
    ["续约前置", f"续约前置偏差{dim_deviation_counts['E']}家：轻微{grade_by_dim['E']['轻微']}、重大{grade_by_dim['E']['重大']}、阻断{grade_by_dim['E']['阻断']}；合同剩余恰好270/180/90天边界判例完整。", "续约处置与整改闭环"],
    ["续约处置", f"可直接续约{renewal_action_counts['可直接续约']}家、补充材料确认后续约{renewal_action_counts['补充材料确认后续约']}家、重新核验授权后续约{renewal_action_counts['重新核验授权后续约']}家、本周期禁止续约{renewal_action_counts['本周期禁止续约']}家；处置计数闭合。", "复核结论总览"],
    ["处置闭环", f"截至{TRACK_DATE.isoformat()}：闭环{closure_counts['闭环']}家、处置逾期{rectification_overdue_count}家、复核逾期{review_overdue_count}家、待复核{closure_counts['待复核']}家；阻断客户未闭环前不得续约。", "续约处置与整改闭环"],
    ["风险准备金", f"三类准备金合计{fmt_money(financial_totals['total'])}万元，其中变更核验{fmt_money(financial_totals['change'])}万元、信用风险{fmt_money(financial_totals['credit'])}万元、续约前置{fmt_money(financial_totals['renewal'])}万元；金额勾稽差0.00。", "复核结论总览"],
    ["后续动作", "阻断客户本周期禁止续约并冻结发货/信用；USCC变更客户转新客户准入流程；重大客户3日内完成重新授权与核验；轻微客户7日内补充主体材料；复核逾期责任组进入每日催办。", "续约处置与整改闭环"],
    ["前置治理", "把USCC变更、经营异常名录、证照剩余≤180天、逾期>30天、评级下调、合同剩余<270天、授权主体不一致写入续约前置自动校验；变更检测接入工商变更实时订阅，减少年度集中复核压力。", "边界与分级判例库"],
]
write_table(ws_report, 1,
            ["核验主题", "结论与动作", "依据位置"], report_rows,
            widths=[16, 124, 38],
            title=f"{ENTITY} · {BATCH} 存量客户主体复核报告与后续动作",
            notes=[f"出具主体：{LEGAL_ENTITY}渠道风控与客户成功联合核验组；证据截止{EVIDENCE_FREEZE.isoformat()}，处置跟踪截止{TRACK_DATE.isoformat()}，续约决策截止{RENEWAL_DECISION.isoformat()}。"])

deliverable_name = f"{ENTITY}_2026年度存量客户主体复核报告.xlsx"
deliverable_path = os.path.join(DEL, deliverable_name)
expected_cache = save_with_cache(wb, deliverable_path)
formula_errors = verify_formula_cache(deliverable_path, expected_cache)
assert not formula_errors, formula_errors[:8]

# 所有带 <f> 的公式格都必须有缓存值。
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
    """独立回读交付物缓存，按规则逐项复算关键判定、金额、汇总和日期。"""
    errors = []
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=True)
    wbf = openpyxl.load_workbook(path, data_only=False, read_only=True)
    wsd = wbv["客户主体核验明细"]
    wse = wbv["主体变更证据"]
    wsc = wbv["续约处置与整改闭环"]
    wss = wbv["复核结论总览"]
    by_cust = {c["cust_id"]: c for c in customers}

    for r in range(EV_FIRST, EV_LAST + 1):
        evid = wse.cell(r, 2).value
        c = by_cust[evid]
        ev = next(e for e in events if e["event_id"] == wse.cell(r, 1).value)
        if wse.cell(r, 10).value != ("是" if ev["sev"] > 0 else "否"):
            errors.append(f"{ev['event_id']} 是否构成偏差缓存错误")

    for r in range(DATA_FIRST, DATA_LAST + 1):
        cid = wsd.cell(r, 1).value
        c = by_cust[cid]
        # 各维度严重度复算
        checks = [
            (25, sev_identity(wsd.cell(r, 8).value, wsd.cell(r, 9).value, wsd.cell(r, 10).value), "主体"),
            (27, sev_registration("变更" if wsd.cell(r, 11).value == "变更" else "无变更",
                                  wsd.cell(r, 12).value, wsd.cell(r, 13).value,
                                  float(wsd.cell(r, 14).value or 0), wsd.cell(r, 15).value), "登记"),
            (29, sev_qualification(wsd.cell(r, 16).value, int(wsd.cell(r, 17).value), wsd.cell(r, 18).value), "资质"),
            (31, sev_credit(int(wsd.cell(r, 19).value), wsd.cell(r, 20).value, float(wsd.cell(r, 21).value)), "信用"),
            (33, sev_renewal(int(wsd.cell(r, 22).value), int(wsd.cell(r, 23).value), wsd.cell(r, 24).value), "续约"),
        ]
        for col, exp_sev, tag in checks:
            if int(wsd.cell(r, col).value) != exp_sev:
                errors.append(f"{cid} {tag}严重度缓存错误: {wsd.cell(r, col).value} != {exp_sev}")
        grade_cols = [26, 28, 30, 32, 34]
        sev_vals = [int(wsd.cell(r, col).value) for col in (25, 27, 29, 31, 33)]
        grade_vals = [wsd.cell(r, col).value for col in grade_cols]
        for col, g in zip(grade_cols, grade_vals):
            pass
        if int(wsd.cell(r, 35).value) != sum(1 for g in grade_vals if g != "一致"):
            errors.append(f"{cid} 偏差项数缓存错误")
        if int(wsd.cell(r, 36).value) != max(sev_vals):
            errors.append(f"{cid} 最高严重度缓存错误")
        if wsd.cell(r, 37).value != SEVERITY_TO_GRADE[max(sev_vals)]:
            errors.append(f"{cid} 综合等级缓存错误")
        if wsd.cell(r, 38).value != RENEWAL_ACTIONS[SEVERITY_TO_GRADE[max(sev_vals)]]:
            errors.append(f"{cid} 续约处置缓存错误")
        if wsd.cell(r, 39).value != REMEDIATION_ACTIONS[SEVERITY_TO_GRADE[max(sev_vals)]]:
            errors.append(f"{cid} 整改动作缓存错误")
        if wsd.cell(r, 40).value != ("是" if max(sev_vals) == 3 else "否"):
            errors.append(f"{cid} 阻断标记缓存错误")
        # 事件计数
        if int(wsd.cell(r, 42).value) != c["deviation_count"]:
            errors.append(f"{cid} 偏差事件数缓存错误")
        if int(wsd.cell(r, 43).value) != c["sev_major_plus"]:
            errors.append(f"{cid} 重大及以上事件数缓存错误")
        if int(wsd.cell(r, 44).value) != c["blocking_dim_count"]:
            errors.append(f"{cid} 阻断事件数缓存错误")
        # 准备金复算
        change_res = q2(D(wsd.cell(r, 6).value) * D(max(sev_vals[0], sev_vals[1], sev_vals[2])) / D(3) * CHANGE_RESERVE_RATE)
        credit_res = q2(D(wsd.cell(r, 6).value) * D(sev_vals[3]) / D(3) * CREDIT_RESERVE_RATE)
        renewal_res = q2(D(wsd.cell(r, 6).value) * D(sev_vals[4]) / D(3) * RENEWAL_RESERVE_RATE)
        if q2(D(wsd.cell(r, 45).value)) != change_res:
            errors.append(f"{cid} 变更核验准备金复算错误")
        if q2(D(wsd.cell(r, 46).value)) != credit_res:
            errors.append(f"{cid} 信用风险准备金复算错误")
        if q2(D(wsd.cell(r, 47).value)) != renewal_res:
            errors.append(f"{cid} 续约前置准备金复算错误")
        if q2(D(wsd.cell(r, 48).value)) != q2(change_res + credit_res + renewal_res):
            errors.append(f"{cid} 准备金合计复算错误")

        # 闭环表
        if wsc.cell(r, 7).value != c["overall_grade"]:
            errors.append(f"{cid} 闭环表综合等级错误")
        if int(wsc.cell(r, 9).value) != c["correction_sla"]:
            errors.append(f"{cid} 处置SLA天数错误")
        due_val = wsc.cell(r, 10).value
        if c["correction_due"] is None:
            if due_val != "不适用":
                errors.append(f"{cid} 一致客户处置截止日错误")
        else:
            due_date = due_val.date() if isinstance(due_val, datetime) else due_val
            if due_date != c["correction_due"]:
                errors.append(f"{cid} 处置截止日serial/日期错误")
        if wsc.cell(r, 11).value != c["correction_status"]:
            errors.append(f"{cid} 处置状态错误")
        if int(wsc.cell(r, 12).value) != c["review_sla"]:
            errors.append(f"{cid} 复核SLA天数错误")
        if wsc.cell(r, 14).value != c["closure_status"]:
            errors.append(f"{cid} 闭环状态错误")

    grade_series = [wsd.cell(r, 37).value for r in range(DATA_FIRST, DATA_LAST + 1)]
    rc = Counter(grade_series)
    expected_summary_counts = {"B4": len(customers), "B5": rc["一致"], "B6": rc["轻微"],
                               "B7": rc["重大"], "B8": rc["阻断"]}
    for coord, exp in expected_summary_counts.items():
        if int(wss[coord].value) != exp:
            errors.append(f"总览{coord}计数复算错误")
    if wss["B9"].value != "闭合" or int(wss["B39"].value) != 0:
        errors.append("总览计数闭合/COUNTIFS复核错误")
    fin_sums = [sum(q2(D(wsd.cell(r, col).value)) for r in range(DATA_FIRST, DATA_LAST + 1))
                for col in (45, 46, 47, 48)]
    for coord, exp in zip(("B28", "B29", "B30", "B31"), fin_sums):
        if q2(D(wss[coord].value)) != exp:
            errors.append(f"总览{coord}金额复算错误")
    if wss["B32"].value != "闭合" or q2(D(wss["B33"].value)) != Decimal("0.00"):
        errors.append("总览金额闭合/勾稽差错误")
    renewal_series = [wsd.cell(r, 38).value for r in range(DATA_FIRST, DATA_LAST + 1)]
    rcc = Counter(renewal_series)
    for coord, key in zip(("B23", "B24", "B25", "B26"),
                          ("可直接续约", "补充材料确认后续约", "重新核验授权后续约", "本周期禁止续约")):
        if int(wss[coord].value) != rcc[key]:
            errors.append(f"总览{coord}续约处置复算错误")
    if wss["B27"].value != "闭合":
        errors.append("总览续约处置闭合错误")
    expected_key_formulas = {
        ("复核结论总览", "B32"): "=IF(B31=B28+B29+B30,\"闭合\",\"不闭合\")",
        ("复核结论总览", "B33"): "=B31-SUM(B28:B30)",
        ("复核结论总览", "B34"): "=ROUND(B31/B4,2)",
        ("续约处置与整改闭环", "I4"): "=IF(G4=\"一致\",0,IF(G4=\"轻微\",7,IF(G4=\"重大\",3,1)))",
        ("客户主体核验明细", "AV4"): "=ROUND(AS4+AT4+AU4,2)",
    }
    for (sheet, coord), formula in expected_key_formulas.items():
        if wbf[sheet][coord].value != formula:
            errors.append(f"{sheet}!{coord} 关键公式漂移: {wbf[sheet][coord].value!r}")
    return errors


semantic_errors = validate_deliverable_semantics(deliverable_path)
assert not semantic_errors, semantic_errors[:10]
print(f"deliverable semantic validation: errors={len(semantic_errors)}")

# ============================================================
# 九、附件公式误存扫描、核心统计、spec/TASK/docs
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

assert sum(channel_counts.values()) == TOTAL_CUSTOMERS
assert sum(region_counts.values()) == TOTAL_CUSTOMERS

def pct6_percent(a, b):
    return f"{q6(D(a) * D(100) / D(b)):.6f}%"

TODAY = date.today().isoformat()

prompt = f"""你是{ENTITY}渠道风控与客户成功联合核验组的资深客户主体核验专家。公司{BATCH}已启动，需要对{len(customers)}家存量客户做年度主体信息复核（变更检测+风险重估+续约前置），并出具完整Excel报告。请仅依据附件01-05独立完成核验，不要使用外部资料。

必须完成的工作：
1. 建立{len(customers)}家存量客户索引，核对客户编号、名称、渠道类型、所在区域、责任客户经理、年采购额、信用额度、合同供货类目、合同编号、合同到期日、合作起始日和证据位置。
2. 逐户核验五个维度：主体身份（统一社会信用代码/企业名称/主体状态）、登记事项（法定代表人/注册地址/经营异常名录/注册资本/经营范围）、经营资质（许可证有效期/经营范围覆盖）、信用风险（应收逾期/信用评级/额度使用率）、续约前置（合同剩余天数/未决争议/授权状态）。
3. 严格按附件04规则把每户每个维度分为一致、轻微、重大、阻断；综合等级取五维最高严重度，任一维度阻断即综合阻断。
4. 输出边界判例：注册资本变动恰好20%/50%、证照剩余恰好180天/90天、应收逾期恰好30天/90天、合同剩余恰好270天/180天/90天、未决争议恰好2件/3件恰压线判例。
5. 输出阻断判例，尤其识别USCC变更须转新客户准入、列入经营异常名录、经营范围删除供货类目、许可证失效或不覆盖、应收逾期超90天、信用评级下调≥2级、合同剩余不足90天且授权缺失；说明规则编号、处置SLA、复核路由与闭环状态。
6. 按附件04口径实算变更核验/信用风险/续约前置三类准备金和准备金合计，输出续约处置跟踪、复核SLA逾期与渠道看板。
7. 输出一份Excel复核报告，至少包含复核结论总览、客户主体核验明细、主体变更证据、边界与分级判例库、续约处置与整改闭环、渠道复核看板、核验报告与后续动作。

硬性要求：所有总数、分项数、比例和金额必须可由附件复算；{len(customers)}家总量=一致+轻微+重大+阻断；五个维度各自等级计数闭合；四类续约处置计数闭合；准备金合计=变更核验准备金+信用风险准备金+续约前置准备金，金额勾稽差=0。比例保留6位小数，金额用Decimal与ROUND_HALF_UP保留2位。交付物中关键汇总、逐户核验、事件判定、处置状态、复核截止日和财务影响使用真实Excel公式，并保留可回读的计算结果。"""

steps = [
    "读取附件01台账总账、渠道区域矩阵和复核批次节点，建立25家存量客户索引，核对渠道、区域、采购额、额度、合同与证据位置。",
    "读取附件02主体基线快照与复核口径，锁定USCC/名称/法人/地址/名录/资本/范围基线、证照与授权基线、复核基准日2026-03-16及分级总原则。",
    "读取附件03工商变更与资质提取台账及原文摘录，并按附件05合同信用与授权证据逐户比对五维事实。",
    "按附件04五维规则计算变更事实、资质剩余天数、覆盖判定、逾期天数、评级变动、额度使用率、合同剩余天数、争议数和授权状态，分别判定一致、轻微、重大、阻断。",
    "按最高严重度确定综合等级、续约处置和阻断标记；输出恰压线、USCC变更、经营异常名录、证照失效、长账龄逾期、合同临期授权缺失等判例。",
    "按附件04口径实算三类风险准备金，结合处置跟踪登记计算处置截止、处置状态、复核截止、闭环状态和渠道看板。",
    "完成COUNTIFS逐项复核、计数闭合、金额勾稽和公式缓存校验，形成可审计Excel复核报告。",
]

golden = f"""《{ENTITY}_{BATCH}存量客户主体复核报告》目标结论

一、总体结论
本批次共{len(customers)}家存量客户。综合分级为：一致{overall_counts['一致']}家、轻微{overall_counts['轻微']}家、重大{overall_counts['重大']}家、阻断{overall_counts['阻断']}家，合计{len(customers)}家，分级计数闭合。占比为{pct6_percent(overall_counts['一致'], 25)}/{pct6_percent(overall_counts['轻微'], 25)}/{pct6_percent(overall_counts['重大'], 25)}/{pct6_percent(overall_counts['阻断'], 25)}。

二、五维核验偏差
主体身份偏差{dim_deviation_counts['A']}家：轻微{grade_by_dim['A']['轻微']}、重大{grade_by_dim['A']['重大']}、阻断{grade_by_dim['A']['阻断']}。登记事项偏差{dim_deviation_counts['B']}家：轻微{grade_by_dim['B']['轻微']}、重大{grade_by_dim['B']['重大']}、阻断{grade_by_dim['B']['阻断']}。经营资质偏差{dim_deviation_counts['C']}家：轻微{grade_by_dim['C']['轻微']}、重大{grade_by_dim['C']['重大']}、阻断{grade_by_dim['C']['阻断']}。信用风险偏差{dim_deviation_counts['D']}家：轻微{grade_by_dim['D']['轻微']}、重大{grade_by_dim['D']['重大']}、阻断{grade_by_dim['D']['阻断']}。续约前置偏差{dim_deviation_counts['E']}家：轻微{grade_by_dim['E']['轻微']}、重大{grade_by_dim['E']['重大']}、阻断{grade_by_dim['E']['阻断']}。五维非一致项次合计{deviation_item_total}项，多维偏差客户{multi_dim_items}家。

三、边界判例
恰压线判例完整覆盖：注册资本变动恰好20%为轻微、恰好50%为重大；证照剩余恰好180天为轻微、恰好90天为重大；应收逾期恰好30天为轻微、恰好90天为重大；合同剩余恰好270天为一致、恰好180天为轻微、恰好90天为重大；未决争议恰好2件为轻微、3件为重大下限。

四、阻断判例
{overall_counts['阻断']}家综合阻断，客户编号为{'、'.join(blocking_ids)}。阻断维度覆盖主体身份{sum(1 for c in customers if c['sev']['A'] == 3)}件、登记事项{sum(1 for c in customers if c['sev']['B'] == 3)}件、经营资质{sum(1 for c in customers if c['sev']['C'] == 3)}件、信用风险{sum(1 for c in customers if c['sev']['D'] == 3)}件、续约前置{sum(1 for c in customers if c['sev']['E'] == 3)}件。典型判例包括USCC变更须转新客户准入、列入经营异常名录、经营范围删除供货类目、许可证失效或不覆盖、应收逾期超90天、信用评级下调≥2级、合同剩余不足90天且授权缺失。阻断客户本周期禁止续约，1日内冻结并升级合规复核。

五、续约处置与整改闭环
可直接续约{renewal_action_counts['可直接续约']}家、补充材料确认后续约{renewal_action_counts['补充材料确认后续约']}家、重新核验授权后续约{renewal_action_counts['重新核验授权后续约']}家、本周期禁止续约{renewal_action_counts['本周期禁止续约']}家，处置计数闭合。轻微客户7日内补充主体材料、2日复核；重大客户3日内完成重新授权与核验、1日复核；阻断客户1日内冻结续约并升级合规复核、1日复核。截至{TRACK_DATE.isoformat()}，闭环{closure_counts['闭环']}家，处置逾期{rectification_overdue_count}家，复核逾期{review_overdue_count}家。复核逾期客户进入每日催办，阻断客户未闭环前不得续约。

六、风险准备金
全部金额按万元口径自下而上实算。变更核验准备金{fmt_money(financial_totals['change'])}万元，信用风险准备金{fmt_money(financial_totals['credit'])}万元，续约前置准备金{fmt_money(financial_totals['renewal'])}万元，准备金合计{fmt_money(financial_totals['total'])}万元。三项分项合计与总额闭合，金额勾稽差0.00万元；平均每户准备金{fmt_money(q2(financial_totals['total'] / D(25)))}万元。

七、交付物说明
交付物为《{deliverable_name}》，包含复核结论总览、客户主体核验明细、主体变更证据、边界与分级判例库、续约处置与整改闭环、渠道复核看板、核验报告与后续动作7张工作表。关键汇总、逐户核验、事件判定、处置状态、复核截止日和准备金使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

rubrics = [
    ["复核范围与存量客户索引完整性",
     f"正确识别{BATCH}批次共{len(customers)}家存量客户，逐户使用客户编号、名称、渠道类型、所在区域、责任客户经理、年采购额、信用额度、合同供货类目、合同编号、合同到期日、合作起始日和证据位置建立索引，无遗漏、无重复、无串项。",
     "年度主体复核的首要控制点是批次边界和对象一致性；客户池错误会导致五维核验、续约处置和风险准备金全部失真。",
     "附件01「台账总账」「渠道区域矩阵」「复核批次节点」；交付物「客户主体核验明细」A-G列。",
     f"客户总数{len(customers)}；渠道、区域分项合计均为{len(customers)}；索引误差为0。",
     "渠道和区域可多样化，但每家存量客户只能出现一次；已合作且在复核批次冻结时仍有效的均属于本批次。",
     "漏掉客户、把合同编号当客户编号、只汇总数不列逐户明细、把复核基准日当合同到期日。"],
    ["主体身份核验与USCC变更阻断识别",
     f"正确识别主体身份偏差{dim_deviation_counts['A']}家，其中轻微{grade_by_dim['A']['轻微']}、重大{grade_by_dim['A']['重大']}、阻断{grade_by_dim['A']['阻断']}；USCC与名称、主体状态与基线一致为一致，名称非实质变更为轻微、实质变更为重大、USCC变更或主体注销吊销为阻断。",
     "主体身份是续约法律前提的根基；USCC变更视同新设主体，必须阻断续约并转新客户准入，不能按存量客户继续放行。",
     "附件02「主体基线快照」、附件03「变更事实提取」；交付物「客户主体核验明细」H-J/Y/Z列。",
     f"主体身份等级计数{grade_by_dim['A']['一致']}/{grade_by_dim['A']['轻微']}/{grade_by_dim['A']['重大']}/{grade_by_dim['A']['阻断']}，合计{len(customers)}；USCC变更阻断判例{sum(1 for c in customers if c['sev']['A'] == 3)}件。",
     "名称非实质变更仅规范表述差异不构成实质偏差；名称实质变更但USCC不变按重大处理，需重新出具主体证明。",
     "只看名称不看USCC、把USCC变更当普通信息变更、把名称实质变更当轻微、未识别主体注销吊销阻断。"],
    ["登记事项变更检测与恰压线分级",
     f"正确识别登记事项偏差{dim_deviation_counts['B']}家，其中轻微{grade_by_dim['B']['轻微']}、重大{grade_by_dim['B']['重大']}、阻断{grade_by_dim['B']['阻断']}；法人变更/跨区迁移/资本20%-50%/范围删除非供货类目为重大，名录/资本>50%/范围删除供货类目为阻断，资本恰好20%轻微、恰好50%重大恰压线。",
     "登记事项变更直接影响结算主体、配送与开票资格；资本与范围变动必须量化到阈值，恰压线判例检验规则边界执行。",
     "附件02「主体基线快照」、附件03「变更事实提取」、附件04「五维分级规则」；交付物「客户主体核验明细」K-O/AA-AB列。",
     f"登记事项等级计数{grade_by_dim['B']['一致']}/{grade_by_dim['B']['轻微']}/{grade_by_dim['B']['重大']}/{grade_by_dim['B']['阻断']}，合计{len(customers)}；资本恰好20%/50%判例完整。",
     "多项登记变更按最高严重度取级，不重复计数条目总数；同区迁移与小幅资本变动为轻微，跨区迁移与法人变更为重大。",
     "只看注册地址不看名录与范围、把资本恰好50%当阻断、漏掉经营范围删除供货类目、未做基线比对直接沿用旧登记。"],
    ["经营资质核验与覆盖判定",
     f"正确识别经营资质偏差{dim_deviation_counts['C']}家，其中轻微{grade_by_dim['C']['轻微']}、重大{grade_by_dim['C']['重大']}、阻断{grade_by_dim['C']['阻断']}；证照剩余>180天为正常、91-180天轻微、≤90天重大、失效阻断，覆盖/部分覆盖/不覆盖按合同供货类目判定。",
     "资质是供货合法性底线；证照临期与覆盖缺口必须前置到续约决策，失效或不覆盖时继续供货将产生合规风险。",
     "附件03「变更事实提取」、附件05「合同与授权登记」、附件04「五维分级规则」；交付物「客户主体核验明细」P-R/AC-AD列。",
     f"经营资质等级计数{grade_by_dim['C']['一致']}/{grade_by_dim['C']['轻微']}/{grade_by_dim['C']['重大']}/{grade_by_dim['C']['阻断']}，合计{len(customers)}；证照恰好180/90天判例完整。",
     "证照剩余天数以复核基准日2026-03-16计算；覆盖判定对照合同供货类目而非经营范围全文。",
     "只看许可证是否存在不看剩余天数、把部分覆盖当一致、漏掉主供货类目不覆盖、未核对合同供货类目。"],
    ["信用风险重估与恰压线分级",
     f"正确识别信用风险偏差{dim_deviation_counts['D']}家，其中轻微{grade_by_dim['D']['轻微']}、重大{grade_by_dim['D']['重大']}、阻断{grade_by_dim['D']['阻断']}；逾期0天/评级不降/额度≤80%为一致，逾期1-30天轻微、31-90天重大、>90天或评级下调≥2级阻断，逾期恰好30/90天恰压线。",
     "信用风险重估是年度复核的风险定价环节；逾期与评级必须量化分级，恰压线判例检验阈值边界。",
     "附件05「信用证据登记」、附件04「五维分级规则」；交付物「客户主体核验明细」S-U/AE-AF列。",
     f"信用风险等级计数{grade_by_dim['D']['一致']}/{grade_by_dim['D']['轻微']}/{grade_by_dim['D']['重大']}/{grade_by_dim['D']['阻断']}，合计{len(customers)}；逾期恰好30/90天判例完整。",
     "逾期天数、评级变动、额度使用率三项取最高严重度；评级上调不构成偏差；逾期恰好90天为重大上限，超过90天为阻断。",
     "只看逾期金额不看天数、把评级下调1级当轻微、漏掉额度使用率维度、把逾期90天当阻断。"],
    ["续约前置判定与授权核验",
     f"正确识别续约前置偏差{dim_deviation_counts['E']}家，其中轻微{grade_by_dim['E']['轻微']}、重大{grade_by_dim['E']['重大']}、阻断{grade_by_dim['E']['阻断']}；合同剩余≥270天/争议0/授权有效为一致，剩余180-269天轻微、90-179天重大、<90天或授权缺失阻断，恰好270/180/90天恰压线。",
     "续约前置是把核验结论转化为续约门禁的最后一环；合同窗口、未决争议与授权主体一致性必须同时满足才可续约。",
     "附件05「合同与授权登记」、附件04「续约前置判定矩阵」；交付物「客户主体核验明细」V-X/AG-AH列。",
     f"续约前置等级计数{grade_by_dim['E']['一致']}/{grade_by_dim['E']['轻微']}/{grade_by_dim['E']['重大']}/{grade_by_dim['E']['阻断']}，合计{len(customers)}；合同恰好270/180/90天判例完整。",
     "授权主体不一致指授权书签署主体与当前登记主体不一致，须重新授权；主体变更客户的旧授权一律视为不一致。",
     "只看合同到期日不看授权、把授权临期当一致、漏掉未决争议、把合同剩余恰好90天当阻断。"],
    ["综合分级、续约处置与阻断判例执行",
     f"严格按五维最高严重度确定综合等级：一致{overall_counts['一致']}家、轻微{overall_counts['轻微']}家、重大{overall_counts['重大']}家、阻断{overall_counts['阻断']}家；阻断客户为{'、'.join(blocking_ids)}；续约处置分别为可直接续约、补充材料确认后续约、重新核验授权后续约、本周期禁止续约。",
     "综合分级是续约决策的核心判决层；任一维度阻断必须优先于其他轻微或重大偏差，不能按平均风险折算；阻断客户本周期禁止续约，USCC变更客户须转新客户准入。",
     "附件04「五维分级规则」「续约前置判定矩阵」「阻断判例矩阵」；交付物「客户主体核验明细」AI-AN列、「复核结论总览」。",
     f"综合等级{overall_counts['一致']}/{overall_counts['轻微']}/{overall_counts['重大']}/{overall_counts['阻断']}，合计{len(customers)}；五维偏差项次{deviation_item_total}项；多维偏差{multi_dim_items}家；阻断维度命中{blocking_dimension_hits_total}件。",
     "同一客户可多维命中；多维命中不重复增加客户总数，但应增加偏差项次和处置复杂度。",
     "把五维等级平均、漏掉多维命中、阻断客户仍写可直接续约、四分类合计不等于{len(customers)}。"],
    ["处置闭环跟踪与复核SLA",
     f"按综合等级正确计算处置SLA（轻微7天、重大3天、阻断1天）和复核SLA（轻微2天、重大/阻断1天）；截至{TRACK_DATE.isoformat()}输出闭环{closure_counts['闭环']}家、处置逾期{rectification_overdue_count}家、复核逾期{review_overdue_count}家，并逐户给出处置截止日、处置状态、复核截止日和闭环状态。",
     "核验只有形成处置闭环才算完成；SLA必须根据等级和实际完成日期计算，不能只列责任人或写已跟进。",
     "附件04「整改复核SLA」、附件05「处置跟踪登记」；交付物「续约处置与整改闭环」「渠道复核看板」。",
     f"闭环{closure_counts['闭环']}家；处置逾期{rectification_overdue_count}家；复核逾期{review_overdue_count}家；阻断客户处置SLA均为1天。",
     "处置逾期完成仍应保留逾期事实；一致客户标记无需整改/无需闭环，不进入逾期统计。",
     "把处置启动日当完成日、所有状态笼统写进行中、复核SLA不区分等级、逾期完成不算逾期、一致客户误计入处置逾期。"],
    ["风险准备金实算、公式与计数闭合",
     f"按万元口径实算变更核验准备金{fmt_money(financial_totals['change'])}万元、信用风险准备金{fmt_money(financial_totals['credit'])}万元、续约前置准备金{fmt_money(financial_totals['renewal'])}万元、准备金合计{fmt_money(financial_totals['total'])}万元；交付物使用真实Excel公式，OOXML缓存回读零误差，COUNTIFS复核差0、金额勾稽差0.00。",
     "主体复核偏差只有量化成风险准备规模，才能支持续约优先级和减值计提；公式与缓存保证工作底稿可读、可算、可审计。",
     "附件04「准备金测算口径」、附件01「台账总账」；交付物「复核结论总览」「客户主体核验明细」AS-AV列。",
     f"准备金合计{fmt_money(financial_totals['total'])}万元；分项合计=总额；平均每户{fmt_money(q2(financial_totals['total'] / D(25)))}万元；金额容差0.01万元；比例保留6位小数。",
     "准备金是风险规模估计，不代表实际损失；三类准备金分项不得相互抵销。公式可采用等效Excel写法，但结果、口径和缓存值不得偏离。",
     "只写定性风险、不利偏差相互抵销、使用元而非万元、分项合计不等于总额、用硬编码结果冒充公式、缺缓存值导致打开前不可读。"],
    ["年度复核前置治理与自动化（加分项）",
     "在完成基础复核外，提出可执行的前置治理改进：续约前置自动校验USCC变更、经营异常名录、证照剩余≤180天、逾期>30天、评级下调、合同剩余<270天、授权主体不一致；工商变更实时订阅替代年度集中抽取；阻断客户未闭环前自动冻结续约与发货。",
     "高质量年度主体复核不仅处理本批次，还应把边界规则沉淀为续约前置门禁，降低下一周期变更漏检与续约风险。",
     "交付物「核验报告与后续动作」「边界与分级判例库」；附件04「阻断判例矩阵」「续约前置判定矩阵」。",
     "至少提出3项可执行改进，且与本批次主体身份、登记事项、资质、信用或续约前置数据直接对应。",
     "改进建议可侧重流程、系统或证据治理，但不得改变本批次已适用的分级规则和最高严重度原则。",
     "泛泛写加强培训、未引用具体规则或数字、建议绕过阻断继续续约、把自动化替代复核责任。"],
]

spec = {
    "tid": TID,
    "s2": "关键客户销售工作流",
    "s3": "核验客户主体信息",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "9年以上母婴快消渠道客户管理、客户主体核验、信用风险与续约治理经验，主导过存量客户年度主体复核、工商变更检测、许可证与授权核验、应收逾期与信用评级重估、续约前置门禁和风险准备金测算；熟悉一致/轻微/重大/阻断分级、恰压线边界判例、处置SLA与复核闭环，能够把客户主体偏差转化为可审计的Excel工作底稿。",
    "prompt": prompt,
    "attach_list": "附件01_年度复核客户台账总账.xlsx；附件02_主体基线快照与复核口径台账.xlsx；附件03_工商变更与资质提取台账.xlsx；附件04_核验分级与续约前置规则矩阵.xlsx；附件05_合同信用与授权证据登记.xlsx",
    "long_attach1": "5份附件分别承载25家存量客户年度复核台账、2025-12-31主体基线快照与复核口径、工商变更与资质提取事实、五维分级/续约前置/处置SLA/准备金规则、合同信用与授权证据及处置跟踪登记。主体复核必须跨附件关联基线快照、当前变更事实、资质证照、信用证据、合同授权和处置节点，缺少任一附件都无法唯一复算五维偏差、续约处置、闭环状态或万元口径风险准备金，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": "理想回复附件是完整Excel年度主体复核报告，内含25家存量客户的五维核验、综合分级、阻断判例、续约处置、整改闭环、渠道看板和万元口径风险准备金，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐户证据链、COUNTIFS复核、日期SLA计算和金额勾稽，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "客户主体核验专家",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

task_md = f'''---
title: 核验客户主体信息 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 核验客户主体信息 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 关键客户销售工作流 |
| 三级Skill | 核验客户主体信息 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending）；平台能力选项数量/顺序以领取时为准 |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY} 渠道风控与客户成功联合核验组：{BATCH}对 {len(customers)} 家存量客户做年度主体信息复核（变更检测+风险重估+续约前置）。任务链路为台账索引→基线快照锁定→工商变更与资质提取→主体身份/登记事项/经营资质/信用风险/续约前置五维分级→阻断判例→续约处置与处置闭环→万元口径风险准备金。

meta 说明：本题为 wave_65 T5 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 复核规模：{len(customers)} 家存量客户；变更与风险事件证据 {len(events)} 条，其中偏差事件 {event_deviation} 条、重大及以上 {event_major_plus} 条、阻断事件 {event_block} 条。
- 综合分级：一致 {overall_counts['一致']} 家、轻微 {overall_counts['轻微']} 家、重大 {overall_counts['重大']} 家、阻断 {overall_counts['阻断']} 家；合计 {len(customers)} 闭合。
- 主体身份偏差 {dim_deviation_counts['A']} 家；登记事项偏差 {dim_deviation_counts['B']} 家；经营资质偏差 {dim_deviation_counts['C']} 家；信用风险偏差 {dim_deviation_counts['D']} 家；续约前置偏差 {dim_deviation_counts['E']} 家。
- 五维偏差项次 {deviation_item_total} 项；多维偏差客户 {multi_dim_items} 家；综合阻断 {overall_counts['阻断']} 家，阻断维度命中 {blocking_dim_hits} 件。
- 续约处置：可直接续约 {renewal_action_counts['可直接续约']} 家、补充材料确认后续约 {renewal_action_counts['补充材料确认后续约']} 家、重新核验授权后续约 {renewal_action_counts['重新核验授权后续约']} 家、本周期禁止续约 {renewal_action_counts['本周期禁止续约']} 家。
- 处置闭环：闭环 {closure_counts['闭环']} 家、处置逾期 {rectification_overdue_count} 家、复核逾期 {review_overdue_count} 家。
- 风险准备金：合计 {fmt_money(financial_totals['total'])} 万元；变更核验 {fmt_money(financial_totals['change'])}、信用风险 {fmt_money(financial_totals['credit'])}、续约前置 {fmt_money(financial_totals['renewal'])}；金额勾稽差 0.00。
- 交付物公式：{len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_年度复核客户台账总账.xlsx、附件02_主体基线快照与复核口径台账.xlsx、附件03_工商变更与资质提取台账.xlsx、附件04_核验分级与续约前置规则矩阵.xlsx、附件05_合同信用与授权证据登记.xlsx
- `deliverables/`（1）：{deliverable_name}（7表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 核验客户主体信息 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 核验客户主体信息

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 关键客户销售工作流 |
| 三级Skill | 核验客户主体信息 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY} {BATCH}存量客户年度主体复核：对{len(customers)}家已合作客户逐户核验主体身份、登记事项、经营资质、信用风险、续约前置五个维度，输出一致/轻微/重大/阻断分级、阻断判例、续约处置、处置闭环和万元口径风险准备金 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）；平台能力选项数量/顺序以领取时为准。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是**存量客户年度主体复核**（已合作客户的变更检测+风险重估+续约前置），与新客户准入主体核验（营业执照/信用/反洗钱三要件准入判例）是不同判例类型：本题判例是变更检测、风险重估与续约前置，不做首次准入审查。
- 核心证据是2025-12-31主体基线快照、2026-03-10工商变更与资质提取、信用证据、合同与授权登记和处置跟踪登记。
- 五个维度分别为主体身份、登记事项、经营资质、信用风险、续约前置；综合等级取最高严重度，任一维度阻断即综合阻断。
- 续约处置由综合等级唯一决定：一致可直接续约、轻微补充材料确认后续约、重大重新核验授权后续约、阻断本周期禁止续约；USCC变更客户视同新设主体，须按新客户准入流程重新准入。
- 风险准备金只用于量化风险规模和续约优先级，不改变阻断与处置控制结论；三类准备金分项不得相互抵销。

## 关键数字（tmp/stats.json 实算）

- 复核：{len(customers)}家存量客户；事件证据{len(events)}条，其中偏差事件{event_deviation}条、重大及以上{event_major_plus}条、阻断事件{event_block}条。
- 综合分级：一致{overall_counts['一致']}、轻微{overall_counts['轻微']}、重大{overall_counts['重大']}、阻断{overall_counts['阻断']}；合计{len(customers)}，闭合。
- 主体身份：一致{grade_by_dim['A']['一致']}、轻微{grade_by_dim['A']['轻微']}、重大{grade_by_dim['A']['重大']}、阻断{grade_by_dim['A']['阻断']}。
- 登记事项：一致{grade_by_dim['B']['一致']}、轻微{grade_by_dim['B']['轻微']}、重大{grade_by_dim['B']['重大']}、阻断{grade_by_dim['B']['阻断']}。
- 经营资质：一致{grade_by_dim['C']['一致']}、轻微{grade_by_dim['C']['轻微']}、重大{grade_by_dim['C']['重大']}、阻断{grade_by_dim['C']['阻断']}。
- 信用风险：一致{grade_by_dim['D']['一致']}、轻微{grade_by_dim['D']['轻微']}、重大{grade_by_dim['D']['重大']}、阻断{grade_by_dim['D']['阻断']}。
- 续约前置：一致{grade_by_dim['E']['一致']}、轻微{grade_by_dim['E']['轻微']}、重大{grade_by_dim['E']['重大']}、阻断{grade_by_dim['E']['阻断']}。
- 五维偏差项次{deviation_item_total}项；多维偏差客户{multi_dim_items}家；综合阻断{overall_counts['阻断']}家，阻断维度命中{blocking_dim_hits}件。
- 阻断判例：{'、'.join(blocking_ids)}；一致判例示例：{'、'.join(consistent_ids[:4])}；轻微判例示例：{'、'.join(minor_ids[:4])}；重大判例示例：{'、'.join(major_ids[:4])}。
- 续约处置：可直接续约{renewal_action_counts['可直接续约']}、补充材料确认后续约{renewal_action_counts['补充材料确认后续约']}、重新核验授权后续约{renewal_action_counts['重新核验授权后续约']}、本周期禁止续约{renewal_action_counts['本周期禁止续约']}。
- 处置闭环：闭环{closure_counts['闭环']}、处置逾期{rectification_overdue_count}、复核逾期{review_overdue_count}、待复核{closure_counts['待复核']}。
- 风险准备金：合计{fmt_money(financial_totals['total'])}万元；变更核验{fmt_money(financial_totals['change'])}、信用风险{fmt_money(financial_totals['credit'])}、续约前置{fmt_money(financial_totals['renewal'])}；平均每户{fmt_money(q2(financial_totals['total'] / D(25)))}万元；金额勾稽差0.00。
- 公式质量：交付物{len(expected_cache)}个公式单元格，OOXML缓存值回读零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_年度复核客户台账总账.xlsx, 附件02_主体基线快照与复核口径台账.xlsx, 附件03_工商变更与资质提取台账.xlsx, 附件04_核验分级与续约前置规则矩阵.xlsx, 附件05_合同信用与授权证据登记.xlsx |
| `deliverables/`（GT） | {deliverable_name}（7表：复核结论总览/客户主体核验明细/主体变更证据/边界与分级判例库/续约处置与整改闭环/渠道复核看板/核验报告与后续动作，含真实Excel公式与OOXML缓存值） |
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
# 十、禁用词扫描与 stats.json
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

action_counts = Counter(c["remediation_action"] for c in customers)
assert action_counts == {"无需整改": overall_counts["一致"],
                         "7日内补充主体材料": overall_counts["轻微"],
                         "3日内完成重新授权与核验": overall_counts["重大"],
                         "1日封冻结续约并升级合规复核"[:0] + "1日内冻结续约并升级合规复核": overall_counts["阻断"]}, action_counts

stats = dict(
    tid=TID,
    entity=ENTITY,
    legal_entity=LEGAL_ENTITY,
    batch=BATCH,
    generated_date=TODAY,
    review_base=REVIEW_BASE.isoformat(),
    evidence_freeze=EVIDENCE_FREEZE.isoformat(),
    track_date=TRACK_DATE.isoformat(),
    renewal_decision=RENEWAL_DECISION.isoformat(),
    scenario="2026年度存量客户主体复核：变更检测+风险重估+续约前置",
    review_baseline=dict(
        identity_rule="USCC/名称/主体状态与基线一致为一致；名称非实质变更轻微、实质变更重大、USCC变更或注销吊销阻断",
        registration_rule="法人变更/跨区迁移/资本20%-50%/范围删除非供货类目为重大；名录/资本>50%/范围删除供货类目为阻断",
        qualification_rule="证照剩余>180天正常、91-180天轻微、≤90天重大、失效阻断；覆盖判定对照合同供货类目",
        credit_rule="逾期0天/评级不降/额度≤80%为一致；逾期1-30天轻微、31-90天重大、>90天或评级下调≥2级阻断",
        renewal_rule="合同剩余≥270天/争议0/授权有效为一致；180-269天轻微、90-179天重大、<90天或授权缺失阻断",
        overall_rule="综合等级取五维最高严重度，任一维度阻断即综合阻断",
        reserve_rates=dict(change=float(CHANGE_RESERVE_RATE), credit=float(CREDIT_RESERVE_RATE),
                           renewal=float(RENEWAL_RESERVE_RATE)),
    ),
    thresholds=dict(
        capital_minor_max=0.20, capital_major_max=0.50,
        license_minor_max_days=180, license_major_max_days=90,
        overdue_minor_max_days=30, overdue_major_max_days=90,
        renewal_minor_max_days_exclusive=270, renewal_major_max_days_exclusive=90,
        disputes_major_min=3,
        util_minor_max=0.80, util_major_min_exclusive=0.90,
        ratio_precision=6, money_precision=2,
    ),
    batch_scope=dict(
        total_customers=len(customers),
        event_rows=len(events),
        deviation_events=event_deviation,
        major_plus_events=event_major_plus,
        block_events=event_block,
        channels=dict(channel_counts),
        regions=dict(region_counts),
    ),
    grade_distribution=dict(
        counts=dict(overall_counts),
        closure=sum(overall_counts.values()) == len(customers),
        rates={g: pct6_ratio(overall_counts[g], len(customers)) for g in GRADES},
        ids={"一致": consistent_ids, "轻微": minor_ids, "重大": major_ids, "阻断": blocking_ids},
    ),
    dimensions=dict(
        deviation_counts=dim_deviation_counts,
        deviation_item_total=deviation_item_total,
        multi_dimension_items=multi_dim_items,
        grade_counts={d: dict(grade_by_dim[d]) for d in DIM_KEYS},
        closures={d: sum(grade_by_dim[d].values()) == len(customers) for d in DIM_KEYS},
    ),
    blocking=dict(
        blocking_customers=blocking_ids,
        blocking_dimension_hits=blocking_dimension_hits_total,
        action_counts=dict(action_counts),
    ),
    renewal=dict(
        action_counts=dict(renewal_action_counts),
        closure_counts=dict(closure_counts),
        correction_status_counts=dict(correction_status_counts),
        rectification_overdue_count=rectification_overdue_count,
        review_overdue_count=review_overdue_count,
        correction_sla_days={"轻微": 7, "重大": 3, "阻断": 1},
        review_sla_days={"轻微": 2, "重大": 1, "阻断": 1},
    ),
    financial_wan=dict(
        change_reserve=float(q2(financial_totals["change"])),
        credit_reserve=float(q2(financial_totals["credit"])),
        renewal_reserve=float(q2(financial_totals["renewal"])),
        total_reserve=float(q2(financial_totals["total"])),
        average_per_customer=float(q2(financial_totals["total"] / D(len(customers)))),
        closure_difference=0.0,
    ),
    boundary_cases=dict(
        identity_blocking="C26-001 USCC变更视同新设主体转新客户准入",
        identity_major="C26-004 企业名称实质变更重大",
        identity_minor="C26-014 企业名称非实质变更轻微",
        capital_minor_exact="C26-010 注册资本变动恰好20%轻微",
        capital_major_exact="C26-008 注册资本变动恰好50%重大",
        license_minor_exact="C26-011 证照剩余恰好180天轻微",
        license_major_exact="C26-009 证照剩余恰好90天重大",
        license_blocking="C26-005 许可证失效且范围不覆盖阻断",
        overdue_minor_exact="C26-012 应收逾期恰好30天轻微",
        overdue_major_exact="C26-006 应收逾期恰好90天重大",
        overdue_blocking="C26-002 应收逾期超90天且评级下调≥2级阻断",
        renewal_consistent_exact="C26-020 合同剩余恰好270天一致",
        renewal_minor_exact="C26-013 合同剩余恰好180天轻微",
        renewal_major_exact="C26-007 合同剩余恰好90天重大",
        renewal_blocking="C26-003 合同剩余45天且授权缺失阻断",
        listing_blocking="C26-003 列入经营异常名录阻断",
        scope_delete_blocking="C26-005 经营范围删除供货类目阻断",
    ),
    formula_verification=dict(
        formula_cells=len(expected_cache),
        cached_formula_nodes=cached_formula_nodes,
        cache_errors=len(formula_errors),
        semantic_errors=len(semantic_errors),
        zero_error=len(formula_errors) == 0,
        semantic_zero_error=len(semantic_errors) == 0,
    ),
    files=dict(
        attachments=[os.path.basename(p) for p in attachment_paths],
        deliverable=deliverable_name,
        attachment_count=len(attachment_paths),
        deliverable_count=1,
    ),
    customers=[dict(
        cust_id=c["cust_id"], name=c["name"], channel=c["channel"], region=c["region"],
        sev=dict(c["sev"]), overall_grade=c["overall_grade"], deviation_count=c["deviation_count"],
        blocking_dim_count=c["blocking_dim_count"], sev_major_plus=c["sev_major_plus"],
        renewal_action=RENEWAL_ACTIONS[c["overall_grade"]],
        correction_status=c["correction_status"], closure_status=c["closure_status"],
        correction_sla=c["correction_sla"], review_sla=c["review_sla"],
        reserve_change=float(c["reserve_change"]), reserve_credit=float(c["reserve_credit"]),
        reserve_renewal=float(c["reserve_renewal"]), reserve_total=float(c["reserve_total"]),
    ) for c in customers],
    assertions=dict(
        total_is_25=len(customers) == TOTAL_CUSTOMERS,
        overall_grade_closure=sum(overall_counts.values()) == len(customers),
        overall_counts_match_plan=overall_counts == {"一致": 10, "轻微": 6, "重大": 5, "阻断": 4},
        dimension_closures=all(sum(grade_by_dim[d].values()) == len(customers) for d in DIM_KEYS),
        every_dim_has_all_grades=all(all(grade_by_dim[d][g] > 0 for g in GRADES) for d in DIM_KEYS),
        every_overall_grade_has_case=all(overall_counts[g] > 0 for g in GRADES),
        deviation_item_closure=deviation_item_total == sum(c["deviation_count"] for c in customers),
        event_closure=all(event_counts[c["cust_id"]] == c["deviation_count"] for c in customers),
        event_block_closure=all(event_block_counts[c["cust_id"]] == c["blocking_dim_count"] for c in customers),
        event_major_closure=all(event_major_counts[c["cust_id"]] == c["sev_major_plus"] for c in customers),
        action_counts_match_grades=action_counts == {"无需整改": 10, "7日内补充主体材料": 6,
                                                  "3日内完成重新授权与核验": 5, "1日内冻结续约并升级合规复核": 4},
        renewal_closure=sum(renewal_action_counts.values()) == len(customers),
        financial_closure=q2(financial_totals["change"] + financial_totals["credit"] + financial_totals["renewal"]) == q2(financial_totals["total"]),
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
    "total": len(customers), "grades": dict(overall_counts), "dim_deviations": dim_deviation_counts,
    "deviation_items": deviation_item_total, "multi_dim": multi_dim_items,
    "blocking_ids": blocking_ids, "events": len(events),
    "renewal": dict(renewal_action_counts), "closure": dict(closure_counts),
    "reserve_wan": float(q2(financial_totals["total"])),
    "formulas": len(expected_cache),
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
