#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
tid=7709037414815567658 核验商品检验报告（P2，meta_hit=false）
场景：棉朵BloomBaby 品质部 2025-12-23 集中核验 8 份供应商来料检验报告
      （6品类/6供应商/8来料批次，第三方CMA机构出具，委托方=棉朵BloomBaby品质部）。
规则体系RV-01~06：要素完整性7要素 + 检验依据效力（现行/废止）+ 检测项目覆盖
      （必检项目全覆盖）+ 结果限值比对与结论一致性 + 时效（检验-到货≤90天
      且有效期120天覆盖核验日）。
判例：要素缺失(IR-2025-1211)/依据过期(IR-2025-1192)/项目缺失(IR-2025-1205、
      IR-2025-1241)/结论不符(IR-2025-1218)/时效超期(IR-2025-1230)；
      IR-2025-1223 报告有效但产品不合格（蛋白质11.6<12.0）。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。
所有关键数字由本脚本从生成数据重算写入 stats.json，不硬编码。
"""
import json
import os
import sys
from datetime import date, timedelta

sys.dont_write_bytecode = True
import openpyxl  # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import style_header, autowidth, wrap_all, write_title  # noqa: E402

TID = "7709037414815567658"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

BRAND = "棉朵BloomBaby"
CHECK_DATE = date(2025, 12, 23)          # 核验基准日
ARRIVAL_MAX_DAYS = 90                   # 检验日期距到货天数上限
REPORT_VALID_DAYS = 120                 # 检验报告有效期（检验日期起算）
ELEMENTS = ["报告编号", "委托方", "受检批次", "检验依据", "检验项目",
            "检测结果与检验结论", "签章（签章人+签章日期）"]

# ---------------- 品类必检项目与限值（附件04） ----------------
# item: (code, name, unit, ltype, limit, base_val)
# ltype: min=下限 max=上限 range=区间 nd=不得检出 qual=定性合格判定
CAT_ITEMS = {
    "纸尿裤": [
        ("DP-AS", "吸水倍率", "g/g", "min", 400, 520),
        ("DP-LK", "渗漏量", "g", "max", 30, 12),
        ("DP-RS", "回渗量", "g", "max", 2, 0.8),
        ("DP-WT", "表面湿度", "g", "max", 3, 1.6),
        ("DP-PH", "pH值", "-", "range", "5.5~8.5", 6.8),
        ("DP-BA", "细菌菌落总数", "CFU/g", "max", 1000, 320),
        ("DP-FA", "真菌菌落总数", "CFU/g", "max", 100, 45),
    ],
    "奶粉": [
        ("MF-EN", "能量", "kJ/100g", "min", 400, 438),
        ("MF-PR", "蛋白质", "g/100g", "min", 12.0, 13.5),
        ("MF-FAT", "脂肪", "g/100g", "min", 20.0, 24.8),
        ("MF-VA", "维生素A", "μgRAE/100g", "min", 300, 385),
        ("MF-VD", "维生素D", "μg/100g", "min", 1.5, 3.2),
        ("MF-BA", "细菌菌落总数", "CFU/g", "max", 10000, 850),
        ("MF-EG", "大肠菌群", "-", "nd", "不得检出", "未检出"),
    ],
    "辅食": [
        ("SP-EN", "能量", "kJ/100g", "min", 30, 52),
        ("SP-PR", "蛋白质", "g/100g", "min", 0.8, 1.2),
        ("SP-FAT", "脂肪", "g/100g", "min", 0.5, 0.9),
        ("SP-VC", "维生素C", "mg/100g", "min", 12, 18),
        ("SP-FB", "膳食纤维", "g/100g", "min", 0.5, 1.4),
        ("SP-BA", "菌落总数", "CFU/g", "max", 10000, 2400),
    ],
    "洗护": [
        ("WI-PH", "pH值", "-", "range", "4.0~8.0", 5.6),
        ("WI-BA", "细菌菌落总数", "CFU/g", "max", 200, 85),
        ("WI-EG", "大肠菌群", "-", "nd", "不得检出", "未检出"),
        ("WI-FA", "真菌菌落总数", "CFU/g", "max", 100, 32),
    ],
    "玩具": [
        ("TY-SB", "锑", "mg/kg", "max", 60, 8),
        ("TY-AS", "砷", "mg/kg", "max", 25, 3),
        ("TY-BA", "钡", "mg/kg", "max", 1000, 180),
        ("TY-CD", "镉", "mg/kg", "max", 75, 12),
        ("TY-CR", "铬", "mg/kg", "max", 60, 15),
        ("TY-PB", "铅", "mg/kg", "max", 90, 28),
        ("TY-HG", "汞", "mg/kg", "max", 75, 6),
        ("TY-SE", "硒", "mg/kg", "max", 500, 95),
        ("TY-PH", "物理机械性能", "-", "qual", "合格判定", "合格"),
        ("TY-FL", "燃烧性能", "-", "qual", "合格判定", "合格"),
    ],
    "出行装备": [
        ("SE-DY", "动态碰撞试验", "-", "qual", "合格判定", "合格"),
        ("SE-ST", "静态强度试验", "-", "qual", "合格判定", "合格"),
        ("SE-CS", "约束系统强度", "-", "qual", "合格判定", "合格"),
        ("SE-LB", "标签标识", "-", "qual", "合格判定", "合格"),
        ("SE-FL", "材料燃烧性能", "-", "qual", "合格判定", "合格"),
    ],
}
ITEM_BY_CODE = {it[0]: it for items in CAT_ITEMS.values() for it in items}

# ---------------- 供应商 / SKU / 来料批次 / 标准 / 报告 ----------------
SUPPLIERS = [
    ("SUP-01", "软舒纸品有限公司", "纸尿裤", "陈立", "合格供应商", "纸尿裤类来料按季度送检"),
    ("SUP-02", "牧野乳业股份有限公司", "奶粉", "林芳", "合格供应商", "婴配粉专项质量管控"),
    ("SUP-03", "南棠辅食科技有限公司", "辅食", "周倩", "合格供应商", "辅食罐装产品"),
    ("SUP-04", "澡澠日化有限公司", "洗护", "吴敏", "合格供应商", "婴儿湿巾类产品"),
    ("SUP-05", "积木星球玩具有限公司", "玩具", "郑凯", "合格供应商", "塑胶玩具按GB 6675系列管控"),
    ("SUP-06", "安行出行装备有限公司", "出行装备", "王浩", "合格供应商", "安全座椅按GB 27887管控"),
]
SUP = {s[0]: dict(zip(
    ["code", "name", "cat", "contact", "status", "note"], s)) for s in SUPPLIERS}

# sku -> (品名, 品类, 供应商编码)
SKUS = {
    "BB-DP-M": ("棉朵BloomBaby云感纸尿裤M码72片", "纸尿裤", "SUP-01"),
    "BB-DP-XL": ("棉朵BloomBaby夜用纸尿裤XL码56片", "纸尿裤", "SUP-01"),
    "BB-MF-3S": ("棉朵BloomBaby金装婴幼儿奶粉3段900g", "奶粉", "SUP-02"),
    "BB-MF-2S": ("棉朵BloomBaby舒适御护奶粉2段800g", "奶粉", "SUP-02"),
    "BB-SP-B": ("棉朵BloomBaby果泥吸吸果泥12月+120g", "辅食", "SUP-03"),
    "BB-WI-L": ("棉朵BloomBaby柔湿巾80抽×6包", "洗护", "SUP-04"),
    "BB-TY-R": ("棉朵BloomBaby益智积木套装48粒", "玩具", "SUP-05"),
    "BB-SE-C": ("棉朵BloomBaby安全座椅0-12岁ISOFIX", "出行装备", "SUP-06"),
}

# 来料批次：batch -> (供应商, sku, 数量, 到货日期, 仓库, 备注)
BATCHES = {
    "LB-2025-1201": ("SUP-01", "BB-DP-M", 24000, "2025-12-10", "华东仓A区", "双11后常规补货"),
    "LB-2025-1202": ("SUP-02", "BB-MF-3S", 3600, "2025-12-12", "华东仓B区", "3段奶粉季度到货"),
    "LB-2025-1203": ("SUP-03", "BB-SP-B", 18000, "2025-12-15", "华东仓C区", "果泥12月+规格"),
    "LB-2025-1204": ("SUP-04", "BB-WI-L", 9600, "2025-12-18", "华东仓A区", "柔湿巾常规到货"),
    "LB-2025-1205": ("SUP-05", "BB-TY-R", 4200, "2025-12-16", "华东仓D区", "积木套装到货"),
    "LB-2025-1206": ("SUP-02", "BB-MF-2S", 3000, "2025-12-20", "华东仓B区", "2段奶粉补货"),
    "LB-2025-1207": ("SUP-06", "BB-SE-C", 800, "2025-12-19", "华东仓D区", "安全座椅到货"),
    "LB-2025-1208": ("SUP-01", "BB-DP-XL", 15000, "2025-12-22", "华东仓A区", "夜用纸尿裤到货"),
}
BATCH = {b: dict(zip(
    ["batch", "sup", "sku", "qty", "arrival", "wh", "note"], (b,) + v))
    for b, v in BATCHES.items()}

# 标准效期（附件05）：code -> (名称, 状态, 发布/实施日期, 废止日期, 替代标准)
STANDARDS = {
    "GB/T 28004-2011": ("一次性使用卫生用品 婴儿纸尿裤", "现行有效", "2012-05-01", "—", "—"),
    "GB 10765-2021": ("食品安全国家标准 婴幼儿配方乳粉", "现行有效", "2023-03-16", "—", "—"),
    "GB 10765-2010": ("食品安全国家标准 婴幼儿配方乳粉", "已废止", "2012-04-25", "2023-03-16", "GB 10765-2021"),
    "GB 10769-2021": ("食品安全国家标准 婴幼儿罐装食品", "现行有效", "2022-04-06", "—", "—"),
    "GB/T 27728-2011": ("一次性使用卫生用品 婴儿湿巾", "现行有效", "2012-05-01", "—", "—"),
    "GB 6675.2-2014": ("玩具安全 第2部分：机械与物理性能", "现行有效", "2016-01-01", "—", "—"),
    "GB 27887-2014": ("机动车儿童乘员用约束系统", "现行有效", "2015-07-01", "—", "—"),
}
# 品类 -> 适用标准编号（现行版）
CAT_STD = {"纸尿裤": "GB/T 28004-2011", "奶粉": "GB 10765-2021", "辅食": "GB 10769-2021",
           "洗护": "GB/T 27728-2011", "玩具": "GB 6675.2-2014", "出行装备": "GB 27887-2014"}

# 检验报告（附件03）：no -> dict
# tested: 'ALL' 或缺测项目code列表（从必检项中剔除）
REPORTS = [
    {"no": "IR-2025-1187", "batch": "LB-2025-1201", "lab": "华衡检测技术有限公司",
     "basis": "GB/T 28004-2011", "missing": [], "declared": "合格",
     "test": "2025-09-20", "sign": "2025-09-22", "signer": "王倩"},
    {"no": "IR-2025-1192", "batch": "LB-2025-1202", "lab": "精测计量检测集团有限公司",
     "basis": "GB 10765-2010", "missing": [], "declared": "合格",
     "test": "2025-10-08", "sign": "2025-10-10", "signer": "李强"},
    {"no": "IR-2025-1205", "batch": "LB-2025-1203", "lab": "安谱质量检验有限公司",
     "basis": "GB 10769-2021", "missing": ["SP-VC"], "declared": "合格",
     "test": "2025-11-02", "sign": "2025-11-04", "signer": "赵敏"},
    {"no": "IR-2025-1211", "batch": "LB-2025-1204", "lab": "华衡检测技术有限公司",
     "basis": "GB/T 27728-2011", "missing": [], "declared": "合格",
     "test": "2025-10-25", "sign": None, "signer": "王倩"},
    {"no": "IR-2025-1218", "batch": "LB-2025-1205", "lab": "精测计量检测集团有限公司",
     "basis": "GB 6675.2-2014", "missing": [], "declared": "合格",
     "test": "2025-09-28", "sign": "2025-09-30", "signer": "李强"},
    {"no": "IR-2025-1223", "batch": "LB-2025-1206", "lab": "安谱质量检验有限公司",
     "basis": "GB 10765-2021", "missing": [], "declared": "不合格",
     "test": "2025-11-20", "sign": "2025-11-21", "signer": "赵敏"},
    {"no": "IR-2025-1230", "batch": "LB-2025-1207", "lab": "华衡检测技术有限公司",
     "basis": "GB 27887-2014", "missing": [], "declared": "合格",
     "test": "2025-08-15", "sign": "2025-08-18", "signer": "王倩"},
    {"no": "IR-2025-1241", "batch": "LB-2025-1208", "lab": "精测计量检测集团有限公司",
     "basis": "GB/T 28004-2011", "missing": ["DP-FA"], "declared": "合格",
     "test": "2025-11-25", "sign": "2025-11-26", "signer": "李强"},
]
RPT = {r["no"]: r for r in REPORTS}
RPT_ORDER = [r["no"] for r in REPORTS]

# 检测结果覆写：{(sku, item_code): value}（默认取 CAT_ITEMS base_val）
VAL_OVERRIDE = {
    ("BB-DP-XL", "DP-AS"): 488, ("BB-DP-XL", "DP-LK"): 15, ("BB-DP-XL", "DP-RS"): 1.0,
    ("BB-DP-XL", "DP-WT"): 1.8, ("BB-DP-XL", "DP-PH"): 7.0, ("BB-DP-XL", "DP-BA"): 380,
    ("BB-DP-XL", "DP-FA"): 58,
    ("BB-MF-2S", "MF-EN"): 441, ("BB-MF-2S", "MF-PR"): 11.6, ("BB-MF-2S", "MF-FAT"): 25.5,
    ("BB-MF-2S", "MF-VA"): 390, ("BB-MF-2S", "MF-VD"): 3.1, ("BB-MF-2S", "MF-BA"): 980,
    ("BB-MF-2S", "MF-EG"): "未检出",
    ("BB-TY-R", "TY-PB"): 95,
}


def _d(s):
    return date.fromisoformat(s) if s else None


def item_judge(ltype, limit, val):
    """单项判定：合格/不合格。"""
    if ltype == "min":
        return "合格" if float(val) >= float(limit) - 1e-9 else "不合格"
    if ltype == "max":
        return "合格" if float(val) <= float(limit) + 1e-9 else "不合格"
    if ltype == "range":
        lo, hi = [float(x) for x in str(limit).split("~")]
        return "合格" if lo - 1e-9 <= float(val) <= hi + 1e-9 else "不合格"
    if ltype == "nd":
        return "合格" if val == "未检出" else "不合格"
    if ltype == "qual":
        return "合格" if val == "合格" else "不合格"
    raise ValueError(ltype)


def limit_text(ltype, limit):
    if ltype == "min":
        return f"≥{limit}"
    if ltype == "max":
        return f"≤{limit}"
    if ltype == "range":
        return f"{limit}"
    if ltype == "nd":
        return "不得检出"
    if ltype == "qual":
        return "合格判定"
    return str(limit)


def report_items(r):
    """返回该报告已测项目明细 [(item_tuple, value, judgment), ...] 与缺测code列表。"""
    sku = BATCH[r["batch"]]["sku"]
    cat = SKUS[sku][1]
    req = CAT_ITEMS[cat]
    tested, missing = [], []
    for it in req:
        if it[0] in r["missing"]:
            missing.append(it[0])
            continue
        val = VAL_OVERRIDE.get((sku, it[0]), it[5])
        tested.append((it, val, item_judge(it[3], it[4], val)))
    return cat, tested, missing, req


def eval_report(r):
    """五项核查 + 判例 + 产品判定 + 处置。返回 dict。"""
    batch = BATCH[r["batch"]]
    sku = batch["sku"]
    cat = SKUS[sku][1]
    arrival = _d(batch["arrival"])
    test_d = _d(r["test"])
    sign_d = _d(r["sign"])
    cat_name, tested, missing, req = report_items(r)
    # RV-01 要素完整性：7要素；签章=签章人+签章日期双要素
    elem_missing = []
    if not r["sign"]:
        elem_missing.append("签章日期")
    complete_ok = len(elem_missing) == 0
    # RV-02 依据效力
    basis_status = STANDARDS.get(r["basis"], (None, "未知",))[1]
    basis_ok = basis_status == "现行有效"
    # RV-03 项目覆盖
    cover_ok = len(missing) == 0
    # RV-04 结果与结论一致性
    bad_items = [(it[1], val) for it, val, j in tested if j == "不合格"]
    expected = "不合格" if bad_items else "合格"
    consistent = (r["declared"] == expected)
    # RV-05 时效
    interval = (arrival - test_d).days
    valid_until = test_d + timedelta(days=REPORT_VALID_DAYS)
    time_ok = (interval <= ARRIVAL_MAX_DAYS) and (valid_until >= CHECK_DATE)
    # 五项核查结论
    checks = {
        "要素完整性": "通过" if complete_ok else "不通过",
        "依据效力": "通过" if basis_ok else "不通过",
        "项目覆盖": "通过" if cover_ok else "不通过",
        "结果符合性": ("通过" if consistent else "不通过") +
                     (f"（{len(bad_items)}项不合格，结论{'一致' if consistent else '矛盾'}）" if bad_items else "（全部合格，结论一致）"),
        "时效性": "通过" if time_ok else "不通过",
    }
    verdict = "通过" if all(v.startswith("通过") for v in checks.values()) else "不通过"
    # 判例归类（按优先级取首个失败项）
    anomaly = None
    if not complete_ok:
        anomaly = "要素缺失"
    elif not basis_ok:
        anomaly = "依据过期"
    elif not cover_ok:
        anomaly = "项目缺失"
    elif not consistent:
        anomaly = "结论不符"
    elif not time_ok:
        anomaly = "时效超期"
    # 产品判定
    if verdict == "通过":
        product = "合格" if not bad_items else "不合格"
    else:
        product = "不合格" if bad_items else "待判定"
    # 处置建议
    if verdict == "通过":
        disp = "准予放行" if product == "合格" else "退回供应商（产品不合格）"
    else:
        disp = {
            "要素缺失": "报告退回补正（签章日期缺失，责任方：检测机构）",
            "依据过期": "退回供应商按现行标准GB 10765-2021重新送检",
            "项目缺失": "补测缺项后复核，合格前不予放行",
            "结论不符": "报告不予采信，按检测结果判产品不合格退回并升级供应商质量异常",
            "时效超期": "退回供应商重新送检（检验日期超有效期）",
        }[anomaly]
    return dict(no=r["no"], batch=r["batch"], sku=sku, cat=cat, supplier=batch["sup"],
                arrival=batch["arrival"], interval=interval, valid_until=valid_until.isoformat(),
                tested=tested, missing=missing, req_count=len(req), tested_count=len(tested),
                bad_items=bad_items, checks=checks, verdict=verdict, anomaly=anomaly,
                product=product, disp=disp, declared=r["declared"], expected=expected,
                basis=r["basis"], basis_status=basis_status, lab=r["lab"],
                test=r["test"], sign=r["sign"], signer=r["signer"])


EVAL = {r["no"]: eval_report(r) for r in REPORTS}


# ============ xlsx 写入辅助 ============
def new_sheet(wb, title, headers, rows, widths=None):
    ws = wb.create_sheet(title)
    write_title(ws, title, len(headers))
    for j, h in enumerate(headers, 1):
        ws.cell(row=2, column=j, value=h)
    style_header(ws, 2, len(headers))
    for i, r in enumerate(rows, 3):
        for j, v in enumerate(r, 1):
            ws.cell(row=i, column=j, value=v)
    if widths:
        autowidth(ws, widths)
    wrap_all(ws, 3)
    return ws


# ============ 附件01 来料检验核验规则与判例口径 ============
def build_att01():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ("RV-01", "报告要素完整性", "检验报告须含7要素：报告编号/委托方/受检批次/检验依据/检验项目/检测结果与检验结论/签章（签章人+签章日期）。签章要素须签章人与签章日期同时具备，缺任一要素→要素缺失判例，核验不通过，退回补正。"),
        ("RV-02", "检验依据效力", "报告检验依据引用的标准须为现行有效版本，以附件05标准效期表为准；引用已废止或被代替版本→依据过期判例，核验不通过，须按现行有效版本重新送检。"),
        ("RV-03", "检测项目覆盖", "报告检测项目须覆盖该产品标准全部必检项目（附件04必检项目表）；缺任一必检项→项目缺失判例，核验不通过，补测合格前不予放行。"),
        ("RV-04", "结果符合性与结论一致", "每项检测结果与限值比对（下限/上限/区间/不得检出/定性五类口径）；全部合格→报告结论应为合格，任一不合格→应为不合格。结果与结论矛盾→结论不符判例，报告不予采信，按检测结果判定产品合格性并启动供应商质量异常升级。"),
        ("RV-05", "报告时效性", "检验日期距对应来料批次到货日期≤90天；且检验报告有效期=检验日期起120天，须覆盖核验基准日2025-12-23（检验日期下限2025-08-25）。任一不满足→时效超期判例，核验不通过，重新送检。"),
        ("RV-06", "判定口径", "核验结论=通过/不通过（RV-01~05全部通过才算通过）；产品判定=合格/不合格/待判定（报告通过且结果全部合格→合格；报告通过且结果含不合格项且结论一致→不合格；报告不通过→按判例处置，检测结果已示超限的按结果判不合格）。"),
    ]
    new_sheet(wb, "核验规则总表", ["规则编号", "规则名称", "规则内容"], rules,
              [10, 18, 110])
    cases = [
        ("要素缺失", "报告编号/委托方/受检批次/检验依据/检验项目/检测结果与检验结论/签章任一要素缺失（含签章日期空缺）",
         "报告退回补正；责任方：检测机构；时限：5个工作日内补发完整报告", "检测机构"),
        ("依据过期", "检验依据引用标准为已废止/被代替版本",
         "退回供应商按现行有效版本标准重新送检；责任方：供应商+品质部；时限：收货后10个工作日内", "供应商"),
        ("项目缺失", "检测项目未覆盖产品标准全部必检项",
         "补测缺项后复核，合格前不予放行；责任方：检测机构；时限：5个工作日内补测", "检测机构"),
        ("结论不符", "检测结果含不合格项但报告结论写合格（或反向矛盾）",
         "报告不予采信，按检测结果判产品合格性；产品不合格退回供应商并启动供应商质量异常升级；责任方：品质部牵头", "品质部"),
        ("时效超期", "检验日期距到货>90天或报告有效期未覆盖核验基准日",
         "退回供应商重新送检；责任方：供应商；时限：收货后10个工作日内", "供应商"),
    ]
    new_sheet(wb, "判例分类与处置", ["判例类型", "判定条件", "处置要求", "责任方"],
              cases, [12, 55, 60, 12])
    calib = [
        ("核验结论", "通过=RV-01~05全部通过；不通过=任一规则未通过。核验结论回答'报告是否可作为放行依据'。"),
        ("产品判定", "合格=报告通过且全部实测项合格；不合格=报告通过且实测含不合格项（结论一致），或报告不通过但实测已示超限/不合格；待判定=报告不通过且实测未示不合格（须先完成处置）。"),
        ("处置建议", "放行=核验通过且产品合格；退回=产品不合格；补正/补测/复检/重新送检=按判例类型执行；结论不符另加供应商质量异常升级。"),
        ("双口径提醒", "核验结论与产品判定正交：报告有效不代表产品合格（如结论一致的不合格报告），产品合格须以有效报告+合格结果双重成立为准。"),
    ]
    new_sheet(wb, "核验结论口径", ["项目", "口径说明"], calib, [14, 110])
    wb.save(os.path.join(ATT, "附件01_来料检验核验规则与判例口径.xlsx"))


# ============ 附件02 供应商与来料批次档案 ============
def build_att02():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rows = [[s["code"], s["name"], s["cat"], s["contact"], s["status"], s["note"]]
            for s in SUP.values()]
    new_sheet(wb, "供应商档案",
              ["供应商编码", "供应商名称", "主营品类", "质量联系人", "资质状态", "备注"],
              rows, [12, 24, 10, 12, 12, 40])
    brows = []
    for b, v in BATCHES.items():
        sup = SUP[v[0]]
        brows.append([b, v[0], sup["name"], v[1], SKUS[v[1]][0], SKUS[v[1]][1],
                      v[2], v[3], v[4], v[5]])
    new_sheet(wb, "来料批次登记",
              ["来料批次号", "供应商编码", "供应商名称", "SKU", "产品名称", "品类",
               "数量", "到货日期", "收货仓库", "备注"],
              brows, [14, 12, 22, 11, 40, 10, 10, 12, 12, 24])
    srows = []
    for sku, (name, cat, sup) in SKUS.items():
        srows.append([sku, name, cat, CAT_STD[cat], SUP[sup]["name"]])
    new_sheet(wb, "SKU品类与适用标准映射",
              ["SKU", "产品名称", "品类", "适用标准编号（现行）", "供应商"],
              srows, [11, 44, 10, 20, 22])
    wb.save(os.path.join(ATT, "附件02_供应商与来料批次档案.xlsx"))


# ============ 附件03 供应商检验报告批次包 ============
def build_att03():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rows, details = [], []
    for r in REPORTS:
        e = EVAL[r["no"]]
        cat = e["cat"]
        req = CAT_ITEMS[cat]
        tested_names = "、".join(it[1] for it, _, _ in e["tested"])
        rows.append([r["no"], f"{BRAND}品质部", r["lab"], r["batch"], e["sku"],
                     SKUS[e["sku"]][0], cat, r["basis"],
                     f"共{len(e['tested'])}项：{tested_names}",
                     r["test"], r["signer"], r["sign"] or "（空缺）",
                     r["declared"], e["missing"] and "、".join(ITEM_BY_CODE[m][1] for m in e["missing"]) or "—"])
        for it, val, j in e["tested"]:
            details.append([r["no"], r["batch"], e["sku"], it[0], it[1], it[2],
                            val, limit_text(it[3], it[4]), j])
    new_sheet(wb, "报告要素登记",
              ["报告编号", "委托方", "检验机构", "受检批次", "受检产品SKU", "产品名称", "品类",
               "检验依据", "检验项目", "检验日期", "签章人", "签章日期", "检验结论", "备注"],
              rows, [13, 16, 24, 13, 11, 38, 10, 15, 60, 11, 10, 11, 10, 20])
    new_sheet(wb, "检测结果明细",
              ["报告编号", "受检批次", "受检产品SKU", "项目编号", "检测项目", "单位",
               "检测结果", "限值/判定要求", "单项判定"],
              details, [13, 13, 11, 10, 18, 10, 12, 14, 10])
    wb.save(os.path.join(ATT, "附件03_供应商检验报告批次包.xlsx"))
    return details


# ============ 附件04 产品标准必检项目与限值表 ============
def build_att04():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rows = []
    for cat, items in CAT_ITEMS.items():
        std = CAT_STD[cat]
        for it in items:
            rows.append([cat, std, STANDARDS[std][0], it[0], it[1], it[2],
                         {"min": "下限", "max": "上限", "range": "区间",
                          "nd": "不得检出", "qual": "定性判定"}[it[3]],
                         limit_text(it[3], it[4]),
                         "必检" if it[3] != "qual" else "必检（定性）"])
    new_sheet(wb, "必检项目总表",
              ["品类", "适用标准编号", "标准名称", "项目编号", "检测项目", "单位",
               "限值类型", "限值/判定要求", "必检属性"],
              rows, [10, 15, 34, 9, 16, 10, 10, 14, 12])
    cat_rows = []
    for cat in CAT_ITEMS:
        std = CAT_STD[cat]
        cat_rows.append([cat, std, STANDARDS[std][0], STANDARDS[std][1],
                         len(CAT_ITEMS[cat])])
    new_sheet(wb, "品类-标准映射",
              ["品类", "适用标准编号", "标准名称", "版本状态", "必检项目数"],
              cat_rows, [10, 15, 40, 10, 12])
    wb.save(os.path.join(ATT, "附件04_产品标准必检项目与限值表.xlsx"))


# ============ 附件05 检验依据标准效期与时效参数 ============
def build_att05():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rows = [[code, name, status, pub, abol, repl]
            for code, (name, status, pub, abol, repl) in STANDARDS.items()]
    new_sheet(wb, "标准效期总表",
              ["标准编号", "标准名称", "版本状态", "发布/实施日期", "废止日期", "替代标准"],
              rows, [15, 40, 10, 14, 14, 15])
    params = [
        ("核验基准日", "2025-12-23（品质部集中核验日）"),
        ("检验-到货间隔上限", "检验日期距对应来料批次到货日期≤90天"),
        ("检验报告有效期", "检验日期起120天，须覆盖核验基准日2025-12-23；等价检验日期下限=2025-08-25"),
        ("要素完整性口径", "7要素：报告编号/委托方/受检批次/检验依据/检验项目/检测结果与检验结论/签章（签章人+签章日期）"),
        ("依据效力口径", "以本表版本状态为准：现行有效可采信，已废止/被代替判依据过期"),
        ("补正/补检时限", "要素缺失补正5个工作日；项目缺失补测5个工作日；依据过期与时效超期重新送检收货后10个工作日内"),
        ("放行条件", "核验结论=通过且产品判定=合格→准予放行；其余按判例处置"),
    ]
    new_sheet(wb, "时效与放行参数", ["项目", "参数"], params, [18, 100])
    wb.save(os.path.join(ATT, "附件05_检验依据标准效期与时效参数.xlsx"))


# ============ 交付物 ============
def build_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    # Sheet1 核验结论总览
    rows = []
    for no in RPT_ORDER:
        e = EVAL[no]
        sup = SUP[e["supplier"]]
        rows.append([no, e["batch"], e["sku"], SKUS[e["sku"]][0], e["cat"], sup["name"],
                     e["basis"], e["checks"]["要素完整性"], e["checks"]["依据效力"],
                     e["checks"]["项目覆盖"], e["checks"]["结果符合性"], e["checks"]["时效性"],
                     e["verdict"], e["anomaly"] or "—", e["product"], e["disp"],
                     e["interval"]])
    new_sheet(wb, "核验结论总览",
              ["报告编号", "受检批次", "受检产品SKU", "产品名称", "品类", "供应商",
               "检验依据", "要素完整性", "依据效力", "项目覆盖", "结果符合性", "时效性",
               "核验结论", "异常判例", "产品判定", "处置建议", "检验-到货天数"],
              rows, [13, 13, 11, 36, 10, 20, 15, 10, 10, 10, 30, 10, 10, 10, 10, 44, 13])
    # Sheet2 要素完整性核查明细（8×7=56行）
    rows = []
    for no in RPT_ORDER:
        e = EVAL[no]
        r = RPT[no]
        for elem in ELEMENTS:
            if elem == "签章（签章人+签章日期）":
                if r["sign"]:
                    val, ok, note = f"{r['signer']} / {r['sign']}", "齐全", "—"
                else:
                    val, ok, note = f"{r['signer']} / （空缺）", "缺失", "签章日期空缺"
            elif elem == "报告编号":
                val, ok, note = no, "齐全", "—"
            elif elem == "委托方":
                val, ok, note = f"{BRAND}品质部", "齐全", "—"
            elif elem == "受检批次":
                val, ok, note = e["batch"], "齐全", "—"
            elif elem == "检验依据":
                val, ok, note = e["basis"], "齐全", "—"
            elif elem == "检验项目":
                val, ok, note = f"共{e['tested_count']}项", "齐全", "—"
            elif elem == "检测结果与检验结论":
                val, ok, note = r["declared"], "齐全", "—"
            else:
                val, ok, note = "—", "—", "—"
            rows.append([no, elem, val, ok, note])
    new_sheet(wb, "要素完整性核查明细",
              ["报告编号", "要素项", "要素内容", "是否齐全", "缺失说明"],
              rows, [13, 24, 40, 10, 20])
    # Sheet3 标准符合性比对明细
    rows = []
    for no in RPT_ORDER:
        e = EVAL[no]
        miss_txt = "、".join(ITEM_BY_CODE[m][1] for m in e["missing"]) if e["missing"] else "无"
        bad_txt = "、".join(f"{n}={v}" for n, v in e["bad_items"]) if e["bad_items"] else "无"
        rows.append([no, e["cat"], e["basis"], e["basis_status"],
                     e["tested_count"], e["req_count"], miss_txt, bad_txt,
                     e["declared"], e["expected"],
                     "一致" if e["declared"] == e["expected"] else "矛盾"])
    new_sheet(wb, "标准符合性比对明细",
              ["报告编号", "品类", "检验依据", "依据版本状态", "已测项目数", "必检项目数",
               "缺失必检项", "不合格/超限项", "报告结论", "应有结论", "结论一致性"],
              rows, [13, 10, 15, 12, 12, 12, 22, 20, 10, 10, 12])
    # Sheet4 时效核查明细
    rows = []
    for no in RPT_ORDER:
        e = EVAL[no]
        r = RPT[no]
        interval_ok = "通过" if e["interval"] <= ARRIVAL_MAX_DAYS else "不通过"
        valid_ok = "通过" if e["valid_until"] >= CHECK_DATE.isoformat() else "不通过"
        rows.append([no, r["test"], r["sign"] or "（空缺）", e["arrival"],
                     e["interval"], f"≤{ARRIVAL_MAX_DAYS}天", interval_ok,
                     e["valid_until"], f"检验+{REPORT_VALID_DAYS}天≥{CHECK_DATE.isoformat()}",
                     valid_ok, e["checks"]["时效性"]])
    new_sheet(wb, "时效核查明细",
              ["报告编号", "检验日期", "签章日期", "到货日期", "检验-到货天数", "间隔上限",
               "间隔判定", "有效期截止日", "有效期要求", "有效期判定", "时效结论"],
              rows, [13, 12, 12, 12, 14, 10, 10, 14, 26, 10, 10])
    # Sheet5 异常判例处理
    disp_owner = {
        "要素缺失": ("检测机构补正签章日期后重报", "检测机构", "5个工作日"),
        "依据过期": ("按GB 10765-2021现行版本重新送检", "供应商+品质部", "收货后10个工作日"),
        "项目缺失": ("补测缺项后复核，合格前不予放行", "检测机构", "5个工作日"),
        "结论不符": ("报告不予采信，按检测结果判产品不合格退回并启动供应商质量异常升级", "品质部牵头", "立即启动"),
        "时效超期": ("退回供应商重新送检", "供应商", "收货后10个工作日"),
    }
    rows = []
    for no in RPT_ORDER:
        e = EVAL[no]
        if e["anomaly"]:
            act, owner, ddl = disp_owner[e["anomaly"]]
            basis_txt = {
                "要素缺失": "签章要素缺签章日期（RV-01）",
                "依据过期": "GB 10765-2010已废止，被GB 10765-2021代替（RV-02）",
                "项目缺失": f"缺必检项：{'、'.join(ITEM_BY_CODE[m][1] for m in e['missing'])}（RV-03）",
                "结论不符": f"{'、'.join(n for n, _ in e['bad_items'])}不合格但结论写合格（RV-04）",
                "时效超期": f"检验-到货{e['interval']}天>90天且检验日早于有效期下限2025-08-25（RV-05）",
            }[e["anomaly"]]
            rows.append([no, e["anomaly"], basis_txt, act, owner, ddl])
    new_sheet(wb, "异常判例处理",
              ["报告编号", "判例类型", "判定依据", "处置要求", "责任方", "时限"],
              rows, [13, 10, 50, 55, 12, 14])
    # Sheet6 口径与规则说明
    notes = [
        ("核验基准日", "2025-12-23；8份报告覆盖6品类/6供应商/8来料批次"),
        ("要素完整性", "7要素=报告编号/委托方/受检批次/检验依据/检验项目/检测结果与检验结论/签章（签章人+签章日期）；IR-2025-1211签章日期空缺→要素缺失"),
        ("依据效力", "以附件05标准效期表为准；GB 10765-2010已废止（2023-03-16被GB 10765-2021代替）→IR-2025-1192依据过期"),
        ("项目覆盖", "必检项目数：纸尿裤7/奶粉7/辅食6/洗护4/玩具10/出行装备5；IR-2025-1205缺维生素C、IR-2025-1241缺真菌菌落总数→项目缺失"),
        ("结果判定", "限值五类口径：下限/上限/区间/不得检出/定性；IR-2025-1218铅=95mg/kg>90mg/kg超限、IR-2025-1223蛋白质=11.6g/100g<12.0g/100g不合格"),
        ("结论一致性", "结果含不合格项→结论应为不合格；IR-2025-1218结论写合格→结论不符判例（不予采信+按结果判不合格+异常升级）；IR-2025-1223结论一致→采信"),
        ("时效口径", "检验日期距到货≤90天且有效期120天覆盖核验日（检验日期下限2025-08-25）；IR-2025-1230检验-到货126天且检验日2025-08-15<下限→时效超期"),
        ("双口径", "核验结论（报告可否采信）与产品判定（货是否合格）正交；核验通过2份/不通过6份；产品判定合格1/不合格2/待判定5"),
        ("统计口径", "判例分布：要素缺失1/依据过期1/项目缺失2/结论不符1/时效超期1；检验-到货天数27~126天"),
    ]
    new_sheet(wb, "口径与规则说明", ["项目", "说明"], notes, [16, 110])
    wb.save(os.path.join(DEL, "供应商来料检验报告核验结论表.xlsx"))


# ============ stats.json ============
def build_stats(details):
    verdict_cnt = {"通过": 0, "不通过": 0}
    product_cnt = {"合格": 0, "不合格": 0, "待判定": 0}
    anomaly_cnt = {}
    disp_cnt = {}
    per = {}
    for no in RPT_ORDER:
        e = EVAL[no]
        verdict_cnt[e["verdict"]] += 1
        product_cnt[e["product"]] += 1
        disp_cnt[e["disp"]] = disp_cnt.get(e["disp"], 0) + 1
        if e["anomaly"]:
            anomaly_cnt[e["anomaly"]] = anomaly_cnt.get(e["anomaly"], 0) + 1
        per[no] = {
            "batch": e["batch"], "sku": e["sku"], "cat": e["cat"],
            "basis": e["basis"], "basis_status": e["basis_status"],
            "tested": e["tested_count"], "required": e["req_count"],
            "missing_items": e["missing"], "bad_items": e["bad_items"],
            "declared": e["declared"], "expected": e["expected"],
            "interval_days": e["interval"], "valid_until": e["valid_until"],
            "verdict": e["verdict"], "anomaly": e["anomaly"],
            "product": e["product"], "disp": e["disp"],
        }
    stats = {
        "tid": TID,
        "check_date": CHECK_DATE.isoformat(),
        "check_date_weekday": "周二",
        "scenario": "棉朵BloomBaby供应商来料检验报告批量核验（8份/6品类/6供应商/8批次）",
        "reports_total": len(REPORTS),
        "verdict": verdict_cnt,
        "product": product_cnt,
        "anomaly": anomaly_cnt,
        "disposition": disp_cnt,
        "timeliness": {
            "arrival_max_days": ARRIVAL_MAX_DAYS,
            "valid_days": REPORT_VALID_DAYS,
            "valid_floor": (CHECK_DATE - timedelta(days=REPORT_VALID_DAYS)).isoformat(),
            "intervals": {no: EVAL[no]["interval"] for no in RPT_ORDER},
            "fail": [no for no in RPT_ORDER
                     if EVAL[no]["interval"] > ARRIVAL_MAX_DAYS
                     or EVAL[no]["valid_until"] < CHECK_DATE.isoformat()],
        },
        "coverage": {no: f"{EVAL[no]['tested_count']}/{EVAL[no]['req_count']}" for no in RPT_ORDER},
        "element_fail": [no for no in RPT_ORDER if not RPT[no]["sign"]],
        "basis_fail": [no for no in RPT_ORDER if EVAL[no]["basis_status"] != "现行有效"],
        "conclusion_mismatch": [no for no in RPT_ORDER
                                if RPT[no]["declared"] != EVAL[no]["expected"]],
        "per_report": per,
        "item_detail_rows": len(details),
        "element_check_rows": len(REPORTS) * len(ELEMENTS),
    }
    with open(os.path.join(TMP, "stats.json"), "w") as f:
        json.dump(stats, f, ensure_ascii=False, indent=1)
    return stats


def main():
    details = build_att03()          # 先生成报告包（内部有数据）
    build_att01()
    build_att02()
    build_att04()
    build_att05()
    build_deliverable()
    stats = build_stats(details)
    print(f"{TID}: 附件5+交付物1+stats.json 完成")
    print(f"  报告{stats['reports_total']} 核验通过{stats['verdict']['通过']}/不通过{stats['verdict']['不通过']}"
          f" 判例{stats['anomaly']} 产品{stats['product']} 行项目={stats['item_detail_rows']}")


if __name__ == "__main__":
    main()
