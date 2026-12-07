#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037467600555812 入驻审批通过商家签约材料核验批次。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all

TID = "7709037467600555812"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
SIGN_DATE = date(2026, 12, 10)
BATCH_CLOSE = date(2026, 12, 31)
LICENSE_MIN_DAYS = 30
TERM_COUNT = 7
DIMENSION_COUNT = 5
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"

# ---------- input universe ----------
def uscc(idx, variant="A"):
    return f"91310000MA1K{idx:04d}X{variant}"

CATEGORY_TERMS = {
    "喂养用品": dict(commission=D("0.050"), deposit=D("50000.00"), settlement_days=15, contract_months=24, response_hours=24, return_days=7),
    "纸尿裤耗材": dict(commission=D("0.040"), deposit=D("80000.00"), settlement_days=15, contract_months=24, response_hours=24, return_days=7),
    "洗护用品": dict(commission=D("0.060"), deposit=D("50000.00"), settlement_days=15, contract_months=24, response_hours=24, return_days=7),
    "玩具早教": dict(commission=D("0.055"), deposit=D("30000.00"), settlement_days=15, contract_months=24, response_hours=24, return_days=7),
    "家居床品": dict(commission=D("0.050"), deposit=D("50000.00"), settlement_days=15, contract_months=24, response_hours=24, return_days=7),
    "婴童服饰": dict(commission=D("0.060"), deposit=D("30000.00"), settlement_days=15, contract_months=24, response_hours=24, return_days=7),
}
TERM_KEYS = ["commission", "deposit", "settlement_days", "scope", "contract_months", "response_hours", "return_days"]

def make_merchant(mid, shop, category, source_type, approval_day, license_day, onboarding_name,
                  signing_name=None, collection_name=None, boundary="常规无边界", **kw):
    idx = int(mid.split("-")[1])
    approval_date = dt(approval_day)
    base = dict(
        id=mid, shop=shop, category=category, source_type=source_type,
        approval_id=f"AP-2026-{1100+idx}", approval_date=approval_date,
        approval_valid_until=approval_date + timedelta(days=45),
        onboarding_name=onboarding_name, onboarding_uscc=uscc(idx, "A"),
        signing_name=signing_name or onboarding_name, signing_uscc=uscc(idx, "A"),
        collection_name=collection_name or (signing_name or onboarding_name), collection_uscc=uscc(idx, "A"),
        rename_evidence="无更名", license_expiry=dt(license_day),
        seal_text=(signing_name or onboarding_name), seal_clarity="清晰",
        signer_type="法定代表人", auth_status="无需", auth_until=None,
        bank_status="通过", risk_status="通过", registry_status="无",
        boundary=boundary,
    )
    terms = dict(CATEGORY_TERMS[category])
    terms["scope"] = category
    for k, v in terms.items():
        base["approved_" + k] = v
    base.update(kw)
    for k in TERM_KEYS:
        base.setdefault("contract_" + k, base["approved_" + k])
    return base

MB = []
MB.append(make_merchant("S-01","恒贝母婴用品店","喂养用品","品牌方","2026-11-03","2027-06-30","上海恒贝母婴用品有限公司"))
MB.append(make_merchant("S-02","安哺之家专营店","纸尿裤耗材","品牌方","2026-11-04","2027-01-09","上海安哺之家母婴有限公司",boundary="证照30天边界"))
MB.append(make_merchant("S-03","童语优选店","洗护用品","产业带","2026-11-05","2027-04-30","杭州童语优选电子商务有限公司"))
MB.append(make_merchant("S-04","初乳时光专营店","喂养用品","品牌方","2026-11-06","2027-03-31","杭州初乳时光母婴用品有限公司",signing_name="杭州初乳时光科技发展有限公司",rename_evidence="已提供",boundary="主体更名证据充分"))
MB.append(make_merchant("S-05","星贝母婴仓","纸尿裤耗材","产业带","2026-11-07","2027-01-08","义乌星贝母婴用品有限公司",boundary="证照29天临期"))
MB.append(make_merchant("S-06","小满婴童用品店","玩具早教","产业带","2026-11-08","2027-05-31","苏州小满婴童用品有限公司",seal_clarity="模糊",boundary="公章模糊"))
MB.append(make_merchant("S-07","禾苗亲子店","家居床品","品牌方","2026-11-09","2027-02-28","宁波禾苗亲子用品有限公司"))
MB.append(make_merchant("S-08","布谷童趣店","玩具早教","产业带","2026-11-10","2026-12-20","广州布谷童趣用品有限公司",seal_clarity="模糊",boundary="证照10天+公章模糊"))
MB.append(make_merchant("S-09","蓝湾母婴店","洗护用品","贸易商","2026-11-11","2027-07-31","上海蓝湾母婴用品有限公司",signer_type="授权代理",auth_status="过期",auth_until=dt("2026-12-01"),boundary="授权过期"))
MB.append(make_merchant("S-10","甜橙亲子用品店","家居床品","品牌方","2026-11-12","2027-08-31","南京甜橙亲子用品有限公司"))
MB.append(make_merchant("S-11","青禾婴童店","婴童服饰","品牌方","2026-11-13","2027-01-31","杭州青禾婴童用品有限公司",signing_name="杭州青禾亲子科技发展有限公司",rename_evidence="缺失",boundary="主体更名证明缺失"))
MB.append(make_merchant("S-12","沐光母婴专营店","喂养用品","贸易商","2026-11-14","2027-05-15","上海沐光母婴用品有限公司",contract_response_hours=36,contract_return_days=10,boundary="服务条款偏差"))
MB.append(make_merchant("S-13","柚宝生活用品店","纸尿裤耗材","品牌方","2026-10-26","2027-04-15","合肥柚宝生活用品有限公司",approval_valid_until=SIGN_DATE,boundary="审批有效期末日边界"))
MB.append(make_merchant("S-14","暖树亲子店","家居床品","产业带","2026-11-16","2027-06-15","成都暖树亲子用品有限公司",bank_status="待银行回执",boundary="银行回执待决"))
MB.append(make_merchant("S-15","栗子童趣店","玩具早教","产业带","2026-11-17","2027-03-15","温州栗子童趣用品有限公司",risk_status="复核中",boundary="风控复核中"))
MB.append(make_merchant("S-16","云朵喂养用品店","喂养用品","品牌方","2026-11-18","2027-02-15","广州云朵喂养用品有限公司",signing_name="广州云朵母婴科技有限公司",rename_evidence="换证中",registry_status="换证中",boundary="更名换证中"))
MB.append(make_merchant("S-17","鹿鸣母婴店","喂养用品","贸易商","2026-11-19","2027-07-15","厦门鹿鸣母婴用品有限公司",contract_commission=D("0.045"),contract_deposit=D("45000.00"),contract_settlement_days=10,boundary="核心商务条款偏差"))
MB.append(make_merchant("S-18","木棉宝贝用品店","婴童服饰","产业带","2026-11-20","2027-08-15","泉州木棉宝贝用品有限公司",signing_name="泉州木棉供应链有限公司",signing_uscc=uscc(18,"B"),collection_name="泉州木棉供应链有限公司",collection_uscc=uscc(18,"B"),seal_text="泉州木棉供应链有限公司",boundary="签约主体替换"))
MB.append(make_merchant("S-19","麦芽亲子店","家居床品","贸易商","2026-11-21","2027-05-20","青岛麦芽亲子用品有限公司",collection_name="青岛麦芽商贸有限公司",collection_uscc=uscc(19,"B"),boundary="收款主体第三方"))
MB.append(make_merchant("S-20","珊瑚母婴店","家居床品","产业带","2026-11-23","2026-12-30","佛山珊瑚母婴用品有限公司",signer_type="授权代理",auth_status="缺失",contract_commission=D("0.053"),boundary="证照20天+授权缺失+费率笔误"))

# ---------- deterministic derivation ----------
for m in MB:
    m["license_remaining_days"] = (m["license_expiry"] - SIGN_DATE).days
    m["license_status"] = "有效" if m["license_remaining_days"] >= LICENSE_MIN_DAYS else ("临期" if m["license_remaining_days"] >= 0 else "已过期")
    m["m1_pass"] = m["license_remaining_days"] >= LICENSE_MIN_DAYS
    m["license_soft"] = 1 if 0 <= m["license_remaining_days"] < LICENSE_MIN_DAYS else 0
    m["license_hard"] = 1 if m["license_remaining_days"] < 0 else 0

    m["seal_match"] = 1 if m["seal_text"] == m["signing_name"] else 0
    m["auth_ok"] = 1 if m["auth_status"] in ("无需", "有效") else 0
    m["m2_pass"] = bool(m["seal_match"] and m["seal_clarity"] == "清晰" and m["auth_ok"])
    m["seal_soft"] = 1 if m["seal_match"] and m["seal_clarity"] != "清晰" else 0
    m["auth_soft"] = 1 if not m["auth_ok"] else 0
    m["seal_hard"] = 1 if not m["seal_match"] else 0
    m["material_soft"] = m["license_soft"] + m["seal_soft"] + m["auth_soft"]
    m["material_hard"] = m["license_hard"] + m["seal_hard"]

    m["names_same"] = 1 if m["onboarding_name"] == m["signing_name"] == m["collection_name"] else 0
    m["uscc_same"] = 1 if m["onboarding_uscc"] == m["signing_uscc"] == m["collection_uscc"] else 0
    m["rename_required"] = 0 if m["names_same"] else 1
    if not m["uscc_same"]:
        m["subject_confirmed"] = 0
    elif m["names_same"]:
        m["subject_confirmed"] = 1
    else:
        m["subject_confirmed"] = 1 if m["rename_evidence"] == "已提供" else 0
    m["subject_hard"] = 1 if not m["uscc_same"] else 0
    m["subject_soft"] = 1 if m["uscc_same"] and not m["names_same"] and m["rename_evidence"] == "缺失" else 0
    m["subject_pending_info"] = 1 if m["uscc_same"] and not m["names_same"] and m["rename_evidence"] == "换证中" else 0
    m["m3_pass"] = bool(m["subject_confirmed"])
    m["signing_subject_replacement"] = 1 if m["onboarding_uscc"] != m["signing_uscc"] else 0
    m["collection_subject_exception"] = 1 if m["signing_uscc"] != m["collection_uscc"] else 0

    matches = {}
    hards = {}
    softs = {}
    for k in TERM_KEYS:
        av, cv = m["approved_" + k], m["contract_" + k]
        matches[k] = 1 if av == cv else 0
        hards[k] = 0
        softs[k] = 0
    hards["commission"] = 1 if m["contract_commission"] < m["approved_commission"] else 0
    softs["commission"] = 1 if m["contract_commission"] > m["approved_commission"] else 0
    hards["deposit"] = 1 if m["contract_deposit"] < m["approved_deposit"] else 0
    softs["deposit"] = 1 if m["contract_deposit"] > m["approved_deposit"] else 0
    hards["settlement_days"] = 1 if m["contract_settlement_days"] < m["approved_settlement_days"] else 0
    softs["settlement_days"] = 1 if m["contract_settlement_days"] > m["approved_settlement_days"] else 0
    if not matches["scope"]:
        if len(str(m["contract_scope"])) > len(str(m["approved_scope"])):
            hards["scope"] = 1
        else:
            softs["scope"] = 1
    for k in ("contract_months", "response_hours", "return_days"):
        softs[k] = 1 if not matches[k] else 0
    m["term_matches"] = matches
    m["term_hards"] = hards
    m["term_softs"] = softs
    m["term_deviation_count"] = TERM_COUNT - sum(matches.values())
    m["term_hard_count"] = sum(hards.values())
    m["term_soft_count"] = m["term_deviation_count"] - m["term_hard_count"]
    m["m4_pass"] = m["term_deviation_count"] == 0
    m["deposit_delta"] = money(m["approved_deposit"] - m["contract_deposit"])

    m["approval_valid"] = 1 if m["approval_valid_until"] >= SIGN_DATE else 0
    m["bank_pending"] = 1 if m["bank_status"] == "待银行回执" else 0
    m["bank_hard"] = 1 if m["bank_status"] == "失败" else 0
    m["risk_pending"] = 1 if m["risk_status"] == "复核中" else 0
    m["registry_pending"] = 1 if m["registry_status"] == "换证中" else 0
    m["readiness_pending"] = m["bank_pending"] + m["risk_pending"] + m["registry_pending"]
    m["readiness_hard"] = (0 if m["approval_valid"] else 1) + m["bank_hard"]
    m["m5_pass"] = bool(m["approval_valid"] and m["readiness_pending"] == 0 and m["readiness_hard"] == 0)

    m["hard_count"] = m["material_hard"] + m["subject_hard"] + m["term_hard_count"] + m["readiness_hard"]
    m["pending_count"] = m["readiness_pending"]
    m["soft_count"] = m["material_soft"] + m["subject_soft"] + m["term_soft_count"]
    if m["hard_count"] > 0:
        result = "退回"
    elif m["pending_count"] > 0:
        result = "暂缓"
    elif m["soft_count"] > 0:
        result = "补正后签"
    else:
        result = "可签"
    m["result"] = result
    m["dimension_pass"] = {"M1": m["m1_pass"], "M2": m["m2_pass"], "M3": m["m3_pass"], "M4": m["m4_pass"], "M5": m["m5_pass"]}
    m["dimension_pass_count"] = sum(1 for v in m["dimension_pass"].values() if v)
    m["failed_dimensions"] = [k for k, v in m["dimension_pass"].items() if not v]

ACTION = {
    "可签": "安排签署并归档原件",
    "补正后签": "发出补正清单，复核后排期签署",
    "暂缓": "等待外部核验完成，暂不排期",
    "退回": "退回招商审批链重新评估",
}
OWNER = {"可签": "签约专员", "补正后签": "商家管理专员", "暂缓": "平台运营经理", "退回": "招商运营专员"}
SLA = {"可签": 3, "退回": 5, "补正后签": 7, "暂缓": 10}
for m in MB:
    m["action"] = ACTION[m["result"]]
    m["owner"] = OWNER[m["result"]]
    m["sla_days"] = SLA[m["result"]]
    m["due_date"] = SIGN_DATE + timedelta(days=m["sla_days"])

RESULT_ORDER = ["可签", "补正后签", "暂缓", "退回"]
DIMENSIONS = [
    ("M1", "证照有效性", "营业执照在计划签署日剩余有效期≥30天"),
    ("M2", "公章授权有效性", "公章印文主体清晰一致，授权签署在有效状态"),
    ("M3", "主体一致性", "签约、入驻、收款主体为同一法律主体或更名证据闭合"),
    ("M4", "合同条款一致性", "7项关键合同条款与审批条件一致"),
    ("M5", "签署就绪性", "审批有效，银行、风控与工商变更无未完成阻断"),
]
CNT = Counter(m["result"] for m in MB)
DIM_PASS = {k: sum(1 for m in MB if m["dimension_pass"][k]) for k, _n, _d in DIMENSIONS}
DIM_FAIL = {k: len(MB) - DIM_PASS[k] for k, _n, _d in DIMENSIONS}
TOTAL_DIM = len(MB) * DIMENSION_COUNT
TOTAL_DIM_PASS = sum(m["dimension_pass_count"] for m in MB)
TOTAL_DIM_FAIL = TOTAL_DIM - TOTAL_DIM_PASS
PASS_COUNT_DIST = Counter(m["dimension_pass_count"] for m in MB)
TERM_EVALS = len(MB) * TERM_COUNT
TERM_DEVIATIONS = sum(m["term_deviation_count"] for m in MB)
TERM_MATCHES = TERM_EVALS - TERM_DEVIATIONS
TERM_HARD = sum(m["term_hard_count"] for m in MB)
TERM_SOFT = sum(m["term_soft_count"] for m in MB)
SOFT_TOTAL = sum(m["soft_count"] for m in MB)
HARD_TOTAL = sum(m["hard_count"] for m in MB)
PENDING_TOTAL = sum(m["pending_count"] for m in MB)
SOFT_BREAKDOWN = {
    "证照临期": sum(m["license_soft"] for m in MB),
    "公章模糊": sum(m["seal_soft"] for m in MB),
    "授权缺陷": sum(m["auth_soft"] for m in MB),
    "更名证明缺失": sum(m["subject_soft"] for m in MB),
    "合同条款软偏差": TERM_SOFT,
}
HARD_BREAKDOWN = {
    "费率下调": sum(m["term_hards"]["commission"] for m in MB),
    "保证金不足": sum(m["term_hards"]["deposit"] for m in MB),
    "结算周期缩短": sum(m["term_hards"]["settlement_days"] for m in MB),
    "签约主体替换": sum(m["signing_subject_replacement"] for m in MB),
    "收款主体异常": sum(m["collection_subject_exception"] for m in MB),
}
PENDING_BREAKDOWN = {
    "银行回执待决": sum(m["bank_pending"] for m in MB),
    "风控复核中": sum(m["risk_pending"] for m in MB),
    "工商更名换证中": sum(m["registry_pending"] for m in MB),
}
DEP_APPROVED_TOTAL = money(sum((m["approved_deposit"] for m in MB), Decimal("0.00")))
DEP_CONTRACT_TOTAL = money(sum((m["contract_deposit"] for m in MB), Decimal("0.00")))
DEP_DELTA_TOTAL = money(sum((m["deposit_delta"] for m in MB), Decimal("0.00")))
LICENSE_VALUES = [m["license_remaining_days"] for m in MB]
SOURCE_CNT = Counter(m["source_type"] for m in MB)
RENAME_CASES = [m["id"] for m in MB if m["rename_required"]]
CORRECTABLE_IDS = [m["id"] for m in MB if m["result"] == "补正后签"]
PENDING_IDS = [m["id"] for m in MB if m["result"] == "暂缓"]
RETURN_IDS = [m["id"] for m in MB if m["result"] == "退回"]

assert len(MB) == 20
assert {s: CNT[s] for s in RESULT_ORDER} == {"可签": 7, "补正后签": 7, "暂缓": 3, "退回": 3}
assert DIM_PASS == {"M1": 17, "M2": 16, "M3": 16, "M4": 17, "M5": 17}
assert (TOTAL_DIM, TOTAL_DIM_PASS, TOTAL_DIM_FAIL) == (100, 83, 17)
assert PASS_COUNT_DIST == Counter({4: 10, 5: 7, 3: 2, 2: 1})
assert (TERM_EVALS, TERM_MATCHES, TERM_DEVIATIONS, TERM_HARD, TERM_SOFT) == (140, 134, 6, 3, 3)
assert (SOFT_TOTAL, HARD_TOTAL, PENDING_TOTAL) == (11, 5, 3)
assert sum(SOFT_BREAKDOWN.values()) == SOFT_TOTAL
assert sum(HARD_BREAKDOWN.values()) == HARD_TOTAL
assert sum(PENDING_BREAKDOWN.values()) == PENDING_TOTAL
assert DEP_APPROVED_TOTAL - DEP_CONTRACT_TOTAL == DEP_DELTA_TOTAL
assert DEP_DELTA_TOTAL == Decimal("5000.00")
assert (min(LICENSE_VALUES), max(LICENSE_VALUES), sum(LICENSE_VALUES)) == (10, 264, 2601)

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, PCT2 = '0.00', '0.000000%', '#,##0', '0.00%'

def put(ws,row,col,val,fmt=None,bold=False,fill=None):
    c = ws.cell(row,col)
    if isinstance(val,tuple) and isinstance(val[0],str) and val[0].startswith("="):
        c.value = val[0]
        key = (ws.title,f"{get_column_letter(col)}{row}")
        CACHE[key] = val[1]
        EXPECT[key] = val[1]
    else:
        c.value = val
    if fmt: c.number_format = fmt
    if bold: c.font = HF if fill else Font(bold=True)
    if fill: c.fill = fill
    c.alignment = Alignment(wrap_text=True,vertical="center",horizontal="right" if fmt else "left")
    return c

def sheet_table(wb,name,title,headers,rows,widths=None,fmts=None,notes=None):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet": ws.title = name
    ws.cell(1,1,title).font = TF
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
    for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
    ws.row_dimensions[3].height = 32
    for i,row in enumerate(rows,4):
        for j,v in enumerate(row,1): put(ws,i,j,v,fmt=(fmts or {}).get(j))
    if widths: autowidth(ws,widths)
    if notes:
        for k,n in enumerate(notes,5+len(rows)):
            ws.cell(k,1,n).font = NF
            ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=len(headers))
    wrap_all(ws,1)
    ws.freeze_panes = "A4"
    return ws

def save_cached(wb,path):
    wb.save(path)
    if not CACHE: return
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rn = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("",ns)
    with zipfile.ZipFile(path) as z:
        files = {n:z.read(n) for n in z.namelist()}
    wr = ET.fromstring(files["xl/workbook.xml"])
    rel = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    targets = {}
    for e in rel:
        raw = e.attrib["Target"].lstrip("/")
        targets[e.attrib["Id"]] = raw if raw.startswith("xl/") else "xl/"+raw
    sm = {e.attrib["name"]:targets[e.attrib[f"{{{rn}}}id"]] for e in wr.iter(f"{{{ns}}}sheet")}
    byfile = {}
    for (s,coord),v in CACHE.items(): byfile.setdefault(sm[s],{})[coord] = v
    for fn,vals in byfile.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") not in vals: continue
            v = vals[c.attrib["r"]]
            if isinstance(v,str): c.attrib["t"] = "str"
            else: c.attrib.pop("t",None)
            ve = c.find(f"{{{ns}}}v")
            if ve is None: ve = ET.SubElement(c,f"{{{ns}}}v")
            ve.text = str(v) if isinstance(v,str) else repr(float(v))
        files[fn] = ET.tostring(root,encoding="utf-8",xml_declaration=True)
    with zipfile.ZipFile(path,"w",zipfile.ZIP_DEFLATED) as z:
        for n,v in files.items(): z.writestr(n,v)
    CACHE.clear()

# ---------- independent formula semantics validator ----------
class XRange:
    def __init__(self,rows): self.rows=rows; self.flat=[v for row in rows for v in row]
def flatten(value):
    if isinstance(value,XRange): return list(value.flat)
    if isinstance(value,(list,tuple)):
        out=[]
        for item in value: out.extend(flatten(item))
        return out
    return [value]
def xl_round(value,ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum,rounding=ROUND_HALF_UP))
def xcountif(rng,criteria): return sum(1 for value in flatten(rng) if value == criteria)
def xcountifs(*args):
    ranges=[flatten(x) for x in args[0::2]]; criteria=args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(values[i] == criterion for values,criterion in zip(ranges,criteria)))
def xsumif(rng,criteria,sumrng):
    values=flatten(rng); sums=flatten(sumrng)
    return sum((s for value,s in zip(values,sums) if value == criteria),0)
def xsumifs(*args):
    sumrng=flatten(args[0]); ranges=[flatten(x) for x in args[1::2]]; criteria=args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(values[i] == criterion for values,criterion in zip(ranges,criteria))),0)
def xvlookup(key,table,col_index,exact=False):
    for row in table.rows:
        if row and row[0] == key: return row[int(col_index)-1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")
def excel_text(value):
    if value is None: return ""
    if isinstance(value,bool): return "TRUE" if value else "FALSE"
    if isinstance(value,(int,float)) and float(value).is_integer(): return str(int(value))
    return str(value)
def split_concat(expr):
    parts=[]; depth=0; in_string=False; start=0; i=0
    while i < len(expr):
        ch=expr[i]
        if ch == '"':
            if in_string and i+1 < len(expr) and expr[i+1] == '"': i += 2; continue
            in_string = not in_string
        elif not in_string:
            if ch == '(': depth += 1
            elif ch == ')': depth -= 1
            elif ch == '&' and depth == 0: parts.append(expr[start:i]); start=i+1
        i += 1
    parts.append(expr[start:])
    return parts
def eval_excel_formula(formula,wb,cache,stack=(),current_sheet=None):
    expr=formula[1:].strip(); parts=split_concat(expr)
    if len(parts)>1: return ''.join(excel_text(eval_excel_expr(part,wb,cache,stack,current_sheet)) for part in parts)
    return eval_excel_expr(expr,wb,cache,stack,current_sheet)
def eval_excel_expr(expr,wb,cache,stack=(),current_sheet=None):
    literals=[]
    def hold(match): literals.append(match.group(0)); return f'__L{len(literals)-1}__'
    expr=re.sub(r'"(?:[^"]|"")*"',hold,expr)
    expr=expr.replace('_xlfn.STDEV.S','STDEV_S')
    pattern=r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet=match.group(1); first=(match.group(2) or match.group(4)).replace('$',''); last=match.group(3) or match.group(5)
        if last: return f'CELL({sheet!r},{first!r},{last.replace("$","")!r})'
        return f'CELL({sheet!r},{first!r})'
    expr=re.sub(pattern,ref,expr)
    expr=expr.replace('<>','!=')
    expr=re.sub(r'(?<![<>!])=(?!=)','==',expr)
    expr=re.sub(r'\bFALSE\b','False',expr); expr=re.sub(r'\bTRUE\b','True',expr)
    for i,literal in enumerate(literals): expr=expr.replace(f'__L{i}__',literal)
    def cell_value(sheet,address):
        sheet=sheet or current_sheet or wb.active.title; key=(sheet,address)
        if key in cache: return cache[key]
        raw=wb[sheet][address].value
        if isinstance(raw,str) and raw.startswith('='):
            if key in stack: raise ValueError('circular formula '+repr(key))
            value=eval_excel_formula(raw,wb,cache,stack+(key,),sheet); cache[key]=value; return value
        if isinstance(raw,(date,datetime)): return float(to_excel(raw))
        return raw
    def cell(sheet,address,end=None):
        sheet=sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet,c.coordinate) for c in row] for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet,address)
    def stdev_s(*args):
        values=[float(v) for v in flatten(args)]; mean=sum(values)/len(values)
        return (sum((v-mean)**2 for v in values)/(len(values)-1))**0.5
    env={'CELL':cell,'IF':lambda condition,yes,no: yes if condition else no,'IFERROR':lambda value,fallback:value,
         'AND':lambda *args: all(flatten(args)),'OR':lambda *args: any(flatten(args)),'ROUND':xl_round,
         'SUM':lambda *args: sum((float(v) for v in flatten(args)),0.0),'COUNTIF':xcountif,'COUNTIFS':xcountifs,
         'SUMIF':xsumif,'SUMIFS':xsumifs,'COUNTA':lambda *args: sum(1 for v in flatten(args) if v not in (None,'')),
         'AVERAGE':lambda *args: sum(float(v) for v in flatten(args))/len(flatten(args)),
         'MIN':lambda *args: min(flatten(args)),'MAX':lambda *args: max(flatten(args)),'STDEV_S':stdev_s,
         'ABS':abs,'VLOOKUP':xvlookup,'LEN':lambda value: len(excel_text(value))}
    return eval(expr,{'__builtins__':{}},env)
def validate_formula_semantics(wb):
    formulas=[(ws.title,c.coordinate,c.value) for ws in wb for row in ws for c in row if c.data_type=='f']
    expected_keys={(s,coord) for (s,coord) in EXPECT}; actual_keys={(s,coord) for s,coord,_ in formulas}
    assert actual_keys == expected_keys,(sorted(actual_keys-expected_keys)[:5],sorted(expected_keys-actual_keys)[:5])
    cache={}; errors=[]; max_error=0.0
    for sheet,coord,formula in formulas:
        got=eval_excel_formula(formula,wb,cache,current_sheet=sheet); expected=EXPECT[(sheet,coord)]
        if isinstance(got,str) or isinstance(expected,str):
            if got != expected: errors.append((sheet,coord,expected,got,formula))
            continue
        diff=abs(float(got)-float(expected)); max_error=max(max_error,diff)
        if diff > 1e-7: errors.append((sheet,coord,expected,got,formula))
    assert not errors,errors[:10]
    return max_error

# ---------- attachments ----------
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"核验任务书",f"{ENTITY} · 入驻审批通过商家签约材料核验任务书",["项目","内容"],[
 ["核验主体",f"{COMPANY}（平台品牌：{ENTITY}）"],["批次","2026年12月入驻审批通过商家签约材料核验批次"],["计划签署日",SIGN_DATE],["批次关闭目标",BATCH_CLOSE],
 ["对象","20家已获入驻审批通过、待签署平台合作协议的商家"],["输出","入驻审批通过商家签约材料核验报告.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,112],{3:"yyyy-mm-dd",4:"yyyy-mm-dd"})
sheet_table(wb,"五维核验规则",f"{ENTITY} · 签约材料五维核验规则",["维度","名称","执行口径"],[list(x) for x in DIMENSIONS],[12,24,100])
sheet_table(wb,"分档规则",f"{ENTITY} · 签约结论分档规则",["档位","触发条件","执行要求","优先级"],[
 ["退回","任一硬阻断：证照已过期、主体法律同一性不成立、核心商务条款偏离审批、审批失效或银行核验失败","不得签署；退回招商审批链重新评估","1"],
 ["暂缓","无硬阻断，但银行回执、风控复核或工商更名换证等外部核验未完成","不排期签署；待外部状态闭合后复核","2"],
 ["补正后签","无硬阻断和外部待决，但存在证照临期、公章模糊、授权缺失/过期、更名证明缺失或非核心条款偏差","向商家发出补正清单，复核合格后签署","3"],
 ["可签","五维核验全部通过，且无软缺陷、无待决、无硬阻断","安排签署并归档原件","4"],
],[16,72,54,10])
sheet_table(wb,"缺陷分类矩阵",f"{ENTITY} · 缺陷分类矩阵",["缺陷类型","分类","处理口径"],[
 ["证照剩余有效期不足30天且未过期","软缺陷","补正新证照或续期证明"],["证照已过期","硬阻断","退回重新审批"],["公章印文主体一致但模糊/缺章","软缺陷","重新加盖清晰公章"],
 ["公章印文主体与签约主体不一致","硬阻断","按主体异常退回"],["授权过期或缺失","软缺陷","补正授权书"],["统一社会信用代码不一致","硬阻断","主体同一性不成立"],
 ["统一社会信用代码一致但更名证明缺失","软缺陷","补正更名证明"],["工商更名换证中","外部待决","暂缓"],["费率低于审批、保证金低于审批、结算周期短于审批或类目超范围","硬阻断","退回重新审批"],
 ["响应时长、退货时效、合同期限等非核心条款不一致","软缺陷","修正合同文本"],["银行回执/风控复核未完成","外部待决","暂缓"]],[34,16,72])
wb.save(os.path.join(ATT,"附件01_签约核验任务书与分档规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"审批通过商家清单",f"{ENTITY} · 审批通过商家签约清单",["商家ID","店铺名称","类目","来源类型","审批号","审批日期","审批有效期至","入驻主体","入驻统一社会信用代码","计划签约主体","签约统一社会信用代码","收款主体","收款统一社会信用代码"],
 [[m["id"],m["shop"],m["category"],m["source_type"],m["approval_id"],m["approval_date"],m["approval_valid_until"],m["onboarding_name"],m["onboarding_uscc"],m["signing_name"],m["signing_uscc"],m["collection_name"],m["collection_uscc"]] for m in MB],
 [12,22,14,12,16,14,14,36,24,36,24,36,24],{6:"yyyy-mm-dd",7:"yyyy-mm-dd"},
 ["入驻主体来自准入审批快照；计划签约主体来自商家提交的签约首页；收款主体来自结算账户备案。三方是否一致须结合统一社会信用代码与更名证据核验。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 签约清单字段口径",["字段","说明"],[
 ["审批有效期至","审批通过后45天；计划签署日在有效期内才具备签约前提"],["来源类型","品牌方/产业带/贸易商，仅用于结构性观察，不影响分档"],["计划签约主体","合同首页与签章页拟使用的主体名称"],["收款主体","平台结算账户备案主体；不得默认与签约主体相同"],["统一社会信用代码","判断法律主体同一性的优先字段，名称差异不能单独结论"]],[24,104])
wb.save(os.path.join(ATT,"附件02_审批通过商家签约清单.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"证照公章授权台账",f"{ENTITY} · 证照、公章与授权材料台账",["商家ID","签约主体","签约统一社会信用代码","营业执照到期日","公章印文主体","公章清晰度","签署人类型","授权状态","授权有效期至","更名证据"],
 [[m["id"],m["signing_name"],m["signing_uscc"],m["license_expiry"],m["seal_text"],m["seal_clarity"],m["signer_type"],m["auth_status"],m["auth_until"],m["rename_evidence"]] for m in MB],
 [12,36,24,14,36,12,14,12,14,14],{4:"yyyy-mm-dd",9:"yyyy-mm-dd"},
 ["空白授权有效期表示法定代表人签署无需授权书，或授权缺失无有效日期；证照剩余天数须以计划签署日复算。"])
sheet_table(wb,"材料有效性口径",f"{ENTITY} · 材料有效性口径",["项目","口径"],[
 ["证照有效期","计划签署日当日距营业执照到期日须≥30天；30天为通过边界，29天及以下为临期"],["公章一致性","公章印文主体须与计划签约主体一致且印迹清晰；模糊但可辨认主体一致属于补正"],["授权有效性","授权代理签署须持有效授权书；过期或缺失属于补正"],["更名证据","主体名称不一致但统一社会信用代码一致时，须提供工商更名证明；换证中属于外部待决"]],[24,108])
wb.save(os.path.join(ATT,"附件03_证照公章与授权材料台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"合同条款对照",f"{ENTITY} · 合同条款与审批条件对照表",["商家ID","审批费率","合同费率","审批保证金","合同保证金","审批结算天数","合同结算天数","审批类目范围","合同类目范围","审批合同月数","合同合同月数","审批响应小时","合同响应小时","审批退货天数","合同退货天数"],
 [[m["id"],float(m["approved_commission"]),float(m["contract_commission"]),float(m["approved_deposit"]),float(m["contract_deposit"]),m["approved_settlement_days"],m["contract_settlement_days"],m["approved_scope"],m["contract_scope"],m["approved_contract_months"],m["contract_contract_months"],m["approved_response_hours"],m["contract_response_hours"],m["approved_return_days"],m["contract_return_days"]] for m in MB],
 [12,12,12,14,14,14,14,18,18,14,14,14,14,14,14],{2:PCT2,3:PCT2,4:NUM2,5:NUM2,6:INT,7:INT,10:INT,11:INT,12:INT,13:INT,14:INT,15:INT},
 ["金额单位为人民币元；费率、保证金、结算天数、类目范围为核心条款，响应小时、退货天数和合同期限为可修正条款。不得根据本表直接统计签约结论。"])
sheet_table(wb,"条款偏差分类",f"{ENTITY} · 条款偏差分类口径",["条款","硬偏差","软偏差"],[
 ["费率","合同费率低于审批费率","合同费率高于审批费率，视为文本笔误"],["保证金","合同保证金低于审批保证金","合同保证金高于审批保证金，视为文本笔误"],["结算天数","合同结算天数短于审批口径","合同结算天数长于审批口径"],["类目范围","合同范围超出审批范围","合同范围窄于审批范围"],["合同期限/响应小时/退货天数","不设硬偏差","与审批条件不一致即须修正"]],[20,54,54])
wb.save(os.path.join(ATT,"附件04_合同条款与审批条件对照表.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"外部核验状态",f"{ENTITY} · 签署就绪与外部核验状态",["商家ID","审批号","审批有效期至","银行账户核验","风控复核","工商变更状态","材料收件状态"],
 [[m["id"],m["approval_id"],m["approval_valid_until"],m["bank_status"],m["risk_status"],m["registry_status"],"已收件"] for m in MB],
 [12,16,14,18,14,16,14],{3:"yyyy-mm-dd"},
 ["银行账户核验待回执、风控复核中、工商更名换证中均为外部待决；待决不等同材料补正，也不等同主体硬阻断。"])
sheet_table(wb,"就绪判定口径",f"{ENTITY} · 签署就绪判定口径",["项目","口径"],[
 ["审批有效","计划签署日不晚于审批有效期至，含当日边界"],["银行核验","状态必须为通过；待银行回执为待决，失败为硬阻断"],["风控复核","状态必须为通过；复核中为待决"],["工商变更","无变更为通过；换证中为待决"],["分档优先级","退回优先于暂缓，暂缓优先于补正后签，补正后签优先于可签"]],[24,108])
wb.save(os.path.join(ATT,"附件05_签署就绪与外部核验状态.xlsx"))

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="核验结论总览"
ws.cell(1,1,f"{ENTITY} · 入驻审批通过商家签约材料核验报告").font=TF; ws.merge_cells("A1:F1")
for row,label,val,fmt in [
 (3,"计划签署日",SIGN_DATE,"yyyy-mm-dd"),(4,"批次关闭目标",BATCH_CLOSE,"yyyy-mm-dd"),(5,"证照最少剩余天数",LICENSE_MIN_DAYS,INT),
 (6,"商家数",len(MB),INT),(7,"核验维度数",DIMENSION_COUNT,INT),(8,"合同条款项数",TERM_COUNT,INT)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,11,j,h,bold=True,fill=HDR)
overview=[
 ["核验商家数",("=COUNTA('商家逐项核验'!A4:A23)",20),"入驻审批通过商家"],
 ["维度判定项",("=B12*B7",100),"20家×5维"],
 ["维度通过数",("=SUM('商家逐项核验'!Q4:Q23)",83),"逐项判定合计"],
 ["维度未通过数",("=B13-B14",17),"维度判定项-通过数"],
 ["可签",('=COUNTIF(\'商家逐项核验\'!R4:R23,"可签")',7),"五维全部通过且无缺陷"],
 ["补正后签",('=COUNTIF(\'商家逐项核验\'!R4:R23,"补正后签")',7),"软缺陷补正"],
 ["暂缓",('=COUNTIF(\'商家逐项核验\'!R4:R23,"暂缓")',3),"外部核验待决"],
 ["退回",('=COUNTIF(\'商家逐项核验\'!R4:R23,"退回")',3),"硬阻断"],
 ["分档合计",("=SUM(B16:B19)",20),"四档互斥闭合"],
 ["软缺陷项",("=SUM('商家逐项核验'!K4:K23)",11),"补正缺陷事件"],
 ["硬阻断项",("=SUM('商家逐项核验'!I4:I23)",5),"退回阻断事件"],
 ["外部待决项",("=SUM('商家逐项核验'!J4:J23)",3),"暂缓事件"],
 ["条款比对项",("=B12*B8",140),"20家×7项"],
 ["条款一致项",("=B24-SUM('合同条款核对'!AB4:AB23)",134),"比对项-偏差项"],
 ["条款偏差项",("=SUM('合同条款核对'!AB4:AB23)",6),"3项硬偏差+3项软偏差"],
 ["审批保证金合计",("=SUM('合同条款核对'!G4:G23)",float(DEP_APPROVED_TOTAL)),"审批条件"],
 ["合同保证金合计",("=SUM('合同条款核对'!H4:H23)",float(DEP_CONTRACT_TOTAL)),"合同文本"],
 ["保证金差额桥接",("=ROUND(B27-B28-SUM('合同条款核对'!AJ4:AJ23),2)",0.0),"审批-合同-逐户差额=0"],
]
for i,row in enumerate(overview,12):
    for j,v in enumerate(row,1): put(ws,i,j,v,fmt=NUM2 if i in (27,28,29) and j==2 else INT if j==2 else None)
autowidth(ws,[26,32,58]); wrap_all(ws,1)

# Material validity sheet
ws=wb.create_sheet("材料有效性复算")
mh=["商家ID","店铺名称","签约主体","证照到期日","证照剩余天数","M1证照有效性","证照状态","公章印文主体","公章清晰度","公章主体一致","签署人类型","授权状态","授权有效","M2公章授权","证照软缺陷","公章软缺陷","授权软缺陷","材料软缺陷合计","材料硬阻断合计"]
ws.cell(1,1,f"{ENTITY} · 材料有效性复算").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(mh))
for j,h in enumerate(mh,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,m in enumerate(MB,4):
    vals=[m["id"],m["shop"],m["signing_name"],m["license_expiry"],
          (f"=D{row}-'核验结论总览'!$B$3",m["license_remaining_days"]),
          (f"=IF(E{row}>='核验结论总览'!$B$5,\"通过\",\"未通过\")","通过" if m["m1_pass"] else "未通过"),
          (f"=IF(E{row}<0,\"已过期\",IF(E{row}<'核验结论总览'!$B$5,\"临期\",\"有效\"))",m["license_status"]),
          m["seal_text"],m["seal_clarity"],
          (f"=IF(H{row}=C{row},1,0)",m["seal_match"]),
          m["signer_type"],m["auth_status"],
          (f"=IF(OR(L{row}=\"无需\",L{row}=\"有效\"),1,0)",m["auth_ok"]),
          (f"=IF(AND(J{row}=1,I{row}=\"清晰\",M{row}=1),\"通过\",\"未通过\")","通过" if m["m2_pass"] else "未通过"),
          (f"=IF(AND(E{row}>=0,E{row}<'核验结论总览'!$B$5),1,0)",m["license_soft"]),
          (f"=IF(AND(J{row}=1,I{row}<>\"清晰\"),1,0)",m["seal_soft"]),
          (f"=IF(M{row}=0,1,0)",m["auth_soft"]),
          (f"=SUM(O{row}:Q{row})",m["material_soft"]),
          (f"=IF(E{row}<0,1,0)+IF(J{row}=0,1,0)",m["material_hard"])]
    fmts={4:"yyyy-mm-dd",5:INT,10:INT,13:INT,15:INT,16:INT,17:INT,18:INT,19:INT}
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=fmts.get(j))
put(ws,26,1,"合计",bold=True)
for col,val in [(15,SOFT_BREAKDOWN["证照临期"]),(16,SOFT_BREAKDOWN["公章模糊"]),(17,SOFT_BREAKDOWN["授权缺陷"]),(18,sum(m["material_soft"] for m in MB)),(19,sum(m["material_hard"] for m in MB))]:
    L=get_column_letter(col); put(ws,26,col,(f"=SUM({L}4:{L}23)",val),fmt=INT,bold=True)
autowidth(ws,[12,22,36,14,12,14,12,36,12,12,14,12,10,14,12,12,12,14,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# Subject consistency sheet
ws=wb.create_sheet("主体一致性比对")
sh=["商家ID","入驻主体","入驻USCC","签约主体","签约USCC","收款主体","收款USCC","更名证据","三方名称一致","三方USCC一致","需更名证据","主体延续确认","主体硬阻断","更名证据软缺陷","更名换证待决","M3主体一致性","判定类型","签约主体替换","收款主体异常"]
ws.cell(1,1,f"{ENTITY} · 签约主体、入驻主体与收款主体一致性比对").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(sh))
for j,h in enumerate(sh,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,m in enumerate(MB,4):
    vals=[m["id"],m["onboarding_name"],m["onboarding_uscc"],m["signing_name"],m["signing_uscc"],m["collection_name"],m["collection_uscc"],m["rename_evidence"],
          (f"=IF(AND(B{row}=D{row},D{row}=F{row}),1,0)",m["names_same"]),
          (f"=IF(AND(C{row}=E{row},E{row}=G{row}),1,0)",m["uscc_same"]),
          (f"=IF(I{row}=1,0,1)",m["rename_required"]),
          (f"=IF(J{row}=0,0,IF(I{row}=1,1,IF(H{row}=\"已提供\",1,0)))",m["subject_confirmed"]),
          (f"=IF(J{row}=0,1,0)",m["subject_hard"]),
          (f"=IF(AND(J{row}=1,I{row}=0,H{row}=\"缺失\"),1,0)",m["subject_soft"]),
          (f"=IF(AND(J{row}=1,I{row}=0,H{row}=\"换证中\"),1,0)",m["subject_pending_info"]),
          (f"=IF(L{row}=1,\"通过\",\"未通过\")","通过" if m["m3_pass"] else "未通过"),
          (f"=IF(L{row}=1,\"一致\",IF(M{row}=1,\"硬阻断\",IF(O{row}=1,\"待决\",\"软缺陷\")))","一致" if m["m3_pass"] else "硬阻断" if m["subject_hard"] else "待决" if m["subject_pending_info"] else "软缺陷"),
          (f"=IF(C{row}<>E{row},1,0)",m["signing_subject_replacement"]),
          (f"=IF(E{row}<>G{row},1,0)",m["collection_subject_exception"])]
    fmts={9:INT,10:INT,11:INT,12:INT,13:INT,14:INT,15:INT,18:INT,19:INT}
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=fmts.get(j))
put(ws,26,1,"合计",bold=True)
for col,val in [(13,sum(m["subject_hard"] for m in MB)),(14,sum(m["subject_soft"] for m in MB)),(15,sum(m["subject_pending_info"] for m in MB)),(18,HARD_BREAKDOWN["签约主体替换"]),(19,HARD_BREAKDOWN["收款主体异常"])]:
    L=get_column_letter(col); put(ws,26,col,(f"=SUM({L}4:{L}23)",val),fmt=INT,bold=True)
autowidth(ws,[12,34,24,34,24,34,24,12,12,12,12,12,12,14,14,14,12,14,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# Contract terms sheet
ws=wb.create_sheet("合同条款核对")
ch=["商家ID","店铺名称","审批费率","合同费率","费率一致","费率硬偏差","审批保证金","合同保证金","保证金一致","保证金硬偏差","审批结算天数","合同结算天数","结算一致","结算硬偏差","审批类目范围","合同类目范围","类目一致","类目硬偏差","审批合同月数","合同合同月数","期限一致","审批响应小时","合同响应小时","响应一致","审批退货天数","合同退货天数","退货一致","条款偏差数","硬偏差数","软偏差数","M4条款一致性","费率软偏差","保证金软偏差","结算软偏差","期限服务类目软偏差","保证金差额(审批-合同)"]
ws.cell(1,1,f"{ENTITY} · 合同条款与审批条件核对").font=TF
ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ch))
for j,h in enumerate(ch,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,m in enumerate(MB,4):
    vals=[m["id"],m["shop"],float(m["approved_commission"]),float(m["contract_commission"]),
          (f"=IF(C{row}=D{row},1,0)",m["term_matches"]["commission"]),
          (f"=IF(D{row}<C{row},1,0)",m["term_hards"]["commission"]),
          float(m["approved_deposit"]),float(m["contract_deposit"]),
          (f"=IF(G{row}=H{row},1,0)",m["term_matches"]["deposit"]),
          (f"=IF(H{row}<G{row},1,0)",m["term_hards"]["deposit"]),
          m["approved_settlement_days"],m["contract_settlement_days"],
          (f"=IF(K{row}=L{row},1,0)",m["term_matches"]["settlement_days"]),
          (f"=IF(L{row}<K{row},1,0)",m["term_hards"]["settlement_days"]),
          m["approved_scope"],m["contract_scope"],
          (f"=IF(O{row}=P{row},1,0)",m["term_matches"]["scope"]),
          (f"=IF(AND(Q{row}=0,LEN(P{row})>LEN(O{row})),1,0)",m["term_hards"]["scope"]),
          m["approved_contract_months"],m["contract_contract_months"],
          (f"=IF(S{row}=T{row},1,0)",m["term_matches"]["contract_months"]),
          m["approved_response_hours"],m["contract_response_hours"],
          (f"=IF(V{row}=W{row},1,0)",m["term_matches"]["response_hours"]),
          m["approved_return_days"],m["contract_return_days"],
          (f"=IF(Y{row}=Z{row},1,0)",m["term_matches"]["return_days"]),
          (f"=IF(E{row}=0,1,0)+IF(I{row}=0,1,0)+IF(M{row}=0,1,0)+IF(Q{row}=0,1,0)+IF(U{row}=0,1,0)+IF(X{row}=0,1,0)+IF(AA{row}=0,1,0)",m["term_deviation_count"]),
          (f"=SUM(F{row},J{row},N{row},R{row})",m["term_hard_count"]),
          (f"=AB{row}-AC{row}",m["term_soft_count"]),
          (f"=IF(AB{row}=0,\"通过\",\"未通过\")","通过" if m["m4_pass"] else "未通过"),
          (f"=IF(AND(E{row}=0,D{row}>C{row}),1,0)",m["term_softs"]["commission"]),
          (f"=IF(AND(I{row}=0,H{row}>G{row}),1,0)",m["term_softs"]["deposit"]),
          (f"=IF(AND(M{row}=0,L{row}>K{row}),1,0)",m["term_softs"]["settlement_days"]),
          (f"=IF(U{row}=0,1,0)+IF(X{row}=0,1,0)+IF(AA{row}=0,1,0)+IF(AND(Q{row}=0,R{row}=0),1,0)",m["term_soft_count"]-m["term_softs"]["commission"]-m["term_softs"]["deposit"]-m["term_softs"]["settlement_days"]),
          (f"=ROUND(G{row}-H{row},2)",float(m["deposit_delta"]))]
    fmts={3:PCT2,4:PCT2,5:INT,6:INT,7:NUM2,8:NUM2,9:INT,10:INT,11:INT,12:INT,13:INT,14:INT,17:INT,18:INT,19:INT,20:INT,21:INT,22:INT,23:INT,24:INT,25:INT,26:INT,27:INT,28:INT,29:INT,30:INT,32:INT,33:INT,34:INT,35:INT,36:NUM2}
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=fmts.get(j))
put(ws,24,1,"合计",bold=True)
for col,val in [(28,TERM_DEVIATIONS),(29,TERM_HARD),(30,TERM_SOFT),(32,sum(m["term_softs"]["commission"] for m in MB)),(33,sum(m["term_softs"]["deposit"] for m in MB)),(34,sum(m["term_softs"]["settlement_days"] for m in MB)),(36,float(DEP_DELTA_TOTAL))]:
    L=get_column_letter(col); put(ws,24,col,(f"=SUM({L}4:{L}23)",val),fmt=NUM2 if col==36 else INT,bold=True)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,27,j,h,bold=True,fill=HDR)
term_checks=[
 ("条款比对项","=20*7",TERM_EVALS,"=SUM(E4:E23)+SUM(I4:I23)+SUM(M4:M23)+SUM(Q4:Q23)+SUM(U4:U23)+SUM(X4:X23)+SUM(AA4:AA23)+AB24",TERM_EVALS,"一致项+偏差项=140"),
 ("条款偏差闭合","=AB24",TERM_DEVIATIONS,"=AC24+AD24",TERM_DEVIATIONS,"硬偏差+软偏差=偏差总数"),
 ("审批保证金","=SUM(G4:G23)",float(DEP_APPROVED_TOTAL),"=SUM(H4:H23)+SUM(AJ4:AJ23)",float(DEP_APPROVED_TOTAL),"合同保证金+差额=审批保证金"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(term_checks,28):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f"=IF(ABS(D{row})<0.005,\"通过\",\"失败\")","通过")); put(ws,row,6,note)
autowidth(ws,[12,22,11,11,10,10,14,14,11,12,13,13,10,10,18,18,10,10,13,13,10,13,13,10,13,13,10,11,10,10,14,10,12,12,16,18]); wrap_all(ws,1); ws.freeze_panes="A4"

# Readiness sheet
ws=wb.create_sheet("签署就绪核验")
rh=["商家ID","审批号","审批日期","审批有效期至","审批有效","银行账户核验","银行待决","银行硬阻断","风控复核","风控待决","工商变更状态","工商待决","外部待决合计","就绪硬阻断合计","M5签署就绪","就绪判定"]
ws.cell(1,1,f"{ENTITY} · 签署就绪与外部核验").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(rh))
for j,h in enumerate(rh,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,m in enumerate(MB,4):
    vals=[m["id"],m["approval_id"],m["approval_date"],m["approval_valid_until"],
          (f"=IF(D{row}>='核验结论总览'!$B$3,1,0)",m["approval_valid"]),
          m["bank_status"],
          (f"=IF(F{row}=\"待银行回执\",1,0)",m["bank_pending"]),
          (f"=IF(F{row}=\"失败\",1,0)",m["bank_hard"]),
          m["risk_status"],
          (f"=IF(I{row}=\"复核中\",1,0)",m["risk_pending"]),
          m["registry_status"],
          (f"=IF(K{row}=\"换证中\",1,0)",m["registry_pending"]),
          (f"=SUM(G{row},J{row},L{row})",m["readiness_pending"]),
          (f"=IF(E{row}=0,1,0)+H{row}",m["readiness_hard"]),
          (f"=IF(AND(E{row}=1,M{row}=0,N{row}=0),\"通过\",\"未通过\")","通过" if m["m5_pass"] else "未通过"),
          (f"=IF(N{row}>0,\"硬阻断\",IF(M{row}>0,\"待决\",\"就绪\"))","硬阻断" if m["readiness_hard"] else "待决" if m["readiness_pending"] else "就绪")]
    fmts={3:"yyyy-mm-dd",4:"yyyy-mm-dd",5:INT,7:INT,8:INT,10:INT,12:INT,13:INT,14:INT}
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=fmts.get(j))
put(ws,26,1,"合计",bold=True)
for col,val in [(7,PENDING_BREAKDOWN["银行回执待决"]),(8,sum(m["bank_hard"] for m in MB)),(10,PENDING_BREAKDOWN["风控复核中"]),(12,PENDING_BREAKDOWN["工商更名换证中"]),(13,PENDING_TOTAL),(14,sum(m["readiness_hard"] for m in MB))]:
    L=get_column_letter(col); put(ws,26,col,(f"=SUM({L}4:{L}23)",val),fmt=INT,bold=True)
autowidth(ws,[12,16,14,14,10,18,10,12,12,10,14,10,13,14,13,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# Central merchant verification sheet
ws=wb.create_sheet("商家逐项核验")
xh=["商家ID","店铺名称","类目","签约主体","入驻主体","收款主体","证照剩余天数","条款偏差数","硬阻断项数","待决阻断项数","软缺陷项数","M1证照有效性","M2公章授权","M3主体一致性","M4条款一致性","M5签署就绪","通过维度数","最终结论","执行动作","主责岗位","SLA天数","处理截止日","边界判例","来源类型"]
ws.cell(1,1,f"{ENTITY} · 20家商家五维逐项核验").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(xh))
for j,h in enumerate(xh,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,m in enumerate(MB,4):
    vals=[m["id"],m["shop"],m["category"],
          (f"='材料有效性复算'!C{row}",m["signing_name"]),
          (f"='主体一致性比对'!B{row}",m["onboarding_name"]),
          (f"='主体一致性比对'!F{row}",m["collection_name"]),
          (f"='材料有效性复算'!E{row}",m["license_remaining_days"]),
          (f"='合同条款核对'!AB{row}",m["term_deviation_count"]),
          (f"='材料有效性复算'!S{row}+'主体一致性比对'!M{row}+'合同条款核对'!AC{row}+'签署就绪核验'!N{row}",m["hard_count"]),
          (f"='签署就绪核验'!M{row}",m["pending_count"]),
          (f"='材料有效性复算'!R{row}+'主体一致性比对'!N{row}+'合同条款核对'!AD{row}",m["soft_count"]),
          (f"='材料有效性复算'!F{row}","通过" if m["m1_pass"] else "未通过"),
          (f"='材料有效性复算'!N{row}","通过" if m["m2_pass"] else "未通过"),
          (f"='主体一致性比对'!P{row}","通过" if m["m3_pass"] else "未通过"),
          (f"='合同条款核对'!AE{row}","通过" if m["m4_pass"] else "未通过"),
          (f"='签署就绪核验'!O{row}","通过" if m["m5_pass"] else "未通过"),
          (f"=COUNTIF(L{row}:P{row},\"通过\")",m["dimension_pass_count"]),
          (f"=IF(I{row}>0,\"退回\",IF(J{row}>0,\"暂缓\",IF(K{row}>0,\"补正后签\",\"可签\")))",m["result"]),
          (f"=IF(R{row}=\"可签\",\"{ACTION['可签']}\",IF(R{row}=\"补正后签\",\"{ACTION['补正后签']}\",IF(R{row}=\"暂缓\",\"{ACTION['暂缓']}\",\"{ACTION['退回']}\")))",m["action"]),
          (f"=IF(R{row}=\"可签\",\"{OWNER['可签']}\",IF(R{row}=\"补正后签\",\"{OWNER['补正后签']}\",IF(R{row}=\"暂缓\",\"{OWNER['暂缓']}\",\"{OWNER['退回']}\")))",m["owner"]),
          (f"=IF(R{row}=\"可签\",3,IF(R{row}=\"退回\",5,IF(R{row}=\"补正后签\",7,10)))",m["sla_days"]),
          (f"='核验结论总览'!$B$3+U{row}",to_excel(m["due_date"])),
          m["boundary"],m["source_type"]]
    fmts={7:INT,8:INT,9:INT,10:INT,11:INT,17:INT,21:INT,22:"yyyy-mm-dd"}
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=fmts.get(j))
autowidth(ws,[12,22,14,36,36,36,12,12,12,13,12,14,14,14,14,14,12,13,42,16,10,14,30,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# Statistics, structural observation and execution queue
ws=wb.create_sheet("分档统计与执行")
ws.cell(1,1,f"{ENTITY} · 签约结论分档统计、结构性观察与执行队列").font=TF; ws.merge_cells("A1:J1")
for j,h in enumerate(["最终结论","数量","占比","商家ID","主责岗位","SLA天数","执行动作","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
ids_by_result={s:"、".join(m["id"] for m in MB if m["result"]==s) for s in RESULT_ORDER}
for row,s in enumerate(RESULT_ORDER,4):
    vals=[s,(f"=COUNTIF('商家逐项核验'!$R$4:$R$23,A{row})",CNT[s]),(f"=B{row}/20",CNT[s]/20),ids_by_result[s],OWNER[s],SLA[s],ACTION[s],"四档互斥；退回>暂缓>补正后签>可签"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j in (2,6) else None)
put(ws,8,1,"合计",bold=True); put(ws,8,2,("=SUM(B4:B7)",20),fmt=INT,bold=True); put(ws,8,3,("=SUM(C4:C7)",1.0),fmt=PCT6,bold=True)

for j,h in enumerate(["核验维度","通过数","未通过数","通过率","未通过商家","执行口径"],1): put(ws,11,j,h,bold=True,fill=HDR)
dim_col={"M1":"L","M2":"M","M3":"N","M4":"O","M5":"P"}
dim_fail_ids={k:"、".join(m["id"] for m in MB if not m["dimension_pass"][k]) or "无" for k,_n,_d in DIMENSIONS}
for row,(code,name,desc) in enumerate(DIMENSIONS,12):
    vals=[f"{code} {name}",(f"=COUNTIF('商家逐项核验'!${dim_col[code]}$4:${dim_col[code]}$23,\"通过\")",DIM_PASS[code]),(f"=20-B{row}",DIM_FAIL[code]),(f"=B{row}/20",DIM_PASS[code]/20),dim_fail_ids[code],desc]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==4 else INT if j in (2,3) else None)
put(ws,17,1,"合计",bold=True); put(ws,17,2,("=SUM(B12:B16)",TOTAL_DIM_PASS),fmt=INT,bold=True); put(ws,17,3,("=SUM(C12:C16)",TOTAL_DIM_FAIL),fmt=INT,bold=True); put(ws,17,4,("=B17/100",TOTAL_DIM_PASS/TOTAL_DIM),fmt=PCT6,bold=True)

for j,h in enumerate(["类别","项目","数量","商家/说明","证据来源"],1): put(ws,20,j,h,bold=True,fill=HDR)
soft_rows=[
 ("软缺陷","证照临期",SOFT_BREAKDOWN["证照临期"],"S-05/S-08/S-20","材料有效性复算!O"),
 ("软缺陷","公章模糊",SOFT_BREAKDOWN["公章模糊"],"S-06/S-08","材料有效性复算!P"),
 ("软缺陷","授权缺陷",SOFT_BREAKDOWN["授权缺陷"],"S-09/S-20","材料有效性复算!Q"),
 ("软缺陷","更名证明缺失",SOFT_BREAKDOWN["更名证明缺失"],"S-11","主体一致性比对!N"),
 ("软缺陷","合同条款软偏差",SOFT_BREAKDOWN["合同条款软偏差"],"S-12×2、S-20×1","合同条款核对!AD"),
]
soft_formula=[("=SUM('材料有效性复算'!O4:O23)",SOFT_BREAKDOWN["证照临期"]),("=SUM('材料有效性复算'!P4:P23)",SOFT_BREAKDOWN["公章模糊"]),("=SUM('材料有效性复算'!Q4:Q23)",SOFT_BREAKDOWN["授权缺陷"]),("=SUM('主体一致性比对'!N4:N23)",SOFT_BREAKDOWN["更名证明缺失"]),("=SUM('合同条款核对'!AD4:AD23)",SOFT_BREAKDOWN["合同条款软偏差"])]
for row,((cat,item,count,ids,src),(formula,exp)) in enumerate(zip(soft_rows,soft_formula),21):
    for j,v in enumerate([cat,item,(formula,exp),ids,src],1): put(ws,row,j,v,fmt=INT if j==3 else None)
put(ws,26,1,"软缺陷合计",bold=True); put(ws,26,3,("=SUM(C21:C25)",SOFT_TOTAL),fmt=INT,bold=True)
hard_rows=[
 ("硬阻断","费率下调",HARD_BREAKDOWN["费率下调"],"S-17","合同条款核对!F","=SUM('合同条款核对'!F4:F23)"),
 ("硬阻断","保证金不足",HARD_BREAKDOWN["保证金不足"],"S-17","合同条款核对!J","=SUM('合同条款核对'!J4:J23)"),
 ("硬阻断","结算周期缩短",HARD_BREAKDOWN["结算周期缩短"],"S-17","合同条款核对!N","=SUM('合同条款核对'!N4:N23)"),
 ("硬阻断","签约主体替换",HARD_BREAKDOWN["签约主体替换"],"S-18","主体一致性比对!R","=SUM('主体一致性比对'!R4:R23)"),
 ("硬阻断","收款主体异常",HARD_BREAKDOWN["收款主体异常"],"S-19","主体一致性比对!S","=SUM('主体一致性比对'!S4:S23)"),
]
for row,(cat,item,count,ids,src,formula) in enumerate(hard_rows,28):
    for j,v in enumerate([cat,item,(formula,count),ids,src],1): put(ws,row,j,v,fmt=INT if j==3 else None)
put(ws,33,1,"硬阻断合计",bold=True); put(ws,33,3,("=SUM(C28:C32)",HARD_TOTAL),fmt=INT,bold=True)
pending_rows=[
 ("外部待决","银行回执待决",PENDING_BREAKDOWN["银行回执待决"],"S-14","签署就绪核验!G","=SUM('签署就绪核验'!G4:G23)"),
 ("外部待决","风控复核中",PENDING_BREAKDOWN["风控复核中"],"S-15","签署就绪核验!J","=SUM('签署就绪核验'!J4:J23)"),
 ("外部待决","工商更名换证中",PENDING_BREAKDOWN["工商更名换证中"],"S-16","签署就绪核验!L","=SUM('签署就绪核验'!L4:L23)"),
]
for row,(cat,item,count,ids,src,formula) in enumerate(pending_rows,35):
    for j,v in enumerate([cat,item,(formula,count),ids,src],1): put(ws,row,j,v,fmt=INT if j==3 else None)
put(ws,38,1,"外部待决合计",bold=True); put(ws,38,3,("=SUM(C35:C37)",PENDING_TOTAL),fmt=INT,bold=True)

for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","口径说明"],1): put(ws,41,j,h,bold=True,fill=HDR)
closure_rows=[
 ("结论分档闭合","=B8",20,"=COUNTA('商家逐项核验'!A4:A23)",20,"四档合计=商家数"),
 ("维度判定闭合","=B17+C17",TOTAL_DIM,"=20*5",TOTAL_DIM,"通过+未通过=100"),
 ("维度通过交叉","=B17",TOTAL_DIM_PASS,"=SUM('商家逐项核验'!Q4:Q23)",TOTAL_DIM_PASS,"维度统计=逐户合计"),
 ("软缺陷闭合","=C26",SOFT_TOTAL,"=SUM('商家逐项核验'!K4:K23)",SOFT_TOTAL,"软缺陷分项=逐户合计"),
 ("硬阻断闭合","=C33",HARD_TOTAL,"=SUM('商家逐项核验'!I4:I23)",HARD_TOTAL,"硬阻断分项=逐户合计"),
 ("外部待决闭合","=C38",PENDING_TOTAL,"=SUM('商家逐项核验'!J4:J23)",PENDING_TOTAL,"待决分项=逐户合计"),
 ("保证金桥接","='核验结论总览'!B27-'核验结论总览'!B28",float(DEP_DELTA_TOTAL),"=SUM('合同条款核对'!AJ4:AJ23)",float(DEP_DELTA_TOTAL),"审批-合同=逐户差额合计"),
]
CLOSURE_START=42
for row,(name,lf,lv,rf,rv,note) in enumerate(closure_rows,CLOSURE_START):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f"=IF(ABS(D{row})<0.005,\"通过\",\"失败\")","通过")); put(ws,row,6,note)
CLOSURE_END=CLOSURE_START+len(closure_rows)-1

put(ws,51,1,"结构性观察",bold=True); ws.merge_cells("A51:F51")
industrial_correctable=[m["id"] for m in MB if m["result"]=="补正后签" and m["source_type"]=="产业带"]
brand_rename=[m["id"] for m in MB if m["rename_required"] and m["source_type"]=="品牌方"]
trade_hard=[m["id"] for m in MB if m["result"]=="退回" and m["source_type"]=="贸易商"]
obs=[
 f"产业带商家占{SOURCE_CNT['产业带']}家；补正后签7家中产业带{len(industrial_correctable)}家（{'/'.join(industrial_correctable)}），证照与公章类操作缺陷更集中。",
 f"主体更名相关3家（{'/'.join(RENAME_CASES)}）均为品牌方：证据充分可签、证明缺失补正、换证中暂缓，体现同一USCC下证据状态分层。",
 f"退回3家中贸易商2家（{'/'.join(trade_hard)}），硬阻断集中在核心商务条款偏离与收款主体异常；产业带S-18为签约主体替换。",
 f"7家可签商家全部5维通过；10家商家4维通过但仍因软缺陷、外部待决或硬阻断被分层，不能用通过维度数单独替代分档规则。",
]
for row,text in enumerate(obs,52): put(ws,row,1,text); ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=8)

put(ws,59,1,"执行队列",bold=True); ws.merge_cells("A59:J59")
qh=["商家ID","店铺名称","最终结论","未通过维度","主责岗位","SLA天数","处理截止日","执行动作","边界判例","来源类型"]
for j,h in enumerate(qh,1): put(ws,60,j,h,bold=True,fill=HDR)
for idx,m in enumerate(MB):
    row=idx+61; src=idx+4
    vals=[
      (f"='商家逐项核验'!A{src}",m["id"]),(f"='商家逐项核验'!B{src}",m["shop"]),(f"='商家逐项核验'!R{src}",m["result"]),
      "、".join(m["failed_dimensions"]) or "无",
      (f"='商家逐项核验'!T{src}",m["owner"]),(f"='商家逐项核验'!U{src}",m["sla_days"]),(f"='商家逐项核验'!V{src}",to_excel(m["due_date"])),
      (f"='商家逐项核验'!S{src}",m["action"]),(f"='商家逐项核验'!W{src}",m["boundary"]),(f"='商家逐项核验'!X{src}",m["source_type"])]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt="yyyy-mm-dd" if j==7 else INT if j==6 else None)
put(ws,82,1,"队列闭合",bold=True); put(ws,82,2,("=COUNTA(A61:A80)",20),fmt=INT); put(ws,82,3,("=COUNTIF(C61:C80,\"可签\")+COUNTIF(C61:C80,\"补正后签\")+COUNTIF(C61:C80,\"暂缓\")+COUNTIF(C61:C80,\"退回\")",20),fmt=INT); put(ws,82,4,("=ROUND(B82-C82,2)",0),fmt=INT); put(ws,82,5,(f"=IF(ABS(D82)<0.005,\"通过\",\"失败\")","通过"))
autowidth(ws,[18,22,14,18,16,10,14,42,30,12]); wrap_all(ws,1)

# Rules and audit notes sheet
ws=wb.create_sheet("核验说明")
ws.cell(1,1,f"{ENTITY} · 核验说明与审计口径").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("分档优先级","退回→暂缓→补正后签→可签；硬阻断、外部待决、软缺陷依次分层，四档互斥"),
 ("证照有效期",f"计划签署日{SIGN_DATE.isoformat()}距营业执照到期日须≥{LICENSE_MIN_DAYS}天；30天通过、29天临期"),
 ("公章与授权","印文主体须与签约主体一致且清晰；授权代理签署须授权有效，过期或缺失补正"),
 ("主体一致性","统一社会信用代码优先于名称；名称变更须以工商更名证明或换证状态闭环"),
 ("合同条款","费率、保证金、结算天数、类目范围为核心条款；期限、响应小时、退货天数为可修正条款"),
 ("签署就绪","审批有效期含计划签署日当日；银行待回执、风控复核中、工商换证中为外部待决"),
 ("金额口径","保证金金额用Decimal+ROUND_HALF_UP保留2位；审批-合同-逐户差额桥接差为0"),
 ("统计口径","百分比格式0.000000%；结论、维度、缺陷、待决和保证金桥接均闭合"),
 ("平台能力选项数量/顺序以领取时为准","按form_extra.json索引核对"),
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
put(ws,15,1,"附件来源",bold=True)
source_rows=[
 ("附件01","核验任务、五维规则、分档优先级和缺陷分类矩阵"),
 ("附件02","审批通过商家、入驻主体、计划签约主体和审批有效期"),
 ("附件03","证照到期、公章印文、授权状态与更名证据"),
 ("附件04","审批条件与合同条款对照"),
 ("附件05","银行、风控、工商变更与材料收件状态"),
]
for row,(a,b) in enumerate(source_rows,16): put(ws,row,1,a); put(ws,row,2,b)
autowidth(ws,[24,118]); wrap_all(ws,1)

# Save and independent readback validation.
name="入驻审批通过商家签约材料核验报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
formula_semantics_max_error=validate_formula_semantics(wb)
save_cached(wb,path)
wv=openpyxl.load_workbook(path,data_only=True); wf=openpyxl.load_workbook(path,data_only=False)
actual_formulas=sum(1 for s in wf for row in s for c in row if c.data_type=="f")
assert actual_formulas == formula_count,(actual_formulas,formula_count)
errors=[]
for (s,coord),exp in EXPECT.items():
    got=wv[s][coord].value
    if isinstance(got,datetime): got=float(to_excel(got.date()))
    elif isinstance(got,date): got=float(to_excel(got))
    ok=(got == exp) if isinstance(exp,str) else (got is not None and abs(float(got)-float(exp)) < 1e-8)
    if not ok: errors.append((s,coord,exp,got))
assert not errors,errors[:10]
detail=wv["商家逐项核验"]
for row,m in enumerate(MB,4):
    hard=detail.cell(row,9).value; pending=detail.cell(row,10).value; soft=detail.cell(row,11).value
    expected="退回" if hard>0 else "暂缓" if pending>0 else "补正后签" if soft>0 else "可签"
    assert expected == detail.cell(row,18).value,(row,expected,detail.cell(row,18).value)
assert sum(wv["分档统计与执行"].cell(r,2).value for r in range(12,17)) == TOTAL_DIM_PASS
assert all(wv["分档统计与执行"].cell(r,4).value == 0 for r in range(CLOSURE_START,CLOSURE_END+1))
assert wv["分档统计与执行"].cell(82,4).value == 0
ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"; cached=0
with zipfile.ZipFile(path) as z:
    for fn in z.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root=ET.fromstring(z.read(fn))
            for c in root.iter(f"{{{ns}}}c"):
                if c.find(f"{{{ns}}}f") is not None:
                    assert c.find(f"{{{ns}}}v") is not None,(fn,c.attrib)
                    cached += 1
assert cached == formula_count,(cached,formula_count)

# ---------- stats, spec, docs and forbidden-brand scan ----------
ids_text={s:"、".join(m["id"] for m in MB if m["result"]==s) for s in RESULT_ORDER}
dim_fail_ids={k:"、".join(m["id"] for m in MB if not m["dimension_pass"][k]) or "无" for k,_n,_d in DIMENSIONS}
RESULT_PCT={s:pct6(D(CNT[s])/D(len(MB))) for s in RESULT_ORDER}
DIM_PCT={k:pct6(D(DIM_PASS[k])/D(len(MB))) for k,_n,_d in DIMENSIONS}
LICENSE_AVG=sum(LICENSE_VALUES)/len(LICENSE_VALUES)
TODAY=date.today().isoformat()

CLOSURE_DIFFS={
 "result_count":sum(CNT.values())-len(MB),
 "dimension_count":(TOTAL_DIM_PASS+TOTAL_DIM_FAIL)-TOTAL_DIM,
 "dimension_pass_cross":sum(DIM_PASS.values())-TOTAL_DIM_PASS,
 "term_count":(TERM_MATCHES+TERM_DEVIATIONS)-TERM_EVALS,
 "term_deviation_split":(TERM_HARD+TERM_SOFT)-TERM_DEVIATIONS,
 "soft_breakdown":sum(SOFT_BREAKDOWN.values())-SOFT_TOTAL,
 "hard_breakdown":sum(HARD_BREAKDOWN.values())-HARD_TOTAL,
 "pending_breakdown":sum(PENDING_BREAKDOWN.values())-PENDING_TOTAL,
 "deposit_bridge":float(DEP_APPROVED_TOTAL-DEP_CONTRACT_TOTAL-DEP_DELTA_TOTAL),
 "pass_count_distribution":sum(PASS_COUNT_DIST.values())-len(MB),
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

stats_core={
 "merchant_total":len(MB),"dimension_count":DIMENSION_COUNT,"dimension_evaluations":TOTAL_DIM,
 "dimension_pass_total":TOTAL_DIM_PASS,"dimension_fail_total":TOTAL_DIM_FAIL,
 "result_counts":{s:CNT[s] for s in RESULT_ORDER},"result_ids":{s:ids_text[s].split("、") if ids_text[s] else [] for s in RESULT_ORDER},
 "result_pct6":RESULT_PCT,"dimension_pass_counts":DIM_PASS,"dimension_fail_counts":DIM_FAIL,"dimension_pass_pct6":DIM_PCT,
 "dimension_fail_ids":dim_fail_ids,"pass_count_distribution":{str(k):PASS_COUNT_DIST[k] for k in sorted(PASS_COUNT_DIST,reverse=True)},
 "term_count_per_merchant":TERM_COUNT,"term_evaluations":TERM_EVALS,"term_matches":TERM_MATCHES,"term_deviations":TERM_DEVIATIONS,
 "term_hard_deviations":TERM_HARD,"term_soft_deviations":TERM_SOFT,
 "soft_defect_total":SOFT_TOTAL,"hard_blocker_total":HARD_TOTAL,"external_pending_total":PENDING_TOTAL,
 "soft_breakdown":SOFT_BREAKDOWN,"hard_breakdown":HARD_BREAKDOWN,"pending_breakdown":PENDING_BREAKDOWN,
 "license_remaining_min":min(LICENSE_VALUES),"license_remaining_max":max(LICENSE_VALUES),"license_remaining_avg":LICENSE_AVG,"license_remaining_sum":sum(LICENSE_VALUES),
 "license_threshold_days":LICENSE_MIN_DAYS,"license_boundary_pass_ids":[m["id"] for m in MB if m["license_remaining_days"] == LICENSE_MIN_DAYS],"license_near_expiry_ids":[m["id"] for m in MB if 0 <= m["license_remaining_days"] < LICENSE_MIN_DAYS],
 "rename_case_ids":RENAME_CASES,"correctable_ids":CORRECTABLE_IDS,"pending_ids":PENDING_IDS,"return_ids":RETURN_IDS,
 "approved_deposit_total":float(DEP_APPROVED_TOTAL),"contract_deposit_total":float(DEP_CONTRACT_TOTAL),"deposit_delta_total":float(DEP_DELTA_TOTAL),
 "source_type_counts":dict(SOURCE_CNT),
}

skill_desc="平台招商工作流是「平台生态」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖招商需求分析、商家筛选、准入审批、签约管理与供给质量治理的全周期运营。"
roles="招商运营专员、平台运营经理、生态运营、商家管理专员、签约专员"
ability_options="材料有效性核验 ||| 主体一致性比对 ||| 合同条款核对 ||| 签约结论分档 ||| 结构性观察 [5/5]"

prompt=f"""你是{ENTITY}签约专员。计划签署日为2026-12-10，需对20家入驻审批已通过、待签署平台合作协议的商家逐户核验签约材料，输出《入驻审批通过商家签约材料核验报告.xlsx》，供签约排期、补正通知、暂缓跟踪和退回重审使用。

现提供：附件01签约核验任务书与分档规则；附件02审批通过商家签约清单（入驻主体、计划签约主体、收款主体及统一社会信用代码、审批有效期）；附件03证照公章与授权材料台账；附件04合同条款与审批条件对照表；附件05签署就绪与外部核验状态。

请完成：①材料有效性核验：营业执照在计划签署日的剩余有效期须≥30天，公章印文主体须与签约主体一致且清晰，授权代理签署须授权有效；②主体一致性比对：签约主体、入驻主体、收款主体原则上一致，名称不一致时以统一社会信用代码和工商更名证据判断同一法律主体；③合同条款核对：费率、保证金、结算天数、类目范围、合同期限、响应小时、退货天数7项逐条对照审批条件，并区分硬偏差与可修正软偏差；④签署就绪核验：审批有效期、银行账户核验、风控复核、工商变更状态逐项判断；⑤按“退回→暂缓→补正后签→可签”优先级输出四档结论，硬阻断退回、外部待决暂缓、软缺陷补正后签、全部通过可签；⑥给出逐户执行动作、主责岗位、SLA、处理截止日和结构性观察，并完成结论、维度、缺陷、条款、保证金桥接勾稽。

注意：本题只做签约材料核验与签约结论分档，不重做入驻审批、不计算保证金实收或退款、不执行开通权限。所有金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；20家×5维=100项维度判定、20家×7项=140项条款比对必须闭合，所有数字须可由附件01~05独立复算。"""

golden=f"""《入驻审批通过商家签约材料核验报告》目标结论
（{ENTITY} · 2026年12月签约材料核验批次 · 计划签署日2026-12-10）

一、总体结论
20家商家完成5维共100项核验，通过83项、未通过17项。最终结论为可签{CNT['可签']}家、补正后签{CNT['补正后签']}家、暂缓{CNT['暂缓']}家、退回{CNT['退回']}家；四档合计20家，占比分别为{RESULT_PCT['可签']}/{RESULT_PCT['补正后签']}/{RESULT_PCT['暂缓']}/{RESULT_PCT['退回']}。可签为{ids_text['可签']}；补正后签为{ids_text['补正后签']}；暂缓为{ids_text['暂缓']}；退回为{ids_text['退回']}。

二、五维核验结果
M1证照有效性通过17家，S-05/S-08/S-20未通过；M2公章授权有效性通过16家，S-06/S-08/S-09/S-20未通过；M3主体一致性通过16家，S-11/S-16/S-18/S-19未通过；M4合同条款一致性通过17家，S-12/S-17/S-20未通过；M5签署就绪性通过17家，S-14/S-15/S-16未通过。五维通过率为{DIM_PCT['M1']}/{DIM_PCT['M2']}/{DIM_PCT['M3']}/{DIM_PCT['M4']}/{DIM_PCT['M5']}。

三、材料有效性
证照剩余有效期最小10天、最大264天、均值130.05天。S-02剩余30天，达到通过边界；S-05剩余29天、S-08剩余10天、S-20剩余20天，均为临期补正。S-06与S-08公章印文主体一致但印迹模糊，须重新加盖；S-09授权过期、S-20授权缺失，须补正授权书。未出现证照已过期或公章主体不一致的硬阻断。

四、主体一致性
主体更名相关3家为S-04/S-11/S-16。S-04统一社会信用代码一致且更名证据已提供，主体延续确认，可签；S-11统一社会信用代码一致但更名证明缺失，补正后签；S-16工商更名换证中，暂缓。S-18以不同统一社会信用代码的供应链主体替换入驻主体，S-19收款主体为不同统一社会信用代码的第三方，二者主体法律同一性不成立，均退回。

五、合同条款核对
20家×7项共140项条款比对，一致134项、偏差6项。硬偏差3项均在S-17：合同费率4.50%低于审批5.00%、合同保证金45000.00元低于审批50000.00元、合同结算10天短于审批15天，须退回重审。软偏差3项为S-12响应小时36/退货10天与审批24小时/7天不一致，S-20合同费率5.30%高于审批5.00%的文本笔误。审批保证金合计990000.00元、合同保证金合计985000.00元、逐户差额合计5000.00元，桥接差0.00元。

六、分档与结构性观察
软缺陷共11项：证照临期3项、公章模糊2项、授权缺陷2项、更名证明缺失1项、合同条款软偏差3项；外部待决3项为S-14银行回执、S-15风控复核、S-16工商换证；硬阻断5项分布在S-17/S-18/S-19。产业带商家8家，补正后签7家中产业带4家，证照与公章操作缺陷更集中；主体更名3家均为品牌方；退回3家中贸易商2家，核心条款和收款主体风险更集中。执行上，可签7家由签约专员3天内排期，补正后签7家由商家管理专员7天内复核，暂缓3家由平台运营经理10天内跟踪外部核验，退回3家由招商运营专员5天内退回审批链。

七、交付要求
交付物须保留20家逐户五维状态、材料有效性、主体一致性、条款偏差、外部待决、软/硬缺陷、最终分档、执行动作、主责岗位、SLA和截止日。校验表须闭合20家、100项维度、140项条款、11项软缺陷、5项硬阻断、3项外部待决、四档20家和保证金桥接差0.00元。"""

steps=[
 "锁定口径：以2026-12-10为计划签署日，确认五维核验、缺陷分类、四档优先级和SLA以附件01为准。",
 "复算材料有效性：逐户计算证照剩余天数，核对公章印文主体与清晰度、签署人类型和授权状态，区分证照临期、公章模糊、授权缺陷与硬阻断。",
 "比对主体一致性：以统一社会信用代码优先判断同一法律主体，核对签约、入驻、收款三方名称；对更名证据充分、缺失、换证中和主体替换分别定性。",
 "核对合同条款：按费率、保证金、结算天数、类目范围、合同期限、响应小时、退货天数7项逐条对照审批条件，拆分硬偏差与软偏差并桥接保证金差额。",
 "核验签署就绪：检查审批有效期、银行账户核验、风控复核和工商变更状态；外部待决不混入材料补正。",
 "分档并编制报告：按退回→暂缓→补正后签→可签输出逐户结论、执行动作、岗位、SLA和截止日；复核结论、维度、条款、缺陷和保证金勾稽差均为0。",
]

rubrics=[
 ["五维逐项核验完整且口径正确",f"20家均须完成M1~M5判定，共100项；通过83项、未通过17项；不得以总分或抽样替代逐户逐维判定","签约材料是多门禁组合，任一维度缺失都会导致分档和执行动作失真","附件01五维核验规则、交付物商家逐项核验/分档统计与执行",f"M1~M5通过数为{DIM_PASS['M1']}/{DIM_PASS['M2']}/{DIM_PASS['M3']}/{DIM_PASS['M4']}/{DIM_PASS['M5']}，合计83；判定项100，容差±0","允许调整列顺序，但每户每维结果、证据来源和未通过原因必须可追溯","只给可签名单、不列五维或把五维合并成一个材料齐全分数——逐项核验失败"],
 ["证照有效期复算正确","证照剩余天数须按计划签署日复算；最小10天、最大264天、均值130.05天；S-02为30天通过边界，S-05/S-08/S-20临期","证照临期是材料有效性的核心边界，不能用‘证照未过期’替代剩余天数阈值","附件03证照台账、交付物材料有效性复算","S-05=29天、S-08=10天、S-20=20天；S-02=30天通过；均值130.05天，容差±0.01天","允许增加到期提醒，但不得改变30天阈值和日期差口径","按月份估算、用生成报告日而非计划签署日、把29天也判通过——证照核验错误"],
 ["公章与授权核验正确","S-06/S-08公章主体一致但模糊，S-09授权过期，S-20授权缺失；M2通过16家、未通过4家","公章和授权决定签署文本是否可执行，模糊印文与授权失效属于可补正材料缺陷","附件03公章授权台账、交付物材料有效性复算","公章模糊2项、授权缺陷2项；M2通过16家，容差±0","允许将缺章和模糊分列，但主体一致且可辨认时不得上升为退回","只看是否有公章图片、不核对印文主体，或把授权过期当外部待决——材料有效性错误"],
 ["主体一致性比对正确","S-04更名证据充分可签；S-11证明缺失补正；S-16换证中暂缓；S-18签约主体替换、S-19收款主体异常退回；M3通过16家","统一社会信用代码优先于名称，更名证据状态决定同一法律主体是否成立","附件02/03/05、交付物主体一致性比对","主体硬阻断2家、更名软缺陷1家、换证待决1家；M3通过16家，容差±0","允许增加股权关联说明，但不得用集团关联替代同一法律主体","只看名称相同与否、忽略USCC，或允许第三方收款主体签署——主体一致性错误"],
 ["合同条款逐项核对正确",f"140项条款比对中一致134项、偏差6项；硬偏差3项均在S-17，软偏差3项为S-12两项和S-20一项","条款核对必须逐项对照审批条件，核心商务条款偏离会触发退回重审","附件04合同条款对照、交付物合同条款核对","条款偏差6项=硬3+软3；审批保证金990000.00元、合同保证金985000.00元、差额5000.00元，容差±0.01","允许增加更多条款字段，但7项指定条款不得缺漏，硬/软方向不得颠倒","只检查合同是否盖章、不对照审批条件，或把费率降低当作可补正笔误——条款核对错误"],
 ["签约结论四档与优先级正确",f"可签7家、补正后签7家、暂缓3家、退回3家；退回优先于暂缓，暂缓优先于补正后签","四档决定签署排期和审批链走向，硬阻断、外部待决、软缺陷必须分层","附件01分档规则、交付物商家逐项核验/分档统计与执行",f"四档为{CNT['可签']}/{CNT['补正后签']}/{CNT['暂缓']}/{CNT['退回']}，合计20；容差±0家","允许并列展示通过维度数，但最终档位必须按缺陷优先级互斥","把暂缓当补正、把退回户安排签约、或仅按未通过维度数量排序——分档错误"],
 ["边界判例识别正确","必须明确S-02证照30天通过、S-05证照29天临期、S-04更名证据充分、S-11证明缺失、S-06/S-08公章模糊、S-17条款硬偏差","边界判例检验规则是否被机械套用，尤其是一天之差、证据状态和偏差方向","附件03/04、交付物材料有效性复算/主体一致性比对/合同条款核对","上述6类判例均须出现；关键天数30/29、费率5.00%/4.50%，容差±0","允许增加其他判例，但不得遗漏brief要求的证照临期、主体更名、条款偏差、盖章模糊","把30天和29天同判、把更名一律否决、把公章模糊一律退回——边界识别失败"],
 ["补正、暂缓与退回执行路径正确","补正后签7家须列具体补正项；暂缓3家分别跟踪银行回执、风控复核、工商换证；退回3家退回审批链；岗位和SLA须匹配","分档只有转化为执行队列才可落地，补正材料和外部待决不能混同","交付物分档统计与执行/执行队列","可签3天、退回5天、补正7天、暂缓10天；岗位为签约/商家管理/平台运营/招商运营，容差±0","允许调整沟通措辞，但责任岗位、SLA和后续动作必须互斥可追溯","只写‘通知商家’或‘继续审核’，不区分补正、暂缓、退回——执行路径失败"],
 ["统计闭合、舍入与金额桥接正确","结论四档合计20；维度83+17=100；条款134+6=140；软缺陷11、硬阻断5、外部待决3均分项闭合；保证金桥接差0.00元","审计底稿必须可复算，计数和金额勾稽差决定报告可信度","交付物核验结论总览/分档统计与执行/合同条款核对","百分比为35.000000%/35.000000%/15.000000%/15.000000%；金额Decimal+ROUND_HALF_UP两位，桥接差0.00","允许增加校验项，但不得改变分母、互斥分类、精度或桥接口径","百分比只保留2位、类别重叠、条款或缺陷计数不闭合、保证金差额无桥接——统计错误"],
 ["签约治理结构性观察与建议（加分项）","提出至少1条基于实算结果的结构性观察，如产业带补正集中、品牌方更名证据分层、贸易商退回风险集中，或建立证照30天预警与公章扫描质检","加分项考察把核验底稿转化为招商签约治理机制的能力","交付物分档统计与执行、核验结论总览","建议必须引用具体商家、数量、金额、比例或缺陷类型，不得为空泛表述","允许其他等价观察，如按来源类型分层SLA或前置银行核验","只复述分档结果、无数据支撑，或建议绕过硬阻断直接签署——不构成加分"],
]

spec={
 "tid":TID,"s2":"平台招商工作流","s3":"核验商家签约材料","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"8年平台招商、商家准入与签约管理经验，主导过入驻审批后签约材料核验、合同条款对照、主体一致性与收款主体风险排查；熟悉证照有效期、公章授权、工商更名证据、核心商务条款偏差、银行/风控/工商外部核验状态及可签、补正后签、暂缓、退回四档分档；能够把签约材料底稿转化为可审计、可复算、可执行的签约核验报告。",
 "prompt":prompt,
 "attach_list":"附件01_签约核验任务书与分档规则.xlsx；附件02_审批通过商家签约清单.xlsx；附件03_证照公章与授权材料台账.xlsx；附件04_合同条款与审批条件对照表.xlsx；附件05_签署就绪与外部核验状态.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为签约材料核验不是单表盖章检查。附件01固化五维核验、缺陷分类、四档优先级和SLA；附件02提供审批通过商家、入驻主体、计划签约主体和审批有效期；附件03提供证照到期、公章印文、授权状态和更名证据；附件04提供7项审批条件与合同条款对照；附件05提供银行、风控、工商变更等外部核验状态。缺任一附件，材料有效性、主体一致性、条款偏差、外部待决或最终分档均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"入驻审批通过商家签约材料核验报告.xlsx（deliverables/，8个工作表：核验结论总览/材料有效性复算/主体一致性比对/合同条款核对/签署就绪核验/商家逐项核验/分档统计与执行/核验说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含8张工作表：总览给出批次口径、结论、缺陷和保证金桥接；材料有效性复算保留证照天数、公章和授权；主体一致性比对保留三方主体、USCC和更名证据；合同条款核对保留20家×7项对照与偏差方向；签署就绪核验保留审批、银行、风控、工商状态；逐项核验给出五维和最终分档；统计执行表闭合计数并生成队列；说明表保存审计口径。该底稿是签约排期、补正通知、暂缓跟踪和退回重审的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"签约专员"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="材料有效性核验 \\|\\|\\| 主体一致性比对 \\|\\|\\| 合同条款核对 \\|\\|\\| 签约结论分档 \\|\\|\\| 结构性观察 [5/5]"
task_md=f'''---
title: 核验商家签约材料 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 核验商家签约材料 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 平台招商工作流 |
| 三级Skill | 核验商家签约材料 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 2026年12月签约材料核验批次。计划签署日为2026-12-10，对象是20家入驻审批已通过、待签署平台合作协议的商家。任务链路为材料有效性核验→主体一致性比对→合同条款核对→签署就绪核验→可签/补正后签/暂缓/退回四档分档→执行队列与结构性观察。

## 与同波其他题区隔

- 本题只做**签约材料核验与签约结论分档**，不重做入驻审批，不计算保证金实收，不执行权限开通。
- 核心证据是证照有效期、公章与授权、签约/入驻/收款主体一致性、7项合同条款、审批/银行/风控/工商就绪状态。
- 结论为可签、补正后签、暂缓、退回四档；外部待决与材料补正严格区分。
- 边界判例包括证照30/29天、主体更名证据充分/缺失/换证中、核心条款偏差、公章模糊。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组三契约；`ability_pick=[0,1,2,3,4]`。能力串保持原文 `[5/5]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 商家：20家；维度：5项/家；判定项：100项，通过83项、未通过17项。
- 最终结论：可签{CNT['可签']}、补正后签{CNT['补正后签']}、暂缓{CNT['暂缓']}、退回{CNT['退回']}，合计{sum(CNT.values())}。
- 五维通过数：M1 {DIM_PASS['M1']}、M2 {DIM_PASS['M2']}、M3 {DIM_PASS['M3']}、M4 {DIM_PASS['M4']}、M5 {DIM_PASS['M5']}。
- 条款：20家×7项=140项，一致{TERM_MATCHES}、偏差{TERM_DEVIATIONS}（硬{TERM_HARD}/软{TERM_SOFT}）。
- 证照：剩余天数最小{min(LICENSE_VALUES)}天、最大{max(LICENSE_VALUES)}天、均值{LICENSE_AVG:.2f}天；S-02为30天边界。
- 缺陷：软缺陷{SOFT_TOTAL}项、硬阻断{HARD_TOTAL}项、外部待决{PENDING_TOTAL}项。
- 保证金：审批{DEP_APPROVED_TOTAL:.2f}元、合同{DEP_CONTRACT_TOTAL:.2f}元、逐户差额{DEP_DELTA_TOTAL:.2f}元，桥接差0.00元。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_签约核验任务书与分档规则.xlsx、附件02_审批通过商家签约清单.xlsx、附件03_证照公章与授权材料台账.xlsx、附件04_合同条款与审批条件对照表.xlsx、附件05_签署就绪与外部核验状态.xlsx
- `deliverables/`（1）：入驻审批通过商家签约材料核验报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 核验商家签约材料 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 核验商家签约材料

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 平台招商工作流 |
| 三级Skill | 核验商家签约材料 |
| 场景 | 入驻审批通过商家的签约材料核验批次：材料有效性、主体一致性、合同条款、签署就绪与四档分档 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：材料有效性核验、主体一致性比对、合同条款核对、签约结论分档、结构性观察。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 计划签署日：2026-12-10；批次关闭目标：2026-12-31。
- 对象：20家入驻审批已通过商家；20×5=100项维度判定、20×7=140项条款比对。
- 材料有效性：证照剩余有效期≥30天；公章印文主体一致且清晰；授权代理须授权有效。
- 主体一致性：统一社会信用代码优先于名称；更名证据充分、缺失、换证中分层处理。
- 合同条款：费率、保证金、结算天数、类目范围为核心条款；期限、响应、退货为可修正条款。
- 分档优先级：退回→暂缓→补正后签→可签。

## 与同波题目的实质区隔

本题是“核验商家签约材料”P1题，处于入驻审批通过之后、正式签署之前。它不分析招商供给缺口，不提交入驻审批，不筛选目标商家，也不执行签约后的权限开通或保证金收缴。与审批类题目相比，本题重点是签约材料、主体同一性和合同文本是否与审批条件一致；与商家管理类题目相比，本题输出的是签署前置质量门禁。

## 关键数字（stats.json实算）

- 结论：可签{CNT['可签']}、补正后签{CNT['补正后签']}、暂缓{CNT['暂缓']}、退回{CNT['退回']}；合计{sum(CNT.values())}，闭合差{CLOSURE_DIFFS['result_count']}。
- 判例：可签={ids_text['可签']}；补正={ids_text['补正后签']}；暂缓={ids_text['暂缓']}；退回={ids_text['退回']}。
- 维度：通过{TOTAL_DIM_PASS}、未通过{TOTAL_DIM_FAIL}，合计{TOTAL_DIM}；通过数分布为5维{PASS_COUNT_DIST[5]}家、4维{PASS_COUNT_DIST[4]}家、3维{PASS_COUNT_DIST[3]}家、2维{PASS_COUNT_DIST[2]}家。
- 条款：140项比对=一致{TERM_MATCHES}+偏差{TERM_DEVIATIONS}；偏差拆分硬{TERM_HARD}+软{TERM_SOFT}。
- 证照：最小{min(LICENSE_VALUES)}天、最大{max(LICENSE_VALUES)}天、均值{LICENSE_AVG:.2f}天；临期S-05/S-08/S-20。
- 缺陷：软缺陷{SOFT_TOTAL}=证照{SOFT_BREAKDOWN['证照临期']}+公章{SOFT_BREAKDOWN['公章模糊']}+授权{SOFT_BREAKDOWN['授权缺陷']}+更名证明{SOFT_BREAKDOWN['更名证明缺失']}+条款{SOFT_BREAKDOWN['合同条款软偏差']}；硬阻断{HARD_TOTAL}；外部待决{PENDING_TOTAL}。
- 保证金：审批{DEP_APPROVED_TOTAL:.2f}元、合同{DEP_CONTRACT_TOTAL:.2f}元、差额{DEP_DELTA_TOTAL:.2f}元；桥接差{CLOSURE_DIFFS['deposit_bridge']:.2f}元。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_签约核验任务书与分档规则.xlsx、附件02_审批通过商家签约清单.xlsx、附件03_证照公章与授权材料台账.xlsx、附件04_合同条款与审批条件对照表.xlsx、附件05_签署就绪与外部核验状态.xlsx
- deliverables/：入驻审批通过商家签约材料核验报告.xlsx（{len(wb.sheetnames)}表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- attempt_input/：不创建

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
'''
doc_dir=os.path.join(ROOT,"docs","tasks"); os.makedirs(doc_dir,exist_ok=True)
doc_path=os.path.join(doc_dir,f"{TID}.md")
open(doc_path,"w",encoding="utf-8").write(doc_md)

BANNED=['朵'+'芽','Do'+'oya','do'+'oya','乐'+'购'+'优'+'品']
def scan_forbidden():
    hits=[]; paths=[]
    for base,dirs,files in os.walk(PKG):
        dirs[:]=[d for d in dirs if d!='__pycache__']
        for fn in files: paths.append(os.path.join(base,fn))
    if os.path.exists(doc_path): paths.append(doc_path)
    for p in dict.fromkeys(paths):
        if p.endswith('.xlsx'):
            with zipfile.ZipFile(p) as z:
                text='\n'.join(z.read(n).decode('utf-8','ignore') for n in z.namelist() if n.endswith('.xml'))
        else:
            text=open(p,encoding='utf-8',errors='ignore').read()
        for word in BANNED:
            if word in text: hits.append((os.path.relpath(p,PKG),word))
    return hits
brand_hits=scan_forbidden()
assert not brand_hits,brand_hits

junk=[]
for base,dirs,files in os.walk(PKG):
    if '__pycache__' in dirs: junk.append(os.path.join(base,'__pycache__'))
    for fn in files:
        if fn == '.DS_Store': junk.append(os.path.join(base,fn))
assert not junk,junk

stats=dict(stats_core)
stats.update({
 "tid":TID,"generated_date":TODAY,"sign_date":SIGN_DATE.isoformat(),"batch_close":BATCH_CLOSE.isoformat(),
 "license_min_days":LICENSE_MIN_DAYS,
 "merchant_summary":{m["id"]:dict(shop=m["shop"],category=m["category"],source_type=m["source_type"],license_remaining_days=m["license_remaining_days"],dimension_pass_count=m["dimension_pass_count"],failed_dimensions=m["failed_dimensions"],term_deviation_count=m["term_deviation_count"],hard_count=m["hard_count"],pending_count=m["pending_count"],soft_count=m["soft_count"],result=m["result"],owner=m["owner"],sla_days=m["sla_days"],due_date=m["due_date"].isoformat(),boundary=m["boundary"]) for m in MB},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits,"junk_scan_hits":junk})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","results":stats["result_counts"],"dimension_pass_total":TOTAL_DIM_PASS,"term_matches":TERM_MATCHES,"soft_defect_total":SOFT_TOTAL,"hard_blocker_total":HARD_TOTAL,"external_pending_total":PENDING_TOTAL,"deposit_delta_total":stats["deposit_delta_total"]},ensure_ascii=False))
