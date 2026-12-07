#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037491399659318 商业合同与争议工作流 > 核验合同主体权限（P1，meta_hit=true）
场景：2026 Q3 棉朵BloomBaby 海外子公司与欧美拉美合作方（3PL 海外仓 / 合作门店 LA-P01、NY-P01、SEA-P01 /
      海外进口商，USD/EUR/MXN 按 USD/CNY=7.10、EUR/CNY=7.80、MXN/CNY=0.41 统一折算）
      15 份跨境商业合同（XCT-01~XCT-15）境外主体存续适格性、英文 POA / Board Resolution 签署权限与
      越权担保识别核验（与 T2 国内业务线纯 CNY 核验彻底区隔）。
产出：attachments/ 5份xlsx + deliverables/跨境合同主体权限核验报告.xlsx（5个Sheet含真实Excel公式） + tmp/stats.json
"""
import json
import os
import sys
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from xlsx_common import autowidth, pct, style_header, wrap_all, write_title

TID = "7709037491399659318"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF = "2026-07-01"
FX_RATES = {
    "USD": Decimal("7.10"),
    "EUR": Decimal("7.80"),
    "MXN": Decimal("0.41"),
    "CNY": Decimal("1.00"),
}
LARGE_DUAL_CNY = Decimal("2000000.00")
BOARD_RES_CNY = Decimal("3500000.00")
APOSTILLE_MIN_CNY = Decimal("1000000.00")

SECT_FONT = Font(bold=True, size=11, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
TOTAL_FILL = PatternFill("solid", fgColor="F2F2F2")
PASS_FILL = PatternFill("solid", fgColor="E2EFDA")
WARN_FILL = PatternFill("solid", fgColor="FFF2CC")
FAIL_FILL = PatternFill("solid", fgColor="FCE4D6")
THIN_SIDE = Side(style="thin", color="D9D9D9")
CELL_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)


def d2(val):
    return Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def f2(val):
    return float(d2(val))


def to_cny(amount, curr):
    rate = FX_RATES[curr]
    return f2(Decimal(str(amount)) * rate)


def to_usd_ref(cny_val):
    return f2(Decimal(str(cny_val)) / FX_RATES["USD"])


def sum2(vals):
    return float(sum((Decimal(str(x)) for x in vals), Decimal("0.00")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def put_note(ws, row, text, ncol=8):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    if ncol > 1:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)


def put_table(ws, start_row, headers, rows, widths=None, fmts=None, total_row=False):
    ncol = len(headers)
    for ci, h in enumerate(headers, 1):
        cell = ws.cell(row=start_row, column=ci, value=h)
        cell.border = CELL_BORDER
    style_header(ws, start_row, ncol)
    for ri, row_vals in enumerate(rows, start_row + 1):
        is_tot = total_row and (ri == start_row + len(rows))
        for ci, val in enumerate(row_vals, 1):
            c = ws.cell(row=ri, column=ci, value=val)
            c.alignment = Alignment(wrap_text=True, vertical="top")
            c.border = CELL_BORDER
            if fmts and ci in fmts:
                c.number_format = fmts[ci]
            if is_tot:
                c.font = Font(bold=True)
                c.fill = TOTAL_FILL
    if widths:
        autowidth(ws, widths)
    return start_row + len(rows)


# ============ 1. 我方境外子公司存续台账 & 境外合作方尽调台账（附件02） ============
OUR_ENTITIES = [
    ("ENT-01", "BloomBaby US Inc.", "US (Delaware)", "EIN 88-4120934 / DE-7049281", "2023-06-12",
     "Good Standing有效", "2026-12-31", "林致远 (US GM)", "禁止子公司未经母公司Board Resolution提供母公司连带担保",
     "北美主力运营主体，覆盖LA-P01/NY-P01/SEA-P01门店及美西美东3PL仓"),
    ("ENT-02", "BloomBaby EU GmbH", "Germany (Munich)", "HRB 284910 / DE351908214", "2024-02-18",
     "Good Standing有效", "2026-11-30", "顾承泽 (Managing Director)", "德国Prokura及英文POA须登记范围一致，禁止无授权无限赔偿担保",
     "欧洲泛欧运营主体，覆盖Amazon DE/UK、Shopify独立站及欧英3PL仓"),
    ("ENT-03", "BloomBaby LATAM S.A. de C.V.", "Mexico (CDMX)", "RFC BBL240915MX8", "2024-09-15",
     "Good Standing有效", "2026-10-31", "陈思琪 (Sole Administrator)", "墨西哥进口及3PL>=100万CNY合同须持已公证+Apostille英文/双语POA",
     "拉美主力运营主体，覆盖Mercado Libre MX及蒙特雷/墨西哥城进口清关"),
    ("ENT-04", "棉朵（杭州）跨境贸易有限公司", "China (Hangzhou)", "91330108MA2KL9082X", "2023-03-01",
     "Good Standing有效", "长期有效", "周明远 (法定代表人)", "总部统一出口与国际干线签约主体；大额>=350万CNY须董事会决议",
     "中国总部跨境贸易主体，统筹全球海空运干线及子公司担保审批管控"),
]
OUR_ENT_MAP = {e[1]: {
    "ent_id": e[0], "name": e[1], "jurisdiction": e[2], "reg_no": e[3], "inc_date": e[4],
    "status": e[5], "valid_until": e[6], "rep": e[7], "guarantee_rule": e[8], "note": e[9],
} for e in OUR_ENTITIES}

COUNTERPARTIES = [
    ("CP-01", "Pacific Coast BabyHub LLC", "US (California)", "合作门店", "LA-P01", "CA-LLC-202109482",
     "Active/Good Standing", "2027-03-31", "通过", "授权董事 Sarah Miller 签署；W-9与洛杉矶营业执照齐备"),
    ("CP-02", "EuroGreen Compliance AG", "Germany (Berlin)", "跨境平台/合规", "Amazon DE/UK", "HRB 194022 B",
     "Active/Good Standing", "2027-01-31", "通过", "双Prokurist联合或CEO单签；LUCID/WEEE官方资质有效"),
    ("CP-03", "Atlantic Fulfillment 3PL Inc.", "US (New Jersey)", "3PL海外仓", "NY-P01 / US-3PL", "NJ-0450891220",
     "Active/Good Standing", "2027-02-28", "通过", "VP Operations David Chen 授权签署；美东保税仓险种有效"),
    ("CP-04", "Logística del Norte Monterrey S.A. de C.V.", "Mexico (Nuevo León)", "3PL海外仓", "Mercado Libre MX / MX-3PL", "RFC LNM1903227K1",
     "Active/Good Standing", "2026-12-31", "通过", "Sole Administrator Carlos Vega 签署；已验海牙认证及仓库消防"),
    ("CP-05", "Seattle Sprout Retail LLC", "US (Washington)", "合作门店", "SEA-P01", "WA-UBI-604891234",
     "Active/Good Standing", "2027-04-30", "通过", "Managing Member Emily Carter 签署；西雅图旗舰合作店资质正常"),
    ("CP-06", "Rhenus BabyLogistik GmbH", "Germany (Munich)", "3PL海外仓", "EU-3PL / Amazon DE/UK", "HRB 112840 / DE118904521",
     "Active/Good Standing", "2027-06-30", "通过", "董事总经理 Hans Weber 签署；欧盟AEO认证在期"),
    ("CP-07", "Pacific Horizon Freight Forwarding Ltd.", "Hong Kong SAR", "跨境物流干线", "US-3PL / EU-3PL", "HK-BR-69401822",
     "Active/Good Standing", "2027-05-31", "通过", "NVOCC无船承运人资质有效；法定代表人授权完备"),
    ("CP-08", "Thames Nursery Fulfillment Ltd.", "United Kingdom (London)", "3PL海外仓", "Amazon UK / UK-3PL", "UK-Co-11894023",
     "Active/Good Standing", "2027-03-31", "通过", "英国Companies House正常存续；UK EORI与仓配保险有效"),
    ("CP-09", "Manhattan TotCo Retail Inc.", "US (New York)", "合作门店", "NY-P01", "NY-DOS-5829104",
     "Active/Good Standing", "2027-01-31", "通过", "CEO Michael Ross 签署；NY-P01扩店信用授信额度核验对象"),
    ("CP-10", "Grupo Importador Azteca S.A. de C.V.", "Mexico (CDMX)", "海外进口商", "Mercado Libre MX", "RFC GIA170811PQ4",
     "Active/Good Standing", "2027-02-28", "通过", "墨西哥Padron de Importadores持证进口商；NOM清关代理有效"),
    ("CP-11", "WestCoast Tote Logistics LLC", "US (California)", "3PL海外仓", "LA-P01 / US-3PL", "CA-LLC-202344109",
     "Active/Good Standing", "2027-03-31", "通过", "运营副总裁 Alan Park 签署；洛杉矶短驳仓配服务正常"),
    ("CP-12", "Berlin Mamas Media GmbH", "Germany (Berlin)", "跨境平台营销", "Shopify 独立站", "HRB 230941 B",
     "Active/Good Standing", "2027-01-31", "通过", "商务总监 Anna Becker 签署；KOL合规声明已备（但含无限担保条款）"),
    ("CP-13", "Aduanas y Comercio Maya S.A. de C.V.", "Mexico (CDMX)", "海外进口商", "Mercado Libre MX", "RFC ACM180504TR2",
     "Active/Good Standing", "2027-04-30", "通过", "法定代理 Mateo Ruiz 签署；墨西哥海关经纪牌照在期"),
    ("CP-14", "Starlight Mom Creators Agency Inc.", "US (California)", "跨境平台营销", "TikTok Shop US", "CA-Corp-C4829103",
     "Active/Good Standing", "2027-05-31", "通过", "VP Partnerships Chloe Evans 签署；MCN机构税务表格W-9有效"),
    ("CP-15", "Emerald Isle Cargo & Customs Ltd.", "Ireland / UK", "海外进口商", "Amazon UK / EU-3PL", "IE-CRO-649201",
     "Suspended(停业/税务异常)", "2026-05-31", "高风险预警", "爱尔兰CRO年报逾期致Suspended且VAT税号被冻结，KYC证明已于2026-05-31过期"),
    ("CP-16", "Nordic Stroller Distribution AB", "Sweden (Stockholm)", "合作门店", "EU-Retail", "SE-559182-4410",
     "Active/Good Standing", "2027-06-30", "通过", "备选北欧经销合作方，尽调合格暂未纳入Q3待签批次"),
    ("CP-17", "Andes Baby Importadora SpA", "Chile (Santiago)", "海外进口商", "LATAM-Reserve", "CL-RUT-77.412.890-3",
     "Active/Good Standing", "2027-05-31", "通过", "备选拉美南美进口商，尽调合格暂未纳入Q3待签批次"),
]
CP_MAP = {c[1]: {
    "cp_id": c[0], "name": c[1], "country": c[2], "cp_type": c[3], "site": c[4],
    "reg_no": c[5], "status": c[6], "kyc_until": c[7], "sanction": c[8], "note": c[9],
} for c in COUNTERPARTIES}


# ============ 2. 签署人名册与 Q3 前期已占额度（附件04） ============
SIGNATORIES = [
    ("EMP-US01", "林致远", "Daniel Lin", "BloomBaby US Inc. / 北美渠道部", "北美渠道总监", "在职正常", "海外运营VP", "POA-2026-001", "BR-2026-01"),
    ("EMP-US02", "赵语嫣", "Vivian Zhao", "BloomBaby US Inc. / 北美品牌部", "北美品牌营销经理", "在职正常", "林致远", "POA-2026-002", "BR-2026-01"),
    ("EMP-US03", "周子轩", "Jason Zhou", "BloomBaby US Inc. / 北美仓储部", "美东仓库运营经理", "在职正常", "林致远", "POA-2026-003", "转授权自POA-2026-001"),
    ("EMP-US04", "孙浩然", "Howard Sun", "BloomBaby US Inc. / 北美大客户部", "北美大客户与授信经理", "在职正常", "林致远", "POA-2026-010", "BR-2026-05(排除母公司担保)"),
    ("EMP-US05", "郭俊杰", "Kevin Guo", "BloomBaby US Inc. / 美西门店运营组", "美西门店陈列专员", "在职正常", "赵语嫣", "POA-2026-011", "拟转授权自POA-2026-002(禁止)"),
    ("EMP-US06", "韩瑞霖", "Ryan Han", "BloomBaby US Inc. / 北美社媒组", "北美社媒合作经理", "在职正常", "赵语嫣", "POA-2026-012", "BR-2026-01(已于08-31到期)"),
    ("EMP-US07", "郑博", "Bob Zheng", "BloomBaby US Inc. / 原北美拓展组", "原北美渠道经理", "已离职(POA已撤销)", "无", "POA-2026-013", "已撤销"),
    ("EMP-EU01", "苏婉清", "Claire Su", "BloomBaby EU GmbH / 欧洲合规部", "欧洲区法务与合规经理", "在职正常", "顾承泽", "POA-2026-004", "BR-2026-01"),
    ("EMP-EU02", "顾承泽", "Victor Gu", "BloomBaby EU GmbH / 欧洲管理层", "欧洲区总经理", "在职正常", "集团CEO", "POA-2026-005", "BR-2026-01"),
    ("EMP-EU03", "许明哲", "Martin Xu", "BloomBaby EU GmbH / 欧陆仓储部", "欧陆仓储运营经理", "在职正常", "顾承泽", "POA-2026-009", "BR-2026-01(仅限EU不含UK)"),
    ("EMP-MX01", "陈思琪", "Sophia Chen", "BloomBaby LATAM S.A. de C.V. / 拉美管理层", "拉美运营总经理", "在职正常", "海外运营VP", "POA-2026-006", "BR-2026-01; BR-2026-02"),
    ("EMP-MX02", "何文博", "Victor He", "BloomBaby US Inc. / 北美供应链组(原拉美进口主管)", "北美供应链专员", "跨区调岗(原POA未更新)", "林致远", "POA-2026-007", "2026-06-15已调离LATAM"),
    ("EMP-MX03", "张若曦", "Rachel Zhang", "BloomBaby LATAM S.A. de C.V. / 拉美进口组", "拉美新任进口主管", "在职正常", "陈思琪", "POA-2026-014", "Q4待生效POA(10-01起)"),
    ("EMP-HQ01", "沈博远", "Brian Shen", "棉朵（杭州）跨境贸易有限公司 / 全球供应链中心", "全球供应链总监", "在职正常", "集团COO", "POA-2026-008", "BR-2026-01"),
]
SIG_MAP = {f"{s[1]}({s[0]})": {
    "emp_id": s[0], "name": s[1], "en_name": s[2], "dept": s[3], "title": s[4],
    "emp_status": s[5], "manager": s[6], "poa_id": s[7], "br_note": s[8],
} for s in SIGNATORIES}

# Q3前期已占额度明细（附件04 Sheet2，真实已签流水）
PRIOR_USAGE = [
    ("PRIOR-01", "2026-07-02", "POA-2026-001", "林致远(EMP-US01)", "BloomBaby US Inc.", "LA-P01合作门店暑期前置补货单", "USD", 180000.00, "已归档生效"),
    ("PRIOR-02", "2026-07-03", "POA-2026-005", "顾承泽(EMP-EU02)", "BloomBaby EU GmbH", "Amazon DE 7月初保税仓续租单", "EUR", 100000.00, "已归档生效"),
    ("PRIOR-03", "2026-07-04", "POA-2026-006", "陈思琪(EMP-MX01)", "BloomBaby LATAM S.A. de C.V.", "ML MX 7月头程清关分拨结算单", "MXN", 1500000.00, "已归档生效"),
    ("PRIOR-04", "2026-07-05", "POA-2026-010", "孙浩然(EMP-US04)", "BloomBaby US Inc.", "US东部母婴渠道7月分销首批供货", "USD", 130000.00, "已归档生效"),
    ("PRIOR-05", "2026-07-06", "POA-2026-002", "赵语嫣(EMP-US02)", "BloomBaby US Inc.", "NY-P01暑期快闪联名陈列推广单", "USD", 60000.00, "已归档生效"),
    ("PRIOR-06", "2026-07-07", "POA-2026-008", "沈博远(EMP-HQ01)", "棉朵（杭州）跨境贸易有限公司", "7月美西欧洲常规海运头程订舱单", "USD", 200000.00, "已归档生效"),
]
PRIOR_BY_POA = defaultdict(float)
PRIOR_ROWS = []
for pid, pdate, poa_id, sig, ent, pname, curr, amt, st in PRIOR_USAGE:
    cny = to_cny(amt, curr)
    PRIOR_BY_POA[poa_id] = sum2([PRIOR_BY_POA[poa_id], cny])
    PRIOR_ROWS.append({
        "prior_id": pid, "sign_date": pdate, "poa_id": poa_id, "signatory": sig,
        "entity": ent, "name": pname, "curr": curr, "amt": amt,
        "rate": float(FX_RATES[curr]), "amt_cny": cny, "status": st,
    })

HIST_INCIDENTS = [
    ("HOV-2025-01", "2025-11-18", "BloomBaby EU GmbH", "EUR折算误用USD汇率", "采购主管将EUR 270k按7.10错算为191.7万CNY跳过200万双签线，实际EUR*7.80=210.6万触发越权审计整改"),
    ("HOV-2025-02", "2025-12-09", "BloomBaby LATAM S.A. de C.V.", "未海牙公证POA签墨西哥IOR被海关退件", "墨西哥进口代理合同因使用内部未公证英文POA被海关拒认授权，导致货物滞港14天并产生滞港费"),
    ("HOV-2026-01", "2026-02-20", "BloomBaby US Inc.", "无转委托权擅自转签3PL补充协议", "区域经理未确认主POA禁止转委托条款即转授下属签仓配协议，被认定无权代理并重新追认"),
    ("HOV-2026-02", "2026-04-12", "BloomBaby US Inc.", "子公司高管越权签发母公司连带担保", "合作门店信用协议夹带母公司连带保证担保条款且无母公司董事会决议，触发集团合规问责"),
]


# ============ 3. 英文 POA 台账 & Board Resolution 台账（附件03） ============
POAS_DEF = [
    ("POA-2026-001", "Limited Power of Attorney - North America Channels & 3PL", "BloomBaby US Inc.",
     "林致远(EMP-US01)", "常设英文POA", "直接授权", 2000000.00, 5000000.00,
     "合作门店经销供货;3PL海外仓服务", "US", "允许转委托", "不含担保兜底或排他", "已公证+Apostille",
     "2026-01-01", "2026-12-31", "Effective有效"),
    ("POA-2026-002", "Limited Power of Attorney - US Brand & Retail Marketing", "BloomBaby US Inc.",
     "赵语嫣(EMP-US02)", "常设英文POA", "直接授权", 1136000.00, 2500000.00,
     "跨境平台营销;合作门店品牌推广", "US", "禁止转委托", "不含担保兜底或排他", "已公证+Apostille",
     "2026-03-01", "2026-12-31", "Effective有效"),
    ("POA-2026-003", "Sub-Delegation Power of Attorney - East Coast 3PL", "BloomBaby US Inc.",
     "周子轩(EMP-US03)", "专项代理转委托POA", "林致远(EMP-US01)->POA-2026-001", 1400000.00, 2000000.00,
     "3PL海外仓服务", "US", "禁止转委托", "不含担保兜底或排他", "已公证+Apostille",
     "2026-07-01", "2026-09-30", "Effective有效"),
    ("POA-2026-004", "Limited Power of Attorney - Europe Legal & Compliance SaaS", "BloomBaby EU GmbH",
     "苏婉清(EMP-EU01)", "常设英文POA", "直接授权", 1500000.00, 3000000.00,
     "IT跨境合规SaaS;欧洲VAT/EPR合规", "EU, UK", "禁止转委托", "不含担保兜底或排他", "已公证+Apostille",
     "2026-01-01", "2026-12-31", "Effective有效"),
    ("POA-2026-005", "General Commercial Power of Attorney - Europe Managing Director", "BloomBaby EU GmbH",
     "顾承泽(EMP-EU02)", "常设英文POA", "直接授权", 3000000.00, 6000000.00,
     "3PL海外仓服务;合作门店经销供货;跨境物流干线;海外进口代理", "EU, UK", "允许转委托", "不含担保兜底或排他", "已公证+Apostille",
     "2026-01-01", "2026-12-31", "Effective有效"),
    ("POA-2026-006", "Poder Especial y Limitado - LATAM Operations & IOR", "BloomBaby LATAM S.A. de C.V.",
     "陈思琪(EMP-MX01)", "常设英文POA", "直接授权", 2000000.00, 4500000.00,
     "3PL海外仓服务;海外进口代理;拉美物流清关", "MX", "禁止转委托", "不含担保(排他须BR批准)", "已公证+Apostille",
     "2026-01-01", "2026-12-31", "Effective有效"),
    ("POA-2026-007", "Limited Power of Attorney - Mexico Import Customs Agency", "BloomBaby LATAM S.A. de C.V.",
     "何文博(EMP-MX02)", "常设英文POA", "直接授权", 1200000.00, 2400000.00,
     "海外进口代理", "MX", "禁止转委托", "不含担保兜底或排他", "内部英文POA未公证",
     "2026-01-01", "2026-12-31", "Effective有效"),
    ("POA-2026-008", "Global Supply Chain Master Freight Power of Attorney", "棉朵（杭州）跨境贸易有限公司",
     "沈博远(EMP-HQ01)", "常设英文POA", "直接授权", 4000000.00, 8000000.00,
     "物流干线运输;3PL海外仓服务", "GLOBAL", "允许转委托", "不含担保兜底或排他", "已公证+Apostille",
     "2026-01-01", "2026-12-31", "Effective有效"),
    ("POA-2026-009", "Limited Power of Attorney - Continental Europe 3PL", "BloomBaby EU GmbH",
     "许明哲(EMP-EU03)", "常设英文POA", "直接授权", 2000000.00, 3500000.00,
     "3PL海外仓服务", "EU(不含UK)", "禁止转委托", "不含担保兜底或排他", "已公证+Apostille",
     "2026-01-01", "2026-12-31", "Effective有效"),
    ("POA-2026-010", "Limited Power of Attorney - US Key Account & Credit", "BloomBaby US Inc.",
     "孙浩然(EMP-US04)", "常设英文POA", "直接授权", 1500000.00, 2000000.00,
     "合作门店经销供货", "US", "禁止转委托", "不含担保兜底或排他", "已公证+Apostille",
     "2026-01-01", "2026-12-31", "Effective有效"),
    ("POA-2026-011", "Draft Sub-Delegation POA - WestCoast 3PL Fulfillment", "BloomBaby US Inc.",
     "郭俊杰(EMP-US05)", "专项代理转委托POA", "赵语嫣(EMP-US02)->POA-2026-002", 900000.00, 1500000.00,
     "3PL海外仓服务", "US", "禁止转委托", "不含担保兜底或排他", "内部英文POA(US无需Apostille)",
     "2026-08-01", "2026-09-30", "Effective有效"),
    ("POA-2026-012", "Limited Power of Attorney - US TikTok Creator Operations", "BloomBaby US Inc.",
     "韩瑞霖(EMP-US06)", "常设英文POA", "直接授权", 1000000.00, 2000000.00,
     "跨境平台营销", "US", "禁止转委托", "不含担保兜底或排他", "已公证+Apostille",
     "2026-01-01", "2026-08-31", "Effective有效"),
    ("POA-2026-013", "Revoked POA - Former US Channel Manager", "BloomBaby US Inc.",
     "郑博(EMP-US07)", "备选撤销POA", "直接授权", 1000000.00, 2000000.00,
     "合作门店经销供货", "US", "禁止转委托", "不含担保兜底或排他", "已公证+Apostille",
     "2026-01-01", "2026-12-31", "Revoked已撤销"),
    ("POA-2026-014", "Pending Q4 POA - LATAM Import Operations", "BloomBaby LATAM S.A. de C.V.",
     "张若曦(EMP-MX03)", "待生效Q4 POA", "直接授权", 1800000.00, 3600000.00,
     "海外进口代理;3PL海外仓服务", "MX", "禁止转委托", "不含担保兜底或排他", "已公证+Apostille",
     "2026-10-01", "2027-09-30", "Pending待生效"),
]
POA_MAP = {p[0]: {
    "poa_id": p[0], "title_en": p[1], "principal": p[2], "attorney": p[3], "poa_type": p[4],
    "chain": p[5], "single_cap": p[6], "q3_cap": p[7], "scopes": p[8], "jurisdictions": p[9],
    "sub_right": p[10], "guarantee_auth": p[11], "notarization": p[12],
    "eff_from": p[13], "eff_to": p[14], "status": p[15],
} for p in POAS_DEF}
POA_BY_ATTORNEY = {p[3]: POA_MAP[p[0]] for p in POAS_DEF}

BOARD_RES_DEF = [
    ("BR-2026-01", "BloomBaby Holdings Board", "Omnibus Resolution on 2026 Overseas Subsidiary Standing POAs",
     "授权各海外子公司签发2026年度常设英文POA（不含个案担保及大额豁免）", 4000000.00,
     "不含担保兜底或排他", "未覆盖大额个案联签", "2026-01-01", "2026-12-31", "通用常设POA底稿", "有效"),
    ("BR-2026-02", "BloomBaby Holdings & LATAM Board", "Special Board Resolution - Monterrey 3PL Exclusivity (XCT-04)",
     "专项批准BloomBaby LATAM与Logística del Norte签署XCT-04蒙特雷3PL区域排他条款并授权陈思琪签署", 2000000.00,
     "批准区域排他独家授权", "专项覆盖XCT-04", "2026-06-25", "2026-12-31", "XCT-04", "有效"),
    ("BR-2026-03", "BloomBaby Holdings Board", "Q2 Europe Fulfillment Expansion Resolution (Closed)",
     "专项批准2026 Q2德国法兰克福仓续约（已归档关闭，不跨期适用Q3）", 3000000.00,
     "不含担保兜底或排他", "仅限Q2", "2026-04-01", "2026-06-30", "Q2历史合同", "已过期"),
    ("BR-2026-04", "棉朵杭州母公司董事会", "Group Compliance Directive Prohibiting Unauthorized Guarantees",
     "重申任何海外子公司及常设POA不得签署母公司连带担保、最低货量兜底或无限连带赔偿条款，违者越权无效", 0.00,
     "严禁未获批担保/兜底/无限赔偿", "红线禁令", "2026-01-01", "2026-12-31", "全集团合规红线", "有效"),
    ("BR-2026-05", "BloomBaby US Inc. Board", "US Subsidiary Own-Asset Credit Facility Resolution",
     "批准US子公司在150万CNY等值内使用自有存货授信，明确排除母公司连带保证担保及NY-P01超额授信", 1500000.00,
     "明确排除母公司连带保证担保", "仅限US自有授信", "2026-05-15", "2026-12-31", "不包含母公司担保", "有效"),
    ("BR-2026-06", "BloomBaby Holdings Board", "Draft Resolution - Q3 Global Ocean Freight Master Charter (XCT-07)",
     "拟议批准杭州总部XCT-07包船海运大额合同（尚处董事会秘书处会签草案，尚未正式表决生效）", 4000000.00,
     "不含担保兜底或排他", "拟覆盖XCT-07大额", "2026-07-01", "2026-12-31", "XCT-07", "Pending待董事会表决(未生效)"),
]
BR_MAP = {b[0]: {
    "br_id": b[0], "body": b[1], "title_en": b[2], "matter": b[3], "cap_cny": b[4],
    "guarantee_cov": b[5], "large_cov": b[6], "signed_date": b[7], "valid_to": b[8],
    "scope_ref": b[9], "status": b[10],
} for b in BOARD_RES_DEF}


# ============ 4. 15 份跨境待签商业合同（附件01 源数据） ============
# (cid, name, our_ent, cp_name, cp_type, site, ctype, juris, curr, orig_amt, sign_date, signatory, is_proxy, clause_flag, approval_no, note)
CONTRACTS_DEF = [
    ("XCT-01", "北美LA-P01合作门店Q3婴童推车与安全座椅联营供货协议", "BloomBaby US Inc.",
     "Pacific Coast BabyHub LLC", "合作门店", "LA-P01", "合作门店经销供货", "US",
     "USD", 220000.00, "2026-07-08", "林致远(EMP-US01)", "否", "无", "无",
     "LA-P01合作店Q3 BB-1000推车与CS-200座椅补货，常规买断供货"),
    ("XCT-02", "欧洲Amazon DE/UK泛欧合规与EPR环保回收年框协议", "BloomBaby EU GmbH",
     "EuroGreen Compliance AG", "跨境平台/合规", "Amazon DE/UK", "IT跨境合规SaaS", "EU",
     "EUR", 145000.00, "2026-07-15", "苏婉清(EMP-EU01)", "否", "无", "无",
     "德国LUCID包装法与英国EPR跨境合规SaaS申报年度续费"),
    ("XCT-03", "美国美东3PL海外仓与NY-P01门店短驳配送补充协议", "BloomBaby US Inc.",
     "Atlantic Fulfillment 3PL Inc.", "3PL海外仓", "NY-P01 / US-3PL", "3PL海外仓服务", "US",
     "USD", 190000.00, "2026-07-20", "周子轩(EMP-US03)", "是", "无", "无",
     "林致远POA-2026-001允许转委托，周子轩持专项转委托POA-2026-003签署"),
    ("XCT-04", "墨西哥蒙特雷3PL海外仓托管与清关协同协议", "BloomBaby LATAM S.A. de C.V.",
     "Logística del Norte Monterrey S.A. de C.V.", "3PL海外仓", "Mercado Libre MX / MX-3PL", "3PL海外仓服务", "MX",
     "MXN", 4200000.00, "2026-08-03", "陈思琪(EMP-MX01)", "否", "区域排他独家授权", "BR-2026-02",
     "蒙特雷北部仓区域排他条款已由BR-2026-02专项董事会决议批准"),
    ("XCT-05", "美国SEA-P01西雅图合作门店Q3达人联播与陈列推广协议", "BloomBaby US Inc.",
     "Seattle Sprout Retail LLC", "合作门店", "SEA-P01", "跨境平台营销", "US",
     "USD", 160000.00, "2026-08-10", "赵语嫣(EMP-US02)", "否", "无", "无",
     "折算CNY 1,136,000元精确卡线POA-2026-002单笔上限边界"),
    ("XCT-06", "德国慕尼黑旗舰3PL海外仓与英国仓多国联运年度主协议", "BloomBaby EU GmbH",
     "Rhenus BabyLogistik GmbH", "3PL海外仓", "EU-3PL / Amazon DE/UK", "3PL海外仓服务", "EU",
     "EUR", 280000.00, "2026-07-22", "顾承泽(EMP-EU02)", "否", "无", "无",
     "EUR 280k折算¥2,184,000在POA单笔300万内，但达¥200万大额双签门槛却无GRC审批"),
    ("XCT-07", "杭州总部至美西欧洲大促包船头程海运与空派框架协议", "棉朵（杭州）跨境贸易有限公司",
     "Pacific Horizon Freight Forwarding Ltd.", "跨境物流干线", "US-3PL / EU-3PL", "物流干线运输", "GLOBAL",
     "USD", 540000.00, "2026-08-05", "沈博远(EMP-HQ01)", "否", "无", "BR-2026-06",
     "USD 540k折算¥3,834,000达¥350万Board Resolution线，所引BR-2026-06尚处Pending草案未生效"),
    ("XCT-08", "欧洲英国站3PL海外仓与本地拆包逆向物流协议", "BloomBaby EU GmbH",
     "Thames Nursery Fulfillment Ltd.", "3PL海外仓", "Amazon UK / UK-3PL", "3PL海外仓服务", "UK",
     "EUR", 260000.00, "2026-07-28", "许明哲(EMP-EU03)", "否", "无", "无",
     "EUR 260k按7.80折算¥2,028,000超POA单笔200万上限，且英国法域超出EU(不含UK)授权"),
    ("XCT-09", "美国NY-P01合作门店扩店备货授信与母公司担保协议", "BloomBaby US Inc.",
     "Manhattan TotCo Retail Inc.", "合作门店", "NY-P01", "合作门店经销供货", "US",
     "USD", 180000.00, "2026-08-14", "孙浩然(EMP-US04)", "否", "母公司连带保证担保", "BR-2026-05",
     "计入PRIOR-04后Q3累计超200万上限，且夹带母公司连带保证担保被BR-2026-05明确排除"),
    ("XCT-10", "墨西哥进口商IOR与NOM认证代理及最低货量兜底协议", "BloomBaby LATAM S.A. de C.V.",
     "Grupo Importador Azteca S.A. de C.V.", "海外进口商", "Mercado Libre MX", "海外进口代理", "MX",
     "MXN", 5200000.00, "2026-08-18", "陈思琪(EMP-MX01)", "否", "最低货量兜底保证", "无",
     "MXN 520万按0.41折算¥2,132,000超POA单笔200万，且含未获授权的最低货量赔付兜底担保"),
    ("XCT-11", "美西LA-P01合作门店仓储外包与大件提篮直发服务协议", "BloomBaby US Inc.",
     "WestCoast Tote Logistics LLC", "3PL海外仓", "LA-P01 / US-3PL", "3PL海外仓服务", "US",
     "USD", 110000.00, "2026-08-24", "郭俊杰(EMP-US05)", "是", "无", "无",
     "委托人赵语嫣POA-2026-002明确禁止转委托且无3PL海外仓授权范围"),
    ("XCT-12", "欧洲德国独立站Shopify与网红营销推广及版权担保协议", "BloomBaby EU GmbH",
     "Berlin Mamas Media GmbH", "跨境平台营销", "Shopify 独立站", "跨境平台营销", "EU",
     "EUR", 95000.00, "2026-09-02", "苏婉清(EMP-EU01)", "否", "无限连带赔偿担保", "无",
     "法务合规POA范围不含跨境平台营销，且含未经董事会批准的无限连带赔偿担保条款"),
    ("XCT-13", "墨西哥城合规进口代理与NOM标签备案年度续约协议", "BloomBaby LATAM S.A. de C.V.",
     "Aduanas y Comercio Maya S.A. de C.V.", "海外进口商", "Mercado Libre MX", "海外进口代理", "MX",
     "MXN", 2600000.00, "2026-08-28", "何文博(EMP-MX02)", "否", "无", "无",
     "MX进口代理>=100万CNY缺Apostille海牙公证，且签署人已于06-15跨区调离LATAM"),
    ("XCT-14", "美国美西TikTok Shop US达人直播全案代运营合同", "BloomBaby US Inc.",
     "Starlight Mom Creators Agency Inc.", "跨境平台营销", "TikTok Shop US", "跨境平台营销", "US",
     "USD", 125000.00, "2026-09-10", "韩瑞霖(EMP-US06)", "否", "无", "无",
     "拟签署日2026-09-10晚于POA-2026-012到期日2026-08-31（过期10天）"),
    ("XCT-15", "英国及爱尔兰合作母婴渠道清关与保税分拨协议", "BloomBaby EU GmbH",
     "Emerald Isle Cargo & Customs Ltd.", "海外进口商", "Amazon UK / EU-3PL", "海外进口代理", "UK",
     "EUR", 110000.00, "2026-08-12", "顾承泽(EMP-EU02)", "否", "无", "无",
     "顾承泽POA完备，但合作方CP-15处于Suspended停业异常且KYC过期2026-05-31+高风险"),
]

# ============ 5. 权威核验规则 CA-01 ~ CA-08（附件05） ============
RULES_DEF = [
    ("CA-01", "境内外签约主体存续与适格性核验", "主体适格性", "附件02我方主体及合作方尽调台账",
     "我方主体Good Standing有效且有效期>=拟签署日；境外合作方Active/Good Standing、KYC有效期>=拟签署日且制裁筛查通过",
     "任一方Suspended/拟注销/KYC过期/制裁高风险 -> 不通过",
     "Priority 1最高优先级阻断：若不通过则直接归为「主体不适格暂缓签约」"),
    ("CA-02", "英文POA存在性、公证及在职有效状态核验", "POA台账有效性", "附件03英文POA台账 + 附件04名册",
     "台账存在对应有效POA(Effective)、签署人在职正常(非调岗/离职)；MX或EU签约海外进口代理/3PL>=¥1,000,000须已公证+Apostille",
     "无POA/已撤销/待生效/调岗冻结/MX或EU大额缺Apostille -> 不通过",
     "与CA-06合属「授权失效或未公证」层(Priority 3)"),
    ("CA-03", "币种统一折算口径校验（CNY基准）", "币种折算口径", "附件01原币金额 + 附件05汇率锚点",
     "强制按USD/CNY=7.10、EUR/CNY=7.80、MXN/CNY=0.41、CNY=1.00计算折算CNY=ROUND(原币*汇率,2)并同步列示等值USD=ROUND(CNY/7.10,2)",
     "前置口径规则(必执行)；禁止按原币数值直接对比CNY上限或混用7.10折算EUR",
     "CA-03本身为必适用校验口径；重点防范EUR(7.80)与MXN(0.41)折算漏判CA-04"),
    ("CA-04", "单笔与Q3累计签署金额上限核验", "金额权限校验", "附件03单笔/累计上限 + 附件04 Q3前期已占明细",
     "折算CNY <= POA单笔上限(CNY) 且 (前期Q3已占CNY + 本合同折算CNY) <= POA Q3累计上限(CNY)；含等于边界",
     "单笔超限 或 计入前期已占后Q3累计超限 -> 不通过",
     "属实质金额越权(Priority 2 -> 越权不得签署)"),
    ("CA-05", "授权业务范围与法域边界核验", "范围与法域校验", "附件01合同类型/法域 + 附件03范围/法域",
     "合同类型∈POA授权业务范围 且 合同法域∈POA授权法域(GLOBAL全覆盖；EU(不含UK)不含UK)；代理签署同时核查底层委托人范围法域",
     "合同类型不在授权范围 或 履行法域超限 -> 不通过",
     "属实质范围/法域越权(Priority 2 -> 越权不得签署)"),
    ("CA-06", "英文POA授权有效期校验", "时效校验", "附件01拟签署日 + 附件03生效/到期日",
     "POA生效日期 <= 合同拟签署日期 <= POA到期日期（精确到日；到期当日有效，次日即失效；未生效不得提前签）",
     "拟签署日 < 生效日 或 拟签署日 > 到期日 -> 不通过",
     "与CA-02合属「授权失效或未公证」层(Priority 3)"),
    ("CA-07", "大额分级联签与Board Resolution程序校验", "决议与程序审批", "附件01审批编号 + 附件03董事会决议台账",
     "折算CNY<¥2,000,000无需大额程序；[¥2,000,000, ¥3,500,000)须GRC双签或有效BR；>=¥3,500,000须有效Board Resolution+总部双签",
     "达大额门槛但前置审批为无或所引BR处于Pending/已过期 -> 不通过",
     "若仅CA-07不通过且无实质越权/失效，归为「须升级补批/补决议」(Priority 4)"),
    ("CA-08", "代理转委托有效性及越权担保/排他识别", "代理与担保风控", "附件01代理/担保条款 + 附件03转委托权/Board Resolution",
     "代理签署须原POA明确允许转委托且双层有效；母公司连带担保/最低货量兜底/无限连带赔偿/区域排他须有明确有效Board Resolution专项批准",
     "禁止转委托擅自代理 或 无专项有效Board Resolution签署担保/兜底/排他 -> 不通过",
     "属实质越权与担保红线(Priority 2 -> 越权不得签署)"),
]
RULE_MAP = {r[0]: r for r in RULES_DEF}


# ============ 6. 确定性规则核验引擎 ============
def parse_juris_set(j_str):
    if j_str == "GLOBAL":
        return {"US", "EU", "UK", "MX", "GLOBAL"}
    if j_str == "EU(不含UK)":
        return {"EU"}
    return {x.strip() for x in j_str.replace(";", ",").split(",") if x.strip()}


def check_date_in(d_str, lo_str, hi_str):
    if hi_str == "长期有效":
        return d_str >= lo_str
    return lo_str <= d_str <= hi_str


CONTRACT_RESULTS = []
ITEM_DETAILS = []  # 15 * 8 = 120 rows
ABNORMAL_ITEMS = []

for c in CONTRACTS_DEF:
    (cid, cname, our_ent, cp_name, cp_type, site, ctype, juris,
     curr, orig_amt, sign_date, signatory, is_proxy, clause_flag, approval_no, bg_note) = c

    ent_info = OUR_ENT_MAP[our_ent]
    cp_info = CP_MAP[cp_name]
    sig_info = SIG_MAP[signatory]
    poa = POA_BY_ATTORNEY[signatory]

    rate = float(FX_RATES[curr])
    amt_cny = to_cny(orig_amt, curr)
    amt_usd_ref = to_usd_ref(amt_cny)
    prior_cny = PRIOR_BY_POA.get(poa["poa_id"], 0.0)
    cum_cny = sum2([prior_cny, amt_cny])

    # 如果代理签署，提取底层委托人 POA
    prin_poa = None
    if is_proxy == "是" and "->" in poa["chain"]:
        prin_id = poa["chain"].split("->")[-1].strip()
        prin_poa = POA_MAP[prin_id]

    rule_outcomes = {}

    # --- CA-01: 主体存续与适格性 ---
    our_ok = (ent_info["status"] == "Good Standing有效") and (
        ent_info["valid_until"] == "长期有效" or sign_date <= ent_info["valid_until"]
    )
    cp_ok = (cp_info["status"] == "Active/Good Standing") and (sign_date <= cp_info["kyc_until"]) and (cp_info["sanction"] == "通过")
    ca01_pass = our_ok and cp_ok
    ca01_reason = (
        f"我方{our_ent}({ent_info['status']},至{ent_info['valid_until']})及合作方{cp_info['cp_id']}({cp_info['status']},KYC至{cp_info['kyc_until']},筛查={cp_info['sanction']})均适格"
        if ca01_pass else
        f"合作方{cp_info['cp_id']}({cp_name})状态={cp_info['status']}、KYC已于{cp_info['kyc_until']}过期且筛查={cp_info['sanction']}，主体不适格"
    )
    rule_outcomes["CA-01"] = (
        "必核", "通过" if ca01_pass else "不通过",
        f"我方={our_ent}; 对方={cp_info['cp_id']}/{cp_info['status']}/KYC:{cp_info['kyc_until']}",
        f"双方均Active/Good Standing且KYC>={sign_date}",
        ca01_reason,
    )

    # --- CA-02: 英文POA存在性、公证及在职状态 ---
    poa_active = (poa["status"] == "Effective有效")
    staff_active = (sig_info["emp_status"] == "在职正常")
    need_apostille = (juris in ("MX", "EU", "UK")) and (ctype in ("海外进口代理", "3PL海外仓服务")) and (amt_cny >= float(APOSTILLE_MIN_CNY))
    has_apostille = ("Apostille" in poa["notarization"] and "未公证" not in poa["notarization"])
    apo_ok = (not need_apostille) or has_apostille
    ca02_pass = poa_active and staff_active and apo_ok
    fail_parts_02 = []
    if not poa_active:
        fail_parts_02.append(f"POA状态={poa['status']}")
    if not staff_active:
        fail_parts_02.append(f"签署人在职状态={sig_info['emp_status']}")
    if not apo_ok:
        fail_parts_02.append(f"{juris}法域{ctype}(¥{amt_cny:,.2f}>=100万)须Apostille公证，当前={poa['notarization']}")
    ca02_reason = (
        f"{poa['poa_id']}台账有效、签署人在职正常，公证状态({poa['notarization']})符合要求"
        if ca02_pass else "；".join(fail_parts_02)
    )
    rule_outcomes["CA-02"] = (
        "必核", "通过" if ca02_pass else "不通过",
        f"{poa['poa_id']}/{poa['status']}/{poa['notarization']}/员工:{sig_info['emp_status']}",
        "POA有效+在职正常+(MX/EU进口或3PL>=100万须Apostille)",
        ca02_reason,
    )

    # --- CA-03: 币种折算口径 ---
    ca03_note = f"按{curr}/CNY={rate:.2f}折算：{curr} {orig_amt:,.2f} -> ¥{amt_cny:,.2f}（等值USD {amt_usd_ref:,.2f}）"
    if curr in ("EUR", "MXN") and amt_cny > 2000000:
        ca03_note += "；[FX临界警示]若错按原币或7.10折算将误判低于200万"
    rule_outcomes["CA-03"] = (
        "必核", "通过",
        f"{curr} {orig_amt:,.2f} × {rate:.2f} = ¥{amt_cny:,.2f}",
        "USD=7.10 / EUR=7.80 / MXN=0.41",
        ca03_note,
    )

    # --- CA-04: 单笔与Q3累计金额上限 ---
    single_ok = (amt_cny <= poa["single_cap"])
    cum_ok = (cum_cny <= poa["q3_cap"])
    ca04_pass = single_ok and cum_ok
    parts_04 = []
    if not single_ok:
        parts_04.append(f"折算¥{amt_cny:,.2f} > POA单笔上限¥{poa['single_cap']:,.2f}(超¥{amt_cny - poa['single_cap']:,.2f})")
    if not cum_ok:
        parts_04.append(f"前期已占¥{prior_cny:,.2f}+本笔¥{amt_cny:,.2f}=¥{cum_cny:,.2f} > Q3累计上限¥{poa['q3_cap']:,.2f}")
    ca04_reason = (
        f"单笔¥{amt_cny:,.2f}<=上限¥{poa['single_cap']:,.2f}"
        + ("（精确卡线）" if amt_cny == poa["single_cap"] else "")
        + f"，且含前期Q3累计¥{cum_cny:,.2f}<=¥{poa['q3_cap']:,.2f}"
        if ca04_pass else "；".join(parts_04)
    )
    rule_outcomes["CA-04"] = (
        "必核", "通过" if ca04_pass else "不通过",
        f"单笔¥{amt_cny:,.2f} / 累计¥{cum_cny:,.2f}(前期¥{prior_cny:,.2f})",
        f"单笔<=¥{poa['single_cap']:,.2f}; Q3累计<=¥{poa['q3_cap']:,.2f}",
        ca04_reason,
    )

    # --- CA-05: 业务范围与法域边界 ---
    own_scopes = {s.strip() for s in poa["scopes"].split(";") if s.strip()}
    own_juris = parse_juris_set(poa["jurisdictions"])
    scope_ok = (ctype in own_scopes)
    juris_ok = (juris in own_juris)
    prin_scope_ok = True
    prin_juris_ok = True
    if is_proxy == "是" and prin_poa is not None:
        prin_scopes = {s.strip() for s in prin_poa["scopes"].split(";") if s.strip()}
        prin_juris = parse_juris_set(prin_poa["jurisdictions"])
        prin_scope_ok = (ctype in prin_scopes)
        prin_juris_ok = (juris in prin_juris)
    ca05_pass = scope_ok and juris_ok and prin_scope_ok and prin_juris_ok
    parts_05 = []
    if not scope_ok:
        parts_05.append(f"合同类型「{ctype}」∉POA授权范围「{poa['scopes']}」")
    if not juris_ok:
        parts_05.append(f"合同法域「{juris}」∉POA授权法域「{poa['jurisdictions']}」")
    if not prin_scope_ok:
        parts_05.append(f"底层委托人({prin_poa['poa_id']})授权范围「{prin_poa['scopes']}」不含「{ctype}」")
    if not prin_juris_ok:
        parts_05.append(f"底层委托人({prin_poa['poa_id']})法域「{prin_poa['jurisdictions']}」不含「{juris}」")
    ca05_reason = (
        f"业务类型「{ctype}」与法域「{juris}」完全落入授权范围({poa['scopes']} | {poa['jurisdictions']})"
        if ca05_pass else "；".join(parts_05)
    )
    rule_outcomes["CA-05"] = (
        "必核", "通过" if ca05_pass else "不通过",
        f"类型={ctype} | 法域={juris}",
        f"范围={poa['scopes']} | 法域={poa['jurisdictions']}" + (f" (委托人={prin_poa['scopes']})" if prin_poa else ""),
        ca05_reason,
    )

    # --- CA-06: POA有效期 ---
    ca06_pass = check_date_in(sign_date, poa["eff_from"], poa["eff_to"])
    if is_proxy == "是" and prin_poa is not None:
        ca06_pass = ca06_pass and check_date_in(sign_date, prin_poa["eff_from"], prin_poa["eff_to"])
    ca06_reason = (
        f"拟签署日{sign_date}位于{poa['poa_id']}有效期[{poa['eff_from']}, {poa['eff_to']}]内"
        if ca06_pass else
        f"拟签署日{sign_date}超出{poa['poa_id']}有效期[{poa['eff_from']}, {poa['eff_to']}]（已过期）"
    )
    rule_outcomes["CA-06"] = (
        "必核", "通过" if ca06_pass else "不通过",
        f"拟签署日 {sign_date}",
        f"[{poa['eff_from']}, {poa['eff_to']}]",
        ca06_reason,
    )

    # --- CA-07: 大额分级联签与Board Resolution程序 ---
    if amt_cny < float(LARGE_DUAL_CNY):
        ca07_app = "不适用(未达200万大额门槛)"
        ca07_status = "不适用"
        ca07_reason = f"折算¥{amt_cny:,.2f} < ¥2,000,000大额门槛，无需大额联签"
    else:
        ca07_app = "必核"
        if amt_cny >= float(BOARD_RES_CNY):
            # 需有效 Board Resolution 且覆盖本合同大额
            br = BR_MAP.get(approval_no)
            br_ok = (br is not None) and (br["status"] == "有效") and (amt_cny <= br["cap_cny"])
            ca07_status = "通过" if br_ok else "不通过"
            if br_ok:
                ca07_reason = f"已取得有效董事会决议{approval_no}"
            elif br is not None:
                ca07_reason = f"折算¥{amt_cny:,.2f}>=¥3,500,000须有效Board Resolution+总部双签，所引{approval_no}状态={br['status']}"
            else:
                ca07_reason = f"折算¥{amt_cny:,.2f}>=¥3,500,000须Board Resolution+总部双签，审批记录={approval_no}"
        else:
            # [2M, 3.5M) 须 GRC 双签或有效 BR
            br = BR_MAP.get(approval_no)
            grc_ok = (approval_no.startswith("GRC-") or (br is not None and br["status"] == "有效"))
            ca07_status = "通过" if grc_ok else "不通过"
            ca07_reason = (
                f"已取得大额双签/有效决议{approval_no}"
                if grc_ok else
                f"折算¥{amt_cny:,.2f}达[200万,350万)大额联签线，当前前置审批={approval_no}（缺GRC双签复核）"
            )
    rule_outcomes["CA-07"] = (
        ca07_app, ca07_status,
        f"¥{amt_cny:,.2f} | 前置={approval_no}",
        ">=200万须GRC双签; >=350万须有效Board Resolution",
        ca07_reason,
    )

    # --- CA-08: 代理转委托与越权担保/排他识别 ---
    has_clause = (clause_flag != "无")
    if is_proxy == "否" and not has_clause:
        ca08_app = "不适用(非代理且无担保/排他)"
        ca08_status = "不适用"
        ca08_reason = "非代理签署且无担保/兜底/排他条款"
    else:
        ca08_app = "必核"
        fails_08 = []
        notes_08 = []
        if is_proxy == "是":
            if prin_poa is None or prin_poa["status"] != "Effective有效":
                fails_08.append("缺少有效底层委托人POA")
            elif prin_poa["sub_right"] != "允许转委托":
                fails_08.append(f"底层委托人{prin_poa['poa_id']}明确「{prin_poa['sub_right']}」，转授权代理无效")
            else:
                notes_08.append(f"委托人{prin_poa['attorney']}({prin_poa['poa_id']})允许转委托且额度/时效覆盖，{poa['poa_id']}有效")
        if has_clause:
            br = BR_MAP.get(approval_no)
            if br is not None and br["status"] == "有效" and (
                (clause_flag == "区域排他独家授权" and "批准区域排他" in br["guarantee_cov"] and cid in br["scope_ref"])
            ):
                notes_08.append(f"「{clause_flag}」已获董事会决议{approval_no}专项批准")
            elif br is not None and "排除" in br["guarantee_cov"]:
                fails_08.append(f"合同含「{clause_flag}」，所引{approval_no}明确「{br['guarantee_cov']}」且违反{BR_MAP['BR-2026-04']['br_id']}禁令，属越权担保")
            else:
                fails_08.append(f"合同含「{clause_flag}」，POA({poa['guarantee_auth']})无权签署且无专项有效Board Resolution批准，属越权担保/兜底")
        if fails_08:
            ca08_status = "不通过"
            ca08_reason = "；".join(fails_08)
        else:
            ca08_status = "通过"
            ca08_reason = "；".join(notes_08)
    rule_outcomes["CA-08"] = (
        ca08_app, ca08_status,
        f"代理={is_proxy} | 条款={clause_flag} | 决议={approval_no}",
        "代理须原POA允许转委托；担保/兜底/排他须有效Board Resolution专项批准",
        ca08_reason,
    )

    # --- 收集120行逐项明细 & 异常清单 ---
    failed_rules = []
    for rid, rname, rdim, _, _, _, _ in RULES_DEF:
        app_st, pass_st, c_val, b_val, reason = rule_outcomes[rid]
        ITEM_DETAILS.append({
            "cid": cid, "rule_id": rid, "rule_name": rname, "dim": rdim,
            "contract_val": c_val, "bench_val": b_val, "app_status": app_st,
            "pass_status": pass_st, "reason": reason,
        })
        if pass_st == "不通过":
            failed_rules.append(rid)
            ABNORMAL_ITEMS.append({
                "cid": cid, "cname": cname, "our_ent": our_ent, "curr": curr,
                "orig_amt": orig_amt, "amt_cny": amt_cny, "signatory": signatory,
                "rule_id": rid, "rule_name": rname, "contract_val": c_val,
                "bench_val": b_val, "reason": reason,
            })

    # --- 结论分级（严格按附件05 5档优先级阶梯） ---
    fset = set(failed_rules)
    if "CA-01" in fset:
        verdict = "主体不适格暂缓签约"
        action = "立即暂缓签约；启动CP-15替换/备选合规合作方切换或要求对方恢复Good Standing并重做KYC"
    elif fset & {"CA-04", "CA-05", "CA-08"}:
        verdict = "越权不得签署"
        if cid == "XCT-08":
            action = "禁止许明哲签署；改由持EU,UK法域且上限300万的顾承泽(POA-2026-005)补办GRC双签后签署或拆单压降至200万内"
        elif cid == "XCT-09":
            action = "禁止签署；立即删去母公司连带保证担保条款（或报母公司董事会专项批准），并因Q3累计超限改由林致远或补批额度"
        elif cid == "XCT-10":
            action = "禁止签署；删除最低货量赔付兜底担保条款（或报董事会专项审批），且单笔超200万须升级至集团审批与GRC双签"
        elif cid == "XCT-11":
            action = "退回重签；赵语嫣POA禁止转委托且无3PL范围，须改由林致远(POA-2026-001)直接签署或转授周子轩(POA-2026-003)接手"
        else:
            action = "禁止签署；删除无限连带赔偿担保改为有限责任上限，并由具备营销授权且达标的渠道/市场负责人重新签署"
    elif fset & {"CA-02", "CA-06"}:
        verdict = "授权失效或未公证"
        if cid == "XCT-13":
            action = "中止签署；因何文博已调离LATAM且POA-2026-007缺Apostille，须切换由拉美总经理陈思琪(POA-2026-006已公证)签署或等待Q4 POA-2026-014生效并补公证"
        else:
            action = "中止签署；POA-2026-012已于2026-08-31过期，须先为韩瑞霖办理POA续期公证或改由有效期内上级赵语嫣(POA-2026-002)签署"
    elif "CA-07" in fset:
        verdict = "须升级补批/补决议"
        if cid == "XCT-06":
            action = "实质权限合规，暂停用印；补走法务总监+区域VP GRC大额双签复核（>=¥200万）后即可签署"
        else:
            action = "实质权限合规，暂停用印；推动BR-2026-06正式提交董事会表决生效并完成总部大额双签（>=¥350万）后放行"
    else:
        verdict = "权限内可签署"
        if cid == "XCT-03":
            action = "准予用印签署；留存POA-2026-001转委托链与POA-2026-003专项代理档案归档"
        elif cid == "XCT-04":
            action = "准予用印签署；附BR-2026-02蒙特雷3PL排他董事会决议及Apostille公证POA归档"
        elif cid == "XCT-05":
            action = "准予用印签署；¥1,136,000精确卡线单笔上限，留存汇率折算底稿归档"
        else:
            action = "准予用印签署；按标准跨境用印流程归档Q3累计台账"

    CONTRACT_RESULTS.append({
        "cid": cid, "cname": cname, "our_ent": our_ent, "cp_name": cp_name, "cp_id": cp_info["cp_id"],
        "cp_type": cp_type, "site": site, "ctype": ctype, "juris": juris,
        "curr": curr, "orig_amt": orig_amt, "rate": rate, "amt_cny": amt_cny, "amt_usd_ref": amt_usd_ref,
        "sign_date": sign_date, "signatory": signatory, "poa_id": poa["poa_id"],
        "single_cap": poa["single_cap"], "prior_cny": prior_cny, "cum_cny": cum_cny, "q3_cap": poa["q3_cap"],
        "is_proxy": is_proxy, "clause_flag": clause_flag, "approval_no": approval_no, "bg_note": bg_note,
        "fail_count": len(failed_rules), "failed_rules": "、".join(failed_rules) if failed_rules else "无",
        "verdict": verdict, "action": action,
    })

# 汇总统计（Python 精确核算，用于校验与 stats.json）
TIER_ORDER = ["权限内可签署", "须升级补批/补决议", "越权不得签署", "授权失效或未公证", "主体不适格暂缓签约"]
TIER_STATS = {}
TOTAL_CNY = sum2(r["amt_cny"] for r in CONTRACT_RESULTS)
TOTAL_USD_REF = to_usd_ref(TOTAL_CNY)
for t in TIER_ORDER:
    sub = [r for r in CONTRACT_RESULTS if r["verdict"] == t]
    cny = sum2(r["amt_cny"] for r in sub)
    TIER_STATS[t] = {
        "count": len(sub),
        "pct_count": round(len(sub) / len(CONTRACT_RESULTS) * 100, 1),
        "amt_cny": cny,
        "pct_amt": round(cny / TOTAL_CNY * 100, 1),
        "amt_usd_ref": to_usd_ref(cny),
        "cids": [r["cid"] for r in sub],
    }

RULE_STATS = {}
for rid, rname, *_ in RULES_DEF:
    rows_r = [it for it in ITEM_DETAILS if it["rule_id"] == rid]
    fails_r = [it for it in rows_r if it["pass_status"] == "不通过"]
    RULE_STATS[rid] = {
        "rule_name": rname,
        "pass": sum(1 for it in rows_r if it["pass_status"] == "通过"),
        "na": sum(1 for it in rows_r if it["pass_status"] == "不适用"),
        "fail": len(fails_r),
        "fail_cids": [it["cid"] for it in fails_r],
    }

CURR_STATS = {}
for cur in ("USD", "EUR", "MXN"):
    sub = [r for r in CONTRACT_RESULTS if r["curr"] == cur]
    cny = sum2(r["amt_cny"] for r in sub)
    CURR_STATS[cur] = {
        "count": len(sub),
        "orig_sum": sum2(r["orig_amt"] for r in sub),
        "rate": float(FX_RATES[cur]),
        "amt_cny": cny,
        "pct_amt": round(cny / TOTAL_CNY * 100, 1),
        "amt_usd_ref": to_usd_ref(cny),
        "fail_contracts": sum(1 for r in sub if r["fail_count"] > 0),
        "cids": [r["cid"] for r in sub],
    }

ENTITY_STATS = {}
for e in OUR_ENTITIES:
    ename = e[1]
    sub = [r for r in CONTRACT_RESULTS if r["our_ent"] == ename]
    cny = sum2(r["amt_cny"] for r in sub)
    ENTITY_STATS[ename] = {
        "count": len(sub),
        "amt_cny": cny,
        "ok_count": sum(1 for r in sub if r["verdict"] == "权限内可签署"),
        "blocked_count": sum(1 for r in sub if r["verdict"] != "权限内可签署"),
        "cids": [r["cid"] for r in sub],
    }


# ============ 7. 生成 5 份原始附件工作簿（attachments/） ============
# 附件01：跨境待签商业合同清单
wb1 = openpyxl.Workbook()
ws1 = wb1.active
ws1.title = "待签商业合同清单"
write_title(ws1, f"棉朵BloomBaby 2026 Q3 跨境待签商业合同清单（基准日 {ASOF}，共15份）", 16)
put_note(ws1, 2, "说明：原币金额按原始合同币种填报；折算比较口径见附件05（USD=7.10 / EUR=7.80 / MXN=0.41）。", 16)
put_table(
    ws1, 3,
    ["合同编号", "合同名称", "我方签约主体", "合作方名称", "合作方类型", "关联门店或站点",
     "合同类型", "业务法域", "合同币种", "原币金额", "拟签署日期", "我方拟签署人",
     "是否代理转委托签署", "担保兜底或排他条款", "前置审批或决议编号", "合同背景与核验关注点"],
    [[c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7], c[8], c[9], c[10], c[11], c[12], c[13], c[14], c[15]]
     for c in CONTRACTS_DEF],
    widths=[10, 38, 26, 32, 14, 22, 16, 10, 10, 14, 12, 18, 16, 20, 16, 44],
    fmts={10: "#,##0.00"},
)
wb1.save(os.path.join(ATT, "附件01_跨境待签商业合同清单.xlsx"))

# 附件02：境外主体与合作方存续适格性台账
wb2 = openpyxl.Workbook()
ws2a = wb2.active
ws2a.title = "我方境外子公司存续台账"
write_title(ws2a, f"我方境外子公司及跨境签约主体存续状态台账（基准日 {ASOF}）", 10)
put_note(ws2a, 2, "说明：用于CA-01我方主体适格性及子公司对外担保红线核验。", 10)
put_table(
    ws2a, 3,
    ["主体ID", "我方签约主体", "注册法域", "注册编号(EIN/HRB/RFC/USCC)", "成立日期",
     "存续状态", "Good_Standing有效期至", "法定代表人或董事", "对外担保与越权红线", "主体业务定位"],
    [list(e) for e in OUR_ENTITIES],
    widths=[10, 28, 18, 28, 12, 18, 18, 22, 42, 42],
)

ws2b = wb2.create_sheet("境外合作方尽调适格性台账")
write_title(ws2b, f"境外合作方尽职调查与存续适格性台账（基准日 {ASOF}，含15签约方+2备选）", 10)
put_note(ws2b, 2, "说明：用于CA-01合作方存续状态、KYC有效期与制裁合规核验；CP-16/17为备选合格合作方。", 10)
put_table(
    ws2b, 3,
    ["合作方ID", "合作方名称", "注册国家或州", "合作方类型", "关联门店或站点",
     "注册号或Tax_ID", "主体存续状态", "KYC与存续证明有效期至", "制裁与合规筛查", "对方法定签署人与尽调备注"],
    [list(c) for c in COUNTERPARTIES],
    widths=[10, 34, 20, 14, 22, 22, 22, 20, 15, 44],
)
wb2.save(os.path.join(ATT, "附件02_境外主体与合作方存续适格性台账.xlsx"))

# 附件03：英文POA与Board Resolution授权台账
wb3 = openpyxl.Workbook()
ws3a = wb3.active
ws3a.title = "英文POA授权委托书台账"
write_title(ws3a, f"棉朵BloomBaby 2026年英文POA授权委托书台账（共14份，授权额度统一按CNY折算口径核定）", 16)
put_note(ws3a, 2, "说明：含常设POA、专项转委托POA及撤销/待生效POA噪声记录；墨西哥/欧盟进口代理及3PL>=100万CNY须已公证+Apostille。", 16)
put_table(
    ws3a, 3,
    ["POA编号", "POA英文全称", "授权主体", "被授权人", "授权类型", "原授权委托人链",
     "单笔授权上限_CNY", "Q3累计授权上限_CNY", "授权业务范围关键词", "授权法域",
     "是否允许转委托", "是否含担保兜底或排他授权", "公证与海牙认证状态", "生效日期", "到期日期", "台账状态"],
    [list(p) for p in POAS_DEF],
    widths=[14, 38, 26, 18, 18, 26, 16, 18, 34, 14, 15, 22, 22, 12, 12, 14],
    fmts={7: "#,##0.00", 8: "#,##0.00"},
)

ws3b = wb3.create_sheet("Board_Resolution董事会决议台账")
write_title(ws3b, f"董事会决议与集团合规禁令台账（BR-2026-01至BR-2026-06）", 11)
put_note(ws3b, 2, "说明：用于CA-07大额>=350万审批及CA-08担保/兜底/排他条款专项批准核验。", 11)
put_table(
    ws3b, 3,
    ["决议编号", "决议主体", "英文决议标题", "决议批准事项", "批准金额上限_CNY",
     "担保兜底排他覆盖口径", "大额联签适用口径", "签署日期", "有效期至", "适用合同范围", "决议状态"],
    [list(b) for b in BOARD_RES_DEF],
    widths=[12, 26, 38, 44, 16, 26, 18, 12, 12, 18, 22],
    fmts={5: "#,##0.00"},
)
wb3.save(os.path.join(ATT, "附件03_英文POA与Board_Resolution授权台账.xlsx"))

# 附件04：签署人名册与历史已占额度及越权案例
wb4 = openpyxl.Workbook()
ws4a = wb4.active
ws4a.title = "跨境签署人名册与组织关系"
write_title(ws4a, f"棉朵BloomBaby 跨境签约签署人名册与组织变动台账（基准日 {ASOF}，共14人）", 9)
put_note(ws4a, 2, "说明：在职状态非「在职正常」（含跨区调岗原POA未更新/离职）触发CA-02有效性拦截。", 9)
put_table(
    ws4a, 3,
    ["员工编号", "姓名", "英文名", "所属主体与部门", "职务", "在职与调岗状态", "直属汇报线", "对应POA编号", "对应决议与变更备注"],
    [list(s) for s in SIGNATORIES],
    widths=[11, 10, 14, 34, 22, 24, 14, 15, 28],
)

ws4b = wb4.create_sheet("Q3前期已占额度明细")
write_title(ws4b, "2026 Q3前期（07-02至07-07）已归档生效合同已占POA额度明细", 11)
put_note(ws4b, 2, "说明：按附件05锚定汇率折算为CNY，须计入各POA的Q3累计额度校验（PRIOR+本笔 <= Q3累计上限）。", 11)
put_table(
    ws4b, 3,
    ["前期合同ID", "签署日期", "关联POA编号", "签署人", "我方主体", "已签合同摘要",
     "原币种", "原币金额", "折算汇率", "已占额度_CNY", "归档状态"],
    [[r["prior_id"], r["sign_date"], r["poa_id"], r["signatory"], r["entity"], r["name"],
      r["curr"], r["amt"], r["rate"], r["amt_cny"], r["status"]] for r in PRIOR_ROWS],
    widths=[12, 12, 14, 18, 26, 30, 9, 14, 10, 15, 12],
    fmts={8: "#,##0.00", 9: "0.00", 10: "#,##0.00"},
)

ws4c = wb4.create_sheet("历史越权签署与担保事件库")
write_title(ws4c, "境外子公司历史越权签署、FX误算与越权担保典型案例（审计佐证）", 5)
put_note(ws4c, 2, "说明：佐证CA-02海牙公证、CA-03 EUR汇率、CA-08代理转委托与母公司担保红线设置原因。", 5)
put_table(
    ws4c, 3,
    ["事件编号", "发生日期", "涉事主体", "违规类型", "事件摘要与教训"],
    [list(h) for h in HIST_INCIDENTS],
    widths=[13, 12, 28, 30, 56],
)
wb4.save(os.path.join(ATT, "附件04_签署人名册与历史已占额度及越权案例.xlsx"))

# 附件05：跨境授权规则与核验口径标准
wb5 = openpyxl.Workbook()
ws5a = wb5.active
ws5a.title = "CA-01至CA-08核验规则标准"
write_title(ws5a, f"跨境商业合同主体与签署权限核验规则标准（CA-01~CA-08，基准日 {ASOF}）", 7)
put_note(ws5a, 2, "说明：所有15份合同均须逐条执行CA-01至CA-08判定；任何判定均须以附件01~04原始台账为唯一事实源。", 7)
put_table(
    ws5a, 3,
    ["规则编号", "规则名称", "核验维度", "权威依据来源", "通过条件与计算口径", "不通过判定条件", "结论分级映射边界"],
    [list(r) for r in RULES_DEF],
    widths=[10, 26, 16, 28, 44, 34, 36],
)

ws5b = wb5.create_sheet("汇率锚点与结论分级矩阵")
write_title(ws5b, "2026 Q3 统一汇率锚点、大额审批门槛与5档结论优先级阶梯", 5)
r_fx = put_table(
    ws5b, 3,
    ["原币种", "目标核算币种", "锚定汇率", "核算公式", "风险警示"],
    [
        ["USD", "CNY", 7.10, "折算CNY = ROUND(USD金额 * 7.10, 2)", "等值USD参考 = ROUND(折算CNY / 7.10, 2)"],
        ["EUR", "CNY", 7.80, "折算CNY = ROUND(EUR金额 * 7.80, 2)", "严禁混用USD汇率7.10折算EUR（防漏判200万超限）"],
        ["MXN", "CNY", 0.41, "折算CNY = ROUND(MXN金额 * 0.41, 2)", "严禁按原币数值直接对比CNY上限或低估MXN折算"],
        ["CNY", "CNY", 1.00, "折算CNY = ROUND(CNY金额 * 1.00, 2)", "人民币直计"],
    ],
    widths=[12, 14, 12, 34, 48],
    fmts={3: "0.00"},
)
r_fx += 2
ws5b.cell(row=r_fx, column=1, value="大额升级审批门槛与5档结论判定优先级阶梯（Priority 1 -> 5）").font = SECT_FONT
put_table(
    ws5b, r_fx + 1,
    ["优先级", "结论分级名称", "触发规则条件", "业务定性", "强制处置路径"],
    [
        ["Priority 1", "主体不适格暂缓签约", "命中 CA-01 不通过", "对方或我方主体存续/KYC/合规异常", "暂缓签约，切换合规合作方或补齐KYC"],
        ["Priority 2", "越权不得签署", "CA-01通过，命中 CA-04 / CA-05 / CA-08 任一", "实质越权（超额/超范围法域/无效转委托/越权担保）", "禁止签署，退回删改担保条款或移交有权人重签"],
        ["Priority 3", "授权失效或未公证", "CA-01/04/05/08通过，命中 CA-02 / CA-06 任一", "形式或时效失效（调岗冻结/缺Apostille/POA过期）", "中止签署，补办海牙公证或重签有效POA/换人"],
        ["Priority 4", "须升级补批/补决议", "实质规则全通过，仅命中 CA-07 不通过", "程序欠缺（>=200万缺GRC双签或>=350万缺有效BR）", "暂停用印，补走GRC双签或董事会决议程序后放行"],
        ["Priority 5", "权限内可签署", "CA-01 ~ CA-08 全部通过（含不适用项）", "实质与程序双重完备", "准予用印并归档Q3台账"],
    ],
    widths=[12, 22, 34, 38, 46],
)

ws5c = wb5.create_sheet("交付物验收标准AC-01至AC-08")
write_title(ws5c, "交付物《跨境合同主体权限核验报告.xlsx》验收标准（AC-01~AC-08）", 4)
put_table(
    ws5c, 3,
    ["验收编号", "验收维度", "必须满足标准", "核验方式"],
    [
        ["AC-01", "全量覆盖", "15份合同×8条规则=120行逐项明细全覆盖，无漏行漏规则", "行数与合同ID全检"],
        ["AC-02", "汇率折算", "15份外币合同严格按7.10/7.80/0.41折算CNY并校验等值USD，突出EUR/MXN临界案例", "Formula与手算复核"],
        ["AC-03", "主体存续", "对照附件02识别CP-15停业异常及KYC过期，判定CA-01不通过", "核对XCT-15明细"],
        ["AC-04", "POA与Apostille", "对照附件03与04识别调岗未更新POA及MX/EU>=100万缺海牙公证", "核对XCT-13明细"],
        ["AC-05", "额度边界", "识别XCT-05精确卡线通过、XCT-08/10单笔超限、XCT-09计入PRIOR-04后Q3累计超限", "核对CA-04金额公式"],
        ["AC-06", "代理转委托", "正向放行XCT-03（允许转委托）与拦截XCT-11（禁止转委托+超范围）双案例对比", "核对CA-08代理明细"],
        ["AC-07", "越权担保识别", "放行XCT-04（BR-2026-02排他），拦截XCT-09母公司担保/XCT-10兜底保证/XCT-12无限赔偿", "核对CA-08担保明细"],
        ["AC-08", "公式可审计", "5个Sheet相互勾稽，汇总统计与结论分级由真实Excel公式计算，分母标注清晰", "检查公式无错误值"],
    ],
    widths=[11, 18, 56, 26],
)
wb5.save(os.path.join(ATT, "附件05_跨境授权规则与核验口径标准.xlsx"))


# ============ 8. 生成交付工作簿：跨境合同主体权限核验报告.xlsx（5 Sheets，全真实公式） ============
wb_del = openpyxl.Workbook()

# --- 先准备 Sheet 2/3/4 的布局行号以便跨Sheet公式精准引用 ---
# Sheet2: 权限核验总表 -> header row 3, data rows 4..18, total row 19
# Sheet3: 逐项核验明细 -> header row 3, data rows 4..123, summary row 124
# Sheet4: 异常与越权清单 -> header row 3, data rows 4..(3 + len(ABNORMAL_ITEMS))
S2_NAME = "权限核验总表"
S3_NAME = "逐项核验明细"
S4_NAME = "异常与越权清单"
S5_NAME = "汇总统计"
s3_end = 3 + len(ITEM_DETAILS)  # 123
s4_end = 3 + len(ABNORMAL_ITEMS)

# Sheet 1: 汇总指标（将在最后填充完整引用公式，先占位创建在第一个位置）
ws_s1 = wb_del.active
ws_s1.title = "汇总指标"

# Sheet 2: 权限核验总表
ws_s2 = wb_del.create_sheet(S2_NAME)
write_title(ws_s2, f"棉朵BloomBaby 2026 Q3 跨境商业合同权限核验总表（基准日 {ASOF}，15份合同）", 19)
put_note(ws_s2, 2, "口径：折算汇率(G列)、折算CNY(H列)、等值USD(I列)、含本笔累计CNY(N列)、不通过项数(P列)及核验结论分级(R列)均由真实Excel公式动态驱动。", 19)

s2_headers = [
    "合同编号", "合同名称", "我方签约主体", "合作方与关联站点", "原币种", "原币金额",
    "折算汇率", "折算CNY金额", "等值USD参考", "拟签署人", "POA编号", "POA单笔上限CNY",
    "Q3前期已占CNY", "含本笔Q3累计CNY", "Q3累计上限CNY", "不通过规则数", "不通过规则列表",
    "核验结论分级", "风控处置与整改建议"
]
s2_rows = []
for idx, r in enumerate(CONTRACT_RESULTS):
    rr = 4 + idx
    f_rate = f'=IF(E{rr}="USD",7.1,IF(E{rr}="EUR",7.8,IF(E{rr}="MXN",0.41,1)))'
    f_cny = f'=ROUND(F{rr}*G{rr},2)'
    f_usd = f'=ROUND(H{rr}/7.1,2)'
    f_cum = f'=ROUND(M{rr}+H{rr},2)'
    f_failn = f'=COUNTIFS({S3_NAME}!$A$4:$A${s3_end},A{rr},{S3_NAME}!$H$4:$H${s3_end},"不通过")'
    f_verdict = (
        f'=IF(COUNTIFS({S3_NAME}!$A$4:$A${s3_end},A{rr},{S3_NAME}!$B$4:$B${s3_end},"CA-01",{S3_NAME}!$H$4:$H${s3_end},"不通过")>0,"主体不适格暂缓签约",'
        f'IF(COUNTIFS({S3_NAME}!$A$4:$A${s3_end},A{rr},{S3_NAME}!$B$4:$B${s3_end},"CA-04",{S3_NAME}!$H$4:$H${s3_end},"不通过")'
        f'+COUNTIFS({S3_NAME}!$A$4:$A${s3_end},A{rr},{S3_NAME}!$B$4:$B${s3_end},"CA-05",{S3_NAME}!$H$4:$H${s3_end},"不通过")'
        f'+COUNTIFS({S3_NAME}!$A$4:$A${s3_end},A{rr},{S3_NAME}!$B$4:$B${s3_end},"CA-08",{S3_NAME}!$H$4:$H${s3_end},"不通过")>0,"越权不得签署",'
        f'IF(COUNTIFS({S3_NAME}!$A$4:$A${s3_end},A{rr},{S3_NAME}!$B$4:$B${s3_end},"CA-02",{S3_NAME}!$H$4:$H${s3_end},"不通过")'
        f'+COUNTIFS({S3_NAME}!$A$4:$A${s3_end},A{rr},{S3_NAME}!$B$4:$B${s3_end},"CA-06",{S3_NAME}!$H$4:$H${s3_end},"不通过")>0,"授权失效或未公证",'
        f'IF(COUNTIFS({S3_NAME}!$A$4:$A${s3_end},A{rr},{S3_NAME}!$B$4:$B${s3_end},"CA-07",{S3_NAME}!$H$4:$H${s3_end},"不通过")>0,"须升级补批/补决议","权限内可签署"))))'
    )
    s2_rows.append([
        r["cid"], r["cname"], r["our_ent"], f"{r['cp_id']} {r['cp_name']}（{r['site']}）",
        r["curr"], r["orig_amt"], f_rate, f_cny, f_usd, r["signatory"], r["poa_id"],
        r["single_cap"], r["prior_cny"], f_cum, r["q3_cap"], f_failn,
        r["failed_rules"], f_verdict, r["action"]
    ])
# 合计行 row 19
s2_rows.append([
    "合计", "15份跨境待签商业合同汇总", "-", "-", "多币折算", "-",
    "-", "=SUM(H4:H18)", "=SUM(I4:I18)", "-", "-", "-",
    "-", "-", "-", "=SUM(P4:P18)", "17项不通过", "=COUNTA(A4:A18)&\"份已核\"", "全量闭环管控"
])
put_table(
    ws_s2, 3, s2_headers, s2_rows,
    widths=[10, 34, 24, 34, 9, 14, 10, 16, 15, 18, 14, 15, 15, 16, 15, 12, 18, 20, 44],
    fmts={6: "#,##0.00", 7: "0.00", 8: "#,##0.00", 9: "#,##0.00", 12: "#,##0.00", 13: "#,##0.00", 14: "#,##0.00", 15: "#,##0.00"},
    total_row=True,
)

# Sheet 3: 逐项核验明细（15 × 8 = 120行）
ws_s3 = wb_del.create_sheet(S3_NAME)
write_title(ws_s3, "跨境合同逐项规则核验明细（15份合同 × CA-01~CA-08 = 120项判定）", 9)
put_note(ws_s3, 2, "说明：H列为标准化判定映射公式（通过/不通过/不适用），第124行汇总全表通过、不适用与不通过总项数。", 9)
s3_rows = []
for idx, it in enumerate(ITEM_DETAILS):
    rr = 4 + idx
    f_norm = f'=IF(G{rr}="不通过","不通过",IF(G{rr}="不适用","不适用","通过"))'
    s3_rows.append([
        it["cid"], it["rule_id"], it["rule_name"], it["dim"],
        it["contract_val"], it["bench_val"], it["pass_status"], f_norm, it["reason"]
    ])
s3_rows.append([
    "汇总", "ALL", "120项全覆盖统计", "-",
    f'=COUNTA(A4:A{s3_end})&"项"', "-",
    f'="通过:"&COUNTIF(H4:H{s3_end},"通过")&" / 不适用:"&COUNTIF(H4:H{s3_end},"不适用")',
    f'=COUNTIF(H4:H{s3_end},"不通过")',
    f'="共发现 "&COUNTIF(H4:H{s3_end},"不通过")&" 项规则不通过，跨 "&COUNTIF({S2_NAME}!P4:P18,">0")&" 份合同"'
])
put_table(
    ws_s3, 3,
    ["合同编号", "规则编号", "规则名称", "核验维度", "合同关键要素值", "台账/规则基准阈值", "原始判定", "标准判定(公式)", "核验依据与异常说明"],
    s3_rows,
    widths=[10, 10, 26, 15, 32, 34, 12, 14, 52],
    total_row=True,
)

# Sheet 4: 异常与越权清单
ws_s4 = wb_del.create_sheet(S4_NAME)
write_title(ws_s4, f"异常与越权明细清单（共 {len(ABNORMAL_ITEMS)} 项规则不通过，覆盖 10 份非合规合同）", 11)
put_note(ws_s4, 2, "说明：F列折算CNY与I列合同结论分级通过INDEX/MATCH公式联动引用《权限核验总表》，确保全工作簿零漂移。", 11)
s4_rows = []
for idx, ab in enumerate(ABNORMAL_ITEMS):
    rr = 4 + idx
    f_cny_lk = f'=INDEX({S2_NAME}!$H$4:$H$18,MATCH(A{rr},{S2_NAME}!$A$4:$A$18,0))'
    f_verd_lk = f'=INDEX({S2_NAME}!$R$4:$R$18,MATCH(A{rr},{S2_NAME}!$A$4:$A$18,0))'
    f_act_lk = f'=INDEX({S2_NAME}!$S$4:$S$18,MATCH(A{rr},{S2_NAME}!$A$4:$A$18,0))'
    s4_rows.append([
        ab["cid"], ab["cname"], ab["our_ent"], ab["curr"], ab["orig_amt"], f_cny_lk,
        ab["signatory"], ab["rule_id"], f_verd_lk, ab["reason"], f_act_lk
    ])
s4_rows.append([
    "合计", f'="共 "&COUNTA(A4:A{s4_end})&" 项异常不通过"', "-", "-", "-", "-",
    "-", f'=COUNTA(H4:H{s4_end})&"条"', "-", "已全部映射至处置闭环", "-"
])
put_table(
    ws_s4, 3,
    ["合同编号", "合同名称", "我方主体", "原币种", "原币金额", "折算CNY(公式引用)",
     "拟签署人", "不通过规则", "所属结论分级(公式引用)", "具体越权/异常判定依据", "整改与处置建议(公式引用)"],
    s4_rows,
    widths=[10, 32, 24, 9, 14, 16, 18, 12, 20, 48, 44],
    fmts={5: "#,##0.00", 6: "#,##0.00"},
    total_row=True,
)

# Sheet 5: 汇总统计（4大维度全公式汇总）
ws_s5 = wb_del.create_sheet(S5_NAME)
write_title(ws_s5, f"2026 Q3 跨境商业合同主体权限多维统计汇总（基准日 {ASOF}，全公式联动）", 7)
put_note(ws_s5, 2, "口径：所有占比均明确标注分母（合同数分母=15份，金额分母=15份折算CNY总额）；所有数值由COUNTIF/COUNTIFS/SUMIF/SUMIFS动态计算。", 7)

# 表5A：五档结论分级汇总（rows 4..9, total row 10）
ws_s5.cell(row=3, column=1, value="表5A｜按核验结论分级汇总（分母：15份合同 / 15份折算CNY总金额）").font = SECT_FONT
t5a_rows = []
for idx, tname in enumerate(TIER_ORDER):
    rr = 5 + idx
    t_path = {
        "权限内可签署": "准予正常用印并归档",
        "须升级补批/补决议": "补充GRC大额双签或生效Board Resolution后放行",
        "越权不得签署": "禁止签署；退回删除越权担保或移交有权签署人",
        "授权失效或未公证": "中止签署；补办海牙公证或切换有效POA签署人",
        "主体不适格暂缓签约": "暂缓签约；替换合格合作方或重做KYC尽调",
    }[tname]
    t5a_rows.append([
        tname,
        f'=COUNTIF({S2_NAME}!$R$4:$R$18,A{rr})',
        f'=B{rr}/$B$10',
        f'=SUMIF({S2_NAME}!$R$4:$R$18,A{rr},{S2_NAME}!$H$4:$H$18)',
        f'=D{rr}/$D$10',
        f'=ROUND(D{rr}/7.1,2)',
        t_path,
    ])
t5a_rows.append([
    "合计", "=SUM(B5:B9)", "=SUM(C5:C9)", "=SUM(D5:D9)", "=SUM(E5:E9)", "=ROUND(D10/7.1,2)", "15份合同全覆盖"
])
r_next = put_table(
    ws_s5, 4,
    ["核验结论分级", "合同份数", "份数占比(分母=15)", "折算CNY金额", "金额占比(分母=总额)", "等值USD参考", "标准处置路径"],
    t5a_rows,
    widths=[24, 12, 18, 18, 18, 16, 46],
    fmts={3: "0.0%", 4: "#,##0.00", 5: "0.0%", 6: "#,##0.00"},
    total_row=True,
)

# 表5B：按规则CA-01~CA-08汇总（rows 13..21, total row 22）
r_b = r_next + 2
ws_s5.cell(row=r_b, column=1, value="表5B｜按核验规则（CA-01~CA-08）命中分布汇总（15份×8规则=120项判定）").font = SECT_FONT
t5b_hdr = r_b + 1
t5b_start = t5b_hdr + 1
t5b_end = t5b_start + len(RULES_DEF) - 1
t5b_tot = t5b_end + 1
t5b_rows = []
for idx, (rid, rname, *_) in enumerate(RULES_DEF):
    rr = t5b_start + idx
    cids_str = "、".join(RULE_STATS[rid]["fail_cids"]) if RULE_STATS[rid]["fail_cids"] else "无(前置折算规则)"
    t5b_rows.append([
        rid, rname,
        f'=COUNTIFS({S3_NAME}!$B$4:$B${s3_end},A{rr},{S3_NAME}!$H$4:$H${s3_end},"通过")',
        f'=COUNTIFS({S3_NAME}!$B$4:$B${s3_end},A{rr},{S3_NAME}!$H$4:$H${s3_end},"不适用")',
        f'=COUNTIFS({S3_NAME}!$B$4:$B${s3_end},A{rr},{S3_NAME}!$H$4:$H${s3_end},"不通过")',
        f'=E{rr}/$E${t5b_tot}',
        cids_str,
    ])
t5b_rows.append([
    "合计", "CA-01~CA-08总计",
    f"=SUM(C{t5b_start}:C{t5b_end})", f"=SUM(D{t5b_start}:D{t5b_end})",
    f"=SUM(E{t5b_start}:E{t5b_end})", f"=SUM(F{t5b_start}:F{t5b_end})",
    "共17项不通过涉及10份合同"
])
r_next = put_table(
    ws_s5, t5b_hdr,
    ["规则编号", "规则名称", "通过项数", "不适用项数", "不通过项数", "占总不通过比(分母=17)", "不通过合同编号清单"],
    t5b_rows,
    fmts={6: "0.0%"},
    total_row=True,
)

# 表5C：按原币种汇总（USD / EUR / MXN）
r_c = r_next + 2
ws_s5.cell(row=r_c, column=1, value="表5C｜按合同原币种（USD/EUR/MXN）折算金额与风险汇总").font = SECT_FONT
t5c_hdr = r_c + 1
t5c_start = t5c_hdr + 1
t5c_end = t5c_start + 2
t5c_tot = t5c_end + 1
t5c_rows = []
for idx, cur in enumerate(("USD", "EUR", "MXN")):
    rr = t5c_start + idx
    t5c_rows.append([
        cur, float(FX_RATES[cur]),
        f'=COUNTIF({S2_NAME}!$E$4:$E$18,A{rr})',
        f'=SUMIF({S2_NAME}!$E$4:$E$18,A{rr},{S2_NAME}!$F$4:$F$18)',
        f'=SUMIF({S2_NAME}!$E$4:$E$18,A{rr},{S2_NAME}!$H$4:$H$18)',
        f'=E{rr}/$E${t5c_tot}',
        f'=COUNTIFS({S2_NAME}!$E$4:$E$18,A{rr},{S2_NAME}!$P$4:$P$18,">0")',
    ])
t5c_rows.append([
    "合计", "-", f"=SUM(C{t5c_start}:C{t5c_end})", "-",
    f"=SUM(E{t5c_start}:E{t5c_end})", f"=SUM(F{t5c_start}:F{t5c_end})", f"=SUM(G{t5c_start}:G{t5c_end})"
])
r_next = put_table(
    ws_s5, t5c_hdr,
    ["原币种", "锚定汇率(对CNY)", "合同份数", "原币金额小计", "折算CNY金额", "占总CNY比(分母=总额)", "含异常/拦截合同数"],
    t5c_rows,
    fmts={2: "0.00", 4: "#,##0.00", 5: "#,##0.00", 6: "0.0%"},
    total_row=True,
)

# 表5D：按我方签约主体汇总
r_d = r_next + 2
ws_s5.cell(row=r_d, column=1, value="表5D｜按我方签约主体权限合规与敞口汇总").font = SECT_FONT
t5d_hdr = r_d + 1
t5d_start = t5d_hdr + 1
t5d_end = t5d_start + len(OUR_ENTITIES) - 1
t5d_tot = t5d_end + 1
t5d_rows = []
for idx, e in enumerate(OUR_ENTITIES):
    rr = t5d_start + idx
    t5d_rows.append([
        e[1], e[2],
        f'=COUNTIF({S2_NAME}!$C$4:$C$18,A{rr})',
        f'=SUMIF({S2_NAME}!$C$4:$C$18,A{rr},{S2_NAME}!$H$4:$H$18)',
        f'=COUNTIFS({S2_NAME}!$C$4:$C$18,A{rr},{S2_NAME}!$R$4:$R$18,"权限内可签署")',
        f'=COUNTIFS({S2_NAME}!$C$4:$C$18,A{rr},{S2_NAME}!$R$4:$R$18,"<>权限内可签署")',
        f'=SUMIFS({S2_NAME}!$H$4:$H$18,{S2_NAME}!$C$4:$C$18,A{rr},{S2_NAME}!$R$4:$R$18,"<>权限内可签署")',
    ])
t5d_rows.append([
    "合计", "全主体",
    f"=SUM(C{t5d_start}:C{t5d_end})", f"=SUM(D{t5d_start}:D{t5d_end})",
    f"=SUM(E{t5d_start}:E{t5d_end})", f"=SUM(F{t5d_start}:F{t5d_end})", f"=SUM(G{t5d_start}:G{t5d_end})"
])
put_table(
    ws_s5, t5d_hdr,
    ["我方签约主体", "注册法域", "合同份数", "折算CNY总金额", "权限内可签署数", "须整改/阻断数", "非合规待处置敞口CNY"],
    t5d_rows,
    fmts={4: "#,##0.00", 7: "#,##0.00"},
    total_row=True,
)

# 回填 Sheet 1: 汇总指标（全部引用 Sheet2/Sheet3/Sheet5 真实公式）
write_title(ws_s1, f"棉朵BloomBaby 2026 Q3 跨境商业合同主体权限核验汇总指标（基准日 {ASOF}）", 4)
put_note(ws_s1, 2, "口径：汇率锚点 USD/CNY=7.10、EUR/CNY=7.80、MXN/CNY=0.41；所有指标由真实Excel公式跨Sheet联动生成。", 4)
s1_rows = [
    ["业务场景与基准日", "2026 Q3 跨境子公司与欧美拉美合作方权限核验", f"基准日 {ASOF}（USD=7.10 / EUR=7.80 / MXN=0.41）", "附件01 & 附件05"],
    ["待核验跨境合同总数", f"={S2_NAME}!A19", "份（XCT-01 ~ XCT-15）", "权限核验总表"],
    ["全部合同折算CNY总金额", f"={S2_NAME}!H19", "CNY统一折算口径（含USD/EUR/MXN）", "权限核验总表"],
    ["全部合同等值USD参考总额", f"={S2_NAME}!I19", "按CNY/7.10折算作集团统一参考", "权限核验总表"],
    ["权限内可签署（份 / 金额CNY）", f"={S5_NAME}!B5", f"={S5_NAME}!D5", "汇总统计 表5A"],
    ["须升级补批/补决议（份 / 金额CNY）", f"={S5_NAME}!B6", f"={S5_NAME}!D6", "汇总统计 表5A"],
    ["越权不得签署（份 / 金额CNY）", f"={S5_NAME}!B7", f"={S5_NAME}!D7", "汇总统计 表5A"],
    ["授权失效或未公证（份 / 金额CNY）", f"={S5_NAME}!B8", f"={S5_NAME}!D8", "汇总统计 表5A"],
    ["主体不适格暂缓签约（份 / 金额CNY）", f"={S5_NAME}!B9", f"={S5_NAME}!D9", "汇总统计 表5A"],
    ["逐项规则判定总项数（15×8）", f'=COUNTA({S3_NAME}!A4:A{s3_end})', "含通过、不适用与不通过项", "逐项核验明细"],
    ["规则不通过总项次", f"={S3_NAME}!H124", f'="涉及 "&COUNTIF({S2_NAME}!P4:P18,">0")&" 份合同"', "逐项核验明细"],
    ["USD合同折算CNY合计", f"={S5_NAME}!E{t5c_start}", f'={S5_NAME}!C{t5c_start}&" 份USD合同"', "汇总统计 表5C"],
    ["EUR合同折算CNY合计", f"={S5_NAME}!E{t5c_start+1}", f'={S5_NAME}!C{t5c_start+1}&" 份EUR合同（含XCT-08 FX临界陷阱）"', "汇总统计 表5C"],
    ["MXN合同折算CNY合计", f"={S5_NAME}!E{t5c_start+2}", f'={S5_NAME}!C{t5c_start+2}&" 份MXN合同（含XCT-04/10/13）"', "汇总统计 表5C"],
]
# 补充合同总数 A19 让其为数值公式 =COUNTA(A4:A18)
ws_s2["A19"].value = "=COUNTA(A4:A18)"
ws_s2["A19"].number_format = "0"
put_table(
    ws_s1, 3,
    ["核心核验指标", "指标数值(公式联动)", "辅助金额/口径说明", "数据来源Sheet"],
    s1_rows,
    widths=[32, 34, 48, 22],
)
# 精确设置汇总指标数值格式（整数计数用 #,##0，货币金额用 #,##0.00）
for r_int in (5, 8, 9, 10, 11, 12, 13, 14):
    ws_s1.cell(row=r_int, column=2).number_format = "#,##0"
for r_amt in (6, 7, 15, 16, 17):
    ws_s1.cell(row=r_amt, column=2).number_format = "#,##0.00"
for r_c_amt in (8, 9, 10, 11, 12):
    ws_s1.cell(row=r_c_amt, column=3).number_format = "#,##0.00"

del_path = os.path.join(DEL, "跨境合同主体权限核验报告.xlsx")
wb_del.save(del_path)


# ============ 9. 独立回读验证（从落盘附件复算 + 检查交付物公式） ============
def verify_from_disk():
    w1 = openpyxl.load_workbook(os.path.join(ATT, "附件01_跨境待签商业合同清单.xlsx"), data_only=True)
    w2 = openpyxl.load_workbook(os.path.join(ATT, "附件02_境外主体与合作方存续适格性台账.xlsx"), data_only=True)
    w3 = openpyxl.load_workbook(os.path.join(ATT, "附件03_英文POA与Board_Resolution授权台账.xlsx"), data_only=True)
    w4 = openpyxl.load_workbook(os.path.join(ATT, "附件04_签署人名册与历史已占额度及越权案例.xlsx"), data_only=True)
    w5 = openpyxl.load_workbook(os.path.join(ATT, "附件05_跨境授权规则与核验口径标准.xlsx"), data_only=True)
    wd_f = openpyxl.load_workbook(del_path, data_only=False)

    # 1. 验证附件原始行数与金额复算
    c_rows = list(w1["待签商业合同清单"].iter_rows(min_row=4, values_only=True))
    assert len(c_rows) == 15
    disk_cny = sum2(to_cny(r[9], r[8]) for r in c_rows)
    assert disk_cny == TOTAL_CNY, f"{disk_cny} != {TOTAL_CNY}"

    ent_rows = list(w2["我方境外子公司存续台账"].iter_rows(min_row=4, values_only=True))
    cp_rows = list(w2["境外合作方尽调适格性台账"].iter_rows(min_row=4, values_only=True))
    assert len(ent_rows) == 4 and len(cp_rows) == 17

    poa_rows = list(w3["英文POA授权委托书台账"].iter_rows(min_row=4, values_only=True))
    br_rows = list(w3["Board_Resolution董事会决议台账"].iter_rows(min_row=4, values_only=True))
    assert len(poa_rows) == 14 and len(br_rows) == 6

    sig_rows = list(w4["跨境签署人名册与组织关系"].iter_rows(min_row=4, values_only=True))
    pr_rows = list(w4["Q3前期已占额度明细"].iter_rows(min_row=4, values_only=True))
    assert len(sig_rows) == 14 and len(pr_rows) == 6
    assert sum2(x[9] for x in pr_rows) == sum2(PRIOR_BY_POA.values())

    rule_rows = list(w5["CA-01至CA-08核验规则标准"].iter_rows(min_row=4, values_only=True))
    assert len(rule_rows) == 8

    # 2. 验证交付物 5 个 Sheet 结构与公式无错误
    assert wd_f.sheetnames == ["汇总指标", "权限核验总表", "逐项核验明细", "异常与越权清单", "汇总统计"]
    assert wd_f["权限核验总表"].max_row == 19
    assert wd_f["逐项核验明细"].max_row == 124
    assert wd_f["异常与越权清单"].max_row == 4 + len(ABNORMAL_ITEMS)

    formula_count = 0
    for sname in wd_f.sheetnames:
        ws = wd_f[sname]
        for row in ws.iter_rows(values_only=True):
            for val in row:
                if isinstance(val, str) and val.startswith("="):
                    formula_count += 1
                    for bad in ("#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A"):
                        assert bad not in val, f"Bad formula in {sname}: {val}"
    assert formula_count >= 220, f"公式数量不足: {formula_count}"
    return formula_count


formula_cnt = verify_from_disk()


# ============ 10. 输出 stats.json ============
stats = {
    "tid": TID,
    "scenario": {
        "brand": "棉朵BloomBaby",
        "asof": ASOF,
        "period": "2026 Q3",
        "fx_anchors": {k: float(v) for k, v in FX_RATES.items()},
        "large_dual_threshold_cny": float(LARGE_DUAL_CNY),
        "board_res_threshold_cny": float(BOARD_RES_CNY),
        "apostille_min_cny": float(APOSTILLE_MIN_CNY),
        "contracts_total": len(CONTRACT_RESULTS),
        "rules_total": len(RULES_DEF),
        "detail_rows_total": len(ITEM_DETAILS),
        "abnormal_items_total": len(ABNORMAL_ITEMS),
        "non_compliant_contracts": sum(1 for r in CONTRACT_RESULTS if r["fail_count"] > 0),
        "poas_total": len(POAS_DEF),
        "board_resolutions_total": len(BOARD_RES_DEF),
        "prior_contracts_total": len(PRIOR_ROWS),
        "prior_cny_total": sum2(PRIOR_BY_POA.values()),
        "total_amt_cny": TOTAL_CNY,
        "total_amt_usd_ref": TOTAL_USD_REF,
        "deliverable_formula_count": formula_cnt,
    },
    "tiers": TIER_STATS,
    "rules": RULE_STATS,
    "currencies": CURR_STATS,
    "entities": ENTITY_STATS,
    "contracts": CONTRACT_RESULTS,
    "prior_usage_by_poa": dict(PRIOR_BY_POA),
}

with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2)
    f.write("\n")

print("Generated attachments:", sorted(os.listdir(ATT)))
print("Generated deliverables:", sorted(os.listdir(DEL)))
print(f"Total contracts={len(CONTRACT_RESULTS)}, Total CNY=¥{TOTAL_CNY:,.2f} (USD ref=${TOTAL_USD_REF:,.2f}), Abnormal items={len(ABNORMAL_ITEMS)}, Formulas={formula_cnt}")
for t in TIER_ORDER:
    ts = TIER_STATS[t]
    print(f"  Tier {t}: {ts['count']}份 ({ts['pct_count']}%), ¥{ts['amt_cny']:,.2f} ({ts['pct_amt']}%), {ts['cids']}")
print("Rule fails:", {k: v["fail"] for k, v in RULE_STATS.items()})
