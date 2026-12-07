#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037538661568299 资本项目与投资者沟通工作流 > 核验投资者材料数据（P1，meta_hit=true）
场景：棉朵BloomBaby《2025可持续发展报告》定稿前专项核验——报告草案含16条ESG量化主张，
须对照ESG经营数据底稿、第三方核证边界、口径参数与核验规则ESG-V01~10逐条复算，
并核验第三方核证范围与口径披露充分性，输出《2025可持续发展报告ESG数据核验报告》。
基准日2026-03-20，报告期FY2025（2025-01~12），数据截至2025-12-31。
与T6（FY2025业绩通稿经营数据点）区隔：本题为ESG数据域+核证边界口径；
与T4（ESG底稿编制）区隔：本题为核验已有报告数据而非编制底稿；
与P1参考包（B轮融资路演材料）区隔：本题为可持续发展报告ESG指标而非融资材料。
产出：attachments/ 5份xlsx + deliverables/ 1份多Sheet xlsx（含真实公式） + tmp/stats.json
"""
import json
import os
import sys
from datetime import date, timedelta

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from xlsx_common import autowidth, wrap_all, write_title

TID = "7709037538661568299"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF = "2026-03-20"
CUTOFF = "2025-12-31"

# ============ 样式 ============
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
NOTE_FONT = Font(size=9, color="595959", italic=True)
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP_TOP = Alignment(wrap_text=True, vertical="top")


def put_table(ws, start_row, headers, rows, fmts=None, widths=None):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=start_row, column=j, value=h)
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.border = THIN
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for i, row in enumerate(rows):
        for j, v in enumerate(row, 1):
            c = ws.cell(row=start_row + 1 + i, column=j, value=v)
            c.border = THIN
            c.alignment = WRAP_TOP
            if fmts and j in fmts:
                c.number_format = fmts[j]
    if widths:
        autowidth(ws, widths)
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(rows)


def put_note(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = WRAP_TOP
    return row + 1


def put_sect(ws, row, text, ncol=8):
    c = ws.cell(row=row, column=1, value=text)
    c.font = SECT_FONT
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)
    return row + 1


# ============ 1. 源数据：碳排放台账（附件02-1，单位 tCO2e） ============
# (排放源, 范围, 2024, 2025, 口径说明)
CARBON_ROWS = [
    ("自有物流车队（燃油）", "Scope 1", 1240, 980, "柴油/汽油车队直接排放"),
    ("杭州仓燃气锅炉及暖通", "Scope 1", 310, 260, "天然气燃烧"),
    ("SH-S01 上海静安旗舰店", "Scope 2", 640, 560, "外购电力·地点法"),
    ("CD-S01 成都春熙旗舰店", "Scope 2", 390, 340, "外购电力·地点法"),
    ("杭州总部与杭州仓", "Scope 2", 1020, 890, "外购电力·地点法"),
    ("北美仓（美西FBA+海外仓）", "Scope 2", 810, 720, "外购电力·地点法"),
    ("欧洲仓（波兰）", "Scope 2", 690, 610, "外购电力·地点法"),
    ("墨西哥仓", "Scope 2", 480, 420, "外购电力·地点法"),
    ("其他办公与测试设施", "Scope 2", 570, 500, "外购电力·地点法"),
    ("采购商品与服务", "Scope 3", 10120, 9240, "GHG Protocol类别1· spend法"),
    ("上游运输与仓储", "Scope 3", 3140, 2860, "类别4/9"),
    ("下游运输与末端配送", "Scope 3", 2180, 1940, "类别9/11"),
    ("员工商务差旅", "Scope 3", 680, 620, "类别6"),
    ("员工通勤", "Scope 3", 860, 780, "类别7"),
    ("运营废弃物处理", "Scope 3", 460, 420, "类别5"),
]
# 电力与绿电（MWh）
ELECTRIC = {
    "total_mwh": {"2024": 5210, "2025": 4860},
    "green_mwh": {"2024": 2860, "2025": 3500},
    "green_factor": 0.55,  # tCO2e/MWh 绿电减排折算因子（附件04口径）
}


def carbon_sum(scope, year_idx):
    return sum(r[2 + year_idx] for r in CARBON_ROWS if r[1] == scope)


S1_24, S1_25 = carbon_sum("Scope 1", 0), carbon_sum("Scope 1", 1)
S2_24, S2_25 = carbon_sum("Scope 2", 0), carbon_sum("Scope 2", 1)
S3_24, S3_25 = carbon_sum("Scope 3", 0), carbon_sum("Scope 3", 1)
S12_24, S12_25 = S1_24 + S2_24, S1_25 + S2_25
S12_YOY = (S12_25 / S12_24 - 1) * 100
S3_YOY = (S3_25 / S3_24 - 1) * 100
GREEN_FACTOR = ELECTRIC["green_factor"]
CLEAN_24 = ELECTRIC["green_mwh"]["2024"] / ELECTRIC["total_mwh"]["2024"] * 100
CLEAN_25 = ELECTRIC["green_mwh"]["2025"] / ELECTRIC["total_mwh"]["2025"] * 100
GREEN_CREDIT_25 = ELECTRIC["green_mwh"]["2025"] * GREEN_FACTOR
GREEN_CREDIT_24 = ELECTRIC["green_mwh"]["2024"] * GREEN_FACTOR
S2_MKT_25 = S2_25 - GREEN_CREDIT_25
S2_MKT_24 = S2_24 - GREEN_CREDIT_24
S12_MKT_25 = S1_25 + S2_MKT_25
S12_MKT_24 = S1_24 + S2_MKT_24

# ============ 2. 源数据：包装材料台账（附件02-2，单位 吨） ============
# (材料, 类别, 2024, 2025, 可回收, 其中PCR再生料2025(吨), 备注)
PACKAGING_ROWS = [
    ("瓦楞纸箱及纸质包装", "纸质包装", 660, 580, "是", 0, "FSC认证纸张"),
    ("纸浆模塑内托与缓冲件", "纸质包装", 120, 96, "是", 0, "可堆肥材质"),
    ("可回收PE塑料膜及袋", "塑料包装", 210, 168, "是", 96, "单一材质PE"),
    ("复合塑料膜（多层共挤）", "塑料包装", 200, 192, "否", 48, "PE/PA复合结构"),
    ("EPE珍珠棉及气泡柱缓冲", "缓冲填充", 130, 140, "否", 0, "发泡聚乙烯"),
    ("纸质胶带及标签", "辅料", 16, 24, "是", 0, "纸基材质"),
    ("其他封箱带及复合辅料", "辅料", 12, 40, "否", 0, "含塑料封箱带"),
]
PACK_24 = sum(r[2] for r in PACKAGING_ROWS)
PACK_25 = sum(r[3] for r in PACKAGING_ROWS)
PACK_YOY = (PACK_25 / PACK_24 - 1) * 100
PACK_RECY_25 = sum(r[3] for r in PACKAGING_ROWS if r[4] == "是")
PACK_RECY_PCT = PACK_RECY_25 / PACK_25 * 100
PACK_PLASTIC_25 = sum(r[3] for r in PACKAGING_ROWS if r[1] == "塑料包装")
PACK_PCR_25 = sum(r[5] for r in PACKAGING_ROWS)
PACK_PCR_PCT = PACK_PCR_25 / PACK_PLASTIC_25 * 100

# ============ 3. 源数据：供应商社会责任台账（附件02-3，64家在册有效供应商） ============
SUP_GROUPS = [
    # (tier, 审计状态, 2025新增, 数量)
    ("Tier-1", "已审计", False, 19),
    ("Tier-1", "已审计", True, 2),
    ("Tier-1", "审核中", False, 1),
    ("Tier-1", "未审计", False, 2),
    ("Tier-2", "已审计", False, 17),
    ("Tier-2", "已审计", True, 3),
    ("Tier-2", "审核中", False, 7),
    ("Tier-2", "审核中", True, 1),
    ("Tier-2", "未审计", False, 12),
]
SUP_CAT = ["面料与辅料", "五金与电子件", "纸浆与纸箱原料", "塑料粒子与膜材", "包装制品加工",
           "物流与仓储服务", "检测认证服务", "设备维保", "印刷与标签"]
SUP_SUFFIX = {"面料与辅料": "纺织", "五金与电子件": "电子", "纸浆与纸箱原料": "纸品",
              "塑料粒子与膜材": "塑胶", "包装制品加工": "包装", "物流与仓储服务": "物流",
              "检测认证服务": "检测", "设备维保": "机电", "印刷与标签": "印务"}
SUP_BRAND = ["恒晟", "绿源", "正茂", "润丰", "安捷", "博川", "立信", "广源", "精工", "优联",
             "中林", "华晶", "凯迪", "瑞诚", "天成", "联合"]
SUP_COUNTRY = ["中国（浙江）", "中国（江苏）", "中国（广东）", "中国（福建）", "中国（山东）",
               "越南", "印度", "土耳其", "波兰", "墨西哥"]
AUDIT_ORG = ["SGS验厂", "BV必维审核", "华测验厂", "Intertek验厂", "必维国际", "SGS通标"]
BASE_DATE = date(2024, 1, 15)


def build_suppliers():
    rows = []
    idx = 0
    for tier, status, is_new, cnt in SUP_GROUPS:
        for k in range(cnt):
            idx += 1
            cat = SUP_CAT[idx % len(SUP_CAT)]
            country = SUP_COUNTRY[idx % len(SUP_COUNTRY)]
            brand = SUP_BRAND[idx % len(SUP_BRAND)]
            name = f"{brand}{SUP_SUFFIX[cat]}有限公司"
            if not country.startswith("中国"):
                name = f"{country}{brand}{SUP_SUFFIX[cat]}有限公司"
            if tier == "Tier-1":
                amt = 180 + (idx * 37) % 471  # 180~650万元
            else:
                amt = 25 + (idx * 29) % 136   # 25~160万元
            if status == "已审计":
                org = AUDIT_ORG[idx % len(AUDIT_ORG)]
                d = BASE_DATE + timedelta(days=(idx * 23) % 640)
                adate = d.strftime("%Y-%m-%d")
            elif status == "审核中":
                org, adate = "审核进行中", "预计2026Q1出具"
            else:
                org, adate = "—", "计划2026Q2启动"
            rows.append([f"SUP-{idx:03d}", name, cat, country, tier, amt, status, org, adate,
                         "是" if is_new else "否"])
    return rows


SUPPLIERS = build_suppliers()
SUP_TOTAL = len(SUPPLIERS)
SUP_AUDITED = sum(1 for s in SUPPLIERS if s[6] == "已审计")
SUP_COV = SUP_AUDITED / SUP_TOTAL * 100
SUP_T1 = [s for s in SUPPLIERS if s[4] == "Tier-1"]
SUP_T1_AUD = sum(1 for s in SUP_T1 if s[6] == "已审计")
SUP_T1_COV = SUP_T1_AUD / len(SUP_T1) * 100
SUP_NEW = [s for s in SUPPLIERS if s[9] == "是"]
SUP_NEW_AUD = sum(1 for s in SUP_NEW if s[6] == "已审计")
SUP_NEW_COV = SUP_NEW_AUD / len(SUP_NEW) * 100

# ============ 4. 源数据：员工构成台账（附件02-4，118人在职口径） ============
# (部门, 总数, 管理层数, 女性总数, 女性管理层数)
DEPTS = [
    ("商品中心", 26, 6, 15, 2),
    ("供应链中心", 22, 5, 12, 2),
    ("品牌营销中心", 24, 6, 16, 4),
    ("海外运营中心", 28, 8, 18, 5),
    ("财务法务部", 10, 4, 6, 1),
    ("总部综合职能", 8, 5, 4, 1),
]
DEPT_POS = {
    "商品中心": ["商品企划专员", "商品数据分析师", "采购专员", "供应商管理专员", "质检专员", "SKU运营专员"],
    "供应链中心": ["仓储主管", "物流协调专员", "海外仓运营专员", "关务专员", "供应链计划专员", "质量工程师"],
    "品牌营销中心": ["品牌专员", "内容运营专员", "投放专员", "视觉设计师", "社媒运营专员", "达人合作专员"],
    "海外运营中心": ["Amazon运营专员", "TikTok运营专员", "Shopify运营专员", "MercadoLibre运营专员", "客服主管", "区域运营专员"],
    "财务法务部": ["会计专员", "财务分析师", "法务专员", "内审专员", "税务专员"],
    "总部综合职能": ["HR专员", "行政专员", "IT支持专员", "培训专员", "办公室主任", "司机/后勤"],
}
DEPT_LOC = {
    "商品中心": ["杭州", "杭州", "上海", "成都", "杭州", "远程-北美"],
    "供应链中心": ["杭州", "上海", "宁波", "成都", "杭州", "墨西哥"],
    "品牌营销中心": ["杭州", "上海", "远程-北美", "远程-欧洲", "杭州", "成都"],
    "海外运营中心": ["杭州", "上海", "远程-北美", "远程-欧洲", "墨西哥", "成都"],
    "财务法务部": ["杭州", "杭州", "上海", "杭州", "成都"],
    "总部综合职能": ["杭州", "杭州", "杭州", "上海", "成都", "杭州"],
}
MGR_LEVELS = ["总监", "高级经理", "主管"]
STAFF_LEVELS = ["资深专员", "专员", "初级专员"]
AGE_CYCLE = ["30岁以下"] * 7 + ["30-39岁"] * 8 + ["40-49岁"] * 4 + ["50岁及以上"]


def mgr_level(i, m):
    if i == 0:
        return "总监"
    if i <= max(1, m // 2):
        return "高级经理"
    return "主管"


def build_employees():
    rows = []
    eid = 0
    for dept, total, mgr_n, fem_n, fem_mgr_n in DEPTS:
        # 管理层
        for i in range(mgr_n):
            eid += 1
            gender = "女" if i < fem_mgr_n else "男"
            pos = DEPT_POS[dept][i % len(DEPT_POS[dept])]
            lvl = mgr_level(i, mgr_n)
            age = AGE_CYCLE[(eid + i) % len(AGE_CYCLE)]
            loc = DEPT_LOC[dept][(i + len(dept)) % len(DEPT_LOC[dept])]
            rows.append([f"E{eid:04d}", dept, pos, lvl, "是", gender, age, loc])
        # 非管理层
        staff_n = total - mgr_n
        staff_fem = fem_n - fem_mgr_n
        for i in range(staff_n):
            eid += 1
            gender = "女" if i < staff_fem else "男"
            pos = DEPT_POS[dept][(i + mgr_n) % len(DEPT_POS[dept])]
            lvl = STAFF_LEVELS[i % len(STAFF_LEVELS)]
            age = AGE_CYCLE[(eid + i) % len(AGE_CYCLE)]
            loc = DEPT_LOC[dept][(i + 2 + len(dept)) % len(DEPT_LOC[dept])]
            rows.append([f"E{eid:04d}", dept, pos, lvl, "否", gender, age, loc])
    return rows


EMPLOYEES = build_employees()
EMP_TOTAL = len(EMPLOYEES)
EMP_FEMALE = sum(1 for e in EMPLOYEES if e[5] == "女")
EMP_FEMALE_PCT = EMP_FEMALE / EMP_TOTAL * 100
EMP_MGR = sum(1 for e in EMPLOYEES if e[4] == "是")
EMP_FMGR = sum(1 for e in EMPLOYEES if e[4] == "是" and e[5] == "女")
EMP_FMGR_PCT = EMP_FMGR / EMP_MGR * 100
AGE_LT30 = sum(1 for e in EMPLOYEES if e[6] == "30岁以下")
AGE_LT30_PCT = AGE_LT30 / EMP_TOTAL * 100

# ============ 5. 源数据：社区投入台账（附件02-5，单位 元） ============
COMMUNITY_ROWS = [
    ("春蕾计划母婴健康公益项目合作", 620000, "与公益组织联合项目"),
    ("2025年强台风灾区母婴物资援助", 180000, "台风灾害应急捐赠"),
    ("乡村幼儿园阅读角捐赠计划", 240000, "县域幼教支持"),
    ("员工慈善基金配捐", 360000, "1:1配捐机制"),
    ("高校母婴产业产学研合作", 260000, "产学研课题资助"),
    ("其他公益捐赠", 200000, "多点零星捐赠合计"),
]
COMM_TOTAL = sum(r[1] for r in COMMUNITY_ROWS)
COMM_WAN = COMM_TOTAL / 10000

# ============ 6. 经营基数 ============
REVENUE = {"FY2025": 7200.0, "FY2024": 6400.0}  # 万元
INTENSITY_25 = S12_25 / REVENUE["FY2025"]
INTENSITY_24 = S12_24 / REVENUE["FY2024"]

# ============ 7. 16条量化主张（附件01）与逐条核验 ============
# recalc_key 对应 stats/底稿指标；tol 为判定容差；verdict_override 用于定性/缺口
CLAIMS = [
    dict(id="K01", loc="报告P12·气候行动", metric="2025年范围1+2温室气体排放总量及同比",
         mtext="5,280 tCO2e，较2024年下降14.1%", mnum=5280.0, unit="tCO2e",
         period="FY2025 vs FY2024", caliber="范围1+2·地点法",
         assurance="声称经核证", key="scope12_2025", tol=52.8,
         note="复算总量5,280 tCO2e一致；同比复算-14.1%（5,280/6,150-1=-14.15%）与材料一致"),
    dict(id="K02", loc="报告P12·气候行动", metric="碳排放强度（范围1+2）",
         mtext="0.73 tCO2e/万元营业收入", mnum=0.73, unit="tCO2e/万元",
         period="FY2025", caliber="强度=范围1+2排放÷营业收入（7,200万元）",
         assurance="声称经核证", key="intensity_2025", tol=0.02,
         note="复算0.7333 tCO2e/万元（5,280÷7,200），四舍五入0.73一致"),
    dict(id="K03", loc="报告P13·气候行动", metric="范围3温室气体排放总量",
         mtext="18,400 tCO2e（经第三方核证机构核证）", mnum=18400.0, unit="tCO2e",
         period="FY2025", caliber="范围3·估算口径",
         assurance="声称经核证", key="scope3_2025", tol=184.0,
         note="复算15,860 tCO2e，材料值高2,540 tCO2e（+16.0%）；且范围3为估算口径、不在核证边界内，不得表述'经核证'"),
    dict(id="K04", loc="报告P13·气候行动", metric="清洁电力消纳占比",
         mtext="65%", mnum=65.0, unit="%",
         period="FY2025", caliber="绿电（PPA+绿证）÷总用电量",
         assurance="声称经核证", key="clean_power_2025", tol=0.5,
         note="复算72.0%（绿电3,500 MWh÷用电4,860 MWh），材料值低7.0pp"),
    dict(id="K05", loc="报告P15·负责任包装", metric="可回收包装占比（重量法）",
         mtext="70%", mnum=70.0, unit="%",
         period="FY2025", caliber="可回收包装重量÷包装总重量",
         assurance="声称经核证", key="pack_recyclable_pct", tol=0.5,
         note="复算70.0%（868吨÷1,240吨）一致"),
    dict(id="K06", loc="报告P15·负责任包装", metric="再生塑料（PCR）占塑料包装重量比",
         mtext="45%", mnum=45.0, unit="%",
         period="FY2025", caliber="PCR再生料÷塑料包装总量",
         assurance="声称经核证", key="pack_pcr_pct", tol=0.5,
         note="复算40.0%（PCR 144吨÷塑料包装360吨），材料值高5.0pp"),
    dict(id="K07", loc="报告P15·负责任包装", metric="包装总消耗量同比",
         mtext="同比下降8%", mnum=-8.0, unit="%",
         period="FY2025 vs FY2024", caliber="包装总量同比",
         assurance="未标注", key="pack_yoy_pct", tol=0.5,
         note="复算-8.0%（1,240吨÷1,348吨-1=-8.01%）与材料一致"),
    dict(id="K08", loc="报告P18·负责任供应链", metric="在册供应商社会责任审计覆盖率",
         mtext="64.1%", mnum=64.1, unit="%",
         period="截至2025-12-31", caliber="已审计÷在册有效供应商（64家）",
         assurance="声称经核证", key="sup_coverage", tol=0.5,
         note="复算64.1%（41÷64=64.06%）一致"),
    dict(id="K09", loc="报告P18·负责任供应链", metric="核心供应商（Tier-1）审计覆盖率",
         mtext="92%", mnum=92.0, unit="%",
         period="截至2025-12-31", caliber="Tier-1已审计÷Tier-1供应商（24家）",
         assurance="声称经核证", key="sup_t1_coverage", tol=0.5,
         note="复算87.5%（21÷24），材料值高4.5pp"),
    dict(id="K10", loc="报告P18·负责任供应链", metric="2025年新增供应商准入审计覆盖率",
         mtext="100%", mnum=100.0, unit="%",
         period="2025年新增供应商", caliber="新增已审计÷新增供应商（6家）",
         assurance="未标注", key="sup_new_coverage", tol=0.5,
         note="复算83.3%（5÷6），材料值高16.7pp"),
    dict(id="K11", loc="报告P21·员工与多元", metric="女性员工占比",
         mtext="62%", mnum=62.0, unit="%",
         period="截至2025-12-31", caliber="女性员工÷员工总数（118人）",
         assurance="声称经核证", key="emp_female_pct", tol=0.5,
         note="复算60.2%（71÷118=60.17%），材料值高1.8pp"),
    dict(id="K12", loc="报告P21·员工与多元", metric="女性管理层占比",
         mtext="44.1%", mnum=44.1, unit="%",
         period="截至2025-12-31", caliber="女性管理层÷管理层（34人）",
         assurance="声称经核证", key="emp_female_mgr_pct", tol=0.5,
         note="复算44.1%（15÷34=44.12%）一致"),
    dict(id="K13", loc="报告P22·治理与董事会", metric="董事会女性董事占比",
         mtext="30%", mnum=30.0, unit="%",
         period="截至2025-12-31", caliber="女性董事÷董事会成员",
         assurance="未标注", key=None, tol=None,
         note="董事会成员名单与性别构成底稿未提供，按ESG-V08标数据缺口；且董事会构成不在核证边界内"),
    dict(id="K14", loc="报告P24·社区与公益", metric="2025年社区投入总额",
         mtext="186万元", mnum=186.0, unit="万元",
         period="FY2025", caliber="现金捐赠+公益项目合作（不含志愿折算）",
         assurance="声称经核证", key="community_wan", tol=1.86,
         note="复算186.0万元（6项合计1,860,000元）一致"),
    dict(id="K15", loc="报告P24·社区与公益", metric="员工志愿服务累计工时",
         mtext="12,600小时", mnum=12600.0, unit="小时",
         period="FY2025", caliber="志愿服务工时",
         assurance="未标注", key=None, tol=None,
         note="志愿服务工时记录/系统导出底稿未提供，按ESG-V08标数据缺口；且志愿工时不在核证边界内"),
    dict(id="K16", loc="报告P26·核证声明", metric="核证范围总括表述",
         mtext="本报告全部ESG量化指标均经第三方独立核证",
         mnum=None, unit="—", period="FY2025", caliber="核证边界披露",
         assurance="声称经核证", key=None, tol=None,
         note="核证边界明细显示范围3排放、供应商个体审核报告、董事会构成、志愿工时等不在核证范围，报告未逐项披露边界与保证类型，笼统声称'全部经核证'构成披露不充分"),
]


def recalc_value(claim):
    """返回 (复算数值, 复算显示文本)"""
    k = claim["key"]
    if k is None:
        if claim["id"] == "K16":
            return None, "核证边界外项未逐项披露"
        return None, "数据缺口"
    vals = {
        "scope12_2025": (S12_25, f"{S12_25:,.0f} tCO2e；同比{S12_YOY:.1f}%"),
        "intensity_2025": (INTENSITY_25, f"{INTENSITY_25:.4f} tCO2e/万元"),
        "scope3_2025": (S3_25, f"{S3_25:,.0f} tCO2e"),
        "clean_power_2025": (CLEAN_25, f"{CLEAN_25:.1f}%"),
        "pack_recyclable_pct": (PACK_RECY_PCT, f"{PACK_RECY_PCT:.1f}%"),
        "pack_pcr_pct": (PACK_PCR_PCT, f"{PACK_PCR_PCT:.1f}%"),
        "pack_yoy_pct": (PACK_YOY, f"{PACK_YOY:.1f}%"),
        "sup_coverage": (SUP_COV, f"{SUP_COV:.2f}%"),
        "sup_t1_coverage": (SUP_T1_COV, f"{SUP_T1_COV:.1f}%"),
        "sup_new_coverage": (SUP_NEW_COV, f"{SUP_NEW_COV:.1f}%"),
        "emp_female_pct": (EMP_FEMALE_PCT, f"{EMP_FEMALE_PCT:.2f}%"),
        "emp_female_mgr_pct": (EMP_FMGR_PCT, f"{EMP_FMGR_PCT:.2f}%"),
        "community_wan": (COMM_WAN, f"{COMM_WAN:,.1f}万元"),
    }
    return vals[k]


def claim_verdict(claim):
    if claim["id"] == "K16":
        return "不通过"
    v, _ = recalc_value(claim)
    if v is None:
        return "无法核验"
    return "通过" if abs(v - claim["mnum"]) <= claim["tol"] else "不通过"


CLAIM_RESULTS = []
for c in CLAIMS:
    v, vtext = recalc_value(c)
    CLAIM_RESULTS.append(dict(id=c["id"], verdict=claim_verdict(c), recalc=v, recalc_text=vtext))
N_PASS = sum(1 for r in CLAIM_RESULTS if r["verdict"] == "通过")
N_FAIL = sum(1 for r in CLAIM_RESULTS if r["verdict"] == "不通过")
N_UNVER = sum(1 for r in CLAIM_RESULTS if r["verdict"] == "无法核验")

# ============ 8. 写 5 份输入附件 ============
# --- 附件01：2025可持续发展报告量化主张清单 ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
write_title(ws, "附件01 · 棉朵BloomBaby《2025可持续发展报告》量化主张清单（核验对象）", 9)
r = put_note(ws, 3, f"基准日{ASOF} | 报告期FY2025（2025-01~12） | 数据截至{CUTOFF} | 本表为待核验主张清单，'材料值'为报告草案原文表述，'数值'列供程序化比对。")
r = put_note(ws, r, "口径说明：①本表不含核验结论，判定由核验方按附件05规则ESG-V01~10与附件03核证边界执行；②'核证表述'列为报告草案原文标注，可能与附件03实际核证边界不一致，须核验。")

ws = wb.create_sheet("数据点清单")
hdr = ["主张编号", "报告章节", "指标名称", "材料值", "数值", "单位", "期间", "口径标注", "核证表述"]
rows = [[c["id"], c["loc"], c["metric"], c["mtext"], c["mnum"], c["unit"], c["period"], c["caliber"], c["assurance"]] for c in CLAIMS]
put_table(ws, 1, hdr, rows,
          fmts={5: "0.00", 6: "@"},
          widths=[10, 20, 30, 34, 12, 14, 20, 34, 12])
wb.save(os.path.join(ATT, "附件01_2025可持续发展报告量化主张清单.xlsx"))

# --- 附件02：ESG经营数据底稿（6 sheets） ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
write_title(ws, "附件02 · 棉朵BloomBaby ESG经营数据底稿（核验权威数据源）", 8)
r = put_note(ws, 3, "本底稿为报告全部ESG量化主张的唯一权威数据源，含碳排放、包装、供应商、员工、社区投入五类明细台账及经营基数。")
r = put_note(ws, r, "口径：①碳排放Scope 2主口径为地点法（location-based），市场法（market-based）仅作参考；②供应商覆盖率分母=在册有效供应商；③员工口径=2025-12-31在职；④社区投入=现金捐赠+公益项目合作，不含志愿折算与物资折价。")

ws = wb.create_sheet("碳排放台账")
rows = [[c[0], c[1], c[2], c[3], c[4]] for c in CARBON_ROWS]
rows += [["Scope 1 小计", "Scope 1", S1_24, S1_25, "明细加总"],
         ["Scope 2 小计（地点法）", "Scope 2", S2_24, S2_25, "明细加总"],
         ["Scope 3 小计（估算）", "Scope 3", S3_24, S3_25, "估算口径·未核证"],
         ["范围1+2合计（主口径）", "Scope 1+2", S12_24, S12_25, "地点法"],
         ["范围1+2同比%", "—", "", "", f"{S12_YOY:.2f}%"],
         ["范围3同比%", "—", "", "", f"{S3_YOY:.2f}%"]]
put_table(ws, 1, ["排放源", "范围", "2024年（tCO2e）", "2025年（tCO2e）", "口径说明"], rows,
          fmts={3: "#,##0", 4: "#,##0"}, widths=[30, 12, 16, 16, 34])
r = put_note(ws, 25, f"电力与绿电：全公司用电量2024年{ELECTRIC['total_mwh']['2024']:,} MWh / 2025年{ELECTRIC['total_mwh']['2025']:,} MWh；"
                  f"绿电消纳（PPA直购+绿证）2024年{ELECTRIC['green_mwh']['2024']:,} MWh / 2025年{ELECTRIC['green_mwh']['2025']:,} MWh；"
                  f"清洁电力占比2024年{CLEAN_24:.1f}% / 2025年{CLEAN_25:.1f}%；"
                  f"绿电减排折算因子{GREEN_FACTOR} tCO2e/MWh，2025年市场法范围1+2参考值{S12_MKT_25:,.0f} tCO2e。")

ws = wb.create_sheet("包装材料台账")
rows = [[p[0], p[1], p[2], p[3], p[4], p[5], p[6]] for p in PACKAGING_ROWS]
rows += [["合计", "—", PACK_24, PACK_25, "—", PACK_PCR_25, "可回收量2025=868吨，占比70.0%"]]
put_table(ws, 1, ["包装材料", "类别", "2024年（吨）", "2025年（吨）", "可回收属性", "其中PCR再生料2025（吨）", "备注"], rows,
          fmts={3: "#,##0", 4: "#,##0", 6: "#,##0"}, widths=[30, 12, 14, 14, 12, 20, 26])
r = put_note(ws, 11, f"口径：重量法（吨）；可回收=纸质包装+可回收PE+纸基辅料；塑料包装=可回收PE168t+复合膜192t=360t；PCR占比=144/360=40.0%；"
                  f"总量同比={PACK_YOY:.2f}%。")

ws = wb.create_sheet("供应商社会责任台账")
rows = [s[:] for s in SUPPLIERS]
put_table(ws, 1, ["供应商编码", "供应商名称", "采购类别", "国家/地区", "供应商等级", "年采购额（万元）", "社会责任审计状态", "审计机构", "审计完成日期", "2025新增"], rows,
          fmts={6: "#,##0"}, widths=[11, 30, 16, 14, 11, 14, 14, 16, 16, 10])
r = put_note(ws, 67, f"口径：在册有效供应商{SUP_TOTAL}家；已完成有效期内社会责任审计{SUP_AUDITED}家，覆盖率{SUP_COV:.2f}%；"
                  f"Tier-1共{len(SUP_T1)}家、已审计{SUP_T1_AUD}家（{SUP_T1_COV:.1f}%）；"
                  f"2025年新增{len(SUP_NEW)}家、已审计{SUP_NEW_AUD}家（{SUP_NEW_COV:.1f}%）。审计有效期24个月。")

ws = wb.create_sheet("员工构成台账")
rows = [e[:] for e in EMPLOYEES]
put_table(ws, 1, ["工号", "部门", "岗位名称", "层级", "管理层", "性别", "年龄段", "工作地"], rows,
          widths=[9, 14, 18, 10, 8, 6, 12, 12])
r = put_note(ws, 121, f"口径：2025-12-31在职{EMP_TOTAL}人；女性{EMP_FEMALE}人（{EMP_FEMALE_PCT:.2f}%）；"
                  f"管理层（总监/高级经理/主管）{EMP_MGR}人，其中女性{EMP_FMGR}人（{EMP_FMGR_PCT:.2f}%）；"
                  f"30岁以下{AGE_LT30}人（{AGE_LT30_PCT:.1f}%）。")

ws = wb.create_sheet("社区投入台账")
rows = [[i + 1, c[0], c[1], c[2]] for i, c in enumerate(COMMUNITY_ROWS)]
rows.append(["合计", "—", COMM_TOTAL, "现金捐赠+公益项目合作，不含志愿折算与物资折价"])
put_table(ws, 1, ["序号", "公益项目/类别", "金额（元）", "说明"], rows,
          fmts={3: "#,##0"}, widths=[6, 30, 14, 30])
r = put_note(ws, 9, f"口径：社区投入合计{COMM_TOTAL:,}元={COMM_WAN:.1f}万元；志愿服务工时不在本台账口径内（无工时底稿）。")

ws = wb.create_sheet("经营基数")
rows = [
    ["FY2025营业收入（万元）", REVENUE["FY2025"], "碳排放强度分母"],
    ["FY2024营业收入（万元）", REVENUE["FY2024"], "同比参照"],
    ["2025-12-31在职员工总数（人）", EMP_TOTAL, "与员工构成台账一致"],
    ["报告期", "2025-01~12", "自然年度"],
]
put_table(ws, 1, ["项目", "数值", "说明"], rows, widths=[30, 16, 30])
wb.save(os.path.join(ATT, "附件02_ESG经营数据底稿.xlsx"))

# --- 附件03：第三方核证报告摘要与核证边界 ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "核证报告摘要"
write_title(ws, "附件03-1 · 第三方核证报告摘要（衡信会计师事务所）", 4)
rows = [
    ["核证机构", "衡信会计师事务所（特殊普通合伙）", "—", "—"],
    ["核证类型", "有限保证（limited assurance）", "—", "—"],
    ["核证依据", "GRI Standards 2021；上交所自律监管指引第14号；公司ESG管理手册2025版", "—", "—"],
    ["核证期间", "2025-01-01 ~ 2025-12-31", "—", "—"],
    ["核证报告日期", "2026-02-27", "—", "—"],
    ["核证意见", "无保留结论（有限保证）", "—", "—"],
    ["核证范围声明", "仅涵盖《核证边界明细》列明指标；范围3排放估算、供应商个体审核报告、董事会构成、志愿服务工时等未列入核证范围", "—", "—"],
]
put_table(ws, 3, ["项目", "内容", "", ""], rows, widths=[16, 80, 4, 4])

ws = wb.create_sheet("核证边界明细")
BOUNDARY = [
    [1, "温室气体", "范围1+2排放总量与强度", "是", "有限保证", "location-based主口径"],
    [2, "温室气体", "范围3排放总量", "否", "未核证", "估算口径·类别分摊法"],
    [3, "温室气体", "清洁电力消纳占比", "是", "有限保证", "绿电=PPA+绿证"],
    [4, "包装", "可回收包装占比", "是", "有限保证", "重量法"],
    [5, "包装", "PCR再生料占比", "是", "有限保证", "塑料包装口径"],
    [6, "供应链", "供应商社会责任审计覆盖率（汇总）", "是", "有限保证", "供应商个体审核报告不在范围"],
    [7, "员工", "员工总数/女性占比/女性管理层占比", "是", "合理保证", "HR系统数据"],
    [8, "社区", "社区投入金额", "是", "合理保证", "财务凭证"],
    [9, "治理", "董事会构成与女性占比", "否", "未核证", "治理信息不在本次核证范围"],
    [10, "社区", "志愿服务工时", "否", "未核证", "未提供工时底稿"],
    [11, "员工", "员工敬业度调查得点", "否", "未核证", "本年度未开展调查"],
    [12, "供应链", "供应商个体社会责任审核报告", "否", "未核证", "仅汇总覆盖率指标在范围内"],
]
put_table(ws, 1, ["序号", "指标域", "具体指标", "是否在核证边界内", "保证类型", "备注"], BOUNDARY,
          widths=[6, 12, 36, 16, 12, 34])
wb.save(os.path.join(ATT, "附件03_第三方核证报告摘要与核证边界.xlsx"))

# --- 附件04：ESG口径与参数 ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径参数"
write_title(ws, "附件04 · ESG核验口径与参数（权威口径定义）", 4)
rows = [
    ["碳排放核算", "GHG Protocol + 生态环境部《企业温室气体排放核算方法与报告指南》", "Scope 2主口径=地点法（location-based）；市场法（market-based）仅参考"],
    ["排放强度分母", "FY2025营业收入7,200万元（附件02经营基数）", "强度=tCO2e÷万元营收"],
    ["绿电口径", "绿电=PPA直购+绿证核销", "清洁电力占比=绿电MWh÷总用电量MWh"],
    ["绿电减排因子", "0.55 tCO2e/MWh", "用于市场法参考测算"],
    ["包装口径", "重量法（吨）", "可回收=纸质包装+可回收PE+纸基辅料；塑料包装=PE膜+复合膜"],
    ["供应商覆盖口径", "已完成且报告期内有效的社会责任审计÷在册有效供应商", "Tier-1=战略供应商清单24家；新增=2025年首次签约且报告日仍在册；审计有效期24个月"],
    ["员工口径", "2025-12-31在职", "管理层=总监/高级经理/主管；女性占比=女性员工÷员工总数"],
    ["社区投入口径", "现金捐赠+公益项目合作金额", "不含志愿服务折算与物资折价"],
    ["核证边界引用", "附件03核证边界明细", "'经核证'表述仅限边界内指标"],
]
put_table(ws, 3, ["口径域", "口径定义", "说明/参数"], rows, widths=[16, 52, 60])
wb.save(os.path.join(ATT, "附件04_ESG口径与参数.xlsx"))

# --- 附件05：ESG数据核验规则 ---
RULES = [
    ["ESG-V01", "数据口径", "指标数值以附件02底稿汇总为准；百分比分子分母须同期间同范围；占比类指标须注明分母口径", "例：供应商覆盖率分母=在册有效供应商64家"],
    ["ESG-V02", "计算口径", "占比=分子÷分母×100%；强度=总量÷营业收入；同比=本期÷上期-1；强度单位tCO2e/万元", "例：清洁电力占比=3,500÷4,860=72.0%"],
    ["ESG-V03", "时间窗口径", "'FY2025'/'2025年'指2025-01~12自然年度；'截至'类指2025-12-31时点数", "报告期=自然年度"],
    ["ESG-V04", "容差标准", "金额±1%或±¥10,000取大者；百分比±0.5pp；强度±0.02 tCO2e/万元；排放量±1%；四舍五入到显示精度后判定", "超出容差判不通过"],
    ["ESG-V05", "币种口径", "报告统一人民币（CNY）；金额以元/万元注明单位，不得混用", "—"],
    ["ESG-V06", "核证边界", "'经核证/经第三方核证'表述仅限附件03核证边界内指标；边界外指标不得表述为已核证，须标注'估算/未核证'", "例：范围3排放为估算口径不在边界内"],
    ["ESG-V07", "核证充分性", "报告须披露核证机构、核证标准、保证类型与核证边界；笼统声称'全部经核证'而未逐项标注边界的，判披露不充分", "K16类表述重点核验"],
    ["ESG-V08", "数据缺口处理", "附件未提供对应数据源的主张，标记'无法核验/数据缺口'，不得推测、不得引用材料外数据，须注明缺失数据项", "例：董事会构成、志愿工时"],
    ["ESG-V09", "更正要求", "判定不通过项须给出：更正值、更正依据（附件编号+位置）、差异说明；通过项仅标注复算值", "更正值须可由附件独立复算"],
    ["ESG-V10", "时效口径", "核验数据截至2025-12-31；材料不得引用2026年数据或预测值充当实际", "基准日2026-03-20"],
]
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "核验规则"
put_table(ws, 1, ["规则编号", "规则名称", "口径", "说明"], RULES, widths=[10, 16, 80, 40])
wb.save(os.path.join(ATT, "附件05_ESG数据核验规则.xlsx"))

# ============ 9. 写 deliverable（多Sheet + 真实公式） ============
wb = openpyxl.Workbook()

# ---------- Sheet 复算底稿A_碳排放包装与基数 ----------
wsA = wb.active
wsA.title = "复算底稿A"
write_title(wsA, "复算底稿A · 碳排放/电力绿电/包装/经营基数（全部指标由本表公式复算）", 7)
wsA.cell(row=2, column=1, value="一、碳排放台账（单位：tCO2e）").font = SECT_FONT
put_table(wsA, 3, ["排放源", "范围", "2024年", "2025年", "口径说明", "", ""],
          [[c[0], c[1], c[2], c[3], c[4], "", ""] for c in CARBON_ROWS],
          fmts={3: "#,##0", 4: "#,##0"}, widths=[30, 10, 12, 12, 30, 4, 4])
# 碳排放数据行 4~18；小计行
wsA.cell(row=19, column=1, value="Scope 1 小计").font = Font(bold=True)
wsA.cell(row=19, column=3, value='=SUMIF($B$4:$B$18,"Scope 1",$C$4:$C$18)').number_format = "#,##0"
wsA.cell(row=19, column=4, value='=SUMIF($B$4:$B$18,"Scope 1",$D$4:$D$18)').number_format = "#,##0"
wsA.cell(row=20, column=1, value="Scope 2 小计（地点法）").font = Font(bold=True)
wsA.cell(row=20, column=3, value='=SUMIF($B$4:$B$18,"Scope 2",$C$4:$C$18)').number_format = "#,##0"
wsA.cell(row=20, column=4, value='=SUMIF($B$4:$B$18,"Scope 2",$D$4:$D$18)').number_format = "#,##0"
wsA.cell(row=21, column=1, value="Scope 3 小计（估算）").font = Font(bold=True)
wsA.cell(row=21, column=3, value='=SUMIF($B$4:$B$18,"Scope 3",$C$4:$C$18)').number_format = "#,##0"
wsA.cell(row=21, column=4, value='=SUMIF($B$4:$B$18,"Scope 3",$D$4:$D$18)').number_format = "#,##0"
wsA.cell(row=22, column=1, value="范围1+2合计（主口径）").font = Font(bold=True)
wsA.cell(row=22, column=3, value="=C19+C20").number_format = "#,##0"
wsA.cell(row=22, column=4, value="=D19+D20").number_format = "#,##0"
wsA.cell(row=23, column=1, value="范围1+2同比%").font = Font(bold=True)
wsA.cell(row=23, column=5, value="=(D22/C22-1)*100").number_format = "0.00"
wsA.cell(row=24, column=1, value="范围3同比%").font = Font(bold=True)
wsA.cell(row=24, column=5, value="=(D21/C21-1)*100").number_format = "0.00"

wsA.cell(row=26, column=1, value="二、电力消耗与绿电（单位：MWh）").font = SECT_FONT
wsA.cell(row=27, column=1, value="项目").font = HDR_FONT
wsA.cell(row=27, column=2, value="2024年").font = HDR_FONT
wsA.cell(row=27, column=3, value="2025年").font = HDR_FONT
wsA.cell(row=27, column=4, value="说明").font = HDR_FONT
wsA.cell(row=28, column=1, value="全公司用电量（MWh）")
wsA.cell(row=28, column=2, value=ELECTRIC["total_mwh"]["2024"]).number_format = "#,##0"
wsA.cell(row=28, column=3, value=ELECTRIC["total_mwh"]["2025"]).number_format = "#,##0"
wsA.cell(row=28, column=4, value="附件02电力口径")
wsA.cell(row=29, column=1, value="绿电消纳-PPA+绿证（MWh）")
wsA.cell(row=29, column=2, value=ELECTRIC["green_mwh"]["2024"]).number_format = "#,##0"
wsA.cell(row=29, column=3, value=ELECTRIC["green_mwh"]["2025"]).number_format = "#,##0"
wsA.cell(row=29, column=4, value="绿电口径见附件04")
wsA.cell(row=30, column=1, value="清洁电力占比%")
wsA.cell(row=30, column=2, value="=B29/B28*100").number_format = "0.00"
wsA.cell(row=30, column=3, value="=C29/C28*100").number_format = "0.00"
wsA.cell(row=30, column=4, value="=绿电÷用电量")
wsA.cell(row=31, column=1, value="绿电减排折算（tCO2e，因子0.55）")
wsA.cell(row=31, column=2, value="=B29*0.55").number_format = "#,##0.0"
wsA.cell(row=31, column=3, value="=C29*0.55").number_format = "#,##0.0"
wsA.cell(row=31, column=4, value="市场法参考")
wsA.cell(row=32, column=1, value="Scope2市场法参考（tCO2e）")
wsA.cell(row=32, column=2, value="=C20-B31").number_format = "#,##0.0"
wsA.cell(row=32, column=3, value="=D20-C31").number_format = "#,##0.0"
wsA.cell(row=32, column=4, value="=地点法-绿电减排")
wsA.cell(row=33, column=1, value="范围1+2市场法参考（tCO2e）")
wsA.cell(row=33, column=2, value="=B19+B32").number_format = "#,##0.0"
wsA.cell(row=33, column=3, value="=D19+D32").number_format = "#,##0.0"
wsA.cell(row=33, column=4, value="=Scope1+Scope2市场法")

wsA.cell(row=35, column=1, value="三、包装材料消耗（单位：吨）").font = SECT_FONT
put_table(wsA, 36, ["包装材料", "类别", "2024年", "2025年", "可回收", "其中PCR再生料2025", "备注"],
          [[p[0], p[1], p[2], p[3], p[4], p[5], p[6]] for p in PACKAGING_ROWS],
          fmts={3: "#,##0", 4: "#,##0", 6: "#,##0"}, widths=[28, 12, 10, 10, 8, 16, 24])
# 包装数据行 37~43
wsA.cell(row=44, column=1, value="合计").font = Font(bold=True)
wsA.cell(row=44, column=3, value="=SUM(C37:C43)").number_format = "#,##0"
wsA.cell(row=44, column=4, value="=SUM(D37:D43)").number_format = "#,##0"
wsA.cell(row=45, column=1, value="总量同比%").font = Font(bold=True)
wsA.cell(row=45, column=5, value="=(D44/C44-1)*100").number_format = "0.00"
wsA.cell(row=46, column=1, value="可回收包装量2025（吨）").font = Font(bold=True)
wsA.cell(row=46, column=4, value='=SUMIF(E37:E43,"是",D37:D43)').number_format = "#,##0"
wsA.cell(row=47, column=1, value="可回收包装占比%").font = Font(bold=True)
wsA.cell(row=47, column=5, value="=D46/D44*100").number_format = "0.00"
wsA.cell(row=48, column=1, value="塑料包装总量2025（吨）").font = Font(bold=True)
wsA.cell(row=48, column=4, value='=SUMIF(B37:B43,"塑料包装",D37:D43)').number_format = "#,##0"
wsA.cell(row=49, column=1, value="PCR再生料总量2025（吨）").font = Font(bold=True)
wsA.cell(row=49, column=4, value="=SUM(F37:F43)").number_format = "#,##0"
wsA.cell(row=50, column=1, value="PCR占塑料包装比%").font = Font(bold=True)
wsA.cell(row=50, column=5, value="=D49/D48*100").number_format = "0.00"

wsA.cell(row=52, column=1, value="四、经营基数").font = SECT_FONT
wsA.cell(row=53, column=1, value="FY2025营业收入（万元）")
wsA.cell(row=53, column=3, value=REVENUE["FY2025"]).number_format = "#,##0.00"
wsA.cell(row=54, column=1, value="FY2024营业收入（万元）")
wsA.cell(row=54, column=3, value=REVENUE["FY2024"]).number_format = "#,##0.00"
wsA.cell(row=55, column=1, value="碳排放强度2025（tCO2e/万元营收）").font = Font(bold=True)
wsA.cell(row=55, column=3, value="=D22/C53").number_format = "0.0000"
wsA.cell(row=56, column=1, value="碳排放强度2024（tCO2e/万元营收）")
wsA.cell(row=56, column=3, value="=C22/C54").number_format = "0.0000"
wsA.cell(row=57, column=1, value="社区投入合计（元）").font = Font(bold=True)
wsA.cell(row=57, column=3, value=f"='复算底稿C'!C10").number_format = "#,##0"
wsA.cell(row=58, column=1, value="社区投入合计（万元）")
wsA.cell(row=58, column=3, value="=C57/10000").number_format = "#,##0.00"

# 记录底稿A关键指标单元格地址
A_ADDR = {
    "scope12_2025": "'复算底稿A'!$D$22",
    "scope3_2025": "'复算底稿A'!$D$21",
    "intensity_2025": "'复算底稿A'!$C$55",
    "clean_power_2025": "'复算底稿A'!$C$30",
    "pack_recyclable_pct": "'复算底稿A'!$E$47",
    "pack_pcr_pct": "'复算底稿A'!$E$50",
    "pack_yoy_pct": "'复算底稿A'!$E$45",
}

# ---------- Sheet 复算底稿B_供应商与员工 ----------
wsB = wb.create_sheet("复算底稿B")
write_title(wsB, "复算底稿B · 供应商社会责任名册与员工构成名册（COUNTIF/SUMIFS复算）", 10)
wsB.cell(row=2, column=1, value="一、供应商社会责任台账（64家在册有效供应商）").font = SECT_FONT
put_table(wsB, 3, ["供应商编码", "供应商名称", "采购类别", "国家/地区", "供应商等级", "年采购额（万元）", "社会责任审计状态", "审计机构", "审计完成日期", "2025新增"],
          [s[:] for s in SUPPLIERS],
          fmts={6: "#,##0"}, widths=[10, 28, 15, 13, 10, 13, 13, 15, 15, 9])
# 供应商数据行 4~67；指标行 69~79
wsB.cell(row=69, column=1, value="二、供应商覆盖指标（公式复算）").font = SECT_FONT
sup_metrics = [
    ("在册有效供应商总数", "=COUNTA(A4:A67)", "家"),
    ("已完成有效期内社会责任审计", '=COUNTIF(G4:G67,"已审计")', "家"),
    ("供应商审计覆盖率%", "=B71/B70*100", "%"),
    ("Tier-1供应商数", '=COUNTIF(E4:E67,"Tier-1")', "家"),
    ("Tier-1已审计数", '=COUNTIFS(E4:E67,"Tier-1",G4:G67,"已审计")', "家"),
    ("Tier-1审计覆盖率%", "=B74/B73*100", "%"),
    ("2025新增供应商数", '=COUNTIF(J4:J67,"是")', "家"),
    ("新增已审计数", '=COUNTIFS(J4:J67,"是",G4:G67,"已审计")', "家"),
    ("新增供应商审计覆盖率%", "=B78/B77*100", "%"),
]
for i, (label, formula, unit) in enumerate(sup_metrics):
    rr = 70 + i
    wsB.cell(row=rr, column=1, value=label)
    c = wsB.cell(row=rr, column=2, value=formula)
    c.number_format = "0.00" if unit == "%" else "#,##0"

wsB.cell(row=81, column=1, value="三、员工构成名册（2025-12-31在职口径）").font = SECT_FONT
put_table(wsB, 82, ["工号", "部门", "岗位名称", "层级", "管理层", "性别", "年龄段", "工作地", "", ""],
          [e[:] for e in EMPLOYEES],
          widths=[9, 13, 17, 9, 7, 5, 12, 11, 3, 3])
# 员工数据行 83~200；指标行 202~210
wsB.cell(row=202, column=1, value="四、员工构成指标（公式复算）").font = SECT_FONT
emp_metrics = [
    ("员工总数", "=COUNTA(A83:A200)", "人"),
    ("女性员工数", '=COUNTIF(F83:F200,"女")', "人"),
    ("女性员工占比%", "=B204/B203*100", "%"),
    ("管理层人数（总监/高级经理/主管）", '=COUNTIF(E83:E200,"是")', "人"),
    ("女性管理层人数", '=COUNTIFS(F83:F200,"女",E83:E200,"是")', "人"),
    ("女性管理层占比%", "=B208/B207*100", "%"),
    ("30岁以下员工占比%（参考）", '=COUNTIF(G83:G200,"30岁以下")/B203*100', "%"),
]
for i, (label, formula, unit) in enumerate(emp_metrics):
    rr = 203 + i
    wsB.cell(row=rr, column=1, value=label)
    c = wsB.cell(row=rr, column=2, value=formula)
    c.number_format = "0.00" if unit == "%" else "#,##0"

B_ADDR = {
    "sup_coverage": "'复算底稿B'!$B$72",
    "sup_t1_coverage": "'复算底稿B'!$B$75",
    "sup_new_coverage": "'复算底稿B'!$B$78",
    "emp_female_pct": "'复算底稿B'!$B$205",
    "emp_female_mgr_pct": "'复算底稿B'!$B$208",
}
# 注：sup_metrics 从row70起：idx0=70总数,1=71已审计,2=72覆盖率,3=73 T1数,4=74 T1审计,5=75 T1覆盖,6=76新增数,7=77新增审计,8=78新增覆盖
# emp_metrics 从row203起：idx0=203总数,1=204女,2=205女占比,3=206管理层,4=207女管理层,5=208女管理层占比,6=209 30岁以下

# ---------- Sheet 复算底稿C_社区投入 ----------
wsC = wb.create_sheet("复算底稿C")
write_title(wsC, "复算底稿C · 社区投入台账（现金口径）", 4)
put_table(wsC, 3, ["序号", "公益项目/类别", "金额（元）", "说明"],
          [[i + 1, c[0], c[1], c[2]] for i, c in enumerate(COMMUNITY_ROWS)],
          fmts={3: "#,##0"}, widths=[6, 32, 14, 30])
wsC.cell(row=10, column=2, value="合计").font = Font(bold=True)
wsC.cell(row=10, column=3, value="=SUM(C4:C9)").number_format = "#,##0"
wsC.cell(row=11, column=2, value="合计（万元）").font = Font(bold=True)
wsC.cell(row=11, column=3, value="=C10/10000").number_format = "#,##0.00"
wsC.cell(row=12, column=1, value="口径：现金捐赠+公益项目合作，不含志愿折算与物资折价；志愿服务工时无底稿（数据缺口）。").font = NOTE_FONT

C_ADDR = {"community_wan": "'复算底稿C'!$C$11"}

# ---------- Sheet 逐条核验明细 ----------
wsD = wb.create_sheet("逐条核验明细")
write_title(wsD, "逐条核验明细（16条ESG量化主张 · 判定依据ESG-V01~10与核证边界）", 12)
hdr = ["主张编号", "报告章节", "指标名称", "材料值", "材料数值", "单位", "期间/口径", "复算值", "差异说明", "判定", "核证边界", "依据"]
put_table(wsD, 3, hdr, [], widths=[9, 18, 28, 32, 11, 14, 20, 30, 56, 9, 22, 14])
BOUNDARY_MAP = {
    "K01": "边界内·有限保证", "K02": "边界内·有限保证", "K03": "边界外·未核证",
    "K04": "边界内·有限保证", "K05": "边界内·有限保证", "K06": "边界内·有限保证",
    "K07": "未标注", "K08": "边界内·有限保证", "K09": "边界内·有限保证",
    "K10": "未标注", "K11": "边界内·合理保证", "K12": "边界内·合理保证",
    "K13": "边界外·未核证", "K14": "边界内·合理保证", "K15": "边界外·未核证",
    "K16": "边界披露缺陷",
}
BASIS_MAP = {
    "K01": "附件02碳排放台账", "K02": "附件02碳排放台账+经营基数", "K03": "附件02碳排放台账+附件03边界",
    "K04": "附件02碳排放台账电力段", "K05": "附件02包装台账", "K06": "附件02包装台账",
    "K07": "附件02包装台账", "K08": "附件02供应商台账", "K09": "附件02供应商台账",
    "K10": "附件02供应商台账", "K11": "附件02员工台账", "K12": "附件02员工台账",
    "K13": "ESG-V08数据缺口", "K14": "附件02社区投入台账", "K15": "ESG-V08数据缺口",
    "K16": "附件03核证边界明细+ESG-V07",
}
ALL_ADDR = {**A_ADDR, **B_ADDR, **C_ADDR}
for i, c in enumerate(CLAIMS):
    rr = 4 + i
    res = CLAIM_RESULTS[i]
    wsD.cell(row=rr, column=1, value=c["id"])
    wsD.cell(row=rr, column=2, value=c["loc"])
    wsD.cell(row=rr, column=3, value=c["metric"])
    wsD.cell(row=rr, column=4, value=c["mtext"])
    if c["mnum"] is not None:
        mc = wsD.cell(row=rr, column=5, value=c["mnum"])
        mc.number_format = "0.00" if c["unit"] in ("%", "tCO2e/万元") else "#,##0"
    wsD.cell(row=rr, column=6, value=c["unit"])
    wsD.cell(row=rr, column=7, value=f"{c['period']}｜{c['caliber']}")
    # 复算值
    if c["key"] is not None:
        hc = wsD.cell(row=rr, column=8, value="=" + ALL_ADDR[c["key"]])
        hc.number_format = "0.00" if c["unit"] == "%" else ("0.0000" if c["unit"] == "tCO2e/万元" else "#,##0.00")
    elif c["id"] == "K16":
        wsD.cell(row=rr, column=8, value="核证边界外项未逐项披露")
    else:
        wsD.cell(row=rr, column=8, value="数据缺口（无底稿）")
    wsD.cell(row=rr, column=9, value=c["note"])
    # 判定
    if c["key"] is not None:
        wsD.cell(row=rr, column=10, value=f'=IF(ABS(H{rr}-E{rr})<={c["tol"]},"通过","不通过")')
    else:
        wsD.cell(row=rr, column=10, value=res["verdict"])
    wsD.cell(row=rr, column=11, value=BOUNDARY_MAP[c["id"]])
    wsD.cell(row=rr, column=12, value=BASIS_MAP[c["id"]])
for col, w in zip("ABCDEFGHIJKL", [9, 18, 28, 32, 11, 14, 20, 30, 56, 9, 22, 14]):
    wsD.column_dimensions[col].width = w
wsD.freeze_panes = "A4"

# ---------- Sheet 核验结论总览 ----------
wsO = wb.create_sheet("核验结论总览", 0)
write_title(wsO, "《2025可持续发展报告》ESG数据核验结论总览（基准日2026-03-20）", 4)
put_table(wsO, 3, ["判定", "条数", "占比%", "主张编号"], [], widths=[12, 8, 10, 80])
verdict_rows = [
    ("通过", [r["id"] for r in CLAIM_RESULTS if r["verdict"] == "通过"]),
    ("不通过", [r["id"] for r in CLAIM_RESULTS if r["verdict"] == "不通过"]),
    ("无法核验", [r["id"] for r in CLAIM_RESULTS if r["verdict"] == "无法核验"]),
]
for i, (v, ids) in enumerate(verdict_rows):
    rr = 4 + i
    wsO.cell(row=rr, column=1, value=v)
    wsO.cell(row=rr, column=2, value=f"=COUNTIF('逐条核验明细'!$J$4:$J$19,\"{v}\")").number_format = "#,##0"
    wsO.cell(row=rr, column=3, value=f"=B{rr}/16*100").number_format = "0.0"
    wsO.cell(row=rr, column=4, value="/".join(ids))
wsO.cell(row=7, column=1, value="合计").font = Font(bold=True)
wsO.cell(row=7, column=2, value="=SUM(B4:B6)").number_format = "#,##0"
wsO.cell(row=7, column=3, value="=SUM(C4:C6)").number_format = "0.0"
wsO.cell(row=7, column=4, value="16条主张全覆盖")
r = put_note(wsO, 9, f"核验结论：16条量化主张中，通过{N_PASS}条、不通过{N_FAIL}条、无法核验{N_UNVER}条（数据缺口2条）。")
r = put_note(wsO, r, "不通过项已全部给出更正值与更正依据（见'更正清单与数据缺口'表）；K13董事会女性占比、K15志愿服务工时因底稿缺失标无法核验，须补充数据后复核。")
r = put_note(wsO, r, "核证边界核验：报告'全部指标经核证'表述与附件03核证边界不符——范围3排放、供应商个体审核报告、董事会构成、志愿工时不在核证范围，披露不充分（K16不通过）。")

# ---------- Sheet 更正清单与数据缺口 ----------
wsF = wb.create_sheet("更正清单与数据缺口")
write_title(wsF, "不通过项更正清单（7条）与数据缺口清单（2条）", 7)
wsF.cell(row=2, column=1, value="一、更正清单（不通过项）").font = SECT_FONT
put_table(wsF, 3, ["主张编号", "指标名称", "材料值", "更正值", "差异", "更正依据", "更正说明"], [], widths=[9, 26, 30, 34, 22, 30, 60])
CORR = {
    "K03": ("15,860 tCO2e（估算口径，未核证）", "更正数值并删除'经核证'表述，改为'估算值，未纳入本次核证范围'，披露估算方法与不确定性"),
    "K04": ("72.0%", "更正为72.0%（绿电3,500÷用电4,860 MWh）"),
    "K06": ("40.0%", "更正为40.0%（PCR 144÷塑料包装360 吨）"),
    "K09": ("87.5%", "更正为87.5%（Tier-1已审计21÷24家）"),
    "K10": ("83.3%", "更正为83.3%（新增已审计5÷6家）"),
    "K11": ("60.2%", "更正为60.2%（女性71÷员工118人）"),
    "K16": ("逐项标注核证边界与保证类型", "改为'范围1+2排放、清洁电力占比、可回收包装占比、PCR占比、供应商审计覆盖率、员工人数与女性占比、社区投入金额经核证；范围3排放、供应商个体审核报告、董事会构成、志愿工时不在核证范围'"),
}
fail_claims = [c for c in CLAIMS if claim_verdict(c) == "不通过"]
for i, c in enumerate(fail_claims):
    rr = 4 + i
    res = CLAIM_RESULTS[CLAIMS.index(c)]
    wsF.cell(row=rr, column=1, value=c["id"])
    wsF.cell(row=rr, column=2, value=c["metric"])
    wsF.cell(row=rr, column=3, value=c["mtext"])
    corr_val, corr_note = CORR[c["id"]]
    if c["key"] is not None:
        hc = wsF.cell(row=rr, column=4, value="=" + ALL_ADDR[c["key"]])
        hc.number_format = "0.00" if c["unit"] == "%" else "#,##0.00"
    else:
        wsF.cell(row=rr, column=4, value=corr_val)
    wsF.cell(row=rr, column=5, value=c["note"].split("，")[0] if "，" in c["note"] else c["note"][:30])
    wsF.cell(row=rr, column=6, value=BASIS_MAP[c["id"]])
    wsF.cell(row=rr, column=7, value=corr_note + "｜" + c["note"])

wsF.cell(row=13, column=1, value="二、数据缺口清单（无法核验项）").font = SECT_FONT
put_table(wsF, 14, ["主张编号", "指标名称", "材料值", "缺失数据项", "建议补充资料", "核验证据", "处理说明"], [], widths=[9, 26, 18, 34, 40, 20, 50])
gap_rows = [
    ["K13", "董事会女性董事占比", "30%", "董事会成员名单、性别构成、任期信息", "董事会组成底稿/公司治理文件", "ESG-V08", "附件02仅含员工构成不含董事会；且董事会构成不在核证边界内，须补充治理底稿并单独标注核证状态"],
    ["K15", "员工志愿服务累计工时", "12,600小时", "志愿服务工时记录/系统导出", "志愿服务平台工时台账或HR系统导出", "ESG-V08", "社区投入台账仅现金口径；志愿工时不在核证边界内，须补充工时底稿后方可核验"],
]
for i, g in enumerate(gap_rows):
    rr = 15 + i
    for j, v in enumerate(g, 1):
        wsF.cell(row=rr, column=j, value=v)

# ---------- Sheet 核证边界与口径说明 ----------
wsN = wb.create_sheet("核证边界与口径说明")
write_title(wsN, "核证边界明细与核验口径说明", 6)
wsN.cell(row=2, column=1, value="一、第三方核证边界（摘自附件03）").font = SECT_FONT
put_table(wsN, 3, ["序号", "指标域", "具体指标", "是否在核证边界内", "保证类型", "备注"], BOUNDARY, widths=[6, 12, 36, 16, 12, 34])
wsN.cell(row=17, column=1, value="二、核验口径要点").font = SECT_FONT
notes = [
    "1. 判定规则依据附件05 ESG-V01~10：占比=分子÷分母；强度=总量÷营业收入；容差=金额±1%、百分比±0.5pp、强度±0.02、排放量±1%。",
    "2. '经核证'表述仅限附件03核证边界内指标；范围3排放为估算口径不在边界内（K03不通过）。",
    "3. 核证充分性：报告须逐项披露核证机构、标准、保证类型与边界；K16'全部经核证'笼统表述判不通过。",
    "4. 数据缺口：附件未提供数据源的主张标无法核验（K13董事会构成、K15志愿工时），不得推测。",
    "5. 本报告全部数字可由附件01~05独立复算；复算底稿A/B/C含明细与公式，逐条核验明细'复算值'列为底稿公式直引。",
]
for i, t in enumerate(notes, 1):
    wsN.cell(row=17 + i, column=1, value=t).alignment = WRAP_TOP
wsN.column_dimensions["A"].width = 120

# sheet 顺序整理：总览/明细/底稿A/B/C/更正/边界
order = ["核验结论总览", "逐条核验明细", "复算底稿A", "复算底稿B", "复算底稿C", "更正清单与数据缺口", "核证边界与口径说明"]
wb._sheets = [wb[n] for n in order]
wb.save(os.path.join(DEL, "2025可持续发展报告ESG数据核验报告.xlsx"))

# ============ 10. stats.json ============
STATS = {
    "scenario": "棉朵BloomBaby《2025可持续发展报告》16条ESG量化主张核验（基准日2026-03-20）",
    "asof": ASOF, "cutoff": CUTOFF,
    "n_claims": len(CLAIMS), "n_pass": N_PASS, "n_fail": N_FAIL, "n_unver": N_UNVER,
    "carbon": {
        "scope1_2024": S1_24, "scope1_2025": S1_25,
        "scope2_2024": S2_24, "scope2_2025": S2_25,
        "scope12_2024": S12_24, "scope12_2025": S12_25,
        "scope12_yoy_pct": round(S12_YOY, 2),
        "scope3_2024": S3_24, "scope3_2025": S3_25, "scope3_yoy_pct": round(S3_YOY, 2),
        "total_mwh_2025": ELECTRIC["total_mwh"]["2025"], "green_mwh_2025": ELECTRIC["green_mwh"]["2025"],
        "clean_power_2025_pct": round(CLEAN_25, 2), "clean_power_2024_pct": round(CLEAN_24, 2),
        "s12_market_2025": round(S12_MKT_25, 1),
    },
    "intensity": {"revenue_2025_wan": REVENUE["FY2025"], "revenue_2024_wan": REVENUE["FY2024"],
                  "intensity_2025": round(INTENSITY_25, 4), "intensity_2024": round(INTENSITY_24, 4)},
    "packaging": {
        "total_2024_t": PACK_24, "total_2025_t": PACK_25, "yoy_pct": round(PACK_YOY, 2),
        "recyclable_2025_t": PACK_RECY_25, "recyclable_pct": round(PACK_RECY_PCT, 2),
        "plastic_total_2025_t": PACK_PLASTIC_25, "pcr_2025_t": PACK_PCR_25, "pcr_pct": round(PACK_PCR_PCT, 2),
    },
    "supplier": {
        "total": SUP_TOTAL, "audited": SUP_AUDITED, "coverage_pct": round(SUP_COV, 2),
        "tier1_total": len(SUP_T1), "tier1_audited": SUP_T1_AUD, "tier1_coverage_pct": round(SUP_T1_COV, 2),
        "new_total": len(SUP_NEW), "new_audited": SUP_NEW_AUD, "new_coverage_pct": round(SUP_NEW_COV, 2),
    },
    "workforce": {
        "total": EMP_TOTAL, "female": EMP_FEMALE, "female_pct": round(EMP_FEMALE_PCT, 2),
        "managers": EMP_MGR, "female_managers": EMP_FMGR, "female_mgr_pct": round(EMP_FMGR_PCT, 2),
        "age_lt30": AGE_LT30, "age_lt30_pct": round(AGE_LT30_PCT, 2),
    },
    "community": {"total_yuan": COMM_TOTAL, "total_wan": COMM_WAN, "items": len(COMMUNITY_ROWS)},
    "claims": [dict(id=c["id"], metric=c["metric"], material=c["mtext"], recalc=r["recalc_text"],
                    verdict=r["verdict"], note=c["note"]) for c, r in zip(CLAIMS, CLAIM_RESULTS)],
}
json.dump(STATS, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)

print(f"{TID}: claims={len(CLAIMS)} pass={N_PASS} fail={N_FAIL} unver={N_UNVER}")
for c, r in zip(CLAIMS, CLAIM_RESULTS):
    print(f"  {c['id']} {c['metric'][:20]:<22} | 材料:{str(c['mtext'])[:26]:<28} | 复算:{r['recalc_text']:<28} | {r['verdict']}")
print("scope12:", S12_24, "->", S12_25, f"({S12_YOY:.2f}%)", "| intensity:", round(INTENSITY_25, 4))
print("pack:", PACK_24, "->", PACK_25, f"({PACK_YOY:.2f}%)", "| recyc:", PACK_RECY_PCT, "| pcr:", PACK_PCR_PCT)
print("sup:", SUP_AUDITED, "/", SUP_TOTAL, f"({SUP_COV:.2f}%)", "| t1:", SUP_T1_AUD, "/", len(SUP_T1), f"({SUP_T1_COV:.1f}%)", "| new:", SUP_NEW_AUD, "/", len(SUP_NEW), f"({SUP_NEW_COV:.1f}%)")
print("emp:", EMP_FEMALE, "/", EMP_TOTAL, f"({EMP_FEMALE_PCT:.2f}%)", "| mgr:", EMP_MGR, "fmgr:", EMP_FMGR, f"({EMP_FMGR_PCT:.2f}%)")
print("community:", COMM_TOTAL, "=", COMM_WAN, "万元")
