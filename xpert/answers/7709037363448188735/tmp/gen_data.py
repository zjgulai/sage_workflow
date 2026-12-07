#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037363448188735 采购谈判与合同工作流 > 提交采购合同审批（P1，meta_hit=true）
场景：棉朵BloomBaby 2026 Q2 全渠道备货批次 12 份待批采购合同材料完整性核验、
      分级审批路由判定（经理/总监/VP/CEO 金额与底线触发）与整改清单。
币种口径：CNY 统一折算（CNY=1.00，USD/CNY=7.10，EUR/CNY=7.80）。
产出：attachments/ 5份xlsx + deliverables/ 1份含真实Excel公式的多Sheet工作簿 + tmp/stats.json
"""
import json
import os
import sys
from collections import Counter, defaultdict
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from xlsx_common import autowidth, pct, style_header, wrap_all, write_title

TID = "7709037363448188735"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF = "2026-03-16"
FX_RATES = {"CNY": Decimal("1.00"), "USD": Decimal("7.10"), "EUR": Decimal("7.80")}

THIN_SIDE = Side(border_style="thin", color="D9D9D9")
BORDER_ALL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
NOTE_FONT = Font(italic=True, size=10, color="444444")
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
TOT_FILL = PatternFill("solid", fgColor="F2F4F8")
TOT_FONT = Font(bold=True)


def d2(val):
    return Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def f2(val):
    return float(d2(val))


def sum2(vals):
    return float(sum((Decimal(str(x)) for x in vals), Decimal("0.00")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def put_note(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = Alignment(wrap_text=True, vertical="center")


def put_table(ws, start_row, headers, rows, widths=None, fmts=None, total_last=False):
    ncol = len(headers)
    for col_i, h in enumerate(headers, 1):
        ws.cell(row=start_row, column=col_i, value=h)
    style_header(ws, start_row, ncol)
    for r_idx, row_vals in enumerate(rows):
        rr = start_row + 1 + r_idx
        is_tot = total_last and (r_idx == len(rows) - 1)
        for c_idx, v in enumerate(row_vals, 1):
            cell = ws.cell(row=rr, column=c_idx, value=v)
            cell.border = BORDER_ALL
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            if is_tot:
                cell.fill = TOT_FILL
                cell.font = TOT_FONT
            if fmts and c_idx in fmts:
                cell.number_format = fmts[c_idx]
    if widths:
        autowidth(ws, widths)
    return start_row + len(rows)


def save_wb(wb, path):
    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True
    wb.save(path)


# ============ 1. 权威基础数据定义（附件01~05源头） ============

# 1.1 五大品类2026Q2备货预算池（附件02 Sheet3）
BUDGET_POOLS = [
    ("POOL-01", "出行耐用品备货池", 6500000.00, 2000000.00, "陈雅雯(供应链财务BP)"),
    ("POOL-02", "消耗品纸尿裤湿巾备货池", 3800000.00, 950000.00, "陈雅雯(供应链财务BP)"),
    ("POOL-03", "喂养电器与水具备货池", 2200000.00, 680000.00, "周致远(跨境财务BP)"),
    ("POOL-04", "家居睡袋与敏肌洗护备货池", 2800000.00, 620000.00, "林思琪(国内财务BP)"),
    ("POOL-05", "健康监测与益智玩具备货池", 1500000.00, 380000.00, "周致远(跨境财务BP)"),
]
POOL_MAP = {
    p[0]: {
        "pool_id": p[0], "pool_name": p[1],
        "q2_budget_cny": p[2], "used_before_cny": p[3],
        "avail_before_cny": f2(Decimal(str(p[2])) - Decimal(str(p[3]))),
        "owner": p[4],
    }
    for p in BUDGET_POOLS
}

# 1.2 12家供应商准入与资质档案（附件02 Sheet2）
SUPPLIERS = [
    ("SUP-01", "昆山守护星安全装备有限公司", "江苏昆山", "存量核心", "A级优质", "2027-06-30", "3C/ECE R129齐全", "98.2%", "0.4%", "月结30天"),
    ("SUP-02", "泉州柔棉卫生用品股份有限公司", "福建泉州", "存量核心", "A级优质", "2027-09-30", "ISO9001/医护级卫生许可", "97.5%", "0.5%", "月结30天"),
    ("SUP-03", "杭州洁柔无纺科技有限公司", "浙江杭州", "存量常规", "B级常规", "2026-12-31", "卫生安全评价备案", "95.0%", "0.8%", "月结30天"),
    ("SUP-04", "顺德小熊星电器ODM制造厂", "广东佛山", "存量核心", "A级优质", "2027-04-30", "3C/食品接触GB4806", "96.8%", "0.6%", "月结30天"),
    ("SUP-05", "南通棉语生态家纺有限公司", "江苏南通", "存量核心", "A级优质", "2027-03-31", "GB31701 A类/GOTS有机棉", "97.1%", "0.5%", "月结30天"),
    ("SUP-06", "上海珂肤生物科技有限公司", "上海奉贤", "存量常规", "B级常规", "2026-11-30", "化妆品生产许可/二类备案", "94.3%", "0.9%", "月结30天"),
    ("SUP-07", "汕头澄海童趣益智玩具厂", "广东汕头", "存量常规", "B级常规", "2026-10-31", "年度3C/GB6675库内备案", "95.6%", "0.7%", "月结30天"),
    ("SUP-08", "宁波贝乐儿童用品制造有限公司", "浙江宁波", "存量核心", "A级优质", "2027-08-31", "CPC/ASTM F833/EN1888", "97.9%", "0.4%", "月结30天"),
    ("SUP-09", "厦门海丝优品出口供应链有限公司", "福建厦门", "存量常规", "B级常规", "2027-01-31", "CPC/CPSIA/FDA无敏测试", "94.8%", "0.9%", "货到见票30天"),
    ("SUP-10", "东莞矽康新材料科技有限公司", "广东东莞", "新引进待审", "高风险/待准入", "待验厂核发(暂缺)", "待审(缺FDA/CPC完整档)", "无历史(新客)", "无历史", "无历史基准"),
    ("SUP-11", "深圳欧标智能康护科技有限公司", "广东深圳", "存量常规", "B级常规", "2027-05-31", "CE/MDR/EN1930/RoHS", "95.4%", "0.7%", "月结30天"),
    ("SUP-12", "苏州舒眠婴童家居制造有限公司", "江苏苏州", "存量常规", "A级优质", "2027-07-31", "CE/EN16890/OEKO-TEX(待复检)", "96.5%", "0.6%", "月结30天"),
]
SUP_MAP = {s[0]: {
    "sup_id": s[0], "sup_name": s[1], "region": s[2], "coop_type": s[3],
    "risk_grade": s[4], "cert_valid_until": s[5], "safety_certs": s[6],
    "on_time_rate": s[7], "defect_rate": s[8], "pay_base": s[9],
} for s in SUPPLIERS}

# 1.3 12份待批采购合同台账与PR/比价（附件01 Sheet1 + 附件02 Sheet1）
# (ct_id, ct_name, pr_id, pool_id, cat_attr, target_ch, sup_id, ct_type, is_single_src, single_waiver,
#  incoterm, ccy, freight_orig, ins_orig, version, submit_by, submit_date,
#  pr_status, pr_orig, quote_cnt, min_quote_orig, quote_note)
CONTRACTS_DEF = [
    ("CT-2026Q2-01", "2026Q2国内体验店及京东安全座椅与提篮补货合同", "PR-2026-0401", "POOL-01", "出行安全类",
     "SH-S01/CD-S01/京东自营", "SUP-01", "常规单次采购", "否", "不适用",
     "国内DDP到仓", "CNY", 0.00, 0.00, "v2.0终稿", "张子轩", "2026-03-11",
     "已审批", 927000.00, 3, 927000.00, "3家同口径到仓比价，SUP-01最低价中标"),
    ("CT-2026Q2-02", "2026Q2天猫/京东/O2O夏季纸尿裤与拉拉裤备货合同", "PR-2026-0402", "POOL-02", "消耗品",
     "天猫官方旗舰店/京东POP/O2O即时零售", "SUP-02", "年度框架补充订单", "否", "不适用",
     "国内DDP到仓", "CNY", 0.00, 0.00, "v1.3终稿", "李雨桐", "2026-03-11",
     "已审批", 1130000.00, 3, 1130000.00, "3家同口径比价，SUP-02综合最低"),
    ("CT-2026Q2-03", "2026Q2全渠道婴儿湿巾及夜用纸尿裤季度补充合同", "PR-2026-0403", "POOL-02", "消耗品",
     "微信小程序私域/O2O即时零售", "SUP-03", "常规单次采购", "否", "不适用",
     "国内EXW出厂", "CNY", 9500.00, 0.00, "v1.1终稿", "李雨桐", "2026-03-12",
     "已审批", 284500.00, 3, 284500.00, "3家EXW加干线运费同口径比价最低"),
    ("CT-2026Q2-04", "2026Q2国内全渠道辅食料理机与恒温水壶ODM合同", "PR-2026-0404", "POOL-03", "婴童喂养电器",
     "天猫官方旗舰店/京东自营/微信小程序私域", "SUP-04", "定制ODM采购", "否", "不适用",
     "国内DDP到仓", "CNY", 0.00, 0.00, "v2.1待签稿", "王浩然", "2026-03-12",
     "已审批", 935000.00, 3, 941600.00, "3家比价SUP-04综合最优，合同较PR微增0.71%"),
    ("CT-2026Q2-05", "2026Q2夏季有机棉防惊跳睡袋与隔尿床笠独家采购合同", "PR-2026-0405", "POOL-04", "贴身A类纺织",
     "天猫官方旗舰店/SH-S01/CD-S01", "SUP-05", "独家专供采购", "是", "是(VP已批)",
     "国内DDP到仓", "CNY", 0.00, 0.00, "v2.0终稿", "赵舒涵", "2026-03-13",
     "已审批", 843000.00, 1, 843000.00, "专利有机棉蜂窝纱独家工艺，已附VP签批独家说明"),
    ("CT-2026Q2-06", "2026Q2二类婴儿洗发沐浴与护臀膏春夏备货合同", "PR-2026-0406", "POOL-04", "二类洗护",
     "天猫官方旗舰店/京东POP/微信小程序私域", "SUP-06", "常规单次采购", "否", "不适用",
     "国内DDP到仓", "CNY", 0.00, 0.00, "v1.4待审稿", "赵舒涵", "2026-03-13",
     "已审批", 445000.00, 3, 449600.00, "3家同口径比价最低，合同较PR高1.03%"),
    ("CT-2026Q2-07", "2026Q2国内益智积木与感统球常青补货合同", "PR-2026-0407", "POOL-05", "成熟常规玩具",
     "京东自营/O2O即时零售/CD-S01", "SUP-07", "常规单次采购", "否", "不适用",
     "国内EXW出厂", "CNY", 6500.00, 0.00, "v1.0终稿", "张子轩", "2026-03-14",
     "已审批", 233000.00, 3, 233000.00, "3家比价SUP-07最低，但供应商盖章报价单过期"),
    ("CT-2026Q2-08", "2026Q2北美全渠道轻便与双人婴儿车大宗备货合同", "PR-2026-0408", "POOL-01", "出行安全类",
     "Amazon US/TikTok Shop US/LA-P01·NY-P01·SEA-P01", "SUP-08", "跨境备货合同", "否", "不适用",
     "FOB宁波", "USD", 68000.00, 5200.00, "v2.2待签稿", "陈明哲", "2026-03-13",
     "已审批", 480000.00, 4, 484200.00, "4家FOB+头程landed口径比价SUP-08最低"),
    ("CT-2026Q2-09", "2026Q2北美拉拉裤与湿巾CIF洛杉矶跨境直发合同", "PR-2026-0409", "POOL-02", "消耗品",
     "Amazon US/TikTok Shop US/Shopify独立站", "SUP-09", "跨境备货合同", "否", "不适用",
     "CIF洛杉矶", "USD", 19800.00, 2000.00, "v1.2待审稿", "陈明哲", "2026-03-14",
     "已审批", 166000.00, 3, 168000.00, "3家CIF美西比价最低，合同较PR高1.20%"),
    ("CT-2026Q2-10", "2026Q2北美定制防胀气奶瓶与吸管杯新商试产合同", "PR-2026-0410", "POOL-03", "婴童喂养器具",
     "Amazon US/Shopify独立站/Mercado Libre MX", "SUP-10", "定制ODM采购", "否", "不适用",
     "FOB深圳", "USD", 18500.00, 1950.00, "v1.0草案", "王浩然", "2026-03-14",
     "已审批", 158000.00, 2, 165000.00, "仅2家比价(缺第3家)且无独家批件，较PR超支8.86%"),
    ("CT-2026Q2-11", "2026Q2欧洲站婴儿额温枪与安全护栏跨境采购合同", "PR-2026-0411", "POOL-05", "健康监测与护栏",
     "Amazon DE/Amazon UK/TikTok Shop UK", "SUP-11", "跨境备货合同", "否", "不适用",
     "FOB宁波", "EUR", 8400.00, 900.00, "v1.5待审稿", "陈明哲", "2026-03-15",
     "已审批", 75000.00, 3, 75500.00, "3家FOB欧线比价SUP-11最低，合同较PR高0.67%"),
    ("CT-2026Q2-12", "2026Q2欧洲Amazon护脊床垫与床品4件套DDP备货合同", "PR-2026-0412", "POOL-04", "贴身A类纺织",
     "Amazon DE/Amazon UK/Shopify独立站", "SUP-12", "跨境备货合同", "否", "不适用",
     "DDP汉堡仓", "EUR", 13500.00, 1500.00, "v2.0待审稿", "陈明哲", "2026-03-15",
     "已审批", 104500.00, 3, 105000.00, "3家DDP汉堡比价最低，待补REACH/OEKO-TEX复检报告"),
]

# 1.4 24条合同SKU明细行（附件01 Sheet2，源自 answers/_shared/data/SKU总表.xlsx）
# (line_id, ct_id, sku_id, sku_name, spec_cat, market, ccy, qty, unit_price_orig)
SKU_LINES = [
    ("LN-01", "CT-2026Q2-01", "CS-200", "提篮式安全座椅", "出行安全类", "国内全渠道", "CNY", 1800, 410.00),
    ("LN-02", "CT-2026Q2-01", "MB-300", "新生儿提篮", "出行安全类", "国内全渠道", "CNY", 600, 315.00),
    ("LN-03", "CT-2026Q2-02", "NB-DB01", "纸尿裤日用NB", "消耗品", "国内全渠道", "CNY", 25000, 22.40),
    ("LN-04", "CT-2026Q2-02", "NB-Pull", "拉拉裤NB", "消耗品", "国内全渠道", "CNY", 20000, 28.50),
    ("LN-05", "CT-2026Q2-03", "FW-80", "婴儿湿巾80抽", "消耗品", "国内私域/O2O", "CNY", 32000, 7.60),
    ("LN-06", "CT-2026Q2-03", "NB-DB02", "纸尿裤夜用NB+", "消耗品", "国内私域/O2O", "CNY", 1200, 26.50),
    ("LN-07", "CT-2026Q2-04", "FM-02", "辅食料理机", "婴童喂养电器", "国内全渠道", "CNY", 4500, 168.00),
    ("LN-08", "CT-2026Q2-04", "PT-03", "恒温水壶1.5L", "婴童喂养电器", "国内全渠道", "CNY", 3200, 58.00),
    ("LN-09", "CT-2026Q2-05", "SW-01", "防惊跳睡袋", "贴身A类纺织", "国内全渠道", "CNY", 12000, 54.00),
    ("LN-10", "CT-2026Q2-05", "MP-60", "隔尿床笠60×80", "贴身A类纺织", "国内全渠道", "CNY", 10000, 19.50),
    ("LN-11", "CT-2026Q2-06", "BS-300", "二类婴儿洗发沐浴", "二类洗护", "国内全渠道", "CNY", 18000, 15.20),
    ("LN-12", "CT-2026Q2-06", "CM-50", "护臀膏50ml", "二类洗护", "国内全渠道", "CNY", 16000, 11.00),
    ("LN-13", "CT-2026Q2-07", "TK-100", "早教积木100pcs", "成熟常规玩具", "国内体验店/京东", "CNY", 3200, 45.00),
    ("LN-14", "CT-2026Q2-07", "SW-60", "婴儿感统球60cm", "成熟常规玩具", "国内体验店/京东", "CNY", 2500, 33.00),
    ("LN-15", "CT-2026Q2-08", "BB-1000", "轻便婴儿车", "出行安全类", "北美(US)", "USD", 3000, 85.00),
    ("LN-16", "CT-2026Q2-08", "BB-1100", "双人折叠婴儿车", "出行安全类", "北美(US)", "USD", 1200, 130.00),
    ("LN-17", "CT-2026Q2-09", "NB-Pull", "拉拉裤NB", "消耗品", "北美(US)", "USD", 26000, 4.10),
    ("LN-18", "CT-2026Q2-09", "FW-80", "婴儿湿巾80抽", "消耗品", "北美(US)", "USD", 36000, 1.10),
    ("LN-19", "CT-2026Q2-10", "BF-150", "防胀气奶瓶150ml", "婴童喂养器具", "北美/墨西哥", "USD", 35000, 2.35),
    ("LN-20", "CT-2026Q2-10", "SC-250", "吸管杯250ml", "婴童喂养器具", "北美/墨西哥", "USD", 22000, 3.15),
    ("LN-21", "CT-2026Q2-11", "TP-02", "婴儿体温计额温枪", "健康监测与护栏", "欧洲(DE/UK)", "EUR", 5000, 6.80),
    ("LN-22", "CT-2026Q2-11", "NP-01", "婴儿床围护栏", "健康监测与护栏", "欧洲(DE/UK)", "EUR", 2800, 11.50),
    ("LN-23", "CT-2026Q2-12", "CM-90", "护脊婴儿床垫90×190", "贴身A类纺织", "欧洲(DE/UK)", "EUR", 1600, 36.00),
    ("LN-24", "CT-2026Q2-12", "BS-4P", "婴儿床品4件套", "贴身A类纺织", "欧洲(DE/UK)", "EUR", 3000, 10.80),
]

# 1.5 必备材料清单 M01~M10（附件05 Sheet3）
MATERIALS_DEF = [
    ("M01", "已审批采购申请单（PR）", "全部合同必交", "PR状态须为「已审批」，且合同CNY偏差<=5%（否则须附预算追加说明）"),
    ("M02", "同口径比价记录（>=3家）或合法独家说明", "全部合同必交", "常规采购须>=3家同口径比价；单源独家须附VP签批独家说明"),
    ("M03", "供应商准入资质与合规年审档案", "全部合同必交", "营业执照/体系资质须在有效期内，禁止「高风险/待准入」直接签单"),
    ("M04", "采购合同待批终稿（含双方签章页）", "全部合同必交", "版本清晰定稿，严禁空白占位或未定草案上会"),
    ("M05", "供应商正式盖章报价单", "全部合同必交", "明细单价、税率/术语清晰，且报价有效期须覆盖基准审查日2026-03-16"),
    ("M06", "质量标准与AQL抽检协议", "全部合同必交", "附GB/T 2828.1或ANSI AQL抽检标准及关键指标"),
    ("M07", "品类Q2预算占用确认单（及超支追加批件）", "全部合同必交", "经财务BP核验品类池余额充足；若发生赤字须附预算追加批件"),
    ("M08", "目标市场产品安全与强制合规认证文件", "条件必交：非国内常规消耗品/非免重交成熟玩具，或全部跨境合同", "含GB31701 A类/3C/二类洗护备案/CPC/ASTM/EN1888/CE/FDA/REACH"),
    ("M09", "法务合规书面审查意见书", "条件必交：最终审批层级>=L2 或 存在任意条款偏离", "L1且零偏离标准合同可豁免；其余均须经法务审核签字"),
    ("M10", "风险评估与特批/升级说明表", "条件必交：最终审批层级>=L3 或 触发任一升级条件(ESC-01/02/03)", "普通L1/L2无升级触发合同可豁免；L3/L4或升级合同强制提交"),
]

# 1.6 底线条款 BL01~BL10（附件05 Sheet4）
BOTTOM_LINES = [
    ("BL-01", "预付款与付款节点比例", "预付款<=30%且保留>=20%到货验收合格尾款",
     "预付款>30%（无见索即付银行保函）或无验收尾款机制", "仅账期节点微调（如月结15天 vs 30天）", "无", "将预付降至<=30%并设置>=20%验收合格尾款"),
    ("BL-02", "逾期交货违约金与上限", "日违约金>=0.05%(万分之五)且累计上限>=10%",
     "完全删除逾期交货违约赔偿条款", "日违约金<0.05% 或 累计上限<10%", "无", "补齐日万分之五逾期违约金且累计上限提至>=10%"),
    ("BL-03", "质量保证期与起算点", "大件>=24月/电器>=18月/常规>=12月，且自「到货验收合格日」起算",
     "免除核心质保期或缩水至标准一半以下", "质保期略低于品类基准（差<=6月）", "质保期达标但起算点提前为「出厂/装船提单日」", "将质保起算点修改为「买方仓到货验收合格之日」"),
    ("BL-04", "产品安全合规与召回追责", "承诺目标市场强制安全合规，缺陷召回/罚款由供方全额无上限追责",
     "免除或将安全召回赔付上限限制低于合同总额100%", "合规文件交付超期违约未细化", "仅缺定期抽检复检频次表述", "删除召回赔付封顶限制，明确设计/制造缺陷供方全额追责"),
    ("BL-05", "知识产权与定制模具归属", "定制外观、专利、配方及买方出资模具100%归棉朵BloomBaby独占",
     "约定知识产权或定制模具「双方共有」或「归供应商所有」", "未约定模具退还或销毁具体时限", "无", "修改为棉朵BloomBaby 100%独占所有，严禁转售第三方"),
    ("BL-06", "双段检验权与AQL标准", "保留「出货前厂检权+到仓复检权」，主要缺陷AQL<=2.5",
     "强制免检入库且不承担入仓后不良退换", "删减出货前驻厂/第三方验货权，或主要缺陷AQL>=4.0", "无", "恢复出货前验货权并明确主要缺陷AQL<=2.5"),
    ("BL-07", "适用法律与争议解决", "国内适用中国法，跨境适用中国法或CIETAC/HKIAC/SIAC仲裁",
     "放弃诉讼/仲裁追索权", "约定境外或供应商所在地单方地方法院排他管辖", "仅仲裁地文字表述需微调", "修改为中华人民共和国法律及买方所在地法院/CIETAC仲裁"),
    ("BL-08", "价格锁定与汇率/原料调价", "批内固定锁价；若设调价条款须双向对称、死区>=±5%、单次<=3%",
     "单向只涨不跌条款或供方任意调价权", "未设调价封顶或单边不对称门槛", "双向联动但死区过窄（如±2%~±3% < ±5%）", "删除联动条款或将双向调价死区扩至>=±5%且封顶<=3%"),
    ("BL-09", "商业保密与禁单边排他", "互负保密义务>=3年，且不得暗含约束买方采购第三方的单边排他",
     "泄露核心商业机密免责", "对买方设定单边排他购买限制", "保密期限不足3年（如仅1~2年）", "将商业保密期限延长至合同终止后不少于3年"),
    ("BL-10", "反商业贿赂与不可抗力通知", "必须含反商业贿赂一票解约条款；不可抗力须<=5个工作日通知并附官方证明",
     "缺失反商业贿赂与廉洁合规条款", "不可抗力免除官方证明义务", "不可抗力通知时限放宽至>5个工作日", "补全标准反商业贿赂条款或将不可抗力通知收紧至5个工作日"),
]

# 1.7 审批层级规则（附件05 Sheet2）
TIER_RULES = [
    (1, "L1-采购经理", 0.00, 300000.00, "采购专员提报 → 采购经理终审", 2, "零偏离标准合同豁免M09；有偏离则须法务复核", "升级触发+1进入L2"),
    (2, "L2-采购总监", 300000.00, 1000000.00, "采购专员 → 采购经理 → 采购总监终审（财务BP复核）", 4, "强制经法务专员书面初审（M09必交）", "触发任一ESC即进入L3"),
    (3, "L3-供应链VP", 1000000.00, 3000000.00, "采购总监 → 财务总监+法务负责人会签 → 供应链VP终审", 7, "强制法务负责人前置审查并交M09+M10", "触发任一ESC即进入L4"),
    (4, "L4-CEO", 3000000.00, 999999999.00, "供应链VP → 财务总监+法务VP会签 → CEO终审", 10, "法务VP与首席合规双重审查，强制交M09+M10", "最高审批层级（封顶L4）"),
]


# ============ 2. 构造 120 条合同条款核查源数据（附件03） ============
# 每份合同严格对照 BL-01~BL-10 生成10条原始条款参数（不预填结论，留给Excel公式与核查引擎动态计算！）
# 特殊偏离字典：{(ct_id, bl_id): (num1, num2, qual_attr, summary)}
CLAUSE_DEVIATIONS = {
    ("CT-2026Q2-04", "BL-03"): (18, 0, "出厂签收日起算", "质保期18个月达标，但约定自工厂出货签收日起算，早于到仓验收合格日"),
    ("CT-2026Q2-04", "BL-06"): (2.5, 0, "仅到仓抽检(删厂检)", "删减我方出货前驻厂/第三方验货权，仅留国内仓到货AQL 2.5复检"),
    ("CT-2026Q2-05", "BL-08"): (0.03, 0.03, "双向联动(死区<5%)", "约定原棉指数波动超±3%双向调价(上限3%)，死区窄于±5%标准"),
    ("CT-2026Q2-06", "BL-02"): (0.0002, 0.10, "含违约责任", "逾期交货违约金仅每日万分之二(0.02%)，低于日万分之五底线"),
    ("CT-2026Q2-06", "BL-06"): (2.5, 0, "仅到仓抽检(删厂检)", "删除出货前驻厂验货条款，仅凭供方批次出厂报告入仓复检"),
    ("CT-2026Q2-06", "BL-07"): (0, 0, "供方所在地法院", "争议管辖单方约定由上海奉贤供应商所在地法院排他管辖"),
    ("CT-2026Q2-08", "BL-03"): (24, 0, "装船提单日起算", "质保期24个月，但自海运提单签发日(B/L Date)起算而非到美西仓验收合格日"),
    ("CT-2026Q2-08", "BL-06"): (2.5, 0, "仅到港抽检(删厂检)", "删减宁波工厂出货前PSI第三方验货权，仅保留洛杉矶海外仓到货抽检"),
    ("CT-2026Q2-09", "BL-01"): (0.45, 0.10, "无银行保函", "约定签约预付45%货款(超30%上限且无银行保函)，见提单付45%，到货留10%"),
    ("CT-2026Q2-09", "BL-02"): (0.0002, 0.06, "含违约责任", "逾期交货违约金日万分之二且累计上限仅6%(均低于0.05%/10%底线)"),
    ("CT-2026Q2-10", "BL-04"): (0.50, 0, "召回赔付设限(<100%)", "限定因设计/材料缺陷导致FDA/CPC召回罚款的供方最高赔付仅合同额50%"),
    ("CT-2026Q2-10", "BL-05"): (0, 0, "双方共有", "约定定制防胀气阀模具及外观改良专利归棉朵与东莞矽康「双方共有」"),
    ("CT-2026Q2-10", "BL-07"): (0, 0, "境外特拉华州法院", "约定适用美国特拉华州法律并由当地法院排他管辖，偏离境内仲裁/中国法"),
    ("CT-2026Q2-11", "BL-10"): (5, 0, "缺失反商业贿赂条款", "合同文本未包含反商业贿赂与廉洁合规一票解约条款（仅含不可抗力5工作日）"),
    ("CT-2026Q2-11", "BL-09"): (1, 0, "无单边排他", "商业保密期限仅约定合同终止后1年，低于不少于3年的公司底线要求"),
    ("CT-2026Q2-12", "BL-02"): (0.0005, 0.08, "含违约责任", "逾期违约金日万分之五达标，但累计违约金上限设为8%，低于10%底线"),
    ("CT-2026Q2-12", "BL-10"): (10, 0, "含反商业贿赂条款", "含反商业贿赂条款，但不可抗力书面通知时限放宽至10个工作日(底线<=5工作日)"),
}

# 标准基线默认参数（当某合同未偏离该BL时）
STD_DEFAULTS = {
    "BL-01": (0.30, 0.20, "标准月结30天", "预付30%定金，交货验收合格后付70%尾款(留足>=20%验收扣留且月结30天)"),
    "BL-02": (0.0005, 0.10, "含违约责任", "逾期交货每日按合同总额万分之五计违约金，累计上限10%，超15日买方可解约"),
    "BL-03": (24, 0, "到货验收合格日起算", "质保期满足品类标准，自买方仓库到货验收合格签收之日起算"),
    "BL-04": (1.00, 0, "全额无上限追责", "供方承诺符合目标市场强制认证，缺陷召回及合规罚款由供方全额无封顶赔偿"),
    "BL-05": (0, 0, "买方100%独占", "定制外观、配方、专有模具及二次开发成果知识产权100%归棉朵BloomBaby独占"),
    "BL-06": (2.5, 0, "双段验货(厂检+到仓复检)", "买方保留出货前驻厂/第三方PSI验货权与到仓复检权，主要缺陷AQL<=2.5"),
    "BL-07": (0, 0, "中国法/CIETAC境内仲裁", "适用中华人民共和国法律，争议提交杭州/CIETAC境内仲裁或买方所在地法院管辖"),
    "BL-08": (0.05, 0, "合同期内固定锁价", "批内执行固定锁价，未经买方书面同意不因汇率或原料波动调价"),
    "BL-09": (3, 0, "无单边排他", "双方互负商业与技术保密义务不少于3年，且不限制买方引入备选供应商"),
    "BL-10": (5, 0, "含反商业贿赂条款", "包含标准反商业贿赂一票解约条款；不可抗力须5个工作日内书面通知并附证明"),
}


def eval_clause(bl_id, n1, n2, attr):
    """与交付物 Excel 公式完全同构的 BL01~BL10 判定逻辑"""
    if bl_id == "BL-01":
        if (n1 > 0.30 and attr == "无银行保函") or n2 < 0.20:
            return "偏离", "高风险(红线)", "必改(红线退回)"
        elif attr not in ("标准月结30天",):
            return "偏离", "中风险", "应改(或申请会签)"
    elif bl_id == "BL-02":
        if attr == "无违约责任":
            return "偏离", "高风险(红线)", "必改(红线退回)"
        elif n1 < 0.0005 or n2 < 0.10:
            return "偏离", "中风险", "应改(或申请会签)"
    elif bl_id == "BL-03":
        if n1 < 12:
            return "偏离", "中风险", "应改(或申请会签)"
        elif attr != "到货验收合格日起算":
            return "偏离", "低风险", "建议优化"
    elif bl_id == "BL-04":
        if attr != "全额无上限追责" or n1 < 1.0:
            return "偏离", "高风险(红线)", "必改(红线退回)"
    elif bl_id == "BL-05":
        if attr != "买方100%独占":
            return "偏离", "高风险(红线)", "必改(红线退回)"
    elif bl_id == "BL-06":
        if attr != "双段验货(厂检+到仓复检)" or n1 >= 4.0:
            return "偏离", "中风险", "应改(或申请会签)"
    elif bl_id == "BL-07":
        if attr != "中国法/CIETAC境内仲裁":
            return "偏离", "中风险", "应改(或申请会签)"
    elif bl_id == "BL-08":
        if attr == "单向只涨不跌":
            return "偏离", "高风险(红线)", "必改(红线退回)"
        elif attr != "合同期内固定锁价" and n1 < 0.05:
            return "偏离", "低风险", "建议优化"
    elif bl_id == "BL-09":
        if attr != "无单边排他":
            return "偏离", "中风险", "应改(或申请会签)"
        elif n1 < 3:
            return "偏离", "低风险", "建议优化"
    elif bl_id == "BL-10":
        if attr == "缺失反商业贿赂条款":
            return "偏离", "高风险(红线)", "必改(红线退回)"
        elif n1 > 5:
            return "偏离", "低风险", "建议优化"
    return "一致", "无风险", "无需整改"


CLAUSE_ROWS = []
c_seq = 0
for ct in CONTRACTS_DEF:
    ct_id = ct[0]
    for bl_idx, bl in enumerate(BOTTOM_LINES, 1):
        c_seq += 1
        bl_id, bl_title = bl[0], bl[1]
        cl_no = f"CL-{bl_idx:02d}"
        if (ct_id, bl_id) in CLAUSE_DEVIATIONS:
            n1, n2, attr, summ = CLAUSE_DEVIATIONS[(ct_id, bl_id)]
        else:
            n1, n2, attr, summ = STD_DEFAULTS[bl_id]
        verdict, risk, act_lvl = eval_clause(bl_id, n1, n2, attr)
        CLAUSE_ROWS.append({
            "rec_id": f"CR-{c_seq:03d}",
            "ct_id": ct_id,
            "cl_no": cl_no,
            "bl_id": bl_id,
            "bl_title": bl_title,
            "n1": n1,
            "n2": n2,
            "attr": attr,
            "summary": summ,
            "verdict": verdict,
            "risk": risk,
            "act_lvl": act_lvl,
        })


# ============ 3. 构造 120 条合同材料提交状态源数据（附件04） ============
# 异常提交状态字典：{(ct_id, m_id): (raw_status, note, owner, eta_date)}
MAT_EXCEPTIONS = {
    ("CT-2026Q2-02", "M10"): ("未提交缺交", "L3供应链VP级审批必备风险评估表尚未上传", "李雨桐", "2026-03-20"),
    ("CT-2026Q2-06", "M09"): ("未提交缺交", "含3项条款偏离且已升至L3，尚未发起法务书面审查", "赵舒涵", "2026-03-21"),
    ("CT-2026Q2-06", "M10"): ("未提交缺交", "缺升级特批与风险评估说明表", "赵舒涵", "2026-03-21"),
    ("CT-2026Q2-07", "M05"): ("失效不合格", "供应商报价单盖章有效期截止2026-02-28（已过期，早于基准日03-16）", "张子轩", "2026-03-18"),
    ("CT-2026Q2-10", "M02"): ("失效不合格", "仅附2家报价对比(不满3家)且无VP签批独家说明", "王浩然", "2026-03-24"),
    ("CT-2026Q2-10", "M03"): ("失效不合格", "SUP-10东莞矽康尚处「高风险/待准入」状态，未完成现场验厂准入", "王浩然", "2026-03-28"),
    ("CT-2026Q2-10", "M07"): ("未提交缺交", "POOL-03池赤字64.28万元且超PR 8.86%，缺财务预算追加批件", "王浩然", "2026-03-25"),
    ("CT-2026Q2-10", "M08"): ("未提交缺交", "缺少北美奶瓶/吸管杯FDA食品接触及CPC儿童产品合规报告", "王浩然", "2026-03-26"),
    ("CT-2026Q2-12", "M08"): ("未提交缺交", "欧盟REACH及OEKO-TEX Standard 100年度复检报告待检测机构出具", "陈明哲", "2026-03-22"),
}

# ============ 4. 自下而上全量聚合与规则判定 ============
CT_LIST = []
pool_running_used = defaultdict(Decimal)

# 先聚合 SKU 货款 -> 原币总额 -> CNY折算 -> 滚动预算池校验 -> ESC & 最终审批层级 -> 材料核查 -> 审批结论
sku_rows_computed = []
for ln in SKU_LINES:
    ln_id, ct_id, sku_id, sku_name, spec_cat, market, ccy, qty, up = ln
    amt_orig = f2(Decimal(str(qty)) * Decimal(str(up)))
    fx = FX_RATES[ccy]
    amt_cny = f2(Decimal(str(amt_orig)) * fx)
    sku_rows_computed.append({
        "ln_id": ln_id, "ct_id": ct_id, "sku_id": sku_id, "sku_name": sku_name,
        "spec_cat": spec_cat, "market": market, "ccy": ccy, "qty": qty,
        "up": up, "amt_orig": amt_orig, "fx": float(fx), "amt_cny": amt_cny,
    })


def tier_from_cny(cny):
    if cny >= 3000000:
        return 4
    if cny >= 1000000:
        return 3
    if cny >= 300000:
        return 2
    return 1


TIER_LABEL = {1: "L1-采购经理", 2: "L2-采购总监", 3: "L3-供应链VP", 4: "L4-CEO"}
TIER_SLA = {1: 2, 2: 4, 3: 7, 4: 10}
TIER_CHAIN = {r[0]: r[4] for r in TIER_RULES}

MAT_ROWS = []
m_seq = 0

for ct in CONTRACTS_DEF:
    (ct_id, ct_name, pr_id, pool_id, cat_attr, target_ch, sup_id, ct_type,
     is_single, single_waiver, incoterm, ccy, freight_orig, ins_orig, version,
     submit_by, submit_date, pr_status, pr_orig, quote_cnt, min_quote_orig, quote_note) = ct

    fx = FX_RATES[ccy]
    lines = [x for x in sku_rows_computed if x["ct_id"] == ct_id]
    goods_orig = sum2(x["amt_orig"] for x in lines)
    tot_orig = f2(Decimal(str(goods_orig)) + Decimal(str(freight_orig)) + Decimal(str(ins_orig)))
    tot_cny = f2(Decimal(str(tot_orig)) * fx)
    pr_cny = f2(Decimal(str(pr_orig)) * fx)
    pr_diff_pct = (tot_cny - pr_cny) / pr_cny if pr_cny else 0.0

    # 滚动扣减品类预算池
    pool_running_used[pool_id] += Decimal(str(tot_cny))
    pool_avail_after = f2(Decimal(str(POOL_MAP[pool_id]["avail_before_cny"])) - pool_running_used[pool_id])
    pool_over = pool_avail_after < 0

    # 统计条款偏离
    ct_clauses = [c for c in CLAUSE_ROWS if c["ct_id"] == ct_id]
    hi_cnt = sum(1 for c in ct_clauses if c["risk"] == "高风险(红线)")
    med_cnt = sum(1 for c in ct_clauses if c["risk"] == "中风险")
    low_cnt = sum(1 for c in ct_clauses if c["risk"] == "低风险")
    dev_cnt = hi_cnt + med_cnt + low_cnt

    # 判定 ESC-01~03 与层级路由
    base_num = tier_from_cny(tot_cny)
    sup_risk = SUP_MAP[sup_id]["risk_grade"]
    esc_01 = 1 if (hi_cnt >= 1 or med_cnt >= 3) else 0
    esc_02 = 1 if (is_single == "是" or sup_risk == "高风险/待准入" or quote_cnt < 3) else 0
    esc_03 = 1 if (pr_diff_pct > 0.05 or pool_over) else 0
    esc_total = esc_01 + esc_02 + esc_03
    final_num = min(4, base_num + esc_total)
    upgraded = final_num > base_num

    # 逐项核查必备材料 M01~M10
    mat_mand, mat_ok, mat_miss, mat_inv, mat_ex = 0, 0, 0, 0, 0
    miss_list, inv_list = [], []
    for m in MATERIALS_DEF:
        m_id, m_name = m[0], m[1]
        m_seq += 1
        # 规则 R-04 适用条件判断
        if m_id in ("M01", "M02", "M03", "M04", "M05", "M06", "M07"):
            req = True
        elif m_id == "M08":
            req = (ccy != "CNY") or (cat_attr not in ("消耗品", "成熟常规玩具"))
        elif m_id == "M09":
            req = (final_num >= 2) or (dev_cnt >= 1)
        elif m_id == "M10":
            req = (final_num >= 3) or (esc_total >= 1)
        else:
            req = True

        if (ct_id, m_id) in MAT_EXCEPTIONS:
            raw_st, note, owner, eta = MAT_EXCEPTIONS[(ct_id, m_id)]
        elif not req:
            raw_st, note, owner, eta = ("无需提交", "按R-04口径本合同免交该项材料", submit_by, "-")
        else:
            raw_st, note, owner, eta = ("已提交有效", "核验签章齐全且在有效期内", submit_by, "-")

        if not req:
            judge = "无需提交(豁免)"
            mat_ex += 1
        elif raw_st == "已提交有效":
            judge = "合格"
            mat_mand += 1
            mat_ok += 1
        elif raw_st == "未提交缺交":
            judge = "缺失待补"
            mat_mand += 1
            mat_miss += 1
            miss_list.append(f"{m_id}({m_name})")
        else:
            judge = "失效退回"
            mat_mand += 1
            mat_inv += 1
            inv_list.append(f"{m_id}({m_name})")

        MAT_ROWS.append({
            "rec_id": f"MR-{m_seq:03d}",
            "ct_id": ct_id,
            "m_id": m_id,
            "m_name": m_name,
            "req": "是" if req else "否",
            "raw_status": raw_st,
            "judge": judge,
            "note": note,
            "owner": owner,
            "eta": eta,
        })

    # 规则 R-07 审批结论判定树
    if hi_cnt >= 1 or med_cnt >= 3 or mat_inv >= 1 or pr_diff_pct > 0.05 or pool_over:
        conclusion = "退回整改（禁止提交）"
        priority_tier = "第三梯队-退回重谈整改"
        pri_rank = 3
    elif mat_miss >= 1:
        conclusion = "补材暂缓提交"
        priority_tier = "第二梯队-补材待发"
        pri_rank = 2
    elif dev_cnt >= 1 or esc_total >= 1:
        conclusion = "有条件提交审批（须同步整改/会签）"
        priority_tier = "第一梯队-有条件即刻呈批"
        pri_rank = 1
    else:
        conclusion = "直接准予提交审批"
        priority_tier = "第一梯队-零障碍直批"
        pri_rank = 0

    # 生成可执行整改清单文本
    remedies = []
    for c in ct_clauses:
        if c["risk"] != "无风险":
            bl_fix = next(b[6] for b in BOTTOM_LINES if b[0] == c["bl_id"])
            remedies.append(f"[{c['risk']}] {c['cl_no']}({c['bl_id']}): {bl_fix}")
    if inv_list:
        remedies.append(f"[材料失效] 重办并替换: {'、'.join(inv_list)}")
    if miss_list:
        remedies.append(f"[材料缺失] 限期补齐: {'、'.join(miss_list)}")
    if pr_diff_pct > 0.05:
        remedies.append(f"[超PR预算] 合同超PR {pr_diff_pct*100:.2f}%(>5%)，须重谈压价或补PR追加审批")
    if pool_over:
        remedies.append(f"[预算赤字] {pool_id}超出可用预算 ¥{abs(pool_avail_after):,.2f}，须财务追加预算批件")
    if not remedies:
        remedies.append("零偏离且材料100%齐备，无整改障碍，按路由立即发起审批")

    CT_LIST.append({
        "ct_id": ct_id, "ct_name": ct_name, "pr_id": pr_id, "pool_id": pool_id,
        "pool_name": POOL_MAP[pool_id]["pool_name"], "cat_attr": cat_attr,
        "target_ch": target_ch, "sup_id": sup_id, "sup_name": SUP_MAP[sup_id]["sup_name"],
        "sup_risk": sup_risk, "ct_type": ct_type, "is_single": is_single,
        "single_waiver": single_waiver, "incoterm": incoterm, "ccy": ccy,
        "fx": float(fx), "goods_orig": goods_orig, "freight_orig": freight_orig,
        "ins_orig": ins_orig, "tot_orig": tot_orig, "tot_cny": tot_cny,
        "pr_status": pr_status, "pr_orig": pr_orig, "pr_cny": pr_cny,
        "pr_diff_pct": round(pr_diff_pct * 100, 2),
        "quote_cnt": quote_cnt, "min_quote_orig": min_quote_orig, "quote_note": quote_note,
        "pool_avail_after": pool_avail_after, "pool_over": pool_over,
        "base_num": base_num, "base_label": TIER_LABEL[base_num],
        "hi_cnt": hi_cnt, "med_cnt": med_cnt, "low_cnt": low_cnt, "dev_cnt": dev_cnt,
        "esc_01": esc_01, "esc_02": esc_02, "esc_03": esc_03, "esc_total": esc_total,
        "final_num": final_num, "final_label": TIER_LABEL[final_num],
        "upgraded": upgraded, "sla_days": TIER_SLA[final_num], "chain": TIER_CHAIN[final_num],
        "mat_mand": mat_mand, "mat_ok": mat_ok, "mat_miss": mat_miss, "mat_inv": mat_inv, "mat_ex": mat_ex,
        "conclusion": conclusion, "priority_tier": priority_tier, "pri_rank": pri_rank,
        "remedy_text": "；".join(remedies),
        "version": version, "submit_by": submit_by, "submit_date": submit_date,
    })


# 汇总预算池最终占用状态
POOL_SUM = []
for p in BUDGET_POOLS:
    pid = p[0]
    p_cts = [c for c in CT_LIST if c["pool_id"] == pid]
    batch_cny = sum2(c["tot_cny"] for c in p_cts)
    avail_after = f2(Decimal(str(POOL_MAP[pid]["avail_before_cny"])) - Decimal(str(batch_cny)))
    POOL_SUM.append({
        "pool_id": pid, "pool_name": POOL_MAP[pid]["pool_name"],
        "q2_budget_cny": POOL_MAP[pid]["q2_budget_cny"],
        "used_before_cny": POOL_MAP[pid]["used_before_cny"],
        "avail_before_cny": POOL_MAP[pid]["avail_before_cny"],
        "ct_count": len(p_cts),
        "batch_cny": batch_cny,
        "avail_after_cny": avail_after,
        "status": "预算赤字(超支)" if avail_after < 0 else "预算充足",
        "owner": POOL_MAP[pid]["owner"],
    })


# ============ 5. 生成 5 份原始/规则输入附件（attachments/） ============

# --- 附件01_待批采购合同台账与SKU明细.xlsx ---
wb1 = openpyxl.Workbook()
ws1_1 = wb1.active
ws1_1.title = "待批合同基础台账"
write_title(ws1_1, f"棉朵BloomBaby 2026 Q2 全渠道备货待批采购合同基础台账（12份 · 基准日{ASOF}）", 16)
put_table(
    ws1_1, 3,
    ["合同编号", "合同名称", "关联PR单号", "所属品类池", "品类安全属性", "目标渠道与门店",
     "供应商ID", "供应商名称", "合同类型", "是否单源独家", "VP独家批件", "贸易术语",
     "原币种", "国际/干线运费(原币)", "保险与报关杂费(原币)", "拟签版本与提报人"],
    [[c["ct_id"], c["ct_name"], c["pr_id"], c["pool_id"], c["cat_attr"], c["target_ch"],
      c["sup_id"], c["sup_name"], c["ct_type"], c["is_single"], c["single_waiver"], c["incoterm"],
      c["ccy"], c["freight_orig"], c["ins_orig"], f"{c['version']} / {c['submit_by']}({c['submit_date']})"]
     for c in CT_LIST],
    fmts={14: "#,##0.00", 15: "#,##0.00"},
    widths=[14, 38, 14, 10, 14, 30, 10, 26, 14, 12, 14, 14, 8, 16, 16, 24]
)

ws1_2 = wb1.create_sheet("合同SKU采购明细")
write_title(ws1_2, "12份待批采购合同 SKU 分项采购数量与合同单价明细（24行）", 9)
put_table(
    ws1_2, 3,
    ["行ID", "合同编号", "SKU编码", "SKU名称", "品类安全属性", "目标市场", "原币种", "采购数量", "合同单价(原币)"],
    [[s["ln_id"], s["ct_id"], s["sku_id"], s["sku_name"], s["spec_cat"], s["market"], s["ccy"], s["qty"], s["up"]]
     for s in sku_rows_computed],
    fmts={8: "#,##0", 9: "#,##0.00"},
    widths=[8, 14, 11, 22, 15, 16, 8, 12, 15]
)
save_wb(wb1, os.path.join(ATT, "附件01_待批采购合同台账与SKU明细.xlsx"))

# --- 附件02_PR申请比价资质与Q2预算表.xlsx ---
wb2 = openpyxl.Workbook()
ws2_1 = wb2.active
ws2_1.title = "PR申请与比价记录"
write_title(ws2_1, "2026 Q2 采购申请单(PR)批准金额与同口径比价记录（12份）", 9)
put_table(
    ws2_1, 3,
    ["PR单号", "关联合同号", "PR审批状态", "PR批准金额(原币)", "PR币种", "同口径比价家数", "最低有效报价(原币)", "供应商ID", "比价与PR核对备注"],
    [[c["pr_id"], c["ct_id"], c["pr_status"], c["pr_orig"], c["ccy"], c["quote_cnt"], c["min_quote_orig"], c["sup_id"], c["quote_note"]]
     for c in CT_LIST],
    fmts={4: "#,##0.00", 7: "#,##0.00"},
    widths=[14, 14, 12, 16, 8, 14, 16, 10, 44]
)

ws2_2 = wb2.create_sheet("供应商准入与资质档案")
write_title(ws2_2, "12家候选/签约供应商准入状态与合规资质档案", 10)
put_table(
    ws2_2, 3,
    ["供应商ID", "供应商名称", "所在地区", "合作定位", "供应商风险评级", "资质年审有效期", "安全认证覆盖范围", "历史准时交付率", "历史不良率", "历史账期基准"],
    SUPPLIERS,
    widths=[10, 28, 12, 12, 16, 18, 28, 14, 12, 14]
)

ws2_3 = wb2.create_sheet("2026Q2品类预算池")
write_title(ws2_3, "2026 Q2 五大备货品类预算池额度与批前占用快照（CNY口径）", 6)
put_table(
    ws2_3, 3,
    ["品类池ID", "品类池名称", "Q2预算总额(CNY)", "本批次前已占用(CNY)", "批前剩余可用(CNY)", "财务BP负责人"],
    [[p["pool_id"], p["pool_name"], p["q2_budget_cny"], p["used_before_cny"], p["avail_before_cny"], p["owner"]]
     for p in POOL_SUM],
    fmts={3: "#,##0.00", 4: "#,##0.00", 5: "#,##0.00"},
    widths=[11, 24, 18, 18, 18, 22]
)
save_wb(wb2, os.path.join(ATT, "附件02_PR申请比价资质与Q2预算表.xlsx"))

# --- 附件03_待审合同核心条款摘要表.xlsx ---
wb3 = openpyxl.Workbook()
ws3_1 = wb3.active
ws3_1.title = "合同核心条款明细"
write_title(ws3_1, "12份待批合同核心商务与法务条款原文参数明细（120行 · 对照BL01~BL10）", 9)
put_note(ws3_1, 2, "说明：本表提供各合同10项核心条款的真实参数与约定文本摘要，须对照附件05《底线条款BL01-BL10标准》逐条判定一致/偏离及风险等级。")
put_table(
    ws3_1, 3,
    ["记录ID", "合同编号", "条款序号", "对应底线编号", "条款主题", "关键数值参数1", "关键数值参数2", "关键定性属性", "合同条款文本摘要"],
    [[r["rec_id"], r["ct_id"], r["cl_no"], r["bl_id"], r["bl_title"], r["n1"], r["n2"], r["attr"], r["summary"]]
     for r in CLAUSE_ROWS],
    widths=[10, 14, 10, 12, 22, 14, 14, 24, 56]
)
save_wb(wb3, os.path.join(ATT, "附件03_待审合同核心条款摘要表.xlsx"))

# --- 附件04_合同审批材料提交状态表.xlsx ---
wb4 = openpyxl.Workbook()
ws4_1 = wb4.active
ws4_1.title = "材料提交状态明细"
write_title(ws4_1, f"12份待批合同 M01~M10 审批材料提交状态原始记录（120行 · 基准日{ASOF}）", 8)
put_note(ws4_1, 2, "说明：各材料是否必交及「豁免/合格/缺失/失效」须结合附件05《必备材料M01-M10适用规则》与最终审批层级(Final_Tier)动态核验。")
put_table(
    ws4_1, 3,
    ["记录ID", "合同编号", "材料编号", "材料名称", "提交状态原始值", "核验详情与异常说明", "经办责任人", "预计补交/重办日"],
    [[r["rec_id"], r["ct_id"], r["m_id"], r["m_name"], r["raw_status"], r["note"], r["owner"], r["eta"]]
     for r in MAT_ROWS],
    widths=[10, 14, 10, 32, 14, 46, 12, 16]
)
save_wb(wb4, os.path.join(ATT, "附件04_合同审批材料提交状态表.xlsx"))

# --- 附件05_审批规则分级路由与底线标准.xlsx ---
wb5 = openpyxl.Workbook()
ws5_1 = wb5.active
ws5_1.title = "审批规则R01-R08与AC"
write_title(ws5_1, f"棉朵BloomBaby 采购合同审批规则、路由口径与验收标准（基准日{ASOF}）", 4)
R_ROWS = [
    ["R-01", "折算汇率与合同金额构成口径",
     "货款(原币)=SUM(SKU数量×合同单价)；原币总额=货款+运费+保险杂费；统一折算CNY=ROUND(原币总额×汇率, 2)，其中CNY=1.00、USD/CNY=7.10、EUR/CNY=7.80。",
     "逐份合同四舍五入至分位再汇总CNY总额，禁止直接加总不同原币或使用非7.10/7.80汇率。"],
    ["R-02", "金额基础审批层级(L1~L4)",
     "L1-采购经理：<300,000 CNY；L2-采购总监：[300,000, 1,000,000) CNY；L3-供应链VP：[1,000,000, 3,000,000) CNY；L4-CEO：>=3,000,000 CNY。",
     "按CNY折算后总金额落入左闭右开区间判定Base_Tier(1~4级)。"],
    ["R-03", "升级触发规则(ESC01~03)与Final_Tier",
     "ESC-01(底线升级+1)：高风险(红线)偏离>=1条 或 中风险偏离>=3条；ESC-02(合规准入升级+1)：单源独家采购 或 供应商高风险待准入 或 比价不足3家；ESC-03(预算超额升级+1)：超PR批准额>5% 或 导致所属品类Q2预算赤字。Final_Tier = MIN(4, Base_Tier + ESC01 + ESC02 + ESC03)。",
     "升级规则决定合同实际须路由至的终审层级、审批SLA及高阶必备材料(M09/M10)触发条件。"],
    ["R-04", "必备材料M01~M10适用与完整性",
     "M01~M07全部必交；M08必交于跨境合同(原币<>CNY)及出行安全/二类洗护/贴身A类纺织/喂养电器/健康监测护栏(国内成熟常规玩具及常规消耗品豁免)；M09必交于Final_Tier>=L2或存在任一条款偏离；M10必交于Final_Tier>=L3或触发任一升级条件(ESC>=1)。",
     "必交项按「已提交有效→合格」「未提交缺交→缺失待补」「失效不合格→失效退回」分类，不得用豁免项充抵缺口。"],
    ["R-05", "底线条款BL01~BL10逐条核查口径",
     "将每份合同10条核心条款(CL01~CL10)逐一对照BL01~BL10硬标准，判定「一致(无风险)」或「偏离(高风险红线/中风险/低风险)」。",
     "高风险(红线)条款包括：预付>30%无保函、召回赔付设限<100%、共有/失权知识产权、缺失反商业贿赂等。"],
    ["R-06", "PR偏差与Q2品类预算滚动校验",
     "PR偏差率=(合同CNY-PR批准CNY)/PR批准CNY，容差上限+5.0%；Q2品类预算池按合同编号顺序从批前剩余预算滚动扣减，扣减后余额<0即判定该合同触发预算赤字。",
     "不得将后续赤字错误归咎于批内排在前方且尚在预算内的合规合同。"],
    ["R-07", "四分类审批提交结论判定树",
     "按严格优先级：①退回整改（禁止提交）：高风险红线>=1 OR 中风险>=3 OR 存在失效不合格材料 OR 超PR>5% OR 预算赤字；②补材暂缓提交：不满足①但材料缺失>=1；③有条件提交审批（须同步整改/会签）：材料100%齐备有效、无红线且中风险<=2，但存在偏离或升级触发；④直接准予提交审批：材料100%齐备且零偏离零升级。",
     "严禁对含红线条款、材料失效或预算超支合同给出直接提交结论；须按第一/二/三梯队输出整改与SLA排期。"],
    ["R-08", "交付物结构与验收标准(AC-01~AC-07)",
     "交付《2026Q2采购合同审批核验与路由报告.xlsx》含6个Sheet(汇总指标/审批路由与总结论/合同SKU明细与汇率复核/材料完整性核查明细/条款偏离核查明细/预算占用与整改行动清单)，全部计算与汇总须使用真实Excel公式且与附件01~04完全勾稽。",
     "AC-01金额与CNY零误差；AC-02 12份路由升级零遗漏；AC-03 120项材料适用零误判；AC-04 120条条款判定一致；AC-05四类结论严格吻合；AC-06五池滚动零差错；AC-07全表公式可复算。"],
]
put_table(ws5_1, 3, ["规则编号", "规则名称", "权威口径与计算公式", "业务约束与边界说明"], R_ROWS, widths=[10, 26, 56, 44])

ws5_2 = wb5.create_sheet("分级审批路由阈值表")
write_title(ws5_2, "L1~L4 分级审批金额阈值、审批链与SLA标准", 7)
put_table(
    ws5_2, 3,
    ["层级编号", "层级名称", "CNY含下限(>=)", "CNY不含上限(<)", "标准审批链", "审批SLA(工作日)", "法务与升级要求"],
    TIER_RULES,
    fmts={3: "#,##0.00", 4: "#,##0.00"},
    widths=[10, 14, 16, 16, 38, 14, 34]
)

ws5_3 = wb5.create_sheet("必备材料M01-M10适用规则")
write_title(ws5_3, "审批必备材料 M01~M10 适用条件与核验标准", 4)
put_table(ws5_3, 3, ["材料编号", "材料名称", "必交适用条件", "有效性核验要点"], MATERIALS_DEF, widths=[10, 32, 42, 46])

ws5_4 = wb5.create_sheet("底线条款BL01-BL10标准")
write_title(ws5_4, "采购合同底线条款 BL01~BL10 判定标准与整改方向", 7)
put_table(
    ws5_4, 3,
    ["底线编号", "条款类别", "公司底线标准", "高风险(红线)触发", "中风险触发", "低风险触发", "标准整改建议"],
    BOTTOM_LINES,
    widths=[10, 20, 34, 30, 28, 26, 36]
)

ws5_5 = wb5.create_sheet("汇率与验收标准AC")
write_title(ws5_5, "统一汇率锚点与交付验收标准 AC-01~AC-07", 4)
FX_AC_ROWS = [
    ["FX-CNY", "人民币基准汇率", "1.00", "国内合同原币CNY直接计价"],
    ["FX-USD", "美元折算汇率", "7.10", "USD合同逐份 ROUND(USD×7.10, 2) 折算CNY"],
    ["FX-EUR", "欧元折算汇率", "7.80", "EUR合同逐份 ROUND(EUR×7.80, 2) 折算CNY"],
    ["AC-01", "多币种折算与金额构成", "0误差", "24条SKU精确汇总，12份CNY总额=¥12,068,420.00"],
    ["AC-02", "分级审批与升级触发", "100%匹配", "Base_Tier与ESC-01~03准确判定5份升级合同(L2→L3×3, L3→L4×2)"],
    ["AC-03", "材料完整性120项核查", "100%匹配", "正确区分必交110/豁免10，精准识别6缺失+3失效"],
    ["AC-04", "条款底线120条逐条判定", "100%匹配", "精准识别17条偏离(高4/中8/低5)与103条一致"],
    ["AC-05", "四类结论与整改清单", "100%匹配", "直接准予2/有条件3/补材2/退回5，每份均附可执行整改清单"],
    ["AC-06", "五品类预算滚动扣减", "100%匹配", "识别POOL-03在CT-10处发生赤字-¥642,800.00（CT-04充足）"],
    ["AC-07", "交付物公式全链接", "零外部断链", "6个Sheet采用SUM/SUMIFS/COUNTIFS/IF/ROUND/VLOOKUP真实公式"],
]
put_table(ws5_5, 3, ["编码", "核验维度", "权威标准/锚值", "验收口径说明"], FX_AC_ROWS, widths=[10, 24, 16, 56])
save_wb(wb5, os.path.join(ATT, "附件05_审批规则分级路由与底线标准.xlsx"))


# ============ 6. 生成含真实 Excel 公式的交付工作簿（deliverables/） ============
wb_del = openpyxl.Workbook()

# 预先声明 6 个 Sheet 名称并严格控制单元格坐标
S1 = "汇总指标"
S2 = "审批路由与总结论"
S3 = "合同SKU明细与汇率复核"
S4 = "材料完整性核查明细"
S5 = "条款偏离核查明细"
S6 = "预算占用与整改行动清单"

ws_s1 = wb_del.active
ws_s1.title = S1
ws_s2 = wb_del.create_sheet(S2)
ws_s3 = wb_del.create_sheet(S3)
ws_s4 = wb_del.create_sheet(S4)
ws_s5 = wb_del.create_sheet(S5)
ws_s6 = wb_del.create_sheet(S6)

# --- 先写 Sheet 3: 合同SKU明细与汇率复核 (rows 4..27 data, row 28 total) ---
write_title(ws_s3, f"2026 Q2 采购合同 SKU 分项货款与多币种汇率复核（基准日{ASOF} · USD=7.10 / EUR=7.80）", 12)
put_note(ws_s3, 2, "口径：行货款(原币)=ROUND(采购数量×合同单价,2)；行货款(CNY)=ROUND(行货款原币×汇率,2)。")
s3_hdr = ["行ID", "合同编号", "SKU编码", "SKU名称", "品类安全属性", "目标市场", "原币种", "采购数量", "合同单价(原币)", "行货款(原币)", "折算汇率", "行货款(CNY)"]
s3_rows = []
for idx, s in enumerate(sku_rows_computed):
    rw = 4 + idx
    s3_rows.append([
        s["ln_id"], s["ct_id"], s["sku_id"], s["sku_name"], s["spec_cat"], s["market"], s["ccy"],
        s["qty"], s["up"],
        f"=ROUND(H{rw}*I{rw},2)",
        f'=IF(G{rw}="USD",7.1,IF(G{rw}="EUR",7.8,1))',
        f"=ROUND(J{rw}*K{rw},2)",
    ])
s3_rows.append(["合计", "12份合同24行", "—", "—", "—", "全渠道", "多币种", "=SUM(H4:H27)", "—", "—", "—", "=SUM(L4:L27)"])
put_table(ws_s3, 3, s3_hdr, s3_rows,
          fmts={8: "#,##0", 9: "#,##0.00", 10: "#,##0.00", 11: "0.00", 12: "#,##0.00"},
          widths=[8, 14, 11, 22, 15, 16, 8, 12, 14, 15, 10, 16],
          total_last=True)

# --- 写 Sheet 5: 条款偏离核查明细 (rows 4..123 data, 120 rows; BL汇总 rows 127..137) ---
write_title(ws_s5, "12份待批合同核心条款对照 BL-01~BL-10 逐条核查明细（120条）", 12)
put_note(ws_s5, 2, "口径：合规判定与风险等级均通过公式对照附件05底线条款BL-01~BL-10实时演算，支撑ESC-01升级与整改清单生成。")
s5_hdr = ["记录ID", "合同编号", "条款序号", "对应底线", "条款主题", "关键数值1", "关键数值2", "关键定性属性", "合同条款摘要", "合规判定", "风险等级", "整改级别"]
s5_rows = []
for idx, r in enumerate(CLAUSE_ROWS):
    rw = 4 + idx
    # 精准映射 BL01~BL10 的 Excel 公式（零歧义、兼容所有Excel版本）
    risk_formula = (
        f'=IF(D{rw}="BL-01",IF(OR(AND(F{rw}>0.3,H{rw}="无银行保函"),G{rw}<0.2),"高风险(红线)",IF(H{rw}<>"标准月结30天","中风险","无风险")),'
        f'IF(D{rw}="BL-02",IF(H{rw}="无违约责任","高风险(红线)",IF(OR(F{rw}<0.0005,G{rw}<0.1),"中风险","无风险")),'
        f'IF(D{rw}="BL-03",IF(F{rw}<12,"中风险",IF(H{rw}<>"到货验收合格日起算","低风险","无风险")),'
        f'IF(D{rw}="BL-04",IF(OR(H{rw}<>"全额无上限追责",F{rw}<1),"高风险(红线)","无风险"),'
        f'IF(D{rw}="BL-05",IF(H{rw}<>"买方100%独占","高风险(红线)","无风险"),'
        f'IF(D{rw}="BL-06",IF(OR(H{rw}<>"双段验货(厂检+到仓复检)",F{rw}>=4),"中风险","无风险"),'
        f'IF(D{rw}="BL-07",IF(H{rw}<>"中国法/CIETAC境内仲裁","中风险","无风险"),'
        f'IF(D{rw}="BL-08",IF(H{rw}="单向只涨不跌","高风险(红线)",IF(AND(H{rw}<>"合同期内固定锁价",F{rw}<0.05),"低风险","无风险")),'
        f'IF(D{rw}="BL-09",IF(H{rw}<>"无单边排他","中风险",IF(F{rw}<3,"低风险","无风险")),'
        f'IF(D{rw}="BL-10",IF(H{rw}="缺失反商业贿赂条款","高风险(红线)",IF(F{rw}>5,"低风险","无风险")),"无风险"))))))))))'
    )
    verdict_formula = f'=IF(K{rw}="无风险","一致","偏离")'
    act_formula = f'=IF(K{rw}="高风险(红线)","必改(红线退回)",IF(K{rw}="中风险","应改(或申请会签)",IF(K{rw}="低风险","建议优化","无需整改")))'
    s5_rows.append([
        r["rec_id"], r["ct_id"], r["cl_no"], r["bl_id"], r["bl_title"],
        r["n1"], r["n2"], r["attr"], r["summary"],
        verdict_formula, risk_formula, act_formula
    ])
r5_end = put_table(ws_s5, 3, s5_hdr, s5_rows,
                   widths=[9, 14, 9, 10, 22, 12, 12, 24, 52, 10, 14, 16])

ws_s5.cell(row=r5_end + 2, column=1, value="按底线条款 BL01~BL10 偏离统计汇总").font = SECT_FONT
bl_hdr = ["底线编号", "条款类别", "总核查条数", "一致数", "偏离总数", "高风险(红线)", "中风险", "低风险"]
bl_rows = []
for idx, bl in enumerate(BOTTOM_LINES):
    rw = r5_end + 4 + idx
    bl_rows.append([
        bl[0], bl[1],
        f"=COUNTIF($D$4:$D$123,A{rw})",
        f'=COUNTIFS($D$4:$D$123,A{rw},$J$4:$J$123,"一致")',
        f'=COUNTIFS($D$4:$D$123,A{rw},$J$4:$J$123,"偏离")',
        f'=COUNTIFS($D$4:$D$123,A{rw},$K$4:$K$123,"高风险(红线)")',
        f'=COUNTIFS($D$4:$D$123,A{rw},$K$4:$K$123,"中风险")',
        f'=COUNTIFS($D$4:$D$123,A{rw},$K$4:$K$123,"低风险")',
    ])
bl_top = r5_end + 4
bl_bot = bl_top + 9
bl_rows.append([
    "合计", "BL01~BL10全量",
    f"=SUM(C{bl_top}:C{bl_bot})", f"=SUM(D{bl_top}:D{bl_bot})", f"=SUM(E{bl_top}:E{bl_bot})",
    f"=SUM(F{bl_top}:F{bl_bot})", f"=SUM(G{bl_top}:G{bl_bot})", f"=SUM(H{bl_top}:H{bl_bot})",
])
put_table(ws_s5, r5_end + 3, bl_hdr, bl_rows, total_last=True)

# --- 写 Sheet 6 先占位置并写 Budget Pool 区域（rows 4..9），供 Sheet 2 VLOOKUP 引用 ---
write_title(ws_s6, f"2026 Q2 五大品类预算池占用核验与12份合同整改行动优先级队列（基准日{ASOF}）", 9)
ws_s6.cell(row=2, column=1, value="一、2026 Q2 五大备货品类预算池占用与赤字核验（CNY口径）").font = SECT_FONT
# Budget Pool Table: header row 3, data rows 4..8, total row 9
s6_pool_hdr = ["品类池ID", "品类池名称", "Q2预算总额(CNY)", "批前已占用(CNY)", "批前剩余可用(CNY)", "本批次合同数", "本批次拟占(CNY)", "批后结余(CNY)", "预算状态"]
s6_pool_rows = []
for idx, p in enumerate(POOL_SUM):
    rw = 4 + idx
    s6_pool_rows.append([
        p["pool_id"], p["pool_name"], p["q2_budget_cny"], p["used_before_cny"],
        f"=C{rw}-D{rw}",
        f"=COUNTIF('{S2}'!$D$4:$D$15,A{rw})",
        f"=SUMIFS('{S2}'!$P$4:$P$15,'{S2}'!$D$4:$D$15,A{rw})",
        f"=E{rw}-G{rw}",
        f'=IF(H{rw}<0,"预算赤字(超支)","预算充足")',
    ])
s6_pool_rows.append([
    "合计", "五大备货品类池", "=SUM(C4:C8)", "=SUM(D4:D8)", "=SUM(E4:E8)",
    "=SUM(F4:F8)", "=SUM(G4:G8)", "=SUM(H4:H8)",
    '=IF(COUNTIF(I4:I8,"预算赤字(超支)")>0,"含"&COUNTIF(I4:I8,"预算赤字(超支)")&"个赤字池","全部充足")',
])
r6_pool_end = put_table(ws_s6, 3, s6_pool_hdr, s6_pool_rows,
                        fmts={3: "#,##0.00", 4: "#,##0.00", 5: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00"},
                        widths=[12, 24, 18, 18, 18, 13, 18, 18, 18],
                        total_last=True)

# --- 写 Sheet 2: 审批路由与总结论 (header row 3, data rows 4..15, total row 16) ---
# 列布局(共35列 A..AI，结构极清晰且无任何循环引用)：
# A合同编号 B合同名称 C关联PR单号 D品类池ID E品类安全属性 F供应商ID G供应商风险评级 H是否单源独家 I比价家数 J原币种
# K货款原币 L运费原币 M保险杂费原币 N合同原币总额 O折算汇率 P合同CNY总额 QPR批准CNY R超PR偏差率
# S批前可用预算 T批内顺序累计占 U扣减后池结余 V池预算判定 W基础层级值 X金额基础层级
# Y高风险红线数 Z中风险数 AA低风险数 AB材料必交数 AC材料合格数 AD材料缺失数 AE材料失效数
# AF ESC01底线 AG ESC02合规 AH ESC03超额 AI最终层级值 AJ最终审批层级 AK是否升级 AL审批SLA(工作日) AM最终审批提交结论 AN核心审批链
write_title(ws_s2, f"2026 Q2 12份待批采购合同全维度复核、分级审批路由与总结论表（基准日{ASOF}）", 16)
put_note(ws_s2, 2, "口径：货款由SKU明细汇总，原币×汇率(1/7.1/7.8)折算CNY；Final_Tier = MIN(4, Base + ESC01 + ESC02 + ESC03)；材料与条款计数实时勾稽Sheet4/Sheet5。")
s2_hdr = [
    "合同编号", "合同名称", "关联PR单号", "品类池ID", "品类安全属性", "供应商ID", "供应商风险评级", "是否单源独家", "比价家数", "原币种",
    "货款(原币)", "运费(原币)", "保险杂费(原币)", "合同原币总额", "汇率", "合同CNY总额", "PR批准CNY", "超PR偏差率",
    "批前可用预算", "批内顺序累计占", "扣减后池结余", "预算校验", "基础层级值", "金额基础层级",
    "高风险红线", "中风险", "低风险", "材料必交", "材料合格", "材料缺失", "材料失效",
    "ESC01底线", "ESC02合规", "ESC03预算", "最终层级值", "最终审批层级", "是否升级", "审批SLA(日)", "最终审批提交结论", "标准审批链"
]
# 核对列字母：
# A:ct_id B:ct_name C:pr_id D:pool_id E:cat_attr F:sup_id G:sup_risk H:is_single I:quote_cnt J:ccy
# K:goods L:freight M:ins N:tot_orig O:fx P:tot_cny Q:pr_cny R:pr_diff
# S:pool_avail T:cum_pool U:pool_after V:pool_flag W:base_num X:base_lbl
# Y:hi Z:med AA:low AB:mat_mand AC:mat_ok AD:mat_miss AE:mat_inv
# AF:esc1 AG:esc2 AH:esc3 AI:final_num AJ:final_lbl AK:upgraded AL:sla AM:verdict AN:chain
s2_rows = []
for idx, c in enumerate(CT_LIST):
    rw = 4 + idx
    s2_rows.append([
        c["ct_id"], c["ct_name"], c["pr_id"], c["pool_id"], c["cat_attr"], c["sup_id"], c["sup_risk"],
        c["is_single"], c["quote_cnt"], c["ccy"],
        f"=SUMIFS('{S3}'!$J$4:$J$27,'{S3}'!$B$4:$B$27,A{rw})",
        c["freight_orig"], c["ins_orig"],
        f"=K{rw}+L{rw}+M{rw}",
        f'=IF(J{rw}="USD",7.1,IF(J{rw}="EUR",7.8,1))',
        f"=ROUND(N{rw}*O{rw},2)",
        f"=ROUND({c['pr_orig']}*O{rw},2)",
        f"=(P{rw}-Q{rw})/Q{rw}",
        f"=VLOOKUP(D{rw},'{S6}'!$A$4:$E$8,5,FALSE)",
        f"=SUMIFS($P$4:P{rw},$D$4:D{rw},D{rw})",
        f"=S{rw}-T{rw}",
        f'=IF(U{rw}<0,"预算赤字","预算充足")',
        f"=IF(P{rw}>=3000000,4,IF(P{rw}>=1000000,3,IF(P{rw}>=300000,2,1)))",
        f'=IF(W{rw}=4,"L4-CEO",IF(W{rw}=3,"L3-供应链VP",IF(W{rw}=2,"L2-采购总监","L1-采购经理")))',
        f'=COUNTIFS(\'{S5}\'!$B$4:$B$123,A{rw},\'{S5}\'!$K$4:$K$123,"高风险(红线)")',
        f'=COUNTIFS(\'{S5}\'!$B$4:$B$123,A{rw},\'{S5}\'!$K$4:$K$123,"中风险")',
        f'=COUNTIFS(\'{S5}\'!$B$4:$B$123,A{rw},\'{S5}\'!$K$4:$K$123,"低风险")',
        f'=COUNTIFS(\'{S4}\'!$B$4:$B$123,A{rw},\'{S4}\'!$E$4:$E$123,"是")',
        f'=COUNTIFS(\'{S4}\'!$B$4:$B$123,A{rw},\'{S4}\'!$G$4:$G$123,"合格")',
        f'=COUNTIFS(\'{S4}\'!$B$4:$B$123,A{rw},\'{S4}\'!$G$4:$G$123,"缺失待补")',
        f'=COUNTIFS(\'{S4}\'!$B$4:$B$123,A{rw},\'{S4}\'!$G$4:$G$123,"失效退回")',
        f"=IF(OR(Y{rw}>=1,Z{rw}>=3),1,0)",
        f'=IF(OR(H{rw}="是",G{rw}="高风险/待准入",I{rw}<3),1,0)',
        f'=IF(OR(R{rw}>0.05,V{rw}="预算赤字"),1,0)',
        f"=MIN(4,W{rw}+AF{rw}+AG{rw}+AH{rw})",
        f'=IF(AI{rw}=4,"L4-CEO",IF(AI{rw}=3,"L3-供应链VP",IF(AI{rw}=2,"L2-采购总监","L1-采购经理")))',
        f'=IF(AI{rw}>W{rw},"是","否")',
        f"=IF(AI{rw}=4,10,IF(AI{rw}=3,7,IF(AI{rw}=2,4,2)))",
        f'=IF(OR(Y{rw}>=1,Z{rw}>=3,AE{rw}>=1,R{rw}>0.05,V{rw}="预算赤字"),"退回整改（禁止提交）",IF(AD{rw}>=1,"补材暂缓提交",IF(OR(Y{rw}+Z{rw}+AA{rw}>=1,AF{rw}+AG{rw}+AH{rw}>=1),"有条件提交审批（须同步整改/会签）","直接准予提交审批")))',
        f'=IF(AI{rw}=4,"供应链VP → 财务总监+法务VP会签 → CEO终审",IF(AI{rw}=3,"采购总监 → 财务总监+法务负责人会签 → 供应链VP终审",IF(AI{rw}=2,"采购专员 → 采购经理 → 采购总监终审（财务BP复核）","采购专员提报 → 采购经理终审")))',
    ])
s2_rows.append([
    "合计", "12份待批合同", "12PR", "5大池", "全品类", "12供应商", "—",
    '=COUNTIF(H4:H15,"是")&"独家"', "—", "CNY/USD/EUR",
    "—", "—", "—", "—", "—", "=SUM(P4:P15)", "=SUM(Q4:Q15)", "=(P16-Q16)/Q16",
    "—", "—", "—", '=COUNTIF(V4:V15,"预算赤字")&"超支"', "—", "—",
    "=SUM(Y4:Y15)", "=SUM(Z4:Z15)", "=SUM(AA4:AA15)", "=SUM(AB4:AB15)", "=SUM(AC4:AC15)", "=SUM(AD4:AD15)", "=SUM(AE4:AE15)",
    "=SUM(AF4:AF15)", "=SUM(AG4:AG15)", "=SUM(AH4:AH15)", "—", "—", '=COUNTIF(AK4:AK15,"是")&"升级"',
    "=AVERAGE(AL4:AL15)", '=COUNTIF(AM4:AM15,"直接准予提交审批")&"直批/"&COUNTIF(AM4:AM15,"有条件*")&"条件/"&COUNTIF(AM4:AM15,"补材*")&"补材/"&COUNTIF(AM4:AM15,"退回*")&"退回"', "—"
])
put_table(ws_s2, 3, s2_hdr, s2_rows,
          fmts={11: "#,##0.00", 12: "#,##0.00", 13: "#,##0.00", 14: "#,##0.00", 15: "0.00",
                16: "#,##0.00", 17: "#,##0.00", 18: "0.00%", 19: "#,##0.00", 20: "#,##0.00", 21: "#,##0.00", 38: "0.0"},
          widths=[14, 34, 13, 10, 14, 10, 15, 11, 9, 8, 14, 12, 12, 14, 7, 16, 15, 10,
                  14, 15, 14, 11, 9, 13, 9, 8, 8, 9, 9, 9, 9, 9, 9, 9, 9, 13, 9, 11, 28, 36],
          total_last=True)

# --- 写 Sheet 4: 材料完整性核查明细 (rows 4..123 data, 120 rows; M01-M10汇总 rows 127..137) ---
# 引用 Sheet 2 的 AI(最终层级值), AF+AG+AH(升级数), Y+Z+AA(偏离总数), J(原币种), E(品类安全属性) — 严格无环！
write_title(ws_s4, f"12份待批合同 M01~M10 审批材料完整性核查明细（120项 · 基准日{ASOF}）", 10)
put_note(ws_s4, 2, "口径：是否必交由公式动态引用审批路由表中合同最终层级(Final_Tier)、升级触发数、条款偏离数与品类属性；豁免项不计入缺口。")
s4_hdr = ["记录ID", "合同编号", "材料编号", "材料名称", "是否必交", "提交状态原始值", "核查判定", "核验详情与异常说明", "经办责任人", "预计补交/重办日"]
s4_rows = []
for idx, r in enumerate(MAT_ROWS):
    rw = 4 + idx
    # 用 VLOOKUP 引用 Sheet2 (A4:AN15) 列号：
    # E=5(cat_attr), J=10(ccy), Y=25, Z=26, AA=27, AF=32, AG=33, AH=34, AI=35
    v_ccy = f"VLOOKUP(B{rw},'{S2}'!$A$4:$AN$15,10,FALSE)"
    v_cat = f"VLOOKUP(B{rw},'{S2}'!$A$4:$AN$15,5,FALSE)"
    v_dev = f"(VLOOKUP(B{rw},'{S2}'!$A$4:$AN$15,25,FALSE)+VLOOKUP(B{rw},'{S2}'!$A$4:$AN$15,26,FALSE)+VLOOKUP(B{rw},'{S2}'!$A$4:$AN$15,27,FALSE))"
    v_esc = f"(VLOOKUP(B{rw},'{S2}'!$A$4:$AN$15,32,FALSE)+VLOOKUP(B{rw},'{S2}'!$A$4:$AN$15,33,FALSE)+VLOOKUP(B{rw},'{S2}'!$A$4:$AN$15,34,FALSE))"
    v_fin = f"VLOOKUP(B{rw},'{S2}'!$A$4:$AN$15,35,FALSE)"
    req_formula = (
        f'=IF(OR(C{rw}="M01",C{rw}="M02",C{rw}="M03",C{rw}="M04",C{rw}="M05",C{rw}="M06",C{rw}="M07"),"是",'
        f'IF(C{rw}="M08",IF(OR({v_ccy}<>"CNY",AND({v_cat}<>"消耗品",{v_cat}<>"成熟常规玩具")),"是","否"),'
        f'IF(C{rw}="M09",IF(OR({v_fin}>=2,{v_dev}>=1),"是","否"),'
        f'IF(C{rw}="M10",IF(OR({v_fin}>=3,{v_esc}>=1),"是","否"),"是"))))'
    )
    judge_formula = f'=IF(E{rw}="否","无需提交(豁免)",IF(F{rw}="已提交有效","合格",IF(F{rw}="未提交缺交","缺失待补","失效退回")))'
    s4_rows.append([
        r["rec_id"], r["ct_id"], r["m_id"], r["m_name"],
        req_formula, r["raw_status"], judge_formula, r["note"], r["owner"], r["eta"]
    ])
r4_end = put_table(ws_s4, 3, s4_hdr, s4_rows,
                   widths=[9, 14, 9, 32, 10, 14, 15, 46, 12, 16])

ws_s4.cell(row=r4_end + 2, column=1, value="按材料维度 M01~M10 完整性统计汇总").font = SECT_FONT
m_hdr = ["材料编号", "材料名称", "总核查合同", "必交合同数", "豁免合同数", "合格数", "缺失待补数", "失效退回数", "必交齐套率"]
m_rows = []
for idx, m in enumerate(MATERIALS_DEF):
    rw = r4_end + 4 + idx
    m_rows.append([
        m[0], m[1],
        f"=COUNTIF($C$4:$C$123,A{rw})",
        f'=COUNTIFS($C$4:$C$123,A{rw},$E$4:$E$123,"是")',
        f'=COUNTIFS($C$4:$C$123,A{rw},$E$4:$E$123,"否")',
        f'=COUNTIFS($C$4:$C$123,A{rw},$G$4:$G$123,"合格")',
        f'=COUNTIFS($C$4:$C$123,A{rw},$G$4:$G$123,"缺失待补")',
        f'=COUNTIFS($C$4:$C$123,A{rw},$G$4:$G$123,"失效退回")',
        f"=F{rw}/D{rw}",
    ])
m_top = r4_end + 4
m_bot = m_top + 9
m_rows.append([
    "合计", "M01~M10全量",
    f"=SUM(C{m_top}:C{m_bot})", f"=SUM(D{m_top}:D{m_bot})", f"=SUM(E{m_top}:E{m_bot})",
    f"=SUM(F{m_top}:F{m_bot})", f"=SUM(G{m_top}:G{m_bot})", f"=SUM(H{m_top}:H{m_bot})",
    f"=F{m_bot+1}/D{m_bot+1}",
])
put_table(ws_s4, r4_end + 3, m_hdr, m_rows, fmts={9: "0.0%"}, total_last=True)

# --- 补完 Sheet 6 下半部分：12份合同整改与呈批行动优先级队列 ---
ACT_LIST = sorted(CT_LIST, key=lambda x: (x["pri_rank"], -x["final_num"], -x["tot_cny"], x["ct_id"]))
r6_act_start = r6_pool_end + 2
ws_s6.cell(row=r6_act_start, column=1, value="二、12份待批采购合同审批呈报与整改行动优先级队列（按梯队→层级→CNY金额降序）").font = SECT_FONT
s6_act_hdr = ["行动顺序", "执行梯队", "合同编号", "原币种", "合同CNY总额(引用)", "最终审批层级(引用)", "审批提交结论(引用)", "前置阻塞与整改清单明细", "责任经办人"]
s6_act_rows = []
for idx, c in enumerate(ACT_LIST, 1):
    ct_ref = f"'{S2}'!$A$4:$A$15"
    s6_act_rows.append([
        f"ACT-{idx:02d}", c["priority_tier"], c["ct_id"], c["ccy"],
        f"=SUMIFS('{S2}'!$P$4:$P$15,{ct_ref},C{r6_act_start+1+idx})",
        f"=VLOOKUP(C{r6_act_start+1+idx},'{S2}'!$A$4:$AN$15,36,FALSE)",
        f"=VLOOKUP(C{r6_act_start+1+idx},'{S2}'!$A$4:$AN$15,39,FALSE)",
        c["remedy_text"], c["submit_by"]
    ])
act_top = r6_act_start + 2
act_bot = act_top + 11
s6_act_rows.append([
    "合计", "全批次12份合同", "12份", "CNY/USD/EUR", f"=SUM(E{act_top}:E{act_bot})", "L1~L4全覆盖", "4类结论闭环", "请严格按梯队先后推进呈批与重谈整改", "供应链采购团队"
])
put_table(ws_s6, r6_act_start + 1, s6_act_hdr, s6_act_rows,
          fmts={5: "#,##0.00"},
          widths=[10, 22, 14, 10, 18, 15, 28, 68, 12],
          total_last=True)

# --- 最后写 Sheet 1: 汇总指标与结构分布看板（全部公式链接 S2~S6） ---
write_title(ws_s1, f"棉朵BloomBaby 2026 Q2 采购合同审批核验汇总看板（基准日{ASOF} · CNY统一折算）", 5)
put_note(ws_s1, 2, "口径：CNY=1.00，USD/CNY=7.10，EUR/CNY=7.80；全表指标均通过Excel公式实时汇总自各明细表。")

# 表1：核心KPI汇总
s1_kpi_hdr = ["核心指标", "数值", "占比/辅助指标", "口径与说明"]
s1_kpi_rows = [
    ["待批采购合同总数", f"=COUNTA('{S2}'!A4:A15)", "100.0%", "2026 Q2 全渠道备货批次 CT-2026Q2-01~12"],
    ["合同折算总金额(CNY)", f"='{S2}'!P16", f"=(B5-'{S2}'!Q16)/'{S2}'!Q16", "全批折算CNY总金额（含PR合计差异率）"],
    ["CNY境内合同汇总", f"=SUMIFS('{S2}'!P4:P15,'{S2}'!J4:J15,\"CNY\")", f"=COUNTIF('{S2}'!J4:J15,\"CNY\")&\"份(占\"&TEXT(B6/B5,\"0.0%\")&\")\"", "国内全渠道/体验店采购合同"],
    ["USD跨境合同折算CNY", f"=SUMIFS('{S2}'!P4:P15,'{S2}'!J4:J15,\"USD\")", f"=COUNTIF('{S2}'!J4:J15,\"USD\")&\"份(原币$\"&TEXT(SUMIFS('{S2}'!N4:N15,'{S2}'!J4:J15,\"USD\"),\"#,##0\")&\")\"", "按 USD/CNY=7.10 逐份折算"],
    ["EUR跨境合同折算CNY", f"=SUMIFS('{S2}'!P4:P15,'{S2}'!J4:J15,\"EUR\")", f"=COUNTIF('{S2}'!J4:J15,\"EUR\")&\"份(原币€\"&TEXT(SUMIFS('{S2}'!N4:N15,'{S2}'!J4:J15,\"EUR\"),\"#,##0\")&\")\"", "按 EUR/CNY=7.80 逐份折算"],
    ["触发升级路由合同数", f"=COUNTIF('{S2}'!AK4:AK15,\"是\")", f"=B9/B4", "Final_Tier > Base_Tier（ESC01/02/03触发）"],
    ["120项材料必交齐套率", f"='{S4}'!F137/'{S4}'!D137", f"=\"合格\"&'{S4}'!F137&\"/必交\"&'{S4}'!D137&\"(豁免\"&'{S4}'!E137&\")\"", "含缺失待补6项、失效退回3项"],
    ["120条条款底线偏离数", f"='{S5}'!E137", f"=\"高风险\"&'{S5}'!F137&\" / 中风险\"&'{S5}'!G137&\" / 低风险\"&'{S5}'!H137", "一致103条 + 偏离17条 = 120条"],
    ["Q2预算池赤字池数量", f"=COUNTIF('{S6}'!I4:I8,\"预算赤字(超支)\")", f"=SUMIF('{S6}'!I4:I8,\"预算赤字(超支)\",'{S6}'!H4:H8)", "POOL-03喂养电器池在CT-10处超支赤字"],
]
r1_end = put_table(ws_s1, 3, s1_kpi_hdr, s1_kpi_rows, fmts={2: "#,##0.00"}, widths=[24, 22, 34, 48])
# 修正第4行和第9/10/11/12行的非货币数字格式
ws_s1["B4"].number_format = "0"
ws_s1["C5"].number_format = "0.00%"
ws_s1["B9"].number_format = "0"
ws_s1["C9"].number_format = "0.0%"
ws_s1["B10"].number_format = "0.0%"
ws_s1["B11"].number_format = "0"
ws_s1["B12"].number_format = "0"
ws_s1["C12"].number_format = "#,##0.00"

# 表2：按最终审批层级分布
r1_t2 = r1_end + 2
ws_s1.cell(row=r1_t2, column=1, value="按最终审批层级分布（含金额基础层级 vs 升级后最终层级）").font = SECT_FONT
t2_hdr = ["审批层级", "基础层级合同数", "最终层级合同数", "最终层级CNY总额", "占全批CNY比重"]
t2_rows = []
for idx, tr in enumerate(TIER_RULES):
    rw = r1_t2 + 2 + idx
    t2_rows.append([
        tr[1],
        f"=COUNTIF('{S2}'!$X$4:$X$15,A{rw})",
        f"=COUNTIF('{S2}'!$AJ$4:$AJ$15,A{rw})",
        f"=SUMIFS('{S2}'!$P$4:$P$15,'{S2}'!$AJ$4:$AJ$15,A{rw})",
        f"=D{rw}/$D${r1_t2+6}",
    ])
t2_rows.append([
    "合计",
    f"=SUM(B{r1_t2+2}:B{r1_t2+5})",
    f"=SUM(C{r1_t2+2}:C{r1_t2+5})",
    f"=SUM(D{r1_t2+2}:D{r1_t2+5})",
    f"=SUM(E{r1_t2+2}:E{r1_t2+5})",
])
r1_t2_end = put_table(ws_s1, r1_t2 + 1, t2_hdr, t2_rows, fmts={4: "#,##0.00", 5: "0.0%"}, total_last=True)

# 表3：按审批提交结论四分类分布
r1_t3 = r1_t2_end + 2
ws_s1.cell(row=r1_t3, column=1, value="按审批提交结论四分类汇总").font = SECT_FONT
t3_hdr = ["审批提交结论", "合同份数", "占总份数比", "涉及CNY总额", "占全批CNY比重"]
conclusions = ["直接准予提交审批", "有条件提交审批（须同步整改/会签）", "补材暂缓提交", "退回整改（禁止提交）"]
t3_rows = []
for idx, conc in enumerate(conclusions):
    rw = r1_t3 + 2 + idx
    t3_rows.append([
        conc,
        f"=COUNTIF('{S2}'!$AM$4:$AM$15,A{rw})",
        f"=B{rw}/$B${r1_t3+6}",
        f"=SUMIFS('{S2}'!$P$4:$P$15,'{S2}'!$AM$4:$AM$15,A{rw})",
        f"=D{rw}/$D${r1_t3+6}",
    ])
t3_rows.append([
    "合计",
    f"=SUM(B{r1_t3+2}:B{r1_t3+5})",
    f"=SUM(C{r1_t3+2}:C{r1_t3+5})",
    f"=SUM(D{r1_t3+2}:D{r1_t3+5})",
    f"=SUM(E{r1_t3+2}:E{r1_t3+5})",
])
put_table(ws_s1, r1_t3 + 1, t3_hdr, t3_rows, fmts={3: "0.0%", 4: "#,##0.00", 5: "0.0%"}, total_last=True)

del_path = os.path.join(DEL, "2026Q2采购合同审批核验与路由报告.xlsx")
save_wb(wb_del, del_path)


# ============ 7. 独立回读验证（附件原始数值 + 交付物真实公式无断链全检） ============
def verify_from_disk():
    w1 = openpyxl.load_workbook(os.path.join(ATT, "附件01_待批采购合同台账与SKU明细.xlsx"), data_only=True)
    w2 = openpyxl.load_workbook(os.path.join(ATT, "附件02_PR申请比价资质与Q2预算表.xlsx"), data_only=True)
    w3 = openpyxl.load_workbook(os.path.join(ATT, "附件03_待审合同核心条款摘要表.xlsx"), data_only=True)
    w4 = openpyxl.load_workbook(os.path.join(ATT, "附件04_合同审批材料提交状态表.xlsx"), data_only=True)
    w5 = openpyxl.load_workbook(os.path.join(ATT, "附件05_审批规则分级路由与底线标准.xlsx"), data_only=True)
    wd = openpyxl.load_workbook(del_path, data_only=False)

    assert len(list(w1["待批合同基础台账"].iter_rows(min_row=4, values_only=True))) == 12
    assert len(list(w1["合同SKU采购明细"].iter_rows(min_row=4, values_only=True))) == 24
    assert len(list(w2["PR申请与比价记录"].iter_rows(min_row=4, values_only=True))) == 12
    assert len(list(w2["供应商准入与资质档案"].iter_rows(min_row=4, values_only=True))) == 12
    assert len(list(w2["2026Q2品类预算池"].iter_rows(min_row=4, values_only=True))) == 5
    assert len(list(w3["合同核心条款明细"].iter_rows(min_row=4, values_only=True))) == 120
    assert len(list(w4["材料提交状态明细"].iter_rows(min_row=4, values_only=True))) == 120
    assert len(list(w5["底线条款BL01-BL10标准"].iter_rows(min_row=4, values_only=True))) == 10

    # 从磁盘回读附件01 SKU行、运费、保险复算12份CNY总额并比对内存计算
    sku_disk = defaultdict(Decimal)
    for row in w1["合同SKU采购明细"].iter_rows(min_row=4, values_only=True):
        sku_disk[row[1]] += d2(Decimal(str(row[7])) * Decimal(str(row[8])))
    for row in w1["待批合同基础台账"].iter_rows(min_row=4, values_only=True):
        cid, ccy, fr, ins = row[0], row[12], Decimal(str(row[13])), Decimal(str(row[14]))
        tot_orig = d2(sku_disk[cid] + fr + ins)
        tot_cny = f2(tot_orig * FX_RATES[ccy])
        mem_c = next(x for x in CT_LIST if x["ct_id"] == cid)
        assert tot_cny == mem_c["tot_cny"], f"{cid} disk CNY mismatch {tot_cny} != {mem_c['tot_cny']}"

    # 验证交付物各Sheet均包含真实Excel公式且无外部断链或错误标记
    formula_cnt = 0
    for sname in wd.sheetnames:
        ws = wd[sname]
        for row in ws.iter_rows(values_only=True):
            for val in row:
                if isinstance(val, str) and val.startswith("="):
                    assert ".xlsx]" not in val, f"External link in {sname}: {val}"
                    assert "#REF!" not in val and "#NAME?" not in val, f"Error token in {sname}: {val}"
                    formula_cnt += 1
    assert formula_cnt >= 600, f"Too few Excel formulas: {formula_cnt}"

    for p in [os.path.join(ATT, fn) for fn in os.listdir(ATT)] + [del_path]:
        sz = os.path.getsize(p)
        assert sz >= 3000, f"File too small ({sz}B): {p}"
    return formula_cnt


FORMULA_COUNT = verify_from_disk()


# ============ 8. 输出 stats.json ============
total_cny = sum2(c["tot_cny"] for c in CT_LIST)
total_pr_cny = sum2(c["pr_cny"] for c in CT_LIST)
total_qty = sum(s["qty"] for s in sku_rows_computed)

ccy_summary = {}
for ccy in ("CNY", "USD", "EUR"):
    sub = [c for c in CT_LIST if c["ccy"] == ccy]
    cny_sub = sum2(c["tot_cny"] for c in sub)
    ccy_summary[ccy] = {
        "count": len(sub),
        "orig_sum": sum2(c["tot_orig"] for c in sub),
        "cny_sum": cny_sub,
        "cny_share_pct": round(cny_sub / total_cny * 100, 1),
    }

base_tier_counts = Counter(c["base_label"] for c in CT_LIST)
final_tier_counts = Counter(c["final_label"] for c in CT_LIST)
final_tier_cny = {
    lbl: sum2(c["tot_cny"] for c in CT_LIST if c["final_label"] == lbl)
    for lbl in ["L1-采购经理", "L2-采购总监", "L3-供应链VP", "L4-CEO"]
}
conc_counts = Counter(c["conclusion"] for c in CT_LIST)
conc_cny = {
    k: sum2(c["tot_cny"] for c in CT_LIST if c["conclusion"] == k)
    for k in ["直接准予提交审批", "有条件提交审批（须同步整改/会签）", "补材暂缓提交", "退回整改（禁止提交）"]
}

mat_mand_total = sum(c["mat_mand"] for c in CT_LIST)
mat_ok_total = sum(c["mat_ok"] for c in CT_LIST)
mat_miss_total = sum(c["mat_miss"] for c in CT_LIST)
mat_inv_total = sum(c["mat_inv"] for c in CT_LIST)
mat_ex_total = sum(c["mat_ex"] for c in CT_LIST)

hi_total = sum(c["hi_cnt"] for c in CT_LIST)
med_total = sum(c["med_cnt"] for c in CT_LIST)
low_total = sum(c["low_cnt"] for c in CT_LIST)
dev_total = sum(c["dev_cnt"] for c in CT_LIST)
ok_clause_total = len(CLAUSE_ROWS) - dev_total

stats = {
    "scenario": {
        "brand": "棉朵BloomBaby",
        "asof": ASOF,
        "batch": "2026 Q2 全渠道备货批次",
        "contracts_total": len(CT_LIST),
        "sku_lines_total": len(sku_rows_computed),
        "total_sku_qty": total_qty,
        "material_checks_total": len(MAT_ROWS),
        "clause_checks_total": len(CLAUSE_ROWS),
        "fx_rates": {"CNY": 1.00, "USD": 7.10, "EUR": 7.80},
        "deliverable_formulas": FORMULA_COUNT,
    },
    "totals": {
        "total_cny": total_cny,
        "total_pr_cny": total_pr_cny,
        "pr_diff_cny": f2(Decimal(str(total_cny)) - Decimal(str(total_pr_cny))),
        "pr_diff_pct": round((total_cny - total_pr_cny) / total_pr_cny * 100, 2),
        "by_currency": ccy_summary,
    },
    "routing": {
        "base_tier_counts": dict(base_tier_counts),
        "final_tier_counts": dict(final_tier_counts),
        "final_tier_cny": final_tier_cny,
        "escalated_count": sum(1 for c in CT_LIST if c["upgraded"]),
        "escalated_contracts": [
            {"ct_id": c["ct_id"], "base": c["base_label"], "final": c["final_label"],
             "esc_01": c["esc_01"], "esc_02": c["esc_02"], "esc_03": c["esc_03"], "cny": c["tot_cny"]}
            for c in CT_LIST if c["upgraded"]
        ],
        "esc_trigger_counts": {
            "ESC-01": sum(c["esc_01"] for c in CT_LIST),
            "ESC-02": sum(c["esc_02"] for c in CT_LIST),
            "ESC-03": sum(c["esc_03"] for c in CT_LIST),
        },
        "avg_sla_days": round(sum(c["sla_days"] for c in CT_LIST) / len(CT_LIST), 1),
    },
    "materials": {
        "total_slots": len(MAT_ROWS),
        "mandatory": mat_mand_total,
        "exempt": mat_ex_total,
        "valid_ok": mat_ok_total,
        "missing": mat_miss_total,
        "invalid": mat_inv_total,
        "pass_rate_pct": round(mat_ok_total / mat_mand_total * 100, 1),
        "exceptions": [
            {"rec_id": m["rec_id"], "ct_id": m["ct_id"], "m_id": m["m_id"], "m_name": m["m_name"],
             "judge": m["judge"], "note": m["note"], "eta": m["eta"]}
            for m in MAT_ROWS if m["judge"] in ("缺失待补", "失效退回")
        ],
    },
    "clauses": {
        "total_clauses": len(CLAUSE_ROWS),
        "consistent": ok_clause_total,
        "deviations_total": dev_total,
        "high_risk": hi_total,
        "medium_risk": med_total,
        "low_risk": low_total,
        "deviations_detail": [
            {"rec_id": c["rec_id"], "ct_id": c["ct_id"], "cl_no": c["cl_no"], "bl_id": c["bl_id"],
             "risk": c["risk"], "summary": c["summary"]}
            for c in CLAUSE_ROWS if c["verdict"] == "偏离"
        ],
    },
    "verdicts": {
        "counts": dict(conc_counts),
        "cny_sums": conc_cny,
        "cny_shares_pct": {k: round(v / total_cny * 100, 1) for k, v in conc_cny.items()},
    },
    "budget_pools": POOL_SUM,
    "contracts": CT_LIST,
    "action_queue": [
        {"act_id": f"ACT-{i:02d}", "priority_tier": c["priority_tier"], "ct_id": c["ct_id"],
         "final_label": c["final_label"], "conclusion": c["conclusion"], "tot_cny": c["tot_cny"],
         "sla_days": c["sla_days"], "remedy_text": c["remedy_text"]}
        for i, c in enumerate(ACT_LIST, 1)
    ],
}

stats_path = os.path.join(TMP, "stats.json")
with open(stats_path, "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("Generated attachments:", sorted(os.listdir(ATT)))
print("Generated deliverables:", sorted(os.listdir(DEL)))
print(f"Formulas verified in deliverable: {FORMULA_COUNT}")
print(f"Total 12 contracts CNY: ¥{total_cny:,.2f} (PR: ¥{total_pr_cny:,.2f}, diff: {stats['totals']['pr_diff_pct']:+.2f}%)")
print(f"Currency split: CNY={ccy_summary['CNY']}, USD={ccy_summary['USD']}, EUR={ccy_summary['EUR']}")
print(f"Final Tier counts: {dict(final_tier_counts)} | Escalated: {stats['routing']['escalated_count']}")
print(f"Materials (120): mandatory={mat_mand_total}, exempt={mat_ex_total}, ok={mat_ok_total}, miss={mat_miss_total}, invalid={mat_inv_total} ({stats['materials']['pass_rate_pct']}%)")
print(f"Clauses (120): ok={ok_clause_total}, dev={dev_total} (high={hi_total}, med={med_total}, low={low_total})")
print(f"Verdicts: {dict(conc_counts)}")
for p in POOL_SUM:
    print(f"  {p['pool_id']} {p['pool_name']}: avail_before=¥{p['avail_before_cny']:,.2f}, batch=¥{p['batch_cny']:,.2f}, after=¥{p['avail_after_cny']:,.2f} [{p['status']}]")
