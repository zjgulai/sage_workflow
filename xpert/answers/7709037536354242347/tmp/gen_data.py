#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037536354242347 指标体系与经营看板工作流 > 发布指标口径版本（P1，meta_hit=true）
场景：棉朵BloomBaby《跨境多币种财务与履约指标字典 v2.5》版本发布管控
  - USD主口径 + EUR/CNY=7.80、MXN/CNY=0.41、USD/CNY=7.10折算基准
  - 计划生效窗口：2026-01-01 00:00 UTC-0（双轨期2025-12-01~12-31，观察期2026-01-01~01-31，旧口径历史保留至2026-06-30）
  - 6项核心口径升级（UPG-01~06）：
      UPG-01 FBA长期仓储与移除费归属
      UPG-02 拉美MX/欧盟IOSS税费扣除
      UPG-03 TikTok Shop达人佣金计入贡献毛利
      UPG-04 跨境退货净冲减时点对齐
      UPG-05 外币汇兑损益重估
      UPG-06 海外仓履约单均成本口径
  - 与 T5（国内新零售与会员私域指标字典 v3.0，CNY口径，7项国内变更）彻底区隔。
产出：attachments 5份xlsx + deliverables 1份xlsx（7个sheet）+ tmp/stats.json
所有数字均由本脚本从原始明细底表逐行计算生成，确保100%可独立复算。
"""
import json
import os
import sys
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from xlsx_common import style_header, autowidth, wrap_all

TID = "7709037536354242347"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)


def r2(val):
    return float(Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def r4(val):
    return float(Decimal(str(val)).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP))


def d_sum(vals):
    total = sum((Decimal(str(v)) for v in vals), Decimal("0"))
    return float(total.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


# ============ 样式助手 ============
TITLE_FONT = Font(bold=True, size=13, color="1F3864")
NOTE_FONT = Font(italic=True, size=9, color="444444")
SECT_FONT = Font(bold=True, size=11, color="1F3864")
TOTAL_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FONT = Font(bold=True)
THIN = Side(style="thin", color="D0D7DE")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")


def add_title(ws, row, text, ncol=10):
    ws.cell(row=row, column=1, value=text).font = TITLE_FONT
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)
    ws.row_dimensions[row].height = 24
    return row + 1


def add_note(ws, row, text, ncol=10):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = WRAP
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)
    ws.row_dimensions[row].height = 22
    return row + 1


def put_table(ws, start_row, headers, rows, fmts=None, widths=None, bold_last=False):
    fmts = fmts or {}
    ncol = len(headers)
    for ci, h in enumerate(headers, 1):
        ws.cell(row=start_row, column=ci, value=h)
    style_header(ws, start_row, ncol)
    ws.row_dimensions[start_row].height = 28

    for ri, r in enumerate(rows, start_row + 1):
        is_last = bold_last and (ri == start_row + len(rows))
        for ci, val in enumerate(r, 1):
            c = ws.cell(row=ri, column=ci, value=val)
            c.border = BORDER
            c.alignment = WRAP
            if ci in fmts and isinstance(val, (int, float)):
                c.number_format = fmts[ci]
            if is_last:
                c.fill = TOTAL_FILL
                c.font = TOTAL_FONT
    if widths:
        autowidth(ws, widths)
    for ci in range(1, ncol + 1):
        ws.cell(row=start_row, column=ci).border = BORDER
    return start_row + len(rows) + 1


# ============ 核心汇率与规则常量 ============
FX_CNY = {"USD": Decimal("7.10"), "EUR": Decimal("7.80"), "MXN": Decimal("0.41")}
FX_OLD_USD = {"USD": Decimal("1.0000"), "EUR": Decimal("1.0850"), "MXN": Decimal("0.0595")}
TAX_RATE = {
    "Amazon US": Decimal("0.00"),
    "Amazon DE": Decimal("0.19"),        # 欧盟 IOSS VAT 19%
    "Shopify独立站": Decimal("0.00"),
    "TikTok Shop US": Decimal("0.00"),
    "Mercado Libre MX": Decimal("0.16"), # 墨西哥平台代扣 IVA 16%
}
WAREHOUSE_MAP = {
    "Amazon US": "FBA美西/美东仓",
    "Amazon DE": "FBA德国仓",
    "Shopify独立站": "US-West/East 3PL",
    "TikTok Shop US": "US-East 3PL",
    "Mercado Libre MX": "MX-3PL墨西哥海外仓",
}
CHANNEL_CCY = {
    "Amazon US": "USD",
    "Amazon DE": "EUR",
    "Shopify独立站": "USD",
    "TikTok Shop US": "USD",
    "Mercado Libre MX": "MXN",
}


def conv_old_usd(orig_amt, ccy):
    val = Decimal(str(orig_amt)) * FX_OLD_USD[ccy]
    return float(val.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def conv_new_usd(orig_amt, ccy):
    val = Decimal(str(orig_amt)) * FX_CNY[ccy] / FX_CNY["USD"]
    return float(val.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def to_cny(usd_amt):
    val = Decimal(str(usd_amt)) * FX_CNY["USD"]
    return float(val.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


# ============ 1. 现行指标字典 v2.4（附件01，12项） ============
METRICS_V24 = [
    ["M-CB-REV-01", "跨境净营业收入", "收入域", "含税/部分扣税口径：扣减发起日退货，EUR/MXN按旧静态汇率折算USD",
     "Σ(原币毛销-发起日退货)×旧静态汇率", "USD主口径（旧静态）", "下单日当地时区", "海外运营总监", "BI架构师", "口径修订", "UPG-02, UPG-04, UPG-05"],
    ["M-CB-GPM-01", "跨境毛利率", "盈利域", "仅扣减基础采购及头程COGS，未含FBA长仓移除费及MX清关关税，分母为旧净收入",
     "(旧净收入-基础COGS)/旧净收入", "USD", "月度结账", "财务分析经理", "数据治理专员", "口径修订", "UPG-01, UPG-02, UPG-04, UPG-05"],
    ["M-CB-CM-01", "跨境贡献利润率", "盈利域", "毛利扣减平台佣金、站内广告及尾程派送费；未含达人佣金、长仓费、海外仓全口径及汇兑重估",
     "(旧毛利-佣金-广告-尾程)/旧净收入", "USD", "月度结账", "财务分析经理", "经营分析经理", "口径修订", "UPG-01~UPG-06"],
    ["M-CB-FUL-01", "海外仓履约单均成本", "履约域", "仅统计尾程面单运费÷含拆单包裹出库量（原指标M-CB-FUL-00口径）",
     "尾程派送费USD/出库包裹面单数", "USD/单", "按出库单日", "海外仓储主管", "BI工程师", "口径重构(旧M-CB-FUL-00废止)", "UPG-06"],
    ["M-CB-RET-01", "跨境净退货率", "售后域", "按客户申请退款日或退回质检入库月混合确认，月末在途退货跨月递延",
     "发起/入库确认退货额/毛销售额", "USD", "混合时区", "海外客服主管", "数据工程师", "口径修订(对齐UTC-0结算)", "UPG-04"],
    ["M-CB-FX-01", "外币汇兑损益重估", "财务域", "按上月末静态汇率记账，月末不计提未结汇敞口重估，仅年末调账",
     "年末手工调账（月度=0）", "USD/CNY", "年度调账", "跨境财务经理", "财务分析师", "口径升级", "UPG-05"],
    ["M-CB-TAX-01", "跨境合规税费净额", "财税域", "v2.4暂估税费，Amazon DE含19% IOSS VAT未全扣，MX 16% IVA与关税混挂往来",
     "账面暂估税额（不穿透订单）", "USD/EUR/MXN", "月度申报", "税务合规经理", "数据治理专员", "废止重整并入", "UPG-02"],
    ["M-CB-MKT-02", "达人分销佣金费用", "营销域", "TikTok Shop达人佣金与付费寄样费列支品牌期间营销费用，不入单店贡献毛利",
     "列支期间市场费用（表外）", "USD", "按达人结算单", "社媒增长经理", "BI工程师", "归属重分类", "UPG-03"],
    ["M-CB-INV-03", "FBA库龄与移除费", "库存域", "FBA>180天长期仓储费及不可售移除弃置费计入管理费用，不扣减商品毛利",
     "列支期间管理费用（表外）", "USD/EUR", "按Amazon账单月", "供应链总监", "数据治理专员", "归属重分类(并增M-CB-LTSF-02)", "UPG-01"],
    ["M-CB-ACOS-01", "站内广告ACoS", "营销域", "站内付费广告花费÷广告归因销售额",
     "站内广告花费/广告归因GMV", "USD", "UTC-0日切", "投放运营经理", "BI工程师", "沿用无变更", "—"],
    ["M-CB-DOH-01", "海外仓可售天数DOH", "库存域", "海外仓月末可用库存件数÷近30天日均出库件数",
     "可用库存件数/30天日均出库", "天", "UTC-0日切", "供应链计划主管", "BI工程师", "沿用无变更", "—"],
    ["M-CB-CVR-01", "独立站会话转化率", "流量域", "Shopify独立站支付订单数÷独立站有效访问会话数",
     "支付订单数/有效会话数", "%", "UTC-0日切", "独立站运营经理", "数据产品经理", "沿用无变更", "—"],
]

HISTORY_VERSIONS = [
    ["v2.0", "2024-07-01", "初版建立Amazon US/Shopify基础跨境指标集", "指标治理委员会", "已归档"],
    ["v2.2", "2025-01-01", "新增TikTok Shop US与Mercado Libre MX站点及广告ROAS口径", "指标治理委员会", "已归档"],
    ["v2.4", "2025-07-01", "补充欧洲Amazon DE上线初期暂估指标与静态汇率基准", "指标治理委员会", "现行有效(至2025-12-31)"],
    ["v2.5", "2026-01-01(拟)", "实施UPG-01~06跨境财务与履约口径全面对齐，废止M-CB-FUL-00/旧M-CB-TAX-01并新增M-CB-LTSF-02", "指标治理委员会+CFO联签", "待发布(双轨2025-12)"],
]

# ============ 2. 口径变更申请与决议（附件02，UPG-01~06） ============
UPGRADES = [
    ["UPG-01", "FBA长期仓储与移除费归属", "归属重分类+新增监控子指标", "M-CB-GPM-01, M-CB-INV-03, M-CB-CM-01, 新增M-CB-LTSF-02",
     "旧表外管理费归属方式(保留查询至2026-06-30)", "海外财务部+供应链中心",
     "Amazon US/DE >180天FBA长期仓储费(LTSF)与不可售移除弃置费挂管理费用，导致旺季前冗余库存高毛利幻觉",
     "FBA >180天LTSF与移除费全部重分类计入商品COGS端扣减毛利及贡献利润；同步新增M-CB-LTSF-02监控其占净收入比",
     "7/7 全票通过", "盈利域/库存域"],
    ["UPG-02", "拉美MX/欧盟IOSS税费扣除", "口径修订+废止重整", "M-CB-REV-01, M-CB-TAX-01, M-CB-GPM-01, M-CB-CM-01",
     "旧M-CB-TAX-01暂估口径(保留查询至2026-06-30)", "跨境财税组",
     "Amazon DE含19% IOSS VAT未穿透剔除，Mercado Libre MX含16% IVA且进口关税挂往来未进COGS，虚增拉美欧洲毛利",
     "Amazon DE按含税/1.19剔除19% IOSS VAT；Mercado Libre MX按含税/1.16剔除16% IVA并将清关关税全额计入COGS",
     "7/7 全票通过", "收入域/财税域"],
    ["UPG-03", "TikTok Shop达人佣金计入贡献毛利", "归属重分类", "M-CB-MKT-02, M-CB-CM-01",
     "旧表外品牌营销费用列支(保留对比至2026-06-30)", "海外运营中心+财务分析",
     "TTS US达人带货佣金与付费寄样费列支品牌市场费，致使TTS单店贡献利润率表面虚高10pp+，误导放量预算",
     "TikTok Shop达人佣金及付费寄样分佣全部纳入变动销售费用，直接扣减贡献毛利（影响贡献利润率，不改毛利率）",
     "7/7 全票通过", "营销域/盈利域"],
    ["UPG-04", "跨境退货净冲减时点对齐", "口径修订", "M-CB-RET-01, M-CB-REV-01, M-CB-GPM-01, M-CB-CM-01",
     "旧混合申请/入库时点口径(保留查询至2026-06-30)", "海外客服+财务总账",
     "月末在途退货及部分平台延迟结算退货跨期确认，导致10月大促前夜退货低估、收入虚增，且未扣减不可二次销售残值",
     "全渠道统一按UTC-0平台退款结算确认月冲减净收入，同步仅冲回经质检确认可二次销售部分的商品COGS",
     "7/7 全票通过", "售后域/收入域"],
    ["UPG-05", "外币汇兑损益重估", "口径升级", "M-CB-FX-01, M-CB-REV-01, M-CB-GPM-01, M-CB-CM-01",
     "旧静态汇率年末调账口径(保留查询至2026-06-30)", "跨境资金与财务部",
     "EUR/MXN仍沿用Q2静态牌价且月度不重估未结汇应收应付敞口，MXN贬值风险被掩盖至年末集中暴露",
     "统一按CNY锚定基准交叉折算USD（USD/CNY=7.10, EUR/CNY=7.80, MXN/CNY=0.41），且月末对未结汇敞口计提汇兑损益入贡献利润",
     "7/7 全票通过", "财务域/全多币种站点"],
    ["UPG-06", "海外仓履约单均成本口径", "口径重构+旧子口径废止", "M-CB-FUL-01, M-CB-CM-01",
     "M-CB-FUL-00(仅尾程面单单均成本，废止保留至2026-06-30)", "海外仓网运营+财务",
     "旧单均履约成本仅含尾程派送面单，漏计海外仓入库上架、常规库内拣选存储、逆向退件处理费，且分母含拆单重复包裹",
     "新口径=全链路履约成本(尾程+入库上架+常规仓储操作+逆向退件处置)÷去重有效履约出库单量，差额计入贡献利润",
     "7/7 全票通过", "履约域/盈利域"],
]

APPROVAL_CHAIN = [
    ["1", "变更提案发起", "2025-11-05", "跨境财务组 & 海外供应链中心", "已完成", "提交UPG-01~06业务痛点与双轨试算样本"],
    ["2", "数据治理初审", "2025-11-11", "数据治理专员 & 指标治理专员", "已完成", "校验指标编码连续性、公式无歧义及UTC-0截账规范"],
    ["3", "委员会评审投票", "2025-11-18", "指标治理委员会（7名委员）", "已通过(7/7)", "决议编号RES-CB-2025-1118，明确2026-01-01生效"],
    ["4", "高管联合签批", "2025-11-24", "CFO & 海外运营VP", "已完成", "批准Q3测算偏差披露及对外单口径强制执行条款"],
    ["5", "双轨冻结与发布", "2025-11-28", "数据产品经理 & BI架构师", "待执行(按计划)", "上线v2.5影子视图，向5大时区消费方发迁移通知"],
    ["6", "Go/No-Go终审门禁", "2025-12-24", "指标治理委员会+双轨联席组", "待核验(条件门禁)", "须核验4项阻塞清零与回滚压测报告通过后方可元旦切流"],
]

# ============ 3. Q3 历史原始数据（附件03，2025-08 ~ 2025-10 × 5 渠道） ============
# 字段：(month, ch, gross_sales_orig, old_ret_orig, new_ret_orig, base_cogs_usd,
#        upg01_fba_ltsf_orig, upg02_mx_duty_orig, upg04_ret_cogs_recov_usd,
#        plat_comm_usd, ad_spend_usd, upg03_tt_creator_usd,
#        old_orders, new_valid_orders,
#        ful_last_mile_orig, ful_inbound_orig, ful_storage_ops_orig, ful_reverse_orig)
RAW_MONTHLY = [
    # 2025-08 (旺季前平稳期，MXN微幅波动，FBA长仓较低)
    ("2025-08", "Amazon US", 268000.00, 14200.00, 15800.00, 118500.00,
     3600.00, 0.00, 420.00, 38070.00, 31200.00, 0.00,
     5420, 5210, 25600.00, 3100.00, 5400.00, 1850.00),
    ("2025-08", "Amazon DE", 156000.00, 8100.00, 9700.00, 61200.00,
     2450.00, 0.00, 380.00, 21100.00, 16800.00, 0.00,
     2890, 2760, 13400.00, 1720.00, 2980.00, 1080.00),
    ("2025-08", "Shopify独立站", 118000.00, 4800.00, 5500.00, 47800.00,
     0.00, 0.00, 190.00, 3450.00, 24600.00, 0.00,
     2050, 1980, 11800.00, 1450.00, 2600.00, 740.00),
    ("2025-08", "TikTok Shop US", 96000.00, 5100.00, 6300.00, 40500.00,
     0.00, 0.00, 240.00, 5450.00, 18200.00, 10800.00,
     2680, 2590, 11200.00, 1320.00, 2150.00, 890.00),
    ("2025-08", "Mercado Libre MX", 1740000.00, 82000.00, 104000.00, 41200.00,
     0.00, 69500.00, 210.00, 14600.00, 9200.00, 0.00,
     2450, 2320, 132000.00, 16800.00, 29500.00, 11500.00),

    # 2025-09 (秋季换季铺货，TTS放量达人佣金上升，FBA长仓与移除开始抬头)
    ("2025-09", "Amazon US", 285000.00, 15100.00, 17900.00, 126200.00,
     5400.00, 0.00, 710.00, 40480.00, 34100.00, 0.00,
     5780, 5530, 27400.00, 3450.00, 6100.00, 2150.00),
    ("2025-09", "Amazon DE", 172000.00, 9200.00, 11800.00, 67500.00,
     3900.00, 0.00, 640.00, 23200.00, 18900.00, 0.00,
     3180, 3010, 14900.00, 1950.00, 3550.00, 1360.00),
    ("2025-09", "Shopify独立站", 126000.00, 5200.00, 6400.00, 51100.00,
     0.00, 0.00, 310.00, 3680.00, 26500.00, 0.00,
     2190, 2110, 12650.00, 1620.00, 2900.00, 880.00),
    ("2025-09", "TikTok Shop US", 118000.00, 6400.00, 8600.00, 49600.00,
     0.00, 0.00, 410.00, 6680.00, 22400.00, 14600.00,
     3290, 3150, 13900.00, 1680.00, 2780.00, 1180.00),
    ("2025-09", "Mercado Libre MX", 1920000.00, 94000.00, 128000.00, 45400.00,
     0.00, 78200.00, 330.00, 16100.00, 10500.00, 0.00,
     2710, 2540, 148000.00, 19200.00, 34600.00, 14200.00),

    # 2025-10 (Q4仓储费率上调+黑五备货超180天清库移除+月末在途退货与TTS达人冲刺，口径波动最大月)
    ("2025-10", "Amazon US", 312000.00, 16800.00, 22400.00, 138400.00,
     11200.00, 0.00, 1420.00, 44280.00, 39800.00, 0.00,
     6350, 6020, 30400.00, 4120.00, 8250.00, 2890.00),
    ("2025-10", "Amazon DE", 189000.00, 10500.00, 15200.00, 74200.00,
     7600.00, 0.00, 1180.00, 25450.00, 21600.00, 0.00,
     3490, 3270, 16600.00, 2380.00, 4720.00, 1790.00),
    ("2025-10", "Shopify独立站", 139000.00, 5800.00, 7900.00, 56400.00,
     0.00, 0.00, 540.00, 4050.00, 30800.00, 0.00,
     2410, 2310, 14100.00, 1980.00, 3650.00, 1120.00),
    ("2025-10", "TikTok Shop US", 136000.00, 7500.00, 11800.00, 57100.00,
     0.00, 0.00, 820.00, 7650.00, 27900.00, 21400.00,
     3780, 3590, 16200.00, 2050.00, 3480.00, 1580.00),
    ("2025-10", "Mercado Libre MX", 2140000.00, 108000.00, 162000.00, 50800.00,
     0.00, 91500.00, 520.00, 17900.00, 12100.00, 0.00,
     3020, 2810, 166000.00, 22400.00, 41500.00, 18400.00),
]

# 月末未结汇外币应收净敞口重估（UPG-05：Amazon DE EUR 与 Mercado Libre MX MXN）
# (month, ch, ccy, unsettled_exposure_orig, book_rate_usd, end_reval_rate_usd)
# 公式：汇兑重估净损失USD = round(未结汇敞口_原币 * (入账加权汇率 - 期末重估汇率), 2)
# 正值=汇兑损失(减少贡献利润)，负值=汇兑收益(增加贡献利润)
FX_EXPOSURE = [
    ("2025-08", "Amazon DE", "EUR", 92000.00, 1.0920, 1.0986),
    ("2025-08", "Mercado Libre MX", "MXN", 1180000.00, 0.0592, 0.0577),
    ("2025-09", "Amazon DE", "EUR", 104000.00, 1.0950, 1.0986),
    ("2025-09", "Mercado Libre MX", "MXN", 1340000.00, 0.0594, 0.0577),
    ("2025-10", "Amazon DE", "EUR", 118000.00, 1.1040, 1.0986),  # 10月EUR冲高回落产生微幅汇兑损益
    ("2025-10", "Mercado Libre MX", "MXN", 1560000.00, 0.0598, 0.0577),  # 10月MXN走弱汇兑损失扩大
]
FX_LOOKUP = {(m, c): (ccy, exp, br, er) for m, c, ccy, exp, br, er in FX_EXPOSURE}

# ============ 4. 逐行复算核心指标与桥接拆解 ============
RECS = []
for row in RAW_MONTHLY:
    (month, ch, gross_orig, old_ret_orig, new_ret_orig, base_cogs_usd,
     upg01_orig, upg02_duty_orig, upg04_recov_usd,
     plat_comm_usd, ad_spend_usd, upg03_tt_usd,
     old_orders, new_valid_orders,
     ful_lm_orig, ful_inb_orig, ful_ops_orig, ful_rev_orig) = row

    ccy = CHANNEL_CCY[ch]
    tax_r = TAX_RATE[ch]
    fx_old = float(FX_OLD_USD[ccy])
    fx_new = float(FX_CNY[ccy] / FX_CNY["USD"])

    # --- 原币收入阶段 ---
    old_net_orig = r2(Decimal(str(gross_orig)) - Decimal(str(old_ret_orig)))
    old_net_extax_orig = r2(Decimal(str(old_net_orig)) / (Decimal("1") + tax_r))
    new_net_taxincl_orig = r2(Decimal(str(gross_orig)) - Decimal(str(new_ret_orig)))
    new_net_extax_orig = r2(Decimal(str(new_net_taxincl_orig)) / (Decimal("1") + tax_r))

    # --- 净收入（USD）与三项桥接 ---
    old_rev_usd = conv_old_usd(old_net_orig, ccy)
    rev_int1_usd = conv_old_usd(old_net_extax_orig, ccy)      # 扣除VAT/IVA后，按旧汇率
    rev_int2_usd = conv_old_usd(new_net_extax_orig, ccy)      # 再扣退货对齐后，按旧汇率
    new_rev_usd = conv_new_usd(new_net_extax_orig, ccy)       # 再按新锚定汇率重算

    d_rev_upg02 = r2(rev_int1_usd - old_rev_usd)              # 税费扣除对净收入影响
    d_rev_upg04 = r2(rev_int2_usd - rev_int1_usd)             # 退货时点对齐对净收入影响
    d_rev_upg05 = r2(new_rev_usd - rev_int2_usd)              # 汇率基准统一对净收入影响

    # --- 营业成本 COGS（USD）与三项桥接 ---
    old_cogs_usd = r2(base_cogs_usd)
    d_cogs_upg01 = conv_new_usd(upg01_orig, ccy)              # FBA LTSF & 移除费归入COGS（增项+）
    d_cogs_upg02 = conv_new_usd(upg02_duty_orig, ccy)         # MX清关关税归入COGS（增项+）
    d_cogs_upg04 = r2(-upg04_recov_usd)                       # 可二次销售退货成本冲回（减项-）
    new_cogs_usd = d_sum([old_cogs_usd, d_cogs_upg01, d_cogs_upg02, d_cogs_upg04])

    # --- 毛利 & 毛利率 ---
    old_gp_usd = r2(old_rev_usd - old_cogs_usd)
    new_gp_usd = r2(new_rev_usd - new_cogs_usd)
    old_gpm = round(old_gp_usd / old_rev_usd * 100, 2)
    new_gpm = round(new_gp_usd / new_rev_usd * 100, 2)
    gpm_diff_pp = r2(new_gpm - old_gpm)

    # 毛利桥接校验：Σgp_impacts == new_gp_usd - old_gp_usd
    gp_imp_upg01 = r2(-d_cogs_upg01)
    gp_imp_upg02 = r2(d_rev_upg02 - d_cogs_upg02)
    gp_imp_upg04 = r2(d_rev_upg04 - d_cogs_upg04)
    gp_imp_upg05 = d_rev_upg05
    assert r2(d_sum([gp_imp_upg01, gp_imp_upg02, gp_imp_upg04, gp_imp_upg05])) == r2(new_gp_usd - old_gp_usd)

    # --- 海外仓履约成本（USD）与 FX/Scope 正交拆分 ---
    full_ful_orig = d_sum([ful_lm_orig, ful_inb_orig, ful_ops_orig, ful_rev_orig])
    old_ful_usd = conv_old_usd(ful_lm_orig, ccy)
    ful_int_usd = conv_new_usd(ful_lm_orig, ccy)
    new_ful_usd = conv_new_usd(full_ful_orig, ccy)

    d_ful_fx_upg05 = r2(ful_int_usd - old_ful_usd)            # 旧尾程履约因汇率统一产生的成本差
    d_ful_scope_upg06 = r2(new_ful_usd - ful_int_usd)         # 海外仓全链路口径扩展成本差
    assert r2(d_sum([old_ful_usd, d_ful_fx_upg05, d_ful_scope_upg06])) == new_ful_usd

    old_ful_cpo = r2(old_ful_usd / old_orders)
    new_ful_cpo = r2(new_ful_usd / new_valid_orders)

    # --- 月度外币汇兑损益重估（UPG-05 敞口端） ---
    if (month, ch) in FX_LOOKUP:
        _, exp_orig, book_r, end_r = FX_LOOKUP[(month, ch)]
        fx_reval_loss_usd = r2(Decimal(str(exp_orig)) * (Decimal(str(book_r)) - Decimal(str(end_r))))
    else:
        fx_reval_loss_usd = 0.00

    # --- 变动成本 & 贡献利润 & 贡献利润率 ---
    old_var_usd = d_sum([plat_comm_usd, ad_spend_usd, old_ful_usd])
    new_var_usd = d_sum([plat_comm_usd, ad_spend_usd, new_ful_usd, upg03_tt_usd, fx_reval_loss_usd])

    old_cp_usd = r2(old_gp_usd - old_var_usd)
    new_cp_usd = r2(new_gp_usd - new_var_usd)
    old_cm = round(old_cp_usd / old_rev_usd * 100, 2)
    new_cm = round(new_cp_usd / new_rev_usd * 100, 2)
    cm_diff_pp = r2(new_cm - old_cm)

    # 贡献利润六项桥接校验：Σcp_impacts == new_cp_usd - old_cp_usd
    cp_imp_upg01 = gp_imp_upg01
    cp_imp_upg02 = gp_imp_upg02
    cp_imp_upg03 = r2(-upg03_tt_usd)
    cp_imp_upg04 = gp_imp_upg04
    cp_imp_upg05 = r2(gp_imp_upg05 - d_ful_fx_upg05 - fx_reval_loss_usd)
    cp_imp_upg06 = r2(-d_ful_scope_upg06)
    assert r2(d_sum([cp_imp_upg01, cp_imp_upg02, cp_imp_upg03, cp_imp_upg04, cp_imp_upg05, cp_imp_upg06])) == r2(new_cp_usd - old_cp_usd)

    # --- 退货率（旧 vs 新，均转换USD/原币可比） ---
    old_ret_rate = round(old_ret_orig / gross_orig * 100, 2)
    new_ret_rate = round(new_ret_orig / gross_orig * 100, 2)

    RECS.append({
        "month": month, "ch": ch, "wh": WAREHOUSE_MAP[ch], "ccy": ccy,
        "tax_rate": float(tax_r), "fx_old": fx_old, "fx_new_cny": float(FX_CNY[ccy]), "fx_new_usd": round(fx_new, 6),
        "gross_orig": gross_orig, "old_ret_orig": old_ret_orig, "new_ret_orig": new_ret_orig,
        "old_net_orig": old_net_orig, "new_net_extax_orig": new_net_extax_orig,
        "old_rev_usd": old_rev_usd, "new_rev_usd": new_rev_usd, "rev_diff_usd": r2(new_rev_usd - old_rev_usd),
        "d_rev_upg02": d_rev_upg02, "d_rev_upg04": d_rev_upg04, "d_rev_upg05": d_rev_upg05,
        "old_cogs_usd": old_cogs_usd, "new_cogs_usd": new_cogs_usd,
        "d_cogs_upg01": d_cogs_upg01, "d_cogs_upg02": d_cogs_upg02, "d_cogs_upg04": d_cogs_upg04,
        "old_gp_usd": old_gp_usd, "new_gp_usd": new_gp_usd, "gp_diff_usd": r2(new_gp_usd - old_gp_usd),
        "old_gpm": old_gpm, "new_gpm": new_gpm, "gpm_diff_pp": gpm_diff_pp,
        "gp_imp_upg01": gp_imp_upg01, "gp_imp_upg02": gp_imp_upg02, "gp_imp_upg04": gp_imp_upg04, "gp_imp_upg05": gp_imp_upg05,
        "plat_comm_usd": plat_comm_usd, "ad_spend_usd": ad_spend_usd, "upg03_tt_usd": upg03_tt_usd,
        "old_orders": old_orders, "new_valid_orders": new_valid_orders,
        "ful_lm_orig": ful_lm_orig, "ful_inb_orig": ful_inb_orig, "ful_ops_orig": ful_ops_orig, "ful_rev_orig": ful_rev_orig,
        "old_ful_usd": old_ful_usd, "new_ful_usd": new_ful_usd,
        "d_ful_fx_upg05": d_ful_fx_upg05, "d_ful_scope_upg06": d_ful_scope_upg06,
        "old_ful_cpo": old_ful_cpo, "new_ful_cpo": new_ful_cpo,
        "fx_reval_loss_usd": fx_reval_loss_usd,
        "old_var_usd": old_var_usd, "new_var_usd": new_var_usd,
        "old_cp_usd": old_cp_usd, "new_cp_usd": new_cp_usd, "cp_diff_usd": r2(new_cp_usd - old_cp_usd),
        "old_cm": old_cm, "new_cm": new_cm, "cm_diff_pp": cm_diff_pp,
        "cp_imp_upg01": cp_imp_upg01, "cp_imp_upg02": cp_imp_upg02, "cp_imp_upg03": cp_imp_upg03,
        "cp_imp_upg04": cp_imp_upg04, "cp_imp_upg05": cp_imp_upg05, "cp_imp_upg06": cp_imp_upg06,
        "old_ret_rate": old_ret_rate, "new_ret_rate": new_ret_rate,
        "upg01_orig": upg01_orig, "upg02_duty_orig": upg02_duty_orig, "upg04_recov_usd": upg04_recov_usd,
    })


def agg_group(recs, key_fn):
    groups = {}
    for x in recs:
        k = key_fn(x)
        groups.setdefault(k, []).append(x)
    out = {}
    for k, rs in groups.items():
        old_rev = d_sum(r["old_rev_usd"] for r in rs)
        new_rev = d_sum(r["new_rev_usd"] for r in rs)
        old_cogs = d_sum(r["old_cogs_usd"] for r in rs)
        new_cogs = d_sum(r["new_cogs_usd"] for r in rs)
        old_gp = d_sum(r["old_gp_usd"] for r in rs)
        new_gp = d_sum(r["new_gp_usd"] for r in rs)
        old_ful = d_sum(r["old_ful_usd"] for r in rs)
        new_ful = d_sum(r["new_ful_usd"] for r in rs)
        old_ord = sum(r["old_orders"] for r in rs)
        new_ord = sum(r["new_valid_orders"] for r in rs)
        old_cp = d_sum(r["old_cp_usd"] for r in rs)
        new_cp = d_sum(r["new_cp_usd"] for r in rs)
        old_var = d_sum(r["old_var_usd"] for r in rs)
        new_var = d_sum(r["new_var_usd"] for r in rs)
        old_gpm = round(old_gp / old_rev * 100, 2)
        new_gpm = round(new_gp / new_rev * 100, 2)
        old_cm = round(old_cp / old_rev * 100, 2)
        new_cm = round(new_cp / new_rev * 100, 2)
        out[k] = {
            "old_rev": old_rev, "new_rev": new_rev, "rev_diff": r2(new_rev - old_rev),
            "old_cogs": old_cogs, "new_cogs": new_cogs,
            "old_gp": old_gp, "new_gp": new_gp, "gp_diff": r2(new_gp - old_gp),
            "old_gpm": old_gpm, "new_gpm": new_gpm, "gpm_diff_pp": r2(new_gpm - old_gpm),
            "old_var": old_var, "new_var": new_var,
            "old_cp": old_cp, "new_cp": new_cp, "cp_diff": r2(new_cp - old_cp),
            "old_cm": old_cm, "new_cm": new_cm, "cm_diff_pp": r2(new_cm - old_cm),
            "old_ful": old_ful, "new_ful": new_ful, "ful_diff": r2(new_ful - old_ful),
            "old_orders": old_ord, "new_valid_orders": new_ord,
            "old_ful_cpo": r2(old_ful / old_ord), "new_ful_cpo": r2(new_ful / new_ord),
            "ful_cpo_diff": r2(r2(new_ful / new_ord) - r2(old_ful / old_ord)),
            "d_rev_upg02": d_sum(r["d_rev_upg02"] for r in rs),
            "d_rev_upg04": d_sum(r["d_rev_upg04"] for r in rs),
            "d_rev_upg05": d_sum(r["d_rev_upg05"] for r in rs),
            "d_cogs_upg01": d_sum(r["d_cogs_upg01"] for r in rs),
            "d_cogs_upg02": d_sum(r["d_cogs_upg02"] for r in rs),
            "d_cogs_upg04": d_sum(r["d_cogs_upg04"] for r in rs),
            "gp_imp_upg01": d_sum(r["gp_imp_upg01"] for r in rs),
            "gp_imp_upg02": d_sum(r["gp_imp_upg02"] for r in rs),
            "gp_imp_upg04": d_sum(r["gp_imp_upg04"] for r in rs),
            "gp_imp_upg05": d_sum(r["gp_imp_upg05"] for r in rs),
            "cp_imp_upg01": d_sum(r["cp_imp_upg01"] for r in rs),
            "cp_imp_upg02": d_sum(r["cp_imp_upg02"] for r in rs),
            "cp_imp_upg03": d_sum(r["cp_imp_upg03"] for r in rs),
            "cp_imp_upg04": d_sum(r["cp_imp_upg04"] for r in rs),
            "cp_imp_upg05": d_sum(r["cp_imp_upg05"] for r in rs),
            "cp_imp_upg06": d_sum(r["cp_imp_upg06"] for r in rs),
            "fx_reval_loss": d_sum(r["fx_reval_loss_usd"] for r in rs),
            "d_ful_fx_upg05": d_sum(r["d_ful_fx_upg05"] for r in rs),
            "d_ful_scope_upg06": d_sum(r["d_ful_scope_upg06"] for r in rs),
            "tt_comm": d_sum(r["upg03_tt_usd"] for r in rs),
            "plat_comm": d_sum(r["plat_comm_usd"] for r in rs),
            "ad_spend": d_sum(r["ad_spend_usd"] for r in rs),
        }
    return out


BY_MONTH = agg_group(RECS, lambda r: r["month"])
BY_CHANNEL = agg_group(RECS, lambda r: r["ch"])
TOTAL = agg_group(RECS, lambda r: "ALL")["ALL"]

# ============ 5. 跨时区下游消费方迁移与阻塞台账（附件04，16个） ============
# (cid, name, ctype, tz, cutover_local, owner, metrics, external_single, action, status, blk_id, target_date, note)
CONSUMERS = [
    ["CB-C01", "CEO跨境经营驾驶舱", "高管BI看板", "UTC+8 杭州总部", "2026-01-01 08:00 CST", "经营分析经理",
     "M-CB-REV-01, M-CB-GPM-01, M-CB-CM-01, M-CB-FX-01", "是-仅允许v2.5",
     "双轨期显示[v2.4]/[v2.5]双版本对照；2026-01-01起切换唯一v2.5看板并开放下钻", "已就绪", "—", "2025-12-10", "已完成UAT灰度验证"],
    ["CB-C02", "跨境财务月结利润表", "法定财务报表", "UTC+8 杭州总部", "2026-01-01 08:00 CST", "跨境财务经理",
     "M-CB-REV-01, M-CB-GPM-01, M-CB-CM-01, M-CB-TAX-01, M-CB-FX-01, M-CB-INV-03", "是-仅允许v2.5",
     "接入DWD_CB_FIN_V25月结主视图，切换IOSS/IVA净额与月度汇兑重估自动分录", "已就绪", "—", "2025-12-12", "对外财务报告严禁双轨混出"],
    ["CB-C03", "Amazon US/DE毛利与库龄监控看板", "运营BI看板", "UTC-8 美西洛杉矶", "2025-12-31 16:00 PST", "Amazon运营主管",
     "M-CB-GPM-01, M-CB-INV-03, M-CB-LTSF-02, M-CB-FUL-01", "否-内部双轨至12-31",
     "接入新增M-CB-LTSF-02子指标与FBA>180天长仓移除费COGS折算视图", "改造中-按期", "—", "2025-12-15", "美西团队12-15完成看板重发布"],
    ["CB-C04", "拉美Mercado Libre MX财税对账表", "区域财税报表", "UTC-6 墨西哥城", "2025-12-31 18:00 CST-MX", "拉美财税专员",
     "M-CB-REV-01, M-CB-TAX-01, M-CB-FX-01, M-CB-GPM-01", "是-仅允许v2.5",
     "补全ML MX订单级16% IVA反算拆税与清关关税入COGS字段映射", "阻塞中", "BLK-01", "2025-12-12", "API缺独立IVA字段，须DWD层按÷1.16反算回刷"],
    ["CB-C05", "海外仓履约单均成本与费率看板", "供应链BI看板", "UTC-8 美西洛杉矶", "2025-12-31 16:00 PST", "海外仓储主管",
     "M-CB-FUL-01, M-CB-RET-01", "否-内部双轨至12-31",
     "停用M-CB-FUL-00(仅尾程)，迁移至全链路履约成本/去重有效单量新表", "改造中-按期", "—", "2025-12-14", "保留M-CB-FUL-00历史镜像至2026-06-30"],
    ["CB-C06", "北美合作店(LA-P01/NY-P01/SEA-P01)对账包", "外部渠道分润表", "UTC-5 美东纽约", "2026-01-01 00:00 UTC-0(美东19:00)", "北美渠道财务",
     "M-CB-REV-01, M-CB-FUL-01, M-CB-CM-01", "是-仅允许v2.5",
     "重构合作店供货结算API，确保2026-01-01一次性切v2.5单口径不双轨并发", "阻塞中", "BLK-04", "2025-12-20", "外部接口限单版本输出，12月维持v2.4并在01-01硬切"],
    ["CB-C07", "TikTok Shop US达人ROI周报", "增长营销看板", "UTC-8 美西洛杉矶", "2025-12-31 16:00 PST", "社媒增长经理",
     "M-CB-CM-01, M-CB-MKT-02, M-CB-RET-01", "否-内部双轨至12-31",
     "打通TTS Affiliate达人佣金与寄样费T+7预提冲销ETL并接入贡献利润", "阻塞中", "BLK-02", "2025-12-18", "TTS寄样费无订单ID，改SKU×日分摊预提"],
    ["CB-C08", "欧洲IOSS VAT月度申报底表", "法定税务申报表", "UTC+1 欧洲柏林", "2026-01-01 01:00 CET", "欧洲税务顾问",
     "M-CB-TAX-01, M-CB-REV-01, M-CB-RET-01", "是-仅允许v2.5",
     "对齐Amazon DE退款结算UTC-0截账窗口与柏林SAP CET结账作业链", "阻塞中", "BLK-03", "2025-12-16", "调整Airflow调度至01:30 CET后拉取UTC-0封账包"],
    ["CB-C09", "Shopify独立站经营周报", "独立站运营看板", "UTC-5 美东纽约", "2025-12-31 19:00 EST", "独立站运营经理",
     "M-CB-REV-01, M-CB-GPM-01, M-CB-CM-01, M-CB-RET-01, M-CB-CVR-01", "否-内部双轨至12-31",
     "对齐UTC-0结算退货确认时点并更新US-West/East 3PL全口径履约费", "已就绪", "—", "2025-12-08", "历史回刷90天已完成对比验证"],
    ["CB-C10", "跨境退货时效与逆向残值周报", "售后体验看板", "UTC+8 杭州总部", "2026-01-01 08:00 CST", "海外客服主管",
     "M-CB-RET-01, M-CB-FUL-01", "否-内部双轨至12-31",
     "切换UTC-0退款确认月口径，补充不可二次销售商品成本差异标注", "已就绪", "—", "2025-12-09", "与财务退货总账核对误差0.00"],
    ["CB-C11", "外币资金敞口与汇兑重估月报", "资金风控报表", "UTC+8 杭州总部", "2026-01-01 08:00 CST", "跨境资金专员",
     "M-CB-FX-01, M-CB-CM-01", "是-仅允许v2.5",
     "替换旧静态月末表为CNY锚定交叉汇率及未结汇敞口自动重估脚本", "改造中-按期", "—", "2025-12-15", "EUR/MXN锚定参数接入配置中心"],
    ["CB-C12", "2026跨境预算与组织OKR考核表", "绩效与预算表", "UTC+8 杭州总部", "2026-01-01 08:00 CST", "经营分析经理",
     "M-CB-REV-01, M-CB-GPM-01, M-CB-CM-01, M-CB-FUL-01", "是-仅允许v2.5",
     "以v2.5重算Q3基线刷新2026各海外事业部毛利率/贡献利润率OKR目标值", "已就绪", "—", "2025-12-11", "已按Q3试算结果同步修正年度预算基线"],
    ["CB-C13", "SKU生命周期损益复盘表", "商品管理看板", "UTC+8 杭州总部", "2026-01-01 08:00 CST", "商品分析经理",
     "M-CB-GPM-01, M-CB-CM-01, M-CB-LTSF-02", "否-内部双轨至12-31",
     "在SKU维度增加FBA>180天长仓移除费摊销列，识别滞销拖累SKU", "改造中-按期", "—", "2025-12-17", "重点标红BB-Rain/CM-Winter等高库龄SKU"],
    ["CB-C14", "ERP总账业财凭证回写接口", "上游财务接口", "UTC+8 杭州总部", "2026-01-01 08:00 CST", "BI工程负责人",
     "M-CB-REV-01, M-CB-TAX-01, M-CB-FX-01, M-CB-INV-03", "否-受控灰度",
     "新增科目映射表(FBA LTSF->主营业务成本；TTS达人佣金->销售变动费用)", "改造中-按期", "—", "2025-12-19", "12月仅写沙箱库验证，01-01切正式总账"],
    ["CB-C15", "站内广告ACoS与关键词日报", "广告投放看板", "UTC-8 美西洛杉矶", "无切换影响(沿用)", "投放运营经理",
     "M-CB-ACOS-01", "否-无变更",
     "仅引用M-CB-ACOS-01，无口径升级；仅在看板页脚标注已核验兼容v2.5", "已就绪(无变更)", "—", "2025-12-05", "无需修改SQL逻辑"],
    ["CB-C16", "海外仓安全库存DOH预警看板", "补货计划看板", "UTC+1 欧洲柏林", "无切换影响(沿用)", "供应链计划主管",
     "M-CB-DOH-01", "否-无变更",
     "仅引用M-CB-DOH-01，无口径升级；补充说明未受v2.5财务口径调整影响", "已就绪(无变更)", "—", "2025-12-05", "无需修改SQL逻辑"],
]

BLOCKERS = [
    ["BLK-01", "CB-C04", "拉美Mercado Libre MX财税对账表", "UTC-6", "Mercado Libre MX API历史流水仅返回含税总价，未拆出16% IVA",
     "高(阻断收入与税费净额)", "数据工程在DWD层按1/1.16反算拆税回刷2025Q3-Q4，并增加税率配置表防硬编码", "数据工程师(陈宇)", "2025-12-12", "若12-12未通，暂停MX站自动月结改人工导数校验，严禁含税直出"],
    ["BLK-02", "CB-C07", "TikTok Shop US达人ROI周报", "UTC-8", "TTS Affiliate付费寄样费与达人佣金T+7结算且寄样缺订单ID关联",
     "高(阻断UPG-03贡献毛利)", "改为每日按SKU×达人维度先预提暂估佣金，T+7账单回传后自动冲销差额", "BI工程师(林晓)", "2025-12-18", "若12-18未完成，冻结TTS周报自动推送并标注[待达人账单核对]"],
    ["BLK-03", "CB-C08", "欧洲IOSS VAT月度申报底表", "UTC+1", "Amazon DE按UTC-0截账与柏林SAP CET(+1h)夜间批处理窗口冲突导致跨月退货税差",
     "中(影响欧洲月结时效)", "将欧洲Tax ETL调度窗口后移至01:30 CET（即UTC-0 00:30封账后），补齐UTC-0封账校验锁", "欧洲BI支持(Lucas)", "2025-12-16", "若未就绪，每月1日延迟至10:00 CET手动重跑封账包"],
    ["BLK-04", "CB-C06", "北美合作店(LA-P01/NY-P01/SEA-P01)对账包", "UTC-5", "外部合作方EDI接口不支持v2.4/v2.5双轨字段并发传输",
     "中(须硬切单口径)", "12月双轨期对外接口维持v2.4稳定输出，同步在测试环境联调v2.5包，2026-01-01 00:00 UTC-0硬切", "数据产品经理(周敏)", "2025-12-20", "若外部联调延期，01-01按约定启用SFTP加密v2.5 CSV对账包临时替代EDI"],
]

# ============ 6. 治理规则与公式规范（附件05） ============
GOV_RULES = [
    ["GR-01", "版本号升级规则", "不涉及全量主指标废弃重建、以口径修订/成本重分类/计算对齐为主的年度重点升级，采用半主版本/次版本递增（v2.4→v2.5），保留核心指标主编码连续性", "已通过", "UPG-01~06保留M-CB-*主编码，仅废止M-CB-FUL-00及旧M-CB-TAX-01，新增M-CB-LTSF-02"],
    ["GR-02", "审批链完备性", "须完整经历「业务财务联合提案→数据治理初审→指标治理委员会全票/≥2/3表决→CFO与海外运营VP联签→Go/No-Go终审」", "已通过", "RES-CB-2025-1118获7/7全票通过，CFO与海外VP已于11-24联签，待12-24终审"],
    ["GR-03", "生效窗口与通知冻结", "重大财务口径版本须于季度/年度首日00:00 UTC-0生效（2026-01-01），提前≥15个工作日冻结字典并完成5大时区团队宣贯", "已通过", "11-28冻结发版通知，覆盖UTC+8/UTC-8/UTC-5/UTC+1/UTC-6共16个消费方"],
    ["GR-04", "多币种与UTC-0截账基准", "主口径为USD；折算锚定USD/CNY=7.10、EUR/CNY=7.80、MXN/CNY=0.41；全渠道统一UTC-0月度截账，禁止各地本地时区各自切账", "已通过", "已固化于附件05公式表及DWD_CB_FIN_V25统一时间维度"],
    ["GR-05", "历史影响测算精度", "发布前须完成连续3个月（2025-08~10）全5个跨境渠道双轨测算，新旧毛利率/贡献利润率差额与六项归因桥恒等式误差≤±0.05 USD", "已通过", "全15条渠道×月明细已实现0.00 USD恒等式精确闭合"],
    ["GR-06", "消费方迁移与阻塞清零门禁", "全部受影响消费方须逐一落实迁移处置；对外/法定/高管单口径报表上线后仅允许v2.5；所有P0/P1阻塞项须于12-24 Go/No-Go前清零", "条件待清零", "16个消费方中4个处于阻塞中(BLK-01~04)，最晚清零目标2025-12-20，由12-24终审验收"],
    ["GR-07", "双轨过渡与旧口径保留期", "2025-12-01~12-31为双轨并行期，内部BI须显式标注[v2.4]/[v2.5]；旧口径历史回溯表保留只读查询至2026-06-30后正式下线归档", "已通过", "双轨标签及2026-06-30保留期已写入发布计划"],
    ["GR-08", "双轨回滚触发与不追溯原则", "切换后若触发熔断阈值，30分钟内决策、2小时内回切v2.4只读镜像；回滚不追溯改写已对外正式披露月报，仅在附注披露口径回切", "条件待清零", "熔断规则与架构已定，待2025-12-22完成全链路灾备回切压测演练后闭合"],
]

ROLLBACK_TRIGGERS = [
    ["RB-01", "核心指标系统性偏差", "任意连续24h或月结试算中，净收入/毛利率/贡献利润率任一指标因脚本逻辑缺陷导致全渠道偏差>0.50pp或金额偏差>$5,000 USD",
     "P0-立即熔断", "值班数据治理负责人发起→BI工程团队30分钟内确认→2小时内将主视图别名切回DWD_CB_FIN_V24_FROZEN"],
    ["RB-02", "跨时区消费方大面积故障", "≥2个跨时区核心消费方（或消费方总数>10%，即16个中≥2个）在切换后出现ETL中断/数据时差错误且4小时内无法热修复",
     "P0-立即熔断", "切换为双轨降级展示模式，受影响看板优先挂接v2.4冻结视图并弹出时区/口径异常横幅"],
    ["RB-03", "财税与汇兑总账对账失败", "IOSS/MX IVA拆税或外币汇兑重估导致ERP财务总账(GL)与BI明细对账差异>0.20%",
     "P0-财税阻断", "暂停ERP自动凭证回写接口(CB-C14)，冻结对外财务/税务报表导出，切回人工复核与v2.4对比基准"],
    ["RB-04", "单消费方局部数据异常", "仅1个非核心内部看板出现口径字段缺失或延迟，未影响对外报表与总账一致性",
     "P1-局部降级(不全局回滚)", "单独下线该看板自动推送，限24小时内修复上线，不影响其他15个消费方v2.5运行"],
]

RELEASE_PHASES = [
    ["P0-准备与冻结", "2025-11-18 ~ 11-28", "完成Q3历史双轨测算复核、字典v2.5冻结、向UTC+8/UTC-8/UTC-5/UTC+1/UTC-6发出正式迁移通知", "数据治理专员/数据产品经理", "完成"],
    ["P1-阻塞清零与压测", "2025-12-01 ~ 12-22", "上线内部双轨影子视图([v2.4]/[v2.5])；12-12前清零BLK-01、12-16清零BLK-03、12-18清零BLK-02、12-20联调BLK-04；12-22完成回滚压测", "BI工程师/区域技术支持", "进行中(按节点跟踪)"],
    ["P2-Go/No-Go终审门禁", "2025-12-24", "指标治理委员会复核GR-06阻塞清零与GR-08压测报告，签署元旦正式切换准予令", "指标治理委员会/CFO", "待门禁核验"],
    ["P3-跨时区元旦切流", "2026-01-01 00:00 UTC-0", "对应北京时间01-01 08:00、美西12-31 16:00、美东12-31 19:00、柏林01-01 01:00、墨城12-31 18:00；正式启用v2.5单口径主视图", "BI工程负责人/数据产品经理", "待执行"],
    ["P4-P0重保观察期", "2026-01-01 ~ 01-31", "连续31天跨时区24h监控ETL、对账差异率(≤0.2%)及首个v2.5完整月结出表(2026-02初复核)", "数据治理/跨境财务", "待执行"],
    ["P5-旧版保留期归档", "2026-01-01 ~ 06-30", "保留v2.4只读镜像及M-CB-FUL-00/旧M-CB-TAX-01历史表供同比审计，2026-06-30正式下线封存", "数据平台运维", "待执行"],
]

# ============ 7. 统计消费方与准备写入附件 ============
status_counts = {}
for c in CONSUMERS:
    status_counts[c[9]] = status_counts.get(c[9], 0) + 1
ext_single_n = sum(1 for c in CONSUMERS if c[7].startswith("是"))

# ============ 7B. 写出 5 份输入附件 ============

# 附件01 现行跨境指标字典v2.4
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "现行指标字典v2.4"
r = add_title(ws, 1, "附件01 · 棉朵BloomBaby《跨境多币种财务与履约指标字典 v2.4》（现行基准）", 11)
r = add_note(ws, r, "当前有效版本v2.4（2025-07-01生效），共12项跨境核心指标；标记v2.5变更状态及关联升级单UPG-01~06。", 11)
put_table(ws, r,
          ["指标编码", "指标名称", "指标域", "v2.4现行口径说明", "v2.4计算公式", "币种基准", "截账时区", "业务Owner", "技术Owner", "v2.5处理类型", "关联升级单"],
          METRICS_V24, widths=[15, 18, 9, 44, 32, 16, 12, 14, 14, 22, 20])
ws2 = wb.create_sheet("历史版本沿革")
r2_ = add_title(ws2, 1, "跨境指标字典历史版本沿革", 5)
put_table(ws2, r2_, ["版本号", "生效日期", "主要变更内容", "批准机构", "当前状态"], HISTORY_VERSIONS, widths=[12, 16, 54, 22, 24])
wb.save(os.path.join(ATT, "附件01_现行跨境指标字典v2.4.xlsx"))

# 附件02 v2.5口径变更申请与委员会决议
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "变更申请与决议"
r = add_title(ws, 1, "附件02 · 《跨境指标字典 v2.5》口径变更申请与治理委员会决议（RES-CB-2025-1118）", 10)
r = add_note(ws, r, "指标治理委员会于2025-11-18评审UPG-01~06共6项升级申请，表决7/7全票通过；拟于2026-01-01 00:00 UTC-0生效。", 10)
put_table(ws, r,
          ["变更编号", "升级主题", "变更类型", "涉及指标", "废止/替代旧口径", "申请部门", "v2.4现行痛点", "v2.5新口径决议要点", "表决结果", "影响域"],
          UPGRADES, widths=[10, 26, 22, 28, 30, 18, 42, 46, 14, 18])
ws2 = wb.create_sheet("审批链记录")
r2_ = add_title(ws2, 1, "v2.5 发布审批链与节点状态", 6)
put_table(ws2, r2_, ["序号", "审批环节", "日期", "签署主体", "状态", "审批意见/交付要求"], APPROVAL_CHAIN, widths=[8, 22, 16, 28, 18, 48])
wb.save(os.path.join(ATT, "附件02_v2.5口径变更申请与委员会决议.xlsx"))

# 附件03 Q3跨境双轨测算与履约底表（纯原始底表输入）
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "渠道月度原始财务流水"
r = add_title(ws, 1, "附件03 · Q3（2025-08~10）跨境5渠道月度原始财务与业务流水底表", 16)
r = add_note(ws, r, "所有金额字段均为未经聚合修正的原始财务/订单系统抽出值；请严格依据附件05公式复算v2.4与v2.5净收入、毛利率与贡献利润率。", 16)
put_table(ws, r,
          ["月份", "渠道", "交易原币", "原币含税毛销售额", "v2.4原币退货冲减额", "v2.5对齐退货冲减额",
           "渠道内含税率", "v2.4旧静态汇率(兑USD)", "v2.5锚定汇率(兑CNY)", "基础采购及头程COGS_USD",
           "UPG01_FBA长仓移除费_原币", "UPG02_MX清关关税_原币", "UPG04_退货可售成本冲回_USD",
           "基础平台佣金_USD", "站内广告费_USD", "UPG03_TikTok达人佣金_USD"],
          [
              [row[0], row[1], CHANNEL_CCY[row[1]], row[2], row[3], row[4], float(TAX_RATE[row[1]]),
               float(FX_OLD_USD[CHANNEL_CCY[row[1]]]), float(FX_CNY[CHANNEL_CCY[row[1]]]), row[5],
               row[6], row[7], row[8], row[9], row[10], row[11]]
              for row in RAW_MONTHLY
          ],
          fmts={4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "0.00", 8: "0.0000", 9: "0.00",
                10: "#,##0.00", 11: "#,##0.00", 12: "#,##0.00", 13: "#,##0.00",
                14: "#,##0.00", 15: "#,##0.00", 16: "#,##0.00"},
          widths=[10, 18, 9, 16, 16, 16, 12, 16, 16, 18, 18, 16, 18, 14, 14, 18])

ws2 = wb.create_sheet("海外仓履约成本与单量底表")
r2_ = add_title(ws2, 1, "附件03-B · 海外仓分渠道月度履约作业费用与订单量底表（UPG-06输入）", 12)
r2_ = add_note(ws2, r2_, "v2.4仅计尾程派送费÷出库包裹面单数(含拆单)；v2.5计入尾程+入库分拣+常规存储操作+退件质检处置全口径÷去重有效履约出库单量。", 12)
put_table(ws2, r2_,
          ["月份", "渠道", "所属海外仓", "原币币种", "v2.4出库面单数(含拆单)", "v2.5去重有效履约单量",
           "尾程派送运费_原币", "入库分拣上架费_原币", "常规库内存储操作费_原币", "退件逆向质检处置费_原币",
           "v2.4旧静态汇率(兑USD)", "v2.5锚定汇率(兑CNY)"],
          [
              [row[0], row[1], WAREHOUSE_MAP[row[1]], CHANNEL_CCY[row[1]], row[12], row[13],
               row[14], row[15], row[16], row[17],
               float(FX_OLD_USD[CHANNEL_CCY[row[1]]]), float(FX_CNY[CHANNEL_CCY[row[1]]])]
              for row in RAW_MONTHLY
          ],
          fmts={5: "#,##0", 6: "#,##0", 7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00", 10: "#,##0.00",
                11: "0.0000", 12: "0.00"},
          widths=[10, 18, 20, 9, 16, 16, 16, 16, 18, 18, 16, 16])

ws3 = wb.create_sheet("外币未结汇敞口重估底表")
r3_ = add_title(ws3, 1, "附件03-C · 月末未结汇外币应收净敞口重估底表（UPG-05输入）", 7)
r3_ = add_note(ws3, r3_, "汇兑重估净损失USD = round(未结汇敞口_原币 × (入账加权汇率 - 期末重估汇率), 2)；正=损失，负=收益。USD渠道敞口=0。", 7)
put_table(ws3, r3_,
          ["月份", "渠道", "原币币种", "期末未结汇应收净敞口_原币", "入账加权汇率(原币兑USD)", "期末重估锚定汇率(原币兑USD)", "敞口说明"],
          [
              [m, ch, ccy, exp, br, er,
               "EUR月末锚定汇率升/降重估" if ccy == "EUR" else "MXN对USD持续走弱产生汇兑损失"]
              for m, ch, ccy, exp, br, er in FX_EXPOSURE
          ],
          fmts={4: "#,##0.00", 5: "0.0000", 6: "0.0000"},
          widths=[10, 18, 9, 22, 18, 18, 34])
wb.save(os.path.join(ATT, "附件03_Q3跨境双轨测算与履约底表.xlsx"))

# 附件04 跨时区下游消费方迁移与阻塞台账
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "消费方迁移台账"
r = add_title(ws, 1, "附件04 · 跨时区下游消费方迁移台账（共16个，覆盖5大时区）", 13)
r = add_note(ws, r, "切换主时钟锚定2026-01-01 00:00 UTC-0；标记“对外单口径强制=是”的报表上线后仅允许v2.5单口径。", 13)
put_table(ws, r,
          ["消费方ID", "消费方名称", "消费方类型", "区域与时区", "当地切换时刻(UTC-0映射)", "业务负责人",
           "引用指标", "对外单口径强制", "迁移改造动作", "当前状态", "关联阻塞ID", "计划完成日", "验证与备注"],
          CONSUMERS, widths=[10, 26, 14, 16, 22, 14, 28, 14, 36, 14, 10, 12, 30])
ws2 = wb.create_sheet("阻塞项处置计划")
r2_ = add_title(ws2, 1, "阻塞项清单与清零处置台账（BLK-01~04，须于12-24 Go/No-Go前清零）", 10)
put_table(ws2, r2_,
          ["阻塞ID", "消费方ID", "消费方名称", "时区", "阻塞根因描述", "影响等级", "处置方案", "责任人", "目标清零日", "兜底降级方案"],
          BLOCKERS, widths=[10, 10, 24, 9, 36, 18, 38, 16, 12, 34])
wb.save(os.path.join(ATT, "附件04_跨时区下游消费方迁移与阻塞台账.xlsx"))

# 附件05 版本发布治理规则与口径规范
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "版本发布治理规则"
r = add_title(ws, 1, "附件05 · 跨境指标版本发布治理规则（GR-01~08）", 5)
put_table(ws, r, ["规则编号", "规则名称", "规则硬性要求", "当前核验状态", "v2.5落地与证据说明"],
          GOV_RULES, widths=[10, 24, 52, 14, 48])

ws2 = wb.create_sheet("汇率税率与口径计算公式")
r2_ = add_title(ws2, 1, "v2.4 vs v2.5 汇率基准、税率扣除与指标复算公式（权威规范）", 4)
FORMULAS = [
    ["锚定人民币汇率", "USD/CNY = 7.10；EUR/CNY = 7.80；MXN/CNY = 0.41", "全局基准", "v2.5统一交叉折算：USD = round(原币 × 锚定CNY ÷ 7.10, 2)；CNY = round(USD × 7.10, 2)"],
    ["v2.4旧静态汇率", "USD=1.0000；EUR=1.0850；MXN=0.0595", "旧版基准", "仅用于v2.4历史还原对照与2026-06-30前只读追溯"],
    ["税费剔除规则(UPG-02)", "Amazon DE IOSS VAT=19%（÷1.19）；Mercado Libre MX IVA=16%（÷1.16）", "收入端+COGS端", "先扣减退货再按1/(1+税率)剔除内含税；MX清关关税全额计入COGS"],
    ["退货时点对齐(UPG-04)", "统一按UTC-0平台退款财务结算确认月冲减净收入", "收入端+COGS端", "收入减少额=对齐退货差额(剔税后)；仅经质检可二次销售部分冲回COGS"],
    ["净收入三段桥(USD)", "新_净收入 = 旧_净收入 + ΔRev_UPG02 + ΔRev_UPG04 + ΔRev_UPG05", "恒等式", "按「旧收入→剔税(旧汇率)→退货对齐(旧汇率)→统一新汇率」顺序逐级取差，精确闭合至0.00"],
    ["毛利率口径(GPM)", "v2.4=(旧净收入-基础COGS)/旧净收入；v2.5=(新净收入-新COGS)/新净收入", "盈利域主指标", "新COGS = 基础COGS + UPG01(FBA长仓及移除费) + UPG02(MX关税) - UPG04(可售退货成本冲回)"],
    ["外币汇兑重估(UPG-05)", "月度汇兑重估损失USD = round(期末未结汇净敞口_原币 × (入账汇率 - 期末重估汇率), 2)", "财务/盈利域", "正值=汇兑损失(扣减贡献利润)，负值=汇兑收益；与收入/履约汇率统一差共同构成UPG-05总影响"],
    ["海外仓履约单均成本(UPG-06)", "v2.4=尾程派送费÷出库面单数；v2.5=(尾程+入库上架+常规仓储+逆向退件)÷去重有效履约单量", "履约域主指标", "v2.5按锚定汇率折算USD；旧尾程因汇率统一产生的差额归UPG-05，新增作业成本归UPG-06"],
    ["贡献利润率口径(CM)", "v2.4=(旧毛利-平台佣金-广告-旧尾程)/旧净收入；v2.5=(新毛利-平台佣金-广告-新全口径履约-TTS达人佣金-汇兑重估损失)/新净收入", "盈利域主指标", "涵盖UPG-01~06全部6项升级净影响，变化量以百分点(pp)及USD金额双维度披露"],
]
put_table(ws2, r2_, ["规则/指标项", "参数与公式", "适用范围", "口径与审计要求"],
          FORMULAS, widths=[22, 52, 16, 54])

ws3 = wb.create_sheet("回滚阈值与验收标准")
r3_ = add_title(ws3, 1, "双轨熔断回滚触发规则（GR-08）", 5)
r3_ = put_table(ws3, r3_, ["触发ID", "触发场景", "定量熔断阈值", "分级响应", "30分决策/2小时恢复处置动作"],
                ROLLBACK_TRIGGERS, widths=[10, 22, 46, 18, 48])
r3_ = add_title(ws3, r3_ + 1, "发布方案交付物验收标准（AC-01~07）", 3)
ACC = [
    ["AC-01", "变更映射完备", "UPG-01~06全部映射到具体指标编码与变更类型，废止指标保留期(2026-06-30)明确"],
    ["AC-02", "毛利与贡献利润可复算", "Q3 5渠道×3月毛利率、贡献利润率及USD/CNY绝对额可由附件03逐行独立复算，恒等式0误差"],
    ["AC-03", "六项差异归因闭合", "明确区分毛利侧(UPG-01/02/04/05)与贡献利润侧(UPG-01~06)桥接贡献，正负方向正确"],
    ["AC-04", "海外仓单均成本对比", "分海外仓/渠道给出v2.4 vs v2.5单均履约成本及四项作业费拆分"],
    ["AC-05", "跨时区迁移与阻塞处置", "16个消费方按5大时区全覆盖，对外报表强制v2.5单口径，BLK-01~04清零路径与兜底完整"],
    ["AC-06", "治理合规门禁审计", "逐条核验GR-01~08，如实标注6项已通过+2项条件待清零(GR-06/GR-08)及12-24 Go/No-Go门槛"],
    ["AC-07", "双轨计划与回滚预案", "含2025-12双轨、2026-01-01 00:00 UTC-0切流、观察期及不追溯已披月报的熔断回滚规则"],
]
put_table(ws3, r3_, ["验收编号", "验收项", "验收标准"], ACC, widths=[10, 24, 96])
wb.save(os.path.join(ATT, "附件05_版本发布治理规则与口径规范.xlsx"))

print("attachments written:", sorted(os.listdir(ATT)))

# ============ 8. 生成交付物：《跨境多币种财务与履约指标v2.5发布方案.xlsx》（7个Sheet） ============
wb = openpyxl.Workbook()

# Sheet 1: 发布总览与门禁核验
ws = wb.active
ws.title = "发布总览与门禁核验"
r = add_title(ws, 1, "棉朵BloomBaby《跨境多币种财务与履约指标字典 v2.5》发布总览与合规门禁核验", 6)
r = add_note(ws, r, "版本v2.4→v2.5｜主口径USD（USD/CNY=7.10, EUR/CNY=7.80, MXN/CNY=0.41）｜生效：2026-01-01 00:00 UTC-0｜测算窗：2025-08~10", 6)
SUMMARY_ROWS = [
    ["版本升级", "v2.4 → v2.5", "委员会决议RES-CB-2025-1118（7/7通过）+ CFO/VP联签", "生效窗口：2026-01-01 00:00 UTC-0"],
    ["变更规模", "6项升级(UPG-01~06)", "影响v2.4字典12项中9项（沿用3项无变更），废止2项旧子口径并新增M-CB-LTSF-02", "旧口径保留只读至2026-06-30"],
    ["Q3旧口径净收入(v2.4)", f"${TOTAL['old_rev']:,.2f} USD", f"折合 ¥{to_cny(TOTAL['old_rev']):,.2f} CNY（×7.10）", "2025-08~10五渠道合计"],
    ["Q3新口径净收入(v2.5)", f"${TOTAL['new_rev']:,.2f} USD", f"折合 ¥{to_cny(TOTAL['new_rev']):,.2f} CNY；差异 {TOTAL['rev_diff']:+,.2f} USD ({TOTAL['rev_diff']/TOTAL['old_rev']*100:.2f}%，分母=旧净收入)", "剔除IOSS/IVA+退货对齐+汇率统一"],
    ["Q3毛利与毛利率(v2.4→v2.5)", f"${TOTAL['old_gp']:,.2f} ({TOTAL['old_gpm']:.2f}%) → ${TOTAL['new_gp']:,.2f} ({TOTAL['new_gpm']:.2f}%)",
     f"毛利额差异 {TOTAL['gp_diff']:+,.2f} USD（折合¥{to_cny(TOTAL['gp_diff']):+,.2f}）；毛利率变化 {TOTAL['gpm_diff_pp']:+.2f}pp",
     "分母分别为各口径净收入；含FBA长仓移除费/MX关税/税费/退货/汇率"],
    ["Q3贡献利润与利润率(v2.4→v2.5)", f"${TOTAL['old_cp']:,.2f} ({TOTAL['old_cm']:.2f}%) → ${TOTAL['new_cp']:,.2f} ({TOTAL['new_cm']:.2f}%)",
     f"贡献利润差异 {TOTAL['cp_diff']:+,.2f} USD（折合¥{to_cny(TOTAL['cp_diff']):+,.2f}）；贡献利润率变化 {TOTAL['cm_diff_pp']:+.2f}pp",
     "在毛利差基础上叠加TTS达人佣金+海外仓全口径+月度汇兑重估"],
    ["海外仓履约单均成本(v2.4→v2.5)", f"${TOTAL['old_ful_cpo']:.2f}/单 → ${TOTAL['new_ful_cpo']:.2f}/单",
     f"单均上升 +${TOTAL['ful_cpo_diff']:.2f}/单（+{TOTAL['ful_cpo_diff']/TOTAL['old_ful_cpo']*100:.1f}%，分母=v2.4单均成本${TOTAL['old_ful_cpo']:.2f}）",
     f"旧总履约${TOTAL['old_ful']:,.2f}/{TOTAL['old_orders']:,}面单 → 新总履约${TOTAL['new_ful']:,.2f}/{TOTAL['new_valid_orders']:,}有效单"],
    ["跨时区消费方迁移", f"{len(CONSUMERS)}个消费方（{len({c[3] for c in CONSUMERS})}大时区）", f"14个受影响+2个无变更沿用；其中{ext_single_n}个对外/高管报表强制v2.5单口径", f"含{len(BLOCKERS)}个阻塞项(BLK-01~04)，最晚12-20清零"],
    ["合规门禁核验(GR-01~08)", "6项通过 / 2项条件待清零", "GR-01~05、GR-07已通过；GR-06(4阻塞清零)与GR-08(12-22回滚压测)为12-24 Go/No-Go硬前置", "未达标则禁止元旦全局切流"],
]
r = put_table(ws, r, ["核验维度", "核心指标/状态", "对比/变动量化（含分母/CNY折算）", "口径与门禁说明"],
              SUMMARY_ROWS, widths=[26, 36, 52, 46])
r = add_title(ws, r, "GR-01~08 合规门禁逐条核验结果", 5)
put_table(ws, r, ["规则编号", "规则名称", "核验要求", "当前结论", "核验依据与待清零动作"],
          GOV_RULES, widths=[10, 24, 48, 16, 48])

# Sheet 2: 口径变更映射(UPG01-06)
ws = wb.create_sheet("口径变更映射(UPG01-06)")
r = add_title(ws, 1, "六项核心升级到指标字典 v2.5 完整映射与新旧口径对照", 10)
put_table(ws, r,
          ["变更编号", "升级主题", "变更类型", "涉及指标编码", "废止/替代旧口径", "申请部门", "v2.4旧口径痛点", "v2.5新口径规范", "表决结果", "影响域"],
          UPGRADES, widths=[10, 26, 22, 28, 30, 18, 42, 46, 14, 18])

# Sheet 3: Q3毛利与贡献利润测算
ws = wb.create_sheet("Q3毛利与贡献利润测算")
r = add_title(ws, 1, "Q3（2025-08~10）分渠道×分月新旧口径毛利率与贡献利润率双轨测算表（USD & CNY）", 15)
r = add_note(ws, r, "汇率基准：USD/CNY=7.10、EUR/CNY=7.80、MXN/CNY=0.41；毛利率=毛利÷对应口径净收入；贡献利润率=贡献利润÷对应口径净收入。", 15)
HDR3 = ["月份", "渠道", "旧净收入_USD", "新净收入_USD", "净收入差_USD", "旧毛利_USD", "新毛利_USD",
        "旧毛利率%", "新毛利率%", "毛利率差pp", "旧贡献利润_USD", "新贡献利润_USD",
        "旧贡献率%", "新贡献率%", "贡献率差pp"]
rows3 = []
for x in RECS:
    rows3.append([x["month"], x["ch"], x["old_rev_usd"], x["new_rev_usd"], x["rev_diff_usd"],
                  x["old_gp_usd"], x["new_gp_usd"], x["old_gpm"], x["new_gpm"], x["gpm_diff_pp"],
                  x["old_cp_usd"], x["new_cp_usd"], x["old_cm"], x["new_cm"], x["cm_diff_pp"]])
rows3.append(["Q3合计(USD)", "全5渠道", TOTAL["old_rev"], TOTAL["new_rev"], TOTAL["rev_diff"],
              TOTAL["old_gp"], TOTAL["new_gp"], TOTAL["old_gpm"], TOTAL["new_gpm"], TOTAL["gpm_diff_pp"],
              TOTAL["old_cp"], TOTAL["new_cp"], TOTAL["old_cm"], TOTAL["new_cm"], TOTAL["cm_diff_pp"]])
rows3.append(["Q3合计(CNY@7.10)", "全5渠道", to_cny(TOTAL["old_rev"]), to_cny(TOTAL["new_rev"]), to_cny(TOTAL["rev_diff"]),
              to_cny(TOTAL["old_gp"]), to_cny(TOTAL["new_gp"]), TOTAL["old_gpm"], TOTAL["new_gpm"], TOTAL["gpm_diff_pp"],
              to_cny(TOTAL["old_cp"]), to_cny(TOTAL["new_cp"]), TOTAL["old_cm"], TOTAL["new_cm"], TOTAL["cm_diff_pp"]])
r = put_table(ws, r, HDR3, rows3,
              fmts={3: "#,##0.00", 4: "#,##0.00", 5: "+#,##0.00;-#,##0.00;0.00",
                    6: "#,##0.00", 7: "#,##0.00", 8: "0.00", 9: "0.00", 10: "+0.00;-0.00;0.00",
                    11: "#,##0.00", 12: "#,##0.00", 13: "0.00", 14: "0.00", 15: "+0.00;-0.00;0.00"},
              widths=[16, 18, 14, 14, 14, 14, 14, 11, 11, 11, 14, 14, 11, 11, 11], bold_last=True)

r = add_title(ws, r, "按月汇总波动趋势（2025-08 vs 09 vs 10）", 15)
m_rows = []
for m in ["2025-08", "2025-09", "2025-10"]:
    g = BY_MONTH[m]
    m_rows.append([m, "全5渠道", g["old_rev"], g["new_rev"], g["rev_diff"],
                   g["old_gp"], g["new_gp"], g["old_gpm"], g["new_gpm"], g["gpm_diff_pp"],
                   g["old_cp"], g["new_cp"], g["old_cm"], g["new_cm"], g["cm_diff_pp"]])
r = put_table(ws, r, HDR3, m_rows,
              fmts={3: "#,##0.00", 4: "#,##0.00", 5: "+#,##0.00;-#,##0.00;0.00",
                    6: "#,##0.00", 7: "#,##0.00", 8: "0.00", 9: "0.00", 10: "+0.00;-0.00;0.00",
                    11: "#,##0.00", 12: "#,##0.00", 13: "0.00", 14: "0.00", 15: "+0.00;-0.00;0.00"},
              widths=[16, 18, 14, 14, 14, 14, 14, 11, 11, 11, 14, 14, 11, 11, 11])

r = add_title(ws, r, "按渠道Q3汇总影响对比", 15)
c_rows = []
for ch in ["Amazon US", "Amazon DE", "Shopify独立站", "TikTok Shop US", "Mercado Libre MX"]:
    g = BY_CHANNEL[ch]
    c_rows.append(["Q3合计", ch, g["old_rev"], g["new_rev"], g["rev_diff"],
                   g["old_gp"], g["new_gp"], g["old_gpm"], g["new_gpm"], g["gpm_diff_pp"],
                   g["old_cp"], g["new_cp"], g["old_cm"], g["new_cm"], g["cm_diff_pp"]])
put_table(ws, r, HDR3, c_rows,
          fmts={3: "#,##0.00", 4: "#,##0.00", 5: "+#,##0.00;-#,##0.00;0.00",
                6: "#,##0.00", 7: "#,##0.00", 8: "0.00", 9: "0.00", 10: "+0.00;-0.00;0.00",
                11: "#,##0.00", 12: "#,##0.00", 13: "0.00", 14: "0.00", 15: "+0.00;-0.00;0.00"},
          widths=[16, 18, 14, 14, 14, 14, 14, 11, 11, 11, 14, 14, 11, 11, 11])

# Sheet 4: 六项升级差异归因桥
ws = wb.create_sheet("六项升级差异归因桥")
r = add_title(ws, 1, "Q3（2025-08~10）毛利与贡献利润六项升级精确归因桥（USD，0.00误差闭合）", 9)
r = add_note(ws, r, "正值=利润增加，负值=利润减少；恒等式校验：旧指标 + Σ归因项 = 新指标（精确至0.01 USD）。", 9)
BRIDGE_ROWS = [
    ["v2.4 旧口径基线", TOTAL["old_rev"], TOTAL["old_gp"], TOTAL["old_cp"], to_cny(TOTAL["old_cp"]),
     f"旧毛利率{TOTAL['old_gpm']:.2f}% / 旧贡献率{TOTAL['old_cm']:.2f}%"],
    ["UPG-01 FBA长期仓储与移除费归属", 0.00, TOTAL["gp_imp_upg01"], TOTAL["cp_imp_upg01"], to_cny(TOTAL["cp_imp_upg01"]),
     "Amazon US/DE超180天长仓与移除费计入COGS，同步下拉毛利与贡献利润"],
    ["UPG-02 拉美MX/欧盟IOSS税费扣除", TOTAL["d_rev_upg02"], TOTAL["gp_imp_upg02"], TOTAL["cp_imp_upg02"], to_cny(TOTAL["cp_imp_upg02"]),
     f"收入剔税{TOTAL['d_rev_upg02']:,.2f} USD；MX清关关税入COGS {-TOTAL['d_cogs_upg02']:,.2f} USD（最大单向拉低项）"],
    ["UPG-03 TikTok Shop达人佣金计入贡献毛利", 0.00, 0.00, TOTAL["cp_imp_upg03"], to_cny(TOTAL["cp_imp_upg03"]),
     "TTS US达人佣金及付费寄样全额纳入变动费用，不影响毛利，专向扣减贡献利润"],
    ["UPG-04 跨境退货净冲减时点对齐", TOTAL["d_rev_upg04"], TOTAL["gp_imp_upg04"], TOTAL["cp_imp_upg04"], to_cny(TOTAL["cp_imp_upg04"]),
     f"UTC-0对齐扣减净收入{TOTAL['d_rev_upg04']:,.2f} USD，抵扣可售退货成本冲回+{-TOTAL['d_cogs_upg04']:,.2f} USD"],
    ["UPG-05 外币汇兑损益重估(汇率统一+敞口)", TOTAL["d_rev_upg05"], TOTAL["gp_imp_upg05"], TOTAL["cp_imp_upg05"], to_cny(TOTAL["cp_imp_upg05"]),
     f"收入汇率重算{TOTAL['d_rev_upg05']:+,.2f}、履约汇率差{-TOTAL['d_ful_fx_upg05']:+,.2f}、期末敞口重估损益{-TOTAL['fx_reval_loss']:+,.2f} USD"],
    ["UPG-06 海外仓履约单均成本全口径扩展", 0.00, 0.00, TOTAL["cp_imp_upg06"], to_cny(TOTAL["cp_imp_upg06"]),
     "补齐入库分拣+常规存储操作+逆向退件处置费，不影响毛利，专向扣减贡献利润"],
    ["v2.5 新口径合计(恒等式闭合校验)", TOTAL["new_rev"], TOTAL["new_gp"], TOTAL["new_cp"], to_cny(TOTAL["new_cp"]),
     f"新毛利率{TOTAL['new_gpm']:.2f}% / 新贡献率{TOTAL['new_cm']:.2f}%（校验差额=0.00）"],
]
r = put_table(ws, r, ["归因桥阶段/升级项", "净收入影响_USD", "毛利影响_USD", "贡献利润影响_USD", "贡献利润CNY等值(@7.10)", "经济逻辑与分项构成"],
              BRIDGE_ROWS, fmts={2: "+#,##0.00;-#,##0.00;0.00", 3: "+#,##0.00;-#,##0.00;0.00",
                                 4: "+#,##0.00;-#,##0.00;0.00", 5: "+#,##0.00;-#,##0.00;0.00"},
              widths=[36, 16, 16, 18, 22, 60], bold_last=True)

r = add_title(ws, r, "按渠道贡献利润六项差异归因矩阵（USD）", 9)
ch_br = []
for ch in ["Amazon US", "Amazon DE", "Shopify独立站", "TikTok Shop US", "Mercado Libre MX"]:
    g = BY_CHANNEL[ch]
    ch_br.append([ch, g["old_cp"], g["cp_imp_upg01"], g["cp_imp_upg02"], g["cp_imp_upg03"],
                  g["cp_imp_upg04"], g["cp_imp_upg05"], g["cp_imp_upg06"], g["new_cp"]])
put_table(ws, r, ["渠道", "旧贡献利润", "UPG01长仓移除", "UPG02税费扣除", "UPG03达人佣金",
                  "UPG04退货对齐", "UPG05汇兑重估", "UPG06履约扩展", "新贡献利润"],
          ch_br, fmts={i: "#,##0.00" for i in range(2, 10)},
          widths=[18, 14, 14, 14, 14, 14, 14, 14, 14])

# Sheet 5: 海外仓履约单均成本测算
ws = wb.create_sheet("海外仓履约单均成本测算")
r = add_title(ws, 1, "海外仓履约单均成本（M-CB-FUL-01）v2.4 vs v2.5 对比与四项费用拆分（Q3合计）", 12)
ful_rows = []
for ch in ["Amazon US", "Amazon DE", "Shopify独立站", "TikTok Shop US", "Mercado Libre MX"]:
    g = BY_CHANNEL[ch]
    rs = [x for x in RECS if x["ch"] == ch]
    ccy = CHANNEL_CCY[ch]
    inb_usd = d_sum(conv_new_usd(x["ful_inb_orig"], ccy) for x in rs)
    ops_usd = d_sum(conv_new_usd(x["ful_ops_orig"], ccy) for x in rs)
    rev_usd = d_sum(conv_new_usd(x["ful_rev_orig"], ccy) for x in rs)
    lm_new_usd = d_sum(conv_new_usd(x["ful_lm_orig"], ccy) for x in rs)
    ful_rows.append([ch, WAREHOUSE_MAP[ch], g["old_orders"], g["new_valid_orders"],
                     g["old_ful"], g["old_ful_cpo"], lm_new_usd, inb_usd, ops_usd, rev_usd,
                     g["new_ful"], g["new_ful_cpo"]])
tot_inb = d_sum(conv_new_usd(x["ful_inb_orig"], x["ccy"]) for x in RECS)
tot_ops = d_sum(conv_new_usd(x["ful_ops_orig"], x["ccy"]) for x in RECS)
tot_rev_h = d_sum(conv_new_usd(x["ful_rev_orig"], x["ccy"]) for x in RECS)
tot_lm_new = d_sum(conv_new_usd(x["ful_lm_orig"], x["ccy"]) for x in RECS)
ful_rows.append(["全渠道合计", "5大海外仓网", TOTAL["old_orders"], TOTAL["new_valid_orders"],
                 TOTAL["old_ful"], TOTAL["old_ful_cpo"], tot_lm_new, tot_inb, tot_ops, tot_rev_h,
                 TOTAL["new_ful"], TOTAL["new_ful_cpo"]])
put_table(ws, r,
          ["渠道", "海外仓", "v2.4面单数", "v2.5有效单量", "v2.4旧履约总成本_USD", "v2.4单均_USD",
           "尾程派送(新汇率)_USD", "入库分拣_USD", "常规存储操作_USD", "逆向退件处置_USD",
           "v2.5全口径履约_USD", "v2.5单均_USD"],
          ful_rows,
          fmts={3: "#,##0", 4: "#,##0", 5: "#,##0.00", 6: "0.00", 7: "#,##0.00",
                8: "#,##0.00", 9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00", 12: "0.00"},
          widths=[18, 20, 12, 12, 18, 12, 18, 14, 16, 16, 18, 12], bold_last=True)

# Sheet 6: 跨时区消费方迁移与阻塞处置
ws = wb.create_sheet("跨时区消费方迁移与阻塞处置")
r = add_title(ws, 1, "跨时区下游消费方迁移台账（16个消费方 × 5大时区）", 13)
r = put_table(ws, r,
              ["消费方ID", "消费方名称", "消费方类型", "区域与时区", "当地切换时刻(UTC-0映射)", "业务负责人",
               "引用指标", "对外单口径强制", "迁移改造动作", "当前状态", "关联阻塞ID", "计划完成日", "验证与备注"],
              CONSUMERS, widths=[10, 26, 14, 16, 22, 14, 28, 14, 36, 14, 10, 12, 30])
r = add_title(ws, r, "阻塞项清单与清零处置方案（BLK-01~04）", 10)
put_table(ws, r,
          ["阻塞ID", "消费方ID", "消费方名称", "时区", "阻塞根因描述", "影响等级", "处置方案", "责任人", "目标清零日", "兜底降级方案"],
          BLOCKERS, widths=[10, 10, 24, 9, 36, 18, 38, 16, 12, 34])

# Sheet 7: 双轨灰度与回滚预案
ws = wb.create_sheet("双轨灰度与回滚预案")
r = add_title(ws, 1, "《跨境指标字典 v2.5》双轨灰度、跨时区切流与熔断回滚预案", 5)
r = put_table(ws, r, ["阶段", "时间窗口", "核心执行动作", "牵头角色", "当前状态"],
              RELEASE_PHASES, widths=[20, 24, 58, 22, 18])
r = add_title(ws, r, "定量回滚熔断触发规则（GR-08，不追溯已披月报）", 5)
r = put_table(ws, r, ["触发ID", "触发场景", "定量熔断阈值", "分级响应", "30分决策/2小时恢复处置动作"],
              ROLLBACK_TRIGGERS, widths=[10, 22, 46, 18, 48])
r = add_title(ws, r, "发布审批签署链", 6)
put_table(ws, r, ["序号", "审批环节", "日期", "签署主体", "状态", "审批意见"], APPROVAL_CHAIN, widths=[8, 22, 16, 28, 18, 48])

deliv_path = os.path.join(DEL, "跨境多币种财务与履约指标v2.5发布方案.xlsx")
wb.save(deliv_path)
print("deliverable written:", os.listdir(DEL), os.path.getsize(deliv_path))

# ============ 9. 输出 tmp/stats.json（唯一真值快照） ============
cny_rev_diff_check = r2(to_cny(TOTAL["new_rev"]) - to_cny(TOTAL["old_rev"]))
assert cny_rev_diff_check == to_cny(TOTAL["rev_diff"]), f"CNY rev diff mismatch: {cny_rev_diff_check} vs {to_cny(TOTAL['rev_diff'])}"
assert r2(to_cny(TOTAL["new_gp"]) - to_cny(TOTAL["old_gp"])) == to_cny(TOTAL["gp_diff"])
assert r2(to_cny(TOTAL["new_cp"]) - to_cny(TOTAL["old_cp"])) == to_cny(TOTAL["cp_diff"])
assert r2(to_cny(TOTAL["new_ful"]) - to_cny(TOTAL["old_ful"])) == to_cny(TOTAL["ful_diff"])

stats = {
    "tid": TID,
    "brand": "棉朵BloomBaby",
    "version": {"from": "v2.4", "to": "v2.5", "effective": "2026-01-01 00:00 UTC-0",
                "dual_track": "2025-12-01~2025-12-31", "obs": "2026-01-01~2026-01-31",
                "retention_end": "2026-06-30", "go_nogo": "2025-12-24",
                "resolution": "RES-CB-2025-1118", "vote": "7/7"},
    "fx_anchors": {"USD_CNY": 7.10, "EUR_CNY": 7.80, "MXN_CNY": 0.41,
                   "EUR_USD_ref": round(7.80 / 7.10, 4), "MXN_USD_ref": round(0.41 / 7.10, 4),
                   "old_EUR_USD": 1.0850, "old_MXN_USD": 0.0595},
    "dictionary": {"v24_total": len(METRICS_V24), "affected": 9, "unchanged": 3,
                   "deprecated": ["M-CB-FUL-00", "旧M-CB-TAX-01"], "added": ["M-CB-LTSF-02"]},
    "upgrades_count": len(UPGRADES),
    "q3_total_usd": TOTAL,
    "q3_total_cny": {
        "old_rev": to_cny(TOTAL["old_rev"]), "new_rev": to_cny(TOTAL["new_rev"]), "rev_diff": to_cny(TOTAL["rev_diff"]),
        "old_gp": to_cny(TOTAL["old_gp"]), "new_gp": to_cny(TOTAL["new_gp"]), "gp_diff": to_cny(TOTAL["gp_diff"]),
        "old_cp": to_cny(TOTAL["old_cp"]), "new_cp": to_cny(TOTAL["new_cp"]), "cp_diff": to_cny(TOTAL["cp_diff"]),
        "old_ful": to_cny(TOTAL["old_ful"]), "new_ful": to_cny(TOTAL["new_ful"]), "ful_diff": to_cny(TOTAL["ful_diff"]),
    },
    "q3_by_month": BY_MONTH,
    "q3_by_channel": BY_CHANNEL,
    "fulfillment_breakdown_usd": {
        "last_mile_new_fx": tot_lm_new, "inbound": tot_inb, "storage_ops": tot_ops, "reverse_handling": tot_rev_h,
        "cpo_pct_increase_over_old": round(TOTAL["ful_cpo_diff"] / TOTAL["old_ful_cpo"] * 100, 1),
    },
    "consumers": {
        "total": len(CONSUMERS),
        "status_counts": status_counts,
        "external_single_track_count": ext_single_n,
        "blocked_count": len(BLOCKERS),
        "blocker_ids": [b[0] for b in BLOCKERS],
        "timezones": sorted({c[3] for c in CONSUMERS}),
    },
    "governance_gates": {
        "total": len(GOV_RULES),
        "passed": sum(1 for g in GOV_RULES if g[3] == "已通过"),
        "conditional_pending": sum(1 for g in GOV_RULES if g[3] != "已通过"),
        "pending_ids": [g[0] for g in GOV_RULES if g[3] != "已通过"],
    },
}

stats_path = os.path.join(TMP, "stats.json")
with open(stats_path, "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("stats.json written:", stats_path)
print("TOTAL USD:", TOTAL["old_rev"], "->", TOTAL["new_rev"], "GP:", TOTAL["old_gpm"], "% ->", TOTAL["new_gpm"],
      "% CM:", TOTAL["old_cm"], "% ->", TOTAL["new_cm"], "% FUL CPO:", TOTAL["old_ful_cpo"], "->", TOTAL["new_ful_cpo"])
