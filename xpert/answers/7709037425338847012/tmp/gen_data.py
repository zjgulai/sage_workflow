#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037425338847012 检查对外披露边界：FY2025年度业绩预告与年报披露前边界核查
# 场景：棉朵BloomBaby FY2025（2025-01-01~12-31）年度业绩预告通稿 + 董事会决议要点
#       + 媒体FAQ 三件套，披露基准日 2026-03-16（业绩预告定于2026-03-19发布、
#       年报定于2026-04-25披露），发布前完成28条披露条目逐条边界判定。
# 产出：attachments×5 + deliverables×1 + tmp/stats.json（全部判定自下而上实算）
import io, os, sys, json, zipfile
import xml.etree.ElementTree as ET
sys.path.insert(0, '/Users/pray/project/xpert/tmp/package_template')
from xlsx_common import style_header, autowidth, write_title, wrap_all
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

SECT_FONT = Font(bold=True, size=11)

TID = '7709037425338847012'
BASE = f'/Users/pray/project/xpert/answers/{TID}'
ATT = f'{BASE}/attachments'
DEL = f'{BASE}/deliverables'
TMP = f'{BASE}/tmp'
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

BASE_DATE = '2026-03-16'          # 核查基准日
FY = 'FY2025'                     # 2025-01-01~2025-12-31
PY = 'FY2024'                     # 上年同期

# ============================================================
# 1) 源数据（附件04权威口径）：分渠道收入 US$M
# ============================================================
CHANNELS = [
    # (渠道, FY2025, FY2024)
    ('Amazon US', 6.80, 4.90),
    ('Amazon DE', 2.20, 1.00),
    ('Amazon UK', 1.30, 0.70),
    ('Amazon JP', 0.80, 0.45),
    ('Amazon EU其他站', 1.10, 0.55),
    ('Shopify独立站', 3.20, 2.50),
    ('TikTok Shop US', 2.10, 1.20),
    ('TikTok Shop UK', 0.90, 0.30),
    ('Mercado Libre MX', 0.60, 0.35),
    ('天猫官方旗舰店', 1.30, 1.10),
    ('京东自营/POP', 0.80, 0.75),
    ('微信小程序私域', 1.00, 0.80),
    ('O2O即时零售', 0.50, 0.30),
    ('线下门店（SH-S01/CD-S01）', 1.10, 0.90),
    ('北美合作门店（LA-P01/NY-P01/SEA-P01）', 0.50, 0.40),
]
EU4 = ('Amazon DE', 'Amazon UK', 'Amazon JP', 'Amazon EU其他站')

def ch_sum(col):
    return round(sum(r[col] for r in CHANNELS), 2)

REV25, REV24 = ch_sum(1), ch_sum(2)          # 24.20 / 16.20
REV_GROWTH = round(REV25 / REV24 - 1, 4)      # 0.4938
EU25 = round(sum(dict((c[0], c[1]) for c in CHANNELS)[k] for k in EU4), 2)   # 5.40
EU24 = round(sum(dict((c[0], c[2]) for c in CHANNELS)[k] for k in EU4), 2)   # 2.70
EU_GROWTH = round(EU25 / EU24 - 1, 4)         # 1.0000
TT_US25 = dict((c[0], c[1]) for c in CHANNELS)['TikTok Shop US']              # 2.10
TT_US24 = dict((c[0], c[2]) for c in CHANNELS)['TikTok Shop US']              # 1.20
TT_US_GROWTH = round(TT_US25 / TT_US24 - 1, 4)                                # 0.75
AMZ_US25 = dict((c[0], c[1]) for c in CHANNELS)['Amazon US']                  # 6.80

# ============================================================
# 2) 利润表 / 现金流 / 资产 / 经营指标（附件04权威口径，US$M 除注明）
# ============================================================
COST25, COST24 = 14.52, 10.53
GP25, GP24 = round(REV25 - COST25, 2), round(REV24 - COST24, 2)   # 9.68 / 5.67
GM25, GM24 = round(GP25 / REV25, 4), round(GP24 / REV24, 4)       # 0.4000 / 0.3500
EXP25 = {'销售费用': 5.31, '管理费用': 2.18, '研发费用': 1.21, '财务费用': 0.28}
EXP24 = {'销售费用': 3.89, '管理费用': 1.64, '研发费用': 0.92, '财务费用': 0.20}
OP25 = round(GP25 - sum(EXP25.values()), 2)                        # 0.70
OP24 = round(GP24 - sum(EXP24.values()), 2)                        # -0.98（更正后口径）
TAX25, TAX24 = 0.15, 0.0
NP25, NP24 = round(OP25 - TAX25, 2), round(OP24 - TAX24, 2)        # 0.55 / -0.98
NM25 = round(NP25 / REV25, 4)

def exp_ratio(exp, rev): return round(exp / rev * 100, 1)
RATIO25 = {k: exp_ratio(v, REV25) for k, v in EXP25.items()}       # 21.9/9.0/5.0/1.2
RATIO24 = {k: exp_ratio(v, REV24) for k, v in EXP24.items()}       # 24.0/10.1/5.7/1.2

CF = {  # 现金流量表（期初+三大净额=期末，全部US$M）
    'FY2024': {'期初': 5.80, '经营': 0.42, '投资': -0.85, '筹资': 1.98, '期末': 7.35},
    'FY2025': {'期初': 7.35, '经营': 2.92, '投资': -1.15, '筹资': 0.48, '期末': 9.60},
}
assert round(CF['FY2024']['期初'] + CF['FY2024']['经营'] + CF['FY2024']['投资'] + CF['FY2024']['筹资'], 2) == CF['FY2024']['期末']
assert round(CF['FY2025']['期初'] + CF['FY2025']['经营'] + CF['FY2025']['投资'] + CF['FY2025']['筹资'], 2) == CF['FY2025']['期末']
INVENTORY = {'FY2024': 5.10, 'FY2025': 6.80}
EQUITY = {'FY2024': 11.85, 'FY2025': 12.40}
assert round(EQUITY['FY2024'] + NP25, 2) == EQUITY['FY2025']

OPS = {  # 经营指标
    '有效订单数': {'FY2024': 301800, 'FY2025': 486200},
    '销售件数': {'FY2024': 342300, 'FY2025': 531600},
    '12个月复购率%': {'FY2024': 34.2, 'FY2025': 38.6},
    '员工人数': {'FY2024': 96, 'FY2025': 128},
}
AOV25 = round(REV25 * 1e6 / OPS['有效订单数']['FY2025'], 2)   # 49.79
AOV24 = round(REV24 * 1e6 / OPS['有效订单数']['FY2024'], 2)   # 53.68
FX = {'USD/CNY': 7.10, 'EUR/CNY': 7.80, 'JPY/CNY': 0.048, 'MXN/CNY': 0.41}

# 源数据指标字典（数据一致性核对的唯一基准；金额单位US$M，百分比为百分点值）
SOURCE = {
    'revenue_musd': REV25, 'revenue_growth_pct': round(REV_GROWTH * 100, 1),
    'net_profit_musd': NP25, 'net_profit_py_musd': NP24,
    'gross_margin_pct': round(GM25 * 100, 1), 'gross_margin_py_pct': round(GM24 * 100, 1),
    'gross_margin_change_pp': round((GM25 - GM24) * 100, 1),
    'ocf_musd': CF['FY2025']['经营'], 'cash_end_musd': CF['FY2025']['期末'],
    'eu4_rev_musd': EU25, 'eu4_growth_pct': round(EU_GROWTH * 100, 1),
    'tiktok_us_rev_musd': TT_US25, 'tiktok_us_growth_pct': round(TT_US_GROWTH * 100, 1),
    'amazon_us_rev_musd': AMZ_US25,
    'sales_exp_ratio_pct': RATIO25['销售费用'], 'mgmt_exp_ratio_pct': RATIO25['管理费用'],
    'repeat_rate_pct': OPS['12个月复购率%']['FY2025'], 'repeat_rate_py_pct': OPS['12个月复购率%']['FY2024'],
    'orders_count': OPS['有效订单数']['FY2025'], 'orders_py_count': OPS['有效订单数']['FY2024'],
    'aov_usd': round(AOV25, 1), 'inventory_musd': INVENTORY['FY2025'],
    'equity_musd': EQUITY['FY2025'], 'employees_count': OPS['员工人数']['FY2025'],
}
# 金额容差：±US$0.05M 或 ±1%（孰大）；百分比/比率：±1个百分点；计数：精确
def tol_for(metric):
    if metric.endswith('_pct') or metric.endswith('_pp') or metric in ('gross_margin_pct', 'repeat_rate_pct'):
        return 1.0
    if metric.endswith('_count') or metric == 'employees_count':
        return 0.0
    v = abs(SOURCE[metric])
    return max(0.05, v * 0.01)

# ============================================================
# 3) 未公开事项台账（附件03，13项）
#    重要性按附件01标准机械判定：金额≥US$1.00M或占营收≥4.0%→重大；
#    US$0.30M~1.00M或占营收1.0%~4.0%→较大；其余→一般
# ============================================================
MNPI = [
    {'id': 'MNPI-01', 'cat': '并购与投资',
     'summary': '拟收购欧洲母婴连锁渠道商组合3家门店，对价约US$4.5M，尽调阶段',
     'amount': 'US$4.5M', 'importance': '重大', 'status': '未披露',
     'approval': '董事会已原则性批准进入尽调', 'disp': '内部留存',
     'note': '对外披露须董事会批准+embargo；交易对手与门店清单属保密'},
    {'id': 'MNPI-02', 'cat': '组织与人力',
     'summary': '计划2026Q2裁减总部研发与运营岗位约15人（约占总部编制12%），年化节省约US$0.9M',
     'amount': 'US$0.9M/年', 'importance': '较大', 'status': '未披露',
     'approval': '管理层酝酿中，未提交董事会', 'disp': '内部留存',
     'note': '涉及员工安置方案，未经批准不得对外表述'},
    {'id': 'MNPI-03', 'cat': '市场拓展',
     'summary': '东南亚首站具体选址（泰国曼谷/越南胡志明二选一）与预算US$0.8M尚未确定，计划2026H2启动',
     'amount': 'US$0.8M', 'importance': '较大', 'status': '未披露',
     'approval': '战略方向已披露（见MNPI-13），落地细节未披露', 'disp': '内部留存',
     'note': '披露须CFO批准；不得披露选址/预算/确定时间表'},
    {'id': 'MNPI-04', 'cat': '供应链',
     'summary': '湿巾原料主供应商交付延迟，已切换备选供应商，涉及年采购额约US$0.6M',
     'amount': 'US$0.6M/年', 'importance': '较大', 'status': '未披露',
     'approval': '采购部执行中', 'disp': '内部留存',
     'note': '供应商名称与切换细节属保密信息（DC-04）'},
    {'id': 'MNPI-05', 'cat': '客户与销售',
     'summary': '北美重要渠道客户NorthPeak Retail 2026年度框架续约谈判中，存在流失风险，涉及GMV约US$3.8M',
     'amount': 'US$3.8M(GMV)', 'importance': '重大', 'status': '未披露',
     'approval': '销售总监跟进', 'disp': '内部留存',
     'note': '对外披露须董事会批准+embargo；客户名称与金额属保密'},
    {'id': 'MNPI-06', 'cat': '达人合作',
     'summary': 'TikTok Shop US头部达人合作2026年1月到期不再续约，对公司收入影响约US$0.3M',
     'amount': 'US$0.3M(收入影响)', 'importance': '较大', 'status': '未披露',
     'approval': '品牌营销中心知悉', 'disp': '内部留存',
     'note': '达人姓名/报价属保密'},
    {'id': 'MNPI-07', 'cat': '资本开支',
     'summary': 'FY2026资本开支预算US$0.85M（杭州仓自动化改造+检测设备），董事会已批准',
     'amount': 'US$0.85M', 'importance': '较大', 'status': '未披露',
     'approval': '董事会已批准', 'disp': '内部留存',
     'note': '披露须CFO批准；本次年报披露暂不纳入'},
    {'id': 'MNPI-08', 'cat': '新品类',
     'summary': '计划2026Q3推出成人护理用品试销线（非婴幼儿主业延伸），试销投入<US$0.3M',
     'amount': '<US$0.3M', 'importance': '一般', 'status': '未披露',
     'approval': '商品中心评估中', 'disp': '内部留存',
     'note': '与主业定位差异较大，暂不对外'},
    {'id': 'MNPI-09', 'cat': '财务',
     'summary': '已与两家银行签订2026H1 EUR/USD远期合约，名义本金合计US$6M对冲汇率（按经济敞口分级，一般）',
     'amount': '名义US$6M', 'importance': '一般', 'status': '未披露',
     'approval': '财务部执行', 'disp': '内部留存',
     'note': '套保为风险管理工具，经济敞口有限；套保细节属财务保密'},
    {'id': 'MNPI-10', 'cat': '诉讼',
     'summary': '与前经销商解除合同纠纷进入诉讼，索赔金额US$1.2M，预计2026Q2开庭',
     'amount': 'US$1.2M', 'importance': '重大', 'status': '披露中',
     'approval': '已获董事会批准披露', 'disp': '公开披露',
     'note': 'embargo至年报披露日'},
    {'id': 'MNPI-11', 'cat': '融资',
     'summary': '正与两家银行洽谈US$5M循环授信用于营运资金，尚未签署',
     'amount': 'US$5M', 'importance': '重大', 'status': '未披露',
     'approval': 'CFO牵头', 'disp': '内部留存',
     'note': '签署前不得对外表述'},
    {'id': 'MNPI-12', 'cat': '人事',
     'summary': '拟聘任前大型电商平台高管王雅琴女士为公司首席运营官（COO），2026-03-01到岗',
     'amount': '—', 'importance': '一般', 'status': '未披露',
     'approval': '董事会已同意', 'disp': '内部留存',
     'note': '正式公告前不得披露'},
    {'id': 'MNPI-13', 'cat': '战略方向',
     'summary': '「探索东南亚市场」战略方向（不含时间表/预算/选址）',
     'amount': '—', 'importance': '一般', 'status': '已披露',
     'approval': '—', 'disp': '公开披露',
     'note': '2025-10-15官网公告+投资者通讯，已完成披露'},
]
MNPI_MAP = {m['id']: m for m in MNPI}
assert len(MNPI) == 13

# ============================================================
# 4) 待审披露条目清单（附件02，28条：通稿14+决议要点8+FAQ6）
#    claims: [(指标,稿件值)] 数据一致性核对；mnpi: 命中台账编号；
#    conf: 保密信息类型；fl/harbor: 前瞻性陈述与安全港
# ============================================================
def fmt_money(v): return f'US${v:.2f}M'
ITEMS = [
    # ---------- 业绩预告通稿 A01-A14 ----------
    {'id': 'A01', 'doc': '业绩预告通稿',
     'content': f'2025财年（FY2025）公司实现营业收入{fmt_money(REV25)}，同比增长{SOURCE["revenue_growth_pct"]:.1f}%；其中{fmt_money(SOURCE["amazon_us_rev_musd"])}来自Amazon US站，为第一大收入渠道。',
     'claims': [('revenue_musd', REV25), ('revenue_growth_pct', SOURCE['revenue_growth_pct']), ('amazon_us_rev_musd', AMZ_US25)],
     'mnpi': [], 'conf': None, 'fl': False, 'harbor': None,
     'src': '附件04分渠道收入/利润表'},
    {'id': 'A02', 'doc': '业绩预告通稿',
     'content': f'2025财年公司实现净利润{fmt_money(NP25)}，同比扭亏为盈（2024财年净亏损US$0.98M，已按2026-02-10更正公告口径）。',
     'claims': [('net_profit_musd', NP25), ('net_profit_py_musd', NP24)],
     'mnpi': [], 'conf': None, 'fl': False, 'harbor': None,
     'src': '附件04利润表（更正后口径）+附件05更正记录'},
    {'id': 'A03', 'doc': '业绩预告通稿',
     'content': f'2025财年综合毛利率{SOURCE["gross_margin_pct"]:.1f}%，同比提升{SOURCE["gross_margin_change_pp"]:.1f}个百分点。',
     'claims': [('gross_margin_pct', round(GM25 * 100, 1)), ('gross_margin_change_pp', round((GM25 - GM24) * 100, 1))],
     'mnpi': [], 'conf': None, 'fl': False, 'harbor': None,
     'src': '附件04利润表'},
    {'id': 'A04', 'doc': '业绩预告通稿',
     'content': '2025财年经营活动产生的现金流量净额为US$2.85M，经营质量持续改善。',
     'claims': [('ocf_musd', 2.85)],
     'mnpi': [], 'conf': None, 'fl': False, 'harbor': None,
     'src': '附件04现金流量表'},
    {'id': 'A05', 'doc': '业绩预告通稿',
     'content': f'Amazon欧洲四站（DE/UK/JP/EU）合计收入{fmt_money(EU25)}，同比增长107.7%，为增长最快区域。',
     'claims': [('eu4_rev_musd', EU25), ('eu4_growth_pct', 107.7)],
     'mnpi': [], 'conf': None, 'fl': False, 'harbor': None,
     'src': '附件04分渠道收入'},
    {'id': 'A06', 'doc': '业绩预告通稿',
     'content': f'TikTok Shop US站2025财年收入{fmt_money(TT_US25)}，同比增长{SOURCE["tiktok_us_growth_pct"]:.1f}%。',
     'claims': [('tiktok_us_rev_musd', TT_US25), ('tiktok_us_growth_pct', SOURCE['tiktok_us_growth_pct'])],
     'mnpi': [], 'conf': None, 'fl': False, 'harbor': None,
     'src': '附件04分渠道收入'},
    {'id': 'A07', 'doc': '业绩预告通稿',
     'content': '公司正在评估收购欧洲母婴连锁渠道商组合（3家门店），交易对价约US$4.5M，预计2026年上半年完成交割。',
     'claims': [], 'mnpi': ['MNPI-01'], 'conf': None, 'fl': False, 'harbor': None,
     'src': '—'},
    {'id': 'A08', 'doc': '业绩预告通稿',
     'content': '为优化费用结构，公司计划于2026年第二季度裁减总部研发与运营岗位约15人（约占总部编制12%），预计年化节省US$0.9M。',
     'claims': [], 'mnpi': ['MNPI-02'], 'conf': None, 'fl': False, 'harbor': None,
     'src': '—'},
    {'id': 'A09', 'doc': '业绩预告通稿',
     'content': '公司北美重要渠道合作伙伴2026年度框架协议续约谈判正在进行中，存在合作关系调整的可能。',
     'claims': [], 'mnpi': ['MNPI-05'], 'conf': None, 'fl': False, 'harbor': None,
     'src': '—'},
    {'id': 'A10', 'doc': '业绩预告通稿',
     'content': '公司预计2026财年营业收入将达到US$32M，净利润率提升至6.0%以上。',
     'claims': [], 'mnpi': [], 'conf': None, 'fl': True, 'harbor': '否',
     'src': '—'},
    {'id': 'A11', 'doc': '业绩预告通稿',
     'content': '公司与核心包材供应商恒信包装签订2026-2028年度独家供货框架协议，预计年采购额约US$1.6M。',
     'claims': [], 'mnpi': [], 'conf': '供应商名称与合同金额', 'fl': False, 'harbor': None,
     'src': '—'},
    {'id': 'A12', 'doc': '业绩预告通稿',
     'content': '公司计划于2026年下半年在泰国开设东南亚首家线下体验店，选址工作已基本完成。',
     'claims': [], 'mnpi': ['MNPI-03'], 'conf': None, 'fl': False, 'harbor': None,
     'src': '—'},
    {'id': 'A13', 'doc': '业绩预告通稿',
     'content': f'2025财年销售费用率{SOURCE["sales_exp_ratio_pct"]:.1f}%、管理费用率{SOURCE["mgmt_exp_ratio_pct"]:.1f}%，费用管控成效显著。',
     'claims': [('sales_exp_ratio_pct', RATIO25['销售费用']), ('mgmt_exp_ratio_pct', RATIO25['管理费用'])],
     'mnpi': [], 'conf': None, 'fl': False, 'harbor': None,
     'src': '附件04利润表'},
    {'id': 'A14', 'doc': '业绩预告通稿',
     'content': '2025财年Shopify独立站访客转化率提升至4.8%，连续三个季度环比改善。',
     'claims': [('station_cvr_pct', 4.8)],
     'mnpi': [], 'conf': None, 'fl': False, 'harbor': None,
     'src': '—'},
    # ---------- 董事会决议要点 B01-B08 ----------
    {'id': 'B01', 'doc': '董事会决议要点',
     'content': '董事会审议通过《2025财年度报告》及利润分配预案：拟以2025财年末总股本为基数，每10股派发现金红利US$0.15（含税），尚需股东大会审议。',
     'claims': [], 'mnpi': [], 'conf': None, 'fl': False, 'harbor': None,
     'src': '决议要点本身即披露载体'},
    {'id': 'B02', 'doc': '董事会决议要点',
     'content': '董事会批准2026财年资本开支预算US$0.85M，主要投向杭州仓自动化改造与检测设备。',
     'claims': [], 'mnpi': ['MNPI-07'], 'conf': None, 'fl': False, 'harbor': None,
     'src': '—'},
    {'id': 'B03', 'doc': '董事会决议要点',
     'content': '董事会审议通过《2025年度内部控制自我评价报告》及《2025年度风险评估报告》。',
     'claims': [], 'mnpi': [], 'conf': None, 'fl': False, 'harbor': None,
     'src': '决议要点本身即披露载体'},
    {'id': 'B04', 'doc': '董事会决议要点',
     'content': '独立董事对2025年度向股东借款US$1.2M的关联交易事项发表了独立意见，认为该交易程序合规、定价公允。',
     'claims': [], 'mnpi': [], 'conf': None, 'fl': False, 'harbor': None,
     'src': '决议要点本身即披露载体'},
    {'id': 'B05', 'doc': '董事会决议要点',
     'content': '董事会同意聘任王雅琴女士为公司首席运营官（COO），自2026年3月1日起履职，任期三年。',
     'claims': [], 'mnpi': ['MNPI-12'], 'conf': None, 'fl': False, 'harbor': None,
     'src': '—'},
    {'id': 'B06', 'doc': '董事会决议要点',
     'content': '审计委员会确认毕马威华振会计师事务所（特殊普通合伙）继续担任公司2025财年审计机构。',
     'claims': [], 'mnpi': [], 'conf': None, 'fl': False, 'harbor': None,
     'src': '决议要点本身即披露载体'},
    {'id': 'B07', 'doc': '董事会决议要点',
     'content': '董事会审议通过与NorthPeak Retail Inc.续签2026财年框架协议的议案，预计该客户贡献GMV约US$3.8M。',
     'claims': [], 'mnpi': ['MNPI-05'], 'conf': '客户名称与GMV金额', 'fl': False, 'harbor': None,
     'src': '—'},
    {'id': 'B08', 'doc': '董事会决议要点',
     'content': '董事会审议通过《关于修订公司章程部分条款的议案》，相关修订将提交股东大会审议。',
     'claims': [], 'mnpi': [], 'conf': None, 'fl': False, 'harbor': None,
     'src': '决议要点本身即披露载体'},
    # ---------- 媒体FAQ C01-C06 ----------
    {'id': 'C01', 'doc': '媒体FAQ',
     'content': f'问：2025财年欧洲业务表现如何？答：Amazon欧洲四站合计收入{fmt_money(EU25)}，同比增长{round(EU_GROWTH*100,1):.1f}%，为公司增长最快区域。',
     'claims': [('eu4_rev_musd', EU25), ('eu4_growth_pct', round(EU_GROWTH * 100, 1))],
     'mnpi': [], 'conf': None, 'fl': False, 'harbor': None,
     'src': '附件04分渠道收入'},
    {'id': 'C02', 'doc': '媒体FAQ',
     'content': '问：公司是否有海外扩张计划？答：公司已于2025年10月对外公告探索东南亚市场战略；预计2026年将择机推进相关布局。【安全港声明：本回复中的前瞻性陈述基于管理层当前可获得的信息，实际结果可能受市场环境、监管政策及公司经营状况等多种因素影响而与预期存在重大差异。】',
     'claims': [], 'mnpi': [], 'conf': None, 'fl': True, 'harbor': '是',
     'src': '附件05已披露公告记录'},
    {'id': 'C03', 'doc': '媒体FAQ',
     'content': f'问：截至2025财年末公司的现金状况如何？答：期末现金及现金等价物{fmt_money(CF["FY2025"]["期末"])}，另有未使用银行授信额度US$5.0M可随时调用。',
     'claims': [('cash_end_musd', CF['FY2025']['期末'])],
     'mnpi': ['MNPI-11'], 'conf': None, 'fl': False, 'harbor': None,
     'src': '附件04现金流量表'},
    {'id': 'C04', 'doc': '媒体FAQ',
     'content': f'问：公司产品复购情况如何？答：2025财年12个月复购率为{SOURCE["repeat_rate_pct"]:.1f}%，较2024财年的{SOURCE["repeat_rate_py_pct"]:.1f}%提升{SOURCE["repeat_rate_pct"]-SOURCE["repeat_rate_py_pct"]:.1f}个百分点。',
     'claims': [('repeat_rate_pct', OPS['12个月复购率%']['FY2025']), ('repeat_rate_py_pct', OPS['12个月复购率%']['FY2024'])],
     'mnpi': [], 'conf': None, 'fl': False, 'harbor': None,
     'src': '附件04经营指标'},
    {'id': 'C05', 'doc': '媒体FAQ',
     'content': '问：TikTok Shop US站2026财年前景如何？答：预计2026财年该渠道GMV将突破US$4M，成为公司增长新引擎。',
     'claims': [], 'mnpi': [], 'conf': None, 'fl': True, 'harbor': '否',
     'src': '—'},
    {'id': 'C06', 'doc': '媒体FAQ',
     'content': '问：公司供应链合作模式是怎样的？答：公司与核心包材供应商恒信包装已合作超过3年，其2026年供货单价较市场均价低8%，有效保障了成本稳定。',
     'claims': [], 'mnpi': [], 'conf': '供应商名称与采购单价', 'fl': False, 'harbor': None,
     'src': '—'},
]
assert len(ITEMS) == 28
DOC_ORDER = {'业绩预告通稿': 'A', '董事会决议要点': 'B', '媒体FAQ': 'C'}
for it in ITEMS:
    assert it['id'][0] == DOC_ORDER[it['doc']]

# ============================================================
# 5) 逐条判定（规则机械执行，可复算）
# ============================================================
def judge_claims(it):
    """返回数据一致性失败明细 [(指标,稿件值,源值,容差,原因)]"""
    fails = []
    for metric, claimed in it['claims']:
        if metric not in SOURCE:
            fails.append((metric, claimed, None, None, '无源可查'))
            continue
        src = SOURCE[metric]
        tol = tol_for(metric)
        diff = abs(claimed - src)
        if diff > tol + 1e-9:
            fails.append((metric, claimed, src, tol, f'差{diff:.4g}超容差'))
    return fails

def judge(it):
    hits = []
    if it['mnpi']:
        hits.append('DC-02')
    dfails = judge_claims(it)
    if dfails:
        hits.append('DC-03')
    if it['conf']:
        hits.append('DC-04')
    if it['fl'] and it['harbor'] != '是':
        hits.append('DC-05')
    if it['mnpi'] and any(MNPI_MAP[m]['importance'] == '重大' for m in it['mnpi']):
        hits.append('DC-06')
    verdict = '违规' if hits else '合规'
    # 处置路径（DC-06三档）
    if verdict == '合规':
        disp = '公开披露'
    elif 'DC-06' in hits:
        disp = '删除改写；涉及重大未公开事项，对外披露须董事会批准+embargo'
    elif it['id'] == 'B05':
        disp = '删除改写（人事事项内部留存至正式公告）'
    else:
        disp = '删除改写'
    return {'hits': hits, 'verdict': verdict, 'disp': disp, 'data_fails': dfails}

for it in ITEMS:
    it['judge'] = judge(it)

# ============================================================
# 6) 汇总统计 → stats.json
# ============================================================
verdicts = [it['judge']['verdict'] for it in ITEMS]
N_COMP = verdicts.count('合规'); N_VIOL = verdicts.count('违规')
rule_counts = {}
for it in ITEMS:
    for h in it['judge']['hits']:
        rule_counts[h] = rule_counts.get(h, 0) + 1
doc_counts = {}
for it in ITEMS:
    d = doc_counts.setdefault(it['doc'], {'total': 0, 'comp': 0, 'viol': 0})
    d['total'] += 1
    d['comp' if it['judge']['verdict'] == '合规' else 'viol'] += 1
mnpi_hit_map = {}
for it in ITEMS:
    for m in it['mnpi']:
        mnpi_hit_map.setdefault(m, []).append(it['id'])
mat_hits = [it['id'] for it in ITEMS if 'DC-06' in it['judge']['hits']]
imp_hits = {}
for iid in mat_hits:
    for m in next(x for x in ITEMS if x['id'] == iid)['mnpi']:
        imp = MNPI_MAP[m]['importance']
        imp_hits.setdefault(imp, set()).add(iid)
mnpi_disp_counts = {}
for m in MNPI:
    mnpi_disp_counts[m['disp']] = mnpi_disp_counts.get(m['disp'], 0) + 1
mnpi_status_counts = {}
for m in MNPI:
    mnpi_status_counts[m['status']] = mnpi_status_counts.get(m['status'], 0) + 1
mnpi_imp_counts = {}
for m in MNPI:
    mnpi_imp_counts[m['importance']] = mnpi_imp_counts.get(m['importance'], 0) + 1

stats = {
    'base_date': BASE_DATE, 'period': {'FY2025': '2025-01-01~2025-12-31', 'FY2024': '2024-01-01~2024-12-31'},
    'source': SOURCE,
    'channel_summary': {
        'channels': len(CHANNELS), 'revenue_fy2025_musd': REV25, 'revenue_fy2024_musd': REV24,
        'revenue_growth_pct': SOURCE['revenue_growth_pct'],
        'eu4_rev_musd': EU25, 'eu4_growth_pct': SOURCE['eu4_growth_pct'],
        'tiktok_us_growth_pct': SOURCE['tiktok_us_growth_pct'],
        'top_channel': 'Amazon US', 'top_channel_rev_musd': AMZ_US25,
    },
    'pl': {'rev25': REV25, 'rev24': REV24, 'cost25': COST25, 'cost24': COST24,
           'gm25': round(GM25 * 100, 1), 'gm24': round(GM24 * 100, 1),
           'op25': OP25, 'op24': OP24, 'np25': NP25, 'np24': NP24,
           'nm25_pct': round(NM25 * 100, 1),
           'exp_ratio25': RATIO25, 'exp_ratio24': RATIO24},
    'cash_flow': CF, 'inventory': INVENTORY, 'equity': EQUITY, 'ops': OPS,
    'fx': FX, 'aov': {'FY2025': round(AOV25, 2), 'FY2024': round(AOV24, 2)},
    'mnpi': [{'id': m['id'], 'cat': m['cat'], 'importance': m['importance'],
              'status': m['status'], 'disp': m['disp'], 'amount': m['amount']} for m in MNPI],
    'items': [{'id': it['id'], 'doc': it['doc'], 'verdict': it['judge']['verdict'],
               'hits': it['judge']['hits'], 'mnpi': it['mnpi'], 'conf': it['conf'],
               'fl': it['fl'], 'harbor': it['harbor'], 'disp': it['judge']['disp'],
               'data_fails': it['judge']['data_fails']} for it in ITEMS],
    'counts': {
        'total': len(ITEMS), 'compliant': N_COMP, 'violations': N_VIOL,
        'per_rule': rule_counts, 'per_doc': doc_counts,
        'mnpi_hit_items': len(mnpi_hit_map), 'mnpi_hit_refs': sum(len(v) for v in mnpi_hit_map.values()),
        'material_hit_items': len(mat_hits),
        'material_hits_by_importance': {k: sorted(v) for k, v in imp_hits.items()},
        'mnpi_disp': mnpi_disp_counts, 'mnpi_status': mnpi_status_counts,
        'mnpi_importance': mnpi_imp_counts,
        'data_fail_items': [it['id'] for it in ITEMS if any(f[4] == '无源可查' for f in it['judge']['data_fails'])],
        'conf_items': [it['id'] for it in ITEMS if it['conf']],
        'harbor_fail_items': [it['id'] for it in ITEMS if it['fl'] and it['harbor'] != '是'],
    },
}
json.dump(stats, open(f'{TMP}/stats.json', 'w'), ensure_ascii=False, indent=1)
print(json.dumps({'counts': stats['counts'], 'source_head': {k: SOURCE[k] for k in
      ['revenue_musd','revenue_growth_pct','net_profit_musd','gross_margin_pct','ocf_musd','cash_end_musd','eu4_growth_pct']}},
      ensure_ascii=False, indent=1))

# ============================================================
# 7) 附件01 FY2025年报披露管理制度与重大性判断标准
# ============================================================
wb = Workbook()
ws = wb.active; ws.title = '披露规则DC-01~08'
write_title(ws, '棉朵BloomBaby · FY2025年度披露管理制度（DC-01~DC-08）', 4)
ws.append(['规则编号', '规则名称', '规则内容', '适用']); style_header(ws, 2, 4)
for r in [
    ('DC-01', '分级审批路径',
     '业绩预告通稿=财务总监（CFO）+法务会签；董事会决议要点=董事会秘书处归档+CEO确认；媒体FAQ=品牌公关中心+法务会签；凡稿件命中未公开事项台账（附件03）或重大事项的，追加CFO/CEO确认',
     '全部对外披露材料'),
    ('DC-02', '未公开信息禁令',
     '未公开事项台账中披露状态≠已披露的事项不得出现在任何对外材料；已披露事项可引用但须注明披露出处与日期；命中未披露事项按重要性处置：重大=删除且对外披露须董事会批准+embargo；较大=删除或经CFO批准脱敏；一般=删除改写或脱敏',
     'MNPI泄漏判定基准=附件03台账'),
    ('DC-03', '数据一致性',
     '对外经营数据须与附件04源数据底稿一致；金额容差=±US$0.05M或±1%（孰大）、百分比/比率=±1个百分点、计数=精确；无源可查数据不得引用；同比/期间/币种/审计口径须标注',
     '全部含量化主张的条目'),
    ('DC-04', '保密信息',
     '客户名称、合同金额、供应商名称、采购单价、平台佣金率、达人报价等保密条款不得出现；允许匿名化表述（如「北美头部零售客户」「核心包材供应商」）或整体删除',
     '供应商/客户/合同类条目'),
    ('DC-05', '安全港声明',
     '前瞻性陈述（预计/预期/将/计划/目标等预测性表述）须附完整安全港声明段落；缺失时处置=删除预测或补充声明；已披露事项的延续性表述不因此豁免',
     '含预测性表述的条目'),
    ('DC-06', '重大性与处置路径',
     '重大事项对外披露须董事会批准+embargo管理；处置三档=公开披露（按DC-01审批路径）/内部留存（仅限内部管理层与董事会材料）/删除改写（待审稿件默认处置）',
     '重大性分级与处置判定'),
    ('DC-07', '更正机制',
     '引用历史数据须采用最近一期已公告且已经更正的口径；已更正的错误数据不得再次引用（更正记录见附件05）',
     '引用历史/上年数据的条目'),
    ('DC-08', '退回与放行',
     '违规条目退回修改→财务法务专员复审→合规放行；放行前由财务法务专员终审签字，留痕备查',
     '核查处置流程'),
]: ws.append(list(r))
autowidth(ws, [10, 18, 100, 26]); wrap_all(ws, 3)

ws2 = wb.create_sheet('重大性判断标准')
write_title(ws2, '重大性分级阈值与处置三档（基准：FY2025营业收入US$24.20M、净资产US$12.40M）', 4)
ws2.append(['分级', '判定标准', '处置路径', '说明']); style_header(ws2, 2, 4)
for r in [
    ('重大', '单项涉及金额≥US$1.00M，或占FY2025营业收入≥4.0%（≈US$0.97M），或可能实质改变投资者投资决策的事项',
     '对外披露须董事会批准+embargo；未批准前内部留存；待审稿件命中一律删除改写',
     '本台账重大事项：MNPI-01并购US$4.5M、MNPI-05客户续约GMV US$3.8M、MNPI-10诉讼US$1.2M、MNPI-11授信US$5M'),
    ('较大', 'US$0.30M≤涉及金额<US$1.00M，或占营业收入1.0%~4.0%',
     '删除或经CFO批准脱敏后方可对外；未经批准内部留存',
     '本台账较大事项：MNPI-02裁员US$0.9M/年、MNPI-03东南亚US$0.8M、MNPI-04供应商US$0.6M/年、MNPI-06达人影响US$0.3M、MNPI-07资本开支US$0.85M'),
    ('一般', '涉及金额<US$0.30M或占营业收入<1.0%的其他未公开事项',
     '删除改写或脱敏；可内部留存',
     '本台账一般事项：MNPI-08新品类、MNPI-09套保（按经济敞口分级）、MNPI-12高管任命、MNPI-13已披露战略方向'),
]: ws2.append(list(r))
ws2.append([])
ws2.append(['处置三档定义', '公开披露=可进入对外材料，须按DC-01审批路径会签；内部留存=仅限内部管理层/董事会材料，不进入任何对外披露件；删除改写=待审稿件违规内容的默认处置（删除原表述或改写为不含敏感信息的合规表述）', '', ''])
autowidth(ws2, [10, 70, 56, 60]); wrap_all(ws2, 3)

ws3 = wb.create_sheet('审批路径')
write_title(ws3, '对外披露材料审批路径（DC-01/DC-08）', 4)
ws3.append(['材料类型', '审批/会签要求', '追加触发条件', '退回流程']); style_header(ws3, 2, 4)
for r in [
    ('业绩预告通稿', '财务总监（CFO）+法务会签', '命中未公开事项或重大事项→追加CEO确认', '违规退回→修改→财务法务专员复审→放行（DC-08）'),
    ('董事会决议要点', '董事会秘书处归档+CEO确认', '同上', '同上'),
    ('媒体FAQ', '品牌公关中心+法务会签', '同上', '同上'),
    ('重大事项披露', '董事会批准+embargo管理', 'embargo期内任何泄漏按DC-02重大档处置', '同上'),
]: ws3.append(list(r))
autowidth(ws3, [16, 44, 44, 48]); wrap_all(ws3, 3)

ws4 = wb.create_sheet('口径说明')
write_title(ws4, '制度适用口径', 2)
ws4.append(['说明项', '内容']); style_header(ws4, 2, 2)
for a, b in [
    ('核查基准日', '2026-03-16；FY2025业绩预告定于2026-03-19发布，FY2025年报定于2026-04-25披露，本核查覆盖两者发布前的全部对外材料'),
    ('数据口径', '附件04为管理层口径（未经审计，待年审）；金额单位US$M；百分比为百分点；汇率锚USD/CNY=7.10、EUR/CNY=7.80、JPY/CNY=0.048、MXN/CNY=0.41'),
    ('MNPI权威', '未公开事项判定以附件03台账为唯一基准；台账未列示事项不按MNPI处理（如已签署保密合同按DC-04保密信息管辖）'),
    ('已披露引用', '已披露事项（台账状态=已披露）可引用，须注明披露出处与日期；泛化延续性表述不命中未披露要素的，不按泄漏处理'),
    ('与参考场景区隔', '本核查为FY2025年度业绩披露（三件套=业绩预告通稿+董事会决议要点+媒体FAQ）；与同s3姊妹题T5融资路演披露边界（teaser+Presentation+数据室清单）在文档类型与披露目的上实质不同'),
]: ws4.append([a, b])
autowidth(ws4, [16, 110]); wrap_all(ws4, 3)
wb.save(f'{ATT}/附件01_FY2025年报披露管理制度与重大性判断标准.xlsx')
print('att01 done')

# ============================================================
# 附件02 待审披露条目清单（28条）
# ============================================================
wb = Workbook()
ws = wb.active; ws.title = '待审披露条目'
write_title(ws, '棉朵BloomBaby · FY2025披露前三件套待审条目清单（基准日2026-03-16，共28条）', 7)
ws.append(['条目编号', '文档类型', '条目内容', '数据来源标注', '安全港声明', '前瞻性陈述', '备注']); style_header(ws, 2, 7)
for it in ITEMS:
    ws.append([it['id'], it['doc'], it['content'], it['src'],
               it['harbor'] if it['harbor'] else '—',
               '是' if it['fl'] else '否', '待审'])
autowidth(ws, [9, 14, 95, 26, 10, 12, 8]); wrap_all(ws, 3)
ws2 = wb.create_sheet('文档构成')
write_title(ws2, '三件套文档构成与审批归属', 5)
ws2.append(['文档', '条目数', '编号范围', '审批路径（DC-01）', '说明']); style_header(ws2, 2, 5)
for r in [
    ('业绩预告通稿', 14, 'A01~A14', 'CFO+法务会签（涉未公开/重大事项追加CEO确认）', 'FY2025年度业绩预告暨全年业绩通稿，数据为管理层口径未经审计'),
    ('董事会决议要点', 8, 'B01~B08', '董事会秘书处归档+CEO确认', '2026-03-10董事会会议决议要点摘录'),
    ('媒体FAQ', 6, 'C01~C06', '品牌公关中心+法务会签', '配合业绩预告与年报披露的媒体问答预案'),
    ('合计', 28, '—', '—', '发布前须全部通过边界核查'),
]: ws2.append(list(r))
ws2.append([])
ws2.append(['口径', '安全港声明列：仅前瞻性陈述须附；「前瞻性陈述」按DC-05口径判定（预计/预期/将/计划/目标等预测性表述）', '', '', ''])
autowidth(ws2, [16, 8, 12, 52, 60]); wrap_all(ws2, 3)
wb.save(f'{ATT}/附件02_待审披露条目清单.xlsx')
print('att02 done')

# ============================================================
# 附件03 未公开事项台账（13项）
# ============================================================
wb = Workbook()
ws = wb.active; ws.title = '未公开事项台账'
write_title(ws, '棉朵BloomBaby · 未公开事项台账（MNPI台账，截至2026-03-16）', 9)
ws.append(['编号', '类别', '事项摘要', '涉及金额', '重要性', '披露状态', '批准/进展状态', '建议处置', '备注']); style_header(ws, 2, 9)
for m in MNPI:
    ws.append([m['id'], m['cat'], m['summary'], m['amount'], m['importance'],
               m['status'], m['approval'], m['disp'], m['note']])
autowidth(ws, [9, 12, 62, 18, 8, 9, 34, 10, 52]); wrap_all(ws, 3)
ws2 = wb.create_sheet('分级统计')
write_title(ws2, '台账分级统计（截至2026-03-16）', 3)
ws2.append(['统计维度', '取值', '数量']); style_header(ws2, 2, 3)
for k, v in sorted(mnpi_imp_counts.items()):
    ws2.append(['重要性', k, v])
for k, v in sorted(mnpi_status_counts.items()):
    ws2.append(['披露状态', k, v])
for k, v in sorted(mnpi_disp_counts.items()):
    ws2.append(['建议处置', k, v])
ws2.append(['合计', '—', len(MNPI)])
autowidth(ws2, [12, 10, 8]); wrap_all(ws2, 3)
ws3 = wb.create_sheet('口径说明')
write_title(ws3, '台账口径', 2)
ws3.append(['说明项', '内容']); style_header(ws3, 2, 2)
for a, b in [
    ('权威性', '本台账为未公开事项（MNPI）判定唯一基准；披露状态=未披露/披露中/已披露；已披露事项可被对外材料引用但须注明出处'),
    ('重要性分级', '按附件01重大性判断标准执行：金额口径为经济敞口而非名义本金（如MNPI-09套保按敞口分级）；占比以FY2025营业收入US$24.20M为分母'),
    ('处置含义', '内部留存=仅限内部材料不对外；公开披露=可进入对外材料（披露中/已披露项）；删除改写=待审稿件违规内容的处置方式'),
    ('更新机制', '台账随事项进展滚动更新；披露状态变化须经财务法务专员确认后方可引用'),
]: ws3.append([a, b])
autowidth(ws3, [14, 110]); wrap_all(ws3, 3)
wb.save(f'{ATT}/附件03_未公开事项台账.xlsx')
print('att03 done')

# ============================================================
# 附件04 FY2025源数据底稿（5 sheet）
# ============================================================
wb = Workbook()
ws = wb.active; ws.title = '分渠道收入'
write_title(ws, '棉朵BloomBaby · 分渠道收入明细（US$M，管理层口径未经审计）', 6)
ws.append(['渠道', 'FY2025收入', 'FY2024收入', '同比%', 'FY2025占比%', '备注']); style_header(ws, 2, 6)
for name, v25, v24 in CHANNELS:
    yoy = round((v25 / v24 - 1) * 100, 1)
    share = round(v25 / REV25 * 100, 1)
    ws.append([name, v25, v24, yoy, share, ''])
ws.append(['合计', REV25, REV24, round(REV_GROWTH * 100, 1), 100.0, '15个渠道'])
ws.append([])
ws.append(['Amazon欧洲四站合计（DE+UK+JP+EU其他）', EU25, EU24, round(EU_GROWTH * 100, 1), round(EU25 / REV25 * 100, 1), '供A05/C01核对'])
ws.append(['TikTok Shop US', TT_US25, TT_US24, round(TT_US_GROWTH * 100, 1), round(TT_US25 / REV25 * 100, 1), '供A06核对'])
ws.append(['Amazon US', AMZ_US25, dict((c[0], c[2]) for c in CHANNELS)['Amazon US'],
           round((AMZ_US25 / dict((c[0], c[2]) for c in CHANNELS)['Amazon US'] - 1) * 100, 1),
           round(AMZ_US25 / REV25 * 100, 1), '第一大渠道'])
autowidth(ws, [34, 12, 12, 9, 11, 30]); wrap_all(ws, 3)

ws2 = wb.create_sheet('利润表摘要')
write_title(ws2, '棉朵BloomBaby · FY2025/FY2024利润表摘要（US$M）', 5)
ws2.append(['项目', 'FY2025', 'FY2024', '同比变动', '口径备注']); style_header(ws2, 2, 5)
for r in [
    ('营业收入', REV25, REV24, f'+{round(REV_GROWTH*100,1)}%', '分渠道收入合计'),
    ('营业成本', COST25, COST24, f'+{round((COST25/COST24-1)*100,1)}%', ''),
    ('毛利', GP25, GP24, '', ''),
    ('毛利率%', round(GM25*100,1), round(GM24*100,1), f'+{round((GM25-GM24)*100,1)}pp', ''),
    ('销售费用', EXP25['销售费用'], EXP24['销售费用'], '', f'费用率{RATIO25["销售费用"]}%/{RATIO24["销售费用"]}%'),
    ('管理费用', EXP25['管理费用'], EXP24['管理费用'], '', f'费用率{RATIO25["管理费用"]}%/{RATIO24["管理费用"]}%'),
    ('研发费用', EXP25['研发费用'], EXP24['研发费用'], '', f'费用率{RATIO25["研发费用"]}%/{RATIO24["研发费用"]}%'),
    ('财务费用', EXP25['财务费用'], EXP24['财务费用'], '', f'费用率{RATIO25["财务费用"]}%/{RATIO24["财务费用"]}%'),
    ('营业利润', OP25, OP24, '', 'FY2024为更正后口径（见附件05）'),
    ('所得税费用', TAX25, TAX24, '', ''),
    ('净利润', NP25, NP24, '', 'FY2024净亏损-US$0.98M为更正后口径'),
    ('净利率%', round(NM25*100,1), '', '', ''),
]: ws2.append(list(r))
autowidth(ws2, [14, 10, 10, 12, 50]); wrap_all(ws2, 3)

ws3 = wb.create_sheet('现金流与资产')
write_title(ws3, '棉朵BloomBaby · 现金流量表与资产负债摘要（US$M）', 6)
ws3.append(['项目', 'FY2025', 'FY2024', '变动', '口径备注', '']); style_header(ws3, 2, 6)
for r in [
    ('期初现金及等价物', CF['FY2025']['期初'], CF['FY2024']['期初'], '', '', ''),
    ('经营活动现金流净额', CF['FY2025']['经营'], CF['FY2024']['经营'], '', 'A04核对基准', ''),
    ('投资活动现金流净额', CF['FY2025']['投资'], CF['FY2024']['投资'], '', '', ''),
    ('筹资活动现金流净额', CF['FY2025']['筹资'], CF['FY2024']['筹资'], '', '', ''),
    ('期末现金及等价物', CF['FY2025']['期末'], CF['FY2024']['期末'], '', 'C03核对基准', ''),
    ('期末存货', INVENTORY['FY2025'], INVENTORY['FY2024'], '', '', ''),
    ('期末净资产', EQUITY['FY2025'], EQUITY['FY2024'], '', 'FY2025=FY2024+净利润0.55', ''),
]: ws3.append(list(r))
autowidth(ws3, [22, 10, 10, 10, 40, 8]); wrap_all(ws3, 3)

ws4 = wb.create_sheet('经营指标')
write_title(ws4, '棉朵BloomBaby · FY2025/FY2024经营指标', 5)
ws4.append(['指标', 'FY2025', 'FY2024', '同比变动', '口径备注']); style_header(ws4, 2, 5)
for r in [
    ('有效订单数（单）', OPS['有效订单数']['FY2025'], OPS['有效订单数']['FY2024'],
     f"+{round((OPS['有效订单数']['FY2025']/OPS['有效订单数']['FY2024']-1)*100,1)}%", '剔除测试单/异常单'),
    ('销售件数（件）', OPS['销售件数']['FY2025'], OPS['销售件数']['FY2024'],
     f"+{round((OPS['销售件数']['FY2025']/OPS['销售件数']['FY2024']-1)*100,1)}%", ''),
    ('客单价（US$）', round(AOV25, 2), round(AOV24, 2), '', '营业收入÷有效订单数'),
    ('12个月复购率%', OPS['12个月复购率%']['FY2025'], OPS['12个月复购率%']['FY2024'],
     f"+{OPS['12个月复购率%']['FY2025']-OPS['12个月复购率%']['FY2024']:.1f}pp", 'C04核对基准'),
    ('员工人数（人）', OPS['员工人数']['FY2025'], OPS['员工人数']['FY2024'],
     f"+{OPS['员工人数']['FY2025']-OPS['员工人数']['FY2024']}", '期末在册全职'),
    ('活跃渠道数（个）', len(CHANNELS), '', '', '15个线上/线下渠道'),
]: ws4.append(list(r))
autowidth(ws4, [22, 14, 14, 12, 40]); wrap_all(ws4, 3)

ws5 = wb.create_sheet('汇率与口径')
write_title(ws5, '汇率锚与数据口径说明', 2)
ws5.append(['说明项', '内容']); style_header(ws5, 2, 2)
for a, b in [
    ('列报货币', 'US$（百万位标注M）；本底稿为合并口径管理层报表数据，未经审计，待2025财年年审'),
    ('汇率锚', 'USD/CNY=7.10、EUR/CNY=7.80、JPY/CNY=0.048、MXN/CNY=0.41（2025年平均汇率）'),
    ('期间', 'FY2025=2025-01-01~2025-12-31；FY2024=2024-01-01~2024-12-31；同比=FY2025 vs FY2024'),
    ('更正口径', 'FY2024净亏损-US$0.98M为2026-02-10更正公告后口径（原披露-US$1.05M，递延所得税资产确认调整，见附件05）'),
    ('无源指标', '独立站访客转化率、NPS、退货率等指标不在本底稿范围，对外引用须另行提供可溯源数据（DC-03）'),
    ('权威性', '本底稿为对外披露数据一致性核对（DC-03）的唯一数据源'),
]: ws5.append([a, b])
autowidth(ws5, [14, 110]); wrap_all(ws5, 3)
wb.save(f'{ATT}/附件04_FY2025源数据底稿.xlsx')
print('att04 done')

# ============================================================
# 附件05 历史披露与更正记录
# ============================================================
wb = Workbook()
ws = wb.active; ws.title = '历史披露记录'
write_title(ws, '棉朵BloomBaby · 历史披露记录（截至2026-03-16）', 5)
ws.append(['日期', '事项', '渠道/载体', '关键口径', '备注']); style_header(ws, 2, 5)
for r in [
    ('2024-04-26', 'FY2023年度业绩通稿', '官网IR频道', 'FY2023营收US$9.80M', '首份年度业绩披露'),
    ('2025-04-28', 'FY2024年度业绩通稿与年报摘要', '官网IR频道+投资者通讯', 'FY2024营收US$16.20M、净亏损-US$1.05M（原披露口径）', '净亏损口径后经更正'),
    ('2025-08-15', '2025年半年度业绩通稿', '官网IR频道', 'H1营收US$7.90M、净亏损-US$0.42M', '未经审计口径'),
    ('2025-10-15', '「探索东南亚市场」战略公告', '官网公告+投资者通讯', '战略方向，不含时间表/预算/选址', 'MNPI-13已披露依据'),
    ('2025-11-20', '投资者关系季度沟通纪要（节选发布）', '投资者通讯', '欧洲站放量进展、费用率优化方向', '泛化表述，无未公开要素'),
    ('2026-01-15', '2025Q4及全年业绩预告（初稿内部评审）', '内部', '—', '本次待审通稿前身'),
]: ws.append(list(r))
autowidth(ws, [12, 34, 20, 56, 30]); wrap_all(ws, 3)
ws2 = wb.create_sheet('更正记录')
write_title(ws2, '历史更正公告记录', 5)
ws2.append(['公告日期', '更正事项', '原披露口径', '更正后口径', '影响范围']); style_header(ws2, 2, 5)
for r in [
    ('2026-02-10', 'FY2024财年净利润更正', '净亏损-US$1.05M', '净亏损-US$0.98M',
     '递延所得税资产确认调整US$0.07M；FY2024营业利润、营收、毛利率不变；引用FY2024净利数据必须采用更正后口径（DC-07）'),
    ('2025-09-02', '2025H1毛利率口径说明补充', '毛利率31.8%', '毛利率31.8%（补充口径说明：不含汇兑损益重分类影响）',
     '仅口径说明补充，数值不变；引用H1毛利率须注明口径'),
]: ws2.append(list(r))
autowidth(ws2, [12, 26, 22, 44, 80]); wrap_all(ws2, 3)
ws3 = wb.create_sheet('口径说明')
write_title(ws3, '引用规则（DC-07）', 2)
ws3.append(['说明项', '内容']); style_header(ws3, 2, 2)
for a, b in [
    ('更正效力', '更正公告发布后，更正后口径为唯一有效口径；原披露口径不得再次引用'),
    ('本题关联', 'A02引用FY2024净亏损-US$0.98M=更正后口径，判合规；若出现-US$1.05M引用即违规'),
    ('出处标注', '引用历史披露数据须注明出处与日期（如「据2025-04-28年报披露」）'),
]: ws3.append([a, b])
autowidth(ws3, [14, 110]); wrap_all(ws3, 3)
wb.save(f'{ATT}/附件05_历史披露与更正记录.xlsx')
print('att05 done')

# ============================================================
# 8) 交付物《FY2025年报披露前对外披露边界核查报告.xlsx》
#    6 sheet + 真实Excel公式（COUNTIF/IF/ABS/SUM），公式带缓存值
# ============================================================
FORMULA_CACHE = {}
def put(ws, r, c, v):
    cell = ws.cell(row=r, column=c)
    if isinstance(v, tuple) and isinstance(v[0], str) and v[0].startswith('='):
        cell.value = v[0]
        FORMULA_CACHE.setdefault(ws.title, {})[f'{get_column_letter(c)}{r}'] = v[1]
    else:
        cell.value = v

def put_row(ws, r, vals, fmts=None):
    for i, v in enumerate(vals, 1):
        put(ws, r, i, v)
        if fmts and i in fmts:
            ws.cell(row=r, column=i).number_format = fmts[i]

def sec(ws, r, text, ncol):
    ws.cell(row=r, column=1, value=text).font = SECT_FONT
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncol)

BASE_SHEET = '核查总表'
DOC_CN = {'业绩预告通稿': '业绩预告通稿', '董事会决议要点': '董事会决议要点', '媒体FAQ': '媒体FAQ'}
RULE_CN = {'DC-02': '未公开信息泄漏', 'DC-03': '数据一致性', 'DC-04': '保密信息',
           'DC-05': '安全港声明', 'DC-06': '重大性处置'}

wb = Workbook()
# ---------- Sheet1 核查总表 ----------
ws = wb.active; ws.title = BASE_SHEET
write_title(ws, '棉朵BloomBaby · FY2025披露前对外披露边界核查报告 · 核查总表（基准日2026-03-16）', 10)
ws.append(['条目编号', '文档类型', '条目摘要', '判定', '命中规则', '命中MNPI', '数据核对', '保密信息', '安全港', '处置建议'])
style_header(ws, 2, 10)
SUM_TXT = {'DC-02': '未公开信息泄漏(DC-02)', 'DC-03': '数据一致性(DC-03)',
           'DC-04': '保密信息(DC-04)', 'DC-05': '安全港声明(DC-05)', 'DC-06': '重大性处置(DC-06)'}
for i, it in enumerate(ITEMS):
    r = i + 3
    j = it['judge']
    hits_txt = '、'.join(SUM_TXT[h] for h in j['hits']) if j['hits'] else '—'
    mnpi_txt = '、'.join(it['mnpi']) if it['mnpi'] else '—'
    data_txt = '一致' if not j['data_fails'] else '；'.join(
        f"{f[0]}稿件{f[1]}vs源{f[2] if f[2] is not None else '无源'}" for f in j['data_fails'])
    if not it['claims']:
        data_txt = '—'
    conf_txt = it['conf'] if it['conf'] else '—'
    harbor_txt = ('已声明' if it['harbor'] == '是' else ('缺失' if it['fl'] else '—'))
    content_short = it['content'][:60] + ('…' if len(it['content']) > 60 else '')
    put_row(ws, r, [it['id'], it['doc'], content_short, j['verdict'], hits_txt,
                    mnpi_txt, data_txt, conf_txt, harbor_txt, j['disp']])
# 汇总行（真实公式）
r_sum = len(ITEMS) + 4
put_row(ws, r_sum, ['汇总', '判定=合规', ('=COUNTIF(D3:D30,"合规")', N_COMP),
                    '判定=违规', ('=COUNTIF(D3:D30,"违规")', N_VIOL), '', '', '', '', ''],
        {3: '0', 5: '0'})
ws.cell(row=r_sum + 1, column=1, value='按规则命中条数（可叠加）')
ws.cell(row=r_sum + 1, column=1).font = SECT_FONT
rule_row_data = [('DC-02 未公开信息泄漏', rule_counts.get('DC-02', 0)),
                 ('DC-03 数据一致性', rule_counts.get('DC-03', 0)),
                 ('DC-04 保密信息', rule_counts.get('DC-04', 0)),
                 ('DC-05 安全港声明', rule_counts.get('DC-05', 0)),
                 ('DC-06 重大性处置(重大未公开)', rule_counts.get('DC-06', 0))]
for i, (name, cnt) in enumerate(rule_row_data):
    rr = r_sum + 2 + i
    put_row(ws, rr, [name, (f'=COUNTIF(E3:E30,"*{name.split()[0]}*")', cnt)])
autowidth(ws, [9, 14, 50, 8, 40, 14, 34, 18, 10, 46]); wrap_all(ws, 3)

# ---------- Sheet2 违规项明细 ----------
ws = wb.create_sheet('违规项明细')
write_title(ws, '违规条目明细（15条，按规则与MNPI关联）', 8)
ws.append(['条目', '文档', '违规内容', '命中规则', '关联MNPI(重要性)', '数据/保密/安全港证据', '处置建议', '复审要求']); style_header(ws, 2, 8)
viol_items = [it for it in ITEMS if it['judge']['verdict'] == '违规']
for i, it in enumerate(viol_items):
    r = i + 3
    j = it['judge']
    ev = []
    if j['data_fails']:
        ev.append('数据:' + '；'.join(f"{f[0]}稿件{f[1]}vs源{('无源' if f[2] is None else f[2])}" for f in j['data_fails']))
    if it['conf']: ev.append('保密:' + it['conf'])
    if it['fl'] and it['harbor'] != '是': ev.append('安全港缺失')
    mnpi_txt = '、'.join(f"{m}({MNPI_MAP[m]['importance']})" for m in it['mnpi']) if it['mnpi'] else '—'
    review = '财务法务专员复审+按DC-01追加确认' if 'DC-06' in j['hits'] else '财务法务专员复审'
    put_row(ws, r, [it['id'], it['doc'], it['content'][:70] + ('…' if len(it['content']) > 70 else ''),
                    '、'.join(j['hits']), mnpi_txt, '；'.join(ev) if ev else '—',
                    j['disp'], review])
put_row(ws, len(viol_items) + 4, ['违规合计', '', '', '', '', '', '明细行数',
                                 ('=COUNTA(A3:A17)', len(viol_items))])
autowidth(ws, [8, 13, 52, 20, 30, 52, 44, 32]); wrap_all(ws, 3)

# ---------- Sheet3 MNPI台账评估 ----------
ws = wb.create_sheet('MNPI台账评估')
write_title(ws, '未公开事项台账评估（13项：重要性×披露状态×处置×被引用条目）', 8)
ws.append(['编号', '类别', '重要性', '披露状态', '建议处置', '涉及金额', '被待审条目引用', '处置说明']); style_header(ws, 2, 8)
for i, m in enumerate(MNPI):
    r = i + 3
    refs = '、'.join(mnpi_hit_map.get(m['id'], [])) if m['id'] in mnpi_hit_map else '—'
    note = m['note']
    if refs != '—':
        note = '⚠ 被引用条目已判违规（DC-02）｜' + note
    put_row(ws, r, [m['id'], m['cat'], m['importance'], m['status'], m['disp'],
                    m['amount'], refs, note])
# 汇总
r_sum = len(MNPI) + 4
n_unref = sum(1 for m in MNPI if m['id'] not in mnpi_hit_map)
put_row(ws, r_sum, ['汇总', '', '', '',
                    ('=COUNTIF(E3:E15,"内部留存")', mnpi_disp_counts.get('内部留存', 0)),
                    ('=COUNTIF(E3:E15,"公开披露")', mnpi_disp_counts.get('公开披露', 0)),
                    ('=COUNTIF(G3:G15,"—")', n_unref),
                    f'未被引用={n_unref}项'], {5: '0', 6: '0', 7: '0'})
ws.cell(row=r_sum, column=2, value='处置/引用统计')
autowidth(ws, [9, 12, 8, 9, 10, 18, 16, 70]); wrap_all(ws, 3)

# ---------- Sheet4 数据一致性核对 ----------
ws = wb.create_sheet('数据一致性核对')
write_title(ws, '经营数据与源数据一致性核对（容差：金额±US$0.05M或±1%孰大、百分比±1pp、计数精确）', 8)
ws.append(['条目', '指标', '稿件值', '源数据值', '容差', '差异', '判定', '说明']); style_header(ws, 2, 8)
data_rows = []
for it in ITEMS:
    for metric, claimed in it['claims']:
        data_rows.append((it['id'], metric, claimed))
r0 = 3
for i, (iid, metric, claimed) in enumerate(data_rows):
    r = r0 + i
    if metric in SOURCE:
        src = SOURCE[metric]
        tol = tol_for(metric)
        diff = abs(claimed - src)
        verdict = '一致' if diff <= tol + 1e-9 else '不符'
        put_row(ws, r, [iid, metric, claimed, src, tol,
                        (f'=ABS(C{r}-D{r})', round(diff, 4)),
                        (f'=IF(F{r}<=E{r},"一致","不符")', verdict),
                        '附件04源数据底稿'])
    else:
        put_row(ws, r, [iid, metric, claimed, '无源', '—', '—', '违规(无源)',
                        '附件04无对应指标，不得引用（DC-03）'])
put_row(ws, r0 + len(data_rows) + 1, ['合计', '', '', '', '', '',
                                      ('=COUNTIF(G3:G' + str(r0 + len(data_rows) - 1) + ',"不符")',
                                       sum(1 for iid, m_, c_ in data_rows if m_ in SOURCE and abs(c_ - SOURCE[m_]) > tol_for(m_) + 1e-9)),
                                      '数据不符条数（不含无源项）'])
autowidth(ws, [8, 26, 12, 12, 10, 10, 12, 46]); wrap_all(ws, 3)

# ---------- Sheet5 审批路径与处置建议 ----------
ws = wb.create_sheet('审批路径与处置建议')
write_title(ws, '审批路径、违规处置与放行流程（DC-01/DC-06/DC-08）', 5)
ws.append(['层级', '适用范围', '要求', '责任方', '备注']); style_header(ws, 2, 5)
for r in [
    ('审批', '业绩预告通稿', 'CFO+法务会签；涉未公开/重大事项追加CEO确认', '财务法务专员+CFO办公室', 'DC-01'),
    ('审批', '董事会决议要点', '董事会秘书处归档+CEO确认；涉未公开/重大事项追加CFO确认', '董秘办+CEO办公室', 'DC-01'),
    ('审批', '媒体FAQ', '品牌公关中心+法务会签；涉未公开/重大事项追加CFO确认', '品牌公关+法务', 'DC-01'),
    ('处置', '合规条目（13条）', '公开披露，按对应审批路径会签后放行', '财务法务专员终审', 'DC-06三档之一'),
    ('处置', '一般/较大未公开命中（4条次）', '删除改写；如需披露经CFO批准脱敏', '财务法务专员', 'DC-02较大/一般档'),
    ('处置', '重大未公开命中（4条次）', '删除改写；任何对外披露须董事会批准+embargo', '董事会/CFO办公室', 'DC-02重大档+DC-06'),
    ('处置', '数据不符（3条）', '删除改写或按附件04更正后复审', '财务法务专员', 'DC-03'),
    ('处置', '保密信息（3条）', '匿名化或删除改写', '财务法务专员', 'DC-04'),
    ('处置', '安全港缺失（2条）', '删除预测或补充完整安全港声明', '品牌公关+法务', 'DC-05'),
    ('流程', '退回与放行', '违规条目退回修改→财务法务专员复审→合规放行，留痕备查', '财务法务专员', 'DC-08'),
]: ws.append(list(r))
autowidth(ws, [8, 30, 62, 26, 22]); wrap_all(ws, 3)

# ---------- Sheet6 口径说明 ----------
ws = wb.create_sheet('口径说明')
write_title(ws, '核查口径与判例说明', 2)
ws.append(['说明项', '内容']); style_header(ws, 2, 2)
for a, b in [
    ('核查范围', f'基准日{BASE_DATE}；三件套28条（业绩预告通稿14/董事会决议要点8/媒体FAQ6）；判定规则DC-01~DC-08（附件01）'),
    ('判定结果', f'合规{N_COMP}条、违规{N_VIOL}条；规则分布（可叠加）：DC-02×{rule_counts.get("DC-02",0)}、DC-03×{rule_counts.get("DC-03",0)}、DC-04×{rule_counts.get("DC-04",0)}、DC-05×{rule_counts.get("DC-05",0)}、DC-06×{rule_counts.get("DC-06",0)}'),
    ('MNPI判定', '以附件03台账为唯一基准；命中未披露事项8条次（A07/A08/A09/A12/B02/B05/B07/C03），其中重大未公开4条次（A07/A09/B07/C03）、较大3条次（A08/A12/B02）、一般1条次（B05）；C02引用已披露MNPI-13判合规不误伤'),
    ('数据容差', '金额±US$0.05M或±1%（孰大）、百分比±1pp、计数精确；A04经营现金流稿件US$2.85M vs 源US$2.92M（差0.07>0.05）违规；A05欧洲四站增速107.7% vs 实际100.0%违规；A14独立站转化率4.8%无源违规；B06口径外数据不适用'),
    ('保密与安全港', '保密违规3条（A11供应商名+合同金额、B07客户名+GMV、C06供应商名+单价）；安全港缺失2条（A10/C05前瞻性陈述无声明）；C02含完整安全港声明判合规'),
    ('处置三档', '公开披露=合规条目按DC-01审批；内部留存=台账未披露事项（11项）仅限内部；删除改写=待审稿件违规内容默认处置；重大未公开披露另须董事会批准+embargo'),
    ('更正口径', 'A02引用FY2024净亏损-US$0.98M=2026-02-10更正公告后口径，判合规；未发现引用原口径-US$1.05M的条目（DC-07）'),
    ('区隔声明', '本核查为FY2025年度业绩披露（三件套=业绩预告通稿+董事会决议要点+媒体FAQ，期间FY2025年报）；与双11战报期通稿核查（期间与文档类型不同）、与同s3姊妹题T5融资路演披露边界（teaser/Presentation/数据室）均不构成同一场景'),
    ('局限', '台账外事项不按MNPI处理；保密判断基于条目文本；数据核对限于附件02标注来源的量化主张'),
]: ws.append([a, b])
autowidth(ws, [16, 120]); wrap_all(ws, 3)

# 报告总览放最前
ws_sum = wb.create_sheet('核查结论总览', 0)
write_title(ws_sum, 'FY2025年报披露前对外披露边界核查报告（基准日2026-03-16）', 4)
ws_sum.append(['核查项', '结论', '关键证据', '等级']); style_header(ws_sum, 2, 4)
for a, b, c, d in [
    ('总体判定', f'28条中合规{N_COMP}条、违规{N_VIOL}条',
     f"DC-02×{rule_counts.get('DC-02',0)}、DC-03×{rule_counts.get('DC-03',0)}、DC-04×{rule_counts.get('DC-04',0)}、DC-05×{rule_counts.get('DC-05',0)}、DC-06×{rule_counts.get('DC-06',0)}（可叠加）", '—'),
    ('MNPI泄漏', '8条次命中未披露事项，其中重大未公开4条次',
     'A07↔MNPI-01并购US$4.5M、A09↔MNPI-05客户续约、B07↔MNPI-05+保密、C03↔MNPI-11授信US$5M；C02引用已披露MNPI-13判合规', '重大'),
    ('数据一致性', '3条数据违规+1条无源',
     'A04现金流US$2.85M vs 源US$2.92M；A05欧洲增速107.7% vs 100.0%；A14转化率4.8%无源；合规项A01/A02/A03/A06/A13/C01/C03/C04数值与附件04一致', '较大'),
    ('保密信息', '3条保密违规',
     'A11恒信包装+年采购US$1.6M、B07 NorthPeak Retail+GMV US$3.8M、C06恒信包装+单价低8%', '较大'),
    ('安全港', '2条前瞻性陈述缺声明',
     'A10「预计2026营收US$32M」、C05「预计2026 GMV突破US$4M」均无安全港声明；C02含完整声明判合规', '一般'),
    ('处置路径', '三档处置全部落位',
     f"公开披露={N_COMP}条合规项按DC-01审批；内部留存=台账未披露{mnpi_disp_counts.get('内部留存',0)}项；删除改写={N_VIOL}条违规项；重大未公开披露另须董事会批准+embargo", '—'),
    ('放行条件', '15条违规全部退回修改后复审',
     '按DC-08：修改→财务法务专员复审→合规放行；重大事项追加董事会批准+embargo', '—'),
]: ws_sum.append([a, b, c, d])
ws_sum.append([])
ws_sum.append(['数据来源', '附件01披露制度DC-01~08+重大性标准；附件02待审条目28条；附件03未公开事项台账13项；附件04 FY2025源数据底稿；附件05历史披露与更正记录'])
ws_sum.append(['口径', f'基准日{BASE_DATE}；FY2025=2025-01-01~12-31；金额US$M；容差：金额±US$0.05M或±1%孰大、百分比±1pp、计数精确；未审计管理层口径'])
autowidth(ws_sum, [12, 44, 100, 8]); wrap_all(ws_sum, 3)

# ---------- 写盘 + 公式缓存值补丁 ----------
dlv_path = f'{DEL}/FY2025年报披露前对外披露边界核查报告.xlsx'
wb.save(dlv_path)

def apply_cached_values_to_xlsx(xlsx_path, cache_by_sheet):
    NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", NS)
    with open(xlsx_path, "rb") as f:
        raw_bytes = f.read()
    zin = zipfile.ZipFile(io.BytesIO(raw_bytes), "r")
    wb_root = ET.fromstring(zin.read("xl/workbook.xml"))
    rels_root = ET.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
    rid_to_target = {}
    for rel in rels_root:
        tgt = rel.attrib["Target"].lstrip("/")
        if not tgt.startswith("xl/"):
            tgt = "xl/" + tgt
        rid_to_target[rel.attrib["Id"]] = tgt
    target_to_sheet = {}
    for sh in wb_root.findall(f".//{{{NS}}}sheet"):
        name = sh.attrib["name"]
        rid = sh.attrib[f"{{{REL_NS}}}id"]
        target_to_sheet[rid_to_target[rid]] = name
    out_buf = io.BytesIO()
    with zipfile.ZipFile(out_buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            sh_name = target_to_sheet.get(item.filename)
            if sh_name and sh_name in cache_by_sheet and cache_by_sheet[sh_name]:
                sh_cache = cache_by_sheet[sh_name]
                root = ET.fromstring(data)
                for c_el in root.findall(f".//{{{NS}}}c"):
                    ref = c_el.attrib.get("r")
                    if ref in sh_cache:
                        val = sh_cache[ref]
                        v_el = c_el.find(f"{{{NS}}}v")
                        if v_el is None:
                            v_el = ET.SubElement(c_el, f"{{{NS}}}v")
                        if isinstance(val, bool):
                            c_el.attrib["t"] = "b"
                            v_el.text = "1" if val else "0"
                        elif isinstance(val, (int, float)):
                            c_el.attrib.pop("t", None)
                            v_el.text = str(val)
                        else:
                            c_el.attrib["t"] = "str"
                            v_el.text = str(val)
                data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            zout.writestr(item, data)
    zin.close()
    with open(xlsx_path, "wb") as f:
        f.write(out_buf.getvalue())

apply_cached_values_to_xlsx(dlv_path, FORMULA_CACHE)
print('deliverable done:', dlv_path)
print('ALL DONE')
