#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037442858389311 确定供应商候选名单（P2 meta_hit=false）
# 场景：棉朵BloomBaby NB-DB01系列纸尿裤抽取式运输箱内层PE复合印刷内袋 二次寻源；
# 复核短名单5家→资格预审(Q1~Q6)→S1~S4加权评分→主1+备2+候补1→淘汰1，并列决胜规则。
# 全部派生数字由本脚本重算：TCO/占用净天数D/可承接产能/满足度/门槛/评分/决胜。

import json
import os
import sys
from collections import OrderedDict

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037442858389311'
BASE_DATE = '2025-11-01'
MATERIAL = 'NB-DB01系列纸尿裤抽取式运输箱内层PE复合印刷内袋'
ANNUAL_QTY = 60000          # 年用量（只）
MONTHLY_AVG = 5000          # 月均需求（只）
PEAK_MONTH = 10000          # 峰值月需求（只，年货节2026-01）
BATCHES = [24000, 12000, 12000, 12000]   # 首批+3批
FIRST_QTY = BATCHES[0]
VAT = 0.13
FUND_RATE = 0.06
WEIGHT_KG = 0.032           # 单只净重 kg
TARGET_TCO = 3.80           # 年度目标 TCO-ANN 元/只（参考线，非门槛）
VALID_MIN = '2026-01-31'    # Q3 报价有效期下限
FOOD_CERT_MIN = '2026-06-30'  # Q1 食品接触证明有效期下限
ISO_MIN = '2026-06-30'      # Q2 ISO9001有效期下限
LEAD_MAX = 40               # Q5 交期上限（天）
CAP_GATE = PEAK_MONTH       # Q4 可承接产能>=峰值月需求
SAT_DEN = PEAK_MONTH * 1.2  # S3 满足度分母（峰值×1.2安全系数=12000）
LIST_VALID = '2026-03-31'   # 候选名单有效期至

GATES = [
    ('Q1', '资质合规', '营业执照状态=在营；经营范围覆盖「塑料包装制品制造/塑料薄膜制品/包装印刷加工」；食品接触材料合规证明（GB 4806.7-2023或迁移量检测报告）有效至≥2026-06-30', '三项同时满足'),
    ('Q2', '体系认证', 'ISO9001证书有效且有效期至≥2026-06-30（覆盖首年供货期）', '有效期至≥2026-06-30'),
    ('Q3', '报价有效期', '报价有效期至≥2026-01-31（覆盖首批下单至打样到货+价格锁定窗口）', '≥2026-01-31'),
    ('Q4', '产能门槛', '月可承接产能=月设计产能×(1−在手订单占用率)≥峰值月需求10,000只/月', '≥10,000只/月'),
    ('Q5', '交期上限', '报价交期（下单至到货）≤40天', '≤40天'),
    ('Q6', 'MOQ上限', 'MOQ≤首批采购量24,000只/批', '≤24,000只'),
]

SCORES = [
    ('S1', '报价竞争力', '按TCO-ANN与入围者最低值之差分档：差≤¥0.05→100；≤¥0.15→85；≤¥0.30→70；>¥0.30→50', '权重30%'),
    ('S2', '质量', '批次良品率≥99.0%且客诉率≤1.0‰→100；良品率≥98.5%且客诉率≤2.0‰→85；良品率≥98.0%→70；其余→50', '权重25%'),
    ('S3', '产能与交付', '产能满足度=月可承接产能÷12,000（峰值需求×1.2）；满足度≥1.20且交期达成率≥97%→100；≥1.00且交期达成率≥94%→85；≥0.85且交期达成率≥90%→70；其余→50', '权重25%'),
    ('S4', '资质与商务', '报价有效期余量分(0-50)+尾款账期分(0-50)：有效期至≥2026-06-30→50/≥2026-03-31→40/≥2026-01-31→30/else→20；账期≥60天→50/≥45→40/≥30→30/else→20', '权重20%'),
]
S_WEIGHTS = OrderedDict([('S1', 0.30), ('S2', 0.25), ('S3', 0.25), ('S4', 0.20)])
TIE_EPS = 0.005   # 总分差<0.005视为并列

# ---------------- 供应商主数据（5家短名单） ----------------
# fields: code/name/uscc/founded/capital/biz_scope/scope_ok/food_cert/iso/cap/inhand/good/punct/complain
#         raw/moq/lead/prepay/credit/valid/fee/lane/note
SUPPLIERS = [
    {'code': 'SUP-01', 'name': '恒晟包装制品有限公司', 'base': '浙江嘉兴',
     'uscc': '91330400MA29A1001X', 'founded': '2016-05-12', 'capital': 2000,
     'biz_scope': '塑料包装制品制造；塑料薄膜制品制造；包装装潢印刷品印刷；货物进出口',
     'scope_ok': True,
     'food_cert': '已取得（GB 4806.7-2023 迁移量检测报告，编号HSC-2026-0412，有效期至2027-06-30）',
     'iso': 'ISO9001（证书号YS-2024-0666，有效期至2027-03-31）',
     'cap': 18000, 'inhand': 0.25, 'good': 99.3, 'punct': 96.5, 'complain': 0.6,
     'raw': 2.75, 'moq': 12000, 'lead': 30, 'prepay': 0.30, 'credit': 60,
     'valid': '2026-03-31', 'fee': 8000, 'lane': 2.6,
     'note': '嘉兴近场，距杭州仓约80km；PE内袋专业厂，同类袋型已供货'},
    {'code': 'SUP-02', 'name': '甬塑新材料有限公司', 'base': '浙江宁波',
     'uscc': '91330200MA30B2202Y', 'founded': '2017-09-01', 'capital': 1500,
     'biz_scope': '塑料薄膜制品制造；塑料包装制品制造；货物进出口',
     'scope_ok': True,
     'food_cert': '已取得（GB 4806.7-2023 迁移量检测报告，编号YSP-2025-1180，有效期至2026-11-30）',
     'iso': 'ISO9001（证书号YS-2023-0521，有效期至2026-12-31）',
     'cap': 15000, 'inhand': 0.20, 'good': 98.7, 'punct': 93.5, 'complain': 2.0,
     'raw': 2.55, 'moq': 8000, 'lead': 35, 'prepay': 0.50, 'credit': 30,
     'valid': '2026-08-31', 'fee': 5000, 'lane': 2.0,
     'note': '宁波产，膜材+制袋一体；报价最低但质量与交付达成率一般'},
    {'code': 'SUP-03', 'name': '锦程包装印刷有限公司', 'base': '江苏苏州',
     'uscc': '91320500MA31C3303Z', 'founded': '2018-02-20', 'capital': 1200,
     'biz_scope': '包装装潢印刷品印刷；塑料包装制品制造；货物进出口',
     'scope_ok': True,
     'food_cert': '已取得（GB 4806.7-2023 迁移量检测报告，编号JCB-2026-0208，有效期至2027-09-30）',
     'iso': 'ISO9001+ISO14001（证书号YS-2025-0133，有效期至2027-09-30）',
     'cap': 14000, 'inhand': 0.15, 'good': 99.6, 'punct': 98.0, 'complain': 0.3,
     'raw': 3.00, 'moq': 6000, 'lead': 28, 'prepay': 0.20, 'credit': 90,
     'valid': '2026-01-31', 'fee': 12000, 'lane': 2.9,
     'note': '苏州印刷包装一体，质量最佳；产能偏紧、报价有效期恰为下限、账期90天'},
    {'code': 'SUP-04', 'name': '华塑包装制品厂', 'base': '浙江义乌',
     'uscc': '91330704MA32D4404A', 'founded': '2019-07-15', 'capital': 500,
     'biz_scope': '塑料制品销售；包装装潢印刷品印刷；货物进出口',
     'scope_ok': False,
     'food_cert': '未取得（无GB 4806.7报告及迁移量检测记录）',
     'iso': 'ISO9001（证书号YS-2024-0290，有效期至2026-10-31）',
     'cap': 16000, 'inhand': 0.10, 'good': 97.8, 'punct': 91.0, 'complain': 3.5,
     'raw': 2.40, 'moq': 24000, 'lead': 40, 'prepay': 0.60, 'credit': 15,
     'valid': '2026-12-31', 'fee': 4000, 'lane': 2.4,
     'note': '义乌电商包装贸易/贴牌主体，无自有产线；报价最低但资质不符'},
    {'code': 'SUP-05', 'name': '裕丰包装印刷有限公司', 'base': '上海',
     'uscc': '91310100MA33E5505B', 'founded': '2019-11-30', 'capital': 800,
     'biz_scope': '包装装潢印刷品印刷；塑料包装制品制造；货物进出口',
     'scope_ok': True,
     'food_cert': '已取得（GB 4806.7-2023 迁移量检测报告，编号YFP-2026-0331，有效期至2027-02-28）',
     'iso': 'ISO9001（证书号YS-2024-0812，有效期至2026-10-31）',
     'cap': 13400, 'inhand': 0.10, 'good': 99.0, 'punct': 95.5, 'complain': 1.2,
     'raw': 3.15, 'moq': 4000, 'lead': 25, 'prepay': 0.40, 'credit': 40,
     'valid': '2026-09-30', 'fee': 10000, 'lane': 3.1,
     'note': '上海高端印刷，资质规范；价格偏高、产能余量一般'},
]

LANES = [
    ('浙江嘉兴→杭州仓', 2.6, '近场整车/零担', 'SUP-01恒晟包装制品'),
    ('浙江宁波→杭州仓', 2.0, '中程整车/零担', 'SUP-02甬塑新材料'),
    ('江苏苏州→杭州仓', 2.9, '中程整车/零担', 'SUP-03锦程包装印刷'),
    ('浙江义乌→杭州仓', 2.4, '中程整车/零担', 'SUP-04华塑包装制品厂'),
    ('上海→杭州仓', 3.1, '长途整车/零担', 'SUP-05裕丰包装印刷'),
]


def fmt(s):
    return s


def calc_price(s):
    """统一口径换算：含税→运费→到岸→资金成本D→TCO-ANN。"""
    s['avail'] = round(s['cap'] * (1 - s['inhand']), 1)         # 月可承接产能
    s['sat'] = round(s['avail'] / SAT_DEN, 4)                   # 产能满足度
    s['tax'] = round(s['raw'] * (1 + VAT), 4)                   # 含税单价
    s['freight'] = round(WEIGHT_KG * s['lane'], 4)              # 单位运费 元/只
    s['landed'] = round(s['tax'] + s['freight'], 4)             # 含税到岸价
    s['D'] = round(s['prepay'] * s['lead'] - (1 - s['prepay']) * s['credit'], 1)  # 占用净天数
    s['fund'] = round(s['landed'] * FUND_RATE * s['D'] / 365, 4)  # 资金成本/只
    s['tco'] = round(s['landed'] + s['fund'] + s['fee'] / ANNUAL_QTY, 4)  # TCO-ANN
    return s


def food_cert_expiry(s):
    """解析食品接触合规证明有效期至日期；未取得返回None。"""
    if not s['food_cert'].startswith('已取得') or '有效期至' not in s['food_cert']:
        return None
    return s['food_cert'].split('有效期至')[-1].split('）')[0].split('，')[0]


def iso_expiry(s):
    """解析ISO9001证书有效期至日期。"""
    if '有效期至' not in s['iso']:
        return None
    return s['iso'].split('有效期至')[-1].split('）')[0].split('，')[0]


def eval_gates(s):
    """Q1~Q6 资格预审，首个未过门槛为归因门槛。"""
    g = OrderedDict()
    # Q1 三重要素：在营+经营范围覆盖制造/印刷+食品接触证明有效至≥2026-06-30
    fc = food_cert_expiry(s)
    g['Q1'] = s['scope_ok'] and fc is not None and fc >= FOOD_CERT_MIN
    iso = iso_expiry(s)
    g['Q2'] = s['iso'].startswith('ISO9001') and iso is not None and iso >= ISO_MIN
    g['Q3'] = s['valid'] >= VALID_MIN
    g['Q4'] = s['avail'] >= CAP_GATE
    g['Q5'] = s['lead'] <= LEAD_MAX
    g['Q6'] = s['moq'] <= FIRST_QTY
    fails = [k for k, v in g.items() if not v]
    s['g'] = g
    s['eligible'] = len(fails) == 0
    s['first_fail'] = fails[0] if fails else None
    s['fail_reasons'] = '；'.join(dict((x[0], x[1]) for x in GATES)[k] for k in fails)
    return s


def s1_score(tco, tmin):
    d = tco - tmin
    return 100 if d <= 0.05 + 1e-9 else 85 if d <= 0.15 + 1e-9 else 70 if d <= 0.30 + 1e-9 else 50


def s2_score(good, complain):
    if good >= 99.0 and complain <= 1.0:
        return 100
    if good >= 98.5 and complain <= 2.0:
        return 85
    if good >= 98.0:
        return 70
    return 50


def s3_score(sat, punct):
    if sat >= 1.20 and punct >= 97:
        return 100
    if sat >= 1.00 and punct >= 94:
        return 85
    if sat >= 0.85 and punct >= 90:
        return 70
    return 50


def s4_score(valid, credit):
    vp = (50 if valid >= '2026-06-30' else 40 if valid >= '2026-03-31'
          else 30 if valid >= '2026-01-31' else 20)
    cp = 50 if credit >= 60 else 40 if credit >= 45 else 30 if credit >= 30 else 20
    return vp + cp


def eval_scores():
    """仅对通过 Q1~Q6 者评分。"""
    eligible = [s for s in SUPPLIERS if s['eligible']]
    tmin = min(s['tco'] for s in eligible)
    for s in eligible:
        s['sc'] = OrderedDict([
            ('S1', s1_score(s['tco'], tmin)),
            ('S2', s2_score(s['good'], s['complain'])),
            ('S3', s3_score(s['sat'], s['punct'])),
            ('S4', s4_score(s['valid'], s['credit'])),
        ])
        s['total'] = round(sum(S_WEIGHTS[k] * s['sc'][k] for k in S_WEIGHTS), 2)
    # 排序 + 并列决胜：①S4高者 ②含税到岸价低者 ③编号升序
    def key(s):
        return (-s['total'], -s['sc']['S4'], s['landed'], s['code'])
    return sorted(eligible, key=key), tmin


def apply_decision(ranked):
    """主选1+备选2=3家入围；第4名起列候补（按名次递补）。"""
    shortlist_n = 3
    members = ranked[:shortlist_n]
    reserves = ranked[shortlist_n:]
    # 标注并列判例：总分差<TIE_EPS视为并列，按决胜规则排序
    ties = []
    for i in range(len(ranked) - 1):
        if abs(ranked[i]['total'] - ranked[i + 1]['total']) < TIE_EPS:
            ties.append((ranked[i]['code'], ranked[i + 1]['code'], ranked[i]['total']))
    for idx, s in enumerate(members):
        s['role'] = ['主选', '备选1', '备选2'][idx]
        s['rank'] = idx + 1
    for idx, s in enumerate(reserves):
        s['role'] = f'候补{idx + 1}'
        s['rank'] = shortlist_n + idx + 1
    return members, reserves, ties


def write_table(ws, title, headers, rows, widths=None):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(headers))
    for r, row in enumerate(rows, 3):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    if widths:
        autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = ws.cell(row=3, column=1)


def new_book():
    wb = openpyxl.Workbook()
    return wb, wb.active


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


def gmark(s, key):
    return '通过' if s['g'][key] else '未过'


def build_attachment1():
    wb, ws = new_book()
    ws.title = '寻源需求'
    rows = [
        ('项目', '内容'),
        ('采购主体', '棉朵BloomBaby供应链中心（杭州仓收货）'),
        ('物料', f'{MATERIAL}：PE/CPP复合膜内袋，袋型自封口+撕口，单只装1个抽取展示包（40片），印品牌logo/条码/警示语/批号区，食品接触级'),
        ('用途结构', 'NB-DB01系列纸尿裤抽取式运输箱内层；每箱6只内袋，每内袋装1个抽取展示包'),
        ('年用量', f'{ANNUAL_QTY:,}只（2026-01~2026-12）'),
        ('月均需求', f'{MONTHLY_AVG:,}只/月'),
        ('峰值月需求', f'{PEAK_MONTH:,}只/月（年货节2026-01，大促备货峰值）'),
        ('采购批次', '首批24,000只（2025-12到货，覆盖双12/年货节）+后续3批各12,000只（2026-03/06/09月到货），合计60,000只'),
        ('单只参数', f'净重{WEIGHT_KG}kg/只；按实重计费承运'),
        ('基准日', BASE_DATE),
        ('二次寻源背景', '现任主供因PE膜原料供应中断+2025-10批次封口不良率3.2%超标（门槛≤1.5%）退出；前期已完成多渠道检索与初步预审，形成5家短名单，本次复核并确定主备选'),
        ('寻源范围', '短名单5家：SUP-01恒晟包装制品(嘉兴)/SUP-02甬塑新材料(宁波)/SUP-03锦程包装印刷(苏州)/SUP-04华塑包装制品厂(义乌)/SUP-05裕丰包装印刷(上海)'),
        ('报价口径', 'FOB工厂自提价（未税），增值税率13%（一般纳税人专票）'),
        ('目标成本', f'TCO-ANN≤¥{TARGET_TCO:.2f}/只（年度框架目标参考线，非入围门槛；S1按入围者最低TCO分档）'),
    ]
    write_table(ws, '棉朵BloomBaby · 附件01 二次寻源需求与技术规格',
                ['项目', '内容'], rows, [18, 120])

    ws = wb.create_sheet('硬性要求')
    rows = [
        ('Q1 资质合规', '营业执照在营+经营范围覆盖塑料包装制品制造/塑料薄膜制品/包装印刷加工+食品接触材料合规证明（GB 4806.7或迁移量检测）有效至≥2026-06-30'),
        ('Q2 体系认证', 'ISO9001证书有效且有效期至≥2026-06-30'),
        ('Q3 报价有效期', '报价有效期至≥2026-01-31，覆盖首批下单至打样到货+价格锁定窗口'),
        ('Q4 产能门槛', f'月可承接产能=月设计产能×(1−在手订单占用率)≥{PEAK_MONTH:,}只/月（峰值月需求）'),
        ('Q5 交期上限', f'报价交期（下单至到货）≤{LEAD_MAX}天，保障首批2025-12-31前到货'),
        ('Q6 MOQ上限', f'MOQ≤首批采购量{FIRST_QTY:,}只/批'),
        ('费率参数', f'增值税率{VAT*100:.0f}%；资金年化利率{FUND_RATE*100:.1f}%（财务部2025Q4内部资金成本率）'),
        ('评分权重', 'S1报价30%/S2质量25%/S3产能与交付25%/S4资质与商务20%（附件04唯一判定依据）'),
        ('名单配额', '主选1家+备选2家=3家入围；第4名起列候补按名次递补'),
    ]
    write_table(ws, '资格预审门槛与参数（Q1~Q6详见附件04）',
                ['项目', '内容'], rows, [18, 120])
    save_wb(wb, os.path.join(ATT, '附件01_二次寻源需求与技术规格.xlsx'))


def build_attachment2():
    wb, ws = new_book()
    ws.title = '供应商档案'
    ws.cell(row=1, column=1, value='棉朵BloomBaby · 附件02 短名单5家供应商档案与资质（2025-11-01口径）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:J1')
    ws.cell(row=2, column=1, value='证照清单+经营范围覆盖判定+有效期联动；食品接触材料合规按GB 4806.7-2023判定。').font = openpyxl.styles.Font(size=10)
    ws.merge_cells('A2:J2')
    headers = ['供应商', '统一社会信用代码', '成立日期', '注册资本(万元)', '经营范围',
               '经营范围覆盖判定', '食品接触合规证明', 'ISO9001', '月设计产能(只)', '在手占用率']
    for c, h in enumerate(headers, 1):
        ws.cell(row=4, column=c, value=h)
    style_header(ws, 4, len(headers))
    r = 5
    for s in SUPPLIERS:
        scope_txt = '覆盖（含制造/印刷）' if s['scope_ok'] else '不覆盖（无塑料包装制品制造）'
        vals = [f"{s['code']} {s['name']}", s['uscc'], s['founded'], s['capital'],
                s['biz_scope'], scope_txt, s['food_cert'], s['iso'],
                f"{s['cap']:,}", f"{s['inhand']*100:.0f}%"]
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    autowidth(ws, [18, 22, 11, 12, 50, 26, 52, 34, 14, 11])
    wrap_all(ws, min_row=4)
    ws.freeze_panes = ws.cell(row=5, column=1)

    ws = wb.create_sheet('产能与履约')
    ws.cell(row=1, column=1, value='月可承接产能与近12个月履约数据（供应商自报+我方验厂核实）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:H1')
    headers = ['供应商', '月设计产能(只)', '在手订单占用率', '月可承接产能(只)', '产能满足度(÷12000)',
               '批次良品率(近12月)', '交期达成率(近12月)', '客诉率(‰)']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    r = 4
    for s in SUPPLIERS:
        vals = [f"{s['code']} {s['name']}", f"{s['cap']:,}", f"{s['inhand']*100:.0f}%",
                f"{s['avail']:,.1f}", f"{s['sat']:.4f}",
                f"{s['good']}%", f"{s['punct']}%", f"{s['complain']}"]
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    ws.cell(row=r + 1, column=1, value='月可承接产能=月设计产能×(1−在手订单占用率)；产能满足度=月可承接产能÷12,000（峰值需求10,000×1.2安全系数）。').font = openpyxl.styles.Font(size=10)
    ws.merge_cells(start_row=r + 1, start_column=1, end_row=r + 1, end_column=8)
    autowidth(ws, [18, 15, 15, 16, 20, 18, 18, 12])
    wrap_all(ws, min_row=3)
    ws.freeze_panes = ws.cell(row=4, column=1)
    save_wb(wb, os.path.join(ATT, '附件02_供应商档案与资质.xlsx'))


def build_attachment3():
    wb, ws = new_book()
    ws.title = '报价单'
    ws.cell(row=1, column=1, value='棉朵BloomBaby · 附件03 供应商报价与商务条款（5家短名单，FOB自提价未税）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:P1')
    ws.cell(row=2, column=1, value='报价有效期、交期、付款条款均为各厂书面报价原文；裸价为未税单价，税率13%见附件01。').font = openpyxl.styles.Font(size=10)
    ws.merge_cells('A2:P2')
    headers = ['供应商', '工厂基地', '裸价(元/只·未税)', '税率', 'MOQ(只/批)', '交期(天)',
               '付款条款', '预付比例', '尾款账期(天)', '报价有效期至', '一次性费用',
               '打样/版费(元)', '运输条款', '备注']
    for c, h in enumerate(headers, 1):
        ws.cell(row=4, column=c, value=h)
    style_header(ws, 4, len(headers))
    r = 5
    for s in SUPPLIERS:
        vals = [
            f"{s['code']} {s['name']}", s['base'], s['raw'], '13%',
            f"{s['moq']:,}", s['lead'],
            f"预付{s['prepay']*100:.0f}%+到货月结{s['credit']}天（尾款{(1-s['prepay'])*100:.0f}%）",
            f"{s['prepay']*100:.0f}%", s['credit'], s['valid'],
            '新规格打样费' if s['fee'] > 0 else '无',
            s['fee'],
            'FOB工厂自提价，不含运费与装卸', s['note'],
        ]
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    autowidth(ws, [18, 9, 14, 6, 11, 8, 36, 8, 11, 12, 14, 12, 24, 46])
    wrap_all(ws, min_row=4)
    ws.freeze_panes = ws.cell(row=5, column=1)

    ws = wb.create_sheet('线路运价')
    ws.cell(row=1, column=1, value='棉朵BloomBaby · 附件03 线路运价（工厂→杭州仓）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:F1')
    ws.cell(row=2, column=1, value='内袋属轻泡货，承运方按实重计费；单位运费=单只净重0.032kg×线路运价（元/kg）。').font = openpyxl.styles.Font(size=10)
    ws.merge_cells('A2:F2')
    headers = ['线路', '运价(元/kg)', '运输方式', '对应供应商', '单只净重(kg)', '单位运费(元/只)']
    for c, h in enumerate(headers, 1):
        ws.cell(row=4, column=c, value=h)
    style_header(ws, 4, len(headers))
    r = 5
    for lane, rate, mode, sup in LANES:
        vals = [lane, rate, mode, sup, WEIGHT_KG, round(WEIGHT_KG * rate, 4)]
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    r += 1
    ws.cell(row=r, column=1, value='计费口径备注').font = openpyxl.styles.Font(bold=True)
    r += 1
    notes = [
        '计费规则：单只净重0.032kg；首批24,000只≈768kg、后续批次12,000只≈384kg，按整车/零担混合结算，运价已含装卸。',
        '单位运费=0.032kg×线路运价：SUP-01嘉兴线0.0832元/只、SUP-02宁波线0.0640元/只、SUP-03苏州线0.0928元/只、SUP-04义乌线0.0768元/只、SUP-05上海线0.0992元/只。',
        '采购批量：首批24,000只为大促前锁产批次，运价为2025-10市场询价均值。',
    ]
    for n in notes:
        ws.cell(row=r, column=1, value=n)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
        r += 1
    autowidth(ws, [20, 12, 16, 24, 13, 15])
    wrap_all(ws, min_row=4)
    ws.freeze_panes = ws.cell(row=5, column=1)

    ws = wb.create_sheet('费率参数')
    rows = [
        ('增值税率', f'{VAT*100:.0f}%（一般纳税人增值税专用发票，裸价×1.13=含税单价）'),
        ('资金年化利率', f'{FUND_RATE*100:.1f}%/年（财务部2025Q4内部资金成本率，用于账期资金成本折算）'),
        ('目标成本', f'TCO-ANN≤¥{TARGET_TCO:.2f}/只（年度框架目标参考线，非入围门槛；S1按入围者最低TCO分档）'),
        ('一次性费用', '新规格打样/版费等一次性投入：TCO-PO1按首批24,000只分摊、TCO-ANN按年用量60,000只分摊'),
        ('占用净天数D口径', 'D=预付比例×交期天数−尾款比例×账期天数；以到货日全款结清为基准，预付比到货早付为正占用，账期尾款比到货晚付为负占用（资金收益）；资金成本/只=含税到岸价×6.0%×D/365'),
        ('报价有效期要求', '≥2026-01-31，覆盖首批下单至打样到货+价格锁定窗口'),
        ('数据基准', '2025-11-01；线路运价为2025-10市场询价均值'),
    ]
    write_table(ws, '费率与口径参数（附件04公式的输入参数）',
                ['参数', '数值/口径'], rows, [18, 120])
    save_wb(wb, os.path.join(ATT, '附件03_供应商报价与商务条款.xlsx'))


def build_attachment4():
    wb, ws = new_book()
    ws.title = '预审与评分规则'
    ws.cell(row=1, column=1, value='棉朵BloomBaby · 附件04 资格预审与评分规则（Q1~Q6/S1~S4，唯一判定依据）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:E1')
    headers = ['门槛编号', '门槛名称', '判定口径', '阈值/参数', '判定顺序']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    r = 4
    for i, (code, name, rule, param) in enumerate(GATES, 1):
        vals = [code, name, rule, param, f'第{i}道']
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    r += 1
    ws.cell(row=r, column=1, value='落选归因规则：按Q1→Q6顺序判定，首个未过门槛为归因门槛；通过全部门槛者进入S1~S4评分。').font = openpyxl.styles.Font(size=10)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
    autowidth(ws, [10, 16, 80, 30, 10])
    wrap_all(ws, min_row=3)
    ws.freeze_panes = ws.cell(row=4, column=1)

    ws = wb.create_sheet('口径换算公式')
    ws.cell(row=1, column=1, value='统一口径换算公式（TCO测算唯一口径）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:C1')
    headers = ['层级', '公式', '说明']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    formulas = [
        ('含税单价', '裸价×(1+13%)', '一般纳税人增值税专票口径'),
        ('单位运费', '单只净重0.032kg×线路运价(元/kg)', '按实重计费；嘉兴2.6/宁波2.0/苏州2.9/义乌2.4/上海3.1元/kg'),
        ('含税到岸价', '含税单价+单位运费', '到岸=税后货款+到厂运费'),
        ('占用净天数D', '预付比例×交期天数−尾款比例×账期天数', '以到货日全款结清为基准；预付早付=正占用，账期晚付=负占用（资金收益）'),
        ('资金成本/只', '含税到岸价×6.0%×D/365', '财务部内部资金成本率年化；D为负则资金成本为负（收益）'),
        ('TCO-PO1', '含税到岸价+资金成本/只+一次性费用÷24,000', '首批口径，一次性费用按首批量分摊'),
        ('TCO-ANN', '含税到岸价+资金成本/只+一次性费用÷60,000', '年化口径，一次性费用按年用量分摊；S1判定口径'),
    ]
    r = 4
    for row in formulas:
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    autowidth(ws, [14, 60, 50])
    wrap_all(ws, min_row=3)
    ws.freeze_panes = ws.cell(row=4, column=1)

    ws = wb.create_sheet('评分规则')
    ws.cell(row=1, column=1, value='加权评分规则（仅对通过Q1~Q6者评分）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:D1')
    headers = ['评分项', '权重', '分档规则', '数据来源']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    src_map = {'S1': 'TCO-ANN测算值', 'S2': '附件05良品率/客诉率',
               'S3': '附件02可承接产能+附件05交期达成率', 'S4': '附件03报价有效期+账期'}
    r = 4
    for code, name, rule, wt in SCORES:
        vals = [f'{code} {name}', wt, rule, src_map[code]]
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    r += 1
    ws.cell(row=r, column=1, value='总分=0.30×S1+0.25×S2+0.25×S3+0.20×S4；分档边界值取等号归入较高档。').font = openpyxl.styles.Font(size=10)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    autowidth(ws, [18, 8, 90, 30])
    wrap_all(ws, min_row=3)
    ws.freeze_panes = ws.cell(row=4, column=1)

    ws = wb.create_sheet('名单与决胜规则')
    ws.cell(row=1, column=1, value='候选名单决策规则（配额/并列决胜/有效期/切换条件/递补）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:D1')
    headers = ['规则项', '规则编号', '规则内容', '备注']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    rules = [
        ('入围数决策', 'R1', '评分排序取前3名入围：第1名=主选、第2名=备选1、第3名=备选2；第4名起按名次列候补（候补1/候补2…）按顺位递补', '主1+备2配额'),
        ('并列决胜', 'R2', '加权总分并列（差值<0.005）时依次决胜：①S4资质与商务分高者优先；②含税到岸价低者优先；③供应商编号升序', '总分并列才触发'),
        ('名单有效期', 'R3', f'候选名单有效期至{LIST_VALID}，覆盖首批2025-12到货+第二批2026-03下单窗口；逾期未签约自动失效，须重新复核', '有效期锚定批次'),
        ('主备切换触发', 'R4', '主选出现下列任一情形启动备选切换评审：①连续2个批次交期达成率<90%；②任一批次良品率<98.0%或迁移量检测不合格；③月可承接产能<峰值月需求10,000只持续2个月；④TCO-ANN较签约基准上浮>8%；⑤食品接触证明或ISO9001证书到期未续', '量化阈值'),
        ('备选选择', 'R5', '质量类触发（②）优先评估备选2（质量对冲）；成本/产能类触发（③④）优先评估备选1（价格对冲）；备选间按触发原因匹配', '对冲逻辑'),
        ('淘汰与递补', 'R6', 'Q1~Q6任一未过即淘汰不评分；入围成员签约前出现资质失效/打样不合格/产能不可用/报价超有效期时，按排名顺位由候补递补，候补用尽则重新寻源', '顺位递补'),
    ]
    r = 4
    for row in rules:
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    autowidth(ws, [16, 8, 100, 18])
    wrap_all(ws, min_row=3)
    ws.freeze_panes = ws.cell(row=4, column=1)
    save_wb(wb, os.path.join(ATT, '附件04_资格预审与评分规则.xlsx'))


def build_attachment5():
    wb, ws = new_book()
    ws.title = '质量与履约'
    ws.cell(row=1, column=1, value='棉朵BloomBaby · 附件05 质量与履约数据（5家短名单，2025-11-01口径）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:I1')
    ws.cell(row=2, column=1, value='质量与履约数据为供应商自报+我方验厂/抽检核实口径；客诉率按每千只内袋计。').font = openpyxl.styles.Font(size=10)
    ws.merge_cells('A2:I2')
    headers = ['供应商', '批次良品率(近12月)', '迁移量检测合格率', '客诉率(‰)', '交期达成率(近12月)',
               '爬坡周期(周)', '近3批记录', '质量备注']
    for c, h in enumerate(headers, 1):
        ws.cell(row=4, column=c, value=h)
    style_header(ws, 4, len(headers))
    quality_notes = {
        'SUP-01': '封口/印刷稳定；2025-09批次良品率99.1%',
        'SUP-02': '良品率波动较大；2025-08批次良品率98.2%触底',
        'SUP-03': '印刷色差控制好；迁移量检测连续合格',
        'SUP-04': '无自有产线，外协贴牌；2025-10批次封口不良率2.8%',
        'SUP-05': '高端印刷品质稳定；小批量交付灵活',
    }
    ramp = {'SUP-01': 2, 'SUP-02': 4, 'SUP-03': 3, 'SUP-04': 3, 'SUP-05': 3}
    r = 4
    recent = {
        'SUP-01': '2025-07/08/09三批良品率99.0~99.4%',
        'SUP-02': '2025-07/08/09三批良品率98.4~99.0%',
        'SUP-03': '2025-07/08/09三批良品率99.5~99.7%',
        'SUP-04': '2025-07/08/09三批良品率97.5~98.1%',
        'SUP-05': '2025-07/08/09三批良品率98.9~99.2%',
    }
    for s in SUPPLIERS:
        mig = '99.5%' if s['code'] != 'SUP-04' else '未检（无报告）'
        vals = [f"{s['code']} {s['name']}", f"{s['good']}%", mig, f"{s['complain']}",
                f"{s['punct']}%", ramp[s['code']], recent[s['code']], quality_notes[s['code']]]
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    autowidth(ws, [18, 18, 18, 11, 18, 12, 40, 50])
    wrap_all(ws, min_row=4)
    ws.freeze_panes = ws.cell(row=5, column=1)
    save_wb(wb, os.path.join(ATT, '附件05_质量与履约数据.xlsx'))


def build_deliverable():
    wb, ws = new_book()
    ws.title = '复核结论总表'
    ws.cell(row=1, column=1, value='棉朵BloomBaby · NB-DB01内层包材二次寻源 · Sheet1 复核结论总表').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:L1')
    headers = ['名次', '角色', '供应商', '工厂基地', '加权总分', 'TCO-ANN(元/只)', '含税到岸价(元/只)',
               '月可承接产能(只)', '产能满足度', '批次良品率', '交期达成率', '结论说明']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    r = 4
    for s in RANKED_ALL:
        vals = [s.get('rank', '—'), s.get('role', '淘汰'), f"{s['code']} {s['name']}", s['base'],
                f"{s['total']:.2f}" if s.get('total') is not None else '—',
                f"{s['tco']:.4f}", f"{s['landed']:.4f}",
                f"{s['avail']:,.1f}", f"{s['sat']:.4f}",
                f"{s['good']}%", f"{s['punct']}%",
                s.get('concl', '—')]
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    r += 1
    ws.cell(row=r, column=1, value='淘汰归因：SUP-04华塑包装制品厂Q1资质合规未过（经营范围无塑料包装制品制造+无食品接触合规证明），不参与评分。').font = openpyxl.styles.Font(size=10)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=12)
    autowidth(ws, [6, 8, 22, 10, 10, 14, 16, 16, 12, 12, 12, 50])
    wrap_all(ws, min_row=3)
    ws.freeze_panes = ws.cell(row=4, column=1)

    ws = wb.create_sheet('资格预审判定')
    ws.cell(row=1, column=1, value='棉朵BloomBaby · NB-DB01内层包材二次寻源 · Sheet2 资格预审判定（Q1~Q6）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:H1')
    headers = ['供应商', 'Q1资质合规', 'Q2体系认证', 'Q3报价有效期', 'Q4产能门槛', 'Q5交期', 'Q6 MOQ',
               '预审结果', '首个未过门槛']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    r = 4
    for s in SUPPLIERS:
        q1_note = '' if s['g']['Q1'] else '（无制造范围+无食品接触证明）'
        q4_note = f"{s['avail']:,.0f}≥10,000" if s['g']['Q4'] else f"{s['avail']:,.0f}<10,000"
        vals = [f"{s['code']} {s['name']}",
                ('通过' if s['g']['Q1'] else '未过') + q1_note,
                ('通过' if s['g']['Q2'] else '未过'),
                ('通过' if s['g']['Q3'] else '未过') + f"（{s['valid']}）",
                ('通过' if s['g']['Q4'] else '未过') + f"（可承接{q4_note}）",
                ('通过' if s['g']['Q5'] else '未过') + f"（{s['lead']}天≤40）",
                ('通过' if s['g']['Q6'] else '未过') + f"（MOQ{s['moq']:,}≤24,000）",
                '入围评分' if s['eligible'] else '淘汰',
                s['first_fail'] or '—']
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    autowidth(ws, [18, 30, 14, 22, 30, 18, 24, 10, 12])
    wrap_all(ws, min_row=3)
    ws.freeze_panes = ws.cell(row=4, column=1)

    ws = wb.create_sheet('评分排序明细')
    ws.cell(row=1, column=1, value='棉朵BloomBaby · NB-DB01内层包材二次寻源 · Sheet3 评分排序明细（S1~S4，权重30/25/25/20）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:K1')
    headers = ['名次', '供应商', 'S1报价(30%)', 'S2质量(25%)', 'S3产能交付(25%)', 'S4资质商务(20%)',
               '加权总分', 'TCO-ANN', '含税到岸价', '入围结论', '分档依据']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    r = 4
    basis = {
        'SUP-01': 'S1差0.2767→70；S2良品99.3%/客诉0.6→100；S3满足度1.125+准时96.5%→85；S4有效期40+账期50→90',
        'SUP-02': 'S1最低TCO→100；S2良品98.7%/客诉2.0→85；S3满足度1.000但准时93.5%<94%→70；S4有效期50+账期30→80',
        'SUP-03': 'S1差0.6148→50；S2良品99.6%/客诉0.3→100；S3满足度0.9917<1.0→70；S4有效期30+账期50→80；与SUP-05并列73.50，决胜S4同分→含税到岸价3.4828<3.6587胜出',
        'SUP-05': 'S1差0.7870→50；S2良品99.0%/客诉1.2→85；S3满足度1.005+准时95.5%→85；S4有效期50+账期30→80；与SUP-03并列73.50，决胜含税到岸价高落选候补',
    }
    for s in RANKED:
        vals = [s['rank'], f"{s['code']} {s['name']}",
                f"{s['sc']['S1']}（{s['tco']:.4f}）", f"{s['sc']['S2']}（{s['good']}%/{s['complain']}‰）",
                f"{s['sc']['S3']}（满足度{s['sat']:.4f}/{s['punct']}%）", f"{s['sc']['S4']}",
                f"{s['total']:.2f}", f"{s['tco']:.4f}", f"{s['landed']:.4f}",
                s['role'], basis[s['code']]]
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    ws.cell(row=r, column=1, value='总分=0.30×S1+0.25×S2+0.25×S3+0.20×S4；SUP-04因Q1未过不参与评分；SUP-03/SUP-05总分并列73.50按R2决胜。').font = openpyxl.styles.Font(size=10)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=11)
    autowidth(ws, [6, 20, 16, 20, 24, 12, 10, 12, 14, 10, 80])
    wrap_all(ws, min_row=3)
    ws.freeze_panes = ws.cell(row=4, column=1)

    ws = wb.create_sheet('名单管理与切换条件')
    ws.cell(row=1, column=1, value='棉朵BloomBaby · NB-DB01内层包材二次寻源 · Sheet4 名单管理与切换条件').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:D1')
    headers = ['规则项', '规则编号', '规则内容', '备注']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    r = 4
    for row in LIST_RULES:
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    autowidth(ws, [16, 8, 100, 20])
    wrap_all(ws, min_row=3)
    ws.freeze_panes = ws.cell(row=4, column=1)

    ws = wb.create_sheet('边界判例与口径说明')
    ws.cell(row=1, column=1, value='棉朵BloomBaby · NB-DB01内层包材二次寻源 · Sheet5 边界判例与口径说明').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:D1')
    headers = ['判例/事项', '事实与数据', '判定含义', '处理建议']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    r = 4
    for row in CASES:
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    autowidth(ws, [24, 70, 50, 50])
    wrap_all(ws, min_row=3)
    ws.freeze_panes = ws.cell(row=4, column=1)
    save_wb(wb, os.path.join(DEL, 'NB-DB01内层包材二次寻源候选名单复核报告.xlsx'))


def write_stats():
    sups_out = OrderedDict()
    for s in SUPPLIERS:
        sups_out[s['code']] = {
            'name': s['name'], 'base': s['base'], 'uscc': s['uscc'],
            'raw': s['raw'], 'tax': s['tax'], 'freight': s['freight'], 'landed': s['landed'],
            'D': s['D'], 'fund': s['fund'], 'tco': s['tco'],
            'moq': s['moq'], 'lead': s['lead'], 'prepay': s['prepay'], 'credit': s['credit'],
            'valid': s['valid'], 'fee': s['fee'], 'cap': s['cap'], 'inhand': s['inhand'],
            'avail': s['avail'], 'sat': s['sat'], 'good': s['good'], 'punct': s['punct'],
            'complain': s['complain'],
            'gates': dict(s['g']), 'eligible': s['eligible'],
            'first_fail': s['first_fail'], 'fail_reasons': s['fail_reasons'],
            'role': s.get('role', '淘汰'), 'rank': s.get('rank'),
            'scores': dict(s['sc']) if s.get('sc') else None,
            'total': s.get('total'),
        }
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby NB-DB01系列纸尿裤抽取式运输箱内层PE复合印刷内袋二次寻源；复核短名单5家→Q1~Q6预审→S1~S4评分→主1+备2+候补→淘汰1',
        'meta': {
            'meta_hit': False,
            'ability_options_source': 'P2无参考包，skill_desc/roles/ability_options留空，ability_pick=[]，领题后回填',
            'ability_pick': [],
        },
        'input_counts': {
            'suppliers': len(SUPPLIERS),
            'eligible_suppliers': len(RANKED),
            'eliminated': [s['code'] for s in SUPPLIERS if not s['eligible']],
            'shortlist': [s['code'] for s in MEMBERS],
            'reserves': [s['code'] for s in RESERVES],
        },
        'demand': {
            'material': MATERIAL,
            'annual_qty': ANNUAL_QTY, 'monthly_avg': MONTHLY_AVG, 'peak_month': PEAK_MONTH,
            'batches': BATCHES, 'first_qty': FIRST_QTY,
            'weight_kg': WEIGHT_KG, 'target_tco': TARGET_TCO,
            'vat': VAT, 'fund_rate': FUND_RATE, 'cap_gate': CAP_GATE, 'sat_den': SAT_DEN,
        },
        'suppliers': sups_out,
        'decision': {
            'main': f"{MEMBERS[0]['code']}{MEMBERS[0]['name']}（总分{MEMBERS[0]['total']:.2f}）",
            'backup1': f"{MEMBERS[1]['code']}{MEMBERS[1]['name']}（总分{MEMBERS[1]['total']:.2f}）",
            'backup2': f"{MEMBERS[2]['code']}{MEMBERS[2]['name']}（总分{MEMBERS[2]['total']:.2f}，并列决胜胜）",
            'reserve': f"{RESERVES[0]['code']}{RESERVES[0]['name']}（总分{RESERVES[0]['total']:.2f}，并列决胜负→候补1）",
            'eliminated': 'SUP-04华塑包装制品厂（Q1资质合规未过：无塑料包装制品制造范围+无食品接触合规证明）',
        },
        'equations': {
            'tax': '含税单价=裸价×1.13：SUP-01 3.1075/SUP-02 2.8815/SUP-03 3.3900/SUP-05 3.5595',
            'freight': '单位运费=0.032kg×线路运价：SUP-01 0.0832/SUP-02 0.0640/SUP-03 0.0928/SUP-05 0.0992',
            'landed': '含税到岸价=含税+运费：SUP-01 3.1907/SUP-02 2.9455/SUP-03 3.4828/SUP-05 3.6587',
            'D': 'D=预付×交期−尾款×账期：SUP-01 −33.0/SUP-02 +2.5/SUP-03 −66.4/SUP-05 −14.0',
            'tco_ann': 'TCO-ANN=到岸+资金成本+一次性费用÷60,000：SUP-01 3.3067/SUP-02 3.0300/SUP-03 3.6448/SUP-05 3.8170',
            'score': '总分=0.30S1+0.25S2+0.25S3+0.20S4：SUP-01 85.25/SUP-02 84.75/SUP-03 73.50/SUP-05 73.50',
            'tie': 'SUP-03与SUP-05总分并列73.50，S4同分80→含税到岸价SUP-03 3.4828<SUP-05 3.6587→SUP-03备选2、SUP-05候补1',
        },
        'boundary_cases': [
            '并列决胜判例：SUP-03与SUP-05总分均73.50（S1=50/S2=100vs85/S3=70vs85/S4=80同分），按R2决胜——S4同分→含税到岸价SUP-03 3.4828<SUP-05 3.6587→SUP-03列备选2、SUP-05列候补1',
            '产能满足度边界：SUP-02月可承接产能=12,000恰=满足度分母，产能满足度=1.000；但交期达成率93.5%<94%→S3由85档落至70档',
            '报价有效期边界：SUP-03报价有效期至2026-01-31恰=Q3下限，判通过；S4有效期余量分仅得30分（最低档）',
            '最低价落选判例：SUP-04裸价2.40/含税到岸最低，但Q1资质合规未过（无塑料包装制品制造范围+无食品接触合规证明）→淘汰不评分',
            '目标成本参考：SUP-05 TCO-ANN=3.8170略超年度目标¥3.80参考线，但目标非门槛，仍按评分列候补',
            'MOQ边界：SUP-04 MOQ=24,000恰=首批量，但因Q1已淘汰不进入Q6判定（首个未过门槛归因Q1）',
        ],
        'list_rules': {
            'quota': '主选1+备选2=3家入围；第4名起按名次列候补',
            'tie_break': '总分并列(差<0.005)→①S4高者②含税到岸价低者③编号升序',
            'validity': f'候选名单有效期至{LIST_VALID}，逾期未签约自动失效须重新复核',
            'switch_trigger': '主选连续2批交期达成率<90%/任一批次良品率<98.0%或迁移量不合格/月可承接产能<10,000只持续2月/TCO-ANN较签约基准上浮>8%/食品接触或ISO证书到期未续',
            'substitute': '签约前资质失效/打样不合格/产能不可用/报价超有效期→按排名顺位候补递补，用尽则重新寻源',
        },
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


def validate():
    assert len(SUPPLIERS) == 5
    assert sum(1 for s in SUPPLIERS if s['eligible']) == 4
    assert len(MEMBERS) == 3 and len(RESERVES) == 1
    assert sum(BATCHES) == ANNUAL_QTY == 60000
    # 换算断言
    s1, s2, s3, s5 = (next(x for x in SUPPLIERS if x['code'] == c)
                      for c in ('SUP-01', 'SUP-02', 'SUP-03', 'SUP-05'))
    assert abs(s1['landed'] - 3.1907) < 1e-6, s1['landed']
    assert abs(s2['landed'] - 2.9455) < 1e-6, s2['landed']
    assert abs(s3['landed'] - 3.4828) < 1e-6, s3['landed']
    assert abs(s5['landed'] - 3.6587) < 1e-6, s5['landed']
    assert abs(s1['D'] - (-33.0)) < 1e-6 and abs(s2['D'] - 2.5) < 1e-6
    assert abs(s3['D'] - (-66.4)) < 1e-6 and abs(s5['D'] - (-14.0)) < 1e-6
    assert abs(s1['tco'] - 3.3067) < 1e-4, s1['tco']
    assert abs(s2['tco'] - 3.0300) < 1e-4, s2['tco']
    assert abs(s3['tco'] - 3.6448) < 1e-4, s3['tco']
    assert abs(s5['tco'] - 3.8170) < 1e-4, s5['tco']
    # 门槛断言
    s4 = next(x for x in SUPPLIERS if x['code'] == 'SUP-04')
    assert not s4['eligible'] and s4['first_fail'] == 'Q1'
    assert all(s['eligible'] for s in (s1, s2, s3, s5))
    # 评分断言
    assert abs(s1['total'] - 85.25) < 0.01, s1['total']
    assert abs(s2['total'] - 84.75) < 0.01, s2['total']
    assert abs(s3['total'] - 73.50) < 0.01, s3['total']
    assert abs(s5['total'] - 73.50) < 0.01, s5['total']
    assert s3['total'] == s5['total']          # 并列
    assert s3['sc']['S4'] == s5['sc']['S4'] == 80
    assert s3['landed'] < s5['landed']          # 决胜：含税到岸价低者优先
    assert MEMBERS[0]['code'] == 'SUP-01' and MEMBERS[0]['role'] == '主选'
    assert MEMBERS[1]['code'] == 'SUP-02' and MEMBERS[1]['role'] == '备选1'
    assert MEMBERS[2]['code'] == 'SUP-03' and MEMBERS[2]['role'] == '备选2'
    assert RESERVES[0]['code'] == 'SUP-05' and RESERVES[0]['role'] == '候补1'
    # 边界断言
    assert abs(s2['sat'] - 1.0) < 1e-6 and s2['sc']['S3'] == 70   # 满足度1.0但准时<94→70
    assert s3['valid'] == VALID_MIN                                # 报价有效期恰=下限
    print('validate OK: 5家→4家过Q→主SUP-01(85.25)/备1 SUP-02(84.75)/备2 SUP-03(73.50并列胜)/候补SUP-05(73.50)/淘汰SUP-04(Q1)')


def main():
    global RANKED, RANKED_ALL, MEMBERS, RESERVES, TIES
    for s in SUPPLIERS:
        calc_price(s)
        eval_gates(s)
    RANKED, tmin = eval_scores()
    MEMBERS, RESERVES, TIES = apply_decision(RANKED)
    # 为交付物补结论说明
    concl = {
        'SUP-01': '综合最优：质量100+产能余量85+商务90，TCO-ANN 3.3067在目标线内→主选',
        'SUP-02': 'TCO-ANN最低3.0300（S1=100）作价格对冲，但质量85/产能70偏弱→备选1',
        'SUP-03': '质量最佳（S2=100）作质量对冲，与SUP-05并列73.50经决胜胜出→备选2',
        'SUP-05': '与SUP-03并列73.50经决胜落败→候补1，按顺位递补',
        'SUP-04': 'Q1资质合规未过→淘汰，不参与评分',
    }
    for s in SUPPLIERS:
        s['concl'] = concl[s['code']]
        s.setdefault('total', None)
    RANKED_ALL = sorted(SUPPLIERS, key=lambda x: (x.get('rank') is None, x.get('rank') or 99))
    # 淘汰者排最后
    RANKED_ALL = [s for s in RANKED_ALL if s['eligible']] + [s for s in RANKED_ALL if not s['eligible']]
    validate()
    build_attachment1()
    build_attachment2()
    build_attachment3()
    build_attachment4()
    build_attachment5()
    build_deliverable()
    write_stats()


# 名单规则与判例（供附件04/交付物/文案复用）
LIST_RULES = [
    ('入围数决策', 'R1', '评分排序取前3名入围：第1名=主选、第2名=备选1、第3名=备选2；第4名起按名次列候补（候补1/候补2…）按顺位递补', '主1+备2配额'),
    ('并列决胜', 'R2', '加权总分并列（差值<0.005）时依次决胜：①S4资质与商务分高者优先；②含税到岸价低者优先；③供应商编号升序', '总分并列才触发'),
    ('名单有效期', 'R3', f'候选名单有效期至{LIST_VALID}，覆盖首批2025-12到货+第二批2026-03下单窗口；逾期未签约自动失效，须重新复核', '有效期锚定批次'),
    ('主备切换触发', 'R4', '主选出现下列任一情形启动备选切换评审：①连续2个批次交期达成率<90%；②任一批次良品率<98.0%或迁移量检测不合格；③月可承接产能<峰值月需求10,000只持续2个月；④TCO-ANN较签约基准上浮>8%；⑤食品接触证明或ISO9001证书到期未续', '量化阈值'),
    ('备选选择', 'R5', '质量类触发（②）优先评估备选2（质量对冲）；成本/产能类触发（③④）优先评估备选1（价格对冲）；备选间按触发原因匹配', '对冲逻辑'),
    ('淘汰与递补', 'R6', 'Q1~Q6任一未过即淘汰不评分；入围成员签约前出现资质失效/打样不合格/产能不可用/报价超有效期时，按排名顺位由候补递补，候补用尽则重新寻源', '顺位递补'),
]

CASES = [
    ('并列决胜判例',
     'SUP-03锦程包装印刷与SUP-05裕丰包装印刷加权总分均73.50（S1同50、S2 100vs85、S3 70vs85、S4同80）；按R2决胜——S4同分→含税到岸价SUP-03 3.4828<SUP-05 3.6587',
     '总分并列时按S4→含税到岸价→编号顺序决胜，SUP-03列备选2、SUP-05列候补1',
     '并列不改变入围数，仅决定名次与递补顺位'),
    ('产能满足度边界',
     'SUP-02月可承接产能=15,000×(1−20%)=12,000恰=满足度分母，产能满足度=1.000；但交期达成率93.5%<94%→S3由85档落至70档',
     'S3为产能满足度与交期达成率双条件，满足度达标但交期未达94%仍降档',
     '交期达成率是S3独立约束，不能只看产能'),
    ('报价有效期边界',
     'SUP-03报价有效期至2026-01-31恰=Q3下限，判通过；但S4有效期余量分仅得30分（≥2026-01-31最低档）',
     '压线通过Q3仍在S4有效期维度得低分，门槛与评分相互独立',
     '有效期贴近下限的供应商商务稳健性弱，列为备选2需关注续期'),
    ('最低价落选判例',
     'SUP-04华塑包装制品厂裸价2.40元/只、含税到岸价最低，但Q1资质合规未过（经营范围无塑料包装制品制造+无食品接触合规证明）',
     '价格最低不等于可入围，资质合规是硬门槛先于评分',
     '资质不符者即使报价最低也不得进入候选名单'),
    ('目标成本参考',
     'SUP-05裕丰包装印刷TCO-ANN=3.8170略超年度目标¥3.80参考线；SUP-03=3.6448在目标线内',
     '目标成本为参考线非门槛，超目标者仍可按评分入围但在报告中标注',
     '签约谈判可将目标成本作为商务压价依据'),
    ('MOQ与归因边界',
     'SUP-04 MOQ=24,000恰=首批量，Q6本可压线通过；但其Q1已未过，按Q1→Q6顺序首个未过门槛归因为Q1',
     '门槛按顺序判定，首个未过即归因，后续门槛不再判定',
     '归因规则保证每家淘汰原因唯一可追溯'),
]


if __name__ == '__main__':
    main()
