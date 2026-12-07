#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037541705813779 比较供应商报价条件（P1 meta_hit=true）
# 场景：棉朵BloomBaby 自有品牌婴幼儿配方奶粉脱脂乳粉原料2026年框进口比价；
# 4家境外供应商 FOB×2(USD)/CIF(USD)/DDP(EUR) 三术语统一换算到岸总成本
# +USD/EUR双币种归一化+汇率敏感性矩阵(±5%)+付款金融费/MOQ/一次性费用分摊入TCO。
# 全部派生数字由本脚本重算：到岸成本/门槛/敏感性矩阵/评分/边界判例。

import json
import os
import sys
from collections import OrderedDict
from datetime import date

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

TID = '7709037541705813779'
BASE_DATE = date(2025, 11, 1)
G1_VALID_MIN = '2026-03-31'           # G1 报价有效期下限（覆盖首批下单+到货+锁价窗口）
G5_CERT_MIN = '2026-03-31'            # G5 资质证书有效期下限（覆盖首批到货窗口）
FIRST_QTY = 400                       # 首批采购量（吨）
ANNUAL_QTY = 1000                     # 年用量（吨）
BATCHES = [400, 200, 200, 200]        # 采购计划批次（吨）
MONTHLY_AVG = 83.3                    # 月均需求（吨/月）
CAP_GATE = 125                        # G4 产能门槛=月均×1.5≈125吨/月
LEAD_MAX = 100                        # G3 交期上限（天，下单至杭州仓到货）
MOQ_GATE = 400                        # G2 MOQ上限=首批量
TARGET_TCO = 25800.0                  # 目标成本 TCO-ANN 元/吨
DUTY = 0.10                           # 关税税率（脱脂乳粉HS0402.10）
VAT = 0.13                            # 增值税率（乳制品）
INS_RATE = 0.003                      # 海运保险费率=(FOB货值+国际运费)×0.3%
CLEARANCE = 280.0                     # 清关费 元/吨（4家统一）
DOMESTIC = 180.0                      # 国内段运费 上海港→杭州仓 元/吨（4家统一）
FX = {'USD': 7.10, 'EUR': 7.80}       # 汇率锚点 2025-10均值
FX_SHOCKS = OrderedDict([
    ('基准', {'USD': 1.00, 'EUR': 1.00}),
    ('人民币升值5%（USD/EUR同步）', {'USD': 0.95, 'EUR': 0.95}),
    ('人民币贬值5%（USD/EUR同步）', {'USD': 1.05, 'EUR': 1.05}),
    ('仅美元升值5%', {'USD': 0.95, 'EUR': 1.00}),
    ('仅欧元升值5%', {'USD': 1.00, 'EUR': 0.95}),
])

# 附件02+03+04 合并的供应商主数据
# terms: FOB=离岸价(自理运保)/CIF=到岸价(运保内含)/DDP=完税到岸价(分项内含)
SUPPLIERS = [
    {'code': 'SUP-NZ1', 'name': '恒新乳业', 'country': '新西兰', 'port': 'Tauranga港',
     'terms': 'FOB', 'ccy': 'USD', 'price': 2720.0, 'lane': 92.0,
     'moq': 20, 'lead': 78, 'pay': 'T/T 30%预付+70%尾款提单副本后即付（D/P at sight）',
     'fin_rate': 0.0008, 'fin_label': 'T/T混合条款',
     'valid': '2026-04-30', 'capacity': 160,
     'one_time': 3000.0, 'one_time_ccy': 'USD', 'one_time_name': '首批到港专项检测费',
     'reg_no': 'NZ-2021-0417', 'reg_exp': '2027-12-31',
     'qual': '输华乳制品生产企业资质有效', 'iso': 'ISO22000+FSSC22000',
     'punctuality': 93.2, 'yield_rate': 99.0,
     'note': '新西兰恒天然乳品合作社系脱脂乳粉主供；乳粉出口经验12年'},
    {'code': 'SUP-AU2', 'name': '澳晟乳品', 'country': '澳大利亚', 'port': '墨尔本港',
     'terms': 'CIF', 'ccy': 'USD', 'price': 2860.0, 'lane': 88.0,
     'moq': 15, 'lead': 62, 'pay': 'LC即期信用证（货到单到即付款）',
     'fin_rate': 0.0025, 'fin_label': 'LC即期信用证',
     'valid': '2026-03-31', 'capacity': 200,
     'one_time': 0.0, 'one_time_ccy': 'USD', 'one_time_name': '无（同规格已供货免检测费）',
     'reg_no': 'AU-2020-1188', 'reg_exp': '2028-06-30',
     'qual': '输华乳制品生产企业资质有效', 'iso': 'ISO22000+FSSC22000',
     'punctuality': 96.0, 'yield_rate': 99.5,
     'note': 'CIF价USD2,860/吨=货款USD2,782+国际运费USD70+保险USD8（报价内含构成）；交期最短但LC条款金融费最高'},
    {'code': 'SUP-EU3', 'name': '海氏乳业', 'country': '荷兰', 'port': '鹿特丹港',
     'terms': 'DDP', 'ccy': 'EUR', 'price': 3176.66,
     'ddp_items': OrderedDict([
         ('货款（FOB等效）', 2420.00), ('国际海运', 128.00), ('保险', 7.64),
         ('小计（CIF等效完税价格）', 2555.64), ('关税（10%）', 255.56),
         ('增值税（13%）', 365.46), ('DDP合计', 3176.66)]),
     'moq': 300, 'lead': 95, 'pay': 'OA月结60天（赊销账期）',
     'fin_rate': 0.0003, 'fin_label': 'OA月结账期',
     'valid': '2026-05-31', 'capacity': 140,
     'one_time': 800.0, 'one_time_ccy': 'EUR', 'one_time_name': '首批清关代理与仓储贴标费',
     'reg_no': 'NL-2019-0633', 'reg_exp': '2027-09-30',
     'qual': '输华乳制品生产企业资质有效', 'iso': 'ISO22000',
     'punctuality': 94.6, 'yield_rate': 99.2,
     'note': 'DDP到上海港完税价，分项报价见附件02附表；MOQ=300吨仅覆盖首批400吨，后续200吨批须两批合并600吨'},
    {'code': 'SUP-US4', 'name': '加州乳品', 'country': '美国', 'port': '长滩港',
     'terms': 'FOB', 'ccy': 'USD', 'price': 2580.0, 'lane': 110.0,
     'moq': 30, 'lead': 55, 'pay': 'T/T 30%预付+70%尾款月结45天',
     'fin_rate': 0.0008, 'fin_label': 'T/T混合条款',
     'valid': '2026-03-31', 'capacity': 130,
     'one_time': 2500.0, 'one_time_ccy': 'USD', 'one_time_name': '首批到港专项检测费',
     'reg_no': 'US-2018-0977', 'reg_exp': '2026-01-31',
     'qual': '输华乳制品生产企业资质有效', 'iso': 'ISO22000',
     'punctuality': 95.8, 'yield_rate': 99.3,
     'note': '境外生产企业注册证书有效期至2026-01-31，早于首批到货窗口（2026-02~03月）→G5未过；到岸成本三家最低'},
]

GATES = [
    ('G1', '报价有效期', '报价有效期至≥2026-03-31（覆盖首批下单窗口2025-11-15~11-30+到货+锁价）', '≥2026-03-31'),
    ('G2', 'MOQ上限', 'MOQ≤首批采购量400吨/批', '≤400吨'),
    ('G3', '交期上限', '交期（下单至杭州仓到货）≤100天', '≤100天'),
    ('G4', '可承接产能', '月可承接产能≥月均需求83.3吨×1.5≈125吨/月', '≥125吨/月'),
    ('G5', '资质合规', '境外生产企业注册+输华乳制品资质+ISO22000证书齐全，且注册/资质有效期≥2026-03-31覆盖首批到货窗口', '证书有效期≥2026-03-31'),
    ('G6', '目标成本', '年化到岸总成本（TCO-ANN）≤¥25,800/吨', '≤¥25,800/吨'),
]

SCORES = [
    ('S1', '价格竞争力', '按TCO-ANN与入围者最低值之差分档：差≤¥100→100；≤¥300→85；≤¥600→70；>¥600→50', '权重30%'),
    ('S2', '交付与批次匹配', '交期≤65天且MOQ≤200吨（覆盖全部批次）→100；交期≤80天→85；交期≤100天→70；>100天→50；若MOQ>200吨（仅覆盖首批、后续批须合并）在对应档基础上降15分（最低50）', '权重15%'),
    ('S3', '付款条件', '按付款金融费率分档：≤0.05%→100；≤0.10%→85；≤0.20%→70；>0.20%→50', '权重15%'),
    ('S4', '质量与履约', '按附件04履约数据：交期达成率≥95%且批次合格率≥99.0%→90；交期达成率≥90%→70；其余→50', '权重25%'),
    ('S5', '报价有效期', '报价有效期天数（自基准日2025-11-01）≥180天→100；≥90天→85；≥30天→70；<30天→50', '权重15%'),
]
S_WEIGHTS = {'S1': 0.30, 'S2': 0.15, 'S3': 0.15, 'S4': 0.25, 'S5': 0.15}


def valid_days(s):
    return (date.fromisoformat(s['valid']) - BASE_DATE).days


def eval_suppliers():
    """统一口径换算：三术语→到港完税成本→+金融费/清关/国内→TCO-PO1/ANN。"""
    for s in SUPPLIERS:
        rate = FX[s['ccy']]
        if s['terms'] == 'FOB':
            s['goods_cny'] = round(s['price'] * rate, 2)
            s['freight_cny'] = round(s['lane'] * rate, 2)
            s['ins_cny'] = round((s['goods_cny'] + s['freight_cny']) * INS_RATE, 2)
            s['cif_cny'] = round(s['goods_cny'] + s['freight_cny'] + s['ins_cny'], 2)
            s['duty_cny'] = round(s['cif_cny'] * DUTY, 2)
            s['vat_cny'] = round((s['cif_cny'] + s['duty_cny']) * VAT, 2)
            s['port_cny'] = round(s['cif_cny'] + s['duty_cny'] + s['vat_cny'], 2)
            s['invoice_cny'] = s['goods_cny']          # FOB发票货款口径
            s['ddp_total_cny'] = None
        elif s['terms'] == 'CIF':
            s['cif_cny'] = round(s['price'] * rate, 2)
            s['goods_cny'] = s['freight_cny'] = s['ins_cny'] = None  # 运保内含
            s['duty_cny'] = round(s['cif_cny'] * DUTY, 2)
            s['vat_cny'] = round((s['cif_cny'] + s['duty_cny']) * VAT, 2)
            s['port_cny'] = round(s['cif_cny'] + s['duty_cny'] + s['vat_cny'], 2)
            s['invoice_cny'] = s['cif_cny']            # CIF发票货款口径
            s['ddp_total_cny'] = None
        else:  # DDP：EUR分项报价，合计×汇率=到港完税货值
            comp_keys = ['货款（FOB等效）', '国际海运', '保险', '关税（10%）', '增值税（13%）']
            total_eur = sum(s['ddp_items'][k] for k in comp_keys)
            assert abs(s['ddp_items']['DDP合计'] - total_eur) < 0.005, (s['code'], total_eur)
            assert abs(total_eur - s['price']) < 0.005, (s['code'], total_eur)
            s['ddp_total_eur'] = round(total_eur, 2)
            s['ddp_total_cny'] = round(total_eur * rate, 2)
            s['goods_cny'] = s['freight_cny'] = s['ins_cny'] = None
            s['cif_cny'] = None
            s['duty_cny'] = s['vat_cny'] = None        # 关税增值税已含于DDP分项
            s['port_cny'] = s['ddp_total_cny']
            s['invoice_cny'] = s['ddp_total_cny']      # DDP发票=合计口径
        s['fin_cny'] = round(s['invoice_cny'] * s['fin_rate'], 2)
        s['one_time_cny'] = round(s['one_time'] * FX[s['one_time_ccy']], 2)
        s['base'] = round(s['port_cny'] + s['fin_cny'] + CLEARANCE + DOMESTIC, 2)
        s['tco_po1'] = round(s['base'] + s['one_time_cny'] / FIRST_QTY, 2)
        s['tco_ann'] = round(s['base'] + s['one_time_cny'] / ANNUAL_QTY, 2)
        # 汇率敏感性外币敞口部分 = TCO-ANN − 固定项(清关费+国内运费)
        s['fx_exposure'] = round(s['tco_ann'] - CLEARANCE - DOMESTIC, 2)
    return SUPPLIERS


def eval_gates():
    for s in SUPPLIERS:
        s['g'] = OrderedDict()
        s['g']['G1'] = s['valid'] >= G1_VALID_MIN
        s['g']['G2'] = s['moq'] <= MOQ_GATE
        s['g']['G3'] = s['lead'] <= LEAD_MAX
        s['g']['G4'] = s['capacity'] >= CAP_GATE
        s['g']['G5'] = (s['reg_exp'] >= G5_CERT_MIN) and ('输华' in s['qual']) and ('ISO22000' in s['iso'])
        s['g']['G6'] = s['tco_ann'] <= TARGET_TCO
        fails = [k for k, v in s['g'].items() if not v]
        s['eligible'] = len(fails) == 0
        s['first_fail'] = fails[0] if fails else None
        gname = dict((g[0], g[1]) for g in GATES)
        s['fail_reasons'] = '；'.join(f"{k}{gname[k]}未过" for k in fails)
    return SUPPLIERS


def scenario_tco(s, mult_usd, mult_eur):
    """汇率情景下TCO-ANN：外币敞口按币种乘数缩放，固定项不变。"""
    m = mult_usd if s['ccy'] == 'USD' else mult_eur
    return round(s['fx_exposure'] * m + CLEARANCE + DOMESTIC, 2)


def eval_sensitivity():
    out = OrderedDict()
    for label, mult in FX_SHOCKS.items():
        row = OrderedDict()
        for s in SUPPLIERS:
            if s['eligible']:
                row[s['code']] = scenario_tco(s, mult['USD'], mult['EUR'])
        out[label] = row
    return out


def s1_score(tco, tco_min):
    diff = tco - tco_min
    if diff <= 100 + 1e-9:
        return 100
    if diff <= 300 + 1e-9:
        return 85
    if diff <= 600 + 1e-9:
        return 70
    return 50


def s2_score(lead, moq):
    if lead <= 65 and moq <= 200:
        base = 100
    elif lead <= 80:
        base = 85
    elif lead <= 100:
        base = 70
    else:
        base = 50
    if moq > 200:                      # 仅覆盖首批，后续批须合并
        base = max(50, base - 15)
    return base


def s3_score(fin_rate):
    if fin_rate <= 0.0005:
        return 100
    if fin_rate <= 0.0010:
        return 85
    if fin_rate <= 0.0020:
        return 70
    return 50


def s4_score(punctuality, yield_rate):
    if punctuality >= 95 and yield_rate >= 99.0:
        return 90
    if punctuality >= 90:
        return 70
    return 50


def s5_score(s):
    days = valid_days(s)
    if days >= 180:
        return 100
    if days >= 90:
        return 85
    if days >= 30:
        return 70
    return 50


def eval_scores():
    eligible = [s for s in SUPPLIERS if s['eligible']]
    tco_min = min(s['tco_ann'] for s in eligible)
    for s in eligible:
        s['sc'] = OrderedDict()
        s['sc']['S1'] = s1_score(s['tco_ann'], tco_min)
        s['sc']['S2'] = s2_score(s['lead'], s['moq'])
        s['sc']['S3'] = s3_score(s['fin_rate'])
        s['sc']['S4'] = s4_score(s['punctuality'], s['yield_rate'])
        s['sc']['S5'] = s5_score(s)
        s['total'] = round(sum(s['sc'][k] * S_WEIGHTS[k] for k in S_WEIGHTS), 2)
    return sorted(eligible, key=lambda x: -x['total'])


def fmt_money(v):
    return f'{v:,.2f}'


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


def build_attachment1():
    wb, ws = new_book()
    ws.title = '进口需求'
    rows = [
        ('项目', '内容'),
        ('采购主体', '棉朵BloomBaby供应链中心（杭州仓收货）'),
        ('物料', '婴幼儿配方奶粉用脱脂乳粉（食品级，吨装），用于自有品牌「棉朵优护」婴幼儿配方奶粉系列（天猫国际/京东国际在售+国内2家体验店）'),
        ('年用量', f'{ANNUAL_QTY:,}吨（2026-01~2026-12）'),
        ('月均需求', f'{MONTHLY_AVG}吨/月'),
        ('采购计划批次', '首批400吨（2026-02到仓）+后续3批各200吨（2026-05/08/11月到仓），合计1,000吨'),
        ('报价术语口径', '4家境外供应商报价术语不同：FOB离岸价（运保自理）/CIF到岸价（运保内含）/DDP完税到岸价（关税增值税内含），须统一换算为到杭州仓到岸总成本'),
        ('报价币种', 'USD/EUR双币种报价，统一按附件03汇率折算人民币'),
        ('基准日', '2025-11-01；汇率基准=2025-10均值'),
        ('询价范围', '4家境外乳品供应商：SUP-NZ1恒新乳业（新西兰FOB-USD）、SUP-AU2澳晟乳品（澳大利亚CIF-USD）、SUP-EU3海氏乳业（荷兰DDP-EUR）、SUP-US4加州乳品（美国FOB-USD）'),
        ('运输方式', '全部海运整柜/拼柜至上海港，清关后内陆段至杭州仓'),
    ]
    write_table(ws, '棉朵BloomBaby · 附件01 进口需求与目标成本',
                ['项目', '内容'], rows, [18, 110])

    ws = wb.create_sheet('目标与硬性要求')
    rows = [
        ('目标成本', f'TCO-ANN≤¥{TARGET_TCO:,.0f}/吨（到岸总成本口径：完税到岸货值+关税+增值税+清关费+国内运费+付款金融费+一次性费用年化分摊）'),
        ('G1 报价有效期', '报价有效期至≥2026-03-31，须覆盖首批下单窗口（2025-11-15~11-30）至首批到货（2026-02~03月）+价格锁定窗口'),
        ('G2 MOQ上限', f'MOQ≤首批采购量{MOQ_GATE}吨/批'),
        ('G3 交期上限', f'交期（下单至杭州仓到货）≤{LEAD_MAX}天'),
        ('G4 可承接产能', f'月可承接产能≥{CAP_GATE}吨/月（月均需求{MONTHLY_AVG}吨×1.5）'),
        ('G5 资质合规', '境外生产企业注册（海关总署）+输华乳制品生产企业资质+ISO22000证书齐全，注册/资质有效期≥2026-03-31覆盖首批到货窗口，经营范围覆盖乳粉/乳制品生产'),
        ('G6 目标成本', f'年化到岸总成本（TCO-ANN）≤¥{TARGET_TCO:,.0f}/吨'),
        ('汇率参数', 'USD/CNY=7.10、EUR/CNY=7.80（2025-10均值，附件03）；汇率敏感性按±5%情景测算'),
        ('关税/税率', '脱脂乳粉HS0402.10关税10%（完税价格=CIF成交价格）；增值税13%（乳制品，计税价格=完税价格+关税）；海运保险0.3%×(FOB货值+国际运费)'),
        ('固定费用', f'清关费¥{CLEARANCE:,.0f}/吨+国内段运费¥{DOMESTIC:,.0f}/吨（上海港→杭州仓，4家统一费率）'),
        ('付款金融费', '按付款条款费率计入TCO：LC即期信用证0.25%、T/T预付+尾款即付混合0.08%、OA月结60天0.03%（基数=应付发票货款CNY）'),
        ('一次性费用', '首批专项检测/清关代理等一次性投入：TCO-PO1按首批400吨分摊、TCO-ANN按年用量1,000吨分摊'),
        ('评分权重', 'S1价格30%/S2交付与批次匹配15%/S3付款15%/S4质量履约25%/S5有效期15%（附件05唯一判定依据）'),
    ]
    write_table(ws, '目标成本与硬性要求（门槛详见附件05）',
                ['项目', '内容'], rows, [18, 110])
    save_wb(wb, os.path.join(ATT, '附件01_进口需求与目标成本.xlsx'))


def build_attachment2():
    wb, ws = new_book()
    ws.title = '报价单'
    ws.cell(row=1, column=1, value='棉朵BloomBaby · 附件02 供应商报价单（4家境外供应商RFQ报价，外币单价/吨）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:P1')
    ws.cell(row=2, column=1, value='报价有效期、交期、付款条款均为各供应商书面报价原文；术语含义：FOB=离岸价运保自理、CIF=到岸价运保内含、DDP=完税到岸价关税增值税内含。').font = openpyxl.styles.Font(size=10)
    ws.merge_cells('A2:P2')
    headers = ['供应商', '国家/港口', '报价术语', '币种', '报价单价(外币/吨)', '报价口径说明',
               'MOQ(吨/批)', '交期(天)', '付款条款', '付款金融费率', '报价有效期至',
               '月可承接产能(吨)', '一次性费用', '资质摘要', '备注']
    for c, h in enumerate(headers, 1):
        ws.cell(row=4, column=c, value=h)
    style_header(ws, 4, len(headers))
    r = 5
    for s in SUPPLIERS:
        if s['terms'] == 'DDP':
            scope = f"DDP到{('上海港')}完税价，分项见「DDP分项报价」表"
        elif s['terms'] == 'CIF':
            scope = 'CIF上海港到岸价（国际运费+保险已含）'
        else:
            scope = f"FOB {s['port']}交货价（国际运费+保险自理）"
        vals = [
            f"{s['code']} {s['name']}", f"{s['country']}/{s['port']}", s['terms'], s['ccy'],
            f"{s['price']:,.2f}", scope,
            f"{s['moq']:,}", s['lead'], s['pay'], f"{s['fin_rate']*100:.2f}%（{s['fin_label']}）",
            s['valid'], f"{s['capacity']:,}",
            f"{s['one_time_name']} {s['one_time']:,.0f} {s['one_time_ccy']}" if s['one_time'] else s['one_time_name'],
            f"{s['reg_no']}（至{s['reg_exp']}）；{s['qual']}；{s['iso']}", s['note'],
        ]
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    autowidth(ws, [15, 14, 8, 6, 14, 30, 9, 8, 32, 16, 11, 12, 26, 52, 52])
    wrap_all(ws, min_row=4)
    ws.freeze_panes = ws.cell(row=5, column=1)

    ws = wb.create_sheet('DDP分项报价')
    ws.cell(row=1, column=1, value='SUP-EU3海氏乳业 DDP分项报价（EUR/吨，报价单原文分解）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:E1')
    ws.cell(row=2, column=1, value='口径：DDP到上海港完税价=货款+国际海运+保险+关税+增值税；关税=（货款+运费+保险）×10%，增值税=（CIF等效+关税）×13%；不含清关代理费¥280/吨与国内段运费¥180/吨（按附件03统一费率另计）。').font = openpyxl.styles.Font(size=10)
    ws.merge_cells('A2:E2')
    headers = ['分项', '金额(EUR/吨)', '计算口径', '折CNY(汇率7.80)', '备注']
    for c, h in enumerate(headers, 1):
        ws.cell(row=4, column=c, value=h)
    style_header(ws, 4, len(headers))
    eu = next(s for s in SUPPLIERS if s['code'] == 'SUP-EU3')
    ddp_notes = {
        '货款（FOB等效）': '鹿特丹FOB等效货值',
        '国际海运': '鹿特丹→上海海运运费',
        '保险': '(货款+运费)×0.3%=7.644→报价取7.64',
        '小计（CIF等效完税价格）': '货款+运费+保险=关税完税价格',
        '关税（10%）': '2555.64×10%=255.564→报价取255.56',
        '增值税（13%）': '(2555.64+255.56)×13%=365.456→报价取365.46',
        'DDP合计': '分项加总=3176.66，即报价单价',
    }
    r = 5
    for k, v in eu['ddp_items'].items():
        vals = [k, f'{v:,.2f}', ddp_notes[k], f'{v*FX["EUR"]:,.2f}', '']
        for c, val in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=val)
        r += 1
    autowidth(ws, [26, 14, 50, 14, 10])
    wrap_all(ws, min_row=4)
    ws.freeze_panes = ws.cell(row=5, column=1)

    ws = wb.create_sheet('CIF构成说明')
    ws.cell(row=1, column=1, value='SUP-AU2澳晟乳品 CIF报价构成（USD/吨）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:D1')
    headers = ['分项', '金额(USD/吨)', '说明', '备注']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    rows = [
        ('货款', '2,782.00', '墨尔本FOB等效货值', ''),
        ('国际运费', '70.00', '墨尔本→上海海运（报价内含）', '参考线路运价USD88/吨见附件03'),
        ('保险', '8.00', '海运货物保险（报价内含，费率约0.28%）', 'FOB报价换算保险费率0.3%见附件03'),
        ('CIF合计', '2,860.00', '=报价单价，即CIF上海港到岸价', '关税完税价格=CIF成交价格'),
    ]
    r = 4
    for row in rows:
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    autowidth(ws, [14, 14, 52, 40])
    wrap_all(ws, min_row=3)
    ws.freeze_panes = ws.cell(row=4, column=1)
    save_wb(wb, os.path.join(ATT, '附件02_供应商报价单.xlsx'))


def build_attachment3():
    wb, ws = new_book()
    ws.title = '汇率与费率'
    ws.cell(row=1, column=1, value='棉朵BloomBaby · 附件03 汇率与国际物流费率（2025-10均值/2025-11-01基准）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:F1')
    ws.cell(row=2, column=1, value='全部外币金额按本表汇率折算人民币；汇率敏感性情景按±5%单边/同步冲击测算。').font = openpyxl.styles.Font(size=10)
    ws.merge_cells('A2:F2')
    headers = ['币种对', '汇率(CNY)', '基准期间', '备注']
    for c, h in enumerate(headers, 1):
        ws.cell(row=4, column=c, value=h)
    style_header(ws, 4, len(headers))
    r = 5
    for pair, rate in FX.items():
        vals = [f'{pair}/CNY', f'{rate:.2f}', '2025-10均值', '品牌部财务汇率锚点']
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    r += 1
    ws.cell(row=r, column=1, value='线路海运运费参考（FOB报价换算用；CIF/DDP报价已内含）').font = openpyxl.styles.Font(bold=True)
    r += 1
    headers = ['线路', '运价', '币种', '计价单位', '对应供应商', '备注']
    for c, h in enumerate(headers, 1):
        ws.cell(row=r, column=c, value=h)
    style_header(ws, r, len(headers))
    r += 1
    lanes = [
        ('新西兰Tauranga→上海', '92.00', 'USD', '元/吨', 'SUP-NZ1恒新乳业（FOB，须自理运费）', '20尺/40尺柜混箱均摊价'),
        ('澳大利亚墨尔本→上海', '88.00', 'USD', '元/吨', 'SUP-AU2澳晟乳品（CIF内含，参考）', '报价内含运费USD70/吨'),
        ('荷兰鹿特丹→上海', '128.00', 'EUR', '元/吨', 'SUP-EU3海氏乳业（DDP分项内含）', '见附件02 DDP分项报价'),
        ('美国长滩→上海', '110.00', 'USD', '元/吨', 'SUP-US4加州乳品（FOB，须自理运费）', '美西→上海直航均摊价'),
    ]
    for lane in lanes:
        for c, v in enumerate(lane, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    r += 1
    ws.cell(row=r, column=1, value='税费与固定费用参数').font = openpyxl.styles.Font(bold=True)
    r += 1
    headers = ['参数', '数值', '计价口径', '备注']
    for c, h in enumerate(headers, 1):
        ws.cell(row=r, column=c, value=h)
    style_header(ws, r, len(headers))
    r += 1
    params = [
        ('海运货物保险费率', '0.3%', '保费=(FOB货值+国际运费)×0.3%', 'FOB报价须自行加保；CIF/DDP报价保险已内含'),
        ('关税税率', '10%', '完税价格=CIF成交价格（FOB须先换算CIF等效）', '脱脂乳粉HS0402.10.00，最惠国税率'),
        ('增值税率', '13%', '计税价格=完税价格+关税', '乳制品增值税率'),
        ('清关费', '¥280/吨', '报关/商检/港务/堆场均摊', '4家供应商统一费率'),
        ('国内段运费', '¥180/吨', '上海港→杭州仓整车/零担均摊', '4家供应商统一费率'),
        ('付款金融费用率-LC即期', '0.25%', '按应付发票货款CNY计（开证+议付+确认费）', 'SUP-AU2适用'),
        ('付款金融费用率-T/T混合', '0.08%', '按应付发票货款CNY计（电汇+手续费）', 'SUP-NZ1/SUP-US4适用'),
        ('付款金融费用率-OA月结60天', '0.03%', '按应付发票货款CNY计（账户管理+电汇）', 'SUP-EU3适用'),
    ]
    for p in params:
        for c, v in enumerate(p, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    autowidth(ws, [22, 14, 46, 50])
    wrap_all(ws, min_row=4)
    ws.freeze_panes = ws.cell(row=5, column=1)

    ws = wb.create_sheet('汇率敏感性口径')
    rows = [
        ('情景', 'USD乘数', 'EUR乘数', '说明'),
        ('基准', '1.00', '1.00', '2025-10均值汇率'),
        ('人民币升值5%（USD/EUR同步）', '0.95', '0.95', '两币种对人民币同步升值5%'),
        ('人民币贬值5%（USD/EUR同步）', '1.05', '1.05', '两币种对人民币同步贬值5%'),
        ('仅美元升值5%', '0.95', '1.00', 'USD对人民币升值5%、EUR不变'),
        ('仅欧元升值5%', '1.00', '0.95', 'EUR对人民币升值5%、USD不变'),
    ]
    write_table(ws, '汇率敏感性测算口径（TCO-ANN情景值）',
                ['情景', 'USD乘数', 'EUR乘数', '说明'], rows, [34, 12, 12, 44])
    ws2 = wb.create_sheet('口径说明')
    headers = ['序号', '口径说明']
    for c, h in enumerate(headers, 1):
        ws2.cell(row=2, column=c, value=h)
    style_header(ws2, 2, len(headers))
    notes = [
        '到岸总成本=TCO（Total Cost of Ownership）统一口径：完税到岸货值+关税+增值税+清关费+国内段运费+付款金融费+一次性费用分摊。',
        '三术语换算：FOB→+国际运费+保险→CIF等效→关税（完税价格×10%）→增值税（（完税价格+关税）×13%）；CIF→直接以CIF价为完税价格→关税→增值税；DDP→分项报价合计即到港完税货值（关税增值税已内含）。',
        '完税到岸货值统一为「到上海港完税价」；清关费¥280/吨与国内段运费¥180/吨4家统一另计，至杭州仓口径。',
        '付款金融费=应付发票货款CNY×付款条款费率：FOB按FOB货款、CIF按CIF价、DDP按DDP合计。',
        '一次性费用（首批专项检测/清关代理等）：TCO-PO1按首批400吨分摊、TCO-ANN按年用量1,000吨分摊；G6与S1判定口径=TCO-ANN。',
        '汇率敏感性：外币敞口部分（TCO-ANN−清关费−国内运费）按情景乘数缩放，固定项¥460/吨不变；目标成本线¥25,800/吨对照判定。',
        '数据基准：2025-11-01；汇率=2025-10均值；海运/税费/费率为2025-10市场询价与法规口径。',
    ]
    for i, n in enumerate(notes, 1):
        ws2.cell(row=2 + i, column=1, value=i)
        ws2.cell(row=2 + i, column=2, value=n)
    ws2.cell(row=1, column=1, value='棉朵BloomBaby · 附件03 费率与口径说明').font = openpyxl.styles.Font(bold=True, size=12)
    ws2.merge_cells('A1:B1')
    autowidth(ws2, [8, 120])
    wrap_all(ws2, min_row=2)
    ws2.freeze_panes = ws2.cell(row=3, column=1)
    save_wb(wb, os.path.join(ATT, '附件03_汇率与国际物流费率.xlsx'))


def build_attachment4():
    wb, ws = new_book()
    ws.title = '资质证照'
    ws.cell(row=1, column=1, value='棉朵BloomBaby · 附件04 供应商资质与履约摘要（4家境外供应商，2025-11-01口径）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:H1')
    ws.cell(row=2, column=1, value='证照清单+经营范围覆盖判定+有效期联动；G5判定：境外生产企业注册（海关总署）+输华乳制品资质+ISO22000齐全，且证书有效期≥2026-03-31覆盖首批到货窗口。').font = openpyxl.styles.Font(size=10)
    ws.merge_cells('A2:H2')
    headers = ['供应商', '境外生产企业注册号', '注册证书有效期至', '输华乳制品资质', 'ISO22000/FSSC22000',
               '经营范围覆盖判定', 'G5证照判定', '备注']
    for c, h in enumerate(headers, 1):
        ws.cell(row=4, column=c, value=h)
    style_header(ws, 4, len(headers))
    r = 5
    for s in SUPPLIERS:
        g5_cert = s['reg_exp'] >= G5_CERT_MIN
        vals = [f"{s['code']} {s['name']}", s['reg_no'], s['reg_exp'], s['qual'], s['iso'],
                '覆盖（乳粉/乳制品生产）',
                '通过' if g5_cert else f"未过（注册证书{s['reg_exp']}<2026-03-31，未覆盖首批到货窗口）",
                '证书2026-01-31到期早于首批到货' if s['code'] == 'SUP-US4' else '证照齐全有效']
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    autowidth(ws, [15, 18, 14, 26, 18, 24, 44, 30])
    wrap_all(ws, min_row=4)
    ws.freeze_panes = ws.cell(row=5, column=1)

    ws = wb.create_sheet('履约数据')
    ws.cell(row=1, column=1, value='近12个月履约数据（供应商自报+我方验厂/验货核实）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:G1')
    headers = ['供应商', '交期达成率(近12月)', '批次合格率(近12月)', '月可承接产能(吨)',
               '一次性费用', '报价有效期至', '履约备注']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    r = 4
    perf_notes = {
        'SUP-NZ1': '海运78天为报价交期；近12月准时率93.2%、合格率99.0%',
        'SUP-AU2': '墨尔本直航62天交期最短；近12月准时率96.0%、合格率99.5%，同规格稳定供货',
        'SUP-EU3': '鹿特丹线95天交期最长接近100天上限；近12月准时率94.6%、合格率99.2%',
        'SUP-US4': '美西直航55天交期最短；近12月准时率95.8%、合格率99.3%；资质证书到期风险',
    }
    for s in SUPPLIERS:
        vals = [f"{s['code']} {s['name']}", f"{s['punctuality']}%", f"{s['yield_rate']}%",
                f"{s['capacity']:,}",
                f"{s['one_time']:,.0f} {s['one_time_ccy']}" if s['one_time'] else '无',
                s['valid'], perf_notes[s['code']]]
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    autowidth(ws, [15, 18, 18, 15, 22, 12, 56])
    wrap_all(ws, min_row=3)
    ws.freeze_panes = ws.cell(row=4, column=1)
    save_wb(wb, os.path.join(ATT, '附件04_供应商资质与履约摘要.xlsx'))


def build_attachment5():
    wb, ws = new_book()
    ws.title = '门槛规则'
    ws.cell(row=1, column=1, value='棉朵BloomBaby · 附件05 比价门槛与评分规则（G1~G6/S1~S5，唯一判定依据）').font = openpyxl.styles.Font(bold=True, size=12)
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
    ws.cell(row=r, column=1, value='落选归因规则：按G1→G6顺序判定，首个未过门槛为归因门槛；通过全部门槛者进入评分。').font = openpyxl.styles.Font(size=10)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
    autowidth(ws, [10, 16, 76, 22, 10])
    wrap_all(ws, min_row=3)
    ws.freeze_panes = ws.cell(row=4, column=1)

    ws = wb.create_sheet('到岸成本换算公式')
    ws.cell(row=1, column=1, value='统一口径换算公式（到岸总成本唯一口径）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:C1')
    headers = ['层级', '公式', '说明']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    formulas = [
        ('货款CNY', '报价单价(外币)×汇率', 'USD×7.10/EUR×7.80；FOB=FOB价、CIF=CIF价、DDP=分项合计'),
        ('国际运费CNY', '线路运价(外币/吨)×汇率', '仅FOB报价自理；CIF/DDP报价已内含'),
        ('保险CNY', '(FOB货款CNY+国际运费CNY)×0.3%', '仅FOB报价自理加保；CIF/DDP报价已内含'),
        ('CIF等效CNY', 'FOB：货款+运费+保险；CIF：报价价即CIF', '关税完税价格=CIF成交价格'),
        ('关税CNY', 'CIF等效CNY×10%', 'FOB/CIF口径；DDP报价关税已分项内含'),
        ('增值税CNY', '(CIF等效CNY+关税CNY)×13%', 'FOB/CIF口径；DDP报价增值税已分项内含'),
        ('到港完税货值CNY', 'FOB/CIF：CIF等效+关税+增值税；DDP：分项合计×汇率', '统一为到上海港完税价'),
        ('付款金融费CNY', '应付发票货款CNY×付款条款费率', 'FOB按FOB货款、CIF按CIF价、DDP按DDP合计；LC0.25%/TT0.08%/OA0.03%'),
        ('到岸总成本TCO', '到港完税货值+金融费+清关费¥280+国内运费¥180+一次性费用÷分摊量', 'TCO-PO1÷首批400吨、TCO-ANN÷年用量1,000吨；G6/S1判定口径=TCO-ANN'),
        ('汇率敏感性', 'TCO-ANN情景值=(TCO-ANN−¥460)×币种乘数+¥460', '外币敞口按USD/EUR情景乘数缩放；清关费+国内运费¥460固定不变'),
    ]
    r = 4
    for row in formulas:
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    autowidth(ws, [18, 66, 62])
    wrap_all(ws, min_row=3)
    ws.freeze_panes = ws.cell(row=4, column=1)

    ws = wb.create_sheet('评分规则')
    ws.cell(row=1, column=1, value='加权评分规则（仅对通过G1~G6者评分）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:D1')
    headers = ['评分项', '权重', '分档规则', '数据来源']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    r = 4
    for code, name, rule, wt in SCORES:
        src = {'S1': 'TCO-ANN测算值', 'S2': '附件01批次计划+附件02交期/MOQ',
               'S3': '附件02付款条款+付款金融费率', 'S4': '附件04交期达成率/合格率',
               'S5': '附件02报价有效期'}[code]
        vals = [f'{code} {name}', wt, rule, src]
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    r += 1
    ws.cell(row=r, column=1, value='总分=0.30×S1+0.15×S2+0.15×S3+0.25×S4+0.15×S5；分档边界值取等号归入较高档。').font = openpyxl.styles.Font(size=10)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    autowidth(ws, [18, 8, 84, 30])
    wrap_all(ws, min_row=3)
    ws.freeze_panes = ws.cell(row=4, column=1)
    save_wb(wb, os.path.join(ATT, '附件05_比价门槛与评分规则.xlsx'))


def build_deliverable():
    wb, ws = new_book()
    ws.title = '门槛判定'
    ws.cell(row=1, column=1, value='棉朵BloomBaby · 进口奶粉原料供应商比价 · Sheet1 门槛判定（G1~G6）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:L1')
    headers = ['供应商', '国家/港口', '术语/币种', 'G1有效期', 'G2 MOQ', 'G3交期', 'G4产能', 'G5资质', 'G6 TCO-ANN',
               '判定结果', '首个未过门槛', '备注']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    r = 4
    for s in SUPPLIERS:
        g1 = f"{s['valid']}≥{G1_VALID_MIN}" if s['g']['G1'] else f"{s['valid']}<{G1_VALID_MIN}"
        g2 = f"{s['moq']}≤{MOQ_GATE}" if s['g']['G2'] else f"{s['moq']}>{MOQ_GATE}"
        g3 = f"{s['lead']}天≤{LEAD_MAX}" if s['g']['G3'] else f"{s['lead']}天>{LEAD_MAX}"
        g4 = f"{s['capacity']}≥{CAP_GATE}" if s['g']['G4'] else f"{s['capacity']}<{CAP_GATE}"
        g5 = '证照齐全且有效期覆盖到货窗' if s['g']['G5'] else '注册证书有效期不足'
        g6 = f"{fmt_money(s['tco_ann'])}≤{fmt_money(TARGET_TCO)}" if s['g']['G6'] else f"{fmt_money(s['tco_ann'])}>{fmt_money(TARGET_TCO)}"
        vals = [f"{s['code']} {s['name']}", f"{s['country']}/{s['port']}", f"{s['terms']}/{s['ccy']}",
                ('通过' if s['g']['G1'] else '未过') + ' ' + g1,
                ('通过' if s['g']['G2'] else '未过') + ' ' + g2,
                ('通过' if s['g']['G3'] else '未过') + ' ' + g3,
                ('通过' if s['g']['G4'] else '未过') + ' ' + g4,
                ('通过' if s['g']['G5'] else '未过') + ' ' + g5,
                ('通过' if s['g']['G6'] else '未过') + ' ' + g6,
                '入围' if s['eligible'] else '落选',
                s['first_fail'] or '—',
                {'SUP-US4': '到岸成本最低但资质落选（最低价落选判例）',
                 'SUP-AU2': '有效期恰=G1门槛日判通过（边界）',
                 'SUP-NZ1': '有效期180天恰=≥180档（边界）',
                 'SUP-EU3': 'MOQ=300仅覆盖首批；交期95天接近上限'}.get(s['code'], '—')]
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    autowidth(ws, [15, 16, 10, 20, 14, 16, 14, 22, 20, 8, 10, 40])
    wrap_all(ws, min_row=3)
    ws.freeze_panes = ws.cell(row=4, column=1)

    ws = wb.create_sheet('到岸成本测算')
    ws.cell(row=1, column=1, value='棉朵BloomBaby · 进口奶粉原料比价 · Sheet2 到岸总成本测算（元/吨，到杭州仓）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:P1')
    headers = ['供应商', '术语/币种', '单价(外币/吨)', '汇率', '货款CNY', '国际运费CNY', '保险CNY',
               'CIF等效CNY', '关税CNY', '增值税CNY', '到港完税货值CNY', '付款金融费CNY',
               '清关费+国内运费', '一次性费用', 'TCO-PO1', 'TCO-ANN']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    r = 4
    for s in SUPPLIERS:
        if s['terms'] == 'DDP':
            goods = freight = ins = cif = duty = vat = '含于DDP分项'
            port = fmt_money(s['port_cny'])
            one_time = f"{s['one_time']:,.0f}EUR→{fmt_money(s['one_time_cny'])}（PO1+{s['one_time_cny']/FIRST_QTY:.2f}/ANN+{s['one_time_cny']/ANNUAL_QTY:.2f}）" if s['one_time'] else '0'
        elif s['terms'] == 'CIF':
            goods = freight = ins = '含于CIF价'
            cif = fmt_money(s['cif_cny'])
            duty = fmt_money(s['duty_cny']); vat = fmt_money(s['vat_cny'])
            port = fmt_money(s['port_cny'])
            one_time = '0'
        else:
            goods = fmt_money(s['goods_cny']); freight = fmt_money(s['freight_cny']); ins = fmt_money(s['ins_cny'])
            cif = fmt_money(s['cif_cny']); duty = fmt_money(s['duty_cny']); vat = fmt_money(s['vat_cny'])
            port = fmt_money(s['port_cny'])
            one_time = f"{s['one_time']:,.0f}USD→{fmt_money(s['one_time_cny'])}（PO1+{s['one_time_cny']/FIRST_QTY:.2f}/ANN+{s['one_time_cny']/ANNUAL_QTY:.2f}）" if s['one_time'] else '0'
        vals = [f"{s['code']} {s['name']}", f"{s['terms']}/{s['ccy']}", f"{s['price']:,.2f}",
                f"{FX[s['ccy']]:.2f}", goods, freight, ins, cif, duty, vat, port,
                fmt_money(s['fin_cny']), f"{fmt_money(CLEARANCE+DOMESTIC)}",
                one_time, fmt_money(s['tco_po1']), fmt_money(s['tco_ann'])]
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    ws.cell(row=r, column=1, value='公式：FOB→货款+运费+保险=CIF等效→+关税(×10%)+增值税(×13%)=到港完税货值；CIF→CIF价即完税价格→+关税+增值税；DDP→分项合计即到港完税货值（关税增值税内含）。TCO=到港完税货值+付款金融费+清关费¥280+国内运费¥180+一次性费用÷分摊量（PO1÷400/ANN÷1,000）。')
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=16)
    r += 2
    ws.cell(row=r, column=1, value=f"目标成本校验：TCO-ANN≤¥{fmt_money(TARGET_TCO)}/吨；TCO-PO1为首批口径参考线，同受目标线约束。汇率敏感性见Sheet3。").font = openpyxl.styles.Font(size=10)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=16)
    autowidth(ws, [15, 10, 12, 7, 12, 12, 10, 13, 11, 11, 14, 12, 13, 40, 12, 12])
    wrap_all(ws, min_row=3)
    ws.freeze_panes = ws.cell(row=4, column=1)

    ws = wb.create_sheet('汇率敏感性矩阵')
    ws.cell(row=1, column=1, value='棉朵BloomBaby · 进口奶粉原料比价 · Sheet3 汇率敏感性矩阵（TCO-ANN，元/吨）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:H1')
    headers = ['汇率情景', 'USD乘数', 'EUR乘数'] + [f"{s['code']} {s['name']}" for s in SUPPLIERS if s['eligible']] + ['超目标判定', '最低成本']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    r = 4
    sens = eval_sensitivity()
    for label, mult in FX_SHOCKS.items():
        row_vals = [label, f"{mult['USD']:.2f}", f"{mult['EUR']:.2f}"]
        tcos = [sens[label][s['code']] for s in SUPPLIERS if s['eligible']]
        row_vals += [fmt_money(v) for v in tcos]
        over = [s['code'] for s in SUPPLIERS if s['eligible'] and sens[label][s['code']] > TARGET_TCO]
        row_vals.append('全部达标' if not over else f"超标：{'、'.join(over)}")
        row_vals.append(f"{min(tcos):,.2f}")
        for c, v in enumerate(row_vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    r += 1
    ws.cell(row=r, column=1, value='口径：TCO-ANN情景值=(TCO-ANN−¥460固定项)×币种乘数+¥460；外币敞口=货款+运费+保险+关税+增值税+金融费+一次性费用CNY部分，随汇率同比例缩放。').font = openpyxl.styles.Font(size=10)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(headers))
    r += 1
    ws.cell(row=r, column=1, value=f"目标成本线¥{fmt_money(TARGET_TCO)}/吨；情景排序变化：基准EU<NZ<AU；仅USD升值5%→NZ反超EU（汇率单边波动可改变选定结论）。").font = openpyxl.styles.Font(size=10)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(headers))
    autowidth(ws, [26, 9, 9] + [16] * 3 + [22, 12])
    wrap_all(ws, min_row=3)
    ws.freeze_panes = ws.cell(row=4, column=1)

    ws = wb.create_sheet('评分与排序')
    ws.cell(row=1, column=1, value='棉朵BloomBaby · 进口奶粉原料比价 · Sheet4 评分与排序（S1~S5，权重30/15/15/25/15）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:J1')
    headers = ['供应商', 'S1价格(30%)', 'S2交付批次(15%)', 'S3付款(15%)', 'S4质量履约(25%)',
               'S5有效期(15%)', '加权总分', '排名', '分档依据', '结论']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    r = 4
    rank_map = {s['code']: i + 1 for i, s in enumerate(SCORED)}
    tco_min_sc = min(x['tco_ann'] for x in SCORED)
    nz_sc = next(s for s in SCORED if s['code'] == 'SUP-NZ1')
    au_sc = next(s for s in SCORED if s['code'] == 'SUP-AU2')
    basis = {
        'SUP-EU3': 'S1差0→100；S2交期95天→70且MOQ=300>200降15→55；S3 OA费率0.03%→100；S4准时94.6%/合格99.2%→70；S5有效期211天→100',
        'SUP-NZ1': f"S1差{nz_sc['tco_ann']-tco_min_sc:.2f}→85；S2交期78天→85；S3 T/T费率0.08%→85；S4准时93.2%/合格99.0%→70；S5有效期180天→100",
        'SUP-AU2': f"S1差{au_sc['tco_ann']-tco_min_sc:.2f}→70；S2交期62天+MOQ15→100；S3 LC费率0.25%→50；S4准时96.0%/合格99.5%→90；S5有效期150天→85",
    }
    for s in SCORED:
        vals = [f"{s['code']} {s['name']}",
                f"{s['sc']['S1']}（{fmt_money(s['tco_ann'])}）",
                f"{s['sc']['S2']}（交期{s['lead']}天/MOQ{s['moq']}吨）",
                f"{s['sc']['S3']}（费率{s['fin_rate']*100:.2f}%）",
                f"{s['sc']['S4']}（准时{s['punctuality']}%/合格{s['yield_rate']}%）",
                f"{s['sc']['S5']}（有效期{valid_days(s)}天）",
                f"{s['total']:.2f}", rank_map[s['code']],
                basis[s['code']],
                '主推' if s['code'] == 'SUP-EU3' else ('备选' if s['code'] == 'SUP-NZ1' else '观察')]
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    ws.cell(row=r, column=1, value='总分=0.30×S1+0.15×S2+0.15×S3+0.25×S4+0.15×S5；SUP-US4因G5资质未过门槛不参与评分。')
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=10)
    autowidth(ws, [15, 15, 18, 14, 20, 15, 10, 6, 72, 8])
    wrap_all(ws, min_row=3)
    ws.freeze_panes = ws.cell(row=4, column=1)

    ws = wb.create_sheet('边界判例与选定建议')
    ws.cell(row=1, column=1, value='棉朵BloomBaby · 进口奶粉原料比价 · Sheet5 边界判例与选定建议').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:D1')
    headers = ['判例/事项', '事实与数据', '判定含义', '处理建议']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    scored_totals = {s['code']: s['total'] for s in SCORED}
    eu = next(s for s in SUPPLIERS if s['code'] == 'SUP-EU3')
    nz = next(s for s in SUPPLIERS if s['code'] == 'SUP-NZ1')
    au = next(s for s in SUPPLIERS if s['code'] == 'SUP-AU2')
    us = next(s for s in SUPPLIERS if s['code'] == 'SUP-US4')
    cases = [
        ('最低价落选判例',
         f"SUP-US4加州乳品FOB USD2,580为四家最低报价，TCO-ANN={fmt_money(us['tco_ann'])}三家最低；但境外生产企业注册证书有效期至2026-01-31<2026-03-31，未覆盖首批到货窗口（G5未过）",
         '到岸成本最低≠可供：资质有效期联动到货日是跨境采购硬门槛',
         'US供应商可作为2026H2备选重新评估（待注册证书续期）；本年框不入围'),
        ('汇率敏感性反转判例',
         f"基准排序EU{fmt_money(eu['tco_ann'])}<NZ{fmt_money(nz['tco_ann'])}<AU{fmt_money(au['tco_ann'])}；仅USD升值5%情景→NZ≈{fmt_money(scenario_tco(nz,0.95,1.0))}反超EU≈{fmt_money(eu['tco_ann'])}；人民币贬值5%情景→三家TCO-ANN全部>¥{fmt_money(TARGET_TCO)}目标线",
         '汇率单边波动可改变成本排序；同步贬值5%全线超支，汇率是本比价最大外部风险',
         '签约锁价条款+远期结汇/期权对冲纳入商务谈判；EU报价有效期最长（至2026-05-31）为稳定性优势'),
        ('目标线穿越判例',
         f"SUP-AU2 TCO-ANN={fmt_money(au['tco_ann'])}距¥{fmt_money(TARGET_TCO)}目标线仅¥{fmt_money(TARGET_TCO-au['tco_ann'])}；其外币敞口¥{fmt_money(au['fx_exposure'])}/吨，人民币贬值约{(TARGET_TCO-au['tco_ann'])/au['fx_exposure']*100:.2f}%即越线（NZ需贬值约{(TARGET_TCO-nz['tco_ann'])/nz['fx_exposure']*100:.2f}%、EU约{(TARGET_TCO-eu['tco_ann'])/eu['fx_exposure']*100:.2f}%）",
         'AU成本缓冲最薄，对汇率最敏感；EU敞口最低抗贬值能力最强',
         'AU作观察级供应商；启用前须锁定汇率或调价条款'),
        ('MOQ与批次匹配判例',
         f"SUP-EU3 MOQ=300吨仅覆盖首批400吨，后续3批各200吨<MOQ须两两合并为600吨下单；NZ MOQ=20吨、AU MOQ=15吨覆盖全部批次",
         'MOQ与采购批次不匹配导致到货节奏与库存资金占用变化（S2降档）',
         '启用EU前协商MOQ降至≤200吨或将年框调整为两批各500吨'),
        ('边界判例汇总',
         'SUP-AU2报价有效期2026-03-31恰=G1门槛日判通过；SUP-NZ1有效期180天恰=≥180天档→S5=100；SUP-US4产能130吨仅超G4门槛125吨；SUP-EU3交期95天接近G3上限100天',
         '边界值按「取等号归入较高档/通过」口径判定',
         '报告中逐项标注边界依据，供复核'),
        ('选定结论',
         f"主推SUP-EU3海氏乳业（总分{scored_totals['SUP-EU3']:.2f}，TCO-ANN最低{fmt_money(eu['tco_ann'])}）；备选SUP-NZ1恒新乳业（总分{scored_totals['SUP-NZ1']:.2f}）；观察SUP-AU2澳晟乳品（总分{scored_totals['SUP-AU2']:.2f}）；SUP-US4落选",
         '评分排序与门槛判定一致',
         '详见评分与排序表'),
    ]
    r = 4
    for row in cases:
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    autowidth(ws, [20, 76, 48, 48])
    wrap_all(ws, min_row=3)
    ws.freeze_panes = ws.cell(row=4, column=1)
    save_wb(wb, os.path.join(DEL, '进口奶粉原料供应商比价与选定报告.xlsx'))


def write_stats():
    eligible = [s for s in SUPPLIERS if s['eligible']]
    sups_out = OrderedDict()
    for s in SUPPLIERS:
        sups_out[s['code']] = {
            'name': s['name'], 'country': s['country'], 'terms': s['terms'], 'ccy': s['ccy'],
            'price': s['price'], 'fx': FX[s['ccy']],
            'goods_cny': s['goods_cny'], 'freight_cny': s['freight_cny'], 'ins_cny': s['ins_cny'],
            'cif_cny': s['cif_cny'], 'duty_cny': s['duty_cny'], 'vat_cny': s['vat_cny'],
            'port_cny': s['port_cny'], 'ddp_total_eur': s.get('ddp_total_eur'),
            'ddp_total_cny': s.get('ddp_total_cny'),
            'fin_cny': s['fin_cny'], 'one_time_cny': s['one_time_cny'], 'base': s['base'],
            'tco_po1': s['tco_po1'], 'tco_ann': s['tco_ann'], 'fx_exposure': s['fx_exposure'],
            'moq': s['moq'], 'lead': s['lead'], 'fin_rate': s['fin_rate'],
            'valid': s['valid'], 'valid_days': valid_days(s), 'capacity': s['capacity'],
            'punctuality': s['punctuality'], 'yield_rate': s['yield_rate'],
            'gates': dict(s['g']), 'eligible': s['eligible'],
            'first_fail': s['first_fail'], 'fail_reasons': s['fail_reasons'],
        }
    scored_out = OrderedDict()
    for s in SCORED:
        scored_out[s['code']] = {
            'name': s['name'], 'scores': dict(s['sc']), 'total': s['total'],
            'rank': {x['code']: i + 1 for i, x in enumerate(SCORED)}[s['code']],
        }
    sens = eval_sensitivity()
    tco_min = min(s['tco_ann'] for s in eligible)
    margins = {}
    for s in eligible:
        margins[s['code']] = round((TARGET_TCO - s['tco_ann']) / s['fx_exposure'] * 100, 2)
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby 自有品牌奶粉脱脂乳粉2026年框4家境外供应商进口比价；FOB/CIF/DDP三术语统一到岸总成本+USD/EUR双币种+汇率敏感性矩阵',
        'meta': {
            'meta_hit': True,
            'ability_options_source': '参考包7705056716091002666 ability文本5个条目，去除旧后缀[4/6]后pick全选合成[5/5]',
            'ability_pick': [0, 1, 2, 3, 4],
        },
        'input_counts': {
            'suppliers': len(SUPPLIERS),
            'eligible_suppliers': len(eligible),
            'eliminated': [s['code'] for s in SUPPLIERS if not s['eligible']],
            'scored': len(SCORED),
        },
        'demand': {
            'material': '婴幼儿配方奶粉用脱脂乳粉（食品级，吨装）',
            'annual_qty': ANNUAL_QTY, 'monthly_avg': MONTHLY_AVG,
            'batches': BATCHES, 'first_qty': FIRST_QTY,
            'target_tco': TARGET_TCO, 'duty': DUTY, 'vat': VAT,
            'ins_rate': INS_RATE, 'clearance': CLEARANCE, 'domestic': DOMESTIC,
            'fx': dict(FX),
        },
        'suppliers': sups_out,
        'scores': scored_out,
        'sensitivity': {k: dict(v) for k, v in sens.items()},
        'target_margin': {
            'target': TARGET_TCO,
            'margin_cny': {s['code']: round(TARGET_TCO - s['tco_ann'], 2) for s in SUPPLIERS},
            'breakeven_depreciation_pct': margins,
        },
        'equations': {
            'fx': 'USD/CNY=7.10、EUR/CNY=7.80（2025-10均值）',
            'fob_chain': 'NZ：2720×7.10=19312→+运费653.20+保险59.90=CIF等效20025.10→关税2002.51+VAT2863.59=到港24891.20',
            'cif_chain': 'AU：2860×7.10=20306→关税2030.60+VAT2903.76=到港25240.36',
            'ddp_chain': 'EU：EUR分项合计3176.66×7.80=24777.95（关税VAT内含）',
            'finance': '金融费=应付发票CNY×费率：NZ 19312×0.08%=15.45/AU 20306×0.25%=50.77/EU 24777.95×0.03%=7.43/US 18318×0.08%=14.65',
            'tco_ann': 'TCO-ANN=到港完税+金融费+460+一次性费用÷1000：EU 25251.62/NZ 25387.95/AU 25751.13/US 24303.68',
            'tco_po1': 'TCO-PO1=到港完税+金融费+460+一次性费用÷400：EU 25260.98/NZ 25419.90/AU 25751.13/US 24330.31',
            'score': '总分=0.30S1+0.15S2+0.15S3+0.25S4+0.15S5：EU 85.75/NZ 83.50/AU 78.75',
        },
        'boundary_cases': [
            '最低价落选判例：SUP-US4 FOB USD2580最低、TCO-ANN 24303.68三家最低，但G5注册证书2026-01-31<2026-03-31未覆盖首批到货窗口→落选',
            '汇率反转判例：基准EU<NZ<AU；仅USD升值5%→NZ≈24141.55反超EU 25251.62成最低；同步贬值5%→三家全部>25800目标线',
            '目标线穿越判例：AU TCO-ANN 25751.13距目标线仅48.87，贬值约0.19%即越线；NZ需1.65%、EU需2.21%',
            'MOQ判例：EU MOQ=300吨仅覆盖首批400吨，后续3批各200吨<MOQ须合并600吨→S2降档55',
            '边界判例：AU有效期2026-03-31恰=G1门槛日通过；NZ有效期180天恰=≥180档S5=100；US产能130吨仅超G4门槛125吨；EU交期95天接近G3上限100天',
        ],
        'decision': {
            'main': 'SUP-EU3海氏乳业（总分85.75，TCO-ANN最低25251.62，DDP分项透明+OA账期+有效期最长）',
            'backup': 'SUP-NZ1恒新乳业（总分83.50，FOB价低但运保自理+交期78天）',
            'watch': 'SUP-AU2澳晟乳品（总分78.75，LC金融费高+距目标线仅48.87元）',
            'eliminated': 'SUP-US4加州乳品（G5资质证书有效期未覆盖首批到货窗口）',
        },
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


def validate():
    assert len(SUPPLIERS) == 4
    assert sum(1 for s in SUPPLIERS if s['eligible']) == 3
    assert sum(BATCHES) == ANNUAL_QTY == 1000
    nz = next(s for s in SUPPLIERS if s['code'] == 'SUP-NZ1')
    au = next(s for s in SUPPLIERS if s['code'] == 'SUP-AU2')
    eu = next(s for s in SUPPLIERS if s['code'] == 'SUP-EU3')
    us = next(s for s in SUPPLIERS if s['code'] == 'SUP-US4')
    # FOB链断言
    assert abs(nz['goods_cny'] - 19312.00) < 0.01
    assert abs(nz['freight_cny'] - 653.20) < 0.01
    assert abs(nz['ins_cny'] - 59.90) < 0.01
    assert abs(nz['cif_cny'] - 20025.10) < 0.01
    assert abs(nz['port_cny'] - 24891.20) < 0.01
    # CIF链断言
    assert abs(au['cif_cny'] - 20306.00) < 0.01
    assert abs(au['port_cny'] - 25240.36) < 0.01
    # DDP断言：EUR分项合计=报价单价
    assert abs(eu['ddp_total_eur'] - 3176.66) < 0.005
    assert abs(eu['port_cny'] - eu['ddp_total_cny']) < 0.01
    # US FOB链断言
    assert abs(us['goods_cny'] - 18318.00) < 0.01
    assert abs(us['port_cny'] - 23811.28) < 0.01
    # 金融费断言
    assert abs(nz['fin_cny'] - 15.45) < 0.01
    assert abs(au['fin_cny'] - 50.77) < 0.01 or abs(au['fin_cny'] - 50.76) < 0.01
    assert abs(eu['fin_cny'] - 7.43) < 0.01
    # TCO断言
    assert abs(eu['tco_ann'] - 25251.62) < 0.02, eu['tco_ann']
    assert abs(nz['tco_ann'] - 25387.95) < 0.02, nz['tco_ann']
    assert abs(au['tco_ann'] - 25751.13) < 0.02, au['tco_ann']
    assert abs(us['tco_ann'] - 24303.68) < 0.02, us['tco_ann']
    assert abs(eu['tco_po1'] - 25260.98) < 0.02
    assert abs(nz['tco_po1'] - 25419.90) < 0.02
    assert abs(us['tco_po1'] - 24330.31) < 0.02 or abs(us['tco_po1'] - 24330.30) < 0.02
    # 门槛断言：US唯一落选且首个未过=G5
    assert not us['eligible'] and us['first_fail'] == 'G5'
    assert all(s['eligible'] for s in (nz, au, eu))
    assert us['g']['G1'] and us['g']['G6']            # US G1/G6通过仅G5未过
    # G6目标线：全部TCO-ANN≤25800
    assert all(s['tco_ann'] <= TARGET_TCO for s in SUPPLIERS)
    assert au['tco_ann'] > nz['tco_ann'] > eu['tco_ann']
    # 评分断言
    assert len(SCORED) == 3
    assert abs(eu['total'] - 85.75) < 0.01, eu['total']
    assert abs(nz['total'] - 83.50) < 0.01, nz['total']
    assert abs(au['total'] - 78.75) < 0.01, au['total']
    assert SCORED[0]['code'] == 'SUP-EU3'
    # 敏感性断言：贬值5%全线超标；仅USD升值5% NZ反超EU
    sens = eval_sensitivity()
    dep = sens['人民币贬值5%（USD/EUR同步）']
    assert all(v > TARGET_TCO for v in dep.values())
    usd_up = sens['仅美元升值5%']
    assert usd_up['SUP-NZ1'] < usd_up['SUP-EU3'], usd_up
    assert usd_up['SUP-AU2'] < usd_up['SUP-EU3']
    # 边界断言：AU有效期恰=G1门槛；NZ有效期180天恰=100档
    assert au['g']['G1'] and au['valid'] == G1_VALID_MIN
    assert valid_days(nz) == 180 and nz['sc']['S5'] == 100
    assert us['capacity'] >= CAP_GATE and eu['lead'] <= LEAD_MAX
    print('validate OK: 4家报价→3家入围；TCO-ANN EU25251.62<NZ25387.95<AU25751.13；US落选(G5)24303.68最低；评分EU85.75>NZ83.50>AU78.75')


def main():
    global SCORED
    eval_suppliers()
    eval_gates()
    SCORED = eval_scores()
    validate()
    build_attachment1()
    build_attachment2()
    build_attachment3()
    build_attachment4()
    build_attachment5()
    build_deliverable()
    write_stats()


if __name__ == '__main__':
    main()
