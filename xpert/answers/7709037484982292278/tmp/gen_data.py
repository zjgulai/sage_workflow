#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037484982292278 比较供应商报价条件（P1 meta_hit=true）
# 场景：棉朵BloomBaby FW-80湿巾复合包装卷膜2026年框三家国内工厂RFQ比价；
# 统一口径换算（裸价→含税→含运费到岸→账期资金成本年化折算→TCO）+MOQ匹配+综合评分。
# 全部派生数字由本脚本重算：TCO/占用净天数D/门槛/评分/边界判例。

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

TID = '7709037484982292278'
BASE_DATE = date(2025, 11, 1)
VALID_MIN = date(2026, 1, 31)          # G1 报价有效期下限
FIRST_QTY = 12000                      # 首批采购量（卷）
ANNUAL_QTY = 24000                     # 年用量（卷）
BATCHES = [12000, 4000, 4000, 4000]    # 采购计划批次（卷）
MONTHLY_AVG = 2000                     # 月均需求（卷）
CAP_GATE = 3000                        # G4 产能门槛=月均×1.5
LEAD_MAX = 40                          # G3 交期上限（天）
MOQ_GATE = 12000                       # G2 MOQ上限=首批量
TARGET_TCO = 5.80                      # 目标成本 TCO-ANN 元/卷
VAT = 0.13                              # 增值税率
FUND_RATE = 0.06                       # 资金年化利率
VOL_M3 = 0.012                         # 单卷体积 m³
WEIGHT_KG = 0.45                       # 单卷净重 kg

# 附件02+03+04 合并的供应商主数据
SUPPLIERS = [
    {'code': 'SUP-A', 'name': '华塑新材料', 'base': '广东东莞',
     'raw': 4.10, 'moq': 12000, 'lead': 38, 'prepay': 0.40, 'credit': 15,
     'valid': '2026-03-31', 'capacity': 12000, 'mold_fee': 6000.0,
     'lane_rate': 62.0, 'punctuality': 91.5, 'yield_rate': 98.6,
     'biz_scope': '覆盖（塑料薄膜及塑料制品制造）',
     'food_cert': '已取得（GB 4806.3-2022，报告编号HB-2026-0317，有效期至2026-08-31）',
     'iso': 'ISO9001（证书号YS-2024-0888，有效期至2027-06）',
     'note': '东莞长途线路交期38天；新规格需开模打样费¥6,000一次性'},
    {'code': 'SUP-B', 'name': '恒力包装材料', 'base': '浙江绍兴',
     'raw': 4.45, 'moq': 4000, 'lead': 15, 'prepay': 0.20, 'credit': 60,
     'valid': '2026-06-30', 'capacity': 9000, 'mold_fee': 0.0,
     'lane_rate': 30.0, 'punctuality': 96.8, 'yield_rate': 99.4,
     'biz_scope': '覆盖（塑料薄膜及塑料制品制造）',
     'food_cert': '已取得（GB 4806.3-2022，报告编号HL-2025-1204，有效期至2027-03-31）',
     'iso': 'ISO9001（证书号YS-2023-0455，有效期至2026-11）',
     'note': '绍兴近场线路交期15天；同类膜材已供货免打样费'},
    {'code': 'SUP-C', 'name': '天成高分子材料', 'base': '江苏苏州',
     'raw': 4.60, 'moq': 2000, 'lead': 18, 'prepay': 0.10, 'credit': 90,
     'valid': '2025-12-31', 'capacity': 2500, 'mold_fee': 4000.0,
     'lane_rate': 33.0, 'punctuality': 89.0, 'yield_rate': 98.2,
     'biz_scope': '覆盖（塑料薄膜及塑料制品制造）',
     'food_cert': '已取得（GB 4806.3-2022，报告编号TC-2025-0902，有效期至2026-05-31）',
     'iso': 'ISO9001（证书号YS-2024-0112，有效期至2027-02）',
     'note': '苏州产能紧张月可承接2,500卷<门槛3,000；报价有效期不足'},
]

LANES = [
    ('广东东莞→杭州仓', 62.0, '长途整车/零担', 'SUP-A华塑新材料'),
    ('浙江绍兴→杭州仓', 30.0, '近场整车/零担', 'SUP-B恒力包装材料'),
    ('江苏苏州→杭州仓', 33.0, '中程整车/零担', 'SUP-C天成高分子材料'),
]

GATES = [
    ('G1', '报价有效期', '报价有效期至日期≥2026-01-31（须覆盖首批下单至到货+锁价窗口）', '≥2026-01-31'),
    ('G2', 'MOQ上限', 'MOQ≤首批采购量12,000卷/批', '≤12,000卷'),
    ('G3', '交期上限', '交期（下单至到货）≤40天', '≤40天'),
    ('G4', '可承接产能', '月可承接产能≥月均需求2,000卷×1.5=3,000卷/月', '≥3,000卷/月'),
    ('G5', '资质合规', '食品接触材料合规证明（GB 4806）+ISO9001证书齐全', '两证齐全'),
    ('G6', '目标成本', '年化TCO（TCO-ANN）≤¥5.80/卷', '≤¥5.80/卷'),
]

SCORES = [
    ('S1', '价格竞争力', '按TCO-ANN与入围者最低值之差分档：差≤¥0.05→100；≤¥0.15→85；≤¥0.30→70；>¥0.30→50', '权重35%'),
    ('S2', 'MOQ与采购计划匹配度', 'MOQ≤4,000可覆盖全部批次（首批12,000+3批4,000）→100；4,000<MOQ≤12,000仅覆盖首批、后续批须合并→60；>12,000→30', '权重20%'),
    ('S3', '付款条件', '按占用净天数D分档：D≤−40→100；−40<D≤−10→85；−10<D≤10→60；D>10→40', '权重15%'),
    ('S4', '交付与质量', '按附件04履约数据：交期达成率≥95%且批次良品率≥99.0%→90；交期达成率≥90%→70；其余→50', '权重20%'),
    ('S5', '资质与报价有效期', 'G5证照齐全为前提；报价有效期天数（自基准日2025-11-01）≥180天→100；≥90天→85；≥30天→70；<30天→50', '权重10%'),
]
S_WEIGHTS = {'S1': 0.35, 'S2': 0.20, 'S3': 0.15, 'S4': 0.20, 'S5': 0.10}


def fmt_date(d):
    return d.isoformat() if isinstance(d, date) else d


def valid_days(s):
    return (date.fromisoformat(s['valid']) - BASE_DATE).days


def eval_suppliers():
    """统一口径换算：含税→运费→到岸→资金成本D→TCO-PO1/ANN。"""
    for s in SUPPLIERS:
        s['tax_price'] = round(s['raw'] * (1 + VAT), 4)          # 含税单价
        s['freight'] = round(VOL_M3 * s['lane_rate'], 4)          # 单位运费 元/卷
        s['landed'] = round(s['tax_price'] + s['freight'], 4)     # 含税到岸价
        # 占用净天数D：预付比到货早付产生正占用；尾款账期比到货晚付产生负占用（资金收益）
        s['D'] = round(s['prepay'] * s['lead'] - (1 - s['prepay']) * s['credit'], 1)
        s['fund_cost'] = round(s['landed'] * FUND_RATE * s['D'] / 365, 4)
        s['tco_base'] = round(s['landed'] + s['fund_cost'], 4)
        s['tco_po1'] = round(s['tco_base'] + s['mold_fee'] / FIRST_QTY, 4)
        s['tco_ann'] = round(s['tco_base'] + s['mold_fee'] / ANNUAL_QTY, 4)
    return SUPPLIERS


def eval_gates():
    for s in SUPPLIERS:
        s['g'] = OrderedDict()
        s['g']['G1'] = date.fromisoformat(s['valid']) >= VALID_MIN
        s['g']['G2'] = s['moq'] <= MOQ_GATE
        s['g']['G3'] = s['lead'] <= LEAD_MAX
        s['g']['G4'] = s['capacity'] >= CAP_GATE
        s['g']['G5'] = ('GB 4806' in s['food_cert']) and ('ISO9001' in s['iso'])
        s['g']['G6'] = s['tco_ann'] <= TARGET_TCO
        fails = [k for k, v in s['g'].items() if not v]
        s['eligible'] = len(fails) == 0
        s['first_fail'] = fails[0] if fails else None
        s['fail_reasons'] = '；'.join(
            f"{k}{dict((g[0], g[1]) for g in GATES)[k]}未过" for k in fails)
    return SUPPLIERS


def s1_score(tco, tco_min):
    diff = tco - tco_min
    if diff <= 0.05 + 1e-9:
        return 100
    if diff <= 0.15 + 1e-9:
        return 85
    if diff <= 0.30 + 1e-9:
        return 70
    return 50


def s2_score(moq):
    if moq <= 4000:
        return 100
    if moq <= MOQ_GATE:
        return 60
    return 30


def s3_score(d):
    if d <= -40:
        return 100
    if d <= -10:
        return 85
    if d <= 10:
        return 60
    return 40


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
        s['sc']['S2'] = s2_score(s['moq'])
        s['sc']['S3'] = s3_score(s['D'])
        s['sc']['S4'] = s4_score(s['punctuality'], s['yield_rate'])
        s['sc']['S5'] = s5_score(s)
        s['total'] = round(sum(s['sc'][k] * S_WEIGHTS[k] for k in S_WEIGHTS), 2)
    return sorted(eligible, key=lambda x: -x['total'])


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
    ws.title = '询价需求'
    rows = [
        ('项目', '内容'),
        ('采购主体', '棉朵BloomBaby供应链中心（杭州仓收货）'),
        ('物料', 'FW-80婴儿湿巾（80抽）复合包装卷膜：PET12/PE75复合，卷宽620mm，食品接触级'),
        ('年用量', f'{ANNUAL_QTY:,}卷（2026-01~2026-12）'),
        ('月均需求', f'{MONTHLY_AVG:,}卷/月'),
        ('采购计划批次', '首批12,000卷（2026-01到货）+后续3批各4,000卷（2026-03/06/09月到货），合计24,000卷'),
        ('单卷参数', f'净重{WEIGHT_KG}kg/卷；体积{VOL_M3}m³/卷（轻泡货，承运按体积计费）'),
        ('基准日', '2025-11-01'),
        ('询价范围', '三家国内膜材工厂：SUP-A华塑新材料（东莞）、SUP-B恒力包装材料（绍兴）、SUP-C天成高分子材料（苏州）'),
        ('报价口径', 'FOB工厂自提价（未税），增值税率13%（一般纳税人专票）'),
    ]
    write_table(ws, '棉朵BloomBaby · 附件01 询价需求与目标成本',
                ['项目', '内容'], rows, [18, 110])

    ws = wb.create_sheet('目标与硬性要求')
    rows = [
        ('目标成本', f'TCO-ANN≤¥{TARGET_TCO:.2f}/卷（含税+运费+账期资金成本+一次性费用年化分摊口径）'),
        ('G1 报价有效期', '报价有效期至≥2026-01-31，须覆盖首批下单至到货+价格锁定窗口'),
        ('G2 MOQ上限', f'MOQ≤首批采购量{MOQ_GATE:,}卷/批'),
        ('G3 交期上限', f'交期（下单至到货）≤{LEAD_MAX}天'),
        ('G4 可承接产能', f'月可承接产能≥{CAP_GATE:,}卷/月（月均需求{MONTHLY_AVG:,}卷×1.5）'),
        ('G5 资质合规', '食品接触材料合规证明（GB 4806）+ISO9001证书齐全，经营范围覆盖膜材制造'),
        ('G6 目标成本', f'年化TCO（TCO-ANN）≤¥{TARGET_TCO:.2f}/卷'),
        ('费率参数', f'增值税率{VAT*100:.0f}%；资金年化利率{FUND_RATE*100:.1f}%（财务部2025Q4内部资金成本率）'),
        ('评分权重', 'S1价格35%/S2 MOQ匹配20%/S3付款15%/S4交付质量20%/S5资质有效期10%（附件05唯一判定依据）'),
    ]
    write_table(ws, '目标成本与硬性要求（门槛详见附件05）',
                ['项目', '内容'], rows, [18, 110])
    save_wb(wb, os.path.join(ATT, '附件01_询价需求与目标成本.xlsx'))


def build_attachment2():
    wb, ws = new_book()
    ws.title = '报价单'
    ws.cell(row=1, column=1, value='棉朵BloomBaby · 附件02 供应商报价单（三家工厂RFQ报价，FOB自提价未税）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:O1')
    ws.cell(row=2, column=1, value='报价有效期、交期、付款条款均为各厂书面报价原文；裸价为未税单价，税率13%见附件03。').font = openpyxl.styles.Font(size=10)
    ws.merge_cells('A2:O2')
    headers = ['供应商', '工厂基地', '裸价(元/卷·未税)', '税率', 'MOQ(卷/批)', '交期(天)',
               '付款条款', '预付比例', '尾款账期(天)', '报价有效期至', '月可承接产能(卷)',
               '一次性费用', '打样费(元)', '运输条款', '备注']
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
            f"{s['capacity']:,}",
            '新规格开模打样费' if s['mold_fee'] > 0 else '无（同类膜材已供货）',
            s['mold_fee'] if s['mold_fee'] > 0 else '—',
            'FOB工厂自提价，不含运费与装卸', s['note'],
        ]
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    autowidth(ws, [16, 10, 13, 6, 10, 8, 34, 8, 11, 11, 12, 20, 10, 22, 40])
    wrap_all(ws, min_row=4)
    ws.freeze_panes = ws.cell(row=5, column=1)
    save_wb(wb, os.path.join(ATT, '附件02_供应商报价单.xlsx'))


def build_attachment3():
    wb, ws = new_book()
    ws.title = '线路运价'
    ws.cell(row=1, column=1, value='棉朵BloomBaby · 附件03 物流与费率（三家工厂→杭州仓线路运价）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:F1')
    ws.cell(row=2, column=1, value='膜卷属轻泡货，承运方确认按体积（方）计费；单位运费=单卷体积0.012m³×线路运价（元/m³）。').font = openpyxl.styles.Font(size=10)
    ws.merge_cells('A2:F2')
    headers = ['线路', '运价(元/m³)', '运输方式', '对应供应商', '单卷体积(m³)', '单位运费(元/卷)']
    for c, h in enumerate(headers, 1):
        ws.cell(row=4, column=c, value=h)
    style_header(ws, 4, len(headers))
    r = 5
    for lane, rate, mode, sup in LANES:
        vals = [lane, rate, mode, sup, VOL_M3, round(VOL_M3 * rate, 4)]
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    r += 1
    ws.cell(row=r, column=1, value='计费口径备注').font = openpyxl.styles.Font(bold=True)
    r += 1
    notes = [
        '计费规则：单卷净重0.45kg、体积0.012m³；膜卷密度低、体积大，承运方按体积方计费（非实重吨）。',
        '单位运费=0.012m³×线路运价：SUP-A东莞线0.744元/卷、SUP-B绍兴线0.360元/卷、SUP-C苏州线0.396元/卷。',
        '采购批量：首批12,000卷≈144m³（0.45吨×12=5.4吨实重），按整车/零担混合结算，运价已含装卸。',
    ]
    for n in notes:
        ws.cell(row=r, column=1, value=n)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
        r += 1
    autowidth(ws, [20, 12, 14, 22, 14, 14])
    wrap_all(ws, min_row=4)
    ws.freeze_panes = ws.cell(row=5, column=1)

    ws = wb.create_sheet('费率参数')
    rows = [
        ('增值税率', f'{VAT*100:.0f}%（一般纳税人增值税专用发票，裸价×1.13=含税单价）'),
        ('资金年化利率', f'{FUND_RATE*100:.1f}%/年（财务部2025Q4内部资金成本率，用于账期资金成本折算）'),
        ('目标成本', f'TCO-ANN≤¥{TARGET_TCO:.2f}/卷（含税+运费+资金成本+一次性费用年化分摊）'),
        ('一次性费用', '新规格开模打样费等一次性投入：TCO-PO1按首批12,000卷分摊、TCO-ANN按年用量24,000卷分摊'),
        ('占用净天数D口径', 'D=预付比例×交期天数−尾款比例×账期天数；以到货日全款结清为基准，预付比到货早付为正占用，账期尾款比到货晚付为负占用（资金收益）；资金成本/卷=含税到岸价×6.0%×D/365'),
        ('报价有效期要求', '≥2026-01-31，覆盖首批下单至到货+价格锁定窗口'),
        ('数据基准', '2025-11-01；线路运价为2025-10市场询价均值'),
    ]
    write_table(ws, '费率与口径参数（附件05公式的输入参数）',
                ['参数', '数值/口径'], rows, [18, 110])
    save_wb(wb, os.path.join(ATT, '附件03_物流与费率.xlsx'))


def build_attachment4():
    wb, ws = new_book()
    ws.title = '资质证照'
    ws.cell(row=1, column=1, value='棉朵BloomBaby · 附件04 供应商资质与履约摘要（三家工厂，2025-11-01口径）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:H1')
    ws.cell(row=2, column=1, value='证照清单+经营范围覆盖判定+有效期联动；食品接触材料合规按GB 4806.3-2022判定。').font = openpyxl.styles.Font(size=10)
    ws.merge_cells('A2:H2')
    headers = ['供应商', '营业执照经营范围', '经营范围覆盖判定', '食品接触材料合规证明',
               'ISO9001', '检测报告有效期至', '月可承接产能(卷)', '备注']
    for c, h in enumerate(headers, 1):
        ws.cell(row=4, column=c, value=h)
    style_header(ws, 4, len(headers))
    r = 5
    for s in SUPPLIERS:
        food_short = '已取得（GB 4806.3-2022，报告编号' + s['food_cert'].split('报告编号')[-1].split('，')[0] + '）'
        cert_exp = s['food_cert'].split('有效期至')[-1].strip().rstrip('）')
        vals = [f"{s['code']} {s['name']}", '塑料薄膜及塑料制品制造等', s['biz_scope'],
                food_short, 'ISO9001证书齐全', cert_exp,
                f"{s['capacity']:,}", s['note']]
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    autowidth(ws, [16, 24, 24, 44, 14, 14, 13, 44])
    wrap_all(ws, min_row=4)
    ws.freeze_panes = ws.cell(row=5, column=1)

    ws = wb.create_sheet('履约数据')
    ws.cell(row=1, column=1, value='近12个月履约数据（供应商自报+我方验厂核实）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:G1')
    headers = ['供应商', '交期达成率(近12月)', '批次良品率(近12月)', '月可承接产能(卷)',
               '一次性费用', '打样费(元)', '履约备注']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    r = 4
    perf_notes = {
        'SUP-A': '东莞长途38天为报价交期；近12月准时率91.5%、良品率98.6%',
        'SUP-B': '绍兴近场15天交期；近12月准时率96.8%、良品率99.4%，同类膜材稳定供货',
        'SUP-C': '苏州产能紧张，月可承接2,500卷低于门槛3,000；近12月准时率89.0%',
    }
    for s in SUPPLIERS:
        vals = [f"{s['code']} {s['name']}", f"{s['punctuality']}%", f"{s['yield_rate']}%",
                f"{s['capacity']:,}",
                '新规格开模打样费' if s['mold_fee'] > 0 else '无',
                s['mold_fee'] if s['mold_fee'] > 0 else '—',
                perf_notes[s['code']]]
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    autowidth(ws, [16, 18, 18, 15, 20, 10, 60])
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
    autowidth(ws, [10, 16, 70, 20, 10])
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
        ('单位运费', '单卷体积0.012m³×线路运价(元/m³)', '轻泡货按体积计费；东莞62/绍兴30/苏州33元/m³'),
        ('含税到岸价', '含税单价+单位运费', '到岸=税后货款+到厂运费'),
        ('占用净天数D', '预付比例×交期天数−尾款比例×账期天数', '以到货日全款结清为基准；预付早付=正占用，账期晚付=负占用（资金收益）'),
        ('资金成本/卷', '含税到岸价×6.0%×D/365', '财务部内部资金成本率年化；D为负则资金成本为负（收益）'),
        ('TCO-PO1', '含税到岸价+资金成本/卷+一次性费用÷12,000', '首批口径，一次性费用按首批量分摊'),
        ('TCO-ANN', '含税到岸价+资金成本/卷+一次性费用÷24,000', '年化口径，一次性费用按年用量分摊；G6/S1判定口径'),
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
    ws.cell(row=1, column=1, value='加权评分规则（仅对通过G1~G6者评分）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:D1')
    headers = ['评分项', '权重', '分档规则', '数据来源']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    r = 4
    for code, name, rule, wt in SCORES:
        src = {'S1': 'TCO-ANN测算值', 'S2': '附件01批次计划+附件02 MOQ',
               'S3': '附件02付款条款+占用净天数D', 'S4': '附件04交期达成率/良品率',
               'S5': '附件04证照+附件02报价有效期'}[code]
        vals = [f'{code} {name}', wt, rule, src]
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    r += 1
    ws.cell(row=r, column=1, value='总分=0.35×S1+0.20×S2+0.15×S3+0.20×S4+0.10×S5；分档边界值取等号归入较高档。').font = openpyxl.styles.Font(size=10)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    autowidth(ws, [18, 8, 80, 30])
    wrap_all(ws, min_row=3)
    ws.freeze_panes = ws.cell(row=4, column=1)
    save_wb(wb, os.path.join(ATT, '附件05_比价门槛与评分规则.xlsx'))


def build_deliverable():
    wb, ws = new_book()
    ws.title = '门槛判定'
    ws.cell(row=1, column=1, value='棉朵BloomBaby · FW-80湿巾包装卷膜供应商比价 · Sheet1 门槛判定（G1~G6）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:K1')
    headers = ['供应商', '工厂基地', 'G1有效期', 'G2 MOQ', 'G3交期', 'G4产能', 'G5资质', 'G6 TCO-ANN',
               '判定结果', '首个未过门槛', '备注']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    r = 4
    for s in SUPPLIERS:
        g1 = f"{s['valid']}≥2026-01-31" if s['g']['G1'] else f"{s['valid']}<2026-01-31"
        g2 = f"{s['moq']:,}≤12,000" if s['g']['G2'] else f"{s['moq']:,}>12,000"
        g3 = f"{s['lead']}天≤40" if s['g']['G3'] else f"{s['lead']}天>40"
        g4 = f"{s['capacity']:,}≥3,000" if s['g']['G4'] else f"{s['capacity']:,}<3,000"
        g5 = '两证齐全' if s['g']['G5'] else '缺证'
        g6 = f"{s['tco_ann']:.4f}≤5.80" if s['g']['G6'] else f"{s['tco_ann']:.4f}>5.80"
        vals = [f"{s['code']} {s['name']}", s['base'],
                ('通过' if s['g']['G1'] else '未过') + ' ' + g1,
                ('通过' if s['g']['G2'] else '未过') + ' ' + g2,
                ('通过' if s['g']['G3'] else '未过') + ' ' + g3,
                ('通过' if s['g']['G4'] else '未过') + ' ' + g4,
                ('通过' if s['g']['G5'] else '未过') + ' ' + g5,
                ('通过' if s['g']['G6'] else '未过') + ' ' + g6,
                '入围' if s['eligible'] else '落选',
                s['first_fail'] or '—',
                'G2恰为首批量边界；G3接近40天上限' if s['code'] == 'SUP-A' else
                ('G1有效期不足；G4产能不达门槛' if s['code'] == 'SUP-C' else '—')]
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    autowidth(ws, [16, 10, 18, 18, 18, 18, 14, 18, 8, 10, 36])
    wrap_all(ws, min_row=3)
    ws.freeze_panes = ws.cell(row=4, column=1)

    ws = wb.create_sheet('口径换算与TCO测算')
    ws.cell(row=1, column=1, value='棉朵BloomBaby · FW-80湿巾包装卷膜比价 · Sheet2 口径换算与TCO测算').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:O1')
    headers = ['供应商', '裸价(元/卷)', '含税单价', '单位运费', '含税到岸价',
               '占用净天数D(天)', '资金成本/卷', '一次性费用', 'TCO-PO1', 'TCO-ANN',
               'TCO-PO1目标校验', 'TCO-ANN目标校验', 'D构成(预付×交期−尾款×账期)', '备注']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    r = 4
    for s in SUPPLIERS:
        d_expr = f"{s['prepay']*100:.0f}%×{s['lead']}−{(1-s['prepay'])*100:.0f}%×{s['credit']}={s['D']:+.1f}"
        vals = [f"{s['code']} {s['name']}", s['raw'], s['tax_price'], s['freight'], s['landed'],
                f"{s['D']:+.1f}", f"{s['fund_cost']:+.4f}",
                f"{s['mold_fee']:,.0f}" if s['mold_fee'] else '0',
                f"{s['tco_po1']:.4f}", f"{s['tco_ann']:.4f}",
                '超标' if s['tco_po1'] > TARGET_TCO else '达标',
                '超标' if s['tco_ann'] > TARGET_TCO else '达标',
                d_expr,
                '单价最低但TCO非最低（反转判例）' if s['code'] == 'SUP-A' else
                ('账期90天资金占用净收益最大' if s['code'] == 'SUP-C' else '综合最优')]
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    ws.cell(row=r, column=1, value='公式：含税单价=裸价×1.13；单位运费=0.012m³×线路运价；到岸=含税+运费；资金成本=到岸×6.0%×D/365；TCO=到岸+资金成本+一次性费用÷分摊量（PO1÷12,000/ANN÷24,000）')
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=14)
    r += 2
    ws.cell(row=r, column=1, value='目标成本校验：TCO-ANN≤¥5.80/卷；TCO-PO1为首批口径参考线，同受¥5.80约束并在报告中标注超支情形。').font = openpyxl.styles.Font(size=10)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=14)
    autowidth(ws, [16, 11, 10, 10, 11, 14, 12, 12, 10, 10, 13, 13, 40, 34])
    wrap_all(ws, min_row=3)
    ws.freeze_panes = ws.cell(row=4, column=1)

    ws = wb.create_sheet('评分与排序')
    ws.cell(row=1, column=1, value='棉朵BloomBaby · FW-80湿巾包装卷膜比价 · Sheet3 评分与排序（S1~S5，权重35/20/15/20/10）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:J1')
    headers = ['供应商', 'S1价格(35%)', 'S2 MOQ匹配(20%)', 'S3付款(15%)', 'S4交付质量(20%)',
               'S5资质有效期(10%)', '加权总分', '排名', '分档依据', '结论']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    r = 4
    rank_map = {s['code']: i + 1 for i, s in enumerate(SCORED)}
    basis = {
        'SUP-A': 'S1差0.2839→70；S2 MOQ=12,000仅覆盖首批→60；S3 D=+6.2→60；S4准时91.5%/良品98.6%→70；S5有效期150天→85',
        'SUP-B': 'S1差0→100；S2 MOQ=4,000全批次→100；S3 D=−45→100；S4准时96.8%/良品99.4%→90；S5有效期241天→100',
    }
    for s in SCORED:
        vals = [f"{s['code']} {s['name']}",
                f"{s['sc']['S1']}（{s['tco_ann']:.4f}）",
                f"{s['sc']['S2']}（MOQ {s['moq']:,}）",
                f"{s['sc']['S3']}（D={s['D']:+.1f}）",
                f"{s['sc']['S4']}（准时{s['punctuality']}%/良品{s['yield_rate']}%）",
                f"{s['sc']['S5']}（有效期{valid_days(s)}天）",
                f"{s['total']:.2f}", rank_map[s['code']],
                basis[s['code']],
                '主推' if s['code'] == 'SUP-B' else '备选']
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    ws.cell(row=r, column=1, value='总分=0.35×S1+0.20×S2+0.15×S3+0.20×S4+0.10×S5；SUP-C因G1/G4未过门槛不参与评分。')
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=10)
    autowidth(ws, [16, 14, 16, 14, 20, 16, 10, 6, 70, 8])
    wrap_all(ws, min_row=3)
    ws.freeze_panes = ws.cell(row=4, column=1)

    ws = wb.create_sheet('边界判例与选定建议')
    ws.cell(row=1, column=1, value='棉朵BloomBaby · FW-80湿巾包装卷膜比价 · Sheet4 边界判例与选定建议').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:D1')
    headers = ['判例/事项', '事实与数据', '判定含义', '处理建议']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    scored_totals = {s['code']: s['total'] for s in SCORED}
    cases = [
        ('反转判例：单价最低≠TCO最优',
         'SUP-A裸价¥4.10三家最低、含税到岸¥5.3770仍最低；但D=+6.2资金成本为正+打样费¥6,000分摊，TCO-ANN=5.6325>SUP-B=5.3486',
         '裸价/到岸价排序与TCO排序不一致，账期资金成本与一次性费用足以反转结论',
         '选定以TCO-ANN为准；SUP-A作价格锚点但不作主推'),
        ('首批口径超支判例',
         'SUP-A TCO-PO1=5.8825、SUP-C TCO-PO1=5.8545均超¥5.80目标线；年化口径全部达标',
         '一次性费用按首批12,000卷分摊推高首批单位成本',
         '报告中单独标注首批超支；年框签约摊薄后达标'),
        ('MOQ匹配判例',
         'SUP-A MOQ=12,000仅覆盖首批，后续3批各4,000卷无法下单，须合并为第二批12,000卷',
         'MOQ与采购批次不匹配导致库存与资金占用前置',
         '启用SUP-A前须协商降MOQ至≤4,000或调整年框为两批12,000'),
        ('账期资金判例',
         'SUP-B账期60天使D=−45.0（资金收益），SUP-A预付40%+账期15天使D=+6.2（净占用）',
         '长账期供应商实际让利，短账期+高预付反而增加我方资金成本',
         '签约时将账期条款作为商务谈判重点'),
        ('选定结论',
         f"主推SUP-B恒力包装材料（总分{scored_totals['SUP-B']:.2f}）；备选SUP-A华塑新材料（总分{scored_totals['SUP-A']:.2f}）；SUP-C落选",
         '评分排序与门槛判定一致',
         '详见评分与排序表'),
    ]
    r = 4
    for row in cases:
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    autowidth(ws, [22, 70, 50, 50])
    wrap_all(ws, min_row=3)
    ws.freeze_panes = ws.cell(row=4, column=1)
    save_wb(wb, os.path.join(DEL, 'FW-80湿巾包装卷膜供应商比价与选定报告.xlsx'))


def write_stats():
    eligible = [s for s in SUPPLIERS if s['eligible']]
    sups_out = OrderedDict()
    for s in SUPPLIERS:
        sups_out[s['code']] = {
            'name': s['name'], 'base': s['base'], 'raw': s['raw'],
            'tax_price': s['tax_price'], 'freight': s['freight'], 'landed': s['landed'],
            'D': s['D'], 'fund_cost': s['fund_cost'], 'tco_base': s['tco_base'],
            'tco_po1': s['tco_po1'], 'tco_ann': s['tco_ann'],
            'moq': s['moq'], 'lead': s['lead'], 'prepay': s['prepay'], 'credit': s['credit'],
            'valid': s['valid'], 'valid_days': valid_days(s), 'capacity': s['capacity'],
            'mold_fee': s['mold_fee'], 'punctuality': s['punctuality'], 'yield_rate': s['yield_rate'],
            'gates': dict(s['g']), 'eligible': s['eligible'],
            'first_fail': s['first_fail'], 'fail_reasons': s['fail_reasons'],
        }
    scored_out = OrderedDict()
    for s in SCORED:
        scored_out[s['code']] = {
            'name': s['name'], 'scores': dict(s['sc']), 'total': s['total'],
            'rank': {x['code']: i + 1 for i, x in enumerate(SCORED)}[s['code']],
        }
    tco_min = min(s['tco_ann'] for s in eligible)
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby FW-80湿巾复合包装卷膜2026年框三家国内工厂RFQ比价；统一口径换算+账期资金成本+MOQ匹配+综合评分',
        'meta': {
            'meta_hit': True,
            'ability_options_source': '参考包7705056716091002666 ability文本5个条目，去除旧后缀[4/6]后pick全选合成[5/5]',
            'ability_pick': [0, 1, 2, 3, 4],
        },
        'input_counts': {
            'suppliers': len(SUPPLIERS),
            'eligible_suppliers': len(eligible),
            'eliminated': [s['code'] for s in SUPPLIERS if not s['eligible']],
            'scored': len(SCORED), 'lanes': len(LANES),
        },
        'demand': {
            'material': 'FW-80湿巾复合包装卷膜 PET12/PE75 卷宽620mm',
            'annual_qty': ANNUAL_QTY, 'monthly_avg': MONTHLY_AVG,
            'batches': BATCHES, 'first_qty': FIRST_QTY,
            'vol_m3': VOL_M3, 'weight_kg': WEIGHT_KG,
            'target_tco': TARGET_TCO, 'vat': VAT, 'fund_rate': FUND_RATE,
        },
        'suppliers': sups_out,
        'scores': scored_out,
        'equations': {
            'tax': '含税单价=裸价×1.13：A 4.10→4.6330 / B 4.45→5.0285 / C 4.60→5.1980',
            'freight': '单位运费=0.012m³×线路运价：A 0.744 / B 0.360 / C 0.396',
            'landed': '含税到岸价=含税+运费：A 5.3770 / B 5.3885 / C 5.5940',
            'D': 'D=预付×交期−尾款×账期：A +6.2 / B −45.0 / C −79.2',
            'fund': '资金成本=到岸×6.0%×D/365：A +0.0055 / B −0.0399 / C −0.0728',
            'tco_po1': 'TCO-PO1=到岸+资金成本+一次性费用÷12,000：A 5.8825 / B 5.3486 / C 5.8545',
            'tco_ann': 'TCO-ANN=到岸+资金成本+一次性费用÷24,000：A 5.6325 / B 5.3486 / C 5.6879',
            'score': '总分=0.35S1+0.20S2+0.15S3+0.20S4+0.10S5：A 68.00 / B 98.00',
        },
        'boundary_cases': [
            '反转判例：SUP-A裸价4.10最低、含税到岸5.3770最低，但D=+6.2资金成本为正+打样费6000分摊→TCO-ANN 5.6325>SUP-B 5.3486',
            '首批超支判例：SUP-A TCO-PO1=5.8825、SUP-C TCO-PO1=5.8545均超¥5.80目标线；年化口径全部达标',
            'MOQ判例：SUP-A MOQ=12,000仅覆盖首批，后续3批各4,000卷<MOQ无法下单，须合并为第二批12,000',
            '边界判例：SUP-A G2 MOQ=12,000恰=首批量、G3交期38天接近40天上限；均判通过',
            '落选判例：SUP-C G1有效期2025-12-31<2026-01-31（另G4产能2,500<3,000）',
        ],
        'decision': {
            'main': 'SUP-B恒力包装材料（总分98.00，TCO-ANN最低5.3486）',
            'backup': 'SUP-A华塑新材料（总分68.00，价格锚点，启用前须解决MOQ合批/打样费分摊/付款条款）',
            'eliminated': 'SUP-C天成高分子材料（G1有效期不足+G4产能不达门槛）',
        },
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


def validate():
    assert len(SUPPLIERS) == 3
    assert sum(1 for s in SUPPLIERS if s['eligible']) == 2
    assert sum(BATCHES) == ANNUAL_QTY == 24000
    a = next(s for s in SUPPLIERS if s['code'] == 'SUP-A')
    b = next(s for s in SUPPLIERS if s['code'] == 'SUP-B')
    c = next(s for s in SUPPLIERS if s['code'] == 'SUP-C')
    # 换算断言
    assert abs(a['tax_price'] - 4.633) < 1e-6
    assert abs(a['landed'] - 5.377) < 1e-6
    assert abs(b['landed'] - 5.3885) < 1e-6
    assert abs(c['landed'] - 5.594) < 1e-6
    assert abs(a['D'] - 6.2) < 1e-6 and abs(b['D'] - (-45.0)) < 1e-6 and abs(c['D'] - (-79.2)) < 1e-6
    assert abs(a['tco_ann'] - 5.6325) < 1e-6, a['tco_ann']
    assert abs(b['tco_ann'] - 5.3486) < 1e-6, b['tco_ann']
    assert abs(c['tco_ann'] - 5.6879) < 1e-6, c['tco_ann']
    assert abs(a['tco_po1'] - 5.8825) < 1e-6 and abs(c['tco_po1'] - 5.8545) < 1e-6
    # 门槛断言
    assert not c['eligible'] and c['first_fail'] == 'G1'
    assert a['eligible'] and b['eligible']
    assert a['g']['G2'] and a['g']['G3'] and a['g']['G6']
    # 评分断言
    assert len(SCORED) == 2
    assert abs(b['total'] - 98.0) < 0.01, b['total']
    assert abs(a['total'] - 68.0) < 0.01, a['total']
    assert b['total'] > a['total']
    assert SCORED[0]['code'] == 'SUP-B'
    # 反转判例断言：裸价/到岸最低但TCO非最低
    assert a['raw'] < b['raw'] < c['raw']
    assert a['landed'] < b['landed'] < c['landed']
    assert b['tco_ann'] < a['tco_ann'] < c['tco_ann']
    # 首批超支断言
    assert a['tco_po1'] > TARGET_TCO and c['tco_po1'] > TARGET_TCO
    assert all(s['tco_ann'] <= TARGET_TCO for s in SUPPLIERS)
    print('validate OK: 3家报价→2家入围；TCO-ANN B5.3486<A5.6325<C5.6879；评分B98.0>A68.0')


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
