#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
棉朵BloomBaby 消耗品品类市场规模分析任务数据生成器
任务：7705056823787556648 品类战略规划工作流 > 分析品类市场规模
生成：
  attachments/附件01_市场基础数据.xlsx
  attachments/附件02_我方品类经营与渠道数据.xlsx
  attachments/附件03_市场规模测算规则.xlsx
  attachments/附件04_竞争格局与份额参照.xlsx
  deliverables/消耗品品类市场规模分析报告.xlsx
  tmp/derived.json
口径：可及市场=棉朵现有及计划渠道（Amazon US/DE/UK、Shopify、TikTok Shop US/UK、
MercadoLibre MX）覆盖区域内线上可触达的母婴品类市场。区域=US/EU(DE+UK)/MX。
与任务7705056309922500362共享：消耗品可及市场大盘≈5288(USD M)、CR5=58%、
我方消耗品GMV=9.60(USD M)、SKU拆分NB-DB01 3.90/NB-DB02 3.20/NB-Pull 1.50/FW-80 1.00。
"""
import json
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill

ROOT = Path('/Users/pray/project/xpert/answers/7705056823787556648')

# ============ 附件01 数据：分区域×分子类 ============
# (子类, 区域): (线上购买家庭数百万户, 人均年支出USD, 子类CAGR%)
MKT = {
    '纸尿裤': {
        'US': (4.6, 505.0, 6.8), 'EU': (3.4, 415.0, 6.8), 'MX': (1.7, 165.0, 6.8),
    },
    '湿巾': {
        'US': (8.2, 96.0, 9.5), 'EU': (6.1, 78.0, 9.5), 'MX': (2.9, 38.0, 9.5),
    },
}
REGION_REACH = {'US': 0.80, 'EU': 0.75, 'MX': 0.70}   # 渠道可及率
PRICE_BAND_COVER = 0.84                              # 价格带覆盖率（全市场口径）
COMP_TIER = 'B'                                       # 我方竞争力评级
TIER_SHARE = {'S': 0.030, 'A': 0.020, 'B': 0.012, 'C': 0.006}  # 可达份额分档
CAGR_CAT = 7.5                                        # 品类加权CAGR（与任务A一致）

# ============ 我方数据（与任务A/D共享口径） ============
OURS = {
    'gmv': 9.60,            # 消耗品2025年GMV(USD M)
    'asp': 10.5,            # 品类GMV加权ASP
    'skus': [
        ('NB-DB01', '纸尿裤日用NB', 3.90, 9.9),
        ('NB-DB02', '纸尿裤夜用NB+', 3.20, 11.9),
        ('NB-Pull', '拉拉裤NB', 1.50, 12.9),
        ('FW-80', '婴儿湿巾80抽', 1.00, 4.9),
    ],
    'channels': [           # 2025分渠道GMV(USD M)，合计=9.60
        ('Amazon US', 2.880), ('Amazon DE', 1.728), ('Amazon UK', 0.864),
        ('Shopify独立站', 0.960), ('TikTok Shop US', 1.440), ('MercadoLibre MX', 1.152),
        ('其他(天猫/京东/线下)', 0.576),
    ],
    'tier': 'B',
    'bsr_med': 182,         # BSR中位排名
    'reviews': 4860,        # 评论基数
}

# ============ 计算 ============
# TAM: 分子类×分区域
tam_detail = {}
for sub, regs in MKT.items():
    for reg, (hh, spend, cagr) in regs.items():
        tam_detail[(sub, reg)] = hh * spend  # 百万户×USD=M USD
TAM = sum(tam_detail.values())
sub_tam = {s: sum(v for (ss, r), v in tam_detail.items() if ss == s) for s in MKT}
reg_tam = {r: sum(v for (s, rr), v in tam_detail.items() if rr == r) for r in REGION_REACH}

# SAM: Σ区域[TAM_r×reach_r]×价格带覆盖率
sam_by_reg = {r: reg_tam[r] * REGION_REACH[r] for r in REGION_REACH}
SAM_reach = sum(sam_by_reg.values())
SAM = SAM_reach * PRICE_BAND_COVER

# SOM: SAM×可达份额(B=1.2%)
SOM = SAM * TIER_SHARE[COMP_TIER]

# 我方份额
share_tam = OURS['gmv'] / TAM * 100
share_sam = OURS['gmv'] / SAM * 100
share_som_target = OURS['gmv'] / SOM * 100
gap = SOM - OURS['gmv']

# 2026E预测（CAGR=7.5%）
TAM_26 = TAM * (1 + CAGR_CAT / 100)
SAM_26 = SAM * (1 + CAGR_CAT / 100)
SOM_26 = SOM * (1 + CAGR_CAT / 100)

# 加权CAGR验证（sub_tam为USD M，cagr为%，结果即百分数）
blend_cagr = sum(sub_tam[s] * MKT[s]['US'][2] for s in MKT) / TAM

print(f"TAM={TAM:.1f} 纸尿裤={sub_tam['纸尿裤']:.1f} 湿巾={sub_tam['湿巾']:.1f}")
print(f"reg_tam={ {k: round(v,1) for k,v in reg_tam.items()} }")
print(f"SAM_reach={SAM_reach:.2f} SAM={SAM:.2f} SOM={SOM:.2f}")
print(f"shares: TAM={share_tam:.3f}% SAM={share_sam:.3f}% SOMtarget={share_som_target:.1f}% gap={gap:.2f}")
print(f"2026E: TAM={TAM_26:.1f} SAM={SAM_26:.1f} SOM={SOM_26:.2f} blendCAGR={blend_cagr:.3f}")
print(f"channel sum={sum(v for _,v in OURS['channels']):.3f}")

# ============ 附件01 市场基础数据 ============
wb1 = openpyxl.Workbook()
ws = wb1.active
ws.title = '区域市场基础'
ws.append(['棉朵BloomBaby · 消耗品品类市场基础数据（2025年度，基准日2025-11-01）'])
ws.append(['口径：可及市场=棉朵现有及计划渠道覆盖区域（US/EU=DE+UK/MX）内线上可触达的母婴消耗品市场；家庭数为线上购买该品类的0-3岁婴幼儿家庭数（百万户）；人均年支出为该家庭年均品类消费（USD）；区域市场规模=家庭数×人均支出（USD M）'])
ws.append([])
ws.append(['子类', '区域', '线上购买家庭数(百万户)', '人均年支出(USD)', '区域市场规模(USD M)', '子类CAGR%', '渠道可及率%', '备注'])
for sub in MKT:
    for reg in ['US', 'EU', 'MX']:
        hh, spend, cagr = MKT[sub][reg]
        ws.append([sub, reg, hh, spend, round(hh * spend, 1), cagr,
                   round(REGION_REACH[reg] * 100), ''])
ws.append([])
ws.append(['合计', '', '', '', round(TAM, 1), round(blend_cagr, 2), '', 'TAM=Σ区域市场规模；加权CAGR=Σ(子类规模×子类CAGR)/TAM'])
for row in ws.iter_rows(min_row=4, max_row=4):
    for c in row:
        c.font = Font(bold=True)
        c.fill = PatternFill('solid', fgColor='DDEBF7')
for w, col in zip([10, 8, 22, 18, 20, 12, 14, 30], 'ABCDEFGH'):
    ws.column_dimensions[col].width = w

ws2 = wb1.create_sheet('口径与参数')
ws2.append(['参数', '数值', '说明'])
ws2.append(['品类范围', '消耗品=纸尿裤+婴儿湿巾', '对应SKU主数据一级类目'])
ws2.append(['价格带覆盖率', '84%', '市场调研：我方主力价格带覆盖全市场销量的84%（纸尿裤日用/夜用/拉拉裤主流规格+湿巾80抽规格）'])
ws2.append(['渠道可及率-US', '80%', '我方6渠道在US线上母婴零售的可触达份额估计'])
ws2.append(['渠道可及率-EU', '75%', 'Amazon DE/UK+Shopify在欧洲线上母婴零售的可触达份额估计'])
ws2.append(['渠道可及率-MX', '70%', 'MercadoLibre MX在墨西哥线上母婴零售的可触达份额估计'])
ws2.append(['竞争力评级', 'B', '判定依据见附件04；可达份额分档见附件03 MS-03'])
ws2.append(['2026E增速假设', '7.5%/年', '品类加权CAGR，2026E=2025×1.075'])
for row in ws2.iter_rows(min_row=2):
    for c in row:
        c.alignment = Alignment(vertical='center', wrap_text=True)
for w, col in zip([24, 14, 90], 'ABC'):
    ws2.column_dimensions[col].width = w
wb1.save(ROOT / 'attachments/附件01_市场基础数据.xlsx')

# ============ 附件02 我方品类经营与渠道数据 ============
wb2 = openpyxl.Workbook()
ws = wb2.active
ws.title = 'SKU与GMV'
ws.append(['棉朵BloomBaby · 消耗品品类SKU与GMV（2025年度，快照日2025-10-31）'])
ws.append(['口径：GMV为全年口径预估；ASP为SKU建议零售价(GMV加权)'])
ws.append(['SKU编码', '商品名称', '子类', '2025年GMV(USD M)', 'SKU零售价(USD)', '隐含年销量(件,约)'])
for code, name, gmv, price in OURS['skus']:
    ws.append([code, name, '纸尿裤' if code != 'FW-80' else '湿巾', gmv, price,
               round(gmv * 1e6 / price)])
ws.append(['合计', '', '', round(OURS['gmv'], 2), '', ''])
for row in ws.iter_rows(min_row=4, max_row=4):
    for c in row:
        c.font = Font(bold=True)
        c.fill = PatternFill('solid', fgColor='DDEBF7')
for w, col in zip([12, 20, 10, 18, 16, 22], 'ABCDEF'):
    ws.column_dimensions[col].width = w

ws = wb2.create_sheet('分渠道GMV')
ws.append(['渠道', '2025年GMV(USD M)', '占比%', '备注'])
for ch, g in OURS['channels']:
    ws.append([ch, g, round(g / OURS['gmv'] * 100, 1), ''])
ws.append(['合计', round(OURS['gmv'], 2), 100.0, ''])
for row in ws.iter_rows(min_row=3, max_row=3):
    for c in row:
        c.font = Font(bold=True)
        c.fill = PatternFill('solid', fgColor='DDEBF7')
for w, col in zip([26, 18, 10, 30], 'ABCD'):
    ws.column_dimensions[col].width = w

ws = wb2.create_sheet('竞争力评级')
ws.append(['指标', '我方数值', '说明'])
ws.append(['品类竞争力评级', 'B', 'S/A/B/C四档，判定依据见附件04'])
ws.append(['BSR中位排名', OURS['bsr_med'], '消耗品主关键词BSR中位数（越小越强）'])
ws.append(['评论基数', OURS['reviews'], '全渠道评论总数'])
ws.append(['品类ASP(USD)', OURS['asp'], 'GMV加权均价'])
ws.append(['市场中位价(USD)', 10.5, '与附件01口径一致'])
ws.append(['价格带位置', '主力规格落在市场主流价格带内', '纸尿裤日用/夜用/拉拉裤+湿巾80抽均为市场主流规格'])
for row in ws.iter_rows(min_row=2):
    for c in row:
        c.alignment = Alignment(vertical='center', wrap_text=True)
for w, col in zip([22, 30, 80], 'ABC'):
    ws.column_dimensions[col].width = w
wb2.save(ROOT / 'attachments/附件02_我方品类经营与渠道数据.xlsx')

# ============ 附件03 市场规模测算规则 ============
wb3 = openpyxl.Workbook()
ws = wb3.active
ws.title = '测算规则'
ws.append(['棉朵BloomBaby · 市场规模测算规则（2025-10-20版，商品中心批准）'])
ws.append(['规则编号', '规则名称', '规则内容'])
rules = [
    ('MS-01', 'TAM定义', 'TAM=Σ区域Σ子类(线上购买家庭数×人均年支出)，单位USD M；家庭数与支出取自附件01"区域市场基础"表；TAM衡量可及市场全量需求'),
    ('MS-02', 'SAM定义', 'SAM=Σ区域[区域TAM×渠道可及率]×价格带覆盖率；区域TAM=该区域全部子类市场规模之和；渠道可及率取自附件01"口径与参数"表；价格带覆盖率=84%'),
    ('MS-03', 'SOM定义', 'SOM=SAM×可达份额；可达份额按竞争力评级分档：S=3.0%、A=2.0%、B=1.2%、C=0.6%；竞争力评级判定见附件04，评级取B档'),
    ('MS-04', '竞争力评级判定', '综合BSR中位排名、评论基数、价格带位置三项：三项均居中游→B；两项以上领先→A；两项以上落后或合规/资质缺失→C；判定过程须在报告中说明'),
    ('MS-05', '2026E预测', '2026E市场规模=2025年规模×(1+品类加权CAGR)；品类加权CAGR=Σ(子类TAM×子类CAGR)/TAM=7.5%；预测层级与2025年TAM/SAM/SOM同口径'),
    ('MS-06', '份额口径', '我方份额=我方品类GMV÷对应层级市场规模；须分别给出÷TAM、÷SAM、÷SOM三个口径；SOM对应份额=我方GMV÷SOM，代表"达成可达份额目标的完成度"'),
    ('MS-07', '交付要求', '输出《消耗品品类市场规模分析报告》：含测算口径、TAM/SAM/SOM三层结果与计算过程、我方份额与差距分析、2026E预测、分渠道格局分析'),
    ('MS-08', '数据口径', '金额单位USD M（百万美元）；家庭数单位百万户；所有测算数字可由附件01/02/04字段独立复算；子类CAGR用于加权，不直接进入TAM计算'),
]
for r in rules:
    ws.append(list(r))
for row in ws.iter_rows(min_row=3):
    for c in row:
        c.alignment = Alignment(vertical='center', wrap_text=True)
for w, col in zip([10, 20, 130], 'ABC'):
    ws.column_dimensions[col].width = w
wb3.save(ROOT / 'attachments/附件03_市场规模测算规则.xlsx')

# ============ 附件04 竞争格局与份额参照 ============
wb4 = openpyxl.Workbook()
ws = wb4.active
ws.title = '竞争格局'
ws.append(['棉朵BloomBaby · 消耗品品类竞争格局（2025年可及市场口径）'])
ws.append(['口径：份额为可及市场TAM口径；CR5为前5名品牌合计份额'])
ws.append(['竞争者', '类型', '可及市场份额%', '核心打法', '备注'])
comp_rows = [
    ('国际头部品牌A', '国际品牌', 14.0, '全渠道+会员体系+高端线', '纸尿裤+湿巾双品类头部'),
    ('国际头部品牌B', '国际品牌', 12.0, '亚马逊优先+Subscribe&Save', '湿巾份额领先'),
    ('国际头部品牌C', '国际品牌', 11.0, '大卖场+药店渠道+价格带全覆盖', '欧洲强势'),
    ('中国出海品牌D', '中国品牌', 10.0, 'TikTok达人+独立站', '与我方模式相近'),
    ('区域白牌集群', '白牌', 11.0, '低价走量+平台自然流量', '长尾合计'),
    ('棉朵BloomBaby', '中国品牌', 0.18, '全渠道矩阵+供应链成本优势', '我方'),
    ('其他长尾卖家', '长尾', 41.82, '分散小卖家', '合计校验=100%'),
]
for r in comp_rows:
    ws.append(list(r))
ws.append([])
ws.append(['CR5合计', '', 58.0, '头部5名合计份额', '与品类市场全景CR5一致'])
ws.append(['我方份额(TAM口径)', '', 0.18, '9.60÷5287.7', '与附件02 GMV一致'])
for row in ws.iter_rows(min_row=3, max_row=3):
    for c in row:
        c.font = Font(bold=True)
        c.fill = PatternFill('solid', fgColor='DDEBF7')
for w, col in zip([20, 10, 16, 40, 30], 'ABCDE'):
    ws.column_dimensions[col].width = w

ws2 = wb4.create_sheet('竞争力评级判定')
ws2.append(['判定维度', '我方表现', '中游基准', '评级依据'])
ws2.append(['BSR中位排名', 182, '100~300为中游', '处于中游区间'])
ws2.append(['评论基数', 4860, '3000~8000为中游', '处于中游区间'])
ws2.append(['价格带位置', '主力规格在市场主流价格带内', '带内为中游', '处于中游区间'])
ws2.append(['综合评级', 'B', 'S/A/B/C', '三项均居中游→B档，可达份额1.2%'])
for row in ws2.iter_rows(min_row=2):
    for c in row:
        c.alignment = Alignment(vertical='center', wrap_text=True)
for w, col in zip([18, 40, 22, 40], 'ABCD'):
    ws2.column_dimensions[col].width = w
wb4.save(ROOT / 'attachments/附件04_竞争格局与份额参照.xlsx')

# ============ 交付物 ============
wbk = openpyxl.Workbook()
w = wbk.active
w.title = '测算口径'
w.append(['消耗品品类市场规模分析报告（基准日 2025-11-01）'])
w.append([])
w.append(['项目', '内容'])
w.append(['数据来源', '附件01市场基础数据、附件02我方经营与渠道数据、附件03规则MS-01~08、附件04竞争格局'])
w.append(['市场口径', '可及市场=US/EU/MX线上可触达母婴消耗品市场；金额USD M'])
w.append(['TAM', 'Σ(线上购买家庭数×人均年支出)，分区域分子类'])
w.append(['SAM', 'Σ区域[TAM_r×渠道可及率_r]×价格带覆盖率84%'])
w.append(['SOM', 'SAM×可达份额；竞争力B档→1.2%'])
w.append(['2026E', '各层级×1.075（品类加权CAGR 7.5%）'])

w = wbk.create_sheet('TAM测算')
w.append(['子类', '区域', '家庭数(百万户)', '人均支出(USD)', '市场规模(USD M)'])
for sub in MKT:
    for reg in ['US', 'EU', 'MX']:
        hh, spend, _ = MKT[sub][reg]
        w.append([sub, reg, hh, spend, round(hh * spend, 1)])
w.append([])
w.append(['子类小计', '纸尿裤', '', '', round(sub_tam['纸尿裤'], 1)])
w.append(['子类小计', '湿巾', '', '', round(sub_tam['湿巾'], 1)])
w.append(['区域小计', 'US', '', '', round(reg_tam['US'], 1)])
w.append(['区域小计', 'EU', '', '', round(reg_tam['EU'], 1)])
w.append(['区域小计', 'MX', '', '', round(reg_tam['MX'], 1)])
w.append(['TAM合计', '', '', '', round(TAM, 1)])

w = wbk.create_sheet('SAM与SOM')
w.append(['层级', '计算过程', '数值(USD M)', '说明'])
w.append(['SAM-渠道可及后', 'US 3110.2×80% + EU 1886.8×75% + MX 390.7×70%', round(SAM_reach, 1),
          'Σ区域[TAM_r×渠道可及率]'])
w.append(['SAM-价格带覆盖后', f'{SAM_reach:.1f}×84%', round(SAM, 1), 'SAM=渠道可及后×价格带覆盖率'])
w.append(['SOM-可达份额', f'{SAM:.1f}×1.2%(B档)', round(SOM, 1), 'SOM=SAM×可达份额'])
w.append([])
w.append(['2026E预测', '', '', ''])
w.append(['TAM 2026E', '5287.7×1.075', round(TAM_26, 1), ''])
w.append(['SAM 2026E', '3508.5×1.075', round(SAM_26, 1), ''])
w.append(['SOM 2026E', '70.2×1.075', round(SOM_26, 1), ''])

w = wbk.create_sheet('份额与差距')
w.append(['口径', '我方GMV(USD M)', '市场规模(USD M)', '我方份额', '说明'])
w.append(['÷TAM', 9.60, round(TAM, 1), f'{share_tam:.2f}%', '全口径可及市场'])
w.append(['÷SAM', 9.60, round(SAM, 1), f'{share_sam:.2f}%', '可服务市场'])
w.append(['÷SOM', 9.60, round(SOM, 1), f'{share_som_target:.1f}%', '可达份额目标70.2M的完成度'])
w.append(['SOM差距', '', '', f'{gap:.1f}', 'SOM−我方GMV=份额爬坡空间'])

w = wbk.create_sheet('渠道格局')
w.append(['渠道', '2025年GMV(USD M)', '占比%', '2026E方向'])
ch_dir = {'Amazon US': '基本盘,增速稳健', 'Amazon DE': '欧洲放量,BSR待提升', 'Amazon UK': '小盘稳定',
          'Shopify独立站': '高毛利,私域沉淀', 'TikTok Shop US': '增速最快,达人驱动',
          'MercadoLibre MX': '西语市场蓝海', '其他(天猫/京东/线下)': '国内跨境+体验店'}
for ch, g in OURS['channels']:
    w.append([ch, g, round(g / OURS['gmv'] * 100, 1), ch_dir.get(ch, '')])
w.append(['合计', round(OURS['gmv'], 2), 100.0, ''])

for wsx in wbk.worksheets:
    for row in wsx.iter_rows():
        for c in row:
            c.alignment = Alignment(vertical='center', wrap_text=(wsx.title != 'TAM测算'))
wbk.save(ROOT / 'deliverables/消耗品品类市场规模分析报告.xlsx')

# ============ derived.json ============
out = {
    'TAM': round(TAM, 1), 'sub_tam': {k: round(v, 1) for k, v in sub_tam.items()},
    'reg_tam': {k: round(v, 1) for k, v in reg_tam.items()},
    'tam_detail': {f'{s}|{r}': round(v, 1) for (s, r), v in tam_detail.items()},
    'SAM_reach': round(SAM_reach, 1), 'SAM': round(SAM, 1), 'SOM': round(SOM, 1),
    'share_tam': round(share_tam, 3), 'share_sam': round(share_sam, 3),
    'share_som_target': round(share_som_target, 1), 'gap': round(gap, 1),
    'TAM_26': round(TAM_26, 1), 'SAM_26': round(SAM_26, 1), 'SOM_26': round(SOM_26, 1),
    'blend_cagr': round(blend_cagr, 2),
    'ours_gmv': OURS['gmv'], 'ours_asp': OURS['asp'],
}
json.dump(out, open(ROOT / 'tmp/derived.json', 'w'), ensure_ascii=False, indent=1)
print('DONE')
