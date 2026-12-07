#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
棉朵BloomBaby 2026品类经营目标设定任务数据生成器
任务：7705057079317548809 品类战略规划工作流 > 设定品类经营目标
生成：
  attachments/附件01_2025品类经营实际与战略分级.xlsx
  attachments/附件02_SKU级2026目标底稿.xlsx
  attachments/附件03_渠道增长系数与市场参考.xlsx
  attachments/附件04_目标设定规则与约束.xlsx
  deliverables/2026品类经营目标设定表.xlsx
  tmp/derived.json
与任务7705056309922500362共享：9个一级类目、2025 GMV、毛利率、战略分级、SKU数。
与任务7705056823787556648共享：消耗品分渠道GMV结构。
"""
import json
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill

ROOT = Path('/Users/pray/project/xpert/answers/7705057079317548809')

# ============ 品类主数据（与任务A共享口径） ============
CATS = {
    '消耗品': dict(skus=4, gmv=9.60, yoy=19.0, margin=0.51, turnover=38, cov=6, supply='A',
                 asp=10.5, mkt=5387.7, cagr=7.5, cr5=58, median=10.5, band=(3.5,18.0),
                 months=12, comp='A', grade='重点投入',
                 mix=[30,18,9,10,15,12,6], q4=0.44),
    '喂养':   dict(skus=5, gmv=4.10, yoy=23.0, margin=0.50, turnover=41, cov=5, supply='A',
                 asp=18.6, mkt=1180.0, cagr=9.5, cr5=36, median=15.0, band=(5.0,48.0),
                 months=12, comp='B', grade='重点投入',
                 mix=[32,16,8,12,14,10,8], q4=0.40),
    '家居':   dict(skus=5, gmv=4.80, yoy=16.0, margin=0.48, turnover=45, cov=5, supply='A-',
                 asp=41.5, mkt=1450.0, cagr=6.5, cr5=44, median=26.0, band=(9.0,70.0),
                 months=12, comp='A', grade='选择性投入',
                 mix=[30,20,10,14,8,10,8], q4=0.38),
    '出行':   dict(skus=5, gmv=6.40, yoy=11.0, margin=0.45, turnover=62, cov=4, supply='B+',
                 asp=178.0, mkt=980.0, cagr=5.5, cr5=52, median=92.0, band=(30.0,350.0),
                 months=11, comp='B', grade='维持观察',
                 mix=[38,22,12,20,0,0,8], q4=0.36),
    '洗护':   dict(skus=2, gmv=2.10, yoy=8.0, margin=0.52, turnover=36, cov=6, supply='A',
                 asp=8.4, mkt=620.0, cagr=4.5, cr5=46, median=8.5, band=(3.5,15.5),
                 months=12, comp='A', grade='选择性投入',
                 mix=[34,18,9,11,13,9,6], q4=0.42),
    '玩具':   dict(skus=3, gmv=2.05, yoy=27.0, margin=0.47, turnover=58, cov=4, supply='B',
                 asp=25.3, mkt=890.0, cagr=11.5, cr5=28, median=20.0, band=(7.0,50.0),
                 months=7, comp='B', grade='选择性投入',
                 mix=[36,10,14,12,18,0,10], q4=0.48),
    '健康':   dict(skus=1, gmv=0.72, yoy=9.0, margin=0.50, turnover=33, cov=3, supply='B',
                 asp=29.9, mkt=260.0, cagr=6.0, cr5=40, median=28.0, band=(10.0,60.0),
                 months=11, comp='C', grade='维持观察',
                 mix=[40,14,8,16,10,0,12], q4=0.35),
    '服饰':   dict(skus=1, gmv=0.95, yoy=31.0, margin=0.47, turnover=49, cov=2, supply='C+',
                 asp=22.9, mkt=310.0, cagr=8.0, cr5=38, median=22.0, band=(8.0,45.0),
                 months=6, comp='B', grade='选择性投入',
                 mix=[44,12,6,24,0,0,14], q4=0.30),
    '配件':   dict(skus=1, gmv=0.38, yoy=-9.0, margin=0.49, turnover=71, cov=2, supply='C',
                 asp=14.9, mkt=150.0, cagr=2.5, cr5=50, median=14.0, band=(5.0,30.0),
                 months=7, comp='A', grade='退出评估',
                 mix=[42,16,8,18,0,0,16], q4=0.45),
}
CHANNELS = ['Amazon US', 'Amazon DE', 'Amazon UK', 'Shopify独立站', 'TikTok Shop US', 'MercadoLibre MX', '其他(天猫/京东/线下)']
CH_FACTOR = [1.10, 1.18, 1.15, 1.30, 1.45, 1.35, 1.05]  # 2026渠道增长系数
GRADE_BAND = {'重点投入': (25, 40), '选择性投入': (12, 28), '维持观察': (0, 12), '退出评估': (-10, 0)}

# ============ SKU底稿：2025 GMV基数(USD M) + 草稿增长率% ============
# (code, cat, name, gmv2025, draft_growth%)
SKU_DRAFT = [
    ('NB-DB01', '消耗品', '纸尿裤日用NB', 3.90, 36), ('NB-DB02', '消耗品', '纸尿裤夜用NB+', 3.20, 34),
    ('NB-Pull', '消耗品', '拉拉裤NB', 1.50, 30), ('FW-80', '消耗品', '婴儿湿巾80抽', 1.00, 28),
    ('BF-150', '喂养', '防胀气奶瓶150ml', 1.10, 32), ('BF-250', '喂养', '防胀气奶瓶250ml', 0.90, 30),
    ('FM-02', '喂养', '辅食料理机', 1.20, 34), ('SC-250', '喂养', '吸管杯250ml', 0.50, 26),
    ('PT-03', '喂养', '恒温水壶1.5L', 0.40, 24),
    ('BS-4P', '家居', '婴儿床品4件套', 1.50, 22), ('CM-90', '家居', '护脊婴儿床垫', 1.30, 18),
    ('MP-60', '家居', '隔尿床笠60×80', 0.70, 20), ('NP-01', '家居', '婴儿床围护栏', 0.80, 19),
    ('SW-01', '家居', '防惊跳睡袋', 0.50, 16),
    ('BB-1000', '出行', '轻便婴儿车', 1.80, 16), ('BB-1100', '出行', '双人折叠婴儿车', 1.50, 15),
    ('CS-200', '出行', '提篮式安全座椅', 1.10, 14), ('MB-300', '出行', '新生儿提篮', 0.90, 12),
    ('HT-01', '出行', '婴儿背带', 1.10, 13),
    ('BS-300', '洗护', '二类婴儿洗发沐浴', 1.30, 19), ('CM-50', '洗护', '护臀膏50ml', 0.80, 16),
    ('TK-100', '玩具', '早教积木100pcs', 1.00, 24), ('SW-60', '玩具', '婴儿感统球60cm', 0.60, 20),
    ('TK-Xmas', '玩具', '圣诞主题积木', 0.45, 18),
    ('TP-02', '健康', '婴儿体温计额温枪', 0.72, 18),
    ('CM-Winter', '服饰', '加厚连体睡衣NB', 0.95, 35),
    ('BB-Rain', '配件', '婴儿车雨罩', 0.38, -14),
]

# ============ 计算 ============
# 品类底稿聚合
cat_draft = {}
for code, cat, name, g0, g in SKU_DRAFT:
    d = cat_draft.setdefault(cat, {'g0': 0.0, 'gmv25': 0.0})
    d['g0'] += g0 * (1 + g / 100)
    d['gmv25'] += g0
for cat, d in cat_draft.items():
    d['g0'] = d['g0'] / d['gmv25'] - 1  # 草稿增速(小数)
    assert abs(d['gmv25'] - CATS[cat]['gmv']) < 0.02, (cat, d['gmv25'], CATS[cat]['gmv'])

# 品类目标：g1=clamp(g0, 分级带); target=gmv2025×(1+g1)
results = {}
for cat, d in CATS.items():
    g0 = cat_draft[cat]['g0'] * 100  # %
    lo, hi = GRADE_BAND[d['grade']]
    g1 = min(max(g0, lo), hi)
    clamped = abs(g1 - g0) > 0.005
    target = d['gmv'] * (1 + g1 / 100)
    # 渠道权重归一化
    raw = [d['mix'][i] * CH_FACTOR[i] for i in range(7)]
    s = sum(raw)
    w26 = [r / s * 100 for r in raw]
    ch_gmv = [target * w / 100 for w in w26]
    results[cat] = dict(d, g0=round(g0, 2), g1=round(g1, 2), clamped=clamped,
                        target=round(target, 4), w26=[round(x, 2) for x in w26],
                        ch_gmv=[round(x, 4) for x in ch_gmv],
                        margin_amt=round(target * d['margin'], 4),
                        q4_target=round(target * d['q4'], 4))

total_25 = sum(d['gmv'] for d in CATS.values())
total_26 = sum(r['target'] for r in results.values())
total_margin = sum(r['margin_amt'] for r in results.values())
margin_25 = sum(d['gmv'] * d['margin'] for d in CATS.values())
print(f"total25={total_25:.2f} total26={total_26:.4f} growth={(total_26/total_25-1)*100:.2f}%")
print(f"margin26={total_margin:.4f} blended={total_margin/total_26*100:.2f}% margin25={margin_25/total_25*100:.2f}%")
for cat in CATS:
    r = results[cat]
    flag = 'CLAMP' if r['clamped'] else ''
    print(f"{cat:4s} g0={r['g0']:6.2f}% g1={r['g1']:6.2f}% {flag:5s} target={r['target']:7.4f} q4={r['q4_target']:.4f}")

# ============ 附件01 ============
wb1 = openpyxl.Workbook()
ws = wb1.active
ws.title = '品类经营实际'
ws.append(['棉朵BloomBaby · 2025品类经营实际与战略分级（基准日2025-11-01）'])
ws.append(['口径：GMV为2025年度口径预估(USD M)；战略分级为2025Q4品类战略会决议；Q4占比=2025年Q4(双11+黑五+圣诞)GMV占全年比重；渠道占比为2025年实际GMV结构(%)'])
hdr = ['一级类目', '在售SKU数', '2025 GMV(USD M)', 'GMV同比%', '毛利率%', '库存周转天数', '战略分级',
       'Q4占比%'] + CHANNELS
ws.append([])
ws.append(hdr)
order = ['消耗品', '喂养', '家居', '出行', '洗护', '玩具', '健康', '服饰', '配件']
for c in order:
    d = CATS[c]
    ws.append([c, d['skus'], d['gmv'], d['yoy'], round(d['margin']*100, 1), d['turnover'],
               d['grade'], round(d['q4']*100)] + d['mix'])
ws.append([])
ws.append(['合计', 27, round(total_25, 2), '', '', '', '', '', '', '', '', '', '', ''])
for row in ws.iter_rows(min_row=4, max_row=4):
    for c in row:
        c.font = Font(bold=True)
        c.fill = PatternFill('solid', fgColor='DDEBF7')
for i, w in enumerate([10, 11, 16, 11, 9, 13, 12, 9] + [11]*7):
    ws.column_dimensions[chr(65+i)].width = w
wb1.save(ROOT / 'attachments/附件01_2025品类经营实际与战略分级.xlsx')

# ============ 附件02 SKU底稿 ============
wb2 = openpyxl.Workbook()
ws = wb2.active
ws.title = 'SKU目标底稿'
ws.append(['棉朵BloomBaby · SKU级2026目标底稿（商品中心拟定，2025-11-01）'])
ws.append(['口径：GMV基数=2025年度SKU GMV预估(USD M)；草稿增长率=商品中心按SKU动销与大促计划拟定；品类草稿增速=ΣSKU草稿目标÷ΣSKU基数−1'])
ws.append(['SKU编码', '一级类目', '商品名称', '2025 GMV基数(USD M)', '草稿增长率%', '草稿2026目标(USD M)'])
for code, cat, name, g0, g in SKU_DRAFT:
    ws.append([code, cat, name, g0, g, round(g0 * (1 + g / 100), 4)])
ws.append([])
ws.append(['品类小计', '', '', '', '', ''])
for c in order:
    rows_ = [r for r in SKU_DRAFT if r[1] == c]
    g25 = sum(r[3] for r in rows_)
    g26 = sum(r[3] * (1 + r[4] / 100) for r in rows_)
    ws.append([c, '', f'{len(rows_)}个SKU', round(g25, 3), round((g26/g25-1)*100, 2), round(g26, 4)])
for row in ws.iter_rows(min_row=4, max_row=4):
    for c in row:
        c.font = Font(bold=True)
        c.fill = PatternFill('solid', fgColor='DDEBF7')
for w, col in zip([12, 10, 22, 20, 14, 20], 'ABCDEF'):
    ws.column_dimensions[col].width = w
wb2.save(ROOT / 'attachments/附件02_SKU级2026目标底稿.xlsx')

# ============ 附件03 渠道系数与市场参考 ============
wb3 = openpyxl.Workbook()
ws = wb3.active
ws.title = '渠道与市场参考'
ws.append(['棉朵BloomBaby · 2026渠道增长系数与品类市场参考（2025-10-30版）'])
ws.append([])
ws.append(['渠道', '2026增长系数', '说明'])
ch_note = ['Amazon US基本盘稳健增长', 'Amazon DE欧洲站放量', 'Amazon UK小盘稳定',
           'Shopify独立站私域高增长', 'TikTok Shop US达人驱动最快', 'MercadoLibre MX西语蓝海',
           '天猫/京东/线下国内渠道温和增长']
for i, ch in enumerate(CHANNELS):
    ws.append([ch, CH_FACTOR[i], ch_note[i]])
ws.append([])
ws.append(['一级类目', '可及市场2025(USD M)', '市场CAGR%', '可及市场2026E(USD M)', '我方目标隐含份额%'])
for c in order:
    d = CATS[c]
    m26 = d['mkt'] * (1 + d['cagr'] / 100)
    ws.append([c, d['mkt'], d['cagr'], round(m26, 1),
               round(results[c]['target'] / m26 * 100, 3)])
for row in ws.iter_rows(min_row=3, max_row=3):
    for c in row:
        c.font = Font(bold=True)
        c.fill = PatternFill('solid', fgColor='DDEBF7')
for w, col in zip([12, 16, 12, 20, 18], 'ABCDE'):
    ws.column_dimensions[col].width = w
wb3.save(ROOT / 'attachments/附件03_渠道增长系数与市场参考.xlsx')

# ============ 附件04 规则 ============
wb4 = openpyxl.Workbook()
ws = wb4.active
ws.title = '目标设定规则'
ws.append(['棉朵BloomBaby · 2026品类经营目标设定规则（2025-10-30版，管理层批准）'])
ws.append(['规则编号', '规则名称', '规则内容'])
rules = [
    ('TG-01', '自下而上底稿',
     '品类草稿增速g0=ΣSKU草稿2026目标÷ΣSKU 2025基数−1；SKU底稿取自附件02；g0为小数转百分数后保留2位小数参与钳制'),
    ('TG-02', '分级增速带钳制',
     '按战略分级将g0钳制至带内：重点投入[25%,40%]、选择性投入[12%,28%]、维持观察[0%,12%]、退出评估[-10%,0%]；钳制后增速记为g1；被钳制的品类须标注"底稿超带"'),
    ('TG-03', '品类目标GMV',
     '品类2026目标GMV=2025年GMV×(1+g1)；未被钳制的品类该值=ΣSKU草稿目标；被钳制品类与SKU底稿合计的差额按品类目标等比下修/上修SKU目标'),
    ('TG-04', '毛利与集团校验',
     '品类毛利率沿用2025实际；品类毛利贡献=目标GMV×毛利率；集团2026毛利贡献合计÷目标GMV合计≥48.5%；集团目标GMV合计须落在[35,42]百万美元区间，越界须回报管理层调整'),
    ('TG-05', '渠道权重归一化',
     '2026渠道权重=2025渠道占比×渠道增长系数(附件03)，按品类分别归一化至100%；渠道目标GMV=品类目标×2026权重'),
    ('TG-06', 'Q4目标拆分',
     '品类Q4目标=品类年度目标×2025年Q4占比（沿用附件01 Q4占比）；Q4目标覆盖双11+黑五+圣诞三大促'),
    ('TG-07', '退出品类处理',
     '退出评估品类目标GMV按钳制后g1执行（允许负增长）；不新增SKU与广告预算；90天清库计划不变'),
    ('TG-08', '交付要求',
     '输出《2026品类经营目标设定表》：含目标口径、品类目标总表（含g0/g1/钳制标记）、SKU底稿与调平、渠道拆分、Q4拆分与集团校验'),
]
for r in rules:
    ws.append(list(r))
for row in ws.iter_rows(min_row=3):
    for c in row:
        c.alignment = Alignment(vertical='center', wrap_text=True)
for w, col in zip([10, 20, 130], 'ABC'):
    ws.column_dimensions[col].width = w
wb4.save(ROOT / 'attachments/附件04_目标设定规则与约束.xlsx')

# ============ 交付物 ============
wbk = openpyxl.Workbook()
w = wbk.active
w.title = '目标口径'
w.append(['2026品类经营目标设定表（设定基准日 2025-11-01）'])
w.append([])
w.append(['项目', '内容'])
w.append(['数据来源', '附件01 2025品类经营实际与战略分级、附件02 SKU目标底稿、附件03渠道系数与市场参考、附件04规则TG-01~08'])
w.append(['目标方法', '自下而上SKU底稿→品类草稿增速g0→按战略分级增速带钳制为g1→品类目标GMV=2025GMV×(1+g1)'])
w.append(['增速带', '重点[25,40]%/选择性[12,28]%/维持[0,12]%/退出[-10,0]%'])
w.append(['渠道拆分', '2026权重=2025占比×渠道增长系数，按品类归一化'])
w.append(['Q4拆分', '品类Q4目标=年度目标×2025 Q4占比'])
w.append(['集团校验', '目标GMV合计∈[35,42]M；毛利率≥48.5%'])

w = wbk.create_sheet('品类目标总表')
w.append(['一级类目', '战略分级', '2025 GMV(USD M)', '草稿增速g0%', '增速带', '目标增速g1%', '钳制标记',
          '2026目标GMV(USD M)', '目标增速%', '毛利率%', '毛利贡献(USD M)', 'Q4目标(USD M)'])
for c in order:
    r = results[c]; d = CATS[c]
    lo, hi = GRADE_BAND[d['grade']]
    w.append([c, d['grade'], d['gmv'], r['g0'], f'{lo}~{hi}', r['g1'],
              '底稿超带' if r['clamped'] else '—', r['target'],
              round((r['target']/d['gmv']-1)*100, 2), round(d['margin']*100, 1),
              r['margin_amt'], r['q4_target']])
w.append(['合计', '', round(total_25, 2), '', '', '', '', round(total_26, 4),
          round((total_26/total_25-1)*100, 2), round(total_margin/total_26*100, 2),
          round(total_margin, 4), round(sum(r['q4_target'] for r in results.values()), 4)])

w = wbk.create_sheet('SKU底稿与调平')
w.append(['SKU编码', '一级类目', '商品名称', '2025 GMV基数', '草稿增长率%', '草稿2026目标',
          '调平系数', '调平后2026目标', '调平说明'])
for code, cat, name, g0, g in SKU_DRAFT:
    r = results[cat]; d = CATS[cat]
    cat_target = r['target']
    cat_draft_sum = cat_draft[cat]['g0'] * d['gmv'] + d['gmv']  # = Σ草稿目标
    draft_t = g0 * (1 + g / 100)
    if r['clamped']:
        ratio = cat_target / cat_draft_sum
        final_t = round(draft_t * ratio, 4)
        note = f'品类被钳制{r["g0"]}%→{r["g1"]}%，SKU目标等比×{ratio:.4f}'
    else:
        final_t = draft_t
        note = '与底稿一致'
    w.append([code, cat, name, g0, g, round(draft_t, 4),
              round(cat_target/cat_draft_sum, 4) if r['clamped'] else 1.0,
              round(final_t, 4), note])

w = wbk.create_sheet('渠道拆分')
w.append(['一级类目', '2026目标GMV(USD M)'] + CHANNELS)
for c in order:
    r = results[c]
    w.append([c, r['target']] + r['ch_gmv'])
w.append(['合计', round(total_26, 4)] + [round(sum(results[c]['ch_gmv'][i] for c in order), 4) for i in range(7)])

w = wbk.create_sheet('Q4与校验')
w.append(['校验项', '数值', '说明'])
w.append(['2025 GMV合计(USD M)', round(total_25, 2), '附件01合计'])
w.append(['2026目标GMV合计(USD M)', round(total_26, 4), 'TG-03汇总'])
w.append(['集团目标增速%', round((total_26/total_25-1)*100, 2), ''])
w.append(['2026毛利贡献合计(USD M)', round(total_margin, 4), 'Σ目标×毛利率'])
w.append(['2026 blended毛利率%', round(total_margin/total_26*100, 2), '≥48.5%校验'])
w.append(['2025 blended毛利率%', round(margin_25/total_25*100, 2), '基线'])
w.append(['Q4目标合计(USD M)', round(sum(r['q4_target'] for r in results.values()), 4), 'Σ品类Q4目标'])
w.append(['被钳制品类数', sum(1 for c in order if results[c]['clamped']), '、'.join(c for c in order if results[c]['clamped'])])
w.append(['集团区间校验', 'PASS' if 35 <= total_26 <= 42 else 'FAIL', '[35,42]M区间'])

for wsx in wbk.worksheets:
    for row in wsx.iter_rows():
        for c in row:
            c.alignment = Alignment(vertical='center', wrap_text=(wsx.title != '品类目标总表' and wsx.title != '渠道拆分'))
wbk.save(ROOT / 'deliverables/2026品类经营目标设定表.xlsx')

# ============ derived.json ============
out = {
    'cats': {c: results[c] for c in order}, 'order': order,
    'total_25': round(total_25, 2), 'total_26': round(total_26, 4),
    'growth': round((total_26/total_25-1)*100, 2),
    'total_margin': round(total_margin, 4),
    'blended_26': round(total_margin/total_26*100, 2),
    'blended_25': round(margin_25/total_25*100, 2),
    'q4_total': round(sum(r['q4_target'] for r in results.values()), 4),
    'clamped': [c for c in order if results[c]['clamped']],
    'channels': CHANNELS, 'ch_factor': CH_FACTOR,
}
json.dump(out, open(ROOT / 'tmp/derived.json', 'w'), ensure_ascii=False, indent=1)
print('DONE')
