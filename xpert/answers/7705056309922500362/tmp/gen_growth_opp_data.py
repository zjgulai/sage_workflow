#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
棉朵BloomBaby 品类增长机会识别任务数据生成器
任务：7705056309922500362 品类战略规划工作流 > 识别品类增长机会
生成：
  attachments/附件01_品类市场全景数据.xlsx
  attachments/附件02_品类经营基线.xlsx
  attachments/附件03_机会评分规则.xlsx
  attachments/附件04_资源与合规约束.xlsx
  deliverables/品类增长机会识别与排序报告.xlsx
  tmp/derived.json（全部 golden 数字）
口径：品类市场数据为「可及市场」= 棉朵现有及计划渠道（Amazon US/DE/UK、Shopify、
TikTok Shop US/UK、MercadoLibre MX）覆盖区域内线上可触达的母婴品类市场，单位百万美元。
"""
import json
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

ROOT = Path('/Users/pray/project/xpert/answers/7705056309922500362')

# ============ 品类主数据（与 wave_00 其他任务共享口径） ============
# 字段: skus=SKU数 gmv=2025年GMV($M) yoy=同比% margin=毛利率 turnover=库存周转天数
# cov=渠道覆盖数(6渠道: AmazonUS/AmazonDE/AmazonUK/Shopify/TikTokUS/MX)
# supply=供应链评级 asp=品类GMV加权均价($) mkt=可及市场规模2025($M)
# cagr=市场CAGR3年% cr5=CR5集中度% median=市场中位价($) band=主流价格带
# months=全年可售月数 comp=出口合规等级(A已满足/B需补充认证/C需专项认证)
CATS = {
    '消耗品': dict(skus=4, gmv=9.60, yoy=19.0, margin=0.51, turnover=38, cov=6, supply='A',
                 asp=10.5, mkt=5387.7, cagr=7.5, cr5=58, median=10.5, band=(3.5, 18.0),
                 months=12, comp='A', note='纸尿裤+湿巾，复购刚需'),
    '出行':   dict(skus=5, gmv=6.40, yoy=11.0, margin=0.45, turnover=62, cov=4, supply='B+',
                 asp=178.0, mkt=980.0, cagr=5.5, cr5=52, median=92.0, band=(30.0, 350.0),
                 months=11, comp='B', note='婴儿车/安全座椅/背带，大件高客单'),
    '家居':   dict(skus=5, gmv=4.80, yoy=16.0, margin=0.48, turnover=45, cov=5, supply='A-',
                 asp=41.5, mkt=1450.0, cagr=6.5, cr5=44, median=26.0, band=(9.0, 70.0),
                 months=12, comp='A', note='床品/床垫/护栏/睡袋'),
    '喂养':   dict(skus=5, gmv=4.10, yoy=23.0, margin=0.50, turnover=41, cov=5, supply='A',
                 asp=18.6, mkt=1180.0, cagr=9.5, cr5=36, median=15.0, band=(5.0, 48.0),
                 months=12, comp='B', note='奶瓶/辅食机/吸管杯/水具'),
    '洗护':   dict(skus=2, gmv=2.10, yoy=8.0, margin=0.52, turnover=36, cov=6, supply='A',
                 asp=8.4, mkt=620.0, cagr=4.5, cr5=46, median=8.5, band=(3.5, 15.5),
                 months=12, comp='A', note='二类洗发沐浴/护臀膏'),
    '玩具':   dict(skus=3, gmv=2.05, yoy=27.0, margin=0.47, turnover=58, cov=4, supply='B',
                 asp=25.3, mkt=890.0, cagr=11.5, cr5=28, median=20.0, band=(7.0, 50.0),
                 months=7, comp='B', note='益智积木/感统玩具，Q4季节性强'),
    '健康':   dict(skus=1, gmv=0.72, yoy=9.0, margin=0.50, turnover=33, cov=3, supply='B',
                 asp=29.9, mkt=260.0, cagr=6.0, cr5=40, median=28.0, band=(10.0, 60.0),
                 months=11, comp='C', note='额温枪等监测器械'),
    '服饰':   dict(skus=1, gmv=0.95, yoy=31.0, margin=0.47, turnover=49, cov=2, supply='C+',
                 asp=22.9, mkt=310.0, cagr=8.0, cr5=38, median=22.0, band=(8.0, 45.0),
                 months=6, comp='B', note='季节性婴儿服饰'),
    '配件':   dict(skus=1, gmv=0.38, yoy=-9.0, margin=0.49, turnover=71, cov=2, supply='C',
                 asp=14.9, mkt=150.0, cagr=2.5, cr5=50, median=14.0, band=(5.0, 30.0),
                 months=7, comp='A', note='婴儿车雨罩等配件'),
}

# ============ 评分函数（与附件03规则一致） ============
SUPPLY_SCORE = {'A': 95, 'A-': 88, 'B+': 82, 'B': 75, 'C+': 65, 'C': 55}

def s_price(asp, median):
    r = asp / median
    if 0.8 <= r <= 1.25:
        return 100
    if r > 1.25:
        return max(0.0, 100 - (r - 1.25) / 0.25 * 100)
    return r / 0.8 * 100

def c_inv(turnover):
    if turnover <= 40:
        return 100
    if turnover <= 60:
        return 70
    return 40

def clamp(x, lo, hi):
    return max(lo, min(hi, x))

results = {}
for cat, d in CATS.items():
    s1 = min(d['cagr'] * 6, 100)
    s2 = 100 - d['cr5']
    s3 = s_price(d['asp'], d['median'])
    s4 = d['cov'] / 6 * 100
    s5 = round(d['months'] / 12 * 100)
    A = 0.30*s1 + 0.20*s2 + 0.20*s3 + 0.15*s4 + 0.15*s5
    c1 = SUPPLY_SCORE[d['supply']]
    c2 = min(d['skus'] / 5 * 100, 100)
    c3 = c_inv(d['turnover'])
    c4 = clamp(d['yoy'] * 4, 0, 100)
    B = 0.30*c1 + 0.25*c2 + 0.25*c3 + 0.20*c4
    T_raw = 0.5 * A + 0.5 * B
    T = T_raw * 0.75 if d['comp'] == 'C' else T_raw
    if T >= 75:
        grade = '重点投入'
    elif T >= 60:
        grade = '选择性投入'
    elif T >= 45:
        grade = '维持观察'
    else:
        grade = '退出评估'
    results[cat] = dict(d, s1=s1, s2=s2, s3=round(s3, 1), s4=round(s4, 1), s5=s5,
                        A=round(A, 1), c1=c1, c2=round(c2, 1), c3=c3, c4=round(c4, 1),
                        B=round(B, 1), T_raw=round(T_raw, 1), T=round(T, 1), grade=grade)

order = sorted(results, key=lambda c: -results[c]['T'])
print('排名:')
for i, c in enumerate(order, 1):
    r = results[c]
    print(f"{i}. {c:4s} T={r['T']:5.1f} A={r['A']:5.1f} B={r['B']:5.1f} -> {r['grade']}")

total_gmv = sum(d['gmv'] for d in CATS.values())
total_mkt = sum(d['mkt'] for d in CATS.values())
print('GMV合计:', round(total_gmv, 2), '市场合计:', round(total_mkt, 1))

# ============ 附件01 品类市场全景数据 ============
wb1 = openpyxl.Workbook()
ws = wb1.active
ws.title = '品类市场全景'
ws.append(['棉朵BloomBaby · 品类市场全景数据（2025年度，测评基准日2025-11-01）'])
ws.append(['口径：可及市场=棉朵现有及计划渠道（Amazon US/DE/UK、Shopify独立站、TikTok Shop US/UK、MercadoLibre MX）覆盖区域内、线上渠道可触达的母婴品类市场；金额单位：百万美元(USD M)；CAGR为近3年复合增速；CR5为前5名品牌合计份额'])
ws.append([])
hdr = ['一级类目', '可及市场规模2025(USD M)', '市场CAGR 3yr%', 'CR5集中度%', '市场中位价(USD)',
       '主流价格带下限(USD)', '主流价格带上限(USD)', '全年可售月数', '市场备注']
ws.append(hdr)
for c in order:
    d = CATS[c]
    ws.append([c, d['mkt'], d['cagr'], d['cr5'], d['median'], d['band'][0], d['band'][1],
               d['months'], d['note']])
ws.append([])
ws.append(['市场合计', round(total_mkt, 1), '', '', '', '', '', '', '9个一级类目可及市场合计'])
for row in ws.iter_rows(min_row=4, max_row=4):
    for c in row:
        c.font = Font(bold=True)
        c.fill = PatternFill('solid', fgColor='DDEBF7')
for w, col in zip([10, 22, 14, 14, 16, 18, 18, 14, 40], 'ABCDEFGHI'):
    ws.column_dimensions[col].width = w
wb1.save(ROOT / 'attachments/附件01_品类市场全景数据.xlsx')

# ============ 附件02 品类经营基线 ============
wb2 = openpyxl.Workbook()
ws = wb2.active
ws.title = '品类经营基线'
ws.append(['棉朵BloomBaby · 品类经营基线（2025年度实际，快照日2025-10-31）'])
ws.append(['口径：GMV为全年口径预估（1-10月实际+11-12月预测）；渠道覆盖数=已稳定出单的渠道数（满分6：Amazon US/Amazon DE/Amazon UK/Shopify/TikTok Shop US/MercadoLibre MX）；ASP为品类内SKU建议零售价的GMV加权平均；库存周转=平均库存/日均销货成本折算天数'])
hdr2 = ['一级类目', '在售SKU数', '2025年GMV(USD M)', 'GMV同比%', '毛利率%', '品类ASP(USD)',
        '库存周转天数', '渠道覆盖数', '供应链评级', '出口合规等级', '品类备注']
ws.append([])
ws.append(hdr2)
for c in order:
    d = CATS[c]
    ws.append([c, d['skus'], d['gmv'], d['yoy'], round(d['margin']*100, 1), d['asp'],
               d['turnover'], d['cov'], d['supply'], d['comp'], d['note']])
ws.append([])
ws.append(['合计', sum(d['skus'] for d in CATS.values()), round(total_gmv, 2), '', '', '', '', '', '', '', '27个SKU'])
for row in ws.iter_rows(min_row=4, max_row=4):
    for c in row:
        c.font = Font(bold=True)
        c.fill = PatternFill('solid', fgColor='DDEBF7')
for w, col in zip([10, 12, 18, 12, 10, 14, 14, 14, 12, 14, 40], 'ABCDEFGHIJK'):
    ws.column_dimensions[col].width = w
wb2.save(ROOT / 'attachments/附件02_品类经营基线.xlsx')

# ============ 附件03 机会评分规则 ============
wb3 = openpyxl.Workbook()
ws = wb3.active
ws.title = '机会评分规则'
ws.append(['棉朵BloomBaby · 品类增长机会评分规则（2025-10-20版，商品中心批准）'])
ws.append(['规则编号', '规则名称', '规则内容'])
rules = [
    ('OP-01', '市场吸引力得分A',
     'A=0.30×S1+0.20×S2+0.20×S3+0.15×S4+0.15×S5，各子分均为0~100分；S1市场增速分=min(市场CAGR×6,100)；S2竞争空间分=100−CR5；S3价格带匹配分：ASP/市场中位价比值r∈[0.8,1.25]得100分，r>1.25按max(0,100−(r−1.25)/0.25×100)计，r<0.8按r/0.8×100计；S4渠道渗透分=渠道覆盖数÷6×100（渠道覆盖数取自附件02）；S5季节可得性分=全年可售月数÷12×100四舍五入取整'),
    ('OP-02', '能力匹配得分B',
     'B=0.30×C1+0.25×C2+0.25×C3+0.20×C4；C1供应链成熟度分：评级A=95、A-=88、B+=82、B=75、C+=65、C=55；C2品类经营深度分=min(在售SKU数÷5×100,100)；C3库存效率分：周转≤40天=100、41~60天=70、>60天=40；C4增长势能分=clamp(我方GMV同比×4,0,100)'),
    ('OP-03', '综合得分与合规调整',
     '综合得分T=0.5×A+0.5×B，保留1位小数；出口合规等级=C的品类T×0.75（专项认证投入大、周期长，折价计入机会成本）；等级B标记"需补充认证"但不调整得分；等级A无调整'),
    ('OP-04', '投入分级阈值',
     'T≥75→重点投入；60≤T<75→选择性投入；45≤T<60→维持观察；T<45→退出评估；分级结果作为2026品类资源分配的输入'),
    ('OP-05', '数据口径',
     '市场数据取自附件01（可及市场口径）；经营数据取自附件02（2025年度实际）；ASP与市场中位价均为美元口径；所有得分须可由附件逐项复算，不得引用附件外数据'),
    ('OP-06', '合规一票否决说明',
     '合规等级C品类即使T调整后仍≥60也不得评为"重点投入"，最高分级为"选择性投入"；本规则与OP-03的0.75折价同时适用，取更严格者'),
    ('OP-07', '边界与并列处理',
     '得分四舍五入至0.1后判定分级；若两品类T差≤0.5分，按市场吸引力A降序排列；优先级排序按T降序，同分按A降序'),
    ('OP-08', '交付要求',
     '输出《品类增长机会识别与排序报告》：含评分口径说明、逐品类得分明细（S/C子分）、分级清单与优先级排序、关键驱动因素与约束标注、分级资源建议方向'),
]
for r in rules:
    ws.append(list(r))
for row in ws.iter_rows(min_row=3):
    for c in row:
        c.alignment = Alignment(vertical='center', wrap_text=True)
for w, col in zip([10, 20, 130], 'ABC'):
    ws.column_dimensions[col].width = w
wb3.save(ROOT / 'attachments/附件03_机会评分规则.xlsx')

# ============ 附件04 资源与合规约束 ============
wb4 = openpyxl.Workbook()
ws = wb4.active
ws.title = '资源与合规约束'
ws.append(['棉朵BloomBaby · 2026资源与合规约束（2025-10-25版，管理层批准）'])
ws.append(['约束编号', '约束类型', '内容'])
cons = [
    ('RC-01', '品类预算框架',
     '2026年品类运营预算总盘子约280万美元：重点投入品类合计占比≥50%，选择性投入品类20%~30%，维持观察品类≤15%，退出评估品类≤5%；单一品类年度增量预算上限60万美元'),
    ('RC-02', '团队编制',
     '商品中心现有品类运营编制12人：重点投入品类每个配置≥2人，选择性投入品类每个配置1人，维持观察品类共享1人池，退出评估品类不新增编制；2026Q1完成编制重分配'),
    ('RC-03', '合规等级定义',
     '出口合规等级：A=现有认证覆盖全部在售市场无需新增投入；B=需补充认证/备案，单项投入<50万美元且周期<6个月；C=需专项认证（如美国FDA二类医疗器械、ECE→FMVSS转换），单项投入≥50万美元或周期≥6个月'),
    ('RC-04', '时间窗口',
     '2026年重点节点：Q1新品企划冻结（01-15）、Q2东南亚站上线评审（03-31）、Q3欧洲站扩品（06-30）、Q4大促备货冻结（10-20）；品类投入决策须匹配对应窗口'),
    ('RC-05', '退出评估约束',
     '退出评估品类不得新增SKU投入与广告预算；存量库存按90天清库计划消化；保留1名运营维护在售链接至库存清零，清零后下架'),
    ('RC-06', '数据口径',
     '本约束文件与附件01/02/03配套使用；合规等级以附件02"出口合规等级"列为准；市场与经营数据快照日2025-10-31'),
]
for r in cons:
    ws.append(list(r))
for row in ws.iter_rows(min_row=3):
    for c in row:
        c.alignment = Alignment(vertical='center', wrap_text=True)
for w, col in zip([12, 18, 130], 'ABC'):
    ws.column_dimensions[col].width = w
wb4.save(ROOT / 'attachments/附件04_资源与合规约束.xlsx')

# ============ 交付物 ============
wbk = openpyxl.Workbook()
w = wbk.active
w.title = '评分口径'
w.append(['品类增长机会识别与排序报告（评估基准日 2025-11-01）'])
w.append([])
w.append(['项目', '内容'])
w.append(['数据来源', '附件01品类市场全景、附件02品类经营基线、附件03规则OP-01~08、附件04资源与合规约束RC-01~06'])
w.append(['市场口径', '可及市场=现有及计划渠道覆盖区域内线上可触达的母婴品类市场，单位USD M'])
w.append(['市场吸引力A', 'A=0.30×S1+0.20×S2+0.20×S3+0.15×S4+0.15×S5；S1=min(CAGR×6,100)、S2=100−CR5、S3价格带匹配分、S4=渠道覆盖数÷6×100、S5=可售月数÷12×100'])
w.append(['能力匹配B', 'B=0.30×C1+0.25×C2+0.25×C3+0.20×C4；C1供应链评级映射、C2=min(SKU数÷5×100,100)、C3库存效率分档、C4=clamp(YoY×4,0,100)'])
w.append(['综合得分', 'T=0.5×A+0.5×B；合规等级C品类T×0.75；分级：≥75重点/60~75选择性/45~60维持/<45退出'])

w = wbk.create_sheet('逐品类得分明细')
w.append(['优先级', '一级类目', 'S1增速', 'S2竞争', 'S3价格带', 'S4渠道', 'S5季节', '市场吸引力A',
          'C1供应链', 'C2深度', 'C3库存', 'C4势能', '能力匹配B', '综合得分T', '合规调整', '分级', '关键驱动/约束'])
notes_map = {
    '消耗品': '刚需复购+全渠道覆盖+价格带匹配；高集中度是主要约束',
    '喂养': '增速与竞争空间双优；辅食机需补FDA食品接触认证(B级)',
    '玩具': '大盘增速最高+竞争最分散；Q4季节集中度高限制S5',
    '洗护': '高毛利+库存效率优；SKU数少拖累C2深度分',
    '家居': '能力端最强；ASP为市场中位价1.6倍,S3价格带分=0是核心约束',
    '服饰': 'GMV增速最高；仅2渠道覆盖+季节6个月,S4/S5拉低A端',
    '出行': '大件高端化:ASP为中位价1.9倍,S3=0;周转62天C3=40;安全座椅认证壁垒',
    '健康': '合规等级C触发0.75折价:额温枪需FDA二类认证,得分由61.9降至46.4',
    '配件': 'YoY-9%+周转71天+增速2.5%全线弱;建议退出评估',
}
for i, c in enumerate(order):
    r = results[c]
    w.append([i+1, c, r['s1'], r['s2'], r['s3'], r['s4'], r['s5'], r['A'],
              r['c1'], r['c2'], r['c3'], r['c4'], r['B'], r['T'],
              'C级×0.75' if CATS[c]['comp'] == 'C' else '无', r['grade'], notes_map[c]])

w = wbk.create_sheet('分级与资源建议')
w.append(['分级', '品类数', '品类清单', '预算占比要求(RC-01)', '编制配置(RC-02)', '建议方向'])
groups = {'重点投入': [], '选择性投入': [], '维持观察': [], '退出评估': []}
for c in order:
    groups[results[c]['grade']].append(c)
for g, cats_ in groups.items():
    w.append([g, len(cats_), '、'.join(cats_),
              {'重点投入': '≥50%', '选择性投入': '20%~30%', '维持观察': '≤15%', '退出评估': '≤5%'}[g],
              {'重点投入': '每个≥2人', '选择性投入': '每个1人', '维持观察': '共享1人池', '退出评估': '不新增'}[g],
              {'重点投入': '加大SKU开发与广告投放,优先匹配Q2东南亚评审与Q4大促',
               '选择性投入': '选择性扩品,聚焦验证渠道与价格带',
               '维持观察': '维持现状,等待合规或产品突破信号',
               '退出评估': '90天清库计划,不新增投入'}[g]])
w.append([])
w.append(['合计', 9, '、'.join(order), '', '', ''])

w = wbk.create_sheet('汇总校验')
w.append(['校验项', '数值', '说明'])
w.append(['品类总数', 9, '一级类目全量'])
w.append(['SKU总数', 27, '与SKU主数据一致'])
w.append(['2025 GMV合计(USD M)', round(total_gmv, 2), '附件02合计'])
w.append(['可及市场合计(USD M)', round(total_mkt, 1), '附件01合计'])
w.append(['我方整体份额', f"{total_gmv/total_mkt*100:.2f}%", 'GMV÷可及市场'])
w.append(['重点投入品类数', len(groups['重点投入']), '、'.join(groups['重点投入'])])
w.append(['退出评估品类数', len(groups['退出评估']), '、'.join(groups['退出评估'])])

for wsx in wbk.worksheets:
    for row in wsx.iter_rows():
        for c in row:
            c.alignment = Alignment(vertical='center', wrap_text=(wsx.title != '逐品类得分明细'))
wbk.save(ROOT / 'deliverables/品类增长机会识别与排序报告.xlsx')

# ============ derived.json ============
out = {
    'cats': {c: results[c] for c in order},
    'order': order,
    'grade_groups': {g: groups[g] for g in groups},
    'total_gmv': round(total_gmv, 2),
    'total_mkt': round(total_mkt, 1),
    'share': round(total_gmv / total_mkt * 100, 3),
}
json.dump(out, open(ROOT / 'tmp/derived.json', 'w'), ensure_ascii=False, indent=1)
print('DONE')
