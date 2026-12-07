#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037456607399743 公司战略与年度规划工作流 > 配置战略资源预算（P1，meta_hit=true）
场景：棉朵BloomBaby《2026-2028三年期战略资源预算编制方案》。
  与同 s3 参考题/姊妹题差异：
  - 参考包 7705056581847125800：2026单年度 US$4.2M 专项预算、7项举措一次性分配；
  - 姊妹题 T7 7709037467140558646：12~15项举措争夺固定盘子、部分满足+部门约束校验；
  - 本题：三年期总预算编制——US$12.6M 总盘子=三个编制年度各 US$4.2M（与既有
    "三年战略投入测算上限US$12,600,000"口径一致），8项举措按年度需求分年度编制，
    机动金10%/年，P0全额→P1按三年ROI降序全额或顺延→P2全P1保障+50%上限，
    12个季度拨付期含一次Q1超限顺延，审批按单年保障额度>US$600k分级。
输入：附件01三年期经营计划与收入目标、附件02战略举措清单与三年资源需求、
  附件03组织编制与成本基线、附件04三年期预算编制规则TB-01~10、附件05资金来源与现金约束。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json
所有 golden 数字由本脚本数据直接生成，保证可复算。
"""
import json, os, sys

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from xlsx_common import style_header, autowidth, wrap_all

BASE = os.path.join(ROOT, "answers", "7709037456607399743")
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)


def sheet(ws, headers, data, widths, title, notes=None):
    r = 1
    ws.cell(r, 1, title).font = openpyxl.styles.Font(bold=True, size=12)
    r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = openpyxl.styles.Font(italic=True, size=9, color='555555')
            r += 1
        r += 1
    hr = r
    for j, h in enumerate(headers, 1): ws.cell(hr, j, h)
    style_header(ws, hr, len(headers))
    r += 1
    for row in data:
        for j, v in enumerate(row, 1): ws.cell(r, j, v)
        r += 1
    autowidth(ws, widths)
    wrap_all(ws, min_row=hr)
    ws.freeze_panes = ws.cell(hr + 1, 1).coordinate


# =====================================================
# 预算框架常量（TB-01~05 口径）
# =====================================================
YEARS = ['2026', '2027', '2028']
YEAR_LABEL = {'2026': '2026编制年度', '2027': '2027编制年度', '2028': '2028编制年度'}
QUOTA = {y: 4_200_000 for y in YEARS}            # TB-01：每编制年度额度US$4,200,000
TOTAL_BUDGET = sum(QUOTA.values())               # US$12,600,000
RESERVE_RATE = 0.10                              # TB-02：机动金底线=年度额度10%
RESERVE_FLOOR = {y: round(QUOTA[y] * RESERVE_RATE) for y in YEARS}   # 420,000/年
ALLOC = {y: QUOTA[y] - RESERVE_FLOOR[y] for y in YEARS}              # 3,780,000/年
APPROVE_THRESH = 600_000                         # TB-07：>US$600k董事会，≤战略委员会
P2_CAP = 0.5                                     # TB-04：P2按当年需求50%上限保障

# =====================================================
# 战略举措申报数据（附件02 唯一数据源）
# code, name, priority, demands{2026,2027,2028}, profit3y(三年累计增量净利USD),
# qratio(Q1~Q4分季度比例), dept{部门:三年总需求归口金额}, note
# =====================================================
DEPTS = ['商品中心', '供应链中心', '品牌营销中心', '海外运营中心', '国内渠道中心', '财务法务部', '总部综合']
INITIATIVES = [
    dict(code='J1', name='东南亚市场进入（泰国+越南2026H2启动，印尼2027评估）', pri='P0',
         dem={'2026': 1_800_000, '2027': 900_000, '2028': 500_000},
         profit=8_000_000, q=[0.50, 0.20, 0.20, 0.10],
         dept={'海外运营中心': 1_600_000, '供应链中心': 800_000, '商品中心': 480_000,
               '财务法务部': 160_000, '总部综合': 160_000},
         note='首批品类服饰+喂养跨境直邮先行；2026年投入集中在站点搭建与首批备货'),
    dict(code='J2', name='全渠道数字化中台与数据合规升级', pri='P0',
         dem={'2026': 600_000, '2027': 400_000, '2028': 300_000},
         profit=2_870_000, q=[0.20, 0.30, 0.30, 0.20],
         dept={'总部综合': 520_000, '财务法务部': 390_000, '供应链中心': 260_000, '海外运营中心': 130_000},
         note='BI看板/合规证书管理/多币种结算；支撑三年期全渠道经营'),
    dict(code='J3', name='抖音/快手内容电商矩阵升级', pri='P1',
         dem={'2026': 900_000, '2027': 650_000, '2028': 450_000},
         profit=5_540_000, q=[0.10, 0.20, 0.35, 0.35],
         dept={'国内渠道中心': 1_200_000, '品牌营销中心': 800_000},
         note='达人直播+短视频素材工厂；国内渠道中心2026年新设承接'),
    dict(code='J4', name='DTC独立站与会员体系建设', pri='P1',
         dem={'2026': 800_000, '2027': 550_000, '2028': 350_000},
         profit=4_080_000, q=[0.15, 0.25, 0.30, 0.30],
         dept={'海外运营中心': 680_000, '国内渠道中心': 595_000, '品牌营销中心': 425_000},
         note='独立站UI/本地化/CRM会员体系；平台收入向DTC迁移的承接载体'),
    dict(code='J5', name='线下母婴连锁门店拓展', pri='P1',
         dem={'2026': 700_000, '2027': 550_000, '2028': 350_000},
         profit=3_360_000, q=[0.20, 0.30, 0.30, 0.20],
         dept={'国内渠道中心': 1_120_000, '供应链中心': 320_000, '总部综合': 160_000},
         note='国内体验店扩张+北美3家连锁店形象升级；门店履约走供应链中心'),
    dict(code='J6', name='新品研发管线（有机纸尿裤/高端辅食/出行新品）', pri='P1',
         dem={'2026': 600_000, '2027': 450_000, '2028': 350_000},
         profit=2_730_000, q=[0.20, 0.30, 0.30, 0.20],
         dept={'商品中心': 980_000, '供应链中心': 280_000, '财务法务部': 140_000},
         note='12个SKU立项，对齐B轮产品研发用途30%'),
    dict(code='J7', name='供应链智能化与海外仓自动化', pri='P2',
         dem={'2026': 350_000, '2027': 300_000, '2028': 250_000},
         profit=1_440_000, q=[0.25, 0.25, 0.25, 0.25],
         dept={'供应链中心': 630_000, '商品中心': 180_000, '总部综合': 90_000},
         note='海外仓自动化分拣/库存预测；P2按规则仅获50%上限保障'),
    dict(code='J8', name='品牌IP与内容资产沉淀', pri='P2',
         dem={'2026': 250_000, '2027': 200_000, '2028': 150_000},
         profit=840_000, q=[0.25, 0.25, 0.25, 0.25],
         dept={'品牌营销中心': 360_000, '国内渠道中心': 150_000, '总部综合': 90_000},
         note='品牌视觉体系/内容资产库；P2按规则仅获50%上限保障'),
]
for it in INITIATIVES:
    it['total_dem'] = sum(it['dem'].values())
    it['roi'] = it['profit'] / it['total_dem']
    assert abs(sum(it['dept'].values()) - it['total_dem']) < 1, (it['code'], sum(it['dept'].values()), it['total_dem'])
    assert abs(sum(it['q']) - 1.0) < 1e-9, it['code']

P0 = [i for i in INITIATIVES if i['pri'] == 'P0']
P1 = sorted([i for i in INITIATIVES if i['pri'] == 'P1'], key=lambda i: -i['roi'])
P2 = sorted([i for i in INITIATIVES if i['pri'] == 'P2'], key=lambda i: -i['roi'])
assert [i['code'] for i in P1] == ['J3', 'J4', 'J5', 'J6'], [i['code'] for i in P1]
assert [i['code'] for i in P2] == ['J7', 'J8']

# =====================================================
# TB-04 分年度编制算法
# =====================================================
funded = {i['code']: {y: 0 for y in YEARS} for i in INITIATIVES}   # 保障额度
status = {i['code']: {y: '' for y in YEARS} for i in INITIATIVES}
defer_list = []          # (code, year, demand, reason)
p2_shortfall = []        # P2 50%上限未保障部分（三年口径统计用）
alloc_detail = {}        # year -> dict(p0, p1_funded, p2_funded, allocated, rem_before_reserve)

for y in YEARS:
    rem = ALLOC[y]
    # P0 全额保障
    for i in P0:
        funded[i['code']][y] = i['dem'][y]
        status[i['code']][y] = '全额保障'
        rem -= i['dem'][y]
    # P1 按 ROI 降序，全额或顺延
    p1_all_full = True
    for i in P1:
        if i['dem'][y] <= rem:
            funded[i['code']][y] = i['dem'][y]
            status[i['code']][y] = '全额保障'
            rem -= i['dem'][y]
        else:
            status[i['code']][y] = '顺延'
            defer_list.append((i['code'], y, i['dem'][y], 'P1剩余额度不足（TB-04不部分保障）'))
            p1_all_full = False
    # P2：全部P1全额 且 剩余≥50%需求 → 按50%上限保障
    for i in P2:
        half = i['dem'][y] * P2_CAP
        if p1_all_full and rem >= half:
            funded[i['code']][y] = int(half) if float(half).is_integer() else half
            status[i['code']][y] = '按规则保障50%'
            rem -= half
        else:
            status[i['code']][y] = '顺延'
            reason = 'P1未全部全额保障' if not p1_all_full else '剩余额度不足50%需求门槛'
            defer_list.append((i['code'], y, i['dem'][y], f'P2前置条件不满足（{reason}）'))
    allocated = sum(funded[i['code']][y] for i in INITIATIVES)
    if float(rem).is_integer(): rem = int(rem)
    if float(allocated).is_integer(): allocated = int(allocated)
    alloc_detail[y] = dict(allocated=allocated, rem_after=rem,
                           reserve_final=RESERVE_FLOOR[y] + rem,
                           p1_all_full=p1_all_full)
    # P2 50% 规则差额（三年口径）
for i in P2:
    for y in YEARS:
        p2_shortfall.append((i['code'], y, i['dem'][y] - funded[i['code']][y]))

# 校验：分配+机动金=年度额度
for y in YEARS:
    d = alloc_detail[y]
    assert d['allocated'] + d['reserve_final'] == QUOTA[y], (y, d)

TOTAL_ALLOCATED = sum(alloc_detail[y]['allocated'] for y in YEARS)
TOTAL_RESERVE = sum(alloc_detail[y]['reserve_final'] for y in YEARS)
assert TOTAL_ALLOCATED + TOTAL_RESERVE == TOTAL_BUDGET

# =====================================================
# TB-08 分季度拨付（12期）与上限校验
# =====================================================
QCAP = {0: 0.25, 1: 0.50, 2: 0.75, 3: 1.00}   # 累计拨付上限比例（年度额度）
qpay = {i['code']: {y: [0, 0, 0, 0] for y in YEARS} for i in INITIATIVES}
rephase_log = []
for y in YEARS:
    # 各举措季度拨付=当年保障额度×分季度比例
    for i in INITIATIVES:
        amt = funded[i['code']][y]
        if amt <= 0:
            continue
        for k in range(4):
            qpay[i['code']][y][k] = round(amt * i['q'][k])
    # 校验+顺延：超限部分自当季最大拨付举措顺延至下一季度
    for k in range(4):
        cum_cap = QUOTA[y] * QCAP[k]          # QCAP[k]已是累计上限比例25/50/75/100%
        cum_before = sum(sum(qpay[i['code']][y][j] for j in range(k + 1)) for i in INITIATIVES)
        if cum_before > cum_cap:
            excess = cum_before - cum_cap
            # 找当季拨付额最大的举措承接顺延
            cand = max((i for i in INITIATIVES if qpay[i['code']][y][k] > 0),
                       key=lambda i: qpay[i['code']][y][k])
            move = min(excess, qpay[cand['code']][y][k])
            qpay[cand['code']][y][k] -= move
            if k < 3:
                qpay[cand['code']][y][k + 1] += move
            rephase_log.append((y, k + 1, excess, cand['code'], move))
# 校验每年四个季度拨付合计=当年保障合计
for y in YEARS:
    for i in INITIATIVES:
        assert sum(qpay[i['code']][y]) == funded[i['code']][y], (i['code'], y)
    cum = 0
    for k in range(4):
        cum += sum(qpay[i['code']][y][k] for i in INITIATIVES)
        cap = QUOTA[y] * QCAP[k]
        assert cum <= cap + 1e-6, (y, k, cum, cap)

# =====================================================
# 审批路由（TB-07：单年保障额度>600k董事会）
# =====================================================
def approval(code, y):
    amt = funded[code][y]
    if amt <= 0:
        return '—'
    return '董事会' if amt > APPROVE_THRESH else '战略委员会'

# =====================================================
# 附件01 三年期经营计划与收入目标
# =====================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '分渠道年度目标'
CH = [
    ('AMZ-US', 'Amazon US', 'USD', 2567160, 3400000, 4200000, 5000000),
    ('AMZ-EU', 'Amazon EU（DE/UK合并，EUR口径）', 'EUR', 1565108.45, 2100000, 2700000, 3200000),
    ('DTC', '独立站Shopify（全球USD结算）', 'USD', 1317700, 1900000, 2400000, 2900000),
    ('TT', 'TikTok Shop US/UK（USD等值）', 'USD', 1075640, 1800000, 2300000, 2800000),
    ('ML', 'Mercado Libre墨西哥站', 'MXN', 439820.84, 600000, 700000, 900000),
    ('TM', '天猫国际', 'CNY', 1145119.71, 1300000, 1600000, 1900000),
    ('TMD', '天猫国内旗舰店（2026年新开）', 'CNY', 0, 400000, 500000, 600000),
    ('DY', '抖音+快手内容电商（2026年新开）', 'CNY', 0, 300000, 350000, 400000),
    ('OFF', '线下母婴门店（国内体验店+北美连锁）', 'CNY/USD混合', 0, 200000, 250000, 300000),
]
rows = []
for c in CH:
    rows.append([c[0], c[1], c[2], c[3], c[4], c[5], c[6],
                 'FY2025E确认收入' if c[3] else '2026年新渠道，FY2025E无收入'])
fy25 = sum(c[3] for c in CH)
y26 = sum(c[4] for c in CH); y27 = sum(c[5] for c in CH); y28 = sum(c[6] for c in CH)
rows.append(['合计', '—', 'USD', round(fy25), y26, y27, y28,
             f'2026目标US${y26:,}与董事会批准经营计划一致；2027/2028为中期推演'])
sheet(ws, ['渠道编码', '渠道名称', '结算币种', 'FY2025E收入(USD)', '2026目标(USD)',
           '2027目标(USD)', '2028目标(USD)', '备注'], rows,
      [10, 34, 14, 16, 14, 14, 14, 34],
      '棉朵BloomBaby · 附件01-1 三年期分渠道收入目标（管理口径，USD）',
      notes=['口径说明：①FY2025E=2025-01~10实际+2025-11/12模型估算（沿用既有财务底稿口径）；②2026目标为董事会2025-11-28批准经营计划，2027/2028为中期经营推演非承诺；③TMD/DY/OFF为2026年新开渠道，FY2025E收入为0。'])

ws2 = wb.create_sheet('分季度收入计划')
QW = [0.21, 0.23, 0.25, 0.31]
qrows = []
for c in CH:
    qs = [round(c[4] * w) for w in QW]
    qrows.append([c[0], c[1]] + qs + [sum(qs), '2026年度分季度收入（权重21/23/25/31%）'])
qtot = [sum(round(c[4] * QW[k]) for c in CH) for k in range(4)]
qrows.append(['合计', '—'] + qtot + [sum(qtot), '季度权重合计100%，取整到美元'])
sheet(ws2, ['渠道编码', '渠道名称', 'Q1收入(USD)', 'Q2收入(USD)', 'Q3收入(USD)', 'Q4收入(USD)', '全年合计(USD)', '口径'],
      qrows, [10, 34, 14, 14, 14, 14, 16, 40],
      '棉朵BloomBaby · 附件01-2 2026年度分季度收入计划（USD）',
      notes=['口径说明：①仅列2026编制年度季度收入（拨付计划参考基线）；②2027/2028沿用同一季度权重21/23/25/31%（Q4含双11/黑五/圣诞大促季）。'])

ws3 = wb.create_sheet('损益与编制目标')
pnl = [
    ['FY2025E（实际+估算）', '8,110,549', '45.8', '10.4', '847,069', '120', '基线'],
    ['2026E', '12,000,000', '47', '11', '1,320,000', '140', '董事会批准；净增20人（东南亚6/研发4/国内渠道6/其他4）'],
    ['2027E', '15,000,000', '48', '11.5', '1,725,000', '160', '中期推演；净增20人'],
    ['2028E', '18,000,000', '49', '12', '2,160,000', '180', '中期推演；净增20人'],
]
sheet(ws3, ['年度', '确认收入(USD)', '毛利率%', '净利率%', '净利润(USD)', '年末全职编制(人)', '口径/说明'],
      pnl, [18, 16, 12, 12, 16, 20, 60],
      '棉朵BloomBaby · 附件01-3 三年期损益与编制目标',
      notes=['口径说明：①净利润=确认收入×净利率；②FY2025E为2025-01~10实际+11/12模型估算；③2027/2028为战略与规划部中期推演，非承诺。'])
wb.save(os.path.join(ATT, '附件01_三年期经营计划与收入目标.xlsx'))

# =====================================================
# 附件02 战略举措清单与三年资源需求
# =====================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '举措申报总览'
ov_rows = []
for i in INITIATIVES:
    roi_txt = f"{i['roi']:.2f}"
    ov_rows.append([i['code'], i['name'], i['total_dem'], i['pri'],
                    i['dem']['2026'], i['dem']['2027'], i['dem']['2028'],
                    i['profit'], '按TB-05计算（三年净利÷三年总需求）',
                    '、'.join(f'{d}{v:,}' for d, v in i['dept'].items()),
                    '、'.join(f'{int(q*100)}%' for q in i['q']), i['note']])
sheet(ws,
      ['举措编号', '举措名称', '三年总需求(USD)', '管理层优先级', '2026需求(USD)', '2027需求(USD)',
       '2028需求(USD)', '三年累计增量净利(USD)', '投入产出比', '成本归口明细(USD)', 'Q1~Q4比例', '说明'],
      ov_rows, [9, 40, 14, 12, 13, 13, 13, 18, 22, 60, 18, 44],
      '棉朵BloomBaby · 附件02-1 战略举措申报清单（8项，2026-2028三年期）',
      notes=['口径说明：①三年总需求=该举措2026-2028三个编制年度投入申报额合计；②投入产出比=三年累计增量净利÷三年总需求，保留2位小数，由编制人按TB-05计算；③分年需求=各编制年度申报投入，四舍五入到美元；④成本归口列为三年总需求在各部门的归口金额合计，明细见成本归口明细表；⑤Q1~Q4比例=各季度投入占该举措当年保障额度比例（各年同），四项合计100%；⑥优先级为管理层2025-11战略会预分级。'])

ws2 = wb.create_sheet('成本归口明细')
dept_rows = []
for i in INITIATIVES:
    row = [i['code'], i['name']] + [i['dept'].get(d, 0) for d in DEPTS] + [i['total_dem'], 0]
    dept_rows.append(row)
all_dem = sum(i['total_dem'] for i in INITIATIVES)
dept_rows.append(['合计', '—'] + [sum(i['dept'].get(d, 0) for i in INITIATIVES) for d in DEPTS]
                 + [all_dem, 0])
sheet(ws2, ['举措编号', '举措名称'] + DEPTS + ['合计(USD)', '与总需求差异'],
      dept_rows, [9, 34] + [13] * 7 + [14, 16],
      '棉朵BloomBaby · 附件02-2 举措成本归口明细（USD，三年总需求口径）',
      notes=['口径说明：①成本归口=预算科目归口金额，按举措三年总需求分摊到各部门；②各年保障额度按同一归口结构分摊（TB编制口径）；③"与总需求差异"=三年总需求−归口合计；④机动金不归口部门。'])
wb.save(os.path.join(ATT, '附件02_战略举措清单与三年资源需求.xlsx'))

# =====================================================
# 附件03 组织编制与成本基线
# =====================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '部门编制'
org = [
    ['商品中心', 18, '吴桐', '含新品研发与商品企划'],
    ['供应链中心', 26, '赵鹏', '含海外仓与履约'],
    ['品牌营销中心', 22, '林悦', '含品牌与投放'],
    ['海外运营中心', 34, '陈默', 'Q4大促外包客服+50人(临时)'],
    ['国内渠道中心', 0, '待任命', '2026年新设，承接J3/J4/J5国内渠道举措'],
    ['财务法务部', 12, '周婷', '含合规与多币种结算'],
    ['总部综合', 8, '行政', '含信息化与中台支持'],
    ['合计', 120, '—', '全职编制；外包不计入'],
]
sheet(ws, ['部门', '现有编制(人)', '负责人', '备注'], org, [18, 14, 14, 52],
      '棉朵BloomBaby · 附件03-1 组织编制（截至2025-11-30）',
      notes=['口径说明：①国内渠道中心2026年新设，现有编制0人；②三年期末编制目标180人（2026=140/2027=160/2028=180），净增路径见增量编制计划。'])

ws2 = wb.create_sheet('期间费用结构')
opex = [
    ['人力成本', 52, 1412857.64, 'FY2025E期间费用口径'],
    ['广告与营销投放', 21, 570577.12, 'FY2025E期间费用口径'],
    ['履约与仓储物流', 14, 380384.75, 'FY2025E期间费用口径'],
    ['研发与系统投入', 8, 217362.71, 'FY2025E期间费用口径'],
    ['行政与合规费用', 5, 135851.70, 'FY2025E期间费用口径'],
    ['期间费用合计', 100, 2717033.92, 'FY2025E确认收入的33.5%'],
    ['FY2025E确认收入', '—', 8110549, '2025-01~12，其中11/12月为模型估算'],
    ['FY2025E净利润', '—', 847069.20, '净利率10.4%'],
]
sheet(ws2, ['费用科目', '占期间费用比重%', 'FY2025E金额(USD)', '说明'], opex,
      [16, 20, 18, 40],
      '棉朵BloomBaby · 附件03-2 FY2025E期间费用结构（管理口径，USD）',
      notes=['口径说明：①期间费用=FY2025E收入×33.5%既定费率口径；②本表为日常运营费用基线，战略专项预算另行列支，不得挤占；③三年期增量人力成本含于各举措归口，不在本表。'])

ws3 = wb.create_sheet('增量编制计划')
head = [
    [1, 'J1东南亚/海外运营', '泰国运营×2/越南运营×2/跨境供应链×1/本地化运营×1', 6, 26000, 156000, '2026年激活'],
    [2, 'J6新品研发', '产品经理/结构工程师/打样跟进', 4, 30000, 120000, '2026年激活'],
    [3, 'J3/J4/J5国内渠道', '抖快运营/直播间/门店督导/DTC运营', 8, 26000, 208000, '国内渠道中心2026年新设，编制随举措激活'],
    [4, 'J2中台/合规', '数据工程师/合规专员', 2, 28000, 56000, '2026年激活'],
    ['小计', '—', '—', 20, '—', 540000, '2026年末编制120→140人'],
    [5, '三年滚动', '按年度经营计划滚动编制', 20, 26000, 520000, '2027/2028各净增20人，随年度预算滚动核定'],
]
sheet(ws3, ['序号', '归口举措', '岗位方向', '净增人数', '人均综合成本(USD/年)', '首年人力成本(USD)', '说明'],
      head, [6, 20, 46, 10, 20, 18, 44],
      '棉朵BloomBaby · 附件03-3 三年期增量编制计划（USD）',
      notes=['口径说明：①2026年净增20人对应140人年末目标；②2027/2028各净增20人至160/180人，随年度编制滚动核定；③人力成本为预算科目参考，不替代举措归口金额。'])
wb.save(os.path.join(ATT, '附件03_组织编制与成本基线.xlsx'))

# =====================================================
# 附件04 三年期预算编制规则 TB-01~10
# =====================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '预算编制规则'
rules = [
    ['TB-01', '三年期总预算与资金来源',
     f'2026-2028三年期战略资源预算总额=US${TOTAL_BUDGET:,}，=三个编制年度各US$4,200,000（沿用年度战略专项预算上限口径）；资金来源=B轮战略专项额度US$9,000,000（B轮US$30M中市场20%US$6,000,000+战略储备金10%US$3,000,000，2026Q1交割后三年分期到位）+经营现金流配套US$3,600,000（财务部测算三年可用配套现金上限）；B轮产品30%与供应链40%用途由专项工作组单独编报，不在本预算包内',
     '附件05资金决议'],
    ['TB-02', '机动金底线',
     '每一编制年度机动金≥该年度额度10%=US$420,000，单独列支不分配给任何举措；三年机动金底线合计US$1,260,000；机动金动用须CEO+CFO联签',
     '保底条款'],
    ['TB-03', '分年可分配额度',
     '各编制年度可分配额度=年度额度−机动金底线=US$4,200,000−US$420,000=US$3,780,000；分配后若有剩余额度，自动并入当年机动金',
     'TB-01/02联动'],
    ['TB-04', '举措优先级与保障顺序',
     '按编制年度独立执行：P0举措当年需求全额保障；P1举措按投入产出比降序，剩余额度≥单项当年需求时全额保障，不足则该项当年需求顺延（不部分保障）；P2举措仅在当年全部P1获全额保障且剩余额度≥单项当年需求50%时按50%上限保障，否则当年需求顺延',
     '确定性分配算法'],
    ['TB-05', '投入产出比口径',
     '投入产出比=三年累计增量净利÷三年总需求（申报值）；三年累计增量净利与三年总需求取自附件02申报值；同优先级内按该比值降序',
     '排序键定义'],
    ['TB-06', '人力科目与编制联动',
     '举措成本归口为预算科目（含人力/外部/履约/认证全部投入）；其中人力部分须与附件03增量编制计划匹配——国内渠道中心2026年新设，其归口举措（J3/J4/J5）2026年人力按新设编制核定；编制未激活年度的人力成本顺延至激活年度',
     '编制联动'],
    ['TB-07', '审批权限',
     '单项举措单一编制年度保障额度>US$600,000须提交董事会批准；US$600,000及以下由战略委员会批准；顺延需求不占用当年审批额度，列入下一编制年度滚动评审或追加申请',
     '分级授权'],
    ['TB-08', '分季度拨付上限',
     '各编制年度内累计拨付≤年度额度对应比例：Q1≤25%、Q2≤50%、Q3≤75%、Q4≤100%；各举措按附件02分季度比例执行，机动金不纳入拨付；任一季度累计拨付超上限的，超出部分自当季拨付额最大的单项举措顺延至下一季度（该举措季内总额不变，Q4超限顺延至次年Q1并重报）',
     '现金流管理'],
    ['TB-09', '预算调整',
     '单项举措单一编制年度保障额度调增>10%或年度额度总额调增>5%须重新履行TB-07审批；调减不需审批但须报战略委员会备案',
     '变更控制'],
    ['TB-10', '未分配额度与顺延处理',
     '各编制年度分配完成后仍有剩余额度的，并入当年机动金；机动金最终余额=机动金底线+未分配余额，须在编制方案中单独列示；顺延需求不自动并入次年申报总需求，须由举措责任部门重新申报或纳入滚动评审',
     '余量归集+顺延口径'],
]
sheet(ws, ['规则编号', '规则名称', '规则内容', '关联条款'], rules,
      [9, 20, 110, 18],
      '棉朵BloomBaby · 2026-2028三年期战略资源预算编制规则 TB-01~10（2025-11-28董事会批准）',
      notes=['说明：①本规则集为三年期战略专项预算分年度编制的唯一判定依据；②执行顺序=TB-01确定总额→TB-02/03确定各年可分配额度→TB-04/05按优先级与ROI分年度分配→TB-10归集余量→TB-07确定审批路径→TB-06/08/09为约束校验；③编制年度=自然年2026/2027/2028。'])
wb.save(os.path.join(ATT, '附件04_三年期预算编制规则与审批权限.xlsx'))

# =====================================================
# 附件05 资金来源与现金约束
# =====================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '资金决议'
fund = [
    ['三年期战略资源预算总额', 12600000, '三个编制年度各US$4,200,000'],
    ['其中：B轮战略专项额度', 9000000, 'B轮US$30M中市场20%US$6,000,000+战略储备金10%US$3,000,000；2026Q1交割后三年分期'],
    ['其中：经营现金流配套', 3600000, '财务部测算2026-2028三年可用战略配套现金上限'],
    ['机动金底线合计(10%/年)', 1260000, 'TB-02：每年US$420,000×3'],
    ['可分配额度合计', 11340000, '总额−机动金底线=US$3,780,000×3'],
    ['B轮融资总额', 30000000, '2026Q1计划交割，领投方独家谈判中'],
    ['B轮投后估值', 180000000, '—'],
]
sheet(ws, ['项目', '金额(USD)', '说明'], fund, [30, 16, 80],
      '棉朵BloomBaby · 附件05-1 三年期战略专项预算资金决议',
      notes=['口径说明：①B轮资金2026Q1交割，战略专项预算跨2026-2028三个编制年度使用；②经营现金流配套=财务部基于三年累计净利润US$5,210,000与营运资金需求测算的可用配套现金上限，非承诺额度；③战略专项预算与日常运营预算分账管理。'])

ws2 = wb.create_sheet('现金与营运约束')
cash = [
    ['2025-11-30货币资金余额(USD)', 5610000, '银行存款+第三方支付备付金，不含受限资金'],
    ['2026-2028E累计净利润(USD)', 5210000, '1,320,000+1,725,000+2,160,000'],
    ['Q4大促备货资金需求(USD/年)', 900000, '双11/黑五/圣诞备货高峰，财务部测算'],
    ['最低现金安全线(USD)', 2500000, '覆盖3个月期间费用+应急'],
    ['结论性约束', '战略专项拨付不得导致现金余额跌破安全线', '财务部月度监控；B轮交割前拨付以自有现金+年度配套安排'],
]
sheet(ws2, ['项目', '数值', '说明'], cash, [34, 18, 80],
      '棉朵BloomBaby · 附件05-2 现金与营运资金约束',
      notes=['口径说明：①现金余额为2025-11-30快照；②安全线=3个月期间费用上浮含应急缓冲；③B轮交割前（2026Q1前）战略拨付以自有现金安排，交割后按资金决议分期。'])
wb.save(os.path.join(ATT, '附件05_资金来源与现金约束.xlsx'))

# =====================================================
# 交付物《2026-2028三年期战略资源预算编制方案》
# =====================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '预算编制总览'
ov = [
    ['三年期战略资源预算总额', TOTAL_BUDGET, 100, '三个编制年度各US$4,200,000（TB-01）'],
    ['其中：2026编制年度额度', QUOTA['2026'], round(QUOTA['2026'] / TOTAL_BUDGET * 100, 1), ''],
    ['其中：2027编制年度额度', QUOTA['2027'], round(QUOTA['2027'] / TOTAL_BUDGET * 100, 1), ''],
    ['其中：2028编制年度额度', QUOTA['2028'], round(QUOTA['2028'] / TOTAL_BUDGET * 100, 1), ''],
    ['机动金底线合计(TB-02)', sum(RESERVE_FLOOR.values()), 10, '每年US$420,000，单独列支不分配'],
    ['可分配额度合计(TB-03)', sum(ALLOC.values()), 90, '每年US$3,780,000'],
    ['举措实际分配合计', TOTAL_ALLOCATED, round(TOTAL_ALLOCATED / TOTAL_BUDGET * 100, 1), 'J1/J2/J3三年全额，J4-J6顺延2026年度需求，J7/J8按50%上限'],
    ['机动金最终余额(TB-10)', TOTAL_RESERVE, round(TOTAL_RESERVE / TOTAL_BUDGET * 100, 1), '底线1,260,000+未分配1,790,000'],
    ['校验', '—', '—', f'分配{TOTAL_ALLOCATED:,}+机动金{TOTAL_RESERVE:,}=总额{TOTAL_BUDGET:,}'],
]
sheet(ws, ['项目', '金额(USD)', '占比%', '说明'], ov, [34, 16, 10, 80],
      '棉朵BloomBaby · 2026-2028三年期战略资源预算编制方案（基准日2025-12-01）',
      notes=['口径：①金额USD；②占比分母=三年期战略总预算US$12,600,000；③编制规则TB-01~10见附件04。'])

# 分年汇总块（同表下方追加）
r = ws.max_row + 2
ws.cell(r, 1, '分年编制汇总（USD）').font = openpyxl.styles.Font(bold=True, size=11)
r += 1
hdr = r
for j, h in enumerate(['编制年度', '年度额度', '机动金底线', '可分配额度', '举措实际分配', '机动金最终余额', '分配率%'], 1):
    ws.cell(hdr, j, h)
style_header(ws, hdr, 7)
r += 1
for y in YEARS:
    d = alloc_detail[y]
    vals = [YEAR_LABEL[y], QUOTA[y], RESERVE_FLOOR[y], ALLOC[y], d['allocated'], d['reserve_final'],
            round(d['allocated'] / QUOTA[y] * 100, 1)]
    for j, v in enumerate(vals, 1): ws.cell(r, j, v)
    r += 1
autowidth(ws, [20, 16, 16, 16, 16, 20, 12])

ws2 = wb.create_sheet('举措分配明细')
det_rows = []
for i in INITIATIVES:
    cells = []
    for y in YEARS:
        f = funded[i['code']][y]
        st = status[i['code']][y]
        ap = approval(i['code'], y)
        if f > 0:
            cells.append(f"{i['dem'][y]:,}→{f:,}｜{st}｜{ap}")
        else:
            cells.append(f"{i['dem'][y]:,}→0｜{st}｜—")
    det_rows.append([i['code'], i['name'], i['pri'],
                     f"{i['total_dem']:,}", f"{i['profit']:,}", f"{i['roi']:.2f}"] + cells)
sheet(ws2, ['举措编号', '举措名称', '优先级', '三年总需求(USD)', '三年累计增量净利(USD)', '投入产出比',
            '2026需求→保障｜状态｜审批', '2027需求→保障｜状态｜审批', '2028需求→保障｜状态｜审批'],
      det_rows, [9, 40, 8, 15, 20, 10, 34, 34, 34],
      '棉朵BloomBaby · 战略举措分年度预算编制明细（USD）',
      notes=['口径：①投入产出比=三年累计增量净利÷三年总需求（TB-05）；②P1按ROI降序=J3(2.77)>J4(2.40)>J5(2.10)>J6(1.95)；③"需求→保障"=当年申报需求→编制保障额度；④审批按TB-07单年保障额度>US$600k董事会；⑤顺延=该年度需求顺延至下一编制年度滚动评审/追加申请（TB-10不自动并入次年申报）。'])

ws3 = wb.create_sheet('部门预算归口汇总')
dept_rows = []
for d in DEPTS:
    row = [d]
    for y in YEARS:
        amt = sum(funded[i['code']][y] * (i['dept'].get(d, 0) / i['total_dem']) for i in INITIATIVES)
        row.append(round(amt))
    row.append(sum(row[1:]))
    dept_rows.append(row)
dept_rows.append(['合计'] + [sum(funded[i['code']][y] for i in INITIATIVES) for y in YEARS] + [TOTAL_ALLOCATED])
sheet(ws3, ['预算归口部门', '2026归口(USD)', '2027归口(USD)', '2028归口(USD)', '三年合计(USD)'],
      dept_rows, [20, 16, 16, 16, 16],
      '棉朵BloomBaby · 已保障举措部门预算归口汇总（USD）',
      notes=['口径：①归口金额=当年保障额度×举措三年归口结构占比；②机动金单独列支不归口部门；③部门归口≠部门年度预算上限，仅为战略专项归口参考。'])

ws4 = wb.create_sheet('分季度拨付计划')
# 三个年度分块
r = 1
ws4.cell(1, 1, '棉朵BloomBaby · 2026-2028分季度拨付计划（USD，12个拨付期）').font = openpyxl.styles.Font(bold=True, size=12)
r = 2
ws4.cell(r, 1, '口径：①各举措季度拨付=当年保障额度×附件02分季度比例，经TB-08上限校验顺延调整；②机动金不纳入拨付；③顺延举措当年拨付为0；④Q1~Q4为各编制年度内季度。').font = openpyxl.styles.Font(italic=True, size=9, color='555555')
r += 2
for y in YEARS:
    ws4.cell(r, 1, f'{YEAR_LABEL[y]}（年度额度US${QUOTA[y]:,}，拨付上限累计25/50/75/100%）').font = openpyxl.styles.Font(bold=True, size=11)
    r += 1
    hdr = r
    for j, h in enumerate(['举措编号', '举措名称', 'Q1拨付(USD)', 'Q2拨付(USD)', 'Q3拨付(USD)', 'Q4拨付(USD)', '合计(USD)'], 1):
        ws4.cell(hdr, j, h)
    style_header(ws4, hdr, 7)
    r += 1
    qstart = r
    for i in INITIATIVES:
        if funded[i['code']][y] <= 0:
            continue
        vals = [i['code'], i['name']] + qpay[i['code']][y] + [sum(qpay[i['code']][y])]
        for j, v in enumerate(vals, 1): ws4.cell(r, j, v)
        r += 1
    for j, v in enumerate(['合计', '—'] + [sum(qpay[i['code']][y][k] for i in INITIATIVES) for k in range(4)] +
                          [alloc_detail[y]['allocated']], 1):
        ws4.cell(r, j, v)
    r += 1
    cum = 0
    for k in range(4):
        cum += sum(qpay[i['code']][y][k] for i in INITIATIVES)
        cap = QUOTA[y] * QCAP[k]
        ws4.cell(r, 1, f'Q{k+1}累计拨付')
        ws4.cell(r, 2, f'{cum:,}')
        ws4.cell(r, 3, f'上限{int(QCAP[k]*100)}%=US${cap:,}')
        ws4.cell(r, 4, '通过' if cum <= cap else '超限')
        r += 1
    r += 1
autowidth(ws4, [10, 40, 14, 14, 14, 14, 14])
wrap_all(ws4, min_row=1)

ws5 = wb.create_sheet('审批路由与建议')
ap_rows = []
for i in INITIATIVES:
    for y in YEARS:
        f = funded[i['code']][y]
        if f <= 0:
            continue
        ap_rows.append([f'{i["code"]} {i["name"][:18]}…', y, f'{f:,}', approval(i['code'], y), status[i['code']][y]])
defer_rows = [[d[0], d[1], f'{d[2]:,}', d[3]] for d in defer_list]
sheet(ws5, ['事项', '编制年度', '保障额度(USD)', '审批路径', '状态/说明'], ap_rows,
      [34, 12, 16, 14, 22],
      '棉朵BloomBaby · 审批路由（TB-07：单年保障额度>US$600k董事会）',
      notes=['口径：①审批按单项举措单一编制年度保障额度分级；②顺延需求不占用当年审批额度，列入滚动评审/追加申请。'])
r = ws5.max_row + 2
ws5.cell(r, 1, '顺延需求清单（TB-10：不自动并入次年申报）').font = openpyxl.styles.Font(bold=True, size=11)
r += 1
for j, h in enumerate(['举措编号', '编制年度', '顺延需求(USD)', '顺延原因'], 1):
    ws5.cell(r, j, h)
style_header(ws5, r, 4)
r += 1
for d in defer_rows:
    for j, v in enumerate(d, 1): ws5.cell(r, j, v)
    r += 1
r += 1
ws5.cell(r, 1, '管理建议').font = openpyxl.styles.Font(bold=True, size=11)
r += 1
suggest = [
    '①2026编制年度P1三项（J4/J5/J6合计US$2,100,000）因剩余额度不足全部顺延，建议管理层三选一决策——追加战略预算/将J1东南亚分两年实施释放额度/接受顺延并列入2027滚动评审优先保障；',
    f'②2028编制年度需求不足产生未分配US${alloc_detail["2028"]["rem_after"]:,}（并入机动金），建议将2026顺延的J4/J5/J6需求按TB-09追加程序排入2028编制周期；',
    '③P2两项按规则仅获50%上限保障，三年口径未保障差额US$1,050,000（J7差US$625,000、J8差US$425,000），建议列入2029滚动评审；',
    '④机动金最终余额US$3,050,000（占总额24.2%）高于底线US$1,260,000，建议2026H1保留应急与大促专项不预分配，2027/2028结余部分可作为顺延需求追加申请的配套资金。',
]
for s in suggest:
    ws5.cell(r, 1, s)
    r += 1

ws6 = wb.create_sheet('口径说明')
notes_txt = [
    '1. 核验基准日2025-12-01；财务数据截至2025-11-30（FY2025E=2025-01~10实际+11/12模型估算，沿用既有财务底稿口径）。',
    '2. 三年期战略资源预算总额US$12,600,000=三个编制年度各US$4,200,000；资金来源=B轮战略专项US$9,000,000+经营现金流配套US$3,600,000。',
    '3. 各年机动金底线US$420,000（年度额度10%）；可分配额度US$3,780,000/年。',
    '4. 分配结果：2026年P0两项+P1首位J3全额（US$3,300,000），J4/J5/J6顺延、P2顺延；2027年全部P0/P1全额+P2各获50%（US$3,750,000）；2028年同2027口径（US$2,500,000）。',
    '5. 机动金最终余额：2026=US$900,000、2027=US$450,000、2028=US$1,700,000，三年合计US$3,050,000；分配合计US$9,550,000+机动金US$3,050,000=总额US$12,600,000。',
    '6. 分季度拨付：2026Q1申报US$1,110,000超25%上限US$60,000，按TB-08自最大拨付举措J1顺延至Q2（J1：Q1 900,000→840,000、Q2 360,000→420,000），调整后各季累计均在上限内；2027/2028各季累计均在上限内。',
    '7. 审批：单年保障额度>US$600,000须董事会批准（J1-2026 US$1,800,000、J3-2026 US$900,000、J1-2027 US$900,000、J3-2027 US$650,000）；US$600,000及以下由战略委员会批准（含J2-2026恰为US$600,000边界项）；顺延需求列入滚动评审/追加申请。',
    '8. 顺延需求合计：2026年US$2,700,000（P1三项US$2,100,000+P2两项US$600,000）、2027年US$0、2028年P2按50%上限差额不属于顺延而属规则不保障部分。',
]
for n in notes_txt:
    ws6.cell(ws6.max_row + 1, 1, n)
wb.save(os.path.join(DEL, '2026-2028三年期战略资源预算编制方案.xlsx'))

# =====================================================
# stats.json
# =====================================================
stats = dict(
    budget=dict(total=TOTAL_BUDGET, per_year={y: QUOTA[y] for y in YEARS},
                reserve_floor_per_year={y: RESERVE_FLOOR[y] for y in YEARS},
                allocatable_per_year={y: ALLOC[y] for y in YEARS},
                funding=dict(b_round_special=9_000_000, cash_flow=3_600_000)),
    initiatives=[dict(code=i['code'], name=i['name'], pri=i['pri'],
                      demands=i['dem'], total_dem=i['total_dem'], profit=i['profit'],
                      roi=round(i['roi'], 4), q=i['q'],
                      funded={y: funded[i['code']][y] for y in YEARS},
                      status={y: status[i['code']][y] for y in YEARS})
                 for i in INITIATIVES],
    p1_roi_order=[i['code'] for i in P1],
    allocation={y: dict(allocated=alloc_detail[y]['allocated'],
                        reserve_final=alloc_detail[y]['reserve_final'],
                        rem_after=alloc_detail[y]['rem_after'],
                        p1_all_full=alloc_detail[y]['p1_all_full']) for y in YEARS},
    totals=dict(allocated=TOTAL_ALLOCATED, reserve_final=TOTAL_RESERVE),
    deferred=[dict(code=d[0], year=d[1], demand=d[2], reason=d[3]) for d in defer_list],
    deferred_by_year={y: sum(d[2] for d in defer_list if d[1] == y) for y in YEARS},
    p2_shortfall={i['code']: {y: i['dem'][y] - funded[i['code']][y] for y in YEARS} for i in P2},
    quarterly={y: dict(
        items={i['code']: qpay[i['code']][y] for i in INITIATIVES if funded[i['code']][y] > 0},
        totals=[sum(qpay[i['code']][y][k] for i in INITIATIVES) for k in range(4)],
        cumulative=[sum(sum(qpay[i['code']][y][j] for j in range(k + 1)) for i in INITIATIVES) for k in range(4)],
        caps=[QUOTA[y] * QCAP[k] for k in range(4)]) for y in YEARS},
    rephase=rephase_log,
    dept_alloc={y: {d: sum(round(funded[i['code']][y] * (i['dept'].get(d, 0) / i['total_dem'])) for i in INITIATIVES)
                    for d in DEPTS} for y in YEARS},
    approval_board=[f"{i['code']}-{y}" for i in INITIATIVES for y in YEARS
                    if funded[i['code']][y] > APPROVE_THRESH],
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('TOTAL_BUDGET', TOTAL_BUDGET, 'ALLOCATED', TOTAL_ALLOCATED, 'RESERVE', TOTAL_RESERVE)
for y in YEARS:
    print(y, 'allocated', alloc_detail[y]['allocated'], 'reserve', alloc_detail[y]['reserve_final'],
          'rem_after', alloc_detail[y]['rem_after'], 'p1_all_full', alloc_detail[y]['p1_all_full'])
print('deferred_by_year', stats['deferred_by_year'])
print('rephase', rephase_log)
print('board items', stats['approval_board'])
print('dept 2026', stats['dept_alloc']['2026'])
print('dept 2027', stats['dept_alloc']['2027'])
print('dept 2028', stats['dept_alloc']['2028'])
for f in sorted(os.listdir(ATT)): print(' att:', f)
for f in sorted(os.listdir(DEL)): print(' del:', f)
