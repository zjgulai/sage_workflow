#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056591900774163 · 销售与运营计划工作流/汇总供应能力计划
场景：2026-01-05 年货节启动前，计划组提交2026H1(1-3月)分SKU分渠道需求预测，
含3个新品上市（GF-01年货礼盒/SG-01开学文具/ SP-01防晒霜）。供应链中心须按
AP-01~09汇总供应能力（期初现货+分月在途+分月剩余产能），输出《2026H1供应能力计划汇总》。
春节停工2026-02-10~02-23已在产能表折减。生成 attachments(6份)+deliverables+derived.json。
"""
import json, os, sys, math
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave36_common as W
import wave42_common as W42
import openpyxl
from openpyxl.styles import Font, PatternFill

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)
style_sheet = W.style_sheet
ECON = W42.SKU_ECON

ASOF = '2026-01-05'
H1_END = '2026-03-31'
M_END = {'2026-01': '2026-01-31', '2026-02': '2026-02-28', '2026-03': '2026-03-31'}
MONTHS = ['2026-01', '2026-02', '2026-03']
MLABEL = {'2026-01': '2026年1月', '2026-02': '2026年2月', '2026-03': '2026年3月'}

CHANNELS = ['Amazon US', 'Amazon DE', 'Amazon UK', 'TikTok Shop US', 'Shopify US', 'MercadoLibre MX']

# ============ SKU 主数据 ============
# sku, name, cat1, jan, feb, mar, stock(期初现货), 在途[(qty,eta,wh)], cap(jan,feb,mar), moq, supplier, lifecycle, cost, price
# 新品 stock=0；产能为"剩余可交付产能"（已扣春节停工）
NEW_INFO = {
 'GF-01': dict(name='年货亲子礼盒', cat='家居', launch='2026-01-15', 首月='2026-01', cost=18.0, price=59.9, weight=1.2),
 'SG-01': dict(name='开学季文具套装', cat='玩具', launch='2026-02-15', 首月='2026-02', cost=9.5, price=34.9, weight=0.6),
 'SP-01': dict(name='婴儿防晒霜SPF50', cat='洗护', launch='2026-03-01', 首月='2026-03', cost=4.5, price=16.9, weight=0.25),
}

# 存量SKU：需求(1/2/3月)、在途批次、产能、MOQ、供应商
EXIST = [
 # sku, jan, feb, mar, transit[(qty,eta,wh)], cap(jan,feb,mar), moq, supplier
 ('NB-DB01', 500, 430, 430, [(200,'2026-01-18','FBA美西')], (1200,800,1200), 500, '福建恒安消费品'),
 ('NB-DB02', 500, 950, 950, [(600,'2026-01-16','FBA美西'),(400,'2026-02-18','FBA欧洲')], (800,400,800), 500, '福建恒安消费品'),
 ('NB-Pull', 1250, 1150, 1150, [(500,'2026-01-20','FBA美西'),(300,'2026-02-22','FBA欧洲'),(200,'2026-03-10','FBA美西')], (700,400,600), 500, '福建恒安消费品'),
 ('FW-80',    350, 320, 320, [], (400,200,400), 200, '绍兴卫材科技'),
 ('BF-150',   1050, 950, 950, [(500,'2026-01-22','FBA美西'),(400,'2026-02-25','FBA欧洲'),(300,'2026-03-12','FBA美西')], (700,400,700), 200, '台州贝亲代工厂'),
 ('BF-250',   1300, 1150, 1150, [(600,'2026-01-19','FBA美西'),(400,'2026-02-24','FBA欧洲'),(300,'2026-03-15','FBA美西')], (900,500,900), 200, '台州贝亲代工厂'),
 ('FM-02',    850, 1050, 1000, [(600,'2026-01-21','FBA美西'),(450,'2026-02-26','FBA欧洲'),(400,'2026-03-14','FBA美西')], (500,300,600), 50, '中山小熊电器'),
 ('SC-250',   1250, 1150, 1150, [(300,'2026-01-25','FBA美西'),(250,'2026-02-27','FBA欧洲'),(200,'2026-03-18','FBA美西')], (700,400,800), 200, '义乌塑业'),
 ('BS-4P',    500, 400, 400, [(100,'2026-01-28','FBA美西')], (500,300,500), 100, '南通家纺集团'),
 ('CM-90',    1500, 1400, 1400, [(300,'2026-01-28','FBA美西'),(250,'2026-02-28','FBA欧洲'),(250,'2026-03-20','FBA美西')], (1000,500,1000), 50, '南通家纺集团'),
 ('BS-300',   1800, 1700, 1700, [(700,'2026-01-23','FBA美西'),(500,'2026-02-25','FBA欧洲'),(400,'2026-03-16','FBA美西')], (1600,1000,1600), 300, '广州立白日化'),
 ('TK-100',   1300, 1200, 1300, [(300,'2026-01-24','FBA美西'),(400,'2026-03-22','FBA美西')], (800,0,1000), 200, '汕头澄海玩具城'),
]
# 新品：需求、在途、产能
NEW = [
 ('GF-01', 800, 1200, 900, [(600,'2026-01-20','FBA美西'),(400,'2026-02-15','FBA欧洲')], (500,600,700), 100, '南通家纺集团'),
 ('SG-01', 0, 600, 1400, [(350,'2026-02-18','FBA美西'),(300,'2026-03-10','FBA欧洲')], (200,300,800), 100, '汕头澄海玩具城'),
 ('SP-01', 0, 0, 1100, [(400,'2026-03-05','FBA美西')], (0,200,500), 100, '广州立白日化'),
]

CAT_SHARE = {
 '消耗品': {'Amazon US':0.30,'Amazon DE':0.15,'Amazon UK':0.12,'TikTok Shop US':0.13,'Shopify US':0.15,'MercadoLibre MX':0.15},
 '喂养':   {'Amazon US':0.32,'Amazon DE':0.15,'Amazon UK':0.12,'TikTok Shop US':0.10,'Shopify US':0.18,'MercadoLibre MX':0.13},
 '家居':   {'Amazon US':0.35,'Amazon DE':0.18,'Amazon UK':0.14,'TikTok Shop US':0.06,'Shopify US':0.17,'MercadoLibre MX':0.10},
 '洗护':   {'Amazon US':0.30,'Amazon DE':0.16,'Amazon UK':0.13,'TikTok Shop US':0.12,'Shopify US':0.14,'MercadoLibre MX':0.15},
 '玩具':   {'Amazon US':0.30,'Amazon DE':0.15,'Amazon UK':0.12,'TikTok Shop US':0.18,'Shopify US':0.10,'MercadoLibre MX':0.15},
}

def build_rows():
    rows = []
    for sku, jan, feb, mar, tr, cap, moq, sup in EXIST:
        e = ECON[sku]
        stock = e['hz'] + e['fba_us'] + e['fba_eu'] + e['mx']
        rows.append(dict(sku=sku, name=e['name'], cat=e['cat1'], lifecycle=e['lifecycle'],
                         dem={'2026-01': jan, '2026-02': feb, '2026-03': mar},
                         stock=stock, transit=tr, cap=cap, moq=moq, sup=sup,
                         is_new=False, launch='', cost=e['cost'], price=e['price']))
    for sku, jan, feb, mar, tr, cap, moq, sup in NEW:
        ni = NEW_INFO[sku]
        rows.append(dict(sku=sku, name=ni['name'], cat=ni['cat'], lifecycle='新品',
                         dem={'2026-01': jan, '2026-02': feb, '2026-03': mar},
                         stock=0, transit=tr, cap=cap, moq=moq, sup=sup,
                         is_new=True, launch=ni['launch'], cost=ni['cost'], price=ni['price']))
    return rows

ROWS = build_rows()

def transit_in_month(tr, m):
    return sum(q for q, eta, wh in tr if eta[:7] == m)

def compute(r):
    """月度滚动 + H1汇总"""
    roll = 0  # 期末滚存结转（仅正值）
    monthly = []
    # 1月池 = 期初现货 + 1月在途
    pool = r['stock'] + transit_in_month(r['transit'], '2026-01')
    for m in MONTHS:
        dem = r['dem'][m]
        if m != '2026-01':
            pool = roll + transit_in_month(r['transit'], m)
        gap = max(0, dem - pool)
        roll = max(0, pool - dem)
        monthly.append(dict(month=m, pool=pool, dem=dem, gap=gap, roll=roll))
    h1_dem = sum(r['dem'][m] for m in MONTHS)
    h1_supply = r['stock'] + sum(q for q, eta, wh in r['transit'] if eta <= H1_END)
    h1_transit = h1_supply - r['stock']
    cov = h1_supply / h1_dem if h1_dem else 0
    if cov >= 1.5: grade = '超配'
    elif cov >= 1.0: grade = '满足'
    elif cov >= 0.85: grade = '预警'
    else: grade = '缺口'
    raw_gap = max(0, h1_dem - h1_supply)
    moq_round = math.ceil(raw_gap / r['moq']) * r['moq'] if raw_gap > 0 else 0
    cap_h1 = sum(r['cap'])
    cap_floor = (cap_h1 // r['moq']) * r['moq']
    if grade in ('预警', '缺口'):
        if raw_gap > cap_h1:
            # 产能硬缺口：给产能上限（MOQ向下取整），标记受限（AP-06）
            suggest = cap_floor; cap_flag = '产能受限'
        elif moq_round <= cap_h1:
            suggest = moq_round; cap_flag = ''
        else:
            # 产能够但MOQ取整值超产能：取产能下取整
            suggest = cap_floor; cap_flag = ''
    else:
        suggest = 0; cap_flag = ''
    moq_surplus = max(0, suggest - raw_gap) if suggest > 0 else 0
    after_cov = (h1_supply + suggest) / h1_dem if h1_dem else 0
    # 新品铺货上限（AP-05）：上市当月 计划供给=现货+当月在途+当月产能 ≤ 当月需求×1.2
    launch_flag = ''; launch_cap = 0; launch_supply = 0; launch_excess = 0
    if r['is_new']:
        lm = r['launch'][:7]
        lm_dem = r['dem'].get(lm, 0)
        launch_supply = r['stock'] + transit_in_month(r['transit'], lm) + r['cap'][MONTHS.index(lm)]
        launch_cap = lm_dem * 1.2
        if launch_supply > launch_cap:
            launch_flag = '铺货超限'
            launch_excess = launch_supply - launch_cap
    return dict(monthly=monthly, h1_dem=h1_dem, h1_supply=h1_supply, h1_transit=h1_transit,
                cov=round(cov, 4), grade=grade, raw_gap=raw_gap, moq=r['moq'], cap_h1=cap_h1,
                cap_m=r['cap'], moq_round=moq_round, suggest=suggest, cap_flag=cap_flag,
                moq_surplus=moq_surplus, after_cov=round(after_cov, 4),
                launch_flag=launch_flag, launch_cap=launch_cap, launch_supply=launch_supply,
                launch_excess=launch_excess)

for r in ROWS:
    r.update(compute(r))

# ============ 附件01 需求预测 ============
def build_demand():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'H1需求预测'
    hdr = ['SKU编码','商品名称','一级类目','生命周期','月份'] + CHANNELS + ['合计(件)']
    data = []
    for r in ROWS:
        share = CAT_SHARE[r['cat']]
        for m in MONTHS:
            total = r['dem'][m]
            vals = []; acc = 0
            for i, ch in enumerate(CHANNELS):
                if i == len(CHANNELS) - 1:
                    v = total - acc
                else:
                    v = round(total * share[ch]); acc += v
                vals.append(v)
            data.append([r['sku'], r['name'], r['cat'], r['lifecycle'], MLABEL[m]] + vals + [sum(vals)])
    style_sheet(ws, hdr, data, [10,20,9,10,10] + [11]*6 + [10],
                '棉朵BloomBaby · 2026H1分SKU分渠道需求预测（2026-01~03，件）',
                notes=['合计列=六渠道之和；渠道份额按一级类目口径；新品上市当月需求为半月口径（上市日起算）。'])
    wb.save(f'{ATT}/附件01_2026H1分SKU月度需求预测.xlsx')

# ============ 附件02 库存快照 ============
def build_stock():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '期初库存'
    hdr = ['SKU编码','商品名称','杭州仓(件)','FBA美西(件)','FBA欧洲(件)','墨西哥海外仓(件)','期初现货合计(件)','库龄>180天占比','生命周期']
    data = []
    for r in ROWS:
        if r['is_new']:
            data.append([r['sku'], r['name'], 0, 0, 0, 0, 0, 0, r['lifecycle']])
        else:
            e = ECON[r['sku']]
            data.append([r['sku'], r['name'], e['hz'], e['fba_us'], e['fba_eu'], e['mx'], r['stock'], e['age180'], r['lifecycle']])
    style_sheet(ws, hdr, data, [10,20,11,11,11,14,14,14,10],
                '棉朵BloomBaby · 2026-01-01分仓库存快照（件）',
                notes=['期初现货合计=四仓之和；新品SKU期初现货为0（尚未铺货）。'])
    wb.save(f'{ATT}/附件02_2026-01-01分仓库存快照.xlsx')

# ============ 附件03 在途PO台账 ============
def build_transit():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '在途PO台账'
    hdr = ['PO编号','SKU编码','商品名称','在途数量(件)','预计到仓日','目的仓','状态']
    data = []; po = 0
    for r in ROWS:
        for q, eta, wh in r['transit']:
            po += 1
            data.append([f'PO-2026-{5100+po}', r['sku'], r['name'], q, eta, wh, '在途'])
    style_sheet(ws, hdr, data, [14,10,20,12,12,14,8],
                '棉朵BloomBaby · 在途采购订单台账（2026-01-05，件）',
                notes=['预计到仓日=发货+运输+清关+收货全链路估算；ETA>2026-03-31的批次不计入H1供给（AP-02）。'])
    wb.save(f'{ATT}/附件03_在途采购订单台账.xlsx')

# ============ 附件04 供应商产能与生产日历 ============
def build_capacity():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '产能与生产日历'
    hdr = ['SKU编码','商品名称','供应商','1月产能(件)','2月产能(件)','3月产能(件)','H1产能合计(件)','MOQ(件)','采购单价(USD)','采购提前期','备注']
    data = []
    for r in ROWS:
        lead = '45天' if (not r['is_new'] and ECON[r['sku']]['weight'] >= 3.0) else ('40天' if r['is_new'] else '30天')
        note = ''
        if r['sku'] == 'TK-100': note = '汕头玩具厂春节停工2月全月，2月产能=0'
        elif r['sku'] == 'CM-90': note = '大件产能紧张，排产至2026-04'
        elif r['sku'] == 'GF-01': note = '新品首批产能，含打样转量产爬坡'
        elif r['sku'] == 'SG-01': note = '新品，1月未上市产能=0，2月为预生产'
        elif r['sku'] == 'SP-01': note = '新品，1-2月为预生产/备料，3月量产'
        elif r['sku'] in ('NB-DB02','NB-Pull','SC-250','TK-100'): note = '2月产能已按春节停工折减'
        data.append([r['sku'], r['name'], r['sup'], r['cap'][0], r['cap'][1], r['cap'][2],
                     sum(r['cap']), r['moq'], r['cost'], lead, note])
    style_sheet(ws, hdr, data, [10,20,18,11,11,11,13,8,12,10,36],
                '棉朵BloomBaby · 供应商2026H1分月剩余产能与生产日历（2026-01-05）',
                notes=['分月产能=尚未转为在途PO的可承接新增订单量，已按春节停工（2026-02-10~02-23）折减；新品上市前月份产能为预生产/备料口径。'])
    wb.save(f'{ATT}/附件04_供应商产能与生产日历.xlsx')

# ============ 附件05 新品上市计划 ============
def build_newplan():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '新品上市计划'
    hdr = ['SKU编码','商品名称','一级类目','上市日期','首月需求(件)','首月铺货上限(件)','测评期','备货策略','责任部门']
    data = []
    for sku, ni in NEW_INFO.items():
        r = next(x for x in ROWS if x['sku'] == sku)
        lm = ni['launch'][:7]
        lm_dem = r['dem'][MONTHS[MONTHS.index(lm[:7]) if lm[:7] in MONTHS else 0]] if lm[:7] in r['dem'] else 0
        # 首月需求直接取 dem
        lm_dem = r['dem'][lm[:7]] if lm[:7] in r['dem'] else 0
        cap = lm_dem * 1.2
        data.append([sku, ni['name'], ni['cat'], ni['launch'], lm_dem, cap, '是（上线后30天）',
                     '首月控铺货防库龄，达产后按月滚动补货', '商品中心+供应链中心'])
    style_sheet(ws, hdr, data, [10,18,9,12,12,14,14,32,16],
                '棉朵BloomBaby · 2026H1新品上市计划（3个SKU）',
                notes=['首月铺货上限=首月需求预测×1.2（AP-05）；上市当月需求为半月口径；测评期=上线后30天。'])
    wb.save(f'{ATT}/附件05_新品上市计划.xlsx')

# ============ 附件06 规则 ============
def build_rules():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '供应能力汇总规则'
    hdr = ['规则编号','规则名称','判定口径','阈值/公式','适用范围']
    data = [
     ['AP-01','数据基准','基准日2026-01-05；H1=2026-01-01~2026-03-31；需求取附件01"合计(件)"列','—','全部SKU'],
     ['AP-02','月度滚动供需','1月池=期初现货+ETA≤2026-01-31在途；2月池=1月末滚存+ETA∈2月在途；3月池=2月末滚存+ETA∈3月在途；各月缺口=max(0,当月需求−池)；期末滚存=max(0,池−需求)；ETA>2026-03-31不计入','滚动公式见左','全部SKU'],
     ['AP-03','H1覆盖率分级','H1在手供给=期初现货+ETA≤2026-03-31在途；H1覆盖率=H1在手供给÷H1需求合计；≥1.0满足；[0.85,1.0)预警；<0.85缺口；>1.5超配','1.0/0.85/1.5','全部SKU'],
     ['AP-04','补货建议','对覆盖率<1.0的SKU：建议追加=min(H1剩余产能合计, ceil(H1缺口/MOQ)×MOQ)；H1剩余产能=1+2+3月产能合计（已扣春节停工）；覆盖率≥1.0不追加；>1.5超配不追加','公式见左','预警/缺口SKU'],
     ['AP-05','新品铺货上限','新品上市当月：计划供给(期初现货+当月在途+当月产能)≤当月需求×1.2；超出标记"铺货超限"，压减量=计划供给−上限，建议压减量顺延至次月','×1.2上限','新品SKU'],
     ['AP-06','MOQ与产能约束','追加采购量必须为MOQ整数倍；H1缺口>H1剩余产能时标记"产能受限"，建议量=H1产能向下取整至MOQ倍数，仍缺口部分注明','MOQ取整+产能上限','预警/缺口SKU'],
     ['AP-07','超配处理','覆盖率>1.5标记"库存风险"：不追加采购，建议清库/延后在途；库龄>180天占比>15%加注"库龄风险"','>1.5阈值','超配SKU'],
     ['AP-08','春节停工口径','2026-02-10~02-23为春节停工周，附件04分月产能已按停工折减（部分供应商2月产能=0）；在途物流不受停工影响','停工周见日历','全部SKU'],
     ['AP-09','新品与去化提示','新品SKU单列"测评期"标记；报告须提示新品达产爬坡节奏与过量备货的库龄风险；季节性SKU提示淡季去化','单列标记','新品/季节性SKU'],
    ]
    style_sheet(ws, hdr, data, [10,14,62,26,14],
                '棉朵BloomBaby · 2026H1供应能力计划汇总规则（AP-01~09）',
                notes=['本规则为唯一判定依据；需求/库存/在途/产能分别取自附件01~04；新品参数取自附件05。'])
    wb.save(f'{ATT}/附件06_供应能力汇总规则.xlsx')

build_demand(); build_stock(); build_transit(); build_capacity(); build_newplan(); build_rules()

# ============ deliverable ============
def build_deliverable():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = 'H1供需平衡总表'
    hdr = ['SKU编码','商品名称','一级类目','生命周期','1月需求','2月需求','3月需求','H1需求',
           '期初现货','H1在途','H1在手供给','H1覆盖率','覆盖率分级','H1缺口','MOQ','H1产能',
           '建议追加','产能标记','MOQ盈余','补货后覆盖率','新品铺货']
    data = []
    for r in ROWS:
        new_flag = r['launch_flag'] or ('新品' if r['is_new'] else '-')
        data.append([r['sku'], r['name'], r['cat'], r['lifecycle'],
                     r['dem']['2026-01'], r['dem']['2026-02'], r['dem']['2026-03'], r['h1_dem'],
                     r['stock'], r['h1_transit'], r['h1_supply'], round(r['cov'],3), r['grade'],
                     r['raw_gap'], r['moq'], r['cap_h1'], r['suggest'], r['cap_flag'] or '-',
                     r['moq_surplus'], round(r['after_cov'],3), new_flag])
    style_sheet(ws, hdr, data, [10,20,9,10,9,9,9,9,10,9,11,10,9,9,7,9,10,10,9,12,12],
                '棉朵BloomBaby · 2026H1供应能力计划汇总（基准日2026-01-05，件）',
                notes=['覆盖率=H1在手供给÷H1需求（AP-03）；分级≥1.0满足/[0.85,1.0)预警/<0.85缺口/>1.5超配；建议追加按AP-04/06。'])
    # 月度滚动
    ws2 = wb.create_sheet('月度滚动明细')
    hdr2 = ['SKU编码','商品名称','月份','当月池','当月需求','当月缺口','期末滚存']
    data2 = []
    for r in ROWS:
        for mm in r['monthly']:
            data2.append([r['sku'], r['name'], MLABEL[mm['month']], mm['pool'], mm['dem'], mm['gap'], mm['roll']])
    style_sheet(ws2, hdr2, data2, [10,20,10,10,10,10,10],
                '月度滚动供需明细（AP-02）',
                notes=['1月池=期初现货+1月在途；2/3月池=上月滚存+当月在途；缺口=max(0,需求−池)，滚存=max(0,池−需求)。'])
    # 缺口与补货建议
    ws3 = wb.create_sheet('缺口与补货建议')
    act = [r for r in ROWS if r['grade'] in ('预警','缺口')]
    hdr3 = ['SKU编码','商品名称','覆盖率','分级','H1缺口','MOQ','H1产能','建议追加','产能标记','MOQ盈余','补货后覆盖率','供应商']
    data3 = [[r['sku'], r['name'], round(r['cov'],3), r['grade'], r['raw_gap'], r['moq'], r['cap_h1'],
              r['suggest'], r['cap_flag'] or '-', r['moq_surplus'], round(r['after_cov'],3), r['sup']] for r in act]
    style_sheet(ws3, hdr3, data3, [10,20,9,8,9,7,9,10,10,9,12,18],
                '缺口与补货建议清单（覆盖率<1.0的SKU，按覆盖率升序）',
                notes=['建议追加=min(H1产能,MOQ取整缺口)；产能受限=H1缺口>H1产能；H1产能已扣春节停工（AP-04/06/08）。'])
    # 新品上市管控
    ws4 = wb.create_sheet('新品上市管控')
    hdr4 = ['SKU编码','商品名称','上市日期','首月需求','首月铺货上限','首月计划供给','铺货判定','压减建议量','测评期']
    data4 = []
    for r in ROWS:
        if r['is_new']:
            data4.append([r['sku'], r['name'], r['launch'], r['dem'][r['launch'][:7]],
                          round(r['launch_cap']), r['launch_supply'], r['launch_flag'] or '达标',
                          round(r['launch_excess']), '上线后30天'])
    style_sheet(ws4, hdr4, data4, [10,18,12,10,13,13,10,12,12],
                '新品首月铺货管控（AP-05）',
                notes=['计划供给=期初现货+上市当月在途+当月产能；铺货上限=首月需求×1.2；超限部分建议顺延次月。'])
    # 超配与风险
    ws5 = wb.create_sheet('超配与风险')
    hdr5 = ['SKU编码','商品名称','H1在手供给','H1需求','覆盖率','分级','生命周期','处置建议']
    data5 = []
    for r in ROWS:
        if r['grade'] == '超配':
            data5.append([r['sku'], r['name'], r['h1_supply'], r['h1_dem'], round(r['cov'],3), r['grade'],
                          r['lifecycle'], '库存风险：不追加采购，清库/延后在途（AP-07）'])
        elif r['is_new']:
            data5.append([r['sku'], r['name'], r['h1_supply'], r['h1_dem'], round(r['cov'],3), r['grade'],
                          r['lifecycle'], '新品测评期：达产爬坡+首月控铺货，关注库龄（AP-09）'])
    style_sheet(ws5, hdr5, data5, [10,20,12,10,10,9,10,52],
                '超配与新品风险清单',
                notes=['超配=覆盖率>1.5；新品单列提示爬坡节奏与库龄风险。'])
    # 口径说明
    ws6 = wb.create_sheet('口径说明')
    style_sheet(ws6, ['项目','口径说明'],
        [['数据基准','基准日2026-01-05；H1=2026-01~03；需求取附件01合计列'],
         ['在手供给','期初现货+ETA≤2026-03-31在途（AP-02/03）'],
         ['覆盖率分级','≥1.0满足/[0.85,1.0)预警/<0.85缺口/>1.5超配（AP-03）'],
         ['补货建议','覆盖率<1.0才追加；量=min(H1产能,MOQ取整缺口)；产能受限标记（AP-04/06）'],
         ['产能口径','分月产能已扣春节停工（AP-08）；H1产能=三月合计'],
         ['新品铺货','上市当月计划供给≤首月需求×1.2，超限压减顺延（AP-05）'],
         ['新品标记','新品SKU单列测评期，提示爬坡与库龄（AP-09）'],
         ['渠道份额','附件01渠道拆分按一级类目份额口径，合计列为权威需求数']],
        [14,100], '口径说明', notes=[])
    wb.save(f'{DEL}/2026H1供应能力计划汇总.xlsx')

build_deliverable()

# ============ derived.json ============
counts = {}
for r in ROWS:
    counts[r['grade']] = counts.get(r['grade'], 0) + 1
derived = {
 'rows': [{k: v for k, v in r.items() if k not in ('transit',)} for r in ROWS],
 'transit': {r['sku']: r['transit'] for r in ROWS},
 'counts': counts,
 'total_dem': sum(r['h1_dem'] for r in ROWS),
 'total_supply': sum(r['h1_supply'] for r in ROWS),
 'total_suggest': sum(r['suggest'] for r in ROWS),
 'cap_limited': [r['sku'] for r in ROWS if r['cap_flag'] == '产能受限'],
 'over': [r['sku'] for r in ROWS if r['grade'] == '超配'],
 'new': [r['sku'] for r in ROWS if r['is_new']],
 'launch_excess': [(r['sku'], r['launch_excess']) for r in ROWS if r['launch_flag']],
 'm_gap': {m: [(r['sku'], next(mm for mm in r['monthly'] if mm['month']==m)['gap']) for r in ROWS if next(mm for mm in r['monthly'] if mm['month']==m)['gap']>0] for m in MONTHS},
}
json.dump(derived, open(f'{TMP}/derived.json', 'w'), ensure_ascii=False, indent=1, default=str)
print('grade counts:', counts)
print('total dem:', derived['total_dem'], 'supply:', derived['total_supply'], 'suggest:', derived['total_suggest'])
print('cap_limited:', derived['cap_limited'])
print('over:', derived['over'], 'new:', derived['new'], 'launch_excess:', derived['launch_excess'])
for m in MONTHS:
    print(m, 'gaps:', derived['m_gap'][m])
for r in ROWS:
    print(r['sku'], r['grade'], round(r['cov'],3), 'gap', r['raw_gap'], 'sug', r['suggest'], r['cap_flag'], 'after', round(r['after_cov'],3), r['launch_flag'] or '')
