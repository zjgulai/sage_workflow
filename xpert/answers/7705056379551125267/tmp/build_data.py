#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056379551125267 · 销售与运营计划工作流/汇总供应能力计划
场景：2025-11-01 双11启动日，计划组已提交Q4(2025-11/12)分SKU分渠道需求预测，
供应链中心须按SC-01~09汇总供应能力（四仓现货+在途+供应商剩余产能），
输出《Q4供应能力计划汇总》：月度滚动供需、覆盖率分级、缺口补货建议、超产能/超配/窗口风险。
生成 attachments(6份xlsx) + deliverables + tmp/derived.json。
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

ASOF = '2025-11-01'
Q4_END = '2025-12-31'
M1_END = '2025-11-30'
BF_CUTOFF = {'FBA美西': '2025-11-15', 'FBA欧洲': '2025-11-10', '墨西哥海外仓': '2025-11-05'}
XMAS_CUTOFF = {'FBA美西': '2025-12-10', 'FBA欧洲': '2025-12-06', '墨西哥海外仓': '2025-12-03'}

CHANNELS = ['Amazon US', 'Amazon DE', 'Amazon UK', 'TikTok Shop US', 'Shopify US', 'MercadoLibre MX']
# 渠道→履约仓映射（用于在途批次目的仓与大促窗口判定）
CH2WH = {'Amazon US': 'FBA美西', 'Amazon DE': 'FBA欧洲', 'Amazon UK': 'FBA欧洲',
         'TikTok Shop US': '杭州仓', 'Shopify US': '杭州仓', 'MercadoLibre MX': '墨西哥海外仓'}

# ============ 20个SKU：需求/在途/产能设计 ============
# sku, Nov需求, Dec需求, 在途11月量, 在途12月量, Q4剩余产能, MOQ, 供应商
SKUS = [
 ('BB-1000','轻便婴儿车',1300,1200,400,300,1200,100,'慈溪婴童出行厂'),
 ('CS-200','提篮式安全座椅',640,600,200,150,300,50,'宁波安全座椅科技'),
 ('MB-300','新生儿提篮',610,570,250,200,400,50,'慈溪婴童出行厂'),
 ('HT-01','婴儿背带',770,710,100,100,700,100,'义乌母婴织造'),
 ('NB-DB01','纸尿裤日用NB',860,800,300,300,2000,500,'福建恒安消费品'),
 ('NB-DB02','纸尿裤夜用NB+',1250,1150,150,150,800,500,'福建恒安消费品'),
 ('NB-Pull','拉拉裤NB',1230,1140,200,150,1600,500,'福建恒安消费品'),
 ('FW-80','婴儿湿巾80抽',460,430,0,0,300,200,'绍兴卫材科技'),
 ('BF-150','防胀气奶瓶150ml',990,920,100,100,500,200,'台州贝亲代工厂'),
 ('BF-250','防胀气奶瓶250ml',1150,1060,150,150,900,200,'台州贝亲代工厂'),
 ('FM-02','辅食料理机',760,700,80,80,500,50,'中山小熊电器'),
 ('SC-250','吸管杯250ml',1550,1430,200,200,1500,200,'义乌塑业'),
 ('BS-4P','婴儿床品4件套',620,580,100,100,600,100,'南通家纺集团'),
 ('CM-90','护脊婴儿床垫90×190',1700,1570,150,150,1800,50,'南通家纺集团'),
 ('BS-300','二类婴儿洗发沐浴',1570,1450,200,200,1600,300,'广州立白日化'),
 ('CM-50','护臀膏50ml',760,700,100,100,800,300,'广州立白日化'),
 ('TK-100','早教积木100pcs',1660,1530,150,150,1400,200,'汕头澄海玩具城'),
 ('SW-60','婴儿感统球60cm',915,845,100,100,700,100,'汕头澄海玩具城'),
 ('TK-Xmas','圣诞主题积木',900,1100,600,600,900,100,'汕头澄海玩具城'),
 ('CM-Winter','加厚连体睡衣NB',850,790,200,200,400,100,'绍兴针织服饰'),
]
# sku -> (nov, dec, t1, t2, cap, moq, supplier)
S = {r[0]: dict(name=r[1], nov=r[2], dec=r[3], t1=r[4], t2=r[5], cap=r[6], moq=r[7], sup=r[8]) for r in SKUS}

# ============ 渠道份额（按类目） ============
CAT_SHARE = {
 '出行':   {'Amazon US':0.38,'Amazon DE':0.18,'Amazon UK':0.14,'TikTok Shop US':0.04,'Shopify US':0.16,'MercadoLibre MX':0.10},
 '消耗品': {'Amazon US':0.30,'Amazon DE':0.15,'Amazon UK':0.12,'TikTok Shop US':0.13,'Shopify US':0.15,'MercadoLibre MX':0.15},
 '喂养':   {'Amazon US':0.32,'Amazon DE':0.15,'Amazon UK':0.12,'TikTok Shop US':0.10,'Shopify US':0.18,'MercadoLibre MX':0.13},
 '家居':   {'Amazon US':0.35,'Amazon DE':0.18,'Amazon UK':0.14,'TikTok Shop US':0.06,'Shopify US':0.17,'MercadoLibre MX':0.10},
 '洗护':   {'Amazon US':0.30,'Amazon DE':0.16,'Amazon UK':0.13,'TikTok Shop US':0.12,'Shopify US':0.14,'MercadoLibre MX':0.15},
 '玩具':   {'Amazon US':0.30,'Amazon DE':0.15,'Amazon UK':0.12,'TikTok Shop US':0.18,'Shopify US':0.10,'MercadoLibre MX':0.15},
 '服饰':   {'Amazon US':0.28,'Amazon DE':0.15,'Amazon UK':0.12,'TikTok Shop US':0.20,'Shopify US':0.10,'MercadoLibre MX':0.15},
}
def cat_of(sku):
    return ECON[sku]['cat1']

# ============ 在途批次设计 ============
# 每SKU 1-2批：11月到(eta 11-05~11-28) + 12月到(eta 12-06~12-26)；目的仓按主销渠道
# 手工指定部分批次的目的仓与ETA以制造"错过大促窗口"案例
def _h(s):
    return sum(ord(c) for c in s)

def batches_for(sku, s):
    """返回 [(qty, eta, wh)]；t1=11月量, t2=12月量"""
    info = ECON[sku]
    # 主销仓：按渠道份额最大渠道映射
    cat = cat_of(sku); share = CAT_SHARE[cat]
    top_ch = max(CHANNELS, key=lambda c: share[c])
    top_wh = CH2WH[top_ch]
    out = []
    t1, t2 = s['t1'], s['t2']
    if t1 > 0:
        # 11月批：一半走主销仓，一半走杭州仓（自发货备货）
        a = t1 // 2; b = t1 - a
        eta_a = f"2025-11-{8 + (_h(sku) % 18):02d}"  # 11-08~11-25
        out.append((a, eta_a, top_wh))
        if b > 0:
            out.append((b, f"2025-11-{10 + (_h(sku+'x') % 16):02d}", '杭州仓'))
    if t2 > 0:
        c = t2 // 2; d = t2 - c
        out.append((c, f"2025-12-{2 + (_h(sku+'y') % 15):02d}", top_wh))
        if d > 0:
            out.append((d, f"2025-12-{4 + (_h(sku+'z') % 14):02d}", '杭州仓'))
    return out

# 手工覆盖：制造窗口违规与特殊案例
BATCH_OVERRIDE = {
 # sku: [(qty, eta, wh), ...]  —— 覆盖自动生成
 'BB-1000': [(200,'2025-11-12','FBA美西'),(200,'2025-11-22','FBA欧洲'),(200,'2025-12-10','FBA美西'),(100,'2025-12-20','杭州仓')],
 'CM-90':   [(75,'2025-11-09','FBA美西'),(75,'2025-11-20','FBA欧洲'),(75,'2025-12-08','FBA美西'),(75,'2025-12-18','杭州仓')],
 'TK-Xmas': [(300,'2025-11-18','FBA美西'),(300,'2025-11-25','FBA欧洲'),(300,'2025-12-10','FBA美西'),(300,'2025-12-22','杭州仓')],
 'NB-DB02': [(75,'2025-11-16','FBA美西'),(75,'2025-11-24','杭州仓'),(75,'2025-12-09','FBA美西'),(75,'2025-12-19','杭州仓')],
 'SC-250':  [(100,'2025-11-11','FBA美西'),(100,'2025-11-21','FBA欧洲'),(100,'2025-12-09','FBA美西'),(100,'2025-12-17','杭州仓')],
 'NB-DB01': [(150,'2025-11-10','FBA美西'),(150,'2025-11-20','墨西哥海外仓'),(150,'2025-12-08','FBA美西'),(150,'2025-12-18','杭州仓')],
 'BS-300':  [(100,'2025-11-12','FBA美西'),(100,'2025-11-22','墨西哥海外仓'),(100,'2025-12-09','FBA美西'),(100,'2025-12-19','杭州仓')],
}

def get_batches(sku, s):
    if sku in BATCH_OVERRIDE:
        return BATCH_OVERRIDE[sku]
    return batches_for(sku, s)

# ============ 计算引擎 ============
def stock_of(sku):
    e = ECON[sku]
    return e['hz'] + e['fba_us'] + e['fba_eu'] + e['mx']

def window_class(eta, wh):
    """返回 '双11黑五可保障'/'仅圣诞可保障'/'赶不上圣诞峰值'；杭州仓无大促节点限制"""
    if wh == '杭州仓':
        return '自发货不受大促窗口限制'
    if eta <= BF_CUTOFF[wh]:
        return '双11+黑五可保障'
    if eta <= XMAS_CUTOFF[wh]:
        return '仅圣诞可保障（错过黑五）'
    return '赶不上圣诞峰值'

def compute():
    rows = []
    for sku, s in S.items():
        info = ECON[sku]
        stock = stock_of(sku)
        batches = get_batches(sku, s)
        t1_in = sum(q for q, eta, wh in batches if eta <= M1_END)
        t2_in = sum(q for q, eta, wh in batches if M1_END < eta <= Q4_END)
        t_late = sum(q for q, eta, wh in batches if eta > Q4_END)
        # t1/t2 应与设计一致（断言校验）
        assert t1_in == s['t1'], (sku, t1_in, s['t1'], batches)
        assert t2_in == s['t2'], (sku, t2_in, s['t2'], batches)
        assert t_late == 0
        # 月度滚动（SC-03）
        m1_pool = stock + t1_in
        m1_gap = max(0, s['nov'] - m1_pool)
        m1_roll = max(0, m1_pool - s['nov'])
        m2_pool = m1_roll + t2_in
        m2_gap = max(0, s['dec'] - m2_pool)
        # Q4在手供给与覆盖率（SC-02/04）
        q4_supply = stock + t1_in + t2_in
        q4_dem = s['nov'] + s['dec']
        cov = q4_supply / q4_dem
        if cov >= 1.5: grade = '超配'
        elif cov >= 1.0: grade = '满足'
        elif cov >= 0.85: grade = '预警'
        else: grade = '缺口'
        # 补货建议（SC-05/06）
        raw_gap = max(0, q4_dem - q4_supply)
        moq_round = math.ceil(raw_gap / s['moq']) * s['moq'] if raw_gap > 0 else 0
        cap = s['cap']
        if grade in ('预警', '缺口'):
            if moq_round <= cap:
                suggest = moq_round; cap_flag = ''
            else:
                suggest = (cap // s['moq']) * s['moq']
                cap_flag = '产能受限'
                if suggest == 0: suggest = 0
        else:
            suggest = 0; cap_flag = '' if grade != '缺口' else ''
        # 产能受限细化：缺口量>产能
        if raw_gap > cap and grade in ('预警','缺口'):
            cap_flag = '产能受限'
        moq_surplus = max(0, suggest - raw_gap) if suggest > 0 else 0
        after_cov = (q4_supply + suggest) / q4_dem if q4_dem else 0
        # 窗口分类
        win = {'双11+黑五可保障': 0, '仅圣诞可保障（错过黑五）': 0, '赶不上圣诞峰值': 0, '自发货不受大促窗口限制': 0}
        for q, eta, wh in batches:
            win[window_class(eta, wh)] += q
        seasonal = info['lifecycle'] == '季节性'
        rows.append(dict(sku=sku, name=s['name'], cat=cat_of(sku), sup=s['sup'],
                         stock=stock, t1=t1_in, t2=t2_in, nov=s['nov'], dec=s['dec'],
                         m1_pool=m1_pool, m1_gap=m1_gap, m1_roll=m1_roll,
                         m2_pool=m2_pool, m2_gap=m2_gap,
                         q4_supply=q4_supply, q4_dem=q4_dem, cov=round(cov,4), grade=grade,
                         raw_gap=raw_gap, moq=s['moq'], cap=cap, moq_round=moq_round,
                         suggest=suggest, cap_flag=cap_flag, moq_surplus=moq_surplus,
                         after_cov=round(after_cov,4), win=win, seasonal=seasonal,
                         cost=info['cost'], price=info['price'], weekly=info['weekly'],
                         lifecycle=info['lifecycle']))
    return rows

ROWS = compute()

# ============ 附件01 需求预测 ============
def build_demand():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Q4需求预测'
    hdr = ['SKU编码','商品名称','一级类目','月份'] + CHANNELS + ['合计(件)']
    data = []
    ch_detail = {}
    for r in ROWS:
        share = CAT_SHARE[r['cat']]
        for mkey, mlabel in [('nov','2025-11'), ('dec','2025-12')]:
            total = r[mkey]
            vals = []
            acc = 0
            for i, ch in enumerate(CHANNELS):
                if i == len(CHANNELS) - 1:
                    v = total - acc
                else:
                    v = round(total * share[ch])
                    acc += v
                vals.append(v)
            row = [r['sku'], r['name'], r['cat'], mlabel] + vals + [sum(vals)]
            data.append(row)
            ch_detail[(r['sku'], mlabel)] = dict(zip(CHANNELS, vals))
    style_sheet(ws, hdr, data, [10,20,9] + [11]*6 + [10],
                '棉朵BloomBaby · Q4分SKU分渠道需求预测（2025-11~12，件）',
                notes=['合计列=六渠道之和；渠道份额按一级类目口径（见口径说明）；预测为计划组2025-11-01提交版。'])
    wb.save(f'{ATT}/附件01_Q4分SKU月度需求预测.xlsx')
    return ch_detail

CH_DETAIL = build_demand()

# ============ 附件02 库存快照 ============
def build_stock():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '分仓库存'
    hdr = ['SKU编码','商品名称','杭州仓(件)','FBA美西(件)','FBA欧洲(件)','墨西哥海外仓(件)','现货合计(件)','库龄>180天占比','生命周期','周均销量(件)']
    data = []
    for r in ROWS:
        e = ECON[r['sku']]
        data.append([r['sku'], r['name'], e['hz'], e['fba_us'], e['fba_eu'], e['mx'], r['stock'],
                     e['age180'], r['lifecycle'], r['weekly']])
    style_sheet(ws, hdr, data, [10,20,11,11,11,14,11,14,9,12],
                '棉朵BloomBaby · 分仓库存快照（2025-11-01，件）',
                notes=['现货合计=四仓之和；库龄>180天占比为参考指标，用于超配SKU的库龄风险判断（SC-07）。'])
    wb.save(f'{ATT}/附件02_分仓库存快照.xlsx')

# ============ 附件03 供应商产能 ============
def build_capacity():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '供应商产能'
    hdr = ['SKU编码','商品名称','供应商','Q4剩余可交付产能(件)','MOQ(件)','采购单价(USD)','采购提前期','备注']
    data = []
    notes_map = {
     'CM-Winter':'面料到货延迟，Q4产能仅覆盖基础订单',
     'TK-Xmas':'圣诞季专供产能，含节前加班额度',
     'BB-1000':'大件产能紧张，产线排产至2026-01',
     'NB-DB02':'夜用纸尿裤产线满产，产能为理论上限',
    }
    for r in ROWS:
        e = ECON[r['sku']]
        lead = '45天' if e['weight'] >= 3.0 else '30天'
        data.append([r['sku'], r['name'], r['sup'], r['cap'], r['moq'], r['cost'], lead,
                     notes_map.get(r['sku'], '正常排产')])
    style_sheet(ws, hdr, data, [10,20,20,16,9,12,10,30],
                '棉朵BloomBaby · 供应商Q4剩余产能与采购参数（2025-11-01）',
                notes=['Q4剩余可交付产能=尚未转为在途PO的可承接新增订单量；MOQ=最小起订量；采购单价=SKU采购成本USD。'])
    wb.save(f'{ATT}/附件03_供应商产能与采购参数.xlsx')

# ============ 附件04 在途PO台账 ============
def build_transit():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '在途PO台账'
    hdr = ['PO编号','SKU编码','商品名称','在途数量(件)','预计到仓日','目的仓','状态']
    data = []
    po = 0
    for r in ROWS:
        batches = get_batches(r['sku'], S[r['sku']])
        for i, (q, eta, wh) in enumerate(batches, 1):
            po += 1
            data.append([f'PO-2025-{4500+po}', r['sku'], r['name'], q, eta, wh, '在途'])
    style_sheet(ws, hdr, data, [14,10,20,12,12,14,8],
                '棉朵BloomBaby · 在途采购订单台账（2025-11-01，件）',
                notes=['预计到仓日=供应商发货+海运/空运+清关+目的仓收货全链路估算；ETA>2025-12-31的批次不计入Q4供给（SC-02）。'])
    wb.save(f'{ATT}/附件04_在途采购订单台账.xlsx')

# ============ 附件05 仓储约束 ============
def build_warehouse():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '仓储与大促节点'
    hdr = ['仓库','Q4剩余入库容量(件)','黑五入仓截止日','圣诞入仓截止日','备注']
    data = [
     ['FBA美西', 8000, '2025-11-15', '2025-12-10', '北美主仓；黑五备货截止较早'],
     ['FBA欧洲', 6000, '2025-11-10', '2025-12-06', '欧洲主仓；清关缓冲需前置'],
     ['墨西哥海外仓', 3000, '2025-11-05', '2025-12-03', '拉美唯一仓；干线船期长，黑五窗口最紧'],
     ['杭州仓', 20000, '不适用', '不适用', '自发货备货仓，无平台入仓窗口限制'],
    ]
    style_sheet(ws, hdr, data, [16,18,14,16,34],
                '棉朵BloomBaby · 分仓Q4入库容量与大促节点约束',
                notes=['入仓截止日=货物须完成目的仓收货的最后日期，晚于截止日到货视为错过对应大促备货窗口（SC-08）；杭州仓为自发货仓不适用。'])
    wb.save(f'{ATT}/附件05_仓储入库与大促节点约束.xlsx')

# ============ 附件06 规则 ============
def build_rules():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '供应能力汇总规则'
    hdr = ['规则编号','规则名称','判定口径','阈值/公式','适用范围']
    data = [
     ['SC-01','数据基准','基准日2025-11-01；Q4=2025-11-01~2025-12-31；需求取附件01"合计(件)"列','—','全部SKU'],
     ['SC-02','Q4在手供给','Q4在手供给=四仓现货合计(附件02)+在途中ETA≤2025-12-31的数量(附件04)；ETA>2025-12-31不计入','供给=现货+Q4前到货在途','全部SKU'],
     ['SC-03','月度滚动供需','M1池=现货+ETA≤2025-11-30在途；M1缺口=max(0,11月需求−M1池)；期末滚存=max(0,M1池−11月需求)；M2池=滚存+ETA∈[2025-12-01,12-31]在途；M2缺口=max(0,12月需求−M2池)','滚动公式见左','全部SKU'],
     ['SC-04','覆盖率分级','Q4在手覆盖率=Q4在手供给÷Q4需求合计；≥1.0满足；[0.85,1.0)预警；<0.85缺口；>1.5超配(库存风险)','1.0/0.85/1.5','全部SKU'],
     ['SC-05','补货建议','对覆盖率<1.0的SKU：建议追加=min(Q4剩余产能, ceil((Q4需求−Q4在手供给)/MOQ)×MOQ)；覆盖率≥1.0不追加；>1.5超配不追加','公式见左','预警/缺口SKU'],
     ['SC-06','MOQ与产能约束','追加采购量必须为MOQ整数倍；缺口量>产能时标记"产能受限"，建议量=产能向下取整至MOQ倍数，仍缺口部分在报告注明','MOQ取整+产能上限','预警/缺口SKU'],
     ['SC-07','超配处理','覆盖率>1.5标记"库存风险"：不追加采购，建议延后非紧急在途/启动分级清库；库龄>180天占比>15%加注"库龄风险"','>1.5阈值','超配SKU'],
     ['SC-08','大促窗口分类','在途批次按ETA与目的仓截止日分类：ETA≤黑五截止→"双11+黑五可保障"；黑五截止<ETA≤圣诞截止→"仅圣诞可保障(错过黑五)"；ETA>圣诞截止→"赶不上圣诞峰值"；杭州仓→"自发货不受大促窗口限制"','截止日见附件05','全部在途批次'],
     ['SC-09','季节性SKU单列','生命周期=季节性的SKU单独分组列示，覆盖率判定同SC-04标准，报告须提示其2026Q1去化风险','季节性标记','季节性SKU'],
    ]
    style_sheet(ws, hdr, data, [10,14,60,26,14],
                '棉朵BloomBaby · Q4供应能力计划汇总规则（SC-01~09）',
                notes=['本规则为唯一判定依据；需求/库存/产能/在途数据分别取自附件01~04；仓储节点取自附件05。'])
    wb.save(f'{ATT}/附件06_供应能力汇总规则.xlsx')

build_stock(); build_capacity(); build_transit(); build_warehouse(); build_rules()

# ============ deliverable ============
def build_deliverable():
    wb = openpyxl.Workbook()
    # Sheet1 供需平衡总表
    ws = wb.active; ws.title = '供需平衡总表'
    hdr = ['SKU编码','商品名称','一级类目','生命周期','11月需求','12月需求','Q4需求',
           '现货','11月在途','12月在途','Q4在手供给','Q4覆盖率','覆盖率分级',
           '缺口量','MOQ','Q4产能','建议追加','产能标记','MOQ盈余','补货后覆盖率']
    data = []
    for r in ROWS:
        data.append([r['sku'], r['name'], r['cat'], r['lifecycle'], r['nov'], r['dec'], r['q4_dem'],
                     r['stock'], r['t1'], r['t2'], r['q4_supply'], round(r['cov'],3), r['grade'],
                     r['raw_gap'], r['moq'], r['cap'], r['suggest'], r['cap_flag'] or '-',
                     r['moq_surplus'], round(r['after_cov'],3)])
    style_sheet(ws, hdr, data, [10,20,9,9,9,9,9,8,9,9,11,10,9,9,7,9,10,10,9,12],
                '棉朵BloomBaby · Q4供应能力计划汇总（基准日2025-11-01，件）',
                notes=['覆盖率=Q4在手供给÷Q4需求（SC-04）；分级：≥1.0满足/[0.85,1.0)预警/<0.85缺口/>1.5超配；建议追加按SC-05/06。'])
    # Sheet2 月度滚动明细
    ws2 = wb.create_sheet('月度滚动明细')
    hdr2 = ['SKU编码','商品名称','11月池(M1)','11月需求','11月缺口','11月末滚存','12月池(M2)','12月需求','12月缺口']
    data2 = [[r['sku'], r['name'], r['m1_pool'], r['nov'], r['m1_gap'], r['m1_roll'],
              r['m2_pool'], r['dec'], r['m2_gap']] for r in ROWS]
    style_sheet(ws2, hdr2, data2, [10,20,11,10,10,11,11,10,10],
                '月度滚动供需明细（SC-03）',
                notes=['M1池=现货+ETA≤11-30在途；M2池=11月末滚存+ETA∈12月在途；缺口=max(0,需求−池)，滚存=max(0,池−需求)。'])
    # Sheet3 缺口与补货建议
    ws3 = wb.create_sheet('缺口与补货建议')
    act = [r for r in ROWS if r['grade'] in ('预警','缺口')]
    hdr3 = ['SKU编码','商品名称','覆盖率','分级','缺口量','MOQ','Q4产能','建议追加','产能标记','MOQ盈余','补货后覆盖率','供应商']
    data3 = [[r['sku'], r['name'], round(r['cov'],3), r['grade'], r['raw_gap'], r['moq'], r['cap'],
              r['suggest'], r['cap_flag'] or '-', r['moq_surplus'], round(r['after_cov'],3), r['sup']] for r in act]
    style_sheet(ws3, hdr3, data3, [10,20,9,8,9,7,9,10,10,9,12,20],
                '缺口与补货建议清单（覆盖率<1.0的SKU，按缺口率升序）',
                notes=['建议追加=min(产能, MOQ取整缺口)；产能受限=缺口>产能；补货后覆盖率=(在手供给+建议追加)÷需求。'])
    ws3b = wb3 = None
    # Sheet4 超配与风险
    ws4 = wb.create_sheet('超配与风险')
    risk = [r for r in ROWS if r['grade'] == '超配']
    seasonal = [r for r in ROWS if r['seasonal']]
    hdr4 = ['SKU编码','商品名称','Q4在手供给','Q4需求','覆盖率','分级','生命周期','处置建议']
    data4 = []
    for r in risk:
        data4.append([r['sku'], r['name'], r['q4_supply'], r['q4_dem'], round(r['cov'],3), r['grade'],
                      r['lifecycle'], '库存风险：不追加采购，延后非紧急在途/启动清库（SC-07）'])
    for r in seasonal:
        if r['grade'] != '超配':
            data4.append([r['sku'], r['name'], r['q4_supply'], r['q4_dem'], round(r['cov'],3), r['grade'],
                          r['lifecycle'], '季节性SKU单列（SC-09）：提示2026Q1去化风险，备货不超当期需求'])
    style_sheet(ws4, hdr4, data4, [10,20,12,10,10,9,9,52],
                '超配与季节性风险清单',
                notes=['超配=覆盖率>1.5；季节性SKU=生命周期"季节性"，Q4后需求回落，过量备货将形成库龄。'])
    # Sheet5 在途窗口分类
    ws5 = wb.create_sheet('在途窗口分类')
    hdr5 = ['SKU编码','商品名称','PO编号','在途量','预计到仓日','目的仓','窗口分类']
    data5 = []; po = 0
    for r in ROWS:
        for q, eta, wh in get_batches(r['sku'], S[r['sku']]):
            po += 1
            data5.append([r['sku'], r['name'], f'PO-2025-{4500+po}', q, eta, wh, window_class(eta, wh)])
    style_sheet(ws5, hdr5, data5, [10,20,14,10,12,14,26],
                '在途批次大促窗口分类（SC-08）',
                notes=['截止日见附件05；"仅圣诞可保障"批次错过黑五备货窗口，建议评估是否改走加急或调整备货节奏。'])
    # Sheet6 口径说明
    ws6 = wb.create_sheet('口径说明')
    style_sheet(ws6, ['项目','口径说明'],
        [['数据基准','基准日2025-11-01；Q4=2025-11-01~12-31；需求取附件01合计列'],
         ['在手供给','四仓现货合计+ETA≤2025-12-31在途（SC-02）'],
         ['覆盖率分级','≥1.0满足/[0.85,1.0)预警/<0.85缺口/>1.5超配（SC-04）'],
         ['补货建议','覆盖率<1.0才追加；量=min(产能,MOQ取整缺口)；产能受限标记（SC-05/06）'],
         ['超配处理','>1.5不追加，建议清库/延后在途（SC-07）'],
         ['窗口分类','按ETA与附件05截止日分三档+杭州仓豁免（SC-08）'],
         ['季节性SKU','生命周期=季节性单列，提示Q1去化（SC-09）'],
         ['渠道份额','附件01渠道拆分按一级类目份额口径，合计列为权威需求数']],
        [14,100], '口径说明', notes=[])
    wb.save(f'{DEL}/Q4供应能力计划汇总.xlsx')

build_deliverable()

# ============ derived.json ============
counts = {}
for r in ROWS:
    counts[r['grade']] = counts.get(r['grade'], 0) + 1
derived = {
 'rows': ROWS,
 'counts': counts,
 'total_dem': sum(r['q4_dem'] for r in ROWS),
 'total_supply': sum(r['q4_supply'] for r in ROWS),
 'total_suggest': sum(r['suggest'] for r in ROWS),
 'cap_limited': [r['sku'] for r in ROWS if r['cap_flag'] == '产能受限'],
 'over': [r['sku'] for r in ROWS if r['grade'] == '超配'],
 'seasonal': [r['sku'] for r in ROWS if r['seasonal']],
 'warn_gap_m1': [(r['sku'], r['m1_gap']) for r in ROWS if r['m1_gap'] > 0],
 'warn_gap_m2': [(r['sku'], r['m2_gap']) for r in ROWS if r['m2_gap'] > 0],
}
json.dump(derived, open(f'{TMP}/derived.json', 'w'), ensure_ascii=False, indent=1, default=str)
print('grade counts:', counts)
print('total demand:', derived['total_dem'], 'supply:', derived['total_supply'], 'suggest:', derived['total_suggest'])
print('cap_limited:', derived['cap_limited'])
print('over:', derived['over'], 'seasonal:', derived['seasonal'])
for r in ROWS:
    print(r['sku'], r['grade'], round(r['cov'],3), 'gap', r['raw_gap'], 'sug', r['suggest'], r['cap_flag'], 'after', round(r['after_cov'],3))
