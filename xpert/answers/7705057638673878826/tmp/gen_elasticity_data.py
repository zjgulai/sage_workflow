#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
棉朵BloomBaby 价格弹性任务数据生成器
生成：
  attachments/附件01_历史调价与销量数据.xlsx
  attachments/附件02_SKU价格成本与毛利底线.xlsx
  attachments/附件03_价格弹性分级与应用规则.xlsx
  attachments/附件04_调价决策约束与审批权限.xlsx
  deliverables/商品价格弹性测算与应用建议表.xlsx
  tmp/derived.json（全部 golden 数字）
"""
import json, math, random
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

ROOT = Path('/Users/pray/project/xpert/answers/7705057638673878826')
SHARED = Path('/Users/pray/project/xpert/answers/_shared/data/SKU总表.xlsx')
random.seed(7705057638673878826)

# ---------- 1. 读取 SKU 总表 ----------
wb = openpyxl.load_workbook(SHARED)
ws = wb['SKU总表']
sku_map = {}
for row in ws.iter_rows(min_row=3, values_only=True):
    if not row[0]:
        continue
    sku_map[row[0]] = {
        'code': row[0], 'name': row[1], 'cat1': row[2], 'cat2': row[3],
        'lifecycle': row[4], 'cost': float(row[5]), 'price': float(row[6]),
        'weight': row[7], 'vol': row[8], 'headway': float(row[9]),
        'margin_target': row[10], 'age_risk': row[11],
    }

# ---------- 2. 任务 SKU 清单：目标弹性（弧弹性绝对值） ----------
# (code, target_|E|, n_normal_events, 备注)
TASK_SKUS = [
    # 必需品/消耗品 —— 低弹性 0.3-0.8
    ('NB-DB01', 0.45, 3, '纸尿裤日用，复购刚需'),
    ('NB-DB02', 0.55, 3, '纸尿裤夜用'),
    ('NB-Pull', 0.65, 2, '拉拉裤'),
    ('FW-80',   0.35, 3, '湿巾，极低弹性'),
    ('BS-300',  0.55, 2, '二类洗护'),
    ('CM-50',   0.48, 2, '护臀膏'),
    # 耐用品/半必需 —— 中弹性 0.8-1.2
    ('BF-150',  0.85, 2, '奶瓶'),
    ('BF-250',  0.95, 2, '大容量奶瓶'),
    ('SC-250',  1.05, 2, '吸管杯'),
    ('MP-60',   0.72, 2, '隔尿床笠'),
    ('BS-4P',   0.92, 2, '床品4件套'),
    ('NP-01',   0.88, 2, '床围护栏'),
    ('HT-01',   1.10, 2, '婴儿背带'),
    ('PT-03',   1.10, 2, '恒温水壶'),
    ('TP-02',   0.98, 2, '额温枪'),
    # 大件 —— 品牌溢价，中低弹性
    ('BB-1000', 0.68, 3, '轻便婴儿车'),
    ('BB-1100', 0.72, 3, '双人折叠婴儿车'),
    ('CS-200',  0.72, 3, '安全座椅'),
    ('MB-300',  0.88, 2, '新生儿提篮'),
    ('CM-90',   0.86, 2, '护脊床垫'),
    # 非必需/潮流/季节 —— 高弹性 1.2-2.5
    ('TK-100',  1.45, 2, '早教积木'),
    ('SW-60',   1.80, 2, '感统球'),
    ('FM-02',   1.35, 2, '辅食料理机'),
    ('TK-Xmas', 2.10, 2, '圣诞积木，季节性'),
    ('SW-01',   1.60, 2, '防惊跳睡袋，季节性'),
    ('BB-Rain', 1.75, 2, '婴儿车雨罩，季节性'),
    ('CM-Winter',1.55, 2, '加厚睡衣，季节性'),
]

# ---------- 3. 约束参数（附件02/04 用） ----------
MARGIN_FLOOR = {  # 毛利底线%（按一级类目）
    '消耗品': 45, '洗护': 45, '喂养': 42, '家居': 40, '出行': 30,
    '玩具': 38, '配件': 35, '服饰': 35, '健康': 42,
}
# 竞品价格带：相对我方当前售价的下/上浮动（附件02逐SKU给绝对值）
BAND_PCT = {
    '消耗品': (-0.12, 0.03),   # 纸尿裤/湿巾价格战，上限仅+3%
    '洗护': (-0.10, 0.08),
    '喂养': (-0.15, 0.12),
    '家居': (-0.12, 0.10),
    '出行': (-0.15, 0.15),
    '玩具': (-0.18, 0.08),
    '配件': (-0.20, 0.10),
    '服饰': (-0.18, 0.10),
    '健康': (-0.15, 0.12),
}
# 纸尿裤单独更窄的带
BAND_PCT_OVERRIDE = {('NB-DB01',): (-0.12, 0.02), ('NB-DB02',): (-0.12, 0.02),
                     ('NB-Pull',): (-0.12, 0.02), ('FW-80',): (-0.10, 0.05)}
PLATFORM_FEE_RATE = 0.15  # 平台佣金率（统一15%）

# 渠道与渠道系数（当地币折USD后相对我方US价）
CHANNELS = [
    ('Amazon US', '美国', 1.00),
    ('Amazon DE', '德国', 1.08),
    ('Shopify独立站', '美国', 0.97),
    ('TikTok Shop US', '美国', 0.95),
    ('Amazon UK', '英国', 1.00),
    ('Mercado Libre MX', '墨西哥', 0.85),
]
# 常态可用调价日（避开促销窗口）
NORMAL_DATES = ['2025-06-16', '2025-07-07', '2025-08-11', '2025-08-25',
                '2025-09-08', '2025-09-22', '2025-10-13', '2025-10-15', '2025-10-16']
PROMO_DATES = ['2025-07-09', '2025-10-07', '2025-10-25']  # Prime Day / 秋促 / 双11预热
CLEARANCE_SKUS = {'TK-Xmas', 'SW-01'}  # 库龄风险高 → 额外清库事件

# ---------- 4. 生成调价事件 ----------
def arc_elasticity(p1, p2, q1, q2):
    return ((q2 - q1) / ((q1 + q2) / 2)) / ((p2 - p1) / ((p1 + p2) / 2))

def point_elasticity(p1, p2, q1, q2):
    return ((q2 - q1) / q1) / ((p2 - p1) / p1)

def q2_from_target(p1, p2, q1, target_abs_e, rng):
    """由目标弧弹性反解Q2。正常品弹性恒为负：价升量减、价降量增。
    噪声施加在弹性目标上（±8%），而非销量绝对值——后者会淹没小弹性信号。"""
    rp = (p2 - p1) / ((p1 + p2) / 2)          # 价格弧变动率（带符号）
    eff_e = target_abs_e * (1 + rng.uniform(-0.08, 0.08))
    y = -eff_e * rp                            # 目标弧需求变动率 = E_arc × 弧价格变动率
    # y = 2(q-1)/(1+q)，q=Q2/Q1 → q=(2+y)/(2-y)
    q_ratio = (2 + y) / (2 - y)
    return max(1.0, round(q1 * q_ratio, 1))

events = []       # 附件01明细行
events_by_sku = {}
idx = 0
for code, target_e, n_norm, note in TASK_SKUS:
    s = sku_map[code]
    p0 = s['price']
    events_by_sku[code] = []
    # 常态事件
    for j in range(n_norm):
        ch, country, cf = CHANNELS[(idx + j) % len(CHANNELS)]
        d = NORMAL_DATES[(idx * 2 + j) % len(NORMAL_DATES)]
        p1 = round(p0 * cf * (1 + random.uniform(-0.02, 0.02)), 2)
        # 涨跌各半：偶数次涨价，奇数次降价
        direction = 1 if (idx + j) % 2 == 0 else -1
        pct = direction * random.uniform(0.04, 0.10)
        p2 = round(p1 * (1 + pct), 2)
        # 周均销量基线：按价格带量级设定（高客单低频，高频耗材高量）
        base_q = {'消耗品': random.uniform(900, 2200), '洗护': random.uniform(700, 1800),
                  '喂养': random.uniform(300, 900), '家居': random.uniform(120, 500),
                  '出行': random.uniform(25, 150), '玩具': random.uniform(60, 300),
                  '配件': random.uniform(40, 160), '服饰': random.uniform(80, 260),
                  '健康': random.uniform(100, 350)}[s['cat1']]
        q1 = round(base_q * random.uniform(0.9, 1.1), 1)
        q2 = q2_from_target(p1, p2, q1, target_e, random)
        events_by_sku[code].append({'p1': p1, 'p2': p2, 'q1': q1, 'q2': q2,
                                    'type': '常态调价', 'ch': ch, 'country': country,
                                    'date': d})
        idx += 1
    # 促销脉冲事件（必有，标注剔除）
    ch, country, cf = CHANNELS[(idx + 1) % len(CHANNELS)]
    d = PROMO_DATES[idx % len(PROMO_DATES)]
    p1 = round(p0 * cf, 2)
    p2 = round(p1 * 0.80, 2)   # 促销降20%
    q1 = round(random.uniform(300, 1500) * cf, 1)
    q2 = round(q1 * random.uniform(1.5, 1.9), 1)  # 脉冲放量
    events_by_sku[code].append({'p1': p1, 'p2': p2, 'q1': q1, 'q2': q2,
                                'type': '促销脉冲', 'ch': ch, 'country': country,
                                'date': d})
    idx += 1
    # 清库事件（库龄风险高 SKU）
    if code in CLEARANCE_SKUS:
        ch, country, cf = CHANNELS[(idx + 2) % len(CHANNELS)]
        d = '2025-10-09' if code == 'TK-Xmas' else '2025-10-16'
        p1 = round(p0 * cf, 2)
        p2 = round(p1 * 0.75, 2)
        q1 = round(random.uniform(80, 250) * cf, 1)
        q2 = round(q1 * random.uniform(1.2, 1.5), 1)
        events_by_sku[code].append({'p1': p1, 'p2': p2, 'q1': q1, 'q2': q2,
                                    'type': '清库调价', 'ch': ch, 'country': country,
                                    'date': d})
        idx += 1

# ---------- 5. 计算弹性与建议 ----------
GRADES = [(0, 0.8, 'I级·需求刚性'), (0.8, 1.2, 'II级·弹性适中'), (1.2, 99, 'III级·弹性敏感')]

def grade_of(e):
    if e < 0.8:
        return 'I', 'I级·需求刚性'
    if e < 1.2:
        return 'II', 'II级·弹性适中'
    return 'III', 'III级·弹性敏感'

sku_results = []
for code, target_e, n_norm, note in TASK_SKUS:
    s = sku_map[code]
    evs = events_by_sku[code]
    normal = [e for e in evs if e['type'] == '常态调价']
    arc_vals = [arc_elasticity(e['p1'], e['p2'], e['q1'], e['q2']) for e in normal]
    pt_vals = [point_elasticity(e['p1'], e['p2'], e['q1'], e['q2']) for e in normal]
    e_arc = abs(sum(arc_vals) / len(arc_vals))
    e_pt = abs(sum(pt_vals) / len(pt_vals))
    # 价格/成本/毛利
    p0 = s['price']
    landed = s['cost'] + s['headway']
    def margin(p):
        return (p - landed - p * PLATFORM_FEE_RATE) / p * 100
    m0 = margin(p0)
    floor = MARGIN_FLOOR[s['cat1']]
    # 竞品带
    ov = next((v for k, v in BAND_PCT_OVERRIDE.items() if code in k), None)
    lo_pct, hi_pct = ov if ov else BAND_PCT[s['cat1']]
    band_lo, band_hi = round(p0 * (1 + lo_pct), 2), round(p0 * (1 + hi_pct), 2)
    gcode, grade = grade_of(e_arc)
    # 建议方向
    rec = {'direction': None, 'new_price': None, 'rule_pct': 0.0, 'reason': '', 'approval': ''}
    if gcode == 'I':
        cand = round(p0 * 1.03, 2)
        if cand <= band_hi and margin(cand) >= floor:
            rec.update(direction='提价', new_price=cand, rule_pct=3.0,
                       reason='需求刚性，提价3%仍在竞品带内且毛利高于底线',
                       approval='≤3%：定价专员自动审批')
        else:
            rec.update(direction='维持', new_price=p0, rule_pct=0.0,
                       reason='提价3%超出竞品带上限或压缩毛利至底线以下，维持现价并关注竞品动态',
                       approval='无需审批')
    elif gcode == 'II':
        rec.update(direction='维持', new_price=p0, rule_pct=0.0,
                   reason='弹性适中，提价降价均摊薄毛利，建议维持并进入双周价格测试',
                   approval='无需审批')
    else:
        if s['age_risk'] == '高':
            cand = round(p0 * 0.75, 2)
            rec.update(direction='清库', new_price=cand, rule_pct=-25.0,
                       reason='弹性敏感且库龄风险高，建议按清库价75%执行，回收现金流',
                       approval='清库折扣≥15%：需VP审批')
        else:
            cand = round(p0 * 0.92, 2)
            if cand >= band_lo and margin(cand) >= floor:
                rec.update(direction='降价', new_price=cand, rule_pct=-8.0,
                           reason='弹性敏感，降价8%在竞品带内且毛利不破底线，预计拉动销量',
                           approval='3%~8%：区域运营经理审批')
            else:
                rec.update(direction='维持', new_price=p0, rule_pct=0.0,
                           reason='降价8%触及竞品带下限或毛利底线，维持现价转入促销/组合策略',
                           approval='无需审批')
    new_margin = margin(rec['new_price']) if rec['new_price'] else m0
    sku_results.append({
        'code': code, 'name': s['name'], 'cat1': s['cat1'], 'lifecycle': s['lifecycle'],
        'age_risk': s['age_risk'], 'p0': p0, 'landed': round(landed, 2),
        'm0': round(m0, 2), 'floor': floor, 'band_lo': band_lo, 'band_hi': band_hi,
        'e_arc': round(e_arc, 3), 'e_pt': round(e_pt, 3), 'n_events': len(normal),
        'grade': grade, 'gcode': gcode, **rec, 'new_margin': round(new_margin, 2),
        'target_e': target_e,
    })
    print(f"{code:10s} {s['name'][:12]:14s} {s['cat1']:4s} E_arc={e_arc:6.3f} "
          f"E_pt={e_pt:6.3f} grade={grade[:8]:10s} dir={rec['direction']} "
          f"m0={m0:5.1f}% floor={floor}% band=[{band_lo},{band_hi}]")

# 品类汇总
cat_stats = {}
for r in sku_results:
    c = cat_stats.setdefault(r['cat1'], {'n': 0, 'e_sum': 0.0, 'dirs': {}})
    c['n'] += 1
    c['e_sum'] += r['e_arc']
    c['dirs'][r['direction']] = c['dirs'].get(r['direction'], 0) + 1
for c, v in cat_stats.items():
    v['e_mean'] = round(v['e_sum'] / v['n'], 3)

print('\n=== 品类均值 ===')
for c, v in cat_stats.items():
    print(c, v)

dist = {}
for r in sku_results:
    dist[r['direction']] = dist.get(r['direction'], 0) + 1
print('\n=== 方向分布 ===', dist)

# ---------- 6. 写附件01 ----------
wb1 = openpyxl.Workbook()
ws1 = wb1.active
ws1.title = '调价与销量明细'
ws1.append(['棉朵BloomBaby · 历史调价与销量数据（2025-06~10，测算基准日2025-11-01）'])
ws1.append(['口径：价格为当地币种按2025-10均值汇率折算USD；销量为该渠道调价后4周周均件数；弹性测算仅采用"常态调价"事件，促销脉冲与清库调价不计入常态弹性'])
ws1.append(['SKU编码', '商品名称', '一级类目', '渠道', '国家', '调价日期', '调价前售价(USD)',
            '调价后售价(USD)', '调价幅度%', '调价前周均销量(件)', '调价后周均销量(件)',
            '销量变化%', '事件类型', '备注'])
for code, target_e, n_norm, note in TASK_SKUS:
    s = sku_map[code]
    for e in events_by_sku[code]:
        dp = (e['p2'] - e['p1']) / e['p1'] * 100
        dq = (e['q2'] - e['q1']) / e['q1'] * 100
        remark = ''
        if e['type'] == '常态调价' and events_by_sku[code][0] is e:
            remark = note
        elif e['type'] == '促销脉冲':
            remark = '促销期脉冲，测算时剔除'
        elif e['type'] == '清库调价':
            remark = '清库事件，不计入常态弹性'
        ws1.append([code, s['name'], s['cat1'], e['ch'], e['country'], e['date'],
                    e['p1'], e['p2'], round(dp, 2), e['q1'], e['q2'], round(dq, 2),
                    e['type'], remark])
ws2 = wb1.create_sheet('促销日历')
ws2.append(['促销窗口', '起', '止', '说明'])
for w in [('Prime Day', '2025-07-08', '2025-07-11', '亚马逊会员日'),
          ('秋促Prime Big Deal Days', '2025-10-07', '2025-10-08', '秋季促销'),
          ('双11预热', '2025-10-20', '2025-11-07', '大促预热，常规调价冻结'),
          ('双11大促', '2025-11-08', '2025-11-21', '调价冻结窗口'),
          ('黑五', '2025-11-28', '2025-12-02', '调价冻结窗口'),
          ('圣诞季', '2025-12-15', '2025-12-25', '季节性促销')]:
    ws2.append(list(w))
for wsx in wb1.worksheets:
    for row in wsx.iter_rows():
        for c in row:
            c.alignment = Alignment(vertical='center')
wb1.save(ROOT / 'attachments/附件01_历史调价与销量数据.xlsx')

# ---------- 7. 写附件02 ----------
wb2 = openpyxl.Workbook()
ws = wb2.active
ws.title = 'SKU价格成本底表'
ws.append(['棉朵BloomBaby · SKU当前售价/成本/毛利底线/竞品带（2025-11-01）'])
ws.append(['毛利率口径：(售价-采购成本-FBA头程/履约成本-售价×15%平台佣金)/售价；竞品带为同类目在售竞品均价区间'])
ws.append(['SKU编码', '商品名称', '一级类目', '生命周期', '当前售价(USD)', '采购成本(USD)',
           'FBA头程/履约(USD)', '平台佣金率', '现价毛利率%', '毛利底线%',
           '竞品带下限(USD)', '竞品带上限(USD)', '库龄风险'])
for r in sku_results:
    s = sku_map[r['code']]
    ws.append([r['code'], r['name'], r['cat1'], r['lifecycle'], r['p0'], s['cost'],
               s['headway'], PLATFORM_FEE_RATE, r['m0'], r['floor'],
               r['band_lo'], r['band_hi'], r['age_risk']])
wb2.save(ROOT / 'attachments/附件02_SKU价格成本与毛利底线.xlsx')

# ---------- 8. 写附件03（规则） ----------
wb3 = openpyxl.Workbook()
ws = wb3.active
ws.title = '弹性测算与应用规则'
ws.append(['棉朵BloomBaby · 价格弹性测算与应用规则（2025-10-15版，定价委员会批准）'])
ws.append(['规则编号', '规则名称', '规则内容'])
rules = [
    ('PE-01', '弹性公式', '点弹性E_point=((Q2-Q1)/Q1)/((P2-P1)/P1)；弧弹性(中点公式)E_arc=((Q2-Q1)/((Q1+Q2)/2))/((P2-P1)/((P1+P2)/2))；Q为周均销量，P为调价后/前售价。正常品弹性为负值，分级取|E|'),
    ('PE-02', 'SKU弹性取值', 'SKU弹性=该SKU全部"常态调价"事件弧弹性绝对值的算术平均；"促销脉冲"与"清库调价"事件一律不计入'),
    ('PE-03', '弹性分级', '|E|<0.8→I级需求刚性；0.8≤|E|<1.2→II级弹性适中；|E|≥1.2→III级弹性敏感'),
    ('PE-04', '方向规则', 'I级→优先提价；II级→维持现价并进入测试；III级→优先降价拉动销量；III级且库龄风险=高→清库处理'),
    ('PE-05', '提价约束', '提价候选幅度=现价+3%；新价须≤竞品带上限且新毛利率≥毛利底线，否则维持'),
    ('PE-06', '降价约束', '降价候选幅度=现价-8%；新价须≥竞品带下限且新毛利率≥毛利底线，否则维持并转促销/组合策略'),
    ('PE-07', '清库规则', '清库候选价=现价×75%；仅适用于III级且库龄风险=高SKU；清库价不受竞品带下限约束但须标注清库批次'),
    ('PE-08', '品类均值', '品类弹性=该品类全部在测SKU弹性值的算术平均，用于品类级价格策略参考'),
    ('PE-09', '数据剔除', '促销窗口（见附件01促销日历）内的销量为脉冲数据；常态弹性须剔除；双11预热期起常规调价冻结'),
    ('PE-10', '交付要求', '输出《商品价格弹性测算与应用建议表》：含测算口径、SKU弹性明细、品类汇总、调价建议清单四部分'),
]
for r in rules:
    ws.append(list(r))
wb3.save(ROOT / 'attachments/附件03_价格弹性分级与应用规则.xlsx')

# ---------- 9. 写附件04 ----------
wb4 = openpyxl.Workbook()
ws = wb4.active
ws.title = '决策约束与审批权限'
ws.append(['棉朵BloomBaby · 调价决策约束与审批权限（2025-10-15版，定价委员会批准）'])
ws.append(['约束编号', '约束类型', '内容'])
cons = [
    ('DC-01', '审批权限',
     '调价幅度绝对值≤3%：定价专员直接执行；3%~8%：区域运营经理审批；大于8%或清库折扣≥15%：VP/定价委员会审批'),
    ('DC-02', '毛利红线',
     '任何调价后毛利率不得低于附件02对应SKU毛利底线；触及底线的方案自动降级为维持现价'),
    ('DC-03', '竞品带红线',
     '常规调价后售价须落在附件02竞品价格带内；清库价不受带下限约束但须标注清库批次与截止日期'),
    ('DC-04', '调价冻结窗口',
     '双11预热期（2025-10-20起）、双11大促（11-08~11-21）、黑五（11-28~12-02）为常规调价冻结窗口，建议执行时点须避开'),
    ('DC-05', '汇率口径',
     '跨渠道价格比较统一折算USD，汇率锚点：USD/CNY 7.10、EUR/CNY 7.80、MXN/CNY 0.41（2025-10均值）'),
    ('DC-06', '数据口径',
     '弹性测算窗口为调价前后各4周周均销量；促销脉冲与清库事件不计入常态弹性（规则PE-02/PE-09）'),
]
for r in cons:
    ws.append(list(r))
for row in ws.iter_rows():
    for c in row:
        c.alignment = Alignment(vertical='center', wrap_text=True)
wb4.save(ROOT / 'attachments/附件04_调价决策约束与审批权限.xlsx')
# ---------- 10. 写交付物 xlsx ----------
wbk = openpyxl.Workbook()
# Sheet1 测算口径
w = wbk.active
w.title = '测算口径'
w.append(['商品价格弹性测算与应用建议表（测算基准日 2025-11-01）'])
w.append([])
w.append(['项目', '内容'])
w.append(['数据来源', '附件01历史调价与销量数据（27个SKU、89条调价事件）、附件02价格成本底表、附件03弹性规则PE-01~10、附件04决策约束DC-01~06'])
w.append(['弹性公式', '弧弹性(中点) E_arc=((Q2-Q1)/((Q1+Q2)/2)) / ((P2-P1)/((P1+P2)/2))；点弹性 E_point=((Q2-Q1)/Q1)/((P2-P1)/P1)'])
w.append(['SKU弹性取值', '全部"常态调价"事件弧弹性绝对值的算术平均；促销脉冲与清库事件剔除'])
w.append(['弹性分级', 'I级 |E|<0.8 需求刚性；II级 0.8≤|E|<1.2 弹性适中；III级 |E|≥1.2 弹性敏感'])
w.append(['方向规则', 'I级提价+3%、II级维持、III级降价-8%；III级且库龄风险=高→清库价×75%'])
w.append(['约束校验', '提价：新价≤竞品带上限且毛利率≥毛利底线；降价：新价≥竞品带下限且毛利率≥毛利底线'])
w.append(['毛利口径', '(售价-采购成本-FBA头程/履约-售价×15%平台佣金)/售价'])

# Sheet2 SKU弹性明细
w = wbk.create_sheet('SKU弹性明细')
w.append(['SKU编码', '商品名称', '一级类目', '生命周期', '有效事件数', '弧弹性|E|', '点弹性|E|',
          '弹性分级', '现价(USD)', '到岸成本(USD)', '现价毛利率%', '毛利底线%',
          '竞品带下限', '竞品带上限', '建议方向', '建议新价(USD)', '新价毛利率%', '审批层级', '建议理由'])
for r in sku_results:
    w.append([r['code'], r['name'], r['cat1'], r['lifecycle'], r['n_events'], r['e_arc'],
              r['e_pt'], r['grade'], r['p0'], r['landed'], r['m0'], r['floor'],
              r['band_lo'], r['band_hi'], r['direction'], r['new_price'],
              r['new_margin'], r['approval'], r['reason']])

# Sheet3 品类汇总
w = wbk.create_sheet('品类汇总')
w.append(['一级类目', 'SKU数', '品类弹性均值|E|', 'I级数', 'II级数', 'III级数',
          '提价数', '维持数', '降价数', '清库数'])
dir_keys = ['提价', '维持', '降价', '清库']
for c, v in sorted(cat_stats.items()):
    g = {'I': 0, 'II': 0, 'III': 0}
    for r in sku_results:
        if r['cat1'] == c:
            g[r['gcode']] += 1
    w.append([c, v['n'], v['e_mean'], g['I'], g['II'], g['III'],
              v['dirs'].get('提价', 0), v['dirs'].get('维持', 0),
              v['dirs'].get('降价', 0), v['dirs'].get('清库', 0)])
w.append([])
w.append(['全品牌合计', len(sku_results),
          round(sum(r['e_arc'] for r in sku_results) / len(sku_results), 3),
          sum(1 for r in sku_results if r['gcode'] == 'I'),
          sum(1 for r in sku_results if r['gcode'] == 'II'),
          sum(1 for r in sku_results if r['gcode'] == 'III'),
          dist.get('提价', 0), dist.get('维持', 0), dist.get('降价', 0), dist.get('清库', 0)])

# Sheet4 调价建议清单
w = wbk.create_sheet('调价建议清单')
w.append(['执行批次', 'SKU编码', '商品名称', '现价(USD)', '建议新价(USD)', '幅度%',
          '毛利率变化', '审批层级', '建议执行窗口', '备注'])
for r in sorted(sku_results, key=lambda x: (x['direction'], x['code'])):
    if r['direction'] == '维持':
        continue
    pct = r['rule_pct']
    batch = ('批次A·定价专员执行(≤3%免审批)' if abs(pct) <= 3
             else '批次B·区域运营经理审批(3%~8%)' if abs(pct) <= 8
             else '批次C·VP/定价委员会审批(>8%或清库)')
    win = ('2025-11-22~11-27（避开双11预热/大促/黑五冻结，次选12-03~12-14）'
           if r['direction'] in ('提价', '降价')
           else '2025-11-22~11-27（避开冻结；季节SKU须圣诞季12-15前完成清库）')
    w.append([batch, r['code'], r['name'], r['p0'], r['new_price'], pct,
              f"{r['m0']}%→{r['new_margin']}%", r['approval'], win, r['reason']])

for wsx in wbk.worksheets:
    for row in wsx.iter_rows():
        for c in row:
            c.alignment = Alignment(vertical='center', wrap_text=(wsx.title != 'SKU弹性明细'))
wbk.save(ROOT / 'deliverables/商品价格弹性测算与应用建议表.xlsx')

# ---------- 11. derived.json ----------
out = {
    'skus': sku_results,
    'cat_stats': cat_stats,
    'dist': dist,
    'total_skus': len(sku_results),
    'total_events': sum(len(events_by_sku[c]) for c, _, _, _ in TASK_SKUS),
    'e_min': min(r['e_arc'] for r in sku_results),
    'e_max': max(r['e_arc'] for r in sku_results),
    'e_mean_all': round(sum(r['e_arc'] for r in sku_results) / len(sku_results), 3),
}
json.dump(out, open(ROOT / 'tmp/derived.json', 'w'), ensure_ascii=False, indent=1)
print('DONE. events:', out['total_events'], 'E range:', out['e_min'], '-', out['e_max'],
      'mean:', out['e_mean_all'], 'dist:', dist)
