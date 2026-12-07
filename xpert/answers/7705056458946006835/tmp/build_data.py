#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056458946006835 · 店铺经营计划工作流/拆解店铺销售目标
场景：棉朵BloomBaby海外运营中心经营计划分析师，2025-11-01双11启动日。
集团2025年Q4（11-12月）GMV目标 USD 4,500,000，按《Q4目标拆解规则》
拆解至 7家店铺 × 2个月 × 9个一级类目 三级粒度，并做新店爬坡校验与币种折算。

生成 attachments(5份xlsx) + deliverables/ + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', '..', '..', 'tmp', 'wave33'))
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', '..', '..', 'tmp'))
from wave33_common import style_sheet, save_wb, usd
import wave_68_common as W
import openpyxl

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

BRAND = '棉朵BloomBaby'
ASOF = '2025-11-01'
Q4_TARGET = 4_500_000.0                     # 集团Q4 GMV目标 USD
Q4M = ['2025-11', '2025-12']

# ---- 参数（权威值，同步写入附件01/05）----
STORE_WEIGHT = {'ST-AMZ-US': .32, 'ST-AMZ-DE': .19, 'ST-AMZ-UK': .12,
                'ST-SHOP': .12, 'ST-TT-US': .17, 'ST-TT-UK': .04, 'ST-ML-MX': .04}
assert abs(sum(STORE_WEIGHT.values()) - 1.0) < 1e-9
MONTH_COEF = {   # 渠道类型 → {月份: 系数}，两月合计=1.00
    'Amazon': {'2025-11': .54, '2025-12': .46},
    'TikTok': {'2025-11': .48, '2025-12': .52},
    'DTC':    {'2025-11': .50, '2025-12': .50},
    'ML':     {'2025-11': .55, '2025-12': .45},
}
CAT_ADJ = {'出行': 1.05, '消耗品': 1.00, '喂养': 0.95, '家居': 1.10,
           '洗护': 0.90, '玩具': 1.25, '健康': 0.95, '配件': 1.15, '服饰': 1.10}
NEW_STORE_CAP = 4.0     # 新店月度目标上限 = 最近完整月GMV × 4.00

# ============ 计算 ============
# 1) 店铺Q4目标
store_q4 = {c: round(Q4_TARGET * w, 2) for c, w in STORE_WEIGHT.items()}
assert abs(sum(store_q4.values()) - Q4_TARGET) < 0.01

# 2) 店铺×月度目标
store_month = {}   # (store, month) -> usd
for c, _n, _ch, _ccy, *_ in W.STORES:
    ch = _ch
    for m in Q4M:
        store_month[(c, m)] = round(store_q4[c] * MONTH_COEF[ch][m], 2)
for c in STORE_WEIGHT:
    assert abs(sum(store_month[(c, m)] for m in Q4M) - store_q4[c]) < 0.01

# 3) 类目结构系数：coef(store,cat) = share×adj / Σ(share×adj)
cat_coef = {}
for c in STORE_WEIGHT:
    ws = {cat: W.CAT_SHARES[c][cat] * CAT_ADJ[cat] for cat in W.CATS}
    tot = sum(ws.values())
    cat_coef[c] = {cat: ws[cat] / tot for cat in W.CATS}
    assert abs(sum(cat_coef[c].values()) - 1.0) < 1e-9

# 4) 店铺×月×类目目标
cell = {}
for c in STORE_WEIGHT:
    for m in Q4M:
        for cat in W.CATS:
            cell[(c, m, cat)] = round(store_month[(c, m)] * cat_coef[c][cat], 2)
# 勾稽：每店每月类目合计=月度目标（容差0.05，四舍五入尾差）
for c in STORE_WEIGHT:
    for m in Q4M:
        s = sum(cell[(c, m, cat)] for cat in W.CATS)
        assert abs(s - store_month[(c, m)]) < 0.15, (c, m, s, store_month[(c, m)])

# 5) 新店爬坡校验
new_check = {}
for c in W.NEW_STORES:
    cap = W.store_last_full(c) * NEW_STORE_CAP
    for m in Q4M:
        new_check[(c, m)] = dict(target=store_month[(c, m)], cap=round(cap, 2),
                                 pass_=store_month[(c, m)] <= cap + 1e-9,
                                 margin=round(cap - store_month[(c, m)], 2))
assert all(v['pass_'] for v in new_check.values()), '新店爬坡校验未通过'

# 6) 币种折算（USD → 当地货币）
local = {}
for c, _n, _ch, ccy, *_ in W.STORES:
    local[c] = {m: round(W.to_ccy(store_month[(c, m)], ccy)) for m in Q4M}
    local[c]['Q4'] = round(W.to_ccy(store_q4[c], ccy))

# 汇总指标（供 golden/spec）
q4_by_store = store_q4
total_nov = round(sum(store_month[(c, '2025-11')] for c in STORE_WEIGHT), 2)
total_dec = round(sum(store_month[(c, '2025-12')] for c in STORE_WEIGHT), 2)
# 各店铺Q4类目目标（两月合计）
store_cat_q4 = {c: {cat: round(sum(cell[(c, m, cat)] for m in Q4M), 2) for cat in W.CATS}
                for c in STORE_WEIGHT}
# 全集团类目Q4合计
cat_q4_total = {cat: round(sum(store_cat_q4[c][cat] for c in STORE_WEIGHT), 2) for cat in W.CATS}
# 权重变化最大的类目（调整系数 vs 基期占比方向）
biggest_up = sorted(W.CATS, key=lambda x: CAT_ADJ[x], reverse=True)[:3]
biggest_dn = sorted(W.CATS, key=lambda x: CAT_ADJ[x])[:2]

DERIVED = dict(
    q4_target=Q4_TARGET, store_weight=STORE_WEIGHT, month_coef=MONTH_COEF,
    cat_adj=CAT_ADJ, store_q4=q4_by_store, store_month={f'{c}|{m}': v for (c, m), v in store_month.items()},
    cat_coef={c: cat_coef[c] for c in STORE_WEIGHT},
    cell={f'{c}|{m}|{cat}': v for (c, m, cat), v in cell.items()},
    new_check={f'{c}|{m}': v for (c, m), v in new_check.items()},
    local=local, total_nov=total_nov, total_dec=total_dec,
    store_cat_q4=store_cat_q4, cat_q4_total=cat_q4_total,
    biggest_up=biggest_up, biggest_dn=biggest_dn,
    new_store_cap=NEW_STORE_CAP,
)
json.dump(DERIVED, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)

# ============ 附件01 店铺清单与权重参数 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '店铺清单与权重'
style_sheet(ws,
    ['店铺编码', '店铺名称', '渠道类型', '结算币种', '战略级别', '上线月份',
     'Q4权重系数', '最近完整月GMV(USD,2025-10)', '币种折算系数(1外币=K USD)', '备注'],
    [[c, n, ch, ccy, lv, la, STORE_WEIGHT[c], W.store_last_full(c), W.FX[ccy], note]
     for c, n, ch, ccy, lv, la, note in W.STORES],
    [13, 20, 10, 9, 10, 10, 12, 22, 22, 34],
    f'{BRAND} · 店铺清单与Q4目标权重参数（基准日{ASOF}）',
    notes=['权重系数合计=1.00，店铺Q4目标=集团Q4目标×权重系数（见附件04 R-01）。',
           '折算系数：USD=1.0000；EUR=1.0986（EUR/CNY 7.80÷USD/CNY 7.10）；GBP=1.2700；MXN=0.0577（MXN/CNY 0.41÷USD/CNY 7.10），均保留4位小数。',
           '新店定义：上线不足6个月（截至2025-11-01），当前为ST-TT-UK（2025-08上线）与ST-ML-MX（2025-06上线）。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件01_店铺清单与权重参数.xlsx'))

# ============ 附件02 近12个月店铺月度GMV ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '月度GMV'
rows = []
for c, n, ch, ccy, lv, la, note in W.STORES:
    rows.append([c, n, ch, ccy] + [W.MONTHLY[c].get(m, 0) for m in W.MONTHS_12]
                + [W.store_12m_total(c)])
hdr = ['店铺编码', '店铺名称', '渠道类型', '币种'] + W.MONTHS_12 + ['近12月合计(USD)']
style_sheet(ws, hdr, rows, [13, 20, 10, 8] + [11] * 13,
            f'{BRAND} · 店铺月度GMV（2024-11~2025-10，USD，基准日{ASOF}）',
            notes=['GMV统一折算为USD列示（折算系数见附件01）；上线前月份=0。',
                   '近12月合计为店铺类目结构占比的分母基础（见附件03）。'],
            freeze=4)
wb.save(os.path.join(ATT, '附件02_近12个月店铺月度GMV.xlsx'))

# ============ 附件03 店铺类目GMV结构 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '类目GMV结构'
rows = []
for c, n, ch, ccy, lv, la, note in W.STORES:
    tot = W.store_12m_total(c)
    rows.append([c, n] + [round(W.store_cat_gmv(c, cat), 0) for cat in W.CATS]
                + [tot] + [f'{W.CAT_SHARES[c][cat]*100:.0f}%' for cat in W.CATS])
hdr = ['店铺编码', '店铺名称'] + [f'{cat}GMV(USD)' for cat in W.CATS] + \
      ['12月GMV合计(USD)'] + [f'{cat}占比' for cat in W.CATS]
style_sheet(ws, hdr, rows, [13, 20] + [12] * 9 + [15] + [9] * 9,
            f'{BRAND} · 店铺×一级类目GMV结构（近12个月合计，USD，基准日{ASOF}）',
            notes=['类目GMV=店铺近12月GMV合计×类目占比（占比精确值用于计算，表内占比列为展示值）。',
                   '类目口径沿用SKU总表一级类目：出行/消耗品/喂养/家居/洗护/玩具/健康/配件/服饰。'],
            freeze=4)
wb.save(os.path.join(ATT, '附件03_店铺类目GMV结构.xlsx'))

# ============ 附件04 拆解规则 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '拆解规则'
rules = [
 ('R-01', '集团目标与店铺分配',
  '集团Q4（2025-11~12）GMV目标=USD 4,500,000。店铺Q4目标=集团目标×店铺权重系数；权重系数见附件01（合计1.00）。考核口径=GMV(USD)，不含退款。'),
 ('R-02', '月度拆分',
  '店铺月度目标=店铺Q4目标×月度分布系数。月度系数按渠道类型取值（附件05），同店铺两月系数合计=1.00；渠道类型对应：Amazon→Amazon系数、TikTok→TikTok系数、DTC→DTC系数、ML→ML系数。'),
 ('R-03', '类目结构系数',
  '类目结构系数(店铺,类目)=类目GMV占比(店铺,类目)×类目调整系数(类目)÷Σ[占比×调整系数]。占比=附件03类目GMV÷店铺12月合计；调整系数见附件05。系数按店铺分别归一化。'),
 ('R-04', '类目月度目标',
  '店铺×月×类目目标=店铺月度目标×类目结构系数(店铺,类目)。目标拆解最小粒度=店铺×月×类目（7店×2月×9类=126个单元格）。'),
 ('R-05', '新店爬坡校验',
  '上线不足6个月店铺（ST-TT-UK、ST-ML-MX）：任一月度目标≤最近完整月GMV(2025-10)×4.00。校验结果须列入报告；若超限须退回调整权重后重算。'),
 ('R-06', '币种折算',
  'USD为集团考核口径；当地货币目标=USD目标÷折算系数（1外币=K USD，系数保留4位小数，见附件01）。当地货币目标四舍五入到整数位。'),
 ('R-07', '取整与勾稽',
  'USD金额保留2位小数；各层合计=上层加总（类目合计→月度目标→店铺Q4目标→集团目标）；百分比保留1位小数并标注分母；校验差异≤USD 0.15视为勾稽相符。'),
]
style_sheet(ws, ['规则编号', '规则名称', '规则内容'],
            [[a, b, c] for a, b, c in rules], [10, 18, 110],
            f'{BRAND} · Q4销售目标拆解规则（R-01~R-07，基准日{ASOF}）',
            notes=['本附件为拆解口径唯一依据；与本规则冲突的其他口径不采用。'], freeze=4)
wb.save(os.path.join(ATT, '附件04_Q4目标拆解规则.xlsx'))

# ============ 附件05 月度分布与类目调整系数 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '月度分布系数'
rows = []
for ch in ['Amazon', 'TikTok', 'DTC', 'ML']:
    rows.append([ch, '2025-11', MONTH_COEF[ch]['2025-11'], '2025-12', MONTH_COEF[ch]['2025-12'], 1.00,
                 {'Amazon': '双11+黑五网一集中11月，12月圣诞尾货',
                  'TikTok': '12.12与圣诞送礼季集中12月',
                  'DTC': 'BFCM与圣诞季两头均衡',
                  'ML': 'El Buen Fin集中11月，12月圣诞/Nochebuena'}[ch]])
style_sheet(ws, ['渠道类型', '月份', '月度系数', '月份', '月度系数', '两月合计', '口径说明'],
            rows, [12, 10, 10, 10, 10, 10, 52],
            '渠道类型月度分布系数（Q4=2025-11~12）', freeze=4)
ws2 = wb.create_sheet('类目调整系数')
style_sheet(ws2, ['一级类目', 'Q4调整系数', '调整方向说明'],
            [[cat, CAT_ADJ[cat],
              {'出行': '换季出行+圣诞送礼需求上行', '消耗品': '常规复购基线',
               '喂养': '开学季前温和下行', '家居': '圣诞床品/家居场景上行',
               '洗护': '大促折扣敏感度低于均值', '玩具': '圣诞+万圣季明显上行',
               '健康': '体温计等监测需求平稳偏弱', '配件': '婴儿车雨罩等季节配件上行',
               '服饰': '圣诞连体衣/冬装上行'}[cat]] for cat in W.CATS],
            [12, 14, 46], '类目Q4调整系数（相对基期占比的战略调整因子）', freeze=4)
wb.save(os.path.join(ATT, '附件05_月度分布与类目调整系数.xlsx'))

# ============ 交付物 ============
wb = openpyxl.Workbook()
# S1 店铺×月度目标
ws = wb.active; ws.title = '店铺月度目标'
rows = []
for c, n, ch, ccy, lv, la, note in W.STORES:
    for m in Q4M:
        usd_t = store_month[(c, m)]
        rows.append([c, n, ch, ccy, m, round(usd_t, 2),
                     round(W.to_ccy(usd_t, ccy)), f'{STORE_WEIGHT[c]*100:.2f}%'])
style_sheet(ws, ['店铺编码', '店铺名称', '渠道类型', '币种', '月份',
                 '月度目标GMV(USD)', '月度目标(当地货币)', '店铺Q4权重'],
            rows, [13, 20, 10, 8, 11, 18, 20, 12],
            f'{BRAND} · Q4销售目标拆解表——店铺×月度目标（基准日{ASOF}，考核口径USD）',
            notes=['月度目标=店铺Q4目标×渠道类型月度系数（R-02）；当地货币=USD÷折算系数（R-06）。',
                   '新店爬坡校验（R-05）：ST-TT-UK/ST-ML-MX各月度目标均≤最近完整月GMV×4.00，全部达标。'],
            freeze=5)
# S2 类目结构系数矩阵
ws2 = wb.create_sheet('类目结构系数')
rows2 = [[cat, CAT_ADJ[cat]] for cat in W.CATS]
style_sheet(ws2, ['一级类目', '调整系数'] + [n for c, n, *_ in W.STORES],
            rows2 + [[f'{c}系数合计', '—'] + [f'{sum(cat_coef[c].values()):.4f}' for c in STORE_WEIGHT]],
            [12, 12] + [13] * 7,
            '类目结构系数矩阵（店铺×类目，行=类目列=店铺）', freeze=4)
# 上面写法行列不对，改为矩阵：行=店铺 列=类目
ws2.delete_rows(1, ws2.max_row + 1)
rows2 = []
for c, n, ch, ccy, lv, la, note in W.STORES:
    rows2.append([c, n] + [f'{cat_coef[c][cat]*100:.2f}%' for cat in W.CATS])
style_sheet(ws2, ['店铺编码', '店铺名称'] + W.CATS,
            rows2, [13, 20] + [10] * 9,
            '店铺×类目结构系数（%），系数=占比×调整系数归一化（R-03）',
            notes=['每行系数合计=100.00%；系数已含类目调整系数与店铺占比结构。'], freeze=4)
# S3 店铺×月×类目明细
ws3 = wb.create_sheet('类目目标明细')
rows3 = []
for c, n, ch, ccy, lv, la, note in W.STORES:
    for m in Q4M:
        for cat in W.CATS:
            rows3.append([c, n, ch, m, cat, round(cell[(c, m, cat)], 2)])
style_sheet(ws3, ['店铺编码', '店铺名称', '渠道类型', '月份', '一级类目', '类目目标GMV(USD)'],
            rows3, [13, 20, 10, 11, 10, 18],
            f'{BRAND} · Q4销售目标三级拆解明细（店铺×月×类目，共{len(rows3)}行）',
            notes=['类目目标=店铺月度目标×类目结构系数（R-04）；每店每月9类合计=该店月度目标。'],
            freeze=5)
# S4 校验与口径
ws4 = wb.create_sheet('校验与口径')
chk = [
 ['集团Q4目标(USD)', f'{Q4_TARGET:,.2f}'],
 ['店铺Q4目标合计(USD)', f'{sum(store_q4.values()):,.2f}', '差异0.00，勾稽相符'],
 ['11月目标合计(USD)', f'{total_nov:,.2f}'],
 ['12月目标合计(USD)', f'{total_dec:,.2f}'],
 ['11+12月合计(USD)', f'{total_nov+total_dec:,.2f}', '差异0.00，勾稽相符'],
 ['明细单元格数', f'{len(rows3)}', '7店×2月×9类=126行+表头'],
 ['新店爬坡校验', '全部达标',
  'ST-TT-UK上限USD95,200/月（2025-10 GMV 23,800×4.00），最高月度目标93,600；ST-ML-MX上限USD117,600/月（29,400×4.00），最高99,000'],
 ['币种折算', 'EUR1.0986/GBP1.2700/MXN0.0577', '系数保留4位小数，当地货币目标四舍五入到整数'],
]
style_sheet(ws4, ['校验项', '结果', '说明'], chk, [22, 34, 80],
            '拆解校验与口径说明', freeze=4)
wb.save(os.path.join(DEL, 'Q4销售目标拆解表.xlsx'))

print('derived keys:', list(DERIVED.keys()))
print('total_nov', total_nov, 'total_dec', total_dec)
for c in STORE_WEIGHT:
    print(c, 'Q4=', store_q4[c], 'Nov=', store_month[(c, '2025-11')], 'Dec=', store_month[(c, '2025-12')],
          'localQ4=', local[c]['Q4'])
print('cat_q4_total', cat_q4_total)
