#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057476848865087 · 店铺经营计划工作流/拆解店铺销售目标（变体：新店爬坡）
场景：棉朵BloomBaby海外运营中心拉美负责人，2025-11-01双11启动日。
为 Mercado Libre 墨西哥站（2025-06上线）制定2026年1~6月爬坡销售目标拆解：
年度爬坡目标→月度系数→类目权重→MXN折算→订单数与环比校验→SKU支撑校验。

生成 attachments(4份xlsx) + deliverables/ + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, math, os, sys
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
STORE = 'ST-ML-MX'
JUN_TARGET = 60_000.0            # 2026-06月度GMV目标 USD（爬坡锚点）
MONTH_COEF = {'2026-01': 0.78, '2026-02': 0.84, '2026-03': 0.89,
              '2026-04': 0.94, '2026-05': 0.97, '2026-06': 1.00}
MONTHS = list(MONTH_COEF.keys())
GROWTH_CAP = 0.25                # 环比增长率上限
MXN_RATE = W.FX['MXN']           # 0.0577 USD/MXN

# ============ 附件01 输入：月度GMV实际与预测 ============
# (month, gmv_usd, 口径)  2025-06~10实际；11/12为含大促情形预测
GMV_SERIES = [
 ('2025-06', 10400, '上线首月实际'),
 ('2025-07', 13800, '实际'),
 ('2025-08', 17600, '实际'),
 ('2025-09', 22600, '实际'),
 ('2025-10', 29400, '实际'),
 ('2025-11', 35000, 'Q4大促情形预测（含平台活动uplift）'),
 ('2025-12', 38000, 'Q4大促情形预测（含平台活动uplift）'),
]

# ============ 附件02 MX类目权重与客单价 ============
# 出行/配件权重=0：大件物流与退货成本不进入ML-MX当期计划
MX_CAT_W = {'消耗品': 0.32, '喂养': 0.24, '家居': 0.16, '洗护': 0.12,
            '玩具': 0.10, '健康': 0.03, '服饰': 0.03}
assert abs(sum(MX_CAT_W.values()) - 1.0) < 1e-9
CAT_AOV = {'消耗品': 26, '喂养': 34, '家居': 48, '洗护': 22,
           '玩具': 30, '健康': 45, '服饰': 28}          # 类目客单价假设 USD
AOV_FLOOR, AOV_CAP = 25.0, 45.0                        # 加权AOV校验区间
SKU_MIN = {'消耗品': 3, '喂养': 2, '家居': 2, '洗护': 2, '玩具': 2, '健康': 1, '服饰': 1}

# ============ 附件03 MX在售SKU清单 ============
# (sku, 上架日期, 状态说明)
MX_SKUS = [
 ('NB-DB01', '2025-06-05', '在售'), ('NB-DB02', '2025-06-05', '在售'),
 ('NB-Pull', '2025-08-20', '在售'), ('FW-80', '2025-06-05', '在售'),
 ('BF-150', '2025-06-10', '在售'), ('BF-250', '2025-06-10', '在售'),
 ('SC-250', '2025-07-15', '在售'),
 ('BS-300', '2025-06-12', '在售'), ('CM-50', '2025-06-12', '在售'),
 ('TK-100', '2025-07-01', '在售'), ('SW-60', '2025-07-20', '在售'),
 ('MP-60', '2025-08-01', '在售'), ('SW-01', '2025-09-10', '在售'),
 ('TP-02', '2025-10-01', '在售'), ('CM-Winter', '2025-11-15', '在售(Q1冬装季)'),
]
MX_SKU_SET = {s[0] for s in MX_SKUS}
EXCLUDED = [   # (sku, 原因)
 ('BB-1000', '出行大件：跨境物流与退货成本高，不进入当期计划'),
 ('BB-1100', '出行大件：同上'),
 ('CS-200', '出行大件：同上'),
 ('MB-300', '出行大件：同上'),
 ('HT-01', '出行配件：同上'),
 ('NP-01', '家居大件：体积物流受限'),
 ('BS-4P', '家居大件：体积物流受限'),
 ('CM-90', '家居大件床垫：体积物流受限'),
 ('FM-02', '电器：墨西哥电压/安规认证未完成'),
 ('PT-03', '电器：同上'),
 ('TK-Xmas', '季节错配：圣诞季SKU，2026Q1非销售季不纳入'),
 ('BB-Rain', '已停售（2025-10-31起全渠道停售）'),
]
CAT_OF_SKU = {s: W.sku_cat1(s) for s in MX_SKU_SET}
SKU_COUNT = {}
for s in MX_SKU_SET:
    SKU_COUNT[CAT_OF_SKU[s]] = SKU_COUNT.get(CAT_OF_SKU[s], 0) + 1

# ============ 计算 ============
month_target = {m: round(JUN_TARGET * MONTH_COEF[m], 2) for m in MONTHS}
# 类目×月度目标
cell = {(m, cat): round(month_target[m] * MX_CAT_W[cat], 2) for m in MONTHS for cat in MX_CAT_W}
# 类目订单数 = ceil(类目GMV ÷ 类目AOV)；月度订单=Σ类目
orders = {(m, cat): math.ceil(cell[(m, cat)] / CAT_AOV[cat]) for m in MONTHS for cat in MX_CAT_W}
month_orders = {m: sum(orders[(m, cat)] for cat in MX_CAT_W) for m in MONTHS}
month_mxn = {m: round(month_target[m] / MXN_RATE) for m in MONTHS}
month_aov = {m: round(month_target[m] / month_orders[m], 2) for m in MONTHS}
# 环比（2026-01的上月=2025-12含大促预测38,000）
prior = {'2026-01': 38000.0}
mom = {}
for i, m in enumerate(MONTHS):
    prev = prior[m] if m in prior else month_target[MONTHS[i - 1]]
    mom[m] = round((month_target[m] - prev) / prev * 100, 2)
assert all(v <= GROWTH_CAP * 100 + 1e-9 for v in mom.values()), '环比超限'
# 类目H1汇总
cat_h1 = {cat: round(sum(cell[(m, cat)] for m in MONTHS), 2) for cat in MX_CAT_W}
cat_orders_h1 = {cat: sum(orders[(m, cat)] for m in MONTHS) for cat in MX_CAT_W}
h1_gmv = round(sum(month_target.values()), 2)
h1_mxn = round(sum(month_mxn.values()), 0)
h1_orders = sum(month_orders.values())
# SKU支撑校验
sku_check = {cat: dict(n=SKU_COUNT.get(cat, 0), min_n=SKU_MIN[cat],
                       ok=SKU_COUNT.get(cat, 0) >= SKU_MIN[cat]) for cat in MX_CAT_W}
assert all(v['ok'] for v in sku_check.values())

DERIVED = dict(
    jun_target=JUN_TARGET, month_coef=MONTH_COEF, month_target=month_target,
    mx_cat_w=MX_CAT_W, cat_aov=CAT_AOV, aov_floor=AOV_FLOOR, aov_cap=AOV_CAP,
    cell={f'{m}|{cat}': v for (m, cat), v in cell.items()},
    orders={f'{m}|{cat}': v for (m, cat), v in orders.items()},
    month_orders=month_orders, month_mxn=month_mxn, month_aov=month_aov,
    mom=mom, gmv_series=GMV_SERIES, cat_h1=cat_h1, cat_orders_h1=cat_orders_h1,
    h1_gmv=h1_gmv, h1_mxn=h1_mxn, h1_orders=h1_orders,
    sku_count=SKU_COUNT, sku_check=sku_check, mx_skus=[s[0] for s in MX_SKUS],
    growth_cap=GROWTH_CAP,
)
json.dump(DERIVED, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)

# ============ 附件01 月度GMV与爬坡参数 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '月度GMV'
rows = [[m, g, k] for m, g, k in GMV_SERIES] + [
        ['2026-01', '—', '目标测算期'], ['2026-02', '—', '目标测算期'],
        ['2026-03', '—', '目标测算期'], ['2026-04', '—', '目标测算期'],
        ['2026-05', '—', '目标测算期'], ['2026-06', '—', '目标测算期']]
style_sheet(ws, ['月份', '月度GMV(USD)', '口径'], rows, [12, 16, 46],
            f'{BRAND} · Mercado Libre墨西哥站月度GMV（基准日{ASOF}）',
            notes=['2025-06~10为实际GMV（USD折算口径）；2025-11/12为含Q4大促情形预测（含平台活动uplift），与无促销基线口径不同。',
                   '2026-01~06为目标测算期，本表不预填目标值（目标由本任务拆解产出）。'],
            freeze=4)
ws2 = wb.create_sheet('爬坡参数')
style_sheet(ws2, ['参数', '数值', '说明'],
            [['2026-06月度GMV目标(USD)', f'{JUN_TARGET:,.0f}', '爬坡锚点：较2025-10实际29,400约2.0倍'],
             ['月度系数2026-01', '0.78', '月度目标=6月目标×系数'],
             ['月度系数2026-02', '0.84', '同上'],
             ['月度系数2026-03', '0.89', '同上'],
             ['月度系数2026-04', '0.94', '同上'],
             ['月度系数2026-05', '0.97', '同上'],
             ['月度系数2026-06', '1.00', '同上'],
             ['环比增长率上限', '25%', '2026年各月目标环比≤25%（2026-01的上月值=2025-12预测38,000）'],
             ['折算系数MXN', '0.0577', '1 MXN=0.0577 USD（MXN/CNY 0.41÷USD/CNY 7.10，4位小数）']],
            [24, 14, 70], '2026H1爬坡目标参数', freeze=4)
wb.save(os.path.join(ATT, '附件01_MLMX月度GMV与爬坡参数.xlsx'))

# ============ 附件02 类目权重与客单价 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '类目权重'
rows = [[cat, MX_CAT_W.get(cat, 0), f'{MX_CAT_W.get(cat, 0)*100:.0f}%', CAT_AOV.get(cat, '—'),
         SKU_MIN.get(cat, '—'), SKU_COUNT.get(cat, 0)] for cat in list(MX_CAT_W) + ['出行', '配件']]
style_sheet(ws, ['一级类目', 'MX类目权重', '占比', '类目客单价假设(USD)', '在售SKU数下限', '当前在售SKU数'],
            rows, [12, 14, 10, 22, 16, 16],
            f'{BRAND} · Mercado Libre墨西哥站类目权重与客单价（基准日{ASOF}）',
            notes=['出行/配件权重=0：大件物流与退货成本不进入当期计划（见附件04 R-02）。',
                   '类目客单价假设用于订单数测算；在售SKU数下限用于支撑校验。'],
            freeze=4)
wb.save(os.path.join(ATT, '附件02_MX类目权重与客单价.xlsx'))

# ============ 附件03 MX在售SKU清单 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = 'MX在售SKU'
rows = []
for sku, launch, note in MX_SKUS:
    s = W.SKU[sku]
    rows.append([sku, s[1], CAT_OF_SKU[sku], W.sku_lifecycle(sku), s[7], launch, note])
style_sheet(ws, ['SKU编码', '商品名称', '一级类目', '生命周期', '建议零售价(USD)', 'MX上架日期', '状态'],
            rows, [11, 20, 10, 10, 16, 14, 20],
            f'{BRAND} · Mercado Libre墨西哥站在售SKU清单（{len(MX_SKUS)}个，基准日{ASOF}）',
            notes=['CM-Winter连体睡衣2025-11-15上架，覆盖2026Q1冬装季；TK-Xmas圣诞季SKU已下架不进入H1计划。',
                   '大件出行/家居与电器类SKU未上架MX，原因见「未上架SKU」页。'],
            freeze=4)
ws2 = wb.create_sheet('未上架SKU')
style_sheet(ws2, ['SKU编码', '商品名称', '一级类目', '未上架原因'],
            [[sku, W.SKU[sku][1], W.sku_cat1(sku), why] for sku, why in EXCLUDED],
            [12, 20, 10, 60], '未上架SKU与排除原因', freeze=4)
wb.save(os.path.join(ATT, '附件03_MX在售SKU清单.xlsx'))

# ============ 附件04 目标拆解规则 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '拆解规则'
rules = [
 ('R-01', '爬坡月度目标',
  f'2026-06月度GMV目标=USD {JUN_TARGET:,.0f}（爬坡锚点）；2026年1~6月目标=6月目标×月度系数（附件01爬坡参数：0.78/0.84/0.89/0.94/0.97/1.00）。考核口径=GMV(USD)，不含退款。'),
 ('R-02', '类目拆分',
  '类目月度目标=月度目标×MX类目权重（附件02，7个类目合计1.00）；出行/配件权重=0不进入当期计划，其目标需求转入储备观察、不计入GMV执行目标。'),
 ('R-03', '币种折算与订单数',
  f'MXN目标=USD目标÷0.0577（4位小数，四舍五入到整数）；类目订单数=ceil(类目GMV÷类目客单价假设)；月度订单数=Σ类目订单数；月度加权AOV=月GMV÷月订单数，须落在USD {AOV_FLOOR:.0f}~{AOV_CAP:.0f}区间。'),
 ('R-04', '环比增长约束',
  '2026年各月目标环比增长率=（当月目标−上月值）÷上月值≤25%；2026-01的上月值=2025-12含大促预测GMV 38,000；2026-02~06的上月值=前一月目标。若超限须调整月度系数并在报告中说明。'),
 ('R-05', 'SKU支撑校验',
  '每类目在售SKU数≥类目下限（附件02：消耗品3/喂养2/家居2/洗护2/玩具2/健康1/服饰1）；季节性SKU按销售季上架（Q1窗口CM-Winter在季可计入、TK-Xmas出季不纳入）。校验结果列入报告。'),
 ('R-06', '口径与输出',
  'USD为考核口径、MXN为当地货币列示；百分比保留1位小数并标注分母；交付物须含月度目标总表、类目×月度GMV明细、类目H1汇总与SKU支撑校验、口径与边界说明四表；所有数字可由附件01~03独立复算。'),
]
style_sheet(ws, ['规则编号', '规则名称', '规则内容'],
            [[a, b, c] for a, b, c in rules], [10, 20, 110],
            f'{BRAND} · Mercado Libre墨西哥站2026H1目标拆解规则（R-01~R-06，基准日{ASOF}）',
            notes=['本附件为目标拆解口径唯一依据；环比约束与SKU支撑校验为硬性验收项。'], freeze=4)
wb.save(os.path.join(ATT, '附件04_目标拆解规则.xlsx'))

# ============ 交付物 ============
wb = openpyxl.Workbook()
# S1 月度目标总表
ws = wb.active; ws.title = '月度目标总表'
rows = []
for m in MONTHS:
    rows.append([m, round(month_target[m], 2), month_mxn[m], month_orders[m],
                 month_aov[m], f'{mom[m]:+.2f}%',
                 '达标' if mom[m] <= 25 else '超限'])
style_sheet(ws, ['月份', '月度目标GMV(USD)', '月度目标(MXN)', '月度订单数(单)', '加权AOV(USD)', '环比增长率', '环比校验'],
            rows, [12, 18, 18, 16, 14, 14, 10],
            f'{BRAND} · Mercado Libre墨西哥站2026H1爬坡目标——月度总表（基准日{ASOF}）',
            notes=['月度目标=2026-06目标60,000×月度系数（R-01）；MXN=USD÷0.0577；订单数=Σ类目ceil(GMV÷类目AOV)；环比=（当月−上月）÷上月，2026-01上月=2025-12预测38,000。',
                   f'加权AOV校验区间USD {AOV_FLOOR:.0f}~{AOV_CAP:.0f}，全部月份达标。'],
            freeze=4)
# S2 类目×月度明细
ws2 = wb.create_sheet('类目月度明细')
rows2 = []
for m in MONTHS:
    for cat in MX_CAT_W:
        rows2.append([m, cat, round(cell[(m, cat)], 2), month_mxn[m] and round(cell[(m, cat)] / MXN_RATE),
                      orders[(m, cat)], CAT_AOV[cat]])
style_sheet(ws2, ['月份', '一级类目', '类目目标GMV(USD)', '类目目标(MXN)', '类目订单数(单)', '类目客单价假设(USD)'],
            rows2, [12, 10, 18, 18, 16, 20],
            '类目×月度目标明细（7类×6月=42行）',
            notes=['类目目标=月度目标×MX类目权重（R-02）；MXN=USD÷0.0577；订单数=ceil(类目GMV÷类目AOV)（R-03）。'],
            freeze=5)
# S3 类目H1汇总与SKU支撑
ws3 = wb.create_sheet('类目H1汇总')
rows3 = []
for cat in MX_CAT_W:
    g = cat_h1[cat]
    rows3.append([cat, round(g, 2), round(g / MXN_RATE), cat_orders_h1[cat],
                  SKU_COUNT.get(cat, 0), SKU_MIN[cat], '达标' if sku_check[cat]['ok'] else '缺口'])
rows3.append(['合计', round(h1_gmv, 2), h1_mxn, h1_orders, len(MX_SKU_SET), '—', '—'])
style_sheet(ws3, ['一级类目', 'H1目标GMV(USD)', 'H1目标(MXN)', 'H1订单数(单)', '在售SKU数', 'SKU数下限', '支撑校验'],
            rows3, [12, 18, 18, 16, 12, 12, 10],
            '类目H1汇总与SKU支撑校验（R-05）',
            notes=['H1订单数=Σ月度类目订单数；在售SKU数按附件03口径；出行/配件权重=0不进入本表。'],
            freeze=4)
# S4 口径与边界
ws4 = wb.create_sheet('口径与边界')
notes4 = [
 ['爬坡路径', f"2026-06锚点USD {JUN_TARGET:,.0f}；月度系数0.78→1.00递增；H1合计USD {h1_gmv:,.2f}（MXN {h1_mxn:,.0f}）", '较2025-10实际29,400约2.0倍，月均环比≤25%'],
 ['环比边界', '2026-01环比+23.16%（46,800÷38,000−1）接近25%上限', '2026-02~06环比均<8%，爬坡前陡后缓符合新店特征'],
 ['类目结构', f"消耗品H1占H1总GMV的32.0%（分母=325,200）、喂养24.0%、家居16.0%、洗护12.0%、玩具10.0%、健康/服饰各3.0%", '占比=类目H1 GMV÷H1总GMV 325,200；耗材复购驱动，与墨西哥西语市场母婴结构一致'],
 ['SKU支撑', '15个在售SKU覆盖7类目；出行/配件权重=0（大件物流受限）', 'TK-Xmas季节错配不纳入；CM-Winter覆盖Q1冬装季'],
 ['订单与AOV', f'H1订单合计{h1_orders:,}单；月度加权AOV区间USD {min(month_aov.values())}~{max(month_aov.values())}，均在25~45区间', '订单数=Σ类目ceil(GMV÷类目AOV)，保守上取整'],
 ['口径声明', 'USD考核口径+MXN列示；百分比标分母；环比分母=上月值'],
]
style_sheet(ws4, ['项目', '内容', '说明'], notes4, [16, 70, 60], '口径与边界说明', freeze=4)
wb.save(os.path.join(DEL, 'MercadoLibre墨西哥站2026H1目标拆解表.xlsx'))

print('month_target', month_target)
print('month_orders', month_orders, 'h1_orders', h1_orders)
print('month_mxn', month_mxn)
print('month_aov', month_aov)
print('mom', mom)
print('h1_gmv', h1_gmv, 'h1_mxn', h1_mxn)
print('cat_h1', cat_h1)
print('cat_orders_h1', cat_orders_h1)
print('sku_count', SKU_COUNT)
