#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057361850142500 · 店铺经营计划工作流/规划店铺货品结构
场景：棉朵BloomBaby商品中心商品企划经理，2025-11-01双11启动日。
为 Amazon US 店铺制定 Q4（2025-11~12）货品结构与采购计划：
SKU角色矩阵、类目SKU数对照、补货数量（含MOQ/箱规/仓容校验）。

生成 attachments(4份xlsx) + deliverables/ + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, math, os, sys
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', '..', '..', 'tmp', 'wave33'))
sys.path.insert(0, os.path.join(os.path.join(os.path.dirname(__file__), '..', '..', '..', 'tmp')))
from wave33_common import style_sheet, save_wb, usd
import wave_68_common as W
import openpyxl

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

BRAND = '棉朵BloomBaby'
ASOF = '2025-11-01'
STORE = 'ST-AMZ-US'
Q4_TARGET = 1_440_000.0     # Amazon US Q4 GMV目标（与任务1拆解口径一致）

# ---- Amazon US Q4 类目GMV目标（按任务1同口径复算：权重.32×集团目标×类目系数）----
# 类目系数 = 类目占比×Q4调整系数归一化（W.Q4_CAT_ADJ 与任务1一致）
_ws = {cat: W.CAT_SHARES[STORE][cat] * W.Q4_CAT_ADJ[cat] for cat in W.CATS}
_ws_tot = sum(_ws.values())
CAT_COEF = {cat: _ws[cat] / _ws_tot for cat in W.CATS}
# Q4类目目标=11月+12月两个月度单元格之和（每月=店铺月度目标×类目系数，月度值保留2位），
# 与任务1「店铺×月×类目」126单元格拆解结果逐分对齐（ST-AMZ-US 11月777,600/12月662,400）。
NOV_T, DEC_T = 777_600.0, 662_400.0
CAT_Q4 = {cat: round(NOV_T * CAT_COEF[cat], 2) + round(DEC_T * CAT_COEF[cat], 2) for cat in W.CATS}
assert abs(sum(CAT_Q4.values()) - Q4_TARGET) < 0.02

# ---- SKU 数目标基准（Q4单品GMV基准，权威参数）----
SKU_BENCH = {'出行': 80000, '消耗品': 70000, '喂养': 40000, '家居': 40000,
             '洗护': 28000, '玩具': 35000, '健康': 22000, '配件': 20000, '服饰': 26000}
SKU_TARGET = {cat: math.ceil(CAT_Q4[cat] / SKU_BENCH[cat]) for cat in W.CATS}

# ============ Amazon US 在售SKU池 ============
# (sku, 周均销量件/周近90天, 上架日期, FBA美西在库, FBA在途, 库龄>180天占比)
POOL = [
 ('BB-1000', 3.2, '2024-04-10', 8, 4, 0.08),
 ('BB-1100', 1.4, '2024-05-20', 5, 2, 0.10),
 ('CS-200',  2.8, '2024-04-15', 9, 3, 0.12),
 ('MB-300',  4.5, '2024-06-01', 15, 5, 0.09),
 ('HT-01',   6.0, '2024-07-12', 30, 10, 0.22),
 ('NP-01',   3.0, '2024-05-08', 20, 8, 0.15),
 ('BS-4P',   5.5, '2024-04-22', 18, 6, 0.11),
 ('CM-90',   1.8, '2024-08-30', 3, 2, 0.07),
 ('MP-60',   8.0, '2024-05-15', 40, 12, 0.06),
 ('SW-01',   4.2, '2024-09-05', 10, 4, 0.13),
 ('NB-DB01', 95.0, '2024-03-20', 800, 200, 0.05),
 ('NB-DB02', 70.0, '2024-03-20', 600, 150, 0.08),
 ('NB-Pull', 55.0, '2025-08-25', 350, 100, 0.04),
 ('FW-80',   120.0, '2024-03-20', 1500, 400, 0.05),
 ('BF-150',  28.0, '2024-04-01', 120, 40, 0.07),
 ('BF-250',  22.0, '2024-04-01', 90, 30, 0.09),
 ('FM-02',   3.5, '2024-10-12', 15, 6, 0.10),
 ('SC-250',  18.0, '2025-09-05', 60, 20, 0.06),
 ('PT-03',   4.0, '2024-06-18', 25, 8, 0.24),
 ('BS-300',  60.0, '2024-03-25', 400, 100, 0.05),
 ('CM-50',   45.0, '2024-03-25', 350, 90, 0.06),
 ('TK-100',  14.0, '2024-05-30', 50, 16, 0.08),
 ('TK-Xmas', 16.0, '2024-10-01', 30, 10, 0.05),
 ('SW-60',   9.0, '2024-07-20', 25, 8, 0.09),
 ('TP-02',   11.0, '2024-08-15', 35, 10, 0.07),
 ('CM-Winter', 12.0, '2024-10-20', 20, 6, 0.08),
]
POOL_SKU = {p[0]: p for p in POOL}
assert len(POOL) == 26
FLAGSHIP = {'BB-1000', 'CM-90', 'TK-100', 'BF-150'}       # 品牌形象款清单
SEASON_Q4 = {'TK-Xmas', 'SW-01', 'CM-Winter'}             # Q4在售季的季节性SKU
AGED_CLEAR = 0.20                                        # 清仓款库龄阈值
NEW_DAYS = 90                                            # 新品上架天数阈值
COVER_DAYS = {'引流款': 45, '利润款': 60, '形象款': 30, '季节款': 45, '清仓款': 0}
FBA_CAP = 4000                                           # FBA美西库容上限（件）

def days_since(date_s):
    from datetime import date
    y, m, dd = map(int, date_s.split('-'))
    return (date(2025, 11, 1) - date(y, m, dd)).days

# ============ 角色判定（R-01优先级）============
def assign_roles():
    roles = {}
    # 1) 清仓款
    for sku, *_ in POOL:
        if POOL_SKU[sku][5] >= AGED_CLEAR:
            roles[sku] = '清仓款'
    # 2) 季节款（季节性且Q4在售季）
    for sku, *_ in POOL:
        if sku not in roles and W.sku_lifecycle(sku) == '季节性' and sku in SEASON_Q4:
            roles[sku] = '季节款'
    # 3) 形象款（品牌形象款清单 或 上架<90天）
    for sku, *_ in POOL:
        if sku not in roles and (sku in FLAGSHIP or days_since(POOL_SKU[sku][2]) < NEW_DAYS):
            roles[sku] = '形象款'
    # 4) 引流款：剩余SKU按类目内周均销量降序排名≤2（不足2个全取）
    by_cat = {}
    for sku, *_ in POOL:
        if sku not in roles:
            by_cat.setdefault(W.sku_cat1(sku), []).append(sku)
    for cat, skus in by_cat.items():
        ranked = sorted(skus, key=lambda s: -POOL_SKU[s][1])
        for s in ranked[:2]:
            roles[s] = '引流款'
    # 5) 利润款：其余
    for sku, *_ in POOL:
        if sku not in roles:
            roles[sku] = '利润款'
    return roles

ROLES = assign_roles()
ROLE_ORDER = ['清仓款', '季节款', '形象款', '引流款', '利润款']

# ============ 补货测算（R-02~R-04）============
def moq_tier(msrp):
    if msrp >= 50: return 5
    if msrp >= 15: return 24
    return 48

def buy_calc(sku):
    """返回 dict(target_stock, avail, need, boxes, units, moq, cost)"""
    p = POOL_SKU[sku]
    vel, _launch, stock, inbound, _aged = p[1], p[2], p[3], p[4], p[5]
    role = ROLES[sku]
    cover = COVER_DAYS[role]
    target = math.ceil(vel * cover / 7) if cover > 0 else 0
    avail = stock + inbound
    need_raw = max(0, target - avail)
    if role == '清仓款':
        need_raw = 0                      # R-03 清仓款不补货
    box = W.sku_box(sku)
    moq = moq_tier(W.sku_price(sku))
    if need_raw <= 0:
        return dict(target=target, avail=avail, need=0, boxes=0, units=0, moq=moq, cost=0.0)
    boxes = math.ceil(need_raw / box)
    units = boxes * box
    if units < moq:                       # MOQ校验：不足则按MOQ向上取整到箱规
        boxes = math.ceil(moq / box)
        units = boxes * box
    cost = round(units * W.sku_cost(sku), 2)
    return dict(target=target, avail=avail, need=need_raw, boxes=boxes, units=units,
                moq=moq, cost=cost)

BUYS = {sku: buy_calc(sku) for sku, *_ in POOL}
BUY_LIST = [s for s in BUYS if BUYS[s]['units'] > 0]
TOTAL_UNITS = sum(BUYS[s]['units'] for s in BUY_LIST)
TOTAL_BOXES = sum(BUYS[s]['boxes'] for s in BUY_LIST)
TOTAL_COST = round(sum(BUYS[s]['cost'] for s in BUY_LIST), 2)
TOTAL_TARGET_STOCK = sum(BUYS[s]['target'] for s in BUYS)
CAP_OK = TOTAL_TARGET_STOCK <= FBA_CAP

# 类目结构对照
CAT_LISTED = {}
for sku, *_ in POOL:
    CAT_LISTED[W.sku_cat1(sku)] = CAT_LISTED.get(W.sku_cat1(sku), 0) + 1
CAT_GAP = {cat: SKU_TARGET[cat] - CAT_LISTED.get(cat, 0) for cat in W.CATS}

ROLE_COUNT = {r: sum(1 for s in ROLES.values() if s == r) for r in ROLE_ORDER}

DERIVED = dict(
    cat_q4=CAT_Q4, cat_coef=CAT_COEF, sku_target=SKU_TARGET, sku_bench=SKU_BENCH,
    roles=ROLES, role_count=ROLE_COUNT, buys={s: BUYS[s] for s in BUYS},
    buy_list=BUY_LIST, total_units=TOTAL_UNITS, total_boxes=TOTAL_BOXES,
    total_cost=TOTAL_COST, total_target_stock=TOTAL_TARGET_STOCK, fba_cap=FBA_CAP,
    cap_ok=CAP_OK, cat_listed=CAT_LISTED, cat_gap=CAT_GAP,
    cover_days=COVER_DAYS, pool_size=len(POOL),
)
json.dump(DERIVED, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)

# ============ 附件01 Amazon US Q4类目GMV目标 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = 'Q4类目GMV目标'
rows = [[cat, round(CAT_Q4[cat], 2), f'{CAT_Q4[cat]/Q4_TARGET*100:.1f}%',
         SKU_TARGET[cat], CAT_LISTED.get(cat, 0)] for cat in W.CATS]
style_sheet(ws, ['一级类目', 'Q4目标GMV(USD)', '占店铺Q4目标比', 'Q4目标SKU数(参考)', '当前在售SKU数'],
            rows, [12, 18, 18, 22, 16],
            f'{BRAND} · Amazon US店铺Q4类目GMV目标（基准日{ASOF}，Q4=2025-11~12）',
            notes=['类目目标=店铺Q4目标USD 1,440,000×类目结构系数（占比×Q4调整系数归一化），与集团目标拆解口径一致。',
                   '「Q4目标SKU数(参考）」=ceil(类目Q4目标GMV÷单品Q4 GMV基准)，基准见附件04；仅作结构参照，最终SKU数以规则判定为准。',
                   '「当前在售SKU数」为2025-11-01快照口径。'],
            freeze=4)
wb.save(os.path.join(ATT, '附件01_AmazonUS店铺Q4类目GMV目标.xlsx'))

# ============ 附件02 在售SKU池 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '在售SKU池'
rows = []
for sku, vel, launch, stock, inbound, aged in POOL:
    s = W.SKU[sku]
    margin = (s[7] - s[6]) / s[7] * 100
    rows.append([sku, s[1], W.sku_cat1(sku), W.sku_cat2(sku), W.sku_unit(sku),
                 W.sku_lifecycle(sku), s[7], round(margin, 1), vel, launch,
                 W.sku_box(sku)])
style_sheet(ws, ['SKU编码', '商品名称', '一级类目', '二级类目', '单位', '生命周期',
                 '建议零售价(USD)', '毛利率%', '周均销量(件/周,近90天)', 'AmazonUS上架日期', '箱规(件/箱)'],
            rows, [11, 20, 10, 12, 8, 10, 14, 10, 20, 16, 13],
            f'{BRAND} · Amazon US在售SKU池（2025-11-01快照，{len(POOL)}个SKU）',
            notes=['周均销量为近90天（2025-08-03~10-31）FBA美西口径周均出库件数。',
                   '生命周期沿用SKU主数据；季节性SKU的Q4销售期判定见附件04 R-01。',
                   'BB-Rain婴儿车雨罩2025-10-31起停售，不在本池（见「非在售SKU」页）。'],
            freeze=4)
ws2 = wb.create_sheet('非在售SKU')
style_sheet(ws2, ['SKU编码', '商品名称', '状态', '说明'],
            [['BB-Rain', '婴儿车雨罩', '已停售', '2025-10-31起全渠道停售（含B2B），不得纳入货品结构与补货计划'],
             ['（其余SKU）', '—', '—', 'SKU总表其余SKU均已在Amazon US上架或分销至其他渠道，不属于本店货品结构对象']],
            [12, 18, 10, 70], '非在售SKU说明', freeze=4)
wb.save(os.path.join(ATT, '附件02_AmazonUS在售SKU池.xlsx'))

# ============ 附件03 FBA美西库存快照 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = 'FBA美西库存'
rows = [[sku, p[3], p[4], p[5]] for sku, p in POOL_SKU.items()]
style_sheet(ws, ['SKU编码', 'FBA美西在库(件)', 'FBA在途(件)', '库龄>180天占比'],
            rows, [12, 18, 14, 18],
            f'{BRAND} · FBA美西仓库存快照（2025-10-31，Amazon US履约库存）',
            notes=['在途=已发货未到仓；可售口径=在库+在途（规则见附件04 R-04）。',
                   '库龄>180天占比用于清仓款判定（阈值20%，见附件04 R-01）。'],
            freeze=4)
wb.save(os.path.join(ATT, '附件03_FBA美西库存快照.xlsx'))

# ============ 附件04 货品结构与补货规则 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '货品结构规则'
rules = [
 ('R-01', 'SKU角色判定（优先级从高到低）',
  '①清仓款：库龄>180天占比≥20%；②季节款：生命周期=季节性且处于Q4销售季（TK-Xmas圣诞积木、SW-01防惊跳睡袋、CM-Winter连体睡衣在季，其余季节性SKU出季按利润款处理）；③形象款：品牌形象款清单{BB-1000,CM-90,TK-100,BF-150}或AmazonUS上架<90天（新品）；④引流款：上述判定后剩余SKU按类目内周均销量降序排名第1、2位（类目剩余SKU不足2个时全部为引流款）；⑤利润款：其余全部。每个SKU只取首个命中角色。'),
 ('R-02', '覆盖天数与目标库存',
  '目标库存件数=ceil(周均销量×覆盖天数÷7)；覆盖天数：引流款45、利润款60、形象款30、季节款45、清仓款0（清仓款不设目标库存、不补货）。周均销量取附件02近90天口径。'),
 ('R-03', '补货量测算',
  '需补件数=max(0, 目标库存−FBA美西在库−FBA在途)；清仓款需补=0。采购箱数=ceil(需补件数÷箱规)；采购件数=箱数×箱规。MOQ按建议零售价档：≥$50为5件、$15~$50为24件、<$15为48件；若采购件数<MOQ，箱数=ceil(MOQ÷箱规)重新计。'),
 ('R-04', '仓容校验',
  'FBA美西库容上限=4,000件；校验口径=Σ全部在售SKU目标库存件数≤4,000。若超限，按角色优先级（清仓→形象→季节→利润→引流）依次压缩目标库存直至达标，并在报告中列明压缩明细。'),
 ('R-05', '类目SKU数目标',
  '类目Q4目标SKU数=ceil(类目Q4目标GMV÷单品Q4 GMV基准)；基准：出行80,000/消耗品70,000/喂养40,000/家居40,000/洗护28,000/玩具35,000/健康22,000/配件20,000/服饰26,000（USD）。结构缺口=目标数−在售数，缺口>0类目须给出补SKU建议（含价格带与定位），缺口<0须给出冗余下架/清仓建议。'),
 ('R-06', '口径与输出',
  'GMV与采购成本均为USD；百分比保留1位小数并标注分母；周均销量为近90天口径；交付物须含SKU角色矩阵、类目结构对照、采购计划、口径与边界说明四表；所有数字可由附件01~04独立复算。'),
]
style_sheet(ws, ['规则编号', '规则名称', '规则内容'],
            [[a, b, c] for a, b, c in rules], [10, 20, 110],
            f'{BRAND} · Amazon US店铺货品结构与补货规则（R-01~R-06，基准日{ASOF}）',
            notes=['本附件为货品结构规划口径唯一依据；SKU角色判定顺序不可颠倒。'], freeze=4)
ws2 = wb.create_sheet('SKU数基准')
style_sheet(ws2, ['一级类目', '单品Q4 GMV基准(USD)', 'Q4目标GMV(USD)', '目标SKU数', '当前在售SKU数', '结构缺口'],
            [[cat, SKU_BENCH[cat], round(CAT_Q4[cat], 2), SKU_TARGET[cat],
              CAT_LISTED.get(cat, 0), CAT_GAP[cat]] for cat in W.CATS],
            [12, 20, 18, 12, 14, 12],
            '类目SKU数目标测算底表（R-05）', freeze=4)
wb.save(os.path.join(ATT, '附件04_货品结构与补货规则.xlsx'))

# ============ 交付物 ============
wb = openpyxl.Workbook()
# S1 SKU角色矩阵
ws = wb.active; ws.title = 'SKU角色矩阵'
rows = []
for sku, vel, launch, stock, inbound, aged in POOL:
    b = BUYS[sku]
    s = W.SKU[sku]
    rows.append([sku, s[1], W.sku_cat1(sku), ROLES[sku], vel, COVER_DAYS[ROLES[sku]],
                 b['target'], b['avail'], b['need'], b['units'], b['boxes'], b['moq'],
                 round(b['cost'], 2)])
style_sheet(ws, ['SKU编码', '商品名称', '一级类目', '角色', '周均销量', '覆盖天数',
                 '目标库存(件)', '可售库存(件)', '需补件数', '采购件数', '采购箱数', 'MOQ(件)', '采购成本(USD)'],
            rows, [11, 20, 10, 9, 10, 10, 13, 14, 11, 11, 10, 10, 14],
            f'{BRAND} · Amazon US店铺Q4货品结构——SKU角色矩阵（{len(POOL)}个SKU，基准日{ASOF}）',
            notes=['角色按R-01优先级判定；可售库存=FBA美西在库+在途；需补件数=max(0,目标库存−可售库存)，清仓款强制0。',
                   '采购件数=箱数×箱规并经MOQ校验（R-03）；采购成本=件数×采购成本USD。'],
            freeze=5)
# S2 类目结构对照
ws2 = wb.create_sheet('类目结构对照')
rows2 = [[cat, round(CAT_Q4[cat], 2), SKU_TARGET[cat], CAT_LISTED.get(cat, 0),
          CAT_GAP[cat],
          {0: '达标', 1: '建议新增1个SKU', 2: '建议新增2个SKU'}.get(CAT_GAP[cat], f'建议新增{CAT_GAP[cat]}个SKU')
          if CAT_GAP[cat] > 0 else ('冗余评估' if CAT_GAP[cat] < 0 else '达标')]
         for cat in W.CATS]
style_sheet(ws2, ['一级类目', 'Q4目标GMV(USD)', '目标SKU数', '在售SKU数', '结构缺口', '建议动作'],
            rows2, [12, 18, 12, 12, 10, 30],
            '类目货品结构对照（R-05）',
            notes=['结构缺口=目标SKU数−在售SKU数；缺口>0类目给出补SKU建议，配件类目BB-Rain已停售不可复用，需新品类配件SKU。'],
            freeze=4)
# S3 采购计划
ws3 = wb.create_sheet('采购计划')
rows3 = []
for sku in BUY_LIST:
    b = BUYS[sku]
    s = W.SKU[sku]
    rows3.append([sku, s[1], W.sku_cat1(sku), ROLES[sku], b['need'], b['units'], b['boxes'],
                  b['moq'], round(b['cost'], 2)])
rows3.append(['合计', '—', '—', '—', sum(BUYS[s]['need'] for s in BUY_LIST), TOTAL_UNITS,
              TOTAL_BOXES, '—', round(TOTAL_COST, 2)])
style_sheet(ws3, ['SKU编码', '商品名称', '一级类目', '角色', '需补件数', '采购件数', '采购箱数', 'MOQ(件)', '采购成本(USD)'],
            rows3, [11, 20, 10, 9, 11, 11, 10, 10, 14],
            f'Q4补货采购计划（{len(BUY_LIST)}个SKU，合计{TOTAL_UNITS}件/{TOTAL_BOXES}箱）',
            notes=[f'FBA美西库容校验：Σ目标库存={TOTAL_TARGET_STOCK}件 ≤ 上限{FBA_CAP}件，{"达标" if CAP_OK else "超限需压缩"}。',
                   '清仓款（HT-01、PT-03）不补货，转库存清理；其余13个SKU不需补货。'],
            freeze=4)
# S4 口径与边界
ws4 = wb.create_sheet('口径与边界')
notes4 = [
 ['角色分布', f"引流款{ROLE_COUNT['引流款']} / 利润款{ROLE_COUNT['利润款']} / 形象款{ROLE_COUNT['形象款']} / 季节款{ROLE_COUNT['季节款']} / 清仓款{ROLE_COUNT['清仓款']}",
  '利润款仅3个（BB-1100/NP-01/NB-DB02），结构偏薄，建议Q4关注利润款毛利贡献并评估引流款转化'],
 ['清仓款处理', 'HT-01（库龄>180天占比22%）、PT-03（24%）判定清仓款',
  '清仓款目标库存=0、不补货，建议Q4以折扣/捆绑清理存量而非再采购'],
 ['边界案例', '①MP-60可售库存=目标库存恰好持平→需补0；②BB-1000需补2件经MOQ上调至5件；③BS-4P需补12件经MOQ上调至24件；④NB-Pull/SC-250上架<90天判形象款；⑤配件类目在售0个SKU但Q4目标$32,015，BB-Rain已停售不可复用'],
 ['口径声明', 'GMV/成本USD；百分比标分母；周均销量=近90天口径；MOQ按MSRP档（≥$50→5件、$15~$50→24件、<$15→48件）'],
]
style_sheet(ws4, ['项目', '内容', '说明'], notes4, [16, 60, 70], '口径与边界说明', freeze=4)
wb.save(os.path.join(DEL, 'AmazonUS店铺Q4货品结构与采购计划.xlsx'))

print('roles:', ROLE_COUNT)
print('buy_list:', BUY_LIST)
print('total_units', TOTAL_UNITS, 'boxes', TOTAL_BOXES, 'cost', TOTAL_COST)
print('target_stock', TOTAL_TARGET_STOCK, 'cap', FBA_CAP, 'ok', CAP_OK)
print('cat_target', SKU_TARGET)
print('cat_gap', CAT_GAP)
