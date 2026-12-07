#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057523473534739 · 直播策划与排品工作流/编排直播商品顺序
场景：棉朵BloomBaby TikTok Shop US 双11品牌自播专场 LIVE-TTUS-20251111-01，
2025-11-11 20:00(UTC-5)开播，时长180min=9时段×20min。
结构：B1引流(2)/B2-B4主推(2×3)/B5福利(福袋+秒杀)/B6-B8爆品连推(2×3)/B9收尾(2)。
规则（附件02 PP-001~008）：引流款定义/爆品三强/位置限制/类目交替/库存约束/秒杀位。
产出：attachments 5份 + deliverables 1份 + tmp/derived.json
"""
import json, os, sys, math
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave36_common as W
from openpyxl import Workbook

BASE = '/Users/pray/project/xpert/answers/7705057523473534739'
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables')
TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

SAFETY_STOCK = 50          # PP-007 安全库存（件）
HANGZHOU_RATE = 0.8        # PP-007 杭州仓可调拨比例
HERO_MIN_STOCK = 150       # PP-004 爆品段可售下限
BIG_KG = 3.0               # PP-005 大件判定（单件>=3.0kg）
引流_CATS = {'消耗品', '喂养'}
引流_PRICE = 15.0          # PP-002 直播价<=15


def us_available(fba, hz):
    """PP-007：US场可售=FBA美西+floor(杭州仓×0.8)；无记录→0"""
    if fba is None:
        return 0
    return fba + math.floor(hz * HANGZHOU_RATE)


# ============================================================
# 商品池（附件01）：18个SKU + 1福袋
# (sku, 名称, cat1, cat2, 重量kg, 直播价USD, 站内价USD, fba美西, 杭州, 类型, 备注)
# ============================================================
POOL = [
    ('NB-DB01', '纸尿裤日用NB', '消耗品', '纸尿裤', 0.9, 8.9, 9.9, 365, 883, '正装', ''),
    ('FW-80', '婴儿湿巾80抽', '消耗品', '湿巾', 0.35, 4.4, 4.9, 511, 738, '正装', ''),
    ('BF-150', '防胀气奶瓶150ml', '喂养', '奶瓶', 0.25, 8.0, 8.9, 404, 794, '正装', ''),
    ('SC-250', '吸管杯250ml', '喂养', '学饮杯', 0.3, 11.6, 12.9, 177, 424, '正装', ''),
    ('NB-DB02', '纸尿裤夜用NB+', '消耗品', '纸尿裤', 1.0, 10.7, 11.9, 345, 560, '正装', ''),
    ('BF-250', '防胀气奶瓶250ml', '喂养', '奶瓶', 0.3, 8.9, 9.9, 596, 421, '正装', ''),
    ('BB-1000', '轻便婴儿车', '出行', '婴儿车', 9.8, 179.1, 199.0, 91, 124, '正装', '大件'),
    ('CM-90', '护脊婴儿床垫90×190', '家居', '床垫', 7.5, 89.1, 99.0, 356, 385, '正装', '大件'),
    ('FM-02', '辅食料理机', '喂养', '辅食电器', 1.4, 62.1, 69.0, 151, 895, '正装', ''),
    ('CS-200', '提篮式安全座椅', '出行', '安全座椅', 5.2, 125.1, 139.0, 138, 625, '正装', '大件'),
    ('MB-300', '新生儿提篮', '出行', '提篮', 3.8, 107.1, 119.0, 81, 149, '正装', '大件'),
    ('BS-4P', '婴儿床品4件套', '家居', '床品', 1.1, 35.9, 39.9, 371, 780, '正装', '秒杀候选'),
    ('HT-01', '婴儿背带', '出行', '背带', 0.9, 31.4, 34.9, 450, 258, '正装', ''),
    ('NP-01', '婴儿床围护栏', '家居', '安全护栏', 1.6, 40.4, 44.9, 519, 382, '正装', ''),
    ('TK-100', '早教积木100pcs', '玩具', '益智玩具', 0.8, 22.4, 24.9, 566, 224, '正装', '秒杀候选'),
    ('SW-60', '婴儿感统球60cm', '玩具', '感统玩具', 0.6, 17.9, 19.9, 142, 767, '正装', '秒杀候选'),
    ('BB-Rain', '婴儿车雨罩', '配件', '雨具', 0.4, 13.4, 14.9, 383, 454, '正装', '配件类低价但非引流款'),
    ('TK-Xmas', '圣诞主题积木', '玩具', '益智玩具', 0.9, 31.4, 34.9, 20, 15, '正装', '清仓款·库存极低'),
    (None, '双11爆款福袋（随机3款小件）', '赠品', '福袋', 0.2, 0, 0, None, None, '赠品福袋', 'B5第1位固定'),
]

# ============================================================
# 历史场次商品表现（附件03）：近4场场均GMV = 排品优先级分（PP-003）
# (sku, 场次数, 场均GMV, 场均订单, 场均连带率)
# ============================================================
GMV = {
    'NB-DB01': (4, 620, 74, 1.32), 'FW-80': (4, 540, 128, 1.45),
    'BF-150': (4, 480, 61, 1.28), 'SC-250': (4, 450, 40, 1.35),
    'NB-DB02': (4, 390, 37, 1.30), 'BF-250': (4, 360, 41, 1.25),
    'BB-1000': (4, 1850, 11, 1.15), 'CM-90': (4, 1620, 19, 1.22),
    'FM-02': (4, 1480, 24, 1.40), 'CS-200': (4, 1350, 11, 1.18),
    'MB-300': (4, 1180, 11, 1.20), 'BS-4P': (4, 980, 28, 1.55),
    'HT-01': (4, 860, 26, 1.33), 'NP-01': (4, 790, 18, 1.25),
    'TK-100': (4, 720, 30, 1.42), 'SW-60': (4, 640, 36, 1.38),
    'BB-Rain': (4, 410, 29, 1.31), 'TK-Xmas': (3, 380, 12, 1.20),
}
FLASH_SALE = {'TK-100', 'SW-60', 'BS-4P'}   # 附件04秒杀名单

# ============================================================
# 排品引擎（PP-001~008）
# ============================================================
items = {}
for sku, name, c1, c2, kg, lp, sp, fba, hz, typ, note in POOL:
    if sku is None:
        continue
    avail = us_available(fba, hz)
    items[sku] = dict(sku=sku, name=name, cat1=c1, cat2=c2, kg=kg,
                      live=lp, site=sp, fba=fba, hz=hz, avail=avail,
                      typ=typ, note=note,
                      big=(kg >= BIG_KG),
                      引流=(lp <= 引流_PRICE and c1 in 引流_CATS),
                      gmv=GMV[sku][1], orders=GMV[sku][2], scenes=GMV[sku][0])

def score(sku):
    return items[sku]['gmv']

# PP-007 缺货判定：可售<50不排入正式排品
scheduled_pool = {s: it for s, it in items.items() if it['avail'] >= SAFETY_STOCK}
excluded = {s: it for s, it in items.items() if it['avail'] < SAFETY_STOCK}
# PP-003 排品优先级分=近4场场均GMV；并列按SKU编码升序
def srt_key(s):
    return (-score(s), s)

# PP-004 爆品三强：非引流款中场均GMV前3且可售>=150
hero_cands = sorted([s for s, it in scheduled_pool.items()
                     if not it['引流'] and it['avail'] >= HERO_MIN_STOCK],
                    key=srt_key)
HERO = hero_cands[:3]                      # ['BB-1000','CM-90','FM-02']
assert len(HERO) == 3
HERO_BLOCK = {'B6': HERO[0], 'B7': HERO[1], 'B8': HERO[2]}   # 名次1/2/3→B6/B7/B8
reserved = set(HERO)                       # 爆品占位，不参与其他时段竞争

# 引流款：可售>=50的全部引流款
引流款 = sorted([s for s, it in scheduled_pool.items() if it['引流']], key=srt_key)
# 非引流非爆品候选
others = sorted([s for s in scheduled_pool if s not in reserved and not items[s]['引流']],
                key=srt_key)

# 时段定义：B1-B3引流段(引流款only)；B4主推；B5福利(福袋+秒杀)；B6-B8爆品(锚+填充)；B9收尾
BLOCK_DEF = [
    ('B1', '开场引流', 2, '引流'), ('B2', '主推', 2, '引流'), ('B3', '主推', 2, '引流'),
    ('B4', '主推', 2, '主推'), ('B5', '福利', 1, '秒杀'),
    ('B6', '爆品连推', 2, '爆品'), ('B7', '爆品连推', 2, '爆品'), ('B8', '爆品连推', 2, '爆品'),
    ('B9', '收尾', 2, '收尾'),
]
NEXT_ANCHOR_CAT = {'B4': items[HERO_BLOCK['B6']]['cat1'],   # B5秒杀动态，B4pos2看下一SKU=B5秒杀
                   'B5': items[HERO_BLOCK['B6']]['cat1'],
                   'B6': items[HERO_BLOCK['B7']]['cat1'],
                   'B7': items[HERO_BLOCK['B8']]['cat1'],
                   'B8': None, 'B9': None}

def pick_pair(cands, prev_cat, next_cat, need_high_price=False):
    """在cands(已按score排序)中选有序对(pos1,pos2)：pos1分>=pos2分；
    pos1.cat!=prev_cat；pos1.cat!=pos2.cat；pos2.cat!=next_cat；
    need_high_price时两品中至少1个直播价>=30。返回(pos1,pos2)或None。"""
    best = None
    for a in cands:
        for b in cands:
            if a == b:
                continue
            if score(a) < score(b):
                continue
            ca, cb = items[a]['cat1'], items[b]['cat1']
            if prev_cat and ca == prev_cat:
                continue
            if ca == cb:
                continue
            if next_cat and cb == next_cat:
                continue
            if need_high_price and not (items[a]['live'] >= 30 or items[b]['live'] >= 30):
                continue
            s = score(a) + score(b)
            # 确定性：分数和最大；并列取SKU字典序最小对
            if best is None or s > best[2] or (s == best[2] and (a, b) < (best[0], best[1])):
                best = (a, b, s)
    return (best[0], best[1]) if best else None

schedule = []          # list of dict(block, role, pos, sku,...)
used = set()
prev_cat = None        # 上一个SKU讲品位的一级类目（福袋不计入）
exceptions = []

def place(block, role, positions):
    """positions: list of sku or 'FUKUANG' marker"""
    for pos, sku in enumerate(positions, 1):
        schedule.append(dict(block=block, role=role, pos=pos, sku=sku))

# ---- B1~B3 引流段：候选=未用引流款；B1-B3共6品位恰容纳6引流款 ----
for bid, role, k, kind in BLOCK_DEF[:3]:
    cands = [s for s in 引流款 if s not in used]
    pair = pick_pair(cands, prev_cat, NEXT_ANCHOR_CAT.get(bid))
    if pair is None:
        pair = pick_pair(cands, None, NEXT_ANCHOR_CAT.get(bid))
        exceptions.append(f'{bid} pos1类目例外（prev={prev_cat}）')
    assert pair, f'{bid} 无可行引流款对'
    for s in pair:
        used.add(s)
    place(bid, role, list(pair))
    prev_cat = items[pair[1]]['cat1']

# ---- B4 主推：候选=未用非引流非爆品 ----
bid, role, k, kind = BLOCK_DEF[3]
cands = [s for s in others if s not in used]
pair = pick_pair(cands, prev_cat, None)   # B4pos2后接B5秒杀(动态)，不做前瞻
assert pair, 'B4 无可行对'
for s in pair:
    used.add(s)
place(bid, role, list(pair))
prev_cat = items[pair[1]]['cat1']

# ---- B5 福利：pos1=福袋，pos2=秒杀款（名单内未用者按分降序，满足类目约束） ----
bid, role, k, kind = BLOCK_DEF[4]
flash_cands = sorted([s for s in FLASH_SALE if s not in used], key=srt_key)
flash_pick = None
for s in flash_cands:
    c = items[s]['cat1']
    if prev_cat and c == prev_cat:
        continue
    if NEXT_ANCHOR_CAT.get(bid) and c == NEXT_ANCHOR_CAT[bid]:
        continue
    flash_pick = s
    break
if flash_pick is None:
    flash_pick = flash_cands[0]
    exceptions.append('B5秒杀款类目例外')
used.add(flash_pick)
place(bid, role, ['__FUKUANG__', flash_pick])
prev_cat = items[flash_pick]['cat1']

# ---- B6~B8 爆品连推：pos1=爆品锚(固定)，pos2=填充 ----
for bid, role, k, kind in BLOCK_DEF[5:8]:
    anchor = HERO_BLOCK[bid]
    assert anchor not in used
    used.add(anchor)
    # pos2候选：未用非引流、非爆品锚、可售>=150(PP-007爆品段)、cat!=anchor.cat、cat!=next_anchor.cat
    nxt = NEXT_ANCHOR_CAT.get(bid)
    fill = [s for s in others if s not in used and items[s]['avail'] >= HERO_MIN_STOCK]
    # pos2单品：cat!=anchor.cat 且 cat!=nxt(若有) 且分最高
    p2 = None
    for s in fill:
        c = items[s]['cat1']
        if c == items[anchor]['cat1']:
            continue
        if nxt and c == nxt:
            continue
        p2 = s
        break
    assert p2, f'{bid} 无可行填充位'
    used.add(p2)
    place(bid, role, [anchor, p2])
    prev_cat = items[p2]['cat1']

# ---- B9 收尾：候选=未用非引流非大件，须含>=1个直播价>=30 ----
bid, role, k, kind = BLOCK_DEF[8]
cands = [s for s in others if s not in used and not items[s]['big']]
pair = pick_pair(cands, prev_cat, None, need_high_price=True)
assert pair, 'B9 无可行对'
for s in pair:
    used.add(s)
place(bid, role, list(pair))
prev_cat = items[pair[1]]['cat1']

assert len(used) == len(scheduled_pool), f'已排{len(used)}!=应排{len(scheduled_pool)}'

# 位序：SKU讲品位连续编号1..17（福袋不占SKU位序）
seq = 0
for r in schedule:
    if r['sku'] == '__FUKUANG__':
        r['seq'] = '—'
    else:
        seq += 1
        r['seq'] = seq
        r.update(name=items[r['sku']]['name'], cat1=items[r['sku']]['cat1'],
                 live=items[r['sku']]['live'], gmv=items[r['sku']]['gmv'],
                 avail=items[r['sku']]['avail'], big=items[r['sku']]['big'],
                 引流=items[r['sku']]['引流'],
                 tag=('爆品' if r['sku'] in HERO else
                      ('秒杀' if r['sku'] in FLASH_SALE else
                       ('引流款' if items[r['sku']]['引流'] else '主推/收尾'))))

print('== 排品结果 ==')
for r in schedule:
    if r['sku'] == '__FUKUANG__':
        print(f"{r['block']} pos{r['pos']} 福袋")
    else:
        print(f"{r['block']} pos{r['pos']} seq{r['seq']:>2} {r['sku']:9s} {r['cat1']:4s} "
              f"${r['live']:>6} gmv={r['gmv']:>5} avail={r['avail']:>4} {r['tag']}")
print('excluded:', {s: it['avail'] for s, it in excluded.items()})
print('exceptions:', exceptions)

# ============================================================
# 附件01 场次与商品池
# ============================================================
wb = Workbook(); ws = wb.active; ws.title = '场次信息'
W.style_sheet(ws, ['项目', '内容'], [
    ['场次编号', 'LIVE-TTUS-20251111-01'],
    ['平台/站点', 'TikTok Shop US（USD）'],
    ['场次类型', '品牌自播·双11峰值日专场'],
    ['开播时间', '2025-11-11 20:00 (UTC-5 美东)，时长180min'],
    ['排品方案编制截止', '2025-11-08前提交直播策划组评审'],
    ['排品负责人', '直播策划组·阿May'],
    ['商品池条目', '19条：18个SKU候选+1个福袋（讲品位由排品规则决定）'],
], [18, 70], '棉朵BloomBaby · TikTok Shop US 双11峰值日自播场次卡', freeze=4)
ws2 = wb.create_sheet('商品池')
W.style_sheet(ws2, ['SKU编码', '商品名称', '一级类目', '二级类目', '单件重量(kg)',
                    '直播展示价(USD)', '站内售价(USD)', '类型', '备注'], [
    [it['sku'], it['name'], it['cat1'], it['cat2'], it['kg'], it['live'], it['site'],
     it['typ'], it['note']] for it in
    [dict(sku=s, name=items[s]['name'], cat1=items[s]['cat1'], cat2=items[s]['cat2'],
          kg=items[s]['kg'], live=items[s]['live'], site=items[s]['site'],
          typ=items[s]['typ'], note=items[s]['note']) for s in items] +
    [dict(sku='—', name='双11爆款福袋（随机3款小件）', cat1='赠品', cat2='福袋', kg=0.2,
          live=0, site=0, typ='赠品福袋', note='B5第1位固定，不占SKU位')]],
    [10, 24, 10, 12, 12, 14, 14, 9, 26],
    '直播商品池（18个SKU候选+1福袋；排品顺序由PP规则决定，本表不含排定结果）',
    notes=['直播展示价为场控申请价，须<=站内售价；大件=单件重量>=3.0kg；'
           'BB-Rain虽直播价<=15但一级类目=配件，不满足引流款类目条件；'
           'TK-Xmas为清仓款，库存极低。'], freeze=4)
wb.save(os.path.join(ATT, '附件01_直播场次与商品池.xlsx')); print('att01')

# ============================================================
# 附件02 排品规则 PP-001~008
# ============================================================
RULES = [
    ('PP-001', '时段结构', '专场180min=9个时段×20min：B1开场引流/B2-B4主推/B5福利/B6-B8爆品连推/B9收尾；每时段2个讲品位；B5第1位=福袋（不占SKU位序）、第2位=秒杀款'),
    ('PP-002', '引流款定义', '引流款=直播展示价<=15 USD 且 一级类目∈{消耗品,喂养}；本场引流款共6个'),
    ('PP-003', '排品优先级分', '排品优先级分=该SKU近4场场均直播GMV(USD)（附件03）；分数并列按SKU编码升序'),
    ('PP-004', '爆品三强落位', '非引流款中按PP-003排序取前3名且US场可售>=150件者为爆品三强，按名次1/2/3依次固定为B6/B7/B8时段主讲位（每时段得分第1位）；爆品三强不参与其他时段竞争'),
    ('PP-005', '位置限制', '①引流款仅可排B1~B3；本场引流款6个、B1~B3共6个品位，故B1~B3全部由引流款构成；②大件（单件>=3.0kg）仅可排B3~B8；③B9收尾两品须为非引流款且至少1个直播价>=30 USD'),
    ('PP-006', '类目交替', '相邻SKU讲品位（福袋位不计入SKU序列）一级类目不得相同；同一时段两品亦不得同一级类目；候选不足时允许同类并记"类目例外"'),
    ('PP-007', '库存约束', 'US场可售=FBA美西+floor(杭州仓可售×0.8)，在途不计，快照无记录=0；可售<安全库存50件的SKU不排入正式排品，列入缺货备选；B6~B8爆品段全部讲品位SKU须可售>=150件'),
    ('PP-008', '秒杀款落位', 'B5第2位=秒杀名单（附件04）中排品时点尚未排入者里PP-003分数最高者；秒杀名单其余SKU按普通候选正常竞争；福袋固定B5第1位'),
]
wb = Workbook(); ws = wb.active; ws.title = '排品规则'
W.style_sheet(ws, ['规则编号', '规则名称', '规则内容'], RULES,
              [10, 16, 120],
              '棉朵BloomBaby · 直播商品排品规则（PP-RULE，2025-11-08版，双11场次适用）',
              notes=['排品顺序=按B1→B9时段顺序、每时段内按PP-003分数降序确定讲品位；'
                     '类目交替按SKU讲品位序列判定，福袋位不计入但视为间隔仍需满足相邻类目不同。'],
              freeze=4)
wb.save(os.path.join(ATT, '附件02_排品规则与约束.xlsx')); print('att02')

# ============================================================
# 附件03 历史场次商品表现
# ============================================================
wb = Workbook(); ws = wb.active; ws.title = '历史场次表现'
W.style_sheet(ws, ['SKU编码', '商品名称', '近4场场次', '场均直播GMV(USD)', '场均订单(单)',
                   '场均连带率(件/单)', '场次日期'], [
    [s, items[s]['name'], GMV[s][0], GMV[s][1], GMV[s][2], GMV[s][3],
     '10-19/10-26/11-02/11-08'] if GMV[s][0] == 4 else
    [s, items[s]['name'], GMV[s][0], GMV[s][1], GMV[s][2], GMV[s][3],
     '10-19/10-26/11-02（11-08缺货未排）']
    for s in items], [10, 22, 10, 16, 14, 18, 40],
    '棉朵BloomBaby · TikTok Shop US近4场商品表现（2025-10-19~11-08）',
    notes=['场均直播GMV=近4场该SKU购物车归因GMV合计/场次数；TK-Xmas近4场仅3场（11-08场缺货未排）；'
           '排品优先级分=场均直播GMV（PP-003）。'], freeze=4)
wb.save(os.path.join(ATT, '附件03_历史场次商品表现.xlsx')); print('att03')

# ============================================================
# 附件04 直播价目与秒杀名单
# ============================================================
wb = Workbook(); ws = wb.active; ws.title = '直播价目'
W.style_sheet(ws, ['SKU编码', '商品名称', '站内售价(USD)', '直播展示价(USD)', '折扣率', '券适用'], [
    [s, items[s]['name'], items[s]['site'], items[s]['live'],
     f"{items[s]['live']/items[s]['site']*100:.0f}%" if items[s]['site'] else '—',
     '直播券适用' if s not in {'BB-1000', 'CM-90', 'CS-200', 'MB-300'} else '大件不参与满减']
    for s in items if items[s]['live'] > 0], [10, 22, 14, 16, 10, 22],
    '棉朵BloomBaby · 双11场直播价目表（2025-11-08核定）',
    notes=['直播展示价=站内售价×0.9四舍五入至0.1；大件（>=3.0kg）不参与满$50减$8直播券；'
           '秒杀款另有秒杀专属价（见秒杀名单sheet）。'], freeze=4)
ws2 = wb.create_sheet('秒杀名单')
W.style_sheet(ws2, ['SKU编码', '商品名称', '直播展示价(USD)', '秒杀专属价(USD)', '秒杀价折扣'], [
    [s, items[s]['name'], items[s]['live'],
     round(items[s]['live'] * 0.85, 1), '85折'] for s in sorted(FLASH_SALE)],
    [10, 22, 16, 18, 12],
    '本场秒杀候选名单（PP-008：B5第2位取名单内未排入者中PP-003分最高者）',
    notes=['秒杀专属价=直播展示价×0.85；名单内SKU未被选中者按普通候选参与其他时段竞争；'
           '福袋固定B5第1位不占SKU位序。'], freeze=4)
wb.save(os.path.join(ATT, '附件04_直播价目与秒杀名单.xlsx')); print('att04')

# ============================================================
# 附件05 库存可售快照
# ============================================================
wb = Workbook(); ws = wb.active; ws.title = '库存快照'
rows = []
for s in items:
    it = items[s]
    rows.append([s, it['name'], it['fba'], it['hz'], it['avail'],
                 '可售<50·缺货备选' if it['avail'] < SAFETY_STOCK else ''])
W.style_sheet(ws, ['SKU编码', '商品名称', 'FBA美西可售(件)', '杭州仓可售(件)',
                   'US场可售合计(件)', '备注'], rows,
              [10, 22, 15, 14, 17, 26],
              '棉朵BloomBaby · 分仓库存可售快照（2025-11-08 18:00 UTC-5）',
              notes=['US场可售合计=FBA美西+floor(杭州仓×0.8)（PP-007）；在途库存不计入；'
                     '安全库存50件；TK-Xmas可售32<50列入缺货备选。'], freeze=4)
wb.save(os.path.join(ATT, '附件05_库存可售快照.xlsx')); print('att05')

# ============================================================
# deliverable《双11直播排品方案.xlsx》
# ============================================================
wb = Workbook()
# Sheet1 时段排品总表
ws = wb.active; ws.title = '时段排品总表'
block_name = {b[0]: b[1] for b in BLOCK_DEF}
rows = []
for bid, role, k, kind in BLOCK_DEF:
    items_in = [r for r in schedule if r['block'] == bid]
    descs = []
    for r in items_in:
        if r['sku'] == '__FUKUANG__':
            descs.append('福袋(赠品)')
        else:
            descs.append(f"{r['seq']}. {r['sku']} {r['name']} ${r['live']} {r['cat1']}")
    rows.append([bid, block_name[bid], '20min', ' / '.join(descs),
                 '、'.join(r['tag'] for r in items_in if r['sku'] != '__FUKUANG__')])
W.style_sheet(ws, ['时段', '角色', '时长', '讲品位明细（位序.SKU 名称 价格 类目）', '品类标记'], rows,
              [8, 10, 8, 90, 30],
              '棉朵BloomBaby · 双11峰值日直播排品方案·时段排品总表（LIVE-TTUS-20251111-01）',
              notes=['位序=SKU讲品位连续编号1~17，福袋不占位序；排品规则PP-001~008（附件02）。'],
              freeze=4)
# Sheet2 排品顺序明细
ws2 = wb.create_sheet('排品顺序明细')
W.style_sheet(ws2, ['SKU讲品位序', '时段', '讲品位', 'SKU编码', '商品名称', '一级类目',
                    '直播价(USD)', '排品分(场均GMV)', 'US可售(件)', '品类标记'], [
    [r['seq'], r['block'], f"pos{r['pos']}", r['sku'], r['name'], r['cat1'],
     r['live'], r['gmv'], r['avail'], r['tag']] for r in schedule if r['sku'] != '__FUKUANG__'],
    [12, 8, 9, 10, 22, 10, 12, 14, 12, 10],
    '17个SKU讲品位明细（按讲品位序1~17排列）', freeze=4)
# Sheet3 商品池处理表
ws3 = wb.create_sheet('商品池处理表')
W.style_sheet(ws3, ['SKU编码', '商品名称', '一级类目', '直播价', 'US可售', '状态', '规则依据'], [
    [s, items[s]['name'], items[s]['cat1'], items[s]['live'], items[s]['avail'],
     '已排入（seq%d）' % next(r['seq'] for r in schedule if r['sku'] == s)
     if s in used else '缺货备选',
     ('PP-007可售<50' if s in excluded else 'PP-001~008排定')]
    for s in items] +
    [['—', '双11爆袋（随机3款小件）', '赠品', 0, '—', '已排入B5第1位', 'PP-008福袋固定']],
    [10, 24, 10, 10, 10, 18, 20],
    '商品池18 SKU+1福袋处理结果（已排17 SKU+缺货备选1+福袋1）', freeze=4)
# Sheet4 结构分析
ws4 = wb.create_sheet('结构分析')
seg_rows = []
for bid, role, k, kind in BLOCK_DEF:
    skus = [r['sku'] for r in schedule if r['block'] == bid and r['sku'] != '__FUKUANG__']
    gmvs = [items[s]['gmv'] for s in skus]
    seg_rows.append([bid, role, len(skus), f"{sum(gmvs):,}",
                     '、'.join(items[s]['cat1'] for s in skus)])
W.style_sheet(ws4, ['时段', '角色', 'SKU数', '场均GMV合计(USD)', '类目序列'], seg_rows,
              [8, 12, 8, 18, 50], '时段结构与GMV分布', freeze=4)
ws4.append([])
W.style_header(ws4, ws4.max_row, 2)
ws4.append(['结构校验项', '结果'])
checks = [
    ['引流款落位', '6个引流款全部落位B1~B3（消耗品/喂养严格交替）'],
    ['爆品三强', 'BB-1000→B6、CM-90→B7、FM-02→B8（GMV名次1/2/3，均可售>=150）'],
    ['秒杀落位', 'B5第2位=TK-100（秒杀名单内未用者分最高：BS-4P已排B4，TK-100 720>SW-60 640）'],
    ['大件落位', 'BB-1000/CM-90/CS-200/MB-300全部在B3~B8，无大件入B9'],
    ['收尾价位', 'B9含NP-01直播价40.4>=30（BB-Rain 13.4为配件非引流款）'],
    ['类目交替', '17个SKU讲品位相邻类目全部不同，无类目例外'],
    ['缺货处理', 'TK-Xmas可售32<50列入缺货备选，不占讲品位'],
]
for a, b in checks:
    ws4.append([a, b])
W.style_header(ws4, ws4.max_row - len(checks), 2)
# Sheet5 口径说明
ws5 = wb.create_sheet('口径说明')
W.style_sheet(ws5, ['说明项', '内容'], [
    ['排品顺序', '按B1→B9时段顺序排定；每时段内讲品位按PP-003排品分降序，分数并列按SKU编码升序'],
    ['位序口径', 'SKU讲品位序=1~17连续编号；福袋位不占SKU位序但计入讲品位'],
    ['引流款口径', '直播价<=15且一级类目∈{消耗品,喂养}；BB-Rain价<=15但类目=配件不算引流款'],
    ['库存口径', 'US场可售=FBA美西+floor(杭州×0.8)；安全库存50；爆品段>=150；TK-Xmas可售32缺货备选'],
    ['数据来源', '附件01~05；规则PP-001~008；场次LIVE-TTUS-20251111-01'],
], [16, 110], '口径说明', freeze=4)
wb.save(os.path.join(DEL, '双11直播排品方案.xlsx')); print('deliverable done')

# derived.json：供 gen_spec 读取 golden 数字
order = [r['sku'] for r in schedule if r['sku'] != '__FUKUANG__']
cat_seq = [items[s]['cat1'] for s in order]
derived = {
    'schedule': [
        {'seq': r['seq'], 'block': r['block'], 'pos': r['pos'], 'sku': r['sku'],
         'name': r.get('name', '福袋'), 'cat1': r.get('cat1', '赠品'),
         'live': r.get('live', 0), 'gmv': r.get('gmv', 0), 'avail': r.get('avail', 0),
         'tag': r.get('tag', '福袋')} for r in schedule],
    'order': order,
    'cat_seq': cat_seq,
    'block_of': {r['sku']: r['block'] for r in schedule if r['sku'] != '__FUKUANG__'},
    'seq_of': {r['sku']: r['seq'] for r in schedule if r['sku'] != '__FUKUANG__'},
    'hero': HERO, 'hero_block': HERO_BLOCK, 'flash_pick': flash_pick,
    'excluded': {s: {'avail': it['avail'], 'name': it['name']} for s, it in excluded.items()},
    'avail': {s: items[s]['avail'] for s in items},
    'avail_detail': {s: {'fba': items[s]['fba'], 'hz': items[s]['hz']} for s in items},
    'gmv': {s: items[s]['gmv'] for s in items},
    '引流款': 引流款, 'others': others, 'scheduled_count': len(order),
    'pool_count': len(items), 'fukang_pos': 'B5pos1',
}
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'),
          ensure_ascii=False, indent=1)
print('derived.json written')
print('DONE')
