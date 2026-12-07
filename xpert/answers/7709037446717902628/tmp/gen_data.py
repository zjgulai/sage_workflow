#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037446717902628 公司战略与年度规划工作流 > 评估公司竞争位置（P1，meta_hit=true）
场景：棉朵BloomBaby 母婴电商「行业级」竞争位置评估（公司级全品类大盘口径）。
  与同 s3 姊妹题 T9(7709037529601265471 纸尿裤+奶粉细分赛道专项)刻意差异化：
  本题=行业级全品类大盘——六大品类×八大平台的市场份额测算+公司级五维竞争力
  评分(价格/产品/渠道/品牌/供应链)+5家可比玩家对标+战略含义；T9=双寡头细分赛道专项。
  与参考包 7705057233416064803(品类级×可及市场TAM×四维内部指标)差异：
  本题按 brief 口径改为公司级行业位置、分平台+分品类双口径份额、五维外部竞争力指标。
输入：附件01我方经营基线(渠道/品类/运营指标)、附件02母婴电商市场与平台格局、
  附件03竞争对手对标档案、附件04评估规则CP-01~08、附件05行业动态与竞品事件。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json
所有 golden/stats 数字由本脚本数据直接计算，保证可复算。
"""
import json, os, sys

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from xlsx_common import style_header, autowidth, wrap_all

BASE = os.path.join(ROOT, "answers", "7709037446717902628")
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


ASOF = '2025-11-01'

# ============ 我方渠道结构（6渠道，GMV单位：亿元） ============
# (渠道, 2025 GMV亿元, 同比%, 毛利率%, 备注)
CHANNELS = [
    ('天猫旗舰店',      10.6, 12.5, 34.0, '货架电商基本盘'),
    ('抖音',             6.4, 24.0, 41.0, '兴趣电商+直播'),
    ('快手',             2.8, 18.5, 38.0, '下沉市场店播'),
    ('线下门店',         4.6,  6.5, 28.0, '36家直营母婴馆'),
    ('跨境电商',         2.9, 15.0, 45.0, 'Amazon+独立站'),
    ('品牌自营电商',     2.3,  9.0, 39.0, '官网/APP/小程序聚合'),
]
CH_TOTAL_GMV = round(sum(c[1] for c in CHANNELS), 2)   # 29.60

# ============ 我方品类结构（6品类） ============
# (品类, GMV亿元, 同比%, 毛利率%, ASP元, SKU数, 新品占比%, 好评率%, 质检合格率%, 市场中位价元, TAM亿元, CAGR%, CR5%, 价格带, 头部份额%)
CATS = [
    ('纸尿裤',   10.1, 17.5, 45.0, 210,  86, 26, 97.2, 99.2, 205,  460,  6.5, 62, (68, 320),   18.5),
    ('奶粉',      5.4, 24.0, 30.0, 300,  54, 31, 96.1, 98.6, 268, 1850,  3.5, 71, (158, 420),  22.0),
    ('辅食',      3.6, 20.5, 38.0,  50, 128, 38, 97.6, 99.0,  42,  620, 11.0, 38, (15, 89),    9.5),
    ('洗护',      3.0,  8.5, 54.0,  56,  42, 18, 98.1, 99.4,  58,  295,  5.0, 45, (19, 120),   11.0),
    ('玩具',      4.4, 15.0, 42.0,  82,  96, 29, 96.4, 98.8,  82,  940,  9.5, 33, (25, 168),    7.5),
    ('出行装备',  3.1, 11.0, 36.0, 560,  64, 22, 95.8, 98.5, 498,  690,  8.0, 48, (199, 1299), 12.0),
]
CAT_TOTAL_GMV = round(sum(c[1] for c in CATS), 2)      # 29.60
CAT_TOTAL_TAM = round(sum(c[10] for c in CATS), 1)     # 4855.0
assert abs(CH_TOTAL_GMV - CAT_TOTAL_GMV) < 0.001, (CH_TOTAL_GMV, CAT_TOTAL_GMV)

# ============ 平台格局（8平台，占大盘份额%） ============
# (平台, 占大盘份额%, 近3年CAGR%, 头部玩家, 备注)
PLATFORMS = [
    ('天猫',         30.0,  4.5, '天猫母婴旗舰店集群',       '货架电商最大基本盘'),
    ('抖音',         24.0, 18.5, '抖音母婴店播+自营旗舰',    '兴趣电商增速最快'),
    ('京东',         10.0,  3.0, '京东自营+POP母婴',         '标品与3C属性强'),
    ('拼多多',        9.0, 12.0, '拼多多百亿补贴母婴',       '下沉市场价格战主场'),
    ('快手',          5.0, 15.0, '快手母婴店播矩阵',         '下沉人群信任电商'),
    ('线下母婴店',    8.0,  2.5, '孩子王/乐其乐等连锁',      '体验与会员沉淀'),
    ('跨境电商',      8.0,  9.0, 'Amazon/独立站中国卖家',    '出海与保税渠道'),
    ('品牌自营电商',  6.0, 11.0, '各品牌官网/APP/小程序聚合','DTC私域复购'),
]
PLAT_TOTAL_SHARE = round(sum(p[1] for p in PLATFORMS), 1)
assert PLAT_TOTAL_SHARE == 100.0

# 我方渠道 -> 平台格局映射（自营电商=品牌自营电商；跨境电商同名；线下门店→线下母婴店）
CH_TO_PLAT = {'天猫旗舰店': '天猫', '抖音': '抖音', '快手': '快手',
              '线下门店': '线下母婴店', '跨境电商': '跨境电商', '品牌自营电商': '品牌自营电商'}

# ============ 竞争对手对标（5家可比玩家+我方） ============
# (名称, 类型, 可比GMV亿元, 主营品类数, 渠道覆盖数, 价格指数, 品牌指数, 供应链指数, 库存周转天数, 核心打法)
COMPETITORS = [
    ('全棉时代（稳健医疗系）', '品牌商',   96.0, 8, 7, 1.12, 86, 82.0, 42, '全品类品牌矩阵+KA线下'),
    ('好孩子小天鹅',           '品牌商',   72.0, 7, 7, 1.05, 81, 88.0, 48, '自有工厂+线下大卖场'),
    ('Babycare（宝贝加）',     '品牌商',   58.0, 6, 6, 0.97, 79, 76.0, 35, '纸尿裤心智+内容电商'),
    ('贝亲 PIGEON（中国区）',  '外资品牌', 44.0, 5, 5, 1.31, 74, 69.0, 55, '日系品质+母婴店渠道'),
    ('爸爸的选择',             '品牌商',   36.0, 4, 4, 0.94, 63, 61.0, 33, '高性价比+下沉市场'),
]
# 我方供应链运营指标（附件01 sheet3）
OPS = dict(self_factory_pct=45.0,   # 自有及合资工厂采购占比%
           otd_rate=88.0,           # 订单准时交付率%
           inv_turn_days=46,        # 库存周转天数
           stockout_rate=1.8,       # 缺货率%
           return_rate=3.2,         # 退货率%
           nps=32)                  # NPS净推荐值
BRAND_INDEX = 58                    # 第三方品牌综合指数(0-100)

# ============ 市场份额测算（CP-02） ============
def r4(x): return round(x, 4)
def r2(x): return round(x, 2)

TOTAL_GMV = CAT_TOTAL_GMV                      # 29.60 亿元
TOTAL_TAM = CAT_TOTAL_TAM                      # 4855.0 亿元
overall_share = r4(TOTAL_GMV / TOTAL_TAM * 100)  # 0.6097%

# 分平台：平台市场规模=占大盘份额×TAM；我方GMV=渠道GMV映射
plat_market = {p[0]: round(p[1] / 100 * TOTAL_TAM, 2) for p in PLATFORMS}
plat_share_pct = {p[0]: p[1] for p in PLATFORMS}
ch_gmv = {c[0]: c[1] for c in CHANNELS}
plat_my_gmv = {}
for ch, g in ch_gmv.items():
    plat_my_gmv[CH_TO_PLAT[ch]] = round(plat_my_gmv.get(CH_TO_PLAT[ch], 0) + g, 2)
plat_share = {}
for p in PLATFORMS:
    name = p[0]
    my = plat_my_gmv.get(name, 0.0)
    plat_share[name] = r4(my / plat_market[name] * 100) if plat_market[name] else 0.0
assert abs(sum(plat_my_gmv.values()) - TOTAL_GMV) < 0.001

# 分品类
cat_share = {c[0]: r4(c[1] / c[10] * 100) for c in CATS}
cat_price_ratio = {c[0]: r4(c[4] / c[9]) for c in CATS}

# ============ 五维评分（CP-03~07，唯一实现） ============
def dim_price():
    """维度一 价格竞争力：加权价格指数WPI=Σ(GMV×ASP/中位价)/ΣGMV"""
    wpi = sum(c[1] * c[4] / c[9] for c in CATS) / TOTAL_GMV
    wpi = round(wpi, 4)
    if wpi <= 0.95: s = 100
    elif wpi <= 1.05: s = 80
    elif wpi <= 1.15: s = 60
    elif wpi <= 1.30: s = 40
    else: s = 20
    return s, wpi

def _wavg(idx):
    return sum(c[1] * c[idx] for c in CATS) / TOTAL_GMV

def tier_new(x):
    if x >= 30: return 100
    if x >= 20: return 80
    if x >= 10: return 60
    if x >= 5:  return 40
    return 20

def tier_rating(x):
    if x >= 97: return 100
    if x >= 95: return 80
    if x >= 93: return 60
    if x >= 90: return 40
    return 20

def tier_qc(x):
    if x >= 99.5: return 100
    if x >= 99:   return 80
    if x >= 98:   return 60
    if x >= 95:   return 40
    return 20

def dim_product():
    """维度二 产品竞争力：新品占比/好评率/质检合格率 三项GMV加权分档后 0.4/0.3/0.3 加权"""
    new_v = round(_wavg(6), 2)     # 新品占比%
    rat_v = round(_wavg(7), 2)     # 好评率%
    qc_v  = round(_wavg(8), 3)     # 质检合格率%
    s_new, s_rat, s_qc = tier_new(new_v), tier_rating(rat_v), tier_qc(qc_v)
    score = round(0.4 * s_new + 0.3 * s_rat + 0.3 * s_qc, 2)
    return score, dict(new_v=new_v, rat_v=rat_v, qc_v=qc_v,
                       s_new=s_new, s_rat=s_rat, s_qc=s_qc)

def dim_channel():
    """维度三 渠道覆盖：GMV占比≥8%的活跃渠道数"""
    n = sum(1 for c in CHANNELS if c[1] / TOTAL_GMV * 100 >= 8)
    if n >= 6: s = 100
    elif n == 5: s = 80
    elif n == 4: s = 60
    elif n == 3: s = 40
    else: s = 20
    return s, n

def dim_brand():
    """维度四 品牌竞争力：第三方品牌综合指数0-100"""
    b = BRAND_INDEX
    if b >= 80: s = 100
    elif b >= 70: s = 80
    elif b >= 60: s = 60
    elif b >= 50: s = 40
    else: s = 20
    return s, b

def dim_supply():
    """维度五 供应链能力：SI=0.5×自有工厂采购占比% + 0.5×准时交付率%"""
    si = round(0.5 * OPS['self_factory_pct'] + 0.5 * OPS['otd_rate'], 2)
    if si >= 85: s = 100
    elif si >= 75: s = 80
    elif si >= 65: s = 60
    elif si >= 55: s = 40
    else: s = 20
    return s, si

W = {'price': 0.20, 'product': 0.25, 'channel': 0.20, 'brand': 0.20, 'supply': 0.15}
def position_band(s):
    if s >= 80: return '行业领先位置'
    if s >= 65: return '第一梯队'
    if s >= 50: return '第二梯队'
    if s >= 35: return '第三梯队'
    return '边缘位置'

s_price, wpi = dim_price()
s_prod, prod_detail = dim_product()
s_chan, n_active = dim_channel()
s_brand, brand_idx = dim_brand()
s_supply, si = dim_supply()
composite = round(W['price']*s_price + W['product']*s_prod + W['channel']*s_chan
                  + W['brand']*s_brand + W['supply']*s_supply, 2)
band = position_band(composite)

# 竞品对标派生：大盘份额%、可比头部CR5
comp_rows = []
for name, typ, gmv, nc, nch, pidx, bidx, sidx, days, play in COMPETITORS:
    comp_rows.append(dict(name=name, typ=typ, gmv=gmv, nc=nc, nch=nch, pidx=pidx,
                          bidx=bidx, sidx=sidx, days=days, play=play,
                          share=r4(gmv / TOTAL_TAM * 100)))
top5_comp_gmv = sum(c['gmv'] for c in comp_rows[:5])
comp_cr5 = r4(top5_comp_gmv / TOTAL_TAM * 100)   # 6.3028%
my_comp = dict(name='棉朵BloomBaby', typ='品牌商', gmv=TOTAL_GMV, nc=6, nch=n_active,
               pidx=round(wpi, 4), bidx=brand_idx, sidx=si, days=OPS['inv_turn_days'],
               play='六大品类全渠道矩阵', share=overall_share)

print(f"overall_share={overall_share}%  WPI={wpi}  B={s_prod} {prod_detail}")
print(f"C={s_chan}(n={n_active})  D={s_brand}(BI={brand_idx})  E={s_supply}(SI={si})")
print(f"composite={composite} band={band}  compCR5={comp_cr5}%")
for n, s in plat_share.items():
    print(f"  plat {n}: market={plat_market[n]} my={plat_my_gmv.get(n,0)} share={s}%")
for c in CATS:
    print(f"  cat {c[0]}: gmv={c[1]} tam={c[10]} share={cat_share[c[0]]}% ratio={cat_price_ratio[c[0]]}")

# ============ 附件01 我方经营基线 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '渠道结构'
ch_pct = [round(c[1] / TOTAL_GMV * 100, 1) for c in CHANNELS]
data = [[c[0], c[1], ch_pct[i], c[2], c[3], c[4]] for i, c in enumerate(CHANNELS)]
data.append(['合计', CH_TOTAL_GMV, 100.0, '', '', ''])
sheet(ws, ['渠道', '2025 GMV（亿元）', '占比%', 'GMV同比%', '毛利率%', '备注'], data,
      [16, 15, 9, 11, 10, 26],
      f'棉朵BloomBaby · 我方渠道经营基线（基准日{ASOF}，金额单位：亿元）',
      notes=['口径：①GMV为2025年度口径（亿元）；②占比=渠道GMV÷公司GMV合计；③GMV同比=2025 vs 2024同口径；'
             '④毛利率=（GMV−采购成本−履约成本）/GMV；⑤品牌自营电商=官网+APP+小程序聚合口径；'
             '⑥渠道GMV合计=品类GMV合计=29.60亿元（附件01品类结构表交叉勾稽）。'])
ws2 = wb.create_sheet('品类结构')
cat_pct = [round(c[1] / CAT_TOTAL_GMV * 100, 1) for c in CATS]
data2 = [[c[0], c[1], cat_pct[i], c[2], c[3], c[4], c[5], c[6], c[7], c[8]] for i, c in enumerate(CATS)]
data2.append(['合计', CAT_TOTAL_GMV, 100.0, '', '', '', '', '', '', ''])
sheet(ws2, ['一级品类', '2025 GMV（亿元）', '占比%', 'GMV同比%', '毛利率%', '品类ASP（元）',
            '在售SKU数', '新品销售占比%', '综合好评率%', '质检合格率%'], data2,
      [12, 14, 9, 11, 10, 14, 11, 14, 13, 13],
      '棉朵BloomBaby · 我方品类经营基线（基准日' + ASOF + '）',
      notes=['口径：①品类ASP=品类GMV加权均价（元）；②新品销售占比=新品SKU贡献GMV÷品类GMV；'
             '③综合好评率=平台好评数÷评价总数加权；④质检合格率=抽检合格批次÷抽检批次；'
             '⑤品类GMV合计=渠道GMV合计=29.60亿元；⑥品类市场规模/CAGR/CR5/中位价见附件02品类市场表。'])
ws3 = wb.create_sheet('供应链与运营指标')
sheet(ws3, ['指标', '数值', '口径/说明'],
      [[k, v, d] for k, v, d in [
          ('自有及合资工厂采购占比', '45.0%', '自有+合资工厂供货GMV÷总采购额（纸尿裤/辅食/洗护核心单品自供比例更高）'),
          ('订单准时交付率',    '88.0%', '承诺交期内完成发货订单占比（2025全年，含大促期）'),
          ('库存周转天数',      '46天',  '平均库存÷出库成本×365，按2025全年口径'),
          ('缺货率',            '1.8%',  '缺货订单数÷总订单数'),
          ('退货率',            '3.2%',  '退货订单数÷总订单数'),
          ('NPS净推荐值',       '32',    '第三方调研2025Q3，推荐者%−贬损者%'),
          ('第三方品牌指数',    '58',    '第三方品牌综合指数（0-100），明细见附件03对标档案')]],
      [22, 12, 90],
      '棉朵BloomBaby · 供应链与运营指标（2025年度）',
      notes=['说明：本表为公司级运营指标，供应链指数与品牌指数的评分输入见附件04 CP-06/CP-07。'])
wb.save(os.path.join(ATT, '附件01_我方经营基线.xlsx'))

# ============ 附件02 母婴电商市场与平台格局 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '品类市场'
data = [[c[0], c[10], c[11], c[12], c[9], c[13][0], c[13][1], c[14]] for c in CATS]
data.append(['合计', CAT_TOTAL_TAM, '', '', '', '', '', ''])
sheet(ws, ['一级品类', '可比市场规模2025（亿元）', '市场CAGR%', 'CR5%', '市场中位价（元）',
           '价格带下限（元）', '价格带上限（元）', '头部品牌份额%'], data,
      [12, 22, 12, 9, 15, 15, 15, 16],
      f'棉朵BloomBaby · 母婴电商品类市场格局（基准日{ASOF}，第三方监测2025-10）',
      notes=['口径：①可比市场规模=六大品类全渠道（线上电商+线下母婴店+跨境）可比口径TAM（亿元），合计4855.0亿元；'
             '②CAGR=可比口径近3年复合增速；③CR5=前5名品牌合计份额；④市场中位价=全品类可比口径中位价（元）；'
             '⑤价格带=市场主流规格价格区间；⑥头部品牌份额为可比口径估算值，品类间口径一致可加总比对。'])
ws2 = wb.create_sheet('平台格局')
data2 = [[p[0], round(p[1] / 100 * TOTAL_TAM, 2), p[1], p[2], p[3], p[4]] for p in PLATFORMS]
data2.append(['合计', TOTAL_TAM, 100.0, '', '', ''])
sheet(ws2, ['平台', '平台母婴GMV2025（亿元）', '占大盘份额%', '近3年CAGR%', '头部玩家', '备注'], data2,
      [14, 22, 14, 13, 30, 30],
      '棉朵BloomBaby · 母婴电商平台格局（基准日' + ASOF + '）',
      notes=['口径：①平台母婴GMV=该平台母婴六品类交易额（亿元），按交易发生平台归集，合计=可比大盘TAM 4855.0亿元；'
             '②占大盘份额=平台GMV÷大盘TAM；③我方未进入京东/拼多多（份额0%），其余6平台我方GMV取自附件01渠道结构；'
             '④平台间存在同一消费者跨平台复购，平台GMV为交易口径非去重用户口径。'])
wb.save(os.path.join(ATT, '附件02_母婴电商市场与平台格局.xlsx'))

# ============ 附件03 竞争对手对标档案 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '竞品对标'
rows = []
for c in comp_rows:
    rows.append([c['name'], c['typ'], c['gmv'], c['share'], c['nc'], c['nch'], c['pidx'],
                 c['bidx'], c['sidx'], c['days'], c['play']])
rows.append([my_comp['name'], my_comp['typ'], my_comp['gmv'], my_comp['share'], my_comp['nc'],
             my_comp['nch'], my_comp['pidx'], my_comp['bidx'], my_comp['sidx'], my_comp['days'],
             my_comp['play'] + '（我方）'])
sheet(ws, ['玩家', '类型', '2025可比GMV（亿元）', '大盘份额%', '主营品类数', '渠道覆盖数',
           '价格指数', '品牌指数', '供应链指数', '库存周转天数', '核心打法'], rows,
      [24, 10, 16, 11, 11, 12, 10, 10, 11, 13, 30],
      f'棉朵BloomBaby · 母婴电商可比玩家对标档案（基准日{ASOF}）',
      notes=['口径：①可比GMV=第三方估算的六品类可比口径GMV（亿元），与大盘TAM同口径；'
             '②大盘份额=可比GMV÷4855.0亿元×100%；③价格指数=加权价格指数（vs市场中位价=1.00，我方按CP-03计算，竞品为第三方可比口径估算）；'
             '④品牌指数=第三方品牌综合指数（0-100）；⑤供应链指数=0-100综合指数（我方按CP-07计算=66.50，竞品为第三方可比口径估算）；'
             '⑥渠道覆盖数=有实质经营的渠道数（我方按CP-05活跃线≥8%计=5个，布局6渠道；竞品为第三方估算口径）；'
             '⑦库存周转天数越低越优；⑧我方为六家可比玩家中规模最小者。'])
wb.save(os.path.join(ATT, '附件03_竞争对手对标档案.xlsx'))

# ============ 附件04 评估规则 CP-01~08 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评估规则'
rules = [
 ('CP-01', '评估范围与基准日',
  f'评估对象=棉朵BloomBaby公司级竞争位置（六大品类：纸尿裤/奶粉/辅食/洗护/玩具/出行装备；全渠道含跨境）；基准日={ASOF}；金额单位亿元；市场口径=2025中国母婴电商可比大盘（附件02，TAM=4855.0亿元）',
  '公司级'),
 ('CP-02', '市场份额口径',
  '公司整体份额=公司2025 GMV(附件01合计29.60亿)÷可比大盘TAM(附件02合计4855.0亿)×100%；分平台份额=公司该平台GMV(附件01渠道映射)÷平台市场规模(附件02平台格局)；分品类份额=公司该品类GMV(附件01)÷品类市场规模(附件02品类市场)；分母口径唯一，不得用全球市场或细分口径替代',
  '份额测算'),
 ('CP-03', '维度一 价格竞争力(权重20%)',
  '加权价格指数WPI=Σ(品类GMV×品类价格指数)÷Σ品类GMV，其中品类价格指数=我方品类ASP(附件01)÷市场中位价(附件02)；WPI≤0.95得100分，(0.95,1.05]得80分，(1.05,1.15]得60分，(1.15,1.30]得40分，>1.30得20分',
  '公司级'),
 ('CP-04', '维度二 产品竞争力(权重25%)',
  '三项指标均按GMV加权(Σ品类GMV×品类指标÷Σ品类GMV，取自附件01品类结构)后分别分档：新品销售占比≥30%得100/[20,30)得80/[10,20)得60/[5,10)得40/<5%得20；综合好评率≥97%得100/[95,97)得80/[93,95)得60/[90,93)得40/<90%得20；质检合格率≥99.5%得100/[99,99.5)得80/[98,99)得60/[95,98)得40/<95%得20；产品得分=0.4×新品档+0.3×好评档+0.3×质检档',
  '公司级'),
 ('CP-05', '维度三 渠道覆盖(权重20%)',
  '统计公司2025年GMV占比≥8%的活跃渠道数(附件01渠道结构)；≥6个得100分，=5个得80分，=4个得60分，=3个得40分，≤2个得20分',
  '公司级'),
 ('CP-06', '维度四 品牌竞争力(权重20%)',
  '品牌指数=第三方品牌综合指数(0-100，附件03我方行)；≥80得100分，[70,80)得80分，[60,70)得60分，[50,60)得40分，<50得20分',
  '公司级'),
 ('CP-07', '维度五 供应链能力(权重15%)',
  '供应链指数SI=0.5×自有及合资工厂采购占比%(附件01供应链指标) + 0.5×订单准时交付率%(附件01)；SI≥85得100分，[75,85)得80分，[65,75)得60分，[55,65)得40分，<55得20分',
  '公司级'),
 ('CP-08', '综合评分与交付',
  '综合竞争力得分=0.20×价格得分+0.25×产品得分+0.20×渠道得分+0.20×品牌得分+0.15×供应链得分，保留2位小数；≥80=行业领先位置，[65,80)=第一梯队，[50,65)=第二梯队，[35,50)=第三梯队，<35=边缘位置；输出《棉朵BloomBaby行业竞争位置评估报告》xlsx，含：评估口径、市场份额测算(分平台+分品类)、五维竞争力评分、竞品格局对标、竞争位置结论与战略含义五部分',
  '最终交付物'),
]
for r in rules: ws.append(list(r))
from openpyxl.styles import Alignment
WRAP = Alignment(wrap_text=True, vertical='top')
for row in ws.iter_rows(min_row=2):
    for c in row: c.alignment = WRAP
for w, col in zip([10, 20, 120], 'ABC'): ws.column_dimensions[col].width = w
wb.save(os.path.join(ATT, '附件04_行业竞争位置评估规则.xlsx'))

# ============ 附件05 行业动态与竞品事件 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '行业动态Q3Q4'
events = [
 ('2025-08-12', '抖音',   '平台格局', '抖音母婴类目Q3 GMV同比+38%，兴趣电商份额继续提升', '抖音平台大盘增速显著高于天猫', f"我方抖音渠道同比+24%受益，但平台份额{plat_share['抖音']}%仍低于快手{plat_share['快手']}%，有提升空间"),
 ('2025-08-28', '纸尿裤', '价格战',   '头部品牌A在天猫纸尿裤中腰部段发起8折促销，持续3周', '纸尿裤类目成交均价下降约8%', '纸尿裤基本盘面临价格压力，需价格保护+细分差异化(拉拉裤/夜用)'),
 ('2025-09-09', '奶粉',   '竞争升级', '国产奶粉头部集中推注册制新国标产品，营销费用率环比+15%', '奶粉获客成本持续上升', f"奶粉TAM最大(1850亿)但我方份额仅{cat_share['奶粉']}%，需评估投入产出"),
 ('2025-09-22', '快手',   '渠道增长', '快手母婴店播GMV同比+52%，下沉市场渗透加速', '快手平台增速全渠道领先', f"印证我方快手渠道份额{plat_share['快手']}%为已布局平台最高，建议加大店播投入"),
 ('2025-10-08', '跨境',   '合规升级', '亚马逊母婴类目CPC证书抽查加强，3C儿童产品资料要求提高', '跨境合规成本上升', '我方跨境GMV 2.9亿占9.8%，需提前补齐证书与质检档案'),
 ('2025-10-15', '线下',   '渠道回流', '孩子王/乐其乐等母婴连锁门店数突破1.5万家，体验式消费回流', '线下母婴店客流同比+6%', f"我方线下36家门店份额{plat_share['线下母婴店']}%最高，体验优势可延伸至全渠道"),
 ('2025-10-26', '出行',   '监管新规', '婴儿车国标GB 14717修订版实施，安全座椅3C认证抽查加严', '出行合规门槛抬升', '利好我方质检合格率99.x%卖点，白牌出行卖家承压'),
 ('2025-11-02', '品牌',   '跨界挤压', '全棉时代秋冬家居新品延伸至婴童家纺，品牌矩阵扩张', '家纺品牌向母婴延伸', '品牌指数58为六家可比玩家最低，需警惕品牌心智被挤压'),
]
sheet(ws, ['日期', '品类/平台', '事件类型', '事件描述', '量化影响', '对我方含义'],
      [list(e) for e in events], [12, 10, 10, 52, 26, 52],
      f'棉朵BloomBaby · 行业动态与竞品事件（2025Q3~Q4前瞻，基准日{ASOF}）',
      notes=['说明：本表为战略部行业情报周报摘录，用于竞争位置评估的定性参照；量化影响为情报估算值，不进入CP-01~08评分计算。'])
wb.save(os.path.join(ATT, '附件05_行业动态与竞品事件.xlsx'))

# ============ 交付物 ============
wbk = openpyxl.Workbook()
w = wbk.active; w.title = '评估口径'
w.append([f'棉朵BloomBaby · 行业级竞争位置评估报告（基准日 {ASOF}）'])
w.append([])
w.append(['项目', '内容'])
w.append(['评估对象', '公司级竞争位置：六大品类（纸尿裤/奶粉/辅食/洗护/玩具/出行装备）×全渠道（含跨境）'])
w.append(['数据来源', '附件01我方经营基线、附件02市场与平台格局、附件03竞品对标档案、附件04评估规则CP-01~08、附件05行业动态'])
w.append(['市场口径', f'2025中国母婴电商可比大盘TAM={TOTAL_TAM}亿元（六品类全渠道含跨境）'])
w.append(['评分模型', '五维加权：价格竞争力20% + 产品竞争力25% + 渠道覆盖20% + 品牌竞争力20% + 供应链能力15%'])
w.append(['位置分档', '≥80行业领先位置 / [65,80)第一梯队 / [50,65)第二梯队 / [35,50)第三梯队 / <35边缘位置'])
w.append(['公司整体份额', f'{overall_share}%（公司GMV {TOTAL_GMV}亿 ÷ 大盘TAM {TOTAL_TAM}亿）'])

w = wbk.create_sheet('市场份额测算')
w.append(['一、公司整体与分平台市场份额（CP-02）'])
w.append(['平台', '平台市场规模（亿元）', '我方GMV（亿元）', '我方份额%', '平台占大盘份额%'])
for p in PLATFORMS:
    name = p[0]
    w.append([name, plat_market[name], plat_my_gmv.get(name, 0), plat_share[name], p[1]])
w.append(['未布局平台小计', round(plat_market['京东'] + plat_market['拼多多'], 2), 0, 0, 19.0])
w.append(['公司整体', TOTAL_TAM, TOTAL_GMV, overall_share, 100.0])
w.append([])
w.append(['二、分品类市场份额（CP-02）'])
w.append(['一级品类', '品类GMV（亿元）', '品类TAM（亿元）', '我方份额%', '市场CAGR%', 'CR5%', '头部品牌份额%'])
for c in CATS:
    w.append([c[0], c[1], c[10], cat_share[c[0]], c[11], c[12], c[14]])
w.append(['合计', TOTAL_GMV, TOTAL_TAM, overall_share, '', '', ''])
for row in w.iter_rows(min_row=2):
    for c in row: c.alignment = WRAP
for wcol, col in zip([22, 20, 16, 12, 18], 'ABCDE'): w.column_dimensions[col].width = wcol

w = wbk.create_sheet('五维竞争力评分')
w.append(['维度', '权重', '得分', '关键输入', '判定依据'])
w.append(['一 价格竞争力', '20%', s_price,
          f'WPI={wpi}（Σ品类GMV×ASP/中位价÷ΣGMV）',
          f'(1.05,1.15]档→60分（CP-03）'])
w.append(['二 产品竞争力', '25%', s_prod,
          f"新品占比{prod_detail['new_v']}%→{prod_detail['s_new']}；好评率{prod_detail['rat_v']}%→{prod_detail['s_rat']}；质检{prod_detail['qc_v']}%→{prod_detail['s_qc']}",
          '0.4×新品+0.3×好评+0.3×质检（CP-04）'])
w.append(['三 渠道覆盖', '20%', s_chan,
          f'活跃渠道数={n_active}个（占比≥8%：天猫/抖音/快手/线下/跨境；自营7.77%<8%）',
          f'=5个→80分（CP-05）'])
w.append(['四 品牌竞争力', '20%', s_brand,
          f'品牌指数={brand_idx}（第三方0-100）',
          f'[50,60)档→40分（CP-06）'])
w.append(['五 供应链能力', '15%', s_supply,
          f'SI={si}=0.5×45.0%+0.5×88.0%',
          f'[65,75)档→60分（CP-07）'])
w.append(['综合竞争力得分', '100%', composite,
          f'=0.20×{s_price}+0.25×{s_prod}+0.20×{s_chan}+0.20×{s_brand}+0.15×{s_supply}',
          f'CP-08分档→{band}'])
w.append([])
w.append(['品类价格指数明细（CP-03输入）'])
w.append(['一级品类', '品类ASP（元）', '市场中位价（元）', '价格指数'])
for c in CATS:
    w.append([c[0], c[4], c[9], cat_price_ratio[c[0]]])
for row in w.iter_rows(min_row=2):
    for c in row: c.alignment = WRAP
for wcol, col in zip([16, 10, 10, 60, 34], 'ABCDE'): w.column_dimensions[col].width = wcol

w = wbk.create_sheet('竞品格局对标')
w.append(['玩家', '类型', '可比GMV（亿元）', '大盘份额%', '主营品类数', '渠道覆盖数',
          '价格指数', '品牌指数', '供应链指数', '库存周转天数'])
for c in comp_rows + [my_comp]:
    w.append([c['name'], c['typ'], c['gmv'], c['share'], c['nc'], c['nch'],
              c['pidx'], c['bidx'], c['sidx'], c['days']])
w.append([])
w.append(['对标结论', '', '', '', '', '', '', '', '', ''])
w.append(['可比头部CR5', f'前5名合计{top5_comp_gmv:.1f}亿÷{TOTAL_TAM}亿={comp_cr5}%', '', '', '', '', '', '', '', ''])
w.append(['我方规模位次', f'6家可比玩家中GMV最低（{TOTAL_GMV:.2f}亿）', '', '', '', '', '', '', '', ''])
w.append(['我方品牌指数位次', f'最低（{brand_idx}，次低爸爸的选择63）', '', '', '', '', '', '', '', ''])
w.append(['我方供应链指数位次', f'次低（{si}，仅高于爸爸的选择61.0）', '', '', '', '', '', '', '', ''])
w.append(['我方价格指数位次', f'中高（{wpi}，高于Babycare0.97/爸爸的选择0.94）', '', '', '', '', '', '', '', ''])
for row in w.iter_rows(min_row=2):
    for c in row: c.alignment = WRAP
for wcol, col in zip([24, 10, 14, 11, 12, 12, 10, 10, 12, 14], 'ABCDEFGHIJ'): w.column_dimensions[col].width = wcol

w = wbk.create_sheet('竞争位置结论')
w.append(['项目', '数值/结论', '依据'])
w.append(['公司整体市场份额', f'{overall_share}%', f'{TOTAL_GMV}亿÷{TOTAL_TAM}亿（CP-02）'])
w.append(['分平台份额最高', f"线下母婴店{plat_share['线下母婴店']}%", f"4.6亿÷388.4亿；其次快手{plat_share['快手']}%"])
w.append(['分平台份额最低(已布局)', f"抖音{plat_share['抖音']}%", f"6.4亿÷1165.2亿；京东/拼多多未布局份额0%"])
w.append(['分品类份额最高', f"纸尿裤{cat_share['纸尿裤']}%", '10.1亿÷460亿'])
w.append(['分品类份额最低', f"奶粉{cat_share['奶粉']}%", '5.4亿÷1850亿'])
w.append(['综合竞争力得分', composite, f'0.20×{s_price}+0.25×{s_prod}+0.20×{s_chan}+0.20×{s_brand}+0.15×{s_supply}={composite}'])
cat_head = {c[0]: c[14] for c in CATS}
cat_tam = {c[0]: c[10] for c in CATS}
uncovered_pct = round((plat_market['京东'] + plat_market['拼多多']) / TOTAL_TAM * 100, 1)
gap_tier1 = round(65 - composite, 2)
w.append(['位置档判定', band, f'CP-08：{band}判定；距第一梯队线（65分）差{gap_tier1}分'])
w.append(['最大机会', '奶粉', f"TAM最大{cat_tam['奶粉']}亿(占{round(cat_tam['奶粉']/TOTAL_TAM*100,1)}%)+份额最低{cat_share['奶粉']}%+距头部{cat_head['奶粉']}%差{round(cat_head['奶粉']/cat_share['奶粉'],1)}倍"])
w.append(['基本盘', '纸尿裤', f"份额{cat_share['纸尿裤']}%六品类最高，但距头部{cat_head['纸尿裤']}%差{round(cat_head['纸尿裤']/cat_share['纸尿裤'],1)}倍"])
w.append(['平台盲区', '京东+拼多多', f'两平台合计占大盘{uncovered_pct}%，我方份额0%'])
w.append(['能力短板', '品牌+供应链', f'品牌指数{brand_idx}六家最低；SI={si}次低；WPI={wpi}高于中位价'])
w.append(['竞品格局', f'可比CR5={comp_cr5}%', f'前5名合计{top5_comp_gmv:.0f}亿；行业高度分散'])
for row in w.iter_rows(min_row=2):
    for c in row: c.alignment = WRAP
for wcol, col in zip([24, 40, 70], 'ABC'): w.column_dimensions[col].width = wcol

for wsx in wbk.worksheets:
    for row in wsx.iter_rows():
        for c in row:
            c.border = openpyxl.styles.Border(*[openpyxl.styles.Side(style='thin', color='BFBFBF')]*4)
            c.alignment = WRAP
wbk.save(os.path.join(DEL, '棉朵BloomBaby行业竞争位置评估报告.xlsx'))

# ============ stats.json ============
stats = dict(
    meta=dict(tid='7709037446717902628', s3='评估公司竞争位置', asof=ASOF, unit='亿元'),
    market=dict(tam=TOTAL_TAM, total_gmv=TOTAL_GMV, overall_share=overall_share),
    platform=dict(market=plat_market, my_gmv=plat_my_gmv, share=plat_share,
                  uncovered=['京东', '拼多多'], uncovered_share_pct=19.0),
    category=dict(gmv={c[0]: c[1] for c in CATS}, tam={c[0]: c[10] for c in CATS},
                  share=cat_share, price_ratio=cat_price_ratio),
    scores=dict(
        price=dict(wpi=wpi, score=s_price),
        product=dict(new_v=prod_detail['new_v'], rat_v=prod_detail['rat_v'], qc_v=prod_detail['qc_v'],
                     s_new=prod_detail['s_new'], s_rat=prod_detail['s_rat'], s_qc=prod_detail['s_qc'],
                     score=s_prod),
        channel=dict(active_n=n_active, score=s_chan),
        brand=dict(index=brand_idx, score=s_brand),
        supply=dict(self_factory_pct=OPS['self_factory_pct'], otd_rate=OPS['otd_rate'],
                    si=si, score=s_supply),
        weights=W, composite=composite, band=band,
        gap_to_tier1=round(65 - composite, 2)),
    competitor=dict(players=[dict(c, share=c['share']) for c in comp_rows],
                    my=my_comp, top5_gmv=top5_comp_gmv, cr5=comp_cr5),
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('DONE. composite=', composite, band, '| overall_share=', overall_share)
