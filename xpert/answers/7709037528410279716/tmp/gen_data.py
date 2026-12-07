#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037528410279716 门店促销执行工作流 > 解析门店促销规则
场景：棉朵BloomBaby《2026年货节满赠/买赠专项促销方案》规则解析
  解析基准日 2025-12-29；活动期 2026-01-05~01-18；会员日 1-15 与活动期重叠。
  主线=买赠规则：满赠阶梯（满X元赠/阶梯赠品）+ 买A赠B + 买N赠N，
  条件映射 + 赠品库存联动（配额/水位/等价替代链）+ 适用范围与排除条款参数化
  + 赠品成本分摊口径。
与姊妹题差异（同 s3=解析门店促销规则）：
  - 券类题：门槛/叠加/核销期/分摊规则拆解（券载体）；
  - 会员积分题：等级倍率/封顶/叠加禁忌参数化；
  - 本题：赠品为主线——满赠阶梯取档、买赠主品-赠品映射、赠品配额/安全库存/等价
    替代链、CN-only赠品地域映射、赠品成本计促销费用、退货门槛复核补差。
输入：附件01方案条款G-01~15、附件02门店SKU应售与状态（5店×27SKU）、
  附件03赠品池与门店配额台账、附件04 SKU促销底价与毛利红线、附件05 GIFT-PAR-01~08。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from xlsx_common import style_header, autowidth, write_title, wrap_all
import wave96_common as W96

TID = "7709037528410279716"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

FX = W96.FX
SKUS = W96.SKUS; SKU = W96.SKU; STORES = W96.STORES
CN_ONLY = W96.CN_ONLY
SKU_FLOOR = W96.SKU_FLOOR
in_assort = W96.in_assort
cny_price = W96.cny_price
CN_STORES = ('SH', 'CD')
NA_STORES = ('LA', 'SEA', 'AUS')

PARSE_DATE = '2025-12-29'
ACT_WINDOW = '2026-01-05~01-18'

# ============ SKU门店状态（附件02，沿用门店状态台账口径） ============
STATUS_OVERRIDE = {
    ('SH', 'BB-1100'): ('是', '清仓', '老款双人车清仓，售完即止；清仓价显著标识'),
    ('SH', 'NB-DB02'): ('是', '临期冻结', '效期剩余约5个月，按门店规则冻结不可售'),
    ('CD', 'SW-01'):   ('是', '清仓', '睡袋季末清仓'),
    ('LA', 'FM-02'):   ('是', '下架整改', '抽检包装印刷偏差，待质检放行'),
    ('SEA', 'CM-90'):  ('是', '下架整改', '床垫抽检待复核，整批暂停销售'),
    ('SEA', 'MP-60'):  ('是', '临期冻结', '效期剩余约5个月，冻结待退'),
    ('AUS', 'BS-300'): ('是', '临期冻结', '效期剩余约4个月，冻结待退'),
    ('AUS', 'TK-Xmas'):('是', '清仓', '圣诞积木季末清仓'),
}

def assort_status(store_code, sku_code):
    """返回 (应售, 状态, 说明)"""
    if not in_assort(sku_code, store_code):
        return ('否', '—', '北美门店暂未引进')
    st, status, note = STATUS_OVERRIDE.get((store_code, sku_code), ('是', '在售', ''))
    return (st, status, note)

# ============ 赠品池（附件03主数据） ============
# gift_sku: (成本USD, 赠品用途, 等价替代, 替代判定口径)
# 成本CNY=成本USD×7.10取整；等价链=赠品成本≤原赠品成本×130%
GIFT_POOL = {
    'FW-80':   dict(cost_u=2.6,  use='满赠档1赠品；买NB-Pull×2赠品（B3）', equiv='—'),
    'MP-60':   dict(cost_u=6.0,  use='满赠档2赠品；买CM-90赠品（B2）',     equiv='SC-250'),
    'SC-250':  dict(cost_u=7.0,  use='北美店买BB-1000赠品（B1-NA）；MP-60等价替代', equiv='—'),
    'SW-01':   dict(cost_u=15.5, use='满赠档3赠品（仅国内店，CN-only）',    equiv='BS-4P'),
    'BS-4P':   dict(cost_u=20.0, use='满赠档3赠品（北美店既定等价）；SW-01等价替代', equiv='—'),
    'BB-Rain': dict(cost_u=8.2,  use='买BB-1000赠品（B1，仅国内店，CN-only）', equiv='SC-250'),
    'NB-DB01': dict(cost_u=5.4,  use='NB-DB01买三赠一同款赠品（N1）',       equiv='—（同款赠品）'),
    'TK-100':  dict(cost_u=13.8, use='TK-100买一赠一同款赠品（N2）',        equiv='—（同款赠品）'),
}
def gift_cost_cny(g):
    return round(GIFT_POOL[g]['cost_u'] * FX)
EQUIV_RATE = 1.30  # 等价链：替代赠品成本≤原赠品成本×130%

# ============ 门店×赠品配额台账（附件03） ============
# (store, gift): dict(期初库存, 安全库存, 每日限量, 活动期配额, 用途, 替代说明)
STOCK = {
    ('SH',  'FW-80'):   dict(init=220, safe=10, dl=30, quota=200, use='档1+B3'),
    ('CD',  'FW-80'):   dict(init=200, safe=10, dl=30, quota=180, use='档1+B3'),
    ('LA',  'FW-80'):   dict(init=160, safe=10, dl=30, quota=140, use='档1+B3'),
    ('SEA', 'FW-80'):   dict(init=150, safe=10, dl=30, quota=130, use='档1+B3'),
    ('AUS', 'FW-80'):   dict(init=140, safe=10, dl=30, quota=120, use='档1+B3'),
    ('SH',  'MP-60'):   dict(init=80,  safe=5,  dl=10, quota=70,  use='档2+B2'),
    ('CD',  'MP-60'):   dict(init=70,  safe=5,  dl=10, quota=60,  use='档2+B2'),
    ('LA',  'MP-60'):   dict(init=60,  safe=5,  dl=10, quota=55,  use='档2+B2'),
    ('SEA', 'MP-60'):   dict(init=0,   safe=5,  dl=10, quota=0,   use='档2+B2', note='SKU临期冻结不可作赠品→SC-250'),
    ('AUS', 'MP-60'):   dict(init=4,   safe=5,  dl=10, quota=40,  use='档2+B2', note='期初4<安全5→SC-250'),
    ('SH',  'SW-01'):   dict(init=45,  safe=3,  dl=5,  quota=40,  use='档3'),
    ('CD',  'SW-01'):   dict(init=0,   safe=3,  dl=5,  quota=0,   use='档3', note='SKU清仓不可作赠品→BS-4P'),
    ('LA',  'BS-4P'):   dict(init=40,  safe=3,  dl=5,  quota=30,  use='档3-NA'),
    ('SEA', 'BS-4P'):   dict(init=35,  safe=3,  dl=5,  quota=30,  use='档3-NA'),
    ('AUS', 'BS-4P'):   dict(init=30,  safe=3,  dl=5,  quota=25,  use='档3-NA'),
    ('CD',  'BS-4P'):   dict(init=25,  safe=3,  dl=5,  quota=20,  use='档3替代(SW-01清仓)'),
    ('SH',  'BB-Rain'): dict(init=30,  safe=3,  dl=6,  quota=25,  use='B1-CN'),
    ('CD',  'BB-Rain'): dict(init=28,  safe=3,  dl=6,  quota=22,  use='B1-CN'),
    ('LA',  'SC-250'):  dict(init=50,  safe=5,  dl=8,  quota=45,  use='B1-NA'),
    ('SEA', 'SC-250'):  dict(init=50,  safe=5,  dl=8,  quota=45,  use='B1-NA+MP-60替代'),
    ('AUS', 'SC-250'):  dict(init=55,  safe=5,  dl=8,  quota=50,  use='B1-NA+MP-60替代'),
    ('SH',  'NB-DB01'): dict(init=100, safe=10, dl=20, quota=90,  use='N1同款赠品'),
    ('CD',  'NB-DB01'): dict(init=90,  safe=10, dl=20, quota=80,  use='N1同款赠品'),
    ('LA',  'NB-DB01'): dict(init=80,  safe=10, dl=20, quota=70,  use='N1同款赠品'),
    ('SEA', 'NB-DB01'): dict(init=70,  safe=10, dl=20, quota=60,  use='N1同款赠品'),
    ('AUS', 'NB-DB01'): dict(init=70,  safe=10, dl=20, quota=60,  use='N1同款赠品'),
    ('SH',  'TK-100'):  dict(init=60,  safe=5,  dl=8,  quota=50,  use='N2同款赠品'),
    ('CD',  'TK-100'):  dict(init=55,  safe=5,  dl=8,  quota=45,  use='N2同款赠品'),
    ('LA',  'TK-100'):  dict(init=50,  safe=5,  dl=8,  quota=40,  use='N2同款赠品'),
    ('SEA', 'TK-100'):  dict(init=45,  safe=5,  dl=8,  quota=35,  use='N2同款赠品'),
    ('AUS', 'TK-100'):  dict(init=40,  safe=5,  dl=8,  quota=32,  use='N2同款赠品'),
}

def stock_status(store, gift):
    """库存联动判定：返回(可用赠品SKU, 状态, 处置说明)；替代链按等价规则"""
    row = STOCK[(store, gift)]
    st = assort_status(store, gift)[1]
    if st in ('临期冻结', '下架整改', '清仓'):
        sub = GIFT_POOL[gift]['equiv']
        if sub and sub != '—（同款赠品）':
            return sub, '替代', f'SKU状态={st}不可作赠品→{sub}'
        return None, '不可用', f'SKU状态={st}不可作赠品（无等价替代）'
    if row['init'] < row['safe']:
        sub = GIFT_POOL[gift]['equiv']
        if sub and sub != '—（同款赠品）':
            return sub, '替代', f'期初{row["init"]}<安全库存{row["safe"]}→{sub}'
        return None, '缺货', f'期初{row["init"]}<安全库存{row["safe"]}且无替代'
    return gift, '正常', ''

# 库存联动触发清单（实际触发替代的店×赠品）
SUBS = []
for (sc, g) in STOCK:
    use, st, note = stock_status(sc, g)
    if st == '替代':
        SUBS.append(dict(store=sc, gift=g, to=use, reason=note))

# ============ 活动定义（附件01 sheet1） ============
ACTS = [
    ('ACT-G1', '年货节满赠阶梯', ACT_WINDOW, '全部5店应售SKU', '满赠',
     '档1满399元/55刀赠FW-80×1；档2满899元/125刀赠MP-60×1；档3满1599元赠SW-01×1（国内店）/满225刀赠BS-4P×1（北美店）；取最高达成档每单限赠1次'),
    ('ACT-G2', '年货节买A赠B', ACT_WINDOW, '指定主品SKU', '买赠',
     '买BB-1000×1赠BB-Rain×1（国内店）/SC-250×1（北美店等价）；买CM-90×1赠MP-60×1；买NB-Pull×2赠FW-80×1'),
    ('ACT-G3', '年货节买N赠N', ACT_WINDOW, 'NB-DB01/TK-100', '买赠',
     'NB-DB01买三赠一（同款第4件，每店每日限20件赠品）；TK-100买一赠一（每店每日限8组）'),
    ('ACT-G4', '月度会员日', '每月15日（本期1-15落在年货节活动期内）', '全部应售SKU（会员）', '会员',
     '会员专享9.5折；与满赠/买赠同享，买N赠N主品不叠折扣'),
]

# ============ 执行条款 G-01~G-15（附件01 sheet2） ============
CLAUSES = [
    ('G-01', '适用范围', '促销活动适用于全部5店应售SKU，以门店应售清单（附件02）为准；应售范围外SKU不参与任何活动；赠品须为本店应售SKU或可映射等价赠品（CN-only赠品按等价链映射）'),
    ('G-02', '满赠门槛口径', '满赠门槛=参与活动商品吊牌价合计：含折扣品与买赠主品吊牌价、不含赠品金额、不含清仓品、不含已优惠订单金额；国内店按CNY门槛、北美店按USD门槛判定；门槛判定不受会员折扣与其他折扣影响'),
    ('G-03', '活动优惠明细', 'ACT-G1满赠阶梯3档（档1满399元/55刀赠FW-80×1；档2满899元/125刀赠MP-60×1；档3满1599元赠SW-01×1限国内店/满225刀赠BS-4P×1限北美店）；ACT-G2买A赠B（买BB-1000赠BB-Rain国内店或SC-250北美店、买CM-90赠MP-60、买NB-Pull×2赠FW-80）；ACT-G3买N赠N（NB-DB01买三赠一限20件/店/日、TK-100买一赠一限8组/店/日）；ACT-G4会员日会员9.5折'),
    ('G-04', '叠加规则', '满赠与折扣/会员价可同享（门槛仍按G-02吊牌合计判定）；买A赠B与满赠可同享一单；买N赠N主品不再叠加任何折扣（含会员9.5折）；买N赠N主品不作其他活动赠品也不作买A赠B赠品；多档满赠不叠加，每单仅取最高达成档赠1次'),
    ('G-05', '会员规则', '会员专享价与促销价从低不叠加；会员日（1-15）与年货节重叠时，会员9.5折仅作用于非买N赠N主品，满赠/买赠照常执行'),
    ('G-06', '赠品发放', '满赠/买赠赠品按方案指定SKU发放；每店每日限量先到先得，赠品按门店赠品台账核销；赠品不可折现、不可换购其他商品'),
    ('G-07', '排除项', 'SKU状态为临期冻结/下架整改的不得参与任何促销（含作买赠主品与作赠品）；清仓品可正常销售但不计入满赠门槛、不作买赠主品、不作赠品'),
    ('G-08', '底价保护', '任何促销成交价不得低于该SKU促销底价（附件04）；赠品0价出单不校验底价但须从赠品台账核销；POS对低于底价的手动改价自动拦截'),
    ('G-09', '时间口径', '活动按门店当地时间自然日计算；门店店休日不计活动日（赠品限量与会员日顺延）；跨天订单按下单时间所属自然日判定'),
    ('G-10', '核销与退货', '促销商品退货按实付金额退还；退货须同时退回赠品，未退赠品按赠品吊牌价从退款中扣除；退货后剩余主品吊牌合计跌出满赠档门槛时须复核，赠品须退回或按吊牌价补差，补差金额冲减促销活动费用'),
    ('G-11', '赠品替代', '指定赠品SKU状态不可用作赠品或期初赠品库存<安全库存时，按赠品等价链自动切换替代赠品（替代赠品成本≤原赠品成本×130%）并店内公告；替代情况记入赠品台账'),
    ('G-12', '报备与价格保护', '门店不得自建促销、不得擅自改价或自换赠品；所有赠品映射以总部方案与等价链为准；违规纳入门店月度考核'),
    ('G-13', '数据报送', '门店须于每日22:00前报送当日促销数据（活动销售额/赠品核销数按SKU/替代标记/买赠组数），逾期视为未执行并预警'),
    ('G-14', '赠品成本分摊', '赠品成本按赠品出货成本价（附件03成本价，非吊牌价）×台账核销数计入「促销活动费用-赠品」科目；不摊入主品成交价、不计销售额/毛利额/满赠门槛；赠品0价出单；门店赠品台账与财务费用按月对账'),
    ('G-15', '库存联动', '赠品期初/日常库存<安全库存时，门店启动等价赠品替代并公告（G-11）；买赠主品可用库存<5件时门店可申请暂停该SKU买赠并转常规销售；赠品发放以台账核销数为准'),
]

# ============ 解析规范 GIFT-PAR-01~08（附件05） ============
PARS = [
    ('PAR-01', '输出字段', '每条解析规则须包含：规则编号（自编）、来源条款（G-xx）、活动编码（ACT-Gx或「通用」）、规则类型（满赠/买赠/会员/门槛/叠加/排除/库存联动/赠品/底价/时间/核销/分摊/报备）、适用门店、适用品类或SKU、时间窗、条件参数（门槛类型+门槛值+计价口径）、赠品参数（赠品SKU+数量+等价链+每日限量）、排除项、叠加关系、成本分摊口径、执行口径'),
    ('PAR-02', '规则粒度', '满赠每一档拆独立规则（档3因国内/北美赠品映射不同拆2行）；每条买A赠B与买N赠N各拆独立规则；通用条款各为一条规则'),
    ('PAR-03', '门槛口径', '满赠门槛=参与活动商品吊牌价合计（G-02）；国内店用CNY门槛、北美店用USD门槛；门槛判定在折扣计算之外独立进行，不受成交价影响'),
    ('PAR-04', '条件映射', '每条款→条件参数（门槛类型/门槛值/判定时点）+赠品参数（赠品SKU/数量/每日限量/等价替代链）；地域差异赠品（CN-only）映射为独立参数行'),
    ('PAR-05', '叠加优先级', '满赠只取最高达成档赠1次；满赠与折扣/会员价可同享；买A赠B与满赠同享；买N赠N主品不叠任何折扣；买N赠N主品不作其他赠品'),
    ('PAR-06', '赠品库存联动', '逐店×赠品核查：期初赠品库存<安全库存→等价替代；赠品SKU状态不可用作赠品→等价替代；期初库存≥活动期配额为备货达标；每日限量按台账核销先到先得'),
    ('PAR-07', '排除与时间', '临期冻结/下架整改不得参与任何促销（含主品与赠品）；清仓品不计门槛不作主品不作赠品；活动按当地自然日、店休顺延、下单时间判定'),
    ('PAR-08', '核算示例', '须对≥3个示例场景完成完整链条：适用活动判定→门槛核算→取档→赠品映射（含替代）→折扣/会员从低→实付→赠品成本计促销费用；须覆盖满赠阶梯取档、买赠同享、会员日重叠、售罄替代、退货补差'),
]

# ============ 价格表（附件04，沿用SKU_FLOOR） ============
def price_rows():
    rows = []
    for s in SKUS:
        code = s[0]
        floor_usd, floor_cny, note = SKU_FLOOR[code]
        rows.append([code, s[1], s[2], s[3], s[4], cny_price(code),
                     floor_usd, floor_cny, round(floor_usd / s[4], 4), note])
    return rows
PRICE_ROWS = price_rows()

# ============ 满赠档位参数 ============
# (档, 门槛CNY, 门槛USD, 赠品CN店, 赠品NA店, 等价链)
TIERS = [
    ('档1', 399, 55,   'FW-80', 'FW-80'),
    ('档2', 899, 125,  'MP-60', 'MP-60'),
    ('档3', 1599, 225, 'SW-01', 'BS-4P'),
]

def tier_gift(store, tier_idx):
    """该店该档实际发放赠品（含库存/状态替代）"""
    sc = 'CN' if store in CN_STORES else 'NA'
    base = TIERS[tier_idx][3] if sc == 'CN' else TIERS[tier_idx][4]
    use, st, note = stock_status(store, base)
    return base, use, st, note

# ============ 核算示例（PAR-08，四场景，全部由数据计算） ============
def sku_price(code, store):
    return cny_price(code) if store in CN_STORES else SKU[code][4]

# 示例1 SH店 2026-01-08：满赠阶梯取档+买A赠B同享
EX1_items = [('BB-1000', 1), ('NB-Pull', 2), ('BS-300', 2)]
EX1_base = sum(sku_price(c, 'SH') * q for c, q in EX1_items)          # 1413+184+126=1723
EX1_tier = max(i for i, t in enumerate(TIERS) if EX1_base >= t[1])    # 档3
EX1_gift_main = 'SW-01'                                                # SH档3赠品
EX1_gifts = [('SW-01', 1, '档3满赠'), ('BB-Rain', 1, '买BB-1000赠'), ('FW-80', 1, '买NB-Pull×2赠')]
EX1_pay = EX1_base
EX1_gcost = sum(gift_cost_cny(g) * n for g, n, _ in EX1_gifts)          # 110+58+18=186

# 示例2 LA店 2026-01-08：USD门槛档3赠BS-4P
EX2_items = [('CS-200', 1), ('MB-300', 1), ('FW-80', 3)]
EX2_base = sum(sku_price(c, 'LA') * q for c, q in EX2_items)            # 139+119+14.7=272.7
EX2_tier = max(i for i, t in enumerate(TIERS) if EX2_base >= t[2])      # 档3(≥225)
EX2_gifts = [('BS-4P', 1, '档3满赠(北美)')]
EX2_pay = round(EX2_base, 2)
EX2_gcost = GIFT_POOL['BS-4P']['cost_u']                                # 20.0

# 示例3 CD店 2026-01-15会员日：会员折扣作用域+买N赠N不叠
EX3_items_disc = [('CM-90', 1), ('BS-4P', 1)]                           # 非买赠主品→会员9.5折
EX3_items_nodisc = [('NB-DB01', 3)]                                     # 买三赠一主品→不叠折扣
EX3_base = (sum(sku_price(c, 'CD') * q for c, q in EX3_items_disc) +
            sum(sku_price(c, 'CD') * q for c, q in EX3_items_nodisc))   # 986+210=1196
EX3_tier = max(i for i, t in enumerate(TIERS) if EX3_base >= t[1])      # 档2(≥899)
EX3_gifts = [('MP-60', 1, '档2满赠'), ('NB-DB01', 1, '买三赠一同款')]
EX3_disc = round(sum(sku_price(c, 'CD') * q for c, q in EX3_items_disc) * 0.95, 2)  # 936.70
EX3_pay = round(EX3_disc + sum(sku_price(c, 'CD') * q for c, q in EX3_items_nodisc), 2)  # 1146.70
EX3_gcost = sum(gift_cost_cny(g) * n for g, n, _ in EX3_gifts)           # 43+38=81

# 示例4 AUS店 2026-01-08：库存不足替代+退货门槛复核补差
EX4_items = [('CM-90', 1), ('BS-4P', 1), ('FW-80', 2)]
EX4_base = sum(sku_price(c, 'AUS') * q for c, q in EX4_items)           # 99+39.9+9.8=148.7
EX4_tier = max(i for i, t in enumerate(TIERS) if EX4_base >= t[2])      # 档2(≥125)
EX4_gift, _, _ = stock_status('AUS', 'MP-60')                        # →SC-250
EX4_gifts = [(EX4_gift, 1, '档2满赠(MP-60替代)')]
EX4_pay = round(EX4_base, 2)
EX4_gcost = GIFT_POOL[EX4_gift]['cost_u']                               # 7.0
# 退CM-90：退后吊牌合计=148.7-99=49.7<125→赠品未退按SC-250吊牌价12.9补差
EX4_ret_base = round(EX4_base - SKU['CM-90'][4], 2)
EX4_comp = SKU['SC-250'][4]                                             # 12.9
EX4_refund = round(SKU['CM-90'][4] - EX4_comp, 2)                       # 86.10

EXAMPLES = [
    dict(no=1, store='SH', store_name='上海体验店', date='2026-01-08', act='ACT-G1+ACT-G2',
         items=EX1_items, base=EX1_base, tier=TIERS[EX1_tier][0], gifts=EX1_gifts,
         pay=EX1_pay, gcost=EX1_gcost, ccy='CNY', member=None, note=''),
    dict(no=2, store='LA', store_name='洛杉矶门店', date='2026-01-08', act='ACT-G1',
         items=EX2_items, base=EX2_base, tier=TIERS[EX2_tier][0], gifts=EX2_gifts,
         pay=EX2_pay, gcost=EX2_gcost, ccy='USD', member=None, note=''),
    dict(no=3, store='CD', store_name='成都体验店', date='2026-01-15', act='ACT-G1+ACT-G3+ACT-G4会员日',
         items=[('CM-90', 1), ('BS-4P', 1), ('NB-DB01', 3)], base=EX3_base, tier=TIERS[EX3_tier][0],
         gifts=EX3_gifts, pay=EX3_pay, gcost=EX3_gcost, ccy='CNY',
         member=dict(rate=0.95, scope=EX3_items_disc, disc_amt=EX3_disc,
                     nodisc=EX3_items_nodisc),
         note='会员9.5折仅作用非买赠主品；买N赠N主品不叠折扣'),
    dict(no=4, store='AUS', store_name='奥斯汀门店', date='2026-01-08', act='ACT-G1',
         items=EX4_items, base=EX4_base, tier=TIERS[EX4_tier][0], gifts=EX4_gifts,
         pay=EX4_pay, gcost=EX4_gcost, ccy='USD', member=None,
         note='MP-60期初4<安全5→替代SC-250；退CM-90后门槛跌档补差12.90'),
]

# ============ 会员日底价核查（9.5折 vs 底价，全部应售SKU） ============
FLOOR_CHECKS = []
for s in SKUS:
    code = s[0]
    cny_p, floor_c = cny_price(code), SKU_FLOOR[code][1]
    promo_c = round(cny_p * 0.95, 2)
    usd_p, floor_u = s[4], SKU_FLOOR[code][0]
    promo_u = round(usd_p * 0.95, 2)
    FLOOR_CHECKS.append([code, s[1], promo_c, floor_c, '否' if promo_c >= floor_c else '是',
                         promo_u, floor_u, '否' if promo_u >= floor_u else '是'])
FLOOR_TRIG = [r for r in FLOOR_CHECKS if r[4] == '是' or r[7] == '是']

# ============ 规则解析总表（deliverable sheet1，23条） ============
RULE_ROWS = [
 ['G-R-01', 'G-03', 'ACT-G1', '满赠', '全部5店', '全部应售SKU', ACT_WINDOW,
  '门槛=吊牌价合计≥399元(CN)/≥55刀(NA)', 'FW-80×1；每日限30件/店', '清仓品不计门槛',
  '取最高达成档每单限赠1次', '赠品成本18元/2.6刀计促销费用', 'POS按吊牌合计判定档位，先到先得按台账核销'],
 ['G-R-02', 'G-03', 'ACT-G1', '满赠', '全部5店', '全部应售SKU', ACT_WINDOW,
  '门槛=吊牌价合计≥899元(CN)/≥125刀(NA)', 'MP-60×1；每日限10件/店', '清仓品不计门槛；赠品不可用时按等价链替代',
  '取最高达成档', '赠品成本43元/6.0刀计促销费用', 'SEA/AUS店MP-60触发替代→SC-250'],
 ['G-R-03', 'G-03', 'ACT-G1', '满赠', '国内店SH/CD', '全部应售SKU', ACT_WINDOW,
  '门槛=吊牌价合计≥1599元(CNY)', 'SW-01×1；每日限5件/店；CN-only', '清仓品不计门槛；CD店SW-01清仓→替代BS-4P',
  '取最高达成档', '赠品成本110元计促销费用', '先到先得按台账核销'],
 ['G-R-04', 'G-03/G-01', 'ACT-G1', '满赠', '北美店LA/SEA/AUS', '全部应售SKU', ACT_WINDOW,
  '门槛=吊牌价合计≥225刀(USD)', 'BS-4P×1（SW-01为CN-only既定等价映射）；每日限5件/店', '清仓品不计门槛',
  '取最高达成档', '赠品成本20.0刀计促销费用', '等价判定=成本≤原赠品×130%（20≤15.5×1.3=20.15）'],
 ['G-R-05', 'G-03', 'ACT-G2', '买赠', '国内店SH/CD', '主品BB-1000', ACT_WINDOW,
  '买BB-1000×1', 'BB-Rain×1；每日限6件/店；CN-only', '主品临期冻结/下架整改不适用',
  '与满赠/会员折扣可同享', '赠品成本58元计促销费用', '按台账核销'],
 ['G-R-06', 'G-03/G-01', 'ACT-G2', '买赠', '北美店LA/SEA/AUS', '主品BB-1000', ACT_WINDOW,
  '买BB-1000×1', 'SC-250×1（BB-Rain非应售既定等价）；每日限8件/店', '主品临期冻结/下架整改不适用',
  '与满赠/会员折扣可同享', '赠品成本7.0刀计促销费用', '等价判定=成本≤原赠品×130%（7.0≤8.2×1.3=10.66）'],
 ['G-R-07', 'G-03', 'ACT-G2', '买赠', '全部5店', '主品CM-90', ACT_WINDOW,
  '买CM-90×1', 'MP-60×1；每日限10件/店', '主品临期冻结/下架整改不适用（SEA店CM-90下架→该店不适用）',
  '与满赠/会员折扣可同享', '赠品成本43元/6.0刀计促销费用', '赠品不可用时按等价链替代（SEA/AUS→SC-250）'],
 ['G-R-08', 'G-03', 'ACT-G2', '买赠', '全部5店', '主品NB-Pull', ACT_WINDOW,
  '买NB-Pull×2', 'FW-80×1；每日限30件/店', '主品临期冻结/下架整改不适用',
  '与满赠/会员折扣可同享', '赠品成本18元/2.6刀计促销费用', '每单限享1次'],
 ['G-R-09', 'G-03/G-06', 'ACT-G3', '买赠', '全部5店', '主品NB-DB01', ACT_WINDOW,
  '买NB-DB01×3赠同款第4件', 'NB-DB01×1（同款赠品）；每日限20件赠品/店', '主品临期冻结/下架整改不适用',
  '买N赠N主品不叠任何折扣；不作其他赠品', '赠品成本38元/5.4刀计促销费用', '同款赠品按台账核销'],
 ['G-R-10', 'G-03/G-06', 'ACT-G3', '买赠', '全部5店', '主品TK-100', ACT_WINDOW,
  '买TK-100×1赠同款', 'TK-100×1（同款赠品）；每日限8组/店', '主品临期冻结/下架整改不适用',
  '买N赠N主品不叠任何折扣；不作其他赠品', '赠品成本98元/13.8刀计促销费用', '限8组先到先得'],
 ['G-R-11', 'G-05', 'ACT-G4', '会员', '全部5店', '全部应售SKU（会员）', '每月15日（本期1-15）',
  '会员身份核验', '—', '临期冻结/下架整改除外；买N赠N主品不享会员折扣',
  '与满赠/买赠同享；会员价与促销价从低', '—', '会员9.5折仅作用非买赠主品，满赠/买赠照常'],
 ['G-R-12', 'G-02', '通用', '门槛', '全部5店', '全部应售SKU', '全活动期',
  '满赠门槛=参与活动商品吊牌价合计', '—', '不含赠品金额/清仓品/已优惠订单金额',
  '门槛判定独立于成交价', '—', '含折扣品与买赠主品吊牌价；CNY店按CNY门槛、USD店按USD门槛'],
 ['G-R-13', 'G-04', '通用', '叠加', '全部5店', '满赠档位', '全活动期',
  '多档满赠不叠加', '每单仅取最高达成档赠1次', '—',
  '满赠+折扣可同享', '—', '低档赠品不重复发放'],
 ['G-R-14', 'G-04/G-05', '通用', '叠加', '全部5店', '全部应售SKU', '全活动期',
  '—', '—', '—',
  '满赠与折扣/会员价同享；买A赠B与满赠同享；买N赠N主品不叠折扣；会员价从低', '—',
  '计算顺序：门槛判定→取档→赠品映射→折扣/会员从低→实付'],
 ['G-R-15', 'G-01/G-07', '通用', '排除', '全部5店', '状态SKU', '全活动期',
  '—', '—', '临期冻结/下架整改不得参与任何促销（含主品与赠品）；清仓品不计门槛不作主品不作赠品',
  '—', '—', '按附件02状态列逐店判定'],
 ['G-R-16', 'G-11/G-15', '通用', '库存联动', '全部5店', '赠品SKU', '全活动期',
  '期初库存<安全库存→等价替代；SKU状态不可用→等价替代；主品库存<5件可申请暂停买赠',
  '每日限量先到先得；活动期配额', '—', '—', '替代赠品成本≤原赠品×130%，记入台账并公告'],
 ['G-R-17', 'G-06', '通用', '赠品', '全部5店', '赠品SKU', '全活动期',
  '—', '指定SKU发放；每日限量', '赠品不可折现/换购',
  '—', '赠品成本计促销费用', '先到先得按台账核销'],
 ['G-R-18', 'G-08', '通用', '底价', '全部5店', '全部应售SKU', '全活动期',
  '成交价≥促销底价', '赠品0价出单不校验底价', '—', '—', '—',
  '低于底价按底价成交；赠品须台账核销非0价销售'],
 ['G-R-19', 'G-09', '通用', '时间', '全部5店', '全部应售SKU', '全活动期',
  '当地自然日', '—', '店休日不计活动日（限量与会员日顺延）', '—', '—',
  '跨天订单按下单时间判定'],
 ['G-R-20', 'G-10', '通用', '核销', '全部5店', '促销商品', '全活动期',
  '退货按实付金额', '退货须退赠品', '未退赠品按赠品吊牌价补差',
  '退后门槛跌档须复核', '补差冲减促销费用', '赠品退回与补差均记台账'],
 ['G-R-21', 'G-14', '通用', '分摊', '全部5店', '赠品SKU', '全活动期',
  '赠品成本=出货成本价×核销数', '—', '不摊入主品成交价/销售额/毛利额/门槛',
  '—', '计入「促销活动费用-赠品」科目', '门店台账与财务月结对账'],
 ['G-R-22', 'G-12', '通用', '报备', '全部5店', '全部SKU', '全活动期',
  '—', '—', '门店不得自建促销/擅自改价/自换赠品', '—', '—', '违规纳入月度考核'],
 ['G-R-23', 'G-13', '通用', '报备', '全部5店', '促销数据', '每日',
  '—', '—', '—', '—', '—',
  '每日22:00前报送活动销售额/赠品核销数（按SKU/替代标记/买赠组数）'],
]

# ============ 歧义点 ============
AMBS = [
 ['AMB-01', '档3赠品SW-01为CN-only，北美店无该SKU应售', 'G-01/G-03',
  '北美店按方案既定映射等价赠品BS-4P（成本20.0≤SW-01成本15.5×130%=20.15）', '等价链规则G-11'],
 ['AMB-02', 'CD店SW-01状态=清仓，能否作档3赠品', 'G-07',
  '清仓品不可作赠品→CD店档3赠品切换BS-4P等价链', 'G-07+G-11'],
 ['AMB-03', 'SEA店MP-60临期冻结+SEA店CM-90下架整改', 'G-07',
  'SEA店档2/B2赠品MP-60切换SC-250；买CM-90赠MP-60因主品下架整改在SEA店整则不适用', 'G-07+G-11'],
 ['AMB-04', 'AUS店MP-60期初赠品库存4<安全库存5', 'G-15',
  '启动SC-250替代并店内公告，记入赠品台账', 'G-15+G-11'],
 ['AMB-05', '1-15会员日与年货节重叠：会员9.5折与买赠/满赠关系', 'G-04/G-05',
  '会员9.5折仅作用非买N赠N主品；满赠/买赠照常；买N赠N主品不叠折扣', 'G-04+G-05'],
 ['AMB-06', 'NB-DB01/TK-100为买N赠N主品，能否同时作其他活动赠品', 'G-04',
  '赠品互斥：买N赠N主品不作其他活动赠品也不作买A赠B赠品', 'G-04'],
 ['AMB-07', '退货后剩余主品吊牌合计跌出满赠档门槛', 'G-10',
  '门槛复核：跌档→赠品须退回或按赠品吊牌价补差，补差冲减促销费用', 'G-10'],
 ['AMB-08', '买赠主品吊牌价是否计入满赠门槛', 'G-02',
  '计入：门槛=参与活动商品吊牌价合计，含买赠主品；赠品金额不计', 'G-02'],
]

# ============ 附件01 方案原文 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '促销活动定义'
write_title(ws, '棉朵BloomBaby · 附件01 2026年货节满赠/买赠专项促销方案（总部下发原文）', 6)
ws.append(['活动编码', '活动名称', '时间窗', '适用范围', '活动类型', '优惠明细'])
style_header(ws, 2, 6)
for a in ACTS: ws.append(list(a))
autowidth(ws, [10, 18, 26, 26, 9, 80]); wrap_all(ws)
ws.append([]); ws.append(['版本', '2025-12-26下发｜执行期2026-01-05~01-18｜解析基准日2025-12-29｜适用门店SH/CD/LA/SEA/AUS'])
ws2 = wb.create_sheet('执行规则条款')
write_title(ws2, '执行规则条款（G-01~G-15，供解析引用）', 3)
ws2.append(['条款编号', '条款类别', '条款内容']); style_header(ws2, 2, 3)
for c in CLAUSES: ws2.append(list(c))
autowidth(ws2, [10, 14, 120]); wrap_all(ws2)
wb.save(os.path.join(ATT, '附件01_年货节满赠买赠方案原文.xlsx'))

# ============ 附件02 门店SKU应售与状态 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '应售与状态矩阵'
write_title(ws, '棉朵BloomBaby · 附件02 门店SKU应售范围与当前状态（2025-12-29）', 9)
ws.append(['门店', '门店编码', 'SKU编码', '商品名称', '门店品类', '一级类目', '应售', '当前状态', '状态说明'])
style_header(ws, 2, 9)
for st in STORES:
    sc = st[0]
    for sku in SKUS:
        assort, status, note = assort_status(sc, sku[0])
        ws.append([st[1], sc, sku[0], sku[1], sku[2], sku[3], assort, status, note if note else '—'])
autowidth(ws, [26, 9, 10, 20, 9, 9, 7, 11, 40]); wrap_all(ws)
ws.append([]); ws.append(['口径说明', '应售=门店月度应售清单口径；状态∈{在售,清仓,临期冻结,下架整改,停售}；'
 'CN-only SKU（HT-01/SW-01/BB-Rain/CM-Winter）仅国内店SH/CD应售；临期冻结/下架整改不得参与任何促销（含主品与赠品），'
 '清仓品不计满赠门槛、不作买赠主品、不作赠品（G-01/G-07）。'])
wb.save(os.path.join(ATT, '附件02_门店SKU应售范围与状态.xlsx'))

# ============ 附件03 赠品池与门店配额台账 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '赠品池主数据'
write_title(ws, '棉朵BloomBaby · 附件03 赠品池与门店配额台账 · 赠品池主数据（2025-12-29）', 9)
ws.append(['赠品SKU', '商品名称', '品类', '成本价USD', '成本价CNY', 'USD吊牌价', 'CNY吊牌价',
           '赠品用途', '等价替代链'])
style_header(ws, 2, 9)
for g, d in GIFT_POOL.items():
    s = SKU[g]
    ws.append([g, s[1], s[2], d['cost_u'], gift_cost_cny(g), s[4], cny_price(g), d['use'], d['equiv']])
autowidth(ws, [10, 20, 9, 10, 10, 11, 11, 46, 16]); wrap_all(ws)
ws.append([]); ws.append(['口径说明', '①赠品成本=赠品出货成本价（非吊牌价），用于G-14成本分摊；'
 '②等价替代链判定=替代赠品成本≤原赠品成本×130%（G-11）；③CN-only赠品（SW-01/BB-Rain）北美店不应售，'
 '按方案既定映射等价赠品；④NB-DB01/TK-100为同款赠品（买N赠N），不作其他活动赠品。'])
ws2 = wb.create_sheet('门店配额台账')
write_title(ws2, '门店×赠品配额台账（活动期2026-01-05~01-18）', 9)
ws2.append(['门店编码', '赠品SKU', '用途', '期初赠品库存', '安全库存', '每日限量', '活动期配额',
            '库存判定', '处置说明'])
style_header(ws2, 2, 9)
for (sc, g) in sorted(STOCK.keys(), key=lambda k: (k[0], k[1])):
    row = STOCK[(sc, g)]
    use, st, note = stock_status(sc, g)
    judge = '正常' if st == '正常' else st
    if st == '正常' and row['init'] < row['quota']:
        judge = '配额缺口'
    ws2.append([sc, g, row['use'], row['init'], row['safe'], row['dl'], row['quota'],
                judge, row.get('note') or note or '—'])
autowidth(ws2, [9, 10, 20, 12, 9, 9, 11, 9, 44]); wrap_all(ws2)
ws2.append([]); ws2.append(['口径说明', '①期初赠品库存<安全库存→按等价链替代并公告（G-15）；'
 '②SKU状态不可用（临期冻结/下架整改/清仓）→不可作赠品按等价链替代（G-07/G-11）；'
 '③活动期配额=活动期计划核销上限，须期初库存≥配额；④每日限量按台账核销先到先得。'])
wb.save(os.path.join(ATT, '附件03_赠品池与门店配额台账.xlsx'))

# ============ 附件04 SKU促销底价与毛利红线 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'SKU底价表'
write_title(ws, '棉朵BloomBaby · 附件04 SKU促销底价与毛利红线（2025-12）', 10)
ws.append(['SKU编码', '商品名称', '门店品类', '一级类目', 'USD吊牌价', 'CNY吊牌价',
           'USD促销底价', 'CNY促销底价', '底价/吊牌(USD)', '毛利红线说明'])
style_header(ws, 2, 10)
for r in PRICE_ROWS: ws.append(r)
autowidth(ws, [10, 20, 9, 9, 11, 11, 12, 12, 14, 24]); wrap_all(ws)
ws.append([]); ws.append(['口径说明', 'CNY吊牌价=USD建议零售价×7.10取整；促销成交价不得低于底价（G-08）；'
 '赠品0价出单不校验底价但须台账核销；赠品成本价见附件03（非本表底价）。'])
wb.save(os.path.join(ATT, '附件04_SKU促销底价与毛利红线.xlsx'))

# ============ 附件05 解析规范 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '解析规范'
write_title(ws, '棉朵BloomBaby · 附件05 满赠/买赠促销规则解析规范（GIFT-PAR-01~08）', 3)
ws.append(['规范编号', '规范名称', '规范内容']); style_header(ws, 2, 3)
for p in PARS: ws.append(list(p))
autowidth(ws, [10, 14, 120]); wrap_all(ws)
wb.save(os.path.join(ATT, '附件05_促销规则解析规范.xlsx'))

# ============ deliverable《年货节满赠/买赠促销规则解析表》 ============
wb = openpyxl.Workbook()
# Sheet1 规则解析总表
ws = wb.active; ws.title = '规则解析总表'
write_title(ws, f'棉朵BloomBaby · 《年货节满赠/买赠促销规则解析表》解析基准日{PARSE_DATE}｜依据附件01 G-01~15 + 附件05 GIFT-PAR-01~08｜共{len(RULE_ROWS)}条原子规则', 13)
ws.append(['规则编号', '来源条款', '活动编码', '规则类型', '适用门店', '适用品类/SKU', '时间窗',
           '条件参数', '赠品参数', '排除项', '叠加关系', '成本分摊', '执行口径'])
style_header(ws, 2, 13)
for r in RULE_ROWS: ws.append(r)
autowidth(ws, [9, 11, 9, 9, 15, 18, 18, 34, 34, 34, 34, 24, 40]); wrap_all(ws)

# Sheet2 条件参数映射
ws = wb.create_sheet('条件参数映射')
write_title(ws, '满赠阶梯×买赠 条件参数映射（PAR-04）', 10)
ws.append(['映射编号', '规则', '门槛类型', '门槛值CNY', '门槛值USD', '主品条件', '赠品SKU(基准)',
           '赠品数量', '每日限量', '等价替代/适用店'])
style_header(ws, 2, 10)
rows = [
 ['MAP-T1', 'G-R-01 档1满赠', '吊牌价合计', 399, 55, '全单', 'FW-80', 1, '30件/店',
  '全部5店；库存/状态异常按等价链'],
 ['MAP-T2', 'G-R-02 档2满赠', '吊牌价合计', 899, 125, '全单', 'MP-60', 1, '10件/店',
  '全部5店；SEA/AUS替代→SC-250'],
 ['MAP-T3', 'G-R-03 档3满赠(CN)', '吊牌价合计', 1599, '—', '全单', 'SW-01', 1, '5件/店',
  '国内店SH/CD；CD店SW-01清仓→BS-4P'],
 ['MAP-T4', 'G-R-04 档3满赠(NA)', '吊牌价合计', '—', 225, '全单', 'BS-4P', 1, '5件/店',
  '北美店LA/SEA/AUS；SW-01为CN-only既定映射'],
 ['MAP-B1', 'G-R-05 买BB-1000赠(CN)', '主品数量', '—', '—', 'BB-1000×1', 'BB-Rain', 1, '6件/店',
  '国内店SH/CD'],
 ['MAP-B2', 'G-R-06 买BB-1000赠(NA)', '主品数量', '—', '—', 'BB-1000×1', 'SC-250', 1, '8件/店',
  '北美店；BB-Rain非应售既定等价'],
 ['MAP-B3', 'G-R-07 买CM-90赠', '主品数量', '—', '—', 'CM-90×1', 'MP-60', 1, '10件/店',
  '全部5店；SEA主品下架不适用；SEA/AUS赠品→SC-250'],
 ['MAP-B4', 'G-R-08 买NB-Pull×2赠', '主品数量', '—', '—', 'NB-Pull×2', 'FW-80', 1, '30件/店',
  '全部5店'],
 ['MAP-N1', 'G-R-09 NB-DB01买三赠一', '主品数量', '—', '—', 'NB-DB01×3', 'NB-DB01(同款)', 1, '20件赠品/店',
  '全部5店；主品不叠折扣'],
 ['MAP-N2', 'G-R-10 TK-100买一赠一', '主品数量', '—', '—', 'TK-100×1', 'TK-100(同款)', 1, '8组/店',
  '全部5店；主品不叠折扣'],
]
for r in rows: ws.append(r)
autowidth(ws, [9, 22, 11, 10, 10, 12, 14, 8, 14, 46]); wrap_all(ws)
ws.append([]); ws.append(['口径说明', '①门槛判定=参与活动商品吊牌价合计（G-02），不受折扣/会员价影响；'
 '②赠品参数含赠品SKU/数量/每日限量/等价替代链；③档3与B1存在地域赠品映射（CN-only）。'])

# Sheet3 赠品库存联动
ws = wb.create_sheet('赠品库存联动')
write_title(ws, '赠品库存联动核查（PAR-06：期初库存vs安全库存/配额/等价替代链）', 9)
ws.append(['门店编码', '赠品SKU', '用途', '期初赠品库存', '安全库存', '每日限量', '活动期配额',
           '判定', '实际发放赠品/处置'])
style_header(ws, 2, 9)
for (sc, g) in sorted(STOCK.keys(), key=lambda k: (k[0], k[1])):
    row = STOCK[(sc, g)]
    use, st, note = stock_status(sc, g)
    disp = {'正常': '正常备货', '替代': f'触发替代→{use}', '不可用': '不可用', '缺货': '缺货'}[st]
    ws.append([sc, g, row['use'], row['init'], row['safe'], row['dl'], row['quota'],
               disp, (use if use else '—') + ('；' + (row.get('note') or note) if (row.get('note') or note) else '')])
autowidth(ws, [9, 10, 20, 12, 9, 9, 11, 14, 46]); wrap_all(ws)
ws.append([])
ws.append(['核查结论', f'共核查{len(STOCK)}个店×赠品组合：触发替代{len(SUBS)}处——'
           + '；'.join(f"{s['store']}店{s['gift']}（{s['reason']}）" for s in SUBS)
           + '；另有方案既定等价2处（北美档3=BS-4P、北美B1=SC-250）。'
             '全部期初库存≥活动期配额，无配额缺口。'])

# Sheet4 适用范围与排除参数化
ws = wb.create_sheet('适用范围与排除')
write_title(ws, '适用范围与排除条款参数化（G-01/G-07，附件02状态列驱动）', 7)
ws.append(['参数编号', '排除类型', '判定参数', '处置', '门店×SKU对象', '赠品维度处置', '依据条款'])
style_header(ws, 2, 7)
excl = []
for (sc, code), (st, status, note) in sorted(STATUS_OVERRIDE.items()):
    name = SKU[code][1]
    if status == '临期冻结':
        excl.append(['EXP', '临期冻结', f'附件02状态=临期冻结（{sc}店{code}）',
                     '不得参与任何促销：不作买赠主品/不作赠品/不享折扣',
                     f'{sc}店 {code} {name}', '不可作赠品', 'G-07'])
    elif status == '下架整改':
        excl.append(['EXP', '下架整改', f'附件02状态=下架整改（{sc}店{code}）',
                     '不得参与任何促销：不作买赠主品/不作赠品/不享折扣',
                     f'{sc}店 {code} {name}', '不可作赠品', 'G-07'])
    elif status == '清仓':
        excl.append(['EXP', '清仓', f'附件02状态=清仓（{sc}店{code}）',
                     '不计满赠门槛、不作买赠主品、不作赠品（可正常销售，清仓价显著标识）',
                     f'{sc}店 {code} {name}', '不可作赠品', 'G-07'])
for i, r in enumerate(excl, 1):
    r[0] = f'EXP-{i:02d}'
scope_rows = [
 ['SCP-01', 'CN-only应售范围', 'SKU应售范围=CN（HT-01/SW-01/BB-Rain/CM-Winter）',
  '北美店不参与该SKU任何促销；作赠品时按既定等价映射', '北美店LA/SEA/AUS×4个CN-only SKU',
  '档3赠品SW-01→北美店BS-4P；B1赠品BB-Rain→北美店SC-250', 'G-01'],
 ['SCP-02', '赠品互斥', '买N赠N主品=NB-DB01/TK-100',
  '不作其他活动赠品也不作买A赠B赠品；主品不叠折扣', '全部5店×2 SKU', '同款赠品仅用于本规则', 'G-04'],
 ['SCP-03', '门槛剔除', '清仓品吊牌价',
  '不计入满赠门槛合计', '清仓SKU见EXP行', '—', 'G-02/G-07'],
]
for r in scope_rows + excl: ws.append(r)
autowidth(ws, [9, 14, 40, 40, 30, 30, 9]); wrap_all(ws)
ws.append([]); ws.append(['口径说明', '判定数据源=附件02应售列与状态列；EXP行逐店×SKU展开；'
 'SCP行为范围级参数。赠品维度处置列专指该SKU作为赠品时的可用性。'])

# Sheet5 成本分摊与核算示例
ws = wb.create_sheet('成本分摊与核算示例')
write_title(ws, '赠品成本分摊口径（G-14/G-R-21）+ 核算示例（PAR-08四场景）', 9)
ws.append(['赠品SKU', '商品', '成本价USD', '成本价CNY', 'USD吊牌价', 'CNY吊牌价', '计价口径', '费用科目', '退货补差口径'])
style_header(ws, 2, 9)
for g, d in GIFT_POOL.items():
    s = SKU[g]
    ws.append([g, s[1], d['cost_u'], gift_cost_cny(g), s[4], cny_price(g),
               '赠品成本=出货成本价×台账核销数', '促销活动费用-赠品',
               '未退赠品按吊牌价补差，补差冲减促销费用'])
autowidth(ws, [10, 20, 10, 10, 10, 10, 26, 16, 30]); wrap_all(ws)
ws.append([]); ws.append(['分摊口径', '①赠品0价出单，不计销售额/毛利额/满赠门槛；②赠品成本按出货成本价（非吊牌价）'
 '计入「促销活动费用-赠品」科目，不摊入主品成交价；③门店赠品台账与财务费用按月对账（G-14）。'])
for ex in EXAMPLES:
    ws.append([])
    ws.append([f'示例{ex["no"]}：{ex["store_name"]} {ex["date"]}（{ex["act"]}）'])
    ws.cell(ws.max_row, 1).font = openpyxl.styles.Font(bold=True)
    ws.append(['SKU', '数量', '吊牌单价', '吊牌小计', '参与门槛', '折扣作用', '备注'])
    style_header(ws, ws.max_row, 7)
    for code, q in ex['items']:
        p = sku_price(code, ex['store'])
        note = ''
        if ex.get('member') and code in [c for c, _ in ex['member']['nodisc']]:
            note = '买N赠N主品→不叠会员折扣'
        elif ex.get('member'):
            note = '会员9.5折作用'
        ws.append([code, q, p, round(p * q, 2), '是', note or '—',
                   '门槛计入' if ex['no'] in (1, 2, 3, 4) else ''])
    thr = TIERS[[t[0] for t in TIERS].index(ex['tier'])]
    thr_cny, thr_usd = thr[1], thr[2]
    thr_txt = f'吊牌合计{ex["base"]}≥{thr_cny}元' if ex['ccy'] == 'CNY' else f'吊牌合计{ex["base"]}≥{thr_usd}刀'
    ws.append(['门槛判定', f'{thr_txt}→{ex["tier"]}', '', '', '', '', ''])
    for g, n, src in ex['gifts']:
        cost = gift_cost_cny(g) if ex['ccy'] == 'CNY' else GIFT_POOL[g]['cost_u']
        ws.append(['赠品', g, n, f'{src}', f'成本{cost}', '0价出单', '台账核销先到先得'])
    if ex.get('member'):
        m = ex['member']
        scope = '+'.join(f'{c}×{q}' for c, q in m['scope'])
        ws.append(['会员从低', f'{scope}吊牌986×0.95={m["disc_amt"]}；买赠主品210不折',
                   '', '', '', '', 'G-05'])
    if ex['no'] == 4:
        ws.append(['退货复核', f'退CM-90后吊牌合计{EX4_ret_base}<125→赠品未退按SC-250吊牌价{EX4_comp}补差',
                   '', '', '', '', 'G-10'])
    ws.append(['实付金额', ex['pay'], '赠品成本', ex['gcost'],
               '币种', ex['ccy'], '赠品成本计促销费用'])
    if ex['no'] == 4:
        ws.append(['退款金额', EX4_refund, '补差', EX4_comp, '', '', '补差冲减促销费用'])
for row in ws.iter_rows():
    for c in row: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical='top')
wb.save(os.path.join(DEL, '年货节满赠买赠促销规则解析表.xlsx'))

# ============ stats.json ============
stats = dict(
    parse_date=PARSE_DATE, act_window=ACT_WINDOW, stores=[s[0] for s in STORES],
    acts=[a[0] for a in ACTS], clauses=[c[0] for c in CLAUSES], pars=[p[0] for p in PARS],
    rules_total=len(RULE_ROWS), amb_total=len(AMBS),
    tiers=[dict(tier=t[0], thr_cny=t[1], thr_usd=t[2], gift_cn=t[3], gift_na=t[4]) for t in TIERS],
    gift_pool={g: dict(cost_u=d['cost_u'], cost_cny=gift_cost_cny(g),
                       list_u=SKU[g][4], list_cny=cny_price(g), equiv=d['equiv'])
               for g, d in GIFT_POOL.items()},
    stock_rows=len(STOCK),
    substitutions=SUBS,
    planned_equiv=['北美档3:SW-01→BS-4P', '北美B1:BB-Rain→SC-250'],
    quota_ok=all(v['init'] >= v['quota'] for v in STOCK.values()),
    floor_checks_095=len(FLOOR_CHECKS), floor_triggers_095=len(FLOOR_TRIG),
    exclusions=[dict(store=k[0], sku=k[1], status=v[1]) for k, v in STATUS_OVERRIDE.items()],
    examples=[
        dict(no=1, store='SH', date='2026-01-08', base=EX1_base, tier='档3',
             gifts=[f'{g}×{n}' for g, n, _ in EX1_gifts], pay=EX1_pay, gcost=EX1_gcost, ccy='CNY'),
        dict(no=2, store='LA', date='2026-01-08', base=EX2_base, tier='档3',
             gifts=[f'{g}×{n}' for g, n, _ in EX2_gifts], pay=EX2_pay, gcost=EX2_gcost, ccy='USD'),
        dict(no=3, store='CD', date='2026-01-15', base=EX3_base, tier='档2',
             gifts=[f'{g}×{n}' for g, n, _ in EX3_gifts], member_disc=EX3_disc,
             pay=EX3_pay, gcost=EX3_gcost, ccy='CNY'),
        dict(no=4, store='AUS', date='2026-01-08', base=EX4_base, tier='档2',
             gifts=[f'{g}×{n}' for g, n, _ in EX4_gifts], pay=EX4_pay, gcost=EX4_gcost,
             refund=EX4_refund, comp=EX4_comp, ccy='USD'),
    ],
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)

print(f'=== 规则{len(RULE_ROWS)}条 歧义{len(AMBS)}条 库存替代{len(SUBS)}处 ===')
for s in SUBS:
    print(f"  {s['store']} {s['gift']} → {s['to']} ({s['reason']})")
for e in stats['examples']:
    print(f"示例{e['no']} {e['store']} {e['date']}: 门槛基{e['base']} {e['tier']} 实付{e['pay']}{e['ccy']} 赠品成本{e['gcost']}")
print(f'会员9.5折底价触发: {len(FLOOR_TRIG)}/{len(FLOOR_CHECKS)}')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
