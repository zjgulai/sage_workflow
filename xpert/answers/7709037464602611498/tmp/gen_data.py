#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037464602611498 解析门店促销规则（P1 meta_hit=true）：会员日积分多倍规则解析
# 场景：棉朵BloomBaby「棉朵之家」年终会员日积分多倍促销 2025-12-15，
# 4级会员倍率/日封顶 × 6类券交互 × 24 SKU特殊品类排除 × 6店范围。
# 交付：参数化规则表 + 券叠加禁忌/品类排除矩阵 + 典型订单积分算例 EX-A~E + 异常案例 EX-01~10。
# 自包含：会员/券/SKU/门店/工单全部内联；样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys
from decimal import Decimal, ROUND_HALF_UP, ROUND_FLOOR
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

TID = '7709037464602611498'
CAMP = ('年终会员日积分多倍促销', '2025-12-15', '2025-12-15')
PARSE_DATE = '2025-12-12'
D0 = Decimal('0')
CENT = Decimal('0.01')

def D(x):
    return Decimal(str(x))

def money(x):
    return f'{D(x):.2f}'

def pt_floor(amount, mult):
    return int((D(amount) * D(mult)).to_integral_value(rounding=ROUND_FLOOR))

# ============ 门店（附件03） ============
STORES = [
 ('SH01', '上海静安旗舰店', '旗舰店', '09:30-21:30', '参与', '参与', ''),
 ('SH02', '上海浦东店', '标准店', '09:30-21:30', '参与', '参与', ''),
 ('BJ01', '北京朝阳旗舰店', '旗舰店', '09:30-21:30', '参与', '参与', ''),
 ('GZ01', '广州天河店', '标准店', '09:30-21:30', '参与', '参与', ''),
 ('SZ01', '深圳南山店', '标准店', '09:30-21:30', '参与', '参与', ''),
 ('CD01', '成都高新店', '试营业店', '10:00-20:00', '不参与', '不参与', '试营业未接入会员积分中台'),
]
PART_STORES = {s[0] for s in STORES if s[4] == '参与'}
assert len(PART_STORES) == 5

# ============ 会员等级参数（附件02） ============
# mult=会员日总倍率（含基础1倍）；cap=同一会员同一会员日积分入账上限
TIERS = [
 dict(tier='T1', name='棉苗会员', threshold='注册即享', mult=2, cap=1000),
 dict(tier='T2', name='棉芽会员', threshold='近365天消费≥2000元', mult=3, cap=1500),
 dict(tier='T3', name='棉花会员', threshold='近365天消费≥8000元', mult=4, cap=2000),
 dict(tier='T4', name='棉朵黑金', threshold='近365天消费≥20000元', mult=5, cap=3000),
]
TIER = {t['tier']: t for t in TIERS}

MEMBERS = [
 ('MB-T3-A', '棉花会员', 'T3', '2025-12-15 00:00时等级=T3'),
 ('MB-T4-B', '棉朵黑金', 'T4', '2025-12-15 00:00时等级=T4'),
 ('MB-T2-C', '棉芽会员', 'T2', '2025-12-15 00:00时等级=T2'),
 ('MB-T1-D', '棉苗会员', 'T1', '2025-12-15 00:00时等级=T1'),
 ('MB-T3-E', '棉花会员', 'T3', '2025-12-15 00:00时等级=T3'),
 ('MB-UP-F', '棉苗会员', 'T1', '12-15 21:40升级T3；支付时点仍为T1'),
]
MEMBER_TIER = {m[0]: m[2] for m in MEMBERS}

# ============ SKU 商品池（附件03）：24 SKU ============
# mode: multi=标准多倍；base1=限1倍；none=不计积分。status=清仓时强制 none。
SKUS = [
 ('DL-NB62', '新生儿纸尿裤NB62片', '尿裤', 89, 'multi', '在售'),
 ('DL-M52', '纸尿裤M52片', '尿裤', 99, 'multi', '在售'),
 ('DL-XL44', '拉拉裤XL44片', '尿裤', 109, 'multi', '在售'),
 ('DL-XXL40', '拉拉裤XXL40片', '尿裤', 115, 'multi', '在售'),
 ('MK-1D800', '婴儿配方奶粉1段800g', '奶粉', 268, 'base1', '在售'),
 ('MK-2D800', '较大婴儿奶粉2段800g', '奶粉', 258, 'base1', '在售'),
 ('MK-3D800', '幼儿奶粉3段800g', '奶粉', 248, 'base1', '在售'),
 ('MK-4D600', '儿童奶粉4段600g', '奶粉', 198, 'base1', '在售'),
 ('CT-ONESIE', '婴儿连体衣', '棉品家纺', 139, 'multi', '在售'),
 ('CT-SLEEPBAG', '恒温分腿睡袋', '棉品家纺', 229, 'multi', '在售'),
 ('CT-BLANKET', '婴儿纱布盖毯', '棉品家纺', 169, 'multi', '在售'),
 ('CT-BEDSET', '婴儿床品四件套', '棉品家纺', 329, 'multi', '在售'),
 ('WC-SHAMPOO', '婴儿洗发沐浴二合一500ml', '洗护', 69, 'multi', '在售'),
 ('WC-LOTION', '婴儿润肤乳200ml', '洗护', 79, 'multi', '在售'),
 ('WC-CREAM', '婴儿护臀霜50g', '洗护', 59, 'multi', '在售'),
 ('WC-WIPE3', '婴儿手口湿巾80抽×3包', '洗护', 49, 'multi', '在售'),
 ('TY-RATTLE', '安抚摇铃套装', '玩具', 89, 'multi', '在售'),
 ('TY-BLOCK', '软胶积木桶', '玩具', 129, 'multi', '在售'),
 ('TR-CUP', '学饮杯240ml', '喂养', 75, 'multi', '在售'),
 ('TR-BIB', '硅胶围兜2条装', '喂养', 45, 'multi', '在售'),
 ('MM-REPAIR', '孕产修护霜100g', '孕产', 119, 'multi', '在售'),
 ('GC-100', '棉朵礼品卡100元', '礼卡储值', 100, 'none', '在售'),
 ('GC-200', '棉朵礼品卡200元', '礼卡储值', 200, 'none', '在售'),
 ('CT-HAT', '婴儿针织帽', '棉品家纺', 39, 'multi', '清仓'),
]
SKU = {s[0]: dict(name=s[1], cat=s[2], price=D(s[3]), mode=s[4], st=s[5]) for s in SKUS}
assert len(SKU) == 24

def sku_mode(sku):
    s = SKU[sku]
    if s['st'] == '清仓' or s['mode'] == 'none':
        return 'none'
    return s['mode']

MODE_TXT = {'multi': '标准多倍', 'base1': '限1倍', 'none': '不计积分'}

# ============ 券交互定义（附件01/02） ============
# effect: share=同享（券后基数参与多倍）；forbid=禁忌（整单仅1倍）；neutral=不影响商品积分
# scope: diaper/milk/standard/all_goods/freight
COUPONS = [
 dict(cid='V-01', name='尿裤品类满199减30券', cls='品类满减券', effect='share', scope='diaper',
      threshold=D('199'), fixed=D('30'), rate=None, cap=None,
      point_rule='同享：券后实付参与积分多倍', src='M-07/M-09'),
 dict(cid='V-02', name='全场满300减40券', cls='全场满减券', effect='share', scope='standard',
      threshold=D('300'), fixed=D('40'), rate=None, cap=None,
      point_rule='同享：券后实付参与积分多倍', src='M-07/M-09'),
 dict(cid='V-03', name='会员日全场9折券', cls='折扣券', effect='forbid', scope='standard',
      threshold=D('0'), fixed=None, rate=D('0.90'), cap=D('80'),
      point_rule='禁忌：整单仅按1倍入账，不享多倍', src='M-07/M-08'),
 dict(cid='V-04', name='积分抵现券1000分抵20元', cls='积分抵现券', effect='forbid', scope='all_goods',
      threshold=D('0'), fixed=D('20'), rate=None, cap=None,
      point_rule='禁忌：整单仅按1倍入账，不享多倍', src='M-07/M-08'),
 dict(cid='V-05', name='奶粉品类满500减60券', cls='品类满减券', effect='share', scope='milk',
      threshold=D('500'), fixed=D('60'), rate=None, cap=None,
      point_rule='同享：券后实付仍按奶粉限1倍入账', src='M-06/M-09'),
 dict(cid='V-06', name='运费券减8元', cls='运费券', effect='neutral', scope='freight',
      threshold=D('0'), fixed=D('8'), rate=None, cap=None,
      point_rule='无影响：运费本就不计积分', src='M-05/M-09'),
]
CP = {c['cid']: c for c in COUPONS}
EFFECT_TXT = {'share': '同享-券后基数', 'forbid': '禁忌-整单仅1倍', 'neutral': '无影响'}

# ============ 执行条款 M-01~16（附件01） ============
CLAUSES = [
 ('M-01', '活动与时间窗', '年终会员日积分多倍促销仅在2025-12-15 00:00:00~23:59:59生效；以支付成功时间判定，门店当地时区；提前下单未支付或跨日支付均不补录。'),
 ('M-02', '适用门店与渠道', 'SH01/SH02/BJ01/GZ01/SZ01五店及由其履约的同城即时零售订单参与；CD01试营业店与第三方平台订单不参与。'),
 ('M-03', '会员等级倍率', '会员日总倍率（含基础1倍）：T1棉苗2倍、T2棉芽3倍、T3棉花4倍、T4棉朵黑金5倍；以支付成功时刻会员等级为准。'),
 ('M-04', '日积分封顶', '同一会员同一会员日积分入账上限：T1=1000分、T2=1500分、T3=2000分、T4=3000分；上限含奶粉限1倍与禁忌券1倍入账；按支付成功时间顺序累计，超出部分不入账不结转。'),
 ('M-05', '积分基数', '积分基数=商品行券后实付金额；运费、定金、储值/礼卡、赠品金额不计；基础积分率=每1元1积分。'),
 ('M-06', '特殊品类排除', '奶粉品类不参与多倍，仅按1倍入账；清仓品、礼卡储值、运费不计积分；SKU状态为清仓时优先按清仓剔除。'),
 ('M-07', '券叠加总纲', '积分规则不解析券自身叠加，只识别券交互标签；同享券按券后基数入账；禁忌券一出现即整单仅1倍；禁忌优先级高于同享。'),
 ('M-08', '禁忌券清单', '本档期禁忌券=V-03会员日折扣券、V-04积分抵现券；总部后续新增免单/员工券时也须先登记禁忌标签。使用任一禁忌券，本单标准品类也只按1倍入账。'),
 ('M-09', '同享券清单', '品类满减券、全场满减券、品牌券可与积分多倍同享；运费券不影响商品积分；券面优惠仍按券规则执行。'),
 ('M-10', '券分摊口径', '订单券优惠仅在券适用商品行内按行券前金额占比分摊，保留2位小数，尾差计入券前金额最大行；不适用行不承担券分摊。'),
 ('M-11', '积分取整口径', '积分按商品行计算：行积分=向下取整（行券后实付金额×有效倍率）；不按订单总额合并取整。'),
 ('M-12', '封顶处理顺序', '计算顺序=支付/门店校验→等级判定→行剔除→券交互判定→券分摊→行积分取整→会员日累计封顶。'),
 ('M-13', '退款扣回', '部分退款按原行入账积分随数量比例扣回；全单退款扣回该单全部已入账积分；积分不足时先冻结后续入账并进入人工复核。'),
 ('M-14', '会员资格与等级时点', '注册会员即可参与T1；升级/降级均以支付成功时刻等级为准，支付后升级不追溯，退货导致等级变化不追加扣罚。'),
 ('M-15', '异常人工复核', 'POS积分缺失、重复入账、禁忌券误判须生成工单；人工补录须引用订单号、支付时间、券号与行级计算链。'),
 ('M-16', '数据报送与对账', '参与门店每日22:00前报送积分明细（订单号/会员/行金额/券分摊/倍率/入账分/封顶截断分）；中台T+1对账。'),
]

# ============ PAR-01~08 解析规范（附件04） ============
PARS = [
 ('PAR-01', '原子规则字段', '积分规则字段=参数编号/对象/倍率/日封顶/基数口径/券交互/适用门店/时间窗/取整/退款/来源条款；通用条款逐条独立。'),
 ('PAR-02', '粒度要求', '会员等级倍率、日封顶、券交互标签、特殊品类排除均拆为独立参数；不得把倍率与封顶合并表述。'),
 ('PAR-03', '参数一致性', '等级倍率/封顶/券交互标签须与附件02台账逐字段一致；不一致以附件01方案原文为准并标注。'),
 ('PAR-04', '基数与排除', '积分基数=商品行券后实付；奶粉限1倍；清仓/礼卡/运费剔除；剔除优先于倍率与券分摊。'),
 ('PAR-05', '券交互判定', '同享券=券后基数参与多倍；禁忌券=整单仅1倍；禁忌优先于同享；运费券无影响；输出判定链须列券号与交互标签。'),
 ('PAR-06', '时间门店与封顶', '支付成功时间落2025-12-15本地自然日且门店在参与范围才可入账；同会员同日按支付顺序累计并套用等级日封顶。'),
 ('PAR-07', '分摊与取整', '券优惠在适用行内按券前金额占比分摊，2位小数，尾差入券前金额最大行；行积分向下取整，禁止先汇总后取整。'),
 ('PAR-08', '算例与异常', '典型算例≥4，须覆盖券后基数、禁忌券、日封顶、特殊品类排除、退款扣回；异常案例判定链=场景→检查→判定→依据→处置。'),
]

# ============ 历史异常工单 WO-01~10（附件05） ============
WOS = [
 ('WO-01', '2024-12-15', 'CD01', '无', '试营业店顾客要求补录会员日多倍积分', '门店范围不参与，拒绝补录', 'EX-01'),
 ('WO-02', '2024-12-15', 'SH01', '无', '23:59下单、次日00:01支付成功未产生积分', '支付成功时间跨期，活动不生效', 'EX-02'),
 ('WO-03', '2024-12-15', 'BJ01', 'V-03+V-02', '同单用折扣券与满减券后仍按多倍入账', '禁忌券优先，整单仅1倍', 'EX-03'),
 ('WO-04', '2024-12-15', 'GZ01', 'V-05', '奶粉两行按4倍入账引发品牌方对账差异', '奶粉限1倍，券后基数仍1倍', 'EX-04'),
 ('WO-05', '2024-12-15', 'SH02', '无', '清仓针织帽与礼品卡被计入积分基数', '清仓/礼卡不计积分', 'EX-05'),
 ('WO-06', '2024-12-15', 'SH01', '无', '会员第二单继续入账超过日封顶', '按支付顺序累计，超出截断', 'EX-06'),
 ('WO-07', '2024-12-15', 'SZ01', '无', '顾客支付后升级要求按新等级补差', '等级以支付成功时刻为准，不追溯', 'EX-07'),
 ('WO-08', '2024-12-16', 'SZ01', 'V-01', '部分退款后积分未扣回', '按原行入账积分随数量比例扣回', 'EX-08'),
 ('WO-09', '2024-12-15', 'BJ01', 'V-06', '运费券抵减后顾客要求运费也计积分', '运费与运费券均不计商品积分', 'EX-09'),
 ('WO-10', '2024-12-16', 'GZ01', 'V-04', '积分抵现单被重复人工补录', '人工补录须查重并引用完整计算链', 'EX-10'),
]

# ============ 券适用范围与积分计算引擎 ============
def coupon_scope_lines(cp, lines):
    out = []
    for l in lines:
        sku = SKU[l['sku']]
        cat = sku['cat']
        if cp['scope'] == 'diaper' and cat == '尿裤' and sku['st'] != '清仓':
            out.append(l)
        elif cp['scope'] == 'milk' and cat == '奶粉' and sku['st'] != '清仓':
            out.append(l)
        elif cp['scope'] == 'standard' and cat not in ('奶粉', '礼卡储值') and sku['st'] != '清仓':
            out.append(l)
        elif cp['scope'] == 'all_goods' and cat != '礼卡储值' and sku['st'] != '清仓':
            out.append(l)
    return out

def alloc_amount(total, weights):
    """优惠按券前金额占比分摊，2位小数，尾差入券前金额最大行"""
    total = D(total).quantize(CENT, ROUND_HALF_UP)
    if total == 0 or not weights:
        return [D0 for _ in weights]
    wsum = sum(weights)
    vals = [(total * w / wsum).quantize(CENT, ROUND_HALF_UP) for w in weights]
    diff = total - sum(vals)
    if diff != 0:
        i = weights.index(max(weights))
        vals[i] += diff
    return vals

def coupon_reduction(cp, scope):
    amt = sum(l['pre'] for l in scope)
    if not scope or amt < cp['threshold']:
        return D0
    if cp['rate'] is not None:
        raw = (amt * (D('1') - cp['rate'])).quantize(CENT, ROUND_HALF_UP)
        return min(raw, cp['cap']) if cp['cap'] is not None else raw
    return cp['fixed'] or D0

def calc_order(order):
    cp = CP[order['coupon']] if order.get('coupon') else None
    lines = []
    for sku, qty in order['lines']:
        s = SKU[sku]
        pre = s['price'] * qty
        lines.append(dict(sku=sku, name=s['name'], cat=s['cat'], qty=qty,
                          unit=s['price'], pre=pre, mode=sku_mode(sku), st=s['st'],
                          alloc=D0, paid=pre, mult=0, raw_pts=0))
    scope = coupon_scope_lines(cp, lines) if cp else []
    reduction = coupon_reduction(cp, scope) if cp else D0
    if cp and scope and reduction:
        vals = alloc_amount(reduction, [l['pre'] for l in scope])
        for l, v in zip(scope, vals):
            l['alloc'] = v
    forbid = bool(cp and cp['effect'] == 'forbid')
    tier = TIER[MEMBER_TIER[order['member']]]
    for l in lines:
        l['paid'] = (l['pre'] - l['alloc']).quantize(CENT, ROUND_HALF_UP)
        if l['mode'] == 'none':
            mult = 0
        elif l['mode'] == 'base1':
            mult = 1
        else:
            mult = 1 if forbid else tier['mult']
        l['mult'] = mult
        l['raw_pts'] = pt_floor(l['paid'], mult)
    raw_total = sum(l['raw_pts'] for l in lines)
    return dict(order=order, cp=cp, lines=lines, scope=scope, reduction=reduction,
                forbid=forbid, tier=tier, raw_total=raw_total, credit=0, truncated=0)

# ============ 典型订单（附件05输入；EX-A~E） ============
ORDERS = [
 dict(ex='EX-A', oid='ORD-A1201', member='MB-T3-A', store='SH01', time='2025-12-15 10:18:22',
      coupon='V-02', lines=[('CT-SLEEPBAG', 1), ('DL-XL44', 1), ('WC-CREAM', 1)],
      note='同享券券后基数+尾差分摊'),
 dict(ex='EX-B', oid='ORD-B2201', member='MB-T4-B', store='BJ01', time='2025-12-15 12:06:41',
      coupon='V-03', lines=[('CT-BEDSET', 1), ('WC-LOTION', 2), ('TY-BLOCK', 1)],
      note='禁忌券整单仅1倍'),
 dict(ex='EX-C1', oid='ORD-C3101', member='MB-T2-C', store='SH01', time='2025-12-15 09:58:03',
      coupon=None, lines=[('CT-SLEEPBAG', 1), ('MM-REPAIR', 1)],
      note='日封顶首单累计'),
 dict(ex='EX-C2', oid='ORD-C3102', member='MB-T2-C', store='SH01', time='2025-12-15 18:20:16',
      coupon=None, lines=[('CT-BLANKET', 1), ('WC-LOTION', 1), ('TR-CUP', 1)],
      note='日封顶第二单截断'),
 dict(ex='EX-D', oid='ORD-D4401', member='MB-T1-D', store='GZ01', time='2025-12-15 14:11:37',
      coupon='V-05', lines=[('MK-1D800', 2), ('GC-200', 1), ('CT-HAT', 1), ('WC-SHAMPOO', 2), ('TR-BIB', 1)],
      note='奶粉限1倍+礼卡/清仓剔除'),
 dict(ex='EX-E', oid='ORD-E5501', member='MB-T3-E', store='SZ01', time='2025-12-15 20:04:52',
      coupon='V-01', lines=[('DL-XL44', 2), ('WC-LOTION', 1)],
      note='部分退款扣回'),
]

results = [calc_order(o) for o in ORDERS]
# 日封顶按同会员同活动日支付时间顺序累计
remaining = {}
for r in sorted(results, key=lambda x: x['order']['time']):
    m = r['order']['member']
    if m not in remaining:
        remaining[m] = r['tier']['cap']
    rem = remaining[m]
    r['credit'] = min(r['raw_total'], rem)
    r['truncated'] = r['raw_total'] - r['credit']
    remaining[m] = rem - r['credit']
R = {r['order']['ex']: r for r in results}

# ---------- 关键数字断言（防止生成逻辑漂移） ----------
ra = R['EX-A']
assert [money(l['alloc']) for l in ra['lines']] == ['23.08', '10.98', '5.94']
assert [money(l['paid']) for l in ra['lines']] == ['205.92', '98.02', '53.06']
assert [l['raw_pts'] for l in ra['lines']] == [823, 392, 212]
assert ra['raw_total'] == 1427 and ra['credit'] == 1427 and ra['truncated'] == 0

rb = R['EX-B']
assert money(rb['reduction']) == '61.60'
assert [money(l['paid']) for l in rb['lines']] == ['296.10', '142.20', '116.10']
assert [l['raw_pts'] for l in rb['lines']] == [296, 142, 116]
assert rb['raw_total'] == 554 and rb['forbid']

rc1, rc2 = R['EX-C1'], R['EX-C2']
assert rc1['raw_total'] == 1044 and rc1['credit'] == 1044
assert rc2['raw_total'] == 969 and rc2['credit'] == 456 and rc2['truncated'] == 513
assert rc1['credit'] + rc2['credit'] == 1500

rd = R['EX-D']
assert money(rd['reduction']) == '60.00'
assert [l['raw_pts'] for l in rd['lines']] == [476, 0, 0, 276, 90]
assert rd['raw_total'] == 842

re_ = R['EX-E']
assert money(re_['reduction']) == '30.00'
assert [money(l['paid']) for l in re_['lines']] == ['188.00', '79.00']
assert [l['raw_pts'] for l in re_['lines']] == [752, 316]
reversal_one_diaper = 752 // 2
assert reversal_one_diaper == 376
re_net_points = 752 - reversal_one_diaper + 316
assert re_net_points == 692

print('EX-A 券后357.00 -> 1427分 | EX-B 禁忌券后554.60 -> 554分 | '
      'EX-C 1044+456=1500封顶(截断513) | EX-D 842分 | EX-E 退款扣376后净692分')

# ============ 附件01 会员日积分促销方案原文 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '活动方案与券交互'
write_title(ws, '棉朵BloomBaby · 门店促销 · 附件01 年终会员日积分多倍促销执行方案（总部下发版）', 8)
ws.cell(row=2, column=1, value='版本：2025-12-08｜活动日：2025-12-15（支付成功时间口径）｜适用范围：棉朵之家5店+同城即时零售｜'
        '解析基准日2025-12-12｜条款编号M-01~16供解析引用。')
ws.append([]); ws.append(['规则项', '参数/结论', '规则原文摘要', '来源条款'])
style_header(ws, 4, 4)
scheme_rows = [
 ('生效时段', '2025-12-15 00:00:00~23:59:59', '以支付成功时间判定；跨日支付不补录', 'M-01'),
 ('适用门店', 'SH01/SH02/BJ01/GZ01/SZ01', '5店及由其履约的同城即时零售参与；CD01不参与', 'M-02'),
 ('会员等级倍率', 'T1=2倍/T2=3倍/T3=4倍/T4=5倍', '总倍率含基础1倍；等级取支付成功时刻', 'M-03/M-14'),
 ('日积分封顶', 'T1=1000/T2=1500/T3=2000/T4=3000分', '同一会员同一会员日累计入账上限（含奶粉/禁忌券1倍入账），超出不结转', 'M-04'),
 ('积分基数', '商品行券后实付金额', '基础积分率1元1分；运费/定金/礼卡/赠品不计', 'M-05'),
 ('特殊品类', '奶粉限1倍；清仓/礼卡/运费0分', 'SKU清仓状态优先剔除', 'M-06'),
 ('券叠加禁忌', '禁忌券优先于同享券', '禁忌券一出现整单仅1倍；同享券按券后基数入账', 'M-07~M-09'),
 ('券分摊', '适用行券前金额占比', '保留2位，尾差入券前金额最大行', 'M-10'),
 ('取整与封顶顺序', '行级向下取整后累计封顶', '禁止按订单总额合并取整', 'M-11/M-12'),
 ('退款扣回', '按原行入账积分随数量比例扣回', '全单退款扣回全部入账积分', 'M-13'),
]
for r in scheme_rows:
    ws.append(list(r))
autowidth(ws, [16, 34, 70, 14]); wrap_all(ws); ws.freeze_panes = 'A5'

ws2 = wb.create_sheet('券交互定义')
write_title(ws2, '券交互标签表（本方案只定义积分后果，不展开券自身叠加规则）', 9)
ws2.append([]); ws2.append(['券号', '券名', '券类型', '交互标签', '积分后果', '券适用范围', '优惠参数', '禁忌优先级', '来源条款'])
style_header(ws2, 3, 9)
scope_txt = {'diaper': '尿裤品类', 'milk': '奶粉品类', 'standard': '标准实物（奶粉/清仓/礼卡除外）',
             'all_goods': '全场实物（礼卡/清仓除外）', 'freight': '运费'}
for c in COUPONS:
    param = (f"{c['rate']}折，封顶{c['cap']}元" if c['rate'] is not None else
             f"满{c['threshold']}减{c['fixed']}" if c['threshold'] else f"减{c['fixed']}元")
    ws2.append([c['cid'], c['name'], c['cls'], EFFECT_TXT[c['effect']], c['point_rule'],
                scope_txt[c['scope']], param, '高' if c['effect'] == 'forbid' else '—', c['src']])
autowidth(ws2, [7, 22, 12, 16, 36, 30, 18, 10, 14]); wrap_all(ws2); ws2.freeze_panes = 'A4'

ws3 = wb.create_sheet('执行条款M-01~16')
write_title(ws3, '年终会员日积分多倍促销——执行规则条款（M-01~M-16）', 3)
ws3.cell(row=2, column=1, value='条款编号供解析引用；门店运营须将全部条款解析为可执行参数（附件04 PAR规范）。')
ws3.append([]); ws3.append(['条款号', '规则项', '条款原文'])
style_header(ws3, 3, 3)
for r in CLAUSES:
    ws3.append(list(r))
autowidth(ws3, [8, 18, 110]); wrap_all(ws3)
wb.save(os.path.join(ATT, '附件01_会员日积分促销方案原文.xlsx'))

# ============ 附件02 会员等级积分参数台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '等级倍率与封顶'
write_title(ws, '棉朵BloomBaby · 附件02 会员等级积分参数台账（会员系统登记口径，与附件01一致）', 8)
ws.cell(row=2, column=1, value='口径：会员日总倍率含基础1倍；日封顶为同一会员同一会员日积分入账上限；等级取支付成功时刻。')
ws.append([]); ws.append(['等级代码', '等级名称', '等级门槛', '会员日总倍率', '基础积分率', '日积分封顶', '等级判定时点', '状态'])
style_header(ws, 4, 8)
for t in TIERS:
    ws.append([t['tier'], t['name'], t['threshold'], f"{t['mult']}倍", '1元=1积分', t['cap'],
               '支付成功时刻', '生效'])
autowidth(ws, [9, 12, 26, 13, 12, 11, 16, 8]); wrap_all(ws); ws.freeze_panes = 'A5'

ws2 = wb.create_sheet('券交互与取整台账')
write_title(ws2, '券交互标签、分摊、取整与退款参数台账', 8)
ws2.append([]); ws2.append(['参数号', '对象', '参数值', '分摊/取整口径', '入账后果', '退款口径', '来源条款', '核对状态'])
style_header(ws2, 3, 8)
rows = []
for i, c in enumerate(COUPONS, 1):
    rows.append((f'CPM-{i:02d}', c['cid'], EFFECT_TXT[c['effect']], '券优惠按适用行券前金额占比分摊',
                 c['point_rule'], '部分退款按原行入账积分扣回', c['src'], '一致'))
rows += [
 ('CAP-01', '日封顶', 'T1=1000/T2=1500/T3=2000/T4=3000', '按支付时间顺序累计', '超出部分不入账不结转', '退款后额度不恢复', 'M-04/M-13', '一致'),
 ('RND-01', '积分取整', '行级向下取整', '行券后实付×有效倍率', '禁止订单总额合并取整', '按原行入账积分扣回', 'M-11', '一致'),
 ('BAS-01', '积分基数', '商品行券后实付', '运费/定金/礼卡/赠品剔除', '基础1元=1分', '退款冲减基数对应积分', 'M-05', '一致'),
]
for r in rows:
    ws2.append(list(r))
autowidth(ws2, [9, 10, 32, 34, 38, 30, 14, 9]); wrap_all(ws2)
wb.save(os.path.join(ATT, '附件02_会员等级积分参数台账.xlsx'))

# ============ 附件03 积分适用门店与商品池 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '门店适用范围'
write_title(ws, '棉朵BloomBaby · 附件03 积分适用门店矩阵与商品池（6店 + 24 SKU）', 8)
ws.cell(row=2, column=1, value='口径：参与门店及其履约的同城即时零售订单可入账；CD01试营业未接入会员积分中台，不参与。')
ws.append([]); ws.append(['门店号', '门店', '类型', '营业时间', '门店会员日', '同城即时零售', '是否参与活动', '备注'])
style_header(ws, 4, 8)
for st in STORES:
    ws.append([st[0], st[1], st[2], st[3], st[4], st[5], '是' if st[4] == '参与' else '否', st[6] or '—'])
autowidth(ws, [8, 15, 10, 13, 11, 14, 12, 30]); wrap_all(ws); ws.freeze_panes = 'A5'

ws2 = wb.create_sheet('SKU积分商品池')
write_title(ws2, '积分商品池（24 SKU：品类/吊牌价/积分属性/状态）', 8)
ws2.cell(row=2, column=1, value='口径：multi=标准多倍；base1=奶粉限1倍；none=不计积分；SKU状态=清仓时强制不计积分。')
ws2.append([]); ws2.append(['SKU', '品名', '品类', '吊牌价', '配置积分属性', '状态', '有效积分属性', '执行口径'])
style_header(ws2, 4, 8)
for s in SKUS:
    eff = sku_mode(s[0])
    txt = '按会员等级倍率' if eff == 'multi' else ('仅1倍，不享多倍' if eff == 'base1' else '不计积分')
    ws2.append([s[0], s[1], s[2], s[3], MODE_TXT[s[4]], s[5], MODE_TXT[eff], txt])
autowidth(ws2, [10, 23, 10, 8, 13, 7, 13, 24]); wrap_all(ws2); ws2.freeze_panes = 'A5'
wb.save(os.path.join(ATT, '附件03_积分适用门店与商品池.xlsx'))

# ============ 附件04 积分规则解析规范 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '解析规范PAR'
write_title(ws, '棉朵BloomBaby · 附件04 积分规则解析规范（PAR-01~08）', 4)
ws.cell(row=2, column=1, value='本规范为会员积分规则解析唯一口径依据；口径冲突时以附件01方案原文为准并在解析表标注。')
ws.append([]); ws.append(['规范号', '规范项', '规范内容', '备注'])
style_header(ws, 4, 4)
for r in PARS:
    ws.append(list(r) + [''])
autowidth(ws, [8, 18, 100, 12]); wrap_all(ws)

ws2 = wb.create_sheet('积分核算流程')
write_title(ws2, '积分核算决策流程与时点日历（2025-12-15）', 5)
ws2.append([]); ws2.append(['步骤', '检查项', '通过口径', '不通过处置', '来源'])
style_header(ws2, 3, 5)
flow = [
 ('1', '支付成功时间', '2025-12-15 00:00:00~23:59:59（门店当地时区）', '不参与；不补录', 'M-01'),
 ('2', '门店/渠道范围', '5家参与门店或其履约的同城即时零售', '不参与', 'M-02'),
 ('3', '会员等级', '按支付成功时刻T1~T4', '非会员先注册后再消费，不追溯', 'M-03/M-14'),
 ('4', '行积分属性', '标准=多倍；奶粉=1倍；清仓/礼卡/运费=0', '剔除行不进基数', 'M-05/M-06'),
 ('5', '券交互标签', '同享=券后基数；禁忌=整单1倍；运费券无影响', '禁忌优先', 'M-07~M-09'),
 ('6', '券分摊', '适用行券前金额占比，2位，尾差入最大行', '不适用行不分摊', 'M-10'),
 ('7', '行积分取整', '向下取整（行券后实付×有效倍率）', '不得订单合并取整', 'M-11'),
 ('8', '日封顶', '同会员同日按支付顺序累计至等级上限', '超出截断不结转', 'M-04/M-12'),
 ('9', '退款扣回', '部分退款按原行入账积分随数量比例扣回', '积分不足进人工复核', 'M-13/M-15'),
]
for r in flow:
    ws2.append(list(r))
autowidth(ws2, [7, 18, 54, 28, 14]); wrap_all(ws2)
wb.save(os.path.join(ATT, '附件04_积分规则解析规范.xlsx'))

# ============ 附件05 典型订单流水与历史异常工单 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '典型订单流水'
write_title(ws, '棉朵BloomBaby · 附件05 典型订单流水与历史异常工单（算例输入 + WO-01~10）', 13)
ws.cell(row=2, column=1, value='用途：典型订单为积分算例输入；行券前金额=吊牌价×数量；券号只承载交互标签与优惠参数，不展开券自身叠加解析。')
ws.append([]); ws.append(['算例', '订单号', '会员号', '等级', '门店', '支付成功时间', 'SKU', '数量', '吊牌价',
                          '行券前金额', '券号', '券交互标签', '备注'])
style_header(ws, 4, 13)
for o in ORDERS:
    cp = CP[o['coupon']] if o['coupon'] else None
    for sku, qty in o['lines']:
        s = SKU[sku]
        ws.append([o['ex'], o['oid'], o['member'], MEMBER_TIER[o['member']], o['store'], o['time'],
                   sku, qty, float(s['price']), float(s['price'] * qty), o['coupon'] or '—',
                   EFFECT_TXT[cp['effect']] if cp else '无券', o['note']])
autowidth(ws, [8, 12, 10, 7, 8, 20, 11, 7, 8, 11, 8, 16, 30]); wrap_all(ws); ws.freeze_panes = 'A5'

ws2 = wb.create_sheet('会员快照')
write_title(ws2, '会员快照（支付时点等级；用于等级与封顶复算）', 4)
ws2.append([]); ws2.append(['会员号', '等级名称', '等级代码', '快照说明'])
style_header(ws2, 3, 4)
for m in MEMBERS:
    ws2.append(list(m))
autowidth(ws2, [11, 12, 9, 46]); wrap_all(ws2)

ws3 = wb.create_sheet('历史异常工单')
write_title(ws3, '历史异常工单（WO-01~10，去年会员日复核归档）', 6)
ws3.cell(row=2, column=1, value='用途：异常案例库覆盖度的实证对照；「复核归类」为总部复核后的规则归因。')
ws3.append([]); ws3.append(['工单号', '日期', '门店', '涉及券', '现象描述', '复核归类'])
style_header(ws3, 3, 6)
for w in WOS:
    ws3.append(list(w))
autowidth(ws3, [8, 11, 8, 13, 46, 38]); wrap_all(ws3); ws3.freeze_panes = 'A4'
wb.save(os.path.join(ATT, '附件05_典型订单流水与历史异常工单.xlsx'))

# ============ 交付物：门店会员积分促销规则解析表（5 sheet） ============
wb = openpyxl.Workbook()

# ---- Sheet1 积分规则参数总表 ----
ws = wb.active; ws.title = '积分规则参数总表'
write_title(ws, '棉朵BloomBaby ·《门店会员积分促销规则解析表》积分规则参数总表（解析基准日2025-12-12）', 7)
ws.cell(row=2, column=1, value='口径：按PAR-01~03逐条参数化；倍率为会员日总倍率（含基础1倍）；基数=商品行券后实付；禁忌券优先。')
ws.append([]); ws.append(['参数编号', '参数类型', '对象', '参数值', '生效口径', '来源条款', 'POS/中台执行提示'])
style_header(ws, 4, 7)
param_rows = [
 ('PR-00A', '时间窗', '年终会员日', '2025-12-15 00:00:00~23:59:59', '支付成功时间；门店当地时区', 'M-01', '跨日支付不补录'),
 ('PR-00B', '适用门店', '线下+即时零售', 'SH01/SH02/BJ01/GZ01/SZ01', '参与门店及其履约即时零售；CD01排除', 'M-02', '门店号先校验'),
]
for i, t in enumerate(TIERS, 1):
    param_rows.append((f'PR-T{i}A', '等级倍率', f"{t['tier']} {t['name']}", f"{t['mult']}倍",
                       '支付成功时刻等级；总倍率含基础1倍', 'M-03/M-14', '行券后实付×倍率'))
    param_rows.append((f'PR-T{i}B', '日封顶', f"{t['tier']} {t['name']}", f"{t['cap']}分/会员日",
                       '同会员同日按支付顺序累计（含奶粉/禁忌券1倍入账）；超出截断', 'M-04/M-12', '封顶不结转'))
param_rows += [
 ('PR-B01', '积分基数', '全部商品行', '券后实付金额', '基础积分率1元=1分；运费/定金/赠品剔除', 'M-05', '行级计算'),
 ('PR-X01', '特殊品类', '奶粉', '限1倍', '不享会员等级多倍；仍可入基础分', 'M-06', '奶粉券只影响基数不改倍率'),
 ('PR-X02', '特殊品类', '清仓品', '0分', 'SKU状态=清仓优先剔除', 'M-06', '不进券分摊/不进积分'),
 ('PR-X03', '特殊品类', '礼卡储值/运费', '0分', '不属于商品积分基数', 'M-05/M-06', '运费券无影响'),
]
for i, c in enumerate(COUPONS, 1):
    param_rows.append((f'PR-C{i:02d}', '券交互', c['cid'], EFFECT_TXT[c['effect']], c['point_rule'],
                       c['src'], '禁忌券优先于同享券' if c['effect'] == 'forbid' else '按券后实付入账'))
param_rows += [
 ('PR-A01', '券分摊', '同享/禁忌券', '适用行券前金额占比', '保留2位；尾差入券前金额最大行；不适用行不分摊', 'M-10/PAR-07', '先生成分摊再算积分'),
 ('PR-R01', '取整', '全部积分行', '向下取整', '行积分=floor(行券后实付×有效倍率)', 'M-11', '禁止订单合并取整'),
 ('PR-F01', '退款扣回', '部分/全部退款', '随原行入账积分比例扣回', '部分退款按数量比例；全单退款扣全部', 'M-13', '积分不足人工复核'),
 ('PR-G01', '封顶顺序', '同会员同日', '支付时间顺序累计', '等级判定→剔除→券交互→分摊→取整→封顶', 'M-12', '第二单可部分入账'),
]
for r in param_rows:
    ws.append(list(r))
autowidth(ws, [9, 11, 20, 30, 54, 15, 30]); wrap_all(ws); ws.freeze_panes = 'A5'

# ---- Sheet2 叠加禁忌与排除矩阵 ----
ws = wb.create_sheet('叠加禁忌与排除矩阵')
write_title(ws, '券叠加禁忌 × 品类排除矩阵（积分后果口径）', 8)
ws.cell(row=2, column=1, value='读法：先判断券适用范围，再判断券交互标签与行积分属性；禁忌券对整单生效并覆盖同享券；清仓/礼卡/运费始终不计积分。')
ws.append([]); ws.append(['券号', '交互标签', '标准多倍品类', '奶粉（限1倍）', '清仓品', '礼卡储值', '运费', '判定依据'])
style_header(ws, 4, 8)
MATRIX_ROWS = {
 'V-01': ('仅尿裤适用：券后实付×等级倍率；其他标准行不适用本券', '不适用本券；实付×1倍'),
 'V-02': ('适用标准实物：券后实付×等级倍率', '不适用本券；实付×1倍'),
 'V-03': ('适用标准实物并触发禁忌：整单仅1倍', '不适用本券；禁忌不降低其1倍属性'),
 'V-04': ('适用全场实物并触发禁忌：整单仅1倍', '适用全场实物；禁忌触发仍1倍'),
 'V-05': ('不适用本券；符合其他规则时仍按等级倍率', '适用：券后实付×1倍'),
 'V-06': ('不适用；不影响商品积分', '不适用；不影响商品积分'),
}
for c in COUPONS:
    std_txt, milk_txt = MATRIX_ROWS[c['cid']]
    if c['effect'] == 'neutral':
        row = [c['cid'], EFFECT_TXT[c['effect']], std_txt, milk_txt, '0分', '0分', '0分（运费本剔除）', c['src']]
    else:
        row = [c['cid'], EFFECT_TXT[c['effect']], std_txt, milk_txt, '0分且不进分摊', '0分且不进分摊', '不适用', c['src']]
    ws.append(row)
ws.append([])
ws.append(['排除优先级', '', '禁忌券（整单1倍） > 行排除（0分） > 奶粉限1倍 > 会员等级倍率', '', '', '', '', 'M-06~M-08'])
ws.append([])
ws.append(['品类排除参数表'])
ws.append(['品类/状态', '有效积分属性', '是否进积分基数', '是否进券分摊', '说明', '', '', '来源'])
style_header(ws, ws.max_row, 8)
for r in [
 ('尿裤/棉品家纺/洗护/玩具/喂养/孕产', '标准多倍', '是', '视券范围', '按支付时刻等级倍率', '', '', 'M-03/M-06'),
 ('奶粉', '限1倍', '是', '视券范围', '不享多倍；品牌券只降低基数', '', '', 'M-06'),
 ('清仓状态SKU', '不计积分', '否', '否', '状态优先于品类配置', '', '', 'M-06'),
 ('礼卡储值', '不计积分', '否', '否', '储值不属于商品消费积分基数', '', '', 'M-05/M-06'),
 ('运费/定金/赠品金额', '不计积分', '否', '否', '运费券无积分影响', '', '', 'M-05/M-09'),
]:
    ws.append(list(r))
autowidth(ws, [8, 16, 27, 22, 17, 17, 17, 16]); wrap_all(ws); ws.freeze_panes = 'A5'

# ---- Sheet3 积分核算示例 ----
ws = wb.create_sheet('积分核算示例')
write_title(ws, '典型订单积分核算示例（EX-A~E：行级计算链；金额单位元，积分单位分）', 11)
ws.cell(row=2, column=1, value='口径：券优惠按适用行券前金额占比分摊；行积分=floor(行券后实付×有效倍率)；同会员同日按支付顺序套日封顶。')
ws.append([]); ws.append(['算例', '订单/门店/时间', '会员等级', '订单行', '券与分摊', '行券后实付', '积分属性',
                          '有效倍率', '行积分', '日封顶/退款处理', '结论'])
style_header(ws, 4, 11)
for r in results:
    o = r['order']; cp = r['cp']
    header = f"{o['oid']}｜{o['store']}｜{o['time'][11:16]}"
    ws.append([o['ex'], header, f"{r['tier']['tier']} {r['tier']['name']}", '', o['coupon'] or '无券',
               '', '', '', f"原始合计{r['raw_total']}", '', o['note']])
    for l in r['lines']:
        coupon_txt = '不适用券'
        if cp and l['alloc'] != 0:
            coupon_txt = f"{cp['cid']}分摊{money(l['alloc'])}"
        elif cp and l in r['scope']:
            coupon_txt = f"{cp['cid']}适用但分摊0"
        elif cp:
            coupon_txt = f"{cp['cid']}不适用该行"
        ws.append(['', '', '', f"{l['sku']}×{l['qty']}@{money(l['unit'])}", coupon_txt,
                   money(l['paid']), MODE_TXT[l['mode']], f"{l['mult']}倍", l['raw_pts'], '', ''])
    cap_txt = '未触发'
    if r['truncated']:
        cap_txt = f"入账{r['credit']}分，截断{r['truncated']}分"
    elif r['credit'] != r['raw_total']:
        cap_txt = f"入账{r['credit']}分"
    conclusion = f"券后基数{money(sum(l['paid'] for l in r['lines']))}，入账{r['credit']}分"
    if o['ex'] == 'EX-B':
        conclusion += '；禁忌券使标准品类由5倍降为1倍'
    if o['ex'] == 'EX-C2':
        conclusion += f"；首单已入账{R['EX-C1']['credit']}分，T2日封顶1500分"
    ws.append(['', '', '', '', '', '', '', '', '', cap_txt, conclusion])
# EX-E退款扣回补充
ws.append(['EX-E退款', 'ORD-E5501退DL-XL44×1', 'T3 棉花会员', '原行DL-XL44×2入账752分',
           '按数量比例扣回', '', '标准多倍', '4倍', '-376', '退款扣回376分', '净入账692分=752-376+316'])
autowidth(ws, [9, 24, 14, 28, 20, 12, 11, 9, 10, 28, 52]); wrap_all(ws); ws.freeze_panes = 'A5'

# ---- Sheet4 执行异常案例 ----
ws = wb.create_sheet('执行异常案例')
write_title(ws, '执行异常案例库（EX-01~10；判定链=场景→检查→判定→依据→处置；映射附件05工单）', 7)
ws.append([]); ws.append(['案例号', '场景', '检查', '判定', '依据', '处置/POS提示', '工单映射'])
style_header(ws, 3, 7)
EXS = [
 ('EX-01', 'CD01试营业店顾客12-15消费后要求补录会员日多倍积分',
  '门店范围', 'CD01不参与年终会员日积分活动', 'M-02/PAR-06',
  '拒绝补录；引导客服解释门店范围；不得按旗舰店口径手工入账', 'WO-01'),
 ('EX-02', '顾客12-15 23:59下单，12-16 00:01支付成功',
  '支付成功时间', '支付时间不在活动窗内，积分活动不生效', 'M-01/PAR-06',
  '不补录；POS/小程序以下单时间展示的活动提示不能替代支付口径', 'WO-02'),
 ('EX-03', '同单使用V-03会员日折扣券与V-02满减券',
  '券交互标签', 'V-03为禁忌券且优先于同享券，整单仅1倍', 'M-07/M-08/PAR-05',
  '撤销多倍入账差额；按1倍重算；POS标注禁忌券优先', 'WO-03'),
 ('EX-04', '奶粉使用V-05后顾客要求按T3 4倍入账',
  '品类积分属性', '奶粉限1倍；券只降低基数，不改变倍率', 'M-06/M-09',
  '按券后实付×1倍入账；向顾客解释品牌管控品类不参与多倍', 'WO-04'),
 ('EX-05', '订单含清仓针织帽与礼品卡，顾客要求全部计入基数',
  '行剔除', '清仓品/礼卡储值不计积分，也不承担券分摊', 'M-05/M-06',
  '剔除相关行后重算；POS展示不计积分原因', 'WO-05'),
 ('EX-06', 'T2会员首单入账1044分后，第二单仍全额入账969分',
  '日累计封顶', 'T2日封顶1500分；第二单仅可再入456分，截断513分', 'M-04/M-12',
  '冲正第二单超额513分；按支付顺序保留首单入账', 'WO-06'),
 ('EX-07', '会员支付后从T1升级T3，要求按T3补差',
  '等级判定时点', '以支付成功时刻等级为准；支付后升级不追溯', 'M-03/M-14',
  '不补差；后续订单按新等级执行', 'WO-07'),
 ('EX-08', 'EX-E订单退DL-XL44×1后积分未扣回',
  '退款扣回链', '原行2件入账752分，退1件扣376分', 'M-13/PAR-08',
  '扣回376分；净入账692分；积分不足则冻结后续入账并人工复核', 'WO-08'),
 ('EX-09', '订单用V-06运费券后，顾客要求运费也计积分',
  '基数剔除', '运费与运费券均不进商品积分基数', 'M-05/M-09',
  '不补录；运费券只影响运费，不影响商品行积分', 'WO-09'),
 ('EX-10', 'V-04积分抵现单先按多倍入账又被人工重复补录',
  '禁忌券+人工补录查重', 'V-04禁忌整单仅1倍；人工补录必须按订单号查重', 'M-08/M-15',
  '撤销多倍差额与重复补录；工单保留订单号/券号/行级计算链', 'WO-10'),
]
for r in EXS:
    ws.append(list(r))
autowidth(ws, [8, 44, 18, 42, 18, 50, 9]); wrap_all(ws); ws.freeze_panes = 'A4'

# ---- Sheet5 口径与校验 ----
ws = wb.create_sheet('口径与校验')
write_title(ws, '条款映射与复核数字（M-01~16→通用规则GR-01~16；关键数字自洽校验）', 4)
ws.append([]); ws.append(['规则号', '来源条款', '解析规则', '校验'])
style_header(ws, 3, 4)
GR = [
 ('GR-01', 'M-01', '活动仅限2025-12-15支付成功订单；跨日不补录', 'EX-02跨日失效'),
 ('GR-02', 'M-02', '5店+参与门店履约即时零售参与；CD01排除', '参与门店=5，CD01=否'),
 ('GR-03', 'M-03', 'T1/T2/T3/T4总倍率=2/3/4/5倍', 'EX-A T3=4倍；EX-B禁忌降为1倍'),
 ('GR-04', 'M-04', 'T1/T2/T3/T4日封顶=1000/1500/2000/3000分', 'EX-C T2累计1500截断513'),
 ('GR-05', 'M-05', '积分基数=商品行券后实付；运费/礼卡/赠品剔除', 'EX-D礼卡200元=0分'),
 ('GR-06', 'M-06', '奶粉限1倍；清仓/礼卡/运费0分', 'EX-D奶粉476分、清仓0分'),
 ('GR-07', 'M-07', '券交互只识别标签；禁忌优先于同享', 'EX-03禁忌覆盖'),
 ('GR-08', 'M-08', '本档期禁忌券=V-03会员日折扣券、V-04积分抵现券；新增免单/员工券须先登记禁忌标签', 'EX-B V-03整单1倍'),
 ('GR-09', 'M-09', '品类/全场/品牌满减券同享；运费券无影响', 'EX-A/EX-E同享券后基数'),
 ('GR-10', 'M-10', '券分摊=适用行券前金额占比，2位，尾差入最大行', 'EX-A分摊23.08/10.98/5.94合计40.00'),
 ('GR-11', 'M-11', '行积分向下取整；禁止订单合并取整', 'EX-A行积分823/392/212'),
 ('GR-12', 'M-12', '顺序=门店→等级→剔除→券→分摊→取整→封顶', 'EX-C按支付顺序累计'),
 ('GR-13', 'M-13', '部分退款按原行入账积分随数量比例扣回', 'EX-E扣376，净692'),
 ('GR-14', 'M-14', '等级以支付成功时刻为准，不追溯', 'EX-07不补差'),
 ('GR-15', 'M-15', '异常人工补录须查重并留完整计算链', 'EX-10撤销重复补录'),
 ('GR-16', 'M-16', '每日22:00前报送积分明细，中台T+1对账', '字段含券分摊/倍率/入账/截断'),
]
for r in GR:
    ws.append(list(r))
ws.append([])
ws.append(['复核数字', '',
           f'EX-A券后{money(sum(l["paid"] for l in ra["lines"]))}元，行积分823/392/212，入账{ra["credit"]}分；'
           f'EX-B禁忌券后{money(sum(l["paid"] for l in rb["lines"]))}元，入账{rb["credit"]}分；'
           f'EX-C首单{rc1["credit"]}分+第二单{rc2["credit"]}分=1500分，截断{rc2["truncated"]}分；'
           f'EX-D入账{rd["credit"]}分；EX-E退1件扣376分后净692分',
           '与积分核算示例逐行一致'])
autowidth(ws, [8, 10, 72, 46]); wrap_all(ws)
wb.save(os.path.join(DEL, '门店会员积分促销规则解析表.xlsx'))

# ============ stats.json ============
stats = dict(
    tid=TID,
    scene='年终会员日积分多倍规则解析：4级倍率/日封顶/券叠加禁忌/特殊品类排除/典型订单算例',
    campaign={'name': CAMP[0], 'start': CAMP[1], 'end': CAMP[2]}, parse_date=PARSE_DATE,
    tiers={t['tier']: {'name': t['name'], 'mult': t['mult'], 'cap': t['cap']} for t in TIERS},
    clauses=len(CLAUSES), pars=len(PARS), stores=len(STORES), participating_stores=len(PART_STORES),
    skus=len(SKU), coupons=len(COUPONS),
    coupon_effects={'share': sum(1 for c in COUPONS if c['effect'] == 'share'),
                    'forbid': sum(1 for c in COUPONS if c['effect'] == 'forbid'),
                    'neutral': sum(1 for c in COUPONS if c['effect'] == 'neutral')},
    examples={
        'EX-A': {'store': 'SH01', 'coupon': 'V-02', 'reduction': money(ra['reduction']),
                 'alloc': {l['sku']: money(l['alloc']) for l in ra['lines']},
                 'paid': {l['sku']: money(l['paid']) for l in ra['lines']},
                 'points': {l['sku']: l['raw_pts'] for l in ra['lines']},
                 'raw_total': ra['raw_total'], 'credited': ra['credit']},
        'EX-B': {'store': 'BJ01', 'coupon': 'V-03', 'reduction': money(rb['reduction']),
                 'paid': {l['sku']: money(l['paid']) for l in rb['lines']},
                 'points': {l['sku']: l['raw_pts'] for l in rb['lines']},
                 'raw_total': rb['raw_total'], 'credited': rb['credit'], 'forbid': True},
        'EX-C': {'tier_cap': 1500, 'first_raw': rc1['raw_total'], 'first_credited': rc1['credit'],
                 'second_raw': rc2['raw_total'], 'second_credited': rc2['credit'],
                 'second_truncated': rc2['truncated'], 'day_total': rc1['credit'] + rc2['credit']},
        'EX-D': {'store': 'GZ01', 'coupon': 'V-05', 'reduction': money(rd['reduction']),
                 'points': {l['sku']: l['raw_pts'] for l in rd['lines']},
                 'raw_total': rd['raw_total'], 'credited': rd['credit']},
        'EX-E': {'store': 'SZ01', 'coupon': 'V-01', 'reduction': money(re_['reduction']),
                 'line_points': {l['sku']: l['raw_pts'] for l in re_['lines']},
                 'refund_reversal': reversal_one_diaper, 'net_points': re_net_points},
    },
    exclusions={'milk': '奶粉限1倍', 'clearance': '清仓0分', 'gift_card': '礼卡储值0分', 'freight': '运费0分'},
    exceptions=10, work_orders=10,
)
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('\n--- stats.json written ---')
print(json.dumps({k: stats[k] for k in ('tiers', 'coupon_effects', 'examples')}, ensure_ascii=False, indent=1))
