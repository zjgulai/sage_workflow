#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037461356433193 解析门店促销规则（P1 meta_hit=true）：券类促销规则解析
# 场景：棉朵BloomBaby「棉朵之家」6店暖冬囤货节券类促销档期 2025-12-15~2026-01-04，
# 9 张券（CP-01~09：满减券4/品类券3/折扣券2）×16 条款（C-01~16）×24 SKU ×6 店。
# 交付：可执行参数表（券槽位/门槛/双窗/核销时点/费用分摊）+ 9×9 叠加互斥冲突矩阵
# （36 对=同类互斥7+时间互斥9+可叠加20）+ 行级分摊核算示例 EX-A~D + 异常案例 EX-01~10。
# 自包含：券/条款/SKU/门店/工单全部内联；样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys
from decimal import Decimal, ROUND_HALF_UP
from itertools import combinations
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

CAMP = ('暖冬囤货节', '2025-12-15', '2026-01-04')
PARSE_DATE = '2025-12-12'

# ============ 门店（附件03） ============
STORES = [
 ('SH01', '上海静安旗舰店', '旗舰店', '09:30-21:30', ''),
 ('SH02', '上海浦东店', '标准店', '09:30-21:30', '12-23盘点店休1天'),
 ('BJ01', '北京朝阳旗舰店', '旗舰店', '09:30-21:30', ''),
 ('GZ01', '广州天河店', '标准店', '09:30-21:30', ''),
 ('SZ01', '深圳南山店', '标准店', '09:30-21:30', ''),
 ('CD01', '成都高新店', '试营业店', '10:00-20:00', '试营业仅参与CP-06'),
]
STORE_ID = {s[0] for s in STORES}
FLAGSHIP = {'SH01', 'BJ01'}

# ============ 券定义（附件01券定义 + 附件02台账一致） ============
# win: 核销窗 ((m,d),(m,d))；CP-06 动态窗记 rolling=('领取起',7)
CPS = [
 dict(cid='CP-01', name='暖冬全场满300减40券', cls='满减券', slot='满减', thr=('全场', 300),
      off='减40元', off_amt=40, disc=None, cap=None, claim='12-15~12-21',
      win=((2025, 12, 18), (2025, 12, 24)), redeem='12-18~12-24', channel='小程序+门店扫码',
      limit=2, total=20000, stores='5店（除CD01）', scope='全场（除奶粉/清仓）',
      cats='全品类（奶粉除外）', cost='门店自担', who='全部顾客', src='C-01/C-02/C-13'),
 dict(cid='CP-02', name='暖冬全场满600减100券', cls='满减券', slot='满减', thr=('全场', 600),
      off='减100元', off_amt=100, disc=None, cap=None, claim='12-15~12-21',
      win=((2025, 12, 18), (2025, 12, 24)), redeem='12-18~12-24', channel='小程序',
      limit=1, total=8000, stores='5店（除CD01）', scope='全场（除奶粉/清仓）',
      cats='全品类（奶粉除外）', cost='门店自担', who='全部顾客', src='C-01/C-02/C-13'),
 dict(cid='CP-03', name='尿裤品类满199减30券', cls='品类券', slot='品类-尿裤', thr=('尿裤', 199),
      off='减30元', off_amt=30, disc=None, cap=None, claim='12-15~12-28',
      win=((2025, 12, 18), (2025, 12, 31)), redeem='12-18~12-31', channel='小程序+门店扫码',
      limit=2, total=15000, stores='5店（除CD01）', scope='尿裤品类（含拉拉裤）',
      cats='尿裤', cost='门店自担', who='全部顾客', src='C-01/C-02'),
 dict(cid='CP-04', name='棉品家纺85折券', cls='折扣券', slot='折扣', thr=('棉品家纺', 0),
      off='85折', off_amt=None, disc=0.85, cap=60, claim='12-15~12-21',
      win=((2025, 12, 18), (2025, 12, 24)), redeem='12-18~12-24', channel='小程序',
      limit=1, total=10000, stores='5店（除CD01）', scope='棉品家纺品类',
      cats='棉品家纺', cost='门店自担', who='全部顾客', src='C-01/C-02'),
 dict(cid='CP-05', name='会员日全场9折券', cls='折扣券', slot='折扣', thr=('全场', 0),
      off='9折', off_amt=None, disc=0.90, cap=80, claim='仅12-15当日',
      win=((2025, 12, 15), (2025, 12, 15)), redeem='仅12-15当日', channel='会员中心',
      limit=1, total=30000, stores='5店（除CD01）', scope='全场（除奶粉/清仓）',
      cats='全品类（奶粉除外）', cost='门店自担', who='仅会员', src='C-01/C-06/C-13'),
 dict(cid='CP-06', name='新客满99减30券', cls='满减券', slot='满减', thr=('全场', 99),
      off='减30元', off_amt=30, disc=None, cap=None, claim='12-15~01-04',
      win='rolling7', redeem='领取起7自然日（≤2026-01-04）', channel='小程序（新客推送）',
      limit=1, total=50000, stores='全部6店（含CD01）', scope='全场（除奶粉/清仓）',
      cats='全品类（奶粉除外）', cost='平台补贴', who='注册≤30自然日新客', src='C-01/C-07/C-12/C-13/C-14'),
 dict(cid='CP-07', name='奶粉品类满500减60券', cls='品类券', slot='品类-奶粉', thr=('奶粉', 500),
      off='减60元', off_amt=60, disc=None, cap=None, claim='12-25~01-04',
      win=((2025, 12, 26), (2026, 1, 4)), redeem='12-26~01-04', channel='小程序+门店扫码',
      limit=1, total=6000, stores='5店（除CD01）', scope='奶粉品类',
      cats='奶粉', cost='品牌方50%+门店50%', who='全部顾客', src='C-01/C-02/C-16'),
 dict(cid='CP-08', name='洗护品类满150减20券', cls='品类券', slot='品类-洗护', thr=('洗护', 150),
      off='减20元', off_amt=20, disc=None, cap=None, claim='12-15~12-28',
      win=((2025, 12, 18), (2025, 12, 31)), redeem='12-18~12-31', channel='门店扫码',
      limit=2, total=12000, stores='5店（除CD01）', scope='洗护品类',
      cats='洗护', cost='门店自担', who='全部顾客', src='C-01/C-02'),
 dict(cid='CP-09', name='旗舰店专享满200减25券', cls='满减券', slot='满减', thr=('全场', 200),
      off='减25元', off_amt=25, disc=None, cap=None, claim='12-15~12-28',
      win=((2025, 12, 18), (2025, 12, 31)), redeem='12-18~12-31', channel='门店扫码',
      limit=1, total=5000, stores='仅SH01/BJ01两旗舰店', scope='全场（除奶粉/清仓）',
      cats='全品类（奶粉除外）', cost='门店自担', who='全部顾客', src='C-01/C-13/C-14'),
]
assert len(CPS) == 9

# ============ SKU 商品池（附件03）：24 SKU ============
# tag吊牌价 / mem会员价 / floor保底价 / st状态；清仓=券不可用且不计门槛
SKUS = [
 ('DL-NB62', '新生儿纸尿裤NB62片', '尿裤', 89, 84.55, 70, '在售'),
 ('DL-S58', '纸尿裤S58片', '尿裤', 95, 90.25, 78, '在售'),
 ('DL-M52', '纸尿裤M52片', '尿裤', 99, 94.05, 86, '在售'),
 ('DL-L48', '纸尿裤L48片', '尿裤', 105, 99.75, 80, '在售'),
 ('DL-XL44', '拉拉裤XL44片', '尿裤', 109, 103.55, 88, '在售'),
 ('DL-XXL40', '拉拉裤XXL40片', '尿裤', 115, 109.25, 92, '在售'),
 ('MK-1D800', '婴儿配方奶粉1段800g', '奶粉', 268, 254.60, 235, '在售'),
 ('MK-2D800', '较大婴儿奶粉2段800g', '奶粉', 258, 245.10, 228, '在售'),
 ('MK-3D800', '幼儿奶粉3段800g', '奶粉', 248, 235.60, 219, '在售'),
 ('MK-4D600', '儿童奶粉4段600g', '奶粉', 198, 188.10, 175, '在售'),
 ('CT-ONESIE', '婴儿连体衣', '棉品家纺', 139, 132.05, 115, '在售'),
 ('CT-SLEEPBAG', '恒温分腿睡袋', '棉品家纺', 229, 217.55, 190, '在售'),
 ('CT-BLANKET', '婴儿纱布盖毯', '棉品家纺', 169, 160.55, 148, '在售'),
 ('CT-BEDSET', '婴儿床品四件套', '棉品家纺', 329, 312.55, 275, '在售'),
 ('WC-SHAMPOO', '婴儿洗发沐浴二合一500ml', '洗护', 69, 65.55, 55, '在售'),
 ('WC-LOTION', '婴儿润肤乳200ml', '洗护', 79, 75.05, 63, '在售'),
 ('WC-CREAM', '婴儿护臀霜50g', '洗护', 59, 53.00, 47, '在售'),
 ('WC-WIPE3', '婴儿手口湿巾80抽×3包', '洗护', 49, 46.55, 40, '在售'),
 ('TY-RATTLE', '安抚摇铃套装', '玩具', 89, 84.55, 70, '在售'),
 ('TY-BLOCK', '软胶积木桶', '玩具', 129, 122.55, 100, '在售'),
 ('TR-CUP', '学饮杯240ml', '喂养', 75, 71.25, 58, '在售'),
 ('TR-BIB', '硅胶围兜2条装', '喂养', 45, 42.75, 36, '在售'),
 ('MM-REPAIR', '孕产修护霜100g', '孕产', 119, 113.05, 95, '在售'),
 ('CT-HAT', '婴儿针织帽', '棉品家纺', 39, 37.05, 30, '清仓'),
]
SKU = {s[0]: dict(name=s[1], cat=s[2], tag=s[3], mem=s[4], floor=s[5], st=s[6]) for s in SKUS}
assert len(SKU) == 24

# ============ 执行条款 C-01~16（附件01） ============
CLAUSES = [
 ('C-01', '券类型与槽位', '券分三类槽位：满减券（CP-01/02/06/09）、品类券（CP-03/07/08按品类占位）、折扣券（CP-04/05）；槽位决定叠加判定。'),
 ('C-02', '档期与分段', '暖冬囤货节档期2025-12-15~2026-01-04：预热段12-15~17（仅CP-05当日、CP-06可领用）、主促段12-18~24、延续段12-25~01-04。'),
 ('C-03', '每单券数上限', '单笔订单最多使用2张券；其中满减类券最多1张。'),
 ('C-04', '同类互斥', '满减类券两两互斥；折扣类券两两互斥；同一品类券互斥（不同品类券可并用，受C-03上限约束）。'),
 ('C-05', '门槛口径', '券门槛按券适用范围内商品吊牌价合计判定（券前口径）：含在促/会员商品吊牌价、不含赠品与运费、清仓品不计入。'),
 ('C-06', '券与会员价', '券与会员价互斥：整单按「全部用券」与「全部会员价」两口径分别计算实付，取低者成交；会员专享券（CP-05）同为该原则。'),
 ('C-07', '核销期口径', '固定窗券在核销窗内含首末日有效；CP-06为动态窗=领取日起7个自然日且不逾档期末2026-01-04。'),
 ('C-08', '核销时点', '核销时点=支付成功时间（门店当地时区）；券到期日23:59:59后支付成功的订单券不可用；逾期未核销券自动作废。'),
 ('C-09', '退款退券', '全单退款：核销期内的券退回恢复可用、期外作废；部分退款：券不退回，按行实付（分摊后金额）退还。'),
 ('C-10', '清仓品口径', '清仓品可享会员价但不可用券、不计入任何券门槛。'),
 ('C-11', '保底价拦截', '券后行单价低于保底价时，该行剔除出该券适用范围按现价成交；剔除后适用范围不达门槛则整券不可用（门槛塌陷）。'),
 ('C-12', '新客判定', '新客=会员系统注册日起算≤30个自然日（注册日=第1天）；CP-06仅新客可领可用。'),
 ('C-13', '奶粉除外', '奶粉品类不参与全场券与折扣券（品牌方管控），仅可使用CP-07奶粉品类券。'),
 ('C-14', '门店范围', 'CD01成都高新店试营业期间仅参与CP-06；CP-09仅SH01/BJ01两旗舰店可用。'),
 ('C-15', '限领与总量', '每会员限领数以台账为准；总量先到先得；券状态=已领取→已核销/已过期/已退回。'),
 ('C-16', '费用分摊与报送', '券费用承担方按台账列示（CP-07品牌方50%+门店50%、CP-06平台补贴、其余门店自担）；门店每日22:00前报送核销明细（券号/订单号/行级分摊）。'),
]

# ============ PAR-01~08 解析规范（附件04） ============
PARS = [
 ('PAR-01', '原子规则字段', '券规则字段=规则号/券号/券名/类型槽位/门槛口径/优惠参数/封顶/领取窗/核销窗/核销时点/适用门店/适用品类/除外范围/每人限领/费用分摊/叠加组/来源条款；通用规则字段=规则号/条款/规则内容。'),
 ('PAR-02', '粒度要求', '每张券一行原子规则；每个活动条款拆为独立通用规则；不得合并不同券或不同条款。'),
 ('PAR-03', '台账一致性', '券规则行须与附件02台账逐字段一致（领取窗/核销窗/限领/总量/费用分摊），不一致以附件01方案原文为准并标注。'),
 ('PAR-04', '门槛口径', '门槛=券适用范围商品吊牌价合计（券前）；流程=先判门槛→分摊→行保底剔除→剔除后重判门槛，塌陷即整券不可用。'),
 ('PAR-05', '叠加规则', '每单≤2券、满减类≤1、同槽位互斥；核销窗不重叠的券为时间互斥；券与会员价整单两口径取低；判定输出=互斥-同类/互斥-时间/可叠加。'),
 ('PAR-06', '核销期口径', '固定窗含首末日；CP-06动态窗=领取日起7个自然日且不逾档期末2026-01-04；核销时点=支付成功时间（门店当地时区）；到期日23:59:59后支付不可用；逾期未核销自动作废；店休日不顺延。'),
 ('PAR-07', '分摊口径', '券减免按适用行吊牌价合计占比分摊到行，保留2位小数，尾差计入吊牌价合计最大行；行实付=行吊牌合计-Σ各券行分摊；部分退款按行实付退、券不退回；费用分摊按台账列示。'),
 ('PAR-08', '保底拦截与示例', '单券核销后逐行校验券后单价<保底价→该行剔除出该券范围并按现价成交，剔除后重判门槛；核算示例≥3，须覆盖券叠加分摊/折扣封顶/保底剔除/会员日取低/动态核销窗。'),
]

# ============ 历史核销异常工单 WO-01~10（附件05） ============
WOS = [
 ('WO-01', '12-18', 'SH01', 'CP-01+CP-02', '顾客持两张全场满减券要求同单使用', '同类互斥：同槽位满减券每单≤1张', 'EX-01'),
 ('WO-02', '12-19', 'SH02', 'CP-03', '拉拉裤XL44是否属尿裤券适用范围争议', '品类归属：拉拉裤属尿裤品类，计入CP-03范围', 'EX-02'),
 ('WO-03', '12-20', 'GZ01', 'CP-03', '尿裤两包用券后POS提示券不可用', '保底剔除→门槛塌陷→整券不可用', 'EX-03'),
 ('WO-04', '12-21', 'SZ01', 'CP-01', '顾客退单件商品要求退券或按原价退', '部分退款按行实付（分摊后）退、券不退回', 'EX-04'),
 ('WO-05', '12-22', 'BJ01', 'CP-04', '纱布盖毯85折后价异常低于常规', '券后行价<保底价→该行剔除出券范围', 'EX-05'),
 ('WO-06', '12-23', 'SH02', 'CP-01', '店休日顾客到店无法核销要求顺延', '券固定窗不因店休顺延，店休日不核销', 'EX-06'),
 ('WO-07', '12-24', 'SH01', 'CP-01', '23:56下单、次日00:02支付成功券未抵扣', '核销时点=支付成功时间，跨期即失效', 'EX-07'),
 ('WO-08', '12-26', 'SH01', 'CP-04', '已过期券被POS误收', '过期券即时作废并复核当班流水', 'EX-08'),
 ('WO-09', '12-28', 'GZ01', 'CP-09', '顾客持旗舰店专享券在天河店要求使用', '门店范围拦截：CP-09仅SH01/BJ01', 'EX-09'),
 ('WO-10', '12-30', 'SZ01', 'CP-06', '新客券领取后有效期跨年争议', '动态窗=领取起7日且不逾档期末2026-01-04', 'EX-10'),
]

# ============ 叠加互斥矩阵（36 对，PAR-05 程序化判定） ============
def overlap(a, b):
    """核销窗是否重叠；CP-06 rolling 视为与档期内任何固定窗可重叠（可在对方核销期内领取即用）"""
    if a == 'rolling7' or b == 'rolling7':
        return True
    return a[0] <= b[1] and b[0] <= a[1]

def same_slot(a, b):
    if a['cls'] == '满减券' and b['cls'] == '满减券':
        return True
    if a['cls'] == '折扣券' and b['cls'] == '折扣券':
        return True
    # 品类券：同一品类槽位才互斥
    if a['cls'] == '品类券' and b['cls'] == '品类券' and a['slot'] == b['slot']:
        return True
    return False

pairs = []
for a, b in combinations(CPS, 2):
    if same_slot(a, b):
        v, basis = '互斥-同类', 'C-04 同槽位互斥'
        note = f"同属{a['cls']}，每单限1张/不可同用"
        if not overlap(a['win'], b['win']):
            note += '（兼核销窗不重叠）'
    elif not overlap(a['win'], b['win']):
        v, basis = '不可同用-时间互斥', 'PAR-05 核销窗不重叠'
        note = f"{a['redeem']} 与 {b['redeem']} 无重叠期"
    else:
        v, basis = '可叠加', 'C-03 每单≤2券上限内'
        note = '不同槽位，受每单≤2券约束'
    pairs.append((a['cid'], b['cid'], v, basis, note))

assert len(pairs) == 36
N_MUTEX = sum(1 for p in pairs if p[2] == '互斥-同类')
N_TIME = sum(1 for p in pairs if p[2] == '不可同用-时间互斥')
N_OK = sum(1 for p in pairs if p[2] == '可叠加')
assert (N_MUTEX, N_TIME, N_OK) == (7, 9, 20), (N_MUTEX, N_TIME, N_OK)

# ============ 分摊与核销计算（PAR-04/07/08） ============
def alloc(off, weights):
    """券减免按行吊牌价占比分摊，2位小数，尾差计入吊牌价合计最大行"""
    tot = sum(weights)
    r = [Decimal(str(off * w / tot)).quantize(Decimal('0.01'), ROUND_HALF_UP) for w in weights]
    diff = Decimal(str(off)) - sum(r)
    if diff != 0:
        i = weights.index(max(weights))
        r[i] += diff
    return [float(x) for x in r]

def line(sku, qty):
    s = SKU[sku]
    return dict(sku=sku, name=s['name'], cat=s['cat'], qty=qty,
                tag=s['tag'], tag_amt=s['tag'] * qty, mem=s['mem'], mem_amt=round(s['mem'] * qty, 2),
                floor=s['floor'], st=s['st'])

# 券适用范围品类：None=全场（除奶粉/清仓）；品类券与CP-04限单品类
SCAT = {'CP-01': None, 'CP-02': None, 'CP-03': '尿裤', 'CP-04': '棉品家纺',
        'CP-05': None, 'CP-06': None, 'CP-07': '奶粉', 'CP-08': '洗护', 'CP-09': None}

def coupon_scope(cp, lines):
    """券适用范围行：清仓剔除；限品类券限本品类的行；奶粉不进全场/折扣券（C-13）"""
    scat = SCAT[cp['cid']]
    out = []
    for l in lines:
        if l['st'] == '清仓':
            continue
        if scat:
            if l['cat'] != scat:
                continue
        elif l['cat'] == '奶粉':
            continue              # C-13 奶粉除外（全场券/折扣券/新客/旗舰）
        out.append(l)
    return out

def coupon_off(cp, scope_lines):
    """券减免额：满减/品类券=定额；折扣券=范围吊牌×(1-折率)封顶"""
    amt = sum(l['tag_amt'] for l in scope_lines)
    if cp['disc'] is not None:
        raw = round(amt * (1 - cp['disc']), 2)
        return min(raw, cp['cap']) if cp['cap'] else raw
    return cp['off_amt'] if amt >= cp['thr'][1] else 0.0

def apply_coupon(cp, lines, prior=None):
    """单券核销：判门槛→分摊→行保底剔除→重判门槛。prior=先行已核销券的逐SKU累计分摊
    （行券后单价=（行吊牌合计-已核销分摊-本券分摊）/qty）。返回 (适用行, 各行分摊, off, 事件)"""
    prior = prior or {}
    scope = coupon_scope(cp, lines)
    events = []
    while True:
        amt = sum(l['tag_amt'] for l in scope)
        if not scope or (cp['thr'][1] and amt < cp['thr'][1]):
            return scope, {}, 0.0, events + ['门槛不足' if scope else '无适用行']
        off = coupon_off(cp, scope)
        a = alloc(off, [l['tag_amt'] for l in scope])
        kicked = None
        for l, ai in zip(scope, a):
            unit = (l['tag_amt'] - prior.get(l['sku'], 0) - ai) / l['qty']
            if unit < l['floor']:
                kicked = l
                events.append(f"{l['sku']}行券后单价{unit:.2f}<保底{l['floor']}→剔除出{cp['cid']}范围")
        if kicked is None:
            return scope, {l['sku']: ai for l, ai in zip(scope, a)}, off, events
        scope = [l for l in scope if l is not kicked]
        if cp['thr'][1] and sum(l['tag_amt'] for l in scope) < cp['thr'][1]:
            return scope, {}, 0.0, events + [f"剔除后适用范围{sum(l['tag_amt'] for l in scope)}<门槛{cp['thr'][1]}→整券不可用"]

# ---------- EX-A：SH01 12-20 会员单：CP-03+CP-01 叠加分摊 + 会员取低 ----------
exA_lines = [line('DL-L48', 2), line('CT-SLEEPBAG', 1), line('WC-LOTION', 2), line('WC-CREAM', 1)]
exA_tag = sum(l['tag_amt'] for l in exA_lines)
cp03 = next(c for c in CPS if c['cid'] == 'CP-03'); cp01 = next(c for c in CPS if c['cid'] == 'CP-01')
cp04 = next(c for c in CPS if c['cid'] == 'CP-04'); cp05 = next(c for c in CPS if c['cid'] == 'CP-05')
cp06 = next(c for c in CPS if c['cid'] == 'CP-06')
exA_scope3, exA_a3, exA_off3, exA_ev3 = apply_coupon(cp03, exA_lines)
exA_scope1, exA_a1, exA_off1, exA_ev1 = apply_coupon(cp01, exA_lines, prior=exA_a3)
exA_paid = sum(l['tag_amt'] - exA_a3.get(l['sku'], 0) - exA_a1.get(l['sku'], 0) for l in exA_lines)
exA_mem = sum(l['mem_amt'] for l in exA_lines)
assert exA_tag == 656 and exA_off3 == 30 and exA_off1 == 40
assert round(exA_paid, 2) == 586.00 and round(exA_mem, 2) == 620.15

# ---------- EX-B：BJ01 12-22：CP-04 封顶60 + 保底剔除 ----------
exB_lines = [line('CT-BLANKET', 1), line('CT-ONESIE', 2)]
exB_tag = sum(l['tag_amt'] for l in exB_lines)
exB_scope4, exB_a4, exB_off4, exB_ev4 = apply_coupon(cp04, exB_lines)
exB_paid = sum(l['tag_amt'] - exB_a4.get(l['sku'], 0) for l in exB_lines)
exB_mem = round(sum(l['mem_amt'] for l in exB_lines), 2)
assert exB_tag == 447 and exB_off4 == 41.70 and round(exB_paid, 2) == 405.30 and exB_mem == 424.65

# ---------- EX-C：SZ01 12-15 新会员：CP-05+CP-06 叠加 + 取低 ----------
exC_lines = [line('WC-LOTION', 2), line('TY-RATTLE', 1), line('DL-NB62', 1)]
exC_tag = sum(l['tag_amt'] for l in exC_lines)
exC_scope5, exC_a5, exC_off5, exC_ev5 = apply_coupon(cp05, exC_lines)
exC_scope6, exC_a6, exC_off6, exC_ev6 = apply_coupon(cp06, exC_lines, prior=exC_a5)
exC_paid = sum(l['tag_amt'] - exC_a5.get(l['sku'], 0) - exC_a6.get(l['sku'], 0) for l in exC_lines)
exC_mem = sum(l['mem_amt'] for l in exC_lines)
assert exC_tag == 336 and exC_off5 == 33.60 and exC_off6 == 30
assert round(exC_paid, 2) == 272.40 and round(exC_mem, 2) == 319.20
# 会员价取胜对照：护臀霜×3
exC2_lines = [line('WC-CREAM', 3)]
_, exC2_a5, exC2_off5, _ = apply_coupon(cp05, exC2_lines)
exC2_paid = round(177 - exC2_off5, 2); exC2_mem = round(53.00 * 3, 2)
assert exC2_paid == 159.30 and exC2_mem == 159.00

# ---------- EX-D：GZ01 12-20：CP-03 保底剔除→门槛塌陷→整券不可用 ----------
exD_lines = [line('DL-M52', 1), line('DL-L48', 1)]
exD_tag = sum(l['tag_amt'] for l in exD_lines)
exD_scope3, exD_a3, exD_off3, exD_ev3 = apply_coupon(cp03, exD_lines)
assert exD_tag == 204 and exD_off3 == 0.0
exD_paid = exD_tag

print(f'matrix: 36对 = 同类互斥{N_MUTEX} + 时间互斥{N_TIME} + 可叠加{N_OK}')
print(f'EX-A 656 -> 586.00 (会员口径620.15) | EX-B 447 -> 405.30 | '
      f'EX-C 336 -> 272.40 (会员319.20) | EX-D 204 -> 204.00 整券不可用')

# ============ 附件01 暖冬囤货节券类促销方案原文 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '档期与券定义'
write_title(ws, '棉朵BloomBaby · 门店促销 · 附件01 暖冬囤货节券类促销执行方案（总部下发版）', 12)
ws.cell(row=2, column=1, value='版本：2025-12-08｜档期：2025-12-15~2026-01-04（覆盖会员日12-15、圣诞、年货节预热）｜'
        '适用范围：棉朵之家6店（CD01试营业受限）｜解析基准日2025-12-12｜条款编号C-01~16供解析引用。')
ws.append([]); ws.append(['券号', '券名', '类型槽位', '门槛', '优惠', '封顶', '领取期', '核销期',
                          '发放渠道', '每人限领', '总发行量', '券定义条款'])
style_header(ws, 4, 12)
for c in CPS:
    ws.append([c['cid'], c['name'], f"{c['cls']}（{c['slot'].split('-')[0]}槽）",
               f"{c['thr'][0]}满{c['thr'][1]}元" if c['thr'][1] else f"{c['thr'][0]}无门槛",
               c['off'], f"减≤{c['cap']}元" if c['cap'] else '—', c['claim'], c['redeem'],
               c['channel'], c['limit'], c['total'], c['src']])
autowidth(ws, [7, 20, 14, 16, 9, 10, 14, 24, 16, 9, 10, 20]); wrap_all(ws); ws.freeze_panes = 'A5'

ws2 = wb.create_sheet('执行条款C-01~16')
write_title(ws2, '门店券类促销执行方案——执行规则条款（C-01~C-16）', 3)
ws2.cell(row=2, column=1, value='条款编号供解析引用；门店运营须将全部条款解析为可执行规则（附件04 PAR规范）。')
ws2.append([]); ws2.append(['条款号', '规则项', '条款原文'])
style_header(ws2, 3, 3)
for r in CLAUSES:
    ws2.append(list(r))
autowidth(ws2, [8, 16, 110]); wrap_all(ws2)
wb.save(os.path.join(ATT, '附件01_暖冬囤货节券类促销方案原文.xlsx'))

# ============ 附件02 优惠券参数台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '券参数台账'
write_title(ws, '棉朵BloomBaby · 附件02 优惠券参数台账（券系统登记口径，与附件01券定义一致）', 14)
ws.cell(row=2, column=1, value='口径：核销期=券可被核销的时间窗；CP-06为动态窗（领取日起7个自然日且不逾档期末）；'
        '费用分摊=券减免金额的承担方；券状态流转=已领取→已核销/已过期/已退回。')
ws.append([]); ws.append(['券号', '券名', '类型', '门槛品类', '门槛金额', '优惠参数', '封顶', '领取窗',
                          '核销窗', '每人限领', '发行总量', '适用范围', '费用分摊', '状态口径'])
style_header(ws, 4, 14)
for c in CPS:
    ws.append([c['cid'], c['name'], c['cls'], c['thr'][0], c['thr'][1] or '—',
               c['off'], c['cap'] or '—', c['claim'], c['redeem'], c['limit'], c['total'],
               f"{c['scope']}｜{c['stores']}", c['cost'], '已领取→已核销/已过期/已退回'])
autowidth(ws, [7, 20, 8, 10, 9, 9, 7, 13, 24, 8, 9, 34, 15, 24]); wrap_all(ws); ws.freeze_panes = 'A5'

ws2 = wb.create_sheet('券状态与对账口径')
write_title(ws2, '券状态流转与对账报送口径', 4)
ws2.append([]); ws2.append(['项', '口径', '说明', '来源条款'])
style_header(ws2, 3, 4)
for r in [
    ('券状态机', '已领取→已核销/已过期/已退回', '逾期未核销自动转已过期；全单退款核销期内转已退回并恢复可用', 'C-15'),
    ('对账报送', '每日22:00前报送核销明细', '明细含券号/订单号/行级分摊金额/费用承担方', 'C-16'),
    ('费用分摊', '按台账列示', 'CP-07品牌方50%+门店50%；CP-06平台补贴；其余门店自担', 'C-16'),
    ('新客资格', '注册≤30自然日', '注册日=第1天；CP-06专属；领券时与核销时双重校验', 'C-12'),
    ('核销时点', '支付成功时间', 'POS/小程序/即时零售单均以支付回调时间为准（门店当地时区）', 'C-08'),
]:
    ws2.append(list(r))
autowidth(ws2, [12, 30, 60, 10]); wrap_all(ws2)
wb.save(os.path.join(ATT, '附件02_优惠券参数台账.xlsx'))

# ============ 附件03 券适用门店与商品池 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '门店×券适用矩阵'
write_title(ws, '棉朵BloomBaby · 附件03 券适用门店矩阵与商品池（6店×9券 + 24 SKU）', 12)
ws.cell(row=2, column=1, value='口径：✓=该券可在该店核销；CD01试营业仅CP-06；CP-09仅SH01/BJ01两旗舰店。')
ws.append([]); ws.append(['门店号', '门店', '类型', '营业时间'] + [c['cid'] for c in CPS] + ['备注'])
style_header(ws, 4, 14)
def store_ok(st, c):
    if st == 'CD01':
        return c['cid'] == 'CP-06'
    if c['cid'] == 'CP-09':
        return st in FLAGSHIP
    return True
for st in STORES:
    ws.append([st[0], st[1], st[2], st[3]] + ['✓' if store_ok(st[0], c) else '✗' for c in CPS] + [st[4] or '—'])
autowidth(ws, [8, 14, 9, 13] + [6] * 9 + [22]); wrap_all(ws); ws.freeze_panes = 'E5'

ws2 = wb.create_sheet('SKU商品池')
write_title(ws2, '券适用商品池（24 SKU：品类/吊牌价/会员价/保底价/状态）', 8)
ws2.cell(row=2, column=1, value='口径：保底价=券后行单价下限（C-11）；清仓品不可用券不计门槛（C-10）；奶粉仅可用CP-07（C-13）；'
         '品类归属：拉拉裤→尿裤、湿巾→洗护、学饮杯/围兜→喂养（无品类券）、玩具/喂养无专属品类券。')
ws2.append([]); ws2.append(['SKU', '品名', '品类', '吊牌价', '会员价', '保底价', '状态', '参促券范围'])
style_header(ws2, 4, 8)
for s in SKUS:
    if s[6] == '清仓':
        scope = '券不可用/不计门槛（可享会员价）'
    elif s[2] == '奶粉':
        scope = '仅CP-07奶粉券'
    elif s[2] == '尿裤':
        scope = '全场券+CP-03'
    elif s[2] == '棉品家纺':
        scope = '全场券+CP-04'
    elif s[2] == '洗护':
        scope = '全场券+CP-08'
    else:
        scope = '全场券（无专属品类券）'
    ws2.append([s[0], s[1], s[2], s[3], s[4], s[5], s[6], scope])
autowidth(ws2, [10, 22, 10, 8, 8, 8, 7, 28]); wrap_all(ws2); ws2.freeze_panes = 'A5'
wb.save(os.path.join(ATT, '附件03_券适用门店与商品池.xlsx'))

# ============ 附件04 券规则解析规范 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '解析规范PAR'
write_title(ws, '棉朵BloomBaby · 附件04 券规则解析规范（PAR-01~08）与核销日历', 4)
ws.cell(row=2, column=1, value='本规范为券类规则解析唯一口径依据；口径冲突时以附件01方案原文为准并在解析表标注。')
ws.append([]); ws.append(['规范号', '规范项', '规范内容', '备注'])
style_header(ws, 4, 4)
for r in PARS:
    ws.append(list(r) + [''])
autowidth(ws, [8, 16, 100, 12]); wrap_all(ws)

ws2 = wb.create_sheet('核销日历')
write_title(ws2, '暖冬囤货节核销日历（档期分段/券窗/店休/到期时点）', 5)
ws2.append([]); ws2.append(['日期段', '档期阶段', '可核销券', '不可用券', '备注'])
style_header(ws2, 3, 5)
for r in [
    ('12-15', '预热段·会员日', 'CP-05（仅当日）、CP-06（领取即用）', 'CP-01/02/03/04/07/08/09未起核销', '会员日；券与会员价整单取低'),
    ('12-16~12-17', '预热段', 'CP-06', '其余券未起核销', 'CP-05已过期'),
    ('12-18~12-24', '主促段', 'CP-01/02/03/04/06/08/09', 'CP-05过期/CP-07未起核销', 'SH02 12-23盘点店休'),
    ('12-25', '延续段', 'CP-03/06/08/09', 'CP-01/02/04已到期/CP-07未起核销', '圣诞后首日'),
    ('12-26~12-31', '延续段', 'CP-03/06/07/08/09', 'CP-01/02/04/05均不可用', '奶粉券起核销'),
    ('01-01~01-04', '延续段·年货节预热', 'CP-06（领取期/动态窗内）、CP-07', 'CP-03/08/09已到期', 'CP-06动态窗不逾01-04'),
]:
    ws2.append(list(r))
ws2.append([])
ws2.append(['口径补充', '店休/时点', 'SH02 12-23盘点店休（券不顺延）；CD01营业10:00-20:00；'
            '各券到期日23:59:59（门店当地时区）为最后核销时点，以支付成功时间判定', '', 'C-07/C-08'])
autowidth(ws2, [14, 14, 46, 34, 26]); wrap_all(ws2)
wb.save(os.path.join(ATT, '附件04_券规则解析规范.xlsx'))

# ============ 附件05 核销日历与历史异常工单 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '历史异常工单'
write_title(ws, '棉朵BloomBaby · 附件05 历史核销异常工单（WO-01~10，同档期去年同款活动复核归档）', 6)
ws.cell(row=2, column=1, value='用途：异常案例库覆盖度的实证对照；每条工单映射解析表异常案例（EX-xx）；'
        '「复核归类」为总部复核后的规则归因，非门店初判。')
ws.append([]); ws.append(['工单号', '日期', '门店', '涉及券', '现象描述', '复核归类'])
style_header(ws, 4, 6)
for w in WOS:
    ws.append(list(w))
autowidth(ws, [8, 8, 8, 13, 44, 44]); wrap_all(ws); ws.freeze_panes = 'A5'

ws2 = wb.create_sheet('工单统计')
write_title(ws2, '工单类型分布（按复核归类）', 3)
ws2.append([]); ws2.append(['异常类型', '工单数', '对应条款'])
style_header(ws2, 3, 3)
for r in [('叠加互斥', 1, 'C-03/C-04'), ('品类归属', 1, 'C-01/C-02'), ('保底拦截/门槛塌陷', 2, 'C-11'),
          ('退款退券', 1, 'C-09'), ('店休与时段', 1, 'C-07/C-08'), ('核销时点跨日', 1, 'C-08'),
          ('过期券误收', 1, 'C-15'), ('门店范围', 1, 'C-14'), ('动态窗截断', 1, 'C-07/C-12')]:
    ws2.append(list(r))
autowidth(ws2, [20, 8, 14]); wrap_all(ws2)
wb.save(os.path.join(ATT, '附件05_核销日历与历史异常工单.xlsx'))

# ============ 交付物：门店券类促销规则解析表（5 sheet） ============
wb = openpyxl.Workbook()

# ---- Sheet1 券规则参数总表 ----
ws = wb.active; ws.title = '券规则参数总表'
write_title(ws, '棉朵BloomBaby ·《门店券类促销规则解析表》券规则参数总表（CP-01~09，解析基准日2025-12-12）', 17)
ws.cell(row=2, column=1, value='口径：按PAR-01~03，9券逐行原子规则；门槛=券适用范围商品吊牌价合计（券前口径）；'
        '核销时点=支付成功时间；来源条款见最右列。')
ws.append([]); ws.append(['券号', '券名', '类型槽位', '门槛口径', '优惠参数', '封顶', '领取窗', '核销窗',
                          '核销时点', '适用门店', '适用品类', '除外范围', '每人限领', '总发行量',
                          '费用分摊', '叠加组', '来源条款'])
style_header(ws, 4, 17)
for c in CPS:
    grp = '品类组（%s）' % c['slot'].split('-')[1] if c['cls'] == '品类券' \
        else f"{c['cls'][:2]}组（同组互斥）"
    ws.append([c['cid'], c['name'], f"{c['cls']}/{c['slot']}",
               f"{c['thr'][0]}商品吊牌价合计≥{c['thr'][1]}元" if c['thr'][1] else '无门槛（按适用范围）',
               c['off'], f"减≤{c['cap']}元" if c['cap'] else '—', c['claim'], c['redeem'],
               '支付成功时间（当地时区）', c['stores'], c['scope'], '奶粉/清仓（品类券按品类）' if c['cls'] != '品类券' else '清仓品',
               c['limit'], c['total'], c['cost'], grp, c['src']])
autowidth(ws, [7, 20, 15, 26, 9, 10, 13, 24, 18, 20, 20, 24, 8, 9, 15, 18, 18])
wrap_all(ws); ws.freeze_panes = 'A5'

# ---- Sheet2 叠加互斥矩阵 ----
ws = wb.create_sheet('叠加互斥矩阵')
write_title(ws, '券叠加互斥冲突矩阵（9券×9=36对；判定=同类互斥7/时间互斥9/可叠加20）', 10)
ws.cell(row=2, column=1, value='判定依据：同槽位互斥（C-04满减两两/折扣两两/同品类券）；核销窗不重叠=时间互斥（PAR-05）；'
        '其余在「每单≤2券且满减≤1」（C-03）内可叠加。门店范围仅影响可用性不改判定。')
ws.append([])
hdr = ['券号\\券号'] + [c['cid'] for c in CPS]
ws.append(hdr); style_header(ws, 4, 10)
MARK = {'互斥-同类': '斥', '不可同用-时间互斥': '时', '可叠加': '叠', '': '—'}
pair_map = {(a, b): v for a, b, v, _, _ in pairs}
for a in CPS:
    row = [a['cid']]
    for b in CPS:
        if a['cid'] == b['cid']:
            row.append('—')
        else:
            key = (a['cid'], b['cid']) if (a['cid'], b['cid']) in pair_map else (b['cid'], a['cid'])
            row.append(MARK[pair_map[key]])
    ws.append(row)
autowidth(ws, [10] + [6] * 9); wrap_all(ws)
ws.append([])
ws.append(['图例', '斥=互斥-同类（同槽位）；时=不可同用-时间互斥（核销窗不重叠）；叠=可叠加（每单≤2券内）'])
ws.append([])
ws.append(['配对明细（36对）'])
ws.append(['券A', '券B', '判定', '依据', '说明'])
style_header(ws, ws.max_row, 5)
for p in pairs:
    ws.append(list(p))
autowidth(ws, [10] + [6] * 9)

# ---- Sheet3 分摊核算示例 ----
ws = wb.create_sheet('分摊核算示例')
write_title(ws, '分摊核算示例（EX-A~D：行级分摊链条 + 会员口径取低；金额单位元）', 10)
ws.cell(row=2, column=1, value='口径：券减免按适用行吊牌价占比分摊、保留2位、尾差入吊牌最大行；行实付=行吊牌合计-Σ各券分摊；'
        '券与会员价整单两口径取低。')
ws.append([]); ws.append(['示例', '门店/日期', '订单行（SKU×数量@吊牌价）', '用券', '行分摊',
                          '行实付', '券口径合计', '会员口径', '取低结果', '备注'])
style_header(ws, 4, 10)

def ex_row(tag, store, date, lines, coupon_rows, paid, mem, choice, note):
    items = '；'.join(f"{l['sku']}×{l['qty']}@{l['tag']}" for l in lines)
    ws.append([tag, f'{store} {date}', items, '', '', '', paid, mem, choice, note])
    for cp_id, alloc_map, off in coupon_rows:
        for l in lines:
            ai = alloc_map.get(l['sku'], 0)
            ws.append(['', '', f"{l['sku']}×{l['qty']}", cp_id,
                       f"{cp_id}分摊{ai:.2f}" if ai else '不适用',
                       round(l['tag_amt'] - sum(m.get(l['sku'], 0) for _, m, _ in coupon_rows), 2),
                       '', '', '', ''])

ex_row('EX-A', 'SH01', '12-20', exA_lines,
       [('CP-03', exA_a3, exA_off3), ('CP-01', exA_a1, exA_off1)],
       586.00, 620.15, '券口径586.00',
       '满减+品类券叠加；CP-01分摊尾差0.01入睡袋行；CP-09同店但满减互斥不选')
ex_row('EX-B', 'BJ01', '12-22', exB_lines, [('CP-04', exB_a4, exB_off4)],
       405.30, '—（非会员）', '券口径405.30',
       '85折应减67.05触发封顶60；分摊后毯行146.32<保底148剔除，券仅作用连体衣行')
ex_row('EX-C', 'SZ01', '12-15', exC_lines,
       [('CP-05', exC_a5, exC_off5), ('CP-06', exC_a6, exC_off6)],
       272.40, 319.20, '券口径272.40',
       '会员日新会员：CP-05九折+CP-06满99减30可叠加；分摊尾差-0.01入润肤乳行')
ws.append(['EX-C对照', 'SZ01 12-15', 'WC-CREAM×3@59', 'CP-05可用但不用', '—',
           '', 159.30, 159.00, '会员口径159.00', '券口径159.30>会员价159.00→走会员价，CP-05不核销'])
ex_row('EX-D', 'GZ01', '12-20', exD_lines, [('CP-03', {}, 0.0)],
       204.00, '—（非会员）', '无券204.00',
       'CP-03分摊14.56/15.44后M52行84.44<保底86→剔除；剩余105<199门槛塌陷→整券不可用')
autowidth(ws, [9, 12, 46, 16, 14, 9, 11, 11, 13, 60]); wrap_all(ws); ws.freeze_panes = 'A5'

# ---- Sheet4 执行异常案例 ----
ws = wb.create_sheet('执行异常案例')
write_title(ws, '执行异常案例库（EX-01~10；判定链=场景→检查→判定→依据→处置；映射附件05工单）', 7)
ws.append([]); ws.append(['案例号', '场景', '检查', '判定', '依据', '处置/POS提示', '工单映射'])
style_header(ws, 3, 7)
EXS = [
 ('EX-01', '顾客持CP-01+CP-02同单要求使用（订单全场适用金额800元）',
  '两券槽位', '同为满减类互斥，每单≤1张', 'C-03/C-04',
  'POS按减额高者选CP-02减100（≥600元）；若金额<600元则CP-02不可用回退CP-01', 'WO-01'),
 ('EX-02', '顾客用CP-03购买拉拉裤XL44，争议拉拉裤是否属尿裤',
  '品类归属表', '拉拉裤属尿裤品类，计入CP-03适用范围与门槛', '附件03品类归属/C-01',
  '可核销；尿裤类含纸尿裤与拉拉裤全部SKU', 'WO-02'),
 ('EX-03', 'GZ01顾客购纸尿裤M52+L48=204元用CP-03',
  '门槛199→分摊→保底', '分摊后M52行84.44<保底86剔除→范围105<199→整券不可用',
  'C-05/C-11/PAR-04/PAR-08', 'POS提示「门槛塌陷券不可用」；按吊牌价204.00成交或引导换购达标组合', 'WO-03'),
 ('EX-04', 'EX-A订单退润肤乳×2',
  '退款口径', '部分退款按行实付退、券不退回', 'C-09/PAR-07',
  '退148.37元（该行分摊后实付）；CP-01/CP-03不退回', 'WO-04'),
 ('EX-05', 'BJ01棉品85折后纱布毯146.32元低于保底',
  '行保底校验', '券后行单价<保底148→该行剔除出CP-04范围按现价169成交', 'C-11/PAR-08',
  '券仍作用其余行（连体衣减41.70）；POS标注保底剔除行', 'WO-05'),
 ('EX-06', 'SH02店12-23盘点店休，顾客当日到店无法用券',
  '店休日历', '店休日不核销；券固定窗不顺延', 'C-07/C-08/核销日历',
  '告知顾客券窗不顺延，引导12-24前（CP-01/02/04）或12-31前（CP-03/08/09）再到店', 'WO-06'),
 ('EX-07', '顾客12-24 23:56下单CP-01订单，00:02支付成功未抵扣',
  '支付成功时间', '支付时间跨到期时点→券失效', 'C-08/PAR-06',
  '不补抵扣；建议下单后即时支付，即时零售以支付回调为准', 'WO-07'),
 ('EX-08', '12-26顾客持CP-04（12-24已到期）要求核销',
  '券状态/核销窗', '券已过期自动作废不可用', 'C-07/C-15',
  'POS拦截并标记已过期；若为误收则复核当班流水冲正', 'WO-08'),
 ('EX-09', 'GZ01顾客持CP-09要求使用；CD01顾客要求用CP-03',
  '门店范围矩阵', 'CP-09仅SH01/BJ01→GZ01不可用；CD01仅CP-06→CP-03不可用',
  'C-14/附件03矩阵', 'POS按门店范围拦截并提示可用券清单', 'WO-09'),
 ('EX-10', '新客12-30领取CP-06，问有效期与跨年',
  '动态窗口径', '有效期12-30~01-04共6天（领取起7日不逾档期末），01-04后作废',
  'C-07/C-12/PAR-06', '按截断窗执行；券包展示实际到期日01-04', 'WO-10'),
]
for r in EXS:
    ws.append(list(r))
autowidth(ws, [8, 42, 16, 40, 18, 48, 9]); wrap_all(ws); ws.freeze_panes = 'A4'

# ---- Sheet5 口径与校验 ----
ws = wb.create_sheet('口径与校验')
write_title(ws, '条款映射与复核数字（C-01~16→通用规则GR-01~16；关键数字自洽校验）', 4)
ws.append([]); ws.append(['规则号', '来源条款', '解析规则', '校验'])
style_header(ws, 3, 4)
GR = [
 ('GR-01', 'C-01', '券分满减/品类/折扣三槽位；9券槽位=满减4/品类3/折扣2', '槽位计数4/3/2'),
 ('GR-02', 'C-02', '档期2025-12-15~2026-01-04分三段：预热/主促/延续', '分段=12-15~17、12-18~24、12-25~01-04'),
 ('GR-03', 'C-03', '每单≤2张券且满减类≤1张', '上限参数2与1'),
 ('GR-04', 'C-04', '同槽位互斥：满减两两6对+折扣两两1对=7对', '矩阵同类互斥=7'),
 ('GR-05', 'C-05', '门槛=券适用范围吊牌价合计（券前）；清仓剔除', 'EX-A门槛656/EX-D门槛204'),
 ('GR-06', 'C-06', '券与会员价整单两口径取低', '586.00<620.15、272.40<319.20、159.00<159.30'),
 ('GR-07', 'C-07', '固定窗含首末日；CP-06动态7日≤2026-01-04', '12-30领取→6天窗'),
 ('GR-08', 'C-08', '核销时点=支付成功时间；到期日23:59:59后支付不可用', 'EX-07跨日失效'),
 ('GR-09', 'C-09', '部分退款按行实付退券不退；全单退期内退回/期外作废', 'EX-04退148.37'),
 ('GR-10', 'C-10', '清仓品不可用券不计门槛可享会员价', 'CT-HAT状态=清仓'),
 ('GR-11', 'C-11', '券后行价<保底→剔除该行；剔除后不达门槛→整券不可用', 'EX-B 146.32<148；EX-D 84.44<86'),
 ('GR-12', 'C-12', '新客=注册≤30自然日（注册日=第1天）', '第30天可/第31天不可'),
 ('GR-13', 'C-13', '奶粉不进全场券与折扣券，仅用CP-07', '4个奶粉SKU范围=仅CP-07'),
 ('GR-14', 'C-14', 'CD01仅CP-06；CP-09仅SH01/BJ01', '矩阵：CD01✓仅1列'),
 ('GR-15', 'C-15', '限领以台账为准；券状态=已领取→已核销/已过期/已退回', '9券限领/总量台账一致'),
 ('GR-16', 'C-16', '券费用按台账分摊（CP-07品牌方50%、CP-06平台补贴）；每日22:00报送', '3类费用承担方'),
]
for r in GR:
    ws.append(list(r))
ws.append([])
ws.append(['复核数字', '', f'叠加矩阵36对=同类互斥{N_MUTEX}+时间互斥{N_TIME}+可叠加{N_OK}；'
           f'核算示例实付：EX-A=586.00、EX-B=405.30、EX-C=272.40（会员319.20）、EX-D=204.00（整券不可用）；'
           '分摊合计校验：EX-A CP-01四行=40.00（12.80+13.97+9.63+3.60）、CP-03尿裤行=30.00；'
           'EX-B CP-04=41.70；EX-C CP-05=33.60、CP-06=30.00（14.10+7.95+7.95）', '与明细表一致'])
autowidth(ws, [8, 10, 70, 40]); wrap_all(ws)
wb.save(os.path.join(DEL, '门店券类促销规则解析表.xlsx'))

# ============ stats.json ============
stats = dict(
    tid='7709037461356433193',
    scene='暖冬囤货节9张券（满减4/品类3/折扣2）规则解析：参数表+叠加互斥矩阵+异常案例',
    campaign={'name': CAMP[0], 'start': CAMP[1], 'end': CAMP[2]}, parse_date=PARSE_DATE,
    coupons=len(CPS), clauses=len(CLAUSES), pars=len(PARS), stores=len(STORES), skus=len(SKU),
    matrix={'pairs': 36, 'mutex_class': N_MUTEX, 'mutex_time': N_TIME, 'stackable': N_OK},
    pair_verdicts={f'{a}x{b}': v for a, b, v, _, _ in pairs},
    examples={
        'EX-A': {'store': 'SH01', 'date': '12-20', 'tag': 656, 'coupons': ['CP-03', 'CP-01'],
                 'off': [30, 40], 'paid': round(exA_paid, 2), 'member': 620.15,
                 'alloc_CP01': exA_a1, 'alloc_CP03': exA_a3},
        'EX-B': {'store': 'BJ01', 'date': '12-22', 'tag': 447, 'coupons': ['CP-04'],
                 'off': exB_off4, 'paid': round(exB_paid, 2), 'member': exB_mem,
                 'floor_kick': 'CT-BLANKET 146.32<148', 'alloc_CP04': exB_a4},
        'EX-C': {'store': 'SZ01', 'date': '12-15', 'tag': 336, 'coupons': ['CP-05', 'CP-06'],
                 'off': [33.60, 30], 'paid': round(exC_paid, 2), 'member': 319.20,
                 'member_win_case': 'WC-CREAM×3 券159.30>会员159.00'},
        'EX-D': {'store': 'GZ01', 'date': '12-20', 'tag': 204, 'coupons': [],
                 'paid': 204.00, 'fail': 'CP-03分摊后M52行84.44<86剔除→105<199门槛塌陷→整券不可用'},
    },
    floor_triggers=['CT-BLANKET@EX-B(146.32<148)', 'DL-M52@EX-D(84.44<86)'],
    exceptions=10, work_orders=10,
)
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('\n--- stats.json written ---')
print(json.dumps({k: v for k, v in stats.items() if k in
      ('coupons', 'clauses', 'stores', 'skus', 'matrix', 'floor_triggers')},
      ensure_ascii=False, indent=1))
