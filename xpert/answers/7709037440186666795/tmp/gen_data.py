#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037440186666795 检验业务控制执行（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby内部审计部 2025-Q4 采购三单匹配控制执行测试（任务编号AUD-2025-PUR-05，基准日2026-01-15）
#   CTRL-PUR-01 采购三单匹配控制（金额一致性+品类数量+发票要素，TDR=10%）
#   CTRL-PUR-02 采购付款分级授权控制（PO审批链+付款审批链完整性，TDR=5%）
# 总体：PO台账128行剔除作废5/红冲3 → 有效120；分层 S1≥10万(10全查)/S2[3万,10万)(45,k=3,p=3→15)/S3<3万(65,k=3,p=3→21) → n=46
# 偏差设计：PUR-01偏差样本3(M1金额+税率/M2金额/Q1数量+金额联动)→6.52%≤10%→基本有效；
#           PUR-02偏差样本6(A1缺总经理/A2不相容/A3缺财务经理/A4缺财务总监/A5缺会计复核/A6级别不足)→13.04%>5%→无效；
#           边界无偏差样本2(B1金额差¥100在容差内/B2数量差+2.0%临界)。
# 自包含：PO/验收/发票/名册全部内联生成；样式复用 tmp/package_template/xlsx_common.py
import json, os, sys, math, datetime as dt
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

# ================= 常量与口径 =================
TASK_NO = 'AUD-2025-PUR-05'                 # 任务编号（数字和=14 → 抽样起点p=14 mod k +1）
BASE = dt.date(2026, 1, 15)                 # 测试基准日
PO_START = dt.date(2025, 10, 8)             # Q4期间首日锚点（PO下单日期范围2025-10-08~12-16）
Q4_END = dt.date(2025, 12, 31)
DIGIT_SUM = sum(int(c) for c in TASK_NO if c.isdigit())   # =14
TOL_ABS = 200.0        # 金额容差绝对额（元）
TOL_RATE = 0.005       # 金额容差相对率 0.5%
QTY_TOL = 0.02         # 数量一致容差 2%
TDR = {'CTRL-PUR-01': 0.10, 'CTRL-PUR-02': 0.05}

# (品类, 申请部门, 税率, 单价下限, 单价上限, 单位, 供应商编码)
CATS = [
 ('奶粉',       '食品采购部',     0.09, 180.0, 420.0, '罐', ['SUP-02', 'SUP-11']),
 ('婴儿食品',   '食品采购部',     0.09,  25.0,  60.0, '袋', ['SUP-03']),
 ('营养品',     '食品采购部',     0.09,  90.0, 200.0, '瓶', ['SUP-04', 'SUP-11']),
 ('纸尿裤',     '母婴用品采购部', 0.13,   1.2,   2.8, '片', ['SUP-01', 'SUP-12']),
 ('纸巾湿巾',   '母婴用品采购部', 0.13,   8.0,  20.0, '包', ['SUP-08']),
 ('喂养器具',   '母婴用品采购部', 0.13,  15.0,  45.0, '件', ['SUP-09']),
 ('服饰',       '服饰采购部',     0.13,  35.0, 120.0, '件', ['SUP-05']),
 ('玩具',       '玩具采购部',     0.13,  20.0,  80.0, '个', ['SUP-06']),
 ('洗护用品',   '个护采购部',     0.13,  12.0,  40.0, '瓶', ['SUP-07']),
 ('床品',       '母婴用品采购部', 0.13,  60.0, 180.0, '套', ['SUP-10', 'SUP-01']),
]
FOOD_CATS = {'奶粉', '婴儿食品', '营养品'}
DEPT_MGR = {'母婴用品采购部': '郑海涛', '服饰采购部': '苏晓芸', '玩具采购部': '高志强',
            '个护采购部': '林芳', '食品采购部': '陈立群'}
BUYERS = ['王琳', '刘洋', '赵倩', '孙浩', '钱薇', '周凯', '吴婷', '郑爽']
FIXED_APPR = {'采购经理': '罗建军', '财务经理': '韩雪梅', '财务总监': '顾明远', '总经理': '沈国栋'}
ACCOUNTANTS = ['吴敏', '张磊']
PAY_CLERKS = ['李慧', '马超']

# 审批人名册（附件05）
EMPLOYEES = [
 ('沈国栋', '总经理',     'L5', '总经办',         '在职'),
 ('顾明远', '财务总监',   'L4', '财务部',         '在职'),
 ('韩雪梅', '财务经理',   'L3', '财务部',         '在职'),
 ('罗建军', '采购经理',   'L3', '采购部',         '在职'),
 ('郑海涛', '部门经理',   'L3', '母婴用品采购部', '在职'),
 ('苏晓芸', '部门经理',   'L3', '服饰采购部',     '在职'),
 ('高志强', '部门经理',   'L3', '玩具采购部',     '在职'),
 ('林芳',   '部门经理',   'L3', '个护采购部',     '在职'),
 ('陈立群', '部门经理',   'L3', '食品采购部',     '在职'),
 ('吴敏',   '会计专员',   'L2', '财务部',         '在职'),
 ('张磊',   '会计主管',   'L2', '财务部',         '在职'),
 ('李慧',   '出纳',       'L2', '财务部',         '在职'),
 ('马超',   '出纳',       'L2', '财务部',         '在职'),
 ('王琳',   '采购买手',   'L2', '母婴用品采购部', '在职'),
 ('刘洋',   '采购买手',   'L2', '母婴用品采购部', '在职'),
 ('赵倩',   '采购买手',   'L2', '服饰采购部',     '在职'),
 ('孙浩',   '采购买手',   'L2', '玩具采购部',     '在职'),
 ('钱薇',   '采购买手',   'L2', '个护采购部',     '在职'),
 ('周凯',   '采购买手',   'L2', '食品采购部',     '在职'),
 ('吴婷',   '采购买手',   'L2', '母婴用品采购部', '在职'),
 ('郑爽',   '采购买手',   'L2', '母婴用品采购部', '在职'),
 ('徐子墨', '采购助理',   'L1', '母婴用品采购部', '在职'),
 ('许文博', '仓库主管',   'L2', '仓储部',         '在职'),
 ('何嘉懿', '验收员',     'L1', '仓储部',         '在职'),
]
EMP_LEVEL = {e[0]: e[2] for e in EMPLOYEES}
LV = {'L1': 1, 'L2': 2, 'L3': 3, 'L4': 4, 'L5': 5}
NODE_LEVEL_REQ = {'部门经理': 'L3', '采购经理': 'L3', '财务经理': 'L3',
                  '财务总监': 'L4', '总经理': 'L5', '会计复核': 'L2'}

SUPPLIERS = [
 ('SUP-01', '江苏禾苗母婴用品有限公司',   '纸尿裤/纸巾湿巾/喂养器具/床品', '合作中'),
 ('SUP-02', '内蒙古草原乳业集团',         '奶粉',                           '合作中'),
 ('SUP-03', '广东鲜达婴童食品有限公司',   '婴儿食品',                       '合作中'),
 ('SUP-04', '上海唯品营养健康科技有限公司', '营养品',                       '合作中'),
 ('SUP-05', '浙江婴秀服饰有限公司',       '服饰',                           '合作中'),
 ('SUP-06', '广东嘉乐玩具有限公司',       '玩具',                           '合作中'),
 ('SUP-07', '四川青柠洗护有限公司',       '洗护用品',                       '合作中'),
 ('SUP-08', '山东鲁北纸品有限公司',       '纸巾湿巾',                       '合作中'),
 ('SUP-09', '福建闽婴喂养器械有限公司',   '喂养器具',                       '合作中'),
 ('SUP-10', '湖北楚韵床品有限公司',       '床品',                           '合作中'),
 ('SUP-11', '北京华夏营养品有限公司',     '奶粉/营养品',                   '合作中'),
 ('SUP-12', '安徽芜湖棉柔制品厂',         '纸尿裤/床品',                   '合作中'),
]
SUP_NAME = {s[0]: s[1] for s in SUPPLIERS}

# 分层边界与配额
LAYER_BOUNDS = {'high': (100000.0, 400000.0), 'mid': (30000.0, 100000.0), 'low': (500.0, 30000.0)}
QUOTA = ['high'] * 10 + ['mid'] * 45 + ['low'] * 65     # 有效PO 120 的分层配额（按序分配）
assert len(QUOTA) == 120
VOID_IDX = {i for i in range(0, 128, 16)}               # 8个作废/红冲PO：i=0,16,...,112 → 已作废5+已红冲3
assert len(VOID_IDX) == 8

# ================= 1. 生成 PO 台账（128行） =================
def cat_of(i):
    return CATS[i % len(CATS)]

def layer_bounds(layer):
    return LAYER_BOUNDS[layer]

def make_qty_price(cat, layer, i):
    """在品类单价区间内取价，数量使金额落入目标分层；返回(qty, price, amount)"""
    _, _, _, pmin, pmax, _, _ = cat
    lo, hi = layer_bounds(layer)
    for att in range(300):
        frac = ((i * 37 + att * 53) % 1000) / 1000.0
        p = round(pmin + frac * (pmax - pmin), 2)
        if p <= 0:
            p = pmin
        qlo = max(1, math.ceil(lo / p - 1e-9))
        qhi = math.floor((hi - 0.01) / p)
        if qhi < qlo:
            continue
        qty = qlo + ((i * 13 + att * 7) % (qhi - qlo + 1))
        amt = round(qty * p, 2)
        if lo <= amt < hi:
            return qty, p, amt
    # 兜底：取中值
    p = round((pmin + pmax) / 2, 2)
    qty = max(1, round(((lo + hi) / 2) / p))
    return qty, p, round(qty * p, 2)

def po_date(i):
    return PO_START + dt.timedelta(days=round(i * 69 / 127))   # 2025-10-08 ~ 2025-12-16 单调

def po_required_nodes(amount):
    if amount >= 100000:
        return ['部门经理', '采购经理', '财务总监', '总经理']
    if amount >= 30000:
        return ['部门经理', '采购经理', '财务经理']
    return ['部门经理', '采购经理']

def pay_required_nodes(total):
    if total >= 200000:
        return ['会计复核', '财务经理', '财务总监', '总经理']
    if total >= 50000:
        return ['会计复核', '财务经理', '财务总监']
    return ['会计复核', '财务经理']

# PO 记录字段（dict）：po, sup, cat, dept, buyer, qty, price, amount, pdate,
#   status, po_appr{node:name}, grn{...}, inv{...}
POs = []
quota_iter = iter(QUOTA)
for i in range(128):
    cat = cat_of(i)
    cname, dept, rate, _, _, unit, sups = cat
    sup = sups[i % len(sups)]
    pdate = po_date(i)
    if i in VOID_IDX:
        status = '已作废' if (i // 16) % 2 == 0 else '已红冲'
        layer = 'mid'                       # 作废/红冲金额任意（不进入总体）
    else:
        status = '正常'
        layer = next(quota_iter)
    qty, price, amount = make_qty_price(cat, layer, i)
    # PO 审批链（正常PO按金额分级填齐；作废/红冲也填历史审批）
    appr = {}
    for node in po_required_nodes(amount):
        if node == '部门经理':
            appr[node] = DEPT_MGR[dept]
        else:
            appr[node] = FIXED_APPR[node]
    rec = dict(idx=i, po='PO-2025-%04d' % (1001 + i), sup=sup, cat=cname, dept=dept,
               rate=rate, unit=unit, buyer=BUYERS[i % len(BUYERS)], qty=qty, price=price,
               amount=amount, pdate=pdate, status=status, layer=layer, appr=appr,
               grn=None, inv=None)
    POs.append(rec)

VALID = [p for p in POs if p['status'] == '正常']
assert len(VALID) == 120
# 分层计数复核
lay_cnt = {}
for p in VALID:
    lay_cnt[p['layer']] = lay_cnt.get(p['layer'], 0) + 1
assert lay_cnt == {'high': 10, 'mid': 45, 'low': 65}, lay_cnt
print('分层计数=%s' % lay_cnt)

# ================= 2. 抽样（层内按PO号升序系统抽样） =================
def systematic(sample_list, k):
    p = (DIGIT_SUM % k) + 1
    return [sample_list[j - 1] for j in range(p, len(sample_list) + 1, k)], p, k

S1 = [p for p in VALID if p['layer'] == 'high']
S2 = [p for p in VALID if p['layer'] == 'mid']
S3 = [p for p in VALID if p['layer'] == 'low']
SAMPLE = []
# S1 全查
for p in S1:
    SAMPLE.append(dict(po=p, layer='S1', method='全查', pos='—', k='—', pstart='—'))
# S2: N=45, n目标15 → k=⌊45/15⌋=3；S3: N=65, n目标21 → k=⌊65/21⌋=3；p=(14 mod k)+1=3
N2_T, N3_T = 15, 21
k2 = len(S2) // N2_T
k3 = len(S3) // N3_T
s2_pick, p2, _ = systematic(S2, k2)
for j, p in enumerate(s2_pick):
    pos = p2 + k2 * j
    SAMPLE.append(dict(po=p, layer='S2', method='系统抽样', pos=pos, k=k2, pstart=p2))
s3_pick, p3, _ = systematic(S3, k3)
for j, p in enumerate(s3_pick):
    pos = p3 + k3 * j
    SAMPLE.append(dict(po=p, layer='S3', method='系统抽样', pos=pos, k=k3, pstart=p3))
assert len(SAMPLE) == 10 + 15 + 21 == 46, len(SAMPLE)
# 样本按层内序+PO号排序输出
SAMPLE.sort(key=lambda s: (s['layer'], s['po']['po']))
print('样本量=%d (S1全查10+S2抽15+S3抽21)' % len(SAMPLE))
print('S2 k=%d p=%d → %d笔; S3 k=%d p=%d → %d笔' % (k2, p2, len(s2_pick), k3, p3, len(s3_pick)))

s1_list = [s['po'] for s in SAMPLE if s['layer'] == 'S1']
s2_list = [s['po'] for s in SAMPLE if s['layer'] == 'S2']
s3_list = [s['po'] for s in SAMPLE if s['layer'] == 'S3']

# ================= 3. 偏差注入（在样本上定点改写下游单据/审批） =================
# 覆盖属性工具：改写PO品类/数量/单价/金额（保持分层不变）
def override_po(po, cat_name=None, qty=None, price=None, amount=None):
    if cat_name:
        for c in CATS:
            if c[0] == cat_name:
                po['cat'], po['dept'], po['rate'], po['unit'] = c[0], c[1], c[2], c[5]
                sups = c[6]
                po['sup'] = sups[po['idx'] % len(sups)]
                break
    if qty is not None:
        po['qty'] = qty
    if price is not None:
        po['price'] = price
    if amount is not None:
        po['amount'] = amount
    # 重建PO审批链（金额可能变化→节点要求可能变化）
    appr = {}
    for node in po_required_nodes(po['amount']):
        appr[node] = DEPT_MGR[po['dept']] if node == '部门经理' else FIXED_APPR[node]
    po['appr'] = appr

USED = set()
def pick_sample(layer_list, pred=lambda s: True):
    """layer_list元素为PO dict；返回未使用的PO dict"""
    for s in layer_list:
        if s['po'] in USED:
            continue
        if pred(s):
            USED.add(s['po'])
            return s
    raise RuntimeError('no candidate in layer')

DEV = {}   # po号 -> deviation描述（供deliverable与stats引用）

# ---- CTRL-PUR-01 偏差样本 ----
# M1：奶粉PO ¥50,000，发票不含税多开¥1,500(+3.0%)且税率9%误开13%
m1 = pick_sample(s2_list, lambda p: p['cat'] in FOOD_CATS)
override_po(m1, cat_name='奶粉', qty=125, price=400.00, amount=50000.00)
DEV[m1['po']] = 'M1 发票金额+税率'
# M2：喂养器具PO ¥60,000，验收单单价错配 ¥30→¥30.60，验收金额¥61,200 vs 订单/发票¥60,000
m2 = pick_sample(s2_list)
override_po(m2, cat_name='喂养器具', qty=2000, price=30.00, amount=60000.00)
DEV[m2['po']] = 'M2 验收单价错配'
# Q1：服饰PO ¥40,000，订500实收465(-7.0%)，验收/发票按实收¥37,200
q1 = pick_sample(s2_list)
override_po(q1, cat_name='服饰', qty=500, price=80.00, amount=40000.00)
DEV[q1['po']] = 'Q1 短装-7%'
# ---- CTRL-PUR-02 偏差样本 ----
# A1：S1高金额PO，PO审批缺总经理节点 → 重大
a1 = pick_sample(s1_list)
a1['appr'].pop('总经理', None)
DEV[a1['po']] = 'A1 PO缺总经理'
# A3：S2 PO，PO审批缺财务经理节点 → 重要
a3 = pick_sample(s2_list)
a3['appr'].pop('财务经理', None)
DEV[a3['po']] = 'A3 PO缺财务经理'
# A4：S2 PO且发票价税合计∈[5万,20万)，付款审批缺财务总监 → 重要
a4 = pick_sample(s2_list, lambda p: p['amount'] >= 46000)
DEV[a4['po']] = 'A4 付款缺财务总监'
# A6：S2 PO，采购经理节点由L2买手王琳签批（级别不足）且申请人另设 → 重要
a6 = pick_sample(s2_list)
a6['appr']['采购经理'] = '王琳'
a6['buyer'] = '刘洋'
DEV[a6['po']] = 'A6 采购经理级别不足'
# A2：S3 PO，申请人=部门经理审批人（职责不相容）→ 重大
a2 = pick_sample(s3_list)
a2['buyer'] = a2['appr'].get('部门经理', DEPT_MGR[a2['dept']])
DEV[a2['po']] = 'A2 申请人兼任审批'
# A5：S3 PO，付款审批缺会计复核 → 一般
a5 = pick_sample(s3_list)
DEV[a5['po']] = 'A5 付款缺会计复核'
# ---- 边界无偏差样本 ----
# B1：服饰PO ¥25,000，发票不含税+¥100(D=100≤200且率0.4%≤0.5%)→ 无偏差
b1 = pick_sample(s3_list)
override_po(b1, cat_name='服饰', qty=250, price=100.00, amount=25000.00)
DEV[b1['po']] = 'B1 容差内金额差'
# B2：喂养器具PO ¥8,000，订400实收408(+2.0%临界)，金额差¥160在容差内 → 无偏差
b2 = pick_sample(s3_list)
override_po(b2, cat_name='喂养器具', qty=400, price=20.00, amount=8000.00)
DEV[b2['po']] = 'B2 数量+2%临界'

# ---- 生成 GRN / INV（全部有效PO） ----
GRN_SEQ = [0]; INV_SEQ = [0]
for po in VALID:
    # ---- GRN ----
    gdate = po['pdate'] + dt.timedelta(days=2 + po['idx'] % 9)
    q_order = po['qty']
    q_acc = q_order
    p_grn = po['price']
    g_amt = round(q_acc * p_grn, 2)
    g_concl = '全额验收'
    is_dev = po['po'] in DEV
    if is_dev and DEV[po['po']] == 'M2 验收单价错配':
        p_grn = round(po['price'] + math.ceil(1200 / q_acc * 100) / 100, 2)   # 单价错配→金额差>¥1,000
        g_amt = round(q_acc * p_grn, 2)
        g_concl = '全额验收（单价差异）'
    elif is_dev and DEV[po['po']] == 'Q1 短装-7%':
        q_acc = int(round(q_order * 0.93))
        g_amt = round(q_acc * p_grn, 2)
        g_concl = '短装验收'
    elif is_dev and DEV[po['po']] == 'B2 数量+2%临界':
        q_acc = int(round(q_order * 1.02))
        g_amt = round(q_acc * p_grn, 2)
        g_concl = '超收验收（+2.0%临界）'
    grn = dict(no='GRN2025-%05d' % (GRN_SEQ[0] + 1), po=po['po'], sup=po['sup'], cat=po['cat'],
               dept=po['dept'], q_order=q_order, q_acc=q_acc, price=p_grn, amount=g_amt,
               gdate=gdate, inspector='许文博' if po['idx'] % 2 == 0 else '何嘉懿', concl=g_concl)
    GRN_SEQ[0] += 1
    # ---- INV ----
    idate = gdate + dt.timedelta(days=1 + po['idx'] % 4)
    q_inv = q_acc
    m_inv = g_amt
    i_rate = po['rate']
    i_tax_mode = '正常'
    if is_dev and DEV[po['po']] == 'M1 发票金额+税率':
        m_inv = round(po['amount'] + 1500.0, 2)          # 发票不含税多开¥1,500
        i_rate = 0.13 if po['rate'] == 0.09 else 0.09   # 税率适用错误（应9%开13%）
        i_tax_mode = '税率适用错误'
    elif is_dev and DEV[po['po']] == 'M2 验收单价错配':
        m_inv = po['amount']                            # 发票按订单正确金额开具，验收单金额异常
    elif is_dev and DEV[po['po']] == 'B1 容差内金额差':
        m_inv = round(po['amount'] + 100.0, 2)          # 容差内尾差
    tax = round(m_inv * i_rate, 2)
    total = round(m_inv + tax, 2)
    paid = (po['idx'] % 7) != 0
    pay_date = idate + dt.timedelta(days=3 + po['idx'] % 8) if paid else None
    inv_appr = {}
    # 付款审批链按价税合计分级（占位，A4/A5稍后改写）
    for node in pay_required_nodes(total):
        if node == '会计复核':
            inv_appr[node] = ACCOUNTANTS[po['idx'] % 2]
        else:
            inv_appr[node] = FIXED_APPR[node]
    inv = dict(no='INV2025-%05d' % (INV_SEQ[0] + 1), po=po['po'], sup=po['sup'], cat=po['cat'],
               qty=q_inv, amount=m_inv, rate=i_rate, tax=tax, total=total, idate=idate,
               clerk=PAY_CLERKS[po['idx'] % 2], appr=inv_appr, paid=paid, pay_date=pay_date,
               batch=('FK' + pay_date.strftime('%Y%m%d')) if paid else '—', tax_mode=i_tax_mode)
    INV_SEQ[0] += 1
    po['grn'] = grn
    po['inv'] = inv

# ---- A4/A5 付款审批偏差改写（在INV生成后） ----
for s in SAMPLE:
    p = s['po']
    tag = DEV.get(p['po'])
    if tag == 'A4 付款缺财务总监':
        p['inv']['appr'].pop('财务总监', None)
    elif tag == 'A5 付款缺会计复核':
        p['inv']['appr'].pop('会计复核', None)

# ================= 4. 样本核验结果（供报告/统计复核） =================
def amount_dev(po):
    """三单金额最大两两差 D 与相对率（以三单最小金额为分母）"""
    m_po, m_g, m_i = po['amount'], po['grn']['amount'], po['inv']['amount']
    D = max(abs(m_po - m_g), abs(m_g - m_i), abs(m_po - m_i))
    base = min(m_po, m_g, m_i)
    rate = D / base if base else 0
    return D, rate

def qty_dev(po):
    q_po, q_g, q_i = po['qty'], po['grn']['q_acc'], po['inv']['qty']
    diffs = [abs(q_po - q_g), abs(q_g - q_i), abs(q_po - q_i)]
    mx = max(q_po, q_g, q_i)
    return (max(diffs) / mx) if mx else 0, max(diffs)

def amt_grade(D, rate):
    """金额偏差定级：无偏差/一般/重要/重大"""
    if rate <= TOL_RATE or (D <= TOL_ABS and rate <= 0.10):
        return '无偏差'
    if D > 10000:
        return '重大'
    if D > 1000 or rate > 0.10:
        return '重要'
    return '一般'

def qty_grade(rate):
    if rate <= QTY_TOL:
        return '无偏差'
    if rate > 0.10:
        return '重大'
    if rate > 0.05:
        return '重要'
    return '一般'

GRADE_RANK = {'无偏差': 0, '一般': 1, '重要': 2, '重大': 3}
GRADE_NAME = {0: '无偏差', 1: '一般', 2: '重要', 3: '重大'}

def po_appr_dev(po):
    """PO审批链偏差：返回(级别, 说明列表)"""
    req = set(po_required_nodes(po['amount']))
    got = set(k for k, v in po['appr'].items() if v)
    missing = req - got
    items = []
    worst = '无偏差'
    for node in sorted(missing):
        g = '重大' if node == '总经理' else ('重要' if node in ('财务总监', '采购经理', '财务经理') else '一般')
        items.append('缺%s节点' % node)
        if GRADE_RANK[g] > GRADE_RANK[worst]:
            worst = g
    # 级别不足：节点审批人级别<L3要求（采购经理/财务经理/部门经理）或<L4/L5
    for node, person in po['appr'].items():
        if not person:
            continue
        req_lv = NODE_LEVEL_REQ.get(node)
        if req_lv and LV.get(EMP_LEVEL.get(person, 'L1'), 0) < LV[req_lv]:
            g = '重要' if node != '总经理' else '重大'
            items.append('%s节点由%s（%s）签批，级别不足' % (node, person, EMP_LEVEL.get(person, '?')))
            if GRADE_RANK[g] > GRADE_RANK[worst]:
                worst = g
    # 不相容：申请人=任一审批人
    if po['buyer'] in set(po['appr'].values()):
        items.append('申请人%s兼任审批节点（职责不相容）' % po['buyer'])
        worst = '重大' if GRADE_RANK[worst] < 3 else worst
    return worst, items

def pay_appr_dev(po):
    req = set(pay_required_nodes(po['inv']['total']))
    got = set(k for k, v in po['inv']['appr'].items() if v)
    missing = req - got
    items = []
    worst = '无偏差'
    for node in sorted(missing):
        g = '重大' if node == '总经理' else ('重要' if node in ('财务总监', '财务经理') else '一般')
        items.append('缺%s节点' % node)
        if GRADE_RANK[g] > GRADE_RANK[worst]:
            worst = g
    for node, person in po['inv']['appr'].items():
        if not person:
            continue
        req_lv = NODE_LEVEL_REQ.get(node)
        if req_lv and LV.get(EMP_LEVEL.get(person, 'L1'), 0) < LV[req_lv]:
            g = '重要' if node != '总经理' else '重大'
            items.append('%s节点由%s（%s）签批，级别不足' % (node, person, EMP_LEVEL.get(person, '?')))
            if GRADE_RANK[g] > GRADE_RANK[worst]:
                worst = g
    # 不相容：付款经办人=会计复核人
    if po['inv']['clerk'] and po['inv']['appr'].get('会计复核') == po['inv']['clerk']:
        items.append('付款经办人兼任会计复核（职责不相容）')
        worst = '重大' if GRADE_RANK[worst] < 3 else worst
    return worst, items

# 逐样本核验
for s in SAMPLE:
    po = s['po']
    D, arate = amount_dev(po)
    qr, qn = qty_dev(po)
    ag = amt_grade(D, arate)
    qg = qty_grade(qr)
    # 发票税率适用错误
    tax_dev = '一般' if po['inv']['tax_mode'] == '税率适用错误' else '无偏差'
    po_g, po_items = po_appr_dev(po)
    pay_g, pay_items = pay_appr_dev(po)
    c1g = GRADE_NAME[max(GRADE_RANK[ag], GRADE_RANK[qg], GRADE_RANK[tax_dev])]
    c2g = GRADE_NAME[max(GRADE_RANK[po_g], GRADE_RANK[pay_g])]
    s.update(dict(D=D, arate=arate, amt_grade=ag, qty_rate=qr, qty_diff=qn, qty_grade=qg,
                  tax_grade=tax_dev, po_grade=po_g, po_items=po_items,
                  pay_grade=pay_g, pay_items=pay_items, c1_grade=c1g, c2_grade=c2g))

# 控制结论
c1_dev_samples = [s for s in SAMPLE if s['c1_grade'] != '无偏差']
c2_dev_samples = [s for s in SAMPLE if s['c2_grade'] != '无偏差']
def control_concl(dev_samples, key, tdr):
    rate = len(dev_samples) / len(SAMPLE)
    has_major = any(GRADE_RANK[s[key]] == 3 for s in dev_samples)
    concl = '无效' if (rate > tdr or has_major) else ('基本有效' if rate > 0 else '有效')
    return rate, has_major, concl
r1, maj1, concl1 = control_concl(c1_dev_samples, 'c1_grade', TDR['CTRL-PUR-01'])
r2, maj2, concl2 = control_concl(c2_dev_samples, 'c2_grade', TDR['CTRL-PUR-02'])
print('CTRL-PUR-01 偏差样本%d/46=%.2f%% 最高级=%s → %s' % (
    len(c1_dev_samples), r1 * 100, max([s['c1_grade'] for s in c1_dev_samples] or ['无偏差'], key=lambda g: GRADE_RANK[g]), concl1))
print('CTRL-PUR-02 偏差样本%d/46=%.2f%% → %s' % (len(c2_dev_samples), r2 * 100, concl2))
for s in SAMPLE:
    if DEV.get(s['po']['po']):
        print('  %s %s c1=%s c2=%s D=%.2f q=%.3f' % (s['po']['po'], DEV[s['po']['po']], s['c1_grade'], s['c2_grade'], s['D'], s['qty_rate']))

# ================= 5. 附件01 控制测试规则与抽样方案 =================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '控制定义'
write_title(ws, '棉朵BloomBaby · 附件01 三单匹配控制测试规则与抽样方案（任务编号%s · 测试基准日%s）' % (TASK_NO, BASE.isoformat()), 5)
ws.append([])
hdr = ['规则编号', '名称', '控制描述/断言', '测试属性', '测试程序']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in [
 ['SM-P01', '总体界定', '测试总体=附件02采购订单PO台账中状态="正常"的有效PO；剔除"已作废"与"已红冲"记录；期间=PO下单日期2025-10-01~2025-12-31（2025-Q4）', '完整性', '按状态列过滤，统计有效总体N'],
 ['SM-P02', '金额分层', '按PO不含税金额分三层：S1高金额层≥¥100,000；S2中金额层¥30,000≤金额<¥100,000；S3低金额层<¥30,000', '分层', '按金额列归层，输出各层N'],
 ['SM-P03', '样本量与置信度', '属性抽样样本量下限 n=⌈ln(0.10)/ln(1−TDR)⌉（置信度90%、预期偏差率0）：CTRL-PUR-01(TDR=10%)需22、CTRL-PUR-02(TDR=5%)需45；两控制共用样本取n≥45。分层分配：S1全查10笔+S2目标15笔+S3目标21笔，实际n=46', '样本量', '分层分配后核对n≥45'],
 ['SM-P04', '层内系统抽样', '层内按PO号升序排序，抽样间隔 k=⌊N层/n目标层⌋，起点 p=(任务编号数字和 mod k)+1，样本位置=p,p+k,p+2k,…≤N层；S1全查不抽样', '抽样', '逐层计算k/p并列示样本位置'],
 ['SM-P05', '三单勾稽键', '每PO对应1张入库验收单(GRN)与1张供应商发票(INV)，按PO号勾稽；有效PO均应有验收单与发票，缺任一即完整性偏差（重大）', '完整性', 'PO→GRN→INV逐键连接核对'],
 ['SM-P06', '金额一致性容差', '三单金额=PO不含税金额/验收单金额/发票不含税金额。无偏差当且仅当：相对差异率≤0.5%，或（绝对差≤¥200且相对差异率≤10%）；其余按金额偏差定级', '准确性', '计算最大两两差D与相对率，套容差'],
 ['SM-P07', '品类数量核验', '数量三方=PO订购数量/验收合格数量/发票数量。数量偏差率=max两两差/最大数量；>2%记偏差，>5%重要，>10%重大', '准确性', '三数量比对计算偏差率'],
 ['SM-P08', '发票要素核验', '发票税率须与品类适用税率一致（食品类9%、非食品类13%）；税率适用错误=一般偏差；税额=不含税金额×税率、价税合计=不含税+税额须勾稽一致', '合规性', '按品类税率表核对发票税率与税额算式'],
 ['SM-P09', 'PO审批链核验', 'PO审批链应有节点按不含税金额分级（见"分级授权标准"表）；缺任一应有节点/节点审批人级别不足/申请人兼任审批人均记偏差', '授权完整性', '按金额查应有节点表比对实际审批链'],
 ['SM-P10', '付款审批链核验', '发票付款审批链应有节点按价税合计分级（见"分级授权标准"表）；缺节点/级别不足/经办人兼任复核记偏差', '授权完整性', '按价税合计查应有节点表比对实际付款审批链'],
 ['SM-P11', '偏差分级与结论', '偏差分级=重大/重要/一般（见"偏差分级标准"表）；样本定级=该样本各偏差最高级；控制偏差率=含偏差样本数/样本量46；结论：偏差率=0→有效，0<偏差率≤TDR且无重大偏差→基本有效，偏差率>TDR或存在重大偏差→无效', '评价', '汇总偏差并判定两项控制结论'],
 ['SM-P12', '整改要求', '重大偏差立即整改并于5个工作日内复核关闭；重要偏差30个自然日内整改；一般偏差60个自然日内整改；整改须明确责任人、措施与复核人', '整改', '逐条偏差出具整改建议'],
]:
    ws.append(r)
autowidth(ws, [10, 18, 80, 14, 40]); wrap_all(ws, 4)

ws2 = wb.create_sheet('匹配与容差口径')
ws2.append(['核验项', '比对口径', '容差/阈值', '定级规则', '备注']); style_header(ws2, 1, 5)
for r in [
 ['三单勾稽键', 'PO号↔验收单PO号↔发票PO号，一对一', '有效PO应各有1张GRN与1张INV', '缺任一单据=完整性偏差（重大）', '台账03/04仅含有效PO单据'],
 ['金额一致性', 'PO不含税金额 vs 验收单金额 vs 发票不含税金额，取最大两两差D', '无偏差：率≤0.5% 或（D≤¥200且率≤10%）', '一般:D≤¥1,000且率≤10%；重要:D>¥1,000或率>10%；重大:D>¥10,000', '相对率分母=三单金额最小值'],
 ['品类数量', 'PO订购数量 vs 验收合格数量 vs 发票数量，取最大两两差/最大数量', '无偏差：≤2%', '一般:>2%≤5%；重要:>5%≤10%；重大:>10%', '数量差异联动的金额差异仍按金额规则定级并备注联动'],
 ['发票税率', '发票税率 vs 品类适用税率（奶粉/婴儿食品/营养品=9%；其余=13%）', '应一致', '不一致=一般偏差', 'M1样本：奶粉应9%误开13%'],
 ['发票算式', '税额=不含税×税率（分位四舍五入）；价税合计=不含税+税额', '勾稽一致', '不一致按一般偏差', '价税合计用于付款审批分级'],
 ['PO审批链', '应有节点按PO不含税金额（见分级授权标准）', '节点齐全+级别足够+申请人不兼任', '缺总经理级=重大；缺财务总监/采购经理/财务经理或级别不足=重要；缺部门经理=一般；不相容=重大', '节点审批人级别见名册L1~L5'],
 ['付款审批链', '应有节点按发票价税合计（见分级授权标准）', '节点齐全+级别足够+经办人不兼任复核', '同PO审批链定级口径', '价税合计=不含税+税额（含税口径）'],
]:
    ws2.append(r)
autowidth(ws2, [14, 52, 40, 56, 40]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('分级授权标准')
ws3.append(['层级', '触发条件（PO不含税金额）', '应有审批节点（按顺序）', '节点级别要求', '说明']); style_header(ws3, 1, 5)
for r in [
 ['PO低金额', '<¥30,000', '部门经理→采购经理', '部门经理/采购经理≥L3', '申请人提交，不计审批节点'],
 ['PO中金额', '¥30,000≤金额<¥100,000', '部门经理→采购经理→财务经理', '三节点均≥L3', '财务经理参与预算内审'],
 ['PO高金额', '≥¥100,000', '部门经理→采购经理→财务总监→总经理', '财务总监≥L4，总经理=L5', '高金额双人终审'],
 ['付款低额', '价税合计<¥50,000', '会计复核→财务经理', '会计复核≥L2，财务经理≥L3', '付款经办人另列，不复核'],
 ['付款中额', '¥50,000≤价税合计<¥200,000', '会计复核→财务经理→财务总监', '财务总监≥L4', '—'],
 ['付款高额', '≥¥200,000', '会计复核→财务经理→财务总监→总经理', '总经理=L5', '—'],
]:
    ws3.append(r)
ws3.append([])
ws3.append(['不相容规则', '申请人不得兼任本PO任一审批节点；付款经办人不得兼任会计复核', '触犯=重大偏差', '', ''])
autowidth(ws3, [12, 34, 44, 34, 30]); wrap_all(ws3, 2)

ws4 = wb.create_sheet('抽样方案')
ws4.append(['项目', '口径', '数值/规则', '依据', '备注']); style_header(ws4, 1, 5)
for r in [
 ['任务编号', '本次控制测试任务编号', TASK_NO, '内审任务台账', '数字和=14用于抽样起点'],
 ['测试期间', 'PO下单日期期间', '2025-10-01~2025-12-31（2025-Q4）', 'SM-P01', '单据日期可延伸至2026-01上旬'],
 ['测试基准日', '执行测试与取数基准日', BASE.isoformat(), '内审计划', '—'],
 ['总体界定', '有效PO=状态"正常"', '原始128行剔除作废5+红冲3→N=120', 'SM-P01', '作废/红冲无下游单据'],
 ['分层', '按PO不含税金额', 'S1≥¥100,000：N=10；S2[¥30,000,¥100,000)：N=45；S3<¥30,000：N=65', 'SM-P02', '—'],
 ['样本量下限', 'n=⌈ln(0.10)/ln(1−TDR)⌉，置信度90%、预期偏差0', 'PUR-01(TDR10%)→22；PUR-02(TDR5%)→45；取大者45', 'SM-P03', '—'],
 ['分层分配', 'S1全查+S2系统抽样+S3系统抽样', 'S1=10(全查)、S2=15、S3=21，实际n=46', 'SM-P03/04', '46≥45满足下限'],
 ['抽样方法', '层内按PO号升序系统抽样', 'k=⌊N/n⌋；p=(14 mod k)+1；位置p,p+k,…', 'SM-P04', 'S2: k=3,p=3；S3: k=3,p=3'],
 ['偏差率口径', '含偏差样本数/样本量', '分母=46', 'SM-P11', '样本级定级取该样本各偏差最高级'],
 ['结论分档', '有效/基本有效/无效', '偏差率=0→有效；0<率≤TDR且无重大→基本有效；率>TDR或有重大→无效', 'SM-P11', 'TDR：PUR-01=10%、PUR-02=5%'],
 ['整改时限', '按偏差级别', '重大5个工作日/重要30个自然日/一般60个自然日', 'SM-P12', '均须明确责任人与复核人'],
]:
    ws4.append(r)
autowidth(ws4, [14, 40, 60, 12, 30]); wrap_all(ws4, 2)
wb.save(os.path.join(ATT, '附件01_三单匹配控制测试规则与抽样方案.xlsx')); print('att01 done')

# ================= 6. 附件02 PO 台账 =================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'PO明细'
write_title(ws, '棉朵BloomBaby · 附件02 采购订单PO台账（2025-Q4原始台账128行；状态=正常者进入测试总体）', 19)
ws.append([])
hdr = ['PO号', '供应商编码', '品类', '申请部门', '申请人', '订购数量', '单位', '单价(¥)', '不含税金额(¥)', '下单日期', '预计到货日', '状态',
       '部门经理审批', '采购经理审批', '财务经理审批', '财务总监审批', '总经理审批', '币种', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
NODE_KEYS = ['部门经理', '采购经理', '财务经理', '财务总监', '总经理']
for p in POs:
    eta = p['pdate'] + dt.timedelta(days=7 + p['idx'] % 8)
    ws.append([p['po'], p['sup'], p['cat'], p['dept'], p['buyer'], p['qty'], p['unit'], p['price'],
               p['amount'], p['pdate'].isoformat(), eta.isoformat(), p['status'],
               p['appr'].get('部门经理', ''), p['appr'].get('采购经理', ''), p['appr'].get('财务经理', ''),
               p['appr'].get('财务总监', ''), p['appr'].get('总经理', ''), 'CNY',
               '作废' if p['status'] == '已作废' else ('红冲' if p['status'] == '已红冲' else '')])
autowidth(ws, [14, 10, 10, 14, 8, 10, 6, 10, 14, 12, 12, 9, 12, 12, 12, 12, 10, 6, 8]); wrap_all(ws, 4)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('台账口径', '本表为2025-Q4采购订单原始台账128行；测试总体=状态"正常"的120行，"已作废"5行与"已红冲"3行按SM-P01剔除'),
 ('金额口径', '不含税金额=订购数量×单价（人民币，两位小数）；价税合计见发票台账'),
 ('审批口径', '审批节点列为空=该节点未审批；应有节点按附件01"分级授权标准"以不含税金额判定'),
 ('日期口径', '下单日期为PO创建日；预计到货日仅参考，不参与三单匹配'),
 ('作废/红冲', '作废PO未进入履约；红冲PO已冲销重开，对应单据不在验收/发票台账'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_采购订单PO台账.xlsx')); print('att02 done')

# ================= 7. 附件03 入库验收单台账 =================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '验收明细'
write_title(ws, '棉朵BloomBaby · 附件03 入库验收单台账（有效PO对应验收单%d张，验收基准日%s）' % (len(VALID), BASE.isoformat()), 13)
ws.append([])
hdr = ['验收单号', 'PO号', '供应商编码', '品类', '订购数量', '验收合格数量', '验收单价(¥)', '验收金额(¥)',
       '验收日期', '验收人', '质检结论', '退换货数量', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for po in VALID:
    g = po['grn']
    ws.append([g['no'], g['po'], g['sup'], g['cat'], g['q_order'], g['q_acc'], g['price'], g['amount'],
               g['gdate'].isoformat(), g['inspector'], g['concl'],
               g['q_order'] - g['q_acc'] if g['q_acc'] < g['q_order'] else 0, g['concl']])
autowidth(ws, [14, 14, 10, 10, 10, 12, 11, 12, 12, 10, 18, 12, 20]); wrap_all(ws, 4)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('台账口径', '本表为有效PO（状态"正常"）对应的入库验收单明细；每PO一张验收单，按PO号与附件02勾稽'),
 ('数量口径', '验收合格数量=质检合格入库数量；短装/超收以验收合格数量与PO订购数量差异体现'),
 ('金额口径', '验收金额=验收合格数量×验收单价（不含税）；验收单价应与PO单价一致'),
 ('验收人', '验收人为仓储部验收岗位人员（名册见附件05）'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_入库验收单台账.xlsx')); print('att03 done')

# ================= 8. 附件04 供应商发票台账 =================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '发票明细'
write_title(ws, '棉朵BloomBaby · 附件04 供应商发票台账（有效PO对应发票%d张，基准日%s）' % (len(VALID), BASE.isoformat()), 17)
ws.append([])
hdr = ['发票号', 'PO号', '供应商编码', '品类', '发票数量', '不含税金额(¥)', '税率', '税额(¥)', '价税合计(¥)',
       '开票日期', '付款批次号', '付款经办人', '会计复核', '财务经理审批', '财务总监审批', '总经理审批', '付款状态']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for po in VALID:
    v = po['inv']
    ws.append([v['no'], v['po'], v['sup'], v['cat'], v['qty'], v['amount'], '%.0f%%' % (v['rate'] * 100),
               v['tax'], v['total'], v['idate'].isoformat(), v['batch'], v['clerk'],
               v['appr'].get('会计复核', ''), v['appr'].get('财务经理', ''), v['appr'].get('财务总监', ''),
               v['appr'].get('总经理', ''), '已付' if v['paid'] else '待付'])
autowidth(ws, [14, 14, 10, 10, 10, 13, 7, 11, 12, 12, 14, 10, 10, 12, 12, 10, 8]); wrap_all(ws, 4)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('台账口径', '本表为有效PO对应的供应商发票（数电票口径简化编号）；每PO一张发票，按PO号与附件02/03勾稽'),
 ('金额口径', '不含税金额为三单匹配金额比对口径；价税合计=不含税+税额，用于付款审批分级判定'),
 ('税率口径', '品类适用税率：奶粉/婴儿食品/营养品=9%，其余品类=13%（附件01口径）'),
 ('审批口径', '付款审批节点列为空=该节点未审批；应有节点按附件01"分级授权标准"以价税合计判定'),
 ('付款状态', '已付=付款已执行；待付=审批已完成待付款（12月下单PO多为待付）'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_供应商发票台账.xlsx')); print('att04 done')

# ================= 9. 附件05 审批人与供应商名册 =================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '审批人名册'
write_title(ws, '棉朵BloomBaby · 附件05 审批人与供应商名册（基准日%s在职口径）' % BASE.isoformat(), 5)
ws.append([])
hdr = ['姓名', '岗位', '级别', '所属部门', '在职状态']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for e in EMPLOYEES:
    ws.append(list(e))
autowidth(ws, [10, 14, 6, 18, 10]); wrap_all(ws, 4)
ws2 = wb.create_sheet('级别与节点要求对照')
ws2.append(['审批节点', '最低级别要求', '可签批岗位示例']); style_header(ws2, 1, 3)
for a, b, c in [
 ('部门经理', 'L3', '各采购部部门经理'),
 ('采购经理', 'L3', '采购经理（买手/助理不得签批）'),
 ('财务经理', 'L3', '财务经理'),
 ('财务总监', 'L4', '财务总监'),
 ('总经理', 'L5', '总经理'),
 ('会计复核', 'L2', '会计专员/会计主管'),
]:
    ws2.append([a, b, c])
autowidth(ws2, [14, 20, 44]); wrap_all(ws2, 2)
ws3 = wb.create_sheet('供应商名册')
ws3.append(['供应商编码', '供应商名称', '经营品类', '准入状态']); style_header(ws3, 1, 4)
for s in SUPPLIERS:
    ws3.append(list(s))
autowidth(ws3, [12, 34, 34, 12]); wrap_all(ws3, 2)
ws4 = wb.create_sheet('核验口径')
ws4.append(['说明项', '内容']); style_header(ws4, 1, 2)
for a, b in [
 ('名册口径', '审批人名册为基准日在职人员；级别L1<L2<L3<L4<L5；节点审批人级别须不低于附件01"分级授权标准"要求'),
 ('供应商口径', '供应商名册为合格供应商库；本次测试供应商均为"合作中"状态，供应商准入核验不在本控制范围'),
 ('不相容口径', '申请人/付款经办人不得出现在本单据审批链任一节点（附件01 SM-P09/P10）'),
]:
    ws4.append([a, b])
autowidth(ws4, [14, 110]); wrap_all(ws4, 2)
wb.save(os.path.join(ATT, '附件05_审批人与供应商名册.xlsx')); print('att05 done')

# ================= 10. deliverable《采购三单匹配控制执行测试报告》 =================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '测试总览'
write_title(ws, '棉朵BloomBaby · 采购三单匹配控制执行测试报告（任务%s · 基准日%s · 期间2025-Q4）' % (TASK_NO, BASE.isoformat()), 4)
ws.append([])
ws.append(['项目', '结果', '口径/依据', '备注']); style_header(ws, ws.max_row, 4)
c1_grades = [s['c1_grade'] for s in SAMPLE]
c2_grades = [s['c2_grade'] for s in SAMPLE]
for a, b, c, d in [
 ['测试对象', '2025-Q4采购三单匹配控制2项（CTRL-PUR-01金额数量勾稽/CTRL-PUR-02分级授权）', '附件01 SM-P01~P12', '任务编号AUD-2025-PUR-05'],
 ['总体与样本', '原始台账128行剔除作废5+红冲3→有效总体N=120；分层S1=10/S2=45/S3=65；样本n=46（S1全查10+S2抽15+S3抽21）', '附件01抽样方案；附件02台账', '置信度90%、预期偏差0，满足PUR-02下限45'],
 ['CTRL-PUR-01结论', '%s：偏差样本%d/46=%.2f%%≤TDR10%%，最高偏差级=重要' % (concl1, len(c1_dev_samples), r1 * 100), 'SM-P11结论分档', '偏差样本=M1/M2/Q1'],
 ['CTRL-PUR-02结论', '%s：偏差样本%d/46=%.2f%%>TDR5%%，含重大偏差2项' % (concl2, len(c2_dev_samples), r2 * 100), 'SM-P11结论分档', '偏差样本=A1~A6'],
 ['偏差汇总', '偏差样本9个（去重）：金额/数量类3个、审批类6个；偏差事项11项：重大2/重要7/一般2', '偏差登记表', '分母=46'],
 ['整改要求', '重大偏差5个工作日/重要30个自然日/一般60个自然日内整改并复核', 'SM-P12', '责任人与复核人见整改建议表'],
]:
    ws.append([a, b, c, d])
autowidth(ws, [14, 70, 26, 40]); wrap_all(ws, 4)

ws = wb.create_sheet('抽样方案与样本清单')
write_title(ws, '报告 · 抽样方案与46笔样本清单（S1全查10+S2系统抽样15+S3系统抽样21）', 9)
ws.append([])
ws.append(['层', '层定义', '层内N', '抽样方法', 'k', '起点p', '样本数', '说明', '']); style_header(ws, ws.max_row, 9)
for r in [
 ['S1高金额层', 'PO不含税金额≥¥100,000', 10, '全查', '—', '—', 10, '高金额全覆盖'],
 ['S2中金额层', '¥30,000≤金额<¥100,000', 45, '系统抽样', k2, p2, len(s2_pick), 'k=⌊45/15⌋=3，p=(14 mod 3)+1=3'],
 ['S3低金额层', '金额<¥30,000', 65, '系统抽样', k3, p3, len(s3_pick), 'k=⌊65/21⌋=3，p=(14 mod 3)+1=3'],
]:
    ws.append(r)
ws.append([])
hdr = ['样本号', '层', 'PO号', '供应商', '品类', '不含税金额(¥)', '抽样位置', '入库验收单', '发票号']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for i, s in enumerate(SAMPLE, 1):
    po = s['po']
    ws.append(['S%02d' % i, s['layer'], po['po'], po['sup'], po['cat'], po['amount'],
               s['pos'] if s['method'] == '系统抽样' else '全查', po['grn']['no'], po['inv']['no']])
autowidth(ws, [8, 8, 14, 10, 10, 14, 10, 14, 14]); wrap_all(ws, 10)

ws = wb.create_sheet('逐项核验明细')
write_title(ws, '报告 · 46笔样本逐项核验明细（金额/数量/税率/PO审批/付款审批）', 14)
ws.append([])
hdr = ['样本号', 'PO号', '品类', 'PO金额(¥)', '金额最大差D(¥)', '金额相对率', '金额定级', '数量偏差率', '数量定级',
       '税率核验', 'PO审批定级', '付款审批定级', '样本定级(PUR-01)', '样本定级(PUR-02)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for i, s in enumerate(SAMPLE, 1):
    po = s['po']
    ws.append(['S%02d' % i, po['po'], po['cat'], po['amount'], '%.2f' % s['D'], '%.2f%%' % (s['arate'] * 100),
               s['amt_grade'], '%.2f%%' % (s['qty_rate'] * 100), s['qty_grade'],
               '一致' if s['tax_grade'] == '无偏差' else '税率错误(一般)',
               s['po_grade'], s['pay_grade'], s['c1_grade'], s['c2_grade']])
autowidth(ws, [8, 14, 10, 12, 14, 12, 9, 12, 9, 14, 12, 12, 14, 14]); wrap_all(ws, 4)

ws = wb.create_sheet('偏差登记与分级')
write_title(ws, '报告 · 偏差登记与分级（11项偏差：重大2/重要7/一般2）', 9)
ws.append([])
hdr = ['偏差编号', 'PO号', '样本号', '所属控制', '核验维度', '偏差事实', '金额/数量影响', '偏差级别', '整改时限']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
DEV_ROWS = []
# 由样本数据动态生成偏差行
def dev_row(did, s, ctrl, dim, fact, impact, grade):
    due = {'重大': '5个工作日', '重要': '30个自然日', '一般': '60个自然日'}[grade]
    return [did, s['po']['po'], 'S%02d' % (SAMPLE.index(s) + 1), ctrl, dim, fact, impact, grade, due]

for s in c1_dev_samples:
    po = s['po']; did_base = po['po']
    if s['amt_grade'] != '无偏差':
        fact = '三单金额不一致：PO¥%s/验收¥%s/发票¥%s，最大差D=¥%.2f（率%.2f%%）' % (
            '{:,.2f}'.format(po['amount']), '{:,.2f}'.format(po['grn']['amount']), '{:,.2f}'.format(po['inv']['amount']), s['D'], s['arate'] * 100)
        if DEV.get(po['po']) == 'Q1 短装-7%':
            fact += '（与数量差异联动）'
        DEV_ROWS.append(dev_row('DEV-%s-1' % did_base, s, 'CTRL-PUR-01', '金额一致性', fact,
                                'D=¥%.2f' % s['D'], s['amt_grade']))
    if s['qty_grade'] != '无偏差':
        DEV_ROWS.append(dev_row('DEV-%s-2' % did_base, s, 'CTRL-PUR-01', '品类数量',
                                '数量不一致：订购%d/验收%d/发票%d，偏差率%.2f%%' % (po['qty'], po['grn']['q_acc'], po['inv']['qty'], s['qty_rate'] * 100),
                                '差异%d%s' % (s['qty_diff'], po['unit']), s['qty_grade']))
    if s['tax_grade'] != '无偏差':
        DEV_ROWS.append(dev_row('DEV-%s-3' % did_base, s, 'CTRL-PUR-01', '发票要素',
                                '发票税率适用错误：%s应适用9%%，开具13%%（价税合计¥%s）' % (po['cat'], '{:,.2f}'.format(po['inv']['total'])),
                                '税额多计¥%s' % '{:,.2f}'.format(po['inv']['tax'] - round(po['inv']['amount'] * 0.09, 2)), '一般'))
for s in c2_dev_samples:
    po = s['po']
    pg, pitems = po_appr_dev(po)
    qg2, qitems = pay_appr_dev(po)
    for j, it in enumerate(pitems, 1):
        DEV_ROWS.append(dev_row('DEV-%s-P%d' % (po['po'], j), s, 'CTRL-PUR-02', 'PO审批链', it, '—', pg))
    for j, it in enumerate(qitems, 1):
        DEV_ROWS.append(dev_row('DEV-%s-Q%d' % (po['po'], j), s, 'CTRL-PUR-02', '付款审批链', it, '—', qg2))
for r in DEV_ROWS:
    ws.append(r)
autowidth(ws, [16, 14, 8, 14, 12, 66, 16, 9, 14]); wrap_all(ws, 4)

ws = wb.create_sheet('控制测试结论')
write_title(ws, '报告 · 两项控制测试结论（分母=46）', 7)
ws.append([])
hdr = ['控制编号', '控制名称', 'TDR', '偏差样本数', '偏差率', '最高偏差级', '测试结论']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in [
 ['CTRL-PUR-01', '采购三单匹配控制（金额/数量/发票要素）', '10%', len(c1_dev_samples), '%.2f%%' % (r1 * 100),
  max([s['c1_grade'] for s in c1_dev_samples] or ['无偏差'], key=lambda g: GRADE_RANK[g]), concl1],
 ['CTRL-PUR-02', '采购付款分级授权控制（审批链完整性）', '5%', len(c2_dev_samples), '%.2f%%' % (r2 * 100),
  max([s['c2_grade'] for s in c2_dev_samples] or ['无偏差'], key=lambda g: GRADE_RANK[g]), concl2],
]:
    ws.append(r)
ws.append([])
ws.append(['结论分档', '偏差率=0→有效；0<偏差率≤TDR且无重大偏差→基本有效；偏差率>TDR或存在重大偏差→无效', '', '', '', '', ''])
autowidth(ws, [14, 44, 8, 12, 10, 12, 10]); wrap_all(ws, 4)

ws = wb.create_sheet('整改建议与复核计划')
write_title(ws, '报告 · 整改建议与复核计划（11项偏差）', 7)
ws.append([])
hdr = ['偏差编号', '责任人', '整改措施', '复核人', '整改时限', '复核要点', '状态']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
FIX_MAP = {
 '金额一致性': ('财务共享中心-付款会计', '供应商红冲重开或差额补开发票，付款前完成三单重新匹配', '财务经理', '付款前'),
 '品类数量': ('采购经理', '与供应商确认短装/超收原因，签订补充协议或退货，调整入库与付款', '仓储主管+财务经理', '验收复核'),
 '发票要素': ('财务共享中心-开票岗', '更正发票税率（9%），红冲重开，维护品类税率编码表', '财务经理', '下张发票'),
 'PO审批链': ('采购总监', '补充缺失审批节点（补签+情况说明），高金额PO启用系统硬控拦截', '内审经理', '下次同类PO'),
 '付款审批链': ('财务总监', '补充缺失付款审批节点，付款系统按价税合计自动匹配审批层级', '内审经理', '下张付款批次'),
}
for r in DEV_ROWS:
    did, pon, snum, ctrl, dim, fact, impact, grade, due = r
    fix = FIX_MAP.get(dim, FIX_MAP['PO审批链'])
    ws.append([did, fix[0], fix[1] + '（偏差事实：' + fact[:60] + '…）', fix[2], due, fix[3], '待整改'])
autowidth(ws, [16, 18, 60, 12, 14, 12, 8]); wrap_all(ws, 4)

ws = wb.create_sheet('口径与复核说明')
write_title(ws, '报告 · 口径说明与复核清单', 2)
ws.append([])
ws.append(['项目', '内容']); style_header(ws, ws.max_row, 2)
for a, b in [
 ('总体口径', '有效PO=附件02状态"正常"120行（剔除作废5+红冲3）；期间=PO下单日期2025-Q4'),
 ('抽样口径', 'S1≥¥100,000全查10笔；S2[¥30,000,¥100,000)按PO号升序k=3,p=3抽15笔；S3<¥30,000按PO号升序k=3,p=3抽21笔；n=46'),
 ('金额口径', '三单金额=PO不含税/验收金额/发票不含税；D=最大两两差，相对率分母=三单最小金额；容差=率≤0.5%或(D≤¥200且率≤10%)'),
 ('数量口径', '数量偏差率=三方数量最大两两差/最大数量；阈值2%/5%/10%'),
 ('审批口径', 'PO审批按不含税金额分级、付款审批按价税合计分级；节点级别按名册L1~L5；不相容=申请人/经办人兼任审批/复核'),
 ('结论口径', 'CTRL-PUR-01：偏差样本3/46=6.52%≤TDR10%→基本有效（最高级重要）；CTRL-PUR-02：偏差样本6/46=13.04%>TDR5%→无效（含重大2项）'),
 ('复核清单', '①样本清单与抽样位置可由附件01 SM-P04复算 ②46笔三单勾稽可由附件02/03/04连接核对 ③审批节点应有性可由附件01分级授权标准+附件05名册核对 ④偏差分级与整改时限见偏差登记表'),
 ('数据来源', '全部结论可由附件01~05独立复算；偏差样本PO号见逐项核验明细（PUR-01=M1/M2/Q1、PUR-02=A1~A6对应PO）'),
]:
    ws.append([a, b])
autowidth(ws, [12, 120, 4]); wrap_all(ws, 4)
wb.save(os.path.join(DEL, '采购三单匹配控制执行测试报告.xlsx')); print('deliverable done')

# ================= 11. stats.json =================
dev_items = []
for s in SAMPLE:
    po = s['po']
    items = []
    if s['amt_grade'] != '无偏差':
        items.append('金额:%s(D=%.2f,率%.2f%%)' % (s['amt_grade'], s['D'], s['arate'] * 100))
    if s['qty_grade'] != '无偏差':
        items.append('数量:%s(率%.2f%%)' % (s['qty_grade'], s['qty_rate'] * 100))
    if s['tax_grade'] != '无偏差':
        items.append('税率:一般')
    if s['po_grade'] != '无偏差':
        items.append('PO审批:%s(%s)' % (s['po_grade'], ';'.join(s['po_items'])))
    if s['pay_grade'] != '无偏差':
        items.append('付款审批:%s(%s)' % (s['pay_grade'], ';'.join(s['pay_items'])))
    if items:
        dev_items.append(dict(po=po['po'], layer=s['layer'], c1=s['c1_grade'], c2=s['c2_grade'], items=items))

stats = dict(
    task_no=TASK_NO, base_date=BASE.isoformat(), period='2025-10-01~2025-12-31',
    raw_po=128, void=5, red=3, population=120,
    layers=dict(high=10, mid=45, low=65),
    sampling=dict(S1='全查10', S2='k=3,p=3→15', S3='k=3,p=3→21', n=46,
                  digit_sum=DIGIT_SUM, conf=0.90, expected_dev=0,
                  n_min_pur01=22, n_min_pur02=45),
    controls=dict(
        CTRL_PUR_01=dict(name='采购三单匹配控制（金额/数量/发票要素）', tdr=0.10,
                         dev_samples=len(c1_dev_samples), rate=round(r1, 4),
                         grades={g: sum(1 for s in c1_dev_samples if s['c1_grade'] == g) for g in ['一般', '重要', '重大']},
                         conclusion=concl1),
        CTRL_PUR_02=dict(name='采购付款分级授权控制（审批链）', tdr=0.05,
                         dev_samples=len(c2_dev_samples), rate=round(r2, 4),
                         grades={g: sum(1 for s in c2_dev_samples if s['c2_grade'] == g) for g in ['一般', '重要', '重大']},
                         conclusion=concl2)),
    deviation_samples=[dict(po=d['po'], layer=d['layer'], c1=d['c1'], c2=d['c2'], items=d['items']) for d in dev_items],
    deviation_sample_n=len(dev_items),
    boundary_clean=[b1['po'], b2['po']],
    design_tags={p['po']: DEV[p['po']] for p in VALID if p['po'] in DEV},
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written; deviation samples=%d' % len(dev_items))
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
