#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037529601691455 检验业务控制执行（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby内部审计部双12大促促销价格执行核查——四个促销价格控制点
# （CTRL-P01优惠券核销/CTRL-P02满减叠加/CTRL-P03秒杀价生效/CTRL-P04定金尾款衔接）
# 按95%置信度、可容忍偏差率5%等距抽样，逐单复算实付与页面标价一致性，识别违规单并定级整改。
# 自包含：商品池/券定义/满减档位/秒杀口径/定金尾款规则全部内联；样式复用 tmp/package_template/xlsx_common.py
import json, os, sys, random, datetime as dt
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

RNG = random.Random(20251215)

# ============ 时间锚点与抽样口径 ============
BASE = dt.date(2025, 12, 15)                       # 核查基准日（大促结束后第3天）
S0, S1 = dt.date(2025, 12, 9), dt.date(2025, 12, 12)   # 现货大促期（4天）
DEP_S, DEP_E = dt.date(2025, 11, 20), dt.date(2025, 11, 30)  # 预售定金支付期
FINAL_DUE_TXT = '2025-12-12 24:00'                # 尾款支付截止
SECKILL_S, SECKILL_E = 20, 23                     # 秒杀时段 20:00-23:59
CONF, TOL = 0.95, 0.05                            # 置信度 / 可容忍偏差率
N0 = 59                                           # ⌈ln(0.05)/ln(0.95)⌉=59 零偏差最小样本量

def dt_str(d):
    return d.strftime('%Y-%m-%d %H:%M')

def rand_order_dt():
    d = dt.date(2025, 12, RNG.randint(9, 12))
    return dt.datetime(d.year, d.month, d.day, RNG.randint(8, 23), RNG.randint(0, 59))

def in_seckill_window(d):
    return SECKILL_S <= d.hour <= SECKILL_E

# ============ 商品池（sku, 名称, 品类, 页面标价） ============
PRODUCTS = [
 ('BB-DP-01', '柔护纸尿裤NB码XL40片', '纸尿裤', 189),
 ('BB-DP-02', '弹力裤L码30片', '纸尿裤', 219),
 ('BB-DP-03', '纸尿裤S码36片', '纸尿裤', 169),
 ('BB-DP-04', '拉拉裤M码44片', '纸尿裤', 199),
 ('BB-DP-05', '纸尿裤XL码50片', '纸尿裤', 229),
 ('BB-FD-01', '有机婴儿米粉325g', '婴儿食品', 79),
 ('BB-FD-02', 'NFC果泥吸吸袋120g', '婴儿食品', 32),
 ('BB-FD-03', '益生菌米粉408g', '婴儿食品', 89),
 ('BB-FD-04', '宝宝零食礼包6袋', '婴儿食品', 59),
 ('BB-FD-05', '磨牙棒牛肉味12支', '婴儿食品', 45),
 ('BB-FW-01', '防胀气奶瓶300ml', '喂养用品', 129),
 ('BB-FW-02', '奶瓶清洗刷套装', '喂养用品', 39),
 ('BB-FW-03', '辅食碗勺吸盘套装', '喂养用品', 29),
 ('BB-FW-04', '恒温调奶水壶1.5L', '喂养用品', 159),
 ('BB-FW-05', '吸管杯330ml', '喂养用品', 49),
 ('BB-CS-01', '新生儿连体衣3件套', '服饰鞋帽', 99),
 ('BB-CS-02', '婴儿纯棉T恤2件', '服饰鞋帽', 69),
 ('BB-CS-03', '婴儿学步鞋透气款', '服饰鞋帽', 139),
 ('BB-CS-04', '婴儿帽袜套装', '服饰鞋帽', 45),
 ('BB-CS-05', '婴儿连体爬服加厚', '服饰鞋帽', 119),
 ('BB-HH-01', '婴儿床围四件套', '家居寝具', 159),
 ('BB-HH-02', '纯棉婴儿床单4件', '家居寝具', 189),
 ('BB-HH-03', '恒温婴儿睡袋', '家居寝具', 219),
 ('BB-HH-04', '婴儿云朵毯', '家居寝具', 139),
 ('BB-HH-05', '婴儿床垫透气款', '家居寝具', 899),
 ('BB-PC-01', '婴儿洗发沐浴二合一', '洗护个护', 79),
 ('BB-PC-02', '护臀膏40g', '洗护个护', 59),
 ('BB-PC-03', '纯水湿巾80抽', '洗护个护', 35),
 ('BB-PC-04', '婴儿润肤乳200ml', '洗护个护', 89),
 ('BB-PC-05', '婴儿物理防晒霜', '洗护个护', 99),
 ('BB-TR-01', '轻便婴儿车可坐躺', '出行装备', 1299),
 ('BB-TR-02', '婴儿提篮安全座椅', '出行装备', 899),
 ('BB-TR-03', '婴儿背带腰凳', '出行装备', 399),
 ('BB-TR-04', '推车雨罩蚊帐套装', '出行装备', 129),
 ('BB-TR-05', '多功能婴儿学步车', '出行装备', 599),
 ('BB-PR-01', '婴儿车+提篮+床垫组合', '出行装备', 5200),
 ('BB-PR-02', '婴儿床+床垫+床围组合', '家居寝具', 4599),
 ('BB-PR-03', '婴儿推车豪华版', '出行装备', 3299),
 ('BB-PR-04', '旅行提篮+安全座椅套装', '出行装备', 2099),
 ('BB-PR-05', '婴儿床+床垫套装', '家居寝具', 1299),
]
P = {p[0]: p for p in PRODUCTS}
PR_SKUS = [s for s in P if s.startswith('BB-PR-')]
P01_POOL = [p for p in PRODUCTS if not p[0].startswith('BB-PR-')]          # 券核销：现货全品类35个
# 秒杀商品（sku→秒杀折扣率）
SECKILL = {
 'BB-DP-02': 0.85, 'BB-FD-02': 0.80, 'BB-FW-01': 0.80, 'BB-FD-03': 0.70,
 'BB-CS-01': 0.75, 'BB-CS-03': 0.80, 'BB-CS-05': 0.70, 'BB-HH-03': 0.75,
 'BB-HH-05': 0.65, 'BB-PC-04': 0.80, 'BB-PC-05': 0.70, 'BB-TR-01': 0.75,
 'BB-TR-02': 0.80, 'BB-TR-03': 0.70, 'BB-TR-05': 0.65,
}
P02_POOL = list(P01_POOL)                                                 # 满减叠加：现货全品类（按标价/满减价成交）
P03_POOL = [P[s] for s in SECKILL]                                        # 秒杀价：15个秒杀品
P04_POOL = [P[s] for s in PR_SKUS]                                        # 定金尾款：5个预售组合
assert len(P01_POOL) == 35 and len(P02_POOL) == 35 and len(P03_POOL) == 15 and len(P04_POOL) == 5

# ============ 优惠券定义（code→名称/面额/门槛/范围/有效期/限会员/可秒杀叠加） ============
COUPONS = {
 'Q01': ('全场满300减50券', 50, 300, '全场', '2025-12-01~12-12', False, False),
 'Q02': ('全场满500减100券', 100, 500, '全场', '2025-12-01~12-12', False, False),
 'Q03': ('全场满800减200券', 200, 800, '全场', '2025-12-01~12-12', False, False),
 'Q04': ('全场满2000减500券', 500, 2000, '全场', '2025-12-01~12-12', False, False),
 'Q05': ('纸尿裤品类满199减30券', 30, 199, '纸尿裤', '2025-12-01~12-12', False, False),
 'Q06': ('喂养用品品类满299减40券', 40, 299, '喂养用品', '2025-12-01~12-12', False, False),
 'Q07': ('婴儿食品品类满399减60券', 60, 399, '婴儿食品', '2025-12-01~12-12', False, False),
 'Q08': ('会员专享满150减20券', 20, 150, '全场', '2025-12-01~12-12', True, False),
 'Q09': ('秒杀叠加券满100减10券', 10, 100, '全场', '2025-12-01~12-12', False, True),
 'Q10': ('预售券满300减50券', 50, 300, '全场', '2025-11-20~11-30', False, False),
}

def coupon_applies(code, amount, cat, member, is_seckill):
    nm, face, thr, scope, valid, mem_only, sk_ok = COUPONS[code]
    if code == 'Q09' and not is_seckill:
        return False                      # 秒杀叠加券仅限按秒杀价成交的订单
    if mem_only and not member:
        return False
    if is_seckill and not sk_ok:
        return False
    if scope != '全场' and scope != cat:
        return False
    if amount < thr:
        return False
    return True

def pick_coupon(amount, cat, member, is_seckill):
    cands = [c for c in COUPONS if c != 'Q10' and coupon_applies(c, amount, cat, member, is_seckill)]
    return RNG.choice(cands) if cands else None

# ============ 满减档位（店铺/平台） ============
def shop_tier(amount):
    if amount >= 1200: return ('满1200减200', 200)
    if amount >= 800:  return ('满800减120', 120)
    if amount >= 500:  return ('满500减50', 50)
    return ('无', 0)

def plat_tier(amount):
    if amount >= 1000: return ('满1000减150', 150)
    if amount >= 600:  return ('满600减90', 90)
    if amount >= 300:  return ('满300减40', 40)
    return ('无', 0)

# ============ 定金尾款口径 ============
def deposit_calc(pre_price):
    dep = round(pre_price * 0.10)          # 定金=预售价×10%取整到元
    rebate = round(dep * 1.2)              # 定金膨胀抵扣=定金×1.2
    final = pre_price - rebate             # 尾款=预售价−抵扣额
    return dep, rebate, final, rebate - dep  # 返回 定金/抵扣/尾款/膨胀让利

# ============ 控制点配置 ============
# (ctrl, 名称, 总体N, 样本n, k, 起点, 风险等级)
CONTROLS = {
 'P01': dict(name='优惠券核销规则', N=8640, n=80,  k=108, start=37, risk='中', owner='券平台运营组·林岚（券平台运营经理）'),
 'P02': dict(name='满减叠加规则',     N=5280, n=70,  k=76,  start=12, risk='中低', owner='促销系统组·陈屿（规则引擎负责人）'),
 'P03': dict(name='秒杀价生效',       N=3200, n=100, k=32,  start=8,  risk='高', owner='价格运营组·苏叶（秒杀运营负责人）'),
 'P04': dict(name='定金尾款衔接',     N=2240, n=80,  k=28,  start=21, risk='高', owner='交易履约组·何川（预售系统负责人）'),
}
REVIEWER = '内部审计部·内控复核岗 周正'
REMEDY_DUE = {'重大缺陷': '立即止血（24小时内）+5个工作日内（2025-12-22）提交整改方案+15个工作日内（2026-01-08）完成整改与复测',
              '重要缺陷': '10个工作日内（2025-12-29）完成整改，复核人复核后关闭',
              '一般缺陷': '20个工作日内（2026-01-12）完成整改，纳入下一轮内控巡检验证'}
TAG = {'P01': 'CP', 'P02': 'FJ', 'P03': 'MJ', 'P04': 'YF'}

# ============================================================
# 样本生成：合规行由规则引擎生成，违规行按差异原因注入
# ============================================================
def gen_p01_row(i):
    """CTRL-P01 合规券核销订单"""
    for _ in range(300):
        sku, name, cat, price = RNG.choice(P01_POOL)
        qty = RNG.choice([1, 1, 1, 2, 2, 3])
        amount = round(price * qty, 2)
        member = RNG.random() < 0.35
        is_sk = (sku in SECKILL) and RNG.random() < 0.15
        code = pick_coupon(amount, cat, member, is_sk)
        if code is None:
            continue
        nm, face, thr, scope, valid, mem_only, sk_ok = COUPONS[code]
        pay = round(amount - face, 2)
        t = rand_order_dt()
        return dict(
            seq=i, draw=(i - 1) * CONTROLS['P01']['k'] + CONTROLS['P01']['start'],
            order=f"BB12-CP{i:04d}", time=dt_str(t), raw_t=t,
            sku=sku, name=name, cat=cat, qty=qty, price=price, amount=amount,
            member='是' if member else '否', sk='是' if is_sk else '否',
            coupon=f"{code}｜{nm}｜面额{face}｜门槛{thr}｜{scope}｜{valid}",
            page=pay, re=pay, real=pay, diff=0.0, direction='—', verdict='相符', note='—')
    raise RuntimeError('p01 gen fail')

def gen_p02_row(i):
    """CTRL-P02 合规满减叠加订单（商品金额≥500保证双满减命中）"""
    for _ in range(300):
        sku, name, cat, price = RNG.choice(P02_POOL)
        qty = RNG.choice([1, 2, 2, 3, 3, 4])
        amount = round(price * qty, 2)
        st_name, st_val = shop_tier(amount)
        pt_name, pt_val = plat_tier(amount)
        if st_val == 0 or pt_val == 0:
            continue
        pay = round(amount - st_val - pt_val, 2)
        t = rand_order_dt()
        return dict(
            seq=i, draw=(i - 1) * CONTROLS['P02']['k'] + CONTROLS['P02']['start'],
            order=f"BB12-FJ{i:04d}", time=dt_str(t), raw_t=t,
            sku=sku, name=name, cat=cat, qty=qty, price=price, amount=amount,
            st_due=st_name, st_act=st_val, pt_due=pt_name, pt_act=pt_val,
            page=pay, re=pay, real=pay, diff=0.0, direction='—', verdict='相符', note='—')
    raise RuntimeError('p02 gen fail')

def gen_p03_row(i):
    """CTRL-P03 合规秒杀价订单：时段内未售罄按秒杀价，时段外/售罄按标价"""
    sku, name, cat, price = RNG.choice(P03_POOL)
    rate = SECKILL[sku]
    seckill_price = round(price * rate, 2)
    qty = RNG.choice([1, 1, 1, 2])
    stock = RNG.choice([100, 150, 200, 300, 500])
    soldout = RNG.random() < 0.12
    sold = stock if soldout else RNG.randint(0, stock - 1)
    t = rand_order_dt()
    in_win = in_seckill_window(t)
    # 规则复算：时段内且未售罄→秒杀价；否则→标价
    unit = seckill_price if (in_win and not soldout) else price
    pay = round(unit * qty, 2)
    return dict(
        seq=i, draw=(i - 1) * CONTROLS['P03']['k'] + CONTROLS['P03']['start'],
        order=f"BB12-MJ{i:04d}", time=dt_str(t), raw_t=t,
        sku=sku, name=name, cat=cat, qty=qty, price=price,
        sk_price=seckill_price, rate=rate, stock=stock, sold=sold,
        soldout='是' if soldout else '否', in_win='是' if in_win else '否',
        stack='无', page=pay, re=pay, real=pay, diff=0.0, direction='—', verdict='相符', note='—')

def gen_p04_row(i):
    """CTRL-P04 合规定金尾款订单"""
    sku, name, cat, price = RNG.choice(P04_POOL)
    dep, rebate, final, profit = deposit_calc(price)
    dep_t = dt.datetime(2025, 11, RNG.randint(20, 30), RNG.randint(8, 22), RNG.randint(0, 59))
    r = RNG.random()
    if r < 0.90:      # 已付清
        pay_t = dt.datetime(2025, 12, RNG.randint(10, 12), RNG.randint(8, 23), RNG.randint(0, 59))
        status, dep_st = '已付清', '已付·不可退'
        recv = dep + final
        final_txt = dt_str(pay_t)
    elif r < 0.96:    # 截止前待付
        status, dep_st = '待付尾款（截止前）', '已付·不可退'
        recv = dep
        final_txt = '—'
    else:             # 逾期已取消·定金不退
        status, dep_st = '已取消（尾款逾期）', '不退（已没收）'
        recv = dep
        final_txt = '—'
    due_total = price - profit   # 规则复算应收合计=预售价−膨胀让利
    note = {('已付清'): '—',
            ('待付尾款（截止前）'): '尾款未付，定金与抵扣参数核验相符',
            ('已取消（尾款逾期）'): '尾款逾期已取消，定金不退（没收），执行相符'}[status]
    return dict(
        seq=i, draw=(i - 1) * CONTROLS['P04']['k'] + CONTROLS['P04']['start'],
        order=f"BB12-YF{i:04d}", dep_t=dt_str(dep_t), raw_dep_t=dep_t,
        sku=sku, name=name, cat=cat, price=price,
        dep=dep, rebate=rebate, final=final, profit=profit,
        final_due=FINAL_DUE_TXT, final_pay=final_txt, status=status, dep_st=dep_st,
        page=due_total, re=due_total, recv=recv, diff=0.0, direction='—', verdict='相符', note=note)

# ============================================================
# 违规行（差异注入）：每行含全部复算要素，差异金额=实付−规则复算
# ============================================================
# --- CTRL-P01 优惠券核销：4笔 ---
P01_DEVS = [
 dict(time='2025-12-11 10:24', sku='BB-TR-01', name='轻便婴儿车可坐躺', cat='出行装备', qty=1, price=1299,
      amount=1299, member='否', sk='否',
      coupon='Q04｜全场满2000减500券｜面额500｜门槛2000｜全场｜2025-12-01~12-12',
      page=799, re=1299, real=799, diff=-500.0, direction='实付少收', verdict='不符',
      note='券面门槛2000元，商品金额1299元未达门槛仍核销500元；页面标价与实付一致但均违反门槛规则', cause='券门槛不足仍核销'),
 dict(time='2025-12-12 20:41', sku='BB-TR-02', name='婴儿提篮安全座椅', cat='出行装备', qty=1, price=899,
      amount=899, member='否', sk='否',
      coupon='Q03+Q01｜违规叠加两张店铺券（满800减200+满300减50）｜规则限用1张取面额最大',
      page=699, re=699, real=649, diff=-50.0, direction='实付少收', verdict='不符',
      note='同笔订单叠加两张店铺券，规则限用1张并按面额最大核销（应仅减200）；实付比页面标价少50元', cause='单笔多券叠加'),
 dict(time='2025-12-09 14:07', sku='BB-HH-02', name='纯棉婴儿床单4件', cat='家居寝具', qty=2, price=189,
      amount=378, member='是', sk='否',
      coupon='Q05｜纸尿裤品类满199减30券｜面额30｜门槛199｜纸尿裤｜2025-12-01~12-12',
      page=348, re=378, real=348, diff=-30.0, direction='实付少收', verdict='不符',
      note='品类券仅限纸尿裤品类，本单为家居寝具品类仍核销30元；页面标价与实付一致但均违规', cause='品类券跨品类核销'),
 dict(time='2025-12-10 09:52', sku='BB-FD-01', name='有机婴儿米粉325g', cat='婴儿食品', qty=4, price=79,
      amount=316, member='否', sk='否',
      coupon='Q10｜预售券满300减50券｜面额50｜门槛300｜全场｜2025-11-20~11-30（已过期）',
      page=266, re=316, real=266, diff=-50.0, direction='实付少收', verdict='不符',
      note='预售券有效期至2025-11-30，12-10下单已过期仍核销50元；页面标价与实付一致但均违规', cause='过期券核销'),
]
# --- CTRL-P02 满减叠加：2笔 ---
P02_DEVS = [
 dict(time='2025-12-10 16:33', sku='BB-TR-02', name='婴儿提篮安全座椅', cat='出行装备', qty=1, price=899,
      amount=899, st_due='满800减120', st_act=50, pt_due='满600减90', pt_act=90,
      page=689, re=689, real=759, diff=70.0, direction='实付多收', verdict='不符',
      note='店铺满减命中满800减120档，实按满500减50档计50元；页面应付689元，实付759元多收70元', cause='店铺满减档位取错'),
 dict(time='2025-12-11 21:05', sku='BB-TR-05', name='多功能婴儿学步车', cat='出行装备', qty=2, price=599,
      amount=1198, st_due='满800减120', st_act=120, pt_due='满1000减150', pt_act=0,
      page=928, re=928, real=1078, diff=150.0, direction='实付多收', verdict='不符',
      note='平台跨店满减命中满1000减150档未叠加（实减0），店铺满减120元正常；页面应付928元，实付1078元多收150元', cause='平台满减漏叠加'),
]
# --- CTRL-P03 秒杀价：7笔 ---
P03_DEVS = [
 dict(time='2025-12-10 15:22', sku='BB-TR-03', name='婴儿背带腰凳', cat='出行装备', qty=1, price=399,
      sk_price=round(399*0.70,2), rate=0.70, stock=200, sold=87, soldout='否', in_win='否', stack='无',
      page=399, re=399, real=279.30, diff=-119.70, direction='实付少收', verdict='不符',
      note='15:22非秒杀时段（20:00-23:59）按秒杀价279.30成交，应按标价399；页面标价399元，实付少收119.70元', cause='非秒杀时段按秒杀价成交'),
 dict(time='2025-12-09 20:47', sku='BB-TR-03', name='婴儿背带腰凳', cat='出行装备', qty=1, price=399,
      sk_price=round(399*0.70,2), rate=0.70, stock=200, sold=64, soldout='否', in_win='是', stack='店铺券减50',
      page=279.30, re=279.30, real=229.30, diff=-50.0, direction='实付少收', verdict='不符',
      note='秒杀价商品叠加店铺券减50元，规则禁止任何券与满减叠加；页面应付279.30元，实付少收50元', cause='秒杀价叠加优惠券'),
 dict(time='2025-12-11 22:18', sku='BB-TR-05', name='多功能婴儿学步车', cat='出行装备', qty=1, price=599,
      sk_price=round(599*0.65,2), rate=0.65, stock=200, sold=200, soldout='是', in_win='是', stack='无',
      page=599, re=599, real=389.35, diff=-209.65, direction='实付少收', verdict='不符',
      note='秒杀库存200件已售罄（已售200），仍按秒杀价389.35成交，应恢复标价599或拒单；实付少收209.65元', cause='售罄后仍按秒杀价成交'),
 dict(time='2025-12-12 21:36', sku='BB-TR-02', name='婴儿提篮安全座椅', cat='出行装备', qty=1, price=899,
      sk_price=round(899*0.80,2), rate=0.80, stock=150, sold=52, soldout='否', in_win='是', stack='无',
      page=719.20, re=719.20, real=629.30, diff=-89.90, direction='实付少收', verdict='不符',
      note='该商品秒杀折扣率应为8折（719.20元），实按7折计629.30元；页面应付719.20元，实付少收89.90元', cause='秒杀折扣率执行错误'),
 dict(time='2025-12-11 11:05', sku='BB-TR-01', name='轻便婴儿车可坐躺', cat='出行装备', qty=1, price=1299,
      sk_price=round(1299*0.75,2), rate=0.75, stock=100, sold=41, soldout='否', in_win='否', stack='无',
      page=1299, re=1299, real=974.25, diff=-324.75, direction='实付少收', verdict='不符',
      note='11:05非秒杀时段按秒杀价974.25成交，应按标价1299；页面标价1299元，实付少收324.75元', cause='非秒杀时段按秒杀价成交'),
 dict(time='2025-12-10 20:15', sku='BB-TR-05', name='多功能婴儿学步车', cat='出行装备', qty=1, price=599,
      sk_price=round(599*0.65,2), rate=0.65, stock=200, sold=96, soldout='否', in_win='是', stack='平台满减减40',
      page=389.35, re=389.35, real=349.35, diff=-40.0, direction='实付少收', verdict='不符',
      note='秒杀价商品叠加平台跨店满减40元（商品金额599元命中满300减40档），规则禁止叠加；实付少收40元', cause='秒杀价叠加满减'),
 dict(time='2025-12-11 19:59', sku='BB-TR-02', name='婴儿提篮安全座椅', cat='出行装备', qty=1, price=899,
      sk_price=round(899*0.80,2), rate=0.80, stock=150, sold=88, soldout='否', in_win='否', stack='无',
      page=899, re=899, real=719.20, diff=-179.80, direction='实付少收', verdict='不符',
      note='19:59距秒杀时段开始差1分钟仍按秒杀价719.20成交，应按标价899；页面标价899元，实付少收179.80元', cause='秒杀时段边界外按秒杀价成交'),
]
# --- CTRL-P04 定金尾款：3笔 ---
P04_DEVS = [
 dict(dep_t='2025-11-24 20:14', sku='BB-PR-01', name='婴儿车+提篮+床垫组合', cat='出行装备', price=5200,
      dep=520, rebate=624, final=4576, profit=104,
      final_due=FINAL_DUE_TXT, final_pay='—', status='待发货', dep_st='可退',
      page=5096, re=5096, recv=520, diff=520.0, direction='定金误退风险', verdict='不符',
      note='尾款截止2025-12-12 24:00已过仍未支付，订单未取消且状态为待发货，定金520元被标记为可退；应取消订单+定金没收，定金存在误退敞口520元', cause='尾款逾期未取消且定金误退标记'),
 dict(dep_t='2025-11-26 11:32', sku='BB-PR-05', name='婴儿床+床垫套装', cat='家居寝具', price=1299,
      dep=130, rebate=130, final=1169, profit=0,
      final_due=FINAL_DUE_TXT, final_pay='2025-12-11 15:26', status='已付清', dep_st='已付·不可退',
      page=1273, re=1273, recv=1299, diff=26.0, direction='实付多收', verdict='不符',
      note='定金膨胀抵扣未执行：定金130元应抵扣156元（×1.2），实按130元抵扣，尾款多收26元；页面应收1273元，实收1299元', cause='定金膨胀抵扣未执行'),
 dict(dep_t='2025-11-28 09:47', sku='BB-PR-04', name='旅行提篮+安全座椅套装', cat='出行装备', price=2099,
      dep=210, rebate=231, final=1868, profit=21,
      final_due=FINAL_DUE_TXT, final_pay='2025-12-10 20:03', status='已付清', dep_st='已付·不可退',
      page=2057, re=2057, recv=2078, diff=21.0, direction='实付多收', verdict='不符',
      note='定金抵扣率执行错误：定金210元应抵扣252元（×1.2），实按×1.1抵扣231元，尾款多收21元；页面应收2057元，实收2078元', cause='定金抵扣率计算错误'),
]

# ============================================================
# 组装四个控制点样本
# ============================================================
SAMPLES = {}
for ctrl in ['P01', 'P02', 'P03', 'P04']:
    n = CONTROLS[ctrl]['n']
    comp_n = n - len({'P01': P01_DEVS, 'P02': P02_DEVS, 'P03': P03_DEVS, 'P04': P04_DEVS}[ctrl])
    if ctrl == 'P01':
        gen, devs = gen_p01_row, P01_DEVS
    elif ctrl == 'P02':
        gen, devs = gen_p02_row, P02_DEVS
    elif ctrl == 'P03':
        gen, devs = gen_p03_row, P03_DEVS
    else:
        gen, devs = gen_p04_row, P04_DEVS
    comp = [gen(i + 1) for i in range(comp_n)]
    # 违规行转成与合规行同构的dict（补seq/draw/order占位）
    dev_rows = []
    for j, d in enumerate(devs):
        dd = dict(d)
        dd['raw_t'] = dt.datetime.strptime(d['time'], '%Y-%m-%d %H:%M') if ctrl != 'P04' else None
        dev_rows.append(dd)
    # 合并后按时间排序，统一编号
    merged = comp + dev_rows
    if ctrl == 'P04':
        merged.sort(key=lambda r: r['dep_t'])
    else:
        merged.sort(key=lambda r: r['raw_t'])
    k, start = CONTROLS[ctrl]['k'], CONTROLS[ctrl]['start']
    tag = TAG[ctrl]
    for i, r in enumerate(merged, 1):
        r['seq'] = i
        r['draw'] = (i - 1) * k + start
        r['order'] = f"BB12-{tag}{i:04d}"
    SAMPLES[ctrl] = merged
    dev_n = sum(1 for r in merged if r['verdict'] == '不符')
    diffs = [r['diff'] for r in merged if r['verdict'] == '不符']
    print('%s %s: n=%d 合规%d 违规%d 偏差率=%.2f%% 差异净额=%.2f |差异|合计=%.2f 单笔最大=%.2f' % (
        ctrl, CONTROLS[ctrl]['name'], len(merged), len(merged) - dev_n, dev_n,
        dev_n / len(merged) * 100, sum(diffs), sum(abs(d) for d in diffs), max(abs(d) for d in diffs)))

# ============================================================
# 附件01 促销价格控制规则与抽样方案
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '控制与规则'
write_title(ws, '棉朵BloomBaby · 附件01 促销价格控制规则与测试方案（CTRL-P01~P04，核查基准日%s）' % BASE.isoformat(), 5)
ws.append([])
hdr = ['控制编号', '控制目标', '规则编号', '规则口径', '违规情形示例']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rules = [
 ['CTRL-P01', '优惠券核销控制：大促期店铺券核销符合门槛/范围/有效期/叠加规则', 'PROMO-01-1', '单笔订单限用1张优惠券；符合多张券条件时按面额最大者核销1张', '同笔订单叠加两张店铺券（P01样本）'],
 ['CTRL-P01', '同上', 'PROMO-01-2', '券门槛=商品金额（页面标价×数量，不含运费）≥券面门槛；不足门槛不得核销', '满2000减500券用于1299元订单（P01样本）'],
 ['CTRL-P01', '同上', 'PROMO-01-3', '品类券仅限对应品类商品金额判定，不得跨品类核销', '纸尿裤券用于家居寝具订单（P01样本）'],
 ['CTRL-P01', '同上', 'PROMO-01-4', '会员券限会员账号；秒杀价商品仅"可与秒杀叠加"标注券可用；券抵扣后应付≥0', '非会员使用会员券/秒杀品误用普通券'],
 ['CTRL-P01', '同上', 'PROMO-01-5', '券有效期外不得核销；大促券有效期2025-12-01~12-12，预售券有效期2025-11-20~11-30', '12-10下单使用已过期预售券（P01样本）'],
 ['CTRL-P02', '满减叠加控制：店铺满减与平台跨店满减叠加口径正确', 'PROMO-02-1', '店铺满减阶梯取最高档：商品金额≥500减50/≥800减120/≥1200减200', '命中满800减120档实按满500减50档（P02样本）'],
 ['CTRL-P02', '同上', 'PROMO-02-2', '平台跨店满减取最高档：≥300减40/≥600减90/≥1000减150', '命中满1000减150档未叠加（P02样本）'],
 ['CTRL-P02', '同上', 'PROMO-02-3', '店铺满减+平台跨店满减可叠加；同一层级不重复计减', '双满减漏叠或重复计减'],
 ['CTRL-P02', '同上', 'PROMO-02-4', '秒杀价商品不参与任何满减与券；满减按商品金额（标价×数量）判定档位', '秒杀商品参与满减（归CTRL-P03核查叠加项）'],
 ['CTRL-P03', '秒杀价生效控制：秒杀价仅在规定时段/库存/折扣率下生效', 'PROMO-03-1', '秒杀价仅每日20:00-23:59时段生效；时段外按页面标价成交', '15:22/11:05/19:59按秒杀价成交（P03样本）'],
 ['CTRL-P03', '同上', 'PROMO-03-2', '秒杀价=页面标价×商品维度秒杀折扣率（6.5折~8.5折，商品页标注）', '应8折实按7折（P03样本）'],
 ['CTRL-P03', '同上', 'PROMO-03-3', '秒杀库存售罄后恢复标价或拒单，不得按秒杀价继续成交', '库存200件售罄后仍按秒杀价成交（P03样本）'],
 ['CTRL-P03', '同上', 'PROMO-03-4', '秒杀价商品不叠加任何优惠券与满减', '秒杀价叠加店铺券/平台满减（P03样本）'],
 ['CTRL-P03', '同上', 'PROMO-03-5', '秒杀活动期结束后（2025-12-12 24:00）全部恢复标价', '活动结束后仍按秒杀价成交'],
 ['CTRL-P04', '定金尾款衔接控制：预售定金/抵扣/尾款金额与状态流转正确', 'PROMO-04-1', '定金=预售价×10%（四舍五入到元）；定金不可退', '定金比例或可退标记错误'],
 ['CTRL-P04', '同上', 'PROMO-04-2', '定金膨胀抵扣=定金×1.2计入尾款抵扣额', '膨胀抵扣未执行或抵扣率错（P04样本）'],
 ['CTRL-P04', '同上', 'PROMO-04-3', '尾款=预售价−定金抵扣额；尾款支付截止2025-12-12 24:00', '尾款金额计算错误'],
 ['CTRL-P04', '同上', 'PROMO-04-4', '尾款逾期未付→订单自动取消+定金没收+库存释放，不得发货', '逾期未取消且定金标记可退（P04样本）'],
 ['CTRL-P04', '同上', 'PROMO-04-5', '已付清订单实收合计=定金+尾款=预售价−膨胀让利额（抵扣−定金）', '定金+尾款合计≠预售价−让利'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [12, 40, 14, 72, 44]); wrap_all(ws, 4)

ws2 = wb.create_sheet('抽样方案')
ws2.append(['控制编号', '控制目标', '总体口径', '总体N', '样本n', '抽样方法', '抽样间隔k', '起点序号', '风险等级'])
style_header(ws2, 1, 9)
POP_DESC = {
 'P01': '大促期（2025-12-09~12-12）核销店铺优惠券订单（现货全品类，不含预售券订单）',
 'P02': '大促期同时命中店铺满减与平台跨店满减的叠加订单（按标价/满减价成交、未按秒杀价成交，未叠加券；券订单归CTRL-P01）',
 'P03': '大促期秒杀活动商品成交订单（15个秒杀SKU，含时段内秒杀价成交与时段外标价成交）',
 'P04': '预售定金订单（5个预售组合装，定金期2025-11-20~11-30，尾款截止2025-12-12 24:00）',
}
for c in ['P01', 'P02', 'P03', 'P04']:
    cfg = CONTROLS[c]
    ws2.append([f'CTRL-{c}', cfg['name'], POP_DESC[c], cfg['N'], cfg['n'],
                '等距抽样（系统抽样，按订单序列号排序）', cfg['k'], cfg['start'], cfg['risk']])
ws2.append([])
ws2.append(['抽样口径', '置信度95%、可容忍偏差率5%；零偏差最小样本量n0=⌈ln(1-0.95)/ln(1-0.05)⌉=59，各控制在基线之上按固有风险与总体规模加权取整（中风险80/70、高风险100/80，均≥59）', '', '', '', '', '', '', ''])
ws2.append(['偏差率口径', '偏差率=不符笔数/样本量；>5%判定控制缺陷成立倾向重大；≤5%结合单笔金额、差异合计与同类缺陷数定级', '', '', '', '', '', '', ''])
autowidth(ws2, [12, 22, 60, 9, 8, 26, 12, 10, 10]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('缺陷定级标准')
ws3.append(['缺陷定级', '判定条件', '金额影响口径', '整改时限'])
style_header(ws3, 1, 4)
for r in [
 ['重大缺陷', '偏差率>可容忍率5%；或单笔差异≥¥1,000；或造成资金错付/定金误退等不可逆损失', '单笔差异金额或资金风险敞口', REMEDY_DUE['重大缺陷']],
 ['重要缺陷', '偏差率≤5%但单笔差异≥¥500；或差异金额绝对值合计≥¥500；或同一差异原因缺陷≥3笔', '单笔差异与差异合计', REMEDY_DUE['重要缺陷']],
 ['一般缺陷', '其余情形：偏差率≤5%、单笔差异<¥500、差异合计<¥500、同类缺陷<3笔', '差异金额较小', REMEDY_DUE['一般缺陷']],
]:
    ws3.append(r)
autowidth(ws3, [12, 62, 26, 66]); wrap_all(ws3, 2)

ws4 = wb.create_sheet('整改与复核口径')
ws4.append(['项目', '内容']); style_header(ws4, 1, 2)
for a, b in [
 ('整改责任人', 'CTRL-P01 券平台运营组·林岚（券平台运营经理）；CTRL-P02 促销系统组·陈屿（规则引擎负责人）；CTRL-P03 价格运营组·苏叶（秒杀运营负责人）；CTRL-P04 交易履约组·何川（预售系统负责人）'),
 ('复核人', '内部审计部·内控复核岗 周正（四个控制点统一复核）'),
 ('整改时限', '重大缺陷：立即止血（24小时内）+5个工作日内（2025-12-22）提交整改方案+15个工作日内（2026-01-08）完成整改与复测；重要缺陷：10个工作日内（2025-12-29）整改+复核关闭；一般缺陷：20个工作日内（2026-01-12）整改+下轮巡检验证'),
 ('复测方式', '整改完成后由内审部按原样本口径复测（同一总体重新等距抽样或全查违规类型），偏差率降至≤可容忍率且无新增同类缺陷方可关闭'),
 ('止血措施', 'CTRL-P03秒杀价控制立即核查秒杀引擎时段/库存/叠加开关并回滚错误配置；CTRL-P04立即冻结逾期未取消订单的发货与定金退还标记'),
]:
    ws4.append([a, b])
autowidth(ws4, [14, 120]); wrap_all(ws4, 2)
wb.save(os.path.join(ATT, '附件01_促销价格控制规则与抽样方案.xlsx')); print('att01 done')

# ============================================================
# 附件02~05 样本台账
# ============================================================
def write_ledger(fname, title, ctrl, hdr, rowfn, note_rows):
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '样本台账'
    write_title(ws, title, len(hdr))
    ws.append([])
    ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
    for r in SAMPLES[ctrl]:
        ws.append(rowfn(r))
    autowidth(ws, note_rows)
    wrap_all(ws, 4)
    ws2 = wb.create_sheet('口径说明')
    ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
    for a, b in LEDGER_NOTES[ctrl]:
        ws2.append([a, b])
    autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
    wb.save(os.path.join(ATT, fname)); print(fname, 'done', len(SAMPLES[ctrl]), 'rows')

LEDGER_NOTES = {
 'P01': [
  ('台账口径', 'CTRL-P01优惠券核销控制测试样本80笔（总体8640笔，等距抽样k=108起点37）；大促期2025-12-09~12-12核销店铺券订单'),
  ('抽取序号口径', '抽取序号=（样本序号-1）×108+37，即该笔在总体序列中的位置，可独立复算'),
  ('金额口径', '商品金额=页面标价×数量（不含运费）；页面应付=页面向顾客展示的应付金额；规则复算应付=按PROMO-01-1~5规则重算的应付；差异金额=实付−规则复算应付'),
  ('判定口径', '相符=实付与规则复算一致（容差0.01元）；不符=存在门槛/范围/有效期/叠加任一违规'),
  ('券口径', '券信息格式=券编码｜券名｜面额｜门槛｜适用范围｜有效期；Q10为预售券（有效期11-20~11-30）；秒杀商品标记=本单按秒杀价成交（仅Q09秒杀叠加券可用）'),
 ],
 'P02': [
  ('台账口径', 'CTRL-P02满减叠加控制测试样本70笔（总体5280笔，等距抽样k=76起点12）；同时命中店铺满减与平台跨店满减的订单，未叠加券'),
  ('抽取序号口径', '抽取序号=（样本序号-1）×76+12'),
  ('金额口径', '商品金额=页面标价×数量；店铺满减/平台满减按PROMO-02-1~3档位规则计减；差异金额=实付−规则复算应付'),
  ('判定口径', '相符=实付与规则复算一致；不符=档位取错/漏叠加/重复计减'),
  ('档位口径', '店铺满减：≥500减50/≥800减120/≥1200减200取最高档；平台跨店满减：≥300减40/≥600减90/≥1000减150取最高档；两者可叠加'),
 ],
 'P03': [
  ('台账口径', 'CTRL-P03秒杀价生效控制测试样本100笔（总体3200笔，等距抽样k=32起点8）；秒杀活动商品大促期成交订单'),
  ('抽取序号口径', '抽取序号=（样本序号-1）×32+8'),
  ('金额口径', '秒杀价=页面标价×商品秒杀折扣率；规则复算=时段内（20:00-23:59）且未售罄按秒杀价、否则按标价；差异金额=实付−规则复算'),
  ('判定口径', '相符=实付与规则复算一致；不符=时段外秒杀价/售罄后秒杀价/叠加优惠/折扣率错误/时段边界错误'),
  ('要件口径', '秒杀价生效三要件=时段内+库存未售罄+未叠加任何券与满减；活动期2025-12-09~12-12每日20:00-23:59'),
 ],
 'P04': [
  ('台账口径', 'CTRL-P04定金尾款衔接控制测试样本80笔（总体2240笔，等距抽样k=28起点21）；5个预售组合装订单'),
  ('抽取序号口径', '抽取序号=（样本序号-1）×28+21'),
  ('金额口径', '定金=预售价×10%取整；抵扣=定金×1.2；尾款=预售价−抵扣；规则复算应收合计=预售价−膨胀让利（抵扣−定金）；差异金额=实收合计−规则复算应收合计（逾期未取消件按定金误退敞口计）'),
  ('判定口径', '已付清单：实收合计须=预售价−让利；待付单：定金与抵扣参数须正确；逾期单：须已取消+定金不退；不符=任一要件违反'),
  ('时点口径', '定金支付期2025-11-20~11-30；尾款截止2025-12-12 24:00；逾期未付→取消+定金没收'),
 ],
}

write_ledger('附件02_优惠券核销样本台账.xlsx',
 '棉朵BloomBaby · 附件02 CTRL-P01 优惠券核销样本台账（80笔，等距k=108起点37）', 'P01',
 ['样本序号', '抽取序号', '订单号', '下单时间', 'SKU编码', '商品名称', '品类', '数量', '页面标价', '商品金额',
  '会员标记', '秒杀商品标记', '使用券（编码｜名称｜面额｜门槛｜范围｜有效期）', '页面应付金额', '规则复算应付金额',
  '实付金额', '差异金额（实付−复算）', '差异方向', '判定', '差异说明'],
 lambda r: [r['seq'], r['draw'], r['order'], r['time'], r['sku'], r['name'], r['cat'], r['qty'], r['price'],
            r['amount'], r['member'], r['sk'], r['coupon'], r['page'], r['re'], r['real'], r['diff'],
            r['direction'], r['verdict'], r['note']],
 [12, 10, 18, 14, 11, 18, 10, 6, 9, 10, 8, 12, 52, 11, 13, 10, 14, 10, 8, 60])

write_ledger('附件03_满减叠加样本台账.xlsx',
 '棉朵BloomBaby · 附件03 CTRL-P02 满减叠加样本台账（70笔，等距k=76起点12）', 'P02',
 ['样本序号', '抽取序号', '订单号', '下单时间', 'SKU编码', '商品名称', '品类', '数量', '页面标价', '商品金额',
  '店铺满减（应达档）', '店铺满减（实减）', '平台满减（应达档）', '平台满减（实减）', '秒杀价成交标记',
  '页面应付金额', '规则复算应付金额', '实付金额', '差异金额（实付−复算）', '差异方向', '判定', '差异说明'],
 lambda r: [r['seq'], r['draw'], r['order'], r['time'], r['sku'], r['name'], r['cat'], r['qty'], r['price'],
            r['amount'], r['st_due'], r['st_act'], r['pt_due'], r['pt_act'], '否',
            r['page'], r['re'], r['real'], r['diff'], r['direction'], r['verdict'], r['note']],
 [12, 10, 14, 14, 11, 18, 10, 6, 9, 10, 13, 10, 14, 10, 12, 11, 13, 10, 14, 10, 8, 60])

write_ledger('附件04_秒杀价样本台账.xlsx',
 '棉朵BloomBaby · 附件04 CTRL-P03 秒杀价样本台账（100笔，等距k=32起点8）', 'P03',
 ['样本序号', '抽取序号', '订单号', '下单时间', '是否秒杀时段(20-23点)', 'SKU编码', '商品名称', '品类', '数量',
  '页面标价', '秒杀活动价', '秒杀折扣率', '秒杀库存', '已售数量', '售罄标记', '叠加优惠说明',
  '页面应付金额', '规则复算应付金额', '实付金额', '差异金额（实付−复算）', '差异方向', '判定', '差异说明'],
 lambda r: [r['seq'], r['draw'], r['order'], r['time'], r['in_win'], r['sku'], r['name'], r['cat'], r['qty'],
            r['price'], r['sk_price'], f"{r['rate']:.2f}", r['stock'], r['sold'], r['soldout'], r['stack'],
            r['page'], r['re'], r['real'], r['diff'], r['direction'], r['verdict'], r['note']],
 [12, 10, 14, 14, 18, 11, 18, 10, 6, 9, 10, 10, 9, 9, 8, 12, 11, 13, 10, 14, 10, 8, 60])

write_ledger('附件05_定金尾款样本台账.xlsx',
 '棉朵BloomBaby · 附件05 CTRL-P04 定金尾款样本台账（80笔，等距k=28起点21）', 'P04',
 ['样本序号', '抽取序号', '订单号', '定金支付时间', 'SKU编码', '预售商品', '品类', '预售价', '定金金额(10%)',
  '定金抵扣额(×1.2)', '尾款应付', '尾款截止', '尾款实付时间', '订单状态', '定金状态',
  '页面标示应收合计', '规则复算应收合计', '实收合计(定金+尾款)', '差异金额', '差异方向', '判定', '差异说明'],
 lambda r: [r['seq'], r['draw'], r['order'], r['dep_t'], r['sku'], r['name'], r['cat'], r['price'],
            r['dep'], r['rebate'], r['final'], r['final_due'], r['final_pay'], r['status'], r['dep_st'],
            r['page'], r['re'], r['recv'], r['diff'], r['direction'], r['verdict'], r['note']],
 [12, 10, 14, 16, 11, 22, 10, 9, 11, 13, 10, 18, 16, 14, 14, 13, 13, 14, 10, 12, 8, 60])

# ============================================================
# 缺陷定级
# ============================================================
def causes_of(ctrl):
    return [r['note'] for r in SAMPLES[ctrl] if r['verdict'] == '不符']

def defect_rate(ctrl):
    rows = SAMPLES[ctrl]
    dev = [r for r in rows if r['verdict'] == '不符']
    n = len(rows)
    rate = len(dev) / n
    diffs = [r['diff'] for r in dev]
    maxd = max(abs(d) for d in diffs)
    totd = sum(abs(d) for d in diffs)
    netd = sum(diffs)
    # 同类缺陷=同一差异原因前缀计数（按note首个分句归并）
    cause_cnt = {}
    for r in dev:
        key = r.get('cause', r['note'][:6])
        cause_cnt[key] = cause_cnt.get(key, 0) + 1
    max_same = max(cause_cnt.values()) if cause_cnt else 0
    if rate > TOL or maxd >= 1000:
        grade = '重大缺陷'
    elif maxd >= 500 or totd >= 500 or max_same >= 3:
        grade = '重要缺陷'
    else:
        grade = '一般缺陷'
    return dict(n=n, dev_n=len(dev), rate=rate, diffs=diffs, net=netd, abs_total=totd,
                maxd=maxd, max_same=max_same, grade=grade, dev_rows=dev)

GRADES = {c: defect_rate(c) for c in ['P01', 'P02', 'P03', 'P04']}
for c, g in GRADES.items():
    print('%s 缺陷定级=%s (偏差率%.2f%% 净额%.2f |差异|%.2f 单笔最大%.2f 同类max%d)' % (
        c, g['grade'], g['rate'] * 100, g['net'], g['abs_total'], g['maxd'], g['max_same']))
GRADE_CNT = {g: sum(1 for x in GRADES.values() if x['grade'] == g) for g in ['重大缺陷', '重要缺陷', '一般缺陷']}
print('定级分布=%s' % GRADE_CNT)

DEFECT_DESC = {
 'P01': '券核销规则执行缺陷：门槛不足仍核销大额券、单笔多券叠加、品类券跨品类核销、过期券核销4类违规并存，偏差率5.0%恰达可容忍上限且单笔差异达500元',
 'P02': '满减叠加规则执行缺陷：店铺满减档位取错1笔、平台跨店满减漏叠加1笔，顾客多付合计220元，偏差率2.9%',
 'P03': '秒杀价生效控制系统性缺陷：非时段按秒杀价成交2笔、售罄后按秒杀价成交1笔、秒杀价叠加券/满减2笔、折扣率错误1笔、时段边界错误1笔，偏差率7.0%超可容忍率',
 'P04': '定金尾款衔接缺陷：尾款逾期订单未取消且定金被标记可退（定金520元误退敞口）、定金膨胀抵扣未执行、抵扣率计算错误2笔',
}
RECTIFY = {
 'P01': '①券平台核销引擎增加门槛/品类/有效期/单券四重校验并回放4笔违规单；②对Q04大额券设置单日核销上限与风控告警；③逾期券自动失效任务核查；④10个工作日内完成整改并复测',
 'P02': '①规则引擎满减档位计算逻辑复核修复（命中档位取最高档）；②平台跨店满减叠加开关核查；③对2笔多收订单发起差价退款；④10个工作日内整改并复测',
 'P03': '①立即核查秒杀引擎时段判断/库存锁与叠加开关配置并回滚错误配置（24小时内止血）；②对7笔违规单按标价补差或退款；③时段边界改用服务器时间戳判定；④15个工作日内完成整改与复测',
 'P04': '①立即冻结逾期未取消订单发货与定金退还标记，定金520元按没收口径处理；②预售系统抵扣率（×1.2）与逾期取消任务核查修复；③对2笔多收订单退款差价；④10个工作日内整改并复测',
}

# ============================================================
# deliverable《双12促销价格执行核查报告.xlsx》（5 sheets）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核查总览'
write_title(ws, '棉朵BloomBaby · 双12促销价格执行核查报告 · 核查总览（基准日%s · 规则依据CTRL-P01~P04/PROMO-01~04）' % BASE.isoformat(), 4)
ws.append([])
ws.append(['项目', '结果', '口径/依据', '备注']); style_header(ws, ws.max_row, 4)
tot_n = sum(g['n'] for g in GRADES.values())
tot_dev = sum(g['dev_n'] for g in GRADES.values())
tot_abs = sum(g['abs_total'] for g in GRADES.values())
for a, b, c, d in [
 ['核查对象', '双12大促促销价格执行（现货期2025-12-09~12-12；预售定金期11-20~11-30、尾款截止12-12 24:00）', '审计计划；附件01', '秒杀时段每日20:00-23:59'],
 ['控制点', 'CTRL-P01优惠券核销/CTRL-P02满减叠加/CTRL-P03秒杀价生效/CTRL-P04定金尾款衔接', '附件01控制与规则', '四类促销价格机制全覆盖'],
 ['总体与样本', '总体N合计13,280笔；样本n合计330笔（P01=80/P02=70/P03=100/P04=80）', '附件01抽样方案', '95%置信度/可容忍偏差率5%/等距抽样'],
 ['测试结果', f'违规单{tot_dev}笔（分母{tot_n}，偏差率{tot_dev/tot_n*100:.1f}%）；差异金额绝对值合计{tot_abs:,.2f}元', '附件02~05台账', 'P01=4/P02=2/P03=7/P04=3'],
 ['缺陷定级', '重大缺陷1项（CTRL-P03）/重要缺陷2项（CTRL-P01/P04）/一般缺陷1项（CTRL-P02）', '附件01缺陷定级标准', '定级=偏差率+金额+同类缺陷数'],
 ['整改概览', '重大缺陷24小时止血+15个工作日内整改复测；重要缺陷10个工作日内整改；一般缺陷20个工作日内整改', '附件01整改与复核口径', '责任人/复核人见分控制点结论表'],
]:
    ws.append([a, b, c, d])
autowidth(ws, [12, 60, 30, 52]); wrap_all(ws, 4)

ws = wb.create_sheet('分控制点测试结论')
write_title(ws, '报告 · 四控制点测试结论（样本→偏差→定级→整改推导链）', 17)
ws.append([])
hdr = ['控制编号', '控制目标', '规则依据', '总体N', '样本n', '抽样方法', '置信度', '可容忍偏差率',
       '偏差笔数', '偏差率', '差异金额净额', '差异金额|合计|', '单笔最大|差异|', '测试结论', '缺陷定级', '整改时限', '责任人', '复核人']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
CONCL_TXT = {
 'P01': '控制存在缺陷：偏差率5.0%达可容忍上限，4类券核销违规并存，单笔差异500元',
 'P02': '控制基本有效但存在一般缺陷：2笔满减执行错误致顾客多付220元',
 'P03': '控制存在重大缺陷：偏差率7.0%超可容忍率，秒杀价时段/库存/叠加/折扣率四类失效并存',
 'P04': '控制存在缺陷：定金尾款衔接3处异常，逾期订单未取消+定金误退标记形成520元敞口',
}
for c in ['P01', 'P02', 'P03', 'P04']:
    cfg = CONTROLS[c]; g = GRADES[c]
    ws.append([f'CTRL-{c}', cfg['name'], 'PROMO-0%d' % (int(c[1])), cfg['N'], cfg['n'],
               f"等距抽样k={cfg['k']}起点{cfg['start']}", '95%', '5%',
               g['dev_n'], f"{g['rate']*100:.1f}%", f"{g['net']:.2f}", f"{g['abs_total']:.2f}",
               f"{g['maxd']:.2f}", CONCL_TXT[c], g['grade'], REMEDY_DUE[g['grade']],
               cfg['owner'], REVIEWER])
autowidth(ws, [10, 18, 10, 9, 8, 20, 8, 12, 9, 8, 11, 12, 12, 52, 10, 60, 30, 20]); wrap_all(ws, 4)

ws = wb.create_sheet('违规单明细')
write_title(ws, f'报告 · 违规单明细（{tot_dev}笔，差异金额=实付−规则复算）', 14)
ws.append([])
hdr = ['控制点', '样本序号', '订单号', '下单/支付时间', '商品/SKU', '金额口径', '页面应付/标示', '规则复算',
       '实付/实收', '差异金额', '差异方向', '违规原因', '缺陷定级']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in ['P01', 'P02', 'P03', 'P04']:
    g = GRADES[c]
    for r in g['dev_rows']:
        if c == 'P01':
            ws.append(['CTRL-P01', r['seq'], r['order'], r['time'], f"{r['name']}({r['sku']})×{r['qty']}",
                       f"商品金额{r['amount']:.2f}", r['page'], r['re'], r['real'], r['diff'],
                       r['direction'], r['note'], g['grade']])
        elif c == 'P02':
            ws.append(['CTRL-P02', r['seq'], r['order'], r['time'], f"{r['name']}({r['sku']})×{r['qty']}",
                       f"商品金额{r['amount']:.2f}", r['page'], r['re'], r['real'], r['diff'],
                       r['direction'], r['note'], g['grade']])
        elif c == 'P03':
            ws.append(['CTRL-P03', r['seq'], r['order'], r['time'], f"{r['name']}({r['sku']})×{r['qty']}",
                       f"标价{r['price']:.2f}/秒杀{r['sk_price']:.2f}", r['page'], r['re'], r['real'], r['diff'],
                       r['direction'], r['note'], g['grade']])
        else:
            ws.append(['CTRL-P04', r['seq'], r['order'], f"定金{r['dep_t']}/尾款{r['final_pay']}",
                       f"{r['name']}({r['sku']})", f"预售价{r['price']:.2f}", r['page'], r['re'], r['recv'],
                       r['diff'], r['direction'], r['note'], g['grade']])
autowidth(ws, [10, 8, 14, 26, 26, 22, 12, 10, 10, 10, 12, 70, 10]); wrap_all(ws, 4)

ws = wb.create_sheet('缺陷定级与整改建议')
write_title(ws, '报告 · 缺陷定级与整改建议（4项控制缺陷，定级=偏差率+金额+同类缺陷数）', 10)
ws.append([])
hdr = ['控制编号', '缺陷描述', '涉及笔数', '差异金额净额', '差异金额|合计|', '缺陷定级', '定级依据', '整改措施', '责任人', '整改时限/复核人']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in ['P01', 'P02', 'P03', 'P04']:
    cfg = CONTROLS[c]; g = GRADES[c]
    basis = {'P01': '偏差率5.0%达可容忍上限+单笔差异500元≥500元+差异合计630元≥500元',
             'P02': '偏差率2.9%≤5%、单笔最大150元<500元、差异合计220元<500元、同类缺陷2笔<3笔',
             'P03': '偏差率7.0%>可容忍率5%（重大条件第一条命中）',
             'P04': '偏差率3.75%≤5%但单笔差异520元≥500元+差异合计567元≥500元'}[c]
    ws.append([f'CTRL-{c}', DEFECT_DESC[c], g['dev_n'], f"{g['net']:.2f}", f"{g['abs_total']:.2f}",
               g['grade'], basis, RECTIFY[c], cfg['owner'], f"{REMEDY_DUE[g['grade']]}；复核：{REVIEWER}"])
autowidth(ws, [10, 56, 8, 11, 12, 10, 46, 70, 30, 80]); wrap_all(ws, 4)

ws = wb.create_sheet('口径说明')
write_title(ws, '报告 · 口径说明与数据来源', 2)
ws.append([])
ws.append(['说明项', '内容']); style_header(ws, ws.max_row, 2)
for a, b in [
 ('抽样口径', '总体N：P01=8640/P02=5280/P03=3200/P04=2240（合计13280）；样本n：80/70/100/80（合计330）；等距抽样k=⌈N/n⌉，起点序号37/12/8/21，抽取序号=（样本序号-1)×k+起点'),
 ('置信度口径', '置信度95%、可容忍偏差率5%；零偏差最小样本量n0=⌈ln(0.05)/ln(0.95)⌉=59，各控制按风险等级加权取整（中风险80/70、高风险100/80，均≥59）'),
 ('偏差率口径', '偏差率=不符笔数/样本量；' + '、'.join(
     f"{c}={GRADES[c]['dev_n']}/{GRADES[c]['n']}={GRADES[c]['rate']*100:.1f}%" for c in ['P01', 'P02', 'P03', 'P04']) +
     f"、总体={tot_dev}/{tot_n}={tot_dev/tot_n*100:.1f}%"),
 ('差异金额口径', '差异金额=实付金额−规则复算应付金额（P04为实收合计−规则复算应收合计，逾期未取消件按定金误退敞口计）；正值=实付多收，负值=实付少收'),
 ('缺陷定级口径', '重大=偏差率>5%或单笔≥1000元或不可逆资金损失；重要=单笔≥500元或差异合计≥500元或同类缺陷≥3笔；一般=其余。结果：' +
  '/'.join(f"{c}{GRADES[c]['grade']}" for c in ['P01', 'P02', 'P03', 'P04'])),
 ('整改口径', '重大=24小时止血+5个工作日方案+15个工作日整改复测；重要=10个工作日整改+复核关闭；一般=20个工作日整改+下轮巡检。责任人/复核人/验证方式见分控制点测试结论表'),
 ('数据来源', '全部结论可由附件01（规则与方案）+附件02~05（四控制点样本台账）独立复算；样本台账含页面应付/规则复算/实付三值与逐单差异说明'),
 ('核查局限', '样本为大促期抽样而非全量；时段外与非样本订单未覆盖；建议下一轮对P03秒杀引擎做全量时段日志核查'),
]:
    ws.append([a, b])
autowidth(ws2, [14, 120]); wrap_all(ws2, 2)
wb.save(os.path.join(DEL, '双12促销价格执行核查报告.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = dict(
    base_date=BASE.isoformat(), sale_window=[S0.isoformat(), S1.isoformat()],
    seckill_window='20:00-23:59', dep_window=[DEP_S.isoformat(), DEP_E.isoformat()], final_due=FINAL_DUE_TXT,
    conf=CONF, tolerable=TOL, n0_zero_dev=N0,
    populations={c: CONTROLS[c]['N'] for c in CONTROLS},
    samples={c: dict(n=CONTROLS[c]['n'], k=CONTROLS[c]['k'], start=CONTROLS[c]['start'],
                     risk=CONTROLS[c]['risk']) for c in CONTROLS},
    control_results={c: dict(dev_n=GRADES[c]['dev_n'], rate=round(GRADES[c]['rate'], 4),
                             diff_net=round(GRADES[c]['net'], 2), diff_abs=round(GRADES[c]['abs_total'], 2),
                             max_abs_diff=round(GRADES[c]['maxd'], 2), grade=GRADES[c]['grade'],
                             causes=sorted(set(r.get('cause', '') for r in GRADES[c]['dev_rows'] if r.get('cause'))))
                     for c in GRADES},
    totals=dict(sample_n=tot_n, deviation_n=tot_dev, overall_rate=round(tot_dev / tot_n, 4),
                diff_net=round(sum(g['net'] for g in GRADES.values()), 2),
                diff_abs=round(sum(g['abs_total'] for g in GRADES.values()), 2)),
    grade_counts=GRADE_CNT,
    deviations=[dict(ctrl=c, seq=r['seq'], order=r['order'], time=r.get('time') or r.get('dep_t'),
                     diff=r['diff'], direction=r['direction'], cause=r.get('cause', ''))
                for c in ['P01', 'P02', 'P03', 'P04'] for r in GRADES[c]['dev_rows']],
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
