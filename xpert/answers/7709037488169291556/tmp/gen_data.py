#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037488169291556 配置店铺营销组件（P1 meta_hit=true）
# 场景：棉朵BloomBaby 微信小程序商城首页「2027春节年货节」大促版组件配置；
# 楼层排期(F1~F8)+组件预算封顶分配+SKU折扣资格+A/B分流测试。
# 全部派生数字由本脚本重算：覆盖天数/折扣率/成本下限/预算封顶/曝光点击CPC/A-B判定。

import json
import os
import sys
from collections import OrderedDict
from datetime import date

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037488169291556'
BASE_DATE = '2026-12-15'
WARM_START, WARM_END = date(2026, 12, 20), date(2027, 1, 4)    # 预热期 16天
FORM_START, FORM_END = date(2027, 1, 5), date(2027, 2, 5)     # 正式期 32天（除夕）
TOTAL_BUDGET = 300000.0
COST_MULT = 1.30          # RK-02 折后价≥成本×1.30
COVER_DAYS_MIN = 20       # RK-06 库存覆盖≥20天
WARM_DISC = 0.10          # 预热期统一折扣
FORM_DISC = 0.20          # 正式期统一建议折扣（SKU上限从低）
AB_THRESHOLD = 1.10       # RK-10 判定阈值 B≥A×1.10
AB_MIN_EXPO = 10000       # RK-10 单版最小曝光

WARM_DAYS = (WARM_END - WARM_START).days + 1      # 16
FORM_DAYS = (FORM_END - FORM_START).days + 1      # 32

# RK-08 预算比例上限（合计100%）
TYPE_CAP_PCT = {
    'AN-01': 0.04, 'BN-01': 0.18, 'PO-01': 0.12, 'CP-01': 0.20,
    'TM-01': 0.08, 'RP-01': 0.16, 'PS-01': 0.12, 'CV-01': 0.10,
}
TYPE_CAP = {k: TOTAL_BUDGET * v for k, v in TYPE_CAP_PCT.items()}

# 附件03：投放位/楼层日均曝光（UV口径，移动端为主）
PLACEMENT_EXPO = {
    'F1首屏轮播': 50960, 'F2公告条': 52000, 'F3金刚区': 45000,
    'F4会场入口楼层': 40000, 'F5领券楼层': 38000, 'F6商品推荐楼层': 36000,
    'F7人群专属楼层': 14000, 'F8品牌馆内容楼层': 20000,
    '首页触发弹窗位': 15600, 'F1下通栏倒计时位': 52000,
}

RULES = [
    ('RK-01', '组件类型与投放位',
     '组件类型白名单8类：BN-01首屏轮播(F1≤3帧)/AN-01公告条(F2全局≤1条)/PO-01优惠券弹窗(首页触发)/CP-01领券楼层(F5≤3张券)/TM-01倒计时条(F1下通栏每页≤1条)/RP-01商品推荐楼层(F6瀑布流≤20坑位)/PS-01人群专属楼层(F7)/CV-01会场入口楼层(F4)；不得新增类型',
     '8类组件，投放位见左', '全部组件'),
    ('RK-02', '折扣深度上限',
     '预热期SKU折扣≤10%；正式期≤20%；且折后价≥采购成本×1.30；券面额以附件02方案为准不受本条约束',
     '10%/20%/成本×1.30', '含SKU折扣的组件'),
    ('RK-03', '频控上限',
     'PO-01弹窗每访客每会话≤1次、每24h≤2次；CP-01领券楼层同一SKU券每日限领1张；TM-01倒计时每页≤1条；AN-01公告条全局≤1条',
     '频次上限见左', 'PO-01/CP-01/TM-01/AN-01'),
    ('RK-04', '互斥规则',
     '券类优惠（PO-01弹窗券、CP-01领券券）与满减阶梯订单级互斥——同一订单满足满减阶梯时自动抵扣阶梯满减、不再叠加任何券（满减优先）；PO-01券与CP-01券同订单互斥取面额高者；SKU折扣与满减阶梯可叠加（先折后减）；A/B测试期同一用户仅见一个版本',
     '订单互斥+单版本', 'PO-01/CP-01/满减阶梯/A-B'),
    ('RK-05', '楼层排期与生效窗口',
     '组件生效时段须落在活动窗口内（预热期2026-12-20~2027-01-04、正式期2027-01-05~2027-02-05）；楼层版本切换只允许在阶段边界；PS-01人群楼层与TM-01倒计时条仅正式期配置；PO-01-02自2027-01-19起投放以避开A/B测试窗口',
     '时段⊆活动窗口', '全部组件'),
    ('RK-06', '库存门槛',
     '参与折扣的SKU须满足可售库存覆盖天数≥20天（可售库存÷活动期日均销量）；不满足的SKU不得进入折扣类组件，可进入推荐位RP-01常规池',
     '≥20天', '折扣类组件适用SKU'),
    ('RK-07', '人群包映射',
     'PK-01高价值会员→PS-01+CP-01+PO-01；PK-02新客→AN-01+BN-01+CP-01+PO-01；PK-03老客回访→TM-01+RP-01+CV-01+PO-01；PK-04弃购用户→CP-01+RP-01；PK-05孕产期宝妈→PS-01+CV-01+BN-01；AN-01/BN-01/CV-01为站点级曝光组件不受人群包限制',
     '人群映射见左', '全部组件'),
    ('RK-08', '预算分配',
     '各组件类型预算占活动总预算(¥300,000)比例上限：BN-01≤18%、AN-01≤4%、PO-01≤12%、CP-01≤20%、TM-01≤8%、RP-01≤16%、PS-01≤12%、CV-01≤10%（合计100%）；单组件类型合计超上限的按上限封顶，超出部分计入活动备用金不再分配；封顶时按实例顺序（预热实例优先）削减正式期实例',
     '比例上限见左', '全部组件'),
    ('RK-09', '活动SKU池',
     '参与折扣的SKU须：①活动白名单=是；②库存覆盖≥20天(RK-06)；③折扣率≤该SKU正式期折扣上限；④折后价≥采购成本×1.30',
     '四条件同时满足', '折扣类组件适用SKU'),
    ('RK-10', 'A/B分流规则',
     'A/B测试流量=首页全部UV随机分流；同一用户测试期内仅见一个版本；两版本预算按流量比例分配；单版曝光≥10,000才可判定；判定=B版关键指标≥A版×1.10则全量切B，否则回退A；测试结束后版本锁定不得中途切换',
     '阈值1.10/曝光≥10,000', 'A/B组件'),
    ('RK-11', '输出要求',
     '交付xlsx须含组件配置明细、SKU折扣配置表、A-B分流配置、校验说明、口径说明五表；组件配置明细每组件一行：组件ID/类型/投放楼层/生效时段/目标人群/优惠参数/适用SKU数/预算建议/预算校验/CTR假设/预估曝光/预估点击/预估CPC/规则引用',
     '输出结构见左', '交付物'),
]

# 组件实例：id/type/placement/phase/start/end/audience/offer/ctr/sku_cnt/budget_suggest/rules
# ctr=None 表示曝光型（CPM口径）；days 由日期重算
COMPONENTS = [
    # ---- 预热期 ----
    {'id': 'AN-01-01', 'type': 'AN-01', 'placement': 'F2公告条', 'phase': '预热期',
     'start': WARM_START, 'end': WARM_END, 'audience': '全量',
     'offer': '预热开启预告：预热10%OFF+满¥299减¥25', 'ctr': None,
     'sku_cnt': '—', 'budget': 4000.0, 'rules': 'RK-01/03/05/07/08'},
    {'id': 'BN-01-01', 'type': 'BN-01', 'placement': 'F1首屏轮播', 'phase': '预热期',
     'start': WARM_START, 'end': WARM_END, 'audience': '全量',
     'offer': '3帧预热素材：10%OFF预热价+爆款SKU直链', 'ctr': 0.039,
     'sku_cnt': 14, 'budget': 20000.0, 'rules': 'RK-01/02/05/07/08'},
    {'id': 'CP-01-01', 'type': 'CP-01', 'placement': 'F5领券楼层', 'phase': '预热期',
     'start': WARM_START, 'end': WARM_END, 'audience': '全量',
     'offer': '满¥199减¥15券×1张（预热券）', 'ctr': 0.095,
     'sku_cnt': '全场券', 'budget': 30000.0, 'rules': 'RK-01/03/04/05/07/08'},
    {'id': 'PO-01-01', 'type': 'PO-01', 'placement': '首页触发弹窗位', 'phase': '预热期',
     'start': WARM_START, 'end': WARM_END, 'audience': 'PK-02新客',
     'offer': '新人10%OFF券（最高减¥30，每会话≤1次/24h≤2次）', 'ctr': 0.20,
     'sku_cnt': '全场券', 'budget': 22000.0, 'rules': 'RK-01/03/04/05/07/08'},
    {'id': 'RP-01-01', 'type': 'RP-01', 'placement': 'F6商品推荐楼层', 'phase': '预热期',
     'start': WARM_START, 'end': WARM_END, 'audience': '全量',
     'offer': '爆款推荐混排3个折扣SKU', 'ctr': 0.065,
     'sku_cnt': 14, 'budget': 20000.0, 'rules': 'RK-01/05/06/07/08'},
    {'id': 'CV-01-01', 'type': 'CV-01', 'placement': 'F4会场入口楼层', 'phase': '预热期',
     'start': WARM_START, 'end': WARM_END, 'audience': '全量',
     'offer': '年货节预热会场导流', 'ctr': 0.060,
     'sku_cnt': 14, 'budget': 15000.0, 'rules': 'RK-01/05/07/08'},
    # ---- 正式期 ----
    {'id': 'AN-01-02', 'type': 'AN-01', 'placement': 'F2公告条', 'phase': '正式期',
     'start': FORM_START, 'end': FORM_END, 'audience': '全量',
     'offer': '年货节正式开启：SKU最高20%OFF+满¥300减¥40/满¥600减¥90', 'ctr': None,
     'sku_cnt': '—', 'budget': 5000.0, 'rules': 'RK-01/03/05/07/08'},
    {'id': 'BN-01-02', 'type': 'BN-01', 'placement': 'F1首屏轮播', 'phase': '正式期',
     'start': FORM_START, 'end': FORM_END, 'audience': '全量',
     'offer': 'AB-01双版本：A商品直链3帧/B会场导流3帧；判定后全量胜者', 'ctr': 0.050,
     'sku_cnt': 14, 'budget': 40000.0, 'rules': 'RK-01/02/04/05/07/08/10'},
    {'id': 'CP-01-02', 'type': 'CP-01', 'placement': 'F5领券楼层', 'phase': '正式期',
     'start': FORM_START, 'end': FORM_END, 'audience': '全量',
     'offer': 'AB-02双版本：A满¥299减¥30券/B满¥399减¥50券；判定后全量胜者', 'ctr': 0.073,
     'sku_cnt': '全场券', 'budget': 45000.0, 'rules': 'RK-01/03/04/05/07/08/10'},
    {'id': 'PO-01-02', 'type': 'PO-01', 'placement': '首页触发弹窗位', 'phase': '正式期',
     'start': date(2027, 1, 19), 'end': FORM_END, 'audience': 'PK-03老客回访',
     'offer': '老客回馈满¥399减¥40券（避开A/B测试窗，2027-01-19起）', 'ctr': 0.18,
     'sku_cnt': '全场券', 'budget': 12000.0, 'rules': 'RK-01/03/04/05/07/08/10'},
    {'id': 'TM-01-01', 'type': 'TM-01', 'placement': 'F1下通栏倒计时位', 'phase': '正式期',
     'start': date(2027, 1, 15), 'end': FORM_END, 'audience': '全量',
     'offer': '距除夕年货节倒计时（每页≤1条）', 'ctr': 0.032,
     'sku_cnt': '—', 'budget': 15000.0, 'rules': 'RK-01/03/05/07/08'},
    {'id': 'RP-01-02', 'type': 'RP-01', 'placement': 'F6商品推荐楼层', 'phase': '正式期',
     'start': FORM_START, 'end': FORM_END, 'audience': '全量',
     'offer': '折扣SKU+高转化商品混排（瀑布流≤20坑位）', 'ctr': 0.075,
     'sku_cnt': 14, 'budget': 28000.0, 'rules': 'RK-01/05/06/07/08'},
    {'id': 'PS-01-01', 'type': 'PS-01', 'placement': 'F7人群专属楼层', 'phase': '正式期',
     'start': FORM_START, 'end': FORM_END, 'audience': 'PK-01高价值会员+PK-05孕产期宝妈',
     'offer': '会员日加码券楼层+孕产期囤货楼层', 'ctr': 0.11,
     'sku_cnt': '—', 'budget': 31000.0, 'rules': 'RK-01/05/07/08'},
    {'id': 'CV-01-02', 'type': 'CV-01', 'placement': 'F4会场入口楼层', 'phase': '正式期',
     'start': FORM_START, 'end': FORM_END, 'audience': '全量',
     'offer': '年货节主会场导流', 'ctr': 0.085,
     'sku_cnt': 14, 'budget': 13000.0, 'rules': 'RK-01/05/07/08'},
]

# 附件04：活动商品池 20 SKU
# code/name/cat/whitelist/price/cost/daily/stock/cap_formal/cap_warm
SKUS = [
    ('DB-NB01', '云朵Air纸尿裤NB码', '消耗品', True, 199.0, 68.0, 22, 520, 0.20, 0.10),
    ('DB-NB02', '云朵Air纸尿裤S码', '消耗品', True, 189.0, 62.0, 25, 600, 0.20, 0.10),
    ('DB-Pull01', '云朵Air拉拉裤M码', '消耗品', True, 219.0, 74.0, 18, 400, 0.18, 0.10),
    ('DB-Night', '夜用加厚纸尿裤', '消耗品', True, 169.0, 55.0, 15, 280, 0.20, 0.10),
    ('NF-900g', '臻护婴儿奶粉900g', '乳品', True, 329.0, 118.0, 12, 300, 0.20, 0.10),
    ('NF-400g', '臻护婴儿奶粉400g', '乳品', True, 189.0, 72.0, 20, 420, 0.20, 0.10),
    ('NF-Rice', '有机婴儿米粉', '乳品', True, 59.0, 21.0, 30, 640, 0.20, 0.10),
    ('BF-Mix', '辅食料理机', '喂养', True, 399.0, 145.0, 6, 140, 0.15, 0.10),
    ('SC-Cup', '吸管杯250ml', '喂养', True, 89.0, 28.0, 16, 350, 0.20, 0.10),
    ('FF-Bottle', '防胀气奶瓶250ml', '喂养', True, 129.0, 41.0, 14, 320, 0.20, 0.10),
    ('BW-Wash', '婴儿洗发沐浴500ml', '洗护', True, 79.0, 24.0, 28, 620, 0.20, 0.10),
    ('CM-Cream', '护臀膏50ml', '洗护', True, 69.0, 19.0, 18, 330, 0.20, 0.10),
    ('TK-Blocks', '早教积木100pcs', '玩具', True, 159.0, 48.0, 9, 200, 0.20, 0.10),
    ('SW-Ball', '婴儿感统球60cm', '玩具', True, 139.0, 42.0, 8, 170, 0.20, 0.10),
    ('TP-Temp', '婴儿额温枪', '健康', True, 199.0, 62.0, 5, 110, 0.12, 0.10),
    ('HB-Carrier', '婴儿背带', '出行', True, 269.0, 88.0, 7, 160, 0.20, 0.10),
    ('CL-Pyj', '加厚连体睡衣NB', '服饰', True, 119.0, 36.0, 20, 380, 0.20, 0.10),
    ('BB-Car', '轻便婴儿车', '出行', False, 1899.0, 820.0, 4, 90, 0.15, 0.10),
    ('NP-Rail', '婴儿床围护栏', '家居', False, 459.0, 168.0, 3, 70, 0.15, 0.10),
    ('JK-Down', '加厚羽绒服NB', '服饰', False, 199.0, 78.0, 12, 260, 0.15, 0.10),
]

# 附件05：人群包
PACKS = [
    ('PK-01', '高价值会员', '近90天≥3单或累计消费≥¥1,500', 9800,
     '复购率42%；客单¥386；对券与加码活动响应弹性最高',
     'PS-01人群楼层+CP-01领券楼层+PO-01弹窗', '大促核心人群'),
    ('PK-02', '新客（首单<30天或未下单）', '注册未首单或首单<30天', 46000,
     '首单转化率基线2.6%；对轮播/公告/弹窗敏感',
     'AN-01公告条+BN-01轮播+CP-01领券楼层+PO-01弹窗', '拉新主力'),
    ('PK-03', '老客回访', '历史订单≥1且近90天无下单', 31000,
     '加购率11%；对倒计时/会场/回馈券敏感',
     'TM-01倒计时条+RP-01推荐楼层+CV-01会场入口+PO-01弹窗', '唤醒人群'),
    ('PK-04', '弃购用户', '近14天加购未支付≥1次', 12500,
     '挽回率基准8%；对领券楼层与推荐位响应最高',
     'CP-01领券楼层+RP-01推荐楼层', '挽回人群'),
    ('PK-05', '孕产期宝妈', '孕产标签或宝宝0-3岁', 22000,
     '囤货周期长；对纸尿裤/奶粉折扣敏感',
     'PS-01人群楼层+CV-01会场入口+BN-01轮播', '品类核心人群'),
]

# A/B 测试参数
ABS = [
    {'id': 'AB-01', 'component': 'BN-01-02', 'name': '首屏轮播素材方案',
     'window': (FORM_START, date(2027, 1, 11)), 'split': 0.5,
     'metric': '轮播CTR', 'a': ('A版商品直链3帧', 0.042), 'b': ('B版会场导流3帧', 0.051),
     'placement': 'F1首屏轮播', 'switch_date': date(2027, 1, 12)},
    {'id': 'AB-02', 'component': 'CP-01-02', 'name': '领券楼层券面额方案',
     'window': (FORM_START, date(2027, 1, 18)), 'split': 0.5,
     'metric': '领券楼层券点击率', 'a': ('A版满¥299减¥30券', 0.074), 'b': ('B版满¥399减¥50券', 0.069),
     'placement': 'F5领券楼层', 'switch_date': date(2027, 1, 19)},
]


def days_of(c):
    return (c['end'] - c['start']).days + 1


def cap_of(t):
    return TYPE_CAP[t]


def evaluate_budget():
    """按类型聚合建议预算，超上限封顶；封顶时按实例顺序（预热优先）削减后序实例。"""
    by_type = OrderedDict()
    for c in COMPONENTS:
        by_type.setdefault(c['type'], []).append(c)
    released = 0.0
    for t, items in by_type.items():
        total = sum(c['budget'] for c in items)
        cap = cap_of(t)
        if total <= cap + 1e-9:
            for c in items:
                c['budget_final'] = c['budget']
            continue
        over = total - cap
        released += over
        # 预热实例优先保留：按 start 升序保留前面的，最后实例吸收削减
        items_sorted = sorted(items, key=lambda x: (x['start'], x['id']))
        # 从最后一个实例开始削减
        remaining = over
        finals = {c['id']: c['budget'] for c in items}
        for c in reversed(items_sorted):
            reducible = finals[c['id']]
            cut = min(reducible, remaining)
            finals[c['id']] -= cut
            remaining -= cut
            if remaining <= 1e-9:
                break
        assert remaining <= 1e-9, f'{t} 封顶削减不足: remaining={remaining}'
        for c in items:
            c['budget_final'] = finals[c['id']]
    return released


def eval_skus():
    out = []
    for (code, name, cat, wl, price, cost, daily, stock, capf, capw) in SKUS:
        cover = round(stock / daily, 1)
        s = dict(code=code, name=name, cat=cat, wl=wl, price=price, cost=cost,
                 daily=daily, stock=stock, cover=cover, cap_formal=capf, cap_warm=capw)
        reasons = []
        if not wl:
            reasons.append('非活动白名单')
        if cover < COVER_DAYS_MIN:
            reasons.append(f'库存覆盖{cover}天<20天')
        if not reasons:
            s['eligible'] = True
            s['disc_formal'] = min(FORM_DISC, capf)
            s['disc_warm'] = min(WARM_DISC, capw)
            s['after_formal'] = round(price * (1 - s['disc_formal']), 2)
            s['after_warm'] = round(price * (1 - s['disc_warm']), 2)
            s['floor'] = round(cost * COST_MULT, 2)
            s['margin'] = round(s['after_formal'] - s['floor'], 2)
            s['cost_pass'] = s['after_formal'] >= s['floor'] and s['after_warm'] >= s['floor']
            if not s['cost_pass']:
                s['eligible'] = False
                reasons.append('折后价<成本×1.30')
        else:
            s['eligible'] = False
            s['disc_formal'] = s['disc_warm'] = s['after_formal'] = s['after_warm'] = None
            s['floor'] = round(cost * COST_MULT, 2)
            s['margin'] = None
            s['cost_pass'] = None
        s['reasons'] = '；'.join(reasons)
        out.append(s)
    return out


def eval_components(sku_pool):
    eligible_n = sum(1 for s in sku_pool if s['eligible'])
    for c in COMPONENTS:
        c['days'] = days_of(c)
        c['expo_daily'] = PLACEMENT_EXPO[c['placement']]
        c['expo_total'] = c['expo_daily'] * c['days']
        if c['ctr'] is None:
            c['clicks'] = None
            c['cpm'] = round(c['budget_final'] / (c['expo_total'] / 1000), 2)
            c['cpc'] = None
        else:
            c['clicks'] = round(c['expo_total'] * c['ctr'])
            c['cpc'] = round(c['budget_final'] / c['clicks'], 2) if c['clicks'] else None
            c['cpm'] = None
    return eligible_n


def eval_ab():
    for ab in ABS:
        ab['days'] = (ab['window'][1] - ab['window'][0]).days + 1
        ab['expo_total'] = PLACEMENT_EXPO[ab['placement']] * ab['days']
        ab['expo_per_ver'] = round(ab['expo_total'] * ab['split'])
        ab['a_clicks'] = round(ab['expo_per_ver'] * ab['a'][1])
        ab['b_clicks'] = round(ab['expo_per_ver'] * ab['b'][1])
        ab['ratio'] = round(ab['b'][1] / ab['a'][1], 3)
        ab['pass_expo'] = ab['expo_per_ver'] >= AB_MIN_EXPO
        ab['win'] = ab['pass_expo'] and ab['ratio'] >= AB_THRESHOLD
        ab['winner'] = 'B' if ab['win'] else 'A'
        ab['verdict'] = (f"B版{ab['b'][1]*100:.1f}%÷A版{ab['a'][1]*100:.1f}%={ab['ratio']:.3f}"
                         f"{'≥' if ab['ratio'] >= AB_THRESHOLD else '<'}{AB_THRESHOLD}"
                         f"→{'切换B版' if ab['win'] else '回退A版'}")
    return ABS


def write_table(ws, title, headers, rows, widths=None):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(headers))
    for r, row in enumerate(rows, 3):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    if widths:
        autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = ws.cell(row=3, column=1)


def new_book():
    wb = openpyxl.Workbook()
    return wb, wb.active


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


def fmt_date(d):
    return d.isoformat()


def build_attachment1():
    wb, ws = new_book()
    ws.title = '配置规则'
    rows = [(r, n, c, p, s) for r, n, c, p, s in RULES]
    write_table(ws, '棉朵BloomBaby · 微信小程序商城2027春节年货节首页大促版 · 附件01 营销组件配置规则（RK-01~11，唯一判定依据）',
                ['规则编号', '规则名称', '判定口径', '阈值/参数', '适用范围'],
                rows, [9, 20, 100, 22, 20])

    ws = wb.create_sheet('组件类型与投放位')
    rows = [
        ('BN-01', '首屏轮播', 'F1首屏轮播位', '≤3帧/版', '预热3帧+正式AB-01双版本3帧', 'CTR假设见附件02'),
        ('AN-01', '顶部公告条', 'F2公告条位（全局）', '全局≤1条', '预热开启预告/正式开启预告', '曝光型CPM口径'),
        ('PO-01', '优惠券弹窗', '首页触发弹窗位', '每会话≤1次/24h≤2次', 'PO-01-01新客券/PO-01-02老客回馈券', 'CTR假设见附件02'),
        ('CP-01', '领券楼层', 'F5领券楼层', '≤3张券/同SKU券每日限领1张', '预热满199减15/正式AB-02双版本', '领券率假设见附件02'),
        ('TM-01', '倒计时条', 'F1下通栏倒计时位', '每页≤1条', '距除夕倒计时（2027-01-15起）', 'CTR假设见附件02'),
        ('RP-01', '商品推荐楼层', 'F6商品推荐楼层', '瀑布流≤20坑位', '预热爆款/正式折扣混排', 'CTR假设见附件02'),
        ('PS-01', '人群专属楼层', 'F7人群专属楼层', '按人群包定向渲染', 'PK-01会员日加码+PK-05囤货楼层', 'CTR假设见附件02'),
        ('CV-01', '会场入口楼层', 'F4会场入口楼层', '单会场入口卡片', '预热会场/正式主会场', 'CTR假设见附件02'),
    ]
    write_table(ws, '8类组件类型与投放位明细（RK-01）',
                ['组件类型', '组件名称', '投放位', '展示规则', '版本/素材', '指标口径'], rows,
                [10, 14, 20, 26, 40, 22])
    save_wb(wb, os.path.join(ATT, '附件01_首页营销组件配置规则.xlsx'))


def build_attachment2():
    wb, ws = new_book()
    ws.title = '活动方案'
    rows = [
        ('项目', '内容'),
        ('活动名称', '2027春节年货节 · 微信小程序商城首页大促'),
        ('活动窗口', f'预热期{fmt_date(WARM_START)}~{fmt_date(WARM_END)}；正式期{fmt_date(FORM_START)}~{fmt_date(FORM_END)}（除夕）'),
        ('活动总预算', f'¥{TOTAL_BUDGET:,.0f}（市场部建议：预热期¥111,000+正式期¥189,000，须经RK-08上限校验）'),
        ('活动目标', '正式期GMV ¥2,600,000；首页UV→支付转化率≥2.8%；新客占比≥30%；年货节囤货品类（纸尿裤/奶粉/辅食）GMV占比≥45%'),
        ('必配组件', '8类组件类型均须配置：AN-01公告条/BN-01首屏轮播/PO-01弹窗/CP-01领券楼层/TM-01倒计时条/RP-01推荐楼层/PS-01人群楼层/CV-01会场入口'),
        ('折扣机制', 'SKU折扣：预热期统一10%OFF、正式期统一20%OFF（单品折扣上限从低）；满减阶梯：预热期满¥299减¥25、正式期满¥300减¥40/满¥600减¥90（订单级自动，与券类互斥满减优先）；领券楼层券：预热满¥199减¥15、正式A满¥299减¥30/B满¥399减¥50（AB-02）；弹窗券：预热新客10%OFF券、正式老客回馈满¥399减¥40；SKU折扣与满减阶梯可叠加（先折后减）'),
        ('楼层版本排期', '预热版/正式版楼层状态见附件03「楼层版本排期」；组件生效时段见本附件「预算建议」与「组件规划参数」'),
        ('A/B测试计划', 'AB-01首屏轮播素材（2027-01-05~01-11）与AB-02领券券面额（2027-01-05~01-18），参数与判定见附件05「AB测试参数」'),
        ('数据基准', f'{BASE_DATE}；渠道=棉朵BloomBaby微信小程序商城首页（移动端UV占比92%）'),
    ]
    write_table(ws, '棉朵BloomBaby · 2027春节年货节首页大促 · 附件02 活动方案',
                ['项目', '内容'], rows, [16, 120])

    ws = wb.create_sheet('预算建议')
    ws.cell(row=1, column=1, value='市场部预算建议（合计¥300,000，须按RK-08校验）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:F1')
    ws.cell(row=2, column=1, value='建议预算为市场部方案值；单组件类型合计超RK-08上限的按上限封顶，超出部分计入备用金；封顶时预热实例优先保留、正式期实例吸收削减。')
    ws.merge_cells('A2:F2')
    headers = ['组件实例', '组件类型', '阶段', '投放楼层/位', '生效时段', '建议预算(¥)']
    for c, h in enumerate(headers, 1):
        ws.cell(row=4, column=c, value=h)
    style_header(ws, 4, len(headers))
    r = 5
    warm_sum = form_sum = 0.0
    for c in sorted(COMPONENTS, key=lambda x: (x['start'], x['id'])):
        ws.cell(row=r, column=1, value=c['id'])
        ws.cell(row=r, column=2, value=c['type'])
        ws.cell(row=r, column=3, value=c['phase'])
        ws.cell(row=r, column=4, value=c['placement'])
        ws.cell(row=r, column=5, value=f"{fmt_date(c['start'])}~{fmt_date(c['end'])}")
        ws.cell(row=r, column=6, value=c['budget'])
        if c['phase'] == '预热期':
            warm_sum += c['budget']
        else:
            form_sum += c['budget']
        r += 1
    ws.cell(row=r, column=1, value='合计')
    ws.cell(row=r, column=6, value=warm_sum + form_sum)
    style_header(ws, r, 6)
    ws.cell(row=r + 1, column=1, value=f'其中预热期¥{warm_sum:,.0f}、正式期¥{form_sum:,.0f}')
    autowidth(ws, [12, 10, 9, 20, 24, 12])
    wrap_all(ws, min_row=4)

    ws = wb.create_sheet('组件规划参数')
    rows = []
    for c in sorted(COMPONENTS, key=lambda x: (x['start'], x['id'])):
        metric = '曝光型（CPM口径）' if c['ctr'] is None else f"点击型CTR={c['ctr']*100:.1f}%"
        note = ''
        if c['id'] == 'BN-01-02':
            note = 'AB-01判定后全量B版5.1%；加权=(7天×4.65%+25天×5.1%)/32≈5.0%'
        if c['id'] == 'CP-01-02':
            note = 'AB-02判定后全量A版7.4%；加权=(14天×7.15%+18天×7.4%)/32≈7.3%'
        rows.append((c['id'], c['type'], c['placement'], metric, c['offer'][:60], note))
    write_table(ws, '组件CTR假设与指标口径（规划值，供CPC/CPM勾稽）',
                ['组件实例', '组件类型', '投放位', '指标口径', '优惠参数摘要', '备注'],
                rows, [11, 10, 20, 26, 62, 52])
    save_wb(wb, os.path.join(ATT, '附件02_年货节活动方案与预算.xlsx'))


def build_attachment3():
    wb, ws = new_book()
    ws.title = '楼层结构与流量'
    rows = [
        ('F1', '首屏轮播', 50960, '基线CTR 3.8%', 'CTR≥4.5%', '首屏1.2屏内、图750×400、LCP≤1.5s', 'BN-01首屏轮播', '大促主入口'),
        ('F2', '顶部公告条', 52000, '曝光型', '全量触达', '通栏高≤48px、单条≤18字', 'AN-01公告条', '全局'),
        ('F3', '金刚区品类入口', 45000, '基线CTR 11%', 'CTR≥12%', '≤10入口、图标96×96', '—（结构位）', '品类分发'),
        ('F4', '会场入口楼层', 40000, '基线CTR 5.5%', 'CTR≥7%', '卡片图640×320、单入口', 'CV-01会场入口', '会场分发'),
        ('F5', '领券楼层', 38000, '基线领券率8%', '领券率≥11%', '≤3张券卡、首屏可见', 'CP-01领券楼层', '领券转化'),
        ('F6', '商品推荐楼层', 36000, '基线商品点击率6%', '≥8%', '瀑布流≤20坑位、图1:1', 'RP-01推荐楼层', '货找人'),
        ('F7', '人群专属楼层', 14000, '基线CTR 9%', 'CTR≥12%', '按人群包定向渲染', 'PS-01人群楼层', '定向人群'),
        ('F8', '品牌馆内容楼层', 20000, '基线CTR 4%', 'CTR≥5%', '图文卡片、单列', '—（内容位）', '品牌内容'),
        ('—', '首页触发弹窗位', 15600, '基线弹出→点击15%', '弹出→点击≥18%', '每会话≤1次、关闭≥24h冷却', 'PO-01弹窗', '弹窗组件位'),
        ('—', 'F1下通栏倒计时位', 52000, '基线CTR 2.8%', 'CTR≥3.5%', '通栏高≤40px', 'TM-01倒计时', '紧迫感组件位'),
    ]
    write_table(ws, '棉朵BloomBaby · 微信小程序商城首页 · 附件03 楼层结构与流量基线（2026-12月均口径）',
                ['楼层/位', '名称', '日均曝光(UV/次)', '基线指标', '大促版转化目标', '移动端优先约束', '适配组件', '备注'],
                rows, [8, 18, 16, 20, 16, 40, 18, 14])

    ws = wb.create_sheet('楼层版本排期')
    rows = [
        ('预热版', '2026-12-20~2027-01-04',
         'F1预热轮播(3帧10%OFF)/F2预热公告/F3金刚区/F4预热会场/F5预热领券(满199减15)/F6预热推荐/F7人群楼层隐藏/F8品牌馆',
         '预热期6个组件实例生效'),
        ('正式版', '2027-01-05~2027-02-05',
         'F1正式轮播(AB-01)/F2正式公告/F3金刚区/F4正式会场/F5正式领券(AB-02)/F6正式推荐/F7人群楼层上线(PS-01)/F8品牌馆',
         '正式期8个组件实例生效；01-15起F1下挂TM-01；01-19起PO-01-02弹窗上线'),
        ('里程碑', '2027-01-12', 'AB-01判定：B版CTR≥A版×1.10→全量B版', 'BN-01-02版本锁定'),
        ('里程碑', '2027-01-15', 'TM-01倒计时条上线（距除夕倒计时）', 'PO-01-02仍未上线'),
        ('里程碑', '2027-01-19', 'AB-02判定：回退A版满299减30全量；PO-01-02老客回馈弹窗上线（避开测试窗）', 'CP-01-02/PO-01-02版本锁定'),
        ('里程碑', '2027-02-05', '除夕年货节收官，组件全部下线', '活动窗口结束'),
        ('口径', '移动端优先', '首页UV移动端占比92%；所有楼层/组件按移动端首屏优先设计，PC端不单独排期', 'RK-05'),
    ]
    write_table(ws, '首页楼层版本排期（预热版→正式版）',
                ['版本/节点', '日期/区间', '楼层状态', '说明'], rows, [12, 22, 90, 46])
    save_wb(wb, os.path.join(ATT, '附件03_首页楼层结构与流量基线.xlsx'))


def build_attachment4():
    wb, ws = new_book()
    ws.title = '活动商品池'
    ws.cell(row=1, column=1, value='棉朵BloomBaby · 2027春节年货节活动商品池（微信小程序商城可售库存口径，2026-12-15）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:N1')
    ws.cell(row=2, column=1, value='库存覆盖天数=可售库存÷活动期日均销量（RK-06门槛≥20天）；折扣上限为该SKU允许的最大折扣率；白名单=否的SKU不得进入任何折扣组件。').font = openpyxl.styles.Font(size=10)
    ws.merge_cells('A2:N2')
    headers = ['SKU编码', '商品名称', '一级类目', '活动白名单', '建议零售价(¥)', '采购成本(¥)',
               '活动期日均销量(件)', '可售库存(件)', '库存覆盖天数', '正式期折扣上限', '预热期折扣上限']
    for c, h in enumerate(headers, 1):
        ws.cell(row=4, column=c, value=h)
    style_header(ws, 4, len(headers))
    r = 5
    for (code, name, cat, wl, price, cost, daily, stock, capf, capw) in SKUS:
        cover = round(stock / daily, 1)
        vals = [code, name, cat, '是' if wl else '否', price, cost, daily, stock,
                cover, capf, capw]
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    autowidth(ws, [11, 22, 9, 10, 13, 12, 16, 12, 12, 13, 13])
    wrap_all(ws, min_row=4)
    ws.freeze_panes = ws.cell(row=5, column=1)
    save_wb(wb, os.path.join(ATT, '附件04_活动商品池与库存.xlsx'))


def build_attachment5():
    wb, ws = new_book()
    ws.title = '人群包数据'
    ws.cell(row=1, column=1, value='棉朵BloomBaby · 微信小程序商城人群包数据（2026-12-15）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:F1')
    ws.cell(row=2, column=1, value='人群包定义与组件适配按RK-07；规模为站点累计人群数（非UV）。').font = openpyxl.styles.Font(size=10)
    ws.merge_cells('A2:F2')
    headers = ['人群包', '定义', '规模(人)', '近30天行为指标', '适配组件(RK-07)', '备注']
    for c, h in enumerate(headers, 1):
        ws.cell(row=4, column=c, value=h)
    style_header(ws, 4, len(headers))
    r = 5
    for (code, name, define, size, metric, adapts, note) in PACKS:
        vals = [f'{code} {name}', define, size, metric, adapts, note]
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    autowidth(ws, [20, 30, 10, 40, 44, 16])
    wrap_all(ws, min_row=4)
    ws.freeze_panes = ws.cell(row=5, column=1)

    ws = wb.create_sheet('AB测试参数')
    ws.cell(row=1, column=1, value='A/B分流测试参数（RK-10，唯一判定依据）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:L1')
    headers = ['测试编号', '测试组件', '测试名称', '测试窗口', '流量分流', 'A版方案', 'A版指标假设',
               'B版方案', 'B版指标假设', '判定规则', '单版曝光验证', '生效安排']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    r = 4
    for ab in ABS:
        vals = [
            ab['id'], ab['component'], ab['name'],
            f"{fmt_date(ab['window'][0])}~{fmt_date(ab['window'][1])}（{ab['days']}天）",
            f"A{ab['split']*100:.0f}%/B{(1-ab['split'])*100:.0f}%",
            ab['a'][0], f"{ab['metric']}={ab['a'][1]*100:.1f}%",
            ab['b'][0], f"{ab['metric']}={ab['b'][1]*100:.1f}%",
            f"B版{ab['metric']}≥A版×{AB_THRESHOLD}→全量切B，否则回退A",
            f"单版曝光={PLACEMENT_EXPO[ab['placement']]:,}×{ab['days']}×{ab['split']:.0%}={ab['expo_per_ver']:,}≥{AB_MIN_EXPO:,}",
            f"{fmt_date(ab['switch_date'])}起全量{ab['winner']}版",
        ]
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    common = [
        ('公共规则', '流量定义', '首页全部UV随机分流（新老用户同测）；同一用户测试期内仅见一个版本', ''),
        ('公共规则', '预算分配', '测试期内该组件预算按流量比例（50/50）分配至两版本', ''),
        ('公共规则', '互斥', 'A/B版本互斥展示；测试结束后版本锁定不得中途切换', ''),
        ('公共规则', '曝光门槛', f'单版曝光≥{AB_MIN_EXPO:,}才可判定；不满足则延长测试期', ''),
        ('公共规则', '判定阈值', f'B版关键指标≥A版×{AB_THRESHOLD}→切B，否则回退A', ''),
    ]
    for row in common:
        for c, v in enumerate(row + ('',) * (len(headers) - len(row)), 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    autowidth(ws, [10, 12, 18, 24, 12, 26, 18, 26, 18, 34, 40, 22])
    wrap_all(ws, min_row=3)
    ws.freeze_panes = ws.cell(row=4, column=1)
    save_wb(wb, os.path.join(ATT, '附件05_人群包与AB分流数据.xlsx'))


def build_deliverable():
    wb, ws = new_book()
    ws.title = '组件配置明细'
    ws.cell(row=1, column=1, value='棉朵BloomBaby · 2027春节年货节首页大促版 · Sheet1 组件配置明细（14个实例）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:P1')
    headers = ['组件ID', '组件类型', '投放楼层/位', '生效时段', '目标人群', '优惠参数', '适用SKU数',
               '预算建议(¥)', '预算校验(¥)', 'CTR假设', '日均曝光', '生效天数', '预估曝光',
               '预估点击', '预估CPC/CPM(¥)', '规则引用']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    r = 4
    for c in sorted(COMPONENTS, key=lambda x: (x['start'], x['id'])):
        ctr_txt = '—（曝光型）' if c['ctr'] is None else f"{c['ctr']*100:.1f}%"
        cost_txt = f"CPM {c['cpm']:.2f}" if c['cpm'] is not None else f"CPC {c['cpc']:.2f}"
        vals = [c['id'], c['type'], c['placement'],
                f"{fmt_date(c['start'])}~{fmt_date(c['end'])}", c['audience'], c['offer'],
                c['sku_cnt'], c['budget'], c['budget_final'], ctr_txt, c['expo_daily'],
                c['days'], c['expo_total'],
                '—' if c['clicks'] is None else c['clicks'], cost_txt, c['rules']]
        for cc, v in enumerate(vals, 1):
            ws.cell(row=r, column=cc, value=v)
        r += 1
    # 合计行
    ws.cell(row=r, column=1, value='合计')
    ws.cell(row=r, column=8, value=sum(c['budget'] for c in COMPONENTS))
    ws.cell(row=r, column=9, value=sum(c['budget_final'] for c in COMPONENTS))
    style_header(ws, r, len(headers))
    autowidth(ws, [11, 10, 18, 22, 22, 52, 10, 11, 11, 12, 11, 9, 12, 10, 13, 18])
    wrap_all(ws, min_row=3)
    ws.freeze_panes = ws.cell(row=4, column=1)

    ws = wb.create_sheet('SKU折扣配置表')
    ws.cell(row=1, column=1, value='棉朵BloomBaby · 2027春节年货节活动商品池 · Sheet2 SKU折扣配置表（20个SKU）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:P1')
    headers = ['SKU编码', '商品名称', '一级类目', '活动白名单', '建议零售价(¥)', '采购成本(¥)',
               '活动期日均销量(件)', '可售库存(件)', '库存覆盖天数', '正式期折扣率', '预热期折扣率',
               '正式期折后价(¥)', '成本下限(¥)', '成本校验', '是否进入折扣', '剔除原因']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    r = 4
    for s in SKU_EVAL:
        if s['eligible']:
            df = f"{s['disc_formal']*100:.0f}%"
            dw = f"{s['disc_warm']*100:.0f}%"
            vals = [s['code'], s['name'], s['cat'], '是', s['price'], s['cost'], s['daily'],
                    s['stock'], s['cover'], df, dw, s['after_formal'], s['floor'],
                    '通过' if s['cost_pass'] else '未通过', '是', '—']
        else:
            vals = [s['code'], s['name'], s['cat'], '是' if s['wl'] else '否', s['price'], s['cost'],
                    s['daily'], s['stock'], s['cover'], '—', '—', '—', s['floor'], '—',
                    '否', s['reasons']]
        for cc, v in enumerate(vals, 1):
            ws.cell(row=r, column=cc, value=v)
        r += 1
    autowidth(ws, [11, 20, 9, 10, 12, 11, 15, 11, 12, 12, 12, 13, 12, 9, 11, 30])
    wrap_all(ws, min_row=3)
    ws.freeze_panes = ws.cell(row=4, column=1)

    ws = wb.create_sheet('AB分流配置')
    ws.cell(row=1, column=1, value='棉朵BloomBaby · 2027春节年货节首页大促版 · Sheet3 A/B分流测试配置（RK-10）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:L1')
    headers = ['测试编号', '测试组件', '测试名称', '测试窗口', '流量分流', 'A版方案', 'A版指标假设',
               'B版方案', 'B版指标假设', '单版曝光验证', '判定演算', '结论与生效安排']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    r = 4
    for ab in ABS:
        vals = [
            ab['id'], ab['component'], ab['name'],
            f"{fmt_date(ab['window'][0])}~{fmt_date(ab['window'][1])}（{ab['days']}天）",
            f"A{ab['split']*100:.0f}%/B{(1-ab['split'])*100:.0f}%",
            ab['a'][0], f"{ab['metric']}={ab['a'][1]*100:.1f}%（预期点击{ab['a_clicks']:,}）",
            ab['b'][0], f"{ab['metric']}={ab['b'][1]*100:.1f}%（预期点击{ab['b_clicks']:,}）",
            f"{PLACEMENT_EXPO[ab['placement']]:,}×{ab['days']}×{ab['split']:.0%}={ab['expo_per_ver']:,}≥{AB_MIN_EXPO:,}",
            f"{ab['b'][1]*100:.1f}%÷{ab['a'][1]*100:.1f}%={ab['ratio']:.3f}{'≥' if ab['ratio']>=AB_THRESHOLD else '<'}{AB_THRESHOLD}→{'切B' if ab['win'] else '回退A'}",
            f"{fmt_date(ab['switch_date'])}起全量{ab['winner']}版；测试期预算按50/50分配；版本锁定",
        ]
        for cc, v in enumerate(vals, 1):
            ws.cell(row=r, column=cc, value=v)
        r += 1
    autowidth(ws, [10, 12, 18, 24, 12, 26, 24, 26, 24, 36, 30, 34])
    wrap_all(ws, min_row=3)
    ws.freeze_panes = ws.cell(row=4, column=1)

    ws = wb.create_sheet('校验说明')
    ws.cell(row=1, column=1, value='棉朵BloomBaby · 2027春节年货节首页大促版 · Sheet4 校验说明（RK-01~11逐项）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:D1')
    headers = ['规则编号', '规则名称', '校验结论', '备注']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    check_rows = [
        ('RK-01', '组件类型与投放位', '通过', '8类组件齐全，投放位均在白名单内，无新增类型'),
        ('RK-02', '折扣深度上限', '通过', '预热10%≤10%、正式≤20%、折后价≥成本×1.30全部通过'),
        ('RK-03', '频控上限', '通过', '弹窗每会话≤1次/24h≤2次、领券楼层券每日限领1张、倒计时每页≤1条、公告条全局≤1条'),
        ('RK-04', '互斥规则', '通过', '券类与满减阶梯订单级互斥满减优先；PO券与CP券取高者；SKU折扣与阶梯可叠加；A/B单版本'),
        ('RK-05', '楼层排期与生效窗口', '通过', 'PS-01/TM-01仅正式期；PO-01-02自01-19起避开测试窗；全部时段⊆活动窗口'),
        ('RK-06', '库存门槛', '通过', 'DB-Night 18.7天/CM-Cream 18.3天/CL-Pyj 19.0天<20天已剔除折扣'),
        ('RK-07', '人群包映射', '通过', 'PK-01/02/03/05定向组件映射正确；站点级组件全量曝光'),
        ('RK-08', '预算分配', '通过', 'BN-01建议60,000>54,000封顶、CP-01建议75,000>60,000封顶；RP-01=48,000恰=上限不封顶；备用金¥21,000'),
        ('RK-09', '活动SKU池四条件', '通过', '14个SKU进入折扣；3个库存不达标+3个非白名单剔除'),
        ('RK-10', 'A/B分流规则', '通过', '两测试窗口/分流/指标/阈值/曝光门槛合规；AB-01切B、AB-02回退A'),
        ('RK-11', '输出要求', '通过', '五表齐全：组件配置明细/SKU折扣配置表/AB分流配置/校验说明/口径说明'),
    ]
    r = 4
    for row in check_rows:
        for cc, v in enumerate(row, 1):
            ws.cell(row=r, column=cc, value=v)
        r += 1
    autowidth(ws, [10, 20, 10, 100])
    wrap_all(ws, min_row=3)
    ws.freeze_panes = ws.cell(row=4, column=1)

    ws = wb.create_sheet('口径说明')
    ws.cell(row=1, column=1, value='棉朵BloomBaby · 2027春节年货节首页大促版 · Sheet5 口径说明').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:C1')
    headers = ['口径项', '口径内容', '数值/公式']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    final_alloc = sum(c['budget_final'] for c in COMPONENTS)
    reserve = TOTAL_BUDGET - final_alloc
    rows = [
        ('活动窗口', '预热期2026-12-20~2027-01-04（16天）；正式期2027-01-05~2027-02-05（32天，除夕）', '生效天数=结束日-开始日+1'),
        ('预算口径', '市场部建议合计¥300,000；RK-08校验后最终分配见组件配置明细「预算校验」列', f'最终分配¥{final_alloc:,.0f}+备用金¥{reserve:,.0f}=¥{TOTAL_BUDGET:,.0f}'),
        ('封顶规则', '类型合计>上限→封顶；预热实例优先保留、正式期实例吸收削减；释放部分计入备用金不再分配', 'BN-01释放6,000；CP-01释放15,000'),
        ('库存覆盖天数', '可售库存÷活动期日均销量', f'门槛≥{COVER_DAYS_MIN}天（RK-06）'),
        ('折扣率', '正式期=min(20%统一建议,SKU折扣上限)；预热期=min(10%,SKU预热上限)', 'DB-Pull01=18%、BF-Mix=15%、TP-Temp=12%；预热全部10%'),
        ('成本下限', '折后价≥采购成本×1.30（预热/正式两期均校验）', '最低余量SKU=NF-Rice（折后47.20/下限27.30）'),
        ('曝光与点击', '预估曝光=投放位日均曝光×生效天数；预估点击=预估曝光×CTR假设；CPC=预算校验÷预估点击；曝光型组件用CPM=预算÷(曝光/1000)', '曝光基线见附件03；CTR假设见附件02组件规划参数'),
        ('A/B判定', 'B版指标≥A版×1.10且单版曝光≥10,000→切B，否则回退A；测试期预算按50/50分配；结束版本锁定', 'AB-01：5.1%/4.2%=1.214→切B；AB-02：6.9%/7.4%=0.932→回退A'),
        ('CTR假设加权', 'BN-01-02取5.0%=(7天测试期50/50加权4.65%+25天B版5.1%)/32；CP-01-02取7.3%=(14天加权7.15%+18天A版7.4%)/32', '见附件02组件规划参数备注'),
        ('人群映射', '定向组件按RK-07映射；AN-01/BN-01/CV-01站点级全量曝光', 'PK-01~PK-05见附件05'),
    ]
    r = 4
    for row in rows:
        for cc, v in enumerate(row, 1):
            ws.cell(row=r, column=cc, value=v)
        r += 1
    autowidth(ws, [16, 90, 60])
    wrap_all(ws, min_row=3)
    ws.freeze_panes = ws.cell(row=4, column=1)
    save_wb(wb, os.path.join(DEL, '2027春节年货节首页大促版营销组件配置方案.xlsx'))


def write_stats():
    eligible = [s for s in SKU_EVAL if s['eligible']]
    by_type = OrderedDict()
    for c in COMPONENTS:
        by_type.setdefault(c['type'], {'suggest': 0.0, 'final': 0.0, 'cap': cap_of(c['type'])})
        by_type[c['type']]['suggest'] += c['budget']
        by_type[c['type']]['final'] += c['budget_final']
    type_stats = OrderedDict()
    for t, v in by_type.items():
        type_stats[t] = {'cap': v['cap'], 'suggest': round(v['suggest'], 2),
                         'final': round(v['final'], 2),
                         'capped': v['suggest'] > v['cap'] + 1e-9,
                         'released': round(max(0.0, v['suggest'] - v['cap']), 2)}
    final_alloc = sum(c['budget_final'] for c in COMPONENTS)
    reserve = TOTAL_BUDGET - final_alloc
    min_margin = min(eligible, key=lambda s: s['margin'])
    comps_out = OrderedDict()
    for c in COMPONENTS:
        comps_out[c['id']] = {
            'type': c['type'], 'placement': c['placement'], 'phase': c['phase'],
            'start': fmt_date(c['start']), 'end': fmt_date(c['end']), 'days': c['days'],
            'audience': c['audience'], 'offer': c['offer'], 'ctr': c['ctr'],
            'sku_cnt': c['sku_cnt'], 'budget_suggest': c['budget'],
            'budget_final': c['budget_final'], 'expo_daily': c['expo_daily'],
            'expo_total': c['expo_total'], 'clicks': c['clicks'],
            'cpc': c['cpc'], 'cpm': c['cpm'], 'rules': c['rules'],
        }
    skus_out = OrderedDict()
    for s in SKU_EVAL:
        skus_out[s['code']] = {
            'name': s['name'], 'cat': s['cat'], 'whitelist': s['wl'], 'price': s['price'],
            'cost': s['cost'], 'daily': s['daily'], 'stock': s['stock'], 'cover': s['cover'],
            'cap_formal': s['cap_formal'], 'cap_warm': s['cap_warm'],
            'eligible': s['eligible'], 'disc_formal': s['disc_formal'],
            'disc_warm': s['disc_warm'], 'after_formal': s['after_formal'],
            'after_warm': s['after_warm'], 'floor': s['floor'], 'margin': s['margin'],
            'cost_pass': s['cost_pass'], 'reasons': s['reasons'],
        }
    ab_out = OrderedDict()
    for ab in ABS:
        ab_out[ab['id']] = {
            'component': ab['component'], 'name': ab['name'],
            'window': f"{fmt_date(ab['window'][0])}~{fmt_date(ab['window'][1])}",
            'days': ab['days'], 'split': ab['split'], 'metric': ab['metric'],
            'a': ab['a'], 'b': ab['b'], 'expo_per_ver': ab['expo_per_ver'],
            'a_clicks': ab['a_clicks'], 'b_clicks': ab['b_clicks'], 'ratio': ab['ratio'],
            'pass_expo': ab['pass_expo'], 'winner': ab['winner'], 'win': ab['win'],
            'verdict': ab['verdict'], 'switch_date': fmt_date(ab['switch_date']),
        }
    disc_counts = {}
    for s in eligible:
        d = f"{s['disc_formal']*100:.0f}%"
        disc_counts[d] = disc_counts.get(d, 0) + 1
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby微信小程序商城首页2027春节年货节大促版组件配置；楼层排期+组件预算封顶+A/B分流',
        'meta': {
            'meta_hit': True,
            'ability_options_source': '参考包7705057059252129546 ability文本5个条目，去除旧后缀[4/5]后pick全选合成[5/5]',
            'ability_pick': [0, 1, 2, 3, 4],
        },
        'input_counts': {
            'components': len(COMPONENTS),
            'warm_components': sum(1 for c in COMPONENTS if c['phase'] == '预热期'),
            'form_components': sum(1 for c in COMPONENTS if c['phase'] == '正式期'),
            'skus': len(SKUS), 'eligible_skus': len(eligible),
            'packs': len(PACKS), 'ab_tests': len(ABS),
        },
        'window': {'warm': f'{fmt_date(WARM_START)}~{fmt_date(WARM_END)}({WARM_DAYS}天)',
                   'formal': f'{fmt_date(FORM_START)}~{fmt_date(FORM_END)}({FORM_DAYS}天)'},
        'budget': {
            'total': TOTAL_BUDGET,
            'type_caps': {t: {'pct': TYPE_CAP_PCT[t], 'cap': TYPE_CAP[t]} for t in TYPE_CAP_PCT},
            'by_type': type_stats,
            'final_alloc': round(final_alloc, 2),
            'reserve': round(reserve, 2),
            'released': {'BN-01': 6000.0, 'CP-01': 15000.0},
        },
        'components': comps_out,
        'skus': skus_out,
        'discount_summary': {
            'eligible': len(eligible),
            'formal_counts': disc_counts,
            'warm_all': '10%',
            'excluded_inventory': [s['code'] for s in SKU_EVAL if s['eligible'] is False and '库存覆盖' in s['reasons']],
            'excluded_nonwhitelist': [s['code'] for s in SKU_EVAL if s['eligible'] is False and '非活动白名单' in s['reasons']],
            'min_margin_sku': min_margin['code'],
            'min_margin': {'after_formal': min_margin['after_formal'], 'floor': min_margin['floor'],
                           'margin': min_margin['margin']},
        },
        'ab': ab_out,
        'equations': {
            'components': f"14=预热6+正式8；8类组件齐全",
            'budget': f"建议300,000=279,000分配+21,000备用金；BN-01 60,000→54,000(释放6,000)、CP-01 75,000→60,000(释放15,000)",
            'sku': f"20池内=14折扣+3库存剔除(DB-Night 18.7/CM-Cream 18.3/CL-Pyj 19.0<20)+3非白名单(BB-Car/NP-Rail/JK-Down)",
            'discount': f"正式期14个=min(20%,SKU上限)：20%×{disc_counts.get('20%',0)}、18%×{disc_counts.get('18%',0)}、15%×{disc_counts.get('15%',0)}、12%×{disc_counts.get('12%',0)}；预热统一10%",
            'ab01': f"单版曝光50,960×7×50%={ABS[0]['expo_per_ver']:,}≥10,000；5.1%÷4.2%={ABS[0]['ratio']}≥1.10→切B",
            'ab02': f"单版曝光38,000×14×50%={ABS[1]['expo_per_ver']:,}≥10,000；6.9%÷7.4%={ABS[1]['ratio']}<1.10→回退A",
        },
        'boundary_cases': [
            'BN-01-02正式40,000→34,000（类型封顶54,000，预热20,000优先保留）',
            'CP-01-02正式45,000→30,000（类型封顶60,000，预热30,000优先保留）',
            'RP-01合计48,000恰好=上限48,000，不封顶',
            'DB-Pull01正式期18%（SKU上限18%<20%建议）',
            'BF-Mix正式期15%、TP-Temp正式期12%（SKU上限约束）',
            'CL-Pyj覆盖19.0天<20天压线剔除',
            'PO-01-02自2027-01-19起投放避开AB-01/AB-02测试窗口',
            'AB-02判定6.9%<7.4%且比值0.932<1.10→回退A版',
        ],
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


def validate():
    # 组件
    assert len(COMPONENTS) == 14
    assert sum(1 for c in COMPONENTS if c['phase'] == '预热期') == 6
    assert sum(1 for c in COMPONENTS if c['phase'] == '正式期') == 8
    types = {c['type'] for c in COMPONENTS}
    assert types == {'AN-01', 'BN-01', 'PO-01', 'CP-01', 'TM-01', 'RP-01', 'PS-01', 'CV-01'}
    # 预算
    assert abs(sum(c['budget'] for c in COMPONENTS) - 300000.0) < 1e-6
    final_alloc = sum(c['budget_final'] for c in COMPONENTS)
    assert abs(final_alloc - 279000.0) < 1e-6
    assert abs((TOTAL_BUDGET - final_alloc) - 21000.0) < 1e-6
    bn = [c for c in COMPONENTS if c['type'] == 'BN-01']
    assert bn[0]['budget_final'] == 20000.0 and bn[1]['budget_final'] == 34000.0
    cp = [c for c in COMPONENTS if c['type'] == 'CP-01']
    assert cp[0]['budget_final'] == 30000.0 and cp[1]['budget_final'] == 30000.0
    rp = [c for c in COMPONENTS if c['type'] == 'RP-01']
    assert abs(sum(c['budget_final'] for c in rp) - 48000.0) < 1e-6
    # SKU
    eligible = [s for s in SKU_EVAL if s['eligible']]
    assert len(eligible) == 14
    assert len(SKUS) == 20
    excl_inv = sorted(s['code'] for s in SKU_EVAL if not s['eligible'] and '库存覆盖' in s['reasons'])
    excl_nw = sorted(s['code'] for s in SKU_EVAL if not s['eligible'] and '非活动白名单' in s['reasons'])
    assert excl_inv == ['CL-Pyj', 'CM-Cream', 'DB-Night'], excl_inv
    assert excl_nw == ['BB-Car', 'JK-Down', 'NP-Rail'], excl_nw
    dp = next(s for s in eligible if s['code'] == 'DB-Pull01')
    assert dp['disc_formal'] == 0.18
    bf = next(s for s in eligible if s['code'] == 'BF-Mix')
    assert bf['disc_formal'] == 0.15
    tp = next(s for s in eligible if s['code'] == 'TP-Temp')
    assert tp['disc_formal'] == 0.12
    assert all(s['disc_warm'] == 0.10 for s in eligible)
    mm = min(eligible, key=lambda s: s['margin'])
    assert mm['code'] == 'NF-Rice' and mm['margin'] == 19.9
    # A/B
    assert ABS[0]['winner'] == 'B' and ABS[0]['win'] is True
    assert ABS[1]['winner'] == 'A' and ABS[1]['win'] is False
    assert ABS[0]['expo_per_ver'] == 178360
    assert ABS[1]['expo_per_ver'] == 266000
    # CPC 抽查
    bn2 = next(c for c in COMPONENTS if c['id'] == 'BN-01-02')
    assert bn2['clicks'] == 81536 and abs(bn2['cpc'] - 0.42) < 0.01
    an2 = next(c for c in COMPONENTS if c['id'] == 'AN-01-02')
    assert an2['expo_total'] == 1664000 and abs(an2['cpm'] - 3.00) < 0.01
    print('validate OK: 14组件(6+8) 预算279,000+备用21,000 SKU14/20 AB-01切B AB-02回退A')


def main():
    global SKU_EVAL
    released = evaluate_budget()
    SKU_EVAL = eval_skus()
    eligible_n = eval_components(SKU_EVAL)
    eval_ab()
    validate()
    build_attachment1()
    build_attachment2()
    build_attachment3()
    build_attachment4()
    build_attachment5()
    build_deliverable()
    write_stats()
    print(f'eligible_skus={eligible_n} released={released}')


if __name__ == '__main__':
    main()
