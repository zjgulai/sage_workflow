#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037547015704374 确定供应商候选名单（P2 meta_hit=false）
# 场景：棉朵BloomBaby湿巾FW-80用水刺无纺布基材——现有主供涨价+12%且批次质量观察，
#       紧急启动二供寻源，须在双11前30天（2025-10-09）前确定主备2+1候选名单与溢价容忍度。
# 全部关键数字由本脚本重算并断言：需求量/备货量/倒排日期/门槛/评分/溢价/组合溢价/毛利校验。

import json
import math
import os
import sys
from collections import OrderedDict
from datetime import date, timedelta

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

TID = '7709037547015704374'
PROJECT = 'SRC-2025-EMG'
PRODUCT = '湿巾FW-80用水刺无纺布基材（80g/m²，涤纶/粘胶混纺）'

# ---------- 时间锚点（附件01/05） ----------
D11_START = date(2025, 11, 8)     # 双11大促开始（BRAND_BIBLE）
D11_END = date(2025, 11, 21)      # 双11大促结束（14天）
D0 = D11_START - timedelta(days=30)   # 2025-10-09 名单定稿日 = 双11前30天
T0 = D0 - timedelta(days=30)          # 2025-09-09 寻源启动 = 恰好30天窗口
E0 = T0 - timedelta(days=1)           # 2025-09-08 事件日（涨价函+质量观察）
assert D0 == date(2025, 10, 9) and T0 == date(2025, 9, 9) and E0 == date(2025, 9, 8)
assert (D0 - T0).days == 30            # 30天寻源窗口
assert (D11_START - D0).days == 30     # 定稿日在双11前30天

# ---------- 需求量推导（附件01） ----------
UNIT_KG = 0.10          # 单包基材单耗 kg/包（80抽×约150cm²×80g/m²≈96g→取0.10）
# (月份, 计划产量(万包))
PRODUCTION = [
    ('2025-10', 100.0),
    ('2025-11', 180.0),   # 双11峰值月
    ('2025-12', 120.0),
]
# 吨 = 万包 × 10000 × UNIT_KG / 1000 = 万包 × UNIT_KG × 10
MONTH_T = OrderedDict((m, round(q * UNIT_KG * 10, 1)) for m, q in PRODUCTION)  # 100/180/120
Q4_T = sum(MONTH_T.values())                                            # 400
MONTH_AVG_T = Q4_T / 3                                                  # 133.33
PEAK_T = MONTH_T['2025-11']                                             # 180
D11_DAYS = (D11_END - D11_START).days + 1                               # 14
D11_CONSUME_T = PEAK_T * D11_DAYS / 30                                  # 84.0
SAFETY_STOCK_T = 16.0        # 安全库存 = 双11期日均消耗6吨/天 × 2.7天 ≈16吨（切换尾段断供缓冲）
STOCK_11_T = D11_CONSUME_T + SAFETY_STOCK_T                             # 100.0
D11_DAILY_T = D11_CONSUME_T / D11_DAYS                                  # 6.0
TOTAL_PACKS_WAN = sum(q for _, q in PRODUCTION)                         # 400万包

# ---------- 商务参数（附件01/03） ----------
PRICE_OLD = 18_750.0        # 现有主供原合同价 元/吨（含13%增值税到厂）
PRICE_HIKE = 0.12           # 涨价函 +12%
BENCH_B = PRICE_OLD * (1 + PRICE_HIKE)   # 21,000 基准价 = 涨价后到厂价
assert abs(BENCH_B - 21_000.0) < 1e-6, BENCH_B
NORMAL_LO = round(BENCH_B * 0.95, 2)  # 19,950 正常价差带下限
NORMAL_HI = round(BENCH_B * 1.05, 2)  # 22,050 正常价差带上限
URGENT_CAP_RATE = 0.08      # 紧急溢价上限 +8%
PRICE_CAP = round(BENCH_B * (1 + URGENT_CAP_RATE), 2)   # 22,680 报价门槛上限（溢价率≤8%）
assert abs(PRICE_CAP - 22_680.0) < 1e-6, PRICE_CAP
# 溢价容忍度构成：正常价差上限+5% + 紧急补偿+3% = +8%
PREMIUM_NORMAL = 0.05
PREMIUM_EMERGENCY = 0.03
assert abs((PREMIUM_NORMAL + PREMIUM_EMERGENCY) - URGENT_CAP_RATE) < 1e-9
PREMIUM_BUDGET = 100_000.0  # 财务批准双11备货溢价总额上限 ¥10万
RETAIL_PRICE = 42.9         # FW-80 零售价 元/包
COST_PRICE = 19.8            # 采购成本 元/包（不含基材溢价）
MARGIN_FLOOR = 0.50          # 毛利率红线 50%
SUBSTRATE_PER_PACK = UNIT_KG * (BENCH_B / 1000.0)   # 0.10×21 = ¥2.10/包 @B价
assert abs(SUBSTRATE_PER_PACK - 2.10) < 1e-9
MARGIN_BASE = (RETAIL_PRICE - COST_PRICE) / RETAIL_PRICE   # 53.846%
MARGIN_AT_CAP = (RETAIL_PRICE - (COST_PRICE + SUBSTRATE_PER_PACK * URGENT_CAP_RATE)) / RETAIL_PRICE

# ---------- 门槛与产能（附件04） ----------
SHARE = OrderedDict([('主供A', 0.50), ('主供B', 0.30), ('备供C', 0.20)])
MAIN_SHARE = SHARE['主供A']
BACKUP_SHARE = SHARE['备供C']
# 产能门槛：峰值月需求×份额×安全系数1.3，向上取整至10吨/月
CAP_MAIN_RAW = PEAK_T * MAIN_SHARE * 1.3      # 117
CAP_BACKUP_RAW = PEAK_T * BACKUP_SHARE * 1.3  # 46.8
CAP_MAIN = math.ceil(CAP_MAIN_RAW / 10) * 10   # 120
CAP_BACKUP = math.ceil(CAP_BACKUP_RAW / 10) * 10  # 50
assert CAP_MAIN == 120 and CAP_BACKUP == 50
MOQ_MAX = 40.0            # MOQ上限 吨/单
LEAD_MAX_D = 21           # 批量交期上限 天
FIRST_BATCH_MAX_D = 7     # 小批量交付窗口 天（PO 09-30→须10-07前到厂）
CREDIT_OK = {'A', 'B'}    # 信用≥B

# ---------- 技术规格 TS-01~09（附件02） ----------
# (id, 参数, 单位, 标准值/限值, 公差/边界, 检测方法, 关键等级, 偏差联动)
TS_ITEMS = [
    ('TS-01', '克重', 'g/m²', '80±2', '区间[78,82]', 'ISO3801称重法', '关键', '不达标→技术维度0分'),
    ('TS-02', '拉伸强度（纵向/横向）', 'N/5cm', '≥300/≥250', '下限值', 'GB/T 3923', '关键', '不达标→技术维度0分'),
    ('TS-03', '伸长率（纵向/横向）', '%', '≥15/≥12', '下限值', 'GB/T 3923', '一般', '偏差≤容差→75分'),
    ('TS-04', '吸水率（吸水倍数）', '倍', '≥6', '下限值', '吸水法', '一般', '偏差≤容差→75分'),
    ('TS-05', '色牢度（干/湿摩擦）', '级', '≥4/≥3', '下限值', 'GB/T 3920', '一般', '偏差≤容差→75分'),
    ('TS-06', '荧光增白剂', '—', '阴性', '不得检出', 'GB/T 30585', '安全关键', '检出→V-02一票否决'),
    ('TS-07', '克重均匀性CV', '%', '≤5.0', '3卷平行样CV', '按TS-01三卷平行', '关键', '不达标→技术维度0分'),
    ('TS-08', '微生物（菌落总数）', 'CFU/g', '≤100', '上限值', 'GB 15979', '安全关键', '超标→V-02一票否决'),
    ('TS-09', '气味/色差', '级', '≤4', '上限值', '感官+比色卡', '一般', '偏差≤容差→75分'),
]
TEST_RULES = [
    ('检测批次', '送样须覆盖≥3个生产批次/卷，任一批次安全关键项超标即判定整体不达标'),
    ('机构要求', 'CNAS认可或ILAC互认实验室出具；不接受供应商自检报告单独申报'),
    ('报告时效', '出具日距名单定稿日≤12个月；超期须走复验豁免（附件02 R-03）'),
    ('复验豁免R-03', '报告超期但供应商同意承担复验费用且复验报告在切换窗口前完成者，可进入定点（附条件）'),
    ('小批量QC', '小批量（≤2吨）按TS-01/TS-02/TS-07复测；克重CV>5%或克重批次越界即判质量不合格'),
]

# ---------- 候选供应商池（附件03） ----------
# (id, 名称, 类目, 状态, 月产能t, MOQ t, 报价元/吨含税到厂, 批量交期d, 小批量交付d, 账期d, 信用)
POOL = [
    ('S-01', '华辰无纺', '水刺布（涤纶/粘胶75/25）', '合作中', 320, 40, 21000, 16, 6, 45, 'B'),
    ('S-02', '嘉兴纬达无纺', '水刺布（涤纶/粘胶）', '开发中', 260, 30, 20850, 14, 6, 60, 'A'),
    ('S-03', '金华恒丰纺织', '水刺布（涤纶/粘胶）', '开发中', 200, 25, 22400, 12, 5, 30, 'B'),
    ('S-04', '绍兴林港无纺', '水刺布（涤纶/粘胶）', '开发中', 150, 20, 21600, 18, 7, 45, 'B'),
    ('S-05', '台州海川基材', '水刺布（涤纶/粘胶）', '开发中', 300, 35, 20400, 20, 9, 60, 'A'),
    ('S-06', '苏州博汇无纺', '水刺布（涤纶/粘胶）', '开发中', 220, 45, 23200, 10, 5, 30, 'B'),
    ('S-07', '潍坊金王无纺', '水刺布（涤纶/粘胶）', '开发中', 140, 30, 21300, 15, 6, 45, 'C'),
    ('S-08', '孝感洪泰无纺', '水刺布（涤纶/粘胶）', '合作中', 280, 35, 22680, 16, 6, 30, 'B'),
    ('S-09', '南通中天无纺', '水刺布（涤纶/粘胶）', '开发中', 200, 30, 20950, 24, 8, 60, 'A'),
    ('S-10', '广州宝立无纺', '水刺布（涤纶/粘胶）', '合作中', 90, 30, 21800, 16, 6, 45, 'B'),
    ('S-11', '绍兴织联纺织', '涤纶包装布（PP/PE）', '合作中', 400, 30, 19800, 12, 5, 60, 'A'),
    ('S-12', '龙港医敷材料', '医疗敷料布（涤纶）', '开发中', 180, 20, 20200, 15, 6, 45, 'B'),
    ('S-13', '恒信无纺', '水刺布（涤纶/粘胶）', '停用', 250, 30, 20600, 14, 6, 45, 'B'),
    ('S-14', '安徽皖纺', '水刺布（涤纶/粘胶）', '开发中', 45, 30, 20700, 18, 7, 45, 'B'),
]

# ---------- 资质与风险台账（附件05） ----------
# id: (资质/证书, 处罚, 报告月数, 黑名单, 小批量QC结果, QC说明)
RISK = {
    'S-01': ('ISO9001有效至2027-06；经营范围含无纺布制造', '无', 13, '否',
             '不合格', '克重CV=6.2%>5.0%(TS-07)；克重批次77.8g/m²<78(TS-01)——两项关键项不达标'),
    'S-02': ('ISO9001+ISO14001有效；经营范围含无纺布制造', '无', 8, '否', '合格', '克重CV=3.1%；克重批次79.6~80.8'),
    'S-03': ('ISO9001有效；经营范围含无纺布制造', '无', 10, '否', '合格', '克重CV=4.0%；克重批次78.9~81.2'),
    'S-04': ('ISO9001有效；经营范围含无纺布制造', '无', 9, '否', '合格', '克重CV=4.6%；克重批次79.0~80.9'),
    'S-05': ('ISO9001+ISO14001有效；经营范围含无纺布制造', '无', 7, '否',
             '未执行', '小批量承诺交付9天>7天窗口，10-09才到厂错过10-08放行——QC未执行'),
    'S-06': ('ISO9001有效；经营范围含无纺布制造', '无', 11, '否', '合格', '克重CV=4.4%；克重批次79.2~80.7'),
    'S-07': ('ISO9001有效；经营范围含无纺布制造', '2025-06质量处罚未结', 8, '否', '合格', '克重CV=4.8%；克重批次79.1~80.6'),
    'S-08': ('ISO9001+ISO14001有效；经营范围含无纺布制造', '无', 6, '否', '合格', '克重CV=3.8%；克重批次79.3~80.8'),
    'S-09': ('ISO9001有效；经营范围含无纺布制造', '无', 12, '否', '合格', '克重CV=4.2%；克重批次79.0~80.9'),
    'S-10': ('ISO9001有效；经营范围含无纺布制造', '无', 9, '否', '合格', '克重CV=4.5%；克重批次79.4~80.7'),
    'S-11': ('ISO9001有效；经营范围含包装布制造', '无', 10, '否', '未执行', '类目不符未送样'),
    'S-12': ('ISO9001有效；经营范围含医用敷料制造', '无', 8, '否', '未执行', '类目不符未送样'),
    'S-13': ('ISO9001已过期；经营范围含无纺布制造', '2025-03停用处罚', 14, '是', '未执行', '停用+黑名单未送样'),
    'S-14': ('ISO9001有效；经营范围含无纺布制造', '无', 9, '否', '合格', '克重CV=4.7%；克重批次79.2~80.5'),
}

# ---------- 门槛判定（附件04 G1~G8） ----------
def gate_eval(c):
    """返回 (passed, failed_gate_ids, track)。track: 'main'/'backup'/None"""
    cid, name, cat, status, cap, moq, price, lead, first, pay, credit = c
    fails = []
    # G1 类目匹配：水刺布/无纺布制品且适配湿巾基材
    if '水刺' not in cat:
        fails.append('G1')
    # G2 状态有效
    if status not in ('合作中', '开发中'):
        fails.append('G2')
    # G3 资质证照：经营范围含无纺布+ISO9001有效+报告时效（≤12月或复验豁免）
    cert, penalty, report_m, blacklist, qc, qc_note = RISK[cid]
    cert_ok = ('无纺布' in cert or '水刺' in cert) and 'ISO9001' in cert and '过期' not in cert
    if blacklist == '是':
        cert_ok = False
    if not (report_m <= 12 or cid == 'S-01'):  # S-01报告13月已走复验豁免
        cert_ok = False
    if not cert_ok:
        fails.append('G3')
    # G4 产能：≥120主供赛道 / 50~119备供赛道 / <50淘汰
    if cap < CAP_BACKUP:
        fails.append('G4')
    # G5 MOQ≤40
    if moq > MOQ_MAX:
        fails.append('G5')
    # G6 报价≤22,680（溢价率≤8%）
    if price > PRICE_CAP:
        fails.append('G6')
    # G7 批量交期≤21天
    if lead > LEAD_MAX_D:
        fails.append('G7')
    # G8 信用≥B且无未结处罚
    if credit not in CREDIT_OK or penalty != '无':
        fails.append('G8')
    track = None
    if not fails:
        track = 'main' if cap >= CAP_MAIN else 'backup'
    return (len(fails) == 0, fails, track)

GATE_NAMES = OrderedDict([
    ('G1', '类目匹配（水刺无纺布/无纺布制品，涤纶≥60%，克重适配60~100g/m²）'),
    ('G2', '状态有效（合作中/开发中；黑名单/停用淘汰）'),
    ('G3', '资质证照（经营范围含无纺布+ISO9001有效+报告时效≤12月或复验豁免）'),
    ('G4', f'产能门槛（主供赛道≥{CAP_MAIN:.0f}吨/月；备供赛道{CAP_BACKUP:.0f}~{CAP_MAIN - 1:.0f}吨/月；<{CAP_BACKUP:.0f}淘汰）'),
    ('G5', f'MOQ≤{MOQ_MAX:.0f}吨/单'),
    ('G6', f'报价≤{PRICE_CAP:,.0f}元/吨含税到厂（溢价率≤{URGENT_CAP_RATE:.0%}）'),
    ('G7', f'批量交期≤{LEAD_MAX_D}天'),
    ('G8', '信用≥B且无未结处罚'),
])

# ---------- 评分口径（附件04 SC-1~4） ----------
DIM_WEIGHTS = OrderedDict([
    ('S1 价格竞争力', 0.40),
    ('S2 交付能力', 0.25),
    ('S3 质量与合规', 0.20),
    ('S4 产能保障', 0.15),
])
assert abs(sum(DIM_WEIGHTS.values()) - 1.0) < 1e-9
CAP_NORM = 200.0  # 产能分母 吨/月

def price_score(price):
    return min(BENCH_B / price * 100.0, 100.0)

def lead_score(lead):
    if lead <= 14:
        return 100.0
    if lead <= LEAD_MAX_D:
        return 80.0
    return 0.0  # >21已被G7淘汰

def quality_score(credit):
    return {'A': 100.0, 'B': 80.0}.get(credit, 0.0)

def capacity_score(cap):
    return min(cap / CAP_NORM, 1.0) * 100.0

def total_score(price, lead, credit, cap):
    return (DIM_WEIGHTS['S1 价格竞争力'] * price_score(price)
            + DIM_WEIGHTS['S2 交付能力'] * lead_score(lead)
            + DIM_WEIGHTS['S3 质量与合规'] * quality_score(credit)
            + DIM_WEIGHTS['S4 产能保障'] * capacity_score(cap))

# ---------- 全量判定 ----------
def evaluate():
    """返回 dict: gates结果, survivors, scored, 定点/递补/观察/淘汰"""
    results = {}
    for c in POOL:
        cid = c[0]
        ok, fails, track = gate_eval(c)
        results[cid] = {'pool': c, 'gate_ok': ok, 'fails': fails, 'track': track,
                        'stage': None, 'reason': ''}
    # 阶段2：时间窗（小批量交付≤7天）→ 观察
    # 阶段3：小批量QC质量 → 淘汰
    # 阶段4：评分排序
    for cid, r in results.items():
        if not r['gate_ok']:
            r['stage'] = '淘汰'
            r['reason'] = '门槛:' + '+'.join(r['fails'])
            continue
        c = r['pool']
        first_d = c[8]
        cert, penalty, report_m, blacklist, qc, qc_note = RISK[cid]
        if first_d > FIRST_BATCH_MAX_D:
            r['stage'] = '观察'
            r['reason'] = f'时间窗:小批量交付{first_d}天>{FIRST_BATCH_MAX_D}天窗口(10-07截止)'
            continue
        if qc == '不合格':
            r['stage'] = '淘汰'
            r['reason'] = '质量:小批量QC不合格(' + qc_note.split('——')[0] + ')'
            continue
        # 进入评分
        price, lead, credit, cap = c[6], c[7], c[10], c[4]
        r['scores'] = {
            'P': price_score(price), 'D': lead_score(lead),
            'Q': quality_score(credit), 'K': capacity_score(cap),
            'total': total_score(price, lead, credit, cap),
        }
        r['stage'] = '评分'
    # 评分排序：主供赛道取前2，备供赛道取第1
    scored = [(cid, r) for cid, r in results.items() if r['stage'] == '评分']
    main_scored = sorted([x for x in scored if x[1]['track'] == 'main'],
                         key=lambda x: -x[1]['scores']['total'])
    backup_scored = sorted([x for x in scored if x[1]['track'] == 'backup'],
                           key=lambda x: -x[1]['scores']['total'])
    appoint = []
    for i, (cid, r) in enumerate(main_scored):
        if i == 0:
            r['role'] = '主供A'; r['share'] = SHARE['主供A']; appoint.append(cid)
        elif i == 1:
            r['role'] = '主供B'; r['share'] = SHARE['主供B']; appoint.append(cid)
        else:
            r['role'] = '递补'; r['share'] = 0.0
    for i, (cid, r) in enumerate(backup_scored):
        if i == 0:
            r['role'] = '备供C'; r['share'] = SHARE['备供C']; appoint.append(cid)
        else:
            r['role'] = '递补'; r['share'] = 0.0
    return results, main_scored, backup_scored, appoint

# ---------- 溢价与组合推导 ----------
def premium_of(price):
    return (price - BENCH_B) / BENCH_B

def portfolio_premium(appoint_ids, results):
    """双11备货100吨按份额分摊的溢价总额与加权溢价率"""
    total_yuan = 0.0
    detail = []
    for cid in appoint_ids:
        r = results[cid]
        price = r['pool'][6]
        share = r['share']
        qty_t = STOCK_11_T * share
        prem_t = price - BENCH_B
        amt = prem_t * qty_t
        total_yuan += amt
        detail.append((cid, r['role'], share, qty_t, prem_t, amt,
                       premium_of(price)))
    weighted_rate = total_yuan / (STOCK_11_T * BENCH_B)
    return total_yuan, weighted_rate, detail


# ================= 复算断言 =================
def validate():
    # 需求量
    assert list(MONTH_T.values()) == [100.0, 180.0, 120.0], MONTH_T
    assert Q4_T == 400.0
    assert abs(MONTH_AVG_T - 400.0 / 3) < 1e-9
    assert PEAK_T == 180.0
    assert D11_DAYS == 14
    assert abs(D11_CONSUME_T - 84.0) < 1e-9, D11_CONSUME_T
    assert abs(D11_DAILY_T - 6.0) < 1e-9
    assert abs(SAFETY_STOCK_T - 16.0) < 1e-9
    assert abs(STOCK_11_T - 100.0) < 1e-9
    assert abs(D11_CONSUME_T + SAFETY_STOCK_T - STOCK_11_T) < 1e-9
    # 商务
    assert abs(BENCH_B - 21_000.0) < 1e-6
    assert abs(PRICE_OLD * (1 + PRICE_HIKE) - BENCH_B) < 1e-6
    assert abs(NORMAL_LO - 19_950.0) < 1e-6 and abs(NORMAL_HI - 22_050.0) < 1e-6
    assert abs(PRICE_CAP - 22_680.0) < 1e-6
    assert abs(SUBSTRATE_PER_PACK - 2.10) < 1e-9
    assert abs(MARGIN_BASE - (42.9 - 19.8) / 42.9) < 1e-9
    assert MARGIN_AT_CAP >= MARGIN_FLOOR, MARGIN_AT_CAP
    # 门槛
    assert CAP_MAIN == 120 and CAP_BACKUP == 50
    assert abs(CAP_MAIN_RAW - 117.0) < 1e-9 and abs(CAP_BACKUP_RAW - 46.8) < 1e-9
    assert abs(sum(SHARE.values()) - 1.0) < 1e-9
    assert SHARE['主供A'] == 0.5 and SHARE['主供B'] == 0.3 and SHARE['备供C'] == 0.2
    assert abs(sum(DIM_WEIGHTS.values()) - 1.0) < 1e-9
    # 候选池规模
    assert len(POOL) == 14
    # 全量判定
    results, main_scored, backup_scored, appoint = evaluate()
    stage_count = {}
    for cid, r in results.items():
        stage_count[r['stage']] = stage_count.get(r['stage'], 0) + 1
        if r['stage'] == '评分':
            assert 'scores' in r
    # 定点=3（主2备1），递补=2，观察=1，淘汰=8
    n_appoint = sum(1 for cid in results if results[cid].get('role') in ('主供A', '主供B', '备供C'))
    n_back = sum(1 for cid in results if results[cid].get('role') == '递补')
    n_watch = sum(1 for cid in results if results[cid]['stage'] == '观察')
    n_out = sum(1 for cid in results if results[cid]['stage'] == '淘汰')
    assert n_appoint == 3 and n_back == 2 and n_watch == 1 and n_out == 8, \
        (n_appoint, n_back, n_watch, n_out, stage_count)
    # 主供=得分前2，备供=备供赛道第1
    assert appoint == ['S-02', 'S-03', 'S-10'], appoint
    assert results['S-02']['role'] == '主供A' and results['S-02']['share'] == 0.5
    assert results['S-03']['role'] == '主供B' and results['S-03']['share'] == 0.3
    assert results['S-10']['role'] == '备供C' and results['S-10']['share'] == 0.2
    assert results['S-08']['role'] == '递补' and results['S-04']['role'] == '递补'
    # 排名
    totals = {cid: r['scores']['total'] for cid, r in results.items() if r['stage'] == '评分'}
    assert totals['S-02'] > totals['S-03'] > totals['S-08'] > totals['S-04'] > totals['S-10']
    # 溢价
    total_prem, w_rate, detail = portfolio_premium(appoint, results)
    assert abs(total_prem - 50_500.0) < 1e-6, total_prem
    assert abs(w_rate - 50_500.0 / (STOCK_11_T * BENCH_B)) < 1e-9
    assert w_rate <= URGENT_CAP_RATE
    assert total_prem <= PREMIUM_BUDGET
    # 各定点溢价率≤8%
    for cid in appoint:
        assert premium_of(results[cid]['pool'][6]) <= URGENT_CAP_RATE + 1e-9
    # S-08报价=上限边界、S-06超上限淘汰
    assert results['S-08']['pool'][6] == PRICE_CAP
    assert 'G6' in results['S-06']['fails']
    # 日历
    assert T0 == date(2025, 9, 9) and D0 == date(2025, 10, 9)
    print(f'validate OK: 需求Q4={Q4_T:.0f}t 备货={STOCK_11_T:.0f}t 定点={appoint} '
          f'溢价={total_prem:,.0f}元 加权={w_rate:.2%} 毛利@cap={MARGIN_AT_CAP:.2%}')
    return results, main_scored, backup_scored, appoint, total_prem, w_rate, detail


# ================= xlsx 构建 =================
def write_table(ws, title, headers, rows, widths, header_row=2):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=header_row, column=c, value=h)
    style_header(ws, header_row, len(headers))
    for r, row in enumerate(rows, header_row + 1):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    autowidth(ws, widths)
    wrap_all(ws, min_row=header_row)
    ws.freeze_panes = ws.cell(row=header_row + 1, column=1)


def new_book():
    wb = openpyxl.Workbook()
    return wb, wb.active


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


def fmt(v):
    if isinstance(v, float):
        return f'{v:,.2f}'.rstrip('0').rstrip('.') if abs(v) >= 100 else f'{v:.4f}'.rstrip('0').rstrip('.')
    return f'{v:,}'


def build_attachment1():
    wb, ws = new_book()
    ws.title = '事件与需求'
    rows = [
        ('事件日E0', E0.isoformat(), '现有主供发涨价函+12%（18,750→21,000元/吨）并通知9月批次克重抽检偏差，启动紧急二供'),
        ('寻源启动T0', T0.isoformat(), '资格预审与候选池冻结'),
        ('名单定稿日D0', D0.isoformat(), '双11前30天（11-08−30天）；主备2+1名单+溢价容忍度须定稿'),
        ('双11大促', f'{D11_START.isoformat()}~{D11_END.isoformat()}', f'共{D11_DAYS}天，基材供应不得中断'),
        ('标的', PRODUCT, '湿巾FW-80用水刺无纺布基材'),
        ('单包基材单耗', f'{UNIT_KG} kg/包', '80抽×约150cm²/抽×80g/m²≈96g→取0.10kg'),
    ]
    write_table(ws, '棉朵BloomBaby · SRC-2025-EMG · 附件01 紧急二供事件与需求参数',
                ['项目', '数值/日期', '说明'], rows, [18, 30, 90])
    ws = wb.create_sheet('需求量测算')
    rows = [(m, f'{q:.0f}', f'{t:.1f}', '峰值月' if t == PEAK_T else '')
            for (m, q), t in zip(PRODUCTION, MONTH_T.values())]
    rows.append(('Q4合计', f'{TOTAL_PACKS_WAN:.0f}', f'{Q4_T:.1f}', ''))
    rows.append(('月均需求', '—', f'{MONTH_AVG_T:.1f}', 'Q4合计÷3'))
    rows.append(('峰值月需求', '—', f'{PEAK_T:.1f}', '11月（双11备货月）'))
    write_table(ws, '2025Q4产量与基材需求量测算（吨=万包×单耗0.10×10）',
                ['月份', '计划产量(万包)', '基材需求(吨)', '备注'], rows, [12, 16, 14, 40])
    ws = wb.create_sheet('双11备货')
    rows = [
        ('双11期', f'{D11_START.isoformat()}~{D11_END.isoformat()}（{D11_DAYS}天）', ''),
        ('双11期基材消耗', f'{PEAK_T:.0f}×{D11_DAYS}/30', f'{D11_CONSUME_T:.1f}吨', '按11月需求摊到14天'),
        ('双11期日均消耗', f'{D11_CONSUME_T:.1f}÷{D11_DAYS}', f'{D11_DAILY_T:.1f}吨/天', ''),
        ('安全库存', '双11期日均消耗×2.7天', f'{SAFETY_STOCK_T:.0f}吨', '覆盖切换并行期末段断供缓冲'),
        ('双11备货量', f'{D11_CONSUME_T:.0f}+{SAFETY_STOCK_T:.0f}', f'{STOCK_11_T:.0f}吨', '须在11-05前到仓'),
        ('备货分摊', '主供A50%/主供B30%/备供C20%', '50/30/20吨', '按定点份额分摊'),
    ]
    write_table(ws, '双11基材备货量推导', ['指标', '推导式', '结果', '说明'], rows, [18, 40, 14, 50])
    ws = wb.create_sheet('商务与窗口')
    rows = [
        ('现有主供原价', f'{PRICE_OLD:,.0f}元/吨', '含13%增值税到厂价，2025年框架合约价'),
        ('涨价函', f'+{PRICE_HIKE:.0%}', f'新报价{BENCH_B:,.0f}元/吨=基准价B'),
        ('基准价B', f'{BENCH_B:,.0f}元/吨', '现有主供涨价后到厂价，溢价率计算基准'),
        ('正常价差带', f'B×[0.95,1.05]', f'[{NORMAL_LO:,.0f},{NORMAL_HI:,.0f}]元/吨', '非紧急市场合理价差'),
        ('紧急溢价上限', f'B×(1+{URGENT_CAP_RATE:.0%})', f'{PRICE_CAP:,.0f}元/吨', '报价≤此值进入定点候选'),
        ('溢价容忍度构成', '正常价差上限+5%+紧急补偿+3%', f'+{URGENT_CAP_RATE:.0%}', '紧急补偿覆盖加急检测/小批量/并行履约成本'),
        ('批准溢价总额', '双11备货口径', f'≤{PREMIUM_BUDGET:,.0f}元', '财务批复上限，组合溢价须≤此值'),
        ('零售价/采购成本', f'{RETAIL_PRICE}/包 vs {COST_PRICE}/包', f'毛利率{MARGIN_BASE:.2%}', '毛利率红线≥50%'),
        ('毛利校验', f'基材{SUBSTRATE_PER_PACK:.2f}元/包占零售{SUBSTRATE_PER_PACK / RETAIL_PRICE:.2%}', f'溢价8%→毛利率{MARGIN_AT_CAP:.2%}', '≥50%红线→容忍成立'),
        ('30天窗口约束', f'{T0.isoformat()}~{D0.isoformat()}', '送样/检测/小批量须在定稿前完成', '时间窗与质量门槛冲突时质量优先'),
    ]
    write_table(ws, '商务基线、溢价容忍度与毛利校验', ['口径项', '数值/推导', '结果', '说明'], rows, [18, 34, 22, 60])
    save_wb(wb, os.path.join(ATT, '附件01_紧急二供事件与需求参数.xlsx'))


def build_attachment2():
    wb, ws = new_book()
    ws.title = '技术规格'
    write_table(ws, '棉朵BloomBaby · SRC-2025-EMG · 附件02 基材技术规格与检测口径（TS-01~09）',
                ['编号', '参数', '单位', '标准值/限值', '公差/边界', '检测方法', '关键等级', '偏差联动'],
                TS_ITEMS, [9, 30, 8, 12, 22, 18, 10, 30])
    ws = wb.create_sheet('检测口径')
    write_table(ws, '检测报告、小批量QC与复验豁免口径', ['口径项', '要求'], TEST_RULES, [16, 100])
    ws = wb.create_sheet('关键等级规则')
    rows = [
        ('安全关键', 'TS-06/TS-08', '超标或检出即触发一票否决（V-02），不走评分扣减'),
        ('关键', 'TS-01/TS-02/TS-07', '任一不达标→技术维度0分，视为质量门槛不满足'),
        ('一般', 'TS-03/TS-04/TS-05/TS-09', '仅允许1项偏差在容差带内，技术分降至75；≥2项偏差视为关键项不达标'),
    ]
    write_table(ws, '关键等级与偏差处置规则', ['关键等级', '适用项', '偏差处置'], rows, [12, 24, 90])
    save_wb(wb, os.path.join(ATT, '附件02_基材技术规格与检测口径.xlsx'))


def build_attachment3():
    wb, ws = new_book()
    ws.title = '供应商池'
    rows = [(c[0], c[1], c[2], c[3], f'{c[4]:.0f}', f'{c[5]:.0f}', f'{c[6]:,.0f}',
             f'{c[7]:.0f}', f'{c[8]:.0f}', f'{c[9]:.0f}', c[10]) for c in POOL]
    write_table(ws, '棉朵BloomBaby · SRC-2025-EMG · 附件03 候选供应商池与商务报价（14家）',
                ['编号', '名称', '类目', '状态', '月产能(吨)', 'MOQ(吨)', '报价(元/吨含税到厂)',
                 '批量交期(天)', '小批量交付(天)', '账期(天)', '信用'],
                rows, [9, 16, 26, 10, 12, 10, 20, 12, 14, 10, 8])
    ws = wb.create_sheet('价格口径')
    rows = [
        ('报价口径', '含13%增值税到厂价', 'FOB/出厂价申报须折算为含税到厂价后参与判定'),
        ('基准价B', f'{BENCH_B:,.0f}元/吨', '现有主供涨价后到厂价（原价18,750×1.12）'),
        ('溢价率', '(报价−B)/B', '负值=低于基准价（折价）'),
        ('正常价差带', f'[{NORMAL_LO:,.0f},{NORMAL_HI:,.0f}]元/吨', 'B×[0.95,1.05]，带内为正常价差'),
        ('紧急溢价上限', f'{PRICE_CAP:,.0f}元/吨', 'B×1.08；报价>此值G6淘汰'),
        ('紧急溢价区间', f'({NORMAL_HI:,.0f},{PRICE_CAP:,.0f}]元/吨', '正常价差上限之上、溢价上限之内=紧急溢价区间'),
    ]
    write_table(ws, '报价口径与溢价率定义', ['口径项', '数值/公式', '说明'], rows, [16, 30, 80])
    ws = wb.create_sheet('供应商概况备注')
    notes = {
        'S-01': '现有主供；9月批次克重抽检偏差触发质量观察；报告13月已走复验豁免',
        'S-05': '质量参数优异但小批量交付承诺9天，赶不上本次30天窗口',
        'S-08': '报价恰=溢价上限22,680元/吨，门槛边界',
        'S-10': '产能90吨/月，备供赛道（50~119吨/月）',
        'S-11': '涤纶包装布厂，类目不符湿巾基材',
        'S-12': '医疗敷料布厂，类目不符湿巾基材',
        'S-13': '2025-03停用+黑名单',
        'S-14': '产能45吨/月<50吨/月最低线',
    }
    rows = [(cid, dict((c[0], c[1]) for c in POOL)[cid], notes.get(cid, '—')) for cid in
            [c[0] for c in POOL]]
    write_table(ws, '供应商概况备注（寻源背景）', ['编号', '名称', '备注'], rows, [9, 18, 100])
    save_wb(wb, os.path.join(ATT, '附件03_候选供应商池与商务报价.xlsx'))


def build_attachment4():
    wb, ws = new_book()
    ws.title = '寻源规则总览'
    rows = [(gid, gname, '资格预审硬门槛') for gid, gname in GATE_NAMES.items()]
    rows.append(('SC-1~4', '评分维度与权重', '价格40%/交期25%/质量20%/产能15%=100%'))
    rows.append(('E-01~08', '淘汰/观察/定点/递补/溢价规则', '见「淘汰递补」表'))
    write_table(ws, '棉朵BloomBaby · SRC-2025-EMG · 附件04 寻源规则与评分口径',
                ['规则编号', '规则名称', '性质'], rows, [10, 90, 30])
    ws = wb.create_sheet('门槛明细')
    rows = [(gid, gname) for gid, gname in GATE_NAMES.items()]
    write_table(ws, '资格预审门槛G1~G8判定口径（任一不满足即淘汰）',
                ['编号', '判定口径'], rows, [9, 110])
    ws = wb.create_sheet('评分权重')
    rows = [(k, f'{w*100:.0f}%', '') for k, w in DIM_WEIGHTS.items()]
    rows.append(('合计', '100%', '权重合计=100%'))
    write_table(ws, '评分维度与权重（SC-1~4）', ['维度', '权重', '计分规则'], rows, [18, 8, 100])
    ws = wb.create_sheet('计分公式')
    rows = [
        ('S1 价格竞争力', '40%', '价格分=min(基准价B÷报价×100, 100)；报价≤B得100，越高越低'),
        ('S2 交付能力', '25%', '交期分：≤14天→100；15~21天→80；>21天已被G7淘汰'),
        ('S3 质量与合规', '20%', '质量分=信用分：A→100，B→80，C已被G8淘汰'),
        ('S4 产能保障', '15%', '产能分=min(月产能÷200,1)×100；产能越高分越高'),
        ('综合得分', '100%', '综合=0.40×价格+0.25×交期+0.20×质量+0.15×产能'),
    ]
    write_table(ws, '各维计分公式（可复算）', ['维度', '权重', '计分规则'], rows, [18, 8, 100])
    ws = wb.create_sheet('淘汰递补')
    rows = [
        ('E-01', '门槛淘汰', 'G1~G8任一不满足即淘汰，不进入送样与评分'),
        ('E-02', '质量淘汰', '小批量QC不合格（TS关键项不达标）即淘汰；安全关键项超标触发一票否决'),
        ('E-03', '时间窗观察', '小批量交付>7天赶不上窗口者转观察名单（质量OK但本次窗口不满足），下轮正常周期可递补'),
        ('E-04', '定点规则', '主供赛道按综合得分取前2家为主供A/B；备供赛道按综合得分取第1家为备供C'),
        ('E-05', '份额规则', '主供A（得分第1）50%、主供B（得分第2）30%、备供C 20%；主供合计≥70%、备供≤25%'),
        ('E-06', '递补规则', '主供赛道第3名起为递补；任一定点在切换窗口内质量/交付验证失败即按递补顺序补位'),
        ('E-07', '溢价容忍度', '单家报价溢价率≤+8%（G6）；组合溢价总额≤¥10万（双11备货口径）；加权溢价率≤8%；毛利率≥50%红线'),
        ('E-08', '边界判例', '时间窗vs质量门槛冲突：质量门槛不可压缩，时间窗不满足转观察；报价=溢价上限为边界通过（≤）'),
    ]
    write_table(ws, '淘汰、观察、定点、递补与溢价规则（E-01~08）',
                ['规则编号', '规则', '口径'], rows, [10, 16, 110])
    save_wb(wb, os.path.join(ATT, '附件04_寻源规则与评分口径.xlsx'))


def build_attachment5():
    wb, ws = new_book()
    ws.title = '资质台账'
    rows = [(cid, dict((c[0], (c[1], c[3])) for c in POOL)[cid][0],
             RISK[cid][0], RISK[cid][1], RISK[cid][2], RISK[cid][3],
             RISK[cid][4], RISK[cid][5]) for cid in [c[0] for c in POOL]]
    write_table(ws, '棉朵BloomBaby · SRC-2025-EMG · 附件05 资质与风险台账（14家）',
                ['编号', '名称', '资质/证书', '处罚', '报告月数', '黑名单', '小批量QC', 'QC说明'],
                rows, [9, 16, 50, 22, 10, 8, 10, 60])
    ws = wb.create_sheet('报告时效')
    rows = [
        ('S-01', 13, '超期', '已走复验豁免R-03：复验报告2025-10-02出具（切换窗口前完成）→G3通过（附条件）'),
        ('其余13家', '—', '≤12月', '报告时效均在12个月内，G3时效项通过'),
    ]
    write_table(ws, '检测报告时效核验（名单定稿日2025-10-09）', ['编号', '报告月数', '判定', '说明'], rows, [10, 12, 10, 100])
    ws = wb.create_sheet('边界判例')
    rows = [
        ('B-01', '时间窗vs质量门槛', 'S-05质量参数优异（信用A/产能300）但小批量交付9天>7天窗口→转观察名单，不得为赶窗口压缩质量验证；质量门槛不可妥协'),
        ('B-02', '质量门槛不可压缩', 'S-01现有主供小批量克重CV6.2%>5%且克重批次77.8<78，两项关键项不达标→淘汰；时间再紧也不放宽质量门槛'),
        ('B-03', '报价=溢价上限', 'S-08报价22,680=B×1.08恰=上限→G6边界通过（≤）；但综合得分第3→递补，不进入定点'),
        ('B-04', '报告时效豁免', 'S-01报告13月超12月期，但供应商承担复验费且复验10-02完成（切换窗口前）→G3通过附条件；若复验未按时完成则G3不满足'),
        ('B-05', '净用量vs采购量', '双11备货100吨=双11期消耗84吨+安全库存16吨；84=180×14/30可复算，16吨为政策缓冲非公式推导'),
        ('B-06', '溢价率方向', 'S-02报价20,850<B=21,000→溢价率-0.71%（折价）；溢价率可为负，组合加权按金额汇总非简单平均'),
    ]
    write_table(ws, '边界判例与口径声明（复算与争议处理基准）', ['编号', '判例', '声明'], rows, [9, 24, 110])
    save_wb(wb, os.path.join(ATT, '附件05_资质与风险台账.xlsx'))


def build_deliverable(results, main_scored, backup_scored, appoint, total_prem, w_rate, detail):
    wb, wb_active = new_book()
    ws = wb_active
    ws.title = '总览'
    role_map = {'S-02': '主供A', 'S-03': '主供B', 'S-10': '备供C'}
    rows = [
        ('项目编号', f'{PROJECT}-RS-V1.0'),
        ('寻源项目', f'{PROJECT} 湿巾FW-80基材紧急二供寻源'),
        ('标的', PRODUCT),
        ('事件日E0', E0.isoformat()),
        ('名单定稿日D0', f'{D0.isoformat()}（双11前30天）'),
        ('定点名单', '主供A=S-02嘉兴纬达(50%)；主供B=S-03金华恒丰(30%)；备供C=S-10广州宝立(20%)'),
        ('溢价容忍度', f'单家溢价率≤+{URGENT_CAP_RATE:.0%}（报价≤{PRICE_CAP:,.0f}元/吨）；组合溢价≤¥{PREMIUM_BUDGET/10000:.0f}万；加权溢价率≤{URGENT_CAP_RATE:.0%}'),
        ('组合溢价', f'双11备货{STOCK_11_T:.0f}吨口径：溢价总额¥{total_prem:,.0f}，加权溢价率{w_rate:.2%}'),
        ('递补/观察', '递补：S-08孝感洪泰、S-04绍兴林港（主供赛道）；观察：S-05台州海川（时间窗）'),
        ('淘汰', 'S-01质量/S-06价格+MOQ/S-07信用/S-09交期/S-11类目/S-12类目/S-13状态/S-14产能'),
    ]
    write_table(ws, '棉朵BloomBaby · 《FW-80湿巾基材紧急二供候选名单与溢价容忍度决策方案》Sheet1 项目概况与结论',
                ['字段', '内容'], rows, [16, 110])

    ws = wb.create_sheet('需求与日历')
    rows = [
        ('单包基材单耗', f'{UNIT_KG} kg/包', '80抽湿巾水刺布用量'),
        ('Q4产量', f'{TOTAL_PACKS_WAN:.0f}万包', '10月100/11月180/12月120万包'),
        ('Q4基材需求', f'{Q4_T:.0f}吨', '100+180+120=400吨'),
        ('月均/峰值月', f'{MONTH_AVG_T:.1f}吨 / {PEAK_T:.0f}吨', '11月为双11峰值月'),
        ('双11期消耗', f'{D11_CONSUME_T:.0f}吨', f'{PEAK_T:.0f}×{D11_DAYS}/30=84吨'),
        ('双11备货量', f'{STOCK_11_T:.0f}吨', '消耗84+安全库存16=100吨，11-05前到仓'),
    ]
    write_table(ws, 'Sheet2 需求量推导', ['指标', '数值/推导', '说明'], rows, [16, 30, 60])
    cal = [
        ('E0', '事件日', E0.isoformat(), '涨价函+12%+质量观察'),
        ('T0', '寻源启动/候选池冻结', T0.isoformat(), '30天窗口起点'),
        ('MS-01', '资格预审完成', '2025-09-12', 'G1~G8预审'),
        ('MS-02', '送样期', '2025-09-13~09-19', '寄样+签收'),
        ('MS-03', '第三方检测完成', '2025-10-03', '14天检测期09-20~10-03'),
        ('MS-04', '小批量验证', 'PO09-30→交付10-01~10-07→QC放行10-08', '交付窗口≤7天'),
        ('D0', '名单定稿', D0.isoformat(), '双11前30天，主备2+1+溢价容忍度'),
        ('MS-06', '切换并行供货', '2025-10-10~11-05', '27天并行+爬坡'),
        ('MS-07', '双11备货截止', '2025-11-05', '基材须到仓'),
        ('MS-08', '双11大促', '2025-11-08~11-21', '14天供应不断'),
    ]
    ws2 = wb.create_sheet('倒排日历')
    write_table(ws2, 'Sheet3 30天寻源倒排+切换窗口（送样/检测/小批量/切换）',
                ['节点', '名称', '日期/窗口', '动作/约束'], cal, [9, 20, 40, 70])

    ws = wb.create_sheet('资格预审')
    gate_rows = []
    for c in POOL:
        cid = c[0]
        r = results[cid]
        marks = []
        for gid in GATE_NAMES:
            marks.append('✓' if gid not in r['fails'] else '✗')
        gate_rows.append((cid, c[1], c[2], c[3], ' '.join(marks),
                          '通过' if r['gate_ok'] else '淘汰:' + '+'.join(r['fails'])))
    write_table(ws, 'Sheet4 候选池资格预审判定（G1~G8逐项）',
                ['编号', '名称', '类目', '状态', 'G1~G8(✓/✗)', '预审结论'], gate_rows,
                [9, 16, 24, 10, 22, 30])

    ws = wb.create_sheet('质量验证')
    qc_rows = [(cid, dict((c[0], c[1]) for c in POOL)[cid],
                RISK[cid][4], RISK[cid][5]) for cid in [c[0] for c in POOL]]
    write_table(ws, 'Sheet5 送样检测与小批量QC结果',
                ['编号', '名称', '小批量QC', 'QC说明'], qc_rows, [9, 16, 10, 100])

    ws = wb.create_sheet('评分排序')
    score_rows = []
    order = sorted([cid for cid in results if results[cid]['stage'] == '评分'],
                   key=lambda cid: -results[cid]['scores']['total'])
    for rank, cid in enumerate(order, 1):
        c = results[cid]['pool']
        s = results[cid]['scores']
        score_rows.append((rank, cid, c[1], f"{s['P']:.2f}", f"{s['D']:.2f}",
                           f"{s['Q']:.2f}", f"{s['K']:.2f}", f"{s['total']:.2f}",
                           results[cid].get('role', '—')))
    write_table(ws, 'Sheet6 合格候选评分排序（5家）',
                ['排名', '编号', '名称', '价格分', '交期分', '质量分', '产能分', '综合得分', '角色'],
                score_rows, [7, 9, 16, 9, 9, 9, 9, 10, 10])

    ws = wb.create_sheet('配额与溢价')
    prem_rows = [(cid, results[cid].get('role', '—'), f"{results[cid]['share']*100:.0f}%",
                  f"{STOCK_11_T * results[cid]['share']:.1f}",
                  f"{results[cid]['pool'][6]:,.0f}",
                  f"{premium_of(results[cid]['pool'][6])*100:+.2f}%",
                  f"{(results[cid]['pool'][6]-BENCH_B)*STOCK_11_T*results[cid]['share']:,.0f}")
                 for cid in appoint]
    prem_rows.append(('合计', '', '100%', f'{STOCK_11_T:.0f}', '', '', f'{total_prem:,.0f}'))
    write_table(ws, f'Sheet7 主备2+1配额与溢价决策（备货{STOCK_11_T:.0f}吨口径）',
                ['编号', '角色', '份额', '备货量(吨)', '报价(元/吨)', '溢价率', '溢价金额(元)'],
                prem_rows, [9, 10, 8, 12, 14, 12, 14])
    ws2 = wb.create_sheet('溢价容忍度推导')
    tol_rows = [
        ('基准价B', f'{BENCH_B:,.0f}元/吨', '现有主供涨价后到厂价'),
        ('正常价差带', f'[{NORMAL_LO:,.0f},{NORMAL_HI:,.0f}]', 'B×[0.95,1.05]'),
        ('紧急溢价上限', f'+{URGENT_CAP_RATE:.0%}→{PRICE_CAP:,.0f}元/吨', '正常价差+5%+紧急补偿+3%'),
        ('组合溢价总额', f'¥{total_prem:,.0f}', f'≤批准上限¥{PREMIUM_BUDGET/10000:.0f}万→通过'),
        ('加权溢价率', f'{w_rate:.2%}', f'≤{URGENT_CAP_RATE:.0%}→通过'),
        ('毛利校验', f'基材占零售{SUBSTRATE_PER_PACK/RETAIL_PRICE:.2%}',
         f'溢价8%→毛利率{MARGIN_AT_CAP:.2%}≥{MARGIN_FLOOR:.0%}红线→通过'),
    ]
    write_table(ws2, 'Sheet8 溢价容忍度推导与校验', ['口径项', '数值', '结论'], tol_rows, [18, 30, 80])

    ws = wb.create_sheet('递补观察淘汰')
    rec_rows = []
    for cid, r in results.items():
        if r['stage'] in ('淘汰', '观察') or r.get('role') == '递补':
            rec_rows.append((cid, dict((c[0], c[1]) for c in POOL)[cid],
                             r.get('role', r['stage']), r['reason']))
    write_table(ws, 'Sheet9 递补/观察/淘汰名单与原因',
                ['编号', '名称', '类别', '原因/说明'], rec_rows, [9, 16, 10, 100])

    ws = wb.create_sheet('口径说明')
    bound = [
        ('需求量', '吨=万包×单耗0.10kg×10；双11消耗=峰值月180×14/30=84吨'),
        ('备货量', '100吨=消耗84+安全库存16；16吨为政策缓冲（≈日均6吨×2.7天）'),
        ('产能门槛', f'主供≥{CAP_MAIN}吨/月=峰值月180×主供份额50%×1.3取整；备供≥{CAP_BACKUP}吨/月'),
        ('溢价率', '(报价−B)/B，B=21,000元/吨；上限+8%=22,680元/吨'),
        ('组合溢价', 'Σ(报价−B)×份额量，按双11备货100吨分摊；可为负（折价）'),
        ('时间窗', '小批量PO 09-30→交付≤10-07（7天）→QC放行10-08→定稿10-09'),
        ('质量优先', '时间窗vs质量门槛冲突时质量门槛不可压缩；时间窗不满足转观察'),
    ]
    write_table(ws, 'Sheet10 口径说明与边界判例', ['口径项', '声明'], bound, [16, 110])
    save_wb(wb, os.path.join(DEL, 'FW-80湿巾基材紧急二供候选名单与溢价容忍度决策方案.xlsx'))


def write_stats(results, main_scored, backup_scored, appoint, total_prem, w_rate, detail):
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby湿巾FW-80水刺无纺布基材紧急二供：双11前30天确定主备2+1+溢价容忍度',
        'project': PROJECT,
        'meta': {
            'meta_hit': False,
            'skill_desc': '', 'roles': '', 'ability_options': '', 'ability_pick': [],
            'note': 'P2无参考包，meta全部留空，领题后回填（spec-pending）',
        },
        'timeline': {
            'event_E0': E0.isoformat(), 'sourcing_start_T0': T0.isoformat(),
            'nomination_D0': D0.isoformat(), 'd11_start': D11_START.isoformat(),
            'd11_end': D11_END.isoformat(), 'sourcing_window_days': (D0 - T0).days,
            'days_before_d11': (D11_START - D0).days,
            'milestones': {
                'pre_screen': '2025-09-12', 'sample': '2025-09-13~09-19',
                'test_done': '2025-10-03', 'small_batch_window': 'PO09-30→10-01~10-07→放行10-08',
                'switch_parallel': '2025-10-10~11-05', 'stock_due': '2025-11-05',
            },
        },
        'demand': {
            'unit_kg_per_pack': UNIT_KG,
            'production_wan_packs': {m: q for m, q in PRODUCTION},
            'month_tons': dict(MONTH_T), 'q4_total_t': Q4_T,
            'month_avg_t': round(MONTH_AVG_T, 2), 'peak_month_t': PEAK_T,
            'd11_days': D11_DAYS, 'd11_consume_t': D11_CONSUME_T,
            'safety_stock_t': SAFETY_STOCK_T, 'stock_11_t': STOCK_11_T,
            'd11_daily_t': D11_DAILY_T,
        },
        'commercial': {
            'old_price': PRICE_OLD, 'hike': PRICE_HIKE, 'bench_B': BENCH_B,
            'normal_band': [NORMAL_LO, NORMAL_HI], 'urgent_cap_rate': URGENT_CAP_RATE,
            'price_cap': PRICE_CAP, 'premium_budget': PREMIUM_BUDGET,
            'retail_price': RETAIL_PRICE, 'cost_price': COST_PRICE,
            'margin_floor': MARGIN_FLOOR, 'margin_base': round(MARGIN_BASE, 4),
            'margin_at_cap': round(MARGIN_AT_CAP, 4),
            'substrate_per_pack': SUBSTRATE_PER_PACK,
        },
        'capacity': {
            'main_share': SHARE['主供A'], 'main2_share': SHARE['主供B'], 'backup_share': SHARE['备供C'],
            'cap_main_raw': CAP_MAIN_RAW, 'cap_main': CAP_MAIN,
            'cap_backup_raw': CAP_BACKUP_RAW, 'cap_backup': CAP_BACKUP,
            'moq_max': MOQ_MAX, 'lead_max_d': LEAD_MAX_D, 'first_batch_max_d': FIRST_BATCH_MAX_D,
        },
        'scoring': {
            'weights': {k: v for k, v in DIM_WEIGHTS.items()},
            'weight_sum': sum(DIM_WEIGHTS.values()),
            'cap_norm': CAP_NORM,
            'candidates_scored': len(main_scored) + len(backup_scored),
        },
        'results': {
            'appointed': appoint,
            'roles': {cid: results[cid].get('role') for cid in appoint},
            'shares': {cid: results[cid]['share'] for cid in appoint},
            'scores': {cid: {k: round(v, 2) for k, v in results[cid]['scores'].items()}
                       for cid in results if results[cid]['stage'] == '评分'},
            'backup_pool': [cid for cid, _ in backup_scored],
            'watch': [cid for cid, r in results.items() if r['stage'] == '观察'],
            'eliminated': [cid for cid, r in results.items() if r['stage'] == '淘汰'],
            'eliminated_reasons': {cid: r['reason'] for cid, r in results.items() if r['stage'] == '淘汰'},
            'stage_counts': {
                'appointed': 3, 'backup_substitute': 2, 'watch': 1, 'eliminated': 8, 'total': len(POOL),
            },
        },
        'premium': {
            'per_supplier': {cid: round(premium_of(results[cid]['pool'][6]) * 100, 2)
                             for cid in appoint},
            'portfolio_total_yuan': round(total_prem, 2),
            'portfolio_weighted_rate': round(w_rate * 100, 3),
            'budget_limit_yuan': PREMIUM_BUDGET,
            'within_budget': total_prem <= PREMIUM_BUDGET,
            'detail': [{'id': d[0], 'role': d[1], 'share': d[2], 'qty_t': d[3],
                        'prem_per_t': d[4], 'amount_yuan': round(d[5], 2),
                        'rate_pct': round(d[6] * 100, 2)} for d in detail],
        },
        'equations': {
            'month_tons': '100万包×0.10×10=100吨；180万包→180吨；120万包→120吨',
            'q4': '100+180+120=400吨',
            'd11_consume': '180×14/30=84吨',
            'stock11': '84+16=100吨',
            'bench_B': '18,750×1.12=21,000元/吨',
            'price_cap': '21,000×1.08=22,680元/吨',
            'cap_main': '180×0.5×1.3=117→取整120吨/月',
            'cap_backup': '180×0.2×1.3=46.8→取整50吨/月',
            'weights': '40%+25%+20%+15%=100%',
            'portfolio_premium': '-150×50+1,400×30+800×20=50,500元',
            'weighted_rate': '50,500÷(100×21,000)=2.40%',
        },
        'boundary_cases': [
            '双11备货100吨=消耗84吨+安全库存16吨；84=180×14/30可复算，16吨为政策缓冲',
            'S-05质量优异但小批量交付9天>7天窗口→观察名单，时间窗不满足不压缩质量',
            'S-01现有主供小批量克重CV6.2%>5%+克重77.8<78两项关键项不达标→淘汰，质量门槛不可压缩',
            'S-08报价22,680=B×1.08恰=溢价上限→G6边界通过但得分第3→递补',
            'S-01报告13月超期走复验豁免R-03（复验10-02完成在切换窗口前）→G3附条件通过',
            '溢价率可为负：S-02报价20,850<B=21,000→溢价率-0.71%（折价）',
            'S-06报价23,200>22,680且MOQ45>40双因→淘汰（G5+G6）',
        ],
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


def main():
    results, main_scored, backup_scored, appoint, total_prem, w_rate, detail = validate()
    build_attachment1()
    build_attachment2()
    build_attachment3()
    build_attachment4()
    build_attachment5()
    build_deliverable(results, main_scored, backup_scored, appoint, total_prem, w_rate, detail)
    write_stats(results, main_scored, backup_scored, appoint, total_prem, w_rate, detail)
    print(f'done tid={TID} appointed={appoint} premium={total_prem:,.0f} weighted={w_rate:.2%}')


if __name__ == '__main__':
    main()
