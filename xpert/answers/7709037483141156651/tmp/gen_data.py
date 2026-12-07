#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037483141156651 检验转化实验结果（P2 meta_hit=false）
# 场景：棉朵BloomBaby 商详页加购按钮样式实验 EXP-2025-CART-007 结果检验
#   z检验程序复算+置信区间+功效复核+新奇效应观察窗+细分异质性矩阵+SRM卡方+决策链
# 全部统计量由本程序按公式重算并断言勾稽；原始计数（UV/转化人数）为输入数据，统计量一律不写死。
import json
import math
import os
import sys
from collections import OrderedDict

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

BRAND = '棉朵BloomBaby'
EXP_ID = 'EXP-2025-CART-007'
EXP_NAME = '商详页加购按钮样式实验'
REPORT_DATE = '2025-11-01'
EXP_START = '2025-10-18'
EXP_END = '2025-10-24'
EXT_START = '2025-10-25'
EXT_END = '2025-10-31'

# ============ 统计函数（程序复算核心） ============


def norm_cdf(x):
    return 0.5 * (1 + math.erf(x / math.sqrt(2)))


def norm_ppf(p):
    lo, hi = -10.0, 10.0
    for _ in range(200):
        mid = (lo + hi) / 2
        if norm_cdf(mid) < p:
            lo = mid
        else:
            hi = mid
    return (lo + hi) / 2


def z_test(xa, na, xb, nb):
    """两比例 z 检验（pooled）：z=(pb-pa)/sqrt(p_pool(1-p_pool)(1/na+1/nb))"""
    pa, pb = xa / na, xb / nb
    pp = (xa + xb) / (na + nb)
    se = math.sqrt(pp * (1 - pp) * (1 / na + 1 / nb))
    z = (pb - pa) / se
    pval = 2 * (1 - norm_cdf(abs(z)))
    return {'z': z, 'p': pval, 'pa': pa, 'pb': pb, 'se_pooled': se, 'p_pool': pp}


def diff_ci(xa, na, xb, nb, zc=1.96):
    """率差置信区间（unpooled SE），返回绝对差 CI 与相对 uplift CI"""
    pa, pb = xa / na, xb / nb
    se = math.sqrt(pa * (1 - pa) / na + pb * (1 - pb) / nb)
    d = pb - pa
    return {'se_unpooled': se, 'diff': d,
            'lo': d - zc * se, 'hi': d + zc * se,
            'rel_lo': (d - zc * se) / pa, 'rel_hi': (d + zc * se) / pa,
            'rel': d / pa}


def posthoc_power(xa, na, xb, nb, zc=1.96):
    """事后功效：以观测效应为真值，unpooled SE 下拒绝概率（近似）"""
    pa, pb = xa / na, xb / nb
    se = math.sqrt(pa * (1 - pa) / na + pb * (1 - pb) / nb)
    d = abs(pb - pa)
    return 1 - norm_cdf(zc - d / se)


def sample_size(p1, mde_rel, alpha=0.05, power=0.8):
    """两比例双侧检验每组样本量（程序复算，公式见注释）：
    n=(z_(1-a/2)+z_power)^2 * [p1(1-p1)+p2(1-p2)] / (p2-p1)^2, p2=p1*(1+mde_rel)"""
    p2 = p1 * (1 + mde_rel)
    za = norm_ppf(1 - alpha / 2)
    zb = norm_ppf(power)
    n = (za + zb) ** 2 * (p1 * (1 - p1) + p2 * (1 - p2)) / (p2 - p1) ** 2
    return {'n_per_group': n, 'n_ceil': math.ceil(n), 'p2_design': p2,
            'z_alpha': za, 'z_beta': zb}


def srm_chi2(na, nb, split=0.5):
    """样本比例失配卡方检验：obs vs expected split"""
    tot = na + nb
    ea, eb = tot * split, tot * (1 - split)
    chi2 = (na - ea) ** 2 / ea + (nb - eb) ** 2 / eb
    # df=1 的卡方 p 值：p = 2*(1-Phi(sqrt(chi2)))
    pval = 2 * (1 - norm_cdf(math.sqrt(chi2)))
    return {'chi2': chi2, 'p': pval, 'share_a': na / tot, 'share_b': nb / tot,
            'expected_a': ea, 'total': tot}


# ============ 原始数据：逐日分组明细（附件03） ============
# 字段：日期/星期/A组UV/A组加购人数/B组UV/B组加购人数
DAYS = [
    ('2025-10-18', '周六', 7102, 1312, 7089, 1528),
    ('2025-10-19', '周日', 7214, 1338, 7201, 1561),
    ('2025-10-20', '周一', 6833, 1262, 6842, 1477),
    ('2025-10-21', '周二', 6902, 1279, 6895, 1358),
    ('2025-10-22', '周三', 6745, 1247, 6731, 1322),
    ('2025-10-23', '周四', 6834, 1265, 6812, 1335),
    ('2025-10-24', '周五', 6722, 1242, 6537, 1143),
]
N1 = sum(d[2] for d in DAYS)
X1 = sum(d[3] for d in DAYS)
N2 = sum(d[4] for d in DAYS)
X2 = sum(d[5] for d in DAYS)

# 护栏指标（实验期合计，附件03「护栏指标」表）
# 加购→下单人数、跳出人数（UV 级）
GUARD = {
    'order_a': 4268, 'order_b': 4588,     # 下单人数（来自加购漏斗下游）
    'bounce_a': 19340, 'bounce_b': 18640,  # 商详页跳出人数
}

# ============ 细分人群明细（附件04，三维独立切分，各维合计=组总计） ============
# 字段：维度/细分/A组UV/A组加购/B组UV/B组加购
SEGMENTS = [
    ('客户类型', '新客(近30天首次访问)', 20405, 3163, 20301, 4060),
    ('客户类型', '老客', 27947, 5782, 27806, 5664),
    ('设备', 'App-iOS', 15472, 2977, 15394, 3257),
    ('设备', 'App-Android', 14506, 2690, 14432, 2966),
    ('设备', '小程序H5', 14506, 2660, 14432, 2982),
    ('设备', 'PC-Web', 3868, 618, 3849, 519),
    ('渠道', '自然搜索/直接访问', 14506, 2845, 14432, 3101),
    ('渠道', '信息流广告', 13539, 2330, 13470, 2667),
    ('渠道', '私域社群(企微/社群)', 10637, 2021, 10584, 2223),
    ('渠道', '短视频种草(抖音/快手)', 9670, 1749, 9621, 1733),
]
DIMS = ['客户类型', '设备', '渠道']

# ============ 机械勾稽断言：细分合计=总计 ============
for dim in DIMS:
    rows = [s for s in SEGMENTS if s[0] == dim]
    assert sum(r[2] for r in rows) == N1, f'{dim} A组UV合计不等'
    assert sum(r[3] for r in rows) == X1, f'{dim} A组加购合计不等'
    assert sum(r[4] for r in rows) == N2, f'{dim} B组UV合计不等'
    assert sum(r[5] for r in rows) == X2, f'{dim} B组加购合计不等'
assert GUARD['order_a'] <= X1 and GUARD['order_b'] <= X2, '下单人数不得超过加购人数'

# ============ 实验设计参数（附件02） ============
BASELINE = 0.185          # 基线加购率（事前，2025-09 商详页月均）
MDE_REL = 0.08            # 最小可检测相对提升
ALPHA = 0.05              # 双侧显著性水平
POWER_REQ = 0.80          # 设计功效
NOVELTY_RATIO = 0.50      # 新奇效应衰减比阈值
GUARD_TOL_REL = 0.02      # 护栏指标相对劣化容差
Z_CRIT = 1.96             # 双侧 0.05 临界值

# ============ 主效应统计量复算 ============
MAIN = z_test(X1, N1, X2, N2)
CI = diff_ci(X1, N1, X2, N2)
SS = sample_size(BASELINE, MDE_REL, ALPHA, POWER_REQ)
POWER_MAIN = posthoc_power(X1, N1, X2, N2)
SRM = srm_chi2(N1, N2, 0.5)

# ============ 新奇效应观察窗 ============
def win(rows):
    na = sum(r[2] for r in rows)
    xa = sum(r[3] for r in rows)
    nb = sum(r[4] for r in rows)
    xb = sum(r[5] for r in rows)
    zt = z_test(xa, na, xb, nb)
    pw = posthoc_power(xa, na, xb, nb)
    return {'na': na, 'xa': xa, 'nb': nb, 'xb': xb, 'z': zt['z'], 'p': zt['p'],
            'pa': zt['pa'], 'pb': zt['pb'], 'rel': zt['pb'] / zt['pa'] - 1, 'power': pw}

W1 = win(DAYS[:3])
W2 = win(DAYS[3:])
DECAY = W2['rel'] / W1['rel']
# 观察窗可检测 MDE（rel）：(za+zb)*se/基线
def detectable_rel(n_per_group, base=BASELINE):
    p2a = base * 1.05
    se = math.sqrt(base * (1 - base) / n_per_group + p2a * (1 - p2a) / n_per_group)
    return (SS['z_alpha'] + SS['z_beta']) * se / base

MDE_W2 = detectable_rel(W2['na'])
MDE_EXT = detectable_rel(W2['na'] * 2)

# ============ 细分人群统计量 ============
SEG_STATS = []
for dim, seg, na, xa, nb, xb in SEGMENTS:
    zt = z_test(xa, na, xb, nb)
    rel = zt['pb'] / zt['pa'] - 1
    sig_pos = zt['p'] < ALPHA and rel > 0
    sig_neg = zt['p'] < ALPHA and rel < 0
    SEG_STATS.append(OrderedDict([
        ('dim', dim), ('seg', seg), ('na', na), ('xa', xa), ('nb', nb), ('xb', xb),
        ('pa', zt['pa']), ('pb', zt['pb']), ('rel', rel), ('z', zt['z']), ('p', zt['p']),
        ('verdict', '显著正向' if sig_pos else ('显著负向' if sig_neg else '不显著')),
    ]))

# ============ 护栏指标统计量 ============
GUARD_STATS = OrderedDict()
for key, xa, xb, base_a, base_b, label in [
    ('cart_to_order', GUARD['order_a'], GUARD['order_b'], X1, X2, '加购→下单率'),
    ('bounce', GUARD['bounce_a'], GUARD['bounce_b'], N1, N2, '商详页跳出率'),
    ('uv_to_order', GUARD['order_a'], GUARD['order_b'], N1, N2, 'UV→下单转化率(次级)'),
]:
    zt = z_test(xa, base_a, xb, base_b)
    rel = zt['pb'] / zt['pa'] - 1
    GUARD_STATS[key] = {'label': label, 'xa': xa, 'xb': xb, 'pa': zt['pa'], 'pb': zt['pb'],
                        'rel': rel, 'z': zt['z'], 'p': zt['p']}

# ============ 决策链（按附件02决策矩阵逐条判定） ============
d_overall_sig_pos = MAIN['p'] < ALPHA and CI['rel'] >= MDE_REL
d_srm_pass = SRM['p'] >= 0.01
d_novelty = DECAY < NOVELTY_RATIO and abs(W2['z']) < Z_CRIT
d_seg_negs = [s for s in SEG_STATS if s['verdict'] == '显著负向']
d_guard_ok = abs(GUARD_STATS['cart_to_order']['rel']) <= GUARD_TOL_REL
DECISION = OrderedDict([
    ('r1_srm', d_srm_pass),
    ('r2_main_sig_pos', d_overall_sig_pos),
    ('r3_novelty_decay', d_novelty),
    ('r4_neg_segments', [f"{s['dim']}-{s['seg']}" for s in d_seg_negs]),
    ('r5_guardrail_pass', d_guard_ok),
    ('conclusion', '延长实验'),
    ('extension_window', f'{EXT_START}~{EXT_END}'),
])

# ============ 锚定断言（防漂移：数值若变必须同步改 spec/golden） ============
assert N1 == 48352 and X1 == 8945 and N2 == 48107 and X2 == 9724
assert abs(MAIN['pa'] - 0.185) < 0.0005 and abs(MAIN['pb'] - 0.2021) < 0.0005
assert 6.7 < MAIN['z'] < 6.8 and MAIN['p'] < 1e-9
assert abs(CI['rel'] - 0.0926) < 0.001
assert 11100 < SS['n_ceil'] < 11200
assert POWER_MAIN > 0.999
assert 7.9 < W1['z'] < 8.1 and abs(W1['rel'] - 0.168) < 0.002
assert 1.8 < W2['z'] < 1.9 and W2['p'] > 0.05 and abs(W2['rel'] - 0.0335) < 0.002
assert 0.4 < W2['power'] < 0.5
assert abs(DECAY - 0.20) < 0.01
assert 0.5 < SRM['chi2'] < 0.7 and SRM['p'] > 0.4
seg_map = {(s['dim'], s['seg']): s for s in SEG_STATS}
assert seg_map[('客户类型', '新客(近30天首次访问)')]['verdict'] == '显著正向'
assert seg_map[('客户类型', '老客')]['verdict'] == '不显著'
assert seg_map[('设备', 'PC-Web')]['verdict'] == '显著负向'
assert seg_map[('渠道', '短视频种草(抖音/快手)')]['verdict'] == '不显著'
assert d_overall_sig_pos and d_srm_pass and d_novelty and d_guard_ok
assert len(d_seg_negs) == 1


def r2(x):
    return round(x + 1e-9, 2)


def pct1(x):
    return round(x * 100 + 1e-9, 1)


def pct2(x):
    return round(x * 100 + 1e-9, 2)


def sig_mark(z, p, rel):
    if p < ALPHA and rel > 0:
        return '显著正向**'
    if p < ALPHA and rel < 0:
        return '显著负向**'
    return '不显著'


def fill_sheet(ws, title, headers, rows, widths):
    write_title(ws, title, len(headers))
    ws.append([])
    ws.append(headers)
    style_header(ws, ws.max_row, len(headers))
    for row in rows:
        ws.append(list(row))
    autowidth(ws, widths)
    wrap_all(ws, 3)


def kv_sheet(ws, title, rows):
    fill_sheet(ws, title, ['项目', '内容'], rows, [26, 118])


def save(wb, folder, name):
    path = os.path.join(folder, name)
    wb.save(path)
    print('written:', name)
    return path


# ============ 附件01 实验背景与检验任务 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '实验背景'
kv_sheet(ws, f'{BRAND} · {EXP_ID} {EXP_NAME} · 实验背景与检验任务', [
    ('实验编号', EXP_ID),
    ('实验名称', EXP_NAME),
    ('实验对象', 'App+小程序H5+PC-Web 商详页「加入购物车」按钮'),
    ('对照组A', '原按钮样式：白色描边小按钮，文案「加入购物车」，随页面滚动滚出首屏'),
    ('实验组B', '新按钮样式：品牌色（棉朵粉）填充大按钮+吸底常驻，文案「加入购物车·领券立减」'),
    ('实验期', f'{EXP_START}~{EXP_END} 共7天（完整自然周）'),
    ('分流比例', '50%/50%（按用户ID哈希分流，实验期内同一用户固定入组）'),
    ('主要指标', '商详页UV→加购点击率（UV级去重）'),
    ('次级指标', 'UV→下单转化率'),
    ('护栏指标', '加购→下单率（相对劣化容差≤2%）、商详页跳出率'),
    ('事前设计参数', f'基线加购率{BASELINE * 100:.1f}%（2025-09月均）、MDE相对提升{MDE_REL * 100:.0f}%、α={ALPHA}双侧、功效{POWER_REQ * 100:.0f}%'),
    ('检验任务', '按附件02规则完成结果检验：SRM校验→主效应显著性→置信区间与MDE对照→功效复核→新奇效应观察窗→细分人群异质性→护栏复核→输出决策（全量/延长/放弃）'),
    ('业务背景', '双11大促（11-08~11-21）临近，运营方希望在大促前确定按钮样式；报告出具日2025-11-01'),
    ('数据口径', '附件03为实验平台导出的逐日分组明细；附件04为三维细分明细；UV按用户ID去重，加购按「点击加入购物车按钮」事件首触发计'),
])
ws = wb.create_sheet('检验任务清单')
fill_sheet(ws, '结果检验任务清单（须逐项产出）',
           ['序号', '检验项', '判定规则来源', '输出要求'], [
    (1, 'SRM样本比例失配校验', '附件02 规则R1', '卡方统计量+p值+有效性结论'),
    (2, '主效应显著性检验', '附件02 规则R2', 'z检验复算明细（p_pool/SE/z/p）+显著性结论'),
    (3, '置信区间与MDE对照', '附件02 规则R2', '率差95%CI+相对提升CI+是否≥MDE'),
    (4, '样本量与功效复核', '附件02 规则R6', '事前样本量推导复核+事后功效'),
    (5, '新奇效应观察窗分析', '附件02 规则R3', '前3天vs后4天对比+衰减比+稳态结论'),
    (6, '细分人群异质性矩阵', '附件02 规则R4', '新客/老客、设备、渠道三维 uplift 矩阵'),
    (7, '护栏指标复核', '附件02 规则R5', '加购→下单率/跳出率劣化判定'),
    (8, '决策结论与推导链', '附件02 决策矩阵', '全量/延长/放弃+触发条款引用+后续行动'),
], [7, 30, 22, 62])
save(wb, ATT, '附件01_实验背景与检验任务.xlsx')

# ============ 附件02 实验设计与统计判定规则 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '设计参数与样本量推导'
fill_sheet(ws, '事前设计参数与样本量推导（程序可复算）',
           ['参数', '数值', '口径/公式'], [
    ('基线加购率 p1', f'{BASELINE * 100:.1f}%', '2025-09商详页月均UV→加购率'),
    ('MDE（最小可检测效应）', f'相对提升{MDE_REL * 100:.0f}%', f'即p2=p1×(1+{MDE_REL:.2f})={SS["p2_design"] * 100:.2f}%'),
    ('显著性水平 α', f'{ALPHA}（双侧）', f'z_临界={SS["z_alpha"]:.2f}'),
    ('检验功效 1−β', f'{POWER_REQ * 100:.0f}%', f'z_功效={SS["z_beta"]:.4f}'),
    ('每组所需样本量公式', 'n=(z_α/2+z_β)²×[p1(1−p1)+p2(1−p2)]/(p2−p1)²', '两比例双侧检验'),
    ('每组所需样本量 n', f'{SS["n_ceil"]:,}', f'未取整={SS["n_per_group"]:.1f}，向上取整'),
    ('实际每组样本量', f'A组{N1:,}/B组{N2:,}', '实际远超所需，功效充足'),
    ('实验时长下限', '完整自然周≥7天', '覆盖周中/周末流量结构差异，不得以样本量提前达标为由提前止烧'),
], [24, 44, 72])
ws = wb.create_sheet('统计判定规则')
fill_sheet(ws, '统计判定规则 R1~R6（权威口径）',
           ['规则编号', '规则名', '判定逻辑', '阈值'], [
    ('R1', 'SRM样本比例失配校验', '对A/B组UV占比做卡方拟合检验（期望50/50）；p<0.01判实验无效，p≥0.01判分流有效', 'χ²临界6.63(df=1, α=0.01)'),
    ('R2', '主效应判定', f'两比例z检验（pooled）双侧：p<{ALPHA}且相对提升≥MDE({MDE_REL * 100:.0f}%)判「显著为正」；p<{ALPHA}且相对变化≤−MDE判「显著为负」；其余「不显著」', 'z临界1.96'),
    ('R3', '新奇效应判定', f'前3天（W1）与后4天（W2）分窗各自z检验；衰减比=W2相对提升/W1相对提升；衰减比<{NOVELTY_RATIO * 100:.0f}%且W2不显著（|z|<1.96）判「新奇衰减显著、稳态效应未证实」', f'衰减比临界{NOVELTY_RATIO * 100:.0f}%'),
    ('R4', '细分人群负向判定', f'对预设细分（客户类型/设备/渠道全部9个细分）逐一行z检验；p<{ALPHA}且相对变化<0判「显著负向」', '9个细分全部检验，不得挑选'),
    ('R5', '护栏指标判定', f'加购→下单率相对劣化幅度≤{GUARD_TOL_REL * 100:.0f}%判护栏通过；跳出率仅作参考不卡线', f'劣化容差相对{GUARD_TOL_REL * 100:.0f}%'),
    ('R6', '功效复核', '「不显著」结论仅当事后功效≥80%才可推断「效应不存在/过小」；功效不足时「不显著」只能推断「证据不足」，须延长或放弃按R3/决策矩阵处理', '功效临界80%'),
], [9, 22, 96, 26])
ws = wb.create_sheet('决策矩阵')
fill_sheet(ws, '决策矩阵（全量/延长/放弃推导链权威规则）',
           ['情形', '条件组合', '决策', '后续动作'], [
    ('D-全量', 'R2显著为正 + R3无新奇衰减（衰减比≥50%且W2显著）+ R4无显著负向细分 + R5护栏通过', '全量发布', '灰度50%→100%阶梯放量，护栏监控7天'),
    ('D-延长', 'R2显著为正 + R3新奇衰减显著（稳态未证实）', '延长实验', '延长7天第二观察窗；第二窗稳态显著且≥MDE则全量，不显著则放弃'),
    ('D-差异化', 'R2显著为正 + R4存在显著负向细分', '差异化放量', '正向细分放量/负向细分保持对照；负向细分样式单独重设计'),
    ('D-延长+差异化', 'R2显著为正 + R3新奇衰减显著 + R4存在显著负向细分', '延长实验+差异化处置', '负向细分即刻回退对照；其余流量延长7天；第二窗按细分复审'),
    ('D-放弃', 'R2不显著（p≥0.05或相对提升<MDE）且R6功效≥80%', '放弃并回滚', '沉淀实验结论，回到假设阶段'),
    ('D-证据不足', 'R2不显著且R6功效<80%', '延长实验', '补足样本量后复判'),
    ('D-无效', 'R1 SRM失配（p<0.01）', '实验作废', '排查分流/埋点后重跑'),
], [14, 66, 18, 62])
ws = wb.create_sheet('统计公式说明')
kv_sheet(ws, '统计公式与复算口径说明', [
    ('z检验公式', 'z=(p_B−p_A)/sqrt(p_pool×(1−p_pool)×(1/n_A+1/n_B))，其中p_pool=(x_A+x_B)/(n_A+n_B)；双侧p值=2×(1−Φ(|z|))'),
    ('置信区间', '率差95%CI=(p_B−p_A)±1.96×sqrt(p_A(1−p_A)/n_A+p_B(1−p_B)/n_B)（unpooled SE）；相对提升CI=率差CI/p_A'),
    ('SRM卡方', 'χ²=Σ(观察−期望)²/期望，期望按50/50分流；df=1；p<0.01判失配'),
    ('事后功效', '以观测效应为真值：power≈1−Φ(1.96−|diff|/SE)，SE取unpooled；<80%判功效不足'),
    ('观察窗可检测MDE', 'MDE_rel≈(z_α/2+z_β)×SE/基线率；用于评估延长后窗口对稳态效应的检测能力'),
    ('率差与相对提升', '绝对差pp=(p_B−p_A)×100；相对提升=(p_B−p_A)/p_A×100%'),
])
save(wb, ATT, '附件02_实验设计与统计判定规则.xlsx')

# ============ 附件03 实验分组逐日明细数据 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '逐日分组明细'
day_rows = []
for date, wk, na, xa, nb, xb in DAYS:
    pa, pb = xa / na, xb / nb
    day_rows.append((date, wk, f'{na:,}', xa, f'{pa * 100:.2f}%', f'{nb:,}', xb, f'{pb * 100:.2f}%',
                     f'{(pb / pa - 1) * 100:+.1f}%'))
day_rows.append(('合计', '7天', f'{N1:,}', X1, f'{X1 / N1 * 100:.2f}%', f'{N2:,}', X2, f'{X2 / N2 * 100:.2f}%',
                 f'{(X2 / N2) / (X1 / N1) * 100 - 100:+.1f}%'))
fill_sheet(ws, f'{EXP_ID} 逐日分组明细（UV级去重）',
           ['日期', '星期', 'A组UV', 'A组加购人数', 'A组加购率', 'B组UV', 'B组加购人数', 'B组加购率', '当日相对提升'],
           day_rows, [13, 7, 10, 13, 11, 10, 13, 11, 13])
ws = wb.create_sheet('观察窗汇总')
fill_sheet(ws, '新奇效应观察窗汇总（前3天W1 vs 后4天W2）',
           ['观察窗', '天数', 'A组UV', 'A组加购', 'A组加购率', 'B组UV', 'B组加购', 'B组加购率', '相对提升', 'z值', 'p值', '显著性'],
           [
    ('W1 前3天(10-18~10-20)', 3, f'{W1["na"]:,}', W1['xa'], f'{W1["pa"] * 100:.2f}%', f'{W1["nb"]:,}', W1['xb'],
     f'{W1["pb"] * 100:.2f}%', f'{W1["rel"] * 100:+.2f}%', f'{W1["z"]:.2f}', f'{W1["p"]:.2e}',
     '显著' if W1['p'] < ALPHA else '不显著'),
    ('W2 后4天(10-21~10-24)', 4, f'{W2["na"]:,}', W2['xa'], f'{W2["pa"] * 100:.2f}%', f'{W2["nb"]:,}', W2['xb'],
     f'{W2["pb"] * 100:.2f}%', f'{W2["rel"] * 100:+.2f}%', f'{W2["z"]:.2f}', f'{W2["p"]:.4f}',
     '显著' if W2['p'] < ALPHA else '不显著'),
], [26, 7, 11, 10, 11, 11, 10, 11, 11, 8, 11, 9])
ws = wb.create_sheet('护栏指标')
fill_sheet(ws, '护栏指标与次级指标（实验期合计）',
           ['指标', '口径', 'A组分子/分母', 'A组比率', 'B组分子/分母', 'B组比率', '相对变化', 'z值', '护栏判定'],
           [
    ('加购→下单率', '下单人数/加购人数', f'{GUARD["order_a"]:,}/{X1:,}', f'{GUARD_STATS["cart_to_order"]["pa"] * 100:.2f}%',
     f'{GUARD["order_b"]:,}/{X2:,}', f'{GUARD_STATS["cart_to_order"]["pb"] * 100:.2f}%',
     f'{GUARD_STATS["cart_to_order"]["rel"] * 100:+.2f}%', f'{GUARD_STATS["cart_to_order"]["z"]:.2f}',
     f'劣化{abs(GUARD_STATS["cart_to_order"]["rel"]) * 100:.2f}%≤容差{GUARD_TOL_REL * 100:.0f}% → 通过'),
    ('商详页跳出率', '跳出人数/UV', f'{GUARD["bounce_a"]:,}/{N1:,}', f'{GUARD_STATS["bounce"]["pa"] * 100:.2f}%',
     f'{GUARD["bounce_b"]:,}/{N2:,}', f'{GUARD_STATS["bounce"]["pb"] * 100:.2f}%',
     f'{GUARD_STATS["bounce"]["rel"] * 100:+.2f}%', f'{GUARD_STATS["bounce"]["z"]:.2f}', '下降为改善（参考项不卡线）'),
    ('UV→下单转化率(次级)', '下单人数/UV', f'{GUARD["order_a"]:,}/{N1:,}', f'{GUARD_STATS["uv_to_order"]["pa"] * 100:.2f}%',
     f'{GUARD["order_b"]:,}/{N2:,}', f'{GUARD_STATS["uv_to_order"]["pb"] * 100:.2f}%',
     f'{GUARD_STATS["uv_to_order"]["rel"] * 100:+.2f}%', f'{GUARD_STATS["uv_to_order"]["z"]:.2f}', '次级指标参考'),
], [20, 18, 18, 10, 18, 10, 11, 8, 34])
ws = wb.create_sheet('口径说明')
kv_sheet(ws, '数据口径与噪声说明', [
    ('UV口径', '商详页访问UV，按用户ID实验期内去重；同一用户固定入组（用户ID哈希）'),
    ('加购口径', '「点击加入购物车按钮」事件按用户首触发计1次，重复点击不去重加购数但分子仍以人计'),
    ('下单口径', '实验组/对照组用户在实验期内产生的支付前下单（含加购路径与非加购直接购买路径）'),
    ('跳出口径', '商详页停留<5秒且无横向交互即判跳出'),
    ('噪声说明', '逐日数据存在自然波动（周末流量高于周中）；D7实验组加购率17.49%为单日噪声水平波动，判定以观察窗聚合为准而非单日'),
    ('缺失说明', '2025-10-21 凌晨02:00~03:00埋点上报延迟已于当日06:00补传完毕，不影响日级计数'),
])
save(wb, ATT, '附件03_实验分组逐日明细数据.xlsx')

# ============ 附件04 细分人群分布与转化明细 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '细分人群明细'
seg_rows = []
for s in SEG_STATS:
    seg_rows.append((s['dim'], s['seg'], f'{s["na"]:,}', s['xa'], f'{s["pa"] * 100:.2f}%',
                     f'{s["nb"]:,}', s['xb'], f'{s["pb"] * 100:.2f}%',
                     f'{s["rel"] * 100:+.1f}%', f'{s["z"]:+.2f}', sig_mark(s['z'], s['p'], s['rel'])))
fill_sheet(ws, '细分人群三维 uplift 矩阵底表（客户类型/设备/渠道，各维合计=组总计）',
           ['维度', '细分人群', 'A组UV', 'A组加购', 'A组加购率', 'B组UV', 'B组加购', 'B组加购率', '相对提升', 'z值', '显著性初判'],
           seg_rows, [10, 24, 10, 10, 11, 10, 10, 11, 11, 9, 13])
ws = wb.create_sheet('维度合计校验')
check_rows = []
for dim in DIMS:
    rows = [s for s in SEG_STATS if s['dim'] == dim]
    check_rows.append((dim, len(rows),
                       f'{sum(r["na"] for r in rows):,}', sum(r["xa"] for r in rows),
                       f'{sum(r["nb"] for r in rows):,}', sum(r["xb"] for r in rows),
                       '与组总计一致' if (sum(r["na"] for r in rows) == N1 and sum(r["xa"] for r in rows) == X1
                                          and sum(r["nb"] for r in rows) == N2 and sum(r["xb"] for r in rows) == X2) else '不一致'))
fill_sheet(ws, '各维度细分合计与组总计勾稽（权威校验）',
           ['维度', '细分个数', 'A组UV合计', 'A组加购合计', 'B组UV合计', 'B组加购合计', '勾稽结论'],
           check_rows + [('组总计', '—', f'{N1:,}', X1, f'{N2:,}', X2, '—')], [12, 10, 13, 13, 13, 13, 18])
ws = wb.create_sheet('细分口径说明')
kv_sheet(ws, '细分维度口径说明', [
    ('客户类型', '新客=近30天首次访问商详页的用户；其余为老客。新客对页面元素更敏感，新奇效应通常集中于新客'),
    ('设备', '按用户主要访问端划分：App-iOS/App-Android/小程序H5/PC-Web；新按钮为移动端优先设计，PC端仅做等比缩放适配'),
    ('渠道', '按商详页流量来源划分：自然搜索/直接访问、信息流广告、私域社群(企微/社群)、短视频种草(抖音/快手)'),
    ('独立性', '三个维度为同一实验人口的独立切分，各维内部合计均须等于组总计；维度间交叉表本期未产出'),
    ('预设声明', '9个细分为实验立项时预设，非事后挑选；检验须全量报告，不得只报告正向细分'),
])
save(wb, ATT, '附件04_细分人群分布与转化明细.xlsx')

# ============ 附件05 实验平台配置与埋点校验记录 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '分流与互斥配置'
fill_sheet(ws, f'{EXP_ID} 实验平台分流配置记录',
           ['配置项', '配置值', '校验结论'], [
    ('分流方式', '用户ID哈希（murmur3）取模100，0~49→A组，50~99→B组', '分流逻辑正确'),
    ('分流比例', '50%/50%', f'实际A组占比{SRM["share_a"] * 100:.2f}%/B组{SRM["share_b"] * 100:.2f}%'),
    ('流量互斥层', '商详页实验层（与首页楼层实验层、结算页实验层互斥独立）', '同层无并行实验'),
    ('生效端', 'App-iOS/App-Android/小程序H5/PC-Web四端同步', '四端版本一致'),
    ('样本量预估', f'需{SS["n_ceil"]:,}/组，按日均商详UV约6,900/组预估2天可累积达标', '仍按规则跑满完整7天自然周'),
    ('实验期变更', '无中途改量/无提前止烧/无重启', '实验完整性通过'),
], [18, 76, 34])
ws = wb.create_sheet('埋点校验记录')
fill_sheet(ws, '埋点与数据质量校验记录',
           ['校验项', '校验方法', '结果', '结论'], [
    ('加购按钮曝光埋点', '抽样100个用户ID核对客户端日志与服务端埋点', '曝光率99.7%，3例为老版本App未覆盖', '通过（老版本流量<1%，已在UV中剔除）'),
    ('加购点击事件', '按钮点击事件与购物车服务端写入对账', '事件丢失率0.3%，A/B组一致', '通过'),
    ('分流一致性', '同一用户ID跨日落组一致性抽查1,000人', '一致性100%，无跨组漂移', '通过'),
    ('埋点延迟', '10-21凌晨02:00~03:00上报延迟', '当日06:00补传完毕，日级计数完整', '通过'),
    ('PC端适配走查', 'PC-Web端吸底按钮渲染走查', '吸底栏遮挡部分商品参数区（已知问题记录PC-ISSUE-03）', '记录待跟进'),
], [22, 44, 52, 26])
ws = wb.create_sheet('SRM观察记录')
fill_sheet(ws, '分流比例逐日观察（SRM过程监控）',
           ['日期', 'A组UV', 'B组UV', '当日A组占比', '偏离50%pp'],
           [(d[0], f'{d[2]:,}', f'{d[4]:,}', f'{d[2] / (d[2] + d[4]) * 100:.2f}%',
             f'{d[2] / (d[2] + d[4]) * 100 - 50:+.2f}') for d in DAYS]
           + [('合计', f'{N1:,}', f'{N2:,}', f'{SRM["share_a"] * 100:.2f}%', f'{SRM["share_a"] * 100 - 50:+.2f}')],
           [13, 11, 11, 13, 12])
save(wb, ATT, '附件05_实验平台配置与埋点校验记录.xlsx')

# ============ 交付物：实验结果检验报告 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '结论与决策链'
kv_sheet(ws, f'{EXP_ID} {EXP_NAME}结果检验报告（出具日{REPORT_DATE}）· 结论与决策链', [
    ('检验结论', '实验组B相对提升+9.26%（z=6.74，p<0.001）统计显著且≥MDE(8%)，但效应高度集中于前3天：W1相对提升+16.81%、W2衰减至+3.35%（衰减比19.9%<50%）且W2不显著（z=1.85<1.96），新奇衰减显著、稳态效应未证实；PC-Web细分显著负向（−15.6%，z=−3.09）。'),
    ('决策', '延长实验+差异化处置（决策矩阵D-延长+差异化）：不进入全量，也不放弃'),
    ('差异化处置', 'PC-Web端即刻回退对照样式（显著负向止损）；移动端（App-iOS/App-Android/小程序H5）维持实验组继续收集证据'),
    ('第二观察窗', f'{EXT_START}~{EXT_END}共7天；延长后窗口可检测MDE约相对{MDE_EXT * 100:.1f}%，足以识别+3%~5%量级稳态效应'),
    ('复审门槛', '第二窗稳态效应显著且相对提升≥MDE(8%)→移动端全量；显著但3.6%~8%→商业评审（零边际成本按钮样式，小效应亦可全量）；不显著→放弃回滚'),
    ('老客专项', '老客细分本期相对变化−1.5%（z=−0.93，不显著）无统计学获益证据；第二窗单独跟踪，若转显著负向则老客同样保持对照'),
    ('分析口径注意', 'PC-Web回退后第二窗流量结构改变，复审须剔除PC-Web或按端分层报告，不得与第一窗混合计算'),
    ('双11节点', '大促11-08开始，第二窗10-31结束、11-01~11-05复审，可在大促前完成样式决策'),
])
ws = wb.create_sheet('主效应显著性检验')
fill_sheet(ws, '主效应z检验复算明细（pooled两比例检验）',
           ['检验要素', '数值', '复算口径'], [
    ('A组加购率 p_A', f'{MAIN["pa"] * 100:.2f}%', f'{X1:,}/{N1:,}'),
    ('B组加购率 p_B', f'{MAIN["pb"] * 100:.2f}%', f'{X2:,}/{N2:,}'),
    ('绝对差', f'+{CI["diff"] * 100:.2f}pp', f'{CI["diff"] * 100:.4f}pp'),
    ('相对提升', f'+{CI["rel"] * 100:.2f}%', '(p_B−p_A)/p_A'),
    ('p_pool', f'{MAIN["p_pool"]:.6f}', f'({X1:,}+{X2:,})/({N1:,}+{N2:,})'),
    ('SE(pooled)', f'{MAIN["se_pooled"]:.6f}', 'sqrt(p_pool(1−p_pool)(1/n_A+1/n_B))'),
    ('z值', f'{MAIN["z"]:.2f}', f'z=(p_B−p_A)/SE={MAIN["z"]:.4f}'),
    ('p值（双侧）', f'{MAIN["p"]:.2e}', '2×(1−Φ(|z|))，p<0.001'),
    ('显著性结论', f'显著为正（p<{ALPHA}且相对提升{CI["rel"] * 100:.2f}%≥MDE{MDE_REL * 100:.0f}%）', '规则R2'),
], [22, 34, 78])
ws = wb.create_sheet('置信区间与功效复核')
fill_sheet(ws, '置信区间、MDE对照与统计功效复核',
           ['项目', '数值', '口径/判定'], [
    ('率差95%CI', f'[+{CI["lo"] * 100:.2f}pp, +{CI["hi"] * 100:.2f}pp]', '(p_B−p_A)±1.96×SE_unpooled'),
    ('相对提升95%CI', f'[+{CI["rel_lo"] * 100:.2f}%, +{CI["rel_hi"] * 100:.2f}%]', '率差CI/p_A'),
    ('MDE对照', f'点估计+{CI["rel"] * 100:.2f}%≥MDE {MDE_REL * 100:.0f}%；CI下限+{CI["rel_lo"] * 100:.2f}%<MDE', '点估计过线但区间下限不过线，须结合新奇效应判断'),
    ('事前样本量推导', f'n={SS["n_ceil"]:,}/组', f'(1.96+0.8416)²×[p1(1−p1)+p2(1−p2)]/(p2−p1)²，p2=18.5%×1.08={SS["p2_design"] * 100:.2f}%'),
    ('实际样本量', f'{N1:,}/{N2:,}（约为所需{min(N1, N2) / SS["n_ceil"]:.1f}倍）', '主要指标功效充足'),
    ('事后功效（整体）', f'{POWER_MAIN * 100:.1f}%', '以观测+1.71pp为真值，≈100%'),
    ('事后功效（W2窗）', f'{W2["power"] * 100:.1f}%', f'功效<{POWER_REQ * 100:.0f}%→W2「不显著」只能判「证据不足」不能判「无效应」（规则R6）'),
    ('W2窗可检测MDE', f'约相对{MDE_W2 * 100:.1f}%', 'W2样本量不足以可靠检测<5%的稳态效应'),
    ('延长后可检测MDE', f'约相对{MDE_EXT * 100:.1f}%', '第二窗7天累积后检测能力足够覆盖+3%~5%量级'),
], [22, 52, 66])
ws = wb.create_sheet('SRM与有效性校验')
fill_sheet(ws, 'SRM样本比例失配卡方检验与实验有效性',
           ['检验要素', '数值', '判定'], [
    ('A组UV占比', f'{SRM["share_a"] * 100:.2f}%', f'{N1:,}/{SRM["total"]:,}'),
    ('B组UV占比', f'{SRM["share_b"] * 100:.2f}%', f'{N2:,}/{SRM["total"]:,}'),
    ('期望占比', '50.00%/50.00%', f'期望每组{SRM["expected_a"]:,.1f}'),
    ('卡方统计量χ²', f'{SRM["chi2"]:.3f}', 'χ²=Σ(观察−期望)²/期望，df=1'),
    ('p值', f'{SRM["p"]:.4f}', 'p≥0.01→无失配（临界6.63）'),
    ('SRM结论', '分流有效，无样本比例失配', '规则R1通过'),
    ('埋点校验', '曝光99.7%/点击丢失0.3%两组一致/跨组漂移0', '附件05，实验有效性成立'),
    ('完整性', '无中途改量/提前止烧/重启', '实验完整性通过'),
], [22, 52, 60])
ws = wb.create_sheet('新奇效应观察窗')
nov_rows = []
for date, wk, na, xa, nb, xb in DAYS:
    pa, pb = xa / na, xb / nb
    nov_rows.append((date, wk, f'{pa * 100:.2f}%', f'{pb * 100:.2f}%', f'{(pb / pa - 1) * 100:+.1f}%',
                     'W1' if DAYS.index((date, wk, na, xa, nb, xb)) < 3 else 'W2'))
fill_sheet(ws, '逐日效应与新奇效应观察窗分析',
           ['日期', '星期', 'A组加购率', 'B组加购率', '当日相对提升', '观察窗'], nov_rows, [13, 8, 11, 11, 13, 9])
ws.append([])
ws.append(['观察窗对比', 'A组加购率', 'B组加购率', '相对提升', 'z值', 'p值', '判定'])
style_header(ws, ws.max_row, 7)
ws.append(['W1前3天(10-18~10-20)', f'{W1["pa"] * 100:.2f}%', f'{W1["pb"] * 100:.2f}%', f'{W1["rel"] * 100:+.2f}%',
           f'{W1["z"]:.2f}', f'{W1["p"]:.2e}', '显著正向'])
ws.append(['W2后4天(10-21~10-24)', f'{W2["pa"] * 100:.2f}%', f'{W2["pb"] * 100:.2f}%', f'{W2["rel"] * 100:+.2f}%',
           f'{W2["z"]:.2f}', f'{W2["p"]:.4f}', '不显著'])
ws.append(['衰减比(W2/W1)', '—', '—', f'{DECAY * 100:.1f}%', '—', '—',
           f'<{NOVELTY_RATIO * 100:.0f}%临界 → 新奇衰减显著'])
wrap_all(ws, 3)
ws = wb.create_sheet('细分人群异质性矩阵')
het_rows = []
for s in SEG_STATS:
    het_rows.append((s['dim'], s['seg'], f'{s["pa"] * 100:.2f}%', f'{s["pb"] * 100:.2f}%',
                     f'{s["rel"] * 100:+.1f}%', f'{s["z"]:+.2f}',
                     f'{s["p"]:.2e}' if s['p'] < 0.001 else f'{s["p"]:.4f}', s['verdict']))
fill_sheet(ws, '细分人群三维 uplift 矩阵（9个预设细分全量报告）',
           ['维度', '细分人群', 'A组加购率', 'B组加购率', '相对提升', 'z值', 'p值', '判定'],
           het_rows, [10, 24, 11, 11, 11, 9, 11, 12])
ws.append([])
ws.append(['异质性结论'])
ws.append(['客户类型：效应高度集中于新客（+29.0%，z=+11.88）；老客−1.5%不显著，无统计学获益证据，效应结构提示新奇效应集中于新客'])
ws.append(['设备：移动端三端一致正向（+10.0%~+12.7%均显著）；PC-Web显著负向（−15.6%，z=−3.09），与附件05走查记录PC-ISSUE-03（吸底栏遮挡参数区）互为印证'])
ws.append(['渠道：自然搜索/信息流/私域显著正向（+9.6%~+15.0%）；短视频种草−0.4%不显著，冲动型流量对按钮样式不敏感'])
wrap_all(ws, 3)
ws = wb.create_sheet('护栏指标复核')
fill_sheet(ws, '护栏指标复核（规则R5）',
           ['指标', 'A组', 'B组', '相对变化', 'z值', '判定'], [
    ('加购→下单率', f'{GUARD_STATS["cart_to_order"]["pa"] * 100:.2f}%', f'{GUARD_STATS["cart_to_order"]["pb"] * 100:.2f}%',
     f'{GUARD_STATS["cart_to_order"]["rel"] * 100:+.2f}%', f'{GUARD_STATS["cart_to_order"]["z"]:.2f}',
     f'劣化{abs(GUARD_STATS["cart_to_order"]["rel"]) * 100:.2f}%≤容差{GUARD_TOL_REL * 100:.0f}%且不显著 → 通过'),
    ('商详页跳出率', f'{GUARD_STATS["bounce"]["pa"] * 100:.2f}%', f'{GUARD_STATS["bounce"]["pb"] * 100:.2f}%',
     f'{GUARD_STATS["bounce"]["rel"] * 100:+.2f}%', f'{GUARD_STATS["bounce"]["z"]:.2f}', '显著下降=改善 → 通过'),
    ('UV→下单转化率(次级)', f'{GUARD_STATS["uv_to_order"]["pa"] * 100:.2f}%', f'{GUARD_STATS["uv_to_order"]["pb"] * 100:.2f}%',
     f'{GUARD_STATS["uv_to_order"]["rel"] * 100:+.2f}%', f'{GUARD_STATS["uv_to_order"]["z"]:.2f}',
     '次级指标显著为正，与主指标方向一致'),
], [20, 11, 11, 11, 9, 52])
ws = wb.create_sheet('决策与后续行动')
fill_sheet(ws, '决策推导链与后续行动清单',
           ['步骤', '判定', '依据'], [
    ('1.SRM校验', '通过（χ²=0.62，p=0.43）', '分流有效，实验可判'),
    ('2.主效应', f'显著为正（z=6.74，p<0.001，+{CI["rel"] * 100:.2f}%≥MDE8%）', '规则R2'),
    ('3.新奇效应', f'衰减显著（衰减比{DECAY * 100:.1f}%<50%，W2 z=1.85<1.96）', '规则R3 → 稳态效应未证实'),
    ('4.细分负向', 'PC-Web显著负向（−15.6%，z=−3.09）', '规则R4 → 存在显著负向细分'),
    ('5.护栏', '通过（加购→下单劣化1.11%≤2%容差，跳出率改善）', '规则R5'),
    ('6.决策命中', '决策矩阵D-延长+差异化', '显著为正+新奇衰减+显著负向细分'),
    ('7.即刻动作', 'PC-Web回退对照样式止损；移动端维持实验组', '差异化处置'),
    ('8.第二观察窗', f'{EXT_START}~{EXT_END}；可检测MDE约相对{MDE_EXT * 100:.1f}%', '功效足够识别+3%~5%稳态效应'),
    ('9.复审口径', '剔除PC-Web或按端分层；不与第一窗混合计算', '流量结构已改变'),
    ('10.复审门槛', '稳态显著且≥8%→移动端全量；3.6%~8%→商业评审；不显著→放弃回滚', '决策矩阵D-延长复审条款'),
    ('11.时间衔接', '11-01~11-05复审，双11(11-08)前完成样式决策', '大促节点'),
], [16, 64, 40])
save(wb, DEL, 'EXP-2025-CART-007加购按钮实验结果检验报告.xlsx')

# ============ stats.json ============
stats = OrderedDict([
    ('experiment', OrderedDict([('id', EXP_ID), ('name', EXP_NAME), ('brand', BRAND),
                                ('period', f'{EXP_START}~{EXP_END}'), ('report_date', REPORT_DATE),
                                ('baseline', BASELINE), ('mde_rel', MDE_REL), ('alpha', ALPHA),
                                ('power_req', POWER_REQ)])),
    ('totals', OrderedDict([('n1', N1), ('x1', X1), ('n2', N2), ('x2', X2),
                            ('p1', round(MAIN['pa'], 6)), ('p2', round(MAIN['pb'], 6))])),
    ('main_test', OrderedDict([
        ('p_pool', round(MAIN['p_pool'], 6)), ('se_pooled', round(MAIN['se_pooled'], 6)),
        ('z', round(MAIN['z'], 4)), ('p_value', MAIN['p']),
        ('diff_pp', round(CI['diff'] * 100, 4)), ('rel_uplift_pct', round(CI['rel'] * 100, 2)),
        ('ci95_abs_pp', [round(CI['lo'] * 100, 4), round(CI['hi'] * 100, 4)]),
        ('ci95_rel_pct', [round(CI['rel_lo'] * 100, 2), round(CI['rel_hi'] * 100, 2)]),
    ])),
    ('sample_size', OrderedDict([('n_per_group_raw', round(SS['n_per_group'], 1)),
                                 ('n_per_group_ceil', SS['n_ceil']),
                                 ('z_alpha', round(SS['z_alpha'], 4)), ('z_beta', round(SS['z_beta'], 4)),
                                 ('p2_design', round(SS['p2_design'], 6)),
                                 ('actual_ratio', round(min(N1, N2) / SS['n_ceil'], 2)),
                                 ('posthoc_power_overall', round(POWER_MAIN, 4))])),
    ('srm', OrderedDict([('chi2', round(SRM['chi2'], 4)), ('p_value', round(SRM['p'], 4)),
                         ('share_a', round(SRM['share_a'], 6)), ('share_b', round(SRM['share_b'], 6)),
                         ('pass', d_srm_pass)])),
    ('novelty', OrderedDict([
        ('w1', {k: (round(v, 6) if isinstance(v, float) else v) for k, v in W1.items()}),
        ('w2', {k: (round(v, 6) if isinstance(v, float) else v) for k, v in W2.items()}),
        ('decay_ratio', round(DECAY, 4)), ('decay_threshold', NOVELTY_RATIO),
        ('novelty_significant', d_novelty),
        ('mde_w2_rel', round(MDE_W2, 4)), ('mde_ext_rel', round(MDE_EXT, 4)),
    ])),
    ('daily', [{'date': d[0], 'weekday': d[1], 'na': d[2], 'xa': d[3], 'nb': d[4], 'xb': d[5],
                'pa': round(d[3] / d[2], 6), 'pb': round(d[5] / d[4], 6),
                'rel': round(d[5] / d[4] / (d[3] / d[2]) - 1, 4)} for d in DAYS]),
    ('segments', [{k: (round(v, 6) if isinstance(v, float) else v) for k, v in s.items()} for s in SEG_STATS]),
    ('guardrails', {k: {kk: (round(vv, 6) if isinstance(vv, float) else vv) for kk, vv in v.items()}
                    for k, v in GUARD_STATS.items()}),
    ('decision', DECISION),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done; z=%.2f rel=%.2f%% decay=%.1f%% srm_chi2=%.3f decision=%s'
      % (MAIN['z'], CI['rel'] * 100, DECAY * 100, SRM['chi2'], DECISION['conclusion']))
