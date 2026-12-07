#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037506008108836 配置推荐策略参数（P1 meta_hit=true）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby算法运营专员，基准日2026-01-05（年货节启动前），为春季新品季
# （2026-01-12起三波上架24个新品SKU）配置《新品冷启动探索参数配置表》：
# 5场景×6冷启动参数（explore_quota/new_boost_base/explore_days/fresh_window/per_user_cap/
# ramp_days）+ EXP-03分层提权 + EXP-04在窗加权分配 + EXP-07 CTR损失风险评估。
import json, os, sys
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all, HDR_FONT  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

BASE_DATE = '2026-01-05'          # 配置基准日（年货节启动前）
WIN = '2026-01-12 起（春季新品季，年货节窗口）'

# ============ 1. 场景与现行/新参数（附件01 + 附件04 I-01~06） ============
# (code, name, daily_impr千次/日)
SCENES = [
 ('S1', '首页猜你喜欢',   850),
 ('S2', '搜索结果页',     420),
 ('S3', '详情页相关推荐', 360),
 ('S4', '购物车推荐',     150),
 ('S5', '推送召回',       280),
]
# 参数: (现行值, 新值, 指令)
PARAMS = {
 'explore_quota':  dict(label='探索位流量占比',   cur=[0.04, 0.03, 0.05, 0.02, 0.04], new=[0.08, 0.05, 0.08, 0.04, 0.06], ins='I-01', rng='[0.02,0.12]'),
 'new_boost_base': dict(label='新品基础提权系数', cur=[1.20, 1.15, 1.25, 1.10, 1.20], new=[1.50, 1.40, 1.45, 1.30, 1.45], ins='I-02', rng='[1.0,2.0]'),
 'explore_days':   dict(label='探索期天数',       cur=[14, 14, 21, 14, 14],           new=[21, 21, 21, 21, 21],           ins='I-03', rng='[7,28]'),
 'fresh_window':   dict(label='新品认定窗口天数', cur=[30, 30, 30, 30, 30],           new=[45, 45, 45, 45, 45],           ins='I-04', rng='[14,60]'),
 'per_user_cap':   dict(label='单用户日新品曝光上限', cur=[6, 4, 5, 3, 4],            new=[8, 6, 6, 4, 5],               ins='I-05', rng='[2,10]'),
 'ramp_days':      dict(label='配额生效爬坡天数', cur=[7, 7, 7, 7, 7],                new=[4, 4, 4, 4, 4],               ins='I-06', rng='[1,14]'),
}
PKEYS = ['explore_quota', 'new_boost_base', 'explore_days', 'fresh_window', 'per_user_cap', 'ramp_days']

# ============ 2. 规则常量（附件02 EXP-01~08） ============
TIER_COEF = {'S': 1.25, 'A': 1.00, 'B': 0.80}   # EXP-03
TIER_W = {'S': 3, 'A': 2, 'B': 1}               # EXP-04
BOOST_CAP = 2.0                                  # EXP-03 上限
APR_LINE = 0.20                                  # EXP-06 |相对变动|>20%需审批
COLD_FACTOR = 0.55                               # EXP-07/附件05 保守口径
LOSS_LINE = 0.08                                 # EXP-07 CTR损失放行线
OLD_SHARE_LINE = 0.88                            # EXP-07 老品份额下限

# ============ 3. 变动/审批计算 ============
rows_param = []   # 每行: 场景/参数/现行/新值/Δ%/审批标记/指令
for si, (code, name, impr) in enumerate(SCENES):
    for pk in PKEYS:
        p = PARAMS[pk]
        cur, new = p['cur'][si], p['new'][si]
        if new == cur:
            delta, tag = 0.0, '维持'
        else:
            delta = (new - cur) / cur
            tag = '需审批' if abs(delta) > APR_LINE + 1e-12 else '常规调整'
            if abs(abs(delta) - APR_LINE) < 1e-9:
                tag = '常规调整(边界复核)'
        rows_param.append(dict(scene=name, scode=code, pkey=pk, plabel=p['label'],
                               cur=cur, new=new, delta=delta, tag=tag, ins=p['ins']))
n_apr = sum(1 for r in rows_param if r['tag'] == '需审批')
n_reg = sum(1 for r in rows_param if r['tag'].startswith('常规'))
n_keep = sum(1 for r in rows_param if r['tag'] == '维持')

# ============ 4. EXP-03 分层提权矩阵 ============
tiers = ['S', 'A', 'B']
boost_new, boost_cur = {}, {}
for si, (code, name, impr) in enumerate(SCENES):
    for t in tiers:
        boost_new[(code, t)] = round(min(PARAMS['new_boost_base']['new'][si] * TIER_COEF[t], BOOST_CAP), 4)
        boost_cur[(code, t)] = round(min(PARAMS['new_boost_base']['cur'][si] * TIER_COEF[t], BOOST_CAP), 4)

# ============ 5. EXP-04 探索位曝光与SKU分配 ============
explore_cur = {c: round(impr * PARAMS['explore_quota']['cur'][i], 4) for i, (c, n, impr) in enumerate(SCENES)}
explore_new = {c: round(impr * PARAMS['explore_quota']['new'][i], 4) for i, (c, n, impr) in enumerate(SCENES)}
tot_cur, tot_new = round(sum(explore_cur.values()), 4), round(sum(explore_new.values()), 4)

# 波次: W1(01-12): S3/A4/B3; W2(01-26): S2/A3/B3; W3(02-09): S1/A3/B2
WAVES = {'W1': ('2026-01-12', {'S': 3, 'A': 4, 'B': 3}), 'W2': ('2026-01-26', {'S': 2, 'A': 3, 'B': 3}), 'W3': ('2026-02-09', {'S': 1, 'A': 3, 'B': 2})}
POOL = {'S': 6, 'A': 10, 'B': 8}

def alloc(counts):
    """EXP-04: 单SKU份额=tier_weight/Σ在窗加权数；返回{tier: {scene: 次日曝光}}（未取整，展示层再四舍五入）"""
    den = sum(counts[t] * TIER_W[t] for t in tiers)
    out = {}
    for t in tiers:
        share = TIER_W[t] / den
        out[t] = {c: explore_new[c] * share for c, *_ in SCENES}
    return den, out

denA, allocA = alloc(WAVES['W1'][1])          # Phase A 仅W1在窗
denB, allocB = alloc(POOL)                    # Phase B 全池在窗
totA = {t: sum(allocA[t].values()) for t in tiers}
totB = {t: sum(allocB[t].values()) for t in tiers}
d21B = {t: round(totB[t] * 21 * 1000) for t in tiers}   # 21天探索期曝光(次)

# ============ 6. EXP-07 风险评估 ============
CTR = {'S1': 0.032, 'S2': 0.058, 'S3': 0.026, 'S4': 0.041, 'S5': 0.018}
CVR = {'S1': 0.011, 'S2': 0.023, 'S3': 0.009, 'S4': 0.017, 'S5': 0.005}
base_clicks = sum(impr * CTR[c] for c, n, impr in SCENES)          # 基线日点击(千次)
loss_new = {c: round(explore_new[c] * CTR[c] * (1 - COLD_FACTOR), 5) for c, *_ in SCENES}
loss_cur = {c: round(explore_cur[c] * CTR[c] * (1 - COLD_FACTOR), 5) for c, *_ in SCENES}
loss_new_t, loss_cur_t = round(sum(loss_new.values()), 5), round(sum(loss_cur.values()), 5)
loss_pct_new, loss_pct_cur = loss_new_t / base_clicks, loss_cur_t / base_clicks
old_share = {c: round(1 - PARAMS['explore_quota']['new'][i], 4) for i, (c, n, impr) in enumerate(SCENES)}

print('探索位 现行%.1f→新%.1f千/日 (+%.1f%%)' % (tot_cur, tot_new, (tot_new / tot_cur - 1) * 100))
print('基线日点击 %.2f千; CTR损失 新%.5f千=%.2f%% 现行%.5f千=%.2f%%' % (base_clicks, loss_new_t, loss_pct_new * 100, loss_cur_t, loss_pct_cur * 100))
print('审批%d 常规%d 维持%d / 共%d' % (n_apr, n_reg, n_keep, len(rows_param)))
print('PhaseA den=%d' % denA, {t: round(totA[t], 4) for t in tiers})
print('PhaseB den=%d' % denB, {t: round(totB[t], 4) for t in tiers}, '21d', d21B)
for c, n, i in SCENES:
    print(c, n, 'boost', {t: boost_new[(c, t)] for t in tiers}, 'quota', PARAMS['explore_quota']['new'][SCENES.index((c, n, i))])

# ============ 7. 附件01 推荐场景现行冷启动参数表 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '现行冷启动参数'
write_title(ws, '棉朵BloomBaby · 附件01 推荐场景现行冷启动参数表（基准日%s，口径：2025-12月度日均）' % BASE_DATE, 10)
ws.append([])
hdr = ['场景代码', '推荐场景', '日均曝光位(千次/日)', 'explore_quota探索位流量占比', 'new_boost_base新品基础提权系数', 'explore_days探索期天数', 'fresh_window新品认定窗口天数', 'per_user_cap单用户日新品曝光上限', 'ramp_days配额生效爬坡天数', '说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
note = {
 'S1': '主流量入口，新品曝光主阵地',
 'S2': '意图最强流量，提权偏保守防干扰相关性',
 'S3': '探索期口径最长场景（现行21天）',
 'S4': '下单临门场景，探索位占比最低',
 'S5': '主动触达渠道，配额受推送频控约束',
}
for i, (code, name, impr) in enumerate(SCENES):
    ws.append([code, name, impr] + [PARAMS[pk]['cur'][i] for pk in PKEYS] + [note[code]])
autowidth(ws, [9, 16, 16, 20, 24, 18, 22, 24, 20, 40])
wrap_all(ws, 3)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('场景范围', '独立站Shopify+App共5个推荐场景；附件01参数为现行生效值，是本次配置基线唯一来源'),
 ('explore_quota', '探索位流量占比=该场景曝光位中划拨给新品冷启动探索的占比（0~1），划拨曝光=日均曝光位×quota'),
 ('new_boost_base', '新品基础提权系数=探索位内新品排序分的基准加成基数，最终提权=base×战略分层系数（EXP-03）'),
 ('explore_days', '探索期天数=新品上架后享受探索位配额的天数'),
 ('fresh_window', '新品认定窗口=上架天数≤该值的SKU计入新品池并参与EXP-04分配'),
 ('per_user_cap', '单用户日新品曝光上限=同一用户单日全场景新品曝光次数上限（体验保护参数，不进入曝光测算）'),
 ('ramp_days', '配额生效爬坡天数=新quota从0线性爬至目标值的天数'),
 ('日均曝光位', '2025-12月度各场景日均推荐曝光位（千次/日），为EXP-04曝光测算分母，属流量事实不属可调参数'),
]:
    ws2.append([a, b])
autowidth(ws2, [18, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_推荐场景现行冷启动参数表.xlsx')); print('att01 done')

# ============ 8. 附件02 冷启动参数配置规则 EXP-01~08 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '配置规则EXP-01~08'
write_title(ws, '棉朵BloomBaby · 附件02 冷启动参数配置规则（EXP-01~08，本次配置唯一判定依据）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '规则内容/公式', '处置/参数']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rules = [
 ['EXP-01', '适用范围', '本次配置覆盖5个推荐场景（附件01）×6项冷启动参数（explore_quota/new_boost_base/explore_days/fresh_window/per_user_cap/ramp_days）=30项；未列入附件04指令的参数保持现行值；日均曝光位为流量事实非可调参数', '30项参数'],
 ['EXP-02', '参数范围', 'explore_quota∈[0.02,0.12]；new_boost_base∈[1.0,2.0]；explore_days∈[7,28]；fresh_window∈[14,60]；per_user_cap∈[2,10]；ramp_days∈[1,14]；全部新值须在范围内方可下发', '范围校验'],
 ['EXP-03', '分层提权公式', 'SKU最终提权系数=min(new_boost_base×tier_coef, 2.0)，保留4位小数；tier_coef按附件03战略分层：S级=1.25、A级=1.00、B级=0.80；最终提权作用于探索位内新品排序分', 'S/A/B三档'],
 ['EXP-04', '探索位分配公式', '①场景探索位日曝光=日均曝光位×explore_quota；②探索位内单SKU份额=该SKU tier_weight/Σ（当刻在窗新品SKU数×各自tier_weight)，tier_weight：S=3/A=2/B=1；③在窗=上架天数≤fresh_window；④分波次上市时按当刻在窗池计算分配，须给出各阶段分配值', '加权分配'],
 ['EXP-05', '联动约束', 'explore_quota上调的场景，new_boost_base必须同步上调；任一下调须同步下调；禁止反向配置（quota↑而boost↓或反之）', '同向同调'],
 ['EXP-06', '审批规则', '参数相对变动|Δ%|>20%→标记"需审批"（算法负责人+增长总监双签）；|Δ%|≤20%→常规调整；|Δ%|=20%整的贴边值判常规调整但须在审批汇总中标注"边界复核"；现行=新值标"维持"', '>±20%审批线'],
 ['EXP-07', '熔断与风险', '①下发前测算：预估大盘CTR损失=Σ（场景新探索位曝光×场景CTR基线×(1−cold_factor)）÷基线日点击≤8%方可全量下发；cold_factor统一取0.55（附件05实测口径的保守取整）；②上线熔断：任一场景探索位新品CTR连续3日<该场景CTR基线×50%→该场景quota回退50%并冻结boost；③老品曝光份额=1−quota须≥88%', '损失≤8%'],
 ['EXP-08', '交付要求', '输出《新品冷启动探索参数配置表》xlsx含5表：参数配置总表（现行→新值→Δ%→审批标记→指令）、分层提权矩阵、探索位曝光与SKU分配、约束校验与审批汇总、风险评估与目标核对；全部数字须可由附件01~05复算', '五表结构'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [10, 18, 110, 16])
wrap_all(ws, ws.max_row - len(rules) + 1)
ws2 = wb.create_sheet('参数字典')
ws2.append(['参数', '类型', '范围', '现行→新值', '对应指令']); style_header(ws2, 1, 5)
for pk in PKEYS:
    p = PARAMS[pk]
    ws2.append([pk + ' ' + p['label'], 'float/int', p['rng'],
                '；'.join('%s→%s' % (p['cur'][i], p['new'][i]) for i in range(5)), p['ins']])
autowidth(ws2, [34, 10, 12, 60, 9])
wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_冷启动参数配置规则.xlsx')); print('att02 done')

# ============ 9. 附件03 Q1新品池与上市波次表 ============
# (code, 品名, 类目, 售价USD, 毛利率%, 首批库存件, 战略级, 波次)
SKU = [
 ('BB-1100', '双向轻便婴儿车Pro',     '大件-出行',   329.00, 42, 1200, 'S', 'W1'),
 ('NB-DB02', '夜用纸尿裤升级款L码',    '耗材-纸尿裤',  32.90, 55, 8000, 'S', 'W1'),
 ('BF-160',  '防胀气宽口径奶瓶套装',   '喂养-奶瓶',    24.90, 58, 6000, 'S', 'W1'),
 ('FM-03',   '蒸煮搅拌辅食机二代',     '喂养-电器',    89.00, 48, 2500, 'A', 'W1'),
 ('SC-260',  '保温吸管杯320ml',       '喂养-水杯',    18.90, 60, 7000, 'A', 'W1'),
 ('SW-70',   '感统训练球套装',         '玩具-感统',    26.90, 62, 3000, 'A', 'W1'),
 ('SL-40',   '分腿式婴儿睡袋',         '家居-睡眠',    39.90, 57, 3500, 'A', 'W1'),
 ('TY-30',   '硅胶咬胶礼盒',           '玩具-牙胶',    12.90, 65, 9000, 'B', 'W1'),
 ('MP-70',   '加厚隔尿垫3片装',        '家居-护理',    22.90, 59, 5000, 'B', 'W1'),
 ('FC-20',   '辅食冷冻格套装',         '喂养-餐具',    15.90, 63, 6500, 'B', 'W1'),
 ('CS-210',  '360°旋转安全座椅',      '大件-座椅',   459.00, 38,  800, 'S', 'W2'),
 ('BS-310',  '氨基酸婴儿洗护套装',     '洗护-沐浴',    34.90, 61, 5000, 'S', 'W2'),
 ('CM-95',   '护脊椰棕床垫',           '家居-床垫',   119.00, 45, 1500, 'A', 'W2'),
 ('DP-100',  '大容量妈咪包Pro',        '出行-箱包',    49.90, 58, 4000, 'A', 'W2'),
 ('HC-50',   '可折叠宝宝餐椅',         '喂养-餐椅',    79.00, 46, 2200, 'A', 'W2'),
 ('PM-80',   'XPE加厚爬行垫',          '家居-地垫',    59.90, 50, 2800, 'B', 'W2'),
 ('HM-90',   '婴儿房恒湿加湿器',       '家居-电器',    45.90, 52, 2600, 'B', 'W2'),
 ('TH-10',   '耳额两用体温计',         '健康-器械',    29.90, 56, 5500, 'B', 'W2'),
 ('TK-110',  '早教积木字母版108粒',    '玩具-积木',    42.90, 60, 3200, 'S', 'W3'),
 ('BS-5',    '有机棉床品五件套',       '家居-床品',    69.90, 54, 2000, 'A', 'W3'),
 ('HC-60',   '静音婴儿理发器',         '健康-电器',    35.90, 57, 3800, 'A', 'W3'),
 ('CM-55',   '金盏花护臀膏120g',       '洗护-护臀',    14.90, 64, 7500, 'A', 'W3'),
 ('FW-80P',  '加厚珍珠纹湿巾80抽×6',   '耗材-湿巾',    16.90, 58, 9500, 'B', 'W3'),
 ('MB-310',  '轻便可登机安全提篮',     '大件-提篮',   189.00, 44, 1100, 'B', 'W3'),
]
assert len(SKU) == 24
assert {t: sum(1 for s in SKU if s[6] == t) for t in tiers} == POOL
for w, (d, cnt) in WAVES.items():
    got = {t: sum(1 for s in SKU if s[7] == w and s[6] == t) for t in tiers}
    assert got == cnt, (w, got, cnt)

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '新品池清单'
write_title(ws, '棉朵BloomBaby · 附件03 Q1新品池与上市波次表（24个SKU：S级6/A级10/B级8，三波上市）', 9)
ws.append([])
hdr = ['SKU编码', '品名', '类目', '售价(USD)', '毛利率%', '首批库存(件)', '战略分层', '上市波次', '预计上架日']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for s in SKU:
    ws.append(list(s) + [WAVES[s[7]][0]])
autowidth(ws, [10, 24, 12, 10, 9, 12, 9, 9, 13])
wrap_all(ws, 3)
ws2 = wb.create_sheet('分层与波次口径')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('战略分层口径', 'S级=公司级主推新品（提权系数1.25/分配权重3）：6个；A级=品类主推（1.00/权重2）：10个；B级=常规上新（0.80/权重1）：8个；分层由商品中心+算法运营联合评定锁定'),
 ('波次计划', 'W1波2026-01-12上架10个（S3/A4/B3）；W2波2026-01-26上架8个（S2/A3/B3）；W3波2026-02-09上架6个（S1/A3/B2）'),
 ('在窗池口径', 'fresh_window=45天：W1/W2/W3波次SKU在各自上架后45天内计入新品池；2026-02-09~02-26为全池24 SKU同时在窗期（Phase B）；2026-01-12~01-25仅W1波10 SKU在窗（Phase A）'),
 ('库存与毛利', '首批库存与毛利率为商品中心排产事实，供审批评估探索流量承接能力参考，不直接进入EXP-04分配公式'),
]:
    ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_Q1新品池与上市波次表.xlsx')); print('att03 done')

# ============ 10. 附件04 业务目标与调整指令 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '业务目标G-01~05'
write_title(ws, '棉朵BloomBaby · 附件04 Q1业务目标与调整指令（配置基准日%s）' % BASE_DATE, 4)
ws.append([])
hdr = ['目标编号', '目标内容', '量化口径', '依据']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
goals = [
 ['G-01', '新品冷启动曝光达成', '21天探索期单SKU探索位总曝光：S级≥150,000次/A级≥100,000次/B级≥50,000次（按Phase B全池在窗口径评估）', '商品中心新品季OKR'],
 ['G-02', '大盘CTR损失控制', '预估大盘CTR损失（EXP-07①口径）≤8%', '算法团队风险红线'],
 ['G-03', '探索配额红线', '单场景explore_quota≤0.12（平台体验红线）', '推荐系统容量规范'],
 ['G-04', '新品均匀覆盖', '任一分层单SKU全场景日探索曝光合计≥3,000次（Phase B口径）', '防探索位头部集中'],
 ['G-05', '审批合规覆盖', 'EXP-06口径下需审批项100%进入审批清单并标记', '算法变更治理'],
]
for r in goals:
    ws.append(r)
autowidth(ws, [10, 22, 78, 26])
wrap_all(ws, 4)
ws2 = wb.create_sheet('调整指令I-01~06')
ws2.append(['指令编号', '指令内容', '涉及参数', '对应目标']); style_header(ws2, 1, 4)
ins = [
 ['I-01', '提升探索位流量占比：首页0.04→0.08、搜索0.03→0.05、详情页0.05→0.08、购物车0.02→0.04、推送0.04→0.06', 'explore_quota×5', 'G-01/G-03'],
 ['I-02', '新品基础提权系数同步上调（EXP-05联动）：首页1.20→1.50、搜索1.15→1.40、详情页1.25→1.45、购物车1.10→1.30、推送1.20→1.45', 'new_boost_base×5', 'G-01'],
 ['I-03', '探索期天数全场景统一为21天（详情页现行21天维持）', 'explore_days×5', 'G-01'],
 ['I-04', '新品认定窗口全场景30→45天（覆盖三波上市错峰期）', 'fresh_window×5', 'G-01'],
 ['I-05', '单用户日新品曝光上限上调：首页6→8、搜索4→6、详情页5→6、购物车3→4、推送4→5', 'per_user_cap×5', 'G-04'],
 ['I-06', '配额生效爬坡天数全场景7→4天（年货节窗口前快速到位）', 'ramp_days×5', 'G-02'],
]
for r in ins:
    ws2.append(r)
autowidth(ws2, [10, 95, 20, 13])
wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_业务目标与调整指令.xlsx')); print('att04 done')

# ============ 11. 附件05 冷启动效果基线与熔断阈值 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '场景基线'
write_title(ws, '棉朵BloomBaby · 附件05 冷启动效果基线与熔断阈值（2025-12月度口径）', 7)
ws.append([])
hdr = ['场景代码', '推荐场景', '日均曝光位(千次/日)', 'CTR基线', 'CVR基线', '基线日点击(千次)', '说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c, n, impr in SCENES:
    ws.append([c, n, impr, '%.1f%%' % (CTR[c] * 100), '%.1f%%' % (CVR[c] * 100), round(impr * CTR[c], 2), '2025-12自然流量均值'])
ws.append(['—', '合计/加权', 2060, '—', '—', round(base_clicks, 2), '基线日点击=Σ曝光×CTR'])
autowidth(ws, [9, 16, 17, 9, 9, 15, 30])
wrap_all(ws, 3)
ws2 = wb.create_sheet('上季新品实测')
write_title(ws2, '附件05-表2 上季新品批次实测（2025-10批18 SKU，探索期14天，cold_factor=探索位新品CTR÷场景基线）', 6)
ws2.append([])
hdr2 = ['场景', '探索位新品CTR实测', '场景CTR基线', '实测cold_factor', 'EXP-07取值', '说明']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
measured = {'S1': (0.0176, 0.55), 'S2': (0.0319, 0.55), 'S3': (0.0146, 0.56), 'S4': (0.0230, 0.56), 'S5': (0.0101, 0.56)}
for c, n, impr in SCENES:
    mctr, mf = measured[c]
    ws2.append([n, '%.2f%%' % (mctr * 100), '%.1f%%' % (CTR[c] * 100), mf, 0.55, '统一取0.55保守口径'])
autowidth(ws2, [16, 17, 13, 14, 11, 26])
wrap_all(ws2, 3)
ws3 = wb.create_sheet('熔断阈值')
ws3.append(['编号', '熔断/风险项', '阈值与口径', '处置']); style_header(ws3, 1, 4)
for a, b, c, d in [
 ('RK-01', '下发前CTR损失测算', '预估大盘CTR损失≤8%方可全量下发（EXP-07①）', '超限则回退quota档次重算'),
 ('RK-02', '上线探索位CTR熔断', '探索位新品CTR连续3日<场景基线×50%→该场景quota回退50%并冻结boost（EXP-07②）', '触发后48h内复核'),
 ('RK-03', '老品曝光份额', '老品曝光份额=1−quota≥88%（EXP-07③）', '超限场景不得下发'),
 ('RK-04', '配额爬坡监控', 'ramp_days内每日核对探索位CTR与覆盖SKU数，异常即暂停爬坡', '运营日报'),
]:
    ws3.append([a, b, c, d])
autowidth(ws3, [9, 20, 66, 26])
wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件05_冷启动效果基线与熔断阈值.xlsx')); print('att05 done')

# ============ 12. 交付物《新品冷启动探索参数配置表.xlsx》 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '参数配置总表'
write_title(ws, '棉朵BloomBaby · 新品冷启动探索参数配置表 · Sheet1 参数配置总表（基准日%s，EXP-01~08）' % BASE_DATE, 8)
ws.append([])
hdr = ['推荐场景', '参数', '现行值', '新值', '相对变动Δ%', '审批标记(EXP-06)', '对应指令', '说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
scen_note = {'explore_quota': '探索位=日曝光×quota', 'new_boost_base': 'EXP-05与quota同向',
             'explore_days': '全场景统一21', 'fresh_window': '全场景30→45',
             'per_user_cap': '体验保护参数', 'ramp_days': '全场景7→4'}
cur_scene = None
for r in rows_param:
    ws.append([r['scene'] if r['scene'] != cur_scene else '', r['plabel'] + '(' + r['pkey'] + ')',
               r['cur'], r['new'],
               '维持' if r['tag'] == '维持' else '%+.2f%%' % (r['delta'] * 100),
               r['tag'], r['ins'], scen_note[r['pkey']]])
    cur_scene = r['scene']
autowidth(ws, [15, 30, 8, 8, 12, 16, 8, 22])
wrap_all(ws, 3)

ws2 = wb.create_sheet('分层提权矩阵')
write_title(ws2, 'Sheet2 分层提权矩阵（EXP-03：最终提权=min(new_boost_base×tier_coef,2.0)，S=1.25/A=1.00/B=0.80，4位小数）', 8)
ws2.append([])
hdr2 = ['推荐场景', 'new_boost_base现行→新', 'S级最终提权(现行)', 'S级最终提权(新)', 'A级最终提权(现行)', 'A级最终提权(新)', 'B级最终提权(现行)', 'B级最终提权(新)']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for i, (c, n, impr) in enumerate(SCENES):
    ws2.append([n, '%.2f→%.2f' % (PARAMS['new_boost_base']['cur'][i], PARAMS['new_boost_base']['new'][i])] +
               ['%.4f' % boost_cur[(c, t)] for t in tiers] + ['%.4f' % boost_new[(c, t)] for t in tiers])
autowidth(ws2, [16, 22, 17, 16, 17, 16, 17, 16])
wrap_all(ws2, 3)

ws3 = wb.create_sheet('探索位曝光与SKU分配')
write_title(ws3, 'Sheet3 探索位曝光与新品SKU分配（EXP-04：探索位=日曝光×quota；单SKU份额=tier_weight/Σ在窗加权数）', 8)
ws3.append([])
hdr3 = ['推荐场景', '日均曝光位(千次)', '现行quota', '现行探索位(千次/日)', '新quota', '新探索位(千次/日)', '老品曝光份额(新)', '份额判定(≥88%)']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
for i, (c, n, impr) in enumerate(SCENES):
    ws3.append([n, impr, PARAMS['explore_quota']['cur'][i], explore_cur[c],
                PARAMS['explore_quota']['new'][i], explore_new[c],
                '%.0f%%' % (old_share[c] * 100), '达标' if old_share[c] >= OLD_SHARE_LINE else '不达标'])
ws3.append(['合计', 2060, '—', tot_cur, '—', tot_new, '—', '新配额+78.4%'])
autowidth(ws3, [16, 15, 10, 18, 9, 17, 16, 13])
wrap_all(ws3, 3)
r0 = ws3.max_row + 2
ws3.cell(row=r0, column=1, value='单SKU探索位日曝光分配（次/日）').font = HDR_FONT
hdr3b = ['在窗阶段', '在窗池', 'Σ加权数', '分层', '单SKU份额', '首页', '搜索', '详情页', '购物车', '推送', '全场景合计', '21天探索期曝光(次)']
ws3.append([]); ws3.append(hdr3b); style_header(ws3, ws3.max_row, len(hdr3b))
phase_rows = [
 ('Phase A(01-12~01-25)', 'W1波10 SKU(S3/A4/B3)', denA, allocA, totA, None),
 ('Phase B(02-09起全池)', '全池24 SKU(S6/A10/B8)', denB, allocB, totB, d21B),
]
for ph, pool_s, den, al, tot, d21 in phase_rows:
    for t in tiers:
        share = TIER_W[t] / den
        row = [ph, pool_s, den, t + '级', '%.4f%%' % (share * 100)] + \
              ['%.1f' % (al[t][c] * 1000) for c, *_ in SCENES] + \
              ['%.1f' % (tot[t] * 1000),
               format(d21[t], ',') if d21 else '—(按Phase B评估)']
        ws3.append(row)
autowidth(ws3, [22, 22, 9, 7, 10, 9, 9, 9, 9, 9, 12, 20])
wrap_all(ws3, r0)

ws4 = wb.create_sheet('约束校验与审批汇总')
write_title(ws4, 'Sheet4 约束校验与审批汇总（EXP-02范围/EXP-05联动/EXP-06审批）', 7)
ws4.append([])
hdr4 = ['校验类', '校验项', '口径', '结果', '判定', '明细', '备注']
ws4.append(hdr4); style_header(ws4, ws4.max_row, len(hdr4))
rng_rows = [
 ('EXP-02范围', 'explore_quota', '[0.02,0.12]', '新值0.04~0.08', '通过', '5场景全部在范围', '上限0.12红线余量≥0.04'),
 ('EXP-02范围', 'new_boost_base', '[1.0,2.0]', '新值1.30~1.50', '通过', '5场景全部在范围', '分层后最大1.8750<2.0'),
 ('EXP-02范围', 'explore_days', '[7,28]', '新值全场景21', '通过', '4场景变动+1维持', '—'),
 ('EXP-02范围', 'fresh_window', '[14,60]', '新值全场景45', '通过', '5场景变动', '—'),
 ('EXP-02范围', 'per_user_cap', '[2,10]', '新值4~8', '通过', '5场景变动', '—'),
 ('EXP-02范围', 'ramp_days', '[1,14]', '新值全场景4', '通过', '5场景变动', '—'),
 ('EXP-05联动', 'quota×boost同向', '同向同调', '5场景quota↑且boost↑', '通过', '无反向配置项', '—'),
]
for r in rng_rows:
    ws4.append(list(r)[:7])
autowidth(ws4, [12, 20, 12, 22, 7, 26, 26])
wrap_all(ws4, 3)
r0 = ws4.max_row + 2
ws4.cell(row=r0, column=1, value='审批汇总（EXP-06：|相对变动|>20%需审批；=20%贴边值标注边界复核）').font = HDR_FONT
ws4.append([]); ws4.append(['标记', '项数', '明细', '', '', '', ''])
style_header(ws4, ws4.max_row, 3)
apr_detail = 'quota×5(+50%~+100%); boost×3(首页+25.00%/搜索+21.74%/推送+20.83%); explore_days×4(+50%); fresh_window×5(+50%); per_user_cap×4(+25%~+50%); ramp_days×5(-42.86%)'
reg_detail = '详情页boost+16.00%; 购物车boost+18.18%; 详情页per_user_cap+20.00%(贴边值·边界复核)'
for tag, n, det in [('需审批', n_apr, apr_detail), ('常规调整', n_reg, reg_detail), ('维持', n_keep, '详情页explore_days 21→21')]:
    ws4.append([tag, n, det, '', '', '', ''])
autowidth(ws4, [12, 20, 14, 20, 7, 30, 30])
wrap_all(ws4, r0)

ws5 = wb.create_sheet('风险评估与目标核对')
write_title(ws5, 'Sheet5 风险评估与目标核对（EXP-07+附件05基线，cold_factor=0.55）', 4)
ws5.append([])
ws5.append(['测算项', '数值', '口径', '判定']); style_header(ws5, ws5.max_row, 4)
rows5 = [
 ('基线日点击(千次)', '%.2f' % base_clicks, 'Σ日均曝光×CTR基线（附件05）', '—'),
 ('现行配额CTR损失(千次/日)', '%.5f' % loss_cur_t, 'Σ现行探索位×CTR×(1-0.55)', '占基线%.2f%%' % (loss_pct_cur * 100)),
 ('新配额CTR损失(千次/日)', '%.5f' % loss_new_t, '首页%.3f+搜索%.3f+详情页%.3f+购物车%.3f+推送%.3f' % (loss_new['S1'], loss_new['S2'], loss_new['S3'], loss_new['S4'], loss_new['S5']), '占基线%.2f%%≤8%%→可全量下发' % (loss_pct_new * 100)),
 ('老品曝光份额', '首页92%/搜索95%/详情页92%/购物车96%/推送94%', '1-新quota（EXP-07③）', '全部≥88%达标'),
 ('探索位CTR熔断', '探索位新品CTR连续3日<场景基线×50%', 'EXP-07②/RK-02', '已登记：触发→quota回退50%并冻结boost'),
 ('G-01 新品曝光达成', 'S级%s/A级%s/B级%s次' % (format(d21B['S'], ','), format(d21B['A'], ','), format(d21B['B'], ',')), '21天探索期Phase B口径≥150,000/100,000/50,000', '达标'),
 ('G-02 CTR损失', '%.2f%%' % (loss_pct_new * 100), '≤8%', '达标'),
 ('G-03 配额红线', '单场景最大quota=0.08', '≤0.12', '达标'),
 ('G-04 均匀覆盖', 'B级单SKU日曝光%s次' % format(round(totB['B'] * 1000), ','), '≥3,000次（Phase B）', '达标(贴边+1.9%)'),
 ('G-05 审批覆盖', '需审批%d项全部标记' % n_apr, 'EXP-06', '达标'),
]
for r in rows5:
    ws5.append(list(r))
autowidth(ws5, [24, 60, 40, 30])
wrap_all(ws5, 3)
r0 = ws5.max_row + 2
ws5.cell(row=r0, column=1, value='指令-目标映射（附件04）').font = HDR_FONT
ws5.append([]); ws5.append(['指令', '内容摘要', '映射目标', '预期影响']); style_header(ws5, ws5.max_row, 4)
for iid, summ, g, eff in [
 ('I-01', 'explore_quota五场景上调', 'G-01/G-03', '探索位78.8→140.6千次/日(+78.4%)'),
 ('I-02', 'new_boost_base同步上调(EXP-05)', 'G-01', 'S级最终提权1.6250~1.8750'),
 ('I-03', 'explore_days统一21天', 'G-01', '探索期覆盖三波错峰'),
 ('I-04', 'fresh_window 30→45天', 'G-01', 'W3波仍享完整探索期'),
 ('I-05', 'per_user_cap上调', 'G-04', '单用户新品曝光上限放宽+1~+2'),
 ('I-06', 'ramp_days 7→4天', 'G-02', '配额4天爬满，缩短低置信暴露期'),
]:
    ws5.append([iid, summ, g, eff])
autowidth(ws5, [24, 40, 40, 40])
wrap_all(ws5, r0)
wb.save(os.path.join(DEL, '新品冷启动探索参数配置表.xlsx')); print('deliverable done')

# ============ 13. stats.json ============
stats = dict(
    scenes={c: dict(name=n, daily_impr=impr, ctr=CTR[c]) for c, n, impr in SCENES},
    params={pk: dict(cur=PARAMS[pk]['cur'], new=PARAMS[pk]['new'], ins=PARAMS[pk]['ins']) for pk in PKEYS},
    approval=dict(apr=n_apr, regular=n_reg, keep=n_keep, total=len(rows_param)),
    boost_new={'%s|%s' % (c, t): boost_new[(c, t)] for c, *_ in SCENES for t in tiers},
    boost_cur={'%s|%s' % (c, t): boost_cur[(c, t)] for c, *_ in SCENES for t in tiers},
    explore=dict(cur=explore_cur, new=explore_new, tot_cur=tot_cur, tot_new=tot_new),
    pool=POOL, waves=WAVES, den_phaseA=denA, den_phaseB=denB,
    sku_daily_phaseA={t: totA[t] for t in tiers},
    sku_daily_phaseB={t: totB[t] for t in tiers},
    sku_21d_phaseB=d21B,
    base_clicks=round(base_clicks, 4), loss_new=loss_new, loss_cur=loss_cur,
    loss_new_total=loss_new_t, loss_cur_total=loss_cur_t,
    loss_pct_new=round(loss_pct_new * 100, 4), loss_pct_cur=round(loss_pct_cur * 100, 4),
    old_share=old_share, cold_factor=COLD_FACTOR,
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
