#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057745686826794 · 推荐搜索算法运营工作流/监控推荐模型漂移（B3）
场景：朵芽母婴跨境平台 Dooya，排序模型 v2025.11.11 于 2025-11-11 00:00 全量上线
（双11峰值版本）。需在上线后第4天（11-14）完成上线后漂移监控，判定是否触发
L1/L2/L3预警与处置预案。

产出：attachments 4份xlsx + deliverables 1份xlsx + tmp/derived.json
数据源：tmp/wave39_common.py。
"""
import json, os, sys, math
import openpyxl
from collections import defaultdict
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', '..', 'tmp'))
import wave39_common as W
from xlsxutil import style_sheet

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

SLOT_ROWS = W.slot_day_rows()   # 105 行 日×流量位
CAT_ROWS = W.cat_day_rows()     # 210 行 日×类目
FS = W.FEATURE_SNAPSHOT

# ============ 附件01 模型版本与变更记录 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '模型版本'
hdr = ['版本号', '类型', '上线时间', '状态', '变更说明']
rows = [
 ['rank_model_v2025.10.28', '排序模型（精排）', '2025-10-28 00:00', '已下线', '基线版本：用户/商品/上下文特征+手工交叉特征，排序目标=CTR加权'],
 ['rank_model_v2025.11.11', '排序模型（精排）', '2025-11-11 00:00', '当前线上', '双11峰值版本：①新增大促会场标签特征与价格带特征；②排序目标由CTR改为CTR×CVR联合加权；③召回侧由itemCF切换为双塔+itemCF混合（召回模型recall_v2025.11.11同步上线）'],
]
style_sheet(ws, hdr, rows, [24, 16, 18, 10, 90],
 '朵芽母婴跨境平台Dooya · 附件01 推荐模型版本与变更记录',
 notes=['口径说明：①v2025.11.11于2025-11-11零点全量上线，无灰度（排序模型支持秒级回滚至v2025.10.28）；②上线窗口覆盖双11峰值日，当日流量为上线前3日（11-08~10）的约1.7倍，监控分析须注意量级差异；③召回模型变更可能影响流量位间流量再分配。'])
ws2 = wb.create_sheet('同期运营事件')
hdr2 = ['日期', '时间', '事件类型', '影响范围', '说明']
rows2 = [
 ['2025-11-12', '14:00-16:00', '推荐服务降级', 'FEED首页信息流', '容量扩容窗口内FEED推荐服务降级2小时，当日FEED曝光较"按预期系数推算值"低约13%，点击/订单同比收缩；判定指标阈值时该单元格按事件剔除口径处理（见附件04 DR-07）'],
 ['2025-11-11', '00:00', '模型上线', '全流量位', 'rank_model_v2025.11.11与recall_v2025.11.11全量上线，即监控起点'],
]
style_sheet(ws2, hdr2, rows2, [12, 14, 14, 16, 80],
 '朵芽母婴跨境平台Dooya · 附件01 同期运营事件记录',
 notes=['口径说明：①事件记录为运营侧已知信息，监控判定时须与指标数据交叉验证；②DR-07事件剔除口径见附件04。'])
wb.save(os.path.join(ATT, '附件01_模型版本与变更记录.xlsx'))

# ============ 附件02 上线前后监控指标 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '日×流量位指标'
hdr = ['日期', '流量位编码', '流量位名称', '曝光PV', '点击PV', 'CTR', '加购数', '下单数', 'CVR', 'GMV(USD)', 'RPM']
data = []
for r in SLOT_ROWS:
    data.append([r['date'], r['slot'], r['slot_name'], r['imp'], r['clk'],
                 '%.4f' % (r['clk']/r['imp']), r['cart'], r['od'], '%.4f' % (r['od']/r['clk']),
                 round(r['gmv'], 0), '%.1f' % (r['gmv']/r['imp']*1000)])
style_sheet(ws, hdr, data, [12, 10, 18, 12, 11, 10, 10, 10, 10, 13, 10],
 '朵芽母婴跨境平台Dooya · 附件02 上线前后监控指标（2025-10-25~11-14，105行）',
 notes=['口径说明：①全站四站合计USD口径；②CTR=点击PV/曝光PV、CVR=下单数/点击PV、RPM=GMV/曝光PV×1000；③本表覆盖上线前14天（10-25~11-07）+上线过渡3天（11-08~10，旧模型大促前段）+上线后4天（11-11~14）；④监控对比基线=11-08~10旧模型大促窗口，与上线后窗口同处大促期，降低季节性混杂。'])
ws2 = wb.create_sheet('日×类目指标')
hdr2 = ['日期', '一级类目', '曝光PV', '点击PV', 'CTR', '下单数', 'CVR', 'GMV(USD)', 'RPM']
data2 = []
for r in CAT_ROWS:
    data2.append([r['date'], r['cat'], r['imp'], r['clk'], '%.4f' % (r['clk']/r['imp']),
                  r['od'], '%.4f' % (r['od']/r['clk']), round(r['gmv'], 0), '%.1f' % (r['gmv']/r['imp']*1000)])
style_sheet(ws2, hdr2, data2, [12, 12, 12, 11, 10, 10, 10, 13, 10],
 '朵芽母婴跨境平台Dooya · 附件02 日×一级类目监控指标（210行）',
 notes=['口径说明：①口径同日×流量位表；②用于类目级漂移定位（哪些类目CTR/RPM显著偏离基线）；③类目=平台一级类目10个。'])
wb.save(os.path.join(ATT, '附件02_上线前后监控指标.xlsx'))

# ============ 附件03 特征分布快照 ============
wb = openpyxl.Workbook()
for idx, (fname, fs) in enumerate(FS.items(), 1):
    ws = wb.active if idx == 1 else wb.create_sheet('特征%d' % idx)
    ws.title = fname[:28]
    hdr = ['分桶', '旧模型期占比(11-08~10)', '新模型期占比(11-11~14)', '绝对变化(pp)']
    keys = list(fs['pre'].keys())
    data = [[k, '%.3f' % fs['pre'][k], '%.3f' % fs['post'][k], '%+.1f' % ((fs['post'][k]-fs['pre'][k])*100)] for k in keys]
    style_sheet(ws, hdr, data, [30, 20, 20, 14],
     '朵芽母婴跨境平台Dooya · 附件03 特征分布快照-%s' % fname,
     notes=['口径说明：①旧模型期=2025-11-08~10（大促前段，rank_model_v2025.10.28）；②新模型期=2025-11-11~14（峰值段，rank_model_v2025.11.11）；③占比=该特征分桶在曝光样本中的占比（按曝光条数加权）；④"曝光商品类目分布"与"流量位曝光占比"与附件02日×类目/日×流量位表聚合口径一致，可交叉验证；⑤用户活跃度/价格带为特征工程侧统计口径。'])
wb.save(os.path.join(ATT, '附件03_特征分布快照.xlsx'))

# ============ 附件04 漂移监控规则与处置预案 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '漂移判定规则'
hdr = ['规则编号', '监控对象', '判定条件', '级别', '处置动作']
rows = [
 ['DR-01', '特征分布PSI', 'PSI<0.05→稳定；0.05≤PSI<0.15→结构性漂移关注(L1)；PSI≥0.15→显著漂移(L2)', 'L1/L2', 'L1：纳入日报观察+归因分析；L2：触发特征干预评估'],
 ['DR-02', '商家层级曝光占比', '单层级占比绝对变化≥5pp→结构性漂移关注(L1)，不受DR-01 PSI分级限制', 'L1', '核查该层级流量分配策略与模型目标函数偏差'],
 ['DR-03', '流量位CTR', '较基线(11-08~10)下降≥8%且连续2日→L1预警', 'L1', '定位该流量位召回/排序链路'],
 ['DR-04', '流量位RPM', '较基线下降≥8%→L1关注；下降≥12%且连续2日→L2预警', 'L1/L2', 'L1：观察+归因；L2：评估该流量位流量再分配干预'],
 ['DR-05', '类目级CTR', '类目CTR较基线下降≥15%且连续3日→类目L1告警', 'L1', '核查该类目素材/价格/库存匹配与模型偏差'],
 ['DR-06', '全站GMV', '全站日GMV连续3日环比下降≥15%→L3重大预警，启动回滚评估', 'L3', '启动秒级回滚至v2025.10.28+复盘'],
 ['DR-07', '事件剔除口径', '已登记运营事件（附件01）影响的流量位×日期单元格，判定指标阈值时按事件剔除口径处理：该单元格指标不计入模型漂移判定，另行评估事件影响', '—', '事件影响单独量化，不归因模型'],
 ['DR-08', '监控窗口', '上线后监控窗口=2025-11-11~11-14（4天）；对比基线=2025-11-08~10（旧模型大促前段3天）；更早基线=10-25~11-07仅作趋势参考', '—', '窗口选择保证新旧模型同处大促期'],
]
style_sheet(ws, hdr, rows, [10, 18, 62, 8, 40],
 '朵芽母婴跨境平台Dooya · 附件04 漂移监控判定规则（DR-01~08，2025-11-11版）',
 notes=['口径说明：①PSI=Σ(新期占比-旧期占比)×ln(新期占比/旧期占比)，按特征分桶计算；②"连续N日"按自然日判定；③L3为最高级，触发即回滚评估；④本规则为监控判定唯一依据。'])
ws2 = wb.create_sheet('处置预案')
hdr2 = ['级别', '触发条件', '处置动作', '时限', '责任方']
rows2 = [
 ['L1关注', '单项指标触发L1', '纳入日报+48h归因分析，输出归因结论', '48h', '算法运营+模型工程'],
 ['L2预警', '流量位RPM连续2日降≥12%或PSI≥0.15', '评估该流量位流量再分配/特征干预方案，提交灰度验证', '24h', '算法运营负责人审批'],
 ['L3重大', '全站GMV连续3日环比降≥15%', '秒级回滚至v2025.10.28，启动复盘', '即时', '算法负责人+Oncall'],
 ['观察', '未触发L1~L3', '维持监控，72h后复评', '72h', '算法运营'],
]
style_sheet(ws2, hdr2, rows2, [10, 40, 50, 10, 24],
 '朵芽母婴跨境平台Dooya · 附件04 漂移处置预案',
 notes=['口径说明：①回滚为秒级操作，回滚后指标恢复基线即验证模型归因；②干预方案须经灰度验证后推广，不得直接全量。'])
wb.save(os.path.join(ATT, '附件04_漂移监控规则与处置预案.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = 'PSI特征分布'
hdr = ['特征', '旧模型期占比口径', 'PSI值', 'DR-01分级', '主要漂移分桶', '判定']
psi_rows = []
for fname, fs in FS.items():
    psi = W.psi(fs['pre'], fs['post'])
    grade = '稳定' if psi < 0.05 else ('结构性漂移关注(L1)' if psi < 0.15 else '显著漂移(L2)')
    top = sorted(fs['pre'], key=lambda k: -abs((fs['post'][k]-fs['pre'][k])*math.log(fs['post'][k]/fs['pre'][k])))[:3]
    topstr = '；'.join('%s %.3f→%.3f' % (k, fs['pre'][k], fs['post'][k]) for k in top)
    psi_rows.append([fname, '11-08~10 vs 11-11~14', '%.4f' % psi, grade, topstr,
                     '关注' if psi >= 0.05 else '通过'])
style_sheet(ws, hdr, psi_rows, [18, 22, 10, 20, 60, 8],
 '朵芽Dooya · 上线后特征分布PSI监控（基线=11-08~10旧模型期）',
 notes=['口径说明：①PSI=Σ(新期占比-旧期占比)×ln(新期占比/旧期占比)；②分级按附件04 DR-01：<0.05稳定/0.05~0.15关注/≥0.15显著；③商家层级另按DR-02绝对变化规则判定。'])

ws2 = wb.create_sheet('流量位指标对比')
# baseline vs post per slot
base = defaultdict(lambda: [0, 0, 0, 0.0]); post = defaultdict(lambda: [0, 0, 0, 0.0])
for r in SLOT_ROWS:
    if '2025-11-08' <= r['date'] <= '2025-11-10':
        a = base[r['slot']]; a[0] += r['imp']; a[1] += r['clk']; a[2] += r['od']; a[3] += r['gmv']
    if '2025-11-11' <= r['date'] <= '2025-11-14':
        a = post[r['slot']]; a[0] += r['imp']; a[1] += r['clk']; a[2] += r['od']; a[3] += r['gmv']
hdr2 = ['流量位', '基线CTR', '新模型CTR', 'CTR变化', '基线RPM', '新模型RPM', 'RPM变化', '基线CVR', '新模型CVR', '判定']
data2 = []
for s in W.SLOTS:
    b, q = base[s], post[s]
    ctr_b, ctr_q = b[1]/b[0], q[1]/q[0]
    rpm_b, rpm_q = b[3]/b[0]*1000, q[3]/q[0]*1000
    cvr_b, cvr_q = b[2]/b[1], q[2]/q[1]
    verdict = 'L1关注' if rpm_q/rpm_b-1 <= -0.08 else ('通过' if rpm_q >= rpm_b else '改善')
    data2.append([W.SLOTS[s], '%.4f' % ctr_b, '%.4f' % ctr_q, '%+.1f%%' % ((ctr_q/ctr_b-1)*100),
                  '%.1f' % rpm_b, '%.1f' % rpm_q, '%+.1f%%' % ((rpm_q/rpm_b-1)*100),
                  '%.4f' % cvr_b, '%.4f' % cvr_q, verdict])
style_sheet(ws2, hdr2, data2, [18, 10, 10, 10, 10, 10, 10, 10, 10, 10],
 '朵芽Dooya · 流量位指标 基线(11-08~10) vs 新模型期(11-11~14)',
 notes=['口径说明：①基线=旧模型大促前段3天日均合并值；②RPM变化≤-8%触发DR-04 L1关注；③FEED RPM-10.3%达L1关注但未达L2(-12%连续2日)。'])

ws3 = wb.create_sheet('类目指标对比')
cb = defaultdict(lambda: [0, 0, 0, 0.0]); cq = defaultdict(lambda: [0, 0, 0, 0.0])
for r in W.daily_rows():
    if '2025-11-08' <= r['date'] <= '2025-11-10':
        a = cb[r['cat']]; a[0] += r['imp']; a[1] += r['clk']; a[2] += r['od']; a[3] += r['gmv']
    if '2025-11-11' <= r['date'] <= '2025-11-14':
        a = cq[r['cat']]; a[0] += r['imp']; a[1] += r['clk']; a[2] += r['od']; a[3] += r['gmv']
hdr3 = ['类目', '基线CTR', '新模型CTR', 'CTR变化', '基线RPM', '新模型RPM', 'RPM变化', '曝光份额变化', 'DR-05判定']
data3 = []
tot_b = sum(v[0] for v in cb.values()); tot_q = sum(v[0] for v in cq.values())
for c in W.CATS:
    b, q = cb[c], cq[c]
    ctr_b, ctr_q = b[1]/b[0], q[1]/q[0]
    rpm_b, rpm_q = b[3]/b[0]*1000, q[3]/q[0]*1000
    share_d = (q[0]/tot_q - b[0]/tot_b) * 100
    verdict = '类目L1告警' if ctr_q/ctr_b-1 <= -0.15 else ('关注' if ctr_q/ctr_b-1 <= -0.08 else '通过')
    data3.append([c, '%.4f' % ctr_b, '%.4f' % ctr_q, '%+.1f%%' % ((ctr_q/ctr_b-1)*100),
                  '%.1f' % rpm_b, '%.1f' % rpm_q, '%+.1f%%' % ((rpm_q/rpm_b-1)*100),
                  '%+.1fpp' % share_d, verdict])
style_sheet(ws3, hdr3, data3, [12, 10, 10, 10, 10, 10, 10, 12, 12],
 '朵芽Dooya · 类目指标 基线 vs 新模型期',
 notes=['口径说明：①CTR变化≤-15%触发DR-05类目L1告警（需连续3日，本表为窗口均值）；②曝光份额变化=新模型期占比-基线期占比；③服饰/孕产CTR降幅>15%触发类目L1。'])

ws4 = wb.create_sheet('告警汇总与结论')
alerts = [
 ['DR-01/PSI', '曝光商品类目分布', 'PSI=0.0979', '0.05~0.15', '结构性漂移关注(L1)', '耗材类目曝光集中，长尾类目被压缩'],
 ['DR-02/绝对变化', '商家层级曝光占比', '新店18.5%→11.8%', '-6.7pp', '结构性漂移关注(L1)', '新店曝光份额降幅超5pp阈值，冷启动流量被挤压'],
 ['DR-04/RPM', 'FEED首页信息流', 'RPM 42.8→38.4', '-10.3%', 'L1关注', '未达L2(-12%连续2日)；叠加11-12已登记降级事件'],
 ['DR-05/类目CTR', '服饰', 'CTR -18.3%', '连续4日', '类目L1告警', '曝光份额-2.9pp且CTR显著走弱'],
 ['DR-05/类目CTR', '孕产', 'CTR -21.5%', '连续4日', '类目L1告警', '曝光份额-3.2pp，长尾类目受损最重'],
 ['DR-06/全站GMV', '全站', '日GMV 2.95M→4.25M', '+44%', '未触发', 'GMV大幅增长，不满足L3回滚条件'],
 ['DR-07/事件剔除', 'FEED×11-12', '服务降级2h', '—', '事件单列', '不计入模型漂移判定，单独量化事件影响'],
]
style_sheet(ws4, ['规则', '对象', '指标', '幅度', '级别', '说明'], alerts, [14, 18, 18, 12, 20, 50],
 '朵芽Dooya · 漂移告警汇总与监控结论（2025-11-14判定）',
 notes=['口径说明：①告警判定按附件04 DR-01~08；②本表为监控报告核心结论页；③"连续N日"按自然日判定。'])
wb.save(os.path.join(DEL, '推荐模型上线后漂移监控报告.xlsx'))

# ============ derived.json ============
json.dump(dict(
    psi={k: round(W.psi(v['pre'], v['post']), 4) for k, v in FS.items()},
    slot_cmp={s: dict(ctr_b=round(base[s][1]/base[s][0], 4), ctr_q=round(post[s][1]/post[s][0], 4),
                       ctr_d=round((post[s][1]/post[s][0])/(base[s][1]/base[s][0])-1, 4),
                       rpm_b=round(base[s][3]/base[s][0]*1000, 1), rpm_q=round(post[s][3]/post[s][0]*1000, 1),
                       rpm_d=round((post[s][3]/post[s][0])/(base[s][3]/base[s][0])-1, 4),
                       cvr_b=round(base[s][2]/base[s][1], 4), cvr_q=round(post[s][2]/post[s][1], 4)) for s in W.SLOTS},
    cat_cmp={c: dict(ctr_b=round(cb[c][1]/cb[c][0], 4), ctr_q=round(cq[c][1]/cq[c][0], 4),
                     ctr_d=round((cq[c][1]/cq[c][0])/(cb[c][1]/cb[c][0])-1, 4),
                     rpm_b=round(cb[c][3]/cb[c][0]*1000, 1), rpm_q=round(cq[c][3]/cq[c][0]*1000, 1),
                     share_d=round((cq[c][0]/tot_q-cb[c][0]/tot_b)*100, 2)) for c in W.CATS},
    tier=dict(pre=W.TIER_IMP_SHARE_OLD, post=W.TIER_IMP_SHARE_NEW,
              new_d=round((W.TIER_IMP_SHARE_NEW['新店']-W.TIER_IMP_SHARE_OLD['新店'])*100, 1),
              psi=round(W.psi(FS['商家层级曝光占比']['pre'], FS['商家层级曝光占比']['post']), 4)),
), open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('OK:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
