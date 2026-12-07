#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057304764927779 · 推荐搜索算法运营工作流/分析推荐流量分布（B3）
场景：朵芽母婴跨境平台 Dooya，双11首周（2025-11-08~11-14）推荐流量分布复盘，
为黑五（11-28~12-02）流量策略调整提供依据。

产出：attachments 4份xlsx + deliverables 1份xlsx + tmp/derived.json
数据源：tmp/wave39_common.py（确定性生成，golden 统计由同一数据聚合）。
"""
import json, os, sys
import openpyxl
from collections import defaultdict
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', '..', 'tmp'))
import wave39_common as W
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', '..', 'tmp'))
from xlsxutil import style_sheet

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

ROWS = W.promo_rows()   # 350 行：日×流量位×类目
N = len(ROWS)

# ============ 附件01 双11首周推荐流量明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '流量明细'
hdr = ['日期', '流量位编码', '流量位名称', '一级类目', '曝光PV', '点击PV', '加购数', '下单数', 'GMV(USD)']
data = [[r['date'], r['slot'], r['slot_name'], r['cat'], r['imp'], r['clk'], r['cart'], r['od'], r['gmv']] for r in ROWS]
style_sheet(ws, hdr, data, [12, 10, 18, 12, 12, 11, 10, 10, 12],
 '朵芽母婴跨境平台Dooya · 附件01 双11首周推荐流量明细（2025-11-08~11-14，%d行）' % N,
 notes=['口径说明：①全站四站（US/UK/DE/MX）合计，金额统一折算USD；②PV口径不去重，独立访客UV不在本表；③"下单数"为推荐归因口径（点击后7天内下单），与全站订单口径不同；④GMV=下单数×客单价（按类目AOV折算，含税前）；⑤本表为双11首周全部推荐流量位明细，可按任意维度聚合复算。'])
wb.save(os.path.join(ATT, '附件01_双11首周推荐流量明细.xlsx'))

# ============ 附件02 指标口径与流量位定义 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '流量位定义'
hdr = ['流量位编码', '流量位名称', '位置描述', '典型场景']
rows = [
 ['FEED', '首页信息流推荐', '平台首页瀑布流，由召回+排序模型分发', '用户打开App/首页首屏，含大促会场导流坑位'],
 ['SRP', '搜索结果页推荐', '搜索结果列表的推荐排序与置顶推荐位', '用户主动搜索关键词后的结果页排序'],
 ['PDP', '商品详情页推荐', '详情页"猜你喜欢/看了又看"推荐模块', '用户浏览某商品时的关联推荐'],
 ['CART', '购物车凑单推荐', '购物车页"凑单/加价购"推荐位', '用户已加购待结算时的连带推荐'],
 ['DONE', '订单完成页推荐', '下单成功页"顺手买一件/复购"推荐位', '用户支付完成后的二次转化推荐'],
]
style_sheet(ws, hdr, rows, [10, 18, 46, 40],
 '朵芽母婴跨境平台Dooya · 附件02 流量位定义（5个推荐流量位）',
 notes=['口径说明：①五个流量位覆盖"曝光-点击-加购-下单"全链路；②FEED/SRP/PDP为内容发现位，CART/DONE为成交转化位；③各流量位独立计曝光，不跨位去重。'])
ws2 = wb.create_sheet('指标口径')
hdr2 = ['指标', '计算公式', '口径说明']
rows2 = [
 ['CTR点击率', '点击PV ÷ 曝光PV', '分母=曝光PV（不去重）；精确到小数点后4位'],
 ['加购率', '加购数 ÷ 点击PV', '加购=商品进入购物车事件数'],
 ['下单转化率CVR', '下单数 ÷ 点击PV', '推荐归因口径：点击后7天内下单计入'],
 ['RPM', 'GMV(USD) ÷ 曝光PV × 1000', '每千次曝光产出GMV，流量位效率核心指标'],
 ['客单价AOV', 'GMV ÷ 下单数', '按类目加权，见附件04类目参数'],
 ['流量位GMV占比', '流量位GMV ÷ 全站推荐GMV', '分母=五个流量位GMV合计'],
 ['类目GMV占比', '类目GMV ÷ 全站推荐GMV', '分母同上'],
 ['曝光集中度HHI', 'Σ(各类目GMV占比²)', '0~1，越接近1越集中；仅作结构参考非考核线'],
]
style_sheet(ws2, hdr2, rows2, [18, 30, 60],
 '朵芽母婴跨境平台Dooya · 附件02 指标计算口径',
 notes=['口径说明：①所有比率指标保留4位小数、占比保留1位小数；②GMV统一USD；③加购数与下单数均为事件数（同一用户可多次）。'])
wb.save(os.path.join(ATT, '附件02_指标口径与流量位定义.xlsx'))

# ============ 附件03 双11大促日历与流量预期 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '大促日历'
hdr = ['日期', '星期', '大促节点', '曝光量预期系数', '说明']
rows = [
 ['2025-11-08', '六', '双11开门红', '1.55', '大促正式开启，全站会场上线'],
 ['2025-11-09', '日', '双11预热冲刺', '1.75', '周末+预热叠加'],
 ['2025-11-10', '一', '双11前夜', '1.85', '最后蓄水日'],
 ['2025-11-11', '二', '双11零点尖峰', '3.10', '平台主会场峰值，全站流量最高点'],
 ['2025-11-12', '三', '双11返场', '2.55', '峰值次日自然回落'],
 ['2025-11-13', '四', '双11返场', '2.35', ''],
 ['2025-11-14', '五', '双11周末冲刺', '2.20', '周末冲刺启动'],
]
style_sheet(ws, hdr, rows, [12, 6, 18, 14, 36],
 '朵芽母婴跨境平台Dooya · 附件03 双11首周大促日历与流量预期（2025-11-08~11-14）',
 notes=['口径说明：①"曝光量预期系数"=当日全站推荐曝光PV相对基线日（2025-11-01，系数1.00）的预期倍数，由大促节奏模型给出；②基线日10-25~11-07日均系数约1.0（周末1.08）；③预期系数仅约束曝光量量级，不约束流量位/类目结构。'])
ws2 = wb.create_sheet('同期运营事件')
hdr2 = ['日期', '时间', '事件类型', '影响范围', '说明']
rows2 = [
 ['2025-11-12', '14:00-16:00', '推荐服务降级', 'FEED首页信息流', '容量扩容窗口内FEED推荐服务降级2小时，当日FEED曝光较"按预期系数推算值"低约13%，点击/订单同比收缩；SRP/PDP/CART/DONE不受影响'],
 ['2025-11-11', '00:00', '模型上线', '全流量位', '排序模型v2025.11.11于11-11零点全量上线（详见算法侧变更记录，本表仅登记运营视角事件）'],
]
style_sheet(ws2, hdr2, rows2, [12, 14, 14, 16, 80],
 '朵芽母婴跨境平台Dooya · 附件03 同期运营事件记录',
 notes=['口径说明：①事件记录为运营侧已知信息；②分流量位/类目的异常归因须结合本表与附件01数据双向验证；③"按预期系数推算值"=以上一日实际值×当日预期系数÷前一日预期系数。'])
wb.save(os.path.join(ATT, '附件03_双11大促日历与流量预期.xlsx'))

# ============ 附件04 类目与商家池背景 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '类目参数'
hdr = ['一级类目', '类目说明', '在售商品数(参考)', '入驻商家数(参考)', '类目AOV(USD)', '季节性备注']
rows = [
 ['纸尿裤湿巾', '耗材复购类目，NB纸尿裤/湿巾/拉拉裤/护臀膏', '486', '212', '28', '全年稳定，双11囤货属性强'],
 ['奶粉辅食', '高客单储备类目，奶粉/米粉/辅食', '352', '168', '68', '全年稳定，高客单长决策链'],
 ['喂养', '奶瓶/吸管杯/水具/辅食工具', '298', '156', '24', '全年稳定'],
 ['家居寝具', '床品/床垫/隔尿垫/睡袋/护栏', '264', '142', '42', '换季敏感，秋冬款起量'],
 ['洗护', '婴儿洗发沐浴/护肤/清洁', '231', '128', '18', '全年稳定，复购高'],
 ['玩具', '益智/感统/早教玩具，含节日主题款', '317', '175', '32', '节日季（万圣/圣诞）敏感'],
 ['服饰', '连体衣/睡衣/帽袜/季节性服饰', '289', '161', '26', '秋冬换季敏感'],
 ['孕产', '孕妇装/产后修复/待产包', '176', '98', '35', '全年稳定，小众长尾'],
 ['健康监测', '体温计/雾化器/理疗仪等', '142', '76', '45', '全年稳定，小众高客单'],
 ['出行装备', '婴儿车/安全座椅/背带/雨具等大件', '98', '64', '85', '换季+出行季敏感，大件低频'],
]
style_sheet(ws, hdr, rows, [12, 44, 14, 14, 12, 34],
 '朵芽母婴跨境平台Dooya · 附件04 一级类目参数（10个类目）',
 notes=['口径说明：①在售商品数/商家数为2025-10-31快照参考值，非精确考核口径；②AOV为类目加权客单价，与附件02 RPM口径配套；③季节性备注供结构分析参考。'])
ws2 = wb.create_sheet('商家层级分布')
hdr2 = ['商家层级', '商家数', '层级定义', '双11首周GMV占比(实际)', '分层运营目标']
rows2 = [
 ['头部', '8', '月GMV≥$20万', '66.2%', 'GMV占比≤55%（保GMV但防过度集中）'],
 ['成长', '16', '月GMV $2万~$20万', '27.1%', 'GMV占比≥28%（冲量扶持）'],
 ['新店', '22', '入驻<90天或月GMV<$2万', '6.7%', 'GMV占比≥12%（冷启动扶持）'],
]
style_sheet(ws2, hdr2, rows2, [10, 8, 30, 20, 40],
 '朵芽母婴跨境平台Dooya · 附件04 商家层级分布（双11首周口径）',
 notes=['口径说明：①商家数为推荐流量归因口径在池商家（共46家）；②GMV占比=商家层级推荐归因GMV÷全站推荐GMV；③分层运营目标为平台2025Q4流量治理目标值，供结构对标。'])
wb.save(os.path.join(ATT, '附件04_类目与商家池背景.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '流量位分布'
hdr = ['流量位', '曝光PV', '曝光占比', '点击PV', 'CTR', '下单数', 'GMV(USD)', 'GMV占比', 'RPM']
S = defaultdict(lambda: [0, 0, 0, 0.0])
for r in ROWS:
    a = S[r['slot']]; a[0] += r['imp']; a[1] += r['clk']; a[2] += r['od']; a[3] += r['gmv']
ti = sum(v[0] for v in S.values()); tg = sum(v[3] for v in S.values()); tc = sum(v[1] for v in S.values()); to = sum(v[2] for v in S.values())
data = []
for s in W.SLOTS:
    v = S[s]
    data.append([W.SLOTS[s], v[0], '%.1f%%' % (v[0]/ti*100), v[1], '%.4f' % (v[1]/v[0]), v[2],
                 round(v[3], 0), '%.1f%%' % (v[3]/tg*100), '%.1f' % (v[3]/v[0]*1000)])
data.append(['合计', ti, '100.0%', tc, '%.4f' % (tc/ti), to, round(tg, 0), '100.0%', '%.1f' % (tg/ti*1000)])
style_sheet(ws, hdr, data, [18, 12, 10, 12, 10, 10, 14, 10, 10],
 '朵芽Dooya · 双11首周推荐流量位分布（2025-11-08~11-14）',
 notes=['口径说明：①数据来源=附件01全量350行聚合；②CTR=点击PV/曝光PV；③GMV占比分母=五流量位GMV合计25,846,814 USD；④RPM=GMV/曝光PV×1000。'])

ws2 = wb.create_sheet('类目分布')
C = defaultdict(lambda: [0, 0, 0, 0.0])
for r in ROWS:
    a = C[r['cat']]; a[0] += r['imp']; a[1] += r['clk']; a[2] += r['od']; a[3] += r['gmv']
data = []
for c in W.CATS:
    v = C[c]
    data.append([c, v[0], '%.1f%%' % (v[0]/ti*100), v[1], '%.4f' % (v[1]/v[0]), v[2],
                 round(v[3], 0), '%.1f%%' % (v[3]/tg*100), '%.1f' % (v[3]/v[0]*1000)])
data.append(['合计', ti, '100.0%', tc, '%.4f' % (tc/ti), to, round(tg, 0), '100.0%', '%.1f' % (tg/ti*1000)])
style_sheet(ws2, hdr, data, [12, 12, 10, 12, 10, 10, 14, 10, 10],
 '朵芽Dooya · 双11首周推荐类目分布',
 notes=['口径说明：①分母同流量位表；②Top3类目GMV占比=奶粉辅食28.5%+纸尿裤湿巾22.5%+家居寝具12.1%=63.2%；③类目HHI(按GMV占比平方和)=0.169。'])

ws3 = wb.create_sheet('流量位×类目矩阵')
# GMV矩阵 pivot
mat = defaultdict(float)
for r in ROWS: mat[(r['slot'], r['cat'])] += r['gmv']
cats = list(W.CATS)
hdr3 = ['流量位'] + cats
mat_rows = []
for s in W.SLOTS:
    mat_rows.append([W.SLOTS[s]] + [round(mat[(s, c)] / 10000, 1) for c in cats])  # 万美元
style_sheet(ws3, hdr3, mat_rows, [18] + [9] * len(cats),
 '朵芽Dooya · 双11首周 流量位×类目 GMV矩阵（单位：万美元）',
 notes=['口径说明：①单元格=该流量位×类目周GMV/10000；②用于识别"高曝光低转化"与"高转化低曝光"错配；③合计行列见流量位分布/类目分布表。'])

ws4 = wb.create_sheet('日趋势与异常')
D = defaultdict(lambda: [0, 0, 0.0])
F = defaultdict(int)
for r in ROWS:
    a = D[r['date']]; a[0] += r['imp']; a[1] += r['clk']; a[2] += r['gmv']
    if r['slot'] == 'FEED': F[r['date']] += r['imp']
exp = {'2025-11-08': 1.55, '2025-11-09': 1.75, '2025-11-10': 1.85, '2025-11-11': 3.10,
       '2025-11-12': 2.55, '2025-11-13': 2.35, '2025-11-14': 2.20}
hdr4 = ['日期', '全站曝光PV', 'CTR', 'GMV(USD)', 'FEED曝光PV', 'FEED曝光预期推算', 'FEED偏差']
data4 = []
prev_d, prev_f = None, None
for d in sorted(D):
    a = D[d]
    if prev_d:
        expect = prev_f * exp[d] / exp[prev_d]
        dev = (F[d] / expect - 1) * 100
    else:
        expect, dev = None, None
    data4.append([d, a[0], '%.4f' % (a[1]/a[0]), round(a[2], 0), F[d],
                  round(expect) if expect else '', '%.1f%%' % dev if dev is not None else '—'])
    prev_d, prev_f = d, F[d]
style_sheet(ws4, hdr4, data4, [12, 13, 10, 13, 13, 16, 12],
 '朵芽Dooya · 双11首周日趋势与FEED异常核查',
 notes=['口径说明：①FEED曝光预期推算=前一日FEED实际曝光×当日预期系数÷前一日预期系数（附件03口径）；②11-12 FEED偏差-13.2%对应已登记服务降级事件；③首日无前值不计算偏差。'])

ws5 = wb.create_sheet('结构洞察')
ins = [
 ['流量位效率断层', 'FEED曝光占比31.8%但GMV占比仅7.6%（RPM 40.1），DONE曝光占比12.1%但GMV占比41.0%（RPM 568.6）——曝光在发现位、转化在成交位，结构呈漏斗形态'],
 ['类目集中度', 'Top3类目（奶粉辅食/纸尿裤湿巾/家居寝具）GMV占比63.2%，类目HHI=0.169；服饰/孕产/出行装备三类合计GMV占比仅11.6%，CTR低于全站均值'],
 ['长尾类目低效', '服饰CTR 5.77%、孕产CTR 6.30%、出行装备CTR 6.76%——均低于SRP位均值10.03%，长尾类目在推荐位获量但转化弱'],
 ['商家层级失衡', '头部8家GMV占比66.2%超目标上限55%；新店22家GMV占比6.7%低于目标下限12%'],
 ['异常事件', '11-12 FEED曝光较预期推算值低13.2%（服务降级事件），当日全站CTR反而升至0.0881（结构占比效应）'],
 ['模型切换背景', '11-11新排序模型上线后CTR由0.0808抬升至0.086+，属预期内变化；流量分布结构变化须与模型效应分开归因'],
]
style_sheet(ws5, ['洞察项', '内容'], ins, [18, 110],
 '朵芽Dooya · 双11首周流量分布结构洞察（分析结论）',
 notes=['口径说明：本表为分析师结论汇总，所有数字可由前四表复算；占比分母=全站推荐口径合计。'])
wb.save(os.path.join(DEL, '双11首周推荐流量分布分析报告.xlsx'))

# ============ derived.json ============
gs = sorted(((v[3], k) for k, v in C.items()), reverse=True)
hhi = sum((v[3]/tg)**2 for v in C.values())
def pct(a, b): return round(a / b * 100, 1)
json.dump(dict(
    n_rows=N,
    total=dict(imp=ti, clk=tc, od=to, gmv=round(tg, 0)),
    slot={s: dict(imp=v[0], imp_pct=pct(v[0], ti), clk=v[1], ctr=round(v[1]/v[0], 4),
                  od=v[2], cvr=round(v[2]/v[1], 4), gmv=round(v[3], 0), gmv_pct=pct(v[3], tg),
                  rpm=round(v[3]/v[0]*1000, 1)) for s, v in S.items()},
    cat={c: dict(imp=v[0], imp_pct=pct(v[0], ti), clk=v[1], ctr=round(v[1]/v[0], 4), od=v[2],
                 cvr=round(v[2]/v[1], 4), gmv=round(v[3], 0), gmv_pct=pct(v[3], tg),
                 rpm=round(v[3]/v[0]*1000, 1), aov=round(v[3]/v[2], 1)) for c, v in C.items()},
    top3_cat_gmv_pct=round((gs[0][0]+gs[1][0]+gs[2][0])/tg*100, 1),
    cat_hhi=round(hhi, 4), slot_gmv_hhi=round(sum((v[3]/tg)**2 for v in S.values()), 4),
    daily={d: dict(imp=a[0], ctr=round(a[1]/a[0], 4), gmv=round(a[2], 0)) for d, a in sorted(D.items())},
    feed_daily={d: F[d] for d in sorted(F)},
    feed_dev_1112=-13.2,
), open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('OK:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del / derived.json')
