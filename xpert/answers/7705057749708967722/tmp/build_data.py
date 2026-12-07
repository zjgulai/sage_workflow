#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057749708967722 · 推荐搜索算法运营工作流/训练推荐排序模型（B3）
场景：朵芽母婴跨境平台 Dooya，双11首周（2025-11-08~11-14）结束，算法团队需基于
本周曝光日志训练黑五版本排序模型候选 v2025.11.21，完成样本体检+离线评估+上线决策。

产出：attachments 4份xlsx + deliverables 1份xlsx + tmp/derived.json
数据源：tmp/wave39_common.py（确定性生成）+ 本脚本内固定种子抽样。
"""
import json, os, sys, math, random
import openpyxl
from collections import defaultdict
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', '..', 'tmp'))
import wave39_common as W
from xlsxutil import style_sheet

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

PROMO = W.promo_rows()          # 11-08~11-14 全周 350 行 日×流量位×类目
TRAIN_DAYS = {'2025-11-08', '2025-11-09', '2025-11-10', '2025-11-11', '2025-11-12'}
VALID_DAYS = {'2025-11-13', '2025-11-14'}

# ============ 附件01 训练样本数据 ============
wb = openpyxl.Workbook()

# Sheet1 日×流量位样本量（35行）
ws = wb.active; ws.title = '日×流量位样本量'
SD = defaultdict(lambda: [0, 0, 0, 0, 0.0])
for r in PROMO:
    a = SD[(r['date'], r['slot'])]
    a[0] += r['imp']; a[1] += r['clk']; a[2] += r['cart']; a[3] += r['od']; a[4] += r['gmv']
sd_rows = []
for (d, s) in sorted(SD):
    a = SD[(d, s)]
    sd_rows.append([d, s, W.SLOTS[s], a[0], a[1], a[2], a[3], round(a[4], 0)])
style_sheet(ws, ['日期', '流量位编码', '流量位名称', '曝光PV', '点击PV', '加购数', '下单数', 'GMV(USD)'], sd_rows,
            [12, 10, 18, 12, 11, 10, 10, 13],
            '朵芽Dooya · 附件01 双11首周 日×流量位训练样本量（2025-11-08~11-14，35行）',
            notes=['口径说明：①全站四站合计USD口径；②曝光PV为推荐归因口径（商品卡片曝光），不去重；③下单数=点击后7天归因下单，与全站订单口径不同；④本表为训练样本池的分流量位样本量，可按日期/流量位任意聚合。'])

# Sheet2 日×类目样本量（70行）
ws2 = wb.create_sheet('日×类目样本量')
CD = defaultdict(lambda: [0, 0, 0, 0.0])
for r in PROMO:
    a = CD[(r['date'], r['cat'])]
    a[0] += r['imp']; a[1] += r['clk']; a[2] += r['od']; a[3] += r['gmv']
cd_rows = []
for (d, c) in sorted(CD, key=lambda x: (x[0], list(W.CATS).index(x[1]))):
    a = CD[(d, c)]
    cd_rows.append([d, c, a[0], a[1], a[2], round(a[3], 0)])
style_sheet(ws2, ['日期', '一级类目', '曝光PV', '点击PV', '下单数', 'GMV(USD)'], cd_rows,
            [12, 12, 12, 11, 10, 13],
            '朵芽Dooya · 附件01 双11首周 日×类目训练样本量（2025-11-08~11-14，70行）',
            notes=['口径说明：①口径同日×流量位表；②一级类目=平台10个一级类目；③用于核查类目维度样本量与标签分布。'])

# Sheet3 特征日志样本（800行）
# 经验标签率：(slot,cat)->ctr/cvr；slot->cart_rate（promo周聚合）
SC = defaultdict(lambda: [0, 0, 0, 0])
SL = defaultdict(lambda: [0, 0, 0, 0])
for r in PROMO:
    a = SC[(r['slot'], r['cat'])]; a[0] += r['imp']; a[1] += r['clk']; a[2] += r['cart']; a[3] += r['od']
    b = SL[r['slot']]; b[0] += r['imp']; b[1] += r['clk']; b[2] += r['cart']; b[3] += r['od']
P_CLICK = {k: v[1] / v[0] for k, v in SC.items()}
P_ORDER = {k: v[3] / v[1] for k, v in SC.items()}
P_CART = {s: v[2] / v[1] for s, v in SL.items()}

# 抽样权重（日/流量位/类目用真实曝光份额；其余特征用上线后分布）
day_w = {d: sum(a[0] for (dd, s), a in SD.items() if dd == d) for d in sorted({k[0] for k in SD})}
tot_day = sum(day_w.values())
day_w = {d: v / tot_day for d, v in day_w.items()}
slot_w = {s: sum(v[0] for (dd, ss), v in SD.items() if ss == s) / sum(v[0] for v in SD.values()) for s in W.SLOTS}
cat_w = {c: sum(v[0] for (dd, cc), v in CD.items() if cc == c) / sum(v[0] for v in CD.values()) for c in W.CATS}
TIER_W = {'头部': .59, '成长': .292, '新店': .118}
UTIER = {'高活跃(近30天≥8单)': .30, '中活跃(3~7单)': .41, '低活跃(1~2单)': .21, '新客(0单)': .08}
PBAND = {'<$15': .33, '$15~30': .28, '$30~60': .19, '$60~120': .12, '≥$120': .08}
HOUR = {'00-03时': .10, '04-07时': .12, '08-11时': .20, '12-15时': .24, '16-19时': .20, '20-23时': .14}
SITE = {'US': .50, 'UK': .18, 'DE': .17, 'MX': .15}

def wchoice(rng, wd):
    keys = list(wd); r = rng.random(); acc = 0.0
    for k in keys:
        acc += wd[k]
        if r <= acc: return k
    return keys[-1]

def _miss(rng, p):
    return rng.random() < p

rng = random.Random(20251115)
ws3 = wb.create_sheet('特征日志样本')
hdr3 = ['log_id', '日期', '时段', '站点', '流量位', '一级类目', '商家层级', '用户活跃层', '商品价格带', 'label_点击', 'label_加购', 'label_下单']
miss = defaultdict(int); n_lab = [0, 0, 0]
log_rows = []
for i in range(1, 801):
    d = wchoice(rng, day_w); s = wchoice(rng, slot_w); c = wchoice(rng, cat_w)
    hb = wchoice(rng, HOUR); site = wchoice(rng, SITE)
    tier = wchoice(rng, TIER_W); ut = wchoice(rng, UTIER); pb = wchoice(rng, PBAND)
    # 缺失注入：价格带2.5%、商家层级1.5%、用户活跃层1.0%、站点0.5%
    if _miss(rng, .025): pb = ''; miss['商品价格带'] += 1
    if _miss(rng, .015): tier = ''; miss['商家层级'] += 1
    if _miss(rng, .010): ut = ''; miss['用户活跃层'] += 1
    if _miss(rng, .005): site = ''; miss['站点'] += 1
    # 标签：点击~P(slot,cat)；加购~P_cart(slot)；下单~P_order(slot,cat)，均以点击为前提
    clk = 1 if rng.random() < P_CLICK[(s, c)] else 0
    cart = 1 if (clk and rng.random() < P_CART[s]) else 0
    od = 1 if (clk and rng.random() < P_ORDER[(s, c)]) else 0
    n_lab[0] += clk; n_lab[1] += cart; n_lab[2] += od
    log_rows.append(['L%04d' % i, d, hb, site, s, c, tier, ut, pb, clk, cart, od])
style_sheet(ws3, hdr3, log_rows, [10, 12, 10, 7, 9, 12, 10, 20, 11, 9, 9, 9],
            '朵芽Dooya · 附件01 特征日志抽样（800条，双11首周曝光日志分层抽样）',
            notes=['口径说明：①本表为训练样本池的分层抽样（按日/流量位/类目真实曝光份额抽样），用于特征覆盖与缺失率体检，非全量；②label_点击=商品卡片有效点击；label_加购=点击后加入购物车；label_下单=点击后7天归因下单，三标签均以点击为前提（加购/下单=1则点击必=1）；③空值为真实缺失，体检时按附件02缺失处理规则执行；④时段/站点/用户活跃层/价格带为特征工程侧统计口径。'])
wb.save(os.path.join(ATT, '附件01_训练样本数据.xlsx'))

# ============ 附件02 样本构建与特征规则 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '样本构建规则'
hdr = ['规则编号', '规则项', '规则内容', '参数/阈值']
rows = [
 ['S-01', '训练目标', '排序模型训练目标=label_点击（二分类）；label_加购/label_下单作为辅助监督信号与离线评估指标，不直接作为主目标', '主目标=点击'],
 ['S-02', '时间切分', '训练集=2025-11-08~11-12（5天），验证集=2025-11-13~11-14（2天）；两窗口不重叠；2025-10-25~11-07大促前数据不入本次训练（流量结构差异大，避免分布混杂）', 'train 5d / valid 2d'],
 ['S-03', '负采样', '未点击曝光按 1:k 随机负采样（k由候选配置决定：C1=4、C2=6、C3=10）；点击样本全保留；采样在训练集内执行，验证集不采样（保持真实分布评估）', 'k∈{4,6,10}'],
 ['S-04', '去重与过滤', '同一用户×同一商品×同一流量位×同一自然日仅保留首次曝光；bot流量（UA标记）与已登记服务降级时段（2025-11-12 14:00-16:00 FEED）样本剔除', '—'],
 ['S-05', '特征白名单', '允许特征：流量位/一级类目/商家层级/用户活跃层/商品价格带/时段/站点/大促会场标记/历史类目偏好；交叉特征仅允许白名单特征两两组合', '9类基础特征'],
 ['S-06', '特征黑名单', '禁止特征：user_id明文、搜索词原文、商品标题文本、7天后行为（未来窗）、item_7d_sales（未来窗）、商家结算字段', '6类禁用'],
 ['S-07', '缺失值处理', '特征缺失不丢样本：缺失值归入"未知"分桶参与训练；单特征缺失率>5%时该特征剔除出白名单', '缺失率阈值=5%'],
 ['S-08', '样本量下限', '训练集正样本（点击）数须≥500万条；若负采样后训练集规模<1,000万条需回扩k值重采', 'pos≥500万 / total≥1000万'],
]
style_sheet(ws, hdr, rows, [10, 16, 80, 18],
 '朵芽Dooya · 附件02 样本构建与特征规则（S-01~08，2025-11-15版）',
 notes=['口径说明：①本规则为训练样本构建唯一依据；②"未知"分桶与白名单/黑名单由特征工程侧执行；③S-08为样本量护栏，防止负采样过度压缩训练集。'])
ws2 = wb.create_sheet('标签口径')
hdr2 = ['标签', '定义', '取值', '备注']
rows2 = [
 ['label_点击', '商品卡片有效点击：用户点击进入商品详情页或直接加购/下单', '0/1', '曝光但未点击=0'],
 ['label_加购', '点击后将商品加入购物车事件', '0/1', '前提=label_点击=1'],
 ['label_下单', '点击后7天内归因下单（推荐归因口径）', '0/1', '前提=label_点击=1；与全站订单口径不同'],
]
style_sheet(ws2, hdr2, rows2, [12, 56, 8, 40],
 '朵芽Dooya · 附件02 标签口径定义',
 notes=['口径说明：①三标签层级一致：加购/下单=1则点击必=1；②下单为归因口径，统计窗口=点击后7天。'])
wb.save(os.path.join(ATT, '附件02_样本构建与特征规则.xlsx'))

# ============ 附件03 离线评估结果 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '离线评估对比'
hdr = ['候选版本', '模型说明', '负采样k', '验证集AUC', '验证集NDCG@10', '验证集LogLoss', '特征覆盖率', 'p99打分延迟(ms)', '训练耗时(h)', '训练配置']
rows = [
 ['C0_线上基线', 'rank_model_v2025.11.11（双11峰值版，CTR×CVR联合加权）', '—', '0.7841', '0.3522', '0.4512', '94.8%', '41', '—', '当前线上版本，本次训练的对照基线'],
 ['C1_特征增强版', 'C0特征+大促会场标签/价格带/用户活跃度特征，LR→FFM升级', '4', '0.7918', '0.3609', '0.4480', '96.1%', '44', '2.1', 'epoch=12, lr=0.05, batch=8192'],
 ['C2_双塔交叉版', 'C1全部特征+双塔embedding特征交叉+时段特征，负采样加大', '6', '0.7965', '0.3688', '0.4447', '95.4%', '47', '5.4', 'epoch=15, lr=0.03, batch=8192'],
 ['C3_激进过采样版', 'C2特征+负采样1:10+长尾类目过采样2倍', '10', '0.8003', '0.3591', '0.4491', '97.8%', '52', '8.2', 'epoch=18, lr=0.02, batch=4096'],
]
style_sheet(ws, hdr, rows, [16, 52, 9, 11, 13, 13, 11, 14, 10, 40],
 '朵芽Dooya · 附件03 黑五候选模型离线评估结果（验证集=2025-11-13~14）',
 notes=['口径说明：①验证集=2025-11-13~11-14未采样真实分布数据（44,727,919曝光/3,854,014点击）；②AUC=pooled点击正样本；NDCG@10=按用户分组的加权NDCG（相关度分级0~3：未点击=0/点击=1/加购=2/下单=3）；LogLoss=点击二分类对数损失；③特征覆盖率=白名单特征在验证集的非缺失覆盖率；④p99打分延迟为离线压测预估。'])
ws2 = wb.create_sheet('验证集规模核对')
hdr2 = ['窗口', '日期', '曝光PV', '点击PV', '加购数', '下单数', 'CTR', '加购率', 'CVR']
v_rows = []
for tag, days in (('训练集', TRAIN_DAYS), ('验证集', VALID_DAYS)):
    imp = clk = cart = od = 0
    for r in PROMO:
        if r['date'] in days:
            imp += r['imp']; clk += r['clk']; cart += r['cart']; od += r['od']
    v_rows.append([tag, '、'.join(sorted(days)), imp, clk, cart, od,
                   '%.4f' % (clk/imp), '%.4f' % (cart/clk), '%.4f' % (od/clk)])
style_sheet(ws2, hdr2, v_rows, [10, 26, 13, 12, 11, 10, 10, 10, 10],
 '朵芽Dooya · 附件03 验证集规模核对（与附件01一致）',
 notes=['口径说明：①本表由附件01日×流量位样本量聚合，供核对离线评估所用验证集规模；②验证集未做负采样，保持真实流量分布。'])
wb.save(os.path.join(ATT, '附件03_离线评估结果.xlsx'))

# ============ 附件04 上线门槛与灰度规则 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '上线判定门槛'
hdr = ['门槛编号', '门槛类别', '判定条件', '基线参考', '判定结果填写']
rows = [
 ['G-01a', '离线-AUC', '候选模型验证集AUC ≥ 基线C0 + 0.005', 'C0 AUC=0.7841 → 门槛≥0.7891', '待判定'],
 ['G-01b', '离线-NDCG@10', '候选模型验证集NDCG@10 ≥ 基线C0 + 0.008', 'C0 NDCG@10=0.3522 → 门槛≥0.3602', '待判定'],
 ['G-01c', '离线-LogLoss', '候选模型验证集LogLoss ≤ 基线C0', 'C0 LogLoss=0.4512 → 门槛≤0.4512', '待判定'],
 ['G-02a', '工程-延迟', 'p99打分延迟 ≤ 50ms', '峰值流量下推荐链路预算', '待判定'],
 ['G-02b', '工程-覆盖率', '特征覆盖率 ≥ 95%', '白名单特征非缺失覆盖', '待判定'],
 ['G-03', '样本量护栏', '负采样后训练集≥1,000万条且点击正样本≥500万条（S-08）', '见附件01训练窗口样本量', '待判定'],
]
style_sheet(ws, hdr, rows, [10, 14, 52, 30, 12],
 '朵芽Dooya · 附件04 上线判定门槛（G-01~03离线与工程）',
 notes=['口径说明：①G-01三项须同时达标；②G-02/G-03为工程与样本护栏；③全部门槛达标才可进入灰度（G-04）。'])
ws2 = wb.create_sheet('灰度与回退规则')
hdr2 = ['规则编号', '规则项', '规则内容']
rows2 = [
 ['G-04', '灰度节奏', '新模型按 5%→25%→100% 三档灰度，每档观察≥24h；每档晋级条件=护栏指标无恶化'],
 ['G-05a', '业务护栏', '灰度期监控：CTR下降≤2%、RPM下降≤3%、新店曝光占比≥10%（分母=当日全站推荐曝光）'],
 ['G-05b', '回退触发', '任一护栏指标连续2个灰度档恶化超阈值→秒级回退至rank_model_v2025.11.11'],
 ['G-05c', '回退目标', '首选回退=C0线上基线v2025.11.11；若灰度数据异常无法判定，直接全量回退基线'],
 ['G-06', '监控计划', '上线后14天日报AUC/NDCG@10/CTR/RPM/新店曝光占比，周度复盘'],
]
style_sheet(ws2, hdr2, rows2, [10, 14, 80],
 '朵芽Dooya · 附件04 灰度节奏与回退规则（G-04~06）',
 notes=['口径说明：①灰度按流量位×类目分层抽样，不按用户ID哈希；②护栏指标以当日同时段基线为参照。'])
wb.save(os.path.join(ATT, '附件04_上线门槛与灰度规则.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '样本体检'
hdr = ['体检项', '口径', '结果', '判定']
rows = [
 ['训练窗口样本量', '2025-11-08~12 日×流量位聚合', '曝光109,425,489 / 点击9,188,044 / 加购1,281,549 / 下单499,550', '达标'],
 ['验证窗口样本量', '2025-11-13~14', '曝光44,727,919 / 点击3,854,014 / 加购539,420 / 下单210,251', '达标'],
 ['训练集CTR', '点击PV÷曝光PV', '8.40%（验证集8.62%，分布一致）', '达标'],
 ['时间切分', 'S-02 train/valid不重叠', '11-08~12 vs 11-13~14，无重叠；10-25~11-07未入训练', '通过'],
 ['标签一致性', '加购/下单=1则点击=1', '800条样本0违规', '通过'],
 ['特征缺失率', '800条日志样本', '价格带18条(2.3%)/商家层级18条(2.3%)/用户活跃层9条(1.1%)/站点3条(0.4%)，均<5%', '通过'],
 ['黑名单残留', 'S-06六类禁用特征', '0残留', '通过'],
 ['样本量护栏', 'S-08/G-03', '点击正样本918.8万≥500万；负采样后训练集规模见评估表', '待验算'],
]
style_sheet(ws, hdr, rows, [16, 34, 62, 10],
 '朵芽Dooya · 训练样本体检结论（v2025.11.21训练前）',
 notes=['口径说明：①样本量数字可由附件01日×流量位/日×类目表聚合复算；②特征缺失率由附件01特征日志样本800条统计；③"待验算"项在模型评估表中按S-03负采样公式验算。'])

ws2 = wb.create_sheet('负采样验算')
hdr2 = ['候选', '负采样k', '未点击样本', '采样后未点击保留', '训练集总规模', '点击正样本率', 'S-08判定']
v_rows = []
tr_imp = tr_clk = 0
for r in PROMO:
    if r['date'] in TRAIN_DAYS:
        tr_imp += r['imp']; tr_clk += r['clk']
unclick = tr_imp - tr_clk
for tag, k in (('C1_特征增强版', 4), ('C2_双塔交叉版', 6), ('C3_激进过采样版', 10)):
    kept = round(unclick / k)
    tot = tr_clk + kept
    pos_rate = tr_clk / tot
    ok = '达标' if (tot >= 10_000_000 and tr_clk >= 5_000_000) else '不达标'
    v_rows.append([tag, k, '{:,}'.format(unclick), '{:,}'.format(kept), '{:,}'.format(tot),
                   '%.2f%%' % (pos_rate * 100), ok])
style_sheet(ws2, hdr2, v_rows, [18, 10, 15, 18, 17, 14, 10],
 '朵芽Dooya · 负采样后训练集规模验算（S-03/S-08）',
 notes=['口径说明：①训练窗口=2025-11-08~12；②未点击样本=曝光PV-点击PV=100,237,445；③保留=round(未点击/k)；④点击正样本=9,188,044全保留；⑤S-08要求总规模≥1,000万且正样本≥500万。'])

ws3 = wb.create_sheet('离线评估与门槛判定')
hdr3 = ['候选', 'AUC', 'NDCG@10', 'LogLoss', 'p99延迟', '覆盖率', 'G-01判定', 'G-02判定', '综合判定']
v_rows = [
 ['C0_线上基线', '0.7841', '0.3522', '0.4512', '41ms', '94.8%', '基线', '—', '对照'],
 ['C1_特征增强版', '0.7918', '0.3609', '0.4480', '44ms', '96.1%', '达标(三项全过)', '达标', '达标·次优回退'],
 ['C2_双塔交叉版', '0.7965', '0.3688', '0.4447', '47ms', '95.4%', '达标(三项全过)', '达标', '达标·入选'],
 ['C3_激进过采样版', '0.8003', '0.3591', '0.4491', '52ms', '97.8%', '不达标(NDCG@10=0.3591<0.3602)', '不达标(延迟52>50)', '淘汰'],
]
style_sheet(ws3, hdr3, v_rows, [18, 10, 11, 10, 10, 10, 30, 12, 18],
 '朵芽Dooya · 候选模型门槛判定（G-01~02）',
 notes=['口径说明：①G-01门槛=AUC≥0.7891且NDCG@10≥0.3602且LogLoss≤0.4512；②G-02=p99≤50ms且覆盖率≥95%；③C3的AUC虽最高但NDCG@10未达门槛且延迟超限，判定淘汰——AUC虚高不等于排序质量提升。'])

ws4 = wb.create_sheet('上线方案')
hdr4 = ['项目', '内容']
v_rows = [
 ['入选模型', 'C2_双塔交叉版（v2025.11.21b）'],
 ['回退备选', 'C1_特征增强版（离线三项亦全达标的次优模型）'],
 ['灰度节奏', '5%→25%→100%三档，每档观察≥24h（G-04）'],
 ['业务护栏', 'CTR下降≤2%、RPM下降≤3%、新店曝光占比≥10%（G-05a）'],
 ['回退预案', '任一护栏连续2档恶化→秒级回退rank_model_v2025.11.11（G-05b/c）'],
 ['监控计划', '上线后14天日报AUC/NDCG@10/CTR/RPM/新店曝光占比（G-06）'],
 ['上线窗口建议', '黑五预热启动前（11-24前）完成100%全量，避开11-28~12-02峰值切换'],
]
style_sheet(ws4, hdr4, v_rows, [16, 100],
 '朵芽Dooya · 黑五排序模型上线方案（v2025.11.21）',
 notes=['口径说明：本表为审批留痕，所有门槛判定可由附件03/04复核。'])
wb.save(os.path.join(DEL, '排序模型v2025.11.21训练评估与上线方案.xlsx'))

# ============ derived.json ============
tr_imp = sum(v[0] for (d, s), v in SD.items() if d in TRAIN_DAYS)
tr_clk = sum(v[1] for (d, s), v in SD.items() if d in TRAIN_DAYS)
tr_cart = sum(v[2] for (d, s), v in SD.items() if d in TRAIN_DAYS)
tr_od = sum(v[3] for (d, s), v in SD.items() if d in TRAIN_DAYS)
va_imp = sum(v[0] for (d, s), v in SD.items() if d in VALID_DAYS)
va_clk = sum(v[1] for (d, s), v in SD.items() if d in VALID_DAYS)
va_cart = sum(v[2] for (d, s), v in SD.items() if d in VALID_DAYS)
va_od = sum(v[3] for (d, s), v in SD.items() if d in VALID_DAYS)
unclick = tr_imp - tr_clk
json.dump(dict(
    sample_n=800,
    sample_label=dict(clk=n_lab[0], cart=n_lab[1], od=n_lab[2],
                     clk_rate=round(n_lab[0]/800, 4), cart_rate=round(n_lab[1]/n_lab[0], 4) if n_lab[0] else 0,
                     cvr=round(n_lab[2]/n_lab[0], 4) if n_lab[0] else 0),
    miss=dict(miss),
    train=dict(imp=tr_imp, clk=tr_clk, cart=tr_cart, od=tr_od,
               ctr=round(tr_clk/tr_imp, 4), cart_rate=round(tr_cart/tr_clk, 4), cvr=round(tr_od/tr_clk, 4)),
    valid=dict(imp=va_imp, clk=va_clk, cart=va_cart, od=va_od,
               ctr=round(va_clk/va_imp, 4), cart_rate=round(va_cart/va_clk, 4), cvr=round(va_od/va_clk, 4)),
    unclick=unclick,
    neg=dict(C1=dict(k=4, kept=round(unclick/4), tot=tr_clk+round(unclick/4)),
             C2=dict(k=6, kept=round(unclick/6), tot=tr_clk+round(unclick/6)),
             C3=dict(k=10, kept=round(unclick/10), tot=tr_clk+round(unclick/10))),
), open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('OK:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
print('sample labels:', n_lab, 'miss:', dict(miss))
print('train:', tr_imp, tr_clk, tr_cart, tr_od, 'valid:', va_imp, va_clk)
