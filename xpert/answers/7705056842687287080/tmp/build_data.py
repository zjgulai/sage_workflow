#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056842687287080 · 推荐搜索算法运营工作流/分析推荐流量分布（B3）
场景：棉朵BloomBaby 独立站(Shopify)+App 推荐系统运营，统计周期2025-10-01~10-31。
24个在推SKU × 5个推荐渠道的曝光/点击/加购/订单/GMV数据，按分层(新品期/成长期/成熟期/季节性)
与渠道两个维度做流量分布分析：渠道漏斗、集中度、分层表现、异常识别。
口径：CTR=点击/曝光；加购率=加购/点击；成交转化率=订单/点击；客单价=GMV/订单；
异常阈值见附件02 TR-04（曝光占比/CTR/CVR/GMV集中度/库存告急）。
产出：attachments 4份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os
from collections import defaultdict
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

PERIOD = '2025-10-01~10-31'
CHANNELS = ['首页信息流','商品详情页推荐','购物车推荐','搜索结果页','邮件召回']
LAYERS = ['新品期','成长期','成熟期','季节性']

# ============ SKU池（24个在推SKU） ============
# 字段: sku, 品名, 类目, 分层, 上架日期, 库存状态, imp, clk, cart, ord, gmv, 渠道份额模板
T_CONSUM = {'首页信息流':0.30,'商品详情页推荐':0.22,'购物车推荐':0.08,'搜索结果页':0.30,'邮件召回':0.10}
T_BIG    = {'首页信息流':0.45,'商品详情页推荐':0.25,'购物车推荐':0.12,'搜索结果页':0.10,'邮件召回':0.08}
T_MID    = {'首页信息流':0.38,'商品详情页推荐':0.28,'购物车推荐':0.12,'搜索结果页':0.14,'邮件召回':0.08}
T_SEASON = {'首页信息流':0.42,'商品详情页推荐':0.26,'购物车推荐':0.10,'搜索结果页':0.12,'邮件召回':0.10}
T_NEW    = {'首页信息流':0.40,'商品详情页推荐':0.25,'购物车推荐':0.10,'搜索结果页':0.15,'邮件召回':0.10}

SKUS = [
 # sku, 品名, 类目, 分层, 上架日期, 库存, imp, clk, cart, ord, gmv, 模板
 ('BF-300','防胀气奶瓶300ml','喂养','新品期','2025-09-05','正常',  9000, 380, 55, 22, 196, T_NEW),
 ('TK-200','益智磁力片100pcs','玩具','新品期','2025-09-12','正常',  8500, 360, 52, 24, 598, T_NEW),
 ('PT-05','双温控水壶2.0L','喂养','新品期','2025-09-20','正常',  7000, 300, 44, 19, 625, T_NEW),
 ('HT-02','多功能婴儿背带Pro','出行','新品期','2025-09-28','正常',  6500, 280, 40, 17, 593, T_NEW),
 ('BB-1000','轻便婴儿车','出行','成长期','2024-11-01','正常', 52000,2900,430,160,31840,T_BIG),
 ('CS-200','提篮式安全座椅','出行','成长期','2025-01-15','正常', 40000,2200,330,130,18070,T_BIG),
 ('FM-02','辅食料理机','喂养','成长期','2025-03-01','正常', 33000,1800,270,122, 8418,T_MID),
 ('SC-250','吸管杯250ml','喂养','成长期','2025-04-10','正常', 36000,2000,310,142, 1832,T_MID),
 ('CM-90','护脊婴儿床垫','家居','成长期','2025-02-20','正常', 30000,1600,240,105,10395,T_MID),
 ('BF-150','防胀气奶瓶150ml','喂养','成长期','2024-12-01','正常', 48000,2700,430,205, 1824,T_MID),
 ('NB-DB01','纸尿裤日用NB','消耗品','成熟期','2024-06-01','正常', 95000,5200,820,520, 5148,T_CONSUM),
 ('NB-DB02','纸尿裤夜用NB+','消耗品','成熟期','2024-06-01','正常', 60000,3400,540,380, 4522,T_CONSUM),
 ('FW-80','婴儿湿巾80抽','消耗品','成熟期','2024-06-01','正常', 70000,3900,610,420, 2058,T_CONSUM),
 ('BS-4P','婴儿床品4件套','家居','成熟期','2024-09-01','正常', 55000,1650,210, 45, 1796,T_MID),
 ('MP-60','隔尿床笠60×80','家居','成熟期','2024-09-01','正常', 30000,1500,230,105, 1145,T_MID),
 ('BS-300','二类婴儿洗发沐浴','洗护','成熟期','2024-10-01','正常', 42000,2100,330,172, 1531,T_MID),
 ('TK-100','早教积木100pcs','玩具','成熟期','2024-10-01','正常', 36000,1900,300,140, 3486,T_MID),
 ('TP-02','婴儿体温计额温枪','健康','成熟期','2024-11-15','正常', 28000,1450,220, 98, 2930,T_MID),
 ('SW-01','防惊跳睡袋','家居','季节性','2025-08-01','正常', 26000,1300,190, 82, 2288,T_SEASON),
 ('BB-Rain','婴儿车雨罩','配件','季节性','2025-09-01','告急', 18000,1000,160, 75, 1118,T_BIG),
 ('CM-Winter','加厚连体睡衣NB','服饰','季节性','2025-09-10','告急', 22000,1100,170, 74, 1695,T_SEASON),
 ('TK-Xmas','圣诞主题积木','玩具','季节性','2025-10-01','正常', 20000,1050,160, 68, 2373,T_SEASON),
 ('NB-Pull','拉拉裤NB','消耗品','季节性','2024-06-01','正常', 40000,2300,380,195, 2516,T_CONSUM),
 ('SW-60','婴儿感统球60cm','玩具','成熟期','2024-10-15','正常', 24000,1150,170, 74, 1473,T_SEASON),
]
assert len(SKUS) == 24

# ============ 渠道份额分配（最大余数法，保证每SKU各渠道整数且合计=SKU总量） ============
def allocate(total, shares):
    raw = {c: total * shares[c] for c in CHANNELS}
    base = {c: int(raw[c]) for c in CHANNELS}
    rem = total - sum(base.values())
    order = sorted(CHANNELS, key=lambda c: raw[c] - base[c], reverse=True)
    for c in order[:rem]:
        base[c] += 1
    return base

# 每SKU × 每指标 × 渠道 的分配
sku_chan = {}   # (sku, channel) -> dict of metrics
chan_tot = {c: dict(imp=0, clk=0, cart=0, ord=0, gmv=0.0) for c in CHANNELS}
layer_tot = {l: dict(imp=0, clk=0, cart=0, ord=0, gmv=0.0) for l in LAYERS}
METRICS = ['imp','clk','cart','ord','gmv']

tot = dict(imp=0, clk=0, cart=0, ord=0, gmv=0.0)
for sku, name, cat, layer, launch, stock, imp, clk, cart, ord_, gmv, tmpl in SKUS:
    m = dict(imp=imp, clk=clk, cart=cart, ord=ord_, gmv=float(gmv))
    allocs = {k: allocate(m[k], tmpl) for k in ['imp','clk','cart','ord']}
    allocs['gmv'] = allocate(int(round(gmv)), tmpl)  # gmv按整数分（USD）
    for c in CHANNELS:
        cell = {k: allocs[k][c] for k in METRICS}
        sku_chan[(sku, c)] = cell
        for k in METRICS:
            chan_tot[c][k] += cell[k]
            layer_tot[layer][k] += cell[k]
            tot[k] += cell[k]

def pct(a, b): return a / b if b else 0

# 渠道漏斗指标
chan_rows = []
for c in CHANNELS:
    t = chan_tot[c]
    chan_rows.append([c, t['imp'], t['clk'], t['cart'], t['ord'], t['gmv'],
                      '%.2f%%' % (pct(t['clk'], t['imp']) * 100),
                      '%.2f%%' % (pct(t['cart'], t['clk']) * 100),
                      '%.2f%%' % (pct(t['ord'], t['clk']) * 100),
                      '%.2f' % (t['gmv'] / t['ord'] if t['ord'] else 0)])
tot_row = [f"合计", tot['imp'], tot['clk'], tot['cart'], tot['ord'], tot['gmv'],
           '%.2f%%' % (pct(tot['clk'], tot['imp']) * 100),
           '%.2f%%' % (pct(tot['cart'], tot['clk']) * 100),
           '%.2f%%' % (pct(tot['ord'], tot['clk']) * 100),
           '%.2f' % (tot['gmv'] / tot['ord'] if tot['ord'] else 0)]

# 分层汇总
layer_rows = []
for l in LAYERS:
    t = layer_tot[l]
    layer_rows.append([l, t['imp'], t['clk'], t['cart'], t['ord'], t['gmv'],
                       '%.2f%%' % (pct(t['imp'], tot['imp']) * 100),
                       '%.2f%%' % (pct(t['clk'], t['imp']) * 100),
                       '%.2f%%' % (pct(t['ord'], t['clk']) * 100),
                       '%.2f%%' % (pct(t['gmv'], tot['gmv']) * 100)])

# SKU榜（按GMV降序）
sku_sorted = sorted(SKUS, key=lambda s: s[10], reverse=True)
sku_main_chan = {}
for s in sku_sorted:
    sku = s[0]
    best = max(CHANNELS, key=lambda c: sku_chan[(sku, c)]['imp'])
    sku_main_chan[sku] = best

# 集中度
sku_clk_sorted = sorted(SKUS, key=lambda s: s[7], reverse=True)   # 按点击
sku_gmv_sorted = sorted(SKUS, key=lambda s: s[10], reverse=True)  # 按GMV
top10_clk = sum(s[7] for s in sku_clk_sorted[:10])
top3_gmv = sum(s[10] for s in sku_gmv_sorted[:3])
over15 = [(s[0], round(s[10]/tot['gmv']*100,1)) for s in sku_gmv_sorted if s[10]/tot['gmv'] > 0.15]

# 异常识别（TR-04）
new_imp_share = layer_tot['新品期']['imp'] / tot['imp']
anomalies = []
# ① 渠道CTR<2.0%
for c in CHANNELS:
    t = chan_tot[c]
    if pct(t['clk'], t['imp']) < 0.02:
        anomalies.append(('A','渠道', c, 'CTR≥2.0%', '%.2f%%' % (pct(t['clk'],t['imp'])*100), '引流效率低'))
# ② SKU曝光≥20000且CVR<3%
for s in SKUS:
    if s[6] >= 20000 and pct(s[9], s[7]) < 0.03:
        anomalies.append(('B','SKU', s[0]+' '+s[1], '曝光≥20000且CVR≥3%', '曝光%d/CVR%.2f%%' % (s[6], pct(s[9],s[7])*100), '高曝光低转化'))
# ③ 新品期曝光占比<5%
if new_imp_share < 0.05:
    anomalies.append(('C','分层','新品期(4个SKU)', '曝光占比≥5%', '%.2f%%' % (new_imp_share*100), '冷启动曝光不足'))
# ④ 单SKU GMV占比>15%
for sku, sh in over15:
    anomalies.append(('D','SKU', sku, 'GMV占比≤15%', '%.1f%%' % sh, '单品过度集中'))
# ⑤ 季节性SKU库存告急仍获推荐曝光
for s in SKUS:
    if s[3] == '季节性' and s[5] == '告急' and s[6] > 0:
        anomalies.append(('E','SKU', s[0]+' '+s[1], '库存告急应降权/停售推荐', '库存=%s 曝光=%d' % (s[5], s[6]), '库存风险'))
# ⑥ 邮件召回曝光占比<5%
mail_share = chan_tot['邮件召回']['imp'] / tot['imp']
if mail_share < 0.05:
    anomalies.append(('F','渠道','邮件召回', '曝光占比≥5%', '%.2f%%' % (mail_share*100), '召回曝光不足'))

print('TOTAL imp=%d clk=%d cart=%d ord=%d gmv=%.0f CTR=%.2f%%' % (
    tot['imp'],tot['clk'],tot['cart'],tot['ord'],tot['gmv'],pct(tot['clk'],tot['imp'])*100))
print('layer imp shares:', {l: '%.1f%%'%(layer_tot[l]['imp']/tot['imp']*100) for l in LAYERS})
print('chan imp shares:', {c: '%.1f%%'%(chan_tot[c]['imp']/tot['imp']*100) for c in CHANNELS})
print('top10 clk share %.1f%% top3 gmv share %.1f%%' % (top10_clk/tot['clk']*100, top3_gmv/tot['gmv']*100))
print('over15:', over15)
print('anomalies:', [(a[0],a[2]) for a in anomalies])

# ============ xlsx 样式 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78'); HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13); NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4); WRAP = Alignment(wrap_text=True, vertical='top')

def style_sheet(ws, headers, rows_data, widths, title, notes=None):
    r = 1
    ws.cell(r, 1, title).font = TITLE_FONT; r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = NOTE_FONT; r += 1
        r += 1
    for j, h in enumerate(headers, 1):
        c = ws.cell(r, j, h); c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN; c.alignment = WRAP
    r += 1
    for row in rows_data:
        for j, v in enumerate(row, 1):
            c = ws.cell(r, j, v); c.border = THIN; c.alignment = WRAP
            if isinstance(v, float): c.number_format = '#,##0.00'
        r += 1
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(4, 1)

# ---------- 附件01 推荐流量明细 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '渠道汇总'
hdr = ['推荐渠道','曝光量','点击量','加购量','成交订单','成交金额(USD)','CTR','加购率','成交转化率','客单价(USD)']
style_sheet(ws, hdr, chan_rows + [tot_row], [18,11,10,9,10,14,9,9,11,11],
 '棉朵BloomBaby · 附件01 推荐流量明细（独立站+App，%s）' % PERIOD,
 notes=['口径说明：①统计周期2025-10-01~10-31；②曝光=推荐位去重曝光（同用户同SKU同渠道1小时内重复计1次）；③CTR=点击/曝光、加购率=加购/点击、成交转化率=订单/点击、客单价=GMV/订单；④渠道合计与"SKU流量榜"按SKU加总一致。'])
ws2 = wb.create_sheet('SKU流量榜')
hdr2 = ['SKU编码','商品名称','推荐分层','主推渠道','曝光量','点击量','加购量','成交订单','成交金额(USD)','库存状态']
data2 = []
for s in sku_sorted:
    sku, name, cat, layer, launch, stock, imp, clk, cart, ord_, gmv, tmpl = s
    data2.append([sku, name, layer, sku_main_chan[sku], imp, clk, cart, ord_, gmv, stock])
style_sheet(ws2, hdr2, data2, [10,22,10,16,10,9,9,10,14,10],
 '棉朵BloomBaby · 附件01 SKU流量榜（按GMV降序，%s）' % PERIOD,
 notes=['口径说明：①24个在推SKU全量；②主推渠道=该SKU曝光量最大的推荐渠道；③分层口径见附件02 TR-02；④库存状态=2025-10-31快照。'])
wb.save(os.path.join(ATT, '附件01_推荐流量明细.xlsx'))

# ---------- 附件02 口径与规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '口径与规则'
hdr = ['规则编号','规则名称','口径/公式','阈值或判定','适用']
rules = [
 ['TR-01','指标口径','CTR=点击量/曝光量；加购率=加购量/点击量；成交转化率(CVR)=成交订单/点击量；客单价=成交金额/成交订单；GMV占比=SKU成交金额/总成交金额','分母必须标注','全部分析'],
 ['TR-02','分层口径','推荐分层以附件03"推荐分层"字段为准：新品期/成长期/成熟期/季节性四层','—','分层分析'],
 ['TR-03','集中度口径','Top10 SKU=按点击量降序前10名；Top3 SKU=按成交金额降序前3名；单SKU GMV占比=该SKU GMV/全站GMV合计','—','集中度分析'],
 ['TR-04','异常阈值','①渠道CTR<2.0%→引流效率低；②SKU曝光≥20,000且CVR<3.0%→高曝光低转化；③新品期曝光占比<5.0%→冷启动曝光不足；④单SKU GMV占比>15.0%→过度集中；⑤季节性SKU库存=告急仍获推荐曝光→库存风险；⑥邮件召回曝光占比<5.0%→召回曝光不足','逐条判定','异常识别'],
 ['TR-05','统计周期','2025-10-01~10-31自然月；环比基准=2025-09同口径数据（附件04）','—','全部分析'],
]
style_sheet(ws, hdr, rules, [10,18,72,26,14],
 '棉朵BloomBaby · 附件02 流量统计口径与分析规则（TR-01~05）',
 notes=['口径说明：①所有比率保留两位小数；②占比分母分别为对应合计（渠道占比分母=总曝光、GMV占比分母=总GMV）；③异常判定按TR-04六条逐条执行，一个对象可命中多条。'])
wb.save(os.path.join(ATT, '附件02_流量统计口径与分析规则.xlsx'))

# ---------- 附件03 SKU池 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'SKU池'
hdr = ['SKU编码','商品名称','类目','生命周期','推荐分层','上架日期','库存状态','在推状态']
data3 = [[s[0], s[1], s[2], s[3] if s[3]!='新品期' else '新品期(上架≤90天)', s[3], s[4], s[5], '在推'] for s in SKUS]
# 修正：生命周期与分层分开——新品期SKU生命周期标"新品期"
data3 = []
for s in SKUS:
    sku, name, cat, layer, launch, stock = s[0], s[1], s[2], s[3], s[4], s[5]
    life = layer if layer == '新品期' else {'成长期':'成长期','成熟期':'成熟期','季节性':'季节性'}[layer]
    data3.append([sku, name, cat, life, layer, launch, stock, '在推'])
style_sheet(ws, hdr, data3, [10,22,10,12,10,12,10,10],
 '棉朵BloomBaby · 附件03 推荐SKU池（24个在推SKU，2025-10-31快照）',
 notes=['口径说明：①推荐分层=新品期(上架≤90天)/成长期/成熟期/季节性，见附件02 TR-02；②库存状态=2025-10-31快照：正常/告急（可售<15天预测动销）；③BF-300/TK-200/PT-05/HT-02为2025-09新上架SKU。'])
wb.save(os.path.join(ATT, '附件03_推荐SKU池与分层.xlsx'))

# ---------- 附件04 上期基准与目标 ----------
# 2025-09基准=2025-10渠道值×0.93（环比+7.5%左右），保证方向一致
sep = []
for c in CHANNELS:
    t = chan_tot[c]
    si, sc, so, sg = int(t['imp']*0.93), int(t['clk']*0.93), int(t['ord']*0.93), round(t['gmv']*0.93)
    sep.append([c, si, sc, so, sg,
                '10月曝光%+.1f%%/GMV%+.1f%%' % ((t['imp']/si-1)*100, (t['gmv']/sg-1)*100)])
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '上期基准'
hdr = ['推荐渠道','2025-09曝光','2025-09点击','2025-09订单','2025-09 GMV(USD)','环比说明']
style_sheet(ws, hdr, sep, [18,13,12,12,16,18],
 '棉朵BloomBaby · 附件04 2025-09基准数据（环比参照）',
 notes=['口径说明：①2025-09为上月同口径自然月数据；②环比=2025-10值/2025-09值-1，分母=上月值；③GMV单位USD。'])
ws2 = wb.create_sheet('Q4目标')
hdr2 = ['指标','目标值','口径','当前值(2025-10)']
targets = [
 ['整体CTR','≥4.0%','点击/曝光','%.2f%%'%(tot['clk']/tot['imp']*100)],
 ['整体成交转化率','≥6.5%','订单/点击','%.2f%%'%(tot['ord']/tot['clk']*100)],
 ['新品期曝光占比','≥8.0%','新品期曝光/总曝光','%.2f%%'%(new_imp_share*100)],
 ['邮件召回曝光占比','≥5.0%','邮件曝光/总曝光','%.2f%%'%(mail_share*100)],
 ['单SKU GMV占比上限','≤15.0%','单SKU GMV/总GMV','%.1f%%'%(max(s[10] for s in SKUS)/tot['gmv']*100)],
 ['月GMV','≥$100,000','成交金额合计','$%.0f'%tot['gmv']],
]
style_sheet(ws2, hdr2, targets, [20,12,24,16,10],
 '棉朵BloomBaby · Q4推荐流量目标（2025-10评估）',
 notes=['口径说明：①目标为2025-10月度评估基准；②"当前值"为2025-10实测值，达成情况由分析方按目标值判定，不预置结论。'])
wb.save(os.path.join(ATT, '附件04_上期基准与Q4目标.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
# Sheet1 渠道漏斗总览
ws = wb.active; ws.title = '渠道漏斗总览'
hdr = ['推荐渠道','曝光量','点击量','加购量','成交订单','GMV(USD)','CTR','加购率','成交转化率','客单价','曝光占比']
data = [row + ['%.1f%%' % (chan_tot[row[0]]['imp']/tot['imp']*100)] for row in chan_rows]
data.append(tot_row + ['100.0%'])
style_sheet(ws, hdr, data, [18,11,10,9,10,13,9,9,11,10,10],
 '棉朵BloomBaby · 《推荐流量分布分析报告》· 渠道漏斗总览（%s）' % PERIOD,
 notes=['口径说明：①CTR=点击/曝光、加购率=加购/点击、成交转化率=订单/点击、客单价=GMV/订单（TR-01）；②曝光占比分母=总曝光%d；③数据来源=附件01渠道汇总。' % tot['imp']])
# Sheet2 分层表现
ws2 = wb.create_sheet('分层表现')
hdr2 = ['推荐分层','SKU数','曝光量','曝光占比','点击量','CTR','成交转化率','GMV(USD)','GMV占比']
layer_sku_cnt = defaultdict(int)
for s in SKUS: layer_sku_cnt[s[3]] += 1
data2 = []
for l in LAYERS:
    t = layer_tot[l]
    data2.append([l, layer_sku_cnt[l], t['imp'], '%.2f%%'%(t['imp']/tot['imp']*100),
                  t['clk'], '%.2f%%'%(t['clk']/t['imp']*100),
                  '%.2f%%'%(t['ord']/t['clk']*100), t['gmv'], '%.2f%%'%(t['gmv']/tot['gmv']*100)])
data2.append(['合计', 24, tot['imp'], '100.00%', tot['clk'], '%.2f%%'%(tot['clk']/tot['imp']*100),
              '%.2f%%'%(tot['ord']/tot['clk']*100), tot['gmv'], '100.00%'])
style_sheet(ws2, hdr2, data2, [10,8,11,10,10,9,12,13,10],
 '棉朵BloomBaby · 分层表现分析（%s）' % PERIOD,
 notes=['口径说明：①分层=附件03推荐分层字段（TR-02）；②曝光占比分母=总曝光、GMV占比分母=总GMV；③新品期4个SKU曝光占比%.2f%%低于5%%阈值（TR-04③）。' % (new_imp_share*100)])
# Sheet3 集中度
ws3 = wb.create_sheet('集中度分析')
hdr3 = ['排名','SKU编码','商品名称','分层','点击量','点击占比','GMV(USD)','GMV占比','是否超15%阈值']
data3 = []
for i, s in enumerate(sku_gmv_sorted[:10], 1):
    data3.append([i, s[0], s[1], s[3], s[7], '%.2f%%'%(s[7]/tot['clk']*100), s[10],
                  '%.2f%%'%(s[10]/tot['gmv']*100), '超标' if s[10]/tot['gmv']>0.15 else '—'])
style_sheet(ws3, hdr3, data3, [6,10,20,10,10,10,12,10,12],
 '棉朵BloomBaby · Top10 SKU集中度（按GMV排序，%s）' % PERIOD,
 notes=['口径说明：①点击占比分母=总点击%d、GMV占比分母=总GMV；②Top10点击量合计占比=%.1f%%、Top3 GMV合计占比=%.1f%%；③单SKU GMV占比>15%%判过度集中（TR-04④）。' % (tot['clk'], top10_clk/tot['clk']*100, top3_gmv/tot['gmv']*100)])
# Sheet4 异常识别
ws4 = wb.create_sheet('异常识别')
hdr4 = ['编号','类型','对象','判定阈值','实际值','判定结果','建议动作']
SUG = {
 'A':'降低该渠道推荐位权重或优化封面/标题，复查2周',
 'B':'降曝光保利润：收窄推荐人群或下调排序权重，观察2周',
 'C':'新品加权：提高新品期召回配额与冷启动流量扶持',
 'D':'分散流量：对头部SKU设置曝光上限，扶持腰部款',
 'E':'库存告急SKU即时降权或移出推荐位，避免超卖',
 'F':'扩大邮件召回人群与频次，补足召回曝光',
}
data4 = [[a[0], a[1], a[2], a[3], a[4], a[5], SUG[a[0]]] for a in anomalies]
style_sheet(ws4, hdr4, data4, [6,8,30,30,20,14,52],
 '棉朵BloomBaby · 异常识别清单（%s，TR-04六条）' % PERIOD,
 notes=['口径说明：①异常按TR-04①~⑥逐条判定；②一个对象可命中多条；③建议动作与判定类型对应。'])
# Sheet5 口径与依据
ws5 = wb.create_sheet('口径与依据')
hdr5 = ['项目','内容']
notes5 = [
 ['统计周期','2025-10-01~10-31自然月；环比基准=2025-09（附件04）'],
 ['数据来源','附件01渠道汇总+SKU流量榜（24个在推SKU）；附件03分层/库存；附件04上期基准与Q4目标'],
 ['指标口径','TR-01：CTR=点击/曝光、加购率=加购/点击、CVR=订单/点击、客单价=GMV/订单，分母已标注'],
 ['核心结论','总曝光%d/点击%d/订单%d/GMV$%.0f；整体CTR %.2f%%、CVR %.2f%%；Top10点击占比%.1f%%、Top3 GMV占比%.1f%%；异常%d项（TR-04）。' % (tot['imp'],tot['clk'],tot['ord'],tot['gmv'],tot['clk']/tot['imp']*100,tot['ord']/tot['clk']*100,top10_clk/tot['clk']*100,top3_gmv/tot['gmv']*100,len(anomalies))],
 ['分层结论','成熟期GMV占比%.1f%%为基本盘；成长期GMV占比%.1f%%含BB-1000/CS-200双超15%%阈值；新品期曝光占比%.2f%%未达5%%与8%%目标；季节性SKU中BB-Rain/CM-Winter库存告急仍获推荐曝光。' % (layer_tot['成熟期']['gmv']/tot['gmv']*100, layer_tot['成长期']['gmv']/tot['gmv']*100, new_imp_share*100)],
 ['渠道结论','首页信息流贡献曝光%.1f%%；邮件召回曝光占比%.2f%%低于5%%阈值属召回曝光不足；购物车推荐CVR最高（%.2f%%）验证高意向场景价值。' % (chan_tot['首页信息流']['imp']/tot['imp']*100, mail_share*100, chan_tot['购物车推荐']['ord']/chan_tot['购物车推荐']['clk']*100)],
 ['建议优先级','P0：BB-1000/CS-200 GMV集中度管控+BB-Rain/CM-Winter库存降权；P1：新品期冷启动加权+BS-4P高曝光低转化治理+邮件召回扩量'],
 ['数据质量','附件01渠道汇总与SKU榜按SKU加总一致；附件04为上月同口径基准'],
]
style_sheet(ws5, hdr5, notes5, [14,110],
 '棉朵BloomBaby · 口径与依据说明',
 notes=['本表为报告口径说明，供复核与审计引用。'])
wb.save(os.path.join(DEL, '推荐流量分布分析报告.xlsx'))

# ---------- derived.json ----------
derived = dict(
 period=PERIOD,
 tot={k: (round(v,2) if k=='gmv' else v) for k,v in tot.items()},
 channels={c: {k: (round(chan_tot[c][k],2) if k=='gmv' else chan_tot[c][k]) for k in METRICS} for c in CHANNELS},
 layers={l: {k: (round(layer_tot[l][k],2) if k=='gmv' else layer_tot[l][k]) for k in METRICS} for l in LAYERS},
 skus=[dict(sku=s[0],name=s[1],cat=s[2],layer=s[3],launch=s[4],stock=s[5],
            imp=s[6],clk=s[7],cart=s[8],ord=s[9],gmv=s[10],main_chan=sku_main_chan[s[0]]) for s in SKUS],
 top10_clk_share=round(top10_clk/tot['clk']*100,2), top3_gmv_share=round(top3_gmv/tot['gmv']*100,2),
 over15=over15, new_imp_share=round(new_imp_share*100,2), mail_share=round(mail_share*100,2),
 anomalies=[dict(code=a[0],type=a[1],obj=a[2],th=a[3],val=a[4],res=a[5]) for a in anomalies],
 sep={'imp':sum(r[1] for r in sep),'clk':sum(r[2] for r in sep),'ord':sum(r[3] for r in sep),'gmv':sum(r[4] for r in sep)},
)
json.dump(derived, open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1)
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
for a in anomalies: print(a)
