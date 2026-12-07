#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056409839537961 · 关键客户销售工作流/制定客户销售方案
场景：2025-11-01 双11启动日，海外运营中心为战略大客户SunnyNest Kids
（美国A级连锁母婴零售商）制定2025圣诞季销售方案（销售期2025-12-01~12-25，
客户下单截止2025-11-20，要求2025-12-08前到仓）。
生成 attachments(5份xlsx) + deliverables + tmp/derived.json，golden数字全部实算。
"""
import json, os, sys, random, math
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave52_common as W
import openpyxl
from openpyxl.styles import Alignment

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)

style_sheet = W.style_sheet
r2 = W.r2
SKU_ECON = W.SKU_ECON

ASOF = '2025-11-01'
M0 = '2024-11'   # 近12月窗口起点
M11 = '2025-10'  # 窗口终点
W90 = ('2025-08', '2025-09', '2025-10')   # 近90天
MONTHS = ['2024-11','2024-12','2025-01','2025-02','2025-03','2025-04','2025-05','2025-06','2025-07','2025-08','2025-09','2025-10']

# ============ SKU供货目录（B2B价PL-2025Q4，与既有任务同口径） ============
# sku: (名称, cat1, cat2, 单位, 生命周期, B2B价, 零售价, 每箱单位数, 供货状态, 可售ATP_US)
CATALOG = {
 'BB-1000': ('轻便婴儿车','出行','婴儿车','台','成长期',118,199,1,'供货中',86),
 'BB-1100': ('双人折叠婴儿车','出行','婴儿车','台','成长期',172,289,1,'供货中',64),
 'CS-200':  ('提篮式安全座椅','出行','安全座椅','台','成长期',82,139,1,'供货中',120),
 'MB-300':  ('新生儿提篮','出行','提篮','个','成长期',70,119,2,'供货中',95),
 'HT-01':   ('婴儿背带','出行','背带','条','成熟期',20.8,34.9,24,'供货中',1180),
 'NP-01':   ('婴儿床围护栏','家居','安全护栏','个','成熟期',26.8,44.9,8,'供货中',460),
 'NB-DB01': ('纸尿裤日用NB','消耗品','纸尿裤','包','成熟期',5.9,9.9,48,'供货中',5200),
 'NB-DB02': ('纸尿裤夜用NB+','消耗品','纸尿裤','包','成熟期',7.1,11.9,48,'供货中',3800),
 'NB-Pull': ('拉拉裤NB','消耗品','纸尿裤','包','成熟期',7.7,12.9,48,'供货中',2900),
 'FW-80':   ('婴儿湿巾80抽','消耗品','湿巾','包','成熟期',2.9,4.9,48,'供货中',8400),
 'BF-150':  ('防胀气奶瓶150ml','喂养','奶瓶','只','成长期',5.3,8.9,48,'供货中',4600),
 'BF-250':  ('防胀气奶瓶250ml','喂养','奶瓶','只','成长期',5.9,9.9,48,'供货中',3200),
 'FM-02':   ('辅食料理机','喂养','辅食电器','台','成长期',41,69,6,'供货中',780),
 'SC-250':  ('吸管杯250ml','喂养','学饮杯','只','成长期',7.7,12.9,24,'供货中',2800),
 'PT-03':   ('恒温水壶1.5L','喂养','水具','台','成熟期',19.6,32.9,6,'供货中',640),
 'BS-4P':   ('婴儿床品4件套','家居','床品','套','成熟期',23.8,39.9,12,'供货中',1100),
 'CM-90':   ('护脊婴儿床垫90×190','家居','床垫','张','成长期',59,99,4,'供货中',40),
 'MP-60':   ('隔尿床笠60×80','家居','床品','条','成熟期',6.5,10.9,24,'供货中',3600),
 'SW-01':   ('防惊跳睡袋','家居','睡袋','件','季节性',16.6,27.9,12,'供货中',1500),
 'BS-300':  ('二类婴儿洗发沐浴','洗护','洗护','瓶','成熟期',5.3,8.9,48,'供货中',5200),
 'CM-50':   ('护臀膏50ml','洗护','护肤','支','成熟期',4.7,7.9,48,'供货中',6100),
 'TK-100':  ('早教积木100pcs','玩具','益智玩具','盒','成熟期',14.9,24.9,24,'供货中',1400),
 'TK-Xmas': ('圣诞主题积木','玩具','益智玩具','盒','季节性',20.8,34.9,18,'供货中',900),
 'SW-60':   ('婴儿感统球60cm','玩具','感统玩具','个','成熟期',11.9,19.9,12,'供货中',950),
 'TP-02':   ('婴儿体温计额温枪','健康','监测','支','成熟期',17.8,29.9,24,'供货中',1800),
 'BB-Rain': ('婴儿车雨罩','配件','雨具','件','季节性',None,14.9,12,'停售(2025-10-31起)',0),
 'CM-Winter':('加厚连体睡衣NB','服饰','服饰','件','季节性',13.7,22.9,24,'供货中',2200),
}

def b2b(sku): return CATALOG[sku][5]
def price(sku): return CATALOG[sku][6]
def carton(sku): return CATALOG[sku][7]
def cat1(sku): return CATALOG[sku][1]
def status(sku): return CATALOG[sku][8]

# ============ 客户近12月采购（SKU年采购量，单位=销售单位） ============
ANNUAL_QTY = {
 'NB-DB01':18000,'NB-DB02':12000,'NB-Pull':9024,'FW-80':14976,
 'BS-300':9024,'CM-50':7200,'BF-150':4992,'BF-250':3024,'SC-250':2496,
 'FM-02':504,'PT-03':300,'HT-01':1200,'MP-60':4800,'BS-4P':1008,'CM-90':252,
 'NP-01':352,'TK-100':600,'TK-Xmas':414,'SW-60':504,'TP-02':312,'SW-01':804,'CM-Winter':912,
}
BUY_SKUS = list(ANNUAL_QTY.keys())

# ============ 月度分布权重（按类目×月份，2024-11~2025-10） ============
CAT_MONTH_W = {
 '消耗品':[1.00,1.00,1.02,1.02,1.00,1.00,1.03,1.06,1.08,1.12,1.16,1.20],
 '喂养':  [1.00,1.00,1.08,1.08,1.00,1.00,1.04,1.08,1.12,1.18,1.24,1.30],
 '家居':  [1.00,1.05,1.05,1.00,1.00,1.00,1.00,1.02,1.05,1.08,1.14,1.20],
 '出行':  [0.90,0.90,1.00,1.10,1.20,1.20,1.10,1.00,1.00,1.00,1.02,1.10],
 '洗护':  [1.00,1.00,1.00,1.00,1.04,1.04,1.00,1.00,1.04,1.10,1.16,1.22],
 '玩具':  [0.80,0.80,0.90,0.90,1.00,1.00,1.00,1.08,1.18,1.30,1.50,1.60],
 '服饰':  [0.90,0.90,1.00,1.00,1.00,1.00,1.00,1.08,1.18,1.30,1.40,1.32],
 '健康':  [1.00]*12,
 '配件':  [1.00]*12,
}
rng = random.Random(20251103)

# 生成月度采购量（qty），按类目权重+±6%噪声，最后归一化到年采购量
MONTHLY = {}   # sku -> {month: qty}
for sku, total in ANNUAL_QTY.items():
    w = CAT_MONTH_W[cat1(sku)]
    raw = [total * wi / sum(w) * (1 + rng.uniform(-0.06, 0.06)) for wi in w]
    # 归一化到总量（取整到箱规倍数）
    scale = total / sum(raw)
    adj = [x * scale for x in raw]
    # 取整：每月四舍五入到箱规倍数，差额补到最后一个月
    qs = []
    for x in adj[:-1]:
        q = max(carton(sku), round(x / carton(sku)) * carton(sku))
        qs.append(q)
    qs.append(total - sum(qs))
    MONTHLY[sku] = dict(zip(MONTHS, qs))

# ============ 近90天聚合 ============
def qty_90(sku): return sum(MONTHLY[sku][m] for m in W90)
def amt_90(sku): return qty_90(sku) * b2b(sku)
Q90 = {s: qty_90(s) for s in BUY_SKUS}
A90 = {s: amt_90(s) for s in BUY_SKUS}
TOT90 = sum(A90.values())
TOT12 = sum(ANNUAL_QTY[s] * b2b(s) for s in BUY_SKUS)

# ============ 季节系数（附件05） ============
SEASON = {'消耗品':1.15,'喂养':1.25,'家居':1.08,'出行':1.05,'洗护':1.05,'玩具':1.30,'服饰':1.10,'健康':1.00,'配件':0.90}

# ============ 方案计算（SP-01~05） ============
GROWTH = 1.25          # SP-01 目标增长率
ATP_CAP = 0.60         # SP-05 单客户ATP集中度上限
TARGET_GMV = r2(TOT90 * GROWTH)

# SKU权重 = 近90天采购额占比(全SKU口径) × 类目季节系数 → 归一化
weights = {}
for s in BUY_SKUS:
    if status(s) != '供货中':
        continue
    weights[s] = (A90[s] / TOT90) * SEASON[cat1(s)]
W_SUM = sum(weights.values())

# MOQ（A级客户）：大件B2B价≥$50→5；中件$15~50→24；小件<$15→48
MOQ_TIER = {'大件':5,'中件':24,'小件':48}
def moq_of(s):
    p = b2b(s)
    if p >= 50: return MOQ_TIER['大件']
    if p >= 15: return MOQ_TIER['中件']
    return MOQ_TIER['小件']
def big_of(s): return SKU_ECON[s]['weight'] >= 3.0

PLAN = []
for s in BUY_SKUS:
    if status(s) != '供货中' or A90[s] <= 0:
        continue
    w = weights[s] / W_SUM
    tgt_amt = TARGET_GMV * w
    # SP-04 建议数量 = max(⌈目标金额÷单价÷箱规⌉×箱规, ⌈MOQ/箱规⌉×箱规)
    need_units = tgt_amt / b2b(s)
    qty_carton = math.ceil(need_units / carton(s)) * carton(s)
    qty_moq = math.ceil(moq_of(s) / carton(s)) * carton(s)
    qty = max(qty_carton, qty_moq)
    atp_cap_units = math.floor(CATALOG[s][9] * ATP_CAP / carton(s)) * carton(s)
    capped = False; note = ''
    if qty > atp_cap_units:
        qty = atp_cap_units; capped = True; note = '超单客户ATP上限60%，截断并顺延下期（SP-05）'
    line_amt = r2(qty * b2b(s))
    PLAN.append(dict(sku=s, name=CATALOG[s][0], cat=cat1(s), cat2=CATALOG[s][2], unit=CATALOG[s][3],
                     hist90_qty=Q90[s], hist90_amt=r2(A90[s]), share90=A90[s]/TOT90*100,
                     season=SEASON[cat1(s)], weight=w, tgt_amt=r2(tgt_amt),
                     qty=qty, unit_price=b2b(s), line_amt=line_amt,
                     moq=moq_of(s), atp=CATALOG[s][9], atp_cap=atp_cap_units,
                     capped=capped, note=note, big=big_of(s)))

PLAN_TOT_AMT = r2(sum(p['line_amt'] for p in PLAN))
PLAN_TOT_QTY = sum(p['qty'] for p in PLAN)

# ============ 附件落盘 ============
# 附件01 客户主数据与近12月采购历史
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '客户档案'
hdr = ['项目','内容']
data = [
 ['客户编码','C-NA01'],['客户名称','SunnyNest Kids'],['国家','US'],['区域','北美'],
 ['客户等级','A'],['账期','Net45'],['授信额度USD','150,000'],['价格表','PL-2025Q4'],
 ['客户状态','正常'],['销售负责人','李维'],['财务联系人','ap@sunnyNest.example'],
 ['合作年限','2024-03起（框架供货协议）'],['主要仓储','美西DC（洛杉矶）+东部DC（新泽西）'],
 ['采购模式','月度滚动PO，下单提前45天'],['历史年采购额(2024-11~2025-10)','见SKU采购汇总'],
]
style_sheet(ws, hdr, data, [18,80], '棉朵BloomBaby · 附件01 客户主数据（SunnyNest Kids，基准日2025-11-01）',
 notes=['口径说明：①授信额度与账期用于订单核验参考，本方案不涉及授信占用测算；②客户等级A适用SP-04 MOQ档；③历史采购数据为品牌ERP出货口径（不含退货冲减）。'])

ws = wb.create_sheet('月度采购明细')
hdr = ['SKU编码','商品名称','类目','销售单位','B2B供货价USD'] + MONTHS + ['近12月合计数量','近12月合计金额USD']
data = []
for s in BUY_SKUS:
    qs = [MONTHLY[s][m] for m in MONTHS]
    data.append([s, CATALOG[s][0], cat1(s), CATALOG[s][3], b2b(s)] + qs +
                [sum(qs), r2(sum(qs)*b2b(s))])
style_sheet(ws, hdr, data, [10,16,10,8,12] + [9]*12 + [14,16],
 f'棉朵BloomBaby · 附件01 客户月度采购明细（2024-11~2025-10，{len(BUY_SKUS)}个SKU）',
 notes=['口径说明：①月度采购量为ERP出货数量（销售单位）；②金额=数量×B2B供货价PL-2025Q4；③近90天=2025-08~10三个月合计；④本表仅含客户有采购记录的SKU。'], freeze=6)

ws = wb.create_sheet('SKU采购汇总')
hdr = ['SKU编码','商品名称','类目','近12月采购数量','近12月采购金额USD','近90天采购数量','近90天采购金额USD','近90天金额占比(%)']
data = []
for s in BUY_SKUS:
    a12 = ANNUAL_QTY[s]*b2b(s)
    data.append([s, CATALOG[s][0], cat1(s), ANNUAL_QTY[s], r2(a12), Q90[s], r2(A90[s]), round(A90[s]/TOT90*100,2)])
data.append(['合计','—','—',sum(ANNUAL_QTY.values()),r2(TOT12),'—',r2(TOT90),'100.00'])
style_sheet(ws, hdr, data, [10,16,10,14,18,14,18,16],
 '棉朵BloomBaby · 附件01 客户SKU采购汇总（近12月与近90天）',
 notes=['口径：近12月=2024-11~2025-10；近90天=2025-08~10；金额占比分母=近90天采购金额合计$' + f'{TOT90:,.0f}'])
wb.save(os.path.join(ATT, '附件01_客户主数据与近12月采购历史.xlsx'))

# 附件02 SKU供货目录与B2B价格
ws = None
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'B2B供货目录'
hdr = ['SKU编码','商品名称','一级类目','二级类目','销售单位','生命周期','B2B供货价USD','建议零售价USD','每箱单位数','B2B供货状态','可售ATP(2025-10-31)']
data = [[s]+list(CATALOG[s]) for s in CATALOG]
style_sheet(ws, hdr, data, [10,16,10,12,8,10,14,14,12,20,16],
 '棉朵BloomBaby · 附件02 B2B供货目录与价格（PL-2025Q4，2025-10-31快照）',
 notes=['口径说明：①B2B供货价为PL-2025Q4 USD基准批发价；②可售ATP=杭州仓+B2B专用库可售结存（已扣B2C渠道分配与在途冻结）；③每箱单位数=最小出货箱规；④BB-Rain自2025-10-31起停售不计ATP；⑤供货状态≠供货中的SKU不进入销售方案（SP-08）。'])
wb.save(os.path.join(ATT, '附件02_SKU供货目录与B2B价格.xlsx'))

# 附件03 可售库存与交付能力
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '交付能力'
hdr = ['SKU编码','商品名称','是否大件(单件≥3kg)','单件重量(kg)','海运时效(天,杭州→美西DC)','空运时效(天)','交付仓','备注']
data = []
for s in CATALOG:
    e = SKU_ECON[s]
    big = '是' if e['weight'] >= 3.0 else '否'
    sea = '18-22' if e['weight'] < 3.0 else '22-28'
    air = '3-5' if e['weight'] < 8.0 else '5-7'
    wh = '美西DC+东部DC' if e['weight'] < 10 else '美西DC'
    note = '二类医疗器械，需客户持证采购' if s=='TP-02' else ('停售' if status(s)!='供货中' else '')
    data.append([s, CATALOG[s][0], big, e['weight'], sea, air, wh, note or '—'])
style_sheet(ws, hdr, data, [10,16,14,12,22,12,18,30],
 '棉朵BloomBaby · 附件03 可售库存与交付能力（2025-10-31）',
 notes=['口径说明：①大件=单件重量≥3kg（SP-07交付时效分档依据）；②海运时效为杭州仓→美西DC参考区间，实际以订舱为准；③可售ATP见附件02；④TP-02为二类医疗器械需客户资质备案。'])
wb.save(os.path.join(ATT, '附件03_可售库存与交付能力.xlsx'))

# 附件04 规则
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '方案制定规则'
rules = [
 ['SP-01','方案目标GMV','方案目标GMV(USD)=客户近90天（2025-08-01~2025-10-31）实际采购GMV×1.25目标增长率；增长率依据附件05市场参考（圣诞季母婴品类大促GMV环比+18%~32%，取保守值+25%）','近90天=2025-08~10三个月实际出货金额'],
 ['SP-02','SKU范围','仅纳入客户近90天有采购记录 且 B2B供货状态=供货中的SKU；停售SKU（BB-Rain）与客户从未采购SKU不进入方案','供货状态见附件02'],
 ['SP-03','目标金额分配','SKU目标金额=方案目标GMV×w_i/Σw；w_i=SKU近90天采购额占比(全客户口径)×其一级类目圣诞季系数（附件05）；Σw为方案内全部SKU权重合计','类目系数使方案结构向季节性高增类目倾斜'],
 ['SP-04','建议数量取整','建议数量=max(⌈SKU目标金额÷B2B单价÷每箱单位数⌉×每箱单位数, ⌈MOQ÷每箱单位数⌉×每箱单位数)；A级客户MOQ：B2B价≥$50→5件、$15~$50→24件、<$15→48件','数量须同时满足箱规整数倍与MOQ下限'],
 ['SP-05','可售校验','单SKU建议量≤可售ATP(附件02)×60%（单一客户集中度上限）；超出→截断至⌊ATP×60%÷箱规⌋×箱规并标记"顺延下期"','ATP=杭州仓+B2B专用库可售结存'],
 ['SP-06','价格条款','执行PL-2025Q4 B2B牌价；Q4大促返利=季度采购额2%挂账季度末结算；单笔订单金额≥$20,000享运费补贴$500','价格不因方案折扣，促销支持以返利形式'],
 ['SP-07','交付排期','大件（单件≥3kg，见附件03）须2025-11-20前下单走海运，12月上旬到仓；中小件可至2025-11-25前下单；逾期下单转2026年1月档期','客户要求2025-12-08前到仓'],
 ['SP-08','范围外事项','方案不含新品引入与停售SKU；客户书面试销申请须单独审批，不进入本方案测算','新品试销单独走审批流'],
]
style_sheet(ws, ['规则编号','规则名称','口径','说明'], rules, [10,16,95,40],
 '棉朵BloomBaby · 附件04 客户销售方案制定规则 SP-01~08',
 notes=['说明：①方案对象=SunnyNest Kids 2025圣诞季（2025-12-01~12-25销售期）；②所有金额USD；③规则与附件数据配合使用。'])
wb.save(os.path.join(ATT, '附件04_客户销售方案制定规则.xlsx'))

# 附件05 季节系数与市场参考
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '季节系数'
hdr = ['一级类目','圣诞季系数','依据']
data = [[c, SEASON[c], note] for c, _v, note in [
 ('消耗品',1.15,'纸尿裤/湿巾圣诞囤货+年货节前置，环比+15%'),
 ('喂养',1.25,'辅食机/奶瓶/学饮杯圣诞礼赠+开学季前置，环比+25%'),
 ('家居',1.08,'床品/床垫换季与圣诞家装，环比+8%'),
 ('出行',1.05,'婴儿车/安全座椅节日出行需求，环比+5%'),
 ('洗护',1.05,'洗护套装礼赠属性，环比+5%'),
 ('玩具',1.30,'圣诞礼物季峰值品类，环比+30%'),
 ('服饰',1.10,'冬装季节性需求，环比+10%'),
 ('健康',1.00,'监测类平稳，环比0%'),
 ('配件',0.90,'雨罩等季节配件需求回落，环比-10%')]]
style_sheet(ws, hdr, data, [12,12,70],
 '棉朵BloomBaby · 附件05 一级类目圣诞季系数（2025-12销售期 vs 常规月）',
 notes=['口径：系数=该类目12月销售期预计GMV÷常规月均值，基于品牌2024圣诞季与2025年货节实际环比外推；用于SP-03权重计算。'])
ws2 = wb.create_sheet('大促日历')
hdr2 = ['档期','时间','母婴品类特征']
data2 = [
 ['双11','2025-11-08~11-21','大促预售+现货，纸尿裤/湿巾囤货主力'],
 ['黑五','2025-11-28~12-02','出行/家居大件促销窗口'],
 ['圣诞季','2025-12-15~12-25','玩具/喂养礼赠峰值，婴儿车/安全座椅礼赠'],
 ['年货节','2026-01-10~02-17','纸尿裤/服饰囤货第二峰'],
 ['开学季','2026-02~03','辅食机/学饮杯/书包类需求'],
]
style_sheet(ws2, hdr2, data2, [12,26,70], '棉朵BloomBaby · 大促日历与类目特征')
ws3 = wb.create_sheet('汇率与结算')
hdr3 = ['项目','数值','口径']
data3 = [
 ['方案币种','USD','SunnyNest以美元结算'],
 ['汇率锚点','USD/CNY 7.10；EUR/CNY 7.80；MXN/CNY 0.41','2025-10均值（本方案仅USD）'],
 ['目标增长率','+25%','SP-01，圣诞季大促GMV环比+18%~32%取保守值'],
 ['Q4返利','季度采购额2%挂账','SP-06'],
 ['运费补贴','单笔≥$20,000补$500','SP-06'],
]
style_sheet(ws3, hdr3, data3, [18,60,60], '棉朵BloomBaby · 汇率与结算口径')
wb.save(os.path.join(ATT, '附件05_季节系数与市场参考.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '方案总览'
hdr = ['项目','内容']
data = [
 ['客户','SunnyNest Kids（C-NA01，美国A级连锁母婴零售商）'],
 ['方案名称','2025圣诞季销售方案'],
 ['销售期','2025-12-01~2025-12-25'],
 ['客户下单截止','2025-11-20'],
 ['交付要求','2025-12-08前到仓（美西DC/东部DC）'],
 ['方案目标GMV(USD)', f'${TARGET_GMV:,.2f}'],
 ['目标口径','近90天（2025-08~10）实际采购GMV $' + f'{TOT90:,.2f}' + ' × 1.25（SP-01）'],
 ['方案SKU数','', ],
 ['建议总数量',''],
 ['建议总金额USD',''],
 ['价格条款','PL-2025Q4 B2B牌价；Q4返利2%挂账；单笔≥$20,000运费补贴$500（SP-06）'],
 ['交付条款','大件2025-11-20前下单海运；中小件2025-11-25前（SP-07）'],
]
# fill computed
data[7][1] = str(len(PLAN))
data[8][1] = f"{PLAN_TOT_QTY:,}"
data[9][1] = f'${PLAN_TOT_AMT:,.2f}'
style_sheet(ws, hdr, data, [18,110],
 '棉朵BloomBaby · SunnyNest Kids 2025圣诞季销售方案 · 总览',
 notes=['说明：本方案为建议稿，最终以客户PO确认为准；所有金额USD。'])

ws = wb.create_sheet('SKU建议明细')
hdr = ['SKU编码','商品名称','类目','销售单位','B2B单价USD','近90天采购数量','近90天采购金额USD','类目季节系数','目标金额USD','建议数量','行金额USD','MOQ','可售ATP','ATP上限校验','备注']
data = []
for p in sorted(PLAN, key=lambda x: -x['line_amt']):
    data.append([p['sku'],p['name'],p['cat'],p['unit'],p['unit_price'],p['hist90_qty'],p['hist90_amt'],
                 p['season'],p['tgt_amt'],p['qty'],p['line_amt'],p['moq'],p['atp'],
                 '通过' if not p['capped'] else f"截断至ATP×60%={p['atp_cap']}",p['note'] or '—'])
data.append(['合计','—','—','—','—','—',round(TOT90,2),'—',round(TARGET_GMV,2),PLAN_TOT_QTY,PLAN_TOT_AMT,'—','—','—','—'])
style_sheet(ws, hdr, data, [10,15,10,8,11,13,16,11,13,11,12,8,10,20,36],
 '棉朵BloomBaby · SKU建议明细（按行金额降序）',
 notes=['口径：目标金额=方案目标GMV×归一化权重（SP-03）；建议数量=箱规整数倍且≥MOQ（SP-04）；ATP校验=可售ATP×60%单客户上限（SP-05）。'], freeze=4)

ws = wb.create_sheet('价格与商务条款')
hdr = ['条款项','内容','依据']
data = [
 ['供货价格','执行PL-2025Q4 B2B基准批发价（见附件02），方案内不含额外折扣','SP-06/附件02'],
 ['Q4大促返利','季度采购额2%挂账，季度末结算','SP-06/附件05'],
 ['运费补贴','单笔订单金额≥$20,000享运费补贴$500','SP-06/附件05'],
 ['结算条款','Net45账期，美元结算','客户档案'],
 ['质保条款','消耗品（纸尿裤/湿巾/护肤）不支持无理由退货；非消耗品季节性SKU退货率>15%预提5%质保金','SP-06配套'],
 ['MOQ与箱规','A级客户MOQ：大件≥5/中件≥24/小件≥48，且为每箱单位数整数倍','SP-04/附件02'],
]
style_sheet(ws, hdr, data, [16,90,24], '棉朵BloomBaby · 价格与商务条款')

ws = wb.create_sheet('交付排期')
hdr = ['交付批次','下单截止','运输方式','到仓时效','适用SKU','说明']
data = [
 ['批次1·大件','2025-11-20','海运','12月上旬到仓','婴儿车/安全座椅/提篮/床垫等单件≥3kg','须最先下单，赶12-08前到仓'],
 ['批次2·中小件','2025-11-25','海运/空运','12月上中旬到仓','其余SKU','空运可缩短至3-7天'],
 ['顺延项','2026-01上旬','—','2026-01到仓','ATP×60%截断SKU','SP-05顺延下期'],
 ['逾期处理','2025-11-25后','—','转2026年1月档期','全部','SP-07'],
]
style_sheet(ws, hdr, data, [18,14,12,22,40,30], '棉朵BloomBaby · 交付排期（客户要求2025-12-08前到仓）')

ws = wb.create_sheet('口径说明')
notes = [
 '1. 方案基准日2025-11-01；近90天=2025-08~10三个月实际出货（附件01月度采购明细聚合）。',
 f'2. 方案目标GMV=${TARGET_GMV:,.2f}=近90天采购GMV${TOT90:,.2f}×1.25（SP-01）。',
 '3. SKU目标金额=方案目标GMV×w_i/Σw；w_i=SKU近90天采购额占比×类目圣诞季系数（SP-03/附件05）。',
 '4. 建议数量=max(⌈目标金额÷单价÷箱规⌉×箱规, ⌈MOQ÷箱规⌉×箱规)；MOQ按B2B价档位（SP-04）。',
 '5. ATP校验=可售ATP×60%单客户上限，超出截断并顺延（SP-05）；本次方案共' + str(sum(1 for p in PLAN if p['capped'])) + '个SKU被截断。',
 '6. 方案仅含近90天有采购且供货状态=供货中的SKU（SP-02/08）；BB-Rain停售不纳入。',
 '7. 价格=PL-2025Q4 B2B牌价；返利2%挂账、单笔≥$20k运费补贴$500（SP-06）。',
 '8. 交付：大件11-20前下单海运、12月上旬到仓；中小件11-25前（SP-07/附件03）。',
]
for i, n in enumerate(notes, 1):
    ws.cell(i, 1, n).alignment = Alignment(wrap_text=True, vertical='top')
ws.column_dimensions['A'].width = 120
wb.save(os.path.join(DEL, 'SunnyNest-Kids-圣诞季销售方案.xlsx'))

# ============ derived.json ============
json.dump(dict(
    customer='SunnyNest Kids', tot90=round(TOT90,2), tot12=round(TOT12,2),
    target_gmv=TARGET_GMV, plan_tot_amt=PLAN_TOT_AMT, plan_tot_qty=PLAN_TOT_QTY,
    n_plan=len(PLAN), n_capped=sum(1 for p in PLAN if p['capped']),
    capped_skus=[p['sku'] for p in PLAN if p['capped']],
    plan=[dict(sku=p['sku'], name=p['name'], cat=p['cat'], hist90_qty=p['hist90_qty'],
               hist90_amt=p['hist90_amt'], share90=round(p['share90'],2), season=p['season'],
               tgt_amt=p['tgt_amt'], qty=p['qty'], unit_price=p['unit_price'], line_amt=p['line_amt'],
               moq=p['moq'], atp=p['atp'], capped=p['capped']) for p in PLAN],
    cat90={c: round(sum(A90[s] for s in BUY_SKUS if cat1(s)==c),2) for c in set(cat1(s) for s in BUY_SKUS)},
    monthly={s: MONTHLY[s] for s in BUY_SKUS}),
    open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)

print('done. TOT90=', round(TOT90,2), 'TOT12=', round(TOT12,2), 'TARGET=', TARGET_GMV,
      'plan_amt=', PLAN_TOT_AMT, 'plan_qty=', PLAN_TOT_QTY, 'n_plan=', len(PLAN), 'capped=', sum(1 for p in PLAN if p['capped']))
for p in sorted(PLAN, key=lambda x: -x['line_amt'])[:8]:
    print(p['sku'], p['name'], 'qty=', p['qty'], 'amt=', p['line_amt'], 'cap=', p['capped'])
