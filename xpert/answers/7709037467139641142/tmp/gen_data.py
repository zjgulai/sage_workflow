#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037467139641142 制定目标市场进入方案（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby跨境母婴电商，拉美市场经理编制墨西哥三年（2026-2028）市场进入方案。
# 三阶段渠道演进：Y1联营期（独家经销商+ML代运营）→Y2混合期（直营旗舰ML/AMZ+DTC）→Y3直营主导期（直营75%+墨城本土仓）。
# 规则体系RM-01~08：方案口径→渠道演进→阶段门槛G1/G2→本土仓触发与盈亏平衡→定价阶梯→财务测算→里程碑→字段与复核。
# 与同s3姊妹题差异化：T11=中东Ramadan节点进入方案（窗口节奏+清真认证+渠道排期）；本题=墨西哥三年路线图
# （渠道模式演进+本土仓+定价阶梯），重渠道控制权递进与仓配经济性，非节庆窗口排期。
# 自包含：市场需求/规则/渠道商与平台评估/仓选址/定价参数全部内联；
# 样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys
from collections import OrderedDict
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

BRAND = '棉朵BloomBaby'
PLAN = '墨西哥市场三年进入方案（2026-2028）'
YEARS = [2026, 2027, 2028]
FX = 18.0          # MXN/USD 规划汇率（敏感区间16.5~19.5）
TARIFF = 0.15      # 婴儿护理类目进口关税（CIF从价）
IVA = 0.16         # 墨西哥增值税（终端含税口径提示，不进入品牌毛利瀑布）
W = 10000.0        # 万美元换算

# ============ 附件01 市场概览与三年需求测算 ============
POP_M = 1.30e8                 # 总人口1.30亿
BIRTH_RATE = 14.0e-3           # 年出生率14‰
BABIES_03 = 5_400_000          # 0-3岁婴幼儿存量≈540万
URBAN_RATE = 0.60              # 城市人口占比
URBAN_BABIES = int(BABIES_03 * URBAN_RATE)   # 324万目标城市0-3岁宝宝
FREQ = 4.5                     # 目标用户年购买频次（单/人/年）

# (年份, 订单(单), 综合客单价USD)
PLAN_Y = OrderedDict([
 (2026, {'orders': 180000, 'asp': 26.5}),
 (2027, {'orders': 420000, 'asp': 28.0}),
 (2028, {'orders': 800000, 'asp': 29.5}),
])
for y, d in PLAN_Y.items():
    d['gmv_usd'] = d['orders'] * d['asp']            # GMV=订单×ASP
    d['users'] = d['orders'] / FREQ                  # 用户数=订单/频次
    d['penetration'] = d['users'] / URBAN_BABIES     # 渗透率
GMV_TOT = sum(d['gmv_usd'] for d in PLAN_Y.values())
ORD_TOT = sum(d['orders'] for d in PLAN_Y.values())
assert abs(GMV_TOT - 4013 * W) < 1 and ORD_TOT == 1400000, (GMV_TOT, ORD_TOT)

# Y1季度爬坡权重（G1门槛评估用）
Y1_Q_W = OrderedDict([('Q1', 0.15), ('Q2', 0.22), ('Q3', 0.28), ('Q4', 0.35)])
assert abs(sum(Y1_Q_W.values()) - 1.0) < 1e-9
Y1_Q4_GMV = PLAN_Y[2026]['gmv_usd'] * Y1_Q_W['Q4']    # 166.95万

# ============ 渠道结构：5渠道×3年份额（GMV口径） ============
# 渠道：经销商分销 / 平台代运营(ML) / ML直营旗舰 / AMZ直营旗舰 / 品牌独立站DTC
CH = ['经销商分销', '平台代运营(ML)', 'ML直营旗舰', 'AMZ直营旗舰', '品牌独立站DTC']
SHARE = OrderedDict([
 (2026, OrderedDict([('经销商分销', 0.68), ('平台代运营(ML)', 0.32), ('ML直营旗舰', 0.0), ('AMZ直营旗舰', 0.0), ('品牌独立站DTC', 0.0)])),
 (2027, OrderedDict([('经销商分销', 0.45), ('平台代运营(ML)', 0.00), ('ML直营旗舰', 0.30), ('AMZ直营旗舰', 0.18), ('品牌独立站DTC', 0.07)])),
 (2028, OrderedDict([('经销商分销', 0.25), ('平台代运营(ML)', 0.00), ('ML直营旗舰', 0.34), ('AMZ直营旗舰', 0.24), ('品牌独立站DTC', 0.17)])),
])
for y, sh in SHARE.items():
    assert abs(sum(sh.values()) - 1.0) < 1e-9, (y, sum(sh.values()))
DIRECT = ['ML直营旗舰', 'AMZ直营旗舰', '品牌独立站DTC']
DIRECT_SHARE = {y: sum(sh[c] for c in DIRECT) for y, sh in SHARE.items()}
assert DIRECT_SHARE == {2026: 0.0, 2027: 0.55, 2028: 0.75}, DIRECT_SHARE

# 净实现率（零售GMV→品牌净销售）：扣渠道折扣/平台佣金与推广/支付
NET_R = {'经销商分销': 0.62, '平台代运营(ML)': 0.77, 'ML直营旗舰': 0.79, 'AMZ直营旗舰': 0.76, '品牌独立站DTC': 0.90}
# 履约单件成本USD/单：经销商整批摊销1.10；3PL一件代发4.20；自建仓变动2.40
FUL_DIST, FUL_3PL, FUL_WH = 1.10, 4.20, 2.40
WH_FIXED_M = 28000.0          # 自建仓月固定成本USD（租1.4万+人力管理1.4万）
WH_AREA = 2000                # 仓容㎡
WH_CAPEX = 180000.0           # 建仓一次性投入USD
WH_TRIGGER = 18000            # 直营月单连续3月≥1.8万单→建仓触发
WH_BREAKEVEN = WH_FIXED_M / (FUL_3PL - FUL_WH)   # 15555.6单/月盈亏平衡
assert WH_BREAKEVEN < WH_TRIGGER, (WH_BREAKEVEN, WH_TRIGGER)

# ============ 定价阶梯（附件05）：3类目hero SKU ============
# (类目, SKU名, FOB USD, 运费保险USD, 竞品标杆价MXN, 类目GMV占比)
CATS = OrderedDict([
 ('婴儿纸尿裤', ('柔芯环腰纸尿裤L码52片', 4.20, 0.45, 269, 0.55)),
 ('婴童洗护',  ('婴儿洗发沐浴露二合一300ml', 1.35, 0.18, 159, 0.25)),
 ('喂养用品',  ('婴幼儿PPSU奶瓶240ml', 2.60, 0.30, 199, 0.20)),
])
LADDER = OrderedDict([('导入期2026', 0.85), ('成长期2027', 0.92), ('成熟期2028', 1.00)])
def round9(p):
    """取9结尾最近价：候选 129/139/.../269/279 中最近者"""
    base = int(round(p))
    cands = [c for c in {(base // 10) * 10 - 1, (base // 10) * 10 + 9} if c > 0]
    return min(cands, key=lambda c: abs(c - p))

PRICE = OrderedDict()   # {类目: [Y1,Y2,Y3] MXN}
LANDED = OrderedDict()  # {类目: 到岸成本MXN}
for cat, (name, fob, fr, bench, mix) in CATS.items():
    cif = fob + fr
    landed_usd = cif * (1 + TARIFF)
    LANDED[cat] = landed_usd * FX
    PRICE[cat] = [round9(bench * k) for k in LADDER.values()]
assert PRICE['婴儿纸尿裤'] == [229, 249, 269], PRICE['婴儿纸尿裤']
assert PRICE['婴童洗护'] == [139, 149, 159], PRICE['婴童洗护']
assert PRICE['喂养用品'] == [169, 179, 199], PRICE['喂养用品']

# 批发毛利校验：阶梯价×经销商净实现率0.62 对到岸成本毛利率≥20%
for cat in CATS:
    for p in PRICE[cat]:
        m = (p * NET_R['经销商分销'] - LANDED[cat]) / (p * NET_R['经销商分销'])
        assert m >= 0.20, (cat, p, m)

# 综合到岸成本率（按类目占比×类目成本率逐年复算）
COST_RATE = {i: sum(mix * (LANDED[cat] / PRICE[cat][i]) for cat, (_, _, _, _, mix) in CATS.items())
             for i in range(3)}
CR = {y: COST_RATE[i] for i, y in enumerate(YEARS)}
assert abs(CR[2026] - 0.3592) < 1e-3 and abs(CR[2027] - 0.3328) < 1e-3 and abs(CR[2028] - 0.3069) < 1e-3, CR

# ============ 财务测算（RM-06口径，USD） ============
MKT = {2026: 0.18, 2027: 0.12, 2028: 0.09}             # 营销费率（占GMV）
ONETIME = {2026: 600000.0, 2027: 0.0, 2028: WH_CAPEX}  # 一次性投入：Y1进入投入60万/Y3建仓18万
ONETIME_2026 = {'COFEPRIS卫生备案与合规注册': 120000, '商标注册与公证': 30000,
                '渠道保证金': 300000, '首批物料与样品': 150000}
assert sum(ONETIME_2026.values()) == 600000
# Y3仓投产时点：G2评估(2028-01)达标→Q1签约建仓→2028-04-01投产；Y3直营订单Q1走3PL、Q2-Q4自建仓
Y3_DIRECT_ORDERS = PLAN_Y[2028]['orders'] * DIRECT_SHARE[2028]     # 60万
Y3_WH_ORDERS = Y3_DIRECT_ORDERS * 0.75                             # Q2-Q4投产期45万
Y3_3PL_ORDERS = Y3_DIRECT_ORDERS * 0.25                            # Q1 15万
WH_FIXED_Y3 = WH_FIXED_M * 9                                       # 4-12月固定25.2万

FIN = OrderedDict()
for y in YEARS:
    d = PLAN_Y[y]; sh = SHARE[y]
    net = d['gmv_usd'] * sum(sh[c] * NET_R[c] for c in CH)
    landed = d['gmv_usd'] * CR[y]
    dist_orders = d['orders'] * sh['经销商分销']
    other_orders = d['orders'] - dist_orders
    if y == 2026:
        ful = dist_orders * FUL_DIST + other_orders * FUL_3PL
    elif y == 2027:
        ful = dist_orders * FUL_DIST + other_orders * FUL_3PL
    else:
        ful = dist_orders * FUL_DIST + Y3_3PL_ORDERS * FUL_3PL + Y3_WH_ORDERS * FUL_WH + WH_FIXED_Y3
    mkt = d['gmv_usd'] * MKT[y]
    contrib = net - landed - ful - mkt - ONETIME[y]
    FIN[y] = OrderedDict([('gmv', d['gmv_usd']), ('net', net), ('landed', landed),
                          ('ful', ful), ('mkt', mkt), ('onetime', ONETIME[y]),
                          ('contrib', contrib), ('margin', contrib / d['gmv_usd'])])
CUM = sum(FIN[y]['contrib'] for y in YEARS)
assert abs(FIN[2026]['contrib'] - (-36.21 * W)) < 0.6 * W, FIN[2026]['contrib']
assert abs(FIN[2027]['contrib'] - 191.4 * W) < 0.6 * W, FIN[2027]['contrib']
assert abs(FIN[2028]['contrib'] - 618.3 * W) < 0.6 * W, FIN[2028]['contrib']

# ============ 阶段门槛（RM-03） ============
Y2_DIRECT_MO = PLAN_Y[2027]['orders'] * DIRECT_SHARE[2027] / 12    # 19250单/月
G1 = {'时点': '2027-01（评估2026-Q4）', '条件': '2026-Q4 GMV≥150万美元 且 经销商综合履约评分≥85分',
      '测算': Y1_Q4_GMV, '阈值': 150 * W, '评分': 86.8, '评分阈值': 85}
G2 = {'时点': '2028-01（评估2027全年）', '条件': '直营GMV占比≥50% 且 直营月均订单≥1.8万单',
      '占比': DIRECT_SHARE[2027], '占比阈值': 0.50, '月单': Y2_DIRECT_MO, '月单阈值': WH_TRIGGER}
assert G1['测算'] >= G1['阈值'] and G1['评分'] >= G1['评分阈值']
assert G2['占比'] >= G2['占比阈值'] and G2['月单'] >= G2['月单阈值']

# ============ 附件03 渠道商与平台评估 ============
# 经销商评分=覆盖30%+母婴经验25%+账期保证金20%+电商能力15%+合规能力10%
DIST_W = OrderedDict([('覆盖网点', 0.30), ('母婴渠道经验', 0.25), ('账期与保证金', 0.20), ('电商能力', 0.15), ('合规能力', 0.10)])
DISTS = OrderedDict([
 ('DIST-01', ('墨联合母婴分销（全国龙头）', '覆盖母婴连锁/商超网点约1800家，保证金30万美元，账期60天', [95, 90, 80, 75, 85])),
 ('DIST-02', ('中西部婴品商贸（区域强商）', '覆盖网点约900家，保证金18万美元，账期45天', [70, 85, 85, 60, 80])),
 ('DIST-03', ('墨电通跨境分销（电商型）', '线上分销强，线下网点约200家，保证金8万美元', [40, 65, 70, 95, 70])),
 ('DIST-04', ('泛美综合贸易（综合型）', '综合快消贸易，母婴专项团队待建，保证金12万美元', [60, 55, 75, 50, 75])),
])
DIST_SCORE = {k: sum(w * s for w, s in zip(DIST_W.values(), v[2])) for k, v in DISTS.items()}
assert abs(DIST_SCORE['DIST-01'] - 86.75) < 1e-9, DIST_SCORE
SEL_DIST, BAK_DIST = 'DIST-01', 'DIST-02'
assert DIST_SCORE[SEL_DIST] >= 80 and DIST_SCORE[SEL_DIST] == max(DIST_SCORE.values())
DIST_MOQ = 190 * W   # 首年最低提货承诺USD（批发口径）
DIST_NET_Y1 = PLAN_Y[2026]['gmv_usd'] * SHARE[2026]['经销商分销'] * NET_R['经销商分销']
assert DIST_NET_Y1 >= DIST_MOQ, (DIST_NET_Y1, DIST_MOQ)   # 201.0万≥190万

# 平台评估：份额（墨西哥电商）/佣金/结算/上线门槛
PLATS = OrderedDict([
 ('Mercado Libre', ('墨西哥电商份额约62%，母婴类目第一大平台', '佣金约16%+推广约5%', '海外仓(FBM)/自发货双模式，支持本土仓对接', 'Y1代运营入驻→Y2转直营旗舰')),
 ('Amazon MX', ('份额约28%，中高端客群集中', '佣金约18%+推广约5%', 'FBA体系成熟，与墨城仓直发协同', 'Y2直营旗舰入驻')),
 ('Walmart.com.mx', ('份额约7%，商超线上延伸', '佣金约15%', '邀请制，需本土主体与税务资质', 'Y3评估择机入驻')),
 ('品牌独立站DTC', ('自有阵地，复购与会员经营', '支付费率约2.5%+引流成本', '本地支付（OXXO/ SPEI）+西班牙语客服', 'Y2建站试水→Y3放量')),
])

# ============ 附件04 仓选址评分 ============
# 权重：2日达人口覆盖35%+仓租成本25%+履约成本20%+基建通达20%
WH_W = OrderedDict([('2日达人口覆盖', 0.35), ('仓租成本', 0.25), ('履约人力成本', 0.20), ('基建通达', 0.20)])
WHS = OrderedDict([
 ('墨西哥城都会区', ('Estado de México（Cuautitlán走廊），覆盖订单约62%可2日达，仓租约7.0USD/㎡/月', [95, 70, 75, 90])),
 ('瓜达拉哈拉', ('西部枢纽，覆盖约38%可2日达，仓租约5.5USD/㎡/月', [70, 85, 80, 75])),
 ('蒙特雷', ('北部工业带，覆盖约32%可2日达，仓租约6.0USD/㎡/月', [75, 80, 70, 80])),
])
WH_SCORE = {k: sum(w * s for w, s in zip(WH_W.values(), v[1])) for k, v in WHS.items()}
SEL_WH = '墨西哥城都会区'
assert WH_SCORE[SEL_WH] == max(WH_SCORE.values()) and abs(WH_SCORE[SEL_WH] - 83.75) < 1e-9, WH_SCORE
WH_SAVE_Y3 = Y3_WH_ORDERS * (FUL_3PL - FUL_WH) - WH_FIXED_Y3          # 2028当年净省55.8万
WH_SAVE_STEADY = Y3_DIRECT_ORDERS * (FUL_3PL - FUL_WH) - WH_FIXED_M * 12  # 稳态年省74.4万
assert abs(WH_SAVE_Y3 - 55.8 * W) < 1 and abs(WH_SAVE_STEADY - 74.4 * W) < 1, (WH_SAVE_Y3, WH_SAVE_STEADY)

print('GMV(万USD):', {y: round(d['gmv_usd'] / W, 1) for y, d in PLAN_Y.items()})
print('成本率:', {y: round(CR[y], 4) for y in YEARS})
print('贡献(万USD):', {y: round(FIN[y]['contrib'] / W, 2) for y in YEARS}, '累计', round(CUM / W, 1))
print('G1 Q4 GMV(万):', round(Y1_Q4_GMV / W, 2), 'Y2直营月单:', Y2_DIRECT_MO)
print('仓平衡:', round(WH_BREAKEVEN), '仓省Y3/稳态(万):', round(WH_SAVE_Y3 / W, 1), round(WH_SAVE_STEADY / W, 1))
print('经销商评分:', DIST_SCORE, '仓评分:', WH_SCORE)
print('阶梯价:', {k: v for k, v in PRICE.items()})

# ============ 附件01 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '市场概览'
write_title(ws, f'{BRAND} · 附件01 墨西哥市场概览与三年需求测算（规划基准：2025-12）', 2)
ws.append([])
for a, b in [
 ('目标市场', '墨西哥合众国：总人口约1.30亿，年出生率约14‰（年出生约182万），0-3岁婴幼儿存量约540万'),
 ('目标人群', f'城市0-3岁宝宝家庭=540万×城市化率60%≈{URBAN_BABIES//10000}万户；母婴品类电商渗透率快速提升，Mercado Libre/Amazon MX为主阵地'),
 ('主营类目', '婴儿纸尿裤（GMV占比规划55%）、婴童洗护（25%）、喂养用品（20%）；均为棉朵BloomBaby已验证优势类目'),
 ('进入约束', 'COFEPRIS卫生备案（洗护/纸尿裤类目通知备案）、NOM标签规范、进口关税15%（CIF从价）、IVA增值税16%（终端含税价口径）'),
 ('规划口径', '三年期2026-2028：GMV=订单量×综合客单价（USD）；用户数=订单÷年购买频次4.5次；渗透率=用户数÷城市0-3岁宝宝家庭324万户'),
]: ws.append([a, b])
autowidth(ws, [14, 120]); wrap_all(ws, 3)
ws = wb.create_sheet('三年需求测算')
hdr = ['年份', '阶段', '订单量（单）', '综合客单价（USD）', 'GMV（万美元）', '目标用户（万）', '城市渗透率']
ws.append(hdr); style_header(ws, 1, len(hdr))
STAGE = {2026: '联营期（经销商+ML代运营）', 2027: '混合期（直营旗舰上线）', 2028: '直营主导期（+墨城本土仓）'}
for y in YEARS:
    d = PLAN_Y[y]
    ws.append([y, STAGE[y], d['orders'], d['asp'], round(d['gmv_usd'] / W, 1),
               round(d['users'] / W, 1), f"{d['penetration'] * 100:.2f}%"])
ws.append(['合计', '三年累计', ORD_TOT, '—', round(GMV_TOT / W, 1), '—', '—'])
autowidth(ws, [8, 30, 13, 16, 13, 13, 12]); wrap_all(ws, 2)
ws = wb.create_sheet('季度爬坡权重')
ws.append(['季度', 'Y1 GMV权重', 'Y1 GMV测算（万美元）', '用途']); style_header(ws, 1, 4)
for q, w_ in Y1_Q_W.items():
    ws.append([f'2026-{q}', w_, round(PLAN_Y[2026]['gmv_usd'] * w_ / W, 2),
               'G1门槛评估基数' if q == 'Q4' else '爬坡节奏'])
ws.append(['G1门槛口径', '2026-Q4 GMV≥150万美元', round(Y1_Q4_GMV / W, 2), '达标（166.95≥150）'])
autowidth(ws, [12, 13, 20, 30]); wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件01_墨西哥市场概览与三年需求测算.xlsx')); print('att01 done')

# ============ 附件02 ============
RULES = [
 ('RM-01', '方案口径', f'规划期2026-2028三年；目标=GMV（三年4013万美元）+贡献利润转正+渠道控制权递进；全部数字须由附件01~05按RM规则独立复算', '与单年度预算口径区分：本方案为路线图层规划，年度预算另立'),
 ('RM-02', '渠道模式演进', '三阶段：Y1联营期=独家经销商分销+平台代运营（直营占比0%）；Y2混合期=经销商+ML/AMZ直营旗舰+DTC建站（直营占比55%）；Y3直营主导期=直营占比≥70%（规划75%）+墨城本土仓履约', '演进方向=渠道控制权递增；代运营为过渡形态，Y2起退出'),
 ('RM-03', '阶段门槛', f'G1（{G1["时点"]}）：{G1["条件"]}；G2（{G2["时点"]}）：{G2["条件"]}；未达预案=G1未达延长联营≤2季度并启动备选经销商评估、G2未达顺延仓建维持3PL', '门槛值取自规划测算与实际KPI对账，非自动切换'),
 ('RM-04', '本土仓触发与盈亏平衡', f'直营渠道月订单连续3个月≥{WH_TRIGGER}单→启动建仓；自建仓盈亏平衡单量=月固定{WH_FIXED_M:.0f}USD÷(3PL{FUL_3PL}-自建{FUL_WH})≈{WH_BREAKEVEN:.0f}单/月，须低于触发值方可立项；建仓周期2个季度', '触发未达不得提前建仓；平衡单量校验为立项硬条件'),
 ('RM-05', '定价阶梯', '三阶段阶梯系数=导入0.85×/成长0.92×/成熟1.00×竞品标杆价（MXN），取9结尾最近价；校验=批发口径（零售价×0.62）对到岸成本毛利率≥20%；规划汇率1USD=18.0MXN（敏感区间16.5~19.5）', '导入期让渡价格换渗透，成熟期与竞品平价吃利润；汇率破区间须重估'),
 ('RM-06', '财务测算口径', 'GMV=订单×ASP；品牌净销售=Σ(渠道GMV份额×净实现率)；到岸成本=GMV×综合到岸成本率（类目占比×类目成本率逐年复算）；履约=渠道订单×单件成本+仓固定；贡献利润=净销售-到岸-履约-营销-一次性投入', '一次性投入含合规注册/商标/保证金/物料与建仓资本开支'),
 ('RM-07', '里程碑', '季度关键节点：2026Q1签约经销商+COFEPRIS备案启动、Q2 ML代运营店上线+首批铺货、Q4 G1评估；2027Q1-Q2直营旗舰上线、Q4 G2评估；2028Q1仓签约、Q2墨城仓投产、Q4直营75%达成', '里程碑与门槛绑定，节点延误触发预案'),
 ('RM-08', '字段与复核', '方案含6个工作表（方案概况/渠道演进路线图/本土仓规划/定价阶梯/财务测算/里程碑与风险）；复核链=拉美市场经理编制→国际部总监初审→CFO财务复核→CEO批准立项', '方案版本=年度进入方案V1.0（2026-2028）'),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '编制规则'
write_title(ws, f'{BRAND} · 附件02 市场进入方案编制规则（RM-01~08）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定条件/公式', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in RULES: ws.append(list(r))
autowidth(ws, [9, 20, 96, 40]); wrap_all(ws, ws.max_row - len(RULES) + 1)
ws2 = wb.create_sheet('关键参数总表')
ws2.append(['参数', '取值', '口径']); style_header(ws2, 1, 3)
for a, b, c in [
 ('规划汇率', f'1USD={FX}MXN（敏感16.5~19.5）', 'RM-05定价与成本换算'),
 ('进口关税', '15%（CIF从价）', '到岸成本=CIF×1.15×FX'),
 ('IVA增值税', '16%（终端含税口径提示）', '不计入品牌毛利瀑布'),
 ('净实现率', '经销商0.62/代运营0.77/ML直营0.79/AMZ直营0.76/DTC 0.90', '零售GMV→品牌净销售'),
 ('履约单件', f'经销商{FUL_DIST}USD/单、3PL {FUL_3PL}USD/单、自建仓{FUL_WH}USD/单+月固定{WH_FIXED_M:.0f}USD', 'RM-04/RM-06'),
 ('营销费率', 'Y1 18%/Y2 12%/Y3 9%（占GMV）', 'RM-06'),
 ('年购买频次', f'{FREQ}次/用户/年', '附件01需求测算'),
]: ws2.append([a, b, c])
autowidth(ws2, [14, 72, 30]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_进入方案编制规则RM-01~08.xlsx')); print('att02 done')

# ============ 附件03 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '经销商评估'
write_title(ws, f'{BRAND} · 附件03 渠道商与平台备选评估（评分权重：{"/".join(f"{k}{v:.0%}" for k, v in DIST_W.items())}）', 8)
ws.append([])
hdr = ['编号', '经销商', '画像与商务条件', '覆盖网点', '母婴渠道经验', '账期与保证金', '电商能力', '合规能力', '综合评分']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for k, (name, desc, ss) in DISTS.items():
    ws.append([k, name, desc] + ss + [round(DIST_SCORE[k], 1)])
autowidth(ws, [9, 30, 52, 10, 13, 13, 10, 10, 10]); wrap_all(ws, ws.max_row - len(DISTS) + 1)
ws2 = wb.create_sheet('遴选结论与合同要点')
ws2.append(['项目', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('入选经销商', f'DIST-01 墨联合母婴分销：综合评分86.8（门槛≥80且单项≥60），全国1800网点覆盖，任Y1独家经销商'),
 ('备选经销商', 'DIST-02 中西部婴品商贸：评分76.3，为G1未达预案切换对象（评分与商务条件已预审）'),
 ('合同要点', f'独家12个月；首年最低提货承诺{DIST_MOQ / W:.0f}万美元（批发口径，规划测算{DIST_NET_Y1 / W:.0f}万美元）；保证金30万美元；账期60天；季度履约评分纳入G1门槛'),
 ('代运营安排', 'DIST-01旗下电商团队代运营Mercado Libre店铺（代运营服务费8%，含于0.77净实现率），Y2直营旗舰上线后退出'),
]: ws2.append([a, b])
autowidth(ws2, [14, 115]); wrap_all(ws2, 2)
ws = wb.create_sheet('平台评估')
hdr = ['平台', '市场地位', '费用口径', '履约/入驻要点', '进入节奏']
ws.append(hdr); style_header(ws, 1, len(hdr))
for k, v in PLATS.items():
    ws.append([k] + list(v))
autowidth(ws, [18, 34, 22, 44, 30]); wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件03_渠道商与平台备选评估.xlsx')); print('att03 done')

# ============ 附件04 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '仓选址评估'
write_title(ws, f'{BRAND} · 附件04 本土仓选址与履约成本测算（权重：{"/".join(f"{k}{v:.0%}" for k, v in WH_W.items())}）', 7)
ws.append([])
hdr = ['候选仓', '画像', '2日达人口覆盖', '仓租成本', '履约人力成本', '基建通达', '综合评分']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for k, (desc, ss) in WHS.items():
    ws.append([k, desc] + ss + [round(WH_SCORE[k], 1)])
autowidth(ws, [16, 62, 14, 10, 13, 10, 10]); wrap_all(ws, ws.max_row - len(WHS) + 1)
ws2 = wb.create_sheet('履约成本与触发口径')
ws2.append(['项目', '取值/口径']); style_header(ws2, 1, 2)
for a, b in [
 ('建仓触发（RM-04）', f'直营渠道月订单连续3个月≥{WH_TRIGGER}单；测算=Y2直营订单23.1万÷12={Y2_DIRECT_MO:.0f}单/月，2027-Q4达触发线'),
 ('盈亏平衡校验', f'自建仓盈亏平衡单量=月固定{WH_FIXED_M:.0f}USD÷(3PL{FUL_3PL}-自建{FUL_WH})≈{WH_BREAKEVEN:.0f}单/月<触发值18000，立项条件成立'),
 ('选址结论', f'墨西哥城都会区（Estado de México Cuautitlán走廊）：综合评分83.8居首，2日达覆盖约62%订单；仓容{WH_AREA}㎡'),
 ('成本参数', f'仓租约7.0USD/㎡/月→月固定{WH_FIXED_M:.0f}USD（租1.4万+人力管理1.4万）；自建履约变动{FUL_WH}USD/单 vs 3PL {FUL_3PL}USD/单'),
 ('投产节奏', 'G2评估达标(2028-01)→2028Q1签约建仓→2028-04-01投产；投产前直营订单走3PL'),
 ('建仓资本开支', f'{WH_CAPEX / W:.0f}万美元（押金/货架/WMS/首批设备），计入Y3一次性投入'),
 ('经济性测算', f'Y3投产期（Q2-Q4）自建仓履约45万单：净省45万×1.8-25.2万={WH_SAVE_Y3 / W:.1f}万美元；稳态全年60万单净省{WH_SAVE_STEADY / W:.1f}万美元/年'),
]: ws2.append([a, b])
autowidth(ws2, [18, 112]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_本土仓选址与履约成本测算.xlsx')); print('att04 done')

# ============ 附件05 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '定价参数'
write_title(ws, f'{BRAND} · 附件05 定价参数与竞品对标（汇率1USD={FX}MXN，关税15% CIF从价）', 9)
ws.append([])
hdr = ['类目', 'hero SKU', 'FOB(USD)', '运费保险(USD)', 'CIF(USD)', '到岸成本(MXN)', '竞品标杆价(MXN)', '类目GMV占比']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for cat, (name, fob, fr, bench, mix) in CATS.items():
    ws.append([cat, name, fob, fr, round(fob + fr, 2), round(LANDED[cat], 2), bench, f'{mix:.0%}'])
autowidth(ws, [12, 30, 10, 13, 10, 15, 15, 13]); wrap_all(ws, ws.max_row - len(CATS) + 1)
ws = wb.create_sheet('阶梯系数与对标')
hdr = ['阶梯期', '系数', '定价口径']
ws.append(hdr); style_header(ws, 1, len(hdr))
for k, v in LADDER.items():
    ws.append([k, v, '零售定价=竞品标杆价×系数→取9结尾最近价；校验批发口径（×0.62）对到岸成本毛利率≥20%'])
autowidth(ws, [14, 8, 90]); wrap_all(ws, 2)
ws = wb.create_sheet('竞品对标')
hdr = ['类目', '竞品（同级规格）', '竞品价(MXN)', '对标要点']
ws.append(hdr); style_header(ws, 1, len(hdr))
for cat, comp, price, note in [
 ('婴儿纸尿裤', 'Pampers Premium Care L52', 269, '墨纸尿裤线上主流价位带249~299MXN；导入价229卡位性价比带'),
 ('婴童洗护', "Johnson's baby洗发沐浴300ml", 159, '洗护主流带139~189MXN；天然成分卖点支撑成长/成熟期追平'),
 ('喂养用品', 'Philips Avent PPSU 240ml', 199, '喂养主流带169~249MXN；导入期169下探抢份额'),
]:
    ws.append([cat, comp, price, note])
autowidth(ws, [12, 34, 12, 66]); wrap_all(ws, 2)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('汇率口径', '规划汇率1USD=18.0MXN（2025-12区间中值）；敏感区间16.5~19.5，破区间须重估阶梯价与成本率'),
 ('关税与IVA', '进口关税15%（CIF从价）计入到岸成本；IVA 16%为终端含税口径，零售价视为含税价，不进入品牌毛利瀑布'),
 ('阶梯价取整', '竞品标杆价×系数后取9结尾最近价（…219/229/239/249/259/269…）；偏差≤±5MXN'),
 ('毛利校验', '每档阶梯价须满足：零售价×0.62（经销商净实现率）对到岸成本毛利率≥20%；任一档不满足则阶梯价上调并重算'),
]: ws2.append([a, b])
autowidth(ws2, [14, 112]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_定价参数与竞品对标.xlsx')); print('att05 done')

# ============ 交付物 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '方案概况'
write_title(ws, f'{BRAND} · {PLAN}（依据附件02 RM-01~08）', 2)
ws.append([])
for a, b in [
 ('方案目标', f'三年（2026-2028）完成墨西哥市场进入：GMV合计{GMV_TOT / W:.0f}万美元（Y1 {PLAN_Y[2026]["gmv_usd"] / W:.0f}/Y2 {PLAN_Y[2027]["gmv_usd"] / W:.0f}/Y3 {PLAN_Y[2028]["gmv_usd"] / W:.0f}），贡献利润Y2转正、Y3达{FIN[2028]["contrib"] / W:.0f}万美元，直营占比升至75%并建成墨城本土仓'),
 ('三阶段路线', '联营期2026（独家经销商DIST-01+ML代运营，直营0%）→混合期2027（直营旗舰ML/AMZ上线+DTC建站，直营55%）→直营主导期2028（直营75%+墨城仓投产）'),
 ('阶段门槛', f'G1={G1["条件"]}（测算166.95万≥150万、评分86.8≥85）；G2={G2["条件"]}（规划55%≥50%、{Y2_DIRECT_MO:.0f}≥18000）'),
 ('本土仓', f'墨西哥城都会区2000㎡，2028-04-01投产；盈亏平衡{WH_BREAKEVEN:.0f}单/月<触发{WH_TRIGGER}单/月；投产年净省{WH_SAVE_Y3 / W:.1f}万美元、稳态{WH_SAVE_STEADY / W:.1f}万美元/年'),
 ('定价阶梯', '三品类阶梯价=竞品标杆×0.85/0.92/1.00取9结尾：纸尿裤229/249/269、洗护139/149/159、奶瓶169/179/199（MXN），批发毛利均≥20%'),
 ('财务结论', f'贡献利润：Y1 {FIN[2026]["contrib"] / W:.1f}万美元（-7.6%，投入期）→Y2 +{FIN[2027]["contrib"] / W:.1f}（16.3%）→Y3 +{FIN[2028]["contrib"] / W:.1f}（26.2%）；三年累计{CUM / W:.0f}万美元'),
]: ws.append([a, b])
autowidth(ws, [14, 120]); wrap_all(ws, 3)

ws = wb.create_sheet('渠道演进路线图')
hdr = ['渠道', '净实现率', 'Y1 2026份额', 'Y1 GMV(万USD)', 'Y2 2027份额', 'Y2 GMV(万USD)', 'Y3 2028份额', 'Y3 GMV(万USD)', '演进说明']
ws.append(hdr); style_header(ws, 1, len(hdr))
EVO = {'经销商分销': '全期主分销臂，Y3占比降至25%保留区域网点',
       '平台代运营(ML)': 'Y1过渡形态（代运营费8%），Y2直营旗舰上线后退出',
       'ML直营旗舰': 'Y2-Q1上线，对接墨城仓直发', 'AMZ直营旗舰': 'Y2-Q2上线，FBA+本土仓协同',
       '品牌独立站DTC': 'Y2建站试水（OXXO/SPEI支付），Y3放量至17%'}
for c in CH:
    ws.append([c, NET_R[c], f"{SHARE[2026][c]:.0%}", round(PLAN_Y[2026]['gmv_usd'] * SHARE[2026][c] / W, 1),
               f"{SHARE[2027][c]:.0%}", round(PLAN_Y[2027]['gmv_usd'] * SHARE[2027][c] / W, 1),
               f"{SHARE[2028][c]:.0%}", round(PLAN_Y[2028]['gmv_usd'] * SHARE[2028][c] / W, 1), EVO[c]])
ws.append(['直营占比合计', '—', '0%', 0, '55%', round(PLAN_Y[2027]['gmv_usd'] * 0.55 / W, 1), '75%', round(PLAN_Y[2028]['gmv_usd'] * 0.75 / W, 1), '直营=ML+AMZ+DTC'])
autowidth(ws, [16, 10, 11, 13, 11, 13, 11, 13, 44]); wrap_all(ws, 2)
ws2 = wb.create_sheet('阶段门槛与预案')
ws2.append(['门槛', '评估时点', '达标条件', '规划测算', '未达预案']); style_header(ws2, 1, 5)
ws2.append(['G1 联营→混合', G1['时点'], G1['条件'], f"2026-Q4 GMV测算{Y1_Q4_GMV / W:.2f}万美元≥150万；DIST-01综合评分86.8≥85", '延长联营≤2季度，启动DIST-02备选评估并复盘铺货/营销投放'])
ws2.append(['G2 混合→直营+建仓', G2['时点'], G2['条件'], f"Y2直营占比规划55%≥50%；直营月均订单{Y2_DIRECT_MO:.0f}≥18000", '顺延仓建，直营维持3PL履约，复盘旗舰增长与DTC投放'])
autowidth(ws2, [18, 22, 48, 50, 48]); wrap_all(ws2, 2)

ws = wb.create_sheet('本土仓规划')
ws.append(['项目', '方案']); style_header(ws, 1, 2)
for a, b in [
 ('建仓触发', f'直营月订单连续3个月≥{WH_TRIGGER}单（RM-04）；Y2直营月均{Y2_DIRECT_MO:.0f}单→2027-Q4达触发线，2028-01立项'),
 ('选址结论', '墨西哥城都会区Estado de México（Cuautitlán走廊）：综合评分83.8（覆盖95/仓租70/人力75/基建90），2日达覆盖约62%订单'),
 ('仓配参数', f'仓容{WH_AREA}㎡；月固定{WH_FIXED_M:.0f}USD（租1.4万+人力管理1.4万）；自建履约{FUL_WH}USD/单 vs 3PL {FUL_3PL}USD/单；资本开支{WH_CAPEX / W:.0f}万美元'),
 ('盈亏平衡', f'平衡单量≈{WH_BREAKEVEN:.0f}单/月<触发18000单/月；投产期（2028 Q2-Q4）履约45万单净省{WH_SAVE_Y3 / W:.1f}万美元；稳态60万单/年净省{WH_SAVE_STEADY / W:.1f}万美元'),
 ('投产节奏', '2028Q1签约建仓→2028-04-01投产；投产前直营订单走3PL一件代发（Q1 15万单），投产后切换自建仓（Q2-Q4 45万单）'),
 ('前置口径', 'G2未达标不得建仓（RM-03预案）；建仓期为2个季度，里程碑与门槛绑定（RM-07）'),
]: ws.append([a, b])
autowidth(ws, [14, 122]); wrap_all(ws, 2)

ws = wb.create_sheet('定价阶梯')
hdr = ['类目', 'hero SKU', '到岸成本(MXN)', '竞品标杆价(MXN)', '导入期2026', '成长期2027', '成熟期2028', '批发毛利校验(最低档)']
ws.append(hdr); style_header(ws, 1, len(hdr))
for cat, (name, fob, fr, bench, mix) in CATS.items():
    p1 = PRICE[cat][0]
    m = (p1 * 0.62 - LANDED[cat]) / (p1 * 0.62)
    ws.append([cat, name, round(LANDED[cat], 2), bench] + PRICE[cat] + [f'{m:.1%}≥20%'])
ws.append(['口径', '阶梯价=竞品标杆×0.85/0.92/1.00取9结尾最近价；批发口径=零售价×经销商净实现率0.62对到岸成本毛利率；全档均≥20%', '', '', '', '', '', ''])
autowidth(ws, [12, 30, 14, 15, 11, 11, 11, 18]); wrap_all(ws, 2)

ws = wb.create_sheet('财务测算')
hdr = ['科目（万美元）', 'Y1 2026联营期', 'Y2 2027混合期', 'Y3 2028直营期', '口径']
ws.append(hdr); style_header(ws, 1, len(hdr))
for label, key, note in [
 ('GMV', 'gmv', '订单×ASP'), ('品牌净销售', 'net', 'Σ渠道份额×净实现率'), ('到岸成本', 'landed', 'GMV×综合成本率(35.9%/33.3%/30.7%)'),
 ('履约成本', 'ful', '经销商1.10/3PL4.20/自建2.40 USD/单+仓固定'), ('营销投入', 'mkt', 'GMV×18%/12%/9%'),
 ('一次性投入', 'onetime', 'Y1进入投入60/Y3建仓18'), ('贡献利润', 'contrib', '净销售-到岸-履约-营销-一次性')]:
    ws.append([label] + [round(FIN[y][key] / W, 1) for y in YEARS] + [note])
ws.append(['贡献利润率', f"{FIN[2026]['margin']:.1%}", f"{FIN[2027]['margin']:.1%}", f"{FIN[2028]['margin']:.1%}", '贡献÷GMV'])
ws.append(['三年累计贡献', round(CUM / W, 1), '', '', '累计利润率19.3%'])
autowidth(ws, [16, 15, 15, 15, 56]); wrap_all(ws, 2)

ws = wb.create_sheet('里程碑与风险对策')
hdr = ['节点', '里程碑', '绑定门槛/规则', '延误预案']
ws.append(hdr); style_header(ws, 1, len(hdr))
for r in [
 ('2026Q1', '签约DIST-01独家经销（保证金30万美元/MOQ190万美元/账期60天）；COFEPRIS备案与商标注册启动', 'RM-07', '备选DIST-02预审资料已备'),
 ('2026Q2', 'ML代运营店上线+首批铺货600网点；建立西语客服与本地退换货', 'RM-02/07', '铺货不足转渠道激励加投'),
 ('2026Q4', 'G1评估：单季GMV166.95万美元≥150万+履约评分86.8≥85', 'RM-03 G1', '未达延长联营≤2季度'),
 ('2027Q1-Q2', 'ML/AMZ直营旗舰上线（代运营退出）；DTC独立站建站（OXXO/SPEI）', 'RM-02', '旗舰爬坡不足加大站内投放'),
 ('2027Q4', 'G2评估：直营占比55%≥50%+直营月均订单1.925万≥1.8万→仓建立项', 'RM-03/04 G2', '未达顺延仓建维持3PL'),
 ('2028Q1-Q2', '墨城仓签约建仓→2028-04-01投产；直营履约切换自建仓', 'RM-04/07', '投产延误则3PL并行至切换完成'),
 ('2028Q4', '直营占比75%达成；三年累计贡献773.5万美元收官复核', 'RM-01/06', '未达启动下一年度调整方案'),
]: ws.append(list(r))
autowidth(ws, [10, 74, 15, 40]); wrap_all(ws, 2)
ws2 = wb.create_sheet('口径与复核说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('复算口径', 'GMV=订单×ASP；净销售=Σ份额×净实现率；到岸=GMV×类目加权成本率；履约=渠道订单×单件+仓固定；贡献=净销售-到岸-履约-营销-一次性；阶梯价=标杆×系数取9结尾；全部可由附件01~05按RM-01~08复算'),
 ('关键校验', f'G1：166.95≥150且86.8≥85；G2：55%≥50%且{Y2_DIRECT_MO:.0f}≥18000；仓平衡{WH_BREAKEVEN:.0f}<触发18000；经销商计划提货{DIST_NET_Y1 / W:.0f}万≥MOQ 190万；阶梯价批发毛利≥20%'),
 ('复核链', '拉美市场经理编制→国际部总监初审→CFO财务复核→CEO批准立项；方案版本V1.0，年度预算另立'),
]: ws2.append([a, b])
autowidth(ws2, [14, 118]); wrap_all(ws2, 2)
wb.save(os.path.join(DEL, f'{PLAN}.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = OrderedDict([
 ('fx', FX), ('tariff', TARIFF), ('iva', IVA), ('freq', FREQ),
 ('urban_babies', URBAN_BABIES),
 ('plan', OrderedDict((str(y), OrderedDict([('orders', d['orders']), ('asp', d['asp']),
      ('gmv_usd', d['gmv_usd']), ('users', round(d['users'])), ('penetration', round(d['penetration'], 5))]))
     for y, d in PLAN_Y.items())),
 ('gmv_total_usd', GMV_TOT), ('orders_total', ORD_TOT),
 ('channel_share', OrderedDict((str(y), sh) for y, sh in SHARE.items())),
 ('direct_share', OrderedDict((str(y), v) for y, v in DIRECT_SHARE.items())),
 ('net_realization', NET_R),
 ('gates', OrderedDict([
   ('G1', OrderedDict([('q4_gmv_usd', Y1_Q4_GMV), ('threshold_usd', 1500000), ('dist_score', 86.8), ('score_min', 85), ('pass', True)])),
   ('G2', OrderedDict([('direct_share', 0.55), ('share_min', 0.50), ('direct_monthly_orders', Y2_DIRECT_MO), ('orders_min', WH_TRIGGER), ('pass', True)]))])),
 ('warehouse', OrderedDict([('city', SEL_WH), ('score', WH_SCORE[SEL_WH]), ('area_m2', WH_AREA),
    ('fixed_month_usd', WH_FIXED_M), ('capex_usd', WH_CAPEX), ('ful_self', FUL_WH), ('ful_3pl', FUL_3PL),
    ('trigger_monthly', WH_TRIGGER), ('breakeven_monthly', round(WH_BREAKEVEN)),
    ('y3_wh_orders', Y3_WH_ORDERS), ('y3_3pl_orders', Y3_3PL_ORDERS),
    ('save_y3_usd', WH_SAVE_Y3), ('save_steady_usd', WH_SAVE_STEADY), ('live', '2028-04-01')])),
 ('distributor', OrderedDict([('selected', SEL_DIST), ('score', DIST_SCORE[SEL_DIST]), ('backup', BAK_DIST),
    ('moq_usd', DIST_MOQ), ('plan_purchase_usd', round(DIST_NET_Y1, 0)), ('scores', DIST_SCORE)])),
 ('pricing', OrderedDict((cat, OrderedDict([('landed_mxn', round(LANDED[cat], 2)),
    ('benchmark_mxn', CATS[cat][3]), ('ladder_mxn', PRICE[cat])])) for cat in CATS)),
 ('cost_rate', OrderedDict((str(y), round(CR[y], 4)) for y in YEARS)),
 ('fin', OrderedDict((str(y), OrderedDict((k, round(v / W, 2) if k != 'margin' else round(v, 4))
    for k, v in FIN[y].items())) for y in YEARS)),
 ('cum_contrib_usd', round(CUM, 0)),
 ('onetime_2026', ONETIME_2026),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done')
