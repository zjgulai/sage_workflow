#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037538661338923 配置店铺营销组件（P1 meta_hit=true）
# 场景：棉朵BloomBaby官方商城App「纸尿裤品类页」2026年3·8大促前配置。
#       三组件规则联动：CP-01品类券承接区 / RK-01热销榜单 / ST-01库存紧张标记。
#       与姊妹题T1（首页大促版楼层排期+预算+A/B分流）刻意差异：本题是单品类页
#       三组件SKU级联动口径（券∩榜、紧张标互斥、死区识别、预算勾稽）。
# 数字全部由本脚本重算：覆盖天数/榜单GMV排序/券后毛利率/紧张标判定/预算封顶/核销估算。
import json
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
BASELINE_DATE = '2026-02-26'
SNAPSHOT_DATE = '2026-02-27'      # T-1 数据快照日
PAGE_START = '2026-03-01'        # 页面生效日
PAGE_END = '2026-03-08'          # 页面结束日（3·8大促，8天）
ACT_DAYS = 8
DAILY_UV = 25000
PAGE_UV = DAILY_UV * ACT_DAYS     # 200,000

# ============ 常量：规则阈值（与附件01 CC-01~10 一致） ============
RANK_COVER_MIN = 15.0     # 榜单资格：库存覆盖≥15天
RANK_SALES30_MIN = 200    # 榜单资格：近30天销量≥200件
RANK_TOP_N = 8            # 榜单名额
COUPON_COVER_MIN = 10.0   # 券适用：库存覆盖≥10天
COUPON_MARGIN_MIN = 0.28  # 券适用：券后毛利率≥28%（按满150减20折算）
COUPON_TIER1_OFF = 20     # 满150减20
COUPON_TIER1_MIN = 150
COUPON_TIER2_OFF = 45     # 满300减45
COUPON_TIER2_MIN = 300
ST_COVER_MAX = 10.0       # 紧张标：覆盖<10天（严格小于）
ST_STOCK_MAX = 800        # 紧张标：可售库存≤800件
ST_TAG_NEAR = 200         # ≤200件→「仅剩N件」；>200→「即将售罄」
BUDGET_TOTAL = 150000     # 页面营销预算（元）
CAP_CPN = 0.70            # 券核销预算上限占比
CAP_RANK = 0.20           # 榜单预算上限占比
CAP_ST = 0.05             # 紧张标预算上限占比
CAP_RESERVE_MIN = 0.05    # 预留金下限占比
CLAIM_RATE = 0.04         # 领券率（对页面UV）
REDEEM_RATE = 0.42        # 核销率（对领券张数）
TIER_MIX = {COUPON_TIER1_OFF: 0.60, COUPON_TIER2_OFF: 0.40}  # 券档占比
# 楼层到达率与CTR/CVR假设（附件02）
FLOORS = [
    ('F1', '顶部搜索与品类Tab条', 1.00, '搜索发起率12%', '吸顶高度≤48px，不遮挡券区'),
    ('F2', '品类券承接区（CP-01）', 0.92, '领券按钮CTR基线5.0%', '单列双券卡、按钮热区≥44px'),
    ('F3', '热销榜单区（RK-01）', 0.78, '商品卡CTR基线3.2%', '横滑≤2屏共8个坑位'),
    ('F4', '商品瀑布流（ST-01挂卡）', 1.00, 'SKU卡CTR普通2.8%/紧张标3.6%', '移动端双列网格、紧张标仅卡片右上角角标≤8字'),
    ('F5', '猜你喜欢推荐区', 0.45, '推荐点击率2.1%', '懒加载、单列信息流'),
]
F2_ARR = FLOORS[1][2]
F3_ARR = FLOORS[2][2]
F4_ARR = FLOORS[3][2]
CPN_CTR = 0.05
RANK_CTR = 0.032
SKU_CTR_NORMAL = 0.028
SKU_CTR_STRESS = 0.036
ST_CARD_SHARE = 0.03     # 3个标记SKU合计卡片曝光占瀑布流曝光比例假设
SUGG = {'CP-01': 112000, 'RK-01': 33000, 'ST-01': 5000}  # 市场部预算建议（合计=总预算）
assert sum(SUGG.values()) == BUDGET_TOTAL

# ============ 附件03 SKU主数据 ============
# sku, name, spec, price, cost, daily, stock, transit, eta, sales30, whitelist
SKU_SRC = [
 ('DB-NB01','棉柔纸尿裤NB码','NB',89,52,30,950,0,'',890,'是'),
 ('DB-NB02','夜用纸尿裤NB码','NB',99,58,22,640,0,'',660,'是'),
 ('DB-S01','云柔纸尿裤S码','S',99,58,45,1250,0,'',1320,'是'),
 ('DB-S02','拉拉裤S码','S',109,64,38,620,0,'',1080,'是'),
 ('DB-S03','拉拉裤M码','M',119,70,36,150,0,'',1040,'是'),
 ('DB-M01','超薄纸尿裤M码','M',109,64,52,780,600,'2026-03-02',1580,'是'),
 ('DB-M02','夜用纸尿裤M码','M',119,70,34,520,0,'',980,'是'),
 ('DB-L01','纯棉纸尿裤L码','L',119,70,48,420,350,'2026-02-27',1350,'是'),
 ('DB-L02','拉拉裤L码','L',129,76,40,340,0,'',1150,'是'),
 ('DB-L03','加大码纸尿裤L+','L+',139,82,42,180,0,'',1200,'是'),
 ('DB-XL01','云感纸尿裤XL码','XL',129,76,26,400,0,'',720,'是'),
 ('DB-XL02','夜用纸尿裤XL码','XL',139,82,18,270,0,'',510,'是'),
 ('DB-XXL01','学步纸尿裤XXL码','XXL',149,88,12,190,0,'',350,'是'),
 ('DB-XXL02','拉拉裤XXL码','XXL',159,94,9,130,0,'',260,'是'),
 ('DB-P01','便携装纸尿裤NB','NB便携',69,41,20,300,0,'',560,'是'),
 ('DB-P02','旅行装纸尿裤L','L旅行',79,47,14,160,0,'',400,'是'),
 ('DB-G01','敏感肌纸尿裤M','M敏感',149,92,11,110,220,'2026-03-04',310,'是'),
 ('DB-G02','敏感肌纸尿裤L','L敏感',159,99,7,80,0,'',200,'是'),
 ('DB-G03','敏感肌纸尿裤XL','XL敏感',169,105,6,60,0,'',170,'是'),
 ('DB-T01','学步裤M码','M学步',119,70,24,280,0,'',680,'是'),
 ('DB-T02','学步裤L码','L学步',129,76,19,210,0,'',540,'是'),
 ('DB-B01','畅销走量装M码','M走量',109,64,200,1500,0,'',5600,'是'),
 ('DB-O01','旧款纸尿裤NB清仓','NB旧款',59,35,6,90,0,'',170,'否'),
 ('DB-O02','新生儿试用装','NB试用',19,8,30,500,0,'',850,'否'),
]

def cover_days(stock, daily):
    return round(stock / daily, 1)

def build_skus():
    skus = []
    for sku, name, spec, price, cost, daily, stock, transit, eta, s30, wl in SKU_SRC:
        skus.append(dict(sku=sku, name=name, spec=spec, price=price, cost=cost,
                         daily=daily, stock=stock, transit=transit, eta=eta,
                         sales30=s30, wl=wl, cover=cover_days(stock, daily),
                         gmv30=price * s30))
    return skus

SKUS = build_skus()
WL_SKUS = [s for s in SKUS if s['wl'] == '是']
NON_WL = [s for s in SKUS if s['wl'] == '否']

# ============ 三组件判定 ============
def rank_eligible(s):
    return s['wl'] == '是' and s['cover'] >= RANK_COVER_MIN and s['sales30'] >= RANK_SALES30_MIN

def coupon_margin(s):
    # 按最低档券「满150减20」折算：券后售价=price-20
    return (s['price'] - COUPON_TIER1_OFF - s['cost']) / (s['price'] - COUPON_TIER1_OFF)

def coupon_eligible(s):
    return s['wl'] == '是' and s['cover'] >= COUPON_COVER_MIN and coupon_margin(s) >= COUPON_MARGIN_MIN

def transit_suppresses(s):
    # 在途到货日≤页面生效日 → 紧张标抑制（补货已排期在生效日前到货）
    return bool(s['transit']) and bool(s['eta']) and s['eta'] <= PAGE_START

def st_eligible(s):
    return (s['wl'] == '是' and s['cover'] < ST_COVER_MAX and s['stock'] <= ST_STOCK_MAX
            and not transit_suppresses(s))

def st_tag(s):
    return f"仅剩{s['stock']}件" if s['stock'] <= ST_TAG_NEAR else '即将售罄'

RANK_CAND = sorted([s for s in SKUS if rank_eligible(s)], key=lambda x: (-x['gmv30'], -x['sales30'], x['sku']))
RANK_TOP = RANK_CAND[:RANK_TOP_N]
RANK_REST = RANK_CAND[RANK_TOP_N:]
CPN_SET = [s for s in SKUS if coupon_eligible(s)]
CPN_FAIL = [s for s in SKUS if s['wl'] == '是' and s['cover'] >= COUPON_COVER_MIN and not coupon_eligible(s)]
ST_SET = [s for s in SKUS if st_eligible(s)]
ST_SUPPRESSED = [s for s in SKUS if s['wl'] == '是' and s['cover'] < ST_COVER_MAX and transit_suppresses(s)]
ST_OVERSTOCK = [s for s in SKUS if s['wl'] == '是' and s['cover'] < ST_COVER_MAX and s['stock'] > ST_STOCK_MAX]
DEAD = sorted(set(s['sku'] for s in ST_SUPPRESSED) | set(s['sku'] for s in ST_OVERSTOCK))

for i, s in enumerate(RANK_CAND, 1):
    s['rank'] = i
for s in SKUS:
    s['in_rank'] = s in RANK_TOP
    s['in_cpn'] = s in CPN_SET
    s['in_st'] = s in ST_SET
    s['st_tag'] = st_tag(s) if s['in_st'] else ''
    s['dead'] = s['sku'] in DEAD

# 联动校验
RANK_CPN = [s for s in RANK_TOP if s['in_cpn']]
RANK_NOCPN = [s for s in RANK_TOP if not s['in_cpn']]
assert [s['sku'] for s in RANK_TOP] == ['DB-M01','DB-S01','DB-S02','DB-M02','DB-XL01','DB-NB01','DB-XL02','DB-NB02']
assert [s['sku'] for s in RANK_REST] == ['DB-XXL01','DB-P01']
assert len(CPN_SET) == 12 and len(ST_SET) == 3 and DEAD == ['DB-B01','DB-L01']
assert len(RANK_CPN) == 5 and [s['sku'] for s in RANK_NOCPN] == ['DB-S01','DB-NB01','DB-NB02']
assert all(not (s['in_st'] and (s['in_cpn'] or s['in_rank'])) for s in SKUS)

# ============ 预算校验（CC-08） ============
CAP_ABS = {'CP-01': BUDGET_TOTAL * CAP_CPN, 'RK-01': BUDGET_TOTAL * CAP_RANK,
           'ST-01': BUDGET_TOTAL * CAP_ST}
BUDGET = {}
for k, sugg in SUGG.items():
    final = min(sugg, CAP_ABS[k])
    BUDGET[k] = {'sugg': sugg, 'final': final, 'cap': CAP_ABS[k], 'released': sugg - final}
ALLOCATED = sum(v['final'] for v in BUDGET.values())
RESERVE = BUDGET_TOTAL - ALLOCATED
assert ALLOCATED == 140000 and RESERVE == 10000 and RESERVE >= BUDGET_TOTAL * CAP_RESERVE_MIN
assert BUDGET['CP-01']['released'] == 7000 and BUDGET['RK-01']['released'] == 3000 and BUDGET['ST-01']['released'] == 0

# ============ 券核销估算（附件04口径） ============
COUPON_ISSUE = int(PAGE_UV * CLAIM_RATE)          # 8,000 张
COUPON_REDEEM = int(COUPON_ISSUE * REDEEM_RATE)   # 3,360 张
AVG_FACE = round(sum(off * TIER_MIX[off] for off in TIER_MIX), 2)  # 30.0 元
COUPON_COST = COUPON_REDEEM * AVG_FACE            # 100,800 元
COUPON_UTIL = COUPON_COST / BUDGET['CP-01']['final']
assert (COUPON_ISSUE, COUPON_REDEEM, AVG_FACE, COUPON_COST) == (8000, 3360, 30.0, 100800)
assert COUPON_COST <= BUDGET['CP-01']['final']

# ============ 曝光与点击估算 ============
def ic(x):
    return int(round(x))

F2_EXPO = ic(PAGE_UV * F2_ARR)                     # 184,000
F3_EXPO = ic(PAGE_UV * F3_ARR)                     # 156,000
CPN_CLICKS = ic(F2_EXPO * CPN_CTR)                 # 9,200
RANK_CLICKS = ic(F3_EXPO * RANK_CTR)               # 4,992
ST_CARD_EXPO = ic(PAGE_UV * F4_ARR * ST_CARD_SHARE)  # 6,000
ST_CLICKS = ic(ST_CARD_EXPO * SKU_CTR_STRESS)      # 216
ST_CLICKS_NORMAL = ic(ST_CARD_EXPO * SKU_CTR_NORMAL)  # 168
ST_UPLIFT = ST_CLICKS - ST_CLICKS_NORMAL           # 48
assert (F2_EXPO, F3_EXPO, CPN_CLICKS, RANK_CLICKS, ST_CARD_EXPO, ST_CLICKS, ST_UPLIFT) == (184000, 156000, 9200, 4992, 6000, 216, 48)

# ============ 附件01 三组件配置规则 ============
def build_a1():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '规则总览'
    rows = [
     ('CC-01','组件类型与投放楼层','组件类型白名单3类：CP-01品类券承接区（F2楼层）/RK-01热销榜单（F3楼层）/ST-01库存紧张标记（F4瀑布流SKU卡）；不得新增类型','3类组件，投放楼层固定','全部组件'),
     ('CC-02','SKU池基线','三组件共用同一「品类在售白名单SKU」快照（基准日2026-02-26、T-1快照2026-02-27）；白名单=否的SKU不进入任何组件','白名单=是为前提','全部组件'),
     ('CC-03','库存覆盖口径','库存覆盖天数=可售库存÷日均销量（保留1位小数；在途库存不计入覆盖天数）','覆盖天数=可售库存÷日均销量','全部SKU判定'),
     ('CC-04','榜单规则','「近30天GMV热销榜」TOP8；资格=白名单∩覆盖≥15天∩近30天销量≥200件；排序=近30天GMV（=近30天销量×售价）降序，并列按销量降序、SKU编码升序；超出名额按顺位递补','TOP8；门槛15天/200件','RK-01榜单SKU'),
     ('CC-05','券规则','品类券双档「满150减20」「满300减45」；SKU适用=白名单∩覆盖≥10天∩券后毛利率≥28%（按最低档满150减20折算：(售价-20-成本)÷(售价-20)）；每人每档限领1张；同一订单仅核销1张券、取满足门槛的最高面值档；有效期2026-03-01~03-08','三重判定；毛利率口径28%','CP-01券适用SKU'),
     ('CC-06','紧张标记规则','SKU卡打标条件=白名单∩覆盖<10天∩可售库存≤800件∩无有效在途（在途>0且预计到货日≤页面生效日2026-03-01时抑制打标）；文案分级：可售库存≤200件→「仅剩N件」，200<库存≤800件→「即将售罄」；每日10:00快照刷新，售罄或到货自动撤标','覆盖<10天；库存≤800件；在途抑制','ST-01标记SKU'),
     ('CC-07','三组件联动口径','①覆盖<10天的SKU自动退出券适用与榜单（分档互斥）；②紧张标SKU不得出现在券适用与榜单结果中；③同一SKU卡片最多1个营销角标；④榜单TOP8中未进券适用的SKU榜单卡只展示「热销」标、不展示券标','分档互斥+角标唯一','三组件交叉SKU'),
     ('CC-08','页面预算上限','页面营销预算150,000元；组件预算上限：券核销≤105,000元(70%)、榜单≤30,000元(20%)、紧张标≤7,500元(5%)；剩余≥7,500元(5%)为页面预留金；超上限按上限封顶，释放部分计入预留金','上限70%/20%/5%；预留≥5%','全部组件预算'),
     ('CC-09','展示与频控','移动端优先：页面单列瀑布流双列网格、F1吸顶≤48px；榜单横滑≤2屏共8坑；紧张标仅SKU卡右上角角标文案≤8字；券组件每会话曝光≤1次、领券按钮CTR基线5.0%；榜单商品卡CTR基线3.2%；SKU卡CTR普通2.8%/紧张标3.6%','频控与CTR假设见左','全部组件'),
     ('CC-10','输出要求','交付xlsx须含：决策总表、组件配置明细（每组件一行：组件ID/类型/投放楼层/生效窗口/目标人群/展示规则/适用SKU数/预算/CTR假设/规则引用）、SKU三组件归属表（每SKU覆盖天数/券判定/榜单名次/紧张标文案/最终归属）、预算与核销勾稽、校验说明、口径说明','输出结构见左','交付物'),
    ]
    write_table(ws, '附件01-1 品类页三组件配置规则（CC-01~10）', ['规则编号','规则主题','权威口径','阈值/约束','适用范围'], rows, [10,20,86,30,16])
    ws = wb.create_sheet('分档与阈值速查')
    rows = [
     ('覆盖≥15天','榜单候选（再经近30天销量≥200件与GMV排序取TOP8）','同时满足券适用条件时可兼具券适用资格'),
     ('10≤覆盖<15天','仅券候选，不进榜单','券适用仍须过券后毛利率≥28%判定'),
     ('覆盖<10天','紧张标候选，不进券不进榜','须再过库存≤800件与在途抑制两道闸'),
     ('覆盖<10天且被抑制/超库存','死区SKU：无任何组件承接','L01在途到货生效日前、B01库存>800件'),
     ('券后毛利率','(售价-20-成本)÷(售价-20)≥28%','按最低档满150减20折算；高档券为订单级凑单优惠'),
     ('紧张标文案','库存≤200件→「仅剩N件」；200<库存≤800件→「即将售罄」','N=可售库存件数'),
     ('在途抑制','在途>0且预计到货日≤2026-03-01→不打紧张标','到货日晚于生效日不抑制'),
    ]
    write_table(ws, '附件01-2 分档口径与阈值速查', ['分档/阈值','口径','说明'], rows, [20,70,70])
    save_wb(wb, os.path.join(ATT, '附件01_品类页三组件配置规则.xlsx'))

# ============ 附件02 品类页结构与预算 ============
def build_a2():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '楼层结构'
    rows = []
    for fid, name, arr, metric, mob in FLOORS:
        rows.append((fid, name, f'{arr*100:.0f}%', metric, mob))
    write_table(ws, '附件02-1 纸尿裤品类页楼层/模块清单（移动端优先）',
                ['楼层','模块/组件','到达率假设','转化目标/CTR·CVR假设','移动端约束'], rows, [8,26,12,40,52])
    ws = wb.create_sheet('活动方案')
    rows = [
     ('活动名称','2026年3·8大促（妇女节）纸尿裤品类页专项'),
     ('页面生效窗口','2026-03-01~2026-03-08（共8天）'),
     ('数据基准','基准日2026-02-26；SKU快照日2026-02-27（T-1）'),
     ('页面日均UV','25,000（活动期UV=25,000×8=200,000）'),
     ('页面营销预算','150,000元（券核销+榜单组件+紧张标组件+预留金）'),
     ('组件范围','CP-01品类券承接区/RK-01热销榜单/ST-01库存紧张标记，规则见附件01 CC-01~10'),
     ('券政策','双档「满150减20」「满300减45」；每人每档限领1张；有效期2026-03-01~03-08；核销假设见附件04'),
     ('配置边界','本题只配置品类页三组件及其SKU级联动；不做全站楼层排期、不做首页大促版、不做A/B分流'),
    ]
    write_table(ws, '附件02-2 活动方案与页面预算', ['项目','内容'], rows, [18,110])
    ws = wb.create_sheet('预算建议')
    rows = [('CP-01','品类券承接区','券核销预算',SUGG['CP-01']),
            ('RK-01','热销榜单','榜单组件预算',SUGG['RK-01']),
            ('ST-01','库存紧张标记','紧张标组件预算',SUGG['ST-01']),
            ('合计','—','—',BUDGET_TOTAL)]
    write_table(ws, '附件02-3 市场部预算建议（合计150,000元，须按CC-08校验）',
                ['组件','组件类型','预算口径','建议预算(元)'], rows, [10,16,18,16])
    ws = wb.create_sheet('曝光点击假设')
    rows = []
    for fid, name, arr, metric, mob in FLOORS:
        expo = ic(PAGE_UV * arr)
        clicks = ic(expo * CPN_CTR) if fid == 'F2' else (ic(expo * RANK_CTR) if fid == 'F3' else '—')
        rows.append((fid, name, expo, metric, clicks, mob))
    write_table(ws, '附件02-4 楼层曝光与点击估算口径',
                ['楼层','模块','曝光UV（=页面UV×到达率）','CTR/CVR假设','预估点击/说明','移动端约束'],
                rows, [8,26,20,40,22,52])
    save_wb(wb, os.path.join(ATT, '附件02_品类页结构与预算.xlsx'))

# ============ 附件03 品类在售SKU数据 ============
def build_a3():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'SKU主数据'
    rows = [(s['sku'], s['name'], s['spec'], s['price'], s['cost'], s['daily'], s['stock'],
             s['transit'], s['eta'] if s['eta'] else '—', s['sales30'], s['wl'], s['cover'], s['gmv30'])
            for s in SKUS]
    write_table(ws, '附件03-1 纸尿裤品类在售SKU数据（快照日2026-02-27）',
                ['SKU编码','商品名称','规格','售价(元)','单位成本(元)','日均销量(件)','可售库存(件)',
                 '在途库存(件)','预计到货日','近30天销量(件)','白名单','库存覆盖天数','近30天GMV(元)'],
                rows, [12,26,10,10,12,12,12,12,14,14,9,14,16])
    fmt_cover_col(ws, 12)
    ws = wb.create_sheet('数据口径')
    rows = [
     ('库存覆盖天数','可售库存÷日均销量，保留1位小数；在途库存不计入','CC-03口径'),
     ('近30天GMV','近30天销量×售价，用于榜单排序','CC-04排序键'),
     ('白名单','是=品类在售可参与组件配置；否=清仓/试用装不进入任何组件','CC-02口径'),
     ('在途与到货','在途库存>0时须给预计到货日；到货日≤2026-03-01抑制紧张标','CC-06口径'),
     ('快照时点','2026-02-27（T-1）；配置生效2026-03-01~03-08','附件02活动方案'),
     ('SKU池规模','24个SKU：白名单=是22个、否2个（DB-O01清仓/DB-O02试用装）','—'),
    ]
    write_table(ws, '附件03-2 SKU数据口径', ['字段/主题','口径','规则引用'], rows, [18,80,14])
    save_wb(wb, os.path.join(ATT, '附件03_品类在售SKU数据.xlsx'))

# ============ 附件04 券政策与核销假设 ============
def build_a4():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '券档位'
    rows = [
     ('券档一','满150减20','门槛150元','面值20元','SKU级毛利校验按本档折算','占比60%'),
     ('券档二','满300减45','门槛300元','面值45元','订单级凑单优惠，SKU级不单独校验','占比40%'),
     ('发放规则','每人每档限领1张','—','—','同一订单仅核销1张券、取满足门槛的最高面值档','—'),
     ('有效期','2026-03-01~2026-03-08','—','—','与页面生效窗口一致','—'),
     ('适用范围','白名单∩覆盖≥10天∩券后毛利率≥28%的SKU','—','—','判定结果见交付物SKU三组件归属表','12个SKU'),
    ]
    write_table(ws, '附件04-1 品类券档位与发放规则', ['券档/规则','券面','门槛','面值','口径','备注'], rows, [16,22,14,10,56,16])
    ws = wb.create_sheet('核销假设')
    rows = [
     ('页面活动期UV','25,000×8=200,000','UV','日均UV×活动天数'),
     ('券区到达率','92%','—','F2楼层到达率（附件02）'),
     ('领券率','4.0%','—','对页面UV；领券量=200,000×4%=8,000张'),
     ('核销率','42.0%','—','对领券张数；核销量=8,000×42%=3,360张'),
     ('平均面值','30.0元','元','60%×20+40%×45=30.0'),
     ('预计核销成本','100,800元','元','3,360张×30.0元；须≤券预算上限105,000元'),
     ('券预算上限','105,000元','元','页面预算150,000×70%（CC-08）'),
    ]
    write_table(ws, '附件04-2 券核销成本估算假设', ['参数','数值','单位','口径'], rows, [18,44,8,66])
    ws = wb.create_sheet('频控与人群')
    rows = [
     ('目标人群','品类页全量访问用户（新客+老客）','无额外人群包限制','CC-09'),
     ('频控','券组件每会话曝光≤1次；领券按钮CTR基线5.0%','曝光184,000次×5%=9,200次点击','CC-09'),
     ('券后监控','核销成本超券预算上限105,000元即熔断加券','利用率96.0%水位较高','CC-08'),
    ]
    write_table(ws, '附件04-3 券组件频控与人群', ['主题','规则','数值/说明','规则引用'], rows, [16,52,44,10])
    ws = wb.create_sheet('数据口径')
    rows = [
     ('领券率口径','对页面UV（200,000），非对券区曝光','8,000张=200,000×4%'),
     ('核销率口径','对领券张数','3,360张=8,000×42%'),
     ('平均面值口径','按券档占比加权','0.6×20+0.4×45=30.0元'),
     ('高档券口径','满300减45为订单级凑单优惠，SKU级毛利校验按最低档满150减20执行','CC-05'),
    ]
    write_table(ws, '附件04-4 券核销数据口径', ['主题','口径','说明'], rows, [18,80,50])
    save_wb(wb, os.path.join(ATT, '附件04_券政策与核销假设.xlsx'))

# ============ 附件05 库存与到货计划 ============
def build_a5():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '到货计划'
    transit_skus = [s for s in SKUS if s['transit']]
    rows = [(s['sku'], s['name'], s['transit'], s['eta'], s['cover'], s['stock'],
             '抑制紧张标' if transit_suppresses(s) else '不影响组件判定',
             '到货日≤2026-03-01→抑制' if transit_suppresses(s) else ('到货日晚于生效日→不抑制' if s['transit'] else '—'))
            for s in transit_skus]
    write_table(ws, '附件05-1 在途库存与预计到货日（仅列在途>0的SKU）',
                ['SKU编码','商品名称','在途库存(件)','预计到货日','当前覆盖天数','可售库存(件)','对紧张标影响','判定说明'],
                rows, [12,26,14,14,14,14,18,40])
    fmt_cover_col(ws, 5)
    ws = wb.create_sheet('紧张标口径')
    rows = [
     ('打标条件','白名单=是 ∩ 覆盖<10天 ∩ 可售库存≤800件 ∩ 无有效在途','四条件同时满足','CC-06'),
     ('在途抑制','在途>0且预计到货日≤2026-03-01→不打标','补货已排期在生效日前到货','CC-06'),
     ('文案分级','可售库存≤200件→「仅剩N件」；200<库存≤800件→「即将售罄」','N=可售库存件数','CC-06/CC-09'),
     ('刷新机制','每日10:00快照刷新；SKU售罄或到货自动撤标','标记动态，不落库为静态配置','CC-06'),
     ('死区说明','覆盖<10天但被抑制或库存>800件的SKU无任何组件承接','本题为DB-L01与DB-B01','CC-07'),
    ]
    write_table(ws, '附件05-2 库存紧张标记判定口径', ['主题','口径','说明','规则引用'], rows, [16,66,44,10])
    ws = wb.create_sheet('补货提示')
    rows = [
     ('DB-L01','在途350件预计2026-02-27到货','覆盖8.8天/库存420件；到货日≤生效日→抑制紧张标，列入死区'),
     ('DB-M01','在途600件预计2026-03-02到货','覆盖15.0天→榜单+券适用；在途不影响其组件资格'),
     ('DB-G01','在途220件预计2026-03-04到货','覆盖10.0天→券适用；在途不影响其组件资格'),
     ('DB-B01','无在途','覆盖7.5天/库存1500件>800件→不打紧张标，列入死区；走量款需关注断货风险'),
    ]
    write_table(ws, '附件05-3 重点SKU补货提示', ['SKU编码','补货事实','对组件判定的影响'], rows, [12,44,86])
    save_wb(wb, os.path.join(ATT, '附件05_库存与到货计划.xlsx'))

# ============ 工具函数 ============
def write_table(ws, title, headers, rows, widths):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(headers))
    for r, row in enumerate(rows, 3):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'

def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))

def fmt_cover_col(ws, col):
    # 覆盖天数列统一显示1位小数（10→10.0）
    for r in range(3, ws.max_row + 1):
        c = ws.cell(row=r, column=col)
        if isinstance(c.value, (int, float)):
            c.number_format = '0.0'

build_a1(); build_a2(); build_a3(); build_a4(); build_a5()

# ============ 交付物 ============
def build_deliverable():
    wb = openpyxl.Workbook()
    # Sheet1 决策总表
    ws = wb.active; ws.title = '决策总表'
    rows = [
     ('组件实例','CP-01品类券承接区',1,'F2楼层；双档券；适用SKU12个；券预算105,000元'),
     ('组件实例','RK-01热销榜单',1,'F3楼层；TOP8；榜单预算30,000元'),
     ('组件实例','ST-01库存紧张标记',1,'F4瀑布流SKU卡；标记SKU3个；紧张标预算5,000元'),
     ('SKU分档','白名单SKU',len(WL_SKUS),'24个池内SKU中白名单=是22个、否2个'),
     ('SKU分档','榜单TOP8',len(RANK_TOP),'候选10个按近30天GMV降序取前8；顺位9=DB-XXL01、10=DB-P01'),
     ('SKU分档','券适用',len(CPN_SET),'覆盖≥10天∩券后毛利率≥28%；剔除5个低毛利SKU'),
     ('SKU分档','紧张标记',len(ST_SET),'覆盖<10天∩库存≤800件∩无生效前到货'),
     ('SKU分档','死区SKU',len(DEAD),'DB-L01在途抑制+DB-B01库存超上限；无组件承接'),
     ('联动校验','榜∩券',len(RANK_CPN),'TOP8中5个SKU兼具券适用；S01/NB01/NB02不配券'),
     ('联动校验','紧张标互斥','0冲突','紧张标3个SKU与券、榜互斥（覆盖<10天分档排除）'),
     ('预算勾稽','建议合计→最终分配',f'{BUDGET_TOTAL:,}→{ALLOCATED:,}元','券112,000→105,000封顶、榜单33,000→30,000封顶、紧张标5,000达标'),
     ('预算勾稽','预留金',f'{RESERVE:,}元',f'≥下限{int(BUDGET_TOTAL*CAP_RESERVE_MIN):,}元(5%)；释放10,000计入预留'),
     ('券核销','估算成本',f'{COUPON_COST:,}元',f'UV{PAGE_UV:,}×领券率4%={COUPON_ISSUE:,}张×核销率42%={COUPON_REDEEM:,}张×均值{AVG_FACE}元；利用率{COUPON_UTIL*100:.1f}%'),
    ]
    write_table(ws, '决策总表｜纸尿裤品类页三组件配置（2026-03-01~03-08）', ['主题','指标','结果','说明'], rows, [14,22,16,92])
    # Sheet2 组件配置明细
    ws = wb.create_sheet('组件配置明细')
    comp_rows = [
     ('CP-01-01','CP-01','F2品类券承接区','2026-03-01~03-08','品类页全量访问用户',
      '双档券「满150减20/满300减45」；每人每档限领1张；同订单仅核销最优一档；每会话曝光≤1次',
      len(CPN_SET), BUDGET['CP-01']['final'], '领券按钮CTR基线5.0%（曝光184,000→点击9,200）', 'CC-01/02/05/07/08/09'),
     ('RK-01-01','RK-01','F3热销榜单区','2026-03-01~03-08','品类页全量访问用户',
      '「近30天GMV热销榜」TOP8；横滑≤2屏8坑；未进券适用SKU只展示热销标',
      len(RANK_TOP), BUDGET['RK-01']['final'], '商品卡CTR基线3.2%（曝光156,000→点击4,992）', 'CC-01/04/07/08/09'),
     ('ST-01-01','ST-01','F4瀑布流SKU卡','2026-03-01~03-08（每日10:00快照）','品类页全量访问用户',
      '覆盖<10天∩库存≤800件∩无生效前到货打标；「仅剩N件」(≤200)/「即将售罄」(>200)；卡片右上角≤8字',
      len(ST_SET), BUDGET['ST-01']['final'], '标记卡CTR3.6% vs 普通2.8%（+0.8pp，预估+48次点击）', 'CC-01/03/06/07/08/09'),
    ]
    write_table(ws, '组件配置明细｜CC-10输出结构',
                ['组件实例','组件类型','投放楼层','生效窗口','目标人群','展示规则','适用SKU数','预算(元)','CTR假设','规则引用'],
                comp_rows, [12,10,18,26,18,72,10,11,44,26])
    # Sheet3 SKU三组件归属表
    ws = wb.create_sheet('SKU三组件归属表')
    rows = []
    for s in sorted(SKUS, key=lambda x: x['sku']):
        cpn_note = '适用' if s['in_cpn'] else ('剔除：券后毛利率<28%' if s['sku'] in [c['sku'] for c in CPN_FAIL] else ('—：覆盖<10天' if s['cover'] < COUPON_COVER_MIN else '—：白名单=否'))
        rank_note = f"TOP8·第{s['rank']}名" if s['in_rank'] else (f"候选第{s['rank']}名" if s.get('rank') else '—：资格不符')
        st_note = s['st_tag'] if s['in_st'] else ('抑制：在途到货生效日前' if s['sku'] in [x['sku'] for x in ST_SUPPRESSED] else ('不打标：库存>800件' if s['sku'] in [x['sku'] for x in ST_OVERSTOCK] else '—'))
        if s['in_st']:
            final_note = '紧张标'
        elif s['in_rank'] and s['in_cpn']:
            final_note = '榜+券'
        elif s['in_rank']:
            final_note = '榜'
        elif s['in_cpn']:
            final_note = '券'
        elif s['dead']:
            final_note = '死区'
        elif s.get('rank'):
            final_note = '榜候选顺位'
        elif s['wl'] == '否':
            final_note = '白名单=否'
        else:
            final_note = '无组件'
        rows.append((s['sku'], s['name'], s['spec'], s['cover'],
                     '是' if s['wl']=='是' else '否', f"{coupon_margin(s)*100:.1f}%" if s['cover']>=COUPON_COVER_MIN and s['wl']=='是' else '—',
                     cpn_note, rank_note, st_note, final_note))
    write_table(ws, 'SKU三组件归属表｜24个池内SKU逐行判定',
                ['SKU编码','商品名称','规格','覆盖天数','白名单','券后毛利率(减20口径)','券适用判定','榜单名次','紧张标记','最终归属'],
                rows, [12,26,10,10,9,16,30,16,24,12])
    fmt_cover_col(ws, 4)
    # Sheet4 预算与核销勾稽
    ws = wb.create_sheet('预算与核销勾稽')
    rows = [('页面营销预算','150,000','元','附件02活动方案'),
            ('券核销预算建议','112,000','元','市场部建议；上限105,000(70%)→封顶，释放7,000'),
            ('榜单组件预算建议','33,000','元','市场部建议；上限30,000(20%)→封顶，释放3,000'),
            ('紧张标组件预算建议','5,000','元','市场部建议；上限7,500(5%)→达标'),
            ('最终分配合计','140,000','元','105,000+30,000+5,000'),
            ('预留金','10,000','元','150,000-140,000；≥下限7,500(5%)'),
            ('页面UV（活动期）','200,000','UV','25,000/天×8天'),
            ('领券量','8,000','张','200,000×领券率4%'),
            ('核销量','3,360','张','8,000×核销率42%'),
            ('平均券面值','30.0','元','0.6×20+0.4×45'),
            ('券核销成本估算','100,800','元','3,360×30.0；≤券预算105,000'),
            ('券预算利用率','96.0%','%','100,800÷105,000'),
            ('榜单预估点击','4,992','次','曝光156,000×CTR3.2%'),
            ('券区领券点击','9,200','次','曝光184,000×CTR5.0%'),
            ('紧张标预估点击','216','次','标记卡曝光6,000×CTR3.6%；较普通口径168次+48次')]
    write_table(ws, '预算与核销勾稽｜CC-08+附件04', ['项目','数值','单位','口径/来源'], rows, [26,14,8,76])
    # Sheet5 校验说明
    ws = wb.create_sheet('校验说明')
    checks = [
     ['CC-01组件类型','3类组件齐全（CP-01/RK-01/ST-01），无新增类型，投放楼层F2/F3/F4与附件02一致', '通过'],
     ['CC-02 SKU池基线','三组件共用快照日2026-02-27的白名单SKU池；白名单=否的DB-O01/DB-O02未进入任何组件', '通过'],
     ['CC-03覆盖口径','覆盖天数=可售库存÷日均销量；榜单门槛15天、券门槛10天、紧张标<10天全部按此口径', '通过'],
     ['CC-04榜单','候选10个→TOP8：M01/S01/S02/M02/XL01/NB01/XL02/NB02；顺位9=XXL01、10=P01', '通过'],
     ['CC-05券适用','12个SKU适用；5个cover≥10天SKU因券后毛利率<28%剔除（NB01/NB02/S01/P01/P02）', '通过'],
     ['CC-06紧张标','3个SKU打标（S03仅剩150件/L03仅剩180件/L02即将售罄）；L01在途到货02-27抑制、B01库存1500>800不打标', '通过'],
     ['CC-07联动','榜∩券=5个；TOP8中S01/NB01/NB02不配券；紧张标与券/榜互斥；死区2个（L01/B01）', '通过'],
     ['CC-08预算','建议112,000/33,000/5,000=150,000；券封顶105,000释放7,000、榜单封顶30,000释放3,000；最终140,000+预留10,000=150,000', '通过（2项封顶）'],
     ['CC-09展示频控','榜单TOP8横滑≤2屏8坑；紧张标角标≤8字每日10:00快照；券每会话曝光≤1次；移动端双列瀑布流', '通过'],
     ['CC-10输出结构','交付xlsx含决策总表/组件配置明细/SKU三组件归属表/预算与核销勾稽/校验说明/口径说明六表', '通过'],
    ]
    write_table(ws, '规则校验结果一览（CC-01~10）', ['规则','校验内容','结果'], checks, [12,100,16])
    # Sheet6 口径说明
    ws = wb.create_sheet('口径说明')
    rows = [
     ('页面窗口','纸尿裤品类页生效2026-03-01~03-08共8天；快照日2026-02-27；基准日2026-02-26'),
     ('SKU池口径','24个池内SKU中白名单=是22个；DB-O01清仓/DB-O02试用装不进入任何组件'),
     ('覆盖天数','可售库存÷日均销量（不含在途）；榜≥15天/券≥10天/紧张标<10天'),
     ('券口径','双档满150减20(60%)/满300减45(40%)；SKU适用按最低档减20折算毛利率≥28%；每人每档限领1张、同订单取最优一档'),
     ('紧张标口径','覆盖<10天∩库存≤800件∩到货日>2026-03-01或无在途；文案≤200件「仅剩N件」/>200件「即将售罄」'),
     ('联动口径','覆盖<10天自动退出券与榜；紧张标SKU与券/榜互斥；同SKU卡最多1个营销角标'),
     ('预算口径','页面预算150,000元；券≤70%/榜单≤20%/紧张标≤5%/预留≥5%；超限封顶释放计入预留金'),
     ('核销口径','UV200,000×领券率4%=8,000张×核销率42%=3,360张×平均面值30元=100,800元'),
     ('边界声明','本方案只配置品类页三组件SKU级联动；不做全站楼层排期、不做首页大促版、不做A/B分流'),
    ]
    write_table(ws, '口径说明', ['项目','口径声明'], rows, [16,110])
    save_wb(wb, os.path.join(DEL, '纸尿裤品类页三组件配置方案.xlsx'))

build_deliverable()

# ============ stats.json ============
stats = {
 'meta': {'tid': '7709037538661338923', 'baseline_date': BASELINE_DATE, 'snapshot_date': SNAPSHOT_DATE,
          'page_window': f'{PAGE_START}~{PAGE_END}', 'page_uv': PAGE_UV,
          'scenario': '品类页三组件规则联动：CP-01券/RK-01榜单/ST-01紧张标',
          'differentiation': '单品类页SKU级联动口径；非全站楼层排期、非首页大促版、无A/B分流'},
 'sku_pool': {'total': len(SKUS), 'whitelist_yes': len(WL_SKUS), 'whitelist_no': [s['sku'] for s in NON_WL],
              'cover_bands': {'ge15': sum(1 for s in WL_SKUS if s['cover'] >= RANK_COVER_MIN),
                              'b10_15': sum(1 for s in WL_SKUS if COUPON_COVER_MIN <= s['cover'] < RANK_COVER_MIN),
                              'lt10': sum(1 for s in WL_SKUS if s['cover'] < COUPON_COVER_MIN)}},
 'ranking': {'candidates': len(RANK_CAND), 'top8': [s['sku'] for s in RANK_TOP],
             'reserve': [(s['sku'], s['gmv30']) for s in RANK_REST],
             'gmv30': {s['sku']: s['gmv30'] for s in RANK_CAND}},
 'coupon': {'eligible': [s['sku'] for s in CPN_SET], 'eligible_count': len(CPN_SET),
            'excluded_margin': [(s['sku'], round(coupon_margin(s)*100, 1)) for s in CPN_FAIL],
            'margin_min_pct': COUPON_MARGIN_MIN*100, 'cover_min_days': COUPON_COVER_MIN},
 'stress_tag': {'tagged': [{'sku': s['sku'], 'tag': s['st_tag'], 'cover': s['cover'], 'stock': s['stock']} for s in ST_SET],
                'suppressed_transit': [{'sku': s['sku'], 'eta': s['eta'], 'cover': s['cover']} for s in ST_SUPPRESSED],
                'overstock_no_tag': [{'sku': s['sku'], 'stock': s['stock'], 'cover': s['cover']} for s in ST_OVERSTOCK],
                'dead_zone': DEAD},
 'linkage': {'rank_inter_coupon': [s['sku'] for s in RANK_CPN], 'rank_no_coupon': [s['sku'] for s in RANK_NOCPN],
             'stress_exclusive': True, 'same_card_multi_tag': False},
 'budget': {'total': BUDGET_TOTAL, 'caps': {'CP-01': CAP_ABS['CP-01'], 'RK-01': CAP_ABS['RK-01'], 'ST-01': CAP_ABS['ST-01']},
            'suggested': SUGG, 'final': {k: v['final'] for k, v in BUDGET.items()},
            'released': {k: v['released'] for k, v in BUDGET.items()}, 'allocated': ALLOCATED, 'reserve': RESERVE,
            'reserve_min': int(BUDGET_TOTAL*CAP_RESERVE_MIN)},
 'coupon_estimate': {'page_uv': PAGE_UV, 'claim_rate': CLAIM_RATE, 'issued': COUPON_ISSUE,
                     'redeem_rate': REDEEM_RATE, 'redeemed': COUPON_REDEEM,
                     'avg_face': AVG_FACE, 'cost': COUPON_COST, 'budget_cap': BUDGET['CP-01']['final'],
                     'utilization_pct': round(COUPON_UTIL*100, 1)},
 'exposure': {'f2_exposure': F2_EXPO, 'f3_exposure': F3_EXPO, 'cpn_clicks': CPN_CLICKS,
              'rank_clicks': RANK_CLICKS, 'st_card_exposure': ST_CARD_EXPO,
              'st_clicks': ST_CLICKS, 'st_clicks_normal': ST_CLICKS_NORMAL, 'st_uplift_clicks': ST_UPLIFT},
}
with open(os.path.join(HERE, 'stats.json'), 'w', encoding='utf-8') as f:
    json.dump(stats, f, ensure_ascii=False, indent=2)
print('write stats.json', os.path.getsize(os.path.join(HERE, 'stats.json')))
print('rank_top8:', [s['sku'] for s in RANK_TOP])
print('coupon:', len(CPN_SET), 'stress:', [(s['sku'], s['st_tag']) for s in ST_SET], 'dead:', DEAD)
print('budget:', BUDGET, 'reserve:', RESERVE, 'coupon_cost:', COUPON_COST)
