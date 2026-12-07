#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037509497524004 评估门店促销效果（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby「棉朵之家」暖冬囤货节门店促销效果复盘——促销期销售增量/毛利影响/
# 客流拉动/促销ROI 四象限评估，8家促销店×6品类分层归因，对照店（4家未参促）+去年同期双基准。
# 自包含：门店/品类/增幅/毛利/客流矩阵全部内联；样式复用 tmp/package_template/xlsx_common.py
import json, os, sys, datetime as dt
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

# ============ 时间锚点 ============
BASE = dt.date(2025, 11, 28)                       # 复盘基准日（促销结束后第5天）
PROMO_S, PROMO_E = dt.date(2025, 11, 14), dt.date(2025, 11, 23)   # 促销期 10天
BASE_S, BASE_E = dt.date(2025, 10, 17), dt.date(2025, 10, 26)     # 基期 10天（避开11-01起预售预热）
LY_S, LY_E = dt.date(2024, 11, 15), dt.date(2024, 11, 24)         # 去年同期档期 10天
DAYS = 10
HQ_MK_POOL = 50000                                  # 总部营销费用分摊总盘（按促销销售额占比分摊）
HQ_COUPON_SHARE = 0.60                              # 品类券让利总部承担比例
G_CTRL = None                                       # 对照店增幅，后文由对照店数据算出

# ============ 门店清单 ============
# (code, 名称, 等级, 规模系数F, 基期同比成长yoy, 基期日均客流, 促销期日均客流,
#  基期转化率, 促销期转化率, 新注册会员, 物料成本, 人力加班成本)
STORES = [
 ('ST-01', '杭州湖滨旗舰店',   'A', 1.35, 1.10, 430, 680, 0.265, 0.330, 185, 10000, 6000),
 ('ST-02', '上海静安大悦城店', 'A', 1.30, 1.10, 415, 645, 0.260, 0.325, 172, 10000, 6000),
 ('ST-03', '南京新街口店',     'A', 1.20, 1.08, 380, 585, 0.255, 0.320, 158, 10000, 6000),
 ('ST-04', '杭州城西银泰店',   'B', 1.00, 1.08, 330, 480, 0.250, 0.310, 140,  8000, 5000),
 ('ST-05', '苏州中心店',       'B', 0.95, 1.06, 315, 455, 0.245, 0.305, 132,  8000, 5000),
 ('ST-06', '宁波天一店',       'B', 0.90, 1.06, 300, 420, 0.240, 0.300, 118,  8000, 5000),
 ('ST-07', '无锡恒隆店',       'C', 0.70, 1.05, 240, 300, 0.235, 0.280,  76,  5000, 3500),
 ('ST-08', '合肥万象城店',     'C', 0.65, 1.05, 225, 278, 0.230, 0.275,  68,  5000, 3500),
]
# 对照店（未参促同等级门店）：(code, 名称, 等级, 规模系数, 基期日均客流, 对照期日均客流)
CTRL_STORES = [
 ('ST-09', '常州吾悦广场店', 'B-', 0.85, 300, 312),
 ('ST-10', '温州印象城店',   'B-', 0.80, 290, 301),
 ('ST-11', '南通万象城店',   'C+', 0.75, 270, 281),
 ('ST-12', '绍兴银泰城店',   'C+', 0.70, 250, 260),
]
TIER_NAME = {'A': 'A级（旗舰店/核心商圈）', 'B': 'B级（区域主力店）', 'C': 'C级（社区/次级商圈店）',
             'B-': 'B-级对照店', 'C+': 'C+级对照店'}

# ============ 品类参数 ============
# (品类, 系数1.0店基期10天销售, 基期毛利率mb, 综合让利率d̃(占标价), 券让利占让利比vc, 对照店对照期增幅g)
CATS = [
 ('纸尿裤',   52000, 0.32, 0.07, 0.45, 0.05),
 ('婴儿食品', 34000, 0.30, 0.07, 0.45, 0.04),
 ('喂养用品', 26000, 0.38, 0.06, 0.30, 0.03),
 ('洗护个护', 22000, 0.45, 0.06, 0.25, 0.03),
 ('服饰鞋帽', 28000, 0.50, 0.09, 0.15, 0.06),
 ('出行装备', 20000, 0.35, 0.04, 0.10, 0.02),
]
CAT = {c[0]: dict(base=c[1], mb=c[2], d=c[3], vc=c[4], g=c[5]) for c in CATS}
CAT_NAMES = [c[0] for c in CATS]

# ============ 促销期增幅矩阵 u[store][cat]（相对基期同店同品类） ============
UPLIFT = {
 'ST-01': dict(zip(CAT_NAMES, [0.95, 0.85, 0.60, 0.65, 0.48, 0.20])),
 'ST-02': dict(zip(CAT_NAMES, [0.90, 0.80, 0.56, 0.62, 0.45, 0.18])),
 'ST-03': dict(zip(CAT_NAMES, [0.85, 0.76, 0.52, 0.58, 0.42, 0.15])),
 'ST-04': dict(zip(CAT_NAMES, [0.75, 0.68, 0.44, 0.48, 0.32, 0.10])),
 'ST-05': dict(zip(CAT_NAMES, [0.70, 0.64, 0.40, 0.44, 0.28, 0.06])),
 'ST-06': dict(zip(CAT_NAMES, [0.66, 0.58, 0.36, 0.40, 0.22, 0.00])),
 'ST-07': dict(zip(CAT_NAMES, [0.50, 0.44, 0.22, 0.26, 0.10, -0.06])),
 'ST-08': dict(zip(CAT_NAMES, [0.46, 0.40, 0.18, 0.22, 0.06, -0.08])),
}

# ============================================================
# 计算：门店×品类明细
# ============================================================
def cell_calc(code, cat, B):
    """返回一个门店×品类cell的全部口径数字"""
    c = CAT[cat]
    u = UPLIFT[code][cat]
    P = round(B * (1 + u))                       # 促销期实付销售
    M = round(P / (1 - c['d']))                  # 标价口径销售（让利率占标价）
    disc = M - P                                  # 让利总额（满减+秒杀+券）
    coupon = round(disc * c['vc'])                # 其中品类券让利
    subsidy = round(coupon * HQ_COUPON_SHARE)     # 总部券补贴（计入门店收入）
    revenue = P + subsidy                         # 门店实际收入
    cogs = round(M * (1 - c['mb']))               # 销售成本（按标价口径×(1-基期毛利率)）
    gp = revenue - cogs                           # 促销毛利额
    mp = gp / P                                   # 促销毛利率（相对实付销售）
    return dict(P=P, M=M, u=u, disc=disc, coupon=coupon, subsidy=subsidy,
                revenue=revenue, cogs=cogs, gp=gp, mp=mp)

CELLS = {}    # (code,cat) -> dict
for s in STORES:
    code = s[0]; F = s[3]
    for cat in CAT_NAMES:
        B = round(CAT[cat]['base'] * F)
        CELLS[(code, cat)] = cell_calc(code, cat, B)
        CELLS[(code, cat)]['B'] = B
        CELLS[(code, cat)]['L'] = round(B / s[4])      # 去年同期同档期销售
        CELLS[(code, cat)]['bgp'] = round(B * CAT[cat]['mb'])   # 基期毛利额

# 对照店：对照期销售=基期×(1+g_c)
CTRL_CELLS = {}
for s in CTRL_STORES:
    code = s[0]; F = s[3]
    for cat in CAT_NAMES:
        B = round(CAT[cat]['base'] * F)
        CTRL_CELLS[(code, cat)] = dict(B=B, P=round(B * (1 + CAT[cat]['g'])), g=CAT[cat]['g'])

# ============ 汇总 ============
def agg(cells):
    keys = ['B', 'P', 'M', 'disc', 'coupon', 'subsidy', 'revenue', 'cogs', 'gp', 'bgp', 'L']
    return {k: sum(c[k] for c in cells.values()) for k in keys if k in cells[list(cells.keys())[0]]}

PROMO_KEYS = [(s[0], c) for s in STORES for c in CAT_NAMES]
TOT = agg({k: CELLS[k] for k in PROMO_KEYS})
CTRL_TOT_B = sum(CTRL_CELLS[(s[0], c)]['B'] for s in CTRL_STORES for c in CAT_NAMES)
CTRL_TOT_P = sum(CTRL_CELLS[(s[0], c)]['P'] for s in CTRL_STORES for c in CAT_NAMES)
G_CTRL = CTRL_TOT_P / CTRL_TOT_B - 1               # 对照店整体自然增幅

store_agg = {}
for s in STORES:
    code = s[0]
    store_agg[code] = agg({(code, c): CELLS[(code, c)] for c in CAT_NAMES})
cat_agg = {}
for cat in CAT_NAMES:
    cat_agg[cat] = agg({(s[0], cat): CELLS[(s[0], cat)] for s in STORES})

# 营销分摊（按门店促销销售额占比）
mk_alloc = {s[0]: round(HQ_MK_POOL * store_agg[s[0]]['P'] / TOT['P']) for s in STORES}
# 费用 = 物料 + 人力 + 营销分摊（券让利门店自担40%与满减/秒杀让利均经毛利体现，不重复计费用）
cost = {s[0]: s[10] + s[11] + mk_alloc[s[0]] for s in STORES}
# 增量（DID口径：剔除对照店自然增长）
ADJ = 1 + G_CTRL
net_sales = TOT['P'] - TOT['B'] * ADJ                       # 净增量销售额
net_rate = TOT['P'] / TOT['B'] - 1 - G_CTRL                 # 相对基期的净增幅
dgp_nom = TOT['gp'] - TOT['bgp']                            # 毛利额增量（名义）
dgp_did = TOT['gp'] - TOT['bgp'] * ADJ                      # 毛利额增量（剔除自然增长）
mp_base = TOT['bgp'] / TOT['B']
mp_promo = TOT['gp'] / TOT['P']
tot_cost = sum(cost.values())
roi = dgp_did / tot_cost
yoy_rate = TOT['P'] / TOT['L'] - 1
yoy_growth = TOT['B'] / TOT['L'] - 1                        # 门店自身基期同比成长

# 客流/转化/客单价/新客
base_tf = sum(s[5] for s in STORES); promo_tf = sum(s[6] for s in STORES)
base_orders = {s[0]: round(s[5] * s[7] * DAYS) for s in STORES}
promo_orders = {s[0]: round(s[6] * s[8] * DAYS) for s in STORES}
base_ord = sum(base_orders.values()); promo_ord = sum(promo_orders.values())
base_conv = base_ord / (base_tf * DAYS); promo_conv = promo_ord / (promo_tf * DAYS)
base_atv = TOT['B'] / base_ord; promo_atv = TOT['P'] / promo_ord
newmem = sum(s[9] for s in STORES)
ctrl_base_tf = sum(s[4] for s in CTRL_STORES); ctrl_promo_tf = sum(s[5] for s in CTRL_STORES)
g_ctrl_tf = ctrl_promo_tf / ctrl_base_tf - 1
tf_net = promo_tf / base_tf - 1 - g_ctrl_tf

# 门店级 ROI / 增量
store_res = {}
for s in STORES:
    code = s[0]; a = store_agg[code]
    dg = a['gp'] - a['bgp'] * ADJ
    store_res[code] = dict(
        B=a['B'], P=a['P'], lift=a['P'] / a['B'] - 1, net=a['P'] - a['B'] * ADJ,
        gp=a['gp'], bgp=a['bgp'], mp=a['gp'] / a['P'], dgp_nom=a['gp'] - a['bgp'],
        dgp=dg, cost=cost[code], mk=mk_alloc[code], roi=dg / cost[code])
cat_res = {}
for cat in CAT_NAMES:
    a = cat_agg[cat]
    cat_res[cat] = dict(
        B=a['B'], P=a['P'], lift=a['P'] / a['B'] - 1,
        gp=a['gp'], bgp=a['bgp'], mp=a['gp'] / a['P'], mb=CAT[cat]['mb'],
        dgp=a['gp'] - a['bgp'], disc=a['disc'], coupon=a['coupon'], subsidy=a['subsidy'])

print('== 总体 ==')
print(f"基期销售 B={TOT['B']:,}  促销期 P={TOT['P']:,}  名义增幅 {TOT['P']/TOT['B']-1:+.2%}")
print(f"对照店 基期{CTRL_TOT_B:,}→对照期{CTRL_TOT_P:,}  g_ctrl={G_CTRL:+.4%}")
print(f"净增量(DID)={net_sales:,.0f}  净增幅={net_rate:+.2%}  去年同期 L={TOT['L']:,} 同比={yoy_rate:+.2%} (店均成长{yoy_growth:+.2%})")
print(f"基期毛利={TOT['bgp']:,}({mp_base:.2%})  促销毛利={TOT['gp']:,}({mp_promo:.2%})  Δ名义={dgp_nom:+,}  ΔDID={dgp_did:+,.0f}")
print(f"促销费用={tot_cost:,}(物料{sum(s[10] for s in STORES):,}+人力{sum(s[11] for s in STORES):,}+分摊{HQ_MK_POOL:,})  ROI={roi:.3f}")
print(f"客流 {base_tf}→{promo_tf}({promo_tf/base_tf-1:+.1%}) 对照店{g_ctrl_tf:+.1%} 净拉动{tf_net:+.1%}")
print(f"转化率 {base_conv:.2%}→{promo_conv:.2%} 订单{base_ord}→{promo_ord} 客单价{base_atv:.1f}→{promo_atv:.1f}({promo_atv/base_atv-1:+.1%}) 新会员{newmem}")
print('== 门店 ==')
for s in STORES:
    r = store_res[s[0]]
    print(f"{s[0]} {s[1]}[{s[2]}] B={r['B']:,} P={r['P']:,} 增幅{r['lift']:+.1%} ΔGP={r['dgp']:+,.0f} 费用{r['cost']:,} ROI={r['roi']:.2f}")
print('== 品类 ==')
for cat in CAT_NAMES:
    r = cat_res[cat]
    print(f"{cat} B={r['B']:,} P={r['P']:,} 增幅{r['lift']:+.1%} 毛利率{r['mb']:.0%}→{r['mp']:.1%} ΔGP={r['dgp']:+,}")

# 四象限阈值与判定
TH = dict(net=0.25, mp_pp=0.06, tf=0.25, conv=0.03, roi=1.0, roi_good=1.5)
verdict = dict(
    sales='达标（显著）' if net_rate >= TH['net'] else '未达标',
    margin='达标（毛利率稀释在警戒线内）' if (dgp_did > 0 and (mp_base - mp_promo) <= TH['mp_pp']) else '未达标',
    traffic='达标（显著）' if (tf_net >= TH['tf'] and (promo_conv - base_conv) >= TH['conv']) else '未达标',
    roi='达标（≥1.0，未达优秀线1.5）' if roi >= TH['roi'] else '未达标')
print('四象限判定:', verdict)

# ============================================================
# 附件01 促销方案与效果评估口径
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '促销方案'
write_title(ws, '棉朵BloomBaby · 附件01 「棉朵之家」暖冬囤货节促销方案与效果评估口径（复盘基准日%s）' % BASE.isoformat(), 5)
ws.append([])
hdr = ['规则编号', '规则名称', '规则口径', '生效时段/适用门店', '叠加与分摊规则']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in [
 ['PROMO-M1', '全场阶梯满减', '单笔券前商品金额≥399减60、≥699减120、≥999减200，按命中档位取最高档，不逐级叠加', '2025-11-14~11-23每日10:00-22:00；8家促销店全店适用', '与品类券可叠加（先满减后券）；秒杀价商品不参与满减；让利全额经促销毛利率体现'],
 ['PROMO-M2', '品类券', '纸尿裤/婴儿食品/喂养用品满299减40券，每单限用1张', '同促销期；限3个指定品类商品金额判定', '可与满减叠加1张；让利由总部承担60%（按券面额补贴门店计入收入）、门店自担40%（经毛利体现，不再重复计入促销费用）'],
 ['PROMO-M3', '会员双倍积分', '会员消费积分×2倍，生日月会员另加赠', '同促销期；8家促销店会员适用', '积分为权益不计价格折扣，不影响毛利测算'],
 ['PROMO-M4', '爆品秒杀', '每日20:00-21:00限时秒杀价（每店每日6个SKU，约标价6.5-8折）', '促销期每日20:00-21:00；8家促销店', '秒杀价不叠加满减与券；让利全额经促销毛利率体现'],
]:
    ws.append(r)
autowidth(ws, [10, 14, 56, 32, 60]); wrap_all(ws, 4)

ws2 = wb.create_sheet('门店与对照店清单')
ws2.append(['门店编码', '门店名称', '门店等级', '角色', '规模系数F', '基期同比成长(基期/去年同期)', '基期日均客流', '促销期日均客流', '物料成本(元)', '人力加班成本(元)'])
style_header(ws2, 1, 10)
for s in STORES:
    ws2.append([s[0], s[1], TIER_NAME[s[2]], '促销店', s[3], s[4], s[5], s[6], s[10], s[11]])
for s in CTRL_STORES:
    ws2.append([s[0], s[1], TIER_NAME[s[2]], '对照店（未参促，保持日常价）', s[3], '—', s[4], s[5], '—', '—'])
autowidth(ws2, [10, 20, 24, 30, 10, 26, 13, 14, 12, 15]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('评估口径')
ws3.append(['口径项', '定义/公式', '备注']); style_header(ws3, 1, 3)
for a, b, c in [
 ('评估期间', '促销期=2025-11-14~11-23（10天）；基期=2025-10-17~10-26（10天，避开11-01起预售预热期）；去年同期=2024-11-15~11-24（10天同档期）', '三期均为同店口径'),
 ('双基准口径', '基准一=同店环比基期（B）；基准二=4家未参促对照店同期增幅（DID剔除市场自然增长）；去年同期档期（L）作同比参考', '对照店同城同级、商圈类似'),
 ('销售增量', '名义增幅=促销期销售P/基期B−1；DID净增幅=名义增幅−对照店增幅；净增额=P−B×(1+对照店增幅)', '剔除市场性增长后的净增量'),
 ('毛利影响', '门店实际收入=实付销售P+券补贴（券让利×60%）；销售成本=标价口径销售M×(1−基期毛利率)；促销毛利额=收入−成本；促销毛利率=毛利额/实付销售P', '让利（满减+秒杀+券门店自担部分）经毛利率体现'),
 ('客流拉动', '客流增幅=促销期日均客流/基期−1；净拉动=客流增幅−对照店客流增幅；转化率=订单数/(客流×天数)；客单价=销售/订单数', '客流来自门店客流计数器；订单来自POS'),
 ('促销ROI', 'ROI=增量毛利额（DID口径）/促销费用总额；促销费用=物料+人力加班+总部营销分摊（50,000元按门店促销销售额占比分摊）；券让利60%总部补贴已计入收入、40%自担与满减/秒杀让利均已通过毛利体现，不重复计入费用', '达标线ROI≥1.0，优秀线≥1.5'),
 ('达标阈值', '销售净增幅≥25%；毛利额增量>0且毛利率降幅≤6pp；客流净拉动≥25%且转化率提升≥3pp；ROI≥1.0', '四象限全部达标判「整体有效」'),
]:
    ws3.append([a, b, c])
autowidth(ws3, [14, 80, 30]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件01_促销方案与效果评估口径.xlsx')); print('att01 done')

# ============================================================
# 附件02 促销店门店×品类销售明细（48行）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '门店品类销售明细'
write_title(ws, '棉朵BloomBaby · 附件02 促销店门店×品类销售明细（8店×6品类=48行，基期2025-10-17~10-26/促销期2025-11-14~11-23）', 18)
ws.append([])
hdr = ['门店编码', '门店名称', '门店等级', '品类', '基期销售B(元)', '去年同期销售L(元)', '促销期增幅u',
       '促销期实付销售P(元)', '综合让利率(占标价)', '标价口径销售M(元)', '让利总额(元)', '其中品类券让利(元)',
       '总部券补贴60%(元)', '门店实际收入(元)', '销售成本(元)', '促销毛利额(元)', '促销毛利率', '基期毛利率']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for s in STORES:
    code = s[0]
    for cat in CAT_NAMES:
        r = CELLS[(code, cat)]
        ws.append([code, s[1], s[2], cat, r['B'], r['L'], f"{r['u']:+.0%}", r['P'],
                   f"{CAT[cat]['d']:.0%}", r['M'], r['disc'], r['coupon'], r['subsidy'],
                   r['revenue'], r['cogs'], r['gp'], f"{r['mp']:.1%}", f"{CAT[cat]['mb']:.0%}"])
    a = store_agg[code]
    ws.append([code, s[1], s[2], '小计', a['B'], a['L'], f"{a['P']/a['B']-1:+.1%}", a['P'], '—',
               a['M'], a['disc'], a['coupon'], a['subsidy'], a['revenue'], a['cogs'], a['gp'],
               f"{a['gp']/a['P']:.1%}", f"{a['bgp']/a['B']:.1%}"])
ws.append(['合计', '8家促销店', '—', '合计', TOT['B'], TOT['L'], f"{TOT['P']/TOT['B']-1:+.1%}", TOT['P'],
           '—', TOT['M'], TOT['disc'], TOT['coupon'], TOT['subsidy'], TOT['revenue'], TOT['cogs'],
           TOT['gp'], f"{mp_promo:.2%}", f"{mp_base:.2%}"])
autowidth(ws, [10, 18, 8, 10, 12, 13, 10, 14, 14, 13, 11, 14, 14, 13, 12, 12, 10, 10]); wrap_all(ws, 4)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('数据来源', '门店POS系统日销汇总；基期/促销期均为10天同店口径；去年同期为同档期POS历史数据'),
 ('增幅u口径', 'u=促销期实付销售/基期销售−1，为各cell既定增幅，明细行按u复算P=B×(1+u)取整到元'),
 ('让利率口径', '综合让利率占标价口径销售M（满减+秒杀+券合计），M=P/(1−让利率)；让利总额=M−P'),
 ('券让利与补贴', '券让利=让利总额×品类券让利占比（纸尿裤/食品45%、喂养30%、洗护25%、服饰15%、出行10%）；总部补贴=券让利×60%计入门店收入，门店自担40%经毛利体现'),
 ('成本口径', '销售成本=标价口径销售M×(1−品类基期毛利率)；促销毛利额=门店实际收入−销售成本；促销毛利率=毛利额/实付销售P'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_促销店门店品类销售明细.xlsx')); print('att02 done')

# ============================================================
# 附件03 促销成本与毛利测算（8行+合计）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '成本毛利测算'
write_title(ws, '棉朵BloomBaby · 附件03 促销成本与毛利测算（按门店，费用=物料+人力+营销分摊；ROI口径见附件01）', 15)
ws.append([])
hdr = ['门店编码', '门店名称', '门店等级', '促销期实付销售P(元)', '让利总额(元)', '券让利(元)', '总部券补贴60%(元)',
       '物料成本(元)', '人力加班(元)', '总部营销分摊(元)', '促销费用合计(元)', '基期毛利额(元)', '促销毛利额(元)',
       '增量毛利额DID(元)', '促销ROI']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for s in STORES:
    code = s[0]; a = store_agg[code]; r = store_res[code]
    ws.append([code, s[1], s[2], a['P'], a['disc'], a['coupon'], a['subsidy'],
               s[10], s[11], r['mk'], r['cost'], a['bgp'], a['gp'], round(r['dgp']), f"{r['roi']:.2f}"])
ws.append(['合计', '8家促销店', '—', TOT['P'], TOT['disc'], TOT['coupon'], TOT['subsidy'],
           sum(s[10] for s in STORES), sum(s[11] for s in STORES), HQ_MK_POOL, tot_cost,
           TOT['bgp'], TOT['gp'], round(dgp_did), f"{roi:.2f}"])
autowidth(ws, [10, 18, 8, 15, 11, 10, 14, 11, 11, 14, 13, 12, 12, 15, 9]); wrap_all(ws, 4)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('费用口径', '促销费用=物料+人力加班+总部营销分摊（50,000元按门店促销销售额占比分摊）；让利不重复计入费用'),
 ('券让利分摊', '品类券让利由总部承担60%（按券面额补贴门店计入门店实际收入）、门店自担40%（已通过少收体现于毛利，不再计入费用）'),
 ('增量毛利口径', '增量毛利额DID=促销毛利额−基期毛利额×(1+对照店增幅%.2f%%)；对照店增幅剔除市场自然增长' % (G_CTRL * 100)),
 ('ROI口径', 'ROI=增量毛利额DID/促销费用合计；达标线1.0、优秀线1.5；分母不含让利（让利经毛利体现）'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_促销成本与毛利测算.xlsx')); print('att03 done')

# ============================================================
# 附件04 客流转化与新客明细（8行促销店）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '客流转化明细'
write_title(ws, '棉朵BloomBaby · 附件04 客流转化与新客明细（8家促销店，基期/促销期各10天）', 13)
ws.append([])
hdr = ['门店编码', '门店名称', '门店等级', '基期日均客流', '促销期日均客流', '客流增幅', '基期转化率', '促销期转化率',
       '基期订单数(10天)', '促销期订单数(10天)', '基期客单价(元)', '促销期客单价(元)', '促销期新注册会员(人)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for s in STORES:
    code = s[0]; a = store_agg[code]
    ws.append([code, s[1], s[2], s[5], s[6], f"{s[6]/s[5]-1:+.1%}", f"{s[7]:.1%}", f"{s[8]:.1%}",
               base_orders[code], promo_orders[code], f"{a['B']/base_orders[code]:.1f}",
               f"{a['P']/promo_orders[code]:.1f}", s[9]])
ws.append(['合计', '8家促销店', '—', base_tf, promo_tf, f"{promo_tf/base_tf-1:+.1%}", f"{base_conv:.2%}",
           f"{promo_conv:.2%}", base_ord, promo_ord, f"{base_atv:.1f}", f"{promo_atv:.1f}", newmem])
autowidth(ws, [10, 18, 8, 12, 14, 10, 10, 12, 15, 16, 13, 14, 17]); wrap_all(ws, 4)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('客流口径', '门店入口客流计数器日均值；基期/促销期各10天；对照店客流见附件05（对照店增幅%.1f%%）' % (g_ctrl_tf * 100)),
 ('转化口径', '转化率=订单数/(日均客流×10天)；订单数=POS成交笔数'),
 ('客单价口径', '客单价=实付销售/订单数；促销期客单价下降属让利换量的正常代价'),
 ('新客口径', '新注册会员=促销期门店新注册并开卡会员数；新客销售占比见复盘报告'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_客流转化与新客明细.xlsx')); print('att04 done')

# ============================================================
# 附件05 对照店与去年同期基准
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '对照店销售明细'
write_title(ws, '棉朵BloomBaby · 附件05-1 对照店门店×品类销售（4店×6品类=24行，未参促）', 8)
ws.append([])
hdr = ['门店编码', '门店名称', '门店等级', '品类', '基期销售(元)', '对照期销售(元)', '对照期增幅', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for s in CTRL_STORES:
    code = s[0]
    for cat in CAT_NAMES:
        r = CTRL_CELLS[(code, cat)]
        ws.append([code, s[1], s[2], cat, r['B'], r['P'], f"{r['g']:+.0%}", '未参促，保持日常价'])
    cb = sum(CTRL_CELLS[(code, c)]['B'] for c in CAT_NAMES)
    cp = sum(CTRL_CELLS[(code, c)]['P'] for c in CAT_NAMES)
    ws.append([code, s[1], s[2], '小计', cb, cp, f"{cp/cb-1:+.1%}", ''])
ws.append(['合计', '4家对照店', '—', '合计', CTRL_TOT_B, CTRL_TOT_P, f"{G_CTRL:+.2%}",
           '市场自然增长基准（DID剔除项）'])
autowidth(ws, [10, 18, 9, 10, 12, 13, 11, 30]); wrap_all(ws, 4)

ws2 = wb.create_sheet('去年同期档期')
ws2.append(['门店编码', '门店名称', '品类', '去年同期销售L(元)', '本年基期销售B(元)', '门店同比成长(基期/去年同期)'])
style_header(ws2, 1, 6)
for s in STORES:
    code = s[0]
    for cat in CAT_NAMES:
        r = CELLS[(code, cat)]
        ws2.append([code, s[1], cat, r['L'], r['B'], f"{s[4]:.2f}"])
    a = store_agg[code]
    ws2.append([code, s[1], '小计', a['L'], a['B'], f"{a['B']/a['L']-1:+.1%}"])
ws2.append(['合计', '8家促销店', '合计', TOT['L'], TOT['B'], f"{yoy_growth:+.2%}"])
autowidth(ws2, [10, 18, 10, 15, 15, 24]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('对照店客流')
ws3.append(['门店编码', '门店名称', '基期日均客流', '对照期日均客流', '客流增幅', '备注'])
style_header(ws3, 1, 6)
for s in CTRL_STORES:
    ws3.append([s[0], s[1], s[4], s[5], f"{s[5]/s[4]-1:+.1%}", '未参促门店客流自然波动'])
ws3.append(['合计', '4家对照店', ctrl_base_tf, ctrl_promo_tf, f"{g_ctrl_tf:+.2%}", '对照店客流自然增幅'])
autowidth(ws3, [10, 18, 13, 15, 10, 30]); wrap_all(ws3, 2)

ws4 = wb.create_sheet('口径说明')
ws4.append(['说明项', '内容']); style_header(ws4, 1, 2)
for a, b in [
 ('对照店口径', '4家未参促同等级门店（常州/温州/南通/绍兴），对照期与促销期同窗口；对照期销售增幅=市场自然增长（含季节/商圈因素），用于DID剔除'),
 ('去年同期口径', '2024-11-15~11-24同档期10天POS销售；去年同期仅5店参与小规模店庆（机制仅满减，无品类券/秒杀），规模不可比，同比增幅含门店自身成长，不作直接归因'),
 ('DID口径', '净增幅=促销店名义增幅−对照店增幅；净增额=P−B×(1+对照店增幅)；同比口径剔除门店成长（基期同比）后与环比DID交叉验证'),
]:
    ws4.append([a, b])
autowidth(ws4, [14, 110]); wrap_all(ws4, 2)
wb.save(os.path.join(ATT, '附件05_对照店与去年同期基准.xlsx')); print('att05 done')

# ============================================================
# deliverable《暖冬囤货节门店促销效果复盘报告.xlsx》（5 sheets）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '复盘总览'
write_title(ws, '棉朵BloomBaby · 「棉朵之家」暖冬囤货节门店促销效果复盘报告 · 复盘总览（复盘基准日%s）' % BASE.isoformat(), 4)
ws.append([])
ws.append(['项目', '结果', '口径/依据', '备注']); style_header(ws, ws.max_row, 4)
for a, b, c, d in [
 ['促销方案', '暖冬囤货节：全场阶梯满减（399减60/699减120/999减200取最高档）+品类券（纸尿裤/食品/喂养满299减40可叠加1张）+会员双倍积分+每日20:00-21:00爆品秒杀（不叠加）', '附件01 PROMO-M1~M4', '促销期2025-11-14~11-23共10天，8家促销店全店参与'],
 ['评估范围', '8家促销店（A级3/B级3/C级2）×6品类；4家未参促对照店；基期2025-10-17~10-26、去年同期2024-11-15~11-24双基准', '附件01/05', '复盘基准日2025-11-28'],
 ['总体规模', '基期销售{:,}元 → 促销期实付销售{:,}元（名义增幅{:+.1%}）；对照店同期增幅{:+.1%}'.format(TOT['B'], TOT['P'], TOT['P']/TOT['B']-1, G_CTRL), '附件02/05', '让利总额{:,}元（占标价口径）'.format(TOT['disc'])],
 ['四象限结论', '销售增量：{0}（净增幅{1:+.1%}）；毛利影响：{2}（Δ毛利DID {3:+,.0f}元，毛利率{4:.1%}→{5:.1%}）；客流拉动：{6}（净拉动{7:+.1%}）；促销ROI：{8}（ROI={9:.2f}）'.format(
     verdict['sales'], net_rate, verdict['margin'], dgp_did, mp_base, mp_promo,
     verdict['traffic'], tf_net, verdict['roi'], roi), '附件02~05复算', '四象限全部达标，整体判定「有效」'],
 ['分层归因结论', '门店：A级店ROI 1.40-1.74优秀、B级店分化（ST-04/05达标、ST-06=0.82未达标）、C级店<1未达标（0.34-0.49）；品类：纸尿裤+76%/婴儿食品+68%拉动显著、出行装备+9%最弱且C级店负增量', '附件02/03', '负贡献cell=ST-07/ST-08出行装备、ST-06出行装备持平'],
 ['行动建议', '①C级店下调活动档位或转「引流+核销」轻量模式；②品类券向纸尿裤/食品高弹性品类集中；③出行装备改引流位+连带券；④促销后4周会员复购跟踪纳入考核', '报告第五节', '整改跟踪人：门店运营部'],
]:
    ws.append([a, b, c, d])
autowidth(ws, [14, 76, 18, 52]); wrap_all(ws, 4)

ws = wb.create_sheet('四象限评估')
write_title(ws, '报告 · 四象限评估（销售增量/毛利影响/客流拉动/促销ROI，阈值见附件01评估口径）', 8)
ws.append([])
hdr = ['评估象限', '指标口径', '结果', '对照店/同期调整', '调整后结果', '达标阈值', '判定', '说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in [
 ['销售增量', '促销期实付销售P/基期B−1', f"名义增幅{TOT['P']/TOT['B']-1:+.1%}（{TOT['B']:,}→{TOT['P']:,}元）",
  f"对照店自然增长{G_CTRL:+.1%}；去年同期同比{yoy_rate:+.1%}（含店均成长{yoy_growth:+.1%}）",
  f"DID净增幅{net_rate:+.1%}，净增额{net_sales:,.0f}元", '净增幅≥25%', verdict['sales'],
  '同比口径剔除门店成长后与DID交叉验证一致，增量主要由促销驱动'],
 ['毛利影响', '促销毛利额=实际收入（P+券补贴）−销售成本', f"毛利额{TOT['gp']:,}元（基期{TOT['bgp']:,}元），名义增量{dgp_nom:+,}元；毛利率{mp_base:.2%}→{mp_promo:.2%}",
  f"剔除对照店自然增长后Δ毛利{dgp_did:+,.0f}元", f"毛利率降幅{mp_base-mp_promo:.2f}pp", 'Δ毛利>0且毛利率降幅≤6pp', verdict['margin'],
  '增收增毛利额但毛利率稀释3.7pp，让利换量特征明显'],
 ['客流拉动', '促销期日均客流/基期−1；转化率=订单/(客流×天数)', f"日均客流{base_tf}→{promo_tf}（{promo_tf/base_tf-1:+.1%}）；转化率{base_conv:.2%}→{promo_conv:.2%}（{(promo_conv-base_conv)*100:+.1f}pp）",
  f"对照店客流自然增幅{g_ctrl_tf:+.1%}", f"净拉动{tf_net:+.1%}；客单价{base_atv:.0f}→{promo_atv:.0f}元（{promo_atv/base_atv-1:+.1%}）",
  '净拉动≥25%且转化率提升≥3pp', verdict['traffic'],
  f"客流与转化双驱动，客单价下降为让利代价；新注册会员{newmem}人"],
 ['促销ROI', 'ROI=增量毛利额(DID)/促销费用(物料+人力+营销分摊)', f"增量毛利{dgp_did:+,.0f}元/促销费用{tot_cost:,}元", '—',
  f"ROI={roi:.2f}", 'ROI≥1.0达标、≥1.5优秀', verdict['roi'],
  '整体跨过盈亏线但分化显著：A级店1.40-1.74、B级店ST-06与C级店<1'],
]:
    ws.append(r)
autowidth(ws, [10, 40, 52, 34, 36, 26, 26, 44]); wrap_all(ws, 4)

ws = wb.create_sheet('分层归因')
write_title(ws, '报告 · 门店×品类分层归因（DID口径，剔除对照店自然增长%.1f%%）' % (G_CTRL * 100), 12)
ws.append([])
ws.append(['— 门店维度（按促销ROI排序）—'])
hdr = ['门店编码', '门店名称', '等级', '基期销售', '促销期销售', '名义增幅', '净增额DID', '增量毛利DID', '促销费用', '促销ROI', 'ROI判定', '归因说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
ATTR_STORE = {
 'ST-01': '旗舰店客流基数大+秒杀引流，净增与毛利双高',
 'ST-02': '核心商圈渗透充分，券核销占比高',
 'ST-03': '新街口客流转化好，品类券拉动食品/纸尿裤',
 'ST-04': 'B级店中等弹性，促销渗透达标',
 'ST-05': '增量集中在消耗品，服饰转化一般',
 'ST-06': '出行装备持平拖累，增量毛利不足以覆盖促销费用',
 'ST-07': '客流基数低，固定费用占比高，净增不足以覆盖费用',
 'ST-08': '促销渗透不足+出行装备负增量，ROI最低',
}
for s in sorted(STORES, key=lambda x: store_res[x[0]]['roi'], reverse=True):
    code = s[0]; r = store_res[code]
    ws.append([code, s[1], s[2], r['B'], r['P'], f"{r['lift']:+.1%}", round(r['net']), round(r['dgp']),
               r['cost'], f"{r['roi']:.2f}", '优秀' if r['roi'] >= 1.5 else ('达标' if r['roi'] >= 1.0 else '未达标'), ATTR_STORE[code]])
ws.append([])
ws.append(['— 品类维度（按名义增幅排序）—'])
hdr2 = ['品类', '基期销售', '促销期销售', '名义增幅', '基期毛利率', '促销毛利率', '毛利率变化', '毛利额增量(名义)', '让利总额', '券让利占比', '归因说明', '']
ws.append(hdr2); style_header(ws, ws.max_row, len(hdr2))
ATTR_CAT = {
 '纸尿裤': '囤货属性最强+券叠加，增量与毛利双冠',
 '婴儿食品': '辅食/零食连带强，券核销率最高',
 '喂养用品': '奶瓶/餐具中端价格带弹性一般',
 '洗护个护': '高频低客单，增量稳但让利空间有限',
 '服饰鞋帽': '换季需求+让利率最高，毛利率稀释最大',
 '出行装备': '大件低复购，促销弹性最弱，C级店负增量',
}
for cat in sorted(CAT_NAMES, key=lambda c: cat_res[c]['lift'], reverse=True):
    r = cat_res[cat]
    ws.append([cat, r['B'], r['P'], f"{r['lift']:+.1%}", f"{r['mb']:.0%}", f"{r['mp']:.1%}",
               f"{(r['mp']-r['mb'])*100:+.1f}pp", round(r['dgp']), r['disc'], f"{CAT[cat]['vc']:.0%}", ATTR_CAT[cat], ''])
ws.append([])
ws.append(['— 负贡献/低贡献cell清单（增幅≤0）—'])
hdr3 = ['门店', '品类', '基期销售', '促销期销售', '增幅', '归因', '建议', '', '', '', '', '']
ws.append(hdr3); style_header(ws, ws.max_row, len(hdr3))
for s in STORES:
    code = s[0]
    for cat in CAT_NAMES:
        r = CELLS[(code, cat)]
        if r['u'] <= 0:
            ws.append([f"{code} {s[1]}", cat, r['B'], r['P'], f"{r['u']:+.0%}",
                       'C/B级店出行装备大件促销弹性不足', '改引流位陈列+连带券，下轮收缩力度', '', '', '', '', ''])
autowidth(ws, [14, 18, 8, 11, 12, 10, 12, 13, 10, 10, 40, 6]); wrap_all(ws, 4)

ws = wb.create_sheet('双基准交叉验证')
write_title(ws, '报告 · 双基准交叉验证（环比基期×对照店DID / 去年同期同比）', 6)
ws.append([])
ws.append(['验证口径', '基期/基准值', '促销期/对照值', '增幅', '剔除项', '净增结论'])
style_header(ws, ws.max_row, 6)
for r in [
 ['口径A-同店环比（名义）', f"基期{TOT['B']:,}元", f"促销期{TOT['P']:,}元", f"{TOT['P']/TOT['B']-1:+.1%}", '—', '名义增幅（未剔除市场因素）'],
 ['口径A-对照店DID', f"基期{TOT['B']:,}元", f"促销期{TOT['P']:,}元", f"{TOT['P']/TOT['B']-1:+.1%}",
  f"对照店自然增长{G_CTRL:+.1%}（{CTRL_TOT_B:,}→{CTRL_TOT_P:,}元）", f"净增幅{net_rate:+.1%}，净增额{net_sales:,.0f}元"],
 ['口径B-去年同期同比', f"去年同期{TOT['L']:,}元", f"促销期{TOT['P']:,}元", f"{yoy_rate:+.1%}",
  f"门店自身成长{yoy_growth:+.1%}（基期同比）+对照店{G_CTRL:+.1%}", '剔除后与口径A一致，验证增量归因成立'],
 ['客流口径交叉验证', f"基期日均{base_tf}", f"促销期日均{promo_tf}", f"{promo_tf/base_tf-1:+.1%}",
  f"对照店客流{g_ctrl_tf:+.1%}", f"净拉动{tf_net:+.1%}，与销售净增同向"],
]:
    ws.append(r)
ws.append([])
ws.append(['结论', '两种基准剔除市场性增长与门店自身成长后，净增幅收敛于+47%~+49%区间，交叉验证一致：促销为增量主因；去年同期仅5店小规模店庆、机制单一，同比增幅不宜直接归因于本次机制', '', '', '', ''])
autowidth(ws, [24, 22, 22, 10, 42, 52]); wrap_all(ws, 4)

ws = wb.create_sheet('结论与行动建议')
write_title(ws, '报告 · 结论与行动建议（附口径说明）', 2)
ws.append([])
ws.append(['项目', '内容']); style_header(ws, ws.max_row, 2)
for a, b in [
 ('总体结论', '暖冬囤货节四象限全部达标，整体判定「有效」：DID净增销售{:+,.0f}元（净增幅{:+.1%}）、增量毛利{:+,.0f}元、客流净拉动{:+.1%}、促销ROI={:.2f}；但呈「等级分化+品类分化」结构'.format(net_sales, net_rate, dgp_did, tf_net, roi)),
 ('门店分层结论', 'A级店（ST-01/02/03）ROI 1.40-1.74优秀，为增量主力；B级店分化（ST-04=1.16/ST-05=1.00达标、ST-06=0.82未达标）；C级店（ST-07=0.49/ST-08=0.34）未达标——客流基数低、促销渗透不足、固定费用分摊占比高'),
 ('品类分层结论', '纸尿裤（+76%）、婴儿食品（+68%）为双引擎（囤货属性+券叠加）；喂养/洗护稳健；服饰让利率最高、毛利率稀释最大；出行装备最弱（+9%），ST-06持平、ST-07/08负增量'),
 ('行动建议1-低ROI店', 'ST-06/07/08三家未达标店下轮促销降档：取消999减200高档、聚焦299品类券+秒杀引流，或改「线上领券到店核销」轻量模式；物料/人力预算下调30%-40%'),
 ('行动建议2-品类券', '品类券向高弹性品类集中：保持纸尿裤/食品券力度，喂养券门槛降至199元测弹性；服饰改用「第二件半价」降低毛利率稀释'),
 ('行动建议3-出行装备', '出行装备退出全场满减高档位，改引流位陈列+安全座椅/推车连带券（购出行装备赠喂养用品券），目标负增cell清零'),
 ('行动建议4-复购跟踪', '促销期新注册会员{:,}人，建立促销后4周复购跟踪（券包召回+到店礼），复购率纳入下轮促销ROI考核'.format(newmem)),
 ('口径说明', '全部数字可由附件02（门店×品类明细）+附件03（成本毛利）+附件04（客流）+附件05（对照店/去年同期）独立复算；让利经毛利率体现不重复计费用；对照店增幅{:.2f}%、店均同比成长{:.1%}、去年同期档期规模不可比仅作参考'.format(G_CTRL * 100, yoy_growth)),
 ('复盘局限', '①基期为10天窗口，未含促销后需求透支期（建议补测11-24~12-03回落幅度）；②新客质量未评估（客单价/复购）；③对照店为近似商圈，DID存在残余偏差'),
]:
    ws.append([a, b])
autowidth(ws, [16, 130]); wrap_all(ws, 2)
wb.save(os.path.join(DEL, '暖冬囤货节门店促销效果复盘报告.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = dict(
    base_date=BASE.isoformat(), promo_window=[PROMO_S.isoformat(), PROMO_E.isoformat()],
    baseline_window=[BASE_S.isoformat(), BASE_E.isoformat()],
    lastyear_window=[LY_S.isoformat(), LY_E.isoformat()], days=DAYS,
    stores={'promo': [s[0] for s in STORES], 'control': [s[0] for s in CTRL_STORES]},
    hq_marketing_pool=HQ_MK_POOL, hq_coupon_share=HQ_COUPON_SHARE,
    sales=dict(baseline=TOT['B'], promo=TOT['P'], nominal_lift=round(TOT['P'] / TOT['B'] - 1, 4),
               control_baseline=CTRL_TOT_B, control_promo=CTRL_TOT_P, control_g=round(G_CTRL, 4),
               net_increment=round(net_sales), net_rate=round(net_rate, 4),
               lastyear=TOT['L'], yoy_lift=round(yoy_rate, 4), store_yoy_growth=round(yoy_growth, 4)),
    margin=dict(base_gp=TOT['bgp'], promo_gp=TOT['gp'], base_rate=round(mp_base, 4),
                promo_rate=round(mp_promo, 4), dgp_nominal=dgp_nom, dgp_did=round(dgp_did),
                discount_total=TOT['disc'], coupon_discount=TOT['coupon'], hq_subsidy=TOT['subsidy']),
    traffic=dict(base_daily=base_tf, promo_daily=promo_tf, lift=round(promo_tf / base_tf - 1, 4),
                 control_g=round(g_ctrl_tf, 4), net_lift=round(tf_net, 4),
                 base_conv=round(base_conv, 4), promo_conv=round(promo_conv, 4),
                 base_orders=base_ord, promo_orders=promo_ord,
                 base_atv=round(base_atv, 1), promo_atv=round(promo_atv, 1), new_members=newmem),
    roi=dict(cost_total=tot_cost, material=sum(s[10] for s in STORES), labor=sum(s[11] for s in STORES),
             marketing=HQ_MK_POOL, roi=round(roi, 3),
             by_store={s[0]: round(store_res[s[0]]['roi'], 3) for s in STORES}),
    by_store={s[0]: dict(name=s[1], tier=s[2], B=store_agg[s[0]]['B'], P=store_agg[s[0]]['P'],
                         lift=round(store_res[s[0]]['lift'], 4), dgp_did=round(store_res[s[0]]['dgp']),
                         cost=store_res[s[0]]['cost'], roi=round(store_res[s[0]]['roi'], 3))
              for s in STORES},
    by_cat={c: dict(B=cat_res[c]['B'], P=cat_res[c]['P'], lift=round(cat_res[c]['lift'], 4),
                    base_mp=cat_res[c]['mb'], promo_mp=round(cat_res[c]['mp'], 4),
                    dgp=cat_res[c]['dgp']) for c in CAT_NAMES},
    negative_cells=[f"{s[0]}×{c}" for s in STORES for c in CAT_NAMES if UPLIFT[s[0]][c] <= 0],
    quadrant_verdict=verdict,
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
