#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037506007895844 测算会员权益成本（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby会员运营团队财务BP，FY2026会员权益成本年度测算（统计周期2026自然年）。
# 四类权益单位成本建模：券=面额×核销率×毛利率40%折算；积分=发放面值×积分成本率22%
#   （=兑付率55%×毛利率40%，100积分=1元面值，等级积分系数1.0/1.5/2.0/3.0积分每元）；
#   实物礼=采购成本+物流成本×频次×领取率；运费险=单均保费0.8元×(订单数×≥199元覆盖率)。
# 人群：2025末普通152,000/银24,000/金8,500/黑1,500=186,000；2026增长率12%/10%/8%/20%；
#   年均=（期初+期末）/2=161,120/25,200/8,840/1,650=196,810。
# 经营：人均年GMV 900/3,400/7,000/20,000元；AOV 250/400/500/800元→年GMV 32,556.8万元、订单959,242单。
# 结果：权益总成本≈359.35万元=会员GMV 32,556.8万的1.10%（红线1.2%/预算380万）；
#   券165.14+积分109.18+实物礼64.90+运费险20.13；占会员毛利13,022.7万的2.76%。
#   敏感性：人群+10%→395.29万破预算（成本率口径不破1.2%→两条红线口径分歧判例）。
# 与同s3姊妹题差异化：T5/T6为会员体系贡献/ROI评估（会员vs非会员对比+增量归因）；
#   本题=权益成本测算底稿（四类权益单位成本×人群×频次→年度总成本+毛利覆盖+预算红线+敏感性）。
# 自包含：人群/经营/权益规则/成本参数/红线/口径全部内联；样式助手复用 tmp/package_template/xlsx_common.py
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
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

BRAND = '棉朵BloomBaby'
YEAR = '2026'
MARGIN = 0.40          # 会员综合毛利率40%（MC-03）
PT_COEF = {'普通会员': 1.0, '银卡': 1.5, '金卡': 2.0, '黑卡': 3.0}   # 积分系数（积分/消费元）
PT_FACE_YUAN = 100.0   # 100积分=1元面值（MC-02）
PT_PAY_RATE = 0.55     # 积分兑付率55%（MC-02）
PT_COST_RATE = round(PT_PAY_RATE * MARGIN, 4)             # 积分成本率=22%（兑付率×毛利率）
assert PT_COST_RATE == 0.22
SHIP_MIN = 199         # 运费险门槛：实付≥199元（含本数，MC-04）
SHIP_PREMIUM = 0.8     # 单均保费0.8元/单（MC-04）
BUDGET_WAN = 380.0      # 年度权益总预算380万元（BR-01）
RATE_LIMIT = 0.012     # 权益成本率红线≤会员GMV 1.2%（BR-02）
ITEM_LIMITS = {'券': 200.0, '积分': 130.0, '实物礼': 80.0, '运费险': 30.0}  # 分项预算（BR-03）
CATS = ['券', '积分', '实物礼', '运费险']

TIERS = ['普通会员', '银卡', '金卡', '黑卡']
N_2025 = OrderedDict([('普通会员', 152000), ('银卡', 24000), ('金卡', 8500), ('黑卡', 1500)])
GROWTH = OrderedDict([('普通会员', 0.12), ('银卡', 0.10), ('金卡', 0.08), ('黑卡', 0.20)])
GMV_PC = OrderedDict([('普通会员', 900), ('银卡', 3400), ('金卡', 7000), ('黑卡', 20000)])   # 人均年GMV元
AOV = OrderedDict([('普通会员', 250), ('银卡', 400), ('金卡', 500), ('黑卡', 800)])             # 客单价元/单
COUPON = {  # 等级: (年发放张数, 面额元, 核销率)
    '普通会员': (3, 15, 0.30), '银卡': (4, 25, 0.35), '金卡': (6, 40, 0.40), '黑卡': (6, 50, 0.45)}
GIFTS = {   # 等级: [(礼品SKU, 年件数, 领取率)]
    '普通会员': [], '银卡': [('G-01', 1, 0.80)], '金卡': [('G-02', 1, 0.75)], '黑卡': [('G-03', 2, 0.85)]}
GIFT_SKU = {  # SKU: (礼品名, 类目, 采购成本元/份, 物流成本元/份)
    'G-01': ('新生儿试用礼包', '纸尿裤NB-DB01试用装3片+湿巾FW-80×10+护臀膏CM-50×1', 12.0, 6.0),
    'G-02': ('会员关爱礼盒', '辅食机FM-02清洗剂+吸管杯SC-250替换件+床品套BS-4件收纳包', 16.0, 6.0),
    'G-03': ('黑卡臻选礼盒', '提篮式安全座椅CS-200配件包+婴儿车BB-1000雨罩+sensory球SW-60', 38.0, 12.0)}
SHIP_COVER = {'普通会员': 0.55, '银卡': 0.62, '金卡': 0.70, '黑卡': 0.78}  # ≥199元订单占比（2025实绩）
SHIP_TIERS = ['银卡', '金卡', '黑卡']   # 运费险权益：银卡及以上

def wan(yuan):
    return round(yuan / 10000.0, 4)

# ---------- 基础推导 ----------
N_END = {t: round(N_2025[t] * (1 + GROWTH[t])) for t in TIERS}
N_AVG = {t: round((N_2025[t] + N_END[t]) / 2) for t in TIERS}
assert N_END['普通会员'] == 170240 and N_END['银卡'] == 26400
assert N_END['金卡'] == 9180 and N_END['黑卡'] == 1800
assert N_AVG['普通会员'] == 161120 and N_AVG['银卡'] == 25200
assert N_AVG['金卡'] == 8840 and N_AVG['黑卡'] == 1650
assert sum(N_AVG.values()) == 196810

GMV_YUAN = {t: N_AVG[t] * GMV_PC[t] for t in TIERS}
ORDERS = {t: GMV_YUAN[t] / AOV[t] for t in TIERS}
GMV_WAN = {t: wan(GMV_YUAN[t]) for t in TIERS}
ORD_WAN_TOTAL = sum(ORDERS.values())
assert GMV_WAN['普通会员'] == 14500.8 and GMV_WAN['银卡'] == 8568.0
assert GMV_WAN['金卡'] == 6188.0 and GMV_WAN['黑卡'] == 3300.0
assert round(sum(GMV_WAN.values()), 1) == 32556.8
assert ORDERS['普通会员'] == 580032 and ORDERS['银卡'] == 214200
assert ORDERS['金卡'] == 123760 and ORDERS['黑卡'] == 41250
assert round(ORD_WAN_TOTAL) == 959242

# ---------- 四类权益成本（万元） ----------
# 券：人数×张数×面额×核销率×毛利率
def coupon_cost(t, rate_scale=1.0, pop_scale=1.0):
    n = COUPON[t][0]; face = COUPON[t][1]; wr = COUPON[t][2] * rate_scale
    return wan(N_AVG[t] * pop_scale * n * face * wr * MARGIN)

# 积分：GMV(元)×系数÷100(面值)×成本率22%；pop_scale 同步放大人数与GMV
def point_cost(t, pop_scale=1.0, rate_scale=1.0):
    face_yuan = N_AVG[t] * pop_scale * GMV_PC[t] * PT_COEF[t] / PT_FACE_YUAN
    return wan(face_yuan * PT_COST_RATE * rate_scale)

# 实物礼：人数×Σ(件数×(采购+物流)×领取率)
def gift_cost(t, pop_scale=1.0):
    yuan = 0.0
    for sku, cnt, take in GIFTS[t]:
        unit = GIFT_SKU[sku][2] + GIFT_SKU[sku][3]
        yuan += N_AVG[t] * pop_scale * cnt * unit * take
    return wan(yuan)

# 运费险：订单数×≥199覆盖率×保费0.8（仅银卡及以上）
def ship_cost(t, pop_scale=1.0):
    if t not in SHIP_TIERS:
        return 0.0
    return wan(ORDERS[t] * pop_scale * SHIP_COVER[t] * SHIP_PREMIUM)

COST = {cat: {t: 0.0 for t in TIERS} for cat in CATS}
for t in TIERS:
    COST['券'][t] = coupon_cost(t)
    COST['积分'][t] = point_cost(t)
    COST['实物礼'][t] = gift_cost(t)
    COST['运费险'][t] = ship_cost(t)

# 抽查手算锚点（防漂移）
assert abs(COST['券']['普通会员'] - 87.0048) < 0.001, COST['券']['普通会员']
assert abs(COST['券']['黑卡'] - 8.91) < 0.001, COST['券']['黑卡']
assert abs(COST['积分']['普通会员'] - 31.9018) < 0.001, COST['积分']['普通会员']
assert abs(COST['实物礼']['银卡'] - 36.288) < 0.001, COST['实物礼']['银卡']
assert abs(COST['运费险']['银卡'] - 10.6243) < 0.001, COST['运费险']['银卡']
assert COST['运费险']['普通会员'] == 0.0 and COST['实物礼']['普通会员'] == 0.0

TOTAL_WAN = round(sum(COST[c][t] for c in CATS for t in TIERS), 4)
assert abs(TOTAL_WAN - 359.3517) < 0.001, TOTAL_WAN
COST_RATE = TOTAL_WAN / sum(GMV_WAN.values())
MARGIN_WAN = sum(GMV_WAN.values()) * MARGIN
assert round(COST_RATE * 100, 2) == 1.1
assert round(TOTAL_WAN / MARGIN_WAN * 100, 2) == 2.76
assert TOTAL_WAN < BUDGET_WAN and COST_RATE < RATE_LIMIT
for c in CATS:
    assert sum(COST[c].values()) < ITEM_LIMITS[c], (c, sum(COST[c].values()))

# ---------- 敏感性（万元） ----------
def total_with(pop_scale=1.0, coupon_rate_scale=1.0, point_rate_scale=1.0):
    return round(sum(
        coupon_cost(t, coupon_rate_scale, pop_scale) +
        point_cost(t, pop_scale, point_rate_scale) +
        gift_cost(t, pop_scale) +
        ship_cost(t, pop_scale) for t in TIERS), 4)

SENS = OrderedDict([
    ('基准情形', dict(pop_scale=1.0, coupon_rate_scale=1.0, point_rate_scale=1.0)),
    ('S1 券核销率+10%（相对）', dict(pop_scale=1.0, coupon_rate_scale=1.1, point_rate_scale=1.0)),
    ('S2 券核销率-10%（相对）', dict(pop_scale=1.0, coupon_rate_scale=0.9, point_rate_scale=1.0)),
    ('S3 人群规模+10%', dict(pop_scale=1.1, coupon_rate_scale=1.0, point_rate_scale=1.0)),
    ('S4 人群规模-10%', dict(pop_scale=0.9, coupon_rate_scale=1.0, point_rate_scale=1.0)),
    ('S5 组合：券核销率+10%且人群+10%', dict(pop_scale=1.1, coupon_rate_scale=1.1, point_rate_scale=1.0)),
])
SENS_RES = {k: total_with(**v) for k, v in SENS.items()}
assert abs(SENS_RES['基准情形'] - TOTAL_WAN) < 0.001
assert SENS_RES['S3 人群规模+10%'] > BUDGET_WAN          # 预算红线触发
assert SENS_RES['S5 组合：券核销率+10%且人群+10%'] > BUDGET_WAN
# 成本率口径：人群±10%时分子分母同步放大→成本率基本不变（判例素材）
gmv_s3 = sum(GMV_WAN.values()) * 1.1
assert abs(SENS_RES['S3 人群规模+10%'] / gmv_s3 - COST_RATE) < 0.0005

# ---------- xlsx 写入助手 ----------
def new_book(title):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '说明'
    write_title(ws, f'{BRAND} · {title}', 6)
    ws.cell(row=2, column=1, value='口径说明：本附件为FY2026会员权益成本年度测算输入底稿；所有金额单位为人民币元，汇总表单位为万元；统计周期2026自然年。')
    return wb

def add_sheet(wb, name, headers, rows, widths, note=None):
    ws = wb.create_sheet(name)
    r = 1
    if note:
        ws.cell(row=1, column=1, value=note)
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
        r = 2
    for j, h in enumerate(headers, 1):
        ws.cell(row=r, column=j, value=h)
    style_header(ws, r, len(headers))
    for i, row in enumerate(rows, r + 1):
        for j, v in enumerate(row, 1):
            ws.cell(row=i, column=j, value=v)
    wrap_all(ws, r + 1)
    autowidth(ws, widths)
    return ws

# ============ 附件01 会员人群规模与经营测算 ============
wb = new_book('附件01 会员人群规模与经营测算（FY2026）')
add_sheet(wb, '人群规模',
          ['会员等级', '2025年末人数', '2026年增长率', '2026年末人数', '2026年均人数(发放基数)', '口径'],
          [[t, N_2025[t], GROWTH[t], N_END[t], N_AVG[t],
            '年均=(2025末+2026末)/2；2026末=2025末×(1+增长率)；合计年均196,810人' if t == '普通会员' else '']
           for t in TIERS] +
          [['合计', sum(N_2025.values()), '', sum(N_END.values()), sum(N_AVG.values()), '2025末186,000→2026末207,620']],
          [12, 14, 12, 14, 18, 50])
add_sheet(wb, '经营测算',
          ['会员等级', '年均人数', '人均年GMV(元)', '年GMV(万元)', '客单价AOV(元/单)', '年订单数(单)', '≥199元订单占比'],
          [[t, N_AVG[t], GMV_PC[t], GMV_WAN[t], AOV[t], round(ORDERS[t], 1),
            SHIP_COVER[t] if t in SHIP_TIERS else '—（无运费险权益）'] for t in TIERS] +
          [['合计', sum(N_AVG.values()), '', round(sum(GMV_WAN.values()), 1), '', round(ORD_WAN_TOTAL), '']],
          [12, 12, 14, 14, 16, 16, 24],
          note='口径：会员GMV=自营渠道（独立站+天猫国际+京东国际+线下门店）会员标记订单实付金额，不含Amazon/TikTok站外渠道；独立站美元订单已按USD/CNY=7.10折算人民币；AOV为2025年实绩；≥199元订单占比为2025年实绩分等级值。')
wb.save(os.path.join(ATT, '附件01_会员人群规模与经营测算.xlsx'))

# ============ 附件02 会员权益包与发放规则 ============
wb = new_book('附件02 会员权益包与发放规则（FY2026）')
add_sheet(wb, '权益矩阵',
          ['会员等级', '优惠券权益', '积分权益', '实物礼权益', '运费险权益'],
          [[t,
            f"{COUPON[t][0]}张/年，面额{COUPON[t][1]}元，核销率{COUPON[t][2]*100:.0f}%" if t in COUPON else '—',
            f"消费1元={PT_COEF[t]}积分，100积分=1元面值",
            ('；'.join(f"{s}×{c}件/年，领取率{r*100:.0f}%" for s, c, r in GIFTS[t])) if GIFTS[t] else '无实物礼',
            f"实付≥{SHIP_MIN}元订单享运费险，保费{SHIP_PREMIUM}元/单，覆盖率{SHIP_COVER[t]*100:.0f}%" if t in SHIP_TIERS else '无运费险权益']
           for t in TIERS],
          [10, 30, 26, 34, 34],
          note='口径：权益包为FY2026年度应发口径；券面额为最高可抵金额（满减券口径，见附件05判例D-01）；积分系数为等级倍率（普通1.0/银卡1.5/金卡2.0/黑卡3.0积分每消费1元）；实物礼按"资格达标人数×领取率"计提；运费险仅银卡及以上会员。')
add_sheet(wb, '实物礼SKU成本',
          ['礼品SKU', '礼品内容', '所属权益等级', '年发放件数/人', '领取率', '采购成本(元/份)', '物流成本(元/份)', '单位成本(元/份)'],
          [[sku, GIFT_SKU[sku][1], '/'.join(t for t in TIERS if any(g[0] == sku for g in GIFTS[t])),
            '/'.join(str(g[1]) for t in TIERS for g in GIFTS[t] if g[0] == sku),
            '/'.join(f"{g[2]*100:.0f}%" for t in TIERS for g in GIFTS[t] if g[0] == sku),
            GIFT_SKU[sku][2], GIFT_SKU[sku][3], round(GIFT_SKU[sku][2] + GIFT_SKU[sku][3], 2)]
           for sku in GIFT_SKU],
          [10, 52, 14, 14, 10, 14, 14, 14],
          note='口径：单位成本=采购成本+物流成本（含包装与干线+末端派送）；礼品破损/退货不冲回成本（按发出计提，见附件05判例D-04）。')
add_sheet(wb, '券与积分规则',
          ['规则项', '口径', '数值/说明'],
          [['券面额口径', '满减券', '面额=最高可抵金额；核销金额可能低于面额，测算按面额上限保守计（判例D-01）'],
           ['券有效期', '发放后', '银卡及以上90天，普通会员60天；过期未核销不计成本（已含于核销率）'],
           ['券适用范围', '自营渠道', '独立站/天猫国际/京东国际/线下门店通用，不含Amazon/TikTok'],
           ['积分返还', '消费返积分', '消费1元=等级系数积分（普通1.0/银1.5/金2.0/黑3.0）；100积分=1元抵扣面值'],
           ['积分有效期', '滚动', '获得积分24个月有效；跨年兑付归属发放期（判例D-02）'],
           ['积分兑付', '积分商城+抵现', '兑付率55%（2025实绩）；未兑付部分沉淀不计成本']],
          [14, 16, 70])
wb.save(os.path.join(ATT, '附件02_会员权益包与发放规则.xlsx'))

# ============ 附件03 成本参数与计价口径 ============
wb = new_book('附件03 成本参数与计价口径（FY2026）')
add_sheet(wb, '成本参数',
          ['参数', '数值', '单位', '口径说明'],
          [['会员综合毛利率', MARGIN * 100, '%', '自营渠道会员订单加权毛利率（财务口径MC-03）；券与积分按毛利侵蚀口径折算'],
           ['积分兑付率', PT_PAY_RATE * 100, '%', '发放积分中实际被兑付比例（2025实绩MC-02）；未兑付沉淀不计成本'],
           ['积分成本率', PT_COST_RATE * 100, '%', '=兑付率55%×毛利率40%=22%；积分成本=发放面值×22%'],
           ['运费险单均保费', SHIP_PREMIUM, '元/单', '订单实付≥199元（含本数）由平台承担保费（MC-04）'],
           ['运费险覆盖门槛', SHIP_MIN, '元', '订单实付金额≥199元；198.99元不享、199.00元享（判例D-03）'],
           ['币种', '人民币', '—', '会员GMV与权益成本均为人民币口径；独立站美元订单按USD/CNY=7.10折算（MC-05）']],
          [18, 12, 12, 70])
add_sheet(wb, '计价公式',
          ['权益类型', '成本公式（万元）', '单位成本口径', '发放量口径'],
          [['券', '人数×张数×面额×核销率×毛利率40%', '单张券成本=面额×核销率×毛利率（毛利侵蚀口径）', '人数=年均会员数；张数=等级年权益包'],
           ['积分', 'GMV(元)×积分系数÷100×积分成本率22%', '每1元面值积分成本=22%（兑付率55%×毛利率40%）', '积分面值=会员GMV×积分系数÷100（100积分=1元）'],
           ['实物礼', '人数×件数×(采购+物流)×领取率', '单位成本=采购成本+物流成本（元/份）', '人数=资格达标年均会员数；件数=等级年频次'],
           ['运费险', '订单数×≥199元覆盖率×保费0.8元', '单均保费0.8元/单', '订单数=年GMV÷AOV；覆盖率=≥199元订单占比（银卡及以上）']],
          [10, 40, 40, 40],
          note='统一口径：权益成本=折扣类权益（券/积分）的毛利侵蚀额+实物服务类权益（实物礼/运费险）的实际成本额，单位万元；与会员毛利对比时同口径。')
wb.save(os.path.join(ATT, '附件03_成本参数与计价口径.xlsx'))

# ============ 附件04 预算红线与敏感性参数 ============
wb = new_book('附件04 预算红线与敏感性参数（FY2026）')
add_sheet(wb, '预算红线',
          ['红线项', '阈值', '单位', '判定口径'],
          [['年度权益总预算BR-01', BUDGET_WAN, '万元', 'FY2026会员权益成本合计≤380万元；超支须提交优化方案并冻结新增权益'],
           ['权益成本率红线BR-02', RATE_LIMIT * 100, '%', '权益成本÷会员GMV≤1.2%；超限触发权益结构复核（与BR-01为并列红线，任一触发即复核）'],
           ['券类分项预算BR-03a', ITEM_LIMITS['券'], '万元', '券类权益成本≤200万元'],
           ['积分类分项预算BR-03b', ITEM_LIMITS['积分'], '万元', '积分类权益成本≤130万元'],
           ['实物礼分项预算BR-03c', ITEM_LIMITS['实物礼'], '万元', '实物礼权益成本≤80万元'],
           ['运费险分项预算BR-03d', ITEM_LIMITS['运费险'], '万元', '运费险权益成本≤30万元']],
          [22, 12, 10, 66],
          note='口径：红线按测算基准情形判定；敏感性情形超限不直接判违规，但须在测算表中披露并给出处置建议。')
add_sheet(wb, '敏感性参数',
          ['参数', '基准值', '扰动', '影响范围', '说明'],
          [['券核销率', '30%/35%/40%/45%（分等级）', '±10%（相对）', '仅券类成本', '按各等级核销率同幅相对扰动；券成本=面额×核销率×毛利率'],
           ['积分兑付率', '55%', '不扰动', '—', '敏感性只扰动券核销率与人群规模；积分成本率22%随兑付率联动但本次不单独扰动'],
           ['会员人群规模', '年均196,810人', '±10%', '全部四类权益', '人数与GMV同步±10%（人均GMV不变）；券/积分/实物礼/运费险成本同比例变动'],
           ['组合情形', '—', '券核销率+10%且人群+10%', '全部', '两参数同向叠加，用于压力测试']],
          [14, 22, 18, 22, 60])
wb.save(os.path.join(ATT, '附件04_预算红线与敏感性参数.xlsx'))

# ============ 附件05 测算口径与边界判例 ============
wb = new_book('附件05 测算口径与边界判例（FY2026）')
add_sheet(wb, '统计口径',
          ['口径项', '定义', '说明'],
          [['统计周期', '2026自然年（2026-01-01~12-31）', '权益按自然年度应发口径测算'],
           ['人群基数', '2026年均会员数=（2025末+2026末）/2', '年中升级/降级会员按年末等级结构全年计提（判例D-05）'],
           ['会员GMV口径', '自营渠道会员标记订单实付金额', '不含Amazon/TikTok；独立站美元按USD/CNY=7.10折算'],
           ['权益成本口径', '毛利侵蚀额+实际成本额', '券/积分按毛利侵蚀（×毛利率40%），实物礼/运费险按实际成本（采购+物流/保费）'],
           ['币种', '人民币', '全部金额人民币元/万元'],
           ['测算基准日', '2025-11-01', '人群与经营参数为2025实绩+2026计划值']],
          [16, 44, 60])
add_sheet(wb, '边界判例',
          ['编号', '判例', '口径处理'],
          [['D-01', '券为满减券：面额=最高可抵金额，实际核销金额可能低于面额', '按面额上限×核销率保守计提；若按实收折扣额则券成本更低，须声明口径'],
           ['D-02', '2025年发放积分在2026年兑付', '成本归属发放期对应消费年度；兑付率按历史均值55%统一适用，不按兑付发生期重算'],
           ['D-03', '运费险订单实付=199.00元与198.99元', '门槛≥199元含本数：199.00元享运费险、198.99元不享；覆盖率按≥199元订单占比'],
           ['D-04', '实物礼资格达标但会员未领取；礼品破损退货', '应发×领取率计提；未领取不产生成本；破损/退货不冲回（按发出计提）'],
           ['D-05', '会员年中升级或降级', '按测算基准日（2025-12-31）等级快照对应权益包全年计提；人群规模已用年均数吸收变动'],
           ['D-06', '独立站会员订单以美元结算', 'GMV按USD/CNY=7.10折算人民币后计入；权益成本均为人民币计价，无需二次折算']],
          [8, 52, 70])
wb.save(os.path.join(ATT, '附件05_测算口径与边界判例.xlsx'))

# ============ deliverable 2026年度会员权益成本测算表.xlsx ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '测算总览'
write_title(ws, f'{BRAND} · 2026年度会员权益成本测算表（FY2026 · 单位：万元）', 8)
rows_ov = [
    ['项目', '数值', '口径/说明'],
    ['统计周期', '2026自然年', '权益按自然年度应发口径'],
    ['年均会员总数', f'{sum(N_AVG.values()):,}人', '（2025末186,000+2026末207,620）/2分级计算'],
    ['会员年度GMV', f'{sum(GMV_WAN.values()):,.1f}', '自营渠道会员标记订单实付，人民币口径'],
    ['券类权益成本', f"{sum(COST['券'].values()):,.2f}", '面额×核销率×毛利率40%毛利侵蚀口径'],
    ['积分类权益成本', f"{sum(COST['积分'].values()):,.2f}", '发放面值×积分成本率22%（兑付率55%×毛利率40%）'],
    ['实物礼权益成本', f"{sum(COST['实物礼'].values()):,.2f}", '（采购+物流）×频次×领取率'],
    ['运费险权益成本', f"{sum(COST['运费险'].values()):,.2f}", '订单数×≥199元覆盖率×保费0.8元'],
    ['权益成本合计', f'{TOTAL_WAN:,.2f}', '四类权益分层汇总'],
    ['权益成本率（÷GMV）', f'{COST_RATE*100:.2f}%', f'红线≤{RATE_LIMIT*100:.1f}%（BR-02）→ {"达标" if COST_RATE < RATE_LIMIT else "超限"}'],
    ['权益占会员毛利比', f'{TOTAL_WAN/MARGIN_WAN*100:.2f}%', f'会员毛利={sum(GMV_WAN.values()):,.1f}×40%={MARGIN_WAN:,.1f}万元'],
    ['年度预算对比', f'{TOTAL_WAN:,.2f} / {BUDGET_WAN:.0f}', f'预算余量={BUDGET_WAN-TOTAL_WAN:,.2f}万元（BR-01）→ {"预算内" if TOTAL_WAN < BUDGET_WAN else "超预算"}'],
]
for i, row in enumerate(rows_ov, 3):
    for j, v in enumerate(row, 1):
        ws.cell(row=i, column=j, value=v)
    if i == 3:
        style_header(ws, i, 3)
for j, w in enumerate([22, 16, 80], 1):
    ws.column_dimensions[chr(64 + j)].width = w
wrap_all(ws, 4)

ws2 = wb.create_sheet('成本分层矩阵')
write_title(ws2, '权益成本分层矩阵（万元）：会员等级×权益类型', 6)
hdr = ['会员等级'] + CATS + ['等级合计']
ws2.append([])
ws2.append(hdr)
style_header(ws2, 3, len(hdr))
for i, t in enumerate(TIERS, 4):
    vals = [COST[c][t] for c in CATS]
    ws2.append([t] + [round(v, 2) for v in vals] + [round(sum(vals), 2)])
col_tot = [sum(COST[c].values()) for c in CATS]
ws2.append(['合计'] + [round(v, 2) for v in col_tot] + [round(sum(col_tot), 2)])
ws2.append(['占GMV%'] + [f"{v/sum(GMV_WAN.values())*100:.2f}%" if v else '—' for v in col_tot] + [f"{sum(col_tot)/sum(GMV_WAN.values())*100:.2f}%"])
ws2.append(['分项预算'] + [f"{ITEM_LIMITS[c]:.0f}" for c in CATS] + [f"{BUDGET_WAN:.0f}"])
ws2.append(['预算余量'] + [f"{ITEM_LIMITS[c]-sum(COST[c].values()):,.2f}" for c in CATS] + [f"{BUDGET_WAN-TOTAL_WAN:,.2f}"])
autowidth(ws2, [12, 12, 12, 12, 12, 12])
wrap_all(ws2, 4)

ws3 = wb.create_sheet('单位成本与发放量')
write_title(ws3, '四类权益单位成本×发放量明细（万元）', 8)
ws3.append([])
ws3.append(['会员等级', '权益类型', '单位成本口径', '发放量', '成本公式', '成本(万元)'])
style_header(ws3, 3, 6)
r = 4
for t in TIERS:
    n, face, wr = COUPON[t]
    ws3.append([t, '券', f'面额{face}元×核销率{wr*100:.0f}%',
                f'{n}张/人×{N_AVG[t]:,}人={n*N_AVG[t]:,}张',
                f'×核销率{wr*100:.0f}%×毛利率40%', round(COST['券'][t], 2)])
    r += 1
    ws3.append([t, '积分', f'面值×成本率{PT_COST_RATE*100:.0f}%',
                f'GMV{GMV_WAN[t]:,.1f}万×系数{PT_COEF[t]}/100={wan(GMV_YUAN[t]*PT_COEF[t]/PT_FACE_YUAN):,.2f}万面值',
                f'×兑付率55%×毛利率40%', round(COST['积分'][t], 2)])
    r += 1
    if GIFTS[t]:
        for sku, cnt, take in GIFTS[t]:
            unit = GIFT_SKU[sku][2] + GIFT_SKU[sku][3]
            row_cost = wan(N_AVG[t] * cnt * unit * take)
            ws3.append([t, '实物礼', f'{sku}单位成本{unit:.0f}元/份(采购{GIFT_SKU[sku][2]:.0f}+物流{GIFT_SKU[sku][3]:.0f})',
                        f'{cnt}件/人×领取率{take*100:.0f}%', f'×{N_AVG[t]:,}人', round(row_cost, 2)])
            r += 1
    else:
        ws3.append([t, '实物礼', '无实物礼权益', '—', '—', 0])
        r += 1
    if t in SHIP_TIERS:
        ws3.append([t, '运费险', f'保费{SHIP_PREMIUM}元/单',
                    f'订单{ORDERS[t]:,.0f}单×≥199元占比{SHIP_COVER[t]*100:.0f}%',
                    '×保费0.8元', round(COST['运费险'][t], 2)])
    else:
        ws3.append([t, '运费险', '无运费险权益（银卡及以上）', '—', '—', 0])
    r += 1
ws3.append(['合计', '', '', '', '', round(TOTAL_WAN, 2)])
autowidth(ws3, [10, 8, 34, 34, 20, 12])
wrap_all(ws3, 4)

ws4 = wb.create_sheet('GMV毛利覆盖')
write_title(ws4, '会员GMV/毛利覆盖与预算对比（万元）', 8)
ws4.append([])
ws4.append(['会员等级', '年均人数', '年GMV', '会员毛利(×40%)', '权益成本', '成本率(÷GMV)', '占毛利比', '预算余量(分项合计)'])
style_header(ws4, 3, 8)
for i, t in enumerate(TIERS, 4):
    tier_cost = sum(COST[c][t] for c in CATS)
    ws4.append([t, f'{N_AVG[t]:,}', f'{GMV_WAN[t]:,.1f}', f'{GMV_WAN[t]*MARGIN:,.1f}',
                f'{tier_cost:,.2f}', f'{tier_cost/GMV_WAN[t]*100:.2f}%',
                f'{tier_cost/(GMV_WAN[t]*MARGIN)*100:.2f}%', f'{BUDGET_WAN:,.0f}（总盘）'])
ws4.append(['合计', f'{sum(N_AVG.values()):,}', f'{sum(GMV_WAN.values()):,.1f}',
            f'{MARGIN_WAN:,.1f}', f'{TOTAL_WAN:,.2f}', f'{COST_RATE*100:.2f}%',
            f'{TOTAL_WAN/MARGIN_WAN*100:.2f}%', f'{BUDGET_WAN-TOTAL_WAN:,.2f}'])
ws4.append([])
ws4.append(['判定', '', '', '', '', '', '', ''])
ws4.append(['BR-01总预算380万', '', '', '', f'{TOTAL_WAN:,.2f}', '≤380', '预算内' if TOTAL_WAN < BUDGET_WAN else '超支', f'余量{BUDGET_WAN-TOTAL_WAN:,.2f}万'])
ws4.append(['BR-02成本率≤1.2%', '', '', '', f'{COST_RATE*100:.2f}%', '≤1.2%', '达标' if COST_RATE < RATE_LIMIT else '超限', ''])
for c in CATS:
    sub = sum(COST[c].values())
    ws4.append([f'BR-03 {c}分项≤{ITEM_LIMITS[c]:.0f}万', '', '', '', f'{sub:,.2f}', f'≤{ITEM_LIMITS[c]:.0f}', '达标' if sub < ITEM_LIMITS[c] else '超支', f'余量{ITEM_LIMITS[c]-sub:,.2f}万'])
autowidth(ws4, [16, 12, 14, 16, 12, 14, 12, 20])
wrap_all(ws4, 4)

ws5 = wb.create_sheet('敏感性分析')
write_title(ws5, '敏感性分析（万元）：核销率±/人群增长±', 8)
ws5.append([])
ws5.append(['情形', '券核销率', '人群规模', '权益成本合计', '成本率(÷GMV)', '预算余量', '判定'])
style_header(ws5, 3, 7)
scen_rows = [
    ('基准情形', '基准', '基准', TOTAL_WAN, COST_RATE, BUDGET_WAN - TOTAL_WAN),
    ('S1 券核销率+10%（相对）', '+10%', '基准', SENS_RES['S1 券核销率+10%（相对）'],
     SENS_RES['S1 券核销率+10%（相对）'] / sum(GMV_WAN.values()), BUDGET_WAN - SENS_RES['S1 券核销率+10%（相对）']),
    ('S2 券核销率-10%（相对）', '-10%', '基准', SENS_RES['S2 券核销率-10%（相对）'],
     SENS_RES['S2 券核销率-10%（相对）'] / sum(GMV_WAN.values()), BUDGET_WAN - SENS_RES['S2 券核销率-10%（相对）']),
    ('S3 人群规模+10%', '基准', '+10%', SENS_RES['S3 人群规模+10%'],
     SENS_RES['S3 人群规模+10%'] / (sum(GMV_WAN.values()) * 1.1), BUDGET_WAN - SENS_RES['S3 人群规模+10%']),
    ('S4 人群规模-10%', '基准', '-10%', SENS_RES['S4 人群规模-10%'],
     SENS_RES['S4 人群规模-10%'] / (sum(GMV_WAN.values()) * 0.9), BUDGET_WAN - SENS_RES['S4 人群规模-10%']),
    ('S5 组合：券核销率+10%且人群+10%', '+10%', '+10%', SENS_RES['S5 组合：券核销率+10%且人群+10%'],
     SENS_RES['S5 组合：券核销率+10%且人群+10%'] / (sum(GMV_WAN.values()) * 1.1), BUDGET_WAN - SENS_RES['S5 组合：券核销率+10%且人群+10%']),
]
for name, cr, ps, cost, rate, margin_left in scen_rows:
    ws5.append([name, cr, ps, f'{cost:,.2f}', f'{rate*100:.2f}%', f'{margin_left:,.2f}',
                '超预算' if cost > BUDGET_WAN else ('预算内' if cost <= BUDGET_WAN else '')])
ws5.append([])
ws5.append(['说明', '', '', '', '', '', ''])
ws5.append(['人群±10%时GMV分母同步±10%，成本率基本不变；绝对成本变动直接冲击BR-01预算。核销率扰动只影响券类成本。S3/S5触发预算红线，须按附件04处置建议执行。'])
autowidth(ws5, [30, 12, 10, 14, 14, 12, 10])
wrap_all(ws5, 4)

ws6 = wb.create_sheet('口径说明')
write_title(ws6, '测算口径与边界判例', 4)
ws6.append([])
ws6.append(['口径项', '定义', '边界判例'])
style_header(ws6, 3, 3)
caliber_rows = [
    ('统计周期', '2026自然年；测算基准日2025-11-01', 'D-02积分跨年兑付归发放期'),
    ('人群基数', '年均=（2025末+2026末）/2；权益按年末等级快照全年计提', 'D-05年中升降级不追溯'),
    ('成本口径', '券/积分=毛利侵蚀额（×毛利率40%）；实物礼/运费险=实际成本额', 'D-01满减券按面额上限保守计'),
    ('运费险门槛', '实付≥199元含本数', 'D-03 199.00享/198.99不享'),
    ('实物礼计提', '资格达标人数×领取率；破损退货不冲回', 'D-04未领取不计成本'),
    ('币种汇率', '人民币；独立站USD/CNY=7.10折算', 'D-06'),
]
for i, row in enumerate(caliber_rows, 4):
    for j, v in enumerate(row, 1):
        ws6.cell(row=i, column=j, value=v)
autowidth(ws6, [16, 56, 56])
wrap_all(ws6, 4)
wb.save(os.path.join(DEL, '2026年度会员权益成本测算表.xlsx'))

# ============ stats.json ============
stats = OrderedDict([
    ('tid', '7709037506007895844'),
    ('period', 'FY2026'),
    ('members', {'n_2025': dict(N_2025), 'growth': dict(GROWTH), 'n_2026': dict(N_END), 'n_avg': dict(N_AVG),
                 'total_avg': sum(N_AVG.values())}),
    ('operating', {'gmv_pc_yuan': dict(GMV_PC), 'aov_yuan': dict(AOV),
                   'gmv_wan': {t: round(GMV_WAN[t], 2) for t in TIERS},
                   'gmv_total_wan': round(sum(GMV_WAN.values()), 2),
                   'orders': {t: round(ORDERS[t], 1) for t in TIERS}, 'orders_total': round(ORD_WAN_TOTAL)}),
    ('cost_params', {'margin': MARGIN, 'point_coef': PT_COEF, 'point_face_per_yuan': PT_FACE_YUAN,
                     'point_pay_rate': PT_PAY_RATE, 'point_cost_rate': PT_COST_RATE,
                     'ship_min': SHIP_MIN, 'ship_premium': SHIP_PREMIUM, 'ship_cover': SHIP_COVER}),
    ('coupon', {t: {'qty': COUPON[t][0], 'face': COUPON[t][1], 'redeem': COUPON[t][2],
                    'cost_wan': round(COST['券'][t], 4)} for t in TIERS}),
    ('points', {t: {'face_wan': round(wan(GMV_YUAN[t] * PT_COEF[t] / PT_FACE_YUAN), 4),
                    'cost_wan': round(COST['积分'][t], 4)} for t in TIERS}),
    ('gifts', {t: {'items': GIFTS[t], 'cost_wan': round(COST['实物礼'][t], 4)} for t in TIERS}),
    ('ship_ins', {t: {'cover': SHIP_COVER[t] if t in SHIP_TIERS else None,
                      'cost_wan': round(COST['运费险'][t], 4)} for t in TIERS}),
    ('cost_matrix_wan', {c: {t: round(COST[c][t], 4) for t in TIERS} for c in CATS}),
    ('totals', {'by_cat_wan': {c: round(sum(COST[c].values()), 4) for c in CATS},
                'grand_total_wan': TOTAL_WAN,
                'cost_rate_gmv': round(COST_RATE, 6),
                'member_margin_wan': round(MARGIN_WAN, 2),
                'cost_over_margin': round(TOTAL_WAN / MARGIN_WAN, 6)}),
    ('budget', {'total_budget_wan': BUDGET_WAN, 'rate_limit': RATE_LIMIT, 'item_limits_wan': ITEM_LIMITS,
                'headroom_wan': round(BUDGET_WAN - TOTAL_WAN, 4), 'verdict': 'within_budget_and_rate'}),
    ('sensitivity_wan', {k: v for k, v in SENS_RES.items()}),
    ('edge_cases', ['D-01满减券面额上限口径', 'D-02积分跨年归发放期', 'D-03运费险199元含本数',
                    'D-04实物礼领取率与不冲回', 'D-05年中升降级按年末快照', 'D-06独立站USD折算']),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('gen_data done. total_cost_wan=', TOTAL_WAN, 'cost_rate=', f'{COST_RATE*100:.2f}%',
      'margin_wan=', round(MARGIN_WAN, 2), 'sens=', SENS_RES)
