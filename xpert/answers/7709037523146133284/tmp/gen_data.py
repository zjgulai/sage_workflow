#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037523146133284 配置会员权益规则（P2 meta_hit=false）
# 场景：棉朵BloomBaby跨境会员权益本地化——6站点（美国/德国/英国/墨西哥/泰国/阿联酋）
#       权益差异化矩阵+币种汇率税费口径+人群规模×权益成本→本地化预算勾稽。
# 全部关键数字由本脚本重算并断言：分层人数/门槛保级线/应发量/分项成本/汇率折算/预算利用率/敏感性。

import json
import os
import sys
from collections import OrderedDict

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all, HDR_FONT, HDR_FILL  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037523146133284'
PROJECT = 'MB-2026-XB'
BASE_DATE = '2025-10-31'          # 会员规模与汇率基准日
FX_ANCHOR = '2025-10均值'

# ---------- 站点主数据（附件01） ----------
# code, 站点, 渠道, 币种, 汇率(CNY/单位), 税率口径标签, 税率说明,
# 活跃会员, L1/L2/L3占比, 年均消费额(本地币/人/年), 年均退货次数(次/人/年)
SITES = [
    ('US',   '美国站',     'Amazon US自营+Shopify独立站',        'USD', 7.10, '销售税',
     '美国无联邦增值税；各州销售税0~10.25%（参考均值6.8%），券面额为税前抵扣口径，权益成本按面额核算不随销售税浮动',
     180_000, (0.60, 0.30, 0.10), 800.0,   0.40),
    ('EU-DE','德国站',     'Amazon DE自营',                      'EUR', 7.80, 'VAT 19%',
     '欧盟消费者权益指令：标价须含VAT19%；14天无理由撤回权；会员积分有效期与规则须在条款明示',
     120_000, (0.60, 0.30, 0.10), 680.0,   0.30),
    ('UK',   '英国站',     'Amazon UK+TikTok Shop UK',           'GBP', 9.15, 'VAT 20%',
     '标价含VAT20%；Consumer Contracts Regulations 2013赋予14天撤回权；UK GDPR数据最小化',
     60_000,  (0.60, 0.30, 0.10), 560.0,   0.28),
    ('MX',   '墨西哥站',   'Mercado Libre墨西哥站',              'MXN', 0.41, 'IVA 16%',
     'PROFECO价格展示合规：标价须含IVA16%；无强制法定退货期，会员退货补贴为商家增值权益',
     80_000,  (0.55, 0.30, 0.15), 12_000.0, 0.50),
    ('TH',   '泰国站',     'TikTok Shop泰国站（东南亚试点）',   'THB', 0.20, 'VAT 7%',
     '标价含VAT7%；泰国电子商务法适用条件下7天冷静期；PDPA要求会员数据同意与最小化',
     40_000,  (0.55, 0.30, 0.15), 18_000.0, 0.45),
    ('AE',   '阿联酋站',   '独立站阿联酋（2026-06规划上线）',   'AED', 1.93, 'VAT 5%',
     '标价含VAT5%；斋月营销须遵守本地规范（剔除酒精/猪制品物料、尊重斋戒时段）；上线前权益须法务审核',
     20_000,  (0.50, 0.35, 0.15), 3_600.0,  0.35),
]
INACTIVE_REGISTERED = 90_000          # 注册未激活会员（L0，仅积分1x，不发放等级权益）

# 分层人数推导（追加到元组尾部：index 11=L1, 12=L2, 13=L3）
for i, s in enumerate(SITES):
    total, pct = s[7], s[8]
    l1 = round(total * pct[0])
    l2 = round(total * pct[1])
    l3 = total - l1 - l2             # 尾差归钻卡，保证三档合计=活跃会员
    SITES[i] = s + (l1, l2, l3)

# ---------- 等级规则（附件02） ----------
# 升级门槛：滚动12月含税消费额（本地币/人/年），保级线=门槛×0.60
THRESHOLDS = OrderedDict([
    ('L1 银卡', [200, 180, 150, 3_000, 5_000, 800]),
    ('L2 金卡', [600, 540, 450, 9_000, 15_000, 2_400]),
    ('L3 钻卡', [1_500, 1_350, 1_125, 22_500, 37_500, 6_000]),
])
KEEP_RATIO = 0.60
LEVELS = ['L0 普通会员', 'L1 银卡', 'L2 金卡', 'L3 钻卡']
LEVEL_RULES = [
    ('升级评估', '每月1日评估，口径=近12个完整自然月滚动12月含税消费额（按下单站点本地币计）',
     '滚动12月消费额≥该级升级门槛→升级，次月1日0:00生效；生效前订单按旧等级权益核算'),
    ('保级考核', '每年1月15日，以上年1~12月滚动12月含税消费额考核',
     '≥本级门槛→保级；≥保级线（门槛×60%）但<门槛→宽限保级1年（保留等级权益，下次必须达标否则降级）；<保级线→降一级'),
    ('降级规则', '考核结果次月1日（3月1日）生效；每次考核最多降一级',
     'L2→L1、L3→L2；L1→L0普通会员（保留积分，积分有效期12个月）；L0重新达标按升级评估恢复'),
    ('权益生效', '等级变更自生效月起按新等级权益矩阵发放',
     '变更当月已发放权益不追回；降级当月不重复发放差额；升级当月按新等级补发当季差额券'),
]

# ---------- 权益目录 B1~B8（附件02） ----------
# code, 名称, 成本属性, 适用等级, 发放频次/规则, 单位成本口径
BENEFITS = [
    ('B1', '免运费券', '货币权益', 'L1/L2/L3', 'L1=4张/年（1/4/7/10月各1张，每季1张）；L2=8张/年；L3=12张/年',
     '单张成本=站点平均履约运费补贴（本地币）；成本=应发张数×使用率×单张成本'),
    ('B2', '生日礼券', '货币权益', 'L1/L2/L3', '全等级1张/年，会员生日当月1日发放，30天有效',
     '面额=站点基础面额×等级系数（L1×1.0/L2×1.5/L3×2.0）；成本=发放面额×使用率60%'),
    ('B3', '专属券包', '货币权益', 'L2/L3', 'L2=2包/年（1月/7月各1包）；L3=4包/年（每季1包）；每包1张券，90天有效',
     '券面额=站点基准面额；成本=发放张数×券面额×使用率（站点口径）'),
    ('B4', '积分倍率', '货币权益（增量）', 'L1/L2/L3', '积分实时累计，按等级倍率计提',
     '增量成本=会员年消费额×基准积分成本率0.8%×(倍率−1)×兑付率55%；L0=1.0x无增量'),
    ('B5', '新品优先购', '非货币权益', 'L2/L3', '新品首发抽签/优先购资格，活动期开放', '无直接成本，履约成本已含活动预算'),
    ('B6', '客服通道', '非货币权益', 'L2/L3', 'L2=工作日优先通道；L3=7×24专属人工客服', '无直接成本增量，人工成本已含客服预算'),
    ('B7', '积分有效期', '规则权益', 'L1/L2/L3', 'L1=12个月；L2=18个月；L3=24个月；到期前30天提醒', '无成本，规则配置项'),
    ('B8', '退货运费补贴', '货币权益', 'L2/L3', '会员退货运费补贴80%，每月25日结算上月退货，次月15日到账',
     '成本=覆盖人数×年均退货次数×单均退货运费补贴×补贴比例80%'),
]
POINTS_MULT = {'L1': 1.2, 'L2': 1.5, 'L3': 2.0}          # B4 积分倍率
POINTS_BASE_RATE = 0.008                               # 基准积分成本率（消费额占比）
POINTS_REDEEM = 0.55                                   # 积分兑付率
BIRTHDAY_USE = 0.60                                    # B2 使用率
BDAY_COEF = {'L1': 1.0, 'L2': 1.5, 'L3': 2.0}          # B2 等级系数
B1_QTY = {'L1': 4, 'L2': 8, 'L3': 12}                  # B1 年张数
B3_QTY = {'L1': 0, 'L2': 2, 'L3': 4}                   # B3 年包数
B8_RATIO = 0.80                                        # B8 补贴比例
RET_TIERS = ('L2', 'L3')                               # B8 覆盖等级

# ---------- 各站点权益本地化参数（附件03） ----------
# site_code -> dict(ship_cost 单张运费补贴, ship_use B1使用率, bday 基础面额,
#                   coupon B3券面额, coupon_use B3使用率, spend 年消费额, ret_cnt 退货次数, ret_cost 单均退货运费)
LOCAL = {
    'US':    dict(ship_cost=4.4,  ship_use=0.40, bday=12.0,  coupon=15.0,  coupon_use=0.45, spend=800.0,   ret_cnt=0.40, ret_cost=5.5),
    'EU-DE': dict(ship_cost=4.2,  ship_use=0.45, bday=10.0,  coupon=12.0,  coupon_use=0.50, spend=680.0,   ret_cnt=0.30, ret_cost=4.6),
    'UK':    dict(ship_cost=3.8,  ship_use=0.42, bday=8.0,   coupon=10.0,  coupon_use=0.48, spend=560.0,   ret_cnt=0.28, ret_cost=4.0),
    'MX':    dict(ship_cost=75.0, ship_use=0.50, bday=150.0, coupon=180.0, coupon_use=0.55, spend=12000.0, ret_cnt=0.50, ret_cost=80.0),
    'TH':    dict(ship_cost=100.0,ship_use=0.45, bday=120.0, coupon=150.0, coupon_use=0.52, spend=18000.0, ret_cnt=0.45, ret_cost=110.0),
    'AE':    dict(ship_cost=20.0, ship_use=0.55, bday=40.0,  coupon=50.0,  coupon_use=0.58, spend=3600.0,  ret_cnt=0.35, ret_cost=22.0),
}
CUR_SYMBOL = {'USD': 'USD', 'EUR': 'EUR', 'GBP': 'GBP', 'MXN': 'MXN$', 'THB': 'THB฿', 'AED': 'AED'}

# ---------- 成本测算（全部本地币→CNY） ----------
def tier_counts(s):
    return {'L1': s[11], 'L2': s[12], 'L3': s[13]}

def site_costs(s):
    """返回 dict: b1..b8 本地币成本 + 应发量明细"""
    code = s[0]
    cur = s[3]
    p = LOCAL[code]
    n = tier_counts(s)
    out = {}
    # B1 免运费券：应发=Σ等级人数×年张数；成本=应发×使用率×单张成本
    b1_qty = sum(n[t] * B1_QTY[t] for t in ('L1', 'L2', 'L3'))
    out['B1'] = dict(qty=b1_qty, cost=b1_qty * p['ship_use'] * p['ship_cost'])
    # B2 生日礼券：发放面额=Σ人数×基础面额×等级系数；成本=面额×使用率
    b2_face = sum(n[t] * p['bday'] * BDAY_COEF[t] for t in ('L1', 'L2', 'L3'))
    out['B2'] = dict(qty=sum(n.values()), face=b2_face, cost=b2_face * BIRTHDAY_USE)
    # B3 专属券包：应发=Σ人数×年包数；成本=张数×券面额×使用率
    b3_qty = sum(n[t] * B3_QTY[t] for t in ('L2', 'L3'))
    out['B3'] = dict(qty=b3_qty, cost=b3_qty * p['coupon'] * p['coupon_use'])
    # B4 积分增量：Σ等级人数×年消费额×0.8%×(倍率−1)×兑付率55%
    b4 = sum(n[t] * p['spend'] * POINTS_BASE_RATE * (POINTS_MULT[t] - 1.0) * POINTS_REDEEM
             for t in ('L1', 'L2', 'L3'))
    out['B4'] = dict(cost=b4)
    # B8 退货运费补贴：(L2+L3)人数×年均退货次数×单均退货运费×80%
    b8_cnt = (n['L2'] + n['L3']) * p['ret_cnt']
    out['B8'] = dict(cnt=b8_cnt, cost=b8_cnt * p['ret_cost'] * B8_RATIO)
    return out

COST_ROWS = []          # (site, benefit, local_cost, cny_cost)
SITE_TOTAL_LOCAL = OrderedDict()
SITE_TOTAL_CNY = OrderedDict()
BENEFIT_TOTAL_CNY = OrderedDict((b[0], 0.0) for b in BENEFITS if b[2].startswith('货币权益'))
BENEFIT_LOCAL = {b[0]: OrderedDict() for b in BENEFITS if b[2].startswith('货币权益')}

for s in SITES:
    code, cur, fx = s[0], s[3], s[4]
    costs = site_costs(s)
    SITE_TOTAL_LOCAL[code] = 0.0
    SITE_TOTAL_CNY[code] = 0.0
    for bcode in ('B1', 'B2', 'B3', 'B4', 'B8'):
        lc = costs[bcode]['cost']
        cc = lc * fx
        SITE_TOTAL_LOCAL[code] += lc
        SITE_TOTAL_CNY[code] += cc
        BENEFIT_TOTAL_CNY[bcode] += cc
        BENEFIT_LOCAL[bcode][code] = lc
        COST_ROWS.append((code, bcode, lc, cc))
    COST_ROWS.append((code, '合计', SITE_TOTAL_LOCAL[code], SITE_TOTAL_CNY[code]))

GRAND_LOCAL = sum(SITE_TOTAL_LOCAL.values())   # 各币种加总仅作展示，正式口径为CNY
GRAND_CNY = sum(SITE_TOTAL_CNY.values())
TOTAL_MEMBERS = sum(s[7] for s in SITES)        # 500,000
COST_PER_MEMBER = GRAND_CNY / TOTAL_MEMBERS

# ---------- 预算与敏感性（附件04） ----------
GMV_2025_CNY = 2_400_000_000.0                  # 2025跨境GMV（背景参考）
BUDGET_CAP = 110_000_000.0                     # 权益预算总盘子=GMV¥24亿×4.6%≈¥1.1亿
BUDGET_UTIL = GRAND_CNY / BUDGET_CAP
FX_SHOCK = 0.05
GRAND_UP = GRAND_CNY * (1 + FX_SHOCK)
GRAND_DOWN = GRAND_CNY * (1 - FX_SHOCK)

# ---------- 发放批次与应发-实发勾稽（附件02/05） ----------
# B1 季度批：每年1/4/7/10月1日发当季券；季张数=年张数/4（L1=1/L2=2/L3=3）
B1_Q_BATCH = {'L1': 1, 'L2': 2, 'L3': 3}
def b1_batch_qty(s):
    n = tier_counts(s)
    return sum(n[t] * B1_Q_BATCH[t] for t in ('L1', 'L2', 'L3'))
B1_BATCH_Q1 = sum(b1_batch_qty(s) for s in SITES)          # 2026-01-01 Q1批应发
B1_ANNUAL_QTY = sum(site_costs(s)['B1']['qty'] for s in SITES)
B2_ANNUAL_QTY = sum(sum(tier_counts(s).values()) for s in SITES)   # 500,000
B3_ANNUAL_QTY = sum(site_costs(s)['B3']['qty'] for s in SITES)

ISSUE_RULES = [
    ('B-01', 'B1免运费券', '每年1/4/7/10月1日08:00（站点本地时）发放当季券；有效期至当季末（3/6/9/12月末），不结转不延期'),
    ('B-02', 'B2生日礼券', '会员生日当月1日发放，面额=基础面额×等级系数；30天有效；生日缺失会员按注册月发放'),
    ('B-03', 'B3专属券包', 'L2每年1/7月1日各1包；L3每季首月1日各1包；90天有效；当季未用完不结转'),
    ('B-04', 'B4积分', '订单完成T+1入账；倍率按订单发生时等级快照；积分有效期按B7规则到期清零前30天提醒'),
    ('B-05', 'B8退货补贴', '每月25日结算上月退货订单，次月15日以站点本地币到账；单笔补贴=运费×80%（上限=单均退货运费）'),
]
RECON_FORMULA = [
    ('应发量', '应发张数=Σ站点Σ等级（名单人数×权益张数/包数/次数）；名单=T-2日生成的等级有效会员快照'),
    ('实发量', '实发=应发−作废（名单剔除/重复会员合并）+补发（漏发补发）−冲正（重发/错发冲正）'),
    ('勾稽校验', '批次应发−实发−在途=0；在途=已发放未到账（支付通道延迟≤T+2）；超T+5未到账判漏发'),
    ('漏发处理', 'T+5未到账判漏发→T+3工作日内补发同权益+站内信致歉；根因（名单同步/模板/通道）须登记'),
    ('错发处理', '面额/等级/币种错误→冻结该笔→按正确口径重发差额；错发面额>正确面额部分由会员退回或下期抵扣'),
    ('重发处理', '系统重跑同批次→批次号幂等校验拦截；已发放重复部分自动冲正，冲正记录留痕备查'),
]
CASE_EXAMPLES = [
    ('判例P-01 漏发', '2026-01 EU站B1批次：名单T日生成后T+2发放窗内1,204名会员未到账，T+5核对判漏发→按名单补发并登记名单同步延迟根因'),
    ('判例P-02 错发', '2026-03 UK站B2生日礼：12名L3会员错发基础面额£8（应为£8×2.0=£16）→冻结错发批次按等级系数重发差额£8/人，根因为等级快照取升级生效前版本'),
    ('判例P-03 重发', '2026-07 TH站B3券包：系统重跑同批次致108张重复发放→批次号幂等校验拦截并自动冲正，实发损失=0'),
]

# ---------- 本地合规与营销日历（附件05） ----------
COMPLIANCE = [
    ('US', '无联邦强制退货期', 'FTC仅为行业惯例提示30天，非强制；会员B8退货补贴为商家承诺权益', '权益成本按券面额核算，不随各州销售税0~10.25%浮动'),
    ('US', 'COPPA儿童隐私', '0-6岁产品账号须监护人注册与同意', '会员数据采集须监护人授权，权益触达走家长账号'),
    ('EU-DE', 'Directive 2011/83/EU消费者权益指令', '14天无理由撤回权；价格标示含VAT19%；会员积分有效期与使用规则须在条款明示', 'B8退货补贴在法定14天基础上延长为会员增值；B7积分有效期分级须写入会员条款'),
    ('EU-DE', 'GDPR数据最小化', '会员画像字段须最小必要，跨境传输受限', '本地化参数表只传权益配置所需字段，不传消费明细'),
    ('UK', 'Consumer Contracts Regulations 2013 / CRA 2015', '14天撤回权；价格含VAT20%标示；UK GDPR', '口径同EU-DE；英国站券面额以含税零售价折算'),
    ('MX', 'PROFECO联邦消费者保护法+NOM-151', '广告与标价不得误导；价格须含IVA16%展示', '券面额宣传须标注"含税价基础上抵扣"；无强制退货期，B8为增值权益'),
    ('TH', '泰国电子商务法B.E.2562+PDPA', '适用条件下7天冷静期；会员数据同意与本地化存储要求', 'B8退货补贴覆盖冷静期退货运费；PDPA同意文案随权益页更新'),
    ('AE', '阿联酋VAT5%+斋月营销规范', '标价含VAT5%；斋月营销高峰在Iftar后；赠品须剔除酒精/猪制品物料并优先清真认证', '2026斋月预计2/18~3/19（以当地观测为准）；AE站2026-06上线前权益配置须法务审核；开斋节≈3/20为营销节点'),
]
MARKETING_CALENDAR = [
    ('2026-02-18~03-19', '斋月（Ramadan，预计以当地观测为准）', 'AE为主，穆斯林会员占比高的德/英站穆斯林子群', '斋月权益包预热（Iftar后触达）、斋月券面额上浮10%测试、赠品清单法务审核'),
    ('2026-03-20', '开斋节（Eid al-Fitr，预计）', 'AE+德/英穆斯林子群', '开斋节礼券（B2面额×1.5测试）、新会员注册礼'),
    ('2026-04-01', 'Q2权益批发放', '全站点', 'B1 Q2券+B3 L2/L3半年包发放，发放批次B-01/B-03'),
    ('2026-05~06', 'AE站上线准备', 'AE', '权益配置法务终审、斋月复盘、本地客服（阿/英双语）就绪'),
    ('2026-06', 'AE站正式上线', 'AE', '上线权益全量发放，首月券使用率目标≥60%'),
    ('2026-07-01', 'Q3权益批发放', '全站点', 'B1 Q3券+B3 L3季包发放'),
    ('2026-09~10', '东南亚11.11/12.12预热', 'TH+墨西哥站', '大促券包加量测试（B3面额+20% A/B）'),
    ('2026-11中旬', '墨西哥El Buen Fin', 'MX', '本地大促权益叠加，B3券面额本地化上浮'),
    ('2026-11-28~12-02', '黑五Cyber Week', 'US/UK/EU', 'Q4券包提前发放+B1加量，会员日大促'),
    ('2026-12-15~25', '圣诞季', '全站点', 'B2生日礼+圣诞礼券叠加测试，积分双倍日'),
]
BOUNDARY = [
    ('券面额税口径', 'US站券面额为税前抵扣额（销售税按下单地址履约地另计），EU/UK/MX/TH/AE站为含税零售价折算口径；同一权益在不同站点"含税/不含税"口径不同，成本测算按面额×使用率统一核算'),
    ('保级线口径', '保级线=升级门槛×60%（如US L1银卡门槛$200→保级线$120）；[保级线,门槛)为宽限区间保留等级1年'),
    ('积分增量口径', 'B4只计(倍率−1)的增量成本，基准1.0x积分成本视为非会员基线不计入权益预算；兑付率55%统一'),
    ('未激活会员', '注册未激活90,000人（L0）不发放等级权益，仅积分1.0x累计；不计入本方案成本测算分母（分母=活跃会员500,000）'),
    ('年均退货次数', 'B8成本用"覆盖人数×年均退货次数×单均补贴×80%"测算口径，退货次数为站点历史均值非承诺值'),
    ('AE站上线', 'AE站权益按2026-06上线口径全量配置；上线前斋月权益包仅做规则预配置不计入2026年度成本测算（成本按全年12个月口径，AE上线后首年按10个月折算另行申报）'),
]


def fmt(v):
    if isinstance(v, float) and v == int(v):
        return f'{v:,.0f}'
    if isinstance(v, float):
        return f'{v:,.2f}'
    return f'{v:,}' if isinstance(v, int) else str(v)


def fmt_money(v):
    return f'{v:,.2f}'


def write_table(ws, title, headers, rows, widths, header_row=2):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=header_row, column=c, value=h)
    style_header(ws, header_row, len(headers))
    for r, row in enumerate(rows, header_row + 1):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    autowidth(ws, widths)
    wrap_all(ws, min_row=header_row)
    ws.freeze_panes = ws.cell(row=header_row + 1, column=1)


def new_book():
    wb = openpyxl.Workbook()
    return wb, wb.active


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


def site_row_values(s, extra=None):
    code, name, ch, cur, fx, tax, taxnote, total, pct, spend, retcnt, l1, l2, l3 = s
    base = [code, name, ch, cur, fx, tax, taxnote, total, l1, l2, l3, spend, retcnt]
    return base + (extra or [])


# ---------- 附件01 站点与会员规模 ----------
def build_attachment1():
    wb, ws = new_book()
    ws.title = '站点主数据'
    rows = [site_row_values(s) for s in SITES]
    rows.append(['合计', '跨境6站点', '—', '—', '—', '—', '—', TOTAL_MEMBERS,
                 sum(s[11] for s in SITES), sum(s[12] for s in SITES), sum(s[13] for s in SITES),
                 '—', '—'])
    write_table(ws, f'棉朵BloomBaby · {PROJECT} · 附件01 跨境站点与会员规模底表（基准日{BASE_DATE}，汇率锚{FX_ANCHOR}）',
                ['站点编码', '站点', '渠道', '币种', '汇率(CNY)', '税率口径', '税率与合规说明',
                 '活跃会员数', 'L1银卡', 'L2金卡', 'L3钻卡', '年均消费额(本地币/人/年)', '年均退货次数(次/人/年)'],
                rows, [10, 14, 26, 8, 10, 10, 60, 12, 10, 10, 10, 20, 18])
    ws = wb.create_sheet('会员规模汇总')
    rows = [
        ('活跃会员总数', TOTAL_MEMBERS, '6站点活跃会员合计（近12月≥1单）'),
        ('L1银卡合计', sum(s[11] for s in SITES), '占活跃会员58.4%'),
        ('L2金卡合计', sum(s[12] for s in SITES), '占活跃会员30.2%'),
        ('L3钻卡合计', sum(s[13] for s in SITES), '占活跃会员11.4%'),
        ('注册未激活会员', INACTIVE_REGISTERED, 'L0普通会员，仅积分1.0x，不发放等级权益'),
        ('注册会员总数', TOTAL_MEMBERS + INACTIVE_REGISTERED, '活跃+未激活'),
    ]
    write_table(ws, '会员规模汇总（分层勾稽：L1+L2+L3=活跃总数）',
                ['指标', '人数', '说明'], rows, [22, 14, 50])
    ws = wb.create_sheet('口径说明')
    rows = [
        ('活跃会员口径', '近12个完整自然月内有≥1笔有效订单的注册会员；未激活会员不计入等级权益发放与成本测算'),
        ('分层口径', '按升级门槛达标结果分层；尾差归L3钻卡保证L1+L2+L3=站点活跃会员数'),
        ('汇率口径', f'各币种兑人民币汇率锚定{FX_ANCHOR}（USD7.10/EUR7.80/GBP9.15/MXN0.41/THB0.20/AED1.93），成本测算统一折CNY'),
        ('税率口径', 'US=销售税税前抵扣；EU/UK/MX/TH/AE=含税价（VAT/IVA）口径，详见附件04'),
        ('权益成本口径', '货币权益成本=应发量×使用率×单位成本（本地币）×汇率；积分权益只计倍率增量部分'),
        ('数据噪声声明', '年均消费额/退货次数为站点近12月会员均值测算口径，非逐人明细；权益配置以测算口径为准'),
    ]
    write_table(ws, '口径说明', ['口径项', '声明'], rows, [16, 110])
    save_wb(wb, os.path.join(ATT, '附件01_跨境站点与会员规模底表.xlsx'))


# ---------- 附件02 等级规则与权益目录 ----------
def build_attachment2():
    wb, ws = new_book()
    ws.title = '等级规则'
    write_table(ws, f'棉朵BloomBaby · {PROJECT} · 附件02 会员等级规则（升级/保级/降级/权益生效全链）',
                ['规则项', '评估/考核口径', '判定与生效'], LEVEL_RULES, [14, 52, 76])
    ws = wb.create_sheet('升级门槛')
    rows = []
    for lvl, ths in THRESHOLDS.items():
        for i, s in enumerate(SITES):
            keep = ths[i] * KEEP_RATIO
            rows.append([lvl, s[0], s[1], s[3], f'{ths[i]:,.0f}', f'{keep:,.1f}',
                         '滚动12月含税消费额（本地币）', '每月1日评估/次月1日生效'])
    write_table(ws, '升级门槛与保级线（保级线=门槛×60%，考核=上年1~12月滚动12月口径）',
                ['等级', '站点', '站点名', '币种', '升级门槛(本地币/年)', '保级线(本地币/年)', '考核口径', '生效规则'],
                rows, [10, 8, 16, 8, 18, 18, 30, 22])
    ws = wb.create_sheet('权益目录')
    rows = [(b[0], b[1], b[2], b[3], b[4], b[5]) for b in BENEFITS]
    write_table(ws, '权益目录B1~B8（货币权益5项计成本；非货币/规则权益3项不计直接成本）',
                ['编号', '权益名称', '成本属性', '适用等级', '发放频次/规则', '单位成本口径'],
                rows, [8, 16, 16, 12, 56, 56])
    ws = wb.create_sheet('等级权益映射')
    # L0~L3 × B1~B8
    map_rows = [
        ('B1 免运费券', '—', '4张/年（季度）', '8张/年', '12张/年'),
        ('B2 生日礼券', '—', '1张/年×1.0系数', '1张/年×1.5系数', '1张/年×2.0系数'),
        ('B3 专属券包', '—', '—', '2包/年', '4包/年'),
        ('B4 积分倍率', '1.0x', '1.2x', '1.5x', '2.0x'),
        ('B5 新品优先购', '—', '—', '✓', '✓'),
        ('B6 客服通道', '普通客服', '标准客服', '工作日优先', '7×24专属人工'),
        ('B7 积分有效期', '12个月', '12个月', '18个月', '24个月'),
        ('B8 退货运费补贴', '—', '—', '运费×80%', '运费×80%'),
    ]
    write_table(ws, '权益×等级全局映射矩阵（本地化面额/币种见附件03）',
                ['权益', 'L0普通', 'L1银卡', 'L2金卡', 'L3钻卡'], map_rows, [18, 12, 20, 20, 20])
    ws = wb.create_sheet('发放批次与勾稽')
    rows = [(r[0], r[1], r[2]) for r in ISSUE_RULES]
    write_table(ws, '发放批次规则（批次号幂等，名单=T-2日等级有效会员快照）',
                ['批次', '权益', '发放规则'], rows, [8, 16, 100])
    ws2 = wb.create_sheet('应发-实发勾稽')
    rows = [(r[0], r[1]) for r in RECON_FORMULA]
    write_table(ws2, '应发-实发勾稽公式与异常判例处理SOP',
                ['环节', '口径'], rows, [14, 110])
    ws3 = wb.create_sheet('判例库')
    rows = [(r[0], r[1]) for r in CASE_EXAMPLES]
    write_table(ws3, '漏发/错发/重发判例库（示例口径，执行期按同规则登记）',
                ['判例', '情景与处理'], rows, [18, 110])
    save_wb(wb, os.path.join(ATT, '附件02_会员等级规则与权益目录.xlsx'))


# ---------- 附件03 各站点权益本地化参数 ----------
def build_attachment3():
    wb, ws = new_book()
    ws.title = '本地化参数矩阵'
    headers = ['站点', '币种', '汇率(CNY)',
               'B1单张运费补贴(本地币)', 'B1使用率',
               'B2生日礼基础面额(本地币)', 'B2等级系数', 'B2使用率',
               'B3券面额(本地币)', 'B3使用率',
               'B4积分倍率L1/L2/L3', 'B8年均退货次数', 'B8单均退货运费(本地币)', 'B8补贴比例']
    rows = []
    for s in SITES:
        p = LOCAL[s[0]]
        rows.append([s[0], s[3], s[4], p['ship_cost'], p['ship_use'], p['bday'],
                     '1.0/1.5/2.0', BIRTHDAY_USE, p['coupon'], p['coupon_use'],
                     '1.2x/1.5x/2.0x', p['ret_cnt'], p['ret_cost'], B8_RATIO])
    write_table(ws, '棉朵BloomBaby · 跨境会员权益本地化参数表（面额/使用率/退货口径，税费口径见附件04）',
                headers, rows, [8, 8, 10, 18, 10, 18, 12, 10, 14, 10, 16, 14, 18, 12])
    ws = wb.create_sheet('权益差异说明')
    rows = [
        ('US', '免运费补贴按履约地平均运费$4.4核算；券面额为税前抵扣口径；B1使用率40%为成熟站保守口径'),
        ('EU-DE', '面额按欧元区消费力下调（B2基础€10）；VAT19%含税价口径；使用率45%'),
        ('UK', '面额较欧元区再下调（B2基础£8）；VAT20%；使用率42%'),
        ('MX', '西语市场面额本地化为MXN$150~180；IVA16%含税口径；拉新期使用率50~55%上浮'),
        ('TH', '东南亚试点面额฿120~150；VAT7%；使用率45~52%按拉新目标设定'),
        ('AE', '中东站面额AED40~50；VAT5%；2026-06上线，使用率按55~58%拉新目标设定并预留法务审核'),
        ('B5/B6/B7', '新品优先购/客服通道/积分有效期为非货币或规则权益，各站适用等级一致，AE站客服为阿/英双语规划项'),
    ]
    write_table(ws, '各站点权益差异化说明（面额随本地消费力与币值锚定，不做汇率平价换算）',
                ['站点', '差异化说明'], rows, [10, 110])
    save_wb(wb, os.path.join(ATT, '附件03_各站点权益本地化参数表.xlsx'))


# ---------- 附件04 汇率税费与预算口径 ----------
def build_attachment4():
    wb, ws = new_book()
    ws.title = '汇率表'
    rows = [(s[3], s[0], s[1], s[4], FX_ANCHOR, '成本测算折CNY统一用此汇率') for s in SITES]
    write_table(ws, f'汇率锚定表（{FX_ANCHOR}；敏感性±5%统一情形测算）',
                ['币种', '站点', '站点名', '兑CNY汇率', '锚定', '用途'], rows, [8, 8, 16, 12, 12, 40])
    ws = wb.create_sheet('税费口径')
    rows = [(s[0], s[3], s[5], s[6],
             '券面额税前抵扣；成本按面额×使用率' if s[0] == 'US' else '含税价折算；成本按面额×使用率') for s in SITES]
    write_table(ws, '各站税费口径与权益成本影响（同一权益在不同站点含税/不含税口径不同）',
                ['站点', '币种', '税率口径', '法规与说明', '对权益成本影响'], rows, [8, 8, 10, 70, 40])
    ws = wb.create_sheet('成本折算公式')
    rows = [
        ('货币权益成本(本地币)', 'B1=应发张数×使用率×单张运费补贴；B2=Σ人数×基础面额×等级系数×60%；B3=发放张数×券面额×使用率；B4=人数×年消费额×0.8%×(倍率−1)×55%；B8=覆盖人数×退货次数×单均运费×80%'),
        ('折算CNY', '成本(本地币)×站点汇率(CNY)；分项汇总→站点合计→全站合计'),
        ('应发量口径', '名单=T-2日等级有效会员快照；张数/包数/次数按等级映射表'),
        ('预算上限', f'权益预算总盘子=¥{BUDGET_CAP:,.0f}（2025跨境GMV¥{GMV_2025_CNY/1e8:.0f}亿×4.6%取整）；基准成本须≤盘子'),
        ('敏感性口径', '全部汇率同向±5%近似情形（分币种波动由预算余量吸收）；成本与汇率线性相关'),
        ('非货币权益', 'B5优先购/B6客服通道/B7积分有效期不计直接成本，履约成本已含活动/客服预算'),
    ]
    write_table(ws, '成本折算与预算口径', ['口径项', '声明'], rows, [20, 110])
    ws = wb.create_sheet('预算与敏感性')
    rows = [
        ('权益预算总盘子', f'¥{BUDGET_CAP:,.0f}', '2025跨境GMV¥24亿×4.6%取整，经海外运营中心+财务部联合审批'),
        ('基准情形成本', f'¥{GRAND_CNY:,.2f}', f'6站点×5项货币权益折算CNY合计；占盘子{BUDGET_UTIL*100:.2f}%'),
        ('汇率+5%压力情形', f'¥{GRAND_UP:,.2f}', f'占盘子{GRAND_UP/BUDGET_CAP*100:.2f}%；余量¥{BUDGET_CAP-GRAND_UP:,.2f}'),
        ('汇率−5%情形', f'¥{GRAND_DOWN:,.2f}', f'占盘子{GRAND_DOWN/BUDGET_CAP*100:.2f}%'),
        ('权益成本率(参考)', f'{GRAND_CNY/GMV_2025_CNY*100:.2f}%', '基准成本÷2025跨境GMV¥24亿（背景参考，非预算依据）'),
        ('人均权益成本', f'¥{COST_PER_MEMBER:,.2f}/人/年', f'基准成本÷活跃会员{TOTAL_MEMBERS:,}人'),
    ]
    write_table(ws, '本地化预算勾稽与敏感性（程序重算口径）', ['指标', '数值', '说明'], rows, [24, 20, 70])
    save_wb(wb, os.path.join(ATT, '附件04_汇率税费与预算口径.xlsx'))


# ---------- 附件05 本地合规与营销日历 ----------
def build_attachment5():
    wb, ws = new_book()
    ws.title = '合规要点'
    write_table(ws, '棉朵BloomBaby · 跨境会员权益本地化 · 附件05 各站本地合规要点（对权益配置的影响）',
                ['站点', '法规/规范', '合规要点', '对权益配置的影响'], COMPLIANCE, [8, 34, 56, 60])
    ws = wb.create_sheet('营销节点日历')
    write_table(ws, '2026年度跨境营销节点与权益动作（节点日期以当地惯例/观测为准）',
                ['日期', '节点', '适用站点', '权益动作建议'], MARKETING_CALENDAR, [18, 34, 30, 70])
    ws = wb.create_sheet('斋月营销规范')
    rows = [
        ('适用范围', 'AE站全量会员权益；德/英站穆斯林子群权益触达'),
        ('时间窗', '2026年斋月预计2月18日~3月19日（以沙特/阿联酋当地观测为准，执行期以官方公布为准）'),
        ('营销节奏', '白天克制触达、Iftar（开斋）后为活跃高峰；权益推送集中在Iftar后2小时窗口'),
        ('赠品合规', '斋月权益赠品/券面额物料剔除酒精类、猪制品相关物料；优先清真认证或通用母婴物料'),
        ('权益配置', '斋月权益包=B3券面额×1.1+生日礼叠加测试；须经AE本地法务审核后上线'),
        ('开斋节', 'Eid al-Fitr预计2026-03-20，为年内AE站第二大营销节点，配合B2面额×1.5测试'),
    ]
    write_table(ws, '中东斋月营销规范（AE站专项）', ['项目', '规范'], rows, [14, 110])
    save_wb(wb, os.path.join(ATT, '附件05_本地合规与营销日历.xlsx'))


# ---------- 交付物 ----------
def build_deliverable():
    wb, ws = new_book()
    ws.title = '项目总览'
    rows = [
        ('方案编号', f'{PROJECT}-LOC-V1.0'),
        ('任务', '棉朵BloomBaby跨境会员权益本地化规则配置（配置会员权益规则）'),
        ('范围', '跨境6站点（US/EU-DE/UK/MX/TH/AE）；国内站点权益矩阵不在本方案（国内口径另行配置）'),
        ('基准日', f'{BASE_DATE}（会员规模与汇率锚{FX_ANCHOR}）'),
        ('活跃会员', f'{TOTAL_MEMBERS:,}人（L1 {sum(s[11] for s in SITES):,}/L2 {sum(s[12] for s in SITES):,}/L3 {sum(s[13] for s in SITES):,}）；未激活注册{INACTIVE_REGISTERED:,}人不发等级权益'),
        ('权益项', 'B1免运费券/B2生日礼券/B3专属券包/B4积分倍率/B5优先购/B6客服/B7积分有效期/B8退货补贴'),
        ('预算', f'总盘子¥{BUDGET_CAP:,.0f}；基准成本¥{GRAND_CNY:,.2f}（{BUDGET_UTIL*100:.2f}%）；FX±5%区间¥{GRAND_DOWN:,.2f}~¥{GRAND_UP:,.2f}'),
        ('核心结论', '6站点本地化矩阵全部落位；成本测算可复算；预算勾稽通过；本地合规要点逐站覆盖'),
    ]
    write_table(ws, '棉朵BloomBaby《跨境会员权益本地化规则配置方案》Sheet1 项目总览',
                ['字段', '内容'], rows, [16, 110])

    ws = wb.create_sheet('站点与会员规模')
    rows = [site_row_values(s) for s in SITES]
    rows.append(['合计', '跨境6站点', '—', '—', '—', '—', '—', TOTAL_MEMBERS,
                 sum(s[11] for s in SITES), sum(s[12] for s in SITES), sum(s[13] for s in SITES), '—', '—'])
    write_table(ws, 'Sheet2 站点与会员规模（分层人数=活跃会员×占比，尾差归L3）',
                ['站点', '站点名', '渠道', '币种', '汇率', '税率口径', '税率说明',
                 '活跃会员', 'L1', 'L2', 'L3', '年均消费额(本地币)', '年均退货次数'],
                rows, [8, 14, 24, 8, 8, 10, 50, 12, 10, 10, 10, 18, 14])

    ws = wb.create_sheet('等级规则')
    rows = [(r[0], r[1], r[2]) for r in LEVEL_RULES]
    write_table(ws, 'Sheet3 等级规则（升级月评/月生效；保级年考核/3-1生效；降级每次最多一级）',
                ['规则项', '口径', '判定与生效'], rows, [14, 52, 80])
    # 门槛表附后
    th_rows = []
    for lvl, ths in THRESHOLDS.items():
        for i, s in enumerate(SITES):
            th_rows.append([lvl, s[0], s[3], f'{ths[i]:,.0f}', f'{ths[i]*KEEP_RATIO:,.1f}'])
    start = len(rows) + 4
    for c, h in enumerate(['等级', '站点', '币种', '升级门槛(本地币/年)', '保级线(=门槛×60%)'], 1):
        ws.cell(row=start, column=c, value=h)
    style_header(ws, start, 5)
    for r, row in enumerate(th_rows, start + 1):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    wrap_all(ws, min_row=start)

    ws = wb.create_sheet('权益等级矩阵')
    map_rows = [
        ('B1 免运费券', '—', '4张/年（季度）', '8张/年', '12张/年'),
        ('B2 生日礼券', '—', '1张/年×1.0', '1张/年×1.5', '1张/年×2.0'),
        ('B3 专属券包', '—', '—', '2包/年', '4包/年'),
        ('B4 积分倍率', '1.0x', '1.2x', '1.5x', '2.0x'),
        ('B5 新品优先购', '—', '—', '✓', '✓'),
        ('B6 客服通道', '普通', '标准', '工作日优先', '7×24专属'),
        ('B7 积分有效期', '12月', '12月', '18月', '24月'),
        ('B8 退货运费补贴', '—', '—', '运费×80%', '运费×80%'),
    ]
    write_table(ws, 'Sheet4 权益×等级全局矩阵（面额/币种本地化见Sheet5）',
                ['权益', 'L0', 'L1银', 'L2金', 'L3钻'], map_rows, [18, 10, 20, 20, 20])

    ws = wb.create_sheet('站点权益矩阵')
    headers = ['站点', '币种', 'B1运费补贴/张', 'B1使用率', 'B2生日面额(基础)', 'B2系数', 'B3券面额', 'B3使用率', 'B4倍率', 'B8退货补贴口径']
    rows = []
    for s in SITES:
        p = LOCAL[s[0]]
        rows.append([s[0], s[3], p['ship_cost'], p['ship_use'], p['bday'], '1.0/1.5/2.0',
                     p['coupon'], p['coupon_use'], '1.2/1.5/2.0x',
                     f"退货次数{p['ret_cnt']}/年×单均运费{p['ret_cost']}×80%"])
    write_table(ws, 'Sheet5 各站点权益本地化矩阵（币种/面额/使用率/税费口径差异；税费口径见Sheet7）',
                headers, rows, [8, 8, 14, 10, 16, 10, 12, 10, 12, 40])

    ws = wb.create_sheet('成本测算与预算')
    headers = ['站点', '币种', 'B1免运费券', 'B2生日礼券', 'B3专属券包', 'B4积分增量', 'B8退货补贴', '合计(CNY)']
    rows = []
    bnames = {'B1': 'B1免运费券', 'B2': 'B2生日礼券', 'B3': 'B3专属券包', 'B4': 'B4积分增量', 'B8': 'B8退货补贴'}
    for s in SITES:
        code = s[0]
        costs = site_costs(s)
        row = [code, s[3]]
        for b in ('B1', 'B2', 'B3', 'B4', 'B8'):
            row.append(f"{costs[b]['cost']:,.2f} {s[3]}→¥{costs[b]['cost']*s[4]:,.2f}")
        row.append(f'¥{SITE_TOTAL_CNY[code]:,.2f}')
        rows.append(row)
    rows.append(['合计', '—'] + ['—'] * 5 + [f'¥{GRAND_CNY:,.2f}'])
    rows.append(['预算勾稽', '—', f'总盘子¥{BUDGET_CAP:,.0f}', f'利用率{BUDGET_UTIL*100:.2f}%',
                 f'FX+5%→¥{GRAND_UP:,.2f}', f'FX−5%→¥{GRAND_DOWN:,.2f}', 'PASS', ''])
    write_table(ws, f'Sheet6 成本测算与本地化预算（分站点×权益→CNY；非货币权益B5/B6/B7不计直接成本）',
                headers, rows, [8, 8, 30, 30, 30, 30, 30, 18])

    ws = wb.create_sheet('汇率税费口径')
    rows = [(s[3], s[0], s[4], s[5], s[6]) for s in SITES]
    write_table(ws, 'Sheet7 汇率折算与税费口径（锚定2025-10均值；US税前抵扣 vs 他站含税价）',
                ['币种', '站点', '兑CNY汇率', '税率口径', '说明'], rows, [8, 8, 12, 10, 80])

    ws = wb.create_sheet('本地合规核对')
    write_table(ws, 'Sheet8 本地合规核对（法规→权益配置影响；斋月规范见附件05专项）',
                ['站点', '法规/规范', '合规要点', '对权益配置的影响'], COMPLIANCE, [8, 34, 56, 60])

    ws = wb.create_sheet('发放与勾稽')
    rows = [(r[0], r[1], r[2]) for r in ISSUE_RULES]
    write_table(ws, 'Sheet9 发放批次规则与应发-实发勾稽（Q1批B1应发=765,000张示例）',
                ['批次', '权益', '发放规则'], rows, [8, 16, 100])
    # 应发-实发勾稽子表（环节/口径两列，口径文本跨B:C合并）
    hdr_row = len(rows) + 4
    ws.cell(row=hdr_row - 1, column=1, value='应发-实发勾稽公式与异常判例处理SOP')
    ws.cell(row=hdr_row, column=1, value='环节')
    ws.cell(row=hdr_row, column=2, value='口径')
    ws.merge_cells(start_row=hdr_row, start_column=2, end_row=hdr_row, end_column=3)
    style_header(ws, hdr_row, 1)
    ws.cell(row=hdr_row, column=2).font = HDR_FONT
    ws.cell(row=hdr_row, column=2).fill = HDR_FILL
    for i, rec in enumerate(RECON_FORMULA):
        r = hdr_row + 1 + i
        ws.cell(row=r, column=1, value=rec[0])
        ws.cell(row=r, column=2, value=rec[1])
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
    wrap_all(ws, min_row=hdr_row - 1)

    ws = wb.create_sheet('口径说明')
    write_table(ws, 'Sheet10 口径说明与边界判例', ['口径项', '声明'], BOUNDARY, [18, 110])
    save_wb(wb, os.path.join(DEL, '跨境会员权益本地化规则配置方案.xlsx'))


def write_stats():
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby跨境会员权益本地化规则配置：6站点权益差异化矩阵+币种汇率税费口径+成本测算与本地化预算勾稽',
        'project': PROJECT,
        'meta': {
            'meta_hit': False,
            'skill_desc': '',
            'roles': '',
            'ability_options': '',
            'ability_pick': [],
            'note': 'P2无参考包，meta全部留空，领题后回填（spec-pending）',
        },
        'members': {
            'active_total': TOTAL_MEMBERS,
            'inactive_registered': INACTIVE_REGISTERED,
            'tier_totals': {
                'L1': sum(s[11] for s in SITES),
                'L2': sum(s[12] for s in SITES),
                'L3': sum(s[13] for s in SITES),
            },
            'sites': [
                {'code': s[0], 'name': s[1], 'channel': s[2], 'currency': s[3],
                 'fx_cny': s[4], 'active': s[7], 'l1': s[11], 'l2': s[12], 'l3': s[13],
                 'spend_local': s[9], 'ret_cnt': s[10]} for s in SITES],
        },
        'levels': {
            'upgrade_eval': '每月1日评估滚动12月含税消费额，次月1日生效',
            'keep_eval': '每年1月15日考核上年1~12月，3月1日生效',
            'downgrade': '每次最多降一级；L1→L0；保级线=门槛×60%',
            'thresholds': {lvl: dict(zip([s[0] for s in SITES], ths)) for lvl, ths in THRESHOLDS.items()},
            'keep_ratio': KEEP_RATIO,
        },
        'benefits': {
            'monetary': ['B1', 'B2', 'B3', 'B4', 'B8'],
            'non_monetary': ['B5', 'B6', 'B7'],
            'params': {s[0]: LOCAL[s[0]] for s in SITES},
            'points_mult': POINTS_MULT,
            'points_base_rate': POINTS_BASE_RATE,
            'points_redeem': POINTS_REDEEM,
            'b1_qty_per_year': B1_QTY,
            'b3_qty_per_year': B3_QTY,
            'b8_ratio': B8_RATIO,
        },
        'costs_cny': {
            'per_site': {code: round(v, 2) for code, v in SITE_TOTAL_CNY.items()},
            'per_benefit': {b: round(v, 2) for b, v in BENEFIT_TOTAL_CNY.items()},
            'grand_total': round(GRAND_CNY, 2),
            'cost_per_member': round(COST_PER_MEMBER, 2),
            'cost_vs_gmv': round(GRAND_CNY / GMV_2025_CNY * 100, 4),
        },
        'budget': {
            'cap': BUDGET_CAP,
            'utilization': round(BUDGET_UTIL * 100, 4),
            'fx_up_5pct': round(GRAND_UP, 2),
            'fx_down_5pct': round(GRAND_DOWN, 2),
            'fx_up_utilization': round(GRAND_UP / BUDGET_CAP * 100, 4),
        },
        'issuance': {
            'B1_annual_qty': B1_ANNUAL_QTY,
            'B1_Q1_batch_qty': B1_BATCH_Q1,
            'B2_annual_qty': B2_ANNUAL_QTY,
            'B3_annual_qty': B3_ANNUAL_QTY,
            'batches': [r[1] + '：' + r[2] for r in ISSUE_RULES],
        },
        'compliance': {'rows': len(COMPLIANCE), 'calendar_events': len(MARKETING_CALENDAR), 'ramadan_sheet': True},
        'equations': {
            'tier_split': 'L1+L2+L3=活跃会员（尾差归L3）',
            'b1': '应发=Σ人数×年张数(4/8/12)；成本=应发×使用率×单张运费补贴×汇率',
            'b2': '面额=Σ人数×基础面额×系数(1.0/1.5/2.0)；成本=面额×60%×汇率',
            'b3': '应发=Σ人数×年包数(L2=2/L3=4)；成本=张数×券面额×使用率×汇率',
            'b4': '成本=人数×年消费额×0.8%×(倍率−1)×55%×汇率',
            'b8': '成本=(L2+L3)人数×退货次数×单均运费×80%×汇率',
            'grand': f'Σ分站点Σ分项折CNY={GRAND_CNY:,.2f}',
            'budget': f'{GRAND_CNY:,.2f}/{BUDGET_CAP:,.0f}={BUDGET_UTIL*100:.2f}%',
            'fx_sensitivity': f'±5%→[{GRAND_DOWN:,.2f},{GRAND_UP:,.2f}]',
        },
        'boundary_cases': [b[1] for b in BOUNDARY],
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


def validate():
    # 分层勾稽
    assert TOTAL_MEMBERS == 500_000, TOTAL_MEMBERS
    for s in SITES:
        assert s[11] + s[12] + s[13] == s[7], (s[0], s[11] + s[12] + s[13], s[7])
    assert sum(s[11] for s in SITES) == 292_000
    assert sum(s[12] for s in SITES) == 151_000
    assert sum(s[13] for s in SITES) == 57_000
    # 门槛与保级线
    assert len(THRESHOLDS) == 3 and len(SITES) == 6
    for lvl, ths in THRESHOLDS.items():
        for th in ths:
            assert abs(th * KEEP_RATIO * 10 - round(th * KEEP_RATIO * 10)) < 1e-6
    # 成本口径
    assert len(COST_ROWS) == 6 * 5 + 6   # 6站×5权益+6合计行
    assert abs(sum(BENEFIT_TOTAL_CNY.values()) - GRAND_CNY) < 0.01, (
        sum(BENEFIT_TOTAL_CNY.values()), GRAND_CNY)
    assert abs(sum(SITE_TOTAL_CNY.values()) - GRAND_CNY) < 0.01
    # 应发量勾稽
    assert B1_ANNUAL_QTY == 3_060_000, B1_ANNUAL_QTY
    assert B1_BATCH_Q1 == B1_ANNUAL_QTY // 4 == 765_000, (B1_BATCH_Q1, B1_ANNUAL_QTY)
    assert B2_ANNUAL_QTY == TOTAL_MEMBERS == 500_000
    assert B3_ANNUAL_QTY == 530_000, B3_ANNUAL_QTY
    # 预算勾稽
    assert GRAND_CNY < BUDGET_CAP, (GRAND_CNY, BUDGET_CAP)
    assert GRAND_UP < BUDGET_CAP, (GRAND_UP, BUDGET_CAP)
    assert abs(GRAND_UP - GRAND_CNY * 1.05) < 0.01
    assert abs(GRAND_DOWN - GRAND_CNY * 0.95) < 0.01
    # 抽查单站点数字（防公式漂移）
    us = next(s for s in SITES if s[0] == 'US')
    usc = site_costs(us)
    assert usc['B1']['qty'] == 1_080_000
    assert abs(usc['B1']['cost'] - 1_080_000 * 0.40 * 4.4) < 1e-6
    assert abs(usc['B2']['face'] - (108_000 * 12 + 54_000 * 18 + 18_000 * 24)) < 1e-6
    ae = next(s for s in SITES if s[0] == 'AE')
    assert tier_counts(ae) == {'L1': 10_000, 'L2': 7_000, 'L3': 3_000}
    print(f'validate OK: 会员{TOTAL_MEMBERS:,}+未激活{INACTIVE_REGISTERED:,} '
          f'成本¥{GRAND_CNY:,.2f} 盘子¥{BUDGET_CAP:,.0f} 利用率{BUDGET_UTIL*100:.2f}% '
          f'B1年应发{B1_ANNUAL_QTY:,}张 Q1批{B1_BATCH_Q1:,}张')


def main():
    validate()
    build_attachment1()
    build_attachment2()
    build_attachment3()
    build_attachment4()
    build_attachment5()
    build_deliverable()
    write_stats()
    print(f'done tid={TID} grand_cny={GRAND_CNY:,.2f} util={BUDGET_UTIL*100:.2f}%')


if __name__ == '__main__':
    main()
