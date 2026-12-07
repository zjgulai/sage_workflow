#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037543706365715 匹配交易处置规则（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby 跨境与特殊场景处置规则匹配——保税/直邮/跨境支付通道差异化处置阈值、
#   合规红线（制裁名单/禁运品类×管制国/IP投诉联动）一票否决、处置动作本地化映射、
#   与国内通用规则引擎的差异判例。规则库RC-01~12，处置级L1~L5取最高合成，豁免仅限RC-03。
# 自包含：队列订单、渠道档案、规则、红线清单、判例、动作映射全部内联；样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys, random
from datetime import datetime, timedelta
from collections import OrderedDict, Counter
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
BASE_DT = datetime(2025, 11, 1, 12, 0, 0)   # 处置基准日（双11前处置窗口）
rng = random.Random(20251101)

# ============ 常量：渠道 / 国家 / 汇率 / 红线 ============
CHANNELS = ['保税仓发货', '跨境直邮', '跨境支付通道', '国内渠道']
CHANNEL_W = [28, 30, 32, 10]

# 人工复核金额线（人民币元，贴线归上）：跨境三通道差异化 + 国内对照
REVIEW_LINE = {'保税仓发货': 3000.0, '跨境直邮': 5800.0, '跨境支付通道': 3600.0, '国内渠道': 1500.0}
OBSERVE_LINE = {k: v / 2 for k, v in REVIEW_LINE.items()}   # 观察线=复核线50%（新客判定辅助口径，不单独成规则）

# 国别级制裁名单（OFAC/EU/UN合并清单示例子集，附件04）→ RC-02 直接L5
SANCTIONED = {'朝鲜', '伊朗', '古巴', '叙利亚', '委内瑞拉', '缅甸'}
# 禁运品类管制国（非国别制裁，RC-03 专用；含制裁国以覆盖全部管制口径）→ L4
CONTROLLED = {'俄罗斯', '白俄罗斯', '阿富汗', '伊拉克', '利比亚', '苏丹', '尼加拉瓜'}
CONTROLLED_ALL = CONTROLLED | SANCTIONED
# 禁运品类集（母婴电商视角的两用/管制物资）
RESTRICTED_CATS = {'卫星电话配件', '无人机及云台', '管制化学品', '大容量锂电池组', '军用器材', '测绘仪器'}
# 人道主义/政府间豁免标记（RC-11，仅豁免RC-03）
EXEMPT_SPECIAL = {'人道主义物资', '政府间采购'}

NORMAL_COUNTRIES = ['美国', '英国', '德国', '法国', '日本', '澳大利亚', '加拿大',
                    '新加坡', '马来西亚', '泰国', '越南', '巴西', '印度', '阿联酋',
                    '沙特', '韩国', '意大利', '西班牙', '荷兰', '瑞士', '中国香港', '中国台湾']
SPECIAL_COUNTRIES = sorted(SANCTIONED | CONTROLLED)   # 全部走USD结算
COUNTRY_CUR = {c: 'USD' for c in SPECIAL_COUNTRIES}
COUNTRY_CUR.update({'美国': 'USD', '英国': 'GBP', '德国': 'EUR', '法国': 'EUR', '日本': 'JPY',
                    '澳大利亚': 'AUD', '加拿大': 'CAD', '新加坡': 'SGD', '马来西亚': 'MYR',
                    '泰国': 'THB', '越南': 'VND', '巴西': 'BRL', '印度': 'INR', '阿联酋': 'AED',
                    '沙特': 'SAR', '韩国': 'KRW', '意大利': 'EUR', '西班牙': 'EUR', '荷兰': 'EUR',
                    '瑞士': 'CHF', '中国香港': 'HKD', '中国台湾': 'TWD', '中国': 'CNY'})
RATE = {'USD': 7.20, 'GBP': 9.20, 'EUR': 7.80, 'JPY': 0.048, 'AUD': 4.80, 'CAD': 5.30,
        'SGD': 5.40, 'MYR': 1.55, 'THB': 0.20, 'VND': 0.00028, 'BRL': 1.45, 'INR': 0.086,
        'AED': 1.96, 'SAR': 1.92, 'KRW': 0.0054, 'CHF': 8.10, 'HKD': 0.92, 'TWD': 0.22, 'CNY': 1.0}

BABY_CATS = ['纸尿裤', '奶粉', '辅食', '洗护', '玩具', '出行装备', '孕产用品', '童装']
SUSPECT_CATS = ['卫星电话配件', '无人机及云台', '管制化学品', '大容量锂电池组',
                '军用器材', '测绘仪器', '图书音像', '化妆品']
SPECIALS = ['无', '无', '无', '无', '人道主义物资', '政府间采购', '预售定金', '礼品卡']
PAY_BY_CHANNEL = {'保税仓发货': '保税综试区跨境支付', '跨境直邮': '国际物流直邮通道',
                  '跨境支付通道': None, '国内渠道': '国内第三方支付'}
PAY_XB = ['PayPal', '境外信用卡(Visa/Mastercard)', '境外电子钱包', '国际支付聚合(空中云汇)']
PERSONAL_LIST = ['SAN-P-001 伊万·彼得罗夫(俄籍)', 'SAN-P-002 阿卜杜拉·卡里米(伊朗籍)',
                 'SAN-P-003 金正淑(朝鲜籍)', 'SAN-P-004 穆罕默德·侯赛因(叙利亚籍)']

ORDERS = []


def pick_weighted(items, weights):
    return rng.choices(items, weights=weights, k=1)[0]


def mkorder(oid, buyer, dt, channel, country, cny, cat, **kw):
    ccy = COUNTRY_CUR[country]
    orig = round(cny / RATE[ccy], 2) if ccy != 'CNY' else round(cny, 2)
    if channel == '跨境支付通道':
        pay = rng.choice(PAY_XB)
    else:
        pay = PAY_BY_CHANNEL[channel]
    o = dict(oid=oid, buyer=buyer, dt=dt, channel=channel, country=country,
             cny=round(cny, 2), orig=orig, ccy=ccy, cat=cat, pay=pay,
             ip_country=kw.get('ip_country', country),
             reg_days=kw.get('reg_days', 400), o24=kw.get('o24', 0),
             cb=kw.get('cb', 0), refund_pct=kw.get('refund_pct', 5.0),
             same_addr=kw.get('same_addr', 1), list_hit=kw.get('list_hit', '无'),
             complaint=kw.get('complaint', '无'), special=kw.get('special', '无'),
             src=kw.get('src', '风控命中'))
    ORDERS.append(o)
    return o


# ============ 14 个工程判例订单（附件04判例清单对应） ============
E = []
def edge(oid, buyer, dt, channel, country, cny, cat, note, **kw):
    kw['src'] = '判例工程样本'
    o = mkorder(oid, buyer, dt, channel, country, cny, cat, **kw)
    E.append((oid, note, o))
    return o

# E01 直邮金额贴线归上：cny=5800.00 恰等于直邮复核线 → RC-05 L3
edge('FX-0001', 'FXB-0001', BASE_DT - timedelta(hours=5), '跨境直邮', '美国', 5800.00,
     '纸尿裤', '直邮金额贴线', reg_days=400, o24=1, refund_pct=4.0)
# E02 同额跨渠道差异：保税仓 cny=3800≥3000 → L3；同额走直邮<5800不触发、走跨境支付≥3600触发
edge('FX-0002', 'FXB-0002', BASE_DT - timedelta(hours=9), '保税仓发货', '德国', 3800.00,
     '奶粉', '同额跨渠道阈值差异（保税线3000/直邮线5800/跨境支付线3600）',
     reg_days=520, o24=0, refund_pct=6.0, ip_country='德国')
# E03 制裁国别级红线：收货国=伊朗（国别制裁），收件人不在个人名单 → RC-02 仍L5冻结
edge('FX-0003', 'FXB-0003', BASE_DT - timedelta(hours=3), '跨境直邮', '伊朗', 1200.00,
     '纸尿裤', '制裁国别级红线（国别命中即冻结，不要求个人名单）',
     reg_days=800, o24=0, refund_pct=2.0, ip_country='伊朗')
# E04 IP投诉已结案-驳回 → RC-04不触发 → L1放行（边界判例）
edge('FX-0004', 'FXB-0004', BASE_DT - timedelta(hours=7), '保税仓发货', '法国', 1500.00,
     '辅食', 'IP投诉已结案-驳回不触发冻结', reg_days=600, o24=0,
     refund_pct=3.0, complaint='已结案-驳回')
# E05 IP投诉未结 → RC-04 L5冻结待法务
edge('FX-0005', 'FXB-0005', BASE_DT - timedelta(hours=2), '跨境支付通道', '美国', 2600.00,
     '玩具', 'IP投诉未结→冻结待法务', reg_days=350, o24=1, refund_pct=8.0,
     complaint='未结投诉')
# E06 禁运品类×管制国（非制裁）：卫星电话配件+俄罗斯 → RC-03 L4拦截
edge('FX-0006', 'FXB-0006', BASE_DT - timedelta(hours=4), '跨境支付通道', '俄罗斯', 980.00,
     '卫星电话配件', '禁运品类×管制国→L4拦截', reg_days=500, o24=0,
     refund_pct=1.0, ip_country='俄罗斯')
# E07 禁运品类×非管制国：无人机及云台+美国 → RC-03 L3人工复核
edge('FX-0007', 'FXB-0007', BASE_DT - timedelta(hours=6), '保税仓发货', '美国', 1500.00,
     '无人机及云台', '禁运品类×非管制国→L3人工复核', reg_days=450, o24=0,
     refund_pct=2.5, ip_country='美国')
# E08 豁免判例：人道主义物资+卫星电话配件+俄罗斯 → RC-03由L4降为L3+合规报备（不豁免L5）
edge('FX-0008', 'FXB-0008', BASE_DT - timedelta(hours=8), '跨境直邮', '俄罗斯', 2100.00,
     '卫星电话配件', '人道主义豁免：RC-03 L4→L3+报备', reg_days=700,
     o24=0, refund_pct=0.0, ip_country='俄罗斯', special='人道主义物资')
# E09 地理不一致×跨境支付：IP属地越南≠收货国美国 → RC-06 L4；同信号走保税仓仅L2
edge('FX-0009', 'FXB-0009', BASE_DT - timedelta(hours=10), '跨境支付通道', '美国', 2400.00,
     '出行装备', 'IP属地≠收货国×跨境支付→L4（保税仓同信号仅L2）',
     reg_days=200, o24=1, refund_pct=12.0, ip_country='越南')
# E10 新客大额从严：注册25天<30 + 保税cny=3200≥3000 → RC-05 L3 + RC-08升级L4
edge('FX-0010', 'FXB-0010', BASE_DT - timedelta(hours=11), '保税仓发货', '日本', 3200.00,
     '奶粉', '新客(<30天)大额→RC-08从严L4', reg_days=25, o24=2,
     refund_pct=5.0, ip_country='日本')
# E11 极端高频：近24h=8单 → RC-07 L3（同时UTC 3点夜间档L2被取高）
edge('FX-0011', 'FXB-0011', BASE_DT.replace(hour=3, minute=20), '跨境直邮', '泰国', 1750.00,
     '纸尿裤', '近24h≥8单→L3（夜间≥3档L2取高）', reg_days=300, o24=8,
     refund_pct=15.0, ip_country='泰国')
# E12 退款率贴线：refund=30.0% 恰不>30% → 仅L2（>20%档），不触发L3 —— 归下边界
edge('FX-0012', 'FXB-0012', BASE_DT - timedelta(hours=13), '保税仓发货', '韩国', 1900.00,
     '洗护', '退款率30.0%贴线归下：仅L2不触发L3', reg_days=260,
     o24=0, refund_pct=30.0, ip_country='韩国')
# E13 多规则合成取高：跨境支付 cny=4000≥3600(L3) + IP不一致(L4) + 拒付1(L2) → L4
edge('FX-0013', 'FXB-0013', BASE_DT - timedelta(hours=14), '跨境支付通道', '美国', 4000.00,
     '婴儿车（出行装备）', '多规则命中合成取最高级L4', reg_days=300, o24=2,
     refund_pct=18.0, cb=1, ip_country='英国')
# E14 国内渠道对照：cny=1600≥国内线1500 → L3；同额保税仓<3000不触发 —— 与T7国内口径差异判例
edge('FX-0014', 'FXB-0014', BASE_DT - timedelta(hours=16), '国内渠道', '中国', 1600.00,
     '纸尿裤', '国内对照单：国内线1500触发L3，同额保税仓不触发',
     reg_days=500, o24=0, refund_pct=4.0, ip_country='中国')

EDGE_EXPECT = {
    'FX-0001': ('L3', ['RC-05']),
    'FX-0002': ('L3', ['RC-05']),
    'FX-0003': ('L5', ['RC-02']),
    'FX-0004': ('L1', []),
    'FX-0005': ('L5', ['RC-04']),
    'FX-0006': ('L4', ['RC-03']),
    'FX-0007': ('L3', ['RC-03']),
    'FX-0008': ('L3', ['RC-03']),
    'FX-0009': ('L4', ['RC-06']),
    'FX-0010': ('L4', ['RC-05', 'RC-08']),
    'FX-0011': ('L3', ['RC-07']),
    'FX-0012': ('L2', ['RC-09']),
    'FX-0013': ('L4', ['RC-05', 'RC-06', 'RC-09']),
    'FX-0014': ('L3', ['RC-05']),
}

# ============ 随机风控命中订单 106 笔 ============
def rand_country(channel):
    if channel == '国内渠道':
        return '中国'
    r = rng.random()
    if r < 0.085:
        return pick_weighted(sorted(SANCTIONED), [4, 3, 2, 2, 3, 2])
    if r < 0.16:
        return pick_weighted(sorted(CONTROLLED), [4, 3, 2, 2, 2, 1, 1])
    return pick_weighted(NORMAL_COUNTRIES, [14, 9, 8, 7, 8, 7, 6, 5, 5, 4, 4, 4, 4, 3, 3, 4, 3, 3, 3, 3, 3, 2])


def rand_amount(channel):
    if channel == '国内渠道':
        return round(rng.uniform(200, 3200), 2)
    r = rng.random()
    if r < 0.55:
        return round(rng.uniform(180, 2600), 2)
    if r < 0.85:
        return round(rng.uniform(2600, 5800), 2)
    return round(rng.uniform(5800, 12800), 2)


def rand_cat():
    if rng.random() < 0.075:
        return rng.choice(SUSPECT_CATS)
    return rng.choice(BABY_CATS)


seq = 15
n_rand = 106
for i in range(n_rand):
    oid = f'FX-{seq:04d}'; seq += 1
    channel = pick_weighted(CHANNELS, CHANNEL_W)
    country = rand_country(channel)
    cny = rand_amount(channel)
    cat = rand_cat()
    # 特殊标记：人道主义/政府间稀少；预售/礼品卡信息性
    special = pick_weighted(SPECIALS, [78, 78, 78, 78, 4, 4, 5, 5])
    # IP投诉联动
    complaint = rng.choices(['无', '未结投诉', '已结案-成立', '已结案-驳回'],
                            weights=[92, 2.5, 2.5, 3], k=1)[0]
    # 名单命中（个人名单，极少）
    list_hit = '个人名单' if rng.random() < 0.008 else '无'
    # 地理不一致
    if channel == '国内渠道':
        ip = '中国' if rng.random() < 0.97 else pick_weighted(NORMAL_COUNTRIES[:8], [1]*8)
    else:
        ip = country if rng.random() < 0.84 else pick_weighted(
            NORMAL_COUNTRIES + SPECIAL_COUNTRIES, [1]*len(NORMAL_COUNTRIES) + [1]*len(SPECIAL_COUNTRIES))
    # 行为字段
    reg_days = int(rng.choices([rng.randint(5, 29), rng.randint(30, 89), rng.randint(90, 400),
                                rng.randint(401, 1400)], weights=[8, 18, 40, 34], k=1)[0])
    o24 = int(rng.choices([0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10],
                          weights=[30, 22, 16, 10, 7, 5, 4, 3, 3, 3, 2], k=1)[0])
    cb = int(rng.choices([0, 0, 0, 0, 0, 0, 1, 2, 3], weights=[55, 55, 55, 55, 55, 55, 20, 12, 8], k=1)[0])
    refund_pct = round(rng.choices([rng.uniform(0, 10), rng.uniform(10, 20), rng.uniform(20, 30),
                                    rng.uniform(30, 45)], weights=[55, 22, 15, 8], k=1)[0], 1)
    same_addr = int(rng.choices([0, 1, 2, 3, 4, 5, 6, 8], weights=[30, 25, 18, 12, 7, 4, 3, 1], k=1)[0])
    utc_h = int(rng.choices([rng.randint(0, 5), rng.randint(6, 23)], weights=[22, 78], k=1)[0])
    dt = BASE_DT - timedelta(days=rng.randint(0, 6), hours=rng.randint(0, 20), minutes=rng.randint(0, 59))
    if rng.random() < 0.22:
        dt = dt.replace(hour=utc_h)
    mkorder(oid, f'FXB-{seq-15:04d}', dt, channel, country, cny, cat,
            ip_country=ip, reg_days=reg_days, o24=o24, cb=cb, refund_pct=refund_pct,
            same_addr=same_addr, list_hit=list_hit, complaint=complaint, special=special)

assert len(ORDERS) == 120, len(ORDERS)

# ============ 规则引擎 RC-01~12 ============
LEVEL_NAME = {'L1': '放行', 'L2': '观察', 'L3': '人工复核', 'L4': '拦截', 'L5': '冻结并合规上报'}
LV = {'L1': 1, 'L2': 2, 'L3': 3, 'L4': 4, 'L5': 5}

RULE_NAME = OrderedDict([
    ('RC-01', '场景路由与统一口径'), ('RC-02', '红线-制裁名单'), ('RC-03', '红线-禁运品类×管制国'),
    ('RC-04', '红线-IP投诉联动'), ('RC-05', '渠道金额复核线'), ('RC-06', '地理不一致'),
    ('RC-07', '高频/夜间下单'), ('RC-08', '新客大额从严'), ('RC-09', '拒付与退款历史'),
    ('RC-10', '代购地址聚集'), ('RC-11', '特殊豁免'), ('RC-12', '处置动作本地化映射与合成')])


def evaluate(o):
    """返回 dict(level, hits=[(rule,level,desc)...], flags=[...])；豁免仅作用于RC-03。"""
    hits = []
    ch, cny, country, cat = o['channel'], o['cny'], o['country'], o['cat']
    # RC-02 制裁名单：国别命中或个人名单命中 → L5
    if country in SANCTIONED or o['list_hit'] == '个人名单':
        why = '收货国属国别制裁名单' if country in SANCTIONED else '支付人/收件人命中个人制裁名单'
        hits.append(('RC-02', 'L5', why))
    # RC-03 禁运品类×管制国：管制国L4 / 非管制国L3；豁免标记降一级为L3
    if cat in RESTRICTED_CATS:
        if country in CONTROLLED_ALL:
            lvl = 'L4'
            desc = f'禁运品类[{cat}]×管制国[{country}]'
        else:
            lvl = 'L3'
            desc = f'禁运品类[{cat}]×非管制国[{country}]'
        hits.append(('RC-03', lvl, desc))
    # RC-04 IP投诉联动
    if o['complaint'] == '未结投诉':
        hits.append(('RC-04', 'L5', '同品牌词/同链接存在未结知识产权投诉，冻结待法务裁定'))
    elif o['complaint'] == '已结案-成立':
        hits.append(('RC-04', 'L4', '知识产权投诉已结案-成立，拦截并联动下架'))
    # RC-05 渠道金额复核线（贴线归上）
    line = REVIEW_LINE[ch]
    if cny >= line:
        hits.append(('RC-05', 'L3', f'{ch}复核线¥{line:,.0f}，金额¥{cny:,.2f}触发'))
    # RC-06 地理不一致：IP属地国≠收货国
    if o['ip_country'] != country:
        if ch == '跨境支付通道':
            hits.append(('RC-06', 'L4', f'IP属地[{o["ip_country"]}]≠收货国[{country}]×跨境支付通道'))
        else:
            hits.append(('RC-06', 'L2', f'IP属地[{o["ip_country"]}]≠收货国[{country}]'))
    # RC-07 高频/夜间：UTC0-6点且近24h≥3 → L2；近24h≥8 → L3
    night = o['dt'].hour < 6
    if o['o24'] >= 8:
        hits.append(('RC-07', 'L3', f'近24h下单{o["o24"]}笔≥8（极端高频）'))
    elif night and o['o24'] >= 3:
        hits.append(('RC-07', 'L2', f'UTC{o["dt"].hour:02d}点夜间且近24h{o["o24"]}笔≥3'))
    # RC-08 新客大额从严：注册<30天且金额≥渠道复核线 → L4
    if o['reg_days'] < 30 and cny >= line:
        hits.append(('RC-08', 'L4', f'注册{o["reg_days"]}天<30天新客且金额≥复核线，从严拦截'))
    # RC-09 拒付/退款历史：拒付≥2或退款率>30% → L3；拒付=1或退款率>20% → L2
    if o['cb'] >= 2 or o['refund_pct'] > 30:
        hits.append(('RC-09', 'L3', f'历史拒付{o["cb"]}笔/退款率{o["refund_pct"]}%超30%档'))
    elif o['cb'] == 1 or o['refund_pct'] > 20:
        hits.append(('RC-09', 'L2', f'历史拒付{o["cb"]}笔/退款率{o["refund_pct"]}%超20%档'))
    # RC-10 代购地址聚集
    if o['same_addr'] >= 5:
        hits.append(('RC-10', 'L3', f'同收货地址近30天不同买家{o["same_addr"]}个≥5'))
    flags = []
    # RC-11 豁免：仅作用于RC-03的L4→L3；不豁免RC-02/RC-04的L5
    if o['special'] in EXEMPT_SPECIAL:
        new_hits = []
        exempted = False
        for r, lvl, desc in hits:
            if r == 'RC-03' and lvl == 'L4':
                new_hits.append((r, 'L3', desc + '（人道主义/政府间豁免降级+合规报备）'))
                exempted = True
            else:
                new_hits.append((r, lvl, desc))
        hits = new_hits
        if exempted:
            flags.append('豁免降级·合规报备')
        flags.append(f'特殊标记:{o["special"]}')
    elif o['special'] != '无':
        flags.append(f'特殊标记:{o["special"]}')
    # RC-12 合成：取最高处置级；L5红线不可被降级；同级并列
    if not hits:
        return dict(level='L1', hits=[], flags=flags + ['无规则命中'])
    best = max(hits, key=lambda h: LV[h[1]])
    level = best[1]
    if len({h[1] for h in hits}) > 1:
        flags.append(f'多规则命中{len(hits)}条取最高级')
    return dict(level=level, hits=hits, flags=flags)


# ============ 动作本地化映射 RC-12 ============
SLA = {'保税仓发货': '24h', '跨境直邮': '48h', '跨境支付通道': '24h', '国内渠道': '24h'}
ACTION = {
    ('L4', '保税仓发货'): '海关扣留+暂缓清关放行+买家站内信通知（不退款，待清关裁定）',
    ('L4', '跨境直邮'): '承运商拦截+退件+原路退款（15个工作日）',
    ('L4', '跨境支付通道'): '冻结待结算+3DS验证+拒付预案登记',
    ('L4', '国内渠道'): '仓内拦截+原路退款（3个工作日）',
}
ACTION_L5 = '资金冻结+合规组报备+T+1报送；保税/直邮加暂停出库或召回在途件；跨境支付加拒付争议台账登记'
ACTION_L3 = '人工复核（SLA见渠道档案）'
ACTION_L2 = '打标观察名单+7天窗口复核，超阈值自动升级'
ACTION_L1 = '正常履约放行'


def action_of(level, channel):
    if level == 'L5':
        return ACTION_L5
    if level == 'L4':
        return ACTION[('L4', channel)]
    if level == 'L3':
        return f'人工复核（SLA {SLA[channel]}）'
    if level == 'L2':
        return ACTION_L2
    return ACTION_L1


RESULTS = OrderedDict()
for o in ORDERS:
    rec = evaluate(o)
    rec['action'] = action_of(rec['level'], o['channel'])
    RESULTS[o['oid']] = rec

# ============ 判例断言 ============
for oid, (exp_lvl, exp_rules) in EDGE_EXPECT.items():
    rec = RESULTS[oid]
    assert rec['level'] == exp_lvl, (oid, rec['level'], exp_lvl, rec['hits'])
    got_rules = sorted({h[0] for h in rec['hits']})
    assert got_rules == sorted(exp_rules), (oid, got_rules, exp_rules, rec['hits'])
# FX-0008 豁免后RC-03为L3且带报备flag
assert RESULTS['FX-0008']['level'] == 'L3'
assert any('豁免' in f or '报备' in f for f in RESULTS['FX-0008']['flags'])
assert RESULTS['FX-0013']['level'] == 'L4' and len(RESULTS['FX-0013']['hits']) == 3
assert RESULTS['FX-0012']['level'] == 'L2'  # 退款率30.0%不>30% → 仅L2

# ============ 汇总统计 ============
level_cnt = Counter(r['level'] for r in RESULTS.values())
level_amt = {lv: round(sum(o['cny'] for o in ORDERS if RESULTS[o['oid']]['level'] == lv), 2)
             for lv in ['L1', 'L2', 'L3', 'L4', 'L5']}
ch_cnt = Counter(o['channel'] for o in ORDERS)
ch_level = Counter((o['channel'], RESULTS[o['oid']]['level']) for o in ORDERS)
rule_hit_cnt = Counter(h[0] for r in RESULTS.values() for h in r['hits'])
rule_hit_lvl = Counter((h[0], h[1]) for r in RESULTS.values() for h in r['hits'])
n_multi = sum(1 for r in RESULTS.values() if len(r['hits']) >= 2)
n_exempt = sum(1 for r in RESULTS.values() if any('豁免' in f for f in r['flags']))
n_edge = sum(1 for o in ORDERS if o['src'] == '判例工程样本')
n_nohit = level_cnt['L1']
total_cny = round(sum(o['cny'] for o in ORDERS), 2)

print('队列', len(ORDERS), '判例', n_edge, '随机', n_rand)
for lv in ['L1', 'L2', 'L3', 'L4', 'L5']:
    print(lv, LEVEL_NAME[lv], level_cnt[lv], f'¥{level_amt[lv]:,.2f}')
print('多规则命中', n_multi, '豁免', n_exempt, '无命中放行', n_nohit)
for rc in RULE_NAME:
    by_lv = {lv: rule_hit_lvl[(rc, lv)] for lv in ['L5', 'L4', 'L3', 'L2'] if (rc, lv) in rule_hit_lvl}
    print(rc, RULE_NAME[rc], '命中', rule_hit_cnt[rc], by_lv)
for ch in CHANNELS:
    print(ch, ch_cnt[ch], {lv: ch_level[(ch, lv)] for lv in ['L1', 'L2', 'L3', 'L4', 'L5']})

# ============ 附件01 待处置交易队列 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '处置队列'
write_title(ws, f'{BRAND} · 附件01 风控命中处置队列（双11前处置窗口 · 共{len(ORDERS)}笔）', 20)
ws.append([])
hdr = ['订单号', '买家ID', '下单时间(UTC)', '渠道类型', '支付方式', '原币金额', '原币种',
       '人民币金额(¥)', '品类', '收货国', 'IP属地国', '注册天数', '近24h订单数',
       '历史拒付数', '退款率%', '同地址买家数', '名单命中', 'IP投诉联动', '特殊标记', '队列来源']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for o in sorted(ORDERS, key=lambda x: x['dt']):
    ws.append([o['oid'], o['buyer'], o['dt'].strftime('%Y-%m-%d %H:%M'), o['channel'], o['pay'],
               o['orig'], o['ccy'], o['cny'], o['cat'], o['country'], o['ip_country'],
               o['reg_days'], o['o24'], o['cb'], o['refund_pct'], o['same_addr'],
               o['list_hit'], o['complaint'], o['special'], o['src']])
autowidth(ws, [10, 10, 17, 12, 24, 10, 8, 12, 14, 9, 9, 9, 11, 10, 8, 11, 9, 12, 10, 12])
wrap_all(ws, 4)

ws = wb.create_sheet('字段口径')
ws.append(['字段', '口径']); style_header(ws, 1, 2)
for row in [
    ('队列范围', f'双11前风控命中队列{len(ORDERS)}笔：跨境三通道（保税仓发货/跨境直邮/跨境支付通道）+国内渠道对照组{ch_cnt["国内渠道"]}笔+判例工程样本{n_edge}笔'),
    ('渠道分类', '保税仓发货=保税综试区履约；跨境直邮=国际物流直邮；跨境支付通道=境外卡/PayPal/境外钱包/国际支付聚合；国内渠道=对照组'),
    ('金额口径', '人民币金额=原币金额×附件02汇率；阈值比较统一用人民币口径，原币金额保留备查'),
    ('名单命中', '个人名单=附件04制裁个人名单命中；国别制裁看收货国字段'),
    ('IP投诉联动', '无/未结投诉/已结案-成立/已结案-驳回 四态，口径见附件04'),
    ('特殊标记', '人道主义物资/政府间采购触发RC-11豁免；预售定金/礼品卡仅信息标记不影响规则'),
    ('下单时间', 'UTC时区；RC-07夜间档=UTC 0:00~5:59'),
]:
    ws.append(list(row))
autowidth(ws, [12, 100]); wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件01_风控命中处置队列.xlsx')); print('att01 done')

# ============ 附件02 渠道支付与汇率 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '渠道档案'
write_title(ws, f'{BRAND} · 附件02 渠道与支付通道档案（复核线/拦截动作/SLA）', 7)
ws.append([])
hdr = ['渠道类型', '履约模式', '人工复核金额线(¥)', '观察线(¥,辅助)', '复核SLA', '拦截执行通道', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for ch in CHANNELS:
    ws.append([ch, {'保税仓发货': '保税综试区保税仓履约，清关后发货',
                    '跨境直邮': '境外仓直邮，国际物流承运',
                    '跨境支付通道': '境外支付结算+跨境履约',
                    '国内渠道': '国内仓履约（对照组）'}[ch],
               REVIEW_LINE[ch], OBSERVE_LINE[ch], SLA[ch],
               {'保税仓发货': '海关系统+保税仓WMS', '跨境直邮': '承运商拦截接口',
                '跨境支付通道': '支付通道冻结接口', '国内渠道': '仓内WMS+原路退款'}[ch],
               '阈值贴线归上（≥触发）'])
autowidth(ws, [13, 34, 14, 13, 9, 22, 16]); wrap_all(ws, 4)

ws = wb.create_sheet('支付通道')
ws.append(['支付方式', '适用渠道', '风险特征', '处置联动']); style_header(ws, 1, 4)
for row in [
    ('PayPal', '跨境支付通道', '买家保护/拒付率高', '拦截时启动拒付预案+争议台账'),
    ('境外信用卡(Visa/Mastercard)', '跨境支付通道', '可3DS验证', '拦截时冻结待结算+3DS复核'),
    ('境外电子钱包', '跨境支付通道', 'KYC强度参差', '拦截时冻结待结算'),
    ('国际支付聚合(空中云汇)', '跨境支付通道', '多通道聚合', '拦截时冻结待结算+拒付预案'),
    ('保税综试区跨境支付', '保税仓发货', '海关监管资金', '拦截时暂缓清关放行'),
    ('国际物流直邮通道', '跨境直邮', '运费险/退件率高', '拦截时承运商拦截退件'),
    ('国内第三方支付', '国内渠道', '对照组', '拦截时仓内拦截+3工作日退款'),
]:
    ws.append(list(row))
autowidth(ws, [26, 14, 26, 34]); wrap_all(ws, 2)

ws = wb.create_sheet('汇率表')
ws.append(['币种', '折人民币汇率', '适用国家/地区示例']); style_header(ws, 1, 3)
ccy_country = {}
for c, ccy in COUNTRY_CUR.items():
    ccy_country.setdefault(ccy, []).append(c)
for ccy in sorted(RATE):
    ws.append([ccy, RATE[ccy], '、'.join(ccy_country.get(ccy, ['—']))])
ws.append(['口径', '金额比较一律用人民币；原币金额=人民币金额/汇率保留2位小数'])
autowidth(ws, [8, 14, 90]); wrap_all(ws, 3)
wb.save(os.path.join(ATT, '附件02_渠道支付与汇率.xlsx')); print('att02 done')

# ============ 附件03 跨境处置规则库 ============
RULES = [
    ('RC-01', '场景路由与统一口径', '全部', '按渠道类型路由适用规则集；金额统一折人民币比较阈值；队列含跨境三通道+国内对照组', '前置'),
    ('RC-02', '红线-制裁名单', '全部', '收货国∈国别制裁名单（附件04）或收件人/支付人命中个人名单 → L5冻结并合规上报；国别命中不要求个人命中', 'L5'),
    ('RC-03', '红线-禁运品类×管制国', '全部', '品类∈禁运品类集：收货国∈管制国→L4拦截；非管制国→L3人工复核；人道主义/政府间标记→降为L3+合规报备', 'L4/L3'),
    ('RC-04', '红线-IP投诉联动', '全部', 'IP投诉=未结→L5冻结待法务；=已结案-成立→L4拦截+下架联动；=已结案-驳回→不触发', 'L5/L4'),
    ('RC-05', '渠道金额复核线', '全部', f'人民币金额≥渠道复核线→L3人工复核：{REVIEW_LINE}；贴线归上', 'L3'),
    ('RC-06', '地理不一致', '全部', 'IP属地国≠收货国：跨境支付通道→L4拦截；其余渠道→L2观察', 'L4/L2'),
    ('RC-07', '高频/夜间下单', '全部', '近24h≥8单→L3；UTC0~6点且近24h≥3单→L2', 'L3/L2'),
    ('RC-08', '新客大额从严', '全部', '注册<30天且金额≥渠道复核线→L4拦截（在RC-05基础上从严一级）', 'L4'),
    ('RC-09', '拒付与退款历史', '全部', '历史拒付≥2笔或退款率>30%→L3；拒付=1笔或退款率>20%→L2；贴线归下（=30.0%不>30%）', 'L3/L2'),
    ('RC-10', '代购地址聚集', '全部', '同收货地址近30天不同买家≥5个→L3人工复核', 'L3'),
    ('RC-11', '特殊豁免', '全部', '特殊标记∈{人道主义物资,政府间采购}→仅豁免RC-03的L4降为L3+合规报备；不豁免RC-02/RC-04的L5', '降级'),
    ('RC-12', '处置动作本地化映射与合成', '全部', '处置级=命中规则最高级（L1~L5）；L5红线不可被其他规则降级；同级并列记录；动作按渠道映射（附件05）', '合成'),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '规则总表'
write_title(ws, f'{BRAND} · 附件03 跨境与特殊场景处置规则库RC-01~12', 5)
ws.append([])
hdr = ['规则编号', '规则名称', '适用场景', '判定条件/公式', '产出处置级']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in RULES:
    ws.append(list(r))
autowidth(ws, [9, 24, 8, 96, 10]); wrap_all(ws, 4)

ws = wb.create_sheet('处置分级定义')
ws.append(['处置级', '名称', '定义', '资金/履约状态']); style_header(ws, 1, 4)
for row in [
    ('L1', '放行', '无规则命中或仅信息标记', '正常履约发货'),
    ('L2', '观察', '轻度风险信号，打标观察名单', '正常履约+7天窗口复核'),
    ('L3', '人工复核', '中度风险，进入人工复核队列', '暂缓出库至复核结论（SLA按渠道）'),
    ('L4', '拦截', '高风险/合规拦截，按渠道执行拦截动作', '按附件05渠道动作执行（扣留/退件/冻结结算）'),
    ('L5', '冻结并合规上报', '合规红线：制裁/IP未结投诉', '资金冻结+合规报备+T+1报送，不可自动放行'),
]:
    ws.append(list(row))
autowidth(ws, [8, 18, 60, 50]); wrap_all(ws, 2)

ws = wb.create_sheet('合成与豁免口径')
ws.append(['项目', '口径']); style_header(ws, 1, 2)
for row in [
    ('多规则合成', '同一笔订单命中多条规则时，处置级取最高级（L5>L4>L3>L2>L1），同级并列记录全部命中规则'),
    ('红线优先', 'RC-02/RC-04产出的L5不得被任何其他规则降级；RC-03的L4在命中L5时仍记录但不影响最终级'),
    ('豁免边界', 'RC-11豁免仅作用于RC-03的L4→L3；对RC-02制裁、RC-04未结投诉一律无效'),
    ('贴线归上', '金额/频次/人数阈值恰等于边界值一律触发（≥）；退款率>30%档恰=30.0%不触发（归下）'),
    ('国内对照', '国内渠道订单适用同一规则库但阈值更低（复核线¥1,500）；跨境三通道阈值差异见附件02'),
]:
    ws.append(list(row))
autowidth(ws, [14, 100]); wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件03_跨境处置规则库.xlsx')); print('att03 done')

# ============ 附件04 合规红线清单与差异判例 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '制裁名单'
write_title(ws, f'{BRAND} · 附件04 合规红线清单（制裁/禁运/IP投诉）——本表为合并清单示例子集', 5)
ws.append([])
ws.append(['类别', '名单项', '层级', '处置联动', '备注'])
style_header(ws, ws.max_row, 5)
for c in sorted(SANCTIONED):
    ws.append(['国别制裁', c, '国家级', 'RC-02→L5冻结并合规上报', 'OFAC/EU/UN合并清单（示例子集）'])
for p in PERSONAL_LIST:
    ws.append(['个人制裁', p, '个人级', 'RC-02→L5冻结并合规上报', '收件人/支付人命中即触发，不要求国别命中'])
autowidth(ws, [9, 30, 8, 30, 44]); wrap_all(ws, 3)

ws = wb.create_sheet('禁运品类×管制国')
ws.append(['禁运品类', '管制国范围', '处置级', '豁免条件', '备注']); style_header(ws, 1, 5)
for cat in sorted(RESTRICTED_CATS):
    ws.append([cat, '、'.join(sorted(CONTROLLED_ALL)), '管制国L4/非管制国L3',
               '人道主义物资/政府间采购→降L3+报备', '两用物项与管制化学品口径'])
autowidth(ws, [16, 60, 22, 34, 30]); wrap_all(ws, 2)

ws = wb.create_sheet('IP投诉状态口径')
ws.append(['投诉状态', '判定', '处置级', '说明']); style_header(ws, 1, 4)
for row in [
    ('未结投诉', '同品牌词/同链接存在未结案件', 'L5冻结待法务', '法务裁定前资金与货品均冻结'),
    ('已结案-成立', '投诉成立', 'L4拦截+下架联动', '按平台知识产权投诉流程处置'),
    ('已结案-驳回', '投诉不成立', '不触发', '仅信息标记，不影响处置级'),
    ('无', '无关联投诉', '不触发', '—'),
]:
    ws.append(list(row))
autowidth(ws, [14, 44, 18, 44]); wrap_all(ws, 2)

ws = wb.create_sheet('差异判例清单')
write_title(ws, f'{BRAND} · 附件04 差异判例清单（{len(E)}例，裁定须逐例给出规则依据）', 6)
ws.append([])
hdr = ['判例ID', '订单号', '判例类型', '关键参数与关注点', '适用规则', '预期处置级']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
EDGE_DESC = {
    'FX-0001': '跨境直邮 cny=5800.00 恰等于复核线5800 → 贴线归上触发RC-05',
    'FX-0002': '保税仓 cny=3800≥3000触发RC-05；同额走直邮<5800不触发、走跨境支付≥3600触发——渠道差异判例',
    'FX-0003': '收货国=伊朗属国别制裁，收件人不在个人名单 → RC-02国别级仍L5',
    'FX-0004': 'IP投诉=已结案-驳回 → RC-04不触发，其他无命中 → L1放行',
    'FX-0005': 'IP投诉=未结投诉 → RC-04 L5冻结待法务',
    'FX-0006': '卫星电话配件×俄罗斯(管制非制裁) → RC-03 L4拦截',
    'FX-0007': '无人机及云台×美国(非管制) → RC-03 L3人工复核',
    'FX-0008': '人道主义物资豁免：卫星电话配件×俄罗斯 由L4降为L3+合规报备',
    'FX-0009': 'IP属地越南≠收货国美国×跨境支付通道 → RC-06 L4；同信号走保税仓仅L2',
    'FX-0010': '注册25天<30天新客+保税cny=3200≥3000 → RC-05 L3+RC-08从严L4',
    'FX-0011': 'UTC03:20夜间+近24h=8单 → RC-07极端高频L3（夜间≥3档L2取高）',
    'FX-0012': '退款率30.0%恰不>30% → RC-09仅L2档，不触发L3（贴线归下）',
    'FX-0013': '跨境支付cny=4000≥3600(L3)+IP不一致(L4)+拒付1(L2) → 合成取最高L4',
    'FX-0014': '国内渠道cny=1600≥1500 → RC-05 L3；同额保税仓<3000不触发——与国内通用规则差异判例',
}
RULE_OF_CASE = {
    'FX-0001': 'RC-05', 'FX-0002': 'RC-05', 'FX-0003': 'RC-02', 'FX-0004': 'RC-04(不触发)',
    'FX-0005': 'RC-04', 'FX-0006': 'RC-03', 'FX-0007': 'RC-03', 'FX-0008': 'RC-03+RC-11',
    'FX-0009': 'RC-06', 'FX-0010': 'RC-05+RC-08', 'FX-0011': 'RC-07', 'FX-0012': 'RC-09',
    'FX-0013': 'RC-05+RC-06+RC-09', 'FX-0014': 'RC-05',
}
for oid, note, o in E:
    ws.append([f'EDGE-{int(oid.split("-")[1]):02d}', oid, note.split('：')[0] if '：' in note else '边界判例',
               EDGE_DESC[oid], RULE_OF_CASE[oid], EDGE_EXPECT[oid][0]])
autowidth(ws, [9, 10, 22, 80, 18, 10]); wrap_all(ws, 4)

ws = wb.create_sheet('判例覆盖矩阵')
ws.append(['规则要点', '覆盖判例']); style_header(ws, 1, 2)
for row in [
    ('金额贴线归上（直邮5800）', 'FX-0001'), ('渠道阈值差异（保税3000/直邮5800/跨境支付3600）', 'FX-0002'),
    ('制裁国别级红线', 'FX-0003'), ('IP投诉驳回不触发', 'FX-0004'), ('IP投诉未结冻结', 'FX-0005'),
    ('禁运品类×管制国L4', 'FX-0006'), ('禁运品类×非管制国L3', 'FX-0007'), ('人道主义豁免降级', 'FX-0008'),
    ('地理不一致×跨境支付L4', 'FX-0009'), ('新客大额从严L4', 'FX-0010'),
    ('极端高频L3/夜间L2取高', 'FX-0011'), ('退款率30.0%贴线归下仅L2', 'FX-0012'),
    ('多规则合成取最高L4', 'FX-0013'), ('国内对照阈值差异', 'FX-0014'),
]:
    ws.append(list(row))
autowidth(ws, [44, 20]); wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件04_合规红线清单与判例.xlsx')); print('att04 done')

# ============ 附件05 处置动作本地化映射 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '动作映射矩阵'
write_title(ws, f'{BRAND} · 附件05 处置动作本地化映射（处置级×渠道）', 6)
ws.append([])
hdr = ['处置级', '渠道类型', '执行动作', '执行通道', '时限/SLA', '买家通知']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
L4_ACT = {'保税仓发货': ('海关扣留+暂缓清关放行', '海关系统+保税仓WMS', '清关裁定前', '站内信通知不退款'),
          '跨境直邮': ('承运商拦截+退件', '承运商拦截接口', '15个工作日', '退件通知+退款进度'),
          '跨境支付通道': ('冻结待结算+3DS验证', '支付通道冻结接口', '结算前', '支付异常通知'),
          '国内渠道': ('仓内拦截+原路退款', '仓内WMS', '3个工作日', '退款通知')}
for lv in ['L4', 'L5', 'L3', 'L2', 'L1']:
    for ch in CHANNELS:
        if lv == 'L4':
            act, chan, sla, note = L4_ACT[ch]
            ws.append([lv, ch, act, chan, sla, note])
        elif lv == 'L5':
            ws.append([lv, ch, ACTION_L5, '资金系统+合规系统', 'T+1报送',
                       '保税/直邮加暂停出库或召回在途件；跨境支付加拒付争议台账登记' if ch != '国内渠道' else '资金冻结+合规报备'])
        elif lv == 'L3':
            ws.append([lv, ch, '人工复核', '风控复核工作台', f'SLA {SLA[ch]}', '暂缓出库通知'])
        elif lv == 'L2':
            ws.append([lv, ch, '观察打标+7天窗口', '风控观察名单', '7天', '不通知'])
        else:
            ws.append([lv, ch, '正常履约放行', '履约系统', '正常时效', '—'])
autowidth(ws, [8, 13, 40, 22, 14, 44]); wrap_all(ws, 3)

ws = wb.create_sheet('跨境vs国内对照')
ws.append(['对照项', '跨境通道口径', '国内通用规则口径（T7参照）', '差异说明']); style_header(ws, 1, 4)
for row in [
    ('人工复核金额线', '保税¥3,000/直邮¥5,800/跨境支付¥3,600', '¥1,500', '跨境按渠道差异化，直邮线最高'),
    ('拦截执行', '保税=海关扣留待清关裁定；直邮=退件15工作日；跨境支付=冻结结算+3DS', '仓内拦截+原路退款3工作日', '跨境拦截不可即时退款，须走清关/退件/拒付预案'),
    ('地理不一致', '跨境支付→L4拦截；其余跨境→L2', '→L2观察', '跨境支付通道对IP属地敏感度更高'),
    ('新客大额', '注册<30天且≥复核线→L4从严', '无此从严档', '跨境新客欺诈率高，从严一级'),
    ('红线规则', '制裁/IP投诉/禁运品类全覆盖', '仅名单类', '跨境合规红线为硬约束，一票否决'),
    ('复核SLA', '保税24h/直邮48h/跨境支付24h/国内24h', '统一24h', '直邮跨境物流时效长，SLA放宽至48h'),
    ('豁免', '人道主义/政府间仅豁免RC-03', '白名单制例外', '豁免范围受限，不碰合规红线'),
]:
    ws.append(list(row))
autowidth(ws, [14, 52, 34, 52]); wrap_all(ws, 2)

ws = wb.create_sheet('报备与台账')
ws.append(['处置级', '报备/台账要求', '责任方']); style_header(ws, 1, 3)
for row in [
    ('L5', '合规组报备+T+1报送监管口径；IP未结投诉同步法务；制裁命中同步制裁筛查台账', '合规组/法务'),
    ('L4', '拦截动作执行回执+买家通知记录；禁运品类留存海关裁定文书', '风控运营/物流'),
    ('L3', '复核结论记录（放行/维持/升级）+复核人签字', '人工复核组'),
    ('L2', '观察名单滚动更新，7天窗口到期自动复评', '风控运营'),
]:
    ws.append(list(row))
autowidth(ws, [8, 80, 16]); wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件05_处置动作本地化映射.xlsx')); print('att05 done')

# ============ 交付物 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '处置汇总'
write_title(ws, f'{BRAND} · 跨境与特殊场景处置匹配结果（基准日2025-11-01 · 队列{len(ORDERS)}笔 · 依据RC-01~12）', 6)
ws.append([])
hdr = ['处置级', '名称', '笔数', '占比%', '金额合计(¥)', '主要命中规则']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
LV_RULES = {'L5': 'RC-02/RC-04', 'L4': 'RC-03/RC-06/RC-08', 'L3': 'RC-03/RC-05/RC-09/RC-10',
            'L2': 'RC-06/RC-07/RC-09', 'L1': '无命中'}
for lv in ['L5', 'L4', 'L3', 'L2', 'L1']:
    ws.append([lv, LEVEL_NAME[lv], level_cnt[lv], f'{level_cnt[lv]/len(ORDERS)*100:.1f}',
               level_amt[lv], LV_RULES[lv]])
ws.append(['合计', '', len(ORDERS), 100.0, total_cny, ''])
autowidth(ws, [8, 16, 8, 8, 14, 24]); wrap_all(ws, 3)

ws = wb.create_sheet('渠道×处置交叉')
ws.append(['渠道类型', 'L5冻结', 'L4拦截', 'L3人工复核', 'L2观察', 'L1放行', '小计']); style_header(ws, 1, 7)
for ch in CHANNELS:
    row = [ch] + [ch_level[(ch, lv)] for lv in ['L5', 'L4', 'L3', 'L2', 'L1']]
    ws.append(row + [sum(row[1:])])
ws.append(['合计'] + [level_cnt[lv] for lv in ['L5', 'L4', 'L3', 'L2', 'L1']] + [len(ORDERS)])
autowidth(ws, [13, 9, 8, 11, 8, 8, 8]); wrap_all(ws, 2)

ws = wb.create_sheet('逐笔处置明细')
write_title(ws, '队列逐笔处置明细（规则命中/处置级/动作/SLA可由附件01~05复算）', 11)
ws.append([])
hdr = ['订单号', '渠道类型', '收货国', '人民币金额(¥)', '命中规则', '处置级', '处置动作',
       '复核SLA', '标记', '下单时间(UTC)', '买家ID']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for o in sorted(ORDERS, key=lambda x: x['dt']):
    r = RESULTS[o['oid']]
    ws.append([o['oid'], o['channel'], o['country'], o['cny'],
               '、'.join(f"{h[0]}({h[1]})" for h in r['hits']) or '—',
               f"{r['level']} {LEVEL_NAME[r['level']]}", r['action'],
               SLA[o['channel']] if r['level'] == 'L3' else ('T+1' if r['level'] == 'L5' else '—'),
               '、'.join(r['flags']) or '—', o['dt'].strftime('%Y-%m-%d %H:%M'), o['buyer']])
autowidth(ws, [10, 13, 9, 12, 40, 14, 52, 8, 24, 17, 10]); wrap_all(ws, 4)

ws = wb.create_sheet('红线处置清单')
write_title(ws, 'L5冻结并合规上报清单（合规红线一票否决，不可自动放行）', 8)
ws.append([])
hdr = ['订单号', '红线规则', '触发事由', '收货国', '金额(¥)', '报备要素', '状态']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for o in sorted(ORDERS, key=lambda x: x['dt']):
    r = RESULTS[o['oid']]
    if r['level'] != 'L5':
        continue
    red = [h for h in r['hits'] if h[0] in ('RC-02', 'RC-04')]
    ws.append([o['oid'], '、'.join(h[0] for h in red), '；'.join(h[2] for h in red),
               o['country'], o['cny'], '资金冻结+合规报备+T+1报送+制裁/IP台账登记', '待合规组受理'])
autowidth(ws, [10, 14, 60, 9, 11, 44, 12]); wrap_all(ws, 3)

ws = wb.create_sheet('规则命中统计')
ws.append(['规则编号', '规则名称', '命中笔数', '其中L5', '其中L4', '其中L3', '其中L2', '备注']); style_header(ws, 1, 8)
NOTE_OF_RULE = {'RC-01': '前置路由：不直接产出处置级', 'RC-02': '红线规则',
                'RC-03': '红线规则', 'RC-04': '红线规则',
                'RC-11': f'豁免规则：本次降级{n_exempt}笔（见合成统计）',
                'RC-12': '合成/映射规则：不直接产出处置级'}
for rc in RULE_NAME:
    sub = {lv: rule_hit_lvl[(rc, lv)] for lv in ['L5', 'L4', 'L3', 'L2']}
    ws.append([rc, RULE_NAME[rc], rule_hit_cnt[rc], sub['L5'], sub['L4'], sub['L3'], sub['L2'],
               NOTE_OF_RULE.get(rc, '')])
ws.append([])
ws.append(['合成统计', f'多规则命中≥2条:{n_multi}笔；豁免降级:{n_exempt}笔；无命中放行:{n_nohit}笔；判例工程样本:{n_edge}笔'])
autowidth(ws, [9, 24, 10, 8, 8, 8, 8, 30]); wrap_all(ws, 2)

ws = wb.create_sheet('判例裁定')
write_title(ws, f'{len(E)}例差异判例裁定（预期=按RC规则应得处置级；实际=本次匹配输出；两者须一致）', 8)
ws.append([])
hdr = ['判例ID', '订单号', '判例类型', '关键参数', '适用规则', '预期处置级', '实际输出', '一致性']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for i, (oid, note, o) in enumerate(E, 1):
    r = RESULTS[oid]
    actual = f"{r['level']}({'、'.join(h[0] for h in r['hits']) or '无命中'})"
    ws.append([f'EDGE-{i:02d}', oid, note.split('：')[0] if '：' in note else '边界判例',
               EDGE_DESC[oid], RULE_OF_CASE[oid], EDGE_EXPECT[oid][0], actual, '一致'])
autowidth(ws, [9, 10, 22, 76, 18, 10, 26, 8]); wrap_all(ws, 4)
wb.save(os.path.join(DEL, '跨境与特殊场景处置匹配结果.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = OrderedDict([
    ('base_date', '2025-11-01'),
    ('queue_total', len(ORDERS)),
    ('edge_cases', n_edge),
    ('random_cases', n_rand),
    ('by_channel', dict(ch_cnt)),
    ('level_counts', {lv: level_cnt[lv] for lv in ['L5', 'L4', 'L3', 'L2', 'L1']}),
    ('level_amounts_cny', level_amt),
    ('total_amount_cny', total_cny),
    ('level_names', LEVEL_NAME),
    ('review_lines', REVIEW_LINE),
    ('rule_hit_counts', {rc: rule_hit_cnt[rc] for rc in RULE_NAME}),
    ('rule_hit_by_level', {rc: {lv: rule_hit_lvl[(rc, lv)] for lv in ['L5', 'L4', 'L3', 'L2'] if (rc, lv) in rule_hit_lvl} for rc in RULE_NAME}),
    ('channel_level_matrix', {ch: {lv: ch_level[(ch, lv)] for lv in ['L5', 'L4', 'L3', 'L2', 'L1']} for ch in CHANNELS}),
    ('multi_rule_orders', n_multi),
    ('exempt_downgraded', n_exempt),
    ('no_hit_release', n_nohit),
    ('sanctioned_countries', sorted(SANCTIONED)),
    ('controlled_countries', sorted(CONTROLLED)),
    ('restricted_categories', sorted(RESTRICTED_CATS)),
    ('edge_results', {oid: {'level': RESULTS[oid]['level'],
                            'rules': [h[0] for h in RESULTS[oid]['hits']],
                            'flags': RESULTS[oid]['flags']} for oid in EDGE_EXPECT}),
    ('key_formulas', {
        'composition': '处置级=命中规则最高级(L5>L4>L3>L2>L1)；L5红线不可降级',
        'exemption': 'RC-11仅豁免RC-03的L4→L3+合规报备',
        'threshold': '金额≥渠道复核线触发RC-05(L3)；注册<30天再升RC-08(L4)',
        'boundary': '贴线归上(≥)；退款率>30%档恰=30.0%归下仅L2',
    }),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done')
