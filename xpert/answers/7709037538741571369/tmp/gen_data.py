#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037538741571369 计算交易欺诈评分（P2，meta_hit=false）
# 场景：棉朵BloomBaby跨境事业部 B2C出海订单欺诈评分——双11大促周(2025-11-10~11-16)
#   跨境订单队列89笔，三通道（保税仓发货/跨境直邮/跨境支付通道）×14个收货国
#   ×11种结算币种×多时区。与姊妹题T4国内评分差异化：本题只覆盖跨境口径，
#   含关税申报/退税欺诈、海外地址/IP归属、币种时区、履约路径特征。
# 模型：FX-01~FX-12 命中特征加权（封顶100）→ ≥70高风险建议拦截 / 40~69中风险人工复核
#   / <40低风险放行；HR-01名单黑名单命中、HR-02极端低报(<40%)→自动拦截；
#   HR-03退税无海关记录→订单强制人工复核+退税申请冻结。
# 产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。
# 所有关键数字由本脚本从生成数据重算写入 stats.json，不硬编码。
import json
import os
import sys
from datetime import datetime, date, timedelta
from decimal import Decimal, ROUND_HALF_UP
from collections import OrderedDict, Counter, defaultdict

sys.dont_write_bytecode = True
import openpyxl  # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
sys.path.insert(0, os.path.join(ROOT, 'tmp'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402
from wave26_common import SKU, SKU_NAME, SKU_W  # noqa: E402

TID = '7709037538741571369'
BRAND = '棉朵BloomBaby'
ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)

SNAP = date(2025, 11, 17)          # 评分基准日（双11大促周结束后）
CNY_PER_USD = 7.20                # 汇率口径：1 USD = 7.20 CNY（与附件03一致）

D2 = lambda x: Decimal(str(x))
def r2(x):
    return float(D2(x).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))

# ============ 收货国表（币种/时区UTC偏移/免税额度USD/关税税率/风险级） ============
# 时区偏移按2025-11-10~16当地适用时区（含夏令时）：美东EST-5/英GMT0/欧盟CET+1/
# 日+9/澳AEDT+11/新马+8/泰+7/韩+9/巴西BRST-2/印度+5.5
COUNTRIES = OrderedDict([
    ('美国',       dict(ccy='USD', tz=-5,   free=800.0, rate=0.10, risk='中', cities=['洛杉矶', '纽约', '休斯顿', '西雅图', '芝加哥', '亚特兰大'])),
    ('英国',       dict(ccy='GBP', tz=0,    free=170.0, rate=0.20, risk='低', cities=['伦敦', '曼彻斯特', '伯明翰', '利物浦'])),
    ('德国',       dict(ccy='EUR', tz=1,    free=160.0, rate=0.19, risk='低', cities=['柏林', '慕尼黑', '汉堡', '法兰克福'])),
    ('法国',       dict(ccy='EUR', tz=1,    free=160.0, rate=0.20, risk='低', cities=['巴黎', '里昂', '马赛', '图卢兹'])),
    ('日本',       dict(ccy='JPY', tz=9,    free=110.0, rate=0.10, risk='低', cities=['东京', '大阪', '名古屋', '福冈'])),
    ('澳大利亚',   dict(ccy='AUD', tz=11,   free=650.0, rate=0.10, risk='低', cities=['悉尼', '墨尔本', '布里斯班', '珀斯'])),
    ('新加坡',     dict(ccy='SGD', tz=8,    free=300.0, rate=0.09, risk='中', cities=['新加坡'])),
    ('马来西亚',   dict(ccy='MYR', tz=8,    free=105.0, rate=0.10, risk='中', cities=['吉隆坡', '槟城', '柔佛'])),
    ('泰国',       dict(ccy='THB', tz=7,    free=40.0,  rate=0.10, risk='中', cities=['曼谷', '清迈', '普吉'])),
    ('韩国',       dict(ccy='KRW', tz=9,    free=110.0, rate=0.10, risk='低', cities=['首尔', '釜山', '仁川'])),
    ('意大利',     dict(ccy='EUR', tz=1,    free=160.0, rate=0.22, risk='低', cities=['米兰', '罗马', '那不勒斯', '都灵'])),
    ('西班牙',     dict(ccy='EUR', tz=1,    free=160.0, rate=0.21, risk='低', cities=['马德里', '巴塞罗那', '瓦伦西亚'])),
    ('巴西',       dict(ccy='BRL', tz=-2,   free=50.0,  rate=0.60, risk='高', cities=['圣保罗', '里约热内卢', '库里蒂巴'])),
    ('印度',       dict(ccy='INR', tz=5.5,  free=50.0,  rate=0.30, risk='高', cities=['孟买', '德里', '班加罗尔', '钦奈'])),
])
HIGH_RISK_COUNTRIES = {'巴西', '印度'}   # 附件04高风险收货国名单中实际出现的收货国
# FX-06 允许币种：收货国主流币种 + USD（平台通用结算）
ALLOWED_CCY = {c: {v['ccy'], 'USD'} for c, v in COUNTRIES.items()}

# 人民币/原币汇率（1单位原币=RATE CNY），与附件03一致；仅本批出现币种
RATE_CNY = {'USD': 7.20, 'GBP': 9.20, 'EUR': 7.80, 'JPY': 0.048, 'AUD': 4.80,
            'SGD': 5.40, 'MYR': 1.55, 'THB': 0.20, 'KRW': 0.0054, 'BRL': 1.45, 'INR': 0.086}

CHANNELS = ['保税仓发货', '跨境直邮', '跨境支付通道']
PAY_XB = ['PayPal', '境外信用卡(Visa/Mastercard)', '境外电子钱包', '国际支付聚合(空中云汇)']
PAY_DEFAULT = {'保税仓发货': '保税综试区跨境支付', '跨境直邮': '国际物流直邮通道'}

# ============ IP属地国时区（FX-09判定用；含评分窗口适用偏移） ============
IP_TZ = {c: v['tz'] for c, v in COUNTRIES.items()}
IP_TZ.update({
    '俄罗斯': -3, '白俄罗斯': 3, '哈萨克斯坦': 5, '乌兹别克斯坦': 5, '吉尔吉斯斯坦': 6,
    '伊朗': 3.5, '伊拉克': 3, '叙利亚': 3, '黎巴嫩': 2, '约旦': 3, '利比亚': 2,
    '苏丹': 2, '索马里': 3, '乍得': 1, '马里': 0, '尼日尔': 1, '尼日利亚': 1,
    '加纳': 0, '科特迪瓦': 0, '喀麦隆': 1, '刚果(金)': 1, '安哥拉': 1, '津巴布韦': 2,
    '赞比亚': 2, '莫桑比克': 2, '马达加斯加': 3, '巴基斯坦': 5, '孟加拉': 6,
    '尼泊尔': 5.75, '斯里兰卡': 5.5, '越南': 7, '柬埔寨': 7, '老挝': 7, '缅甸': 6.5,
    '菲律宾': 8, '印度尼西亚': 7, '土耳其': 3, '埃及': 2, '摩洛哥': 1, '阿尔及利亚': 1,
    '委内瑞拉': -4, '尼加拉瓜': -6, '海地': -5, '古巴': -5, '朝鲜': 9, '阿富汗': 4.5,
    '中国': 8, '中国香港': 8, '中国台湾': 8, '澳大利亚': 11, '新西兰': 13,
    '哥伦比亚': -5, '危地马拉': -6, '墨西哥': -6, '智利': -3, '秘鲁': -5, '阿根廷': -3,
    '沙特': 3, '阿联酋': 4, '卡塔尔': 3, '科威特': 3, '阿曼': 4, '巴林': 3,
    '南非': 2, '肯尼亚': 3, '埃塞俄比亚': 3, '坦桑尼亚': 3, '乌干达': 3,
    '波兰': 1, '荷兰': 1, '奥地利': 1, '瑞士': 1, '比利时': 1, '瑞典': 1,
    '挪威': 1, '丹麦': 1, '芬兰': 2, '爱尔兰': 0, '葡萄牙': 0, '希腊': 2,
    '捷克': 1, '匈牙利': 1, '罗马尼亚': 2, '保加利亚': 2, '克罗地亚': 1,
    '塞尔维亚': 1, '斯洛伐克': 1, '斯洛文尼亚': 1, '爱沙尼亚': 2, '拉脱维亚': 2,
    '立陶宛': 2, '加拿大': -5, '阿联酋': 4, '文莱': 8, '蒙古': 8, '老挝': 7,
    '东帝汶': 9, '巴布亚新几内亚': 10, '斐济': 12, '萨摩亚': 13,
})
# IP段前缀生成（伪随机但确定）：按国家名稳定散列
import hashlib
def _ip_prefix(country, n):
    h = int(hashlib.md5(country.encode('utf-8')).hexdigest()[:8], 16)
    a = (h % 180) + 20
    b = ((h // 200) % 200) + 20
    c = ((h // 50000) % 200) + 20
    return f'{a}.{b}.{c}.{(n * 37) % 250 + 1}'

# ============ 附件04名单库（单一事实源：计算与附件同源） ============
IP_LIST = [  # (前缀, 说明, 级别) —— FX-10按前缀startswith匹配
    ('45.155.', 'Tor/匿名代理高发段', '黑名单'),
    ('193.142.', '数据中心代理段', '黑名单'),
    ('172.237.', '机房代理段', '黑名单'),
    ('104.28.', 'CDN/VPN共享段', '观察名单'),
    ('91.198.', '匿名网络段', '观察名单'),
    ('23.94.', '云服务共享段', '观察名单'),
    ('23.95.', '云服务共享段', '观察名单'),
]
DEVICE_LIST = [
    ('DV-BLK-0001', '关联F1盗刷团伙设备', '黑名单'),
    ('DV-BLK-0002', '货代地址团伙设备', '黑名单'),
    ('DV-OBS-0007', '多账号关联观察', '观察名单'),
]
BIN_LIST = [
    ('486796', '可疑发卡行BIN段', '观察名单'),
    ('542418', '可疑发卡行BIN段', '观察名单'),
    ('404924', '黑名单卡BIN段', '黑名单'),
]
ADDR_LIST = [
    ('USGlobalMe', '美国转运仓', '黑名单'),
    ('天泽快件', '中国转运地址', '黑名单'),
    ('MyUS', '美国转运', '观察名单'),
    ('Omega运输', '欧洲转运', '观察名单'),
]
# 可疑发卡国名单（FX-02）：发卡国属此名单且≠收货国 → 命中
SUSPICIOUS_CARDS = {'俄罗斯', '白俄罗斯', '哈萨克斯坦', '乌兹别克斯坦', '吉尔吉斯斯坦',
    '塔吉克斯坦', '伊朗', '伊拉克', '叙利亚', '黎巴嫩', '约旦', '利比亚', '苏丹',
    '索马里', '乍得', '马里', '尼日尔', '尼日利亚', '加纳', '科特迪瓦', '喀麦隆',
    '刚果(金)', '安哥拉', '津巴布韦', '赞比亚', '莫桑比克', '马达加斯加', '巴基斯坦',
    '孟加拉', '尼泊尔', '斯里兰卡', '越南', '柬埔寨', '老挝', '缅甸', '菲律宾',
    '印度尼西亚', '土耳其', '埃及', '摩洛哥', '阿尔及利亚', '委内瑞拉', '尼加拉瓜',
    '海地', '古巴', '朝鲜', '阿富汗', '印度', '巴西'}
# 高风险收货国名单（FX-05）：收货国属此名单 → 命中（本批实际收货国=巴西/印度）
RISK_COUNTRY_LIST = ['巴西', '印度', '俄罗斯', '白俄罗斯', '伊朗', '朝鲜', '叙利亚',
                     '缅甸', '委内瑞拉', '古巴', '苏丹', '利比亚', '阿富汗', '伊拉克', '尼加拉瓜']
FX05_SET = set(RISK_COUNTRY_LIST)

# ============ 评分规则（FX-01~12 + 权重 + 分级 + 强制规则） ============
FEATURES = OrderedDict([
    ('FX-01', ('IP归属国≠收货国', 'ip_country≠收货国（国家级精确匹配）', 25)),
    ('FX-02', ('可疑发卡国卡归属不一致', 'card_country∈可疑发卡国名单 且 ≠收货国', 20)),
    ('FX-03', ('IP归属漂移', '买家近90天IP归属国数≥3', 15)),
    ('FX-04', ('可疑收货地址', 'address_type∈{货代转运仓,PO Box}', 15)),
    ('FX-05', ('高风险收货国', '收货国∈高风险收货国名单', 20)),
    ('FX-06', ('结算币种异常', 'ccy∉{收货国主流币种,USD}', 10)),
    ('FX-07', ('关税申报低报', 'declared_usd < 60%×actual_goods_usd', 30)),
    ('FX-08', ('拆单避税', '同买家同日同国≥2笔，组内每笔declared<免税额度且合计≥免税额度', 20)),
    ('FX-09', ('目的国深夜+时区错位', '目的国当地时间∈[0,6) 且 ip时区≠收货国时区', 10)),
    ('FX-10', ('名单命中', 'ip_prefix/device/bin6/address ∈ 附件04名单库任一（黑/观察均计）', 35)),
    ('FX-11', ('关税退税申报异常', 'refund_claim>0 且（无海关退税记录 或 claim>已实缴关税）', 25)),
    ('FX-12', ('跨境直邮路径风险', 'channel=跨境直邮 且（买家<90天新客 或 可疑收货地址）', 10)),
])
BAND_BLOCK, BAND_MANUAL = 70, 40
# HR-01 名单黑名单命中→自动拦截；HR-02 declared<40% actual→自动拦截；HR-03 退税无海关记录且claim>duty→订单人工复核+退税冻结

# ============ 买家画像库（附件02） ============
# key: (buyer_id, country, register_date, total_orders, orders_90d, ip_count_90d,
#       addr_chg_90d, prior_cb, prior_refund_cnt, vip, note)
BUYERS = {
 'USB-01': ('BB-X-10001', '美国', '2024-03-15', 86, 12, 2, 1, 0, 0, '否', '老客复购'),
 'USB-02': ('BB-X-10002', '美国', '2024-06-20', 132, 18, 2, 0, 0, 0, '是', 'Prime会员'),
 'USB-03': ('BB-X-10003', '美国', '2025-08-01', 24, 9, 2, 1, 0, 0, '否', '近30天多笔小额单'),
 'USB-04': ('BB-X-10004', '美国', '2024-11-11', 45, 6, 1, 0, 0, 0, '否', ''),
 'USB-05': ('BB-X-10005', '美国', '2024-02-28', 210, 25, 3, 2, 1, 1, '是', '企业采购转零售'),
 'USB-06': ('BB-X-10006', '美国', '2024-05-09', 67, 11, 2, 3, 2, 2, '否', '历史拒付2笔'),
 'USB-07': ('BB-X-10007', '美国', '2025-10-20', 6, 6, 4, 5, 0, 0, '否', '地址频繁变更'),
 'USB-SPL': ('BB-X-10008', '美国', '2024-08-08', 33, 8, 1, 0, 0, 0, '否', '拆单观察'),
 'USB-SPL2': ('BB-X-10009', '美国', '2025-03-03', 19, 4, 1, 0, 0, 0, '否', ''),
 'GBB-01': ('BB-X-20001', '英国', '2024-04-10', 58, 9, 2, 1, 0, 0, '否', ''),
 'GBB-02': ('BB-X-20002', '英国', '2024-07-19', 71, 11, 2, 0, 0, 0, '否', ''),
 'GBB-03': ('BB-X-20003', '英国', '2024-03-22', 96, 14, 2, 1, 0, 0, '是', ''),
 'GBB-04': ('BB-X-20004', '英国', '2025-01-08', 22, 4, 1, 0, 0, 0, '否', ''),
 'DEB-01': ('BB-X-30001', '德国', '2024-04-10', 64, 10, 3, 2, 0, 0, '否', 'IP归属国漂移'),
 'DEB-02': ('BB-X-30002', '德国', '2024-07-19', 49, 7, 2, 0, 0, 0, '否', ''),
 'DEB-03': ('BB-X-30003', '德国', '2024-11-05', 37, 5, 2, 1, 0, 0, '否', ''),
 'DEB-04': ('BB-X-30004', '德国', '2025-02-17', 18, 3, 1, 0, 0, 0, '否', ''),
 'FRB-01': ('BB-X-40001', '法国', '2024-05-25', 52, 8, 2, 0, 0, 0, '否', ''),
 'FRB-02': ('BB-X-40002', '法国', '2024-09-08', 44, 6, 3, 2, 1, 1, '否', 'billing/shipping不一致'),
 'FRB-03': ('BB-X-40003', '法国', '2025-04-21', 15, 3, 1, 0, 0, 0, '否', ''),
 'JPB-01': ('BB-X-50001', '日本', '2025-11-05', 4, 4, 1, 0, 0, 0, '否', '新客'),
 'JPB-02': ('BB-X-50002', '日本', '2024-09-01', 47, 8, 2, 1, 0, 0, '否', ''),
 'JPB-03': ('BB-X-50003', '日本', '2025-08-19', 12, 5, 1, 0, 0, 0, '否', '注册恰90天边界'),
 'JPB-04': ('BB-X-50004', '日本', '2025-10-28', 6, 6, 2, 1, 0, 0, '否', ''),
 'AUB-01': ('BB-X-60001', '澳大利亚', '2025-10-18', 9, 9, 1, 0, 0, 0, '否', '新客'),
 'AUB-02': ('BB-X-60002', '澳大利亚', '2024-07-07', 38, 6, 2, 1, 0, 0, '否', ''),
 'SGB-01': ('BB-X-70001', '新加坡', '2025-10-05', 7, 7, 3, 2, 0, 0, '否', '新客+IP漂移'),
 'SGB-02': ('BB-X-70002', '新加坡', '2024-10-10', 29, 5, 2, 0, 0, 0, '否', ''),
 'MYB-01': ('BB-X-80001', '马来西亚', '2024-08-15', 41, 7, 2, 1, 0, 0, '否', ''),
 'MYB-02': ('BB-X-80002', '马来西亚', '2025-01-20', 16, 3, 1, 0, 0, 0, '否', ''),
 'THB-01': ('BB-X-90001', '泰国', '2025-09-12', 11, 4, 3, 1, 0, 0, '否', 'IP归属国漂移'),
 'THB-02': ('BB-X-90002', '泰国', '2024-12-02', 26, 4, 1, 0, 0, 0, '否', ''),
 'KRB-01': ('BB-X-100001', '韩国', '2024-06-14', 63, 9, 2, 0, 0, 0, '否', ''),
 'KRB-02': ('BB-X-100002', '韩国', '2025-05-30', 13, 3, 1, 0, 0, 0, '否', '新客'),
 'ITB-01': ('BB-X-110001', '意大利', '2025-01-08', 21, 4, 2, 0, 0, 0, '否', ''),
 'ITB-02': ('BB-X-110002', '意大利', '2024-10-19', 34, 6, 1, 0, 0, 0, '否', ''),
 'SPB-01': ('BB-X-120001', '西班牙', '2025-02-17', 17, 3, 2, 0, 0, 0, '否', ''),
 'SPB-02': ('BB-X-120002', '西班牙', '2024-11-11', 39, 6, 1, 0, 0, 0, '否', ''),
 'BRB-01': ('BB-X-130001', '巴西', '2024-11-11', 28, 5, 2, 1, 0, 0, '否', ''),
 'BRB-02': ('BB-X-130002', '巴西', '2025-03-03', 14, 3, 1, 0, 0, 0, '否', ''),
 'INB-01': ('BB-X-140001', '印度', '2025-06-11', 19, 4, 2, 0, 1, 1, '否', '历史拒付1笔'),
 'INB-02': ('BB-X-140002', '印度', '2024-08-25', 45, 8, 1, 0, 0, 0, '否', ''),
 'USB-F6': ('BB-X-10010', '美国', '2024-04-18', 92, 14, 2, 1, 1, 0, '否', '设备指纹关联黑名单'),
}

# ============ 订单规格 ============
# (channel, 'MM-DD HH:MM' UTC, country, [(sku,qty)], buyer_key, **kw)
# kw: ip/card/dev/bin6/ipp/addr/addrkw/pay/decl/mode/refund/city/ccy
ORDERS = []
def od(ch, dt, ctry, items, bk, **kw):
    ORDERS.append(dict(ch=ch, dt=dt, ctry=ctry, items=items, bk=bk, **kw))

# ---------- 跨境直邮（22+） ----------
od('跨境直邮','11-10 03:12','美国',[('NB-DB01',4),('FW-80',4)],'USB-01')
od('跨境直邮','11-12 15:40','美国',[('BB-1000',1)],'USB-02')
od('跨境直邮','11-14 08:25','美国',[('BF-250',4),('PT-03',1)],'USB-03')
od('跨境直邮','11-15 10:00','美国',[('BB-1100',1),('CM-90',1),('TK-100',2)],'USB-SPL',decl=('usd',400.0))   # 拆单组A-1
od('跨境直邮','11-15 16:30','美国',[('CS-200',1),('MB-300',1),('FM-02',1),('HT-01',2),('MP-60',2)],'USB-SPL',decl=('usd',400.0))  # 拆单组A-2
od('跨境直邮','11-11 09:05','英国',[('SC-250',4),('BF-150',2)],'GBB-01')
od('跨境直邮','11-13 14:20','英国',[('CM-Winter',2)],'GBB-02')
od('跨境直邮','11-14 12:00','英国',[('TK-100',3),('SW-60',1)],'GBB-03',ip='印度尼西亚',card='菲律宾',addr='PO Box')  # B8 score=70
od('跨境直邮','11-16 10:45','英国',[('HT-01',2),('BB-Rain',1)],'GBB-04')
od('跨境直邮','11-11 10:35','德国',[('BS-4P',1),('MP-60',2)],'DEB-01',ip='波兰')   # M1 score=40
od('跨境直邮','11-13 13:18','德国',[('CM-90',1)],'DEB-02')
od('跨境直邮','11-12 11:19','法国',[('BB-1000',1),('HT-01',2)],'FRB-01',refund=(25.0,'无海关退税记录'))  # F3 HR-03
od('跨境直邮','11-12 17:00','日本',[('FM-02',1),('TK-100',1)],'JPB-01',ip='越南',card='尼日利亚',addr='货代转运仓',addrkw='USGlobalMe')  # F4
od('跨境直邮','11-14 09:00','日本',[('SW-01',1),('HT-01',1)],'JPB-03')   # B7 注册恰90天
od('跨境直邮','11-15 14:30','日本',[('NB-Pull',4),('FW-80',4)],'JPB-02')
od('跨境直邮','11-12 17:00','澳大利亚',[('FM-02',1),('PT-03',1)],'AUB-01',ip='新西兰')  # M2
od('跨境直邮','11-15 11:20','澳大利亚',[('BB-1000',1)],'AUB-02')
od('跨境直邮','11-14 09:00','新加坡',[('SC-250',5),('BF-150',3)],'SGB-01',ip='马来西亚')  # M3
od('跨境直邮','11-16 13:30','新加坡',[('HT-01',2),('BB-Rain',1)],'SGB-02')
od('跨境直邮','11-11 15:10','马来西亚',[('NB-DB02',6),('FW-80',6)],'MYB-01')
od('跨境直邮','11-13 10:00','泰国',[('TK-100',2)],'THB-01',ccy='EUR',ip='中国')  # M7 币种异常
od('跨境直邮','11-15 14:50','泰国',[('CM-Winter',2),('SW-01',1)],'THB-02')
od('跨境直邮','11-13 18:00','韩国',[('HT-01',3),('BB-Rain',1)],'KRB-02',ip='俄罗斯',card='尼日利亚',addr='货代转运仓')  # KR block 80
od('跨境直邮','11-16 10:22','韩国',[('CM-50',5),('BS-300',2)],'KRB-01')
od('跨境直邮','11-13 13:08','意大利',[('MP-60',2),('BS-4P',1)],'ITB-01',decl=0.35)  # F7 HR-02
od('跨境直邮','11-15 10:36','意大利',[('SW-01',1),('MP-60',2)],'ITB-02')
od('保税仓发货','11-14 09:58','西班牙',[('TK-Xmas',2)],'SPB-01',ip='摩洛哥',addr='PO Box',decl=0.45)  # ES score=70（保税路径无FX-12）
od('跨境直邮','11-16 16:21','西班牙',[('SC-250',4),('BF-150',2)],'SPB-02')
od('跨境直邮','11-15 20:00','巴西',[('BB-1100',1),('CM-90',1)],'BRB-01',ip='尼日利亚',card='尼日利亚',addr='公寓')  # M4 65
od('跨境直邮','11-16 09:00','巴西',[('NB-DB01',8),('FW-80',6)],'BRB-02')
od('跨境直邮','11-14 15:00','印度',[('HT-01',3),('BB-Rain',1)],'INB-01',ip='巴基斯坦',card='尼日利亚')  # M5 65
od('跨境直邮','11-16 11:00','印度',[('SC-250',4),('BF-150',2)],'INB-02')

# ---------- 保税仓发货（22） ----------
od('保税仓发货','11-10 02:15','美国',[('NB-DB01',4),('FW-80',4)],'USB-01')
od('保税仓发货','11-12 14:05','美国',[('CS-200',1),('HT-01',2)],'USB-02',card='加拿大')  # B-10 发卡国≠收货国但非可疑国
od('保税仓发货','11-14 16:22','美国',[('TK-100',3),('SW-60',1)],'USB-03')
od('保税仓发货','11-16 10:30','美国',[('CS-200',1),('HT-01',2)],'USB-F6',ipp='45.155.77.')  # F6 HR-01低分强制
od('保税仓发货','11-10 11:08','英国',[('BF-250',4),('PT-03',1)],'GBB-01')
od('保税仓发货','11-12 08:55','英国',[('NB-Pull',5),('BS-300',2)],'GBB-02')
od('保税仓发货','11-15 13:47','英国',[('CM-Winter',2)],'GBB-03')
od('保税仓发货','11-11 09:40','德国',[('BB-1000',1)],'DEB-02',mode='DDP')  # DDP模式覆盖：平台代缴关税计入实付
od('保税仓发货','11-13 10:02','德国',[('CM-90',1)],'DEB-03')
od('保税仓发货','11-15 15:18','德国',[('TK-100',2),('SW-60',1)],'DEB-04',refund=(15.0,'退税审核中'))  # FX-11 score-only
od('保税仓发货','11-16 09:44','德国',[('NB-Pull',6),('FW-80',4)],'DEB-04')
od('保税仓发货','11-12 10:48','法国',[('BF-250',4),('PT-03',1)],'FRB-02')
od('保税仓发货','11-14 14:36','法国',[('HT-01',2),('BB-Rain',1)],'FRB-03')
od('保税仓发货','11-16 11:15','法国',[('SC-250',4),('BF-150',2)],'FRB-03')
od('保税仓发货','11-11 12:30','日本',[('NB-DB02',5),('FW-80',5)],'JPB-02')
od('保税仓发货','11-13 08:15','日本',[('PT-03',1),('TK-100',1)],'JPB-04')
od('保税仓发货','11-15 10:44','日本',[('CM-Winter',2),('SW-01',1)],'JPB-04')
od('保税仓发货','11-12 09:41','澳大利亚',[('PT-03',2),('TP-02',1)],'AUB-02')
od('保税仓发货','11-16 14:52','澳大利亚',[('BF-250',3),('SC-250',2)],'AUB-02')
od('保税仓发货','11-11 16:05','新加坡',[('SC-250',3),('BF-150',2)],'SGB-02')
od('保税仓发货','11-15 11:49','新加坡',[('TK-100',4)],'SGB-02',ccy='USD')  # B-11 非美订单USD结算不触发FX-06
od('保税仓发货','11-13 10:04','马来西亚',[('NB-DB02',6),('FW-80',6)],'MYB-02')
od('保税仓发货','11-10 08:52','泰国',[('FW-80',8),('NB-DB01',4)],'THB-02')
od('保税仓发货','11-14 09:17','泰国',[('PT-03',1),('TK-Xmas',1)],'THB-02')
od('保税仓发货','11-11 13:26','韩国',[('SC-250',4),('PT-03',1)],'KRB-01')
od('保税仓发货','11-15 10:41','韩国',[('CM-Winter',3),('SW-01',1)],'KRB-01')
od('保税仓发货','11-12 09:17','意大利',[('BF-250',3),('SC-250',2)],'ITB-02')
od('保税仓发货','11-16 09:07','意大利',[('TK-100',2),('SW-60',1)],'ITB-02')
od('保税仓发货','11-13 10:44','西班牙',[('BF-250',3),('SC-250',2)],'SPB-02')

# ---------- 跨境支付通道（23） ----------
od('跨境支付通道','11-10 09:12','美国',[('NB-DB01',4),('FW-80',4)],'USB-01')
od('跨境支付通道','11-11 08:00','美国',[('BB-1000',1),('CS-200',1)],'USB-06',ip='俄罗斯',card='尼日利亚',dev='DV-BLK-0001',decl=0.5,pay='境外信用卡(Visa/Mastercard)')  # F1
od('跨境支付通道','11-12 11:26','美国',[('NB-DB02',4),('NB-Pull',2)],'USB-01')
od('跨境支付通道','11-13 14:47','美国',[('BF-150',3),('SC-250',2)],'USB-02')
od('跨境支付通道','11-14 16:12','美国',[('BB-1000',1)],'USB-05')
od('跨境支付通道','11-15 10:02','美国',[('CM-90',1),('MP-60',2)],'USB-03')
od('跨境支付通道','11-16 13:31','美国',[('BB-1100',1)],'USB-05',pay='PayPal')
od('跨境支付通道','11-10 10:35','英国',[('BS-4P',1),('MP-60',1)],'GBB-03',pay='境外电子钱包')
od('跨境支付通道','11-12 09:44','英国',[('NB-Pull',5),('BS-300',2)],'GBB-02',pay='PayPal')
od('跨境支付通道','11-14 11:29','英国',[('TK-100',3),('SW-60',1)],'GBB-04',pay='国际支付聚合(空中云汇)')
od('跨境支付通道','11-15 14:53','英国',[('CM-Winter',2)],'GBB-03')
od('跨境支付通道','11-16 09:17','英国',[('SW-01',2),('MP-60',1)],'GBB-04')
od('跨境支付通道','11-10 11:08','德国',[('BS-300',3),('CM-50',3)],'DEB-03')
od('跨境支付通道','11-12 13:18','德国',[('CM-90',1)],'DEB-02',pay='境外信用卡(Visa/Mastercard)')
od('跨境支付通道','11-14 09:21','德国',[('TK-100',3),('SW-60',1)],'DEB-02',pay='PayPal')
od('跨境支付通道','11-15 11:47','德国',[('NB-Pull',6),('FW-80',4)],'DEB-03',pay='境外电子钱包')
od('跨境支付通道','11-10 10:02','法国',[('NB-DB02',6),('FW-80',6)],'FRB-02',pay='境外信用卡(Visa/Mastercard)')
od('跨境支付通道','11-12 14:39','法国',[('CM-50',5),('BS-300',2)],'FRB-03',pay='PayPal')
od('跨境支付通道','11-14 09:58','法国',[('TK-Xmas',2)],'FRB-03',pay='境外电子钱包')
od('跨境支付通道','11-15 16:21','法国',[('SC-250',4),('BF-150',2)],'FRB-01',pay='国际支付聚合(空中云汇)')
od('跨境支付通道','11-11 10:14','日本',[('MP-60',2),('BS-4P',1)],'JPB-04',pay='境外信用卡(Visa/Mastercard)')
od('跨境支付通道','11-13 14:57','日本',[('SC-250',5),('BF-150',3)],'JPB-02',pay='PayPal')
od('跨境支付通道','11-16 09:33','日本',[('BB-Rain',2),('HT-01',1)],'JPB-04',pay='境外电子钱包')
od('跨境支付通道','11-16 13:25','日本',[('NB-Pull',4),('FW-80',4)],'JPB-02',pay='国际支付聚合(空中云汇)')

# ---------- 边界判例补充订单（FX-07恰60%/FX-11恰=实缴/FX-09恰06:00/观察名单计分） ----------
od('保税仓发货','11-13 10:30','美国',[('NB-DB01',5)],'USB-04',decl=('usd',29.7))   # B-01 申报恰=60%不触发FX-07
od('保税仓发货','11-15 09:18','英国',[('BB-1000',1)],'GBB-04',refund=(5.8,'海关已退'))  # B-05 退税申请恰=实缴关税不触发FX-11
od('跨境直邮','11-14 21:00','日本',[('SW-01',1),('HT-01',1)],'JPB-02',ip='美国')   # B-06 目的国当地恰06:00不触发FX-09
od('保税仓发货','11-14 15:30','德国',[('PT-03',1),('TK-100',1)],'DEB-03',addrkw='MyUS')  # B-15 观察名单命中仅计分不强制

# ============ 订单构建 ============
def build_orders():
    orders = []
    for i, s in enumerate(ORDERS, 1):
        ono = f'XB-{i:04d}'
        ch, dts, ctry, items, bk = s['ch'], s['dt'], s['ctry'], s['items'], s['bk']
        dt_utc = datetime.strptime(f'2025-{dts}', '%Y-%m-%d %H:%M')
        buyer = BUYERS[bk]
        ctry_info = COUNTRIES[ctry]
        ccy = s.get('ccy') or ctry_info['ccy']
        # 商品金额USD
        goods_usd = r2(sum(D2(SKU[sku][2]) * q for sku, q in items))
        total_w = r2(sum(D2(SKU_W[sku]) * q for sku, q in items))
        ship_usd = 6.99 if total_w < 2 else (12.99 if total_w < 8 else 39.99)
        # 申报货值USD
        decl = s.get('decl', 1.0)
        if isinstance(decl, tuple) and decl[0] == 'usd':
            declared_usd = r2(decl[1])
        else:
            declared_usd = r2(D2(goods_usd) * D2(decl))
        # 关税：按申报货值超免税线部分×税率
        duty_free = ctry_info['free']
        duty_paid = r2(max(D2(0), D2(declared_usd) - D2(duty_free)) * D2(ctry_info['rate']))
        # 关税模式
        if declared_usd <= duty_free:
            mode = '免税线内'
        else:
            mode = s.get('mode') or 'DDU'
        paid_usd = r2(D2(goods_usd) + D2(ship_usd) + (D2(duty_paid) if mode == 'DDP' else D2(0)))
        paid_cny = r2(D2(paid_usd) * D2(CNY_PER_USD))
        paid_orig = r2(D2(paid_cny) / D2(RATE_CNY[ccy]))
        # 目的国当地时间
        local_dt = dt_utc + timedelta(hours=ctry_info['tz'])
        # IP/支付/设备字段
        ip = s.get('ip', ctry)
        card = s.get('card', ctry)
        dev = s.get('dev') or ('DV-' + format(abs(hash(ono)) % 0xFFFFFF, '06X'))
        bin6 = s.get('bin6') or ('4' + ''.join(str((abs(hash(ono)) >> (3 * j)) % 10) for j in range(5)))
        ipp = s.get('ipp') or (_ip_prefix(ip, i) + '.')
        addr = s.get('addr', '住宅')
        addrkw = s.get('addrkw', '无')
        pay = s.get('pay') or (PAY_DEFAULT.get(ch) or PAY_XB[i % len(PAY_XB)])
        # 退税
        refund = s.get('refund')
        refund_claim = r2(refund[0]) if refund else 0.0
        refund_status = refund[1] if refund else '无申请'
        # 买家注册天数
        reg_date = date.fromisoformat(buyer[2])
        reg_days = (SNAP - reg_date).days
        orders.append(dict(
            ono=ono, idx=i, ch=ch, dt_utc=dt_utc, order_date=dt_utc.date(),
            ctry=ctry, cty=ctry_info, items=items,
            item_str='、'.join(f'{SKU_NAME[sku]}×{q}' for sku, q in items),
            cat='、'.join(sorted({cat_of(sku) for sku, _ in items})),
            goods_usd=goods_usd, ship_usd=ship_usd, total_w=total_w,
            declared_usd=declared_usd, duty_free=duty_free, duty_rate=ctry_info['rate'],
            duty_paid=duty_paid, mode=mode, paid_usd=paid_usd, paid_cny=paid_cny,
            paid_orig=paid_orig, ccy=ccy, local_dt=local_dt, local_hour=local_dt.hour,
            ip=ip, ip_tz=IP_TZ.get(ip), card=card, dev=dev, bin6=bin6, ipp=ipp,
            addr=addr, addrkw=addrkw, pay=pay,
            buyer_key=bk, buyer_id=buyer[0], buyer_country=buyer[1],
            reg_days=reg_days, vip=buyer[9],
            ip_count_90d=buyer[5], addr_chg_90d=buyer[6],
            prior_cb=buyer[7], prior_refund=buyer[8],
            refund_claim=refund_claim, refund_status=refund_status,
            city=s.get('city') or ctry_info['cities'][i % len(ctry_info['cities'])],
        ))
    return orders

SKU_CAT = {
    'NB-DB01': '纸尿裤', 'NB-DB02': '纸尿裤', 'NB-Pull': '纸尿裤',
    'BF-150': '喂养', 'BF-250': '喂养', 'FM-02': '喂养', 'SC-250': '喂养',
    'PT-03': '家居', 'BS-4P': '家居', 'CM-90': '家居', 'MP-60': '家居',
    'BS-300': '洗护', 'CM-50': '洗护',
    'TK-100': '玩具', 'SW-60': '玩具', 'TK-Xmas': '玩具',
    'HT-01': '出行装备', 'BB-Rain': '出行装备', 'CS-200': '出行装备',
    'MB-300': '出行装备', 'BB-1000': '出行装备', 'BB-1100': '出行装备',
    'SW-01': '睡眠', 'CM-Winter': '童装', 'TP-02': '健康监测',
}
def cat_of(sku):
    return SKU_CAT.get(sku, '其他')

# ============ 名单命中判定（FX-10 + HR-01） ============
def list_match(o):
    """返回 (hit_level_or_None, match_desc)。黑名单命中→HR-01。"""
    for pfx, desc, lv in IP_LIST:
        if o['ipp'].startswith(pfx):
            return ('黑名单' if lv == '黑名单' else '观察名单'), f'IP段{pfx}({desc})'
    for d, desc, lv in DEVICE_LIST:
        if o['dev'] == d:
            return ('黑名单' if lv == '黑名单' else '观察名单'), f'设备{d}({desc})'
    for b, desc, lv in BIN_LIST:
        if o['bin6'] == b:
            return ('黑名单' if lv == '黑名单' else '观察名单'), f'卡BIN{b}({desc})'
    for kw, desc, lv in ADDR_LIST:
        if o['addrkw'] == kw or kw in o['addr']:
            return ('黑名单' if lv == '黑名单' else '观察名单'), f'地址{kw}({desc})'
    return None, ''

# ============ FX-08 拆单避税分组 ============
def detect_split(orders):
    groups = defaultdict(list)
    for o in orders:
        groups[(o['buyer_id'], o['order_date'], o['ctry'])].append(o)
    split_flags = {}
    group_info = []
    for key, g in groups.items():
        if len(g) < 2:
            continue
        free = COUNTRIES[key[2]]['free']
        decls = [o['declared_usd'] for o in g]
        if all(d < free for d in decls) and sum(decls) >= free:
            for o in g:
                split_flags[o['ono']] = True
            group_info.append(dict(buyer=key[0], date=str(key[1]), country=key[2],
                                   count=len(g), declared=[r2(d) for d in decls],
                                   total=r2(sum(decls)), free=free))
        else:
            for o in g:
                split_flags[o['ono']] = False
    return split_flags, group_info

# ============ 特征计算 ============
def compute_features(orders):
    split_flags, split_groups = detect_split(orders)
    for o in orders:
        b = BUYERS[o['buyer_key']]
        o['reg_days'] = (SNAP - date.fromisoformat(b[2])).days
        hits = {}
        # FX-01 IP归属国≠收货国
        hits['FX-01'] = (o['ip'] != o['ctry'], f"IP属地{o['ip']}≠收货国{o['ctry']}" if o['ip'] != o['ctry'] else '')
        # FX-02 可疑发卡国卡归属不一致
        f02 = o['card'] in SUSPICIOUS_CARDS and o['card'] != o['ctry']
        hits['FX-02'] = (f02, f"发卡国{o['card']}∈可疑发卡国名单且≠收货国{o['ctry']}" if f02 else '')
        # FX-03 IP归属漂移
        f03 = o['ip_count_90d'] >= 3
        hits['FX-03'] = (f03, f"买家近90天IP归属国{o['ip_count_90d']}个≥3" if f03 else '')
        # FX-04 可疑收货地址
        f04 = o['addr'] in ('货代转运仓', 'PO Box')
        hits['FX-04'] = (f04, f"收货地址类型={o['addr']}" if f04 else '')
        # FX-05 高风险收货国
        f05 = o['ctry'] in FX05_SET
        hits['FX-05'] = (f05, f"收货国{o['ctry']}∈高风险收货国名单" if f05 else '')
        # FX-06 结算币种异常
        f06 = o['ccy'] not in ALLOWED_CCY[o['ctry']]
        hits['FX-06'] = (f06, f"结算币种{o['ccy']}∉{{{o['ctry']}主流币种,USD}}" if f06 else '')
        # FX-07 关税申报低报
        f07 = D2(o['declared_usd']) < D2(o['goods_usd']) * D2('0.6')
        hits['FX-07'] = (f07, f"申报${o['declared_usd']} < 60%×实际${o['goods_usd']}" if f07 else '')
        # FX-08 拆单避税
        f08 = split_flags.get(o['ono'], False)
        hits['FX-08'] = (f08, '同买家同日同国拆单组：组内每笔申报<免税额且合计≥免税额' if f08 else '')
        # FX-09 目的国深夜+时区错位
        f09 = (0 <= o['local_hour'] < 6) and (o['ip_tz'] is not None and o['ip_tz'] != o['cty']['tz'])
        hits['FX-09'] = (f09, f"目的国当地{o['local_dt'].strftime('%H:%M')}∈[0,6)且IP时区{o['ip_tz']}≠收货国时区{o['cty']['tz']}" if f09 else '')
        # FX-10 名单命中
        lv, desc = list_match(o)
        f10 = lv is not None
        hits['FX-10'] = (f10, f"{desc}({lv})" if f10 else '')
        o['list_level'] = lv or ''
        o['list_desc'] = desc
        # FX-11 关税退税申报异常
        f11 = o['refund_claim'] > 0 and (o['refund_status'] == '无海关退税记录' or o['refund_claim'] > o['duty_paid'] + 0.004)
        hits['FX-11'] = (f11, f"退税申请${o['refund_claim']}({o['refund_status']})>实缴关税${o['duty_paid']}或无海关记录" if f11 else '')
        # FX-12 跨境直邮路径风险
        f12 = (o['ch'] == '跨境直邮' and (o['reg_days'] < 90 or o['addr'] in ('货代转运仓', 'PO Box')))
        hits['FX-12'] = (f12, f"跨境直邮×({'新客<90天' if o['reg_days'] < 90 else '可疑收货地址'})" if f12 else '')
        o['features'] = hits
        # 评分
        score = sum(FEATURES[k][2] for k, (h, _) in hits.items() if h)
        o['score_raw'] = score
        o['score'] = min(100, score)
        hit_codes = [k for k, (h, _) in hits.items() if h]
        o['hit_codes'] = hit_codes
        # 强制规则
        hr = []
        if o['list_level'] == '黑名单':
            hr.append('HR-01')
        if D2(o['declared_usd']) < D2(o['goods_usd']) * D2('0.4'):
            hr.append('HR-02')
        if o['refund_status'] == '无海关退税记录' and o['refund_claim'] > o['duty_paid']:
            hr.append('HR-03')
        o['hr'] = hr
        # 分级处置
        if 'HR-01' in hr or 'HR-02' in hr or o['score'] >= BAND_BLOCK:
            o['grade'] = '高风险'
            o['disposition'] = '自动拦截'
        elif 'HR-03' in hr or o['score'] >= BAND_MANUAL:
            o['grade'] = '中风险'
            o['disposition'] = '人工复核'
        else:
            o['grade'] = '低风险'
            o['disposition'] = '放行'
        o['refund_action'] = '退税申请冻结待核查' if 'HR-03' in hr else ('退税申请随订单复核' if o['refund_claim'] > 0 else '')
    return split_groups

# ============ 写 xlsx 工具 ============
def write_table(wb, name, title, headers, rows, widths):
    ws = wb.create_sheet(name)
    write_title(ws, title, len(headers))
    ws.append(headers)
    style_header(ws, 2, len(headers))
    for row in rows:
        ws.append([row.get(h, '') if isinstance(row, dict) else row for h in (headers if isinstance(row, dict) else [None]*0)] if isinstance(row, dict) else row)
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'
    return ws

def save(wb, path):
    wb.save(path)
    return path

def pct(x):
    return f'{x*100:.1f}%'

# ============ 生成5份附件 ============
def gen_attachments(orders, split_groups):
    # 附件01 跨境订单交易明细
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    hdr = ['订单号', '下单时间(UTC)', '订单日期', '通道', '收货国', '收货城市', '收货地址类型', '地址标签',
           '品类', '商品明细', '结算币种', '实付金额(原币)', '实付金额(USD)', '实付金额(CNY)',
           '履约通道', '支付方式', '发卡国', '卡BIN前6', 'IP属地国', 'IP前缀', '设备ID',
           '目的国当地时间', '买家ID', '买家注册天数']
    rows = []
    for o in orders:
        rows.append([o['ono'], o['dt_utc'].strftime('%Y-%m-%d %H:%M'), str(o['order_date']), o['ch'],
                     o['ctry'], o['city'], o['addr'], o['addrkw'], o['cat'], o['item_str'], o['ccy'],
                     o['paid_orig'], o['paid_usd'], o['paid_cny'], o['ch'], o['pay'], o['card'],
                     o['bin6'], o['ip'], o['ipp'], o['dev'], o['local_dt'].strftime('%Y-%m-%d %H:%M'),
                     o['buyer_id'], o['reg_days']])
    write_table(wb, '订单明细', f'{BRAND}跨境订单交易明细（双11大促周 2025-11-10~11-16，评分基准日2025-11-17）',
                hdr, rows, [10, 18, 12, 14, 10, 12, 12, 14, 14, 30, 8, 14, 14, 14, 14, 22, 10, 10, 10, 16, 14, 18, 14, 12])
    write_table(wb, '字段口径', '跨境订单字段口径说明',
                ['字段', '口径'], [
                    ['下单时间(UTC)', '订单创建时间，UTC时区；目的国当地时间=UTC+收货国时区偏移（附件03时区表）'],
                    ['通道', '保税仓发货=保税综试区保税仓履约；跨境直邮=境外直邮国际物流；跨境支付通道=境外卡/PayPal/境外钱包/国际支付聚合'],
                    ['实付金额', '订单实付=商品USD+国际运费USD+(DDP模式下已代缴关税)；原币=实付CNY÷附件03汇率；CNY=USD×7.20'],
                    ['发卡国', '支付卡/账户归属国；保税综试区跨境支付与国际物流直邮通道按买家常用支付卡归属国记录'],
                    ['IP属地国', '下单IP归属国家（国家级）；FX-01按国家级精确匹配，不按城市'],
                    ['设备ID/卡BIN/IP前缀', '风控设备指纹/卡BIN前6位/IP段前缀，用于附件04名单匹配'],
                    ['买家注册天数', '评分基准日2025-11-17减注册日期；<90天为新客'],
                ], [18, 96])
    save(wb, os.path.join(ATT, '附件01_跨境订单交易明细.xlsx'))

    # 附件02 买家画像库
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    hdr = ['买家ID', '常用收货国', '注册日期', '注册天数(基准日)', '累计订单数', '近90天订单数',
           '近90天IP归属国数', '近90天地址变更次数', '历史拒付次数', '历史退款申请次数', 'VIP', '买家备注']
    rows = []
    for k, b in BUYERS.items():
        rd = (SNAP - date.fromisoformat(b[2])).days
        rows.append([b[0], b[1], b[2], rd, b[3], b[4], b[5], b[6], b[7], b[8], b[9], b[10]])
    rows.sort(key=lambda r: r[0])
    write_table(wb, '买家画像', f'{BRAND}跨境买家画像库（{len(BUYERS)}个买家，基准日2025-11-17）',
                hdr, rows, [14, 12, 12, 14, 12, 14, 16, 16, 12, 14, 8, 30])
    write_table(wb, '字段口径', '买家画像字段口径',
                ['字段', '口径'], [
                    ['注册天数', '2025-11-17减注册日期；FX-12新客判定=<90天（恰90天不触发）'],
                    ['近90天IP归属国数', '近90天下单IP归属国家去重数；FX-03判定≥3'],
                    ['历史拒付/退款', '跨境业务累计拒付笔数/关税及订单退款申请次数'],
                ], [18, 96])
    save(wb, os.path.join(ATT, '附件02_跨境买家画像库.xlsx'))

    # 附件03 评分规则与参数
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    hdr = ['特征编号', '特征名称', '判定公式/口径', '权重']
    rows = [[k, v[0], v[1], v[2]] for k, v in FEATURES.items()]
    write_table(wb, '特征规则', f'{BRAND}跨境交易欺诈评分特征规则 FX-01~12（命中加权，封顶100）',
                hdr, rows, [10, 20, 80, 8])
    write_table(wb, '分级与强制规则', '评分分级阈值与强制规则（优先于评分）',
                ['规则', '内容', '说明'], [
                    ['LV-高风险', 'score≥70 → 高风险·建议自动拦截', '评分达到拦截线'],
                    ['LV-中风险', '40≤score<70 → 中风险·人工复核', '评分达到复核线'],
                    ['LV-低风险', 'score<40 → 低风险·放行', '默认放行'],
                    ['HR-01', 'FX-10名单命中且名单级别=黑名单 → 自动拦截', '强制规则优先于评分，即使score<40'],
                    ['HR-02', 'declared_usd < 40%×actual_goods_usd（极端低报）→ 自动拦截', '强制规则优先于评分'],
                    ['HR-03', '退税申请无海关退税记录且申请额>已实缴关税 → 订单强制人工复核+退税申请冻结', '退税欺诈实锤路径'],
                    ['评分封顶', 'risk_score=min(100, Σ命中特征权重)', '多特征叠加不超过100'],
                ], [14, 70, 60])
    # 国家参数表
    hdr2 = ['收货国', '币种', 'UTC偏移', '免税额度(USD)', '关税税率', '风险级', '主流结算币种']
    rows2 = [[c, v['ccy'], v['tz'], v['free'], v['rate'], v['risk'], v['ccy']] for c, v in COUNTRIES.items()]
    write_table(wb, '国家参数', '收货国币种/时区/免税额度/关税税率/风险级参数表',
                hdr2, rows2, [10, 8, 10, 14, 10, 8, 14])
    # 汇率表
    hdr3 = ['币种', '人民币/单位', '折USD(USD=7.20CNY口径)']
    rows3 = []
    for ccy, rate in RATE_CNY.items():
        rows3.append([ccy, rate, round(rate / CNY_PER_USD, 4)])
    write_table(wb, '汇率表', '结算币种汇率表（1单位原币=RATE CNY；USD=7.20 CNY）',
                hdr3, rows3, [10, 14, 20])
    # 运费分档
    write_table(wb, '运费分档', '国际运费分档（按订单总重kg）',
                ['总重区间', '国际运费USD', '说明'], [
                    ['<2.0kg', 6.99, '小包经济'],
                    ['2.0~8.0kg', 12.99, '标准快递'],
                    ['≥8.0kg', 39.99, '大件货运'],
                ], [14, 14, 30])
    # SKU价格表
    hdr4 = ['SKU', '商品名称', '类目', '重量kg', '零售价USD']
    rows4 = [[sku, SKU_NAME[sku], cat_of(sku), SKU_W[sku], SKU[sku][2]] for sku in sorted(set(s for _, items in [(0, o['items']) for o in ORDERS] for s, _ in items))]
    write_table(wb, '商品价格基准', '跨境商品零售价基准（USD）与重量（实际货值/运费计算依据）',
                hdr4, rows4, [12, 26, 12, 10, 12])
    save(wb, os.path.join(ATT, '附件03_欺诈评分规则与参数.xlsx'))

    # 附件04 名单与归属库
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    write_table(wb, 'IP段名单', 'IP段名单库（FX-10匹配：ip_prefix前缀startswith）',
                ['IP段前缀', '说明', '级别'], IP_LIST, [14, 26, 10])
    write_table(wb, '设备名单', '设备指纹名单库（FX-10匹配：device_id精确）',
                ['设备ID', '说明', '级别'], DEVICE_LIST, [16, 30, 10])
    write_table(wb, '卡BIN名单', '支付卡BIN前6位名单库（FX-10匹配：bin6精确）',
                ['BIN前6位', '说明', '级别'], BIN_LIST, [14, 26, 10])
    write_table(wb, '地址关键词库', '可疑收货地址关键词库（FX-10匹配：地址标签/地址文本）',
                ['关键词', '说明', '级别'], ADDR_LIST, [16, 26, 10])
    write_table(wb, '国家风险名单', '收货国/发卡国风险名单',
                ['类别', '名单内容', '用途'], [
                    ['高风险收货国', '、'.join(RISK_COUNTRY_LIST), 'FX-05：收货国∈此名单命中'],
                    ['可疑发卡国', '、'.join(sorted(SUSPICIOUS_CARDS)), 'FX-02：发卡国∈此名单且≠收货国命中'],
                ], [14, 90, 50])
    write_table(wb, '匹配说明', '名单匹配与级别说明',
                ['项目', '口径'], [
                    ['匹配方式', 'ip_prefix按前缀startswith、device_id/bin6/地址关键词精确匹配；命中任一来源即FX-10命中'],
                    ['级别语义', '黑名单=HR-01强制拦截级；观察名单=仅计入FX-10得分(+35)不强制'],
                    ['高风险收货国', 'FX-05按收货国字段匹配；本批实际收货国命中=巴西/印度'],
                    ['可疑发卡国', 'FX-02要求发卡国∈可疑名单且≠收货国；发卡国=收货国不触发'],
                ], [16, 96])
    save(wb, os.path.join(ATT, '附件04_名单与归属库.xlsx'))

    # 附件05 关税申报与退税明细
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    hdr = ['订单号', '收货国', '品类', '申报品名', '申报货值USD', '实际货值USD', '申报比例',
           '免税额度USD', '关税税率', '关税模式', '关税实缴USD', '退税申请USD', '退税状态', '备注']
    rows = []
    for o in orders:
        decl_ratio = o['declared_usd'] / o['goods_usd'] if o['goods_usd'] else 0
        note = ''
        if o['refund_claim'] > 0:
            note = '有退税申请'
        if D2(o['declared_usd']) < D2(o['goods_usd']) * D2('0.6'):
            note = (note + ';' if note else '') + '申报低报'
        rows.append([o['ono'], o['ctry'], o['cat'], o['cat'] + '制品', o['declared_usd'], o['goods_usd'],
                     round(decl_ratio, 4), o['duty_free'], o['duty_rate'], o['mode'], o['duty_paid'],
                     o['refund_claim'], o['refund_status'], note])
    write_table(wb, '关税退税明细', f'{BRAND}关税申报与退税明细（{len(orders)}笔，关税按申报货值超免税线部分×税率计征）',
                hdr, rows, [10, 10, 14, 16, 12, 12, 10, 12, 10, 10, 12, 12, 14, 20])
    write_table(wb, '口径说明', '关税与退税口径说明',
                ['项目', '口径'], [
                    ['申报货值USD', '跨境清关申报货值（美元口径）；实际货值USD=订单商品零售价USD合计'],
                    ['关税实缴', 'max(0, 申报货值-免税额度)×关税税率；低报即少缴关税（欺诈损失点）'],
                    ['关税模式', '免税线内=申报≤免税额度；DDU=买家自理关税；DDP=平台/商家代缴'],
                    ['退税申请', '买家就已实缴关税申请的退款金额与海关退税记录状态'],
                    ['FX-11判定', '申请额>0且（海关无退税记录 或 申请额>已实缴关税+0.004）→ 命中；HR-03=无记录且申请>实缴→订单人工复核+退税冻结'],
                ], [16, 96])
    save(wb, os.path.join(ATT, '附件05_关税申报与退税明细.xlsx'))

# ============ 生成交付物 ============
def gen_deliverable(orders, split_groups):
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    # Sheet1 评分总表
    hdr = ['订单号', '通道', '收货国', '买家ID', '订单金额USD', '命中特征', '命中数', '评分', '风险级', '处置', '强制规则', '退税处置']
    rows = []
    for o in orders:
        rows.append([o['ono'], o['ch'], o['ctry'], o['buyer_id'], o['paid_usd'],
                     '、'.join(o['hit_codes']), len(o['hit_codes']), o['score'], o['grade'],
                     o['disposition'], '、'.join(o['hr']) if o['hr'] else '', o['refund_action']])
    write_table(wb, '评分总表', f'{BRAND}跨境交易欺诈评分总表（{len(orders)}笔，基准日2025-11-17）',
                hdr, rows, [10, 14, 10, 14, 12, 30, 8, 8, 10, 10, 14, 22])
    # Sheet2 特征判定明细
    hdr2 = ['订单号'] + [k for k in FEATURES.keys()] + ['评分', '处置']
    rows2 = []
    for o in orders:
        row = [o['ono']] + [('✓' if o['features'][k][0] else '') for k in FEATURES.keys()] + [o['score'], o['disposition']]
        rows2.append(row)
    write_table(wb, '特征判定明细', '逐笔订单特征命中明细（✓=命中）', hdr2,
                rows2, [10] + [7]*12 + [8, 10])
    # Sheet3 分级处置汇总
    bands = {'自动拦截': [], '人工复核': [], '放行': []}
    for o in orders:
        bands[o['disposition']].append(o)
    total_usd = sum(o['paid_usd'] for o in orders)
    total_cny = sum(o['paid_cny'] for o in orders)
    hdr3 = ['处置级', '笔数', '占比', '金额USD', '金额USD占比', '金额CNY', '涉及买家数', '主要命中特征']
    rows3 = []
    feat_cnt = Counter()
    for o in orders:
        for c in o['hit_codes']:
            feat_cnt[c] += 1
    for disp in ['自动拦截', '人工复核', '放行']:
        g = bands[disp]
        amt = sum(o['paid_usd'] for o in g)
        amt_cny = sum(o['paid_cny'] for o in g)
        buyers = len(set(o['buyer_id'] for o in g))
        top = '、'.join([c for c, _ in feat_cnt.most_common(3)]) if disp != '放行' else '无显著命中'
        rows3.append([disp, len(g), pct(len(g)/len(orders)), round(amt, 2), pct(amt/total_usd) if total_usd else '0%',
                      round(amt_cny, 2), buyers, top])
    rows3.append(['合计', len(orders), '100.0%', round(total_usd, 2), '100.0%', round(total_cny, 2),
                  len(set(o['buyer_id'] for o in orders)), ''])
    write_table(wb, '分级处置汇总', f'分级处置汇总（金额口径：实付USD/CNY；占比分母=全部{len(orders)}笔/总额）',
                hdr3, rows3, [12, 8, 10, 12, 12, 14, 12, 30])
    # Sheet4 强制规则与名单命中
    hdr4 = ['订单号', '通道', '收货国', '买家ID', '命中特征', '评分', '强制规则', '名单命中明细', '处置', '说明']
    rows4 = []
    for o in orders:
        if o['hr'] or o['list_level']:
            rows4.append([o['ono'], o['ch'], o['ctry'], o['buyer_id'], '、'.join(o['hit_codes']),
                          o['score'], '、'.join(o['hr']), o['list_desc'], o['disposition'],
                          '强制规则优先于评分' if o['hr'] else '名单命中计分'])
    write_table(wb, '强制规则与名单', '强制规则命中与名单命中订单（HR优先于评分分级）',
                hdr4, rows4, [10, 14, 10, 14, 24, 8, 14, 30, 10, 24])
    # Sheet5 边界判例说明
    write_table(wb, '边界判例', '评分边界判例说明（判定均按规则原文开闭区间）',
                ['判例', '订单/对象', '边界条件', '判定结果', '说明'], boundary_cases(orders),
                [8, 22, 44, 30, 60])
    # Sheet6 跨境与国内口径差异
    write_table(wb, '口径差异', '跨境评分口径与国内评分口径差异说明（与T4国内评分姊妹题对照）',
                ['维度', '跨境口径（本题）', '国内口径（对照）', '差异说明'], domestic_diff_rows(),
                [14, 44, 40, 50])
    # Sheet7 口径说明
    write_table(wb, '口径说明', '评分口径与数据血缘说明',
                ['口径项', '公式/定义', '数据来源'], [
                    ['risk_score', 'min(100, Σ命中特征权重)', '特征判定明细sheet'],
                    ['分级', '≥70拦截/40~69人工/<40放行；HR-01/02强制拦截、HR-03强制人工', '附件03规则'],
                    ['金额口径', '实付USD=商品USD+运费USD+(DDP关税)；CNY=USD×7.20；原币=CNY÷RATE', '附件03汇率表'],
                    ['关税', 'max(0,申报USD-免税额)×税率；低报即少缴', '附件05关税退税明细'],
                    ['FX-08拆单', '同买家同日同收货国≥2笔，组内每笔declared<免税额且合计≥免税额', '订单日期+买家+收货国分组'],
                    ['FX-09时区', '目的国当地时间=UTC+收货国时区偏移（附件03时区表，含夏令时）', '订单UTC时间+国家参数'],
                    ['名单匹配', 'ip_prefix前缀/device/bin6/地址关键词 ∈ 附件04名单库', '附件04名单与归属库'],
                ], [16, 70, 50])
    save(wb, os.path.join(DEL, '跨境交易欺诈评分报告.xlsx'))

def boundary_cases(orders):
    """从订单中提取边界判例（按特征/数值谓词定位，不依赖订单号）。"""
    cases = []
    def find(pred):
        for o in orders:
            if pred(o):
                return o
        return None
    def ratio(o):
        return o['declared_usd'] / o['goods_usd'] if o['goods_usd'] else 0
    # B1 申报恰=60%不触发
    o = find(lambda x: abs(ratio(x) - 0.6) < 0.001)
    if o:
        cases.append(['B-01', o['ono'], f"申报${o['declared_usd']}=60%×实际${o['goods_usd']}（恰60%）",
                      'FX-07不触发（严格<60%）', '金额恰=阈值归下：申报比例=0.60不满足<0.60，判例确认贴线归下'])
    # B2 申报<60%但≥40%：FX-07触发但HR-02不触发
    o = find(lambda x: 0.4 <= ratio(x) < 0.6 and x['features']['FX-07'][0])
    if o:
        cases.append(['B-02', o['ono'], f"申报比例={ratio(o):.2f}（<60%但≥40%）",
                      'FX-07触发+30，HR-02不触发', '低报但未达极端40%线：按评分分级，叠加FX-01/FX-04后score=70拦截'])
    # B3 拆单组（合计恰=免税额归上触发）
    sg = [o for o in orders if o['features']['FX-08'][0]]
    if sg:
        g = sg[0]
        grp = [x for x in orders if x['buyer_id'] == g['buyer_id'] and x['order_date'] == g['order_date'] and x['ctry'] == g['ctry']]
        tot = round(sum(x['declared_usd'] for x in grp), 2)
        cases.append(['B-03', '、'.join(x['ono'] for x in grp),
                      f"同买家同日同国拆单{len(grp)}笔：申报合计${tot}=免税额${g['duty_free']}（恰等归上）",
                      'FX-08两笔均触发+20', '组内每笔declared<免税额且合计≥免税额（恰等归上）；若合计<免税额则不触发'])
    # B4 拆单合计<免税额不触发（规则说明判例）
    cases.append(['B-04', '规则判定', '同买家同日同国拆单但申报合计<免税额度',
                  'FX-08不触发', '拆单须"组内每笔<免税额 且 合计≥免税额度"同时满足；合计不足免税线不构成避税嫌疑'])
    # B5 退税claim=实缴
    o = find(lambda x: x['refund_status'] == '海关已退')
    if o:
        cases.append(['B-05', o['ono'], f"退税申请${o['refund_claim']} vs 实缴关税${o['duty_paid']}（恰相等）",
                      'FX-11不触发（需>实缴或无海关记录）', '申请额不超已实缴关税且海关有退税记录，不构成退税欺诈嫌疑'])
    # B6 当地时间恰06:00
    o = find(lambda x: x['local_hour'] == 6 and x['ip'] != x['ctry'])
    if o:
        cases.append(['B-06', o['ono'], f"目的国当地{o['local_dt'].strftime('%H:%M')}恰=06:00且IP属地{o['ip']}≠收货国",
                      'FX-09不触发（[0,6)开区间）', '当地时间恰=06:00不满足<6:00，时段边界归下'])
    # B7 注册恰90天
    o = find(lambda x: x['reg_days'] == 90)
    if o:
        cases.append(['B-07', o['ono'], f"买家注册天数={o['reg_days']}恰=90天+跨境直邮",
                      'FX-12不触发（新客需<90天）', '注册恰90天不满足<90，履约路径风险不触发'])
    # B8 score恰70
    o70 = [x for x in orders if x['score'] == 70]
    for x in o70[:1]:
        cases.append(['B-08', x['ono'], f"评分={x['score']}恰=70", '自动拦截（≥70归上）',
                      f"命中{'、'.join(x['hit_codes'])}合计70分，贴线归上判拦截"])
    # B9 score恰40
    o40 = [x for x in orders if x['score'] == 40]
    for x in o40[:1]:
        cases.append(['B-09', x['ono'], f"评分={x['score']}恰=40", '人工复核（≥40归上）',
                      f"命中{'、'.join(x['hit_codes'])}合计40分，贴线归上判人工复核"])
    # B10 卡归属不一致但非可疑国
    o = find(lambda x: x['card'] != x['ctry'] and x['card'] not in SUSPICIOUS_CARDS)
    if o:
        cases.append(['B-10', o['ono'], f"发卡国{o['card']}≠收货国{o['ctry']}但发卡国∉可疑发卡国名单",
                      'FX-02不触发', '卡归属不一致但发卡国非可疑名单（如美加欧互发卡常见），不命中'])
    # B11 币种边界：USD豁免 vs 非主流币种命中
    o = find(lambda x: x['ccy'] == 'USD' and x['ctry'] != '美国' and not x['features']['FX-06'][0])
    if o:
        cases.append(['B-11', o['ono'], f"收货国{o['ctry']}订单以USD结算", 'FX-06不触发（USD通用结算豁免）',
                      'USD为平台通用结算币种，不计币种异常'])
    o2 = find(lambda x: x['ccy'] not in ALLOWED_CCY[x['ctry']] and x['ccy'] != 'USD')
    if o2:
        cases.append(['B-12', o2['ono'], f"收货国{o2['ctry']}订单以{o2['ccy']}结算", 'FX-06触发+10',
                      f"{o2['ccy']}∉{{{o2['ctry']}主流币种,USD}}，币种异常命中"])
    # B13 IP归属=收货国（国家级）
    o = find(lambda x: x['ip'] == x['ctry'] and x['addr'] == '住宅')
    if o:
        cases.append(['B-13', o['ono'], f"IP属地={o['ip']}=收货国{o['ctry']}", 'FX-01不触发',
                      '国家级一致即不触发（不看城市/详细地址差异）'])
    # B14 黑名单vs观察名单
    ob = [x for x in orders if x['list_level'] == '黑名单']
    ow = [x for x in orders if x['list_level'] == '观察名单']
    if ob:
        cases.append(['B-14', ob[0]['ono'], f"名单命中级别=黑名单（{ob[0]['list_desc']}）", 'HR-01强制拦截',
                      '黑名单命中即自动拦截，不论评分高低'])
    if ow:
        cases.append(['B-15', ow[0]['ono'], f"名单命中级别=观察名单（{ow[0]['list_desc']}）", '仅计FX-10得分+35',
                      '观察名单不强制，按评分分级'])
    return cases[:16]

def domestic_diff_rows():
    return [
        ['地址核验', 'FX-01 IP属地国≠收货国（国家级）+FX-04可疑地址类型+FX-12直邮路径',
         '收货地不一致按省/市级+地址簿核验+电话核验', '跨境无法电话/上门核验海外地址，IP归属与地址类型权重更高；国内有地址簿与电话核验兜底'],
        ['身份核验', '无身份证/手机号因子；以支付卡归属国+设备指纹+IP归属替代',
         '身份证一致性+手机号实名+设备指纹', '跨境买家无国内实名体系，支付卡BIN归属国成为身份代理因子（FX-02）'],
        ['关税/退税', 'FX-07申报低报+FX-08拆单避税+FX-11退税申报异常（跨境独有）',
         '无关税申报/退税环节', '关税欺诈（低报/拆单/退税造假）是跨境特有欺诈面，国内口径无对应特征'],
        ['币种/时区', 'FX-06结算币种异常+FX-09目的国深夜下单+IP时区错位',
         '单一人民币+国内时区', '跨境多币种结算与多时区下单需换算口径；国内无此维度'],
        ['履约路径', 'FX-12跨境直邮×新客/可疑地址（保税仓为低风险基准路径）',
         '仓内拦截/到店自提', '跨境直邮暴露地址欺诈面高于保税仓集中验货；处置动作也不同（退件/扣留vs仓内拦截）'],
        ['名单体系', 'FX-10 IP段/设备/BIN/地址关键词名单（黑名单HR-01/观察名单计分）',
         '国内黑名单（手机号/身份证/设备/地址）', '跨境名单覆盖IP段、发卡BIN、海外转运地址；国内名单覆盖实名维度'],
        ['评分结构', 'FX-01~12命中加权封顶100，≥70拦截/40~69人工/<40放行',
         'T4国内：四因子族加权（设备/行为/订单/历史）五级分档', '跨境用特征命中加权+强制规则；国内用因子族加权+阈值分级，模型结构不同'],
        ['强制规则', 'HR-01黑名单/HR-02极端低报/HR-03退税无记录',
         'FR-01~04（黑名单/高频/大额/高风险设备）', '跨境强制规则聚焦关税与名单；国内聚焦行为频率与金额'],
    ]

# ============ stats.json ============
def build_stats(orders, split_groups):
    total = len(orders)
    disp_cnt = Counter(o['disposition'] for o in orders)
    grade_cnt = Counter(o['grade'] for o in orders)
    feat_cnt = Counter()
    for o in orders:
        for c in o['hit_codes']:
            feat_cnt[c] += 1
    band_amount = {}
    for disp in ['自动拦截', '人工复核', '放行']:
        g = [o for o in orders if o['disposition'] == disp]
        band_amount[disp] = dict(count=len(g), paid_usd=round(sum(o['paid_usd'] for o in g), 2),
                                 paid_cny=round(sum(o['paid_cny'] for o in g), 2),
                                 buyers=len(set(o['buyer_id'] for o in g)))
    total_usd = round(sum(o['paid_usd'] for o in orders), 2)
    total_cny = round(sum(o['paid_cny'] for o in orders), 2)
    hr_cases = [dict(ono=o['ono'], hr=o['hr'], score=o['score'], list_level=o['list_level'])
                for o in orders if o['hr'] or o['list_level']]
    # score分布
    score_dist = Counter()
    for o in orders:
        if o['score'] >= 90: score_dist['90+'] += 1
        elif o['score'] >= 70: score_dist['70-89'] += 1
        elif o['score'] >= 40: score_dist['40-69'] += 1
        else: score_dist['<40'] += 1
    stats = dict(
        tid=TID,
        scenario='棉朵BloomBaby跨境事业部B2C出海订单欺诈评分（双11大促周）',
        window='2025-11-10~11-16 UTC下单，评分基准日2025-11-17',
        order_count=total,
        buyer_count=len(set(o['buyer_id'] for o in orders)),
        country_count=len(set(o['ctry'] for o in orders)),
        channel_count=len(set(o['ch'] for o in orders)),
        currency_count=len(set(o['ccy'] for o in orders)),
        channel_dist=dict(Counter(o['ch'] for o in orders)),
        country_dist=dict(Counter(o['ctry'] for o in orders)),
        disposition=dict(disp_cnt),
        grade=dict(grade_cnt),
        band_amount=band_amount,
        total=dict(paid_usd=total_usd, paid_cny=total_cny),
        feature_hit_count=dict(sorted(feat_cnt.items())),
        score_dist=dict(score_dist),
        hr_cases=hr_cases,
        split_groups=split_groups,
        top_scores=sorted([(o['ono'], o['score'], o['ctry'], '、'.join(o['hit_codes'])) for o in orders],
                          key=lambda x: -x[1])[:12],
        boundary=dict(
            decl_60pct_no_hit=[o['ono'] for o in orders if abs(o['declared_usd']/o['goods_usd']-0.6)<0.001][:3],
            score_70=[o['ono'] for o in orders if o['score']==70],
            score_40=[o['ono'] for o in orders if o['score']==40],
            reg_90d=[o['ono'] for o in orders if o['reg_days']==90],
            local_0600=[o['ono'] for o in orders if o['local_hour']==6 and o['ip']!=o['ctry']],
        ),
    )
    return stats

def main():
    orders = build_orders()
    split_groups = compute_features(orders)
    # 打印分布供核对
    print('orders=', len(orders))
    print('disposition=', dict(Counter(o['disposition'] for o in orders)))
    print('score>=70:', [(o['ono'], o['score'], o['ctry']) for o in orders if o['score'] >= 70])
    print('score 40-69:', [(o['ono'], o['score'], o['ctry']) for o in orders if 40 <= o['score'] < 70])
    print('split_groups=', split_groups)
    gen_attachments(orders, split_groups)
    gen_deliverable(orders, split_groups)
    stats = build_stats(orders, split_groups)
    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('stats ->', sp)

if __name__ == '__main__':
    main()
