#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037508730965801 测算汇率波动影响（P2 meta_hit=false）
# 场景：棉朵BloomBaby 集团多币种资金池汇兑损益（已实现 vs 未实现重估）与锁汇/自然对冲方案测算。
# 时间锚点：2025-12-01（Q4 10-11月月度重估 + 12月黑五/圣诞回款高峰锁汇方案决策）。
# 覆盖币种：USD / EUR / GBP / MXN / JPY 五币种资金池。
# 与同 s3 姊妹题 T3(7709037477776199460) 差异化：本题聚焦集团司库资金池口径的应收/应付自然对冲、
# 已实现与期末未实现重估、远期掉期贴水成本及三套对冲策略情景测算，不涉及单SKU零售端调价。
import json
import os
import sys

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

TID = '7709037508730965801'
REPORT_DATE = '2025-12-01'
CLOSE_DATE = '2025-11-30'
CURRENCIES = ['USD', 'EUR', 'GBP', 'MXN', 'JPY']
LOCK_DAYS = 30
YEAR_DAYS = 360

# ============================================================
# 1. 原始输入数据：Q4 (10-11月) 五币种外币应收回款台账 (23笔)
# 字段：id, month, book_date, channel, desc, ccy, amt, book_fx,
#       status, settle_date, settle_fx, due_date, note
# ============================================================
AR_Q4 = [
    # USD (6笔: 3已结汇 + 3未结汇)
    ('AR-01', '2025-10', '2025-10-12', 'Amazon US', '10月上旬FBA回款结算', 'USD', 185000.00, 7.1100, '已结汇', '2025-10-28', 7.1450, '2025-10-26', '人民币走弱时结汇产生正收益'),
    ('AR-02', '2025-10', '2025-10-26', 'TikTok Shop US', '10月下旬达人直播回款', 'USD', 110000.00, 7.1250, '已结汇', '2025-11-10', 7.1050, '2025-11-09', 'T+14结汇汇兑微亏'),
    ('AR-03', '2025-11', '2025-11-08', 'Amazon US', '双11前置期北美站回款', 'USD', 215000.00, 7.1300, '已结汇', '2025-11-22', 7.0900, '2025-11-22', '11月中旬美元回落致结汇亏损'),
    ('AR-04', '2025-11', '2025-11-18', 'Shopify 独立站(US)', '独立站信用卡待结算款', 'USD', 150000.00, 7.1200, '未结汇', '-', None, '2025-12-05', '在途待清算'),
    ('AR-05', '2025-11', '2025-11-25', 'Amazon US', '11月下旬FBA滚动预留金', 'USD', 230000.00, 7.1000, '未结汇', '-', None, '2025-12-09', 'T+14账期未到期'),
    ('AR-06', '2025-11', '2025-11-29', 'TikTok Shop US', '黑五首波已发货待结应收', 'USD', 160000.00, 7.0800, '未结汇', '-', None, '2025-12-13', '黑五首波应收未结汇'),

    # EUR (6笔: 3已结汇 + 3未结汇)
    ('AR-07', '2025-10', '2025-10-14', 'Amazon DE', '德国站10月上旬回款', 'EUR', 92000.00, 7.8000, '已结汇', '2025-10-29', 7.8350, '2025-10-28', '10月底欧元走强贡献正收益'),
    ('AR-08', '2025-10', '2025-10-28', 'Amazon FR/IT', '法意站10月下旬回款', 'EUR', 68000.00, 7.8200, '已结汇', '2025-11-12', 7.7750, '2025-11-11', '11月欧元回调致结汇亏损'),
    ('AR-09', '2025-11', '2025-11-10', 'Amazon DE', '德国站11月上旬大件出货回款', 'EUR', 85000.00, 7.7900, '已结汇', '2025-11-24', 7.7400, '2025-11-24', '11月下旬欧元延续走弱'),
    ('AR-10', '2025-11', '2025-11-19', 'Shopify 独立站(EU)', '欧洲独立站待结算应收', 'EUR', 65000.00, 7.7800, '未结汇', '-', None, '2025-12-06', '在途待清算'),
    ('AR-11', '2025-11', '2025-11-26', 'Amazon DE', '德国站黑五预热周应收', 'EUR', 115000.00, 7.7500, '未结汇', '-', None, '2025-12-10', 'T+14账期未到期'),
    ('AR-12', '2025-11', '2025-11-29', 'Amazon FR/IT', '法意站黑五首波应收', 'EUR', 75000.00, 7.7400, '未结汇', '-', None, '2025-12-14', '黑五首波在途'),

    # GBP (4笔: 2已结汇 + 2未结汇)
    ('AR-13', '2025-10', '2025-10-16', 'Amazon UK', '英国站10月常规回款', 'GBP', 64000.00, 9.0900, '已结汇', '2025-10-30', 9.1200, '2025-10-30', '英镑小幅走强结汇获益'),
    ('AR-14', '2025-11', '2025-11-11', 'TikTok Shop UK', '英国TTS母婴达人专场回款', 'GBP', 56000.00, 9.1000, '已结汇', '2025-11-25', 9.0450, '2025-11-25', '英镑走软致结汇亏损'),
    ('AR-15', '2025-11', '2025-11-22', 'Amazon UK', '英国站11月下旬滚动应收', 'GBP', 95000.00, 9.0800, '未结汇', '-', None, '2025-12-08', 'T+14账期未到期'),
    ('AR-16', '2025-11', '2025-11-29', 'TikTok Shop UK', '英国站黑五首波在途应收', 'GBP', 65000.00, 9.0400, '未结汇', '-', None, '2025-12-13', '黑五首波在途'),

    # MXN (4笔: 2已结汇 + 2未结汇)
    ('AR-17', '2025-10', '2025-10-18', 'Mercado Libre 墨西哥站', '10月美客多常规回款', 'MXN', 1450000.00, 0.4100, '已结汇', '2025-11-02', 0.4060, '2025-11-02', '比索贬值致结汇汇损'),
    ('AR-18', '2025-11', '2025-11-09', 'Mercado Libre 墨西哥站', '11月上旬Buen Fin预售回款', 'MXN', 1350000.00, 0.4080, '已结汇', '2025-11-23', 0.4010, '2025-11-23', '比索继续走弱扩大汇损'),
    ('AR-19', '2025-11', '2025-11-21', 'Mercado Libre 墨西哥站', 'Buen Fin大促尾款待结算', 'MXN', 1800000.00, 0.4050, '未结汇', '-', None, '2025-12-12', 'T+21账期较长'),
    ('AR-20', '2025-11', '2025-11-29', 'Mercado Libre 墨西哥站', '黑五墨西哥站待回款应收', 'MXN', 1800000.00, 0.4020, '未结汇', '-', None, '2025-12-19', '本地仓T+21保留金'),

    # JPY (3笔: 1已结汇 + 2未结汇)
    ('AR-21', '2025-10', '2025-10-20', '日本乐天/测试站(Rakuten JP)', '10月测试站纸尿裤/湿巾回款', 'JPY', 9000000.00, 0.0472, '已结汇', '2025-11-05', 0.0478, '2025-11-05', '日元阶段升值贡献结汇正收益'),
    ('AR-22', '2025-11', '2025-11-20', '日本乐天/测试站(Rakuten JP)', '11月中旬乐天站待结算款', 'JPY', 8500000.00, 0.0474, '未结汇', '-', None, '2025-12-10', '日本平台月结批次'),
    ('AR-23', '2025-11', '2025-11-29', '日本乐天/测试站(Rakuten JP)', '11月底测试站促销待结回款', 'JPY', 6500000.00, 0.0476, '未结汇', '-', None, '2025-12-20', '待下月结算'),
]

# 12月黑五/圣诞预计新增应收 (5笔)
AR_DEC = [
    ('AR12-01', '2025-12', 'Amazon US / Shopify US / TTS US', '12月黑五尾款及圣诞大促预计回款', 'USD', 460000.00, '2025-12-15~12-31', '北美黑五尾款+圣诞备礼高峰'),
    ('AR12-02', '2025-12', 'Amazon DE/FR/IT & Shopify EU', '12月欧洲圣诞季预计新增回款', 'EUR', 280000.00, '2025-12-15~12-31', '欧洲站Q4旺季出货回款'),
    ('AR12-03', '2025-12', 'Amazon UK & TikTok Shop UK', '12月英国圣诞节前预计新增回款', 'GBP', 150000.00, '2025-12-15~12-31', '英国婴童家居及出行品爆单'),
    ('AR12-04', '2025-12', 'Mercado Libre 墨西哥站', '12月圣诞礼盒及耗材预计回款', 'MXN', 3000000.00, '2025-12-18~12-31', '墨西哥圣诞购物季回款周期较长'),
    ('AR12-05', '2025-12', '日本乐天/测试站(Rakuten JP)', '12月年终大促预计新增回款', 'JPY', 10000000.00, '2025-12-20~12-31', '乐天超级特卖回款'),
]

# ============================================================
# 2. 原始输入数据：Q4 (10-11月) 五币种外币应付支出明细 (16笔)
# 字段：id, month, book_date, category, desc, ccy, amt, book_fx,
#       status, pay_date, due_date, note
# ============================================================
AP_Q4 = [
    # USD (5笔: 3已原币直付 + 2期末未付)
    ('AP-01', '2025-10', '2025-10-15', '海外广告投放', 'Google Ads 北美10月投放账单', 'USD', 145000.00, 7.1150, '已原币直付', '2025-10-15', '2025-10-15', '由USD资金池原币卡直付核销'),
    ('AP-02', '2025-10', '2025-10-28', '海外广告投放', 'TikTok Ads US 达人投流账单', 'USD', 165000.00, 7.1250, '已原币直付', '2025-10-28', '2025-10-28', '由USD资金池原币直付核销'),
    ('AP-03', '2025-11', '2025-11-12', '海运头程物流', '美西FBA整柜FCL头程运费(10月船期)', 'USD', 120000.00, 7.1300, '已原币直付', '2025-11-12', '2025-11-12', '货代美元账期到期原币直付'),
    ('AP-04', '2025-11', '2025-11-22', '海运头程物流', '美西黑五补货FCL/LCL头程应付', 'USD', 185000.00, 7.1040, '期末未付', '-', '2025-12-12', 'T+20美元账期，可与USD应收自然对冲'),
    ('AP-05', '2025-11', '2025-11-28', '海外广告投放', 'Google/TikTok黑五冲刺广告尾款', 'USD', 155000.00, 7.0960, '期末未付', '-', '2025-12-08', '12月上旬到期美元直付'),

    # EUR (4笔: 2已原币直付 + 2期末未付)
    ('AP-06', '2025-10', '2025-10-25', '欧洲仓履约费', '德国海外仓10月入库分拣与尾程费', 'EUR', 42000.00, 7.8100, '已原币直付', '2025-10-25', '2025-10-25', '由EUR收款户原币直付'),
    ('AP-07', '2025-11', '2025-11-14', '站内推广费', 'Amazon EU 11月上旬站内PPC推广', 'EUR', 38000.00, 7.7850, '已原币直付', '2025-11-14', '2025-11-14', '原币池直扣核销'),
    ('AP-08', '2025-11', '2025-11-24', '欧洲仓履约费', '德/法/意海外仓11月履约及仓储费', 'EUR', 35000.00, 7.7620, '期末未付', '-', '2025-12-10', '月结欧元应付'),
    ('AP-09', '2025-11', '2025-11-29', 'VAT税务备用金', '欧洲站Q4 VAT季度申报预留备用金', 'EUR', 40000.00, 7.7470, '期末未付', '-', '2025-12-20', '欧元区VAT缴税备用金自然对冲'),

    # GBP (3笔: 1已原币直付 + 2期末未付)
    ('AP-10', '2025-10', '2025-10-26', '英国仓履约费', '英国海外仓10月履约分拣操作费', 'GBP', 25000.00, 9.0950, '已原币直付', '2025-10-26', '2025-10-26', '由GBP账户原币直付'),
    ('AP-11', '2025-11', '2025-11-25', '英国仓履约费', '英国仓11月旺季履约及尾程派送费', 'GBP', 20000.00, 9.0770, '期末未付', '-', '2025-12-10', '月结英镑应付'),
    ('AP-12', '2025-11', '2025-11-29', 'VAT税务备用金', '英国站Q4 VAT备付金', 'GBP', 20000.00, 9.0550, '期末未付', '-', '2025-12-22', '英国VAT专户预留'),

    # MXN (2笔: 1已原币直付 + 1期末未付)
    ('AP-13', '2025-10', '2025-10-30', '本地尾程派送', '墨西哥Envíos Full及本地派送10月费用', 'MXN', 520000.00, 0.4090, '已原币直付', '2025-10-30', '2025-10-30', '比索收款户原币直扣'),
    ('AP-14', '2025-11', '2025-11-27', '本地尾程派送', '墨西哥11月本地派送及退件处理费', 'MXN', 600000.00, 0.4030, '期末未付', '-', '2025-12-12', '比索本地应付，对冲比例偏低'),

    # JPY (2笔: 1已原币直付 + 1期末未付)
    ('AP-15', '2025-10', '2025-10-29', '日本仓仓储费', '日本乐天/测试站10月仓储贴标费', 'JPY', 4200000.00, 0.0473, '已原币直付', '2025-10-29', '2025-10-29', '日元账户原币直付'),
    ('AP-16', '2025-11', '2025-11-28', '日本仓仓储费', '日本乐天/测试站11月仓储及本地派送费', 'JPY', 5000000.00, 0.0475, '期末未付', '-', '2025-12-15', '日元自然对冲应付'),
]

# 12月预计新增外币应付 (5笔)
AP_DEC = [
    ('AP12-01', '2025-12', '海运头程+北美广告', '12月圣诞补货海运尾款及Google/TikTok广告预算', 'USD', 380000.00, '2025-12-05~12-30', '高自然对冲率延续'),
    ('AP12-02', '2025-12', '欧洲仓履约+站内推广', '12月欧洲圣诞仓配操作与站内广告预算', 'EUR', 90000.00, '2025-12-10~12-30', '含节日附加履约费'),
    ('AP12-03', '2025-12', '英国仓履约+站内推广', '12月英国仓旺季履约及推广支出', 'GBP', 40000.00, '2025-12-10~12-30', '常规月度支出'),
    ('AP12-04', '2025-12', '墨西哥本地派送+客服', '12月墨西哥本地派送与退货整备费', 'MXN', 500000.00, '2025-12-12~12-30', '本地化支出占比仍低'),
    ('AP12-05', '2025-12', '日本仓配及测试站运维', '12月日本站仓配及年末测试运营费用', 'JPY', 3500000.00, '2025-12-15~12-30', '测试站常规运维'),
]

# ============================================================
# 3. 汇率与情景参数 (附件03)
# ============================================================
SPOT_INFO = {
    'USD': dict(oct_avg=7.1000, spot_1130=7.0500, unit='1 USD = CNY', ref100='705.00 CNY / 100 USD', src='CFETS月末即期收盘价'),
    'EUR': dict(oct_avg=7.8000, spot_1130=7.7000, unit='1 EUR = CNY', ref100='770.00 CNY / 100 EUR', src='CFETS月末即期收盘价'),
    'GBP': dict(oct_avg=9.1000, spot_1130=9.0000, unit='1 GBP = CNY', ref100='900.00 CNY / 100 GBP', src='CFETS月末即期收盘价'),
    'MXN': dict(oct_avg=0.4100, spot_1130=0.4000, unit='1 MXN = CNY', ref100='40.00 CNY / 100 MXN', src='CFETS/商业银行参考即期价'),
    'JPY': dict(oct_avg=0.0472, spot_1130=0.0480, unit='1 JPY = CNY', ref100='4.8000 CNY / 100 JPY', src='CFETS月末即期收盘价(折算1 JPY)'),
}

SCENARIO_DEFS = [
    ('S1', '温和波动', '常规双向温和波动：美元/欧/英/墨微跌，日元小幅避险回升；用于检验高贴水币种反噬边界',
     {'USD': -0.005, 'EUR': -0.008, 'GBP': -0.008, 'MXN': -0.005, 'JPY': 0.003}),
    ('S2', '外币普贬', '主要外币普遍贬值(-3%~-5%，MXN -6%)：美联储鹰派预期下非美与拉美货币走弱',
     {'USD': -0.030, 'EUR': -0.050, 'GBP': -0.040, 'MXN': -0.060, 'JPY': -0.030}),
    ('S3', '极端压力', '黑天鹅尾部冲击(USD-4%/EUR-5%/GBP-5%/MXN-10%/JPY-6%)：人民币强势升值叠加大促回款风险',
     {'USD': -0.040, 'EUR': -0.050, 'GBP': -0.050, 'MXN': -0.100, 'JPY': -0.060}),
]

# ============================================================
# 4. 银行远期锁汇报价与掉期成本 (附件04)
# ============================================================
FWD_QUOTES = {
    'USD': dict(bank='中国银行杭州分行', tenor_days=30, ann_disc=0.0240, note='中美利差倒挂使1M美元远期呈贴水，年化成本2.40%'),
    'EUR': dict(bank='中国银行杭州分行', tenor_days=30, ann_disc=0.0120, note='欧中利差相对温和，1M欧元远期贴水仅1.20%/年，锁汇性价比高'),
    'GBP': dict(bank='招商银行杭州分行', tenor_days=30, ann_disc=0.0240, note='英镑基准利率偏高，1M远期贴水2.40%/年'),
    'MXN': dict(bank='汇丰银行/招行跨境', tenor_days=30, ann_disc=0.0900, note='墨西哥高基准利率导致掉期贴水极高(9.00%/年)，常规波动下易反噬'),
    'JPY': dict(bank='中国银行杭州分行', tenor_days=30, ann_disc=0.0060, note='银行间日元掉期近零点差，含企业执行点差后综合成本仅0.60%/年'),
}

# 方案定义
HIGH_CARRY_THRESHOLD = 0.0600  # 年化贴水 > 6.00% 触发高贴水控制上限
MID_CARRY_THRESHOLD = 0.0300   # 年化贴水 <= 3.00% 按80%锁汇；(3%,6%] 按50%锁汇


def scheme_c_ratio(ann_disc):
    if ann_disc <= MID_CARRY_THRESHOLD:
        return 0.80, '低贴水核心敞口(≤3.00%)→80%锁汇'
    elif ann_disc <= HIGH_CARRY_THRESHOLD:
        return 0.50, '中贴水敞口(3.00%~6.00%]→50%锁汇'
    else:
        return 0.20, '高贴水警示(>6.00%)→限缩至20%底仓+加速回款替代'


SCHEMES = [
    ('方案A', '0%裸奔（不锁汇）', {c: 0.0 for c in CURRENCIES}),
    ('方案B', '50%统一远期锁汇', {c: 0.50 for c in CURRENCIES}),
    ('方案C', '差异化80%锁汇+自然对冲(MXN限额20%)', {c: scheme_c_ratio(FWD_QUOTES[c]['ann_disc'])[0] for c in CURRENCIES}),
]


# ============================================================
# 5. 核心计算引擎（全部由上述原始输入逐条推导）
# ============================================================
def compute_all():
    # 5.1 分币种 Q4 应收/应付/自然对冲/已实现/未实现重估
    q4_summary = {}
    realized_rows = []
    for c in CURRENCIES:
        ar_c = [r for r in AR_Q4 if r[5] == c]
        ap_c = [p for p in AP_Q4 if p[5] == c]
        ar12_c = [r for r in AR_DEC if r[4] == c]
        ap12_c = [p for p in AP_DEC if p[4] == c]

        ar_tot = sum(r[6] for r in ar_c)
        ar_settled = sum(r[6] for r in ar_c if r[8] == '已结汇')
        ar_open = sum(r[6] for r in ar_c if r[8] == '未结汇')
        ar_open_cny = sum(r[6] * r[7] for r in ar_c if r[8] == '未结汇')

        ap_tot = sum(p[6] for p in ap_c)
        ap_paid = sum(p[6] for p in ap_c if p[8] == '已原币直付')
        ap_open = sum(p[6] for p in ap_c if p[8] == '期末未付')
        ap_open_cny = sum(p[6] * p[7] for p in ap_c if p[8] == '期末未付')

        nat_net = ar_tot - ap_tot
        nat_ratio = min(ar_tot, ap_tot) / ar_tot * 100.0

        # 已实现损益逐笔
        realized_cny = 0.0
        realized_pos = 0.0
        realized_neg = 0.0
        for r in ar_c:
            if r[8] == '已结汇':
                pnl = round((r[10] - r[7]) * r[6], 2)
                realized_cny = round(realized_cny + pnl, 2)
                if pnl >= 0:
                    realized_pos = round(realized_pos + pnl, 2)
                else:
                    realized_neg = round(realized_neg + pnl, 2)
                realized_rows.append(dict(
                    id=r[0], month=r[1], book_date=r[2], channel=r[3], desc=r[4],
                    ccy=c, amt=r[6], book_fx=r[7], book_cny=round(r[6] * r[7], 2),
                    settle_date=r[9], settle_fx=r[10], settle_cny=round(r[6] * r[10], 2),
                    pnl=pnl
                ))

        # 期末未结净敞口与未实现重估
        open_net = ar_open - ap_open
        open_net_book_cny = round(ar_open_cny - ap_open_cny, 2)
        w_book_fx = open_net_book_cny / open_net
        spot_1130 = SPOT_INFO[c]['spot_1130']
        unrealized_cny = round((spot_1130 - w_book_fx) * open_net, 2)
        # 交叉校验：应收重估 - 应付重估
        ar_reval = round(ar_open * spot_1130 - ar_open_cny, 2)
        ap_reval = round(ap_open * spot_1130 - ap_open_cny, 2)
        assert abs((ar_reval - ap_reval) - unrealized_cny) < 0.02, f'{c} reval check failed'

        q4_total_fx = round(realized_cny + unrealized_cny, 2)

        # 12月新增与待对冲总净敞口
        dec_ar = sum(r[5] for r in ar12_c)
        dec_ap = sum(p[5] for p in ap12_c)
        dec_net_add = dec_ar - dec_ap
        dec_nat_ratio = min(dec_ar, dec_ap) / dec_ar * 100.0
        dec_hedge_pool = open_net + dec_net_add
        dec_base_cny = round(dec_hedge_pool * spot_1130, 2)

        # 远期报价
        ann_disc = FWD_QUOTES[c]['ann_disc']
        period_disc = ann_disc * LOCK_DAYS / YEAR_DAYS
        fwd_rate = round(spot_1130 * (1.0 - period_disc), 6)
        breakeven_drop_pct = round(period_disc * 100.0, 4)

        q4_summary[c] = dict(
            ccy=c,
            ar_tot=ar_tot, ar_settled=ar_settled, ar_open=ar_open, ar_open_cny=round(ar_open_cny, 2),
            ap_tot=ap_tot, ap_paid=ap_paid, ap_open=ap_open, ap_open_cny=round(ap_open_cny, 2),
            nat_net=nat_net, nat_ratio=round(nat_ratio, 2),
            realized_cny=realized_cny, realized_pos=realized_pos, realized_neg=realized_neg,
            open_net=open_net, open_net_book_cny=open_net_book_cny,
            w_book_fx=round(w_book_fx, 6), spot_1130=spot_1130,
            ar_reval=ar_reval, ap_reval=ap_reval, unrealized_cny=unrealized_cny,
            q4_total_fx=q4_total_fx,
            dec_ar=dec_ar, dec_ap=dec_ap, dec_net_add=dec_net_add,
            dec_nat_ratio=round(dec_nat_ratio, 2),
            dec_hedge_pool=dec_hedge_pool, dec_base_cny=dec_base_cny,
            ann_disc=ann_disc, period_disc=period_disc,
            fwd_rate=fwd_rate, breakeven_drop_pct=breakeven_drop_pct,
        )

    # 5.2 三方案 × 三情景 × 五币种压力测试
    stress_results = {}
    for sid, sname, sdesc, shocks in SCENARIO_DEFS:
        scen_block = dict(id=sid, name=sname, desc=sdesc, shocks=shocks, schemes={})
        # 先算方案A裸奔基准
        bare_by_ccy = {c: round(q4_summary[c]['dec_base_cny'] * shocks[c], 2) for c in CURRENCIES}
        bare_total = round(sum(bare_by_ccy.values()), 2)

        for pname, pdesc, ratios in SCHEMES:
            by_ccy = {}
            tot_base = 0.0
            tot_hedged_base = 0.0
            tot_unhedged_pnl = 0.0
            tot_hedge_cost = 0.0
            tot_net_pnl = 0.0
            for c in CURRENCIES:
                q = q4_summary[c]
                h = ratios[c]
                base = q['dec_base_cny']
                hedged_amt = round(q['dec_hedge_pool'] * h, 2)
                hedged_cny = round(base * h, 2)
                unhedged_pnl = round((1.0 - h) * base * shocks[c], 2)
                hedge_cost = round(hedged_cny * q['period_disc'], 2)
                net_pnl = round(unhedged_pnl - hedge_cost, 2)
                bare_c = bare_by_ccy[c]
                diff_vs_bare = round(net_pnl - bare_c, 2)
                prot_c = round(diff_vs_bare / abs(bare_c) * 100.0, 2) if bare_c < 0 else 0.0
                by_ccy[c] = dict(
                    ccy=c, ratio=h, shock=shocks[c], base_cny=base,
                    hedged_amt=hedged_amt, hedged_cny=hedged_cny,
                    unhedged_pnl=unhedged_pnl, hedge_cost=hedge_cost,
                    net_pnl=net_pnl, bare_pnl=bare_c,
                    diff_vs_bare=diff_vs_bare, prot_pct=prot_c,
                )
                tot_base = round(tot_base + base, 2)
                tot_hedged_base = round(tot_hedged_base + hedged_cny, 2)
                tot_unhedged_pnl = round(tot_unhedged_pnl + unhedged_pnl, 2)
                tot_hedge_cost = round(tot_hedge_cost + hedge_cost, 2)
                tot_net_pnl = round(tot_net_pnl + net_pnl, 2)

            diff_tot = round(tot_net_pnl - bare_total, 2)
            prot_tot = round(diff_tot / abs(bare_total) * 100.0, 2) if bare_total < 0 else 0.0
            scen_block['schemes'][pname] = dict(
                name=pname, desc=pdesc, by_ccy=by_ccy,
                tot_base=tot_base, tot_hedged_cny=tot_hedged_base,
                portfolio_hedge_pct=round(tot_hedged_base / tot_base * 100.0, 2),
                tot_unhedged_pnl=tot_unhedged_pnl, tot_hedge_cost=tot_hedge_cost,
                tot_net_pnl=tot_net_pnl, bare_total=bare_total,
                diff_vs_bare=diff_tot, prot_pct=prot_tot,
            )
        stress_results[sname] = scen_block

    # 5.3 MXN 反噬边界判例灵敏度表 (0% / 20% / 50% / 80% 在三情景下表现)
    mxn_sensitivity = []
    mq = q4_summary['MXN']
    for h_mxn in [0.0, 0.20, 0.50, 0.80]:
        row = dict(ratio=h_mxn, hedged_mxn=round(mq['dec_hedge_pool'] * h_mxn, 2),
                   hedge_cost=round(mq['dec_base_cny'] * h_mxn * mq['period_disc'], 2),
                   scenarios={})
        bare_s1 = round(mq['dec_base_cny'] * (-0.005), 2)
        for sid, sname, _, shocks in SCENARIO_DEFS:
            sh = shocks['MXN']
            bare = round(mq['dec_base_cny'] * sh, 2)
            unh = round((1.0 - h_mxn) * mq['dec_base_cny'] * sh, 2)
            cost = row['hedge_cost']
            net = round(unh - cost, 2)
            diff = round(net - bare, 2)
            prot = round(diff / abs(bare) * 100.0, 2)
            row['scenarios'][sname] = dict(
                bare=bare, unhedged_pnl=unh, hedge_cost=cost,
                net_pnl=net, diff_vs_bare=diff, prot_pct=prot,
                backfire=(diff < 0),
            )
        mxn_sensitivity.append(row)

    # 5.4 12月分币种执行清单（方案C）
    exec_plan = []
    for c in CURRENCIES:
        q = q4_summary[c]
        h, rule_txt = scheme_c_ratio(q['ann_disc'])
        hedged_fc = round(q['dec_hedge_pool'] * h, 2)
        unhedged_fc = round(q['dec_hedge_pool'] - hedged_fc, 2)
        hedged_cny = round(q['dec_base_cny'] * h, 2)
        cost_cny = round(hedged_cny * q['period_disc'], 2)
        # FX-08 审批分级：敞口折合CNY > 200万 或 高贴水>6%例外 -> 财务法务总监；否则司库主管
        if q['dec_base_cny'] > 2000000.0 or q['ann_disc'] > HIGH_CARRY_THRESHOLD:
            approver = '财务法务总监审批'
        else:
            approver = '司库主管复核'
        action = {
            'USD': f"仅对自然对冲后净敞口锁汇80%({q['dec_hedge_pool']*0.8:,.0f} USD)，严禁按应收总额锁汇导致超额对冲；其余20%留作海运/广告灵活付汇缓冲。",
            'EUR': f"掉期成本较低核心币种({q['ann_disc']*100:.2f}%/年)，执行80%远期锁汇({q['dec_hedge_pool']*0.8:,.0f} EUR)，剩余20%留存作为VAT与欧洲仓备用金。",
            'GBP': f"自然对冲率偏低({q['nat_ratio']:.2f}%)且敞口超200万CNY，执行80%远期锁汇({q['dec_hedge_pool']*0.8:,.0f} GBP)，并优先以英镑原币支付英国仓及VAT。",
            'MXN': f"年化贴水{q['ann_disc']*100:.2f}%>6.00%阈值，触发高贴水反噬风控：远期锁汇限额20%({q['dec_hedge_pool']*0.2:,.0f} MXN)仅防尾部风险，其余80%加快T+7/周结归集并扩大本地派送原币结算。",
            'JPY': f"掉期成本极低({q['ann_disc']*100:.2f}%/年)，执行80%远期锁汇({q['dec_hedge_pool']*0.8:,.0f} JPY)锁定年末大促回款汇兑安全垫。",
        }[c]
        exec_plan.append(dict(
            ccy=c, dec_pool=q['dec_hedge_pool'], base_cny=q['dec_base_cny'],
            ann_disc_pct=round(q['ann_disc'] * 100, 2),
            period_disc_pct=round(q['period_disc'] * 100, 2),
            ratio=h, rule_txt=rule_txt,
            hedged_fc=hedged_fc, unhedged_fc=unhedged_fc,
            hedged_cny=hedged_cny, fwd_rate=q['fwd_rate'],
            cost_cny=cost_cny, approver=approver, action=action,
        ))

    return dict(
        q4_summary=q4_summary,
        realized_rows=realized_rows,
        stress_results=stress_results,
        mxn_sensitivity=mxn_sensitivity,
        exec_plan=exec_plan,
    )


CALC = compute_all()


# ============================================================
# 6. Excel 写入辅助
# ============================================================
def write_table(wb, sheet_name, title, headers, rows, widths):
    ws = wb.create_sheet(sheet_name)
    write_title(ws, title, len(headers))
    ws.append(headers)
    style_header(ws, 2, len(headers))
    for row in rows:
        ws.append(row)
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'
    return ws


# ============================================================
# 7. 生成 5 份输入附件
# ============================================================
def generate_attachments():
    # ---------- 附件01：Q4五币种外币应收回款台账 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ar_rows = []
    for r in AR_Q4:
        book_cny = round(r[6] * r[7], 2)
        settle_cny = round(r[6] * r[10], 2) if r[10] is not None else '-'
        sfx_str = f"{r[10]:.4f}" if r[10] is not None else '-'
        ar_rows.append([r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7], book_cny,
                        r[8], r[9], sfx_str, settle_cny, r[11], r[12]])
    write_table(wb, 'Q4外币应收明细', f'棉朵BloomBaby · Q4(10-11月)五币种外币应收回款台账（截至{CLOSE_DATE}，共{len(AR_Q4)}笔）',
                ['应收批次号', '业务月份', '入账日期', '渠道站点', '业务摘要', '币种',
                 '外币应收金额', '入账记账汇率', '入账本位币CNY', '结汇状态', '结汇日期',
                 '实际结汇汇率', '实际结汇CNY', '预计回款日', '备注'],
                ar_rows, [12, 10, 12, 22, 24, 8, 16, 14, 16, 10, 12, 14, 16, 12, 28])

    ar12_rows = [[r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7]] for r in AR_DEC]
    write_table(wb, '12月黑五圣诞预计新增应收', '2025年12月黑五尾款及圣诞大促预计新增外币应收（按币种）',
                ['预测批次号', '预测月份', '渠道站点群', '预测事项说明', '币种', '预计新增外币应收', '预计回款窗口', '备注'],
                ar12_rows, [12, 10, 26, 28, 8, 18, 18, 28])

    sum_rows = []
    for c in CURRENCIES:
        q = CALC['q4_summary'][c]
        sum_rows.append([c, q['ar_tot'], q['ar_settled'], q['ar_open'], q['ar_open_cny'],
                         q['dec_ar'], q['ar_open'] + q['dec_ar']])
    write_table(wb, '分币种应收汇总', 'Q4外币应收汇总与12月预计新增应收对账表',
                ['币种', 'Q4应收总额(原币)', 'Q4已结汇金额(原币)', '11-30期末未结汇(原币)',
                 '11-30未结汇入账CNY', '12月预计新增应收(原币)', '12月待结算应收池(原币)'],
                sum_rows, [8, 18, 18, 20, 20, 20, 20])

    write_table(wb, '口径说明', '外币应收台账数据口径说明',
                ['项目', '口径定义'], [
                    ['台账时间窗口', 'Q4实绩明细为2025-10-01至2025-11-30入账应收批次（共23笔）；结账重估基准日为2025-11-30'],
                    ['结汇状态', '「已结汇」为10-11月已完成结汇转入人民币账户的批次（11笔）；「未结汇」为11-30期末仍挂账的在途/账期批次（12笔）'],
                    ['入账汇率口径', '全部汇率采用「1单位外币折合CNY」直接标价（JPY按1 JPY=x CNY列示）'],
                    ['12月预计新增应收', '基于11-28黑五已成单待入账订单与12月圣诞季排期预测，用于与11-30未结存量合并测算12月待对冲敞口'],
                ], [22, 92])
    wb.save(os.path.join(ATT, '附件01_Q4五币种外币应收回款台账.xlsx'))

    # ---------- 附件02：Q4五币种外币应付支出与自然对冲明细 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ap_rows = []
    for p in AP_Q4:
        book_cny = round(p[6] * p[7], 2)
        ap_rows.append([p[0], p[1], p[2], p[3], p[4], p[5], p[6], p[7], book_cny,
                        p[8], p[9], p[10], p[11]])
    write_table(wb, 'Q4外币应付明细', f'棉朵BloomBaby · Q4(10-11月)五币种外币应付支出明细（截至{CLOSE_DATE}，共{len(AP_Q4)}笔）',
                ['应付批次号', '业务月份', '入账日期', '支出类别', '供应商/项目摘要', '币种',
                 '外币应付金额', '入账记账汇率', '入账本位币CNY', '付款状态', '付款核销日', '预计付款日', '自然对冲属性说明'],
                ap_rows, [12, 10, 12, 16, 28, 8, 16, 14, 16, 12, 12, 12, 30])

    ap12_rows = [[p[0], p[1], p[2], p[3], p[4], p[5], p[6], p[7]] for p in AP_DEC]
    write_table(wb, '12月预计新增外币应付', '2025年12月预计新增外币应付支出（用于12月自然对冲净敞口测算）',
                ['预测应付号', '预测月份', '支出类别', '项目说明', '币种', '预计新增外币应付', '预计支付窗口', '备注'],
                ap12_rows, [12, 10, 22, 32, 8, 18, 18, 24])

    nh_rows = []
    for c in CURRENCIES:
        q = CALC['q4_summary'][c]
        nh_rows.append([c, q['ap_tot'], q['ap_paid'], q['ap_open'], q['ap_open_cny'],
                        q['dec_ap'], f"{q['nat_ratio']:.2f}%"])
    write_table(wb, '分币种应付汇总', 'Q4外币应付汇总与自然对冲结构',
                ['币种', 'Q4应付总额(原币)', 'Q4已原币直付(原币)', '11-30期末未付(原币)',
                 '11-30未付入账CNY', '12月预计新增应付(原币)', 'Q4自然对冲率'],
                nh_rows, [8, 18, 18, 18, 18, 20, 14])

    write_table(wb, '口径说明', '外币应付与自然对冲口径说明',
                ['项目', '口径定义'], [
                    ['已原币直付核销', 'Q4「已原币直付」批次均从同币种收款池原币直接支付，入账与付款核销同日/同率平价对冲，不产生额外购汇已实现损益'],
                    ['期末未付应付', '截至2025-11-30尚未支付的应付外币，需与11-30期末未结汇应收抵减后形成期末未结净敞口参与重估'],
                    ['自然对冲率公式', '自然对冲率 = min(外币应收总额, 外币应付总额) ÷ 外币应收总额 × 100%'],
                    ['禁止超额对冲', '远期锁汇仅能针对自然对冲后的「净多头敞口」操作，严禁按外币应收总额全额锁汇导致超额对冲'],
                ], [22, 92])
    wb.save(os.path.join(ATT, '附件02_Q4五币种外币应付支出与自然对冲明细.xlsx'))

    # ---------- 附件03：记账结汇期末汇率及三情景参数表 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    sp_rows = []
    for c in CURRENCIES:
        s = SPOT_INFO[c]
        sp_rows.append([c, s['unit'], f"{s['oct_avg']:.4f}", f"{s['spot_1130']:.4f}", s['ref100'], CLOSE_DATE, s['src']])
    write_table(wb, '期末即期汇率', f'五币种基准参考汇率与{CLOSE_DATE}期末重估即期汇率',
                ['币种', '标价单位', '2025-10参考均价', '2025-11-30期末即期汇率S0', '每100外币折CNY参考', '基准日', '汇率来源'],
                sp_rows, [8, 16, 18, 24, 24, 12, 26])

    sc_rows = []
    for sid, sname, sdesc, shocks in SCENARIO_DEFS:
        for c in CURRENCIES:
            s0 = SPOT_INFO[c]['spot_1130']
            sh = shocks[c]
            s1 = round(s0 * (1.0 + sh), 6)
            sc_rows.append([sid, sname, c, f"{s0:.4f}", f"{sh*100:+.2f}%", f"{s1:.6f}", sdesc])
    write_table(wb, '三情景汇率冲击参数', '2025年12月汇率波动三情景冲击参数表（相对11-30基准S0）',
                ['情景编号', '情景名称', '币种', '基准即期S0', '情景变动幅度Δ%', '情景期末汇率S1', '情景经济含义'],
                sc_rows, [10, 14, 8, 14, 16, 18, 56])

    write_table(wb, '口径说明', '汇率与情景参数口径说明',
                ['项目', '口径定义'], [
                    ['标价规则', '全部汇率均以「1单位外币 = x CNY」直接标价（JPY即期0.0480表示1 JPY=0.0480 CNY，等价于100 JPY=4.8000 CNY）'],
                    ['变动幅度方向', '负值（如-5.00%）代表外币相对人民币贬值5%，外币多头净敞口产生汇兑损失；正值（如+0.30%）代表外币升值'],
                    ['重估适用范围', '2025-11-30期末即期汇率S0同时作为Q4未实现重估基准与12月对冲情景测算期初零点汇率'],
                ], [22, 92])
    wb.save(os.path.join(ATT, '附件03_记账结汇期末汇率及三情景参数表.xlsx'))

    # ---------- 附件04：银行远期锁汇报价与掉期成本表 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    fq_rows = []
    for c in CURRENCIES:
        q = CALC['q4_summary'][c]
        f = FWD_QUOTES[c]
        pts = round(q['fwd_rate'] - q['spot_1130'], 6)
        fq_rows.append([c, f['bank'], f"{q['spot_1130']:.4f}", f['tenor_days'],
                        f"{f['ann_disc']*100:.2f}%", f"{q['period_disc']*100:.4f}%",
                        f"{q['fwd_rate']:.6f}", f"{pts:+.6f}", f['note']])
    write_table(wb, '银行远期锁汇报价', f'2025-12-01 合作银行1个月期({LOCK_DAYS}天)远期结汇报价与掉期贴水成本表',
                ['币种', '报价银行', '基准即期S0', '锁汇天数', '年化掉期贴水率',
                 '30天期间贴水率', '1M远期锁汇价F', '掉期点数(F-S0)', '报价说明'],
                fq_rows, [8, 18, 12, 10, 16, 16, 16, 16, 46])

    st_rows = []
    for pname, pdesc, ratios in SCHEMES:
        for c in CURRENCIES:
            q = CALC['q4_summary'][c]
            h = ratios[c]
            st_rows.append([pname, pdesc, c, f"{h*100:.0f}%",
                            scheme_c_ratio(q['ann_disc'])[1] if pname == '方案C' else '全币种统一比例'])
    write_table(wb, '对冲方案参数对照', '三套对冲方案分币种锁汇比例对照',
                ['方案编号', '方案名称', '币种', '远期锁汇比例', '决策规则依据'],
                st_rows, [12, 34, 8, 14, 44])

    write_table(wb, '口径说明', '远期锁汇报价与掉期成本口径说明',
                ['项目', '口径定义'], [
                    ['计息折算规则', '统一按30/360惯例：30天期间贴水率 = 年化掉期贴水率 × (30 ÷ 360)'],
                    ['远期锁汇价公式', 'F = S0 × (1 - 30天期间贴水率)；因卖方锁定远期结汇价格低于即期S0，(S0-F)×锁汇金额即锁汇贴水成本'],
                    ['高贴水成因说明', '墨西哥比索(MXN)政策利率显著高于人民币，导致MXN/CNY远期掉期贴水高达9.00%/年(0.75%/30天)，在温和波动下极易反噬收益'],
                ], [22, 92])
    wb.save(os.path.join(ATT, '附件04_银行远期锁汇报价与掉期成本表.xlsx'))

    # ---------- 附件05：资金池汇兑损益与对冲决策口径 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['FX-01', '资金池核算范围与标价口径', '核算主体为棉朵BloomBaby集团USD/EUR/GBP/MXN/JPY五币种资金池；Q4实绩窗口2025-10-01~11-30（基准日11-30），对冲窗口2025-12（30天期）。全部汇率统一以「1单位外币=x CNY」直接标价。', '集团司库口径，不涉及单SKU调价'],
        ['FX-02', '自然对冲净敞口与对冲率', '自然对冲净敞口=外币应收总额-外币应付总额；自然对冲率=min(外币应收,外币应付)÷外币应收×100%。已原币直付应付平价核销无结汇损益；严禁按应收总额超额锁汇。', '先自然对冲、后远期锁汇'],
        ['FX-03', '已实现vs未实现重估口径', '已实现损益=Σ(实际结汇汇率-入账记账汇率)×已结汇应收外币；期末未实现重估=(期末即期S0-净敞口加权入账汇率)×(期末未结应收-期末未付应付)，其中加权入账汇率=(未结应收入账CNY-未付应付入账CNY)÷未结净敞口。', '已实现与未实现严格分账'],
        ['FX-04', '12月待对冲敞口与锁汇成本', '12月待对冲预计净敞口=11-30期末未结净敞口+(12月预计新增应收-12月预计新增应付)；基准CNY价值=待对冲净敞口×S0。锁汇贴水成本(CNY)=锁汇比例×基准CNY×(年化贴水率×30÷360)。', '30/360计息基准'],
        ['FX-05', '情景损益与回撤保护率', '情景综合净损益=(1-h)×基准CNY×Δ% - 锁汇成本；回撤保护率=(方案综合净损益-方案A裸奔损益)÷|方案A裸奔损益|×100%。若方案净损益低于方案A（回撤保护率<0%），判定为「锁汇成本反噬」。', '含成本净收益口径'],
        ['FX-06', '方案C差异化锁汇阈值', '按年化掉期贴水率分三档：≤3.00%锁汇80%（USD/EUR/GBP/JPY）；(3.00%,6.00%]锁汇50%；>6.00%高贴水警示（MXN 9.00%）限制锁汇上限20%底仓，其余80%改以加速T+7归集及本土原币支出替代。', '兼顾防尾部与控反噬'],
        ['FX-07', '锁汇反噬盈亏平衡临界点', '单币种远期锁汇盈亏平衡月跌幅等于30天期间贴水率（MXN=0.75%、GBP=0.20%、USD=0.20%、EUR=0.10%、JPY=0.05%）。实际贬值幅度小于期间贴水率时，锁汇必定产生净成本拖累。', '用于判例边界校验'],
        ['FX-08', '锁汇审批与可审计留痕', '12月待对冲敞口基准CNY>200万或触发高贴水例外(>6.00%)的币种须报财务法务总监审批（EUR/GBP/MXN）；≤200万且属低贴水常规档（USD/JPY）由司库主管复核。交付台账须包含7个完整工作表。', '内控审批与留痕闭环'],
    ]
    write_table(wb, '规则总表(FX-01~FX-08)', '棉朵BloomBaby 资金池汇兑损益与对冲决策规则全集（FX-01~FX-08）',
                ['规则编号', '规则名称', '规则公式与执行口径', '管理说明'], rules, [12, 24, 96, 26])

    th_rows = [
        ['低贴水核心档', '年化掉期贴水率 ≤ 3.00%', '80%', 'USD(2.40%)/EUR(1.20%)/GBP(2.40%)/JPY(0.60%)', '常规锁定汇率风险，剩余20%留作运营周转弹性'],
        ['中贴水平衡档', '3.00% < 年化掉期贴水率 ≤ 6.00%', '50%', '本批无命中币种', '对冲收益与贴水成本平衡'],
        ['高贴水警示档', '年化掉期贴水率 > 6.00%', '上限 20%', 'MXN(9.00%，30天成本0.75%)', '触发反噬风控：禁止高比例锁汇，改用缩短回款周期与扩大本地原币支出'],
    ]
    write_table(wb, '差异化锁汇阈值矩阵', '方案C 掉期贴水成本分级决策阈值（FX-06）',
                ['风险档位', '年化贴水率区间', '方案C目标锁汇比例', '本批命中币种', '配套资金池操作'],
                th_rows, [16, 28, 18, 34, 48])

    dict_rows = [
        ['自然对冲分析', '必填', '分币种应收/应付/自然对冲净敞口/自然对冲率%/12月新增与待对冲净敞口'],
        ['已实现汇兑损益', '必填', '11笔已结汇AR逐笔(结汇汇率-入账汇率)×外币金额及正负贡献汇总'],
        ['期末未实现重估', '必填', '11-30未结AR与未付AP净额、净敞口加权入账汇率、期末即期汇率、重估损益'],
        ['三情景三方案对比', '必填', '3方案×3情景的残余汇兑损益、锁汇贴水成本、综合净损益、回撤保护率%'],
        ['反噬判例与执行清单', '必填', 'MXN四档比例敏感性(0%/20%/50%/80%)、JPY波动机会成本、USD自然对冲、分币种审批清单'],
        ['业务边界声明', '必填', '明确本Task为集团司库资金池汇率风险与对冲测算，不含单SKU零售调价测算'],
    ]
    write_table(wb, '留痕字段与边界字典', '交付台账审计留痕要求与业务边界（FX-08）',
                ['审计要素', '是否必填', '核验内容'], dict_rows, [22, 12, 82])
    wb.save(os.path.join(ATT, '附件05_资金池汇兑损益与对冲决策口径.xlsx'))


# ============================================================
# 8. 生成可审计交付物（7 sheets）
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    qs = CALC['q4_summary']
    sr = CALC['stress_results']

    # Sheet 1: 执行摘要与总览
    tot_real = round(sum(qs[c]['realized_cny'] for c in CURRENCIES), 2)
    tot_unreal = round(sum(qs[c]['unrealized_cny'] for c in CURRENCIES), 2)
    tot_q4 = round(tot_real + tot_unreal, 2)
    tot_dec_base = round(sum(qs[c]['dec_base_cny'] for c in CURRENCIES), 2)

    ov1_rows = []
    for c in CURRENCIES:
        q = qs[c]
        ov1_rows.append([
            c, q['ar_tot'], q['ap_tot'], q['nat_net'], f"{q['nat_ratio']:.2f}%",
            q['realized_cny'], q['open_net'], f"{q['w_book_fx']:.5f}", f"{q['spot_1130']:.4f}",
            q['unrealized_cny'], q['q4_total_fx'], q['dec_hedge_pool'], q['dec_base_cny']
        ])
    ov1_rows.append([
        '集团合计(CNY口径)', '-', '-', '-', '-',
        tot_real, '-', '-', '-',
        tot_unreal, tot_q4, '-', tot_dec_base
    ])
    write_table(wb, '执行摘要与总览', f'棉朵BloomBaby 集团五币种资金池Q4汇兑损益与12月待对冲总览（{REPORT_DATE}）',
                ['币种', 'Q4应收总额', 'Q4应付总额', 'Q4自然对冲净敞口', 'Q4自然对冲率',
                 '已实现汇兑损益CNY', '11-30未结净敞口', '净敞口加权入账汇率', '11-30期末即期',
                 '未实现重估损益CNY', 'Q4合计汇兑损益CNY', '12月待对冲净敞口', '12月敞口基准CNY'],
                ov1_rows, [16, 14, 14, 16, 12, 16, 16, 18, 14, 16, 16, 16, 16])

    # 在总览下方追加三方案三情景对比摘要表
    ws_ov = wb['执行摘要与总览']
    ws_ov.append([])
    ws_ov.append([f'三套对冲方案 × 三情景压力测试汇总对比（12月待对冲基准敞口 = {tot_dec_base:,.2f} CNY）'])
    hdr2 = ['情景名称', '方案名称', '组合锁汇比例', '未锁汇残余损益CNY', '远期锁汇贴水成本CNY',
            '综合净汇兑损益CNY', '较裸奔减亏CNY', '回撤保护率', '核心评价']
    ws_ov.append(hdr2)
    r_hdr2 = ws_ov.max_row
    style_header(ws_ov, r_hdr2, len(hdr2))
    b_mxn_cost_share = sr['温和波动']['schemes']['方案B']['by_ccy']['MXN']['hedge_cost'] / sr['温和波动']['schemes']['方案B']['tot_hedge_cost'] * 100
    b_mxn_backfire = sr['温和波动']['schemes']['方案B']['by_ccy']['MXN']['diff_vs_bare']
    c_cost = sr['温和波动']['schemes']['方案C']['tot_hedge_cost']
    for sid, sname, _, _ in SCENARIO_DEFS:
        for pname, _, _ in SCHEMES:
            sc = sr[sname]['schemes'][pname]
            note = '无锁汇成本但尾部敞口完全暴露' if pname == '方案A' else (
                f'MXN高贴水吞噬{b_mxn_cost_share:.1f}%成本且温和情景下MXN反噬{b_mxn_backfire:+,.2f}元' if pname == '方案B' else
                f'低成本({c_cost:,.2f}元<方案B)实现三情景综合损益最优且大幅压降MXN反噬'
            )
            ws_ov.append([
                sname, pname, f"{sc['portfolio_hedge_pct']:.2f}%",
                sc['tot_unhedged_pnl'], -sc['tot_hedge_cost'] if sc['tot_hedge_cost'] > 0 else 0.0,
                sc['tot_net_pnl'], sc['diff_vs_bare'], f"{sc['prot_pct']:.2f}%", note
            ])
    wrap_all(ws_ov, min_row=2)

    # Sheet 2: 自然对冲净敞口分析
    nh_rows = []
    for c in CURRENCIES:
        q = qs[c]
        diag = {
            'USD': f"高自然对冲率({q['nat_ratio']:.2f}%)：海运头程+Google/TikTok广告外币支出大，大幅抵消应收波动",
            'EUR': f"中等偏低自然对冲({q['nat_ratio']:.2f}%)：欧洲仓与VAT备用金外币支出有限，形成较大净多头敞口",
            'GBP': f"低自然对冲({q['nat_ratio']:.2f}%)：{100-q['nat_ratio']:.2f}%英镑营收须暴露于汇率波动，须靠远期锁汇对冲",
            'MXN': f"极低自然对冲({q['nat_ratio']:.2f}%)：{100-q['nat_ratio']:.2f}%比索营收需换回人民币，是敞口集中且贴水最高的币种",
            'JPY': f"中高自然对冲({q['nat_ratio']:.2f}%)：测试站仓储运维消化{q['nat_ratio']:.2f}%收入，绝对敞口较小",
        }[c]
        nh_rows.append([
            c, q['ar_tot'], q['ap_tot'], q['nat_net'], f"{q['nat_ratio']:.2f}%",
            q['open_net'], q['dec_ar'], q['dec_ap'], q['dec_net_add'],
            f"{q['dec_nat_ratio']:.2f}%", q['dec_hedge_pool'], q['dec_base_cny'], diag
        ])
    write_table(wb, '自然对冲净敞口分析', '五币种Q4及12月自然对冲结构与待对冲净敞口测算',
                ['币种', 'Q4应收总额', 'Q4应付总额', 'Q4自然对冲净敞口', 'Q4自然对冲率',
                 '11-30未结净敞口', '12月新增应收', '12月新增应付', '12月新增净敞口',
                 '12月自然对冲率', '12月待对冲总净敞口', '12月基准价值CNY', '自然对冲结构特征诊断'],
                nh_rows, [8, 14, 14, 16, 12, 14, 14, 14, 14, 12, 16, 16, 44])

    # Sheet 3: 已实现汇兑损益明细
    rl_rows = []
    for x in CALC['realized_rows']:
        rl_rows.append([
            x['id'], x['month'], x['book_date'], x['channel'], x['desc'], x['ccy'],
            x['amt'], f"{x['book_fx']:.4f}", x['book_cny'],
            x['settle_date'], f"{x['settle_fx']:.4f}", x['settle_cny'],
            x['pnl'], '正贡献' if x['pnl'] > 0 else '负贡献'
        ])
    for c in CURRENCIES:
        q = qs[c]
        rl_rows.append([
            f'{c}-小计', '-', '-', '-', f'{c}已结汇批次合计', c,
            q['ar_settled'], '-', '-', '-', '-', '-', q['realized_cny'],
            f"正{q['realized_pos']:+.2f} / 负{q['realized_neg']:+.2f}"
        ])
    rl_rows.append([
        '集团总计', '-', '-', '-', 'Q4五币种已实现汇兑损益合计', 'CNY',
        '-', '-', '-', '-', '-', '-', tot_real, '11笔已结汇批次净汇兑损益'
    ])
    write_table(wb, '已实现汇兑损益明细', 'Q4(10-11月)已结汇批次已实现汇兑损益逐笔审计表',
                ['应收批次号', '月份', '入账日', '渠道站点', '摘要', '币种',
                 '已结汇外币', '入账汇率', '入账CNY', '结汇日', '结汇汇率', '结汇CNY',
                 '已实现损益CNY', '正负贡献拆分'],
                rl_rows, [12, 10, 12, 20, 22, 8, 14, 12, 14, 12, 12, 14, 14, 22])

    # Sheet 4: 期末未实现重估明细
    un_rows = []
    for c in CURRENCIES:
        q = qs[c]
        un_rows.append([
            c, q['ar_open'], q['ar_open_cny'], q['ap_open'], q['ap_open_cny'],
            q['open_net'], q['open_net_book_cny'], f"{q['w_book_fx']:.5f}",
            f"{q['spot_1130']:.4f}", q['unrealized_cny'],
            q['ar_reval'], q['ap_reval'], round(q['ar_reval'] - q['ap_reval'], 2)
        ])
    un_rows.append([
        '集团合计', '-', '-', '-', '-', '-', '-', '-', '-', tot_unreal, '-', '-', tot_unreal
    ])
    write_table(wb, '期末未实现重估明细', f'{CLOSE_DATE} 期末未结汇净敞口未实现重估汇兑损益测算与交叉核验',
                ['币种', '期末未结AR(原币)', '未结AR入账CNY', '期末未付AP(原币)', '未付AP入账CNY',
                 '未结净敞口(原币)', '净敞口入账CNY', '净敞口加权入账汇率', '11-30期末即期',
                 '未实现重估损益CNY', 'AR重估损益(校验)', 'AP重估损益(校验)', 'AR-AP净重估(校验)'],
                un_rows, [10, 16, 16, 16, 16, 16, 16, 18, 14, 16, 16, 16, 16])

    # Sheet 5: 对冲方案与三情景压力测试
    st_rows = []
    for sid, sname, _, _ in SCENARIO_DEFS:
        for pname, _, _ in SCHEMES:
            sc = sr[sname]['schemes'][pname]
            for c in CURRENCIES:
                bc = sc['by_ccy'][c]
                st_rows.append([
                    sname, pname, c, bc['base_cny'], f"{bc['ratio']*100:.0f}%",
                    bc['hedged_cny'], f"{bc['shock']*100:+.2f}%",
                    bc['unhedged_pnl'], -bc['hedge_cost'] if bc['hedge_cost'] > 0 else 0.0,
                    bc['net_pnl'], bc['bare_pnl'], bc['diff_vs_bare'], f"{bc['prot_pct']:+.2f}%"
                ])
            st_rows.append([
                sname, pname, '组合合计', sc['tot_base'], f"{sc['portfolio_hedge_pct']:.2f}%",
                sc['tot_hedged_cny'], '-', sc['tot_unhedged_pnl'],
                -sc['tot_hedge_cost'] if sc['tot_hedge_cost'] > 0 else 0.0,
                sc['tot_net_pnl'], sc['bare_total'], sc['diff_vs_bare'], f"{sc['prot_pct']:+.2f}%"
            ])
    write_table(wb, '对冲方案与三情景压力测试', '12月三套对冲方案 × 三情景压力测试分币种与组合明细（FX-04/05）',
                ['情景名称', '对冲方案', '币种', '敞口基准CNY', '锁汇比例', '已锁汇金额CNY',
                 '情景汇率变动', '未锁汇残余损益CNY', '锁汇贴水成本CNY', '综合净汇兑损益CNY',
                 '方案A裸奔损益CNY', '较裸奔减亏CNY', '回撤保护率'],
                st_rows, [12, 14, 10, 14, 10, 14, 12, 16, 16, 16, 16, 14, 12])

    # Sheet 6: 高贴水反噬判例与执行清单
    cs_rows = []
    for mrow in CALC['mxn_sensitivity']:
        r_pct = f"{mrow['ratio']*100:.0f}%"
        s1 = mrow['scenarios']['温和波动']
        s2 = mrow['scenarios']['外币普贬']
        s3 = mrow['scenarios']['极端压力']
        flag = '反噬(不如裸奔)' if s1['backfire'] else '零成本基准'
        cs_rows.append([
            'MXN反噬临界判例', f'MXN锁汇{r_pct}', mrow['hedged_mxn'], mrow['hedge_cost'],
            s1['net_pnl'], f"{s1['prot_pct']:+.2f}%", flag,
            s2['net_pnl'], f"{s2['prot_pct']:+.2f}%",
            s3['net_pnl'], f"{s3['prot_pct']:+.2f}%"
        ])
    write_table(wb, '高贴水反噬判例与执行清单', 'MXN高贴水成本反噬四档测试（0%/20%/50%/80%）与12月分币种锁汇执行清单',
                ['判例类别', 'MXN对冲档位', '锁汇MXN金额', '30天贴水成本CNY',
                 '温和波动(-0.5%)净损益', '温和保护率', '温和反噬判定',
                 '外币普贬(-6%)净损益', '普贬保护率', '极端压力(-10%)净损益', '极端保护率'],
                cs_rows, [18, 14, 16, 16, 20, 12, 16, 18, 12, 18, 12])

    ws_ex = wb['高贴水反噬判例与执行清单']
    ws_ex.append([])
    ws_ex.append(['其他边界判例说明（JPY双向波动 / USD高自然对冲避免超额锁汇）'])
    jpy_s1_a = sr['温和波动']['schemes']['方案A']['by_ccy']['JPY']['net_pnl']
    jpy_s1_c = sr['温和波动']['schemes']['方案C']['by_ccy']['JPY']['net_pnl']
    jpy_s1_c_cost = sr['温和波动']['schemes']['方案C']['by_ccy']['JPY']['hedge_cost']
    jpy_s3_c_save = sr['极端压力']['schemes']['方案C']['by_ccy']['JPY']['diff_vs_bare']
    usd_q = qs['USD']
    c_s1 = sr['温和波动']['schemes']['方案C']
    b_s1 = sr['温和波动']['schemes']['方案B']
    ws_ex.append(['JPY温和升值机会成本',
                  f"温和波动情景下JPY升值+0.30%，方案A赚{jpy_s1_a:+,.2f}元；方案C锁汇80%后净收益{jpy_s1_c:+,.2f}元"
                  f"（让渡{jpy_s1_a - (jpy_s1_c + jpy_s1_c_cost):,.2f}元升值空间并付{jpy_s1_c_cost:,.2f}元成本），"
                  f"但在极端-6%压力下方案C保住{jpy_s3_c_save:,.2f}元回撤，净效益显著为正。"])
    ws_ex.append(['USD严禁超额对冲',
                  f"USD Q4应收{usd_q['ar_tot']:,.0f} USD但应付高达{usd_q['ap_tot']:,.0f} USD（自然对冲率{usd_q['nat_ratio']:.2f}%），"
                  f"12月新增净敞口仅{usd_q['dec_net_add']:,.0f} USD、待对冲总净敞口{usd_q['dec_hedge_pool']:,.0f} USD。"
                  f"若误按预计应收{usd_q['dec_ar']:,.0f}+未结{usd_q['ar_open']:,.0f}={usd_q['dec_ar']+usd_q['ar_open']:,.0f} USD锁汇，"
                  f"将产生{(usd_q['dec_ar']+usd_q['ar_open'])-usd_q['dec_hedge_pool']:,.0f} USD裸空头反向投机风险。"])
    ws_ex.append([])
    ws_ex.append([f"12月分币种远期锁汇执行清单（采纳方案C：组合锁汇覆盖{c_s1['portfolio_hedge_pct']:.2f}%，总贴水成本{c_s1['tot_hedge_cost']:,.2f} CNY）"])
    hdr_ex = ['币种', '12月待对冲净敞口(原币)', '敞口基准CNY', '年化贴水率', '30天贴水率',
              '执行锁汇比例', '执行锁汇金额(原币)', '银行1M远期价F', '预计锁汇成本CNY',
              '剩余未锁汇(原币)', '规则判定', '审批层级', '财务执行动作']
    ws_ex.append(hdr_ex)
    style_header(ws_ex, ws_ex.max_row, len(hdr_ex))
    for ep in CALC['exec_plan']:
        ws_ex.append([
            ep['ccy'], ep['dec_pool'], ep['base_cny'], f"{ep['ann_disc_pct']:.2f}%",
            f"{ep['period_disc_pct']:.4f}%", f"{ep['ratio']*100:.0f}%", ep['hedged_fc'],
            f"{ep['fwd_rate']:.6f}", ep['cost_cny'], ep['unhedged_fc'],
            ep['rule_txt'], ep['approver'], ep['action']
        ])
    ws_ex.append([
        '合计', '-', tot_dec_base, '-', '-',
        f"{c_s1['portfolio_hedge_pct']:.2f}%",
        '-', '-', c_s1['tot_hedge_cost'], '-',
        'FX-06/FX-08完备', '总监3/主管2',
        f"总成本{c_s1['tot_hedge_cost']:,.2f}元低于方案B的{b_s1['tot_hedge_cost']:,.2f}元，同时覆盖率高出{c_s1['portfolio_hedge_pct']-b_s1['portfolio_hedge_pct']:.2f}个百分点"
    ])
    wrap_all(ws_ex, min_row=2)

    # Sheet 7: 口径与数据血缘说明
    cal_rows = [
        ['FX-01 核算范围与标价', '五币种(USD/EUR/GBP/MXN/JPY)集团资金池；全部汇率采用1外币=x CNY直接标价；不涉及单SKU调价', '附件03/05'],
        ['FX-02 自然对冲净敞口', 'Q4净敞口=应收总额-应付总额；自然对冲率=min(应收,应付)/应收×100%；已原币直付应付不计额外汇兑损益', '附件01/02/05'],
        ['FX-03 已实现vs未实现', '已实现=Σ(结汇汇率-入账汇率)×已结外币；未实现=(期末即期S0-净敞口加权入账汇率)×期末未结净敞口', '附件01/02/03'],
        ['FX-04 12月待对冲与成本', '待对冲=11-30未结净敞口+12月新增应收-12月新增应付；锁汇成本=锁汇比例×基准CNY×(年化贴水×30/360)', '附件01/02/04'],
        ['FX-05 情景与回撤保护率', '情景净损益=(1-h)×基准CNY×Δ% - 锁汇成本；保护率=(方案净损益-方案A损益)/|方案A损益|×100%', '附件03/05'],
        ['FX-06 差异化锁汇阈值', '年化贴水≤3.0%→80%；(3.0%,6.0%]→50%；>6.0%→上限20%底仓+加速结汇与自然对冲替代', '附件04/05'],
        ['FX-07 反噬临界点', '盈亏平衡月跌幅=30天贴水率（MXN=0.75%）；跌幅低于此阈值时锁汇产生净成本反噬', '附件04/05'],
        ['FX-08 审批分级与留痕', '敞口基准>200万CNY或年化贴水>6%例外由财务法务总监审批(EUR/GBP/MXN)；其余司库主管复核(USD/JPY)', '附件05'],
    ]
    write_table(wb, '口径与数据血缘说明', '集团多币种资金池计算口径、规则映射与数据血缘',
                ['规则与指标项', '公式/业务定义', '数据血缘'], cal_rows, [24, 84, 20])

    wb.save(os.path.join(DEL, '集团多币种资金池汇兑损益与锁汇方案测算台账.xlsx'))


# ============================================================
# 9. stats.json 输出
# ============================================================
def build_stats():
    qs = CALC['q4_summary']
    sr = CALC['stress_results']
    tot_real = round(sum(qs[c]['realized_cny'] for c in CURRENCIES), 2)
    tot_unreal = round(sum(qs[c]['unrealized_cny'] for c in CURRENCIES), 2)
    tot_q4 = round(tot_real + tot_unreal, 2)
    tot_dec_base = round(sum(qs[c]['dec_base_cny'] for c in CURRENCIES), 2)

    return dict(
        tid=TID,
        scenario='棉朵BloomBaby集团多币种资金池汇兑损益与锁汇对冲方案测算',
        report_date=REPORT_DATE,
        close_date=CLOSE_DATE,
        currencies=CURRENCIES,
        counts=dict(ar_q4=len(AR_Q4), ar_q4_settled=sum(1 for r in AR_Q4 if r[8] == '已结汇'),
                    ar_q4_open=sum(1 for r in AR_Q4 if r[8] == '未结汇'),
                    ap_q4=len(AP_Q4), ap_q4_paid=sum(1 for p in AP_Q4 if p[8] == '已原币直付'),
                    ap_q4_open=sum(1 for p in AP_Q4 if p[8] == '期末未付'),
                    ar_dec=len(AR_DEC), ap_dec=len(AP_DEC)),
        q4_totals=dict(
            realized_fx_cny=tot_real,
            unrealized_fx_cny=tot_unreal,
            q4_total_fx_cny=tot_q4,
            dec_base_cny=tot_dec_base,
        ),
        by_currency=qs,
        stress_scenarios={
            sname: {
                pname: {
                    k: v for k, v in sr[sname]['schemes'][pname].items()
                    if k != 'by_ccy'
                } | {'by_ccy': sr[sname]['schemes'][pname]['by_ccy']}
                for pname, _, _ in SCHEMES
            }
            for _, sname, _, _ in SCENARIO_DEFS
        },
        mxn_sensitivity=CALC['mxn_sensitivity'],
        exec_plan=CALC['exec_plan'],
    )


def main():
    generate_attachments()
    generate_deliverable()
    stats = build_stats()
    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('generated attachments=5 deliverables=1 stats=', sp)
    for c in CURRENCIES:
        q = stats['by_currency'][c]
        print(f"  {c}: AR={q['ar_tot']:,.0f} AP={q['ap_tot']:,.0f} NatNet={q['nat_net']:,.0f}({q['nat_ratio']}%) "
              f"Realized={q['realized_cny']:+,.2f} OpenNet={q['open_net']:,.0f}@{q['w_book_fx']} "
              f"Unrealized={q['unrealized_cny']:+,.2f} DecPool={q['dec_hedge_pool']:,.0f}({q['dec_base_cny']:,.2f})")
    print('  Q4 Totals:', stats['q4_totals'])
    for sname, sblk in stats['stress_scenarios'].items():
        print('  Scenario:', sname)
        for pname, sc in sblk.items():
            print(f"    {pname}: hedge={sc['portfolio_hedge_pct']}% cost={sc['tot_hedge_cost']:,.2f} net={sc['tot_net_pnl']:,.2f} prot={sc['prot_pct']}%")


if __name__ == '__main__':
    main()
