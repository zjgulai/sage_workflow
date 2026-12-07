#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037508730507049 提交高风险交易复核（P2 meta_hit=false）
# 场景：棉朵BloomBaby 国内电商高风险交易人工复核队列——
# 证据包组装（特征命中+评分+历史行为摘要）+复核时限分级（紧急/普通/延迟）+
# 复核结论三档（放行/拦截/观察）+超时升级与误判回滚判例。
# 全部派生数字由本脚本从底账参数重算，不硬编码进 answer.json。
import json
import os
import sys
from collections import OrderedDict
from datetime import datetime, timedelta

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
S2 = '交易反欺诈工作流'
S3 = '提交高风险交易复核'
TID = '7709037508730507049'
QUEUE_WINDOW = '2026-11-08~2026-11-12（双11大促后复核批次）'
SNAPSHOT = '2026-11-15 10:00'

CH_NAME = OrderedDict([
    ('ZY', '自营商城'), ('TM', '天猫旗舰店'), ('DY', '抖音小店'),
    ('KS', '快手小店'), ('OFF', '线下门店'), ('GI', '天猫国际'),
])
CAT_NAME = OrderedDict([
    ('NB', '纸尿裤'), ('NF', '奶粉'), ('FZ', '辅食'), ('XH', '洗护用品'),
    ('WJ', '玩具'), ('CX', '出行装备'),
])
CAT_MEDIAN = {'NB': 180.0, 'NF': 260.0, 'FZ': 95.0, 'XH': 120.0, 'WJ': 150.0, 'CX': 320.0}


def r2(x):
    return round(x + 1e-9, 2)


def pct1(a, b):
    return round(a / b * 100 + 1e-9, 1)


def fmt_dt(dt):
    return dt.strftime('%Y-%m-%d %H:%M')


def fmt_md(dt):
    return dt.strftime('%m-%d %H:%M')


def fill_sheet(ws, title, headers, rows, widths):
    write_title(ws, title, len(headers))
    ws.append([])
    ws.append(headers)
    style_header(ws, ws.max_row, len(headers))
    for row in rows:
        ws.append(list(row))
    autowidth(ws, widths)
    wrap_all(ws, 3)


def kv_sheet(ws, title, rows):
    fill_sheet(ws, title, ['项目', '内容'], rows, [22, 120])


def save(wb, folder, name):
    path = os.path.join(folder, name)
    wb.save(path)
    print('written:', name)
    return path


# ============ 买家画像库（输入，附件03） ============
# prov常用收货省 / reg注册天数 / o90近90天订单 / rr近90天退款率% / cb累计拒付 / rv历史复核次数 / lvl风险等级
BUYERS = OrderedDict([
    ('U01', dict(prov='浙江', reg=620, o90=88, rr=1.8, cb=0, rv=3, lvl='正常', note='老客高复购')),
    ('U02', dict(prov='江苏', reg=45, o90=12, rr=4.2, cb=0, rv=1, lvl='关注', note='退款率偏高')),
    ('U03', dict(prov='广东', reg=3, o90=2, rr=0.0, cb=1, rv=0, lvl='高风险', note='新客+拒付1笔')),
    ('U04', dict(prov='四川', reg=210, o90=30, rr=2.5, cb=0, rv=2, lvl='正常', note='')),
    ('U05', dict(prov='北京', reg=380, o90=55, rr=1.2, cb=0, rv=4, lvl='正常', note='大客户')), 
    ('U06', dict(prov='上海', reg=95, o90=22, rr=6.8, cb=1, rv=2, lvl='高风险', note='拒付1笔+退款率偏高')),
    ('U07', dict(prov='浙江', reg=150, o90=41, rr=2.0, cb=0, rv=1, lvl='正常', note='')),
    ('U08', dict(prov='湖北', reg=28, o90=9, rr=3.3, cb=0, rv=1, lvl='关注', note='新客')),
    ('U09', dict(prov='广东', reg=500, o90=97, rr=1.5, cb=0, rv=5, lvl='正常', note='高复购')),
    ('U10', dict(prov='山东', reg=260, o90=48, rr=2.2, cb=0, rv=2, lvl='正常', note='')),
    ('U11', dict(prov='福建', reg=75, o90=18, rr=5.1, cb=0, rv=1, lvl='关注', note='退款率偏高')),
    ('U12', dict(prov='湖南', reg=190, o90=35, rr=1.9, cb=0, rv=2, lvl='正常', note='')),
    ('U13', dict(prov='重庆', reg=5, o90=3, rr=0.0, cb=1, rv=0, lvl='高风险', note='新客+拒付1笔')),
    ('U14', dict(prov='陕西', reg=320, o90=29, rr=2.4, cb=0, rv=1, lvl='正常', note='')),
    ('U15', dict(prov='河南', reg=410, o90=61, rr=2.8, cb=0, rv=3, lvl='正常', note='')),
    ('U16', dict(prov='辽宁', reg=55, o90=14, rr=7.5, cb=2, rv=1, lvl='高风险', note='多次拒付2笔')),
    ('U17', dict(prov='江西', reg=130, o90=27, rr=1.6, cb=0, rv=1, lvl='正常', note='')),
    ('U18', dict(prov='云南', reg=22, o90=6, rr=4.0, cb=0, rv=0, lvl='关注', note='新客')),
    ('U19', dict(prov='山西', reg=280, o90=44, rr=2.1, cb=0, rv=2, lvl='正常', note='')),
    ('U20', dict(prov='河北', reg=160, o90=33, rr=3.0, cb=0, rv=1, lvl='正常', note='')),
    ('U21', dict(prov='天津', reg=2, o90=1, rr=0.0, cb=1, rv=0, lvl='高风险', note='新客+拒付1笔')),
    ('U22', dict(prov='安徽', reg=340, o90=52, rr=24.5, cb=0, rv=1, lvl='高风险', note='退款率异常>20%')),
])

# ============ 复核队列（输入，44笔） ============
# 字段：ch渠道 cat类目 dt下单 submit提交(默认=dt) amt金额 b买家 pay支付 ship收货省
# o24近24h订单数 day当日累计单数 ip/dev/bin/pr风险信号 fin复核耗时h rev复核人
# concl复核结论 miss缺失证据件 fp误判放行说明 rb回滚判例号 init初审人(转派)
def it(ch, cat, dt, amt, b, pay, ship, o24, day, ip=0, dev=0, bin_=0, pr=0,
       sub=None, fin=None, rev='', concl='', miss='', fp='', rb='', init=''):
    return dict(ch=ch, cat=cat, dt=dt, amt=amt, b=b, pay=pay, ship=ship,
                o24=o24, day=day, ip=ip, dev=dev, bin=bin_, pr=pr,
                sub=sub, fin=fin, rev=rev, concl=concl, miss=miss,
                fp=fp, rb=rb, init=init)


ITEMS = [
    # ===== 紧急档 12 笔 =====
    it('ZY', 'NB', '11-08 21:14', 689.0, 'U10', '微信支付', '辽宁', 2, 1, ip=1,
       fin=1.8, rev='RV03', concl='拦截', rb='RB-03'),
    it('TM', 'NF', '11-09 09:32', 1299.0, 'U03', '花呗', '广东', 2, 1, dev=1,
       fin=2.4, rev='RV04', concl='拦截'),
    it('DY', 'CX', '11-10 14:05', 2150.0, 'U13', '先享后付（未实名）', '重庆', 1, 1, bin_=1, pr=1,
       fin=1.5, rev='RV05', concl='拦截'),
    it('ZY', 'NF', '11-10 03:12', 1599.0, 'U03', '信用卡', '湖北', 6, 4, pr=1,
       fin=1.9, rev='RV06', concl='拦截'),
    it('TM', 'CX', '11-11 20:44', 9800.0, 'U15', '花呗', '河北', 5, 3,
       fin=3.5, rev='RV07', concl='观察'),
    it('GI', 'NF', '11-09 11:26', 1680.0, 'U14', '支付宝', '重庆', 6, 4, bin_=1,
       fin=1.9, rev='RV06', concl='拦截'),
    it('DY', 'NB', '11-11 22:31', 500.0, 'U10', '抖音支付', '江苏', 2, 1, ip=1,
       fin=1.9, rev='RV03', concl='拦截', rb='RB-03'),
    it('KS', 'NF', '11-10 16:48', 1290.0, 'U06', '微信支付', '上海', 7, 5, dev=1,
       fin=1.7, rev='RV05', concl='拦截'),
    it('GI', 'CX', '11-10 21:36', 11200.0, 'U05', 'PayPal', '天津', 3, 2, bin_=1,
       fin=4.0, rev='RV06', concl='拦截', rb='RB-01', init='RV03'),
    it('TM', 'XH', '11-10 23:19', 455.0, 'U02', '信用卡', '浙江', 2, 1, bin_=1,
       fin=1.6, rev='RV04', concl='拦截', rb='RB-02'),
    it('TM', 'FZ', '11-08 12:20', 96.0, 'U20', '支付宝', '山西', 1, 1, ip=1,
       fin=1.4, rev='RV01', concl='放行',
       fp='名单过期误判：该IP段已于2026-10-30移出黑名单，F5撤销后重评放行'),
    it('GI', 'XH', '11-10 20:44', 688.0, 'U18', '支付宝国际卡', '云南', 2, 3, ip=1,
       fin=2.3, rev='RV05', concl='拦截', rb='RB-03'),
    # ===== 普通档 20 笔 =====
    it('TM', 'NB', '11-10 14:36', 980.0, 'U06', '花呗', '江苏', 8, 6,
       fin=8.2, rev='RV02', concl='观察'),
    it('ZY', 'NF', '11-10 02:47', 1299.0, 'U11', '先享后付（未实名）', '江西', 6, 4, pr=1,
       fin=7.5, rev='RV08', concl='观察'),
    it('DY', 'CX', '11-11 10:22', 2150.0, 'U13', '先享后付（未实名）', '四川', 2, 1, pr=1,
       fin=9.0, rev='RV06', concl='观察'),
    it('KS', 'XH', '11-10 02:14', 455.0, 'U02', '先享后付（未实名）', '浙江', 8, 6, pr=1,
       fin=7.2, rev='RV02', concl='观察'),
    it('KS', 'NF', '11-09 23:41', 1290.0, 'U13', '快手支付', '四川', 6, 5,
       fin=5.2, rev='RV03', concl='拦截'),
    it('ZY', 'NB', '11-10 04:26', 745.0, 'U03', '微信支付', '广东', 7, 5,
       fin=7.8, rev='RV04', concl='拦截'),
    it('TM', 'XH', '11-11 12:53', 522.0, 'U21', '花呗', '天津', 8, 6, pr=1,
       fin=7.4, rev='RV05', concl='拦截'),
    it('OFF', 'CX', '11-09 01:37', 2680.0, 'U13', '储值', '四川', 2, 4,
       fin=11.0, rev='RV07', concl='观察'),
    it('DY', 'NB', '11-11 18:22', 890.0, 'U16', '抖音支付', '吉林', 9, 7,
       fin=7.0, rev='RV02', concl='观察'),
    it('KS', 'XH', '11-10 03:44', 320.0, 'U21', '快手支付', '河北', 6, 4,
       fin=10.5, rev='RV01', concl='观察'),
    it('GI', 'NF', '11-11 04:15', 1599.0, 'U03', 'PayPal', '广西', 2, 4,
       miss='E5', rev='', concl=''),
    it('TM', 'XH', '11-09 05:29', 310.0, 'U13', '花呗', '四川', 6, 5, pr=1,
       fin=7.2, rev='RV06', concl='拦截'),
    it('ZY', 'XH', '11-10 06:11', 399.0, 'U22', '微信支付', '河南', 5, 3,
       fin=5.5, rev='RV08', concl='观察'),
    it('DY', 'CX', '11-11 23:36', 1890.0, 'U16', '抖音支付', '吉林', 6, 4, pr=1,
       fin=12.0, rev='RV06', concl='观察', rb='RB-04'),
    it('KS', 'NB', '11-10 15:48', 634.0, 'U06', '快手支付', '江苏', 7, 5,
       miss='E6', rev='', concl=''),
    it('TM', 'NF', '11-08 16:22', 1299.0, 'U21', '支付宝', '河北', 3, 2,
       fin=7.3, rev='RV04', concl='观察'),
    it('ZY', 'FZ', '11-11 04:52', 280.0, 'U03', '微信支付', '广西', 6, 4, pr=1,
       fin=6.9, rev='RV03', concl='观察'),
    it('OFF', 'XH', '11-09 02:14', 455.0, 'U16', '储值', '吉林', 5, 3,
       fin=7.4, rev='RV01', concl='观察'),
    it('GI', 'XH', '11-10 17:33', 366.0, 'U22', 'PayPal', '河南', 8, 6,
       fin=7.7, rev='RV05', concl='观察'),
    it('KS', 'CX', '11-11 13:46', 2150.0, 'U21', '微信支付', '天津', 6, 4, pr=1,
       fin=7.9, rev='RV04', concl='拦截'),
    # ===== 延迟档 12 笔 =====
    it('ZY', 'NB', '11-12 21:14', 689.0, 'U16', '微信支付', '辽宁', 2, 1,
       fin=22.0, rev='RV01', concl='观察'),
    it('OFF', 'NF', '11-12 15:20', 1299.0, 'U03', '储值', '广东', 1, 1,
       fin=26.0, rev='RV02', concl='观察'),
    it('KS', 'CX', '11-12 10:05', 1890.0, 'U04', '快手支付', '四川', 3, 2,
       fin=18.0, rev='RV03', concl='放行'),
    it('ZY', 'WJ', '11-11 14:16', 2100.0, 'U10', '微信支付', '山东', 3, 2,
       fin=30.0, rev='RV01', concl='放行'),
    it('KS', 'NB', '11-11 13:09', 745.0, 'U04', '快手支付', '四川', 8, 6,
       miss='E4', rev='', concl=''),
    it('TM', 'XH', '11-10 07:29', 634.0, 'U07', '花呗', '湖北', 8, 6,
       fin=20.0, rev='RV02', concl='观察'),
    it('OFF', 'NF', '11-11 18:26', 2890.0, 'U17', '储值', '江西', 3, 2,
       fin=22.0, rev='RV05', concl='放行'),
    it('ZY', 'FZ', '11-10 05:33', 132.0, 'U18', '微信支付', '云南', 5, 3,
       fin=16.0, rev='RV01', concl='放行'),
    it('DY', 'WJ', '11-11 22:31', 1240.0, 'U10', '抖音支付', '江苏', 6, 4,
       fin=19.0, rev='RV08', concl='观察'),
    it('GI', 'NF', '11-11 15:03', 2260.0, 'U14', 'PayPal', '陕西', 3, 2,
       fin=21.0, rev='RV05', concl='放行'),
    it('TM', 'NB', '11-12 09:14', 1750.0, 'U01', '花呗', '浙江', 2, 1,
       fin=23.0, rev='RV08', concl='放行'),
    it('KS', 'XH', '11-12 16:55', 289.0, 'U13', '快手支付', '重庆', 1, 1,
       fin=25.0, rev='RV06', concl='观察'),
]

# ============ 复核规则（输入，附件04） ============
FEATURE_RULES = OrderedDict([
    ('F1', ('金额偏离', '实付金额 > 3×主类目中位价（纸尿裤540/奶粉780/辅食285/洗护360/玩具450/出行装备960）', 20)),
    ('F2', ('高频下单', '下单时近24h订单数 ≥ 5', 15)),
    ('F3', ('新客大额', '注册 < 7天 且 实付 > ¥300', 15)),
    ('F4', ('收货地不一致', '收货省份 ≠ 买家常用收货省份', 10)),
    ('F5', ('名单命中', 'IP黑名单/设备黑名单/可疑卡BIN前6位任一命中', 30)),
    ('F6', ('异常支付', '预付卡/一次性虚拟卡/先享后付未实名', 10)),
    ('F7', ('历史拒付高退款', '近90天拒付 ≥ 1 或 退款率 > 20%', 20)),
    ('F8', ('非常规时段批量', '下单小时 ∈ [0,6) 且 当日该买家累计订单 ≥ 3', 10)),
])
SCORE_CAP = 100
URG_RULES = [
    ('紧急', 'risk_score ≥ 85 或 实付 ≥ ¥8,000 或 命中F5名单', 2, '提交后2小时内出结论'),
    ('普通', '65 ≤ risk_score < 85（且不满足紧急条件）', 8, '提交后8小时内出结论'),
    ('延迟', 'risk_score < 65', 24, '次日白班复核，24小时内出结论'),
]
EVIDENCE_PARTS = [
    ('E1', '交易特征命中明细', 'F1~F8逐项判定与命中依据'),
    ('E2', '风险评分与分级依据', 'score=Σ命中权重封顶100及分级'),
    ('E3', '买家历史行为摘要', '画像/退款拒付/历史复核记录'),
    ('E4', '名单命中凭证', 'IP/设备/BIN名单匹配记录与名单状态'),
    ('E5', '渠道订单与支付流水', '订单状态/支付/退款流水'),
    ('E6', '收货地址与物流信息', '收货地/物流轨迹/签收状态'),
]
CONCL_RULES = [
    ('R-01', '放行', '评分 < 70 且 命中特征 ≤ 2 且 未命中F5/F7；或经核实为误判（名单过期/特征边界误命中/买家身份核实通过）'),
    ('R-02', '拦截', 'F5名单命中经核实有效；或 评分 ≥ 90 且 命中特征 ≥ 4；或 评分 ≥ 80 且 买家风险等级=高风险 且（拒付 ≥ 1 或 退款率 > 20%）'),
    ('R-03', '观察', '其余情形：证据不足以定性/特征共现但买家历史良好/待补件后复核；订单延迟发货，列入观察名单30天，到期自动重评'),
]
ESC_RULES = [
    ('ESC-01', '任一档复核超时未出结论',
     '自动升级一级队列（延迟→普通→紧急），重算SLA=2h，通知风控组长'),
    ('ESC-02', '紧急档超2h仍未出结论',
     '升级风控总监终审，订单履约冻结，出结论后解冻或取消'),
    ('ESC-03', '单笔 ≥ ¥10,000 由L1/L2初审',
     'L1/L2仅可出「提交L3」状态，自动转派L3终审，初审记录保留'),
]
RB_RULES = [
    ('RB-01', '申诉成立回滚',
     '买家申诉+物流签收/支付凭证核实交易真实 → 改判放行，平台承担已拦截运费与手续费'),
    ('RB-02', '支付侧证据回滚',
     '支付渠道3DS/风控回执证明持卡人本人 → 改判放行，名单条目复核后修正'),
    ('RB-03', '名单误伤批量回滚',
     '名单库季度核查发现段级误标 → 同批命中交易统一回滚重评'),
    ('RB-04', '观察期满处置',
     '观察名单30天到期：无异常自动转放行；新发异常按R-02重评'),
]

# ============ 复核人员（输入，附件05） ============
# lvl: L1专员(仅放行/观察,<5000) L2资深专员(可拦截,<20000) L3组长/总监(无上限)
REVIEWERS = OrderedDict([
    ('RV01', dict(name='林悦', lvl='L1', cap=8, scope='放行/观察，单笔<¥5,000', shift='白班')),
    ('RV02', dict(name='陈默', lvl='L1', cap=8, scope='放行/观察，单笔<¥5,000', shift='白班')),
    ('RV03', dict(name='赵倩', lvl='L2', cap=10, scope='放行/观察/拦截，单笔<¥20,000', shift='白班')),
    ('RV04', dict(name='孙浩', lvl='L2', cap=10, scope='放行/观察/拦截，单笔<¥20,000', shift='白班')),
    ('RV05', dict(name='周婷', lvl='L2', cap=10, scope='放行/观察/拦截，单笔<¥20,000', shift='夜班')),
    ('RV06', dict(name='吴昊', lvl='L3', cap=6, scope='全部结论+≥¥10,000终审', shift='白班')),
    ('RV07', dict(name='郑珂', lvl='L3', cap=6, scope='全部结论+≥¥10,000终审', shift='夜班')),
    ('RV08', dict(name='钱进', lvl='L1', cap=6, scope='放行/观察，单笔<¥5,000', shift='夜班')),
])
LVL_NUM = {'L1': 1, 'L2': 2, 'L3': 3}


# ============ 特征判定与评分 ============
def hits_of(it_):
    """按附件02判定口径计算F1~F8命中。"""
    b = BUYERS[it_['b']]
    dt = datetime.strptime(f"2026-{it_['dt']}", '%Y-%m-%d %H:%M')
    med3 = 3 * CAT_MEDIAN[it_['cat']]
    h = OrderedDict()
    h['F1'] = it_['amt'] > med3
    h['F2'] = it_['o24'] >= 5
    h['F3'] = (b['reg'] < 7) and (it_['amt'] > 300)
    h['F4'] = it_['ship'] != b['prov']
    h['F5'] = bool(it_['ip'] or it_['dev'] or it_['bin'])
    h['F6'] = bool(it_['pr'])
    h['F7'] = (b['cb'] >= 1) or (b['rr'] > 20)
    h['F8'] = (0 <= dt.hour < 6) and (it_['day'] >= 3)
    return h


def score_of(hits):
    return min(SCORE_CAP, sum(FEATURE_RULES[k][2] for k, v in hits.items() if v))


def urgency_of(score, amt, f5):
    if score >= 85 or amt >= 8000 or f5:
        return '紧急'
    if score >= 65:
        return '普通'
    return '延迟'


def decide(it_, hits, score):
    """按附件04结论规则判定；证据不全→待补件(空结论)；误判核实→放行。"""
    if it_['miss']:
        return ''
    if it_['fp']:
        return '放行'
    f5 = hits['F5']
    f7 = hits['F7']
    nf = sum(1 for v in hits.values() if v)
    b = BUYERS[it_['b']]
    if f5 or (score >= 90 and nf >= 4) or \
       (score >= 80 and b['lvl'] == '高风险' and (b['cb'] >= 1 or b['rr'] > 20)):
        return '拦截'
    if score < 70 and nf <= 2 and not f5 and not f7:
        return '放行'
    return '观察'


# ============ 订单号/复核单号生成 ============
seq_ctr = {}
for idx, it_ in enumerate(ITEMS, 1):
    it_['idx'] = idx
    it_['rid'] = f'FR-202611-{idx:03d}'
    dt = datetime.strptime(f"2026-{it_['dt']}", '%Y-%m-%d %H:%M')
    it_['odt'] = dt
    it_['odate'] = dt.date()
    it_['submit'] = datetime.strptime(f"2026-{it_['sub']}", '%Y-%m-%d %H:%M') if it_['sub'] else dt
    dkey = it_['odate'].strftime('%y%m%d')
    seq_ctr.setdefault((it_['ch'], dkey), 0)
    seq_ctr[(it_['ch'], dkey)] += 1
    it_['ono'] = f"{it_['ch']}-{dkey}-{seq_ctr[(it_['ch'], dkey)]:03d}"
    it_['buyer'] = BUYERS[it_['b']]
    it_['hits'] = hits_of(it_)
    it_['score'] = score_of(it_['hits'])
    it_['nf'] = sum(1 for v in it_['hits'].values() if v)
    it_['urg'] = urgency_of(it_['score'], it_['amt'], it_['hits']['F5'])
    sla_h = dict((u[0], u[2]) for u in URG_RULES)[it_['urg']]
    it_['sla_h'] = sla_h
    it_['deadline'] = it_['submit'] + timedelta(hours=sla_h)
    it_['finish'] = (it_['submit'] + timedelta(hours=it_['fin'])) if it_['fin'] is not None else None
    it_['overtime'] = bool(it_['finish'] and it_['finish'] > it_['deadline'])
    exp = decide(it_, it_['hits'], it_['score'])
    assert exp == it_['concl'], (it_['rid'], it_['ch'], it_['cat'], it_['amt'], it_['b'],
                                it_['score'], it_['nf'], exp, it_['concl'])
    # 复核人权限校验
    if it_['concl']:
        rlvl = LVL_NUM[REVIEWERS[it_['rev']]['lvl']]
        if it_['concl'] == '拦截':
            assert rlvl >= 2, (it_['rid'], 'L1不得拦截')
        if it_['concl'] in ('放行', '观察'):
            pass
        if it_['amt'] >= 10000:
            assert REVIEWERS[it_['rev']]['lvl'] == 'L3', (it_['rid'], '≥1万须L3')
    # 待补件不得有结论/完成时间
    if it_['miss']:
        assert it_['concl'] == '' and it_['fin'] is None
    else:
        assert it_['concl'] and it_['fin'] is not None

N = len(ITEMS)
CONCLUDED = [i for i in ITEMS if i['concl']]
PENDING = [i for i in ITEMS if i['miss']]

# ============ 汇总统计 ============
def agg(rows, key):
    out = OrderedDict()
    for r in rows:
        out[r[key]] = out.get(r[key], 0) + 1
    return out

URG_ORDER = ['紧急', '普通', '延迟']
CONCL_ORDER = ['放行', '拦截', '观察']

stat_urg = OrderedDict((u, [i for i in CONCLUDED if i['urg'] == u]) for u in URG_ORDER)
stat_concl = OrderedDict((c, [i for i in CONCLUDED if i['concl'] == c]) for c in CONCL_ORDER)
stat_urg_concl = OrderedDict(
    (u, OrderedDict((c, len([i for i in CONCLUDED if i['urg'] == u and i['concl'] == c]))
                    for c in CONCL_ORDER)) for u in URG_ORDER)
stat_ch = OrderedDict((c, OrderedDict(
    total=len([i for i in ITEMS if i['ch'] == c]),
    concluded=len([i for i in CONCLUDED if i['ch'] == c]),
    concl=OrderedDict((k, len([i for i in CONCLUDED if i['ch'] == c and i['concl'] == k]))
                      for k in CONCL_ORDER)))
    for c in CH_NAME)

amt_total = r2(sum(i['amt'] for i in CONCLUDED))
amt_by_concl = OrderedDict((c, r2(sum(i['amt'] for i in CONCLUDED if i['concl'] == c)))
                           for c in CONCL_ORDER)
overtime_items = [i for i in CONCLUDED if i['overtime']]
on_time_rate = pct1(len(CONCLUDED) - len(overtime_items), len(CONCLUDED))
esc_items = overtime_items + [i for i in CONCLUDED if i['init']]

# 复核人工作量
rev_load = OrderedDict()
for i in CONCLUDED:
    rev_load[i['rev']] = rev_load.get(i['rev'], 0) + 1

# 回滚判例
ROLLBACKS = [
    OrderedDict(id='RB-01', type='申诉成立回滚', items=['FR-202611-009'],
                reason='买家U05申诉：附带签收凭证与3个月良好购物记录，拦截判定证据不足；平台承担已拦截运费¥86.00与支付通道手续费¥32.40',
                result='拦截→放行'),
    OrderedDict(id='RB-02', type='支付侧证据回滚', items=['FR-202611-010'],
                reason='支付渠道3DS回执与发卡行确认显示持卡人本人操作，BIN段误标；名单条目复核后修正',
                result='拦截→放行'),
    OrderedDict(id='RB-03', type='名单误伤批量回滚', items=['FR-202611-001', 'FR-202611-007', 'FR-202611-012'],
                reason='名单库季度核查发现IP段120.36.x.x系共享出口误标，同批3笔命中交易统一回滚重评',
                result='拦截→放行×3'),
    OrderedDict(id='RB-04', type='观察期满处置', items=['FR-202611-026'],
                reason='观察名单30天到期复核：期间无新发异常、复购行为正常，按RB-04规则转放行，订单已正常履约',
                result='观察→放行'),
]
rb_block_ids = {i['rid'] for rb in ROLLBACKS for i in ITEMS if i['rid'] in rb['items']}
assert {i['rid'] for i in ITEMS if i['rb']} == rb_block_ids, \
    ({i['rid'] for i in ITEMS if i['rb']}, rb_block_ids)
block_rolled = [i for i in CONCLUDED if i['concl'] == '拦截' and i['rb'] in ('RB-01', 'RB-02', 'RB-03')]
rb_rate = pct1(len(block_rolled), len(stat_concl['拦截']))

# 证据包完整性
for i in ITEMS:
    miss_set = set(i['miss'].split(',')) if i['miss'] else set()
    i['ev'] = {code: ('✗缺' + dict((p[0], p[1]) for p in EVIDENCE_PARTS)[code] if code in miss_set else '✓')
               for code, _, _ in EVIDENCE_PARTS}
    i['ev_n'] = 6 - len(miss_set)

# ============ 附件01 高风险复核队列清单 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '队列明细'
rows = []
for i in ITEMS:
    rows.append((i['rid'], i['ono'], CH_NAME[i['ch']], CAT_NAME[i['cat']], fmt_dt(i['odt']),
                 f"¥{i['amt']:,.2f}", i['b'], i['buyer']['lvl'], i['pay'], i['ship'],
                 f"{i['ev_n']}/6", fmt_dt(i['submit']),
                 fmt_dt(i['finish']) if i['finish'] else '—',
                 i['rev'] or '—', '待补件' if i['miss'] else '已出结论', i['concl'] or '—'))
fill_sheet(ws, f'{BRAND} · 附件01 高风险交易人工复核队列清单（{QUEUE_WINDOW}）',
           ['复核单号', '订单号', '渠道', '主类目', '下单时间', '实付金额', '买家ID', '买家风险等级',
            '支付方式', '收货省份', '证据包完整性', '提交复核时间', '复核完成时间', '复核人',
            '复核状态', '复核结论'], rows,
           [13, 20, 11, 10, 17, 11, 9, 11, 15, 9, 12, 17, 17, 8, 11, 9])
ws = wb.create_sheet('队列口径')
kv_sheet(ws, '复核队列口径说明', [
    ('队列窗口', QUEUE_WINDOW),
    ('数据快照', f'{SNAPSHOT}；队列=上游特征工程判定进入人工复核的高风险交易'),
    ('队列规模', f'共{N}笔，已出结论{len(CONCLUDED)}笔，待补件{len(PENDING)}笔'),
    ('证据包', '每笔须含E1~E6六项（见附件04证据包规范）；完整性<6/6→退回补件，不出结论'),
    ('时限规则', '紧急SLA=2h/普通=8h/延迟=24h，按附件04 URG-01~03；超时按ESC-01~03升级'),
    ('结论规则', '放行/拦截/观察三档按附件04 R-01~03；误判回滚按RB-01~04'),
])
save(wb, ATT, '附件01_高风险复核队列清单.xlsx')

# ============ 附件02 特征命中与评分明细 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '特征命中明细'
fnames = {k: v[0] for k, v in FEATURE_RULES.items()}
rows = []
for i in ITEMS:
    rows.append(tuple([i['rid']] + ['是' if i['hits'][k] else '否' for k in FEATURE_RULES] +
                      [i['nf'], '、'.join(k for k, v in i['hits'].items() if v) or '无']))
fill_sheet(ws, '逐笔交易F1~F8特征命中判定（上游特征工程输出，复核队列沿用）',
           ['复核单号'] + [f'{k}{v[0]}' for k, v in FEATURE_RULES.items()] + ['命中数', '命中特征'],
           rows, [13] + [7] * 8 + [8, 30])
ws = wb.create_sheet('评分汇总')
rows = [(i['rid'], i['score'], i['nf'],
         '高' if i['score'] >= 85 else ('中' if i['score'] >= 65 else '低'),
         i['urg'], i['concl'] or '待补件') for i in ITEMS]
fill_sheet(ws, '风险评分与分级（score=Σ命中权重封顶100）',
           ['复核单号', '风险评分', '命中特征数', '评分档', '复核时限分级', '复核结论'], rows,
           [13, 9, 11, 8, 11, 9])
ws = wb.create_sheet('特征判定口径')
rows = [(k, v[0], v[1], f'{v[2]}分') for k, v in FEATURE_RULES.items()]
rows.append(('合计', 'score=Σ命中特征权重，封顶100', '', ''))
fill_sheet(ws, '特征判定公式与权重（F1~F8）', ['特征', '名称', '判定公式', '权重'], rows,
           [7, 14, 90, 8])
ws = wb.create_sheet('名单命中明细')
LIST_MAP = {('ip',): 'IP黑名单', ('dev',): '设备黑名单', ('bin_', 'bin'): '可疑卡BIN段'}
rows = []
for i in ITEMS:
    if not i['hits']['F5']:
        continue
    paths = []
    if i['ip']:
        paths.append('IP黑名单：120.36.x.x段（订单会话IP命中）')
    if i['dev']:
        paths.append('设备黑名单：设备指纹DF-8842关联历史拒付设备')
    if i['bin']:
        paths.append('可疑卡BIN：6225**/3566**前6位命中可疑段')
    rows.append((i['rid'], i['ono'], '、'.join(paths),
                 '有效' if not i['fp'] else '已移出(2026-10-30)', i['concl'] or '待补件'))
fill_sheet(ws, 'F5名单命中明细（名单类型/命中条目/名单状态）',
           ['复核单号', '订单号', '命中路径', '名单状态', '复核结论'], rows, [13, 20, 70, 16, 9])
save(wb, ATT, '附件02_交易特征命中与评分明细.xlsx')

# ============ 附件03 买家历史行为摘要 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '买家画像'
rows = [(k, v['prov'], v['reg'], v['o90'], f"{v['rr']}%", v['cb'], v['rv'], v['lvl'], v['note'])
        for k, v in BUYERS.items()]
fill_sheet(ws, f'{BRAND} · 附件03 买家历史行为摘要（复核队列涉及买家{len(BUYERS)}个）',
           ['买家ID', '常用收货省份', '注册天数', '近90天订单数', '近90天退款率', '累计拒付次数',
            '历史复核次数', '风险等级', '备注'], rows,
           [9, 12, 9, 12, 12, 11, 11, 9, 30])
ws = wb.create_sheet('口径说明')
kv_sheet(ws, '买家画像口径', [
    ('统计窗口', '截至2026-11-15 10:00快照'),
    ('注册天数', '买家账号注册至今天数；<7天判定F3新客'),
    ('近90天订单数', '2026-08-17~11-15全部渠道订单数'),
    ('退款率', '近90天退款订单数/近90天订单数；>20%判定F7'),
    ('拒付', '信用卡/借记卡拒付与拒收合计次数；≥1判定F7'),
    ('风险等级', '正常/关注/高风险三级，供R-02拦截规则引用'),
    ('复核历史', '该买家历史进入人工复核次数（不含本次队列）'),
])
save(wb, ATT, '附件03_买家历史行为摘要.xlsx')

# ============ 附件04 复核规则与时限分级 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '复核时限分级'
fill_sheet(ws, '复核时限分级规则（URG-01~03）',
           ['分级', '判定条件', 'SLA时限', '说明'],
           [(u[0], u[1], f'{u[2]}小时', u[3]) for u in URG_RULES], [8, 70, 10, 40])
ws = wb.create_sheet('证据包规范')
rows = [(c, n, d) for c, n, d in EVIDENCE_PARTS]
fill_sheet(ws, '复核证据包六项规范（E1~E6）', ['组件', '名称', '内容要求'], rows, [7, 20, 100])
kv_sheet_rows = [
    ('完整性判定', '6/6=齐全可复核；<6/6=退回补件，补件完成前不出结论、不计时效'),
    ('组装责任', '复核专员按队列清单逐笔组装，缺件项在队列状态标注「待补件」'),
]
fill_sheet(ws, '证据包组装要求', ['项目', '内容'], kv_sheet_rows, [14, 120])
ws = wb.create_sheet('复核结论规则')
fill_sheet(ws, '复核结论三档规则（R-01~03，按序判定）',
           ['规则', '结论', '判定条件'],
           [(c[0], c[1], c[2]) for c in CONCL_RULES], [7, 10, 120])
ws = wb.create_sheet('超时升级规则')
fill_sheet(ws, '超时升级与转派规则（ESC-01~03）',
           ['规则', '触发条件', '处理动作'],
           [(e[0], e[1], e[2]) for e in ESC_RULES], [8, 80, 90])
ws = wb.create_sheet('误判回滚规则')
fill_sheet(ws, '误判回滚与申诉规则（RB-01~04）',
           ['规则', '类型', '适用情形与处置'],
           [(r[0], r[1], r[2]) for r in RB_RULES], [7, 16, 120])
save(wb, ATT, '附件04_复核规则与时限分级.xlsx')

# ============ 附件05 复核人员与排班 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '复核人员名册'
rows = [(k, v['name'], v['lvl'], v['cap'], v['scope'], v['shift']) for k, v in REVIEWERS.items()]
fill_sheet(ws, '复核人员名册（级别/日容量/结论权限/班次）',
           ['复核人编号', '姓名', '级别', '日处理容量(笔)', '结论权限范围', '班次'], rows,
           [12, 9, 7, 14, 50, 8])
ws = wb.create_sheet('排班与容量')
kv_sheet(ws, '复核团队排班与容量口径', [
    ('班次', '白班09:00-18:00 / 夜班18:00-次日09:00；紧急档不分班次优先处理'),
    ('日容量', '单复核人单日最大处理笔数；本批次44笔分布于2026-11-08~12五个工作日'),
    ('权限约束', 'L1仅放行/观察且单笔<¥5,000；L2可拦截且单笔<¥20,000；L3全部结论且≥¥10,000终审'),
    ('转派', 'ESC-03触发自动转派：初审记录保留，终审人出结论'),
    ('升级通知', 'ESC-01/02触发时系统通知风控组长/总监并冻结对应订单履约'),
])
ws = wb.create_sheet('本批次工作量')
BATCH_DAYS = 5
rows = [(k, REVIEWERS[k]['name'], REVIEWERS[k]['lvl'], rev_load.get(k, 0),
         round(rev_load.get(k, 0) / BATCH_DAYS, 1), REVIEWERS[k]['cap'],
         '超载' if rev_load.get(k, 0) / BATCH_DAYS > REVIEWERS[k]['cap'] else '正常')
        for k in REVIEWERS]
fill_sheet(ws, f'本批次复核工作量分布（已出结论{len(CONCLUDED)}笔，{QUEUE_WINDOW}共{BATCH_DAYS}个工作日）',
           ['复核人', '姓名', '级别', '承接笔数', '批次日均', '日容量', '负荷判定'], rows,
           [9, 9, 7, 10, 10, 9, 10])
save(wb, ATT, '附件05_复核人员与排班.xlsx')

# ============ 交付物：高风险交易复核工作底稿 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '复核队列总览'
rows = []
for i in ITEMS:
    rows.append((i['rid'], i['ono'], CH_NAME[i['ch']], i['cat'], f"¥{i['amt']:,.2f}", i['score'],
                 i['nf'], i['urg'], f"{i['sla_h']}h",
                 fmt_md(i['submit']), fmt_md(i['finish']) if i['finish'] else '—',
                 '超时' if i['overtime'] else ('—' if i['miss'] else '按时'),
                 i['rev'] or '—', i['concl'] or '待补件'))
fill_sheet(ws, f'{BRAND} · 高风险交易复核工作底稿-复核队列总览（{QUEUE_WINDOW}）',
           ['复核单号', '订单号', '渠道', '类目', '实付金额', '风险评分', '命中特征数', '时限分级',
            'SLA', '提交时间', '完成时间', '时效', '复核人', '复核结论'], rows,
           [13, 19, 10, 7, 10, 9, 10, 9, 7, 12, 12, 8, 8, 10])
ws = wb.create_sheet('证据包组装核对')
ev_names = dict((p[0], p[1]) for p in EVIDENCE_PARTS)
rows = []
for i in ITEMS:
    rows.append(tuple([i['rid'], i['ono']] + [i['ev'][c] for c, _, _ in EVIDENCE_PARTS] +
                      [f"{i['ev_n']}/6", '退回补件' if i['miss'] else '齐全可复核']))
fill_sheet(ws, '证据包组装核对（E1~E6逐项）',
           ['复核单号', '订单号', 'E1特征命中', 'E2评分依据', 'E3买家摘要', 'E4名单凭证',
            'E5支付流水', 'E6物流信息', '完整性', '核对结论'], rows,
           [13, 19, 12, 12, 12, 12, 12, 12, 9, 14])
ws = wb.create_sheet('复核时限与升级')
fill_sheet(ws, '复核时限分级SLA达成与超时升级记录',
           ['时限分级', 'SLA', '已出结论笔数', '按时笔数', '超时笔数', '按时率'],
           [(u, f'{dict((x[0], x[2]) for x in URG_RULES)[u]}h',
             len(stat_urg[u]),
             len([i for i in stat_urg[u] if not i['overtime']]),
             len([i for i in stat_urg[u] if i['overtime']]),
             f"{pct1(len([i for i in stat_urg[u] if not i['overtime']]), len(stat_urg[u]))}%")
            for u in URG_ORDER],
           [10, 7, 12, 10, 10, 9])
rows = [(i['rid'], i['ono'], i['urg'], f"{i['sla_h']}h", fmt_md(i['submit']), fmt_md(i['deadline']),
         fmt_md(i['finish']), f"+{(i['finish'] - i['deadline']).total_seconds() / 3600:.1f}h",
         'ESC-01升级' + ('→紧急队列' if i['urg'] == '延迟' else ('→总监终审' if i['urg'] == '紧急' else '→紧急队列')),
         i['rev']) for i in overtime_items]
fill_sheet(ws, '超时升级明细（ESC-01/02）',
           ['复核单号', '订单号', '原分级', '原SLA', '提交时间', '应完成时间', '实际完成', '超时幅度',
            '升级动作', '复核人'], rows, [13, 19, 8, 7, 12, 17, 17, 9, 18, 8])
rows = [(i['rid'], i['ono'], f"¥{i['amt']:,.2f}", i['concl'], i['init'], i['rev'], 'ESC-03转派')
        for i in CONCLUDED if i['init']]
fill_sheet(ws, '级别不足转派记录（ESC-03，≥¥10,000须L3终审）',
           ['复核单号', '订单号', '金额', '结论', '初审人', '终审人', '动作'], rows,
           [13, 19, 11, 8, 8, 8, 14])
ws = wb.create_sheet('复核结论汇总')
rows = [(c, len(stat_concl[c]), f"¥{amt_by_concl[c]:,.2f}",
         pct1(len(stat_concl[c]), len(CONCLUDED)), pct1(amt_by_concl[c], amt_total))
        for c in CONCL_ORDER]
rows.append(('合计', len(CONCLUDED), f"¥{amt_total:,.2f}", '100.0%', '100.0%'))
fill_sheet(ws, '复核结论三档汇总（分母=已出结论41笔）',
           ['结论', '笔数', '涉及金额', '笔数占比', '金额占比'], rows, [8, 8, 13, 10, 10])
rows = [(u,) + tuple(stat_urg_concl[u][c] for c in CONCL_ORDER) + (len(stat_urg[u]),)
        for u in URG_ORDER]
rows.append(('合计',) + tuple(len(stat_concl[c]) for c in CONCL_ORDER) + (len(CONCLUDED),))
fill_sheet(ws, '结论×时限分级交叉', ['时限分级', '放行', '拦截', '观察', '小计'], rows,
           [10, 8, 8, 8, 8])
rows = [(c, stat_ch[c]['concl']['放行'], stat_ch[c]['concl']['拦截'],
         stat_ch[c]['concl']['观察'], stat_ch[c]['total'],
         stat_ch[c]['concluded']) for c in CH_NAME]
fill_sheet(ws, '结论×渠道分布', ['渠道', '放行', '拦截', '观察', '队列笔数', '已出结论'], rows,
           [11, 8, 8, 8, 10, 11])
ws = wb.create_sheet('超时升级与误判回滚判例')
fill_sheet(ws, '误判回滚判例（RB-01~04）',
           ['判例', '类型', '涉及复核单', '回滚原因', '处置结果'],
           [(r['id'], r['type'], '、'.join(r['items']), r['reason'], r['result']) for r in ROLLBACKS],
           [8, 18, 26, 90, 16])
kv_sheet(ws, '回滚统计口径', [
    ('误判回滚率', f'拦截结论被回滚笔数{len(block_rolled)}÷拦截总笔数{len(stat_concl["拦截"])}={rb_rate}%'),
    ('回滚范围', 'RB-01/RB-02/RB-03为拦截→放行回滚；RB-04为观察→放行到期处置，不计入拦截回滚率'),
    ('资金影响', 'RB-01平台承担运费¥86.00+手续费¥32.40；RB-02~04无额外资损'),
    ('改进动作', '误判回滚率>20%触发名单库季度复核与复核员判例培训'),
])
ws = wb.create_sheet('口径与数据说明')
kv_sheet(ws, '口径与数据说明', [
    ('队列窗口', QUEUE_WINDOW),
    ('数据快照', SNAPSHOT),
    ('分级口径', '紧急=评分≥85或金额≥¥8,000或F5命中；普通=65~84；延迟=<65'),
    ('SLA口径', '紧急2h/普通8h/延迟24h，自提交复核时间起算；待补件不计入时效'),
    ('结论口径', '放行/拦截/观察按R-01~03顺序判定；误判核实放行单独标注'),
    ('统计分母', '结论汇总分母=已出结论41笔（44笔-待补件3笔）；占比金额分母=已出结论金额合计'),
    ('回滚口径', '回滚判例以复核单号追溯，原始结论保留在队列清单，回滚结果见判例表'),
])
save(wb, DEL, '棉朵BloomBaby高风险交易复核工作底稿.xlsx')

# ============ stats.json ============
stats = OrderedDict([
    ('tid', TID), ('brand', BRAND), ('s2', S2), ('s3', S3),
    ('queue_window', QUEUE_WINDOW), ('snapshot', SNAPSHOT),
    ('queue', OrderedDict([
        ('total', N), ('concluded', len(CONCLUDED)), ('pending', len(PENDING)),
        ('pending_rids', [i['rid'] for i in PENDING]),
        ('urgency', OrderedDict((u, len(stat_urg[u])) for u in URG_ORDER)),
        ('conclusion', OrderedDict((c, len(stat_concl[c])) for c in CONCL_ORDER)),
        ('concl_amount_yuan', OrderedDict((c, amt_by_concl[c]) for c in CONCL_ORDER)),
        ('total_concluded_amount_yuan', amt_total),
        ('urg_concl', OrderedDict((u, OrderedDict((c, stat_urg_concl[u][c]) for c in CONCL_ORDER))
                                 for u in URG_ORDER)),
        ('by_channel', OrderedDict(
            (c, OrderedDict(total=stat_ch[c]['total'], concluded=stat_ch[c]['concluded'],
                            concl=OrderedDict((k, stat_ch[c]['concl'][k]) for k in CONCL_ORDER)))
            for c in CH_NAME)),
    ])),
    ('sla', OrderedDict([
        ('rules', OrderedDict((u[0], u[2]) for u in URG_RULES)),
        ('on_time', len(CONCLUDED) - len(overtime_items)),
        ('overtime', len(overtime_items)),
        ('on_time_rate_pct', on_time_rate),
        ('by_tier', OrderedDict(
            (u, OrderedDict(total=len(stat_urg[u]),
                            on_time=len([i for i in stat_urg[u] if not i['overtime']]),
                            overtime=len([i for i in stat_urg[u] if i['overtime']]),
                            on_time_rate_pct=pct1(len([i for i in stat_urg[u] if not i['overtime']]),
                                                  len(stat_urg[u]))))
            for u in URG_ORDER)),
        ('overtime_rids', [i['rid'] for i in overtime_items]),
    ])),
    ('escalation', OrderedDict([
        ('timeout_escalations', len(overtime_items)),
        ('authority_reroutes', len([i for i in CONCLUDED if i['init']])),
        ('total_records', len(esc_items)),
        ('reroute_detail', [OrderedDict(rid=i['rid'], ono=i['ono'], amt=i['amt'],
                                       init=i['init'], final=i['rev'])
                            for i in CONCLUDED if i['init']]),
    ])),
    ('rollback', OrderedDict([
        ('cases', [OrderedDict(id=r['id'], type=r['type'], items=r['items'], result=r['result'])
                   for r in ROLLBACKS]),
        ('block_conclusions', len(stat_concl['拦截'])),
        ('block_rolled_back', len(block_rolled)),
        ('rollback_rate_pct', rb_rate),
        ('observe_to_release', ['FR-202611-026']),
    ])),
    ('evidence', OrderedDict([
        ('components', [p[1] for p in EVIDENCE_PARTS]),
        ('complete', len([i for i in ITEMS if i['ev_n'] == 6])),
        ('incomplete', len(PENDING)),
        ('incomplete_detail', [OrderedDict(rid=i['rid'], ono=i['ono'], missing=i['miss'])
                               for i in PENDING]),
    ])),
    ('reviewers', OrderedDict(
        (k, OrderedDict(name=REVIEWERS[k]['name'], lvl=REVIEWERS[k]['lvl'],
                        cap=REVIEWERS[k]['cap'], load=rev_load.get(k, 0)))
        for k in REVIEWERS)),
    ('feature_stats', OrderedDict(
        (k, len([i for i in ITEMS if i['hits'][k]])) for k in FEATURE_RULES)),
    ('score_stats', OrderedDict([
        ('min', min(i['score'] for i in ITEMS)), ('max', max(i['score'] for i in ITEMS)),
        ('mean', round(sum(i['score'] for i in ITEMS) / N, 1)),
    ])),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done')
print('queue:', stats['queue']['total'], 'concluded:', stats['queue']['concluded'],
      'urgency:', stats['queue']['urgency'], 'conclusion:', stats['queue']['conclusion'])
print('sla on_time_rate:', on_time_rate, '% overtime:', len(overtime_items),
      'escalations:', len(esc_items))
print('rollback rate:', rb_rate, '% block_rolled:', len(block_rolled), '/',
      len(stat_concl['拦截']))
print('pending:', [i['rid'] for i in PENDING])
print('feature hits:', stats['feature_stats'])
