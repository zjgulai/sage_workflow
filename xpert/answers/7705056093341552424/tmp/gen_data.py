#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056093341552424 · 直播场控运营工作流/记录直播异常事件
场景：LIVE-TTUS-20251109-01（TikTok Shop US双11品牌自播，2025-11-09 20:00-22:30
UTC-5）直播中监控系统抓取的告警/事件流，按EX-01~EX-09归并分类定级，输出异常事件台账。
附件03复用任务2同场次已挂车配置（18个SKU配置价/可挂库存）。
产出：attachments 5份 + tmp/derived.json（归并后异常事件清单，引擎口径）
"""
import json, os, sys, random, datetime as dt
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave36_common as W
from openpyxl import Workbook

BASE = '/Users/pray/project/xpert/answers/7705056093341552424'
ATT = os.path.join(BASE, 'attachments'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(TMP, exist_ok=True)
random.seed(20251109)

T2 = '/Users/pray/project/xpert/answers/7705056070724816655/tmp/derived.json'
t2 = json.load(open(T2))
HUNG = {r['sku']: r for r in t2['results'] if r['hang'] == '是'}
CFG_PRICE = {s: r['show_price'] for s, r in HUNG.items()}
STK_CAP = {s: r['stock_cap'] for s, r in HUNG.items()}
HUNG_SKUS = sorted(HUNG.keys(), key=lambda s: HUNG[s]['seq'])

DTm = lambda s: dt.datetime.fromisoformat(s)

# ============================================================
# 原始事件流（约105条）：signal_type 决定 EX-02 分类
# 字段: (time, signal_type, sub_type, sku, 内容, 来源, 数值, 备注)
# ============================================================
EV = []
def add(tm, st, sub, sku, content, src, val, note=''):
    EV.append(dict(time=tm, sig=st, sub=sub, sku=sku or '', content=content,
                   src=src, val=val, note=note))

# ---------- 价格信号 price_display ----------
# 设计案例：BF-150 配置价$8.00，20:47-20:50 三次告警（+125%→P0，归并）
add('2025-11-09 20:47:12', 'price_display', '页面价偏离', 'BF-150',
    '商品卡显示价$18.00 vs 配置价$8.00，偏离+125.0%', '价格监控', '18.00/8.00')
add('2025-11-09 20:48:03', 'price_display', '页面价偏离', 'BF-150',
    '商品卡显示价$18.00持续，偏离+125.0%', '价格监控', '18.00/8.00')
add('2025-11-09 20:50:41', 'price_display', '页面价恢复', 'BF-150',
    '商品卡显示价恢复$8.00，偏离0%', '价格监控', '8.00/8.00')
# MP-60 配置$9.80 → $10.20 (+4.08%→P1)
add('2025-11-09 21:32:26', 'price_display', '页面价偏离', 'MP-60',
    '商品卡显示价$10.20 vs 配置价$9.80，偏离+4.1%', '价格监控', '10.20/9.80')
add('2025-11-09 21:35:02', 'price_display', '页面价恢复', 'MP-60',
    '商品卡显示价恢复$9.80，偏离0%', '价格监控', '9.80/9.80')
# TK-100 配置$22.40 → $21.39 (-4.5%→P1)
add('2025-11-09 21:58:44', 'price_display', '页面价偏离', 'TK-100',
    '商品卡显示价$21.39 vs 配置价$22.40，偏离-4.5%', '价格监控', '21.39/22.40')
add('2025-11-09 22:01:19', 'price_display', '页面价恢复', 'TK-100',
    '商品卡显示价恢复$22.40，偏离0%', '价格监控', '22.40/22.40')
# NB-DB01 小幅波动 →P2 归并
add('2025-11-09 20:15:33', 'price_display', '轻微波动', 'NB-DB01',
    '商品卡显示价$8.95 vs 配置价$8.90，偏离+0.6%', '价格监控', '8.95/8.90')
add('2025-11-09 20:18:47', 'price_display', '轻微波动', 'NB-DB01',
    '商品卡显示价$8.95，偏离+0.6%', '价格监控', '8.95/8.90')
add('2025-11-09 20:22:05', 'price_display', '价格恢复', 'NB-DB01',
    '商品卡显示价恢复$8.90', '价格监控', '8.90/8.90')
# 价格噪声：随机小幅波动（<2%→P2），时间戳限定20:00-22:28
_noise_skus = ['FW-80', 'BF-250' if 'BF-250' in CFG_PRICE else 'SC-250', 'PT-03',
               'CM-50', 'BS-300', 'SW-60', 'BS-4P', 'MP-60', 'SW-01', 'TP-02', 'BB-Rain']
_noise_skus = [s for s in _noise_skus if s in CFG_PRICE]
for i, sku in enumerate(_noise_skus):
    cfg = CFG_PRICE[sku]
    dev = random.uniform(0.3, 1.8) * random.choice([1, -1])
    shown = round(cfg * (1 + dev / 100), 2)
    hh = random.choice([20, 21, 22])
    mm = random.randint(0, 55) if hh < 22 else random.randint(0, 28)
    tm = f'2025-11-09 {hh:02d}:{mm:02d}:{random.randint(10,59):02d}'
    add(tm, 'price_display', '轻微波动', sku,
        f'商品卡显示价${shown:.2f} vs 配置价${cfg:.2f}，偏离{dev:+.1f}%',
        '价格监控', f'{shown:.2f}/{cfg:.2f}')
# 追加价格噪声（第二批）
for i, sku in enumerate(['NB-DB01', 'NB-DB02', 'BF-150', 'SC-250', 'CM-90', 'CS-200',
                         'TK-100', 'BB-1000']):
    if sku not in CFG_PRICE:
        continue
    cfg = CFG_PRICE[sku]
    dev = random.uniform(0.3, 1.8) * random.choice([1, -1])
    shown = round(cfg * (1 + dev / 100), 2)
    hh = random.choice([20, 21, 22])
    mm = random.randint(0, 55) if hh < 22 else random.randint(0, 28)
    tm = f'2025-11-09 {hh:02d}:{mm:02d}:{random.randint(10,59):02d}'
    add(tm, 'price_display', '轻微波动', sku,
        f'商品卡显示价${shown:.2f} vs 配置价${cfg:.2f}，偏离{dev:+.1f}%',
        '价格监控', f'{shown:.2f}/{cfg:.2f}')

# ---------- 库存信号 ----------
# SC-250 可售扣减至0后仍接单 → P0（2笔订单归并）
add('2025-11-09 21:14:37', 'stock_zero_order', '零库存接单', 'SC-250',
    '可售库存=0，仍产生订单#TTUS-21114（1件）', '库存监控', '可售0/订单1')
add('2025-11-09 21:19:52', 'stock_zero_order', '零库存接单', 'SC-250',
    '可售库存=0，仍产生订单#TTUS-21119（1件）', '库存监控', '可售0/订单1')
# TK-100 可售48<50 → P1
add('2025-11-09 21:40:08', 'stock_below_safety', '击穿安全库存', 'TK-100',
    '可售库存48件<安全库存50件', '库存监控', '可售48/阈值50')
# FW-80 可售49<50 → P1
add('2025-11-09 22:05:21', 'stock_below_safety', '击穿安全库存', 'FW-80',
    '可售库存49件<安全库存50件', '库存监控', '可售49/阈值50')
# BS-4P 可售47<50 → P1
add('2025-11-09 22:12:44', 'stock_below_safety', '击穿安全库存', 'BS-4P',
    '可售库存47件<安全库存50件', '库存监控', '可售47/阈值50')
# SW-60 扣减vs订单差异 → P1（附件04交叉验证）
add('2025-11-09 22:18:30', 'stock_mismatch', '扣减订单不符', 'SW-60',
    '直播期间库存扣减95件，关联有效订单85件，差异10.5%', '库存监控', '扣减95/订单85')

# ---------- 系统信号 ----------
add('2025-11-09 21:38:12', 'stream_status', '推流断流', '',
    '直播推流中断，21:38:12断开，21:40:59恢复，时长2分47秒', '推流监控', '167s')
add('2025-11-09 20:22:14', 'api_timeout', '接口超时', '',
    '商品链接组件API超时18s，自动重试恢复', '系统监控', '18s')
add('2025-11-09 22:24:51', 'api_timeout', '接口超时', '',
    '库存同步接口超时9s，自动恢复', '系统监控', '9s')
add('2025-11-09 21:05:33', 'link_check', '非配置SKU链接', 'BB-1100',
    '购物车检测到SKU BB-1100（双人折叠婴儿车）链接，该SKU不在本场配置清单', '链接巡检', 'BB-1100')

# ---------- 合规信号 host_phrase ----------
add('2025-11-09 20:15:26', 'host_phrase', '绝对化用语', 'BB-1000',
    '主播口播"这款婴儿车全网最安全，没有之一"', '合规语音检测', '绝对化用语')
add('2025-11-09 21:52:08', 'host_phrase', '医疗宣称', 'TP-02',
    '主播口播"和医院同款精准度，测温分秒不差"', '合规语音检测', '医疗宣称')
add('2025-11-09 22:10:47', 'host_phrase', '竞品贬损', '',
    '主播口播"别家那种车都是智商税，我们这个才是真材实料"', '合规语音检测', '竞品贬损')
add('2025-11-09 21:25:39', 'host_phrase', '站外引导', '',
    '主播口播"加我微信下单更便宜，私我发券"', '合规语音检测', '站外引导')

# ---------- 弹幕信号 danmaku_keyword ----------
# 负面集中：CM-90 异味/起球投诉 3条信号归并
add('2025-11-09 21:05:18', 'danmaku_keyword', '负面投诉', 'CM-90',
    '弹幕关键词"异味/起球"命中6条', '舆情监控', '6条')
add('2025-11-09 21:12:44', 'danmaku_keyword', '负面投诉', 'CM-90',
    '弹幕关键词"异味/起球/质量"命中8条', '舆情监控', '8条')
add('2025-11-09 21:19:03', 'danmaku_keyword', '负面投诉', 'CM-90',
    '弹幕关键词"异味/退货"命中5条', '舆情监控', '5条')
# 刷单特征：同话术刷屏
add('2025-11-09 21:45:22', 'danmaku_keyword', '刷单特征', 'TK-100',
    '同话术"已拍2单"刷屏15条，特征疑似脚本号', '舆情监控', '15条')
# 中性咨询/好评（不构成异常→不记录）
_neutral = [
    ('20:08:11', '价格咨询', 'BF-150', '弹幕"150ml和250ml怎么选"3条'),
    ('20:31:55', '好评', 'NB-DB01', '弹幕"回购了很多次"8条'),
    ('20:52:30', '求链接', 'SC-250', '弹幕"求吸管杯链接"5条'),
    ('21:02:14', '尺码咨询', 'CM-Winter' if 'CM-Winter' in CFG_PRICE else 'SW-01', '弹幕"睡衣尺码偏大吗"4条'),
    ('21:15:48', '好评', 'BB-1000', '弹幕"推着好轻"6条'),
    ('21:33:26', '价格咨询', 'CM-90', '弹幕"床垫能用几年"4条'),
    ('21:47:59', '求链接', 'TP-02', '弹幕"体温计链接呢"7条'),
    ('22:03:17', '好评', 'MP-60', '弹幕"隔尿真的行"5条'),
    ('22:14:36', '尺码咨询', 'CS-200', '弹幕"安全座椅多大宝宝用"3条'),
    ('22:21:08', '好评', 'TK-100', '弹幕"积木质量不错"4条'),
]
for hhmmss, sub, sku, content in _neutral:
    add(f'2025-11-09 {hhmmss}', 'danmaku_keyword', '中性/好评', sku, content, '舆情监控', '—')

# ---------- 物流信号 logistics_complaint ----------
# CM-90 发货延迟集中 3条信号归并
add('2025-11-09 22:00:14', 'logistics_complaint', '发货延迟', 'CM-90',
    '物流投诉"发货慢"4条', '客服工单池', '4条')
add('2025-11-09 22:08:37', 'logistics_complaint', '发货延迟', 'CM-90',
    '物流投诉"还没发货"3条', '客服工单池', '3条')
add('2025-11-09 22:15:52', 'logistics_complaint', '发货延迟', 'CM-90',
    '物流投诉"催发货"4条', '客服工单池', '4条')
# 零散物流投诉（各自独立P2）
add('2025-11-09 21:30:19', 'logistics_complaint', '派送延误', 'SW-01',
    '物流投诉"派送延误"1条', '客服工单池', '1条')
add('2025-11-09 20:40:26', 'logistics_complaint', '运输破损', 'MP-60',
    '物流投诉"包装破损"2条', '客服工单池', '2条')
add('2025-11-09 21:57:41', 'logistics_complaint', '派送延误', 'PT-03',
    '物流投诉"派送延误"1条', '客服工单池', '1条')
# 物流噪声：更多零散投诉（时间戳限定20:00-22:28）
for i, (sku, n) in enumerate([('BF-150', 1), ('NB-DB02', 2), ('HT-01' if 'HT-01' in CFG_PRICE else 'CM-50', 1),
                              ('TK-100', 1), ('BS-300', 2), ('SC-250', 1), ('BB-Rain', 1)]):
    hh = random.choice([20, 21, 22])
    mm = random.randint(0, 55) if hh < 22 else random.randint(0, 28)
    add(f'2025-11-09 {hh:02d}:{mm:02d}:{random.randint(10,59):02d}',
        'logistics_complaint', '零散投诉', sku, f'物流投诉"咨询/轻微延误"{n}条', '客服工单池', f'{n}条')

# 弹幕中性咨询/好评补充噪声（不构成异常→不记录）
_extra_neutral = [
    ('20:12:44', '好评', 'CM-50', '弹幕"护臀膏救命"6条'),
    ('20:25:31', '价格咨询', 'TK-100', '弹幕"积木几岁能玩"4条'),
    ('20:44:19', '求链接', 'BS-4P', '弹幕"床品链接"5条'),
    ('21:01:52', '好评', 'SW-60', '弹幕"感统球孩子喜欢"7条'),
    ('21:18:27', '尺码咨询', 'NB-Pull' if 'NB-Pull' in CFG_PRICE else 'NB-DB02', '弹幕"拉拉裤码数"3条'),
    ('21:36:14', '价格咨询', 'BB-Rain', '弹幕"雨罩通用吗"4条'),
    ('21:58:46', '好评', 'PT-03', '弹幕"水壶保温久"5条'),
    ('22:08:33', '求链接', 'CM-90', '弹幕"床垫链接呢"6条'),
    ('22:19:57', '尺码咨询', 'MP-60', '弹幕"床笠尺寸"3条'),
    ('22:26:41', '好评', 'BF-150', '弹幕"奶瓶不胀气"8条'),
]
for hhmmss, sub, sku, content in _extra_neutral:
    add(f'2025-11-09 {hhmmss}', 'danmaku_keyword', '中性/好评', sku, content, '舆情监控', '—')
# 物流噪声补充
for i, (sku, n) in enumerate([('NB-DB01', 1), ('FW-80', 2), ('TK-100', 1), ('SW-60', 1),
                              ('PT-03', 1), ('CM-50', 1)]):
    hh = random.choice([20, 21, 22])
    mm = random.randint(0, 55) if hh < 22 else random.randint(0, 28)
    add(f'2025-11-09 {hh:02d}:{mm:02d}:{random.randint(10,59):02d}',
        'logistics_complaint', '零散投诉', sku, f'物流投诉"咨询/轻微延误"{n}条', '客服工单池', f'{n}条')
# 系统噪声：更多自动恢复告警
add('2025-11-09 20:35:18', 'api_timeout', '接口超时', '', '弹幕组件心跳超时11s，自动恢复', '系统监控', '11s')
add('2025-11-09 21:15:44', 'api_timeout', '接口超时', '', '订单回调接口超时6s，自动恢复', '系统监控', '6s')

# ---------- 订单模式 order_pattern ----------
add('2025-11-09 22:21:33', 'order_pattern', '同用户连拍', 'TK-100',
    '同一用户5分钟内连拍5单TK-100（同收货地址）', '订单监控', '5单')

# ============================================================
# EX-02 分类映射 / EX-03 严重度 / EX-01 归并 引擎
# ============================================================
CLASS_MAP = {
    'price_display': '价格异常', 'stock_zero_order': '库存异常',
    'stock_below_safety': '库存异常', 'stock_mismatch': '库存异常',
    'order_pattern': '舆情风险',
    'stream_status': '系统故障', 'link_check': '系统故障', 'api_timeout': '系统故障',
    'host_phrase': '合规违规',
    'logistics_complaint': '物流异常',
}
# danmaku_keyword 特殊：负面投诉/刷单特征→舆情风险；中性/好评→不记录
DROP_SUB = {'中性/好评'}


def price_dev(val):
    """val='shown/cfg' → 偏离百分比（带符号）"""
    try:
        a, b = val.split('/')
        return (float(a) - float(b)) / float(b) * 100
    except Exception:
        return 0.0


def classify(ev):
    """返回 (ex_class, severity, sku_key, title, desc, impact, action, report_to) 或 None(不记录)"""
    st, sub, sku = ev['sig'], ev['sub'], ev['sku']
    # 弹幕中性/好评不记录
    if st == 'danmaku_keyword' and sub in DROP_SUB:
        return None
    ex_class = '舆情风险' if st == 'danmaku_keyword' else CLASS_MAP[st]
    sev = 'P2'; title = ''; desc = ev['content']; impact = ''; action = ''; report = '班后汇总'

    if st == 'price_display':
        dev = abs(price_dev(ev['val']))
        is_recovery = ('恢复' in sub) or ('恢复' in ev['content'])
        if is_recovery:
            # 恢复信号：P2，标记 recovery，归并时计入次数但不抬级
            sev = 'P2'; title = '价格恢复信号'
            impact = '显示价恢复配置价'; action = '—'; report = '班后汇总'
            return dict(ex_class=ex_class, severity=sev, sku=sku or '全场',
                        sig=st, sub=sub, time=ev['time'], title=title, desc=desc,
                        impact=impact, action=action, report=report,
                        count=1, first=ev['time'], last=ev['time'], recovery=True)
        if dev >= 5:
            sev = 'P0'
        elif dev >= 2:
            sev = 'P1'
        title = f'商品卡价格偏离{dev:.1f}%'
        impact = '展示异常，成交价未受影响' if dev < 5 else '高价/低价误导展示，须核查成交'
        action = '立即核查改价来源并恢复配置价；截图留证'
        report = '场控主管+运营经理' if sev == 'P0' else '场控主管'
    elif st == 'stock_zero_order':
        sev = 'P0'; title = '可售库存为0仍产生订单（超卖）'
        # val='可售0/订单N'，提取订单件数供归并求和
        try:
            ord_n = int(ev['val'].split('订单')[-1].rstrip('件'))
        except Exception:
            ord_n = 1
        impact = f'超卖订单{ord_n}件'
        action = '立即下架该SKU链接+暂停讲解+核查超卖订单履约方案'
        report = '场控主管+运营经理'
        return dict(ex_class=ex_class, severity=sev, sku=sku or '全场',
                    sig=st, sub=sub, time=ev['time'], title=title, desc=desc,
                    impact=impact, action=action, report=report,
                    count=1, first=ev['time'], last=ev['time'], ord_n=ord_n)
    elif st == 'stock_below_safety':
        sev = 'P1'; title = '可售库存击穿安全库存'
        impact = ev['val']
        action = '预警商品中心，评估是否提前下架或限量'
        report = '场控主管'
    elif st == 'stock_mismatch':
        sev = 'P1'; title = '库存扣减与有效订单量不符'
        impact = ev['val']
        action = '核查漏记/重复扣减，按差异调整可售库存'
        report = '场控主管'
    elif st == 'order_pattern':
        sev = 'P2'; title = '同用户短时连拍（疑似刷单/黄牛）'
        impact = ev['val']
        action = '记录观察，报备风控组复核'
        report = '班后汇总'
    elif st == 'stream_status':
        # 解析时长
        import re
        m = re.search(r'(\d+)分(\d+)秒', ev['content'])
        secs = int(m.group(1)) * 60 + int(m.group(2)) if m else 0
        sev = 'P0' if secs > 120 else 'P1'
        title = f'直播推流断流{secs}s'
        impact = f'断流{secs}秒，直播间在线受损'
        action = '切换备用推流+弹窗告知观众+复盘断流原因'
        report = '场控主管+运营经理' if sev == 'P0' else '场控主管'
    elif st == 'api_timeout':
        sev = 'P2'; title = '系统接口超时（自动恢复）'
        impact = ev['val']
        action = '观察日志，未恢复则升级'
        report = '班后汇总'
    elif st == 'link_check':
        sev = 'P1'; title = '购物车出现非配置SKU链接'
        impact = f"SKU {sku} 不在本场配置清单"
        action = '立即下架该链接并核查挂车操作来源'
        report = '场控主管'
    elif st == 'host_phrase':
        t = sub
        if t == '站外引导':
            sev = 'P0'; title = '主播站外引导交易（合规红线）'
            impact = '违规引流，平台处罚风险'
            action = '即时口播纠正+回放标记+报备合规组'
            report = '场控主管+运营经理'
        elif t in ('绝对化用语', '医疗宣称'):
            sev = 'P1'; title = f'主播{t}（合规违规）'
            impact = '话术违规，平台违规判定风险'
            action = '口播纠正+话术回放标记+合规组备案'
            report = '场控主管'
        else:  # 竞品贬损
            sev = 'P2'; title = '主播竞品贬损话术'
            impact = '轻度违规，观察后续'
            action = '记录备案，提示主播避免'
            report = '班后汇总'
    elif st == 'danmaku_keyword':
        sev = 'P2'; title = '弹幕疑似刷单特征'
        impact = ev['val']
        action = '记录观察，报备风控组'
        report = '班后汇总'
    elif st == 'logistics_complaint':
        # 条数<5→P2；≥5→P1（归并后由聚合判定——这里先按单条信号给P2，聚合时升级）
        sev = 'P2'; title = '物流投诉'
        impact = ev['val']
        action = '客服安抚+延迟补偿评估'
        report = '班后汇总'
    return dict(ex_class=ex_class, severity=sev, sku=sku or '全场',
                sig=st, sub=sub, time=ev['time'], title=title, desc=desc,
                impact=impact, action=action, report=report,
                count=1, first=ev['time'], last=ev['time'])


# 物流投诉聚合升级：同SKU+30min内投诉条数合计≥5→P1
# danmaku负面投诉：同SKU+30min内条数合计≥10→P1
# price_display 恢复信号并入同SKU最近一次偏离事件（不单独成事件）

def aggregate(cands):
    """EX-01 归并：同(ex_class,sku)相邻事件≤30min合并；物流/负面弹幕按累计条数定级"""
    # 先处理弹幕负面与物流投诉的累计条数升级
    cands = sorted(cands, key=lambda c: c['time'])
    # 提取条数
    def cnt_of(c):
        v = c['impact']
        import re
        m = re.search(r'split' if False else r'(\d+)\s*条', v)
        return int(m.group(1)) if m else 1
    # 按(签名)分组合并
    merged = []
    for c in cands:
        c['_nonrec'] = 0 if c.get('recovery') else 1
        # 归并键：分类+SKU+信号类型+归一化子类（断流与接口超时虽同属系统故障
        # 但不同信号类型不并）。
        # 口径（DOCUMENTED歧义切换→备选解读）：EX-01"同一信号类型（价格偏离与
        # 恢复同组）"按字面执行——price_display分"偏离/恢复"与"轻微波动"两组，
        # 轻微波动不并入偏离/恢复组（MP-60 EVT-018自列一条）。
        if c['sig'] == 'price_display':
            norm_sub = '轻微波动' if c['sub'] == '轻微波动' else '价格偏离'
        else:
            norm_sub = c['sub']
        key = (c['ex_class'], c['sku'], c['sig'], norm_sub)
        # 找30min内同key的最后一个merged
        target = None
        for m in reversed(merged):
            if (m['ex_class'], m['sku'], m['sig'], m.get('_norm_sub')) == key:
                dt_gap = (DTm(c['time']) - DTm(m['last'])).total_seconds()
                if dt_gap <= 1800:
                    target = m
                break  # merged按时间序，同key更早的已超窗
        # 恢复信号兜底：恢复不单独成事件（EX-02a）；同SKU偏离/恢复组缺失时
        # 并入30min内最近的同SKU价格事件（如NB-DB01价格恢复并入轻微波动组）
        if target is None and c.get('recovery') and c['sig'] == 'price_display':
            best = None; best_gap = None
            for m in reversed(merged):
                if (m['ex_class'] == c['ex_class'] and m['sku'] == c['sku']
                        and m['sig'] == c['sig']):
                    dt_gap = (DTm(c['time']) - DTm(m['last'])).total_seconds()
                    if 0 <= dt_gap <= 1800 and (best_gap is None or dt_gap < best_gap):
                        best = m; best_gap = dt_gap
            target = best
        if target is None:
            c['_norm_sub'] = norm_sub
            merged.append(c)
        else:
            target['count'] += c['count']
            target['last'] = c['time']
            # 严重度取高；同级时非恢复信号优先作展示字段
            order = {'P0': 0, 'P1': 1, 'P2': 2}
            replace = False
            if order[c['severity']] < order[target['severity']]:
                replace = True
            elif (order[c['severity']] == order[target['severity']]
                  and target.get('recovery') and not c.get('recovery')):
                replace = True
            if replace:
                target['severity'] = c['severity']
                target['title'] = c['title']
                target['impact'] = c['impact']
                target['action'] = c['action']
                target['report'] = c['report']
                target['recovery'] = c.get('recovery', False)
            # 超卖订单件数求和
            if c['sig'] == 'stock_zero_order':
                target['ord_n'] = target.get('ord_n', 1) + c.get('ord_n', 1)
                target['impact'] = f"超卖订单{target['ord_n']}件"
            # 累计条数（物流/弹幕）
            target['_cnt'] = target.get('_cnt', cnt_of(target)) + cnt_of(c)
            target['_nonrec'] = target.get('_nonrec', 1) + c.get('_nonrec', 1)
    # 物流投诉/负面弹幕累计≥5/≥10条→P1
    for m in merged:
        if m['sig'] in ('logistics_complaint',) and m.get('_cnt', 0) >= 5:
            if m['severity'] == 'P2':
                m['severity'] = 'P1'; m['report'] = '场控主管'
                m['title'] = '物流投诉集中（发货/派送延误）'
                m['action'] = '客服批量安抚+评估延迟补偿券'
        if m['sig'] == 'danmaku_keyword' and m['sub'] == '负面投诉' and m.get('_cnt', 0) >= 10:
            if m['severity'] == 'P2':
                m['severity'] = 'P1'; m['report'] = '场控主管'
                m['title'] = '负面弹幕集中（质量/售后舆情）'
                m['impact'] = f"累计{m['_cnt']}条负面关键词"
                m['action'] = '舆情监控加密+客服安抚话术+数据报备运营'
        # 物流投诉P1升级时同步影响数
        if m['sig'] == 'logistics_complaint' and m['severity'] == 'P1':
            m['impact'] = f"累计{m.get('_cnt', 0)}条物流投诉"
    # 剔除仅含恢复信号的事件（EX-02a：恢复信号不单独成事件）
    merged = [m for m in merged if m.get('_nonrec', 1) > 0]
    return merged


def main():
    # 分类（恢复信号由classify标记recovery，归并时计入次数不单独展示）
    cands = []
    dropped = 0
    for ev in EV:
        c = classify(ev)
        if c is None:
            dropped += 1
        else:
            cands.append(c)
    merged = aggregate(cands)
    # 按时间排序编号
    merged.sort(key=lambda c: c['time'])
    for i, m in enumerate(merged, 1):
        m['event_no'] = f'EX-{i:02d}'
    # 影响订单数/金额补充：stock_zero_order 已有；其他给—
    # P0 证据编号
    p0n = 0
    for m in merged:
        if m['severity'] == 'P0':
            p0n += 1
            m['evidence'] = f'EVD-20251109-{p0n:02d}'
        else:
            m['evidence'] = '—'

    sev_n = {'P0': 0, 'P1': 0, 'P2': 0}
    cls_n = {}
    for m in merged:
        sev_n[m['severity']] += 1
        cls_n[m['ex_class']] = cls_n.get(m['ex_class'], 0) + 1

    # ============ 附件01 直播实时监控事件流 ============
    wb = Workbook(); ws = wb.active; ws.title = '事件流'
    rows = [[f'EVT-{i+1:03d}', e['time'], e['sig'], e['sub'], e['sku'] or '全场',
             e['content'], e['src'], e['val'], e['note']] for i, e in enumerate(EV)]
    W.style_sheet(ws,
                  ['事件ID', '时间戳(UTC-5)', '信号大类', '信号类型', '关联SKU',
                   '事件内容', '来源系统', '关键数值', '备注'],
                  rows, [10, 20, 14, 14, 10, 56, 12, 14, 10],
                  '棉朵BloomBaby · 直播实时监控事件流（LIVE-TTUS-20251109-01，2025-11-09 20:00-22:30）',
                  notes=['本表为监控系统抓取的告警/信号流，含正常波动与异常信号；'
                         '弹幕中性咨询/好评类信号不构成异常事件（EX-02）；'
                         '价格"恢复"信号用于标记偏离结束，并入同SKU偏离事件。',
                         '时间戳为美东时间(UTC-5)；SKU列"全场"表示场次级事件。'],
                  freeze=4)
    wb.save(os.path.join(ATT, '附件01_直播实时监控事件流.xlsx'))

    # ============ 附件02 异常分类与上报规则 ============
    wb = Workbook(); ws = wb.active; ws.title = '异常规则'
    W.style_sheet(ws, ['规则编号', '规则名称', '判定口径', '动作/后果'], [
        ['EX-01', '事件归并', '同一SKU(或全场)+同一异常分类+同一信号类型（价格偏离与恢复同组），首末事件间隔≤30min合并为1条，记录发生次数/首末时间/累计影响；间隔>30min或信号类型不同分列',
         '台账按归并后事件计数'],
        ['EX-02', '异常分类', 'price_display→价格异常；stock_zero_order/stock_below_safety/stock_mismatch→库存异常；stream_status/link_check/api_timeout→系统故障；host_phrase→合规违规；danmaku_keyword负面/刷单与order_pattern连拍→舆情风险；logistics_complaint→物流异常',
         '六类：价格异常/库存异常/合规违规/系统故障/舆情风险/物流异常'],
        ['EX-02a', '非异常剔除', '弹幕中性咨询/好评类信号、价格恢复信号不单独成事件',
         '不进入异常台账'],
        ['EX-03', '严重度P0', '断流>120s；价格偏离>5%；可售≤0仍接单；站外引导话术',
         '立即处理，15min内响应'],
        ['EX-03', '严重度P1', '价格偏离2%~5%；可售<安全库存50；扣减与订单差异>10%；断流≤120s；绝对化/医疗宣称话术；负面弹幕≥10条/30min；物流投诉≥5条/30min；非配置SKU链接',
         '30min内处理'],
        ['EX-03', '严重度P2', '其余：价格偏离<2%；自动恢复告警<30s；竞品贬损话术；刷单特征；物流投诉<5条',
         '记录观察，班后汇总'],
        ['EX-04', '上报路径', 'P0→场控主管+运营经理即时（电话+系统双通道）；P1→场控主管；P2→班后汇总',
         '台账记录上报对象'],
        ['EX-05', '价格异常判定', '页面价与配置价偏离=|页面价-配置价|/配置价；>5%→P0，2%~5%→P1，<2%→P2；恢复信号并入原事件',
         '配置价以附件03为准'],
        ['EX-06', '库存异常判定', '可售≤0且产生订单→P0；可售<50→P1；扣减量与有效订单量差异>10%→P1',
         '可售口径=配置可挂库存-已扣减'],
        ['EX-07', '合规违规判定', '站外引导→P0；绝对化用语/医疗宣称→P1；竞品贬损→P2；弹幕刷单特征（同话术≥10条）→P2报备',
         '合规组备案'],
        ['EX-08', '记录要素', '每事件须含：时间/分类/严重度/SKU/事件描述/影响(订单数·金额USD)/处置动作/上报对象/证据编号',
         'P0事件证据编号必填'],
        ['EX-09', '台账时限', '直播结束后1h内（23:30前）提交场控系统；P0事件附截图证据编号',
         '逾期视为场控失职'],
    ], [10, 16, 80, 30],
        '棉朵BloomBaby · 直播异常事件分类与上报规则（EX-2025-11版）',
        notes=['配置价与可挂库存以附件03本场已挂车配置为准；'
               '物流投诉/负面弹幕按30min窗口累计条数定级；'
               '同一SKU同一分类30min内多次信号合并为1条事件。'],
        freeze=4)
    wb.save(os.path.join(ATT, '附件02_直播异常事件分类与上报规则.xlsx'))

    # ============ 附件03 场次信息与已挂车配置 ============
    wb = Workbook(); ws = wb.active; ws.title = '场次信息'
    W.style_sheet(ws, ['项目', '内容'], [
        ['场次编号', 'LIVE-TTUS-20251109-01'],
        ['平台/站点', 'TikTok Shop US（USD）'],
        ['直播时段', '2025-11-09 20:00-22:30（UTC-5 美东）'],
        ['挂车SKU数', '18个（配置完成18:52，见配置表）'],
        ['履约仓', '美西仓WH-US'],
        ['安全库存', '50件/ SKU（LK-03口径）'],
        ['监控覆盖', '价格/库存/系统/弹幕/订单/物流/合规语音 七类信号'],
    ], [14, 70], '棉朵BloomBaby · 直播场次卡（异常事件记录用）', freeze=4)
    ws2 = wb.create_sheet('已挂车配置')
    cfg_rows = [[HUNG[s]['cart_seq'], s, W.SKU_NAME.get(s, ''), CFG_PRICE[s],
                 STK_CAP[s]] for s in HUNG_SKUS]
    W.style_sheet(ws2, ['购物车位序', 'SKU编码', '商品名称', '配置价(USD)', '配置可挂库存(件)'],
                  cfg_rows, [10, 10, 22, 12, 16],
                  '本场已挂车SKU配置（价格异常判定基准=配置价；库存异常判定基准=可挂库存）',
                  notes=['配置价为直播展示价；可挂库存=min(计划,可售-50)；'
                         '购物车出现配置清单外SKU即判非配置链接（EX-03 P1）。'],
                  freeze=4)
    wb.save(os.path.join(ATT, '附件03_场次信息与已挂车配置.xlsx'))

    # ============ 附件04 库存实时扣减流水 ============
    wb = Workbook(); ws = wb.active; ws.title = '扣减流水'
    # 生成扣减流水：SC-250到0后仍扣2笔；SW-60扣减95vs订单85；其他正常
    ded = []
    n = 0
    plan = [('SC-250', 250, [('21:05', 30), ('21:12', 220), ('21:14', 1), ('21:19', 1)]),
            ('SW-60', 200, [('20:30', 40), ('21:10', 35), ('21:50', 20)]),  # 合计95
            ('TK-100', 220, [('20:20', 60), ('21:00', 55), ('21:40', 57)]),  # 剩48
            ('FW-80', 400, [('20:15', 120), ('21:20', 130), ('22:05', 101)]),  # 剩49
            ('BS-4P', 160, [('20:40', 50), ('21:30', 40), ('22:12', 23)]),   # 剩47
            ('NB-DB01', 400, [('20:10', 80), ('21:00', 90), ('22:00', 110)]),
            ('CM-90', 90, [('20:25', 15), ('21:15', 20), ('22:00', 25)]),
            ('BB-1000', 80, [('20:35', 10), ('21:25', 12)]),
            ('BF-150', 300, [('20:12', 60), ('21:08', 70), ('21:55', 80)]),
            ('MP-60', 260, [('20:45', 70), ('21:35', 60), ('22:10', 50)]),
            ('PT-03', 120, [('21:00', 30), ('22:05', 25)]),
            ('CM-50', 300, [('20:50', 80), ('21:40', 90)]),
            ('BS-300', 280, [('20:55', 75), ('21:45', 85)]),
            ('SW-01', 140, [('21:10', 40), ('22:00', 35)]),
            ('TP-02', 130, [('21:20', 45), ('22:10', 40)]),
            ('BB-Rain', 696, [('20:30', 100), ('21:30', 150), ('22:15', 200)]),
            ('CS-200', 60, [('20:40', 12), ('21:35', 15)]),
            ('NB-DB02', 350, [('20:20', 90), ('21:10', 100), ('22:05', 80)])]
    for sku, cap, segs in plan:
        cum = cap
        for hhmm, d in segs:
            cum -= d
            n += 1
            ord_n = d
            note = ''
            if sku == 'SC-250' and cum <= 0:
                note = '可售已为0，仍发生扣减（超卖）'
            if sku == 'SW-60' and hhmm == '21:50':
                note = '本时段扣减20件，关联订单15件，累计差异待核'
            ded.append([f'DED-{n:03d}', f'2025-11-09 {hhmm}:00', sku, d, cum, ord_n, note])
    W.style_sheet(wb.active if False else wb['扣减流水'],
                  ['扣减单号', '时间(UTC-5)', 'SKU编码', '扣减件数', '扣减后可售(件)',
                   '关联订单件数', '备注'],
                  ded, [10, 18, 10, 10, 15, 12, 34],
                  '棉朵BloomBaby · 直播期间库存实时扣减流水（LIVE-TTUS-20251109-01）',
                  notes=['可售=配置可挂库存-累计扣减；SC-250于21:12扣减后可售为0，'
                         '21:14/21:19仍各扣减1件（对应超卖订单）；'
                         'SW-60累计扣减95件vs关联订单85件，差异10.5%（EX-06库存异常P1）。'],
                  freeze=4)
    wb.save(os.path.join(ATT, '附件04_库存实时扣减流水.xlsx'))

    # ============ 附件05 历史异常案例库 ============
    wb = Workbook(); ws = wb.active; ws.title = '历史案例'
    W.style_sheet(ws, ['案例编号', '日期', '场次', '异常类型', '严重度', '处置', '经验'], [
        ['EXC-202510-01', '2025-10-26', 'TTUS秋季场', '价格显示异常(+30%)', 'P0', '5min恢复配置价，核查改价脚本', '价格监控须秒级告警'],
        ['EXC-202510-02', '2025-10-26', 'TTUS秋季场', '断流45s', 'P1', '备用推流切换', '<120s按P1处理'],
        ['EXC-202511-01', '2025-11-02', 'TTUS双11预热', '非配置SKU误挂', 'P1', '下架+核查场控操作', '挂车前二次核对清单'],
        ['EXC-202511-02', '2025-11-02', 'TTUS双11预热', '负面弹幕集中(质量)', 'P1', '客服安抚+补偿券', '≥10条/30min即升级舆情'],
        ['EXC-202510-03', '2025-10-20', 'TTUK场', '主播绝对化用语', 'P1', '口播纠正+合规备案', '语音检测实时标记'],
    ], [12, 11, 16, 26, 8, 30, 30],
        '棉朵BloomBaby · 历史直播异常案例库（判定口径不变，案例仅供类比）',
        freeze=4)
    wb.save(os.path.join(ATT, '附件05_历史异常案例库.xlsx'))

    # ============ derived.json ============
    derived = dict(
        scene='LIVE-TTUS-20251109-01', window='2025-11-09 20:00-22:30 UTC-5',
        raw_events=len(EV), dropped_noise=dropped,
        merged_n=len(merged),
        sev_counts=sev_n, class_counts=cls_n,
        events=[{k: m.get(k, '') for k in ['event_no', 'time', 'first', 'last', 'ex_class',
                                          'severity', 'sku', 'title', 'desc', 'impact',
                                          'count', 'action', 'report', 'evidence', 'sig', 'sub']}
                for m in merged])
    json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'),
              ensure_ascii=False, indent=1, default=str)
    print('raw:', len(EV), 'dropped:', dropped, 'merged:', len(merged),
          'sev:', sev_n, 'cls:', cls_n)
    for m in merged:
        print(' ', m['event_no'], m['time'], m['ex_class'], m['severity'], m['sku'],
              m['title'], '×' + str(m['count']))


if __name__ == '__main__':
    main()
