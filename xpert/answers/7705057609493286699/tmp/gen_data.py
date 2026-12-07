#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057609493286699 · 客户咨询处理工作流/升级复杂客户问题
场景：2025-11-05 10:00(UTC+8)快照，客服队列72笔待处理工单，按ES-01~ES-09
升级规则判定升级级别/路由队列/优先级/复核标记。
产出：attachments 5份 + tmp/derived.json（含逐票判定结果，引擎口径）
"""
import json, os, random, datetime as dt
import sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave36_common as W
from openpyxl import Workbook

BASE = '/Users/pray/project/xpert/answers/7705057609493286699'
ATT = os.path.join(BASE, 'attachments'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(TMP, exist_ok=True)
random.seed(20251105)

SNAP = '2025-11-05 10:00'

# ============================================================
# 规则引擎（与附件02 ES-01~ES-09 一一对应，引擎即 golden 依据）
# ============================================================
TICKET_CATS = ['物流时效', '物流破损丢件', '订单查询', '退换货退款', '商品质量',
               '商品咨询', '账号与支付', '优惠促销', '安全投诉', '渠道纠纷']
BIG_ITEM_CATS = {'商品质量', '安全投诉'}


def evaluate(t):
    """返回 dict(hit_rules, escalate, level, queue, priority, finance_review,
    repeat_flag, sla_flag, vip_flag, resp_limit_min)"""
    hits = []
    # U1 金额升级
    if t['amt_usd'] >= 400:
        hits.append('ES-01')
    # U2 大件+质量/安全
    if t['is_big'] == '是' and t['cat'] in BIG_ITEM_CATS:
        hits.append('ES-02')
    # U3 重复投诉
    if t['tickets_30d'] >= 3:
        hits.append('ES-03')
    # U4 SLA紧急
    if t['sla_left_h'] < 2:
        hits.append('ES-04')
    # U5 人身伤害/召回
    if t['injury_recall'] == '是':
        hits.append('ES-05')
    # U6 渠道纠纷
    if t['cat'] == '渠道纠纷':
        hits.append('ES-06')
    # U7 财务复核（不触发升级）
    fin = t['cat'] == '退换货退款' and t.get('refund_pct', 0) > 80
    if fin:
        hits.append('ES-07')
    # U8 情绪+1（不触发升级）
    emo_up = t['emotion'] >= 4
    if emo_up:
        hits.append('ES-08')
    # U9 VIP通道（不触发升级）
    vip = t['vip'] in ('VIP', '黑名单关注')
    if vip:
        hits.append('ES-09')

    escalate = bool({'ES-01', 'ES-02', 'ES-03', 'ES-04', 'ES-05', 'ES-06'} & set(hits))
    # 级别：L3 > L2
    if 'ES-05' in hits or 'ES-02' in hits:
        level = 'L3'
    elif escalate:
        level = 'L2'
    else:
        level = 'L1'
    # 队列：命中即定（优先级序 ES-05>ES-02>ES-06>ES-01/03/04）
    if 'ES-05' in hits:
        queue = '质检法务联合组'
    elif 'ES-02' in hits:
        queue = '质检专家组'
    elif 'ES-06' in hits:
        queue = '支付争议专员组'
    elif vip:
        queue = 'VIP专员组'
    elif escalate:
        queue = '售后专家组'
    else:
        queue = '一线客服池'
    # 优先级（仅升级工单；VIP/情绪+1）
    if not escalate:
        priority = '—'
        resp = '—'
    else:
        p = 2
        if 'ES-05' in hits or t['sla_left_h'] < 1:
            p = 0
        elif 'ES-02' in hits or t['sla_left_h'] < 2 or t['amt_usd'] >= 800:
            p = 1
        if emo_up:
            p = max(0, p - 1)
        if vip:
            p = max(0, p - 1)
        priority = f'P{p}'
        resp = {0: 15, 1: 30, 2: 60}[p]
    return dict(hit_rules='+'.join(hits) if hits else '—',
                escalate='是' if escalate else '否', level=level, queue=queue,
                priority=priority, resp_limit_min=resp,
                finance_review='是' if fin else '否',
                repeat_flag='是' if 'ES-03' in hits else '否',
                sla_flag='是' if 'ES-04' in hits else '否',
                vip_flag='是' if vip else '否',
                emo_up='是' if emo_up else '否')


# ============================================================
# 附件01 工单队列：72笔（设计案例 + 背景噪声）
# ============================================================
CHS = ['AMZ-US', 'AMZ-DE', 'AMZ-UK', 'TT-US', 'TT-UK', 'ML-MX', 'SF-US', 'SF-EU']
SKUS = list(W.SKU.keys())
VIP_POOL = ['VIP', 'VIP', '黑名单关注', '普通', '普通', '普通', '普通', '普通']

DESCS = {
    '物流时效': ['包裹超出承诺时效未送达', '物流显示滞留无更新', '派送延迟两次未收到'],
    '物流破损丢件': ['收到商品外包装破损', '包裹显示签收但未收到货', '运输途中包装严重挤压'],
    '订单查询': ['查询订单物流状态', '修改收货地址请求', '查询订单是否发货'],
    '退换货退款': ['申请退货退款', '收到商品与描述不符要求退换', '申请仅退款补偿'],
    '商品质量': ['婴儿车轮子异响无法推行', '奶瓶盖密封圈渗漏', '床垫表面起球影响使用'],
    '商品咨询': ['咨询纸尿裤尺码如何选择', '询问辅食机食谱下载', '咨询洗发水是否含硅油'],
    '账号与支付': ['支付重复扣款咨询', '账号无法登录要求协助', '优惠券未到账咨询'],
    '优惠促销': ['双11满减活动规则咨询', '直播间优惠券使用问题', '价格保护申请'],
    '安全投诉': ['婴儿车安全带卡扣疑似松动', '提篮底座支架疑似变形', '体温计读数异常担心安全'],
    '渠道纠纷': ['收到Amazon A-to-Z索赔通知', '发起TikTok平台纠纷', 'MercadoLibre买家打开纠纷'],
}

# 显式设计案例：覆盖全部规则命中与组合 (cat, amt, sku, vip, t30, sla, emo, refund_pct, injury, desc_key)
CASES = [
    # --- ES-05 人身伤害/召回 → L3质检法务联合组 P0 ---
    ('安全投诉', 389.0, 'BB-1000', '普通', 1, 5.5, 5, 0, '是', '婴儿车安全带卡扣疑似松动', 'AMZ-US'),
    ('安全投诉', 156.0, 'CS-200', '普通', 2, 4.0, 4, 0, '是', '提篮底座支架疑似变形', 'TT-US'),
    # --- ES-02 大件+质量/安全 → L3质检专家组 ---
    ('商品质量', 512.5, 'CM-90', '普通', 1, 6.0, 3, 0, '否', '床垫表面起球影响使用', 'AMZ-DE'),
    ('安全投诉', 199.0, 'BB-1000', '普通', 1, 7.5, 3, 0, '否', '婴儿车轮子异响无法推行', 'SF-EU'),
    ('安全投诉', 98.0, 'TK-100', '普通', 2, 5.0, 4, 0, '是', '积木零件掉落存在误吞风险', 'TT-UK'),
    # --- ES-06 渠道纠纷 → 支付争议专员组 ---
    ('渠道纠纷', 234.6, 'NB-DB01', '普通', 1, 9.0, 4, 0, '否', '收到Amazon A-to-Z索赔通知', 'AMZ-US'),
    ('渠道纠纷', 88.2, 'BF-150', '普通', 2, 8.0, 3, 0, '否', '发起TikTok平台纠纷', 'TT-US'),
    ('渠道纠纷', 412.0, 'BB-1100', '黑名单关注', 4, 3.5, 5, 0, '否', 'MercadoLibre买家打开纠纷', 'ML-MX'),
    # --- ES-01 大额≥400 → 售后专家组 L2 ---
    ('退换货退款', 689.0, 'BB-1100', '普通', 1, 7.0, 3, 85, '否', '申请退货退款', 'AMZ-DE'),
    ('商品质量', 455.0, 'FM-02', '普通', 1, 6.5, 3, 0, '否', '辅食机电机异响无法使用', 'SF-US'),
    ('退换货退款', 899.0, 'CM-90', 'VIP', 5, 1.5, 5, 90, '否', '申请退货退款', 'AMZ-US'),
    # --- ES-03 重复投诉≥3 → 售后专家组+重复标记 ---
    ('物流时效', 76.4, 'NB-DB02', '普通', 4, 8.0, 3, 0, '否', '包裹超出承诺时效未送达', 'TT-UK'),
    ('退换货退款', 45.9, 'FW-80', '普通', 3, 9.0, 4, 0, '否', '申请仅退款补偿', 'ML-MX'),
    ('订单查询', 132.0, 'SC-250', '普通', 5, 6.0, 2, 0, '否', '查询订单物流状态', 'SF-EU'),
    # --- ES-04 SLA<2h → 售后专家组+P0/P1 ---
    ('物流时效', 58.0, 'BF-250', '普通', 1, 1.8, 2, 0, '否', '包裹超出承诺时效未送达', 'AMZ-US'),
    ('商品咨询', 33.5, 'BS-300', '普通', 1, 1.2, 1, 0, '否', '咨询洗发水是否含硅油', 'TT-US'),
    ('退换货退款', 210.0, 'HT-01', 'VIP', 2, 0.9, 5, 0, '否', '收到商品与描述不符要求退换', 'AMZ-UK'),
    # --- 组合：VIP+大额+情绪 → P0 ---
    ('退换货退款', 760.0, 'BB-1000', 'VIP', 2, 4.0, 5, 60, '否', '婴儿车收货即损申请退货', 'AMZ-US'),
    # --- 仅财务复核/情绪/VIP标记，不升级 ---
    ('退换货退款', 120.0, 'CM-50', '普通', 1, 8.0, 2, 95, '否', '申请仅退款补偿', 'SF-US'),
    ('商品咨询', 22.0, 'TK-100', 'VIP', 1, 9.0, 1, 0, '否', '咨询纸尿裤尺码如何选择', 'AMZ-DE'),
    ('优惠促销', 0.0, '—', '普通', 1, 5.0, 4, 0, '否', '双11满减活动规则咨询', 'TT-US'),
]

# 背景噪声工单（大部分不升级；属性随机但引擎统一判定）
BG_CATS = ['物流时效', '物流破损丢件', '订单查询', '退换货退款', '商品质量',
           '商品咨询', '账号与支付', '优惠促销']


def mk_ticket(i, cat, amt, sku, vip, t30, sla, emo, refund_pct, injury, desc, ch):
    big = W.SKU_BIG.get(sku, False) if sku != '—' else False
    return dict(
        tid=f'CS-20251105-{i:03d}', created=f'2025-11-05 {random.randint(0,9):02d}:{random.randint(10,59):02d}',
        ch=ch, ch_name=W.CH_NAME[ch], customer=f'BB-{ch[:2]}-{10000+i*7:05d}',
        order_no=f'{ch}-2511{i%28+1:02d}-{i%97+1:03d}' if amt > 0 else '',
        cat=cat, desc=desc, amt_usd=round(amt, 2), sku=sku,
        sku_name=W.SKU_NAME.get(sku, '—'), is_big='是' if big else '否',
        vip=vip, tickets_30d=t30, sla_left_h=sla, emotion=emo,
        status='处理中' if sla < 12 else random.choice(['待分配', '处理中']),
        refund_pct=refund_pct, injury_recall=injury)


def main():
    tickets = []
    i = 1
    for c in CASES:
        cat, amt, sku, vip, t30, sla, emo, rp, inj, desc_key, ch = c
        desc = desc_key if isinstance(desc_key, str) else random.choice(DESCS[cat])
        tickets.append(mk_ticket(i, cat, amt, sku, vip, t30, sla, emo, rp, inj, desc, ch))
        i += 1
    # 背景工单 72-23=49 笔
    while len(tickets) < 72:
        cat = random.choice(BG_CATS)
        sku = random.choice(SKUS)
        amt = round(random.uniform(15, 350), 2)
        vip = random.choice(VIP_POOL)
        t30 = random.choices([0, 1, 2, 3, 4], weights=[55, 25, 12, 6, 2])[0]
        sla = round(random.uniform(1.0, 24.0), 1)
        emo = random.choices([1, 2, 3, 4, 5], weights=[15, 35, 30, 15, 5])[0]
        rp = random.choice([0, 0, 0, 50, 70, 85, 100]) if cat == '退换货退款' else 0
        inj = '否'
        desc = random.choice(DESCS[cat])
        tickets.append(mk_ticket(i, cat, amt, sku, vip, t30, sla, emo, rp, inj, desc,
                                 random.choice(CHS)))
        i += 1
    assert len(tickets) == 72

    # 逐票判定
    for t in tickets:
        t.update(evaluate(t))

    # ============ 附件01 工单队列 ============
    wb = Workbook(); ws = wb.active; ws.title = '工单队列'
    headers = ['工单号', '创建时间', '渠道', '客户ID', '订单号', '问题分类', '问题描述',
               '订单金额(USD)', '商品SKU', '商品名称', '是否大件', 'VIP等级',
               '近30天工单数', '首响SLA剩余(h)', '情绪评分(1-5)', '工单状态',
               '退款申请占实付比(%)', '人身伤害或召回风险']
    rows = [[t['tid'], t['created'], t['ch_name'], t['customer'], t['order_no'], t['cat'],
             t['desc'], t['amt_usd'], t['sku'], t['sku_name'], t['is_big'], t['vip'],
             t['tickets_30d'], t['sla_left_h'], t['emotion'], t['status'],
             t['refund_pct'], t['injury_recall']] for t in tickets]
    W.style_sheet(ws, headers, rows,
                  [15, 13, 13, 14, 20, 11, 30, 11, 10, 16, 8, 11, 11, 13, 11, 9, 14, 13],
                  '棉朵BloomBaby · 客服工单待处理队列（快照2025-11-05 10:00 UTC+8）',
                  notes=['说明：订单金额已统一折算为USD（原币订单按2025-10均值汇率折算）；'
                         '是否大件按SKU单件重量≥3.0kg判定；退款申请占实付比仅对“退换货退款”类工单填写，'
                         '其余类型为空或0；情绪评分为客户最新一条留言的情绪标注（1平静~5极度愤怒）。',
                         '人身伤害或召回风险=“是”表示客户陈述涉及人身伤害、产品召回或监管投诉。'],
                  freeze=4)
    wb.save(os.path.join(ATT, '附件01_客服工单待处理队列.xlsx'))

    # ============ 附件02 升级规则与SOP ============
    wb = Workbook(); ws = wb.active; ws.title = '升级规则'
    headers = ['规则编号', '规则名称', '触发条件', '判定口径', '升级动作', '级别/队列', '优先级影响']
    rules = [
        ['U1/ES-01', '大额订单升级', '订单金额(USD)≥400', '以附件01“订单金额(USD)”列为准',
         '升级至高级专员处理', 'L2·售后专家组', '—'],
        ['U2/ES-02', '大件安全问题升级', '是否大件=是 且 问题分类∈{商品质量,安全投诉}',
         '大件口径=SKU单件重量≥3.0kg（见附件05）', '升级至质检专家，48h内回访', 'L3·质检专家组', 'P1起评'],
        ['U3/ES-03', '重复投诉升级', '同一客户近30天工单数≥3', '以附件01“近30天工单数”列为准',
         '升级至高级专员，标记重复投诉，主管知悉', 'L2·售后专家组', '标记重复投诉'],
        ['U4/ES-04', 'SLA紧急升级', '首响SLA剩余<2h 且 工单状态=处理中', '以附件01“SLA剩余”列为准',
         '值班主管即时介入', 'L2·售后专家组(值班主管)', 'P1起评'],
        ['U5/ES-05', '人身伤害/召回升级', '人身伤害或召回风险=是', '以附件01该列为准',
         '升级至质检法务联合组，法务+质检双人复核，暂停一切自助答复', 'L3·质检法务联合组', 'P0'],
        ['U6/ES-06', '渠道纠纷升级', '问题分类=渠道纠纷', '以附件01“问题分类”列为准',
         '转支付争议专员，按附件04渠道时限响应', 'L2·支付争议专员组', '—'],
        ['U7/ES-07', '财务复核标记', '问题分类=退换货退款 且 退款申请占实付比>80%',
         '以附件01两列为准；不触发升级，仅打财务复核标记', '退款方案须财务复核后执行', '不改变级别', '—'],
        ['U8/ES-08', '情绪优先级提升', '情绪评分≥4', '以附件01“情绪评分”列为准',
         '不触发升级；已升级工单优先级上调一级', '不改变级别', 'P-1'],
        ['U9/ES-09', 'VIP专员通道', 'VIP等级∈{VIP,黑名单关注}', '以附件01“VIP等级”列为准',
         '由VIP专员组承接；不触发升级；已升级工单优先级上调一级', 'VIP专员组', 'P-1'],
    ]
    W.style_sheet(ws, headers, rules,
                  [11, 18, 40, 38, 40, 20, 12],
                  '棉朵BloomBaby · 客户升级规则与SOP（ES-2025-11版，2025-11-05生效）',
                  notes=['级别定义：L1=一线客服池自助处理；L2=售后专家组/支付争议专员组/VIP专员组高级专员；'
                         'L3=质检专家组或质检法务联合组专家。',
                         '优先级：P0=立即处理(15min内分配)；P1=30min内分配；P2=60min内分配；—=不升级工单。',
                         '优先级起评：P2为基准；命中U2/U4或金额≥$800→P1；命中U5或SLA剩余<1h→P0；'
                         'U8/U9各使优先级数字-1（P0为下限）。',
                         '队列路由优先级（从高到低）：U5>U2>U6>U9>U1/U3/U4>一线客服池。'
                         '即同时命中多条时按此顺序定队列；级别取最高(L3>L2>L1)。'],
                  freeze=4)
    # 追加分级说明sheet
    ws2 = wb.create_sheet('分级与响应时限')
    W.style_sheet(ws2,
                  ['级别', '适用队列', '响应时限', '处理要求'],
                  [['L1', '一线客服池', '按渠道SLA', '常规咨询自助答复，不升级'],
                   ['L2', '售后专家组/支付争议专员组/VIP专员组', '升级后30min内分配(P0/P1)；60min(P2)',
                    '疑难售后/纠纷/大额/重复投诉专员处理'],
                   ['L3', '质检专家组/质检法务联合组', 'P0→15min；P1→30min',
                    '安全/伤害/召回类专家复核；U5命中须法务+质检双人签字'],
                   ['—', '一线客服池', '—', '未命中任何升级条件，不升级']],
                  [8, 40, 34, 46],
                  '升级级别与响应时限说明', freeze=4)
    wb.save(os.path.join(ATT, '附件02_升级规则与SOP.xlsx'))

    # ============ 附件03 客户档案与历史投诉 ============
    wb = Workbook(); ws = wb.active; ws.title = '客户档案'
    vip_rows = []
    for t in tickets:
        if t['vip'] in ('VIP', '黑名单关注'):
            vip_rows.append([t['customer'], t['ch_name'], t['vip'], t['tickets_30d'],
                             '历史投诉2起·退货率偏高' if t['vip'] == '黑名单关注' else '年度消费第II梯队',
                             '2025-08-15', '双11期间优先保障'])
    seen = set(); uniq = []
    for r in vip_rows:
        if r[0] not in seen:
            seen.add(r[0]); uniq.append(r)
    W.style_sheet(ws, ['客户ID', '主渠道', 'VIP等级', '近30天工单数', '备注', '最近升级日期', '服务要求'],
                  uniq, [15, 14, 11, 12, 30, 13, 18],
                  '棉朵BloomBaby · VIP与黑名单关注客户档案（2025-11-05）',
                  notes=['本表为VIP等级判定辅助：VIP=年度消费前20%客户；黑名单关注=存在欺诈/恶意退货记录客户。'],
                  freeze=4)
    ws2 = wb.create_sheet('历史升级案例')
    W.style_sheet(ws2,
                  ['案例编号', '日期', '问题类型', '升级级别', '处理结果', '经验要点'],
                  [['ESC-2025-091', '2025-09-12', '提篮支架变形安全投诉', 'L3·质检法务', '全批次召回排查，赔付+换货', '大件安全投诉一律L3，不降级'],
                   ['ESC-2025-108', '2025-10-20', '双11物流延误集中投诉', 'L2·售后专家', '批量安抚+时效补偿券', '同渠道同因批量工单按模板处理'],
                   ['ESC-2025-112', '2025-10-28', 'Amazon A-to-Z索赔', 'L2·支付争议', '提交物流签收证据，索赔驳回', '渠道纠纷48h内响应'],
                   ['ESC-2025-115', '2025-11-01', '体温计读数争议', 'L3·质检法务', '检测报告证明合规，补偿客户', '二类医疗器械争议须检测报告']],
                  [11, 11, 26, 16, 34, 34],
                  '历史升级案例参考（判定口径不变，案例仅供类比）', freeze=4)
    wb.save(os.path.join(ATT, '附件03_客户档案与历史投诉.xlsx'))

    # ============ 附件04 渠道售后政策要点 ============
    wb = Workbook(); ws = wb.active; ws.title = '渠道政策'
    pol = [
        ['AMZ-US', 'Amazon US', 'A-to-Z索赔窗口48h', '物流签收证据为主要抗辩材料', '索赔成立即扣款，须48h内响应'],
        ['AMZ-DE', 'Amazon DE', 'A-to-Z/Vine纠纷72h', '欧洲消费者14天无理由退货', '纠纷响应超时自动判负'],
        ['AMZ-UK', 'Amazon UK', 'A-to-Z索赔48h', '英国消费者14天退货权', '同上'],
        ['TT-US', 'TikTok Shop US', '平台纠纷72h', '达人橱窗订单由达人+平台共管售后', '纠纷率>2%影响流量权重'],
        ['TT-UK', 'TikTok Shop UK', '平台纠纷72h', '同TT-US', '同上'],
        ['ML-MX', 'MercadoLibre MX', '买家纠纷5个工作日', '墨西哥PROFECO消费者保护法适用', '纠纷率影响店铺信誉分'],
        ['SF-US', 'Shopify US', '无平台纠纷机制', '独立站售后自负，chargeback周期60-90天', '高额退款建议先核实收货'],
        ['SF-EU', 'Shopify EU', '无平台纠纷机制', '欧盟14天无理由退货+GDPR数据权', '同上'],
    ]
    W.style_sheet(ws, ['渠道代码', '渠道名称', '纠纷/索赔窗口', '关键政策', '时效要求'],
                  pol, [10, 16, 22, 40, 36],
                  '棉朵BloomBaby · 渠道售后政策要点（2025-11版）',
                  notes=['渠道纠纷类工单（问题分类=渠道纠纷）须按本表窗口时限响应；'
                         '窗口自平台通知送达起算，超时责任自负。'], freeze=4)
    wb.save(os.path.join(ATT, '附件04_渠道售后政策要点.xlsx'))

    # ============ 附件05 商品类目与大件判定表 ============
    wb = Workbook(); ws = wb.active; ws.title = 'SKU判定表'
    rows = []
    for code, (name, wt, price, c1, c2) in W.SKU.items():
        rows.append([code, name, c1, c2, wt, '是' if W.SKU_BIG[code] else '否',
                     '是' if W.SKU_SAFETY[code] else '否',
                     '二类医疗器械备案' if code in W.MED_DEVICE else '—',
                     price])
    W.style_sheet(ws, ['SKU编码', '商品名称', '一级类目', '二级类目', '单件重量(kg)',
                       '是否大件(≥3.0kg)', '安全敏感类目', '合规标注', '建议零售价(USD)'],
                  rows, [10, 20, 10, 12, 12, 14, 14, 18, 14],
                  '棉朵BloomBaby · 商品类目与大件判定表（2025-10-31快照）',
                  notes=['是否大件=单件重量≥3.0kg；安全敏感类目=出行/健康类目'
                         '（婴儿车、安全座椅、提篮、床围护栏、体温计等涉及婴幼儿安全）；'
                         'TP-02额温枪为二类医疗器械备案产品，争议处理须检测报告。'],
                  freeze=4)
    wb.save(os.path.join(ATT, '附件05_商品类目与大件判定表.xlsx'))

    # ============ derived.json ============
    esc = [t for t in tickets if t['escalate'] == '是']
    derived = dict(
        snap=SNAP, total=len(tickets),
        escalate_n=len(esc), l1_n=len(tickets) - len(esc),
        level_counts={l: sum(1 for t in tickets if t['escalate'] == '是' and t['level'] == l)
                      for l in ('L2', 'L3')},
        queue_counts={q: sum(1 for t in tickets if t['queue'] == q)
                      for q in ['一线客服池', '售后专家组', '质检专家组', '支付争议专员组',
                                '质检法务联合组', 'VIP专员组']},
        prio_counts={p: sum(1 for t in tickets if t['priority'] == p)
                     for p in ['P0', 'P1', 'P2', '—']},
        finance_n=sum(1 for t in tickets if t['finance_review'] == '是'),
        repeat_n=sum(1 for t in tickets if t['repeat_flag'] == '是'),
        vip_n=sum(1 for t in tickets if t['vip_flag'] == '是'),
        rule_hit_counts={r: sum(1 for t in tickets if r in t['hit_rules'].split('+'))
                         for r in ['ES-01', 'ES-02', 'ES-03', 'ES-04', 'ES-05', 'ES-06',
                                   'ES-07', 'ES-08', 'ES-09']},
        tickets=[{k: t[k] for k in ['tid', 'ch', 'customer', 'cat', 'amt_usd', 'sku',
                                    'vip', 'tickets_30d', 'sla_left_h', 'emotion',
                                    'refund_pct', 'injury_recall', 'hit_rules', 'escalate',
                                    'level', 'queue', 'priority', 'resp_limit_min',
                                    'finance_review', 'repeat_flag', 'sla_flag',
                                    'vip_flag', 'emo_up']} for t in tickets])
    json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'),
              ensure_ascii=False, indent=1)
    print('tickets:', len(tickets), 'escalate:', len(esc),
          'levels:', derived['level_counts'], 'queues:', derived['queue_counts'],
          'prio:', derived['prio_counts'], 'fin:', derived['finance_n'],
          'repeat:', derived['repeat_n'], 'rule_hits:', derived['rule_hit_counts'])
    for t in esc:
        print(' ', t['tid'], t['cat'], t['amt_usd'], t['level'], t['queue'], t['priority'],
              t['hit_rules'])


if __name__ == '__main__':
    main()
