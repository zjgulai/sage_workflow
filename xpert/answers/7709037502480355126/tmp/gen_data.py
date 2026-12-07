#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037502480355126 制定商品召回方案（P2 meta_hit=false）
# 场景：棉朵BloomBaby婴儿柔润洗发沐浴露300ml批次BS300-260115A微生物超标主动召回；关键数字均机械重算。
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
SKU = 'BS-300'
PRODUCT = '婴儿柔润洗发沐浴露300ml'
BATCH = 'BS300-260115A'
RECALL_NO = 'RC-BS300-20260305'
DECISION_DATE = '2026-03-05'
PRODUCTION_QTY = 24000
PRICE_CAP = 89.0
REPLACEMENT_COST = 42.0
COUPON_FACE = 20.0
FREIGHT_PER_SHIPMENT = 8.5
DESTROY_PER_UNIT = 2.2
INVENTORY_REVERSE_DESTROY_PER_UNIT = 4.0
OPS_FIXED = 96000.0
REFUND_SHARE = 0.72
PHYSICAL_RETURN_SHARE = 0.80


def r2(x):
    return round(x + 1e-9, 2)


def pct1(a, b):
    return round(a / b * 100 + 1e-9, 1)


def iround(x):
    return int(x + 0.5)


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
    fill_sheet(ws, title, ['项目', '内容'], rows, [18, 120])


def save(wb, folder, name):
    path = os.path.join(folder, name)
    wb.save(path)
    print('written:', name)
    return path


# ============ 批次树、微生物检测与不良反馈 ============
# 中间体7.2吨=300ml×24,000瓶（按密度1.0kg/L折算）；防腐预混料43.2kg=0.6%配方投料。
BATCH_TREE = [
    ('L0原料', 'PRE-260108-B', '防腐预混料', 43.2, 'kg', '供应商配料差错：活性物实测5.8%，低于标称10.0%', '受影响'),
    ('L1中间体', 'IB-BS300-260112-A', '洗发沐浴露半成品', 7200, 'kg', '100%使用PRE-260108-B；推算成品有效防腐活性0.0348%，低于验证浓度0.050%', '受影响'),
    ('L2成品子批', f'{BATCH}-L1', '灌装1线', 11520, '瓶', '3456L灌装，占48.0%', '受影响'),
    ('L2成品子批', f'{BATCH}-L2', '灌装2线', 12480, '瓶', '3744L灌装，占52.0%', '受影响'),
    ('对照原料', 'PRE-260105-A', '相邻批次防腐预混料', 43.2, 'kg', '活性物10.2%，成品批次BS300-260109A检验合格', '排除'),
    ('对照原料', 'PRE-260110-C', '相邻批次防腐预混料', 43.2, 'kg', '活性物10.1%，成品批次BS300-260118A检验合格', '排除'),
]
LINE_ALLOC = [
    (f'{BATCH}-L1', 11520, 6700, 2900, 1920),
    (f'{BATCH}-L2', 12480, 7250, 2850, 2380),
]
# 菌落总数单位CFU/ml；霉菌酵母菌单位CFU/ml。儿童化妆品限值：≤500 / ≤100。
SAMPLES = [
    ('RET-L1-01', 'L1', 820, 120), ('RET-L1-02', 'L1', 960, 140),
    ('RET-L1-03', 'L1', 1080, 160), ('RET-L1-04', 'L1', 1240, 180),
    ('RET-L2-01', 'L2', 1360, 190), ('RET-L2-02', 'L2', 1480, 200),
    ('RET-L2-03', 'L2', 1580, 210), ('RET-L2-04', 'L2', 1720, 240),
]
COMPLAINTS = [
    ('线上', '轻度头皮/皮肤红痒', 52), ('线上', '眼部刺激流泪', 6), ('线上', '门诊就医', 3),
    ('门店', '轻度头皮/皮肤红痒', 15), ('门店', '眼部刺激流泪', 2), ('门店', '门诊就医', 1),
    ('经销商', '轻度头皮/皮肤红痒', 7), ('经销商', '眼部刺激流泪', 1), ('经销商', '门诊就医', 0),
]

# ============ 渠道底账 ============
# 字段：组、渠道、经营体数、已售瓶数、订单数、独立消费者、前端可售库存、仓内封存、在途、直触率、预计闭环率。
CHANNELS = [
    ('线上', '官方商城/APP', 1, 2100, 1780, 1730, 220, 410, 140, 0.96, 0.88),
    ('线上', '天猫旗舰店', 1, 3300, 2810, 2735, 380, 680, 250, 0.96, 0.88),
    ('线上', '京东自营店', 1, 2900, 2430, 2370, 300, 610, 230, 0.96, 0.88),
    ('线上', '抖音旗舰店', 1, 1900, 1590, 1545, 150, 250, 130, 0.96, 0.88),
    ('门店', '华东门店', 128, 1700, 1610, 1580, 500, 30, 80, 0.62, 0.72),
    ('门店', '华南门店', 94, 1300, 1235, 1210, 410, 20, 60, 0.62, 0.72),
    ('门店', '西南门店', 104, 1200, 1145, 1130, 380, 10, 60, 0.62, 0.72),
    ('经销商', '母婴连锁经销商A', 24, 1100, 745, 720, 620, 40, 20, 0.45, 0.58),
    ('经销商', '区域连锁经销商B', 26, 780, 520, 505, 540, 30, 20, 0.45, 0.58),
    ('经销商', '单体母婴店分销C', 18, 520, 335, 331, 590, 30, 10, 0.45, 0.58),
]
CHANNEL_ROWS = []
for group, name, entities, sold, orders, consumers, front, sealed, transit, reach_rate, close_rate in CHANNELS:
    unsold = front + sealed + transit
    CHANNEL_ROWS.append(OrderedDict([
        ('group', group), ('name', name), ('entities', entities), ('sold', sold), ('orders', orders),
        ('consumers', consumers), ('front', front), ('sealed', sealed), ('transit', transit),
        ('unsold', unsold), ('allocation', sold + unsold), ('reach_rate', reach_rate),
        ('reach_est', iround(consumers * reach_rate)), ('close_rate', close_rate),
        ('close_units_est', iround(sold * close_rate)), ('close_consumers_est', iround(consumers * close_rate)),
    ]))


def aggregate(group=None):
    rows = [r for r in CHANNEL_ROWS if group is None or r['group'] == group]
    keys = ['entities', 'sold', 'orders', 'consumers', 'front', 'sealed', 'transit', 'unsold',
            'allocation', 'reach_est', 'close_units_est', 'close_consumers_est']
    return {k: sum(r[k] for r in rows) for k in keys}


TOTAL = aggregate()
BY_GROUP = {g: aggregate(g) for g in ['线上', '门店', '经销商']}
DIRECT_UNREACHED = TOTAL['consumers'] - TOTAL['reach_est']
CLOSED_UNITS = TOTAL['close_units_est']
CLOSED_CONSUMERS = TOTAL['close_consumers_est']
OPEN_CONSUMER_UNITS = TOTAL['sold'] - CLOSED_UNITS
TOTAL_CLOSED_BATCH_UNITS = CLOSED_UNITS + TOTAL['unsold']

# 补偿与成本测算。
REFUND_UNITS = iround(CLOSED_UNITS * REFUND_SHARE)
EXCHANGE_UNITS = CLOSED_UNITS - REFUND_UNITS
REFUND_AMOUNT = REFUND_UNITS * PRICE_CAP
REPLACEMENT_AMOUNT = EXCHANGE_UNITS * REPLACEMENT_COST
COUPON_RESERVE = CLOSED_CONSUMERS * COUPON_FACE
RETURN_SHIPMENTS = iround(CLOSED_CONSUMERS * PHYSICAL_RETURN_SHARE)
CONFIRM_PERSONS = CLOSED_CONSUMERS - RETURN_SHIPMENTS
RETURNED_UNITS = iround(CLOSED_UNITS * PHYSICAL_RETURN_SHARE)
SELF_DISPOSAL_UNITS = CLOSED_UNITS - RETURNED_UNITS
CONSUMER_FREIGHT = RETURN_SHIPMENTS * FREIGHT_PER_SHIPMENT
CONSUMER_DESTROY_COST = RETURNED_UNITS * DESTROY_PER_UNIT
INVENTORY_REVERSE_DESTROY_COST = TOTAL['unsold'] * INVENTORY_REVERSE_DESTROY_PER_UNIT
TOTAL_BUDGET = sum([REFUND_AMOUNT, REPLACEMENT_AMOUNT, COUPON_RESERVE, CONSUMER_FREIGHT,
                    CONSUMER_DESTROY_COST, INVENTORY_REVERSE_DESTROY_COST, OPS_FIXED])

# 风险评分：S危害×E暴露×P概率。
complaint_total = sum(x[2] for x in COMPLAINTS)
complaint_by_cat = {c: sum(x[2] for x in COMPLAINTS if x[1] == c) for c in sorted(set(x[1] for x in COMPLAINTS))}
observed_rate = complaint_total / TOTAL['consumers'] * 100
corrected_rate = observed_rate * 5
S_SCORE, E_SCORE, P_SCORE = 3, 4, 3
HEP_SCORE = S_SCORE * E_SCORE * P_SCORE
micro_mean = sum(x[2] for x in SAMPLES) / len(SAMPLES)
mold_mean = sum(x[3] for x in SAMPLES) / len(SAMPLES)

# ============ 机械勾稽断言 ============
assert sum(x[1] for x in LINE_ALLOC) == PRODUCTION_QTY
assert sum(x[2] for x in LINE_ALLOC) == BY_GROUP['线上']['allocation']
assert sum(x[3] for x in LINE_ALLOC) == BY_GROUP['门店']['allocation']
assert sum(x[4] for x in LINE_ALLOC) == BY_GROUP['经销商']['allocation']
assert TOTAL['sold'] == 16800 and TOTAL['orders'] == 14200 and TOTAL['consumers'] == 13856
assert TOTAL['unsold'] == 7200 and TOTAL['allocation'] == PRODUCTION_QTY
assert TOTAL['reach_est'] == 11176 and CLOSED_UNITS == 13392 and CLOSED_CONSUMERS == 11101
assert complaint_total == 87 and complaint_by_cat['轻度头皮/皮肤红痒'] == 74
assert complaint_by_cat['眼部刺激流泪'] == 9 and complaint_by_cat['门诊就医'] == 4
assert r2(micro_mean) == 1280 and r2(mold_mean) == 180
assert REFUND_UNITS + EXCHANGE_UNITS == CLOSED_UNITS
assert RETURNED_UNITS + SELF_DISPOSAL_UNITS == CLOSED_UNITS

# ============ 附件01 批次追溯与扩散链路 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '批次树与扩散链'
fill_sheet(ws, f'{BRAND} · 附件01 {PRODUCT}批次追溯与扩散链（{BATCH}）',
           ['层级', '节点编号', '对象', '数量', '单位', '证据/扩散逻辑', '边界判定'], BATCH_TREE,
           [12, 22, 22, 12, 8, 90, 12])
ws = wb.create_sheet('灌装与渠道分配')
rows = [(line, qty, online, store, dealer, online + store + dealer,
         f'{qty / PRODUCTION_QTY * 100:.1f}%') for line, qty, online, store, dealer in LINE_ALLOC]
fill_sheet(ws, '灌装子批产量与渠道分配勾稽',
           ['成品子批', '产量（瓶）', '线上分配', '门店分配', '经销商分配', '分配合计', '产量占比'], rows,
           [24, 12, 12, 12, 14, 12, 10])
ws = wb.create_sheet('渠道流向总账')
rows = [(r['group'], r['name'], r['entities'], r['sold'], r['front'], r['sealed'], r['transit'], r['unsold'], r['allocation'])
        for r in CHANNEL_ROWS]
rows += [(g, '小计', BY_GROUP[g]['entities'], BY_GROUP[g]['sold'], BY_GROUP[g]['front'], BY_GROUP[g]['sealed'],
          BY_GROUP[g]['transit'], BY_GROUP[g]['unsold'], BY_GROUP[g]['allocation']) for g in BY_GROUP]
rows.append(('合计', '全渠道', TOTAL['entities'], TOTAL['sold'], TOTAL['front'], TOTAL['sealed'], TOTAL['transit'],
             TOTAL['unsold'], TOTAL['allocation']))
fill_sheet(ws, '批次渠道流向总账（已售+未售=产量24,000瓶）',
           ['渠道组', '渠道/区域', '经营体数', '已售瓶数', '前端可售库存', '仓内封存', '在途', '未售合计', '分配总量'], rows,
           [10, 24, 10, 11, 14, 11, 9, 11, 11])
ws = wb.create_sheet('相邻批次排除')
kv_sheet(ws, '批次边界与排除依据', [
    ('召回边界', f'仅{BATCH}：同批防腐预混料PRE-260108-B→同一中间体IB-BS300-260112-A→L1/L2两个灌装子批。'),
    ('排除批次1', 'BS300-260109A使用PRE-260105-A，防腐活性10.2%，8项微生物复检合格，不纳入召回。'),
    ('排除批次2', 'BS300-260118A使用PRE-260110-C，防腐活性10.1%，8项微生物复检合格，不纳入召回。'),
    ('产量勾稽', f'{PRODUCTION_QTY}瓶=已售{TOTAL["sold"]}瓶+前端可售{TOTAL["front"]}瓶+仓内封存{TOTAL["sealed"]}瓶+在途{TOTAL["transit"]}瓶。'),
])
save(wb, ATT, '附件01_批次追溯与扩散链路.xlsx')

# ============ 附件02 风险评估与召回分级规则 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '检测样本明细'
rows = [(sid, line, total, mold, '铜绿假单胞菌/金黄色葡萄球菌/耐热大肠菌群均未检出',
         '不合格' if total > 500 or mold > 100 else '合格') for sid, line, total, mold in SAMPLES]
fill_sheet(ws, '留样微生物检测明细（n=8）',
           ['样本号', '灌装线', '菌落总数CFU/ml', '霉菌酵母菌CFU/ml', '致病菌结果', '判定'], rows,
           [15, 10, 18, 20, 54, 10])
ws = wb.create_sheet('不良反馈明细')
rows = [(g, c, n, '截至2026-03-04售后/门店/经销商汇总，按最高严重程度去重') for g, c, n in COMPLAINTS]
fill_sheet(ws, '消费者不良反馈汇总（87人）', ['渠道组', '症状类别', '人数', '口径'], rows, [12, 24, 10, 70])
ws = wb.create_sheet('HEP风险推导')
kv_sheet(ws, '危害×暴露×概率推导链', [
    ('危害S=3', '微生物超标可能造成皮肤/眼部刺激或机会性感染；87例均为暂时性、可逆性反应，无住院、严重不可逆伤害或死亡；致病菌未检出。'),
    ('暴露E=4', f'婴幼儿0~3岁皮肤屏障弱，洗护产品接触大面积皮肤并可能接触眼周；已售{TOTAL["sold"]}瓶、独立消费者{TOTAL["consumers"]}人。'),
    ('概率P=3', f'实际报告率={complaint_total}/{TOTAL["consumers"]}={observed_rate:.3f}%；按被动报告5倍低估修正为{corrected_rate:.2f}%，落入1%~<5%概率档。'),
    ('评分锚点', 'S危害：1轻微不适/2轻度可逆刺激/3暂时性可逆伤害或门诊风险/4严重伤害或住院风险/5死亡或不可逆伤害；E暴露：1低/2有限/3儿童间歇/4婴幼儿高频皮肤或眼周/5摄入或呼吸高剂量；P概率：<0.1%=1，0.1%~<1%=2，1%~<5%=3，5%~<15%=4，≥15%=5。'),
    ('风险分值', f'H×E×P=3×4×3={HEP_SCORE}/125；企业矩阵<10低、10~19中、20~39中高、40~59高、≥60极高；本案为中高风险，要求公开通知并按二级召回执行。'),
    ('检测证据', f'留样n=8菌落总数均值{micro_mean:.0f}CFU/ml（限值≤500）、霉菌酵母菌均值{mold_mean:.0f}CFU/ml（限值≤100），8/8不合格。'),
])
ws = wb.create_sheet('召回分级规则')
fill_sheet(ws, '召回级别判定规则与适用结论',
           ['级别', '判定语义', '本案符合性', '结论'],
           [('一级', '可能或已经引起严重健康危害、死亡或不可逆伤害', '无住院/严重不可逆伤害/死亡，致病菌未检出', '不符合'),
            ('二级', '可能或已经引起暂时的或可逆的健康危害', '儿童化妆品微生物超限且87例可逆反应（含4例门诊）', '符合'),
            ('三级', '引起危害可能性较小但仍需召回', '已有聚集性可逆反应且暴露人群为婴幼儿，不是可能性较小', '不符合')],
           [10, 58, 70, 12])
ws = wb.create_sheet('法规与标准依据')
fill_sheet(ws, '法规标准依据与适用边界',
           ['依据', '适用内容', '本案使用方式'],
           [('《化妆品监督管理条例》第四十四条', '发现质量缺陷或其他问题可能危害人体健康时，立即停止生产、召回、通知停止经营使用，并报告召回和处置情况', '主动召回与监管报告的直接义务依据'),
            ('《化妆品生产经营监督管理办法》第五十三条', '监管抽检结论不合格后的停止生产、召回与整改要求', '作为监管抽检情形下的衔接要求；本案直接触发仍为第四十四条质量缺陷判断'),
            ('《化妆品安全技术规范（2015年版）》', '儿童用化妆品菌落总数≤500CFU/ml、霉菌酵母菌≤100CFU/ml、规定致病菌不得检出', '微生物超限判定依据'),
            ('GB/T 34857-2017《沐浴剂》', '沐浴剂产品感官、理化与卫生质量的产品标准框架', '沐浴功能质量一致性参照'),
            ('GB/T 29679-2013《洗发液、洗发膏》', '洗发类产品感官、理化与卫生质量的产品标准框架', '洗发功能质量一致性参照'),
            ('GB 5296.3-2008《消费品使用说明 化妆品通用标签》', '化妆品标签与消费信息标识要求', '批次识别指引与公告标签口径'),
            ('分级口径说明', '国内化妆品法规未设置一到三级召回分级；企业参照国内健康危害分级语义建立RC-I/II/III执行分级', '本案定为二级召回/RC-II')],
           [42, 70, 54])
save(wb, ATT, '附件02_风险评估与召回分级规则.xlsx')

# ============ 附件03 渠道库存与触达资源 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '渠道矩阵输入'
rows = [(r['group'], r['name'], r['entities'], r['sold'], r['orders'], r['consumers'], r['front'], r['sealed'], r['transit'],
         f'{r["reach_rate"] * 100:.0f}%', r['reach_est'], f'{r["close_rate"] * 100:.0f}%', r['close_units_est'])
        for r in CHANNEL_ROWS]
fill_sheet(ws, '渠道库存、消费者与预测参数',
           ['渠道组', '渠道/区域', '经营体数', '已售瓶数', '订单数', '独立消费者', '前端可售', '仓内封存', '在途',
            '直触率', '预计直触人数', '预计闭环率', '预计闭环瓶数'], rows,
           [10, 24, 10, 11, 10, 12, 10, 10, 9, 9, 13, 11, 13])
ws = wb.create_sheet('渠道动作与SLA')
fill_sheet(ws, '召回渠道矩阵动作与SLA',
           ['渠道组', '停售/封存', '通知路径', '回收路径', '责任部门', '关键SLA'],
           [('线上', '2小时内详情页下架、库存冻结、在途拦截', '订单批次匹配+短信/App Push/平台站内信；未读48小时二次触达', '免费上门取件或到付退回区域逆向仓', '电商运营部', 'T+1首轮订单通知启动；T+7覆盖线上可直触8,045人；T+30已售闭环8,976瓶'),
            ('门店', '4小时内326店撤架、后仓封存、POS拦截批次码', '会员短信/电话+门店海报+收银台提示', '门店回收或免费快递；门店每周两次集中返仓', '零售运营部', 'T+1完成326店通知签收；T+7覆盖门店可直触2,431人；T+30已售闭环3,024瓶'),
            ('经销商', '24小时内68家经销商停止分销并清点下游库存', '经销商正式通知回执+下游门店海报+公众号公告补充', '经销商汇集至区域中心后返逆向仓', '渠道销售部', 'T+3取得68家库存回执；T+7覆盖经销商可直触700人；T+30已售闭环1,392瓶')],
           [10, 48, 56, 46, 18, 54])
ws = wb.create_sheet('触达资源')
fill_sheet(ws, '消费者触达资源与缺口',
           ['触达路径', '覆盖对象', '容量/频次', '责任方', '缺口处理'],
           [('短信', '订单绑定手机号消费者', '每日2波次；失败48小时重发', '客服中心', '停机/空号转外呼与挂号信'),
             ('App Push/站内信', '官方商城及各平台店铺订单用户', 'T+1/T+3/T+7三波', '电商运营部', '未读者叠加短信'),
             ('会员外呼', '门店会员与高价值订单', '客服50席，日均外呼2,000通', '客服中心', '三次未接转短信+门店提示'),
             ('门店海报/POS提示', '326店到店消费者', 'T+1张贴，持续30天', '零售运营部', '照片回传巡检'),
             ('经销商公告', '68家经销商及下游门店', 'T+1下发，T+3回执', '渠道销售部', '未回执暂停补货'),
             ('官网/公众号/视频号公告', '不可直触消费者2,680人及公众', 'T+1发布并置顶30天', '品牌公关部', '搜索关键词投放补充')],
           [20, 40, 30, 18, 45])
save(wb, ATT, '附件03_渠道库存与触达资源.xlsx')

# ============ 附件04 补偿政策与成本参数 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '补偿政策'
fill_sheet(ws, '退款、换货与关怀补偿政策',
           ['政策项', '规则', '适用条件', 'SLA', '边界'],
           [('全额退款', '按实付金额原路退款；无订单凭证但批次核验成立时按89元/瓶上限退款', f'{BATCH}全部已售瓶，含已开封/已使用', '受理后72小时内到账', '不另设最低使用比例门槛'),
             ('免费换货', '更换为检验合格批次同规格产品；消费者免往返运费', '消费者选择换货且核验订单或实物批次', '受理后48小时发出', '替换批次的检验报告随包裹提供'),
             ('关怀券', '每位完成闭环消费者发放20元无门槛券', '退款或换货均可，按消费者去重', '闭环后24小时内发放', '不替代法定退款权利'),
             ('退回运费', '免费上门取件或运费全额报销', '实物退回路径', '取件预约24小时内响应', '品牌承担必要费用'),
             ('自行处置确认', '已丢弃且不可找回时，上传订单与批次照片并签确认函后闭环', '仅限确实无法退回', '审核48小时', '确认函纳入审计留痕'),
             ('医疗费用升级', '门诊等实际票据损失进入个案审核，不在标准预算内承诺固定赔偿', '有医疗票据或诊断记录', '48小时内法务/医学联络', '不作医疗诊断建议')],
           [16, 72, 38, 24, 45])
ws = wb.create_sheet('成本参数')
fill_sheet(ws, '成本参数与预测口径',
           ['参数', '取值', '用途', '来源/说明'],
           [('退款上限单价', PRICE_CAP, '退款预算', '建议零售价89元/瓶；实付低于89元按实付'),
             ('换货单位成本', REPLACEMENT_COST, '换货预算', '合格批次单位履约成本'),
             ('关怀券面值', COUPON_FACE, '关怀预算', '按完成闭环消费者人数计'),
             ('消费者逆向运费', FREIGHT_PER_SHIPMENT, '运费预算', '平均每件次上门取件/报销'),
             ('消费者退回销毁费', DESTROY_PER_UNIT, '销毁预算', '按实收召回瓶数计'),
             ('未售库存回收+销毁费', INVENTORY_REVERSE_DESTROY_PER_UNIT, '库存处置预算', '渠道集中返仓、清点、销毁综合成本'),
             ('固定运营费', OPS_FIXED, '公告、客服加班、系统拦截、法务合规', '项目包干估计'),
             ('退款选择占比', REFUND_SHARE, '补偿组合预测', '72%退款/28%换货'),
             ('实物退回占比', PHYSICAL_RETURN_SHARE, '逆向物流预测', '80%实物退回/20%自行处置确认')],
           [24, 14, 42, 58])
ws = wb.create_sheet('预测输入')
rows = [(r['group'], r['name'], r['consumers'], r['sold'], f'{r["close_rate"] * 100:.0f}%', r['close_consumers_est'], r['close_units_est']) for r in CHANNEL_ROWS]
fill_sheet(ws, '渠道闭环预测输入', ['渠道组', '渠道/区域', '独立消费者', '已售瓶数', '预计闭环率', '预计闭环人数', '预计闭环瓶数'],
           rows, [10, 26, 13, 11, 11, 14, 14])
save(wb, ATT, '附件04_补偿政策与成本参数.xlsx')

# ============ 附件05 逆向物流销毁与监控规则 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '逆向物流规则'
fill_sheet(ws, '逆向物流路径与验收规则',
           ['对象', '路径', '验收规则', '时限', '异常处理'],
           [('线上消费者', 'App/平台申请→顺丰或京东物流免费上门→华东/华南逆向仓', '批次码+数量+订单绑定；开封件接受', '申请后24小时预约，签收后48小时验收', '批次不符原件退回；短缺先按实收处理并核查'),
             ('门店', '门店撤架封存→每周两次集中→区域逆向仓', '店长与物流双人扫码清点', 'T+1撤架，T+5完成回收', '差异>1%触发店长复盘'),
             ('经销商', '经销商及下游库存汇集→区域中心→逆向仓', '经销商回执+箱码/批次码抽检10%', 'T+3回执，T+5完成回收', '未回执暂停补货并升级渠道总监'),
             ('在途库存', '承运商拦截→原路返回中心仓/逆向仓', '运单与批次箱码一致', 'T+2完成拦截', '无法拦截则到货即封存'),
             ('不可退回件', '消费者上传照片+签自行处置确认函', '客服核验订单与批次照片', '48小时审核', '疑似重复申报转人工复核')],
           [14, 58, 46, 34, 48])
ws = wb.create_sheet('销毁处置规则')
fill_sheet(ws, '召回商品隔离、销毁与证据规则',
           ['环节', '规则', '证据', '时限'],
           [('隔离', '召回品专区红色标签隔离，系统状态锁定，禁止与合格品混放', '仓库WMS批次锁定截图/盘点表', '入仓即执行'),
             ('清点', '按批次码、数量、破损状态清点；消费者件与渠道件分账', '验收清单与差异表', '到仓48小时内'),
             ('销毁方式', '包装破碎+液体收集无害化处理+残渣委外焚烧；禁止回流、翻新、赠品化', '第三方处置合同与资质留档', '每周集中销毁'),
             ('销毁见证', '质量、法务、财务三方视频见证；第三方出具销毁证书', '销毁证书+视频索引+磅单', '每批次销毁后5个工作日'),
             ('核销', '已售瓶数=实物回收/销毁瓶数+自行处置确认瓶数+未闭环在追瓶数；未售库存必须100%实物核销', '召回核销总账', '每周五更新')],
           [16, 78, 44, 30])
ws = wb.create_sheet('KPI规则')
fill_sheet(ws, '进度监控指标定义',
           ['KPI', '公式/口径', '目标', '频率', '升级阈值'],
           [('KPI-01停售封存率', '已封存未售瓶数/7,200瓶', 'T+1达到100%', '日报', '<100%超24小时升级供应链VP'),
             ('KPI-02渠道通知签收率', '已签收渠道经营体/398个经营体', 'T+1线上与门店100%；T+3经销商100%', '日报', '任一经销商T+3未回执暂停补货'),
             ('KPI-03消费者直触率', '三通道成功直触人数/13,856人', 'T+7≥80%', '日报', '<75%追加短信与外呼'),
             ('KPI-04已售闭环率', '已退款/换货/确认瓶数/16,800瓶', 'T+30≥79.7%', '日报', '连续3天低于计划80%启动二次召回评估'),
             ('KPI-05未售库存核销率', '实物回收并销毁未售瓶数/7,200瓶', 'T+20达到100%', '日报', '<100%不得关闭项目'),
             ('KPI-06退款72小时达标率', '72小时内到账笔数/退款受理笔数', '≥95%', '日报', '<90%升级财务共享中心'),
             ('KPI-07验收差异率', '验收差异件数/到仓件数', '≤1%', '周报', '>1%启动物流与门店专项复核'),
             ('KPI-08销毁证书匹配率', '证书数量与销毁记录匹配的销毁批次数/销毁批次数', '100%', '周报', '<100%禁止核销'),
             ('KPI-09医疗升级响应率', '48小时内联系医疗/法务升级个案数/升级个案数', '100%', '日报', '任一超时升级法务负责人'),
             ('KPI-10整批闭环率', '（已售闭环瓶数+已实物核销未售瓶数）/24,000瓶', 'T+30≥85.8%（基线=13,392+7,200）', '周报', '<80%提交监管补充计划')],
           [22, 58, 30, 10, 52])
ws = wb.create_sheet('里程碑')
fill_sheet(ws, '召回执行里程碑',
           ['节点', '日期/时点', '动作', '量化门槛'],
           [('T+0', DECISION_DATE, '质量委员会批准二级召回；停止生产/销售；冻结库存', '2小时内线上停售、4小时内门店撤架'),
             ('T+1', '2026-03-06', '发布公告；短信/App/门店/经销商第一波通知；提交监管召回计划', '渠道签收率≥95%，直触波次启动'),
             ('T+3', '2026-03-08', '经销商库存回执齐套；在途拦截完成', '68家经销商100%回执'),
             ('T+5', '2026-03-10', '未售库存实物回仓', '7,200瓶100%回收'),
             ('T+7', '2026-03-12', '第一次进度复盘', '直触≥80%；已售闭环≥3,348瓶'),
             ('T+14', '2026-03-19', '第二次进度复盘', '已售闭环≥7,366瓶；退款72h达标率≥95%'),
             ('T+20', '2026-03-25', '未售库存销毁完成', '7,200瓶销毁证书100%匹配'),
             ('T+21', '2026-03-26', '第三次进度复盘', '已售闭环≥10,044瓶'),
             ('T+30', '2026-04-04', '阶段关闭评审与监管报告', '已售闭环≥13,392瓶；整批闭环≥20,592瓶/85.8%')],
           [10, 16, 74, 54])
save(wb, ATT, '附件05_逆向物流销毁与监控规则.xlsx')

# ============ 交付物：召回全案 ============
SCRIPTS = [
    ('公告稿', '官网/公众号/平台店铺置顶', f'【召回公告】棉朵BloomBaby主动召回批次{BATCH}婴儿柔润洗发沐浴露300ml。该批次（生产日期2026-01-15~16）留样复检菌落总数与霉菌酵母菌超过儿童化妆品限值。请立即停止使用，通过订单页“召回服务专区”选择全额退款或免费换货；已开封或已使用也可申请。往返运费由棉朵BloomBaby承担。给您带来不便，我们深表歉意。'),
    ('短信/App Push', '线上订单与门店会员', f'您购买的婴儿柔润洗发沐浴露300ml可能属于召回批次{BATCH}。请核对瓶底批次号与2026-01-15/16生产日期，立即停用。点击召回专区申请全额退款或免费换货，运费由我们承担。'),
    ('客服外呼', '未读/高风险/医疗升级消费者', '您好，我是棉朵BloomBaby召回专员。我们主动联系是因为批次BS300-260115A（生产日期2026-01-15~16）微生物指标不符合儿童化妆品要求。请先停止使用。退款或换货均不影响您的法定权益；如宝宝出现持续红肿、眼部不适或已就医，我们记录症状并在48小时内转法务与医学联络专员跟进。'),
    ('门店收银/导购', '326店口径', '请您查看瓶底批次号与生产日期。若为BS300-260115A且生产日期为2026-01-15~16，请停止使用，可在本店登记退回，也可通过官方App申请免费上门取件。可选择全额退款或合格批次换货，均有20元关怀券。'),
    ('经销商正式通知', '68家经销商', f'请立即停止分销并封存{PRODUCT}批次{BATCH}（生产日期2026-01-15~16）全部库存，48小时内回报库存明细与下游门店清单。未经棉朵BloomBaby书面许可不得销售、转移或自行销毁。消费者退回件按区域中心汇集逆向退回。'),
    ('二次提醒', 'T+7未响应消费者', '再次提醒：您名下订单涉及棉朵BloomBaby婴儿洗护召回批次BS300-260115A（生产日期2026-01-15~16）。若已丢弃，请在召回专区上传订单与批次照片并签署自行处置确认函，仍可完成退款或换货。'),
    ('就医咨询升级', '出现持续症状消费者', '若宝宝使用批次BS300-260115A（生产日期2026-01-15~16）后出现持续不适，我们建议立即停止用清水冲洗残留产品，并由监护人根据症状咨询专业医生。棉朵BloomBaby不作医疗诊断；请保留就诊记录和票据，我们将在48小时内由专人联系处理合理必要费用审核。'),
]
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '召回全案总览'
kv_sheet(ws, f'{BRAND} · {PRODUCT}批次召回全案（{RECALL_NO}）', [
    ('召回对象', f'{PRODUCT}，批次{BATCH}，生产日期2026-01-15~16，产量{PRODUCTION_QTY:,}瓶。'),
    ('召回级别', '二级召回/RC-II：可能或已经发生暂时性、可逆健康危害；国内化妆品法规未设数字分级，本方案采用企业RC分级并参照国内健康危害分级语义。'),
    ('批次勾稽', f'24,000瓶=已售{TOTAL["sold"]:,}瓶+未售{TOTAL["unsold"]:,}瓶；未售=前端可售{TOTAL["front"]:,}+仓内封存{TOTAL["sealed"]:,}+在途{TOTAL["transit"]:,}。'),
    ('受影响消费者', f'{TOTAL["consumers"]:,}名独立消费者、{TOTAL["orders"]:,}笔订单；预计可直触{TOTAL["reach_est"]:,}人，缺口{DIRECT_UNREACHED:,}人由公告与渠道补触。'),
    ('执行目标', f'T+30已售闭环{CLOSED_UNITS:,}瓶（79.7%），整批闭环{TOTAL_CLOSED_BATCH_UNITS:,}瓶（85.8%）；未售库存100%实物核销。'),
    ('预算上限', f'预测总成本{TOTAL_BUDGET:,.1f}元（{TOTAL_BUDGET / 10000:.2f}万元）：退款{REFUND_AMOUNT:,.0f}+换货{REPLACEMENT_AMOUNT:,.0f}+关怀券{COUPON_RESERVE:,.0f}+逆向/销毁/运营。'),
])
ws = wb.create_sheet('批次追溯与扩散边界')
fill_sheet(ws, '批次树与渠道扩散边界', ['层级', '节点编号', '对象', '数量', '单位', '扩散逻辑', '判定'], BATCH_TREE,
           [12, 22, 22, 12, 8, 90, 12])
ws = wb.create_sheet('风险评估与级别判定')
fill_sheet(ws, '风险评估与二级召回判定', ['维度', '证据/计算', '结论'],
           [('检测危害', f'留样n=8菌落总数均值{micro_mean:.0f}CFU/ml（限值≤500）、霉菌酵母菌均值{mold_mean:.0f}CFU/ml（限值≤100），8/8不合格；致病菌未检出。', '质量缺陷成立'),
             ('暴露', f'已售{TOTAL["sold"]:,}瓶、{TOTAL["consumers"]:,}名独立消费者；婴幼儿高频洗护，皮肤/眼周暴露。', '暴露高'),
             ('概率', f'不良反馈87人=皮肤红痒74+眼部刺激9+门诊4；报告率{observed_rate:.3f}%，按5倍低估修正{corrected_rate:.2f}%。', 'P=3'),
             ('H×E×P', f'危害S=3×暴露E=4×概率P=3，得分{HEP_SCORE}/125，属中高风险。', '需公开召回'),
             ('级别排除', '无死亡、住院、严重不可逆伤害，排除一级；已有87例可逆反应且婴幼儿暴露，排除三级。', '二级召回/RC-II')],
           [16, 110, 24])
ws = wb.create_sheet('渠道召回矩阵')
rows = [(r['group'], r['name'], r['entities'], r['sold'], r['consumers'], r['unsold'], r['reach_est'], r['close_units_est'],
         {'线上': '电商运营部', '门店': '零售运营部', '经销商': '渠道销售部'}[r['group']],
         {'线上': '2h下架/冻结/拦截，订单直触+上门取件', '门店': '4h撤架/POS拦截，会员通知+门店回收', '经销商': '24h停止分销，T+3库存回执+区域返仓'}[r['group']]) for r in CHANNEL_ROWS]
fill_sheet(ws, '渠道召回矩阵（线上/门店/经销商）',
           ['渠道组', '渠道/区域', '经营体数', '已售瓶数', '独立消费者', '未售瓶数', '预计直触人数', 'T+30闭环瓶数', '责任部门', '核心动作'],
           rows, [10, 24, 10, 11, 12, 10, 13, 14, 14, 58])
ws = wb.create_sheet('消费者通知话术')
fill_sheet(ws, '消费者通知话术矩阵', ['话术类型', '投放渠道', '标准话术'], SCRIPTS, [18, 28, 130])
ws = wb.create_sheet('退款换货补偿方案')
fill_sheet(ws, '退款、换货、关怀与预算', ['项目', '数量/口径', '金额或规则'],
           [('已售召回瓶数', TOTAL['sold'], '全部纳入退款/换货资格，不以开封或使用状态拒绝'),
             ('预计闭环瓶数', CLOSED_UNITS, '线上8,976+门店3,024+经销商1,392'),
             ('退款瓶数', REFUND_UNITS, f'按72%选择退款预测；金额{REFUND_AMOUNT:,.0f}元=9,642×89元上限'),
             ('换货瓶数', EXCHANGE_UNITS, f'按28%选择换货预测；履约成本{REPLACEMENT_AMOUNT:,.0f}元=3,750×42元'),
             ('闭环消费者', CLOSED_CONSUMERS, f'关怀券预算{COUPON_RESERVE:,.0f}元=11,101人×20元'),
             ('实物退回/自行处置', f'{RETURNED_UNITS}瓶/{SELF_DISPOSAL_UNITS}瓶', '80%实物退回，20%照片+确认函闭环'),
             ('退回收件件次', RETURN_SHIPMENTS, f'按闭环消费者80%寄回，运费预算{CONSUMER_FREIGHT:,.1f}元'),
             ('医疗升级', '个案审核', '不承诺固定赔偿；票据化合理必要费用48小时内专人审核'),
             ('预算合计', '全成本', f'{TOTAL_BUDGET:,.1f}元（{TOTAL_BUDGET / 10000:.2f}万元）')],
           [24, 30, 105])
ws = wb.create_sheet('逆向物流与销毁')
fill_sheet(ws, '逆向物流、核销与销毁计划', ['环节', '计划', '数量/时限', '核销证据'],
           [('未售库存', '线上仓/门店后仓/经销商库存封存，在途拦截，集中返仓', f'{TOTAL["unsold"]:,}瓶；T+5回收，T+20销毁完成', 'WMS锁定+盘点+返仓签收'),
             ('消费者实物退回', '免费上门/门店回收，逆向仓批次码验收', f'预测{RETURNED_UNITS:,}瓶/{RETURN_SHIPMENTS:,}件次', '验收清单+差异表'),
             ('自行处置确认', '不可找回件上传照片并签确认函', f'预测{SELF_DISPOSAL_UNITS:,}瓶/{CONFIRM_PERSONS:,}人', '确认函+订单/批次照片'),
             ('销毁处置', '包装破碎+液体收集无害化+残渣焚烧；质量/法务/财务见证', '每周销毁，证书5个工作日内归档', '销毁证书+视频索引+磅单'),
             ('核销恒等式', f'已售{TOTAL["sold"]:,}=预计闭环{CLOSED_UNITS:,}+未闭环在追{OPEN_CONSUMER_UNITS:,}；整批闭环=未售7,200+已售闭环13,392=20,592瓶', 'T+30目标85.8%', '召回核销总账')],
           [18, 82, 44, 46])
ws = wb.create_sheet('进度监控指标')
fill_sheet(ws, '进度监控指标与阈值', ['KPI', '目标', '当前计划基线', '升级机制'],
           [('停售封存率', 'T+1=100%', '分母7,200瓶', '<100%超24小时升级供应链VP'),
             ('渠道通知签收率', 'T+1线上/门店100%，T+3经销商100%', '分母398个经营体=线上4+门店326+经销商68', '未回执暂停补货'),
             ('消费者直触率', 'T+7≥80%', f'预计{TOTAL["reach_est"]:,}/{TOTAL["consumers"]:,}={pct1(TOTAL["reach_est"], TOTAL["consumers"])}%', '<75%追加外呼与公告投放'),
             ('已售闭环率', 'T+30≥79.7%', f'{CLOSED_UNITS:,}/{TOTAL["sold"]:,}={pct1(CLOSED_UNITS, TOTAL["sold"])}%', '连续3天低于计划80%评估二次召回'),
             ('未售库存核销率', 'T+20=100%', '7,200瓶实物销毁', '不得凭承诺核销'),
             ('退款72小时达标率', '≥95%', '退款受理全量', '<90%升级财务共享中心'),
             ('验收差异率', '≤1%', '差异件/到仓件', '>1%专项复核'),
             ('销毁证书匹配率', '100%', '证书数量与销毁批次匹配', '<100%禁止核销'),
             ('医疗升级响应率', '100%于48小时内', '医疗/法务升级个案', '超时升级法务负责人'),
             ('整批闭环率', 'T+30≥85.8%', f'{TOTAL_CLOSED_BATCH_UNITS:,}/{PRODUCTION_QTY:,}=85.8%', '<80%提交监管补充计划')],
           [24, 36, 54, 52])
ws = wb.create_sheet('组织时程与闭环验收')
fill_sheet(ws, '组织分工、里程碑与闭环验收', ['事项', '责任方', '时限/门槛', '输出物'],
           [('召回决策', '质量委员会+法务合规+供应链+客服+渠道负责人', f'{DECISION_DATE}批准', '召回决定书'),
             ('监管报告', '法规事务部', '召回计划形成后按法规时限提交，进展周报', '召回计划/周报/总结报告'),
             ('渠道执行', '电商运营、零售运营、渠道销售', 'T+0~T+3', '停售截图、撤架照片、经销商回执'),
             ('消费者服务', '客服中心+财务共享', '退款72小时达标率≥95%', '退款/换货台账'),
             ('逆向与销毁', '供应链逆向仓+质量部+第三方处置商', 'T+5回收未售，T+20销毁未售', '验收、销毁证书、核销总账'),
             ('阶段复盘', '召回项目办', 'T+7/T+14/T+21/T+30', 'KPI仪表盘与偏差行动'),
             ('闭环验收', '质量负责人+法务负责人+财务负责人', 'T+30阶段关闭；未闭环3,408瓶进入持续追踪', '阶段关闭评审记录'),
             ('根因纠正预防', '质量部+采购部+生产部', 'T+30前完成供应商预混料批批复检、投料双人复核、过程微生物监测', 'CAPA台账')],
           [22, 44, 48, 52])
save(wb, DEL, 'BS300婴儿洗护批次召回全案.xlsx')

# ============ stats.json ============
stats = OrderedDict([
    ('recall_no', RECALL_NO), ('decision_date', DECISION_DATE), ('brand', BRAND), ('sku', SKU), ('batch', BATCH),
    ('product', PRODUCT), ('production_qty', PRODUCTION_QTY),
    ('batch_tree', OrderedDict([
        ('preservative_premix_kg', 43.2), ('intermediate_kg', 7200), ('line1_units', 11520), ('line2_units', 12480),
        ('channel_allocation', {g: BY_GROUP[g]['allocation'] for g in BY_GROUP}),
    ])),
    ('microbiology', OrderedDict([
        ('samples', len(SAMPLES)), ('total_plate_mean_cfu_ml', r2(micro_mean)), ('mold_yeast_mean_cfu_ml', r2(mold_mean)),
        ('total_plate_limit', 500), ('mold_yeast_limit', 100), ('pathogens', '3项致病菌均未检出'), ('failed_samples', 8),
    ])),
    ('complaints', OrderedDict([
        ('total', complaint_total), ('skin_redness_itch', complaint_by_cat['轻度头皮/皮肤红痒']),
        ('eye_irritation', complaint_by_cat['眼部刺激流泪']), ('outpatient', complaint_by_cat['门诊就医']),
        ('severe_or_hospitalized', 0), ('observed_rate_pct', round(observed_rate, 3)), ('corrected_rate_pct', round(corrected_rate, 2)),
    ])),
    ('risk', OrderedDict([('hazard_S', S_SCORE), ('exposure_E', E_SCORE), ('probability_P', P_SCORE),
                           ('hep_score', HEP_SCORE), ('level', '二级召回/RC-II')])),
    ('channels', OrderedDict([
        ('total', TOTAL), ('by_group', BY_GROUP),
        ('direct_unreached_consumers', DIRECT_UNREACHED), ('entities_total', TOTAL['entities']),
    ])),
    ('closure', OrderedDict([
        ('closed_units_est', CLOSED_UNITS), ('closed_consumers_est', CLOSED_CONSUMERS),
        ('sold_unit_closure_pct', pct1(CLOSED_UNITS, TOTAL['sold'])),
        ('open_consumer_units', OPEN_CONSUMER_UNITS),
        ('total_batch_closed_units', TOTAL_CLOSED_BATCH_UNITS),
        ('total_batch_closure_pct', pct1(TOTAL_CLOSED_BATCH_UNITS, PRODUCTION_QTY)),
        ('identity', f'{TOTAL["sold"]}={CLOSED_UNITS}+{OPEN_CONSUMER_UNITS}; 24000=16800+7200'),
    ])),
    ('compensation_budget', OrderedDict([
        ('refund_units', REFUND_UNITS), ('exchange_units', EXCHANGE_UNITS), ('refund_amount_yuan', r2(REFUND_AMOUNT)),
        ('replacement_cost_yuan', r2(REPLACEMENT_AMOUNT)), ('coupon_reserve_yuan', r2(COUPON_RESERVE)),
        ('return_shipments', RETURN_SHIPMENTS), ('confirm_persons', CONFIRM_PERSONS),
        ('returned_units', RETURNED_UNITS), ('self_disposal_units', SELF_DISPOSAL_UNITS),
        ('consumer_freight_yuan', r2(CONSUMER_FREIGHT)), ('consumer_destroy_cost_yuan', r2(CONSUMER_DESTROY_COST)),
        ('inventory_reverse_destroy_cost_yuan', r2(INVENTORY_REVERSE_DESTROY_COST)), ('ops_fixed_yuan', r2(OPS_FIXED)),
        ('total_budget_yuan', r2(TOTAL_BUDGET)), ('total_budget_wan', round(TOTAL_BUDGET / 10000, 2)),
    ])),
    ('milestones', OrderedDict([('t7_closed_units', 3348), ('t14_closed_units', 7366), ('t21_closed_units', 10044),
                                 ('t30_closed_units', CLOSED_UNITS)])),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done; closure', stats['closure']['identity'])
