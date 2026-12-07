#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037498102304548 提交客户补偿审批（P2，meta_hit=false）
# 场景：棉朵BloomBaby 双12大促后投诉补偿审批批次——客服运营对已核实投诉生成
#   补偿方案，按「方案总金额」分级路由审批（L1客服主管直批/L2客服总监/L3总监+财务复核/
#   L4合规+法务联合），叠加6条特殊条款升级规则、退回重提补正判例、分级SLA时效。
# 口径：方案总金额=退款+代金券面值+Σ补发SKU零售价×数量+Σ服务补偿折算价值（CNY）。
#   补发实物成本=Σ(采购成本+标准运费)×数量；服务折算与SKU参数唯一事实源=附件05。
# 产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。
# 所有关键数字由本脚本从生成数据重算写入 stats.json，不硬编码。
import json
import os
import sys
from datetime import datetime
from decimal import Decimal, ROUND_HALF_UP
from collections import Counter, OrderedDict

sys.dont_write_bytecode = True
import openpyxl  # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

TID = '7709037498102304548'
BRAND = '棉朵BloomBaby'
ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)

D2 = lambda x: Decimal(str(x))
def r2(x):
    return float(D2(x).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))
def dt(s):
    return datetime.strptime(s, '%Y-%m-%d %H:%M') if s else None

SNAP = dt('2025-12-16 18:00')   # 审批批次基准时点（双12大促后）

# ============ SKU 补发参数（零售价/采购成本/标准运费，CNY） ============
# code -> (name, 零售价, 采购成本, 标准运费)
SKU = OrderedDict([
    ('NB-DB01', ('纸尿裤日用NB装',        69.00,  41.00,  8.00)),
    ('NB-Pull', ('拉拉裤NB',             79.00,  47.00,  8.00)),
    ('BS-300',  ('二类婴儿洗发沐浴',       39.00,  18.00,  6.00)),
    ('CM-50',   ('护臀膏50ml',           29.00,  11.00,  5.00)),
    ('BF-150',  ('防胀气奶瓶150ml',       45.00,  19.00,  6.00)),
    ('FM-02',   ('辅食料理机',           199.00,  96.00, 15.00)),
    ('CS-200',  ('提篮式安全座椅',        329.00, 172.00, 25.00)),
    ('SW-01',   ('防惊跳睡袋',            89.00,  38.00,  8.00)),
    ('TP-02',   ('婴儿额温枪',            69.00,  26.00,  6.00)),
    ('BB-1000', ('轻便婴儿车',           499.00, 268.00, 35.00)),
    ('TK-100',  ('早教积木100pcs',        59.00,  24.00,  6.00)),
    ('SC-250',  ('吸管杯250ml',           19.00,   7.00,  5.00)),
])

# ============ 服务补偿参数（折算价值计入方案总金额 / 成本供财务口径） ============
SVC = OrderedDict([
    ('运费险补偿',       (15.00, 15.00)),
    ('延长保修1年',      (20.00, 20.00)),
    ('上门取件服务',     (60.00, 60.00)),
    ('上门安装指导',     (80.00, 80.00)),
    ('专属顾问服务30天', (100.00, 100.00)),
])

# ============ 渠道 / 投诉类型 / 责任方 ============
CHANNELS = ['天猫旗舰店', '抖音商城', '快手小店', '自营APP', '线下门店']
SAFETY_PREFIX = '安全健康疑虑'
def is_safety(ctype):
    return ctype.startswith(SAFETY_PREFIX)
RESP_MAP = {
    '质量问题-破损': '供应商质量', '质量问题-功能故障': '产品本身',
    '物流延误': '物流履约', '物流丢件': '物流履约',
    '少发漏发': '物流履约', '错发商品': '物流履约',
    '描述不符': '平台规则', '服务态度': '客服服务',
    '价格优惠纠纷': '平台规则',
    '安全健康疑虑-过敏': '产品本身', '安全健康疑虑-异物': '供应商质量',
}

# ============ 客户档案（附件04唯一事实源） ============
# cust -> (等级, 历史投诉次数, 累计补偿金额, 备注)
CUSTOMERS = OrderedDict([
    ('C01', ('普通',   1,  320.00, '')),
    ('C02', ('普通',   2,  560.00, '')),
    ('C03', ('VIP',    1,  890.00, '')),
    ('C04', ('VIP',    3, 1450.00, '')),   # 恰=3次不触发UR-06
    ('C05', ('SVIP',   2, 2100.00, '')),
    ('C06', ('普通',   5,  780.00, '历史投诉偏多，需关注')),
    ('C07', ('黑名单', 3, 2600.00, '历史补偿纠纷多次，列入黑名单')),
    ('C08', ('普通',   0,    0.00, '新客')),
    ('C09', ('VIP',    4, 1320.00, '历史投诉恰=4次，触发累犯升级')),
    ('C10', ('普通',   1,  210.00, '')),
    ('C11', ('SVIP',   6, 3400.00, '高价值客户，安全类投诉在跟进')),
    ('C12', ('普通',   2,  430.00, '仅有不属实工单，无补偿方案')),
])

# ============ 工单台账（附件01；含4张无补偿方案的核查工单） ============
# tk -> (ch, cust, ctype, verify, prod, order_amt, date)
TICKETS = OrderedDict([
    ('KJ-101', ('天猫旗舰店', 'C01', '质量问题-破损',       '属实',     '纸尿裤NB装×3（外箱运输破损）',        267.00, '2025-12-01')),
    ('KJ-102', ('抖音商城',   'C08', '物流延误',           '属实',     '婴儿湿巾80抽×5',                  189.00, '2025-12-01')),
    ('KJ-103', ('快手小店',   'C10', '少发漏发',           '属实',     '护臀膏50ml×2（实收1件）',           118.00, '2025-12-02')),
    ('KJ-104', ('自营APP',    'C02', '描述不符',           '部分属实', '婴儿床品4件套（与详情页色差描述不符）', 356.00, '2025-12-02')),
    ('KJ-105', ('线下门店',   'C03', '服务态度',           '属实',     '门店导购服务投诉（关联订单婴儿背带）',  210.00, '2025-12-02')),
    ('KJ-106', ('抖音商城',   'C01', '错发商品',           '属实',     '吸管杯250ml（错发为保温杯）',          96.00, '2025-12-02')),
    ('KJ-107', ('天猫旗舰店', 'C10', '价格优惠纠纷',       '属实',     '拉拉裤NB×4（双12优惠价未生效争议）',   298.00, '2025-12-03')),
    ('KJ-108', ('自营APP',    'C08', '物流丢件',           '部分属实', '防惊跳睡袋',                       179.00, '2025-12-03')),
    ('KJ-109', ('天猫旗舰店', 'C02', '质量问题-破损',       '属实',     '婴儿床垫配件包（包装破损）',           149.00, '2025-12-03')),
    ('KJ-110', ('天猫旗舰店', 'C04', '物流延误',           '属实',     '婴儿湿巾80抽×8+纸尿裤NB装×2',        412.00, '2025-12-03')),
    ('KJ-111', ('抖音商城',   'C05', '质量问题-功能故障',   '属实',     '辅食料理机（搅拌刀卡滞）',            399.00, '2025-12-03')),
    ('KJ-112', ('自营APP',    'C03', '少发漏发',           '属实',     '防胀气奶瓶150ml×4（少发2只）',        236.00, '2025-12-04')),
    ('KJ-113', ('天猫旗舰店', 'C08', '错发商品',           '部分属实', '吸管杯250ml（规格错发）',              88.00, '2025-12-04')),
    ('KJ-114', ('抖音商城',   'C02', '服务态度',           '属实',     '售后客服推诿投诉（关联订单恒温水壶）',   259.00, '2025-12-04')),
    ('KJ-115', ('快手小店',   'C10', '质量问题-破损',       '属实',     '纸尿裤夜用NB+×2（外箱受潮破损）',      175.00, '2025-12-04')),
    ('KJ-116', ('线下门店',   'C10', '描述不符',           '属实',     '门店现货婴儿床品（吊牌信息与实物不符）',  189.00, '2025-12-05')),
    ('KJ-117', ('抖音商城',   'C03', '服务态度',           '部分属实', '快递驿站代收服务投诉（关联订单）',      142.00, '2025-12-05')),
    ('KJ-118', ('自营APP',    'C05', '物流延误',           '属实',     '婴儿车雨罩+加厚连体睡衣',              328.00, '2025-12-05')),
    ('KJ-119', ('快手小店',   'C01', '少发漏发',           '属实',     '早教积木100pcs（少发1盒配件）',        132.00, '2025-12-05')),
    ('KJ-120', ('天猫旗舰店', 'C09', '物流丢件',           '属实',     '双人折叠婴儿车配件包（整件丢失）',       289.00, '2025-12-06')),
    ('KJ-121', ('抖音商城',   'C11', '安全健康疑虑-过敏',   '属实',     '二类婴儿洗发沐浴（使用后面部红疹）',     89.00, '2025-12-06')),
    ('KJ-122', ('自营APP',    'C02', '安全健康疑虑-异物',   '部分属实', '有机婴儿米粉（疑似黑色异物颗粒）',      156.00, '2025-12-06')),
    ('KJ-123', ('天猫旗舰店', 'C06', '质量问题-功能故障',   '属实',     '恒温水壶1.5L（温控失灵）',             219.00, '2025-12-06')),
    ('KJ-124', ('线下门店',   'C04', '物流延误',           '属实',     '门店调货订单（辅食料理机+吸管杯）',     388.00, '2025-12-07')),
    ('KJ-125', ('快手小店',   'C05', '描述不符',           '属实',     '婴儿感统球60cm（尺寸描述不符）',       176.00, '2025-12-07')),
    ('KJ-126', ('抖音商城',   'C03', '质量问题-破损',       '属实',     '纸尿裤日用NB装×6（一箱严重破损）',      414.00, '2025-12-07')),
    ('KJ-127', ('自营APP',    'C10', '少发漏发',           '属实',     '轻便婴儿车+安全座椅（礼盒套装少发座椅）', 528.00, '2025-12-08')),
    ('KJ-128', ('天猫旗舰店', 'C08', '服务态度',           '属实',     '退换货流程体验投诉（关联订单）',        203.00, '2025-12-08')),
    ('KJ-129', ('快手小店',   'C02', '物流丢件',           '属实',     '护脊婴儿床垫90×190（整件丢失）',        599.00, '2025-12-08')),
    ('KJ-130', ('自营APP',    'C05', '物流延误',           '属实',     '婴儿床围护栏+床品4件套',                445.00, '2025-12-08')),
    ('KJ-131', ('抖音商城',   'C01', '质量问题-功能故障',   '属实',     '辅食料理机×2（一台刀头异响）',          398.00, '2025-12-09')),
    ('KJ-132', ('线下门店',   'C10', '描述不符',           '属实',     '门店婴儿背带（尺码标注与实物不符）',      158.00, '2025-12-09')),
    ('KJ-133', ('天猫旗舰店', 'C07', '物流延误',           '属实',     '纸尿裤NB装×10（大件延误15天）',         690.00, '2025-12-09')),
    ('KJ-134', ('抖音商城',   'C07', '少发漏发',           '属实',     '婴儿车全套组合（少发雨罩/杯架）',        899.00, '2025-12-10')),
    ('KJ-135', ('自营APP',    'C03', '质量问题-破损',       '属实',     '辅食米粉×6罐（包装封口破损）',          294.00, '2025-12-10')),
    ('KJ-136', ('快手小店',   'C05', '安全健康疑虑-异物',   '属实',     '婴儿奶粉（投诉罐内疑似金属碎屑）',        329.00, '2025-12-11')),
    ('KJ-137', ('天猫旗舰店', 'C12', '物流延误',           '不属实',   '婴儿湿巾80抽×2',                   68.00, '2025-12-11')),
    ('KJ-138', ('抖音商城',   'C04', '服务态度',           '不属实',   '客服响应时效投诉',                   45.00, '2025-12-11')),
    ('KJ-139', ('自营APP',    'C12', '少发漏发',           '证据不足', '纸尿裤夜用NB+×3',                  167.00, '2025-12-12')),
    ('KJ-140', ('线下门店',   'C03', '质量问题-破损',       '证据不足', '门店婴儿床品（需补充开箱视频）',        213.00, '2025-12-12')),
    ('KJ-141', ('快手小店',   'C02', '价格优惠纠纷',       '属实',     '圣诞主题积木（满减规则争议）',          189.00, '2025-12-12')),
    ('KJ-142', ('自营APP',    'C06', '物流延误',           '属实',     '婴儿背带（配送延误10天）',             268.00, '2025-12-13')),
    ('KJ-143', ('天猫旗舰店', 'C11', '描述不符',           '属实',     '婴儿床品4件套（面料克重描述不符）',      379.00, '2025-12-13')),
])

# ============ 补偿方案申请表（附件02；37张方案） ============
# tk -> dict(refund, voucher, resend[(sku,qty)], svc[names], apo,
#           resub=None|(first_submit, ret_reason, fix_text, resub_time), sub, done)
PLANS = OrderedDict({
    # ---- L1 小额直批组（≤200，无升级触发） ----
    'KJ-101': dict(refund=59.90,  voucher=0,    resend=[('NB-DB01', 1)], svc=[], apo=False,
                   resub=None, sub='2025-12-02 10:00', done='2025-12-02 13:30'),
    'KJ-102': dict(refund=30.00,  voucher=50.00, resend=[], svc=[], apo=False,
                   resub=None, sub='2025-12-15 16:00', done=None),          # 待审批
    'KJ-103': dict(refund=45.50,  voucher=0,    resend=[('CM-50', 1)], svc=[], apo=False,
                   resub=None, sub='2025-12-03 09:00', done='2025-12-03 14:30'),  # 超期5.5h>4h
    'KJ-104': dict(refund=88.00,  voucher=60.00, resend=[], svc=[], apo=False,
                   resub=None, sub='2025-12-03 11:00', done='2025-12-03 14:00'),
    'KJ-106': dict(refund=25.00,  voucher=0,    resend=[('SC-250', 2)], svc=[], apo=False,
                   resub=None, sub='2025-12-03 15:00', done='2025-12-03 17:30'),
    'KJ-107': dict(refund=200.00, voucher=0,    resend=[], svc=[], apo=False,
                   resub=None, sub='2025-12-04 09:30', done='2025-12-04 11:00'),  # 恰=200→L1
    'KJ-108': dict(refund=150.00, voucher=0,    resend=[], svc=[], apo=False,
                   resub=None, sub='2025-12-04 14:00', done='2025-12-04 16:30'),
    # ---- L2 中额组（200<x≤1000，或升级至L2） ----
    'KJ-105': dict(refund=120.00, voucher=0,    resend=[], svc=[], apo=True,
                   resub=None, sub='2025-12-03 09:30', done='2025-12-03 15:00'),  # L1+致歉信→L2
    'KJ-109': dict(refund=161.01, voucher=0,    resend=[('BS-300', 1)], svc=[], apo=False,
                   resub=None, sub='2025-12-04 10:00', done='2025-12-04 12:30'),  # 200.01→L2
    'KJ-110': dict(refund=260.00, voucher=0,    resend=[], svc=[], apo=False,
                   resub=None, sub='2025-12-04 13:00', done='2025-12-04 17:00'),
    'KJ-111': dict(refund=480.00, voucher=200.00, resend=[], svc=[], apo=False,
                   resub=None, sub='2025-12-04 15:30', done='2025-12-04 22:00'),
    'KJ-112': dict(refund=320.00, voucher=0,    resend=[('BF-150', 2)], svc=[], apo=False,
                   resub=None, sub='2025-12-05 09:30', done='2025-12-05 13:00'),
    'KJ-113': dict(refund=931.00, voucher=0,    resend=[('NB-DB01', 1)], svc=[], apo=False,
                   resub=('2025-12-04 10:00', '金额构成未拆分退款与补发部分',
                          '已补充退款931.00元与补发纸尿裤零售价69.00元的明细说明',
                          '2025-12-05 10:00'),
                   sub='2025-12-04 10:00', done='2025-12-05 16:00'),  # 恰=1000→L2，重提受理
    'KJ-114': dict(refund=80.00,  voucher=0,    resend=[], svc=['专属顾问服务30天'], apo=False,
                   resub=None, sub='2025-12-05 10:30', done='2025-12-05 14:00'),  # 180→L1，服务=100恰→L2
    'KJ-115': dict(refund=540.00, voucher=100.00, resend=[], svc=[], apo=False,
                   resub=None, sub='2025-12-05 14:30', done='2025-12-05 21:00'),
    'KJ-116': dict(refund=700.00, voucher=0,    resend=[('TK-100', 1)], svc=[], apo=False,
                   resub=None, sub='2025-12-05 10:00', done='2025-12-05 19:00'),  # 超期9h>8h
    'KJ-117': dict(refund=880.00, voucher=0,    resend=[], svc=[], apo=False,
                   resub=None, sub='2025-12-06 09:30', done='2025-12-06 15:00'),
    'KJ-118': dict(refund=999.99, voucher=0,    resend=[], svc=[], apo=False,
                   resub=None, sub='2025-12-06 10:30', done='2025-12-06 14:00'),  # 999.99→L2
    'KJ-119': dict(refund=150.00, voucher=0,    resend=[], svc=['上门取件服务', '延长保修1年'], apo=False,
                   resub=None, sub='2025-12-06 15:30', done='2025-12-06 22:00'),  # 服务合计80<100不触发
    'KJ-129': dict(refund=599.00, voucher=100.00, resend=[], svc=[], apo=False,
                   resub=None, sub='2025-12-09 10:00', done='2025-12-09 14:00'),  # 物流丢件大额→L2
    'KJ-141': dict(refund=560.00, voucher=0,    resend=[], svc=[], apo=False,
                   resub=None, sub='2025-12-13 10:00', done='2025-12-13 15:30'),
    # ---- L3 大额组（1000<x≤5000，或升级至L3） ----
    'KJ-120': dict(refund=950.00,  voucher=0,   resend=[], svc=[], apo=False,
                   resub=None, sub='2025-12-06 14:00', done='2025-12-07 11:00'),  # C09历史恰4→L3
    'KJ-121': dict(refund=80.00,   voucher=0,   resend=[], svc=[], apo=False,
                   resub=None, sub='2025-12-07 09:30', done='2025-12-07 16:00'),  # 安全类→L3
    'KJ-122': dict(refund=300.00,  voucher=100.00, resend=[('NB-Pull', 1)], svc=[], apo=False,
                   resub=None, sub='2025-12-07 10:30', done='2025-12-07 18:00'),  # 安全类→L3
    'KJ-123': dict(refund=1500.00, voucher=0,   resend=[], svc=[], apo=False,
                   resub=None, sub='2025-12-07 14:00', done='2025-12-08 10:00'),  # C06历史5→L3
    'KJ-124': dict(refund=2200.00, voucher=0,   resend=[('FM-02', 1)], svc=[], apo=False,
                   resub=None, sub='2025-12-08 09:00', done='2025-12-09 10:30'),  # 超期25.5h>24h
    'KJ-125': dict(refund=3200.00, voucher=500.00, resend=[], svc=[], apo=False,
                   resub=None, sub='2025-12-08 15:00', done='2025-12-09 11:00'),
    'KJ-126': dict(refund=4931.00, voucher=0,   resend=[('NB-DB01', 1)], svc=[], apo=False,
                   resub=None, sub='2025-12-08 10:30', done='2025-12-09 09:30'),  # 恰=5000→L3
    'KJ-127': dict(refund=100.00,  voucher=0,   resend=[('BB-1000', 1), ('CS-200', 1)], svc=[], apo=False,
                   resub=('2025-12-08 11:00', '补发商品未注明采购与运费口径',
                          '已补充婴儿车与安全座椅采购成本303.00元/197.00元及运费明细',
                          '2025-12-09 14:00'),
                   sub='2025-12-08 11:00', done='2025-12-10 09:00'),  # 成本恰500→U3→L3，重提受理
    'KJ-128': dict(refund=1800.00, voucher=0,   resend=[], svc=[], apo=True,
                   resub=None, sub='2025-12-09 10:00', done='2025-12-10 09:00'),  # L3+致歉信→L4
    'KJ-130': dict(refund=2600.00, voucher=0,   resend=[], svc=['上门取件服务', '专属顾问服务30天'], apo=False,
                   resub=None, sub='2025-12-09 18:00', done='2025-12-10 19:00'),  # 超期25h>24h
    'KJ-131': dict(refund=1200.00, voucher=0,   resend=[('FM-02', 2)], svc=[], apo=False,
                   resub=None, sub='2025-12-10 09:30', done='2025-12-11 08:30'),
    'KJ-132': dict(refund=4800.00, voucher=100.00, resend=[], svc=[], apo=False,
                   resub=None, sub='2025-12-10 14:00', done='2025-12-11 13:00'),
    # ---- L4 极大额组（>5000，或升级至L4） ----
    'KJ-133': dict(refund=300.00,  voucher=0,   resend=[], svc=[], apo=False,
                   resub=None, sub='2025-12-10 08:00', done='2025-12-12 09:00'),  # 黑名单→L4，超期49h>48h
    'KJ-134': dict(refund=6000.00, voucher=0,   resend=[], svc=[], apo=False,
                   resub=None, sub='2025-12-15 10:00', done=None),          # 待审批（L4）
    'KJ-135': dict(refund=4931.01, voucher=0,   resend=[('NB-DB01', 1)], svc=[], apo=False,
                   resub=None, sub='2025-12-11 09:30', done='2025-12-12 10:00'),  # 5000.01→L4
    'KJ-136': dict(refund=4500.00, voucher=0,   resend=[], svc=[], apo=True,
                   resub=('2025-12-11 14:00', '致歉信措辞未走合规审核',
                          '致歉信已提交合规部审核并附心理疏导资源说明',
                          '2025-12-12 10:00'),
                   sub='2025-12-11 14:00', done='2025-12-13 08:00'),  # L3+致歉信→L4，重提受理
    # ---- 退回重提不予受理（补正说明为空/待补充） ----
    'KJ-142': dict(refund=400.00, voucher=100.00, resend=[('NB-DB01', 1)], svc=[], apo=False,
                   resub=('2025-12-13 10:00', '退款金额依据不足', '', '2025-12-14 10:00'),
                   sub='2025-12-13 10:00', done=None),
    'KJ-143': dict(refund=2500.00, voucher=0, resend=[], svc=[], apo=False,
                   resub=('2025-12-13 15:00', '缺少商品损坏鉴定报告', '待补充', '2025-12-14 15:00'),
                   sub='2025-12-13 15:00', done=None),
})

# ============ 审批规则参数（附件03唯一事实源） ============
LEVELS = OrderedDict([
    ('L1', dict(name='客服主管直批',       approver='客服主管（值班）',      sla_h=4,  lo=0,      hi=200)),
    ('L2', dict(name='客服总监审批',       approver='客服总监',            sla_h=8,  lo=200,    hi=1000)),
    ('L3', dict(name='客服总监+财务复核',   approver='客服总监+财务部复核',  sla_h=24, lo=1000,  hi=5000)),
    ('L4', dict(name='合规部+法务部联合审批', approver='合规部+法务部',       sla_h=48, lo=5000,  hi=None)),
])
LEVEL_ORDER = ['L1', 'L2', 'L3', 'L4']
RESEND_COST_UPGRADE = 500.00    # UR-03：补发实物成本≥500→至少L3
SVC_VALUE_UPGRADE = 100.00      # UR-04：服务补偿折算价值≥100→至少L2
HIST_UPGRADE = 4                # UR-06：历史投诉次数≥4→至少L3

UPGRADE_RULES = OrderedDict([
    ('UR-01', '补偿方案含致歉信 → 审批层级+1（封顶L4）'),
    ('UR-02', '安全健康类投诉（投诉类型前缀=安全健康疑虑）→ 至少L3'),
    ('UR-03', '补发实物成本（采购成本+运费）合计≥500元 → 至少L3'),
    ('UR-04', '服务补偿折算价值合计≥100元 → 至少L2'),
    ('UR-05', '客户等级=黑名单 → 至少L4'),
    ('UR-06', '客户历史投诉次数≥4次 → 至少L3'),
])

# ============ 计算引擎 ============
def plan_amounts(plan):
    """返回 (total_value, resend_cost, svc_value, resend_value)"""
    total = D2(plan['refund']) + D2(plan['voucher'])
    resend_cost = D2(0); resend_value = D2(0)
    for sku, qty in plan['resend']:
        s = SKU[sku]
        resend_value += D2(s[1]) * qty
        resend_cost += (D2(s[2]) + D2(s[3])) * qty
    svc_value = D2(0)
    for name in plan['svc']:
        svc_value += D2(SVC[name][0])
    total += resend_value + svc_value
    return r2(total), r2(resend_cost), r2(svc_value), r2(resend_value)

def base_level(total):
    for lv in LEVEL_ORDER:
        L = LEVELS[lv]
        if total > L['lo'] and (L['hi'] is None or total <= L['hi']):
            return lv
    # total<=200 归L1
    return 'L1' if total <= LEVELS['L1']['hi'] else LEVEL_ORDER[-1]

def lvl_idx(lv):
    return LEVEL_ORDER.index(lv)

def compute_plan(tk, plan):
    """对单张方案执行路由判定，返回富化dict。"""
    t = TICKETS[tk]
    ch, cust, ctype, verify, prod, amt, tdate = t
    total, resend_cost, svc_value, resend_value = plan_amounts(plan)
    base = base_level(total)
    # 升级判定
    ups = []          # 触发的升级规则编号
    lv = base
    # UR-01 致歉信 +1（封顶L4）
    if plan['apo']:
        ups.append('UR-01')
        if lvl_idx(lv) < 3:
            lv = LEVEL_ORDER[lvl_idx(lv) + 1]
    # UR-02 安全健康类 → 至少L3
    if is_safety(ctype):
        ups.append('UR-02')
        if lvl_idx(lv) < 2:
            lv = 'L3'
    # UR-03 补发成本≥500 → 至少L3
    if resend_cost >= RESEND_COST_UPGRADE:
        ups.append('UR-03')
        if lvl_idx(lv) < 2:
            lv = 'L3'
    # UR-04 服务折算≥100 → 至少L2
    if svc_value >= SVC_VALUE_UPGRADE:
        ups.append('UR-04')
        if lvl_idx(lv) < 1:
            lv = 'L2'
    # UR-05 黑名单 → 至少L4
    cust_lv, hist, cum, note = CUSTOMERS[cust]
    if cust_lv == '黑名单':
        ups.append('UR-05')
        if lvl_idx(lv) < 3:
            lv = 'L4'
    # UR-06 历史投诉≥4 → 至少L3
    if hist >= HIST_UPGRADE:
        ups.append('UR-06')
        if lvl_idx(lv) < 2:
            lv = 'L3'
    # 退回重提受理判定
    resub = plan['resub']
    resub_status = ''
    clock_start = dt(plan['sub'])
    if resub:
        first_sub, ret_reason, fix_text, resub_time = resub
        ok = bool(fix_text and fix_text not in ('无', '待补充'))
        resub_status = '受理重提' if ok else '不予受理'
        if ok:
            clock_start = dt(resub_time)
    # SLA / 状态
    sla_h = LEVELS[lv]['sla_h']
    approver = LEVELS[lv]['approver']
    done = dt(plan['done'])
    if resub_status == '不予受理':
        status = '不予受理'
        used_h = None; sla_judge = '不适用'
    elif done is None:
        status = '待审批'
        elapsed = (SNAP - clock_start).total_seconds() / 3600
        used_h = round(elapsed, 2)
        sla_judge = '审批中已超期' if elapsed > sla_h else '审批中'
    else:
        status = '已完成'
        used_h = round((done - clock_start).total_seconds() / 3600, 2)
        sla_judge = '达标' if used_h <= sla_h else '超期'
    return dict(
        tk=tk, pid='', ch=ch, cust=cust, cust_lv=cust_lv, hist=hist, cum=cum, cust_note=note,
        ctype=ctype, verify=verify, prod=prod, order_amt=amt, tdate=tdate,
        safety=is_safety(ctype), resp=RESP_MAP.get(ctype, ''),
        refund=plan['refund'], voucher=plan['voucher'],
        resend=[(s, q, SKU[s][0], SKU[s][1], D2(SKU[s][2]) + D2(SKU[s][3])) for s, q in plan['resend']],
        svc=list(plan['svc']), apo=plan['apo'],
        resub_first=dt(resub[0]) if resub else None,
        ret_reason=resub[1] if resub else '',
        fix_text=resub[2] if resub else '',
        resub_time=dt(resub[3]) if resub else None,
        resub_status=resub_status,
        first_submit=dt(plan['sub']), submit=clock_start, done=done,
        total=total, resend_cost=resend_cost, svc_value=svc_value, resend_value=resend_value,
        base=base, ups=ups, level=lv, approver=approver, sla_h=sla_h,
        used_h=used_h, sla_judge=sla_judge, status=status,
    )

def build_plans():
    plans = []
    for i, (tk, p) in enumerate(PLANS.items(), 1):
        c = compute_plan(tk, p)
        c['pid'] = f'BJ-{i:03d}'
        plans.append(c)
    return plans

# ============ 写 xlsx 工具 ============
def write_table(wb, name, title, headers, rows, widths):
    ws = wb.create_sheet(name)
    write_title(ws, title, len(headers))
    ws.append(headers)
    style_header(ws, 2, len(headers))
    for row in rows:
        ws.append(row)
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'
    return ws

def save(wb, path):
    wb.save(path)
    return path

def pct(x):
    return f'{x*100:.1f}%'

def resend_text(plan_resend):
    if not plan_resend:
        return ''
    return '；'.join(f'{SKU[s][0]}({s})×{q}' for s, q in plan_resend)

# ============ 生成5份附件 ============
def gen_attachments(plans):
    # ---- 附件01 投诉工单台账 ----
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    hdr = ['工单号', '受理渠道', '客户ID', '投诉类型', '核实结论', '责任归属',
           '关联商品/服务', '订单实付(元)', '投诉日期', '安全健康类投诉']
    rows = []
    for tk, t in TICKETS.items():
        ch, cust, ctype, verify, prod, amt, tdate = t
        rows.append([tk, ch, cust, ctype, verify, RESP_MAP.get(ctype, ''), prod, amt, tdate,
                     '是' if is_safety(ctype) else '否'])
    write_table(wb, '工单台账', f'{BRAND}投诉工单台账（双12大促后受理批次，{len(TICKETS)}张工单）',
                hdr, rows, [10, 12, 10, 18, 10, 12, 34, 12, 12, 14])
    write_table(wb, '口径说明', '工单台账口径说明',
                ['项目', '口径'], [
                    ['核实结论', '属实/部分属实的工单进入补偿方案评估；不属实/证据不足不生成补偿方案'],
                    ['安全健康类投诉', '投诉类型前缀=「安全健康疑虑」即为是；母婴品类安全健康类一律按高敏感投诉处理'],
                    ['责任归属', '供应商质量/物流履约/客服服务/产品本身/平台规则五类'],
                    ['订单实付', '客户实际支付金额（元），与补偿方案金额相互独立'],
                ], [16, 96])
    save(wb, os.path.join(ATT, '附件01_投诉工单台账.xlsx'))

    # ---- 附件02 补偿方案申请表 ----
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    hdr = ['方案编号', '关联工单号', '客户ID', '受理渠道', '投诉类型', '核实结论',
           '退款金额(元)', '代金券面值(元)', '补发商品明细', '服务补偿明细',
           '致歉信', '首次提交时间', '是否退回重提', '退回原因', '补正说明', '重提时间', '审批完成时间']
    rows = []
    for c in plans:
        p = PLANS[c['tk']]
        resub = p['resub']
        rows.append([c['pid'], c['tk'], c['cust'], c['ch'], c['ctype'], c['verify'],
                     c['refund'], c['voucher'], resend_text(p['resend']), '；'.join(p['svc']),
                     '是' if p['apo'] else '否',
                     p['sub'],
                     '是' if resub else '否',
                     resub[1] if resub else '', resub[2] if resub else '',
                     resub[3] if resub else '',
                     p['done'] or ''])
    write_table(wb, '方案申请', f'{BRAND}客户补偿方案申请表（{len(plans)}张，双12后受理批次）',
                hdr, rows, [10, 11, 9, 11, 17, 10, 11, 12, 32, 24, 8, 17, 12, 22, 34, 17, 17])
    write_table(wb, '口径说明', '方案申请口径说明',
                ['项目', '口径'], [
                    ['方案总金额', '本表不直接给出，由申请组件按附件05折算规则计算：退款+代金券面值+Σ补发SKU零售价×数量+Σ服务补偿折算价值'],
                    ['补发商品明细', '格式「商品名(SKU)×数量」；零售价/采购成本/运费以附件05为准'],
                    ['服务补偿明细', '服务项名称与附件05服务参数表一一对应'],
                    ['退回重提', '是否退回重提=是的方案须有退回原因与补正说明；受理判定按附件03规则'],
                    ['审批完成时间', '空=截至基准时点2025-12-16 18:00仍在审批中'],
                    ['不予受理', '退回重提但补正说明为空或「待补充」的方案不进入审批路由'],
                ], [16, 96])
    save(wb, os.path.join(ATT, '附件02_补偿方案申请表.xlsx'))

    # ---- 附件03 审批规则与权限矩阵 ----
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    hdr = ['层级', '层级名称', '审批岗位', '金额区间(元)', '审批时效SLA(h)', '区间口径']
    rows = []
    for lv in LEVEL_ORDER:
        L = LEVELS[lv]
        rng = f">{L['lo']}且≤{L['hi']}" if L['hi'] else f">{L['lo']}"
        if L['lo'] == 0:
            rng = f"≤{L['hi']}"
        rows.append([lv, L['name'], L['approver'], rng, L['sla_h'],
                     '左开右闭：恰=200归L1、恰=1000归L2、恰=5000归L3'])
    write_table(wb, '金额路由规则', '补偿方案金额分级审批路由规则（按方案总金额）',
                hdr, rows, [8, 22, 22, 18, 14, 50])
    hdr2 = ['规则编号', '升级规则', '判定口径']
    rows2 = [[k, v, '触发后最终层级=max(基础层级,规则要求层级)；UR-01为层级+1封顶L4'] for k, v in UPGRADE_RULES.items()]
    write_table(wb, '升级规则', '特殊条款升级规则（在基础路由上叠加判定）', hdr2, rows2, [10, 60, 60])
    write_table(wb, 'SLA与重提规则', '审批时效SLA与退回重提规则',
                ['规则编号', '规则内容', '判定口径'], [
                    ['SLA-01', '审批时效按最终层级：L1=4h、L2=8h、L3=24h、L4=48h', '小时制，自计时起点至审批完成时间'],
                    ['SLA-02', '计时起点=首次提交时间；受理重提的方案自重提时间重新起算', '重提方案不以首次提交时间计时'],
                    ['SLA-03', '审批用时≤SLA判定达标，>SLA判定超期', '恰=SLA归上判达标'],
                    ['SLA-04', '待审批方案不计入达标率分母，单列「审批中」；已超SLA的标注「审批中已超期」', '以基准时点2025-12-16 18:00计算已用时长'],
                    ['RZ-01', '退回重提方案须有退回原因与补正说明；补正说明为空或「待补充」→不予受理', '不予受理方案不进入审批路由与金额统计'],
                    ['RZ-02', '受理重提的方案按补正后金额重新判定路由层级，SLA自重提时间起算', '层级与时效均按重提后口径'],
                    ['RZ-03', '重提方案在审批路由总表标注「重提」', '审计追溯用'],
                ], [10, 80, 60])
    write_table(wb, '口径说明', '金额口径说明',
                ['项目', '口径'], [
                    ['方案总金额', '客户补偿价值口径（元）：退款金额+代金券面值+Σ补发SKU零售价×数量+Σ服务补偿折算价值'],
                    ['补发实物成本', '财务成本口径：Σ(采购成本+标准运费)×数量，仅用于UR-03判定，不计入方案总金额'],
                    ['基础层级', '仅按方案总金额判定；升级规则逐条叠加取最高层级'],
                    ['核实结论前置', '仅核实结论=属实/部分属实的工单生成补偿方案（附件01/02对应关系）'],
                ], [16, 96])
    save(wb, os.path.join(ATT, '附件03_审批规则与权限矩阵.xlsx'))

    # ---- 附件04 客户档案与历史 ----
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    hdr = ['客户ID', '客户等级', '历史投诉次数', '累计补偿金额(元)', '客户备注']
    rows = [[k, v[0], v[1], v[2], v[3]] for k, v in CUSTOMERS.items()]
    write_table(wb, '客户档案', f'{BRAND}客户档案与投诉历史（{len(CUSTOMERS)}户）',
                hdr, rows, [10, 10, 14, 16, 50])
    write_table(wb, '口径说明', '客户档案口径说明',
                ['项目', '口径'], [
                    ['客户等级', '普通/VIP/SVIP/黑名单；黑名单客户的补偿方案触发UR-05至少L4'],
                    ['历史投诉次数', '截至2025-12-16 18:00的累计投诉工单数（含本批）；UR-06判定≥4次'],
                    ['累计补偿金额', '历史已审批补偿方案金额合计（元）'],
                ], [16, 96])
    save(wb, os.path.join(ATT, '附件04_客户档案与历史.xlsx'))

    # ---- 附件05 成本与折算参数 ----
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    hdr = ['SKU', '商品名称', '零售价(元)', '采购成本(元)', '标准运费(元)', '补发实物成本(元/件)']
    rows = [[k, v[0], v[1], v[2], v[3], r2(D2(v[2]) + D2(v[3]))] for k, v in SKU.items()]
    write_table(wb, 'SKU参数', '补发商品价格与成本参数（零售价计入方案总金额；成本+运费用于UR-03）',
                hdr, rows, [10, 20, 12, 12, 12, 18])
    hdr2 = ['服务项', '折算价值(元)', '服务成本(元)', '适用场景']
    rows2 = [[k, v[0], v[1], '补偿方案服务补偿项'] for k, v in SVC.items()]
    write_table(wb, '服务参数', '服务补偿折算参数（折算价值计入方案总金额）',
                hdr2, rows2, [20, 14, 12, 30])
    write_table(wb, '口径说明', '折算口径说明',
                ['项目', '口径'], [
                    ['方案总金额', '=退款金额+代金券面值+Σ(零售价×数量)+Σ(服务折算价值)'],
                    ['补发实物成本', '=Σ((采购成本+标准运费)×数量)，仅用于UR-03升级判定'],
                    ['代金券', '按面值计入方案总金额；核销成本由财务另行核算'],
                    ['致歉信', '不产生金额，触发UR-01层级+1'],
                ], [16, 96])
    save(wb, os.path.join(ATT, '附件05_成本与折算参数.xlsx'))

# ============ 生成交付物 ============
def gen_deliverable(plans):
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    routed = [c for c in plans if c['status'] != '不予受理']
    rejected = [c for c in plans if c['status'] == '不予受理']

    # Sheet1 审批路由总表
    hdr = ['方案编号', '关联工单', '客户ID', '客户等级', '受理渠道', '投诉类型', '安全健康类',
           '方案总金额(元)', '基础层级', '升级触发', '最终层级', '审批岗位', 'SLA时限(h)',
           '计时起点', '审批完成时间', '审批用时(h)', 'SLA判定', '状态', '备注']
    rows = []
    for c in plans:
        note = ''
        if c['resub_status'] == '受理重提':
            note = '重提'
        elif c['resub_status'] == '不予受理':
            note = f"退回重提不予受理：{c['ret_reason']}"
        rows.append([c['pid'], c['tk'], c['cust'], c['cust_lv'], c['ch'], c['ctype'],
                     '是' if c['safety'] else '否', c['total'], c['base'],
                     '、'.join(c['ups']) if c['ups'] else '无', c['level'], c['approver'],
                     c['sla_h'], c['submit'].strftime('%Y-%m-%d %H:%M'),
                     c['done'].strftime('%Y-%m-%d %H:%M') if c['done'] else '',
                     c['used_h'] if c['used_h'] is not None else '',
                     c['sla_judge'], c['status'], note])
    write_table(wb, '审批路由总表', f'{BRAND}客户补偿审批路由总表（{len(plans)}张方案，基准时点2025-12-16 18:00）',
                hdr, rows, [10, 10, 9, 9, 11, 17, 11, 13, 9, 16, 8, 20, 10, 17, 17, 11, 12, 9, 30])

    # Sheet2 分级路由汇总
    lv_rows = []
    grand_cnt = grand_amt = 0
    for lv in LEVEL_ORDER:
        g = [c for c in routed if c['level'] == lv]
        amt = r2(sum(c['total'] for c in g))
        done_g = [c for c in g if c['status'] == '已完成']
        pass_g = [c for c in done_g if c['sla_judge'] == '达标']
        avg_h = round(sum(c['used_h'] for c in done_g) / len(done_g), 2) if done_g else ''
        lv_rows.append([lv, LEVELS[lv]['name'], LEVELS[lv]['approver'], len(g), amt,
                        len(done_g), len(pass_g),
                        pct(len(pass_g) / len(done_g)) if done_g else '—', avg_h])
        grand_cnt += len(g); grand_amt += amt
    lv_rows.append(['合计', '—', '—', grand_cnt, r2(grand_amt),
                    sum(1 for c in routed if c['status'] == '已完成'),
                    sum(1 for c in routed if c['sla_judge'] == '达标'), '', ''])
    lv_rows.append(['不予受理', '—', '—', len(rejected), r2(sum(c['total'] for c in rejected)), 0, 0, '—', ''])
    write_table(wb, '分级路由汇总', '按最终审批层级汇总（金额=方案总金额，客户补偿价值口径）',
                ['层级', '层级名称', '审批岗位', '方案数', '金额合计(元)', '已完成审批', 'SLA达标', '达标率', '平均用时(h)'],
                lv_rows, [8, 22, 22, 9, 14, 12, 10, 10, 12])

    # Sheet3 升级触发明细
    hdr3 = ['规则编号', '升级规则', '命中方案数', '命中方案明细']
    rows3 = []
    for code, desc in UPGRADE_RULES.items():
        hit = [c for c in routed if code in c['ups']]
        detail = '；'.join(f"{c['pid']}({c['tk']},{c['total']}元,{c['base']}→{c['level']})" for c in hit)
        rows3.append([code, desc, len(hit), detail])
    write_table(wb, '升级触发明细', '特殊条款升级规则命中明细（UR-01为+1级，其余为最低层级要求）',
                hdr3, rows3, [10, 56, 11, 100])

    # Sheet4 退回重提判例
    hdr4 = ['方案编号', '关联工单', '首次提交时间', '退回原因', '补正说明', '重提时间',
            '受理判定', '计时起点', '审批完成时间', '审批用时(h)', 'SLA判定']
    rows4 = []
    for c in plans:
        if c['resub_status']:
            rows4.append([c['pid'], c['tk'], c['first_submit'].strftime('%Y-%m-%d %H:%M'),
                          c['ret_reason'], c['fix_text'] or '（空）',
                          c['resub_time'].strftime('%Y-%m-%d %H:%M'),
                          c['resub_status'], c['submit'].strftime('%Y-%m-%d %H:%M'),
                          c['done'].strftime('%Y-%m-%d %H:%M') if c['done'] else '',
                          c['used_h'] if c['used_h'] is not None else '', c['sla_judge']])
    write_table(wb, '退回重提判例', '退回重提方案补正判例（RZ-01~03）', hdr4, rows4,
                [10, 10, 18, 26, 50, 18, 11, 18, 18, 12, 12])

    # Sheet5 SLA达标分析
    hdr5 = ['层级', '已完成方案数', '达标', '超期', '达标率', '超期方案明细']
    rows5 = []
    for lv in LEVEL_ORDER:
        g = [c for c in routed if c['level'] == lv and c['status'] == '已完成']
        ok = [c for c in g if c['sla_judge'] == '达标']
        over = [c for c in g if c['sla_judge'] == '超期']
        detail = '；'.join(f"{c['pid']}({c['used_h']}h>SLA{c['sla_h']}h)" for c in over)
        rows5.append([lv, len(g), len(ok), len(over),
                      pct(len(ok) / len(g)) if g else '—', detail])
    pend = [c for c in routed if c['status'] == '待审批']
    rows5.append(['审批中', len(pend), '—', '—', '—',
                  '；'.join(f"{c['pid']}({c['level']},已用{c['used_h']}h,{c['sla_judge']})" for c in pend)])
    write_table(wb, 'SLA达标分析', '分级SLA达标分析（SLA-01~04；达标率分母=已完成审批方案）',
                hdr5, rows5, [8, 14, 8, 8, 10, 90])

    # Sheet6 口径说明
    write_table(wb, '口径说明', '审批口径与数据血缘说明',
                ['口径项', '公式/定义', '数据来源'], [
                    ['方案总金额', '退款+代金券面值+Σ补发SKU零售价×数量+Σ服务补偿折算价值', '附件02申请组件×附件05参数'],
                    ['基础层级', '≤200→L1；>200且≤1000→L2；>1000且≤5000→L3；>5000→L4（左开右闭）', '附件03金额路由规则'],
                    ['升级判定', 'UR-01致歉信+1级；UR-02安全类≥L3；UR-03补发成本≥500→≥L3；UR-04服务折算≥100→≥L2；UR-05黑名单→≥L4；UR-06历史投诉≥4→≥L3', '附件03升级规则+附件01/04'],
                    ['退回重提', '补正说明为空或「待补充」→不予受理；受理重提SLA自重提时间起算', '附件02+附件03 RZ规则'],
                    ['SLA判定', '用时=审批完成-计时起点；≤SLA达标；待审批不计入达标率', '附件02审批完成时间+附件03 SLA'],
                    ['金额统计', '分级汇总金额=方案总金额合计；不予受理方案不计入路由统计', '本表各sheet'],
                ], [16, 80, 50])
    save(wb, os.path.join(DEL, '补偿审批路由与执行报告.xlsx'))

# ============ stats.json ============
def build_stats(plans):
    routed = [c for c in plans if c['status'] != '不予受理']
    rejected = [c for c in plans if c['status'] == '不予受理']
    done = [c for c in routed if c['status'] == '已完成']
    pend = [c for c in routed if c['status'] == '待审批']
    lv_dist = Counter(c['level'] for c in routed)
    lv_amt = {lv: r2(sum(c['total'] for c in routed if c['level'] == lv)) for lv in LEVEL_ORDER}
    up_cnt = Counter()
    for c in routed:
        for u in c['ups']:
            up_cnt[u] += 1
    sla_over = [c for c in done if c['sla_judge'] == '超期']
    stats = dict(
        tid=TID,
        scenario='棉朵BloomBaby双12大促后客户投诉补偿方案审批批次',
        window='工单受理2025-12-01~12-13，方案提交2025-12-02~12-15，审批基准时点2025-12-16 18:00',
        ticket_count=len(TICKETS),
        plan_count=len(plans),
        routed_count=len(routed),
        rejected_count=len(rejected),
        done_count=len(done),
        pending_count=len(pend),
        channel_dist=dict(Counter(c['ch'] for c in routed)),
        ctype_dist=dict(Counter(c['ctype'] for c in routed)),
        level_dist=dict(lv_dist),
        level_amount=dict(lv_amt),
        total_amount=r2(sum(c['total'] for c in routed)),
        rejected_amount=r2(sum(c['total'] for c in rejected)),
        upgrade_hit=dict(sorted(up_cnt.items())),
        upgrade_detail={u: [c['pid'] for c in routed if u in c['ups']] for u in UPGRADE_RULES},
        sla=dict(
            total_done=len(done),
            pass_cnt=sum(1 for c in done if c['sla_judge'] == '达标'),
            over_cnt=len(sla_over),
            over_list=[dict(pid=c['pid'], tk=c['tk'], level=c['level'], used_h=c['used_h'], sla_h=c['sla_h']) for c in sla_over],
            pending=[dict(pid=c['pid'], tk=c['tk'], level=c['level'], used_h=c['used_h'], sla_judge=c['sla_judge']) for c in pend],
            per_level={lv: dict(
                done=sum(1 for c in done if c['level'] == lv),
                ok=sum(1 for c in done if c['level'] == lv and c['sla_judge'] == '达标'),
                over=sum(1 for c in done if c['level'] == lv and c['sla_judge'] == '超期'),
            ) for lv in LEVEL_ORDER},
        ),
        resubmit=dict(
            total=sum(1 for c in plans if c['resub_status']),
            accepted=[c['pid'] for c in plans if c['resub_status'] == '受理重提'],
            rejected=[c['pid'] for c in plans if c['resub_status'] == '不予受理'],
        ),
        boundary=dict(
            amount_200_L1=[c['pid'] for c in routed if c['total'] == 200.00],
            amount_200_01_L2=[c['pid'] for c in routed if c['total'] == 200.01],
            amount_1000_L2=[c['pid'] for c in routed if c['total'] == 1000.00],
            amount_999_99=[c['pid'] for c in routed if c['total'] == 999.99],
            amount_5000_L3=[c['pid'] for c in routed if c['total'] == 5000.00],
            amount_5000_01_L4=[c['pid'] for c in routed if c['total'] == 5000.01],
            resend_cost_500=[c['pid'] for c in routed if c['resend_cost'] == 500.00],
            svc_value_100=[c['pid'] for c in routed if c['svc_value'] == 100.00],
            svc_value_80=[c['pid'] for c in routed if c['svc_value'] == 80.00],
            hist_4=[c['pid'] for c in routed if c['hist'] == 4],
            hist_3=[c['pid'] for c in routed if c['hist'] == 3],
        ),
        routed_detail=[dict(pid=c['pid'], tk=c['tk'], cust=c['cust'], ch=c['ch'], ctype=c['ctype'],
                            safety=c['safety'], total=c['total'], base=c['base'], ups=c['ups'],
                            level=c['level'], sla_h=c['sla_h'], used_h=c['used_h'],
                            sla_judge=c['sla_judge'], status=c['status'],
                            resub=c['resub_status']) for c in plans],
    )
    return stats

def main():
    plans = build_plans()
    print('plans=', len(plans))
    print('level_dist=', dict(Counter(c['level'] for c in plans if c['status'] != '不予受理')))
    print('status=', dict(Counter(c['status'] for c in plans)))
    print('sla_over=', [(c['pid'], c['tk'], c['level'], c['used_h'], c['sla_h']) for c in plans if c['sla_judge'] == '超期'])
    print('pending=', [(c['pid'], c['tk'], c['level'], c['used_h'], c['sla_judge']) for c in plans if c['status'] == '待审批'])
    print('rejected=', [(c['pid'], c['tk']) for c in plans if c['status'] == '不予受理'])
    print('resubmit_accepted=', [c['pid'] for c in plans if c['resub_status'] == '受理重提'])
    print('total_amount=', r2(sum(c['total'] for c in plans if c['status'] != '不予受理')))
    for c in plans:
        flag = ' <== CHECK' if (c['total'] in (200.0, 200.01, 1000.0, 999.99, 5000.0, 5000.01)
                               or c['resend_cost'] in (500.0,) or c['svc_value'] in (80.0, 100.0)) else ''
        print(f"  {c['pid']} {c['tk']} {c['cust']}({c['cust_lv']},h{c['hist']}) {c['ch']} {c['ctype'][:12]} "
              f"tot={c['total']} base={c['base']} ups={','.join(c['ups']) or '-'} -> {c['level']} "
              f"used={c['used_h']} {c['sla_judge']} {c['status']}{flag}")
    gen_attachments(plans)
    gen_deliverable(plans)
    stats = build_stats(plans)
    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('stats ->', sp)

if __name__ == '__main__':
    main()
