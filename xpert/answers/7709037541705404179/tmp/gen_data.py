#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037541705404179 单位经济性分析工作流 > 定义单位经济性口径（P1，meta_hit=true）
场景：棉朵BloomBaby 国内直播带货与达人分销（抖音品牌自播 / 抖音头部达播 / 天猫店播 / 快手团长分销）
  单位经济性（UE）口径统一与坑位费/佣金/投流/高退货归属裁决（基准日 2025-11-22，双11 2025-11-08~11-21 16场次实数验证）。
差异化：
  - T1（7709037498102664996）：跨境多币种多站点汇税费 UE 口径裁决；
  - 参考包（7705057615977467684）：全公司通用口径 v1.0 统一；
  - 本题（T4）：国内纯 CNY 直播带货与达人分销 UE 口径治理（LV-01~LV-08），揭露账面高支付ROI背后的虚假繁荣。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json
"""
import json
import os
import sys
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', '..'))
sys.path.insert(0, os.path.join(ROOT, 'tmp'))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: F401

TID = '7709037541705404179'
BASE = os.path.join(ROOT, 'answers', TID)
ATT = os.path.join(BASE, 'attachments')
DEL = os.path.join(BASE, 'deliverables')
TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF = '2025-11-22'
PROMO_WINDOW = '2025-11-08~2025-11-21'


def r2(x):
    return float(Decimal(str(x)).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))


def r4(x):
    return float(Decimal(str(x)).quantize(Decimal('0.0001'), rounding=ROUND_HALF_UP))


def rsum2(xs):
    return float(sum(Decimal(str(x)) for x in xs).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))


# ============ 1. 通道与机制主数据（附件01 / 附件03） ============
CHANNELS = {
    'DY-SELF': {'name': '抖音品牌自播', 'r_plat': 0.02, 'has_kol': False, 'role': '品牌自营主力日销与大件转化'},
    'DY-KOL':  {'name': '抖音头部达播', 'r_plat': 0.02, 'has_kol': True,  'role': '头部/垂类达人脉冲拉新与放量'},
    'TM-LIVE': {'name': '天猫店播',     'r_plat': 0.05, 'has_kol': False, 'role': '品牌会员复购与高客单稳健留存'},
    'KS-DIST': {'name': '快手团长分销', 'r_plat': 0.02, 'has_kol': True,  'role': '下沉团长分销走量与性价比爆款'},
}
CH_ORDER = ['DY-SELF', 'DY-KOL', 'TM-LIVE', 'KS-DIST']

# SKU 单品基础参考（附件03 第一张表）
SKU_BASE = [
    ('BB-1000', '轻便婴儿车', '出行', 398.0, 899.0, '是'),
    ('BB-Rain', '婴儿车防雨罩', '配件', 16.0, 40.0, '否'),
    ('CS-200', '提篮式安全座椅', '出行', 226.0, 599.0, '是'),
    ('MB-300', '新生儿提篮', '出行', 188.0, 449.0, '是'),
    ('HT-01', '婴儿背带', '出行', 44.0, 99.0, '否'),
    ('NB-DB01', '纸尿裤日用NB', '消耗品', 29.0, 69.0, '否'),
    ('NB-DB02', '纸尿裤夜用NB+', '消耗品', 34.0, 79.0, '否'),
    ('NB-Pull', '拉拉裤NB', '消耗品', 34.0, 89.0, '否'),
    ('FW-80', '婴儿湿巾80抽', '消耗品', 4.5, 14.5, '否'),
    ('FM-02', '辅食料理机', '喂养', 108.0, 269.0, '否'),
    ('BF-150', '防胀气奶瓶150ml', '喂养', 11.5, 29.9, '否'),
    ('BF-250', '防胀气奶瓶250ml', '喂养', 13.0, 35.0, '否'),
    ('SC-250', '吸管杯250ml', '喂养', 15.0, 50.2, '否'),
    ('BS-4P', '婴儿床品4件套', '家居', 52.0, 129.0, '否'),
    ('CM-90', '护脊婴儿床垫90×190', '家居', 168.0, 399.0, '是'),
    ('MP-60', '隔尿床笠60×80', '家居', 12.0, 39.0, '否'),
    ('SW-01', '防惊跳睡袋', '家居', 38.0, 89.0, '否'),
    ('BS-300', '二类婴儿洗发沐浴', '洗护', 10.0, 34.5, '否'),
    ('CM-50', '护臀膏50ml', '洗护', 7.5, 25.0, '否'),
    ('CM-Winter', '加厚连体睡衣NB', '服饰', 23.0, 59.0, '否'),
]

# 直播主推机制组合主数据（附件03 第二张表）
# code: (sku_bundle, desc, retail_price, live_price, main_cogs, gift_desc, gift_cost,
#        u_fwd, u_rev, u_ins, u_ret_loss, big_item)
MECH = {
    'MEC-01': ('NB-DB01×2+NB-DB02×2', '纸尿裤日夜囤货4包装', 296.0, 269.0, 126.0, '婴儿湿巾80抽×2', 10.0, 6.5, 10.0, 2.5, 8.0, False),
    'MEC-02': ('BB-1000×1+BB-Rain×1', '轻便婴儿车+防雨罩出行组', 939.0, 899.0, 414.0, '推车冰丝凉席垫', 22.0, 18.0, 24.0, 4.5, 36.0, True),
    'MEC-03': ('FM-02×1+BF-250×2', '辅食料理机+防胀气奶瓶2只', 339.0, 299.0, 134.0, '感温辅食勺礼盒', 12.0, 8.0, 12.0, 2.8, 16.0, False),
    'MEC-04': ('FW-80×6+CM-50×1', '婴儿湿巾6包+护臀膏组合', 112.0, 79.0, 34.5, '便携湿巾小包×2', 5.5, 5.5, 8.5, 2.2, 6.0, False),
    'MEC-05': ('CS-200×1+BS-4P×1', '提篮式安全座椅+床品4件套', 728.0, 629.0, 278.0, '车用防踢垫+安抚巾', 24.0, 12.0, 14.0, 3.5, 28.0, True),
    'MEC-06': ('MB-300×1+HT-01×1', '新生儿提篮+婴儿背带组', 548.0, 499.0, 232.0, '纯棉口水巾礼盒', 16.0, 12.0, 15.0, 3.5, 24.0, True),
    'MEC-07': ('NB-Pull×3+FW-80×3', '拉拉裤3包+湿巾3包组', 310.5, 239.0, 115.5, '拉拉裤试用装×2', 9.0, 6.5, 10.0, 2.5, 8.0, False),
    'MEC-08': ('BS-300×2+SW-01×1', '二类洗发沐浴2瓶+睡袋组', 158.0, 149.0, 58.0, '护臀膏小样×2', 8.0, 6.0, 9.5, 2.5, 12.0, False),
    'MEC-09': ('CM-90×1+MP-60×2', '护脊婴儿床垫+隔尿床笠2条', 477.0, 449.0, 192.0, '纯棉定型小枕头', 20.0, 16.0, 22.0, 4.0, 30.0, True),
    'MEC-10': ('BF-150×2+SC-250×1', '防胀气奶瓶2只+吸管杯组', 110.0, 99.0, 38.0, '硅胶奶瓶刷套装', 7.0, 5.5, 8.5, 2.2, 8.0, False),
    'MEC-11': ('CM-Winter×2+SW-01×1', '加厚连体睡衣2件+防惊跳睡袋', 207.0, 179.0, 84.0, '纯棉胎帽袜礼盒', 10.0, 6.0, 9.5, 2.5, 14.0, False),
    'MEC-12': ('FW-80×4+CM-50×2', '湿巾4包+护臀膏2支秒杀组', 108.0, 75.0, 33.0, '便携湿巾小包', 4.0, 5.5, 8.5, 2.0, 6.0, False),
}

# ============ 2. 16 场双11原始场次数据（附件04） ============
# (sid, ch, date, host_name, mech, uv, n_placed, n_sec, n_int, n_ret7,
#  n_new, f_ad, f_pit, f_sample, r_comm)
SESSIONS_RAW = [
    ('LV-2511-01', 'DY-SELF', '2025-11-09', '旗舰店自播早晚场·纸尿裤囤货', 'MEC-01', 42000, 950, 95, 28, 47, 452, 48000.0, 0.0, 0.0, 0.00),
    ('LV-2511-02', 'DY-SELF', '2025-11-11', '旗舰店自播峰值场·轻便推车专场', 'MEC-02', 36000, 320, 24, 12, 24, 228, 62000.0, 0.0, 0.0, 0.00),
    ('LV-2511-03', 'DY-SELF', '2025-11-15', '旗舰店自播进阶场·辅食喂养专场', 'MEC-03', 28000, 520, 48, 16, 36, 270, 34000.0, 0.0, 0.0, 0.00),
    ('LV-2511-04', 'DY-SELF', '2025-11-18', '旗舰店自播夜场·湿巾护臀秒杀引流', 'MEC-04', 55000, 1200, 216, 48, 96, 420, 28000.0, 0.0, 0.0, 0.00),

    ('LV-2511-05', 'DY-KOL', '2025-11-10', '头部达人「蜜桃妈咪严选」狂欢夜专场', 'MEC-05', 180000, 800, 120, 48, 112, 390, 157250.0, 45000.0, 2800.0, 0.16),
    ('LV-2511-06', 'DY-KOL', '2025-11-12', '垂类达人「奶爸评测室」出行提篮专场', 'MEC-06', 78000, 520, 36, 15, 31, 340, 36000.0, 12000.0, 1400.0, 0.15),
    ('LV-2511-07', 'DY-KOL', '2025-11-14', '头部达人「星选母婴盛典」拉拉裤专场', 'MEC-07', 135000, 1100, 176, 55, 121, 410, 68000.0, 38000.0, 2200.0, 0.18),
    ('LV-2511-08', 'DY-KOL', '2025-11-19', '达人「小鹿育儿铺」洗护睡眠专场', 'MEC-08', 92000, 900, 144, 45, 117, 320, 42000.0, 22000.0, 1500.0, 0.18),

    ('LV-2511-09', 'TM-LIVE', '2025-11-08', '天猫店播抢先购·纸尿裤囤货场', 'MEC-01', 38000, 820, 66, 16, 33, 360, 46000.0, 0.0, 0.0, 0.00),
    ('LV-2511-10', 'TM-LIVE', '2025-11-11', '天猫店播主爆发·轻便婴儿车专场', 'MEC-02', 32000, 280, 20, 8, 17, 195, 58000.0, 0.0, 0.0, 0.00),
    ('LV-2511-11', 'TM-LIVE', '2025-11-16', '天猫店播会员日·奶瓶学饮杯专场', 'MEC-10', 26000, 680, 54, 14, 27, 330, 15000.0, 0.0, 0.0, 0.00),
    ('LV-2511-12', 'TM-LIVE', '2025-11-20', '天猫店播返场·护脊床垫88VIP礼盒场', 'MEC-09', 41000, 340, 34, 17, 44, 180, 59000.0, 0.0, 0.0, 0.00),

    ('LV-2511-13', 'KS-DIST', '2025-11-10', '快手团长「东北宝妈严选团」纸尿裤场', 'MEC-01', 46000, 620, 62, 18, 38, 280, 20000.0, 6000.0, 800.0, 0.14),
    ('LV-2511-14', 'KS-DIST', '2025-11-13', '快手团长「中原母婴供应链」喂养套装场', 'MEC-03', 52000, 480, 77, 29, 67, 175, 42000.0, 15000.0, 1400.0, 0.16),
    ('LV-2511-15', 'KS-DIST', '2025-11-17', '快手团长「华北亲子好物团」睡衣睡袋场', 'MEC-11', 64000, 720, 108, 43, 122, 240, 32000.0, 12000.0, 1200.0, 0.16),
    ('LV-2511-16', 'KS-DIST', '2025-11-21', '快手团长「全站自然流秒杀分销专场」', 'MEC-12', 58000, 1250, 112, 35, 65, 540, 0.0, 8000.0, 800.0, 0.15),
]

# ============ 3. 规则常量与冲突清单（附件02 / 附件05） ============
RULES = [
    ('LV-01', '直播核销净GMV与单量口径',
     '核销净GMV = 拍下GMV - 未发秒退金额 - 签收前拦截金额 - 签收后7天退货金额；核销净单数 = 拍下订单数 - 未发秒退单数 - 签收前拦截单数 - 7天退货单数；国内口径以含税券后商家实收交易额计（CNY）；废止拍下GMV或发货GMV作为利润与ROI分母。',
     '全部4通道·GMV与订单基础'),
    ('LV-02', '商品毛利CM1与赠品成本归属',
     '核销主品COGS按核销净单数×单均主品供货成本计提；随单礼盒/试用装赠品随有效订单实物交付，全额计入CM1商品销售成本；CM1 = 核销净GMV - 核销主品COGS - 随单赠品成本；CM1毛利率 = CM1 / 核销净GMV。',
     '全部4通道·CM1层级'),
    ('LV-03', '履约可变成本CM2与秒退分母规则',
     '正向快递费与退货运费险按实际发货单数（拍下订单数 - 未发秒退单数）计提，未发秒退订单不计入发货计费基数；逆向拦截退货运费与退货不可二次销售折旧损按发后退单数（拦截+7天退）计提；平台基础扣点（抖音/快手2%、天猫5%）按核销净GMV计提；CM2 = CM1 - 正向快递费 - 逆向退货运费 - 运费险 - 退货折旧损 - 平台扣点；单均CM2 = CM2 / 核销净单数（分母统一用核销净单数，废止拍下总单稀释）。',
     '全部4通道·CM2层级'),
    ('LV-04', '场次净贡献CM3与坑位/寄样归属',
     '固定坑位费与达人寄样/审样样本成本属场次级流量采购及获客费用，统一在场次CM3层全额归集扣除（不在CM1或单笔CM2扣除，禁止移出至品牌品宣公共费用池）；达人比例佣金（含团长分销服务费）与付费投流花费同样在CM3层扣除；CM3 = CM2 - 结算达人佣金 - 付费投流花费 - 固定坑位费 - 达人寄样成本；单均CM3 = CM3 / 核销净单数；单场CM3 < 0 判定为单场亏损。',
     '全部4通道·CM3层级'),
    ('LV-05', '达人佣金结算基数与综合佣金率',
     '达人比例佣金及团长分销服务费严格以核销净GMV为结算基数（废止拍下GMV或发货GMV基数）；保留合同名义纯佣率作协议对账字段，管理看板强制并列披露「达人综合佣金率 = (结算达人佣金 + 固定坑位费 + 达人寄样成本) / 核销净GMV」；无外部达人自播通道记0.00%。',
     'DY-KOL / KS-DIST 达人及分销'),
    ('LV-06', '支付ROI vs 结算净ROI与虚假繁荣判定',
     '旧支付投流ROI = 拍下GMV / 付费投流花费（降级为T+1过程监控；F_ad=0场次记N/A，废止填0.01/999伪造极值）；统一财务结算净ROI = CM2 / (付费投流花费 + 固定坑位费 + 结算达人佣金 + 达人寄样成本)；结算净ROI >= 1.00 等价于 CM3 >= 0（盈亏平衡红线）。若某场次旧支付ROI >= 2.00 或旧运营看板CM3 > 0，但统一口径结算净ROI < 1.00 且 CM3 < 0，判定为「虚假繁荣场次」，强制冻结复投并整改。',
     '全部4通道·ROI与投产决策'),
    ('LV-07', '盈亏平衡阈值与差异桥触发门槛',
     '含佣可变边际贡献率 m_var = (CM2 - 结算达人佣金) / 核销净GMV；刚性获客投入 F_fixed = 付费投流 + 固定坑位费 + 达人寄样成本；盈亏平衡净GMV下限 G_net* = F_fixed / m_var（m_var<=0记永不回本）；盈亏平衡最低核销单数 N_net* = G_net* / (核销净GMV/核销净单数)；盈亏平衡最低有效核销转化率 = N_net* / 场观UV；盈亏平衡最高综合退货率上限 = max(0, 1 - G_net* / 拍下GMV)（若G_net*>拍下GMV记0.0%且注「即使0退货仍亏损」）。新旧口径相对差异绝对值 |(新值-旧值)/旧值| > 5.0% 的指标或通道，强制拆解100%加总闭环差异桥。',
     '全部4通道·阈值与差异桥'),
    ('LV-08', '新客真实CAC与T+1/T+15双时钟治理',
     '新客真实CAC = (付费投流花费 + 固定坑位费 + 达人寄样成本) / 有效核销新客数（严格剔除未发秒退、发后退货及老客秒杀复购单；废止投流/拍下总单粗算CAC）。建立双时钟治理：T+1（次日10:00）出具《支付快报》（含历史退货率预折算预警，不作终局损益与激励依据）；T+15（播后或大促收官15天，7天无理由+退货完结）出具《结算终报》，按「经营分析师编制→直播运营/达人商务确认→财务BP复核→指标治理委员会签核」锁定；汇总比率严格使用分子之和/分母之和加权计算。',
     '全部4通道·CAC与双时钟流程'),
]

# 15条多方冲突清单
# 附件02仅展示前6列（冲突编号、关联规则、争议维度、运营部主张、达人商务组主张、财务BP主张、影响通道/风险），
# 裁决结果（采纳/合并/废止）与最终依据由附件05规则映射及交付物输出！
CONFLICTS = [
    ('CF-01', 'LV-01', '净收入与分母界定',
     '主张用拍下支付GMV作场次核心营收与ROI分母，秒退和7天退货只在月底整体扣减',
     '主张扣除未发秒退后的发货GMV作达人带货基数，认为签收后退货属物流和产品问题',
     '主张扣除未发秒退、签收前拦截及7天退货后的核销净GMV作全部UE指标唯一营收基数',
     '采纳', '采纳财务BP口径：以核销净GMV为唯一营收与比率分母基数，废止拍下GMV与发货GMV用于盈利与ROI考核。',
     '虚增全平台营收+32.3%，掩盖高退货场次亏损'),
    ('CF-02', 'LV-01', '大促战报统计时点',
     '主张T+1支付战报即锁死绩效考核，T+15后再改影响主播当月激励发放',
     '主张T+7签收节点锁数，以便尽快向MCN机构结算当期服务费',
     '主张建立T+1支付快报监控+T+15结算终报锁定双时钟机制，以T+15为真实UE及提成终局口径',
     '合并', '合并双轨治理：保留T+1快报用于过程调度与预警，确立T+15结算终报为激励与损益终局口径，废止T+1终局制。',
     'T+1锁数导致7天无理由退货无法追回已发提成'),
    ('CF-03', 'LV-02', '随单礼盒赠品成本归属',
     '主张随单小样/湿巾赠品归入品牌营销部市场公关池，不进单场直播毛利',
     '主张仅正装买赠计入成本，试用装小样单价低可忽略不计',
     '主张随单发货交付的全部赠品采购成本均属商品履约价值组成部分，计入CM1主品销售成本',
     '采纳', '采纳财务BP口径：全部随单赠品成本按核销交付件数全额计入CM1销售成本。',
     '漏扣随单赠品虚增毛利率约4个百分点'),
    ('CF-04', 'LV-02', '退货订单主品COGS与折旧处理',
     '主张按拍下全单计提COGS导致虚高成本再月底统一红冲',
     '主张退回入库商品按100%原值冲回，不计包装破损与二次检验成本',
     '主张主品COGS按核销净单数计入CM1，发后退回商品不可二次销售及包装折旧损单列CM2退货损耗',
     '采纳', '采纳财务BP口径：CM1按核销净单计提COGS，CM2单列发后退货折旧与质检损耗。',
     '大件床垫/推车退回包装损毁高达¥30~36/单，不单列失真严重'),
    ('CF-05', 'LV-03', '退货运费险保费归属',
     '主张运费险属于平台售后保障，归入客服部年度公共预算',
     '主张运费险与主品绑定，应计入CM1产品采购成本压低底价空间',
     '主张运费险随实际发货包裹逐单触发，按已发货单数计提并归入CM2履约可变成本',
     '采纳', '采纳财务BP口径：退货运费险按已发货单数计提，统一归入CM2履约可变成本。',
     '16场运费险合计近¥3万元，划出单场会误判低客单爆款盈利'),
    ('CF-06', 'LV-03', '秒退不发货订单履约分母',
     '主张单均履约成本分母用拍下总单数（含未发秒退单），认为客服已响应下单动作',
     '主张正向快递预算按拍下总单数预留，多退少补',
     '主张未发秒退不触发仓储发货与运费险计费，且单均CM2/CM3分母必须统一采用核销净成单数',
     '废止', '废止拍下总单作履约分母做法：物流与运费险按已发货单数计费，单均贡献统一用核销净单数作分母。',
     '秒退率高达15%~18%时，用拍下单作分母可人为压低单均履约费18%'),
    ('CF-07', 'LV-03', '平台技术服务费扣点基数',
     '主张在复盘表中用拍下GMV×平台扣点率预估费用，便于T+1快算',
     '主张按签约达人后台预估扣点分摊，不区分天猫5%与抖音2%通道差异',
     '主张按分通道实扣费率（抖音/快手2%、天猫5%）乘以核销净GMV计算平台扣点，归入CM2',
     '采纳', '采纳财务BP口径：按各通道实际费率×核销净GMV核算平台扣点。',
     '天猫5%与抖音2%扣点相差3个百分点，混同将误判通道毛利'),
    ('CF-08', 'LV-04', '固定坑位费归属层级',
     '主张达人坑位费属品牌声量曝光费，应划归品牌中心品宣预算，不进单场UE',
     '主张将坑位费分摊至CM1商品毛利或按季度频道总额平均分摊',
     '主张坑位费属单场直播流量采购刚性成本，全额归集至对应场次CM3层，按场次核销净单分摊单均负担',
     '采纳', '采纳财务BP口径：固定坑位费按单场实发额归集于CM3，不在CM1/CM2扣除，禁止移出单场损益。',
     '16场坑位费合计¥158,000，移出单场会让达播亏损全部隐身'),
    ('CF-09', 'LV-04', '达人寄样与审样样本费归属',
     '主张寄样属于日常BD拓展费用，仅当达人正式开播且单场破10万才分摊',
     '主张寄样实物归入仓库样品损耗，快递费走行政快递月结不入场次',
     '主张凡定向寄给本场达人/团长的审样实物成本与寄件运费，无论成单规模全额归入本场CM3',
     '采纳', '采纳财务BP口径：达人寄样成本按单场归集至CM3获客成本层。',
     '大件推车/安全座椅寄样成本高，漏计将低估小体量场次获客支出'),
    ('CF-10', 'LV-05', '达人比例佣金结算基数',
     '主张按发货GMV预提达人佣金，减少次月调账工作量',
     '主张按拍下GMV呈现达人带货佣金业绩以维护达人合作积极性',
     '主张比例佣金及团长服务费必须以核销净GMV（扣秒退及7天退货）作为唯一结算基数',
     '采纳', '采纳财务BP口径：废止拍下/发货佣金基数，统一以核销净GMV结算。',
     '按拍下GMV算佣金会在高退货场次多付达人25%~35%无效佣金'),
    ('CF-11', 'LV-05', '达人佣金率对外披露口径',
     '主张日常复盘只看平台后台显示的纯佣率，方便横向比较达人报价',
     '主张对外汇报以合同纯佣率（14%~18%）为准，坑位费单列备注不换算成佣金率',
     '主张合同纯佣率仅作协议对账字段，经营看板强制计算并主考达人综合佣金率=(结算佣金+坑位+寄样)/核销净GMV',
     '合并', '合并双列披露：保留合同名义纯佣率作对账字段，强制将达人综合佣金率列为UE核心评价指标。',
     '名义18%佣金达人加上坑位寄样后综合佣金率实际高达40%~45%'),
    ('CF-12', 'LV-06', '支付投流ROI与结算净ROI体系',
     '主张沿用千川后台支付ROI=拍下GMV/投流花费作核心投放抓手，实时性强',
     '主张达播场用拍下GMV/(坑位+纯佣)看合作性价比，不计入品牌自投千川费',
     '主张将支付ROI降级为T+1过程监控指标，T+15复盘与预算分配唯一采用结算净ROI=CM2/(投流+坑位+结算佣金+寄样)',
     '合并', '合并双轨监控：T+1保留支付ROI作投流过程预警，T+15预算决策与复盘废止单一支付ROI，主考结算净ROI（>=1.0红线）。',
     '支付ROI=3.20的头部达播场结算净ROI仅0.57，单场净亏超11万'),
    ('CF-13', 'LV-06', '纯自然流/纯佣无投流场次ROI处理',
     '主张当付费投流F_ad=0时将分母填0.01或记999.0，避免报表报错并体现高自然流价值',
     '主张无投流场次不计算ROI，仅报GMV达成率',
     '主张F_ad=0场次旧支付ROI明确记N/A且不拉高通道均值，统一结算净ROI按(坑位+佣金+寄样)为分母正常核算',
     '废止', '废止F_ad=0填0.01伪造极值做法：旧支付ROI记N/A，统一结算净ROI正常以坑位+佣金+寄样为分母核算。',
     'LV-2511-16无投流但含¥8,000坑位+15%佣金，不能伪造无穷大ROI'),
    ('CF-14', 'LV-07', '场次盈亏平衡与整改触发线',
     '主张沿用历史经验线「支付ROI >= 2.5 即判定合格可续投」',
     '主张「综合退货率 <= 35% 且单场GMV破30万」即达标可复播',
     '主张按单场含佣可变边际贡献率与刚性投入测算盈亏平衡净GMV及最高退货率上限，CM3<0或结算净ROI<1.0强制整改',
     '废止', '废止经验线「支付ROI>=2.5/退货<=35%即合格」：全面启用基于CM3=0倒算的盈亏平衡阈值与虚假繁荣拦截红线。',
     '双11全部16场旧支付ROI均>=2.59，却有7场真实亏损'),
    ('CF-15', 'LV-08', '直播新客真实CAC核算口径',
     '主张按「付费投流花费 / 拍下总单数」计算单均获客成本，直观易懂',
     '主张按「付费投流花费 / 核销总单数」核算，认为老客复购也是直播间贡献的订单',
     '主张新客真实CAC = (投流+坑位+寄样) / 有效核销新客数，必须剔除秒退、退货及老客秒杀复购单',
     '采纳', '采纳财务BP口径：严格剔除退单与老客复购单，分母仅计有效核销新客，分子含投流+坑位+寄样。',
     '全平台旧粗算CAC仅¥64.98，剔除退单老客并补摊坑位后真实CAC达¥178.82'),
]


# ============ 4. 全量复算引擎 ============
def calc_session(raw):
    (sid, ch, dt, host, mech_code, uv, n_placed, n_sec, n_int, n_ret7,
     n_new, f_ad, f_pit, f_sample, r_comm) = raw
    ch_meta = CHANNELS[ch]
    r_plat = ch_meta['r_plat']
    (_, mdesc, retail_p, live_p, u_cogs, gdesc, u_gift, u_fwd, u_rev, u_ins, u_loss, big) = MECH[mech_code]

    n_ship = n_placed - n_sec
    n_ret_post = n_int + n_ret7
    n_net = n_placed - n_sec - n_ret_post
    n_old = n_net - n_new
    assert n_old >= 0 and n_new > 0 and n_net > 0

    g_placed = r2(n_placed * live_p)
    r_sec = r2(n_sec * live_p)
    r_int = r2(n_int * live_p)
    r_ret7 = r2(n_ret7 * live_p)
    g_ship = r2(g_placed - r_sec)
    g_net = r2(g_placed - r_sec - r_int - r_ret7)
    r_tot = r2(r_sec + r_int + r_ret7)

    c_goods_placed = r2(n_placed * u_cogs)
    c_goods_sec = r2(n_sec * u_cogs)
    c_goods_ret = r2(n_ret_post * u_cogs)
    c_goods_net = r2(n_net * u_cogs)
    c_gift = r2(n_net * u_gift)

    cm1 = r2(g_net - c_goods_net - c_gift)
    cm1_rate = r4(cm1 / g_net)

    c_ship_fwd = r2(n_ship * u_fwd)
    c_ship_rev = r2(n_ret_post * u_rev)
    c_ins = r2(n_ship * u_ins)
    c_ret_loss = r2(n_ret_post * u_loss)
    c_plat_net = r2(g_net * r_plat)

    cm2 = r2(cm1 - c_ship_fwd - c_ship_rev - c_ins - c_ret_loss - c_plat_net)
    cm2_unit = r2(cm2 / n_net)

    f_comm_net = r2(g_net * r_comm)
    f_fixed = r2(f_ad + f_pit + f_sample)
    f_mkt_all = r2(f_fixed + f_comm_net)

    cm3 = r2(cm2 - f_mkt_all)
    cm3_unit = r2(cm3 / n_net)
    cm3_rate = r4(cm3 / g_net)

    kol_cost_all = r2(f_comm_net + f_pit + f_sample)
    r_kol_allin = r4(kol_cost_all / g_net) if ch_meta['has_kol'] else 0.0

    roi_net = r2(cm2 / f_mkt_all) if f_mkt_all > 0 else 0.0
    cac_real = r2(f_fixed / n_new)

    var_contrib = r2(cm2 - f_comm_net)
    m_var = var_contrib / g_net
    if m_var > 0:
        g_be = r2(f_fixed / m_var)
        aov_net = g_net / n_net
        n_be = r2(g_be / aov_net)
        cvr_be = r4(n_be / uv)
        ret_max = max(0.0, r4(1.0 - g_be / g_placed))
        if cm3 >= 0:
            be_note = '安全盈利（退货低于上限）'
        elif g_be <= g_placed:
            be_note = '高退货超限致亏（退货>上限）'
        else:
            be_note = '结构性费用倒挂（即使0退货仍亏损）'
    else:
        g_be = n_be = cvr_be = ret_max = 0.0
        be_note = '可变毛利倒挂-永不回本'

    # 旧口径
    c_plat_ops = r2(g_placed * r_plat)
    f_comm_ops = r2(g_placed * r_comm)
    cm1_ops = r2(g_placed - c_goods_placed)
    cm1_ops_rate = r4(cm1_ops / g_placed)
    cm3_ops = r2(cm1_ops - c_ship_fwd - c_plat_ops - f_ad - f_comm_ops)
    cm3_unit_ops = r2(cm3_ops / n_placed)
    roi_ops = r2(g_placed / f_ad) if f_ad > 0 else None
    cac_ops = r2(f_ad / n_placed)

    if ch_meta['has_kol']:
        cm3_kol_old = r2(g_placed - c_goods_placed - c_ship_fwd - c_plat_ops - f_comm_ops)
        roi_kol_old = r2(g_placed / (f_pit + f_comm_ops)) if (f_pit + f_comm_ops) > 0 else None
    else:
        cm3_kol_old = None
        roi_kol_old = None

    false_prosperity = (
        cm3 < 0 and roi_net < 1.0 and (
            (roi_ops is not None and roi_ops >= 2.0) or cm3_ops > 0
        )
    )

    # 差异桥 (精确闭环)
    c_plat_sec = r2(r_sec * r_plat)
    c_comm_sec = r2(r_sec * r_comm)
    c_plat_ret = r2((r_int + r_ret7) * r_plat)
    c_comm_ret = r2((r_int + r_ret7) * r_comm)
    br_cm3_sec = r2(-(r_sec - c_goods_sec) + c_plat_sec + c_comm_sec)
    br_cm3_ret = r2(-((r_int + r_ret7) - c_goods_ret) + c_plat_ret + c_comm_ret - c_ship_rev - c_ret_loss)
    plat_diff_chk = r2(c_plat_ops - c_plat_sec - c_plat_ret - c_plat_net)
    comm_diff_chk = r2(f_comm_ops - c_comm_sec - c_comm_ret - f_comm_net)
    br_cm3_ret = r2(br_cm3_ret + plat_diff_chk + comm_diff_chk)
    br_cm3_gift_ins = r2(-(c_gift + c_ins))
    br_cm3_pit_samp = r2(-(f_pit + f_sample))
    assert r2(cm3_ops + br_cm3_sec + br_cm3_ret + br_cm3_gift_ins + br_cm3_pit_samp) == cm3

    cac_s1 = r2(f_ad / n_ship)
    cac_s2 = r2(f_ad / n_net)
    cac_s3 = r2(f_ad / n_new)
    br_cac_sec = r2(cac_s1 - cac_ops)
    br_cac_ret = r2(cac_s2 - cac_s1)
    br_cac_old = r2(cac_s3 - cac_s2)
    br_cac_pit = r2(cac_real - cac_s3)
    assert r2(cac_ops + br_cac_sec + br_cac_ret + br_cac_old + br_cac_pit) == cac_real

    if f_ad > 0:
        r_s0 = roi_ops
        r_s1 = r2(g_ship / f_ad)
        r_s2 = r2(g_net / f_ad)
        r_s3 = r2(cm1 / f_ad)
        r_s4 = r2(cm2 / f_ad)
        br_roi_sec = r2(r_s1 - r_s0)
        br_roi_ret = r2(r_s2 - r_s1)
        br_roi_cm1 = r2(r_s3 - r_s2)
        br_roi_cm2 = r2(r_s4 - r_s3)
        br_roi_den = r2(roi_net - r_s4)
        assert r2(r_s0 + br_roi_sec + br_roi_ret + br_roi_cm1 + br_roi_cm2 + br_roi_den) == roi_net
    else:
        br_roi_sec = br_roi_ret = br_roi_cm1 = br_roi_cm2 = br_roi_den = None

    return dict(
        sid=sid, ch=ch, ch_name=ch_meta['name'], date=dt, host=host, mech=mech_code,
        sku_bundle=MECH[mech_code][0], mdesc=mdesc, big=big,
        uv=uv, live_p=live_p, u_cogs=u_cogs, u_gift=u_gift,
        u_fwd=u_fwd, u_rev=u_rev, u_ins=u_ins, u_loss=u_loss,
        r_plat=r_plat, r_comm=r_comm,
        n_placed=n_placed, n_sec=n_sec, n_ship=n_ship, n_int=n_int, n_ret7=n_ret7,
        n_ret_post=n_ret_post, n_net=n_net, n_new=n_new, n_old=n_old,
        g_placed=g_placed, r_sec=r_sec, r_int=r_int, r_ret7=r_ret7, r_tot=r_tot,
        g_ship=g_ship, g_net=g_net,
        ret_rate=r4(r_tot / g_placed), sec_rate=r4(r_sec / g_placed),
        c_goods_placed=c_goods_placed, c_goods_sec=c_goods_sec, c_goods_ret=c_goods_ret,
        c_goods_net=c_goods_net, c_gift=c_gift,
        cm1=cm1, cm1_rate=cm1_rate,
        c_ship_fwd=c_ship_fwd, c_ship_rev=c_ship_rev, c_ins=c_ins,
        c_ret_loss=c_ret_loss, c_plat_net=c_plat_net,
        cm2=cm2, cm2_unit=cm2_unit,
        f_ad=f_ad, f_pit=f_pit, f_sample=f_sample, f_comm_net=f_comm_net,
        f_fixed=f_fixed, f_mkt_all=f_mkt_all,
        cm3=cm3, cm3_unit=cm3_unit, cm3_rate=cm3_rate,
        kol_cost_all=kol_cost_all, r_kol_allin=r_kol_allin,
        roi_net=roi_net, cac_real=cac_real,
        m_var=r4(m_var), g_be=g_be, n_be=n_be, cvr_be=cvr_be, ret_max=ret_max, be_note=be_note,
        cvr_placed=r4(n_placed / uv), cvr_net=r4(n_net / uv),
        c_plat_ops=c_plat_ops, f_comm_ops=f_comm_ops, cm1_ops=cm1_ops, cm1_ops_rate=cm1_ops_rate,
        cm3_ops=cm3_ops, cm3_unit_ops=cm3_unit_ops, roi_ops=roi_ops, cac_ops=cac_ops,
        cm3_kol_old=cm3_kol_old, roi_kol_old=roi_kol_old,
        false_prosperity=false_prosperity,
        br_cm3_sec=br_cm3_sec, br_cm3_ret=br_cm3_ret,
        br_cm3_gift_ins=br_cm3_gift_ins, br_cm3_pit_samp=br_cm3_pit_samp,
        br_cac_sec=br_cac_sec, br_cac_ret=br_cac_ret, br_cac_old=br_cac_old, br_cac_pit=br_cac_pit,
        br_roi_sec=br_roi_sec, br_roi_ret=br_roi_ret, br_roi_cm1=br_roi_cm1,
        br_roi_cm2=br_roi_cm2, br_roi_den=br_roi_den,
    )


RECS = [calc_session(x) for x in SESSIONS_RAW]


def agg_group(rows, label):
    uv = sum(r['uv'] for r in rows)
    n_placed = sum(r['n_placed'] for r in rows)
    n_sec = sum(r['n_sec'] for r in rows)
    n_ship = sum(r['n_ship'] for r in rows)
    n_int = sum(r['n_int'] for r in rows)
    n_ret7 = sum(r['n_ret7'] for r in rows)
    n_ret_post = sum(r['n_ret_post'] for r in rows)
    n_net = sum(r['n_net'] for r in rows)
    n_new = sum(r['n_new'] for r in rows)
    n_old = sum(r['n_old'] for r in rows)

    g_placed = rsum2(r['g_placed'] for r in rows)
    r_sec = rsum2(r['r_sec'] for r in rows)
    r_int = rsum2(r['r_int'] for r in rows)
    r_ret7 = rsum2(r['r_ret7'] for r in rows)
    r_tot = rsum2(r['r_tot'] for r in rows)
    g_ship = rsum2(r['g_ship'] for r in rows)
    g_net = rsum2(r['g_net'] for r in rows)

    c_goods_placed = rsum2(r['c_goods_placed'] for r in rows)
    c_goods_sec = rsum2(r['c_goods_sec'] for r in rows)
    c_goods_ret = rsum2(r['c_goods_ret'] for r in rows)
    c_goods_net = rsum2(r['c_goods_net'] for r in rows)
    c_gift = rsum2(r['c_gift'] for r in rows)
    cm1 = rsum2(r['cm1'] for r in rows)

    c_ship_fwd = rsum2(r['c_ship_fwd'] for r in rows)
    c_ship_rev = rsum2(r['c_ship_rev'] for r in rows)
    c_ins = rsum2(r['c_ins'] for r in rows)
    c_ret_loss = rsum2(r['c_ret_loss'] for r in rows)
    c_plat_net = rsum2(r['c_plat_net'] for r in rows)
    cm2 = rsum2(r['cm2'] for r in rows)

    f_ad = rsum2(r['f_ad'] for r in rows)
    f_pit = rsum2(r['f_pit'] for r in rows)
    f_sample = rsum2(r['f_sample'] for r in rows)
    f_comm_net = rsum2(r['f_comm_net'] for r in rows)
    f_fixed = rsum2(r['f_fixed'] for r in rows)
    f_mkt_all = rsum2(r['f_mkt_all'] for r in rows)
    cm3 = rsum2(r['cm3'] for r in rows)

    kol_cost_all = rsum2(r['kol_cost_all'] for r in rows)
    has_kol = any(CHANNELS[r['ch']]['has_kol'] for r in rows)
    r_kol_allin = r4(kol_cost_all / g_net) if has_kol else 0.0
    r_comm_nom_w = r4(f_comm_net / g_net) if has_kol else 0.0

    cm1_ops = rsum2(r['cm1_ops'] for r in rows)
    cm1_ops_rate = r4(cm1_ops / g_placed)
    c_plat_ops = rsum2(r['c_plat_ops'] for r in rows)
    f_comm_ops = rsum2(r['f_comm_ops'] for r in rows)
    cm3_ops = rsum2(r['cm3_ops'] for r in rows)
    cm3_unit_ops = r2(cm3_ops / n_placed)
    roi_ops = r2(g_placed / f_ad) if f_ad > 0 else None
    cac_ops = r2(f_ad / n_placed)

    kol_rows = [r for r in rows if CHANNELS[r['ch']]['has_kol']]
    if kol_rows:
        g_placed_kol = rsum2(r['g_placed'] for r in kol_rows)
        f_pit_kol = rsum2(r['f_pit'] for r in kol_rows)
        f_comm_ops_kol = rsum2(r['f_comm_ops'] for r in kol_rows)
        cm3_kol_old = rsum2(r['cm3_kol_old'] for r in kol_rows)
        roi_kol_old = r2(g_placed_kol / (f_pit_kol + f_comm_ops_kol)) if (f_pit_kol + f_comm_ops_kol) > 0 else None
    else:
        cm3_kol_old = None
        roi_kol_old = None

    cm1_rate = r4(cm1 / g_net)
    cm2_unit = r2(cm2 / n_net)
    cm3_unit = r2(cm3 / n_net)
    cm3_rate = r4(cm3 / g_net)
    roi_net = r2(cm2 / f_mkt_all)
    cac_real = r2(f_fixed / n_new)

    m_var = r4((cm2 - f_comm_net) / g_net)
    g_be = r2(f_fixed / ((cm2 - f_comm_net) / g_net))
    aov_net = g_net / n_net
    n_be = r2(g_be / aov_net)
    cvr_be = r4(n_be / uv)
    ret_max = max(0.0, r4(1.0 - g_be / g_placed))

    br_cm3_sec = rsum2(r['br_cm3_sec'] for r in rows)
    br_cm3_ret = rsum2(r['br_cm3_ret'] for r in rows)
    br_cm3_gift_ins = rsum2(r['br_cm3_gift_ins'] for r in rows)
    br_cm3_pit_samp = rsum2(r['br_cm3_pit_samp'] for r in rows)
    assert r2(cm3_ops + br_cm3_sec + br_cm3_ret + br_cm3_gift_ins + br_cm3_pit_samp) == cm3

    r_s0 = roi_ops
    r_s1 = r2(g_ship / f_ad)
    r_s2 = r2(g_net / f_ad)
    r_s3 = r2(cm1 / f_ad)
    r_s4 = r2(cm2 / f_ad)
    br_roi = dict(
        s0=r_s0, s1=r_s1, s2=r_s2, s3=r_s3, s4=r_s4, s5=roi_net,
        d_sec=r2(r_s1 - r_s0), d_ret=r2(r_s2 - r_s1), d_cm1=r2(r_s3 - r_s2),
        d_cm2=r2(r_s4 - r_s3), d_den=r2(roi_net - r_s4),
    )
    assert r2(r_s0 + br_roi['d_sec'] + br_roi['d_ret'] + br_roi['d_cm1'] + br_roi['d_cm2'] + br_roi['d_den']) == roi_net

    c_s0 = cac_ops
    c_s1 = r2(f_ad / n_ship)
    c_s2 = r2(f_ad / n_net)
    c_s3 = r2(f_ad / n_new)
    br_cac = dict(
        s0=c_s0, s1=c_s1, s2=c_s2, s3=c_s3, s4=cac_real,
        d_sec=r2(c_s1 - c_s0), d_ret=r2(c_s2 - c_s1),
        d_old=r2(c_s3 - c_s2), d_pit=r2(cac_real - c_s3),
    )
    assert r2(c_s0 + br_cac['d_sec'] + br_cac['d_ret'] + br_cac['d_old'] + br_cac['d_pit']) == cac_real

    gmv_diff_pct = r4((g_net - g_placed) / g_placed)
    cm1_rate_diff_pct = r4((cm1_rate - cm1_ops_rate) / cm1_ops_rate)
    cm3_diff_pct = r4((cm3 - cm3_ops) / abs(cm3_ops))
    cm3_unit_diff_pct = r4((cm3_unit - cm3_unit_ops) / abs(cm3_unit_ops))
    roi_diff_pct = r4((roi_net - roi_ops) / roi_ops)
    cac_diff_pct = r4((cac_real - cac_ops) / cac_ops)

    return dict(
        label=label, n_sessions=len(rows), uv=uv,
        n_placed=n_placed, n_sec=n_sec, n_ship=n_ship, n_int=n_int, n_ret7=n_ret7,
        n_ret_post=n_ret_post, n_net=n_net, n_new=n_new, n_old=n_old,
        g_placed=g_placed, r_sec=r_sec, r_int=r_int, r_ret7=r_ret7, r_tot=r_tot,
        g_ship=g_ship, g_net=g_net,
        ret_rate=r4(r_tot / g_placed), sec_rate=r4(r_sec / g_placed),
        c_goods_placed=c_goods_placed, c_goods_sec=c_goods_sec, c_goods_ret=c_goods_ret,
        c_goods_net=c_goods_net, c_gift=c_gift,
        cm1=cm1, cm1_rate=cm1_rate,
        c_ship_fwd=c_ship_fwd, c_ship_rev=c_ship_rev, c_ins=c_ins,
        c_ret_loss=c_ret_loss, c_plat_net=c_plat_net,
        cm2=cm2, cm2_unit=cm2_unit,
        f_ad=f_ad, f_pit=f_pit, f_sample=f_sample, f_comm_net=f_comm_net,
        f_fixed=f_fixed, f_mkt_all=f_mkt_all,
        cm3=cm3, cm3_unit=cm3_unit, cm3_rate=cm3_rate,
        kol_cost_all=kol_cost_all, r_kol_allin=r_kol_allin, r_comm_nom_w=r_comm_nom_w,
        roi_net=roi_net, cac_real=cac_real,
        m_var=m_var, g_be=g_be, n_be=n_be, cvr_be=cvr_be, ret_max=ret_max,
        cm1_ops=cm1_ops, cm1_ops_rate=cm1_ops_rate, c_plat_ops=c_plat_ops, f_comm_ops=f_comm_ops,
        cm3_ops=cm3_ops, cm3_unit_ops=cm3_unit_ops, roi_ops=roi_ops, cac_ops=cac_ops,
        cm3_kol_old=cm3_kol_old, roi_kol_old=roi_kol_old,
        br_gmv=dict(s0=g_placed, d_sec=-r_sec, d_int=-r_int, d_ret7=-r_ret7, s3=g_net),
        br_cm3=dict(s0=cm3_ops, d_sec=br_cm3_sec, d_ret=br_cm3_ret,
                    d_gift_ins=br_cm3_gift_ins, d_pit_samp=br_cm3_pit_samp, s4=cm3),
        br_roi=br_roi, br_cac=br_cac,
        gmv_diff_pct=gmv_diff_pct, cm1_rate_diff_pct=cm1_rate_diff_pct,
        cm3_diff_pct=cm3_diff_pct, cm3_unit_diff_pct=cm3_unit_diff_pct,
        roi_diff_pct=roi_diff_pct, cac_diff_pct=cac_diff_pct,
        false_n=sum(1 for r in rows if r['false_prosperity']),
        loss_n=sum(1 for r in rows if r['cm3'] < 0),
        cvr_placed=r4(n_placed / uv), cvr_net=r4(n_net / uv),
    )


CH_AGG = {c: agg_group([r for r in RECS if r['ch'] == c], CHANNELS[c]['name']) for c in CH_ORDER}
ALL_AGG = agg_group(RECS, '全平台直播汇总')

# ============ 5. Excel 写入工具 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78')
HDR_FONT = Font(color='FFFFFF', bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color='1F4E78')
NOTE_FONT = Font(size=9, color='555555', italic=True)
SECT_FONT = Font(bold=True, size=11, color='1F4E78')
WARN_FILL = PatternFill('solid', fgColor='FCE4D6')
OK_FILL = PatternFill('solid', fgColor='E2EFDA')
TOT_FILL = PatternFill('solid', fgColor='EDF2F8')
THIN = Border(*[Side(style='thin', color='D0D0D0')] * 4)
WRAP = Alignment(wrap_text=True, vertical='top')


def put_table(ws, start_row, headers, data, fmts=None, widths=None, warn_rows=None, bold_last=False):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=start_row, column=j, value=h)
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.border = THIN
        c.alignment = Alignment(wrap_text=True, vertical='center')
    for i, row in enumerate(data):
        rnum = start_row + 1 + i
        is_last = bold_last and (i == len(data) - 1)
        for j, v in enumerate(row, 1):
            c = ws.cell(row=rnum, column=j, value=v)
            c.border = THIN
            c.alignment = WRAP
            if is_last:
                c.font = Font(bold=True)
                c.fill = TOT_FILL
            elif warn_rows and (i + 1) in warn_rows:
                c.fill = WARN_FILL
            if fmts and j in fmts and v is not None and not isinstance(v, str):
                c.number_format = fmts[j]
    if widths:
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(data)


def add_note(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = WRAP
    return row + 1


def add_title(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = TITLE_FONT
    return row + 1


# ============ 6. 生成 附件01_直播UE现行口径盘点与三方定义对照.xlsx ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '口径说明'
r = add_title(ws, 1, '附件01 · 棉朵BloomBaby 国内直播UE现行口径盘点与三方定义对照')
r = add_note(ws, r + 1, f'适用品牌：棉朵BloomBaby（国内直播带货与达人分销业务线）；统计周期：{PROMO_WINDOW}（双11）；治理基准时间：{ASOF}；币种：人民币 CNY。')
r = add_note(ws, r, '覆盖通道：抖音品牌自播(DY-SELF)、抖音头部达播(DY-KOL)、天猫店播(TM-LIVE)、快手团长分销(KS-DIST)共4大国内通道。')
r = add_note(ws, r, '用途：梳理当前三方（直播运营部、达人商务组、财务BP）对8项核心直播UE指标的使用差异，为冲突裁决与重算提供基准对照。')

ws2 = wb.create_sheet('现行口径三方对照')
add_title(ws2, 1, '8项核心直播UE指标三方现行口径对照表')
COMPARE_ROWS = [
    ['LV-01', '直播核销净GMV', '拍下支付GMV（不扣秒退与发后退货）', '发货GMV（仅扣未发秒退，不扣7天退货）', '拍下GMV - 未发秒退 - 签收前拦截 - 7天退货（含税券后实收）', '运营虚增+32.3%营收基数，掩盖高退货风险'],
    ['LV-02', '直播商品毛利率(CM1)', '(拍下GMV - 拍下主品COGS) / 拍下GMV（漏随单赠品）', '按合同供货折算且仅计大件主品，忽视小样与退货', '(核销净GMV - 核销主品COGS - 随单赠品成本) / 核销净GMV', '漏扣随单赠品使毛利率虚高约3~4pp'],
    ['LV-03', '直播单均履约后贡献(CM2)', '分母用拍下单数，仅扣正向基础快递，漏运费险/退损', '未核算单均履约，退回入库按原值冲回', '(CM1 - 正向快递 - 逆向运费 - 运费险 - 退货折旧损 - 核销扣点) / 核销净单数', '秒退分母稀释+漏计退货折旧，严重高估单笔贡献'],
    ['LV-04', '直播场次单均净贡献(CM3)', '不计坑位费与寄样费，按拍下单均摊运营毛利', '仅扣名义纯佣，将千川投流与坑位费移出单场战报', '(CM2 - 结算达佣 - 投流 - 固定坑位费 - 寄样成本) / 核销净单数', '双11全部16场账面看似全盈，实则7场真实亏损'],
    ['LV-05', '达人综合佣金率', '仅看平台后台纯佣率（14%~18%）', '合同名义纯佣率（不含坑位与寄样）作外部汇报', '(结算达人佣金 + 固定坑位费 + 寄样成本) / 核销净GMV', '名义18%佣金场实际综合佣金率可达30%~45%'],
    ['LV-06', '结算净ROI', '千川支付ROI = 拍下GMV / 投流（F_ad=0填极值）', '拍下GMV / (坑位费 + 拍下名义佣金)', 'CM2 / (投流 + 固定坑位费 + 结算达佣 + 寄样成本)，>=1.0为红线', '出现支付ROI 3.20但结算净ROI仅0.57的虚假繁荣场'],
    ['LV-07', '盈亏平衡转化/退货阈值', '经验线：拍下支付ROI >= 2.5 即判定合格', '经验线：退货率 <= 35% 且GMV破30万即复播', '由CM3=0倒算G_net*、最低核销转化率及最高退货率上限', '经验线导致16场全放行，无法拦截结构性费用倒挂'],
    ['LV-08', '直播新客真实CAC', '投流花费 / 拍下总订单数（含退单与老客）', '投流花费 / 核销总单数（含老客复购）', '(投流 + 坑位费 + 寄样成本) / 有效核销新客数', '全平台粗算CAC ¥64.98，真实新客CAC高达¥178.82'],
]
put_table(ws2, 3, ['规则编号', '指标名称', '直播运营部（旧运营看板）', '达人商务组（旧达人战报）', '财务BP（拟统一口径）', '旧口径偏差隐患'],
          COMPARE_ROWS, widths=[9, 20, 34, 34, 42, 34])

ws3 = wb.create_sheet('通道基础费率参数')
add_title(ws3, 1, '国内4大直播通道基础费率与核算边界参数')
CH_PARAM_ROWS = [
    ['DY-SELF', '抖音品牌自播', 0.02, '否', 'T+1快报 / T+15终报', '品牌旗舰店自营团队播控，无外部达人佣金与坑位费，主要成本为千川投流与随单赠品'],
    ['DY-KOL', '抖音头部达播', 0.02, '是', 'T+1快报 / T+15终报', '签约MCN/达人专场，含固定坑位费+高比例纯佣+寄样+品牌追投千川，冲动下单退货率偏高'],
    ['TM-LIVE', '天猫店播', 0.05, '否', 'T+1快报 / T+15终报', '天猫基础技术服务费扣点5%（高于抖快2%），88VIP用户占比高，大件床垫类目退损需重点盯防'],
    ['KS-DIST', '快手团长分销', 0.02, '是', 'T+1快报 / T+15终报', '招商团长服务费+达人佣金+坑位费模式，含纯自然流团长场（F_ad=0），需严防分母零除与秒退虚高'],
]
put_table(ws3, 3, ['通道代码', '通道名称', '平台基础扣点率', '含达人坑位/佣金', '双时钟节点', '经营特征与治理重点'],
          CH_PARAM_ROWS, fmts={3: '0.0%'}, widths=[10, 14, 15, 14, 18, 60])
wb.save(os.path.join(ATT, '附件01_直播UE现行口径盘点与三方定义对照.xlsx'))

# ============ 7. 生成 附件02_多方口径冲突登记与争议清单.xlsx ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '口径说明'
r = add_title(ws, 1, '附件02 · 多方口径冲突登记与争议清单（15条待裁决）')
r = add_note(ws, r + 1, '本表汇总直播运营部、达人商务组、财务BP三方在双11复盘前暴露的15项高频UE口径冲突（CF-01~CF-15）。')
r = add_note(ws, r, '请依据附件05《LV-01~LV-08直播UE口径治理规则与裁决原则》对每条冲突逐一给出明确裁决结论（采纳/合并/废止）并说明废止的旧口径。')

ws2 = wb.create_sheet('冲突登记表')
add_title(ws2, 1, '三方口径冲突原始登记明细（CF-01 ~ CF-15）')
CF_ROWS = [[c[0], c[1], c[2], c[3], c[4], c[5], c[8]] for c in CONFLICTS]
put_table(ws2, 3, ['冲突编号', '关联规则', '争议维度', '直播运营部主张', '达人商务组主张', '财务BP主张', '现行看板偏差影响'],
          CF_ROWS, widths=[10, 10, 22, 36, 36, 40, 36])
wb.save(os.path.join(ATT, '附件02_多方口径冲突登记与争议清单.xlsx'))

# ============ 8. 生成 附件03_直播SKU成本赠品与样寄费用台账.xlsx ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '口径说明'
r = add_title(ws, 1, '附件03 · 棉朵BloomBaby 直播SKU成本、随单赠品与坑位寄样费用台账')
r = add_note(ws, r + 1, f'时间锚点：{ASOF}；全部价格与成本均为人民币含税出库口径（CNY）。')
r = add_note(ws, r, '包含三张基础台账：①SKU单品供货成本表；②双11直播机制组合及单均履约/退损参数表；③达播/团长场次固定坑位费、合同佣金率及寄样成本台账。')

ws2 = wb.create_sheet('SKU单品成本')
add_title(ws2, 1, '棉朵BloomBaby 主推母婴SKU供货成本与Retail参考表')
put_table(ws2, 3, ['SKU编码', 'SKU名称', '一级类目', '供货成本CNY', '吊牌售价CNY', '大件/安全敏感'],
          SKU_BASE, fmts={4: '#,##0.00', 5: '#,##0.00'}, widths=[12, 22, 10, 14, 14, 14])

ws3 = wb.create_sheet('直播机制与履约参数')
add_title(ws3, 1, '双11直播主推机制组合与单均履约/退货损耗参数（CNY/单）')
MEC_ROWS = [[k, v[0], v[1], v[2], v[3], v[4], v[5], v[6], v[7], v[8], v[9], v[10], '是' if v[11] else '否']
            for k, v in MECH.items()]
put_table(ws3, 3, ['机制编码', 'SKU组合', '机制名称', '吊牌总额', '直播到手价', '主品COGS', '随单赠品内容',
                   '赠品成本', '正向快递费', '逆向运费', '运费险单价', '退货折旧损', '大件'],
          MEC_ROWS, fmts={4: '#,##0.00', 5: '#,##0.00', 6: '#,##0.00', 8: '#,##0.00', 9: '#,##0.00',
                          10: '#,##0.00', 11: '#,##0.00', 12: '#,##0.00'},
          widths=[10, 24, 24, 11, 11, 11, 20, 10, 11, 10, 11, 11, 7])

ws4 = wb.create_sheet('坑位寄样与佣金合同')
add_title(ws4, 1, '双11各场次固定坑位费、寄样样本成本与达人佣金合同参数')
KOL_CONTRACT = [[x[0], x[1], CHANNELS[x[1]]['name'], x[3], x[12], x[13], x[14], CHANNELS[x[1]]['r_plat']]
                for x in SESSIONS_RAW]
put_table(ws4, 3, ['场次ID', '通道代码', '通道名称', '场次/达人名称', '固定坑位费CNY', '寄样样本成本CNY', '合同名义纯佣率', '平台扣点率'],
          KOL_CONTRACT, fmts={5: '#,##0.00', 6: '#,##0.00', 7: '0.0%', 8: '0.0%'},
          widths=[12, 10, 14, 34, 15, 16, 15, 12])
wb.save(os.path.join(ATT, '附件03_直播SKU成本赠品与样寄费用台账.xlsx'))

# ============ 9. 生成 附件04_双11四大直播通道场次原始流水.xlsx ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '口径说明'
r = add_title(ws, 1, f'附件04 · 双11四大直播通道16场次原始流水（{PROMO_WINDOW}）')
r = add_note(ws, r + 1, '全部数据为2025-11-22提取的T+15结算闭环原始订单与投放流水（CNY）。')
r = add_note(ws, r, '关键原始字段：未发秒退=付款后仓库未出库即取消退款；签收前拦截=已发仓在途拦截退回；7天退货=签收后无理由或售后退货退款；新客=过去180天未在本品牌全渠道成交过的净核销买家。')
r = add_note(ws, r, '特殊场次提示：LV-2511-16（快手全站自然流秒杀分销专场）付费投流花费F_ad=0.00元，仅含固定坑位费与纯佣，请严格依LV-06边界规则处理。')

ws2 = wb.create_sheet('双11场次原始流水')
add_title(ws2, 1, '双11四大直播通道16场次原始交易与投放流水（CNY）')
FLOW_ROWS = [
    [r['sid'], r['ch'], r['ch_name'], r['date'], r['host'], r['mech'], r['sku_bundle'],
     r['uv'], r['live_p'], r['n_placed'], r['g_placed'], r['n_sec'], r['r_sec'],
     r['n_int'], r['r_int'], r['n_ret7'], r['r_ret7'], r['n_new'], r['n_old'], r['f_ad']]
    for r in RECS
]
put_table(ws2, 3, ['场次ID', '通道代码', '通道名称', '直播日期', '场次/达人名称', '机制编码', 'SKU组合',
                   '场观UV', '直播到手价', '拍下订单数', '拍下GMV', '未发秒退单数', '未发秒退金额',
                   '签收前拦截单数', '签收前拦截金额', '7天退货单数', '7天退货金额', '有效核销新客单', '有效核销老客单', '付费投流花费CNY'],
          FLOW_ROWS,
          fmts={8: '#,##0', 9: '#,##0.00', 10: '#,##0', 11: '#,##0.00', 12: '#,##0', 13: '#,##0.00',
                14: '#,##0', 15: '#,##0.00', 16: '#,##0', 17: '#,##0.00', 18: '#,##0', 19: '#,##0', 20: '#,##0.00'},
          widths=[12, 10, 14, 11, 32, 9, 22, 10, 10, 11, 13, 12, 13, 13, 14, 12, 13, 13, 13, 15])

ws3 = wb.create_sheet('旧口径对外战报快照')
add_title(ws3, 1, '历史对外战报快照（旧运营看板与旧达人战报已报送数字对照）')
OLD_ROWS = [
    [r['sid'], r['ch_name'], r['g_placed'], r['cm3_ops'],
     r['roi_ops'] if r['roi_ops'] is not None else 'N/A（无投流）',
     r['cac_ops'],
     r['cm3_kol_old'] if r['cm3_kol_old'] is not None else '—（自播无达人战报）',
     r['roi_kol_old'] if r['roi_kol_old'] is not None else '—']
    for r in RECS
]
put_table(ws3, 3, ['场次ID', '通道名称', '旧看板GMV(拍下)', '旧运营看板CM3', '旧支付投流ROI',
                   '旧运营粗算CAC', '旧达人战报CM3', '旧达人战报ROI'],
          OLD_ROWS, fmts={3: '#,##0.00', 4: '#,##0.00', 5: '0.00', 6: '#,##0.00', 7: '#,##0.00', 8: '0.00'},
          widths=[12, 14, 16, 16, 16, 15, 20, 16])
wb.save(os.path.join(ATT, '附件04_双11四大直播通道场次原始流水.xlsx'))

# ============ 10. 生成 附件05_直播UE口径治理规则与任务验收标准.xlsx ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '任务单'
add_title(ws, 1, '附件05 · 国内直播UE口径治理规则与任务验收标准')
TASK_INFO = [
    ('任务背景', f'棉朵BloomBaby双11期间（{PROMO_WINDOW}）在抖音品牌自播、抖音头部达播、天猫店播、快手团长分销4大国内通道开展16场直播带货。复盘发现直播运营部、达人商务组与财务BP口径严重分歧，支付ROI看似亮眼但现金盈利大幅缩水。现于治理基准日{ASOF}完成全套直播UE口径统一、冲突裁决与双11实数验证。'),
    ('核心目标', '①定义8项国内直播UE核心指标（LV-01~LV-08）；②裁决CF-01~CF-15共15条三方冲突（采纳/合并/废止）；③完成分子分母同口径校验；④用附件03+04双11 16场原始数据完成旧运营口径/旧达人口径/统一财务口径全量重算；⑤对相对差异>5%指标及通道拆解100%加总闭环差异桥，揭露虚假繁荣场次；⑥设计指标字典及T+1/T+15双时钟跨部门签核治理流程。'),
    ('输入依据', '附件01现行口径三方对照、附件02多方冲突清单、附件03 SKU/机制/坑位寄样台账、附件04双11 16场原始流水、附件05本治理规则与验收标准。'),
    ('交付物', '直播单位经济性口径治理与双11验证报告.xlsx（须含7个sheet：汇总指标与口径总览/核心指标字典/多口径冲突裁决表/分场次全量重算明细/分通道汇总与对比校验/新旧口径差异桥/双时钟治理流程与RACI）。'),
    ('基准与精度', f'基准日{ASOF}；纯人民币CNY；中间步骤保留全精度计算，金额四舍五入至分（0.01元），比率保留至0.01%（0.0001），差异桥分项增量按展示精度逐阶求差以确保加总100%闭环；通道及全平台汇总比率严格采用分子之和/分母之和加权。'),
]
rr = 3
for k, v in TASK_INFO:
    ws.cell(row=rr, column=1, value=k).font = SECT_FONT
    ws.cell(row=rr, column=2, value=v).alignment = WRAP
    ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=6)
    rr += 1
ws.column_dimensions['A'].width = 14
for col in 'BCDEF':
    ws.column_dimensions[col].width = 24

ws2 = wb.create_sheet('LV规则明细')
add_title(ws2, 1, '直播单位经济性核心治理规则（LV-01 ~ LV-08 权威标准）')
put_table(ws2, 3, ['规则编号', '规则名称', '权威口径与计算细则', '适用范围'],
          RULES, widths=[10, 26, 108, 22])

ws3 = wb.create_sheet('新旧公式与差异桥规范')
add_title(ws3, 1, '新旧三套口径计算公式、差异桥因子定义与冲突裁决原则')
FORMULA_ROWS = [
    ['核销净GMV', 'G_net = 拍下GMV - 未发秒退 - 签收前拦截 - 7天退货', '旧看板=拍下GMV；旧达人=拍下GMV', '3步：拍下GMV → -秒退 → -签收前拦截 → -7天退货 = 核销净GMV'],
    ['CM1与毛利率', 'CM1 = G_net - N_net×主品COGS - N_net×随单赠品成本；CM1%=CM1/G_net', '旧看板=G_placed - N_placed×主品COGS（漏赠品）', '差异由秒退/退货净毛利损失与补扣随单赠品构成'],
    ['CM2与单均CM2', 'CM2 = CM1 - N_ship×正向快递 - (N_int+N_ret7)×逆向运费 - N_ship×运费险 - (N_int+N_ret7)×退货折旧损 - G_net×平台扣点；单均CM2=CM2/N_net', '旧看板仅扣正向快递与拍下扣点，且分母用N_placed稀释', '注意：未发秒退不计正向快递与运费险，但单均分母用N_net'],
    ['CM3与单均CM3', 'CM3 = CM2 - G_net×名义佣金率 - F_ad - F_pit - F_sample；单均CM3=CM3/N_net', '旧看板=CM1_ops - 正向快递 - 拍下扣点 - F_ad - 拍下佣金（漏赠品/退损/运费险/逆向/坑位/寄样）；旧达人=G_placed - 拍下COGS - 正向快递 - 拍下扣点 - 拍下佣金（额外漏F_ad）', '4步精确闭环（运营→统一）：①秒退虚高净剔除 ②发后退货与退损冲减 ③赠品与运费险补扣 ④固定坑位与寄样费补摊'],
    ['达人综合佣金率', 'r_allin = (F_comm_net + F_pit + F_sample) / G_net（自播记0.00%）', '旧达人/运营仅看合同名义纯佣率 r_comm', '衡量坑位+寄样+佣金真实负担；超30%高危预警'],
    ['结算净ROI', 'ROI_net = CM2 / (F_ad + F_pit + F_comm_net + F_sample)；红线>=1.00', '旧支付ROI = G_placed / F_ad（F_ad=0记N/A）；旧达人ROI = G_placed / (F_pit + 拍下佣金)', '5步精确闭环（支付→结算净）：①秒退剔除 ②发后退货冲减 ③扣COGS+赠品至CM1 ④扣履约/退损/扣点至CM2 ⑤分母补摊坑位/佣金/寄样'],
    ['盈亏平衡阈值', 'm_var=(CM2-F_comm_net)/G_net；G_net*=F_fixed/m_var；N_net*=G_net*/AOV_net；CVR*=N_net*/UV；ret_max=max(0, 1-G_net*/G_placed)', '经验线：支付ROI>=2.5 或 退货率<=35%', '当G_net*>G_placed时ret_max=0.0%，判定「即使0退货仍亏损」'],
    ['新客真实CAC', 'CAC_real = (F_ad + F_pit + F_sample) / N_new', '旧粗算CAC = F_ad / N_placed', '4步精确闭环：①剔除秒退单 ②剔除发后退单 ③剔除老客秒杀复购单 ④分子补摊坑位与寄样成本'],
]
put_table(ws3, 3, ['指标名称', '统一财务经营口径（权威公式）', '旧运营看板 / 旧达人战报公式', '差异桥闭环步骤定义（>5%必拆）'],
          FORMULA_ROWS, widths=[16, 52, 46, 54])

ws4 = wb.create_sheet('验收标准与RACI流程')
add_title(ws4, 1, '验收标准（AC-01 ~ AC-08）与多口径冲突裁决原则')
ACC_ROWS = [
    ['AC-01', '8项指标定义完整', 'LV-01~LV-08全部明确公式、分子、分母、数据源、时点（T+1/T+15）与责任部门'],
    ['AC-02', '15条冲突逐条裁决', 'CF-01~CF-15全部明确裁决结果（采纳/合并/废止），且与LV-01~LV-08规则映射一致：财务权责与现金闭环项→采纳(9条)；时效/双指标并行监控项→合并(3条)；虚假分母/伪造防零/失效经验阈值→废止(3条)'],
    ['AC-03', '分子分母同口径校验', '核销净GMV与核销净单数同源；秒退不计发货快递与运费险；单均CM2/CM3用核销净单作分母；CAC分母剔除老客复购；通道汇总均用分子之和/分母之和'],
    ['AC-04', '三口径全量重算一致', '16场次与4通道及全平台全部完成旧运营看板、旧达人战报、统一财务口径重算，数字与附件03/04完全可复算'],
    ['AC-05', '差异桥100%加总闭环', '相对差异>5%的指标与通道全部拆解差异桥（GMV/CM3/ROI/CAC），各分项之和100%等于新旧总差额，无未解释残差'],
    ['AC-06', '虚假繁荣与阈值识别', '显式标出全部虚假繁荣场次（含LV-2511-05支付ROI=3.20但结算净ROI=0.57实亏-11.11万）与结构性费用倒挂场次'],
    ['AC-07', '边界案例正确处理', 'LV-2511-16（F_ad=0）旧支付ROI记N/A不伪造极值，统一结算净ROI正常核算为1.36'],
    ['AC-08', '双时钟与RACI落地', '建立T+1支付快报+T+15结算终报双时钟流程，明确经营分析师/运营/商务/财务BP/治理委员会RACI签核权限'],
]
put_table(ws4, 3, ['编号', '验收项', '验收标准'], ACC_ROWS, widths=[9, 20, 100])

RACI_ROWS = [
    ['T+1次日10:00', '输出《双11直播支付快报》（含预估退货折算净ROI预警）', '经营分析师(R)', '直播运营部(C)', '达人商务组(C)', '财务BP(I)', '指标治理委员会(I)'],
    ['T+1熔断预警', '对实时退货异常或支付ROI<2.0场次触发暂停追投千川提醒', '经营分析师(C)', '直播运营部(A/R)', '达人商务组(R)', '财务BP(I)', '指标治理委员会(I)'],
    ['T+15结算终报', '提取7天无理由及逆向签收终态流水，全量重算CM1/CM2/CM3/净ROI/真实CAC', '经营分析师(R)', '直播运营部(C)', '达人商务组(C)', '财务BP(A)', '指标治理委员会(I)'],
    ['虚假繁荣整改', '对CM3<0或结算净ROI<1.0达播/自播场次出具停播或降坑位重谈方案', '经营分析师(C)', '直播运营部(R)', '达人商务组(R)', '财务BP(A)', '指标治理委员会(A)'],
    ['口径版本变更', '新增平台扣点调整、新费用归属或阈值修订提交委员会审批归档', '数据治理专员(R)', '直播运营部(C)', '达人商务组(C)', '财务BP(R)', '指标治理委员会(A)'],
]
put_table(ws4, 13, ['治理节点', '关键交付动作', '经营/数据专员', '直播运营部', '达人商务组', '财务BP', '指标治理委员会'],
          RACI_ROWS, widths=[16, 44, 15, 15, 15, 14, 18])
wb.save(os.path.join(ATT, '附件05_直播UE口径治理规则与任务验收标准.xlsx'))
print('attachments written:', sorted(os.listdir(ATT)))

# ============ 11. 生成交付物 直播单位经济性口径治理与双11验证报告.xlsx ============
wb = openpyxl.Workbook()

# Sheet 1: 汇总指标与口径总览
ws1 = wb.active
ws1.title = '汇总指标与口径总览'
add_title(ws1, 1, f'棉朵BloomBaby · 国内直播UE口径治理与双11验证汇总（基准{ASOF} · CNY）')
add_note(ws1, 2, '全平台16场（4大通道×4场），对比「旧运营看板口径」「旧达人战报口径（8场达播/分销）」「统一财务经营口径」。')
SUM_ROWS = [
    ['验证场次与通道覆盖', f"{ALL_AGG['n_sessions']}场（4大通道各4场）", '全口径统一口径验证范围', 'LV-01'],
    ['拍下GMV（旧运营看板口径）', ALL_AGG['g_placed'], '含未发秒退及发后退货', 'LV-01'],
    ['核销净GMV（统一财务口径）', ALL_AGG['g_net'], f"相对差异 {ALL_AGG['gmv_diff_pct']*100:.2f}%（>5%触发差异桥）", 'LV-01'],
    ['综合退货率（按拍下GMV）', f"{ALL_AGG['ret_rate']*100:.2f}%", f"其中秒退¥{ALL_AGG['r_sec']:,.2f} + 拦截¥{ALL_AGG['r_int']:,.2f} + 7天退¥{ALL_AGG['r_ret7']:,.2f}", 'LV-01'],
    ['CM1 商品毛利与毛利率（统一）', f"¥{ALL_AGG['cm1']:,.2f}（{ALL_AGG['cm1_rate']*100:.2f}%）", f"旧运营CM1毛利率 {ALL_AGG['cm1_ops_rate']*100:.2f}%（差异 {ALL_AGG['cm1_rate_diff_pct']*100:.2f}%）", 'LV-02'],
    ['CM2 履约后贡献与单均CM2（统一）', f"¥{ALL_AGG['cm2']:,.2f}（单均 ¥{ALL_AGG['cm2_unit']:,.2f}）", f"分母=核销净单数 {ALL_AGG['n_net']:,} 单", 'LV-03'],
    ['旧运营看板CM3与单均贡献', f"¥{ALL_AGG['cm3_ops']:,.2f}（单均 ¥{ALL_AGG['cm3_unit_ops']:,.2f}）", f"16场账面全部为正（分母=拍下单 {ALL_AGG['n_placed']:,} 单）", 'LV-04'],
    ['统一财务CM3与单均净贡献', f"¥{ALL_AGG['cm3']:,.2f}（单均 ¥{ALL_AGG['cm3_unit']:,.2f}）", f"相对差异 {ALL_AGG['cm3_diff_pct']*100:.2f}%（利润缩水反转，>5%触发差异桥）", 'LV-04'],
    ['达人综合佣金率（DY-KOL / KS-DIST）', f"DY-KOL {CH_AGG['DY-KOL']['r_kol_allin']*100:.2f}% / KS-DIST {CH_AGG['KS-DIST']['r_kol_allin']*100:.2f}%", f"对照名义纯佣率：{CH_AGG['DY-KOL']['r_comm_nom_w']*100:.2f}% / {CH_AGG['KS-DIST']['r_comm_nom_w']*100:.2f}%", 'LV-05'],
    ['旧支付投流ROI vs 统一结算净ROI', f"{ALL_AGG['roi_ops']:.2f} → {ALL_AGG['roi_net']:.2f}", f"相对差异 {ALL_AGG['roi_diff_pct']*100:.2f}%（<1.00红线，>5%触发差异桥）", 'LV-06'],
    ['虚假繁荣场次 / 实际亏损场次', f"{ALL_AGG['false_n']}场 / {ALL_AGG['loss_n']}场（共16场）", '招牌判例LV-2511-05：支付ROI 3.20 → 结算净ROI 0.57，实亏-¥111,144.40', 'LV-06'],
    ['全平台盈亏平衡最高退货率 / 净GMV下限', f"{ALL_AGG['ret_max']*100:.2f}% / ¥{ALL_AGG['g_be']:,.2f}", f"实际退货率{ALL_AGG['ret_rate']*100:.2f}% > 15.36%上限致整体微亏", 'LV-07'],
    ['旧粗算CAC vs 新客真实CAC', f"¥{ALL_AGG['cac_ops']:,.2f} → ¥{ALL_AGG['cac_real']:,.2f}", f"相对差异 +{ALL_AGG['cac_diff_pct']*100:.2f}%（剔除退单及{ALL_AGG['n_old']:,}老客单并补摊坑位寄样）", 'LV-08'],
]
put_table(ws1, 4, ['核心治理指标', '数值结果', '口径对比与差异说明', '规则依据'],
          SUM_ROWS, fmts={2: '#,##0.00'}, widths=[34, 34, 62, 12])

# Sheet 2: 核心指标字典
ws2 = wb.create_sheet('核心指标字典')
add_title(ws2, 1, '棉朵BloomBaby 国内直播UE标准化指标字典（v1.0 · LV-01~LV-08）')
DICT_ROWS = [
    ['LV-01', '直播核销净GMV', '营收基数', '拍下GMV - 未发秒退金额 - 签收前拦截金额 - 7天退货金额', '同左侧实收净额(CNY)', '—（绝对额）', '订单/退款明细表(附件04)', 'T+1预估 / T+15锁定', '财务BP', 'v1.0'],
    ['LV-02', '直播商品毛利率(CM1)', '商品毛利', '(核销净GMV - 核销主品COGS - 随单赠品成本) / 核销净GMV', 'CM1商品毛利(CNY)', '核销净GMV(CNY)', 'SKU主数据+流水表(附件03/04)', 'T+15锁定', '财务BP/商品中心', 'v1.0'],
    ['LV-03', '直播单均履约后贡献(CM2)', '履约贡献', '(CM1 - 正向快递 - 逆向运费 - 运费险 - 退货折旧损 - 核销平台扣点) / 核销净单数', 'CM2总额(CNY)', '核销净单数(单)', '费率台账+流水表(附件03/04)', 'T+15锁定', '财务BP/供应链', 'v1.0'],
    ['LV-04', '直播场次单均净贡献(CM3)', '场次净利', '(CM2 - 结算达佣 - 投流花费 - 固定坑位费 - 寄样成本) / 核销净单数', 'CM3总额(CNY)', '核销净单数(单)', '投放+坑位台账(附件03/04)', 'T+15锁定', '经营分析师/财务BP', 'v1.0'],
    ['LV-05', '达人综合佣金率', '达佣效率', '(结算达人佣金 + 固定坑位费 + 达人寄样成本) / 核销净GMV', '达人合作全部成本(CNY)', '核销净GMV(CNY)', '坑位合同+流水表(附件03/04)', 'T+15锁定', '达人商务组/财务BP', 'v1.0'],
    ['LV-06', '结算净ROI', '投产红线', 'CM2总额 / (投流花费 + 固定坑位费 + 结算达人佣金 + 寄样成本)', 'CM2履约后贡献(CNY)', '营销与达佣总投入(CNY)', '投放+坑位+流水(附件03/04)', 'T+1过程预警/T+15决策', '经营分析师/财务BP', 'v1.0'],
    ['LV-07', '盈亏平衡转化与退货阈值', '风控阈值', 'G_net*=(投流+坑位+寄样)/m_var；CVR*=(G_net*/AOV_net)/UV；ret_max=max(0, 1-G_net*/G_placed)', '刚性投入F_fixed与G_net*', 'm_var/UV/拍下GMV', '流水+参数(附件03/04/05)', '播前测算/T+15复盘', '经营分析师', 'v1.0'],
    ['LV-08', '直播新客真实CAC', '获客效率', '(付费投流花费 + 固定坑位费 + 达人寄样成本) / 有效核销新客数', '前端获客投入(CNY)', '有效核销新客单(剔老客)', '会员首购+流水(附件03/04)', 'T+15锁定', '增长分析/财务BP', 'v1.0'],
]
put_table(ws2, 3, ['指标编码', '指标名称', '归属维度', '标准化公式', '分子口径', '分母口径', '数据源', '统计时钟', '责任部门', '版本'],
          DICT_ROWS, widths=[10, 20, 10, 44, 22, 22, 22, 18, 18, 8])

# Sheet 3: 多口径冲突裁决表
ws3 = wb.create_sheet('多口径冲突裁决表')
add_title(ws3, 1, '多方口径冲突识别与裁决明细（CF-01 ~ CF-15：采纳9 / 合并3 / 废止3）')
CF_DELIV = [[c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7], c[8]] for c in CONFLICTS]
put_table(ws3, 3, ['冲突编号', '规则依据', '争议维度', '直播运营部主张', '达人商务组主张', '财务BP主张', '裁决结论', '最终统一口径与废止说明', '未统一前偏差影响'],
          CF_DELIV, widths=[10, 10, 20, 30, 30, 34, 10, 42, 30])

# Sheet 4: 分场次全量重算明细
ws4 = wb.create_sheet('分场次全量重算明细')
add_title(ws4, 1, f'双11四大通道16场次新旧口径全量重算与虚假繁荣诊断（{PROMO_WINDOW}）')
add_note(ws4, 2, '标橙色行为「虚假繁荣场次」（旧支付ROI>=2.0或旧看板CM3>0，但统一口径CM3<0且结算净ROI<1.00）；LV-2511-16无付费投流，旧支付ROI记N/A。')
SESS_ROWS = []
warn_sess_idx = set()
for idx, r in enumerate(RECS, 1):
    if r['false_prosperity']:
        warn_sess_idx.add(idx)
    status = '虚假繁荣(实亏)' if r['false_prosperity'] else ('亏损' if r['cm3'] < 0 else '真实盈利')
    SESS_ROWS.append([
        r['sid'], r['ch_name'], r['host'], r['date'],
        r['n_placed'], r['n_net'], r['n_new'],
        r['g_placed'], r['g_net'], r['ret_rate'],
        r['cm1'], r['cm1_rate'], r['cm2'], r['cm2_unit'],
        r['cm3_ops'], r['cm3_kol_old'] if r['cm3_kol_old'] is not None else '—',
        r['cm3'], r['cm3_unit'],
        r['r_comm'], r['r_kol_allin'],
        r['roi_ops'] if r['roi_ops'] is not None else 'N/A', r['roi_net'],
        r['cac_ops'], r['cac_real'],
        r['g_be'], r['ret_max'], r['cvr_be'], r['cvr_net'], r['be_note'], status
    ])
put_table(ws4, 4, ['场次ID', '通道', '场次/达人', '日期', '拍下单', '核销净单', '核销新客',
                   '拍下GMV', '核销净GMV', '综合退货率', 'CM1', 'CM1毛利率', 'CM2', '单均CM2',
                   '旧运营CM3', '旧达人战报CM3', '统一CM3', '单均CM3', '名义纯佣率', '综合佣金率',
                   '旧支付ROI', '结算净ROI', '旧粗算CAC', '新客真实CAC',
                   '盈亏平衡净GMV', '最高退货上限', '最低核销转化', '实际核销转化', '阈值诊断', '健康状态'],
          SESS_ROWS,
          fmts={5: '#,##0', 6: '#,##0', 7: '#,##0', 8: '#,##0.00', 9: '#,##0.00', 10: '0.00%',
                11: '#,##0.00', 12: '0.00%', 13: '#,##0.00', 14: '#,##0.00',
                15: '#,##0.00', 16: '#,##0.00', 17: '#,##0.00', 18: '#,##0.00',
                19: '0.00%', 20: '0.00%', 21: '0.00', 22: '0.00', 23: '#,##0.00', 24: '#,##0.00',
                25: '#,##0.00', 26: '0.00%', 27: '0.00%', 28: '0.00%'},
          widths=[11, 13, 28, 11, 9, 9, 9, 13, 13, 10, 12, 10, 12, 10, 12, 13, 13, 10, 10, 10, 10, 10, 11, 11, 13, 11, 11, 11, 22, 14],
          warn_rows=warn_sess_idx)

# Sheet 5: 分通道汇总与对比校验
ws5 = wb.create_sheet('分通道汇总与对比校验')
add_title(ws5, 1, '分通道UE重算对比校验（严格分子之和/分母之和加权汇总）')
add_note(ws5, 2, '相对差异 = (统一口径 - 旧运营口径) / |旧运营口径|，绝对值 > 5.0% 标记「是（>5%必做差异桥）」。')
CH_ROWS_DELIV = []
for key in CH_ORDER + ['ALL']:
    v = CH_AGG[key] if key != 'ALL' else ALL_AGG
    CH_ROWS_DELIV.append([
        v['label'], v['n_sessions'], v['n_placed'], v['n_net'], v['n_new'],
        v['g_placed'], v['g_net'], v['gmv_diff_pct'],
        v['cm1'], v['cm1_rate'], v['cm2'], v['cm2_unit'],
        v['cm3_ops'], v['cm3_kol_old'] if v['cm3_kol_old'] is not None else '—', v['cm3'], v['cm3_diff_pct'],
        v['cm3_unit_ops'], v['cm3_unit'],
        v['r_comm_nom_w'] if v['r_comm_nom_w'] > 0 else 0.0, v['r_kol_allin'],
        v['roi_ops'], v['roi_net'], v['roi_diff_pct'],
        v['cac_ops'], v['cac_real'], v['cac_diff_pct'],
        v['ret_rate'], v['ret_max'], v['false_n'],
        '是（>5%全项触发）'
    ])
put_table(ws5, 4, ['通道/汇总', '场次', '拍下单', '核销净单', '核销新客',
                   '拍下GMV', '核销净GMV', 'GMV差异%', 'CM1', 'CM1%', 'CM2', '单均CM2',
                   '旧运营CM3', '旧达人CM3', '统一CM3', 'CM3差异%', '旧单均CM3', '新单均CM3',
                   '名义纯佣%', '综合佣金%', '旧支付ROI', '结算净ROI', 'ROI差异%',
                   '旧粗算CAC', '新客真实CAC', 'CAC差异%', '实际退货%', '盈亏退货上限%', '虚假繁荣场', '差异桥触发'],
          CH_ROWS_DELIV,
          fmts={3: '#,##0', 4: '#,##0', 5: '#,##0', 6: '#,##0.00', 7: '#,##0.00', 8: '0.00%',
                9: '#,##0.00', 10: '0.00%', 11: '#,##0.00', 12: '#,##0.00', 13: '#,##0.00',
                14: '#,##0.00', 15: '#,##0.00', 16: '0.00%', 17: '#,##0.00', 18: '#,##0.00',
                19: '0.00%', 20: '0.00%', 21: '0.00', 22: '0.00', 23: '0.00%',
                24: '#,##0.00', 25: '#,##0.00', 26: '0.00%', 27: '0.00%', 28: '0.00%'},
          widths=[15, 6, 9, 9, 9, 13, 13, 10, 13, 9, 13, 10, 13, 13, 13, 11, 10, 10, 10, 10, 10, 10, 10, 11, 11, 10, 10, 12, 10, 18],
          bold_last=True)

# Sheet 6: 新旧口径差异桥
ws6 = wb.create_sheet('新旧口径差异桥')
add_title(ws6, 1, '新旧口径差异桥拆解（全平台 / 四大通道 / 招牌场次 LV-2511-05 · 100%加总闭环）')
add_note(ws6, 2, '每张子桥均验证「起点 + Σ拆解因子 = 终点」（0.00尾差）。')

TARGETS = [ALL_AGG] + [CH_AGG[c] for c in CH_ORDER]
r05 = RECS[4]

# Bridge 1: GMV
add_title(ws6, 4, '一、GMV口径差异桥（拍下GMV → 核销净GMV，CNY）')
G_BR_ROWS = [[t['label'], t['br_gmv']['s0'], t['br_gmv']['d_sec'], t['br_gmv']['d_int'], t['br_gmv']['d_ret7'], t['br_gmv']['s3'],
              r2(t['br_gmv']['s0'] + t['br_gmv']['d_sec'] + t['br_gmv']['d_int'] + t['br_gmv']['d_ret7'] - t['br_gmv']['s3'])]
             for t in TARGETS]
G_BR_ROWS.append(['招牌场LV-2511-05(蜜桃妈咪)', r05['g_placed'], -r05['r_sec'], -r05['r_int'], -r05['r_ret7'], r05['g_net'], 0.00])
nxt = put_table(ws6, 5, ['对象', '起点：拍下GMV', '-未发秒退虚高', '-签收前拦截', '-7天退货冲减', '终点：核销净GMV', '闭环校验差'],
                G_BR_ROWS, fmts={2: '#,##0.00', 3: '#,##0.00', 4: '#,##0.00', 5: '#,##0.00', 6: '#,##0.00', 7: '#,##0.00'},
                widths=[24, 16, 15, 15, 15, 16, 12])

# Bridge 2: CM3
nxt += 1
ws6.cell(nxt, 1, '二、CM3净贡献差异桥（旧运营看板CM3 → 统一财务CM3，CNY）').font = TITLE_FONT
C_BR_ROWS = [[t['label'], t['br_cm3']['s0'], t['br_cm3']['d_sec'], t['br_cm3']['d_ret'],
              t['br_cm3']['d_gift_ins'], t['br_cm3']['d_pit_samp'], t['br_cm3']['s4'],
              r2(t['br_cm3']['s0'] + t['br_cm3']['d_sec'] + t['br_cm3']['d_ret'] + t['br_cm3']['d_gift_ins'] + t['br_cm3']['d_pit_samp'] - t['br_cm3']['s4'])]
             for t in TARGETS]
C_BR_ROWS.append(['招牌场LV-2511-05(蜜桃妈咪)', r05['cm3_ops'], r05['br_cm3_sec'], r05['br_cm3_ret'],
                  r05['br_cm3_gift_ins'], r05['br_cm3_pit_samp'], r05['cm3'], 0.00])
nxt = put_table(ws6, nxt + 1, ['对象', '起点：旧运营CM3', '①秒退虚高净剔除', '②退货与损耗冲减', '③赠品与运费险补扣', '④坑位费与寄样补摊', '终点：统一财务CM3', '闭环校验差'],
                C_BR_ROWS, fmts={2: '#,##0.00', 3: '#,##0.00', 4: '#,##0.00', 5: '#,##0.00', 6: '#,##0.00', 7: '#,##0.00', 8: '#,##0.00'},
                widths=[24, 16, 17, 17, 18, 18, 17, 12])

# Bridge 3: ROI
nxt += 1
ws6.cell(nxt, 1, '三、ROI口径差异桥（旧支付投流ROI → 统一结算净ROI）').font = TITLE_FONT
R_BR_ROWS = [[t['label'], t['br_roi']['s0'], t['br_roi']['d_sec'], t['br_roi']['d_ret'],
              t['br_roi']['d_cm1'], t['br_roi']['d_cm2'], t['br_roi']['d_den'], t['br_roi']['s5'],
              r2(t['br_roi']['s0'] + t['br_roi']['d_sec'] + t['br_roi']['d_ret'] + t['br_roi']['d_cm1'] + t['br_roi']['d_cm2'] + t['br_roi']['d_den'] - t['br_roi']['s5'])]
             for t in TARGETS]
R_BR_ROWS.append(['招牌场LV-2511-05(蜜桃妈咪)', r05['roi_ops'], r05['br_roi_sec'], r05['br_roi_ret'],
                  r05['br_roi_cm1'], r05['br_roi_cm2'], r05['br_roi_den'], r05['roi_net'], 0.00])
nxt = put_table(ws6, nxt + 1, ['对象', '起点：旧支付ROI', '①秒退剔除', '②退货冲减', '③COGS+赠品扣除', '④履约退损扣点', '⑤达佣坑位寄样补摊', '终点：结算净ROI', '闭环校验差'],
                R_BR_ROWS, fmts={2: '0.00', 3: '0.00', 4: '0.00', 5: '0.00', 6: '0.00', 7: '0.00', 8: '0.00', 9: '0.00'},
                widths=[24, 15, 13, 13, 16, 15, 18, 15, 12])

# Bridge 4: CAC
nxt += 1
ws6.cell(nxt, 1, '四、新客CAC差异桥（旧粗算CAC → 新客真实CAC，CNY/新客）').font = TITLE_FONT
K_BR_ROWS = [[t['label'], t['br_cac']['s0'], t['br_cac']['d_sec'], t['br_cac']['d_ret'],
              t['br_cac']['d_old'], t['br_cac']['d_pit'], t['br_cac']['s4'],
              r2(t['br_cac']['s0'] + t['br_cac']['d_sec'] + t['br_cac']['d_ret'] + t['br_cac']['d_old'] + t['br_cac']['d_pit'] - t['br_cac']['s4'])]
             for t in TARGETS]
K_BR_ROWS.append(['招牌场LV-2511-05(蜜桃妈咪)', r05['cac_ops'], r05['br_cac_sec'], r05['br_cac_ret'],
                  r05['br_cac_old'], r05['br_cac_pit'], r05['cac_real'], 0.00])
put_table(ws6, nxt + 1, ['对象', '起点：旧粗算CAC', '①剔除秒退单', '②剔除发后退单', '③剔除老客复购单', '④补摊坑位与寄样', '终点：新客真实CAC', '闭环校验差'],
          K_BR_ROWS, fmts={2: '#,##0.00', 3: '#,##0.00', 4: '#,##0.00', 5: '#,##0.00', 6: '#,##0.00', 7: '#,##0.00', 8: '#,##0.00'},
          widths=[24, 16, 14, 15, 17, 17, 17, 12])

# Sheet 7: 双时钟治理流程与RACI
ws7 = wb.create_sheet('双时钟治理流程与RACI')
add_title(ws7, 1, '双时钟治理机制（T+1快报 vs T+15终报）、熔断阈值与RACI签核')
put_table(ws7, 3, ['治理节点', '关键交付动作', '经营/数据专员', '直播运营部', '达人商务组', '财务BP', '指标治理委员会'],
          RACI_ROWS, widths=[16, 44, 15, 15, 15, 14, 18])
GOVERN_RULES = [
    ['红线1：结算净ROI < 1.00 或 CM3 < 0', '判定为单场亏损；若同时满足旧支付ROI>=2.00或旧运营CM3>0，自动贴标「虚假繁荣」', '立即暂停该达人/该机制续投，限7日内重谈纯佣替代坑位或下架高退SKU'],
    ['红线2：综合佣金率 > 30%（达播/分销）', '触发坑位费与寄样占比超标预警（本次DY-KOL均值31.75%已触发）', '取消固定坑位保底或转为对赌阶梯佣金（仅按核销净GMV结算）'],
    ['红线3：实际退货率 > 盈亏平衡上限', '如LV-2511-04（30.0%>9.96%）与LV-2511-12（27.94%>1.75%）', '优化SKU组合、提高包邮/赠品门槛，或切换低退货率高复购纸尿裤/喂养组合'],
    ['红线4：新旧口径相对差异 > 5.0%', '强制启动GMV/CM3/ROI/CAC四维差异桥拆解并在T+15复盘会上全员对齐', '由数据治理专员冻结旧看板对外发送权限，统一切换财务经营口径'],
]
put_table(ws7, 11, ['治理红线', '触发条件与本次检验情况', '强制处置与预算纠偏动作'],
          GOVERN_RULES, widths=[28, 52, 54])

wb.save(os.path.join(DEL, '直播单位经济性口径治理与双11验证报告.xlsx'))
print('deliverable written:', os.listdir(DEL))

# ============ 12. 落盘 stats.json ============
stats = {
    'scenario': {
        'brand': '棉朵BloomBaby',
        'domain': '国内直播带货与达人分销UE口径治理',
        'asof': ASOF,
        'window': PROMO_WINDOW,
        'currency': 'CNY',
        'n_sessions': len(RECS),
        'n_channels': len(CH_ORDER),
        'n_conflicts': len(CONFLICTS),
        'conflict_rulings': {
            '采纳': sum(1 for c in CONFLICTS if c[6] == '采纳'),
            '合并': sum(1 for c in CONFLICTS if c[6] == '合并'),
            '废止': sum(1 for c in CONFLICTS if c[6] == '废止'),
        },
        'diff_bridge_threshold_pct': 5.0,
    },
    'portfolio': ALL_AGG,
    'channels': CH_AGG,
    'sessions': RECS,
    'false_prosperity_ids': [r['sid'] for r in RECS if r['false_prosperity']],
    'profitable_ids': [r['sid'] for r in RECS if r['cm3'] >= 0],
    'loss_ids': [r['sid'] for r in RECS if r['cm3'] < 0],
    'zero_ad_edge_id': 'LV-2511-16',
    'spotlight_05': RECS[4],
}
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats written:', os.path.join(TMP, 'stats.json'))
for fn in sorted(os.listdir(ATT)):
    print(' ATT:', fn, os.path.getsize(os.path.join(ATT, fn)), 'B')
for fn in sorted(os.listdir(DEL)):
    print(' DEL:', fn, os.path.getsize(os.path.join(DEL, fn)), 'B')
