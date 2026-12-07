#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
tid=7709037473921535807 评估舆情影响等级（P2 meta_hit=false）
场景：棉朵BloomBaby 2026 国内线下直营旗舰店（SH-S01 上海静安旗舰店、CD-S01 成都春熙旗舰店）
+ 微信小程序高净值会员私域社群“大促价保与母婴室/体验服务纠纷”突发客诉舆情影响等级评估（纯 CNY 口径）。
产出：attachments 5份 + deliverables 1份（7 Sheet，含真实 Excel 公式）+ tmp/stats.json。
"""
import json
import os
import sys

import openpyxl
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037473921535807'
BRAND = '棉朵BloomBaby'
COMPANY = '棉朵（上海）母婴科技有限公司'
EVENT_ID = 'EVT-20260315-01'
EVAL_TIME = '2026-03-16 14:00'
PROMO_END = '2026-03-12'
COUPON_DROP_DATE = '2026-03-13'
CONFLICT_START = '2026-03-14'
VOUCHER_REDEEM_RATE = 0.80  # 礼券预期核销率 80%（OPN-06）
PRICE_PROTECT_DAYS = 14     # 大促价保期 14 天（OPN-06）

# ============================================================
# 1. 8 个突发舆情子事件主清单（覆盖 SH-S01 / CD-S01 / WX-PVT）
# ============================================================
SUB_EVENTS = [
    dict(
        ep='EP-01', site='SH-S01', site_name='上海静安旗舰店',
        recv='2026-03-14 14:20', issue_type='复合叠加纠纷',
        topic='大促价保拒退叠加母婴室预约宕机排队冲突',
        skus='BB-1100/CS-200', status='未平息', safety_sanitation='否',
        store_loss_share=0.68, reserve_cny=3500.00,
        owner_hint='门店店长+总部危机公关'
    ),
    dict(
        ep='EP-02', site='SH-S01', site_name='上海静安旗舰店',
        recv='2026-03-14 16:45', issue_type='价保纠纷',
        topic='双人推车与安全座椅大促后补券价差集体退差',
        skus='BB-1000/CS-200', status='协商中', safety_sanitation='否',
        store_loss_share=0.28, reserve_cny=0.00,
        owner_hint='静安店长+零售大区督导'
    ),
    dict(
        ep='EP-03', site='CD-S01', site_name='成都春熙旗舰店',
        recv='2026-03-14 15:30', issue_type='母婴室与服务纠纷',
        topic='母婴室哺乳台消毒液残留异味及地垫湿滑卫生安全投诉',
        skus='母婴室体验服务', status='未平息', safety_sanitation='是',
        store_loss_share=0.22, reserve_cny=2000.00,
        owner_hint='春熙店长+门店质安督导'
    ),
    dict(
        ep='EP-04', site='CD-S01', site_name='成都春熙旗舰店',
        recv='2026-03-15 11:10', issue_type='复合叠加纠纷',
        topic='护脊床垫与婴儿车价保拒退叠加店员推诿话术争议',
        skus='CM-90/BB-1000', status='未平息', safety_sanitation='否',
        store_loss_share=0.54, reserve_cny=0.00,
        owner_hint='春熙店长+资深客服主管'
    ),
    dict(
        ep='EP-05', site='WX-PVT', site_name='微信小程序私域社群',
        recv='2026-03-14 20:15', issue_type='价保纠纷',
        topic='黑钻VIP私域群不满新客满1500减260补券背刺接龙外流',
        skus='BB-1100/BB-1000/CM-90', status='未平息', safety_sanitation='否',
        store_loss_share=0.00, reserve_cny=0.00,
        owner_hint='私域会员总监+品牌公关'
    ),
    dict(
        ep='EP-06', site='CD-S01', site_name='成都春熙旗舰店',
        recv='2026-03-15 14:40', issue_type='母婴室与服务纠纷',
        topic='周末母婴室线上预约系统卡顿致带娃排队超时投诉',
        skus='母婴室预约系统', status='协商中', safety_sanitation='否',
        store_loss_share=0.24, reserve_cny=0.00,
        owner_hint='春熙值班店长+门店体验专员'
    ),
    dict(
        ep='EP-07', site='WX-PVT', site_name='微信小程序私域社群',
        recv='2026-03-15 17:20', issue_type='价保纠纷',
        topic='铂金社群辅食机与床品满减凑单赠品折价口径误解',
        skus='FM-02/BS-4P', status='待定案', safety_sanitation='否',
        store_loss_share=0.00, reserve_cny=0.00,
        owner_hint='私域社群运营专员'
    ),
    dict(
        ep='EP-08', site='SH-S01', site_name='上海静安旗舰店',
        recv='2026-03-16 10:05', issue_type='价保纠纷',
        topic='预热期超14天购入与员工内购特价订单常规价保咨询',
        skus='MB-300/CM-90', status='待定案', safety_sanitation='否',
        store_loss_share=0.04, reserve_cny=0.00,
        owner_hint='静安值班客服专员'
    ),
]
EP_IDS = [e['ep'] for e in SUB_EVENTS]

# ============================================================
# 2. 双店历史基线与 10 日（3日实测+7日延续）逐日客流/转化/联单数据
# ============================================================
STORE_BASE = {
    'SH-S01': dict(
        store_name='上海静安旗舰店', city='上海',
        n0=420, cr0=0.20, p_main=920.0, ar0=0.45, p_add=380.0,
        base_window='2026-02-28~2026-03-13（14日平滑日均）'
    ),
    'CD-S01': dict(
        store_name='成都春熙旗舰店', city='成都',
        n0=360, cr0=0.18, p_main=780.0, ar0=0.40, p_add=320.0,
        base_window='2026-02-28~2026-03-13（14日平滑日均）'
    ),
}

STORE_DAYS = [
    # (store, date, stage_type, traffic_n1, cr1, attach_ar1)
    ('SH-S01', '2026-03-14', '突发期实测', 310, 0.155, 0.300),
    ('SH-S01', '2026-03-15', '突发期实测', 275, 0.140, 0.250),
    ('SH-S01', '2026-03-16', '突发期实测/日化', 305, 0.150, 0.280),
    ('SH-S01', '2026-03-17', '7日延续预测', 330, 0.160, 0.320),
    ('SH-S01', '2026-03-18', '7日延续预测', 345, 0.165, 0.340),
    ('SH-S01', '2026-03-19', '7日延续预测', 360, 0.175, 0.360),
    ('SH-S01', '2026-03-20', '7日延续预测', 375, 0.180, 0.380),
    ('SH-S01', '2026-03-21', '7日延续预测', 390, 0.185, 0.400),
    ('SH-S01', '2026-03-22', '7日延续预测', 400, 0.190, 0.420),
    ('SH-S01', '2026-03-23', '7日延续预测', 410, 0.195, 0.430),

    ('CD-S01', '2026-03-14', '突发期实测', 295, 0.150, 0.310),
    ('CD-S01', '2026-03-15', '突发期实测', 270, 0.140, 0.280),
    ('CD-S01', '2026-03-16', '突发期实测/日化', 285, 0.145, 0.290),
    ('CD-S01', '2026-03-17', '7日延续预测', 305, 0.155, 0.320),
    ('CD-S01', '2026-03-18', '7日延续预测', 315, 0.160, 0.340),
    ('CD-S01', '2026-03-19', '7日延续预测', 325, 0.165, 0.350),
    ('CD-S01', '2026-03-20', '7日延续预测', 335, 0.170, 0.360),
    ('CD-S01', '2026-03-21', '7日延续预测', 345, 0.175, 0.380),
    ('CD-S01', '2026-03-22', '7日延续预测', 350, 0.175, 0.390),
    ('CD-S01', '2026-03-23', '7日延续预测', 355, 0.180, 0.395),
]

# ============================================================
# 3. 附件02：大众点评/本地生活公域明细 + 私域社群 + 外部监管信号
# ============================================================
# (post_id, ep, platform, city_site, author_type, content_type, pub_time,
#  hot_rank_num, new_bad_reviews, views, likes, comments, favs, shares,
#  sentiment, status, note)
# hot_rank_num: 1~5 -> Top5; 6~15 -> Top6~15; 0 -> 未上榜
PUBLIC_POSTS = [
    ('POST-01', 'EP-01', '大众点评', '上海-SH-S01', '黑钻VIP', '热榜词条', '2026-03-14 19:20',
     3, 6, 185000, 8200, 2150, 4850, 3200, '极度负面', '有效', '登上上海静安母婴热门榜Top3，含现场排队与价保截图'),
    ('POST-02', 'EP-01', '小红书同城', '上海-SH-S01', '本地母婴KOL', '图文避雷', '2026-03-15 10:12',
     0, 0, 92000, 4100, 980, 2300, 720, '极度负面', '有效', '本地宝妈KOL转发静安店母婴室排队与大促差价实录'),
    ('POST-03', 'EP-01', '大众点评', '上海-SH-S01', '铂金VIP', '门店差评', '2026-03-15 15:40',
     0, 5, 28000, 1450, 320, 610, 180, '负面', '有效', '带娃现场等待40分钟且价保被拒实名差评'),
    ('POST-04', 'EP-01', '大众点评', '上海-SH-S01', '普通探店客', '门店差评', '2026-03-15 16:05',
     0, 4, 19000, 3100, 120, 90, 50, '负面', '已剔除-同IP水军批量刷评', '同设备集中发布同质短评，按OPN-06剔除'),

    ('POST-05', 'EP-02', '小红书同城', '上海-SH-S01', '黑钻VIP', '图文避雷', '2026-03-14 21:08',
     0, 0, 36000, 1450, 420, 780, 300, '负面', '有效', '晒静安店BB-1100小票与私域补券价差对比'),
    ('POST-06', 'EP-02', '大众点评', '上海-SH-S01', '铂金VIP', '门店差评', '2026-03-15 11:30',
     0, 4, 14500, 510, 130, 210, 60, '负面', '有效', '门店差评集中反馈大件价保口径不透明'),

    ('POST-07', 'EP-03', '美团本地生活', '成都-CD-S01', '铂金VIP', '热榜词条', '2026-03-14 18:10',
     9, 3, 54000, 1980, 540, 1220, 460, '极度负面', '有效', '登上成都春熙亲子榜Top9，反映母婴室消毒异味与地垫湿滑'),
    ('POST-08', 'EP-03', '大众点评', '成都-CD-S01', '黑钻VIP', '门店差评', '2026-03-15 09:45',
     0, 3, 18200, 640, 190, 310, 80, '极度负面', '有效', '晒母婴室地面水渍与宝宝红痕图片'),

    ('POST-09', 'EP-04', '大众点评', '成都-CD-S01', '铂金VIP', '门店差评', '2026-03-15 13:20',
     0, 5, 16000, 480, 160, 240, 100, '负面', '有效', '护脊床垫价保遭拒且店员回复态度生硬'),
    ('POST-10', 'EP-04', '美团本地生活', '成都-CD-S01', '普通探店客', '门店差评', '2026-03-15 14:02',
     0, 2, 22000, 2600, 410, 800, 190, '负面', '已剔除-非本次事件历史旧评', '系2025年物流旧评截屏重复搬运，按OPN-06剔除'),

    ('POST-11', 'EP-05', '小红书同城', '同城泛化', '黑钻VIP', '图文避雷', '2026-03-15 00:15',
     0, 0, 112000, 4150, 1280, 2120, 1050, '极度负面', '有效', '黑钻会员晒微信群接龙长图吐槽新客券背刺老客'),
    ('POST-12', 'EP-05', '大众点评', '上海-SH-S01', '黑钻VIP', '门店差评', '2026-03-15 12:18',
     0, 5, 29000, 1100, 340, 490, 210, '负面', '有效', '私域会员溢流至静安点评问答区批量差评'),
    ('POST-13', 'EP-05', '大众点评', '成都-CD-S01', '铂金VIP', '门店差评', '2026-03-15 14:50',
     0, 4, 24000, 890, 250, 380, 140, '负面', '有效', '私域会员溢流至春熙点评评论区吐槽补券机制'),

    ('POST-14', 'EP-06', '大众点评', '成都-CD-S01', '铂金VIP', '门店差评', '2026-03-15 16:40',
     0, 3, 21000, 820, 210, 430, 190, '负面', '有效', '周末带娃到店预约码扫不出导致现场排队35分钟'),
    ('POST-15', 'EP-06', '抖音同城', '成都-CD-S01', '普通探店客', '同城短视频', '2026-03-15 19:05',
     0, 0, 12500, 310, 85, 120, 45, '中性观望', '有效', '拍摄春熙店门口母婴室候区排队画面'),

    ('POST-16', 'EP-07', '小红书同城', '同城泛化', '铂金VIP', '图文避雷', '2026-03-15 20:10',
     0, 0, 9800, 280, 95, 110, 55, '负面', '有效', '质疑辅食机赠品折算价差计算方式'),
    ('POST-17', 'EP-07', '大众点评', '上海-SH-S01', '铂金VIP', '门店差评', '2026-03-16 09:30',
     0, 2, 5200, 140, 45, 35, 20, '中性观望', '有效', '小程序自提订单凑单口径问询差评'),
]

# 私域微信社群监控（12 个社群，EP-08 无社群发酵）
# (grp_id, ep, site, grp_name, total_members, vip_members, active_complainers, chain_msgs, mood, cross_leak)
WECHAT_GROUPS = [
    ('GRP-01', 'EP-01', 'SH-S01', 'SH-S01静安黑钻孕妈VIP1群', 125, 110, 24, 186, '激烈接龙', '是'),
    ('GRP-02', 'EP-01', 'SH-S01', 'SH-S01静安亲子体验2群', 180, 92, 22, 94, '集中质询', '否'),
    ('GRP-03', 'EP-02', 'SH-S01', 'SH-S01华东大件售后保障群', 150, 88, 18, 112, '集中质询', '是'),
    ('GRP-04', 'EP-02', 'SH-S01', 'SH-S01静安铂金车主交流群', 110, 78, 9, 34, '零星讨论', '否'),
    ('GRP-05', 'EP-03', 'CD-S01', 'CD-S01春熙旗舰宝妈体验群', 160, 95, 10, 58, '集中质询', '否'),
    ('GRP-06', 'EP-04', 'CD-S01', 'CD-S01春熙大件VIP服务群', 140, 84, 11, 63, '集中质询', '否'),
    ('GRP-07', 'EP-05', 'WX-PVT', 'WX-PVT棉朵全国黑钻VIP主群', 200, 200, 48, 340, '激烈接龙', '是'),
    ('GRP-08', 'EP-05', 'WX-PVT', 'WX-PVT棉朵焕新大促高净值群', 180, 156, 32, 215, '激烈接龙', '是'),
    ('GRP-09', 'EP-05', 'WX-PVT', 'WX-PVT江浙沪铂金孕产社群', 160, 130, 20, 88, '集中质询', '否'),
    ('GRP-10', 'EP-06', 'CD-S01', 'CD-S01周末亲子预约通知群', 220, 105, 5, 19, '零星讨论', '否'),
    ('GRP-11', 'EP-07', 'WX-PVT', 'WX-PVT小程序铂金好物交流1群', 250, 190, 12, 42, '零星讨论', '否'),
    ('GRP-12', 'EP-07', 'WX-PVT', 'WX-PVT小程序春季辅食喂养群', 210, 110, 7, 21, '零星讨论', '否'),
]

# 外部监管与媒体信号明细（4 条）
# (sig_id, ep, channel, status, report_time, summary, is_formal_opn04)
REG_SIGNALS = [
    ('SIG-01', 'EP-01', '12315平台', '已立案受理', '2026-03-15 10:30',
     '上海静安消费者就大促价保拒退及现场服务纠纷向12315投诉并已正式受理立案', '是'),
    ('SIG-02', 'EP-03', '成都消保委', '已立案受理', '2026-03-15 14:15',
     '成都市消保委就春熙旗舰店母婴室消毒异味与地垫湿滑卫生安全问题受理调解', '是'),
    ('SIG-03', 'EP-02', '12315平台', '已提交未受理', '2026-03-16 09:10',
     '消费者线上提交退差申请单，尚处平台初审待分流状态，未正式立案', '否'),
    ('SIG-04', 'EP-05', '本地消费媒体', '关注观察中', '2026-03-16 11:20',
     '上海本地生活消费栏目编辑关注小红书私域截图，暂未发送正式采访函', '否'),
]

# ============================================================
# 4. 附件03 Sheet 2：受波及会员复购流失明细（34 行：32 有效黑钻/铂金 + 2 边界剔除）
# ============================================================
# 流失概率基准：高危流失-黑钻=0.45, 高危流失-铂金=0.35, 中危观望-黑钻=0.25, 中危观望-铂金=0.20, 低危可安抚=0.10
CHURN_RATE_MAP = {
    ('黑钻', '高危流失'): 0.45,
    ('铂金', '高危流失'): 0.35,
    ('黑钻', '中危观望'): 0.25,
    ('铂金', '中危观望'): 0.20,
    ('黑钻', '低危可安抚'): 0.10,
    ('铂金', '低危可安抚'): 0.10,
}

# (mem_id, ep, site, tier, gmv_past12, expected_gmv_next12, risk_level, status_flag)
# status_flag: '有效计入' | '剔除-非高净值银卡' | '剔除-已全额退货销户'
MEMBERS = [
    # EP-01 (6 valid: 3 高危黑钻 + 1 中危黑钻 + 2 铂金) -> churn = 22000*0.45 + 20000*0.45 + 24000*0.45 + 18000*0.25 + 16000*0.35 + 15000*0.20 = 9900+9000+10800+4500+5600+3000 = 42,800 (>=40,000 -> D3a=16)
    ('MB-001', 'EP-01', 'SH-S01', '黑钻', 24800.0, 22000.0, '高危流失', '有效计入'),
    ('MB-002', 'EP-01', 'SH-S01', '黑钻', 21600.0, 20000.0, '高危流失', '有效计入'),
    ('MB-003', 'EP-01', 'SH-S01', '黑钻', 26500.0, 24000.0, '高危流失', '有效计入'),
    ('MB-004', 'EP-01', 'SH-S01', '黑钻', 19400.0, 18000.0, '中危观望', '有效计入'),
    ('MB-005', 'EP-01', 'SH-S01', '铂金', 17200.0, 16000.0, '高危流失', '有效计入'),
    ('MB-006', 'EP-01', 'SH-S01', '铂金', 15800.0, 15000.0, '中危观望', '有效计入'),

    # EP-02 (4 valid: 2 黑钻 + 2 铂金) -> churn = 18000*0.25 + 16000*0.25 + 14000*0.35 + 12000*0.20 = 4500+4000+4900+2400 = 15,800 ([8k,20k) -> D3a=8)
    ('MB-007', 'EP-02', 'SH-S01', '黑钻', 20200.0, 18000.0, '中危观望', '有效计入'),
    ('MB-008', 'EP-02', 'SH-S01', '黑钻', 18500.0, 16000.0, '中危观望', '有效计入'),
    ('MB-009', 'EP-02', 'SH-S01', '铂金', 14900.0, 14000.0, '高危流失', '有效计入'),
    ('MB-010', 'EP-02', 'SH-S01', '铂金', 13200.0, 12000.0, '中危观望', '有效计入'),

    # EP-03 (4 valid: 1 黑钻 + 3 铂金) -> churn = 16000*0.45 + 12000*0.20 + 11000*0.20 + 10000*0.10 = 7200+2400+2200+1000 = 12,800 ([8k,20k) -> D3a=8)
    ('MB-011', 'EP-03', 'CD-S01', '黑钻', 18200.0, 16000.0, '高危流失', '有效计入'),
    ('MB-012', 'EP-03', 'CD-S01', '铂金', 13500.0, 12000.0, '中危观望', '有效计入'),
    ('MB-013', 'EP-03', 'CD-S01', '铂金', 12400.0, 11000.0, '中危观望', '有效计入'),
    ('MB-014', 'EP-03', 'CD-S01', '铂金', 11200.0, 10000.0, '低危可安抚', '有效计入'),

    # EP-04 (4 valid: 1 黑钻 + 3 铂金) -> churn = 18000*0.45 + 14000*0.20 + 12000*0.20 + 11000*0.20 = 8100+2800+2400+2200 = 15,500 ([8k,20k) -> D3a=8)
    ('MB-015', 'EP-04', 'CD-S01', '黑钻', 19600.0, 18000.0, '高危流失', '有效计入'),
    ('MB-016', 'EP-04', 'CD-S01', '铂金', 15100.0, 14000.0, '中危观望', '有效计入'),
    ('MB-017', 'EP-04', 'CD-S01', '铂金', 13800.0, 12000.0, '中危观望', '有效计入'),
    ('MB-018', 'EP-04', 'CD-S01', '铂金', 12100.0, 11000.0, '中危观望', '有效计入'),

    # EP-05 (8 valid: 5 黑钻 incl. 4 高危 + 3 铂金 + 1 银卡边界剔除) -> churn = 24000*0.45 + 22000*0.45 + 20000*0.45 + 18000*0.45 + 16000*0.25 + 15000*0.35 + 14000*0.20 + 12000*0.20 = 10800+9900+9000+8100+4000+5250+2800+2400 = 52,250 (>=40,000 -> D3a=16)
    ('MB-019', 'EP-05', 'WX-PVT', '黑钻', 27400.0, 24000.0, '高危流失', '有效计入'),
    ('MB-020', 'EP-05', 'WX-PVT', '黑钻', 24100.0, 22000.0, '高危流失', '有效计入'),
    ('MB-021', 'EP-05', 'WX-PVT', '黑钻', 21900.0, 20000.0, '高危流失', '有效计入'),
    ('MB-022', 'EP-05', 'WX-PVT', '黑钻', 19800.0, 18000.0, '高危流失', '有效计入'),
    ('MB-023', 'EP-05', 'WX-PVT', '黑钻', 17500.0, 16000.0, '中危观望', '有效计入'),
    ('MB-024', 'EP-05', 'WX-PVT', '铂金', 16400.0, 15000.0, '高危流失', '有效计入'),
    ('MB-025', 'EP-05', 'WX-PVT', '铂金', 15200.0, 14000.0, '中危观望', '有效计入'),
    ('MB-026', 'EP-05', 'WX-PVT', '铂金', 13100.0, 12000.0, '中危观望', '有效计入'),
    ('MB-027', 'EP-05', 'WX-PVT', '银卡', 4200.0, 3600.0, '中危观望', '剔除-非高净值银卡'),

    # EP-06 (3 valid: 1 黑钻 + 2 铂金 + 1 已全额退货销户剔除) -> churn = 16000*0.25 + 14000*0.20 + 12000*0.20 = 4000+2800+2400 = 9,200 ([8k,20k) -> D3a=8)
    ('MB-028', 'EP-06', 'CD-S01', '黑钻', 17900.0, 16000.0, '中危观望', '有效计入'),
    ('MB-029', 'EP-06', 'CD-S01', '铂金', 15300.0, 14000.0, '中危观望', '有效计入'),
    ('MB-030', 'EP-06', 'CD-S01', '铂金', 12800.0, 12000.0, '中危观望', '有效计入'),
    ('MB-031', 'EP-06', 'CD-S01', '铂金', 13600.0, 12500.0, '高危流失', '剔除-已全额退货销户'),

    # EP-07 (3 valid 铂金) -> churn = 14000*0.35 + 13000*0.20 + 11000*0.20 = 4900+2600+2200 = 9,700 ([8k,20k) -> D3a=8)
    ('MB-032', 'EP-07', 'WX-PVT', '铂金', 15400.0, 14000.0, '高危流失', '有效计入'),
    ('MB-033', 'EP-07', 'WX-PVT', '铂金', 14200.0, 13000.0, '中危观望', '有效计入'),
    ('MB-034', 'EP-07', 'WX-PVT', '铂金', 12000.0, 11000.0, '中危观望', '有效计入'),

    # EP-08 (2 valid 铂金) -> churn = 12000*0.20 + 11000*0.10 = 2400+1100 = 3,500 ((0,8k) -> D3a=4)
    ('MB-035', 'EP-08', 'SH-S01', '铂金', 13100.0, 12000.0, '中危观望', '有效计入'),
    ('MB-036', 'EP-08', 'SH-S01', '铂金', 11800.0, 11000.0, '低危可安抚', '有效计入'),
]

# ============================================================
# 5. 附件04：SKU 价差基准 & 价保/礼券赔付订单明细（32 条）
# ============================================================
SKU_BENCH = [
    ('BB-1100', '双人折叠婴儿车', 2399.0, 2079.0, '是'),
    ('BB-1000', '轻便婴儿车', 1699.0, 1439.0, '是'),
    ('CS-200', '提篮式安全座椅', 1199.0, 999.0, '是'),
    ('MB-300', '新生儿提篮', 1029.0, 879.0, '是'),
    ('CM-90', '护脊婴儿床垫90×190', 899.0, 739.0, '是'),
    ('FM-02', '辅食料理机', 569.0, 489.0, '是'),
    ('BS-4P', '婴儿床品4件套', 329.0, 279.0, '是'),
]
SKU_MAP = {s[0]: dict(name=s[1], lock=s[2], low=s[3], diff=round(s[2] - s[3], 2), wl=s[4]) for s in SKU_BENCH}

# 价保争议订单与赔付记录（含 2 笔超14天边界订单 + 1 笔员工内购特价边界订单 + 非价保类服务赔付礼券单）
# (ord_id, mem_id, ep, site, mem_tier, order_date, days_to_conflict, sku, qty, paid_unit, special_flag, service_note, voucher_face)
# 口径(OPN-06): 刚性退差价仅对 days_to_conflict <= 14 且 special_flag == '常规大促正价' 且 sku in SKU_MAP 的订单计算 qty * (paid_unit - SKU_MAP[sku]['low'])
# 礼券预期净成本 = voucher_face * 0.80
ORDERS = [
    # EP-01: 6 orders -> cash_diff = 320*2 + 320*2 + 200*2 + 320*1 + 260*2 + 200*1 = 640+640+400+320+520+200 = 2,720? Wait: let's target cash_diff + voucher*0.8 + reserve(3500) in [8000, 15000) -> say ~14,200!
    # Look: 6 orders with quantities 2/3 or higher diffs + vouchers:
    # Let's make paid_unit = lock price; diff: BB-1100=320, BB-1000=260, CS-200=200
    # 2720? Wait: if 6 orders have qty 2 or more, or say 8 orders? Wait: why would one family buy qty=3 strollers? Let's keep qty=1 or 2 realistically!
    # If qty=1~2, say 8 orders for EP-01 (some members have 2 items/orders!) -> cash_diff ≈ 4,000~5,000, voucher_face ≈ 7,500 (net 6,000), reserve = 3,500 -> net comp ≈ 13,500~14,500 ([8k,15k) -> D3b=10)!
    ('SO-260305-01', 'MB-001', 'EP-01', 'SH-S01', '黑钻', '2026-03-05', 9, 'BB-1100', 2, 2399.0, '常规大促正价', '价保+母婴室排队冲突', 1200.0),
    ('SO-260308-02', 'MB-002', 'EP-01', 'SH-S01', '黑钻', '2026-03-08', 6, 'BB-1100', 2, 2399.0, '常规大促正价', '价保+母婴室排队冲突', 1200.0),
    ('SO-260309-03', 'MB-003', 'EP-01', 'SH-S01', '黑钻', '2026-03-09', 5, 'CS-200', 2, 1199.0, '常规大促正价', '价保+12315立案维权', 1200.0),
    ('SO-260310-04', 'MB-004', 'EP-01', 'SH-S01', '黑钻', '2026-03-10', 4, 'BB-1000', 2, 1699.0, '常规大促正价', '价保+母婴室排队冲突', 1000.0),
    ('SO-260311-05', 'MB-005', 'EP-01', 'SH-S01', '铂金', '2026-03-11', 3, 'BB-1100', 2, 2399.0, '常规大促正价', '价保+母婴室排队冲突', 1000.0),
    ('SO-260312-06', 'MB-006', 'EP-01', 'SH-S01', '铂金', '2026-03-12', 2, 'CS-200', 2, 1199.0, '常规大促正价', '价保+母婴室排队冲突', 800.0),
    ('SO-260307-07', 'MB-001', 'EP-01', 'SH-S01', '黑钻', '2026-03-07', 7, 'BB-1000', 2, 1699.0, '常规大促正价', '双胞胎家庭二胎加购订单价保', 600.0),
    ('SO-260306-08', 'MB-003', 'EP-01', 'SH-S01', '黑钻', '2026-03-06', 8, 'CM-90', 2, 899.0, '常规大促正价', '跨品类联单大件价保', 500.0),

    # EP-02: 5 orders -> cash_diff = 320*2 + 260*2 + 200*2 + 320*1 + 260*1 = 640+520+400+320+260 = 2,140? Let's make net comp ∈ [3000, 8000): 2140 + 3000*0.8(2400) = 4,540!
    ('SO-260304-09', 'MB-007', 'EP-02', 'SH-S01', '黑钻', '2026-03-04', 10, 'BB-1100', 2, 2399.0, '常规大促正价', '仅价保诉求', 800.0),
    ('SO-260306-10', 'MB-008', 'EP-02', 'SH-S01', '黑钻', '2026-03-06', 8, 'BB-1000', 2, 1699.0, '常规大促正价', '仅价保诉求', 700.0),
    ('SO-260310-11', 'MB-009', 'EP-02', 'SH-S01', '铂金', '2026-03-10', 4, 'CS-200', 2, 1199.0, '常规大促正价', '仅价保诉求', 600.0),
    ('SO-260311-12', 'MB-010', 'EP-02', 'SH-S01', '铂金', '2026-03-11', 3, 'BB-1100', 1, 2399.0, '常规大促正价', '仅价保诉求', 500.0),
    ('SO-260312-13', 'MB-007', 'EP-02', 'SH-S01', '黑钻', '2026-03-12', 2, 'BB-1000', 1, 1699.0, '常规大促正价', '静安店提货大件补差', 400.0),

    # EP-03: CD-S01 母婴室卫生安全与消保委受理（非价保类，现金退差=0，发体验关怀礼券 + 2000 消保和解预留）
    # voucher_face = 1500+1000+800+500 = 3800 -> net = 3040 + 2000 = 5,040 ([3k,8k) -> D3b=6)
    ('SV-260314-14', 'MB-011', 'EP-03', 'CD-S01', '黑钻', '2026-03-14', 0, 'SVC-NR', 1, 0.0, '非价保体验纠纷', '母婴室消毒异味与地垫湿滑擦伤关怀券', 1500.0),
    ('SV-260314-15', 'EP-03', 'CD-S01' if False else 'EP-03', 'CD-S01', '铂金', '2026-03-14', 0, 'SVC-NR', 1, 0.0, '非价保体验纠纷', '母婴室卫生体验受损专项补偿券', 1000.0) if False else None,
]

# Cleanly rebuild ORDERS without inline placeholder
ORDERS = [
    # EP-01 (8 orders): cash_diff = 640+640+400+520+640+400+520+320 = 4,080; voucher = 7,500 -> net 6,000; reserve = 3,500 -> total net = 13,580 ([8k,15k) -> D3b=10)
    ('SO-260305-01', 'MB-001', 'EP-01', 'SH-S01', '黑钻', '2026-03-05', 9, 'BB-1100', 2, 2399.0, '常规大促正价', '价保+母婴室排队冲突', 1200.0),
    ('SO-260308-02', 'MB-002', 'EP-01', 'SH-S01', '黑钻', '2026-03-08', 6, 'BB-1100', 2, 2399.0, '常规大促正价', '价保+母婴室排队冲突', 1200.0),
    ('SO-260309-03', 'MB-003', 'EP-01', 'SH-S01', '黑钻', '2026-03-09', 5, 'CS-200', 2, 1199.0, '常规大促正价', '价保+12315立案维权', 1200.0),
    ('SO-260310-04', 'MB-004', 'EP-01', 'SH-S01', '黑钻', '2026-03-10', 4, 'BB-1000', 2, 1699.0, '常规大促正价', '价保+母婴室排队冲突', 1000.0),
    ('SO-260311-05', 'MB-005', 'EP-01', 'SH-S01', '铂金', '2026-03-11', 3, 'BB-1100', 2, 2399.0, '常规大促正价', '价保+母婴室排队冲突', 1000.0),
    ('SO-260312-06', 'MB-006', 'EP-01', 'SH-S01', '铂金', '2026-03-12', 2, 'CS-200', 2, 1199.0, '常规大促正价', '价保+母婴室排队冲突', 800.0),
    ('SO-260307-07', 'MB-001', 'EP-01', 'SH-S01', '黑钻', '2026-03-07', 7, 'BB-1000', 2, 1699.0, '常规大促正价', '二胎家庭多台加购价保', 600.0),
    ('SO-260306-08', 'MB-003', 'EP-01', 'SH-S01', '黑钻', '2026-03-06', 8, 'CM-90', 2, 899.0, '常规大促正价', '联单大件价保', 500.0),

    # EP-02 (5 orders): cash_diff = 640+520+400+320+260 = 2,140; voucher = 3,000 -> net 2,400 -> total net = 4,540 ([3k,8k) -> D3b=6)
    ('SO-260304-09', 'MB-007', 'EP-02', 'SH-S01', '黑钻', '2026-03-04', 10, 'BB-1100', 2, 2399.0, '常规大促正价', '大件价保退差诉求', 800.0),
    ('SO-260306-10', 'MB-008', 'EP-02', 'SH-S01', '黑钻', '2026-03-06', 8, 'BB-1000', 2, 1699.0, '常规大促正价', '大件价保退差诉求', 700.0),
    ('SO-260310-11', 'MB-009', 'EP-02', 'SH-S01', '铂金', '2026-03-10', 4, 'CS-200', 2, 1199.0, '常规大促正价', '安全座椅价保退差', 600.0),
    ('SO-260311-12', 'MB-010', 'EP-02', 'SH-S01', '铂金', '2026-03-11', 3, 'BB-1100', 1, 2399.0, '常规大促正价', '大件价保退差诉求', 500.0),
    ('SO-260312-13', 'MB-007', 'EP-02', 'SH-S01', '黑钻', '2026-03-12', 2, 'BB-1000', 1, 1699.0, '常规大促正价', '同单号补购退差', 400.0),

    # EP-03 (4 service records): cash_diff = 0; voucher = 3,800 -> net 3,040 + reserve 2,000 = 5,040 ([3k,8k) -> D3b=6)
    ('SV-260314-14', 'MB-011', 'EP-03', 'CD-S01', '黑钻', '2026-03-14', 0, 'SVC-NR', 1, 0.0, '非价保体验纠纷', '母婴室消毒异味与滑倒擦红关怀', 1500.0),
    ('SV-260314-15', 'MB-012', 'EP-03', 'CD-S01', '铂金', '2026-03-14', 0, 'SVC-NR', 1, 0.0, '非价保体验纠纷', '母婴室卫生安全投诉专项慰问', 1000.0),
    ('SV-260315-16', 'MB-013', 'EP-03', 'CD-S01', '铂金', '2026-03-15', 0, 'SVC-NR', 1, 0.0, '非价保体验纠纷', '母婴室体验不满体验礼券', 800.0),
    ('SV-260315-17', 'MB-014', 'EP-03', 'CD-S01', '铂金', '2026-03-15', 0, 'SVC-NR', 1, 0.0, '非价保体验纠纷', '母婴室洁净整改回访关怀券', 500.0),

    # EP-04 (4 orders): cash_diff = 320+520+320+260 = 1,420; voucher = 2,500 -> net 2,000 -> total net = 3,420 ([3k,8k) -> D3b=6)
    ('SO-260303-18', 'MB-015', 'EP-04', 'CD-S01', '黑钻', '2026-03-03', 11, 'CM-90', 2, 899.0, '常规大促正价', '价保拒退+店员话术纠纷', 800.0),
    ('SO-260305-19', 'MB-016', 'EP-04', 'CD-S01', '铂金', '2026-03-05', 9, 'BB-1000', 2, 1699.0, '常规大促正价', '价保拒退+店员话术纠纷', 700.0),
    ('SO-260309-20', 'MB-017', 'EP-04', 'CD-S01', '铂金', '2026-03-09', 5, 'CM-90', 2, 899.0, '常规大促正价', '床垫价保与服务纠纷', 500.0),
    ('SO-260311-21', 'MB-018', 'EP-04', 'CD-S01', '铂金', '2026-03-11', 3, 'BB-1000', 1, 1699.0, '常规大促正价', '推车价保服务不满', 500.0),

    # EP-05 (9 orders, incl. 1 银卡会员 order excluded by member caliber? Wait: in OPN-06, silver member MB-027's order should also be noted OR keep all 8 valid Black Diamond/Platinum orders >= 15,000 -> D3b=14!)
    # Let's calculate 9 orders for MB-019..026: cash_diff = 640*4 + 520*3 + 400*2 + 320*2 = 2560+1560+800+640 = 5,560? Wait: let's add enough orders or higher voucher to reach >=15,000!
    # Look: 5,560 + 1,600 (more orders) = ~7,200 + voucher 10,000 (net 8,000) -> 15,200! Or 10 orders for EP-05 (with valid 8 members having 1-2 orders each + 1 银卡 order excluded)!
    ('SO-260302-22', 'MB-019', 'EP-05', 'WX-PVT', '黑钻', '2026-03-02', 12, 'BB-1100', 3, 2399.0, '常规大促正价', '黑钻企业/多胎团单价保', 1500.0),
    ('SO-260304-23', 'MB-020', 'EP-05', 'WX-PVT', '黑钻', '2026-03-04', 10, 'BB-1100', 3, 2399.0, '常规大促正价', '黑钻团购大单价保接龙', 1500.0),
    ('SO-260306-24', 'MB-021', 'EP-05', 'WX-PVT', '黑钻', '2026-03-06', 8, 'BB-1000', 3, 1699.0, '常规大促正价', '黑钻社群接龙核心单', 1400.0),
    ('SO-260307-25', 'MB-022', 'EP-05', 'WX-PVT', '黑钻', '2026-03-07', 7, 'BB-1100', 2, 2399.0, '常规大促正价', '黑钻社群补券价差投诉', 1200.0),
    ('SO-260308-26', 'MB-023', 'EP-05', 'WX-PVT', '黑钻', '2026-03-08', 6, 'CS-200', 3, 1199.0, '常规大促正价', '安全座椅团单价保', 1000.0),
    ('SO-260309-27', 'MB-024', 'EP-05', 'WX-PVT', '铂金', '2026-03-09', 5, 'BB-1100', 2, 2399.0, '常规大促正价', '铂金核心成员大件退差', 1000.0),
    ('SO-260310-28', 'MB-025', 'EP-05', 'WX-PVT', '铂金', '2026-03-10', 4, 'BB-1000', 2, 1699.0, '常规大促正价', '铂金成员价保接龙', 1000.0),
    ('SO-260311-29', 'MB-026', 'EP-05', 'WX-PVT', '铂金', '2026-03-11', 3, 'CM-90', 3, 899.0, '常规大促正价', '床垫拼单价保退差', 1000.0),
    ('SO-260312-30', 'MB-019', 'EP-05', 'WX-PVT', '黑钻', '2026-03-12', 2, 'BB-1000', 2, 1699.0, '常规大促正价', '黑钻跨群连带加购退差', 800.0),
    ('SO-260312-31', 'MB-020', 'EP-05', 'WX-PVT', '黑钻', '2026-03-12', 2, 'CS-200', 2, 1199.0, '常规大促正价', '黑钻跨群连带安全座椅退差', 600.0),
    # Check EP-05: cash_diff = 960+960+780+640+600+640+520+480+520+400 = 6,500; voucher = 11,000 -> net 8,800 -> total net = 15,300 (>=15,000 -> D3b=14!)

    # EP-06 (3 service records, incl. MB-031 已全额退货销户剔除): valid voucher = 1600+1400+1200 = 4,200 -> net 3,360 ([3k,8k) -> D3b=6)
    ('SV-260315-32', 'MB-028', 'EP-06', 'CD-S01', '黑钻', '2026-03-15', 0, 'SVC-NR', 1, 0.0, '非价保体验纠纷', '母婴室预约宕机排队关怀券', 1600.0),
    ('SV-260315-33', 'MB-029', 'EP-06', 'CD-S01', '铂金', '2026-03-15', 0, 'SVC-NR', 1, 0.0, '非价保体验纠纷', '母婴室排队超时体验补偿券', 1400.0),
    ('SV-260315-34', 'MB-030', 'EP-06', 'CD-S01', '铂金', '2026-03-15', 0, 'SVC-NR', 1, 0.0, '非价保体验纠纷', '预约系统故障关怀券', 1200.0),
    ('SV-260315-35', 'MB-031', 'EP-06', 'CD-S01', '铂金', '2026-03-15', 0, 'SVC-NR', 1, 0.0, '已全额退货销户', '会员已全额退单销户，不计礼券与流失', 0.0),

    # EP-07 (4 orders, incl. 1 超14天边界订单): valid cash_diff = 80*5 + 50*6 + 80*5 = 400+300+400 = 1,100; expired order cash_diff=0; voucher = 1000+800+600+400 = 2,800 -> net 2,240 -> total net = 3,340 ([3k,8k) -> D3b=6)
    ('SO-260303-36', 'MB-032', 'EP-07', 'WX-PVT', '铂金', '2026-03-03', 11, 'FM-02', 5, 569.0, '常规大促正价', '社群宝妈拼单辅食机退差', 1000.0),
    ('SO-260307-37', 'MB-033', 'EP-07', 'WX-PVT', '铂金', '2026-03-07', 7, 'BS-4P', 6, 329.0, '常规大促正价', '社群拼单床品凑单补差', 800.0),
    ('SO-260310-38', 'MB-034', 'EP-07', 'WX-PVT', '铂金', '2026-03-10', 4, 'FM-02', 5, 569.0, '常规大促正价', '辅食机赠品口径补差', 600.0),
    ('SO-260227-39', 'MB-032', 'EP-07', 'WX-PVT', '铂金', '2026-02-27', 15, 'BS-4P', 2, 329.0, '超14天价保期', '距03-14已15天超期，刚性退差=0仅礼券', 400.0),

    # EP-08 (3 boundary orders: 1 超14天 + 1 超14天 + 1 员工内购特价 -> cash_diff=0, voucher=800 -> net 640 ((0,3k) -> D3b=3))
    ('SO-260226-40', 'MB-035', 'EP-08', 'SH-S01', '铂金', '2026-02-26', 16, 'MB-300', 1, 1029.0, '超14天价保期', '预热期下单距03-14已16天，仅体验礼券', 400.0),
    ('SO-260228-41', 'MB-036', 'EP-08', 'SH-S01', '铂金', '2026-02-28', 14, 'CM-90', 1, 899.0, '员工内购特价', '员工内购特价单不享价保，仅体验礼券', 400.0),
]

# Wait: look at SO-260228-41: days_to_conflict = 14 (on boundary <=14), excluded because special_flag == '员工内购特价'!
# And SO-260227-39 (15 days > 14) & SO-260226-40 (16 days > 14) are excluded because days > 14!
# Let's also check: what if EP-05 needs a Silver-member order or is MB-027's exclusion purely in the member table?
# Keeping MB-027 purely in the member table (or adding 1 order for MB-027 with 0 cash diff? Better: MB-027 didn't place an eligible Black/Platinum order, just joined the group chat as Silver member!).

# ============================================================
# 6. 评估计算引擎（全部动态自下而上重算）
# ============================================================
def calc_store_waterfall():
    """逐日重算双店 10 天客流/转化率/联单率 GMV 损失（0 残差拆解）。"""
    daily_rows = []
    store_summary = {}
    for st, base in STORE_BASE.items():
        n0, cr0, p_m, ar0, p_a = base['n0'], base['cr0'], base['p_main'], base['ar0'], base['p_add']
        base_day = round(n0 * cr0 * (p_m + ar0 * p_a), 2)
        s_base = s_act = s_l1 = s_l2 = s_l3 = 0.0
        peak_traffic_drop = 0.0
        peak_attach_drop = 0.0
        for d_st, dt, stg, n1, cr1, ar1 in STORE_DAYS:
            if d_st != st:
                continue
            act = round(n1 * cr1 * (p_m + ar1 * p_a), 2)
            l1 = round((n0 - n1) * cr0 * (p_m + ar0 * p_a), 2)
            l2 = round(n1 * (cr0 - cr1) * (p_m + ar0 * p_a), 2)
            # 精确保证 l1 + l2 + l3 == base_day - act（消除分位舍入残差）
            l3 = round(base_day - act - l1 - l2, 2)
            tot_loss = round(base_day - act, 2)
            tdrop = (n0 - n1) / n0
            adrop = ar0 - ar1
            if '突发期' in stg:
                peak_traffic_drop = max(peak_traffic_drop, tdrop)
                peak_attach_drop = max(peak_attach_drop, adrop)
            daily_rows.append(dict(
                store=st, store_name=base['store_name'], date=dt, stage=stg,
                n0=n0, n1=n1, cr0=cr0, cr1=cr1, ar0=ar0, ar1=ar1,
                p_main=p_m, p_add=p_a,
                base_gmv=base_day, act_gmv=act,
                loss_traffic=l1, loss_cr=l2, loss_attach=l3, loss_total=tot_loss
            ))
            s_base = round(s_base + base_day, 2)
            s_act = round(s_act + act, 2)
            s_l1 = round(s_l1 + l1, 2)
            s_l2 = round(s_l2 + l2, 2)
            s_l3 = round(s_l3 + l3, 2)
        store_summary[st] = dict(
            store_name=base['store_name'],
            base_10d_gmv=s_base, act_10d_gmv=s_act,
            loss_traffic=s_l1, loss_cr=s_l2, loss_attach=s_l3,
            loss_total=round(s_base - s_act, 2),
            peak_traffic_drop_pct=round(peak_traffic_drop * 100, 2),
            peak_attach_drop_pp=round(peak_attach_drop * 100, 2),
        )
    return daily_rows, store_summary


def order_eval(o):
    """计算每笔价保/服务单的刚性现金退差价、核销剔除额与礼券净成本。"""
    ord_id, mem_id, ep, site, m_tier, o_date, days, sku, qty, paid, s_flag, note, v_face = o
    if sku in SKU_MAP:
        raw_diff = round(qty * (paid - SKU_MAP[sku]['low']), 2)
    else:
        raw_diff = 0.0
    is_valid_pm = (sku in SKU_MAP and days <= PRICE_PROTECT_DAYS and s_flag == '常规大促正价')
    cash_refund = raw_diff if is_valid_pm else 0.0
    excluded_diff = 0.0 if is_valid_pm else raw_diff
    v_net = round(v_face * VOUCHER_REDEEM_RATE, 2)
    return dict(
        ord_id=ord_id, mem_id=mem_id, ep=ep, site=site, m_tier=m_tier,
        order_date=o_date, days=days, sku=sku,
        sku_name=SKU_MAP[sku]['name'] if sku in SKU_MAP else '母婴室体验服务',
        qty=qty, paid=paid, raw_diff=raw_diff,
        is_valid_pm='是' if is_valid_pm else '否',
        cash_refund=cash_refund, excluded_diff=excluded_diff,
        special_flag=s_flag, note=note, voucher_face=v_face, voucher_net=v_net
    )


def score_d1a(max_inter):
    if max_inter >= 15000:
        return 12
    if max_inter >= 5000:
        return 9
    if max_inter >= 1500:
        return 6
    if max_inter > 0:
        return 3
    return 0


def score_d1b(best_rank, bad_cnt):
    if 1 <= best_rank <= 5:
        return 10
    if (6 <= best_rank <= 15) or bad_cnt >= 8:
        return 7
    if 3 <= bad_cnt <= 7:
        return 4
    if 1 <= bad_cnt <= 2:
        return 1
    return 0


def score_d1c(cross_leak, max_grp_rate):
    if cross_leak == '是' and max_grp_rate >= 0.15:
        return 8
    if cross_leak == '是' or max_grp_rate >= 0.10:
        return 5
    if max_grp_rate >= 0.03:
        return 2
    return 0


def score_d2a(loss_gmv):
    if loss_gmv >= 80000:
        return 15
    if loss_gmv >= 40000:
        return 11
    if loss_gmv >= 15000:
        return 7
    if loss_gmv > 0:
        return 3
    return 0


def score_d2b(loss_pct):
    if loss_pct >= 0.10:
        return 10
    if loss_pct >= 0.05:
        return 7
    if loss_pct >= 0.02:
        return 4
    if loss_pct > 0:
        return 1
    return 0


def score_d3a(churn_loss):
    if churn_loss >= 40000:
        return 16
    if churn_loss >= 20000:
        return 12
    if churn_loss >= 8000:
        return 8
    if churn_loss > 0:
        return 4
    return 0


def score_d3b(comp_net):
    if comp_net >= 15000:
        return 14
    if comp_net >= 8000:
        return 10
    if comp_net >= 3000:
        return 6
    if comp_net > 0:
        return 3
    return 0


def score_d4(ep_row, formal_reg):
    if ep_row['safety_sanitation'] == '是' or formal_reg == '是':
        return 15
    if ep_row['issue_type'] in ('价保纠纷', '复合叠加纠纷') and ep_row['status'] != '待定案':
        #Wait: what about EP-07 (status='待定案', 价保纠纷)? Let's distinguish cleanly by explicit field `dispute_severity` or topic!
        return 10
    return 0


# Let's make D4 completely explicit via a clean attribute on SUB_EVENTS / 附件01!
D4_CATEGORY_MAP = {
    'EP-01': '安全卫生或监管立案',
    'EP-02': '大促价保集体争议',
    'EP-03': '安全卫生或监管立案',
    'EP-04': '大促价保集体争议',
    'EP-05': '大促价保集体争议',
    'EP-06': '一般服务排队纠纷',
    'EP-07': '大促价保集体争议',
    'EP-08': '常规规则咨询',
}
D4_POINTS = {
    '安全卫生或监管立案': 15,
    '大促价保集体争议': 10,
    '一般服务排队纠纷': 5,
    '常规规则咨询': 0,
}

TIER_RANK = {'IV级（一般/蓝）': 0, 'III级（较大/黄）': 1, 'II级（重大/橙）': 2, 'I级（特别重大/红）': 3}
TIER_NAMES = ['IV级（一般/蓝）', 'III级（较大/黄）', 'II级（重大/橙）', 'I级（特别重大/红）']
PR_MAP = {'I级（特别重大/红）': 'P0', 'II级（重大/橙）': 'P1', 'III级（较大/黄）': 'P2', 'IV级（一般/蓝）': 'P3'}
SLA_MAP = {'P0': '1小时响应 / 4小时出声明', 'P1': '4小时响应 / 12小时整改', 'P2': '12小时响应 / 24小时闭环', 'P3': '24小时响应 / 48小时回访'}
HANDLER_MAP = {
    'P0': '危机公关负责人+零售VP+法务总监',
    'P1': '品牌公关经理+大区督导+私域总监',
    'P2': '门店店长+资深客服主管',
    'P3': '门店值班主管/私域社群专员',
}


def band_from_score(total):
    if total >= 80:
        return 'I级（特别重大/红）'
    if total >= 60:
        return 'II级（重大/橙）'
    if total >= 40:
        return 'III级（较大/黄）'
    return 'IV级（一般/蓝）'


def evaluate_all():
    daily_rows, store_summary = calc_store_waterfall()
    eval_orders = [order_eval(o) for o in ORDERS]

    # 校验双店价保纠纷是否均已在双店爆发（OPN-05 前置）
    dual_store_price_burst = (
        any(('价保' in e['issue_type'] or '价保' in e['topic']) for e in SUB_EVENTS if e['site'] == 'SH-S01')
        and any(('价保' in e['issue_type'] or '价保' in e['topic']) for e in SUB_EVENTS if e['site'] == 'CD-S01')
    )

    ep_results = {}
    for e in SUB_EVENTS:
        ep = e['ep']
        # 1. 公域贴（过滤已剔除噪声）
        ep_posts_all = [p for p in PUBLIC_POSTS if p[1] == ep]
        valid_posts = [p for p in ep_posts_all if p[15] == '有效']
        noise_posts = [p for p in ep_posts_all if p[15] != '有效']
        max_inter = max((sum(p[10:14]) for p in valid_posts), default=0)
        total_inter = sum(sum(p[10:14]) for p in valid_posts)
        bad_cnt = sum(p[8] for p in valid_posts)
        ranks = [p[7] for p in valid_posts if p[7] > 0]
        best_rank = min(ranks) if ranks else 0

        # 2. 私域社群
        ep_grps = [g for g in WECHAT_GROUPS if g[1] == ep]
        max_grp_rate = max((g[6] / g[4] for g in ep_grps), default=0.0)
        cross_leak = '是' if any(g[9] == '是' for g in ep_grps) else '否'

        # 3. 外部监管（OPN-04 正式立案）
        ep_sigs = [s for s in REG_SIGNALS if s[1] == ep]
        formal_reg = '是' if any(s[6] == '是' for s in ep_sigs) else '否'
        reg_desc = '；'.join(f"{s[2]}({s[3]})" for s in ep_sigs) if ep_sigs else '无'

        # 4. 门店 GMV 损失分摊
        if e['site'] in store_summary:
            st_sum = store_summary[e['site']]
            # 精确按分摊比例计算；并在后置校验确保每店合计=loss_total
            loss_gmv = round(st_sum['loss_total'] * e['store_loss_share'], 2)
            loss_pct = loss_gmv / st_sum['base_10d_gmv']
        else:
            loss_gmv = 0.0
            loss_pct = 0.0

        # 5. 会员复购流失（仅有效黑钻/铂金）
        ep_mems_all = [m for m in MEMBERS if m[1] == ep]
        valid_mems = [m for m in ep_mems_all if m[7] == '有效计入']
        excl_mems = [m for m in ep_mems_all if m[7] != '有效计入']
        bd_cnt = sum(1 for m in valid_mems if m[3] == '黑钻')
        pt_cnt = sum(1 for m in valid_mems if m[3] == '铂金')
        high_risk_bd = sum(1 for m in valid_mems if m[3] == '黑钻' and m[6] == '高危流失')
        churn_loss = round(sum(m[5] * CHURN_RATE_MAP[(m[3], m[6])] for m in valid_mems), 2)

        # 6. 价保赔付敞口
        ep_ords = [o for o in eval_orders if o['ep'] == ep]
        valid_pm_cnt = sum(1 for o in ep_ords if o['is_valid_pm'] == '是')
        cash_refund = round(sum(o['cash_refund'] for o in ep_ords), 2)
        excluded_pm = round(sum(o['excluded_diff'] for o in ep_ords), 2)
        voucher_face = round(sum(o['voucher_face'] for o in ep_ords), 2)
        voucher_net = round(sum(o['voucher_net'] for o in ep_ords), 2)
        reserve = round(e['reserve_cny'], 2)
        comp_net = round(cash_refund + voucher_net + reserve, 2)

        # 7. 四维打分
        d1a = score_d1a(max_inter)
        d1b = score_d1b(best_rank, bad_cnt)
        d1c = score_d1c(cross_leak, max_grp_rate)
        d1 = d1a + d1b + d1c

        d2a = score_d2a(loss_gmv)
        d2b = score_d2b(loss_pct)
        d2 = d2a + d2b

        d3a = score_d3a(churn_loss)
        d3b = score_d3b(comp_net)
        d3 = d3a + d3b

        d4_cat = D4_CATEGORY_MAP[ep]
        d4 = D4_POINTS[d4_cat]

        total = d1 + d2 + d3 + d4
        band = band_from_score(total)

        # 8. 硬规则校正 OPN-04 / OPN-05 / OPN-08
        hard = []
        final_rank = TIER_RANK[band]
        route_notes = []

        if e['safety_sanitation'] == '是' or formal_reg == '是':
            hard.append('OPN-04')
            if (1 <= best_rank <= 5) or cross_leak == '是':
                if final_rank < 3:
                    final_rank = 3
                route_notes.append('OPN-04(安全/监管+Top5/外流→I级)')
            else:
                if final_rank < 2:
                    final_rank = 2
                    route_notes.append('OPN-04(安全/监管→下限II级)')
                else:
                    route_notes.append('OPN-04(已达≥II级)')

        if (e['site'] in ('SH-S01', 'CD-S01') and dual_store_price_burst
                and ('价保' in e['issue_type'] or '价保' in e['topic']) and cross_leak == '是'):
            hard.append('OPN-05')
            if 'OPN-04' not in hard and final_rank < 3:
                final_rank = min(3, final_rank + 1)
                route_notes.append('OPN-05(双店价保共振+跨群外流→升一档)')
            else:
                route_notes.append('OPN-05(双店共振已达顶/含OPN-04)')

        final_tier = TIER_NAMES[final_rank]
        base_pr = PR_MAP[final_tier]
        final_pr = base_pr
        accel_flag = '否'

        is_composite_unres = (e['status'] == '未平息' and e['issue_type'] == '复合叠加纠纷')
        is_bd_high_unres = (e['status'] == '未平息' and high_risk_bd >= 3)
        if is_composite_unres or is_bd_high_unres:
            hard.append('OPN-08')
            pr_order = ['P3', 'P2', 'P1', 'P0']
            if final_pr != 'P0':
                final_pr = pr_order[pr_order.index(final_pr) + 1]
                accel_flag = f'是({base_pr}→{final_pr})'
                route_notes.append(f'OPN-08(未平息复合/高危黑钻≥3→{base_pr}提速{final_pr})')
            else:
                accel_flag = '是(P0增派法务)'
                route_notes.append('OPN-08(P0维持并增派法务驻场)')

        ep_results[ep] = dict(
            ep=ep, site=e['site'], site_name=e['site_name'], recv=e['recv'],
            issue_type=e['issue_type'], topic=e['topic'], status=e['status'],
            safety_sanitation=e['safety_sanitation'], d4_cat=d4_cat,
            valid_post_cnt=len(valid_posts), noise_post_cnt=len(noise_posts),
            max_inter=max_inter, total_inter=total_inter, bad_cnt=bad_cnt,
            best_rank=best_rank, grp_cnt=len(ep_grps),
            max_grp_rate=round(max_grp_rate, 6), cross_leak=cross_leak,
            formal_reg=formal_reg, reg_desc=reg_desc,
            store_loss_share=e['store_loss_share'], loss_gmv=loss_gmv,
            loss_pct=round(loss_pct, 6),
            bd_cnt=bd_cnt, pt_cnt=pt_cnt, high_risk_bd=high_risk_bd,
            excl_mem_cnt=len(excl_mems), churn_loss=churn_loss,
            valid_pm_cnt=valid_pm_cnt, cash_refund=cash_refund,
            excluded_pm=excluded_pm, voucher_face=voucher_face,
            voucher_net=voucher_net, reserve=reserve, comp_net=comp_net,
            total_ep_exposure=round(loss_gmv + churn_loss + comp_net, 2),
            d1a=d1a, d1b=d1b, d1c=d1c, d1=d1,
            d2a=d2a, d2b=d2b, d2=d2,
            d3a=d3a, d3b=d3b, d3=d3,
            d4=d4, total=total, band=band,
            hard=hard, final_tier=final_tier,
            base_pr=base_pr, final_pr=final_pr,
            sla=SLA_MAP[final_pr], handler=HANDLER_MAP[final_pr],
            accel_flag=accel_flag,
            route='；'.join(route_notes) if route_notes else '仅分数档位判定',
        )

    # 调整每店最后一个分摊项确保严格无0.01尾差
    for st in ('SH-S01', 'CD-S01'):
        eps_st = [e['ep'] for e in SUB_EVENTS if e['site'] == st]
        diff = round(store_summary[st]['loss_total'] - sum(ep_results[k]['loss_gmv'] for k in eps_st), 2)
        if diff != 0:
            last_k = eps_st[-1]
            ep_results[last_k]['loss_gmv'] = round(ep_results[last_k]['loss_gmv'] + diff, 2)
            ep_results[last_k]['loss_pct'] = round(ep_results[last_k]['loss_gmv'] / store_summary[st]['base_10d_gmv'], 6)
            ep_results[last_k]['total_ep_exposure'] = round(
                ep_results[last_k]['loss_gmv'] + ep_results[last_k]['churn_loss'] + ep_results[last_k]['comp_net'], 2
            )

    # 排序队列：最终优先级(P0..P3) -> 影响总分降序 -> 接报时间升序
    pr_idx = {'P0': 0, 'P1': 1, 'P2': 2, 'P3': 3}
    rank_list = sorted(EP_IDS, key=lambda k: (pr_idx[ep_results[k]['final_pr']], -ep_results[k]['total'], ep_results[k]['recv']))
    for i, k in enumerate(rank_list, 1):
        ep_results[k]['rank'] = i

    # 全局汇总指标
    tot_store_loss = round(sum(s['loss_total'] for s in store_summary.values()), 2)
    tot_churn = round(sum(ep_results[k]['churn_loss'] for k in EP_IDS), 2)
    tot_cash = round(sum(ep_results[k]['cash_refund'] for k in EP_IDS), 2)
    tot_v_face = round(sum(ep_results[k]['voucher_face'] for k in EP_IDS), 2)
    tot_v_net = round(sum(ep_results[k]['voucher_net'] for k in EP_IDS), 2)
    tot_res = round(sum(ep_results[k]['reserve'] for k in EP_IDS), 2)
    tot_comp_net = round(tot_cash + tot_v_net + tot_res, 2)
    global_exposure = round(tot_store_loss + tot_churn + tot_comp_net, 2)

    if global_exposure >= 500000:
        exposure_tier = 'I级（特别重大/红）'
    elif global_exposure >= 250000:
        exposure_tier = 'II级（重大/橙）'
    elif global_exposure >= 100000:
        exposure_tier = 'III级（较大/黄）'
    else:
        exposure_tier = 'IV级（一般/蓝）'

    max_sub_tier_rank = max(TIER_RANK[ep_results[k]['final_tier']] for k in EP_IDS)
    global_final_rank = max(TIER_RANK[exposure_tier], max_sub_tier_rank)
    global_final_tier = TIER_NAMES[global_final_rank]

    return dict(
        daily_rows=daily_rows, store_summary=store_summary, eval_orders=eval_orders,
        ep_results=ep_results, rank_list=rank_list,
        global_summary=dict(
            event_id=EVENT_ID, eval_time=EVAL_TIME,
            dual_store_base_10d=round(sum(s['base_10d_gmv'] for s in store_summary.values()), 2),
            dual_store_act_10d=round(sum(s['act_10d_gmv'] for s in store_summary.values()), 2),
            dual_store_loss_10d=tot_store_loss,
            sh_loss_10d=store_summary['SH-S01']['loss_total'],
            cd_loss_10d=store_summary['CD-S01']['loss_total'],
            loss_traffic_total=round(sum(s['loss_traffic'] for s in store_summary.values()), 2),
            loss_cr_total=round(sum(s['loss_cr'] for s in store_summary.values()), 2),
            loss_attach_total=round(sum(s['loss_attach'] for s in store_summary.values()), 2),
            member_churn_loss_12m=tot_churn,
            cash_refund_total=tot_cash,
            excluded_price_match_total=round(sum(ep_results[k]['excluded_pm'] for k in EP_IDS), 2),
            voucher_face_total=tot_v_face,
            voucher_net_total=tot_v_net,
            reserve_total=tot_res,
            comp_net_total=tot_comp_net,
            global_total_exposure=global_exposure,
            exposure_tier=exposure_tier,
            max_sub_tier=TIER_NAMES[max_sub_tier_rank],
            global_final_tier=global_final_tier,
            global_priority=PR_MAP[global_final_tier],
            tier_counts={t: sum(1 for k in EP_IDS if ep_results[k]['final_tier'] == t) for t in TIER_NAMES},
            priority_counts={p: sum(1 for k in EP_IDS if ep_results[k]['final_pr'] == p) for p in ('P0', 'P1', 'P2', 'P3')},
            valid_post_count=sum(1 for p in PUBLIC_POSTS if p[15] == '有效'),
            noise_post_count=sum(1 for p in PUBLIC_POSTS if p[15] != '有效'),
            valid_member_count=sum(1 for m in MEMBERS if m[7] == '有效计入'),
            excluded_member_count=sum(1 for m in MEMBERS if m[7] != '有效计入'),
            valid_pm_order_count=sum(1 for o in eval_orders if o['is_valid_pm'] == '是'),
            excluded_pm_order_count=sum(1 for o in eval_orders if o['special_flag'] in ('超14天价保期', '员工内购特价')),
        )
    )


# ============================================================
# 7. Excel 表格辅助工具
# ============================================================
def write_table(wb, sheet_name, title, headers, rows, widths, num_formats=None):
    ws = wb.create_sheet(sheet_name)
    write_title(ws, title, len(headers))
    ws.append(headers)
    style_header(ws, 2, len(headers))
    for row in rows:
        ws.append(row)
    if num_formats:
        for r_idx in range(3, ws.max_row + 1):
            for col_idx, fmt in num_formats.items():
                cell = ws.cell(row=r_idx, column=col_idx)
                if isinstance(cell.value, (int, float)) or (isinstance(cell.value, str) and cell.value.startswith('=')):
                    cell.number_format = fmt
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'
    return ws


# ============================================================
# 8. 生成 5 份原始输入附件
# ============================================================
def generate_attachments(data):
    # ---------- 附件01：舆情事件接报与门店运营基线 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ep_rows = [
        [e['ep'], EVENT_ID, e['site'], e['site_name'], e['recv'], e['issue_type'],
         D4_CATEGORY_MAP[e['ep']], e['topic'], e['skus'], e['status'],
         e['safety_sanitation'], e['store_loss_share'], e['reserve_cny'], e['owner_hint']]
        for e in SUB_EVENTS
    ]
    write_table(
        wb, '事件接报清单',
        f'{BRAND} 突发客诉舆情接报子事件清单（{EVENT_ID} · 截至 {EVAL_TIME} · CNY口径）',
        ['子事件ID', '主事件编号', '阵地代码', '阵地名称', '接报时间', '纠纷类型',
         'D4敏感度定性', '主诉求摘要', '核心涉事SKU/系统', '当前处置状态',
         '涉母婴室卫生安全', '所属门店损失分摊比', '消保和解预留金(CNY)', '建议牵头责任人'],
        ep_rows, [10, 16, 10, 18, 16, 16, 18, 38, 18, 12, 14, 16, 18, 22],
        num_formats={12: '0.0%', 13: '#,##0.00'}
    )
    base_rows = []
    for st, b in STORE_BASE.items():
        base_gmv = round(b['n0'] * b['cr0'] * (b['p_main'] + b['ar0'] * b['p_add']), 2)
        base_rows.append([
            st, b['store_name'], b['city'], b['base_window'],
            b['n0'], b['cr0'], b['p_main'], b['ar0'], b['p_add'],
            round(b['p_main'] + b['ar0'] * b['p_add'], 2), base_gmv, round(base_gmv * 10, 2)
        ])
    write_table(
        wb, '双店日常运营基线',
        '双直营旗舰店日常平滑基线（14日日均与10日窗口预期基线）',
        ['门店代码', '门店名称', '城市', '基线采样窗口', '基线日均客流(人次)',
         '基线转化率', '主商品单均价(CNY)', '基线联单率', '联单加购均价(CNY)',
         '基线综合客单价(CNY)', '基线日均GMV(CNY)', '10日基线总GMV(CNY)'],
        base_rows, [10, 16, 8, 28, 16, 12, 16, 12, 16, 18, 16, 18],
        num_formats={6: '0.0%', 7: '#,##0.00', 8: '0.0%', 9: '#,##0.00', 10: '#,##0.00', 11: '#,##0.00', 12: '#,##0.00'}
    )
    write_table(
        wb, '字段口径说明', '事件接报与双店基线字段口径',
        ['字段/维度', '业务定义与口径说明'], [
            ['评估基准时点', f'{EVAL_TIME}（春季焕新大促 {PROMO_END} 结束，{COUPON_DROP_DATE} 私域补券，{CONFLICT_START} 爆发突发客诉）'],
            ['币种口径', '全案严格采用纯 CNY（人民币）核算，不涉及外币换算'],
            ['三阵地代码', 'SH-S01（上海静安直营旗舰店）、CD-S01（成都春熙直营旗舰店）、WX-PVT（微信小程序高净值私域社群）'],
            ['门店损失分摊比', 'SH-S01 下 EP-01/02/08 合计 100%；CD-S01 下 EP-03/04/06 合计 100%；WX-PVT 无线下门店客流损失记 0%'],
            ['综合客单价', '基线综合客单价 = 主商品单均价 + 联单率 × 联单加购均价（零残差瀑布拆解基准）'],
        ], [20, 95]
    )
    wb.save(os.path.join(ATT, '附件01_舆情事件接报与门店运营基线.xlsx'))

    # ---------- 附件02：大众点评本地生活与私域舆情声量明细 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    post_rows = []
    for p in PUBLIC_POSTS:
        inter = sum(p[10:14])
        rank_txt = f'Top{p[7]}' if p[7] > 0 else '未上榜'
        post_rows.append([
            p[0], p[1], p[2], p[3], p[4], p[5], p[6], rank_txt, p[7], p[8],
            p[9], p[10], p[11], p[12], p[13], inter, p[14], p[15], p[16]
        ])
    write_table(
        wb, '大众点评与本地生活明细',
        '大众点评/美团本地生活/同城社媒发帖与热榜明细（含水军/旧评去噪标识）',
        ['记录ID', '子事件ID', '平台', '城市门店', '发帖人类型', '内容类型', '发布时间',
         '热榜表现', '热榜数值', '新增差评数', '曝光量', '点赞', '评论', '收藏', '转发',
         '互动量合计', '情感倾向', '有效性状态', '内容与判定备注'],
        post_rows, [10, 10, 14, 14, 12, 12, 16, 12, 10, 12, 10, 9, 9, 9, 9, 12, 10, 24, 42],
        num_formats={11: '#,##0', 12: '#,##0', 13: '#,##0', 14: '#,##0', 15: '#,##0', 16: '#,##0'}
    )
    grp_rows = []
    for g in WECHAT_GROUPS:
        rate = round(g[6] / g[4], 4)
        grp_rows.append([g[0], g[1], g[2], g[3], g[4], g[5], g[6], rate, g[7], g[8], g[9]])
    write_table(
        wb, '私域微信社群发酵明细',
        '微信小程序高净值会员私域社群维权发酵监控明细（12 个重点社群）',
        ['社群ID', '子事件ID', '归属阵地', '社群名称', '群总人数', '黑钻/铂金人数',
         '有效维权发言人数', '群维权率', '接龙刷屏条数', '群情绪温度', '是否跨群外流至公域'],
        grp_rows, [10, 10, 10, 28, 10, 14, 16, 10, 14, 12, 18],
        num_formats={8: '0.0%'}
    )
    write_table(
        wb, '外部监管与媒体信号',
        '12315 / 消保委 / 本地媒体外部介入信号明细',
        ['信号ID', '子事件ID', '外部渠道', '当前状态', '接报时间', '情况摘要', '是否正式立案触发OPN04'],
        [list(s) for s in REG_SIGNALS], [10, 10, 14, 14, 16, 54, 22]
    )
    write_table(
        wb, '声量去噪口径说明', '舆情声量计算与去噪规则（OPN-01 / OPN-06）',
        ['规则项', '口径说明'], [
            ['单帖互动量', '单帖互动量 = 点赞 + 评论 + 收藏 + 转发；同子事件取有效帖最高单帖互动量分档（不累加）'],
            ['有效贴去噪', '有效性状态不为「有效」者（水军刷评、历史旧评搬运）必须剔除，不计入互动量与新增差评数'],
            ['热榜与差评分档', 'Top1~5=10分；Top6~15或有效差评≥8条=7分；未上榜且差评3~7条=4分；1~2条=1分；0=0分'],
            ['私域扩散分档', '外流=是且最高维权率≥15%→8分；外流=是或维权率≥10%→5分；无外流且维权率[3%,10%)→2分；<3%→0分'],
            ['监管立案边界', '仅「已立案受理」或「媒体正式问询函」触发 OPN-04；平台初审未受理/编辑观望不触发 OPN-04'],
        ], [20, 92]
    )
    wb.save(os.path.join(ATT, '附件02_大众点评本地生活与私域舆情声量明细.xlsx'))

    # ---------- 附件03：双店客流联单与高净值会员复购台账 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    day_rows = [
        [d['store'], d['store_name'], d['date'], d['stage'],
         d['n0'], d['n1'], round((d['n0'] - d['n1']) / d['n0'], 4),
         d['cr0'], d['cr1'], d['ar0'], d['ar1'], round(d['ar0'] - d['ar1'], 4)]
        for d in data['daily_rows']
    ]
    write_table(
        wb, '双店10日客流与联单监测',
        'SH-S01 / CD-S01 10日影响窗口（3日实测+7日延续预测）客流、转化与联单率输入明细',
        ['门店代码', '门店名称', '日期', '窗口阶段', '基线客流(人次)', '实际/预测客流(人次)',
         '客流降幅', '基线转化率', '实际/预测转化率', '基线联单率', '实际/预测联单率', '联单率绝对降幅'],
        day_rows, [10, 16, 12, 16, 14, 16, 10, 12, 14, 12, 14, 14],
        num_formats={7: '0.0%', 8: '0.0%', 9: '0.0%', 10: '0.0%', 11: '0.0%', 12: '0.0%'}
    )
    mem_rows = []
    for m in MEMBERS:
        mem_id, ep, site, tier, g12, exp12, risk, sflag = m
        prob = CHURN_RATE_MAP.get((tier, risk), 0.0) if sflag == '有效计入' else 0.0
        churn = round(exp12 * prob, 2) if sflag == '有效计入' else 0.0
        mem_rows.append([mem_id, ep, site, tier, g12, exp12, risk, prob, churn, sflag])
    write_table(
        wb, '受波及高净值会员明细',
        '黑钻/铂金受波及会员近12月消费、预期复购与流失风险台账（含2例边界剔除样本）',
        ['会员ID', '关联子事件', '归属阵地', '会员等级', '近12月实付GMV(CNY)',
         '未来12月基线复购预测(CNY)', '流失风险等级', '流失概率', '预期复购流失GMV(CNY)', '高净值口径状态'],
        mem_rows, [10, 12, 10, 10, 18, 22, 14, 10, 20, 22],
        num_formats={5: '#,##0.00', 6: '#,##0.00', 8: '0.0%', 9: '#,##0.00'}
    )
    write_table(
        wb, '流失率与归因口径', '双店损失拆解与高净值会员流失率口径',
        ['口径项', '标准参数与说明'], [
            ['黑钻流失概率', '高危流失=45.0% / 中危观望=25.0% / 低危可安抚=10.0%'],
            ['铂金流失概率', '高危流失=35.0% / 中危观望=20.0% / 低危可安抚=10.0%'],
            ['高净值边界剔除', '非黑钻/铂金（如银卡 MB-027）及已全额退货销户（MB-031）均不计入未来12月预期复购流失敞口'],
            ['双店损失瀑布', '客流损失=(N0-N1)*CR0*(Pm+AR0*Pa)；转化损失=N1*(CR0-CR1)*(Pm+AR0*Pa)；联单损失=N1*CR1*(AR0-AR1)*Pa'],
            ['分店归因比例', 'SH-S01：EP-01=68%、EP-02=28%、EP-08=4%；CD-S01：EP-04=54%、EP-03=22%、EP-06=24%'],
        ], [20, 95]
    )
    wb.save(os.path.join(ATT, '附件03_双店客流联单与高净值会员复购台账.xlsx'))

    # ---------- 附件04：大促价保订单与赔付敞口明细 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ord_rows = [
        [o['ord_id'], o['mem_id'], o['ep'], o['site'], o['m_tier'], o['order_date'],
         o['days'], o['sku'], o['sku_name'], o['qty'], o['paid'],
         SKU_MAP[o['sku']]['low'] if o['sku'] in SKU_MAP else 0.0,
         o['raw_diff'], o['special_flag'], o['is_valid_pm'],
         o['cash_refund'], o['voucher_face'], o['voucher_net'], o['note']]
        for o in data['eval_orders']
    ]
    write_table(
        wb, '价保争议与赔付明细',
        f'大促价保争议订单与定向安抚礼券明细（价保窗口≤{PRICE_PROTECT_DAYS}天，礼券按{int(VOUCHER_REDEEM_RATE*100)}%核销率折算）',
        ['订单/工单号', '会员ID', '子事件ID', '归属阵地', '会员等级', '下单/发生日期',
         '距冲突爆发天数', 'SKU/服务码', '商品/服务名称', '数量', '实付单价(CNY)',
         '补券后核验价(CNY)', '名义价差合计(CNY)', '价保资格分类', '是否计入刚性退差',
         '刚性现金退差(CNY)', '关怀礼券面额(CNY)', '礼券预期净成本(CNY)', '处置与边界说明'],
        ord_rows, [15, 10, 10, 10, 10, 14, 14, 12, 18, 8, 14, 16, 16, 16, 14, 16, 16, 16, 36],
        num_formats={11: '#,##0.00', 12: '#,##0.00', 13: '#,##0.00', 16: '#,##0.00', 17: '#,##0.00', 18: '#,##0.00'}
    )
    sku_rows = [
        [s[0], s[1], s[2], s[3], round(s[2] - s[3], 2), s[4]] for s in SKU_BENCH
    ]
    write_table(
        wb, '大促SKU价差基准表',
        f'{BRAND} 春季大促（截止{PROMO_END}）与{COUPON_DROP_DATE}补券后核心SKU价差基准（CNY）',
        ['SKU编码', '商品名称', '大促锁定价(CNY)', '03-13补券最低核验价(CNY)', '单件标准价差(CNY)', '官方价保白名单'],
        sku_rows, [12, 22, 18, 22, 18, 16],
        num_formats={3: '#,##0.00', 4: '#,##0.00', 5: '#,##0.00'}
    )
    write_table(
        wb, '赔付核算口径', '刚性退差价与弹性礼券赔付口径说明',
        ['项目', '计算规则'], [
            ['刚性价保资格', f'下单距{CONFLICT_START} ≤ {PRICE_PROTECT_DAYS} 天（即 2026-03-01 ~ 03-12 下单）且为「常规大促正价」订单，不含员工内购特价与超期预热订单'],
            ['超14天与特价边界', 'SO-260227-39（15天）、SO-260226-40（16天）超14天及 SO-260228-41（员工内购特价）刚性现金退差=0，仅发放安抚体验礼券'],
            ['礼券预期净成本', f'关怀礼券按面额 × 预期核销率 {int(VOUCHER_REDEEM_RATE*100)}% 计入赔付净敞口（避免把名义面额全额当作现金成本）'],
            ['赔付净敞口合计', '赔付净敞口 = 刚性现金退差价 + 礼券预期净成本 + 消保/12315和解预留金'],
        ], [20, 95]
    )
    wb.save(os.path.join(ATT, '附件04_大促价保订单与赔付敞口明细.xlsx'))

    # ---------- 附件05：舆情影响等级评估规则与决策矩阵 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['OPN-01', '四维评分体系', '满分100分：D1传播声量与热榜(30)=D1a(12)+D1b(10)+D1c(8)；D2商业客流与联单损失(25)=D2a(15)+D2b(10)；D3会员流失与赔付敞口(30)=D3a(16)+D3b(14)；D4合规声誉敏感度(15)。', '各子项只取最高命中档'],
        ['OPN-02', '全局敞口与综合定级', '全局总敞口=双店10日GMV损失+有效黑钻/铂金12M预期复购流失+总赔付净敞口。财务门槛：≥50万→I级/[25万,50万)→II级/[10万,25万)→III级/<10万→IV级。全局最终定级取「全局总敞口等级」与「校正后子事件最高等级」高者。', '防止局部低估全局风险'],
        ['OPN-03', '子事件初判分档', '子事件总分 ≥80→I级（特别重大/红）；[60,80)→II级（重大/橙）；[40,60)→III级（较大/黄）；<40→IV级（一般/蓝）。初判须经OPN-04/05/08校正。', '硬规则优先于分数'],
        ['OPN-04', '安全卫生与监管一票升档', '涉母婴室卫生安全隐患 或 12315/消保委已立案受理/媒体正式问询→下限II级；若同时登上Top5热榜或私域跨群外流→直提I级。', '母婴体验与监管零容忍'],
        ['OPN-05', '双店共振与跨群外流放大', '当同一价保议题在SH-S01与CD-S01双店均爆发且某线下门店子事件发生私域跨群外流（外流=是）时，该子事件（未触发OPN-04者）上调一档（上限I级）。', '阻断线下线上跨端共振'],
        ['OPN-06', '去噪与边界口径', '声量剔除水军/无关旧评；会员仅计有效黑钻/铂金（剔除银卡及已全额退货销户）；价保仅计≤14天常规正价单（超期与内购特价现金退差=0）；礼券按80%核销率折算净成本；双店损失按0残差瀑布拆解。', '全口径严格去噪'],
        ['OPN-07', '分级响应与SLA矩阵', 'I级(红)→P0（1h响应/4h声明，危机公关+VP+法务）；II级(橙)→P1（4h响应/12h整改，公关+督导+私域总监）；III级(黄)→P2（12h响应/24h闭环，店长+客服主管）；IV级(蓝)→P3（24h响应/48h回访）。', '等级与基础优先级对应'],
        ['OPN-08', '未平息复合/黑钻顺延提速', '若子事件状态=「未平息」且属「复合叠加纠纷」或关联高危流失黑钻≥3人，响应优先级顺延提速一档（P3→P2，P2→P1，P1→P0，P0维持并增派法务驻场）。', '高危未平息议题提速止血'],
    ]
    write_table(wb, '评估规则总表OPN01-08', '棉朵BloomBaby 线下与私域突发舆情影响等级评估规则（OPN-01~08）',
                ['规则编号', '规则名称', '规则正文', '执行要点'], rules, [12, 24, 96, 26])

    thresholds = [
        ['D1传播声量(30)', 'D1a有效单帖最高互动量', '≥15,000', 12, '赞+评+藏+转；剔除水军/旧评；多帖取最高'],
        ['D1传播声量(30)', 'D1a有效单帖最高互动量', '[5,000, 15,000)', 9, '同上'],
        ['D1传播声量(30)', 'D1a有效单帖最高互动量', '[1,500, 5,000)', 6, '同上'],
        ['D1传播声量(30)', 'D1a有效单帖最高互动量', '(0, 1,500)', 3, '同上'],
        ['D1传播声量(30)', 'D1a有效单帖最高互动量', '0', 0, '无有效公域帖'],
        ['D1传播声量(30)', 'D1b热榜与差评增量', '热榜Top1~Top5', 10, '大众点评/美团本地生活城市热榜'],
        ['D1传播声量(30)', 'D1b热榜与差评增量', 'Top6~Top15 或 有效差评≥8条', 7, '两项取最高命中'],
        ['D1传播声量(30)', 'D1b热榜与差评增量', '未上榜且差评3~7条', 4, '—'],
        ['D1传播声量(30)', 'D1b热榜与差评增量', '未上榜且差评1~2条', 1, '—'],
        ['D1传播声量(30)', 'D1b热榜与差评增量', '0条', 0, '—'],
        ['D1传播声量(30)', 'D1c私域微信社群扩散', '跨群外流=是 且 最高维权率≥15%', 8, '微信群维权人数÷群总人数'],
        ['D1传播声量(30)', 'D1c私域微信社群扩散', '跨群外流=是 或 最高维权率≥10%', 5, '—'],
        ['D1传播声量(30)', 'D1c私域微信社群扩散', '无外流且维权率[3%, 10%)', 2, '—'],
        ['D1传播声量(30)', 'D1c私域微信社群扩散', '维权率<3%或无社群发酵', 0, '—'],
        ['D2商业损失(25)', 'D2a归属10日GMV损失', '≥80,000元', 15, '门店10日损失×归因分摊占比；WX-PVT=0'],
        ['D2商业损失(25)', 'D2a归属10日GMV损失', '[40,000, 80,000)元', 11, '—'],
        ['D2商业损失(25)', 'D2a归属10日GMV损失', '[15,000, 40,000)元', 7, '—'],
        ['D2商业损失(25)', 'D2a归属10日GMV损失', '(0, 15,000)元', 3, '—'],
        ['D2商业损失(25)', 'D2a归属10日GMV损失', '0元', 0, '—'],
        ['D2商业损失(25)', 'D2b占门店基线GMV受损比', '≥10.0%', 10, '归属GMV损失÷所属门店10日基线总GMV'],
        ['D2商业损失(25)', 'D2b占门店基线GMV受损比', '[5.0%, 10.0%)', 7, '—'],
        ['D2商业损失(25)', 'D2b占门店基线GMV受损比', '[2.0%, 5.0%)', 4, '—'],
        ['D2商业损失(25)', 'D2b占门店基线GMV受损比', '(0%, 2.0%)', 1, '—'],
        ['D2商业损失(25)', 'D2b占门店基线GMV受损比', '0%', 0, '非门店阵地'],
        ['D3会员与赔付(30)', 'D3a有效会员12M复购流失', '≥40,000元', 16, '仅有效黑钻/铂金'],
        ['D3会员与赔付(30)', 'D3a有效会员12M复购流失', '[20,000, 40,000)元', 12, '—'],
        ['D3会员与赔付(30)', 'D3a有效会员12M复购流失', '[8,000, 20,000)元', 8, '—'],
        ['D3会员与赔付(30)', 'D3a有效会员12M复购流失', '(0, 8,000)元', 4, '—'],
        ['D3会员与赔付(30)', 'D3a有效会员12M复购流失', '0元', 0, '—'],
        ['D3会员与赔付(30)', 'D3b赔付净敞口合计', '≥15,000元', 14, '刚性退差+礼券80%净成本+和解预留金'],
        ['D3会员与赔付(30)', 'D3b赔付净敞口合计', '[8,000, 15,000)元', 10, '—'],
        ['D3会员与赔付(30)', 'D3b赔付净敞口合计', '[3,000, 8,000)元', 6, '—'],
        ['D3会员与赔付(30)', 'D3b赔付净敞口合计', '(0, 3,000)元', 3, '—'],
        ['D3会员与赔付(30)', 'D3b赔付净敞口合计', '0元', 0, '—'],
        ['D4敏感度(15)', 'D4合规与声誉定性', '安全卫生或监管立案', 15, '母婴室卫生安全隐患或12315/消保委立案'],
        ['D4敏感度(15)', 'D4合规与声誉定性', '大促价保集体争议', 10, '补券背刺/价保承诺违约集体争议'],
        ['D4敏感度(15)', 'D4合规与声誉定性', '一般服务排队纠纷', 5, '预约系统故障/排队超时等一般体验争议'],
        ['D4敏感度(15)', 'D4合规与声誉定性', '常规规则咨询', 0, '超期或特价常规口径咨询'],
    ]
    write_table(wb, '四维分档取值表', '四维评分分档取值速查表（OPN-01）',
                ['评估维度', '子项名称', '分档区间/条件', '得分', '口径说明'],
                thresholds, [18, 24, 28, 8, 52])

    matrix = [
        ['I级（特别重大/红）', '≥80 分', '≥500,000 元', 'P0', '1小时响应 / 4小时出声明', '危机公关负责人+零售VP+法务总监', '官方致歉与补偿口径+高管驻店督导+12315直连和解'],
        ['II级（重大/橙）', '[60, 80) 分', '[250,000, 500,000) 元', 'P1', '4小时响应 / 12小时整改', '品牌公关经理+大区督导+私域总监', '黑钻/铂金定向一对一回访+母婴室卫生停用消杀+社群控评'],
        ['III级（较大/黄）', '[40, 60) 分', '[100,000, 250,000) 元', 'P2', '12小时响应 / 24小时闭环', '门店店长+资深客服主管', '退差价/礼券快速核发+预约系统扩容修复+店员话术复训'],
        ['IV级（一般/蓝）', '<40 分', '<100,000 元', 'P3', '24小时响应 / 48小时回访', '门店值班主管/私域社群专员', '标准化口径解释+发放体验关怀小额券'],
    ]
    write_table(wb, '等级门槛与响应矩阵', '舆情影响等级门槛、全局财务阈值与SLA响应矩阵（OPN-02/03/07）',
                ['影响等级', '子事件分数门槛', '全局财务总敞口门槛', '响应优先级', 'SLA时限', '牵头责任人', '核心危机动作'],
                matrix, [18, 14, 22, 12, 24, 30, 50])
    wb.save(os.path.join(ATT, '附件05_舆情影响等级评估规则与决策矩阵.xlsx'))


# ============================================================
# 9. 生成交付物工作簿（7 个 Sheet，全部真实 Excel 公式联动）
# ============================================================
def generate_deliverable(data):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    ep_res = data['ep_results']
    daily_rows = data['daily_rows']

    # ---------- 先构建 Sheet 3, 4, 5（基础聚合表）再构建 Sheet 1, 2（公式联动引用）----------
    # 为了让 Sheet 顺序逻辑符合阅读顺序（总览 -> 评分 -> 声量 -> 双店损失 -> 会员赔付 -> 边界硬规则 -> 队列口径），
    # 我们按顺序创建 7 个 Sheet，并预先精确定位各 Sheet 的行号！

    ws1 = wb.create_sheet('评估结论总览')
    ws2 = wb.create_sheet('子事件四维评分与定级')
    ws3 = wb.create_sheet('传播声量与榜单汇总')
    ws4 = wb.create_sheet('双店客流与联单损失测算')
    ws5 = wb.create_sheet('高净值会员流失与赔付敞口')
    ws6 = wb.create_sheet('边界判例与硬规则校验')
    ws7 = wb.create_sheet('响应处置队列与口径说明')

    # ================= Sheet 3：传播声量与榜单汇总 =================
    # 行 1: 标题, 行 2: 表头, 行 3..10: EP-01..EP-08, 行 11: 合计/极值汇总
    h3 = ['子事件ID', '阵地代码', '有效帖数', '剔除噪声帖数', '最高有效单帖互动量',
          '有效互动总量', '有效新增差评数', '最高热榜数值(0=无)', '关联社群数',
          '最高群维权率', '跨群外流公域', '外部监管正式立案(OPN-04)', '外部介入摘要']
    rows3 = []
    for k in EP_IDS:
        r = ep_res[k]
        rows3.append([
            k, r['site'], r['valid_post_cnt'], r['noise_post_cnt'], r['max_inter'],
            r['total_inter'], r['bad_cnt'], r['best_rank'], r['grp_cnt'],
            r['max_grp_rate'], r['cross_leak'], r['formal_reg'], r['reg_desc']
        ])
    rows3.append([
        '合计/极值', '全阵地',
        '=SUM(C3:C10)', '=SUM(D3:D10)', '=MAX(E3:E10)', '=SUM(F3:F10)',
        '=SUM(G3:G10)', '=IF(COUNTIF(H3:H10,">0")=0,0,SMALL(H3:H10,COUNTIF(H3:H10,0)+1))',
        '=SUM(I3:I10)', '=MAX(J3:J10)', '=COUNTIF(K3:K10,"是")&"个"', '=COUNTIF(L3:L10,"是")&"个"', '汇总统计'
    ])
    write_title(ws3, f'{BRAND} 传播声量与榜单汇总（已剔除水军/旧评噪声）', len(h3))
    ws3.append(h3)
    style_header(ws3, 2, len(h3))
    for r in rows3:
        ws3.append(r)
    for r_i in range(3, 12):
        for c_i in (5, 6):
            ws3.cell(r_i, c_i).number_format = '#,##0'
        ws3.cell(r_i, 10).number_format = '0.0%'
    autowidth(ws3, [10, 10, 10, 12, 18, 14, 14, 18, 12, 14, 14, 22, 34])
    wrap_all(ws3, 2)
    ws3.freeze_panes = 'A3'

    # ================= Sheet 4：双店客流与联单损失测算 =================
    # 表1：行1标题, 行2表头, 行3..12 SH-S01 10日, 行13 SH-S01小计, 行14..23 CD-S01 10日, 行24 CD-S01小计, 行25 双店总计
    h4 = ['门店代码', '门店名称', '日期', '阶段', '基线客流', '实际客流', '基线CR', '实际CR',
          '基线联单率', '实际联单率', '主件均价', '加购均价', '基线日GMV', '实际日GMV',
          '客流损失GMV', '转化率损失GMV', '联单率损失GMV', '当日总GMV损失']
    write_title(ws4, f'{BRAND} 双店10日客流、转化与联单率 GMV 损失瀑布测算（纯公式计算，0残差）', len(h4))
    ws4.append(h4)
    style_header(ws4, 2, len(h4))

    sh_rows = [d for d in daily_rows if d['store'] == 'SH-S01']
    cd_rows = [d for d in daily_rows if d['store'] == 'CD-S01']

    def append_store_block(rows_blk, start_r):
        for idx, d in enumerate(rows_blk):
            rr = start_r + idx
            ws4.append([
                d['store'], d['store_name'], d['date'], d['stage'],
                d['n0'], d['n1'], d['cr0'], d['cr1'], d['ar0'], d['ar1'],
                d['p_main'], d['p_add'],
                f'=ROUND(E{rr}*G{rr}*(K{rr}+I{rr}*L{rr}),2)',
                f'=ROUND(F{rr}*H{rr}*(K{rr}+J{rr}*L{rr}),2)',
                f'=ROUND((E{rr}-F{rr})*G{rr}*(K{rr}+I{rr}*L{rr}),2)',
                f'=ROUND(F{rr}*(G{rr}-H{rr})*(K{rr}+I{rr}*L{rr}),2)',
                f'=ROUND(M{rr}-N{rr}-O{rr}-P{rr},2)',
                f'=ROUND(M{rr}-N{rr},2)',
            ])
        sub_r = start_r + len(rows_blk)
        st_code = rows_blk[0]['store']
        st_name = rows_blk[0]['store_name']
        ws4.append([
            st_code, f'{st_name}小计', '10日合计', '3日+7日',
            f'=SUM(E{start_r}:E{sub_r-1})', f'=SUM(F{start_r}:F{sub_r-1})',
            f'=AVERAGE(G{start_r}:G{sub_r-1})', f'=AVERAGE(H{start_r}:H{sub_r-1})',
            f'=AVERAGE(I{start_r}:I{sub_r-1})', f'=AVERAGE(J{start_r}:J{sub_r-1})',
            rows_blk[0]['p_main'], rows_blk[0]['p_add'],
            f'=SUM(M{start_r}:M{sub_r-1})', f'=SUM(N{start_r}:N{sub_r-1})',
            f'=SUM(O{start_r}:O{sub_r-1})', f'=SUM(P{start_r}:P{sub_r-1})',
            f'=SUM(Q{start_r}:Q{sub_r-1})', f'=SUM(R{start_r}:R{sub_r-1})',
        ])
        return sub_r

    sh_sub_row = append_store_block(sh_rows, 3)       # row 13
    cd_sub_row = append_store_block(cd_rows, 14)      # row 24
    tot_store_row = 25
    ws4.append([
        'ALL', '双店合计', '10日合计', '全窗口',
        f'=E{sh_sub_row}+E{cd_sub_row}', f'=F{sh_sub_row}+F{cd_sub_row}',
        '', '', '', '', '', '',
        f'=M{sh_sub_row}+M{cd_sub_row}', f'=N{sh_sub_row}+N{cd_sub_row}',
        f'=O{sh_sub_row}+O{cd_sub_row}', f'=P{sh_sub_row}+P{cd_sub_row}',
        f'=Q{sh_sub_row}+Q{cd_sub_row}', f'=R{sh_sub_row}+R{cd_sub_row}',
    ])

    for r_i in range(3, 26):
        for c_i in (7, 8, 9, 10):
            ws4.cell(r_i, c_i).number_format = '0.0%'
        for c_i in range(11, 19):
            ws4.cell(r_i, c_i).number_format = '#,##0.00'

    # 表2（子事件归因分摊表）：行 27 标题, 行 28 表头, 行 29..36 EP-01..EP-08, 行 37 合计
    ws4.append([])
    ws4.cell(row=27, column=1, value='双店商业GMV损失按子事件归因分摊表（EP-01~EP-08，WX-PVT=0）').font = openpyxl.styles.Font(bold=True, size=11)
    h4_sub = ['子事件ID', '阵地代码', '所属门店10日基线GMV', '所属门店10日总损失', '归因分摊占比', '归属10日GMV损失(CNY)', '占门店基线GMV受损比']
    ws4.append(h4_sub)
    style_header(ws4, 28, len(h4_sub))
    # 需对 SH-S01(EP-08 row 36) 与 CD-S01(EP-06 row 34) 确保严格等于门店总损失，前项用 ROUND(...,2)，最后项用门店总损失减去前面项
    for idx, k in enumerate(EP_IDS):
        rr = 29 + idx
        e_site = ep_res[k]['site']
        sh_idx = [i for i, x in enumerate(EP_IDS) if ep_res[x]['site'] == 'SH-S01']
        cd_idx = [i for i, x in enumerate(EP_IDS) if ep_res[x]['site'] == 'CD-S01']
        if e_site == 'SH-S01':
            base_ref = f'=M{sh_sub_row}'
            loss_ref = f'=R{sh_sub_row}'
            if idx == sh_idx[-1]:
                others = '+'.join(f'F{29+i}' for i in sh_idx[:-1])
                alloc_f = f'=ROUND(D{rr}-({others}),2)'
            else:
                alloc_f = f'=ROUND(D{rr}*E{rr},2)'
        elif e_site == 'CD-S01':
            base_ref = f'=M{cd_sub_row}'
            loss_ref = f'=R{cd_sub_row}'
            if idx == cd_idx[-1]:
                others = '+'.join(f'F{29+i}' for i in cd_idx[:-1])
                alloc_f = f'=ROUND(D{rr}-({others}),2)'
            else:
                alloc_f = f'=ROUND(D{rr}*E{rr},2)'
        else:
            base_ref = 0
            loss_ref = 0
            alloc_f = 0
        ws4.append([k, e_site, base_ref, loss_ref, ep_res[k]['store_loss_share'], alloc_f, f'=IF(C{rr}>0,F{rr}/C{rr},0)'])
    ws4.append(['合计', '双店总计', f'=M{tot_store_row}', f'=R{tot_store_row}', '=SUM(E29:E36)', '=SUM(F29:F36)', '=F37/C37'])

    for r_i in range(29, 38):
        for c_i in (3, 4, 6):
            ws4.cell(r_i, c_i).number_format = '#,##0.00'
        for c_i in (5, 7):
            ws4.cell(r_i, c_i).number_format = '0.0%'
    autowidth(ws4, [10, 16, 12, 14, 10, 10, 10, 10, 12, 12, 10, 10, 14, 14, 14, 14, 14, 15])
    wrap_all(ws4, 2)
    ws4.freeze_panes = 'A3'

    # ================= Sheet 5：高净值会员流失与赔付敞口 =================
    # 表1（按子事件）：行1标题, 行2表头, 行3..10 EP-01..EP-08, 行11 合计
    h5 = ['子事件ID', '阵地代码', '有效黑钻人数', '有效铂金人数', '高危流失黑钻数',
          '剔除异常会员数', '有效会员12M复购流失(CNY)', '合规价保单数',
          '刚性现金退差(CNY)', '超期/特价剔除金额(CNY)', '关怀礼券面额(CNY)',
          '礼券80%预期净成本(CNY)', '消保和解预留金(CNY)', '赔付净敞口合计(CNY)',
          '会员流失+赔付总敞口(CNY)']
    write_title(ws5, f'{BRAND} 黑钻/铂金高净值会员12M复购流失与退差价/礼券赔付敞口汇总（CNY）', len(h5))
    ws5.append(h5)
    style_header(ws5, 2, len(h5))
    for idx, k in enumerate(EP_IDS):
        rr = 3 + idx
        r = ep_res[k]
        ws5.append([
            k, r['site'], r['bd_cnt'], r['pt_cnt'], r['high_risk_bd'], r['excl_mem_cnt'],
            r['churn_loss'], r['valid_pm_cnt'], r['cash_refund'], r['excluded_pm'],
            r['voucher_face'], f'=ROUND(K{rr}*{VOUCHER_REDEEM_RATE},2)', r['reserve'],
            f'=ROUND(I{rr}+L{rr}+M{rr},2)', f'=ROUND(G{rr}+N{rr},2)'
        ])
    ws5.append([
        '合计', '全阵地', '=SUM(C3:C10)', '=SUM(D3:D10)', '=SUM(E3:E10)', '=SUM(F3:F10)',
        '=SUM(G3:G10)', '=SUM(H3:H10)', '=SUM(I3:I10)', '=SUM(J3:J10)',
        '=SUM(K3:K10)', '=SUM(L3:L10)', '=SUM(M3:M10)', '=SUM(N3:N10)', '=SUM(O3:O10)'
    ])
    for r_i in range(3, 12):
        for c_i in (7, 9, 10, 11, 12, 13, 14, 15):
            ws5.cell(r_i, c_i).number_format = '#,##0.00'

    # 表2（按阵地交叉汇总，使用 SUMIF 公式）：行 13 标题, 行 14 表头, 行 15..17 三阵地, 行 18 合计
    ws5.append([])
    ws5.cell(row=13, column=1, value='分阵地会员流失与赔付敞口交叉核对表（SUMIF 联动验证）').font = openpyxl.styles.Font(bold=True, size=11)
    h5_site = ['阵地代码', '阵地名称', '有效黑钻人数', '有效铂金人数', '12M复购流失(CNY)', '刚性现金退差(CNY)', '礼券80%净成本(CNY)', '和解预留金(CNY)', '赔付净敞口(CNY)']
    ws5.append(h5_site)
    style_header(ws5, 14, len(h5_site))
    for idx, (s_code, s_name) in enumerate([('SH-S01', '上海静安旗舰店'), ('CD-S01', '成都春熙旗舰店'), ('WX-PVT', '微信小程序私域社群')]):
        rr = 15 + idx
        ws5.append([
            s_code, s_name,
            f'=SUMIF(B3:B10,A{rr},C3:C10)', f'=SUMIF(B3:B10,A{rr},D3:D10)',
            f'=SUMIF(B3:B10,A{rr},G3:G10)', f'=SUMIF(B3:B10,A{rr},I3:I10)',
            f'=SUMIF(B3:B10,A{rr},L3:L10)', f'=SUMIF(B3:B10,A{rr},M3:M10)',
            f'=SUMIF(B3:B10,A{rr},N3:N10)'
        ])
    ws5.append([
        '合计', '三阵地汇总', '=SUM(C15:C17)', '=SUM(D15:D17)', '=SUM(E15:E17)',
        '=SUM(F15:F17)', '=SUM(G15:G17)', '=SUM(H15:H17)', '=SUM(I15:I17)'
    ])
    for r_i in range(15, 19):
        for c_i in range(5, 10):
            ws5.cell(r_i, c_i).number_format = '#,##0.00'
    autowidth(ws5, [10, 12, 12, 12, 14, 14, 22, 12, 16, 18, 16, 18, 16, 18, 22])
    wrap_all(ws5, 2)
    ws5.freeze_panes = 'A3'

    # ================= Sheet 2：子事件四维评分与定级 =================
    # 全量使用 Excel IF/SUM 公式从 Sheet 3 / Sheet 4 / Sheet 5 抽取指标并打分！
    # 行 1 标题, 行 2 表头, 行 3..10 EP-01..EP-08, 行 11 均值/总计
    h2 = ['子事件ID', '阵地', '纠纷类型', '当前状态',
          'D1a互动分(12)', 'D1b热榜差评分(10)', 'D1c私域扩散分(8)', 'D1传播小计(30)',
          'D2a商业损失分(15)', 'D2b受损占比分(10)', 'D2商业小计(25)',
          'D3a会员流失分(16)', 'D3b赔付敞口分(14)', 'D3会员赔付小计(30)',
          'D4敏感度定性', 'D4敏感度分(15)', '影响总分(100)',
          '初判等级', '命中硬规则', '校正后最终等级', '最终优先级', '归属总财务敞口(CNY)']
    write_title(ws2, f'{BRAND} 8大子事件四维评分明细与等级定级矩阵（全公式驱动复算）', len(h2))
    ws2.append(h2)
    style_header(ws2, 2, len(h2))
    for idx, k in enumerate(EP_IDS):
        rr = 3 + idx
        s3r = 3 + idx      # Sheet 3 行号 (EP-01=3..EP-08=10)
        s4r = 29 + idx     # Sheet 4 分摊表行号 (EP-01=29..EP-08=36)
        s5r = 3 + idx      # Sheet 5 行号 (EP-01=3..EP-08=10)
        r = ep_res[k]

        f_d1a = f"=IF('传播声量与榜单汇总'!E{s3r}>=15000,12,IF('传播声量与榜单汇总'!E{s3r}>=5000,9,IF('传播声量与榜单汇总'!E{s3r}>=1500,6,IF('传播声量与榜单汇总'!E{s3r}>0,3,0))))"
        f_d1b = f"=IF(AND('传播声量与榜单汇总'!H{s3r}>=1,'传播声量与榜单汇总'!H{s3r}<=5),10,IF(OR(AND('传播声量与榜单汇总'!H{s3r}>=6,'传播声量与榜单汇总'!H{s3r}<=15),'传播声量与榜单汇总'!G{s3r}>=8),7,IF('传播声量与榜单汇总'!G{s3r}>=3,4,IF('传播声量与榜单汇总'!G{s3r}>=1,1,0))))"
        f_d1c = f"=IF(AND('传播声量与榜单汇总'!K{s3r}=\"是\",'传播声量与榜单汇总'!J{s3r}>=0.15),8,IF(OR('传播声量与榜单汇总'!K{s3r}=\"是\",'传播声量与榜单汇总'!J{s3r}>=0.1),5,IF('传播声量与榜单汇总'!J{s3r}>=0.03,2,0)))"
        f_d1 = f"=SUM(E{rr}:G{rr})"

        f_d2a = f"=IF('双店客流与联单损失测算'!F{s4r}>=80000,15,IF('双店客流与联单损失测算'!F{s4r}>=40000,11,IF('双店客流与联单损失测算'!F{s4r}>=15000,7,IF('双店客流与联单损失测算'!F{s4r}>0,3,0))))"
        f_d2b = f"=IF('双店客流与联单损失测算'!G{s4r}>=0.1,10,IF('双店客流与联单损失测算'!G{s4r}>=0.05,7,IF('双店客流与联单损失测算'!G{s4r}>=0.02,4,IF('双店客流与联单损失测算'!G{s4r}>0,1,0))))"
        f_d2 = f"=SUM(I{rr}:J{rr})"

        f_d3a = f"=IF('高净值会员流失与赔付敞口'!G{s5r}>=40000,16,IF('高净值会员流失与赔付敞口'!G{s5r}>=20000,12,IF('高净值会员流失与赔付敞口'!G{s5r}>=8000,8,IF('高净值会员流失与赔付敞口'!G{s5r}>0,4,0))))"
        f_d3b = f"=IF('高净值会员流失与赔付敞口'!N{s5r}>=15000,14,IF('高净值会员流失与赔付敞口'!N{s5r}>=8000,10,IF('高净值会员流失与赔付敞口'!N{s5r}>=3000,6,IF('高净值会员流失与赔付敞口'!N{s5r}>0,3,0))))"
        f_d3 = f"=SUM(L{rr}:M{rr})"

        f_d4 = f'=IF(O{rr}="安全卫生或监管立案",15,IF(O{rr}="大促价保集体争议",10,IF(O{rr}="一般服务排队纠纷",5,0)))'
        f_tot = f"=H{rr}+K{rr}+N{rr}+P{rr}"
        f_band = f'=IF(Q{rr}>=80,"I级（特别重大/红）",IF(Q{rr}>=60,"II级（重大/橙）",IF(Q{rr}>=40,"III级（较大/黄）","IV级（一般/蓝）")))'
        f_final = (
            f'=IF(ISNUMBER(SEARCH("OPN-04",S{rr})),'
            f'IF(OR(AND(\'传播声量与榜单汇总\'!H{s3r}>=1,\'传播声量与榜单汇总\'!H{s3r}<=5),\'传播声量与榜单汇总\'!K{s3r}="是"),"I级（特别重大/红）",'
            f'IF(R{rr}="I级（特别重大/红）","I级（特别重大/红）","II级（重大/橙）")),'
            f'IF(ISNUMBER(SEARCH("OPN-05",S{rr})),'
            f'IF(R{rr}="IV级（一般/蓝）","III级（较大/黄）",IF(R{rr}="III级（较大/黄）","II级（重大/橙）","I级（特别重大/红）")),'
            f'R{rr}))'
        )
        f_pr = (
            f'=IF(ISNUMBER(SEARCH("OPN-08",S{rr})),'
            f'IF(T{rr}="IV级（一般/蓝）","P2",IF(T{rr}="III级（较大/黄）","P1","P0")),'
            f'IF(T{rr}="I级（特别重大/红）","P0",IF(T{rr}="II级（重大/橙）","P1",IF(T{rr}="III级（较大/黄）","P2","P3"))))'
        )
        f_exp = f"='双店客流与联单损失测算'!F{s4r}+'高净值会员流失与赔付敞口'!O{s5r}"

        ws2.append([
            k, r['site'], r['issue_type'], r['status'],
            f_d1a, f_d1b, f_d1c, f_d1,
            f_d2a, f_d2b, f_d2,
            f_d3a, f_d3b, f_d3,
            r['d4_cat'], f_d4, f_tot, f_band,
            '/'.join(r['hard']) if r['hard'] else '无',
            f_final, f_pr, f_exp
        ])
    ws2.append([
        '均值/汇总', '全阵地', '8子事件', '-',
        '=AVERAGE(E3:E10)', '=AVERAGE(F3:F10)', '=AVERAGE(G3:G10)', '=AVERAGE(H3:H10)',
        '=AVERAGE(I3:I10)', '=AVERAGE(J3:J10)', '=AVERAGE(K3:K10)',
        '=AVERAGE(L3:L10)', '=AVERAGE(M3:M10)', '=AVERAGE(N3:N10)',
        '-', '=AVERAGE(P3:P10)', '=AVERAGE(Q3:Q10)',
        '=MAX(Q3:Q10)&"分(最高)"', '-', '见总览Sheet', 'P0×2/P1×3', '=SUM(V3:V10)'
    ])
    for r_i in range(3, 12):
        ws2.cell(r_i, 22).number_format = '#,##0.00'
    for c_i in range(5, 18):
        if c_i != 15:
            ws2.cell(11, c_i).number_format = '0.0'
    autowidth(ws2, [10, 10, 16, 10, 11, 13, 13, 13, 13, 13, 13, 13, 13, 14, 18, 13, 13, 20, 18, 20, 12, 20])
    wrap_all(ws2, 2)
    ws2.freeze_panes = 'A3'

    # ================= Sheet 6：边界判例与硬规则校验 =================
    h6_1 = ['子事件ID', '阵地', '影响总分', '初判等级', '命中硬规则', '校正后最终等级', '基础优先级', '最终优先级', '提速标记', '规则校正与决策路径']
    write_title(ws6, f'{BRAND} 硬规则校正路径与真实数据边界去噪校验', len(h6_1))
    ws6.append(h6_1)
    style_header(ws6, 2, len(h6_1))
    for idx, k in enumerate(EP_IDS):
        rr_s2 = 3 + idx
        r = ep_res[k]
        ws6.append([
            k, r['site'], f"='子事件四维评分与定级'!Q{rr_s2}", f"='子事件四维评分与定级'!R{rr_s2}",
            '/'.join(r['hard']) if r['hard'] else '仅分数判定', r['final_tier'], r['base_pr'],
            r['final_pr'], r['accel_flag'], r['route']
        ])
    ws6.append([])
    ws6.cell(row=12, column=1, value='真实业务噪声与边界案例剔除留痕（OPN-06 口径防误判审计）').font = openpyxl.styles.Font(bold=True, size=11)
    h6_2 = ['边界类别', '涉事记录ID', '关联子事件', '原始数值/特征', '规则处置动作', '依据规则']
    ws6.append(h6_2)
    style_header(ws6, 13, len(h6_2))
    boundary_rows = [
        ['水军刷评去噪', 'POST-04', 'EP-01', '大众点评差评4条/互动3,360（同IP集中刷评）', '全额剔除，不计入D1a互动量与D1b差评增量', 'OPN-06 / 附件02'],
        ['历史旧评搬运去噪', 'POST-10', 'EP-04', '美团差评2条/互动4,000（2025物流旧评截屏）', '全额剔除，不计入D1a互动量与D1b差评增量', 'OPN-06 / 附件02'],
        ['监管未立案边界', 'SIG-03 / SIG-04', 'EP-02 / EP-05', '12315初审未受理 / 媒体编辑观察中未发函', '不触发OPN-04一票升档，维持各自正规校正路径', 'OPN-04 / 附件02'],
        ['非高净值会员剔除', 'MB-027', 'EP-05', '银卡会员（12M预测复购3,600元）混入黑钻群统计', '剔除高净值流失池，仅统计黑钻/铂金有效会员', 'OPN-06 / 附件03'],
        ['已退货销户剔除', 'MB-031 / SV-260315-35', 'EP-06', '铂金会员已全额退货销户（原预测12,500元）', '不重复计入未来12M复购流失及安抚礼券', 'OPN-06 / 附件03'],
        ['超14天与特价价保边界', 'SO-260227-39/26-40/28-41', 'EP-07 / EP-08', '下单距03-14为15~16天(>14天)或员工内购特价（名义价差410元）', '刚性现金退差=0元，仅发放小额关怀体验礼券（80%核销折算）', 'OPN-06 / 附件04'],
    ]
    for br in boundary_rows:
        ws6.append(br)
    autowidth(ws6, [18, 22, 14, 42, 42, 22, 12, 12, 18, 46])
    wrap_all(ws6, 2)
    ws6.freeze_panes = 'A3'

    # ================= Sheet 7：响应处置队列与口径说明 =================
    h7_1 = ['执行排名', '子事件ID', '阵地', '最终等级', '响应优先级', '影响总分', '归属总敞口(CNY)', 'SLA响应时限', '牵头责任人', '核心止损与沟通动作']
    write_title(ws7, f'{BRAND} 突发舆情响应处置优先级队列（优先级→影响总分→接报时间）', len(h7_1))
    ws7.append(h7_1)
    style_header(ws7, 2, len(h7_1))
    action_map = {
        'EP-01': '1h内法务+公关进驻静安店；直连12315和解撤诉；兑现价保退差+黑钻专属关怀；同步申报大众点评异常评论申诉。',
        'EP-05': '1h内私域总监+公关在黑钻VIP主群发布统一《大促价保回溯退差通告》，主动一对一清退差价遏制截图外流。',
        'EP-02': '4h内开放静安店BB-1100/1000/CS-200价保绿色核验通道，消除门店与小程序价差争议。',
        'EP-03': '4h内暂停春熙店母婴室使用并完成第三方除味消杀与防滑地垫更换；主动对接成都消保委和解。',
        'EP-04': '4h内春熙店长回访涉事客户，兑现合规订单价保并开展门店服务话术合规整顿。',
        'EP-06': '12h内修复母婴室预约系统并发故障并上线线下扫码兜底排号，定向补发排队礼券。',
        'EP-07': '24h内私域社群发布图文版满减与赠品折价演示口径，定向安抚误解会员。',
        'EP-08': '24h内按超期/内购规则标准回复并推送护理体验礼券维系好感。',
    }
    for k in data['rank_list']:
        r = ep_res[k]
        s2r = 3 + EP_IDS.index(k)
        ws7.append([
            r['rank'], k, r['site'], r['final_tier'], r['final_pr'],
            f"='子事件四维评分与定级'!Q{s2r}", f"='子事件四维评分与定级'!V{s2r}",
            r['sla'], r['handler'], action_map[k]
        ])
    for r_i in range(3, 11):
        ws7.cell(r_i, 7).number_format = '#,##0.00'

    ws7.append([])
    ws7.cell(row=12, column=1, value='核心评估口径与附件数据血缘对照表').font = openpyxl.styles.Font(bold=True, size=11)
    h7_2 = ['指标/口径', '公式或判定标准', '权威依据']
    ws7.append(h7_2)
    style_header(ws7, 13, len(h7_2))
    cal_rows = [
        ['全局总财务风险敞口', '双店10日GMV损失 + 有效黑钻/铂金12M预期复购流失 + 赔付净敞口合计', 'OPN-02 / 评估结论总览'],
        ['双店GMV损失拆解', '客流损失+转化率损失+联单率损失 = 基线GMV - 实际GMV（0残差）', 'OPN-06 / 附件03'],
        ['刚性价保窗口', f'下单距{CONFLICT_START}≤{PRICE_PROTECT_DAYS}天且常规大促正价；超期及内购特价现金退差=0', 'OPN-06 / 附件04'],
        ['礼券预期净成本', f'关怀礼券名义面额 × {int(VOUCHER_REDEEM_RATE*100)}% 预期核销率', 'OPN-06 / 附件04'],
        ['全局定级法则', '取「全局总敞口门槛等级（≥50万I级）」与「校正后子事件最高等级」之高者', 'OPN-02 / 附件05'],
    ]
    for cr in cal_rows:
        ws7.append(cr)
    autowidth(ws7, [10, 10, 10, 20, 12, 12, 18, 24, 30, 56])
    wrap_all(ws7, 2)
    ws7.freeze_panes = 'A3'

    # ================= Sheet 1：评估结论总览（全跨表汇总联动） =================
    h1 = ['汇总模块', '关键指标项', '数值/结论', '单位/口径', '公式溯源/规则依据']
    write_title(ws1, f'{BRAND} 线下直营旗舰店与私域突发舆情影响等级评估总览（{EVENT_ID}）', len(h1))
    ws1.append(h1)
    style_header(ws1, 2, len(h1))

    # 表1 行3..16：全局定级与财务敞口（全引用 Sheet 2/4/5）
    ov_rows = [
        ['事件基础信息', '主事件编号 / 评估时点', f'{EVENT_ID} / {EVAL_TIME}', '纯CNY人民币口径', '附件01'],
        ['全局定级结论', '全局最终舆情影响等级', '=IF(OR(C13="I级（特别重大/红）",COUNTIF(\'子事件四维评分与定级\'!T3:T10,"I级（特别重大/红）")>0),"I级（特别重大/红）",IF(OR(C13="II级（重大/橙）",COUNTIF(\'子事件四维评分与定级\'!T3:T10,"II级（重大/橙）")>0),"II级（重大/橙）","III级（较大/黄）"))', '最高优先定级', 'OPN-02/03/04'],
        ['全局定级结论', '全局最高响应优先级', '=IF(C4="I级（特别重大/红）","P0（危机最高响应·1h）",IF(C4="II级（重大/橙）","P1（优先升级·4h）","P2（常规·12h）"))', 'SLA=1h响应/4h声明', 'OPN-07'],
        ['双店商业损失', 'SH-S01 上海静安10日GMV损失', "='双店客流与联单损失测算'!R13", 'CNY（3日实测+7日预测）', '双店客流与联单损失测算!R13'],
        ['双店商业损失', 'CD-S01 成都春熙10日GMV损失', "='双店客流与联单损失测算'!R24", 'CNY（3日实测+7日预测）', '双店客流与联单损失测算!R24'],
        ['双店商业损失', '双店10日商业GMV损失合计', '=C6+C7', 'CNY（0残差瀑布拆解）', '客流+转化+联单损失合计'],
        ['会员复购流失', '有效黑钻/铂金12M预期复购流失', "='高净值会员流失与赔付敞口'!G11", 'CNY（已剔除银卡/退单销户）', '高净值会员流失与赔付敞口!G11'],
        ['赔付敞口汇总', '合规价保刚性现金退差价', "='高净值会员流失与赔付敞口'!I11", 'CNY（≤14天常规正价单）', '高净值会员流失与赔付敞口!I11'],
        ['赔付敞口汇总', '礼券80%核销净成本（名义面额见Sheet5 K11）', "='高净值会员流失与赔付敞口'!L11", 'CNY（名义面额×80%）', '高净值会员流失与赔付敞口!L11'],
        ['赔付敞口汇总', '监管和解预留金（12315/消保委）', "='高净值会员流失与赔付敞口'!M11", 'CNY', '高净值会员流失与赔付敞口!M11'],
        ['全局风险总敞口', '全局综合财务风险总敞口', '=C8+C9+C10+C11+C12', 'CNY（商业+流失+净赔付）', 'OPN-02全局定级分母'],
        ['财务门槛判定', '全局总敞口对应等级门槛', '=IF(C14>=500000,"I级（特别重大/红）",IF(C14>=250000,"II级（重大/橙）",IF(C14>=100000,"III级（较大/黄）","IV级（一般/蓝）")))', '≥50万达I级门槛', 'OPN-02'],
    ]
    # 修正 C13/C14 引用行号：表头是 row 2，上面共 12 行即 row 3..14:
    # row 3: 事件基础信息
    # row 4: 全局最终舆情影响等级 -> 引用 C14 (财务门槛判定)!
    # row 5: 全局最高响应优先级 -> 引用 C4
    # row 6: SH-S01 -> R13
    # row 7: CD-S01 -> R24
    # row 8: 双店合计 =C6+C7
    # row 9: 会员复购流失 -> G11
    # row 10: 刚性退差 -> I11
    # row 11: 礼券净成本 -> L11
    # row 12: 和解预留 -> M11
    # row 13: 全局综合财务风险总敞口 =C8+C9+C10+C11+C12
    # row 14: 全局总敞口对应等级门槛 =IF(C13>=500000,...)
    ov_rows[1][2] = '=IF(OR(C14="I级（特别重大/红）",COUNTIF(\'子事件四维评分与定级\'!T3:T10,"I级（特别重大/红）")>0),"I级（特别重大/红）",IF(OR(C14="II级（重大/橙）",COUNTIF(\'子事件四维评分与定级\'!T3:T10,"II级（重大/橙）")>0),"II级（重大/橙）","III级（较大/黄）"))'
    ov_rows[10][2] = '=C8+C9+C10+C11+C12'
    ov_rows[11][2] = '=IF(C13>=500000,"I级（特别重大/红）",IF(C13>=250000,"II级（重大/橙）",IF(C14>=100000,"III级（较大/黄）","IV级（一般/蓝）")))'
    # 修复最后一行循环自引用 C14 -> C13:
    ov_rows[11][2] = '=IF(C13>=500000,"I级（特别重大/红）",IF(C13>=250000,"II级（重大/橙）",IF(C13>=100000,"III级（较大/黄）","IV级（一般/蓝）")))'

    for r in ov_rows:
        ws1.append(r)
    for r_i in range(6, 14):
        ws1.cell(r_i, 3).number_format = '#,##0.00'

    # 表2（子事件等级与优先级分布统计表）：行 16 标题, 行 17 表头, 行 18..21 四档分布, 行 22 合计
    ws1.append([])
    ws1.cell(row=16, column=1, value='8大子事件最终影响等级与响应优先级分布（COUNTIF / SUMIF 动态汇总）').font = openpyxl.styles.Font(bold=True, size=11)
    h1_2 = ['影响等级', '子事件数量', '对应子事件清单', '对应优先级', '该等级子事件总数(按优先级)', '对应总财务敞口(CNY)']
    ws1.append(h1_2)
    style_header(ws1, 17, len(h1_2))
    tier_ep_lists = {
        t: '、'.join(k for k in EP_IDS if ep_res[k]['final_tier'] == t) for t in TIER_NAMES
    }
    pr_list_map = [('I级（特别重大/红）', 'P0'), ('II级（重大/橙）', 'P1'), ('III级（较大/黄）', 'P2'), ('IV级（一般/蓝）', 'P3')]
    for idx, (t_name, p_code) in enumerate(pr_list_map):
        rr = 18 + idx
        ws1.append([
            t_name,
            f"=COUNTIF('子事件四维评分与定级'!T3:T10,A{rr})",
            tier_ep_lists[t_name],
            p_code,
            f"=COUNTIF('子事件四维评分与定级'!U3:U10,D{rr})",
            f"=SUMIF('子事件四维评分与定级'!T3:T10,A{rr},'子事件四维评分与定级'!V3:V10)"
        ])
    ws1.append(['合计', '=SUM(B18:B21)', 'EP-01~EP-08 共8个', 'P0~P3', '=SUM(E18:E21)', '=SUM(F18:F21)'])
    for r_i in range(18, 23):
        ws1.cell(r_i, 6).number_format = '#,##0.00'
    autowidth(ws1, [18, 36, 26, 26, 32, 22])
    wrap_all(ws1, 2)
    ws1.freeze_panes = 'A3'

    wb.save(os.path.join(DEL, '线下旗舰店与私域突发舆情影响等级评估报告.xlsx'))


# ============================================================
# 10. 导出 stats.json 并自检全部断言
# ============================================================
def build_stats(data):
    ep_res = data['ep_results']
    gs = data['global_summary']
    st_sum = data['store_summary']
    return dict(
        tid=TID,
        brand=BRAND,
        company=COMPANY,
        event_id=EVENT_ID,
        eval_time=EVAL_TIME,
        currency='CNY',
        promo_end=PROMO_END,
        coupon_drop_date=COUPON_DROP_DATE,
        conflict_start=CONFLICT_START,
        price_protect_days=PRICE_PROTECT_DAYS,
        voucher_redeem_rate=VOUCHER_REDEEM_RATE,
        store_summary=st_sum,
        global_summary=gs,
        sub_events={k: ep_res[k] for k in EP_IDS},
        priority_queue=data['rank_list'],
    )


def verify_deliverable_formulas():
    """回读交付物工作簿确认多 Sheet 与真实 Excel 公式数量及零异常。"""
    dlv_path = os.path.join(DEL, '线下旗舰店与私域突发舆情影响等级评估报告.xlsx')
    wb = openpyxl.load_workbook(dlv_path, data_only=False)
    assert len(wb.sheetnames) == 7, f'Expected 7 sheets, got {len(wb.sheetnames)}'
    formula_counts = {}
    for s in wb.sheetnames:
        ws = wb[s]
        cnt = 0
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith('='):
                    cnt += 1
        formula_counts[s] = cnt
    total_formulas = sum(formula_counts.values())
    assert total_formulas >= 100, f'Expected >= 100 formulas, got {total_formulas}'
    return formula_counts, total_formulas


def main():
    data = evaluate_all()
    generate_attachments(data)
    generate_deliverable(data)
    formula_counts, total_formulas = verify_deliverable_formulas()

    stats = build_stats(data)
    stats['deliverable_formula_counts'] = formula_counts
    stats['deliverable_total_formulas'] = total_formulas

    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')

    gs = stats['global_summary']
    print(f'[{TID}] generated 5 attachments + 1 deliverable (formulas={total_formulas}) + stats.json')
    print('Global:', gs['global_final_tier'], gs['global_priority'],
          f"total_exposure={gs['global_total_exposure']:.2f}",
          f"(store={gs['dual_store_loss_10d']:.2f}, churn={gs['member_churn_loss_12m']:.2f}, comp_net={gs['comp_net_total']:.2f})")
    for k in EP_IDS:
        r = stats['sub_events'][k]
        print(f"  {k} ({r['site']}): D=({r['d1']},{r['d2']},{r['d3']},{r['d4']}) total={r['total']} "
              f"band={r['band']} hard={r['hard']} -> {r['final_tier']} {r['final_pr']} rank={r['rank']} exp={r['total_ep_exposure']:.2f}")
    print('Queue:', stats['priority_queue'])


if __name__ == '__main__':
    main()
