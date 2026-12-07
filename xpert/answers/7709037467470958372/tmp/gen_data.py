#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037467470958372 设计直播互动机制（P2 meta_hit=false）
场景：棉朵BloomBaby 抖音日常品牌自播 4 小时场次（2025-11-27 18:00~22:00，240min）留存与拉新互动机制设计。
预算硬上限：¥18,000.00（纯 CNY）。覆盖 12 个 20 分钟节奏节点，涵盖初选方案审计、成本/CPF/ROI 精确复算、
Stage 1 违规淘汰降配改造（INT-D-07）与 Stage 2 预算约束下最优增配求解（INT-D-08）。
与同 s3 姊妹题 T7（7709037477777248036 双12高客单囤货与裂变冲榜，预算¥65,000，防破18%毛利底线）严格区分。
产出：attachments 5 份 + deliverables 1 份（6 sheet 可审计台账）+ tmp/stats.json。
"""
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

TID = '7709037467470958372'
ANCHOR_DATE = '2025-11-27'
SESSION_WINDOW = '18:00~22:00（4小时/240分钟）'
HIST_WINDOW = '2025-10-28~2025-11-26（近30场抖音日常自播）'
BUDGET_CAP = 18000.00
BOT_RATE_LIMIT = 0.30
NODE_CPF_LIMIT = 15.00
AVG_CPF_TARGET = 9.00
SESSION_ROI_TARGET = 3.50

# ============================================================
# 1. 物料与体验装采购报价明细（附件02 Sheet 2 原始输入）
# ============================================================
MATERIALS = [
    dict(mat='MAT-01', name='抖音无门槛抖币现金红包', buy_price=8.00, pack_fee=0.00, user_pay=0.00,
         play='PLAY-01', note='平台现金红包直接发放，无实物成本与用户门槛抵扣'),
    dict(mat='MAT-02', name='无门槛大额正装育儿大礼包', buy_price=60.00, pack_fee=5.00, user_pay=0.00,
         play='PLAY-02', note='含正装棉柔巾+洗护礼盒+打包寄送成本'),
    dict(mat='MAT-04', name='高客单全额免单大礼包（含辅食/调奶正装）', buy_price=240.00, pack_fee=10.00, user_pay=0.00,
         play='PLAY-04', note='全额补贴正装礼盒+顺丰发运费用'),
    dict(mat='MAT-06', name='0.01元新粉首单体验装（湿巾20抽+纸尿裤3片）', buy_price=4.51, pack_fee=1.50, user_pay=0.01,
         play='PLAY-06', note='采购4.51+分拣履约1.50-买家实付0.01=净补贴6.00元/份'),
    dict(mat='MAT-07', name='母婴育儿知识抢答护理正装体验礼', buy_price=22.00, pack_fee=3.00, user_pay=0.00,
         play='PLAY-07', note='含护臀膏中样+婴儿柔肤洗护体验套+防撞打包'),
    dict(mat='MAT-09', name='晒单翻牌喂养实用小样礼（防胀气奶嘴+储奶袋）', buy_price=13.00, pack_fee=2.00, user_pay=0.00,
         play='PLAY-09', note='评论区核验订单后随单或独立寄出'),
    dict(mat='MAT-10', name='限粉停留2分钟洗护便携试用盒', buy_price=8.50, pack_fee=1.50, user_pay=0.00,
         play='PLAY-10', note='小额高频互动试用盒，控制单份采购+打包在10元以内'),
    dict(mat='MAT-11', name='精准整点锁单限额免单返现池', buy_price=125.00, pack_fee=0.00, user_pay=0.00,
         play='PLAY-11', note='单份最高限额补贴125元，中奖者须锁单实付并点亮灯牌后返现'),
]
MAT_MAP = {m['mat']: m for m in MATERIALS}


def mat_net_cost(mat_code):
    if mat_code == '无':
        return 0.0
    m = MAT_MAP[mat_code]
    return round(m['buy_price'] + m['pack_fee'] - m['user_pay'], 2)


# ============================================================
# 2. 候选互动玩法库（附件02 Sheet 1 + 附件03 历史复盘参数）
# ============================================================
PLAYS = [
    # 高风险违规玩法（初选方案踩坑节点）
    dict(code='PLAY-01', name='无门槛现金红包(抖币红包)', cat='高风险低效型',
         gate='无关注要求、无停留要求，弹窗即抢', mat='MAT-01', face_val=0.0,
         r_reach=0.30, leverage=1.0, stay_sec=15, step_q=0, max_expand=0, allowed='禁用(高白嫖)',
         hist_runs=18, r_bot=0.60, r_redeem=0.00, r_fan=0.10, r_conv=0.05, aov_coef=1.00,
         risk_level='极高风险'),
    dict(code='PLAY-02', name='无门槛大额口令福袋', cat='高风险低效型',
         gate='发送口令即参与，未设关注与停留硬约束', mat='MAT-02', face_val=0.0,
         r_reach=0.30, leverage=25.0, stay_sec=40, step_q=0, max_expand=0, allowed='禁用(高白嫖)',
         hist_runs=15, r_bot=0.50, r_redeem=0.00, r_fan=0.20, r_conv=0.04, aov_coef=1.00,
         risk_level='高风险'),
    dict(code='PLAY-03', name='无门槛通用立减券(满0.01减20)', cat='高风险低效型',
         gate='无关注、无最低消费门槛，可直接抵扣低价单品', mat='无', face_val=20.0,
         r_reach=0.30, leverage=1.0, stay_sec=20, step_q=0, max_expand=0, allowed='禁用(高套利)',
         hist_runs=12, r_bot=0.50, r_redeem=0.60, r_fan=0.20, r_conv=0.20, aov_coef=0.25,
         risk_level='极高风险'),
    dict(code='PLAY-04', name='超额整点抽免单(全额高价礼包)', cat='高风险低效型',
         gate='整点在线发送口令即可参与，无灯牌无锁单门槛', mat='MAT-04', face_val=0.0,
         r_reach=0.25, leverage=50.0, stay_sec=50, step_q=0, max_expand=0, allowed='禁用(超CPF/白嫖)',
         hist_runs=14, r_bot=0.40, r_redeem=0.00, r_fan=0.25, r_conv=0.05, aov_coef=1.00,
         risk_level='高风险'),

    # 合规高效玩法（防白嫖门槛改造后）
    dict(code='PLAY-05A', name='加粉丝团+停留3分钟领满139减15券', cat='留存门槛券型',
         gate='须加入粉丝团且本场停留≥3分钟，单ID限1张，满139可用', mat='无', face_val=15.0,
         r_reach=0.25, leverage=1.0, stay_sec=180, step_q=100, max_expand=1, allowed='允许',
         hist_runs=36, r_bot=0.10, r_redeem=0.25, r_fan=0.50, r_conv=0.30, aov_coef=1.00,
         risk_level='低风险'),
    dict(code='PLAY-05B', name='加粉丝团+停留3分钟领满199减25券', cat='留存门槛券型',
         gate='须加入粉丝团且本场停留≥3分钟，单ID限1张，满199可用', mat='无', face_val=25.0,
         r_reach=0.25, leverage=1.0, stay_sec=180, step_q=100, max_expand=1, allowed='允许',
         hist_runs=30, r_bot=0.10, r_redeem=0.24, r_fan=0.50, r_conv=0.30, aov_coef=1.00,
         risk_level='低风险'),
    dict(code='PLAY-05C', name='加粉丝团+停留3分钟领满179减20券', cat='留存门槛券型',
         gate='须加入粉丝团且本场停留≥3分钟，单ID限1张，满179可用', mat='无', face_val=20.0,
         r_reach=0.25, leverage=1.0, stay_sec=180, step_q=100, max_expand=1, allowed='允许',
         hist_runs=28, r_bot=0.10, r_redeem=0.25, r_fan=0.50, r_conv=0.30, aov_coef=1.00,
         risk_level='低风险'),
    dict(code='PLAY-06', name='0.01元新粉首单体验装', cat='新粉首单钩子型',
         gate='须关注账号+抖音新粉首单资质校验，近30天限领1份', mat='MAT-06', face_val=0.0,
         r_reach=0.25, leverage=1.0, stay_sec=90, step_q=100, max_expand=1, allowed='允许',
         hist_runs=42, r_bot=0.10, r_redeem=0.00, r_fan=0.80, r_conv=0.20, aov_coef=1.00,
         risk_level='低风险'),
    dict(code='PLAY-07', name='母婴育儿知识抢答抽奖', cat='内容互动留存型',
         gate='回答育儿护理问题并须关注+停留≥3分钟参与开奖', mat='MAT-07', face_val=0.0,
         r_reach=0.25, leverage=20.0, stay_sec=150, step_q=10, max_expand=1, allowed='允许',
         hist_runs=26, r_bot=0.05, r_redeem=0.00, r_fan=0.20, r_conv=0.10, aov_coef=1.00,
         risk_level='极低风险'),
    dict(code='PLAY-08', name='粉丝灯牌专属满229减25券', cat='灯牌复购促单型',
         gate='须点亮1级及以上粉丝灯牌领取，满229元可用', mat='无', face_val=25.0,
         r_reach=0.25, leverage=1.0, stay_sec=120, step_q=100, max_expand=1, allowed='允许',
         hist_runs=34, r_bot=0.05, r_redeem=0.20, r_fan=0.40, r_conv=0.20, aov_coef=1.00,
         risk_level='极低风险'),
    dict(code='PLAY-09', name='评论区晒单翻牌礼', cat='口碑晒单信任型',
         gate='须在评论区晒近30天订单尾号或真实育儿体验，中控人工翻牌', mat='MAT-09', face_val=0.0,
         r_reach=0.25, leverage=10.0, stay_sec=120, step_q=20, max_expand=1, allowed='允许',
         hist_runs=24, r_bot=0.05, r_redeem=0.00, r_fan=0.20, r_conv=0.10, aov_coef=1.00,
         risk_level='极低风险'),
    dict(code='PLAY-10', name='限粉停留2分钟小额口令福袋', cat='合规福袋蓄水型',
         gate='须先关注+在线停留≥2分钟+7天内限中奖1次', mat='MAT-10', face_val=0.0,
         r_reach=0.25, leverage=5.0, stay_sec=120, step_q=20, max_expand=1, allowed='允许',
         hist_runs=32, r_bot=0.10, r_redeem=0.00, r_fan=0.30, r_conv=0.10, aov_coef=1.00,
         risk_level='低风险'),
    dict(code='PLAY-11', name='精准整点锁单限额免单(上限125元)', cat='峰值脉冲促单型',
         gate='仅限19:00~21:00黄金峰值使用，须灯牌+当场锁单实付后抽奖返现', mat='MAT-11', face_val=0.0,
         r_reach=0.25, leverage=50.0, stay_sec=160, step_q=0, max_expand=0, allowed='允许(限黄金峰值≤8份)',
         hist_runs=20, r_bot=0.10, r_redeem=0.00, r_fan=0.25, r_conv=0.05, aov_coef=1.00,
         risk_level='低风险'),
    dict(code='PLAY-12', name='加粉+分享直播间领满99减10券', cat='裂变拉新门槛券型',
         gate='须关注+分享直播间至微信/好友，单ID限1张，满99可用', mat='无', face_val=10.0,
         r_reach=0.25, leverage=1.0, stay_sec=100, step_q=100, max_expand=1, allowed='允许',
         hist_runs=29, r_bot=0.10, r_redeem=0.25, r_fan=0.50, r_conv=0.30, aov_coef=1.00,
         risk_level='低风险'),
    dict(code='PLAY-13', name='尾段晚安满119减10复购券', cat='尾段收口促单型',
         gate='须关注账号+停留≥2分钟领取，满119可用，当晚24点前有效', mat='无', face_val=10.0,
         r_reach=0.25, leverage=1.0, stay_sec=110, step_q=100, max_expand=1, allowed='允许',
         hist_runs=25, r_bot=0.10, r_redeem=0.25, r_fan=0.30, r_conv=0.30, aov_coef=1.00,
         risk_level='低风险'),
]
PLAY_MAP = {p['code']: p for p in PLAYS}

# Stage 1 违规节点唯一标准替代映射（附件02 Sheet 3 + INT-D-07）
STAGE1_REPLACE_MAP = [
    dict(bad_play='PLAY-01', phase='开播蓄水期', action='淘汰替换', new_play='PLAY-06',
         new_qg=250, new_qc=0, reason='无门槛现金红包白嫖60%/CPF ¥200，替换为0.01元新粉体验装250份锁新粉资质'),
    dict(bad_play='PLAY-02', phase='开播蓄水期', action='淘汰替换', new_play='PLAY-10',
         new_qg=100, new_qc=0, reason='大额口令福袋白嫖50%/CPF ¥26，替换为限粉停留2分钟小额口令福袋100份'),
    dict(bad_play='PLAY-03', phase='晚间黄金高峰', action='淘汰替换', new_play='PLAY-05B',
         new_qg=0, new_qc=400, reason='无门槛通用券白嫖50%/套利烧钱¥4200，替换为加粉丝团+停留3分钟满199减25券400张'),
    dict(bad_play='PLAY-04', phase='晚间黄金高峰', action='降配改造', new_play='PLAY-11',
         new_qg=8, new_qc=0, reason='全额免单12份CPF ¥33.33且白嫖40%，降配为精准锁单限额免单8份(上限¥125/份)'),
    dict(bad_play='PLAY-04', phase='尾段收口蓄留', action='淘汰替换', new_play='PLAY-05C',
         new_qg=0, new_qc=300, reason='尾段高额免单违反INT-D-07且CPF ¥33.33，替换为加粉丝团+停留3分钟满179减20券300张'),
]

# 历史羊毛党异常风控样本（附件03 Sheet 2，15条真实风控抽样流水）
BOT_SAMPLES = [
    ['RS-01', '2025-11-24 18:12', 'PLAY-01 无门槛现金红包', 'UID-891042', '未关注账号/停留4秒即抢包离场', '104.22.*.*(同段聚集18号)', '羊毛机刷抢包'],
    ['RS-02', '2025-11-24 18:13', 'PLAY-01 无门槛现金红包', 'UID-891079', '未关注账号/停留3秒离场/近30天0成交', '104.22.*.*(同段聚集18号)', '羊毛机刷抢包'],
    ['RS-03', '2025-11-24 18:51', 'PLAY-02 无门槛大额福袋', 'UID-672310', '发口令后秒切后台/开奖未中即退出', '39.18.*.*(多号同设备)', '职业福袋号'],
    ['RS-04', '2025-11-24 18:52', 'PLAY-02 无门槛大额福袋', 'UID-672355', '中奖后转手挂二手平台/无正装复购', '39.18.*.*(多号同设备)', '职业福袋号'],
    ['RS-05', '2025-11-25 19:31', 'PLAY-03 无门槛通用立减券', 'UID-440912', '领20元通用券买20.1元棉签凑单套利', '112.64.*.*(批量领券脚本)', '无门槛套利党'],
    ['RS-06', '2025-11-25 19:32', 'PLAY-03 无门槛通用立减券', 'UID-440938', '领券未关注/实付0.1元低毛利配件单', '112.64.*.*(批量领券脚本)', '无门槛套利党'],
    ['RS-07', '2025-11-25 19:50', 'PLAY-04 超额整点抽免单', 'UID-518204', '仅整点前1分钟涌入抢免单/无下单记录', '223.72.*.*(抢包外挂)', '整点白嫖号'],
    ['RS-08', '2025-11-25 21:31', 'PLAY-04 超额整点抽免单', 'UID-518269', '尾段卡点抽免单后立刻取关退群', '223.72.*.*(抢包外挂)', '整点白嫖号'],
    ['RS-09', '2025-11-26 18:33', 'PLAY-05A 加粉+停留3分满减券', 'UID-339812', '加粉丝团+停留5分20秒后正常购纸尿裤', '正常家宽IP(杭州)', '真实有效宝妈'],
    ['RS-10', '2025-11-26 19:14', 'PLAY-07 育儿知识抢答抽奖', 'UID-215640', '准确答对新生儿护臀问题并下单洗护组', '正常家宽IP(成都)', '真实有效宝妈'],
    ['RS-11', '2025-11-26 20:11', 'PLAY-08 粉丝灯牌满229减25券', 'UID-180492', '2级灯牌老粉叠加购床品4件套269元', '正常家宽IP(南京)', '高净值复购老粉'],
    ['RS-12', '2025-11-26 20:32', 'PLAY-06 0.01元新粉体验装', 'UID-952014', '首次关注并实付0.01元，3天后复购睡袋', '正常4G移动IP(苏州)', '有效转化新粉'],
    ['RS-13', '2025-11-26 20:52', 'PLAY-12 加粉+分享领满99减10', 'UID-774519', '分享至母婴群带来2名新进直播间买家', '正常家宽IP(武汉)', '裂变拉新有效用户'],
    ['RS-14', '2025-11-26 21:13', 'PLAY-09 评论区晒单翻牌礼', 'UID-204118', '评论区真实晒出积木拼搭图后加购礼盒', '正常家宽IP(宁波)', '口碑转化老粉'],
    ['RS-15', '2025-11-26 21:51', 'PLAY-13 尾段晚安满119减10券', 'UID-612095', '尾段停留4分钟领券购入晚安连体衣组合', '正常家宽IP(广州)', '尾段有效成交'],
]

# ============================================================
# 3. 12 个分时段节点、主推关联品与初选草稿（附件01 + 附件04）
# ============================================================
SLOTS = [
    dict(nid='N01', window='18:00~18:20', trigger='18:10', phase='开播蓄水期',
         online_base=180, uv_base=2400, stay_base=42,
         sku='FW-80-10P', sku_name='婴儿湿巾80抽×10包家庭装', sku_cat='消耗品',
         price=109.00, net_margin=0.48, plat_rate=0.05, ship_fee=5.50, stock_avail=680,
         init_play='PLAY-01', init_qg=200, init_qc=0, init_gate='无门槛直接弹抖币红包',
         init_note='开播拉人气初设现金红包',
         control_action='挂0.01元新粉首单体验装小黄车1号链接，播报新粉关注领福利规则'),
    dict(nid='N02', window='18:20~18:40', trigger='18:30', phase='开播蓄水期',
         online_base=240, uv_base=3200, stay_base=46,
         sku='NB-DB01', sku_name='纸尿裤日用NB箱装', sku_cat='消耗品',
         price=159.00, net_margin=0.44, plat_rate=0.05, ship_fee=6.50, stock_avail=540,
         init_play='PLAY-05A', init_qg=0, init_qc=400, init_gate='加粉丝团+停留3分钟，满139减15',
         init_note='承接开播新粉留存转化',
         control_action='中控推送满139减15粉丝团倒计时3分钟领券弹窗，主播讲解透气芯体'),
    dict(nid='N03', window='18:40~19:00', trigger='18:50', phase='开播蓄水期',
         online_base=290, uv_base=3600, stay_base=50,
         sku='BF-150-2P', sku_name='防胀气奶瓶150ml双支礼盒', sku_cat='喂养',
         price=128.00, net_margin=0.50, plat_rate=0.05, ship_fee=5.00, stock_avail=420,
         init_play='PLAY-02', init_qg=40, init_qc=0, init_gate='发口令即可抽奖（未限粉丝停留）',
         init_note='19点黄金档前冲在线',
         control_action='开启关注+停留2分钟小额洗护试用福袋倒计时，预热19点黄金专场'),
    dict(nid='N04', window='19:00~19:20', trigger='19:10', phase='晚间黄金高峰',
         online_base=410, uv_base=4800, stay_base=56,
         sku='CM-50-SET', sku_name='护臀膏50ml+洗发沐浴组合', sku_cat='洗护',
         price=118.00, net_margin=0.50, plat_rate=0.05, ship_fee=5.00, stock_avail=490,
         init_play='PLAY-07', init_qg=40, init_qc=0, init_gate='育儿护理问答+关注停留3分钟',
         init_note='黄金起步段强互动内容拉停留',
         control_action='主播提问新生儿红屁屁护理要点，中控核验关注时长并抽取护理礼盒'),
    dict(nid='N05', window='19:20~19:40', trigger='19:30', phase='晚间黄金高峰',
         online_base=480, uv_base=5600, stay_base=58,
         sku='NB-Pull-2B', sku_name='拉拉裤NB两箱囤货日常装', sku_cat='消耗品',
         price=219.00, net_margin=0.43, plat_rate=0.05, ship_fee=8.00, stock_avail=610,
         init_play='PLAY-03', init_qg=0, init_qc=350, init_gate='无门槛满0.01减20通用券',
         init_note='原计划用大面额通用券强拉转化',
         control_action='中控上架加粉丝团+停留3分钟满199减25专属券，主推拉拉裤两箱装'),
    dict(nid='N06', window='19:40~20:00', trigger='19:50', phase='晚间黄金高峰',
         online_base=560, uv_base=6400, stay_base=62,
         sku='FM-02', sku_name='辅食料理机日常旗舰版', sku_cat='喂养',
         price=399.00, net_margin=0.48, plat_rate=0.05, ship_fee=10.00, stock_avail=310,
         init_play='PLAY-04', init_qg=12, init_qc=0, init_gate='在线发送口令抽12份全额免单',
         init_note='20点峰值前冲顶免单活动',
         control_action='20点整点前锁定灯牌+当场下单实付用户抽8名限额125元免单返现'),
    dict(nid='N07', window='20:00~20:20', trigger='20:10', phase='晚间黄金高峰',
         online_base=520, uv_base=6000, stay_base=65,
         sku='BS-4P', sku_name='全棉婴儿床品4件套', sku_cat='家居',
         price=269.00, net_margin=0.49, plat_rate=0.05, ship_fee=8.50, stock_avail=360,
         init_play='PLAY-08', init_qg=0, init_qc=400, init_gate='1级及以上粉丝灯牌专享满229减25',
         init_note='高毛利床品老粉灯牌转化',
         control_action='弹窗推送灯牌专享满229减25券，引导未亮牌用户1抖币加团立减'),
    dict(nid='N08', window='20:20~20:40', trigger='20:30', phase='晚间黄金高峰',
         online_base=450, uv_base=5200, stay_base=60,
         sku='SW-01', sku_name='防惊跳睡袋四季恒温款', sku_cat='家居',
         price=198.00, net_margin=0.48, plat_rate=0.05, ship_fee=6.50, stock_avail=430,
         init_play='PLAY-06', init_qg=200, init_qc=0, init_gate='关注+新粉首单0.01元体验装',
         init_note='晚间二次新粉高峰截留转化',
         control_action='释放0.01元体验装二次加量包300份，主播配合睡袋面料演示引导转粉'),
    dict(nid='N09', window='20:40~21:00', trigger='20:50', phase='晚间黄金高峰',
         online_base=410, uv_base=4800, stay_base=56,
         sku='SC-MP-SET', sku_name='吸管杯250ml+隔尿床笠组合', sku_cat='喂养',
         price=149.00, net_margin=0.50, plat_rate=0.05, ship_fee=5.50, stock_avail=520,
         init_play='PLAY-12', init_qg=0, init_qc=400, init_gate='关注+分享直播间领满99减10',
         init_note='黄金尾声分享裂变扩自然流',
         control_action='引导老粉分享给新手宝妈群领满99减10券，增配至500张放大裂变'),
    dict(nid='N10', window='21:00~21:20', trigger='21:10', phase='尾段收口蓄留',
         online_base=340, uv_base=4000, stay_base=52,
         sku='TK-100', sku_name='早教益智积木100pcs礼盒', sku_cat='玩具',
         price=168.00, net_margin=0.47, plat_rate=0.05, ship_fee=7.00, stock_avail=380,
         init_play='PLAY-09', init_qg=60, init_qc=0, init_gate='评论区晒订单/育儿心得翻牌抽奖',
         init_note='尾段以真实用户口碑破犹豫',
         control_action='主播点名朗读评论区真实晒单并发放80份喂养小样礼，稳住21点停留'),
    dict(nid='N11', window='21:20~21:40', trigger='21:30', phase='尾段收口蓄留',
         online_base=300, uv_base=3600, stay_base=48,
         sku='PT-03', sku_name='恒温调奶水壶1.5L智能款', sku_cat='喂养',
         price=229.00, net_margin=0.48, plat_rate=0.05, ship_fee=7.50, stock_avail=340,
         init_play='PLAY-04', init_qg=6, init_qc=0, init_gate='尾段抽6份全额免单（未设锁单门槛）',
         init_note='原计划尾段继续用高额免单强拉在线',
         control_action='改设加粉丝团+停留3分钟领满179减20尾场承接券300张，高效收割意向单'),
    dict(nid='N12', window='21:40~22:00', trigger='21:50', phase='尾段收口蓄留',
         online_base=220, uv_base=2800, stay_base=44,
         sku='CM-BF-SET', sku_name='加厚连体睡衣NB+奶瓶250ml晚安组', sku_cat='服饰',
         price=149.00, net_margin=0.46, plat_rate=0.05, ship_fee=6.00, stock_avail=390,
         init_play='PLAY-13', init_qg=0, init_qc=400, init_gate='关注+停留2分钟领满119减10晚安券',
         init_note='关播前限时复购闭环',
         control_action='主播倒计时10分钟关播催付晚安券，预告明日18点直播主题'),
]
SLOT_MAP = {s['nid']: s for s in SLOTS}


# ============================================================
# 4. 统一指标复算引擎（严格遵循 INT-D-01 ~ INT-D-06）
# ============================================================
def eval_node(slot, play_code, qg, qc):
    p = PLAY_MAP[play_code]
    vk = slot['uv_base']
    unit_gift_cost = mat_net_cost(p['mat'])
    gift_cost = round(qg * unit_gift_cost, 2)
    cpn_cost = round(qc * p['r_redeem'] * p['face_val'], 2)
    total_cost = round(gift_cost + cpn_cost, 2)

    q_total = qg + qc
    reach_cap = round(vk * p['r_reach'])
    n_part = min(reach_cap, round(q_total * p['leverage']))
    n_eff_f = n_part * (1.0 - p['r_bot'])
    fans_f = round(n_eff_f) * p['r_fan']
    orders_f = round(n_eff_f) * p['r_conv']
    # 保证全部中间整数口径严丝合缝，无 0.5 舍入歧义
    assert abs(n_eff_f - round(n_eff_f)) < 1e-9, (slot['nid'], play_code, n_eff_f)
    assert abs(fans_f - round(fans_f)) < 1e-9, (slot['nid'], play_code, fans_f)
    assert abs(orders_f - round(orders_f)) < 1e-9, (slot['nid'], play_code, orders_f)

    n_eff = round(n_eff_f)
    n_bot = n_part - n_eff
    new_fans = round(fans_f)
    orders = round(orders_f)
    cpf = round(total_cost / new_fans, 2) if new_fans > 0 else 9999.00

    stay_lift = round(n_eff * p['stay_sec'] / vk, 2)
    stay_after = round(slot['stay_base'] + stay_lift, 2)

    gmv = round(orders * slot['price'] * p['aov_coef'], 2)
    gp = round(gmv * slot['net_margin'], 2)
    net_gp = round(gp - total_cost, 2)
    roi = round(gp / total_cost, 2) if total_cost > 0 else 0.0
    gmv_roi = round(gmv / total_cost, 2) if total_cost > 0 else 0.0

    # 合规审计（INT-D-04 / INT-D-05 / INT-D-07）
    violations = []
    if p['allowed'].startswith('禁用'):
        violations.append('INT-D-04禁投高风险玩法')
    if p['r_bot'] > BOT_RATE_LIMIT:
        violations.append(f'INT-D-04白嫖率{p["r_bot"]*100:.0f}%>30%')
    if cpf > NODE_CPF_LIMIT:
        violations.append(f'INT-D-05单粉CPF¥{cpf:.2f}>¥15')
    if slot['phase'] == '尾段收口蓄留' and play_code in ('PLAY-04', 'PLAY-11'):
        violations.append('INT-D-07禁尾段投放免单')

    return dict(
        nid=slot['nid'], window=slot['window'], phase=slot['phase'],
        play_code=play_code, play_name=p['name'], play_cat=p['cat'],
        qg=qg, qc=qc, unit_gift_cost=unit_gift_cost, face_val=p['face_val'],
        r_redeem=p['r_redeem'], gift_cost=gift_cost, cpn_cost=cpn_cost, total_cost=total_cost,
        uv_base=vk, reach_cap=reach_cap, n_part=n_part, n_bot=n_bot, n_eff=n_eff,
        r_bot=p['r_bot'], r_fan=p['r_fan'], new_fans=new_fans, cpf=cpf,
        stay_base=slot['stay_base'], stay_lift=stay_lift, stay_after=stay_after,
        r_conv=p['r_conv'], orders=orders, aov=round(slot['price'] * p['aov_coef'], 2),
        gmv=gmv, net_margin=slot['net_margin'], gp=gp, net_gp=net_gp, roi=roi, gmv_roi=gmv_roi,
        violations=violations, compliant=(len(violations) == 0),
        sku=slot['sku'], sku_name=slot['sku_name'],
    )


def summarize(node_results):
    tot_cost = round(sum(r['total_cost'] for r in node_results), 2)
    tot_gift_cost = round(sum(r['gift_cost'] for r in node_results), 2)
    tot_cpn_cost = round(sum(r['cpn_cost'] for r in node_results), 2)
    tot_part = sum(r['n_part'] for r in node_results)
    tot_bot = sum(r['n_bot'] for r in node_results)
    tot_eff = sum(r['n_eff'] for r in node_results)
    tot_fans = sum(r['new_fans'] for r in node_results)
    tot_orders = sum(r['orders'] for r in node_results)
    tot_gmv = round(sum(r['gmv'] for r in node_results), 2)
    tot_gp = round(sum(r['gp'] for r in node_results), 2)
    tot_net_gp = round(tot_gp - tot_cost, 2)
    avg_cpf = round(tot_cost / tot_fans, 2) if tot_fans else 0.0
    overall_roi = round(tot_gp / tot_cost, 2) if tot_cost else 0.0
    overall_gmv_roi = round(tot_gmv / tot_cost, 2) if tot_cost else 0.0

    tot_uv = sum(r['uv_base'] for r in node_results)
    avg_stay_base = round(sum(r['uv_base'] * r['stay_base'] for r in node_results) / tot_uv, 2)
    avg_stay_after = round(sum(r['uv_base'] * r['stay_after'] for r in node_results) / tot_uv, 2)
    stay_lift_avg = round(avg_stay_after - avg_stay_base, 2)

    bad_nodes = [r['nid'] for r in node_results if not r['compliant']]
    max_cpf = max(r['cpf'] for r in node_results)
    max_bot = max(r['r_bot'] for r in node_results)
    return dict(
        total_cost=tot_cost, gift_cost=tot_gift_cost, cpn_cost=tot_cpn_cost,
        budget_cap=BUDGET_CAP, budget_diff=round(tot_cost - BUDGET_CAP, 2),
        budget_util_pct=round(tot_cost / BUDGET_CAP * 100, 2),
        total_uv=tot_uv, total_part=tot_part, total_bot=tot_bot, total_eff=tot_eff,
        bot_share_pct=round(tot_bot / tot_part * 100, 2),
        total_fans=tot_fans, avg_cpf=avg_cpf, max_node_cpf=max_cpf, max_node_bot_pct=round(max_bot * 100, 1),
        avg_stay_base=avg_stay_base, avg_stay_after=avg_stay_after, stay_lift_avg=stay_lift_avg,
        stay_lift_pct=round(stay_lift_avg / avg_stay_base * 100, 2),
        total_orders=tot_orders, total_gmv=tot_gmv, total_gp=tot_gp, net_gp_contrib=tot_net_gp,
        overall_roi=overall_roi, overall_gmv_roi=overall_gmv_roi,
        bad_nodes=bad_nodes, bad_count=len(bad_nodes),
    )


def check_phase_and_adjacent(node_results):
    codes = [r['play_code'] for r in node_results]
    for i in range(len(codes) - 1):
        assert codes[i] != codes[i + 1], f'相邻节点连排重复: {node_results[i]["nid"]}={codes[i]}'
    p1 = set(codes[:3])
    p2 = set(codes[3:9])
    p3 = set(codes[9:])
    assert 'PLAY-06' in p1 and ('PLAY-05A' in p1 or 'PLAY-05B' in p1 or 'PLAY-05C' in p1) and 'PLAY-10' in p1
    assert 'PLAY-07' in p2 and 'PLAY-08' in p2 and ('PLAY-05B' in p2 or 'PLAY-05A' in p2)
    assert sum(1 for c in codes[3:9] if c == 'PLAY-11') <= 1
    assert 'PLAY-09' in p3 and 'PLAY-05C' in p3 and 'PLAY-11' not in p3 and 'PLAY-04' not in p3


# ============================================================
# 5. 执行三阶段求解：初选审计 -> Stage 1 改造 -> Stage 2 最优增配
# ============================================================
INIT_RESULTS = [eval_node(s, s['init_play'], s['init_qg'], s['init_qc']) for s in SLOTS]
INIT_SUMMARY = summarize(INIT_RESULTS)
assert INIT_SUMMARY['total_cost'] == 21500.00, f"初选总成本={INIT_SUMMARY['total_cost']}"

# Stage 1：按 STAGE1_REPLACE_MAP 执行合规替换与降配
REPLACE_BY_PLAY_PHASE = {(m['bad_play'], m['phase']): m for m in STAGE1_REPLACE_MAP}
STAGE1_CONFIG = []
STAGE1_ACTIONS = []
for s, ir in zip(SLOTS, INIT_RESULTS):
    if ir['compliant']:
        STAGE1_CONFIG.append((s['init_play'], s['init_qg'], s['init_qc']))
        STAGE1_ACTIONS.append(dict(nid=s['nid'], action='合规保留', reason='白嫖率/CPF/ROI及阶段规则均达标'))
    else:
        m = REPLACE_BY_PLAY_PHASE[(s['init_play'], s['phase'])]
        STAGE1_CONFIG.append((m['new_play'], m['new_qg'], m['new_qc']))
        STAGE1_ACTIONS.append(dict(nid=s['nid'], action=m['action'], reason=m['reason']))

STAGE1_RESULTS = [eval_node(s, pc, qg, qc) for s, (pc, qg, qc) in zip(SLOTS, STAGE1_CONFIG)]
STAGE1_SUMMARY = summarize(STAGE1_RESULTS)
check_phase_and_adjacent(STAGE1_RESULTS)
assert all(r['compliant'] for r in STAGE1_RESULTS)
assert STAGE1_SUMMARY['total_cost'] == 16000.00, f"Stage1成本={STAGE1_SUMMARY['total_cost']}"

# Stage 2：构造全部合法候选增配包（INT-D-08）并双重验证（0-1背包全局最优 == 边际CPF升序贪心）
REM_BUDGET = round(BUDGET_CAP - STAGE1_SUMMARY['total_cost'], 2)
CANDIDATE_PACKS = []
for idx, (s, (pc, qg, qc), r0) in enumerate(zip(SLOTS, STAGE1_CONFIG, STAGE1_RESULTS)):
    p = PLAY_MAP[pc]
    if p['step_q'] <= 0 or p['max_expand'] <= 0:
        continue
    nqg = qg + (p['step_q'] if qg > 0 else 0)
    nqc = qc + (p['step_q'] if qc > 0 else 0)
    # 校验触达上限约束
    if round((nqg + nqc) * p['leverage']) > r0['reach_cap']:
        continue
    r1 = eval_node(s, pc, nqg, nqc)
    dc = round(r1['total_cost'] - r0['total_cost'], 2)
    df = r1['new_fans'] - r0['new_fans']
    dgp = round(r1['gp'] - r0['gp'], 2)
    mcpf = round(dc / df, 2)
    mroi = round(dgp / dc, 2)
    CANDIDATE_PACKS.append(dict(
        idx=idx, nid=s['nid'], play_code=pc, play_name=p['name'],
        base_q=qg + qc, step_q=p['step_q'], new_q=nqg + nqc,
        nqg=nqg, nqc=nqc, base_part=r0['n_part'], new_part=r1['n_part'], reach_cap=r0['reach_cap'],
        d_cost=dc, d_fans=df, m_cpf=mcpf, d_gp=dgp, m_roi=mroi,
    ))

# 按边际 CPF 升序、同边际 CPF 按边际毛利 ROI 降序排列（贪心规则顺序）
SORTED_PACKS = sorted(CANDIDATE_PACKS, key=lambda x: (x['m_cpf'], -x['m_roi']))
for rank, pk in enumerate(SORTED_PACKS, 1):
    pk['greedy_rank'] = rank

greedy_selected = []
acc_cost = 0.0
for pk in SORTED_PACKS:
    if round(acc_cost + pk['d_cost'], 2) <= REM_BUDGET:
        greedy_selected.append(pk['nid'])
        acc_cost = round(acc_cost + pk['d_cost'], 2)

# 枚举全空间验证 0-1 背包全局最优解（最大净增粉丝，次目标最大关联毛利，第三目标更低成本）
all_subsets = []
m_n = len(CANDIDATE_PACKS)
for mask in range(1 << m_n):
    tc = round(sum(CANDIDATE_PACKS[i]['d_cost'] for i in range(m_n) if mask & (1 << i)), 2)
    if tc <= REM_BUDGET:
        tf = sum(CANDIDATE_PACKS[i]['d_fans'] for i in range(m_n) if mask & (1 << i))
        tgp = round(sum(CANDIDATE_PACKS[i]['d_gp'] for i in range(m_n) if mask & (1 << i)), 2)
        nids = [CANDIDATE_PACKS[i]['nid'] for i in range(m_n) if mask & (1 << i)]
        all_subsets.append((tf, tgp, -tc, nids))
all_subsets.sort(reverse=True)
opt_fans, opt_gp, neg_opt_cost, opt_nids = all_subsets[0]
assert set(opt_nids) == set(greedy_selected), f'Greedy {greedy_selected} != Knapsack {opt_nids}'
assert all_subsets[0][:2] > all_subsets[1][:2], '全局最优解必须严格唯一'

OPT_SET = set(opt_nids)
for pk in CANDIDATE_PACKS:
    pk['selected'] = '是' if pk['nid'] in OPT_SET else '否'

# 构造终选 12 节点方案
FINAL_CONFIG = []
FINAL_ACTIONS = []
PACK_BY_NID = {pk['nid']: pk for pk in CANDIDATE_PACKS}
for s, (pc, qg, qc), act in zip(SLOTS, STAGE1_CONFIG, STAGE1_ACTIONS):
    if s['nid'] in OPT_SET:
        pk = PACK_BY_NID[s['nid']]
        FINAL_CONFIG.append((pc, pk['nqg'], pk['nqc']))
        tag = f"{act['action']}+Stage2增配({pk['base_q']}→{pk['new_q']})"
        FINAL_ACTIONS.append(dict(nid=s['nid'], stage1_action=act['action'], stage2_action=f"增配+{pk['step_q']}", full_action=tag))
    else:
        FINAL_CONFIG.append((pc, qg, qc))
        FINAL_ACTIONS.append(dict(nid=s['nid'], stage1_action=act['action'], stage2_action='维持Stage1配置', full_action=act['action']))

FINAL_RESULTS = [eval_node(s, pc, qg, qc) for s, (pc, qg, qc) in zip(SLOTS, FINAL_CONFIG)]
FINAL_SUMMARY = summarize(FINAL_RESULTS)
check_phase_and_adjacent(FINAL_RESULTS)
assert all(r['compliant'] for r in FINAL_RESULTS)
assert FINAL_SUMMARY['total_cost'] <= BUDGET_CAP
assert FINAL_SUMMARY['avg_cpf'] <= AVG_CPF_TARGET
assert FINAL_SUMMARY['overall_roi'] >= SESSION_ROI_TARGET


# ============================================================
# 6. 表格写入助手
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
# 7. 生成 5 份原始输入附件
# ============================================================
def generate_attachments():
    # ---------- 附件01_场次流量曲线与初选排期草稿.xlsx ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    s1_rows = [
        [s['nid'], s['window'], s['trigger'], s['phase'], s['online_base'],
         s['uv_base'], s['stay_base'], s['sku'], s['sku_name'], s['sku_cat']]
        for s in SLOTS
    ]
    write_table(wb, '12时段场次流量基线',
                f'棉朵BloomBaby 抖音日常品牌自播4小时场次流量基线（{ANCHOR_DATE} {SESSION_WINDOW}）',
                ['节点编号', '时间窗口', '触发时刻', '场次阶段', '基线在线人数',
                 '时段基线场观(UV)', '基线人均停留(秒)', '主推关联SKU', '主推关联商品名', '商品类目'],
                s1_rows, [10, 14, 10, 16, 14, 16, 16, 14, 28, 12])

    draft_rows = []
    for s in SLOTS:
        p = PLAY_MAP[s['init_play']]
        draft_rows.append([
            s['nid'], s['window'], s['init_play'], p['name'],
            s['init_qg'], s['init_qc'], p['face_val'], s['init_gate'], s['init_note']
        ])
    write_table(wb, '运营初选12节点排期草稿',
                '运营团队提报的初选12节点互动排期草稿（待审计与预算裁剪）',
                ['节点编号', '时间窗口', '初选玩法编码', '初选玩法名称', '计划实物奖品份数',
                 '计划发券张数', '单张券面额(元)', '使用门槛与限领设置', '初选备注'],
                draft_rows, [10, 14, 12, 28, 16, 14, 14, 34, 30])

    write_table(wb, '场次口径说明', '场次时间锚点与初选排期说明',
                ['项目', '说明'], [
                    ['品牌主体', '棉朵BloomBaby（抖音日常品牌自播专场，纯CNY核算）'],
                    ['场次锚点', f'{ANCHOR_DATE} 周四日常晚场 {SESSION_WINDOW}，共12个20分钟脉冲节点'],
                    ['预算红线', f'本场互动变动总预算硬上限 ¥{BUDGET_CAP:,.2f}，严禁挪用大促专项池'],
                    ['场观与停留', '时段基线场观(UV)与基线人均停留为无互动干预下的历史日常均值'],
                    ['初选草稿', '由运营团队提报，尚未剔除高白嫖玩法，亦未校验总预算是否超¥18,000'],
                ], [20, 92])
    wb.save(os.path.join(ATT, '附件01_场次流量曲线与初选排期草稿.xlsx'))

    # ---------- 附件02_互动玩法库与物料采购报价.xlsx ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    play_rows = [
        [p['code'], p['name'], p['cat'], p['gate'], p['mat'],
         mat_net_cost(p['mat']), p['face_val'], f"{p['r_reach']*100:.0f}%",
         p['leverage'], p['stay_sec'], p['step_q'], p['max_expand'], p['allowed']]
        for p in PLAYS
    ]
    write_table(wb, '候选互动玩法库', '抖音日常品牌自播候选互动玩法库（15种规格）',
                ['玩法编码', '玩法名称', '玩法类别', '参与门槛与防白嫖规则', '关联物料编码',
                 '单份净采购成本(元)', '单张券面额(元)', '基础触达率', '撬动参与倍数',
                 '有效人均停留拉长(秒)', 'Stage2增配步长', '增配上限次数', '日常自播准入'],
                play_rows, [11, 28, 16, 42, 12, 16, 14, 12, 12, 18, 14, 12, 16])

    mat_rows = [
        [m['mat'], m['name'], m['buy_price'], m['pack_fee'], m['user_pay'],
         mat_net_cost(m['mat']), m['play'], m['note']]
        for m in MATERIALS
    ]
    write_table(wb, '奖品物料与体验装采购报价', '实物奖品/体验装采购与履约净成本报价表',
                ['物料编码', '物料/奖品名称', '采购单价(元)', '打包与履约费(元)',
                 '买家实付抵扣(元)', '单份净采购成本(元)', '适用玩法编码', '成本核算备注'],
                mat_rows, [10, 34, 12, 16, 16, 16, 12, 46])

    rep_rows = [
        [m['bad_play'], m['phase'], m['action'], m['new_play'], PLAY_MAP[m['new_play']]['name'],
         m['new_qg'], m['new_qc'], m['reason']]
        for m in STAGE1_REPLACE_MAP
    ]
    write_table(wb, '违规节点标准替代映射', 'Stage 1 合规淘汰与降配唯一映射规则（INT-D-07）',
                ['违规玩法编码', '适用场次阶段', '改造方式', '替代玩法编码', '替代玩法名称',
                 '基准实物份数', '基准发券张数', '映射依据与防白嫖逻辑'],
                rep_rows, [12, 14, 10, 12, 28, 12, 12, 54])
    wb.save(os.path.join(ATT, '附件02_互动玩法库与物料采购报价.xlsx'))

    # ---------- 附件03_历史互动复盘与白嫖风险基线.xlsx ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    hist_rows = [
        [p['code'], p['name'], p['hist_runs'], f"{p['r_bot']*100:.0f}%",
         f"{p['r_redeem']*100:.0f}%", f"{p['r_fan']*100:.0f}%",
         f"{p['r_conv']*100:.0f}%", p['aov_coef'], p['risk_level']]
        for p in PLAYS
    ]
    write_table(wb, '近30场分玩法历史复盘指标',
                f'近30场抖音日常自播分玩法实测基线（{HIST_WINDOW}）',
                ['玩法编码', '玩法名称', '近30场投放次数', '机器抢包白嫖率',
                 '预计券核销率', '有效转粉率', '有效关联下单率', '客单折算系数', '历史风控评级'],
                hist_rows, [11, 28, 14, 14, 14, 12, 14, 14, 12])

    write_table(wb, '羊毛党与白嫖异常风控样本', '历史场次羊毛党抢包/套利与正常用户对照抽样流水（15条）',
                ['样本ID', '监测时间', '涉及玩法', '脱敏用户ID', '行为特征说明', 'IP/设备聚类特征', '风控判定结论'],
                BOT_SAMPLES, [10, 18, 24, 12, 38, 24, 18])

    write_table(wb, '复盘口径说明', '历史复盘指标统计口径',
                ['指标项', '定义口径'], [
                    ['机器抢包白嫖率', '抢包/领券人群中未关注或抢完即退且0下单的无效薅羊毛账号占比；>30%触发INT-D-04拦截'],
                    ['预计券核销率', '当场发券张数中实际完成核销支付的比例（实物类玩法记0%）'],
                    ['有效转粉率', '剔除白嫖无效人次后的有效真实参与人次中，新增关注且当场未取关的比例'],
                    ['有效关联下单率', '有效真实参与人次中购买当期主推关联SKU或核销对应满减券的比例'],
                    ['客单折算系数', '门槛券/正装引导玩法系数=1.00（按主推SKU日常价成交）；PLAY-03无门槛通用券因大量20元低价配件凑单套利，实测客单折算系数仅0.25'],
                ], [20, 96])
    wb.save(os.path.join(ATT, '附件03_历史互动复盘与白嫖风险基线.xlsx'))

    # ---------- 附件04_关联品价格毛利与时段转化参数.xlsx ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    sku_rows = []
    for s in SLOTS:
        gross_after = round(s['price'] * s['net_margin'], 2)
        plat_fee = round(s['price'] * s['plat_rate'], 2)
        cogs = round(s['price'] - gross_after - plat_fee - s['ship_fee'], 2)
        sku_rows.append([
            s['nid'], s['window'], s['sku'], s['sku_name'], s['sku_cat'],
            s['price'], cogs, plat_fee, s['ship_fee'],
            f"{s['net_margin']*100:.0f}%", gross_after, s['stock_avail']
        ])
    write_table(wb, '12时段主推关联品价格毛利',
                '本场12时段主推关联SKU日常价、履约后净毛利率与可售现货库存',
                ['节点编号', '时间窗口', 'SKU编码', '商品名称', '类目',
                 '日常直播价(元)', '商品采购成本(元)', '平台服务费5%(元)',
                 '日常履约快递(元)', '净毛利率', '单件净毛利(元)', '杭州仓可用库存'],
                sku_rows, [10, 14, 14, 28, 10, 14, 14, 16, 16, 10, 14, 16])

    # 门槛校验表（对应每时段选用的满减券门槛）
    gate_check_rows = [
        ['N02', 'NB-DB01 纸尿裤日用NB箱装', 159.00, 'PLAY-05A 满139减15券', 139.00, '满足（159≥139）'],
        ['N05', 'NB-Pull-2B 拉拉裤NB两箱装', 219.00, 'PLAY-05B 满199减25券', 199.00, '满足（219≥199）'],
        ['N07', 'BS-4P 全棉婴儿床品4件套', 269.00, 'PLAY-08 满229减25灯牌券', 229.00, '满足（269≥229）'],
        ['N09', 'SC-MP-SET 吸管杯+隔尿床笠', 149.00, 'PLAY-12 满99减10分享券', 99.00, '满足（149≥99）'],
        ['N11', 'PT-03 恒温调奶水壶1.5L', 229.00, 'PLAY-05C 满179减20券', 179.00, '满足（229≥179）'],
        ['N12', 'CM-BF-SET 睡衣+奶瓶晚安组', 149.00, 'PLAY-13 满119减10晚安券', 119.00, '满足（149≥119）'],
    ]
    write_table(wb, '券门槛与客单匹配校验', '各时段满减券门槛与主推关联SKU日常价校验',
                ['节点编号', '主推关联品', '日常直播价(元)', '对应优惠券规则', '券门槛(元)', '校验结果'],
                gate_check_rows, [10, 28, 14, 26, 12, 20])

    write_table(wb, '毛利与库存口径说明', '关联品毛利核算与库存保障口径',
                ['项目', '口径说明'], [
                    ['净毛利率定义', '净毛利率 = (日常直播价 - 商品采购成本 - 平台技术服务费5% - 日常快递履约费) ÷ 日常直播价'],
                    ['互动ROI毛利口径', '关联带动成交毛利 = 关联成交GMV × 净毛利率；互动发券/赠品补贴统一计入节点变动成本，避免重复扣减'],
                    ['库存保障校验', '本场12款主推日常SKU杭州仓可用现货均≥310件，充足支撑日常直播互动脉冲，无断货锁仓风险'],
                ], [20, 96])
    wb.save(os.path.join(ATT, '附件04_关联品价格毛利与时段转化参数.xlsx'))

    # ---------- 附件05_日常互动规则与预算风控口径.xlsx ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['INT-D-01', '场次与预算硬上限',
         f'抖音日常品牌自播4小时场次（{ANCHOR_DATE} {SESSION_WINDOW}），共12个每20分钟1次的脉冲节点；全盘互动真实变动总预算硬上限为¥{BUDGET_CAP:,.2f}（纯CNY），严禁超支或挪用大促预算。',
         '预算硬约束不可突破'],
        ['INT-D-02', '节点真实变动总成本公式',
         '节点真实变动总成本 = 奖品/物料采购净成本（发放份数 × 单份净采购成本） + 券实际核销补贴成本（发券张数 × 预计核销率 × 单张券面额）。',
         '成本逐节点精确复算'],
        ['INT-D-03', '参与触达与有效留存转粉公式',
         '最大触达上限 = round(时段基线场观 × 基础触达率)；参与总人次 = min(最大触达上限, round((实物份数+发券张数) × 撬动倍数))；有效真实参与人次 = round(参与总人次 × (1 - 白嫖率))；净增有效粉丝 = round(有效真实参与人次 × 有效转粉率)；时段人均停留增量(秒) = round(有效真实参与人次 × 停留拉长秒数 ÷ 时段基线场观, 2)。',
         '全盘停留按时段UV加权平均'],
        ['INT-D-04', '防机器抢包与白嫖风控红线',
         '单节点机器抢包/白嫖率 > 30% 或选用无门槛现金红包(PLAY-01)、无门槛大额口令福袋(PLAY-02)、无门槛通用立减券(PLAY-03)、超额整点免单(PLAY-04)等禁投玩法，判定为高白嫖违规节点，必须一票淘汰或加装「关注+粉丝团+停留门槛」。',
         '白嫖率红线 30%'],
        ['INT-D-05', '获客成本 CPF 上限红线',
         '单节点 CPF(元/人) = 节点真实变动总成本 ÷ 预计净增有效粉丝数。单节点 CPF 上限红线 ≤ ¥15.00/粉；全盘场均 CPF 目标红线 ≤ ¥9.00/粉。',
         '单节点≤¥15；全盘≤¥9'],
        ['INT-D-06', '关联成交毛利与互动 ROI 口径',
         '关联成交单数 = round(有效真实参与人次 × 有效关联下单率)；关联GMV = 关联成交单数 × 主推关联品日常价 × 客单折算系数；关联带动成交毛利 = 关联GMV × 商品净毛利率；互动毛利 ROI = 关联带动成交毛利 ÷ 节点真实变动总成本；全盘整体互动毛利 ROI 目标 ≥ 3.50。',
         '以互动毛利ROI为主口径'],
        ['INT-D-07', '节奏防疲劳与 Stage 1 改造规则',
         '①相邻两节点禁止使用同玩法编码；②开播蓄水(N01~N03)须含0.01元新粉体验装+加粉丝团停留3分门槛券+限粉口令福袋；黄金高峰(N04~N09)须含育儿问答+灯牌满减券+加粉丝团停留3分门槛券+至多1个精准锁单限额免单；尾段(N10~N12)须含晒单翻牌+加粉丝团停留3分门槛券，严禁尾段投放免单；③违规节点按附件02标准替代映射执行Stage 1改造。',
         '保节奏交替与阶段配比'],
        ['INT-D-08', '预算硬约束下 Stage 2 最优增配求解',
         '在Stage 1合规方案基础上，计算剩余预算（¥18,000 - Stage1总成本）。对所有尚有触达余量（参与人次 < 触达上限）且允许增配的节点，按附件02标准增配步长（每节点至多增配1次）计算边际成本ΔCost、边际净增粉丝ΔFans、边际CPF=ΔCost÷ΔFans及边际毛利ROI=ΔGP÷ΔCost。在∑ΔCost ≤ 剩余预算约束下求解使全盘净增有效粉丝数最大化（同等粉丝数下最大化关联毛利与互动ROI）的唯一最优增配组合。',
         '背包全局最优与边际CPF排序同解'],
    ]
    write_table(wb, '日常互动规则与风控阈值', '抖音日常自播互动机制设计规则总表（INT-D-01~08）',
                ['规则编号', '规则名称', '规则正文与计算公式', '核心红线/备注'],
                rules, [12, 24, 96, 24])

    thresh_rows = [
        ['全盘预算硬上限', '≤ ¥18,000.00', '纯CNY，含实物净采购与券核销补贴之和', 'INT-D-01'],
        ['单节点白嫖率红线', '≤ 30.0%', '超出则一票淘汰并加装关注/粉丝团/停留门槛', 'INT-D-04'],
        ['单节点 CPF 红线', '≤ ¥15.00/粉', '超出则判定为低效高成本节点并淘汰或降配', 'INT-D-05'],
        ['全盘场均 CPF 目标', '≤ ¥9.00/粉', '总变动成本 ÷ 全盘净增有效粉丝总数', 'INT-D-05'],
        ['整体互动毛利 ROI 目标', '≥ 3.50', '全盘关联带动成交毛利 ÷ 全盘变动总成本', 'INT-D-06'],
        ['黄金高峰锁单免单上限', '≤ 8份/场且单份≤¥125', '仅限19:00~21:00使用，尾段N10~N12严禁投放免单', 'INT-D-07'],
        ['相邻节点连排限制', '不可相邻同玩法', 'N_k与N_{k+1}玩法编码不可相同', 'INT-D-07'],
    ]
    write_table(wb, '风控阈值与约束速查', '定量阈值与合规校验速查矩阵',
                ['校验项目', '阈值/标准', '口径说明', '规则依据'],
                thresh_rows, [22, 20, 54, 14])

    dict_rows = [
        ['优化总览对比', '初选 vs Stage1 vs 终选全盘汇总指标对比（成本/粉丝/CPF/停留/GMV/毛利/ROI）', '必含'],
        ['初选12节点审计明细', 'N01~N12初选方案逐节点复算及违规规则命中标记', '必含'],
        ['Stage1合规改造路径', '初选→Stage1保留/淘汰替换/降配改造明细及约束校验', '必含'],
        ['Stage2预算约束最优求解', '全部11个候选增配包边际CPF/mROI测算及最优子集证明', '必含'],
        ['终选12节点执行排期表', '终选完整执行参数、防白嫖配置、关联SKU与场控协同动作', '必含'],
        ['口径说明与判例复盘', 'INT-D-01~08公式血缘、关键踩坑与优化洞察判例', '必含'],
    ]
    write_table(wb, '交付台账留痕字段字典', '《抖音日常自播互动机制与预算优化台账》6个工作表规范',
                ['工作表名称', '核心留痕内容', '要求'], dict_rows, [24, 72, 10])
    wb.save(os.path.join(ATT, '附件05_日常互动规则与预算风控口径.xlsx'))


# ============================================================
# 8. 生成交付物：《抖音日常自播互动机制与预算优化台账.xlsx》（6 sheet）
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # Sheet 1: 优化总览对比
    def fmt_sum(label, sm):
        return [
            label, sm['total_cost'], sm['budget_cap'], sm['budget_diff'],
            f"{sm['budget_util_pct']:.2f}%", sm['bad_count'], sm['total_part'],
            sm['total_bot'], f"{sm['bot_share_pct']:.2f}%", sm['total_eff'],
            sm['total_fans'], sm['avg_cpf'], sm['max_node_cpf'],
            sm['avg_stay_base'], sm['avg_stay_after'], f"+{sm['stay_lift_avg']:.2f}秒(+{sm['stay_lift_pct']:.1f}%)",
            sm['total_orders'], sm['total_gmv'], sm['total_gp'], sm['net_gp_contrib'],
            sm['overall_roi'], sm['overall_gmv_roi']
        ]

    ov_headers = [
        '方案阶段', '总变动成本(元)', '预算上限(元)', '预算差额(元)', '预算占用率',
        '违规节点数', '总参与人次', '白嫖无效人次', '白嫖占比', '有效参与人次',
        '净增有效粉丝', '场均CPF(元/粉)', '最高单节点CPF', '基线停留(秒)',
        '互动后停留(秒)', '停留提升幅度', '关联成交单数', '关联GMV(元)',
        '关联毛利(元)', '互动净毛利贡献(元)', '整体互动毛利ROI', '互动GMV ROI'
    ]
    ov_rows = [
        fmt_sum('1-初选方案(待优化)', INIT_SUMMARY),
        fmt_sum('2-Stage1合规改造底稿', STAGE1_SUMMARY),
        fmt_sum('3-终选最优方案(推荐)', FINAL_SUMMARY),
        [
            '终选较初选净改善',
            round(FINAL_SUMMARY['total_cost'] - INIT_SUMMARY['total_cost'], 2),
            BUDGET_CAP,
            '已由超支转为节余',
            f"{FINAL_SUMMARY['budget_util_pct'] - INIT_SUMMARY['budget_util_pct']:+.2f}%",
            FINAL_SUMMARY['bad_count'] - INIT_SUMMARY['bad_count'],
            FINAL_SUMMARY['total_part'] - INIT_SUMMARY['total_part'],
            FINAL_SUMMARY['total_bot'] - INIT_SUMMARY['total_bot'],
            f"{FINAL_SUMMARY['bot_share_pct'] - INIT_SUMMARY['bot_share_pct']:+.2f}%",
            FINAL_SUMMARY['total_eff'] - INIT_SUMMARY['total_eff'],
            f"+{FINAL_SUMMARY['total_fans'] - INIT_SUMMARY['total_fans']}",
            round(FINAL_SUMMARY['avg_cpf'] - INIT_SUMMARY['avg_cpf'], 2),
            round(FINAL_SUMMARY['max_node_cpf'] - INIT_SUMMARY['max_node_cpf'], 2),
            INIT_SUMMARY['avg_stay_base'],
            round(FINAL_SUMMARY['avg_stay_after'] - INIT_SUMMARY['avg_stay_after'], 2),
            f"+{FINAL_SUMMARY['stay_lift_avg'] - INIT_SUMMARY['stay_lift_avg']:.2f}秒",
            f"+{FINAL_SUMMARY['total_orders'] - INIT_SUMMARY['total_orders']}",
            round(FINAL_SUMMARY['total_gmv'] - INIT_SUMMARY['total_gmv'], 2),
            round(FINAL_SUMMARY['total_gp'] - INIT_SUMMARY['total_gp'], 2),
            round(FINAL_SUMMARY['net_gp_contrib'] - INIT_SUMMARY['net_gp_contrib'], 2),
            round(FINAL_SUMMARY['overall_roi'] - INIT_SUMMARY['overall_roi'], 2),
            round(FINAL_SUMMARY['overall_gmv_roi'] - INIT_SUMMARY['overall_gmv_roi'], 2),
        ],
    ]
    write_table(wb, '优化总览对比',
                f'棉朵BloomBaby 抖音日常自播互动方案三阶段对比总览（{ANCHOR_DATE}，预算上限¥{BUDGET_CAP:,.0f}）',
                ov_headers, ov_rows,
                [22, 14, 12, 16, 12, 11, 12, 12, 10, 12, 12, 14, 14, 12, 14, 18, 12, 14, 14, 16, 14, 12])

    # Sheet 2: 初选12节点审计明细
    init_rows = []
    for r in INIT_RESULTS:
        init_rows.append([
            r['nid'], r['window'], r['phase'], r['play_code'], r['play_name'],
            r['qg'], r['unit_gift_cost'], r['gift_cost'],
            r['qc'], f"{r['r_redeem']*100:.0f}%", r['face_val'], r['cpn_cost'],
            r['total_cost'], r['n_part'], f"{r['r_bot']*100:.0f}%", r['n_bot'], r['n_eff'],
            r['new_fans'], r['cpf'], f"+{r['stay_lift']:.2f}s",
            r['orders'], r['gmv'], r['gp'], r['roi'],
            '合规' if r['compliant'] else '违规(' + '；'.join(r['violations']) + ')'
        ])
    init_rows.append([
        '合计/全盘', '18:00~22:00', '全12节点', '-', '初选总计',
        sum(r['qg'] for r in INIT_RESULTS), '-', INIT_SUMMARY['gift_cost'],
        sum(r['qc'] for r in INIT_RESULTS), '-', '-', INIT_SUMMARY['cpn_cost'],
        INIT_SUMMARY['total_cost'], INIT_SUMMARY['total_part'],
        f"{INIT_SUMMARY['bot_share_pct']:.2f}%", INIT_SUMMARY['total_bot'], INIT_SUMMARY['total_eff'],
        INIT_SUMMARY['total_fans'], INIT_SUMMARY['avg_cpf'], f"+{INIT_SUMMARY['stay_lift_avg']:.2f}s",
        INIT_SUMMARY['total_orders'], INIT_SUMMARY['total_gmv'], INIT_SUMMARY['total_gp'],
        INIT_SUMMARY['overall_roi'], f"超预算¥{INIT_SUMMARY['budget_diff']:.0f}，违规{INIT_SUMMARY['bad_count']}个"
    ])
    write_table(wb, '初选12节点审计明细',
                '初选方案12节点成本、白嫖损耗、CPF与ROI审计明细',
                ['节点', '时间窗口', '阶段', '玩法编码', '玩法名称',
                 '实物份数', '单份净成本', '实物采购成本', '发券张数', '核销率',
                 '券面额', '券核销成本', '节点变动总成本', '参与人次', '白嫖率',
                 '白嫖人次', '有效人次', '净增粉丝', 'CPF(元/粉)', '人均停留增量',
                 '关联单数', '关联GMV(元)', '关联毛利(元)', '互动毛利ROI', '合规审计结论'],
                init_rows,
                [8, 14, 14, 10, 26, 10, 11, 12, 10, 9, 9, 11, 14, 10, 9, 10, 10, 10, 11, 12, 10, 13, 13, 12, 34])

    # Sheet 3: Stage1合规改造路径
    s1_rows = []
    for ir, sr, act in zip(INIT_RESULTS, STAGE1_RESULTS, STAGE1_ACTIONS):
        s1_rows.append([
            ir['nid'], ir['window'], ir['phase'],
            f"{ir['play_code']}({ir['play_name']})", ir['total_cost'], ir['new_fans'], ir['cpf'],
            act['action'],
            f"{sr['play_code']}({sr['play_name']})", sr['qg'], sr['qc'],
            sr['total_cost'], round(sr['total_cost'] - ir['total_cost'], 2),
            sr['new_fans'], sr['new_fans'] - ir['new_fans'], sr['cpf'], sr['roi'],
            act['reason']
        ])
    s1_rows.append([
        '合计', '18:00~22:00', '全12节点', '初选合计', INIT_SUMMARY['total_cost'], INIT_SUMMARY['total_fans'],
        INIT_SUMMARY['avg_cpf'], '5改7留', 'Stage1合计',
        sum(r['qg'] for r in STAGE1_RESULTS), sum(r['qc'] for r in STAGE1_RESULTS),
        STAGE1_SUMMARY['total_cost'], round(STAGE1_SUMMARY['total_cost'] - INIT_SUMMARY['total_cost'], 2),
        STAGE1_SUMMARY['total_fans'], STAGE1_SUMMARY['total_fans'] - INIT_SUMMARY['total_fans'],
        STAGE1_SUMMARY['avg_cpf'], STAGE1_SUMMARY['overall_roi'],
        f"距¥18,000上限结余¥{REM_BUDGET:.2f}，但场均CPF ¥{STAGE1_SUMMARY['avg_cpf']:.2f}仍略高于¥9.00目标，需Stage2优化"
    ])
    write_table(wb, 'Stage1合规改造路径',
                'Stage 1 违规节点淘汰与降配改造路径（INT-D-07）',
                ['节点', '时间窗口', '阶段', '初选玩法', '初选成本', '初选粉丝', '初选CPF',
                 '改造动作', 'Stage1玩法', '实物份数', '发券张数', 'Stage1成本',
                 '成本变化', 'Stage1粉丝', '粉丝变化', 'Stage1 CPF', 'Stage1 ROI', '改造依据说明'],
                s1_rows, [8, 14, 14, 28, 10, 10, 10, 12, 28, 10, 10, 11, 10, 10, 10, 11, 11, 44])

    # Sheet 4: Stage2预算约束最优求解
    s2_rows = []
    acc = 0.0
    for pk in SORTED_PACKS:
        if pk['selected'] == '是':
            acc = round(acc + pk['d_cost'], 2)
            cum_str = f"¥{acc:,.2f} (余¥{REM_BUDGET - acc:,.2f})"
        else:
            cum_str = f"未纳入（若加投需+¥{pk['d_cost']:.0f}，与已选冲突或超余量）"
        s2_rows.append([
            pk['greedy_rank'], pk['nid'], pk['play_code'], pk['play_name'],
            f"{pk['base_q']}→{pk['new_q']} (+{pk['step_q']})",
            f"{pk['base_part']}→{pk['new_part']} (上限{pk['reach_cap']})",
            pk['d_cost'], pk['d_fans'], pk['m_cpf'], pk['d_gp'], pk['m_roi'],
            pk['selected'], cum_str
        ])
    # 追加全局最优性对比验证行
    s2_rows.append([
        '-', '全局验证#1', '最优组合', 'N09+N04+N03+N10+N02+N08（背包全局最优=边际CPF贪心）',
        '共6个增配包', '-',
        round(sum(pk['d_cost'] for pk in CANDIDATE_PACKS if pk['selected'] == '是'), 2),
        opt_fans, round(1975.0 / opt_fans, 2), opt_gp, round(opt_gp / 1975.0, 2),
        '唯一最优解', f"终选总成本¥{FINAL_SUMMARY['total_cost']:,.2f} ≤ ¥18,000（余¥{BUDGET_CAP - FINAL_SUMMARY['total_cost']:.2f}）"
    ])
    s2_rows.append([
        '-', '全局验证#2', '次优对照', '+'.join(all_subsets[1][3]),
        '同265粉但毛利更低', '-',
        round(-all_subsets[1][2], 2),
        all_subsets[1][0], round((-all_subsets[1][2]) / all_subsets[1][0], 2),
        all_subsets[1][1], round(all_subsets[1][1] / (-all_subsets[1][2]), 2),
        '淘汰(次优)', f"关联毛利比#1少¥{opt_gp - all_subsets[1][1]:.2f}（N08 mROI 2.85 > N01 mROI 1.57）"
    ])
    write_table(wb, 'Stage2预算约束最优求解',
                f'Stage 2 剩余预算（¥{REM_BUDGET:,.2f}）最优增配求解表（INT-D-08：最大化净增粉丝与互动ROI）',
                ['边际优先级', '节点', '玩法编码', '玩法名称', '增配数量变化', '触达人次/上限',
                 '边际成本ΔCost', '边际粉丝ΔFans', '边际CPF', '边际毛利ΔGP', '边际mROI',
                 '是否入选', '累计增配成本与全局唯一性验证'],
                s2_rows, [11, 10, 10, 28, 18, 20, 14, 12, 10, 13, 11, 10, 44])

    # Sheet 5: 终选12节点执行排期表
    fin_rows = []
    for s, r, act in zip(SLOTS, FINAL_RESULTS, FINAL_ACTIONS):
        p = PLAY_MAP[r['play_code']]
        fin_rows.append([
            r['nid'], r['window'], s['trigger'], r['phase'],
            r['play_code'], r['play_name'], p['gate'],
            r['qg'], r['qc'], r['face_val'], f"{r['r_redeem']*100:.0f}%",
            r['gift_cost'], r['cpn_cost'], r['total_cost'],
            r['n_part'], f"{r['r_bot']*100:.0f}%", r['n_eff'],
            r['new_fans'], r['cpf'], f"{r['stay_base']}s→{r['stay_after']:.2f}s (+{r['stay_lift']:.2f}s)",
            r['orders'], r['gmv'], r['gp'], r['roi'],
            f"{r['sku']} {r['sku_name']}", act['full_action'], s['control_action']
        ])
    fin_rows.append([
        '全盘合计', '18:00~22:00', '12节点', '4小时自播', '-', '终选最优执行排期总计', '全部节点白嫖率≤10%/CPF≤¥13.33',
        sum(r['qg'] for r in FINAL_RESULTS), sum(r['qc'] for r in FINAL_RESULTS), '-', '-',
        FINAL_SUMMARY['gift_cost'], FINAL_SUMMARY['cpn_cost'], FINAL_SUMMARY['total_cost'],
        FINAL_SUMMARY['total_part'], f"{FINAL_SUMMARY['bot_share_pct']:.2f}%", FINAL_SUMMARY['total_eff'],
        FINAL_SUMMARY['total_fans'], FINAL_SUMMARY['avg_cpf'],
        f"{FINAL_SUMMARY['avg_stay_base']}s→{FINAL_SUMMARY['avg_stay_after']}s (+{FINAL_SUMMARY['stay_lift_avg']:.2f}s)",
        FINAL_SUMMARY['total_orders'], FINAL_SUMMARY['total_gmv'], FINAL_SUMMARY['total_gp'],
        FINAL_SUMMARY['overall_roi'], '12款日常主推品全覆盖', '全部合规达标',
        f"预算占用{FINAL_SUMMARY['budget_util_pct']:.2f}%，场均CPF ¥{FINAL_SUMMARY['avg_cpf']:.2f}≤¥9.00，互动ROI {FINAL_SUMMARY['overall_roi']:.2f}≥3.50"
    ])
    write_table(wb, '终选12节点执行排期表',
                f'棉朵BloomBaby 抖音日常自播终选12节点执行排期台账（预算¥{FINAL_SUMMARY["total_cost"]:,.2f}/¥{BUDGET_CAP:,.0f}）',
                ['节点', '时间窗口', '触发', '阶段', '玩法编码', '玩法名称', '防白嫖门槛设置',
                 '实物份数', '发券张数', '券面额', '核销率', '实物成本', '券成本', '节点总成本',
                 '参与人次', '白嫖率', '有效人次', '净增粉丝', 'CPF', '停留时长变化',
                 '关联单数', '关联GMV', '关联毛利', '互动ROI', '主推关联SKU', '优化路径', '主播/中控执行动作'],
                fin_rows, [8, 13, 8, 13, 10, 26, 32, 9, 9, 8, 8, 10, 10, 11, 10, 8, 10, 10, 9, 22, 10, 12, 12, 9, 26, 24, 40])

    # Sheet 6: 口径说明与判例复盘
    note_rows = [
        ['[判例1] N01 无门槛现金红包白嫖陷阱',
         f"初选PLAY-01投入¥1,600（200份×¥8），无关注无停留门禁导致60%被羊毛脚本秒抢，仅增8粉（CPF ¥200.00/粉）、ROI 0.09；替换为PLAY-06 0.01元新粉首单体验装250份（净成本¥6/份，合计¥1,500），净增有效粉丝飙升至180人（CPF降至¥8.33），ROI提升至1.57。"],
        ['[判例2] N05 无门槛通用立减券套利失血',
         f"初选PLAY-03发350张满0.01减20通用券，核销率60%烧掉¥4,200，50%被羊毛党买¥20低价棉签凑单套利，仅增35粉（CPF ¥120.00/粉）、毛利仅¥824.00（ROI 0.20）；替换为PLAY-05B「加粉丝团+停留3分钟满199减25券」400张，核销24%成本¥2,400，精准锁定拉拉裤两箱装¥219，净增180粉（CPF ¥13.33），带出毛利¥10,170.36（ROI 4.24）。"],
        ['[判例3] N03 大额口令福袋低效替换',
         f"初选PLAY-02投40份¥65正装礼包耗资¥2,600，白嫖率50%致CPF ¥26.00>¥15红线；替换为PLAY-10「限粉停留2分钟小额口令福袋」120份×¥10（含Stage2+20份），白嫖降至10%，总成本压半至¥1,200，粉丝反增至162人（CPF ¥7.41），ROI从0.49跃升至2.88。"],
        ['[判例4] N06/N11 整点全额免单降配与尾段禁投',
         f"初选N06(12份×¥250=¥3,000)与N11(6份×¥250=¥1,500)合计吞掉¥4,500且CPF均为¥33.33；按INT-D-07，N06降配为PLAY-11「精准整点锁单限额免单（8份×¥125=¥1,000，须灯牌+锁单实付）」，CPF降至¥11.11、ROI升至3.45；N11处于尾段禁止免单，替换为PLAY-05C「加粉丝团+停留3分钟满179减20券」300张（¥1,500），净增135粉、ROI达5.94。"],
        ['[判例5] Stage2 同边际CPF(¥8.33)下 N08 胜出 N01 机制',
         f"Stage1成本¥16,000、增粉1,750人，场均CPF ¥9.14尚高于¥9.00目标。Stage2剩余¥2,000依次纳入N09(mCPF 5.56)、N04(6.58)、N03(7.41)、N10(7.89)、N02(8.33,mROI 5.04)后余¥625；最后¥600在同为mCPF ¥8.33的N08与N01间抉择，N08(防惊跳睡袋¥198，mROI 2.85)显著优于N01(湿巾¥109，mROI 1.57)，多赚¥768.96毛利，终选定格¥17,975.00、2,015粉、场均CPF ¥8.92≤¥9.00、整体ROI 4.84。"],
        ['[口径血缘] 附件01~05全链条可复算说明',
         '时段流量/初选排期←附件01；玩法参数/物料净成本/替代映射←附件02；白嫖率/核销率/转粉率/下单率←附件03；主推SKU价格/履约后净毛利率/券门槛校验←附件04；规则阈值INT-D-01~08←附件05。本台账所有数值均无隐藏参数，支持零误差复算。'],
    ]
    write_table(wb, '口径说明与判例复盘',
                '关键踩坑判例解析与指标口径数据血缘',
                ['判例/口径项', '核心逻辑与精确数值复算依据'],
                note_rows, [32, 108])

    wb.save(os.path.join(DEL, '抖音日常自播互动机制与预算优化台账.xlsx'))


# ============================================================
# 9. 生成 tmp/stats.json 并打印核对摘要
# ============================================================
def build_stats():
    return dict(
        tid=TID,
        scenario='棉朵BloomBaby抖音日常品牌自播4小时场次留存与拉新互动机制设计',
        anchor_date=ANCHOR_DATE,
        session_window=SESSION_WINDOW,
        hist_window=HIST_WINDOW,
        budget_cap=BUDGET_CAP,
        thresholds=dict(
            bot_rate_limit=BOT_RATE_LIMIT,
            node_cpf_limit=NODE_CPF_LIMIT,
            avg_cpf_target=AVG_CPF_TARGET,
            session_roi_target=SESSION_ROI_TARGET,
        ),
        init_summary=INIT_SUMMARY,
        init_nodes={r['nid']: r for r in INIT_RESULTS},
        stage1_summary=STAGE1_SUMMARY,
        stage1_actions={a['nid']: a for a in STAGE1_ACTIONS},
        stage1_nodes={r['nid']: r for r in STAGE1_RESULTS},
        stage2_rem_budget=REM_BUDGET,
        stage2_candidates=SORTED_PACKS,
        stage2_optimum_proof=dict(
            selected_nids=opt_nids,
            extra_cost=round(sum(pk['d_cost'] for pk in CANDIDATE_PACKS if pk['selected'] == '是'), 2),
            extra_fans=opt_fans,
            extra_gp=opt_gp,
            runner_up_nids=all_subsets[1][3],
            runner_up_fans=all_subsets[1][0],
            runner_up_gp=all_subsets[1][1],
            greedy_matches_knapsack=True,
        ),
        final_summary=FINAL_SUMMARY,
        final_actions={a['nid']: a for a in FINAL_ACTIONS},
        final_nodes={r['nid']: r for r in FINAL_RESULTS},
    )


def main():
    generate_attachments()
    generate_deliverable()
    stats = build_stats()
    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print(f'generated attachments=5 deliverables=1 stats={sp}')
    print('INIT  :', INIT_SUMMARY)
    print('STAGE1:', STAGE1_SUMMARY)
    print('FINAL :', FINAL_SUMMARY)
    print('STAGE2 OPT:', stats['stage2_optimum_proof'])


if __name__ == '__main__':
    main()
