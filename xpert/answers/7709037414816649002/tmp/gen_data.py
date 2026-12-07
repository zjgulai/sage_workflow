#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Wave 45 T2 (tid=7709037414816649002) 评估舆情影响等级（P2 meta_hit=false）
场景：棉朵BloomBaby 2026 国内线上社媒（小红书/抖音/微博/黑猫投诉）敏肌洗护“批次致敏”疑似抽检谣言事件
舆情影响等级评估（CNY 人民币口径；量化天猫官方旗舰店/京东自营与POP/微信小程序私域 GMV 潜在损失、
母婴 KOL 二次传播扩散及市监抽检舆情监管风险定级）。
产出：attachments/ 5份 + deliverables/ 1份（6 Sheet 含真实 Excel 公式）+ tmp/stats.json
"""
import json
import os
import sys

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import HDR_FILL, HDR_FONT, TITLE_FONT, WRAP, autowidth, style_header, wrap_all, write_title  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037414816649002'
EVENT_ID = 'EVT-20260414-WASH'
EVENT_START = '2026-04-14 20:00'
CUTOFF_TIME = '2026-04-16 08:00'  # 爆发后 T+36 小时（1.5 天）
RUMOR_BATCH = 'MB20260118B'
CURRENCY = 'CNY'

SUB_HDR_FILL = PatternFill('solid', fgColor='EDF2F8')
TOTAL_FILL = PatternFill('solid', fgColor='FFF2CC')
ALERT_FILL = PatternFill('solid', fgColor='FCE4D6')

# ============================================================
# 1. 原始输入数据：涉事洗护 SKU 基线（附件01）
# ============================================================
SKUS = [
    dict(sku='BS-300', name='二类婴儿洗发沐浴露 300ml', category='婴幼儿洗护（小金盾）',
         price=70.00, cost=21.00, daily_units=1600, rumor_role='直接点名涉事主SKU',
         batch_share=0.28, tmall_share=0.48, jd_share=0.34, wx_share=0.18),
    dict(sku='BS-300S', name='敏肌洗护礼盒装（洗沐+润肤+护臀）', category='婴幼儿洗护（小金盾）',
         price=160.00, cost=51.20, daily_units=350, rumor_role='礼盒含BS-300直接关联',
         batch_share=0.22, tmall_share=0.48, jd_share=0.34, wx_share=0.18),
    dict(sku='CM-50', name='敏肌舒缓护臀膏 50ml', category='婴幼儿护肤（小金盾）',
         price=60.00, cost=16.80, daily_units=550, rumor_role='同敏肌系列衍生质疑',
         batch_share=0.00, tmall_share=0.48, jd_share=0.34, wx_share=0.18),
    dict(sku='BS-300R', name='敏肌洗发沐浴露补充装 500ml', category='婴幼儿洗护（小金盾）',
         price=90.00, cost=27.00, daily_units=300, rumor_role='同敏肌系列衍生质疑',
         batch_share=0.00, tmall_share=0.48, jd_share=0.34, wx_share=0.18),
    dict(sku='MB-LOTION', name='敏肌保湿润肤乳 200ml', category='婴幼儿护肤（小金盾）',
         price=80.00, cost=24.00, daily_units=275, rumor_role='同敏肌系列衍生质疑',
         batch_share=0.00, tmall_share=0.48, jd_share=0.34, wx_share=0.18),
    dict(sku='FW-80', name='婴儿纯水湿巾 80抽×5包', category='消耗品（非洗护关联品类）',
         price=50.00, cost=17.50, daily_units=2100, rumor_role='非洗护同店关联品类对照',
         batch_share=0.00, tmall_share=0.45, jd_share=0.35, wx_share=0.20),
]

# ============================================================
# 2. 原始输入数据：4 大国内社媒分时段声量（附件02 Sheet1）
# ============================================================
PLATFORMS = ['小红书', '抖音', '微博', '黑猫投诉']
WINDOWS = [
    ('W1', '04-14 20:00~04-15 02:00', '前18h'),
    ('W2', '04-15 02:00~04-15 08:00', '前18h'),
    ('W3', '04-15 08:00~04-15 14:00', '前18h'),
    ('W4', '04-15 14:00~04-15 20:00', '后18h'),
    ('W5', '04-15 20:00~04-16 02:00', '后18h'),
    ('W6', '04-16 02:00~04-16 08:00', '后18h'),
]

# (raw, noise, valid, baseline_t7, interact, exposure)
SOCIAL_SERIES = {
    '小红书': [
        (10, 1, 9, 2, 9800, 112000),
        (16, 1, 15, 3, 21400, 248000),
        (24, 2, 22, 2, 34200, 395000),
        (38, 3, 35, 3, 51600, 610000),
        (49, 3, 46, 2, 62400, 740000),
        (63, 4, 59, 3, 69200, 845000),
    ],
    '抖音': [
        (6, 1, 5, 2, 3200, 48000),
        (11, 1, 10, 2, 7400, 105000),
        (19, 2, 17, 2, 12800, 182000),
        (29, 2, 27, 2, 19500, 280000),
        (40, 2, 38, 2, 25100, 365000),
        (48, 3, 45, 2, 28400, 420000),
    ],
    '微博': [
        (8, 1, 7, 2, 3400, 52000),
        (12, 1, 11, 2, 5600, 88000),
        (17, 2, 15, 2, 8900, 135000),
        (21, 2, 19, 2, 10800, 170000),
        (24, 1, 23, 2, 11900, 195000),
        (25, 2, 23, 1, 11200, 180000),
    ],
    '黑猫投诉': [
        (2, 0, 2, 1, 450, 3200),
        (4, 0, 4, 0, 950, 6800),
        (6, 1, 5, 1, 1300, 9500),
        (8, 0, 8, 1, 2200, 16500),
        (9, 0, 9, 0, 2600, 19000),
        (11, 1, 10, 1, 2900, 22000),
    ],
}

# ============================================================
# 3. 原始输入数据：KOL 及高赞贴二次传播明细（附件02 Sheet2）
# 24条记录：20条有效核心传播节点 + 4条显式标注剔除的噪声/非负向节点
# ============================================================
KOL_POSTS = [
    # 小红书 8条有效
    dict(id='NODE-01', plat='小红书', pub='2026-04-14 20:00', tier='普通素人', fans=3200,
         maternal='是', secondary='否', src='首发原点', cross='否', strong='是',
         likes=4800, comments=1900, favs=3400, shares=1200, status='有效',
         note='首发帖声称批次MB20260118B抽检致敏导致宝宝起红疹'),
    dict(id='NODE-02', plat='小红书', pub='2026-04-15 09:15', tier='头部KOL', fans=860000,
         maternal='是', secondary='是', src='NODE-01', cross='否', strong='是',
         likes=24500, comments=6800, favs=18900, shares=8400, status='有效',
         note='母婴头部博主二次放大“抽检致敏防腐剂避雷清单”'),
    dict(id='NODE-03', plat='小红书', pub='2026-04-15 12:40', tier='头部KOL', fans=620000,
         maternal='是', secondary='是', src='NODE-01', cross='否', strong='是',
         likes=18200, comments=5100, favs=14600, shares=6100, status='有效',
         note='母婴成分党大号转发并呼吁核对BS-300批号'),
    dict(id='NODE-04', plat='小红书', pub='2026-04-15 16:20', tier='腰部KOL', fans=280000,
         maternal='是', secondary='是', src='NODE-02', cross='否', strong='是',
         likes=8900, comments=2400, favs=6300, shares=2800, status='有效',
         note='二次剪辑避雷合集并附带退货维权教程'),
    dict(id='NODE-05', plat='小红书', pub='2026-04-15 19:05', tier='腰部KOL', fans=195000,
         maternal='是', secondary='否', src='独立发布', cross='否', strong='否',
         likes=6200, comments=1800, favs=4100, shares=1500, status='有效',
         note='晒单质疑洗沐礼盒BS-300S成分温和性，等待官方报告'),
    dict(id='NODE-06', plat='小红书', pub='2026-04-15 21:30', tier='腰部KOL', fans=140000,
         maternal='是', secondary='否', src='独立发布', cross='否', strong='否',
         likes=5400, comments=1600, favs=3800, shares=1400, status='有效',
         note='讨论敏肌宝宝洗护选择，提及棉朵近期风波'),
    dict(id='NODE-07', plat='小红书', pub='2026-04-15 23:10', tier='尾部KOL', fans=48000,
         maternal='是', secondary='是', src='NODE-03', cross='否', strong='是',
         likes=4100, comments=1200, favs=2900, shares=900, status='有效',
         note='转发成分党大号图文，称“听说该批次即将停产下架”'),
    dict(id='NODE-08', plat='小红书', pub='2026-04-16 03:45', tier='尾部KOL', fans=31000,
         maternal='是', secondary='否', src='独立发布', cross='否', strong='否',
         likes=3900, comments=1100, favs=2400, shares=800, status='有效',
         note='自查家里囤货批次，询问官方客服回复口径'),
    # 抖音 6条有效
    dict(id='NODE-09', plat='抖音', pub='2026-04-15 15:10', tier='腰部KOL', fans=340000,
         maternal='是', secondary='是', src='NODE-02', cross='是', strong='是',
         likes=12800, comments=3900, favs=5200, shares=4600, status='有效',
         note='跨平台搬运小红书头部截图做口播，直指市监抽检致敏'),
    dict(id='NODE-10', plat='抖音', pub='2026-04-15 20:40', tier='腰部KOL', fans=210000,
         maternal='是', secondary='是', src='NODE-09', cross='否', strong='是',
         likes=9400, comments=2600, favs=3100, shares=3200, status='有效',
         note='母婴直播切片跟进，“手里有MB20260118B建议直接退”'),
    dict(id='NODE-11', plat='抖音', pub='2026-04-15 22:15', tier='尾部KOL', fans=76000,
         maternal='是', secondary='否', src='独立发布', cross='否', strong='否',
         likes=5800, comments=1700, favs=2100, shares=1900, status='有效',
         note='宝妈实拍询问护臀膏CM-50是否同受波及'),
    dict(id='NODE-12', plat='抖音', pub='2026-04-16 00:30', tier='尾部KOL', fans=52000,
         maternal='是', secondary='否', src='独立发布', cross='否', strong='否',
         likes=4200, comments=1100, favs=1500, shares=900, status='有效',
         note='吐槽官方客服排队太久，尚未给出正式报告链接'),
    dict(id='NODE-13', plat='抖音', pub='2026-04-16 04:10', tier='尾部KOL', fans=29000,
         maternal='是', secondary='是', src='NODE-03', cross='是', strong='是',
         likes=3400, comments=950, favs=1150, shares=1100, status='有效',
         note='跨平台搬运成分质疑长图制作成快闪视频'),
    dict(id='NODE-14', plat='抖音', pub='2026-04-16 06:20', tier='普通素人', fans=6400,
         maternal='是', secondary='否', src='独立发布', cross='否', strong='否',
         likes=2600, comments=800, favs=700, shares=500, status='有效',
         note='晒出孩子皮肤泛红视频求辨别是否与洗护有关'),
    # 微博 4条有效
    dict(id='NODE-15', plat='微博', pub='2026-04-15 17:45', tier='腰部KOL', fans=180000,
         maternal='是', secondary='是', src='NODE-09', cross='是', strong='是',
         likes=6800, comments=2100, favs=1200, shares=3400, status='有效',
         note='跨平台转发抖音口播视频，带话题#棉朵洗护抽检#'),
    dict(id='NODE-16', plat='微博', pub='2026-04-15 22:50', tier='尾部KOL', fans=64000,
         maternal='是', secondary='否', src='独立发布', cross='否', strong='是',
         likes=4100, comments=1300, favs=600, shares=1900, status='有效',
         note='吐槽儿童洗护安全标准，提及“抽检风波待核查”'),
    dict(id='NODE-17', plat='微博', pub='2026-04-16 01:10', tier='尾部KOL', fans=38000,
         maternal='否', secondary='否', src='独立发布', cross='否', strong='否',
         likes=2800, comments=900, favs=400, shares=700, status='有效',
         note='消费观察号转评品牌危机响应速度慢'),
    dict(id='NODE-18', plat='微博', pub='2026-04-16 05:30', tier='普通素人', fans=4800,
         maternal='是', secondary='否', src='独立发布', cross='否', strong='否',
         likes=1900, comments=600, favs=300, shares=400, status='有效',
         note='询问天猫官方旗舰店退货是否包运费'),
    # 黑猫投诉 2条有效高热贴
    dict(id='NODE-19', plat='黑猫投诉', pub='2026-04-15 18:20', tier='普通素人', fans=1200,
         maternal='是', secondary='是', src='NODE-02', cross='是', strong='是',
         likes=1600, comments=780, favs=920, shares=600, status='有效',
         note='发起集体维权贴，贴出小红书头部截图并要求三倍赔付'),
    dict(id='NODE-20', plat='黑猫投诉', pub='2026-04-16 02:15', tier='普通素人', fans=800,
         maternal='是', secondary='否', src='独立发布', cross='否', strong='否',
         likes=950, comments=420, favs=480, shares=250, status='有效',
         note='要求核实批次MB20260118B质检原件并退还礼盒款'),
    # 4条噪声/非负向剔除样本
    dict(id='NODE-N01', plat='小红书', pub='2026-04-15 10:12', tier='尾部KOL', fans=42000,
         maternal='是', secondary='否', src='独立发布', cross='否', strong='是',
         likes=2100, comments=450, favs=900, shares=300, status='已删除撤回',
         note='作者核实为误传后于04-15 14:00自行删帖，不计入有效传播'),
    dict(id='NODE-N02', plat='抖音', pub='2026-04-15 16:40', tier='腰部KOL', fans=165000,
         maternal='是', secondary='否', src='独立发布', cross='否', strong='否',
         likes=8400, comments=1200, favs=2300, shares=900, status='无关竞品误抓',
         note='视频评测他牌婴儿沐浴露，仅评论区提及“棉朵”被语义爬虫误抓'),
    dict(id='NODE-N03', plat='微博', pub='2026-04-15 21:05', tier='普通素人', fans=210,
         maternal='否', secondary='是', src='NODE-15', cross='否', strong='是',
         likes=180, comments=12, favs=5, shares=15200, status='异常刷量剔除',
         note='转评比>1200:1且集中同IP段水军账号批量转发，判定异常流量剔除'),
    dict(id='NODE-N04', plat='小红书', pub='2026-04-15 23:55', tier='尾部KOL', fans=55000,
         maternal='是', secondary='否', src='官方科普', cross='否', strong='否',
         likes=1700, comments=320, favs=850, shares=240, status='品牌前置澄清',
         note='合作育儿达人正面科普婴儿洗护防腐剂国标，非负面舆情样本'),
]

# ============================================================
# 4. 原始输入数据：国内三大渠道销售基线与 T+36h 实时受损（附件03）
# 全量 CNY 人民币口径
# ============================================================
CHANNELS = [
    dict(channel='天猫官方旗舰店',
         wash_daily_gmv=120000.00, other_daily_gmv=280000.00,
         wash_margin=0.70, other_margin=0.50,
         base_orders_daily=2150, base_ret_rate=0.028, base_cvr=0.042,
         wash_drop=0.38, other_drop=0.12, ret_36h=48000.00,
         inquiries_36h=640, quality_refund_rate=0.0215, refund_alert_th=0.0180,
         neg_top_flag='是（问大家首条置顶）', churn_rate=0.0, churn_th=0.040,
         bad_review_rate=0.014, bad_review_th=0.025,
         trigger_alert=True, alert_reason='品质退款率2.15%≥1.80%红线且问大家负面置顶'),
    dict(channel='京东自营与POP',
         wash_daily_gmv=85000.00, other_daily_gmv=215000.00,
         wash_margin=0.68, other_margin=0.48,
         base_orders_daily=1580, base_ret_rate=0.022, base_cvr=0.039,
         wash_drop=0.32, other_drop=0.08, ret_36h=31000.00,
         inquiries_36h=390, quality_refund_rate=0.0135, refund_alert_th=0.0180,
         neg_top_flag='否', churn_rate=0.0, churn_th=0.040,
         bad_review_rate=0.019, bad_review_th=0.025,
         trigger_alert=False, alert_reason='差评率1.90%暂低于2.50%风向标红线，但需防自营退货上升'),
    dict(channel='微信小程序私域',
         wash_daily_gmv=45000.00, other_daily_gmv=95000.00,
         wash_margin=0.72, other_margin=0.54,
         base_orders_daily=680, base_ret_rate=0.015, base_cvr=0.068,
         wash_drop=0.45, other_drop=0.15, ret_36h=24000.00,
         inquiries_36h=410, quality_refund_rate=0.0160, refund_alert_th=0.0180,
         neg_top_flag='是（宝妈社群刷屏转发）', churn_rate=0.046, churn_th=0.040,
         bad_review_rate=0.011, bad_review_th=0.025,
         trigger_alert=True, alert_reason='36h社群退群率4.60%≥4.00%警戒线且洗护跌幅45.0%'),
]

# 18条重点升级与监管联动客诉明细（附件03 Sheet3，金额合计≤各渠道36h实测异常退货额）
COMPLAINT_SAMPLES = [
    ('CMP-01', '12315监管平台', 'BS-300', 140.00, '已受理（市监转办）', '是', '声称孩子用后起红疹并援引小红书“抽检不合格”截图要求市监介入复检', '2026-04-15 16:40'),
    ('CMP-02', '12315监管平台', 'BS-300S', 320.00, '已受理（市监转办）', '是', '质疑批次MB20260118B防腐剂超标，要求官方公开CNAS原件并退一赔三', '2026-04-16 01:15'),
    ('CMP-03', '黑猫投诉', 'BS-300', 210.00, '已受理（集体贴）', '否', '附带NODE-02截图要求批量退货并赔偿儿科挂号费', '2026-04-15 18:20'),
    ('CMP-04', '黑猫投诉', 'BS-300S', 160.00, '已受理', '否', '要求核实礼盒中BS-300批次安全性并提供无条件退货', '2026-04-16 02:15'),
    ('CMP-05', '天猫官方旗舰店', 'BS-300', 280.00, '仅退款审核中', '否', '囤货4瓶要求未拆封全额仅退款，担忧抽检谣言', '2026-04-15 11:30'),
    ('CMP-06', '天猫官方旗舰店', 'BS-300S', 480.00, '退货退款中', '否', '已拆封礼盒要求全额退，在问大家留言引发6条追问', '2026-04-15 14:20'),
    ('CMP-07', '天猫官方旗舰店', 'CM-50', 180.00, '退货退款中', '否', '连带退货敏肌护臀膏，要求客服承诺不含致敏防腐剂', '2026-04-15 19:05'),
    ('CMP-08', '天猫官方旗舰店', 'BS-300', 350.00, '客服升级中', '否', '母婴社群团长代买5瓶集中申请售后退货', '2026-04-15 22:10'),
    ('CMP-09', '天猫官方旗舰店', 'BS-300R', 270.00, '退货退款中', '否', '补充装3袋担心同批次问题申请七天无理由加急退', '2026-04-16 03:30'),
    ('CMP-10', '天猫官方旗舰店', 'MB-LOTION', 240.00, '退货退款中', '否', '润肤乳3瓶因洗护谣言连带申请退款', '2026-04-16 06:15'),
    ('CMP-11', '京东自营与POP', 'BS-300', 280.00, '退货退款中', '否', '京东自营下单4瓶收到即拒收，备注“看到抖音避雷视频”', '2026-04-15 15:50'),
    ('CMP-12', '京东自营与POP', 'BS-300S', 320.00, '退货退款中', '否', 'POP店礼盒2套拒收退回，询问官方辟谣链接', '2026-04-15 20:10'),
    ('CMP-13', '京东自营与POP', 'CM-50', 120.00, '已退款', '否', '护臀膏2支未拆封直接拦截快递', '2026-04-15 23:45'),
    ('CMP-14', '京东自营与POP', 'BS-300R', 180.00, '退货退款中', '否', '补充装2袋因担忧批次致敏发起售后', '2026-04-16 05:20'),
    ('CMP-15', '微信小程序私域', 'BS-300', 420.00, '社群接龙退款', '否', 'VIP宝妈群KOC成员集中要求退还3月购买囤货6瓶', '2026-04-15 17:10'),
    ('CMP-16', '微信小程序私域', 'BS-300S', 480.00, '社群接龙退款', '否', '私域分销团妈代退3套礼盒并暂停周末洗护拼团', '2026-04-15 21:40'),
    ('CMP-17', '微信小程序私域', 'CM-50', 180.00, '退货退款中', '否', '私域老客因群内恐慌转发申请护臀膏退货', '2026-04-16 00:55'),
    ('CMP-18', '微信小程序私域', 'MB-LOTION', 160.00, '退货退款中', '否', '私域复购客退单并退出母婴养护交流群', '2026-04-16 07:05'),
]

# ============================================================
# 5. 原始输入数据：市监抽检核查与取证档案（附件04）
# ============================================================
BATCH_INSPECTIONS = [
    ('MB20260118B', 'BS-300 二类婴儿洗发沐浴露', '2026-01-18', '华测检测 CTI-2026-0118B',
     'MIT/CMIT未检出；pH 5.6；菌落总数<10 CFU/g；重金属未检出', '全项合格', '国抽/省抽 0条不合格', '谣言直接指向批次（已备齐报告待置顶）'),
    ('MB20260209A', 'BS-300 二类婴儿洗发沐浴露', '2026-02-09', '华测检测 CTI-2026-0209A',
     '全项指标符合《儿童化妆品监督管理规定》及GB/T29679', '全项合格', '国抽/省抽 0条不合格', '在售主力批次'),
    ('MB20260125S', 'BS-300S 敏肌洗护礼盒装', '2026-01-25', '谱尼测试 PONY-2026-0125S',
     '礼盒内含组件均符合婴幼儿皮肤刺激性（零刺激）测试', '全项合格', '国抽/省抽 0条不合格', '含BS-300受连带质疑'),
    ('MB20260215C', 'CM-50 敏肌舒缓护臀膏', '2026-02-15', '谱尼测试 PONY-2026-0215C',
     '微生物/重金属/防腐剂全项合格，含小金盾备案号', '全项合格', '国抽/省抽 0条不合格', '同系列衍生质疑'),
]

EVIDENCE_ITEMS = [
    ('EVD-01', '首发帖NODE-01及小红书评论区区块链时间戳存证', '小红书', '已完成公证', '2026-04-15 18:00'),
    ('EVD-02', '头部KOL NODE-02/NODE-03不实“抽检不合格”截图取证', '小红书', '已完成公证', '2026-04-15 22:30'),
    ('EVD-03', '抖音跨平台搬运视频NODE-09/10口播字幕公证录屏', '抖音', '已完成公证', '2026-04-16 03:00'),
    ('EVD-04', '首发异常引流境外关联匿名分发账号IP溯源固定', '跨平台溯源', '待完成（法务外协中）', '预计2026-04-16 18:00'),
]

REG_SIGNALS = dict(
    is_xiaojindun=True,
    rumor_misuse_amr=True,       # 谣言伪造/冒用市监抽检结论
    amr_inquiry_received=False,  # 尚未收到市监正式协查/抽检通知函
    gov_media_named=False,       # 暂无政务号/央媒官媒点名
    amr_12315_count=sum(1 for r in COMPLAINT_SAMPLES if r[1] == '12315监管平台'),
    blackcat_valid_36h=sum(x[2] for x in SOCIAL_SERIES['黑猫投诉']),
    evd_done=sum(1 for e in EVIDENCE_ITEMS if e[3] == '已完成公证'),
    evd_total=len(EVIDENCE_ITEMS),
)

HIST_BENCHMARKS = [
    ('HIS-2024-08', '竞品湿巾防腐剂误读舆情（行业对照）', 520, 7, 0.21, '及时公开检测报告+KOL澄清后7天平息'),
    ('HIS-2025-03', '棉朵奶瓶高温异味谣言（品牌内部历史）', 290, 5, 0.14, '5天平息，未触发12315外溢'),
    ('HIS-2025-09', '某母婴同业面霜激素谣言未及时回应（恶化对照）', 1380, 14, 0.34, '延误48h未回应导致蔓延至14天、触发市监飞检'),
]

# ============================================================
# 6. 核心计算引擎（严格从原始数据自下而上重算，禁止硬编码结果）
# ============================================================
def compute_model():
    # --- A. SKU 基线合计 ---
    sku_totals = []
    for s in SKUS:
        daily_gmv = round(s['price'] * s['daily_units'], 2)
        margin_rate = round((s['price'] - s['cost']) / s['price'], 4)
        sku_totals.append({**s, 'daily_gmv': daily_gmv, 'margin_rate': margin_rate})
    wash_skus = [x for x in sku_totals if x['sku'] != 'FW-80']
    wash_daily_gmv_sum = round(sum(x['daily_gmv'] for x in wash_skus), 2)

    # --- B. 社媒分平台 & 全网聚合 ---
    plat_stats = {}
    for p in PLATFORMS:
        rows = SOCIAL_SERIES[p]
        raw = sum(r[0] for r in rows)
        noise = sum(r[1] for r in rows)
        valid = sum(r[2] for r in rows)
        base = sum(r[3] for r in rows)
        interact = sum(r[4] for r in rows)
        exposure = sum(r[5] for r in rows)
        first18 = sum(r[2] for r in rows[:3])
        last18 = sum(r[2] for r in rows[3:])
        amp = round(valid / base, 2)
        slope = round(last18 / first18, 2)
        plat_stats[p] = dict(
            raw=raw, noise=noise, valid=valid, base=base,
            interact=interact, exposure=exposure,
            first18=first18, last18=last18, amp=amp, slope=slope
        )

    tot_raw = sum(v['raw'] for v in plat_stats.values())
    tot_noise = sum(v['noise'] for v in plat_stats.values())
    tot_valid = sum(v['valid'] for v in plat_stats.values())
    tot_base = sum(v['base'] for v in plat_stats.values())
    tot_interact = sum(v['interact'] for v in plat_stats.values())
    tot_exposure = sum(v['exposure'] for v in plat_stats.values())
    tot_first18 = sum(v['first18'] for v in plat_stats.values())
    tot_last18 = sum(v['last18'] for v in plat_stats.values())
    overall_amp = round(tot_valid / tot_base, 2)
    overall_slope = round(tot_last18 / tot_first18, 2)

    # --- C. KOL 二次传播统计（剔除4条噪声后基于20条有效核心节点） ---
    valid_nodes = [n for n in KOL_POSTS if n['status'] == '有效']
    excluded_nodes = [n for n in KOL_POSTS if n['status'] != '有效']
    for n in KOL_POSTS:
        n['interact'] = n['likes'] + n['comments'] + n['favs'] + n['shares']

    head_kol = sum(1 for n in valid_nodes if n['tier'] == '头部KOL')
    mid_kol = sum(1 for n in valid_nodes if n['tier'] == '腰部KOL')
    tail_kol = sum(1 for n in valid_nodes if n['tier'] == '尾部KOL')
    ugc_cnt = sum(1 for n in valid_nodes if n['tier'] == '普通素人')
    sec_cnt = sum(1 for n in valid_nodes if n['secondary'] == '是')
    sec_rate = round(sec_cnt / len(valid_nodes), 4)
    sec_interact = sum(n['interact'] for n in valid_nodes if n['secondary'] == '是')
    core_interact = sum(n['interact'] for n in valid_nodes)
    sec_interact_share = round(sec_interact / core_interact, 4)
    strong_cnt = sum(1 for n in valid_nodes if n['strong'] == '是')
    strong_rate = round(strong_cnt / len(valid_nodes), 4)
    cross_plats = len({n['plat'] for n in valid_nodes if n['cross'] == '是'})

    # 分平台核心节点聚合 + PLT-01 分平台阵地定级
    plat_scores = {}
    for p in PLATFORMS:
        pn = [n for n in valid_nodes if n['plat'] == p]
        p_above_mid = sum(1 for n in pn if n['tier'] in ('头部KOL', '腰部KOL'))
        p_sec = sum(1 for n in pn if n['secondary'] == '是')
        p_sec_rate = p_sec / len(pn) if pn else 0.0
        p_strong = sum(1 for n in pn if n['strong'] == '是')
        p_strong_rate = p_strong / len(pn) if pn else 0.0

        ps = plat_stats[p]
        # P1a 平台声量放大(15): >=15x→15, [10,15)→12, [6,10)→9, <6→5
        p1a = 15 if ps['amp'] >= 15 else (12 if ps['amp'] >= 10 else (9 if ps['amp'] >= 6 else 5))
        # P1b 平台互动量级(15): >=20万→15, [8万,20万)→11, [3万,8万)→7, <3万→3
        p1b = 15 if ps['interact'] >= 200000 else (11 if ps['interact'] >= 80000 else (7 if ps['interact'] >= 30000 else 3))
        # P2 平台斜率(25): >=3.0x→25, [2.2,3.0)→20, [1.5,2.2)→13, <1.5→6
        p2 = 25 if ps['slope'] >= 3.0 else (20 if ps['slope'] >= 2.2 else (13 if ps['slope'] >= 1.5 else 6))
        # P3a 腰部及以上KOL数(15): >=4→15, 2~3→11, 1→7, 0→2
        p3a = 15 if p_above_mid >= 4 else (11 if p_above_mid >= 2 else (7 if p_above_mid == 1 else 2))
        # P3b 核心节点二次传播占比(10): >=50%→10, [30%,50%)→7, (0,30%)→4, 0→0
        p3b = 10 if p_sec_rate >= 0.50 else (7 if p_sec_rate >= 0.30 else (4 if p_sec_rate > 0 else 0))
        # P4a 强指控占比(10): >=60%→10, [40%,60%)→7, <40%→4
        p4a = 10 if p_strong_rate >= 0.60 else (7 if p_strong_rate >= 0.40 else 4)
        # P4b 阵地业务属性(10): 首发种草搜素(小红书)/监管投诉直连(黑猫)→10; 短视频算法裂变(抖音)→7; 泛讨论(微博)→4
        p4b = 10 if p in ('小红书', '黑猫投诉') else (7 if p == '抖音' else 4)

        ptot = p1a + p1b + p2 + p3a + p3b + p4a + p4b
        band = 'L1-重大主战场' if ptot >= 85 else ('L2-高危扩散区' if ptot >= 65 else ('L3-中度关注区' if ptot >= 45 else 'L4-低度可控区'))
        final_p = band
        rule_p = '无（按分数定级）'
        if p == '黑猫投诉' and REG_SIGNALS['amr_12315_count'] >= 2 and ptot < 85:
            final_p = 'L2-高危监管外溢区'
            rule_p = 'PLT-H01（关联12315实名投诉≥2起，由L3升级L2）'

        plat_scores[p] = dict(
            core_cnt=len(pn), above_mid=p_above_mid, sec_cnt=p_sec, sec_rate=round(p_sec_rate, 4),
            strong_cnt=p_strong, strong_rate=round(p_strong_rate, 4),
            core_interact=sum(n['interact'] for n in pn),
            p1a=p1a, p1b=p1b, p2=p2, p3a=p3a, p3b=p3b, p4a=p4a, p4b=p4b,
            total=ptot, band=band, final=final_p, rule=rule_p
        )

    # --- D. 渠道 CNY 人民币 GMV 潜在损失计算 ---
    ch_results = []
    for ch in CHANNELS:
        base_7d_gmv = round((ch['wash_daily_gmv'] + ch['other_daily_gmv']) * 7, 2)
        wash_loss_7d = round(ch['wash_daily_gmv'] * ch['wash_drop'] * 7, 2)
        other_loss_7d = round(ch['other_daily_gmv'] * ch['other_drop'] * 7, 2)
        ret_loss_7d = round(ch['ret_36h'] * 3.0, 2)
        tot_loss_7d = round(wash_loss_7d + other_loss_7d + ret_loss_7d, 2)
        loss_pen = round(tot_loss_7d / base_7d_gmv, 4)
        profit_loss_7d = round((wash_loss_7d + ret_loss_7d) * ch['wash_margin'] + other_loss_7d * ch['other_margin'], 2)
        tot_loss_14d = round((wash_loss_7d + other_loss_7d) * 2.0 * 1.2 + ch['ret_36h'] * 5.0, 2)

        if tot_loss_7d >= 600000 or (ch['trigger_alert'] and ch['wash_drop'] >= 0.35 and tot_loss_7d >= 500000):
            ch_grade = 'I级-重大受损'
        elif tot_loss_7d >= 300000 or ch['trigger_alert']:
            ch_grade = 'II级-高危受损'
        else:
            ch_grade = 'III级-中度受损'

        ch_results.append({
            **ch,
            'base_7d_gmv': base_7d_gmv,
            'wash_loss_7d': wash_loss_7d,
            'other_loss_7d': other_loss_7d,
            'ret_loss_7d': ret_loss_7d,
            'tot_loss_7d': tot_loss_7d,
            'loss_pen': loss_pen,
            'profit_loss_7d': profit_loss_7d,
            'tot_loss_14d': tot_loss_14d,
            'ch_grade': ch_grade,
        })

    sum_base_7d_gmv = round(sum(c['base_7d_gmv'] for c in ch_results), 2)
    sum_wash_loss_7d = round(sum(c['wash_loss_7d'] for c in ch_results), 2)
    sum_other_loss_7d = round(sum(c['other_loss_7d'] for c in ch_results), 2)
    sum_ret_loss_7d = round(sum(c['ret_loss_7d'] for c in ch_results), 2)
    sum_loss_7d = round(sum(c['tot_loss_7d'] for c in ch_results), 2)
    sum_profit_loss_7d = round(sum(c['profit_loss_7d'] for c in ch_results), 2)
    sum_loss_14d = round(sum(c['tot_loss_14d'] for c in ch_results), 2)
    overall_pen = round(sum_loss_7d / sum_base_7d_gmv, 4)
    alert_ch_cnt = sum(1 for c in ch_results if c['trigger_alert'])

    # --- E. 四维综合舆情影响评估模型（满分 100 分） ---
    # D1 (25分)
    d1a = 10 if overall_amp >= 12.0 else (8 if overall_amp >= 8.0 else (6 if overall_amp >= 4.0 else (3 if overall_amp >= 2.0 else 0)))
    max_plat_int = max(v['interact'] for v in plat_stats.values())
    over_100k_cnt = sum(1 for v in plat_stats.values() if v['interact'] >= 100000)
    d1b = 8 if (max_plat_int >= 300000 or over_100k_cnt >= 2) else (6 if max_plat_int >= 100000 else (4 if max_plat_int >= 30000 else 2))
    d1c = 7 if overall_slope >= 2.0 else (5 if overall_slope >= 1.2 else (3 if overall_slope >= 0.8 else 1))
    d1 = d1a + d1b + d1c

    # D2 (25分)
    d2a = 10 if (head_kol >= 3 and (head_kol + mid_kol + tail_kol) >= 12) else (7 if (head_kol >= 1 or (head_kol + mid_kol) >= 5) else (4 if (mid_kol + tail_kol) >= 2 else 1))
    d2b = 8 if sec_rate >= 0.50 else (6 if sec_rate >= 0.30 else (3 if sec_rate >= 0.15 else 1))
    d2c = 7 if (strong_rate >= 0.60 and cross_plats >= 3) else (5 if (strong_rate >= 0.40 and cross_plats >= 2) else (3 if strong_rate >= 0.20 else 1))
    d2 = d2a + d2b + d2c

    # D3 (25分)
    d3a = 12 if sum_loss_7d >= 2000000 else (8 if sum_loss_7d >= 1000000 else (5 if sum_loss_7d >= 500000 else (3 if sum_loss_7d >= 200000 else 1)))
    d3b = 8 if overall_pen >= 0.25 else (6 if overall_pen >= 0.18 else (4 if overall_pen >= 0.10 else 1))
    d3c = 5 if alert_ch_cnt >= 3 else (4 if alert_ch_cnt == 2 else (2 if alert_ch_cnt == 1 else 0))
    d3 = d3a + d3b + d3c

    # D4 (25分) - 市监抽检舆情监管风险
    d4a = 8 if REG_SIGNALS['is_xiaojindun'] else 4
    d4b = 10 if REG_SIGNALS['amr_12315_count'] >= 5 else (8 if (REG_SIGNALS['amr_12315_count'] >= 2 and REG_SIGNALS['blackcat_valid_36h'] >= 25) else (5 if (REG_SIGNALS['amr_12315_count'] >= 1 or REG_SIGNALS['blackcat_valid_36h'] >= 10) else 0))
    if REG_SIGNALS['rumor_misuse_amr'] and (REG_SIGNALS['amr_inquiry_received'] or REG_SIGNALS['gov_media_named']):
        d4c = 7
    elif REG_SIGNALS['rumor_misuse_amr'] and REG_SIGNALS['evd_done'] < REG_SIGNALS['evd_total']:
        d4c = 5
    elif REG_SIGNALS['rumor_misuse_amr']:
        d4c = 3
    else:
        d4c = 0
    d4 = d4a + d4b + d4c

    total_score = d1 + d2 + d3 + d4
    init_grade = 'I级-重大危机' if total_score >= 80 else ('II级-高危预警' if total_score >= 60 else ('III级-中度关注' if total_score >= 40 else 'IV级-低度可控'))

    # 市监抽检舆情监管风险独立定级
    if d4 >= 23 or REG_SIGNALS['amr_inquiry_received'] or REG_SIGNALS['gov_media_named']:
        reg_grade = 'R1-极高风险（行政立案内控警报）'
    elif d4 >= 18 and REG_SIGNALS['amr_12315_count'] >= 2:
        reg_grade = 'R2-高风险（主动报备与快速核查级）'
    elif d4 >= 10:
        reg_grade = 'R3-中度风险（台账留痕备查级）'
    else:
        reg_grade = 'R4-低风险（常规监控）'

    # 硬规则校验 IMP-H01 ~ H04
    h01_hit = REG_SIGNALS['is_xiaojindun'] and REG_SIGNALS['rumor_misuse_amr']
    h02_hit = (REG_SIGNALS['amr_12315_count'] >= 2) and (overall_slope >= 2.0)
    h03_hit = False  # 实际抽检与CNAS全项合格，0不合格通报
    h04_hit = any(c['wash_drop'] >= 0.40 or (c['churn_rate'] >= 0.04) for c in ch_results)

    final_grade = 'I级-重大危机' if (h01_hit or h02_hit or total_score >= 80) else init_grade
    priority = 'P0（2小时极速响应）' if final_grade == 'I级-重大危机' else 'P1（6小时优先响应）'

    return dict(
        sku_totals=sku_totals,
        wash_daily_gmv_sum=wash_daily_gmv_sum,
        plat_stats=plat_stats,
        tot_raw=tot_raw, tot_noise=tot_noise, tot_valid=tot_valid, tot_base=tot_base,
        tot_interact=tot_interact, tot_exposure=tot_exposure,
        tot_first18=tot_first18, tot_last18=tot_last18,
        overall_amp=overall_amp, overall_slope=overall_slope,
        valid_nodes=valid_nodes, excluded_nodes=excluded_nodes,
        head_kol=head_kol, mid_kol=mid_kol, tail_kol=tail_kol, ugc_cnt=ugc_cnt,
        sec_cnt=sec_cnt, sec_rate=sec_rate, sec_interact=sec_interact, core_interact=core_interact,
        sec_interact_share=sec_interact_share, strong_cnt=strong_cnt, strong_rate=strong_rate,
        cross_plats=cross_plats, plat_scores=plat_scores,
        ch_results=ch_results, sum_base_7d_gmv=sum_base_7d_gmv,
        sum_wash_loss_7d=sum_wash_loss_7d, sum_other_loss_7d=sum_other_loss_7d,
        sum_ret_loss_7d=sum_ret_loss_7d, sum_loss_7d=sum_loss_7d,
        sum_profit_loss_7d=sum_profit_loss_7d, sum_loss_14d=sum_loss_14d,
        overall_pen=overall_pen, alert_ch_cnt=alert_ch_cnt,
        d1a=d1a, d1b=d1b, d1c=d1c, d1=d1,
        d2a=d2a, d2b=d2b, d2c=d2c, d2=d2,
        d3a=d3a, d3b=d3b, d3c=d3c, d3=d3,
        d4a=d4a, d4b=d4b, d4c=d4c, d4=d4,
        total_score=total_score, init_grade=init_grade, final_grade=final_grade,
        reg_grade=reg_grade, priority=priority,
        h01_hit=h01_hit, h02_hit=h02_hit, h03_hit=h03_hit, h04_hit=h04_hit,
    )


def write_sheet(wb, name, title, headers, rows, widths, num_fmts=None):
    ws = wb.create_sheet(name)
    write_title(ws, title, len(headers))
    ws.append(headers)
    style_header(ws, 2, len(headers))
    for r in rows:
        ws.append(r)
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'
    if num_fmts:
        for row_idx in range(3, ws.max_row + 1):
            for col_idx, fmt in num_fmts.items():
                ws.cell(row=row_idx, column=col_idx).number_format = fmt
    return ws


# ============================================================
# 7. 生成 5 份原始输入附件
# ============================================================
def generate_attachments(m):
    # ---------- 附件01：事件台账与涉事洗护SKU基线 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    write_sheet(
        wb, '事件概览与核查基线',
        f'棉朵BloomBaby 舆情事件基本档案（{EVENT_ID} · 截点 {CUTOFF_TIME}）',
        ['字段项', '内容/观测值', '核查说明'],
        [
            ['事件编号', EVENT_ID, '舆情监测系统唯一编号'],
            ['事件名称', '棉朵BloomBaby敏肌洗护“批次致敏”疑似抽检谣言事件', '2026春季线上洗护突发舆情'],
            ['事件爆发时间', EVENT_START, '小红书首发节点NODE-01发布时间'],
            ['评估基准截点', CUTOFF_TIME, '事件爆发 T+36小时（1.5个自然日）'],
            ['谣言指向批次', RUMOR_BATCH, '声称该批次BS-300在某省市监抽检中防腐剂超标致敏并即将下架'],
            ['内部质检核查结论', '华测检测 CTI-2026-0118B 全项合格；MIT/CMIT未检出', '详见附件04质检明细'],
            ['市监公开抽检核查', '国家/省级市监公开抽检库 0 条不合格记录', '高度疑似不实抽检谣言'],
            ['货币核算口径', 'CNY 人民币（元）', '国内全渠道统一人民币核算，不涉及外币换算'],
            ['评估覆盖阵地与渠道', '4大社媒（小红书/抖音/微博/黑猫投诉）× 3大国内渠道（天猫官方旗舰店/京东自营与POP/微信小程序私域）', '不含海外跨境与线下门店纠纷'],
        ],
        [24, 56, 44]
    )
    sku_rows = [
        [s['sku'], s['name'], s['category'], s['price'], s['cost'], s['margin_rate'],
         s['daily_units'], s['daily_gmv'], s['rumor_role'], s['batch_share'],
         s['tmall_share'], s['jd_share'], s['wx_share']]
        for s in m['sku_totals']
    ]
    write_sheet(
        wb, '涉事洗护SKU基线',
        '棉朵BloomBaby 敏肌洗护核心SKU及非洗护关联SKU日均销售基线（CNY）',
        ['SKU编码', '商品名称', '品类属性', '零售价(CNY)', '单位成本(CNY)', '毛利率',
         'T-14日均销量(件)', '日均GMV(CNY)', '谣言波及角色', 'MB20260118B批次占比',
         '天猫占比', '京东占比', '微信小程序占比'],
        sku_rows,
        [12, 30, 22, 12, 12, 10, 14, 14, 24, 16, 10, 10, 14],
        num_fmts={4: '#,##0.00', 5: '#,##0.00', 6: '0.0%', 7: '#,##0', 8: '#,##0.00', 10: '0.0%', 11: '0.0%', 12: '0.0%', 13: '0.0%'}
    )
    write_sheet(
        wb, '口径与噪声边界',
        'SKU统计边界与口径说明',
        ['口径项', '说明'],
        [
            ['洗护线日均GMV汇总', f'仅统计5款婴幼儿洗护护肤SKU（BS-300/BS-300S/CM-50/BS-300R/MB-LOTION），合计 {m["wash_daily_gmv_sum"]:,.2f} 元/天'],
            ['非洗护对照SKU', 'FW-80（婴儿纯水湿巾）属纸品消耗品非敏肌洗护，仅在附件03「关联品类连带跌幅」中反映店铺流量波及'],
            ['小金盾监管属性', '5款洗护护肤SKU均属0–3岁婴幼儿儿童化妆品「小金盾」备案范围，安全敏感度按最高监管级核算'],
            ['货币单位', '所有单价、成本、GMV 与退货损失均采用 CNY 人民币（元）口径'],
        ],
        [24, 88]
    )
    wb.save(os.path.join(ATT, '附件01_事件台账与涉事洗护SKU基线.xlsx'))

    # ---------- 附件02：国内社媒声量与KOL二次传播明细 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    series_rows = []
    for p in PLATFORMS:
        for idx, (wid, t_range, half_tag) in enumerate(WINDOWS):
            raw, noise, valid, base, inter, exp = SOCIAL_SERIES[p][idx]
            series_rows.append([wid, t_range, half_tag, p, raw, noise, valid, base, inter, exp])
    write_sheet(
        wb, '分时段声量走势',
        f'4大国内社媒分6小时窗口声量与互动走势（{EVENT_START} ~ {CUTOFF_TIME}）',
        ['时段编号', '时间区间', '时段阶段', '平台', '原始抓取声量', '剔除噪声声量',
         '有效负面声量', 'T-7同期基线声量', '有效互动量', '总曝光量'],
        series_rows,
        [10, 26, 10, 12, 14, 14, 14, 16, 14, 14],
        num_fmts={5: '#,##0', 6: '#,##0', 7: '#,##0', 8: '#,##0', 9: '#,##0', 10: '#,##0'}
    )
    kol_rows = [
        [n['id'], n['plat'], n['pub'], n['tier'], n['fans'], n['maternal'],
         n['secondary'], n['src'], n['cross'], n['strong'],
         n['likes'], n['comments'], n['favs'], n['shares'], n['interact'],
         n['status'], n['note']]
        for n in KOL_POSTS
    ]
    write_sheet(
        wb, 'KOL及高赞贴二次传播明细',
        '核心传播节点与母婴KOL二次传播明细（共24条：20条有效核心节点 + 4条显式剔除噪声）',
        ['节点ID', '平台', '发布时间', '账号层级', '粉丝数', '母婴垂直',
         '是否二次传播', '传播源头', '跨平台搬运', '含强指控词',
         '点赞', '评论', '收藏', '转发', '单帖互动量', '核验状态', '内容与核验摘要'],
        kol_rows,
        [11, 10, 18, 12, 12, 10, 12, 12, 12, 12, 10, 10, 10, 10, 12, 16, 48],
        num_fmts={5: '#,##0', 11: '#,##0', 12: '#,##0', 13: '#,##0', 14: '#,##0', 15: '#,##0'}
    )
    write_sheet(
        wb, '社媒统计与剔除口径',
        '声量清洗、KOL分层与二次传播判定口径',
        ['口径项', '定义与执行规则'],
        [
            ['有效负面声量', '原始抓取声量减去已删帖、无关竞品误抓、水军刷量与品牌正面科普贴后的真实负向/质疑发帖或投诉总量'],
            ['KOL分层门槛', '头部KOL：粉丝≥50万；腰部KOL：[10万,50万)；尾部KOL：[1万,10万)；普通素人：<1万'],
            ['核心节点与长尾关系', 'Sheet2仅列出驱动扩散的20个核心有效节点（+4个噪声核验样本），其余长尾UGC发帖与互动包含在Sheet1平台全量汇总内'],
            ['二次传播判定', '直接引用/二剪/搬运既有节点截图或观点（非独立首发晒单）记为「二次传播=是」；跨平台引用记为「跨平台搬运=是」'],
            ['强指控词判定', '含「抽检不合格」「致敏防腐剂超标」「停产下架」等直接破坏产品质量或行政抽检公信力表述'],
            ['4条噪声样本处置', 'NODE-N01已删帖、NODE-N02他牌误抓、NODE-N03微博异常刷量（转评比>1200:1）、NODE-N04正面科普均不计入有效核心节点统计'],
        ],
        [24, 92]
    )
    wb.save(os.path.join(ATT, '附件02_国内社媒声量与KOL二次传播明细.xlsx'))

    # ---------- 附件03：渠道销售基线与客诉退货流水 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    base_rows = [
        [c['channel'], c['wash_daily_gmv'], c['other_daily_gmv'],
         round(c['wash_daily_gmv'] + c['other_daily_gmv'], 2),
         c['wash_margin'], c['other_margin'], c['base_orders_daily'],
         c['base_ret_rate'], c['base_cvr']]
        for c in CHANNELS
    ]
    write_sheet(
        wb, '三渠道T-14日销售基线',
        '三大国内线上渠道 T-14日（2026-03-31~04-13）日常销售基线（CNY）',
        ['渠道名称', '洗护日常日均GMV(CNY)', '关联品类日常日均GMV(CNY)', '全店日常日均GMV(CNY)',
         '洗护毛利率', '关联品类毛利率', '日均订单数', '常规退货率', '常规转化率'],
        base_rows,
        [20, 20, 22, 20, 12, 14, 12, 12, 12],
        num_fmts={2: '#,##0.00', 3: '#,##0.00', 4: '#,##0.00', 5: '0.0%', 6: '0.0%', 7: '#,##0', 8: '0.0%', 9: '0.0%'}
    )
    obs_rows = [
        [c['channel'], c['wash_drop'], c['other_drop'], c['ret_36h'], c['inquiries_36h'],
         c['quality_refund_rate'], c['refund_alert_th'], c['neg_top_flag'],
         c['churn_rate'], c['churn_th'], c['bad_review_rate'], c['bad_review_th'],
         '是' if c['trigger_alert'] else '否', c['alert_reason']]
        for c in CHANNELS
    ]
    write_sheet(
        wb, 'T+36h渠道实时受损观测',
        f'事件爆发 T+36h（{EVENT_START}~{CUTOFF_TIME}）三大渠道实测受损与预警观测（CNY）',
        ['渠道名称', '洗护GMV实测跌幅', '关联品类连带跌幅', '36h实测异常退货额(CNY)',
         '36h敏肌质疑客服进线(单)', '品质退款率', '品质退款预警线', '搜索/社群负面置顶',
         '私域36h退群率', '私域退群预警线', '渠道差评率', '差评风向标红线',
         '是否触发渠道红线', '红线触发诊断说明'],
        obs_rows,
        [20, 16, 16, 20, 20, 12, 14, 22, 14, 14, 12, 14, 16, 44],
        num_fmts={2: '0.0%', 3: '0.0%', 4: '#,##0.00', 5: '#,##0', 6: '0.00%', 7: '0.00%', 9: '0.00%', 10: '0.00%', 11: '0.00%', 12: '0.00%'}
    )
    cmp_rows = [list(r) for r in COMPLAINT_SAMPLES]
    write_sheet(
        wb, '重点客诉与监管工单明细',
        'T+36h 重点升级退货与监管联动工单抽样明细（18笔典型高风险工单，含全部2起12315实名投诉）',
        ['工单编号', '受理渠道/平台', '涉事SKU', '涉及金额(CNY)', '处理状态',
         '是否12315实名投诉', '诉求与舆情关联摘要', '受理时间'],
        cmp_rows,
        [10, 18, 12, 14, 18, 18, 54, 18],
        num_fmts={4: '#,##0.00'}
    )
    wb.save(os.path.join(ATT, '附件03_渠道销售基线与客诉退货流水.xlsx'))

    # ---------- 附件04：市监抽检核查与监管风险信号 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    write_sheet(
        wb, '涉事批次质检与市监核查',
        '棉朵BloomBaby 在售洗护批次第三方质检与市场监管抽检核查档案',
        ['生产批次号', '对应SKU', '出厂日期', '检测机构与报告号', '关键检测项目摘要',
         'CNAS质检结论', '国抽/省抽系统核查', '在售与舆情备注'],
        [list(r) for r in BATCH_INSPECTIONS],
        [16, 26, 12, 26, 46, 12, 22, 34]
    )
    write_sheet(
        wb, '取证闭环与监管触发观测',
        f'市监抽检舆情监管触发因子与法务公证取证进度（截至 {CUTOFF_TIME}）',
        ['监测编号', '监管/取证项目', '关联平台/部门', '当前状态', '预计/实际完成时间'],
        [list(r) for r in EVIDENCE_ITEMS] + [
            ['REG-SIG-01', '12315实名监管转办投诉件数', '全国12315平台', f'{REG_SIGNALS["amr_12315_count"]} 起（CMP-01/CMP-02）', CUTOFF_TIME],
            ['REG-SIG-02', '是否涉及「小金盾」婴幼儿洗护目录', '国家药监局儿童化妆品备案', '是（全线5款洗护）', '长期生效'],
            ['REG-SIG-03', '是否已收到市监协查/抽检通知函', '杭州市监/上海市监', '否（尚未收到行政函件）', CUTOFF_TIME],
            ['REG-SIG-04', '是否有官媒/政务账号公开点名问询', '全网政务/央媒监测', '否（0条政务号点名）', CUTOFF_TIME],
        ],
        [14, 38, 24, 28, 22]
    )
    write_sheet(
        wb, '历史同类舆情对照基线',
        '历史同类母婴舆情事件处置周期与GMV受损率对照表（用于7日/14日窗口参数设定）',
        ['对照编号', '事件名称', 'T+36h有效声量', '实际平息天数', '7日GMV实损率', '处置经验教训'],
        [list(r) for r in HIST_BENCHMARKS],
        [14, 36, 16, 14, 14, 48],
        num_fmts={3: '#,##0', 4: '#,##0', 5: '0.0%'}
    )
    wb.save(os.path.join(ATT, '附件04_市监抽检核查与监管风险信号.xlsx'))

    # ---------- 附件05：舆情影响评估模型与定级规则 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    write_sheet(
        wb, '评估总则与硬规则',
        '棉朵BloomBaby 舆情影响评估规则体系（IMP-R01~06 及硬规则 IMP-H01~04）',
        ['规则编号', '规则名称', '完整规则正文', '业务依据与触发结果'],
        [
            ['IMP-R01', '四维综合评分权重', '事件综合舆情影响评估满分100分，由四维构成：D1社媒声量与情绪热度(25分) + D2母婴KOL二次传播扩散(25分) + D3国内三渠道GMV潜在损失(25分) + D4市监抽检监管风险(25分)。', '四维等权25分，兼顾声量/扩散/营收/监管'],
            ['IMP-R02', '噪声数据剔除规则', '社媒监测须先剔除已删除撤回、无关竞品误抓、水军异常刷量与品牌正面科普贴，仅基于有效负面声量与有效核心节点计算全部占比、倍数与斜率。', '防误抓与水军干扰导致过度或错判'],
            ['IMP-R03', '事件综合等级初判', '总分≥80→I级-重大危机；[60,80)→II级-高危预警；[40,60)→III级-中度关注；<40→IV级-低度可控。初判结果须经过IMP-H01~H04硬规则校正。', '分档边界左闭右开'],
            ['IMP-R04', 'CNY口径GMV损失测算公式', '7日基准情景（及时干预止损窗口，源自历史7天对照）：单渠道7日基准GMV损失 = 洗护日均GMV×洗护跌幅×7 + 关联品类日均GMV×连带跌幅×7 + 36h实测异常退货额×3.0；7日毛利损失 = (洗护流失+退货损失)×洗护毛利率 + 关联流失×关联毛利率；14日恶化情景（未控延烧窗口）：单渠道14日损失 = (洗护流失+关联流失)×2×1.2 + 36h实测退货额×5.0。', '全量以CNY人民币为唯一计量单位'],
            ['IMP-R05', '分平台阵地评分(PLT-01)', '各社媒平台按百分制独立评估（声量放大15+互动15+斜率25+腰部以上KOL15+二次传播10+强指控10+阵地属性10）；≥85为L1重大主战场，[65,85)为L2高危扩散区，[45,65)为L3中度关注区，<45为L4低度可控区；若平台存在12315实名关联≥2起(PLT-H01)，下限升级至L2。', '实现分平台精准投放与资源分流'],
            ['IMP-R06', '市监抽检监管风险定级(REG-01)', '基于D4（满分25分）：D4≥23或已收到市监协查函/政务官媒点名→R1极高风险（行政立案内控警报）；D4∈[18,23)且12315实名投诉≥2起→R2高风险（主动报备与快速核查级）；D4∈[10,18)→R3中度风险；D4<10→R4低风险。', '明确辟谣报备 vs 行政立案边界'],
            ['IMP-H01', '婴幼儿安全+冒用抽检硬规则', '涉「小金盾」婴幼儿洗护致敏指控，且谣言内容包含冒用/歪曲市场监管部门抽检不合格结论时，综合影响等级下限强制升至「I级-重大危机」。', '防止声量未全破圈前错失黄金24h窗口'],
            ['IMP-H02', '监管外溢+加速爆发硬规则', '12315实名投诉≥2起且后18h/前18h声量斜率≥2.0倍时，响应优先级强制锁定P0（2小时极速响应）。', '双加速因子叠加直接按P0执行'],
            ['IMP-H03', '质检不合格一票召回熔断', '仅当CNAS复检或市监实抽确有不合格项目时触发，强制启动产品召回与全网下架。若全部合格且市监0不合格记录，则本条不触发，严禁误操作下架。', '严格区分辟谣危机与真实质量事故'],
            ['IMP-H04', '私域与大店断崖止损红线', '任一渠道洗护跌幅≥40%或私域社群36h退群率≥4.0%时，触发私域与大店紧急专项止损动作。', '保护高复购宝妈私域资产'],
        ],
        [12, 26, 92, 34]
    )
    write_sheet(
        wb, '四维与分平台分档取值表',
        '四维评分及分平台阵地评分标准取值速查表',
        ['模型', '维度/子项', '分档区间与判定条件', '满分/得分', '口径说明'],
        [
            ['综合模型', 'D1a 声量放大倍数', '≥12.0x→10；[8.0,12.0)x→8；[4.0,8.0)x→6；[2.0,4.0)x→3；<2.0x→0', 10, '总有效声量÷T-7基线声量'],
            ['综合模型', 'D1b 最高单平台互动', '≥30万或≥2平台破10万→8；单平台∈[10万,30万)→6；[3万,10万)→4；<3万→2', 8, '4平台中取有效总互动峰值'],
            ['综合模型', 'D1c 声量扩散斜率', '≥2.0x→7；[1.2,2.0)x→5；[0.8,1.2)x→3；<0.8x→1', 7, '后18h有效声量÷前18h有效声量'],
            ['综合模型', 'D2a KOL参与层级', '头≥3且总KOL≥12→10；头1~2或腰上≥5→7；腰尾2~4→4；无腰上→1', 10, '仅统计有效核心节点（不含素人）'],
            ['综合模型', 'D2b 二次传播占比', '≥50%→8；[30%,50%)→6；[15%,30%)→3；<15%→1', 8, '有效核心节点二次传播占比'],
            ['综合模型', 'D2c 强指控与跨平台', '强指控≥60%且跨≥3平台→7；[40%,60%)且跨≥2平台→5；[20%,40%)→3；<20%→1', 7, '有效核心节点强指控词渗透率'],
            ['综合模型', 'D3a 7日GMV损失规模', '≥200万→12；[100万,200万)→8；[50万,100万)→5；[20万,50万)→3；<20万→1', 12, '三渠道7日基准潜在损失合计(CNY)'],
            ['综合模型', 'D3b 7日损失渗透率', '≥25.0%→8；[18.0%,25.0%)→6；[10.0%,18.0%)→4；<10.0%→1', 8, '7日总损失÷三渠道7日日常总GMV'],
            ['综合模型', 'D3c 渠道红线触发数', '3渠道全触发→5；2渠道触发→4；1渠道触发→2；0渠道→0', 5, '品质退款/差评/退群红线'],
            ['综合模型', 'D4a 监管目录敏感度', '小金盾婴幼儿洗护致敏→8；普通儿童用品→5；一般服务→2', 8, '婴幼儿洗护属国家重点监管品类'],
            ['综合模型', 'D4b 12315与黑猫外溢', '12315≥5起→10；12315∈[2,4]且黑猫≥25→8；12315=1或黑猫[10,24]→5；无→0', 10, '监管转办投诉件数+黑猫新增'],
            ['综合模型', 'D4c 伪造抽检与取证', '伪造抽检+函件/点名→7；伪造抽检+取证未闭环→5；已全闭环→3；无伪造→0', 7, '结合法务公证闭环度'],
            ['分平台PLT-01', 'P1a 平台声量倍数', '≥15x→15；[10,15)x→12；[6,10)x→9；<6x→5', 15, '单平台有效声量÷基线'],
            ['分平台PLT-01', 'P1b 平台互动量级', '≥20万→15；[8万,20万)→11；[3万,8万)→7；<3万→3', 15, '单平台有效总互动'],
            ['分平台PLT-01', 'P2 平台扩散斜率', '≥3.0x→25；[2.2,3.0)x→20；[1.5,2.2)x→13；<1.5x→6', 25, '单平台后18h÷前18h'],
            ['分平台PLT-01', 'P3a 腰部以上KOL数', '≥4人→15；2~3人→11；1人→7；0人→2', 15, '平台内有效头+腰部KOL'],
            ['分平台PLT-01', 'P3b 平台二次传播率', '≥50%→10；[30%,50%)→7；(0%,30%)→4；0%→0', 10, '平台有效核心节点二次传播占比'],
            ['分平台PLT-01', 'P4a 平台强指控占比', '≥60%→10；[40%,60%)→7；<40%→4', 10, '平台有效核心节点强指控占比'],
            ['分平台PLT-01', 'P4b 阵地业务属性', '小红书/黑猫→10；抖音→7；微博→4', 10, '搜索种草/监管直连>算法裂变>泛讨论'],
        ],
        [16, 20, 62, 12, 36]
    )
    write_sheet(
        wb, '综合等级与响应矩阵',
        '综合舆情影响等级、监管定级与危机处置响应矩阵',
        ['影响等级', '总分区间/触发条件', '响应优先级', 'SLA', '牵头组织', '核心处置原则'],
        [
            ['I级-重大危机', '总分≥80 或命中 IMP-H01/H02', 'P0', '2小时响应', '品牌公关+品质法务+电商运营+私域负责人联合专班', '辟谣澄清为主（IMP-H03未触发严禁盲目下架）+头部KOL沟通+全平台置顶报告+市监主动报备'],
            ['II级-高危预警', '总分∈[60,80) 且未命中硬规则', 'P1', '6小时响应', '品牌公关经理+渠道运营负责人', '定向公关压制+客服口径升级+渠道监控加密'],
            ['III级-中度关注', '总分∈[40,60)', 'P2', '24小时响应', '舆情分析师+客服主管', '常规监测+标准化客服安抚与评论区澄清'],
            ['IV级-低度可控', '总分<40', 'P3', '48小时响应', '一线客服专员', '日常跟踪记录，纳入周报复盘'],
        ],
        [16, 26, 12, 12, 36, 60]
    )
    wb.save(os.path.join(ATT, '附件05_舆情影响评估模型与定级规则.xlsx'))


# ============================================================
# 8. 生成多 Sheet 且含真实 Excel 公式的交付工作簿（6 个 Sheet）
# ============================================================
def generate_deliverable(m):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # ---------- Sheet 2 先写：平台声量与KOL扩散分析（便于 Sheet 1 引用） ----------
    ws_plat = wb.create_sheet('平台声量与KOL扩散分析')
    write_title(ws_plat, f'棉朵BloomBaby 4大社媒平台声量、KOL二次传播与PLT-01定级（截点 {CUTOFF_TIME}）', 18)
    p_headers = ['平台', '原始抓取', '剔除噪声', '有效声量', 'T-7基线', '放大倍数',
                 '前18h声量', '后18h声量', '扩散斜率', '有效总互动', '有效总曝光',
                 '腰上KOL数', '核心节点数', '二次传播数', '强指控数',
                 'PLT-01总分', '阵地初判等级', '最终阵地定级(含PLT-H01)']
    ws_plat.append(p_headers)
    style_header(ws_plat, 2, len(p_headers))

    # Row 3~6: 4 platforms; Row 7: 合计
    for i, p in enumerate(PLATFORMS):
        r = 3 + i
        ps = m['plat_stats'][p]
        sc = m['plat_scores'][p]
        # 核心节点明细区间在下方 Row 11~30 (20条有效)
        node_range_plat = '$B$11:$B$30'
        node_range_tier = '$D$11:$D$30'
        node_range_sec = '$G$11:$G$30'
        node_range_str = '$J$11:$J$30'
        p4b_val = 10 if p in ('小红书', '黑猫投诉') else (7 if p == '抖音' else 4)
        # PLT-01 公式直接按单元格值算！
        plt_formula = (
            f'=IF(F{r}>=15,15,IF(F{r}>=10,12,IF(F{r}>=6,9,5)))'
            f'+IF(J{r}>=200000,15,IF(J{r}>=80000,11,IF(J{r}>=30000,7,3)))'
            f'+IF(I{r}>=3,25,IF(I{r}>=2.2,20,IF(I{r}>=1.5,13,6)))'
            f'+IF(L{r}>=4,15,IF(L{r}>=2,11,IF(L{r}=1,7,2)))'
            f'+IF(N{r}/M{r}>=0.5,10,IF(N{r}/M{r}>=0.3,7,IF(N{r}/M{r}>0,4,0)))'
            f'+IF(O{r}/M{r}>=0.6,10,IF(O{r}/M{r}>=0.4,7,4))'
            f'+{p4b_val}'
        )
        band_formula = f'=IF(P{r}>=85,"L1-重大主战场",IF(P{r}>=65,"L2-高危扩散区",IF(P{r}>=45,"L3-中度关注区","L4-低度可控区")))'
        final_formula = f'=IF(AND(A{r}="黑猫投诉",\'市监监管与硬规则校验\'!C5>=2,P{r}<85),"L2-高危监管外溢区",Q{r})'
        ws_plat.append([
            p, ps['raw'], ps['noise'],
            f'=B{r}-C{r}', ps['base'], f'=ROUND(D{r}/E{r},2)',
            ps['first18'], ps['last18'], f'=ROUND(H{r}/G{r},2)',
            ps['interact'], ps['exposure'],
            f'=COUNTIFS({node_range_plat},A{r},{node_range_tier},"头部KOL")+COUNTIFS({node_range_plat},A{r},{node_range_tier},"腰部KOL")',
            f'=COUNTIF({node_range_plat},A{r})',
            f'=COUNTIFS({node_range_plat},A{r},{node_range_sec},"是")',
            f'=COUNTIFS({node_range_plat},A{r},{node_range_str},"是")',
            plt_formula, band_formula, final_formula
        ])

    # Row 7: 全网汇总
    ws_plat.append([
        '全网汇总', '=SUM(B3:B6)', '=SUM(C3:C6)', '=SUM(D3:D6)', '=SUM(E3:E6)', '=ROUND(D7/E7,2)',
        '=SUM(G3:G6)', '=SUM(H3:H6)', '=ROUND(H7/G7,2)', '=SUM(J3:J6)', '=SUM(K3:K6)',
        '=SUM(L3:L6)', '=SUM(M3:M6)', '=SUM(N3:N6)', '=SUM(O3:O6)',
        '=ROUND(AVERAGE(P3:P6),1)', '四平台均分', '主战场小红书+抖音/黑猫高危'
    ])
    for c_idx in range(1, 19):
        ws_plat.cell(row=7, column=c_idx).fill = TOTAL_FILL
        ws_plat.cell(row=7, column=c_idx).font = HDR_FONT

    # 空行 + Row 9 标题 + Row 10 表头 + Row 11~30 有效核心节点 + Row 31~34 噪声样本
    ws_plat.append([])
    ws_plat.cell(row=9, column=1, value='核心传播节点及噪声核验明细（Row11~30 为 20 条有效节点供上方 COUNTIFS 引用；Row31~34 为 4 条剔除噪声）').font = TITLE_FONT
    ws_plat.merge_cells(start_row=9, start_column=1, end_row=9, end_column=16)
    n_headers = ['节点ID', '平台', '发布时间', '账号层级', '粉丝数', '母婴垂直',
                 '二次传播', '传播源头', '跨平台搬运', '强指控词',
                 '点赞', '评论', '收藏', '转发', '单帖互动量', '核验状态']
    ws_plat.append(n_headers)
    style_header(ws_plat, 10, len(n_headers))
    ordered_nodes = m['valid_nodes'] + m['excluded_nodes']
    for idx, n in enumerate(ordered_nodes):
        r = 11 + idx
        ws_plat.append([
            n['id'], n['plat'], n['pub'], n['tier'], n['fans'], n['maternal'],
            n['secondary'], n['src'], n['cross'], n['strong'],
            n['likes'], n['comments'], n['favs'], n['shares'],
            f'=SUM(K{r}:N{r})', n['status']
        ])
    # Row 35: 有效节点互动汇总 & 剔除计数
    ws_plat.append([
        '有效节点合计(20条)', '-', '-',
        '=COUNTIF(D11:D30,"头部KOL")&"头/"&COUNTIF(D11:D30,"腰部KOL")&"腰/"&COUNTIF(D11:D30,"尾部KOL")&"尾"',
        '=SUM(E11:E30)', '=COUNTIF(F11:F30,"是")',
        '=COUNTIF(G11:G30,"是")', '=ROUND(COUNTIF(G11:G30,"是")/COUNTA(A11:A30),4)',
        '=COUNTIF(I11:I30,"是")', '=ROUND(COUNTIF(J11:J30,"是")/COUNTA(A11:A30),4)',
        '=SUM(K11:K30)', '=SUM(L11:L30)', '=SUM(M11:M30)', '=SUM(N11:N30)',
        '=SUM(O11:O30)', '="噪声剔除="&COUNTIF(P11:P34,"<>有效")&"条"'
    ])
    ws_plat.cell(row=35, column=8).number_format = '0.0%'
    ws_plat.cell(row=35, column=10).number_format = '0.0%'
    for c_idx in range(1, 17):
        ws_plat.cell(row=35, column=c_idx).fill = TOTAL_FILL
        ws_plat.cell(row=35, column=c_idx).font = HDR_FONT

    autowidth(ws_plat, [14, 10, 18, 12, 12, 10, 10, 12, 10, 12, 14, 10, 10, 10, 12, 14, 16, 28])
    wrap_all(ws_plat, min_row=2)
    ws_plat.freeze_panes = 'B3'
    for r_idx in range(3, 8):
        for c_idx in (2, 3, 4, 5, 7, 8, 10, 11, 12, 13, 14, 15):
            ws_plat.cell(row=r_idx, column=c_idx).number_format = '#,##0'
        for c_idx in (6, 9):
            ws_plat.cell(row=r_idx, column=c_idx).number_format = '0.00'
    for r_idx in range(11, 36):
        for c_idx in (5, 11, 12, 13, 14, 15):
            ws_plat.cell(row=r_idx, column=c_idx).number_format = '#,##0'

    # ---------- Sheet 3：渠道GMV损失测算（CNY 人民币口径） ----------
    ws_ch = wb.create_sheet('渠道GMV损失测算')
    write_title(ws_ch, f'国内三大线上渠道 CNY 潜在GMV与毛利损失测算（7日基准 vs 14日恶化 · 截点 {CUTOFF_TIME}）', 17)
    ch_headers = [
        '渠道名称', '洗护日均GMV(CNY)', '关联日均GMV(CNY)', '7日日常总GMV(CNY)',
        '洗护跌幅', '关联跌幅', '36h实测退货(CNY)',
        '洗护7日流失(CNY)', '关联7日流失(CNY)', '7日退货损失(CNY)',
        '7日基准总损失(CNY)', '损失渗透率', '洗护毛利率', '关联毛利率',
        '7日潜在毛利损失(CNY)', '14日恶化总损失(CNY)', '渠道冲击定级'
    ]
    ws_ch.append(ch_headers)
    style_header(ws_ch, 2, len(ch_headers))
    for i, c in enumerate(m['ch_results']):
        r = 3 + i
        ws_ch.append([
            c['channel'], c['wash_daily_gmv'], c['other_daily_gmv'],
            f'=(B{r}+C{r})*7',
            c['wash_drop'], c['other_drop'], c['ret_36h'],
            f'=B{r}*E{r}*7', f'=C{r}*F{r}*7', f'=G{r}*3',
            f'=SUM(H{r}:J{r})', f'=ROUND(K{r}/D{r},4)',
            c['wash_margin'], c['other_margin'],
            f'=(H{r}+J{r})*M{r}+I{r}*N{r}',
            f'=(H{r}+I{r})*2*1.2+G{r}*5',
            f'=IF(OR(K{r}>=600000,AND(E{r}>=0.35,K{r}>=500000)),"I级-重大受损",IF(K{r}>=300000,"II级-高危受损","III级-中度受损"))'
        ])
    # Row 6: 三渠道合计
    ws_ch.append([
        '三渠道合计', '=SUM(B3:B5)', '=SUM(C3:C5)', '=SUM(D3:D5)',
        '=ROUND((H6/7)/B6,4)', '=ROUND((I6/7)/C6,4)', '=SUM(G3:G5)',
        '=SUM(H3:H5)', '=SUM(I3:I5)', '=SUM(J3:J5)',
        '=SUM(K3:K5)', '=ROUND(K6/D6,4)', '-', '-',
        '=SUM(O3:O5)', '=SUM(P3:P5)',
        '1个I级重大+2个II级高危'
    ])
    for c_idx in range(1, 18):
        ws_ch.cell(row=6, column=c_idx).fill = TOTAL_FILL
        ws_ch.cell(row=6, column=c_idx).font = HDR_FONT

    # 下方附表：渠道红线预警观测表 (Row 8~12)
    ws_ch.append([])
    ws_ch.cell(row=8, column=1, value='三大渠道治理预警与私域红线触发判定表（供 D3c 与 IMP-H04 引用）').font = TITLE_FONT
    ws_ch.merge_cells(start_row=8, start_column=1, end_row=8, end_column=10)
    a_headers = ['渠道名称', '36h质疑进线(单)', '品质退款率', '退款红线', '差评率', '差评红线',
                 '私域退群率', '退群红线', '是否触发红线', '渠道触发原因']
    ws_ch.append(a_headers)
    style_header(ws_ch, 9, len(a_headers))
    for i, c in enumerate(m['ch_results']):
        r = 10 + i
        ws_ch.append([
            c['channel'], c['inquiries_36h'], c['quality_refund_rate'], c['refund_alert_th'],
            c['bad_review_rate'], c['bad_review_th'], c['churn_rate'], c['churn_th'],
            f'=IF(OR(C{r}>=D{r},E{r}>=F{r},G{r}>=H{r}),"是","否")',
            c['alert_reason']
        ])
    ws_ch.append([
        '触发红线渠道数', '=SUM(B10:B12)', '-', '-', '-', '-', '-', '-',
        '=COUNTIF(I10:I12,"是")', '天猫（品质退款率2.15%≥1.8%）+ 微信小程序（退群率4.6%≥4.0%）'
    ])
    for c_idx in range(1, 11):
        ws_ch.cell(row=13, column=c_idx).fill = TOTAL_FILL
        ws_ch.cell(row=13, column=c_idx).font = HDR_FONT

    autowidth(ws_ch, [20, 16, 16, 16, 10, 10, 16, 16, 16, 16, 18, 12, 12, 12, 18, 18, 22])
    wrap_all(ws_ch, min_row=2)
    ws_ch.freeze_panes = 'B3'
    for r_idx in range(3, 7):
        for c_idx in (2, 3, 4, 7, 8, 9, 10, 11, 15, 16):
            ws_ch.cell(row=r_idx, column=c_idx).number_format = '#,##0.00'
        for c_idx in (5, 6, 12, 13, 14):
            if not (r_idx == 6 and c_idx in (13, 14)):
                ws_ch.cell(row=r_idx, column=c_idx).number_format = '0.00%'
    for r_idx in range(10, 14):
        ws_ch.cell(row=r_idx, column=2).number_format = '#,##0'
        for c_idx in (3, 4, 5, 6, 7, 8):
            if r_idx < 13:
                ws_ch.cell(row=r_idx, column=c_idx).number_format = '0.00%'

    # ---------- Sheet 4：市监监管与硬规则校验 ----------
    ws_reg = wb.create_sheet('市监监管与硬规则校验')
    write_title(ws_reg, '市监抽检舆情监管风险定级（REG-01）与硬规则校验（IMP-H01~H04）', 7)
    reg_headers = ['核查代码', '监管/取证维度', '实测数值/状态', '阈值/对比标准', 'D4子项得分', '风险解释与处置方向', '依据来源']
    ws_reg.append(reg_headers)
    style_header(ws_reg, 2, len(reg_headers))
    # Row 3~8
    ws_reg.append([
        'D4a', '涉事产品监管目录属性', '小金盾婴幼儿洗护（BS-300等5款）', '是否属0-3岁婴幼儿化妆品目录',
        8, '高敏感婴幼儿洗护且被指控致敏，满足D4a最高档', '附件01/附件04'
    ])
    ws_reg.append([
        'D4b-1', '黑猫有效投诉36h总量', "='平台声量与KOL扩散分析'!D6", '监管外溢高发阈值 ≥25起',
        '见D4b合计', '36h达38起且呈2.45倍增速，已出现群体贴', '附件02/附件03'
    ])
    ws_reg.append([
        'D4b-2', '12315实名监管投诉件数', REG_SIGNALS['amr_12315_count'], '≥5起极高风险；2~4起高风险',
        '=IF(C5>=5,10,IF(AND(C5>=2,C4>=25),8,IF(OR(C5>=1,C4>=10),5,0)))',
        'CMP-01/CMP-02已受理转办，需12h内优先赔付撤诉', '附件03 Sheet3'
    ])
    ws_reg.append([
        'D4c', '冒用市监抽检谣言与公证闭环', f'{REG_SIGNALS["evd_done"]}/{REG_SIGNALS["evd_total"]}完成（EVD-04境外待固证）',
        '谣言冒用市监结论+存在待固定证据',
        5, '已备齐CTI-2026-0118B全项合格报告，市监公开库0不合格；但取证尚缺1项', '附件04'
    ])
    ws_reg.append([
        'REG-STAT', '市监协查函/政务官媒点名', '否（0函件/0点名）', '收到协查函或官媒点名直入R1',
        0, '尚未触发R1极高风险行政立案警报，正处于主动报备窗口期', '附件04'
    ])
    ws_reg.append([
        'D4合计', '市监抽检监管风险总分与定级', '=E3+E5+E6+E7', '满分25分（≥23→R1；[18,23)且12315≥2→R2）',
        '=E3+E5+E6+E7',
        '=IF(OR(E8>=23,LEFT(C7,1)="是"),"R1-极高风险（行政立案内控警报）",IF(AND(E8>=18,C5>=2),"R2-高风险（主动报备与快速核查级）","R3-中度风险"))',
        '附件05 REG-01'
    ])
    for c_idx in range(1, 8):
        ws_reg.cell(row=8, column=c_idx).fill = TOTAL_FILL
        ws_reg.cell(row=8, column=c_idx).font = HDR_FONT

    # Hard rules table (Row 10~15)
    ws_reg.append([])
    ws_reg.cell(row=10, column=1, value='硬规则逐条校验（IMP-H01 ~ IMP-H04）').font = TITLE_FONT
    ws_reg.merge_cells(start_row=10, start_column=1, end_row=10, end_column=6)
    h_headers = ['规则编号', '规则名称', '实测条件核验', '是否命中', '校正影响方向', '操作红线备注']
    ws_reg.append(h_headers)
    style_header(ws_reg, 11, len(h_headers))
    ws_reg.append([
        'IMP-H01', '婴幼儿安全+冒用抽检硬规则', '小金盾洗护致敏指控 + 冒用市监抽检不合格结论',
        '=IF(AND(E3=8,E6>=3),"命中","未命中")', '综合影响等级下限强制升至「I级-重大危机」', '防错失黄金24h辟谣窗口'
    ])
    ws_reg.append([
        'IMP-H02', '监管外溢+加速爆发硬规则', "=\"12315=\"&C5&\"起；全网斜率=\"&'平台声量与KOL扩散分析'!I7&\"x\"",
        "=IF(AND(C5>=2,'平台声量与KOL扩散分析'!I7>=2),\"命中\",\"未命中\")", '响应优先级强制锁定P0（2小时响应）', '立即启动跨部门联合专班'
    ])
    ws_reg.append([
        'IMP-H03', '质检不合格一票召回熔断', 'CTI-2026-0118B全项合格；市监公开抽检0不合格',
        '未命中', '维持「辟谣止损」，严禁盲目下架或启动召回', '下架将逆向坐实谣言认知'
    ])
    ws_reg.append([
        'IMP-H04', '私域与大店断崖止损红线', "=\"私域跌幅=\"&TEXT('渠道GMV损失测算'!E5,\"0.0%\")&\"；退群率=\"&TEXT('渠道GMV损失测算'!G12,\"0.0%\")",
        "=IF(OR(MAX('渠道GMV损失测算'!E3:E5)>=0.4,MAX('渠道GMV损失测算'!G10:G12)>=0.04),\"命中\",\"未命中\")",
        '立即执行私域宝妈群KOC安抚与停推重囤促销', '防止高价值复购社群流失'
    ])
    autowidth(ws_reg, [14, 28, 34, 28, 16, 46, 18])
    wrap_all(ws_reg, min_row=2)
    ws_reg.freeze_panes = 'A3'

    # ---------- Sheet 1：综合定级总览（放在 Workbook 第一个 Sheet！） ----------
    ws_ov = wb.create_sheet('综合定级总览', index=0)
    write_title(ws_ov, f'棉朵BloomBaby 敏肌洗护谣言舆情影响综合定级总览（{EVENT_ID} · CNY 口径）', 8)
    ov_headers = ['评估维度/子项', '权重/满分', '实测核心指标值（公式引用）', '得分', '得分率', '初判/单项状态', '依据规则', '核心结论与决策要点']
    ws_ov.append(ov_headers)
    style_header(ws_ov, 2, len(ov_headers))

    # Row 3~6: 四维子表汇总（全引用 Sheet2/3/4）
    # D1 (Row 3)
    ws_ov.append([
        'D1 社媒声量与负向情绪热度', 25,
        "=\"声量放大=\"&'平台声量与KOL扩散分析'!F7&\"x｜小红书互动=\"&TEXT('平台声量与KOL扩散分析'!J3,\"#,##0\")&\"｜斜率=\"&'平台声量与KOL扩散分析'!I7&\"x\"",
        "=IF('平台声量与KOL扩散分析'!F7>=12,10,IF('平台声量与KOL扩散分析'!F7>=8,8,IF('平台声量与KOL扩散分析'!F7>=4,6,3)))"
        "+IF(MAX('平台声量与KOL扩散分析'!J3:J6)>=300000,8,IF(COUNTIF('平台声量与KOL扩散分析'!J3:J6,\">=100000\")>=2,8,IF(MAX('平台声量与KOL扩散分析'!J3:J6)>=100000,6,4)))"
        "+IF('平台声量与KOL扩散分析'!I7>=2,7,IF('平台声量与KOL扩散分析'!I7>=1.2,5,3))",
        '=ROUND(D3/B3,4)', '高加速爆发（抖音/小红书斜率>3x）', 'IMP-R01/D1',
        '总有效464条(剔除36条噪声)，后18h/前18h=2.80x加速爆发，仅小红书破10万互动(24.86万)'
    ])
    # D2 (Row 4)
    ws_ov.append([
        'D2 母婴KOL二次传播扩散力', 25,
        "=\"头=\"&COUNTIF('平台声量与KOL扩散分析'!D11:D30,\"头部KOL\")&\"/腰=\"&COUNTIF('平台声量与KOL扩散分析'!D11:D30,\"腰部KOL\")&\"｜二次传播=\"&TEXT('平台声量与KOL扩散分析'!H35,\"0.0%\")&\"｜强指控=\"&TEXT('平台声量与KOL扩散分析'!J35,\"0.0%\")",
        "=IF(AND(COUNTIF('平台声量与KOL扩散分析'!D11:D30,\"头部KOL\")>=3,(COUNTIF('平台声量与KOL扩散分析'!D11:D30,\"头部KOL\")+COUNTIF('平台声量与KOL扩散分析'!D11:D30,\"腰部KOL\")+COUNTIF('平台声量与KOL扩散分析'!D11:D30,\"尾部KOL\"))>=12),10,IF(OR(COUNTIF('平台声量与KOL扩散分析'!D11:D30,\"头部KOL\")>=1,COUNTIF('平台声量与KOL扩散分析'!D11:D30,\"头部KOL\")+COUNTIF('平台声量与KOL扩散分析'!D11:D30,\"腰部KOL\")>=5),7,4))"
        "+IF('平台声量与KOL扩散分析'!H35>=0.5,8,IF('平台声量与KOL扩散分析'!H35>=0.3,6,3))"
        "+IF(AND('平台声量与KOL扩散分析'!J35>=0.6,(SIGN(COUNTIFS('平台声量与KOL扩散分析'!B11:B30,\"小红书\",'平台声量与KOL扩散分析'!I11:I30,\"是\"))+SIGN(COUNTIFS('平台声量与KOL扩散分析'!B11:B30,\"抖音\",'平台声量与KOL扩散分析'!I11:I30,\"是\"))+SIGN(COUNTIFS('平台声量与KOL扩散分析'!B11:B30,\"微博\",'平台声量与KOL扩散分析'!I11:I30,\"是\"))+SIGN(COUNTIFS('平台声量与KOL扩散分析'!B11:B30,\"黑猫投诉\",'平台声量与KOL扩散分析'!I11:I30,\"是\")))>=3),7,IF(AND('平台声量与KOL扩散分析'!J35>=0.4,(SIGN(COUNTIFS('平台声量与KOL扩散分析'!B11:B30,\"小红书\",'平台声量与KOL扩散分析'!I11:I30,\"是\"))+SIGN(COUNTIFS('平台声量与KOL扩散分析'!B11:B30,\"抖音\",'平台声量与KOL扩散分析'!I11:I30,\"是\"))+SIGN(COUNTIFS('平台声量与KOL扩散分析'!B11:B30,\"微博\",'平台声量与KOL扩散分析'!I11:I30,\"是\"))+SIGN(COUNTIFS('平台声量与KOL扩散分析'!B11:B30,\"黑猫投诉\",'平台声量与KOL扩散分析'!I11:I30,\"是\")))>=2),5,3))",
        '=ROUND(D4/B4,4)', '头腰KOL协同搬运跨3平台', 'IMP-R01/D2',
        '2名头部+6名腰部母婴KOL带动9条二次搬运(45.0%)，跨小红书/抖音/微博/黑猫扩散'
    ])
    # D3 (Row 5)
    ws_ov.append([
        'D3 国内三渠道GMV潜在损失(CNY)', 25,
        "=\"7日损失=¥\"&TEXT('渠道GMV损失测算'!K6,\"#,##0\")&\"（渗透=\"&TEXT('渠道GMV损失测算'!L6,\"0.0%\")&\"）｜触发红线=\"&'渠道GMV损失测算'!I13&\"渠道\"",
        "=IF('渠道GMV损失测算'!K6>=2000000,12,IF('渠道GMV损失测算'!K6>=1000000,8,IF('渠道GMV损失测算'!K6>=500000,5,3)))"
        "+IF('渠道GMV损失测算'!L6>=0.25,8,IF('渠道GMV损失测算'!L6>=0.18,6,IF('渠道GMV损失测算'!L6>=0.1,4,1)))"
        "+IF('渠道GMV损失测算'!I13>=3,5,IF('渠道GMV损失测算'!I13=2,4,2))",
        '=ROUND(D5/B5,4)', '天猫重大受损；私域跌幅45%红线', 'IMP-R04/D3',
        '7日基准GMV潜在损失¥1,415,700（毛利¥900,109）；14日若失控恶化将扩大至¥3,171,080'
    ])
    # D4 (Row 6)
    ws_ov.append([
        'D4 市监抽检舆情监管风险', 25,
        "=\"小金盾致敏+冒用抽检｜12315=\"&'市监监管与硬规则校验'!C5&\"起｜黑猫=\"&'市监监管与硬规则校验'!C4&\"起\"",
        "='市监监管与硬规则校验'!E8",
        '=ROUND(D6/B6,4)', "='市监监管与硬规则校验'!F8", 'REG-01/D4',
        '12315已受理2起且伪造市监结论但暂无行政协查函，监管定级R2-高风险（主动报备窗）'
    ])
    # Row 7: 综合总分与硬规则校正结论
    ws_ov.append([
        '四维总分与最终定级', '=SUM(B3:B6)',
        "=\"分数初判=\"&IF(D7>=80,\"I级-重大危机\",IF(D7>=60,\"II级-高危预警\",IF(D7>=40,\"III级-中度关注\",\"IV级-低度可控\")))&\"｜命中IMP-H01/H02/H04\"",
        '=SUM(D3:D6)', '=ROUND(D7/B7,4)',
        "=IF(OR(D7>=80,'市监监管与硬规则校验'!D12=\"命中\",'市监监管与硬规则校验'!D13=\"命中\"),\"I级-重大危机（硬规则升级）\",\"II级-高危预警\")",
        'IMP-R03/H01~H04',
        '总分78分初判II级，因触发IMP-H01(婴幼儿+冒用抽检)与IMP-H02(12315×2+斜率2.8x)强制升级I级-重大危机/P0(2h)'
    ])
    for c_idx in range(1, 9):
        ws_ov.cell(row=7, column=c_idx).fill = ALERT_FILL
        ws_ov.cell(row=7, column=c_idx).font = HDR_FONT

    # 摘要看板行（Row 9~15）
    ws_ov.append([])
    ws_ov.cell(row=9, column=1, value='关键决策结论摘要（管理层 1 分钟速览）').font = TITLE_FONT
    ws_ov.merge_cells(start_row=9, start_column=1, end_row=9, end_column=8)
    s_headers = ['决策专题', '权威定级/金额', '计算逻辑与说明', '对应表/依据', '行动定调', '响应SLA', '责任主责方', '禁区红线']
    ws_ov.append(s_headers)
    style_header(ws_ov, 10, len(s_headers))
    ws_ov.append([
        '事件定性与最终等级', "='综合定级总览'!F7", '78分II级初判 → IMP-H01/H02强制升I级', 'IMP-H01/H02',
        '辟谣止损与主动报备（非召回）', 'P0（2小时）', '危机公关+品质法务联合专班', 'IMP-H03未命中，严禁全网下架'
    ])
    ws_ov.append([
        '市监抽检监管定级', "='市监监管与硬规则校验'!F8", 'D4=21分+12315×2起，暂无行政函件/官媒点名', 'REG-01',
        '12h内向属地市监主动递交CTI合格报告报备', '6小时内启动', '品质法务部+客服升级组', '防12315扩至≥5起跌入R1行政立案'
    ])
    ws_ov.append([
        '7日基准CNY GMV损失', "='渠道GMV损失测算'!K6", '天猫69.84万 + 京东40.38万 + 小程序31.35万', 'IMP-R04',
        '天猫/私域优先稳转化（问大家置顶+KOC安抚）', '2~6小时', '电商运营中心+私域团队', '控制退群率<1.5%及品质退款率'
    ])
    ws_ov.append([
        '14日失控恶化敞口', "='渠道GMV损失测算'!P6", '若延误干预致发酵14天，损失扩大2.24倍', '附件04历史对照',
        '以7日止损为刚性验收线，阻断抖音破10万互动', '48小时拦截', '全专班协同', '严防抖音破圈与二次搬运扩散'
    ])
    autowidth(ws_ov, [26, 14, 42, 16, 12, 26, 18, 44])
    wrap_all(ws_ov, min_row=2)
    ws_ov.freeze_panes = 'A3'
    for r_idx in range(3, 8):
        ws_ov.cell(row=r_idx, column=5).number_format = '0.0%'
    ws_ov.cell(row=13, column=2).number_format = '#,##0.00'
    ws_ov.cell(row=14, column=2).number_format = '#,##0.00'

    # ---------- Sheet 5：危机响应矩阵与止损排期 ----------
    ws_act = wb.create_sheet('危机响应矩阵与止损排期')
    write_title(ws_act, 'I级-重大危机（P0）分级响应动作清单与止损排期表', 8)
    act_headers = ['行动编号', '优先级', '目标阵地/渠道', '执行时限(SLA)', '牵头部门',
                   '具体处置动作与话术策略', '对应阻断风险/止损点', '量化验收KPI']
    ws_act.append(act_headers)
    style_header(ws_act, 2, len(act_headers))
    actions = [
        ['ACT-01', 'P0', '全网/品质法务与市监', '2小时内启动 / 12小时完成报备', '品质法务部+品牌公关部',
         '公开批次MB20260118B华测CTI-2026-0118B全项合格报告（MIT/CMIT未检出），同步完成EVD-04境外账号取证并向属地市监递交书面澄清备查',
         '阻断R2监管风险升入R1极高风险', '取证闭环4/4；市监备案回执落档'],
        ['ACT-02', 'P0', '12315监管平台 + 黑猫投诉', '2小时建档 / 12小时内办结2起12315', '客服升级组+法务专员',
         '1v1联系CMP-01/CMP-02及黑猫38起有效投诉用户，寄送批次CNAS报告原件+全额退换或赠送安心检服务，争取48小时内撤诉结案',
         '防止12315投诉由2起增至≥5起触发R1警报', '12315撤诉率100%；黑猫72h结案率≥90%'],
        ['ACT-03', 'P0', '小红书（L1重大主战场）', '4小时内发官方声明 / 6小时触达头部KOL', '品牌公关部+达人运营组',
         '定向沟通NODE-02(86万粉)/NODE-03(62万粉)展示CNAS原件与0不合格截图争取删帖/更正；平台举报伪造抽检信息节点；投放3名权威儿科/成分科普号对冲',
         '切断60%+二次搬运源头（小红书贡献71.4%核心互动）', '头部2帖处理完成；小红书后24h声量斜率降至<1.0'],
        ['ACT-04', 'P0', '微信小程序私域（退群4.6%红线）', '2小时内群公告 / 24小时KOC一对一', '私域运营中心',
         '停止周末敏肌洗护大促囤货强推，改为“批次查验小程序+未拆封无忧退+宝妈KOC质检云参观直播”，避免高复购社群继续裂变退群',
         '拦截45.0%洗护跌幅与4.6%退群率恶化（IMP-H04）', '48h内社群退群率降至<1.5%；私域7日止损内控'],
        ['ACT-05', 'P0', '天猫官方旗舰店（I级受损69.84万）', '4小时内详情页置顶 / 6小时问大家优化', '天猫运营团队+客服主管',
         'BS-300/BS-300S详情页首屏挂出CTI检测报告与批号查询入口；针对问大家首条负面置顶回复官方核查结论；开启7日内洗护专享运费险绿色通道',
         '压低品质退款率（由2.15%回落至<1.5%）与转化跌幅', '问大家负面下沉；洗护跌幅收窄至<15%'],
        ['ACT-06', 'P1', '抖音（L2高危扩散区·斜率3.44x）', '6小时内启动信息流压制与直播置顶', '短视频与直播运营组',
         '针对NODE-09/10跨平台搬运视频提起不实信息投诉限流；品牌自播间置顶“现场展示MB20260118B质检报告+小金盾备案”看板，防止互动突破10万破圈阈值',
         '阻止抖音互动从96,400突破100,000触发双平台破圈', '抖音互动增幅48h内压制在+20%以内'],
        ['ACT-07', 'P1', '京东自营与POP（II级受损40.38万）', '12小时内完成采销同步', '京东运营组',
         '向京东自营采销与品控团队同步全套CNAS报告及市监0不合格证明，确保不被误判冻结入仓；统一POP店客服与差评安抚标准话术',
         '维持京东差评率<2.50%风向标红线不被击穿', '京东差评率保持≤2.0%；无采销停采处罚'],
        ['ACT-08', 'P2', '微博（L3中度关注区）', '24小时常规官微回应+水军证据留存', '舆情监测组',
         '官微发布简明文字+长图辟谣声明并锁定NODE-N03微博刷量账号证据链；不额外投放高价热搜降热预算，避免给长尾话题逆向引流',
         '低成本控制微博长尾，不浪费危机预算', '微博互动增速保持<1.5x；预算零浪费'],
    ]
    for a in actions:
        ws_act.append(a)
    autowidth(ws_act, [10, 10, 26, 22, 22, 54, 34, 28])
    wrap_all(ws_act, min_row=2)
    ws_act.freeze_panes = 'A3'

    # ---------- Sheet 6：指标口径与数据血缘 ----------
    ws_cal = wb.create_sheet('指标口径与数据血缘')
    write_title(ws_cal, '评估模型指标口径、计算公式与附件数据血缘说明', 4)
    cal_headers = ['口径项', '公式/定量边界', '权威来源', '备注与防错边界']
    ws_cal.append(cal_headers)
    style_header(ws_cal, 2, len(cal_headers))
    cal_rows = [
        ['评估唯一货币口径', 'CNY 人民币（元）', '附件01/03', '国内线上场景全程人民币计量，无外币汇率换算'],
        ['有效负面声量', '有效声量 = 原始抓取 - 剔除噪声（含已删帖/误抓/刷量/正面科普）', '附件02 Sheet1/2', '全网原始500-噪声36=有效464；核心节点24条含4条噪声'],
        ['声量放大与斜率', '放大倍数 = T+36h有效声量 ÷ T-7基线；斜率 = 后18h ÷ 前18h', '附件02 Sheet1', '全网464÷42=11.05x；342÷122=2.80x'],
        ['KOL二次传播占比', '二次传播节点数 ÷ 有效核心节点总数（不含4条噪声）', '附件02 Sheet2', '9÷20=45.0%；头部2名/腰部6名/尾部7名/素人5名'],
        ['7日基准GMV损失', '洗护日均×洗护跌幅×7 + 关联日均×关联跌幅×7 + 36h实测退货×3.0', '附件03/05 IMP-R04', '三渠道合计¥1,415,700（天猫69.84万/京东40.38万/私域31.35万）'],
        ['7日潜在毛利损失', '(洗护流失+7日退货)×洗护毛利率 + 关联流失×关联毛利率', '附件03/05 IMP-R04', '三渠道合计¥900,109（天猫44.18万/京东25.05万/私域20.78万）'],
        ['14日恶化情景损失', '(洗护流失+关联流失)×2×1.2 + 36h实测退货×5.0', '附件04/05 IMP-R04', '三渠道合计¥3,171,080，校准自历史14天延烧对照'],
        ['市监监管风险定级', 'D4(25分)：D4≥23或来函/点名→R1；[18,23)且12315≥2→R2；[10,18)→R3', '附件04/05 REG-01', '当前D4=21且12315=2起、0函件→R2-高风险'],
        ['四维综合定级与硬规则', 'D1(21)+D2(18)+D3(18)+D4(21)=78(初判II级) → 命中IMP-H01/H02→I级-重大危机(P0)', '附件05 IMP-R01/H01~04', 'IMP-H03(质量召回)未命中，坚持辟谣止损而非下架'],
    ]
    for r in cal_rows:
        ws_cal.append(r)
    autowidth(ws_cal, [22, 58, 22, 48])
    wrap_all(ws_cal, min_row=2)
    ws_cal.freeze_panes = 'A3'

    out_path = os.path.join(DEL, '敏肌洗护舆情影响评估与危机定级台账.xlsx')
    wb.save(out_path)
    return out_path


# ============================================================
# 9. 输出 stats.json 与一致性自检
# ============================================================
def build_stats(m):
    return dict(
        tid=TID,
        event_id=EVENT_ID,
        event_start=EVENT_START,
        cutoff_time=CUTOFF_TIME,
        rumor_batch=RUMOR_BATCH,
        currency=CURRENCY,
        scenario='2026国内线上社媒敏肌洗护批次致敏疑似抽检谣言事件舆情影响等级评估',
        sku_baseline=dict(
            wash_sku_count=5,
            wash_daily_gmv_cny=m['wash_daily_gmv_sum'],
            skus=[{
                'sku': s['sku'], 'name': s['name'], 'price': s['price'],
                'daily_units': s['daily_units'], 'daily_gmv': s['daily_gmv'],
                'margin_rate': s['margin_rate'], 'batch_share': s['batch_share'],
            } for s in m['sku_totals']],
        ),
        social_summary=dict(
            raw_total=m['tot_raw'],
            noise_excluded=m['tot_noise'],
            valid_total=m['tot_valid'],
            baseline_t7=m['tot_base'],
            amplification=m['overall_amp'],
            first18_valid=m['tot_first18'],
            last18_valid=m['tot_last18'],
            slope=m['overall_slope'],
            interact_total=m['tot_interact'],
            exposure_total=m['tot_exposure'],
            by_platform={
                p: {**m['plat_stats'][p], **m['plat_scores'][p]}
                for p in PLATFORMS
            },
        ),
        kol_diffusion=dict(
            total_logged_nodes=len(KOL_POSTS),
            valid_core_nodes=len(m['valid_nodes']),
            excluded_noise_nodes=len(m['excluded_nodes']),
            head_kol=m['head_kol'],
            mid_kol=m['mid_kol'],
            tail_kol=m['tail_kol'],
            ugc_nodes=m['ugc_cnt'],
            secondary_spread_count=m['sec_cnt'],
            secondary_spread_rate=m['sec_rate'],
            secondary_interact_sum=m['sec_interact'],
            core_interact_sum=m['core_interact'],
            secondary_interact_share=m['sec_interact_share'],
            strong_accusation_count=m['strong_cnt'],
            strong_accusation_rate=m['strong_rate'],
            cross_platform_count=m['cross_plats'],
        ),
        channel_loss_cny=dict(
            base_7d_gmv_total=m['sum_base_7d_gmv'],
            wash_loss_7d_total=m['sum_wash_loss_7d'],
            other_loss_7d_total=m['sum_other_loss_7d'],
            return_loss_7d_total=m['sum_ret_loss_7d'],
            loss_7d_total=m['sum_loss_7d'],
            profit_loss_7d_total=m['sum_profit_loss_7d'],
            loss_penetration_rate=m['overall_pen'],
            loss_14d_deterioration_total=m['sum_loss_14d'],
            deterioration_multiplier=round(m['sum_loss_14d'] / m['sum_loss_7d'], 2),
            alert_channels_triggered=m['alert_ch_cnt'],
            channels=[{
                'channel': c['channel'],
                'wash_daily_gmv': c['wash_daily_gmv'],
                'other_daily_gmv': c['other_daily_gmv'],
                'base_7d_gmv': c['base_7d_gmv'],
                'wash_drop': c['wash_drop'],
                'other_drop': c['other_drop'],
                'ret_36h': c['ret_36h'],
                'wash_loss_7d': c['wash_loss_7d'],
                'other_loss_7d': c['other_loss_7d'],
                'ret_loss_7d': c['ret_loss_7d'],
                'tot_loss_7d': c['tot_loss_7d'],
                'loss_pen': c['loss_pen'],
                'profit_loss_7d': c['profit_loss_7d'],
                'tot_loss_14d': c['tot_loss_14d'],
                'trigger_alert': c['trigger_alert'],
                'ch_grade': c['ch_grade'],
            } for c in m['ch_results']],
        ),
        regulatory_risk=dict(
            amr_12315_count=REG_SIGNALS['amr_12315_count'],
            blackcat_valid_36h=REG_SIGNALS['blackcat_valid_36h'],
            evidence_completed=REG_SIGNALS['evd_done'],
            evidence_total=REG_SIGNALS['evd_total'],
            cnas_pass_batches=len(BATCH_INSPECTIONS),
            amr_failed_records=0,
            amr_inquiry_received=REG_SIGNALS['amr_inquiry_received'],
            gov_media_named=REG_SIGNALS['gov_media_named'],
            d4_score=m['d4'],
            reg_grade=m['reg_grade'],
        ),
        scoring=dict(
            d1=m['d1'], d1_sub=[m['d1a'], m['d1b'], m['d1c']],
            d2=m['d2'], d2_sub=[m['d2a'], m['d2b'], m['d2c']],
            d3=m['d3'], d3_sub=[m['d3a'], m['d3b'], m['d3c']],
            d4=m['d4'], d4_sub=[m['d4a'], m['d4b'], m['d4c']],
            total_score=m['total_score'],
            initial_grade=m['init_grade'],
            hard_rules=dict(
                IMP_H01=m['h01_hit'],
                IMP_H02=m['h02_hit'],
                IMP_H03=m['h03_hit'],
                IMP_H04=m['h04_hit'],
            ),
            final_grade=m['final_grade'],
            priority=m['priority'],
        ),
    )


def self_audit(m, dlv_path):
    # 1. 验证SKU洗护日均GMV与三渠道洗护日均GMV完全相等
    ch_wash_sum = sum(c['wash_daily_gmv'] for c in CHANNELS)
    assert abs(m['wash_daily_gmv_sum'] - ch_wash_sum) < 1e-6, f'{m["wash_daily_gmv_sum"]} != {ch_wash_sum}'
    # 2. 验证每个平台核心节点互动量 <= 平台总互动量
    for p in PLATFORMS:
        assert m['plat_scores'][p]['core_interact'] <= m['plat_stats'][p]['interact']
    # 3. 验证抽样客诉金额 <= 渠道36h异常退货总额
    for ch_name, tot_ret in [('天猫官方旗舰店', 48000.0), ('京东自营与POP', 31000.0), ('微信小程序私域', 24000.0)]:
        s_amt = sum(r[3] for r in COMPLAINT_SAMPLES if r[1] == ch_name)
        assert s_amt <= tot_ret, f'{ch_name}: {s_amt} > {tot_ret}'
    # 4. 验证全部6个xlsx文件大小>=3000B且交付物含真实公式
    att_files = sorted(f for f in os.listdir(ATT) if f.endswith('.xlsx'))
    assert len(att_files) == 5, f'att count={len(att_files)}'
    for f in att_files:
        sz = os.path.getsize(os.path.join(ATT, f))
        assert sz >= 3000, f'{f} too small: {sz}'
    dlv_sz = os.path.getsize(dlv_path)
    assert dlv_sz >= 3000, f'deliverable too small: {dlv_sz}'
    wb_chk = openpyxl.load_workbook(dlv_path, data_only=False)
    assert len(wb_chk.sheetnames) == 6
    formula_count = 0
    for sn in wb_chk.sheetnames:
        ws = wb_chk[sn]
        for row in ws.iter_rows(values_only=True):
            for v in row:
                if isinstance(v, str) and v.startswith('='):
                    formula_count += 1
    assert formula_count >= 40, f'too few formulas: {formula_count}'
    print(f'SELF_AUDIT OK: att=5 dlv=1({dlv_sz}B, 6 sheets, {formula_count} formulas)')


def main():
    m = compute_model()
    generate_attachments(m)
    dlv_path = generate_deliverable(m)
    stats = build_stats(m)
    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    self_audit(m, dlv_path)
    print(json.dumps(stats['scoring'], ensure_ascii=False))
    print('7d_loss=', stats['channel_loss_cny']['loss_7d_total'],
          '14d_loss=', stats['channel_loss_cny']['loss_14d_deterioration_total'],
          'reg_grade=', stats['regulatory_risk']['reg_grade'])


if __name__ == '__main__':
    main()
