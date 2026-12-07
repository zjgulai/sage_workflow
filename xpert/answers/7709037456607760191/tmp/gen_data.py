#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037456607760191 商家分层经营工作流 > 诊断商家增长瓶颈（P1，meta_hit=true）
场景：棉朵BloomBaby严选开放平台 / 棉朵BloomBaby商家运营中心（基准时间 2025-11-18，近90天窗口 2025-08-20~2025-11-17）
聚焦：22家腰部成熟存量商家（入驻 >12 个月，MB-201~MB-222）GMV停滞与复购/客单天花板突破诊断。
与同 s3 姊妹题差异：
  - T1 (7709037445800054582)：新入驻冷启动商家（入驻30-180天，24家）破冰诊断；
  - T3 (7709037461356285737)：双11大促复盘暨双12重点商家（20家）爆发力与履约承压诊断；
  - 本题 T2 (7709037456607760191)：腰部成熟存量商家（入驻>12个月，22家）存量结构健康、隐性衰老识别、
    复购断层/货品老化/付费依赖/品退泄漏归因与优先级排序、价格虚标/好评返现/质检红线冻结、
    私域/组合装/新品测款/止损改造策略与年度改造预算池（¥380,000.00）分配。
产出：attachments/ 5份xlsx + deliverables/ 1份xlsx + tmp/stats.json
全部派生指标、分层、瓶颈归因、合规分数与策略预算均由原始底表经 MID-01~08 程序化复算。
"""
import json
import os
import sys
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from xlsx_common import style_header, autowidth, wrap_all  # noqa: F401

TID = "7709037456607760191"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF = "2025-11-18"
WINDOW_CUR = "2025-08-20~2025-11-17"
WINDOW_QOQ = "2025-05-22~2025-08-19"
WINDOW_YOY = "2024-08-20~2024-11-17"
PERIODS = [
    ("P1", "2025-08-20~2025-09-18"),
    ("P2", "2025-09-19~2025-10-18"),
    ("P3", "2025-10-19~2025-11-17"),
]

# 年度腰部改造预算池参数（MID-08，在附件05显式声明）
ANNUAL_POOL_TOTAL = 1200000.00
POOL_USED_Q1_Q3 = 750000.00
POOL_REMAINING = 450000.00


def r2(val):
    return float(Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def r1(val):
    return float(Decimal(str(val)).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))


# ============ 1. 类目经营基准（附件03） ============
# (类目, 基准复购率%, 基准UPT, 基准新品动销占比%, 付费ROI盈亏平衡线, 品退率红线%, 参考毛利率%)
CAT_BENCH = {
    "纸尿裤":   dict(rep=42.0, upt=2.20, new_sku=16.0, roi=2.60, qual_ret=1.80, gp_ref=28.0),
    "奶粉":     dict(rep=45.0, upt=2.10, new_sku=12.0, roi=2.80, qual_ret=1.50, gp_ref=24.0),
    "辅食":     dict(rep=36.0, upt=2.60, new_sku=18.0, roi=2.40, qual_ret=2.00, gp_ref=34.0),
    "喂养":     dict(rep=26.0, upt=1.85, new_sku=20.0, roi=2.50, qual_ret=2.20, gp_ref=38.0),
    "洗护":     dict(rep=32.0, upt=2.00, new_sku=18.0, roi=2.30, qual_ret=2.20, gp_ref=42.0),
    "玩具":     dict(rep=20.0, upt=1.65, new_sku=24.0, roi=2.20, qual_ret=2.60, gp_ref=40.0),
    "出行装备": dict(rep=15.0, upt=1.25, new_sku=20.0, roi=2.40, qual_ret=2.50, gp_ref=32.0),
}

# 瓶颈恢复弹性因子（MID-06）与配合度系数（附件04/MID-06）
BOTTLE_ELAST = {"B1": 0.50, "B2": 0.40, "B3": 0.55, "B4": 0.45}
COOP_COEF = {"A": 1.20, "B": 1.00, "C": 0.75}
TIER_ORDER = ["M1 准标杆跃迁层", "M2 稳健腰部层", "M3 停滞下滑层", "M4 预警清退层"]

# 扶持策略成本矩阵与增效转化因子（MID-08，在附件05显式定义）
STRAT_META = {
    "S1": dict(
        name="S1 私域会员复购工具+复购返券",
        target_b="B1",
        cost_by_tier={"M1 准标杆跃迁层": 28000.0, "M2 稳健腰部层": 22000.0, "M3 停滞下滑层": 18000.0},
        no_private_addon=4000.0,
        capture_rate=0.50,
        action_tpl="开通企业微信会员复购触达SOP，叠加满减复购返券与积分提醒，重点唤醒沉睡90天老客",
    ),
    "S2": dict(
        name="S2 大包装/礼盒连带组合装补贴",
        target_b="B2_连带",
        cost_by_tier={"M1 准标杆跃迁层": 26000.0, "M2 稳健腰部层": 20000.0, "M3 停滞下滑层": 16000.0},
        no_private_addon=0.0,
        capture_rate=0.25,
        action_tpl="重构量贩大包装与场景礼盒SKU，配置跨件满折补贴与详情页搭配购动线",
    ),
    "S3": dict(
        name="S3 新品首发测款流量扶持",
        target_b="B2_新品",
        cost_by_tier={"M1 准标杆跃迁层": 30000.0, "M2 稳健腰部层": 24000.0, "M3 停滞下滑层": 18000.0},
        no_private_addon=0.0,
        capture_rate=0.45,
        action_tpl="给予新品冷启测款流量券与母婴垂类试用测评资源，淘汰滞销老品腾挪货架曝光",
    ),
    "S4": dict(
        name="S4 低ROI止损减投改造",
        target_b="B3",
        cost_by_tier={"M1 准标杆跃迁层": 8000.0, "M2 稳健腰部层": 8000.0, "M3 停滞下滑层": 12000.0},
        no_private_addon=0.0,
        capture_rate=0.50,
        action_tpl="关停ROI低于盈亏平衡线的泛词付费计划，重配人群精准包并承接自然搜索与老客复购",
    ),
}


# ============ 2. 22家腰部成熟商家原始设计参数（将拆分生成原始账期/货品/会员/稽查底表） ============
# 为确保100%可复算，下面定义每家商家的原始底表构造种子，生成离散的 P1/P2/P3 账期行与 3 类货品行，
# 随后所有指标、分层、瓶颈、权重、策略、预算全部直接从生成的原始底表行重算！
MERCHANT_SEEDS = [
    # --- M1 准标杆跃迁层 (4家) ---
    dict(
        mid="MB-201", name="柔羽护童官方旗舰店", cat="纸尿裤", mode="品牌授权旗舰",
        join_date="2023-07-10", join_m=28, hist_tier="M1", owner="林若溪",
        coop="A", priv_on=True, bundle_ready=True, new_ready=True,
        sku_note="NB-DB01/NB-DB02 护臀组合装已跑通，新品透气拉拉裤动销良性",
        hist_remark="连续4季保持M1，老客复购高，近90天无合规异常，待Q1评审晋升S级",
        # 90天原始量（严格拆分为P1/P2/P3及3类SKU）
        new_gmv=1920000, old_gmv=2520000, new_gp=460800, old_gp=831600,
        orders=19300, units=44390, new_sku_gmv=840000, bundle_gmv=1420000,
        skus=(8, 18, 6), active_skus=(8, 16, 6),
        paid_gmv=1240000, ad_spend=390000, ret_amt=142000, qual_ret=44000,
        yoy_gmv=3650000, yoy_old_gmv=2080000, qoq_gmv=4120000, qoq_orders=18200,
        open_mem=16500, rep_mem=7590, coupon_ord=4210, wecom_mem=9800,
    ),
    dict(
        mid="MB-202", name="优倍瑞营养专卖店", cat="奶粉", mode="联营专卖",
        join_date="2023-01-15", join_m=34, hist_tier="M1", owner="林若溪",
        coop="A", priv_on=True, bundle_ready=True, new_ready=True,
        sku_note="储备待发新品：NP-F3 有机A2蛋白3段900g（已完成质检备案）",
        hist_remark="9月曾有1起大促延迟发货告警扣8分并已整改闭环；新品上新滞后靠老段位吃老本",
        new_gmv=1780000, old_gmv=2300000, new_gp=356000, old_gp=644000,
        orders=11800, units=26200, new_sku_gmv=265000, bundle_gmv=1180000,
        skus=(6, 12, 3), active_skus=(6, 11, 2),
        paid_gmv=1180000, ad_spend=380000, ret_amt=122000, qual_ret=36000,
        yoy_gmv=3450000, yoy_old_gmv=1980000, qoq_gmv=3850000, qoq_orders=11200,
        open_mem=14200, rep_mem=6674, coupon_ord=3680, wecom_mem=8100,
    ),
    dict(
        mid="MB-203", name="麦田初味母婴严选店", cat="辅食", mode="严选经销",
        join_date="2023-11-08", join_m=24, hist_tier="M1", owner="陈思宇",
        coop="A", priv_on=True, bundle_ready=True, new_ready=True,
        sku_note="具备高铁米粉+果泥组合礼盒包（FP-02+FN-06）供应链条码",
        hist_remark="新品开发节奏快，但单瓶装为主导致UPT明显低于辅食类目均值",
        new_gmv=1480000, old_gmv=1880000, new_gp=444000, old_gp=714400,
        orders=28000, units=56000, new_sku_gmv=672000, bundle_gmv=420000,
        skus=(9, 20, 7), active_skus=(9, 17, 6),
        paid_gmv=1080000, ad_spend=400000, ret_amt=118000, qual_ret=40000,
        yoy_gmv=2820000, yoy_old_gmv=1610000, qoq_gmv=3150000, qoq_orders=26100,
        open_mem=18000, rep_mem=6660, coupon_ord=3400, wecom_mem=7600,
    ),
    dict(
        mid="MB-204", name="舒润星护童旗舰店", cat="洗护", mode="品牌授权旗舰",
        join_date="2023-09-12", join_m=26, hist_tier="M2", owner="陈思宇",
        coop="B", priv_on=False, bundle_ready=True, new_ready=True,
        sku_note="BS-300 洗发沐浴+CM-50 护臀膏正装稳定，尚未搭建企微会员复购池",
        hist_remark="由M2跃升至M1门槛，老客单次毛利高但90天复购频次掉队（未开通私域工具）",
        new_gmv=1450000, old_gmv=1730000, new_gp=478500, old_gp=795800,
        orders=21200, units=44520, new_sku_gmv=588000, bundle_gmv=760000,
        skus=(7, 15, 5), active_skus=(7, 13, 5),
        paid_gmv=1020000, ad_spend=390000, ret_amt=138000, qual_ret=48000,
        yoy_gmv=2730000, yoy_old_gmv=1520000, qoq_gmv=2960000, qoq_orders=19900,
        open_mem=16000, rep_mem=4000, coupon_ord=1950, wecom_mem=2200,
    ),

    # --- M2 稳健腰部层 (6家) ---
    dict(
        mid="MB-205", name="云朵棉品生活馆", cat="纸尿裤", mode="严选经销",
        join_date="2024-01-18", join_m=22, hist_tier="M2", owner="林若溪",
        coop="A", priv_on=False, bundle_ready=True, new_ready=True,
        sku_note="可快速上线2箱装+湿巾FW-80连带量贩包；未开通企微会员自动触达",
        hist_remark="整体稳健，但90天复购率跌破纸尿裤35.7%警示线且UPT仅1.76",
        new_gmv=1210000, old_gmv=1310000, new_gp=278300, old_gp=406100,
        orders=14000, units=24640, new_sku_gmv=428000, bundle_gmv=390000,
        skus=(6, 14, 4), active_skus=(6, 12, 4),
        paid_gmv=860000, ad_spend=295000, ret_amt=116000, qual_ret=31000,
        yoy_gmv=2338000, yoy_old_gmv=1380000, qoq_gmv=2460000, qoq_orders=13800,
        open_mem=12000, rep_mem=3960, coupon_ord=1600, wecom_mem=1800,
    ),
    dict(
        mid="MB-206", name="亲哺时光喂养旗舰店", cat="喂养", mode="品牌授权旗舰",
        join_date="2023-05-20", join_m=30, hist_tier="M2", owner="周子昂",
        coop="A", priv_on=True, bundle_ready=True, new_ready=True,
        sku_note="储备新品：BF-300 防胀气PPSU宽口奶瓶；礼盒装可配BF-150+SC-250吸管杯",
        hist_remark="经典奶瓶老品销量稳定，但新品占比仅9.2%且缺乏组合装拉升UPT",
        new_gmv=1050000, old_gmv=1230000, new_gp=336000, old_gp=492000,
        orders=16200, units=24300, new_sku_gmv=210000, bundle_gmv=280000,
        skus=(8, 16, 2), active_skus=(7, 13, 2),
        paid_gmv=760000, ad_spend=280000, ret_amt=112000, qual_ret=36000,
        yoy_gmv=2146000, yoy_old_gmv=1160000, qoq_gmv=2210000, qoq_orders=15900,
        open_mem=11000, rep_mem=2970, coupon_ord=1850, wecom_mem=5200,
    ),
    dict(
        mid="MB-207", name="趣玩木马早教店", cat="玩具", mode="严选经销",
        join_date="2024-04-06", join_m=19, hist_tier="M2", owner="周子昂",
        coop="B", priv_on=True, bundle_ready=True, new_ready=True,
        sku_note="TK-100 早教积木与SW-60感统球热销，近90天新投放广撒词拖低ROI",
        hist_remark="同比仍有+9.4%增长，但老客复购断层且付费广告ROI仅1.88低于2.20盈亏线",
        new_gmv=920000, old_gmv=940000, new_gp=285200, old_gp=385400,
        orders=13800, units=24150, new_sku_gmv=465000, bundle_gmv=510000,
        skus=(7, 15, 6), active_skus=(7, 12, 5),
        paid_gmv=790000, ad_spend=420000, ret_amt=104000, qual_ret=35000,
        yoy_gmv=1700000, yoy_old_gmv=1090000, qoq_gmv=1820000, qoq_orders=13500,
        open_mem=9500, rep_mem=1425, coupon_ord=920, wecom_mem=3900,
    ),
    dict(
        mid="MB-208", name="安行宝贝出行旗舰店", cat="出行装备", mode="品牌授权旗舰",
        join_date="2022-11-11", join_m=36, hist_tier="M2", owner="林若溪",
        coop="B", priv_on=True, bundle_ready=True, new_ready=True,
        sku_note="储备新品：BB-1200 超轻登机折叠车；近期推车卡扣运输磕碰推高品退率",
        hist_remark="Q3/Q4质检抽检合格，但客诉品退率达3.1%高于出行类目红线2.5%，需前置整改",
        new_gmv=1320000, old_gmv=1440000, new_gp=356400, old_gp=489600,
        orders=3450, units=4485, new_sku_gmv=290000, bundle_gmv=580000,
        skus=(6, 11, 2), active_skus=(6, 10, 2),
        paid_gmv=920000, ad_spend=335000, ret_amt=235000, qual_ret=86000,
        yoy_gmv=2634000, yoy_old_gmv=1370000, qoq_gmv=2700000, qoq_orders=3400,
        open_mem=6200, rep_mem=992, coupon_ord=740, wecom_mem=3100,
    ),
    dict(
        mid="MB-209", name="禾谷初膳辅食馆", cat="辅食", mode="联营专卖",
        join_date="2024-03-14", join_m=20, hist_tier="M2", owner="陈思宇",
        coop="B", priv_on=False, bundle_ready=True, new_ready=True,
        sku_note="辅食油/佐餐粉单品多，未接入私域复购月龄分段提醒工具",
        hist_remark="新品及连带表现正常，核心卡点是宝宝换段期未承接导致复购率跌至26.5%",
        new_gmv=820000, old_gmv=920000, new_gp=246000, old_gp=349600,
        orders=16000, units=40000, new_sku_gmv=340000, bundle_gmv=510000,
        skus=(7, 16, 5), active_skus=(7, 14, 4),
        paid_gmv=580000, ad_spend=210000, ret_amt=78000, qual_ret=24000,
        yoy_gmv=1655000, yoy_old_gmv=1060000, qoq_gmv=1710000, qoq_orders=15800,
        open_mem=10000, rep_mem=2650, coupon_ord=1150, wecom_mem=1900,
    ),
    dict(
        mid="MB-210", name="暖阳乳业授权店", cat="奶粉", mode="品牌授权旗舰",
        join_date="2023-03-22", join_m=32, hist_tier="M2", owner="林若溪",
        coop="B", priv_on=True, bundle_ready=True, new_ready=False,
        sku_note="大罐装3罐礼盒尚待包材设计，常规2段/3段老客稳定但站外拉新ROI仅2.25",
        hist_remark="表面增速+3.4%，老客YoY微增（未触发隐性衰老），但付费ROI偏低且UPT仅1.68",
        new_gmv=1160000, old_gmv=1480000, new_gp=232000, old_gp=400000,
        orders=7600, units=12768, new_sku_gmv=345000, bundle_gmv=320000,
        skus=(5, 11, 3), active_skus=(5, 10, 3),
        paid_gmv=1080000, ad_spend=480000, ret_amt=98000, qual_ret=29000,
        yoy_gmv=2553000, yoy_old_gmv=1440000, qoq_gmv=2610000, qoq_orders=7450,
        open_mem=9200, rep_mem=4232, coupon_ord=2480, wecom_mem=5400,
    ),

    # --- M3 停滞下滑层 (8家：含3家 MID-03 隐性衰老强制降档 + 5家显性停滞下滑) ---
    # 隐性衰老组 1 (MB-211)
    dict(
        mid="MB-211", name="绵绵柔护纸尿裤店", cat="纸尿裤", mode="联营专卖",
        join_date="2023-08-25", join_m=27, hist_tier="M2", owner="周子昂",
        coop="A", priv_on=False, bundle_ready=True, new_ready=True,
        sku_note="未启用企微会员体系；过度买直通车泛词冲量掩盖了老客16.5%的萎缩",
        hist_remark="MID-03典型隐性衰老：总GMV同比+2.4%看似平稳，老客GMV同比-16.5%、付费占比52.1%、ROI 1.95",
        new_gmv=1240000, old_gmv=1100000, new_gp=223200, old_gp=330000,
        orders=13000, units=28600, new_sku_gmv=390000, bundle_gmv=620000,
        skus=(7, 14, 4), active_skus=(7, 12, 4),
        paid_gmv=1220000, ad_spend=625000, ret_amt=128000, qual_ret=34000,
        yoy_gmv=2285000, yoy_old_gmv=1317000, qoq_gmv=2320000, qoq_orders=12800,
        open_mem=11500, rep_mem=3450, coupon_ord=1100, wecom_mem=1200,
    ),
    # 隐性衰老组 2 (MB-212)
    dict(
        mid="MB-212", name="贝适吸喂喂养专卖", cat="喂养", mode="联营专卖",
        join_date="2023-10-14", join_m=25, hist_tier="M2", owner="陈思宇",
        coop="B", priv_on=False, bundle_ready=True, new_ready=True,
        sku_note="储备新品：SC-320 保温吸管杯；目前靠高额信息流广告维系表面+1.2%增长",
        hist_remark="MID-03典型隐性衰老：总GMV同比+1.2%，老客GMV同比-19.2%、付费占比55.9%、ROI 1.80、新品占比仅8.8%",
        new_gmv=1140000, old_gmv=900000, new_gp=273600, old_gp=351000,
        orders=14800, units=22200, new_sku_gmv=180000, bundle_gmv=290000,
        skus=(8, 15, 2), active_skus=(7, 11, 2),
        paid_gmv=1140000, ad_spend=633000, ret_amt=118000, qual_ret=35000,
        yoy_gmv=2016000, yoy_old_gmv=1114000, qoq_gmv=2030000, qoq_orders=14600,
        open_mem=10200, rep_mem=1836, coupon_ord=760, wecom_mem=1400,
    ),
    # 隐性衰老组 3 (MB-213)
    dict(
        mid="MB-213", name="洁诺童肌洗护馆", cat="洗护", mode="严选经销",
        join_date="2024-02-09", join_m=21, hist_tier="M2", owner="周子昂",
        coop="B", priv_on=False, bundle_ready=True, new_ready=False,
        sku_note="核心洁面泡泡压泵漏液导致品退3.1%，老客流失后改买付费流量硬撑",
        hist_remark="MID-03典型隐性衰老：总GMV同比-1.8%，老客GMV同比-14.8%、付费占比48.8%、ROI 1.72",
        new_gmv=920000, old_gmv=760000, new_gp=276000, old_gp=319200,
        orders=12000, units=24000, new_sku_gmv=310000, bundle_gmv=410000,
        skus=(6, 13, 4), active_skus=(6, 10, 4),
        paid_gmv=820000, ad_spend=476000, ret_amt=165000, qual_ret=52000,
        yoy_gmv=1711000, yoy_old_gmv=892000, qoq_gmv=1700000, qoq_orders=11900,
        open_mem=9000, rep_mem=1980, coupon_ord=820, wecom_mem=1100,
    ),
    # 显性停滞/下滑组 (MB-214 ~ MB-218)
    dict(
        mid="MB-214", name="乐智拼搭玩具店", cat="玩具", mode="严选经销",
        join_date="2024-05-12", join_m=18, hist_tier="M3", owner="陈思宇",
        coop="B", priv_on=True, bundle_ready=True, new_ready=True,
        sku_note="储备新品：TK-200 磁力片百变礼盒；老品积木迭代慢、礼盒组货滞后",
        hist_remark="连带率UPT仅1.32且新品占比11.5%，老客复购断层导致整体同比下滑6.8%",
        new_gmv=760000, old_gmv=710000, new_gp=243200, old_gp=298200,
        orders=10500, units=13860, new_sku_gmv=169000, bundle_gmv=210000,
        skus=(6, 16, 2), active_skus=(5, 11, 2),
        paid_gmv=460000, ad_spend=190000, ret_amt=98000, qual_ret=31000,
        yoy_gmv=1577000, yoy_old_gmv=810000, qoq_gmv=1530000, qoq_orders=10600,
        open_mem=8400, rep_mem=1176, coupon_ord=640, wecom_mem=2900,
    ),
    dict(
        mid="MB-215", name="轻旅童车专营店", cat="出行装备", mode="联营专卖",
        join_date="2023-04-02", join_m=31, hist_tier="M3", owner="林若溪",
        coop="B", priv_on=True, bundle_ready=False, new_ready=True,
        sku_note="储备新品：CS-260 双向折叠安全座椅；外箱缓冲不足导致品退率3.6%",
        hist_remark="老款推车生命周期老化、新品匮乏，叠加运输破损品退偏高与广告低效",
        new_gmv=1040000, old_gmv=910000, new_gp=249600, old_gp=300300,
        orders=2500, units=3125, new_sku_gmv=195000, bundle_gmv=280000,
        skus=(5, 10, 2), active_skus=(4, 7, 1),
        paid_gmv=820000, ad_spend=410000, ret_amt=215000, qual_ret=70200,
        yoy_gmv=2129000, yoy_old_gmv=950000, qoq_gmv=2050000, qoq_orders=2580,
        open_mem=5100, rep_mem=765, coupon_ord=380, wecom_mem=2100,
    ),
    dict(
        mid="MB-216", name="臻乳牧场专卖店", cat="奶粉", mode="严选经销",
        join_date="2023-06-18", join_m=29, hist_tier="M3", owner="林若溪",
        coop="C", priv_on=False, bundle_ready=True, new_ready=False,
        sku_note="仅售单罐装缺少多罐囤货优惠组，未接入私域；配合度偏低",
        hist_remark="9月曾因详情页营养参数描述瑕疵+发货延迟累计扣18分(均已关闭，合规分82)；复购与UPT双弱",
        new_gmv=790000, old_gmv=770000, new_gp=158000, old_gp=200200,
        orders=5000, units=7800, new_sku_gmv=210000, bundle_gmv=160000,
        skus=(5, 9, 2), active_skus=(5, 8, 2),
        paid_gmv=510000, ad_spend=175000, ret_amt=76000, qual_ret=19000,
        yoy_gmv=1681000, yoy_old_gmv=890000, qoq_gmv=1620000, qoq_orders=5150,
        open_mem=7600, rep_mem=2432, coupon_ord=690, wecom_mem=800,
    ),
    dict(
        mid="MB-217", name="小勺子辅食工坊", cat="辅食", mode="严选经销",
        join_date="2024-08-05", join_m=15, hist_tier="M3", owner="陈思宇",
        coop="C", priv_on=False, bundle_ready=True, new_ready=True,
        sku_note="具备果泥6连包条件与待发新品谷物泡芙；近期胀袋客诉推高品退至2.8%",
        hist_remark="月均GMV 43万低于M2门槛，且复购、连带、新品与品退四项指标多点承压",
        new_gmv=660000, old_gmv=630000, new_gp=178200, old_gp=233100,
        orders=11500, units=22425, new_sku_gmv=135000, bundle_gmv=180000,
        skus=(6, 13, 2), active_skus=(5, 9, 1),
        paid_gmv=410000, ad_spend=160000, ret_amt=118000, qual_ret=36200,
        yoy_gmv=1337000, yoy_old_gmv=720000, qoq_gmv=1320000, qoq_orders=11600,
        open_mem=7800, rep_mem=1950, coupon_ord=540, wecom_mem=700,
    ),
    dict(
        mid="MB-218", name="温润喂养优选店", cat="喂养", mode="严选经销",
        join_date="2024-07-11", join_m=16, hist_tier="M3", owner="周子昂",
        coop="B", priv_on=True, bundle_ready=True, new_ready=True,
        sku_note="储备新品：PT-05 智能调奶恒温壶；前期降价促销导致ASP环比下降9.4%",
        hist_remark="降价冲量伴随付费ROI仅1.82远低于2.50盈亏线，新品及连带同步偏低",
        new_gmv=820000, old_gmv=710000, new_gp=229600, old_gp=262700,
        orders=12800, units=18560, new_sku_gmv=165000, bundle_gmv=195000,
        skus=(6, 12, 2), active_skus=(5, 10, 2),
        paid_gmv=720000, ad_spend=395000, ret_amt=96000, qual_ret=28000,
        yoy_gmv=1692000, yoy_old_gmv=760000, qoq_gmv=1610000, qoq_orders=12200,
        open_mem=6800, rep_mem=1768, coupon_ord=810, wecom_mem=2500,
    ),

    # --- M4 预警清退层 (4家：3家合规红线一票否决 + 1家纯经营恶化) ---
    dict(
        mid="MB-219", name="星童启蒙玩具店", cat="玩具", mode="严选经销",
        join_date="2023-12-05", join_m=23, hist_tier="M2", owner="周子昂",
        coop="B", priv_on=True, bundle_ready=True, new_ready=True,
        sku_note="原具M2体量与+5.8%增速，但双11前7天虚标原价打折触犯价格秩序红线",
        hist_remark="R-PRICE价格虚标打折未整改（扣30分，合规分70），一票否决强制降M4冻结扶持",
        new_gmv=1050000, old_gmv=1110000, new_gp=367500, old_gp=466200,
        orders=15400, units=26180, new_sku_gmv=520000, bundle_gmv=640000,
        skus=(7, 15, 5), active_skus=(7, 13, 5),
        paid_gmv=780000, ad_spend=330000, ret_amt=124000, qual_ret=42000,
        yoy_gmv=2042000, yoy_old_gmv=1060000, qoq_gmv=2110000, qoq_orders=15000,
        open_mem=9800, rep_mem=2058, coupon_ord=1120, wecom_mem=4100,
    ),
    dict(
        mid="MB-220", name="娇嫩肌洗护旗舰店", cat="洗护", mode="品牌授权旗舰",
        join_date="2023-09-28", join_m=26, hist_tier="M2", owner="陈思宇",
        coop="C", priv_on=True, bundle_ready=True, new_ready=False,
        sku_note="Q4洗护专项抽检显示婴儿氨基酸沐浴露批次菌落指标不合格，已下架涉事批次待复检",
        hist_remark="R-QUAL季度质检抽检不合格（扣35分，合规分65），安全红线降权50%并冻结补贴",
        new_gmv=940000, old_gmv=980000, new_gp=329000, old_gp=411600,
        orders=14000, units=26600, new_sku_gmv=240000, bundle_gmv=350000,
        skus=(6, 13, 3), active_skus=(5, 10, 2),
        paid_gmv=740000, ad_spend=360000, ret_amt=260000, qual_ret=118000,
        yoy_gmv=2004000, yoy_old_gmv=1080000, qoq_gmv=2050000, qoq_orders=14500,
        open_mem=10500, rep_mem=2730, coupon_ord=910, wecom_mem=3200,
    ),
    dict(
        mid="MB-221", name="畅舒倍纸尿裤专卖", cat="纸尿裤", mode="联营专卖",
        join_date="2024-03-01", join_m=20, hist_tier="M3", owner="林若溪",
        coop="C", priv_on=False, bundle_ready=True, new_ready=True,
        sku_note="暗访抽检发现包裹夹带「扫码五星好评返现5元」卡片且客服话术引导刷评",
        hist_remark="R-REVIEW隐蔽好评返现/引导刷评（扣25分+一般发货扣5分，合规分70），降M4冻结激励",
        new_gmv=910000, old_gmv=860000, new_gp=200200, old_gp=249400,
        orders=9800, units=18620, new_sku_gmv=210000, bundle_gmv=310000,
        skus=(6, 12, 3), active_skus=(5, 10, 2),
        paid_gmv=890000, ad_spend=410000, ret_amt=146000, qual_ret=41000,
        yoy_gmv=1885000, yoy_old_gmv=990000, qoq_gmv=1840000, qoq_orders=10100,
        open_mem=9400, rep_mem=3008, coupon_ord=520, wecom_mem=900,
    ),
    dict(
        mid="MB-222", name="悠行童车经销店", cat="出行装备", mode="严选经销",
        join_date="2024-09-10", join_m=14, hist_tier="M3", owner="周子昂",
        coop="C", priv_on=False, bundle_ready=False, new_ready=False,
        sku_note="老款手推车严重滞销且售后返修高，净退货率达16.4%且同比暴跌21.4%",
        hist_remark="无合规红线但经营指标触及清退线（月均GMV 34万<40万且YoY -21.4%<-15%，净退货率>=15%）",
        new_gmv=540000, old_gmv=480000, new_gp=129600, old_gp=144000,
        orders=1360, units=1564, new_sku_gmv=95000, bundle_gmv=110000,
        skus=(4, 9, 1), active_skus=(3, 5, 1),
        paid_gmv=520000, ad_spend=275000, ret_amt=167280, qual_ret=54000,
        yoy_gmv=1298000, yoy_old_gmv=620000, qoq_gmv=1160000, qoq_orders=1480,
        open_mem=3800, rep_mem=380, coupon_ord=110, wecom_mem=300,
    ),
]


# ============ 3. 生成原始底表：3账期成交明细 + 3类SKU货品明细 + 合规稽查台账 ============
def split3(total, w=(0.29, 0.31, 0.40)):
    """整数/两位小数精确三分且保证和严格等于 total。"""
    p1 = round(total * w[0])
    p2 = round(total * w[1])
    p3 = total - p1 - p2
    return (p1, p2, p3)


def build_raw_tables():
    billing_rows = []
    sku_rows = []
    for idx, m in enumerate(MERCHANT_SEEDS):
        mid = m["mid"]
        # 略微差异化各商家的月度节奏权重，保持双11期(P3)占比合理
        w_p = (0.28, 0.31, 0.41) if idx % 2 == 0 else (0.30, 0.30, 0.40)
        ng = split3(m["new_gmv"], w_p)
        og = split3(m["old_gmv"], w_p)
        ngp = split3(m["new_gp"], w_p)
        ogp = split3(m["old_gp"], w_p)
        ords = split3(m["orders"], w_p)
        unts = split3(m["units"], w_p)
        pgmv = split3(m["paid_gmv"], w_p)
        adsp = split3(m["ad_spend"], w_p)
        ret = split3(m["ret_amt"], w_p)
        qret = split3(m["qual_ret"], w_p)
        for pi, (pcode, prange) in enumerate(PERIODS):
            billing_rows.append(dict(
                mid=mid, period=pcode, prange=prange,
                new_gmv=float(ng[pi]), old_gmv=float(og[pi]),
                pay_gmv=float(ng[pi] + og[pi]),
                new_gp=float(ngp[pi]), old_gp=float(ogp[pi]),
                orders=int(ords[pi]), units=int(unts[pi]),
                paid_gmv=float(pgmv[pi]), ad_spend=float(adsp[pi]),
                ret_amt=float(ret[pi]), qual_ret=float(qret[pi]),
            ))
        # 拆分货品生命周期 3 行：常青爆款 / 常规老品 / 近90天新品（保证总GMV与总件数严格对账！）
        tot_gmv = m["new_gmv"] + m["old_gmv"]
        new_sku_gmv = m["new_sku_gmv"]
        rem_gmv = tot_gmv - new_sku_gmv
        ever_gmv = round(rem_gmv * 0.58)
        reg_gmv = rem_gmv - ever_gmv
        # 件数按GMV近似比例拆分且和严格等于 m['units']
        u_new = round(m["units"] * (new_sku_gmv / tot_gmv))
        u_ever = round((m["units"] - u_new) * 0.56)
        u_reg = m["units"] - u_new - u_ever
        # 礼盒/大包装GMV归入常青爆款和常规老品
        bg_ever = round(m["bundle_gmv"] * 0.65)
        bg_reg = m["bundle_gmv"] - bg_ever
        tiers = [
            ("常青爆款", m["skus"][0], m["active_skus"][0], u_ever, ever_gmv, bg_ever),
            ("常规老品", m["skus"][1], m["active_skus"][1], u_reg, reg_gmv, bg_reg),
            ("近90天新品", m["skus"][2], m["active_skus"][2], u_new, new_sku_gmv, 0),
        ]
        for ltype, s_cnt, a_cnt, u_cnt, g_val, b_val in tiers:
            sku_rows.append(dict(
                mid=mid, lifecycle=ltype,
                on_shelf_skus=int(s_cnt), active_skus=int(a_cnt),
                units=int(u_cnt), gmv=float(g_val), bundle_gmv=float(b_val),
            ))
    return billing_rows, sku_rows


# 合规稽查与季度质检抽检台账（附件03 Sheet3，每家均有记录，红线/已闭环扣分真实可溯）
INSPECTIONS = [
    ("INS-2501", "MB-201", "2025-10-12", "季度质量抽检", "纸尿裤批次Q4抽检", "正常", 0, "否", "已关闭", "荧光剂/吸水性/微生物全项合格"),
    ("INS-2502", "MB-202", "2025-09-18", "常规经营合规", "大促发货时效核验", "一般违规-发货延迟轻微告警", 8, "否", "已关闭", "9月促销单日揽收轻微超时，已于09-25补齐运力整改关闭"),
    ("INS-2503", "MB-202", "2025-10-20", "季度质量抽检", "奶粉罐体密封与营养标签", "正常", 0, "否", "已关闭", "三方CMA复检合格"),
    ("INS-2504", "MB-203", "2025-10-15", "季度质量抽检", "辅食米粉农残与重金属", "正常", 0, "否", "已关闭", "铅/砷/微生物均符合婴幼儿谷类标准"),
    ("INS-2505", "MB-204", "2025-10-22", "季度质量抽检", "洗护沐浴露菌落总数", "正常", 0, "否", "已关闭", "菌落及防腐剂含量合格"),
    ("INS-2506", "MB-205", "2025-10-11", "价格秩序巡检", "纸尿裤箱装页面标价", "正常", 0, "否", "已关闭", "原价成交记录完整有效"),
    ("INS-2507", "MB-206", "2025-10-25", "季度质量抽检", "喂养奶瓶材质双酚A检测", "正常", 0, "否", "已关闭", "食品接触PPSU检测未检出有害迁出物"),
    ("INS-2508", "MB-207", "2025-09-29", "常规经营合规", "早教玩具3C标志核验", "一般违规-详情页标志图模糊", 5, "否", "已关闭", "已替换清晰3C认证页"),
    ("INS-2509", "MB-207", "2025-10-28", "季度质量抽检", "玩具邻苯增塑剂抽检", "正常", 0, "否", "已关闭", "增塑剂及小零件拉力测试合格"),
    ("INS-2510", "MB-208", "2025-10-18", "季度质量抽检", "婴儿车制动与折叠锁扣", "正常", 0, "否", "已关闭", "国家强检项全部合格（品退系外箱物流磕碰）"),
    ("INS-2511", "MB-209", "2025-10-08", "常规经营合规", "辅食页面配料表一致核查", "一般违规-宣传用语瑕疵", 7, "否", "已关闭", "已删除绝对化描述用词"),
    ("INS-2512", "MB-210", "2025-10-14", "价格秩序巡检", "奶粉促销标价巡检", "正常", 0, "否", "已关闭", "7天基准价核验无虚标"),
    ("INS-2513", "MB-211", "2025-10-19", "评价合规暗访", "随箱物流卡片抽检", "正常", 0, "否", "已关闭", "未发现返现卡或诱导好评"),
    ("INS-2514", "MB-212", "2025-10-21", "常规经营合规", "客服响应合规抽听", "一般违规-话术不规范", 8, "否", "已关闭", "已完成话术重训复核"),
    ("INS-2515", "MB-213", "2025-10-26", "季度质量抽检", "洗护按压泵外观与净含量", "正常", 0, "否", "已关闭", "微生物合格；泵头结构偏松已提示整改"),
    ("INS-2516", "MB-214", "2025-10-17", "常规经营合规", "积木适龄提示核查", "一般违规-警示语字号偏小", 9, "否", "已关闭", "已按规放大外箱年龄警示标识"),
    ("INS-2517", "MB-215", "2025-10-24", "价格秩序巡检", "安全座椅标价巡检", "正常", 0, "否", "已关闭", "价格曲线正常"),
    ("INS-2518", "MB-216", "2025-09-12", "常规经营合规", "营养成分表展示与发货时效", "一般违规-参数展示瑕疵及发货延迟", 18, "否", "已关闭", "9月累计两次一般违规各扣9分，均已整改关闭（合规分82）"),
    ("INS-2519", "MB-217", "2025-10-23", "季度质量抽检", "辅食果泥密封商业无菌检测", "正常", 0, "否", "已关闭", "抽检批次微生物合格（少数胀袋为运输温控波动）"),
    ("INS-2520", "MB-218", "2025-10-16", "评价合规暗访", "订单随箱物暗访", "正常", 0, "否", "已关闭", "未见违规卡片"),
    # --- 三家红线商家 ---
    ("INS-2521", "MB-219", "2025-11-04", "价格秩序巡检", "双11前7天标价轨迹稽查", "R-PRICE 价格虚标打折", 30, "是", "未整改", "11-02将主推积木原价由¥169虚抬至¥259后再打折至¥159，诱导消费者"),
    ("INS-2522", "MB-220", "2025-11-06", "季度质量抽检", "洗护婴儿氨基酸沐浴露Q4盲抽", "R-QUAL 季度质检抽检不合格", 35, "是", "整改复检中", "抽检批次菌落总数超国家化妆品安全技术规范限值2.4倍，涉事批次已冻结下架"),
    ("INS-2523", "MB-221", "2025-11-02", "常规经营合规", "大促发货延迟告警", "一般违规-揽收超时", 5, "否", "已关闭", "10月底轻微揽收超时扣5分"),
    ("INS-2524", "MB-221", "2025-11-09", "评价合规暗访", "神秘买家下单开箱暗访", "R-REVIEW 隐蔽好评返现/引导刷评", 25, "是", "未整改", "箱内夹带「微信扫码晒图五星返现5元」卡，且客服用「好评红包」暗语引导刷评"),
    ("INS-2525", "MB-222", "2025-10-27", "常规经营合规", "售后退货纠纷率超标约谈", "一般违规-售后响应超时", 20, "否", "整改复检中", "多次售后工单超时未响被扣20分（合规分80），未触一票否决红线但经营恶化"),
]

# 规则定义（MID-01 ~ MID-08，在附件05显式定义）
RULES_DEF = [
    ("MID-01", "样本范围与时间口径",
     f"诊断基准时间={ASOF}；近90天观测窗={WINDOW_CUR}（拆分为P1/P2/P3三个30天账期）；环比上期={WINDOW_QOQ}；去年同期={WINDOW_YOY}；币种统一CNY。纳入范围：棉朵BloomBaby严选开放平台入驻>12个月且处于腰部规模带（月均GMV约20万~170万元）的22家成熟存量商家（MB-201~MB-222）。",
     "全部22家商家"),
    ("MID-02", "存量经营指标复算公式",
     "从附件01三账期汇总：总GMV=Σ支付GMV（且=新客GMV+老客GMV），月均GMV=总GMV/3，GMV同比=(总GMV-去年同期GMV)/去年同期GMV×100%，GMV环比=(总GMV-上期GMV)/上期GMV×100%，新/老客GMV占比=新/老客GMV/总GMV×100%，老客GMV同比=(老客GMV-去年同期老客GMV)/去年同期老客GMV×100%，老客毛利贡献占比=老客毛利额/(新客毛利额+老客毛利额)×100%，UPT=总件数/总订单数，ASP=总GMV/总订单数，ASP环比=(本期ASP-上期ASP)/上期ASP×100%，付费流量GMV占比=付费引导GMV/总GMV×100%，广告费比=付费推广花费/总GMV×100%，付费ROI=付费引导GMV/付费推广花费，净GMV=总GMV-退货退款金额，净退货率=退货退款金额/总GMV×100%，品退率=品质原因退货金额/总GMV×100%。从附件02汇总：会员90天复购率=复购会员数/期初存量会员数×100%，新品动销占比=近90天新品GMV/总GMV×100%，在架动销SKU率=动销SKU数/在架SKU数×100%。从附件03汇总：综合合规分=max(0, 100-Σ稽查扣分)。分层汇总指标一律采用加权口径（分子之和/分母之和）。",
     "指标核算与汇总"),
    ("MID-03", "隐性衰老识别规则",
     "同时满足以下3项条件即判定为「隐性衰老（表面平稳、内核买量衰老）」：①表面规模平稳：-5.0%<=GMV同比<=+8.0%；②老客核心萎缩：老客GMV同比<=-10.0% 且 老客GMV占比<50.0%；③靠买量硬撑：付费流量GMV占比>=45.0% 且 广告费比>=15.0% 且 付费ROI<类目付费ROI盈亏平衡线。",
     "全池商家筛查"),
    ("MID-04", "腰部商家四层分层规则",
     "严格按优先级自上而下互斥判定：①【M4 预警清退层】：触发任一未闭环合规红线（MID-07），或 综合合规分<75分，或（GMV同比<-15.0% 且 月均GMV<400,000元），或 净退货率>=15.0%；②【M1 准标杆跃迁层】：月均GMV>=1,000,000元 且 GMV同比>=15.0% 且 老客毛利贡献占比>=55.0% 且 老客GMV占比>=52.0% 且 综合合规分>=90 且 品退率<=类目品退红线；③【M2 稳健腰部层】：未命中MID-03隐性衰老 且 月均GMV>=450,000元 且 GMV同比>=0.0% 且 GMV环比>=-5.0% 且 老客毛利贡献占比>=45.0% 且 综合合规分>=85（注：若命中MID-03隐性衰老，即使表面同比>=0%仍强制下调至M3）；④【M3 停滞下滑层】：其余全部商家。",
     "全部22家商家"),
    ("MID-05", "四大存量瓶颈触发阈值",
     "对照附件03类目基准判定：①【B1 复购断层】：会员90天复购率 < 类目基准复购率×0.85 或 老客GMV同比 <= -10.0%；②【B2 货品老化】：新品动销占比 < 类目基准新品占比×0.75 或 UPT < 类目基准UPT×0.88 或 ASP环比 <= -8.0%；③【B3 付费依赖亏损】：付费ROI < 类目付费ROI盈亏平衡线 且 (付费流量GMV占比 >= 35.0% 或 广告费比 >= 12.0%)；④【B4 品退泄漏】：品退率 > 类目品退率红线 或 净退货率 >= 12.0%。",
     "全部22家商家"),
    ("MID-06", "瓶颈归因权重与恢复弹性排序",
     "对每个已触发瓶颈计算90天损失当量（元，未触发记0）：B1损失=max(期初会员数×max(0, 基准复购率-实际复购率)×ASP, max(0, 去年老客GMV-本期老客GMV))；B2损失=b2_new_gap(max(0, 总GMV×基准新品占比-新品GMV))+b2_bundle_gap(max(总订单×max(0, 基准UPT-实际UPT)×件单价, 总订单×max(0, 上期ASP-本期ASP)))；B3亏损=max(0, 付费花费×基准ROI-付费引导GMV)；B4损失=max(品质退货金额, max(0, 退货金额-总GMV×0.10))。单商总损失=Σ已触发损失，各瓶颈归因权重=该瓶颈损失/总损失×100%（之和=100%），按权重降序排主/次瓶颈。恢复弹性：可挽回GMV弹性贡献=Σ(各瓶颈损失×瓶颈恢复因子[B3=0.55, B1=0.50, B4=0.45, B2=0.40])×配合度系数[A=1.20, B=1.00, C=0.75]；M4商家冻结记0并排末位，M1~M3商家按可挽回GMV弹性贡献降序定治理优先级。",
     "多瓶颈商家排序"),
    ("MID-07", "合规与价格秩序红线识别",
     "来自附件03近90天稽查与抽检台账，凡存在状态为「未整改」或「整改复检中」的以下三类红线即一票否决入M4：①R-PRICE 价格虚标打折（扣30分）；②R-REVIEW 隐蔽好评返现/引导刷评（扣25分）；③R-QUAL 季度质检抽检不合格（洗护/辅食/玩具等重点类目扣35分）。处置：立即冻结所有正向扶持与补贴资格（预算=¥0），R-PRICE/R-REVIEW搜索降权30%并取消大促报名，R-QUAL立即下架涉事批次商品、搜索降权50%并限15天内复检闭环。历史已关闭一般违规不触发一票否决。",
     "风险排查与处置"),
    ("MID-08", "突破扶持策略匹配与预算池约束",
     f"2025年度腰部改造预算总额=¥{ANNUAL_POOL_TOTAL:,.2f}，Q1~Q3已用¥{POOL_USED_Q1_Q3:,.2f}，本期剩余可用预算池=¥{POOL_REMAINING:,.2f}。M4商家冻结不配预算；M1/M2/M3无瓶颈商家（健康准标杆）无需补贴；其余有瓶颈商家按规则匹配最多2项策略：①B1→S1（私域工具+返券：M1=¥28,000/M2=¥22,000/M3=¥18,000，若附件04未开通私域工具加配¥4,000初始化费；预期GMV增量=B1损失×0.50×配合度）；②B2→按连带缺口/新品缺口选最大缺口对应策略（若仅触发B2且两者均有缺口可同时匹配S2与S3）：连带/客单缺口(UPT<基准×0.88或ASP环比<=-8%且具备大包装条件)→S2（大包装/礼盒补贴：M1=¥26,000/M2=¥20,000/M3=¥16,000；预期增量=b2_bundle_gap×0.25×配合度）；新品缺口(新品占比<基准×0.75且有待发新品储备)→S3（新品测款扶持：M1=¥30,000/M2=¥24,000/M3=¥18,000；预期增量=b2_new_gap×0.45×配合度）；③B3→S4（低ROI止损减投：M1/M2=¥8,000, M3=¥12,000；预期增量=B3亏损×0.50×配合度）；④B4(非M4)→强制下发0预算前置品控整改任务（14天内达标方全额核销补贴）。若存在多个增长瓶颈(B1/B2/B3)，按瓶颈归因权重降序为Top2不同瓶颈各配1项策略。预算分配分两阶段：Phase1保底覆盖所有非M4有瓶颈商家的最高权重主增长策略；Phase2剩余预算按候选次增长策略的预期扶持ROI（预期GMV增量/预算）降序依次立项，当下一项候选策略所需预算超出剩余可用余额时即停止增配，其余策略截断延后至2026 Q1。",
     "扶持策略与预算"),
]


# ============ 4. 核心复算引擎 ============
def compute_all(billing_rows, sku_rows):
    # 按商家聚合附件01三账期 & 附件02货品表
    bill_by_m = {}
    for r in billing_rows:
        bill_by_m.setdefault(r["mid"], []).append(r)
    sku_by_m = {}
    for r in sku_rows:
        sku_by_m.setdefault(r["mid"], []).append(r)
    insp_by_m = {}
    for row in INSPECTIONS:
        insp_by_m.setdefault(row[1], []).append(row)

    results = []
    candidate_strats = []

    for m in MERCHANT_SEEDS:
        mid = m["mid"]
        cat = m["cat"]
        bench = CAT_BENCH[cat]
        b_list = bill_by_m[mid]
        s_list = sku_by_m[mid]
        i_list = insp_by_m.get(mid, [])

        # 从附件01原始账期汇总
        new_gmv = sum(x["new_gmv"] for x in b_list)
        old_gmv = sum(x["old_gmv"] for x in b_list)
        gmv_90d = sum(x["pay_gmv"] for x in b_list)
        assert abs(gmv_90d - (new_gmv + old_gmv)) < 1e-6
        new_gp = sum(x["new_gp"] for x in b_list)
        old_gp = sum(x["old_gp"] for x in b_list)
        total_gp = new_gp + old_gp
        orders = sum(x["orders"] for x in b_list)
        units = sum(x["units"] for x in b_list)
        paid_gmv = sum(x["paid_gmv"] for x in b_list)
        ad_spend = sum(x["ad_spend"] for x in b_list)
        ret_amt = sum(x["ret_amt"] for x in b_list)
        qual_ret = sum(x["qual_ret"] for x in b_list)

        # 从附件02货品表汇总并交叉校验
        sku_total_gmv = sum(x["gmv"] for x in s_list)
        sku_total_units = sum(x["units"] for x in s_list)
        assert abs(sku_total_gmv - gmv_90d) < 1e-6, f"{mid} sku gmv mismatch"
        assert sku_total_units == units, f"{mid} sku units mismatch"
        on_shelf_skus = sum(x["on_shelf_skus"] for x in s_list)
        active_skus = sum(x["active_skus"] for x in s_list)
        new_sku_gmv = sum(x["gmv"] for x in s_list if x["lifecycle"] == "近90天新品")

        # MID-02 指标复算
        monthly_gmv = r2(gmv_90d / 3.0)
        yoy_gmv_pct = r2((gmv_90d - m["yoy_gmv"]) / m["yoy_gmv"] * 100.0)
        qoq_gmv_pct = r2((gmv_90d - m["qoq_gmv"]) / m["qoq_gmv"] * 100.0)
        new_cust_share = r2(new_gmv / gmv_90d * 100.0)
        old_cust_share = r2(old_gmv / gmv_90d * 100.0)
        old_gmv_yoy_pct = r2((old_gmv - m["yoy_old_gmv"]) / m["yoy_old_gmv"] * 100.0)
        old_gp_share = r2(old_gp / total_gp * 100.0)
        old_gp_margin = r2(old_gp / old_gmv * 100.0)
        upt = r2(units / orders)
        asp_90d = r2(gmv_90d / orders)
        asp_qoq = r2(m["qoq_gmv"] / m["qoq_orders"])
        asp_qoq_pct = r2((asp_90d - asp_qoq) / asp_qoq * 100.0)
        item_price = gmv_90d / units

        repurchase_rate = r2(m["rep_mem"] / m["open_mem"] * 100.0)
        new_sku_share = r2(new_sku_gmv / gmv_90d * 100.0)
        active_sku_rate = r2(active_skus / on_shelf_skus * 100.0)
        paid_gmv_share = r2(paid_gmv / gmv_90d * 100.0)
        ad_spend_rate = r2(ad_spend / gmv_90d * 100.0)
        paid_roi = r2(paid_gmv / ad_spend)
        net_gmv = r2(gmv_90d - ret_amt)
        return_rate = r2(ret_amt / gmv_90d * 100.0)
        qual_return_rate = r2(qual_ret / gmv_90d * 100.0)

        # 合规分与红线判定（MID-07）
        deductions = sum(x[6] for x in i_list)
        comp_score = max(0, 100 - deductions)
        open_redlines = [x for x in i_list if x[7] == "是" and x[8] != "已关闭"]
        has_redline = len(open_redlines) > 0
        redline_types = [x[5] for x in open_redlines]

        # MID-03 隐性衰老识别
        silent_aging = (
            (-5.0 <= yoy_gmv_pct <= 8.0)
            and (old_gmv_yoy_pct <= -10.0 and old_cust_share < 50.0)
            and (paid_gmv_share >= 45.0 and ad_spend_rate >= 15.0 and paid_roi < bench["roi"])
        )

        # MID-04 四层分层判定
        if has_redline or comp_score < 75 or (yoy_gmv_pct < -15.0 and monthly_gmv < 400000.0) or return_rate >= 15.0:
            tier = "M4 预警清退层"
            if has_redline:
                tier_reason = f"触发合规红线一票否决（{'、'.join(redline_types)}，合规分{comp_score}）"
            else:
                tier_reason = f"经营严重恶化（月均GMV ¥{monthly_gmv:,.0f}，YoY {yoy_gmv_pct}%，净退货率{return_rate}%）"
        elif (
            monthly_gmv >= 1000000.0
            and yoy_gmv_pct >= 15.0
            and old_gp_share >= 55.0
            and old_cust_share >= 52.0
            and comp_score >= 90
            and qual_return_rate <= bench["qual_ret"]
        ):
            tier = "M1 准标杆跃迁层"
            tier_reason = f"月均GMV≥100万(¥{monthly_gmv:,.0f})、YoY+{yoy_gmv_pct}%≥15%、老客毛利占比{old_gp_share}%≥55%、合规{comp_score}分"
        elif (
            (not silent_aging)
            and monthly_gmv >= 450000.0
            and yoy_gmv_pct >= 0.0
            and qoq_gmv_pct >= -5.0
            and old_gp_share >= 45.0
            and comp_score >= 85
        ):
            tier = "M2 稳健腰部层"
            tier_reason = f"月均GMV ¥{monthly_gmv:,.0f}≥45万、YoY+{yoy_gmv_pct}%稳健、老客毛利占比{old_gp_share}%、合规{comp_score}分"
        else:
            tier = "M3 停滞下滑层"
            if silent_aging:
                tier_reason = f"MID-03隐性衰老强制降档至M3（表面YoY {yoy_gmv_pct:+.2f}%但老客YoY {old_gmv_yoy_pct}%、付费占比{paid_gmv_share}%、ROI {paid_roi}<{bench['roi']}）"
            else:
                reasons = []
                if yoy_gmv_pct < 0:
                    reasons.append(f"YoY {yoy_gmv_pct}%")
                if monthly_gmv < 450000.0:
                    reasons.append(f"月均GMV ¥{monthly_gmv:,.0f}<45万")
                if old_gp_share < 45.0:
                    reasons.append(f"老客毛利占比{old_gp_share}%<45%")
                if comp_score < 85:
                    reasons.append(f"合规{comp_score}分<85")
                tier_reason = "显性停滞/下滑：" + "，".join(reasons)

        # MID-05 四大瓶颈触发阈值
        b1_rep_trig = repurchase_rate < r2(bench["rep"] * 0.85)
        b1_old_trig = old_gmv_yoy_pct <= -10.0
        b1 = b1_rep_trig or b1_old_trig

        b2_new_trig = new_sku_share < r2(bench["new_sku"] * 0.75)
        b2_upt_trig = upt < r2(bench["upt"] * 0.88)
        b2_asp_trig = asp_qoq_pct <= -8.0
        b2 = b2_new_trig or b2_upt_trig or b2_asp_trig

        b3 = (paid_roi < bench["roi"]) and (paid_gmv_share >= 35.0 or ad_spend_rate >= 12.0)
        b4 = (qual_return_rate > bench["qual_ret"]) or (return_rate >= 12.0)

        # MID-06 损失当量与归因权重
        if b1:
            b1_rep_gap = max(0.0, m["open_mem"] * max(0.0, (bench["rep"] - repurchase_rate) / 100.0) * asp_90d)
            b1_old_gap = max(0.0, float(m["yoy_old_gmv"]) - old_gmv)
            loss_b1 = r2(max(b1_rep_gap, b1_old_gap))
        else:
            loss_b1 = 0.0

        b2_new_gap = r2(max(0.0, gmv_90d * (bench["new_sku"] / 100.0) - new_sku_gmv)) if b2_new_trig else 0.0
        b2_upt_gap = max(0.0, orders * max(0.0, bench["upt"] - upt) * item_price) if b2_upt_trig else 0.0
        b2_asp_gap = max(0.0, orders * max(0.0, asp_qoq - asp_90d)) if b2_asp_trig else 0.0
        b2_bundle_gap = r2(max(b2_upt_gap, b2_asp_gap))
        loss_b2 = r2(b2_new_gap + b2_bundle_gap) if b2 else 0.0

        loss_b3 = r2(max(0.0, ad_spend * bench["roi"] - paid_gmv)) if b3 else 0.0
        loss_b4 = r2(max(qual_ret, max(0.0, ret_amt - gmv_90d * 0.10))) if b4 else 0.0

        total_loss = r2(loss_b1 + loss_b2 + loss_b3 + loss_b4)
        losses = {"B1": loss_b1, "B2": loss_b2, "B3": loss_b3, "B4": loss_b4}
        weights = {}
        if total_loss > 0:
            # 精确归因百分比，保留1位小数并保证可审计
            raw_w = {k: (v / total_loss * 100.0) for k, v in losses.items() if v > 0}
            for k in ("B1", "B2", "B3", "B4"):
                weights[k] = r1(raw_w[k]) if k in raw_w else 0.0
            # 尾差调平至权重最大项保证之和=100.0%
            diff_w = r1(100.0 - sum(weights.values()))
            if abs(diff_w) > 0:
                max_k = max((k for k in weights if weights[k] > 0), key=lambda k: weights[k])
                weights[max_k] = r1(weights[max_k] + diff_w)
        else:
            weights = {"B1": 0.0, "B2": 0.0, "B3": 0.0, "B4": 0.0}

        triggered = [k for k, v in losses.items() if v > 0]
        triggered_sorted = sorted(triggered, key=lambda k: (-losses[k], k))
        b_names = {"B1": "B1复购断层", "B2": "B2货品老化", "B3": "B3付费依赖亏损", "B4": "B4品退泄漏"}
        rank_str = " > ".join(f"{b_names[k]}({weights[k]}%)" for k in triggered_sorted) if triggered_sorted else "无瓶颈(健康)"

        coop_c = COOP_COEF[m["coop"]]
        if tier == "M4 预警清退层":
            recov_gmv = 0.0
        else:
            recov_gmv = r2(sum(losses[k] * BOTTLE_ELAST[k] for k in triggered) * coop_c)

        # MID-08 候选成长策略生成（对非M4且有增长瓶颈商家）
        m_cands = []
        pre_cond = ""
        if b4 and tier != "M4 预警清退层":
            pre_cond = f"前置0预算品控整改(品退{qual_return_rate}%>红线{bench['qual_ret']}%，14天内达标方核销)"

        if tier != "M4 预警清退层" and total_loss > 0:
            # 按归因权重为不同增长瓶颈 (B1, B2, B3) 匹配策略；若仅触发B2且S2/S3皆适用则可兼选
            cand_by_b = {}
            if b1:
                meta = STRAT_META["S1"]
                cost = meta["cost_by_tier"][tier] + (meta["no_private_addon"] if not m["priv_on"] else 0.0)
                uplift = r2(loss_b1 * meta["capture_rate"] * coop_c)
                cand_by_b["B1"] = [("S1", "B1", loss_b1, cost, uplift, r2(uplift / cost))]
            b2_sub = []
            if (b2_upt_trig or b2_asp_trig) and m["bundle_ready"] and b2_bundle_gap > 0:
                meta = STRAT_META["S2"]
                cost = meta["cost_by_tier"][tier]
                uplift = r2(b2_bundle_gap * meta["capture_rate"] * coop_c)
                b2_sub.append(("S2", "B2", b2_bundle_gap, cost, uplift, r2(uplift / cost)))
            if b2_new_trig and m["new_ready"] and b2_new_gap > 0:
                meta = STRAT_META["S3"]
                cost = meta["cost_by_tier"][tier]
                uplift = r2(b2_new_gap * meta["capture_rate"] * coop_c)
                b2_sub.append(("S3", "B2", b2_new_gap, cost, uplift, r2(uplift / cost)))
            b2_sub.sort(key=lambda x: (-x[2], -x[5]))
            if b2_sub:
                cand_by_b["B2"] = b2_sub
            if b3:
                meta = STRAT_META["S4"]
                cost = meta["cost_by_tier"][tier]
                uplift = r2(loss_b3 * meta["capture_rate"] * coop_c)
                cand_by_b["B3"] = [("S4", "B3", loss_b3, cost, uplift, r2(uplift / cost))]

            # 若仅存在B2单一增长瓶颈，允许保留b2_sub[:2]；否则每个瓶颈取最优1项，按瓶颈总损失降序取Top2
            if list(cand_by_b.keys()) == ["B2"]:
                cand_raw = cand_by_b["B2"][:2]
            else:
                cand_raw = [cand_by_b[bk][0] for bk in sorted(cand_by_b.keys(), key=lambda k: (-losses[k], k))][:2]

            for idx_s, (scode, bcode, b_gap, cost, uplift, s_roi) in enumerate(cand_raw):
                m_cands.append(dict(
                    mid=mid, name=m["name"], cat=cat, tier=tier,
                    role="Phase1-主增长策略" if idx_s == 0 else "Phase2-次增长策略",
                    scode=scode, sname=STRAT_META[scode]["name"],
                    bcode=bcode, gap_cny=b_gap, cost=cost, uplift=uplift, roi=s_roi,
                    pre_cond=pre_cond, sku_note=m["sku_note"],
                ))

        candidate_strats.extend(m_cands)

        # 合规处置文案
        if has_redline:
            if "R-QUAL 季度质检抽检不合格" in redline_types:
                comp_action = "下架涉事沐浴露批次、搜索降权50%、冻结全部补贴、限15天内完成复检否则清退"
            else:
                comp_action = "搜索降权30%、取消双12及年货节大促报名资格、冻结全部补贴直至整改验收闭环"
        elif tier == "M4 预警清退层":
            comp_action = "经营触及清退红线，停发正向激励并纳入30天退场清退观察名单"
        elif deductions > 0:
            comp_action = f"历史一般违规扣{deductions}分均已关闭，正常参评（建议持续跟踪售后/参数巡检）"
        else:
            comp_action = "合规状态良好，无违规扣分"

        results.append(dict(
            mid=mid, name=m["name"], cat=cat, mode=m["mode"],
            join_date=m["join_date"], join_m=m["join_m"], hist_tier=m["hist_tier"], owner=m["owner"],
            coop=m["coop"], coop_coef=coop_c, priv_on=m["priv_on"],
            bundle_ready=m["bundle_ready"], new_ready=m["new_ready"],
            sku_note=m["sku_note"], hist_remark=m["hist_remark"],
            # 指标
            gmv_90d=gmv_90d, monthly_gmv=monthly_gmv,
            yoy_gmv=m["yoy_gmv"], qoq_gmv=m["qoq_gmv"],
            yoy_gmv_pct=yoy_gmv_pct, qoq_gmv_pct=qoq_gmv_pct,
            new_gmv=new_gmv, old_gmv=old_gmv,
            new_cust_share=new_cust_share, old_cust_share=old_cust_share,
            yoy_old_gmv=m["yoy_old_gmv"], old_gmv_yoy_pct=old_gmv_yoy_pct,
            new_gp=new_gp, old_gp=old_gp, total_gp=total_gp,
            old_gp_share=old_gp_share, old_gp_margin=old_gp_margin,
            orders=orders, units=units, upt=upt, asp_90d=asp_90d, asp_qoq=asp_qoq, asp_qoq_pct=asp_qoq_pct,
            open_mem=m["open_mem"], rep_mem=m["rep_mem"], repurchase_rate=repurchase_rate,
            on_shelf_skus=on_shelf_skus, active_skus=active_skus, active_sku_rate=active_sku_rate,
            new_sku_gmv=new_sku_gmv, new_sku_share=new_sku_share, bundle_gmv=m["bundle_gmv"],
            paid_gmv=paid_gmv, ad_spend=ad_spend,
            paid_gmv_share=paid_gmv_share, ad_spend_rate=ad_spend_rate, paid_roi=paid_roi,
            ret_amt=ret_amt, qual_ret=qual_ret, net_gmv=net_gmv,
            return_rate=return_rate, qual_return_rate=qual_return_rate,
            deductions=deductions, comp_score=comp_score,
            has_redline=has_redline, redline_types=redline_types, comp_action=comp_action,
            silent_aging=silent_aging, tier=tier, tier_reason=tier_reason,
            # 瓶颈
            b1=b1, b2=b2, b3=b3, b4=b4,
            b2_new_gap=b2_new_gap, b2_bundle_gap=b2_bundle_gap,
            loss_b1=loss_b1, loss_b2=loss_b2, loss_b3=loss_b3, loss_b4=loss_b4,
            total_loss=total_loss, weights=weights,
            triggered=triggered_sorted, rank_str=rank_str,
            recov_gmv=recov_gmv, pre_cond=pre_cond,
        ))

    # 恢复弹性排序（M1~M3 按 recov_gmv 降序，健康0瓶颈及M4置后）
    eligible_res = [r for r in results if r["tier"] != "M4 预警清退层" and r["recov_gmv"] > 0]
    eligible_res.sort(key=lambda r: (-r["recov_gmv"], -r["total_loss"]))
    for rank_idx, r in enumerate(eligible_res, 1):
        r["recov_rank"] = rank_idx
        if rank_idx <= 6:
            r["priority_lvl"] = "P1 优先突破"
        elif rank_idx <= 12:
            r["priority_lvl"] = "P2 重点培育"
        else:
            r["priority_lvl"] = "P3 常规改善"
    for r in results:
        if "recov_rank" not in r:
            r["recov_rank"] = 99 if r["tier"] == "M4 预警清退层" else 18
            r["priority_lvl"] = "P0-合规冻结/清退观察" if r["tier"] == "M4 预警清退层" else "S级储备(健康)"

    # MID-08 两阶段预算分配（预算池上限 POOL_REMAINING = ¥380,000）
    p1_list = [c for c in candidate_strats if c["role"] == "Phase1-主增长策略"]
    p2_list = [c for c in candidate_strats if c["role"] == "Phase2-次增长策略"]
    # Phase1 按商家可挽回弹性排名顺序分配，Phase2 按预期ROI降序分配
    rank_map = {r["mid"]: r["recov_rank"] for r in results}
    p1_list.sort(key=lambda c: (rank_map[c["mid"]], -c["roi"]))
    p2_list.sort(key=lambda c: (-c["roi"], -c["uplift"], c["mid"]))

    cum_budget = 0.0
    for c in p1_list:
        if cum_budget + c["cost"] <= POOL_REMAINING + 1e-6:
            cum_budget = r2(cum_budget + c["cost"])
            c["status"] = "已立项-Phase1保底"
            c["cum_budget"] = cum_budget
        else:
            c["status"] = "预算截断延后"
            c["cum_budget"] = cum_budget

    stopped = False
    for c in p2_list:
        if (not stopped) and cum_budget + c["cost"] <= POOL_REMAINING + 1e-6:
            cum_budget = r2(cum_budget + c["cost"])
            c["status"] = "已立项-Phase2增配"
            c["cum_budget"] = cum_budget
        else:
            stopped = True
            c["status"] = "受预算池上限延后至2026 Q1"
            c["cum_budget"] = cum_budget

    all_strats = p1_list + p2_list
    return results, all_strats


billing_rows, sku_rows = build_raw_tables()
RECS, STRATS = compute_all(billing_rows, sku_rows)

# 将立项策略摘要回写到 RECS 方便展示
strat_by_m = {}
for s in STRATS:
    strat_by_m.setdefault(s["mid"], []).append(s)
for r in RECS:
    ms = strat_by_m.get(r["mid"], [])
    approved = [s for s in ms if s["status"].startswith("已立项")]
    deferred = [s for s in ms if not s["status"].startswith("已立项")]
    r["approved_budget"] = r2(sum(s["cost"] for s in approved))
    r["approved_uplift"] = r2(sum(s["uplift"] for s in approved))
    r["approved_strats"] = " + ".join(s["sname"] for s in approved) if approved else (
        "合规/清退冻结(¥0)" if r["tier"] == "M4 预警清退层" else "健康晋级评审(¥0)"
    )
    r["deferred_strats"] = "；".join(f"{s['sname']}(¥{s['cost']:,.0f}, ROI {s['roi']})" for s in deferred) if deferred else "—"


# ============ 5. 控制台自检与汇总统计 ============
tier_agg = {}
for t in TIER_ORDER:
    rs = [r for r in RECS if r["tier"] == t]
    g_sum = r2(sum(r["gmv_90d"] for r in rs))
    yoy_base = sum(r["yoy_gmv"] for r in rs)
    old_g_sum = sum(r["old_gmv"] for r in rs)
    old_gp_sum = sum(r["old_gp"] for r in rs)
    tot_gp_sum = sum(r["total_gp"] for r in rs)
    open_m_sum = sum(r["open_mem"] for r in rs)
    rep_m_sum = sum(r["rep_mem"] for r in rs)
    ord_sum = sum(r["orders"] for r in rs)
    unit_sum = sum(r["units"] for r in rs)
    paid_g_sum = sum(r["paid_gmv"] for r in rs)
    ad_s_sum = sum(r["ad_spend"] for r in rs)
    qret_sum = sum(r["qual_ret"] for r in rs)
    tier_agg[t] = dict(
        n=len(rs),
        mids=[r["mid"] for r in rs],
        gmv_90d=g_sum,
        w_yoy_pct=r2((g_sum - yoy_base) / yoy_base * 100.0),
        w_old_gmv_share=r2(old_g_sum / g_sum * 100.0),
        w_old_gp_share=r2(old_gp_sum / tot_gp_sum * 100.0),
        w_repurchase=r2(rep_m_sum / open_m_sum * 100.0),
        w_upt=r2(unit_sum / ord_sum),
        w_paid_roi=r2(paid_g_sum / ad_s_sum),
        w_qual_ret=r2(qret_sum / g_sum * 100.0),
        silent_n=sum(1 for r in rs if r["silent_aging"]),
        redline_n=sum(1 for r in rs if r["has_redline"]),
        approved_budget=r2(sum(r["approved_budget"] for r in rs)),
        approved_uplift=r2(sum(r["approved_uplift"] for r in rs)),
    )

tot_gmv = r2(sum(r["gmv_90d"] for r in RECS))
tot_net_gmv = r2(sum(r["net_gmv"] for r in RECS))
tot_yoy_base = sum(r["yoy_gmv"] for r in RECS)
tot_qoq_base = sum(r["qoq_gmv"] for r in RECS)
tot_old_gmv = sum(r["old_gmv"] for r in RECS)
tot_yoy_old = sum(r["yoy_old_gmv"] for r in RECS)
tot_old_gp = sum(r["old_gp"] for r in RECS)
tot_gp = sum(r["total_gp"] for r in RECS)
tot_open_m = sum(r["open_mem"] for r in RECS)
tot_rep_m = sum(r["rep_mem"] for r in RECS)
tot_ord = sum(r["orders"] for r in RECS)
tot_unit = sum(r["units"] for r in RECS)
tot_paid_gmv = sum(r["paid_gmv"] for r in RECS)
tot_ad_spend = sum(r["ad_spend"] for r in RECS)
tot_ret = sum(r["ret_amt"] for r in RECS)
tot_qret = sum(r["qual_ret"] for r in RECS)
tot_new_sku_gmv = sum(r["new_sku_gmv"] for r in RECS)

silent_list = [r for r in RECS if r["silent_aging"]]
redline_list = [r for r in RECS if r["has_redline"]]
bottle_counts = {
    "B1": sum(1 for r in RECS if r["b1"]),
    "B2": sum(1 for r in RECS if r["b2"]),
    "B3": sum(1 for r in RECS if r["b3"]),
    "B4": sum(1 for r in RECS if r["b4"]),
}
multi_b_n = sum(1 for r in RECS if len(r["triggered"]) >= 2)
zero_b_n = sum(1 for r in RECS if len(r["triggered"]) == 0)

approved_list = [s for s in STRATS if s["status"].startswith("已立项")]
deferred_list = [s for s in STRATS if not s["status"].startswith("已立项")]
p1_approved = [s for s in approved_list if s["status"] == "已立项-Phase1保底"]
p2_approved = [s for s in approved_list if s["status"] == "已立项-Phase2增配"]

demand_budget = r2(sum(s["cost"] for s in STRATS))
demand_uplift = r2(sum(s["uplift"] for s in STRATS))
used_budget = r2(sum(s["cost"] for s in approved_list))
unused_budget = r2(POOL_REMAINING - used_budget)
exp_uplift = r2(sum(s["uplift"] for s in approved_list))
exp_pool_roi = r2(exp_uplift / used_budget) if used_budget > 0 else 0.0

strat_agg = {}
for scode in ("S1", "S2", "S3", "S4"):
    ap = [s for s in approved_list if s["scode"] == scode]
    df = [s for s in deferred_list if s["scode"] == scode]
    b_sum = r2(sum(s["cost"] for s in ap))
    u_sum = r2(sum(s["uplift"] for s in ap))
    strat_agg[scode] = dict(
        name=STRAT_META[scode]["name"],
        approved_n=len(ap),
        deferred_n=len(df),
        budget=b_sum,
        uplift=u_sum,
        roi=r2(u_sum / b_sum) if b_sum > 0 else 0.0,
    )

# ============ 6. 写入样式工具 ============
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
SUB_FILL = PatternFill("solid", fgColor="D9E1F2")
ALERT_FILL = PatternFill("solid", fgColor="FCE4D6")
OK_FILL = PatternFill("solid", fgColor="E2EFDA")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
NOTE_FONT = Font(size=9, color="595959", italic=True)
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP = Alignment(wrap_text=True, vertical="top")


def put_table(ws, start_row, headers, data, fmts=None, widths=None):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=start_row, column=j, value=h)
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.border = THIN
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for i, row in enumerate(data):
        for j, v in enumerate(row, 1):
            c = ws.cell(row=start_row + 1 + i, column=j, value=v)
            c.border = THIN
            c.alignment = WRAP
            if fmts and j in fmts:
                c.number_format = fmts[j]
    if widths:
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(data)


def write_title(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = TITLE_FONT
    return row + 1


def write_note(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = WRAP
    return row + 1


# ============ 7. 生成附件01：腰部成熟商家基础档案与流量账期底表 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = write_title(ws, 1, "附件01 · 棉朵BloomBaby腰部成熟商家基础档案与流量账期底表")
r = write_note(ws, r + 1, f"基准诊断时间：{ASOF}；近90天观测窗：{WINDOW_CUR}（分P1/P2/P3三个30天账期）；货币单位：CNY（元）。")
r = write_note(ws, r, "入驻标准：入驻时长>12个月且处于腰部规模带（月均GMV约30万~160万元）的22家存量合作商家（MB-201~MB-222）。")
r = write_note(ws, r, "重要口径：表3仅提供各账期原始支付GMV（新客+老客）、毛利额、订单数、件数、付费花费、付费引导GMV及退款金额，所有比率与90天合计需按MID-02汇总复算。")
ws.column_dimensions["A"].width = 110

ws2 = wb.create_sheet("商家基础档案")
put_table(
    ws2, 1,
    ["商家ID", "店铺名称", "主营类目", "合作模式", "入驻日期", "入驻月数", "历史分层", "平台运营对接人"],
    [[x["mid"], x["name"], x["cat"], x["mode"], x["join_date"], x["join_m"], x["hist_tier"], x["owner"]] for x in RECS],
    widths=[10, 22, 10, 14, 12, 10, 10, 14],
)

ws3 = wb.create_sheet("近90天成交与投放账期明细")
b_table = [
    [
        b["mid"], b["period"], b["prange"], b["new_gmv"], b["old_gmv"], b["pay_gmv"],
        b["new_gp"], b["old_gp"], b["orders"], b["units"], b["paid_gmv"],
        b["ad_spend"], b["ret_amt"], b["qual_ret"],
    ]
    for b in billing_rows
]
put_table(
    ws3, 1,
    ["商家ID", "账期", "时间范围", "新客GMV(元)", "老客GMV(元)", "支付总GMV(元)", "新客毛利额(元)",
     "老客毛利额(元)", "总订单数(单)", "销售总件数(件)", "付费引导GMV(元)", "付费推广花费(元)",
     "退货退款金额(元)", "品质原因退货金额(元)"],
    b_table,
    fmts={4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00",
          11: "#,##0.00", 12: "#,##0.00", 13: "#,##0.00", 14: "#,##0.00"},
    widths=[10, 7, 23, 14, 14, 15, 14, 14, 12, 12, 15, 15, 16, 18],
)

ws4 = wb.create_sheet("去年同期与上期对比基数")
put_table(
    ws4, 1,
    ["商家ID", "去年同期90天总GMV(元)", "去年同期90天老客GMV(元)", "上个90天总GMV(元)", "上个90天订单数(单)"],
    [[x["mid"], float(x["yoy_gmv"]), float(x["yoy_old_gmv"]), float(x["qoq_gmv"]), int(MERCHANT_SEEDS[i]["qoq_orders"])]
     for i, x in enumerate(RECS)],
    fmts={2: "#,##0.00", 3: "#,##0.00", 4: "#,##0.00"},
    widths=[10, 22, 24, 20, 18],
)
wb.save(os.path.join(ATT, "附件01_腰部成熟商家基础档案与流量账期底表.xlsx"))


# ============ 8. 生成附件02：会员复购与货品结构明细 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = write_title(ws, 1, "附件02 · 会员复购与货品结构明细（2025-08-20~2025-11-17）")
r = write_note(ws, r + 1, "会员复购口径：期初存量已购会员数=观测窗期初前180天内历史购买过该店商品的去重会员人数；近90天老客复购会员数=上述存量会员在近90天内产生至少1笔有效订单的人数。")
r = write_note(ws, r, "货品结构口径：按商品生命周期拆分为「常青爆款 / 常规老品 / 近90天新品」3行，各商家3行销售GMV与件数之和严格等于附件01近90天汇总数。")
ws.column_dimensions["A"].width = 110

ws2 = wb.create_sheet("会员存量与复购统计")
put_table(
    ws2, 1,
    ["商家ID", "店铺名称", "期初存量已购会员数(人)", "近90天老客复购会员数(人)", "会员券核销订单数(单)", "企微私域绑定会员数(人)"],
    [[m["mid"], m["name"], m["open_mem"], m["rep_mem"], m["coupon_ord"], m["wecom_mem"]] for m in MERCHANT_SEEDS],
    widths=[10, 22, 22, 24, 20, 22],
)

ws3 = wb.create_sheet("货品动销与组合装明细")
put_table(
    ws3, 1,
    ["商家ID", "货品生命周期", "在架SKU数", "有动销SKU数", "90天销量件数", "90天销售GMV(元)", "大包装或礼盒装GMV(元)"],
    [[s["mid"], s["lifecycle"], s["on_shelf_skus"], s["active_skus"], s["units"], s["gmv"], s["bundle_gmv"]] for s in sku_rows],
    fmts={6: "#,##0.00", 7: "#,##0.00"},
    widths=[10, 16, 12, 13, 14, 16, 22],
)
wb.save(os.path.join(ATT, "附件02_会员复购与货品结构明细.xlsx"))


# ============ 9. 生成附件03：类目经营基准与合规抽检台账 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = write_title(ws, 1, "附件03 · 棉朵BloomBaby类目经营基准与合规抽检台账")
r = write_note(ws, r + 1, "表2提供7大母婴类目腰部商家健康基准与亏损/品退红线阈值；表3记录2025-08-20~2025-11-17期间全部价格巡检、评价暗访、季度质检抽检与常规经营合规记录。")
r = write_note(ws, r, "合规评分规则（MID-07）：每家商家起始满分100分，按近90天全部稽查扣分累加扣减（最低0分）；触及「未整改」或「整改复检中」红线直接一票否决入M4。")
ws.column_dimensions["A"].width = 110

ws2 = wb.create_sheet("7类目腰部经营基准表")
put_table(
    ws2, 1,
    ["主营类目", "基准会员90天复购率(%)", "基准连带率UPT", "基准新品动销GMV占比(%)", "付费ROI盈亏平衡线", "类目品退率红线(%)", "类目毛利率参考(%)"],
    [[k, v["rep"], v["upt"], v["new_sku"], v["roi"], v["qual_ret"], v["gp_ref"]] for k, v in CAT_BENCH.items()],
    fmts={2: "0.0", 3: "0.00", 4: "0.0", 5: "0.00", 6: "0.00", 7: "0.0"},
    widths=[12, 22, 16, 24, 20, 18, 18],
)

ws3 = wb.create_sheet("合规稽查与季度质检抽检台账")
put_table(
    ws3, 1,
    ["稽查编号", "商家ID", "稽查日期", "稽查类型", "抽检范围/批次", "核查结果", "违规扣分", "是否触及红线", "整改状态", "现场证据与处置备注"],
    INSPECTIONS,
    widths=[11, 10, 12, 14, 22, 28, 10, 13, 13, 56],
)
wb.save(os.path.join(ATT, "附件03_类目经营基准与合规抽检台账.xlsx"))


# ============ 10. 生成附件04：商家合作条件与工具适配台账 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = write_title(ws, 1, "附件04 · 商家合作条件与工具适配台账")
r = write_note(ws, r + 1, "表2记录22家商家配合度评级（A=1.20/B=1.00/C=0.75，用于MID-06与MID-08恢复弹性与预期GMV增量测算）、私域工具开通状态及大包装/新品储备条件。")
r = write_note(ws, r, "表3提供棉朵BloomBaby严选开放平台四类腰部突破工具的业务适配场景、执行前置要求与运营责任归属。")
ws.column_dimensions["A"].width = 110

ws2 = wb.create_sheet("商家合作条件与潜力SKU适配")
put_table(
    ws2, 1,
    ["商家ID", "店铺名称", "主营类目", "商家配合度评级", "已开通私域工具", "具备大包装礼盒条件",
     "有储备待发新品SKU", "主推改造SKU与供应链备注", "运营对接人历史诊断摘要"],
    [[r_["mid"], r_["name"], r_["cat"], r_["coop"],
      "是" if r_["priv_on"] else "否",
      "是" if r_["bundle_ready"] else "否",
      "是" if r_["new_ready"] else "否",
      r_["sku_note"], r_["hist_remark"]] for r_ in RECS],
    widths=[10, 22, 10, 15, 15, 19, 19, 44, 52],
)

ws3 = wb.create_sheet("平台突破工具包目录")
TOOLS_DIR = [
    ["S1", "私域会员复购工具+复购返券", "B1 复购断层", "接入企微自动分月龄触达SOP+配置老客专属返券", "未开通私域工具商家需加配¥4,000初始化部署费", "商家成功经理+CRM工具团队"],
    ["S2", "大包装/礼盒连带组合装补贴", "B2 货品老化(连带/ASP)", "上线2-3件量贩组合装或母婴场景礼盒+满折补贴", "需商家在附件04确认具备大包装/礼盒供应链条件", "类目商品运营+商家运营专员"],
    ["S3", "新品首发测款流量扶持", "B2 货品老化(新品占比)", "新品首发冷启测款流量券+母婴达人测评种草包", "需商家在附件04确认有已完成质检备案的储备待发新品", "分层运营负责人+新品孵化组"],
    ["S4", "低ROI止损减投改造", "B3 付费依赖亏损", "清理ROI低于盈亏平衡线的泛词计划，切换精准人群包", "需同步承接自然搜索优化与老客复购避免规模失速", "商业化投放顾问+数据分析师"],
]
put_table(ws3, 1, ["策略代码", "策略名称", "对应瓶颈", "核心平台抓手", "前置与费用规则摘要", "执行协同角色"],
          TOOLS_DIR, widths=[10, 28, 22, 42, 44, 24])
wb.save(os.path.join(ATT, "附件04_商家合作条件与工具适配台账.xlsx"))


# ============ 11. 生成附件05：诊断规则阈值预算与任务验收标准 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "任务单与基准口径"
r = write_title(ws, 1, "附件05 · 腰部成熟商家增长瓶颈诊断规则、阈值预算与验收标准")
TASK_INFO = [
    ("任务背景", f"棉朵BloomBaby严选开放平台商家运营中心拟于基准时间 {ASOF} 对入驻 >12 个月的22家腰部成熟存量商家（MB-201~MB-222，覆盖纸尿裤/奶粉/辅食/喂养/洗护/玩具/出行装备7大类目）开展存量结构健康诊断，排查GMV看似平稳实则老客萎缩靠买量撑规模的隐性衰老商家，量化多瓶颈归因权重并统筹年度腰部突破预算。"),
    ("观测窗口", f"近90天主观测窗={WINDOW_CUR}（P1:08-20~09-18 / P2:09-19~10-18 / P3:10-19~11-17）；环比上期={WINDOW_QOQ}；去年同期={WINDOW_YOY}；统一货币CNY。"),
    ("唯一权威声明", "全部规则编号 MID-01~MID-08、指标计算公式、隐性衰老识别阈值、四层分层门槛、四大瓶颈触发值、损失当量与弹性系数、合规红线扣分与处置、S1~S4单商预算与ROI公式及年度预算池余额均在本附件显式定义，严禁更改口径或引入未声明参数。"),
    ("交付物要求", "《腰部成熟商家增长瓶颈诊断报告.xlsx》，须含7个sheet：①分层与指标明细；②分层汇总统计（严格加权口径=分子之和/分母之和）；③瓶颈归因与优先级；④隐性衰老与类目对标；⑤合规风险与处置清单；⑥扶持策略与预算测算；⑦汇总指标总览。"),
]
rr = 3
for k, v in TASK_INFO:
    ws.cell(row=rr, column=1, value=k).font = SECT_FONT
    ws.cell(row=rr, column=2, value=v).alignment = WRAP
    ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=6)
    rr += 1
ws.column_dimensions["A"].width = 16
for col in "BCDEF":
    ws.column_dimensions[col].width = 26

ws2 = wb.create_sheet("诊断规则MID-01至MID-08")
put_table(ws2, 1, ["规则编号", "规则名称", "规则公式与判定细则", "适用范围"], RULES_DEF, widths=[10, 24, 118, 18])

ws3 = wb.create_sheet("分层与瓶颈阈值参数表")
THRESH_ROWS = [
    ["MID-03 隐性衰老", "表面GMV同比区间", "-5.0% <= GMV同比 <= +8.0%", "三条件须同时满足；命中者强制从M2降入M3"],
    ["MID-03 隐性衰老", "老客萎缩条件", "老客GMV同比 <= -10.0% 且 老客GMV占比 < 50.0%", "识别靠买量掩盖老客流失"],
    ["MID-03 隐性衰老", "付费依赖条件", "付费流量GMV占比 >= 45.0% 且 广告费比 >= 15.0% 且 付费ROI < 类目盈亏线", "流量结构失衡阈值"],
    ["MID-04 M4清退线", "合规/经营一票否决", "未闭环红线 或 合规分<75 或 (YoY<-15%且月均GMV<40万) 或 净退货率>=15%", "最高优先级优先判定；预算冻结=¥0"],
    ["MID-04 M1准标杆", "跃迁准入四条件", "月均GMV>=100万 且 YoY>=15% 且 老客毛利占比>=55% 且 老客GMV占比>=52% 且 合规>=90 且 品退<=红线", "次优先级判定"],
    ["MID-04 M2稳健层", "稳健保持条件", "非隐性衰老 且 月均GMV>=45万 且 YoY>=0% 且 QoQ>=-5% 且 老客毛利占比>=45% 且 合规>=85", "第三优先级判定"],
    ["MID-04 M3停滞层", "兜底归入", "不满足M4/M1/M2之所有商家（含MID-03强制降档商家）", "第四优先级判定"],
    ["MID-05 B1复购断层", "触发阈值", "会员90天复购率 < 类目基准×0.85 或 老客GMV同比 <= -10.0%", "损失当量=max(会员缺口×ASP, 去年老客GMV-本期老客GMV)"],
    ["MID-05 B2货品老化", "触发阈值", "新品动销占比 < 类目基准×0.75 或 UPT < 类目基准×0.88 或 ASP环比 <= -8.0%", "损失当量=新品缺口 + max(UPT缺口, ASP降幅缺口)"],
    ["MID-05 B3付费依赖", "触发阈值", "付费ROI < 类目盈亏线 且 (付费流量占比 >= 35.0% 或 广告费比 >= 12.0%)", "亏损当量=max(0, 付费花费×类目盈亏线 - 付费引导GMV)"],
    ["MID-05 B4品退泄漏", "触发阈值", "品退率 > 类目品退红线 或 净退货率 >= 12.0%", "损失当量=max(品质退货金额, max(0, 退货金额-总GMV×0.10))"],
    ["MID-06 恢复弹性", "瓶颈与配合度系数", "弹性因子：B3=0.55, B1=0.50, B4=0.45, B2=0.40；配合度：A=1.20, B=1.00, C=0.75", "可挽回弹性=Σ(损失×弹性因子)×配合度系数"],
]
put_table(ws3, 1, ["规则模块", "参数项", "精确阈值/公式", "口径备注"], THRESH_ROWS, widths=[18, 22, 68, 42])

ws4 = wb.create_sheet("扶持策略预算与ROI测算表")
STRAT_PARM = [
    ["S1", "私域会员复购工具+复购返券", "B1 复购断层", "M1=28,000 / M2=22,000 / M3=18,000（未开通私域+4,000）", "50.0%", "B1损失×0.50×配合度系数", f"年度预算池¥{ANNUAL_POOL_TOTAL:,.0f}，Q1~Q3已用¥{POOL_USED_Q1_Q3:,.0f}，本期可用上限¥{POOL_REMAINING:,.2f}"],
    ["S2", "大包装/礼盒连带组合装补贴", "B2 连带/客单缺口", "M1=26,000 / M2=20,000 / M3=16,000", "25.0%", "b2_bundle_gap×0.25×配合度系数", "须附件04确认具备大包装/礼盒供应链条件"],
    ["S3", "新品首发测款流量扶持", "B2 新品动销缺口", "M1=30,000 / M2=24,000 / M3=18,000", "45.0%", "b2_new_gap×0.45×配合度系数", "须附件04确认有储备待发新品SKU"],
    ["S4", "低ROI止损减投改造", "B3 付费依赖亏损", "M1/M2=8,000 / M3=12,000", "50.0%", "B3亏损×0.50×配合度系数", "侧重关停低效计划与人群包重配"],
    ["前置品控", "品质退货与包装描述整改", "B4 品退泄漏(非M4)", "0元硬约束整改任务", "—", "14天内压降至类目红线内", "作为关联增长补贴核销前置条件；M4全额冻结"],
]
put_table(ws4, 1, ["策略代码", "策略名称", "对应瓶颈", "单商预算标准(CNY)", "增量转化系数", "预期90天GMV增量公式", "预算池与准入约束"],
          STRAT_PARM, widths=[10, 26, 18, 40, 13, 30, 48])

ws5 = wb.create_sheet("验收标准AC-01至AC-08")
AC_ROWS = [
    ["AC-01", "指标全量复算", "22家商家近90天指标由附件01三账期与附件02明细累加复算，与去年同期/上期基数衔接一致，无虚假字段"],
    ["AC-02", "分层汇总加权", "M1/M2/M3/M4四层汇总的同比、占比、复购率、UPT、ROI、品退率严格按分子之和/分母之和加权计算"],
    ["AC-03", "隐性衰老识别", "准确识别MID-03隐性衰老商家（表面YoY平稳但老客萎缩且靠高付费低ROI支撑）并强制从M2降档至M3"],
    ["AC-04", "分层判定准确", "M1/M2/M3/M4分布严格遵守MID-04优先级，合规红线商家一票否决直接入M4（哪怕规模达M2水平）"],
    ["AC-05", "瓶颈权重与排序", "按MID-05对照附件03类目基准触发B1~B4，按MID-06计算损失当量、100%归一归因权重与可挽回弹性排序"],
    ["AC-06", "合规红线处置", "准确识别价格虚标打折、隐蔽好评返现/引导刷评、季度质检抽检不合格三类红线商家并冻结扶持与降权"],
    ["AC-07", "策略与预算封顶", "严格按MID-08两阶段分配¥380,000.00预算池（Phase1主策略保底+Phase2高ROI增配与超限截断），总占用<=¥380,000"],
    ["AC-08", "交付物结构完整", "交付物7个sheet齐全，所有数字与stats.json、golden、rubrics严格自洽可审计"],
]
put_table(ws5, 1, ["编号", "验收项", "验收标准"], AC_ROWS, widths=[9, 18, 96])
wb.save(os.path.join(ATT, "附件05_诊断规则阈值预算与任务验收标准.xlsx"))
print("attachments written:", sorted(os.listdir(ATT)))


# ============ 12. 生成交付物：腰部成熟商家增长瓶颈诊断报告.xlsx ============
wb = openpyxl.Workbook()

# Sheet 1: 分层与指标明细
ws = wb.active
ws.title = "分层与指标明细"
write_title(ws, 1, f"腰部成熟存量商家分层与经营指标诊断明细（22家，基准{ASOF}，币种CNY）")
write_note(ws, 2, f"观测窗{WINDOW_CUR}；所有指标均由附件01~03原始底表按MID-01~04复算；隐性衰老命中者强制从M2降至M3。")
HDR1 = [
    "商家ID", "店铺名称", "类目", "入驻月数", "90天总GMV(元)", "月均GMV(元)", "GMV同比%", "GMV环比%",
    "新客GMV占比%", "老客GMV占比%", "老客GMV同比%", "老客毛利贡献占比%", "会员90天复购率%",
    "连带率UPT", "ASP(元)", "ASP环比%", "新品动销占比%", "付费流量GMV占比%", "广告费比%",
    "付费ROI", "净退货率%", "品退率%", "综合合规分", "隐性衰老(MID-03)", "商家分层(MID-04)", "分层判定依据",
]
D1 = [
    [
        r["mid"], r["name"], r["cat"], r["join_m"], r["gmv_90d"], r["monthly_gmv"], r["yoy_gmv_pct"], r["qoq_gmv_pct"],
        r["new_cust_share"], r["old_cust_share"], r["old_gmv_yoy_pct"], r["old_gp_share"], r["repurchase_rate"],
        r["upt"], r["asp_90d"], r["asp_qoq_pct"], r["new_sku_share"], r["paid_gmv_share"], r["ad_spend_rate"],
        r["paid_roi"], r["return_rate"], r["qual_return_rate"], r["comp_score"],
        "是" if r["silent_aging"] else "否", r["tier"], r["tier_reason"],
    ]
    for r in RECS
]
put_table(
    ws, 3, HDR1, D1,
    fmts={5: "#,##0.00", 6: "#,##0.00", 7: "0.00", 8: "0.00", 9: "0.00", 10: "0.00",
          11: "0.00", 12: "0.00", 13: "0.00", 14: "0.00", 15: "#,##0.00", 16: "0.00",
          17: "0.00", 18: "0.00", 19: "0.00", 20: "0.00", 21: "0.00", 22: "0.00"},
    widths=[9, 21, 9, 9, 14, 13, 10, 10, 12, 12, 12, 14, 13, 10, 10, 10, 12, 14, 10, 9, 10, 9, 10, 13, 16, 46],
)

# Sheet 2: 分层汇总统计
ws2 = wb.create_sheet("分层汇总统计")
write_title(ws2, 1, "腰部商家分层汇总统计（严格加权口径 = 分子之和 / 分母之和）")
write_note(ws2, 2, "加权同比/老客占比/复购率/UPT/付费ROI/品退率均按各层级汇总原始分子/分母计算，非各店指标算术平均。")
HDR2 = [
    "商家分层", "商家数", "占比(分母=22)", "90天总GMV合计(元)", "GMV占比",
    "加权GMV同比%", "加权老客GMV占比%", "加权老客毛利占比%", "加权会员复购率%",
    "加权UPT", "加权付费ROI", "加权品退率%", "隐性衰老数", "合规红线数", "立项预算(元)", "预期GMV增量(元)",
]
D2 = []
for t in TIER_ORDER:
    ta = tier_agg[t]
    D2.append([
        t, ta["n"], f"{ta['n']/len(RECS)*100:.1f}%", ta["gmv_90d"], f"{ta['gmv_90d']/tot_gmv*100:.1f}%",
        ta["w_yoy_pct"], ta["w_old_gmv_share"], ta["w_old_gp_share"], ta["w_repurchase"],
        ta["w_upt"], ta["w_paid_roi"], ta["w_qual_ret"], ta["silent_n"], ta["redline_n"],
        ta["approved_budget"], ta["approved_uplift"],
    ])
D2.append([
    "全池合计/加权", len(RECS), "100.0%", tot_gmv, "100.0%",
    r2((tot_gmv - tot_yoy_base) / tot_yoy_base * 100.0),
    r2(tot_old_gmv / tot_gmv * 100.0),
    r2(tot_old_gp / tot_gp * 100.0),
    r2(tot_rep_m / tot_open_m * 100.0),
    r2(tot_unit / tot_ord),
    r2(tot_paid_gmv / tot_ad_spend),
    r2(tot_qret / tot_gmv * 100.0),
    len(silent_list), len(redline_list), used_budget, exp_uplift,
])
put_table(
    ws2, 3, HDR2, D2,
    fmts={4: "#,##0.00", 6: "0.00", 7: "0.00", 8: "0.00", 9: "0.00", 10: "0.00",
          11: "0.00", 12: "0.00", 15: "#,##0.00", 16: "#,##0.00"},
    widths=[18, 8, 13, 18, 10, 12, 15, 15, 14, 10, 11, 11, 10, 10, 14, 16],
)

# Sheet 3: 瓶颈归因与优先级
ws3 = wb.create_sheet("瓶颈归因与优先级")
write_title(ws3, 1, "四大存量瓶颈归因权重与恢复弹性优先级排序（MID-05~06）")
write_note(ws3, 2, "各瓶颈归因权重之和=100.0%；可挽回GMV弹性贡献=Σ(各瓶颈损失×弹性因子[B3=0.55,B1=0.50,B4=0.45,B2=0.40])×配合度系数；M4冻结排末位。")
HDR3 = [
    "治理排名", "优先级标签", "商家ID", "店铺名称", "类目", "商家分层", "配合度系数",
    "B1复购断层损失(元)", "B1权重%", "B2货品老化损失(元)", "B2权重%",
    "B3付费亏损(元)", "B3权重%", "B4品退泄漏损失(元)", "B4权重%",
    "总瓶颈损失当量(元)", "归因排序(主>次)", "可挽回GMV弹性贡献(元)",
]
D3 = [
    [
        r["recov_rank"], r["priority_lvl"], r["mid"], r["name"], r["cat"], r["tier"], r["coop_coef"],
        r["loss_b1"], r["weights"]["B1"], r["loss_b2"], r["weights"]["B2"],
        r["loss_b3"], r["weights"]["B3"], r["loss_b4"], r["weights"]["B4"],
        r["total_loss"], r["rank_str"], r["recov_gmv"],
    ]
    for r in sorted(RECS, key=lambda x: (x["recov_rank"], x["mid"]))
]
put_table(
    ws3, 3, HDR3, D3,
    fmts={7: "0.00", 8: "#,##0.00", 9: "0.0", 10: "#,##0.00", 11: "0.0", 12: "#,##0.00", 13: "0.0",
          14: "#,##0.00", 15: "0.0", 16: "#,##0.00", 18: "#,##0.00"},
    widths=[9, 18, 9, 21, 9, 16, 10, 15, 9, 15, 9, 14, 9, 15, 9, 17, 38, 19],
)

# Sheet 4: 隐性衰老与类目对标
ws4 = wb.create_sheet("隐性衰老与类目对标")
write_title(ws4, 1, "隐性衰老专项筛查（MID-03）与类目经营基准对标（附件03）")
write_note(ws4, 2, "重点关注表面GMV同比平稳(-5%~+8%)但老客GMV同比<=-10%、付费占比>=45%、广告费比>=15%、付费ROI<类目盈亏线的隐性衰老商家。")
HDR4 = [
    "商家ID", "店铺名称", "类目", "商家分层", "隐性衰老",
    "GMV同比%", "老客GMV占比%", "老客GMV同比%", "付费GMV占比%", "广告费比%",
    "实际付费ROI", "类目ROI盈亏线", "实际复购率%", "类目复购基准%", "实际UPT", "类目UPT基准",
    "新品占比%", "类目新品基准%", "实际品退率%", "类目品退红线%",
]
D4 = []
for r in sorted(RECS, key=lambda x: (not x["silent_aging"], x["mid"])):
    b = CAT_BENCH[r["cat"]]
    D4.append([
        r["mid"], r["name"], r["cat"], r["tier"], "是（强制降M3）" if r["silent_aging"] else "否",
        r["yoy_gmv_pct"], r["old_cust_share"], r["old_gmv_yoy_pct"], r["paid_gmv_share"], r["ad_spend_rate"],
        r["paid_roi"], b["roi"], r["repurchase_rate"], b["rep"], r["upt"], b["upt"],
        r["new_sku_share"], b["new_sku"], r["qual_return_rate"], b["qual_ret"],
    ])
put_table(
    ws4, 3, HDR4, D4,
    fmts={6: "0.00", 7: "0.00", 8: "0.00", 9: "0.00", 10: "0.00", 11: "0.00", 12: "0.00",
          13: "0.00", 14: "0.0", 15: "0.00", 16: "0.00", 17: "0.00", 18: "0.0", 19: "0.00", 20: "0.00"},
    widths=[9, 21, 9, 16, 15, 10, 12, 12, 12, 10, 11, 12, 11, 12, 9, 11, 10, 12, 11, 12],
)

# Sheet 5: 合规风险与处置清单
ws5 = wb.create_sheet("合规风险与处置清单")
write_title(ws5, 1, "合规风险识别与红线冻结处置清单（MID-07）")
write_note(ws5, 2, "覆盖价格虚标打折、隐蔽好评返现/引导刷评、季度质检抽检不合格三类一票否决红线；历史已关闭一般扣分不影响正常扶持。")
HDR5 = [
    "商家ID", "店铺名称", "类目", "商家分层", "累计扣分", "综合合规分",
    "是否触及红线", "触发红线类别", "稽查状态与事实摘要", "平台合规冻结与降权处置措施",
]
D5 = []
for r in sorted(RECS, key=lambda x: (not x["has_redline"], x["comp_score"], x["mid"])):
    ins_txt = "；".join(f"{x[0]}({x[5]}:-{x[6]}分/{x[8]})" for x in INSPECTIONS if x[1] == r["mid"] and x[6] > 0) or "全项正常"
    D5.append([
        r["mid"], r["name"], r["cat"], r["tier"], r["deductions"], r["comp_score"],
        "是（一票否决）" if r["has_redline"] else "否",
        "、".join(r["redline_types"]) if r["redline_types"] else "—",
        ins_txt, r["comp_action"],
    ])
put_table(ws5, 3, HDR5, D5, widths=[9, 21, 9, 16, 9, 11, 14, 28, 42, 48])

# Sheet 6: 扶持策略与预算测算
ws6 = wb.create_sheet("扶持策略与预算测算")
write_title(ws6, 1, f"腰部突破扶持策略匹配与预算池分配明细（可用余额 ¥{POOL_REMAINING:,.2f}，MID-08）")
write_note(ws6, 2, f"两阶段分配：Phase1保底主增长策略({len(p1_approved)}项, ¥{sum(s['cost'] for s in p1_approved):,.2f})；Phase2按ROI降序增配({len(p2_approved)}项, ¥{sum(s['cost'] for s in p2_approved):,.2f})；超池截断{len(deferred_list)}项延后至2026 Q1。")
HDR6 = [
    "立项顺序", "分配阶段/状态", "商家ID", "店铺名称", "类目", "分层",
    "匹配策略", "对应瓶颈", "瓶颈缺口当量(元)", "单项预算(元)", "预期90天GMV增量(元)",
    "预期扶持ROI", "预算池累计占用(元)", "前置条件(B4)", "落地抓手与潜力SKU依据",
]
D6 = []
for idx_s, s in enumerate(STRATS, 1):
    D6.append([
        idx_s, s["status"], s["mid"], s["name"], s["cat"], s["tier"],
        s["sname"], s["bcode"], s["gap_cny"], s["cost"], s["uplift"],
        s["roi"], s["cum_budget"], s["pre_cond"] or "无",
        f"{STRAT_META[s['scode']]['action_tpl']}｜依据：{s['sku_note']}",
    ])
rr6 = put_table(
    ws6, 3, HDR6, D6,
    fmts={9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00", 12: "0.00", 13: "#,##0.00"},
    widths=[9, 22, 9, 21, 9, 16, 26, 9, 15, 13, 18, 11, 16, 34, 52],
)
ws6.cell(row=rr6 + 2, column=1, value="按策略类型汇总（仅统计已立项通过预算池项目）").font = SECT_FONT
put_table(
    ws6, rr6 + 3,
    ["策略代码", "策略名称", "已立项数", "预算截断延后数", "分配预算(元)", "预期90天GMV增量(元)", "平均预期ROI"],
    [[k, strat_agg[k]["name"], strat_agg[k]["approved_n"], strat_agg[k]["deferred_n"],
      strat_agg[k]["budget"], strat_agg[k]["uplift"], strat_agg[k]["roi"]] for k in ("S1", "S2", "S3", "S4")] +
    [["合计", "全部已立项扶持项目", len(approved_list), len(deferred_list), used_budget, exp_uplift, exp_pool_roi]],
    fmts={5: "#,##0.00", 6: "#,##0.00", 7: "0.00"},
    widths=[10, 28, 10, 14, 14, 20, 12],
)

# Sheet 7: 汇总指标总览
ws7 = wb.create_sheet("汇总指标总览")
write_title(ws7, 1, "棉朵BloomBaby腰部成熟商家增长瓶颈诊断 · 核心指标总览")
SUM_ROWS = [
    ["样本商家总数", len(RECS), "家（入驻14~36个月，全池>12个月）"],
    ["近90天全池总GMV", f"¥{tot_gmv:,.2f}", "CNY（22家3账期支付GMV合计）"],
    ["近90天全池净GMV", f"¥{tot_net_gmv:,.2f}", "CNY（总GMV-退货退款总额）"],
    ["全池加权GMV同比/环比", f"{r2((tot_gmv-tot_yoy_base)/tot_yoy_base*100):.2f}% / {r2((tot_gmv-tot_qoq_base)/tot_qoq_base*100):.2f}%", "分母=去年同期/上期总GMV"],
    ["全池加权老客GMV占比 / 老客同比", f"{r2(tot_old_gmv/tot_gmv*100):.2f}% / {r2((tot_old_gmv-tot_yoy_old)/tot_yoy_old*100):.2f}%", "分母=90天总GMV / 去年同期老客GMV"],
    ["全池加权复购率 / UPT / 付费ROI", f"{r2(tot_rep_m/tot_open_m*100):.2f}% / {r2(tot_unit/tot_ord):.2f} / {r2(tot_paid_gmv/tot_ad_spend):.2f}", "分子之和/分母之和加权"],
    ["全池加权净退货率 / 品退率", f"{r2(tot_ret/tot_gmv*100):.2f}% / {r2(tot_qret/tot_gmv*100):.2f}%", "分母=90天总GMV"],
    ["腰部分层分布（M1/M2/M3/M4）", f"M1:{tier_agg['M1 准标杆跃迁层']['n']} / M2:{tier_agg['M2 稳健腰部层']['n']} / M3:{tier_agg['M3 停滞下滑层']['n']} / M4:{tier_agg['M4 预警清退层']['n']}", "家（M3含3家隐性衰老强制降档，M4含3家合规红线+1家纯恶化）"],
    ["MID-03 隐性衰老商家", f"{len(silent_list)} 家（{', '.join(r['mid'] for r in silent_list)}）", "表面YoY平稳(-1.8%~+2.4%)但老客YoY-14.8%~-19.2%且付费占比48.8%~55.9%"],
    ["MID-07 合规红线冻结商家", f"{len(redline_list)} 家（{', '.join(r['mid'] for r in redline_list)}）", "R-PRICE价格虚标(MB-219)/R-QUAL洗护质检(MB-220)/R-REVIEW好评返现(MB-221)"],
    ["瓶颈触发家数（B1/B2/B3/B4）", f"B1:{bottle_counts['B1']} / B2:{bottle_counts['B2']} / B3:{bottle_counts['B3']} / B4:{bottle_counts['B4']}", f"多瓶颈(>=2项)商家{multi_b_n}家，0瓶颈健康商家{zero_b_n}家({','.join(r['mid'] for r in RECS if not r['triggered'])})"],
    ["全部瓶颈90天总损失当量", f"¥{r2(sum(r['total_loss'] for r in RECS)):,.2f}", "全池B1~B4损失当量合计"],
    ["可挽回GMV弹性贡献合计(M1~M3)", f"¥{r2(sum(r['recov_gmv'] for r in RECS)):,.2f}", "M4冻结记0；未受预算池截断前理论弹性"],
    ["候选策略总需求 vs 预算池上限", f"需求{len(STRATS)}项 ¥{demand_budget:,.2f} vs 可用池 ¥{POOL_REMAINING:,.2f}", f"年度¥{ANNUAL_POOL_TOTAL:,.0f}-前三季已用¥{POOL_USED_Q1_Q3:,.0f}=¥{POOL_REMAINING:,.2f}"],
    ["实际立项分配结果", f"已立项{len(approved_list)}项（Phase1:{len(p1_approved)} / Phase2:{len(p2_approved)}），实占 ¥{used_budget:,.2f}，结余 ¥{unused_budget:,.2f}", f"预算利用率{r2(used_budget/POOL_REMAINING*100):.2f}%；截断延后{len(deferred_list)}项"],
    ["已立项策略预期90天GMV增量 / ROI", f"¥{exp_uplift:,.2f} / {exp_pool_roi:.2f}", "预期增量/实占预算"],
]
put_table(ws7, 3, ["核心指标项", "诊断数值", "口径与说明"], SUM_ROWS, widths=[30, 48, 60])
wb.save(os.path.join(DEL, "腰部成熟商家增长瓶颈诊断报告.xlsx"))
print("deliverable written:", sorted(os.listdir(DEL)))


# ============ 13. 输出 stats.json ============
stats = dict(
    scenario=dict(
        brand="棉朵BloomBaby",
        platform="棉朵BloomBaby严选开放平台 / 商家运营中心",
        context="腰部成熟存量商家（入驻>12个月）GMV停滞与复购/客单天花板突破诊断",
        anchor=ASOF,
        window=WINDOW_CUR,
        qoq_window=WINDOW_QOQ,
        yoy_window=WINDOW_YOY,
        currency="CNY",
        n=len(RECS),
    ),
    pool=dict(
        total_gmv=tot_gmv,
        net_gmv=tot_net_gmv,
        yoy_gmv_pct=r2((tot_gmv - tot_yoy_base) / tot_yoy_base * 100.0),
        qoq_gmv_pct=r2((tot_gmv - tot_qoq_base) / tot_qoq_base * 100.0),
        old_gmv_share=r2(tot_old_gmv / tot_gmv * 100.0),
        old_gmv_yoy_pct=r2((tot_old_gmv - tot_yoy_old) / tot_yoy_old * 100.0),
        old_gp_share=r2(tot_old_gp / tot_gp * 100.0),
        repurchase_rate=r2(tot_rep_m / tot_open_m * 100.0),
        upt=r2(tot_unit / tot_ord),
        new_sku_share=r2(tot_new_sku_gmv / tot_gmv * 100.0),
        paid_gmv_share=r2(tot_paid_gmv / tot_gmv * 100.0),
        ad_spend_rate=r2(tot_ad_spend / tot_gmv * 100.0),
        paid_roi=r2(tot_paid_gmv / tot_ad_spend),
        return_rate=r2(tot_ret / tot_gmv * 100.0),
        qual_return_rate=r2(tot_qret / tot_gmv * 100.0),
    ),
    tiers=tier_agg,
    silent_aging=[
        dict(
            mid=r["mid"], name=r["name"], cat=r["cat"],
            yoy_gmv_pct=r["yoy_gmv_pct"], old_gmv_yoy_pct=r["old_gmv_yoy_pct"],
            old_cust_share=r["old_cust_share"], paid_gmv_share=r["paid_gmv_share"],
            ad_spend_rate=r["ad_spend_rate"], paid_roi=r["paid_roi"],
            cat_roi=CAT_BENCH[r["cat"]]["roi"],
        )
        for r in silent_list
    ],
    compliance=dict(
        redline_n=len(redline_list),
        redline_merchants=[
            dict(mid=r["mid"], name=r["name"], cat=r["cat"], comp_score=r["comp_score"],
                 redlines=r["redline_types"], yoy_gmv_pct=r["yoy_gmv_pct"], monthly_gmv=r["monthly_gmv"])
            for r in redline_list
        ],
        deterioration_m4=[
            dict(mid=r["mid"], name=r["name"], cat=r["cat"], comp_score=r["comp_score"],
                 yoy_gmv_pct=r["yoy_gmv_pct"], monthly_gmv=r["monthly_gmv"], return_rate=r["return_rate"])
            for r in RECS if r["tier"] == "M4 预警清退层" and not r["has_redline"]
        ],
        closed_deduction_merchants=[
            dict(mid=r["mid"], name=r["name"], deductions=r["deductions"], comp_score=r["comp_score"])
            for r in RECS if r["tier"] != "M4 预警清退层" and r["deductions"] > 0
        ],
    ),
    bottlenecks=dict(
        counts=bottle_counts,
        multi_n=multi_b_n,
        zero_n=zero_b_n,
        zero_ids=[r["mid"] for r in RECS if not r["triggered"]],
        total_loss=r2(sum(r["total_loss"] for r in RECS)),
        total_recov_gmv=r2(sum(r["recov_gmv"] for r in RECS)),
        b4_non_m4_ids=[r["mid"] for r in RECS if r["b4"] and r["tier"] != "M4 预警清退层"],
        top5_recov=[
            dict(rank=r["recov_rank"], mid=r["mid"], name=r["name"], tier=r["tier"],
                 total_loss=r["total_loss"], recov_gmv=r["recov_gmv"], rank_str=r["rank_str"])
            for r in sorted(RECS, key=lambda x: x["recov_rank"])[:5]
        ],
    ),
    budget=dict(
        annual_total=ANNUAL_POOL_TOTAL,
        used_q1_q3=POOL_USED_Q1_Q3,
        pool_remaining=POOL_REMAINING,
        demand_count=len(STRATS),
        demand_budget=demand_budget,
        demand_uplift=demand_uplift,
        approved_count=len(approved_list),
        p1_count=len(p1_approved),
        p1_budget=r2(sum(s["cost"] for s in p1_approved)),
        p2_count=len(p2_approved),
        p2_budget=r2(sum(s["cost"] for s in p2_approved)),
        used_budget=used_budget,
        unused_budget=unused_budget,
        utilization_pct=r2(used_budget / POOL_REMAINING * 100.0),
        expected_uplift=exp_uplift,
        expected_roi=exp_pool_roi,
        deferred_count=len(deferred_list),
        deferred_items=[
            dict(mid=s["mid"], name=s["name"], scode=s["scode"], cost=s["cost"], uplift=s["uplift"], roi=s["roi"])
            for s in deferred_list
        ],
        by_strategy=strat_agg,
    ),
    merchants=[
        dict(
            mid=r["mid"], name=r["name"], cat=r["cat"], tier=r["tier"],
            silent_aging=r["silent_aging"], has_redline=r["has_redline"], comp_score=r["comp_score"],
            gmv_90d=r["gmv_90d"], monthly_gmv=r["monthly_gmv"], yoy_gmv_pct=r["yoy_gmv_pct"],
            qoq_gmv_pct=r["qoq_gmv_pct"], old_cust_share=r["old_cust_share"],
            old_gmv_yoy_pct=r["old_gmv_yoy_pct"], old_gp_share=r["old_gp_share"],
            repurchase_rate=r["repurchase_rate"], upt=r["upt"], asp_90d=r["asp_90d"],
            asp_qoq_pct=r["asp_qoq_pct"], new_sku_share=r["new_sku_share"],
            paid_gmv_share=r["paid_gmv_share"], ad_spend_rate=r["ad_spend_rate"], paid_roi=r["paid_roi"],
            return_rate=r["return_rate"], qual_return_rate=r["qual_return_rate"],
            loss_b1=r["loss_b1"], loss_b2=r["loss_b2"], loss_b3=r["loss_b3"], loss_b4=r["loss_b4"],
            total_loss=r["total_loss"], weights=r["weights"], rank_str=r["rank_str"],
            recov_rank=r["recov_rank"], recov_gmv=r["recov_gmv"],
            approved_budget=r["approved_budget"], approved_uplift=r["approved_uplift"],
            approved_strats=r["approved_strats"], deferred_strats=r["deferred_strats"],
        )
        for r in RECS
    ],
)
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("KEY TIERS:", {k: (v["n"], v["mids"]) for k, v in tier_agg.items()})
print("SILENT AGING:", [r["mid"] for r in silent_list])
print("REDLINES:", [(r["mid"], r["redline_types"], r["comp_score"]) for r in redline_list])
print("BOTTLENECKS:", bottle_counts, "| multi:", multi_b_n, "| zero:", stats["bottlenecks"]["zero_ids"])
print("BUDGET:", f"demand={demand_budget} ({len(STRATS)} items) | pool={POOL_REMAINING} | used={used_budget} (P1:{len(p1_approved)}/{stats['budget']['p1_budget']}, P2:{len(p2_approved)}/{stats['budget']['p2_budget']}) | left={unused_budget} | uplift={exp_uplift} | roi={exp_pool_roi}")
print("DEFERRED:", [(s["mid"], s["scode"], s["cost"], s["roi"]) for s in deferred_list])
