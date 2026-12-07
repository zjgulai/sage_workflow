#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037464601546538 技术服务与事件响应工作流 > 分析技术事件影响（P1，meta_hit=true）
场景：2025年黑五网一（2025-11-24 ~ 12-01）棉朵BloomBaby 海外电商核心渠道
     （Shopify 独立站 + TikTok Shop US + TikTok Shop UK + Amazon US）9起技术事件影响分析。
口径：USD 主口径 + 按 USD/CNY=7.10 折合人民币校验；统一核算时区 UTC；评估基准 2025-12-02 10:00 UTC；
     严格剔除演练（INC-BF-002）、非技术归责（INC-BF-004）、重复子事件（INC-BF-006）3起，
     对有效6起（共17个受影响小时格）构建同周日同小时清洗基线（剔除双11峰值/历史故障/爬虫脉冲后×大促系数），
     逐格核算受影响时长、损失订单、损失GMV、广告空耗损失及客诉触点，归类4大影响类型，
     输出《黑五网一跨境渠道技术事件影响分析报告.xlsx》及 tmp/stats.json。
"""
import json, os, sys
from datetime import datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from xlsx_common import autowidth, pct  # noqa: F401

BASE = os.path.join(ROOT, "answers", "7709037464601546538")
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

USD_CNY = Decimal("7.10")
EVAL_TIME = "2025-12-02 10:00 UTC"
REPORT_NAME = "黑五网一跨境渠道技术事件影响分析报告.xlsx"


def r2(val):
    return float(Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def rsum2(vals):
    return float(sum((Decimal(str(v)) for v in vals), Decimal("0.00")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def to_cny(usd):
    return float((Decimal(str(usd)) * USD_CNY).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


WEEKDAYS_CN = {0: "周一", 1: "周二", 2: "周三", 3: "周四", 4: "周五", 5: "周六", 6: "周日"}


# ============ 1. 渠道与大促系数、故障模式常量（附件01镜像） ============
CHANNELS = {
    "Shopify独立站": {"tz": "UTC-5 (EST)", "currency": "USD", "note": "欧美DTC独立站，Stripe/PayPal结账"},
    "TikTok Shop US": {"tz": "UTC-5 (EST)", "currency": "USD", "note": "美国小店，达人直播+短视频带货"},
    "TikTok Shop UK": {"tz": "UTC+0 (GMT)", "currency": "USD", "note": "英国小店，平台后台按USD统一结算导出"},
    "Amazon US": {"tz": "UTC-8 (PST)", "currency": "USD", "note": "美国自营+VC/FBA履约"},
}


def get_bfcm_factor(date_str, channel):
    if date_str in ("2025-11-24", "2025-11-25", "2025-11-26"):
        m = {"Shopify独立站": 1.40, "TikTok Shop US": 1.50, "TikTok Shop UK": 1.35, "Amazon US": 1.45}
    elif date_str == "2025-11-27":
        m = {"Shopify独立站": 1.70, "TikTok Shop US": 1.80, "TikTok Shop UK": 1.55, "Amazon US": 1.65}
    elif date_str in ("2025-11-28", "2025-11-29"):
        m = {"Shopify独立站": 2.20, "TikTok Shop US": 2.40, "TikTok Shop UK": 1.90, "Amazon US": 2.10}
    elif date_str == "2025-11-30":
        m = {"Shopify独立站": 1.60, "TikTok Shop US": 1.70, "TikTok Shop UK": 1.50, "Amazon US": 1.60}
    elif date_str in ("2025-12-01", "2025-12-02"):
        m = {"Shopify独立站": 2.00, "TikTok Shop US": 2.10, "TikTok Shop UK": 1.75, "Amazon US": 1.95}
    else:
        raise ValueError(f"Unsupported date {date_str}")
    return m[channel]


FAULT_MODES = {
    "结账网关阻断": (1.00, "支付/税费/结账接口阻断，广告点击落入死胡同，转化几乎归零"),
    "Redis会话雪崩全站阻断": (1.00, "全站会话缓存失效导致购物车清空与结账报错"),
    "直播购物车API限流": (0.60, "直播间加购接口限流，部分用户反复重试但转化严重受损"),
    "促销券校验缓存异常": (0.60, "大促满减券校验失败引发弃单，部分非用券订单仍可完成"),
    "CDN首屏资源慢加载降级": (0.35, "落地页首屏与SKU选择器超时引发高跳出，投放浪费显著"),
    "FBA库存Webhook同步延迟": (0.00, "后台库存同步滞后引发假性缺货与超卖取消，前台广告落地正常"),
    "混沌演练压测": (0.00, "计划内混沌压测演练（非生产故障，R-02剔除）"),
    "运营折扣配置误操作": (0.00, "运营人员手工叠加配置促销码，系统按规则执行（非技术归责，R-02剔除）"),
}

TECH_TICKET_CATS = {"支付失败", "结账报错", "页面加载超时", "优惠券校验异常", "库存超卖取消", "加购限流报错"}


# ============ 2. 9起原始事件台账（附件02） ============
INCIDENTS_RAW = [
    {
        "id": "INC-BF-001",
        "title": "Shopify独立站黑五预热首屏CDN与SKU选择器加载超时",
        "channel": "Shopify独立站",
        "skus": "BB-1000（轻便婴儿车）、CS-200（提篮式安全座椅）",
        "start": "2025-11-24 14:20",
        "end": "2025-11-24 15:50",
        "fault_mode": "CDN首屏资源慢加载降级",
        "nature": "生产故障",
        "parent_id": "",
        "tech_attr": "技术归责-我方前端与CDN配置",
        "root_summary": "Cloudflare边缘缓存规则误将SKU动态价格API设为穿透回源，黑五预热早高峰源站CPU打满导致首屏加载>11s",
        "reporter": "陈宇航（SRE）",
    },
    {
        "id": "INC-BF-002",
        "title": "Shopify独立站黑五全链路压测与主库切换混沌演练",
        "channel": "Shopify独立站",
        "skus": "全站压测沙箱SKU",
        "start": "2025-11-26 02:00",
        "end": "2025-11-26 03:00",
        "fault_mode": "混沌演练压测",
        "nature": "混沌演练",
        "parent_id": "",
        "tech_attr": "演练测试（非真实故障）",
        "root_summary": "技术部按黑五保障计划在低峰期执行灰度主库故障注入演练，流量走影子库未影响真实买家",
        "reporter": "周子墨（技术值班经理）",
    },
    {
        "id": "INC-BF-003",
        "title": "TikTok Shop UK黑五喂养专场满减优惠券校验缓存失效",
        "channel": "TikTok Shop UK",
        "skus": "BF-150（防胀气奶瓶）、BF-250、FM-02（辅食料理机）",
        "start": "2025-11-26 19:10",
        "end": "2025-11-26 21:25",
        "fault_mode": "促销券校验缓存异常",
        "nature": "生产故障",
        "parent_id": "",
        "tech_attr": "技术归责-我方促销中台缓存",
        "root_summary": "促销服务本地缓存TTL配置错误导致新批次满减券状态同步延迟，英国晚间黄金时段结账频繁报错",
        "reporter": "林佳琪（技术运营专员）",
    },
    {
        "id": "INC-BF-004",
        "title": "Amazon US纸尿裤湿巾折扣码误叠加触发卖家中心自动风控暂停",
        "channel": "Amazon US",
        "skus": "NB-DB01（纸尿裤日用NB）、FW-80（婴儿湿巾80抽）",
        "start": "2025-11-27 16:00",
        "end": "2025-11-27 18:30",
        "fault_mode": "运营折扣配置误操作",
        "nature": "运营配置事件",
        "parent_id": "",
        "tech_attr": "非技术归责（运营误配）",
        "root_summary": "海外运营在Seller Central误将40% Code与20% Coupon设为可叠加后人工紧急下架重配，系统无代码或接口故障",
        "reporter": "张若曦（IT服务台工程师）",
    },
    {
        "id": "INC-BF-005",
        "title": "Shopify独立站黑五峰值Stripe/PayPal 3DS网关熔断叠加Redis会话雪崩",
        "channel": "Shopify独立站",
        "skus": "BB-1000、BB-1100（双人折叠婴儿车）、CS-200、MB-300（新生儿提篮）",
        "start": "2025-11-28 15:15",
        "end": "2025-11-28 17:45",
        "fault_mode": "Redis会话雪崩全站阻断",
        "nature": "生产故障",
        "parent_id": "",
        "tech_attr": "技术归责-我方支付编排与会话集群",
        "root_summary": "黑五峰值并发激增触发Redis连接池耗尽与会话驱逐，叠加3DS回调线程池打满引发大件出行品类结账大面积失败",
        "reporter": "周子墨（技术值班经理）",
    },
    {
        "id": "INC-BF-006",
        "title": "Shopify独立站订单回调队列积压超时衍生告警",
        "channel": "Shopify独立站",
        "skus": "全站结账",
        "start": "2025-11-28 15:25",
        "end": "2025-11-28 17:10",
        "fault_mode": "结账网关阻断",
        "nature": "衍生子事件",
        "parent_id": "INC-BF-005",
        "tech_attr": "技术归责-重复关联子事件",
        "root_summary": "由主事件INC-BF-005网关熔断及Redis雪崩直接引发的下游订单Webhook队列积压告警，时段与渠道完全重合",
        "reporter": "陈宇航（SRE）",
    },
    {
        "id": "INC-BF-007",
        "title": "TikTok Shop US黑五头部达人专场直播间购物车API限流",
        "channel": "TikTok Shop US",
        "skus": "NB-DB01、NB-Pull（拉拉裤NB）、FW-80",
        "start": "2025-11-28 21:30",
        "end": "2025-11-28 23:15",
        "fault_mode": "直播购物车API限流",
        "nature": "生产故障",
        "parent_id": "",
        "tech_attr": "技术归责-我方网关限流阈值过低",
        "root_summary": "美国达人专场直播开播后加购QPS冲破网关静态令牌桶阈值（未开弹性扩容），引发105分钟加购报错与直播投流浪费",
        "reporter": "沈思远（运维工程师）",
    },
    {
        "id": "INC-BF-008",
        "title": "Amazon US FBA美西仓库存Webhook同步滞后导致假性缺货与超卖取消",
        "channel": "Amazon US",
        "skus": "BB-1000、CS-200、CM-90（护脊婴儿床垫）",
        "start": "2025-11-29 13:00",
        "end": "2025-11-29 16:20",
        "fault_mode": "FBA库存Webhook同步延迟",
        "nature": "生产故障",
        "parent_id": "",
        "tech_attr": "技术归责-OMS库存同步消费组阻塞",
        "root_summary": "OMS库存Webhook消费组死信队列重试阻塞200分钟，导致部分SKU前台假性缺货下架、另一部分超卖后被动取消触发高密度客诉",
        "reporter": "顾明哲（技术项目经理）",
    },
    {
        "id": "INC-BF-009",
        "title": "TikTok Shop US网一峰值结账税费计算微服务超时阻断",
        "channel": "TikTok Shop US",
        "skus": "FM-02（辅食料理机）、BS-4P（婴儿床品4件套）、TK-100（早教积木）",
        "start": "2025-12-01 17:10",
        "end": "2025-12-01 18:50",
        "fault_mode": "结账网关阻断",
        "nature": "生产故障",
        "parent_id": "",
        "tech_attr": "技术归责-我方税费计算微服务GC停顿",
        "root_summary": "网一促销期间各州消费税规则表未做本地预热导致JVM频繁Full GC，结账税费算价接口超时30s阻断支付提交",
        "reporter": "林佳琪（技术运营专员）",
    },
]


# ============ 3. 分渠道分小时实绩、历史样本(W-4~W-1)与广告消耗 ============
# 每个条目对应一个小时格（包含：17个有效故障格 + 3个剔除事件背景格 + 6个恢复后+1h观测格）
# hist_samples: [(orders, gmv, status), ...] for W-4, W-3, W-2, W-1
# ads: [(campaign_name, platform, spend_usd), ...]
HOURLY_RAW = [
    # ---------- INC-BF-001 (Shopify, 2025-11-24 周一, factor=1.40, waste=0.35) ----------
    {
        "rec_id": "HR-001", "inc_id": "INC-BF-001", "slot_type": "故障窗口",
        "channel": "Shopify独立站", "date": "2025-11-24", "hour": "14:00-15:00",
        "uv": 3820, "actual_orders": 29, "actual_gmv": 3422.00,
        "hist": [(30, 3600.0, "正常"), (32, 3840.0, "正常"), (68, 8160.0, "异常-双11脉冲"), (28, 3360.0, "正常")],
        "ads": [("Meta_BFCM_Retargeting_US", "Meta Ads", 780.00), ("Google_PMax_Stroller", "Google Ads", 720.00)],
    },
    {
        "rec_id": "HR-002", "inc_id": "INC-BF-001", "slot_type": "故障窗口",
        "channel": "Shopify独立站", "date": "2025-11-24", "hour": "15:00-16:00",
        "uv": 4190, "actual_orders": 31, "actual_gmv": 3658.00,
        "hist": [(34, 4080.0, "正常"), (36, 4320.0, "正常"), (35, 4200.0, "正常"), (35, 4200.0, "正常")],
        "ads": [("Meta_BFCM_Retargeting_US", "Meta Ads", 860.00), ("Google_PMax_Stroller", "Google Ads", 760.00)],
    },
    {
        "rec_id": "HR-003", "inc_id": "INC-BF-001", "slot_type": "恢复后观测(+1h)",
        "channel": "Shopify独立站", "date": "2025-11-24", "hour": "16:00-17:00",
        "uv": 4380, "actual_orders": 48, "actual_gmv": 5760.00,
        "hist": [(32, 3840.0, "正常"), (34, 4080.0, "正常"), (33, 3960.0, "正常"), (33, 3960.0, "正常")],
        "ads": [("Meta_BFCM_Retargeting_US", "Meta Ads", 820.00), ("Google_PMax_Stroller", "Google Ads", 740.00)],
    },

    # ---------- INC-BF-002 (EXCLUDED 演练: Shopify, 2025-11-26 02:00-03:00) ----------
    {
        "rec_id": "HR-004", "inc_id": "INC-BF-002", "slot_type": "已剔除事件窗口",
        "channel": "Shopify独立站", "date": "2025-11-26", "hour": "02:00-03:00",
        "uv": 980, "actual_orders": 14, "actual_gmv": 1540.00,
        "hist": [(10, 1100.0, "正常"), (11, 1210.0, "正常"), (9, 990.0, "正常"), (10, 1100.0, "正常")],
        "ads": [("Meta_AlwaysOn_Night", "Meta Ads", 120.00)],
    },

    # ---------- INC-BF-003 (TikTok Shop UK, 2025-11-26 周三, factor=1.35, waste=0.60) ----------
    {
        "rec_id": "HR-005", "inc_id": "INC-BF-003", "slot_type": "故障窗口",
        "channel": "TikTok Shop UK", "date": "2025-11-26", "hour": "19:00-20:00",
        "uv": 2950, "actual_orders": 15, "actual_gmv": 735.00,
        "hist": [(20, 1000.0, "正常"), (22, 1100.0, "正常"), (9, 450.0, "异常-历史故障"), (18, 900.0, "正常")],
        "ads": [("TT_UK_Feeding_Warmup", "TikTok Ads", 240.00)],
    },
    {
        "rec_id": "HR-006", "inc_id": "INC-BF-003", "slot_type": "故障窗口",
        "channel": "TikTok Shop UK", "date": "2025-11-26", "hour": "20:00-21:00",
        "uv": 3420, "actual_orders": 14, "actual_gmv": 686.00,
        "hist": [(28, 1400.0, "正常"), (30, 1500.0, "正常"), (32, 1600.0, "正常"), (30, 1500.0, "正常")],
        "ads": [("TT_UK_Feeding_Warmup", "TikTok Ads", 280.00)],
    },
    {
        "rec_id": "HR-007", "inc_id": "INC-BF-003", "slot_type": "故障窗口",
        "channel": "TikTok Shop UK", "date": "2025-11-26", "hour": "21:00-22:00",
        "uv": 3100, "actual_orders": 22, "actual_gmv": 1089.00,
        "hist": [(22, 1100.0, "正常"), (24, 1200.0, "正常"), (58, 2900.0, "异常-双11脉冲"), (26, 1300.0, "正常")],
        "ads": [("TT_UK_Feeding_Warmup", "TikTok Ads", 180.00)],
    },
    {
        "rec_id": "HR-008", "inc_id": "INC-BF-003", "slot_type": "恢复后观测(+1h)",
        "channel": "TikTok Shop UK", "date": "2025-11-26", "hour": "22:00-23:00",
        "uv": 2480, "actual_orders": 27, "actual_gmv": 1350.00,
        "hist": [(19, 950.0, "正常"), (21, 1050.0, "正常"), (20, 1000.0, "正常"), (20, 1000.0, "正常")],
        "ads": [("TT_UK_Feeding_Warmup", "TikTok Ads", 160.00)],
    },

    # ---------- INC-BF-004 (EXCLUDED 非技术归责: Amazon US, 2025-11-27 16:00-18:30) ----------
    {
        "rec_id": "HR-009", "inc_id": "INC-BF-004", "slot_type": "已剔除事件窗口",
        "channel": "Amazon US", "date": "2025-11-27", "hour": "16:00-17:00",
        "uv": 5100, "actual_orders": 49, "actual_gmv": 1820.00,
        "hist": [(38, 1900.0, "正常"), (40, 2000.0, "正常"), (42, 2100.0, "正常"), (40, 2000.0, "正常")],
        "ads": [("AMZ_SP_Diaper_Exact", "Amazon Ads", 310.00)],
    },

    # ---------- INC-BF-005 (Shopify, 2025-11-28 周五, factor=2.20, waste=1.00) ----------
    {
        "rec_id": "HR-010", "inc_id": "INC-BF-005", "slot_type": "故障窗口",
        "channel": "Shopify独立站", "date": "2025-11-28", "hour": "15:00-16:00",
        "uv": 8950, "actual_orders": 28, "actual_gmv": 4060.00,
        "hist": [(42, 6300.0, "正常"), (44, 6600.0, "正常"), (95, 14250.0, "异常-双11脉冲"), (40, 6000.0, "正常")],
        "ads": [("Meta_BF_Peak_Conversion", "Meta Ads", 900.00), ("Google_Search_Brand_BF", "Google Ads", 700.00)],
    },
    {
        "rec_id": "HR-011", "inc_id": "INC-BF-005", "slot_type": "故障窗口",
        "channel": "Shopify独立站", "date": "2025-11-28", "hour": "16:00-17:00",
        "uv": 9820, "actual_orders": 9, "actual_gmv": 1260.00,
        "hist": [(48, 7200.0, "正常"), (52, 7800.0, "正常"), (50, 7500.0, "正常"), (50, 7500.0, "正常")],
        "ads": [("Meta_BF_Peak_Conversion", "Meta Ads", 1000.00), ("Google_Search_Brand_BF", "Google Ads", 800.00)],
    },
    {
        "rec_id": "HR-012", "inc_id": "INC-BF-005", "slot_type": "故障窗口",
        "channel": "Shopify独立站", "date": "2025-11-28", "hour": "17:00-18:00",
        "uv": 9140, "actual_orders": 32, "actual_gmv": 4640.00,
        "hist": [(44, 6600.0, "正常"), (46, 6900.0, "正常"), (110, 8800.0, "异常-爬虫流量"), (45, 6750.0, "正常")],
        "ads": [("Meta_BF_Peak_Conversion", "Meta Ads", 900.00), ("Google_Search_Brand_BF", "Google Ads", 700.00)],
    },
    {
        "rec_id": "HR-013", "inc_id": "INC-BF-005", "slot_type": "恢复后观测(+1h)",
        "channel": "Shopify独立站", "date": "2025-11-28", "hour": "18:00-19:00",
        "uv": 9650, "actual_orders": 116, "actual_gmv": 17400.00,
        "hist": [(46, 6900.0, "正常"), (48, 7200.0, "正常"), (47, 7050.0, "正常"), (47, 7050.0, "正常")],
        "ads": [("Meta_BF_Peak_Conversion", "Meta Ads", 950.00), ("Google_Search_Brand_BF", "Google Ads", 750.00)],
    },

    # ---------- INC-BF-006 (EXCLUDED 重复子事件: Shopify, 2025-11-28 15:25-17:10) ----------
    {
        "rec_id": "HR-014", "inc_id": "INC-BF-006", "slot_type": "已剔除事件窗口",
        "channel": "Shopify独立站", "date": "2025-11-28", "hour": "16:00-17:00",
        "uv": 9820, "actual_orders": 9, "actual_gmv": 1260.00,
        "hist": [(48, 7200.0, "正常"), (52, 7800.0, "正常"), (50, 7500.0, "正常"), (50, 7500.0, "正常")],
        "ads": [],
    },

    # ---------- INC-BF-007 (TikTok Shop US, 2025-11-28 周五, factor=2.40, waste=0.60) ----------
    {
        "rec_id": "HR-015", "inc_id": "INC-BF-007", "slot_type": "故障窗口",
        "channel": "TikTok Shop US", "date": "2025-11-28", "hour": "21:00-22:00",
        "uv": 12400, "actual_orders": 92, "actual_gmv": 2714.00,
        "hist": [(65, 1950.0, "正常"), (68, 2040.0, "正常"), (140, 4200.0, "异常-双11脉冲"), (62, 1860.0, "正常")],
        "ads": [("TT_Live_Boost_Diaper", "TikTok Ads", 1200.00), ("TT_ShortVideo_Spark", "TikTok Ads", 600.00)],
    },
    {
        "rec_id": "HR-016", "inc_id": "INC-BF-007", "slot_type": "故障窗口",
        "channel": "TikTok Shop US", "date": "2025-11-28", "hour": "22:00-23:00",
        "uv": 13800, "actual_orders": 68, "actual_gmv": 1972.00,
        "hist": [(74, 2220.0, "正常"), (76, 2280.0, "正常"), (75, 2250.0, "正常"), (75, 2250.0, "正常")],
        "ads": [("TT_Live_Boost_Diaper", "TikTok Ads", 1350.00), ("TT_ShortVideo_Spark", "TikTok Ads", 650.00)],
    },
    {
        "rec_id": "HR-017", "inc_id": "INC-BF-007", "slot_type": "故障窗口",
        "channel": "TikTok Shop US", "date": "2025-11-28", "hour": "23:00-24:00",
        "uv": 11200, "actual_orders": 126, "actual_gmv": 3780.00,  # 零损失边界格：后45分钟快速修复并冲量，实绩略超基线
        "hist": [(50, 1500.0, "正常"), (52, 1560.0, "正常"), (20, 600.0, "异常-历史故障"), (48, 1440.0, "正常")],
        "ads": [("TT_Live_Boost_Diaper", "TikTok Ads", 800.00), ("TT_ShortVideo_Spark", "TikTok Ads", 400.00)],
    },
    {
        "rec_id": "HR-018", "inc_id": "INC-BF-007", "slot_type": "恢复后观测(+1h)",
        "channel": "TikTok Shop US", "date": "2025-11-29", "hour": "00:00-01:00",
        "uv": 8600, "actual_orders": 94, "actual_gmv": 2820.00,
        "hist": [(38, 1140.0, "正常"), (40, 1200.0, "正常"), (42, 1260.0, "正常"), (40, 1200.0, "正常")],
        "ads": [("TT_Live_Boost_Diaper", "TikTok Ads", 500.00)],
    },

    # ---------- INC-BF-008 (Amazon US, 2025-11-29 周六, factor=2.10, waste=0.00) ----------
    {
        "rec_id": "HR-019", "inc_id": "INC-BF-008", "slot_type": "故障窗口",
        "channel": "Amazon US", "date": "2025-11-29", "hour": "13:00-14:00",
        "uv": 6400, "actual_orders": 64, "actual_gmv": 6272.00,
        "hist": [(38, 3800.0, "正常"), (42, 4200.0, "正常"), (88, 8800.0, "异常-双11脉冲"), (40, 4000.0, "正常")],
        "ads": [("AMZ_SP_Exact_Stroller", "Amazon Ads", 380.00), ("AMZ_SB_Brand_BF", "Amazon Ads", 240.00)],
    },
    {
        "rec_id": "HR-020", "inc_id": "INC-BF-008", "slot_type": "故障窗口",
        "channel": "Amazon US", "date": "2025-11-29", "hour": "14:00-15:00",
        "uv": 6950, "actual_orders": 66, "actual_gmv": 6468.00,
        "hist": [(44, 4400.0, "正常"), (46, 4600.0, "正常"), (45, 4500.0, "正常"), (45, 4500.0, "正常")],
        "ads": [("AMZ_SP_Exact_Stroller", "Amazon Ads", 420.00), ("AMZ_SB_Brand_BF", "Amazon Ads", 260.00)],
    },
    {
        "rec_id": "HR-021", "inc_id": "INC-BF-008", "slot_type": "故障窗口",
        "channel": "Amazon US", "date": "2025-11-29", "hour": "15:00-16:00",
        "uv": 7200, "actual_orders": 72, "actual_gmv": 7056.00,
        "hist": [(46, 4600.0, "正常"), (50, 5000.0, "正常"), (22, 2200.0, "异常-历史故障"), (48, 4800.0, "正常")],
        "ads": [("AMZ_SP_Exact_Stroller", "Amazon Ads", 450.00), ("AMZ_SB_Brand_BF", "Amazon Ads", 280.00)],
    },
    {
        "rec_id": "HR-022", "inc_id": "INC-BF-008", "slot_type": "故障窗口",
        "channel": "Amazon US", "date": "2025-11-29", "hour": "16:00-17:00",
        "uv": 6700, "actual_orders": 76, "actual_gmv": 7448.00,
        "hist": [(42, 4200.0, "正常"), (40, 4000.0, "正常"), (38, 3800.0, "正常"), (40, 4000.0, "正常")],
        "ads": [("AMZ_SP_Exact_Stroller", "Amazon Ads", 400.00), ("AMZ_SB_Brand_BF", "Amazon Ads", 250.00)],
    },
    {
        "rec_id": "HR-023", "inc_id": "INC-BF-008", "slot_type": "恢复后观测(+1h)",
        "channel": "Amazon US", "date": "2025-11-29", "hour": "17:00-18:00",
        "uv": 6500, "actual_orders": 83, "actual_gmv": 8250.00,
        "hist": [(38, 3800.0, "正常"), (40, 4000.0, "正常"), (40, 4000.0, "正常"), (42, 4200.0, "正常")],
        "ads": [("AMZ_SP_Exact_Stroller", "Amazon Ads", 390.00)],
    },

    # ---------- INC-BF-009 (TikTok Shop US, 2025-12-01 周一, factor=2.10, waste=1.00) ----------
    {
        "rec_id": "HR-024", "inc_id": "INC-BF-009", "slot_type": "故障窗口",
        "channel": "TikTok Shop US", "date": "2025-12-01", "hour": "17:00-18:00",
        "uv": 5600, "actual_orders": 28, "actual_gmv": 1792.00,
        "hist": [(38, 2470.0, "正常"), (42, 2730.0, "正常"), (92, 5980.0, "异常-双11脉冲"), (40, 2600.0, "正常")],
        "ads": [("TT_CM_Feeding_Video", "TikTok Ads", 220.00), ("TT_CM_Toy_Live", "TikTok Ads", 140.00)],
    },
    {
        "rec_id": "HR-025", "inc_id": "INC-BF-009", "slot_type": "故障窗口",
        "channel": "TikTok Shop US", "date": "2025-12-01", "hour": "18:00-19:00",
        "uv": 6120, "actual_orders": 34, "actual_gmv": 2176.00,
        "hist": [(44, 2860.0, "正常"), (46, 2990.0, "正常"), (45, 2925.0, "正常"), (45, 2925.0, "正常")],
        "ads": [("TT_CM_Feeding_Video", "TikTok Ads", 240.00), ("TT_CM_Toy_Live", "TikTok Ads", 144.00)],
    },
    {
        "rec_id": "HR-026", "inc_id": "INC-BF-009", "slot_type": "恢复后观测(+1h)",
        "channel": "TikTok Shop US", "date": "2025-12-01", "hour": "19:00-20:00",
        "uv": 6400, "actual_orders": 102, "actual_gmv": 6732.00,
        "hist": [(42, 2730.0, "正常"), (44, 2860.0, "正常"), (43, 2795.0, "正常"), (43, 2795.0, "正常")],
        "ads": [("TT_CM_Feeding_Video", "TikTok Ads", 250.00)],
    },
]


# ============ 4. 客诉工单原始池（附件04，52张：37张归因有效事件 + 15张噪声/非技术/剔除事件） ============
CS_TICKETS = [
    # --- INC-BF-001 (Shopify, 2025-11-24 14:20 ~ +24h = 2025-11-25 15:50): 4张, comp=$40.00 ---
    ("CS-1101", "2025-11-24 14:42", "Shopify独立站", "VIP", "页面加载超时", "BB-1000", "结账前商品页颜色SKU选择器一直转圈无法点击购买", 2, 10.00, "发放$10无门槛券"),
    ("CS-1102", "2025-11-24 15:18", "Shopify独立站", "普通", "页面加载超时", "CS-200", "安全座椅详情页图片加载失败，加购按钮无响应", 2, 10.00, "安抚并补发$10券"),
    ("CS-1103", "2025-11-24 15:46", "Shopify独立站", "VIP", "页面加载超时", "BB-1000", "从Google广告点进黑五落地页白屏超时，重新刷新才好", 3, 10.00, "VIP补偿$10"),
    ("CS-1104", "2025-11-24 19:05", "Shopify独立站", "普通", "页面加载超时", "CS-200", "下午抢购早鸟价时页面卡死错过限时赠品", 2, 10.00, "补偿$10券挽留"),

    # --- INC-BF-003 (TikTok Shop UK, 2025-11-26 19:10 ~ +24h = 2025-11-27 21:25): 5张, comp=$60.00 ---
    ("CS-1105", "2025-11-26 19:28", "TikTok Shop UK", "普通", "优惠券校验异常", "BF-150", "输入黑五满£50减£10优惠券一直提示Coupon Invalid", 2, 12.00, "手工返现$12"),
    ("CS-1106", "2025-11-26 19:55", "TikTok Shop UK", "VIP", "优惠券校验异常", "FM-02", "辅食料理机结账应用主播专享券报错无法提交", 2, 15.00, "VIP补偿$15"),
    ("CS-1107", "2025-11-26 20:14", "TikTok Shop UK", "普通", "优惠券校验异常", "BF-250", "奶瓶套装结算页折扣金额校验异常被强制取消", 2, 11.00, "退差补偿$11"),
    ("CS-1108", "2025-11-26 20:49", "TikTok Shop UK", "普通", "优惠券校验异常", "FM-02", "优惠券已领取但结账显示过期不可用", 3, 10.00, "补偿$10"),
    ("CS-1109", "2025-11-27 08:30", "TikTok Shop UK", "VIP", "优惠券校验异常", "BF-150", "昨晚20点用券下单失败，要求补发等价优惠差额", 2, 12.00, "补差$12"),

    # --- INC-BF-005 (Shopify, 2025-11-28 15:15 ~ +24h = 2025-11-29 17:45): 11张, comp=$330.00 ---
    ("CS-1110", "2025-11-28 15:24", "Shopify独立站", "VIP", "支付失败", "BB-1000", "Stripe信用卡3DS验证页直接报504网关超时", 1, 35.00, "VIP高优挽留$35"),
    ("CS-1111", "2025-11-28 15:39", "Shopify独立站", "普通", "结账报错", "BB-1100", "购物车刚加好的双人婴儿车刷新后突然清空报错", 1, 30.00, "补偿$30"),
    ("CS-1112", "2025-11-28 16:05", "Shopify独立站", "VIP", "支付失败", "CS-200", "PayPal授权扣款成功但网站提示Session Expired未生成订单", 1, 40.00, "加急核对退款+补偿$40"),
    ("CS-1113", "2025-11-28 16:18", "Shopify独立站", "普通", "结账报错", "MB-300", "结账点Place Order提示500 Internal Server Error", 2, 25.00, "补偿$25"),
    ("CS-1114", "2025-11-28 16:33", "Shopify独立站", "VIP", "支付失败", "BB-1000", "连续三次输入卡号3DS均熔断报错，怀疑重复扣款", 1, 35.00, "财务核账+补偿$35"),
    ("CS-1115", "2025-11-28 16:50", "Shopify独立站", "普通", "结账报错", "CS-200", "登录态反复掉线，购物车商品丢失", 2, 25.00, "补偿$25"),
    ("CS-1116", "2025-11-28 17:08", "Shopify独立站", "VIP", "支付失败", "BB-1100", "黑五闪购结账支付卡死错过早鸟赠品", 2, 35.00, "补寄赠品+现金券$35"),
    ("CS-1117", "2025-11-28 17:26", "Shopify独立站", "普通", "结账报错", "MB-300", "结账页无法拉起Apple Pay与Stripe输入框", 2, 25.00, "补偿$25"),
    ("CS-1118", "2025-11-28 19:40", "Shopify独立站", "VIP", "支付失败", "BB-1000", "下午4点扣款未生成订单号，咨询是否重下单", 2, 30.00, "核实退款+补偿$30"),
    ("CS-1119", "2025-11-29 02:15", "Shopify独立站", "普通", "结账报错", "CS-200", "黑五故障期间重复扣款待退回，体验极差", 1, 25.00, "加急退款+补偿$25"),
    ("CS-1120", "2025-11-29 11:20", "Shopify独立站", "VIP", "支付失败", "BB-1100", "黑五下午支付失败后发现库存变少，投诉系统稳定性", 2, 25.00, "VIP关怀补偿$25"),

    # --- INC-BF-007 (TikTok Shop US, 2025-11-28 21:30 ~ +24h = 2025-11-29 23:15): 5张, comp=$60.00 ---
    ("CS-1121", "2025-11-28 21:44", "TikTok Shop US", "普通", "加购限流报错", "NB-DB01", "达人直播间抢纸尿裤一直提示系统繁忙请稍后再试", 2, 12.00, "直播补偿券$12"),
    ("CS-1122", "2025-11-28 22:07", "TikTok Shop US", "VIP", "加购限流报错", "NB-Pull", "小黄车点击加购反复弹Too Many Requests报错", 2, 15.00, "VIP补偿$15"),
    ("CS-1123", "2025-11-28 22:29", "TikTok Shop US", "普通", "加购限流报错", "FW-80", "湿巾组合装在直播间无法加入购物车", 2, 11.00, "补偿$11"),
    ("CS-1124", "2025-11-28 22:55", "TikTok Shop US", "普通", "加购限流报错", "NB-DB01", "加购失败导致没抢到直播间前500名赠品", 2, 10.00, "补偿$10"),
    ("CS-1125", "2025-11-29 09:10", "TikTok Shop US", "VIP", "加购限流报错", "NB-Pull", "昨晚直播限流报错错过闪购价，要求补差", 3, 12.00, "补差价$12"),

    # --- INC-BF-008 (Amazon US, 2025-11-29 13:00 ~ +24h = 2025-11-30 16:20): 8张, comp=$174.00 ---
    ("CS-1126", "2025-11-29 13:45", "Amazon US", "VIP", "库存超卖取消", "BB-1000", "下单显示有货付款后20分钟被系统取消提示无货", 1, 25.00, "Amazon礼品卡补偿$25"),
    ("CS-1127", "2025-11-29 14:15", "Amazon US", "普通", "库存超卖取消", "CS-200", "安全座椅刚提交订单即收到超卖取消邮件", 1, 20.00, "补偿$20"),
    ("CS-1128", "2025-11-29 14:52", "Amazon US", "VIP", "库存超卖取消", "CM-90", "床垫下单扣款后库存同步失败取消，错过黑五折扣", 2, 24.00, "补偿$24"),
    ("CS-1129", "2025-11-29 15:20", "Amazon US", "普通", "库存超卖取消", "BB-1000", "页面一会儿显示有货一会儿无货，最终订单被撤单", 2, 20.00, "补偿$20"),
    ("CS-1130", "2025-11-29 15:58", "Amazon US", "VIP", "库存超卖取消", "CS-200", "同一单买了2件安全座椅被系统拆单取消1件", 2, 25.00, "VIP补偿$25"),
    ("CS-1131", "2025-11-29 19:30", "Amazon US", "普通", "库存超卖取消", "CM-90", "下午下单被超卖取消，现已恢复库存但价格涨回原价", 2, 20.00, "补差价礼品卡$20"),
    ("CS-1132", "2025-11-30 03:40", "Amazon US", "VIP", "库存超卖取消", "BB-1000", "黑五返场期婴儿车超卖取消导致买不到圣诞礼物", 1, 22.00, "补偿$22"),
    ("CS-1133", "2025-11-30 11:05", "Amazon US", "普通", "库存超卖取消", "CS-200", "库存同步异常引发取消，申请人工恢复折扣购入", 2, 18.00, "发放$18优惠补偿"),

    # --- INC-BF-009 (TikTok Shop US, 2025-12-01 17:10 ~ +24h = 2025-12-02 18:50): 4张, comp=$60.00 ---
    ("CS-1134", "2025-12-01 17:28", "TikTok Shop US", "VIP", "结账报错", "FM-02", "网一辅食机结账卡在计算州税界面提示Timeout", 2, 15.00, "补偿$15"),
    ("CS-1135", "2025-12-01 17:55", "TikTok Shop US", "普通", "结账报错", "BS-4P", "床品四件套点击付款提示Tax Calculation Failed", 2, 15.00, "补偿$15"),
    ("CS-1136", "2025-12-01 18:22", "TikTok Shop US", "普通", "结账报错", "TK-100", "早教积木结账税费算不出来无法完成下单", 2, 15.00, "补偿$15"),
    ("CS-1137", "2025-12-02 04:10", "TikTok Shop US", "VIP", "结账报错", "FM-02", "网一下午结账税费报错错过限时秒杀", 3, 15.00, "补发网一券$15"),

    # --- 噪声/剔除工单 15张（不归入有效技术事件：4张关联非技术误操作INC-BF-004 + 2张演练/窗外 + 9张常规非技术客诉） ---
    ("CS-1138", "2025-11-27 16:40", "Amazon US", "普通", "促销规则咨询", "NB-DB01", "询问为何叠加两个折扣码被系统提示失效", 3, 0.00, "对应INC-BF-004非技术运营误配"),
    ("CS-1139", "2025-11-27 17:12", "Amazon US", "VIP", "促销规则咨询", "FW-80", "质疑四折再八折叠加活动为何突然取消", 2, 15.00, "对应INC-BF-004非技术运营误配"),
    ("CS-1140", "2025-11-27 18:05", "Amazon US", "普通", "促销规则咨询", "NB-DB01", "优惠券叠加下单被运营主动拦截取消", 2, 10.00, "对应INC-BF-004非技术运营误配"),
    ("CS-1141", "2025-11-28 08:20", "Amazon US", "普通", "促销规则咨询", "FW-80", "咨询昨日误配置折扣码是否补发", 3, 0.00, "对应INC-BF-004非技术运营误配"),
    ("CS-1142", "2025-11-26 02:18", "Shopify独立站", "普通", "页面加载超时", "BB-1000", "内部测试账号触发混沌演练拨测告警工单（误同步至客服池）", 5, 0.00, "对应INC-BF-002混沌演练测试单"),
    ("CS-1143", "2025-11-24 11:30", "Shopify独立站", "普通", "支付失败", "CS-200", "银行卡余额不足被发卡行拒绝支付（事件开始前非故障时段）", 4, 0.00, "非故障窗口个人卡片问题"),
    ("CS-1144", "2025-11-24 20:10", "Amazon US", "普通", "物流派送慢", "NB-DB01", "UPS感恩节周派送比预计晚1天", 4, 0.00, "常规物流咨询"),
    ("CS-1145", "2025-11-25 14:30", "TikTok Shop US", "VIP", "尺码与规格咨询", "CM-90", "咨询婴儿床垫尺寸是否适配标准美标Crib", 5, 0.00, "常规售前咨询"),
    ("CS-1146", "2025-11-26 11:20", "Shopify独立站", "普通", "常规退换货", "BS-4P", "买家买错花色申请7天无理由换货", 4, 0.00, "常规售后"),
    ("CS-1147", "2025-11-27 21:00", "TikTok Shop UK", "普通", "物流派送慢", "FW-80", "Royal Mail本地投递追踪未更新", 4, 0.00, "常规物流咨询"),
    ("CS-1148", "2025-11-29 09:45", "Shopify独立站", "普通", "常规退换货", "TK-100", "收货发现外盒轻微压痕申请部分退款", 4, 10.00, "常规包装问题非技术事件"),
    ("CS-1149", "2025-11-30 13:15", "TikTok Shop US", "VIP", "开票与订单修改", "BB-1000", "下单后申请修改收货地址", 5, 0.00, "常规改址"),
    ("CS-1150", "2025-11-30 18:40", "Amazon US", "普通", "常规退换货", "BF-250", "奶瓶容量买小了申请退货重拍", 4, 0.00, "常规售后"),
    ("CS-1151", "2025-12-01 10:10", "TikTok Shop UK", "普通", "物流派送慢", "BF-150", "清关停留2天咨询物流进度", 4, 0.00, "常规物流咨询"),
    ("CS-1152", "2025-12-01 21:40", "Shopify独立站", "VIP", "尺码与规格咨询", "MB-300", "咨询新生儿提篮是否适配BB-1000车架", 5, 0.00, "常规售前咨询"),
]


# ============ 5. 计算引擎（逐事件范围判定 -> 逐格计算 -> 客诉归因 -> 归类定级） ============
def parse_dt(s):
    return datetime.strptime(s, "%Y-%m-%d %H:%M")


def parse_hour_bounds(date_str, hour_str):
    h1, h2 = [int(x.split(":")[0]) for x in hour_str.split("-")]
    base = datetime.strptime(date_str, "%Y-%m-%d")
    return base + timedelta(hours=h1), base + timedelta(hours=h2)


def overlap_minutes(a1, a2, b1, b2):
    lo = max(a1, b1)
    hi = min(a2, b2)
    return max(0, int((hi - lo).total_seconds() // 60))


# 5.1 R-02 范围判定
SCOPE_RES = []
VALID_INCS = {}
for inc in INCIDENTS_RAW:
    if inc["nature"] == "混沌演练":
        decision, excl_type, rule_ref = "剔除", "演练剔除", "R-02① 计划内混沌/压测演练不纳入生产事件损失"
    elif inc["parent_id"]:
        decision, excl_type, rule_ref = "剔除", "重复子事件剔除", f"R-02② 重复关联子事件（归口主事件 {inc['parent_id']}）"
    elif "非技术归责" in inc["tech_attr"]:
        decision, excl_type, rule_ref = "剔除", "非技术归责剔除", "R-02③ 非我方技术责任（运营折扣误配，系统按规则执行）"
    else:
        decision, excl_type, rule_ref = "纳入核算", "—", "R-01/R-02 有效生产技术事件"
        VALID_INCS[inc["id"]] = inc
    SCOPE_RES.append({**inc, "decision": decision, "excl_type": excl_type, "rule_ref": rule_ref})


# 5.2 R-03 & R-04 逐格清洗基线与损失核算（17个有效故障格 + 6个恢复后+1h观测格）
GRID_ROWS = []
REBOUND_ROWS = []
for hr in HOURLY_RAW:
    inc = next(x for x in INCIDENTS_RAW if x["id"] == hr["inc_id"])
    wd = WEEKDAYS_CN[datetime.strptime(hr["date"], "%Y-%m-%d").weekday()]
    clean_hist = [(o, g) for o, g, st in hr["hist"] if st == "正常"]
    dirty_cnt = len(hr["hist"]) - len(clean_hist)
    mean_orders = sum(x[0] for x in clean_hist) / len(clean_hist)
    mean_gmv = sum(x[1] for x in clean_hist) / len(clean_hist)
    factor = get_bfcm_factor(hr["date"], hr["channel"])
    base_orders = r2(mean_orders * factor)
    base_gmv = r2(mean_gmv * factor)
    ad_spend = rsum2(a[2] for a in hr["ads"])

    if hr["slot_type"] == "故障窗口" and hr["inc_id"] in VALID_INCS:
        s_dt, e_dt = parse_dt(inc["start"]), parse_dt(inc["end"])
        g1, g2 = parse_hour_bounds(hr["date"], hr["hour"])
        mins = overlap_minutes(s_dt, e_dt, g1, g2)
        assert mins > 0, f"zero overlap on {hr['rec_id']}"
        hours_f = r2(mins / 60.0)
        lost_orders = max(0.0, r2(base_orders - hr["actual_orders"]))
        lost_gmv = max(0.0, r2(base_gmv - hr["actual_gmv"]))
        waste_coef = FAULT_MODES[inc["fault_mode"]][0]
        ad_waste = r2(ad_spend * (mins / 60.0) * waste_coef)
        is_zero_boundary = (lost_orders == 0.0 and lost_gmv == 0.0)
        GRID_ROWS.append({
            "rec_id": hr["rec_id"], "inc_id": hr["inc_id"], "channel": hr["channel"],
            "date": hr["date"], "weekday": wd, "hour": hr["hour"],
            "affected_min": mins, "affected_h": hours_f,
            "clean_n": len(clean_hist), "dirty_n": dirty_cnt,
            "hist_mean_orders": r2(mean_orders), "hist_mean_gmv": r2(mean_gmv),
            "factor": factor, "base_orders": base_orders, "base_gmv": base_gmv,
            "uv": hr["uv"], "actual_orders": hr["actual_orders"], "actual_gmv": hr["actual_gmv"],
            "lost_orders": lost_orders, "lost_gmv": lost_gmv,
            "ad_spend": ad_spend, "waste_coef": waste_coef, "ad_waste": ad_waste,
            "boundary_flag": "零损失边界格(实绩≥基线)" if is_zero_boundary else "正常亏损格",
        })
    elif hr["slot_type"] == "恢复后观测(+1h)" and hr["inc_id"] in VALID_INCS:
        rebound_orders = max(0.0, r2(hr["actual_orders"] - base_orders))
        rebound_gmv = max(0.0, r2(hr["actual_gmv"] - base_gmv))
        REBOUND_ROWS.append({
            "rec_id": hr["rec_id"], "inc_id": hr["inc_id"], "channel": hr["channel"],
            "date": hr["date"], "weekday": wd, "hour": hr["hour"],
            "base_orders": base_orders, "actual_orders": hr["actual_orders"],
            "base_gmv": base_gmv, "actual_gmv": hr["actual_gmv"],
            "rebound_orders": rebound_orders, "rebound_gmv": rebound_gmv,
            "note": "存在恢复后+1h需求回补（按R-08仅单独披露，不冲减故障格损失）" if rebound_gmv > 0 else "恢复后平缓回稳",
        })


# 5.3 R-05 客诉工单归因
CS_MAPPED = []
CS_REJECTED = []
for t in CS_TICKETS:
    tid_cs, ctime_s, ch, tier, cat, sku, desc, csat, comp, memo = t
    ctime = parse_dt(ctime_s)
    matched_inc = None
    if cat in TECH_TICKET_CATS:
        for inc_id, inc in VALID_INCS.items():
            if inc["channel"] == ch:
                s_dt = parse_dt(inc["start"])
                e_dt_lag = parse_dt(inc["end"]) + timedelta(hours=24)
                if s_dt <= ctime <= e_dt_lag:
                    matched_inc = inc_id
                    break
    row = {
        "cs_id": tid_cs, "ctime": ctime_s, "channel": ch, "tier": tier, "cat": cat,
        "sku": sku, "desc": desc, "csat": csat, "comp_usd": comp, "memo": memo,
        "matched_inc": matched_inc or "—",
    }
    if matched_inc:
        CS_MAPPED.append(row)
    else:
        reason = "非技术故障分类" if cat not in TECH_TICKET_CATS else "不在有效生产事件[开始,结束+24h]窗口内"
        row["reject_reason"] = reason
        CS_REJECTED.append(row)

routine_csat = round(sum(x["csat"] for x in CS_REJECTED if "INC-BF-004" not in x["memo"] and "INC-BF-002" not in x["memo"]) /
                     len([x for x in CS_REJECTED if "INC-BF-004" not in x["memo"] and "INC-BF-002" not in x["memo"]]), 2)


# 5.4 R-06 & R-07 事件汇总与影响类型归类
INC_SUMMARY = []
for inc_id, inc in VALID_INCS.items():
    gs = [g for g in GRID_ROWS if g["inc_id"] == inc_id]
    cs = [c for c in CS_MAPPED if c["matched_inc"] == inc_id]
    mins = sum(g["affected_min"] for g in gs)
    hours_f = r2(mins / 60.0)
    lost_orders = rsum2(g["lost_orders"] for g in gs)
    lost_gmv = rsum2(g["lost_gmv"] for g in gs)
    ad_waste = rsum2(g["ad_waste"] for g in gs)
    cs_cnt = len(cs)
    cs_vip = sum(1 for c in cs if c["tier"] == "VIP")
    cs_comp = rsum2(c["comp_usd"] for c in cs)
    avg_csat = round(sum(c["csat"] for c in cs) / cs_cnt, 2) if cs_cnt else 0.0
    cash_loss = rsum2([ad_waste, cs_comp])
    total_impact = rsum2([lost_gmv, ad_waste, cs_comp])
    waste_coef = FAULT_MODES[inc["fault_mode"]][0]

    # R-06 固定优先级归类
    if waste_coef == 0.0:
        imp_type = "履约与库存异常型"
    elif lost_gmv >= 8000.0 and ad_waste >= 800.0 and cs_cnt >= 6:
        imp_type = "多维复合型"
    elif total_impact > 0 and (ad_waste / total_impact) >= 0.15:
        imp_type = "投放转化损耗型"
    else:
        imp_type = "交易阻断型"

    # R-07 影响定级
    if total_impact >= 15000.0:
        sev = "S1-重大影响"
    elif total_impact >= 5000.0:
        sev = "S2-高影响"
    else:
        sev = "S3-中低影响"

    INC_SUMMARY.append({
        "inc_id": inc_id, "title": inc["title"], "channel": inc["channel"],
        "fault_mode": inc["fault_mode"], "imp_type": imp_type, "sev": sev,
        "grid_cnt": len(gs), "affected_min": mins, "affected_h": hours_f,
        "lost_orders": lost_orders,
        "lost_gmv_usd": lost_gmv, "lost_gmv_cny": to_cny(lost_gmv),
        "ad_waste_usd": ad_waste, "ad_waste_cny": to_cny(ad_waste),
        "cs_cnt": cs_cnt, "cs_vip": cs_vip, "avg_csat": avg_csat,
        "cs_comp_usd": cs_comp, "cs_comp_cny": to_cny(cs_comp),
        "cash_loss_usd": cash_loss, "cash_loss_cny": to_cny(cash_loss),
        "total_impact_usd": total_impact, "total_impact_cny": to_cny(total_impact),
        "ad_waste_share": round(ad_waste / total_impact * 100, 2),
        "gmv_loss_share": round(lost_gmv / total_impact * 100, 2),
    })


# 5.5 全局合计、分渠道汇总、分类型汇总
TOT_MIN = sum(x["affected_min"] for x in INC_SUMMARY)
TOT_H = r2(TOT_MIN / 60.0)
TOT_ORDERS = rsum2(x["lost_orders"] for x in INC_SUMMARY)
TOT_GMV_USD = rsum2(x["lost_gmv_usd"] for x in INC_SUMMARY)
TOT_GMV_CNY = to_cny(TOT_GMV_USD)
TOT_AD_USD = rsum2(x["ad_waste_usd"] for x in INC_SUMMARY)
TOT_AD_CNY = to_cny(TOT_AD_USD)
TOT_CS_CNT = sum(x["cs_cnt"] for x in INC_SUMMARY)
TOT_CS_VIP = sum(x["cs_vip"] for x in INC_SUMMARY)
TOT_CS_COMP_USD = rsum2(x["cs_comp_usd"] for x in INC_SUMMARY)
TOT_CS_COMP_CNY = to_cny(TOT_CS_COMP_USD)
TOT_CASH_USD = rsum2(x["cash_loss_usd"] for x in INC_SUMMARY)
TOT_CASH_CNY = to_cny(TOT_CASH_USD)
TOT_IMP_USD = rsum2(x["total_impact_usd"] for x in INC_SUMMARY)
TOT_IMP_CNY = to_cny(TOT_IMP_USD)
TOT_CSAT = round(sum(c["csat"] for c in CS_MAPPED) / len(CS_MAPPED), 2)
TOT_REBOUND_ORDERS = rsum2(x["rebound_orders"] for x in REBOUND_ROWS)
TOT_REBOUND_GMV_USD = rsum2(x["rebound_gmv"] for x in REBOUND_ROWS)
TOT_REBOUND_GMV_CNY = to_cny(TOT_REBOUND_GMV_USD)

# 校验分项CNY加总与汇总CNY完全一致（无尾差）
assert rsum2(x["lost_gmv_cny"] for x in INC_SUMMARY) == TOT_GMV_CNY
assert rsum2(x["ad_waste_cny"] for x in INC_SUMMARY) == TOT_AD_CNY
assert rsum2(x["cs_comp_cny"] for x in INC_SUMMARY) == TOT_CS_COMP_CNY
assert rsum2(x["total_impact_cny"] for x in INC_SUMMARY) == TOT_IMP_CNY

CH_AGG = []
for ch in ["Shopify独立站", "TikTok Shop US", "Amazon US", "TikTok Shop UK"]:
    rows = [x for x in INC_SUMMARY if x["channel"] == ch]
    m_sum = sum(x["affected_min"] for x in rows)
    gmv_u = rsum2(x["lost_gmv_usd"] for x in rows)
    ad_u = rsum2(x["ad_waste_usd"] for x in rows)
    comp_u = rsum2(x["cs_comp_usd"] for x in rows)
    tot_u = rsum2(x["total_impact_usd"] for x in rows)
    CH_AGG.append({
        "channel": ch, "inc_cnt": len(rows), "affected_min": m_sum, "affected_h": r2(m_sum / 60.0),
        "lost_orders": rsum2(x["lost_orders"] for x in rows),
        "lost_gmv_usd": gmv_u, "lost_gmv_cny": to_cny(gmv_u),
        "ad_waste_usd": ad_u, "ad_waste_cny": to_cny(ad_u),
        "cs_cnt": sum(x["cs_cnt"] for x in rows), "cs_comp_usd": comp_u,
        "total_impact_usd": tot_u, "total_impact_cny": to_cny(tot_u),
        "share_pct": round(tot_u / TOT_IMP_USD * 100, 1),
    })

TYPE_AGG = []
for tp in ["多维复合型", "投放转化损耗型", "交易阻断型", "履约与库存异常型"]:
    rows = [x for x in INC_SUMMARY if x["imp_type"] == tp]
    m_sum = sum(x["affected_min"] for x in rows)
    gmv_u = rsum2(x["lost_gmv_usd"] for x in rows)
    ad_u = rsum2(x["ad_waste_usd"] for x in rows)
    comp_u = rsum2(x["cs_comp_usd"] for x in rows)
    tot_u = rsum2(x["total_impact_usd"] for x in rows)
    TYPE_AGG.append({
        "imp_type": tp, "inc_cnt": len(rows),
        "inc_ids": "、".join(x["inc_id"] for x in rows),
        "affected_min": m_sum, "affected_h": r2(m_sum / 60.0),
        "lost_orders": rsum2(x["lost_orders"] for x in rows),
        "lost_gmv_usd": gmv_u, "ad_waste_usd": ad_u, "cs_cnt": sum(x["cs_cnt"] for x in rows),
        "cs_comp_usd": comp_u, "total_impact_usd": tot_u, "total_impact_cny": to_cny(tot_u),
        "share_pct": round(tot_u / TOT_IMP_USD * 100, 1),
    })


# ============ 6. Excel 样式工具 ============
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
NOTE_FONT = Font(size=9, color="595959", italic=True)
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
TOT_FILL = PatternFill("solid", fgColor="EEF3FA")
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP = Alignment(wrap_text=True, vertical="top")


def put_table(ws, start_row, headers, data, fmts=None, widths=None, bold_last=False):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=start_row, column=j, value=h)
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.border = THIN
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for i, row in enumerate(data):
        is_last = bold_last and (i == len(data) - 1)
        for j, v in enumerate(row, 1):
            c = ws.cell(row=start_row + 1 + i, column=j, value=v)
            c.border = THIN
            c.alignment = WRAP
            if fmts and j in fmts:
                c.number_format = fmts[j]
            if is_last:
                c.font = Font(bold=True)
                c.fill = TOT_FILL
    if widths:
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(data)


def title(ws, row, text):
    ws.cell(row=row, column=1, value=text).font = TITLE_FONT
    return row + 1


def note(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = WRAP
    return row + 1


# ============ 7. 生成 5 份输入附件 ============
# --- 附件01_事件影响核算口径与基线规则.xlsx ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = title(ws, 1, "附件01 · 2025黑五网一技术事件影响核算口径与基线规则")
r = note(ws, r + 1, "适用品牌：棉朵BloomBaby 海外电商核心渠道（Shopify独立站 / TikTok Shop US / TikTok Shop UK / Amazon US）。")
r = note(ws, r, f"核算周期：2025-11-24 00:00 ~ 2025-12-01 23:59（统一核算时区 UTC）；评估基准时间：{EVAL_TIME}。")
r = note(ws, r, "币种口径：主口径为美元 USD，同步按基准汇率 USD/CNY = 7.10 折合人民币校验（四舍五入至分位）。")
r = note(ws, r, "本附件为事件范围判定、历史样本清洗、大促基线计算、逐格损失核算、客诉归因及影响分类的唯一权威规则来源。")
ws.column_dimensions["A"].width = 115

ws2 = wb.create_sheet("规则明细")
RULES_ROWS = [
    ["R-01", "受理范围与币种基准", "受理2025-11-24~12-01期间4大海外核心渠道9起事件台账；所有起止时间及小时格明细均已统一对齐UTC整点小时格；主口径USD，按USD/CNY=7.10折合人民币校验（保留2位小数）。", "全量9起事件"],
    ["R-02", "核算范围判定与剔除", "正式影响核算前须严格剔除3类非有效生产故障：①演练测试（事件性质=混沌演练或标记为演练测试）；②重复/衍生子事件（关联主事件ID非空且时段与主事件重合，损失归口主事件防双计）；③非技术归责事件（技术归责判定为非技术归责，如运营误配折扣、纯外部规则执行无技术缺陷）。", "事件受理筛选"],
    ["R-03", "干净基线构建（同周日同小时）", "针对每个受影响(渠道, 日期, 小时格)，读取附件03中前4周同星期同小时样本（W-4~W-1），剔除样本清洗状态≠'正常'的污染行（如异常-双11脉冲、异常-历史故障、异常-爬虫流量），计算干净历史订单均值与干净历史GMV均值，再乘以本表Sheet3《渠道与大促系数表》对应日期段系数，得到格内干净基线订单数与干净基线GMV（保留2位小数）。", "有效事件17个时间格及+1h观测格"],
    ["R-04", "逐格受影响时长与损失公式", "格内受影响分钟数=事件[开始,恢复]与小时格[H:00,H+1:00]交集分钟数（1~60min），受影响小时=round(分钟/60,2)；格内损失订单=max(0, round(干净基线订单-实绩订单,2))；格内损失GMV=max(0, round(干净基线GMV-实绩GMV,2))；格内广告空耗损失=round(格内分活动广告消耗合计 × (受影响分钟/60) × 广告浪费系数, 2)，浪费系数取自Sheet4。", "逐格核算"],
    ["R-05", "客诉归因与三层经济口径", "附件04客诉池须同时满足3条件方归因至对应有效事件：①渠道一致；②问题分类∈{支付失败,结账报错,页面加载超时,优惠券校验异常,库存超卖取消,加购限流报错}；③创建时间落入该事件[开始时间, 恢复时间+24h]窗口内。经济影响分三层披露：营收侧=损失GMV；直接现金损耗=广告空耗损失+客诉赔付支出；综合业务影响总额=损失GMV+广告空耗损失+客诉赔付支出。", "客诉与汇总口径"],
    ["R-06", "影响类型归类规则", "按固定优先级唯一判定：①广告浪费系数=0.00 → 履约与库存异常型；②否则若损失GMV≥$8,000且广告空耗≥$800且关联客诉≥6单 → 多维复合型；③否则若广告空耗/综合影响总额≥15.0% → 投放转化损耗型；④其余 → 交易阻断型。", "有效事件归类"],
    ["R-07", "影响定级参考阈值", "按单事件综合影响总额（USD）分档：≥$15,000 → S1-重大影响；$5,000~$14,999.99 → S2-高影响；<$5,000 → S3-中低影响。", "复盘定级"],
    ["R-08", "边界与恢复回补披露", "①若故障小时格实绩≥基线，损失订单与损失GMV记0，保留受影响时长与广告空耗，标注零损失边界格；②恢复后+1h观测格若实绩>基线，计为潜在需求回补参考单独披露，严禁冲减原故障小时损失。", "边界与回补"],
]
put_table(ws2, 1, ["规则编号", "规则名称", "规则口径与公式定义", "适用范围"], RULES_ROWS, widths=[9, 22, 92, 22])

ws3 = wb.create_sheet("渠道与大促系数表")
r3 = title(ws3, 1, "海外核心渠道参数与黑五网一大促基线放大系数（R-03引用）")
FACTOR_ROWS = []
PERIODS = [
    ("2025-11-24 ~ 2025-11-26", "黑五预热期", "2025-11-24"),
    ("2025-11-27", "感恩节前夜", "2025-11-27"),
    ("2025-11-28 ~ 2025-11-29", "黑五峰值期", "2025-11-28"),
    ("2025-11-30", "周末过渡日", "2025-11-30"),
    ("2025-12-01 ~ 2025-12-02", "网一峰值日", "2025-12-01"),
]
for ch_name, ch_meta in CHANNELS.items():
    for d_range, p_name, sample_d in PERIODS:
        FACTOR_ROWS.append([ch_name, ch_meta["tz"], ch_meta["currency"], "7.10", d_range, p_name, get_bfcm_factor(sample_d, ch_name), ch_meta["note"]])
put_table(ws3, 3, ["渠道", "站点本地时区", "结算币种", "USD/CNY汇率", "适用日期段(UTC)", "大促阶段", "大促放大系数", "渠道业务说明"],
          FACTOR_ROWS, fmts={7: "0.00"}, widths=[16, 14, 10, 12, 24, 14, 14, 34])

ws4 = wb.create_sheet("故障模式与影响类型映射")
r4 = title(ws4, 1, "故障模式广告浪费系数（R-04）与影响类型判定规则（R-06）")
FM_ROWS = [[k, v[0], v[1]] for k, v in FAULT_MODES.items()]
end_r = put_table(ws4, 3, ["故障模式", "广告浪费系数", "业务阻断机理说明"], FM_ROWS, fmts={2: "0.00"}, widths=[26, 14, 68])
ws4.cell(row=end_r + 2, column=1, value="R-06 影响类型判定决策树（按优先级1→4顺序执行）").font = SECT_FONT
IMP_RULES = [
    ["1", "履约与库存异常型", "广告浪费系数 == 0.00", "后台库存/履约链路同步异常，前台广告承接正常但引发超卖撤单与高密度客诉"],
    ["2", "多维复合型", "损失GMV ≥ $8,000 且 广告空耗 ≥ $800 且 关联客诉 ≥ 6单", "高客单或核心节点全站阻断，同步冲击营收、投放效率与客服承压"],
    ["3", "投放转化损耗型", "广告空耗 / 综合影响总额 ≥ 15.0%", "落地页慢加载或直播加购限流导致高额付费投放空耗，营销ROI严重恶化"],
    ["4", "交易阻断型", "不满足1~3项的其他生产技术故障", "支付/算税/用券链路阻断直接截断成交，损失以GMV丢失为主导"],
]
put_table(ws4, end_r + 3, ["优先级", "影响类型", "定量判定条件", "特征说明"], IMP_RULES, widths=[8, 20, 44, 52])
wb.save(os.path.join(ATT, "附件01_事件影响核算口径与基线规则.xlsx"))

# --- 附件02_黑五网一技术事件台账.xlsx ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = title(ws, 1, "附件02 · 2025黑五网一跨境渠道技术事件原始受理台账（共9起）")
r = note(ws, r + 1, "时间口径：开始时间与恢复时间均已按值班监控系统标准化为 UTC（格式 YYYY-MM-DD HH:MM）。")
r = note(ws, r, "受理提醒：本台账为全量原始接报清单，包含演练测试、重复衍生告警与非技术归责事件，须严格依附件01 R-02完成范围筛选后再做损失汇总。")
ws.column_dimensions["A"].width = 110

ws2 = wb.create_sheet("事件台账")
INC_ROWS = [
    [x["id"], x["title"], x["channel"], x["skus"], x["start"], x["end"],
     x["fault_mode"], x["nature"], x["parent_id"] or "—", x["tech_attr"], x["root_summary"], x["reporter"]]
    for x in INCIDENTS_RAW
]
put_table(ws2, 1, ["事件ID", "事件标题", "发生渠道", "涉及SKU族", "开始时间(UTC)", "恢复时间(UTC)",
                   "故障模式", "事件性质", "关联主事件ID", "技术归责判定", "根因简述", "上报人"],
          INC_ROWS, widths=[12, 34, 16, 26, 17, 17, 22, 12, 14, 22, 54, 18])
wb.save(os.path.join(ATT, "附件02_黑五网一技术事件台账.xlsx"))

# --- 附件03_分渠道分小时基线与实绩明细.xlsx ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = title(ws, 1, "附件03 · 分渠道分小时流量销售实绩与历史同周日同小时样本")
r = note(ws, r + 1, "Sheet2《当期分小时实绩》记录2025黑五网一期间各事件故障小时格、已剔除事件格及恢复后+1h观测格的实绩UV、订单数与GMV（USD）。")
r = note(ws, r, "Sheet3《历史同周日同小时样本》提供对应时间格前4周（W-4~W-1）同星期同小时原始观测值。须先过滤样本清洗状态='正常'行求均值，再乘以附件01大促系数。")
ws.column_dimensions["A"].width = 115

ws2 = wb.create_sheet("当期分小时实绩")
ACT_ROWS = []
for hr in HOURLY_RAW:
    wd = WEEKDAYS_CN[datetime.strptime(hr["date"], "%Y-%m-%d").weekday()]
    ACT_ROWS.append([hr["rec_id"], hr["inc_id"], hr["slot_type"], hr["channel"], hr["date"], wd,
                     hr["hour"], hr["uv"], hr["actual_orders"], hr["actual_gmv"]])
put_table(ws2, 1, ["记录ID", "关联事件ID", "时段类型", "渠道", "日期(UTC)", "星期", "小时格(UTC)",
                   "实绩UV", "实绩订单数", "实绩GMV_USD"],
          ACT_ROWS, fmts={8: "#,##0", 9: "#,##0", 10: "#,##0.00"},
          widths=[10, 12, 16, 16, 12, 7, 13, 10, 11, 13])

ws3 = wb.create_sheet("历史同周日同小时样本")
HIST_ROWS = []
for hr in HOURLY_RAW:
    dt_obj = datetime.strptime(hr["date"], "%Y-%m-%d")
    wd = WEEKDAYS_CN[dt_obj.weekday()]
    for idx, (ho, hg, st) in enumerate(hr["hist"]):
        w_offset = 4 - idx
        h_date = (dt_obj - timedelta(days=7 * w_offset)).strftime("%Y-%m-%d")
        HIST_ROWS.append([hr["rec_id"], hr["inc_id"], hr["channel"], hr["date"], wd, hr["hour"],
                          f"W-{w_offset}", h_date, ho, hg, st])
put_table(ws3, 1, ["记录ID", "关联事件ID", "渠道", "目标日期(UTC)", "星期", "小时格(UTC)",
                   "历史参考周", "历史日期", "历史订单数", "历史GMV_USD", "样本清洗状态"],
          HIST_ROWS, fmts={9: "#,##0", 10: "#,##0.00"},
          widths=[10, 12, 16, 14, 7, 13, 10, 12, 11, 13, 18])
wb.save(os.path.join(ATT, "附件03_分渠道分小时基线与实绩明细.xlsx"))

# --- 附件04_广告投放与客诉工单明细.xlsx ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = title(ws, 1, "附件04 · 黑五网一分小时广告投放消耗与客诉工单明细")
r = note(ws, r + 1, "Sheet2《分小时广告投放消耗》按广告活动列示每小时消耗（USD），同渠道同时段多活动须先加总再依附件01 R-04乘以(受影响分钟/60)×广告浪费系数。")
r = note(ws, r, "Sheet3《黑五网一客诉工单明细》包含大促期间共52张海外客诉工单（含技术故障关联单、非技术误配关联单及常规售后咨询），须严格按R-05三条件归因筛选。")
ws.column_dimensions["A"].width = 115

ws2 = wb.create_sheet("分小时广告投放消耗")
AD_ROWS = []
ad_seq = 1
for hr in HOURLY_RAW:
    for camp, plat, sp in hr["ads"]:
        AD_ROWS.append([f"AD-{ad_seq:03d}", hr["rec_id"], hr["inc_id"], hr["channel"],
                        hr["date"], hr["hour"], plat, camp, sp])
        ad_seq += 1
put_table(ws2, 1, ["投放记录ID", "关联时段ID", "关联事件ID", "渠道", "日期(UTC)", "小时格(UTC)",
                   "广告平台", "广告活动名称", "小时广告消耗_USD"],
          AD_ROWS, fmts={9: "#,##0.00"}, widths=[12, 12, 12, 16, 12, 13, 13, 28, 16])

ws3 = wb.create_sheet("黑五网一客诉工单明细")
CS_RAW_ROWS = [[t[0], t[1], t[2], t[3], t[4], t[5], t[6], t[7], t[8], t[9]] for t in CS_TICKETS]
put_table(ws3, 1, ["工单ID", "创建时间(UTC)", "渠道", "客户等级", "问题分类", "涉及SKU",
                   "工单描述", "CSAT评分(1-5)", "赔付金额_USD", "客服处理备注"],
          CS_RAW_ROWS, fmts={8: "0", 9: "#,##0.00"},
          widths=[10, 17, 16, 9, 15, 10, 48, 13, 13, 28])
wb.save(os.path.join(ATT, "附件04_广告投放与客诉工单明细.xlsx"))

# --- 附件05_任务单与验收标准.xlsx ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "任务单"
r = title(ws, 1, "附件05 · 黑五网一跨境渠道技术事件影响分析任务单与验收标准")
TASK_INFO = [
    ("任务背景", "2025年黑五网一（2025-11-24 ~ 12-01）期间，棉朵BloomBaby 海外电商四大核心渠道（Shopify独立站、TikTok Shop US、TikTok Shop UK、Amazon US）共接报9起事件。大促复盘会要求技术运营团队在评估基准时间 2025-12-02 10:00 UTC 前，按统一口径完成影响核算与复盘报告输出。"),
    ("核心目标", "①依R-02完成9起事件范围判定并剔除演练/重复/非技术归责事件；②依R-03清洗W-4~W-1历史同周日同小时样本并乘以大促系数构建干净基线；③依R-04逐格计算受影响时长、损失订单、损失GMV及广告空耗损失；④依R-05完成客诉触点归因与USD/CNY(7.10)双币校验；⑤依R-06/R-07归类影响类型与定级，并依R-08披露零损失边界与恢复后+1h回补参考；⑥交付《黑五网一跨境渠道技术事件影响分析报告.xlsx》。"),
    ("输入附件", "附件01_事件影响核算口径与基线规则.xlsx；附件02_黑五网一技术事件台账.xlsx；附件03_分渠道分小时基线与实绩明细.xlsx；附件04_广告投放与客诉工单明细.xlsx；附件05_任务单与验收标准.xlsx。"),
    ("交付物结构", f"{REPORT_NAME}，必须包含6个Sheet：①事件范围判定表；②逐格基线与损失明细；③事件影响汇总与归类；④分渠道与分类型汇总；⑤客诉触点归因与回补观测；⑥汇总指标与改进建议。"),
    ("数值与格式约束", "所有金额以USD为主口径，核心汇总与事件/渠道/类型总表同步按 USD/CNY=7.10 折合人民币校验；百分比均须标明分母；恢复后+1h回补不得冲减原故障格损失；全部指标须可从附件01~04独立复算。"),
]
rr = 3
for k, v in TASK_INFO:
    ws.cell(row=rr, column=1, value=k).font = SECT_FONT
    c = ws.cell(row=rr, column=2, value=v)
    c.alignment = WRAP
    ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=6)
    rr += 1
ws.column_dimensions["A"].width = 16
for col in "BCDEF":
    ws.column_dimensions[col].width = 24

ws2 = wb.create_sheet("验收标准")
ACC_ROWS = [
    ["AC-01", "核算范围判定完整", "9起台账全量受理；准确剔除INC-BF-002(演练)、INC-BF-004(非技术归责)、INC-BF-006(重复归口INC-BF-005)，保留6起有效事件"],
    ["AC-02", "历史样本清洗与基线准确", "17个受影响小时格均剔除异常-双11脉冲/历史故障/爬虫流量后求均值，并乘以对应日期段大促系数"],
    ["AC-03", "逐格时长与三项核心损失", "准确计算17格受影响分钟/小时、损失订单、损失GMV及分活动加总后的广告空耗；零损失边界格(INC-BF-007 23:00)正确保留时长与广告空耗且损失记0"],
    ["AC-04", "客诉触点三条件归因", "从52张客诉中严格按渠道+技术问题分类+[开始,恢复+24h]匹配有效工单，剔除INC-BF-004/002及常规噪声单"],
    ["AC-05", "影响类型归类与定级", "按R-06优先级准确归类为4大影响类型，按R-07完成S1/S2/S3影响定级"],
    ["AC-06", "双币口径与分母规范", "USD主口径全部同步折算CNY（7.10）；各渠道及类型占比标明分母"],
    ["AC-07", "边界与回补独立披露", "恢复后+1h回补观测单独列示且不冲减原故障格损失"],
    ["AC-08", "交付物可审计性", "6个Sheet齐全，明细加总与汇总一致，改进建议映射至具体影响类型与故障模式"],
]
put_table(ws2, 1, ["编号", "验收项", "验收标准"], ACC_ROWS, widths=[8, 22, 92])

ws3 = wb.create_sheet("交付物Sheet规范")
SCHEMA_ROWS = [
    ["1. 事件范围判定表", "事件ID, 事件标题, 发生渠道, 事件性质, 技术归责判定, 关联主事件ID, 范围裁定(纳入核算/剔除), 剔除类别, 规则依据"],
    ["2. 逐格基线与损失明细", "时段ID, 事件ID, 渠道, 日期, 星期, 小时格, 受影响分钟, 受影响小时, 干净样本数, 剔除样本数, 历史干净订单均值, 历史干净GMV均值, 大促系数, 干净基线订单, 干净基线GMV, 实绩订单, 实绩GMV, 损失订单, 损失GMV_USD, 小时广告消耗_USD, 广告浪费系数, 广告空耗_USD, 边界标记"],
    ["3. 事件影响汇总与归类", "事件ID, 渠道, 故障模式, 影响类型(R-06), 影响定级(R-07), 覆盖时间格数, 受影响分钟, 受影响小时, 损失订单数, 损失GMV_USD, 损失GMV_CNY, 广告空耗_USD, 广告空耗_CNY, 关联客诉数, 平均CSAT, 客诉赔付_USD, 直接现金损耗_USD, 综合影响总额_USD, 综合影响总额_CNY"],
    ["4. 分渠道与分类型汇总", "表A分渠道汇总 + 表B分影响类型汇总（均含事件数、时长、损失订单、损失GMV、广告空耗、客诉数、综合影响USD/CNY及占比）"],
    ["5. 客诉触点归因与回补观测", "表A有效技术事件归因客诉明细（含排除统计） + 表B恢复后+1h需求回补观测（单独披露不冲减）"],
    ["6. 汇总指标与改进建议", "全量核心KPI对照表（USD+CNY 7.10） + 分影响类型/故障模式复盘整改建议"],
]
put_table(ws3, 1, ["Sheet名称", "核心字段与内容规范"], SCHEMA_ROWS, widths=[28, 96])
wb.save(os.path.join(ATT, "附件05_任务单与验收标准.xlsx"))
print("attachments written:", sorted(os.listdir(ATT)))


# ============ 8. 生成交付物：《黑五网一跨境渠道技术事件影响分析报告.xlsx》 ============
wb = openpyxl.Workbook()

# Sheet 1: 事件范围判定表
ws = wb.active
ws.title = "事件范围判定表"
r = title(ws, 1, "2025黑五网一技术事件受理与核算范围判定表（9起受理 → 6起纳入核算 / 3起剔除）")
r = note(ws, r + 1, "判定依据：附件01 R-01/R-02；严格剔除演练测试、重复衍生子事件、非技术归责事件。")
S1_HDR = ["事件ID", "事件标题", "发生渠道", "开始时间(UTC)", "恢复时间(UTC)", "事件性质", "关联主事件ID", "技术归责判定", "范围裁定", "剔除类别", "判定依据说明"]
S1_DATA = [
    [x["id"], x["title"], x["channel"], x["start"], x["end"], x["nature"], x["parent_id"] or "—",
     x["tech_attr"], x["decision"], x["excl_type"], x["rule_ref"]]
    for x in SCOPE_RES
]
put_table(ws, 3, S1_HDR, S1_DATA, widths=[12, 34, 16, 17, 17, 12, 13, 22, 11, 16, 44])

# Sheet 2: 逐格基线与损失明细
ws = wb.create_sheet("逐格基线与损失明细")
r = title(ws, 1, f"逐格清洗基线与业务损失明细（有效6起事件共{len(GRID_ROWS)}个受影响小时格）")
r = note(ws, r + 1, "口径：干净基线=W-4~W-1正常样本均值×大促系数；损失=max(0, 干净基线-实绩)；广告空耗=小时广告消耗×(受影响分钟/60)×浪费系数。")
S2_HDR = ["时段ID", "事件ID", "渠道", "日期(UTC)", "星期", "小时格(UTC)", "受影响分钟", "受影响小时",
          "干净样本数", "剔除样本数", "历史干净订单均值", "历史干净GMV均值_USD", "大促系数",
          "干净基线订单", "干净基线GMV_USD", "实绩订单", "实绩GMV_USD", "损失订单", "损失GMV_USD",
          "小时广告消耗_USD", "广告浪费系数", "广告空耗_USD", "边界标记"]
S2_DATA = [
    [g["rec_id"], g["inc_id"], g["channel"], g["date"], g["weekday"], g["hour"], g["affected_min"], g["affected_h"],
     g["clean_n"], g["dirty_n"], g["hist_mean_orders"], g["hist_mean_gmv"], g["factor"],
     g["base_orders"], g["base_gmv"], g["actual_orders"], g["actual_gmv"], g["lost_orders"], g["lost_gmv"],
     g["ad_spend"], g["waste_coef"], g["ad_waste"], g["boundary_flag"]]
    for g in GRID_ROWS
]
S2_DATA.append([
    "合计", f"{len(VALID_INCS)}起", "4渠道", "—", "—", f"{len(GRID_ROWS)}格",
    TOT_MIN, TOT_H, sum(g["clean_n"] for g in GRID_ROWS), sum(g["dirty_n"] for g in GRID_ROWS),
    "—", "—", "—",
    rsum2(g["base_orders"] for g in GRID_ROWS), rsum2(g["base_gmv"] for g in GRID_ROWS),
    sum(g["actual_orders"] for g in GRID_ROWS), rsum2(g["actual_gmv"] for g in GRID_ROWS),
    TOT_ORDERS, TOT_GMV_USD, rsum2(g["ad_spend"] for g in GRID_ROWS), "—", TOT_AD_USD,
    f"含{sum(1 for g in GRID_ROWS if g['boundary_flag'].startswith('零损失'))}个零损失边界格",
])
put_table(ws, 3, S2_HDR, S2_DATA,
          fmts={8: "0.00", 11: "0.00", 12: "#,##0.00", 13: "0.00", 14: "0.00", 15: "#,##0.00",
                17: "#,##0.00", 18: "0.00", 19: "#,##0.00", 20: "#,##0.00", 21: "0.00", 22: "#,##0.00"},
          widths=[10, 12, 16, 12, 7, 13, 11, 11, 10, 10, 14, 16, 9, 12, 15, 10, 13, 10, 13, 14, 12, 13, 22],
          bold_last=True)

# Sheet 3: 事件影响汇总与归类
ws = wb.create_sheet("事件影响汇总与归类")
r = title(ws, 1, "有效生产技术事件影响量化与类型归类总表（USD主口径 + USD/CNY=7.10校验）")
r = note(ws, r + 1, "直接现金损耗=广告空耗+客诉赔付；综合影响总额=损失GMV+广告空耗+客诉赔付；影响类型按R-06固定优先级判定。")
S3_HDR = ["事件ID", "发生渠道", "故障模式", "影响类型(R-06)", "影响定级(R-07)", "时间格数", "受影响分钟", "受影响小时",
          "损失订单数", "损失GMV_USD", "损失GMV_CNY", "广告空耗_USD", "广告空耗_CNY",
          "关联客诉数", "客诉平均CSAT", "客诉赔付_USD", "直接现金损耗_USD", "综合影响总额_USD", "综合影响总额_CNY"]
S3_DATA = [
    [x["inc_id"], x["channel"], x["fault_mode"], x["imp_type"], x["sev"], x["grid_cnt"], x["affected_min"], x["affected_h"],
     x["lost_orders"], x["lost_gmv_usd"], x["lost_gmv_cny"], x["ad_waste_usd"], x["ad_waste_cny"],
     x["cs_cnt"], x["avg_csat"], x["cs_comp_usd"], x["cash_loss_usd"], x["total_impact_usd"], x["total_impact_cny"]]
    for x in INC_SUMMARY
]
S3_DATA.append([
    "合计", "4渠道", "6起有效事件", "4大影响类型", "S1×1/S2×3/S3×2",
    len(GRID_ROWS), TOT_MIN, TOT_H, TOT_ORDERS, TOT_GMV_USD, TOT_GMV_CNY,
    TOT_AD_USD, TOT_AD_CNY, TOT_CS_CNT, TOT_CSAT, TOT_CS_COMP_USD, TOT_CASH_USD, TOT_IMP_USD, TOT_IMP_CNY,
])
put_table(ws, 3, S3_HDR, S3_DATA,
          fmts={8: "0.00", 9: "0.00", 10: "#,##0.00", 11: "#,##0.00", 12: "#,##0.00", 13: "#,##0.00",
                15: "0.00", 16: "#,##0.00", 17: "#,##0.00", 18: "#,##0.00", 19: "#,##0.00"},
          widths=[12, 16, 22, 17, 13, 9, 10, 10, 10, 13, 14, 13, 14, 10, 11, 12, 15, 15, 16],
          bold_last=True)

# Sheet 4: 分渠道与分类型汇总
ws = wb.create_sheet("分渠道与分类型汇总")
r = title(ws, 1, "分渠道与分影响类型多维结构汇总（USD + CNY 7.10）")
ws.cell(row=3, column=1, value="表A · 分海外渠道影响汇总").font = SECT_FONT
S4A_HDR = ["渠道", "有效事件数", "受影响分钟", "受影响小时", "损失订单数", "损失GMV_USD", "损失GMV_CNY",
           "广告空耗_USD", "广告空耗_CNY", "关联客诉数", "客诉赔付_USD", "综合影响_USD", "综合影响_CNY", "占总综合影响比(分母=$72,309.00)"]
S4A_DATA = [
    [c["channel"], c["inc_cnt"], c["affected_min"], c["affected_h"], c["lost_orders"],
     c["lost_gmv_usd"], c["lost_gmv_cny"], c["ad_waste_usd"], c["ad_waste_cny"],
     c["cs_cnt"], c["cs_comp_usd"], c["total_impact_usd"], c["total_impact_cny"],
     f"{c['total_impact_usd']}/{TOT_IMP_USD}={c['share_pct']:.1f}%"]
    for c in CH_AGG
]
S4A_DATA.append([
    "合计", len(VALID_INCS), TOT_MIN, TOT_H, TOT_ORDERS, TOT_GMV_USD, TOT_GMV_CNY,
    TOT_AD_USD, TOT_AD_CNY, TOT_CS_CNT, TOT_CS_COMP_USD, TOT_IMP_USD, TOT_IMP_CNY, "100.0%",
])
end_4a = put_table(ws, 4, S4A_HDR, S4A_DATA,
                   fmts={4: "0.00", 5: "0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00",
                         9: "#,##0.00", 11: "#,##0.00", 12: "#,##0.00", 13: "#,##0.00"},
                   widths=[16, 10, 11, 11, 11, 14, 15, 13, 14, 10, 12, 14, 15, 28],
                   bold_last=True)

ws.cell(row=end_4a + 2, column=1, value="表B · 分影响类型汇总（R-06）").font = SECT_FONT
S4B_HDR = ["影响类型", "事件数", "包含事件ID", "受影响小时", "损失订单数", "损失GMV_USD",
           "广告空耗_USD", "关联客诉数", "客诉赔付_USD", "综合影响_USD", "综合影响_CNY", "占总综合影响比(分母=$72,309.00)"]
S4B_DATA = [
    [t["imp_type"], t["inc_cnt"], t["inc_ids"], t["affected_h"], t["lost_orders"],
     t["lost_gmv_usd"], t["ad_waste_usd"], t["cs_cnt"], t["cs_comp_usd"],
     t["total_impact_usd"], t["total_impact_cny"], f"{t['total_impact_usd']}/{TOT_IMP_USD}={t['share_pct']:.1f}%"]
    for t in TYPE_AGG
]
S4B_DATA.append([
    "合计", len(VALID_INCS), "6起有效事件", TOT_H, TOT_ORDERS, TOT_GMV_USD,
    TOT_AD_USD, TOT_CS_CNT, TOT_CS_COMP_USD, TOT_IMP_USD, TOT_IMP_CNY, "100.0%",
])
put_table(ws, end_4a + 3, S4B_HDR, S4B_DATA,
          fmts={4: "0.00", 5: "0.00", 6: "#,##0.00", 7: "#,##0.00", 9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00"},
          widths=[18, 9, 24, 11, 11, 14, 13, 10, 12, 14, 15, 28],
          bold_last=True)

# Sheet 5: 客诉触点归因与回补观测
ws = wb.create_sheet("客诉触点归因与回补观测")
r = title(ws, 1, f"客诉触点归因明细（52张中有效归因{len(CS_MAPPED)}张、排除{len(CS_REJECTED)}张）与恢复后+1h回补观测")
ws.cell(row=3, column=1, value=f"表A · 有效技术事件归因客诉工单（共{len(CS_MAPPED)}张，平均CSAT={TOT_CSAT} vs 常规工单={routine_csat}）").font = SECT_FONT
S5A_DATA = [
    [c["cs_id"], c["matched_inc"], c["ctime"], c["channel"], c["tier"], c["cat"], c["sku"],
     c["csat"], c["comp_usd"], c["desc"], c["memo"]]
    for c in CS_MAPPED
]
end_5a = put_table(ws, 4, ["工单ID", "归因事件ID", "创建时间(UTC)", "渠道", "客户等级", "问题分类", "涉及SKU",
                           "CSAT", "赔付金额_USD", "工单描述", "处理备注"],
                   S5A_DATA, fmts={9: "#,##0.00"},
                   widths=[10, 12, 17, 16, 9, 14, 10, 7, 12, 42, 24])

ws.cell(row=end_5a + 2, column=1, value="表B · 恢复后+1h需求回补观测参考（按R-08仅单独披露，严禁冲减原故障格损失）").font = SECT_FONT
S5B_DATA = [
    [x["rec_id"], x["inc_id"], x["channel"], x["date"], x["hour"], x["base_orders"], x["actual_orders"],
     x["base_gmv"], x["actual_gmv"], x["rebound_orders"], x["rebound_gmv"], x["note"]]
    for x in REBOUND_ROWS
]
S5B_DATA.append([
    "合计", "6起观测", "—", "—", "6格", rsum2(x["base_orders"] for x in REBOUND_ROWS),
    sum(x["actual_orders"] for x in REBOUND_ROWS), rsum2(x["base_gmv"] for x in REBOUND_ROWS),
    rsum2(x["actual_gmv"] for x in REBOUND_ROWS), TOT_REBOUND_ORDERS, TOT_REBOUND_GMV_USD,
    f"潜在回补GMV折合人民币 ¥{TOT_REBOUND_GMV_CNY:,.2f}（不冲减毛损失）",
])
put_table(ws, end_5a + 3, ["时段ID", "事件ID", "渠道", "日期(UTC)", "小时格(UTC)", "干净基线订单", "实绩订单",
                           "干净基线GMV_USD", "实绩GMV_USD", "观测回补订单", "观测回补GMV_USD", "披露口径说明"],
          S5B_DATA, fmts={6: "0.00", 8: "#,##0.00", 9: "#,##0.00", 10: "0.00", 11: "#,##0.00"},
          widths=[10, 12, 16, 12, 13, 12, 10, 15, 14, 12, 15, 42], bold_last=True)

# Sheet 6: 汇总指标与改进建议
ws = wb.create_sheet("汇总指标与改进建议")
r = title(ws, 1, "2025黑五网一海外渠道技术事件影响核心指标与改进建议")
KPI_ROWS = [
    ["原始受理事件总数", "9 起", "剔除3起（演练INC-BF-002、非技术归责INC-BF-004、重复子事件INC-BF-006），有效纳入6起"],
    ["有效受影响时间格与时长", f"{len(GRID_ROWS)} 格 / {TOT_MIN} 分钟（{TOT_H:.2f} 小时）", "含1个零损失边界格（INC-BF-007 23:00-24:00，时长与广告空耗照计）"],
    ["损失订单数合计", f"{TOT_ORDERS:,.2f} 单（约 {round(TOT_ORDERS)} 单）", "Σ max(0, 格内干净基线订单 - 格内实绩订单)"],
    ["损失GMV合计（营收侧）", f"${TOT_GMV_USD:,.2f}（折合 ¥{TOT_GMV_CNY:,.2f}）", "主口径USD，按USD/CNY=7.10校验"],
    ["广告空耗损失合计（费用侧）", f"${TOT_AD_USD:,.2f}（折合 ¥{TOT_AD_CNY:,.2f}）", "Σ(格内分活动广告消耗×受影响时长占比×浪费系数)"],
    ["关联客诉触点与赔付支出", f"{TOT_CS_CNT} 单（含VIP {TOT_CS_VIP} 单）/ 赔付 ${TOT_CS_COMP_USD:,.2f}（¥{TOT_CS_COMP_CNY:,.2f}）", f"技术关联单平均CSAT {TOT_CSAT}（较常规单 {routine_csat} 下降 {round(routine_csat - TOT_CSAT, 2)} 分）"],
    ["直接现金损耗合计", f"${TOT_CASH_USD:,.2f}（折合 ¥{TOT_CASH_CNY:,.2f}）", "广告空耗损失 + 客诉赔付支出"],
    ["综合业务影响总额", f"${TOT_IMP_USD:,.2f}（折合 ¥{TOT_IMP_CNY:,.2f}）", "损失GMV + 广告空耗损失 + 客诉赔付支出（USD/CNY=7.10完全一致）"],
    ["第一受损渠道 / 最大单体事件", f"Shopify独立站 ${CH_AGG[0]['total_impact_usd']:,.2f}（占比{CH_AGG[0]['share_pct']}%）/ INC-BF-005 ${INC_SUMMARY[2]['total_impact_usd']:,.2f}", "分母=$72,309.00；INC-BF-005占总影响55.0%"],
    ["恢复后+1h回补观测（单独披露）", f"回补订单 {TOT_REBOUND_ORDERS:.2f} 单 / 潜在回补GMV ${TOT_REBOUND_GMV_USD:,.2f}（¥{TOT_REBOUND_GMV_CNY:,.2f}）", "按R-08不冲减原故障格毛损失"],
]
end_6a = put_table(ws, 3, ["核心指标", "核算结果（USD / CNY 7.10）", "口径与结构说明"], KPI_ROWS, widths=[28, 44, 60])

ws.cell(row=end_6a + 2, column=1, value="分影响类型技术与运营改进建议").font = SECT_FONT
REM_ROWS = [
    ["多维复合型（INC-BF-005）", "Redis会话集群隔离+Stripe/PayPal多活容灾降级；大促前强制压测支付回调线程池及3DS超时熔断阈值", "SRE团队+支付网关组（2025-12-15前完成）"],
    ["投放转化损耗型（INC-BF-001/007）", "建立『故障即停投』广告Webhook自动联动（CDN首屏RT>3s或直播加购限流>5%自动暂停Meta/TikTok高消耗计划）；网关限流改为基于并发预测的弹性自动扩容", "技术运营+海外投放组（2025-12-20前上线）"],
    ["交易阻断型（INC-BF-003/009）", "促销券与州税计算微服务推行本地多级缓存预热及兜底降级规则，禁止黑五/网一前24h无评审变更TTL配置", "交易中台团队（2025-12-18前完成）"],
    ["履约与库存异常型（INC-BF-008）", "Amazon FBA库存Webhook消费组增加死信隔离通道与5分钟积压告警，启用安全库存缓冲阀值防超卖撤单", "供应链WMS/OMS组（2025-12-22前完成）"],
]
put_table(ws, end_6a + 3, ["影响类型与对应事件", "针对性技术与投放联动整改措施", "责任团队与期限"], REM_ROWS, widths=[28, 72, 34])
wb.save(os.path.join(DEL, REPORT_NAME))
print("deliverable written:", os.listdir(DEL))


# ============ 9. 输出 stats.json ============
stats = {
    "scenario": {
        "brand": "棉朵BloomBaby",
        "period": "2025-11-24 ~ 2025-12-01",
        "eval_time": EVAL_TIME,
        "timezone": "UTC",
        "currency_primary": "USD",
        "usd_cny_rate": 7.10,
        "channels": list(CHANNELS.keys()),
    },
    "scope": {
        "raw_count": len(INCIDENTS_RAW),
        "excluded_count": len(INCIDENTS_RAW) - len(VALID_INCS),
        "valid_count": len(VALID_INCS),
        "excluded_items": [
            {"id": x["id"], "excl_type": x["excl_type"], "channel": x["channel"], "reason": x["rule_ref"]}
            for x in SCOPE_RES if x["decision"] == "剔除"
        ],
        "valid_ids": list(VALID_INCS.keys()),
    },
    "grids": {
        "valid_grid_count": len(GRID_ROWS),
        "zero_loss_boundary_grids": [g["rec_id"] + "(" + g["inc_id"] + " " + g["hour"] + ")" for g in GRID_ROWS if g["boundary_flag"].startswith("零损失")],
        "total_clean_hist_samples": sum(g["clean_n"] for g in GRID_ROWS),
        "total_dirty_hist_dropped": sum(g["dirty_n"] for g in GRID_ROWS),
    },
    "totals": {
        "affected_min": TOT_MIN,
        "affected_hours": TOT_H,
        "lost_orders": TOT_ORDERS,
        "lost_gmv_usd": TOT_GMV_USD,
        "lost_gmv_cny": TOT_GMV_CNY,
        "ad_waste_usd": TOT_AD_USD,
        "ad_waste_cny": TOT_AD_CNY,
        "cs_tickets_valid": TOT_CS_CNT,
        "cs_tickets_vip": TOT_CS_VIP,
        "cs_tickets_pool_total": len(CS_TICKETS),
        "cs_tickets_excluded": len(CS_REJECTED),
        "cs_comp_usd": TOT_CS_COMP_USD,
        "cs_comp_cny": TOT_CS_COMP_CNY,
        "cash_loss_usd": TOT_CASH_USD,
        "cash_loss_cny": TOT_CASH_CNY,
        "total_impact_usd": TOT_IMP_USD,
        "total_impact_cny": TOT_IMP_CNY,
        "avg_csat_tech": TOT_CSAT,
        "avg_csat_routine": routine_csat,
        "csat_drop": round(routine_csat - TOT_CSAT, 2),
        "rebound_orders_obs": TOT_REBOUND_ORDERS,
        "rebound_gmv_usd_obs": TOT_REBOUND_GMV_USD,
        "rebound_gmv_cny_obs": TOT_REBOUND_GMV_CNY,
    },
    "incidents": INC_SUMMARY,
    "by_channel": CH_AGG,
    "by_impact_type": TYPE_AGG,
    "grid_details": GRID_ROWS,
    "rebound_obs": REBOUND_ROWS,
}
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
print("stats written:", os.path.join(TMP, "stats.json"))


# ============ 10. 独立从5份附件xlsx回读重算并断言校验（证明零隐藏参数） ============
def verify_from_attachments():
    wb1 = openpyxl.load_workbook(os.path.join(ATT, "附件01_事件影响核算口径与基线规则.xlsx"), data_only=True)
    wb2 = openpyxl.load_workbook(os.path.join(ATT, "附件02_黑五网一技术事件台账.xlsx"), data_only=True)
    wb3 = openpyxl.load_workbook(os.path.join(ATT, "附件03_分渠道分小时基线与实绩明细.xlsx"), data_only=True)
    wb4 = openpyxl.load_workbook(os.path.join(ATT, "附件04_广告投放与客诉工单明细.xlsx"), data_only=True)

    # 读取系数与浪费系数
    factors = {}
    for row in wb1["渠道与大促系数表"].iter_rows(min_row=4, values_only=True):
        if row[0]:
            factors[(row[0], row[4])] = float(row[6])
    wastes = {}
    for row in wb1["故障模式与影响类型映射"].iter_rows(min_row=4, values_only=True):
        if row[0] and isinstance(row[1], (int, float)):
            wastes[row[0]] = float(row[1])

    # 筛选有效事件
    valid_map = {}
    raw_cnt = 0
    for row in wb2["事件台账"].iter_rows(min_row=2, values_only=True):
        if not row[0]:
            continue
        raw_cnt += 1
        inc_id, _, ch, _, st, ed, fm, nat, pid, tattr, _, _ = row
        if nat != "混沌演练" and pid == "—" and "非技术归责" not in tattr:
            valid_map[inc_id] = (ch, st, ed, fm)
    assert raw_cnt == 9 and len(valid_map) == 6

    # 汇总广告
    ad_map = {}
    for row in wb4["分小时广告投放消耗"].iter_rows(min_row=2, values_only=True):
        if row[0]:
            ad_map[row[1]] = rsum2([ad_map.get(row[1], 0.0), float(row[8])])

    # 汇总历史样本
    hist_map = {}
    for row in wb3["历史同周日同小时样本"].iter_rows(min_row=2, values_only=True):
        if row[0] and row[10] == "正常":
            hist_map.setdefault(row[0], []).append((float(row[8]), float(row[9])))

    def lookup_factor(ch, d):
        for (c, dr), f in factors.items():
            if c == ch:
                if "~" in dr:
                    a, b = [x.strip() for x in dr.split("~")]
                    if a <= d <= b:
                        return f
                elif dr == d:
                    return f
        raise KeyError((ch, d))

    chk_min, chk_orders, chk_gmv, chk_ad = 0, Decimal("0"), Decimal("0"), Decimal("0")
    for row in wb3["当期分小时实绩"].iter_rows(min_row=2, values_only=True):
        if not row[0]:
            continue
        rec_id, inc_id, slot_type, ch, d, _, hstr, _, act_o, act_g = row
        if slot_type == "故障窗口" and inc_id in valid_map:
            _, st_s, ed_s, fm = valid_map[inc_id]
            mins = overlap_minutes(parse_dt(st_s), parse_dt(ed_s), *parse_hour_bounds(d, hstr))
            hs = hist_map[rec_id]
            fac = lookup_factor(ch, d)
            bo = Decimal(str(r2(sum(x[0] for x in hs) / len(hs) * fac)))
            bg = Decimal(str(r2(sum(x[1] for x in hs) / len(hs) * fac)))
            lo = max(Decimal("0.00"), bo - Decimal(str(act_o)))
            lg = max(Decimal("0.00"), bg - Decimal(str(act_g)))
            aw = Decimal(str(r2(ad_map.get(rec_id, 0.0) * (mins / 60.0) * wastes[fm])))
            chk_min += mins
            chk_orders += lo
            chk_gmv += lg
            chk_ad += aw

    # 汇总客诉
    chk_cs_cnt, chk_comp = 0, Decimal("0")
    for row in wb4["黑五网一客诉工单明细"].iter_rows(min_row=2, values_only=True):
        if not row[0]:
            continue
        _, ct_s, ch, _, cat, _, _, _, comp_u, _ = row
        if cat in TECH_TICKET_CATS:
            ct = parse_dt(ct_s)
            for inc_id, (ich, st_s, ed_s, _) in valid_map.items():
                if ich == ch and parse_dt(st_s) <= ct <= parse_dt(ed_s) + timedelta(hours=24):
                    chk_cs_cnt += 1
                    chk_comp += Decimal(str(comp_u))
                    break

    assert chk_min == TOT_MIN
    assert float(chk_orders) == TOT_ORDERS
    assert float(chk_gmv) == TOT_GMV_USD
    assert float(chk_ad) == TOT_AD_USD
    assert chk_cs_cnt == TOT_CS_CNT
    assert float(chk_comp) == TOT_CS_COMP_USD
    print("SELF-RECOMPUTE FROM 5 ATTACHMENTS PASSED 100%:",
          f"min={chk_min}({TOT_H}h) orders={TOT_ORDERS} gmv=${TOT_GMV_USD:,.2f}(¥{TOT_GMV_CNY:,.2f})",
          f"ad_waste=${TOT_AD_USD:,.2f}(¥{TOT_AD_CNY:,.2f}) cs={TOT_CS_CNT}(${TOT_CS_COMP_USD:,.2f})",
          f"total_impact=${TOT_IMP_USD:,.2f}(¥{TOT_IMP_CNY:,.2f})")


verify_from_attachments()
