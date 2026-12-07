#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037477776854820 技术服务与事件响应工作流 > 执行技术应急预案（P1，meta_hit=true）
场景：棉朵BloomBaby 北美独立站(Shopify US)与欧洲站(Shopify EU)黑五前夜（2025-11-27 18:10~21:05 PST，USD主口径）
      CDN/WAF遭遇恶意爬虫+CC流量攻击叠加Redis会话鉴权集群雪崩的P1级应急预案（SEC-EDGE-02）执行核验。
差异化区隔：与T2（双12国内OMS/WMS主库死锁 DR-OMS-01，CNY口径，L1->L3技术升级）完全区隔，
      本题聚焦跨境黑五前夜边缘安全+鉴权雪崩（SEC-EDGE-02），USD主口径（EUR折算按7.80/7.10，总计附CNY 7.10参考），
      包含WAF挑战清洗、恶意ASN/IP封禁、Redis降级免鉴权静态兜底、安全/GDPR法务/PR跨线升级及PST/UTC/CET三时区SLA核验。
产出：attachments/ 5份xlsx + deliverables/ 1份多Sheet执行报告xlsx + tmp/stats.json
"""
import json
import os
import re
import sys
from datetime import datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all

BASE = os.path.join(ROOT, "answers", "7709037477776854820")
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

# ============ 0. 全局基准参数 ============
FX_USD_CNY = 7.10
FX_EUR_CNY = 7.80
FX_EUR_USD = FX_EUR_CNY / FX_USD_CNY  # 7.80 / 7.10 ≈ 1.0985915

INCIDENT_ID = "INC-2025-1127-SEC02"
PLAYBOOK_ID = "SEC-EDGE-02"
PLAYBOOK_VER = "v2.4"

def r2(x):
    return float(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))

def r1(x):
    return float(Decimal(str(x)).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))

def parse_pst(s):
    return datetime.strptime(s, "%Y-%m-%d %H:%M")

def fmt_tz(dt_pst):
    dt_utc = dt_pst + timedelta(hours=8)
    dt_cet = dt_pst + timedelta(hours=9)
    return (
        dt_pst.strftime("%Y-%m-%d %H:%M PST"),
        dt_utc.strftime("%Y-%m-%d %H:%M UTC"),
        dt_cet.strftime("%Y-%m-%d %H:%M CET"),
    )

def diff_min(t_start_str, t_end_str):
    return int((parse_pst(t_end_str) - parse_pst(t_start_str)).total_seconds() // 60)

# ============ 1. 原始5分钟监控遥测（附件01 Sheet2，2025-11-27 18:00~21:15 PST，40行） ============
# 字段: (pst_str, total_qps, bot_qps, waf_block_qps, waf_chal_pass_pct, err_5xx_pct,
#        p99_ms, redis_cpu_pct, redis_pool_pct, redis_hit_pct, auth_fail_pct, edge_fallback_pct, bw_gbps, phase)
RAW_TELEMETRY = [
    ("2025-11-27 18:00",  3180,   175,   155, 97.5,  0.16,  182, 41.0,  37.5, 96.6,  0.08,  0.0,  2.7, "正常基线"),
    ("2025-11-27 18:05",  3260,   195,   172, 97.2,  0.19,  188, 42.5,  39.0, 96.4,  0.10,  0.0,  2.8, "正常基线"),
    ("2025-11-27 18:10",  7850,  4320,  1120, 92.4,  4.85,  640, 74.0,  68.5, 86.2,  6.40,  0.0,  5.6, "异常爆发(初始误标P2)"),
    ("2025-11-27 18:15", 13600,  8500,  2180, 86.0, 14.80, 1450, 88.5,  88.0, 71.5, 19.20,  0.0,  8.9, "P1红线触发"),
    ("2025-11-27 18:20", 17400, 11900, 11200, 84.5, 22.40, 2380, 94.5,  98.0, 58.0, 28.60,  0.0, 11.4, "CC峰值爬坡"),
    ("2025-11-27 18:25", 24600, 18330, 12850, 81.2, 38.60, 4820, 98.2, 100.0, 34.5, 44.50,  0.0, 14.2, "鉴权雪崩峰值"),
    ("2025-11-27 18:30", 23900, 17750, 12600, 81.8, 36.40, 4590, 97.8, 100.0, 36.2, 42.80,  0.0, 13.8, "误扩Redis被穿透"),
    ("2025-11-27 18:35", 23200, 17120, 12520, 82.5, 34.20, 4210, 97.1,  99.5, 39.8, 39.60,  0.0, 13.5, "EU日志暴露窗口"),
    ("2025-11-27 18:40", 22400, 16480, 13400, 85.1, 29.50, 3680, 95.8,  96.0, 45.2, 34.20,  0.0, 13.1, "P1超30m跨线升级"),
    ("2025-11-27 18:45", 21500, 15720, 14810, 90.8, 18.20, 2150, 87.4,  86.5, 62.5, 21.40, 15.0, 12.6, "WAF强挑战生效"),
    ("2025-11-27 18:50", 19800, 14250, 13650, 93.4,  9.80, 1280, 76.5,  74.0, 76.0, 11.20, 58.0, 11.7, "静态兜底灰度切流"),
    ("2025-11-27 18:55", 18400, 12980, 12540, 94.8,  4.60,  760, 68.2,  61.5, 83.4,  5.30, 86.0, 10.9, "全量静态兜底运行"),
    ("2025-11-27 19:00", 16900, 11420, 11180, 95.6,  2.35,  510, 61.4,  54.0, 88.2,  2.60, 91.5, 10.1, "止血接近完成"),
    ("2025-11-27 19:05", 15200,  9850,  9690, 96.2,  1.40,  385, 56.8,  49.5, 90.8,  1.35, 93.0,  9.2, "核心链路止血达标"),
    ("2025-11-27 19:10", 13900,  8420,  8310, 96.5,  1.05,  345, 54.0,  47.0, 91.6,  0.92, 92.5,  8.4, "降级兜底观察"),
    ("2025-11-27 19:15", 12600,  7150,  7060, 96.8,  0.88,  320, 51.5,  45.5, 92.4,  0.74, 90.0,  7.7, "降级兜底观察"),
    ("2025-11-27 19:20", 11400,  5980,  5910, 97.0,  0.72,  302, 49.2,  44.0, 93.1,  0.60, 85.0,  7.0, "降级兜底观察"),
    ("2025-11-27 19:25", 10300,  4890,  4835, 97.1,  0.61,  288, 47.8,  42.8, 93.6,  0.48, 78.0,  6.4, "Redis主从扩容同步"),
    ("2025-11-27 19:30",  9450,  3950,  3910, 97.2,  0.52,  275, 46.5,  41.5, 94.0,  0.41, 70.0,  5.9, "Redis重建完成"),
    ("2025-11-27 19:35",  8700,  3180,  3150, 97.4,  0.46,  262, 45.2,  40.6, 94.4,  0.34, 60.0,  5.5, "逐步退出静态兜底"),
    ("2025-11-27 19:40",  8120,  2560,  2538, 97.5,  0.42,  254, 44.1,  39.8, 94.7,  0.29, 50.0,  5.1, "逐步退出静态兜底"),
    ("2025-11-27 19:45",  7680,  2040,  2024, 97.6,  0.39,  248, 43.4,  39.2, 95.0,  0.26, 40.0,  4.8, "逐步退出静态兜底"),
    ("2025-11-27 19:50",  7240,  1610,  1598, 97.7,  0.35,  240, 42.8,  38.6, 95.2,  0.22, 30.0,  4.5, "逐步退出静态兜底"),
    ("2025-11-27 19:55",  6920,  1280,  1271, 97.8,  0.32,  234, 42.2,  38.1, 95.4,  0.20, 22.0,  4.3, "逐步退出静态兜底"),
    ("2025-11-27 20:00",  6650,  1020,  1013, 97.9,  0.30,  229, 41.8,  37.8, 95.6,  0.18, 16.0,  4.1, "逐步退出静态兜底"),
    ("2025-11-27 20:05",  6410,   840,   834, 98.0,  0.28,  224, 41.3,  37.4, 95.8,  0.17, 12.0,  4.0, "逐步退出静态兜底"),
    ("2025-11-27 20:10",  6190,   680,   676, 98.0,  0.26,  220, 40.9,  37.0, 96.0,  0.15,  8.0,  3.8, "准备切回全量鉴权"),
    ("2025-11-27 20:15",  6020,   540,   537, 98.1,  0.25,  217, 40.5,  36.7, 96.1,  0.14,  5.0,  3.7, "准备切回全量鉴权"),
    ("2025-11-27 20:20",  5890,   430,   427, 98.1,  0.24,  214, 40.2,  36.4, 96.2,  0.13,  3.0,  3.6, "准备切回全量鉴权"),
    ("2025-11-27 20:25",  5780,   360,   358, 98.2,  0.23,  212, 39.9,  36.2, 96.3,  0.12,  1.5,  3.5, "准备切回全量鉴权"),
    ("2025-11-27 20:30",  5710,   310,   308, 98.2,  0.22,  210, 39.6,  36.0, 96.4,  0.12,  0.5,  3.5, "准备切回全量鉴权"),
    ("2025-11-27 20:35",  5640,   270,   268, 98.3,  0.22,  208, 39.5,  35.9, 96.4,  0.11,  0.0,  3.4, "解除降级切回全量鉴权"),
    ("2025-11-27 20:40",  5590,   240,   238, 98.3,  0.21,  206, 39.2,  35.7, 96.5,  0.11,  0.0,  3.4, "30m绿灯观测窗-1"),
    ("2025-11-27 20:45",  5540,   220,   218, 98.4,  0.20,  204, 39.0,  35.5, 96.6,  0.10,  0.0,  3.3, "30m绿灯观测窗-2"),
    ("2025-11-27 20:50",  5480,   210,   208, 98.4,  0.19,  202, 38.8,  35.3, 96.7,  0.10,  0.0,  3.3, "30m绿灯观测窗-3"),
    ("2025-11-27 20:55",  5420,   195,   193, 98.5,  0.18,  199, 38.6,  35.1, 96.7,  0.09,  0.0,  3.3, "30m绿灯观测窗-4"),
    ("2025-11-27 21:00",  5380,   185,   184, 98.5,  0.18,  197, 38.4,  34.9, 96.8,  0.09,  0.0,  3.2, "30m绿灯观测窗-5"),
    ("2025-11-27 21:05",  5310,   180,   179, 98.6,  0.17,  195, 38.2,  34.8, 96.8,  0.09,  0.0,  3.2, "30m绿灯观测窗-6(结案)"),
    ("2025-11-27 21:10",  5260,   175,   174, 98.6,  0.17,  194, 38.0,  34.6, 96.9,  0.09,  0.0,  3.2, "结案后常态监控"),
    ("2025-11-27 21:15",  5210,   170,   169, 98.6,  0.16,  192, 37.9,  34.5, 96.9,  0.08,  0.0,  3.1, "结案后常态监控"),
]

# ============ 2. 攻击指纹与里程碑原始日志（附件01 Sheet3） ============
MILESTONE_LOGS = [
    ("MS-01", "2025-11-27 18:06", "监控异常首现", "Prometheus/Cloudflare检测到/products/*.json与/api/auth/session爬虫QPS突增且5xx>1%", "监控自动采集"),
    ("MS-02", "2025-11-27 18:10", "首条告警触发(t0)", "AlertManager触发告警并按默认静态阈值初始自动标为P2（WAF QPS突增）", "L1告警规则"),
    ("MS-03", "2025-11-27 18:13", "服务台建单(MTTA)", "IT服务台记录员建单INC-2025-1127-SEC02并拉起应急作战群", "IT服务台记录员"),
    ("MS-04", "2025-11-27 18:15", "P1核心红线触达", "US/EU独立站5xx达14.8%(>=10%)且Redis连接池88%、CC攻击占比62.5%(>=60%)", "边缘监控系统"),
    ("MS-05", "2025-11-27 18:20", "SecOps升级条件触达", "恶意流量占比68.4%(>=50%)且WAF拦截QPS达11,200(>=10,000)", "WAF集群日志"),
    ("MS-06", "2025-11-27 18:22", "定级纠偏P2->P1并匹配预案", "SRE与技术运营专员核实5xx/Redis雪崩，将P2上调为P1并匹配SEC-EDGE-02", "SRE/技术运营专员"),
    ("MS-07", "2025-11-27 18:24", "应急协调员到位+呼叫SecOps", "应急响应协调员(IC)接管指挥，同步发起ESC-02安全应急线升级", "应急响应协调员"),
    ("MS-08", "2025-11-27 18:30", "误先扩Redis连接池", "SRE未先开WAF清洗即直接扩容Redis连接池，新连接3分钟内被恶意请求打满", "SRE工程师"),
    ("MS-09", "2025-11-27 18:34", "EU站GDPR日志暴露触达", "shop-eu节点因Redis连接报错触发Debug日志，Sentry短暂记录未脱敏X-Session-ID及EU客户IP/邮箱哈希", "Sentry告警"),
    ("MS-10", "2025-11-27 18:40", "P1满30m升级条件触达", "P1持续满30分钟，满足ESC-03技术VP与ESC-05公关/客服跨线升级触发条件", "应急作战室"),
    ("MS-11", "2025-11-27 18:42", "WAF强挑战生效+上报技术VP", "SecOps+SRE启用Cloudflare JS Challenge并封禁42个恶意ASN/1,860个IP；同步上报CTO/技术VP", "SecOps/SRE"),
    ("MS-12", "2025-11-27 18:45", "触发PR公关跨线升级", "IC向北美/欧洲PR及客服主管发送P1升级通知", "应急响应协调员"),
    ("MS-13", "2025-11-27 18:46", "触发GDPR法务跨线升级", "IC就Sentry EU日志暴露事件正式通知DPO与GDPR法务合规官", "应急响应协调员"),
    ("MS-14", "2025-11-27 18:48", "关闭Debug并清除Sentry缓存", "技术运营与SRE关闭shop-eu Debug日志开关并清除近20分钟Sentry未脱敏缓冲条目", "SRE/SecOps"),
    ("MS-15", "2025-11-27 18:52", "静态兜底+边缘缓存刷新生效", "启用Redis降级免鉴权静态商品/购物车页兜底，支付网关切换无状态JWT校验", "SRE/支付网关工程师"),
    ("MS-16", "2025-11-27 19:02", "状态页与客户公告发布", "Shopify状态页与邮件/社媒公告发布，提示部分EU/US访客重试刷新", "技术运营/PR"),
    ("MS-17", "2025-11-27 19:05", "核心结账恢复(止血完成)", "5xx降至1.4%(<2%)，US/EU结账转化恢复正常，完成MTTR-Mitigation止血", "全体应急组"),
    ("MS-18", "2025-11-27 20:35", "解除静态降级切回全量鉴权", "Redis集群主从重建稳定，切回全量会话鉴权并开启30分钟绿灯观测", "SRE工程师"),
    ("MS-19", "2025-11-27 21:05", "30分钟绿灯通过正式结案", "20:40~21:05连续6个5分钟采样全绿，宣布P1事件关闭(MTTR-Full=175m)", "应急响应协调员"),
]

ATTACK_VECTORS = [
    ("ATK-01", "恶意比价与库存爬虫", "/products/*.json, /collections/all", "shop-us & shop-eu", 8120, 42.1, "42个海外数据中心ASN (AS14061/AS16276等)", "WAF JS Challenge + ASN限流", "无PII接触，高频消耗边缘带宽与源站渲染"),
    ("ATK-02", "并发CC鉴权接口洪水", "/api/auth/session, /api/cart/token", "shop-us & shop-eu", 7890, 40.9, "1,860个轮换代理IP段 (伪造iOS/Chrome UA)", "IP段封禁 + /api/auth频率熔断", "直接打爆Redis会话连接池(100%)与CPU(98.2%)"),
    ("ATK-03", "结账令牌恶意探测", "/checkout/token, /api/pay/intent", "shop-us (主)", 2320, 12.0, "自动化Headless脚本集群", "支付网关无状态JWT兜底 + Bot评分拦截", "诱发Stripe/PayPal预检延迟飙升，需支付网关介入"),
    ("ATK-04", "EU调试日志异常泛洪", "/eu/account/login (触发Sentry)", "shop-eu", 960, 5.0, "高并发异常响应触发Debug堆栈打印", "关闭Debug日志 + 清除Sentry缓冲 + GDPR法务评估", "暴露未脱敏X-Session-ID/IP/邮箱哈希共14分钟(未外泄)"),
]

# ============ 3. 分站点业务损失与应急成本明细（附件01 Sheet4） ============
# (win_id, site, ccy, pst_range, base_orders, actual_orders, aov_orig, ad_spend_usd, invalid_ad_ratio, note)
SITE_LOSS_RAW = [
    ("L-01", "Shopify US (shop-us)", "USD", "18:10~18:25",  680,  495, 118.50, 1850.00, 0.28, "异常起坡与5xx攀升至22.4%"),
    ("L-02", "Shopify US (shop-us)", "USD", "18:25~18:45", 1040,  468, 118.50, 2600.00, 0.55, "Redis雪崩峰值(5xx最高38.6%)"),
    ("L-03", "Shopify US (shop-us)", "USD", "18:45~19:05", 1080,  890, 118.50, 1750.00, 0.22, "WAF强挑战+降级兜底生效，18:50起下调广告预算"),
    ("L-04", "Shopify US (shop-us)", "USD", "19:05~19:35", 1560, 1510, 118.50, 1900.00, 0.04, "止血后降级观察期，少量静默会话重建流失"),
    ("L-05", "Shopify US (shop-us)", "USD", "19:35~20:35", 2920, 2905, 118.50, 3400.00, 0.01, "逐步退出静态兜底，轻微长尾波动"),
    ("L-06", "Shopify US (shop-us)", "USD", "20:35~21:05", 1420, 1420, 118.50, 1650.00, 0.00, "30分钟绿灯观察窗，转化100%恢复"),
    ("L-07", "Shopify EU (shop-eu)", "EUR", "18:10~18:25",  135,   98,  96.00,  320.00, 0.26, "CET 03:10~03:25 欧洲深夜时段受影响"),
    ("L-08", "Shopify EU (shop-eu)", "EUR", "18:25~18:45",  180,   82,  96.00,  410.00, 0.54, "CET 03:25~03:45 鉴权雪崩叠加Sentry日志异常"),
    ("L-09", "Shopify EU (shop-eu)", "EUR", "18:45~19:05",  175,  144,  96.00,  290.00, 0.20, "CET 03:45~04:05 WAF挑战与边缘兜底止血"),
    ("L-10", "Shopify EU (shop-eu)", "EUR", "19:05~19:35",  240,  232,  96.00,  310.00, 0.03, "CET 04:05~04:35 降级观察期"),
    ("L-11", "Shopify EU (shop-eu)", "EUR", "19:35~20:35",  410,  407,  96.00,  520.00, 0.01, "CET 04:35~05:35 逐步退出兜底"),
    ("L-12", "Shopify EU (shop-eu)", "EUR", "20:35~21:05",  190,  190,  96.00,  250.00, 0.00, "CET 05:35~06:05 绿灯观察窗完全恢复"),
]

EXTRA_COSTS = [
    ("EC-01", "Cloudflare WAF高防清洗突发超额费", "USD", 1450.00, "按峰值14.2Gbps突发清洗流量包计费"),
    ("EC-02", "AWS Elasticache Redis应急实例扩容费", "USD", 680.00, "4组临时高配节点按量计费(4小时)"),
    ("EC-03", "Shopify Plus应急路由与加急工单支持费", "USD", 350.00, "黑五前夜紧急边缘规则加白与支撑费"),
]

# ============ 4. 应急步骤执行记录与角色签到（附件02） ============
# (step_id, step_name, expected_owner, actual_owner, plan_order, actual_order, start_pst, end_pst, step_sla_min, status, remark)
PLAYBOOK_STEPS = [
    ("STEP-01", "异常接警与事件建单建群", "IT服务台记录员", "IT服务台记录员(林默)", 1, 1, "2025-11-27 18:10", "2025-11-27 18:13", 5, "达标", "3分钟完成建单INC-2025-1127-SEC02，初始自动标签为P2"),
    ("STEP-02", "P1定级核验与预案SEC-EDGE-02匹配", "SRE工程师+技术运营专员", "SRE(张凯)+技术运营(陈薇)", 2, 2, "2025-11-27 18:13", "2025-11-27 18:22", 10, "超时纠偏", "距t0=12分钟(>10m SLA)，因L1初始自动规则误报P2延误2分钟"),
    ("STEP-03", "应急作战室提级与核心角色召集", "应急响应协调员", "应急协调员(周航)", 3, 3, "2025-11-27 18:22", "2025-11-27 18:24", 15, "部分超时", "IC于t0+14m到位，但支付网关主值班失联，备岗t0+28m才到位(>15m)"),
    ("STEP-04", "恶意流量特征识别与SecOps跨线拉齐", "安全响应工程师(SecOps)", "SecOps(陆峰)", 4, 4, "2025-11-27 18:20", "2025-11-27 18:31", 15, "达标", "18:24发起ESC-02升级，18:31到位并锁定42个ASN+1,860个CC代理IP"),
    ("STEP-05", "WAF强挑战清洗与恶意IP封禁(前置)", "SecOps+SRE", "SecOps(陆峰)+SRE(张凯)", 5, 6, "2025-11-27 18:31", "2025-11-27 18:42", 25, "顺序倒置/超时", "应先清洗后扩池，SRE于18:30先误扩Redis连接池；18:42 WAF生效(距t0 32m>25m)"),
    ("STEP-06", "Redis会话集群连接池治理与主从隔离", "SRE工程师", "SRE(张凯)", 6, 5, "2025-11-27 18:30", "2025-11-27 18:44", 35, "二次返工", "18:30未清洗先扩池3分钟内再被打满；待WAF于18:42生效后18:44方稳定"),
    ("STEP-07", "EU Sentry Debug日志暴露拦截与GDPR法务升级", "SRE+GDPR法务官", "SRE(张凯)+DPO(赵琳)", 7, 7, "2025-11-27 18:34", "2025-11-27 18:58", 30, "达标", "18:46通报法务(12m<=15m)，18:48关Debug并清缓存(14m)，18:58法务完成免外报评估"),
    ("STEP-08", "Redis降级免鉴权静态兜底与边缘缓存刷新", "SRE+支付网关工程师", "SRE(张凯)+支付备岗(韩磊)", 8, 8, "2025-11-27 18:45", "2025-11-27 18:52", 45, "达标", "距t0=42m(<=45m)；匿名浏览静态兜底+支付网关切无状态JWT校验"),
    ("STEP-09", "广告预算紧急限流止损与PR客户公告发布", "技术运营+PR公关", "技术运营(陈薇)+HQ PR(宋佳)", 9, 9, "2025-11-27 18:45", "2025-11-27 19:02", 45, "未达标", "18:50下调无效广告出价，但欧洲CET PR凌晨未接通致状态页公告19:02发出(t0+52m>45m)"),
    ("STEP-10", "核心结账与5xx止血达标确认", "全部应急小组", "IC(周航)签字确认", 10, 10, "2025-11-27 18:52", "2025-11-27 19:05", 60, "达标", "19:05 5xx降至1.4%(<2%)，US/EU结账恢复，MTTR-Mitigation=55m(<=60m)"),
    ("STEP-11", "Redis集群主从重建与渐进退出静态降级", "SRE工程师", "SRE(张凯)", 11, 11, "2025-11-27 19:15", "2025-11-27 20:35", 150, "达标", "19:30完成主从同步，19:35~20:35分梯度退出静态降级，零毛刺"),
    ("STEP-12", "30分钟绿灯稳定观测与P1正式结案", "应急协调员+技术运营", "IC(周航)+陈薇", 12, 12, "2025-11-27 20:35", "2025-11-27 21:05", 180, "达标", "20:40~21:05连续6个5分钟采样指标全绿，MTTR-Full=175m(<=180m)"),
]

# 角色签到表: (role_id, role_name, category, person, trigger_pst, arrive_pst, sla_min, duty_note)
ROLE_SIGNINS = [
    ("ROLE-01", "IT服务台记录员", "核心角色", "林默(杭州值班台)", "2025-11-27 18:10", "2025-11-27 18:13", 5, "按t0起算5分钟内建单拉群"),
    ("ROLE-02", "SRE工程师", "核心角色", "张凯(北美主值班)", "2025-11-27 18:10", "2025-11-27 18:18", 10, "负责WAF/Redis集群应急操盘"),
    ("ROLE-03", "技术运营专员", "核心角色", "陈薇(跨境运营值班)", "2025-11-27 18:10", "2025-11-27 18:22", 15, "负责P1业务定级对齐与广告预算限流"),
    ("ROLE-04", "应急响应协调员", "核心角色", "周航(IC值班总监)", "2025-11-27 18:10", "2025-11-27 18:24", 15, "负责跨线升级调度与状态页审批"),
    ("ROLE-05", "支付网关工程师", "核心角色", "韩磊(备岗接管;原主岗王涛失联)", "2025-11-27 18:10", "2025-11-27 18:38", 15, "原主岗电话未接，18:28升级备岗，延迟13分钟到位"),
    ("ROLE-06", "安全响应工程师(SecOps)", "跨线升级", "陆峰(安全应急组)", "2025-11-27 18:24", "2025-11-27 18:31", 15, "自ESC-02发起(18:24)起算，7分钟到位"),
    ("ROLE-07", "GDPR合规法务官", "跨线升级", "赵琳(欧盟DPO代表)", "2025-11-27 18:46", "2025-11-27 18:58", 30, "自ESC-04发起(18:46)起算，12分钟到位评估"),
    ("ROLE-08", "PR与品牌沟通专员", "跨线升级", "宋佳(总部PR替补;EU PR凌晨未通)", "2025-11-27 18:45", "2025-11-27 19:22", 30, "自ESC-05发起(18:45)起算，CET凌晨延误至37分钟到位"),
]

# ============ 5. SLA 12项逐项核验配置（附件03规则驱动，值由脚本实时计算） ============
# (sla_id, name, category, start_pst, end_pst, threshold_min, op, formula_desc)
SLA_SPEC = [
    ("SLA-01", "MTTD 故障发现时延", "发现与定级", "2025-11-27 18:06", "2025-11-27 18:10", 5, "<=", "首条告警触发(18:10) - 异常监控初现(18:06)"),
    ("SLA-02", "MTTA 服务台首响建单时延", "发现与定级", "2025-11-27 18:10", "2025-11-27 18:13", 5, "<=", "建单拉群(18:13) - 首条告警触发(18:10)"),
    ("SLA-03", "P1 定级确认与预案匹配时延", "发现与定级", "2025-11-27 18:10", "2025-11-27 18:22", 10, "<=", "P2->P1纠偏与SEC-EDGE-02匹配(18:22) - t0(18:10)"),
    ("SLA-04", "5大核心应急角色全员到位时延", "人员响应", "2025-11-27 18:10", "2025-11-27 18:38", 15, "<=", "核心角色最晚到位(支付网关18:38) - t0(18:10)"),
    ("SLA-05", "WAF清洗与恶意IP封禁生效时延", "处置止血", "2025-11-27 18:10", "2025-11-27 18:42", 25, "<=", "WAF JS Challenge生效(18:42) - t0(18:10)"),
    ("SLA-06", "Redis降级免鉴权静态兜底上线时延", "处置止血", "2025-11-27 18:10", "2025-11-27 18:52", 45, "<=", "边缘静态兜底+JWT降级生效(18:52) - t0(18:10)"),
    ("SLA-07", "客户公告与状态页外部通知时延", "沟通合规", "2025-11-27 18:10", "2025-11-27 19:02", 45, "<=", "Shopify状态页与客户公告发布(19:02) - t0(18:10)"),
    ("SLA-08", "GDPR日志暴露关闭与上报评估时延", "沟通合规", "2025-11-27 18:34", "2025-11-27 18:48", 15, "<=", "关闭Debug并清除Sentry缓存(18:48) - 日志暴露首现(18:34)"),
    ("SLA-09", "MTTR-Mitigation 核心交易止血恢复", "恢复目标", "2025-11-27 18:10", "2025-11-27 19:05", 60, "<=", "5xx<2%且结账恢复(19:05) - t0(18:10)"),
    ("SLA-10", "RTO 核心购物/结账服务中断时长", "恢复目标", "2025-11-27 18:15", "2025-11-27 19:05", 60, "<=", "5xx<2%恢复(19:05) - 5xx>=10%严重中断起点(18:15)"),
    ("SLA-11", "MTTR-Full 全链路完全恢复与结案", "恢复目标", "2025-11-27 18:10", "2025-11-27 21:05", 180, "<=", "30m绿灯通过正式结案(21:05) - t0(18:10)"),
    ("SLA-12", "恢复后连续绿灯观测窗时长", "恢复目标", "2025-11-27 20:35", "2025-11-27 21:05", 30, ">=", "结案(21:05) - 解除降级切回全量鉴权(20:35)，需>=30分钟"),
]

# ============ 6. 跨线升级触发矩阵（附件03，6条） ============
ESCALATIONS = [
    ("ESC-01", "L1->L2 值班技术与SRE提级", "5xx>=5% 或 初始P2上调为P1", "18:15 5xx=14.8%(>=5%)，18:16上报L2 SRE，18:22完成P2->P1纠偏",
     True, "2025-11-27 18:15", "2025-11-27 18:16", 10, "2025-11-27 18:18", 10, "条件18:15触达，18:16通报L2(1m<=10m)，SRE于18:18到位(2m<=10m)"),
    ("ESC-02", "安全应急线升级(SecOps/安全总监)", "恶意攻击占比>=50% 或 WAF拦截QPS>=10,000", "18:20 恶意占比68.4%且WAF拦截11,200 QPS",
     True, "2025-11-27 18:20", "2025-11-27 18:24", 10, "2025-11-27 18:31", 15, "4m内完成通报(<=10m)，SecOps 7m到位(<=15m)"),
    ("ESC-03", "技术指挥线升级(CTO/技术VP+支付负责人)", "P1持续>=30分钟未止血 或 核心结账异常", "18:40 距t0满30m仍处于5xx 29.5%",
     True, "2025-11-27 18:40", "2025-11-27 18:42", 10, "2025-11-27 18:45", 15, "2m内通报VP(<=10m)，VP 3m进入作战室批准降级方案"),
    ("ESC-04", "欧洲GDPR法务合规升级(DPO)", "EU站点发生未脱敏Session/IP/邮箱日志暴露", "18:34 Sentry捕获shop-eu未脱敏Debug日志",
     True, "2025-11-27 18:34", "2025-11-27 18:46", 15, "2025-11-27 18:58", 30, "12m上报法务(<=15m)，法务12m介入评估(<=30m)确认免外部72h申报"),
    ("ESC-05", "PR公关与多区客服跨线升级", "黑五窗口P1持续>=30分钟 或 投诉>=50单/15m", "18:40 距t0满30m且黑五前夜海外客诉涌入",
     True, "2025-11-27 18:40", "2025-11-27 18:45", 10, "2025-11-27 19:22", 30, "5m发起通知，但CET凌晨欧洲PR未接听由总部替补至19:22到位(37m>30m逾期)"),
    ("ESC-06", "云厂商/Shopify Plus顶格厂商支援升级", "单点边缘攻击带宽>=20Gbps 或 自有WAF规则失效", "遥测峰值带宽14.2Gbps(<20Gbps)且18:42自建WAF规则生效",
     False, "", "", 10, "", 30, "峰值14.2Gbps未达20Gbps红线且自建清洗成功，按规则正确未触发"),
]

# ============ 7. 复盘CAPA行动清单（附件04，10项：8项完整，2项不完整） ============
# (capa_id, root_cause, ptype, action, owner, due_date, accept_criteria, status_note)
CAPA_RAW = [
    ("CAPA-01", "L1告警定级失真(P2误判)", "治本",
     "改造AlertManager定级引擎，新增「大促窗+5xx>=10%+Redis CPU>=85%」自动直升P1规则，取消静态单维度降级",
     "张凯(SRE组)", "2025-12-05", "完成Rule-P1-Auto规则上线并通过3次模拟注入测试，P1识别延迟<=3分钟", "推进中"),
    ("CAPA-02", "WAF与Redis处置顺序错配", "治本",
     "修订SEC-EDGE-02预案强制门禁：未开启WAF JS Challenge前禁止自动/手动扩容Redis连接池，并增加一键联动脚本",
     "陆峰(安全应急组)", "2025-12-08", "联动脚本合入CI且通过沙箱演练，WAF+限流一键触发耗时<=60秒", "已完成"),
    ("CAPA-03", "CC流量穿透鉴权连接池", "治本",
     "对/api/auth/session与/cart/token增加边缘令牌桶限流及基于ASN信誉分的动态挑战阈值",
     "陆峰(安全应急组)", "2025-12-10", "单IP突发>30 QPS拦截率>=99.0%，正常用户挑战误伤率<=0.5%", "推进中"),
    ("CAPA-04", "Redis单点会话雪崩依赖", "治本",
     "重构匿名购物车与浏览态为无状态边缘Edge KV缓存，分离已登录用户Redis集群与匿名集群物理资源池",
     "张凯(SRE组)", "2025-12-20", "匿名流量100%不穿透主Redis，单集群故障下核心下单可用性>=99.9%", "设计评审中"),
    ("CAPA-05", "EU节点Debug日志PII暴露", "治本",
     "生产环境强制禁用Debug栈打印并对Sentry SDK接入中间件正则脱敏，屏蔽X-Session-ID/IP/Email字段",
     "赵琳(DPO)+张凯(SRE)", "2025-12-03", "全量EU/US节点CI扫描0处明文PII输出，Sentry历史敏感字段留存=0条", "已完成"),
    ("CAPA-06", "支付网关主值班单点失联", "治标",
     "建立大促期间支付网关AB角双呼机制，主值班5分钟未接自动并发呼叫备岗及技术总监",
     "韩磊(支付网关组)", "2025-12-02", "电话告警树双呼测试100%接通，角色到位时长<=10分钟", "已完成"),
    ("CAPA-07", "跨时区PR凌晨响应延迟", "治标",
     "重构北美PST/欧洲CET/中国BJT三区PR与客服接力值班表，明确大促全天候接管人及预审公告模板",
     "品牌团队（待指定）", "待定", "跨区接力排班覆盖7×24小时，重大公告发布时延<=25分钟", "缺明确责任人与ISO截止日期"),
    ("CAPA-08", "大促广告空耗未自动熔断", "治标",
     "打通Prometheus 5xx指标与Google/Meta/TikTok广告API，当站点5xx>=15%持续10分钟自动降配投放预算80%",
     "陈薇(跨境技术运营)", "2025-12-12", "熔断Webhook联调成功，异常触发后<=5分钟内完成广告预算降档", "推进中"),
    ("CAPA-09", "高并发CC边缘压测演练", "治本",
     "在圣诞大促(12-15)前组织北美与欧洲站全链路25,000 QPS混合爬虫+鉴权降级混沌演练",
     "周航(应急协调组)", "2025-12-11", "完成压测，确保系统稳定", "验收标准无量化指标"),
    ("CAPA-10", "匿名会话RPO与静态兜底优化", "治本",
     "优化Shopify Edge Worker本地IndexedDB/Cookie签名兜底，将Redis切换期间匿名购物车丢失窗口从3.5分钟压缩至<=1分钟",
     "韩磊(支付与边缘组)", "2025-12-18", "模拟Redis主从切换RPO<=1分钟，兜底期间加购成功率>=98.5%", "规划中"),
]

EVIDENCE_ITEMS = [
    ("EV-01", "Cloudflare WAF规则变更与ASN封禁快照", "SecOps(陆峰)", "已归档", "SHA256: 9f4e...a12c，含18:42生效42个ASN与1,860 IP列表"),
    ("EV-02", "Redis集群连接池监控与19:30主从重建日志", "SRE(张凯)", "已归档", "SHA256: 3b81...7d04，含18:30误扩及18:52降级切换轨迹"),
    ("EV-03", "Sentry EU节点PII清理凭证与GDPR法务评估单", "DPO(赵琳)", "已归档", "SHA256: 7c22...e918，证实14m内清除且未发生第三方外泄"),
    ("EV-04", "Shopify Plus状态页公告与US/EU恢复抽检截图", "技术运营(陈薇)", "已归档", "SHA256: 5a09...c441，含19:02公告及20:40~21:05六轮绿灯验证"),
    ("EV-05", "支付网关无状态JWT兜底切换审计日志", "支付网关(韩磊)", "已归档", "SHA256: 1d77...f830，证实0笔已支付订单丢失"),
    ("EV-06", "边缘攻击源完整PCAP采样与第三方ISP溯源回执", "SecOps(陆峰)", "待补齐", "云厂商工单#CF-88412排期导出全量PCAP，预计12-03归档"),
]

# ============ 8. 核心程序化计算 ============
# 8.1 遥测聚合
peak_total_qps = max(r[1] for r in RAW_TELEMETRY)
peak_bot_qps = max(r[2] for r in RAW_TELEMETRY)
peak_bot_share = max(round(r[2] / r[1] * 100, 1) for r in RAW_TELEMETRY)
peak_waf_block = max(r[3] for r in RAW_TELEMETRY)
peak_5xx = max(r[5] for r in RAW_TELEMETRY)
peak_p99 = max(r[6] for r in RAW_TELEMETRY)
peak_redis_cpu = max(r[7] for r in RAW_TELEMETRY)
peak_redis_pool = max(r[8] for r in RAW_TELEMETRY)
min_redis_hit = min(r[9] for r in RAW_TELEMETRY)
peak_auth_fail = max(r[10] for r in RAW_TELEMETRY)
peak_bw = max(r[12] for r in RAW_TELEMETRY)

# 绿灯观测窗: 20:40 ~ 21:05 PST 共6个5分钟采样 (覆盖解除降级后30分钟)
GREEN_WIN = [r for r in RAW_TELEMETRY if "2025-11-27 20:40" <= r[0] <= "2025-11-27 21:05"]
green_checks = []
for r in GREEN_WIN:
    ok = (r[5] < 0.5) and (r[6] < 400) and (r[9] >= 92.0) and (r[7] < 65.0)
    green_checks.append((r[0], r[5], r[6], r[9], r[7], ok))
green_pass_n = sum(1 for g in green_checks if g[5])

# 8.2 SLA 计算
SLA_RECS = []
for sid, name, cat, s_str, e_str, thr, op, fdesc in SLA_SPEC:
    actual = diff_min(s_str, e_str)
    if op == "<=":
        passed = actual <= thr
        delta = actual - thr  # >0 表示超期分钟数
    else:
        passed = actual >= thr
        delta = actual - thr
    s_pst, s_utc, s_cet = fmt_tz(parse_pst(s_str))
    e_pst, e_utc, e_cet = fmt_tz(parse_pst(e_str))
    SLA_RECS.append(dict(
        id=sid, name=name, cat=cat,
        start_pst=s_pst, start_utc=s_utc, start_cet=s_cet,
        end_pst=e_pst, end_utc=e_utc, end_cet=e_cet,
        actual_min=actual, thr_min=thr, op=op,
        passed=passed, status="达标" if passed else "未达标",
        delta_min=delta, formula=fdesc,
    ))
sla_total = len(SLA_RECS)
sla_pass = sum(1 for x in SLA_RECS if x["passed"])
sla_fail = sla_total - sla_pass
sla_fail_ids = [x["id"] for x in SLA_RECS if not x["passed"]]

# 8.3 角色到位计算
ROLE_RECS = []
for rid, rname, cat, person, trig_s, arr_s, sla_m, dnote in ROLE_SIGNINS:
    elapsed = diff_min(trig_s, arr_s)
    ontime = elapsed <= sla_m
    delay = max(0, elapsed - sla_m)
    t_pst, t_utc, t_cet = fmt_tz(parse_pst(trig_s))
    a_pst, a_utc, a_cet = fmt_tz(parse_pst(arr_s))
    ROLE_RECS.append(dict(
        id=rid, role=rname, cat=cat, person=person,
        trig_pst=t_pst, trig_utc=t_utc, trig_cet=t_cet,
        arr_pst=a_pst, arr_utc=a_utc, arr_cet=a_cet,
        elapsed_min=elapsed, sla_min=sla_m,
        ontime=ontime, status="准时" if ontime else "逾期",
        delay_min=delay, note=dnote,
    ))
core_roles = [r for r in ROLE_RECS if r["cat"] == "核心角色"]
cross_roles = [r for r in ROLE_RECS if r["cat"] == "跨线升级"]
roles_total = len(ROLE_RECS)
roles_ontime = sum(1 for r in ROLE_RECS if r["ontime"])
roles_late = roles_total - roles_ontime
core_ontime = sum(1 for r in core_roles if r["ontime"])

# 8.4 跨线升级计算
ESC_RECS = []
for eid, ename, cond, evidence, should_trig, cond_s, notify_s, n_sla, arr_s, a_sla, enote in ESCALATIONS:
    if should_trig:
        n_delay = diff_min(cond_s, notify_s)
        a_delay = diff_min(notify_s, arr_s)
        n_ok = n_delay <= n_sla
        a_ok = a_delay <= a_sla
        verdict = "已触发-全达标" if (n_ok and a_ok) else "已触发-响应逾期"
    else:
        n_delay = None
        a_delay = None
        n_ok = True
        a_ok = True
        verdict = "正确未触发"
    ESC_RECS.append(dict(
        id=eid, name=ename, cond=cond, evidence=evidence,
        should_trig=should_trig,
        cond_pst=cond_s or "—", notify_pst=notify_s or "—",
        notify_min=n_delay, notify_sla=n_sla, notify_ok=n_ok,
        arr_pst=arr_s or "—", arr_min=a_delay, arr_sla=a_sla, arr_ok=a_ok,
        verdict=verdict, note=enote,
    ))
esc_should = sum(1 for e in ESC_RECS if e["should_trig"])
esc_not_trig = sum(1 for e in ESC_RECS if not e["should_trig"])
esc_ontime = sum(1 for e in ESC_RECS if e["should_trig"] and e["notify_ok"] and e["arr_ok"])
esc_late = sum(1 for e in ESC_RECS if e["should_trig"] and not (e["notify_ok"] and e["arr_ok"]))

# 8.5 业务损失与直接经济影响计算
LOSS_RECS = []
for wid, site, ccy, prange, base_o, act_o, aov, ad_usd, inv_ratio, note_txt in SITE_LOSS_RAW:
    lost_o = base_o - act_o
    gmv_orig = r2(lost_o * aov)
    gmv_usd = gmv_orig if ccy == "USD" else r2(gmv_orig * FX_EUR_USD)
    ad_waste = r2(ad_usd * inv_ratio)
    LOSS_RECS.append(dict(
        id=wid, site=site, ccy=ccy, pst_range=prange,
        base_orders=base_o, actual_orders=act_o, lost_orders=lost_o,
        aov_orig=aov, gmv_loss_orig=gmv_orig, gmv_loss_usd=gmv_usd,
        ad_spend_usd=ad_usd, invalid_ratio=inv_ratio, ad_waste_usd=ad_waste,
        note=note_txt,
    ))
us_lost_orders = sum(x["lost_orders"] for x in LOSS_RECS if x["ccy"] == "USD")
eu_lost_orders = sum(x["lost_orders"] for x in LOSS_RECS if x["ccy"] == "EUR")
total_lost_orders = us_lost_orders + eu_lost_orders
us_gmv_loss_usd = r2(sum(x["gmv_loss_usd"] for x in LOSS_RECS if x["ccy"] == "USD"))
eu_gmv_loss_eur = r2(sum(x["gmv_loss_orig"] for x in LOSS_RECS if x["ccy"] == "EUR"))
eu_gmv_loss_usd = r2(sum(x["gmv_loss_usd"] for x in LOSS_RECS if x["ccy"] == "EUR"))
total_gmv_loss_usd = r2(us_gmv_loss_usd + eu_gmv_loss_usd)
total_ad_waste_usd = r2(sum(x["ad_waste_usd"] for x in LOSS_RECS))
total_extra_cost_usd = r2(sum(c[3] for c in EXTRA_COSTS))
total_econ_impact_usd = r2(total_gmv_loss_usd + total_ad_waste_usd + total_extra_cost_usd)
total_econ_impact_cny = r2(total_econ_impact_usd * FX_USD_CNY)

# 8.6 CAPA 完整性程序化审计
CAPA_RECS = []
for cid, rc, ptype, act, owner, due, crit, snote in CAPA_RAW:
    owner_ok = bool(owner.strip()) and ("待定" not in owner) and ("待指定" not in owner)
    date_ok = bool(re.match(r"^\d{4}-\d{2}-\d{2}$", due.strip()))
    quant_ok = bool(re.search(r"\d+(?:\.\d+)?\s*(?:%|ms|s|分钟|小时|Gbps|QPS|次|条|倍)|<=|>=|≤|≥|=0", crit))
    complete = owner_ok and date_ok and quant_ok
    missing = []
    if not owner_ok:
        missing.append("缺明确责任人")
    if not date_ok:
        missing.append("缺ISO截止日期")
    if not quant_ok:
        missing.append("缺可量化验收指标")
    CAPA_RECS.append(dict(
        id=cid, root_cause=rc, ptype=ptype, action=act,
        owner=owner, due_date=due, criteria=crit,
        owner_ok=owner_ok, date_ok=date_ok, quant_ok=quant_ok,
        complete=complete, completeness="完整" if complete else "不完整",
        defect="；".join(missing) if missing else "无",
        status_note=snote,
    ))
capa_total = len(CAPA_RECS)
capa_complete = sum(1 for c in CAPA_RECS if c["complete"])
capa_incomplete = capa_total - capa_complete
capa_rate = r1(capa_complete / capa_total * 100)
capa_root_n = sum(1 for c in CAPA_RECS if c["ptype"] == "治本")
capa_symp_n = sum(1 for c in CAPA_RECS if c["ptype"] == "治标")
ev_total = len(EVIDENCE_ITEMS)
ev_archived = sum(1 for e in EVIDENCE_ITEMS if e[3] == "已归档")
ev_pending = ev_total - ev_archived

# 8.7 RPO / RTO 与步骤偏差统计
steps_total = len(PLAYBOOK_STEPS)
steps_pass = sum(1 for s in PLAYBOOK_STEPS if s[9] == "达标")
steps_defect = steps_total - steps_pass
rpo_min = 3.5  # 附件01/05明确：Redis未持久化匿名会话增量TTL丢失窗口=3.5分钟，已下单与支付回调0丢失
rpo_order_loss = 0
rto_min = diff_min("2025-11-27 18:15", "2025-11-27 19:05")  # 50分钟 (<=60m)
mttd_min = SLA_RECS[0]["actual_min"]   # 4
mtta_min = SLA_RECS[1]["actual_min"]   # 3
mttr_mit_min = SLA_RECS[8]["actual_min"]  # 55
mttr_full_min = SLA_RECS[10]["actual_min"]  # 175

# ============ 9. xlsx 样式与通用写表函数 ============
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
NOTE_FONT = Font(size=9, color="595959", italic=True)
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP = Alignment(wrap_text=True, vertical="top")
BAD_FILL = PatternFill("solid", fgColor="FCE4D6")
OK_FILL = PatternFill("solid", fgColor="E2EFDA")

def put_table(ws, start_row, headers, data, fmts=None, widths=None, bad_col=None, bad_vals=()):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=start_row, column=j, value=h)
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.border = THIN
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for i, row in enumerate(data):
        row_bad = bad_col is not None and str(row[bad_col - 1]) in bad_vals
        for j, v in enumerate(row, 1):
            c = ws.cell(row=start_row + 1 + i, column=j, value=v)
            c.border = THIN
            c.alignment = WRAP
            if fmts and j in fmts:
                c.number_format = fmts[j]
            if row_bad and j == bad_col:
                c.fill = BAD_FILL
    if widths:
        autowidth(ws, widths)
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(data)

def add_note(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = WRAP
    return row + 1

def add_title(ws, text, ncol=8):
    write_title(ws, text, ncol)
    ws.cell(row=1, column=1).font = TITLE_FONT
    return 2

# ============ 10. 生成 5 份输入附件 ============

# --- 附件01_跨境安全事件与多时区时间线.xlsx ---
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "口径说明"
r = add_title(ws, "附件01 · 棉朵BloomBaby 黑五前夜跨境安全事件与多时区遥测时间线", 8)
r = add_note(ws, r + 1, "1. 事件主体：棉朵BloomBaby 海外独立站 Shopify US (shop-us.bloombaby.com) 与 Shopify EU (shop-eu.bloombaby.com)，事件编号 INC-2025-1127-SEC02。")
r = add_note(ws, r, "2. 多时区对齐（2025-11-27 北美冬令时/欧洲冬令时）：主记录时区 PST (UTC-8)；UTC = PST + 8h；CET = PST + 9h。")
r = add_note(ws, r, "3. 币种与汇率：主口径为 USD；Shopify EU 原始结算 EUR 按 wave_39 统一基准 USD/CNY=7.10、EUR/CNY=7.80（即 EUR/USD=7.80/7.10）逐行折算 USD。")
r = add_note(ws, r, "4. 数据覆盖：5分钟遥测明细覆盖 18:00~21:15 PST（40个桶），含18:06异常起坡、18:10告警t0、18:25雪崩峰值、19:05止血、20:35解除降级及20:40~21:05 30分钟绿灯窗。")
r = add_note(ws, r, "5. RPO原始说明：Redis集群切换期间仅丢失3.5分钟未落盘匿名会话TTL缓存（购物意向暂存），已提交订单与Stripe/PayPal支付回调0丢失（0分钟）。")
ws.column_dimensions["A"].width = 115

ws2 = wb.create_sheet("时序监测明细")
t_hdr = ["时间(PST)", "时间(UTC)", "时间(CET)", "总QPS", "恶意爬虫/CC QPS", "恶意占比%",
         "WAF拦截QPS", "WAF挑战放行率%", "5xx错误率%", "P99延迟(ms)", "Redis CPU%",
         "Redis连接池%", "Redis命中率%", "鉴权失败率%", "静态兜底占比%", "边缘带宽(Gbps)", "事件阶段"]
t_rows = []
for row in RAW_TELEMETRY:
    p_s, u_s, c_s = fmt_tz(parse_pst(row[0]))
    bot_pct = r1(row[2] / row[1] * 100)
    t_rows.append([p_s, u_s, c_s, row[1], row[2], bot_pct, row[3], row[4], row[5],
                   row[6], row[7], row[8], row[9], row[10], row[11], row[12], row[13]])
put_table(ws2, 1, t_hdr, t_rows,
          fmts={4: "#,##0", 5: "#,##0", 6: "0.0", 7: "#,##0", 8: "0.0", 9: "0.00", 10: "#,##0",
                11: "0.0", 12: "0.0", 13: "0.0", 14: "0.00", 15: "0.0", 16: "0.0"},
          widths=[20, 20, 20, 9, 14, 10, 11, 13, 10, 11, 10, 11, 11, 11, 12, 13, 20])

ws3 = wb.create_sheet("里程碑与攻击指纹")
m_hdr = ["里程碑ID", "时间(PST)", "时间(UTC)", "时间(CET)", "关键事件", "详细记录", "记录来源"]
m_rows = []
for mid, ts, ev, desc, src in MILESTONE_LOGS:
    p_s, u_s, c_s = fmt_tz(parse_pst(ts))
    m_rows.append([mid, p_s, u_s, c_s, ev, desc, src])
end_r = put_table(ws3, 1, m_hdr, m_rows, widths=[10, 20, 20, 20, 22, 55, 16])
ws3.cell(row=end_r + 2, column=1, value="攻击向量与指纹特征明细").font = SECT_FONT
put_table(ws3, end_r + 3,
          ["指纹ID", "攻击类型", "受攻击端点", "波及站点", "峰值QPS", "占恶意流量%", "来源特征", "采用止血手段", "危害影响"],
          ATTACK_VECTORS, fmts={5: "#,##0", 6: "0.0"},
          widths=[9, 20, 28, 18, 10, 11, 30, 28, 38])

ws4 = wb.create_sheet("站点损失与应急成本")
l_hdr = ["窗口ID", "站点", "原币种", "时间窗(PST)", "基线预期订单", "实际成功订单", "流失订单",
         "客单价(原币)", "GMV损失(原币)", "GMV损失(USD)", "广告消耗(USD)", "无效落地占比", "广告空耗(USD)", "说明"]
l_rows = [[x["id"], x["site"], x["ccy"], x["pst_range"], x["base_orders"], x["actual_orders"],
           x["lost_orders"], x["aov_orig"], x["gmv_loss_orig"], x["gmv_loss_usd"],
           x["ad_spend_usd"], x["invalid_ratio"], x["ad_waste_usd"], x["note"]] for x in LOSS_RECS]
end_r = put_table(ws4, 1, l_hdr, l_rows,
                  fmts={5: "#,##0", 6: "#,##0", 7: "#,##0", 8: "#,##0.00", 9: "#,##0.00",
                        10: "#,##0.00", 11: "#,##0.00", 12: "0.0%", 13: "#,##0.00"},
                  widths=[8, 22, 8, 14, 12, 12, 10, 12, 14, 13, 12, 12, 13, 36])
ws4.cell(row=end_r + 2, column=1, value="应急加急附加成本明细（USD）").font = SECT_FONT
put_table(ws4, end_r + 3, ["费用ID", "成本项目", "币种", "金额(USD)", "计费依据"], EXTRA_COSTS,
          fmts={4: "#,##0.00"}, widths=[9, 36, 8, 13, 44])

wb.save(os.path.join(ATT, "附件01_跨境安全事件与多时区时间线.xlsx"))

# --- 附件02_应急预案执行与角色签到记录.xlsx ---
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "口径说明"
r = add_title(ws, "附件02 · SEC-EDGE-02 应急预案步骤实操与角色到位签到记录", 8)
r = add_note(ws, r + 1, "1. 本表记录2025-11-27黑五前夜应急处置全过程真实动作、执行人、起止时间戳（含PST/UTC/CET）及异常偏离。")
r = add_note(ws, r, "2. 执行顺序核查：原预案推荐顺序为1~12依次执行；其中STEP-05(WAF强挑战清洗)与STEP-06(Redis连接池操作)发生实际顺序倒置。")
r = add_note(ws, r, "3. 角色到位起算点：核心5角色自告警首现 t0=2025-11-27 18:10 PST 起算；跨线升级角色自对应ESC升级通知发出时刻起算。")
ws.column_dimensions["A"].width = 115

ws2 = wb.create_sheet("预案步骤执行记录")
s_hdr = ["步骤ID", "操作动作", "标准责任角色", "实际执行人", "标准顺序", "实际顺序",
         "开始时间(PST)", "完成时间(PST)", "完成时间(UTC)", "完成时间(CET)", "单项SLA(分)", "实测耗时/距t0说明", "执行状态", "现场备注"]
s_rows = []
for sid, sname, exp_r, act_r, p_ord, a_ord, st, ed, ssla, stat, rem in PLAYBOOK_STEPS:
    _, u_ed, c_ed = fmt_tz(parse_pst(ed))
    step_dur = diff_min(st, ed)
    t0_dur = diff_min("2025-11-27 18:10", ed)
    s_rows.append([sid, sname, exp_r, act_r, p_ord, a_ord, f"{st} PST", f"{ed} PST", u_ed, c_ed,
                   ssla, f"动作耗时{step_dur}m / 距t0={t0_dur}m", stat, rem])
put_table(ws2, 1, s_hdr, s_rows, widths=[9, 30, 18, 22, 9, 9, 20, 20, 20, 20, 11, 22, 13, 44],
          bad_col=13, bad_vals=("超时纠偏", "部分超时", "顺序倒置/超时", "二次返工", "未达标"))

ws3 = wb.create_sheet("角色到位签到表")
r_hdr = ["角色ID", "岗位角色", "角色分类", "实际到位人", "触发起算(PST)", "触发起算(UTC)",
         "触发起算(CET)", "实际到位(PST)", "实际到位(UTC)", "实际到位(CET)", "到位SLA(分)", "实测耗时(分)", "是否准时", "备注"]
r_rows = [[x["id"], x["role"], x["cat"], x["person"], x["trig_pst"], x["trig_utc"], x["trig_cet"],
           x["arr_pst"], x["arr_utc"], x["arr_cet"], x["sla_min"], x["elapsed_min"],
           "是" if x["ontime"] else "否", x["note"]] for x in ROLE_RECS]
put_table(ws3, 1, r_hdr, r_rows, widths=[9, 22, 10, 26, 20, 20, 20, 20, 20, 20, 11, 12, 9, 38],
          bad_col=13, bad_vals=("否",))

wb.save(os.path.join(ATT, "附件02_应急预案执行与角色签到记录.xlsx"))

# --- 附件03_应急SLA与跨线升级规范.xlsx ---
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "口径说明"
r = add_title(ws, "附件03 · 棉朵BloomBaby 跨境P1安全事件 SLA 阈值与跨线升级规范", 8)
r = add_note(ws, r + 1, "1. 时区换算规则：所有北美PST时间戳与欧洲CET、UTC标准时间严格执行 UTC=PST+8h、CET=PST+9h（冬令时）。")
r = add_note(ws, r, "2. SLA核验基准：全部时间差按精确分钟数计算；标明(<=)的指标实测<=阈值即达标；标明(>=)的指标实测>=阈值即达标。")
r = add_note(ws, r, "3. 升级判定原则：需对照附件01实时监控指标与里程碑日志逐项判断是否满足触发条件；满足则必须通知并追踪到位SLA，未满足则判定正确未触发。")
ws.column_dimensions["A"].width = 115

ws2 = wb.create_sheet("SLA阈值规范(12项)")
sla_norm_rows = [[x["id"], x["name"], x["cat"], x["op"], x["thr_min"], x["formula"]] for x in SLA_RECS]
put_table(ws2, 1, ["SLA编号", "指标名称", "阶段分类", "判定符号", "P1标准阈值(分钟)", "计算起止口径公式"],
          sla_norm_rows, widths=[10, 30, 12, 9, 16, 52])

ws3 = wb.create_sheet("跨线升级触发矩阵")
esc_norm_rows = [[e[0], e[1], e[2], e[7], e[9], e[3],
                  e[5] or "—", e[6] or "—", e[8] or "—"] for e in ESCALATIONS]
put_table(ws3, 1, ["升级ID", "升级路径名称", "硬性触发条件", "通报SLA(分)", "专家到位SLA(分)",
                   "本次事件实测触发依据", "条件满足时间(PST)", "实际通报时间(PST)", "专家到位时间(PST)"],
          esc_norm_rows, widths=[9, 32, 42, 12, 14, 42, 20, 20, 20])

wb.save(os.path.join(ATT, "附件03_应急SLA与跨线升级规范.xlsx"))

# --- 附件04_复盘CAPA行动台账与证据校验.xlsx ---
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "口径说明"
r = add_title(ws, "附件04 · 事后复盘 CAPA 行动台账与合规取证清单", 8)
r = add_note(ws, r + 1, "1. CAPA完整性审查规则：每条复盘行动项必须同时满足三项硬门槛——(a) 明确具名责任人（非空且不得为「待定/待指定」）；(b) 明确ISO日期格式截止时间（YYYY-MM-DD）；(c) 可量化验收标准（含明确数字阈值/比率/耗时/计数指标）。")
r = add_note(ws, r, "2. 整改分类定义：「治本」指从架构、代码、自动规则层面消除根因；「治标」指告警排班、预算止损等应急补救或流程缓解动作。")
r = add_note(ws, r, "3. 证据归档要求：所有变更记录、Sentry脱敏证明及厂商溯源包需附SHA256摘要并完成归档核验。")
ws.column_dimensions["A"].width = 115

ws2 = wb.create_sheet("复盘CAPA行动台账")
c_hdr = ["行动ID", "关联根因", "整改类型", "整改措施描述", "责任人", "截止日期", "可量化验收标准", "当前进展"]
c_rows = [[c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7]] for c in CAPA_RAW]
put_table(ws2, 1, c_hdr, c_rows, widths=[10, 24, 9, 50, 22, 13, 46, 22])

ws3 = wb.create_sheet("取证与合规归档清单")
put_table(ws3, 1, ["证据ID", "证据文件名称", "提供人", "归档状态", "校验摘要与说明"],
          EVIDENCE_ITEMS, widths=[9, 38, 16, 11, 56], bad_col=4, bad_vals=("待补齐",))

wb.save(os.path.join(ATT, "附件04_复盘CAPA行动台账与证据校验.xlsx"))

# --- 附件05_SEC-EDGE-02预案规则与验收标准.xlsx ---
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "口径说明"
r = add_title(ws, "附件05 · SEC-EDGE-02 预案规则体系（R-01~R-08）与交付验收标准", 8)
r = add_note(ws, r + 1, "1. 本附件为本次「执行技术应急预案」核验任务的权威规则总表与交付物结构规范。")
r = add_note(ws, r, "2. 全部阈值、定级矩阵、多时区计算、业务损失与财务折算公式、CAPA完整度判定条件均在本表显式声明，不得隐含假设。")
ws.column_dimensions["A"].width = 115

ws2 = wb.create_sheet("预案与核验规则R01-R08")
RULES = [
    ("R-01", "P1定级与预案匹配原则",
     "事件满足以下任一红线即须定为P1：①US或EU独立站5xx错误率>=10%持续>=5分钟；②大促窗口恶意爬虫/CC流量占比>=60%且Redis CPU>=90%或连接池耗尽(>=95%)；③存在核心结账中断或EU客户GDPR未脱敏日志暴露风险。当同时并发边缘CC攻击与Redis鉴权集群雪崩时，唯一匹配预案为 SEC-EDGE-02（v2.4）。初始误判P2须记为定级偏低并核验纠偏时延。",
     "能力1：事件定级与预案匹配"),
    ("R-02", "多时区对齐与SLA核验公式",
     "2025-11-27采用冬令时：UTC = PST + 8h，CET = PST + 9h。12项SLA严格按分钟差重算：<=类指标（MTTD<=5m、MTTA<=5m、定级<=10m、核心全员到位<=15m、WAF止血<=25m、静态兜底<=45m、客户公告<=45m、GDPR清理<=15m、MTTR-Mitigation<=60m、RTO<=60m、MTTR-Full<=180m）实测<=阈值即达标；>=类指标（绿灯观测窗>=30m）实测>=阈值即达标；超期分钟数=实测-阈值。",
     "能力2：SLA阈值逐项核验"),
    ("R-03", "跨线升级触发判定规则",
     "依据附件03 6条升级矩阵判定：①ESC-01(5xx>=5%或升P1，通报<=10m/到位<=10m)；②ESC-02(恶意占比>=50%或WAF拦截>=10,000 QPS，通报<=10m/到位<=15m)；③ESC-03(P1持续>=30m或结账异常，通报<=10m/到位<=15m)；④ESC-04(EU未脱敏Session/IP日志暴露，通报<=15m/到位<=30m)；⑤ESC-05(黑五窗P1>=30m，通报<=10m/到位<=30m)；⑥ESC-06(带宽>=20Gbps或自建WAF失效，未达阈值须判正确未触发)。",
     "能力3：升级路径触发判定"),
    ("R-04", "角色到位与处置顺序核验",
     "核验5大核心角色（IT服务台记录员、SRE工程师、技术运营专员、应急响应协调员、支付网关工程师，自t0=18:10 PST起算）及3个跨线角色（SecOps、GDPR法务、PR，自对应ESC通报时间起算）到位延迟。同时审查预案步骤执行顺序，记录先扩Redis池后开WAF清洗等步骤倒置缺陷。",
     "能力4：角色到位与恢复指标核验"),
    ("R-05", "恢复指标(RTO/RPO/绿灯窗)核验",
     "①MTTD=告警时间-异常初现时间；②MTTA=建单时间-告警时间；③MTTR-Mitigation=5xx<2%且结账恢复时间-t0；④MTTR-Full=绿灯观测结案时间-t0；⑤RTO=严重中断起点(18:15 5xx>=10%)至恢复(19:05)=50m（若自t0计55m亦<=60m）；⑥RPO=Redis匿名会话TTL增量丢失(3.5m<=5m)，订单/支付回调丢失=0；⑦解除降级(20:35)后连续6个5分钟窗(20:40~21:05)须全部满足5xx<0.5%、P99<400ms、Redis命中率>=92%、CPU<65%。",
     "能力4：角色到位与恢复指标核验"),
    ("R-06", "业务损失与多币种财务折算口径",
     "①流失订单 = 基线预期订单 - 实际成功订单；②GMV损失(原币) = 流失订单 × 站点AOV(US $118.50 / EU €96.00)；③汇率基准：USD/CNY=7.10、EUR/CNY=7.80，EU站EUR按 EUR×(7.80/7.10) 逐行四舍五入至美分折算USD；④广告空耗(USD) = round(广告消耗USD × 无效落地占比, 2)；⑤总直接经济影响(USD) = ΣGMV损失(USD) + Σ广告空耗(USD) + Σ应急附加成本(USD)；⑥折合CNY = round(总直接经济影响USD × 7.10, 2)。",
     "能力4/能力6：影响量化"),
    ("R-07", "CAPA复盘行动项完整性检查",
     "对10项CAPA逐条检查3个必填门槛：①责任人须为具名个人/小组且不得含「待定/待指定」；②截止日期须符合YYYY-MM-DD格式；③验收标准须含可量化数值阈值或计数指标。3项全满足判「完整」，任缺1项判「不完整」并开具整改补齐意见；同步统计治本vs治标占比与6类取证归档完整度。",
     "能力5：复盘行动项完整性检查"),
    ("R-08", "执行报告交付结构要求",
     "输出《黑五前夜跨境边缘安全与鉴权雪崩应急预案执行报告.xlsx》，含6个Sheet：①执行摘要与总览；②时序监测与损失核算；③处置步骤与SLA核验；④跨线升级与角色到位；⑤恢复指标与稳定性验证；⑥复盘CAPA完整性核查。全部数值由附件01~04独立可复算，百分比标明分母。",
     "能力6：执行报告输出"),
]
put_table(ws2, 1, ["规则编号", "规则名称", "规则口径与阈值公式", "对应能力项"], RULES, widths=[10, 26, 95, 24])

ws3 = wb.create_sheet("候选预案匹配对照")
PB_COMP = [
    ("SEC-EDGE-02", "跨境边缘安全攻击与鉴权雪崩联合预案(v2.4)", "恶意爬虫/CC攻击(占比>=60%) + Redis会话集群雪崩 + GDPR日志防护", "核心适用：同时覆盖WAF强挑战清洗、恶意ASN封禁、Redis免鉴权静态兜底与GDPR/PR跨线升级", "唯一匹配"),
    ("SEC-EDGE-01", "单维度边缘DDoS带宽清洗预案(v1.9)", "纯L3/L4层UDP/SYN带宽洪泛攻击，无后端Redis雪崩", "仅处理边缘流量清洗，缺少Redis集群治理与静态鉴权降级动作", "不匹配(漏Redis雪崩)"),
    ("INF-CACHE-03", "内部Redis主从切换与缓存扩容预案(v3.1)", "机房硬件故障或慢查询导致的单纯缓存不可用", "缺少WAF规则前置封禁，直接扩容会被CC攻击再次穿透(如18:30误操作所见)", "不匹配(漏安全清洗)"),
    ("PAY-GW-01", "第三方支付网关通道熔断切换预案(v2.2)", "Stripe/PayPal通道接口超时或风控拒付激增", "本次支付网关本身正常，系前置Redis会话token异常连带触发无状态JWT兜底", "不匹配(非支付源发)"),
]
put_table(ws3, 1, ["预案编号", "预案名称", "适用触发场景", "核心处置范围", "本次匹配结论"], PB_COMP, widths=[14, 34, 36, 46, 18])

ws4 = wb.create_sheet("交付物验收标准")
AC = [
    ("AC-01", "定级与预案准确", "识别L1初始P2误标缺陷并确认P1终审，正确匹配SEC-EDGE-02并排除SEC-EDGE-01/INF-CACHE-03/PAY-GW-01"),
    ("AC-02", "多时区SLA精确", "12项SLA基于PST/UTC/CET准确分钟差核验，识别8项达标与4项未达标(SLA-03/04/05/07)及超期分钟数"),
    ("AC-03", "升级判定无遗漏", "6条升级路径5条应触发(含GDPR/PR/VP/SecOps/L2，ESC-05延迟逾期)、1条边界正确未触发(ESC-06 14.2Gbps<20Gbps)"),
    ("AC-04", "角色与顺序审计", "8名角色(核心5+跨线3)耗时与准时/逾期(6准时/2逾期：支付网关28m、PR 37m)精准；披露STEP-05/06倒置失误"),
    ("AC-05", "恢复与损益复算", "MTTD/MTTA/MTTR/RTO/RPO及30分钟6/6绿灯全复算；US+EU流失订单、GMV损失、广告空耗、附加成本与USD/CNY汇算一致"),
    ("AC-06", "CAPA完整性核查", "10项CAPA精准检出8项完整(80.0%)与2项不完整(CAPA-07缺人期/CAPA-09无量化指标)，并追踪5/6归档证据"),
    ("AC-07", "交付结构完整", "交付物xlsx含6个规范Sheet，表内汇总与明细加总100%一致，无未声明外部参数"),
]
put_table(ws4, 1, ["验收ID", "验收维度", "验收标准"], AC, widths=[10, 20, 92])

wb.save(os.path.join(ATT, "附件05_SEC-EDGE-02预案规则与验收标准.xlsx"))
print("attachments written:", sorted(os.listdir(ATT)))

# ============ 11. 生成交付物：《黑五前夜跨境边缘安全与鉴权雪崩应急预案执行报告.xlsx》 ============
dlv_name = "黑五前夜跨境边缘安全与鉴权雪崩应急预案执行报告.xlsx"
wb = openpyxl.Workbook()

# Sheet1: 执行摘要与总览
ws = wb.active; ws.title = "执行摘要与总览"
add_title(ws, f"黑五前夜跨境边缘安全与鉴权雪崩应急预案执行报告（{INCIDENT_ID} / {PLAYBOOK_ID}）", 6)
add_note(ws, 2, "品牌：棉朵BloomBaby | 站点：Shopify US & Shopify EU | 窗口：2025-11-27 18:10~21:05 PST (UTC 02:10~05:05 / CET 03:10~06:05) | 主口径：USD")
SUM_ROWS = [
    ["事件编号与预案", f"{INCIDENT_ID} / 匹配预案 {PLAYBOOK_ID} ({PLAYBOOK_VER})", "已核验：排除SEC-EDGE-01/INF-CACHE-03/PAY-GW-01"],
    ["事件定级与纠偏", "终审 P1 级（初始 L1 误标 P2，18:22 PST 纠偏）", "5xx峰值38.6%(>=10%)、CC占比峰值74.5%(>=60%)、Redis连接池100%"],
    ["核心影响窗口(PST/UTC/CET)", "18:10~21:05 PST / 11-28 02:10~05:05 UTC / 03:10~06:05 CET", "按冬令时 UTC=PST+8h, CET=PST+9h"],
    ["峰值攻击与集群压力", f"总QPS {peak_total_qps:,} / 恶意 {peak_bot_qps:,} ({peak_bot_share}%) / 5xx {peak_5xx:.2f}% / P99 {peak_p99:,}ms", f"Redis CPU {peak_redis_cpu:.1f}% / 连接池 {peak_redis_pool:.1f}% / 命中率低谷 {min_redis_hit:.1f}% / 带宽 {peak_bw:.1f}Gbps"],
    ["SLA 核验总览", f"达标 {sla_pass}/{sla_total}（{pct(sla_pass, sla_total)}），未达标 {sla_fail}/{sla_total}", f"未达标项：{'、'.join(sla_fail_ids)}（定级/全员到位/WAF止血/客户公告）"],
    ["跨线升级判定", f"应触发 {esc_should}/{len(ESC_RECS)}（按时达标 {esc_ontime}、响应逾期 {esc_late}），正确未触发 {esc_not_trig}/{len(ESC_RECS)}", "ESC-05 PR响应37m>30m逾期；ESC-06带宽14.2Gbps<20Gbps正确未触发"],
    ["应急角色到位", f"总计 {roles_ontime}/{roles_total} 准时（核心5角色 {core_ontime}/5），逾期 {roles_late}/{roles_total}", "逾期：支付网关工程师28m(SLA 15m)、PR公关37m(SLA 30m)"],
    ["预案步骤执行合规", f"达标 {steps_pass}/{steps_total}（{pct(steps_pass, steps_total)}），缺陷/超时 {steps_defect}/{steps_total}", "发现STEP-05/06顺序倒置（未开WAF先盲扩Redis连接池）"],
    ["恢复指标(RTO/RPO/MTTR)", f"MTTD {mttd_min}m / MTTA {mtta_min}m / 止血MTTR {mttr_mit_min}m / 全量MTTR {mttr_full_min}m", f"RTO {rto_min}m(<=60m)；RPO {rpo_min}m匿名TTL(<=5m)且订单丢失{rpo_order_loss}笔；绿灯窗{green_pass_n}/6全过"],
    ["流失订单与GMV损失", f"总流失订单 {total_lost_orders:,} 笔（US {us_lost_orders:,} / EU {eu_lost_orders:,}）", f"GMV损失 ${total_gmv_loss_usd:,.2f} USD（US ${us_gmv_loss_usd:,.2f} + EU €{eu_gmv_loss_eur:,.2f}≈${eu_gmv_loss_usd:,.2f}）"],
    ["总直接经济影响(USD/CNY)", f"${total_econ_impact_usd:,.2f} USD（折合 ¥{total_econ_impact_cny:,.2f} CNY）", f"GMV损失 ${total_gmv_loss_usd:,.2f} + 广告空耗 ${total_ad_waste_usd:,.2f} + 应急附加费 ${total_extra_cost_usd:,.2f}"],
    ["复盘CAPA与取证完整度", f"CAPA完整 {capa_complete}/{capa_total}（{capa_rate}%），不完整 {capa_incomplete} 项；取证归档 {ev_archived}/{ev_total}", f"治本{capa_root_n}项/治标{capa_symp_n}项；不完整项：CAPA-07(缺人期)、CAPA-09(无量化指标)；待补证据：EV-06"],
]
put_table(ws, 4, ["核验维度", "核心量化结论", "口径与证据摘要"], SUM_ROWS, widths=[26, 52, 62])

# Sheet2: 时序监测与损失核算
ws = wb.create_sheet("时序监测与损失核算")
add_title(ws, "全时段监控采样汇总与双站点经济损失核算（USD主口径）", 12)
end_r = put_table(ws, 3,
                  ["窗口ID", "站点", "原币种", "时间窗(PST)", "基线订单", "实成订单", "流失订单", "AOV(原币)", "GMV损失(原币)", "GMV损失(USD)", "广告空耗(USD)", "说明"],
                  [[x["id"], x["site"], x["ccy"], x["pst_range"], x["base_orders"], x["actual_orders"], x["lost_orders"],
                    x["aov_orig"], x["gmv_loss_orig"], x["gmv_loss_usd"], x["ad_waste_usd"], x["note"]] for x in LOSS_RECS] +
                  [["合计", "US + EU 全站点", "USD", "18:10~21:05",
                    sum(x["base_orders"] for x in LOSS_RECS), sum(x["actual_orders"] for x in LOSS_RECS), total_lost_orders,
                    "—", "—", total_gmv_loss_usd, total_ad_waste_usd,
                    f"另含应急附加费 ${total_extra_cost_usd:,.2f}，总经济影响 ${total_econ_impact_usd:,.2f} USD (¥{total_econ_impact_cny:,.2f})"]],
                  fmts={5: "#,##0", 6: "#,##0", 7: "#,##0", 8: "#,##0.00", 9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00"},
                  widths=[8, 20, 8, 13, 10, 10, 10, 11, 13, 13, 13, 38])
ws.cell(row=end_r + 2, column=1, value="关键阶段遥测快照（精选自附件01 40条5分钟遥测桶）").font = SECT_FONT
key_t = [r for r in RAW_TELEMETRY if r[0].endswith(("18:05", "18:10", "18:15", "18:20", "18:25", "18:30", "18:35", "18:40", "18:45", "18:50", "19:05", "20:35", "21:05"))]
put_table(ws, end_r + 3,
          ["时间(PST)", "时间(UTC)", "时间(CET)", "总QPS", "恶意QPS", "恶意%", "WAF拦截QPS", "5xx%", "P99(ms)", "Redis CPU%", "连接池%", "阶段"],
          [[*fmt_tz(parse_pst(r[0])), r[1], r[2], r1(r[2] / r[1] * 100), r[3], r[5], r[6], r[7], r[8], r[13]] for r in key_t],
          fmts={4: "#,##0", 5: "#,##0", 6: "0.0", 7: "#,##0", 8: "0.00", 9: "#,##0", 10: "0.0", 11: "0.0"},
          widths=[20, 20, 20, 9, 10, 8, 11, 8, 9, 11, 10, 22])

# Sheet3: 处置步骤与SLA核验
ws = wb.create_sheet("处置步骤与SLA核验")
add_title(ws, "12项P1 SLA阈值逐项核验与12步处置流程审计", 11)
end_r = put_table(ws, 3,
                  ["SLA编号", "指标名称", "阶段", "起算(PST)", "截止(PST)", "截止(UTC)", "截止(CET)", "阈值(分)", "实测(分)", "偏差(分)", "判定结果"],
                  [[x["id"], x["name"], x["cat"], x["start_pst"], x["end_pst"], x["end_utc"], x["end_cet"],
                    f"{x['op']}{x['thr_min']}", x["actual_min"], f"{x['delta_min']:+d}", x["status"]] for x in SLA_RECS],
                  widths=[9, 28, 12, 20, 20, 20, 20, 10, 10, 10, 10],
                  bad_col=11, bad_vals=("未达标",))
ws.cell(row=end_r + 2, column=1, value="SEC-EDGE-02 处置步骤执行与顺序合规审计").font = SECT_FONT
put_table(ws, end_r + 3,
          ["步骤ID", "操作动作", "标准顺序", "实际顺序", "完成(PST)", "执行人", "执行状态", "审计备注"],
          [[s[0], s[1], s[4], s[5], f"{s[7]} PST", s[3], s[9], s[10]] for s in PLAYBOOK_STEPS],
          widths=[9, 30, 9, 9, 20, 22, 14, 52],
          bad_col=7, bad_vals=("超时纠偏", "部分超时", "顺序倒置/超时", "二次返工", "未达标"))

# Sheet4: 跨线升级与角色到位
ws = wb.create_sheet("跨线升级与角色到位")
add_title(ws, "6条跨线升级路径触发判定与8名角色到位SLA核查", 11)
end_r = put_table(ws, 3,
                  ["升级ID", "升级路径", "应触发", "触发条件时间", "通报时间", "通报耗时/SLA", "到位时间", "到位耗时/SLA", "判定结论", "审计依据"],
                  [[e["id"], e["name"], "是" if e["should_trig"] else "否", e["cond_pst"], e["notify_pst"],
                    f"{e['notify_min']}m/{e['notify_sla']}m" if e["should_trig"] else "—",
                    e["arr_pst"], f"{e['arr_min']}m/{e['arr_sla']}m" if e["should_trig"] else "—",
                    e["verdict"], e["note"]] for e in ESC_RECS],
                  widths=[9, 30, 8, 19, 19, 13, 19, 13, 16, 44],
                  bad_col=9, bad_vals=("已触发-响应逾期",))
ws.cell(row=end_r + 2, column=1, value="应急角色到位签到核验（5大核心角色 + 3跨线升级角色）").font = SECT_FONT
put_table(ws, end_r + 3,
          ["角色ID", "岗位角色", "分类", "实际到位人", "起算(PST)", "到位(PST)", "到位(CET)", "SLA(分)", "实测(分)", "超时(分)", "准时结论"],
          [[r["id"], r["role"], r["cat"], r["person"], r["trig_pst"], r["arr_pst"], r["arr_cet"],
            r["sla_min"], r["elapsed_min"], r["delay_min"], r["status"]] for r in ROLE_RECS],
          widths=[9, 22, 10, 26, 20, 20, 20, 9, 9, 9, 10],
          bad_col=11, bad_vals=("逾期",))

# Sheet5: 恢复指标与稳定性验证
ws = wb.create_sheet("恢复指标与稳定性验证")
add_title(ws, "RTO/RPO/MTTR恢复指标核验、30分钟绿灯观测窗与取证清单", 8)
REC_ROWS = [
    ["MTTD 故障发现时延", f"{mttd_min} 分钟", "<= 5 分钟", "达标", "18:06监控异常初现 -> 18:10告警首触"],
    ["MTTA 服务台首响建单", f"{mtta_min} 分钟", "<= 5 分钟", "达标", "18:10告警 -> 18:13 IT服务台建单拉群"],
    ["MTTR-Mitigation 核心止血恢复", f"{mttr_mit_min} 分钟", "<= 60 分钟", "达标", "18:10告警 -> 19:05 5xx<2%且US/EU结账恢复"],
    ["MTTR-Full 全链路结案", f"{mttr_full_min} 分钟", "<= 180 分钟", "达标", "18:10告警 -> 21:05 30分钟绿灯观测通过"],
    ["RTO 核心业务中断恢复目标", f"{rto_min} 分钟（自t0计55m）", "<= 60 分钟", "达标", "18:15(5xx>=10%) -> 19:05(5xx=1.4%<2%)"],
    ["RPO 数据丢失窗口", f"{rpo_min} 分钟匿名TTL / 0订单", "<= 5 分钟 / 0订单", "达标", "Redis主从切换仅失3.5m匿名缓存，订单/支付回调0丢失"],
    ["绿灯观测窗达标率(20:40~21:05)", f"{green_pass_n}/6 个5分钟采样全绿", "6/6 (30m连续达标)", "达标", "5xx 0.17~0.21%(<0.5%)、P99 195~206ms(<400ms)、命中率>=96.5%(>=92%)、CPU<=39.2%(<65%)"],
]
end_r = put_table(ws, 3, ["恢复指标", "实测结果", "SLA目标", "判定", "核验明细"], REC_ROWS, widths=[28, 24, 18, 10, 56])
ws.cell(row=end_r + 2, column=1, value="解除降级后30分钟连续绿灯观测窗明细（20:40~21:05 PST）").font = SECT_FONT
end_r2 = put_table(ws, end_r + 3,
                   ["采样时间(PST)", "5xx错误率%(<0.5%)", "P99延迟ms(<400)", "Redis命中率%(>=92%)", "Redis CPU%(<65%)", "单项全绿"],
                   [[g[0], g[1], g[2], g[3], g[4], "是" if g[5] else "否"] for g in green_checks],
                   fmts={2: "0.00", 3: "#,##0", 4: "0.0", 5: "0.0"},
                   widths=[20, 18, 18, 20, 18, 10])
ws.cell(row=end_r2 + 2, column=1, value=f"合规取证与归档核查（已归档 {ev_archived}/{ev_total}）").font = SECT_FONT
put_table(ws, end_r2 + 3, ["证据ID", "证据名称", "责任人", "状态", "摘要与追补要求"], EVIDENCE_ITEMS,
          widths=[9, 36, 16, 11, 56], bad_col=4, bad_vals=("待补齐",))

# Sheet6: 复盘CAPA完整性核查
ws = wb.create_sheet("复盘CAPA完整性核查")
add_title(ws, f"10项复盘CAPA行动完整性审计（完整 {capa_complete}/{capa_total} = {capa_rate}%）", 10)
put_table(ws, 3,
          ["行动ID", "关联根因", "类型", "责任人", "具名校验", "截止日期", "日期校验", "量化指标校验", "完整性结论", "缺陷与补齐要求"],
          [[c["id"], c["root_cause"], c["ptype"], c["owner"],
            "通过" if c["owner_ok"] else "缺失", c["due_date"],
            "通过" if c["date_ok"] else "缺失", "通过" if c["quant_ok"] else "缺失",
            c["completeness"], c["defect"]] for c in CAPA_RECS],
          widths=[9, 22, 8, 20, 10, 12, 10, 12, 11, 36],
          bad_col=9, bad_vals=("不完整",))

wb.save(os.path.join(DEL, dlv_name))
print("deliverable written:", os.listdir(DEL))

# ============ 12. 写入 tmp/stats.json（唯一真值源） ============
stats = {
    "scenario": {
        "brand": "棉朵BloomBaby",
        "incident_id": INCIDENT_ID,
        "playbook": f"{PLAYBOOK_ID} ({PLAYBOOK_VER})",
        "sites": ["Shopify US (shop-us.bloombaby.com)", "Shopify EU (shop-eu.bloombaby.com)"],
        "window_pst": "2025-11-27 18:10~21:05 PST",
        "window_utc": "2025-11-28 02:10~05:05 UTC",
        "window_cet": "2025-11-28 03:10~06:05 CET",
        "currency": "USD",
        "fx": {"USD_CNY": FX_USD_CNY, "EUR_CNY": FX_EUR_CNY, "EUR_USD": round(FX_EUR_USD, 6)},
        "initial_grade": "P2",
        "final_grade": "P1",
        "grade_fix_pst": "2025-11-27 18:22 PST",
    },
    "telemetry_peaks": {
        "buckets": len(RAW_TELEMETRY),
        "peak_total_qps": peak_total_qps,
        "peak_bot_qps": peak_bot_qps,
        "peak_bot_share_pct": peak_bot_share,
        "peak_waf_block_qps": peak_waf_block,
        "peak_5xx_pct": peak_5xx,
        "peak_p99_ms": peak_p99,
        "peak_redis_cpu_pct": peak_redis_cpu,
        "peak_redis_pool_pct": peak_redis_pool,
        "min_redis_hit_pct": min_redis_hit,
        "peak_auth_fail_pct": peak_auth_fail,
        "peak_bw_gbps": peak_bw,
    },
    "sla": {
        "total": sla_total,
        "passed": sla_pass,
        "failed": sla_fail,
        "pass_rate_pct": r1(sla_pass / sla_total * 100),
        "failed_ids": sla_fail_ids,
        "items": [{"id": x["id"], "name": x["name"], "actual": x["actual_min"], "thr": x["thr_min"],
                   "op": x["op"], "delta": x["delta_min"], "status": x["status"]} for x in SLA_RECS],
    },
    "escalations": {
        "total": len(ESC_RECS),
        "should_trigger": esc_should,
        "not_triggered": esc_not_trig,
        "ontime": esc_ontime,
        "late": esc_late,
        "late_ids": [e["id"] for e in ESC_RECS if e["should_trig"] and not (e["notify_ok"] and e["arr_ok"])],
        "not_triggered_ids": [e["id"] for e in ESC_RECS if not e["should_trig"]],
        "items": [{"id": e["id"], "name": e["name"], "should_trig": e["should_trig"],
                   "notify_min": e["notify_min"], "arr_min": e["arr_min"], "verdict": e["verdict"]} for e in ESC_RECS],
    },
    "roles": {
        "total": roles_total,
        "core_total": len(core_roles),
        "core_ontime": core_ontime,
        "cross_total": len(cross_roles),
        "ontime_total": roles_ontime,
        "late_total": roles_late,
        "late_roles": [{"id": r["id"], "role": r["role"], "elapsed": r["elapsed_min"],
                        "sla": r["sla_min"], "delay": r["delay_min"]} for r in ROLE_RECS if not r["ontime"]],
        "items": [{"id": r["id"], "role": r["role"], "cat": r["cat"], "elapsed": r["elapsed_min"],
                   "sla": r["sla_min"], "ontime": r["ontime"]} for r in ROLE_RECS],
    },
    "steps": {
        "total": steps_total,
        "passed": steps_pass,
        "defect_or_late": steps_defect,
        "order_inversion": ["STEP-05", "STEP-06"],
    },
    "recovery": {
        "mttd_min": mttd_min,
        "mtta_min": mtta_min,
        "mttr_mitigation_min": mttr_mit_min,
        "mttr_full_min": mttr_full_min,
        "rto_min": rto_min,
        "rpo_min": rpo_min,
        "rpo_order_loss": rpo_order_loss,
        "green_window_samples": len(green_checks),
        "green_window_passed": green_pass_n,
    },
    "business_impact": {
        "us_lost_orders": us_lost_orders,
        "eu_lost_orders": eu_lost_orders,
        "total_lost_orders": total_lost_orders,
        "us_gmv_loss_usd": us_gmv_loss_usd,
        "eu_gmv_loss_eur": eu_gmv_loss_eur,
        "eu_gmv_loss_usd": eu_gmv_loss_usd,
        "total_gmv_loss_usd": total_gmv_loss_usd,
        "total_ad_waste_usd": total_ad_waste_usd,
        "total_extra_cost_usd": total_extra_cost_usd,
        "total_econ_impact_usd": total_econ_impact_usd,
        "total_econ_impact_cny": total_econ_impact_cny,
    },
    "capa": {
        "total": capa_total,
        "complete": capa_complete,
        "incomplete": capa_incomplete,
        "complete_rate_pct": capa_rate,
        "root_fix_count": capa_root_n,
        "symptom_fix_count": capa_symp_n,
        "incomplete_items": [{"id": c["id"], "defect": c["defect"]} for c in CAPA_RECS if not c["complete"]],
        "evidence_total": ev_total,
        "evidence_archived": ev_archived,
        "evidence_pending": ev_pending,
        "evidence_pending_ids": [e[0] for e in EVIDENCE_ITEMS if e[3] != "已归档"],
    },
    "deliverable_file": dlv_name,
}

stats_path = os.path.join(TMP, "stats.json")
json.dump(stats, open(stats_path, "w"), ensure_ascii=False, indent=2)
print("stats written:", stats_path)
print("SUMMARY:", json.dumps({
    "peaks": stats["telemetry_peaks"],
    "sla": {k: stats["sla"][k] for k in ("total", "passed", "failed", "failed_ids")},
    "esc": {k: stats["escalations"][k] for k in ("total", "should_trigger", "not_triggered", "ontime", "late", "late_ids")},
    "roles": {k: stats["roles"][k] for k in ("total", "core_ontime", "ontime_total", "late_total", "late_roles")},
    "recovery": stats["recovery"],
    "impact": stats["business_impact"],
    "capa": {k: stats["capa"][k] for k in ("total", "complete", "incomplete", "complete_rate_pct", "incomplete_items", "evidence_archived", "evidence_total")},
}, ensure_ascii=False, indent=2))
