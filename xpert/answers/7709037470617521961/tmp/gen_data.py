#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037470617521961 技术服务与事件响应工作流 > 执行技术应急预案（P1，meta_hit=true）
场景：棉朵BloomBaby 双12直播爆发夜（2025-12-12 20:08~22:45 CST，CNY口径）
      国内 OMS/WMS 订单履约中台主库死锁 P1 级应急预案（DR-OMS-01）执行核验。
      覆盖天猫国际/全球购、京东自营/全球购、微信小程序商城、SH-S01（上海）/CD-S01（成都）同城达
      与杭州中心仓（HZ-DC01）履约链路；通过“大促降级开关 + 读写分离切流 + RocketMQ异步削峰”止血。
差异化：与 T4（黑五前夜北美/欧洲独立站 CDN/WAF 恶意爬虫+CC攻击+Redis鉴权雪崩 SEC-EDGE-02，USD多时区）彻底区隔。
产出：attachments/ 5份xlsx + deliverables/ 1份多Sheet审计报告xlsx + tmp/stats.json
所有汇总数字均由脚本读取原始明细表全量重算生成，禁止硬编码。
"""
import json
import os
import re
import sys
from datetime import datetime
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from xlsx_common import autowidth

TID = "7709037470617521961"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

AUDIT_BASE_TIME = "2025-12-13 10:00:00"
INCIDENT_ID = "INC-2025-1212-OMS-01"
PLAYBOOK_ID = "DR-OMS-01"
CURRENCY = "CNY"

# ============ 样式与写入辅助 ============
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
NOTE_FONT = Font(size=9, color="595959", italic=True)
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP = Alignment(wrap_text=True, vertical="top")


def dt(s):
    return datetime.strptime(s, "%Y-%m-%d %H:%M:%S")


def mins_between(t1_str, t2_str):
    return round((dt(t2_str) - dt(t1_str)).total_seconds() / 60.0, 2)


def r2(x):
    return float(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def title(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = TITLE_FONT
    return row + 1


def note(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = WRAP
    return row + 1


def put_table(ws, start_row, headers, data, fmts=None, widths=None, freeze=True):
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
        autowidth(ws, widths)
    if freeze:
        ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(data)


# ============ 1. 原始规则定义（附件01） ============
SEVERITY_RULES = [
    ("P0（灾难级）", "全站/全渠道核心交易完全中断>30分钟，或单小时不可逆交易净损失≥¥500,000，或主库数据永久丢失(RPO>0)，或重大隐私泄露", "最高级指挥，1分钟内响应，3分钟内升L3"),
    ("P1（重大级）", "核心履约/下单链路严重受阻：订单失败率≥15% 且 行锁等待会话≥30 且 影响≥2个核心渠道/同城达门店 且 累计受影响GMV≥¥100,000；直播大促峰值(20:00~24:00)触发主库死锁且失败率≥15%保底定P1", "重大事件，须匹配对应DR预案并逐项核验SLA与L1~L3升级"),
    ("P2（一般级）", "单渠道非核心功能延迟（积分/优惠券/报表），或影响时长<10分钟且失败率<15%，无不可逆订单丢失", "常规排查与值班闭环"),
]

PLAYBOOK_CATALOG = [
    ("DR-OMS-01", "国内OMS/WMS订单履约中台主库死锁与积压应急预案", "OMS主库行锁/死锁飙升、连接池打满、订单失败率≥15%、跨境保税/小程序/门店同城达(SH-S01/CD-S01)分单受阻", "大促降级开关 + 阻塞事务清理 + 读写分离切流 + RocketMQ异步队列削峰 + 支付/库存对账追平", "适用（主预案）"),
    ("DR-PAY-02", "第三方支付网关通道熔断应急预案", "微信/支付宝/银联通道接口超时或大面积支付报错，OMS主库自身健康无死锁", "支付通道切换、熔断限流与异步查单补偿", "不适用（本案支付网关通道健康，仅受OMS入库积压连带）"),
    ("DR-WMS-03", "仓库PDA与波次打印硬件中断应急预案", "杭州中心仓(HZ-DC01)或门店内部网络/PDA设备离线，OMS订单落库正常", "切换备用4G/纸质波次拣货单与手工扫码复核", "不适用（WMS阻塞系OMS分单阻塞传导）"),
    ("SEC-EDGE-02", "海外独立站CDN/WAF恶意爬虫与Redis鉴权雪崩预案", "北美/欧洲Shopify独立站遭遇CC攻击/爬虫穿透WAF叠加Redis鉴权失效（USD口径多时区）", "WAF限频拦截、边缘缓存兜底与Redis集群隔离扩容", "不适用（属海外安全攻击场景，严禁混淆）"),
]

SLA_RULES = [
    ("SLA-01", "MTTD（故障首次发现耗时）", "T0", "T_detect", 3.0, "分钟", "<=", "是", "故障发生至监控系统首次发出有效P1生产告警耗时（剔除演练与重复告警）"),
    ("SLA-02", "MTTA（L1接单响应耗时）", "T_detect", "T_ack", 5.0, "分钟", "<=", "是", "首次有效P1告警至IT服务台/技术运营值班人员正式接单耗时"),
    ("SLA-03", "定级建群耗时", "T_ack", "T_triage", 5.0, "分钟", "<=", "否", "L1接单至完成P1定级、预案匹配及应急作战群拉通耗时"),
    ("SLA-04", "预案启动耗时", "T_detect", "T_plan", 10.0, "分钟", "<=", "是", "首次有效告警至正式宣布启动DR-OMS-01应急预案耗时"),
    ("SLA-05", "L1→L2升级通报耗时", "T_L2_cond", "T_L2_act", 5.0, "分钟", "<=", "是", "监控首次满足L2触发条件至发出L2专家组升级召唤耗时"),
    ("SLA-06", "L2→L3升级通报耗时", "T_L3_cond", "T_L3_act", 5.0, "分钟", "<=", "是", "监控首次满足任一L3强制触发条件至通报L3应急协调员耗时"),
    ("SLA-07", "核心止血耗时", "T_plan", "T_mitigate", 35.0, "分钟", "<=", "是", "预案启动至降级+读写分离+削峰全面生效且订单失败率连续2窗<5%耗时"),
    ("SLA-08", "RTO（核心业务恢复时长）", "T0", "T_recover", 60.0, "分钟", "<=", "是", "故障发生至核心下单失败率回归<0.5%且WMS实时分单恢复正常耗时"),
    ("SLA-09", "积压队列与回调清零耗时", "T_mitigate", "T_clear", 90.0, "分钟", "<=", "否", "核心止血达成至MQ异步积压订单与支付网关回调100%追平清零耗时"),
    ("SLA-10", "RPO（数据丢失容忍度）", "RPO_LOST", "RPO_LOST", 0.0, "笔", "==", "是", "故障全过程已支付订单永久丢失笔数与未闭环库存超卖差异笔数"),
    ("SLA-11", "复盘与CAPA台账登记时限", "T_close", "T_capa", 720.0, "分钟", "<=", "否", "P1事件正式关闭至提交完整复盘初稿与CAPA登记台账耗时（≤12小时）"),
]

ESCALATION_RULES = [
    ("L1（值班响应层）", "IT服务台记录员、技术运营专员", "监控触发P1/P2告警或客服集中反馈异常", "5分钟内完成接单、噪音过滤与初判"),
    ("L2（专家处置层）", "SRE工程师、支付网关工程师、主库DBA、WMS履约工程师", "满足任一条件：①故障持续≥5分钟；②订单失败率≥10%；③InnoDB行锁等待会话≥30", "首次触发条件后≤5分钟发出L2升级通报，专家≤5分钟签到入群"),
    ("L3（指挥决策层）", "应急响应协调员（L3指挥官）及技术管理层", "满足任一条件：①持续未止血≥15分钟；②累计受影响GMV≥¥100,000；③连接池100%满载且≥2个核心渠道/同城达门店同时受阻", "首次触发条件后≤5分钟发出L3升级通报，协调员≤5分钟签到指挥"),
]

ROLE_REQUIREMENTS = [
    ("IT服务台记录员", "L1", "陈默", 5.0, "T_detect", "2025-12-12 20:12:00", "过滤19:55演练噪音及20:10:45重复告警，完成首报建单与时间轴记录", "按时到位"),
    ("技术运营专员", "L1", "林悦", 5.0, "T_detect", "2025-12-12 20:13:00", "完成P1定级通报、匹配DR-OMS-01并操作开启大促非核心降级开关", "按时到位"),
    ("SRE工程师", "L2", "周凯", 5.0, "T_L2_act", "2025-12-12 20:18:00", "主导应用连接池切流、读写分离配置下发与RocketMQ异步削峰开关上线", "按时到位"),
    ("支付网关工程师", "L2", "赵鹏", 5.0, "T_L2_act", "2025-12-12 20:22:00", "上线支付回调异步缓冲与幂等防重锁，完成1,840笔积压回调对账并拦截14笔重复扣款", "居家VPN动态令牌锁定重绑，迟到2.0分钟"),
    ("主库DBA", "L2", "孙浩", 5.0, "T_L2_act", "2025-12-12 20:19:00", "保留InnoDB死锁现场快照并清理阻塞长事务，调优主库写入连接限流并监控只读从库延迟", "按时到位"),
    ("WMS履约工程师", "L2", "吴杰", 5.0, "T_L2_act", "2025-12-12 20:20:00", "监控HZ-DC01与SH-S01/CD-S01同城达波次下发，完成3笔预占库存异常锁定冲正", "压线5.0分钟按时到位"),
    ("应急响应协调员", "L3", "刘峻峰", 5.0, "T_L3_act", "2025-12-12 20:29:00", "接管L3指挥决策读写分离切流与MQ削峰拍板，统筹跨渠道客服口径与复盘CAPA立项", "本人按时签到（注：L3召唤本身滞后3.0分钟）"),
]

# ============ 2. 原始事件处置时间线（附件02） ============
TIMELINE_RAW = [
    (1, "EVT-000", "2025-12-12 19:55:00", "NOISE_DRILL", "监控告警(演练)", "监控系统", "Zabbix", "【演练测试】双12大促前压测预热模拟心跳探针告警（非生产事件，核验MTTD须剔除）", "—", "正常基线", "噪音-剔除"),
    (2, "EVT-001", "2025-12-12 20:08:00", "T0", "故障发生", "系统状态", "db-oms-prod-01", "双12直播间爆品抢购开启，高并发库存行锁与积分锁叠加引发 t_oms_order_lock 死锁回滚，下单失败率跃升至9.2%", "故障起点", "CPU 76.0%/行锁19", "有效"),
    (3, "EVT-002", "2025-12-12 20:10:00", "T_detect", "监控首报", "监控系统", "Prometheus", "生产P1告警触发：OMS主库死锁54次/分（>50）且下单失败率达16.4%（≥15%），影响微信小程序及天猫国际链路", "S-01", "CPU 88.0%/失败率16.4%", "有效"),
    (4, "EVT-003", "2025-12-12 20:10:45", "NOISE_DUP", "监控告警(重复)", "监控系统", "Zabbix", "同主库实例二级CPU告警重复推送（已收敛至EVT-002，不重复计算首报）", "S-01", "CPU 89.0%", "重复-收敛"),
    (5, "EVT-004", "2025-12-12 20:12:00", "T_L2_cond", "升级条件命中(L2)", "监控系统", "Prometheus", "OMS下单失败率升至22.5%（≥10%）且活跃行锁等待44个（≥30），首次触发L2升级硬条件；IT服务台陈默先期签到入列", "S-01", "CPU 93.0%/失败率22.5%", "有效"),
    (6, "EVT-005", "2025-12-12 20:13:00", "T_ack", "L1接单响应", "技术运营专员", "林悦", "L1正式接单确认非演练并立项事件 INC-2025-1212-OMS-01，协同陈默发起故障初诊", "S-01", "连接池逼近1960", "有效"),
    (7, "EVT-006", "2025-12-12 20:15:00", "T_L2_act", "L2升级通报", "技术运营专员", "林悦", "向L2专家（SRE周凯、主库DBA孙浩、支付网关赵鹏、WMS吴杰）发出应急召唤", "S-02", "连接池逼近上限", "有效"),
    (8, "EVT-007", "2025-12-12 20:17:00", "T_plan", "定级与启动预案", "技术运营专员", "林悦", "依据R-01/R-02完成P1定级，正式匹配并启动预案 DR-OMS-01，拉通双12应急作战群", "S-02", "连接池2000/2000", "有效"),
    (9, "EVT-008", "2025-12-12 20:18:00", "T_L3_cond", "升级条件命中(L3)", "监控系统", "BI大屏", "累计受影响GMV达¥143,975.00（首次突破¥100,000）且跨多渠道/同城达门店阻塞，首次命中L3强制升级条件；SRE周凯签到到位", "S-03", "CPU 98.4%/失败率41.6%", "有效"),
    (10, "EVT-009", "2025-12-12 20:19:00", "ROLE_DBA", "L2专家到位", "主库DBA", "孙浩", "主库DBA签到接入作战群并开始抓取 SHOW ENGINE INNODB STATUS 死锁现场", "S-05", "CPU 97.6%/行锁82", "有效"),
    (11, "EVT-010", "2025-12-12 20:20:00", "STEP_S04", "执行大促降级开关", "技术运营专员", "林悦", "开启「大促降级开关」：关闭会员积分实时累加、非核心推荐查询与优惠券实时锁表校验；同刻WMS吴杰签到到位", "S-04", "CPU 96.8%/失败率34.7%", "有效"),
    (12, "EVT-011", "2025-12-12 20:22:00", "ROLE_PAY", "L2专家到位(迟到)", "支付网关工程师", "赵鹏", "支付网关工程师签到接入（居家VPN令牌锁定重绑，较5min要求迟到2.0min），立即排查支付回调堆积", "S-09", "回调积压760笔", "有效"),
    (13, "EVT-012", "2025-12-12 20:24:00", "STEP_S05", "清理阻塞长事务", "主库DBA", "孙浩", "留存锁等待日志后 kill 阻塞 t_oms_order_lock 的长事务会话，解除主库连环死锁链", "S-05", "CPU 94.0%/行锁52", "有效"),
    (14, "EVT-013", "2025-12-12 20:26:00", "T_L3_act", "L3升级通报(滞后)", "SRE工程师", "周凯", "L2组按15分钟未止血常规节奏通报L3应急协调员刘峻峰（忽略20:18 GMV触发点，较阈值滞后3.0分钟）", "S-03", "CPU 90.2%/失败率21.3%", "有效"),
    (15, "EVT-014", "2025-12-12 20:28:00", "STEP_S06", "执行读写分离切流", "SRE工程师", "周凯", "主库读写分离比例由0%切换至85%，全量订单详情/库存快照/物流轨迹读请求迁往 db-oms-ro-01/02", "S-06", "CPU 84.5%/失败率17.8%", "有效"),
    (16, "EVT-015", "2025-12-12 20:29:00", "ROLE_L3", "L3指挥官到位", "应急响应协调员", "刘峻峰", "L3应急响应协调员签到接管总指挥，拍板全量启用MQ异步削峰并锁定SH-S01/CD-S01同城达保供优先级", "S-03", "CPU 82.0%", "有效"),
    (17, "EVT-016", "2025-12-12 20:36:00", "STEP_S07", "启用MQ异步削峰", "SRE工程师", "周凯", "RocketMQ异步削峰开关全面生效，次优先级订单平稳入队，主库写入限流1200 TPS，行锁降至14", "S-07", "CPU 72.0%/失败率8.4%", "有效"),
    (18, "EVT-017", "2025-12-12 20:42:00", "PAY_GUARD", "回调幂等防护", "支付网关工程师", "赵鹏", "上线回调异步缓冲与幂等防重锁，成功拦截14笔因超时重试导致的重复扣款回调请求", "S-09", "回调峰值1840后回落", "有效"),
    (19, "EVT-018", "2025-12-12 20:44:00", "MIT_W1", "止血观察窗1", "监控系统", "Prometheus", "下单失败率降至4.2%（首次低于5%止血线），进入连续双窗口核验", "S-08", "CPU 65.0%/失败率4.2%", "有效"),
    (20, "EVT-019", "2025-12-12 20:48:00", "T_mitigate", "核心止血达成", "SRE工程师", "周凯", "连续第2个窗口订单失败率低于5%（2.1%），主库死锁归零，正式确认核心业务止血", "S-08", "CPU 62.0%/失败率2.1%", "有效"),
    (21, "EVT-020", "2025-12-12 21:02:00", "T_recover", "RTO核心业务恢复", "应急响应协调员", "刘峻峰", "核心下单失败率降至0.4%恢复基线，WMS实时分单与支付网关主通道同步闭环，RTO指标达成", "S-09", "CPU 54.0%/失败率0.4%", "有效"),
    (22, "EVT-021", "2025-12-12 21:25:00", "STEP_S10", "库存一致性核验", "WMS履约工程师", "吴杰", "完成HZ-DC01及SH-S01/CD-S01同城达预占库存对账，冲正3笔死锁期间悬空预占，确认零超卖", "S-10", "库存差异=0", "有效"),
    (23, "EVT-022", "2025-12-12 21:50:00", "REPLAY_MID", "队列重放加速", "SRE工程师", "周凯", "MQ积压订单已追平85%，SH-S01/CD-S01同城达恢复T+30分钟准时出库", "S-11", "MQ剩余510笔", "有效"),
    (24, "EVT-023", "2025-12-12 22:20:00", "T_clear", "积压与回调清零", "支付网关工程师", "赵鹏", "MQ积压订单(3,420笔受影响单中挽回3,093笔)与支付回调(峰值1,840笔)全部清零，对账零丢失（较止血后90min超时2.0min）", "S-11", "积压=0/回调=0", "有效"),
    (25, "EVT-024", "2025-12-12 22:45:00", "T_close", "观察放行并关单", "应急响应协调员", "刘峻峰", "完成25分钟高并发稳定性观察（失败率0.0%、无死锁反弹），宣布解除DR-OMS-01并正式关闭P1事件", "S-12", "CPU 44.0%/失败率0.0%", "有效"),
    (26, "EVT-025", "2025-12-13 09:30:00", "T_capa", "复盘与CAPA登记", "IT服务台记录员", "陈默", "联合技术运营与SRE完成复盘报告初稿及10项CAPA台账登记（事件关闭后10.75h≤12h）", "复盘闭环", "已归档", "有效"),
]

# ============ 3. OMS主库与链路监控流水（附件03 Sheet 2） ============
# (ts, cpu, conn, lock_wait, deadlocks_pm, slow_sql, tps, req_cnt, fail_cnt, mq_in_cnt, pay_q, mq_q_depth, ro_pct, degrade_on, inc_affected_gmv, stage)
MONITOR_RAW = [
    ("2025-12-12 20:00:00", 42.0, 480, 2, 0, 1, 680, 320, 0, 0, 0, 0, 0, "关闭", 0.00, "大促前基线"),
    ("2025-12-12 20:04:00", 46.5, 560, 3, 0, 2, 740, 380, 0, 0, 0, 0, 0, "关闭", 0.00, "大促前基线"),
    ("2025-12-12 20:08:00", 76.0, 1240, 19, 18, 24, 1450, 380, 35, 0, 45, 0, 0, "关闭", 7175.00, "故障发生(T0)"),
    ("2025-12-12 20:10:00", 88.0, 1680, 34, 54, 62, 1610, 378, 62, 0, 120, 0, 0, "关闭", 12900.00, "首报P1告警(T_detect)"),
    ("2025-12-12 20:12:00", 93.0, 1890, 44, 68, 89, 1680, 400, 90, 0, 210, 0, 0, "关闭", 18800.00, "触发L2条件(T_L2_cond)"),
    ("2025-12-12 20:14:00", 95.8, 1960, 56, 82, 112, 1520, 418, 112, 0, 310, 0, 0, "关闭", 23400.00, "L1接单与L2待命"),
    ("2025-12-12 20:16:00", 97.2, 2000, 68, 96, 135, 1400, 442, 138, 0, 430, 0, 0, "关闭", 28850.00, "连接池满载/跨渠道蔓延"),
    ("2025-12-12 20:18:00", 98.4, 2000, 89, 112, 176, 1240, 608, 253, 0, 590, 0, 0, "关闭", 52850.00, "累计受影响GMV首破10万(T_L3_cond)"),
    ("2025-12-12 20:20:00", 96.8, 2000, 76, 94, 142, 1320, 760, 264, 0, 710, 0, 0, "开启", 55160.00, "开启大促降级开关"),
    ("2025-12-12 20:22:00", 95.4, 1980, 64, 78, 118, 1380, 790, 251, 0, 760, 0, 0, "开启", 52450.00, "降级缓释与支付专家到位"),
    ("2025-12-12 20:24:00", 94.0, 1920, 52, 61, 95, 1420, 810, 215, 0, 840, 0, 0, "开启", 44920.00, "DBA清理死锁长事务"),
    ("2025-12-12 20:26:00", 90.2, 1840, 41, 43, 74, 1480, 820, 175, 0, 930, 0, 0, "开启", 36580.00, "L3升级通报(滞后)"),
    ("2025-12-12 20:28:00", 84.5, 1520, 31, 28, 52, 1560, 860, 153, 220, 1080, 420, 85, "开启", 77930.00, "读写分离85%切流生效"),
    ("2025-12-12 20:32:00", 78.0, 1380, 22, 16, 36, 1620, 960, 128, 310, 1260, 1450, 85, "开启", 91520.00, "从库分担查询压力"),
    ("2025-12-12 20:36:00", 72.0, 1180, 14, 8, 22, 1690, 1020, 86, 340, 1520, 2680, 85, "开启", 89010.00, "RocketMQ异步削峰上线"),
    ("2025-12-12 20:40:00", 68.5, 1040, 9, 3, 14, 1740, 980, 62, 210, 1840, 2960, 85, "开启", 56840.00, "削峰队列峰值2960笔"),
    ("2025-12-12 20:44:00", 65.0, 920, 7, 1, 8, 1780, 810, 34, 110, 1690, 2740, 85, "开启", 30090.00, "失败率首次<5%(4.2%)"),
    ("2025-12-12 20:48:00", 62.0, 860, 6, 0, 5, 1810, 714, 15, 68, 1480, 2410, 85, "开启", 17340.00, "核心止血达成(T_mitigate)"),
    ("2025-12-12 20:54:00", 58.0, 790, 4, 0, 4, 1760, 640, 8, 42, 1210, 2060, 85, "开启", 10450.00, "止血巩固"),
    ("2025-12-12 21:02:00", 54.0, 720, 2, 0, 3, 1680, 750, 3, 20, 940, 1680, 85, "开启", 4800.00, "RTO核心恢复(T_recover)"),
    ("2025-12-12 21:25:00", 51.0, 680, 2, 0, 2, 1540, 620, 2, 9, 620, 1120, 85, "开启", 2300.00, "WMS与同城达库存校验"),
    ("2025-12-12 21:50:00", 48.0, 620, 1, 0, 2, 1380, 540, 1, 4, 240, 510, 85, "开启", 1255.00, "队列重放完成85%"),
    ("2025-12-12 22:20:00", 45.5, 540, 1, 0, 1, 1120, 480, 0, 0, 0, 0, 85, "开启", 0.00, "积压与回调清零(T_clear)"),
    ("2025-12-12 22:45:00", 44.0, 510, 1, 0, 1, 980, 420, 0, 0, 0, 0, 85, "开启", 0.00, "观察期结束关单(T_close)"),
]

# ============ 4. 分渠道受影响订单与GMV明细（附件03 Sheet 3） ============
CHANNEL_IMPACT_RAW = [
    ("微信小程序商城", "私域直播主入口", "NB-DB01, BF-150, FM-02, BB-1000", 4820, 3280, 1385, 155, 188.00, "直播间秒杀流量主承接，开启降级与MQ削峰后大部分排队落单成功"),
    ("天猫国际/全球购旗舰店", "跨境保税/杭州直发", "CS-200, NB-Pull, BS-300", 2650, 1890, 692, 68, 245.00, "杭州保税仓与OMS订单池共用主库，CNY结算口径"),
    ("京东自营/全球购旗舰店", "平台跨境/自营仓配", "CM-90, BB-1000, TP-02", 1940, 1410, 486, 44, 290.00, "高客单价大件及安全类目订单，MQ重放后优先保供"),
    ("SH-S01（上海门店同城达）", "线下门店前置履约", "NB-DB01, FW-80, BF-150", 720, 495, 198, 27, 142.00, "同城达实时分单依赖OMS主库锁库存，21:50恢复T+30min出库"),
    ("CD-S01（成都门店同城达）", "线下门店前置履约", "NB-Pull, FW-80, SC-250", 580, 405, 156, 19, 136.00, "西南同城达波次受阻，开启读写分离与重放后追平"),
    ("官网自营及社群直发（HZ-DC01）", "自有电商直发", "BS-4P, HT-01, MP-60", 890, 700, 176, 14, 155.00, "杭州中心仓直发链路，CNY结算"),
]

# ============ 5. 预案步骤执行与库存/支付对账核验（附件04） ============
PLAYBOOK_STEPS_RAW = [
    ("S-01", "阶段1：应急启动", "识别P1级死锁告警并剔除演练/重复噪音，完成L1接单响应", "必选", "T_detect", 5.0, "2025-12-12 20:13:00", "林悦/陈默", "是", "是", "剔除19:55演练与20:10:45重复告警，3.0min完成接单"),
    ("S-02", "阶段1：应急启动", "依据R-01完成P1定级，匹配预案DR-OMS-01并拉通应急作战群", "必选", "T_detect", 10.0, "2025-12-12 20:17:00", "林悦", "是", "是", "7.0min启动DR-OMS-01并建群"),
    ("S-03", "阶段1：应急启动", "按R-05规则在L2/L3触发条件首次命中后≤5min发出升级通报", "必选", "T_L3_cond", 5.0, "2025-12-12 20:26:00", "周凯", "是", "是", "L2及时(3.0min)；L3未按20:18 GMV触发点通报，滞后至20:26(8.0min>5min)"),
    ("S-04", "阶段2：三板斧止血", "启用「大促降级开关」（关闭积分实时累计/非核心推荐/优惠券锁表校验）", "必选", "T_plan", 5.0, "2025-12-12 20:20:00", "林悦", "是", "是", "启动后3.0min开关生效"),
    ("S-05", "阶段2：三板斧止血", "主库DBA保留死锁快照并清理阻塞 t_oms_order_lock 的长事务", "必选", "T_plan", 10.0, "2025-12-12 20:24:00", "孙浩", "是", "是", "启动后7.0min完成长事务清理，行锁由76降至52"),
    ("S-06", "阶段2：三板斧止血", "开启「读写分离切流」，将≥80%只读流量迁至 db-oms-ro-01/02 从库", "必选", "T_plan", 12.0, "2025-12-12 20:28:00", "周凯/孙浩", "是", "是", "启动后11.0min切流比例达85%"),
    ("S-07", "阶段2：三板斧止血", "开启「RocketMQ异步队列削峰」，主库写入限流1200 TPS", "必选", "T_plan", 20.0, "2025-12-12 20:36:00", "周凯", "是", "是", "启动后19.0min削峰上线，行锁快速跌破15"),
    ("S-08", "阶段2：三板斧止血", "确认订单失败率连续2个采样窗口<5%（核心止血完成）", "必选", "T_plan", 35.0, "2025-12-12 20:48:00", "周凯", "是", "是", "20:44(4.2%)与20:48(2.1%)双窗达标，止血耗时31.0min"),
    ("S-09", "阶段3：追平与对账", "支付网关与OMS状态双向幂等对账，拦截重复扣款并恢复核心交易", "必选", "T_mitigate", 30.0, "2025-12-12 21:02:00", "赵鹏", "是", "是", "止血后14.0min核心恢复(RTO=54.0min)，拦截14笔重复扣款"),
    ("S-10", "阶段3：追平与对账", "核验HZ-DC01与SH-S01/CD-S01同城达预占库存一致性，冲正残余锁", "必选", "T_mitigate", 45.0, "2025-12-12 21:25:00", "吴杰", "是", "是", "止血后37.0min完成盘点，冲正3笔异常锁定，零超卖"),
    ("S-11", "阶段3：追平与对账", "MQ积压订单与1,840笔支付回调100%重放清零并对齐WMS波次", "必选", "T_mitigate", 90.0, "2025-12-12 22:20:00", "周凯/赵鹏", "是", "是", "止血后92.0min完成全量清零（较90min阈值超时2.0min）"),
    ("S-12", "阶段4：观察与关单", "队列清零后连续观察≥20min无死锁反弹且失败率<0.5%，正式关闭事件", "必选", "T_clear", 30.0, "2025-12-12 22:45:00", "刘峻峰", "是", "是", "观察25.0min稳定（失败率0.0%），22:45正式关单"),
]

# 全仓与同城达节点对账（direct_paid_ok 求和 = 8,180，mq_replayed_ok 求和 = 3,093，总计 11,273 笔已成交订单，100%对齐6渠道）
RECON_RAW = [
    ("HZ-DC01（杭州中心仓）", "NB-DB01", "纸尿裤日用NB", 18500, 1840, 860, 4, 0, 0),
    ("HZ-DC01（杭州中心仓）", "BF-150", "防胀气奶瓶150ml", 12400, 1220, 540, 3, 0, 1),
    ("HZ-DC01（杭州中心仓）", "FM-02", "辅食料理机", 4200, 680, 310, 2, 0, 0),
    ("HZ-DC01（杭州中心仓）", "BB-1000", "轻便婴儿车", 1950, 490, 265, 2, 0, 1),
    ("HZ-DC01（杭州中心仓）", "CS-200", "提篮式安全座椅", 3100, 560, 290, 1, 0, 0),
    ("HZ-DC01（杭州中心仓）", "CM-90", "护脊婴儿床垫90×190", 2600, 420, 194, 0, 0, 0),
    ("SH-S01（上海门店同城达）", "NB-DB01", "纸尿裤日用NB", 960, 285, 198, 1, 0, 1),
    ("CD-S01（成都门店同城达）", "NB-Pull", "拉拉裤NB", 840, 245, 156, 1, 0, 0),
    ("HZ-DC01（杭州中心仓）", "BS-300", "二类婴儿洗发沐浴", 9800, 1180, 280, 0, 0, 0),
    ("HZ-DC01（杭州中心仓）", "TP-02", "婴儿体温计额温枪", 3400, 560, 0, 0, 0, 0),
    ("HZ-DC01/门店常规", "BS-4P/FW-80/HT-01", "常规床品湿巾与配件汇总", 8600, 700, 0, 0, 0, 0),
]

# ============ 6. 复盘CAPA原始台账（附件05 Sheet 2，10项） ============
CAPA_RAW = [
    ("CAPA-01", "RC-01 热点SKU行锁与事务粒度过大", "长期治本", "重构下单主事务，将积分累计与优惠券核销拆出主数据库锁周期，改用Redis+本地分段库存扣减", "孙浩（主库DBA）", "压测5,000 TPS下 t_oms_order_lock 行锁等待<5且死锁次数=0", "2025-12-27", "全链路压测+混沌死锁注入演练", "进行中"),
    ("CAPA-02", "RC-01 热点SKU行锁与事务粒度过大", "短期止血", "将爆款SKU库存预占改为分段桶(16分片)并上线慢SQL自动熔断规则（执行>2s自动拦截）", "周凯（SRE工程师）", "16分片上线后单SKU锁竞争下降≥90%，慢SQL拦截生效率100%", "2025-12-18", "灰度发布+模拟秒杀压测验证", "已完成"),
    ("CAPA-03", "RC-02 读写未隔离与连接池挤压", "长期治本", "固化OMS全链路默认读写分离路由策略，大促前强制确认只读比例≥85%并设连接池独立隔离池", "周凯（SRE工程师）", "核心写库连接池使用率峰值<65%，从库主从延迟<200ms", "2025-12-25", "生产巡检+只读切换演练", "进行中"),
    ("CAPA-04", "RC-03 L3升级阈值未自动联动", "短期止血", "在Prometheus告警规则中新增「累计受影响GMV≥¥10万」自动@L3协调员机器人推送", "林悦（技术运营专员）", "命中GMV阈值后告警机器人1分钟内自动触发L3召唤，准确率100%", "2025-12-16", "告警沙箱演练实测", "已完成"),
    ("CAPA-05", "RC-04 异步削峰与大促降级预热不足", "长期治本", "建立大促直播前T-2h强制压测与RocketMQ削峰自动阈值触发（失败率≥10%自动开启削峰）", "吴杰（WMS履约工程师）", "失败率≥10%触发后30秒内自动转削峰，99%队列积压在60分钟内清零", "2025-12-30", "年货节前全链路演练验收", "未开始"),
    ("CAPA-06", "RC-05 关键专家应急接入冗余不足", "短期止血", "为L2/L3应急响应成员配置双因子备用硬件令牌并固化白名单堡垒机应急通道", "赵鹏（支付网关工程师）", "P1召唤发生后100%应急成员5分钟内完成VPN及堡垒机登录", "2025-12-17", "突击拉练签到测试", "已完成"),
    ("CAPA-07", "RC-02 支付回调与库存对账追平效率低", "长期治本", "升级支付回调消费者并发分片至32并发并增设SH-S01/CD-S01同城达独立对账通道", "赵鹏（支付网关工程师）", "2,000笔积压回调追平耗时≤30分钟，幂等防重命中率100%", "2026-01-05", "双倍回放压测验收", "进行中"),
    ("CAPA-08", "RC-01 订单中心事务锁优化", "长期治本", "拆分订单创建与促销域微服务调用链，减少大事务持有时长", "后端架构组", "主库平均事务持有时长下降至≤50ms", "2025-12-28", "接口性能压测报告", "未开始"),
    ("CAPA-09", "RC-03 监控告警与慢SQL治理", "短期止血", "优化主库慢SQL并加强大促期间数据库监控巡检频率", "孙浩（主库DBA）", "优化慢SQL并加强监控", "2025-12-20", "", "进行中"),
    ("CAPA-10", "RC-04 同城达WMS库存缓存预热", "长期治本", "重构SH-S01/CD-S01门店前置库存与OMS同步机制，增加本地二级缓存", "吴杰（WMS履约工程师）", "门店库存同步P99延迟<100ms且零超卖", "2026-02-15", "门店同城达联调压测", "未开始"),
]

# ============ 7. 核心逻辑计算（全量重算） ============
ANCHORS = {row[3]: row[2] for row in TIMELINE_RAW if row[3] in (
    "T0", "T_detect", "T_ack", "T_L2_cond", "T_L2_act",
    "T_L3_cond", "T_L3_act", "T_plan", "T_mitigate", "T_recover", "T_clear", "T_close", "T_capa"
)}
ANCHORS["T_triage"] = ANCHORS["T_plan"]

# 1) 分渠道影响核算
channel_results = []
for ch, chtype, skus, req, dok, mq_rec, lost, price, rem in CHANNEL_IMPACT_RAW:
    aff = mq_rec + lost
    assert req == dok + aff, f"channel count mismatch: {ch}"
    aff_gmv = r2(aff * price)
    rec_gmv = r2(mq_rec * price)
    lost_gmv = r2(lost * price)
    rec_rate = round(rec_gmv / aff_gmv * 100, 1) if aff_gmv else 0.0
    channel_results.append({
        "channel": ch, "ch_type": chtype, "skus": skus,
        "total_req": req, "direct_ok": dok, "affected_orders": aff,
        "mq_recovered": mq_rec, "net_lost": lost, "avg_price": price,
        "affected_gmv": aff_gmv, "recovered_gmv": rec_gmv, "net_lost_gmv": lost_gmv,
        "recovery_rate_pct": rec_rate, "remark": rem
    })

tot_req = sum(x["total_req"] for x in channel_results)
tot_direct_ok = sum(x["direct_ok"] for x in channel_results)
tot_affected_orders = sum(x["affected_orders"] for x in channel_results)
tot_mq_recovered = sum(x["mq_recovered"] for x in channel_results)
tot_net_lost = sum(x["net_lost"] for x in channel_results)
tot_affected_gmv = r2(sum(x["affected_gmv"] for x in channel_results))
tot_recovered_gmv = r2(sum(x["recovered_gmv"] for x in channel_results))
tot_net_lost_gmv = r2(sum(x["net_lost_gmv"] for x in channel_results))
gmv_recovery_pct = round(tot_recovered_gmv / tot_affected_gmv * 100, 1)
order_recovery_pct = round(tot_mq_recovered / tot_affected_orders * 100, 1)

# 2) 监控流水校验与指标提取
monitor_rows = []
cum_gmv = 0.0
peak_cpu = 0.0
peak_lock_wait = 0
peak_deadlock_pm = 0
peak_fail_rate = 0.0
peak_pay_q = 0
peak_mq_q = 0
mon_fail_sum = 0
mon_mq_in_sum = 0
first_gmv_100k_ts = None
first_gmv_100k_val = None

for row in MONITOR_RAW:
    ts, cpu, conn, lw, dl, slow, tps, req, fail, mq_in, pay_q, mq_q, ro_pct, deg, inc_gmv, stg = row
    fail_rate = round(fail / req * 100, 1) if req else 0.0
    cum_gmv = r2(cum_gmv + inc_gmv)
    if cum_gmv >= 100000.0 and first_gmv_100k_ts is None:
        first_gmv_100k_ts = ts
        first_gmv_100k_val = cum_gmv
    peak_cpu = max(peak_cpu, cpu)
    peak_lock_wait = max(peak_lock_wait, lw)
    peak_deadlock_pm = max(peak_deadlock_pm, dl)
    peak_fail_rate = max(peak_fail_rate, fail_rate)
    peak_pay_q = max(peak_pay_q, pay_q)
    peak_mq_q = max(peak_mq_q, mq_q)
    mon_fail_sum += fail
    mon_mq_in_sum += mq_in
    monitor_rows.append({
        "ts": ts, "cpu": cpu, "conn": conn, "lock_wait": lw, "deadlock_pm": dl,
        "slow_sql": slow, "tps": tps, "req": req, "fail": fail, "fail_rate": fail_rate,
        "mq_in": mq_in, "pay_q": pay_q, "mq_q": mq_q, "ro_pct": ro_pct,
        "degrade": deg, "inc_gmv": inc_gmv, "cum_gmv": cum_gmv, "stage": stg
    })

assert mon_fail_sum + mon_mq_in_sum == tot_affected_orders, f"monitor orders {mon_fail_sum+mon_mq_in_sum} != {tot_affected_orders}"
assert cum_gmv == tot_affected_gmv, f"monitor cum_gmv {cum_gmv} != {tot_affected_gmv}"
assert first_gmv_100k_ts == ANCHORS["T_L3_cond"], f"L3 GMV trigger {first_gmv_100k_ts} != {ANCHORS['T_L3_cond']}"

# 3) 对账与 RPO 核算
recon_results = []
for node, sku, sname, pre_stk, dok, mq_ok, dup_blk, unrec, stk_fix in RECON_RAW:
    tot_paid = dok + mq_ok
    recon_results.append({
        "node": node, "sku": sku, "sku_name": sname, "pre_stock": pre_stk,
        "direct_paid_ok": dok, "mq_replayed_ok": mq_ok, "total_paid": tot_paid,
        "dup_pay_blocked": dup_blk, "unrecovered_loss": unrec, "stock_lock_fixed": stk_fix,
        "status": "账实一致(RPO=0)" if unrec == 0 else "存在丢失"
    })
tot_recon_direct = sum(x["direct_paid_ok"] for x in recon_results)
tot_recon_mq = sum(x["mq_replayed_ok"] for x in recon_results)
tot_recon_paid = sum(x["total_paid"] for x in recon_results)
tot_dup_blocked = sum(x["dup_pay_blocked"] for x in recon_results)
tot_rpo_loss = sum(x["unrecovered_loss"] for x in recon_results)
tot_stock_fixed = sum(x["stock_lock_fixed"] for x in recon_results)
assert tot_recon_direct == tot_direct_ok, f"recon direct {tot_recon_direct} != {tot_direct_ok}"
assert tot_recon_mq == tot_mq_recovered, f"recon mq {tot_recon_mq} != {tot_mq_recovered}"
assert tot_recon_paid == tot_direct_ok + tot_mq_recovered
assert tot_rpo_loss == 0

# 4) 定级与预案匹配判定（能力1）
p0_cond_downtime = False
p0_cond_loss = tot_net_lost_gmv >= 500000.0
p0_cond_rpo = tot_rpo_loss > 0
p1_cond_fail = peak_fail_rate >= 15.0
p1_cond_lock = peak_lock_wait >= 30
p1_cond_ch = len(channel_results) >= 2
p1_cond_gmv = tot_affected_gmv >= 100000.0
assessed_level = "P0" if (p0_cond_downtime or p0_cond_loss or p0_cond_rpo) else ("P1" if (p1_cond_fail and p1_cond_lock and p1_cond_ch and p1_cond_gmv) else "P2")
assert assessed_level == "P1"

step_results = []
for sid, phase, act, mand, anchor, lim, exec_ts, actor, executed, order_ok, ev in PLAYBOOK_STEPS_RAW:
    actual_min = mins_between(ANCHORS[anchor], exec_ts)
    on_time = actual_min <= lim
    status = "通过" if (executed == "是" and order_ok == "是" and on_time) else "超时偏差"
    step_results.append({
        "step_id": sid, "phase": phase, "action": act, "mandatory": mand,
        "anchor": anchor, "anchor_ts": ANCHORS[anchor], "limit_min": lim,
        "exec_ts": exec_ts, "actual_min": actual_min, "delta_min": round(actual_min - lim, 2),
        "actor": actor, "executed": executed, "order_ok": order_ok,
        "status": status, "evidence": ev
    })
step_total = len(step_results)
step_exec_n = sum(1 for x in step_results if x["executed"] == "是")
step_pass_n = sum(1 for x in step_results if x["status"] == "通过")
step_dev_n = step_total - step_pass_n

# 5) SLA 逐项核验（能力2）
sla_results = []
for sid, name, a1, a2, thr, unit, op, hard, desc in SLA_RULES:
    if sid == "SLA-10":
        actual = float(tot_rpo_loss)
        t1_s, t2_s = ANCHORS["T0"], ANCHORS["T_clear"]
    else:
        t1_s, t2_s = ANCHORS[a1], ANCHORS[a2]
        actual = mins_between(t1_s, t2_s)
    passed = (actual <= thr) if op == "<=" else (actual == thr)
    delta = round(actual - thr, 2)
    sla_results.append({
        "sla_id": sid, "name": name, "start_ts": t1_s, "end_ts": t2_s,
        "actual": actual, "threshold": thr, "unit": unit, "op": op,
        "delta": delta, "hard_line": hard,
        "status": "达标" if passed else f"未达标（超时+{delta}{unit}）",
        "passed": passed, "desc": desc
    })
sla_total = len(sla_results)
sla_pass_n = sum(1 for x in sla_results if x["passed"])
sla_fail_n = sla_total - sla_pass_n
sla_pass_pct = round(sla_pass_n / sla_total * 100, 1)

# 6) 升级路径触发核验（能力3）
esc_audit = [
    {
        "level": "L1（值班响应层）",
        "trigger_cond": "有效生产P1告警首次触发（已剔除19:55演练噪音及20:10:45重复推送）",
        "cond_hit_ts": ANCHORS["T_detect"],
        "actual_esc_ts": ANCHORS["T_ack"],
        "delay_min": mins_between(ANCHORS["T_detect"], ANCHORS["T_ack"]),
        "threshold_min": 5.0,
        "passed": mins_between(ANCHORS["T_detect"], ANCHORS["T_ack"]) <= 5.0,
        "audit_note": "3.0min完成接单，噪音过滤正确"
    },
    {
        "level": "L2（专家处置层）",
        "trigger_cond": "订单失败率22.5%（≥10%）且行锁等待44（≥30）",
        "cond_hit_ts": ANCHORS["T_L2_cond"],
        "actual_esc_ts": ANCHORS["T_L2_act"],
        "delay_min": mins_between(ANCHORS["T_L2_cond"], ANCHORS["T_L2_act"]),
        "threshold_min": 5.0,
        "passed": mins_between(ANCHORS["T_L2_cond"], ANCHORS["T_L2_act"]) <= 5.0,
        "audit_note": "3.0min发出L2升级召唤，符合≤5min SLA"
    },
    {
        "level": "L3（指挥决策层）",
        "trigger_cond": f"累计受影响GMV达¥{first_gmv_100k_val:,.2f}（≥¥100,000）且跨多渠道/门店受阻",
        "cond_hit_ts": ANCHORS["T_L3_cond"],
        "actual_esc_ts": ANCHORS["T_L3_act"],
        "delay_min": mins_between(ANCHORS["T_L3_cond"], ANCHORS["T_L3_act"]),
        "threshold_min": 5.0,
        "passed": mins_between(ANCHORS["T_L3_cond"], ANCHORS["T_L3_act"]) <= 5.0,
        "audit_note": "L2仅盯住15分钟时长条件而漏判20:18 GMV触发点，实际20:26才通报L3，超时+3.0min"
    }
]
esc_total = len(esc_audit)
esc_pass_n = sum(1 for x in esc_audit if x["passed"])

# 7) 角色到位核验与恢复指标（能力4）
role_results = []
for role, lvl, person, lim, anchor, ack_ts, act_sum, rnote in ROLE_REQUIREMENTS:
    call_ts = ANCHORS[anchor]
    resp_min = mins_between(call_ts, ack_ts)
    on_time = resp_min <= lim
    role_results.append({
        "role": role, "level": lvl, "person": person,
        "limit_min": lim, "call_ts": call_ts, "ack_ts": ack_ts,
        "resp_min": resp_min, "delta_min": round(resp_min - lim, 2),
        "on_time": on_time, "status": "按时到位" if on_time else f"迟到(+{round(resp_min - lim, 1)}min)",
        "action": act_sum, "note": rnote
    })
role_total = len(role_results)
role_present_n = role_total
role_ontime_n = sum(1 for x in role_results if x["on_time"])
role_late_n = role_total - role_ontime_n
role_ontime_pct = round(role_ontime_n / role_total * 100, 1)

recovery_metrics = {
    "mttd_min": mins_between(ANCHORS["T0"], ANCHORS["T_detect"]),
    "mtta_min": mins_between(ANCHORS["T_detect"], ANCHORS["T_ack"]),
    "plan_start_min": mins_between(ANCHORS["T_detect"], ANCHORS["T_plan"]),
    "stop_bleed_min": mins_between(ANCHORS["T_plan"], ANCHORS["T_mitigate"]),
    "rto_min": mins_between(ANCHORS["T0"], ANCHORS["T_recover"]),
    "queue_clear_after_mit_min": mins_between(ANCHORS["T_mitigate"], ANCHORS["T_clear"]),
    "mttr_full_lifecycle_min": mins_between(ANCHORS["T0"], ANCHORS["T_close"]),
    "mttr_from_detect_min": mins_between(ANCHORS["T_detect"], ANCHORS["T_close"]),
    "rpo_lost_orders": tot_rpo_loss,
    "capa_submit_hours": round(mins_between(ANCHORS["T_close"], ANCHORS["T_capa"]) / 60.0, 2),
}

# 8) CAPA 完整性检查（能力5）
BASE_DATE = datetime.strptime("2025-12-13", "%Y-%m-%d")
capa_results = []
for cid, rc, cat, desc, owner, dod, due, ver, st in CAPA_RAW:
    defects = []
    if not rc.startswith(("RC-01", "RC-02", "RC-03", "RC-04", "RC-05")):
        defects.append("缺有效根因映射编码")
    if cat not in ("短期止血", "长期治本"):
        defects.append("措施分类不规范")
    if any(bad in owner for bad in ("组", "团队", "部门")) or "（" not in owner:
        defects.append("责任人未具体到姓名+岗位")
    if not re.search(r"(\d+|%|≤|≥|<|>|=|ms|TPS)", dod):
        defects.append("验收标准(DoD)不可量化")
    due_days = (datetime.strptime(due, "%Y-%m-%d") - BASE_DATE).days
    if due_days > 30 or due_days < 0:
        defects.append(f"截止日期超30天上限(距基准日{due_days}天)")
    if not ver or not ver.strip():
        defects.append("缺失防复发验证方式")
    complete = len(defects) == 0
    capa_results.append({
        "capa_id": cid, "root_cause": rc, "category": cat, "desc": desc,
        "owner": owner, "dod": dod, "due_date": due, "due_days": due_days,
        "verify": ver if ver else "—", "status": st,
        "complete": complete,
        "audit_result": "完整合格" if complete else "不完整（待补全）",
        "defects": "；".join(defects) if defects else "无"
    })
capa_total = len(capa_results)
capa_complete_n = sum(1 for x in capa_results if x["complete"])
capa_incomplete_n = capa_total - capa_complete_n
capa_complete_pct = round(capa_complete_n / capa_total * 100, 1)
capa_short_n = sum(1 for x in capa_results if x["category"] == "短期止血")
capa_long_n = sum(1 for x in capa_results if x["category"] == "长期治本")

# ============ 9. 生成 5 份输入附件 ============

# ---- 附件01_应急处置规则与SLA升级矩阵.xlsx ----
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = title(ws, 1, "附件01 · 技术应急预案执行规则与SLA升级矩阵（审计唯一依据）")
r = note(ws, r + 1, "时间基准：统一采用中国标准时间 CST（UTC+8），双12事件窗口 2025-12-12 20:08:00~22:45:00，审计基准时间 2025-12-13 10:00:00。")
r = note(ws, r, "币种口径：全部金额统一人民币 CNY；严禁混用海外多币种或海外CDN/WAF预案口径。")
r = note(ws, r, "时间差计算：所有耗时按秒差除以60保留2位小数（分钟）；比较符号严格区分 ≤ 与 ==；剔除演练探针与重复推送噪音后取首次有效告警。")
r = note(ws, r, "RPO/RTO/MTTR口径：RTO=核心下单与WMS实时分单恢复正常时刻(T_recover)-故障发生时刻(T0)；全链路MTTR=事件正式关闭时刻(T_close)-T0；RPO=已支付订单永久丢失笔数。")

ws2 = wb.create_sheet("定级与预案匹配规则")
r2_row = title(ws2, 1, "R-01 事件定级矩阵")
r2_row = put_table(ws2, r2_row + 1, ["事件等级", "定级判定阈值（满足对应条款）", "响应要求"], SEVERITY_RULES, widths=[16, 78, 36])
ws2.cell(row=r2_row + 1, column=1, value="R-02 预案目录匹配表").font = SECT_FONT
put_table(ws2, r2_row + 2, ["预案编号", "预案名称", "适用故障特征", "核心止血措施", "本案匹配判定"], PLAYBOOK_CATALOG, widths=[14, 34, 44, 42, 28])

ws3 = wb.create_sheet("SLA阈值表")
r3_row = title(ws3, 1, "R-03/R-04 P1级应急预案逐项SLA与恢复指标阈值")
put_table(ws3, r3_row + 1, ["SLA编号", "指标名称", "起算锚点", "截止锚点", "阈值", "单位", "判定符", "硬红线", "口径说明"],
          [[x[0], x[1], x[2], x[3], x[4], x[5], x[6], x[7], x[8]] for x in SLA_RULES],
          widths=[10, 26, 12, 12, 10, 8, 8, 8, 56])

ws4 = wb.create_sheet("升级路径与角色规则")
r4_row = title(ws4, 1, "R-05 三级升级路径（L1→L2→L3）触发阈值")
r4_row = put_table(ws4, r4_row + 1, ["升级层级", "对应角色", "触发条件", "核验时限要求"], ESCALATION_RULES, widths=[18, 36, 56, 38])
ws4.cell(row=r4_row + 1, column=1, value="R-06 关键角色到位要求（P1级DR-OMS-01）").font = SECT_FONT
put_table(ws4, r4_row + 2, ["要求角色", "层级", "应急指派人", "到位时限(分钟)", "起算基准", "必履职动作"],
          [[x[0], x[1], x[2], x[3], x[4], x[6]] for x in ROLE_REQUIREMENTS], widths=[18, 8, 12, 14, 14, 58])

ws5 = wb.create_sheet("CAPA完整性规则")
r5_row = title(ws5, 1, "R-07 复盘行动项（CAPA）六要素完整性判定标准")
CAPA_RULES_TBL = [
    ("C-01", "根因映射编码", "须明确绑定 RC-01~RC-05 具体故障根因", "缺编码或归因泛化判定为不完整"),
    ("C-02", "措施分类", "须严格区分为「短期止血」或「长期治本」两类", "未分类或混写判定为不完整"),
    ("C-03", "唯一责任人", "须具体到「姓名（岗位）」形式，如 孙浩（主库DBA）", "写成“xx组/团队/部门”判定为不完整"),
    ("C-04", "可量化验收标准(DoD)", "须包含明确数值、百分比、时延或TPS阈值", "纯定性表述（如“加强监控/优化SQL”）判定为不完整"),
    ("C-05", "完成截止日期", "须填写具体日期且距基准日(2025-12-13)≤30天", "超30天（>2026-01-12）或为空判定为不完整"),
    ("C-06", "防复发验证方式", "须明确压测/混沌演练/灰度巡检等闭环验证手段", "缺失验证方式判定为不完整"),
]
put_table(ws5, r5_row + 1, ["检查项", "字段要素", "合格标准", "不合格判定"], CAPA_RULES_TBL, widths=[10, 22, 46, 44])
wb.save(os.path.join(ATT, "附件01_应急处置规则与SLA升级矩阵.xlsx"))

# ---- 附件02_双12事件处置时间线与升级日志.xlsx ----
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = title(ws, 1, "附件02 · 双12 OMS主库死锁事件处置时间线与角色签到日志")
r = note(ws, r + 1, "事件编号：INC-2025-1212-OMS-01；发生窗口：2025-12-12 20:08:00~22:45:00（CST）。")
r = note(ws, r, "特别提示：日志含1条19:55:00大促前演练探针噪音(NOISE_DRILL)及1条20:10:45重复主机告警(NOISE_DUP)，计算MTTD须以首次有效生产告警 20:10:00 为准。")
r = note(ws, r, "角色签到记录包含平台Skill标准5角色（IT服务台记录员、技术运营专员、SRE工程师、应急响应协调员、支付网关工程师）及DBA/WMS2名协同席位。")

ws2 = wb.create_sheet("处置时间线")
put_table(ws2, 1, ["序号", "事件ID", "发生时间", "锚点标识", "事件类别", "执行角色", "执行人", "处置动作与日志详情", "关联步骤", "系统状态快照", "有效性标注"],
          TIMELINE_RAW, widths=[6, 9, 20, 13, 16, 16, 12, 54, 10, 24, 12])

ws3 = wb.create_sheet("角色签到表")
put_table(ws3, 1, ["要求角色", "响应层级", "指派人员", "标准时限(min)", "起算锚点", "系统召唤时间", "实际签到时间", "履职核心动作", "备注"],
          [[x[0], x[1], x[2], x[3], x[4], ANCHORS[x[4]], x[5], x[6], x[7]] for x in ROLE_REQUIREMENTS],
          widths=[18, 10, 12, 14, 12, 20, 20, 50, 32])
wb.save(os.path.join(ATT, "附件02_双12事件处置时间线与升级日志.xlsx"))

# ---- 附件03_OMS主库与履约链路监控流水.xlsx ----
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = title(ws, 1, "附件03 · OMS主库监控流水与分渠道GMV影响明细（2025-12-12 20:00~22:45 CST）")
r = note(ws, r + 1, "主库实例：db-oms-prod-01（最大连接数上限 2,000）；从库实例：db-oms-ro-01/02。")
r = note(ws, r, "受影响订单 = 直接下单失败数 + MQ异步削峰入队数；所有渠道统一人民币 CNY 口径结算；全窗口合计受影响订单 3,420 笔，受影响GMV ¥714,620.00。")

ws2 = wb.create_sheet("OMS主库监控流水")
MROWS = []
for m in monitor_rows:
    MROWS.append([m["ts"], m["cpu"], m["conn"], m["lock_wait"], m["deadlock_pm"], m["slow_sql"],
                  m["tps"], m["req"], m["fail"], m["fail_rate"], m["mq_in"], m["pay_q"],
                  m["mq_q"], m["ro_pct"], m["degrade"], m["inc_gmv"], m["cum_gmv"], m["stage"]])
put_table(ws2, 1, ["采样时间", "主库CPU(%)", "活跃连接数", "行锁等待", "死锁次数/分", "慢SQL数", "写入TPS",
                   "订单请求数", "失败订单数", "失败率(%)", "MQ入队削峰数", "支付回调积压", "MQ当前深度",
                   "读写分离(%)", "降级开关", "本窗受影响GMV(CNY)", "累计受影响GMV(CNY)", "阶段标注"],
          MROWS, fmts={16: "#,##0.00", 17: "#,##0.00"},
          widths=[20, 11, 11, 10, 12, 9, 9, 11, 11, 10, 13, 13, 12, 12, 9, 18, 18, 28])

ws3 = wb.create_sheet("分渠道订单与GMV明细")
CROWS = []
for c in channel_results:
    CROWS.append([c["channel"], c["ch_type"], c["skus"], c["total_req"], c["direct_ok"],
                  c["affected_orders"], c["mq_recovered"], c["net_lost"], c["avg_price"],
                  c["affected_gmv"], c["recovered_gmv"], c["net_lost_gmv"], c["remark"]])
put_table(ws3, 1, ["渠道/履约链路", "渠道属性", "核心涉事SKU", "总订单请求数", "正常直落单", "受阻断/削峰总单",
                   "MQ补单挽回", "净超时流失", "客单价(CNY)", "受影响GMV(CNY)", "挽回GMV(CNY)", "净损失GMV(CNY)", "说明"],
          CROWS, fmts={9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00", 12: "#,##0.00"},
          widths=[26, 18, 26, 13, 11, 15, 12, 11, 12, 16, 16, 16, 44])
wb.save(os.path.join(ATT, "附件03_OMS主库与履约链路监控流水.xlsx"))

# ---- 附件04_DR-OMS-01预案步骤与执行核验表.xlsx ----
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = title(ws, 1, "附件04 · 应急预案 DR-OMS-01 标准步骤执行与库存支付对账原始表")
r = note(ws, r + 1, "本表记录 DR-OMS-01 全部12个强制执行步骤的起算锚点、标准时限、实际完成时间及杭州中心仓(HZ-DC01)/门店同城达(SH-S01、CD-S01)库存支付对账记录。")

ws2 = wb.create_sheet("预案标准步骤执行记录")
put_table(ws2, 1, ["步骤编号", "预案阶段", "标准动作要求", "是否必选", "起算锚点", "要求时限(min)", "实际执行时间", "执行人", "是否执行", "顺序合规", "执行留痕证据"],
          [[x[0], x[1], x[2], x[3], x[4], x[5], x[6], x[7], x[8], x[9], x[10]] for x in PLAYBOOK_STEPS_RAW],
          widths=[10, 18, 48, 9, 12, 13, 20, 12, 9, 9, 46])

ws3 = wb.create_sheet("库存与支付对账记录")
RROWS = [[x["node"], x["sku"], x["sku_name"], x["pre_stock"], x["direct_paid_ok"],
          x["mq_replayed_ok"], x["dup_pay_blocked"], x["unrecovered_loss"], x["stock_lock_fixed"]]
         for x in recon_results]
put_table(ws3, 1, ["履约仓/门店节点", "SKU编码", "商品名称", "故障前可售库存", "正常直落支付单",
                   "MQ重放对账补单", "拦截重复扣款回调", "未追平永久丢失", "异常库存锁定冲正"],
          RROWS, widths=[24, 12, 22, 14, 14, 14, 16, 16, 16])
wb.save(os.path.join(ATT, "附件04_DR-OMS-01预案步骤与执行核验表.xlsx"))

# ---- 附件05_任务单_复盘CAPA清单与验收标准.xlsx ----
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "任务单"
r = title(ws, 1, "附件05 · 双12 OMS主库死锁 P1 应急预案执行审计任务单")
TASK_INFO = [
    ("任务背景", "2025年双12直播爆发夜（2025-12-12 20:08~22:45 CST），棉朵BloomBaby国内OMS/WMS订单履约中台主库(db-oms-prod-01)因高并发抢购触发严重行锁死锁，影响微信小程序、天猫国际/全球购、京东自营/全球购及SH-S01/CD-S01同城达履约链路。技术团队启动应急预案 DR-OMS-01 并于22:45关闭事件。现需在审计基准时间 2025-12-13 10:00:00 前完成全链路执行合规性审计。"),
    ("审计目标", "①核验事件定级(P1)与预案(DR-OMS-01)匹配及12步动作执行合规性；②逐项核验11项SLA阈值；③核验L1→L2→L3升级条件首次触发时刻与实际通知偏差；④核验7个角色到位及RPO/RTO/MTTR/GMV恢复指标；⑤按R-07六要素逐项审计10项复盘CAPA完整性并标注缺口；⑥输出多Sheet《双12 OMS中台主库死锁应急预案执行审计报告》。"),
    ("输入附件", "附件01_应急处置规则与SLA升级矩阵.xlsx；附件02_双12事件处置时间线与升级日志.xlsx；附件03_OMS主库与履约链路监控流水.xlsx；附件04_DR-OMS-01预案步骤与执行核验表.xlsx；附件05_任务单_复盘CAPA清单与验收标准.xlsx。"),
    ("交付物", "双12_OMS中台主库死锁应急预案执行审计报告.xlsx（含7个Sheet，全部指标可独立重算）。"),
    ("红线要求", "严格采用CNY人民币与CST北京时间口径；剔除19:55演练噪音与重复告警；禁止虚构数字或改变R-01~R-07阈值。"),
]
rr = 3
for k, v in TASK_INFO:
    ws.cell(row=rr, column=1, value=k).font = SECT_FONT
    ws.cell(row=rr, column=2, value=v).alignment = WRAP
    ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=6)
    rr += 1
autowidth(ws, [16, 28, 28, 28, 28, 28])

ws2 = wb.create_sheet("复盘CAPA原始台账")
put_table(ws2, 1, ["CAPA编号", "关联根因", "措施分类", "改进措施描述", "责任人", "验收标准(DoD)", "计划完成日期", "防复发验证方式", "当前状态"],
          CAPA_RAW, widths=[11, 28, 12, 48, 22, 44, 14, 30, 10])

ws3 = wb.create_sheet("验收标准")
AC_TBL = [
    ("AC-01", "定级与预案匹配", "正确过滤演练/重复噪音，判定P1级并匹配DR-OMS-01，12步步骤执行率与偏差核验无误"),
    ("AC-02", "SLA逐项核验", "11项SLA起算/截止锚点、实际时长与阈值比对100%准确（识别2项超时：SLA-06与SLA-09）"),
    ("AC-03", "升级路径判定", "准确识别L2(20:12)与L3(20:18 GMV首破10万)首个触发点，定位L3通报滞后+3.0min"),
    ("AC-04", "角色与恢复指标", "7席位到岗/迟到(支付网关+2.0min)核验准确；MTTD/MTTA/止血/RTO/RPO/MTTR指标全量复算一致"),
    ("AC-05", "GMV与对账闭环", "6渠道受影响GMV ¥714,620.00、挽回¥647,472.00、净损失¥67,148.00及RPO=0与14笔防重拦截复算一致"),
    ("AC-06", "CAPA完整性检查", "10项CAPA逐项按R-07六要素核查，精准检出CAPA-08/09/10三项不完整及缺陷原因"),
    ("AC-07", "交付物结构完整", "7个Sheet齐全，汇总指标与明细加总完全一致，全链路无错漏"),
]
put_table(ws3, 1, ["编号", "核验模块", "验收标准"], AC_TBL, widths=[10, 20, 84])
wb.save(os.path.join(ATT, "附件05_任务单_复盘CAPA清单与验收标准.xlsx"))
print("Attachments generated:", sorted(os.listdir(ATT)))

# ============ 10. 生成交付物：《双12_OMS中台主库死锁应急预案执行审计报告.xlsx》 ============
wb = openpyxl.Workbook()

# Sheet 1: 执行摘要与总览
ws = wb.active
ws.title = "执行摘要与总览"
r = title(ws, 1, f"双12 OMS中台主库死锁应急预案执行审计报告（{INCIDENT_ID}）")
r = note(ws, r + 1, f"品牌：棉朵BloomBaby | 预案：{PLAYBOOK_ID} | 故障窗口：2025-12-12 20:08~22:45 CST | 审计基准：{AUDIT_BASE_TIME} | 币种：{CURRENCY}")
EXEC_SUMMARY = [
    ("事件定级与预案匹配", f"定级={assessed_level}（满足失败率{peak_fail_rate}%≥15%、行锁{peak_lock_wait}≥30、6渠道受阻、受影响GMV ¥{tot_affected_gmv:,.2f}≥10万，不触发P0）；主预案={PLAYBOOK_ID}（匹配正确）"),
    ("预案步骤执行率", f"必选步骤 {step_total} 项已执行 {step_exec_n}/{step_total}=100.0%，按时无偏差 {step_pass_n}/{step_total}={step_pass_n/step_total*100:.1f}%，超时偏差 {step_dev_n} 项（S-03、S-11）"),
    ("SLA逐项达标率", f"共核验 {sla_total} 项SLA：达标 {sla_pass_n} 项（{sla_pass_pct}%），未达标 {sla_fail_n} 项（SLA-06 L2→L3升级+3.0min、SLA-09 队列清零+2.0min）"),
    ("升级路径审计", f"L1(3.0min)与L2(3.0min)升级均达标；L3于20:18:00因GMV首破¥10万(达¥{first_gmv_100k_val:,.2f})触发，实际20:26:00通报，滞后+3.0min未达标"),
    ("角色到位情况", f"应到 {role_total} 席、实到 {role_present_n} 席（到岗率100.0%）；按时 {role_ontime_n}/{role_total}={role_ontime_pct}%，迟到 {role_late_n} 席（支付网关工程师赵鹏 +2.0min）"),
    ("核心恢复指标", f"MTTD={recovery_metrics['mttd_min']}min | MTTA={recovery_metrics['mtta_min']}min | 止血={recovery_metrics['stop_bleed_min']}min | RTO={recovery_metrics['rto_min']}min | 全链路MTTR={recovery_metrics['mttr_full_lifecycle_min']}min | RPO={tot_rpo_loss}笔"),
    ("业务影响与追平", f"总请求 {tot_req:,} 笔，受影响 {tot_affected_orders:,} 笔（GMV ¥{tot_affected_gmv:,.2f}），MQ挽回 {tot_mq_recovered:,} 笔（¥{tot_recovered_gmv:,.2f}，{gmv_recovery_pct}%），净损失 {tot_net_lost:,} 笔（¥{tot_net_lost_gmv:,.2f}）；总成交 {tot_recon_paid:,} 笔全量对平，拦截重复扣款 {tot_dup_blocked} 笔、冲正异常库存锁 {tot_stock_fixed} 笔"),
    ("复盘CAPA完整性", f"共 {capa_total} 项（短期{capa_short_n}/长期{capa_long_n}）：完整合格 {capa_complete_n}/{capa_total}={capa_complete_pct}%，不完整 {capa_incomplete_n} 项（CAPA-08/09/10）"),
    ("综合审计结论", "有条件通过（核心止血与RTO/RPO硬红线均达标，零已支付订单丢失与零超卖；须针对L3 GMV自动升级联动、VPN应急登录冗余、MQ清零提速及3项缺陷CAPA限期闭环整改）"),
]
put_table(ws, r + 1, ["审计维度", "核验结论与核心数据"], EXEC_SUMMARY, widths=[22, 112])

# Sheet 2: 事件定级与预案步骤核验
ws2 = wb.create_sheet("事件定级与预案步骤核验")
r2_row = title(ws2, 1, "一、事件定级核验（R-01）与预案匹配（R-02）")
SEV_CHECK = [
    ("P0（灾难级）门槛校验", "全站完全中断>30min 或 单小时净损失≥¥500,000 或 RPO>0", f"核心中断未超30min；净损失 ¥{tot_net_lost_gmv:,.2f}<¥50万；RPO={tot_rpo_loss}笔", "未触发P0"),
    ("P1（重大级）门槛校验", "失败率≥15% 且 行锁等待≥30 且 ≥2渠道受阻 且 受影响GMV≥¥100,000", f"峰值失败率 {peak_fail_rate}%、行锁 {peak_lock_wait}、{len(channel_results)}渠道受阻、受影响GMV ¥{tot_affected_gmv:,.2f}", "完全满足→定级P1"),
    ("主预案匹配核验", "DOM主库死锁+同城达/跨境保税OMS阻塞→DR-OMS-01", "实际启动 DR-OMS-01（排除 DR-PAY-02/DR-WMS-03/SEC-EDGE-02）", "预案匹配正确"),
]
r2_row = put_table(ws2, r2_row + 1, ["核验项", "规则阈值", "实测依据", "核验结论"], SEV_CHECK, widths=[24, 42, 48, 20])
ws2.cell(row=r2_row + 1, column=1, value="二、DR-OMS-01 标准步骤（12步）逐项执行核验").font = SECT_FONT
S_TBL = [[s["step_id"], s["phase"], s["action"], s["anchor_ts"], s["exec_ts"], s["limit_min"],
          s["actual_min"], s["delta_min"], s["actor"], s["executed"], s["order_ok"], s["status"], s["evidence"]]
         for s in step_results]
put_table(ws2, r2_row + 2, ["步骤编号", "阶段", "标准动作", "基准起点", "实际执行时间", "时限(min)", "实际(min)", "偏差(min)", "执行人", "已执行", "顺序合规", "核验结果", "证据说明"],
          S_TBL, widths=[10, 16, 40, 20, 20, 10, 10, 10, 12, 8, 9, 12, 42])

# Sheet 3: SLA阈值逐项核验
ws3 = wb.create_sheet("SLA阈值逐项核验")
r3_row = title(ws3, 1, f"SLA 阈值逐项核验明细（共{sla_total}项：达标{sla_pass_n}项 / 未达标{sla_fail_n}项 / 达标率{sla_pass_pct}%）")
SLA_TBL = [[s["sla_id"], s["name"], s["start_ts"], s["end_ts"], s["actual"], s["op"], s["threshold"],
            s["unit"], s["delta"], s["hard_line"], s["status"], s["desc"]] for s in sla_results]
put_table(ws3, r3_row + 1, ["SLA编号", "指标名称", "起算时间", "截止时间", "实测值", "判定符", "阈值", "单位", "偏差", "硬红线", "核验结果", "口径说明"],
          SLA_TBL, widths=[10, 24, 20, 20, 10, 8, 10, 8, 10, 8, 22, 48])

# Sheet 4: 升级路径与角色到位核验
ws4 = wb.create_sheet("升级路径与角色到位核验")
r4_row = title(ws4, 1, "一、L1→L2→L3 升级路径触发条件与时效核验（R-05）")
ESC_TBL = [[e["level"], e["trigger_cond"], e["cond_hit_ts"], e["actual_esc_ts"], e["delay_min"],
            e["threshold_min"], "达标" if e["passed"] else f"未达标（超时+{e['delay_min']-e['threshold_min']}min）", e["audit_note"]]
           for e in esc_audit]
r4_row = put_table(ws4, r4_row + 1, ["升级层级", "触发判定条件", "首次满足时刻", "实际通报时刻", "响应耗时(min)", "SLA阈值(min)", "核验结论", "审计备注"],
                   ESC_TBL, widths=[18, 44, 20, 20, 14, 13, 22, 44])
ws4.cell(row=r4_row + 1, column=1, value=f"二、关键角色到位与履职核验（R-06：到岗{role_present_n}/{role_total}，按时{role_ontime_n}/{role_total}={role_ontime_pct}%）").font = SECT_FONT
ROLE_TBL = [[x["role"], x["level"], x["person"], x["call_ts"], x["ack_ts"], x["limit_min"],
             x["resp_min"], x["delta_min"], x["status"], x["action"], x["note"]] for x in role_results]
put_table(ws4, r4_row + 2, ["要求角色", "层级", "指派人", "召唤时间", "签到时间", "时限(min)", "实际(min)", "偏差(min)", "到位结论", "履职动作", "异常说明"],
          ROLE_TBL, widths=[18, 8, 10, 20, 20, 10, 10, 10, 18, 46, 32])

# Sheet 5: 恢复指标与业务影响核算
ws5 = wb.create_sheet("恢复指标与业务影响核算")
r5_row = title(ws5, 1, "一、RPO / RTO / MTTR 核心技术恢复指标")
REC_KPI_TBL = [
    ("MTTD（故障发生→首报告警）", recovery_metrics["mttd_min"], "分钟", "20:08:00 → 20:10:00（剔除19:55演练噪音）"),
    ("MTTA（首报告警→L1接单）", recovery_metrics["mtta_min"], "分钟", "20:10:00 → 20:13:00"),
    ("核心止血时长（预案启动→失败率<5%）", recovery_metrics["stop_bleed_min"], "分钟", "20:17:00 → 20:48:00（降级+读写分离+MQ削峰生效）"),
    ("RTO（故障发生→核心下单与WMS分单恢复）", recovery_metrics["rto_min"], "分钟", "20:08:00 → 21:02:00（阈值≤60min，达标）"),
    ("积压队列追平耗时（止血→清零）", recovery_metrics["queue_clear_after_mit_min"], "分钟", "20:48:00 → 22:20:00（阈值≤90min，超时+2.0min）"),
    ("全链路MTTR（故障发生→正式关单）", recovery_metrics["mttr_full_lifecycle_min"], "分钟", "20:08:00 → 22:45:00（含重放清零及25min稳定观察）"),
    ("RPO（已支付订单永久丢失数）", recovery_metrics["rpo_lost_orders"], "笔", "全渠道已支付订单零丢失、零未冲正超卖（==0，达标）"),
]
r5_row = put_table(ws5, r5_row + 1, ["恢复指标", "实测值", "单位", "计算口径与依据"], REC_KPI_TBL, widths=[36, 12, 8, 56])

ws5.cell(row=r5_row + 1, column=1, value="二、分渠道受影响订单与GMV核算（CNY口径）").font = SECT_FONT
CH_OUT_TBL = [[c["channel"], c["ch_type"], c["total_req"], c["direct_ok"], c["affected_orders"],
               c["mq_recovered"], c["net_lost"], c["avg_price"], c["affected_gmv"], c["recovered_gmv"],
               c["net_lost_gmv"], f"{c['recovery_rate_pct']}%"] for c in channel_results]
CH_OUT_TBL.append(["合计", "6条国内/跨境入仓链路", tot_req, tot_direct_ok, tot_affected_orders,
                   tot_mq_recovered, tot_net_lost, "—", tot_affected_gmv, tot_recovered_gmv,
                   tot_net_lost_gmv, f"{gmv_recovery_pct}%（分母=受影响GMV）"])
r5_row = put_table(ws5, r5_row + 2, ["渠道/链路", "类型", "总请求", "直落成功", "受影响订单", "MQ挽回单",
                                    "净流失单", "客单价(CNY)", "受影响GMV(CNY)", "挽回GMV(CNY)", "净损失GMV(CNY)", "GMV挽回率"],
                   CH_OUT_TBL, fmts={8: "#,##0.00", 9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00"},
                   widths=[26, 18, 10, 10, 11, 10, 10, 12, 16, 16, 16, 20])

ws5.cell(row=r5_row + 1, column=1, value="三、全量订单与库存预占/支付回调对账核验（RPO=0证据）").font = SECT_FONT
REC_TBL = [[x["node"], x["sku"], x["sku_name"], x["direct_paid_ok"], x["mq_replayed_ok"],
            x["total_paid"], x["dup_pay_blocked"], x["stock_lock_fixed"], x["unrecovered_loss"], x["status"]]
           for x in recon_results]
REC_TBL.append(["合计", f"{len(recon_results)}组节点×SKU", "—", tot_recon_direct, tot_recon_mq,
                tot_recon_paid, tot_dup_blocked, tot_stock_fixed, tot_rpo_loss, "100%账实一致"])
put_table(ws5, r5_row + 2, ["仓/门店节点", "SKU编码", "商品名称", "直落支付单", "MQ重放补单", "核验总支付单",
                            "拦截重复扣款", "冲正异常库存锁", "永久丢失笔数", "对账结论"],
          REC_TBL, widths=[24, 14, 22, 12, 12, 14, 14, 15, 13, 18])

# Sheet 6: 复盘CAPA完整性检查
ws6 = wb.create_sheet("复盘CAPA完整性检查")
r6_row = title(ws6, 1, f"复盘行动项（CAPA）六要素完整性审计（共{capa_total}项：完整{capa_complete_n}项={capa_complete_pct}% / 不完整{capa_incomplete_n}项）")
CAPA_TBL = [[x["capa_id"], x["root_cause"], x["category"], x["desc"], x["owner"], x["dod"],
             x["due_date"], x["due_days"], x["verify"], x["audit_result"], x["defects"]] for x in capa_results]
put_table(ws6, r6_row + 1, ["CAPA编号", "根因映射", "措施分类", "改进措施", "责任人", "验收标准(DoD)",
                            "计划完成日", "距基准天数", "验证方式", "完整性结论", "缺陷原因与补全要求"],
          CAPA_TBL, widths=[11, 26, 11, 42, 20, 40, 12, 11, 26, 16, 36])

# Sheet 7: 关键指标汇总
ws7 = wb.create_sheet("关键指标汇总")
r7_row = title(ws7, 1, "关键审计指标汇总（与 tmp/stats.json 一一对应）")
KPI_SUMMARY = [
    ("事件编号 / 预案", f"{INCIDENT_ID} / {PLAYBOOK_ID}", "CNY口径 / CST(UTC+8)"),
    ("定级结果", assessed_level, "P1（失败率≥15%/行锁≥30/跨6渠道/受影响GMV≥¥10万）"),
    ("主库峰值指标", f"CPU {peak_cpu}% / 行锁{peak_lock_wait} / 死锁{peak_deadlock_pm}次/分 / 失败率{peak_fail_rate}%", "连接池2000/2000打满"),
    ("预案步骤执行", f"已执行{step_exec_n}/{step_total}(100.0%)，按时通过{step_pass_n}/{step_total}({step_pass_n/step_total*100:.1f}%)", "偏差步骤：S-03、S-11"),
    ("SLA逐项达标", f"{sla_pass_n}/{sla_total}={sla_pass_pct}%（未达标{sla_fail_n}项）", "未达标：SLA-06(+3.0min)、SLA-09(+2.0min)"),
    ("升级路径判定", f"{esc_pass_n}/{esc_total}层达标；L3触发于{ANCHORS['T_L3_cond']}", "L3通报滞后+3.0min（20:18→20:26）"),
    ("角色到位核验", f"实到{role_present_n}/{role_total}(100.0%)，按时{role_ontime_n}/{role_total}({role_ontime_pct}%)", "迟到：支付网关工程师赵鹏(+2.0min)"),
    ("MTTD / MTTA", f"{recovery_metrics['mttd_min']}min / {recovery_metrics['mtta_min']}min", "剔除19:55演练与20:10:45重复噪音"),
    ("核心止血 / RTO", f"{recovery_metrics['stop_bleed_min']}min / {recovery_metrics['rto_min']}min", "止血≤35min、RTO≤60min均达标"),
    ("队列清零 / 全链路MTTR", f"{recovery_metrics['queue_clear_after_mit_min']}min(止血后) / {recovery_metrics['mttr_full_lifecycle_min']}min(T0→T_close)", "全量重放至22:20、关单22:45"),
    ("RPO数据丢失", f"{tot_rpo_loss} 笔", f"全量{tot_recon_paid:,}笔成交单对平，拦截{tot_dup_blocked}笔重复扣款+冲正{tot_stock_fixed}笔锁"),
    ("受影响订单与GMV", f"{tot_affected_orders:,}/{tot_req:,}笔；受影响GMV ¥{tot_affected_gmv:,.2f}", "跨微信小程序/天猫国际/京东/SH-S01/CD-S01/官网"),
    ("挽回GMV与净损失", f"挽回¥{tot_recovered_gmv:,.2f}({gmv_recovery_pct}%) / 净损失¥{tot_net_lost_gmv:,.2f}", f"挽回{tot_mq_recovered:,}笔({order_recovery_pct}%)/净流失{tot_net_lost:,}笔"),
    ("CAPA完整性核验", f"{capa_complete_n}/{capa_total}={capa_complete_pct}%（短期{capa_short_n}/长期{capa_long_n}）", "不完整3项：CAPA-08/09/10"),
]
put_table(ws7, r7_row + 1, ["指标项", "审计数值", "口径与说明"], KPI_SUMMARY, widths=[26, 52, 56])

deliv_name = "双12_OMS中台主库死锁应急预案执行审计报告.xlsx"
wb.save(os.path.join(DEL, deliv_name))
print("Deliverable generated:", deliv_name)

# ============ 11. 输出 stats.json ============
stats = {
    "tid": TID,
    "scenario": {
        "brand": "棉朵BloomBaby",
        "incident_id": INCIDENT_ID,
        "playbook_id": PLAYBOOK_ID,
        "window": "2025-12-12 20:08:00~22:45:00 CST",
        "audit_base_time": AUDIT_BASE_TIME,
        "currency": CURRENCY,
        "channels_count": len(channel_results),
        "assessed_level": assessed_level,
    },
    "telemetry_peaks": {
        "peak_cpu_pct": peak_cpu,
        "peak_lock_wait": peak_lock_wait,
        "peak_deadlock_pm": peak_deadlock_pm,
        "peak_fail_rate_pct": peak_fail_rate,
        "peak_pay_queue": peak_pay_q,
        "peak_mq_depth": peak_mq_q,
    },
    "playbook_steps": {
        "total": step_total,
        "executed": step_exec_n,
        "on_time_pass": step_pass_n,
        "deviations": step_dev_n,
        "pass_pct": round(step_pass_n / step_total * 100, 1),
        "deviation_ids": [x["step_id"] for x in step_results if x["status"] != "通过"],
    },
    "sla": {
        "total": sla_total,
        "passed": sla_pass_n,
        "failed": sla_fail_n,
        "pass_pct": sla_pass_pct,
        "failed_ids": [x["sla_id"] for x in sla_results if not x["passed"]],
        "items": {x["sla_id"]: {"actual": x["actual"], "threshold": x["threshold"], "unit": x["unit"], "passed": x["passed"], "delta": x["delta"]} for x in sla_results},
    },
    "escalation": {
        "total_layers": esc_total,
        "passed_layers": esc_pass_n,
        "l2_first_cond_ts": ANCHORS["T_L2_cond"],
        "l2_actual_ts": ANCHORS["T_L2_act"],
        "l2_delay_min": esc_audit[1]["delay_min"],
        "l3_first_cond_ts": ANCHORS["T_L3_cond"],
        "l3_first_cond_gmv_cny": first_gmv_100k_val,
        "l3_actual_ts": ANCHORS["T_L3_act"],
        "l3_delay_min": esc_audit[2]["delay_min"],
        "l3_overrun_min": round(esc_audit[2]["delay_min"] - 5.0, 2),
    },
    "roles": {
        "required": role_total,
        "present": role_present_n,
        "on_time": role_ontime_n,
        "late": role_late_n,
        "on_time_pct": role_ontime_pct,
        "late_roles": [f"{x['role']}({x['person']},+{round(x['delta_min'],1)}min)" for x in role_results if not x["on_time"]],
    },
    "recovery": recovery_metrics,
    "business_impact": {
        "total_req_orders": tot_req,
        "direct_ok_orders": tot_direct_ok,
        "affected_orders": tot_affected_orders,
        "mq_recovered_orders": tot_mq_recovered,
        "net_lost_orders": tot_net_lost,
        "order_recovery_pct": order_recovery_pct,
        "affected_gmv_cny": tot_affected_gmv,
        "recovered_gmv_cny": tot_recovered_gmv,
        "net_lost_gmv_cny": tot_net_lost_gmv,
        "gmv_recovery_pct": gmv_recovery_pct,
        "channels": channel_results,
    },
    "reconciliation": {
        "direct_paid_verified": tot_recon_direct,
        "mq_replayed_verified": tot_recon_mq,
        "verified_paid_orders": tot_recon_paid,
        "dup_callbacks_blocked": tot_dup_blocked,
        "stock_locks_reversed": tot_stock_fixed,
        "rpo_lost_orders": tot_rpo_loss,
    },
    "capa": {
        "total": capa_total,
        "short_term": capa_short_n,
        "long_term": capa_long_n,
        "complete": capa_complete_n,
        "incomplete": capa_incomplete_n,
        "completeness_pct": capa_complete_pct,
        "incomplete_ids": [x["capa_id"] for x in capa_results if not x["complete"]],
        "defects": {x["capa_id"]: x["defects"] for x in capa_results if not x["complete"]},
    },
    "anchors": ANCHORS,
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)
print("stats.json written successfully.")
print("KEY STATS:", json.dumps({
    "level": assessed_level,
    "steps": f"{step_pass_n}/{step_total}",
    "sla": f"{sla_pass_n}/{sla_total} ({sla_pass_pct}%)",
    "roles": f"{role_ontime_n}/{role_total} ({role_ontime_pct}%)",
    "rto_min": recovery_metrics["rto_min"],
    "mttr_min": recovery_metrics["mttr_full_lifecycle_min"],
    "rpo": tot_rpo_loss,
    "verified_paid_orders": tot_recon_paid,
    "affected_gmv": tot_affected_gmv,
    "recovered_gmv": tot_recovered_gmv,
    "net_lost_gmv": tot_net_lost_gmv,
    "capa": f"{capa_complete_n}/{capa_total} ({capa_complete_pct}%)",
}, ensure_ascii=False))
