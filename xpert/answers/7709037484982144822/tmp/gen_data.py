#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
tid=7709037484982144822 记录技术事件证据（P2 meta_hit=false）
场景：棉朵BloomBaby 圣诞大促夜跨境支付与库存联动故障（INC-2025-1224-009）
时间窗：2025-12-24 19:15:00.000 ~ 21:40:00.000 PST（2025-12-25 03:15:00 ~ 05:40:00 UTC / 11:15:00 ~ 13:40:00 BJT）
系统链路：北美 Shopify 独立站 + Stripe/PayPal 支付回调 + OMS + FBA 美西仓库存锁定（USD 口径）
产出：5份输入附件(.xlsx) + 1份多Sheet交付审计报告(.xlsx) + tmp/stats.json
"""
import hashlib
import json
import os
import sys
from datetime import datetime, timedelta, timezone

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

TID = '7709037484982144822'
INCIDENT_ID = 'INC-2025-1224-009'
USD_CNY_RATE = 7.10

TZ_PST = timezone(timedelta(hours=-8))
TZ_UTC = timezone.utc
TZ_BJT = timezone(timedelta(hours=8))
TZ_MAP = {'PST': TZ_PST, 'UTC': TZ_UTC, 'BJT': TZ_BJT}

# 事件核心时间锚点（12月北美处于冬令时 PST=UTC-8）
INC_START_UTC = datetime(2025, 12, 25, 3, 15, 0, 0, tzinfo=TZ_UTC)
INC_END_UTC = datetime(2025, 12, 25, 5, 40, 0, 0, tzinfo=TZ_UTC)
HOTLOG_SLA_HOURS = 6.0    # EVD-03：C1核心热日志须在恢复后6小时内固化（2025-12-25 11:40:00 UTC）
AUDIT_CUTOFF_UTC = datetime(2025, 12, 25, 18, 0, 0, 0, tzinfo=TZ_UTC)  # 本次取证审计基准截止
ARCHIVE_SLA_HOURS = 24.0  # EVD-03：全量P1证据归档SLA=24小时（2025-12-26 05:40:00 UTC）
NTP_WARN_MS = 200         # EVD-01：|NTP偏移| > 200ms 触发时钟偏差告警

# 六大类最低保留期限（月，EVD-08）
CAT_MIN_RETENTION = {
    'C1-系统运行与监控日志': 36,
    'C2-代码变更与发布记录': 36,
    'C3-数据库与交易快照': 84,
    'C4-沟通决策与值班指令': 60,
    'C5-外部平台与三方回执': 60,
    'C6-客户影响与索赔凭据': 84,
}


def sha256_of(seed_text: str) -> str:
    return hashlib.sha256(seed_text.encode('utf-8')).hexdigest()


def parse_ts_ms(ts_str: str, tz_code: str) -> datetime:
    """解析 YYYY-MM-DD HH:MM:SS.mmm 为带时区 datetime（微秒精度）。"""
    dt = datetime.strptime(ts_str, '%Y-%m-%d %H:%M:%S.%f')
    return dt.replace(tzinfo=TZ_MAP[tz_code])


def fmt_dt(dt: datetime, tz_obj: timezone, tz_label: str) -> str:
    local = dt.astimezone(tz_obj)
    ms = int(round(local.microsecond / 1000.0))
    if ms == 1000:
        local = local + timedelta(seconds=1)
        ms = 0
    return f"{local.strftime('%Y-%m-%d %H:%M:%S')}.{ms:03d} {tz_label}"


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
# 1. 原始输入数据：16条分布式事件节点日志（附件01）
# 刻意覆盖 PST/UTC/BJT 混杂时区、跨午夜日期陷阱与 NTP 毫秒偏移导致的因果反转
# ============================================================
RAW_TIMELINE = [
    dict(node='EV-01', sys='GitHub-CI-CD', raw_ts='2025-12-25 10:58:12.450', tz='BJT', ntp_ms=15,
         phase='变更前置', actor='release-bot', evd='E-006',
         summary='合并 PR #4821 并灰度发布 shopify-oms-sync v3.14.2，FBA预占锁TTL误改为30s且关闭幂等去重'),
    dict(node='EV-02', sys='Shopify-Checkout-GW', raw_ts='2025-12-24 19:15:00.120', tz='PST', ntp_ms=-10,
         phase='故障触发', actor='shopify-edge-usw', evd='E-001',
         summary='圣诞夜闪购流量突增至4850 req/min，BB-1000与CS-200集中下单触发支付回调并发峰值'),
    dict(node='EV-03', sys='FBA-Inventory-Sync', raw_ts='2025-12-24 19:15:03.600', tz='PST', ntp_ms=420,
         phase='故障触发', actor='oms-worker-usw2b', evd='E-004',
         summary='OMS首次对FBA美西仓发起重复reserveInventory锁定（未校准时间看似晚于EV-05，校时后早370ms）'),
    dict(node='EV-04', sys='Stripe-Webhook-GW', raw_ts='2025-12-25 03:15:03.120', tz='UTC', ntp_ms=20,
         phase='故障触发', actor='stripe-wh-usw', evd='E-002',
         summary='payment_intent.succeeded 回调因OMS锁等待响应超时（>5000ms），触发Stripe指数重试风暴'),
    dict(node='EV-05', sys='PayPal-IPN-Relay', raw_ts='2025-12-25 03:15:03.300', tz='UTC', ntp_ms=-250,
         phase='故障触发', actor='paypal-relay-02', evd='E-003',
         summary='PayPal IPN 回调队列积压并发生首轮429/504重试，实际校时后晚于EV-03触发超锁'),
    dict(node='EV-06', sys='Datadog-Monitor', raw_ts='2025-12-24 19:18:45.800', tz='PST', ntp_ms=0,
         phase='告警发现', actor='dd-alert-engine', evd='E-005',
         summary='触发P1告警：支付回调5xx错误率14.8%（阈值2%），FBA美西库存锁定超时率22.4%'),
    dict(node='EV-07', sys='PagerDuty-WarRoom', raw_ts='2025-12-25 11:24:10.220', tz='BJT', ntp_ms=35,
         phase='应急响应', actor='sre-oncall-hz01', evd='E-013',
         summary='杭州值班SRE确认接警并建立Slack #inc-2025-1224-009与Zoom War-Room应急协同'),
    dict(node='EV-08', sys='OMS-Worker-Cluster', raw_ts='2025-12-25 03:32:18.500', tz='UTC', ntp_ms=110,
         phase='故障扩散', actor='oms-worker-usw2a', evd='E-009',
         summary='Redis分布式锁30s失效导致重试回调二次扣减FBA库存，部分BB-1000/CS-200订单无履约单'),
    dict(node='EV-09', sys='Slack-Command-Log', raw_ts='2025-12-25 11:42:30.615', tz='BJT', ntp_ms=5,
         phase='止血决策', actor='vp-tech-duty', evd='E-015',
         summary='值班总监签批P1紧急指令：开启Stripe/PayPal死信队列限流降级并启动v3.14.1回滚'),
    dict(node='EV-10', sys='Redis-US-West', raw_ts='2025-12-24 19:50:12.040', tz='PST', ntp_ms=-45,
         phase='止血执行', actor='sre-oncall-hz01', evd='E-008',
         summary='临时将FBA预占锁TTL紧急热调回900s并清理孤立死锁键，遏制新增重复扣减'),
    dict(node='EV-11', sys='GitHub-CI-CD', raw_ts='2025-12-25 12:08:15.004', tz='BJT', ntp_ms=12,
         phase='止血回滚', actor='ci-rollback-job', evd='E-007',
         summary='shopify-oms-sync全量回滚至v3.14.1并强制启用idempotency_key唯一索引校验'),
    dict(node='EV-12', sys='Amazon-SP-API-GW', raw_ts='2025-12-25 04:19:40.780', tz='UTC', ntp_ms=85,
         phase='三方协同', actor='fba-adapter-us', evd='E-019',
         summary='提交Amazon SP-API FBA美西异常锁释放工单并获取批处理节流配额临时放宽'),
    dict(node='EV-13', sys='Stripe-PayPal-DLQ', raw_ts='2025-12-24 20:35:40.910', tz='PST', ntp_ms=-30,
         phase='积压重放', actor='dlq-replay-bot', evd='E-010',
         summary='按幂等键重放Stripe/PayPal死信队列1,420条积压回调，补齐待履约订单生成'),
    dict(node='EV-14', sys='FBA-Reconcile-Job', raw_ts='2025-12-25 13:12:05.330', tz='BJT', ntp_ms=40,
         phase='对账释放', actor='ops-data-hz', evd='E-011',
         summary='完成FBA美西仓超锁库存批处理核销释放，Shopify前台恢复BB-1000/CS-200可售库存'),
    dict(node='EV-15', sys='CS-Refund-Portal', raw_ts='2025-12-24 21:25:18.640', tz='PST', ntp_ms=18,
         phase='客户处置', actor='cs-lead-us', evd='E-020',
         summary='锁定首批受双扣款及超卖影响订单明细并触发自动退款与礼券安抚批处理任务'),
    dict(node='EV-16', sys='Datadog-Monitor', raw_ts='2025-12-24 21:40:00.000', tz='PST', ntp_ms=0,
         phase='恢复确认', actor='dd-alert-engine', evd='E-005',
         summary='支付回调成功率连续28分钟稳定在99.94%，库存锁超时0.0%，正式解除P1状态转入取证固化'),
]


# ============================================================
# 2. 六大类法定与复盘证据清单（22项，附件02）
# ============================================================
RAW_EVIDENCE = [
    # C1 系统运行与监控日志 (5项)
    dict(eid='E-001', cat='C1-系统运行与监控日志', name='Shopify Checkout API 网关访问日志(19:00-22:00 PST)',
         sys='Shopify-Checkout-GW', owner='陈宇航(SRE)', cap_ts='2025-12-25 06:30:00.000', cap_tz='UTC',
         mandatory='是', fmt='JSONL.GZ', size_mb=412.6, status='已固化', hash_tamper=False,
         worm='已锁定', ret_months=36, note='完整采集'),
    dict(eid='E-002', cat='C1-系统运行与监控日志', name='Stripe Webhook 支付回调接收与响应日志',
         sys='Stripe-Webhook-GW', owner='陈宇航(SRE)', cap_ts='2025-12-25 06:45:00.000', cap_tz='UTC',
         mandatory='是', fmt='JSONL.GZ', size_mb=186.4, status='已固化', hash_tamper=False,
         worm='已锁定', ret_months=36, note='已固化但抽检存在客户邮箱/邮编脱敏不彻底'),
    dict(eid='E-003', cat='C1-系统运行与监控日志', name='PayPal IPN Relay 队列与重试日志',
         sys='PayPal-IPN-Relay', owner='林致远(支付)', cap_ts='2025-12-25 07:10:00.000', cap_tz='UTC',
         mandatory='是', fmt='JSONL.GZ', size_mb=64.2, status='部分缺失', hash_tamper=False,
         worm='已锁定', ret_months=36, note='19:20~19:35 PST 15分钟因本地环形缓冲溢出截断丢失；片段含PII明文'),
    dict(eid='E-004', cat='C1-系统运行与监控日志', name='OMS-Inventory-Sync 服务线程与锁超时日志',
         sys='OMS-Worker-Cluster', owner='周铭(后端)', cap_ts='2025-12-25 12:15:00.000', cap_tz='UTC',
         mandatory='是', fmt='LOG.GZ', size_mb=298.0, status='已固化', hash_tamper=False,
         worm='已锁定', ret_months=36, note='恢复后6.58小时固化，超出C1热日志6h阈值35分钟'),
    dict(eid='E-005', cat='C1-系统运行与监控日志', name='Datadog APM 与 P1 告警触发指标快照',
         sys='Datadog-Monitor', owner='陈宇航(SRE)', cap_ts='2025-12-25 06:15:00.000', cap_tz='UTC',
         mandatory='否', fmt='JSON+PNG', size_mb=24.8, status='已固化', hash_tamper=False,
         worm='已锁定', ret_months=12, note='归档保留配置误设为12个月，低于C1法定最低36个月'),

    # C2 代码变更与发布记录 (3项)
    dict(eid='E-006', cat='C2-代码变更与发布记录', name='Git PR #4821 (v3.14.2) 代码Diff与审批记录',
         sys='GitHub-CI-CD', owner='周铭(后端)', cap_ts='2025-12-25 07:20:00.000', cap_tz='UTC',
         mandatory='是', fmt='JSON+PDF', size_mb=5.4, status='已固化', hash_tamper=False,
         worm='已锁定', ret_months=36, note='含代码审批人签名与Commit SHA'),
    dict(eid='E-007', cat='C2-代码变更与发布记录', name='CI/CD 回滚至 v3.14.1 部署流水线日志',
         sys='GitHub-CI-CD', owner='周铭(后端)', cap_ts='2025-12-25 07:25:00.000', cap_tz='UTC',
         mandatory='是', fmt='LOG.GZ', size_mb=12.1, status='已固化', hash_tamper=False,
         worm='已锁定', ret_months=36, note='完整采集'),
    dict(eid='E-008', cat='C2-代码变更与发布记录', name='Redis 美西集群锁 TTL 热变更配置快照',
         sys='Redis-US-West', owner='陈宇航(SRE)', cap_ts='2025-12-25 07:40:00.000', cap_tz='UTC',
         mandatory='否', fmt='JSON', size_mb=1.8, status='已固化', hash_tamper=False,
         worm='已锁定', ret_months=36, note='完整采集'),

    # C3 数据库与交易快照 (4项)
    dict(eid='E-009', cat='C3-数据库与交易快照', name='OMS order_payment_lock 表 Binlog 切片',
         sys='OMS-MySQL-Prod', owner='赵文涛(DBA)', cap_ts='2025-12-25 08:10:00.000', cap_tz='UTC',
         mandatory='是', fmt='SQL.GZ', size_mb=540.5, status='已固化', hash_tamper=False,
         worm='已锁定', ret_months=84, note='抽检发现调试扩展字段残留2条支付卡有效期(SAD违规)'),
    dict(eid='E-010', cat='C3-数据库与交易快照', name='Stripe payment_intent 圣诞夜全量对账导出',
         sys='Stripe-Dashboard', owner='林致远(支付)', cap_ts='2025-12-25 09:05:00.000', cap_tz='UTC',
         mandatory='是', fmt='CSV.GZ', size_mb=38.2, status='已固化', hash_tamper=False,
         worm='已锁定', ret_months=84, note='已采用Stripe Token且卡号合规掩码'),
    dict(eid='E-011', cat='C3-数据库与交易快照', name='FBA 美西仓超锁库存核销对账初版快照',
         sys='FBA-Reconcile-Job', owner='吴静(数据)', cap_ts='2025-12-25 09:40:00.000', cap_tz='UTC',
         mandatory='是', fmt='XLSX', size_mb=19.6, status='已固化', hash_tamper=True,
         worm='未锁定', ret_months=84, note='人工重命名覆盖导致归档SHA-256不匹配且WORM未锁定；另含前8后4卡号片段'),
    dict(eid='E-012', cat='C3-数据库与交易快照', name='PayPal 圣诞夜交易清算流水官方导出',
         sys='PayPal-Merchant', owner='林致远(支付)', cap_ts='2025-12-25 09:50:00.000', cap_tz='UTC',
         mandatory='是', fmt='CSV.GZ', size_mb=21.4, status='已固化', hash_tamper=False,
         worm='已锁定', ret_months=84, note='完整采集'),

    # C4 沟通决策与值班指令 (3项)
    dict(eid='E-013', cat='C4-沟通决策与值班指令', name='Slack #inc-2025-1224-009 应急群聊完整导出',
         sys='Slack-Enterprise', owner='苏晴(TPM)', cap_ts='2025-12-25 10:15:00.000', cap_tz='UTC',
         mandatory='是', fmt='JSON.ZIP', size_mb=8.7, status='已固化', hash_tamper=False,
         worm='已锁定', ret_months=60, note='完整采集'),
    dict(eid='E-014', cat='C4-沟通决策与值班指令', name='Zoom 圣诞夜 War-Room 会议音视频原档',
         sys='Zoom-Cloud', owner='苏晴(TPM)', cap_ts='-', cap_tz='-',
         mandatory='否', fmt='MP4', size_mb=0.0, status='未提交', hash_tamper=False,
         worm='未锁定', ret_months=60, note='Zoom云端转码导出排队中，截至审计锚点尚未入库'),
    dict(eid='E-015', cat='C4-沟通决策与值班指令', name='值班总监 P1 降级限流与回滚书面授权单',
         sys='Jira-ITS', owner='苏晴(TPM)', cap_ts='2025-12-25 10:30:00.000', cap_tz='UTC',
         mandatory='是', fmt='PDF', size_mb=1.2, status='已固化', hash_tamper=False,
         worm='已锁定', ret_months=60, note='完整采集'),

    # C5 外部平台与三方回执 (4项)
    dict(eid='E-016', cat='C5-外部平台与三方回执', name='Stripe Merchant Support 工单 #STR-994182 回执',
         sys='Stripe-Support', owner='林致远(支付)', cap_ts='2025-12-25 11:20:00.000', cap_tz='UTC',
         mandatory='是', fmt='PDF+EML', size_mb=3.6, status='已固化', hash_tamper=False,
         worm='已锁定', ret_months=60, note='含Stripe官方回调延迟与幂等确认函'),
    dict(eid='E-017', cat='C5-外部平台与三方回执', name='PayPal Merchant Tech 官方 IPN 故障书面证明',
         sys='PayPal-Support', owner='林致远(支付)', cap_ts='-', cap_tz='-',
         mandatory='是', fmt='PDF+EML', size_mb=0.0, status='未提交', hash_tamper=False,
         worm='未锁定', ret_months=60, note='已开立工单等待PayPal美区技术支持出具书面故障证明，阻塞抗辩'),
    dict(eid='E-018', cat='C5-外部平台与三方回执', name='Shopify Plus 并发限流与队列状态官方确认函',
         sys='Shopify-Support', owner='陈宇航(SRE)', cap_ts='2025-12-25 11:55:00.000', cap_tz='UTC',
         mandatory='否', fmt='PDF+EML', size_mb=2.9, status='已固化', hash_tamper=False,
         worm='已锁定', ret_months=60, note='完整采集'),
    dict(eid='E-019', cat='C5-外部平台与三方回执', name='Amazon SP-API FBA美西锁异常官方工单与响应摘要',
         sys='Amazon-SellerCentral', owner='张磊(跨境履约)', cap_ts='2025-12-25 13:10:00.000', cap_tz='UTC',
         mandatory='是', fmt='PNG+TXT', size_mb=4.1, status='部分缺失', hash_tamper=False,
         worm='已锁定', ret_months=60, note='仅保存客服工单截图摘要，缺失SP-API完整x-amzn-RequestId响应头原档'),

    # C6 客户影响与索赔凭据 (3项)
    dict(eid='E-020', cat='C6-客户影响与索赔凭据', name='圣诞夜受影响异常订单清单与退款核销台账',
         sys='CS-Refund-Portal', owner='顾婉(北美客服)', cap_ts='2025-12-25 14:20:00.000', cap_tz='UTC',
         mandatory='是', fmt='XLSX', size_mb=6.8, status='已固化', hash_tamper=False,
         worm='已锁定', ret_months=84, note='客服备注列含未掩码母婴家长手机号与宝宝姓名/月龄'),
    dict(eid='E-021', cat='C6-客户影响与索赔凭据', name='Stripe/PayPal Chargeback 抗辩技术证据包索引',
         sys='Risk-Dispute-Center', owner='林致远(支付)', cap_ts='2025-12-25 15:05:00.000', cap_tz='UTC',
         mandatory='是', fmt='PDF+CSV', size_mb=15.3, status='已固化', hash_tamper=False,
         worm='已锁定', ret_months=84, note='已合规脱敏'),
    dict(eid='E-022', cat='C6-客户影响与索赔凭据', name='北美受影响客户致歉信与补偿礼券发放回执',
         sys='Klaviyo-EDM', owner='顾婉(北美客服)', cap_ts='2025-12-25 16:10:00.000', cap_tz='UTC',
         mandatory='否', fmt='CSV+PDF', size_mb=4.5, status='已固化', hash_tamper=False,
         worm='已锁定', ret_months=84, note='已用Customer-ID代号归档'),
]


# ============================================================
# 3. PCI-DSS 4.0 与母婴客户 PII 脱敏抽检明细（24条样本，附件03）
# ============================================================
RAW_SANITIZATION = [
    dict(sid='SMP-01', eid='E-001', field='客户端IP与Cookie会话', std='CCPA-GDPR母婴PII',
         sample='ip_hash=9f4a***c2; session_tok=tok_shp_***81a', rule='IP保留前两段或单向哈希；Session Token截断',
         status='已脱敏', leak_cnt=0),
    dict(sid='SMP-02', eid='E-001', field='Shopify Checkout 邮箱字段', std='CCPA-GDPR母婴PII',
         sample='email_masked=e***@gmail.com', rule='邮箱保留首字母+域名掩码或SHA256假名',
         status='已脱敏', leak_cnt=0),
    dict(sid='SMP-03', eid='E-002', field='Stripe Webhook customer_email/zip', std='CCPA-GDPR母婴PII',
         sample='raw_payload.receipt_email=sarah.miller92@yahoo.com; zip=90025', rule='客户邮箱及精确邮编须全掩码或假名化',
         status='脱敏不彻底', leak_cnt=8),
    dict(sid='SMP-04', eid='E-002', field='Stripe PaymentMethod Token', std='PCI-DSS 4.0',
         sample='pm_1Qx8K2LkdIwHu7ix***', rule='允许使用Stripe不可逆Token替代PAN',
         status='合规Token', leak_cnt=0),
    dict(sid='SMP-05', eid='E-003', field='PayPal IPN 付款人姓名与收货门牌', std='CCPA-GDPR母婴PII',
         sample='first_name=Emily; last_name=Chen; address_street=1428 Oakwood Ave Apt 4B', rule='姓名与门牌地址不得明文入日志库',
         status='明文泄露', leak_cnt=3),
    dict(sid='SMP-06', eid='E-003', field='PayPal Payer ID 与交易号', std='PCI-DSS 4.0',
         sample='payer_id=9W4K***Q2; txn_id=7HR88120***', rule='平台内部ID允许部分截断留痕',
         status='已脱敏', leak_cnt=0),
    dict(sid='SMP-07', eid='E-004', field='OMS 锁日志 Order ID 与 SKU', std='CCPA-GDPR母婴PII',
         sample='order_ref=SHP-88912; sku=BB-1000', rule='业务订单号与SKU不含个人PII',
         status='已脱敏', leak_cnt=0),
    dict(sid='SMP-08', eid='E-005', field='Datadog 监控追踪标签', std='CCPA-GDPR母婴PII',
         sample='trace_id=dd-992104; merchant_env=bloombaby-us', rule='监控指标禁止附带用户PII Tag',
         status='已脱敏', leak_cnt=0),
    dict(sid='SMP-09', eid='E-006', field='Git PR 审批人企业账号', std='CCPA-GDPR母婴PII',
         sample='reviewer=zhouming@bloombaby-ops.internal', rule='内部工程账号属审计留痕必需字段',
         status='已脱敏', leak_cnt=0),
    dict(sid='SMP-10', eid='E-007', field='CI/CD 发布环境变量快照', std='PCI-DSS 4.0',
         sample='STRIPE_WEBHOOK_SECRET=***REDACTED***', rule='API密钥与Webhook Secret须全量掩码',
         status='已脱敏', leak_cnt=0),
    dict(sid='SMP-11', eid='E-009', field='OMS 调试字段支付卡有效期(Exp)', std='PCI-DSS 4.0',
         sample='debug_ext_json={"card_exp":"08/28","auth_retry":2}', rule='PCI-DSS 4.0 禁止在非卡库留存未脱敏SAD/有效期调试镜像',
         status='明文泄露', leak_cnt=2),
    dict(sid='SMP-12', eid='E-009', field='OMS 收货人手机号字段', std='CCPA-GDPR母婴PII',
         sample='phone_masked=+1-310-***-4821', rule='手机号须保留国家码+末4位其余掩码',
         status='已脱敏', leak_cnt=0),
    dict(sid='SMP-13', eid='E-010', field='Stripe 对账导出支付卡号(PAN)', std='PCI-DSS 4.0',
         sample='card_pan=424242******4242', rule='PAN仅允许前6后4掩码或Token',
         status='已脱敏', leak_cnt=0),
    dict(sid='SMP-14', eid='E-011', field='FBA 对账表异常导出卡号片段', std='PCI-DSS 4.0',
         sample='ref_card=45320189****7714 (前8后4)', rule='PCI-DSS 4.0 规定PAN展示不得超过前6后4',
         status='脱敏不彻底', leak_cnt=5),
    dict(sid='SMP-15', eid='E-012', field='PayPal 清算表资金账户引用', std='PCI-DSS 4.0',
         sample='funding_instrument=PAYPAL_BAL_***19', rule='清算账户号截断脱敏',
         status='合规Token', leak_cnt=0),
    dict(sid='SMP-16', eid='E-013', field='Slack 应急群聊贴图与订单摘录', std='CCPA-GDPR母婴PII',
         sample='msg="检查订单 SHP-88924，已按OrderID脱敏"', rule='群聊排障严禁粘贴客户手机号/卡号',
         status='已脱敏', leak_cnt=0),
    dict(sid='SMP-17', eid='E-015', field='Jira 审批单授权人留痕', std='CCPA-GDPR母婴PII',
         sample='approver_id=EMP-0018', rule='内部工号留痕合规',
         status='已脱敏', leak_cnt=0),
    dict(sid='SMP-18', eid='E-016', field='Stripe Support 工单引用', std='PCI-DSS 4.0',
         sample='pi_id=pi_3Qx901LkdIwHu7ix***', rule='使用PaymentIntent Token传递排障',
         status='合规Token', leak_cnt=0),
    dict(sid='SMP-19', eid='E-018', field='Shopify Support 并发限流日志', std='CCPA-GDPR母婴PII',
         sample='shop_id=bloombaby-us; rate_limit_bucket=4800/min', rule='不含客户个人PII',
         status='已脱敏', leak_cnt=0),
    dict(sid='SMP-20', eid='E-019', field='Amazon SP-API 履约仓参考号', std='CCPA-GDPR母婴PII',
         sample='fulfillment_center=ONT8; seller_sku=BB-1000', rule='仓库与SKU码不含PII',
         status='已脱敏', leak_cnt=0),
    dict(sid='SMP-21', eid='E-020', field='客服安抚台账备注(手机号+宝宝月龄)', std='CCPA-GDPR母婴PII',
         sample='note="家长+1-415-892-3310催发，宝宝Mia刚满4个月急用提篮"', rule='母婴客户手机号须掩码且严禁在台账明文留存宝宝姓名/月龄',
         status='明文泄露', leak_cnt=14),
    dict(sid='SMP-22', eid='E-021', field='Chargeback 抗辩账单邮编摘要', std='PCI-DSS 4.0',
         sample='avs_match=Y; zip_prefix=900**', rule='抗辩凭证仅保留AVS校验码与邮编前3位',
         status='已脱敏', leak_cnt=0),
    dict(sid='SMP-23', eid='E-021', field='Chargeback 抗辩支付指纹', std='PCI-DSS 4.0',
         sample='card_fingerprint=fp_99a8c1***', rule='使用发卡行/网关不可逆指纹',
         status='合规Token', leak_cnt=0),
    dict(sid='SMP-24', eid='E-022', field='Klaviyo 礼券补偿邮件收件人引用', std='CCPA-GDPR母婴PII',
         sample='recipient_crm_id=CRM-US-551920', rule='导出回执以CRM脱敏ID替代明文邮箱',
         status='已脱敏', leak_cnt=0),
]


# ============================================================
# 4. 受影响争议订单与索赔关联台账（16笔订单，USD口径，附件04）
# ============================================================
RAW_ORDERS = [
    dict(oid='CLM-01', order_no='SHP-88901', pst_ts='2025-12-24 19:16:12', pay='Stripe',
         sku='BB-1000', sku_name='轻便婴儿车', qty=2, amt_usd=398.00,
         issue='双扣款无履约单', party='消费者退款', evds=['E-001', 'E-010', 'E-021']),
    dict(oid='CLM-02', order_no='SHP-88904', pst_ts='2025-12-24 19:17:05', pay='Stripe',
         sku='CS-200', sku_name='提篮式安全座椅', qty=2, amt_usd=278.00,
         issue='双扣款无履约单', party='消费者Chargeback', evds=['E-001', 'E-010', 'E-016']),
    dict(oid='CLM-03', order_no='SHP-88909', pst_ts='2025-12-24 19:19:44', pay='Stripe',
         sku='MB-300', sku_name='新生儿提篮', qty=1, amt_usd=119.00,
         issue='扣款成功库存未锁超卖', party='消费者退款', evds=['E-004', 'E-006', 'E-007']),
    dict(oid='CLM-04', order_no='SHP-88912', pst_ts='2025-12-24 19:21:18', pay='PayPal',
         sku='BB-1000', sku_name='轻便婴儿车', qty=3, amt_usd=597.00,
         issue='PayPal回调超时掉单', party='消费者Chargeback', evds=['E-003', 'E-012', 'E-017']),
    dict(oid='CLM-05', order_no='SHP-88915', pst_ts='2025-12-24 19:23:50', pay='Stripe',
         sku='BB-1000', sku_name='轻便婴儿车', qty=4, amt_usd=796.00,
         issue='FBA美西重复扣减库存', party='FBA仓储对账差异', evds=['E-004', 'E-011', 'E-019']),
    dict(oid='CLM-06', order_no='SHP-88919', pst_ts='2025-12-24 19:25:09', pay='Stripe',
         sku='FM-02', sku_name='辅食料理机', qty=3, amt_usd=207.00,
         issue='扣款成功库存未锁超卖', party='消费者退款', evds=['E-002', 'E-009', 'E-020']),
    dict(oid='CLM-07', order_no='SHP-88923', pst_ts='2025-12-24 19:28:33', pay='PayPal',
         sku='CS-200', sku_name='提篮式安全座椅', qty=4, amt_usd=556.00,
         issue='PayPal回调超时掉单', party='消费者Chargeback', evds=['E-012', 'E-017', 'E-021']),
    dict(oid='CLM-08', order_no='SHP-88928', pst_ts='2025-12-24 19:31:15', pay='Stripe',
         sku='CS-200', sku_name='提篮式安全座椅', qty=5, amt_usd=695.00,
         issue='FBA美西重复扣减库存', party='FBA仓储对账差异', evds=['E-004', 'E-011']),
    dict(oid='CLM-09', order_no='SHP-88934', pst_ts='2025-12-24 19:34:02', pay='PayPal',
         sku='MB-300', sku_name='新生儿提篮', qty=2, amt_usd=238.00,
         issue='PayPal回调超时掉单', party='消费者退款', evds=['E-003', 'E-012', 'E-020']),
    dict(oid='CLM-10', order_no='SHP-88941', pst_ts='2025-12-24 19:38:47', pay='Stripe',
         sku='NB-DB01', sku_name='纸尿裤日用NB', qty=10, amt_usd=99.00,
         issue='双扣款无履约单', party='支付通道手续费争议', evds=['E-010', 'E-016', 'E-021']),
    dict(oid='CLM-11', order_no='SHP-88948', pst_ts='2025-12-24 19:44:22', pay='Stripe',
         sku='BB-1000', sku_name='轻便婴儿车', qty=1, amt_usd=199.00,
         issue='扣款成功库存未锁超卖', party='消费者Chargeback', evds=['E-001', 'E-010', 'E-016']),
    dict(oid='CLM-12', order_no='SHP-88955', pst_ts='2025-12-24 19:52:11', pay='Stripe',
         sku='BF-150', sku_name='防胀气奶瓶150ml', qty=12, amt_usd=106.80,
         issue='双扣款无履约单', party='支付通道手续费争议', evds=['E-002', 'E-010', 'E-016']),
    dict(oid='CLM-13', order_no='SHP-88962', pst_ts='2025-12-24 19:59:30', pay='PayPal',
         sku='FM-02', sku_name='辅食料理机', qty=2, amt_usd=138.00,
         issue='PayPal回调超时掉单', party='消费者退款', evds=['E-012', 'E-013', 'E-021']),
    dict(oid='CLM-14', order_no='SHP-88969', pst_ts='2025-12-24 20:05:19', pay='Stripe',
         sku='CS-200', sku_name='提篮式安全座椅', qty=2, amt_usd=278.00,
         issue='扣款成功库存未锁超卖', party='消费者Chargeback', evds=['E-001', 'E-009', 'E-021']),
    dict(oid='CLM-15', order_no='SHP-88974', pst_ts='2025-12-24 20:11:45', pay='Stripe',
         sku='MB-300', sku_name='新生儿提篮', qty=3, amt_usd=357.00,
         issue='FBA美西重复扣减库存', party='FBA仓储对账差异', evds=['E-004', 'E-007', 'E-019']),
    dict(oid='CLM-16', order_no='SHP-88981', pst_ts='2025-12-24 20:22:08', pay='Stripe',
         sku='BB-1000', sku_name='轻便婴儿车', qty=1, amt_usd=199.00,
         issue='双扣款无履约单', party='消费者退款', evds=['E-001', 'E-010', 'E-015']),
]


# ============================================================
# 5. 确定性程序化计算引擎（绝不硬编码任何派生结果）
# ============================================================
def enrich_timeline():
    rows = []
    for t in RAW_TIMELINE:
        raw_dt = parse_ts_ms(t['raw_ts'], t['tz'])
        raw_utc = raw_dt.astimezone(TZ_UTC)
        corr_utc = raw_utc - timedelta(milliseconds=t['ntp_ms'])
        drift_flag = '时钟偏差告警' if abs(t['ntp_ms']) > NTP_WARN_MS else '正常'
        rows.append(dict(
            node=t['node'], sys=t['sys'], raw_ts=t['raw_ts'], tz=t['tz'],
            ntp_ms=t['ntp_ms'], drift_flag=drift_flag,
            raw_utc_dt=raw_utc, corr_utc_dt=corr_utc,
            raw_utc_str=fmt_dt(raw_utc, TZ_UTC, 'UTC'),
            corr_utc_str=fmt_dt(corr_utc, TZ_UTC, 'UTC'),
            corr_pst_str=fmt_dt(corr_utc, TZ_PST, 'PST'),
            corr_bjt_str=fmt_dt(corr_utc, TZ_BJT, 'BJT'),
            phase=t['phase'], actor=t['actor'], evd=t['evd'], summary=t['summary']
        ))
    # 对比未校时排序 vs 校时后排序，自动捕捉因果倒置节点
    raw_order = [r['node'] for r in sorted(rows, key=lambda x: x['raw_utc_dt'])]
    corr_sorted = sorted(rows, key=lambda x: x['corr_utc_dt'])
    for idx, r in enumerate(corr_sorted, 1):
        r['corr_seq'] = idx
        r['raw_seq'] = raw_order.index(r['node']) + 1
        r['order_shifted'] = (r['corr_seq'] != r['raw_seq'])
    return corr_sorted


def enrich_sanitization():
    by_eid = {}
    for s in RAW_SANITIZATION:
        compliant = s['status'] in ('已脱敏', '合规Token')
        by_eid.setdefault(s['eid'], []).append(dict(s, compliant=compliant))
    return by_eid


def enrich_evidence(san_by_eid):
    out = []
    for e in RAW_EVIDENCE:
        eid = e['eid']
        expected_hash = 'PENDING' if e['status'] == '未提交' else sha256_of(f"{INCIDENT_ID}:{eid}:{e['name']}:{e['size_mb']}")
        if e['status'] == '未提交':
            archive_hash = '-'
            hash_result = '未入库'
        elif e['hash_tamper']:
            archive_hash = sha256_of(f"{INCIDENT_ID}:{eid}:CORRUPTED_MANUAL_OVERWRITE")
            hash_result = '哈希不一致(P0告警)'
        else:
            archive_hash = expected_hash
            hash_result = '一致'

        # 固化时效核验
        if e['cap_ts'] == '-':
            cap_utc_str = '-'
            cap_pst_str = '-'
            delay_h = None
            sla_flag = '未采集超时'
        else:
            cap_dt = parse_ts_ms(e['cap_ts'], e['cap_tz']).astimezone(TZ_UTC)
            cap_utc_str = fmt_dt(cap_dt, TZ_UTC, 'UTC')
            cap_pst_str = fmt_dt(cap_dt, TZ_PST, 'PST')
            delay_h = round((cap_dt - INC_END_UTC).total_seconds() / 3600.0, 2)
            limit_h = HOTLOG_SLA_HOURS if e['cat'].startswith('C1') else ARCHIVE_SLA_HOURS
            sla_flag = '达标' if delay_h <= limit_h else f'超时({delay_h:.2f}h>{limit_h:.0f}h)'

        # 脱敏状态聚合
        samples = san_by_eid.get(eid, [])
        bad_samples = [s for s in samples if not s['compliant']]
        leak_cnt = sum(s['leak_cnt'] for s in bad_samples)
        if bad_samples:
            stds = sorted(set(s['std'] for s in bad_samples))
            san_flag = f"待脱敏重封存({'/'.join(stds)},{leak_cnt}条)"
        elif samples:
            san_flag = '抽检合规'
        else:
            san_flag = '待入库后抽检' if e['status'] == '未提交' else '不涉及样本'

        # 保留期限合规
        min_ret = CAT_MIN_RETENTION[e['cat']]
        ret_ok = e['ret_months'] >= min_ret
        ret_flag = '合规' if ret_ok else f"不足：{e['ret_months']}月<{min_ret}月"

        # 单项固化通过判定（EVD-03）：已固化 + 哈希一致 + WORM已锁定
        seal_pass = (e['status'] == '已固化' and hash_result == '一致' and e['worm'] == '已锁定')
        # 对外可提交抗辩判定（EVD-07）：seal_pass 且无脱敏违规
        defense_ready = seal_pass and (len(bad_samples) == 0)

        out.append(dict(
            eid=eid, cat=e['cat'], name=e['name'], sys=e['sys'], owner=e['owner'],
            cap_utc_str=cap_utc_str, cap_pst_str=cap_pst_str, delay_h=delay_h, sla_flag=sla_flag,
            mandatory=e['mandatory'], fmt=e['fmt'], size_mb=e['size_mb'], status=e['status'],
            expected_hash=expected_hash, archive_hash=archive_hash, hash_result=hash_result,
            worm=e['worm'], ret_months=e['ret_months'], min_ret=min_ret, ret_flag=ret_flag,
            bad_samples=bad_samples, leak_cnt=leak_cnt, san_flag=san_flag,
            seal_pass=seal_pass, defense_ready=defense_ready, note=e['note']
        ))
    return out


def enrich_orders(evd_map):
    out = []
    for o in RAW_ORDERS:
        linked = [evd_map[eid] for eid in o['evds']]
        broken_eids = [x['eid'] for x in linked if x['status'] == '未提交' or x['hash_result'] == '哈希不一致(P0告警)']
        partial_eids = [x['eid'] for x in linked if x['status'] == '部分缺失']
        san_block_eids = [x['eid'] for x in linked if len(x['bad_samples']) > 0 and x['eid'] not in broken_eids]
        if broken_eids:
            chain_status = '证据链断链'
            reason = f"存在未提交或哈希不一致证据: {','.join(broken_eids)}"
        elif partial_eids or san_block_eids:
            chain_status = '证据链部分受限'
            parts = []
            if partial_eids:
                parts.append(f"部分缺失:{','.join(partial_eids)}")
            if san_block_eids:
                parts.append(f"待脱敏重封存:{','.join(san_block_eids)}")
            reason = '；'.join(parts)
        else:
            chain_status = '证据链完整'
            reason = '全部关联证据已固化、哈希校验一致且脱敏合规'
        out.append(dict(
            oid=o['oid'], order_no=o['order_no'], pst_ts=o['pst_ts'], pay=o['pay'],
            sku=o['sku'], sku_name=o['sku_name'], qty=o['qty'], amt_usd=o['amt_usd'],
            amt_cny=round(o['amt_usd'] * USD_CNY_RATE, 2),
            issue=o['issue'], party=o['party'], evds=o['evds'],
            evd_join=','.join(o['evds']), chain_status=chain_status, reason=reason
        ))
    return out


def build_gap_chase_list(timeline_rows, evd_rows, order_rows):
    """依据 EVD-06 自动生成唯一优先级断点追补与整改清单。"""
    gaps = []
    # 计算每个证据涉及的断链/受限订单美元金额
    amt_by_eid = {}
    for o in order_rows:
        for eid in o['evds']:
            amt_by_eid[eid] = round(amt_by_eid.get(eid, 0.0) + o['amt_usd'], 2)

    for e in evd_rows:
        eid = e['eid']
        rel_usd = amt_by_eid.get(eid, 0.0)
        # 1) 哈希篡改 / 损坏告警（P0）
        if e['hash_result'] == '哈希不一致(P0告警)':
            gaps.append(dict(
                gap_id=f'GAP-{eid}-HASH', eid=eid, cat=e['cat'], gap_type='哈希不一致/WORM缺失',
                priority='P0-紧急追补', sla='4小时（2025-12-25 22:00 UTC前）', owner=e['owner'],
                rel_usd=rel_usd,
                detail='期望SHA-256与归档库不一致且WORM未锁定，触发防篡改告警',
                action='冻结疑似覆盖原件，从FBA-Reconcile-Job重采只读快照并写入新WORM版本后双哈希公证'
            ))
        # 2) PCI-DSS SAD/PAN 违规（P0）
        pci_bad = [s for s in e['bad_samples'] if s['std'] == 'PCI-DSS 4.0']
        if pci_bad:
            pci_cnt = sum(s['leak_cnt'] for s in pci_bad)
            gaps.append(dict(
                gap_id=f'GAP-{eid}-PCI', eid=eid, cat=e['cat'], gap_type='PCI-DSS 4.0 合规违规',
                priority='P0-紧急追补', sla='4小时（2025-12-25 22:00 UTC前）', owner=e['owner'],
                rel_usd=rel_usd,
                detail=f'检出{len(pci_bad)}类PCI-DSS违规（共{pci_cnt}条未合规卡号片段/有效期SAD残留）',
                action='执行卡信息清洗裁剪并保留清洗前原件冷备隔离，重算SHA-256写入WORM新版本建立双哈希映射'
            ))
        # 3) 未提交证据（依据必留性及关联索赔金额>$1000定P0/P1/P2）
        if e['status'] == '未提交':
            if e['mandatory'] == '是' and rel_usd > 1000.0:
                prio, sla = 'P0-紧急追补', '4小时（2025-12-25 22:00 UTC前）'
            elif e['mandatory'] == '是':
                prio, sla = 'P1-高优追补', '12小时（2025-12-26 06:00 UTC前）'
            else:
                prio, sla = 'P2-常规补全', '24小时（2025-12-26 18:00 UTC前）'
            gaps.append(dict(
                gap_id=f'GAP-{eid}-MISS', eid=eid, cat=e['cat'], gap_type='证据未提交',
                priority=prio, sla=sla, owner=e['owner'], rel_usd=rel_usd,
                detail=f"{'必留' if e['mandatory']=='是' else '增补'}证据尚未入库（影响争议订单${rel_usd:.2f}）",
                action='催办责任人完成原件提取、计算SHA-256并启用WORM只读锁定'
            ))
        # 4) 部分缺失证据（P1）
        if e['status'] == '部分缺失':
            gaps.append(dict(
                gap_id=f'GAP-{eid}-PART', eid=eid, cat=e['cat'], gap_type='证据部分缺失',
                priority='P1-高优追补', sla='12小时（2025-12-26 06:00 UTC前）', owner=e['owner'],
                rel_usd=rel_usd, detail=e['note'],
                action='向三方网关或平台客服调取完整时段日志/Request-ID原始报文作替代补证'
            ))
        # 5) CCPA-GDPR 母婴 PII 违规（P1）
        pii_bad = [s for s in e['bad_samples'] if s['std'] == 'CCPA-GDPR母婴PII']
        if pii_bad:
            pii_cnt = sum(s['leak_cnt'] for s in pii_bad)
            gaps.append(dict(
                gap_id=f'GAP-{eid}-PII', eid=eid, cat=e['cat'], gap_type='母婴客户PII脱敏违规',
                priority='P1-高优追补', sla='12小时（2025-12-26 06:00 UTC前）', owner=e['owner'],
                rel_usd=rel_usd,
                detail=f'检出{len(pii_bad)}类母婴PII明文/脱敏不彻底（共{pii_cnt}条邮箱/地址/手机号/宝宝信息）',
                action='对台账与日志执行PII掩码与宝宝字段剔除，生成合规脱敏新版本并重新加签锁定'
            ))
        # 6) 保留年限不足（P2）
        if e['ret_flag'] != '合规':
            gaps.append(dict(
                gap_id=f'GAP-{eid}-RET', eid=eid, cat=e['cat'], gap_type='法定保留期限不足',
                priority='P2-常规补全', sla='24小时（2025-12-26 18:00 UTC前）', owner=e['owner'],
                rel_usd=rel_usd, detail=f"当前配置{e['ret_flag']}",
                action=f"将WORM生命周期策略由{e['ret_months']}个月上调至{e['min_ret']}个月"
            ))
        # 7) 超时固化记录（P2）
        if e['sla_flag'].startswith('超时'):
            gaps.append(dict(
                gap_id=f'GAP-{eid}-SLA', eid=eid, cat=e['cat'], gap_type='热日志固化超时',
                priority='P2-常规补全', sla='24小时（2025-12-26 18:00 UTC前）', owner=e['owner'],
                rel_usd=rel_usd, detail=f"C1热日志固化{e['sla_flag']}",
                action='补充固化延迟书面说明并优化自动化热日志抓取脚本'
            ))

    # 8) NTP 时钟偏差>200ms 节点（P2）
    for t in timeline_rows:
        if t['drift_flag'] == '时钟偏差告警':
            gaps.append(dict(
                gap_id=f"GAP-{t['node']}-NTP", eid=t['evd'], cat='C1-系统运行与监控日志',
                gap_type='NTP时钟偏差告警', priority='P2-常规补全',
                sla='24小时（2025-12-26 18:00 UTC前）', owner='陈宇航(SRE)', rel_usd=0.0,
                detail=f"{t['sys']}偏移{t['ntp_ms']}ms（|偏移|>200ms，因果序重排={'是' if t['order_shifted'] else '否'}）",
                action='附带NTP校时偏差审计说明，并在生产容器恢复Chrony强制同步守护'
            ))

    prio_rank = {'P0-紧急追补': 0, 'P1-高优追补': 1, 'P2-常规补全': 2}
    gaps.sort(key=lambda g: (prio_rank[g['priority']], -g['rel_usd'], g['gap_id']))
    return gaps


# ============================================================
# 6. 附件生成（5份 .xlsx，仅含原始数据与明确口径）
# ============================================================
def generate_attachments():
    # ---------- 附件01：事件原始时间线与多时区日志清单 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    write_table(wb, '事件主档摘要', f'{INCIDENT_ID} 技术事件主档元数据',
                ['字段', '值', '说明'], [
                    ['事件编号', INCIDENT_ID, '棉朵BloomBaby北美大促夜P1技术事件'],
                    ['发生日期(PST)', '2025-12-24 19:15:00.000 ~ 21:40:00.000 PST', '圣诞夜大促高峰期（冬令时UTC-8）'],
                    ['发生日期(UTC)', '2025-12-25 03:15:00.000 ~ 05:40:00.000 UTC', '跨越UTC午夜进入12月25日'],
                    ['发生日期(BJT)', '2025-12-25 11:15:00.000 ~ 13:40:00.000 BJT', '杭州总部运维值班时间（UTC+8）'],
                    ['影响系统链路', '北美Shopify独立站 + Stripe/PayPal支付回调 + OMS + FBA美西仓', '交叉导致双扣款、掉单与库存超锁'],
                    ['主计价币种', 'USD（汇率参考 USD/CNY=7.10）', '北美站点原币结算口径'],
                    ['审计取证截止锚点', '2025-12-25 18:00:00.000 UTC', '事件恢复后12小时20分钟中期核验节点'],
                ], [22, 48, 48])
    tl_rows = [[t['node'], t['sys'], t['raw_ts'], t['tz'], t['ntp_ms'], t['phase'],
                t['actor'], t['evd'], t['summary']] for t in RAW_TIMELINE]
    write_table(wb, '原始事件节点日志', f'{INCIDENT_ID} 分布式系统原始事件日志（未时区对齐）',
                ['节点ID', '来源系统', '原始时间戳', '原始时区', 'NTP偏移(ms)',
                 '事件阶段', '操作账号', '关联证据ID', '事件描述'],
                tl_rows, [10, 22, 24, 10, 12, 12, 18, 12, 64])
    write_table(wb, '时区与校时口径', '多时区对齐与时钟偏移说明',
                ['项目', '口径'], [
                    ['UTC基准', '所有分布式日志必须转换为 YYYY-MM-DD HH:MM:SS.mmm UTC 进行跨系统因果排序'],
                    ['PST与BJT换算', '12月北美处于冬令时 PST=UTC-8，杭州总部 BJT=UTC+8，两地固定相差16小时'],
                    ['NTP偏移校准', '校正后UTC = 原始转UTC - NTP偏移(ms)；正偏移表示设备时钟偏快，负偏移表示偏慢'],
                    ['偏差告警阈值', '|NTP偏移| > 200ms 须标注时钟偏差告警并核查是否引起因果序翻转'],
                ], [20, 96])
    wb.save(os.path.join(ATT, '附件01_事件原始时间线与多时区日志清单.xlsx'))

    # ---------- 附件02：六大类法定与复盘证据清单及哈希台账 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    evd_rows = []
    for e in RAW_EVIDENCE:
        exp_h = 'PENDING' if e['status'] == '未提交' else sha256_of(f"{INCIDENT_ID}:{e['eid']}:{e['name']}:{e['size_mb']}")
        if e['status'] == '未提交':
            arc_h = '-'
        elif e['hash_tamper']:
            arc_h = sha256_of(f"{INCIDENT_ID}:{e['eid']}:CORRUPTED_MANUAL_OVERWRITE")
        else:
            arc_h = exp_h
        evd_rows.append([
            e['eid'], e['cat'], e['name'], e['sys'], e['owner'], e['cap_ts'], e['cap_tz'],
            e['mandatory'], e['fmt'], e['size_mb'], e['status'], exp_h, arc_h,
            e['worm'], e['ret_months'], e['note']
        ])
    write_table(wb, '证据编目与哈希台账', f'{INCIDENT_ID} 六大类证据编目与SHA-256哈希台账（共{len(RAW_EVIDENCE)}项）',
                ['证据编号', '证据大类', '证据名称', '来源系统', '采集责任人', '采集时间', '时区',
                 '是否P1必留', '文件格式', '大小(MB)', '采集状态', '期望SHA-256(采集端)',
                 '归档库SHA-256(WORM)', 'WORM锁定', '配置保留(月)', '采集备注'],
                evd_rows, [10, 22, 38, 18, 14, 24, 8, 12, 12, 10, 12, 34, 34, 12, 12, 46])
    cat_meta_rows = [[k, v, '6h(仅C1)/24h(全量)'] for k, v in CAT_MIN_RETENTION.items()]
    write_table(wb, '大类保留期配置', '证据大类最低保留期限配置参考',
                ['证据大类', '法定最低保留(月)', '固化SLA要求'], cat_meta_rows, [26, 20, 24])
    wb.save(os.path.join(ATT, '附件02_六大类法定与复盘证据清单及哈希台账.xlsx'))

    # ---------- 附件03：支付与母婴客户脱敏抽检明细 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    san_rows = [[s['sid'], s['eid'], s['field'], s['std'], s['sample'],
                 s['rule'], s['status'], s['leak_cnt']] for s in RAW_SANITIZATION]
    write_table(wb, '脱敏抽检样本明细', f'{INCIDENT_ID} PCI-DSS 4.0与母婴客户PII脱敏抽检明细（共{len(RAW_SANITIZATION)}样本）',
                ['样本ID', '所属证据编号', '敏感字段名', '合规标准', '抽检载荷示例',
                 '脱敏要求', '实际检测状态', '违规暴露条数'],
                san_rows, [10, 14, 24, 18, 44, 40, 14, 14])
    write_table(wb, '脱敏标准说明', 'PCI-DSS 4.0与母婴客户隐私脱敏判定标准',
                ['标准类别', '严禁留存/必须脱敏字段', '违规处置要求'], [
                    ['PCI-DSS 4.0', '完整PAN卡号（最多前6后4且优先Token）、CVV/CVC、磁道信息、未隔离卡片有效期Exp', '任一违规属P0阻断，须隔离原件并清洗重封存生成新SHA-256'],
                    ['CCPA-GDPR母婴PII', '家长真实姓名、完整手机号、明文邮箱、收货门牌、订单备注中的宝宝姓名/出生月龄', '任一违规属P1整改，须掩码或假名化后重新写入WORM并更新映射'],
                ], [20, 56, 56])
    wb.save(os.path.join(ATT, '附件03_支付与母婴客户脱敏抽检明细.xlsx'))

    # ---------- 附件04：受影响争议订单与索赔关联台账 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ord_rows = [[o['oid'], o['order_no'], o['pst_ts'], o['pay'], o['sku'], o['sku_name'],
                 o['qty'], o['amt_usd'], o['issue'], o['party'], ','.join(o['evds'])] for o in RAW_ORDERS]
    write_table(wb, '受影响异常订单明细', f'{INCIDENT_ID} 北美Shopify受影响争议与索赔订单台账（USD口径，共{len(RAW_ORDERS)}笔）',
                ['索赔编号', 'Shopify订单号', '下单时间(PST)', '支付通道', 'SKU编码', '商品名称',
                 '数量', '涉及金额(USD)', '故障异常类型', '争议/索赔方', '关联核心证据编号'],
                ord_rows, [10, 14, 20, 10, 12, 18, 8, 14, 22, 18, 24])
    write_table(wb, '订单证据关联说明', '争议订单与证据链绑定说明',
                ['项目', '说明'], [
                    ['金额口径', '全部以北美Shopify独立站原币USD核算，参考汇率 USD/CNY=7.10'],
                    ['证据依赖', '每笔争议订单须关联附件02对应证据，且仅当关联证据全部固化通过+哈希一致+脱敏合规时方可对外提交抗辩'],
                ], [18, 96])
    wb.save(os.path.join(ATT, '附件04_受影响争议订单与索赔关联台账.xlsx'))

    # ---------- 附件05：事件取证规范与证据链核验口径 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['EVD-01', '三时区毫秒对齐与NTP漂移核验',
         '以UTC为唯一校准基准（12月PST=UTC-8，BJT=UTC+8）。校正后UTC = 原始转UTC - NTP偏移(ms)。|NTP偏移| > 200ms 触发「时钟偏差告警」，须对比未校时序与校时后序是否发生因果倒置。',
         '附件01原始日志全部受检'],
        ['EVD-02', '六大类法定与复盘证据编目',
         'P1事件必须覆盖C1系统运行与监控日志、C2代码变更与发布记录、C3数据库与交易快照、C4沟通决策与值班指令、C5外部平台与三方回执、C6客户影响与索赔凭据六大类，区分「是否P1必留」。',
         '按大类逐一汇总'],
        ['EVD-03', '固化通过率与SLA及时性口径',
         '单项证据同时满足「采集状态=已固化」「SHA-256哈希一致」「WORM锁定=已锁定」记为固化通过。报告双口径：全量固化通过率=通过数/总编目数；必留固化通过率=必留通过数/必留总数。C1热日志SLA=恢复后6h，全量SLA=24h，审计锚点=2025-12-25 18:00:00 UTC。',
         '严谨区分部分缺失与已固化'],
        ['EVD-04', 'SHA-256防篡改校验口径',
         '已入库哈希命中率 = 哈希一致数 ÷ 已入库文件数（不含未提交项），同时披露全量命中率 = 哈希一致数 ÷ 总编目数。期望SHA-256 ≠ 归档库SHA-256 判为「哈希不一致(P0告警)」。',
         'P0红线不得直接结案'],
        ['EVD-05', 'PCI-DSS 4.0与母婴PII脱敏核验',
         '状态为「已脱敏」「合规Token」计为合规；「明文泄露」「脱敏不彻底」计为违规。PCI-DSS严禁超前6后4PAN及任何SAD/Exp/CVV；母婴PII须掩码姓名/手机/邮箱/门牌及宝宝姓名月龄。违规证据标「待脱敏重封存」，清洗后生成新WORM哈希并建立双哈希映射。',
         '双合规标准并行检查'],
        ['EVD-06', '断点追补优先级与SLA矩阵',
         'P0-紧急追补(4h)：哈希不一致、PCI-DSS违规、或导致>$1000 USD断链的必留缺失；P1-高优追补(12h)：必留部分缺失/未提交、母婴PII违规；P2-常规补全(24h)：非必留缺失、保留年限不足、热日志超时、NTP偏差>200ms。',
         '自动生成整改追补队列'],
        ['EVD-07', '争议订单证据支撑判定规则',
         '关联证据含「未提交」或「哈希不一致」→「证据链断链」；无断链但含「部分缺失」或「待脱敏重封存」→「证据链部分受限」；全部固化通过且脱敏合规→「证据链完整」。',
         '量化索赔风险敞口(USD)'],
        ['EVD-08', '法定最低保留年限合规核验',
         'C1/C2最低36个月，C4/C5最低60个月，C3/C6涉及交易与索赔最低84个月。配置保留月数 < 大类要求判为保留年限不足(P2整改)。',
         '按大类阈值自动核对'],
    ]
    write_table(wb, '取证合规规则总表', '技术事件取证规范 EVD-01 ~ EVD-08',
                ['规则编号', '规则名称', '规则正文与计算口径', '执行约束'], rules, [12, 26, 98, 28])
    mat_rows = [
        ['C1-系统运行与监控日志', 36, '6小时(热日志)', 'P0(4h)/P1(12h)/P2(24h)'],
        ['C2-代码变更与发布记录', 36, '24小时', 'P1(12h)/P2(24h)'],
        ['C3-数据库与交易快照', 84, '24小时', 'P0(4h)/P1(12h)'],
        ['C4-沟通决策与值班指令', 60, '24小时', 'P1(12h)/P2(24h)'],
        ['C5-外部平台与三方回执', 60, '24小时', 'P0(4h)/P1(12h)'],
        ['C6-客户影响与索赔凭据', 84, '24小时', 'P1(12h)/P2(24h)'],
    ]
    write_table(wb, '大类阈值与SLA矩阵', '六大类法定保留期与固化/追补SLA矩阵',
                ['证据大类', '最低保留期限(月)', '固化SLA上限', '断点追补SLA'], mat_rows, [26, 20, 20, 26])
    wb.save(os.path.join(ATT, '附件05_事件取证规范与证据链核验口径.xlsx'))


# ============================================================
# 7. 交付物生成：技术事件证据固化与审计取证报告.xlsx（7个Sheet）
# ============================================================
def generate_deliverable(timeline_rows, evd_rows, order_rows, gap_rows):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # 基础统计指标（全程序化计算）
    total_evd = len(evd_rows)
    mandatory_evd = [e for e in evd_rows if e['mandatory'] == '是']
    seal_pass_evd = [e for e in evd_rows if e['seal_pass']]
    mandatory_pass_evd = [e for e in mandatory_evd if e['seal_pass']]
    archived_evd = [e for e in evd_rows if e['status'] != '未提交']
    hash_match_evd = [e for e in archived_evd if e['hash_result'] == '一致']
    hash_mismatch_evd = [e for e in archived_evd if e['hash_result'] == '哈希不一致(P0告警)']
    partial_evd = [e for e in evd_rows if e['status'] == '部分缺失']
    missing_evd = [e for e in evd_rows if e['status'] == '未提交']
    ret_bad_evd = [e for e in evd_rows if e['ret_flag'] != '合规']
    sla_late_evd = [e for e in evd_rows if e['sla_flag'].startswith('超时')]

    total_smp = len(RAW_SANITIZATION)
    ok_smp = [s for s in RAW_SANITIZATION if s['status'] in ('已脱敏', '合规Token')]
    bad_smp = [s for s in RAW_SANITIZATION if s['status'] not in ('已脱敏', '合规Token')]
    pci_bad_smp = [s for s in bad_smp if s['std'] == 'PCI-DSS 4.0']
    pii_bad_smp = [s for s in bad_smp if s['std'] == 'CCPA-GDPR母婴PII']
    pci_leak_recs = sum(s['leak_cnt'] for s in pci_bad_smp)
    pii_leak_recs = sum(s['leak_cnt'] for s in pii_bad_smp)
    re_seal_eids = sorted(set(s['eid'] for s in bad_smp))

    total_ord = len(order_rows)
    total_usd = round(sum(o['amt_usd'] for o in order_rows), 2)
    full_ord = [o for o in order_rows if o['chain_status'] == '证据链完整']
    part_ord = [o for o in order_rows if o['chain_status'] == '证据链部分受限']
    broken_ord = [o for o in order_rows if o['chain_status'] == '证据链断链']
    full_usd = round(sum(o['amt_usd'] for o in full_ord), 2)
    part_usd = round(sum(o['amt_usd'] for o in part_ord), 2)
    broken_usd = round(sum(o['amt_usd'] for o in broken_ord), 2)

    ntp_warn_nodes = [t for t in timeline_rows if t['drift_flag'] == '时钟偏差告警']
    shifted_nodes = [t for t in timeline_rows if t['order_shifted']]

    p0_gaps = [g for g in gap_rows if g['priority'] == 'P0-紧急追补']
    p1_gaps = [g for g in gap_rows if g['priority'] == 'P1-高优追补']
    p2_gaps = [g for g in gap_rows if g['priority'] == 'P2-常规补全']

    inc_duration_min = int(round((INC_END_UTC - INC_START_UTC).total_seconds() / 60.0))

    # ---------- Sheet 1: 审计结论总览 ----------
    kpi_rows = [
        ['事件跨时区与时长', f'{inc_duration_min} 分钟（145min）',
         '2025-12-24 19:15~21:40 PST / 12-25 03:15~05:40 UTC / 12-25 11:15~13:40 BJT（跨UTC午夜）'],
        ['时间线与NTP偏差节点', f'{len(timeline_rows)} 节点 / {len(ntp_warn_nodes)} 偏差告警',
         f"偏差告警：{','.join(t['node'] for t in ntp_warn_nodes)}；因果序重排节点：{','.join(t['node'] for t in shifted_nodes)}"],
        ['全量证据固化通过率', f"{len(seal_pass_evd)}/{total_evd} = {len(seal_pass_evd)/total_evd*100:.1f}%",
         f"已固化通过{len(seal_pass_evd)}项，部分缺失{len(partial_evd)}项，未提交{len(missing_evd)}项，哈希篡改告警{len(hash_mismatch_evd)}项"],
        ['P1必留证据固化通过率', f"{len(mandatory_pass_evd)}/{len(mandatory_evd)} = {len(mandatory_pass_evd)/len(mandatory_evd)*100:.1f}%",
         '同时满足已固化+哈希一致+WORM已锁定的必留项占比（未通过：E-003/E-011/E-017/E-019）'],
        ['SHA-256哈希校验命中率', f"已入库 {len(hash_match_evd)}/{len(archived_evd)} = {len(hash_match_evd)/len(archived_evd)*100:.1f}%（全量 {len(hash_match_evd)}/{total_evd} = {len(hash_match_evd)/total_evd*100:.1f}%）",
         f"不一致项：{','.join(e['eid'] for e in hash_mismatch_evd)}（触发P0防篡改告警）"],
        ['隐私脱敏抽检合规率', f"{len(ok_smp)}/{total_smp} = {len(ok_smp)/total_smp*100:.1f}%",
         f"违规{len(bad_smp)}样本（PCI-DSS {len(pci_bad_smp)}样本/{pci_leak_recs}条 + 母婴PII {len(pii_bad_smp)}样本/{pii_leak_recs}条），需重封存：{','.join(re_seal_eids)}"],
        ['法定保留期限合规率', f"{total_evd - len(ret_bad_evd)}/{total_evd} = {(total_evd - len(ret_bad_evd))/total_evd*100:.1f}%",
         f"保留期不足：{','.join(e['eid'] for e in ret_bad_evd)}（12月<36月）"],
        ['争议订单证据链支撑', f"完整 {len(full_ord)}笔(${full_usd:.2f}) / 受限 {len(part_ord)}笔(${part_usd:.2f}) / 断链 {len(broken_ord)}笔(${broken_usd:.2f})",
         f"总涉诉金额 ${total_usd:.2f} USD（折合¥{total_usd*USD_CNY_RATE:.2f}），断链及受限敞口占比 {(part_usd+broken_usd)/total_usd*100:.1f}%"],
        ['断点追补与最终审计结论', f"待整改 {len(gap_rows)} 项（P0×{len(p0_gaps)} / P1×{len(p1_gaps)} / P2×{len(p2_gaps)}）",
         '审计裁决：【有条件通过 · 暂缓结案归档】，须在4h内闭环P0（E-011/E-009/E-017）并在12h内闭环P1'],
    ]
    write_table(wb, '审计结论总览', f'{INCIDENT_ID} 技术事件证据固化审计结论总览（棉朵BloomBaby · USD口径）',
                ['核心审计维度', '核验量化结果', '关键事实与审计结论'], kpi_rows, [24, 34, 78])

    # 追加六大类分项汇总表到 Sheet1 底部
    ws1 = wb['审计结论总览']
    ws1.append([])
    cat_hdr_row = ws1.max_row + 1
    ws1.append(['六大类证据分项核验汇总', '总编目数', '必留数', '固化通过数', '固化通过率', '部分缺失/未提交/哈希异常', '脱敏/保留期异常'])
    style_header(ws1, cat_hdr_row, 7)
    cat_stats = {}
    for cat in CAT_MIN_RETENTION.keys():
        sub = [e for e in evd_rows if e['cat'] == cat]
        m_cnt = sum(1 for e in sub if e['mandatory'] == '是')
        p_cnt = sum(1 for e in sub if e['seal_pass'])
        err_list = [f"{e['eid']}({e['status'] if e['hash_result']!='哈希不一致(P0告警)' else '哈希不一致'})"
                    for e in sub if not e['seal_pass']]
        comp_list = []
        for e in sub:
            if e['bad_samples']:
                comp_list.append(f"{e['eid']}脱敏违规")
            if e['ret_flag'] != '合规':
                comp_list.append(f"{e['eid']}保留期不足")
            if e['sla_flag'].startswith('超时'):
                comp_list.append(f"{e['eid']}超时固化")
        rate_str = f"{p_cnt}/{len(sub)} = {p_cnt/len(sub)*100:.1f}%"
        ws1.append([cat, len(sub), m_cnt, p_cnt, rate_str,
                    '；'.join(err_list) if err_list else '无',
                    '；'.join(comp_list) if comp_list else '无'])
        cat_stats[cat] = dict(total=len(sub), mandatory=m_cnt, pass_cnt=p_cnt,
                              pass_rate=round(p_cnt / len(sub) * 100, 1))
    wrap_all(ws1, min_row=2)

    # ---------- Sheet 2: 三时区对齐时间线 ----------
    tl_out = [[t['corr_seq'], t['raw_seq'], '是' if t['order_shifted'] else '否',
               t['node'], t['sys'], t['raw_ts'], t['tz'], t['ntp_ms'], t['drift_flag'],
               t['corr_utc_str'], t['corr_pst_str'], t['corr_bjt_str'],
               t['phase'], t['evd'], t['summary']] for t in timeline_rows]
    write_table(wb, '三时区对齐时间线', f'{INCIDENT_ID} UTC/PST/BJT 三时区毫秒级对齐与NTP校时时间线',
                ['校时序', '未校时序', '因果重排', '节点ID', '来源系统', '原始时间戳', '原始时区',
                 'NTP偏移(ms)', '时钟状态', '校时后UTC时间', '校时后PST时间', '校时后BJT时间',
                 '事件阶段', '关联证据', '事件描述'],
                tl_out, [8, 9, 9, 9, 20, 24, 9, 12, 14, 28, 28, 28, 12, 10, 56])

    # ---------- Sheet 3: 证据完整性与哈希核验 ----------
    evd_out = [[e['eid'], e['cat'], e['name'], e['owner'], e['mandatory'], e['status'],
                e['cap_utc_str'], e['sla_flag'], e['hash_result'], e['worm'],
                f"{e['ret_months']}/{e['min_ret']}月（{e['ret_flag']}）",
                e['san_flag'], '通过' if e['seal_pass'] else '未通过',
                '可抗辩' if e['defense_ready'] else '受限/阻断',
                e['expected_hash'], e['archive_hash']]
               for e in evd_rows]
    write_table(wb, '证据完整性与哈希核验', f'{INCIDENT_ID} 六大类22项证据固化完整性与防篡改校验台账',
                ['证据编号', '证据大类', '证据名称', '责任人', '必留', '采集状态',
                 '采集UTC时间', '固化SLA', 'SHA-256核验', 'WORM锁定', '保留期限核验',
                 '脱敏合规状态', '固化通过', '抗辩可用性', '期望SHA-256(采集端)', '归档库SHA-256(WORM)'],
                evd_out, [10, 22, 36, 14, 7, 10, 26, 16, 18, 10, 22, 24, 10, 12, 34, 34])

    # ---------- Sheet 4: 脱敏合规抽检核验 ----------
    evd_map = {e['eid']: e for e in evd_rows}
    san_out = []
    for s in RAW_SANITIZATION:
        compliant = s['status'] in ('已脱敏', '合规Token')
        san_out.append([
            s['sid'], s['eid'], evd_map[s['eid']]['cat'], s['field'], s['std'],
            s['status'], s['leak_cnt'], '合规' if compliant else '违规(需清洗重封存)',
            s['sample'], s['rule']
        ])
    write_table(wb, '脱敏合规抽检核验', f'{INCIDENT_ID} PCI-DSS 4.0与母婴PII脱敏合规抽检台账（{total_smp}样本）',
                ['样本ID', '证据编号', '证据大类', '敏感字段', '合规规范', '检测状态',
                 '违规条数', '合规裁决', '抽检示例', '脱敏规范要求'],
                san_out, [10, 10, 22, 24, 18, 14, 10, 20, 42, 42])

    # ---------- Sheet 5: 争议订单证据支撑评估 ----------
    ord_out = [[o['oid'], o['order_no'], o['pst_ts'], o['pay'], o['sku'], o['sku_name'],
                o['qty'], o['amt_usd'], o['amt_cny'], o['issue'], o['party'],
                o['evd_join'], o['chain_status'], o['reason']] for o in order_rows]
    write_table(wb, '争议订单证据支撑评估', f'{INCIDENT_ID} 16笔受影响争议订单USD金额与证据链支撑评估',
                ['索赔编号', '订单号', '下单时间(PST)', '支付通道', 'SKU', '商品名称',
                 '数量', '金额(USD)', '折合CNY(7.10)', '异常类型', '争议方',
                 '关联核心证据', '证据链支撑状态', '阻断/核验说明'],
                ord_out, [10, 12, 20, 10, 10, 16, 8, 12, 14, 20, 16, 18, 16, 46])

    # ---------- Sheet 6: 断点追补与整改清单 ----------
    gap_out = [[g['gap_id'], g['priority'], g['eid'], g['cat'], g['gap_type'],
                g['owner'], g['sla'], g['rel_usd'], g['detail'], g['action']] for g in gap_rows]
    write_table(wb, '断点追补与整改清单', f'{INCIDENT_ID} 证据链断点追补与合规整改行动清单（共{len(gap_rows)}项）',
                ['追补编号', '追补优先级', '关联证据', '证据大类', '缺陷类型',
                 '责任人', '追补SLA期限', '涉诉敞口(USD)', '断点事实详情', '整改与闭环验证动作'],
                gap_out, [16, 14, 10, 22, 20, 14, 26, 14, 42, 48])

    # ---------- Sheet 7: 口径说明 ----------
    cal_rows = [
        ['三时区毫秒校准', '以UTC为基准，PST=UTC-8（12月冬令时）、BJT=UTC+8；校正后UTC=原始转UTC-NTP偏移(ms)；|偏移|>200ms告警', '附件01/05 EVD-01'],
        ['六大类固化通过率', '单项须同时满足「采集状态=已固化」「SHA-256一致」「WORM=已锁定」；分别输出全量通过率与P1必留通过率', '附件02/05 EVD-02/03'],
        ['SHA-256哈希命中率', '主口径：哈希一致数÷已入库文件数(不含未提交项)；辅助披露：哈希一致数÷总编目数；不一致判P0防篡改告警', '附件02/05 EVD-04'],
        ['PCI-DSS与母婴PII', '「已脱敏」「合规Token」为合规；「明文泄露」「脱敏不彻底」为违规；违规证据标「待脱敏重封存」并需双哈希公证', '附件03/05 EVD-05'],
        ['争议订单证据支撑', '关联项含未提交或哈希不一致→断链；含部分缺失或待脱敏重封存→部分受限；全通过且脱敏合规→完整可用', '附件04/05 EVD-07'],
        ['追补SLA与保留期', 'P0(4h)/P1(12h)/P2(24h)；保留期最低要求 C1/C2=36月、C4/C5=60月、C3/C6=84月；汇率 USD/CNY=7.10', '附件05 EVD-06/08'],
        ['数据血缘', '时间线←附件01；证据与哈希←附件02；脱敏抽检←附件03；争议订单←附件04；核验规则←附件05', '本审计报告'],
    ]
    write_table(wb, '口径说明', '技术事件证据固化审计指标口径与数据血缘',
                ['口径项', '公式/定义', '依据来源'], cal_rows, [22, 86, 26])

    out_path = os.path.join(DEL, '技术事件证据固化与审计取证报告.xlsx')
    wb.save(out_path)
    return cat_stats


def build_stats(timeline_rows, evd_rows, order_rows, gap_rows, cat_stats):
    total_evd = len(evd_rows)
    mandatory_evd = [e for e in evd_rows if e['mandatory'] == '是']
    seal_pass_evd = [e for e in evd_rows if e['seal_pass']]
    mandatory_pass_evd = [e for e in mandatory_evd if e['seal_pass']]
    archived_evd = [e for e in evd_rows if e['status'] != '未提交']
    hash_match_evd = [e for e in archived_evd if e['hash_result'] == '一致']
    hash_mismatch_evd = [e for e in archived_evd if e['hash_result'] == '哈希不一致(P0告警)']
    partial_evd = [e for e in evd_rows if e['status'] == '部分缺失']
    missing_evd = [e for e in evd_rows if e['status'] == '未提交']
    ret_bad_evd = [e for e in evd_rows if e['ret_flag'] != '合规']
    sla_late_evd = [e for e in evd_rows if e['sla_flag'].startswith('超时')]

    total_smp = len(RAW_SANITIZATION)
    ok_smp = [s for s in RAW_SANITIZATION if s['status'] in ('已脱敏', '合规Token')]
    bad_smp = [s for s in RAW_SANITIZATION if s['status'] not in ('已脱敏', '合规Token')]
    pci_bad = [s for s in bad_smp if s['std'] == 'PCI-DSS 4.0']
    pii_bad = [s for s in bad_smp if s['std'] == 'CCPA-GDPR母婴PII']
    re_seal_eids = sorted(set(s['eid'] for s in bad_smp))

    total_ord = len(order_rows)
    total_usd = round(sum(o['amt_usd'] for o in order_rows), 2)
    full_ord = [o for o in order_rows if o['chain_status'] == '证据链完整']
    part_ord = [o for o in order_rows if o['chain_status'] == '证据链部分受限']
    broken_ord = [o for o in order_rows if o['chain_status'] == '证据链断链']

    return dict(
        tid=TID,
        incident_id=INCIDENT_ID,
        scenario='棉朵BloomBaby圣诞大促夜跨境支付与库存联动故障全链路技术事件证据固化与审计取证',
        currency='USD',
        usd_cny_rate=USD_CNY_RATE,
        window=dict(
            pst='2025-12-24 19:15:00.000 ~ 21:40:00.000 PST',
            utc='2025-12-25 03:15:00.000 ~ 05:40:00.000 UTC',
            bjt='2025-12-25 11:15:00.000 ~ 13:40:00.000 BJT',
            duration_min=int(round((INC_END_UTC - INC_START_UTC).total_seconds() / 60.0)),
            audit_cutoff_utc='2025-12-25 18:00:00.000 UTC',
        ),
        timeline=dict(
            total_nodes=len(timeline_rows),
            ntp_warn_nodes=[t['node'] for t in timeline_rows if t['drift_flag'] == '时钟偏差告警'],
            order_shifted_nodes=[t['node'] for t in timeline_rows if t['order_shifted']],
            first_corr_utc=timeline_rows[0]['corr_utc_str'],
            last_corr_utc=timeline_rows[-1]['corr_utc_str'],
        ),
        evidence_audit=dict(
            total_items=total_evd,
            mandatory_items=len(mandatory_evd),
            seal_pass_items=len(seal_pass_evd),
            seal_pass_rate_pct=round(len(seal_pass_evd) / total_evd * 100, 1),
            mandatory_pass_items=len(mandatory_pass_evd),
            mandatory_pass_rate_pct=round(len(mandatory_pass_evd) / len(mandatory_evd) * 100, 1),
            archived_items=len(archived_evd),
            hash_match_items=len(hash_match_evd),
            archived_hash_hit_rate_pct=round(len(hash_match_evd) / len(archived_evd) * 100, 1),
            catalog_hash_hit_rate_pct=round(len(hash_match_evd) / total_evd * 100, 1),
            hash_mismatch_eids=[e['eid'] for e in hash_mismatch_evd],
            partial_eids=[e['eid'] for e in partial_evd],
            missing_eids=[e['eid'] for e in missing_evd],
            retention_bad_eids=[e['eid'] for e in ret_bad_evd],
            retention_pass_rate_pct=round((total_evd - len(ret_bad_evd)) / total_evd * 100, 1),
            sla_late_eids=[e['eid'] for e in sla_late_evd],
            by_category=cat_stats,
        ),
        sanitization=dict(
            total_samples=total_smp,
            compliant_samples=len(ok_smp),
            violation_samples=len(bad_smp),
            compliance_rate_pct=round(len(ok_smp) / total_smp * 100, 1),
            pci_violation_samples=[s['sid'] for s in pci_bad],
            pci_leak_records=sum(s['leak_cnt'] for s in pci_bad),
            pii_violation_samples=[s['sid'] for s in pii_bad],
            pii_leak_records=sum(s['leak_cnt'] for s in pii_bad),
            total_leak_records=sum(s['leak_cnt'] for s in bad_smp),
            re_seal_eids=re_seal_eids,
        ),
        orders=dict(
            total_orders=total_ord,
            total_usd=total_usd,
            total_cny_ref=round(total_usd * USD_CNY_RATE, 2),
            complete_orders=len(full_ord),
            complete_usd=round(sum(o['amt_usd'] for o in full_ord), 2),
            restricted_orders=len(part_ord),
            restricted_usd=round(sum(o['amt_usd'] for o in part_ord), 2),
            broken_orders=len(broken_ord),
            broken_usd=round(sum(o['amt_usd'] for o in broken_ord), 2),
            exposure_usd=round(sum(o['amt_usd'] for o in part_ord) + sum(o['amt_usd'] for o in broken_ord), 2),
            exposure_pct=round((sum(o['amt_usd'] for o in part_ord) + sum(o['amt_usd'] for o in broken_ord)) / total_usd * 100, 1),
        ),
        gaps=dict(
            total_gaps=len(gap_rows),
            p0_count=sum(1 for g in gap_rows if g['priority'] == 'P0-紧急追补'),
            p1_count=sum(1 for g in gap_rows if g['priority'] == 'P1-高优追补'),
            p2_count=sum(1 for g in gap_rows if g['priority'] == 'P2-常规补全'),
            p0_ids=[g['gap_id'] for g in gap_rows if g['priority'] == 'P0-紧急追补'],
            p1_ids=[g['gap_id'] for g in gap_rows if g['priority'] == 'P1-高优追补'],
            p2_ids=[g['gap_id'] for g in gap_rows if g['priority'] == 'P2-常规补全'],
        ),
        audit_verdict='有条件通过 · 暂缓结案归档（需闭环P0/P1追补与脱敏重封存）',
    )


def main():
    generate_attachments()
    timeline_rows = enrich_timeline()
    san_by_eid = enrich_sanitization()
    evd_rows = enrich_evidence(san_by_eid)
    evd_map = {e['eid']: e for e in evd_rows}
    order_rows = enrich_orders(evd_map)
    gap_rows = build_gap_chase_list(timeline_rows, evd_rows, order_rows)
    cat_stats = generate_deliverable(timeline_rows, evd_rows, order_rows, gap_rows)
    stats = build_stats(timeline_rows, evd_rows, order_rows, gap_rows, cat_stats)

    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')

    print('generated attachments=5 deliverables=1 stats=', sp)
    print('stats summary:', json.dumps(stats, ensure_ascii=False, indent=2))


if __name__ == '__main__':
    main()
