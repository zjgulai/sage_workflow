#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037470616932137 跟踪技术根因整改（P2 meta_hit=false）
# 场景：棉朵BloomBaby 跨境多平台（Amazon US/EU、Shopify独立站、TikTok Shop US/UK、
# Mercado Libre MX 及海外仓履行系统）2025 H2（基准日 2026-01-10，USD主口径）
# 16项接口限流熔断、多币种汇率锁防错（USD/EUR/MXN）、GDPR/CCPA母婴隐私日志脱敏、
# 海外仓Webhook幂等根因整改闭环审计。
# 产出：attachments 5份 + deliverables 1份（6 sheet）+ tmp/stats.json。
from datetime import datetime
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

TID = '7709037470616932137'
AUDIT_DATE = '2026-01-10'
PERIOD = '2025 H2 (2025-07-01~2025-12-31)'
FX_CNY = {'USD': 7.10, 'EUR': 7.80, 'MXN': 0.41}
SLA_DAYS = {'P1': 14, 'P2': 30, 'P3': 45}
EVIDENCE_TYPES = [
    'PR/代码合入与配置变更单',
    '灰度/上线发布单',
    '跨境合规审计签章/DPO或法务留痕',
    '生产监控观察期指标截图(≥14天)',
    '复发与拦截验证日志',
]

# ============================================================
# 1. 原始输入数据：12起跨境技术事件（附件01 Sheet1）
# ============================================================
INCIDENTS = [
    dict(inc='INC-XB-2025-001', date='2025-09-14', platform='Amazon US / Amazon EU',
         warehouse='FBA-USW / FBA-EU', sku='NB-DB01 / FW-80', sev='P1',
         domain='接口限流熔断', loss=28500.00, ccy='USD',
         summary='SP-API Feeds/Orders令牌桶突发限流429雪崩，库存同步延迟4.2h造成超卖赔付'),
    dict(inc='INC-XB-2025-002', date='2025-10-18', platform='TikTok Shop US / TikTok Shop UK',
         warehouse='FBA-USW / WH-UK01', sku='BF-150 / FM-02', sev='P1',
         domain='接口限流熔断', loss=19400.00, ccy='USD',
         summary='达人直播专场高并发拉爆商品库存同步网关，缺少熔断降级导致下单大面积超时'),
    dict(inc='INC-XB-2025-003', date='2025-11-28', platform='Shopify US / Shopify EU',
         warehouse='FBA-USW / FBA-EU', sku='BB-1000 / CS-200', sev='P2',
         domain='接口限流熔断', loss=11200.00, ccy='USD',
         summary='黑五Admin GraphQL读写共享连接池触及Leaky-Bucket限流阈值，履约回写阻塞'),
    dict(inc='INC-XB-2025-004', date='2025-12-08', platform='Mercado Libre MX',
         warehouse='WH-MX01', sku='NB-DB01 / SC-250', sev='P3',
         domain='接口限流熔断', loss=142000.00, ccy='MXN',
         summary='墨西哥站促销改价同步缺乏退避上限，引发接口限流重试风暴'),
    dict(inc='INC-XB-2025-005', date='2025-08-22', platform='Shopify EU / Shopify US',
         warehouse='FBA-EU', sku='BB-1000 / CM-90', sev='P1',
         domain='多币种汇率锁防错', loss=14200.00, ccy='EUR',
         summary='EUR/USD结账页汇率锁TTL与支付网关异步确认错配，导致大件婴儿车汇差短收'),
    dict(inc='INC-XB-2025-006', date='2025-11-11', platform='Mercado Libre MX',
         warehouse='WH-MX01', sku='BB-1000 / MB-300', sev='P1',
         domain='多币种汇率锁防错', loss=426000.00, ccy='MXN',
         summary='MXN满减优惠叠加汇率截断四舍五入错误，造成高客单价提篮负毛利错价成交'),
    dict(inc='INC-XB-2025-007', date='2025-11-29', platform='Amazon EU (DE/UK)',
         warehouse='FBA-EU / WH-UK01', sku='CS-200 / BS-4', sev='P2',
         domain='多币种汇率锁防错', loss=17750.00, ccy='EUR',
         summary='欧洲德英跨区VAT含税价与EUR/USD结算锁冲突，触发财务对账长短款'),
    dict(inc='INC-XB-2025-008', date='2025-10-05', platform='TikTok Shop US / TikTok Shop UK',
         warehouse='FBA-USW / WH-UK01', sku='MP-60 / BS-300', sev='P2',
         domain='多币种汇率锁防错', loss=7400.00, ccy='USD',
         summary='跨境退款未锚定原订单FX Lock ID，按实时现汇退回叠加券分摊误差产生汇损'),
    dict(inc='INC-XB-2025-009', date='2025-09-20', platform='Amazon EU / Shopify EU / TikTok Shop UK',
         warehouse='FBA-EU / WH-UK01', sku='NB-DB01 / CM-50 / SW-60', sev='P1',
         domain='GDPR/CCPA母婴隐私脱敏', loss=11360.00, ccy='EUR',
         summary='母婴档案（宝宝月龄/邮箱/地址）明文打入ELK异常堆栈，且隐私删数未级联数仓，触发GDPR告警'),
    dict(inc='INC-XB-2025-010', date='2025-11-15', platform='Shopify US / Amazon US',
         warehouse='FBA-USW', sku='BF-150 / TK-100 / CS-200', sev='P1',
         domain='GDPR/CCPA母婴隐私脱敏', loss=11000.00, ccy='USD',
         summary='加州用户手机号与收货地址明文写入Edge CDN调试日志且缺少KMS密钥轮换CI校验，涉CCPA/DPP风险'),
    dict(inc='INC-XB-2025-011', date='2025-08-05', platform='Amazon US / Amazon EU',
         warehouse='FBA-USW / FBA-EU', sku='NB-DB01 / BB-1000 / CS-200', sev='P1',
         domain='海外仓Webhook幂等', loss=34000.00, ccy='USD',
         summary='FBA美西仓入库与欧洲仓退单取消Webhook超时重试/乱序到达，触发库存翻倍虚增与二次退款'),
    dict(inc='INC-XB-2025-012', date='2025-11-26', platform='Mercado Libre MX / TikTok Shop UK',
         warehouse='WH-MX01 / WH-UK01', sku='BB-1000 / FM-02 / FW-80', sev='P2',
         domain='海外仓Webhook幂等', loss=20000.00, ccy='USD',
         summary='墨西哥海外仓出库面单Webhook乱序重放致重复发运清关，及英国仓物流轨迹回跳异常'),
]

# ============================================================
# 2. 原始输入数据：16项CAPA主台账（附件01 Sheet2）
# ============================================================
CAPAS = [
    # ---------- Domain 1: 接口限流熔断 ----------
    dict(capa='CAPA-XB-01', inc='INC-XB-2025-001', team='跨境API网关组', owner='陈志远',
         platform='Amazon US / Amazon EU', warehouse='FBA-USW / FBA-EU', sku='NB-DB01 / FW-80',
         domain='接口限流熔断', sev='P1', risk='高',
         issue='SP-API Feeds/Orders配额突增触发429雪崩',
         root_cat='配置与阈值缺失', why5='突发流量缺少自适应令牌桶与区域隔离熔断',
         fix_type='治本-架构/代码改造', fix_desc='重构自适应令牌桶+指数退避+Sentinel美欧分仓隔离熔断器',
         opened='2025-09-16', due='2025-09-30', ext_ok='否', ext_due='',
         submitted='2025-09-29', self_status='已关闭', note='按期提交全套压测及美欧全量发布证明'),
    dict(capa='CAPA-XB-02', inc='INC-XB-2025-002', team='直播营销技术组', owner='林嘉诚',
         platform='TikTok Shop US / TikTok Shop UK', warehouse='FBA-USW / WH-UK01', sku='BF-150 / FM-02',
         domain='接口限流熔断', sev='P1', risk='高',
         issue='直播爆发并发拉爆库存同步网关缺熔断降级',
         root_cat='设计缺陷', why5='热销商品未启用本地边缘缓存且主从站降级开关未同步',
         fix_type='治本-架构/代码改造', fix_desc='上线边缘缓存+非核心字段熔断降级开关+分布式限流',
         opened='2025-10-20', due='2025-11-03', ext_ok='是', ext_due='2025-11-12',
         submitted='2025-11-10', self_status='已关闭', note='获批黑五封网前延期至11-12，仅美站上线后即自报关闭'),
    dict(capa='CAPA-XB-03', inc='INC-XB-2025-003', team='独立站平台组', owner='周明哲',
         platform='Shopify US / Shopify EU', warehouse='FBA-USW / FBA-EU', sku='BB-1000 / CS-200',
         domain='接口限流熔断', sev='P2', risk='中',
         issue='Shopify Admin GraphQL读写共用连接池429阻塞',
         root_cat='设计缺陷', why5='大促订单拉取与库存回写共用同一API配额池',
         fix_type='治本-架构/代码改造', fix_desc='读写队列物理拆分+Bulk Operation异步批处理',
         opened='2025-11-30', due='2025-12-30', ext_ok='否', ext_due='',
         submitted='2026-01-04', self_status='已关闭', note='黑五后完成队列拆分并通过US/EU沙箱压测，晚于原SLA 5天'),
    dict(capa='CAPA-XB-04', inc='INC-XB-2025-004', team='拉美渠道接入组', owner='赵宇航',
         platform='Mercado Libre MX', warehouse='WH-MX01', sku='NB-DB01 / SC-250',
         domain='接口限流熔断', sev='P3', risk='低',
         issue='Mercado Libre MX商品改价重试缺乏退避上限',
         root_cat='配置与阈值缺失', why5='固定间隔死循环重试放大限流拒绝率',
         fix_type='治本-架构/代码改造', fix_desc='Jitter指数退避+死信队列限流隔离',
         opened='2025-12-10', due='2026-01-24', ext_ok='否', ext_due='',
         submitted='', self_status='整改中', note='正常开发联调在途，尚未到P3 45天SLA截止日'),

    # ---------- Domain 2: 多币种汇率锁防错（USD/EUR/MXN） ----------
    dict(capa='CAPA-XB-05', inc='INC-XB-2025-005', team='跨境支付结算组', owner='苏婉晴',
         platform='Shopify EU / Shopify US', warehouse='FBA-EU', sku='BB-1000 / CM-90',
         domain='多币种汇率锁防错', sev='P1', risk='高',
         issue='Shopify EUR/USD结账汇率锁TTL与网关异步回调错配',
         root_cat='设计缺陷', why5='30min锁汇失效后支付回调直接取实时现汇未做订单锁校验',
         fix_type='治本-架构/代码改造', fix_desc='订单级FX Snapshot强锁+支付网关回调二次汇率锁校验',
         opened='2025-08-24', due='2025-09-07', ext_ok='否', ext_due='',
         submitted='2025-09-12', self_status='已关闭', note='逾期5天完成，US/EU双站全量验证通过'),
    dict(capa='CAPA-XB-06', inc='INC-XB-2025-006', team='拉美支付与定价组', owner='吴哲',
         platform='Mercado Libre MX', warehouse='WH-MX01', sku='BB-1000 / MB-300',
         domain='多币种汇率锁防错', sev='P1', risk='高',
         issue='MXN满减叠加汇率折算截断致提篮负毛利错价',
         root_cat='设计缺陷', why5='促销计算层过早做2位小数截断且缺少负毛利熔断拦截',
         fix_type='治标-临时绕行/手工补偿', fix_desc='仅安排运营每日手工导出MXN促销表巡检调价，未改结算代码',
         opened='2025-11-13', due='2025-11-27', ext_ok='否', ext_due='',
         submitted='2025-12-10', self_status='已关闭', note='口头声称延期至12-15但无正式审批单；仅本地Mock即自报关闭'),
    dict(capa='CAPA-XB-07', inc='INC-XB-2025-007', team='跨境支付结算组', owner='苏婉晴',
         platform='Amazon EU (DE/UK)', warehouse='FBA-EU / WH-UK01', sku='CS-200 / BS-4',
         domain='多币种汇率锁防错', sev='P2', risk='高',
         issue='Amazon EU德英跨区VAT含税价与EUR/USD汇率锁冲突',
         root_cat='设计缺陷', why5='税率与币种汇率混用同一缓存键导致跨站结算偏差',
         fix_type='治本-架构/代码改造', fix_desc='双币种税汇分离账务引擎+±0.5%容差拦截阈值',
         opened='2025-12-01', due='2025-12-31', ext_ok='否', ext_due='',
         submitted='2026-01-08', self_status='待验收', note='已提交验收，但英国站灰度未全量且沙箱边界报错未清零'),
    dict(capa='CAPA-XB-08', inc='INC-XB-2025-008', team='跨境支付结算组', owner='陈志远',
         platform='TikTok Shop US / TikTok Shop UK', warehouse='FBA-USW / WH-UK01', sku='MP-60 / BS-300',
         domain='多币种汇率锁防错', sev='P2', risk='中',
         issue='TikTok Shop跨境退款未锚定原单汇率锁导致汇损',
         root_cat='设计缺陷', why5='逆向退款服务未持久化原支付单FX Lock ID',
         fix_type='治本-架构/代码改造', fix_desc='退款服务强关联原单FX Lock ID并对齐优惠分摊精度',
         opened='2025-10-08', due='2025-11-07', ext_ok='是', ext_due='2025-11-20',
         submitted='2025-11-18', self_status='已关闭', note='获批延期至11-20并提前2天完成闭环'),

    # ---------- Domain 3: GDPR/CCPA母婴隐私日志脱敏 ----------
    dict(capa='CAPA-XB-09', inc='INC-XB-2025-009', team='数据安全与合规组', owner='许安然',
         platform='Amazon EU / Shopify EU', warehouse='FBA-EU', sku='NB-DB01 / CM-50',
         domain='GDPR/CCPA母婴隐私脱敏', sev='P1', risk='高',
         issue='欧洲母婴会员宝宝月龄/邮箱/地址明文打入ELK堆栈日志',
         root_cat='合规审计盲区', why5='异常堆栈未经过全局PII字段脱敏序列化拦截器',
         fix_type='治本-架构/代码改造', fix_desc='部署Logback/Serilog全局PII脱敏插件+清擦历史ELK索引',
         opened='2025-09-22', due='2025-10-06', ext_ok='否', ext_due='',
         submitted='2025-10-04', self_status='已关闭', note='DPO签批归档，美欧站日志扫描残留0条'),
    dict(capa='CAPA-XB-10', inc='INC-XB-2025-010', team='独立站平台组', owner='周明哲',
         platform='Shopify US', warehouse='FBA-USW', sku='BF-150 / TK-100',
         domain='GDPR/CCPA母婴隐私脱敏', sev='P1', risk='高',
         issue='Shopify加州站手机号与地址明文写入Edge CDN调试日志',
         root_cat='合规审计盲区', why5='CDN Edge Worker调试开关未随生产发布自动剥离Body PII',
         fix_type='治本-架构/代码改造', fix_desc='上线Edge Worker PII正则剥离网关+历史S3归档擦除任务',
         opened='2025-11-17', due='2025-12-01', ext_ok='否', ext_due='',
         submitted='2025-11-30', self_status='已关闭', note='新日志已脱敏但历史CDN归档仍残余18条明文且未获DPO/法务签批'),
    dict(capa='CAPA-XB-11', inc='INC-XB-2025-009', team='数据安全与合规组', owner='许安然',
         platform='TikTok Shop UK / Amazon EU', warehouse='FBA-EU / WH-UK01', sku='CM-50 / SW-60',
         domain='GDPR/CCPA母婴隐私脱敏', sev='P2', risk='高',
         issue='GDPR Art.17/CCPA删除请求未级联同步海外BI数仓与寄样表',
         root_cat='合规审计盲区', why5='删数指令仅落业务主库，未通过消息总线穿透下游数仓冷备份',
         fix_type='治本-架构/代码改造', fix_desc='构建Deletion-Bus跨平台级联删除总线与Tombstone审计表',
         opened='2025-12-02', due='2026-01-01', ext_ok='否', ext_due='',
         submitted='', self_status='整改中', note='数仓冷分区擦除脚本仍在跑批，已逾期9天'),
    dict(capa='CAPA-XB-12', inc='INC-XB-2025-010', team='数据安全与合规组', owner='许安然',
         platform='Amazon US / Shopify US', warehouse='FBA-USW', sku='CS-200 / BF-150',
         domain='GDPR/CCPA母婴隐私脱敏', sev='P3', risk='低',
         issue='SP-API DPP密钥90天轮换与PII脱敏缺失CI自动化拦截',
         root_cat='合规审计盲区', why5='安全规则仅靠人工Code Review，缺乏CI流水线SAST阻断门禁',
         fix_type='治本-架构/代码改造', fix_desc='接入KMS自动90天轮换+CI/CD SAST脱敏规则强制卡点',
         opened='2025-11-18', due='2026-01-02', ext_ok='否', ext_due='',
         submitted='2025-12-26', self_status='已关闭', note='提前完成并在Amazon US/Shopify US全量生效'),

    # ---------- Domain 4: 海外仓Webhook幂等 ----------
    dict(capa='CAPA-XB-13', inc='INC-XB-2025-011', team='海外履约研发组', owner='郭宇',
         platform='Amazon US', warehouse='FBA-USW', sku='NB-DB01 / BB-1000',
         domain='海外仓Webhook幂等', sev='P1', risk='高',
         issue='FBA美西仓入库上架Webhook超时重试致库存虚增翻倍',
         root_cat='幂等与状态机缺陷', why5='OMS接收回调未校验Event-Id幂等键直接累加库存',
         fix_type='治本-架构/代码改造', fix_desc='Redis+DB唯一索引X-FBA-Event-Id幂等防重+乐观锁版本号',
         opened='2025-08-07', due='2025-08-21', ext_ok='否', ext_due='',
         submitted='2025-08-20', self_status='已关闭', note='美西仓混沌重复投递5000次100%拦截通过'),
    dict(capa='CAPA-XB-14', inc='INC-XB-2025-012', team='海外履约研发组', owner='郭宇',
         platform='Mercado Libre MX', warehouse='WH-MX01', sku='BB-1000 / FM-02',
         domain='海外仓Webhook幂等', sev='P2', risk='高',
         issue='墨西哥海外仓出库面单Webhook乱序重放致重复发运清关',
         root_cat='幂等与状态机缺陷', why5='未校验HMAC签名时间戳与订单出库单唯一状态机防重',
         fix_type='治本-架构/代码改造', fix_desc='Kafka按订单号分区保序+幂等防重表+HMAC-SHA256验签',
         opened='2025-11-28', due='2025-12-28', ext_ok='否', ext_due='',
         submitted='2025-12-24', self_status='已关闭', note='未补齐观察期截图且混沌测试拦截率仅92.4%、ML逆向未上线即强行关单'),
    dict(capa='CAPA-XB-15', inc='INC-XB-2025-011', team='海外履约研发组', owner='陈志远',
         platform='Amazon EU', warehouse='FBA-EU', sku='CS-200 / BS-4',
         domain='海外仓Webhook幂等', sev='P2', risk='中',
         issue='FBA欧洲仓退货与取消Webhook乱序致已取消订单二次退款',
         root_cat='幂等与状态机缺陷', why5='退单状态机缺少终态不可逆守卫校验',
         fix_type='治本-架构/代码改造', fix_desc='重构有限状态机FSM终态守卫+幂等窗口去重',
         opened='2025-12-01', due='2025-12-31', ext_ok='是', ext_due='2026-01-15',
         submitted='', self_status='整改中', note='获批欧洲圣诞封版延期至2026-01-15，当前按期在途'),
    dict(capa='CAPA-XB-16', inc='INC-XB-2025-012', team='海外履约研发组', owner='林嘉诚',
         platform='TikTok Shop UK', warehouse='WH-UK01', sku='FW-80 / BF-150',
         domain='海外仓Webhook幂等', sev='P3', risk='低',
         issue='英国海外仓物流轨迹Webhook缺单调序校验偶发状态回跳',
         root_cat='幂等与状态机缺陷', why5='仅按到达时间覆盖物流状态未比对节点发生时间戳',
         fix_type='治本-架构/代码改造', fix_desc='单调递增节点时间戳拦截+DLQ异常队列告警',
         opened='2025-11-20', due='2026-01-04', ext_ok='否', ext_due='',
         submitted='2026-01-09', self_status='待验收', note='晚于原SLA 5天提交验收，英国仓混沌测试与证据已齐备待放行'),
]

# ============================================================
# 3. 原始输入数据：合规审计抽检（附件02 Sheet2）& 证据异常配置
# ============================================================
# 正常项5类证据均已提交+哈希通过；仅异常项存在缺失或过期
EVIDENCE_DEFECTS = {
    'CAPA-XB-04': {
        '灰度/上线发布单': ('否', '缺失', '未涉及多站'),
        '跨境合规审计签章/DPO或法务留痕': ('否', '缺失', '未涉及多站'),
        '生产监控观察期指标截图(≥14天)': ('否', '缺失', '未涉及多站'),
        '复发与拦截验证日志': ('否', '缺失', '未涉及多站'),
    },
    'CAPA-XB-10': {
        '跨境合规审计签章/DPO或法务留痕': ('否', '缺失', '已覆盖主站'),
    },
    'CAPA-XB-11': {
        '灰度/上线发布单': ('否', '缺失', '仅主站未同步从站'),
        '生产监控观察期指标截图(≥14天)': ('否', '缺失', '仅主站未同步从站'),
        '复发与拦截验证日志': ('否', '缺失', '仅主站未同步从站'),
    },
    'CAPA-XB-14': {
        '生产监控观察期指标截图(≥14天)': ('否', '缺失', '仅主站未同步从站'),
        '复发与拦截验证日志': ('是', '缺失', '仅主站未同步从站'),
    },
    'CAPA-XB-15': {
        '灰度/上线发布单': ('否', '缺失', '未涉及多站'),
        '生产监控观察期指标截图(≥14天)': ('否', '缺失', '未涉及多站'),
        '复发与拦截验证日志': ('否', '缺失', '未涉及多站'),
    },
}

EVIDENCE_ITEMS = []
for cp in CAPAS:
    cid = cp['capa']
    sub_dt = cp['submitted'] if cp['submitted'] else '待提交'
    defects = EVIDENCE_DEFECTS.get(cid, {})
    for idx, etype in enumerate(EVIDENCE_TYPES, 1):
        submitted_flag, hash_status, cross_cov = defects.get(etype, ('是', '通过', '已覆盖全部关联站点'))
        if cid in ('CAPA-XB-02', 'CAPA-XB-07') and etype in ('灰度/上线发布单', '生产监控观察期指标截图(≥14天)'):
            cross_cov = '仅主站未同步从站'
        EVIDENCE_ITEMS.append(dict(
            ev_id=f'EV-{cid[-2:]}-{idx}',
            capa=cid,
            ev_type=etype,
            required='是',
            submitted=submitted_flag,
            hash_ok=hash_status,
            cross_cov=cross_cov,
            date=sub_dt if submitted_flag == '是' else '-',
            note='正常归档校验通过' if (submitted_flag == '是' and hash_status == '通过' and cross_cov != '仅主站未同步从站')
                 else f'待补齐/核对：{submitted_flag}/{hash_status}/{cross_cov}'
        ))

COMPLIANCE_SAMPLES = [
    dict(sid='CMP-01', capa='CAPA-XB-01', framework='Amazon SP-API DPP', samples=2400, violations=0,
         consistency='一致', signoff='已签批', note='美欧双站API令牌配额与数据脱敏合规抽检0异常'),
    dict(sid='CMP-02', capa='CAPA-XB-02', framework='TikTok跨境接口审计', samples=1800, violations=0,
         consistency='不一致', signoff='已签批', note='TikTok US限流策略合规，但UK站策略配置未同步'),
    dict(sid='CMP-03', capa='CAPA-XB-03', framework='Shopify平台接口合规', samples=1500, violations=0,
         consistency='一致', signoff='已签批', note='US/EU独立站GraphQL调用频次审计通过'),
    dict(sid='CMP-04', capa='CAPA-XB-04', framework='Mercado Libre接口合规', samples=0, violations=0,
         consistency='待审', signoff='待审', note='尚在开发阶段，未进终审抽检'),
    dict(sid='CMP-05', capa='CAPA-XB-05', framework='PCI-FX账务与汇率审计', samples=3200, violations=0,
         consistency='一致', signoff='已签批', note='EUR/USD订单锁汇快照审计0偏差'),
    dict(sid='CMP-06', capa='CAPA-XB-06', framework='PCI-FX账务与汇率审计', samples=900, violations=0,
         consistency='一致', signoff='已签批', note='仅记录手工核价日志，未覆盖自动化结算程序校验'),
    dict(sid='CMP-07', capa='CAPA-XB-07', framework='EU VAT与多币种审计', samples=2100, violations=0,
         consistency='不一致', signoff='已签批', note='DE站VAT汇率一致，UK站GBP/EUR跨区灰度存在偏差'),
    dict(sid='CMP-08', capa='CAPA-XB-08', framework='PCI-FX账务与汇率审计', samples=1600, violations=0,
         consistency='一致', signoff='已签批', note='US/UK逆向退款FX Lock ID抽检全部一致'),
    dict(sid='CMP-09', capa='CAPA-XB-09', framework='GDPR Art.32母婴隐私', samples=5000, violations=0,
         consistency='一致', signoff='已签批', note='欧洲站宝宝月龄/邮箱/地址ELK堆栈扫描明文残留=0，DPO已签批'),
    dict(sid='CMP-10', capa='CAPA-XB-10', framework='CCPA/CPRA加州隐私', samples=4200, violations=18,
         consistency='不一致', signoff='待补签', note='Edge CDN历史S3归档仍检出18条加州手机号/地址明文且缺DPO/法务签批'),
    dict(sid='CMP-11', capa='CAPA-XB-11', framework='GDPR Art.17/CCPA删数权', samples=1200, violations=12,
         consistency='不一致', signoff='待审', note='BI数仓冷表仍存在12条待擦除母婴删除请求记录'),
    dict(sid='CMP-12', capa='CAPA-XB-12', framework='Amazon SP-API DPP', samples=2000, violations=0,
         consistency='一致', signoff='已签批', note='KMS 90天密钥轮换与SAST脱敏拦截规则通过DPO/安全签批'),
    dict(sid='CMP-13', capa='CAPA-XB-13', framework='海外仓接口安全审计', samples=3000, violations=0,
         consistency='一致', signoff='已签批', note='FBA-USW幂等日志防重与签名审计0异常'),
    dict(sid='CMP-14', capa='CAPA-XB-14', framework='海外仓接口安全审计', samples=1100, violations=0,
         consistency='不一致', signoff='已签批', note='WH-MX01出库已签审但Mercado Libre MX逆向回调未同步'),
    dict(sid='CMP-15', capa='CAPA-XB-15', framework='海外仓接口安全审计', samples=0, violations=0,
         consistency='待审', signoff='待审', note='获批延期至2026-01-15，尚在沙箱联调中'),
    dict(sid='CMP-16', capa='CAPA-XB-16', framework='海外仓接口安全审计', samples=1400, violations=0,
         consistency='一致', signoff='已签批', note='WH-UK01与TikTok UK轨迹单调序校验审计通过'),
]

# ============================================================
# 4. 原始输入数据：沙箱压测与混沌回归测试（附件03 Sheet1）& 线上告警（Sheet2）
# ============================================================
SANDBOX_TESTS = [
    dict(tid='TST-01A', capa='CAPA-XB-01', ttype='接口限流压测', env='US-East沙箱', date='2025-09-24',
         target='1200 QPS', pass_rate=96.2, p99=380, idem_rate=0.0, errs=11, verdict='不通过', rpt='RPT-01A'),
    dict(tid='TST-01B', capa='CAPA-XB-01', ttype='接口限流压测', env='EU-Frankfurt沙箱', date='2025-09-28',
         target='1200 QPS', pass_rate=99.8, p99=142, idem_rate=0.0, errs=0, verdict='通过', rpt='RPT-01B'),
    dict(tid='TST-02A', capa='CAPA-XB-02', ttype='接口限流压测', env='US-East沙箱', date='2025-11-08',
         target='1500 QPS', pass_rate=99.7, p99=165, idem_rate=0.0, errs=0, verdict='通过', rpt='RPT-02A'),
    dict(tid='TST-03A', capa='CAPA-XB-03', ttype='接口限流压测', env='US-East沙箱', date='2026-01-03',
         target='800 QPS', pass_rate=99.9, p99=118, idem_rate=0.0, errs=0, verdict='通过', rpt='RPT-03A'),
    dict(tid='TST-04A', capa='CAPA-XB-04', ttype='接口限流压测', env='MX-Local模拟仓', date='2026-01-09',
         target='400 QPS', pass_rate=0.0, p99=0, idem_rate=0.0, errs=0, verdict='未执行', rpt='-'),
    dict(tid='TST-05A', capa='CAPA-XB-05', ttype='多币种汇率锁边界回归', env='EU-Frankfurt沙箱', date='2025-09-10',
         target='500用例', pass_rate=100.0, p99=84, idem_rate=0.0, errs=0, verdict='通过', rpt='RPT-05A'),
    dict(tid='TST-06A', capa='CAPA-XB-06', ttype='多币种汇率锁边界回归', env='环境不匹配-仅本地Mock', date='2025-12-09',
         target='200用例', pass_rate=98.5, p99=45, idem_rate=0.0, errs=3, verdict='不通过', rpt='RPT-06A'),
    dict(tid='TST-07A', capa='CAPA-XB-07', ttype='多币种汇率锁边界回归', env='EU-Frankfurt沙箱', date='2026-01-06',
         target='600用例', pass_rate=99.7, p99=110, idem_rate=0.0, errs=2, verdict='不通过', rpt='RPT-07A'),
    dict(tid='TST-08A', capa='CAPA-XB-08', ttype='多币种汇率锁边界回归', env='US-East沙箱', date='2025-11-16',
         target='450用例', pass_rate=100.0, p99=79, idem_rate=0.0, errs=0, verdict='通过', rpt='RPT-08A'),
    dict(tid='TST-09A', capa='CAPA-XB-09', ttype='PII脱敏正则扫描与混沌注入', env='EU-Frankfurt沙箱', date='2025-10-02',
         target='5000样本', pass_rate=100.0, p99=52, idem_rate=0.0, errs=0, verdict='通过', rpt='RPT-09A'),
    dict(tid='TST-10A', capa='CAPA-XB-10', ttype='PII脱敏正则扫描与混沌注入', env='US-East沙箱', date='2025-11-28',
         target='3000实时流样本', pass_rate=100.0, p99=61, idem_rate=0.0, errs=0, verdict='通过', rpt='RPT-10A'),
    dict(tid='TST-11A', capa='CAPA-XB-11', ttype='PII脱敏正则扫描与混沌注入', env='EU-Frankfurt沙箱', date='2026-01-08',
         target='2000级联用例', pass_rate=0.0, p99=0, idem_rate=0.0, errs=0, verdict='未执行', rpt='-'),
    dict(tid='TST-12A', capa='CAPA-XB-12', ttype='PII脱敏正则扫描与混沌注入', env='US-East沙箱', date='2025-12-23',
         target='1200 CI构建用例', pass_rate=100.0, p99=39, idem_rate=0.0, errs=0, verdict='通过', rpt='RPT-12A'),
    dict(tid='TST-13A', capa='CAPA-XB-13', ttype='海外仓Webhook重复投递混沌测试', env='US-East沙箱', date='2025-08-18',
         target='5000重复事件', pass_rate=99.9, p99=95, idem_rate=100.0, errs=0, verdict='通过', rpt='RPT-13A'),
    dict(tid='TST-14A', capa='CAPA-XB-14', ttype='海外仓Webhook重复投递混沌测试', env='MX-Local模拟仓', date='2025-12-22',
         target='2000乱序事件', pass_rate=94.0, p99=240, idem_rate=92.4, errs=6, verdict='不通过', rpt='RPT-14A'),
    dict(tid='TST-15A', capa='CAPA-XB-15', ttype='海外仓Webhook重复投递混沌测试', env='EU-Frankfurt沙箱', date='2026-01-09',
         target='3000乱序事件', pass_rate=0.0, p99=0, idem_rate=0.0, errs=0, verdict='未执行', rpt='-'),
    dict(tid='TST-16A', capa='CAPA-XB-16', ttype='海外仓Webhook重复投递混沌测试', env='UK-London沙箱', date='2026-01-08',
         target='2500乱序事件', pass_rate=99.8, p99=88, idem_rate=100.0, errs=0, verdict='通过', rpt='RPT-16A'),
]

PROD_ALERTS = [
    dict(aid='ALT-01', capa='CAPA-XB-01', date='2025-09-23', channel='Amazon US',
         atype='SP-API限流预演告警', orders=12, loss=420.00, ccy='USD',
         note='发生在提交关闭(2025-09-29)之前的灰度期间调优，属关闭前在途告警'),
    dict(aid='ALT-02', capa='CAPA-XB-02', date='2025-12-02', channel='TikTok Shop UK',
         atype='黑五返场直播429限流熔断失效复发', orders=318, loss=14200.00, ccy='USD',
         note='发生在自报关闭(2025-11-10)之后，因英国站未同步限流配置导致同因复发'),
    dict(aid='ALT-03', capa='CAPA-XB-06', date='2025-12-18', channel='Mercado Libre MX',
         atype='MXN圣诞促销错价负毛利复发', orders=84, loss=142000.00, ccy='MXN',
         note='发生在自报关闭(2025-12-10)之后，手工巡检漏检引发同因错价'),
    dict(aid='ALT-04', capa='CAPA-XB-07', date='2026-01-03', channel='Amazon EU (UK)',
         atype='GBP/EUR跨区VAT结算分摊尾差告警', orders=45, loss=1420.00, ccy='EUR',
         note='发生在提交待验收(2026-01-08)之前，印证英国站灰度问题尚未收敛'),
    dict(aid='ALT-05', capa='CAPA-XB-11', date='2025-12-22', channel='TikTok Shop UK',
         atype='GDPR删数请求数仓延迟超72h告警', orders=0, loss=0.00, ccy='USD',
         note='发生在整改中阶段，提示级联删数仍未闭环'),
]

# ============================================================
# 5. 原始输入数据：跨渠道部署核验（附件04 Sheet1）& ROI投入减损明细（Sheet2）
# ============================================================
CHANNEL_DEPLOYS = [
    ('CAPA-XB-01', 'Amazon US', 'v3.2.0', '已全量', '通过', '2025-09-28'),
    ('CAPA-XB-01', 'Amazon EU', 'v3.2.0', '已全量', '通过', '2025-09-29'),
    ('CAPA-XB-02', 'TikTok Shop US', 'v2.4.1', '已全量', '通过', '2025-11-09'),
    ('CAPA-XB-02', 'TikTok Shop UK', '-', '未上线', '差异未同步', '-'),
    ('CAPA-XB-03', 'Shopify US', 'v4.1.2', '已全量', '通过', '2026-01-03'),
    ('CAPA-XB-03', 'Shopify EU', 'v4.1.2', '已全量', '通过', '2026-01-04'),
    ('CAPA-XB-04', 'Mercado Libre MX', 'v1.8.0-dev', '灰度中', '差异未同步', '-'),
    ('CAPA-XB-05', 'Shopify EU', 'v4.0.5', '已全量', '通过', '2025-09-11'),
    ('CAPA-XB-05', 'Shopify US', 'v4.0.5', '已全量', '通过', '2025-09-12'),
    ('CAPA-XB-06', 'Mercado Libre MX', '手工脚本', '未上线', '差异未同步', '-'),
    ('CAPA-XB-07', 'Amazon EU (DE)', 'v2.9.0', '已全量', '通过', '2026-01-05'),
    ('CAPA-XB-07', 'Amazon EU (UK)', 'v2.9.0-rc', '灰度中', '差异未同步', '-'),
    ('CAPA-XB-08', 'TikTok Shop US', 'v2.5.0', '已全量', '通过', '2025-11-17'),
    ('CAPA-XB-08', 'TikTok Shop UK', 'v2.5.0', '已全量', '通过', '2025-11-18'),
    ('CAPA-XB-09', 'Amazon EU', 'v1.9.4', '已全量', '通过', '2025-10-03'),
    ('CAPA-XB-09', 'Shopify EU', 'v1.9.4', '已全量', '通过', '2025-10-04'),
    ('CAPA-XB-10', 'Shopify US', 'v4.1.0', '已全量', '通过', '2025-11-29'),
    ('CAPA-XB-11', 'Amazon EU', 'v1.9.6-beta', '未上线', '差异未同步', '-'),
    ('CAPA-XB-11', 'TikTok Shop UK', 'v1.9.6-beta', '灰度中', '差异未同步', '-'),
    ('CAPA-XB-12', 'Amazon US', 'v3.3.1', '已全量', '通过', '2025-12-25'),
    ('CAPA-XB-12', 'Shopify US', 'v3.3.1', '已全量', '通过', '2025-12-26'),
    ('CAPA-XB-13', 'FBA-USW', 'v5.1.0', '已全量', '通过', '2025-08-19'),
    ('CAPA-XB-13', 'Amazon US', 'v5.1.0', '已全量', '通过', '2025-08-20'),
    ('CAPA-XB-14', 'WH-MX01', 'v2.1.0', '已全量', '通过', '2025-12-23'),
    ('CAPA-XB-14', 'Mercado Libre MX (逆向)', '-', '未上线', '差异未同步', '-'),
    ('CAPA-XB-15', 'FBA-EU', 'v5.2.0-dev', '灰度中', '差异未同步', '-'),
    ('CAPA-XB-15', 'Amazon EU', 'v5.2.0-dev', '未上线', '差异未同步', '-'),
    ('CAPA-XB-16', 'WH-UK01', 'v2.3.0', '已全量', '通过', '2026-01-08'),
    ('CAPA-XB-16', 'TikTok Shop UK', 'v2.3.0', '已全量', '通过', '2026-01-09'),
]

# 注意：EUR金额设计为71的整数倍，MXN金额设计为710的整数倍，保证按 USD/CNY=7.10, EUR/CNY=7.80, MXN/CNY=0.41
# 折算USD时零四舍五入尾差，逐项与合计数均精确相等。
ROI_INPUTS = [
    dict(capa='CAPA-XB-01', days=18, day_rate=550.0, ext_fee=2100.0, ccy='USD',
         hist_loss=28500.0, hist_ccy='USD', risk_base=140000.0, red_pct=85.0, fin_chk='已核'),
    dict(capa='CAPA-XB-02', days=16, day_rate=550.0, ext_fee=1200.0, ccy='USD',
         hist_loss=19400.0, hist_ccy='USD', risk_base=95000.0, red_pct=80.0, fin_chk='已核'),
    dict(capa='CAPA-XB-03', days=12, day_rate=500.0, ext_fee=1500.0, ccy='USD',
         hist_loss=11200.0, hist_ccy='USD', risk_base=60000.0, red_pct=75.0, fin_chk='已核'),
    dict(capa='CAPA-XB-04', days=10, day_rate=8520.0, ext_fee=21300.0, ccy='MXN',
         hist_loss=142000.0, hist_ccy='MXN', risk_base=497000.0, red_pct=80.0, fin_chk='已核'),
    dict(capa='CAPA-XB-05', days=14, day_rate=497.0, ext_fee=1562.0, ccy='EUR',
         hist_loss=14200.0, hist_ccy='EUR', risk_base=71000.0, red_pct=90.0, fin_chk='已核'),
    dict(capa='CAPA-XB-06', days=8, day_rate=7100.0, ext_fee=14200.0, ccy='MXN',
         hist_loss=426000.0, hist_ccy='MXN', risk_base=1420000.0, red_pct=85.0, fin_chk='已核'),
    dict(capa='CAPA-XB-07', days=16, day_rate=497.0, ext_fee=1988.0, ccy='EUR',
         hist_loss=17750.0, hist_ccy='EUR', risk_base=85200.0, red_pct=80.0, fin_chk='已核'),
    dict(capa='CAPA-XB-08', days=11, day_rate=500.0, ext_fee=1300.0, ccy='USD',
         hist_loss=7400.0, hist_ccy='USD', risk_base=48000.0, red_pct=80.0, fin_chk='已核'),
    dict(capa='CAPA-XB-09', days=20, day_rate=497.0, ext_fee=2840.0, ccy='EUR',
         hist_loss=7100.0, hist_ccy='EUR', risk_base=177500.0, red_pct=90.0, fin_chk='已核'),
    dict(capa='CAPA-XB-10', days=18, day_rate=550.0, ext_fee=1600.0, ccy='USD',
         hist_loss=9200.0, hist_ccy='USD', risk_base=160000.0, red_pct=85.0, fin_chk='已核'),
    dict(capa='CAPA-XB-11', days=20, day_rate=550.0, ext_fee=2000.0, ccy='USD',
         hist_loss=4260.0, hist_ccy='EUR', risk_base=120000.0, red_pct=85.0, fin_chk='已核'),
    dict(capa='CAPA-XB-12', days=8, day_rate=500.0, ext_fee=1200.0, ccy='USD',
         hist_loss=1800.0, hist_ccy='USD', risk_base=35000.0, red_pct=80.0, fin_chk='已核'),
    dict(capa='CAPA-XB-13', days=16, day_rate=550.0, ext_fee=1700.0, ccy='USD',
         hist_loss=22300.0, hist_ccy='USD', risk_base=110000.0, red_pct=90.0, fin_chk='已核'),
    dict(capa='CAPA-XB-14', days=16, day_rate=7100.0, ext_fee=28400.0, ccy='MXN',
         hist_loss=284000.0, hist_ccy='MXN', risk_base=1136000.0, red_pct=85.0, fin_chk='已核'),
    dict(capa='CAPA-XB-15', days=12, day_rate=497.0, ext_fee=1136.0, ccy='EUR',
         hist_loss=10650.0, hist_ccy='EUR', risk_base=42600.0, red_pct=80.0, fin_chk='已核'),
    dict(capa='CAPA-XB-16', days=8, day_rate=500.0, ext_fee=800.0, ccy='USD',
         hist_loss=3600.0, hist_ccy='USD', risk_base=30000.0, red_pct=80.0, fin_chk='已核'),
]


# ============================================================
# 6. 纯代码核查与计算引擎（严格从原始输入重算，零硬编码结果）
# ============================================================
def parse_date(s):
    return datetime.strptime(s, '%Y-%m-%d').date()


def to_usd(amt, ccy):
    return round(amt * FX_CNY[ccy] / FX_CNY['USD'], 2)


AUDIT_DT = parse_date(AUDIT_DATE)


def audit_capa(cp):
    cid = cp['capa']
    # SLA & 有效截止日 (CAPA-AUD-02)
    due_dt = parse_date(cp['due'])
    opened_dt = parse_date(cp['opened'])
    assert (due_dt - opened_dt).days == SLA_DAYS[cp['sev']], f'{cid} SLA days mismatch'
    if cp['ext_ok'] == '是' and cp['ext_due']:
        eff_due = cp['ext_due']
    else:
        eff_due = cp['due']
    eff_due_dt = parse_date(eff_due)

    # 门禁 G1: 治本要求 (P1或高风险必须治本)
    if cp['sev'] == 'P1' or cp['risk'] == '高':
        g1_ok = (cp['fix_type'] == '治本-架构/代码改造')
    else:
        g1_ok = True
    g1_msg = '通过' if g1_ok else '不通过(高风险/P1禁止治标关单)'

    # 门禁 G2: 证据与合规签批
    evs = [e for e in EVIDENCE_ITEMS if e['capa'] == cid and e['required'] == '是']
    ev_ok = all(e['submitted'] == '是' and e['hash_ok'] == '通过' for e in evs)
    cmp_row = next(x for x in COMPLIANCE_SAMPLES if x['capa'] == cid)
    cmp_ok = (cmp_row['violations'] == 0 and cmp_row['signoff'] == '已签批')
    g2_ok = ev_ok and cmp_ok
    g2_reasons = []
    if not ev_ok:
        bad = [f"{e['ev_type']}({e['submitted']}/{e['hash_ok']})" for e in evs
               if not (e['submitted'] == '是' and e['hash_ok'] == '通过')]
        g2_reasons.append('证据/哈希缺失:' + ';'.join(bad))
    if cmp_row['violations'] > 0:
        g2_reasons.append(f"合规抽检残留明文/违规{cmp_row['violations']}条")
    if cmp_row['signoff'] != '已签批':
        g2_reasons.append(f"签批状态={cmp_row['signoff']}")
    g2_msg = '通过' if g2_ok else '不通过(' + '；'.join(g2_reasons) + ')'

    # 门禁 G3: 沙箱/混沌回归测试（取最新一轮）
    tests = [t for t in SANDBOX_TESTS if t['capa'] == cid]
    latest_test = sorted(tests, key=lambda x: (x['date'], x['tid']))[-1]
    dom = cp['domain']
    env_ok = (latest_test['env'] != '环境不匹配-仅本地Mock')
    if dom == '接口限流熔断':
        metric_ok = (latest_test['pass_rate'] >= 99.5 and latest_test['errs'] == 0)
    elif dom in ('多币种汇率锁防错', 'GDPR/CCPA母婴隐私脱敏'):
        metric_ok = (latest_test['pass_rate'] >= 100.0 and latest_test['errs'] == 0)
    else:  # 海外仓Webhook幂等
        metric_ok = (latest_test['idem_rate'] >= 100.0 and latest_test['pass_rate'] >= 99.5 and latest_test['errs'] == 0)
    g3_ok = (latest_test['verdict'] == '通过') and env_ok and metric_ok
    g3_reasons = []
    if not env_ok:
        g3_reasons.append(latest_test['env'])
    if latest_test['verdict'] != '通过':
        g3_reasons.append(f"结论={latest_test['verdict']}")
    if not metric_ok and latest_test['verdict'] != '未执行':
        g3_reasons.append(f"通过率{latest_test['pass_rate']}%/幂等{latest_test['idem_rate']}%/报错{latest_test['errs']}")
    g3_msg = '通过' if g3_ok else '不通过(' + '；'.join(g3_reasons) + ')'

    # 门禁 G4: 跨渠道全量同步
    deps = [d for d in CHANNEL_DEPLOYS if d[0] == cid]
    g4_ok = all(d[3] == '已全量' and d[4] == '通过' for d in deps)
    bad_deps = [f"{d[1]}({d[3]}/{d[4]})" for d in deps if not (d[3] == '已全量' and d[4] == '通过')]
    g4_msg = '通过' if g4_ok else '不通过(' + '；'.join(bad_deps) + ')'

    # 门禁 G5: 关闭/提交后无复发
    post_alerts = []
    if cp['submitted']:
        sub_dt = parse_date(cp['submitted'])
        post_alerts = [a for a in PROD_ALERTS if a['capa'] == cid and parse_date(a['date']) > sub_dt]
        g5_ok = (len(post_alerts) == 0)
        g5_msg = '通过(无关闭后复发)' if g5_ok else f"不通过(复发{len(post_alerts)}次:{post_alerts[0]['channel']})"
    else:
        g5_ok = True  # 未提交关闭不触发关闭后复发，但本身未闭环
        g5_msg = '不适用(未提交关闭)'

    rec_loss_usd = sum(to_usd(a['loss'], a['ccy']) for a in post_alerts)

    # 终判状态与逾期天数 (CAPA-AUD-02 / 04)
    all_gates_pass = g1_ok and g2_ok and g3_ok and g4_ok and g5_ok
    failed_gates = []
    if not g1_ok:
        failed_gates.append('G1治本')
    if not g2_ok:
        failed_gates.append('G2证据合规')
    if not g3_ok:
        failed_gates.append('G3沙箱混沌')
    if not g4_ok:
        failed_gates.append('G4跨渠道同步')
    if cp['submitted'] and not g5_ok:
        failed_gates.append('G5关闭后复发')

    self_st = cp['self_status']
    if self_st == '已关闭':
        if all_gates_pass:
            sub_dt = parse_date(cp['submitted'])
            overdue = max(0, (sub_dt - eff_due_dt).days)
            audit_status = '有效闭环（按期）' if overdue == 0 else '有效闭环（逾期完成）'
            is_closed_valid = True
            fake_closure = False
        else:
            overdue = max(0, (AUDIT_DT - eff_due_dt).days)
            audit_status = '假闭环退回'
            is_closed_valid = False
            fake_closure = True
    elif self_st == '待验收':
        if all_gates_pass:
            sub_dt = parse_date(cp['submitted'])
            overdue = max(0, (sub_dt - eff_due_dt).days)
            audit_status = '待验收核准（准予闭环）'
            is_closed_valid = True
            fake_closure = False
        else:
            overdue = max(0, (AUDIT_DT - eff_due_dt).days)
            audit_status = '待验收驳回'
            is_closed_valid = False
            fake_closure = False
    else:  # 整改中
        overdue = max(0, (AUDIT_DT - eff_due_dt).days)
        audit_status = '整改中（逾期）' if overdue > 0 else '整改中（按期在途）'
        is_closed_valid = False
        fake_closure = False

    # 高风险逾期升级判定 (CAPA-AUD-05)
    if is_closed_valid:
        esc_tier = '已达标免升级'
        esc_owner = cp['owner']
        esc_sla = '已归档/准予闭环'
    elif ((cp['risk'] == '高' or cp['sev'] == 'P1') and overdue > 15) or (cmp_row['violations'] > 0 and fake_closure) or (fake_closure and len(post_alerts) > 0):
        esc_tier = 'L2红色升级'
        esc_owner = 'VP/CTO+跨境合规总监双线督办'
        esc_sla = '72小时内提交阻断与重改方案'
    elif (cp['risk'] == '高' and 1 <= overdue <= 15) or (cp['risk'] == '中' and overdue > 15) or fake_closure:
        esc_tier = 'L1橙色升级'
        esc_owner = '跨境技术总监+区域运营负责人'
        esc_sla = '5个工作日内周会强督办闭环'
    else:
        esc_tier = 'L0常规跟踪'
        esc_owner = cp['owner']
        esc_sla = f'按原SLA({eff_due})常规周报跟踪'

    # ROI 与金额核算 (CAPA-AUD-08)
    roi_in = next(x for x in ROI_INPUTS if x['capa'] == cid)
    labor_native = round(roi_in['days'] * roi_in['day_rate'], 2)
    cost_native = round(labor_native + roi_in['ext_fee'], 2)
    cost_usd = to_usd(cost_native, roi_in['ccy'])
    hist_loss_usd = to_usd(roi_in['hist_loss'], roi_in['hist_ccy'])
    risk_base_usd = to_usd(roi_in['risk_base'], roi_in['ccy'])
    exp_red_native = round(roi_in['risk_base'] * roi_in['red_pct'] / 100.0, 2)
    exp_red_usd = to_usd(exp_red_native, roi_in['ccy'])
    net_benefit_usd = round(exp_red_usd - cost_usd, 2)
    roi_pct = round(net_benefit_usd / cost_usd * 100.0, 1)
    roi_mult = round(exp_red_usd / cost_usd, 2)

    return dict(
        capa=cid, inc=cp['inc'], domain=dom, platform=cp['platform'],
        warehouse=cp['warehouse'], sev=cp['sev'], risk=cp['risk'],
        fix_type=cp['fix_type'], opened=cp['opened'], due=cp['due'],
        ext_ok=cp['ext_ok'], ext_due=cp['ext_due'], eff_due=eff_due,
        submitted=cp['submitted'] or '-', self_status=self_st,
        g1_ok=g1_ok, g1_msg=g1_msg,
        g2_ok=g2_ok, g2_msg=g2_msg,
        g3_ok=g3_ok, g3_msg=g3_msg,
        g4_ok=g4_ok, g4_msg=g4_msg,
        g5_ok=g5_ok, g5_msg=g5_msg,
        failed_gates=' / '.join(failed_gates) if failed_gates else '全部通过',
        audit_status=audit_status, is_closed_valid=is_closed_valid,
        fake_closure=fake_closure, overdue_days=overdue,
        esc_tier=esc_tier, esc_owner=esc_owner, esc_sla=esc_sla,
        latest_test=latest_test, cmp_row=cmp_row, bad_deps=bad_deps,
        post_alerts=post_alerts, rec_loss_usd=rec_loss_usd,
        roi_in=roi_in, labor_native=labor_native, cost_native=cost_native,
        cost_usd=cost_usd, hist_loss_usd=hist_loss_usd,
        risk_base_usd=risk_base_usd, exp_red_native=exp_red_native,
        exp_red_usd=exp_red_usd, net_benefit_usd=net_benefit_usd,
        roi_pct=roi_pct, roi_mult=roi_mult,
        realization_tag='已闭环兑现' if is_closed_valid else '未闭环仍暴露风险',
    )


AUDITED = [audit_capa(cp) for cp in CAPAS]
AUD_MAP = {a['capa']: a for a in AUDITED}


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
# 7. 生成 5 份原始附件 (.xlsx)
# ============================================================
def generate_attachments():
    # ---------- 附件01 跨境技术事件与16项CAPA主台账 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    inc_rows = [[i['inc'], i['date'], i['platform'], i['warehouse'], i['sku'],
                 i['sev'], i['domain'], i['loss'], i['ccy'],
                 to_usd(i['loss'], i['ccy']), i['summary']] for i in INCIDENTS]
    write_table(wb, '事件总览', f'棉朵BloomBaby 2025 H2 跨境技术事件总览（12起，USD主口径）',
                ['事件编号', '发生日期(UTC)', '涉及平台', '涉及海外仓', '涉及SKU族',
                 '事件等级', '技术域', '直接损失(原币)', '币种', '折算USD', '事件摘要'],
                inc_rows, [18, 14, 28, 20, 22, 10, 22, 14, 8, 12, 54])

    capa_rows = [[c['capa'], c['inc'], c['team'], c['owner'], c['platform'],
                  c['warehouse'], c['sku'], c['domain'], c['sev'], c['risk'],
                  c['issue'], c['root_cat'], c['why5'], c['fix_type'], c['fix_desc'],
                  c['opened'], c['due'], c['ext_ok'], c['ext_due'] or '-',
                  c['submitted'] or '-', c['self_status'], c['note']] for c in CAPAS]
    write_table(wb, '16项CAPA主台账', f'2025 H2 跨境16项CAPA根因整改主台账（基准日 {AUDIT_DATE}）',
                ['CAPA编号', '关联事件', '责任团队', '负责人', '涉及平台', '涉及海外仓',
                 '涉及SKU', '技术域分类', '事件等级', '风险等级', '问题描述', '根因类别',
                 '5-Why根因摘要', '整改方案类型', '方案描述', '立项日期',
                 '计划完成日(SLA)', '是否有延期审批单', '批准延期至',
                 '实际提交关闭日', '自报状态', '台账备注'],
                capa_rows, [14, 16, 18, 10, 26, 18, 18, 22, 10, 10, 34, 16, 36, 20, 38, 12, 14, 14, 14, 14, 12, 42])

    write_table(wb, '口径说明', '事件与CAPA主台账口径说明',
                ['字段/项目', '说明'], [
                    ['统计期间与基准日', f'{PERIOD}；闭环审计与逾期核算基准日为 {AUDIT_DATE}'],
                    ['自报状态', '研发/运维团队在台账自报的当前状态（已关闭/待验收/整改中），须经G1~G5门禁核验方可正式认定闭环'],
                    ['SLA期限基准', '自立项日期起算：P1=14天，P2=30天，P3=45天'],
                    ['延期审批有效性', '仅「是否有延期审批单=是」且写明「批准延期至」的记录有效；无审批单的口头延期一律不予认可'],
                    ['主计量币种', f'主口径为USD；锚定汇率 USD/CNY={FX_CNY["USD"]:.2f}、EUR/CNY={FX_CNY["EUR"]:.2f}、MXN/CNY={FX_CNY["MXN"]:.2f}'],
                ], [22, 96])
    wb.save(os.path.join(ATT, '附件01_跨境技术事件与16项CAPA主台账.xlsx'))

    # ---------- 附件02 跨境合规审计与证据链清单 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ev_rows = [[e['ev_id'], e['capa'], e['ev_type'], e['required'], e['submitted'],
                e['hash_ok'], e['cross_cov'], e['date'], e['note']] for e in EVIDENCE_ITEMS]
    write_table(wb, '技术与合规证据明细', f'16项CAPA五类必需证据与防篡改哈希核验明细（{len(ev_rows)}条）',
                ['证据流水号', 'CAPA编号', '证据类型', '是否必需', '是否已提交',
                 '哈希防篡改校验', '跨渠道同步覆盖', '提交日期', '核查备注'],
                ev_rows, [12, 14, 30, 10, 12, 16, 20, 12, 42])

    cmp_rows = [[s['sid'], s['capa'], s['framework'], s['samples'], s['violations'],
                 s['consistency'], s['signoff'], s['note']] for s in COMPLIANCE_SAMPLES]
    write_table(wb, 'GDPR_CCPA与平台合规抽检', '跨境合规专项抽检与DPO/法务签批记录',
                ['抽检单号', 'CAPA编号', '合规框架/审计域', '扫描样本数', '残留明文/违规条数',
                 '跨站点一致性', 'DPO/法务签批状态', '抽检结论说明'],
                cmp_rows, [10, 14, 24, 12, 18, 14, 18, 56])

    write_table(wb, '口径说明', '合规证据门禁(G2)口径说明',
                ['项目', '说明'], [
                    ['五类必需证据', 'PR/代码合入与配置变更单、灰度/上线发布单、跨境合规审计签章/DPO或法务留痕、生产监控观察期指标截图(≥14天)、复发与拦截验证日志'],
                    ['G2通过条件', '5类必需证据全部已提交且哈希校验=通过，同时合规抽检残留明文/违规条数=0且DPO/法务签批=已签批'],
                    ['合规覆盖范围', 'GDPR Art.32/Art.17、CCPA/CPRA、Amazon SP-API DPP、PCI-FX账务审计、海外仓HMAC安全审计'],
                ], [22, 96])
    wb.save(os.path.join(ATT, '附件02_跨境合规审计与证据链清单.xlsx'))

    # ---------- 附件03 沙箱压测与混沌回归测试记录 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    tst_rows = [[t['tid'], t['capa'], t['ttype'], t['env'], t['date'], t['target'],
                 t['pass_rate'], t['p99'], t['idem_rate'], t['errs'], t['verdict'], t['rpt']]
                for t in SANDBOX_TESTS]
    write_table(wb, '沙箱与混沌测试执行明细', f'沙箱压测/汇率回归/脱敏扫描/Webhook混沌测试记录（{len(tst_rows)}条）',
                ['测试单号', 'CAPA编号', '测试类型', '测试环境', '执行日期', '目标规模',
                 '实际通过率(%)', 'P99延迟(ms)', '幂等重复拦截率(%)', '边界异常报错数',
                 '测试结论', '报告编号'],
                tst_rows, [10, 14, 28, 22, 12, 14, 14, 12, 18, 16, 10, 12])

    alt_rows = [[a['aid'], a['capa'], a['date'], a['channel'], a['atype'],
                 a['orders'], a['loss'], a['ccy'], to_usd(a['loss'], a['ccy']), a['note']]
                for a in PROD_ALERTS]
    write_table(wb, '线上复发与异常告警流水', '2025-09~2026-01 生产环境同因告警与复发流水',
                ['告警ID', 'CAPA编号', '告警日期(UTC)', '渠道/站点', '异常类型',
                 '影响订单数', '单次受损(原币)', '币种', '折算USD', '时序归属说明'],
                alt_rows, [10, 14, 14, 20, 30, 12, 14, 8, 12, 54])

    write_table(wb, '口径说明', '沙箱混沌测试(G3)与复发判定(G5)口径说明',
                ['项目', '说明'], [
                    ['最新测试判定', '同一CAPA存在多次测试时，按执行日期取最新一次正式测试结果作为G3依据'],
                    ['真实环境约束', '测试环境必须为海外沙箱或模拟仓（US-East/EU-Frankfurt/UK-London/MX-Local），「环境不匹配-仅本地Mock」直接判不通过'],
                    ['各域通过门槛', '限流压测通过率≥99.5%且报错=0；汇率回归/脱敏扫描通过率=100%且报错=0；Webhook混沌重复拦截率=100%且通过率≥99.5%且报错=0'],
                    ['复发判定(G5)', '仅「告警日期 > 自报提交关闭日」且处于自报已关闭状态的告警计为关闭后复发；关闭前灰度调优告警不判复发'],
                ], [22, 96])
    wb.save(os.path.join(ATT, '附件03_沙箱压测与混沌回归测试记录.xlsx'))

    # ---------- 附件04 跨渠道整改同步与投入减损台账 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    dep_rows = [list(d) for d in CHANNEL_DEPLOYS]
    write_table(wb, '跨渠道部署与灰度核验', f'跨渠道与海外仓部署同步核验明细（{len(dep_rows)}条）',
                ['CAPA编号', '目标平台/海外仓', '发布版本号', '上线状态', '配置一致性校验', '生效日期'],
                dep_rows, [14, 26, 16, 12, 16, 14])

    roi_rows = []
    for r in ROI_INPUTS:
        labor_nat = round(r['days'] * r['day_rate'], 2)
        tot_nat = round(labor_nat + r['ext_fee'], 2)
        roi_rows.append([r['capa'], r['days'], r['day_rate'], labor_nat, r['ext_fee'],
                         tot_nat, r['ccy'], r['hist_loss'], r['hist_ccy'],
                         r['risk_base'], r['red_pct'], r['ccy'], r['fin_chk']])
    write_table(wb, '整改投入与减损ROI明细', '16项CAPA整改研发投入与风险减损基数明细（原币输入）',
                ['CAPA编号', '投入研发人天', '人天单价(原币)', '人天成本(原币)', '外部云测与合规费用(原币)',
                 '总整改投入(原币)', '投入币种', '历史关联事件损失(原币)', '历史损失币种',
                 '2026预测12M风险暴露基数(原币)', '预期风险降幅(%)', '减损币种', '财务复核标记'],
                roi_rows, [14, 14, 14, 14, 22, 16, 10, 20, 12, 24, 16, 10, 12])

    write_table(wb, '口径说明', '跨渠道同步(G4)与ROI核算口径说明',
                ['项目', '说明'], [
                    ['跨渠道同步(G4)', '同一CAPA下全部目标平台/海外仓均须达到「上线状态=已全量」且「配置一致性校验=通过」，任一从站未上线/灰度中即拦截为跨渠道假闭环'],
                    ['USD折算规则', f'USD金额 = 原币金额 × (原币兑CNY汇率 ÷ {FX_CNY["USD"]:.2f})；锚定汇率 EUR/CNY={FX_CNY["EUR"]:.2f}、MXN/CNY={FX_CNY["MXN"]:.2f}'],
                    ['ROI公式', '总投入(USD)=人天成本+外部费用折USD；预期年化减损(USD)=风险暴露基数×预期降幅%折USD；净减损=减损-投入；ROI(%)=(净减损÷总投入)×100%'],
                ], [22, 96])
    wb.save(os.path.join(ATT, '附件04_跨渠道整改同步与投入减损台账.xlsx'))

    # ---------- 附件05 跨境CAPA审计规则与决策口径 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['CAPA-AUD-01', '货币与汇率换算口径',
         f'主计量币种为USD。锚定汇率：USD/CNY={FX_CNY["USD"]:.2f}、EUR/CNY={FX_CNY["EUR"]:.2f}、MXN/CNY={FX_CNY["MXN"]:.2f}。折算公式：USD金额=原币金额×(原币兑CNY汇率÷7.10)，保留2位小数。',
         '多币种汇总唯一基准'],
        ['CAPA-AUD-02', 'SLA与逾期天数口径',
         f'审计基准日={AUDIT_DATE}。默认SLA：P1=14天/P2=30天/P3=45天。仅「是否有延期审批单=是」时有效截止日取批准延期日，否则取原计划完成日。有效闭环/核准项逾期=max(0, 提交关闭日-有效截止日)；未闭环及假闭环退回项逾期=max(0, {AUDIT_DATE}-有效截止日)。',
         '口头延期无效；假闭环重算至基准日'],
        ['CAPA-AUD-03', '闭环准入五道硬门禁',
         'G1治本要求(P1或高风险必须为治本-架构/代码改造)；G2五类必需证据齐全且哈希通过+合规残留违规=0+DPO/法务已签批；G3最新非Mock沙箱/混沌测试通过且达域阈值；G4全部关联平台/海外仓均已全量且配置一致；G5自报关闭日后无同因复发告警。',
         '任一门禁不通过禁止闭环'],
        ['CAPA-AUD-04', '审计终判状态分类',
         '自报已关闭且G1~G5全过→有效闭环(按期/逾期完成)；自报已关闭但任一门禁未过→假闭环退回；自报待验收且G1~G5全过→待验收核准(准予闭环)；自报待验收但门禁未过→待验收驳回；自报整改中按有效截止日分整改中(逾期)/整改中(按期在途)。',
         '有效闭环+待验收核准合并计为达标闭环项'],
        ['CAPA-AUD-05', '高风险逾期升级规则',
         '已达标闭环/准予闭环项→已达标免升级；未有效闭环项中：(高风险或P1且逾期>15天)或(假闭环且存在GDPR/CCPA明文残留)或(假闭环且发生关闭后复发)→L2红色升级(72h, VP/CTO+合规总监双线督办)；(高风险逾期1~15天)或(中风险逾期>15天)或(其余假闭环退回)→L1橙色升级(5工作日, 技术总监+区域运营)；其余→L0常规跟踪。',
         'L2/L1/L0三级督办队列'],
        ['CAPA-AUD-06', '沙箱/混沌测试硬门槛',
         '接口限流熔断：通过率≥99.5%且报错=0；多币种汇率锁防错：通过率=100%且报错=0；GDPR/CCPA脱敏：通过率=100%且报错=0；海外仓Webhook幂等：幂等拦截率=100%且通过率≥99.5%且报错=0；测试环境禁止仅本地Mock。',
         '按4个技术域分别卡控'],
        ['CAPA-AUD-07', '跨渠道假闭环退回口径',
         '跨境CAPA如仅在主站(如Shopify US/TikTok US/WH-MX01)上线而关联从站或逆向回调(TikTok UK/Amazon EU UK/Mercado Libre MX)仍未上线、灰度中或配置差异未同步，G4直接拦截并按假闭环退回/待验收驳回处理。',
         '防止单站上线掩盖全局风险'],
        ['CAPA-AUD-08', '整改投入与减损ROI口径',
         '总投入(USD)=研发人天成本+外部云测合规费用折USD；预期年化减损(USD)=2026预测12M风险暴露基数×预期降幅%折USD；净减损=减损-投入；ROI(%)=(净减损÷总投入)×100%；减损倍数=减损÷总投入。未闭环项单列「待兑现减损/仍暴露风险」。',
         '区分已兑现与待兑现风险敞口'],
        ['CAPA-AUD-09', '跨境与国内中台边界声明',
         '本审计仅覆盖棉朵BloomBaby跨境多平台(Amazon US/EU、Shopify独立站、TikTok Shop US/UK、Mercado Libre MX)及海外仓(FBA-USW/FBA-EU/WH-MX01/WH-UK01)，基准日2026-01-10、USD口径；不含国内天猫/京东/小程序中台CAPA。',
         '严格划清跨境业务审计范围'],
    ]
    write_table(wb, '审计规则总表', '跨境CAPA闭环审计规则 CAPA-AUD-01~09',
                ['规则编号', '规则名称', '规则正文', '执行说明'], rules, [14, 22, 102, 26])

    write_table(wb, '测试门槛与汇率参数', '各技术域测试门槛与多币种汇率锚点',
                ['类别', '项目', '阈值/参数', '备注'], [
                    ['汇率锚点', 'USD/CNY', '7.10', '主口径为USD'],
                    ['汇率锚点', 'EUR/CNY', '7.80', 'EUR/USD = 7.80/7.10'],
                    ['汇率锚点', 'MXN/CNY', '0.41', 'MXN/USD = 0.41/7.10'],
                    ['SLA期限', 'P1事件', '14天', '自CAPA立项日期起算'],
                    ['SLA期限', 'P2事件', '30天', '自CAPA立项日期起算'],
                    ['SLA期限', 'P3事件', '45天', '自CAPA立项日期起算'],
                    ['测试门槛', '接口限流熔断', '通过率≥99.5%，报错=0，非本地Mock', '覆盖US/EU/MX沙箱'],
                    ['测试门槛', '多币种汇率锁防错', '通过率=100%，报错=0，非本地Mock', '覆盖EUR/MXN边界用例'],
                    ['测试门槛', 'GDPR/CCPA母婴隐私脱敏', '通过率=100%，漏脱敏=0，残留明文=0', '须DPO/法务签批'],
                    ['测试门槛', '海外仓Webhook幂等', '幂等拦截率=100%，通过率≥99.5%，报错=0', '含乱序与重复投递混沌'],
                ], [16, 24, 40, 34])

    write_table(wb, '高风险升级矩阵', '逾期升级与处置响应矩阵（CAPA-AUD-05）',
                ['升级等级', '触发条件', '督办责任人', '响应SLA与要求'], [
                    ['L2红色升级', '高风险/P1且逾期>15天；或假闭环含GDPR/CCPA明文残留；或假闭环发生关闭后复发', 'VP/CTO+跨境合规总监双线督办', '72小时内提交阻断与重改方案'],
                    ['L1橙色升级', '高风险且逾期1~15天；或中风险逾期>15天；或其余假闭环退回', '跨境技术总监+区域运营负责人', '5个工作日内周会强督办闭环'],
                    ['L0常规跟踪', '按期在途（逾期=0天）或低风险轻微逾期（≤15天）', 'CAPA原负责人', '按有效SLA常规周报跟踪'],
                    ['已达标免升级', '有效闭环（按期/逾期完成）或待验收核准（准予闭环）', 'CAPA原负责人', '已归档/准予闭环'],
                ], [16, 60, 28, 36])

    write_table(wb, '审计留痕字段字典', '交付台账留痕字段字典',
                ['字段', '必填', '血缘来源'], [
                    ['CAPA编号/关联事件/技术域', '是', '附件01'],
                    ['有效截止日与逾期天数', '是', '附件01 + CAPA-AUD-02'],
                    ['G1~G5门禁单项判定', '是', '附件01(G1)/附件02(G2)/附件03(G3,G5)/附件04(G4)'],
                    ['审计终判状态与假闭环标记', '是', 'CAPA-AUD-03/04'],
                    ['升级等级与SLA', '是', 'CAPA-AUD-05'],
                    ['USD总投入/年化减损/净减损/ROI%', '是', '附件04 + CAPA-AUD-01/08'],
                ], [28, 8, 60])
    wb.save(os.path.join(ATT, '附件05_跨境CAPA审计规则与决策口径.xlsx'))


# ============================================================
# 8. 生成交付物：跨境技术根因整改CAPA闭环审计台账.xlsx（6 sheet）
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # 汇总指标计算
    n_total = len(AUDITED)
    n_self_closed = sum(1 for a in AUDITED if a['self_status'] == '已关闭')
    n_valid_closed = sum(1 for a in AUDITED if a['audit_status'].startswith('有效闭环'))
    n_valid_ontime = sum(1 for a in AUDITED if a['audit_status'] == '有效闭环（按期）')
    n_valid_late = sum(1 for a in AUDITED if a['audit_status'] == '有效闭环（逾期完成）')
    n_pending_approve = sum(1 for a in AUDITED if a['audit_status'] == '待验收核准（准予闭环）')
    n_compliant_closed = n_valid_closed + n_pending_approve  # 达标可闭环8项
    n_fake = sum(1 for a in AUDITED if a['fake_closure'])
    n_pending_rej = sum(1 for a in AUDITED if a['audit_status'] == '待验收驳回')
    n_wip_late = sum(1 for a in AUDITED if a['audit_status'] == '整改中（逾期）')
    n_wip_ontime = sum(1 for a in AUDITED if a['audit_status'] == '整改中（按期在途）')
    n_l2 = sum(1 for a in AUDITED if a['esc_tier'] == 'L2红色升级')
    n_l1 = sum(1 for a in AUDITED if a['esc_tier'] == 'L1橙色升级')
    n_l0 = sum(1 for a in AUDITED if a['esc_tier'] == 'L0常规跟踪')

    tot_cost = round(sum(a['cost_usd'] for a in AUDITED), 2)
    tot_red = round(sum(a['exp_red_usd'] for a in AUDITED), 2)
    tot_net = round(tot_red - tot_cost, 2)
    tot_roi = round(tot_net / tot_cost * 100.0, 1)
    tot_hist = round(sum(a['hist_loss_usd'] for a in AUDITED), 2)
    tot_rec = round(sum(a['rec_loss_usd'] for a in AUDITED), 2)

    closed_cost = round(sum(a['cost_usd'] for a in AUDITED if a['is_closed_valid']), 2)
    closed_red = round(sum(a['exp_red_usd'] for a in AUDITED if a['is_closed_valid']), 2)
    closed_net = round(closed_red - closed_cost, 2)
    closed_roi = round(closed_net / closed_cost * 100.0, 1)

    open_cost = round(sum(a['cost_usd'] for a in AUDITED if not a['is_closed_valid']), 2)
    open_base = round(sum(a['risk_base_usd'] for a in AUDITED if not a['is_closed_valid']), 2)
    open_red = round(sum(a['exp_red_usd'] for a in AUDITED if not a['is_closed_valid']), 2)

    # Sheet 1: 审计总览与KPI汇总
    kpi_rows = [
        ['整体规模与闭环率', 'CAPA总数 / 自报已关闭数(自报关闭率)', f'{n_total}项 / {n_self_closed}项 ({n_self_closed/n_total*100:.1f}%)', '附件01'],
        ['整体规模与闭环率', '审计核定有效闭环数（按期+逾期完成）', f'{n_valid_closed}项 ({n_valid_closed/n_total*100:.1f}%)：按期{n_valid_ontime}项+逾期{n_valid_late}项', 'G1~G5核验'],
        ['整体规模与闭环率', '待验收核准（准予闭环）/ 审计达标闭环合计', f'核准{n_pending_approve}项；达标闭环合计{n_compliant_closed}项 ({n_compliant_closed/n_total*100:.1f}%)', 'CAPA-AUD-04'],
        ['假闭环与退回', '假闭环退回项数（占自报已关闭比例）', f'{n_fake}项（占{n_fake}/{n_self_closed}={n_fake/n_self_closed*100:.1f}%）：CAPA-XB-02/06/10/14', 'G1~G5拦截'],
        ['假闭环与退回', '待验收驳回 / 整改中已逾期 / 整改中按期在途', f'驳回{n_pending_rej}项(07) / 整改逾期{n_wip_late}项(11) / 按期在途{n_wip_ontime}项(04,15)', 'CAPA-AUD-02/04'],
        ['高风险逾期升级', 'L2红色升级 / L1橙色升级 / L0常规跟踪', f'L2红色{n_l2}项(02,06,10) / L1橙色{n_l1}项(14,07,11) / L0常规{n_l0}项(04,15)', 'CAPA-AUD-05'],
        ['损失与复发核算', '2025 H2 12起关联事件直接损失 / 关闭后复发新增损失', f'历史直接损失 ${tot_hist:,.2f} / 关闭后复发损失 ${tot_rec:,.2f}', '附件01+附件03'],
        ['ROI与风险敞口', '16项总整改投入 / 预期年化减损 / 净减损 / ROI', f'投入 ${tot_cost:,.2f} / 年化减损 ${tot_red:,.2f} / 净减损 ${tot_net:,.2f} / ROI {tot_roi:.1f}%', '附件04+AUD-08'],
        ['ROI与风险敞口', '已达标闭环8项兑现投入 / 已兑现年化减损 / 兑现ROI', f'投入 ${closed_cost:,.2f} / 减损 ${closed_red:,.2f} / 净减损 ${closed_net:,.2f} / ROI {closed_roi:.1f}%', 'CAPA-AUD-08'],
        ['ROI与风险敞口', '未闭环8项投入 / 仍暴露风险基数 / 待兑现减损', f'投入 ${open_cost:,.2f} / 暴露风险基数 ${open_base:,.2f} / 待兑现减损 ${open_red:,.2f}', 'CAPA-AUD-08'],
    ]
    # 追加分域统计行
    domains = ['接口限流熔断', '多币种汇率锁防错', 'GDPR/CCPA母婴隐私脱敏', '海外仓Webhook幂等']
    for d in domains:
        sub = [a for a in AUDITED if a['domain'] == d]
        sc = sum(1 for a in sub if a['is_closed_valid'])
        sf = sum(1 for a in sub if a['fake_closure'])
        so = sum(1 for a in sub if not a['is_closed_valid'] and a['overdue_days'] > 0)
        dc = round(sum(a['cost_usd'] for a in sub), 2)
        dr = round(sum(a['exp_red_usd'] for a in sub), 2)
        dn = round(dr - dc, 2)
        droi = round(dn / dc * 100.0, 1)
        kpi_rows.append([
            f'分域统计-{d}',
            '总数 / 达标闭环 / 假闭环 / 未闭环逾期 / 投入USD / 减损USD / ROI',
            f'{len(sub)}项 / 达标{sc}项({sc/len(sub)*100:.1f}%) / 假闭环{sf}项 / 逾期未闭环{so}项 / 投入${dc:,.2f} / 减损${dr:,.2f} / ROI {droi:.1f}%',
            '4域逐项汇总'
        ])
    write_table(wb, '审计总览与KPI汇总', f'棉朵BloomBaby 2025 H2 跨境CAPA闭环审计总览（基准日 {AUDIT_DATE}，USD口径）',
                ['板块', '核心审计指标', '核算结果', '口径/血缘'],
                kpi_rows, [24, 44, 68, 22])

    # Sheet 2: 16项CAPA闭环审计明细
    det_rows = []
    for a in AUDITED:
        det_rows.append([
            a['capa'], a['inc'], a['domain'], a['platform'], a['warehouse'],
            a['sev'], a['risk'], a['fix_type'], a['opened'], a['due'],
            a['ext_ok'], a['eff_due'], a['submitted'], a['self_status'],
            '通过' if a['g1_ok'] else '不通过',
            '通过' if a['g2_ok'] else '不通过',
            '通过' if a['g3_ok'] else '不通过',
            '通过' if a['g4_ok'] else '不通过',
            '通过' if a['g5_ok'] else '不通过',
            a['failed_gates'], a['audit_status'],
            '是' if a['fake_closure'] else '否',
            a['overdue_days'], a['esc_tier'],
            a['cost_usd'], a['exp_red_usd'], a['net_benefit_usd'], a['roi_pct'],
            a['esc_sla']
        ])
    write_table(wb, '16项CAPA闭环审计明细', f'16项跨境CAPA逐项G1~G5门禁审计与终判明细（基准日 {AUDIT_DATE}）',
                ['CAPA编号', '关联事件', '技术域', '涉及平台', '涉及海外仓', '等级', '风险',
                 '方案类型', '立项日', '原计划截止', '获批延期', '有效截止日', '自报提交日',
                 '自报状态', 'G1治本', 'G2证据合规', 'G3沙箱混沌', 'G4跨渠道同步', 'G5无关闭后复发',
                 '拦截门禁', '审计终判状态', '是否假闭环', '逾期天数', '升级等级',
                 '总投入(USD)', '预期年化减损(USD)', '净减损(USD)', 'ROI(%)', '督办SLA'],
                det_rows, [13, 15, 20, 22, 16, 7, 7, 18, 12, 12, 9, 12, 12, 10, 9, 11, 11, 13, 13, 24, 20, 10, 10, 14, 13, 15, 13, 10, 28])

    # Sheet 3: 假闭环退回与驳回专项核查
    rej_rows = []
    for a in AUDITED:
        if a['fake_closure'] or a['audit_status'] in ('待验收驳回', '待验收核准（准予闭环）') or a['capa'] == 'CAPA-XB-01':
            lt = a['latest_test']
            cm = a['cmp_row']
            rej_rows.append([
                a['capa'], a['domain'], a['self_status'], a['audit_status'],
                a['failed_gates'],
                f"方案={a['fix_type']}；{a['g1_msg']}",
                f"合规={cm['framework']}(明文残留{cm['violations']}条/签批{cm['signoff']})；{a['g2_msg']}",
                f"{lt['env']}/{lt['date']}/通过率{lt['pass_rate']}%/幂等{lt['idem_rate']}%/报错{lt['errs']}/结论{lt['verdict']}",
                a['g4_msg'],
                f"{a['g5_msg']}；关闭后复发损失${a['rec_loss_usd']:,.2f}",
                a['overdue_days'], a['esc_tier']
            ])
    write_table(wb, '假闭环退回与驳回专项核查', '假闭环退回（4项）与待验收核查/对照判例逐项证据拆解',
                ['CAPA编号', '技术域', '自报状态', '审计终判', '失败门禁',
                 'G1治本核验', 'G2证据与合规抽检', 'G3最新沙箱/混沌测试',
                 'G4跨渠道同步核验', 'G5关闭后复发核验', '逾期天数', '升级等级'],
                rej_rows, [13, 20, 10, 20, 22, 24, 38, 36, 32, 30, 10, 14])

    # Sheet 4: 高风险逾期升级与督办队列
    open_list = [a for a in AUDITED if not a['is_closed_valid']]
    tier_order = {'L2红色升级': 0, 'L1橙色升级': 1, 'L0常规跟踪': 2}
    open_list.sort(key=lambda x: (tier_order[x['esc_tier']], -x['overdue_days'], -x['risk_base_usd']))
    esc_rows = []
    for rank, a in enumerate(open_list, 1):
        esc_rows.append([
            rank, a['capa'], a['domain'], a['platform'], a['sev'], a['risk'],
            a['audit_status'], a['due'], a['ext_ok'], a['eff_due'], a['overdue_days'],
            a['esc_tier'], a['esc_owner'], a['esc_sla'],
            a['risk_base_usd'], a['exp_red_usd'], a['rec_loss_usd'],
            a['failed_gates']
        ])
    write_table(wb, '高风险逾期升级与督办队列', f'未闭环8项逾期升级与风险敞口排序队列（基准日 {AUDIT_DATE}）',
                ['督办排序', 'CAPA编号', '技术域', '涉及平台', '等级', '风险', '审计终判状态',
                 '原SLA截止', '获批延期', '有效截止日', '逾期天数', '升级等级',
                 '督办责任人', '响应SLA与要求', '仍暴露风险基数(USD)', '待兑现减损(USD)',
                 '关闭后复发损失(USD)', '阻塞门禁/缺口'],
                esc_rows, [10, 13, 20, 22, 7, 7, 18, 12, 9, 12, 10, 14, 26, 28, 16, 15, 16, 26])

    # Sheet 5: 多币种投入与减损ROI台账
    fin_rows = []
    for a in AUDITED:
        ri = a['roi_in']
        fin_rows.append([
            a['capa'], a['domain'], a['audit_status'], a['realization_tag'],
            ri['ccy'], ri['days'], ri['day_rate'], a['labor_native'], ri['ext_fee'],
            a['cost_native'], a['cost_usd'],
            ri['hist_loss'], ri['hist_ccy'], a['hist_loss_usd'], a['rec_loss_usd'],
            ri['risk_base'], a['risk_base_usd'], ri['red_pct'],
            a['exp_red_native'], a['exp_red_usd'], a['net_benefit_usd'],
            a['roi_pct'], a['roi_mult']
        ])
    fin_rows.append([
        '合计(16项)', '全部4域', f'达标闭环{n_compliant_closed}/未闭环{n_total-n_compliant_closed}', '全组合口径',
        'USD主口径', sum(a['roi_in']['days'] for a in AUDITED), '-', '-', '-',
        '-', tot_cost, '-', 'USD', tot_hist, tot_rec,
        '-', round(sum(a['risk_base_usd'] for a in AUDITED), 2), '-',
        '-', tot_red, tot_net, tot_roi, round(tot_red / tot_cost, 2)
    ])
    fin_rows.append([
        '小计(已达标闭环8项)', '有效闭环7+核准1', '已兑现', '已闭环兑现',
        'USD主口径', sum(a['roi_in']['days'] for a in AUDITED if a['is_closed_valid']), '-', '-', '-',
        '-', closed_cost, '-', 'USD', round(sum(a['hist_loss_usd'] for a in AUDITED if a['is_closed_valid']), 2), 0.0,
        '-', round(sum(a['risk_base_usd'] for a in AUDITED if a['is_closed_valid']), 2), '-',
        '-', closed_red, closed_net, closed_roi, round(closed_red / closed_cost, 2)
    ])
    fin_rows.append([
        '小计(未闭环8项)', '假闭环4+驳回1+在途3', '待重改/在途', '未闭环仍暴露风险',
        'USD主口径', sum(a['roi_in']['days'] for a in AUDITED if not a['is_closed_valid']), '-', '-', '-',
        '-', open_cost, '-', 'USD', round(sum(a['hist_loss_usd'] for a in AUDITED if not a['is_closed_valid']), 2), tot_rec,
        '-', open_base, '-',
        '-', open_red, round(open_red - open_cost, 2), round((open_red - open_cost) / open_cost * 100.0, 1), round(open_red / open_cost, 2)
    ])
    write_table(wb, '多币种投入与减损ROI台账', f'多币种(USD/EUR/MXN)整改投入与年化减损ROI台账（USD/CNY=7.10, EUR/CNY=7.80, MXN/CNY=0.41）',
                ['CAPA编号', '技术域', '审计终判状态', '兑现状态', '原币种',
                 '研发人天', '人天单价(原币)', '人天成本(原币)', '外部费用(原币)', '总投入(原币)',
                 '总投入(USD)', '历史关联损失(原币)', '历史币种', '历史损失(USD)', '关闭后复发损失(USD)',
                 '12M风险暴露基数(原币)', '12M风险基数(USD)', '预期降幅(%)',
                 '预期年化减损(原币)', '预期年化减损(USD)', '净减损(USD)', 'ROI(%)', '减损倍数'],
                fin_rows, [16, 20, 20, 16, 10, 10, 14, 14, 14, 14, 13, 16, 10, 13, 16, 18, 15, 12, 16, 15, 13, 10, 10])

    # Sheet 6: 审计口径与边界说明
    cal_rows = [
        ['审计期间与基准日', f'{PERIOD}；逾期与升级核定基准日为 {AUDIT_DATE}', 'CAPA-AUD-02'],
        ['汇率换算口径', f'USD主口径；USD/CNY={FX_CNY["USD"]:.2f}、EUR/CNY={FX_CNY["EUR"]:.2f}、MXN/CNY={FX_CNY["MXN"]:.2f}；USD=原币×(原币兑CNY÷7.10)', 'CAPA-AUD-01'],
        ['SLA与延期规则', 'P1=14天、P2=30天、P3=45天；仅获批正式延期单更改有效截止日，口头延期(如CAPA-XB-06)无效', 'CAPA-AUD-02'],
        ['五道闭环门禁', 'G1治本(P1/高风险)+G2证据哈希与DPO签批零违规+G3非Mock沙箱混沌达标+G4跨渠道全量一致+G5无关闭后复发', 'CAPA-AUD-03'],
        ['假闭环退回判定', '自报已关闭但G1~G5任一不通过即判假闭环退回，并按基准日2026-01-10重算实时逾期天数', 'CAPA-AUD-02/04'],
        ['升级督办矩阵', 'L2红色(VP/CTO+合规总监,72h)；L1橙色(技术总监+区域运营,5工作日)；L0常规跟踪', 'CAPA-AUD-05'],
        ['ROI核算口径', '净减损=预期年化减损(USD)-总投入(USD)；ROI%=净减损÷总投入×100%；区分已兑现8项与待兑现8项', 'CAPA-AUD-08'],
        ['跨境边界声明', '仅覆盖棉朵BloomBaby跨境平台与海外仓链路；与国内电商中台CAPA完全区隔', 'CAPA-AUD-09'],
        ['数据血缘', '事件与CAPA←附件01；证据与合规抽检←附件02；沙箱混沌与复发告警←附件03；部署与ROI投入←附件04；规则←附件05', '本台账'],
    ]
    write_table(wb, '审计口径与边界说明', '跨境CAPA闭环审计口径、汇率锚点与数据血缘说明',
                ['口径项', '公式/定义', '依据'], cal_rows, [22, 86, 20])

    wb.save(os.path.join(DEL, '跨境技术根因整改CAPA闭环审计台账.xlsx'))


def build_stats():
    n_total = len(AUDITED)
    inc_loss_usd = round(sum(to_usd(i['loss'], i['ccy']) for i in INCIDENTS), 2)
    capa_hist_usd = round(sum(a['hist_loss_usd'] for a in AUDITED), 2)
    assert inc_loss_usd == capa_hist_usd, f'Incident loss {inc_loss_usd} != CAPA hist {capa_hist_usd}'

    by_status = {}
    for a in AUDITED:
        by_status.setdefault(a['audit_status'], []).append(a['capa'])

    by_esc = {}
    for a in AUDITED:
        by_esc.setdefault(a['esc_tier'], []).append(a['capa'])

    by_domain = {}
    for d in ['接口限流熔断', '多币种汇率锁防错', 'GDPR/CCPA母婴隐私脱敏', '海外仓Webhook幂等']:
        sub = [a for a in AUDITED if a['domain'] == d]
        dc = round(sum(a['cost_usd'] for a in sub), 2)
        dr = round(sum(a['exp_red_usd'] for a in sub), 2)
        dn = round(dr - dc, 2)
        by_domain[d] = dict(
            count=len(sub),
            compliant_closed=[a['capa'] for a in sub if a['is_closed_valid']],
            fake_closures=[a['capa'] for a in sub if a['fake_closure']],
            overdue_open=[a['capa'] for a in sub if not a['is_closed_valid'] and a['overdue_days'] > 0],
            cost_usd=dc,
            exp_red_usd=dr,
            net_benefit_usd=dn,
            roi_pct=round(dn / dc * 100.0, 1),
        )

    tot_cost = round(sum(a['cost_usd'] for a in AUDITED), 2)
    tot_red = round(sum(a['exp_red_usd'] for a in AUDITED), 2)
    tot_net = round(tot_red - tot_cost, 2)
    closed_cost = round(sum(a['cost_usd'] for a in AUDITED if a['is_closed_valid']), 2)
    closed_red = round(sum(a['exp_red_usd'] for a in AUDITED if a['is_closed_valid']), 2)
    closed_net = round(closed_red - closed_cost, 2)
    open_cost = round(sum(a['cost_usd'] for a in AUDITED if not a['is_closed_valid']), 2)
    open_base = round(sum(a['risk_base_usd'] for a in AUDITED if not a['is_closed_valid']), 2)
    open_red = round(sum(a['exp_red_usd'] for a in AUDITED if not a['is_closed_valid']), 2)
    open_overdue_list = [a for a in AUDITED if not a['is_closed_valid'] and a['overdue_days'] > 0]

    tier_order = {'L2红色升级': 0, 'L1橙色升级': 1, 'L0常规跟踪': 2}
    open_sorted = sorted(
        [a for a in AUDITED if not a['is_closed_valid']],
        key=lambda x: (tier_order[x['esc_tier']], -x['overdue_days'], -x['risk_base_usd'])
    )

    stats = dict(
        tid=TID,
        scenario='棉朵BloomBaby跨境多平台2025H2技术根因整改CAPA闭环审计',
        audit_date=AUDIT_DATE,
        period=PERIOD,
        currency='USD',
        fx_cny=FX_CNY,
        sla_days=SLA_DAYS,
        counts=dict(
            incidents=len(INCIDENTS),
            capas=n_total,
            evidence_rows=len(EVIDENCE_ITEMS),
            compliance_rows=len(COMPLIANCE_SAMPLES),
            sandbox_test_rows=len(SANDBOX_TESTS),
            prod_alert_rows=len(PROD_ALERTS),
            channel_deploy_rows=len(CHANNEL_DEPLOYS),
            self_closed=sum(1 for a in AUDITED if a['self_status'] == '已关闭'),
            self_pending=sum(1 for a in AUDITED if a['self_status'] == '待验收'),
            self_wip=sum(1 for a in AUDITED if a['self_status'] == '整改中'),
            valid_closed=sum(1 for a in AUDITED if a['audit_status'].startswith('有效闭环')),
            valid_ontime=sum(1 for a in AUDITED if a['audit_status'] == '有效闭环（按期）'),
            valid_late=sum(1 for a in AUDITED if a['audit_status'] == '有效闭环（逾期完成）'),
            pending_approved=sum(1 for a in AUDITED if a['audit_status'] == '待验收核准（准予闭环）'),
            compliant_closed_total=sum(1 for a in AUDITED if a['is_closed_valid']),
            fake_closures=sum(1 for a in AUDITED if a['fake_closure']),
            pending_rejected=sum(1 for a in AUDITED if a['audit_status'] == '待验收驳回'),
            wip_overdue=sum(1 for a in AUDITED if a['audit_status'] == '整改中（逾期）'),
            wip_ontime=sum(1 for a in AUDITED if a['audit_status'] == '整改中（按期在途）'),
            open_overdue_total=len(open_overdue_list),
        ),
        rates=dict(
            self_closed_pct=round(sum(1 for a in AUDITED if a['self_status'] == '已关闭') / n_total * 100.0, 1),
            valid_closed_pct=round(sum(1 for a in AUDITED if a['audit_status'].startswith('有效闭环')) / n_total * 100.0, 1),
            compliant_closed_pct=round(sum(1 for a in AUDITED if a['is_closed_valid']) / n_total * 100.0, 1),
            fake_of_self_closed_pct=round(
                sum(1 for a in AUDITED if a['fake_closure']) /
                sum(1 for a in AUDITED if a['self_status'] == '已关闭') * 100.0, 1),
        ),
        status_groups=by_status,
        escalation_groups=by_esc,
        escalation_queue=[a['capa'] for a in open_sorted],
        financials=dict(
            incident_direct_loss_usd=inc_loss_usd,
            post_closure_recurrence_loss_usd=round(sum(a['rec_loss_usd'] for a in AUDITED), 2),
            total_cost_usd=tot_cost,
            total_risk_base_usd=round(sum(a['risk_base_usd'] for a in AUDITED), 2),
            total_exp_red_usd=tot_red,
            total_net_benefit_usd=tot_net,
            total_roi_pct=round(tot_net / tot_cost * 100.0, 1),
            total_roi_mult=round(tot_red / tot_cost, 2),
            closed_cost_usd=closed_cost,
            closed_exp_red_usd=closed_red,
            closed_net_benefit_usd=closed_net,
            closed_roi_pct=round(closed_net / closed_cost * 100.0, 1),
            open_cost_usd=open_cost,
            open_risk_base_usd=open_base,
            open_exp_red_usd=open_red,
            overdue_open_risk_base_usd=round(sum(a['risk_base_usd'] for a in open_overdue_list), 2),
            overdue_open_exp_red_usd=round(sum(a['exp_red_usd'] for a in open_overdue_list), 2),
        ),
        by_domain=by_domain,
        capas={a['capa']: dict(
            inc=a['inc'], domain=a['domain'], sev=a['sev'], risk=a['risk'],
            fix_type=a['fix_type'], self_status=a['self_status'],
            due=a['due'], ext_ok=a['ext_ok'], eff_due=a['eff_due'],
            submitted=a['submitted'], overdue_days=a['overdue_days'],
            g1=a['g1_ok'], g2=a['g2_ok'], g3=a['g3_ok'], g4=a['g4_ok'], g5=a['g5_ok'],
            failed_gates=a['failed_gates'], audit_status=a['audit_status'],
            fake_closure=a['fake_closure'], esc_tier=a['esc_tier'],
            cost_usd=a['cost_usd'], hist_loss_usd=a['hist_loss_usd'],
            rec_loss_usd=a['rec_loss_usd'], risk_base_usd=a['risk_base_usd'],
            exp_red_usd=a['exp_red_usd'], net_benefit_usd=a['net_benefit_usd'],
            roi_pct=a['roi_pct'], roi_mult=a['roi_mult'],
        ) for a in AUDITED},
    )
    return stats


def main():
    generate_attachments()
    generate_deliverable()
    stats = build_stats()
    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('generated attachments=5 deliverables=1 stats=', sp)
    print('counts=', json.dumps(stats['counts'], ensure_ascii=False))
    print('rates=', json.dumps(stats['rates'], ensure_ascii=False))
    print('escalation_groups=', json.dumps(stats['escalation_groups'], ensure_ascii=False))
    print('escalation_queue=', stats['escalation_queue'])
    print('financials=', json.dumps(stats['financials'], ensure_ascii=False))


if __name__ == '__main__':
    main()
