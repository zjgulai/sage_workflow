#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
tid=7709037467139624758 跟踪技术根因整改（P2 meta_hit=false）
场景：棉朵BloomBaby 2025 Q4 大促季（双11+黑五协同+双12复盘收口，基准日 2025-12-20，全表 CNY 口径）
国内电商与履约中台链路（微信小程序商城 / 天猫京东全球购 / OMS订单中心 / 国内WMS / SH-S01与CD-S01门店POS）
18 项技术事件 CAPA 根因整改闭环追踪。
与 T8（跨境多平台 API 限流/多币种汇率/GDPR-CCPA脱敏/海外仓Webhook，USD，2026-01-10）完全区隔。

产出：
- attachments/ 5 份 xlsx
- deliverables/ 1 份 6-sheet 审计台账 xlsx
- tmp/stats.json（全指标程序化计算输出，供 spec.json/TASK.md/docs 引用）
"""
import json
import os
import sys
from datetime import date, datetime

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

TID = '7709037467139624758'
CUTOFF_STR = '2025-12-20'
CUTOFF_DATE = date(2025, 12, 20)
CURRENCY = 'CNY'
SLA_DAYS = {'P0': 7, 'P1': 14, 'P2': 21, 'P3': 30}
DOUBLE_SIGN_LEVELS = {'P0', 'P1'}
MIN_OBS_HOURS = 72
MIN_PEAK_MULT = 1.5

SCOPE_NOTE = (
    '国内链路口径：仅覆盖棉朵BloomBaby国内电商与履约中台'
    '（微信小程序商城/天猫京东全球购/OMS订单中心/国内WMS杭州主仓/SH-S01与CD-S01门店POS），'
    '全表人民币CNY计量；不含跨境海外站点、多币种汇率及GDPR/CCPA合规项。'
)


def parse_date(s):
    if not s or s == '-':
        return None
    return datetime.strptime(s, '%Y-%m-%d').date()


def add_days(s, days):
    from datetime import timedelta
    return (parse_date(s) + timedelta(days=days)).strftime('%Y-%m-%d')


# ============================================================
# 原始输入数据 1：18 项技术事件 CAPA 基本台账（附件01）
# ============================================================
CAPAS = [
    dict(
        capa='CAPA-01', inc='INC-20251108-01', stage='双11', occur='2025-11-08',
        domain='OMS订单中心', issue='OMS拆合单存储过程死锁致积压',
        skus='NB-DB01/FW-80', level='P0', team='订单中台组', owner='陈默',
        self_status='已关闭', self_close='2025-11-15',
        direct_loss=186000.0, budget=45000.0,
        affected_orders=420, peak_qps=3850, err_code='ERR-DB-1213', comp_cny=18200.0,
    ),
    dict(
        capa='CAPA-02', inc='INC-20251109-04', stage='双11', occur='2025-11-09',
        domain='OMS订单中心', issue='OMS订单状态MQ回写乱序覆盖',
        skus='BB-1000/MB-300', level='P1', team='订单中台组', owner='张驰',
        self_status='已关闭', self_close='2025-11-30',
        direct_loss=48000.0, budget=32000.0,
        affected_orders=115, peak_qps=2100, err_code='ERR-MQ-409', comp_cny=6400.0,
    ),
    dict(
        capa='CAPA-03', inc='INC-20251110-07', stage='双11', occur='2025-11-10',
        domain='OMS订单中心', issue='OMS逆向退款并发重复打款资损',
        skus='CS-200/BB-1100', level='P0', team='交易逆向组', owner='王磊',
        self_status='已关闭', self_close='2025-11-16',
        direct_loss=92000.0, budget=38000.0,
        affected_orders=78, peak_qps=1420, err_code='ERR-PAY-502', comp_cny=9500.0,
    ),
    dict(
        capa='CAPA-04', inc='INC-20251212-02', stage='双12', occur='2025-12-12',
        domain='OMS订单中心', issue='OMS大促赠品配赠规则全表扫描拖慢主库',
        skus='CM-50/NB-Pull', level='P1', team='订单中台组', owner='陈默',
        self_status='待验证', self_close='-',
        direct_loss=36000.0, budget=25000.0,
        affected_orders=290, peak_qps=3200, err_code='ERR-SQL-TIMEOUT', comp_cny=4200.0,
    ),
    dict(
        capa='CAPA-05', inc='INC-20251129-03', stage='黑五协同', occur='2025-11-29',
        domain='OMS订单中心', issue='OMS跨仓调拨库存水位同步延迟致超卖',
        skus='BB-1000/CS-200', level='P0', team='库存中心组', owner='刘洋',
        self_status='整改中', self_close='-',
        direct_loss=78000.0, budget=50000.0,
        affected_orders=96, peak_qps=1680, err_code='ERR-INV-OVERSOLD', comp_cny=11400.0,
    ),
    dict(
        capa='CAPA-06', inc='INC-20251109-09', stage='双11', occur='2025-11-09',
        domain='微信小程序商城', issue='小程序拼团秒杀Redis库存非原子超卖',
        skus='BF-150/BF-250', level='P1', team='小程序研发组', owner='孙悦',
        self_status='已关闭', self_close='2025-11-22',
        direct_loss=64200.0, budget=28000.0,
        affected_orders=138, peak_qps=4600, err_code='ERR-RDS-ATOMIC', comp_cny=7800.0,
    ),
    dict(
        capa='CAPA-07', inc='INC-20251111-12', stage='双11', occur='2025-11-11',
        domain='微信小程序商城', issue='小程序满减与品牌券异常叠加致套利资损',
        skus='NB-DB01/NB-DB02', level='P1', team='小程序研发组', owner='赵明',
        self_status='已关闭', self_close='2025-11-23',
        direct_loss=85000.0, budget=26000.0,
        affected_orders=340, peak_qps=2890, err_code='ERR-CPN-STACK', comp_cny=5600.0,
    ),
    dict(
        capa='CAPA-08', inc='INC-20251116-05', stage='双11', occur='2025-11-16',
        domain='微信小程序商城', issue='小程序云函数冷启动毛刺致早教商详白屏超时',
        skus='TK-100/SW-60', level='P1', team='小程序研发组', owner='孙悦',
        self_status='已延期', self_close='-',
        direct_loss=27500.0, budget=42000.0,
        affected_orders=210, peak_qps=1950, err_code='ERR-SCF-504', comp_cny=3100.0,
    ),
    dict(
        capa='CAPA-09', inc='INC-20251213-02', stage='双12', occur='2025-12-13',
        domain='微信小程序商城', issue='小程序客服IM传图阻塞CDN同步回调超时',
        skus='BS-300/CM-50', level='P1', team='私域客服中台组', owner='赵明',
        self_status='整改中', self_close='-',
        direct_loss=12000.0, budget=18000.0,
        affected_orders=64, peak_qps=980, err_code='ERR-CDN-CB504', comp_cny=1800.0,
    ),
    dict(
        capa='CAPA-10', inc='INC-20251111-08', stage='双11', occur='2025-11-11',
        domain='国内WMS', issue='杭州主仓WMS电子面单打印服务堆外内存OOM',
        skus='BB-1000/CS-200', level='P1', team='仓储系统组', owner='周伟',
        self_status='已关闭', self_close='2025-11-24',
        direct_loss=52000.0, budget=22000.0,
        affected_orders=510, peak_qps=1120, err_code='ERR-JVM-OOM', comp_cny=6800.0,
    ),
    dict(
        capa='CAPA-11', inc='INC-20251128-06', stage='黑五协同', occur='2025-11-28',
        domain='国内WMS', issue='杭州主仓WMS复核扫描枪条码并发串单',
        skus='FW-80/NB-Pull', level='P1', team='仓储系统组', owner='周伟',
        self_status='已关闭', self_close='2025-12-10',
        direct_loss=34000.0, budget=24000.0,
        affected_orders=89, peak_qps=760, err_code='ERR-WMS-CTX', comp_cny=4100.0,
    ),
    dict(
        capa='CAPA-12', inc='INC-20251115-03', stage='双11', occur='2025-11-15',
        domain='国内WMS', issue='杭州仓AGV货位锁释放异常致拣货死等',
        skus='CM-90/BS-4', level='P2', team='仓储自动化组', owner='吴昊',
        self_status='待验证', self_close='-',
        direct_loss=21000.0, budget=19000.0,
        affected_orders=130, peak_qps=540, err_code='ERR-AGV-LOCK', comp_cny=2500.0,
    ),
    dict(
        capa='CAPA-13', inc='INC-20251118-04', stage='双11', occur='2025-11-18',
        domain='国内WMS', issue='杭州仓母婴洗护效期FEFO策略多波次退化',
        skus='CM-50/BS-300', level='P1', team='仓储系统组', owner='吴昊',
        self_status='整改中', self_close='-',
        direct_loss=31500.0, budget=27000.0,
        affected_orders=74, peak_qps=620, err_code='ERR-FEFO-SQL', comp_cny=5200.0,
    ),
    dict(
        capa='CAPA-14', inc='INC-20251128-02', stage='黑五协同', occur='2025-11-28',
        domain='天猫京东全球购', issue='天猫国际完税价税分摊0.01元舍入卡单',
        skus='FM-02/SC-250', level='P1', team='全渠道网关组', owner='李娜',
        self_status='已关闭', self_close='2025-12-18',
        direct_loss=29000.0, budget=18000.0,
        affected_orders=86, peak_qps=880, err_code='ERR-TAX-ROUND', comp_cny=2900.0,
    ),
    dict(
        capa='CAPA-15', inc='INC-20251113-07', stage='双11', occur='2025-11-13',
        domain='天猫京东全球购', issue='京东价保自动同步网关超时断连',
        skus='BB-1000/CS-200', level='P2', team='全渠道网关组', owner='李娜',
        self_status='已关闭', self_close='2025-12-01',
        direct_loss=24000.0, budget=16000.0,
        affected_orders=105, peak_qps=710, err_code='ERR-GW-CONN', comp_cny=3600.0,
    ),
    dict(
        capa='CAPA-16', inc='INC-20251127-01', stage='黑五协同', occur='2025-11-27',
        domain='天猫京东全球购', issue='天猫国际入仓保税回调报文大并发积压',
        skus='NB-DB01/FM-02', level='P2', team='全渠道网关组', owner='钱进',
        self_status='已延期', self_close='-',
        direct_loss=18500.0, budget=21000.0,
        affected_orders=142, peak_qps=1240, err_code='ERR-CB-QUEUE', comp_cny=2100.0,
    ),
    dict(
        capa='CAPA-17', inc='INC-20251112-05', stage='双11', occur='2025-11-12',
        domain='门店POS', issue='SH-S01门店自提核销并发扫码双扣库存',
        skus='MB-300/BB-1000', level='P2', team='门店终端组', owner='郑涛',
        self_status='已关闭', self_close='2025-12-02',
        direct_loss=14800.0, budget=15000.0,
        affected_orders=23, peak_qps=180, err_code='ERR-POS-DUP', comp_cny=1400.0,
    ),
    dict(
        capa='CAPA-18', inc='INC-20251120-02', stage='双11', occur='2025-11-20',
        domain='门店POS', issue='CD-S01门店POS离线断网缓存回传丢单',
        skus='FW-80/NB-DB01', level='P3', team='门店终端组', owner='郑涛',
        self_status='已关闭', self_close='2025-12-15',
        direct_loss=11200.0, budget=14000.0,
        affected_orders=19, peak_qps=95, err_code='ERR-POS-CACHE', comp_cny=1100.0,
    ),
]

# ============================================================
# 原始输入数据 2：5-Why 根因分析链与整改措施明细（附件02）
# ============================================================
FIVE_WHYS = {
    'CAPA-01': dict(
        w1='大促开门红拆合单接口抛出大量DB死锁错误',
        w2='多个并发事务交叉申请同一批次SKU库存行锁',
        w3='拆单遍历SKU列表顺序随机导致环形锁等待',
        w4='核心交易与查询共用主库连接池拉长事务持有时间',
        w5='缺少按SKU升序加锁规范与读写分离死锁自动退避机制',
        cat='事务与锁竞争', depth='5层完整', basis='机制/代码/架构级', target_mod='oms-split-service',
    ),
    'CAPA-02': dict(
        w1='OMS部分已发货订单状态回退为待审核',
        w2='MQ消费节点并发处理同一订单的两次状态变更消息',
        w3='先发出的旧状态消息因网络抖动晚于新状态到达消费端',
        w4='消费端直接按消息体覆盖数据库状态字段',
        w5='订单状态机缺乏递增版本号CAS乐观锁与乱序死信隔离机制',
        cat='架构与并发缺陷', depth='5层完整', basis='机制/代码/架构级', target_mod='oms-mq-consumer',
    ),
    'CAPA-03': dict(
        w1='消费者收到双11大额安全座椅退单的重复退款打款',
        w2='短时间内收到渠道与客服端双路并发退款请求',
        w3='退款网关未对同一售后单号互斥串行化执行',
        w4='财务打款回调延迟期间退款单仍处于可触发态',
        w5='缺少分布式幂等令牌表与退款状态机原子CAS打款锁',
        cat='防重幂等缺失', depth='5层完整', basis='机制/代码/架构级', target_mod='oms-refund-core',
    ),
    'CAPA-04': dict(
        w1='双12直播高峰OMS下单接口耗时飙升触发超时熔断',
        w2='主库CPU打满且慢查询日志集中于配赠规则表',
        w3='大促多档赠品规则导致每次下单触发全表扫描匹配',
        w4='配赠校验直接穿透主库而非读取本地缓存',
        w5='缺乏赠品规则表联合索引与本地Caffeine二级缓存机制',
        cat='架构与并发缺陷', depth='5层完整', basis='机制/代码/架构级', target_mod='oms-promo-gift',
    ),
    'CAPA-05': dict(
        w1='杭州仓与门店前置仓跨仓调拨期间发生线上超卖',
        w2='可用库存视图未及时扣减已锁定调拨单数量',
        w3='库存中心每30分钟才全量拉取一次跨仓调拨快照',
        w4='调拨单创建与可售库存扣减未纳入同一实时消息链路',
        w5='缺乏基于Binlog的实时增量库存同步与跨仓预占锁机制',
        cat='架构与并发缺陷', depth='5层完整', basis='机制/代码/架构级', target_mod='oms-inv-sync',
    ),
    'CAPA-06': dict(
        w1='小程序防胀气奶瓶拼团秒杀结束后实际下单超出活动库存',
        w2='压测未覆盖的高并发瞬间多个请求同时判定库存充足',
        w3='应用层先执行Redis GET判断再执行DECR扣减',
        w4='数据库落单时未校验剩余库存非负约束',
        w5='秒杀库存扣减缺少Redis Lua原子脚本与DB乐观锁双重兜底',
        cat='事务与锁竞争', depth='5层完整', basis='机制/代码/架构级', target_mod='wx-mall-promo',
    ),
    'CAPA-07': dict(
        w1='小程序双11订单出现满减与多张品牌券异常叠加低价成交',
        w2='黑产或高频用户同时提交多类优惠券组合报文',
        w3='运营活动配置未在后台标记互斥组且大促瞬时刷单并发高（分析止步于操作与外部流量）',
        w4='（未追问计价引擎为何允许非法传参入账）',
        w5='（缺失：未穿透至后台wx-coupon-calc缺互斥规则强校验引擎）',
        cat='边界校验与降级缺失', depth='3层停滞', basis='表象/外因归因停滞', target_mod='wx-coupon-calc',
    ),
    'CAPA-08': dict(
        w1='小程序早教玩具商详页在大促切换期出现间歇性白屏超时',
        w2='小程序云函数瞬时并发扩缩容产生1.8秒冷启动毛刺',
        w3='商详渲染函数同步串行调用商品/评论/库存3个下游接口',
        w4='非实时价格数据未前置静态化缓存到CDN边缘',
        w5='核心商详渲染与云函数强耦合且缺乏静态化降级容器节点',
        cat='边界校验与降级缺失', depth='5层完整', basis='机制/代码/架构级', target_mod='wx-detail-ssr',
    ),
    'CAPA-09': dict(
        w1='双12期间小程序客服IM反馈图片发送失败率上升',
        w2='大量高清售后图片同步请求占满应用网关工作线程',
        w3='上传接口采用客户端→应用网关→CDN同步中转架构',
        w4='CDN安全鉴权回调同步阻塞等待转码完成',
        w5='大文件媒体链路缺乏客户端直传OSS与异步MQ回调机制',
        cat='架构与并发缺陷', depth='5层完整', basis='机制/代码/架构级', target_mod='wx-im-media',
    ),
    'CAPA-10': dict(
        w1='杭州主仓WMS电子面单打印服务夜高峰进程意外退出',
        w2='容器监控显示堆外直接内存持续增长直至触发系统OOM Killer',
        w3='PDF面单渲染引擎每生成一张面单均新建系统字体句柄',
        w4='JNI渲染组件未显式释放句柄且容器未设直接内存上限',
        w5='缺乏字体对象池复用机制与JVM堆外上限及探针自动摘流',
        cat='监控告警与容灾配置缺陷', depth='5层完整', basis='机制/代码/架构级', target_mod='wms-print-core',
    ),
    'CAPA-11': dict(
        w1='杭州仓复核打包台出现A订单商品混入B订单包裹的串单错发',
        w2='同一复核台相邻两次扫码间隔极短时发生上下文读取错乱',
        w3='扫描枪输入监听服务在复用线程变量时未清空上一单号',
        w4='高并发双工位共用服务实例时静态缓存发生线程安全冲突',
        w5='wms-pack-scan扫码会话上下文未按操作工号+台席严格线程隔离',
        cat='事务与锁竞争', depth='5层完整', basis='机制/代码/架构级', target_mod='wms-pack-scan',
    ),
    'CAPA-12': dict(
        w1='杭州仓大件床品拣货区AGV货架长期锁定无法被其他波次调度',
        w2='异常断电重启后的拣货任务未发送货位解锁指令',
        w3='AGV调度中间件对货位锁采用永久占用模型',
        w4='任务状态异常终止时缺乏定时巡检清理逻辑',
        w5='wms-agv-lock货位锁缺乏TTL租约自动续期与超时强释放守护线程',
        cat='监控告警与容灾配置缺陷', depth='5层完整', basis='机制/代码/架构级', target_mod='wms-agv-lock',
    ),
    'CAPA-13': dict(
        w1='杭州仓多波次合并拣货时发出了较新批次而非临近效期洗护库存',
        w2='波次下发的推荐库位与FEFO效期账本推荐库位不一致',
        w3='波次合并模块在重排拣货路径时覆盖了单品效期排序字段',
        w4='合单SQL仅按库位通道编码ASC排序提升行走效率',
        w5='wms-fefo-wave波次合并SQL未将效期到期日置于最外层第一排序键',
        cat='边界校验与降级缺失', depth='5层完整', basis='机制/代码/架构级', target_mod='wms-fefo-wave',
    ),
    'CAPA-14': dict(
        w1='天猫国际保税直邮辅食机订单推送海关验算时报0.01元总价不平',
        w2='网关拆分商品完税价与税费分摊后加总与实付差1分钱',
        w3='Java网关层部分折扣比例计算使用float浮点数中间变量',
        w4='分摊金额各子项独立四舍五入而未做末项差额倒挤',
        w5='tmall-jd-gateway计价未强制全链路整数分BigDecimal运算与末行倒挤',
        cat='边界校验与降级缺失', depth='5层完整', basis='机制/代码/架构级', target_mod='tmall-jd-gateway',
    ),
    'CAPA-15': dict(
        w1='京东价保自动同步任务在晚高峰批量报SocketTimeoutException',
        w2='大量价保校验请求短时间内耗尽短连接端口池',
        w3='每次调用平台价保接口均新建TLS短连接未开启Keep-Alive复用',
        w4='下游接口抖动时客户端同步无限等待且无退避重试上限',
        w5='jd-price-sync网关缺乏HTTP连接池保活配置与熔断降级开关',
        cat='监控告警与容灾配置缺陷', depth='5层完整', basis='机制/代码/架构级', target_mod='jd-price-sync',
    ),
    'CAPA-16': dict(
        w1='黑五期间天猫国际入仓保税清关回执回调出现40分钟延迟积压',
        w2='回调消费队列积压深度突破15万条触发下游告警',
        w3='回执验签解密消费组仅部署单线程单分区顺序拉取',
        w4='不同保税仓区回执彼此无依赖却被强制在同一队列串行阻塞',
        w5='tmall-bonded-cb回调消费缺乏按仓区Hash分片并发及弹性扩容机制',
        cat='架构与并发缺陷', depth='5层完整', basis='机制/代码/架构级', target_mod='tmall-bonded-cb',
    ),
    'CAPA-17': dict(
        w1='上海SH-S01体验店线上下单门店自提订单出现门店库存被扣减两次',
        w2='店员在门店无线信号波动下连续点击核销按钮',
        w3='POS端二次重试请求未携带唯一交易请求流水号',
        w4='中台库存扣减接口未对同一自提核销码做状态前置幂等拦截',
        w5='pos-pickup-sync缺乏核销request_uuid唯一防重键与状态机原子校验',
        cat='防重幂等缺失', depth='5层完整', basis='机制/代码/架构级', target_mod='pos-pickup-sync',
    ),
    'CAPA-18': dict(
        w1='成都CD-S01门店网络闪断恢复后当日有19笔离线收银小票未回传中台',
        w2='门店收银平板浏览器标签页意外刷新导致待补传订单蒸发',
        w3='离线收银订单仅暂存在前端内存数组Variable中',
        w4='网络恢复重连机制未触发持久化存储校验与ACK确认删除',
        w5='pos-offline-queue缺乏本地SQLite持久化事务队列与重连ACK重传机制',
        cat='门店离线同步机制缺陷', depth='5层完整', basis='机制/代码/架构级', target_mod='pos-offline-queue',
    ),
}

ACTIONS = [
    # CAPA-01
    ('ACT-01A', 'CAPA-01', '临时治标绕行', '表象止血(Why1-2)', 'ops-manual', '是', '2025-11-08', '无PR-运维脚本kill锁并限流', '大促当晚人工查杀阻塞会话并临时下调拆单并发线程'),
    ('ACT-01B', 'CAPA-01', '永久治本改造', '直击根因(Why3-5)', 'oms-split-service', '是', '2025-11-11', 'PR-OMS-20251111', '改造拆单按SKU升序加排他锁+主从读写分离+死锁退避重试'),
    # CAPA-02
    ('ACT-02A', 'CAPA-02', '临时治标绕行', '表象止血(Why1-2)', 'ops-manual', '是', '2025-11-09', '无PR-手工对账修复脚本', '每日定时脚本比对物流实态刷正被回退的OMS订单状态'),
    ('ACT-02B', 'CAPA-02', '永久治本改造', '直击根因(Why3-5)', 'oms-mq-consumer', '是', '2025-11-26', 'PR-OMS-20251126', '新增订单状态版本CAS乐观锁校验与乱序消息死信隔离队列'),
    # CAPA-03 (fake closure: only temporary workaround live!)
    ('ACT-03A', 'CAPA-03', '临时治标绕行', '表象止血(Why1-2)', 'oms-refund-config', '是', '2025-11-11', 'CHG-20251111', '临时把自动退款上限降至500元以下并每日手工导出重复单追回'),
    ('ACT-03B', 'CAPA-03', '永久治本改造', '直击根因(Why3-5)', 'oms-refund-core', '否', '-', '无PR(开发中)', '建设退款分布式幂等令牌表与财务打款原子CAS锁(尚未上线)'),
    # CAPA-04 (permanent fix live, awaiting 72h & E5)
    ('ACT-04A', 'CAPA-04', '临时治标绕行', '表象止血(Why1-2)', 'ops-manual', '是', '2025-12-12', '无PR-切异步补发开关', '双12高峰期降级关闭实时赠品校验改为次日异步补发'),
    ('ACT-04B', 'CAPA-04', '永久治本改造', '直击根因(Why3-5)', 'oms-promo-gift', '是', '2025-12-18', 'PR-OMS-20251218', '赠品规则表新增联合索引并引入本地Caffeine二级缓存'),
    # CAPA-05 (lagging, only temporary workaround)
    ('ACT-05A', 'CAPA-05', '临时治标绕行', '表象止血(Why1-2)', 'oms-inv-cron', '是', '2025-11-30', 'CHG-20251130', '定时全量刷库缩短至15分钟+热销大件手工预留安全库存'),
    ('ACT-05B', 'CAPA-05', '永久治本改造', '直击根因(Why3-5)', 'oms-inv-sync', '否', '-', '无PR(联调中)', '基于Binlog实时增量库存同步与跨仓调拨预占锁改造(未上线)'),
    # CAPA-06
    ('ACT-06A', 'CAPA-06', '临时治标绕行', '表象止血(Why1-2)', 'ops-manual', '是', '2025-11-09', '无PR-活动下架', '临时关闭拼团秒杀前端入口并对超卖客户致电发补偿券'),
    ('ACT-06B', 'CAPA-06', '永久治本改造', '直击根因(Why3-5)', 'wx-mall-promo', '是', '2025-11-18', 'PR-WX-20251118', '上线Redis Lua原子扣减脚本+MySQL stock>=qty乐观锁兜底'),
    # CAPA-07 (fake closure: 5Why stalled + misaligned frontend patch)
    ('ACT-07A', 'CAPA-07', '临时治标绕行', '表象止血(前端遮罩)', 'wx-frontend-ui', '是', '2025-11-15', 'PR-WXFE-20251115', '仅在小程序前端隐藏满减与品牌券同勾按钮(后端API未改，模块错位)'),
    ('ACT-07B', 'CAPA-07', '永久治本改造', '直击根因(Why3-5)', 'wx-coupon-calc', '否', '-', '无PR(未排期)', '后端计价引擎强校验券互斥组矩阵与最大优惠上限拦截(未实施)'),
    # CAPA-08 (compliant extension)
    ('ACT-08A', 'CAPA-08', '临时治标绕行', '表象止血(Why1-2)', 'ops-warmup', '是', '2025-11-17', 'CHG-20251117', '配置定时每5分钟心跳预热小程序云函数实例降低冷启动概率'),
    ('ACT-08B', 'CAPA-08', '永久治本改造', '直击根因(Why3-5)', 'wx-detail-ssr', '否', '-', '无PR(灰度改造中)', '拆离早教商详至容器化SSR节点并实现非实时数据CDN静态化'),
    # CAPA-09 (within initial SLA)
    ('ACT-09A', 'CAPA-09', '临时治标绕行', '表象止血(Why1-2)', 'wx-im-config', '是', '2025-12-13', 'CHG-20251213', '临时将小程序IM客服单张上传图片限制为≤2MB'),
    ('ACT-09B', 'CAPA-09', '永久治本改造', '直击根因(Why3-5)', 'wx-im-media', '否', '-', '无PR(联调中)', '改造客服图片客户端直传OSS并由MQ异步触发CDN审核回调'),
    # CAPA-10
    ('ACT-10A', 'CAPA-10', '临时治标绕行', '表象止血(Why1-2)', 'ops-cron', '是', '2025-11-11', 'CHG-20251111', '配置定时每2小时自动重启WMS面单打印服务实例'),
    ('ACT-10B', 'CAPA-10', '永久治本改造', '直击根因(Why3-5)', 'wms-print-core', '是', '2025-11-20', 'PR-WMS-20251120', '改造PDF字体对象池复用+配置堆外内存上限与K8s探针摘流'),
    # CAPA-11 (fake closure: fix live, failed 5-element & self-approved)
    ('ACT-11A', 'CAPA-11', '永久治本改造', '直击根因(Why3-5)', 'wms-pack-scan', '是', '2025-12-09', 'PR-WMS-20251209', '改造扫码会话按操作工号+台席线程隔离(未做1.5x并发压测即匆忙关单)'),
    # CAPA-12 (fix live late, awaiting E5)
    ('ACT-12A', 'CAPA-12', '临时治标绕行', '表象止血(Why1-2)', 'ops-manual', '是', '2025-11-16', '无PR-手工解锁', '现场运维每小时巡检并手工SQL清理僵死AGV货位锁'),
    ('ACT-12B', 'CAPA-12', '永久治本改造', '直击根因(Why3-5)', 'wms-agv-lock', '是', '2025-12-17', 'PR-WMS-20251217', '引入货位锁TTL租约自动续期与超时强释放守护线程'),
    # CAPA-13 (lagging past approved extension)
    ('ACT-13A', 'CAPA-13', '临时治标绕行', '表象止血(Why1-2)', 'ops-manual', '是', '2025-11-19', '无PR-人工拆波次', '禁止洗护类目参与多波次合并，由仓管人工单独拣选'),
    ('ACT-13B', 'CAPA-13', '永久治本改造', '直击根因(Why3-5)', 'wms-fefo-wave', '否', '-', '无PR(测试修Bug中)', '重构波次合并SQL强制效期到期日为第一排序键并建回归用例'),
    # CAPA-14
    ('ACT-14A', 'CAPA-14', '临时治标绕行', '表象止血(Why1-2)', 'ops-manual', '是', '2025-11-28', '无PR-补差重推脚本', '运维脚本对卡单的0.01元差异订单手工抹平尾差后重推清关'),
    ('ACT-14B', 'CAPA-14', '永久治本改造', '直击根因(Why3-5)', 'tmall-jd-gateway', '是', '2025-12-14', 'PR-GW-20251214', '计价拆分全链路改用整数分BigDecimal计算并增加末行倒挤校准'),
    # CAPA-15 (fake closure: fix live, failed E1/E3)
    ('ACT-15A', 'CAPA-15', '永久治本改造', '直击根因(Why3-5)', 'jd-price-sync', '是', '2025-11-27', 'PR-GW-20251127', '价保同步网关启用HTTP连接池Keep-Alive复用与断路器熔断重试'),
    # CAPA-16 (compliant extension)
    ('ACT-16A', 'CAPA-16', '临时治标绕行', '表象止血(Why1-2)', 'tmall-bonded-config', '是', '2025-11-28', 'CHG-20251128', '临时将单队列消费者线程池拉满并手工重放积压死信'),
    ('ACT-16B', 'CAPA-16', '永久治本改造', '直击根因(Why3-5)', 'tmall-bonded-cb', '否', '-', '无PR(联调中)', '改造天猫国际回调报文按保税仓区Hash分片并发消费'),
    # CAPA-17
    ('ACT-17A', 'CAPA-17', '临时治标绕行', '表象止血(Why1-2)', 'ops-manual', '是', '2025-11-12', '无PR-日终手工平账', '店长每日闭店人工核对SH-S01自提流水并冲正双扣库存'),
    ('ACT-17B', 'CAPA-17', '永久治本改造', '直击根因(Why3-5)', 'pos-pickup-sync', '是', '2025-11-28', 'PR-POS-20251128', '核销接口强制request_uuid唯一索引防重与中台核销状态机原子校验'),
    # CAPA-18 (fake closure: only manual CSV workaround, within SLA on 12-20)
    ('ACT-18A', 'CAPA-18', '临时治标绕行', '表象止血(Why1-2)', 'ops-manual', '是', '2025-11-21', 'CHG-20251121', 'CD-S01店员每日闭店导出本地收银小票CSV手工上传中台补录'),
    ('ACT-18B', 'CAPA-18', '永久治本改造', '直击根因(Why3-5)', 'pos-offline-queue', '否', '-', '无PR(排期下季度)', '门店POS端接入本地SQLite持久化队列与网络恢复ACK重传机制'),
]

# ============================================================
# 原始输入数据 3：延期审批申请记录（附件03）
# ============================================================
EXTENSIONS = [
    dict(ext_id='EXT-20251124-02', capa='CAPA-02', apply_date='2025-11-24',
         req_days=10, req_due='2025-12-03', approver='订单组组长',
         double_sign='否', status='已驳回', reason='MQ联调人力不足，事后补提延期'),
    dict(ext_id='EXT-20251204-05', capa='CAPA-05', apply_date='2025-12-04',
         req_days=10, req_due='2025-12-16', approver='库存组组长',
         double_sign='否', status='已驳回', reason='跨仓Binlog改造复杂(P0未达技术VP+业务双签驳回)'),
    dict(ext_id='EXT-20251127-08', capa='CAPA-08', apply_date='2025-11-27',
         req_days=28, req_due='2025-12-28', approver='技术VP+私域运营总监',
         double_sign='是', status='已批准', reason='需新建独立SSR容器集群并与CDN联调'),
    dict(ext_id='EXT-20251208-12', capa='CAPA-12', apply_date='2025-12-08',
         req_days=14, req_due='2025-12-20', approver='SRE负责人',
         double_sign='否', status='已驳回', reason='杭州仓硬件停机窗口排队，超期2天后补报被拒'),
    dict(ext_id='EXT-20251201-13', capa='CAPA-13', apply_date='2025-12-01',
         req_days=10, req_due='2025-12-12', approver='技术VP+供应链总监',
         double_sign='是', status='已批准', reason='波次合并逻辑与效期规则回归用例较多'),
    dict(ext_id='EXT-20251215-16', capa='CAPA-16', apply_date='2025-12-15',
         req_days=14, req_due='2026-01-01', approver='SRE负责人',
         double_sign='否', status='已批准', reason='需协同天猫国际保税网关沙箱联调分片消费'),
]

# ============================================================
# 原始输入数据 4：压测/回归验证证据与同类故障复发记录（附件04）
# ============================================================
VERIFICATIONS = {
    'CAPA-01': dict(ver_date='2025-11-15', tester='林骁(SRE)', dev='陈默',
                    e1='是', pr_bind='PR-OMS-20251111', e2='是', peak_mult=2.0,
                    e3='是', slo_note='P99由1840ms降至68ms，死锁0次',
                    e4='是', obs_hours=96, e5='是', qa_sign='林骁(SRE)'),
    'CAPA-02': dict(ver_date='2025-11-30', tester='林骁(SRE)', dev='张驰',
                    e1='是', pr_bind='PR-OMS-20251126', e2='是', peak_mult=1.8,
                    e3='是', slo_note='乱序状态覆盖率由1.9%降至0.0%',
                    e4='是', obs_hours=96, e5='是', qa_sign='林骁(SRE)'),
    'CAPA-03': dict(ver_date='2025-11-16', tester='周敏(QA)', dev='王磊',
                    e1='否', pr_bind='无代码PR(仅CHG-20251111配置)', e2='否', peak_mult=1.0,
                    e3='是', slo_note='仅单线程脚本核对退款上限配置生效',
                    e4='是', obs_hours=96, e5='是', qa_sign='周敏(QA)'),
    'CAPA-04': dict(ver_date='2025-12-19', tester='待指派', dev='陈默',
                    e1='是', pr_bind='PR-OMS-20251218', e2='是', peak_mult=2.2,
                    e3='是', slo_note='配赠查询SQL由420ms降至6ms',
                    e4='否', obs_hours=48, e5='否', qa_sign='待独立SRE交叉复核'),
    'CAPA-05': dict(ver_date='-', tester='-', dev='刘洋',
                    e1='否', pr_bind='未上线', e2='否', peak_mult=0.0,
                    e3='否', slo_note='未提交验证',
                    e4='否', obs_hours=0, e5='否', qa_sign='未提交'),
    'CAPA-06': dict(ver_date='2025-11-22', tester='周敏(QA)', dev='孙悦',
                    e1='是', pr_bind='PR-WX-20251118', e2='是', peak_mult=1.8,
                    e3='是', slo_note='5000并发秒杀压测超卖0单，错误率0.0%',
                    e4='是', obs_hours=96, e5='是', qa_sign='周敏(QA)'),
    'CAPA-07': dict(ver_date='2025-11-23', tester='赵明', dev='赵明',
                    e1='否', pr_bind='仅PR-WXFE-20251115前端补丁', e2='否', peak_mult=0.5,
                    e3='是', slo_note='前端UI截屏不可勾选多券(未测后端计价API)',
                    e4='是', obs_hours=96, e5='否', qa_sign='赵明(开发本人自批)'),
    'CAPA-08': dict(ver_date='-', tester='-', dev='孙悦',
                    e1='否', pr_bind='灰度改造中', e2='否', peak_mult=0.0,
                    e3='否', slo_note='未提交验证',
                    e4='否', obs_hours=0, e5='否', qa_sign='未提交'),
    'CAPA-09': dict(ver_date='-', tester='-', dev='赵明',
                    e1='否', pr_bind='联调中', e2='否', peak_mult=0.0,
                    e3='否', slo_note='未提交验证',
                    e4='否', obs_hours=0, e5='否', qa_sign='未提交'),
    'CAPA-10': dict(ver_date='2025-11-24', tester='林骁(SRE)', dev='周伟',
                    e1='是', pr_bind='PR-WMS-20251120', e2='是', peak_mult=1.6,
                    e3='是', slo_note='12h连续波次面单压测堆外内存稳定于512MB',
                    e4='是', obs_hours=96, e5='是', qa_sign='林骁(SRE)'),
    'CAPA-11': dict(ver_date='2025-12-10', tester='周伟', dev='周伟',
                    e1='是', pr_bind='PR-WMS-20251209', e2='否', peak_mult=0.8,
                    e3='是', slo_note='0.8x常规流量扫描无串单，缺1.5x双工位并发压测',
                    e4='否', obs_hours=24, e5='否', qa_sign='周伟(开发本人自批)'),
    'CAPA-12': dict(ver_date='2025-12-20', tester='待QA复核', dev='吴昊',
                    e1='是', pr_bind='PR-WMS-20251217', e2='是', peak_mult=1.6,
                    e3='是', slo_note='模拟断电后30s租约自动释放货位锁100%成功',
                    e4='是', obs_hours=72, e5='否', qa_sign='待独立QA交叉签字'),
    'CAPA-13': dict(ver_date='-', tester='-', dev='吴昊',
                    e1='否', pr_bind='未上线', e2='否', peak_mult=0.0,
                    e3='否', slo_note='未提交验证',
                    e4='否', obs_hours=0, e5='否', qa_sign='未提交'),
    'CAPA-14': dict(ver_date='2025-12-18', tester='赵凯(QA)', dev='李娜',
                    e1='是', pr_bind='PR-GW-20251214', e2='是', peak_mult=1.7,
                    e3='是', slo_note='10万笔边界分摊金额卡单率由0.8%降至0.0%',
                    e4='是', obs_hours=96, e5='是', qa_sign='赵凯(QA)'),
    'CAPA-15': dict(ver_date='2025-12-01', tester='赵凯(QA)', dev='李娜',
                    e1='否', pr_bind='旧镜像分支(未绑定PR-GW-20251127)', e2='是', peak_mult=1.5,
                    e3='否', slo_note='仅口头记录“测试无报错”，缺P99与超时率量化对比',
                    e4='是', obs_hours=96, e5='是', qa_sign='赵凯(QA)'),
    'CAPA-16': dict(ver_date='-', tester='-', dev='钱进',
                    e1='否', pr_bind='联调中', e2='否', peak_mult=0.0,
                    e3='否', slo_note='未提交验证',
                    e4='否', obs_hours=0, e5='否', qa_sign='未提交'),
    'CAPA-17': dict(ver_date='2025-12-02', tester='赵凯(QA)', dev='郑涛',
                    e1='是', pr_bind='PR-POS-20251128', e2='是', peak_mult=2.0,
                    e3='是', slo_note='SH-S01弱网200次连击重放核销双扣率为0',
                    e4='是', obs_hours=96, e5='是', qa_sign='赵凯(QA)'),
    'CAPA-18': dict(ver_date='2025-12-15', tester='郑涛', dev='郑涛',
                    e1='否', pr_bind='无代码PR(仅手工CSV操作SOP)', e2='否', peak_mult=0.0,
                    e3='否', slo_note='无弱网断网压测及量化丢失率对比',
                    e4='是', obs_hours=72, e5='否', qa_sign='郑涛(开发本人自批)'),
}

RECURRENCES = [
    dict(rec_id='REC-01', capa='CAPA-03', rec_date='2025-11-29', domain='OMS订单中心',
         desc='黑五退单潮下大额退款绕过500元人工阈值再次发生41笔并发重复打款',
         same_root='是', phase='假关闭后复发', loss=38500.0, orders=41),
    dict(rec_id='REC-02', capa='CAPA-03', rec_date='2025-12-12', domain='OMS订单中心',
         desc='双12退单集中处理时客服+平台双路同时退款触发27笔重复打款',
         same_root='是', phase='假关闭后复发', loss=24500.0, orders=27),
    dict(rec_id='REC-03', capa='CAPA-05', rec_date='2025-12-12', domain='OMS订单中心',
         desc='双12热销大件跨仓调拨15分钟窗口期滞后致53笔安全座椅超卖',
         same_root='是', phase='治标绕行期间复发', loss=61500.0, orders=53),
    dict(rec_id='REC-04', capa='CAPA-07', rec_date='2025-12-12', domain='微信小程序商城',
         desc='双12黑产脚本直接调用后端计价接口绕过前端UI遮罩叠加领券312单',
         same_root='是', phase='假关闭后复发', loss=74000.0, orders=312),
    dict(rec_id='REC-05', capa='CAPA-11', rec_date='2025-12-13', domain='国内WMS',
         desc='双12高并发多台席作业下0.8x未覆盖边界条件复现条码串单64单',
         same_root='是', phase='假关闭后复发', loss=29600.0, orders=64),
    dict(rec_id='REC-06', capa='CAPA-13', rec_date='2025-12-15', domain='国内WMS',
         desc='双12后续波次人工拆单漏选导致38笔洗护产品未按FEFO出库产生客诉',
         same_root='是', phase='二次逾期期间复发', loss=16800.0, orders=38),
    dict(rec_id='REC-07', capa='CAPA-06', rec_date='2025-12-12', domain='微信小程序商城',
         desc='双12新品活动页静态CDN缓存头误配致短暂白屏(非Redis秒杀原子锁根因，独立新单)',
         same_root='否-新独立故障', phase='噪声剔除', loss=3200.0, orders=14),
]

# ============================================================
# 审计规则引擎（CAPA-R01 ~ CAPA-R08，100% 程序化判定）
# ============================================================
EXT_MAP = {}
for e in EXTENSIONS:
    EXT_MAP.setdefault(e['capa'], []).append(e)


def evaluate_5why_and_actions(c):
    cid = c['capa']
    fw = FIVE_WHYS[cid]
    acts = [a for a in ACTIONS if a[1] == cid]
    temp_acts = [a for a in acts if a[2] == '临时治标绕行']
    perm_acts = [a for a in acts if a[2] == '永久治本改造']
    live_perm = [a for a in perm_acts if a[5] == '是']
    aligned_live_perm = [a for a in live_perm if a[4] == fw['target_mod']]

    # 校验：有些单把前端补丁标成临时治标绕行且模块错位，亦检查任何已上线措施是否命中 target_mod
    penetration_ok = (fw['depth'] == '5层完整' and fw['basis'] == '机制/代码/架构级')
    perm_live_ok = len(aligned_live_perm) > 0
    perm_deploy_date = aligned_live_perm[0][6] if aligned_live_perm else None

    if not penetration_ok and not perm_live_ok:
        match_note = f"5-Why停滞({fw['depth']})且无对位永久治本上线(仅模块错位前端/临时绕行)"
    elif not penetration_ok:
        match_note = f"5-Why停滞({fw['depth']})"
    elif not perm_live_ok:
        match_note = '5-Why穿透但仅临时治标绕行上线，永久治本未上线'
    else:
        match_note = f"5-Why穿透且永久治本已上线对位({fw['target_mod']})"

    return dict(
        penetration_ok=penetration_ok,
        perm_live_ok=perm_live_ok,
        perm_deploy_date=perm_deploy_date,
        temp_count=len(temp_acts),
        perm_count=len(perm_acts),
        live_perm_count=len(live_perm),
        temp_summary='；'.join(f"{a[0]}:{a[8]}" for a in temp_acts) or '无',
        perm_summary='；'.join(f"{a[0]}({a[5]}上线,{a[7]}):{a[8]}" for a in perm_acts) or '无',
        match_note=match_note,
    )


def evaluate_verif(c):
    cid = c['capa']
    v = VERIFICATIONS[cid]
    # 硬校验 E1~E5
    e1 = (v['e1'] == '是')
    e2 = (v['e2'] == '是' and v['peak_mult'] >= MIN_PEAK_MULT)
    e3 = (v['e3'] == '是')
    e4 = (v['e4'] == '是' and v['obs_hours'] >= MIN_OBS_HOURS)
    # E5 必须独立人且≠开发责任人
    e5 = (v['e5'] == '是' and v['tester'] != v['dev'] and v['tester'] not in ('-', '待指派', '待QA复核'))

    flags = [('E1环境PR一致', e1), ('E2≥1.5x峰值场景', e2), ('E3量化SLO对比', e3),
             ('E4观察≥72h', e4), ('E5独立交叉复核', e5)]
    score = sum(1 for _, ok in flags if ok)
    missing = [name for name, ok in flags if not ok]
    verif_ok = (score == 5)
    verif_date = v['ver_date'] if v['ver_date'] != '-' else None
    return dict(
        score=score, missing=missing, verif_ok=verif_ok, verif_date=verif_date,
        flags=flags, raw=v,
    )


def evaluate_sla(c, act_res, ver_res):
    cid = c['capa']
    sla_days = SLA_DAYS[c['level']]
    init_due_str = add_days(c['occur'], sla_days)
    init_due = parse_date(init_due_str)

    exts = EXT_MAP.get(cid, [])
    legal_ext = None
    ext_note = '无延期申请'
    if exts:
        e = exts[0]
        apply_d = parse_date(e['apply_date'])
        req_due_d = parse_date(e['req_due'])
        need_double = c['level'] in DOUBLE_SIGN_LEVELS
        sign_ok = (e['double_sign'] == '是') if need_double else True
        pre_deadline = (apply_d <= init_due)
        approved = (e['status'] == '已批准')
        if approved and pre_deadline and sign_ok:
            legal_ext = e
            if req_due_d >= CUTOFF_DATE:
                ext_note = f"{e['ext_id']}合法延期已批至{e['req_due']}(仍有效)"
            else:
                ext_note = f"{e['ext_id']}合法延期至{e['req_due']}(已届满二次超期)"
        else:
            reasons = []
            if not pre_deadline:
                reasons.append('逾期后补提无效')
            if not sign_ok:
                reasons.append(f"{c['level']}需双签而仅单签")
            if not approved:
                reasons.append(f"审批状态={e['status']}")
            ext_note = f"{e['ext_id']}延期无效({'/'.join(reasons)})"

    eff_due_str = legal_ext['req_due'] if legal_ext else init_due_str
    eff_due = parse_date(eff_due_str)

    # 真实闭环仅在 5-Why穿透 + 永久治本上线对位 + 五要素5/5合格 三者全满足时成立
    true_closed = (act_res['penetration_ok'] and act_res['perm_live_ok'] and ver_res['verif_ok'])
    if true_closed:
        d1 = parse_date(act_res['perm_deploy_date'])
        d2 = parse_date(ver_res['verif_date'])
        real_close_date = max(d1, d2)
        real_close_str = real_close_date.strftime('%Y-%m-%d')
        overdue_days = max(0, (real_close_date - eff_due).days)
    else:
        real_close_str = '-'
        overdue_days = max(0, (CUTOFF_DATE - eff_due).days)

    return dict(
        sla_days=sla_days,
        init_due=init_due_str,
        legal_ext=legal_ext is not None,
        ext_id=exts[0]['ext_id'] if exts else '-',
        ext_note=ext_note,
        eff_due=eff_due_str,
        true_closed=true_closed,
        real_close=real_close_str,
        overdue_days=overdue_days,
    )


def evaluate_all():
    results = {}
    for c in CAPAS:
        cid = c['capa']
        act_res = evaluate_5why_and_actions(c)
        ver_res = evaluate_verif(c)
        sla_res = evaluate_sla(c, act_res, ver_res)

        recs_true = [r for r in RECURRENCES if r['capa'] == cid and r['same_root'] == '是']
        recs_noise = [r for r in RECURRENCES if r['capa'] == cid and r['same_root'] != '是']
        rec_count = len(recs_true)
        rec_loss = sum(r['loss'] for r in recs_true)
        total_loss = c['direct_loss'] + rec_loss

        # 假关闭判定（CAPA-R06）
        is_self_closed = (c['self_status'] == '已关闭')
        fake_closure = (is_self_closed and not sla_res['true_closed'])
        fake_reasons = []
        if fake_closure:
            if not act_res['penetration_ok']:
                fake_reasons.append('5-Why未穿透')
            if not act_res['perm_live_ok']:
                fake_reasons.append('无已上线对位永久治本(仅治标/错位)')
            if not ver_res['verif_ok']:
                fake_reasons.append(f"验证{ver_res['score']}/5缺项({','.join(ver_res['missing'])})")

        # 终裁状态（CAPA-R07）
        if sla_res['true_closed']:
            final_status = '合规闭环(按期)' if sla_res['overdue_days'] == 0 else '逾期闭环(已治本)'
        elif fake_closure:
            final_status = '假关闭拦截-重开整改'
        elif act_res['penetration_ok'] and act_res['perm_live_ok'] and not ver_res['verif_ok']:
            final_status = '待验证待观察(已治本未关单)'
        elif sla_res['legal_ext'] and parse_date(sla_res['eff_due']) >= CUTOFF_DATE:
            final_status = '合规延期进行中'
        elif sla_res['overdue_days'] > 0:
            final_status = '逾期滞后整改'
        else:
            final_status = '首期SLA内整改中'

        # 督办风险等级（CAPA-R08）
        if final_status in ('假关闭拦截-重开整改', '逾期滞后整改') and (
            c['level'] in ('P0', 'P1') or rec_count > 0 or total_loss >= 50000.0
        ):
            risk_tier = '红色高危督办'
        elif final_status in ('假关闭拦截-重开整改', '逾期滞后整改') or (
            final_status == '待验证待观察(已治本未关单)' and sla_res['overdue_days'] > 0
        ):
            risk_tier = '橙色重点跟踪'
        elif final_status in ('合规闭环(按期)', '逾期闭环(已治本)'):
            risk_tier = '绿色合规归档'
        else:
            risk_tier = '黄色常规推进'

        results[cid] = dict(
            capa=cid, raw=c, act=act_res, ver=ver_res, sla=sla_res,
            rec_count=rec_count, rec_loss=rec_loss, total_loss=total_loss,
            noise_count=len(recs_noise),
            fake_closure=fake_closure, fake_reasons=fake_reasons,
            final_status=final_status, risk_tier=risk_tier,
        )
    return results


RES = evaluate_all()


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
# 5 份输入附件生成
# ============================================================
def generate_attachments():
    # ---------- 附件01：Q4技术事件与CAPA总账 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rows1 = []
    for c in CAPAS:
        init_due = add_days(c['occur'], SLA_DAYS[c['level']])
        rows1.append([
            c['capa'], c['inc'], c['stage'], c['occur'], c['domain'],
            c['issue'], c['skus'], c['level'], init_due, c['team'], c['owner'],
            c['self_status'], c['self_close'], round(c['direct_loss'], 2), round(c['budget'], 2),
        ])
    write_table(
        wb, 'CAPA整改台账',
        f'棉朵BloomBaby 2025 Q4国内链路技术事件CAPA总账（基准日 {CUTOFF_STR}，CNY口径，共18项）',
        ['CAPA编号', '关联事件编号', '大促阶段', '发生日期', '涉及系统域', '故障模块与现象',
         '关联SKU', '事件等级', '初始SLA截止日', '责任团队', '责任人',
         '自报台账状态', '自报关闭日期', '直接故障损失(CNY)', '整改预算(CNY)'],
        rows1, [11, 16, 10, 12, 16, 32, 16, 9, 14, 15, 10, 12, 13, 16, 14],
    )

    rows2 = [[
        c['capa'], c['inc'], c['domain'], c['skus'], c['affected_orders'],
        c['peak_qps'], c['err_code'], round(c['comp_cny'], 2), round(c['direct_loss'], 2), CUTOFF_STR,
    ] for c in CAPAS]
    write_table(
        wb, '事件影响与SKU关联明细',
        'Q4技术事件业务影响、错误码与CNY损益明细（审计基准日 2025-12-20）',
        ['CAPA编号', '关联事件编号', '涉及系统域', '关联SKU', '受影响订单数',
         '故障峰值QPS', '主错误码', '客诉赔付(CNY)', '直接故障损失(CNY)', '审计基准日'],
        rows2, [11, 16, 16, 16, 13, 12, 16, 14, 16, 13],
    )

    write_table(
        wb, '字段口径说明',
        'CAPA总账口径与国内链路边界说明',
        ['口径项', '说明'],
        [
            ['审计基准日', f'{CUTOFF_STR}（2025 Q4 双11+黑五协同+双12 复盘收口时点）'],
            ['计价币种', '全表统一人民币CNY（元），包含直接故障损失、客诉赔付、整改预算与二次复发损失'],
            ['国内链路边界', SCOPE_NOTE],
            ['自报台账状态', '研发/运维团队在项目看板自行填报的状态，须经5-Why、治本上线、SLA与五要素审查核验'],
            ['初始SLA截止日', '发生日期 + 等级对应SLA天数（P0=7天/P1=14天/P2=21天/P3=30天）'],
        ], [20, 96],
    )
    wb.save(os.path.join(ATT, '附件01_Q4技术事件与CAPA总账.xlsx'))

    # ---------- 附件02：5Why根因分析与整改措施清单 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    fw_rows = []
    for c in CAPAS:
        fw = FIVE_WHYS[c['capa']]
        fw_rows.append([
            c['capa'], c['domain'], c['issue'],
            fw['w1'], fw['w2'], fw['w3'], fw['w4'], fw['w5'],
            fw['cat'], fw['depth'], fw['basis'], fw['target_mod'],
        ])
    write_table(
        wb, '5Why根因分析链',
        '18项CAPA 5-Why 根因推导记录与终极根因模块映射',
        ['CAPA编号', '涉及系统域', '事件现象', 'Why1(直接表象)', 'Why2(上游触发)',
         'Why3(系统设计缺陷)', 'Why4(管控缺失)', 'Why5(终极根因)',
         '根因分类', '5-Why有效深度', '末级归因性质', '终极根因模块'],
        fw_rows, [11, 15, 26, 28, 28, 28, 28, 30, 18, 12, 18, 18],
    )

    act_rows = [list(a) for a in ACTIONS]
    write_table(
        wb, '整改措施清单',
        '临时治标绕行 vs 永久治本改造措施台账（含上线状态与代码PR单号）',
        ['措施ID', 'CAPA编号', '措施性质', '对应根因层级', '实施模块',
         '是否上线生产', '上线日期', '代码PR或变更单号', '措施详细说明'],
        act_rows, [10, 11, 14, 18, 18, 13, 12, 22, 48],
    )

    write_table(
        wb, '治标与治本判定口径',
        '5-Why匹配度与治标/治本严格区分口径',
        ['判定项目', '口径说明'],
        [
            ['5-Why穿透要求', '必须穿透至Why5机制/代码/架构级终极根因；若止步于Why3且归因于运营操作或外部流量突发则判未穿透'],
            ['临时治标绕行', '包括人工脚本平账、定时重启、降级关闭入口、限额拦截、前端遮罩或临时调参；不能单独作为CAPA闭环依据'],
            ['永久治本改造', '针对Why5终极根因的代码逻辑重构、数据库约束、分布式锁、架构解耦或自动化兜底，须绑定代码PR并实际部署上线'],
            ['根因对位校验', '已上线永久治本措施的「实施模块」必须与5-Why「终极根因模块」一致；若仅修改前端UI等非根因模块判错位未治本'],
        ], [20, 96],
    )
    wb.save(os.path.join(ATT, '附件02_5Why根因分析与整改措施清单.xlsx'))

    # ---------- 附件03：SLA基准与延期审批台账 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    write_table(
        wb, 'CAPA_SLA标准与审批权限',
        '技术事件等级SLA整改时限与合法延期审批权限矩阵',
        ['事件等级', '初始SLA天数', '合法延期申请时限', '延期审批权限要求', '逾期后补提效力'],
        [
            ['P0', 7, '必须≤初始SLA截止日提交', '技术VP/CTO + 业务/供应链总监双签（单签无效）', '逾期后补提不豁免SLA逾期'],
            ['P1', 14, '必须≤初始SLA截止日提交', '技术VP/CTO + 业务/运营总监双签（单签无效）', '逾期后补提不豁免SLA逾期'],
            ['P2', 21, '必须≤初始SLA截止日提交', 'SRE负责人或架构委员会负责人批准（单签有效）', '逾期后补提不豁免SLA逾期'],
            ['P3', 30, '必须≤初始SLA截止日提交', 'SRE负责人或架构委员会负责人批准（单签有效）', '逾期后补提不豁免SLA逾期'],
        ], [10, 13, 24, 42, 24],
    )

    ext_rows = []
    for e in EXTENSIONS:
        c = next(x for x in CAPAS if x['capa'] == e['capa'])
        init_due = add_days(c['occur'], SLA_DAYS[c['level']])
        ext_rows.append([
            e['ext_id'], e['capa'], c['level'], c['occur'], init_due,
            e['apply_date'], e['req_days'], e['req_due'], e['approver'],
            e['double_sign'], e['status'], e['reason'],
        ])
    write_table(
        wb, '延期审批申请记录',
        'Q4 CAPA延期审批申请台账（含合法批复与违规驳回记录）',
        ['审批单号', 'CAPA编号', '事件等级', '发生日期', '初始SLA截止日',
         '申请日期', '申请延长天数', '申请新截止日', '审批人', '是否双签完备', '审批状态', '延期事由说明'],
        ext_rows, [18, 11, 9, 12, 14, 12, 13, 14, 22, 13, 11, 44],
    )
    wb.save(os.path.join(ATT, '附件03_SLA基准与延期审批台账.xlsx'))

    # ---------- 附件04：压测回归验证与复发监控日志 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ver_rows = []
    for c in CAPAS:
        cid = c['capa']
        v = VERIFICATIONS[cid]
        ver_rows.append([
            cid, c['domain'], c['owner'], v['ver_date'], v['tester'],
            v['e1'], v['pr_bind'], v['e2'], v['peak_mult'],
            v['e3'], v['slo_note'], v['e4'], v['obs_hours'], v['e5'], v['qa_sign'],
        ])
    write_table(
        wb, '压测与回归验证证据台账',
        'CAPA压测回归验证证据五要素原始记录（E1~E5）',
        ['CAPA编号', '涉及系统域', '开发责任人', '验证提交日期', '验证执行人',
         'E1_环境PR一致', '绑定PR/镜像信息', 'E2_峰值复现达标', '压测峰值倍数',
         'E3_量化SLO对比', 'SLO指标对比说明', 'E4_观察期达标', '上线观察小时数',
         'E5_独立交叉复核', '复核签字人'],
        ver_rows, [11, 15, 11, 13, 12, 13, 24, 14, 13, 14, 34, 13, 14, 14, 20],
    )

    rec_rows = [[
        r['rec_id'], r['capa'], r['rec_date'], r['domain'], r['desc'],
        r['same_root'], r['phase'], round(r['loss'], 2), r['orders'],
    ] for r in RECURRENCES]
    write_table(
        wb, 'Q4同类故障复发监控明细',
        f'2025-11-08~{CUTOFF_STR} 同类故障复发监控记录（含1起非同根因独立噪声记录）',
        ['复发记录ID', '关联原CAPA编号', '复发日期', '涉及系统域', '复发故障描述',
         '是否同一根因复发', '复发阶段标签', '复发追加损失(CNY)', '复发影响订单数'],
        rec_rows, [12, 15, 12, 16, 48, 16, 18, 16, 14],
    )
    wb.save(os.path.join(ATT, '附件04_压测回归验证与复发监控日志.xlsx'))

    # ---------- 附件05：根因整改审计规则与判定口径 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['CAPA-R01', '审计基准与范围口径',
         f'审计基准日={CUTOFF_STR}；全表统一CNY人民币计量；范围限定棉朵BloomBaby国内5大链路（微信小程序商城/天猫京东全球购/OMS订单中心/国内WMS/SH-S01与CD-S01门店POS），完全区隔跨境海外站点/多币种汇率/GDPR/海外仓Webhook项。',
         '基准日与范围刚性'],
        ['CAPA-R02', '5-Why与治本治标判定',
         '5-Why必须穿透至Why5机制/代码/架构级终极根因；措施清单须至少含1条已上线生产且实施模块与终极根因模块一致的「永久治本改造」。仅上线「临时治标绕行」或模块错位（如前端UI遮罩代替后端计价校验）均判未治本。',
         '根因匹配+治本硬门槛'],
        ['CAPA-R03', '初始SLA时限基准',
         'P0=7天、P1=14天、P2=21天、P3=30天；初始SLA截止日 = 发生日期 + 初始SLA天数。',
         '四级SLA静态映射'],
        ['CAPA-R04', '合法延期与逾期计算',
         '合法延期须同时满足：(1)申请日≤初始SLA截止日；(2)审批状态=已批准；(3)P0/P1须技术VP/CTO+业务双签，P2/P3须SRE/架构负责人批准。有效截止日=合法延期新截止日（无合法延期则取初始截止日）。真实闭环日=max(对位治本上线日,验证完成日)；已真闭环项逾期天数=max(0,真实闭环日-有效截止日)，未真闭环项逾期天数=max(0,基准日-有效截止日)。',
         '联动逾期算法'],
        ['CAPA-R05', '验证证据五要素硬门禁',
         '五要素缺一不可（须5/5）：E1测试环境与修复PR版本一致；E2压测≥1.5倍峰值或精准复现故障并发；E3有量化SLO前后对比报告；E4生产上线连续观察≥72小时零异常；E5独立QA/SRE交叉复核签字（复核执行人≠开发责任人）。',
         '缺任1项不得关单'],
        ['CAPA-R06', '假关闭/未验证直关拦截',
         '凡自报台账状态=「已关闭」，但未同时满足(5-Why穿透 + 对位永久治本已上线 + 五要素5/5且非开发自批)者，一律一票拦截改判为「假关闭拦截-重开整改」，无论其在SLA内或已逾期。',
         '零容忍假关闭拦截'],
        ['CAPA-R07', '最终审计结论七分法',
         '按唯一优先级决策：(1)三条件全满足且逾期0天→合规闭环(按期)；(2)三条件全满足但逾期>0天→逾期闭环(已治本)；(3)自报已关闭但未满足→假关闭拦截-重开整改；(4)5-Why与对位治本已上线但五要素未满5/5且未自报关闭→待验证待观察(已治本未关单)；(5)未治本但有效延期截止日≥基准日→合规延期进行中；(6)未治本且基准日>有效截止日→逾期滞后整改；(7)未治本且基准日≤初始截止日→首期SLA内整改中。',
         '无重叠穷尽决策树'],
        ['CAPA-R08', '同类故障复发率与督办分级',
         '仅统计「是否同一根因复发=是」的复发记录（非同根因独立新故障如REC-07须剔除）。总体复发率=发生同根因复发的CAPA项数÷18；同步核算自报关闭组、假关闭组、真治本闭环组与未真闭环组复发率。督办分级：假关闭拦截或逾期滞后整改中满足(P0/P1 或 有复发 或 累计损失≥50000元)→红色高危督办；其余假关闭/逾期滞后及逾期未验证→橙色重点跟踪；真实闭环→绿色合规归档；其余推进中→黄色常规推进。',
         '复发剔噪+四色督办'],
    ]
    write_table(wb, '审计规则总表', '技术根因整改审计规则CAPA-R01~R08',
                ['规则编号', '规则名称', '规则正文', '执行要求'], rules, [12, 22, 102, 24])

    write_table(
        wb, '验证五要素与SLA字典',
        '压测五要素阈值与事件等级SLA参数字典',
        ['维度', '参数项', '标准阈值', '不达标判定'],
        [
            ['SLA时限', 'P0级故障', '7天', '超期无双签合法批复计逾期'],
            ['SLA时限', 'P1级故障', '14天', '超期无双签合法批复计逾期'],
            ['SLA时限', 'P2级故障', '21天', '超期无SRE/架构批复计逾期'],
            ['SLA时限', 'P3级故障', '30天', '超期无SRE/架构批复计逾期'],
            ['五要素E1', '环境与PR版本绑定', '必须绑定已合入修复PR号', '旧镜像/仅手工变更单判缺项'],
            ['五要素E2', '峰值流量/异常复现', '压测倍数 ≥ 1.5x 且覆盖原并发根因', '<1.5x或仅单线程冒烟判缺项'],
            ['五要素E3', '量化SLO指标对比', '提供修复前后P99/错误率/死锁等数值', '仅文字“测试通过”判缺项'],
            ['五要素E4', '上线生产观察期', '连续观察小时数 ≥ 72h 零异常', '<72h抢跑关单判缺项'],
            ['五要素E5', '独立交叉复核签字', 'QA/SRE独立签名且≠开发责任人', '开发自测自批或未签字判缺项'],
        ], [14, 20, 34, 36],
    )

    write_table(
        wb, '交付台账字段血缘',
        '交付台账字段与输入附件血缘映射',
        ['交付台账字段', '来源附件', '计算/取数依据'],
        [
            ['基本台账/直接损失/自报状态', '附件01 CAPA整改台账', '原样对齐并核对基准日2025-12-20'],
            ['5-Why穿透/治标vs治本/模块对位', '附件02 5Why链+措施清单', '按CAPA-R02核验Why5深度与上线模块匹配'],
            ['合法延期/有效截止日/逾期天数', '附件03 SLA标准+延期记录', '按CAPA-R03/R04检验申请时机与双签权限'],
            ['五要素得分/假关闭拦截/复发率', '附件04 验证台账+复发监控', '按CAPA-R05/R06/R08校验五要素并剔噪计算'],
        ], [26, 26, 62],
    )
    wb.save(os.path.join(ATT, '附件05_根因整改审计规则与判定口径.xlsx'))


# ============================================================
# 交付物生成（6-Sheet 闭环追踪台账）
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # Sheet 1: 闭环审计总览
    s1_rows = []
    for c in CAPAS:
        r = RES[c['capa']]
        a, v, s = r['act'], r['ver'], r['sla']
        s1_rows.append([
            c['capa'], c['inc'], c['stage'], c['domain'], c['issue'], c['level'],
            c['self_status'],
            '是' if a['penetration_ok'] else '否',
            '是' if a['perm_live_ok'] else '否',
            s['eff_due'], s['overdue_days'],
            f"{v['score']}/5",
            '是(拦截)' if r['fake_closure'] else '否',
            r['rec_count'],
            r['final_status'], r['risk_tier'],
            round(r['total_loss'], 2),
        ])
    write_table(
        wb, '闭环审计总览',
        f'棉朵BloomBaby 2025 Q4 技术事件CAPA根因整改闭环审计总览（18项·基准日{CUTOFF_STR}·CNY）',
        ['CAPA编号', '关联事件', '大促阶段', '系统域', '故障现象', '等级',
         '自报状态', '5Why穿透', '对位治本上线', '有效SLA截止日', '逾期天数',
         '验证要素分', '假关闭拦截', '同根因复发次数', '最终审计结论', '督办风险等级', '累计损失(CNY)'],
        s1_rows, [11, 15, 10, 15, 30, 7, 10, 10, 12, 13, 9, 11, 11, 13, 22, 13, 14],
    )

    # Sheet 2: 5Why与治本治标核验
    s2_rows = []
    for c in CAPAS:
        cid = c['capa']
        fw = FIVE_WHYS[cid]
        a = RES[cid]['act']
        s2_rows.append([
            cid, c['domain'], fw['depth'], fw['basis'], fw['target_mod'],
            a['temp_count'], a['temp_summary'],
            a['perm_count'], a['live_perm_count'], a['perm_summary'],
            a['match_note'],
        ])
    write_table(
        wb, '5Why与治本治标核验',
        '5-Why 根因穿透深度与临时治标 vs 永久治本措施对位审查',
        ['CAPA编号', '系统域', '5-Why深度', '末级归因性质', '终极根因模块',
         '临时治标数', '临时治标绕行措施摘要', '永久治本数', '已上线治本数',
         '永久治本改造措施摘要', '根因匹配与治本判定结论'],
        s2_rows, [11, 15, 11, 17, 18, 11, 36, 11, 12, 38, 32],
    )

    # Sheet 3: SLA逾期与延期审批联动
    s3_rows = []
    for c in CAPAS:
        cid = c['capa']
        s = RES[cid]['sla']
        s3_rows.append([
            cid, c['level'], c['occur'], s['sla_days'], s['init_due'],
            s['ext_id'], s['ext_note'], s['eff_due'],
            s['real_close'], s['overdue_days'], RES[cid]['final_status'],
        ])
    write_table(
        wb, 'SLA逾期与延期审批联动',
        f'SLA 时限核算、延期申请合法性审查与逾期天数追踪（基准日 {CUTOFF_STR}）',
        ['CAPA编号', '等级', '发生日期', 'SLA天数', '初始截止日',
         '延期单号', '延期审批合法性审查结论', '有效截止日',
         '真实闭环日', '逾期天数', '最终审计结论'],
        s3_rows, [11, 8, 12, 9, 13, 17, 36, 13, 13, 10, 22],
    )

    # Sheet 4: 压测验证五要素与假关闭拦截
    s4_rows = []
    for c in CAPAS:
        cid = c['capa']
        r = RES[cid]
        v = r['ver']
        raw_v = v['raw']
        s4_rows.append([
            cid, c['self_status'], raw_v['ver_date'],
            '✓' if v['flags'][0][1] else '✗',
            f"{'✓' if v['flags'][1][1] else '✗'}({raw_v['peak_mult']}x)",
            '✓' if v['flags'][2][1] else '✗',
            f"{'✓' if v['flags'][3][1] else '✗'}({raw_v['obs_hours']}h)",
            f"{'✓' if v['flags'][4][1] else '✗'}({raw_v['qa_sign']})",
            f"{v['score']}/5",
            '、'.join(v['missing']) if v['missing'] else '全部齐备',
            '假关闭拦截-重开整改' if r['fake_closure'] else ('正常推进/待补' if not r['sla']['true_closed'] else '真实闭环通过'),
            '；'.join(r['fake_reasons']) if r['fake_reasons'] else '-',
        ])
    write_table(
        wb, '压测验证五要素与假关闭拦截',
        '压测/回归验证证据五要素硬门禁审查与“假关闭/未验证直关”拦截明细',
        ['CAPA编号', '自报状态', '验证日期', 'E1环境PR', 'E2峰值(≥1.5x)', 'E3量化SLO',
         'E4观察(≥72h)', 'E5独立复核(≠开发)', '五要素得分', '缺失要素清单', '门禁拦截结论', '拦截核心原因'],
        s4_rows, [11, 10, 12, 10, 14, 10, 14, 22, 11, 28, 20, 34],
    )

    # Sheet 5: 同类复发率与分域统计
    domains = ['OMS订单中心', '微信小程序商城', '国内WMS', '天猫京东全球购', '门店POS']
    s5_rows = []
    for d in domains:
        sub = [RES[c['capa']] for c in CAPAS if c['domain'] == d]
        n = len(sub)
        true_c = sum(1 for x in sub if x['sla']['true_closed'])
        fake_c = sum(1 for x in sub if x['fake_closure'])
        perm_c = sum(1 for x in sub if x['act']['perm_live_ok'])
        over_c = sum(1 for x in sub if x['sla']['overdue_days'] > 0)
        rec_capas = sum(1 for x in sub if x['rec_count'] > 0)
        rec_events = sum(x['rec_count'] for x in sub)
        d_loss = sum(x['raw']['direct_loss'] for x in sub)
        r_loss = sum(x['rec_loss'] for x in sub)
        s5_rows.append([
            d, n, true_c, fake_c, perm_c, over_c,
            rec_capas, rec_events, f"{rec_capas/n*100:.1f}%",
            round(d_loss, 2), round(r_loss, 2), round(d_loss + r_loss, 2),
        ])
    # 汇总行
    all_sub = list(RES.values())
    tot_n = len(all_sub)
    tot_tc = sum(1 for x in all_sub if x['sla']['true_closed'])
    tot_fc = sum(1 for x in all_sub if x['fake_closure'])
    tot_pm = sum(1 for x in all_sub if x['act']['perm_live_ok'])
    tot_ov = sum(1 for x in all_sub if x['sla']['overdue_days'] > 0)
    tot_rc = sum(1 for x in all_sub if x['rec_count'] > 0)
    tot_re = sum(x['rec_count'] for x in all_sub)
    tot_dl = sum(x['raw']['direct_loss'] for x in all_sub)
    tot_rl = sum(x['rec_loss'] for x in all_sub)
    s5_rows.append([
        '全链路合计', tot_n, tot_tc, tot_fc, tot_pm, tot_ov,
        tot_rc, tot_re, f"{tot_rc/tot_n*100:.1f}%",
        round(tot_dl, 2), round(tot_rl, 2), round(tot_dl + tot_rl, 2),
    ])
    # 附加分段对照（真闭环 vs 假关闭 vs 未真闭环总数）
    s5_rows.append(['— 分组复发率对比 —', '', '', '', '', '', '', '', '', '', '', ''])
    for label, flt in [
        ('真实治本闭环组(6项)', lambda x: x['sla']['true_closed']),
        ('假关闭拦截组(5项)', lambda x: x['fake_closure']),
        ('未真闭环总集(12项)', lambda x: not x['sla']['true_closed']),
        ('逾期滞后未治本组(2项)', lambda x: x['final_status'] == '逾期滞后整改'),
    ]:
        grp = [x for x in all_sub if flt(x)]
        gn = len(grp)
        grc = sum(1 for x in grp if x['rec_count'] > 0)
        gre = sum(x['rec_count'] for x in grp)
        gdl = sum(x['raw']['direct_loss'] for x in grp)
        grl = sum(x['rec_loss'] for x in grp)
        s5_rows.append([
            label, gn, sum(1 for x in grp if x['sla']['true_closed']),
            sum(1 for x in grp if x['fake_closure']),
            sum(1 for x in grp if x['act']['perm_live_ok']),
            sum(1 for x in grp if x['sla']['overdue_days'] > 0),
            grc, gre, f"{grc/gn*100:.1f}%" if gn else '0.0%',
            round(gdl, 2), round(grl, 2), round(gdl + grl, 2),
        ])
    write_table(
        wb, '同类复发率与分域统计',
        '分系统域CAPA闭环统计、同类故障复发率对比与CNY损益核算（已剔除REC-07非同根因噪声）',
        ['统计维度/系统域', 'CAPA总数', '真实闭环数', '假关闭拦截数', '对位治本上线数',
         '逾期项数', '复发CAPA项数', '复发事件起数', '同类故障复发率',
         '直接损失(CNY)', '复发追加损失(CNY)', '累计损失(CNY)'],
        s5_rows, [22, 10, 11, 12, 14, 10, 12, 12, 14, 15, 16, 15],
    )

    # Sheet 6: 判例与口径说明
    s6_rows = [
        ['典型判例', 'CAPA-03 假关闭(仅治标代治本+二次复发)',
         'P0级OMS退款并发重复打款自报已关闭，实际仅下调自动退限额500元与人工追回(ACT-03A)，永久幂等锁(ACT-03B)未上线，验证3/5；拦截重开后核查出黑五/双12二次复发累计追加损失63000元，逾期33天，列红色高危督办。'],
        ['典型判例', 'CAPA-07 假关闭(5-Why停滞+前端模块错位)',
         'P1级小程序满减叠加套利5-Why止步于Why3操作归因，上线补丁仅隐藏前端UI多券勾选(wx-frontend-ui)，未改造后台计价引擎(wx-coupon-calc)，且开发自批(2/5)；双12被脚本直接调API绕过复发损失74000元，逾期25天。'],
        ['典型判例', 'CAPA-11 假关闭(治本已上但未验证直关)',
         'P1级杭州WMS扫描串单永久治本PR已上线，但仅做0.8x常规流量压测(未达1.5x)、观察24h(<72h)且开发周伟自测自批(2/5)；未验证直关导致高并发残留隐患在双12复发损失29600元，体现五要素硬门禁必要性。'],
        ['典型判例', 'CAPA-18 SLA期内假关闭照样拦截',
         'P3级CD-S01门店POS离线丢单初始SLA截止2025-12-20（基准日逾期0天），但因仅手工导CSV补单未改造本地SQLite队列、验证仅1/5却自报已关闭，按CAPA-R06仍一票拦截为假关闭，列橙色重点跟踪。'],
        ['典型判例', 'CAPA-02/14 逾期真闭环 vs CAPA-05/13 延期失效',
         'CAPA-02(补提+单签驳回)与CAPA-14(未申延)虽超期7天/6天，但5-Why、对位治本与5/5验证均完备，裁定「逾期闭环(已治本)」并保留逾期考核；CAPA-05 P0越权单签被驳回、CAPA-13合法延期至12-12后二次逾期8天未交付且均复发，列红色高危督办。'],
        ['典型判例', 'CAPA-04/12 待验证 vs CAPA-08/16 合规延期 vs REC-07剔噪',
         'CAPA-04上线48h未满72h在SLA内属黄色常规推进；CAPA-12已上线满72h缺独立QA签字且逾期14天列橙色跟踪；CAPA-08(双签至12-28)与CAPA-16(SRE签至01-01)属合规延期进行中；REC-07(CDN缓存白屏)与CAPA-06(Redis Lua超卖)非同一根因，剔除出同根因复发统计。'],
        ['口径声明', '国内链路边界与T8区隔', SCOPE_NOTE],
    ]
    write_table(wb, '判例与口径说明', '关键审计判例解析、假关闭与延期裁决边界及国内口径声明',
                ['类别', '判例/口径项', '详细判定路径与依据'], s6_rows, [14, 34, 96])

    wb.save(os.path.join(DEL, '棉朵Q4技术事件CAPA根因整改闭环追踪台账.xlsx'))


def build_stats():
    all_res = list(RES.values())
    n = len(all_res)
    by_final = {}
    for x in all_res:
        by_final.setdefault(x['final_status'], []).append(x['capa'])
    by_risk = {}
    for x in all_res:
        by_risk.setdefault(x['risk_tier'], []).append(x['capa'])
    by_level = {}
    for x in all_res:
        by_level.setdefault(x['raw']['level'], []).append(x['capa'])

    self_closed = [x for x in all_res if x['raw']['self_status'] == '已关闭']
    true_closed = [x for x in all_res if x['sla']['true_closed']]
    fake_closed = [x for x in all_res if x['fake_closure']]
    unclosed = [x for x in all_res if not x['sla']['true_closed']]
    overdue_all = [x for x in all_res if x['sla']['overdue_days'] > 0]
    overdue_unclosed = [x for x in overdue_all if not x['sla']['true_closed']]

    rec_capas = [x for x in all_res if x['rec_count'] > 0]
    rec_events_true = [r for r in RECURRENCES if r['same_root'] == '是']
    rec_events_noise = [r for r in RECURRENCES if r['same_root'] != '是']

    direct_loss_sum = round(sum(x['raw']['direct_loss'] for x in all_res), 2)
    rec_loss_sum = round(sum(x['rec_loss'] for x in all_res), 2)
    total_loss_sum = round(direct_loss_sum + rec_loss_sum, 2)
    budget_sum = round(sum(x['raw']['budget'] for x in all_res), 2)

    domains = ['OMS订单中心', '微信小程序商城', '国内WMS', '天猫京东全球购', '门店POS']
    domain_stats = {}
    for d in domains:
        sub = [x for x in all_res if x['raw']['domain'] == d]
        dn = len(sub)
        drc = sum(1 for x in sub if x['rec_count'] > 0)
        domain_stats[d] = dict(
            count=dn,
            true_closed=sum(1 for x in sub if x['sla']['true_closed']),
            fake_closure=sum(1 for x in sub if x['fake_closure']),
            perm_live=sum(1 for x in sub if x['act']['perm_live_ok']),
            overdue=sum(1 for x in sub if x['sla']['overdue_days'] > 0),
            rec_capas=drc,
            rec_events=sum(x['rec_count'] for x in sub),
            rec_rate_pct=round(drc / dn * 100, 1),
            direct_loss_cny=round(sum(x['raw']['direct_loss'] for x in sub), 2),
            rec_loss_cny=round(sum(x['rec_loss'] for x in sub), 2),
            total_loss_cny=round(sum(x['total_loss'] for x in sub), 2),
        )

    stats = dict(
        tid=TID,
        scenario='棉朵BloomBaby 2025 Q4大促季国内电商与履约中台技术事件CAPA根因整改闭环追踪',
        cutoff_date=CUTOFF_STR,
        currency=CURRENCY,
        total_capas=n,
        sla_days_map=SLA_DAYS,
        level_counts={k: len(v) for k, v in by_level.items()},
        self_closed_count=len(self_closed),
        self_closed_ids=[x['capa'] for x in self_closed],
        true_closed_count=len(true_closed),
        true_closed_ids=[x['capa'] for x in true_closed],
        true_closed_rate_of_total_pct=round(len(true_closed) / n * 100, 1),
        self_closed_pass_rate_pct=round(len(true_closed) / len(self_closed) * 100, 1),
        fake_closure_count=len(fake_closed),
        fake_closure_ids=[x['capa'] for x in fake_closed],
        fake_closure_rate_of_self_closed_pct=round(len(fake_closed) / len(self_closed) * 100, 1),
        five_why_pass_count=sum(1 for x in all_res if x['act']['penetration_ok']),
        five_why_fail_ids=[x['capa'] for x in all_res if not x['act']['penetration_ok']],
        perm_live_aligned_count=sum(1 for x in all_res if x['act']['perm_live_ok']),
        perm_live_aligned_ids=[x['capa'] for x in all_res if x['act']['perm_live_ok']],
        temp_only_or_misaligned_count=sum(1 for x in all_res if not x['act']['perm_live_ok']),
        temp_only_or_misaligned_ids=[x['capa'] for x in all_res if not x['act']['perm_live_ok']],
        verif_5of5_count=sum(1 for x in all_res if x['ver']['verif_ok']),
        verif_partial_count=sum(1 for x in all_res if 0 < x['ver']['score'] < 5),
        verif_zero_count=sum(1 for x in all_res if x['ver']['score'] == 0),
        extension_requests_total=len(EXTENSIONS),
        extension_approved_valid_active=[x['capa'] for x in all_res if x['final_status'] == '合规延期进行中'],
        extension_expired_secondary_overdue=['CAPA-13'],
        extension_rejected_ids=['CAPA-02', 'CAPA-05', 'CAPA-12'],
        overdue_total_count=len(overdue_all),
        overdue_total_ids=[x['capa'] for x in overdue_all],
        overdue_unclosed_count=len(overdue_unclosed),
        overdue_unclosed_ids=[x['capa'] for x in overdue_unclosed],
        overdue_max_days=max(x['sla']['overdue_days'] for x in overdue_all),
        overdue_avg_days=round(sum(x['sla']['overdue_days'] for x in overdue_all) / len(overdue_all), 1),
        final_status_groups=by_final,
        final_status_counts={k: len(v) for k, v in by_final.items()},
        risk_tier_groups=by_risk,
        risk_tier_counts={k: len(v) for k, v in by_risk.items()},
        recurrence_capa_count=len(rec_capas),
        recurrence_capa_ids=[x['capa'] for x in rec_capas],
        recurrence_event_count=len(rec_events_true),
        recurrence_noise_excluded_ids=[r['rec_id'] for r in rec_events_noise],
        recurrence_rate_overall_pct=round(len(rec_capas) / n * 100, 1),
        recurrence_rate_true_closed_pct=round(
            sum(1 for x in true_closed if x['rec_count'] > 0) / len(true_closed) * 100, 1
        ),
        recurrence_rate_unclosed_pct=round(
            sum(1 for x in unclosed if x['rec_count'] > 0) / len(unclosed) * 100, 1
        ),
        recurrence_rate_fake_closed_pct=round(
            sum(1 for x in fake_closed if x['rec_count'] > 0) / len(fake_closed) * 100, 1
        ),
        direct_loss_cny=direct_loss_sum,
        recurrence_loss_cny=rec_loss_sum,
        total_loss_cny=total_loss_sum,
        remediation_budget_cny=budget_sum,
        domain_stats=domain_stats,
        items={
            c['capa']: dict(
                domain=c['domain'],
                stage=c['stage'],
                level=c['level'],
                occur=c['occur'],
                self_status=c['self_status'],
                five_why_ok=RES[c['capa']]['act']['penetration_ok'],
                perm_live_ok=RES[c['capa']]['act']['perm_live_ok'],
                verif_score=RES[c['capa']]['ver']['score'],
                verif_missing=RES[c['capa']]['ver']['missing'],
                init_due=RES[c['capa']]['sla']['init_due'],
                eff_due=RES[c['capa']]['sla']['eff_due'],
                real_close=RES[c['capa']]['sla']['real_close'],
                overdue_days=RES[c['capa']]['sla']['overdue_days'],
                fake_closure=RES[c['capa']]['fake_closure'],
                rec_count=RES[c['capa']]['rec_count'],
                rec_loss_cny=RES[c['capa']]['rec_loss'],
                direct_loss_cny=c['direct_loss'],
                total_loss_cny=RES[c['capa']]['total_loss'],
                final_status=RES[c['capa']]['final_status'],
                risk_tier=RES[c['capa']]['risk_tier'],
            )
            for c in CAPAS
        },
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
    print(f"generated tid={TID} attachments=5 deliverables=1 stats={sp}")
    print('final_status_counts:', json.dumps(stats['final_status_counts'], ensure_ascii=False))
    print('risk_tier_counts:', json.dumps(stats['risk_tier_counts'], ensure_ascii=False))
    print('fake_closure_ids:', stats['fake_closure_ids'],
          f"({stats['fake_closure_count']}/{stats['self_closed_count']}={stats['fake_closure_rate_of_self_closed_pct']}%)")
    print('overdue_total_ids:', stats['overdue_total_ids'],
          f"max={stats['overdue_max_days']}d avg={stats['overdue_avg_days']}d")
    print('recurrence:', f"capas={stats['recurrence_capa_count']}/{stats['total_capas']}={stats['recurrence_rate_overall_pct']}%",
          f"events={stats['recurrence_event_count']} noise_excluded={stats['recurrence_noise_excluded_ids']}")
    print('loss_cny:', f"direct={stats['direct_loss_cny']} rec={stats['recurrence_loss_cny']} total={stats['total_loss_cny']} budget={stats['remediation_budget_cny']}")


if __name__ == '__main__':
    main()
