#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037456608186175 发布转化优化方案（P2 meta_hit=false）
# 场景：棉朵BloomBaby独立站首页楼层重排H2.0灰度发布；关键数字均由程序重算并断言勾稽。
import json
import os
import sys
from collections import OrderedDict

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all, TITLE_FONT  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

BRAND = '棉朵BloomBaby'
PAGE = '独立站首页'
RELEASE_NO = 'RL-HOME-20251117'
AOV = 268.0
BLACK_FRIDAY = '2025-11-28'

# ============ 流量基线 ============
BASELINE_UV = 48000                 # 首页日均UV（2025-11-01~11-13去除大促峰值后的实测均值）
EXCLUDE_RATE = 0.075                # 员工/风控观察/监测机器人/固定链路排除
ELIGIBLE_UV = int(BASELINE_UV * (1 - EXCLUDE_RATE))
PV_PER_UV = 2.4
ELIGIBLE_PV = int(ELIGIBLE_UV * PV_PER_UV)
DEVICE_SPLIT = [
    ('手机浏览器H5', 0.54),
    ('微信小程序', 0.21),
    ('PC Web', 0.19),
    ('Pad/平板', 0.06),
]
CHANNEL_SPLIT = [
    ('直接访问/收藏', 0.31),
    ('CRM与推送召回', 0.18),
    ('付费社媒广告', 0.24),
    ('自然搜索', 0.15),
    ('线下门店/包裹卡二维码', 0.12),
]
assert abs(sum(x[1] for x in DEVICE_SPLIT) - 1.0) < 1e-9
assert abs(sum(x[1] for x in CHANNEL_SPLIT) - 1.0) < 1e-9
MOBILE_SHARE = sum(x[1] for x in DEVICE_SPLIT if x[0] != 'PC Web')
LOGGED_IN_SHARE = 0.46
ANON_DEVICE_COVERAGE = 0.992
CROSS_END_CONSISTENCY_TARGET = 0.97
SAME_ENTRY_CONSISTENCY_TARGET = 1.00

# ============ 版本树与范围 ============
VERSIONS = [
    ('H1.8', '现行线上稳定版', '2025-10-14上线', '对照组/回滚基线', '灰度期非目标流量保持H1.8'),
    ('H2.0', '首页楼层重排候选版', '2025-11-14冻结', '本次灰度发布对象', 'S1 5%→S2 20%→S3 50%→S4 100%'),
    ('H2.1', '个性化推荐权重优化预留版', '未冻结', '不进本次发布范围', '黑五后另行评审'),
]
VERSION_DIFF = [
    ('楼层顺序', '交易型楼层整体上移：品类导航/补货专区/会员券入口/个性化推荐位于内容种草之前', '缩短购买路径'),
    ('内容楼层', '育儿内容种草由第2位下移至第6位，保留编辑精选3卡', '减少首屏信息干扰'),
    ('功能边界', '不改价格、券规则、结算、支付与推荐模型权重', '隔离发布风险'),
    ('分流埋点', '新增release_id、bucket_id、floor_position、assignment_key全程透传', '支撑灰度归因'),
    ('回滚设计', '配置中心预置H1.8楼层顺序快照与CDN缓存刷新脚本', '支撑快速回退'),
]

# ============ 楼层重排矩阵 ============
# (楼层ID, 名称, H1.8位次, H2.0位次, 移动, 核心指标, H1.8基线, H2.0目标/护栏, 移动端约束)
FLOORS = [
    ('F01', '首屏焦点Banner', 1, 1, '0', '首屏Banner点击率', 0.086, 0.088,
     '移动端首屏≤1.2屏、单屏一个主CTA、LCP元素优先加载'),
    ('F02', '育儿内容种草', 2, 6, '下移4位', '内容卡点击率', 0.059, 0.048,
     '下移后保留编辑精选3卡、内容图懒加载、不抢占首屏'),
    ('F03', '品类导航宫格', 3, 2, '上移1位', '类目点击率', 0.182, 0.215,
     '纸尿裤/奶粉/辅食/洗护/玩具/出行6类目两行排列、图标≥64px、类目名≤6字'),
    ('F04', '奶粉纸尿裤补货专区', 4, 3, '上移1位', '补货卡点击率', 0.068, 0.086,
     '库存状态≤60s刷新、缺货SKU自动替换、价格与详情页一致'),
    ('F05', '会员权益与券入口', 5, 4, '上移1位', '券入口点击率', 0.042, 0.050,
     '券面值与门槛外露、每UV每日≤2次曝光、领取状态实时同步'),
    ('F06', '个性化推荐', 6, 5, '上移1位', '推荐位CTR', 0.075, 0.082,
     '推荐接口P95≤800ms、超时降级畅销榜、每屏≤4张商品卡'),
    ('F07', '新品与品牌馆', 7, 7, '0', '品牌馆跳转率', 0.036, 0.037,
     '品牌logo统一尺寸、最多2屏、跳转页带返回首页锚点'),
    ('F08', '服务保障楼层', 8, 8, '0', '服务卡曝光率', 0.820, 0.860,
     '正品保障/运费险/物流时效图标化、移动端吸底可达'),
]
GLOBAL_MOBILE = '图片WebP+懒加载、首屏体积≤1.6MB、核心字号≥11pt、触控热区≥44px、首屏交易型入口在Y≤900px内可见'

# ============ 漏斗与效果预期 ============
FUNNEL_H18 = [0.324, 0.210, 0.420, 0.915]   # 首页UV→商品点击→加购→提交订单→支付成功
FUNNEL_H20 = [0.350, 0.225, 0.430, 0.920]
FUNNEL_STAGES = ['首页UV→商品点击', '商品点击→加购', '加购→提交订单', '提交订单→支付成功']


def e2e(rates):
    out = 1.0
    for r in rates:
        out *= r
    return out


E2E_H18 = e2e(FUNNEL_H18)
E2E_H20 = e2e(FUNNEL_H20)
ORDERS_H18 = ELIGIBLE_UV * E2E_H18
ORDERS_H20 = ELIGIBLE_UV * E2E_H20
ORDER_UPLIFT = ORDERS_H20 - ORDERS_H18
GMV_UPLIFT = ORDER_UPLIFT * AOV
RELATIVE_UPLIFT = (E2E_H20 - E2E_H18) / E2E_H18
BOUNCE_BASELINE = 0.418
BOUNCE_TARGET = 0.395
LCP_BASELINE = 2.1
LCP_TARGET = 1.9

# ============ 灰度放量阶梯 ============
# (阶段, 时间窗, 展示比例, 天数, 最短观察期, 进入/退出条件, 数值比例)
STAGES = [
    ('S0', '2025-11-15~11-16', '白名单260账号+预发环境', 2, '48h', '配置冻结后预发验证；线上0流量', 0.0),
    ('S1', '2025-11-17 10:00→11-20 10:00', '5%', 3, '72h', 'CP全过且无告警线连续2窗触发才扩量', 0.05),
    ('S2', '2025-11-20 10:00→11-22 10:00', '20%', 2, '48h', '完成48h观察；业务/体验/技术护栏全绿', 0.20),
    ('S3', '2025-11-22 10:00→11-25 10:00', '50%', 3, '72h', '完成72h观察；分流一致率与埋点达标', 0.50),
    ('S4', '2025-11-25 10:00起', '100%', None, '全量后持续观察至黑五', '黑五前全量；此后冻结非修复类变更', 1.00),
]
STAGE_ROWS = []
cum_uv = cum_pv = 0
weighted_days = 0.0
for sid, window, ratio_text, days, observe, gate, ratio in STAGES:
    if ratio == 0.0:
        STAGE_ROWS.append(OrderedDict([('stage', sid), ('window', window), ('ratio_text', ratio_text),
                                       ('ratio', ratio), ('days', days), ('observe', observe),
                                       ('daily_uv', 0), ('daily_pv', 0), ('cum_uv', 0), ('cum_pv', 0),
                                       ('gate', gate)]))
        continue
    d_uv = int(ELIGIBLE_UV * ratio)
    d_pv = int(d_uv * PV_PER_UV)
    if days is not None:
        cum_uv += d_uv * days
        cum_pv += d_pv * days
        weighted_days += ratio * days
        stage_cum_uv, stage_cum_pv = cum_uv, cum_pv
    else:
        stage_cum_uv, stage_cum_pv = None, None
    STAGE_ROWS.append(OrderedDict([('stage', sid), ('window', window), ('ratio_text', ratio_text),
                                   ('ratio', ratio), ('days', days), ('observe', observe),
                                   ('daily_uv', d_uv), ('daily_pv', d_pv),
                                   ('cum_uv', stage_cum_uv), ('cum_pv', stage_cum_pv),
                                   ('gate', gate)]))
GRAY_UV = cum_uv
GRAY_PV = cum_pv
EXPOSURE_DAYS = GRAY_UV / ELIGIBLE_UV
GRAY_ORDERS_UPLIFT = GRAY_UV * (E2E_H20 - E2E_H18)
GRAY_GMV_UPLIFT = GRAY_ORDERS_UPLIFT * AOV

# ============ 分流一致性 ============
ASSIGNMENT_RULES = [
    ('分流失效对象', '员工账号、风控观察名单、监测机器人、固定链路巡检流量', f'排除率{EXCLUDE_RATE * 100:.1f}%'),
    ('分流键', '登录用户=user_id；匿名用户=device_id；release_id=RL-HOME-20251117', '用户与设备双通道覆盖'),
    ('哈希规则', 'bucket=murmur3(assignment_key+release_id) mod 100；S1=00~04，S2=00~19，S3=00~49，S4=00~99', '嵌套桶扩量，不重新洗牌'),
    ('一致性保障', '同一assignment_key在发布期内不重分配；扩量只增加新区间，不移动既有用户', f'同一用户连续进入一致性目标{SAME_ENTRY_CONSISTENCY_TARGET * 100:.0f}%'),
    ('跨端一致', '登录用户在手机H5/小程序/PC/Pad使用同一user_id分桶；匿名用户不承诺跨端一致', f'登录用户跨端一致率目标≥{CROSS_END_CONSISTENCY_TARGET * 100:.0f}%'),
    ('异常兜底', '分流键缺失、配置读取失败或bucket冲突时返回H1.8', '宁缺毋滥，不把异常用户放入H2.0'),
    ('埋点透传', 'release_id、bucket_id、assignment_key、floor_position在曝光/点击/加购/订单/支付事件全程携带', '归因链路闭环'),
]

# ============ 护栏指标 ============
CTR_WARN = 0.310
CTR_ROLLBACK = FUNNEL_H18[0] * 0.90
E2E_WARN = E2E_H18 * 0.90
E2E_ROLLBACK = E2E_H18 * 0.80
# (KPI, 类型, 口径, H1.8基线, 采集粒度, 告警线, 回滚线, 动作)
KPIS = [
    ('首页CTR', '业务护栏', '首页UV→任一商品点击（去重UV）', f'{FUNNEL_H18[0] * 100:.1f}%', '2h', f'<{CTR_WARN * 100:.1f}%连续2窗', f'<{CTR_ROLLBACK * 100:.2f}%（基线×90%）连续4窗', '冻结扩量/回滚评估'),
    ('E2E支付转化率', '业务护栏', '首页UV→支付成功订单', f'{E2E_H18 * 100:.2f}%', '2h', f'<{E2E_WARN * 100:.2f}%（基线×90%）连续2窗', f'<{E2E_ROLLBACK * 100:.2f}%（基线×80%）连续4窗', '冻结扩量/回滚评估'),
    ('首页跳出率', '体验护栏', '首页仅1个页面且无有效交互/首页会话', f'{BOUNCE_BASELINE * 100:.1f}%', '1h', '>44.8%（+3.0pp）持续1h', '>47.8%（+6.0pp）持续2h', '冻结扩量/回滚评估'),
    ('首屏LCP P75', '体验护栏', '移动端首页最大内容绘制P75', f'{LCP_BASELINE:.1f}s', '15min', '>2.8s持续1h', '>3.6s持续2h', '冻结扩量/回滚评估'),
    ('核心接口成功率', '技术护栏', '楼层配置/商品/库存/券/推荐5接口', '99.68%', '5min', '<99.30%', '<98.00%持续15min', '冻结扩量/立即回滚'),
    ('JS错误率', '技术护栏', 'window.onerror+unhandledrejection/会话', '0.09%', '5min', '>0.30%', '>0.70%持续30min', '冻结扩量/回滚评估'),
    ('支付成功率', '交易护栏', '提交订单→支付成功', f'{FUNNEL_H18[3] * 100:.1f}%', '15min', '<89.5%', '<85.0%持续30min', '冻结扩量/立即回滚'),
    ('分流一致率', '实验护栏', '同assignment_key连续进入命中同一版本比例', '100%', '15min', '<99.5%', '<98.0%持续15min或跨端一致<95%', '冻结扩量/回滚评估'),
]
ROLLBACK_RULES = [
    ('回滚目标', 'H1.8现行线上稳定版（2025-10-14楼层顺序快照）', '配置中心将H2.0流量置0，H1.8置100%，CDN边缘缓存刷新'),
    ('一级触发（立即回滚）', '核心接口成功率<98%持续15min；支付成功率<85%持续30min；确认价格/库存/券资损；分流一致率<98%持续15min', '值班前端+数据双确认→发布负责人拍板→立即执行'),
    ('二级触发（冻结扩量+30min评估）', '首页CTR<31.0%连续2窗；E2E<2.35%连续2窗；跳出率>44.8%持续1h；LCP>2.8s持续1h；JS错误率>0.30%', '冻结当前比例，30min内判断是否升级一级'),
    ('生效SLA', '回滚配置生效≤8min；全量验证≤30min', '分流规则即时生效，CDN边缘TTL≤5min'),
    ('验证口径', '接口成功率/JS错误率/LCP回H1.8基线±10%；支付成功率≥90%；观察30min出验证报告', '验证失败则保持H1.8并进入事故复盘'),
]
ROLLBACK_CHAIN = [
    ('T+0min', '自动告警', '数据看板触发告警并推送值班群', '数据值班'),
    ('T+5min内', '冻结扩量', '配置中心锁定当前比例，禁止继续扩量', '前端值班'),
    ('T+10min内', '双确认', '数据值班复核指标，前端值班复核配置与错误日志', '数据+前端'),
    ('T+15min内', '回滚决策', '发布负责人确认一级触发并拍板', '首页运营负责人'),
    ('T+18min内', '执行回切', 'H2.0流量置0，H1.8置100%，刷新CDN缓存', '配置中心值班'),
    ('T+30min内', '全量验证', '抽查8条E2E链路，核对护栏指标回基线', 'QA+数据'),
    ('T+2h内', '影响面通报', '输出影响UV、订单、客诉与根因初判', '发布负责人'),
]

# ============ 验收 / 异常 / 组织 ============
CPS = [
    ('CP-01', '版本配置一致性', 'H2.0楼层顺序与审批稿一致率100%；H2.1推荐权重配置未进入发布包；配置diff仅含楼层顺序/埋点字段', 'S0~S4每阶段进入前'),
    ('CP-02', '分流准确性', '实际命中率=目标比例±0.5pp；同一assignment_key连续10次进入一致率100%；登录用户跨端一致率≥97%', 'S1起每阶段进入前+扩量后1h复核'),
    ('CP-03', '埋点完整性', 'floor_impression/floor_click/product_click/add_cart/submit_order/pay_success上报成功率≥99.5%；release_id/bucket_id携带率100%', 'S0~S4每阶段进入前'),
    ('CP-04', '性能门槛', '移动端LCP P75≤2.2s；首屏体积≤1.6MB；WebP覆盖≥95%；弱网3G可交互≤4s', 'S0~S4每阶段进入前'),
    ('CP-05', '内容与商品一致性', '抽查≥60个楼层商品卡：跳转可用率100%；卡片价=详情页价一致率100%；缺货卡替换准确率100%', 'S0~S4每阶段进入前'),
    ('CP-06', '回滚演练', 'H1.8快照预置；一键回切脚本演练通过；演练记录≤7天内；生效≤8min', 'S0~S4每阶段进入前'),
]
E2ES = [
    ('E2E-01', '首页入口→首屏渲染', '移动端首屏LCP P75≤2.2s、无白屏、release_id正确', '入口可用性'),
    ('E2E-02', '首页→品类宫格→纸尿裤类目→商详', '≤3跳无404/白屏；类目参数与floor_position正确', '交易型楼层链路'),
    ('E2E-03', '补货专区→商详→加购→结算', '商品卡价格=详情页价；加购成功；金额误差=0', '补货链路完整'),
    ('E2E-04', '会员券入口→领券→结算抵扣', '券领取状态一致；券抵扣=规则面值；不重复发券', '券链路一致'),
    ('E2E-05', '个性化推荐→商详→返回首页', '推荐接口正常；返回后楼层位置与版本保持；无重复曝光计数', '推荐链路稳定'),
    ('E2E-06', '登录用户跨端访问', '同一user_id在手机H5/小程序/PC/Pad命中同版本，跨端一致率≥97%', '跨端一致性'),
    ('E2E-07', '扩量前后老用户复访', 'S1命中用户进入S2/S3后仍在H2.0；未命中用户不因扩量跳变到错误版本', '分桶稳定性'),
    ('E2E-08', '回滚后复访', '回切后10次抽样均命中H1.8；楼层顺序回到基线；无缓存残留', '回滚有效性'),
]
EXS = [
    ('EX-01', '配置中心推送失败', '命中率偏差>0.5pp即告警；自动冻结当前比例；异常用户回H1.8', '分流熔断'),
    ('EX-02', '推荐接口超时800ms', '自动重试1次；仍失败降级畅销榜；不阻塞首屏渲染', '推荐降级'),
    ('EX-03', '图片CDN返回503', '占位图降级；LCP劣化≤0.5s；告警通知视觉与基础设施', '素材降级'),
    ('EX-04', '埋点延迟>15min', '停止扩量决策；用实时技术护栏兜底；恢复后补校验再评估', '观测降级'),
    ('EX-05', '库存接口返回0或超时', '补货卡切换替代SKU；无负库存；恢复后≤60s回切', '库存降级'),
    ('EX-06', '支付网关5xx', '订单保留待支付30min可重试；不重复扣款；触发交易护栏评估', '支付降级'),
]
EVENTS = [
    ('home_page_view', '首页浏览', 'release_id/bucket_id/assignment_key/device_type/channel', '页面加载完成'),
    ('floor_impression', '楼层曝光', 'floor_id/floor_position/release_id/bucket_id', '楼层可视≥50%且≥1s'),
    ('floor_click', '楼层点击', 'floor_id/floor_position/target_type/target_id', '点击楼层卡片或入口'),
    ('product_click', '商品点击', 'sku_id/floor_id/floor_position/release_id', '进入商品详情页'),
    ('add_cart', '加购', 'sku_id/quantity/price/floor_id/release_id', '加购成功'),
    ('submit_order', '提交订单', 'order_id/order_amount/coupon_id/release_id', '订单提交成功'),
    ('pay_success', '支付成功', 'order_id/pay_amount/pay_channel/release_id', '支付回调成功'),
]
MILESTONES = [
    ('2025-11-14 18:00', 'H2.0配置冻结', '楼层顺序、素材、埋点、分流配置冻结；H2.1不进发布包'),
    ('2025-11-15~11-16', 'S0预发验证', '白名单260账号；CP-01~06首轮；回滚演练'),
    ('2025-11-17 10:00', 'S1 5%上线', '观察72h；数据日报+值班值守'),
    ('2025-11-20 10:00', 'S2 20%扩量', '观察48h；复核分流一致与性能'),
    ('2025-11-22 10:00', 'S3 50%扩量', '观察72h；黑五前最后一次扩量决策'),
    ('2025-11-25 10:00', 'S4 100%全量', '全量验证；进入黑五冻结期'),
    ('2025-11-26~11-27', '黑五前值守演练', '回滚链路复演；客服话术与应急群确认'),
    ('2025-11-28~12-02', '黑五观察', '只做监控与应急，不做非修复类变更'),
    ('2025-12-03', '整体复盘', 'H2.0效果vs预期；沉淀H2.1输入'),
]
DEPENDENCIES = [
    ('首页运营', '发布负责人', 'A', '发布决策/扩量批准/回滚拍板', '2025-11-14 18:00前签发发布单'),
    ('产品', '首页产品经理', 'R', '楼层重排方案、指标目标、验收口径', '2025-11-14 12:00前冻结需求'),
    ('前端', 'Web/小程序前端组', 'R', '楼层布局、分流读取、降级逻辑、性能优化', '2025-11-14 18:00前代码冻结'),
    ('后端/配置中心', '交易与配置后端组', 'R', '楼层配置快照、bucket服务、回切接口', '2025-11-15 12:00前预置H1.8快照'),
    ('数据', '增长数据组', 'R', '埋点校验、实时护栏看板、阶段报告', '2025-11-15 18:00前看板上线'),
    ('QA', '质量组', 'R', 'CP/E2E/EX执行与发布签字', '2025-11-16 18:00前S0签字'),
    ('营销/CRM', '品牌营销中心', 'C', '黑五素材冲突检查、推送排期避让', '2025-11-17前确认无同频首页改版'),
    ('客服', '客服中心', 'C', '用户反馈归集、回滚话术准备', '2025-11-24前完成话术'),
    ('基础设施', 'CDN/SRE', 'C', 'CDN缓存刷新、容量与告警保障', '黑五期间24h值守'),
]

# ============ 机械勾稽断言 ============
assert ELIGIBLE_UV == 44400 and ELIGIBLE_PV == 106560
assert abs(MOBILE_SHARE - 0.81) < 1e-9
assert abs(E2E_H18 - 0.026147772) < 1e-9
assert abs(E2E_H20 - 0.0311535) < 1e-9
assert abs(ORDERS_H18 - 1160.9610768) < 1e-6
assert abs(ORDERS_H20 - 1383.2154) < 1e-6
assert abs(ORDER_UPLIFT - 222.2543232) < 1e-6
assert abs(GMV_UPLIFT - 59564.1586176) < 1e-4
assert GRAY_UV == 91020 and GRAY_PV == 218448
assert abs(EXPOSURE_DAYS - 2.05) < 1e-9
assert abs(weighted_days - 2.05) < 1e-9
assert abs(GRAY_ORDERS_UPLIFT - 455.62136256) < 1e-6
assert abs(GRAY_GMV_UPLIFT - 122106.52516608) < 1e-3
assert len(FLOORS) == 8 and len(KPIS) == 8 and len(EVENTS) == 7
assert len(CPS) == 6 and len(E2ES) == 8 and len(EXS) == 6 and len(MILESTONES) == 9
assert len(ROLLBACK_CHAIN) == 7 and len(DEPENDENCIES) == 9


def r2(x):
    return round(x + 1e-9, 2)


def fill_sheet(ws, title, headers, rows, widths):
    write_title(ws, title, len(headers))
    ws.append([])
    ws.append(headers)
    style_header(ws, ws.max_row, len(headers))
    for row in rows:
        ws.append(list(row))
    autowidth(ws, widths)
    wrap_all(ws, 3)


def kv_sheet(ws, title, rows):
    fill_sheet(ws, title, ['项目', '内容'], rows, [22, 120])


def section_table(ws, title, headers, rows, widths):
    ws.append([])
    ws.append([title] + [''] * (len(headers) - 1))
    c = ws.cell(ws.max_row, 1)
    c.font = TITLE_FONT
    ws.merge_cells(start_row=ws.max_row, start_column=1, end_row=ws.max_row, end_column=len(headers))
    ws.append([])
    ws.append(headers)
    style_header(ws, ws.max_row, len(headers))
    for row in rows:
        ws.append(list(row))
    autowidth(ws, widths)
    wrap_all(ws, 3)


def save(wb, folder, name):
    path = os.path.join(folder, name)
    wb.save(path)
    print('written:', name)
    return path


def pct(x, digits=1):
    return f'{x * 100:.{digits}f}%'


# ============ 附件01 首页楼层重排方案与版本边界 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '版本树与发布边界'
fill_sheet(ws, f'{BRAND} · 附件01 {PAGE}楼层重排版本树与发布边界',
           ['版本', '角色', '冻结/上线时间', '本次发布定位', '流量分配'], VERSIONS,
           [10, 24, 18, 30, 42])
section_table(ws, '版本差异摘要', ['维度', '变化内容', '预期作用'], VERSION_DIFF,
              [14, 82, 44])
section_table(ws, '发布范围红线', ['项目', '内容'], [
    ('本次只做', '首页8个楼层顺序重排、楼层位置埋点、分流配置与监控回滚。'),
    ('本次不做', '不改商详页信任背书模块；不改价格/券规则/结算/支付；不改推荐模型权重；H2.1不进入发布包。'),
    ('回滚基线', 'H1.8为唯一回滚目标；H2.0回滚后须回到H1.8楼层顺序与配置。')],
    [22, 120])
ws = wb.create_sheet('楼层重排矩阵')
rows = [(fid, name, old, new, move, metric, pct(base), pct(target), constraint)
        for fid, name, old, new, move, metric, base, target, constraint in FLOORS]
fill_sheet(ws, '首页8楼层重排矩阵（H1.8→H2.0）',
           ['楼层ID', '楼层名称', 'H1.8位次', 'H2.0位次', '移动', '核心指标', 'H1.8基线', 'H2.0目标/护栏', '移动端优先约束'],
           rows, [10, 24, 10, 10, 12, 20, 12, 14, 72])
ws = wb.create_sheet('全局移动端约束')
kv_sheet(ws, '首页移动端优先约束', [
    ('全局约束', GLOBAL_MOBILE),
    ('适用范围', f'移动端流量占比{MOBILE_SHARE * 100:.0f}%（手机H5 54%+小程序21%+Pad 6%），PC Web 19%。'),
    ('验收口径', 'CP-04性能门槛：LCP P75≤2.2s、首屏体积≤1.6MB、WebP覆盖≥95%、弱网3G可交互≤4s。'),
])
save(wb, ATT, '附件01_首页楼层重排方案与版本边界.xlsx')

# ============ 附件02 流量基线与分流一致性规则 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '流量基线'
rows = [
    ('首页日均UV（2025-11-01~11-13）', f'{BASELINE_UV:,}', '剔除11-08~11-11峰值后的稳健均值'),
    ('排除口径', '员工账号+风控观察名单+监测机器人+固定链路巡检', f'排除率{EXCLUDE_RATE * 100:.1f}%'),
    ('eligible UV/日', f'{ELIGIBLE_UV:,}', f'{BASELINE_UV:,}×(1-{EXCLUDE_RATE * 100:.1f}%)'),
    ('PV/UV', f'{PV_PER_UV}', '首页人均页面浏览次数'),
    ('eligible PV/日', f'{ELIGIBLE_PV:,}', f'{ELIGIBLE_UV:,}×{PV_PER_UV}'),
    ('登录用户占比', f'{LOGGED_IN_SHARE * 100:.0f}%', '登录用户用user_id分流'),
    ('匿名device_id覆盖率', f'{ANON_DEVICE_COVERAGE * 100:.1f}%', '匿名用户用device_id分流'),
    ('客单价AOV', f'{AOV:.0f}元', '近30日首页归因支付订单均值'),
]
fill_sheet(ws, '首页流量基线与统计口径', ['项目', '取值', '说明'], rows, [34, 46, 76])
ws = wb.create_sheet('设备渠道结构')
rows = [(name, pct(share), f'{int(ELIGIBLE_UV * share):,} UV/日') for name, share in DEVICE_SPLIT]
fill_sheet(ws, f'设备结构（移动端合计{MOBILE_SHARE * 100:.0f}%）',
           ['设备', '占比', 'eligible UV/日折算'], rows, [26, 12, 22])
section_table(ws, '渠道结构', ['渠道', '占比', 'eligible UV/日折算'],
              [(name, pct(share), f'{int(ELIGIBLE_UV * share):,} UV/日') for name, share in CHANNEL_SPLIT],
              [30, 12, 22])
ws = wb.create_sheet('分流一致性规则')
fill_sheet(ws, '分流与用户一致性保障规则', ['规则项', '规则内容', '验收/说明'], ASSIGNMENT_RULES,
           [20, 90, 48])
ws = wb.create_sheet('漏斗基线与目标')
rows = [(stage, pct(FUNNEL_H18[i]), pct(FUNNEL_H20[i]), f'{(FUNNEL_H20[i] - FUNNEL_H18[i]) * 100:+.1f}pp')
        for i, stage in enumerate(FUNNEL_STAGES)]
rows.append(('E2E支付转化（四级连乘）', pct(E2E_H18, 2), pct(E2E_H20, 2), f'{(E2E_H20 - E2E_H18) * 100:+.2f}pp'))
rows.append(('全量日支付订单', f'{ORDERS_H18:,.1f}单', f'{ORDERS_H20:,.1f}单', f'{ORDER_UPLIFT:+,.1f}单/日'))
rows.append(('全量日GMV（AOV=268元）', f'{ORDERS_H18 * AOV:,.0f}元', f'{ORDERS_H20 * AOV:,.0f}元', f'{GMV_UPLIFT:+,.0f}元/日'))
fill_sheet(ws, '首页四级漏斗基线与H2.0目标（首页UV口径）',
           ['漏斗环节', 'H1.8基线', 'H2.0目标', '变化'], rows, [34, 14, 14, 16])
section_table(ws, '体验目标', ['指标', 'H1.8基线', 'H2.0目标', '变化'], [
    ('首页跳出率', pct(BOUNCE_BASELINE), pct(BOUNCE_TARGET), f'{(BOUNCE_TARGET - BOUNCE_BASELINE) * 100:+.1f}pp'),
    ('首屏LCP P75', f'{LCP_BASELINE:.1f}s', f'{LCP_TARGET:.1f}s', f'{LCP_TARGET - LCP_BASELINE:+.1f}s')],
    [28, 14, 14, 16])
save(wb, ATT, '附件02_流量基线与分流一致性规则.xlsx')

# ============ 附件03 灰度放量阶梯与发布日历 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '放量阶梯'
rows = [(r['stage'], r['window'], r['ratio_text'], r['days'] if r['days'] is not None else '—',
         r['observe'], f"{r['daily_uv']:,}" if r['daily_uv'] else '—',
         f"{r['daily_pv']:,}" if r['daily_pv'] else '—',
         f"{r['cum_uv']:,}" if r['cum_uv'] is not None else '—',
         f"{r['cum_pv']:,}" if r['cum_pv'] is not None else '—', r['gate']) for r in STAGE_ROWS]
fill_sheet(ws, '灰度放量阶梯（S1~S3累计H2.0曝光91,020 UV/218,448 PV）',
           ['阶段', '时间窗', '分流比例', '天数', '最短观察期', '日UV', '日PV', '累计UV', '累计PV', '进入/退出条件'],
           rows, [8, 32, 20, 8, 14, 12, 12, 12, 12, 56])
section_table(ws, '灰度窗口效果预期', ['项目', '内容'], [
    ('灰度窗口H2.0曝光', f'累计{GRAY_UV:,} UV/{GRAY_PV:,} PV，折合{EXPOSURE_DAYS:.2f}个全量日。'),
    ('预期增量订单', f'{GRAY_UV:,} UV×(E2E_H20-E2E_H18)={GRAY_ORDERS_UPLIFT:,.2f}单≈{GRAY_ORDERS_UPLIFT:.0f}单。'),
    ('预期增量GMV', f'{GRAY_ORDERS_UPLIFT:,.2f}单×{AOV:.0f}元={GRAY_GMV_UPLIFT:,.0f}元≈{GRAY_GMV_UPLIFT / 10000:.2f}万元。'),
    ('扩量门槛', '每阶段达到最短观察期；CP门禁全过；任一告警线未连续2窗触发；数据/前端/QA三方签字。')],
    [22, 120])
ws = wb.create_sheet('发布日历')
rows = [(ms, item, desc) for ms, item, desc in MILESTONES]
fill_sheet(ws, '发布日历（黑五前完成全量）', ['时间', '事项', '内容/产出'], rows, [20, 22, 96])
ws = wb.create_sheet('跨团队关键依赖')
rows = [(team, owner, raci, duty, deadline) for team, owner, raci, duty, deadline in DEPENDENCIES]
fill_sheet(ws, '跨团队依赖与就绪时限', ['团队', '责任角色', 'RACI', '依赖事项', '就绪时限'], rows,
           [18, 22, 10, 70, 42])
save(wb, ATT, '附件03_灰度放量阶梯与发布日历.xlsx')

# ============ 附件04 护栏指标阈值与回滚操作链 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '护栏指标阈值'
rows = [(k, typ, scope, base, gran, warn, rb, act) for k, typ, scope, base, gran, warn, rb, act in KPIS]
fill_sheet(ws, '首页楼层重排灰度护栏指标双层阈值（基线=H1.8）',
           ['KPI', '类型', '口径', 'H1.8基线', '采集粒度', '告警线（冻结扩量+30min评估）', '回滚线（立即回滚评估）', '动作'],
           rows, [18, 12, 44, 12, 10, 42, 42, 24])
ws = wb.create_sheet('回滚触发与SLA')
rows = [(item, cond, exec_) for item, cond, exec_ in ROLLBACK_RULES]
fill_sheet(ws, '回滚触发条件、目标与SLA', ['项目', '触发条件/规则', '执行要求'], rows, [24, 88, 62])
ws = wb.create_sheet('回滚操作链')
rows = [(t, step, action, owner) for t, step, action, owner in ROLLBACK_CHAIN]
fill_sheet(ws, '回滚操作链（告警→冻结→确认→决策→回切→验证→通报）',
           ['时点', '环节', '操作', '责任方'], rows, [14, 20, 92, 24])
section_table(ws, '演练与复盘要求', ['项目', '内容'], [
    ('演练机制', 'S0与黑五前各演练1次；H1.8快照预置；一键回切+CDN刷新+验证脚本全链路通过。'),
    ('验证留痕', '每次扩量/冻结/回滚均记录决策人、时间、触发指标、影响流量、恢复结果。'),
    ('复盘机制', '任一告警或回滚在2h内出初判，24h内出复盘；修复后重新从S0开始。')],
    [22, 120])
save(wb, ATT, '附件04_护栏指标阈值与回滚操作链.xlsx')

# ============ 附件05 埋点验收与跨团队依赖清单 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '埋点事件字典'
rows = [(event, cn, fields, trigger) for event, cn, fields, trigger in EVENTS]
fill_sheet(ws, '首页楼层重排埋点事件字典（7类事件）',
           ['事件名', '中文名', '必备字段', '触发口径'], rows, [22, 18, 86, 42])
ws = wb.create_sheet('阶段校验CP')
rows = [(cp, name, crit, timing) for cp, name, crit, timing in CPS]
fill_sheet(ws, '分阶段校验点（每阶段进入前必须全过）',
           ['门禁', '名称', '通过标准', '执行时点'], rows, [8, 24, 92, 32])
ws = wb.create_sheet('端到端断言E2E')
rows = [(e, path, assert_, purpose) for e, path, assert_, purpose in E2ES]
fill_sheet(ws, '端到端路径断言（8条）',
           ['断言', '链路路径', '断言标准', '验证目的'], rows, [8, 46, 82, 26])
ws = wb.create_sheet('异常注入EX')
rows = [(e, fault, expect, purpose) for e, fault, expect, purpose in EXS]
fill_sheet(ws, '异常注入用例与预期降级行为（6条）',
           ['用例', '注入故障', '预期降级行为', '验证目的'], rows, [8, 34, 88, 24])
ws = wb.create_sheet('RACI依赖清单')
rows = [(team, owner, raci, duty, deadline) for team, owner, raci, duty, deadline in DEPENDENCIES]
fill_sheet(ws, '跨团队RACI与就绪时限', ['团队', '责任角色', 'RACI', '依赖事项', '就绪时限'], rows,
           [18, 22, 10, 70, 42])
save(wb, ATT, '附件05_埋点验收与跨团队依赖清单.xlsx')

# ============ 交付物：首页楼层重排H2.0灰度发布与回滚方案 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '发布总览'
kv_sheet(ws, f'{BRAND} · {PAGE}楼层重排H2.0灰度发布与回滚方案（{RELEASE_NO}）', [
    ('发布对象', f'{PAGE}；版本链H1.8现行稳定版→H2.0楼层重排候选版（2025-11-14冻结）→H2.1个性化权重预留（不进本次发布）。'),
    ('发布边界', '本次只改首页8楼层顺序与埋点/分流配置；不改商详信任模块、价格、券规则、结算、支付或推荐模型权重。'),
    ('灰度窗口', 'S0预发2025-11-15~11-16→S1 5%（11-17~11-20，72h）→S2 20%（11-20~11-22，48h）→S3 50%（11-22~11-25，72h）→S4 100%（11-25 10:00起）。'),
    ('流量口径', f'日均UV{BASELINE_UV:,}，排除{EXCLUDE_RATE * 100:.1f}%→eligible UV{ELIGIBLE_UV:,}/日，PV/UV{PV_PER_UV}→eligible PV{ELIGIBLE_PV:,}/日；移动端{MOBILE_SHARE * 100:.0f}%。'),
    ('分流一致性', f'登录用户user_id、匿名用户device_id；murmur3嵌套桶扩量不洗牌；同用户连续进入一致性目标100%，登录跨端一致率≥{CROSS_END_CONSISTENCY_TARGET * 100:.0f}%。'),
    ('效果预期', f'E2E支付转化H1.8={pct(E2E_H18, 2)}→H2.0={pct(E2E_H20, 2)}；全量日增≈{ORDER_UPLIFT:.0f}单、GMV日增≈{GMV_UPLIFT:,.0f}元；灰度窗口预期增量≈{GRAY_ORDERS_UPLIFT:.0f}单。'),
    ('回滚目标', 'H1.8；触发即配置中心置H2.0=0/H1.8=100%+CDN刷新，生效≤8min、全量验证≤30min。'),
    ('黑五约束', f'{BLACK_FRIDAY}黑五开始后只做监控与应急，不做非修复类变更。'),
])
ws = wb.create_sheet('楼层重排方案')
fill_sheet(ws, f'{BRAND} · {PAGE}版本树与发布边界',
           ['版本', '角色', '冻结/上线时间', '本次发布定位', '流量分配'], VERSIONS,
           [10, 24, 18, 30, 42])
section_table(ws, '版本差异摘要', ['维度', '变化内容', '预期作用'], VERSION_DIFF,
              [14, 82, 44])
rows = [(fid, name, old, new, move, metric, pct(base), pct(target), constraint)
        for fid, name, old, new, move, metric, base, target, constraint in FLOORS]
section_table(ws, '8楼层重排矩阵（位次/指标/约束）',
              ['楼层ID', '楼层名称', 'H1.8位次', 'H2.0位次', '移动', '核心指标', 'H1.8基线', 'H2.0目标/护栏', '移动端约束'],
              rows, [10, 24, 10, 10, 12, 20, 12, 14, 70])
section_table(ws, '全局移动端约束', ['项目', '内容'], [
    ('全局约束', GLOBAL_MOBILE),
    ('验收口径', 'CP-04：LCP P75≤2.2s、首屏体积≤1.6MB、WebP覆盖≥95%、弱网3G可交互≤4s。')],
    [22, 120])
ws = wb.create_sheet('流量与分流一致性')
fill_sheet(ws, '首页流量基线与统计口径', ['项目', '取值', '说明'], [
    ('首页日均UV', f'{BASELINE_UV:,}', '2025-11-01~11-13稳健均值'),
    ('排除口径', '员工+风控+监测机器人+固定链路巡检', f'排除率{EXCLUDE_RATE * 100:.1f}%'),
    ('eligible UV/日', f'{ELIGIBLE_UV:,}', f'{BASELINE_UV:,}×(1-{EXCLUDE_RATE * 100:.1f}%)'),
    ('PV/UV', f'{PV_PER_UV}', '首页人均页面浏览次数'),
    ('eligible PV/日', f'{ELIGIBLE_PV:,}', f'{ELIGIBLE_UV:,}×{PV_PER_UV}'),
    ('设备结构', '手机H5 54%/小程序21%/PC 19%/Pad 6%', f'移动端合计{MOBILE_SHARE * 100:.0f}%'),
    ('登录/匿名', f'登录{LOGGED_IN_SHARE * 100:.0f}%；匿名device_id覆盖{ANON_DEVICE_COVERAGE * 100:.1f}%', '双通道分流键')],
    [34, 46, 76])
section_table(ws, '分流一致性规则', ['规则项', '规则内容', '验收/说明'], ASSIGNMENT_RULES,
              [20, 90, 48])
section_table(ws, '设备结构', ['设备', '占比', 'eligible UV/日折算'],
              [(name, pct(share), f'{int(ELIGIBLE_UV * share):,} UV/日') for name, share in DEVICE_SPLIT],
              [26, 12, 22])
ws = wb.create_sheet('灰度放量阶梯')
rows = [(r['stage'], r['window'], r['ratio_text'], r['days'] if r['days'] is not None else '—',
         r['observe'], f"{r['daily_uv']:,}" if r['daily_uv'] else '—',
         f"{r['daily_pv']:,}" if r['daily_pv'] else '—',
         f"{r['cum_uv']:,}" if r['cum_uv'] is not None else '—',
         f"{r['cum_pv']:,}" if r['cum_pv'] is not None else '—', r['gate']) for r in STAGE_ROWS]
fill_sheet(ws, '灰度放量阶梯（5%→20%→50%→100%）',
           ['阶段', '时间窗', '分流比例', '天数', '最短观察期', '日UV', '日PV', '累计UV', '累计PV', '进入/退出条件'],
           rows, [8, 32, 20, 8, 14, 12, 12, 12, 12, 56])
section_table(ws, '灰度窗口效果预期', ['项目', '内容'], [
    ('灰度窗口H2.0曝光', f'累计{GRAY_UV:,} UV/{GRAY_PV:,} PV，折合{EXPOSURE_DAYS:.2f}个全量日。'),
    ('预期增量订单', f'{GRAY_UV:,} UV×(E2E_H20-E2E_H18)={GRAY_ORDERS_UPLIFT:,.2f}单≈{GRAY_ORDERS_UPLIFT:.0f}单。'),
    ('预期增量GMV', f'{GRAY_ORDERS_UPLIFT:,.2f}单×{AOV:.0f}元={GRAY_GMV_UPLIFT:,.0f}元≈{GRAY_GMV_UPLIFT / 10000:.2f}万元。'),
    ('扩量门槛', '最短观察期+CP门禁全过+无连续2窗告警+三方签字。')],
    [22, 120])
ws = wb.create_sheet('漏斗与效果预期')
rows = [(stage, pct(FUNNEL_H18[i]), pct(FUNNEL_H20[i]), f'{(FUNNEL_H20[i] - FUNNEL_H18[i]) * 100:+.1f}pp')
        for i, stage in enumerate(FUNNEL_STAGES)]
rows += [('E2E支付转化', pct(E2E_H18, 2), pct(E2E_H20, 2), f'{(E2E_H20 - E2E_H18) * 100:+.2f}pp'),
         ('全量日支付订单', f'{ORDERS_H18:,.1f}单', f'{ORDERS_H20:,.1f}单', f'{ORDER_UPLIFT:+,.1f}单/日'),
         ('全量日GMV（AOV=268元）', f'{ORDERS_H18 * AOV:,.0f}元', f'{ORDERS_H20 * AOV:,.0f}元', f'{GMV_UPLIFT:+,.0f}元/日'),
         ('灰度窗口预期增量', '—', f'{GRAY_ORDERS_UPLIFT:,.0f}单/{GRAY_GMV_UPLIFT / 10000:.2f}万元', '91,020 UV×ΔE2E')]
fill_sheet(ws, '四级漏斗H1.8 vs H2.0与效果预期', ['漏斗环节', 'H1.8基线', 'H2.0目标', '变化/预期'], rows,
           [34, 14, 22, 24])
section_table(ws, '体验目标', ['指标', 'H1.8基线', 'H2.0目标', '变化'], [
    ('首页跳出率', pct(BOUNCE_BASELINE), pct(BOUNCE_TARGET), f'{(BOUNCE_TARGET - BOUNCE_BASELINE) * 100:+.1f}pp'),
    ('首屏LCP P75', f'{LCP_BASELINE:.1f}s', f'{LCP_TARGET:.1f}s', f'{LCP_TARGET - LCP_BASELINE:+.1f}s'),
    ('相对转化提升', pct(E2E_H18, 2), pct(E2E_H20, 2), f'{RELATIVE_UPLIFT * 100:+.1f}%')],
    [28, 14, 14, 16])
ws = wb.create_sheet('护栏与回滚链')
rows = [(k, typ, scope, base, gran, warn, rb, act) for k, typ, scope, base, gran, warn, rb, act in KPIS]
fill_sheet(ws, '护栏指标双层阈值（CTR/转化/跳出率/加载时长/技术/交易/分流）',
           ['KPI', '类型', '口径', 'H1.8基线', '采集粒度', '告警线', '回滚线', '动作'], rows,
           [18, 12, 44, 12, 10, 42, 42, 24])
section_table(ws, '回滚触发条件、目标与SLA', ['项目', '触发条件/规则', '执行要求'],
              [(item, cond, exec_) for item, cond, exec_ in ROLLBACK_RULES], [24, 88, 62])
section_table(ws, '回滚操作链', ['时点', '环节', '操作', '责任方'],
              [(t, step, action, owner) for t, step, action, owner in ROLLBACK_CHAIN],
              [14, 20, 92, 24])
ws = wb.create_sheet('验收与风险预案')
rows = [(cp, name, crit, timing) for cp, name, crit, timing in CPS]
fill_sheet(ws, '分阶段校验点CP-01~06', ['门禁', '名称', '通过标准', '执行时点'], rows,
           [8, 24, 92, 32])
section_table(ws, '端到端路径断言E2E-01~08', ['断言', '链路路径', '断言标准', '验证目的'],
              [(e, path, assert_, purpose) for e, path, assert_, purpose in E2ES],
              [8, 46, 82, 26])
section_table(ws, '异常注入用例EX-01~06', ['用例', '注入故障', '预期降级行为', '验证目的'],
              [(e, fault, expect, purpose) for e, fault, expect, purpose in EXS],
              [8, 34, 88, 24])
section_table(ws, '埋点事件字典', ['事件名', '中文名', '必备字段', '触发口径'],
              [(event, cn, fields, trigger) for event, cn, fields, trigger in EVENTS],
              [22, 18, 86, 42])
ws = wb.create_sheet('发布日历与跨团队依赖')
rows = [(ms, item, desc) for ms, item, desc in MILESTONES]
fill_sheet(ws, '发布日历', ['时间', '事项', '内容/产出'], rows, [20, 22, 96])
section_table(ws, '跨团队RACI与就绪时限', ['团队', '责任角色', 'RACI', '依赖事项', '就绪时限'],
              [(team, owner, raci, duty, deadline) for team, owner, raci, duty, deadline in DEPENDENCIES],
              [18, 22, 10, 70, 42])
save(wb, DEL, '首页楼层重排H2.0灰度发布与回滚方案.xlsx')

# ============ stats.json ============
stats = OrderedDict([
    ('release_no', RELEASE_NO), ('brand', BRAND), ('page', PAGE), ('black_friday', BLACK_FRIDAY),
    ('versions', OrderedDict([('h18_role', '现行稳定/回滚基线'), ('h20_role', '楼层重排候选/本次发布'),
                              ('h21_role', '个性化权重预留/不进本次')])),
    ('traffic', OrderedDict([
        ('baseline_uv_per_day', BASELINE_UV), ('exclude_rate', EXCLUDE_RATE),
        ('eligible_uv_per_day', ELIGIBLE_UV), ('pv_per_uv', PV_PER_UV),
        ('eligible_pv_per_day', ELIGIBLE_PV), ('mobile_share', MOBILE_SHARE),
        ('device_split', {k: v for k, v in DEVICE_SPLIT}),
        ('channel_split', {k: v for k, v in CHANNEL_SPLIT}),
        ('logged_in_share', LOGGED_IN_SHARE), ('anon_device_coverage', ANON_DEVICE_COVERAGE),
        ('cross_end_consistency_target', CROSS_END_CONSISTENCY_TARGET), ('aov', AOV),
    ])),
    ('floors', OrderedDict([
        ('count', len(FLOORS)), ('ids', [f[0] for f in FLOORS]),
        ('order_h18', {f[0]: f[2] for f in FLOORS}), ('order_h20', {f[0]: f[3] for f in FLOORS}),
        ('metric_baseline', {f[0]: f[6] for f in FLOORS}), ('metric_target', {f[0]: f[7] for f in FLOORS}),
    ])),
    ('assignment', OrderedDict([
        ('hash_rule', 'murmur3(assignment_key+release_id) mod 100'),
        ('bucket_ranges', {'S1': '00-04', 'S2': '00-19', 'S3': '00-49', 'S4': '00-99'}),
        ('sticky_rule', '嵌套桶扩量不重新洗牌'), ('fallback_version', 'H1.8'),
    ])),
    ('gray_plan', OrderedDict([
        ('stages', [{'stage': r['stage'], 'window': r['window'], 'ratio': r['ratio'], 'days': r['days'],
                     'observe': r['observe'], 'daily_uv': r['daily_uv'], 'daily_pv': r['daily_pv'],
                     'cum_uv': r['cum_uv'], 'cum_pv': r['cum_pv']} for r in STAGE_ROWS]),
        ('gray_uv_total', GRAY_UV), ('gray_pv_total', GRAY_PV),
        ('exposure_day_equivalents', round(EXPOSURE_DAYS, 4)),
        ('weighted_exposure_days', round(weighted_days, 4)),
    ])),
    ('funnel', OrderedDict([
        ('stages', FUNNEL_STAGES), ('h18_rates', FUNNEL_H18), ('h20_rates', FUNNEL_H20),
        ('e2e_h18', round(E2E_H18, 9)), ('e2e_h20', round(E2E_H20, 9)),
        ('orders_h18_daily', round(ORDERS_H18, 4)), ('orders_h20_daily', round(ORDERS_H20, 4)),
        ('order_uplift_daily', round(ORDER_UPLIFT, 4)), ('gmv_uplift_daily', round(GMV_UPLIFT, 2)),
        ('relative_uplift', round(RELATIVE_UPLIFT, 6)),
        ('gray_orders_uplift', round(GRAY_ORDERS_UPLIFT, 4)), ('gray_gmv_uplift', round(GRAY_GMV_UPLIFT, 2)),
        ('bounce_baseline', BOUNCE_BASELINE), ('bounce_target', BOUNCE_TARGET),
        ('lcp_baseline_sec', LCP_BASELINE), ('lcp_target_sec', LCP_TARGET),
    ])),
    ('guardrails', OrderedDict([
        ('kpi_count', len(KPIS)), ('kpis', [k[0] for k in KPIS]),
        ('ctr_warn', CTR_WARN), ('ctr_rollback', round(CTR_ROLLBACK, 6)),
        ('e2e_warn', round(E2E_WARN, 9)), ('e2e_rollback', round(E2E_ROLLBACK, 9)),
        ('rollback_target', 'H1.8'), ('effect_sla_min', 8), ('verify_sla_min', 30),
        ('rollback_chain_steps', len(ROLLBACK_CHAIN)),
    ])),
    ('verification', OrderedDict([
        ('cp_count', len(CPS)), ('e2e_count', len(E2ES)), ('ex_count', len(EXS)), ('event_count', len(EVENTS)),
        ('cp_ids', [c[0] for c in CPS]), ('e2e_ids', [e[0] for e in E2ES]), ('ex_ids', [x[0] for x in EXS]),
    ])),
    ('calendar', OrderedDict([
        ('milestone_count', len(MILESTONES)), ('first', MILESTONES[0][0]), ('last', MILESTONES[-1][0]),
        ('dependency_count', len(DEPENDENCIES)),
    ])),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done; eligible_uv', ELIGIBLE_UV,
      '; gray_uv', GRAY_UV, '; e2e', round(E2E_H18, 6), '->', round(E2E_H20, 6),
      '; uplift/day', round(ORDER_UPLIFT, 2), '; gray uplift', round(GRAY_ORDERS_UPLIFT, 2))
