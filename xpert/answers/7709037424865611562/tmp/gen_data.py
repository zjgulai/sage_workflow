#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037424865611562 发布店铺页面版本（P2 meta_hit=false）
# 场景：棉朵BloomBaby双12年货节主会场页V5.0灰度发布+回滚预案；关键数字均机械重算。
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
PAGE = '双12年货节主会场页'
PROMO_DAY = '2026-12-12'
RELEASE_NO = 'RL-20261204'
AOV = 296.0

# ============ 流量基线 ============
BASELINE_UV = 60000          # 会场页日均UV（2026-11-25~12-03实测均值）
EXCLUDE_RATE = 0.08          # 员工/风控观察/固定链路排除
ELIGIBLE_UV = int(BASELINE_UV * (1 - EXCLUDE_RATE))   # 55,200
PV_PER_UV = 2.6
ELIGIBLE_PV = int(ELIGIBLE_UV * PV_PER_UV)            # 143,520
DEVICE_SPLIT = [
    ('iOS App', 0.33), ('Android App', 0.39), ('微信小程序', 0.16),
    ('H5', 0.06), ('PC Web', 0.06),
]
assert abs(sum(x[1] for x in DEVICE_SPLIT) - 1.0) < 1e-9
MOBILE_SHARE = sum(x[1] for x in DEVICE_SPLIT if x[0] != 'PC Web')  # 0.94

# ============ 版本树 ============
VERSIONS = [
    ('V4.9', '现行线上稳定版', '2026-10-20上线', '回滚基线/对照组', '线上100%（灰度期非目标流量）'),
    ('V5.0', '候选装修版本', '2026-11-28冻结', '本次灰度发布对象', 'S1 5%→S2 20%→S3 50%→S4 100%'),
    ('V5.1', '开抢日优化预留版', '未冻结', '不进本次发布范围', 'D-day后按需评估'),
]
VERSION_DIFF = [
    ('楼层结构', '7楼层框架不变；F06品牌馆由3屏扩至可配楼层；F07服务保障吸底化', '提升品牌曝光与信任触达'),
    ('券包组件', '满300减50升级为券包矩阵（满300减50/满599减120），新客加权20%', '提升领券率与客单价'),
    ('秒杀楼层', '整点秒杀8场/天→20场/天，库存水位刷新30s→15s', '提升秒杀成交密度'),
    ('榜单组件', '纸尿裤榜TOP10接入第三方实时榜单，更新频率1h→30min', '提升榜单点击时效性'),
    ('埋点与分流', '新增分流标记全程携带、漏斗事件字段补齐', '支撑灰度对照与归因'),
]

# ============ 楼层模块 ============
# (楼层ID, 名称, 内容, 转化指标, V4.9基线, V5.0目标, 移动端约束)
FLOORS = [
    ('F01', '首屏大促横幅+倒计时条', '双12主视觉+开抢倒计时', '曝光→点击率', '6.1%', '6.8%',
     '移动端首屏≤1屏、单屏一个主CTA、倒计时字号≥28px'),
    ('F02', '券包中心', '满300减50/满599减120券包', 'UV→领券率', '3.1%', '3.5%',
     '券组件≤2屏位、券面值与门槛前置可见'),
    ('F03', '整点秒杀楼层', '每小时一场整点秒杀', '场均点击→成交率', '7.2%', '8.0%',
     '库存水位刷新≤30s、售罄自动切换已抢光'),
    ('F04', '品类导购宫格', '纸尿裤/奶粉/辅食/洗护/玩具/出行6品类', '类目点击率', '21.5%', '23.0%',
     '宫格图标≥64px、品类名≤6字'),
    ('F05', '纸尿裤爆款榜TOP10', '榜单+价格锚点', '曝光→加购率', '2.9%', '3.2%',
     '榜单每小时更新、移动端卡片单列'),
    ('F06', '品牌馆专区', '合作品牌专区', '跳转率', '8.4%', '9.0%',
     '品牌墙≤3屏、品牌logo统一尺寸'),
    ('F07', '服务保障楼层', '正品险/运费险/7天无理由/物流时效', '曝光覆盖率', '96%', '100%',
     '图标化表达、移动端吸底可达'),
]
GLOBAL_MOBILE = '图片WebP+懒加载、页面体积≤1.8MB、核心字号≥11pt、触控热区≥44px'

# ============ 营销组件 ============
# 漏斗与订单（供C-02满赠成本引用）
FUNNEL_V49 = [0.175, 0.24, 0.46, 0.93]   # 曝光→点击→加购→下单→支付
FUNNEL_V50 = [0.19, 0.26, 0.47, 0.94]
FUNNEL_STAGES = ['曝光→商详点击', '商详点击→加购', '加购→下单', '下单→支付']


def e2e(rates):
    out = 1.0
    for r in rates:
        out *= r
    return out


E2E_V49 = e2e(FUNNEL_V49)
E2E_V50 = e2e(FUNNEL_V50)
ORDERS_V49 = ELIGIBLE_UV * E2E_V49
ORDERS_V50 = ELIGIBLE_UV * E2E_V50
ORDER_UPLIFT = ORDERS_V50 - ORDERS_V49
GMV_UPLIFT = ORDER_UPLIFT * AOV

# 组件参数
AD_CTR, AD_CPC = 0.025, 5.0
COUPON_ISSUE_RATE, COUPON_REDEEM_RATE, COUPON_FACE = 0.035, 0.43, 50.0
COUPON_ISSUE_CAP = 2000
GIFT_HIT_RATE, GIFT_COST = 0.075, 16.0
SECKILL_SESSIONS, SECKILL_ORDERS, SECKILL_SUBSIDY = 20, 80, 6.0
RANK_DATA_FEE, INFRA_FEE = 1800.0, 4600.0

AD_COST = ELIGIBLE_PV * AD_CTR * AD_CPC
COUPON_ISSUE = min(ELIGIBLE_UV * COUPON_ISSUE_RATE, COUPON_ISSUE_CAP)
COUPON_REDEEMED = COUPON_ISSUE * COUPON_REDEEM_RATE
COUPON_COST = COUPON_REDEEMED * COUPON_FACE
GIFT_HITS = ORDERS_V50 * GIFT_HIT_RATE
GIFT_COST_TOTAL = GIFT_HITS * GIFT_COST
SECKILL_COST = SECKILL_SESSIONS * SECKILL_ORDERS * SECKILL_SUBSIDY

COMPONENTS = [
    OrderedDict([('id', 'AD-01'), ('name', '会场信息流广告位'), ('type', '广告'), ('floor', 'F01下/会场尾部'),
                 ('rule', '每会话≤1次，全量eligible PV曝光'), ('metric', f'CTR假设{AD_CTR * 100:.1f}%，CPC {AD_CPC:.0f}元'),
                 ('cost', f'PV{ELIGIBLE_PV:,}×CTR{AD_CTR * 100:.1f}%×CPC{AD_CPC:.0f}元'), ('daily', AD_COST), ('cap', 20000.0)]),
    OrderedDict([('id', 'C-01'), ('name', '满300减50券'), ('type', '营销'), ('floor', 'F02'),
                 ('rule', '每UV每日≤2次曝光，新客加权20%，日发放上限2,000张'), ('metric', f'领取率{COUPON_ISSUE_RATE * 100:.1f}%、核销率{COUPON_REDEEM_RATE * 100:.0f}%、面值{COUPON_FACE:.0f}元'),
                 ('cost', f'发放{COUPON_ISSUE:.0f}张×核销率{COUPON_REDEEM_RATE * 100:.0f}%×面值{COUPON_FACE:.0f}元'), ('daily', COUPON_COST), ('cap', 45000.0)]),
    OrderedDict([('id', 'C-02'), ('name', '满499赠纸尿裤试用装'), ('type', '营销'), ('floor', 'F03/F05联动'),
                 ('rule', '结算页命中，每订单≤1份'), ('metric', f'命中率{GIFT_HIT_RATE * 100:.1f}%，单件成本{GIFT_COST:.0f}元'),
                 ('cost', f'V5.0全量日订单{ORDERS_V50:,.1f}×命中率{GIFT_HIT_RATE * 100:.1f}%×{GIFT_COST:.0f}元'), ('daily', GIFT_COST_TOTAL), ('cap', 8000.0)]),
    OrderedDict([('id', 'C-03'), ('name', '秒杀让利补贴'), ('type', '营销'), ('floor', 'F03'),
                 ('rule', f'{SECKILL_SESSIONS}场/天×场均{SECKILL_ORDERS}单'), ('metric', f'单均让利{SECKILL_SUBSIDY:.0f}元'),
                 ('cost', f'{SECKILL_SESSIONS}场×{SECKILL_ORDERS}单×{SECKILL_SUBSIDY:.0f}元'), ('daily', SECKILL_COST), ('cap', 10000.0)]),
    OrderedDict([('id', 'C-04'), ('name', '爆款榜单数据服务'), ('type', '数据组件'), ('floor', 'F05'),
                 ('rule', '第三方榜单每小时更新'), ('metric', '包干'),
                 ('cost', '包干'), ('daily', RANK_DATA_FEE), ('cap', 2000.0)]),
    OrderedDict([('id', 'FIX-01'), ('name', '页面基础设施'), ('type', '基础设施'), ('floor', '全页'),
                 ('rule', 'CDN/图片/接口资源'), ('metric', '包干'),
                 ('cost', '包干'), ('daily', INFRA_FEE), ('cap', 5000.0)]),
]
PAGE_BUDGET_CAP = 90000.0
TOTAL_CAP = sum(c['cap'] for c in COMPONENTS)
TOTAL_DAILY = sum(c['daily'] for c in COMPONENTS)
UTILIZATION = TOTAL_DAILY / PAGE_BUDGET_CAP

# ============ 灰度阶段 ============
# (阶段, 时间窗, 比例, 天数, 说明)；S0为白名单预发
STAGES = [
    ('S0', '2026-12-01~12-03', '白名单300账号+预发环境', 3, '线上0流量，压测+CP首轮', 0.0),
    ('S1', '2026-12-04 10:00→12-07 10:00', '5%', 3, '观察窗≥72h', 0.05),
    ('S2', '2026-12-07 10:00→12-09 10:00', '20%', 2, '观察窗≥48h', 0.20),
    ('S3', '2026-12-09 10:00→12-11 10:00', '50%', 2, '观察窗≥48h', 0.50),
    ('S4', '2026-12-11 10:00起', '100%', None, '含D-day 12-12全天', 1.00),
]
STAGE_ROWS = []
cum_uv = cum_pv = 0
for sid, window, ratio, days, note, r in STAGES:
    if r == 0.0:
        STAGE_ROWS.append(OrderedDict([('stage', sid), ('window', window), ('ratio', ratio),
                                       ('days', days), ('daily_uv', 0), ('daily_pv', 0),
                                       ('cum_uv', 0), ('cum_pv', 0), ('note', note)]))
        continue
    d_uv = int(ELIGIBLE_UV * r)
    d_pv = int(d_uv * PV_PER_UV)
    if days is None:
        cum_delta_uv = cum_delta_pv = None
    else:
        cum_uv += d_uv * days
        cum_pv += d_pv * days
        cum_delta_uv, cum_delta_pv = cum_uv, cum_pv
    STAGE_ROWS.append(OrderedDict([('stage', sid), ('window', window), ('ratio', r),
                                   ('days', days), ('daily_uv', d_uv), ('daily_pv', d_pv),
                                   ('cum_uv', cum_delta_uv), ('cum_pv', cum_delta_pv), ('note', note)]))
GRAY_UV = cum_uv            # 85,560
GRAY_PV = cum_pv            # 222,456
EXPOSURE_DAYS = GRAY_UV / ELIGIBLE_UV   # 1.55
GRAY_ORDERS_UPLIFT = GRAY_UV * (E2E_V50 - E2E_V49)
GRAY_GMV_UPLIFT = GRAY_ORDERS_UPLIFT * AOV
GRAY_SPEND_EST = TOTAL_DAILY * EXPOSURE_DAYS

# ============ 监控指标 ============
# (KPI, 口径, V4.9基线, 采集粒度, 告警线, 回滚线, 动作)
KPIS = [
    ('JS错误率', 'window.onerror+unhandledrejection/会话', '0.11%', '5min', '>0.40%', '>0.80%持续30min', '冻结扩量/回滚评估'),
    ('白屏率', '首屏无有效渲染/会话', '0.02%', '5min', '>0.08%', '>0.50%持续10min', '冻结扩量/立即回滚'),
    ('核心接口成功率', '会场配置/商品/券/库存4接口', '99.71%', '5min', '<99.3%', '<97%持续15min', '冻结扩量/立即回滚'),
    ('首屏LCP P75', '移动端首屏最大内容绘制', '1.8s', '15min', '>2.6s持续1h', '>3.5s持续2h', '冻结扩量/回滚评估'),
    ('E2E支付转化率', '会场UV→支付成功订单', f'{E2E_V49 * 100:.2f}%', '2h', f'<基线×85%（{E2E_V49 * 0.85 * 100:.2f}%）持续2个2h窗', f'<基线×70%（{E2E_V49 * 0.70 * 100:.2f}%）持续4窗', '冻结扩量/回滚评估'),
    ('支付成功率', '下单→支付', '93.0%', '15min', '<90%', '<80%持续30min', '冻结扩量/立即回滚'),
    ('曝光→点击率', '会场首屏曝光→商详点击', '17.5%', '2h', '<15.5%（-2pp）', '<14%（-3.5pp）持续4窗', '冻结扩量/观察'),
    ('加购率', '会场UV→加购', f'{FUNNEL_V49[0] * FUNNEL_V49[1] * 100:.1f}%', '2h', f'<基线×90%（{FUNNEL_V49[0] * FUNNEL_V49[1] * 0.9 * 100:.2f}%）', f'<基线×80%（{FUNNEL_V49[0] * FUNNEL_V49[1] * 0.8 * 100:.2f}%）持续4窗', '冻结扩量/观察'),
]
ROLLBACK_RULES = [
    ('回滚目标', 'V4.9（现行线上稳定版/回滚基线）', '配置中心分流规则置100%→V4.9+CDN缓存刷新'),
    ('一级触发（立即回滚）', '白屏率>0.50%持续10min；核心接口成功率<97%持续15min；支付成功率<80%持续30min；确认资损事件（价格/券配置错误）', '值班RD+会场运营双确认→发布负责人拍板→≤10min生效'),
    ('二级触发（冻结扩量+30min评估）', 'JS错误率>0.40%；LCP P75>2.6s持续1h；E2E支付转化<基线×85%持续2窗；曝光→点击<15.5%', '暂停扩量，30min内评估是否升级一级'),
    ('生效SLA', '配置生效≤10min；全量验证≤30min（错误率/接口成功率回基线±10%）', 'CDN edge TTL≤5min，分流规则即时生效'),
    ('验证与复盘', '回滚后30min内输出验证报告；影响面评估+根因排查；修复后重新走S0~S1', '每周五自动演练回滚链路'),
]

# ============ 校验点 / E2E / 异常注入 ============
CPS = [
    ('CP-01', '素材与链接完整性', '7楼层组件素材HTTP 200覆盖率100%、死链=0（自动爬虫全量扫描）', 'S0~S4每阶段进入前'),
    ('CP-02', '价格券库存一致性', '抽查≥50个SKU会场价=详情页价一致率100%；券模板有效期覆盖2026-12-12~12-18；秒杀库存与OMS一致率100%', 'S0~S4每阶段进入前'),
    ('CP-03', '分流准确性', '实际命中率=目标比例±0.5pp；user_id跨端命中一致率≥98%；同一用户30min内重复进入命中率100%', 'S1起每阶段进入前+扩量后1h复核'),
    ('CP-04', '性能门槛', '移动端LCP P75≤2.0s；页面体积≤1.8MB；图片WebP覆盖≥95%；弱网3G可交互≤4s', 'S0~S4每阶段进入前'),
    ('CP-05', '埋点完整性', '漏斗事件（曝光/点击/加购/下单/支付）上报成功率≥99.5%；分流标记100%携带；事件字段完整率≥99%', 'S0~S4每阶段进入前'),
    ('CP-06', '回滚演练', '回滚配置预置生效；每周五自动演练通过；演练记录≤7天内', 'S0~S4每阶段进入前'),
]
E2ES = [
    ('E2E-01', '首页运营位→会场入口', '移动端点击后会场首屏渲染P75≤1.5s、无白屏', '入口转化不断链'),
    ('E2E-02', '会场→品类宫格→纸尿裤榜→商详', '≤3跳全链路无404/白屏、落地页参数正确', '楼层跳转链路完整'),
    ('E2E-03', '商详→SKU选购→购物车→结算→支付（沙箱）', '订单金额=SKU价×数量−券抵扣−满赠核销，金额误差=0', '交易金额勾稽'),
    ('E2E-04', '领券→凑单满减→结算', '券抵扣=面值、满减门槛判定正确、券不可叠加规则生效', '营销规则生效'),
    ('E2E-05', '秒杀整点开抢', '库存扣减实时一致、超卖=0、售罄楼层≤30s切换已抢光', '库存一致性'),
    ('E2E-06', '移动端↔PC端会话', '同账号跨端登录态/购物车/券/浏览记录同步一致', '跨端一致性'),
    ('E2E-07', '大促价边界00:00', '价格切换时刻前后抽查100个SKU无错价窗口', '价格切换原子性'),
    ('E2E-08', '灰度分流一致性', '同一user_id连续10次进入命中率100%一致、命中标记全程携带', '分流稳定性'),
]
EXS = [
    ('EX-01', '图片CDN返回503', '占位图降级，LCP劣化≤0.5s，页面可用，告警通知', '素材降级'),
    ('EX-02', '券模板接口超时5s', '自动重试1次，仍失败降级"优惠券暂不可用"提示，不阻塞加购/下单/支付', '券服务降级'),
    ('EX-03', '库存接口返回0或超时', '榜单/秒杀楼层切换"已抢光"+替代推荐，无负库存，恢复后≤30s回切', '库存降级'),
    ('EX-04', '分流配置推送失败', '命中率偏差告警（>0.5pp），自动冻结在当前比例不扩量，人工确认后恢复', '分流熔断'),
    ('EX-05', '支付网关5xx', '支付失败率告警，订单保留待支付30min可重试，不重复扣款', '支付降级'),
    ('EX-06', '券面值/折扣配置错误（如50→500）', '金额校验拦截+二次确认，阻断发布，触发回滚评估', '资损拦截'),
]
MILESTONES = [
    ('2026-11-28', 'V5.0版本冻结', '页面装修+前端分流+后端接口+埋点联调完成'),
    ('2026-12-01~12-03', 'S0预发验证', '白名单300账号+预发压测+CP-01~06首轮'),
    ('2026-12-04 10:00', 'S1 5%上线', '观察窗≥72h，阶段末出报告'),
    ('2026-12-07 10:00', 'S2 20%扩量', '观察窗≥48h，阶段末出报告'),
    ('2026-12-09 10:00', 'S3 50%扩量', '观察窗≥48h，阶段末出报告'),
    ('2026-12-11 10:00', 'S4 100%全量', '含D-day前全量验证，发布负责人签字'),
    ('2026-12-12', 'D-day值守', '双12全天峰值监控+应急响应'),
    ('2026-12-13', '整体复盘', '版本效果vs预期、回滚演练记录、V5.1优化输入'),
]
RACI = [
    ('发布负责人', '会场运营', 'A', '发布决策/扩量批准/回滚拍板'),
    ('页面装修', '电商视觉组', 'R', 'V5.0版式产出与素材交付'),
    ('前端', 'App前端组', 'R', '分流hash/埋点/降级逻辑'),
    ('后端', '交易后端组', 'R', '会场配置/商品/券/库存/秒杀接口'),
    ('QA', '质量组', 'R', 'CP-01~06校验点执行与E2E断言'),
    ('数据', '数据组', 'R', '监控看板/阈值告警/阶段报告数据'),
    ('客服', '客服中心', 'C', '舆情监控与用户反馈归集'),
    ('财务', '财务共享', 'C', '组件预算90,000元/日监控与结算'),
]

# ============ 机械勾稽断言 ============
assert abs(sum(x[1] for x in DEVICE_SPLIT) - 1.0) < 1e-9
assert ELIGIBLE_UV == 55200 and ELIGIBLE_PV == 143520
assert abs(TOTAL_CAP - PAGE_BUDGET_CAP) < 1e-6
assert all(c['daily'] <= c['cap'] for c in COMPONENTS)
assert GRAY_UV == 85560 and GRAY_PV == 222456
assert abs(EXPOSURE_DAYS - 1.55) < 1e-9
assert abs(GRAY_ORDERS_UPLIFT - 330.03) < 0.1
assert abs(TOTAL_DAILY - 76923.68) < 0.01, TOTAL_DAILY
assert len(FLOORS) == 7 and len(COMPONENTS) == 6 and len(KPIS) == 8
assert len(CPS) == 6 and len(E2ES) == 8 and len(EXS) == 6 and len(MILESTONES) == 8
assert abs(E2E_V49 - 0.0179676) < 1e-9 and abs(E2E_V50 - 0.02182492) < 1e-9


def r2(x):
    return round(x + 1e-9, 2)


def pct1(a, b):
    return round(a / b * 100 + 1e-9, 1)


def fmt_pct(x):
    return f'{x * 100:.1f}%'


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
    fill_sheet(ws, title, ['项目', '内容'], rows, [18, 120])


def section_table(ws, title, headers, rows, widths):
    """在已有内容之后追加一个带节标题的表（用于一张sheet内多表）。"""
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


# ============ 附件01 页面版本与楼层模块清单 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '版本树与发布范围'
fill_sheet(ws, f'{BRAND} · 附件01 {PAGE}版本树与发布范围',
           ['版本', '角色', '冻结/上线时间', '本次发布定位', '流量分配'], VERSIONS,
           [10, 22, 18, 30, 40])
ws = wb.create_sheet('版本差异摘要')
fill_sheet(ws, 'V4.9→V5.0版本差异摘要', ['维度', '变化内容', '预期作用'], VERSION_DIFF,
           [14, 80, 50])
ws = wb.create_sheet('楼层模块清单')
rows = [(fid, name, content, metric, v49, v50, constraint) for fid, name, content, metric, v49, v50, constraint in FLOORS]
fill_sheet(ws, '会场页7楼层模块清单（指标=转化口径，基线/目标为V4.9→V5.0）',
           ['楼层ID', '楼层名称', '楼层内容', '转化指标', 'V4.9基线', 'V5.0目标', '移动端优先约束'], rows,
           [10, 22, 34, 16, 10, 10, 70])
ws = wb.create_sheet('全局移动端约束')
kv_sheet(ws, '全页移动端优先约束', [
    ('全局约束', GLOBAL_MOBILE),
    ('适用范围', '7个楼层全部组件；移动端占比94%（iOS 33%+Android 39%+小程序16%+H5 6%），PC仅6%'),
    ('验收口径', 'CP-04性能门槛：LCP P75≤2.0s、页面体积≤1.8MB、WebP覆盖≥95%、弱网3G可交互≤4s'),
])
save(wb, ATT, '附件01_页面版本与楼层模块清单.xlsx')

# ============ 附件02 营销组件与预算参数 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '组件清单'
rows = [(c['id'], c['name'], c['type'], c['floor'], c['rule'], c['metric'], c['cost']) for c in COMPONENTS]
fill_sheet(ws, '会场页营销/数据/基础设施组件清单',
           ['组件ID', '组件名称', '类型', '所在楼层', '展示规则', 'CTR/转化假设', '成本口径'], rows,
           [10, 20, 12, 14, 52, 50, 60])
ws = wb.create_sheet('成本参数')
fill_sheet(ws, '组件成本参数与预算口径',
           ['参数', '取值', '用途', '来源/说明'],
           [('eligible PV/日', f'{ELIGIBLE_PV:,}', 'AD-01曝光量', f'eligible UV{ELIGIBLE_UV:,}×PV/UV{PV_PER_UV}'),
            ('AD-01 CTR', f'{AD_CTR * 100:.1f}%', '广告点击预估', '会场信息流位30日均值'),
            ('AD-01 CPC', f'{AD_CPC:.0f}元/点击', '广告成本', '信息流采购均价'),
            ('C-01领取率', f'{COUPON_ISSUE_RATE * 100:.1f}%', '日发券量', f'eligible UV×{COUPON_ISSUE_RATE * 100:.1f}%={COUPON_ISSUE:.0f}张（<上限{COUPON_ISSUE_CAP:,}张）'),
            ('C-01核销率', f'{COUPON_REDEEM_RATE * 100:.0f}%', '券让利成本', '近3场大促券核销均值'),
            ('C-01券面值', f'{COUPON_FACE:.0f}元', '券让利单价', '满300减50'),
            ('C-02命中率', f'{GIFT_HIT_RATE * 100:.1f}%', '满赠份数', f'V5.0全量日订单{ORDERS_V50:,.1f}×{GIFT_HIT_RATE * 100:.1f}%'),
            ('C-02单件成本', f'{GIFT_COST:.0f}元/份', '满赠成本', '纸尿裤试用装3片装'),
            ('C-03场次/单量/让利', f'{SECKILL_SESSIONS}场×{SECKILL_ORDERS}单×{SECKILL_SUBSIDY:.0f}元', '秒杀补贴', '20场整点秒杀包干测算'),
            ('C-04/FIX-01包干', f'{RANK_DATA_FEE:,.0f}元/{INFRA_FEE:,.0f}元', '数据服务/基础设施', '第三方榜单+CDN图片接口包干'),
            ('页面日预算上限', f'{PAGE_BUDGET_CAP:,.0f}元', '预算红线', '市场部批复，会场页日运营成本'),
            ('客单价AOV', f'{AOV:.0f}元', 'GMV测算', '近30日会场页支付订单均值')],
           [24, 34, 40, 70])
ws = wb.create_sheet('预算勾稽')
rows = [(c['id'], c['name'], r2(c['daily']), int(c['cap']), f'{c["daily"] / c["cap"] * 100:.1f}%',
         '通过' if c['daily'] <= c['cap'] else '超支') for c in COMPONENTS]
rows.append(('合计', '页面日预算', r2(TOTAL_DAILY), int(PAGE_BUDGET_CAP), f'{UTILIZATION * 100:.1f}%', '通过'))
fill_sheet(ws, '组件日成本与页面日预算勾稽（上限合计=90,000元）',
           ['组件ID', '组件名称', '预期日消耗（元）', '日预算上限（元）', '消耗/上限', '校验'], rows,
           [10, 22, 18, 16, 12, 10])
section_table(ws, '预算勾稽结论', ['项目', '内容'], [
    ('上限合计', f'SUM(6组件日预算上限)={TOTAL_CAP:,.0f}元=页面日预算上限90,000元，勾稽闭合。'),
    ('预期消耗', f'SUM(6组件预期日消耗)={TOTAL_DAILY:,.2f}元，预算使用率={UTILIZATION * 100:.1f}%。'),
    ('单组件校验', '每组件预期日消耗≤其日预算上限；C-01券成本为最大项（41,538元，占页面预算46.2%）。'),
    ('灰度期估算', f'预热期V5.0曝光折合{EXPOSURE_DAYS:.2f}个全量日，组件预估消耗≈{TOTAL_DAILY:,.2f}×{EXPOSURE_DAYS:.2f}={GRAY_SPEND_EST:,.2f}元。')],
    [18, 120])
save(wb, ATT, '附件02_营销组件与预算参数.xlsx')

# ============ 附件03 流量基线与灰度计划 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '流量基线'
rows = [('会场页日均UV（预热期实测）', f'{BASELINE_UV:,}', '2026-11-25~12-03均值'),
        ('排除口径', '员工账号+风控观察名单+固定链路流量', f'排除率{EXCLUDE_RATE * 100:.0f}%'),
        ('eligible UV/日', f'{ELIGIBLE_UV:,}', f'{BASELINE_UV:,}×(1-{EXCLUDE_RATE * 100:.0f}%)'),
        ('PV/UV', f'{PV_PER_UV}', '会场页人均浏览页数'),
        ('eligible PV/日', f'{ELIGIBLE_PV:,}', f'{ELIGIBLE_UV:,}×{PV_PER_UV}'),
        ('设备结构', 'iOS 33%/Android 39%/小程序16%/H5 6%/PC 6%', f'移动端合计{MOBILE_SHARE * 100:.0f}%'),
        ('客单价AOV', f'{AOV:.0f}元', '近30日会场页支付订单均值')]
fill_sheet(ws, '会场页流量基线与口径', ['项目', '取值', '说明'], rows, [30, 40, 70])
ws = wb.create_sheet('灰度阶段计划')
rows = [(r['stage'], r['window'], r['ratio'] if isinstance(r['ratio'], str) else f"{r['ratio'] * 100:.0f}%",
         r['days'] if r['days'] is not None else '—',
         f"{r['daily_uv']:,}" if r['daily_uv'] else '—',
         f"{r['daily_pv']:,}" if r['daily_pv'] else '—',
         f"{r['cum_uv']:,}" if r['cum_uv'] is not None else '—',
         f"{r['cum_pv']:,}" if r['cum_pv'] is not None else '—',
         r['note']) for r in STAGE_ROWS]
fill_sheet(ws, '灰度阶段计划（S1~S3累计V5.0曝光85,560 UV/222,456 PV）',
           ['阶段', '时间窗', '分流比例', '天数', '日UV', '日PV', '累计UV', '累计PV', '说明'], rows,
           [8, 30, 14, 8, 12, 12, 12, 12, 40])
ws = wb.create_sheet('漏斗分层转化率')
rows = [(stage, f'{FUNNEL_V49[i] * 100:.1f}%', f'{FUNNEL_V50[i] * 100:.1f}%',
         f'{(FUNNEL_V50[i] - FUNNEL_V49[i]) * 100:+.1f}pp') for i, stage in enumerate(FUNNEL_STAGES)]
rows.append(('E2E支付转化（四级连乘）', f'{E2E_V49 * 100:.2f}%', f'{E2E_V50 * 100:.2f}%',
             f'{(E2E_V50 - E2E_V49) * 100:+.2f}pp'))
rows.append(('全量日支付订单', f'{ORDERS_V49:,.1f}单', f'{ORDERS_V50:,.1f}单', f'{ORDER_UPLIFT:+,.1f}单/日'))
rows.append(('全量日GMV（AOV=296元）', f'{ORDERS_V49 * AOV:,.0f}元', f'{ORDERS_V50 * AOV:,.0f}元', f'{GMV_UPLIFT:+,.0f}元/日'))
fill_sheet(ws, '会场页四级漏斗分层转化率（会场UV口径）',
           ['漏斗环节', 'V4.9基线', 'V5.0目标', '变化'], rows, [30, 14, 14, 14])
section_table(ws, '灰度窗口效果预期', ['项目', '内容'], [
    ('灰度窗口V5.0曝光', f'累计{GRAY_UV:,} UV/{GRAY_PV:,} PV，折合{EXPOSURE_DAYS:.2f}个全量日。'),
    ('预期增量订单', f'{GRAY_UV:,} UV×(E2E_V50-E2E_V49)={GRAY_ORDERS_UPLIFT:,.2f}单≈{GRAY_ORDERS_UPLIFT:.0f}单。'),
    ('预期增量GMV', f'{GRAY_ORDERS_UPLIFT:,.2f}单×{AOV:.0f}元={GRAY_GMV_UPLIFT:,.0f}元≈{GRAY_GMV_UPLIFT / 10000:.2f}万元。'),
    ('扩量门槛', 'S1≥72h、S2/S3≥48h最短观察窗，且全部告警线指标未触发方可扩量。')],
    [18, 120])
save(wb, ATT, '附件03_流量基线与灰度计划.xlsx')

# ============ 附件04 监控指标与回滚阈值 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '监控指标阈值'
rows = [(k, scope, base, gran, warn, rb, act) for k, scope, base, gran, warn, rb, act in KPIS]
fill_sheet(ws, '监控指标双层阈值（基线=V4.9近30日）',
           ['KPI', '口径', 'V4.9基线', '采集粒度', '告警线（冻结扩量+30min评估）', '回滚线（立即回滚评估）', '动作'], rows,
           [16, 34, 12, 10, 34, 30, 22])
ws = wb.create_sheet('回滚预案')
rows = [(item, cond, exec_) for item, cond, exec_ in ROLLBACK_RULES]
fill_sheet(ws, '回滚触发条件、SLA与决策链', ['项目', '触发条件/规则', '执行要求'], rows,
           [22, 80, 60])
section_table(ws, '回滚验证与演练', ['项目', '内容'], [
    ('回滚后验证', '错误率/接口成功率/LCP回到V4.9基线±10%内，支付成功率≥90%，持续观察30min出验证报告。'),
    ('演练机制', '每周五自动演练回滚链路（配置预置+一键回切+验证脚本），演练记录≤7天内可查。'),
    ('复盘机制', '任何一次告警/回滚/扩量决策均记录原因、影响面与后续动作，阶段末并入阶段报告。')],
    [18, 120])
save(wb, ATT, '附件04_监控指标与回滚阈值.xlsx')

# ============ 附件05 校验点与异常注入用例 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '阶段门禁CP'
rows = [(cp, name, crit, timing) for cp, name, crit, timing in CPS]
fill_sheet(ws, '分阶段校验点（每阶段进入前必须全过）',
           ['门禁', '名称', '通过标准', '执行时点'], rows, [8, 22, 80, 30])
ws = wb.create_sheet('端到端断言E2E')
rows = [(e, path, assert_, purpose) for e, path, assert_, purpose in E2ES]
fill_sheet(ws, '端到端路径断言（8条）',
           ['断言', '链路路径', '断言标准', '验证目的'], rows, [8, 40, 70, 24])
ws = wb.create_sheet('异常注入EX')
rows = [(e, fault, expect, purpose) for e, fault, expect, purpose in EXS]
fill_sheet(ws, '异常注入用例与预期降级行为（6条）',
           ['用例', '注入故障', '预期降级行为', '验证目的'], rows, [8, 30, 80, 24])
save(wb, ATT, '附件05_校验点与异常注入用例.xlsx')

# ============ 交付物：灰度发布与回滚预案 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '发布总览'
kv_sheet(ws, f'{BRAND} · {PAGE}V5.0灰度发布与回滚预案（{RELEASE_NO}）', [
    ('发布对象', f'{PAGE}；版本链V4.9现行稳定版→V5.0候选版（2026-11-28冻结）→V5.1开抢日优化预留（不进本次发布）。'),
    ('灰度窗口', 'S0预发2026-12-01~12-03→S1 5%（12-04~12-07，72h）→S2 20%（12-07~12-09，48h）→S3 50%（12-09~12-11，48h）→S4 100%（12-11 10:00起，含D-day 12-12）。'),
    ('流量口径', f'日均UV{BASELINE_UV:,}，排除8%→eligible UV{ELIGIBLE_UV:,}/日，PV/UV{PV_PER_UV}→eligible PV{ELIGIBLE_PV:,}/日；移动端{MOBILE_SHARE * 100:.0f}%。'),
    ('效果预期', f'E2E支付转化V4.9={E2E_V49 * 100:.2f}%→V5.0={E2E_V50 * 100:.2f}%；全量日增≈{ORDER_UPLIFT:.0f}单、GMV日增≈{GMV_UPLIFT:,.0f}元；灰度窗口预期增量≈{GRAY_ORDERS_UPLIFT:.0f}单。'),
    ('预算', f'页面日预算上限{PAGE_BUDGET_CAP:,.0f}元；6组件Σ上限{TOTAL_CAP:,.0f}元、Σ预期日消耗{TOTAL_DAILY:,.2f}元（使用率{UTILIZATION * 100:.1f}%）；灰度期预估消耗≈{GRAY_SPEND_EST:,.0f}元。'),
    ('回滚目标', 'V4.9；触发即配置中心置100%→V4.9+CDN刷新，生效≤10min、全量验证≤30min。'),
])
ws = wb.create_sheet('版本与楼层模块')
fill_sheet(ws, f'{BRAND} · {PAGE}版本树与发布范围',
           ['版本', '角色', '冻结/上线时间', '本次发布定位', '流量分配'], VERSIONS,
           [10, 22, 18, 30, 40])
section_table(ws, 'V4.9→V5.0版本差异摘要', ['维度', '变化内容', '预期作用'], VERSION_DIFF,
              [14, 80, 50])
rows = [(fid, name, content, metric, v49, v50, constraint) for fid, name, content, metric, v49, v50, constraint in FLOORS]
section_table(ws, '7楼层模块（指标/基线/目标/移动端约束）',
              ['楼层ID', '楼层名称', '楼层内容', '转化指标', 'V4.9基线', 'V5.0目标', '移动端约束'], rows,
              [10, 22, 34, 16, 10, 10, 66])
section_table(ws, '全局移动端约束', ['项目', '内容'], [
    ('全局约束', GLOBAL_MOBILE),
    ('适用范围', '7个楼层全部组件；移动端占比94%，PC仅6%'),
    ('验收口径', 'CP-04：LCP P75≤2.0s、页面体积≤1.8MB、WebP覆盖≥95%、弱网3G可交互≤4s')],
    [18, 120])
ws = wb.create_sheet('组件预算勾稽')
rows = [(c['id'], c['name'], c['type'], c['floor'], c['rule'], c['metric'], r2(c['daily']), int(c['cap']),
         f'{c["daily"] / c["cap"] * 100:.1f}%') for c in COMPONENTS]
rows.append(('合计', '页面日预算', '—', '—', 'Σ上限=90,000元', 'Σ预期消耗', r2(TOTAL_DAILY), int(PAGE_BUDGET_CAP),
             f'{UTILIZATION * 100:.1f}%'))
fill_sheet(ws, '组件预算勾稽（上限合计90,000元=页面日预算）',
           ['组件ID', '组件名称', '类型', '楼层', '展示规则', 'CTR/转化假设', '预期日消耗（元）', '日预算上限（元）', '消耗/上限'], rows,
           [10, 20, 12, 12, 44, 48, 16, 16, 12])
section_table(ws, '预算勾稽结论', ['项目', '内容'], [
    ('上限合计', f'SUM(6组件日预算上限)={TOTAL_CAP:,.0f}元=页面日预算上限90,000元，勾稽闭合。'),
    ('预期消耗', f'SUM(6组件预期日消耗)={TOTAL_DAILY:,.2f}元，预算使用率={UTILIZATION * 100:.1f}%。'),
    ('单组件校验', '每组件预期日消耗≤其日预算上限；C-01券成本为最大项（41,538元，占页面预算46.2%）。'),
    ('灰度期估算', f'预热期V5.0曝光折合{EXPOSURE_DAYS:.2f}个全量日，组件预估消耗≈{TOTAL_DAILY:,.2f}×{EXPOSURE_DAYS:.2f}={GRAY_SPEND_EST:,.2f}元。')],
    [18, 120])
ws = wb.create_sheet('灰度计划与流量')
rows = [(r['stage'], r['window'], r['ratio'] if isinstance(r['ratio'], str) else f"{r['ratio'] * 100:.0f}%",
         r['days'] if r['days'] is not None else '—',
         f"{r['daily_uv']:,}" if r['daily_uv'] else '—',
         f"{r['daily_pv']:,}" if r['daily_pv'] else '—',
         f"{r['cum_uv']:,}" if r['cum_uv'] is not None else '—',
         f"{r['cum_pv']:,}" if r['cum_pv'] is not None else '—',
         r['note']) for r in STAGE_ROWS]
fill_sheet(ws, '灰度阶段计划（S1~S3累计V5.0曝光85,560 UV/222,456 PV）',
           ['阶段', '时间窗', '分流比例', '天数', '日UV', '日PV', '累计UV', '累计PV', '说明'],
           rows, [8, 30, 14, 8, 12, 12, 12, 12, 40])
section_table(ws, '灰度窗口效果预期', ['项目', '内容'], [
    ('灰度窗口V5.0曝光', f'累计{GRAY_UV:,} UV/{GRAY_PV:,} PV，折合{EXPOSURE_DAYS:.2f}个全量日。'),
    ('预期增量订单', f'{GRAY_UV:,} UV×(E2E_V50-E2E_V49)={GRAY_ORDERS_UPLIFT:,.2f}单≈{GRAY_ORDERS_UPLIFT:.0f}单。'),
    ('预期增量GMV', f'{GRAY_ORDERS_UPLIFT:,.2f}单×{AOV:.0f}元={GRAY_GMV_UPLIFT:,.0f}元≈{GRAY_GMV_UPLIFT / 10000:.2f}万元。'),
    ('扩量门槛', 'S1≥72h、S2/S3≥48h最短观察窗，且全部告警线指标未触发方可扩量。')],
    [18, 120])
ws = wb.create_sheet('漏斗与效果预期')
rows = [(stage, f'{FUNNEL_V49[i] * 100:.1f}%', f'{FUNNEL_V50[i] * 100:.1f}%',
         f'{(FUNNEL_V50[i] - FUNNEL_V49[i]) * 100:+.1f}pp') for i, stage in enumerate(FUNNEL_STAGES)]
rows += [('E2E支付转化', f'{E2E_V49 * 100:.2f}%', f'{E2E_V50 * 100:.2f}%', f'{(E2E_V50 - E2E_V49) * 100:+.2f}pp'),
         ('全量日支付订单', f'{ORDERS_V49:,.1f}单', f'{ORDERS_V50:,.1f}单', f'{ORDER_UPLIFT:+,.1f}单/日'),
         ('全量日GMV（AOV=296元）', f'{ORDERS_V49 * AOV:,.0f}元', f'{ORDERS_V50 * AOV:,.0f}元', f'{GMV_UPLIFT:+,.0f}元/日'),
         ('灰度窗口预期增量', f'—', f'{GRAY_ORDERS_UPLIFT:,.0f}单/{GRAY_GMV_UPLIFT / 10000:.2f}万元', '85,560 UV×ΔE2E')]
fill_sheet(ws, '四级漏斗V4.9 vs V5.0与效果预期', ['漏斗环节', 'V4.9基线', 'V5.0目标', '变化/预期'], rows, [30, 14, 22, 20])
ws = wb.create_sheet('监控指标与回滚预案')
rows = [(k, scope, base, gran, warn, rb, act) for k, scope, base, gran, warn, rb, act in KPIS]
fill_sheet(ws, '监控指标双层阈值（基线=V4.9近30日）',
           ['KPI', '口径', 'V4.9基线', '采集粒度', '告警线（冻结扩量+30min评估）', '回滚线（立即回滚评估）', '动作'], rows,
           [16, 34, 12, 10, 34, 30, 22])
section_table(ws, '回滚触发条件、SLA与决策链', ['项目', '触发条件/规则', '执行要求'],
              [(item, cond, exec_) for item, cond, exec_ in ROLLBACK_RULES], [22, 80, 60])
section_table(ws, '回滚验证与演练', ['项目', '内容'], [
    ('回滚后验证', '错误率/接口成功率/LCP回到V4.9基线±10%内，支付成功率≥90%，持续观察30min出验证报告。'),
    ('演练机制', '每周五自动演练回滚链路（配置预置+一键回切+验证脚本），演练记录≤7天内可查。'),
    ('复盘机制', '任何一次告警/回滚/扩量决策均记录原因、影响面与后续动作，阶段末并入阶段报告。')],
    [18, 120])
ws = wb.create_sheet('校验点与异常注入')
rows = [(cp, name, crit, timing) for cp, name, crit, timing in CPS]
fill_sheet(ws, '分阶段校验点（每阶段进入前必须全过）',
           ['门禁', '名称', '通过标准', '执行时点'], rows, [8, 22, 80, 30])
section_table(ws, '端到端路径断言E2E-01~08', ['断言', '链路路径', '断言标准', '验证目的'],
              [(e, path, assert_, purpose) for e, path, assert_, purpose in E2ES],
              [8, 40, 70, 24])
section_table(ws, '异常注入用例EX-01~06', ['用例', '注入故障', '预期降级行为', '验证目的'],
              [(e, fault, expect, purpose) for e, fault, expect, purpose in EXS],
              [8, 30, 80, 24])
ws = wb.create_sheet('组织分工与里程碑')
rows = [(ms, item, desc) for ms, item, desc in MILESTONES]
fill_sheet(ws, '里程碑时间轴', ['时间', '事项', '内容/产出'], rows, [18, 18, 90])
section_table(ws, 'RACI分工', ['角色', '责任方', 'RACI', '职责'],
              [(role, owner, raci, duty) for role, owner, raci, duty in RACI],
              [14, 20, 10, 90])
save(wb, DEL, '双12年货会场页V5.0灰度发布与回滚预案.xlsx')

# ============ stats.json ============
stats = OrderedDict([
    ('release_no', RELEASE_NO), ('brand', BRAND), ('page', PAGE), ('promo_day', PROMO_DAY),
    ('versions', OrderedDict([('v49_role', '现行稳定/回滚基线'), ('v50_role', '候选/本次发布'),
                              ('v51_role', 'D-day优化预留/不进本次')])) ,
    ('traffic', OrderedDict([
        ('baseline_uv_per_day', BASELINE_UV), ('exclude_rate', EXCLUDE_RATE),
        ('eligible_uv_per_day', ELIGIBLE_UV), ('pv_per_uv', PV_PER_UV),
        ('eligible_pv_per_day', ELIGIBLE_PV), ('mobile_share', MOBILE_SHARE),
        ('device_split', {k: v for k, v in DEVICE_SPLIT}), ('aov', AOV),
    ])),
    ('floors', {'count': len(FLOORS), 'ids': [f[0] for f in FLOORS]}),
    ('components', OrderedDict([
        ('count', len(COMPONENTS)),
        ('daily_costs', {c['id']: r2(c['daily']) for c in COMPONENTS}),
        ('caps', {c['id']: c['cap'] for c in COMPONENTS}),
        ('total_cap', TOTAL_CAP), ('total_daily_cost', r2(TOTAL_DAILY)),
        ('page_budget_cap', PAGE_BUDGET_CAP), ('utilization', round(UTILIZATION, 4)),
    ])),
    ('gray_plan', OrderedDict([
        ('stages', [{'stage': r['stage'], 'window': r['window'], 'ratio': r['ratio'],
                     'days': r['days'], 'daily_uv': r['daily_uv'], 'daily_pv': r['daily_pv'],
                     'cum_uv': r['cum_uv'], 'cum_pv': r['cum_pv']} for r in STAGE_ROWS]),
        ('gray_uv_total', GRAY_UV), ('gray_pv_total', GRAY_PV),
        ('exposure_day_equivalents', round(EXPOSURE_DAYS, 4)),
        ('gray_spend_estimate', r2(GRAY_SPEND_EST)),
    ])),
    ('funnel', OrderedDict([
        ('stages', FUNNEL_STAGES), ('v49_rates', FUNNEL_V49), ('v50_rates', FUNNEL_V50),
        ('e2e_v49', round(E2E_V49, 6)), ('e2e_v50', round(E2E_V50, 6)),
        ('orders_v49_daily', round(ORDERS_V49, 2)), ('orders_v50_daily', round(ORDERS_V50, 2)),
        ('order_uplift_daily', round(ORDER_UPLIFT, 2)), ('gmv_uplift_daily', round(GMV_UPLIFT, 2)),
        ('gray_orders_uplift', round(GRAY_ORDERS_UPLIFT, 2)), ('gray_gmv_uplift', round(GRAY_GMV_UPLIFT, 2)),
    ])),
    ('monitoring', OrderedDict([
        ('kpi_count', len(KPIS)), ('kpis', [k[0] for k in KPIS]),
        ('rollback_target', 'V4.9'), ('effect_sla_min', 10), ('verify_sla_min', 30),
    ])),
    ('verification', OrderedDict([
        ('cp_count', len(CPS)), ('e2e_count', len(E2ES)), ('ex_count', len(EXS)),
        ('cp_ids', [c[0] for c in CPS]), ('e2e_ids', [e[0] for e in E2ES]), ('ex_ids', [x[0] for x in EXS]),
    ])),
    ('milestones', {'count': len(MILESTONES), 'first': MILESTONES[0][0], 'last': MILESTONES[-1][0]}),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done; uplift orders/day', round(ORDER_UPLIFT, 2),
      '; gray orders', round(GRAY_ORDERS_UPLIFT, 2),
      '; daily cost', r2(TOTAL_DAILY), '; util', f'{UTILIZATION * 100:.1f}%')
