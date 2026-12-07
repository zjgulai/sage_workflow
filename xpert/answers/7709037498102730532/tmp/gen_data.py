#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037498102730532 发布转化优化方案（P2 meta_hit=false）
# 场景：棉朵BloomBaby商详页信任背书模块多版本渐进放量+跨团队联动；关键数字均由程序重算并断言勾稽。
import json
import math
import os
import sys
from collections import OrderedDict
from statistics import NormalDist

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
PAGE = 'App与小程序商品详情页'
MODULE = '信任背书模块'
RELEASE_NO = 'RL-PDPTRUST-20251203'
AOV = 286.0
CHRISTMAS_PEAK = '2025-12-15~12-25'

# ============ 流量基线 ============
BASELINE_UV = 180000                # 商详页日均UV（2025-11-01~11-23剔除双11峰值后的稳健均值）
EXCLUDE_RATE = 0.12                 # 员工/风控观察/监测机器人/固定链路排除
ELIGIBLE_UV = int(BASELINE_UV * (1 - EXCLUDE_RATE))
PV_PER_UV = 1.4
ELIGIBLE_PV = int(ELIGIBLE_UV * PV_PER_UV)
DEVICE_SPLIT = [
    ('iOS App', 0.34), ('Android App', 0.37), ('微信小程序', 0.17),
    ('移动H5', 0.07), ('PC Web', 0.05),
]
CHANNEL_SPLIT = [
    ('自然搜索', 0.28), ('站内推荐', 0.24), ('付费广告', 0.22),
    ('CRM/私域召回', 0.16), ('线下门店扫码', 0.10),
]
assert abs(sum(x[1] for x in DEVICE_SPLIT) - 1.0) < 1e-9
assert abs(sum(x[1] for x in CHANNEL_SPLIT) - 1.0) < 1e-9
MOBILE_SHARE = sum(x[1] for x in DEVICE_SPLIT if x[0] != 'PC Web')
LOGGED_IN_SHARE = 0.52
ANON_DEVICE_COVERAGE = 0.991
CROSS_END_CONSISTENCY_TARGET = 0.98

# ============ 品类、SKU与证据资产 ============
# (品类ID, 品类, eligible UV/日, SKU数, 批次, 第三证据类型, 第三证据份数, 分批理由)
CATEGORIES = [
    ('diaper', '纸尿裤', 54000, 9, 'B1', '母婴A类安全认证', 9, '贴肤敏感品类；证据包已齐，信任敏感度高'),
    ('wash', '洗护', 18000, 8, 'B1', '无第三类适用认证', 0, '以质检报告+正品授权为主；素材依赖低，适合首批验证'),
    ('toy', '玩具', 16200, 7, 'B2', 'CCC认证', 7, '认证齐全但非食品；在首批稳定后接入'),
    ('travel', '出行装备', 12000, 5, 'B2', 'CCC/安全座椅认证', 5, '高客单安全决策；在首批稳定后接入'),
    ('formula', '奶粉', 36000, 7, 'B3', '配方注册/生产许可', 7, '食品合规表述风险最高；待法务终审后接入'),
    ('food', '辅食', 22200, 6, 'B3', '食品生产许可/入境检验证明', 6, '食品合规表述风险最高；待法务终审后接入'),
]
CATEGORY_UV = {c[0]: c[2] for c in CATEGORIES}
BATCH_UV = OrderedDict()
for c in CATEGORIES:
    BATCH_UV[c[4]] = BATCH_UV.get(c[4], 0) + c[2]
TOTAL_CATEGORY_UV = sum(CATEGORY_UV.values())
TOTAL_SKUS = sum(c[3] for c in CATEGORIES)
QUALITY_REPORT_COUNT = TOTAL_SKUS
GENUINE_AUTH_COUNT = TOTAL_SKUS
CERT_COUNT = sum(c[6] for c in CATEGORIES)
EVIDENCE_FILE_COUNT = QUALITY_REPORT_COUNT + GENUINE_AUTH_COUNT + CERT_COUNT
LEGAL_REVIEW_ITEMS = TOTAL_SKUS + 3 * len(CATEGORIES)  # 42个SKU证据包+3版本×6类目文案
CONTENT_ASSETS = [
    ('V1 纯图标版', '类目图标组', 12, '6类目×2状态（默认/弱网降级）', '2025-11-28 12:00'),
    ('V2 图文版', '质检报告封面缩略图', 42, '42个SKU×1张', '2025-11-28 12:00（B1）；分批补齐'),
    ('V2 图文版', '一句话证明文案卡', 42, '42个SKU×1条', '2025-11-28 12:00（B1）；分批补齐'),
    ('V3 可展开详情版', '报告详情折叠内容', 42, '42个SKU×1组', '仅实验期B1必须；全量暂不使用'),
    ('V3 可展开详情版', '证书大图', 34, '适用认证文件34份', '仅实验期B1必须；全量暂不使用'),
    ('V3 可展开详情版', 'FAQ条目', 12, '6类目×2条', '仅实验期B1必须；全量暂不使用'),
]
CONTENT_ASSET_TOTAL = sum(x[2] for x in CONTENT_ASSETS)

# ============ 版本设计 ============
VERSIONS = [
    ('V0', '现行分散信息版', '已在线', '对照组/回滚基线', '资质信息散落在参数表与售后说明，无统一信任模块'),
    ('V1', '纯图标版', '2025-11-28冻结', '候选版本/降级兜底版', '质检报告、正品保障、适用品类认证三枚图标；点击仅出tooltip'),
    ('V2', '图文版', '2025-11-28冻结', '候选版本/期中胜出后默认发布版', '图标+一句话证明+报告封面缩略图；点击打开报告浮层'),
    ('V3', '可展开详情版', '2025-11-28冻结', '候选版本/暂缓全量', '折叠卡片内嵌报告摘要、证书大图与FAQ；信息最完整但DOM与合规审稿最重'),
]
VERSION_DESIGN = [
    ('V0', '无统一模块；资质分散在参数表/售后说明', '不新增模块曝光', '无新增DOM', '证据触达弱', '对照与回滚'),
    ('V1', '价格区下方单行三图标', '图标点击/ tooltip查看', '最轻量，LCP增量目标≤0.05s', '无法直接看到报告细节', '低性能风险兜底'),
    ('V2', '价格区下方图文证据卡；图标+一句话证明+封面缩略图', '点击打开质检报告浮层；不展开长文', '中等，LCP增量目标≤0.10s', '信息深度低于V3', '默认发布候选'),
    ('V3', '默认可展开信任卡；展开后展示报告摘要/证书大图/FAQ', '展开/收起/证书大图/FAQ', '最重，LCP增量目标≤0.20s', '法务文案与性能风险最高', '实验对比；暂缓全量'),
]
GLOBAL_MOBILE = '模块位于价格区下方且不插入首屏主图；图片WebP+懒加载；模块高度收起态≤96px；触控热区≥44px；核心字号≥11pt；报告浮层不遮挡加购按钮'

# ============ 实验设计与样本量 ============
BASELINE_CONV_ASSUMPTION = 0.048
MDE = 0.006
ALPHA = 0.05
POWER = 0.80
ND = NormalDist()
ZA = ND.inv_cdf(1 - ALPHA / 2)
ZB = ND.inv_cdf(POWER)
P2_ASSUMED = BASELINE_CONV_ASSUMPTION + MDE
PBAR = (BASELINE_CONV_ASSUMPTION + P2_ASSUMED) / 2
REQUIRED_N_PER_ARM = math.ceil(
    ((ZA * math.sqrt(2 * PBAR * (1 - PBAR)) +
      ZB * math.sqrt(BASELINE_CONV_ASSUMPTION * (1 - BASELINE_CONV_ASSUMPTION) +
                     P2_ASSUMED * (1 - P2_ASSUMED))) ** 2) / (MDE ** 2)
)
M1_PER_ARM_DAILY = int(BATCH_UV['B1'] * 0.10 / 4)
M2_PER_ARM_DAILY = int(BATCH_UV['B1'] * 0.40 / 4)
MIN_TEST_DAYS = math.ceil(REQUIRED_N_PER_ARM / M2_PER_ARM_DAILY)
TEST_STAGES = [
    ('M1', '2025-12-03 10:00→12-04 10:00', 'B1实验曝光10%', 1, 0.10, '24h冒烟；四版本等分'),
    ('M2', '2025-12-04 10:00→12-07 10:00', 'B1实验曝光40%', 3, 0.40, '72h多版本对比；达到样本量下限'),
]
TEST_STAGE_ROWS = []
PER_ARM_SAMPLE = 0
for sid, window, label, days, share, note in TEST_STAGES:
    enrolled_daily = int(BATCH_UV['B1'] * share)
    per_arm_daily = int(enrolled_daily / 4)
    per_arm_total = per_arm_daily * days
    PER_ARM_SAMPLE += per_arm_total
    TEST_STAGE_ROWS.append(OrderedDict([
        ('stage', sid), ('window', window), ('label', label), ('days', days), ('share', share),
        ('enrolled_daily', enrolled_daily), ('per_arm_daily', per_arm_daily),
        ('per_arm_total', per_arm_total), ('candidate_exposure', per_arm_total * 3),
        ('note', note),
    ]))
TOTAL_EXPERIMENT_ENROLLMENT = PER_ARM_SAMPLE * 4
TEST_CONTROL_SAMPLE = PER_ARM_SAMPLE
TEST_CANDIDATE_EXPOSURE = PER_ARM_SAMPLE * 3

# ============ 期中对比数据 ============
# 每版本样本均为23,400 UV；计数为附件04的权威事实。
VERSION_METRICS = OrderedDict([
    ('V0', {'name': '现行分散信息版', 'sample': PER_ARM_SAMPLE, 'interactions': 1404, 'add_cart': 3744, 'pay_orders': 1123, 'lcp': 2.05, 'render_fail': 0.0000}),
    ('V1', {'name': '纯图标版', 'sample': PER_ARM_SAMPLE, 'interactions': 2808, 'add_cart': 3861, 'pay_orders': 1181, 'lcp': 2.08, 'render_fail': 0.0018}),
    ('V2', {'name': '图文版', 'sample': PER_ARM_SAMPLE, 'interactions': 3276, 'add_cart': 4095, 'pay_orders': 1236, 'lcp': 2.12, 'render_fail': 0.0022}),
    ('V3', {'name': '可展开详情版', 'sample': PER_ARM_SAMPLE, 'interactions': 3744, 'add_cart': 4014, 'pay_orders': 1213, 'lcp': 2.31, 'render_fail': 0.0035}),
])
DAILY_NOVELTY = OrderedDict([
    ('V0', [('M1 12-03', 1800, 86), ('M2-D1 12-04', 7200, 348), ('M2-D2 12-05', 7200, 346), ('M2-D3 12-06', 7200, 343)]),
    ('V1', [('M1 12-03', 1800, 92), ('M2-D1 12-04', 7200, 365), ('M2-D2 12-05', 7200, 364), ('M2-D3 12-06', 7200, 360)]),
    ('V2', [('M1 12-03', 1800, 95), ('M2-D1 12-04', 7200, 390), ('M2-D2 12-05', 7200, 381), ('M2-D3 12-06', 7200, 370)]),
    ('V3', [('M1 12-03', 1800, 94), ('M2-D1 12-04', 7200, 385), ('M2-D2 12-05', 7200, 379), ('M2-D3 12-06', 7200, 355)]),
])


def ztest(success_a, n_a, success_b, n_b):
    p_a = success_a / n_a
    p_b = success_b / n_b
    pooled = (success_a + success_b) / (n_a + n_b)
    z = (p_a - p_b) / math.sqrt(pooled * (1 - pooled) * (1 / n_a + 1 / n_b))
    p_value = 2 * (1 - ND.cdf(abs(z)))
    se_unpooled = math.sqrt(p_a * (1 - p_a) / n_a + p_b * (1 - p_b) / n_b)
    diff = p_a - p_b
    return {
        'rate_a': p_a, 'rate_b': p_b, 'diff': diff, 'z': z, 'p': p_value,
        'ci_low': diff - 1.96 * se_unpooled, 'ci_high': diff + 1.96 * se_unpooled,
    }


def pair_test(v_a, v_b):
    a = VERSION_METRICS[v_a]
    b = VERSION_METRICS[v_b]
    return ztest(a['pay_orders'], a['sample'], b['pay_orders'], b['sample'])


PAIR_TESTS = OrderedDict([
    ('V1 vs V0', pair_test('V1', 'V0')),
    ('V2 vs V0', pair_test('V2', 'V0')),
    ('V3 vs V0', pair_test('V3', 'V0')),
    ('V2 vs V3', pair_test('V2', 'V3')),
])
PRIMARY = PAIR_TESTS['V2 vs V0']
V2_D1_RATE = DAILY_NOVELTY['V2'][1][2] / DAILY_NOVELTY['V2'][1][1]
V2_D3_RATE = DAILY_NOVELTY['V2'][3][2] / DAILY_NOVELTY['V2'][3][1]
V0_D3_RATE = DAILY_NOVELTY['V0'][3][2] / DAILY_NOVELTY['V0'][3][1]
NOVELTY_DECAY_PP = V2_D3_RATE - V2_D1_RATE
STEADY_UPLIFT = V2_D3_RATE - V0_D3_RATE

# ============ 品类分批渐进放量 ============
# (阶段, 时间窗, 天数, coverage by batch, 门禁)
ROLLOUT_STAGES = [
    ('R1', '2025-12-08 10:00→12-09 10:00', 1, {'B1': 0.50, 'B2': 0.0, 'B3': 0.0}, '期中决策通过；B1护栏全绿'),
    ('R2', '2025-12-09 10:00→12-11 10:00', 2, {'B1': 0.80, 'B2': 0.30, 'B3': 0.0}, 'B1 24h无告警；B2法务与素材就绪'),
    ('R3', '2025-12-11 10:00→12-13 10:00', 2, {'B1': 1.00, 'B2': 1.00, 'B3': 0.30}, 'B2 48h无告警；B3食品合规终审完成'),
    ('R4', '2025-12-13 10:00→12-15 10:00', 2, {'B1': 0.95, 'B2': 0.95, 'B3': 0.95}, '圣诞峰值前进入95%覆盖+5%长期对照'),
]
ROLLOUT_ROWS = []
POST_DECISION_EXPOSURE = 0
for sid, window, days, coverage, gate in ROLLOUT_STAGES:
    daily_by_batch = {b: int(round(BATCH_UV[b] * share)) for b, share in coverage.items()}
    daily = sum(daily_by_batch.values())
    cum = daily * days
    POST_DECISION_EXPOSURE += cum
    ROLLOUT_ROWS.append(OrderedDict([
        ('stage', sid), ('window', window), ('days', days), ('coverage', coverage),
        ('daily_by_batch', daily_by_batch), ('daily_uv', daily), ('cum_uv', cum),
        ('cum_pv', round(cum * PV_PER_UV)), ('gate', gate),
    ]))
POST_DECISION_PV = round(POST_DECISION_EXPOSURE * PV_PER_UV)
TOTAL_CANDIDATE_EXPOSURE = TEST_CANDIDATE_EXPOSURE + POST_DECISION_EXPOSURE
TOTAL_CANDIDATE_PV = round(TOTAL_CANDIDATE_EXPOSURE * PV_PER_UV)
EXPOSURE_DAY_EQUIVALENTS = TOTAL_CANDIDATE_EXPOSURE / ELIGIBLE_UV
RAW_PROJECTED_ORDERS = POST_DECISION_EXPOSURE * PRIMARY['diff']
RAW_PROJECTED_GMV = RAW_PROJECTED_ORDERS * AOV
CONSERVATIVE_PROJECTED_ORDERS = POST_DECISION_EXPOSURE * STEADY_UPLIFT
CONSERVATIVE_PROJECTED_GMV = CONSERVATIVE_PROJECTED_ORDERS * AOV

# ============ 分流一致性 ============
ASSIGNMENT_RULES = [
    ('分流失效对象', '员工账号、风控观察名单、监测机器人、固定链路巡检流量', f'排除率{EXCLUDE_RATE * 100:.0f}%'),
    ('分流键', '登录用户=user_id；匿名用户=device_id；release_id=RL-PDPTRUST-20251203', '用户与设备双通道覆盖'),
    ('实验期哈希', 'bucket=murmur3(assignment_key+release_id) mod 100；M1 enrolled=00~09，M2扩为00~39；enrolled内按二次哈希等分V0/V1/V2/V3', '嵌套扩量，不重洗M1已入组用户'),
    ('放量期哈希', '品类批次内按00~99桶逐步扩大V2覆盖；R4固定95~99为5%长期对照桶', '覆盖率提升只新增桶，不移动已命中用户'),
    ('跨端一致', '登录用户在App/小程序/H5/PC使用同一user_id分桶；匿名用户不承诺跨端一致', f'登录用户跨端一致率目标≥{CROSS_END_CONSISTENCY_TARGET * 100:.0f}%'),
    ('异常兜底', '分流键缺失、配置读取失败、证据状态异常或bucket冲突时返回V0', '宁缺毋滥，不把异常用户放入候选版本'),
    ('埋点透传', 'release_id/category/batch_id/version/bucket_id/assignment_key/sku_id/evidence_id全程携带', '版本×品类×批次归因闭环'),
]

# ============ 护栏与回滚 ============
CONTROL_E2E = VERSION_METRICS['V0']['pay_orders'] / VERSION_METRICS['V0']['sample']
CONTROL_ADD_CART = VERSION_METRICS['V0']['add_cart'] / VERSION_METRICS['V0']['sample']
E2E_WARN = CONTROL_E2E * 0.90
E2E_ROLLBACK = CONTROL_E2E * 0.80
ADD_CART_WARN = CONTROL_ADD_CART * 0.90
ADD_CART_ROLLBACK = CONTROL_ADD_CART * 0.80
KPIS = [
    ('E2E支付转化率', '业务护栏', 'PDP UV→支付成功订单', f'{CONTROL_E2E * 100:.2f}%', '2h', f'<{E2E_WARN * 100:.2f}%（基线×90%）连续2窗', f'<{E2E_ROLLBACK * 100:.2f}%（基线×80%）连续2窗', '冻结扩量/回滚品类×版本单元'),
    ('PDP UV→加购率', '业务护栏', '商品详情页UV→加购成功', f'{CONTROL_ADD_CART * 100:.1f}%', '2h', f'<{ADD_CART_WARN * 100:.1f}%连续2窗', f'<{ADD_CART_ROLLBACK * 100:.1f}%连续4窗', '冻结扩量/回滚评估'),
    ('首屏LCP P75', '体验护栏', '移动端商品详情页最大内容绘制', '2.05s', '15min', '>2.40s持续1h', '>2.80s持续2h', '冻结扩量/降级V1或回滚'),
    ('模块渲染失败率', '技术护栏', 'trust module render fail/模块应曝光会话', '0%', '5min', '>0.8%持续15min', '>1.5%持续10min', '冻结扩量/回滚当前版本'),
    ('证书图片加载失败率', '内容护栏', '证书/报告图片失败次数÷图片请求', '0.4%', '15min', '>2.0%持续30min', '>5.0%持续15min', '隐藏图片并降级V1/回滚'),
    ('JS错误率', '技术护栏', 'window.onerror+unhandledrejection/PDP会话', '0.14%', '5min', '>0.35%', '>0.70%持续30min', '冻结扩量/回滚评估'),
    ('支付成功率', '交易护栏', '提交订单→支付成功', '93.6%', '15min', '<91.5%', '<88.0%持续30min', '冻结扩量/立即回滚'),
    ('合规投诉与文案缺陷', '合规护栏', '信任模块相关投诉/万曝光+法务确认缺陷', '0.2/万曝光', '1h', '>0.8/万曝光持续2h', '任一确认误导宣传/资质失效=立即回滚', '法务复核/按SKU或证据类型回滚'),
]
ROLLBACK_RULES = [
    ('回滚目标', 'V0现行分散信息版；异常版本流量置0', '配置中心按category×version关闭模块，证据异常SKU单独隐藏'),
    ('一级触发（立即回滚）', '法务确认误导宣传/资质失效；模块渲染失败率>1.5%持续10min；支付成功率<88%持续30min；证书图片失败率>5%持续15min', '法务或值班前端+数据双确认；资证类可由法务直接触发'),
    ('二级触发（冻结扩量+30min评估）', 'E2E<4.32%连续2窗；加购率<14.4%连续2窗；LCP>2.40s持续1h；JS错误率>0.35%；投诉>0.8/万曝光持续2h', '冻结当前品类批次比例，30min内判断是否升级一级'),
    ('回滚粒度', '默认按品类×版本最小单元回滚；同一证据文件缺陷按SKU回滚；同一证据类型跨SKU缺陷按证据类型回滚', '避免单SKU问题扩大为全站回滚'),
    ('生效SLA', '配置生效≤5min；App/小程序/H5全端验证≤30min', '远程配置即时下发；CDN图片缓存TTL≤5min'),
    ('验证口径', '模块渲染失败率、LCP、JS错误率回基线±10%；E2E与加购率连续2窗不劣于V0基线×90%；法务复核通过', '验证失败则保持V0并进入复盘'),
]
ROLLBACK_CHAIN = [
    ('T+0min', '自动告警', '数据看板按品类×版本触发告警并推送值班群', '数据值班'),
    ('T+3min内', '冻结扩量', '配置中心锁定当前比例，禁止继续扩量', '前端值班'),
    ('T+8min内', '双确认', '数据复核指标；前端复核配置/错误日志；法务复核文案或资质', '数据+前端+法务'),
    ('T+10min内', '回滚决策', '发布负责人拍板；确认误导宣传时法务直接拍板', '增长运营负责人/法务'),
    ('T+15min内', '执行回切', '异常品类×版本置0；异常SKU或证据类型隐藏；V0恢复', '配置中心值班'),
    ('T+30min内', '全端验证', '抽查8条E2E链路，核对护栏指标回基线', 'QA+数据'),
    ('T+2h内', '影响面通报', '输出影响UV、订单、投诉、涉及SKU与根因初判', '发布负责人'),
]

# ============ 验收 / 异常 / 组织 ============
CPS = [
    ('CP-01', '证据与法务一致性', '上线SKU证据包完整率100%；质检报告编号/有效期/适用品类与法务台账一致；禁用词复核通过率100%', '每阶段进入前'),
    ('CP-02', '版本配置一致性', 'V1/V2/V3样式与审批稿一致；feature flag只开放计划版本；V3不进入放量期配置包', '每阶段进入前'),
    ('CP-03', '分流准确性', '实际命中率=目标比例±0.5pp；同一assignment_key连续10次一致率100%；登录用户跨端一致率≥98%', 'M1起每阶段+扩量后1h'),
    ('CP-04', '埋点完整性', '8类事件上报成功率≥99.5%；release_id/category/batch_id/version/bucket_id携带率100%', '每阶段进入前'),
    ('CP-05', '性能门槛', '移动端LCP P75≤2.20s；模块收起态高度≤96px；图片WebP覆盖≥95%；弱网3G可交互≤4s', '每阶段进入前'),
    ('CP-06', '回滚演练', 'V0兜底配置预置；品类×版本回切演练通过；演练记录≤7天内；生效≤5min', '每阶段进入前'),
]
E2ES = [
    ('E2E-01', '商详入口→首屏渲染→信任模块曝光', '移动端首屏无白屏；模块位置在价格区下方；release_id/version正确', '入口可用性'),
    ('E2E-02', 'V1图标→tooltip→关闭', '三枚图标齐全；tooltip文案与法务稿一致；不影响加购按钮', '纯图标版交互'),
    ('E2E-03', 'V2证据卡→质检报告浮层→关闭', '报告编号/日期/机构正确；浮层可关闭；不遮挡加购栏', '图文版核心链路'),
    ('E2E-04', 'V3折叠卡→展开→证书大图→收起', '展开状态事件正确；证书大图可缩放；收起后模块高度≤96px', '可展开版交互'),
    ('E2E-05', '证据卡→加购→提交订单→沙箱支付', '订单金额=商品价×数量−适用优惠；模块不改变价格/券/库存', '交易链路隔离'),
    ('E2E-06', '登录用户跨端访问', '同一user_id在App/小程序/H5命中同版本，跨端一致率≥98%', '跨端一致性'),
    ('E2E-07', '品类批次扩量复访', 'B1/B2/B3命中用户扩量后仍在目标覆盖桶；长期对照桶95~99持续V0', '分桶稳定性'),
    ('E2E-08', '回滚后复访', '回切后10次抽样均命中V0；异常SKU证据不再展示；无缓存残留', '回滚有效性'),
]
EXS = [
    ('EX-01', '报告元数据接口超时800ms', '自动重试1次；仍失败时V2/V3降级为V1图标版，不阻塞商详渲染', '证据服务降级'),
    ('EX-02', '证书图片CDN返回403/503', '隐藏失败图片并显示占位；失败率>5%触发回滚评估', '素材降级'),
    ('EX-03', '法务状态变更为资质暂停', '对应SKU模块≤5min隐藏；同证据类型批量核对；不展示过期证明', '合规熔断'),
    ('EX-04', '分流配置推送失败', '命中率偏差>0.5pp即告警；冻结当前比例；异常用户回V0', '分流熔断'),
    ('EX-05', '埋点延迟>15min', '停止扩量决策；技术护栏继续监控；恢复后补校验再评估', '观测降级'),
    ('EX-06', '支付网关5xx', '订单保留待支付30min可重试；不重复扣款；触发交易护栏评估', '支付降级'),
]
EVENTS = [
    ('pdp_view', '商详页浏览', 'release_id/category/batch_id/version/bucket_id/sku_id/device_type/channel', '页面加载完成'),
    ('trust_module_impression', '信任模块曝光', 'version/evidence_id/sku_id/position/render_status', '模块可视≥50%且≥1s'),
    ('trust_badge_click', '信任图标点击', 'version/badge_type/evidence_id/sku_id', '点击图标或tooltip入口'),
    ('trust_report_open', '质检报告打开', 'version/report_id/sku_id/open_duration', '报告浮层打开'),
    ('trust_certificate_view', '证书大图查看', 'version/cert_id/sku_id/zoom_action', '证书图片查看或缩放'),
    ('add_cart', '加购', 'sku_id/quantity/price/version/bucket_id', '加购成功'),
    ('submit_order', '提交订单', 'order_id/order_amount/version/bucket_id', '订单提交成功'),
    ('pay_success', '支付成功', 'order_id/pay_amount/pay_channel/version/bucket_id', '支付回调成功'),
]
MILESTONES = [
    ('2025-11-28 18:00', '版本与文案冻结', 'V1/V2/V3样式、C1证据包、埋点与实验配置冻结'),
    ('2025-12-01 18:00', '数据看板就绪', '版本×品类×批次实时监控、护栏告警与样本量看板上线'),
    ('2025-12-02 10:00~12:00', '前端隐藏发布', '信任模块容器与三套feature flag发布；线上0流量'),
    ('2025-12-02 14:00~12-03 10:00', 'S0白名单验证', '白名单300账号；CP-01~06首轮；回滚演练'),
    ('2025-12-03 10:00', 'M1 10%实验曝光', 'B1四版本等分；24h冒烟'),
    ('2025-12-04 10:00', 'M2 40%实验曝光', 'B1四版本等分72h；达到样本量下限'),
    ('2025-12-07 16:00', '期中分析与版本决策', '输出z检验/置信区间/新奇效应；选定默认发布版本'),
    ('2025-12-08 10:00', 'R1 B1 50%放量', '胜出版本V2进入B1 50%'),
    ('2025-12-09 10:00', 'R2 B1 80%+B2 30%', 'B2法务/素材门禁后接入'),
    ('2025-12-11 10:00', 'R3 B1/B2 100%+B3 30%', 'B3食品合规终审后接入'),
    ('2025-12-13 10:00', 'R4全品类95%覆盖', '保留5%长期对照桶；圣诞峰值前观察'),
    ('2025-12-15~12-21', '圣诞峰值观察', '只做监控与应急；不做非修复类变更'),
    ('2025-12-22', '整体复盘', '核对增量、护栏、投诉与V3后续优化输入'),
]
DEPENDENCIES = [
    ('增长运营', '发布负责人', 'A', '发布决策/扩量批准/期中版本拍板/回滚拍板', '2025-11-28 18:00前签发发布单'),
    ('产品', '商详产品经理', 'R', '模块交互、版本边界、验收口径', '2025-11-28 12:00前冻结需求'),
    ('法务合规', '法务与资质审核组', 'R', f'{LEGAL_REVIEW_ITEMS}项审查：{TOTAL_SKUS}个SKU证据包+3版本×6类目文案；食品类终审', 'B1 2025-11-28；B2 2025-12-08；B3 2025-12-10 18:00'),
    ('内容运营', '内容素材组', 'R', f'{CONTENT_ASSET_TOTAL}项衍生素材：V1图标12+V2图文84+V3详情88', 'B1全部2025-11-28；后续按批次'),
    ('前端', 'App/小程序前端组', 'R', '3套feature flag、模块容器、降级逻辑、性能预算', '2025-12-02 10:00发布窗口'),
    ('后端/配置中心', '证据与配置后端组', 'R', '4个证据接口、bucket服务、SKU级隐藏与回切接口', '2025-12-01 12:00前预置V0兜底'),
    ('数据', '增长数据组', 'R', '8类埋点校验、样本量看板、z检验复核、实时护栏', '2025-12-01 18:00前看板上线'),
    ('QA', '质量组', 'R', 'CP/E2E/EX执行与发布签字', '2025-12-03 10:00前S0签字'),
    ('客服', '客服中心', 'C', '信任凭证咨询话术、投诉归集与升级链路', '2025-12-08前完成话术'),
]

# ============ 机械勾稽断言 ============
assert ELIGIBLE_UV == 158400 and ELIGIBLE_PV == 221760
assert TOTAL_CATEGORY_UV == ELIGIBLE_UV
assert BATCH_UV == {'B1': 72000, 'B2': 28200, 'B3': 58200}
assert TOTAL_SKUS == 42 and CERT_COUNT == 34 and EVIDENCE_FILE_COUNT == 118
assert LEGAL_REVIEW_ITEMS == 60 and CONTENT_ASSET_TOTAL == 184
assert REQUIRED_N_PER_ARM == 21104 and MIN_TEST_DAYS == 3
assert M1_PER_ARM_DAILY == 1800 and M2_PER_ARM_DAILY == 7200
assert PER_ARM_SAMPLE == 23400 and TOTAL_EXPERIMENT_ENROLLMENT == 93600 and TEST_CANDIDATE_EXPOSURE == 70200
for v, rows in DAILY_NOVELTY.items():
    assert sum(x[1] for x in rows) == PER_ARM_SAMPLE
    assert sum(x[2] for x in rows) == VERSION_METRICS[v]['pay_orders']
assert abs(PRIMARY['rate_a'] - 0.05282051282051282) < 1e-12
assert abs(PRIMARY['rate_b'] - 0.04799145299145299) < 1e-12
assert abs(PRIMARY['diff'] - 0.004829059829059824) < 1e-12
assert abs(PRIMARY['z'] - 2.3875115882686577) < 1e-9
assert abs(PRIMARY['p'] - 0.01696286797188784) < 1e-9
assert abs(PRIMARY['ci_low'] - 0.0008649405004312423) < 1e-9
assert abs(PRIMARY['ci_high'] - 0.008793179157688406) < 1e-9
assert abs(NOVELTY_DECAY_PP - (-0.002777777777777785)) < 1e-12
assert abs(STEADY_UPLIFT - 0.00375) < 1e-12
assert [r['cum_uv'] for r in ROLLOUT_ROWS] == [36000, 132120, 235320, 300960]
assert POST_DECISION_EXPOSURE == 704400 and POST_DECISION_PV == 986160
assert TOTAL_CANDIDATE_EXPOSURE == 774600 and TOTAL_CANDIDATE_PV == 1084440
assert abs(EXPOSURE_DAY_EQUIVALENTS - 4.890151515151516) < 1e-12
assert abs(RAW_PROJECTED_ORDERS - 3401.589743589743) < 1e-9
assert abs(CONSERVATIVE_PROJECTED_ORDERS - 2641.5) < 1e-9
assert abs(CONSERVATIVE_PROJECTED_GMV - 755469.0) < 1e-6
assert len(VERSIONS) == 4 and len(CATEGORIES) == 6 and len(KPIS) == 8 and len(EVENTS) == 8
assert len(CPS) == 6 and len(E2ES) == 8 and len(EXS) == 6 and len(MILESTONES) == 13
assert len(ROLLBACK_CHAIN) == 7 and len(DEPENDENCIES) == 9


def r2(x):
    return round(x + 1e-9, 2)


def pct(x, digits=1):
    return f'{x * 100:.{digits}f}%'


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
    fill_sheet(ws, title, ['项目', '内容'], rows, [24, 122])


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


# ============ 附件01 信任背书版本与证据资产清单 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '版本设计矩阵'
fill_sheet(ws, f'{BRAND} · 附件01 {MODULE}版本设计矩阵',
           ['版本', '模块形态', '核心交互', '性能负担', '主要风险', '发布角色'], VERSION_DESIGN,
           [8, 46, 38, 28, 34, 24])
section_table(ws, '版本角色与冻结状态', ['版本', '名称', '冻结/上线时间', '发布角色', '说明'], VERSIONS,
              [8, 20, 18, 30, 78])
section_table(ws, '全局移动端约束', ['项目', '内容'], [
    ('全局约束', GLOBAL_MOBILE),
    ('适用范围', f'移动端流量占比{MOBILE_SHARE * 100:.0f}%；PC Web仅5%。'),
    ('验收口径', 'CP-05：LCP P75≤2.20s、模块收起态高度≤96px、WebP覆盖≥95%、弱网3G可交互≤4s。')],
    [22, 122])
ws = wb.create_sheet('SKU证据资产')
rows = []
for cid, cat, uv, skus, batch, cert_type, cert_n, reason in CATEGORIES:
    rows.append((cat, batch, skus, skus, skus, cert_type, cert_n, skus * 2 + cert_n, reason))
rows.append(('合计', '—', TOTAL_SKUS, QUALITY_REPORT_COUNT, GENUINE_AUTH_COUNT, '—', CERT_COUNT, EVIDENCE_FILE_COUNT, '42SKU×2基础证据+34份适用认证=118份'))
fill_sheet(ws, '42个核心SKU证据资产勾稽（总计118份）',
           ['品类', '批次', 'SKU数', '质检报告', '正品授权/链路证明', '第三证据类型', '第三证据份数', '证据文件合计', '分批理由'],
           rows, [14, 8, 8, 10, 16, 28, 12, 12, 60])
ws = wb.create_sheet('素材与审查工作量')
rows = [(v, typ, n, basis, due) for v, typ, n, basis, due in CONTENT_ASSETS]
rows.append(('合计', '衍生素材', CONTENT_ASSET_TOTAL, '12+84+88', '按版本与批次分批交付'))
fill_sheet(ws, '内容运营衍生素材工作量（总计184项）',
           ['版本', '素材类型', '数量', '计算口径', '就绪时限'], rows,
           [18, 28, 10, 42, 42])
section_table(ws, '法务审查工作量', ['项目', '数量', '口径'], [
    ('SKU证据包', TOTAL_SKUS, '每个核心SKU1包，包含质检报告、正品授权/链路证明与适用认证'),
    ('版本×类目文案', 18, '3个候选版本×6类目'),
    ('审查事项合计', LEGAL_REVIEW_ITEMS, '42+18=60项')],
    [26, 12, 82])
save(wb, ATT, '附件01_信任背书版本与证据资产清单.xlsx')

# ============ 附件02 品类分批与跨团队联动排期 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '品类分批顺序'
rows = [(c[4], c[1], f'{c[2]:,}', c[3], c[5], c[7]) for c in CATEGORIES]
rows.append(('合计', '全品类', f'{TOTAL_CATEGORY_UV:,}', TOTAL_SKUS, '—', 'B1→B2→B3；顺序按证据就绪度与合规风险而非单纯UV'))
fill_sheet(ws, '品类分批上线顺序（B1纸尿裤+洗护→B2玩具+出行→B3奶粉+辅食）',
           ['批次', '品类', 'eligible UV/日', 'SKU数', '第三证据类型', '分批理由'], rows,
           [8, 14, 14, 8, 30, 76])
section_table(ws, '批次流量勾稽', ['批次', '品类构成', 'eligible UV/日', '占全量PDP UV'], [
    ('B1', '纸尿裤+洗护', f'{BATCH_UV["B1"]:,}', pct(BATCH_UV['B1'] / ELIGIBLE_UV)),
    ('B2', '玩具+出行装备', f'{BATCH_UV["B2"]:,}', pct(BATCH_UV['B2'] / ELIGIBLE_UV)),
    ('B3', '奶粉+辅食', f'{BATCH_UV["B3"]:,}', pct(BATCH_UV['B3'] / ELIGIBLE_UV)),
    ('合计', '6品类', f'{ELIGIBLE_UV:,}', '100.0%')],
    [10, 28, 18, 18])
ws = wb.create_sheet('跨团队依赖排期')
rows = [(team, owner, raci, duty, deadline) for team, owner, raci, duty, deadline in DEPENDENCIES]
fill_sheet(ws, '跨团队联动依赖与就绪时限（法务/内容/前端为硬门禁）',
           ['团队', '责任角色', 'RACI', '依赖事项', '就绪时限'], rows,
           [18, 24, 10, 84, 46])
ws = wb.create_sheet('发布窗口与里程碑')
rows = [(ms, item, desc) for ms, item, desc in MILESTONES]
fill_sheet(ws, '发布窗口与里程碑（代码发布走周二/周四窗口；配置扩量每日10:00；紧急回滚不限窗口）',
           ['时间', '事项', '内容/产出'], rows, [24, 26, 96])
save(wb, ATT, '附件02_品类分批与跨团队联动排期.xlsx')

# ============ 附件03 流量基线与渐进放量计划 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '流量基线'
rows = [
    ('商详页日均UV', f'{BASELINE_UV:,}', '2025-11-01~11-23剔除双11峰值后的稳健均值'),
    ('排除口径', '员工账号+风控观察名单+监测机器人+固定链路巡检', f'排除率{EXCLUDE_RATE * 100:.0f}%'),
    ('eligible UV/日', f'{ELIGIBLE_UV:,}', f'{BASELINE_UV:,}×(1-{EXCLUDE_RATE * 100:.0f}%)'),
    ('PV/UV', f'{PV_PER_UV}', '商详页人均页面浏览次数'),
    ('eligible PV/日', f'{ELIGIBLE_PV:,}', f'{ELIGIBLE_UV:,}×{PV_PER_UV}'),
    ('设备结构', 'iOS 34%/Android 37%/小程序17%/移动H5 7%/PC 5%', f'移动端合计{MOBILE_SHARE * 100:.0f}%'),
    ('登录用户占比', f'{LOGGED_IN_SHARE * 100:.0f}%', '登录用户用user_id分流'),
    ('匿名device_id覆盖率', f'{ANON_DEVICE_COVERAGE * 100:.1f}%', '匿名用户用device_id分流'),
    ('客单价AOV', f'{AOV:.0f}元', '近30日商详归因支付订单均值'),
]
fill_sheet(ws, '商详页流量基线与统计口径', ['项目', '取值', '说明'], rows, [32, 48, 78])
ws = wb.create_sheet('样本量推导')
rows = [
    ('基线转化率假设', pct(BASELINE_CONV_ASSUMPTION, 1), '商详UV→支付成功订单'),
    ('MDE', f'+{MDE * 100:.1f}pp', '希望检测的最小绝对提升'),
    ('显著性水平', 'α=0.05双侧', 'z检验'),
    ('检验功效', 'power=80%', '1-β'),
    ('每版本所需样本', f'{REQUIRED_N_PER_ARM:,} UV', '两比例z检验公式，程序重算'),
    ('M2每版本日入组', f'{M2_PER_ARM_DAILY:,} UV/日', '72,000×40%÷4'),
    ('实验时长下限', f'{MIN_TEST_DAYS}天', 'ceil(21,104/7,200)=3天'),
    ('M2单版本实际样本', f'{TEST_STAGE_ROWS[1]["per_arm_total"]:,} UV', '72h实际入组，高于下限'),
    ('M1+M2单版本累计样本', f'{PER_ARM_SAMPLE:,} UV', '含24h冒烟样本'),
]
fill_sheet(ws, '多版本对比样本量推导（α/功效/MDE可复算）', ['项目', '取值', '说明'], rows, [32, 24, 86])
ws = wb.create_sheet('实验期分流')
rows = [(r['stage'], r['window'], r['label'], r['days'], f"{r['share'] * 100:.0f}%",
         f"{r['enrolled_daily']:,}", f"{r['per_arm_daily']:,}", f"{r['per_arm_total']:,}", r['note']) for r in TEST_STAGE_ROWS]
fill_sheet(ws, '多版本实验期分流（B1内V0/V1/V2/V3等分）',
           ['阶段', '时间窗', '口径', '天数', '实验曝光比例', '日入组UV', '每版本日UV', '每版本累计UV', '说明'],
           rows, [8, 34, 18, 8, 14, 12, 12, 14, 48])
section_table(ws, '实验期汇总结论', ['项目', '内容'], [
    ('总入组UV', f'{TOTAL_EXPERIMENT_ENROLLMENT:,} UV=4×{PER_ARM_SAMPLE:,}。'),
    ('候选版本曝光', f'V1/V2/V3合计{TEST_CANDIDATE_EXPOSURE:,} UV；V0对照{TEST_CONTROL_SAMPLE:,} UV。'),
    ('分流一致性', 'M1=00~09、M2扩为00~39；enrolled内二次哈希等分；扩量不重洗M1用户。')],
    [24, 120])
ws = wb.create_sheet('放量矩阵')
rows = []
for r in ROLLOUT_ROWS:
    cov = r['coverage']
    rows.append((r['stage'], r['window'], r['days'], pct(cov['B1'], 0), pct(cov['B2'], 0), pct(cov['B3'], 0),
                 f"{r['daily_by_batch']['B1']:,}", f"{r['daily_by_batch']['B2']:,}", f"{r['daily_by_batch']['B3']:,}",
                 f"{r['daily_uv']:,}", f"{r['cum_uv']:,}", r['gate']))
fill_sheet(ws, '品类批次渐进放量矩阵（胜出版本V2）',
           ['阶段', '时间窗', '天数', 'B1覆盖', 'B2覆盖', 'B3覆盖', 'B1日UV', 'B2日UV', 'B3日UV', '合计日UV', '阶段累计UV', '门禁'],
           rows, [8, 34, 8, 10, 10, 10, 12, 12, 12, 12, 14, 54])
section_table(ws, '放量曝光勾稽', ['项目', '内容'], [
    ('R1~R4累计V2曝光', f'{POST_DECISION_EXPOSURE:,} UV/{POST_DECISION_PV:,} PV。'),
    ('含实验候选版本总曝光', f'{TOTAL_CANDIDATE_EXPOSURE:,} UV/{TOTAL_CANDIDATE_PV:,} PV，折合{EXPOSURE_DAY_EQUIVALENTS:.2f}个全量PDP日。'),
    ('长期对照', 'R4起95%覆盖V2，95~99桶5%持续V0至2025-12-21，用于增量复核。')],
    [24, 120])
save(wb, ATT, '附件03_流量基线与渐进放量计划.xlsx')

# ============ 附件04 版本效果期中对比数据 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '版本核心指标'
rows = []
for v, m in VERSION_METRICS.items():
    rows.append((v, m['name'], f"{m['sample']:,}", f"{m['interactions']:,}", pct(m['interactions'] / m['sample'], 1),
                 f"{m['add_cart']:,}", pct(m['add_cart'] / m['sample'], 1), f"{m['pay_orders']:,}",
                 pct(m['pay_orders'] / m['sample'], 2), f"{m['lcp']:.2f}s", pct(m['render_fail'], 2)))
fill_sheet(ws, '期中多版本核心指标（样本=23,400 UV/版本）',
           ['版本', '名称', '样本UV', '互动次数', '互动率', '加购人数', '加购率', '支付订单', 'E2E支付转化', 'LCP P75', '渲染失败率'],
           rows, [8, 20, 12, 12, 10, 12, 10, 12, 14, 10, 12])
ws = wb.create_sheet('显著性检验')
rows = []
for name, t in PAIR_TESTS.items():
    rows.append((name, pct(t['rate_a'], 2), pct(t['rate_b'], 2), f"{t['diff'] * 100:+.3f}pp",
                 f"{t['z']:.2f}", f"{t['p']:.4f}", f"{t['ci_low'] * 100:+.3f}pp~{t['ci_high'] * 100:+.3f}pp"))
fill_sheet(ws, '两比例z检验与95%置信区间（主比较=V2 vs V0）',
           ['比较', '前组转化率', '后组转化率', '绝对差', 'z值', 'p值', '95%CI'], rows,
           [16, 14, 14, 12, 10, 10, 26])
section_table(ws, '统计判读', ['项目', '内容'], [
    ('主比较', f'V2 vs V0：+{PRIMARY["diff"] * 100:.3f}pp，z={PRIMARY["z"]:.2f}，p={PRIMARY["p"]:.4f}，95%CI +{PRIMARY["ci_low"] * 100:.3f}pp~+{PRIMARY["ci_high"] * 100:.3f}pp，达到α=0.05双侧显著。'),
    ('版本间差异', 'V2 vs V3差+0.098pp，z=0.48，p=0.6331，差异不显著；V2因LCP更低、渲染失败率更低、法务与内容依赖更轻而胜出。'),
    ('多重比较约束', 'V2 vs V0为预先登记主比较；其余比较用于诊断，不单独作为放量决策。')],
    [24, 120])
ws = wb.create_sheet('新奇效应观察')
rows = []
for v, items in DAILY_NOVELTY.items():
    for label, n, orders in items:
        rows.append((v, label, f'{n:,}', orders, pct(orders / n, 2)))
fill_sheet(ws, '分段转化率与新奇效应观察窗',
           ['版本', '观察窗', '样本UV', '支付订单', 'E2E支付转化'], rows,
           [8, 18, 12, 12, 14])
section_table(ws, '新奇效应判读', ['项目', '内容'], [
    ('V2首日→第三日', f'{pct(V2_D1_RATE, 2)}→{pct(V2_D3_RATE, 2)}，回落{NOVELTY_DECAY_PP * 100:.2f}pp，存在轻微新奇效应。'),
    ('第三日仍高于对照', f'V2第三日{pct(V2_D3_RATE, 2)} vs V0第三日{pct(V0_D3_RATE, 2)}，稳态差+{STEADY_UPLIFT * 100:.3f}pp。'),
    ('放量估算口径', f'放量收益不使用全期+{PRIMARY["diff"] * 100:.3f}pp激进口径，而使用第三日+{STEADY_UPLIFT * 100:.3f}pp保守口径。')],
    [24, 120])
save(wb, ATT, '附件04_版本效果期中对比数据.xlsx')

# ============ 附件05 护栏指标与回滚手册 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '护栏指标阈值'
rows = [(k, typ, scope, base, gran, warn, rb, act) for k, typ, scope, base, gran, warn, rb, act in KPIS]
fill_sheet(ws, '信任背书模块护栏指标双层阈值（按品类×版本监控）',
           ['KPI', '类型', '口径', '基线', '采集粒度', '告警线（冻结扩量+30min评估）', '回滚线（立即回滚评估）', '动作'],
           rows, [18, 12, 46, 12, 10, 46, 44, 28])
ws = wb.create_sheet('回滚触发与SLA')
rows = [(item, cond, exec_) for item, cond, exec_ in ROLLBACK_RULES]
fill_sheet(ws, '回滚触发条件、粒度与SLA', ['项目', '触发条件/规则', '执行要求'], rows, [26, 92, 66])
ws = wb.create_sheet('回滚操作链')
rows = [(t, step, action, owner) for t, step, action, owner in ROLLBACK_CHAIN]
fill_sheet(ws, '回滚操作链（告警→冻结→确认→决策→回切→验证→通报）',
           ['时点', '环节', '操作', '责任方'], rows, [14, 20, 94, 26])
section_table(ws, '演练与复盘要求', ['项目', '内容'], [
    ('演练机制', 'S0与R4前各演练1次；V0兜底、SKU级隐藏、证据类型熔断、CDN刷新与验证脚本全链路通过。'),
    ('验证留痕', '每次扩量/冻结/回滚均记录决策人、时间、触发指标、品类批次、影响UV、涉及SKU与恢复结果。'),
    ('复盘机制', '任一告警或回滚在2h内出初判，24h内出复盘；修复后从S0重新进入。')],
    [22, 122])
save(wb, ATT, '附件05_护栏指标与回滚手册.xlsx')

# ============ 交付物：商详页信任背书模块多版本上线与放量方案 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '发布总览'
kv_sheet(ws, f'{BRAND} · {PAGE}{MODULE}多版本上线与放量方案（{RELEASE_NO}）', [
    ('发布对象', f'{PAGE}价格区下方{MODULE}；展示质检报告、正品保障与适用品类认证（含纸尿裤母婴A类认证）。'),
    ('版本范围', 'V0现行分散信息版为对照与回滚基线；V1纯图标版/V2图文版/V3可展开详情版参与B1多版本实验；期中决策后V2为默认发布版本，V1保留为降级兜底，V3暂缓全量。'),
    ('实验窗口', 'M1 2025-12-03 10:00→12-04 10:00（B1 10%）→M2 12-04 10:00→12-07 10:00（B1 40%）；12-07 16:00期中决策。'),
    ('放量窗口', 'R1 12-08 B1 50%→R2 12-09 B1 80%+B2 30%→R3 12-11 B1/B2 100%+B3 30%→R4 12-13全品类95%，5%长期对照至12-21。'),
    ('流量口径', f'商详日均UV{BASELINE_UV:,}，排除12%→eligible UV{ELIGIBLE_UV:,}/日，PV/UV{PV_PER_UV}→eligible PV{ELIGIBLE_PV:,}/日；移动端{MOBILE_SHARE * 100:.0f}%。'),
    ('期中结论', f'V2 E2E={pct(PRIMARY["rate_a"], 2)} vs V0={pct(PRIMARY["rate_b"], 2)}，+{PRIMARY["diff"] * 100:.3f}pp，z={PRIMARY["z"]:.2f}，p={PRIMARY["p"]:.4f}，95%CI +{PRIMARY["ci_low"] * 100:.3f}pp~+{PRIMARY["ci_high"] * 100:.3f}pp。'),
    ('保守收益', f'以第三日稳态差+{STEADY_UPLIFT * 100:.3f}pp估算，R1~R4累计{POST_DECISION_EXPOSURE:,} UV对应增量≈{CONSERVATIVE_PROJECTED_ORDERS:,.0f}单/≈{CONSERVATIVE_PROJECTED_GMV / 10000:.2f}万元。'),
    ('回滚目标', 'V0；按品类×版本最小单元回滚，配置生效≤5min、全端验证≤30min；确认误导宣传或资质失效立即回滚。'),
])
ws = wb.create_sheet('版本设计与决策')
fill_sheet(ws, '版本设计矩阵', ['版本', '模块形态', '核心交互', '性能负担', '主要风险', '发布角色'], VERSION_DESIGN,
           [8, 46, 38, 28, 34, 24])
section_table(ws, '期中版本决策', ['维度', '结论'], [
    ('转化效果', f'V2最高：E2E {pct(PRIMARY["rate_a"], 2)}；相对V0提升{(PRIMARY["diff"] / PRIMARY["rate_b"]) * 100:.1f}%。'),
    ('显著性', f'V2 vs V0 z={PRIMARY["z"]:.2f}、p={PRIMARY["p"]:.4f}，通过双侧α=0.05。'),
    ('与V3差异', 'V2 vs V3仅+0.098pp、p=0.6331，转化差异不显著。'),
    ('性能与风险', 'V2 LCP 2.12s、渲染失败率0.22%；V3 LCP 2.31s、渲染失败率0.35%，且详情文案法务依赖更重。'),
    ('最终决策', 'V2默认全量；V1作为接口或素材异常时的降级兜底；V3暂缓全量，待性能优化与法务文案复核后再评估。')],
    [24, 122])
ws = wb.create_sheet('品类批次与依赖')
fill_sheet(ws, '品类分批上线顺序', ['批次', '品类', 'eligible UV/日', 'SKU数', '第三证据类型', '分批理由'],
           [(c[4], c[1], f'{c[2]:,}', c[3], c[5], c[7]) for c in CATEGORIES],
           [8, 14, 14, 8, 30, 76])
section_table(ws, '跨团队依赖与就绪时限', ['团队', '责任角色', 'RACI', '依赖事项', '就绪时限'],
              [(team, owner, raci, duty, deadline) for team, owner, raci, duty, deadline in DEPENDENCIES],
              [18, 24, 10, 84, 46])
ws = wb.create_sheet('渐进放量计划')
rows = []
for r in ROLLOUT_ROWS:
    cov = r['coverage']
    rows.append((r['stage'], r['window'], r['days'], pct(cov['B1'], 0), pct(cov['B2'], 0), pct(cov['B3'], 0),
                 f"{r['daily_uv']:,}", f"{r['cum_uv']:,}", r['gate']))
fill_sheet(ws, '品类批次渐进放量矩阵', ['阶段', '时间窗', '天数', 'B1覆盖', 'B2覆盖', 'B3覆盖', '合计日UV', '阶段累计UV', '门禁'],
           rows, [8, 34, 8, 10, 10, 10, 14, 14, 66])
section_table(ws, '实验期与样本量', ['项目', '内容'], [
    ('实验期', 'M1 B1 10%×1天+M2 B1 40%×3天；enrolled内四版本等分。'),
    ('样本量', f'MDE +0.6pp、α=0.05双侧、power=80%时每版本需{REQUIRED_N_PER_ARM:,} UV；M2每版本日入组{M2_PER_ARM_DAILY:,}，实验时长下限{MIN_TEST_DAYS}天；实际每版本{PER_ARM_SAMPLE:,} UV。'),
    ('曝光勾稽', f'R1~R4 V2累计{POST_DECISION_EXPOSURE:,} UV；含实验候选版本总曝光{TOTAL_CANDIDATE_EXPOSURE:,} UV，折合{EXPOSURE_DAY_EQUIVALENTS:.2f}个全量PDP日。')],
    [24, 122])
ws = wb.create_sheet('期中对比与收益')
rows = []
for v, m in VERSION_METRICS.items():
    rows.append((v, m['name'], f"{m['sample']:,}", pct(m['interactions'] / m['sample'], 1),
                 pct(m['add_cart'] / m['sample'], 1), f"{m['pay_orders']:,}", pct(m['pay_orders'] / m['sample'], 2),
                 f"{m['lcp']:.2f}s", pct(m['render_fail'], 2)))
fill_sheet(ws, '期中多版本核心指标', ['版本', '名称', '样本UV', '互动率', '加购率', '支付订单', 'E2E支付转化', 'LCP P75', '渲染失败率'],
           rows, [8, 20, 12, 10, 10, 12, 14, 10, 12])
section_table(ws, '显著性与置信区间', ['比较', '绝对差', 'z值', 'p值', '95%CI'],
              [(name, f"{t['diff'] * 100:+.3f}pp", f"{t['z']:.2f}", f"{t['p']:.4f}",
                f"{t['ci_low'] * 100:+.3f}pp~{t['ci_high'] * 100:+.3f}pp") for name, t in PAIR_TESTS.items()],
              [16, 14, 10, 10, 28])
section_table(ws, '新奇效应与保守收益', ['项目', '内容'], [
    ('新奇效应', f'V2首日{pct(V2_D1_RATE, 2)}→第三日{pct(V2_D3_RATE, 2)}，回落0.28pp；第三日仍比V0高+{STEADY_UPLIFT * 100:.3f}pp。'),
    ('激进口径', f'全期+{PRIMARY["diff"] * 100:.3f}pp对应R1~R4增量≈{RAW_PROJECTED_ORDERS:,.0f}单/≈{RAW_PROJECTED_GMV / 10000:.2f}万元，仅作上限参考。'),
    ('保守口径', f'第三日+{STEADY_UPLIFT * 100:.3f}pp对应R1~R4增量≈{CONSERVATIVE_PROJECTED_ORDERS:,.0f}单/≈{CONSERVATIVE_PROJECTED_GMV / 10000:.2f}万元，作为发布收益口径。')],
    [24, 122])
ws = wb.create_sheet('护栏与回滚预案')
rows = [(k, typ, scope, base, gran, warn, rb, act) for k, typ, scope, base, gran, warn, rb, act in KPIS]
fill_sheet(ws, '护栏指标双层阈值', ['KPI', '类型', '口径', '基线', '采集粒度', '告警线', '回滚线', '动作'],
           rows, [18, 12, 46, 12, 10, 46, 44, 28])
section_table(ws, '回滚触发条件、粒度与SLA', ['项目', '触发条件/规则', '执行要求'],
              [(item, cond, exec_) for item, cond, exec_ in ROLLBACK_RULES], [26, 92, 66])
section_table(ws, '回滚操作链', ['时点', '环节', '操作', '责任方'],
              [(t, step, action, owner) for t, step, action, owner in ROLLBACK_CHAIN],
              [14, 20, 94, 26])
ws = wb.create_sheet('验收与异常预案')
rows = [(cp, name, crit, timing) for cp, name, crit, timing in CPS]
fill_sheet(ws, '分阶段校验点CP-01~06', ['门禁', '名称', '通过标准', '执行时点'], rows,
           [8, 24, 94, 32])
section_table(ws, '端到端路径断言E2E-01~08', ['断言', '链路路径', '断言标准', '验证目的'],
              [(e, path, assert_, purpose) for e, path, assert_, purpose in E2ES],
              [8, 48, 84, 26])
section_table(ws, '异常注入用例EX-01~06', ['用例', '注入故障', '预期降级行为', '验证目的'],
              [(e, fault, expect, purpose) for e, fault, expect, purpose in EXS],
              [8, 36, 90, 24])
section_table(ws, '埋点事件字典', ['事件名', '中文名', '必备字段', '触发口径'],
              [(event, cn, fields, trigger) for event, cn, fields, trigger in EVENTS],
              [26, 18, 90, 42])
ws = wb.create_sheet('跨团队RACI与里程碑')
rows = [(ms, item, desc) for ms, item, desc in MILESTONES]
fill_sheet(ws, '里程碑时间轴', ['时间', '事项', '内容/产出'], rows, [24, 26, 96])
section_table(ws, '跨团队RACI与就绪时限', ['团队', '责任角色', 'RACI', '依赖事项', '就绪时限'],
              [(team, owner, raci, duty, deadline) for team, owner, raci, duty, deadline in DEPENDENCIES],
              [18, 24, 10, 84, 46])
save(wb, DEL, '商详页信任背书模块多版本上线与放量方案.xlsx')

# ============ stats.json ============
stats = OrderedDict([
    ('release_no', RELEASE_NO), ('brand', BRAND), ('page', PAGE), ('module', MODULE),
    ('christmas_peak', CHRISTMAS_PEAK),
    ('traffic', OrderedDict([
        ('baseline_uv_per_day', BASELINE_UV), ('exclude_rate', EXCLUDE_RATE),
        ('eligible_uv_per_day', ELIGIBLE_UV), ('pv_per_uv', PV_PER_UV),
        ('eligible_pv_per_day', ELIGIBLE_PV), ('mobile_share', MOBILE_SHARE),
        ('device_split', {k: v for k, v in DEVICE_SPLIT}),
        ('channel_split', {k: v for k, v in CHANNEL_SPLIT}),
        ('logged_in_share', LOGGED_IN_SHARE), ('anon_device_coverage', ANON_DEVICE_COVERAGE),
        ('cross_end_consistency_target', CROSS_END_CONSISTENCY_TARGET), ('aov', AOV),
    ])),
    ('categories', OrderedDict([
        ('count', len(CATEGORIES)), ('sku_total', TOTAL_SKUS),
        ('daily_uv', {c[1]: c[2] for c in CATEGORIES}),
        ('batch_uv', dict(BATCH_UV)), ('batch_order', ['B1', 'B2', 'B3']),
    ])),
    ('evidence_assets', OrderedDict([
        ('quality_reports', QUALITY_REPORT_COUNT), ('genuine_auth_docs', GENUINE_AUTH_COUNT),
        ('applicable_certificates', CERT_COUNT), ('evidence_file_total', EVIDENCE_FILE_COUNT),
        ('legal_review_items', LEGAL_REVIEW_ITEMS), ('content_asset_total', CONTENT_ASSET_TOTAL),
    ])),
    ('versions', OrderedDict([
        ('ids', [v[0] for v in VERSIONS]), ('control', 'V0'), ('fallback', 'V1'),
        ('winner', 'V2'), ('deferred', 'V3'),
    ])),
    ('experiment', OrderedDict([
        ('baseline_conversion_assumption', BASELINE_CONV_ASSUMPTION), ('mde', MDE),
        ('alpha', ALPHA), ('power', POWER), ('required_n_per_arm', REQUIRED_N_PER_ARM),
        ('m1_per_arm_daily', M1_PER_ARM_DAILY), ('m2_per_arm_daily', M2_PER_ARM_DAILY),
        ('min_test_days', MIN_TEST_DAYS), ('per_arm_sample', PER_ARM_SAMPLE),
        ('total_enrollment', TOTAL_EXPERIMENT_ENROLLMENT), ('candidate_exposure', TEST_CANDIDATE_EXPOSURE),
        ('stage_rows', TEST_STAGE_ROWS),
    ])),
    ('midterm', OrderedDict([
        ('version_metrics', VERSION_METRICS),
        ('pair_tests', PAIR_TESTS),
        ('v2_vs_v0_diff_pp', round(PRIMARY['diff'] * 100, 4)),
        ('v2_vs_v0_z', round(PRIMARY['z'], 4)), ('v2_vs_v0_p', round(PRIMARY['p'], 6)),
        ('v2_vs_v0_ci95_pp', [round(PRIMARY['ci_low'] * 100, 4), round(PRIMARY['ci_high'] * 100, 4)]),
        ('novelty_decay_pp', round(NOVELTY_DECAY_PP * 100, 4)),
        ('steady_uplift_pp', round(STEADY_UPLIFT * 100, 4)),
    ])),
    ('rollout', OrderedDict([
        ('stages', ROLLOUT_ROWS), ('post_decision_exposure_uv', POST_DECISION_EXPOSURE),
        ('post_decision_exposure_pv', POST_DECISION_PV),
        ('total_candidate_exposure_uv', TOTAL_CANDIDATE_EXPOSURE),
        ('total_candidate_exposure_pv', TOTAL_CANDIDATE_PV),
        ('exposure_day_equivalents', round(EXPOSURE_DAY_EQUIVALENTS, 4)),
        ('raw_projected_orders', round(RAW_PROJECTED_ORDERS, 2)),
        ('raw_projected_gmv', round(RAW_PROJECTED_GMV, 2)),
        ('conservative_projected_orders', round(CONSERVATIVE_PROJECTED_ORDERS, 2)),
        ('conservative_projected_gmv', round(CONSERVATIVE_PROJECTED_GMV, 2)),
        ('final_coverage', 0.95), ('holdout', 0.05),
    ])),
    ('guardrails', OrderedDict([
        ('kpi_count', len(KPIS)), ('kpis', [k[0] for k in KPIS]),
        ('control_e2e', round(CONTROL_E2E, 8)), ('e2e_warn', round(E2E_WARN, 8)),
        ('e2e_rollback', round(E2E_ROLLBACK, 8)),
        ('rollback_target', 'V0'), ('effect_sla_min', 5), ('verify_sla_min', 30),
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
      '; per_arm', PER_ARM_SAMPLE, '; post_exposure', POST_DECISION_EXPOSURE,
      '; v2-uplift-pp', round(PRIMARY['diff'] * 100, 3),
      '; conservative_orders', round(CONSERVATIVE_PROJECTED_ORDERS, 1))
