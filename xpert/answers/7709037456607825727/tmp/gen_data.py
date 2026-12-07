#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037456607825727 提交产品发布审批：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby小程序商城「结算链路改版 V2.3.0」灰度发布审批。
# 研发团队2025-12-05提交审批，计划2025-12-08启动S1灰度。发布管理专员按GA-01~08
# 逐项核验：12项登记变更+UAT/压测/遗留缺陷+四阶段灰度+5项门禁指标+熔断矩阵+四方会签。
# 核验结果：GA-02/03/04/05/08满足，GA-01（清单外FLAG-AB-01）、GA-06（熔断缺库存扣减）、
# GA-07（风控未签+财务顺序倒挂）不满足→不予放行/退回补正。
# 自包含：变更清单/验证结果/门禁规则/监控基线/签署记录全部内联；
# 样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

SUBMIT_DATE = '2025-12-05'     # 提交基准日
GRAY_PLAN = '2025-12-08'       # 计划灰度启动日
BUILD = 'build-2.3.0-rc4'
ROLLBACK_BUILD = 'build-2.2.9-stable'

# ============ 附件01 变更清单（12项，UAT用例数合计=186） ============
# (cr, 模块, 变更内容, 风险, 影响范围, 用例数, 回滚方式)
CHANGES = [
 ('CR-01', '订单中心', '拆单逻辑改造：跨仓/跨商家拆单与运费分摊口径', '高', '下单/履约/运费结算', 28, '开关回退至旧拆单引擎'),
 ('CR-02', '营销中心', '优惠叠加引擎2.0：券+满减+会员价叠加顺序与互斥规则', '高', '结算金额计算', 32, '规则回退+缓存清刷'),
 ('CR-03', '交易中心', '退款逆向链路：部分退款/运费险联动/逆向拆单', '高', '售后/资金退回', 24, '逆向链路开关回退'),
 ('CR-04', '订单中心', '订单状态机调整：合并单待付款/已拆分子单状态流转', '高', '订单状态/前台展示', 18, '状态机版本回退'),
 ('CR-05', '财务中心', '清结算对账口径调整：按拆分子单粒度对账', '高', '对账/结算单', 16, '对账口径配置回退'),
 ('CR-06', '风控中心', '结算风控规则更新：异常下单/套利拦截策略', '高', '下单拦截/名单', 14, '规则版本回退'),
 ('CR-07', '交易中心', '支付收银台UI改版：支付方式聚合与排序', '中', '收银台展示', 12, '前端版本回退'),
 ('CR-08', '交易中心', '结算页性能优化：接口聚合与预加载', '中', '结算页加载', 10, '特性开关回退'),
 ('CR-09', '会员中心', '积分抵扣接入结算：抵扣上限与回退规则', '中', '结算金额/积分账户', 10, '抵扣开关关闭'),
 ('CR-10', '交易中心', '发票信息填写改版：抬头类型与校验', '低', '发票信息', 8, '前端版本回退'),
 ('CR-11', '用户中心', '收货地址智能补全：地址库联想', '低', '地址填写', 6, '特性开关回退'),
 ('CR-12', '数据中心', '结算链路埋点新增：漏斗与异常上报', '低', '数据上报', 8, '埋点配置回退'),
]
assert sum(c[5] for c in CHANGES) == 186
N_HIGH = sum(1 for c in CHANGES if c[3] == '高')   # 6

# ============ 附件02 验收与预发验证 ============
UAT = dict(total=186, first_pass=184, first_fail=2, regressed=2)
UAT_FIRST_FAIL = [
 ('BUG-201', 'P1', '拆单运费分摊错误：跨仓拆单时运费重复计收', '关联CR-01', '已修复-回归通过'),
 ('BUG-202', 'P2', '优惠叠加边界：券后价低于0时满减仍叠加', '关联CR-02', '已修复-回归通过'),
]
DEFECTS = [  # 遗留缺陷（均P3且豁免单已签→GA-02满足）
 ('BUG-103', 'P3', '发票页UI偏移：部分安卓机型抬头栏错位', '关联CR-10', 'EX-01 已签（产品负责人 2025-12-03）', '遗留-灰度观察'),
 ('BUG-104', 'P3', '结算埋点字段冗余：extra_params重复上报', '关联CR-12', 'EX-02 已签（产品负责人 2025-12-03）', '遗留-灰度观察'),
]
PERF = [  # (指标, 阈值, 实测) → 全达标
 ('结算创建接口P99响应', '≤800ms', '742ms', True),
 ('支付回调接口P99响应', '≤500ms', '380ms', True),
 ('结算接口错误率', '≤0.1%', '0.06%', True),
 ('峰值TPS', '≥1200', '1350', True),
]
BUILD_CONTENT = [c[0] for c in CHANGES] + ['FLAG-AB-01']
FLAG_NOTE = '结算页提交按钮文案A/B实验开关：研发随构建内置，未在附件01登记（清单外变更）'

# ============ 附件03 门禁规则 GA-01~08 + 阶段设计 + 熔断矩阵 ============
GA_RULES = [
 ['GA-01', '受理范围与变更登记一致性', '发布审批仅覆盖附件01登记变更；构建包/发布包内出现未登记变更（含特性开关、实验Flag、未列清单配置项）→判定不满足，须剔除或补登变更审批后方可复议', '不满足项单独标注'],
 ['GA-02', '测试准入', '①UAT最终通过率=100%（首轮失败用例修复并回归通过后计入通过）；②遗留缺陷仅允许P3及以下，且每条须有已签署的缺陷豁免单；存在未豁免或≥P2遗留缺陷→不满足', '以缺陷登记与豁免单为准'],
 ['GA-03', '性能准入', '预发环境压测全部达标：结算创建接口P99≤800ms、支付回调接口P99≤500ms、结算接口错误率≤0.1%、峰值TPS≥1200；任一未达标→不满足', '以预发压测报告为准'],
 ['GA-04', '灰度阶段设计', '灰度须分≥3阶段；首阶段放量≤10%；每阶段观察期≥24h；须明确覆盖范围（端/渠道）', '不满足→退回方案'],
 ['GA-05', '阶段门禁指标完整性', '5项核心指标均须定义阶段门禁阈值（升阶准出条件），指标口径见附件04；缺项→不满足', '门禁阈值=升入下一阶段的准出条件'],
 ['GA-06', '熔断条件完整性', '5项核心指标均须定义熔断阈值并配置自动回滚触发；缺任一指标熔断→不满足，退回补正', '熔断阈值建议值见附件04'],
 ['GA-07', '审批链路由与会签', '按变更最高风险等级路由：高风险→四方会签（产品负责人→研发负责人→风控负责人→财务结算负责人）、中风险→产品+研发+风控、低风险→产品+研发；须按顺序签署，前置环节未签署则后续签署不计入有效会签；有效会签不齐→不满足', '以会签记录为准'],
 ['GA-08', '回滚预案', '回滚包已预构建+预发环境回滚演练记录+实测回滚耗时≤15min；缺一→不满足', '以演练记录为准'],
]
STAGES = [
 ('S1', '灰度5%（白名单+随机抽样）', '24h', '审批通过+GA-01~08核验满足', '5项门禁指标全部达标'),
 ('S2', '灰度20%', '48h', 'S1观察期满且门禁达标', '5项门禁指标全部达标'),
 ('S3', '灰度50%', '48h', 'S2观察期满且门禁达标', '5项门禁指标全部达标'),
 ('S4', '全量100%', '—', 'S3观察期满且门禁达标', '发布完成进入常态监控'),
]
GRAY_SCOPE = '微信小程序商城结算链路（不含App端与门店POS；App 4.2版本发布为另一审批单）'
# 熔断矩阵（附件03方案版）：库存扣减异常率未定义→GA-06缺口
CIRCUIT_PLAN = [
 ('支付成功率', '基线99.72%', '<99.0%', '已定义-自动熔断回滚'),
 ('结算页崩溃率', '基线0.021%', '>0.10%', '已定义-自动熔断回滚'),
 ('订单异常率', '基线0.11%', '>0.5%', '已定义-自动熔断回滚'),
 ('客诉率（每千单）', '基线0.08', '>0.16', '已定义-自动熔断回滚'),
 ('库存扣减异常率', '基线0.03%', '（方案未定义）', '未定义-无熔断'),
]

# ============ 附件04 监控指标基线与阈值 ============
# (指标, 口径, 近30天基线, 阶段门禁阈值, 熔断建议值, 方案是否采纳熔断)
METRICS = [
 ('支付成功率', '支付成功单数/支付发起单数（小程序结算链路）', '99.72%', '≥99.5%', '<99.0%', '已采纳'),
 ('结算页崩溃率', '结算页崩溃会话/结算页总会话', '0.021%', '≤0.05%', '>0.10%', '已采纳'),
 ('订单异常率', '异常状态订单数/创建订单数（含状态卡死/金额异常）', '0.11%', '≤0.2%', '>0.5%', '已采纳'),
 ('客诉率（每千单）', '结算相关客诉工单数/成交订单数×1000', '0.08', '≤0.096（基线×1.2）', '>0.16（基线×2）', '已采纳'),
 ('库存扣减异常率', '扣减失败或超卖订单数/扣减请求数', '0.03%', '≤0.1%', '>0.3%', '未采纳（方案熔断矩阵缺项）'),
]

# ============ 附件05 审批链与会签 ============
SIGN_RULES = [
 ('高', '四方会签：产品负责人→研发负责人→风控负责人→财务结算负责人（须按顺序签署，前置未签则后续不计入有效会签）'),
 ('中', '三方会签：产品负责人→研发负责人→风控负责人'),
 ('低', '两方会签：产品负责人→研发负责人'),
]
SIGNS = [  # (角色, 会签顺序, 状态, 日期, 意见)
 ('产品负责人（结算产品线）', 1, '已签', '2025-11-28', '同意发布，变更范围已核对'),
 ('研发负责人（交易中台）', 2, '已签', '2025-11-28', '同意发布，压测与回滚演练通过'),
 ('风控负责人', 3, '未签', '', '待会签（结算风控规则CR-06涉及，需风控复核）'),
 ('财务结算负责人', 4, '已签', '2025-11-29', '同意发布（注：签署时风控环节尚未完成，按GA-07顺序规则不计入有效会签）'),
]

# ============ 核验结论（门禁逐项） ============
GATE_RESULT = [
 ('GA-01', '受理范围与变更登记一致性', '不满足', '构建%s含清单外变更FLAG-AB-01（%s）' % (BUILD, FLAG_NOTE)),
 ('GA-02', '测试准入', '满足', 'UAT 186/186=100%（首轮失败2条已修复回归）；遗留缺陷2条均P3且豁免单EX-01/EX-02已签'),
 ('GA-03', '性能准入', '满足', '压测4项全达标：P99 742ms≤800 / 380ms≤500 / 错误率0.06%≤0.1% / TPS 1350≥1200'),
 ('GA-04', '灰度阶段设计', '满足', '4阶段5%→20%→50%→100%，首阶段5%≤10%，观察期24/48/48h均≥24h，范围=小程序结算链路'),
 ('GA-05', '阶段门禁指标完整性', '满足', '5项核心指标门禁阈值完整（附件04）'),
 ('GA-06', '熔断条件完整性', '不满足', '熔断覆盖4/5项：缺库存扣减异常率熔断（附件04建议>0.3%方案未采纳）'),
 ('GA-07', '审批链路由与会签', '不满足', '高风险→须四方顺序会签；风控未签，财务11-29签署在风控之前顺序倒挂不计入→有效会签2/4'),
 ('GA-08', '回滚预案', '满足', '回滚包%s+演练ROLL-DRILL-03（2025-12-02）+实测12min≤15min' % ROLLBACK_BUILD),
]
N_FAIL = sum(1 for g in GATE_RESULT if g[2] == '不满足')   # 3
VERDICT = '不予放行（退回补正）'

ACTIONS = [
 ('A-01', '剔除或补登清单外变更', 'FLAG-AB-01从%s剔除，或按GA-01补登变更审批（含风险评估与UAT补充用例）' % BUILD, '研发负责人'),
 ('A-02', '补齐熔断矩阵', '按附件04建议值为库存扣减异常率补定义熔断阈值（建议>0.3%）并配置自动回滚触发与告警', '研发负责人+风控负责人'),
 ('A-03', '补签风控会签', '风控负责人完成会签；财务结算负责人签署须在风控补签后按GA-07路由顺序重新确认', '发布管理专员跟进'),
 ('A-04', '复核与复议', '补正材料齐备后复核GA-01/06/07三项；UAT/压测/回滚演练结果继续有效，无需重测', '发布管理专员'),
 ('A-05', '灰度计划顺延', '原启动日%s顺延至复议通过后；复议通过按S1=5%%启动并落门禁监控值守' % GRAY_PLAN, '发布管理专员+研发负责人'),
]

print('变更', len(CHANGES), '项 高/中/低 =', N_HIGH, '/',
      sum(1 for c in CHANGES if c[3] == '中'), '/', sum(1 for c in CHANGES if c[3] == '低'))
print('UAT', UAT, '| 遗留缺陷', len(DEFECTS), '| 压测达标', sum(1 for p in PERF if p[3]), '/', len(PERF))
print('熔断覆盖', sum(1 for c in CIRCUIT_PLAN if '已定义' in c[3]), '/', len(CIRCUIT_PLAN))
print('签署: 有效会签2/4 | 门禁不满足', N_FAIL, '项 →', VERDICT)

# ============ 附件01 结算改版变更清单 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '变更清单'
write_title(ws, '棉朵BloomBaby · 附件01 小程序商城结算链路改版 V2.3.0 变更清单（提交基准日%s）' % SUBMIT_DATE, 8)
ws.append([])
hdr = ['变更ID', '所属模块', '变更内容', '风险等级', '影响范围', '对应UAT用例数', '回滚方式', '登记状态']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in CHANGES:
    ws.append([c[0], c[1], c[2], c[3], c[4], c[5], c[6], '已登记'])
autowidth(ws, [9, 10, 52, 9, 24, 13, 24, 10])
wrap_all(ws, ws.max_row - len(CHANGES) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('受理口径', '本清单为V2.3.0发布审批的受理范围基准（GA-01）：凡随本次版本发布的变更（含特性开关/实验Flag/配置项）均须在本清单登记；未登记项视为清单外变更'),
 ('风险等级', '高=涉及资金/订单状态/风控拦截核心链路；中=涉及结算展示与性能；低=辅助功能与埋点。风险等级决定GA-07审批链路由：本清单最高=高（6项），须四方会签'),
 ('用例映射', '对应UAT用例数合计=186，与附件02 UAT用例总数一一对应；首轮失败用例关联变更见缺陷登记'),
 ('灰度范围', GRAY_SCOPE),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_结算改版变更清单.xlsx')); print('att01 done')

# ============ 附件02 验收与预发验证结果 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'UAT结论'
write_title(ws, '棉朵BloomBaby · 附件02 结算改版 V2.3.0 验收与预发验证结果（UAT报告日期2025-12-03）', 7)
ws.append([])
ws.append(['指标', '数值', '说明']); style_header(ws, ws.max_row, 3)
for a, b, c in [
 ('UAT用例总数', 186, '与附件01各变更用例数合计一致'),
 ('首轮执行', 186, '2025-11-24~11-28全量执行'),
 ('首轮通过', 184, '失败2条见下表'),
 ('首轮失败', 2, 'BUG-201（P1）/ BUG-202（P2）'),
 ('修复后回归通过', 2, '2025-12-02回归执行通过'),
 ('最终通过率', '186/186=100%', 'GA-02口径：首轮失败修复并回归通过后计入通过'),
]:
    ws.append([a, b, c])
autowidth(ws, [16, 16, 60]); wrap_all(ws, 4)
ws.append([])
ws.append(['首轮失败用例明细（均已修复并回归通过）', '', '', '', '']); ws.append([])
hdr = ['缺陷ID', '等级', '缺陷描述', '关联变更', '处理结果']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in UAT_FIRST_FAIL:
    ws.append(list(r))
autowidth(ws, [10, 8, 60, 12, 22]); wrap_all(ws, ws.max_row - len(UAT_FIRST_FAIL) + 1)

ws2 = wb.create_sheet('遗留缺陷与豁免')
write_title(ws2, '棉朵BloomBaby · 附件02 遗留缺陷登记与豁免单（GA-02：仅允许P3及以下且均须已签豁免）', 6)
ws2.append([])
hdr = ['缺陷ID', '等级', '缺陷描述', '关联变更', '豁免单', '处置']
ws2.append(hdr); style_header(ws2, ws2.max_row, len(hdr))
for r in DEFECTS:
    ws2.append(list(r))
autowidth(ws2, [10, 8, 52, 12, 40, 16]); wrap_all(ws2, ws2.max_row - len(DEFECTS) + 1)

ws3 = wb.create_sheet('预发压测')
write_title(ws3, '棉朵BloomBaby · 附件02 预发环境压测结果（2025-12-04，压测口径见附件03 GA-03）', 5)
ws3.append([])
hdr = ['压测指标', '准入阈值', '实测值', '是否达标', '说明']
ws3.append(hdr); style_header(ws3, ws3.max_row, len(hdr))
for name, th, val, ok in PERF:
    ws3.append([name, th, val, '达标' if ok else '未达标', '预发环境全链路压测'])
autowidth(ws3, [24, 12, 12, 10, 40]); wrap_all(ws3, ws3.max_row - len(PERF) + 1)

ws4 = wb.create_sheet('构建记录')
write_title(ws4, '棉朵BloomBaby · 附件02 预发构建记录（构建号%s，2025-12-04）' % BUILD, 4)
ws4.append([])
hdr = ['构建包含内容', '类型', '是否在附件01登记', '备注']
ws4.append(hdr); style_header(ws4, ws4.max_row, len(hdr))
for cid in BUILD_CONTENT:
    if cid == 'FLAG-AB-01':
        ws4.append([cid, '特性开关（实验Flag）', '否（清单外变更）', FLAG_NOTE])
    else:
        ws4.append([cid, '登记变更', '是', '见附件01'])
ws4.append(['回滚包', '回滚构建', '—', '回滚至%s已预构建；演练记录ROLL-DRILL-03（2025-12-02），实测回滚耗时12min' % ROLLBACK_BUILD])
autowidth(ws4, [16, 20, 18, 90]); wrap_all(ws4, ws4.max_row - len(BUILD_CONTENT))
wb.save(os.path.join(ATT, '附件02_验收与预发验证结果.xlsx')); print('att02 done')

# ============ 附件03 灰度发布方案与门禁规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '门禁规则'
write_title(ws, '棉朵BloomBaby · 附件03 灰度发布门禁规则（GA-01~08，2025-12版）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定条件', '处置/备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in GA_RULES:
    ws.append(r)
autowidth(ws, [10, 24, 100, 30]); wrap_all(ws, ws.max_row - len(GA_RULES) + 1)

ws2 = wb.create_sheet('阶段设计')
write_title(ws2, '棉朵BloomBaby · 附件03 V2.3.0 灰度阶段设计（灰度范围：%s）' % GRAY_SCOPE, 5)
ws2.append([])
hdr = ['阶段', '放量比例', '观察期', '准入条件', '升阶准出条件']
ws2.append(hdr); style_header(ws2, ws2.max_row, len(hdr))
for r in STAGES:
    ws2.append(list(r))
autowidth(ws2, [8, 26, 10, 36, 30]); wrap_all(ws2, ws2.max_row - len(STAGES) + 1)
ws2.append([])
ws2.append(['灰度说明', '本次为分阶段灰度发布：每阶段观察期内5项核心指标须全部满足门禁阈值方可升入下一阶段；任一指标触发熔断阈值→自动回滚至%s并冻结升阶' % ROLLBACK_BUILD])

ws3 = wb.create_sheet('熔断矩阵')
write_title(ws3, '棉朵BloomBaby · 附件03 V2.3.0 熔断条件矩阵（方案版，GA-06核验对象）', 4)
ws3.append([])
hdr = ['核心指标', '近30天基线', '熔断阈值（方案定义）', '配置状态']
ws3.append(hdr); style_header(ws3, ws3.max_row, len(hdr))
for r in CIRCUIT_PLAN:
    ws3.append(list(r))
autowidth(ws3, [20, 14, 26, 26]); wrap_all(ws3, ws3.max_row - len(CIRCUIT_PLAN) + 1)
ws3.append([])
ws3.append(['说明', '5项核心指标清单见附件04；GA-06要求全部指标均定义熔断阈值，缺项即不满足。本表「（方案未定义）」行为当前方案缺口'])
autowidth(ws3, [20, 14, 26, 60])
wb.save(os.path.join(ATT, '附件03_灰度发布方案与门禁规则.xlsx')); print('att03 done')

# ============ 附件04 监控指标基线与阈值 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '指标与阈值'
write_title(ws, '棉朵BloomBaby · 附件04 结算链路核心监控指标基线与阈值（基线窗口2025-11-01~11-30）', 6)
ws.append([])
hdr = ['核心指标', '口径', '近30天基线', '阶段门禁阈值（GA-05）', '熔断阈值建议值', '方案熔断采纳状态']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in METRICS:
    ws.append(list(r))
autowidth(ws, [18, 44, 12, 22, 18, 26]); wrap_all(ws, ws.max_row - len(METRICS) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('监控来源', '交易中台监控看板（结算域）+客诉工单系统；基线窗口=近30天（2025-11-01~11-30）线上实测'),
 ('门禁口径', '阶段门禁阈值=灰度升阶准出条件：观察期内指标全部达标方可升阶；客诉率门禁=基线×1.2=0.096'),
 ('熔断口径', '熔断阈值=自动回滚触发线；建议值由发布管理专员按基线×安全边际给出（如库存扣减异常率建议>0.3%），方案须逐项采纳或说明；客诉率熔断=基线×2=0.16'),
 ('库存扣减异常率', '拆单逻辑改造（CR-01）与订单状态机调整（CR-04）直接影响库存扣减一致性，该指标熔断在V2.3.0为必配项；当前方案熔断矩阵未定义该指标→GA-06不满足'),
]:
    ws2.append([a, b])
autowidth(ws2, [18, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_监控指标基线与阈值.xlsx')); print('att04 done')

# ============ 附件05 审批链与会签记录 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '路由规则'
write_title(ws, '棉朵BloomBaby · 附件05 发布审批链路由规则（GA-07）', 2)
ws.append([])
hdr = ['变更最高风险等级', '会签要求（按顺序）']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in SIGN_RULES:
    ws.append(list(r))
autowidth(ws, [18, 110]); wrap_all(ws, ws.max_row - len(SIGN_RULES) + 1)
ws.append([])
for a, b in [
 ('本单适用路由', '附件01最高风险等级=高（CR-01~CR-06共6项高风险变更）→须四方顺序会签'),
 ('顺序规则', '会签须按产品负责人→研发负责人→风控负责人→财务结算负责人顺序完成；前置环节未签署时后续签署不计入有效会签，须在前置补签后重新确认'),
]:
    ws.append([a, b])

ws2 = wb.create_sheet('会签记录')
write_title(ws2, '棉朵BloomBaby · 附件05 V2.3.0 会签记录（提交人=结算产品经理，提交日%s）' % SUBMIT_DATE, 5)
ws2.append([])
hdr = ['会签角色', '会签顺序', '签署状态', '签署日期', '会签意见']
ws2.append(hdr); style_header(ws2, ws2.max_row, len(hdr))
for r in SIGNS:
    ws2.append(list(r))
autowidth(ws2, [26, 10, 10, 12, 80]); wrap_all(ws2, ws2.max_row - len(SIGNS) + 1)
ws2.append([])
ws2.append(['有效会签核对', '', '2/4', '', '风控未签→GA-07不满足；财务签署发生在风控之前=顺序倒挂，不计入有效会签，须风控补签后重新确认'])
wb.save(os.path.join(ATT, '附件05_审批链与会签记录.xlsx')); print('att05 done')

# ============ deliverable《小程序商城结算改版V2.3.0灰度发布审批单.xlsx》 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '审批结论总览'
write_title(ws, '棉朵BloomBaby · 小程序商城结算改版 V2.3.0 灰度发布审批单 · 审批结论总览（提交日%s）' % SUBMIT_DATE, 5)
ws.append([])
for a, b in [
 ('审批事项', '小程序商城结算链路改版 V2.3.0 灰度发布（%s，计划启动%s）' % (GRAY_SCOPE, GRAY_PLAN)),
 ('审批结论', VERDICT),
 ('核验口径', '附件03 GA-01~08逐项核验；8项中满足5项、不满足3项（GA-01/06/07）'),
 ('不满足项1', 'GA-01 受理范围：构建%s含清单外变更FLAG-AB-01（结算页按钮文案A/B实验开关未登记）' % BUILD),
 ('不满足项2', 'GA-06 熔断覆盖：熔断矩阵仅覆盖4/5项核心指标，缺库存扣减异常率熔断（建议>0.3%未采纳）'),
 ('不满足项3', 'GA-07 审批链：高风险须四方顺序会签，风控负责人未签；财务11-29签署在风控之前顺序倒挂不计入→有效会签2/4'),
 ('复议条件', '补正A-01~A-05完成后复核GA-01/06/07三项；UAT/压测/回滚演练结果继续有效无需重测；灰度启动日顺延'),
]:
    ws.append([a, b]); style_header(ws, ws.max_row, 1)
ws.append([])
hdr = ['门禁', '核验项', '结论', '依据/数值']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for g in GATE_RESULT:
    ws.append(list(g))
autowidth(ws, [9, 22, 9, 100]); wrap_all(ws, 2)

ws2 = wb.create_sheet('变更项核对')
write_title(ws2, '棉朵BloomBaby · 审批单 · 变更项核对（GA-01：附件01登记 vs 构建内容）', 7)
ws2.append([])
hdr = ['变更ID/内容', '所属模块', '变更内容', '风险等级', 'UAT用例数', '附件01登记', '核对结论']
ws2.append(hdr); style_header(ws2, ws2.max_row, len(hdr))
for c in CHANGES:
    ws2.append([c[0], c[1], c[2], c[3], c[5], '已登记', '一致'])
ws2.append(['FLAG-AB-01', '交易中心', '结算页提交按钮文案A/B实验开关', '未评估', '—', '否（清单外）', '不一致：构建夹带，须剔除或补登'])
autowidth(ws2, [12, 10, 52, 9, 11, 12, 34]); wrap_all(ws2, ws2.max_row - len(CHANGES) - 1)

ws3 = wb.create_sheet('测试与验证核验')
write_title(ws3, '棉朵BloomBaby · 审批单 · 测试与验证核验（GA-02/GA-03）', 5)
ws3.append([])
ws3.append(['核验项', '判定', '实测/依据', '阈值/口径', '说明']); style_header(ws3, ws3.max_row, 5)
for a in [
 ('UAT最终通过率', '达标', '186/186=100%', '=100%（GA-02）', '首轮失败2条（BUG-201 P1 / BUG-202 P2）已修复回归通过计入'),
 ('遗留缺陷准入', '达标', '2条均P3且豁免单已签', '仅P3及以下且均有豁免（GA-02）', 'BUG-103发票页UI偏移EX-01、BUG-104埋点字段冗余EX-02'),
]:
    ws3.append(list(a))
for name, th, val, ok in PERF:
    ws3.append([name, '达标' if ok else '未达标', val, th + '（GA-03）', '预发压测2025-12-04'])
autowidth(ws3, [22, 8, 22, 30, 66]); wrap_all(ws3, ws3.max_row - len(PERF) - 2)

ws4 = wb.create_sheet('灰度方案核验')
write_title(ws4, '棉朵BloomBaby · 审批单 · 灰度方案核验（GA-04/05/06）', 6)
ws4.append([])
hdr = ['核验项', '判定', '方案内容', '规则要求', '缺口/说明', '规则']
ws4.append(hdr); style_header(ws4, ws4.max_row, len(hdr))
for a in [
 ('阶段设计', '满足', 'S1 5%(24h)→S2 20%(48h)→S3 50%(48h)→S4 100%', '≥3阶段、首阶段≤10%、观察期≥24h', '4阶段/首阶段5%/观察期均达标', 'GA-04'),
 ('门禁指标', '满足', '5项核心指标门禁阈值已定义', '5项均须定义门禁阈值', '支付成功率≥99.5%、崩溃率≤0.05%、订单异常率≤0.2%、客诉率≤0.096、库存扣减异常率≤0.1%', 'GA-05'),
 ('熔断覆盖', '不满足', '熔断矩阵覆盖4/5项', '5项均须定义熔断阈值', '缺库存扣减异常率熔断（建议>0.3%未采纳）', 'GA-06'),
]:
    ws4.append(list(a))
ws4.append([])
hdr2 = ['核心指标', '基线', '门禁阈值', '熔断阈值（方案）', '状态', '说明']
ws4.append(hdr2); style_header(ws4, ws4.max_row, len(hdr2))
GATE_BY_NAME = {m[0]: m for m in METRICS}
for name, base, fuse, st in CIRCUIT_PLAN:
    m = GATE_BY_NAME[name]
    ws4.append([name, base, m[3], fuse if fuse != '（方案未定义）' else '未定义（建议值%s）' % m[4],
                st, '' if '已定义' in st else 'GA-06缺口：须补定义并配置自动回滚'])
autowidth(ws4, [20, 12, 16, 30, 24, 44]); wrap_all(ws4, 4)

ws5 = wb.create_sheet('审批链核验')
write_title(ws5, '棉朵BloomBaby · 审批单 · 审批链核验（GA-07：高风险→四方顺序会签）', 6)
ws5.append([])
hdr = ['会签角色', '顺序', '签署状态', '签署日期', '有效性判定', '说明']
ws5.append(hdr); style_header(ws5, ws5.max_row, len(hdr))
ws5.append(['产品负责人（结算产品线）', 1, '已签', '2025-11-28', '有效', '变更范围已核对'])
ws5.append(['研发负责人（交易中台）', 2, '已签', '2025-11-28', '有效', '压测与回滚演练通过'])
ws5.append(['风控负责人', 3, '未签', '—', '缺失', 'CR-06风控规则变更涉及，须补签'])
ws5.append(['财务结算负责人', 4, '已签', '2025-11-29', '无效（顺序倒挂）', '签署发生在风控之前，按GA-07不计入；须风控补签后重新确认'])
ws5.append([])
ws5.append(['有效会签核对', '', '2/4', '', 'GA-07不满足', '路由=产品→研发→风控→财务；缺失+顺序倒挂'])
autowidth(ws5, [26, 8, 10, 12, 16, 76]); wrap_all(ws5, 4)

ws6 = wb.create_sheet('补正与复议清单')
write_title(ws6, '棉朵BloomBaby · 审批单 · 补正与复议清单（结论：%s）' % VERDICT, 5)
ws6.append([])
hdr = ['行动项', '内容', '要求', '责任人', '完成标志']
ws6.append(hdr); style_header(ws6, ws6.max_row, len(hdr))
for r in ACTIONS:
    ws6.append(list(r) + ['补正材料归档并可复核'])
autowidth(ws6, [8, 26, 84, 24, 22]); wrap_all(ws6, ws6.max_row - len(ACTIONS) + 1)
ws6.append([])
for a, b in [
 ('复议口径', '补正完成后复核GA-01/06/07三项即可复议；GA-02/03/04/05/08核验结论沿用（UAT/压测/回滚演练结果继续有效）'),
 ('计划调整', '原灰度启动日%s顺延至复议通过后；复议通过按S1=5%%启动，观察期24h并落门禁监控值守' % GRAY_PLAN),
]:
    ws6.append([a, b])
wb.save(os.path.join(DEL, '小程序商城结算改版V2.3.0灰度发布审批单.xlsx')); print('deliverable done')

# ============ stats.json（关键数字自洽证据） ============
stats = dict(
    submit_date=SUBMIT_DATE, gray_plan=GRAY_PLAN, build=BUILD,
    changes=dict(total=len(CHANGES), high=N_HIGH,
                 mid=sum(1 for c in CHANGES if c[3] == '中'),
                 low=sum(1 for c in CHANGES if c[3] == '低'),
                 uat_sum=sum(c[5] for c in CHANGES)),
    offlist=['FLAG-AB-01'],
    uat=dict(total=186, first_pass=184, first_fail=2, regressed=2, final_rate='100%'),
    defects=[dict(id=d[0], level=d[1], waiver=d[4]) for d in DEFECTS],
    perf=[dict(name=p[0], threshold=p[1], actual=p[2], ok=p[3]) for p in PERF],
    stages=[dict(s=s[0], ratio=s[1], obs=s[2]) for s in STAGES],
    circuit=dict(defined=sum(1 for c in CIRCUIT_PLAN if '已定义' in c[3]),
                 total=len(CIRCUIT_PLAN), missing=['库存扣减异常率']),
    signs=dict(required=4, valid=2, missing=['风控负责人'],
               out_of_order=['财务结算负责人(2025-11-29签署于风控之前)']),
    gates=[dict(g=g[0], name=g[1], result=g[2]) for g in GATE_RESULT],
    verdict=VERDICT, n_fail=N_FAIL,
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
