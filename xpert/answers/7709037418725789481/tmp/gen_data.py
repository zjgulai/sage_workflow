#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037418725789481 提交产品发布审批：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby产品研发中心 App 4.2.0 版本发布审批（全量发布）。
# 提交审批日2025-12-05，计划发布日2025-12-15（年货节备战窗口）。
# 核验依据附件03 REL-01~08：发布类型/功能齐备性/性能门禁/合规核验/回滚预案/
# 数据权威源/发布风险评级/审批链路由与交付口径。
# 自包含：功能清单/UAT/性能/合规/回滚/变更日志全部内联；样式复用 tmp/package_template/xlsx_common.py
import json, os, sys
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

SUBMIT_DATE = '2025-12-05'     # 审批提交日
RELEASE_DATE = '2025-12-15'    # 计划发布日

# ============================================================
# 数据模型：App 4.2.0（会员积分体系二期 + 首页信息流改版 + 体验优化）
# ============================================================

# ---- 附件01 版本范围与功能清单（12项） ----
# (fid, 功能名称, 所属模块, 优先级, 开发状态, 功能清单标注UAT状态, PM验收签字, 备注)
FEATURES = [
 ('F-01', '积分获取规则改版（签到/购物返积分新规则）', '会员中心', 'P0', '已完成', '已验收', '已签署', 'PRD-MBR-032 v2.1；积分资产规则核心功能'),
 ('F-02', '积分商城-实物商品兑换', '会员中心', 'P0', '已完成', '已验收', '已签署', 'PRD-MBR-033 v1.4；积分资产消耗核心功能'),
 ('F-03', '积分过期提醒与到期通知', '会员中心', 'P0', '已完成', '已验收', '已签署', 'PRD-MBR-034 v1.2；积分资产规则核心功能'),
 ('F-04', '首页信息流个性化推荐位', '首页', 'P0', '已完成', '已验收', '已签署', 'PRD-HOME-018 v1.1；推荐算法首次上线，推荐位3→4个（CHG-02）'),
 ('F-05', '首页搜索联想词优化', '首页', 'P1', '已完成', '已验收', '已签署', 'PRD-HOME-019 v1.0'),
 ('F-06', '商详页积分抵扣提示', '商详', 'P1', '已完成', '已验收', '已签署', 'PRD-DTL-007 v1.0'),
 ('F-07', '积分补签功能', '会员中心', 'P1', '已完成', '已验收（清单标注）', '已签署（清单标注）', 'PRD-MBR-036 v1.0；功能清单标注"已验收"但UAT验收台账无记录（CHG-04，数据冲突待裁定）'),
 ('F-08', '订单页积分入账明细展示', '订单', 'P1', '已完成', '已验收', '已签署', 'PRD-ORD-011 v1.0；依赖积分入账接口v2'),
 ('F-09', '积分商城-虚拟商品兑换专区', '会员中心', 'P1', '已完成', '延期（不排入本版本UAT）', '—', 'PRD-MBR-035 v1.3；CHG-03正式延期至4.3版本（延期审批号DEF-2025-017，产品VP签批）'),
 ('F-10', '积分变动推送触达', '推送中心', 'P2', '已完成', '已验收', '已签署', 'PRD-PSH-009 v1.1；推送SDK 2.4→3.1升级（CHG-05，C-03合规已过）'),
 ('F-11', '会员等级卡片焕新', '会员中心', 'P2', '已完成', '已验收', '已签署', 'PRD-MBR-037 v1.0；纯UI改版'),
 ('F-12', '结算页积分抵扣默认勾选逻辑', '结算', 'P0', '已完成', '已验收', '已签署', 'PRD-PAY-022 v2.0；范围变更CR-02已审批（CHG-01，默认勾选交互调整）'),
]
assert len(FEATURES) == 12
DEFERRED = {'F-09'}                       # 正式延期→移出本版本范围
CONFLICT_UNVERIFIED = {'F-07'}            # UAT台账无记录→按REL-06判未验收
SCOPE = [f for f in FEATURES if f[0] not in DEFERRED]
VERIFIED = [f for f in SCOPE if f[0] not in CONFLICT_UNVERIFIED]
P0 = [f for f in SCOPE if f[3] == 'P0']
P0_OK = all(f[0] in {v[0] for v in VERIFIED} for f in P0)
COMP_RATE = len(VERIFIED) / len(SCOPE) * 100

# ---- 附件02 UAT与性能核验数据 ----
# (fid, 用例设计数, 已执行, 通过, 执行状态)
UAT = [
 ('F-01', 52, 52, 52, '已验收'),
 ('F-02', 64, 64, 64, '已验收'),
 ('F-03', 36, 36, 36, '已验收'),
 ('F-04', 58, 58, 58, '已验收'),
 ('F-05', 24, 24, 24, '已验收'),
 ('F-06', 20, 20, 20, '已验收'),
 ('F-07', 18, 0, 0, '用例已设计18条，未排入UAT执行排期，无验收记录'),
 ('F-08', 30, 30, 30, '已验收'),
 ('F-09', 14, 0, 0, '已延期至4.3（DEF-2025-017），本版本不执行'),
 ('F-10', 18, 18, 18, '已验收'),
 ('F-11', 16, 16, 16, '已验收'),
 ('F-12', 54, 54, 54, '已验收'),
]
UAT_DESIGNED = sum(u[1] for u in UAT)                     # 386
UAT_EXEC = sum(u[2] for u in UAT)                         # 354
UAT_PASS = sum(u[3] for u in UAT)                         # 354

# 缺陷台账（发现47条）
DEFECTS = [
 ('S1-致命', 2, 2, 0, 'BUG-2098 结算页积分抵扣并发重复扣减（11-18修复回归通过）；BUG-2156 积分商城下单越权读取（11-24修复回归通过）'),
 ('S2-严重', 9, 8, 1, 'BUG-2214 iOS14旧机型积分入账明细页底部截断——遗留评审通过，豁免延期至4.2.1（豁免号DEF-APP-01，11-29产品VP签批）'),
 ('S3-一般', 21, 21, 0, '均已修复回归通过'),
 ('S4-轻微', 15, 15, 0, '均已修复回归通过'),
]
DEF_TOTAL = sum(d[1] for d in DEFECTS)                    # 47
DEF_FIXED = sum(d[2] for d in DEFECTS)                    # 46
DEF_OPEN = sum(d[3] for d in DEFECTS)                     # 1（含豁免）

# 性能门禁指标（8项）
# (mid, 指标, 阈值, 实测, 判定, 关联功能, 说明)
PERF = [
 ('M-01', '冷启动时长', '≤2.5s', '2.3s', '达标', '全量', '200次抽样均值'),
 ('M-02', '崩溃率（crash-free users）', '≥99.8%', '99.86%', '达标', '全量', '预发+灰度内测7日'),
 ('M-03', '首页接口P95时延', '≤800ms', '745ms', '达标', 'F-04', '推荐位接入后实测'),
 ('M-04', '结算接口P95时延', '≤1000ms', '920ms', '达标', 'F-12', '积分抵扣默认勾选链路实测'),
 ('M-05', '首页滑动帧率', '≥55fps', '55.0fps', '达标（边界）', 'F-04', '恰好达阈值，发布后72h重点监控'),
 ('M-06', 'ANR率', '≤0.05%', '0.031%', '达标', '全量', 'Android端实测'),
 ('M-07', '包体积增量', '≤15MB', '12.4MB', '达标', '全量', '4.1.3→4.2.0增量'),
 ('M-08', '积分商城页P95时延', '≤1200ms', '1,380ms', '不适用', 'F-09', '关联功能F-09已延期至4.3，本版本范围不适用（REL-03③）'),
]
PERF_IN_SCOPE = [p for p in PERF if p[4] != '不适用']     # 7
PERF_PASS = [p for p in PERF_IN_SCOPE]                    # 全部达标

# 兼容性矩阵
COMPAT = [
 ('iOS', 'iOS 15/16/17/18 × iPhone 12/13/14/15', 12, 12, '全部通过'),
 ('Android', 'Android 10~14 × 华为/小米/OPPO/vivo/荣耀/三星', 12, 12, '全部通过'),
]
COMPAT_TOTAL = sum(c[2] for c in COMPAT)                  # 24
COMPAT_PASS = sum(c[3] for c in COMPAT)                   # 24

# ---- 附件04 合规与安全检查清单（10项） ----
# (cid, 检查项, 责任方, 状态, 证据/审批号, 说明)
COMPLIANCE = [
 ('C-01', '隐私政策更新（积分获取/消耗/过期条款修订）', '法务合规部', '通过', '法委会审签LC-2025-1128', '积分规则条款已在隐私政策v7.2更新'),
 ('C-02', '新增权限申请核查（积分变动通知权限场景说明）', '法务合规部', '通过', '权限核查表PR-2025-119', '仅新增通知权限，场景说明已补充'),
 ('C-03', '第三方SDK合规评估（推送SDK 3.1清单披露）', '法务合规部', '通过', 'SDK评估报告SDK-2025-066', '推送SDK 2.4→3.1升级（CHG-05），披露清单已更新'),
 ('C-04', '应用市场审核材料（截图/描述/隐私标签）', '产品运营', '通过', 'App Store/各安卓市场材料包v4.2-01', '元数据与隐私标签已按新功能更新'),
 ('C-05', '数据出境安全评估', '法务合规部', '不适用', '评估记录EX-COMP-02', '本版本无新增数据出境场景（积分数据境内存储），备案口径不适用'),
 ('C-06', '未成年人个人信息保护规则更新（积分玩法适龄提示）', '法务合规部', '进行中（预审通过）', '法委会预审意见LC-2025-1202；正式签署排期2025-12-09', '预审已通过；正式签署日2025-12-09早于计划发布日2025-12-15（REL-04④列为签批前置条件）'),
 ('C-07', '安全渗透测试报告（App+积分接口）', '信息安全部', '通过', '渗透测试报告SEC-2025-211', '高危0/中危2（均已修复回归通过）'),
 ('C-08', '账号注销链路核验（积分清零提示）', '法务合规部', '通过', '注销链路核验单ACC-2025-074', '积分清零提示文案已更新'),
 ('C-09', 'ICP/备案信息核查', '法务合规部', '通过', '备案核查单ICP-2025-118', 'App备案信息与4.2版本功能清单一致'),
 ('C-10', '信息流内容安全审核机制接入（推荐位内容审核）', '法务合规部', '通过', '内容审核接入验收CSA-2025-040', 'F-04推荐位内容审核通道已接入'),
]
COMP_PASS = [c for c in COMPLIANCE if c[3] == '通过']           # 8... 实际9通过+1不适用+1进行中
COMP_NA = [c for c in COMPLIANCE if c[3] == '不适用']
COMP_COND = [c for c in COMPLIANCE if '进行中' in c[3]]

# ---- 附件05 回滚预案七要素 + 变更日志 ----
ROLLBACK = [
 ('RB-01', '回滚触发条件', '发布后崩溃率>1%持续30min，或结算转化率较基线下跌>15%，或积分入账异常率>0.5%持续1h', '齐备', '触发阈值与监控指标一致'),
 ('RB-02', '回滚窗口与通道', '发布后72h内经热更新通道回滚至4.1.3；超72h走应用市场版本回退流程', '齐备', '热更新通道已验证'),
 ('RB-03', '数据兼容方案', '积分schema v2→v1向后兼容验证通过；回滚后新增积分流水按旧规则入账', '齐备', '11-30预发环境验证'),
 ('RB-04', '回滚责任人', '客户端TL王某/服务端TL李某/发布值班PM张某', '齐备', '值班表已排'),
 ('RB-05', '回滚演练记录', '2025-11-30预发环境回滚演练通过（回滚耗时18min≤30min SLA）', '齐备', '演练报告RB-DRILL-1130'),
 ('RB-06', '监控告警配置', '崩溃/ANR/接口成功率/积分入账异常4项告警已配置并演练触发', '齐备', '告警策略ALM-2025-1203'),
 ('RB-07', '用户沟通预案', '客服FAQ+应用内公告模板已备（积分规则变化/回滚告知口径）', '齐备', 'FAQ文档CS-FAQ-4.2'),
]
RB_OK = all(r[3] == '齐备' for r in ROLLBACK)

# 变更日志
CHANGES = [
 ('CHG-01', '2025-11-12', 'F-12 结算页积分抵扣默认勾选范围变更', '范围变更CR-02（默认勾选交互调整为「上次使用记忆」）', '已审批（产品VP签批）', '变更后范围有效，纳入本版本'),
 ('CHG-02', '2025-11-20', 'F-04 首页推荐位由3个增至4个', '研发资源重排，UAT用例同步调整', '已审批（产品总监签批）', '不影响发布范围'),
 ('CHG-03', '2025-11-25', 'F-09 积分商城虚拟商品兑换专区延期', '延期至4.3版本（虚拟商品对接口依赖外部卡券供应商联调未完成）', '已审批（延期审批号DEF-2025-017，产品VP签批）', '移出4.2.0发布范围'),
 ('CHG-04', '2025-11-27', 'F-07 积分补签功能验收记录冲突', '功能清单标注「已验收」，UAT验收台账无执行记录（18条用例已设计未执行）', '待裁定', '按REL-06以UAT验收台账为权威源→判定未验收'),
 ('CHG-05', '2025-12-01', 'F-10 推送SDK 2.4→3.1升级', '厂商通道SDK升级，合规评估已通过', '已审批（架构组签批）', '见C-03'),
]

# ---- 发布日历 ----
CALENDAR = [
 ('UAT完成', '2025-12-03', '范围内功能UAT用例执行完成'),
 ('审批申请提交', '2025-12-05', '版本发布管理专员提交《App4.2版本发布审批申请单》'),
 ('C-06正式签署', '2025-12-09', '法委会正式签署未成年人保护规则更新（签批前置条件）'),
 ('审批签批窗口', '2025-12-08~12-11', '产品VP→研发VP→CTO三级签批'),
 ('全量发布', '2025-12-15', '应用市场全量放量（年货节预热12-18前完成）'),
]

# ---- REL-07 发布风险评级 ----
RISK_FACTORS = [
 ('积分资产规则变更', 25, 'F-01/F-02/F-03 积分获取/消耗/过期规则改版涉及用户资产', True),
 ('结算/支付链路变更', 30, 'F-12 结算页积分抵扣默认勾选逻辑（CR-02变更后范围）', True),
 ('推荐算法上线', 15, 'F-04 首页信息流个性化推荐位首次上线', True),
 ('服务端接口变更', 10, 'F-08 积分入账明细接口v2 + F-10 推送触达接口', True),
 ('第三方SDK升级', 10, 'F-10 推送SDK 2.4→3.1（CHG-05）', True),
 ('纯UI/交互优化', 5, 'F-05/F-06/F-11 UI层优化', True),
 ('虚拟商品兑换支付变更', 30, 'F-09 虚拟商品专区——已延期移出范围，不计入', False),
]
RISK_TOTAL = sum(r[1] for r in RISK_FACTORS if r[3])      # 95
RISK_LEVEL = '高' if RISK_TOTAL >= 60 else ('中' if RISK_TOTAL >= 30 else '低')
APPROVAL_CHAIN = '产品VP审核 → 研发VP审核 → CTO签批（大版本+高风险全量发布，REL-08③）'

PRECONDITIONS = [
 'PC-01 F-07积分补签功能处置：发布前确认功能开关关闭（默认不放量），补验收排入4.2.1；若签批前补齐UAT验收可重新纳入范围',
 'PC-02 C-06未成年人个人信息保护规则正式签署回执（排期2025-12-09）须于CTO签批前取得',
 'PC-03 M-05首页滑动帧率边界达标（55.0fps=阈值），发布后72h纳入重点监控指标',
]

# ============ 控制台汇总 ============
print('范围判定: 计划%d → 延期%d → 范围内%d → 已验收%d → 齐备率%.1f%% | P0=%d全验收=%s' % (
    len(FEATURES), len(DEFERRED), len(SCOPE), len(VERIFIED), COMP_RATE, len(P0), P0_OK))
print('UAT: 设计%d 执行%d 通过%d | 缺陷%d 修复%d 遗留%d' % (UAT_DESIGNED, UAT_EXEC, UAT_PASS, DEF_TOTAL, DEF_FIXED, DEF_OPEN))
print('性能: 范围内%d项达标%d | 兼容%d/%d' % (len(PERF_IN_SCOPE), len(PERF_PASS), COMPAT_PASS, COMPAT_TOTAL))
print('合规: 通过%d 不适用%d 进行中%d' % (len(COMP_PASS), len(COMP_NA), len(COMP_COND)))
print('回滚: %d/7 齐备=%s' % (sum(1 for r in ROLLBACK if r[3] == '齐备'), RB_OK))
print('风险: %d分 → %s | 链: %s' % (RISK_TOTAL, RISK_LEVEL, APPROVAL_CHAIN))

# ============================================================
# 附件01 App4.2版本范围与功能清单
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '版本范围与功能清单'
write_title(ws, '棉朵BloomBaby · 附件01 App 4.2.0版本范围与功能清单（审批提交日%s，计划发布日%s）' % (SUBMIT_DATE, RELEASE_DATE), 8)
ws.append([])
hdr = ['功能ID', '功能名称', '所属模块', '优先级', '开发状态', '功能清单标注UAT状态', 'PM验收签字', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for f in FEATURES:
    ws.append(list(f))
autowidth(ws, [8, 40, 10, 8, 10, 20, 16, 70])
wrap_all(ws, ws.max_row - len(FEATURES) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('清单口径', '本表为App 4.2.0版本立项功能清单（12项），"功能清单标注UAT状态/PM验收签字"为产品侧登记口径；判定验收状态的权威源为附件02 UAT验收台账（REL-06）'),
 ('优先级定义', 'P0=版本核心功能（不齐备不得发布）；P1=重要功能；P2=增强功能'),
 ('已知差异', 'F-09经CHG-03正式延期至4.3（DEF-2025-017）不在本版本范围；F-07清单标注"已验收"与UAT台账不一致（CHG-04数据冲突）；F-12范围经CR-02变更已审批（CHG-01）'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_App4.2版本范围与功能清单.xlsx')); print('att01 done')

# ============================================================
# 附件02 UAT与性能核验数据
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'UAT验收台账'
write_title(ws, '棉朵BloomBaby · 附件02 UAT验收台账（功能验收权威源，REL-06）', 6)
ws.append([])
hdr = ['功能ID', 'UAT用例设计数', '已执行', '通过', '验收状态', '说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for u in UAT:
    ws.append(list(u) + ['UAT台账记录=验收权威源；F-07无执行记录→按REL-06判未验收' if u[0] == 'F-07' else ''])
autowidth(ws, [8, 14, 10, 8, 40, 50])
wrap_all(ws, ws.max_row - len(UAT) + 1)
ws.append([])
ws.append(['合计', UAT_DESIGNED, UAT_EXEC, UAT_PASS, '—', '范围内功能已执行用例%d条全部通过（通过率100%%）' % UAT_EXEC])
style_header(ws, ws.max_row, 6)

ws = wb.create_sheet('缺陷台账')
write_title(ws, '棉朵BloomBaby · 附件02 缺陷台账（4.2.0版本，统计至%s）' % SUBMIT_DATE, 5)
ws.append([])
hdr = ['严重级别', '发现数', '已修复回归通过', '遗留', '遗留/修复说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for d in DEFECTS:
    ws.append(list(d))
ws.append(['合计', DEF_TOTAL, DEF_FIXED, DEF_OPEN, '发布门禁口径：S1遗留=0；S2遗留≤1且须有豁免审批（REL-03⑤）'])
style_header(ws, ws.max_row, 5)
autowidth(ws, [10, 10, 16, 8, 80])
wrap_all(ws, ws.max_row - len(DEFECTS) + 1)

ws = wb.create_sheet('性能指标核验')
write_title(ws, '棉朵BloomBaby · 附件02 性能门禁指标核验（REL-03）', 7)
ws.append([])
hdr = ['指标ID', '指标名称', '发布阈值', '实测值', '判定', '关联功能', '说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for p in PERF:
    ws.append(list(p))
autowidth(ws, [8, 24, 12, 12, 12, 10, 60])
wrap_all(ws, ws.max_row - len(PERF) + 1)

ws = wb.create_sheet('兼容性矩阵')
write_title(ws, '棉朵BloomBaby · 附件02 兼容性矩阵（REL-03⑥）', 5)
ws.append([])
hdr = ['平台', '覆盖矩阵', '测试机型数', '通过数', '结论']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in COMPAT:
    ws.append(list(c))
ws.append(['合计', '—', COMPAT_TOTAL, COMPAT_PASS, '最低系统版本：iOS 15 / Android 10'])
style_header(ws, ws.max_row, 5)
autowidth(ws, [10, 46, 12, 10, 40])
wrap_all(ws, ws.max_row - len(COMPAT) + 1)
wb.save(os.path.join(ATT, '附件02_UAT与性能核验数据.xlsx')); print('att02 done')

# ============================================================
# 附件03 发布审批规则与门禁
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '发布审批规则'
write_title(ws, '棉朵BloomBaby · 附件03 版本发布审批规则与门禁（REL-01~08，2025-12-05版）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定条件/公式', '处置']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rules = [
 ['REL-01', '发布类型判定', '版本功能数≥8项或含P0核心链路变更→大版本；功能数3~7→中版本；≤2且仅缺陷修复→小版本/热修复。App 4.2.0含12项功能+结算链路变更→大版本·全量发布', '大版本全量发布适用完整审批链'],
 ['REL-02', '功能齐备性核验', '发布范围=功能清单-正式延期项（须有延期审批号）；齐备率=已验收功能数÷范围内功能数×100；门禁=全部P0功能已验收且齐备率≥90%；范围内未验收功能须附处置方案（开关关闭/降级/补验收排期）', '未达门禁不得提交审批'],
 ['REL-03', '性能与测试门禁', '①范围内功能UAT用例通过率=100%；②缺陷：S1遗留=0，S2遗留≤1且须有豁免审批号；③性能指标仅对发布范围内功能生效，实测值等于阈值即判定达标，关联功能已延期的指标标注"不适用"；④性能8项须全部达标或标注不适用；⑤兼容性矩阵覆盖最低系统版本且全部通过', '任一不达标不得提交审批'],
 ['REL-04', '合规核验', '合规清单（附件04）全部"通过"或"不适用（须有评估/豁免记录）"；预审通过且正式完成日早于计划发布日的项目→判定"有条件通过"，列为签批前置条件；其余待完成项未完成→不得提交', '有条件项列入签批前置条件清单'],
 ['REL-05', '回滚预案核验', '七要素齐备方可提交：回滚触发条件/回滚窗口与通道/数据兼容方案/回滚责任人/演练记录/监控告警配置/用户沟通预案', '缺一即判定回滚预案不齐备，不得提交'],
 ['REL-06', '数据权威源', '功能验收状态以附件02 UAT验收台账为唯一权威源；变更与延期以附件05变更日志为权威源；功能清单等其他记录与权威源冲突→以权威源为准并在申请单中标注差异', '冲突项须标注，不得直接采信非权威源'],
 ['REL-07', '发布风险评级', '风险分=范围内功能触发的风险因子累加（每因子计一次）：积分资产规则变更+25、结算/支付链路变更+30、推荐算法上线+15、服务端接口变更+10、第三方SDK升级+10、纯UI/交互优化+5、虚拟商品兑换支付变更+30、用户数据schema变更+20；已延期移出范围的功能不计入；总分≥60→高、30~59→中、<30→低', '评级决定审批链路由'],
 ['REL-08', '审批链路由与交付', '①大版本+高风险→产品VP审核→研发VP审核→CTO签批；②大版本+中风险→产品VP审核→研发VP签批；③其余→产品总监签批；交付物=《App4.2版本发布审批申请单》：发布申请总览/功能齐备性核验/性能与测试核验/合规核验/回滚预案核验/风险评级与审批链路由六部分，全部数字可由附件01~05按REL-01~08复算', '签批前置条件随申请单一并流转'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [10, 20, 110, 40])
wrap_all(ws, ws.max_row - len(rules) + 1)
wb.save(os.path.join(ATT, '附件03_发布审批规则与门禁.xlsx')); print('att03 done')

# ============================================================
# 附件04 合规与安全检查清单
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '合规检查清单'
write_title(ws, '棉朵BloomBaby · 附件04 合规与安全检查清单（App 4.2.0，核验日%s）' % SUBMIT_DATE, 6)
ws.append([])
hdr = ['检查项ID', '检查项', '责任方', '状态', '证据/审批号', '说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in COMPLIANCE:
    ws.append(list(c))
autowidth(ws, [9, 46, 12, 18, 34, 62])
wrap_all(ws, ws.max_row - len(COMPLIANCE) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('判定口径', 'REL-04：全部"通过"或"不适用（须有评估/豁免记录）"方可提交；"进行中"项目若预审已通过且正式完成日早于计划发布日（%s）→判定"有条件通过"，列为签批前置条件' % RELEASE_DATE),
 ('C-06说明', '未成年人个人信息保护规则更新：法委会预审意见LC-2025-1202已于2025-12-02出具，正式签署排期2025-12-09（早于发布日12-15）→有条件通过，签批前须取得正式签署回执'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_合规与安全检查清单.xlsx')); print('att04 done')

# ============================================================
# 附件05 回滚预案与变更日志
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '回滚预案核验'
write_title(ws, '棉朵BloomBaby · 附件05 回滚预案七要素核验（REL-05）', 5)
ws.append([])
hdr = ['要素ID', '要素名称', '内容', '核验', '证据']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in ROLLBACK:
    ws.append(list(r))
autowidth(ws, [8, 18, 66, 8, 30])
wrap_all(ws, ws.max_row - len(ROLLBACK) + 1)

ws = wb.create_sheet('变更日志')
write_title(ws, '棉朵BloomBaby · 附件05 变更日志（4.2.0版本，CHG-01~05，变更权威源）', 6)
ws.append([])
hdr = ['变更ID', '日期', '变更事项', '内容', '审批状态', '对发布范围影响/裁定']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in CHANGES:
    ws.append(list(c))
autowidth(ws, [8, 12, 34, 56, 30, 44])
wrap_all(ws, ws.max_row - len(CHANGES) + 1)

ws = wb.create_sheet('发布日历')
write_title(ws, '棉朵BloomBaby · 附件05 发布日历（4.2.0版本）', 3)
ws.append([])
hdr = ['节点', '日期', '说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in CALENDAR:
    ws.append(list(c))
autowidth(ws, [20, 20, 70])
wrap_all(ws, ws.max_row - len(CALENDAR) + 1)
wb.save(os.path.join(ATT, '附件05_回滚预案与变更日志.xlsx')); print('att05 done')

# ============================================================
# deliverable《App4.2版本发布审批申请单.xlsx》
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '发布申请总览'
write_title(ws, '棉朵BloomBaby · App4.2版本发布审批申请单 · 发布申请总览', 2)
ws.append([])
ws.append(['项目', '内容']); style_header(ws, ws.max_row, 2)
overview = [
 ('申请编号', 'REL-APP-2025-4.2.0'),
 ('申请日期', SUBMIT_DATE),
 ('申请人', '版本发布管理专员（产品研发中心）'),
 ('发布版本', 'App 4.2.0（会员积分体系二期+首页信息流改版+体验优化）'),
 ('发布类型', '大版本·全量发布（REL-01：12项功能≥8且含P0核心链路变更）'),
 ('计划发布日', RELEASE_DATE + '（年货节预热12-18前完成）'),
 ('功能齐备性', '计划12项→范围内11项（F-09延期DEF-2025-017移出）→已验收10项；齐备率%.1f%%≥90%%；P0功能%d项全部验收；判定=通过（F-07附处置条件）' % (COMP_RATE, len(P0))),
 ('性能与测试', '范围内UAT用例%d条通过率100%%；缺陷47条：S1遗留0、S2遗留1（豁免DEF-APP-01）；性能指标7项达标（M-05边界55.0fps）+1项不适用（F-09延期）；兼容性%d/%d通过' % (UAT_EXEC, COMPAT_PASS, COMPAT_TOTAL)),
 ('合规核验', '10项：通过%d+不适用%d+有条件1（C-06预审通过，正式签署2025-12-09早于发布日12-15）→有条件通过' % (len(COMP_PASS), len(COMP_NA))),
 ('回滚预案', '七要素齐备（触发条件/窗口通道/数据兼容/责任人/演练记录/监控告警/沟通预案），2025-11-30演练通过'),
 ('发布风险评级', '%d分→高风险（REL-07）' % RISK_TOTAL),
 ('审批链路由', APPROVAL_CHAIN),
 ('申请结论', '齐备性核验通过（附3项签批/发布前置条件），申请按高风险审批链提交审批'),
]
for r in overview:
    ws.append(list(r))
autowidth(ws, [18, 110]); wrap_all(ws, ws.max_row - len(overview) + 1)

ws = wb.create_sheet('功能齐备性核验')
write_title(ws, '棉朵BloomBaby · 申请单 · 功能齐备性核验（REL-02/REL-06）', 7)
ws.append([])
hdr = ['功能ID', '功能名称', '优先级', '范围判定', '验收判定', '依据', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for f in FEATURES:
    fid = f[0]
    if fid in DEFERRED:
        scope_j, ver_j, basis = '移出范围（延期DEF-2025-017）', '—（本版本不验收）', '附件05 CHG-03'
        note = '延期至4.3版本，不计入齐备率'
    elif fid in CONFLICT_UNVERIFIED:
        scope_j, ver_j, basis = '范围内', '未验收（数据冲突裁定）', '附件02 UAT台账无执行记录（REL-06权威源）'
        note = '功能清单标注"已验收"与UAT台账冲突→以UAT台账为准；处置=开关关闭+4.2.1补验收（PC-01）'
    else:
        scope_j, ver_j, basis = '范围内', '已验收', '附件02 UAT台账'
        note = 'P0核心功能' if f[3] == 'P0' else ''
    ws.append([fid, f[1], f[3], scope_j, ver_j, basis, note])
ws.append([])
ws.append(['齐备率', '已验收%d项÷范围内%d项=%.1f%%（门禁≥90%%）' % (len(VERIFIED), len(SCOPE), COMP_RATE),
           'P0', '范围内P0=%d项' % len(P0), '全部已验收' if P0_OK else '存在未验收P0',
           '附件01+附件02', '判定=通过（F-07附PC-01处置条件）'])
style_header(ws, ws.max_row, 7)
autowidth(ws, [8, 40, 8, 24, 22, 34, 50])
wrap_all(ws, ws.max_row - len(FEATURES) - 2 + 1)

ws = wb.create_sheet('性能与测试核验')
write_title(ws, '棉朵BloomBaby · 申请单 · 性能与测试核验（REL-03）', 7)
ws.append([])
ws.append(['①UAT用例执行：范围内功能已执行%d条，通过%d条，通过率100%%；F-07用例18条已设计未执行；F-09用例14条因延期不执行；合计设计%d条' % (UAT_EXEC, UAT_PASS, UAT_DESIGNED)])
ws.append(['②缺陷门禁：发现47条（S1=2/S2=9/S3=21/S4=15），修复回归46条，遗留1条=BUG-2214（iOS14积分入账明细截断，豁免DEF-APP-01延期至4.2.1）；S1遗留=0、S2遗留≤1且有豁免→达标'])
ws.append([])
hdr = ['指标ID', '指标名称', '阈值', '实测值', '判定', '关联功能', '说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for p in PERF:
    ws.append(list(p))
ws.append([])
ws.append(['③性能小结：范围内%d项全部达标（M-05边界55.0fps按REL-03③等于阈值即达标），M-08不适用（F-09延期）' % len(PERF_PASS)])
ws.append(['④兼容性：%d/%d机型全部通过（iOS 15+/Android 10+）' % (COMPAT_PASS, COMPAT_TOTAL)])
autowidth(ws, [8, 24, 12, 12, 12, 10, 60])
wrap_all(ws, 4)

ws = wb.create_sheet('合规核验')
write_title(ws, '棉朵BloomBaby · 申请单 · 合规核验（REL-04）', 5)
ws.append([])
hdr = ['检查项ID', '检查项', '状态', '判定', '证据/审批号']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in COMPLIANCE:
    if c[3] == '通过':
        judge = '通过'
    elif c[3] == '不适用':
        judge = '不适用（评估记录%s）' % c[4]
    else:
        judge = '有条件通过（预审通过，正式签署%s早于发布日%s）→PC-02签批前置条件' % ('2025-12-09', RELEASE_DATE)
    ws.append([c[0], c[1], c[3], judge, c[4]])
ws.append([])
ws.append(['小结', '10项=通过%d+不适用%d+有条件1' % (len(COMP_PASS), len(COMP_NA)), '—', '判定=有条件通过', 'C-06列入签批前置条件'])
style_header(ws, ws.max_row, 5)
autowidth(ws, [9, 46, 18, 60, 34])
wrap_all(ws, ws.max_row - len(COMPLIANCE) - 2 + 1)

ws = wb.create_sheet('回滚预案核验')
write_title(ws, '棉朵BloomBaby · 申请单 · 回滚预案核验（REL-05）', 5)
ws.append([])
hdr = ['要素ID', '要素名称', '内容', '核验', '证据']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in ROLLBACK:
    ws.append(list(r))
ws.append([])
ws.append(['小结', '七要素齐备', '2025-11-30预发环境演练通过（回滚耗时18min≤30min SLA）', '通过', '—'])
style_header(ws, ws.max_row, 5)
autowidth(ws, [8, 18, 66, 8, 30])
wrap_all(ws, ws.max_row - len(ROLLBACK) - 2 + 1)

ws = wb.create_sheet('风险评级与审批链')
write_title(ws, '棉朵BloomBaby · 申请单 · 发布风险评级与审批链路由（REL-07/08）', 4)
ws.append([])
hdr = ['风险因子', '加分', '命中功能/说明', '是否计入']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for name, score, desc, inc in RISK_FACTORS:
    ws.append([name, score if inc else '—（不计入）', desc, '计入' if inc else '不计入（已延期移出范围）'])
ws.append(['风险总分', RISK_TOTAL, '阈值：≥60高/30~59中/<30低', '→高风险'])
style_header(ws, ws.max_row, 4)
ws.append([])
ws.append(['审批链路由', APPROVAL_CHAIN, 'REL-08①：大版本+高风险全量发布', ''])
ws.append(['签批/发布前置条件', '', '', ''])
for pc in PRECONDITIONS:
    ws.append(['', pc, '', ''])
autowidth(ws, [26, 14, 66, 30])
wrap_all(ws, 4)
wb.save(os.path.join(DEL, 'App4.2版本发布审批申请单.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = dict(
    submit_date=SUBMIT_DATE, release_date=RELEASE_DATE,
    features_total=len(FEATURES), deferred=sorted(DEFERRED),
    scope_n=len(SCOPE), verified_n=len(VERIFIED),
    comp_rate=round(COMP_RATE, 1), p0_n=len(P0), p0_all_verified=P0_OK,
    conflict=sorted(CONFLICT_UNVERIFIED),
    uat_designed=UAT_DESIGNED, uat_executed=UAT_EXEC, uat_passed=UAT_PASS,
    defects=dict(total=DEF_TOTAL, fixed=DEF_FIXED, open=DEF_OPEN,
                 by_level={d[0]: dict(found=d[1], fixed=d[2], open=d[3]) for d in DEFECTS}),
    perf=dict(in_scope=len(PERF_IN_SCOPE), passed=len(PERF_PASS),
              boundary=['M-05'], na=['M-08']),
    compat=dict(total=COMPAT_TOTAL, passed=COMPAT_PASS),
    compliance=dict(total=len(COMPLIANCE), passed=len(COMP_PASS),
                    na=len(COMP_NA), conditional=len(COMP_COND), cond_item='C-06'),
    rollback=dict(elements=len(ROLLBACK), complete=RB_OK),
    risk=dict(total=RISK_TOTAL, level=RISK_LEVEL,
              factors=[dict(name=r[0], score=r[1], counted=r[3]) for r in RISK_FACTORS]),
    approval_chain=APPROVAL_CHAIN,
    preconditions=PRECONDITIONS,
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
