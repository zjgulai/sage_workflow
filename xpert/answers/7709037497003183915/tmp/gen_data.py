#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037497003183915 跟踪产品开发状态：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby产品研发中心「年货节新品上线专项」，3项目串行：
#   WP-01 商品主数据系统改造 -> WP-02 新品详情页模板引擎 -> WP-03 站内外联跳链路
# 基准日2025-12-19，年货节开卖2026-01-10；里程碑偏差分析+需求变更控制。
# 自包含：项目/里程碑/变更台账/规则/依赖方佐证全部内联；
# 样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys, datetime as dt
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

ASOF = dt.date(2025, 12, 19)          # 判定基准日
CNY = dt.date(2026, 1, 10)            # 年货节开卖日


def D(s):
    return dt.date.fromisoformat(s) if s else None


# ============ 专项项目清单（附件01） ============
# (pid, name, owner, upstream, launch, role, desc)
PROJ = [
 ('WP-01', '商品主数据系统改造', '陈曦', '—', '2025-12-26', '专项源头',
  '新品属性模型重构+批量导入能力：SPU/SKU属性模板、组合套装字段、批量导入校验，为详情页模板提供数据绑定'),
 ('WP-02', '新品详情页模板引擎', '林晚', 'WP-01', '2026-01-02', '专项中游',
  '模块化详情页模板（图文/视频/质检报告模块）、AB版模板、母婴类目专属模板；数据绑定依赖WP-01主数据模型上线'),
 ('WP-03', '站内外联跳链路', '赵航', 'WP-02', '2026-01-08', '专项末端',
  'App/小程序深联跳适配、站外投放渠道H5联跳、全渠道联跳监控；落地页URL依赖WP-02模板产出'),
]
# 依赖链（附件01 第二sheet）
DEPS = [
 ('WP-01', 'WP-02', '详情页模板的数据绑定依赖WP-01主数据模型完成联调（WP-02 M4需WP-01 M4完成后开放）', '强依赖'),
 ('WP-02', 'WP-03', '站内外联跳的落地页URL依赖WP-02模板引擎产出（WP-03 M5全渠道UAT需WP-02上线后联测）', '强依赖'),
 ('WP-03', '年货节开卖', 'WP-03计划上线2026-01-08，距年货节开卖2026-01-10仅2天缓冲', '节点约束'),
]

# ============ 里程碑计划与实际进度（附件02，21条=3×7） ============
# (pid, ms, name, stage, plan, actual, status, note)
MS = [
 # WP-01 商品主数据系统改造（M4联调进行中逾期9天、M5逾期2天；CR-10状态汇报冲突）
 ('WP-01', 'M1', '需求冻结', '立项', '2025-11-07', '2025-11-07', '已完成', ''),
 ('WP-01', 'M2', '数据模型设计评审', '设计', '2025-11-18', '2025-11-21', '已完成', '评审3项待改项已关闭'),
 ('WP-01', 'M3', '历史数据迁移与清洗', '实施', '2025-12-02', '2025-12-06', '已完成', '迁移完成率100%抽检合格率99.2%'),
 ('WP-01', 'M4', 'OMS/WMS接口联调', '联调', '2025-12-10', '', '进行中', 'OMS侧用例通过率60%(18/30)、WMS侧75%；CR-03待评审影响范围'),
 ('WP-01', 'M5', 'UAT验收', '验收', '2025-12-17', '', '未开始', '依赖M4完成'),
 ('WP-01', 'M6', '上线就绪评审', '发布准备', '2025-12-24', '', '未开始', ''),
 ('WP-01', 'M7', '正式上线', '发布', '2025-12-26', '', '未开始', ''),
 # WP-02 新品详情页模板引擎（自身按计划；上游WP-01严重偏差→传导风险；CR-04/11批准→基线重排需求；CR-05待评审→变更未决）
 ('WP-02', 'M1', '需求冻结', '立项', '2025-11-14', '2025-11-14', '已完成', ''),
 ('WP-02', 'M2', '模板组件设计评审', '设计', '2025-11-28', '2025-12-02', '已完成', '12个模板组件评审通过'),
 ('WP-02', 'M3', '前端开发', '实施', '2025-12-12', '2025-12-15', '已完成', '视觉走查通过'),
 ('WP-02', 'M4', '主数据联调', '联调', '2025-12-22', '', '未开始', '联调接口待WP-01 M4完成后开放（附件05）；CR-04已批准扩大范围'),
 ('WP-02', 'M5', 'UAT验收', '验收', '2025-12-29', '', '未开始', 'CR-05待评审、CR-11已批准扩大范围'),
 ('WP-02', 'M6', '上线就绪评审', '发布准备', '2025-12-31', '', '未开始', ''),
 ('WP-02', 'M7', '正式上线', '发布', '2026-01-02', '', '未开始', ''),
 # WP-03 站内外联跳链路（M3阻塞：App4.3发版窗口延迟；M4渠道H5联调提前完成→阶段倒挂；CR-07待评审→变更未决）
 ('WP-03', 'M1', '需求冻结', '立项', '2025-11-21', '2025-11-24', '已完成', ''),
 ('WP-03', 'M2', '链路方案设计（DeepLink）', '设计', '2025-12-05', '2025-12-05', '已完成', '方案评审通过'),
 ('WP-03', 'M3', 'App/小程序深联跳适配开发', '实施', '2025-12-16', '', '阻塞', '依赖App 4.3发版窗口，发版合规审核延迟至12-26（附件05/CR-台账无阻塞登记）'),
 ('WP-03', 'M4', '站外投放渠道H5联调', '联调', '2025-12-30', '2025-12-18', '已完成', '微博/抖音/短信H5 scheme联调全部通过，早于计划12天完成（与App深联跳解耦）'),
 ('WP-03', 'M5', '全渠道UAT', '验收', '2026-01-05', '', '未开始', 'CR-07待评审新增抖音小程序渠道'),
 ('WP-03', 'M6', '上线就绪评审', '发布准备', '2026-01-07', '', '未开始', ''),
 ('WP-03', 'M7', '正式上线', '发布', '2026-01-08', '', '未开始', '距年货节开卖仅2天缓冲'),
]

# ============ 需求变更登记台账（附件03，12条） ============
# (cr, pid, date, ms, type, content, scope_eff, decision, impact)
# scope_eff=里程碑范围影响（DC-06判定输入）：已纳入已完成/已纳入开发范围/扩大未完成范围/不纳入/若批准将扩大/无范围影响
CR = [
 ('CR-01', 'WP-01', '2025-11-25', 'M2 数据模型设计评审', '范围新增',
  '新增"组合套装"属性字段（年货节礼盒组合装售卖需要）', '已纳入M2（已完成）', '已批准',
  '影响M2设计范围，评审当日纳入，M2已于11-21完成'),
 ('CR-02', 'WP-01', '2025-12-01', 'M4 OMS/WMS接口联调', '范围新增',
  '增加渠道分销价签字段', '不纳入', '已驳回',
  '价值不足且不属本期范围，不纳入'),
 ('CR-03', 'WP-01', '2025-12-16', 'M4 OMS/WMS接口联调', '范围变更',
  '批量导入模板新增5项校验规则（必填/枚举/组合唯一性）', '若批准将扩大M4范围（用例30→38）', '待评审',
  '影响M4联调用例范围：评审通过则联调用例由30增至38，预计M4顺延3~5天'),
 ('CR-04', 'WP-02', '2025-12-10', 'M4 主数据联调', '范围新增',
  '详情页新增"质检报告"展示模块（CPC/EN14119证书挂载）', '扩大未完成M4范围（+6条用例）', '已批准',
  '扩大M4联调范围：新增证书字段绑定联调用例6条，须重排M4计划'),
 ('CR-05', 'WP-02', '2025-12-17', 'M5 UAT验收', '范围变更',
  '模板AB测试增加1个对照组（共3组）', '若批准将扩大M5范围（+12条用例）', '待评审',
  '影响M5验收范围：评审通过则UAT用例增加12条，预计M5顺延2天'),
 ('CR-06', 'WP-02', '2025-12-08', 'M3 前端开发', '范围变更',
  '旧版详情模板兼容回退预案（模板切换失败时回退旧版）', '已纳入M3（已完成）', '已批准',
  '已纳入M3开发范围并实施完成'),
 ('CR-07', 'WP-03', '2025-12-18', 'M5 全渠道UAT', '范围新增',
  '新增抖音小程序联跳渠道（年货节站外投放新增渠道）', '若批准将扩大M5范围（+9条用例）', '待评审',
  '影响M5验收范围：评审通过则新增渠道联跳用例9条，预计M5顺延2~3天'),
 ('CR-08', 'WP-03', '2025-12-09', 'M3 App/小程序深联跳适配开发', '范围变更',
  '微信小程序联跳参数扩展（utm_source精细化到店铺位）', '已纳入M3开发范围', '已批准',
  '已纳入M3开发范围（M3当前阻塞与App发版窗口相关，非本变更引起）'),
 ('CR-09', 'WP-03', '2025-12-11', 'M4 站外投放渠道H5联调', '范围新增',
  '新增站外短信短链渠道', '不纳入', '已驳回',
  '本期渠道范围冻结，年货节后评估'),
 ('CR-10', 'WP-01', '2025-12-18', 'M4 OMS/WMS接口联调', '状态汇报',
  '项目周报口径汇报："M4联调已完成，项目转入UAT阶段"', '无范围影响', '已登记',
  '与附件02里程碑表（M4=进行中、实际完成日为空）冲突，按DC-06④以里程碑表为准'),
 ('CR-11', 'WP-02', '2025-12-15', 'M5 UAT验收', '范围新增',
  '新增母婴类目专属模板2套（纸尿裤/喂养类目视觉差异化）', '扩大未完成M5范围（+10条用例）', '已批准',
  '扩大M5验收范围：新增模板验收用例10条，须重排M5计划'),
 ('CR-12', 'WP-03', '2025-12-14', 'M5 全渠道UAT', '范围新增',
  '年货节红包组件联跳（营销中台红包组件挂载联跳）', '不纳入', '已撤回',
  '发起人（营销中台）撤回，不计入范围与状态判定'),
]

# ============ 偏差分析与变更控制规则（附件04，DC-01~DC-08） ============
RULES = [
 ('DC-01', '阶段判定与串行约束',
  '项目内当前阶段=已完成里程碑中编号最大者对应阶段；下一里程碑=编号+1的里程碑。项目内各里程碑按M1→M7顺序推进；若存在"已完成"里程碑的编号大于某个"未完成"里程碑（状态≠已完成），判定为"阶段倒挂"并在报告中单独标注。专项链路WP-01→WP-02→WP-03顺序推进。',
  '附件02里程碑表状态列'),
 ('DC-02', '偏差与逾期口径',
  '已完成里程碑偏差=实际完成日-计划完成日（自然日，正数=滞后、负数=提前）；未完成里程碑（状态≠已完成）且计划完成日<基准日(2025-12-19)→逾期，逾期天数=基准日-计划完成日；计划完成日≥基准日→不计逾期。项目最大逾期天数=该项目全部逾期里程碑的最大逾期天数。已完成里程碑无论早晚均不计逾期。',
  '附件02计划完成日/实际完成日/状态列'),
 ('DC-03', '项目状态分档',
  '项目状态按优先级判定：①存在DC-04阻塞条件→阻塞；②无逾期里程碑且无阻塞→按计划；③最大逾期天数≤5天→轻微偏差；④最大逾期天数>5天→严重偏差。阻塞优先于偏差分档。',
  '本规则+DC-02/DC-04'),
 ('DC-04', '阻塞条件',
  '满足任一即判定项目阻塞：①附件02中任一里程碑状态=阻塞；②附件03变更台账最新有效记录为阻塞登记且未标注解除；③依赖方里程碑未完成且台账登记"依赖阻塞"（以附件05佐证）。阻塞项目不再计算偏差分档，直接判阻塞。',
  '附件02状态列/附件03/附件05'),
 ('DC-05', '串行依赖传导',
  '上游项目状态=阻塞或严重偏差→其直接下游项目标"传导风险=是"（不改变下游自身状态档），并在阻塞与风险清单中给出影响评估=上游预计恢复日相对下游下一未完成里程碑计划日的冲突。下游项目自身已阻塞/严重偏差的，传导标注不影响其状态。',
  '附件01依赖关系+DC-03状态'),
 ('DC-06', '需求变更控制',
  '①处置状态=待评审的变更若涉及未完成里程碑（附件03"涉及里程碑"对应里程碑状态≠已完成）→该项目标"变更未决=是"并在报告中给出影响评估；②处置状态=已批准且"里程碑范围影响"标注"扩大未完成"→该项目标"基线重排需求"（不阻断项目）；③已驳回/已撤回的变更不计入范围与状态判定；④台账中"状态汇报"类记录与附件02里程碑表冲突时，以里程碑表为唯一权威并在"数据源差异核对"中列明差异。',
  '附件03处置状态+里程碑范围影响+附件02'),
 ('DC-07', '上线风险分级',
  '距计划上线天数=项目计划上线日-基准日（自然日）。上线风险：项目状态=阻塞→高；严重偏差且距上线≤20天→高；严重偏差且距上线>20天→中；轻微偏差→中；按计划且传导风险=是→中；按计划且无传导风险→低。阶段倒挂/变更未决不改变风险档位，但须在报告中标注。',
  '附件01计划上线日+DC-03状态'),
 ('DC-08', '交付口径',
  '报告须覆盖附件01全部3个项目、附件02全部21条里程碑、附件03全部12条变更记录；汇总统计=项目状态分布+上线风险分布+逾期里程碑总数+待评审变更数+变更未决项目数+传导风险数+阶段倒挂数+数据源差异核对项数，计数须与明细一致。',
  '本规则'),
]

# ============ 上游依赖方与联调进度（附件05） ============
# (pid, party, ms, date, desc, check)
DEPLOG = [
 ('WP-01', '数据治理组', 'M2 数据模型设计评审', '2025-11-21', '模型评审通过，3项待改项已全部关闭（含CR-01组合套装字段纳入）', '一致'),
 ('WP-01', '数据平台组', 'M3 历史数据迁移与清洗', '2025-12-06', '历史商品数据迁移完成率100%，抽检合格率99.2%', '一致'),
 ('WP-01', '订单中台组（OMS接口方）', 'M4 OMS/WMS接口联调', '2025-12-18', '联调环境可用；接口用例通过率60%(18/30)，剩余字段映射与异常分支待确认', '一致'),
 ('WP-01', '仓储中台组（WMS接口方）', 'M4 OMS/WMS接口联调', '2025-12-17', '联调环境就绪；接口用例通过率75%，库存快照字段已联通', '一致'),
 ('WP-02', '前端组', 'M3 前端开发', '2025-12-15', '12个模板组件开发完成，视觉走查通过；含CR-06兼容回退预案', '一致'),
 ('WP-02', '主数据组', 'M4 主数据联调', '2025-12-18', '联调接口待WP-01 M4完成后开放；当前仅开放只读预览环境', '依赖未就绪'),
 ('WP-03', '架构组', 'M2 链路方案设计', '2025-12-05', 'DeepLink方案评审通过（App scheme/小程序path/站外H5三类链路）', '一致'),
 ('WP-03', '移动端组（App版本火车）', 'M3 App/小程序深联跳适配开发', '2025-12-17', 'App 4.3发版合规审核中，预计发版窗口12-26；深联跳适配依赖该版本才能提测', '阻塞佐证'),
 ('WP-03', '投放渠道方（微博/抖音/短信服务商）', 'M4 站外投放渠道H5联调', '2025-12-18', '三渠道H5 scheme联跳联调全部通过，落地页跳转成功率99.5%', '一致'),
 ('WP-03', '测试组', 'M5 全渠道UAT', '2025-12-19', 'UAT环境已就绪，待M3适配提测后启动全渠道联测', '一致'),
]

# ============ 判定实现（与附件04 DC-01~DC-08一致） ============
ms_rows = []
proj_ms = {}
for pid, ms, name, stage, plan, actual, status, note in MS:
    plan_d, act_d = D(plan), D(actual)
    done_dev = None          # 已完成里程碑偏差=实际-计划
    overdue = 0              # 未完成里程碑逾期=基准日-计划
    if status == '已完成':
        done_dev = (act_d - plan_d).days
    elif plan_d < ASOF:
        overdue = (ASOF - plan_d).days
    ms_rows.append([pid, ms, name, stage, plan, actual or '—', status, done_dev, overdue, note])
    proj_ms.setdefault(pid, []).append(
        dict(ms=ms, name=name, stage=stage, plan=plan_d, actual=act_d,
             status=status, done_dev=done_dev, overdue=overdue))

# 变更处置判定（DC-06：待评审+涉未完成里程碑→变更未决；已批准+范围影响"扩大未完成"→基线重排需求）
cr_rows = []
pending_by_pid = {}
rebase_by_pid = {}
for cr, pid, date_, msname, typ, content, scope_eff, decision, impact in CR:
    ref_ms = [m for m in proj_ms[pid] if m['ms'] == msname.split(' ')[0]]
    ms_done = ref_ms[0]['status'] == '已完成' if ref_ms else None
    if decision == '待评审' and ms_done is False:
        pending_by_pid.setdefault(pid, []).append(cr)
    if decision == '已批准' and scope_eff.startswith('扩大未完成'):
        rebase_by_pid.setdefault(pid, []).append(cr)
    cr_rows.append([cr, pid, date_, msname, typ, content, scope_eff, decision,
                    '已完成' if ms_done else '未完成', impact])

results = {}
for pid, name, owner, upstream, launch, role, desc in PROJ:
    mss = proj_ms[pid]
    done = [m for m in mss if m['status'] == '已完成']
    max_m = max(int(m['ms'][1]) for m in done)
    cur_ms = [m for m in mss if m['ms'] == f'M{max_m}'][0]
    next_ms = f'M{max_m+1}' if max_m < 7 else '—'
    done_ids = {int(m['ms'][1]) for m in done}
    undone_ids = {int(m['ms'][1]) for m in mss if m['status'] != '已完成'}
    inversion = any(d > u for d in done_ids for u in undone_ids)   # 阶段倒挂
    overdue_list = [m for m in mss if m['overdue'] > 0]
    max_od = max((m['overdue'] for m in overdue_list), default=0)
    blocked = any(m['status'] == '阻塞' for m in mss)
    if blocked:
        status_j = '阻塞'
    elif not overdue_list:
        status_j = '按计划'
    elif max_od <= 5:
        status_j = '轻微偏差'
    else:
        status_j = '严重偏差'
    # 传导风险：直接上游状态为阻塞/严重偏差
    up_pid = upstream if upstream != '—' else None
    casc = up_pid is not None and results[up_pid]['status'] in ('阻塞', '严重偏差')
    # 上线风险 DC-07
    dist = (D(launch) - ASOF).days
    if status_j == '阻塞':
        risk = '高'
    elif status_j == '严重偏差':
        risk = '高' if dist <= 20 else '中'
    elif status_j == '轻微偏差':
        risk = '中'
    else:
        risk = '中' if casc else '低'
    results[pid] = dict(
        name=name, owner=owner, upstream=upstream, launch=launch, role=role,
        cur_stage=cur_ms['stage'], cur_ms=cur_ms['ms'], cur_ms_name=cur_ms['name'],
        next_ms=next_ms, max_od=max_od,
        overdue_ms=[(m['ms'], m['overdue']) for m in overdue_list],
        done_devs=[(m['ms'], m['done_dev']) for m in done if m['done_dev']],
        blocked_ms=[m['ms'] for m in mss if m['status'] == '阻塞'],
        inversion=inversion, status=status_j, casc=casc,
        pending_cr=pending_by_pid.get(pid, []), rebase_cr=rebase_by_pid.get(pid, []),
        pending_flag=bool(pending_by_pid.get(pid)), rebase_flag=bool(rebase_by_pid.get(pid)),
        dist=dist, dist_cny=(CNY - ASOF).days, risk=risk)

from collections import Counter
st_cnt = Counter(r['status'] for r in results.values())
rk_cnt = Counter(r['risk'] for r in results.values())
od_total = sum(len(r['overdue_ms']) for r in results.values())
od_days_total = sum(sum(d for _, d in r['overdue_ms']) for r in results.values())
casc_n = sum(1 for r in results.values() if r['casc'])
inv_n = sum(1 for r in results.values() if r['inversion'])
pend_cr = [c for c in CR if c[7] == '待评审']
appr_cr = [c for c in CR if c[7] == '已批准']
rej_cr = [c for c in CR if c[7] == '已驳回']
wd_cr = [c for c in CR if c[7] == '已撤回']
diff_n = 1   # CR-10 状态汇报冲突

for pid in ('WP-01', 'WP-02', 'WP-03'):
    r = results[pid]
    print(pid, r['status'], 'maxOD=', r['max_od'], r['overdue_ms'], 'risk=', r['risk'],
          'dist=', r['dist'], 'stage=', r['cur_ms'], r['cur_ms_name'],
          'casc=', r['casc'], 'inv=', r['inversion'], 'pending=', r['pending_cr'], 'rebase=', r['rebase_cr'])
print('status:', dict(st_cnt), '| risk:', dict(rk_cnt), '| od_ms:', od_total,
      '| pendCR:', len(pend_cr), '| casc:', casc_n, '| inv:', inv_n)

SUGGEST = {
 'WP-01': '严重偏差：催办OMS侧剩余12条联调用例（通过率60%），CR-03评审结果12-22前给出；若CR-03批准则M4顺延3~5天，12-26上线日已不可保，建议压缩M6就绪评审为半天并行会签',
 'WP-02': '按计划但存传导风险：上游WP-01 M4未完成将卡住M4联调（计划12-22），建议预排联调环境并将CR-04/CR-11基线重排与CR-05评审合并评审一次过',
 'WP-03': '阻塞：跟进App 4.3发版合规审核（预计12-26发版），申请年货节专项发版豁免通道；若豁免失败则M3提测最早12-27、M7上线距开卖仅2天缓冲将击穿，须启动降级方案（站外H5先投、App链路旁路）',
}

# ============ 附件01 专项项目清单与依赖关系 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '专项项目清单'
write_title(ws, '棉朵BloomBaby · 附件01 年货节新品上线专项项目清单（产品研发中心2025-12-19版）', 8)
ws.append([])
hdr = ['项目编号', '项目名称', '项目负责人', '直接上游依赖', '计划上线日', '专项角色', '项目目标', '距基准日天数']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for pid, name, owner, upstream, launch, role, desc in PROJ:
    ws.append([pid, name, owner, upstream, launch, role, desc, (D(launch) - ASOF).days])
autowidth(ws, [10, 20, 10, 12, 12, 10, 70, 12]); wrap_all(ws, ws.max_row - len(PROJ) + 1)
ws2 = wb.create_sheet('依赖关系')
ws2.append(['上游', '下游', '依赖内容', '依赖强度']); style_header(ws2, 1, 4)
for r in DEPS:
    ws2.append(list(r))
autowidth(ws2, [10, 12, 80, 10]); wrap_all(ws2, 2)
ws3 = wb.create_sheet('口径说明')
ws3.append(['说明项', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('专项目标', '年货节（2026-01-10开卖）前完成新品上线三件套：商品主数据→详情页模板→站内外联跳，三项目串行推进'),
 ('基准日', '2025-12-19；距年货节开卖22天；距各项目计划上线日见清单末列'),
 ('计划上线日口径', '为项目正式上线日（M7）；状态与上线风险判定见附件04 DC-01~DC-08'),
]:
    ws3.append([a, b])
autowidth(ws3, [16, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件01_专项项目清单与依赖关系.xlsx')); print('att01 done')

# ============ 附件02 里程碑计划与实际进度 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '里程碑明细'
write_title(ws, '棉朵BloomBaby · 附件02 里程碑计划与实际进度（2025-12-19基准，21条=3项目×7里程碑）', 8)
ws.append([])
hdr = ['项目编号', '里程碑编号', '里程碑名称', '阶段', '计划完成日', '实际完成日', '状态', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for pid, ms, name, stage, plan, actual, status, note in MS:
    ws.append([pid, ms, name, stage, plan, actual or '—', status, note])
autowidth(ws, [10, 10, 30, 10, 12, 12, 10, 60]); wrap_all(ws, ws.max_row - len(MS) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('状态枚举', '已完成/进行中/未开始/阻塞；实际完成日为空表示未完成'),
 ('权威口径', '本表为项目状态判定唯一权威数据源（DC-06④）；附件03变更台账与附件05依赖方记录与本表不一致时以本表为准'),
 ('阶段顺序', '各项目内里程碑按M1→M7顺序推进；已完成里程碑编号大于未完成里程碑编号→阶段倒挂（DC-01）'),
]:
    ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_里程碑计划与实际进度.xlsx')); print('att02 done')

# ============ 附件03 需求变更登记台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '变更登记台账'
write_title(ws, '棉朵BloomBaby · 附件03 需求变更登记台账（2025-11-25~12-18，12条）', 8)
ws.append([])
hdr = ['变更编号', '项目编号', '提出日期', '涉及里程碑', '变更类型', '变更内容', '里程碑范围影响', '处置状态', '影响说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for cr, pid, date_, msname, typ, content, scope_eff, decision, impact in CR:
    ws.append([cr, pid, date_, msname, typ, content, scope_eff, decision, impact])
autowidth(ws, [10, 10, 12, 26, 10, 56, 28, 10, 56]); wrap_all(ws, ws.max_row - len(CR) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('处置状态枚举', '已批准/待评审/已驳回/已撤回/已登记；已批准与待评审变更须按DC-06评估对未完成里程碑的影响'),
 ('变更类型', '范围新增/范围变更/状态汇报；状态汇报类仅记录项目口径信息，不改变里程碑数值'),
 ('判定口径', '待评审变更涉未完成里程碑→变更未决；已批准变更扩大未完成里程碑范围→基线重排需求；已驳回/已撤回不计入（DC-06）'),
]:
    ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_需求变更登记台账.xlsx')); print('att03 done')

# ============ 附件04 偏差分析与变更控制规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '判定规则'
write_title(ws, '棉朵BloomBaby · 附件04 偏差分析与变更控制规则（DC-01~DC-08，产品研发中心2025-12-19版）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '规则内容', '判定依据']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in RULES:
    ws.append(list(r))
autowidth(ws, [10, 20, 110, 30]); wrap_all(ws, ws.max_row - len(RULES) + 1)
ws2 = wb.create_sheet('适用范围')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('适用对象', '年货节新品上线专项 WP-01/WP-02/WP-03；基准日2025-12-19'),
 ('判定顺序', 'DC-01阶段判定与倒挂→DC-02偏差/逾期→DC-04阻塞→DC-03状态分档→DC-05传导→DC-06变更控制→DC-07上线风险→DC-08汇总'),
]:
    ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_偏差分析与变更控制规则.xlsx')); print('att04 done')

# ============ 附件05 上游依赖方与联调进度 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '依赖方进度'
write_title(ws, '棉朵BloomBaby · 附件05 上游依赖方与联调进度记录（截至2025-12-19）', 6)
ws.append([])
hdr = ['项目编号', '依赖方/团队', '涉及环节', '记录日期', '进度记录', '与里程碑表核对']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in DEPLOG:
    ws.append(list(r))
autowidth(ws, [10, 26, 30, 12, 76, 12]); wrap_all(ws, ws.max_row - len(DEPLOG) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('用途', '本表为阻塞条件（DC-04③）、依赖传导（DC-05）与数据源冲突（DC-06④）的佐证记录'),
 ('核对列口径', '一致=与附件02里程碑表状态吻合；依赖未就绪=下游里程碑受上游未完成约束；阻塞佐证=支持里程碑阻塞状态的外部证据'),
]:
    ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_上游依赖方与联调进度.xlsx')); print('att05 done')

# ============ deliverable《年货节新品上线专项开发状态跟踪报告.xlsx》 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '项目状态总览'
write_title(ws, '棉朵BloomBaby · 年货节新品上线专项开发状态跟踪报告 · 项目状态总览（基准日2025-12-19）', 15)
ws.append([])
hdr = ['项目编号', '项目名称', '项目负责人', '当前阶段', '下一里程碑', '最大逾期天数', '逾期里程碑',
       '项目状态', '传导风险', '变更未决', '基线重排需求', '阶段倒挂', '上线风险', '距上线天数', '下一步建议']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for pid in ('WP-01', 'WP-02', 'WP-03'):
    r = results[pid]
    om = '、'.join(f'{m}({d}天)' for m, d in r['overdue_ms']) or '—'
    ws.append([pid, r['name'], r['owner'], f'{r["cur_ms"]} {r["cur_ms_name"]}({r["cur_stage"]})',
               r['next_ms'], r['max_od'], om, r['status'],
               '是' if r['casc'] else '否', '是' if r['pending_flag'] else '否',
               '是' if r['rebase_flag'] else '否', '是' if r['inversion'] else '否',
               r['risk'], r['dist'], SUGGEST[pid]])
autowidth(ws, [10, 20, 10, 30, 10, 12, 20, 10, 10, 10, 14, 10, 10, 12, 70])
wrap_all(ws, ws.max_row - 3 + 1)

ws = wb.create_sheet('里程碑偏差明细')
write_title(ws, '里程碑偏差明细（21条；已完成偏差=实际-计划，未完成逾期=基准日-计划，负数=提前）', 10)
ws.append([])
hdr = ['项目编号', '里程碑', '里程碑名称', '阶段', '计划完成日', '实际完成日', '状态', '已完成偏差(天)', '逾期天数', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for row in ms_rows:
    pid, ms, name, stage, plan, actual, status, dd, od, note = row
    ws.append([pid, ms, name, stage, plan, actual, status,
               dd if dd is not None else '—', od, note])
autowidth(ws, [10, 8, 30, 10, 12, 12, 10, 14, 10, 60]); wrap_all(ws, ws.max_row - len(ms_rows) + 1)

ws = wb.create_sheet('需求变更处置明细')
write_title(ws, '需求变更处置明细（12条；DC-06判定）', 9)
ws.append([])
hdr = ['变更编号', '项目', '提出日期', '涉及里程碑', '变更类型', '变更内容', '里程碑范围影响', '处置状态', '涉及里程碑状态', 'DC-06判定']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
DC6 = {
 'CR-01': '已批准且M2已完成→纳入历史，无追加判定',
 'CR-02': '已驳回→不计入范围与状态',
 'CR-03': '待评审且涉未完成M4→变更未决（WP-01）；若批准M4顺延3~5天',
 'CR-04': '已批准且扩大未完成M4范围→基线重排需求（WP-02）',
 'CR-05': '待评审且涉未完成M5→变更未决（WP-02）；若批准M5顺延2天',
 'CR-06': '已批准且M3已完成→纳入历史，无追加判定',
 'CR-07': '待评审且涉未完成M5→变更未决（WP-03）；若批准M5顺延2~3天',
 'CR-08': '已批准且已纳入M3开发范围→纳入基线，无追加判定',
 'CR-09': '已驳回→不计入范围与状态',
 'CR-10': '状态汇报与里程碑表冲突→以里程碑表为准，列数据源差异核对',
 'CR-11': '已批准且扩大未完成M5范围→基线重排需求（WP-02）',
 'CR-12': '已撤回→不计入范围与状态',
}
for row in cr_rows:
    ws.append(row[:9] + [DC6[row[0]]])
autowidth(ws, [10, 8, 12, 26, 10, 56, 28, 10, 14, 56]); wrap_all(ws, ws.max_row - len(cr_rows) + 1)

ws = wb.create_sheet('阻塞与风险清单')
write_title(ws, '阻塞与风险清单（DC-04/05/07）', 8)
ws.append([])
hdr = ['项目编号', '类型', '涉及里程碑', '问题描述', '证据来源', '责任方', '建议动作', '优先级']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
d2 = [
 ['WP-03', '阻塞', 'M3 App/小程序深联跳适配开发', 'App 4.3发版合规审核中，发版窗口延迟至12-26，适配开发无法提测', '附件02 M3状态=阻塞；附件05移动端组记录', '移动端组+产品研发中心', '申请年货节专项发版豁免；失败则启动降级方案（站外H5先投）', 'P0'],
 ['WP-01', '严重偏差', 'M4 OMS/WMS接口联调', '联调逾期9天，OMS用例通过率60%(18/30)；CR-10周报口径与里程碑表冲突', '附件02 M4/M5；附件05订单中台组；附件03 CR-10', '订单中台组+仓储中台组', '催办剩余12条用例；更正周报口径；12-22前给出CR-03评审结果', 'P0'],
 ['WP-02', '传导风险', 'M4 主数据联调', '上游WP-01严重偏差，M4联调（计划12-22）依赖WP-01 M4完成，预计无法按期启动', '附件01依赖关系；附件02；附件05主数据组（依赖未就绪）', '主数据组+产品研发中心', '预排联调环境；将CR-04/CR-11基线重排与CR-05评审合并一次评审', 'P1'],
 ['WP-03', '阶段倒挂', 'M3/M4', 'M4站外渠道H5联调12-18已完成（提前12天）而M3深联跳适配阻塞未完成', '附件02 M3/M4；附件05投放渠道方记录', '产品研发中心', '倒挂不改变阻塞判定；标注后在M3解除阻塞后回归顺序推进', 'P1'],
 ['WP-01', '变更未决', 'M4', 'CR-03批量导入校验规则待评审，若批准联调用例30→38条', '附件03 CR-03', '产品研发中心PMO', '12-22前完成评审，避免与上线评审叠加', 'P1'],
 ['WP-02', '变更未决+基线重排', 'M5/M4', 'CR-05待评审影响M5；CR-04/CR-11已批准扩大M4/M5范围', '附件03 CR-04/05/11', '产品研发中心PMO', '合并评审并一次性重排M4~M6计划', 'P1'],
 ['WP-03', '变更未决', 'M5', 'CR-07抖音小程序联跳待评审影响M5全渠道UAT范围', '附件03 CR-07', '产品研发中心PMO', '结合M3阻塞窗口期评审，避免UAT启动后再扩范围', 'P2'],
]
for r in d2:
    ws.append(r)
autowidth(ws, [10, 14, 26, 64, 40, 22, 60, 8]); wrap_all(ws, ws.max_row - len(d2) + 1)

ws = wb.create_sheet('数据源差异核对')
write_title(ws, '数据源差异核对（DC-06④：以附件02里程碑表为唯一权威）', 7)
ws.append([])
hdr = ['项目编号', '差异项', '台账/周报表述', '里程碑表状态', '附件05佐证', '核对结论', '处置要求']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
ws.append(['WP-01', 'M4 OMS/WMS接口联调',
           'CR-10(2025-12-18)状态汇报称"M4联调已完成，项目转入UAT"',
           'M4状态=进行中、实际完成日为空、计划日2025-12-10已逾期9天；M5未开始已逾期2天',
           '订单中台组12-18记录：用例通过率60%(18/30)，剩余字段映射与异常分支待确认',
           '以里程碑表为准：M4未完成，WP-01判严重偏差（非按计划）',
           '更正周报口径；催办剩余12条联调用例；后续状态汇报须与里程碑表同步'])
autowidth(ws, [10, 22, 40, 46, 44, 44, 44]); wrap_all(ws, ws.max_row - 1 + 1)

ws = wb.create_sheet('汇总统计')
write_title(ws, '汇总统计（DC-08：计数与明细一致）', 3)
ws.append([])
hdr = ['统计项', '数值', '口径']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
summ = [
 ['项目总数', 3, '附件01全部项目（WP-01~03串行）'],
 ['按计划', st_cnt.get('按计划', 0), '无逾期无阻塞（WP-02）'],
 ['轻微偏差', st_cnt.get('轻微偏差', 0), '最大逾期≤5天'],
 ['严重偏差', st_cnt.get('严重偏差', 0), '最大逾期>5天（WP-01=9天）'],
 ['阻塞', st_cnt.get('阻塞', 0), 'DC-04（WP-03 M3阻塞）'],
 ['上线风险-高', rk_cnt.get('高', 0), 'DC-07（WP-01严重偏差且距上线7天；WP-03阻塞）'],
 ['上线风险-中', rk_cnt.get('中', 0), 'DC-07（WP-02按计划+传导风险）'],
 ['上线风险-低', rk_cnt.get('低', 0), 'DC-07'],
 ['逾期里程碑总数', od_total, '计划日<2025-12-19且未完成（WP-01 M4=9天、M5=2天；WP-03 M3=3天）'],
 ['待评审变更数', len(pend_cr), 'CR-03/CR-05/CR-07，均涉未完成里程碑'],
 ['变更未决项目数', sum(1 for r in results.values() if r['pending_flag']), 'DC-06①（3项目全部）'],
 ['基线重排需求项目数', sum(1 for r in results.values() if r['rebase_flag']), 'DC-06②（WP-02：CR-04/CR-11）'],
 ['传导风险项目数', casc_n, 'DC-05（WP-02受WP-01严重偏差传导）'],
 ['阶段倒挂项目数', inv_n, 'DC-01（WP-03 M4已完成>M3未完成）'],
 ['数据源差异核对项数', diff_n, 'DC-06④（CR-10状态汇报冲突）'],
 ['距年货节开卖天数', (CNY - ASOF).days, '2026-01-10开卖；WP-03计划上线01-08仅剩2天缓冲'],
]
for r in summ:
    ws.append(r)
autowidth(ws, [24, 12, 90]); wrap_all(ws, ws.max_row - len(summ) + 1)
wb.save(os.path.join(DEL, '年货节新品上线专项开发状态跟踪报告.xlsx')); print('deliverable done')

# ============ stats.json（关键数字自洽证据） ============
stats = dict(
    asof=str(ASOF), cny=str(CNY), dist_cny=(CNY - ASOF).days,
    projects={pid: {k: v for k, v in r.items() if k != 'overdue_ms'} for pid, r in results.items()},
    status_counts=dict(st_cnt), risk_counts=dict(rk_cnt),
    overdue_ms_total=od_total, overdue_days_total=od_days_total,
    overdue_ms={pid: r['overdue_ms'] for pid, r in results.items()},
    done_dev={pid: r['done_devs'] for pid, r in results.items()},
    cr_counts={'待评审': len(pend_cr), '已批准': len(appr_cr), '已驳回': len(rej_cr),
               '已撤回': len(wd_cr), '状态汇报': 1, 'total': len(CR)},
    pending_cr=[c[0] for c in pend_cr], rebase_cr={pid: r['rebase_cr'] for pid, r in results.items() if r['rebase_flag']},
    casc_n=casc_n, inv_n=inv_n, diff_n=diff_n,
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
