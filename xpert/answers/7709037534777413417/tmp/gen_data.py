#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
棉朵BloomBaby 数据中台一期（外包协作项目）状态跟踪任务数据生成器
任务：7709037534777413417 零售产品需求与发布工作流 > 跟踪产品开发状态（P1, meta_hit=true）
基准日：2025-12-05（周五，项目周会日）
场景：数据中台一期外包项目（供应商=星桥数据科技），三条工作流：
  WS-A 埋点采集 / WS-B 指标口径 / WS-C 经营看板；合同总价96万元，计划上线2025-12-22，
  年货节数据需求日2026-01-10。跟踪对象=供应商交付物验收台账+周会纪要+发包方依赖。
生成：
  attachments/附件01_数据中台一期外包SOW与交付物清单.xlsx（交付物12行+付款里程碑3行）
  attachments/附件02_供应商交付物验收台账.xlsx（12行）
  attachments/附件03_项目周会纪要摘录.xlsx（W44~W49共6条）
  attachments/附件04_状态判定规则.xlsx（TR-01~TR-07）
  attachments/附件05_发包方依赖与环境就绪清单.xlsx（DEP-01~06）
  deliverables/数据中台一期外包项目状态跟踪报告.xlsx（5 sheet）
  tmp/stats.json（关键数字自洽证据）
判定口径（附件04权威）：
  TR-01 状态枚举：验收通过/整改中(不通过且未过整改期限)/逾期未提交(计划日<基准日且无提交且依赖就绪)/
        等待依赖(计划日<基准日且无提交且依赖未就绪)/未到交付期
  TR-02 逾期天数=基准日-计划交付日(仅逾期未提交计)；迟交天数=提交日-计划交付日(历史履约记录)
  TR-03 首验不通过→登记整改期限；复验不通过→拒收(本案无)；超整改期限未通过→转逾期
  TR-04 工作流分档：红=供应商责任逾期>14天或同一交付物两次不通过或逾期未提交；
        黄=整改中/等待依赖/逾期≤14天；绿=其余；项目整体=最差工作流档
  TR-05 上线风险=整体档映射(红→高/黄→中/绿→低)，修正：距计划上线≤20天且关键路径未通过≥2→上调一档
  TR-06 验收台账为唯一权威；周会自述进度不改状态；依赖以附件05为准；冲突须列口径差异核对
  TR-07 覆盖全部12交付物+3工作流；汇总=状态分布+工作流分档+逾期/迟交计数+付款里程碑状态
"""
import json, sys, os
from datetime import date

BASE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
ROOT = os.path.dirname(BASE)                                # answers/<tid>
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(ROOT)), 'tmp'))
from wave36_common import style_sheet  # noqa: E402
import openpyxl  # noqa: E402

ATT, DEL, TMP = os.path.join(ROOT, 'attachments'), os.path.join(ROOT, 'deliverables'), BASE
ASOF = date(2025, 12, 5)
LAUNCH = date(2025, 12, 22)
NY_NEED = date(2026, 1, 10)


def D(s):
    return date(*map(int, s.split('-'))) if s else None


def dd(a, b):
    return (b - a).days


# ============ 发包方依赖（附件05） ============
# (依赖编号, 依赖事项, 关联交付物, 承诺就绪日, 实际就绪日, 就绪状态, 责任方)
DEPS = [
 ('DEP-01', '数仓生产库只读权限开通', 'D-A3/D-B3/D-C2', '2025-10-20', '2025-10-28', '已就绪', '发包方IT'),
 ('DEP-02', '埋点测试设备池（iOS/Android各3台）', 'D-A1/D-A2', '2025-09-15', '2025-09-15', '已就绪', '发包方IT'),
 ('DEP-03', 'App 4.2灰度发版环境', 'D-A4', '2025-11-20', None, '未就绪（内部发版延期，最新承诺2025-12-12）', '发包方研发'),
 ('DEP-04', '指标口径业务评审专家到位（5部门）', 'D-B1/D-B2/D-B4', '2025-10-12', '2025-10-12', '已就绪', '发包方业务'),
 ('DEP-05', '预发压测环境（200并发集群）', 'D-C3', '2025-12-10', None, '未到期（按计划准备中）', '发包方IT'),
 ('DEP-06', '业务UAT验收组名单确认', 'D-C4', '2025-12-15', None, '未到期', '发包方业务'),
]
DEP_BY_ID = {d[0]: d for d in DEPS}


def dep_ready(dep_id):
    """依赖是否已就绪（实际就绪日<=基准日）。无依赖返回True。"""
    if not dep_id:
        return True
    ids = [x.strip() for x in dep_id.split('/')] if '/' in dep_id else [dep_id]
    for i in ids:
        d = DEP_BY_ID.get(i)
        if d and d[4] is not None and D(d[4]) <= ASOF:
            continue
        if d is None:
            continue
        return False
    return True


# ============ 交付物主数据（SOW+台账共用） ============
# (编号, 工作流, 交付物名称, 验收标准, 计划交付日, 提交日, 首验日, 首验结论, 不通过原因,
#  整改期限, 复验日, 复验结论, 缺陷数, 依赖, 关键路径)
DLV = [
 ('D-A1', 'WS-A埋点采集', '埋点事件字典与采集方案', '覆盖App/小程序/Web三端≥120个事件，事件要素六段式完整',
  '2025-09-30', '2025-09-28', '2025-10-10', '通过', None, None, None, None, 2, 'DEP-02', '否'),
 ('D-A2', 'WS-A埋点采集', '三端埋点SDK集成包', 'SDK崩溃率≤0.1%，事件丢失率≤1%',
  '2025-10-20', '2025-10-25', '2025-10-28', '不通过', '实测事件丢失率3.2%>1%，Android端补传机制缺陷',
  '2025-11-15', '2025-11-12', '通过', 6, 'DEP-02', '否'),
 ('D-A3', 'WS-A埋点采集', '埋点上报完整率校验报告', '连续30天抽样上报完整率≥99%',
  '2025-11-15', None, None, None, None, None, None, None, None, 'DEP-01', '是'),
 ('D-A4', 'WS-A埋点采集', '灰度环境埋点回归测试报告', 'App4.2灰度下全事件回归通过率100%',
  '2025-11-28', None, None, None, None, None, None, None, None, 'DEP-03', '是'),
 ('D-B1', 'WS-B指标口径', '指标口径字典V1（48个核心指标）', '口径定义+计算公式+维度+责任人四要素齐全',
  '2025-10-15', '2025-10-18', '2025-10-30', '通过', None, None, None, None, 3, 'DEP-04', '否'),
 ('D-B2', 'WS-B指标口径', '口径评审确认与业务签核', '业务方5个部门评审签核齐全',
  '2025-11-05', '2025-11-20', '2025-11-28', '通过', None, None, None, None, 1, 'DEP-04', '否'),
 ('D-B3', 'WS-B指标口径', '指标数据回填与口径核验', '48个指标全量回填且口径核验零偏差',
  '2025-11-25', '2025-12-02', '2025-12-04', '不通过',
  '3个指标口径偏差：GMV含未支付订单、复购率分母口径错、会员活跃口径与字典不符',
  '2025-12-09', None, None, 5, 'DEP-01', '是'),
 ('D-B4', 'WS-B指标口径', '口径培训与文档移交', '业务方培训2场+移交文档签收',
  '2025-12-18', None, None, None, None, None, None, None, None, 'DEP-04', '否'),
 ('D-C1', 'WS-C经营看板', '看板原型与交互稿（12屏）', '六大主题看板全覆盖，交互走查通过',
  '2025-10-30', '2025-10-30', '2025-11-08', '通过', None, None, None, None, 4, None, '否'),
 ('D-C2', 'WS-C经营看板', '看板开发联调（六大主题）', '数据刷新延迟≤5min，下钻筛选联动零错误',
  '2025-11-20', '2025-11-26', '2025-12-01', '不通过', '数据刷新延迟12min>5min；下钻筛选联动错误',
  '2025-12-08', None, None, 4, 'DEP-01', '是'),
 ('D-C3', 'WS-C经营看板', '看板性能压测报告', '并发≥200，P95响应<3s',
  '2025-12-15', None, None, None, None, None, None, None, None, 'DEP-05', '是'),
 ('D-C4', 'WS-C经营看板', 'UAT签核与上线申请', '业务UAT签核+上线检查清单齐备',
  '2025-12-22', None, None, None, None, None, None, None, None, 'DEP-06', '是'),
]

# ============ 派生计算 ============
results = {}
for r in DLV:
    (did, ws, name, std, plan, submit, v1d, v1r, reason, fix, v2d, v2r, defects, dep, crit) = r
    plan_d, submit_d, fix_d = D(plan), D(submit), D(fix)
    passed = (v2r == '通过') or (v2r is None and v1r == '通过')
    late = dd(plan_d, submit_d) if submit_d else 0
    if passed:
        st = '验收通过'
    elif submit_d and v1r == '不通过' and fix_d and ASOF <= fix_d:
        st = '整改中'
    elif submit_d and v1r == '不通过' and fix_d and ASOF > fix_d:
        st = '逾期未通过'
    elif not submit_d and plan_d >= ASOF:
        st = '未到交付期'
    elif not submit_d and plan_d < ASOF:
        st = '逾期未提交' if dep_ready(dep) else '等待依赖'
    else:
        st = '待判定'
    overdue = dd(plan_d, ASOF) if st == '逾期未提交' else 0
    resp = ''
    if st == '逾期未提交':
        resp = '供应商责任'
    elif st == '等待依赖':
        resp = '发包方责任'
    elif st == '整改中':
        resp = '供应商责任'
    results[did] = {
        'ws': ws, 'name': name, 'plan': plan, 'submit': submit, 'late': late,
        'status': st, 'overdue': overdue, 'resp': resp, 'dep': dep or '—',
        'crit': crit, 'v1': (v1d, v1r), 'fix': fix, 'v2': (v2d, v2r),
    }

# 工作流分档 TR-04
WS_LIST = ['WS-A埋点采集', 'WS-B指标口径', 'WS-C经营看板']
ws_stat = {}
for ws in WS_LIST:
    items = [d for d, r in results.items() if r['ws'] == ws]
    has_red = any(results[d]['overdue'] > 14 or results[d]['status'] == '逾期未提交' for d in items)
    has_yellow = any(results[d]['status'] in ('整改中', '等待依赖') or
                     0 < results[d]['overdue'] <= 14 for d in items)
    ws_stat[ws] = '红' if has_red else ('黄' if has_yellow else '绿')
overall = '红' if '红' in ws_stat.values() else ('黄' if '黄' in ws_stat.values() else '绿')

# 上线风险 TR-05
dist_launch = dd(ASOF, LAUNCH)
crit_open = [d for d, r in results.items() if r['crit'] == '是' and r['status'] != '验收通过']
risk = {'红': '高', '黄': '中', '绿': '低'}[overall]
adj = dist_launch <= 20 and len(crit_open) >= 2
if adj and risk == '低':
    risk = '中'
elif adj and risk == '中':
    risk = '高'

# 汇总
from collections import Counter
st_cnt = Counter(r['status'] for r in results.values())
late_items = [(d, r['late']) for d, r in results.items() if r['late'] > 0]
late_total = sum(x[1] for x in late_items)
passed_cnt = st_cnt.get('验收通过', 0)
pm2_trigger = passed_cnt >= 6
print('status:', dict(st_cnt), '| ws:', ws_stat, '| overall:', overall,
      '| risk:', risk, '| late:', late_items, late_total,
      '| crit_open:', crit_open, '| dist_launch:', dist_launch, '| adj:', adj)

# ============ 附件01 SOW与交付物清单 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '交付物清单'
style_sheet(ws,
    ['交付物编号', '工作流', '交付物名称', '验收标准（合同口径）', '计划交付日', '前置依赖', '关键路径', '关联付款里程碑'],
    [[r[0], r[1], r[2], r[3], r[4], r[12] or '—', r[13],
      {'D-A1': 'PM-2', 'D-A2': 'PM-2', 'D-A3': 'PM-2', 'D-B1': 'PM-2', 'D-B2': 'PM-2', 'D-C1': 'PM-2',
       'D-A4': 'PM-3', 'D-B3': 'PM-3', 'D-B4': 'PM-3', 'D-C2': 'PM-3', 'D-C3': 'PM-3', 'D-C4': 'PM-3'}[r[0]]]
     for r in DLV],
    [10, 12, 26, 42, 12, 10, 8, 12],
    '棉朵BloomBaby · 数据中台一期外包工作说明书（SOW）交付物清单',
    notes=['合同编号BB-DMP-2025-01；供应商=星桥数据科技；合同签订2025-08-25，总价96万元；',
           '计划上线日2025-12-22；年货节数据需求日2026-01-10；计划交付日为合同口径，会议纪要确认的改期不修改本表（TR-02）。'])
ws2 = wb.create_sheet('付款里程碑')
style_sheet(ws2,
    ['付款里程碑', '触发条件', '付款比例', '金额（万元）', '当前状态'],
    [['PM-1', '合同签订（2025-08-25）', '20%', 19.2, '已支付'],
     ['PM-2', '累计验收通过交付物≥6个', '40%', 38.4, '未触发（当前通过5个，暂缓支付）'],
     ['PM-3', 'D-C4 UAT签核与上线验收完成', '40%', 38.4, '未触发']],
    [12, 40, 10, 14, 34],
    '付款里程碑（与验收结论联动，合同第7.2条）',
    notes=['付款触发以附件02验收台账"验收通过"计数为准；PM-2未触发期间暂停对应款项支付。'])
wb.save(os.path.join(ATT, '附件01_数据中台一期外包SOW与交付物清单.xlsx'))

# ============ 附件02 验收台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '验收台账'
rows = []
for r in DLV:
    (did, ws_, name, std, plan, submit, v1d, v1r, reason, fix, v2d, v2r, defects, dep, crit) = r
    rows.append([did, ws_, name, plan, submit or '—', v1d or '—', v1r or '—',
                 reason or '—', fix or '—', v2d or '—', v2r or '—',
                 defects if defects is not None else '—'])
style_sheet(ws,
    ['交付物编号', '工作流', '交付物名称', '计划交付日', '实际提交日', '首验日期', '首验结论',
     '首验不通过原因', '整改期限', '复验日期', '复验结论', '登记缺陷数'],
    rows, [10, 12, 26, 12, 12, 12, 10, 44, 12, 12, 10, 10],
    '棉朵BloomBaby · 数据中台一期供应商交付物验收台账（截至2025-12-05）',
    notes=['口径：本表为交付物状态判定唯一权威数据源（TR-06）；"—"=无记录；',
           '验收结论枚举=通过/不通过；首验不通过须登记整改期限（TR-03）；台账不登记供应商自述进度。'])
wb.save(os.path.join(ATT, '附件02_供应商交付物验收台账.xlsx'))

# ============ 附件03 周会纪要摘录 ============
MINUTES = [
 ('W44', '2025-10-31', '52%',
  'D-A2首验不通过（事件丢失率3.2%>1%），供应商承诺2025-11-15前完成整改并申请复验；D-B2业务评审排期中。',
  '无新增', '与台账一致'),
 ('W45', '2025-11-07', '58%',
  'D-B2业务评审改期至2025-11-20，双方会议纪要确认；D-A2整改中。',
  'R-01 业务评审专家时间冲突（已协调）', '与台账一致'),
 ('W46', '2025-11-14', '65%',
  'D-A2复验通过（11-12）；D-A3数据抽样进行中，供应商预计11-22提交。',
  '无新增', '与台账一致'),
 ('W47', '2025-11-21', '71%',
  'D-A3供应商自述"完成70%"；D-B3编制中。',
  'R-03 App4.2灰度环境未按11-20就绪，影响D-A4（发包方研发承诺另行排期）', '与台账一致'),
 ('W48', '2025-11-28', '78%',
  'D-A3供应商自述"完成90%，预计下周提交"；D-C2已提交待验收；D-B3收尾中。',
  'R-03 持续未关闭', '台账无D-A3提交记录，自述进度无凭证'),
 ('W49', '2025-12-04', '82%',
  'D-A3仍自述"90%"未提交（连续两周同一进度）；D-B3/D-C2首验不通过进入整改；供应商通报项目经理更换（李默→王辰，12-08到岗）；发包方通报DEP-03推迟至2025-12-12。',
  'R-03 持续；R-04 供应商关键人员变更，须交接', 'D-A3自述与台账不符；整体自述82% vs 验收口径通过5/12=41.7%'),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '周会纪要摘录'
style_sheet(ws,
    ['周次', '会议日期', '供应商自述整体进度', '纪要要点', '风险登记', '与台账一致性'],
    [list(m) for m in MINUTES], [8, 12, 14, 70, 40, 40],
    '棉朵BloomBaby · 数据中台一期项目周会纪要摘录（W44~W49）',
    notes=['口径：周会纪要仅记录过程证据与风险登记，不改变交付物状态（TR-06）；',
           '供应商自述整体进度为工作量口径，与验收口径不可直接比较；状态判定以附件02台账+附件05依赖为准。'])
wb.save(os.path.join(ATT, '附件03_项目周会纪要摘录.xlsx'))

# ============ 附件04 状态判定规则 ============
RULES = [
 ('TR-01', '交付物状态枚举',
  '按验收台账逐条判定：①验收通过=复验或首验结论为"通过"；②整改中=最近一次验收结论"不通过"且基准日≤整改期限；③逾期未提交=计划交付日<基准日且无提交记录且前置依赖已就绪（或无依赖）；④等待依赖=计划交付日<基准日且无提交记录且前置依赖未就绪；⑤未到交付期=计划交付日≥基准日且无提交记录。整改期限已过仍未通过→转逾期未通过并自整改期限次日起计逾期。',
  '附件02台账+附件05依赖'),
 ('TR-02', '逾期与迟交口径',
  '供应商责任逾期天数=基准日(2025-12-05)-计划交付日（自然日），仅对"逾期未提交"计。迟交天数=实际提交日-计划交付日（自然日），属历史履约记录，不改变当前状态但计入供应商履约评价。会议纪要确认的提交改期不修改合同计划交付日，迟交仍按SOW口径计算。',
  '附件02计划/提交日期列'),
 ('TR-03', '验收轮次与整改',
  '首验不通过→登记整改期限并判"整改中"；复验通过→判"验收通过"（保留首验记录）；同一交付物两次不通过→拒收并触发工作流红线；超整改期限未通过→转"逾期未通过"。',
  '附件02验收轮次列'),
 ('TR-04', '工作流状态分档',
  '按工作流聚合（WS-A/WS-B/WS-C）：红=存在供应商责任逾期>14天，或同一交付物两次不通过，或存在逾期未提交；黄=存在整改中/等待依赖/供应商责任逾期≤14天且无红条件；绿=其余。项目整体档=三条工作流最差档。',
  'TR-01状态+TR-02逾期'),
 ('TR-05', '上线风险分级',
  '上线风险=项目整体档映射：红→高、黄→中、绿→低。修正条件：距计划上线日(2025-12-22)≤20天且关键路径上未通过交付物≥2个→上调一档（最高为高）。年货节数据需求日2026-01-10为风险描述参照。',
  'TR-04+附件01计划上线日'),
 ('TR-06', '数据源权威与差异核对',
  '交付物状态以附件02验收台账为唯一权威；周会纪要自述进度不改变状态；依赖就绪以附件05为准。纪要/自述与台账冲突时以台账为准，并在"口径差异核对"中列明（含自述进度与验收口径差异、逾期未提交的自述完成度）。',
  '附件02 vs 附件03/05'),
 ('TR-07', '交付口径',
  '报告须覆盖全部12个交付物与3条工作流；汇总统计=交付物状态分布+工作流分档+逾期未提交/等待依赖/整改中计数+迟交统计（次数与累计天数）+付款里程碑触发状态，计数须与明细一致。',
  '本规则'),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '状态判定规则'
style_sheet(ws,
    ['规则编号', '规则名称', '规则内容', '判定依据'],
    [list(x) for x in RULES], [10, 22, 95, 24],
    '棉朵BloomBaby · 数据中台一期外包项目状态判定规则（TR-01~TR-07，2025-12-05版）',
    notes=['适用范围：数据中台一期SOW全部12个交付物；基准日2025-12-05；',
           '判定顺序：TR-01逐条判状态→TR-02逾期/迟交→TR-03整改期限→TR-04工作流分档→TR-05上线风险→TR-06差异核对→TR-07汇总。'])
wb.save(os.path.join(ATT, '附件04_状态判定规则.xlsx'))

# ============ 附件05 依赖清单 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '依赖与环境就绪'
style_sheet(ws,
    ['依赖编号', '依赖事项', '关联交付物', '承诺就绪日', '实际就绪日', '就绪状态', '责任方'],
    [[d[0], d[1], d[2], d[3], d[4] or '—', d[5], d[6]] for d in DEPS],
    [10, 34, 18, 12, 12, 40, 12],
    '棉朵BloomBaby · 发包方依赖与环境就绪清单（截至2025-12-05）',
    notes=['口径：依赖就绪判定=实际就绪日≤基准日；"承诺就绪日"为SOW/项目计划登记值；',
           'DEP-03由发包方研发延期至2025-12-12，属发包方责任依赖未就绪（TR-01④等待依赖的唯一判定依据）。'])
wb.save(os.path.join(ATT, '附件05_发包方依赖与环境就绪清单.xlsx'))

# ============ 交付物（报告 xlsx，5 sheet） ============
wbk = openpyxl.Workbook()
w = wbk.active; w.title = '交付物状态总览'
NEXT = {
 'D-A1': '归档，移交D-A3抽样范围',
 'D-A2': '复验通过归档；丢失率整改经验写入验收基线',
 'D-A3': '商务约谈+合同逾期条款；要求12-08前提交并锁定抽样窗口',
 'D-A4': '内部升级发包方研发：DEP-03须12-12就绪，就绪后5个工作日内补测',
 'D-B1': '归档',
 'D-B2': '归档；迟交15天记入履约评价',
 'D-B3': '盯12-09整改期限与复验排期；3个口径偏差逐项核销',
 'D-B4': '按计划准备培训材料与签收单',
 'D-C1': '归档',
 'D-C2': '盯12-08整改期限与复验排期；刷新延迟与联动缺陷逐项核销',
 'D-C3': 'DEP-05于12-10就绪后启动压测',
 'D-C4': 'DEP-06名单12-15确认后组织UAT',
}
rows = []
for r in DLV:
    did = r[0]; o = results[did]
    v1 = f'{o["v1"][0]} {o["v1"][1]}' if o["v1"][0] else '—'
    v2 = f'{o["v2"][0]} {o["v2"][1]}' if o["v2"][0] else '—'
    rows.append([did, o['ws'], o['name'], o['plan'], o['submit'] or '—',
                 o['late'] if o['late'] > 0 else 0, o['status'],
                 o['overdue'] if o['overdue'] > 0 else 0, o['resp'] or '—',
                 o['dep'], v1, v2, o['crit'], NEXT[did]])
style_sheet(w,
    ['交付物编号', '工作流', '交付物名称', '计划交付日', '实际提交日', '迟交天数', '当前状态',
     '逾期天数', '责任归属', '前置依赖', '首验记录', '复验记录', '关键路径', '下一步'],
    rows, [10, 12, 26, 12, 12, 8, 12, 8, 12, 10, 18, 18, 8, 46],
    '数据中台一期交付物状态总览（判定基准日2025-12-05）',
    notes=['状态判定口径见附件04 TR-01~TR-03；迟交/逾期天数为自然日；责任归属依据附件05依赖就绪记录。'])

w = wbk.create_sheet('工作流分档与上线风险')
rows2 = []
for ws_ in WS_LIST:
    items = [d for d, r in results.items() if r['ws'] == ws_]
    c = Counter(results[d]['status'] for d in items)
    rows2.append([ws_, len(items), c.get('验收通过', 0), c.get('整改中', 0),
                  c.get('逾期未提交', 0), c.get('等待依赖', 0), c.get('未到交付期', 0),
                  ws_stat[ws_],
                  {'WS-A埋点采集': 'D-A3逾期未提交20天>14天→红',
                   'WS-B指标口径': 'D-B3整改中（期限12-09）→黄',
                   'WS-C经营看板': 'D-C2整改中（期限12-08）→黄'}[ws_]])
rows2.append(['项目整体', 12, passed_cnt, st_cnt.get('整改中', 0), st_cnt.get('逾期未提交', 0),
              st_cnt.get('等待依赖', 0), st_cnt.get('未到交付期', 0), overall,
              f'整体=最差工作流档→红；上线风险=高（距上线{dist_launch}天≤20且关键路径未通过{len(crit_open)}个≥2，修正条件触发但已为高）'])
style_sheet(w,
    ['工作流', '交付物数', '验收通过', '整改中', '逾期未提交', '等待依赖', '未到交付期', '分档', '分档说明'],
    rows2, [12, 8, 8, 8, 10, 8, 10, 8, 60],
    '工作流状态分档（TR-04）与上线风险（TR-05）',
    notes=[f'计划上线日2025-12-22（距基准日{dist_launch}天）；年货节数据需求日2026-01-10（距{dd(ASOF, NY_NEED)}天）；',
           f'上线风险=高：整体红；关键路径未通过交付物={len(crit_open)}个（{"/".join(crit_open)}）。'])

w = wbk.create_sheet('问题与升级清单')
d2 = [
 ['D-A3', '逾期未提交', '供应商责任', '计划2025-11-15未提交，逾期20天；供应商周会连续两周自述"90%"但台账无记录',
  '附件02台账无提交行；附件03 W48/W49自述；附件05 DEP-01已于10-28就绪', '数字化产品部→星桥数据科技商务约谈，适用合同逾期条款', 'P0'],
 ['D-A4', '等待依赖', '发包方责任', '计划2025-11-28已过；DEP-03灰度环境由11-20推迟至12-12',
  '附件05 DEP-03；附件03 W47 R-03', '内部升级发包方研发：锁定12-12环境就绪，就绪后5个工作日内补测', 'P0'],
 ['D-B3', '整改中', '供应商责任', '首验不通过：GMV含未支付订单/复购率分母错/会员活跃口径不符，缺陷5项，期限2025-12-09',
  '附件02 D-B3行；附件03 W49', '盯整改期限与复验；再不过触发拒收红线（TR-03）', 'P1'],
 ['D-C2', '整改中', '供应商责任', '首验不通过：刷新延迟12min>5min、下钻联动错误，缺陷4项，期限2025-12-08',
  '附件02 D-C2行；附件03 W49', '盯整改期限与复验；再不过触发拒收红线', 'P1'],
 ['R-04', '供应商关键人员变更', '供应商责任', '项目经理李默→王辰（12-08到岗），周会W49通报',
  '附件03 W49', '要求交接清单+关键人员稳定承诺，交接期双日报', 'P1'],
 ['PM-2', '付款里程碑未触发', '—', '累计验收通过5个<6个，38.4万元暂缓支付',
  '附件01付款里程碑+附件02通过计数', '维持暂缓，每周复核通过计数', 'P2'],
]
style_sheet(w,
    ['关联对象', '问题类型', '责任归属', '问题描述', '证据来源', '处置/升级建议', '优先级'],
    d2, [10, 18, 12, 60, 44, 52, 8],
    '问题与升级清单',
    notes=['P0=本周须处置；P1=下周末前跟进；责任归属依据附件05依赖就绪记录与TR-01。'])

w = wbk.create_sheet('口径差异核对')
style_sheet(w,
    ['对象', '自述/纪要表述', '台账/权威记录', '核对结论（TR-06）', '处置要求'],
    [['D-A3', 'W48/W49连续两周自述"完成90%，预计下周提交"', '台账无任何提交记录；DEP-01已于10-28就绪',
      '以台账为准：判逾期未提交20天，供应商责任；自述90%不予采信并标注疑似虚报', '要求供应商说明并书面确认提交日'],
     ['整体进度', 'W49供应商自述整体进度82%（工作量口径）', '验收口径通过5/12=41.7%',
      '两口径不可直接比较；对外汇报统一采用验收口径并标注差异', '后续纪要要求供应商同时登记验收口径'],
     ['D-B2', 'W45纪要确认提交改期至2025-11-20', 'SOW计划交付日2025-11-05未修订',
      '合同计划日不改：迟交15天成立（TR-02），状态仍为验收通过', '迟交记入供应商履约评价']],
    [10, 40, 44, 50, 36],
    '口径差异核对（周会纪要 vs 验收台账）',
    notes=['仅列示冲突项；以附件02台账为唯一权威（TR-06）。'])

w = wbk.create_sheet('汇总统计')
style_sheet(w,
    ['统计项', '数值', '口径'],
    [['交付物总数', 12, '附件01 SOW全部交付物'],
     ['验收通过', st_cnt.get('验收通过', 0), 'TR-01①（D-A1/D-A2/D-B1/D-B2/D-C1）'],
     ['整改中', st_cnt.get('整改中', 0), 'TR-01②（D-B3/D-C2）'],
     ['逾期未提交', st_cnt.get('逾期未提交', 0), 'TR-01③（D-A3，逾期20天，供应商责任）'],
     ['等待依赖', st_cnt.get('等待依赖', 0), 'TR-01④（D-A4，发包方责任）'],
     ['未到交付期', st_cnt.get('未到交付期', 0), 'TR-01⑤（D-B4/D-C3/D-C4）'],
     ['工作流分档', '红1/黄2/绿0', 'TR-04：WS-A红、WS-B黄、WS-C黄'],
     ['项目整体档', overall, 'TR-04最差档'],
     ['上线风险', risk, f'TR-05：距上线{dist_launch}天，关键路径未通过{len(crit_open)}个'],
     ['迟交记录', f'{len(late_items)}次/累计{late_total}天', 'TR-02：D-A2迟5/D-B1迟3/D-B2迟15/D-B3迟7/D-C2迟6'],
     ['PM-2付款', '未触发（通过5<6，暂缓38.4万）', '附件01付款里程碑'],
     ['距计划上线日', f'{dist_launch}天', '2025-12-05→2025-12-22'],
     ['距年货节需求日', f'{dd(ASOF, NY_NEED)}天', '2025-12-05→2026-01-10']],
    [22, 30, 66], '汇总统计（TR-07）',
    notes=['计数须与交付物状态总览一致；验收口径为对外汇报口径（TR-06）。'])
wbk.save(os.path.join(DEL, '数据中台一期外包项目状态跟踪报告.xlsx'))

# ============ stats.json ============
stats = {
 'asof': '2025-12-05', 'launch': '2025-12-22', 'ny_need': '2026-01-10',
 'vendor': '星桥数据科技', 'contract_wan': 96,
 'deliverables': {d: dict(results[d]) for d in results},
 'status_counts': dict(st_cnt), 'ws_stat': ws_stat, 'overall': overall,
 'risk': risk, 'crit_open': crit_open, 'dist_launch': dist_launch,
 'dist_ny': dd(ASOF, NY_NEED),
 'late_items': late_items, 'late_total': late_total, 'late_count': len(late_items),
 'overdue_items': {d: r['overdue'] for d, r in results.items() if r['overdue'] > 0},
 'pm2': {'need': 6, 'passed': passed_cnt, 'triggered': pm2_trigger, 'hold_wan': 38.4},
 'self_report_vs_accept': {'W49自述': '82%', '验收口径': f'{passed_cnt}/12={passed_cnt/12*100:.1f}%'},
}
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print('stats.json + 5 attachments + deliverable written')
