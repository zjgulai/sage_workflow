#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037519275577124 记录内部控制缺陷（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby 集团风控与内审部 2025Q4 内控缺陷登记分级台账（报告基准日 2026-01-09）。
# 24 项缺陷全生命周期：发现来源(内审/巡检/自查/监控/监管)→控制点(CTRL-01~16)→定级矩阵
# (影响档×可能性档)→整改期限(30/60/90日)→复核状态机→残余评级→超期/临期预警。
# 与同 s3 姊妹题差异：本题为缺陷全生命周期台账登记与分级统计（记录类），非整改效果验证、
# 非缺陷整改重测；定级为矩阵推导而非沿用初评。
# 自包含：规则/明细/控制点/整改/复核全部内联；样式复用 tmp/package_template/xlsx_common.py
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

BASE = dt.date(2026, 1, 9)          # 报告基准日（内审季报编制日，周五）
Q4 = '2025Q4'                       # 缺陷发生/发现季度 2025-10-01 ~ 2025-12-31

SOURCES = ['内部审计', '日常巡检', '自查自纠', '数据监控预警', '外部监管检查']
DEADLINE_DAYS = {'重大': 30, '重要': 60, '一般': 90}   # DEF-03 自然日
REVIEW_WORKDAYS = 5                                  # DEF-04 整改完成后5个工作日内复核
CLINIC_DAYS = 7                                      # DEF-06 临期=距期限≤7个自然日

# ============================================================
# 控制点清单（附件03）：编号 -> (业务环节, 控制点名称, 是否关键控制, 控制描述, 责任部门)
# ============================================================
CTRLS = {
 'CTRL-01': ('采购', '供应商准入审批', '是', '新供应商准入实行资质审核+双人审批，资质有效期系统化管理', '采购部'),
 'CTRL-02': ('采购', '采购订单审批', '是', '采购订单按金额分级审批，大额订单须总经理复核', '采购部'),
 'CTRL-03': ('采购', '采购价格比对', '否', '采购报价与历史采购价、市场价比对后方可下单', '采购部'),
 'CTRL-04': ('入库', '到货三单匹配', '是', '采购订单、入库单、供应商发票三单一致方可入账付款', '仓储部'),
 'CTRL-05': ('入库', '入库数量复核', '否', '收货数量由收货员与复核员双人清点确认', '仓储部'),
 'CTRL-06': ('库存', '库存盘点账实核对', '是', '年度/循环盘点覆盖全部仓库与门店周转仓，差异限期查明', '供应链部'),
 'CTRL-07': ('库存', '呆滞库存预警处理', '否', '呆滞与近效期库存按阈值预警并限期处理', '供应链部'),
 'CTRL-08': ('销售', '促销价格审批', '是', '促销/秒杀价格须经价格管理委员会审批后方可上线', '运营部'),
 'CTRL-09': ('销售', '优惠券满减规则复核', '否', '优惠规则配置上线前双人复核叠加与上限', '运营部'),
 'CTRL-10': ('销售', '订单异常退款审批', '是', '异常退款（单笔>5000元）实行双人审批与事后抽查', '运营部'),
 'CTRL-11': ('收款', '收款对账差异处理', '是', '第三方支付/银行通道每日对账，差异15日内清理', '财务部'),
 'CTRL-12': ('收款', '预付款与保证金管理', '否', '大额预付款按合同节点支付并留存凭证', '财务部'),
 'CTRL-13': ('售后', '退换货逆向物流核验', '否', '退货实物核验签收后方可入库退款', '客服部'),
 'CTRL-14': ('售后', '投诉赔付分级审批', '否', '客诉赔付按金额分级审批并登记台账', '客服部'),
 'CTRL-15': ('财务', '费用报销审批', '否', '费用报销分级审批，超时自动提醒并纳入考核', '财务部'),
 'CTRL-16': ('财务', '关联交易与资金占用审批', '是', '关联方交易与资金拆借实行独立复核与董事会备案', '法务合规部'),
}
assert len(CTRLS) == 16
KEY_CTRLS = {k for k, v in CTRLS.items() if v[2] == '是'}
assert len(KEY_CTRLS) == 8

# ============================================================
# 缺陷登记明细（附件02）：24条，按发现日期排序即编号顺序 DEF-2025-001~024
# 字段: date发现日期, src来源, ctrl控制点, dtype类型, amt涉及金额(万元), freq频次(次/季),
#       desc事实描述, measure整改措施, owner责任人
# 状态数据另见 STATE/REVIEW 表（与附件04/05一致）
# ============================================================
D = [
 # 编号, 发现日期, 来源, 控制点, 类型, 金额万, 频次, 事实描述, 整改措施, 责任人
 ('2025-10-08', '内部审计', 'CTRL-16', '设计缺陷', 120, 4,
  '集团关联方资金拆借审批缺失独立复核环节，Q3两笔关联交易未履行审批即划转',
  '关联交易资金拆借审批增设财务总监+法务双重复核节点；补录两笔拆借审批文件并追溯资金占用费', '法务合规部-郑楠'),
 ('2025-10-10', '自查自纠', 'CTRL-05', '运营缺陷', 4, 2,
  '收货环节收货员自验自收未执行复核，抽查发现2次短少未登记',
  '收货复核改为双人核验并系统留痕；补登记2次短少并追偿责任人', '仓储部-周涛'),
 ('2025-10-12', '日常巡检', 'CTRL-13', '运营缺陷', 5, 3,
  '逆向物流签收未核对实物即入库，巡检抽查发现3次',
  '逆向物流签收增加实物照片核验与系统强制校验；补核3次签收记录', '客服部-孙倩'),
 ('2025-10-15', '日常巡检', 'CTRL-04', '运营缺陷', 35, 6,
  '双11备货期入库高峰三单匹配跳步，9月累计6次发票与实收数量不符',
  '三单匹配改为系统强制校验、单据不符自动阻断；补录6次差异并调整大促入库排班', '仓储部-周涛'),
 ('2025-10-22', '数据监控预警', 'CTRL-11', '运营缺陷', 8, 3,
  '第三方支付通道对账差异超15天未处理，9月3笔差异挂账',
  '对账差异建立15日清理时限与超时升级提醒；清理3笔挂账差异', '财务部-陈静'),
 ('2025-10-28', '内部审计', 'CTRL-07', '设计缺陷', 15, 3,
  '呆滞库存预警阈值与库龄规则不匹配，近效期品未触发预警',
  '呆滞库存预警阈值按库龄分段重设并接入系统自动触发；补发3次漏预警品项', '供应链部-刘洋'),
 ('2025-10-30', '内部审计', 'CTRL-09', '运营缺陷', 14, 5,
  '优惠券核销规则未校验叠加上限，Q4发生5次超额核销',
  '优惠券核销增加叠加上限校验规则；追回5次超额核销并调整活动配置', '运营部-赵敏'),
 ('2025-11-02', '自查自纠', 'CTRL-14', '运营缺陷', 6, 2,
  '客诉赔付台账登记不及时，2起赔付延迟登记超3个工作日',
  '赔付台账登记改为系统自动生成并每日对账；补登记2起并约谈责任人', '客服部-孙倩'),
 ('2025-11-05', '内部审计', 'CTRL-06', '设计缺陷', 60, 2,
  '年末盘点方案未覆盖临期仓与门店周转仓，盘点范围设计不全',
  '盘点范围扩至临期仓与门店周转仓并纳入年度盘点计划；补盘覆盖缺口仓', '供应链部-刘洋'),
 ('2025-11-08', '数据监控预警', 'CTRL-09', '运营缺陷', 3, 4,
  '满减叠加规则配置错误导致优惠超发，Q4发生4次',
  '满减规则配置增加上线前双人复核与灰度校验；修正4次错误配置', '运营部-赵敏'),
 ('2025-11-12', '自查自纠', 'CTRL-10', '运营缺陷', 25, 4,
  '异常退款（单笔>5000元）单人审批占比偏高，Q4抽查4起',
  '异常退款恢复双人审批并设置金额阈值系统强制拦截；回溯4起单人审批', '运营部-赵敏'),
 ('2025-11-15', '内部审计', 'CTRL-15', '运营缺陷', 11, 4,
  '费用报销审批超时，Q4有4笔超5个工作日未批',
  '报销审批时限纳入绩效考核并设置超时自动提醒；清理4笔超时审批', '财务部-吴凯'),
 ('2025-11-18', '外部监管检查', 'CTRL-15', '运营缺陷', 12, 2,
  '差旅报销超标事项审批留痕不全，监管检查指出2笔',
  '报销超标事项补充审批留痕并统一模板；规范2笔差旅报销单', '财务部-吴凯'),
 ('2025-11-20', '日常巡检', 'CTRL-14', '运营缺陷', 9, 2,
  '客诉赔付未按金额分级审批，小额赔付2起超权限支付',
  '赔付审批按金额分级权限配置；收回2起超权限赔付并复核权限矩阵', '客服部-孙倩'),
 ('2025-11-25', '内部审计', 'CTRL-01', '运营缺陷', 18, 5,
  '2家供应商资质过期仍下单采购，Q4发生5次',
  '供应商资质有效期系统化管理、到期自动冻结下单；清退2家过期供应商订单', '采购部-王磊'),
 ('2025-12-02', '日常巡检', 'CTRL-08', '运营缺陷', 45, 3,
  '秒杀活动售价与审批价不一致，12.12大促前巡检发现3个SKU',
  '秒杀售价与审批价建立系统一致性校验；下架3个SKU并重提审批', '运营部-赵敏'),
 ('2025-12-03', '内部审计', 'CTRL-03', '设计缺陷', 28, 3,
  '采购价格比对未接入历史采购价库，依赖人工比对易漏',
  '采购价格比对接入历史采购价库自动预警；补录比对规则并培训采购员', '采购部-王磊'),
 ('2025-12-05', '数据监控预警', 'CTRL-06', '运营缺陷', 33, 3,
  '门店循环盘点漏盘率偏高，Q4抽盘3次差异超阈值',
  '循环盘点增加盲盘与复盘双轨并设差异阈值；调整3次漏盘门店方案', '供应链部-刘洋'),
 ('2025-12-08', '数据监控预警', 'CTRL-13', '运营缺陷', 6, 8,
  '高价退货核验流于形式，Q4退货核验缺失8次',
  '高价退货核验恢复实物验收双人签字；补验8次退货并追责', '客服部-孙倩'),
 ('2025-12-10', '外部监管检查', 'CTRL-12', '运营缺陷', 22, 2,
  '大额预付款未按合同节点支付，监管检查指出2笔',
  '预付款按合同节点设置系统付款计划提醒；规范2笔付款时点', '财务部-陈静'),
 ('2025-12-15', '内部审计', 'CTRL-02', '运营缺陷', 90, 2,
  '紧急采购绕过分级审批直接下单2笔，单笔金额90万',
  '紧急采购恢复分级审批并设置金额阈值强制审批流；追溯2笔绕审批订单', '采购部-王磊'),
 ('2025-12-18', '内部审计', 'CTRL-11', '运营缺陷', 7, 6,
  '收款对账差异重复挂账未清理，Q4发生6次',
  '对账差异挂账设置清理时限与责任到人；清理6笔重复挂账', '财务部-陈静'),
 ('2025-12-22', '内部审计', 'CTRL-08', '设计缺陷', 55, 2,
  '大促价格审批与促销引擎未联动，存在系统层面绕过审批路径',
  '大促价格审批与促销引擎打通审批流数据联动；重构审批-定价链路', '运营部-赵敏'),
 ('2025-12-28', '日常巡检', 'CTRL-04', '运营缺陷', 16, 2,
  '年货节入库单证核对简化，2次未附验收单即入库',
  '入库单证核对恢复验收单强制附件校验；补正2次单证', '仓储部-周涛'),
]
assert len(D) == 24

# ============================================================
# 整改进度与状态（对应附件04）：idx(0起) -> dict(plan计划完成日自动=dl-7, done实际完成日, status)
# status ∈ 待整改/整改中/已整改待复核/复核通过/复核不通过·退回整改
# ============================================================
DONE = {   # 0-based idx -> 实际完成日（None=未完成）
    0: '2025-10-30',   # 001 复核通过·有效
    2: '2025-12-26',   # 003 复核通过·有效
    4: None,           # 005 待整改
    6: '2025-11-20',   # 007 复核通过·有效
    8: '2025-12-01',   # 009 复核通过·部分有效
    9: '2026-01-05',   # 010 复核通过·有效
    14: '2025-12-15',  # 015 复核通过·有效
    15: '2025-12-26',  # 016 复核通过·有效
    16: '2026-01-02',  # 017 复核通过·部分有效
    17: '2026-01-06',  # 018 已整改待复核
    23: '2026-01-06',  # 024 复核通过·有效
    1: None, 3: '2025-11-20', 5: '2025-12-29', 7: None, 10: None, 11: None,
    12: None, 13: None, 18: None, 19: None, 20: None, 21: None, 22: None,
}
STATUS = {  # 0-based idx -> 当前状态
    0: '复核通过', 1: '整改中', 2: '复核通过', 3: '已整改待复核', 4: '待整改',
    5: '复核不通过·退回整改', 6: '复核通过', 7: '待整改', 8: '复核通过',
    9: '复核通过', 10: '整改中', 11: '整改中', 12: '待整改', 13: '待整改',
    14: '复核通过', 15: '复核通过', 16: '复核通过', 17: '已整改待复核',
    18: '整改中', 19: '整改中', 20: '待整改', 21: '整改中', 22: '待整改',
    23: '复核通过',
}
assert set(DONE) == set(range(24)) and set(STATUS) == set(range(24))

# 复核验收记录（对应附件05）：idx -> dict(date复核日期, reviewer, concl复核结论, remark)
REVIEW = {
    0:  dict(date='2025-11-05', reviewer='内审部-陈复核', concl='通过（整改有效）', remark='双重复核节点已上线运行，追溯完成'),
    2:  dict(date='2025-12-30', reviewer='内审部-刘经理', concl='通过（整改有效）', remark='实物照片核验抽查3次全部符合'),
    5:  dict(date='2026-01-05', reviewer='内审部-王经理', concl='不通过（退回整改）', remark='预警规则上线但库龄分段参数未按方案执行，退回重调'),
    6:  dict(date='2025-11-25', reviewer='内审部-陈复核', concl='通过（整改有效）', remark='叠加上限校验已生效，抽查5次无超发'),
    8:  dict(date='2025-12-05', reviewer='内审部-刘经理', concl='通过（整改部分有效）', remark='临期仓已覆盖，门店周转仓方案12月才落地，残余风险存续'),
    9:  dict(date='2026-01-08', reviewer='内审部-王经理', concl='通过（整改有效）', remark='灰度校验上线后4次配置错误未再发生'),
    14: dict(date='2025-12-20', reviewer='内审部-陈复核', concl='通过（整改有效）', remark='资质到期自动冻结已验证'),
    15: dict(date='2025-12-30', reviewer='内审部-刘经理', concl='通过（整改有效）', remark='系统一致性校验拦截3个SKU'),
    16: dict(date='2026-01-07', reviewer='内审部-王经理', concl='通过（整改部分有效）', remark='价库已接入，人工比对规则覆盖率约70%，残余风险存续'),
    23: dict(date='2026-01-09', reviewer='内审部-陈复核', concl='通过（整改有效）', remark='强制附件校验上线，抽查2次单证齐全'),
}
assert len(REVIEW) == 10

# ============================================================
# 计算：影响档 / 可能性档 / 定级矩阵 / 整改期限 / 预警分类
# ============================================================
def impact_band(amt):
    return '高' if amt >= 50 else ('中' if amt >= 10 else '低')

def likelihood(dtype, ctrl, freq):
    key = ctrl in KEY_CTRLS
    if freq >= 5 or (dtype == '设计缺陷' and key):
        return '高'
    if freq >= 3 or dtype == '设计缺陷':
        return '中'
    return '低'

GRADE_MX = {  # (影响, 可能性) -> 定级，DEF-02矩阵
    ('高', '高'): '重大', ('高', '中'): '重大', ('高', '低'): '重要',
    ('中', '高'): '重大', ('中', '中'): '重要', ('中', '低'): '一般',
    ('低', '高'): '重要', ('低', '中'): '一般', ('低', '低'): '一般',
}

def parse(d):
    f = dt.date.fromisoformat(d['date'])
    imp, lik = impact_band(d['amt']), likelihood(d['dtype'], d['ctrl'], d['freq'])
    g = GRADE_MX[(imp, lik)]
    dl = f + dt.timedelta(days=DEADLINE_DAYS[g])
    return imp, lik, g, dl

ROWS = []
for i, t in enumerate(D):
    date, src, ctrl, dtype, amt, freq, desc, measure, owner = t
    imp, lik, g, dl = parse(dict(date=date, amt=amt, dtype=dtype, ctrl=ctrl, freq=freq))
    proc = CTRLS[ctrl][0]
    plan = dl - dt.timedelta(days=7)
    done = DONE[i]
    done_d = dt.date.fromisoformat(done) if done else None
    st = STATUS[i]
    rid = 'DEF-2025-%03d' % (i + 1)
    ROWS.append(dict(id=rid, i=i, date=date, fdate=dt.date.fromisoformat(date), src=src,
                     ctrl=ctrl, proc=proc, dtype=dtype, amt=amt, freq=freq, desc=desc,
                     measure=measure, owner=owner, imp=imp, lik=lik, grade=g,
                     dl=dl, plan=plan, done=done, done_d=done_d, status=st,
                     key=(ctrl in KEY_CTRLS)))

# ---- 断言：分级分布 ----
gc = {g: sum(1 for r in ROWS if r['grade'] == g) for g in ['重大', '重要', '一般']}
assert gc == {'重大': 6, '重要': 9, '一般': 9}, gc
# ---- 状态断言 ----
sc = {}
for r in ROWS: sc[r['status']] = sc.get(r['status'], 0) + 1
assert sc == {'复核通过': 9, '复核不通过·退回整改': 1, '已整改待复核': 2,
              '整改中': 6, '待整改': 6}, sc
# ---- 复核记录一致性 ----
for i, rv in REVIEW.items():
    r = ROWS[i]
    assert r['done_d'] is not None, r['id']
    assert rv['date'] >= r['done'], (r['id'], '复核早于完成')
    assert dt.date.fromisoformat(rv['date']) <= BASE, (r['id'], '复核晚于基准日')
for r in ROWS:
    if r['status'] == '复核通过':
        assert r['i'] in REVIEW and REVIEW[r['i']]['concl'].startswith('通过'), r['id']
    if r['status'] == '已整改待复核':
        assert r['done_d'] is not None and r['i'] not in REVIEW, r['id']
    if r['status'] == '复核不通过·退回整改':
        assert r['i'] in REVIEW and REVIEW[r['i']]['concl'].startswith('不通过'), r['id']
    if r['status'] in ('待整改', '整改中'):
        assert r['done_d'] is None, r['id']
# 复核时限校验：已复核缺陷复核日 ≤ 完成日+5工作日（允许当日）
def add_workdays(d, n):
    cur = d
    for _ in range(n):
        cur += dt.timedelta(days=1)
        while cur.weekday() >= 5:
            cur += dt.timedelta(days=1)
    return cur
for i, rv in REVIEW.items():
    r = ROWS[i]
    rdl = add_workdays(r['done_d'], REVIEW_WORKDAYS)
    assert dt.date.fromisoformat(rv['date']) <= rdl, (r['id'], '复核超5工作日时限')

# ---- 残余评级（DEF-05）----
def residual(r):
    if r['status'] == '复核通过':
        concl = REVIEW[r['i']]['concl']
        if '部分有效' in concl:
            return {'重大': '重要', '重要': '一般', '一般': '低'}[r['grade']]
        return '低'
    return r['grade']   # 未关闭/复核不通过：风险存续=当前定级
for r in ROWS:
    r['resid'] = residual(r)
rc = {}
for r in ROWS: rc[r['resid']] = rc.get(r['resid'], 0) + 1
assert rc == {'重大': 2, '重要': 8, '一般': 7, '低': 7}, rc

# ---- 预警分类（DEF-06，基准日 BASE）----
OPEN_FIX = {'待整改', '整改中', '复核不通过·退回整改'}
warn_fix_over, warn_rev_over, warn_fix_near, warn_rev_near = [], [], [], []
late_done = []
for r in ROWS:
    if r['done_d'] and r['done_d'] > r['dl']:
        late_done.append(r)
    if r['status'] in OPEN_FIX:
        diff = (r['dl'] - BASE).days
        if diff < 0:
            warn_fix_over.append((r, -diff))
        elif diff <= CLINIC_DAYS:
            warn_fix_near.append((r, diff))
    elif r['status'] == '已整改待复核':
        rdl = add_workdays(r['done_d'], REVIEW_WORKDAYS)
        diff = (rdl - BASE).days
        if diff < 0:
            warn_rev_over.append((r, -diff))
        elif diff <= CLINIC_DAYS:
            warn_rev_near.append((r, diff))
warn_ids = {r['id'] for lst in (warn_fix_over, warn_rev_over, warn_fix_near, warn_rev_near) for r, _ in lst}
print('分级=%s 状态=%s 残余=%s' % (gc, sc, rc))
print('整改超期=%s 复核超期=%s 整改临期=%s 复核临期=%s 超期完成=%s' % (
    [(r['id'], d) for r, d in warn_fix_over], [(r['id'], d) for r, d in warn_rev_over],
    [(r['id'], d) for r, d in warn_fix_near], [(r['id'], d) for r, d in warn_rev_near],
    [r['id'] for r in late_done]))

# ---- 交叉统计 ----
def cross(keyfn):
    out = {}
    for r in ROWS:
        k = keyfn(r)
        out.setdefault(k, {'重大': 0, '重要': 0, '一般': 0})[r['grade']] += 1
    return out
src_cross = cross(lambda r: r['src'])
proc_cross = cross(lambda r: r['proc'])
src_order = ['内部审计', '日常巡检', '自查自纠', '数据监控预警', '外部监管检查']
proc_order = ['采购', '入库', '库存', '销售', '收款', '售后', '财务']
key_defects = [r for r in ROWS if r['key']]
design_defects = [r for r in ROWS if r['dtype'] == '设计缺陷']
closed = [r for r in ROWS if r['status'] == '复核通过']
fix_days = [(r['done_d'] - r['fdate']).days for r in closed]
avg_fix = round(sum(fix_days) / len(fix_days), 1)
print('来源×定级=%s' % src_cross)
print('环节×定级=%s' % proc_cross)
print('关键控制点缺陷=%d 设计缺陷=%d 关闭=%d 平均整改用时=%.1f天' % (
    len(key_defects), len(design_defects), len(closed), avg_fix))

# ============================================================
# 附件01 内控缺陷登记分级规则（DEF-01~10）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '登记分级规则'
write_title(ws, '棉朵BloomBaby · 附件01 内部控制缺陷登记分级规则（DEF-01~10，2025Q4，报告基准日%s）' % BASE.isoformat(), 4)
ws.append([])
hdr = ['规则编号', '规则名称', '口径/算法定义', '输出物']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rules = [
 ['DEF-01', '登记范围与编号', '登记范围=2025Q4（2025-10-01至12-31）内审、日常巡检、自查自纠、数据监控预警、外部监管检查发现的全部内部控制缺陷；编号DEF-2025-NNN按发现日期顺序唯一编号，一缺陷一编号不重复不合并', '缺陷编号'],
 ['DEF-02', '定级矩阵（影响×可能性）', '影响程度按涉及金额分档：高=≥50万元、中=10~50万元、低=<10万元；发生可能性：高=频次≥5次/季 或（设计缺陷且涉及关键控制点）、中=频次3~4次 或（设计缺陷且非关键控制点）、低=其余；定级矩阵：高影响×高/中可能=重大、中影响×高可能=重大、高影响×低可能=重要、中影响×中可能=重要、低影响×高可能=重要、中影响×低可能=一般、低影响×中/低可能=一般', '缺陷定级（重大/重要/一般）'],
 ['DEF-03', '整改期限', '整改期限=发现日期起算自然日：重大缺陷30日、重要缺陷60日、一般缺陷90日；计划完成日原则上提前7日于整改期限', '整改期限日'],
 ['DEF-04', '复核时限与状态机', '状态机：待整改→整改中→已整改待复核→复核通过（关闭）/复核不通过（退回整改中）；整改完成后5个工作日内完成复核，复核通过含「整改有效」与「整改部分有效」两种结论', '复核状态'],
 ['DEF-05', '残余评级口径', '未关闭缺陷（待整改/整改中/已整改待复核/复核不通过）残余评级=当前定级（风险存续）；复核通过·整改有效→残余评级=低；复核通过·整改部分有效→残余评级=原级降一级（重大→重要、重要→一般、一般→低）', '残余评级'],
 ['DEF-06', '超期与临期预警口径', '基准日=2026-01-09。整改超期=状态∈{待整改,整改中,复核不通过·退回整改}且基准日>整改期限；整改临期=状态∈{待整改,整改中}且0≤整改期限-基准日≤7天；复核超期=状态=已整改待复核且基准日>完成日+5工作日；复核临期=同状态且0≤复核时限-基准日≤7天；超期完成=实际完成日>整改期限（历史标记）', '预警清单'],
 ['DEF-07', '发现来源口径', '发现来源五类：内部审计（年度/专项审计）、日常巡检（日常巡检与抽查）、自查自纠（部门自查自纠）、数据监控预警（监控指标/预警规则触发）、外部监管检查（监管检查与约谈）', '发现来源'],
 ['DEF-08', '控制点口径', '涉及控制点引用附件03控制点清单CTRL-01~16共16个，按采购/入库/库存/销售/收款/售后/财务7环节归集；关键控制点8个（CTRL-01/02/04/06/08/10/11/16）在附件03标注', '控制点编号'],
 ['DEF-09', '数据一致性', '同一缺陷编号在附件02~05与交付台账间一一对应；附件04整改状态与附件05复核记录不得矛盾（复核通过必有复核记录、已整改待复核必有完成日）', '跨表勾稽'],
 ['DEF-10', '复算要求', '报告全部数字必须可由附件02~05独立复算：定级=DEF-02矩阵套用；整改期限=发现日+30/60/90；预警分类=DEF-06口径；分级/状态/残余统计=台账字段聚合', '可复算声明'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [10, 22, 110, 26]); wrap_all(ws, 4)

ws2 = wb.create_sheet('定级矩阵与期限表')
ws2.append(['影响\\可能性', '高', '中', '低']); style_header(ws2, 1, 4)
for imp, row in [('高', ['重大', '重大', '重要']), ('中', ['重大', '重要', '一般']), ('低', ['重要', '一般', '一般'])]:
    ws2.append([imp] + row)
ws2.append([])
ws2.append(['整改期限', '重大=发现后30日', '重要=发现后60日', '一般=发现后90日（自然日）']); style_header(ws2, ws2.max_row, 4)
ws2.append(['复核时限', '整改完成后5个工作日内复核', '状态机：待整改→整改中→已整改待复核→复核通过/复核不通过·退回', '基准日2026-01-09，临期=≤7天'])
autowidth(ws2, [14, 34, 40, 34]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_内控缺陷登记分级规则.xlsx')); print('att01 done')

# ============================================================
# 附件02 2025Q4内控缺陷登记明细（24条）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '缺陷登记明细'
write_title(ws, '棉朵BloomBaby · 附件02 2025Q4内控缺陷登记明细（24条，编号DEF-2025-001~024，按发现日期排序）', 8)
ws.append([])
hdr = ['缺陷编号', '发现日期', '发现来源', '涉及控制点', '缺陷类型', '涉及金额(万元)', '发生频次(次/季)', '事实描述']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in ROWS:
    ws.append([r['id'], r['date'], r['src'], r['ctrl'], r['dtype'], r['amt'], r['freq'], r['desc']])
autowidth(ws, [14, 12, 14, 12, 10, 14, 14, 80]); wrap_all(ws, 4)

ws2 = wb.create_sheet('登记口径')
ws2.append(['口径项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('登记范围', '2025Q4内审/巡检/自查/监控预警/监管检查发现的全部内控缺陷24条，无抽样无遗漏'),
 ('编号规则', 'DEF-2025-NNN按发现日期顺序编号，一缺陷一编号'),
 ('涉及金额口径', '该缺陷涉及的交易/资产/赔付金额（万元），用于DEF-02影响档判定'),
 ('发生频次口径', '该缺陷在2025Q4内实际发生或被监测触发的次数，用于DEF-02可能性档判定'),
 ('控制点口径', '涉及控制点编号见附件03（CTRL-01~16），环节与关键控制标注以附件03为准'),
 ('定级说明', '本表为登记明细，定级按DEF-02矩阵在台账中推导，不在本表预填'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_2025Q4内控缺陷登记明细.xlsx')); print('att02 done')

# ============================================================
# 附件03 业务控制点清单（16个）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '控制点清单'
write_title(ws, '棉朵BloomBaby · 附件03 业务控制点清单（16个，7环节，关键控制点8个）', 6)
ws.append([])
hdr = ['控制编号', '业务环节', '控制点名称', '是否关键控制', '控制描述', '主要责任部门']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for k in sorted(CTRLS):
    p, n, key, desc, dept = CTRLS[k]
    ws.append([k, p, n, key, desc, dept])
autowidth(ws, [10, 10, 22, 12, 70, 14]); wrap_all(ws, 4)

ws2 = wb.create_sheet('环节与缺陷分布')
ws2.append(['业务环节', '控制点数', '关键控制点', '涉及缺陷数']); style_header(ws2, 1, 4)
for p in proc_order:
    ks = [k for k in CTRLS if CTRLS[k][0] == p]
    n_def = sum(1 for r in ROWS if r['proc'] == p)
    ws2.append([p, len(ks), '、'.join(k for k in ks if k in KEY_CTRLS), n_def])
ws2.append(['合计', 16, '8个', len(ROWS)])
autowidth(ws2, [12, 10, 40, 12]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_业务控制点清单.xlsx')); print('att03 done')

# ============================================================
# 附件04 缺陷整改进度与责任台账（24条）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '整改进度台账'
write_title(ws, '棉朵BloomBaby · 附件04 缺陷整改进度与责任台账（24条，基准日%s）' % BASE.isoformat(), 7)
ws.append([])
hdr = ['缺陷编号', '整改措施', '责任部门', '责任人', '计划完成日', '实际完成日', '当前状态']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in ROWS:
    ws.append([r['id'], r['measure'], CTRLS[r['ctrl']][4], r['owner'],
               r['plan'].isoformat(), r['done'] or '—', r['status']])
autowidth(ws, [14, 80, 12, 14, 12, 12, 16]); wrap_all(ws, 4)

ws2 = wb.create_sheet('台账口径')
ws2.append(['口径项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('台账范围', '24项缺陷全部有整改责任与措施安排，无遗漏'),
 ('计划完成日', '整改期限前7日（DEF-03），作为计划管控节点'),
 ('实际完成日', '整改措施全部落地并提交复核的日期；未完成留空',
 ),
 ('当前状态', '与DEF-04状态机一致：待整改/整改中/已整改待复核/复核通过/复核不通过·退回整改'),
 ('复核衔接', '复核结论与复核日期见附件05；复核通过（含部分有效）为关闭口径'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_缺陷整改进度与责任台账.xlsx')); print('att04 done')

# ============================================================
# 附件05 缺陷复核验收记录（10条）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '复核验收记录'
write_title(ws, '棉朵BloomBaby · 附件05 缺陷复核验收记录（10条，内审部复核，基准日%s）' % BASE.isoformat(), 7)
ws.append([])
hdr = ['缺陷编号', '复核日期', '复核人', '复核结论', '整改有效性', '残余评级意见', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for i in sorted(REVIEW):
    rv = REVIEW[i]; r = ROWS[i]
    eff = '整改有效' if '有效）' in rv['concl'] and '部分' not in rv['concl'] else ('整改部分有效' if '部分' in rv['concl'] else '整改无效')
    ws.append([r['id'], rv['date'], rv['reviewer'], rv['concl'], eff, r['resid'], rv['remark']])
autowidth(ws, [14, 12, 14, 20, 12, 14, 60]); wrap_all(ws, 4)

ws2 = wb.create_sheet('复核口径')
ws2.append(['口径项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('复核范围', '已整改提交复核的10项缺陷（复核通过9项+复核不通过1项），未提交复核的不在本表'),
 ('复核时限', '整改完成后5个工作日内复核（DEF-04），本表复核日期均在时限内'),
 ('复核结论', '通过（整改有效）=控制已修复；通过（整改部分有效）=部分环节仍存风险；不通过（退回整改）=退回重新整改'),
 ('残余评级', '按DEF-05：有效→低；部分有效→原级降一级；不通过→维持当前定级'),
 ('勾稽关系', '复核通过项在附件04状态=复核通过；已整改待复核项（DEF-2025-004/018）无本表记录'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_缺陷复核验收记录.xlsx')); print('att05 done')

# ============================================================
# deliverable《内部控制缺陷登记分级台账与整改复核报告（2025Q4）.xlsx》（6 sheets）
# ============================================================
STATUS_ORDER = ['复核通过', '已整改待复核', '复核不通过·退回整改', '整改中', '待整改']
def status_cell(r):
    if r['status'] == '复核通过':
        return '复核通过（%s）' % ('整改有效' if '部分' not in REVIEW[r['i']]['concl'] else '整改部分有效')
    return r['status']

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '台账总览'
write_title(ws, '棉朵BloomBaby · 内部控制缺陷登记分级台账与整改复核报告 · 台账总览（2025Q4 · 基准日%s · DEF-01~10）' % BASE.isoformat(), 15)
ws.append([])
hdr = ['缺陷编号', '发现日期', '发现来源', '涉及控制点', '业务环节', '缺陷类型', '涉及金额(万)', '频次',
       '影响档', '可能性档', '定级', '整改期限', '责任人', '复核状态', '残余评级']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in ROWS:
    ws.append([r['id'], r['date'], r['src'], r['ctrl'], r['proc'], r['dtype'], r['amt'], r['freq'],
               r['imp'], r['lik'], r['grade'], r['dl'].isoformat(), r['owner'],
               status_cell(r), r['resid']])
autowidth(ws, [14, 11, 13, 10, 8, 10, 11, 7, 8, 10, 8, 11, 14, 18, 9]); wrap_all(ws, 4)

ws = wb.create_sheet('分级统计')
write_title(ws, '报告 · 分级统计（分母=24项缺陷）', 6)
ws.append([])
ws.append(['一、定级分布']); style_header(ws, ws.max_row, 6)
ws.append(['定级', '缺陷数', '占比%', '编号清单', '', '']); style_header(ws, ws.max_row, 6)
for g in ['重大', '重要', '一般']:
    ids = '、'.join(r['id'][-3:] for r in ROWS if r['grade'] == g)
    ws.append([g, gc[g], round(gc[g] / 24 * 100, 1), ids, '', ''])
ws.append(['合计', 24, 100.0, '—', '', ''])
ws.append([])
ws.append(['二、复核状态分布']); style_header(ws, ws.max_row, 6)
ws.append(['状态', '缺陷数', '占比%', '说明', '', '']); style_header(ws, ws.max_row, 6)
status_desc = {'复核通过': '整改有效7+部分有效2，已关闭', '已整改待复核': '等待内审复核',
               '复核不通过·退回整改': '复核退回重新整改', '整改中': '整改措施执行中', '待整改': '尚未启动整改'}
for s in STATUS_ORDER:
    n = sc.get(s, 0)
    if n:
        ws.append([s, n, round(n / 24 * 100, 1), status_desc[s], '', ''])
ws.append([])
ws.append(['三、发现来源×定级']); style_header(ws, ws.max_row, 6)
ws.append(['发现来源', '缺陷数', '重大', '重要', '一般', '备注']); style_header(ws, ws.max_row, 6)
for s in src_order:
    c = src_cross[s]
    ws.append([s, sum(c.values()), c['重大'], c['重要'], c['一般'],
               '内审发现缺陷定级偏高（重大占比50%）' if s == '内部审计' else '—'])
ws.append([])
ws.append(['四、业务环节×定级']); style_header(ws, ws.max_row, 6)
ws.append(['业务环节', '缺陷数', '重大', '重要', '一般', '关键控制点缺陷数']); style_header(ws, ws.max_row, 6)
for p in proc_order:
    c = proc_cross[p]
    nk = sum(1 for r in ROWS if r['proc'] == p and r['key'])
    ws.append([p, sum(c.values()), c['重大'], c['重要'], c['一般'], nk])
ws.append([])
ws.append(['补充口径', '关键控制点缺陷=%d项（CTRL-01/02/04/06/08/10/11/16）；设计缺陷=%d项（DEF-2025-001/006/009/017/023）；涉及金额合计=%d万元' % (
    len(key_defects), len(design_defects), sum(r['amt'] for r in ROWS)), '', '', '', ''])
autowidth(ws, [16, 10, 10, 60, 30, 20]); wrap_all(ws, 4)

ws = wb.create_sheet('超期与临期预警')
write_title(ws, '报告 · 超期与临期预警（基准日%s，DEF-06）' % BASE.isoformat(), 8)
ws.append([])
ws.append(['预警类别', '缺陷编号', '定级', '发现来源', '涉及控制点', '当前状态', '期限/完成日', '超期或剩余天数']); style_header(ws, ws.max_row, 8)
for r, d in warn_fix_over:
    ws.append(['整改超期', r['id'], r['grade'], r['src'], r['ctrl'], r['status'], r['dl'].isoformat(), '超期%d天' % d])
for r, d in warn_rev_over:
    rdl = add_workdays(r['done_d'], REVIEW_WORKDAYS)
    ws.append(['复核超期', r['id'], r['grade'], r['src'], r['ctrl'], r['status'], '完成%s/复核时限%s' % (r['done'], rdl.isoformat()), '超期%d天' % d])
for r, d in warn_fix_near:
    ws.append(['整改临期', r['id'], r['grade'], r['src'], r['ctrl'], r['status'], r['dl'].isoformat(), '剩余%d天' % d])
for r, d in warn_rev_near:
    rdl = add_workdays(r['done_d'], REVIEW_WORKDAYS)
    ws.append(['复核临期', r['id'], r['grade'], r['src'], r['ctrl'], r['status'], '复核时限%s' % rdl.isoformat(), '剩余%d天' % d])
ws.append([])
ws.append(['汇总', '预警缺陷共%d项（重大%d/重要%d/一般%d）：整改超期%d+复核超期%d+整改临期%d+复核临期%d；超期完成标记=%s' % (
    len(warn_ids),
    sum(1 for i in warn_ids for r in ROWS if r['id'] == i and r['grade'] == '重大'),
    sum(1 for i in warn_ids for r in ROWS if r['id'] == i and r['grade'] == '重要'),
    sum(1 for i in warn_ids for r in ROWS if r['id'] == i and r['grade'] == '一般'),
    len(warn_fix_over), len(warn_rev_over), len(warn_fix_near), len(warn_rev_near),
    '、'.join(r['id'] for r in late_done) or '无'), '', '', '', '', '', '', ''])
autowidth(ws, [12, 14, 8, 13, 11, 18, 30, 14]); wrap_all(ws, 4)

ws = wb.create_sheet('整改闭环跟踪')
write_title(ws, '报告 · 整改闭环跟踪（基准日%s）' % BASE.isoformat(), 5)
ws.append([])
ws.append(['项目', '数值', '口径/说明', '', '']); style_header(ws, ws.max_row, 5)
for a, b, c in [
 ('缺陷总数', 24, '2025Q4登记缺陷（DEF-01）'),
 ('已关闭（复核通过）', len(closed), '复核通过=整改有效7+整改部分有效2'),
 ('未关闭', 24 - len(closed), '待整改6+整改中6+已整改待复核2+复核不通过1'),
 ('关闭率', '%.1f%%' % (len(closed) / 24 * 100), '9/24，分母=全部登记缺陷'),
 ('平均整改用时', '%.1f天' % avg_fix, '已关闭9项：完成日-发现日均值'),
 ('超期完成', len(late_done), '实际完成日>整改期限：' + '、'.join(r['id'] for r in late_done)),
 ('整改期限分布', '重大30日/重要60日/一般90日', 'DEF-03，自发现日起算自然日'),
]:
    ws.append([a, b, c, '', ''])
autowidth(ws, [18, 14, 80, 10, 10]); wrap_all(ws, 4)

ws = wb.create_sheet('残余评级分布')
write_title(ws, '报告 · 残余评级分布（DEF-05，基准日%s）' % BASE.isoformat(), 4)
ws.append([])
ws.append(['残余评级', '缺陷数', '占比%', '编号清单（尾号）']); style_header(ws, ws.max_row, 4)
for g in ['重大', '重要', '一般', '低']:
    ids = [r for r in ROWS if r['resid'] == g]
    ws.append([g, len(ids), round(len(ids) / 24 * 100, 1),
               '、'.join(r['id'][-3:] for r in ids)])
ws.append([])
ws.append(['口径', '未关闭/复核不通过=当前定级存续；复核通过·整改有效=低；复核通过·部分有效=原级降一级', '', ''])
autowidth(ws, [12, 10, 10, 90]); wrap_all(ws, 4)

ws = wb.create_sheet('复核与口径说明')
write_title(ws, '报告 · 复核与闭环清单（7项）+ 口径说明', 4)
ws.append([])
ws.append(['序号', '复核/闭环项', '责任方/依据', '时限']); style_header(ws, ws.max_row, 4)
for a in [
 ('1', 'DEF-2025-006（重要，复核不通过退回）重新整改方案3日内上会', '供应链部-刘洋 / DEF-04', '2026-01-12前'),
 ('2', 'DEF-2025-004（重大，复核超期43天）优先安排复核并追责复核积压', '内审部 / DEF-06', '2026-01-12前'),
 ('3', 'DEF-2025-002（一般）整改超期1天限期完成并提交复核', '仓储部-周涛 / DEF-03', '2026-01-13前'),
 ('4', 'DEF-2025-011/012（重要）整改临期≤5天，责任人日报进展', '运营部-赵敏/财务部-吴凯 / DEF-06', '2026-01-14前'),
 ('5', 'DEF-2025-018（重要）已整改待复核，复核时限2026-01-13前完成', '内审部 / DEF-04', '2026-01-13前'),
 ('6', '重大缺陷6项整改闭环率跟踪：已关闭4/6，未关闭2（023待整改/004待复核）', '风控与内审部 / DEF-02', '每周五'),
 ('7', '台账数字复核：定级6/9/9、状态9/1/2/6/6、残余2/8/7/7与附件02~05一致性核对', '数据分析 / DEF-10', '2026-01-13前'),
]:
    ws.append(list(a))
ws.append([])
ws.append(['说明项', '内容', '', '']); style_header(ws, ws.max_row, 4)
for a, b in [
 ('登记口径', '2025Q4五来源登记缺陷24项，编号DEF-2025-001~024按发现日期排序'),
 ('定级口径', 'DEF-02矩阵：影响档（金额≥50高/10-50中/<10低）×可能性档（频次≥5或设计+关键=高；频次3-4或设计=中；其余=低）；结果重大6/重要9/一般9'),
 ('期限口径', '整改期限=发现+30/60/90自然日；复核时限=完成+5工作日；基准日2026-01-09，临期≤7天'),
 ('预警口径', '整改超期2（002超1天/006超13天）+复核超期1（004超43天）+整改临期2（011剩2天/012剩5天）+复核临期1（018剩4天），涉及6项缺陷'),
 ('残余口径', '残余评级=重大2/重要8/一般7/低7；未关闭存续定级，有效通过降为低，部分有效降一级'),
 ('数据来源', '全部数字可由附件02~05按DEF-01~10独立复算；附件04状态与附件05复核记录逐条勾稽'),
]:
    ws.append([a, b, '', ''])
autowidth(ws, [8, 90, 26, 18]); wrap_all(ws, 4)
wb.save(os.path.join(DEL, '内部控制缺陷登记分级台账与整改复核报告（2025Q4）.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = dict(
    base_date=BASE.isoformat(), quarter=Q4,
    defect_total=len(ROWS),
    grade=gc,
    status=sc,
    closed=len(closed), open_n=len(ROWS) - len(closed),
    close_rate=round(len(closed) / len(ROWS) * 100, 1),
    avg_fix_days=avg_fix,
    residual=rc,
    warnings=dict(
        fix_overdue=[(r['id'], r['grade'], d) for r, d in warn_fix_over],
        review_overdue=[(r['id'], r['grade'], d) for r, d in warn_rev_over],
        fix_near=[(r['id'], r['grade'], d) for r, d in warn_fix_near],
        review_near=[(r['id'], r['grade'], d) for r, d in warn_rev_near],
        warn_defect_n=len(warn_ids),
        late_done=[r['id'] for r in late_done],
    ),
    src_cross={k: src_cross[k] for k in src_order},
    proc_cross={k: proc_cross[k] for k in proc_order},
    key_ctrl_defects=len(key_defects), design_defects=len(design_defects),
    amt_total=sum(r['amt'] for r in ROWS),
    defects=[dict(id=r['id'], date=r['date'], src=r['src'], ctrl=r['ctrl'], proc=r['proc'],
                  dtype=r['dtype'], amt=r['amt'], freq=r['freq'], imp=r['imp'],
                  lik=r['lik'], grade=r['grade'], dl=r['dl'].isoformat(),
                  status=r['status'], done=r['done'], resid=r['resid'], key=r['key'])
             for r in ROWS],
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
