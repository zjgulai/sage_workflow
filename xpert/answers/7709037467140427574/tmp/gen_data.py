#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037467140427574 跟踪安全整改进度（P1 meta_hit=true）
# 场景：棉朵BloomBaby 2025Q4安全整改事项季度跟踪——60件事项
#       状态机（下发→整改→复查→闭环/升级）+逾期天数分级升级（提醒/督办/问责）
#       +闭环率/按期完成率统计+瓶颈归因。基准日2025-12-31。
# 全部关键数字由本脚本重算并断言：状态分布、逾期分级、复查时限、闭环率、按期完成率。

import json
import os
import sys
from datetime import date, timedelta

import openpyxl
from openpyxl.styles import Font

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037467140427574'
BASE = date(2025, 12, 31)          # 跟踪基准日（Q4末/督办会前）
HOLIDAYS = {date(2026, 1, 1), date(2026, 1, 2), date(2026, 1, 3)}  # 元旦假期（TR-05顺延）
SLA = {'S1': 14, 'S2': 30, 'S3': 45, 'S4': 60}   # TR-02 整改时限（天，自下发日期）
SEV_NAME = {'S1': 'S1重大', 'S2': 'S2较大', 'S3': 'S3一般', 'S4': 'S4轻微'}
DEPT_BY_SITE = {
    '冷链仓': '冷链管理部', '物流分拣中心': '物流分拣部',
    '华东仓': '仓储运营部', '华南仓': '仓储运营部', '华北仓': '仓储运营部',
}
OWNERS = {
    '门店运营部': ['陈静', '刘洋', '赵敏', '孙倩'],
    '仓储运营部': ['周凯', '吴桐', '郑浩', '王磊'],
    '冷链管理部': ['冯雪', '褚鹏'],
    '物流分拣部': ['卫兰', '蒋涛'],
    '设施工程部': ['高翔', '罗洁'],
}
REVIEWERS = ['安全管理部-钱七', '内控部-孙八', '安全管理部-李九']


def d(s):
    return date.fromisoformat(s) if s else None


def dept_of(site):
    if site.startswith('门店'):
        return '门店运营部'
    return DEPT_BY_SITE[site]


def workdays_between(d1, d2):
    """(d1, d2] 区间内的工作日数（周一至周五，剔除法定节假日）。"""
    if d2 <= d1:
        return 0
    n, cur = 0, d1
    while cur < d2:
        cur += timedelta(days=1)
        if cur.weekday() < 5 and cur not in HOLIDAYS:
            n += 1
    return n


def review_deadline(report):
    """报完成次日起第5个工作日 = 复查截止日（TR-05）。"""
    cnt, cur = 0, report
    while True:
        cur += timedelta(days=1)
        if cur.weekday() < 5 and cur not in HOLIDAYS:
            cnt += 1
            if cnt == 5:
                return cur


# ---------- 整改事项台账（附件01，60件） ----------
# 字段: src=来源 cat=类别 site=场所 sev=严重度 issue=下发日 start=启动日
#       prog=最新进度% report=报完成日 rres=复查结果 rdate=复查日 close=闭环日 remark=备注
ITEMS = []


def mk(src, cat, site, sev, issue, start=None, prog=0, report=None,
       rres=None, rdate=None, close=None, remark=''):
    ITEMS.append(dict(src=src, cat=cat, site=site, sev=sev,
                      issue=d(issue), start=d(start) if start else None,
                      prog=prog, report=d(report) if report else None,
                      rres=rres, rdate=d(rdate) if rdate else None,
                      close=d(close) if close else None, remark=remark))


SRC_Q3 = '2025Q3综合安全检查'
SRC_MON = '2025年10月月度安全巡检'
SRC_D11 = '双11大促专项检查'
SRC_CL = '冷链专项检查'
SRC_AUD = '内部审计'
SRC_UP = '上级督查反馈'
SRC_SEL = '隐患自查上报'
SRC_ST = '门店季度安全检查'

# ===== A. 已闭环22（按期16 + 逾期闭环6） =====
# ---- 按期闭环16（闭环日期<=计划完成日）----
mk(SRC_Q3, '仓储货架-锚固检测', '华东仓', 'S1', '2025-09-05', start='2025-09-08', prog=100,
   report='2025-09-12', rres='合格', rdate='2025-09-15', close='2025-09-16',
   remark='首次复查不合格（09-08报完成、09-10复查），整改后二次复查合格')
mk(SRC_Q3, '门店消防-应急照明', '门店-静安', 'S1', '2025-09-10', start='2025-09-12', prog=100,
   report='2025-09-18', rres='合格', rdate='2025-09-22', close='2025-09-23')
mk(SRC_D11, '叉车作业-防撞条加装', '华南仓', 'S2', '2025-10-08', start='2025-10-12', prog=100,
   report='2025-10-30', rres='合格', rdate='2025-11-04', close='2025-11-05')
mk(SRC_Q3, '用电安全-配电箱漏保', '华北仓', 'S2', '2025-10-12', start='2025-10-16', prog=100,
   report='2025-11-04', rres='合格', rdate='2025-11-07', close='2025-11-10')
mk(SRC_ST, '门店防盗-监控盲区', '门店-南京路', 'S2', '2025-10-15', start='2025-10-20', prog=100,
   report='2025-11-07', rres='合格', rdate='2025-11-12', close='2025-11-13')
mk(SRC_CL, '冷链温控-探头校准', '冷链仓', 'S2', '2025-10-20', start='2025-10-24', prog=100,
   report='2025-11-12', rres='合格', rdate='2025-11-17', close='2025-11-18')
mk(SRC_D11, '分拣作业-传送带防护', '物流分拣中心', 'S2', '2025-10-25', start='2025-10-28', prog=100,
   report='2025-11-18', rres='合格', rdate='2025-11-21', close='2025-11-24')
mk(SRC_MON, '用电安全-插排整改', '门店-浦东', 'S2', '2025-10-28', start='2025-11-01', prog=100,
   report='2025-11-20', rres='合格', rdate='2025-11-25', close='2025-11-26')
mk(SRC_Q3, '门店消防-灭火器配置', '门店-深圳南山', 'S3', '2025-09-15', start='2025-09-20', prog=100,
   report='2025-10-24', rres='合格', rdate='2025-10-28', close='2025-10-29',
   remark='首次复查不合格（10-20报完成、10-22复查），整改后二次复查合格')
mk(SRC_Q3, '应急管理-应急物资储备', '华南仓', 'S3', '2025-09-20', start='2025-09-25', prog=100,
   report='2025-10-28', rres='合格', rdate='2025-10-31', close='2025-11-03')
mk(SRC_Q3, '防汛防台风-排水沟清理', '华北仓', 'S3', '2025-10-05', start='2025-10-10', prog=100,
   report='2025-11-12', rres='合格', rdate='2025-11-17', close='2025-11-18')
mk(SRC_ST, '应急管理-疏散标识完善', '门店-成都春熙', 'S3', '2025-11-05', start='2025-11-10', prog=100,
   report='2025-12-15', rres='合格', rdate='2025-12-18', close='2025-12-19')
mk(SRC_MON, '职业健康-劳保配备', '华南仓', 'S3', '2025-11-08', start='2025-11-12', prog=100,
   report='2025-12-17', rres='合格', rdate='2025-12-22', close='2025-12-23')
mk(SRC_Q3, '门店环境-绿植遮挡清理', '门店-北京朝阳', 'S4', '2025-09-25', start='2025-10-01', prog=100,
   report='2025-11-18', rres='合格', rdate='2025-11-21', close='2025-11-24')
mk(SRC_AUD, '环境卫生-垃圾清运', '华东仓', 'S4', '2025-10-10', start='2025-10-15', prog=100,
   report='2025-12-03', rres='合格', rdate='2025-12-08', close='2025-12-09')
mk(SRC_ST, '应急管理-应急灯更换', '门店-广州天河', 'S4', '2025-10-20', start='2025-10-24', prog=100,
   report='2025-12-12', rres='合格', rdate='2025-12-16', close='2025-12-17')
# ---- 逾期闭环6（闭环日期>计划完成日，仍<=基准日）----
mk(SRC_Q3, '门店防盗-门禁到位率', '门店-北京朝阳', 'S2', '2025-10-15', start='2025-10-22', prog=100,
   report='2025-11-20', rres='合格', rdate='2025-11-25', close='2025-11-28')
mk(SRC_Q3, '门店消防-灭火器年检', '门店-静安', 'S3', '2025-09-20', start='2025-09-25', prog=100,
   report='2025-11-10', rres='合格', rdate='2025-11-14', close='2025-11-17')
mk(SRC_CL, '冷链温控-库温记录留存', '冷链仓', 'S3', '2025-10-22', start='2025-10-26', prog=100,
   report='2025-12-10', rres='合格', rdate='2025-12-15', close='2025-12-16')
mk(SRC_AUD, '职业健康-防暑降温物资', '华东仓', 'S3', '2025-10-26', start='2025-11-01', prog=100,
   report='2025-12-15', rres='合格', rdate='2025-12-19', close='2025-12-22',
   remark='首次复查不合格（12-08报完成、12-10复查），整改后二次复查合格')
mk(SRC_Q3, '仓储工具-工具归位', '华北仓', 'S4', '2025-10-15', start='2025-10-20', prog=100,
   report='2025-12-18', rres='合格', rdate='2025-12-23', close='2025-12-24')
mk(SRC_D11, '环境标识-标识更新', '物流分拣中心', 'S4', '2025-10-25', start='2025-10-30', prog=100,
   report='2025-12-26', rres='合格', rdate='2025-12-29', close='2025-12-30')

# ===== B. 复查不合格-退回整改2 =====
mk(SRC_Q3, '仓储货架-立柱变形加固', '华东仓', 'S2', '2025-10-15', start='2025-10-20', prog=45,
   report='2025-11-12', rres='不合格', rdate='2025-11-19',
   remark='复查不合格退回：焊缝未达标，重新整改中（自2025-11-19起7日内重新整改并报复查）')
mk(SRC_ST, '门店防盗-监控录像保存', '门店-南京路', 'S3', '2025-11-01', start='2025-11-10', prog=35,
   report='2025-12-10', rres='不合格', rdate='2025-12-17',
   remark='复查不合格退回：录像保存周期不足90天，重新整改中（自2025-12-17起7日内重新整改并报复查）')

# ===== C. 待复查5（报完成<=基准日，未复查） =====
mk(SRC_Q3, '门店消防-喷淋系统维保', '华南仓', 'S1', '2025-10-20', start='2025-10-25', prog=100,
   report='2025-12-08')
mk(SRC_D11, '叉车作业-充电区改造', '华北仓', 'S2', '2025-11-05', start='2025-11-12', prog=100,
   report='2025-12-12')
mk(SRC_ST, '门店防盗-报警联动测试', '门店-浦东', 'S2', '2025-11-10', start='2025-11-18', prog=100,
   report='2025-12-15')
mk(SRC_CL, '冷链设备-制冷维保', '冷链仓', 'S3', '2025-10-28', start='2025-11-05', prog=100,
   report='2025-12-19')
mk(SRC_Q3, '应急管理-应急物资补充', '华东仓', 'S3', '2025-11-12', start='2025-11-20', prog=100,
   report='2025-12-26')

# ===== D. 逾期21（问责7/督办8/提醒6，计划完成日<基准日，未报完成） =====
# ---- 问责级7（逾期>=15天，计划完成日<=2025-12-16）----
mk(SRC_UP, '门店消防-通道堵塞清理', '门店-静安', 'S1', '2025-11-20', start='2025-11-25', prog=60)
mk(SRC_Q3, '仓储货架-超载限载标识', '华东仓', 'S1', '2025-11-25', start='2025-12-01', prog=75)
mk(SRC_CL, '冷链温控-温度超限应急', '冷链仓', 'S1', '2025-11-28', start='2025-12-05', prog=55)
mk(SRC_Q3, '门店防盗-门禁系统更换', '门店-深圳南山', 'S2', '2025-10-15', start='2025-10-22', prog=80)
mk(SRC_MON, '用电安全-线路整改', '门店-南京路', 'S2', '2025-11-05', start='2025-11-15', prog=70)
mk(SRC_D11, '分拣作业-叉车行人混行', '物流分拣中心', 'S2', '2025-11-01', start='2025-11-10', prog=50)
mk(SRC_ST, '门店消防-疏散演练整改', '门店-成都春熙', 'S2', '2025-11-08', start='2025-11-18', prog=65)
# ---- 督办级8（逾期8~14天，计划完成日2025-12-17~12-23）----
mk(SRC_ST, '门店防盗-监控补盲', '门店-北京朝阳', 'S2', '2025-11-18', start='2025-11-22', prog=60)
mk(SRC_Q3, '仓储货架-锚固复查加固', '华北仓', 'S2', '2025-11-20', start='2025-11-25', prog=45)
mk(SRC_CL, '冷链库门-密封条更换', '冷链仓', 'S2', '2025-11-22', start='2025-11-26', prog=55)
mk(SRC_MON, '用电安全-配电箱复检', '门店-广州天河', 'S2', '2025-11-23', start='2025-11-27', prog=50)
mk(SRC_ST, '应急管理-应急灯补充', '门店-南京路', 'S3', '2025-11-03', start='2025-11-10', prog=40)
mk(SRC_Q3, '仓储货架-通道标线整改', '华东仓', 'S3', '2025-11-05', start='2025-11-12', prog=55)
mk(SRC_D11, '门店消防-灭火器配置', '物流分拣中心', 'S3', '2025-11-07', start='2025-11-14', prog=35)
mk(SRC_MON, '职业健康-工位人因改造', '门店-静安', 'S3', '2025-11-08', start='2025-11-15', prog=60)
# ---- 提醒级6（逾期1~7天，计划完成日2025-12-24~12-30）----
mk(SRC_ST, '门店环境-绿植修剪', '门店-浦东', 'S3', '2025-11-09', start='2025-11-15', prog=50)
mk(SRC_Q3, '仓储工具-工具箱配齐', '华南仓', 'S3', '2025-11-11', start='2025-11-18', prog=65)
mk(SRC_CL, '冷链食品-虫害防治', '冷链仓', 'S3', '2025-11-13', start='2025-11-20', prog=45)
mk(SRC_ST, '应急管理-疏散标识', '门店-北京朝阳', 'S4', '2025-10-25', start='2025-10-30', prog=70)
mk(SRC_AUD, '环境卫生-5S整顿', '华东仓', 'S4', '2025-10-27', start='2025-11-01', prog=80)
mk(SRC_D11, '环境标识-地面标识', '物流分拣中心', 'S4', '2025-10-29', start='2025-11-03', prog=60)

# ===== E. 已下发未启动3（计划完成日>基准日） =====
mk(SRC_Q3, '仓储消防-立体库区域验收', '华北仓', 'S3', '2025-12-05', prog=0,
   remark='华北仓新启用立体库区域，待区域移交后启动')
mk(SRC_ST, '应急管理-预案修订', '门店-成都春熙', 'S4', '2025-12-08', prog=0,
   remark='门店季度安全检查后续项，责任人未确认')
mk(SRC_MON, '消防安全-喷淋联动调试', '华北仓', 'S4', '2025-12-10', prog=0,
   remark='华北仓新启用立体库区域消防喷淋联动调试，待区域移交后启动')

# ===== F. 滞后预警2（计划完成日>基准日，进度<预期×70%） =====
mk(SRC_ST, '门店消防-消防演练整改', '门店-静安', 'S3', '2025-11-20', start='2025-12-01', prog=40)
mk(SRC_Q3, '防汛防台风-排水沟清理', '华南仓', 'S4', '2025-11-25', start='2025-12-05', prog=25)

# ===== G. 正常整改中5（计划完成日>基准日，进度>=预期×70%） =====
mk(SRC_CL, '冷链温控-温控校准', '冷链仓', 'S2', '2025-12-05', start='2025-12-10', prog=75)
mk(SRC_ST, '门店消防-防火检查整改', '门店-南京路', 'S3', '2025-12-08', start='2025-12-12', prog=55)
mk(SRC_AUD, '特种设备-年检报审', '物流分拣中心', 'S3', '2025-12-10', start='2025-12-15', prog=50)
mk(SRC_Q3, '用电安全-用电安全检查', '华东仓', 'S3', '2025-12-12', start='2025-12-16', prog=45)
mk(SRC_ST, '门店环境-绿植整治', '门店-广州天河', 'S4', '2025-12-15', start='2025-12-18', prog=35)

assert len(ITEMS) == 60, f'items={len(ITEMS)}'

# ---------- 派生字段：计划完成日/逾期天数 ----------
for it in ITEMS:
    it['dept'] = dept_of(it['site'])
    it['plan'] = it['issue'] + timedelta(days=SLA[it['sev']])
    it['od_days'] = (BASE - it['plan']).days if it['plan'] < BASE else 0
    it['expected'] = round((BASE - it['issue']).days / (it['plan'] - it['issue']).days * 100, 1)


def od_tier(od_days):
    if od_days >= 15:
        return '问责'
    if od_days >= 8:
        return '督办'
    if od_days >= 1:
        return '提醒'
    return ''


# ---------- TR-03 状态判定 ----------
def judge(it):
    closed = bool(it['close'] and it['rres'] == '合格' and it['close'] <= BASE)
    if closed:
        return '已闭环'
    if it['rres'] == '不合格':
        return '复查不合格-退回整改'
    if it['report'] and it['report'] <= BASE:
        return '待复查'
    if it['plan'] < BASE:
        return f"逾期-{od_tier(it['od_days'])}"
    if not it['start']:
        return '已下发未启动'
    if it['prog'] < it['expected'] * 0.7:
        return '滞后预警'
    return '正常整改中'


for it in ITEMS:
    it['state'] = judge(it)
    it['tier'] = it['state'].split('-', 1)[1] if it['state'].startswith('逾期-') else ''
    it['review_overdue'] = bool(
        it['state'] == '待复查' and workdays_between(it['report'], BASE) > 5)
    it['review_workdays'] = workdays_between(it['report'], BASE) if it['report'] else 0

# ---------- 断言：目标分布 ----------
from collections import Counter

state_cnt = Counter(i['state'] for i in ITEMS)
EXPECT = {
    '已闭环': 22, '复查不合格-退回整改': 2, '待复查': 5,
    '逾期-问责': 7, '逾期-督办': 8, '逾期-提醒': 6,
    '已下发未启动': 3, '滞后预警': 2, '正常整改中': 5,
}
assert dict(state_cnt) == EXPECT, f'state mismatch: {dict(state_cnt)}'

tier_cnt = Counter(i['tier'] for i in ITEMS if i['tier'])
assert dict(tier_cnt) == {'问责': 7, '督办': 8, '提醒': 6}, dict(tier_cnt)

sev_cnt = Counter(i['sev'] for i in ITEMS)
assert dict(sev_cnt) == {'S1': 6, 'S2': 19, 'S3': 23, 'S4': 12}, dict(sev_cnt)

dept_od = Counter(i['dept'] for i in ITEMS if i['tier'])
assert dict(dept_od) == {'门店运营部': 10, '仓储运营部': 5, '冷链管理部': 3, '物流分拣部': 3}, dict(dept_od)

closed_items = [i for i in ITEMS if i['state'] == '已闭环']
ontime = [i for i in closed_items if i['close'] <= i['plan']]
late_closed = [i for i in closed_items if i['close'] > i['plan']]
assert len(ontime) == 16 and len(late_closed) == 6

due_items = [i for i in ITEMS if i['plan'] <= BASE]
assert len(due_items) == 50, len(due_items)

pend = [i for i in ITEMS if i['state'] == '待复查']
assert len(pend) == 5 and sum(1 for i in pend if i['review_overdue']) == 4

# 复查时限断言：已闭环事项 report->recheck 工作日<=5
for i in closed_items:
    assert workdays_between(i['report'], i['rdate']) <= 5, (i, 'recheck window')
    assert i['report'] <= i['rdate'] <= i['close'] <= BASE
for i in ITEMS:
    if i['rres'] == '不合格':
        assert i['report'] <= i['rdate'] <= BASE

# ---------- 汇总指标 ----------
N = len(ITEMS)
closed_n = len(closed_items)
unclosed_n = N - closed_n
overdue_n = sum(1 for i in ITEMS if i['tier'])
due_n = len(due_items)
ontime_n = len(ontime)
rates = {
    'closure': round(closed_n / N * 100, 1),
    'ontime': round(ontime_n / due_n * 100, 1),
    'overdue_of_unclosed': round(overdue_n / unclosed_n * 100, 1),
}
assert rates == {'closure': 36.7, 'ontime': 32.0, 'overdue_of_unclosed': 55.3}, rates

# 分维度闭环率/按期完成率
def dim_stats(key):
    out = {}
    for k in sorted({i[key] for i in ITEMS}):
        g = [i for i in ITEMS if i[key] == k]
        c = sum(1 for i in g if i['state'] == '已闭环')
        ot = sum(1 for i in g if i['state'] == '已闭环' and i['close'] <= i['plan'])
        du = sum(1 for i in g if i['plan'] <= BASE)
        od = sum(1 for i in g if i['tier'])
        out[k] = dict(total=len(g), closed=c,
                      closure_pct=round(c / len(g) * 100, 1),
                      due=du, ontime_closed=ot,
                      ontime_pct=round(ot / du * 100, 1) if du else None,
                      overdue=od,
                      unclosed_od_pct=round(od / (len(g) - c) * 100, 1) if len(g) - c else None)
    return out

dept_stats = dim_stats('dept')
site_grp = {i['site']: ('线下门店' if i['site'].startswith('门店') else i['site']) for i in ITEMS}
for i in ITEMS:
    i['site_grp'] = site_grp[i['site']]
site_stats = dim_stats('site_grp')
sev_stats = dim_stats('sev')

# ---------- 附件01：安全整改事项台账 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '事项总表'
write_title(ws, '附件01 安全整改事项台账（基准日2025-12-31，60件）', 15)
hdr = ['事项编号', '整改来源', '事项类别', '场所设施', '严重度', '下发日期',
       '责任部门', '责任人', '整改时限(天)', '计划完成日', '启动日期',
       '最新进度(%)', '报完成日期', '复查结果', '复查日期', '闭环日期', '备注']
ws.append(hdr)
style_header(ws, 2, len(hdr))
own_cnt = {}
for idx, i in enumerate(ITEMS, 1):
    no = f'ZG-{idx:03d}'
    i['no'] = no
    own = OWNERS[i['dept']]
    i['owner'] = own[own_cnt.get(i['dept'], 0) % len(own)]
    own_cnt[i['dept']] = own_cnt.get(i['dept'], 0) + 1
    ws.append([no, i['src'], i['cat'], i['site'], SEV_NAME[i['sev']],
               i['issue'].isoformat(), i['dept'], i['owner'], SLA[i['sev']],
               i['plan'].isoformat(),
               i['start'].isoformat() if i['start'] else '—',
               i['prog'],
               i['report'].isoformat() if i['report'] else '—',
               i['rres'] or '—',
               i['rdate'].isoformat() if i['rdate'] else '—',
               i['close'].isoformat() if i['close'] else '—',
               i['remark']])
autowidth(ws, [10, 18, 20, 14, 9, 12, 12, 9, 11, 12, 12, 11, 12, 9, 12, 12, 46])
wrap_all(ws)

ws2 = wb.create_sheet('字段口径')
write_title(ws2, '字段口径说明', 2)
ws2.append(['字段', '口径'])
style_header(ws2, 2, 2)
for r in [
    ['整改时限(天)', '按严重度：S1重大14天/S2较大30天/S3一般45天/S4轻微60天，自下发日期起算（TR-02）'],
    ['计划完成日', '下发日期+整改时限，为逾期判定基准日'],
    ['最新进度(%)', '最近一期整改进度周报（2025-12-25期）对应值；已报完成事项按100%计（TR-07）'],
    ['报完成日期', '责任部门报整改完成日期；复查不合格退回后为最近一次报完成记录'],
    ['复查结果', '安全管理部复查结论：合格/不合格；空=尚未复查（待复查）'],
    ['闭环日期', '复查合格并闭环日期；空=未闭环'],
    ['基准日', '2025-12-31，Q4整改督办会基准日'],
]:
    ws2.append(r)
autowidth(ws2, [16, 90])
wrap_all(ws2)
wb.save(os.path.join(ATT, '附件01_安全整改事项台账.xlsx'))

# ---------- 附件02：状态机与升级判定规则 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '状态机定义'
write_title(ws, '附件02 状态机与升级判定规则（TR-01~08）', 4)
ws.append(['环节', '状态/流转', '判定条件', '备注'])
style_header(ws, 2, 4)
for r in [
    ['下发', '已下发', '事项下发至责任部门，确定责任人与计划完成日', '计划完成日=下发日期+整改时限'],
    ['整改', '整改中', '责任部门实施整改，按周报进度', '进度口径见TR-07'],
    ['复查', '待复查', '报完成日期<=基准日且未闭环', '复查时限见TR-05'],
    ['复查', '复查合格→闭环', '复查结果=合格，闭环日期<=基准日', '闭环率分子'],
    ['复查', '复查不合格→退回整改', '复查结果=不合格，退回整改阶段', '7日内重新整改并报复查（TR-06）'],
    ['升级', '逾期-提醒/督办/问责', '计划完成日<基准日且未闭环未报完成', '按逾期天数分级（TR-04）'],
]:
    ws.append(r)
autowidth(ws, [10, 24, 46, 40])
wrap_all(ws)

ws = wb.create_sheet('TR规则明细')
write_title(ws, 'TR-01~08 判定规则明细', 4)
ws.append(['编号', '规则名称', '规则内容', '判定口径/边界'])
style_header(ws, 2, 4)
for r in [
    ['TR-01', '状态机与流转', '下发→整改→复查→闭环；复查不合格退回整改；逾期未闭环按TR-04升级', '闭环=复查合格且闭环日期<=基准日'],
    ['TR-02', '整改时限', 'S1重大14天/S2较大30天/S3一般45天/S4轻微60天，自下发日期起算', '计划完成日=下发日期+整改时限，为逾期判定基准'],
    ['TR-03', '状态判定优先级', '①已闭环(复查合格+闭环<=基准日)②复查不合格-退回整改③待复查(报完成<=基准日)④逾期(计划完成日<基准日且未报完成)⑤已下发未启动(无启动日期且未到期)⑥滞后预警⑦正常整改中', '按优先级自上而下判定，每项只归一个状态'],
    ['TR-04', '逾期升级分级', '逾期天数=基准日-计划完成日(自然日)：1~7天提醒级(责任部门限期整改,周报关注)、8~14天督办级(提级分管副总裁/安全总监督办,48h反馈)、≥15天问责级(纳入月度安全考核,负责人约谈,安委会通报)', '边界：逾期第7天属提醒、第8天起督办、第15天起问责；已报完成事项不判逾期，转复查时限管理'],
    ['TR-05', '复查时限', '自报完成日期次日起算5个工作日(周一至周五，法定节假日顺延)内完成复查', '>5个工作日未复查列入复查逾期清单，3个工作日内完成复查或说明延迟原因'],
    ['TR-06', '复查不合格处理', '退回整改，自复查不合格日起7日内重新整改并再次报复查', '再次报完成后重新计5个工作日复查时限'],
    ['TR-07', '进度口径', '最新进度=最近一期整改进度周报(2025-12-25期)对应值；已报完成事项进度按100%计', '台账最新进度列与周报明细一致，周报用于趋势核对'],
    ['TR-08', '统计与输出口径', '闭环率=已闭环÷全部下发；到期应闭环=计划完成日<=基准日事项数；按期完成率=按期闭环(闭环日期<=计划完成日)÷到期应闭环；逾期率=逾期未闭环÷未闭环；滞后预警=未到期且实际进度<预期进度×70%(预期进度=(基准日-下发日期)÷(计划完成日-下发日期)×100%)', '输出：状态分布/逾期升级清单/待复查队列/闭环率按期完成率统计(分维度)/瓶颈归因'],
]:
    ws.append(r)
autowidth(ws, [8, 18, 80, 50])
wrap_all(ws)

ws = wb.create_sheet('升级分级表')
write_title(ws, '逾期升级分级与处置要求（TR-04）', 5)
ws.append(['升级级别', '逾期天数', '升级条件', '处置要求', '跟踪频率'])
style_header(ws, 2, 5)
for r in [
    ['提醒级', '1~7天', '计划完成日<基准日且未闭环未报完成', '责任部门限期整改，安全管理部纳入周报关注', '周报'],
    ['督办级', '8~14天', '同上', '提级至分管副总裁/安全总监督办，48小时内反馈整改计划', '周报+专项督办'],
    ['问责级', '≥15天', '同上', '纳入部门月度安全考核，负责人约谈，安委会通报，整改资源优先保障', '日跟踪+安委会'],
]:
    ws.append(r)
autowidth(ws, [10, 12, 34, 52, 16])
wrap_all(ws)

ws = wb.create_sheet('口径说明')
write_title(ws, '口径说明', 2)
ws2rows = [
    ['基准日', '2025-12-31（Q4末，安全委员会督办会基准日）'],
    ['逾期天数', '自然日=基准日-计划完成日；计划完成日=基准日不算逾期'],
    ['按期闭环', '闭环日期<=计划完成日；逾期闭环计入闭环率但不计入按期完成率分子'],
    ['复查时限', '报完成次日起5个工作日，周一至周五，2026-01-01~01-03元旦假期顺延'],
    ['滞后预警', '仅适用于已启动、计划完成日>基准日的事项；逾期/未启动/已闭环不判滞后'],
    ['数据来源', '状态判定以附件01台账+附件04复查记录为准，进度以附件03最近一期周报核对'],
]
ws.append(['项目', '口径'])
style_header(ws, 2, 2)
for r in ws2rows:
    ws.append(r)
autowidth(ws, [14, 90])
wrap_all(ws)
wb.save(os.path.join(ATT, '附件02_状态机与升级判定规则.xlsx'))

# ---------- 附件03：整改进度周报 ----------
WEEKS = [date(2025, 12, 4), date(2025, 12, 11), date(2025, 12, 18), date(2025, 12, 25)]
# 复查不合格退回事项的周报进度覆盖（退回后重新整改爬坡）
RETURNED_WEEKLY = {
    'ZG-023': {date(2025, 12, 4): 30, date(2025, 12, 11): 35, date(2025, 12, 18): 40, date(2025, 12, 25): 45},
    'ZG-024': {date(2025, 12, 4): 80, date(2025, 12, 11): 100, date(2025, 12, 18): 30, date(2025, 12, 25): 35},
}


def reported_by(it, day):
    """事项在day时点是否已报完成且未被复查不合格退回。"""
    if not it['report'] or it['report'] > day:
        return False
    if it['rres'] == '不合格' and it['rdate'] and it['rdate'] <= day:
        return False
    return True


def weekly_prog(it, w):
    if it['no'] in RETURNED_WEEKLY:
        return RETURNED_WEEKLY[it['no']][w]
    if reported_by(it, w):
        return 100
    weeks_ago = (date(2025, 12, 25) - w).days // 7
    return max(0, min(it['prog'], it['prog'] - 10 * weeks_ago))


wb = openpyxl.Workbook()
ws = wb.active
ws.title = '周报总览'
write_title(ws, '附件03 整改进度周报（12月四期快照）', 7)
ws.append(['期次(周四)', '报送在办事项数', '本周新报完成数', '本周新闭环数',
           '期末逾期事项数', '期末待复查数', '平均进度(%)'])
style_header(ws, 2, 7)
prev = date(2025, 11, 27)
for w in WEEKS:
    sent = sum(1 for i in ITEMS if i['issue'] <= w)
    new_rep = sum(1 for i in ITEMS if i['report'] and prev < i['report'] <= w)
    new_cls = sum(1 for i in ITEMS if i['close'] and prev < i['close'] <= w)
    od_end = sum(1 for i in ITEMS
                 if i['plan'] < w and not (i['close'] and i['close'] <= w)
                 and not reported_by(i, w))
    pend_end = sum(1 for i in ITEMS
                   if reported_by(i, w)
                   and not (i['rres'] == '合格' and i['rdate'] and i['rdate'] <= w)
                   and not (i['close'] and i['close'] <= w))
    avg = round(sum(weekly_prog(i, w) for i in ITEMS) / len(ITEMS), 1)
    ws.append([w.isoformat(), sent, new_rep, new_cls, od_end, pend_end, avg])
    prev = w
autowidth(ws, [12, 14, 14, 12, 14, 14, 12])
wrap_all(ws)

ws = wb.create_sheet('周报明细')
write_title(ws, '周报明细（事项×期进度%，最近一期=台账最新进度）', 6)
ws.append(['事项编号', '场所设施', '2025-12-04期', '2025-12-11期',
           '2025-12-18期', '2025-12-25期'])
style_header(ws, 2, 6)
for i in ITEMS:
    ws.append([i['no'], i['site']] + [weekly_prog(i, w) for w in WEEKS])
autowidth(ws, [10, 16, 12, 12, 12, 12])
wrap_all(ws)
# 断言：最近一期周报进度=台账最新进度（TR-07）
for i in ITEMS:
    assert weekly_prog(i, WEEKS[-1]) == i['prog'], (i['no'], weekly_prog(i, WEEKS[-1]), i['prog'])

ws = wb.create_sheet('口径说明')
write_title(ws, '口径说明', 2)
ws.append(['项目', '口径'])
style_header(ws, 2, 2)
for r in [
    ['期次', '每周四一期，2025-12-04/12-11/12-18/12-25共四期'],
    ['进度口径', '期末整改进度快照；已报完成事项按100%计；复查不合格退回事项退回后重新计整改进度'],
    ['期末逾期数', '计划完成日<期末且未闭环未报完成（自然日口径）'],
    ['期末待复查数', '已报完成且复查结果未出且未闭环'],
    ['最新进度', '2025-12-25期进度与台账最新进度列一致（TR-07）'],
]:
    ws.append(r)
autowidth(ws, [12, 90])
wrap_all(ws)
wb.save(os.path.join(ATT, '附件03_整改进度周报.xlsx'))

# ---------- 附件04：复查验证记录 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '复查记录明细'
write_title(ws, '附件04 复查验证记录（截至基准日2025-12-31）', 10)
ws.append(['复查编号', '事项编号', '对应报完成日期', '复查日期', '复查人',
           '复查方式', '复查结果', '不合格说明', '复查时限判定', '备注'])
style_header(ws, 2, 10)
rec_no = 0


def add_review(it, report, rdate, res, fail_note='', remark=''):
    global rec_no
    rec_no += 1
    wd = workdays_between(report, rdate)
    timelimit = '时限内' if wd <= 5 else '复查逾期'
    ws.append([f'FC-{rec_no:03d}', it['no'], report.isoformat(), rdate.isoformat(),
               REVIEWERS[rec_no % len(REVIEWERS)],
               '现场复查' if res == '合格' else '现场复查+资料核验',
               res, fail_note or '—', f'{wd}个工作日/{timelimit}', remark])


# 22条已闭环：各1条合格记录；其中3条有前置不合格记录
PRIOR_FAIL = {'ZG-001', 'ZG-009', 'ZG-020'}
PRIOR_FAIL_INFO = {
    'ZG-001': ('2025-09-08', date(2025, 9, 10), '货架锚固螺栓紧固力矩不足'),
    'ZG-009': ('2025-10-20', date(2025, 10, 22), '灭火器配置数量不足且部分过期'),
    'ZG-020': ('2025-12-08', date(2025, 12, 10), '防暑降温物资发放台账不完整'),
}
for it in closed_items:
    if it['no'] in PRIOR_FAIL_INFO:
        r1, rd1, note = PRIOR_FAIL_INFO[it['no']]
        add_review(it, d(r1), rd1, '不合格', note, '退回整改后再次报完成')
    add_review(it, it['report'], it['rdate'], '合格', remark=it['remark'])
# 2条退回：各1条不合格记录
for it in ITEMS:
    if it['state'] == '复查不合格-退回整改':
        note = '焊缝未达标' if '立柱' in it['cat'] else '录像保存周期不足90天'
        add_review(it, it['report'], it['rdate'], '不合格', note, '退回整改，7日内重新整改并报复查')
assert rec_no == 27, rec_no
# 断言：合格复查记录均在5个工作日内
for row in ws.iter_rows(min_row=3, values_only=True):
    if row[6] == '合格':
        assert '时限内' in row[8], row

autowidth(ws, [10, 10, 14, 12, 16, 14, 9, 34, 14, 30])
wrap_all(ws)

ws = wb.create_sheet('待复查队列')
write_title(ws, '待复查队列（5条，含复查时限判定）', 7)
ws.append(['事项编号', '场所设施', '报完成日期', '复查截止日期',
           '已过工作日数', '是否复查逾期', '备注'])
style_header(ws, 2, 7)
for it in pend:
    dl = review_deadline(it['report'])
    ws.append([it['no'], it['site'], it['report'].isoformat(), dl.isoformat(),
               it['review_workdays'], '是' if it['review_overdue'] else '否',
               '超5个工作日未复查，3个工作日内完成或说明原因' if it['review_overdue'] else '复查时限内'])
autowidth(ws, [10, 14, 12, 14, 12, 12, 40])
wrap_all(ws)
assert sum(1 for i in pend if i['review_overdue']) == 4

ws = wb.create_sheet('口径说明')
write_title(ws, '口径说明', 2)
ws.append(['项目', '口径'])
style_header(ws, 2, 2)
for r in [
    ['复查时限', '自报完成日期次日起5个工作日（周一至周五，2026-01-01~01-03元旦假期顺延）'],
    ['复查逾期', '报完成至基准日已过工作日>5个工作日'],
    ['复查不合格', '退回整改，自复查不合格日起7日内重新整改并报复查'],
    ['记录范围', '截至基准日全部复查事件；待复查事项尚无复查记录，见待复查队列表'],
]:
    ws.append(r)
autowidth(ws, [12, 90])
wrap_all(ws)
wb.save(os.path.join(ATT, '附件04_复查验证记录.xlsx'))

# ---------- 附件05：场所责任映射与归因口径 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '场所责任映射'
write_title(ws, '附件05 场所-责任部门映射', 4)
ws.append(['场所设施', '场所类型', '责任部门', '责任人/负责人'])
style_header(ws, 2, 4)
site_owner = {'门店运营部': '区域运营总监-马晓芸', '仓储运营部': '仓储运营总监-高翔',
              '冷链管理部': '冷链管理经理-冯雪', '物流分拣部': '分拣中心经理-蒋涛'}
for site in ['门店-静安', '门店-南京路', '门店-浦东', '门店-深圳南山', '门店-北京朝阳',
             '门店-成都春熙', '门店-广州天河', '华东仓', '华南仓', '华北仓', '冷链仓', '物流分拣中心']:
    dept = dept_of(site)
    ws.append([site, '线下门店' if site.startswith('门店') else '物流设施',
               dept, site_owner[dept]])
autowidth(ws, [16, 12, 14, 20])
wrap_all(ws)

ws = wb.create_sheet('归因维度映射')
write_title(ws, '事项类别-归因维度映射', 3)
ws.append(['归因维度', '事项类别示例', '说明'])
style_header(ws, 2, 3)
for r in [
    ['人', '职业健康-劳保配备/防暑降温、工位人因改造', '人员配备/培训/防护不到位'],
    ['机', '叉车作业-防撞条/充电区改造、冷链设备-制冷维保、特种设备-年检', '设备设施本身缺陷或维保不足'],
    ['环', '门店环境-绿植/5S、环境卫生-垃圾清运/标识', '现场环境与秩序管理'],
    ['管', '门店消防-疏散演练/通道堵塞、应急管理-预案/物资、用电安全-线路/配电箱、门店防盗-门禁/监控、仓储货架-锚固/超载、冷链温控-探头/库温/温度超限', '制度执行与管理闭环缺陷'],
]:
    ws.append(r)
autowidth(ws, [8, 60, 40])
wrap_all(ws)

ws = wb.create_sheet('瓶颈归因口径')
write_title(ws, '瓶颈归因统计口径', 3)
ws.append(['统计维度', '指标', '判定说明'])
style_header(ws, 2, 3)
for r in [
    ['责任部门', '逾期数/问责数/未闭环数/未闭环逾期率', '逾期数最多者为绝对瓶颈；未闭环逾期率=逾期数÷未闭环数，最高者为风险最集中部门'],
    ['场所设施', '同上+未启动数', '未启动事项按场所聚集识别承接能力瓶颈'],
    ['事项类别', '逾期数/复查不合格数', '识别高频缺陷类别，指导专项治理'],
    ['严重度', '状态构成', 'S1/S2清零进度单独关注'],
]:
    ws.append(r)
autowidth(ws, [12, 40, 60])
wrap_all(ws)

ws = wb.create_sheet('边界判例')
write_title(ws, '边界判例口径', 2)
ws.append(['判例', '口径'])
style_header(ws, 2, 2)
for r in [
    ['计划完成日=基准日', '不算逾期（逾期=计划完成日严格小于基准日），计入到期应闭环'],
    ['闭环日期=计划完成日', '算按期闭环（闭环日期<=计划完成日）'],
    ['已报完成未复查', '不判逾期，转待复查按TR-05复查时限管理'],
    ['复查不合格退回', '状态=复查不合格-退回整改，不计待复查；重新报完成后重新计5个工作日'],
    ['逾期天数', '自然日口径；升级边界第7/8/15天'],
    ['滞后预警', '仅已启动且计划完成日>基准日事项适用'],
]:
    ws.append(r)
autowidth(ws, [24, 80])
wrap_all(ws)
wb.save(os.path.join(ATT, '附件05_场所责任映射与归因口径.xlsx'))

# ---------- 交付物：安全整改进度跟踪报告 ----------
wb = openpyxl.Workbook()

# Sheet1 进度总览
ws = wb.active
ws.title = '进度总览'
write_title(ws, '安全整改进度跟踪报告——进度总览（基准日2025-12-31）', 5)
ws.append(['KPI', '数值', '口径', '', ''])
style_header(ws, 2, 5)
ws.append(['全部下发事项', N, '附件01台账60件', '', ''])
ws.append(['已闭环', closed_n, f'闭环率={rates["closure"]}%', '', ''])
ws.append(['未闭环', unclosed_n, '', '', ''])
ws.append(['逾期未闭环', overdue_n, f'逾期率={rates["overdue_of_unclosed"]}%（分母=未闭环{unclosed_n}）', '', ''])
ws.append(['到期应闭环', due_n, '计划完成日<=基准日事项数', '', ''])
ws.append(['按期闭环', ontime_n, f'按期完成率={rates["ontime"]}%（分母=到期应闭环{due_n}）', '', ''])
ws.append(['逾期闭环', len(late_closed), '闭环日期>计划完成日，计入闭环率不计入按期完成率', '', ''])
ws.append([])
ws.append(['基准日状态', '计数', '占比(%)', '说明', ''])
style_header(ws, ws.max_row, 5)
order = ['已闭环', '复查不合格-退回整改', '待复查', '逾期-问责', '逾期-督办', '逾期-提醒',
         '已下发未启动', '滞后预警', '正常整改中']
notes = {
    '已闭环': '复查合格且闭环日期<=基准日（按期16+逾期闭环6）',
    '复查不合格-退回整改': '最新复查不合格，退回整改（TR-06）',
    '待复查': '报完成<=基准日未复查（复查逾期4+时限内1）',
    '逾期-问责': '逾期>=15天，纳入月度安全考核',
    '逾期-督办': '逾期8~14天，提级督办',
    '逾期-提醒': '逾期1~7天，限期整改',
    '已下发未启动': '无启动日期且计划完成日>基准日',
    '滞后预警': '已启动未到期，进度<预期进度×70%',
    '正常整改中': '已启动未到期，进度>=预期进度×70%',
}
for s in order:
    n = state_cnt[s]
    ws.append([s, n, round(n / N * 100, 1), notes[s], ''])
autowidth(ws, [22, 10, 10, 60, 6])
wrap_all(ws)

# Sheet2 状态判定明细
ws = wb.create_sheet('状态判定明细')
write_title(ws, '状态判定明细（60项，可按TR-03逐项复算）', 9)
ws.append(['事项编号', '场所设施', '事项类别', '严重度', '责任部门',
           '计划完成日', '基准日状态', '逾期天数', '判定依据'])
style_header(ws, 2, 9)
for i in ITEMS:
    basis = ''
    if i['state'] == '已闭环':
        basis = f"复查合格({i['rdate'].isoformat()})，闭环{i['close'].isoformat()}"
    elif i['state'] == '复查不合格-退回整改':
        basis = f"复查不合格({i['rdate'].isoformat()})退回整改"
    elif i['state'] == '待复查':
        basis = f"报完成{i['report'].isoformat()}，复查{'逾期' if i['review_overdue'] else '时限内'}"
    elif i['tier']:
        basis = f"计划完成日{i['plan'].isoformat()}逾期{i['od_days']}天→{i['tier']}级"
    elif i['state'] == '已下发未启动':
        basis = f"无启动记录，计划完成日{i['plan'].isoformat()}未到"
    elif i['state'] == '滞后预警':
        basis = f"进度{i['prog']}%<预期{i['expected']}%×70%"
    else:
        basis = f"进度{i['prog']}%>=预期{i['expected']}%×70%"
    ws.append([i['no'], i['site'], i['cat'], SEV_NAME[i['sev']], i['dept'],
               i['plan'].isoformat(), i['state'], i['od_days'] if i['tier'] else '—', basis])
autowidth(ws, [10, 14, 22, 9, 12, 12, 18, 9, 44])
wrap_all(ws)

# Sheet3 逾期升级清单
ws = wb.create_sheet('逾期升级清单')
write_title(ws, '逾期升级清单（21条，TR-04分级）', 9)
ws.append(['事项编号', '场所设施', '事项类别', '严重度', '责任部门',
           '计划完成日', '逾期天数', '升级级别', '处置要求'])
style_header(ws, 2, 9)
action = {'问责': '纳入月度安全考核，负责人约谈，安委会通报，资源优先保障',
          '督办': '提级分管副总裁/安全总监督办，48小时内反馈整改计划',
          '提醒': '责任部门限期整改，安全管理部周报关注'}
for tier in ['问责', '督办', '提醒']:
    for i in sorted([x for x in ITEMS if x['tier'] == tier],
                    key=lambda x: -x['od_days']):
        ws.append([i['no'], i['site'], i['cat'], SEV_NAME[i['sev']], i['dept'],
                   i['plan'].isoformat(), i['od_days'], f'{tier}级', action[tier]])
autowidth(ws, [10, 14, 22, 9, 12, 12, 9, 9, 44])
wrap_all(ws)
assert sum(1 for _ in ws.iter_rows(min_row=3)) == 21

# Sheet4 待复查队列
ws = wb.create_sheet('待复查队列')
write_title(ws, '待复查队列（5条，TR-05复查时限判定）', 7)
ws.append(['事项编号', '场所设施', '事项类别', '严重度', '报完成日期',
           '复查截止日期', '已过工作日数/是否逾期'])
style_header(ws, 2, 7)
for i in pend:
    dl = review_deadline(i['report'])
    ws.append([i['no'], i['site'], i['cat'], SEV_NAME[i['sev']],
               i['report'].isoformat(), dl.isoformat(),
               f"{i['review_workdays']}个工作日/{'复查逾期' if i['review_overdue'] else '时限内'}"])
autowidth(ws, [10, 14, 22, 9, 12, 14, 20])
wrap_all(ws)

# Sheet5 闭环率与按期完成率统计
ws = wb.create_sheet('闭环率与按期完成率统计')
write_title(ws, '闭环率与按期完成率统计（TR-08口径）', 8)
ws.append(['维度', '组', '事项数', '已闭环', '闭环率(%)', '到期应闭环',
           '按期闭环', '按期完成率(%)/逾期率(%)'])
style_header(ws, 2, 8)
for dim_name, stats in [('总体', {'ALL': dict(total=N, closed=closed_n,
        closure_pct=rates['closure'], due=due_n, ontime_closed=ontime_n,
        ontime_pct=rates['ontime'], overdue=overdue_n,
        unclosed_od_pct=rates['overdue_of_unclosed'])}),
        ('责任部门', dept_stats), ('场所类型', site_stats), ('严重度', sev_stats)]:
    for k, v in stats.items():
        od_pct = f"{v['unclosed_od_pct']}%" if v.get('unclosed_od_pct') is not None else '—'
        ot_pct = f"{v['ontime_pct']}%" if v.get('ontime_pct') is not None else '—'
        ws.append([dim_name, k, v['total'], v['closed'], v['closure_pct'],
                   v['due'], v['ontime_closed'], f'{ot_pct} / {od_pct}'])
autowidth(ws, [10, 14, 8, 8, 10, 12, 10, 20])
wrap_all(ws)

# Sheet6 瓶颈归因分析
ws = wb.create_sheet('瓶颈归因分析')
write_title(ws, '瓶颈归因分析（按TR-08/附件05口径）', 6)
ws.append(['归因维度', '对象', '逾期数', '问责数', '未闭环数', '未闭环逾期率/结论'])
style_header(ws, 2, 6)
q_cnt = Counter(i['dept'] for i in ITEMS if i['tier'] == '问责')
unclosed_cnt = Counter(i['dept'] for i in ITEMS if i['state'] != '已闭环')
for dept in ['门店运营部', '仓储运营部', '冷链管理部', '物流分拣部']:
    od = dept_od[dept]
    un = unclosed_cnt[dept]
    concl = ''
    if dept == '门店运营部':
        concl = '逾期10条占全部逾期47.6%、问责4条，集中于门店消防/防盗/用电类——最大瓶颈'
    elif dept == '物流分拣部':
        concl = '未闭环逾期率75%最高（3/4），规模小但风险集中，建议负责人周报直报'
    elif dept == '冷链管理部':
        concl = '逾期3条+待复查1条，温控类复查压力大，建议元旦后优先复查'
    else:
        concl = '未闭环13条体量最大；未启动2条集中华北仓新启用区域，承接能力不足'
    ws.append([dept, '责任部门', od, q_cnt[dept], un,
               f"{round(od/un*100,1)}% / {concl}"])
ws.append([])
ws.append(['场所聚集', '华北仓新启用区域', 0, 0, 2, '未启动3条中2条在华北仓（立体库区域验收/消防喷淋联动调试），建议设施工程部牵头制定启动方案'])
ws.append(['类别聚集', '门店消防/防盗/用电/应急类', 10, 4, 16, '门店类逾期10条主要集中于消防、防盗、用电、应急四类，建议专项治理'])
autowidth(ws, [10, 18, 8, 8, 10, 70])
wrap_all(ws)

# Sheet7 口径说明
ws = wb.create_sheet('口径说明')
write_title(ws, '口径说明', 2)
ws.append(['项目', '口径'])
style_header(ws, 2, 2)
for r in [
    ['基准日', '2025-12-31（Q4末，安全委员会督办会基准日）'],
    ['状态判定', '按TR-03优先级：已闭环→退回整改→待复查→逾期→未启动→滞后预警→正常整改中'],
    ['逾期与升级', '逾期天数=基准日-计划完成日（自然日）；1~7天提醒/8~14天督办/≥15天问责（TR-04）'],
    ['复查时限', '报完成次日起5个工作日（周一至周五，2026-01-01~01-03元旦假期顺延）'],
    ['统计口径', '闭环率=已闭环÷全部下发60；到期应闭环=计划完成日<=基准日50；按期完成率=按期闭环16÷50；逾期率=逾期未闭环21÷未闭环38'],
    ['数据来源', '状态以附件01台账+附件04复查记录判定；进度以附件03最近一期周报（2025-12-25期）核对（TR-07）'],
]:
    ws.append(r)
autowidth(ws, [14, 100])
wrap_all(ws)
wb.save(os.path.join(DEL, '安全整改进度跟踪报告.xlsx'))

# ---------- stats.json ----------
stats = {
    'tid': TID,
    'scenario': '棉朵BloomBaby 2025Q4安全整改事项季度跟踪：60件事项状态机判定+逾期天数分级升级（提醒/督办/问责）+闭环率/按期完成率统计+瓶颈归因',
    'company': '棉朵BloomBaby',
    'base_date': BASE.isoformat(),
    'meta': {
        'meta_hit': True,
        'industry': '零售电商',
        'ability_options_source': '参考包7705057231335902976 ability文本4个条目，去除旧后缀[4/6]后pick全选合成[4/4]',
        'ability_pick': [0, 1, 2, 3],
    },
    'rules': {
        'sla_days': SLA,
        'escalation': {'提醒': '1~7天', '督办': '8~14天', '问责': '>=15天'},
        'review_window_workdays': 5,
        'holidays': ['2026-01-01', '2026-01-02', '2026-01-03'],
        'lag_factor': 0.7,
        'state_priority': ['已闭环', '复查不合格-退回整改', '待复查', '逾期', '已下发未启动', '滞后预警', '正常整改中'],
    },
    'results': {
        'total': N,
        'state_counts': dict(state_cnt),
        'overdue': {
            'total': overdue_n,
            'tiers': dict(tier_cnt),
            'by_dept': dict(dept_od),
            'share_of_unclosed': rates['overdue_of_unclosed'],
        },
        'pending_review': {
            'total': len(pend),
            'review_overdue': sum(1 for i in pend if i['review_overdue']),
            'workdays': {i['no']: i['review_workdays'] for i in pend},
        },
        'returned': {'total': sum(1 for i in ITEMS if i['state'] == '复查不合格-退回整改'),
                     'ids': [i['no'] for i in ITEMS if i['state'] == '复查不合格-退回整改']},
        'closed': {'total': closed_n, 'ontime': ontime_n, 'late_closed': len(late_closed)},
        'not_started': {'total': state_cnt['已下发未启动'],
                        'sites': [i['site'] for i in ITEMS if i['state'] == '已下发未启动']},
        'lagging': {'total': state_cnt['滞后预警'],
                    'ids': [i['no'] for i in ITEMS if i['state'] == '滞后预警']},
        'unclosed': unclosed_n,
        'due_count': due_n,
        'rates': rates,
        'severity_matrix': {s: dict(Counter(i['state'] for i in ITEMS if i['sev'] == s))
                            for s in ['S1', 'S2', 'S3', 'S4']},
        'dept_stats': dept_stats,
        'site_stats': site_stats,
        'sev_stats': sev_stats,
        'bottleneck': {
            'top_overdue_dept': '门店运营部',
            'top_overdue_rate_dept': '物流分拣部',
            'unstarted_cluster': '华北仓新启用区域',
        },
    },
    'weekly_snapshot': [
        {'week': w.isoformat(),
         'avg_progress': round(sum(weekly_prog(i, w) for i in ITEMS) / N, 1)}
        for w in WEEKS],
}
with open(os.path.join(HERE, 'stats.json'), 'w') as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print('OK', TID, 'items=60 states=', dict(state_cnt), 'rates=', rates)
