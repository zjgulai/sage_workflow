#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037519275118372 制定内容发布排期（P1 meta_hit=true）
# 场景：棉朵BloomBaby 2025年10月月度内容发布排期编制——主题周历(TW1~TW5)
#       + 四渠道槽位(XHS日/抖音·视频号·公众号ISO周) + 社群派生层
#       + 产能约束(周制作配额/素材复用) + 长文→切片→社群三层派生依赖
#       + 排期冲突检测 + 结果复核交付。
# 数据模型=52条需求(6MP+13DY+6SPH+21XHS+6SQ)，全部排期由 RQ-001~010
# 贪心算法机械重算，数字与附件明细自洽，断言勾稽。
import json
import os
import sys
from collections import OrderedDict
from datetime import date, timedelta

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

BRAND = '棉朵BloomBaby'
YEAR = 2025
PERIOD = '2025-10-01~10-31'
REPORT_DATE = '2025-10-20'
SCOPE = '棉朵BloomBaby全渠道内容矩阵（小红书/抖音/视频号/公众号+社群）'

# ============ RQ-001~010 排期规则参数 ============
WIN_START = date(2025, 10, 1)
WIN_END = date(2025, 10, 31)
WIN_DAYS = (WIN_END - WIN_START).days + 1  # 31

# RQ-002 主题周历
TW = OrderedDict([
    ('TW1', ('10-01', '10-07', '孕产科普周')),
    ('TW2', ('10-08', '10-14', '辅食专题周')),
    ('TW3', ('10-15', '10-21', '双11大促预热周')),
    ('TW4', ('10-22', '10-28', '换季护理与玩具早教周')),
    ('TW5', ('10-29', '10-31', '月末复盘·会员关怀周')),
])
TW_ORDER = {k: i for i, k in enumerate(TW)}


def d(s):
    return date(YEAR, int(s[:2]), int(s[3:]))


def iso(d_):
    y, w, _ = d_.isocalendar()
    return f'{y}-W{w:02d}'


TW_RANGE = {k: (d(v[0]), d(v[1]), v[2]) for k, v in TW.items()}
ISO_WEEKS = []  # 窗口覆盖的ISO周（按出现顺序）
_cur = WIN_START
while _cur <= WIN_END:
    iw = iso(_cur)
    if iw not in ISO_WEEKS:
        ISO_WEEKS.append(iw)
    _cur += timedelta(days=1)

# RQ-004 国庆假期：制作冻结 10-01~10-05；促销引流禁发 10-01~10-03
FREEZE_START, FREEZE_END = date(2025, 10, 1), date(2025, 10, 5)
FREEZE_READY = date(2025, 10, 6)  # 冻结期素材就绪日顺延至此
PROMO_BLACKOUT = {date(2025, 10, 1), date(2025, 10, 2), date(2025, 10, 3)}

# RQ-003 渠道槽位：XHS 日上限2；DY/SPH/MP ISO周上限；SQ 无固定槽位
CH_CAP = {'XHS': None, 'DY': 3, 'SPH': 1, 'MP': 1, 'SQ': None}
XHS_DAY_CAP = 2
CH_NAME = {'XHS': '小红书', 'DY': '抖音', 'SPH': '视频号', 'MP': '公众号', 'SQ': '社群'}
FORM_NAME = {'长文': '长文', '切片视频': '切片视频', '中视频切片': '中视频切片',
             '短视频': '短视频', '图文': '图文', '社群图文': '社群图文', '中视频': '中视频'}
LAYER_NAME = {0: '原创', 1: '一层派生(切片)', 2: '二层派生(社群)'}

# RQ-008 周产能配额：每ISO周原创≤10条、派生≤6条
QUOTA_ORIG = 10
QUOTA_DERIVED = 6
# RQ-009 素材复用：同一素材编号当月排定≤4条
MAT_CAP = 4
# RQ-007 派生跟随窗口：父日+1 ~ 父日+3
DER_MIN, DER_MAX = 1, 3

# ============ 附件01 月度内容需求清单（52条） ============
# (id, 渠道, 内容形态, 标题, 内容属性, 素材编号, 素材就绪日, 制作周期天, 目标主题周, 优先级, 派生层级, 父编号)
ITEMS = [
    # ---- MP 公众号长文（原创6条，周槽位上限1×5周→必有1条未排入） ----
    ('MP01', 'MP', '长文', '孕中期营养与体重管理全攻略', '科普', 'MAT-M01', '09-24', 3, 'TW1', 92, 0, ''),
    ('MP02', 'MP', '长文', '辅食添加第一步：铁锌优先与过敏原顺序', '科普', 'MAT-M02', '10-04', 3, 'TW2', 90, 0, ''),
    ('MP03', 'MP', '长文', '双11囤货清单：纸尿裤与奶粉怎么选', '促销引流', 'MAT-M03', '10-11', 4, 'TW3', 95, 0, ''),
    ('MP04', 'MP', '长文', '秋冬换季宝宝湿疹护理与衣物选择', '科普', 'MAT-M04', '10-17', 3, 'TW4', 88, 0, ''),
    ('MP05', 'MP', '长文', '会员日预告：年末清仓权益与复购指南', '促销引流', 'MAT-M05', '10-23', 4, 'TW5', 85, 0, ''),
    ('MP06', 'MP', '长文', '孕晚期待产包与入院清单', '科普', 'MAT-M06', '09-28', 3, 'TW2', 80, 0, ''),
    # ---- DY 一层派生切片（父=MP长文） ----
    ('DY01', 'DY', '切片视频', '孕期饮食误区三条', '科普', 'MAT-M01', '09-27', 1, 'TW1', 90, 1, 'MP01'),
    ('DY02', 'DY', '切片视频', '囤货清单避坑指南', '促销引流', 'MAT-M03', '10-13', 1, 'TW3', 94, 1, 'MP03'),
    ('DY03', 'DY', '切片视频', '换季湿疹护理三步', '科普', 'MAT-M04', '10-19', 1, 'TW4', 86, 1, 'MP04'),
    ('DY04', 'DY', '切片视频', '待产包必备vs可选清单', '科普', 'MAT-M06', '09-30', 1, 'TW2', 79, 1, 'MP06'),
    # ---- SPH 一层派生中视频切片（父=MP长文） ----
    ('SPH01', 'SPH', '中视频切片', '辅食添加时间线全图解', '科普', 'MAT-M02', '10-07', 2, 'TW2', 89, 1, 'MP02'),
    ('SPH02', 'SPH', '中视频切片', '会员权益与清仓规则解读', '促销引流', 'MAT-M05', '10-25', 2, 'TW5', 84, 1, 'MP05'),
    ('SPH03', 'SPH', '中视频切片', '双11囤货清单深度版', '促销引流', 'MAT-M03', '10-14', 2, 'TW3', 93, 1, 'MP03'),
    # ---- SQ 二层派生社群图文（父=切片） ----
    ('SQ01', 'SQ', '社群图文', '孕期打卡话题接龙', '互动', 'MAT-M01', '09-30', 1, 'TW1', 88, 2, 'DY01'),
    ('SQ02', 'SQ', '社群图文', '辅食食谱征集', '互动', 'MAT-M02', '10-10', 1, 'TW2', 87, 2, 'SPH01'),
    ('SQ03', 'SQ', '社群图文', '囤货清单转发接龙', '互动', 'MAT-M03', '10-17', 1, 'TW3', 92, 2, 'DY02'),
    ('SQ04', 'SQ', '社群图文', '会员权益FAQ', '关怀售后', 'MAT-M05', '10-30', 1, 'TW5', 83, 2, 'SPH02'),
    ('SQ05', 'SQ', '社群图文', '换季湿疹护理经验分享', '互动', 'MAT-M04', '10-24', 1, 'TW4', 85, 2, 'DY03'),
    ('SQ06', 'SQ', '社群图文', '待产包清单讨论', '互动', 'MAT-M06', '10-01', 1, 'TW2', 78, 2, 'DY04'),
    # ---- DY 原创短视频 ----
    ('DY05', 'DY', '短视频', '新生儿睡眠节律科普', '科普', 'MAT-D05', '09-30', 3, 'TW1', 91, 0, ''),
    ('DY06', 'DY', '短视频', '纸尿裤透气性实测对比', '测评种草', 'MAT-D06', '10-05', 4, 'TW1', 93, 0, ''),
    ('DY07', 'DY', '短视频', '辅食机vs手作辅食效率对比', '测评种草', 'MAT-D07', '10-10', 3, 'TW2', 89, 0, ''),
    ('DY08', 'DY', '短视频', '双11预售规则一图看懂', '促销引流', 'MAT-D08', '10-18', 2, 'TW3', 96, 0, ''),
    ('DY09', 'DY', '短视频', '直播切片：奶粉冲泡示范', '科普', 'MAT-D09', '10-16', 1, 'TW3', 87, 0, ''),
    ('DY10', 'DY', '短视频', '玩具早教：0-1岁感官玩具清单', '科普', 'MAT-D10', '10-20', 3, 'TW4', 84, 0, ''),
    ('DY11', 'DY', '短视频', '年末清仓倒计时预告', '促销引流', 'MAT-D11', '10-25', 2, 'TW5', 82, 0, ''),
    ('DY12', 'DY', '短视频', '宝宝洗护成分党测评', '测评种草', 'MAT-D12', '10-08', 4, 'TW2', 86, 0, ''),
    ('DY13', 'DY', '短视频', '出行装备：折叠婴儿车测评', '测评种草', 'MAT-D13', '10-24', 3, 'TW4', 81, 0, ''),
    # ---- SPH 原创中视频 ----
    ('SPH04', 'SPH', '中视频', '孕产科普：胎心监护怎么看', '科普', 'MAT-S04', '09-29', 4, 'TW1', 90, 0, ''),
    ('SPH05', 'SPH', '中视频', '辅食添加顺序全攻略', '科普', 'MAT-S05', '10-09', 3, 'TW2', 88, 0, ''),
    ('SPH06', 'SPH', '中视频', '双11品牌日预告', '促销引流', 'MAT-S06', '10-16', 2, 'TW3', 91, 0, ''),
    # ---- XHS 原创图文 ----
    ('XHS01', 'XHS', '图文', '孕吐缓解的5个小方法', '科普', 'MAT-X01', '09-26', 2, 'TW1', 89, 0, ''),
    ('XHS02', 'XHS', '图文', '产检B超报告怎么看', '科普', 'MAT-X02', '09-30', 2, 'TW1', 87, 0, ''),
    ('XHS03', 'XHS', '图文', '待产包清单（可勾选版）', '科普', 'MAT-X03', '10-02', 2, 'TW1', 85, 0, ''),
    ('XHS04', 'XHS', '图文', '辅食添加时间表0-12月', '科普', 'MAT-X04', '10-06', 2, 'TW2', 90, 0, ''),
    ('XHS05', 'XHS', '图文', '时蔬肉泥辅食食谱三款', '科普', 'MAT-X05', '10-08', 1, 'TW2', 88, 0, ''),
    ('XHS06', 'XHS', '图文', '辅食过敏原试吃记录模板', '互动', 'MAT-X06', '10-10', 1, 'TW2', 84, 0, ''),
    ('XHS07', 'XHS', '图文', '双11囤货攻略：先囤这5类', '促销引流', 'MAT-X07', '10-13', 2, 'TW3', 94, 0, ''),
    ('XHS08', 'XHS', '图文', '纸尿裤双11到手价对比', '促销引流', 'MAT-X07', '10-14', 1, 'TW3', 92, 0, ''),
    ('XHS09', 'XHS', '图文', '直播预告：辅食机开箱', '促销引流', 'MAT-X09', '10-15', 1, 'TW3', 89, 0, ''),
    ('XHS10', 'XHS', '图文', '出行装备：婴儿车选购指南', '科普', 'MAT-X10', '10-18', 2, 'TW4', 86, 0, ''),
    ('XHS11', 'XHS', '图文', '秋冬宝宝衣物叠穿公式', '科普', 'MAT-X11', '10-21', 1, 'TW4', 83, 0, ''),
    ('XHS12', 'XHS', '图文', '玩具早教：感官球玩法', '科普', 'MAT-X12', '10-23', 1, 'TW4', 81, 0, ''),
    ('XHS13', 'XHS', '图文', '换季湿疹日常护理贴士', '科普', 'MAT-X13', '10-24', 1, 'TW4', 80, 0, ''),
    ('XHS14', 'XHS', '图文', '会员积分商城上新提醒', '促销引流', 'MAT-X14', '10-26', 1, 'TW5', 79, 0, ''),
    ('XHS15', 'XHS', '图文', '年末回顾：宝宝成长记录征集', '互动', 'MAT-X15', '10-27', 1, 'TW5', 78, 0, ''),
    ('XHS16', 'XHS', '图文', '复购清单：纸尿裤湿巾囤货', '促销引流', 'MAT-X16', '10-28', 1, 'TW5', 77, 0, ''),
    ('XHS17', 'XHS', '图文', '会员日权益全解析', '促销引流', 'MAT-X14', '10-28', 1, 'TW5', 76, 0, ''),
    ('XHS18', 'XHS', '图文', 'UGC征集：宝妈真实囤货清单', '互动', 'MAT-X18', '10-29', 1, 'TW5', 75, 0, ''),
    ('XHS19', 'XHS', '图文', '年终清仓预告：品类折扣一览', '促销引流', 'MAT-X19', '10-29', 1, 'TW5', 74, 0, ''),
    ('XHS20', 'XHS', '图文', '宝宝周岁照征集预告', '互动', 'MAT-X20', '10-30', 1, 'TW5', 73, 0, ''),
    ('XHS21', 'XHS', '图文', '跨年会员专属福利', '促销引流', 'MAT-X21', '10-30', 1, 'TW5', 72, 0, ''),
]
assert len(ITEMS) == 52
IT = {t[0]: dict(zip(
    ('id', 'ch', 'form', 'title', 'attr', 'mat', 'ready', 'prod', 'tw', 'prio', 'layer', 'parent'), t))
    for t in ITEMS}
POOL = list(IT.values())  # 字典形态需求池（保持定义顺序）

# ============ 调度算法（RQ-005~009） ============

def ready_adj(it):
    r = d(it['ready'])
    if FREEZE_START <= r <= FREEZE_END:
        r = FREEZE_READY
    return r


def earliest(it):
    return max(ready_adj(it) + timedelta(days=it['prod']), WIN_START)


def base_window(it):
    lo = max(earliest(it), TW_RANGE[it['tw']][0])
    hi = min(TW_RANGE[it['tw']][1], WIN_END)
    return lo, hi


sched = {}          # id -> date
sched_order = []    # (id, date) 按排定先后
xhs_day = {}        # date -> count
ch_iso = {}         # (ch, iso_week) -> count
lay_iso = {}        # (0/1, iso_week) -> count
mat_cnt = {}        # mat -> count


def feasible(it, day):
    """返回 (ok, 阻断约束名)；约束判定顺序固定便于复算。"""
    if it['attr'] == '促销引流' and day in PROMO_BLACKOUT:
        return False, '高峰禁发'
    ch = it['ch']
    if ch == 'XHS' and xhs_day.get(day, 0) >= XHS_DAY_CAP:
        return False, '日槽位'
    if ch in CH_CAP and CH_CAP[ch] is not None:
        if ch_iso.get((ch, iso(day)), 0) >= CH_CAP[ch]:
            return False, '渠道周槽位'
    lw = 0 if it['layer'] == 0 else 1
    cap = QUOTA_ORIG if lw == 0 else QUOTA_DERIVED
    if lay_iso.get((lw, iso(day)), 0) >= cap:
        return False, '周产能'
    if mat_cnt.get(it['mat'], 0) >= MAT_CAP:
        return False, '素材复用'
    return True, ''


def place(it, day):
    sched[it['id']] = day
    sched_order.append((it['id'], day))
    ch = it['ch']
    if ch == 'XHS':
        xhs_day[day] = xhs_day.get(day, 0) + 1
    if ch in CH_CAP and CH_CAP[ch] is not None:
        ch_iso[(ch, iso(day))] = ch_iso.get((ch, iso(day)), 0) + 1
    lw = 0 if it['layer'] == 0 else 1
    lay_iso[(lw, iso(day))] = lay_iso.get((lw, iso(day)), 0) + 1
    mat_cnt[it['mat']] = mat_cnt.get(it['mat'], 0) + 1


def try_schedule(it, lo, hi):
    day = lo
    while day <= hi:
        ok, _why = feasible(it, day)
        if ok:
            place(it, day)
            return day
        day += timedelta(days=1)
    return None


def window_for(it):
    """返回 (lo, hi, 父排定日)；父未排入返回 None。"""
    lo, hi = base_window(it)
    if it['layer'] == 0:
        return lo, hi, None
    p = it['parent']
    if p not in sched:
        return None
    pd_ = sched[p]
    lo = max(lo, pd_ + timedelta(days=DER_MIN))
    hi = min(hi, pd_ + timedelta(days=DER_MAX))
    return lo, hi, pd_


def fail_reason(it):
    """未排入归因：窗口空/父级未排入/全约束冲突主因。"""
    if it['layer'] > 0 and it['parent'] not in sched:
        return '父级未排入（级联）'
    w = window_for(it)
    if w is None:
        return '父级未排入（级联）'
    lo, hi, _ = w
    if lo > hi:
        return '派生窗口为空' if it['layer'] > 0 else '目标周窗口为空'
    # 逐约束统计被阻断天数，取覆盖最多者；并列按固定优先级
    blockers = {'日槽位': 0, '渠道周槽位': 0, '周产能': 0, '素材复用': 0, '高峰禁发': 0}
    ch = it['ch']
    for day in [lo + timedelta(days=i) for i in range((hi - lo).days + 1)]:
        ok, why = feasible(it, day)
        if ok:
            continue
        if why in blockers:
            blockers[why] += 1
    if not any(blockers.values()):
        return '多约束叠加无可行日'
    order = ['渠道周槽位', '日槽位', '周产能', '素材复用', '高峰禁发']
    best = max(order, key=lambda k: blockers[k])
    return {'渠道周槽位': '渠道周槽位已满', '日槽位': '日槽位已满',
            '周产能': '周产能配额已满', '素材复用': '素材复用超限',
            '高峰禁发': '高峰禁发日冲突'}[best]


# ---- Phase A：原创（层级0）按 优先级desc→目标周序→最早可发日→编号 ----
phase_a = sorted([it for it in POOL if it['layer'] == 0],
                 key=lambda it: (-it['prio'], TW_ORDER[it['tw']], earliest(it), it['id']))
for it in phase_a:
    lo, hi = base_window(it)
    try_schedule(it, lo, hi)

# ---- Phase B1：一层派生（父=原创）按 父排定日→编号 ----
phase_b1 = sorted([it for it in POOL if it['layer'] == 1],
                  key=lambda it: (sched.get(it['parent'], date(2025, 12, 31)), it['id']))
for it in phase_b1:
    w = window_for(it)
    if w is None:
        continue
    lo, hi, _ = w
    if lo <= hi:
        try_schedule(it, lo, hi)

# ---- Phase B2：二层派生（父=一层派生）按 父排定日→编号 ----
phase_b2 = sorted([it for it in POOL if it['layer'] == 2],
                  key=lambda it: (sched.get(it['parent'], date(2025, 12, 31)), it['id']))
for it in phase_b2:
    w = window_for(it)
    if w is None:
        continue
    lo, hi, _ = w
    if lo <= hi:
        try_schedule(it, lo, hi)

# ============ 结果汇总 ============
rows = []
for t in ITEMS:
    it = IT[t[0]]
    lo, hi = base_window(it)
    wlo, whi = lo, hi
    pd_ = None
    if it['layer'] > 0:
        w = window_for(it)
        if w is not None:
            wlo, whi, pd_ = w
    st = sched.get(it['id'])
    rows.append(OrderedDict([
        ('id', it['id']), ('ch', it['ch']), ('ch_name', CH_NAME[it['ch']]),
        ('form', FORM_NAME[it['form']]), ('title', it['title']),
        ('attr', it['attr']), ('mat', it['mat']), ('ready_raw', it['ready']),
        ('ready_adj', ready_adj(it).strftime('%m-%d')),
        ('prod', it['prod']), ('earliest', earliest(it).strftime('%m-%d')),
        ('tw', it['tw']), ('tw_name', TW_RANGE[it['tw']][2]),
        ('prio', it['prio']), ('layer', it['layer']),
        ('layer_name', LAYER_NAME[it['layer']]), ('parent', it['parent']),
        ('wlo', (wlo.strftime('%m-%d') if wlo else '—')),
        ('whi', (whi.strftime('%m-%d') if whi else '—')),
        ('parent_date', (pd_.strftime('%m-%d') if pd_ else '—')),
        ('sched', st.strftime('%m-%d') if st else '未排入'),
        ('status', '已排入' if st else '未排入'),
        ('reason', '' if st else fail_reason(it)),
    ]))

SCHEDULED = [r for r in rows if r['status'] == '已排入']
UNSCHEDULED = [r for r in rows if r['status'] == '未排入']
N_ALL = len(rows)
N_OK = len(SCHEDULED)
N_BAD = len(UNSCHEDULED)

# ============ 统计 ============
def count_by(rows_, key):
    out = OrderedDict()
    for r in rows_:
        out[r[key]] = out.get(r[key], 0) + 1
    return out

TW_STAT = OrderedDict()
for tw in TW:
    tot = sum(1 for r in rows if r['tw'] == tw)
    ok = sum(1 for r in SCHEDULED if r['tw'] == tw)
    TW_STAT[tw] = (ok, tot)
ATTR_STAT = count_by(SCHEDULED, 'attr')
CH_STAT = OrderedDict((ch, sum(1 for r in SCHEDULED if r['ch'] == ch)) for ch in CH_NAME)
REASON_STAT = count_by(UNSCHEDULED, 'reason')

# ISO周利用率：渠道×ISO周
UTIL = OrderedDict()
for iw in ISO_WEEKS:
    for ch in ('XHS', 'DY', 'SPH', 'MP', 'SQ'):
        n = sum(1 for r in SCHEDULED if r['ch'] == ch and iso(d(r['sched'])) == iw)
        UTIL[(iw, ch)] = n

# 主题周×属性分布（已排）
TW_ATTR = OrderedDict()
for tw in TW:
    for a in ('科普', '测评种草', '促销引流', '互动', '关怀售后'):
        TW_ATTR[(tw, a)] = sum(1 for r in SCHEDULED if r['tw'] == tw and r['attr'] == a)

# 派生链核对
CHAINS = []
for it in POOL:
    if it['layer'] == 2:
        p1 = sched.get(it['parent'])
        p2 = sched.get(IT[it['parent']]['parent']) if it['parent'] in IT else None
        CHAINS.append((it['id'], it['parent'], IT[it['parent']]['parent'] if it['parent'] in IT else '',
                       p2, p1, sched.get(it['id'])))

# ============ 发布断档检测（冲突检测扩展：连续零发布日≥3天） ============
day_totals = OrderedDict()
for i in range(WIN_DAYS):
    day = WIN_START + timedelta(days=i)
    day_totals[day] = sum(1 for r in SCHEDULED if d(r['sched']) == day)
GAP_STREAKS = []
_cur_start = None
for i in range(WIN_DAYS):
    day = WIN_START + timedelta(days=i)
    if day_totals[day] == 0:
        if _cur_start is None:
            _cur_start = day
    else:
        if _cur_start is not None:
            GAP_STREAKS.append((_cur_start, day - timedelta(days=1)))
            _cur_start = None
if _cur_start is not None:
    GAP_STREAKS.append((_cur_start, WIN_END))
LONG_GAPS = [(a, b) for a, b in GAP_STREAKS if (b - a).days + 1 >= 3]
EMPTY_DAYS = sum(1 for v in day_totals.values() if v == 0)

# ============ 机械勾稽断言 ============
assert len(sched) + len(UNSCHEDULED) == N_ALL
# 已排入项全部满足窗口/约束（复检）
for r in SCHEDULED:
    it = IT[r['id']]
    sd = d(r['sched'])
    assert WIN_START <= sd <= WIN_END
    assert TW_RANGE[it['tw']][0] <= sd <= TW_RANGE[it['tw']][1]
    if it['attr'] == '促销引流':
        assert sd not in PROMO_BLACKOUT
    if it['layer'] > 0:
        pd_ = sched[it['parent']]
        assert pd_ < sd <= pd_ + timedelta(days=DER_MAX)
        assert sd >= pd_ + timedelta(days=DER_MIN)
for iw in ISO_WEEKS:
    for ch, cap in CH_CAP.items():
        if cap is not None:
            n = sum(1 for r in SCHEDULED if r['ch'] == ch and iso(d(r['sched'])) == iw)
            assert n <= cap, (iw, ch, n, cap)
for day in set(d(r['sched']) for r in SCHEDULED if r['ch'] == 'XHS'):
    n = sum(1 for r in SCHEDULED if r['ch'] == 'XHS' and d(r['sched']) == day)
    assert n <= XHS_DAY_CAP
for lw, cap in ((0, QUOTA_ORIG), (1, QUOTA_DERIVED)):
    for iw in ISO_WEEKS:
        n = sum(1 for r in SCHEDULED
                if iso(d(r['sched'])) == iw and (0 if IT[r['id']]['layer'] == 0 else 1) == lw)
        assert n <= cap, (lw, iw, n, cap)
for m, n in mat_cnt.items():
    assert n <= MAT_CAP

# ============ 附件01 月度内容需求清单 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '字段口径说明'
fill_rows = [
    ('数据窗口', f'{PERIOD}，共{WIN_DAYS}天；覆盖ISO周 {"、".join(ISO_WEEKS)}（首尾为部分周）。'),
    ('需求条数', f'{N_ALL}条待发内容：MP公众号长文6、DY抖音视频13、SPH视频号中视频6、XHS小红书图文21、SQ社群图文6。'),
    ('派生层级', '层级0=原创主内容；层级1=一层派生（长文→切片视频/中视频切片）；层级2=二层派生（切片→社群图文）。派生内容的「父编号」指向其直接上游内容。'),
    ('素材编号', '同一素材编号可被多条内容复用（如长文与其切片共享素材），当月排定条数受RQ-009上限约束。'),
    ('素材就绪日', '素材/初稿可用于制作的日期；落在国庆冻结期(10-01~10-05)的按10-06顺延（RQ-004）。'),
    ('制作周期', '自素材就绪日起至可发布所需天数；最早可发日=就绪日(顺延后)+制作周期，与窗口起点取大（RQ-005）。'),
    ('目标主题周', '每条内容必须排入指定主题周（RQ-002），不得跨周。'),
    ('内容属性', '科普/测评种草/促销引流/互动/关怀售后五类；促销引流在10-01~10-03全渠道禁发（RQ-004②）。'),
    ('优先级', '0~100整数分，越高越优先；原创排序键=优先级降序→目标周序→最早可发日→编号（RQ-006）。'),
]
ws.append(['项目', '口径'])
style_header(ws, 1, 2)
for k, v in fill_rows:
    ws.append([k, v])
autowidth(ws, [14, 110])
wrap_all(ws, 1)
ws = wb.create_sheet('需求明细')
headers = ['编号', '渠道', '内容形态', '标题', '内容属性', '素材编号', '素材就绪日',
           '制作周期(天)', '目标主题周', '优先级', '派生层级', '父编号']
ws.append(headers)
style_header(ws, 1, len(headers))
for it in POOL:
    ws.append([it['id'], CH_NAME[it['ch']], FORM_NAME[it['form']], it['title'], it['attr'],
               it['mat'], it['ready'], it['prod'], it['tw'] + ' ' + TW_RANGE[it['tw']][2],
               it['prio'], LAYER_NAME[it['layer']], it['parent'] or '—'])
autowidth(ws, [8, 8, 12, 40, 10, 10, 11, 12, 22, 9, 14, 9])
wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件01_月度内容需求清单.xlsx'))
print('written: 附件01')

# ============ 附件02 主题周历与假期节点 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '主题周历'
ws.append(['主题周', '起始', '结束', '天数', '主题定位', '覆盖ISO周'])
style_header(ws, 1, 6)
for tw, (s_, e_, name) in TW.items():
    sd, ed = d(s_), d(e_)
    iws = sorted({iso(sd + timedelta(days=i)) for i in range((ed - sd).days + 1)})
    ws.append([tw + ' ' + name, s_, e_, (ed - sd).days + 1, name, '、'.join(iws)])
autowidth(ws, [26, 10, 10, 8, 22, 22])
wrap_all(ws, 2)
ws = wb.create_sheet('ISO周对照')
ws.append(['ISO周', '窗口内日期', '天数', '对应主题周(重叠)'])
style_header(ws, 1, 4)
for iw in ISO_WEEKS:
    days = [WIN_START + timedelta(days=i) for i in range(WIN_DAYS)
            if iso(WIN_START + timedelta(days=i)) == iw]
    tws = sorted({tw for tw, (s_, e_, _) in TW.items()
                  if not (d(e_) < days[0] or d(s_) > days[-1])}, key=lambda t: TW_ORDER[t])
    ws.append([iw, f'{days[0].strftime("%m-%d")}~{days[-1].strftime("%m-%d")}',
               len(days), '、'.join(tws)])
autowidth(ws, [10, 14, 8, 30])
wrap_all(ws, 2)
ws = wb.create_sheet('假期与节点')
ws.append(['节点', '日期', '规则影响'])
style_header(ws, 1, 3)
for r in [
    ('国庆假期·制作冻结', '10-01~10-05', '团队休假新素材制作产能为0；素材就绪日落在此区间的按10-06顺延（RQ-004①）'),
    ('假期发布保护', '10-01~10-03', '促销引流属性内容全渠道禁发；科普/互动/关怀属性不受影响（RQ-004②）'),
    ('假期收尾周', '10-06~10-07', '恢复制作但产能爬坡；TW1主题周(10-01~07)可用窗口被压缩'),
    ('双11大促预热周', '10-15~10-21', 'TW3主题周：囤货/预售/测评种草内容集中，渠道周槽位竞争最激烈'),
    ('月末复盘周', '10-29~10-31', 'TW5仅3天；XHS日槽位合计6条，需求超出即产生未排入'),
]:
    ws.append(list(r))
autowidth(ws, [20, 14, 90])
wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件02_主题周历与假期节点.xlsx'))
print('written: 附件02')

# ============ 附件03 渠道槽位与产能配额 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '渠道槽位'
ws.append(['渠道', '内容形态', '日上限', 'ISO周上限', '月度理论上限', '备注'])
style_header(ws, 1, 6)
cap_rows = [
    ('XHS 小红书', '图文', XHS_DAY_CAP, '不限', f'{XHS_DAY_CAP}×{WIN_DAYS}={XHS_DAY_CAP * WIN_DAYS}条', '每日图文≤2条；当日多条须错开发布时间'),
    ('DY 抖音', '短视频/切片视频', '不限', CH_CAP['DY'], f"{CH_CAP['DY']}×{len(ISO_WEEKS)}={CH_CAP['DY'] * len(ISO_WEEKS)}条", '每周视频≤3条；切片与原创同槽竞争'),
    ('SPH 视频号', '中视频/中视频切片', '不限', CH_CAP['SPH'], f"{CH_CAP['SPH']}×{len(ISO_WEEKS)}={CH_CAP['SPH'] * len(ISO_WEEKS)}条", '每周中视频≤1条；长视频不重复占槽'),
    ('MP 公众号', '长文', '不限', CH_CAP['MP'], f"{CH_CAP['MP']}×{len(ISO_WEEKS)}={CH_CAP['MP'] * len(ISO_WEEKS)}条", '每周长文≤1条；是派生链起点'),
    ('SQ 社群', '社群图文', '不限', '不限', '受产能与依赖约束', '无固定槽位；仅接受派生内容，不排原创'),
]
for r in cap_rows:
    ws.append(list(r))
autowidth(ws, [14, 18, 8, 10, 16, 60])
wrap_all(ws, 2)
ws = wb.create_sheet('周产能配额')
ws.append(['ISO周', '原创上限', '派生上限', '说明'])
style_header(ws, 1, 4)
for iw in ISO_WEEKS:
    days = [WIN_START + timedelta(days=i) for i in range(WIN_DAYS) if iso(WIN_START + timedelta(days=i)) == iw]
    ws.append([f'{iw}（{days[0].strftime("%m-%d")}~{days[-1].strftime("%m-%d")}）',
               QUOTA_ORIG, QUOTA_DERIVED, '原创=层级0内容；派生=层级1/2内容；按排定日所属ISO周计数'])
autowidth(ws, [24, 10, 10, 60])
wrap_all(ws, 2)
ws = wb.create_sheet('素材复用与人力')
ws.append(['约束', '规则', '数值'])
style_header(ws, 1, 3)
for r in [
    ('素材复用上限', '同一素材编号当月排定条数（含主内容与全部派生）', f'≤{MAT_CAP}条（RQ-009）'),
    ('团队人力口径', '原创内容按优先级排序贪心排入；制作周期已含人力投入，周配额为兜底产能闸', f'原创≤{QUOTA_ORIG}条/ISO周、派生≤{QUOTA_DERIVED}条/ISO周（RQ-008）'),
    ('素材就绪顺延', '国庆冻结期(10-01~10-05)素材就绪日按10-06计', '冻结4天（RQ-004①）'),
]:
    ws.append(list(r))
autowidth(ws, [18, 70, 40])
wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件03_渠道槽位与产能配额.xlsx'))
print('written: 附件03')

# ============ 附件04 排期规则 RQ-001~010 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '排期规则'
ws.append(['规则', '内容'])
style_header(ws, 1, 2)
rules = [
    ('RQ-001 排期窗口', f'全部排定日期∈[{WIN_START.strftime("%Y-%m-%d")},{WIN_END.strftime("%Y-%m-%d")}]共{WIN_DAYS}天；目标周与渠道槽位均在此窗口内取交集。'),
    ('RQ-002 主题周约束', '每条内容排定日必须∈其目标主题周：TW1孕产科普周10-01~07、TW2辅食专题周10-08~14、TW3双11大促预热周10-15~21、TW4换季护理与玩具早教周10-22~28、TW5月末复盘·会员关怀周10-29~31；跨周即违规。'),
    ('RQ-003 渠道槽位', 'XHS图文≤2条/日；DY视频≤3条/ISO周；SPH中视频≤1条/ISO周；MP长文≤1条/ISO周；SQ社群图文无固定槽位（仅接受派生内容）。ISO周按排定日历周一~周日计，首尾部分周独立计槽。'),
    ('RQ-004 假期节点', '①制作冻结：10-01~10-05素材就绪日按10-06顺延（团队休假无新制作产能）；②发布保护：促销引流属性在10-01~10-03全渠道禁发，科普/测评种草/互动/关怀售后不受影响。'),
    ('RQ-005 最早可发日', '最早可发日=max(素材就绪日(假期顺延后)+制作周期天数, 10-01)；有效排期下界=max(最早可发日, 目标周起)。'),
    ('RQ-006 排序与贪心', '原创内容按 优先级降序→目标周序升序→最早可发日升序→编号升序 排序，在有效窗口内取首个可行日；派生内容在全部原创排定后处理，按 父排定日升序→编号升序 排序，一层派生先于二层派生。'),
    ('RQ-007 派生依赖', '派生内容排定日∈[父内容排定日+1, 父内容排定日+3]∩目标主题周∩[最早可发日,10-31]；父内容未排入则派生未排入并注明级联原因（含二级级联）。'),
    ('RQ-008 周产能配额', f'每ISO周排定的原创（层级0）≤{QUOTA_ORIG}条、派生（层级1/2）≤{QUOTA_DERIVED}条；按排定日所属ISO周计数，超限日不可行。'),
    ('RQ-009 素材复用', f'同一素材编号当月排定条数≤{MAT_CAP}条（含主内容与全部派生内容）；达到上限后该素材的其余内容全部不可行。'),
    ('RQ-010 冲突检测与复核', '排期过程对每条需求记录冲突类型：窗口为空/父级未排入/渠道日槽位/渠道周槽位/周产能配额/素材复用超限/高峰禁发；交付物须含未排入清单（原因+建议）、派生链核对与逐规则复核勾稽。'),
]
for r in rules:
    ws.append(list(r))
autowidth(ws, [20, 120])
wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件04_排期规则RQ-001~010.xlsx'))
print('written: 附件04')

# ============ 附件05 历史内容表现基线 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '渠道月度基线'
ws.append(['渠道', '2025-08发布条数', '2025-09发布条数', '8月互动率%', '9月互动率%', '备注'])
style_header(ws, 1, 6)
for r in [
    ('XHS 小红书', 46, 51, 6.8, 7.4, '图文为主，双11预热期互动率抬升'),
    ('DY 抖音', 12, 14, 9.2, 8.7, '视频+直播切片，周均3条为常态上限'),
    ('SPH 视频号', 5, 5, 5.1, 5.6, '中视频每周1条打满，9月起试点双周2条未获批'),
    ('MP 公众号', 5, 4, 4.3, 4.8, '长文每周1条，9月会员日长文打开率峰值'),
    ('SQ 社群', 22, 24, 11.5, 12.9, '社群图文互动率最高但不计入渠道槽位'),
]:
    ws.append(list(r))
autowidth(ws, [14, 14, 14, 12, 12, 50])
wrap_all(ws, 2)
ws = wb.create_sheet('主题周表现基线')
ws.append(['主题周类型', '历史对应周', 'XHS条数', 'DY条数', 'MP条数', '备注'])
style_header(ws, 1, 6)
for r in [
    ('孕产科普周', '2025-08-04~08-10', 12, 3, 1, '科普内容收藏率高，适合长文承接'),
    ('辅食专题周', '2025-09-15~09-21', 10, 3, 1, '食谱类图文转发率峰值周'),
    ('大促预热周', '2025-09-29~10-05', 15, 4, 1, '历史唯一突破DY周上限的周（含直播切片临时加量）'),
    ('换季护理周', '2025-10-06~10-12(上年)', 9, 2, 0, '换季主题参与度中等'),
    ('会员关怀周', '2025-09-22~09-28', 8, 2, 1, '会员权益内容社群端反馈最佳'),
]:
    ws.append(list(r))
autowidth(ws, [18, 22, 10, 10, 10, 50])
wrap_all(ws, 2)
ws = wb.create_sheet('使用说明')
ws.append(['说明', '内容'])
style_header(ws, 1, 2)
for r in [
    ('用途', '历史基线仅作能力参照（各渠道月度产能与主题周节奏），不参与本次排期的硬约束判定；排期唯一依据为附件04 RQ-001~010。'),
    ('数据口径', '发布条数=当月成功发布条目数（不含删除/限流撤回）；互动率=（点赞+收藏+评论+转发）/曝光，均值口径。'),
    ('注意', '2025-09大促预热周DY发布4条系直播切片临时加量特例，本月无此特例，DY周上限严格执行≤3条。'),
]:
    ws.append(list(r))
autowidth(ws, [10, 110])
wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件05_历史内容表现基线.xlsx'))
print('written: 附件05')

# ============ 交付物：2025年10月全渠道内容发布排期表 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '排期总表'
ws.append([f'{BRAND} · 2025年10月全渠道内容发布排期总表（窗口{PERIOD}，规则RQ-001~010）'])
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=14)
ws.cell(row=1, column=1).font = __import__('openpyxl').styles.Font(bold=True, size=12)
ws.append([])
hdr = ['编号', '渠道', '形态', '标题', '属性', '目标主题周', '素材编号', '最早可发日',
       '窗口下界', '窗口上界', '排定日期', '状态', '父编号', '备注']
ws.append(hdr)
style_header(ws, ws.max_row, len(hdr))
for r in rows:
    ws.append([r['id'], r['ch_name'], r['form'], r['title'], r['attr'], r['tw_name'],
               r['mat'], r['earliest'], r['wlo'], r['whi'], r['sched'], r['status'],
               r['parent'] if r['parent'] else '—',
               r['reason'] if r['status'] == '未排入' else '—'])
autowidth(ws, [8, 8, 11, 34, 10, 20, 10, 10, 10, 10, 10, 8, 9, 18])
wrap_all(ws, 4)

# 发布日历矩阵
ws = wb.create_sheet('发布日历')
ws.append([f'{BRAND} · 发布日历矩阵（{PERIOD}，日期×渠道排定条数与编号）'])
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
ws.cell(row=1, column=1).font = __import__('openpyxl').styles.Font(bold=True, size=12)
ws.append([])
cal_hdr = ['日期', '星期'] + [CH_NAME[c] for c in ('XHS', 'DY', 'SPH', 'MP', 'SQ')] + ['当日合计', '备注']
ws.append(cal_hdr)
style_header(ws, ws.max_row, len(cal_hdr))
WEEK = ['周一', '周二', '周三', '周四', '周五', '周六', '周日']
for i in range(WIN_DAYS):
    day = WIN_START + timedelta(days=i)
    ids_by_ch = {c: [r['id'] for r in SCHEDULED if r['ch'] == c and d(r['sched']) == day]
                 for c in ('XHS', 'DY', 'SPH', 'MP', 'SQ')}
    note = ''
    if day in PROMO_BLACKOUT:
        note = '促销引流禁发日'
    elif day in (FREEZE_START, FREEZE_END):
        note = '制作冻结期' if day == FREEZE_START else '冻结期末日'
    cells = []
    tot = 0
    for c in ('XHS', 'DY', 'SPH', 'MP', 'SQ'):
        ids = ids_by_ch[c]
        tot += len(ids)
        cells.append(f'{len(ids)}条' + (f'({"、".join(ids)})' if ids else ''))
    ws.append([day.strftime('%m-%d'), WEEK[day.weekday()]] + cells + [tot, note])
autowidth(ws, [9, 8, 22, 14, 14, 14, 14, 16, 16])
wrap_all(ws, 4)

# 未排入清单
ws = wb.create_sheet('未排入清单')
ws.append([f'{BRAND} · 未排入清单（{N_BAD}条，原因+建议）'])
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=7)
ws.cell(row=1, column=1).font = __import__('openpyxl').styles.Font(bold=True, size=12)
ws.append([])
ws.append(['编号', '渠道', '标题', '目标主题周', '最早可发日', '未排入主因', '处置建议'])
style_header(ws, ws.max_row, 7)
SUGGEST = {
    '渠道周槽位已满': '渠道周配额已满：建议顺延至相邻主题周重报，或改投有余量的渠道/形态',
    '日槽位已满': '当日图文槽位已满：建议调整至同主题周其他日期',
    '周产能配额已满': 'ISO周制作产能已满：建议错峰至下一ISO周并重核目标周',
    '素材复用超限': '素材复用达上限：建议启用新素材编号或合并内容',
    '高峰禁发日冲突': '命中假期发布保护：建议改期至10-04之后',
    '目标周窗口为空': '最早可发日晚于目标周末：建议重做素材或调整目标主题周',
    '派生窗口为空': '父日+3早于有效下界（含假期顺延/最早可发日）：建议重排上游或放宽跟随窗口',
    '父级未排入（级联）': '上游内容未排入：级联未排入，待上游方案调整后重排',
}
for r in UNSCHEDULED:
    ws.append([r['id'], r['ch_name'], r['title'], r['tw_name'], r['earliest'],
               r['reason'], SUGGEST.get(r['reason'], '复核后重排')])
autowidth(ws, [8, 8, 36, 20, 10, 20, 60])
wrap_all(ws, 4)

# 主题周×属性分布
ws = wb.create_sheet('主题周分布')
ws.append([f'{BRAND} · 主题周×内容属性分布（已排入{N_OK}条）'])
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
ws.cell(row=1, column=1).font = __import__('openpyxl').styles.Font(bold=True, size=12)
ws.append([])
attrs = ['科普', '测评种草', '促销引流', '互动', '关怀售后']
ws.append(['主题周'] + attrs + ['小计', '需求总数', '完成度%'])
style_header(ws, ws.max_row, 9)
for tw in TW:
    vals = [TW_ATTR[(tw, a)] for a in attrs]
    tot = sum(vals)
    demand = sum(1 for r in rows if r['tw'] == tw)
    ok, tt = TW_STAT[tw]
    ws.append([TW[tw][2]] + vals + [tot, tt, f'{ok / tt * 100:.1f}'])
ws.append(['合计'] + [sum(TW_ATTR[(tw, a)] for tw in TW) for a in attrs] +
          [N_OK, N_ALL, f'{N_OK / N_ALL * 100:.1f}'])
autowidth(ws, [24] + [9] * 8)
wrap_all(ws, 4)

# 渠道×ISO周利用率
ws = wb.create_sheet('槽位利用率')
ws.append([f'{BRAND} · 渠道×ISO周槽位利用率（已排入口径）'])
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
ws.cell(row=1, column=1).font = __import__('openpyxl').styles.Font(bold=True, size=12)
ws.append([])
ws.append(['ISO周'] + [CH_NAME[c] for c in ('XHS', 'DY', 'SPH', 'MP', 'SQ')] + ['合计'])
style_header(ws, ws.max_row, 8)
for iw in ISO_WEEKS:
    vals = [UTIL[(iw, ch)] for ch in ('XHS', 'DY', 'SPH', 'MP', 'SQ')]
    ws.append([iw] + vals + [sum(vals)])
# ISO周内窗口天数（首尾部分周）
def iso_days(iw):
    return sum(1 for i in range(WIN_DAYS) if iso(WIN_START + timedelta(days=i)) == iw)


def util_cell(iw, ch):
    """单元格利用率文本：XHS=条数/(2×天数)；DY/SPH/MP=条数/周上限；SQ=条数(无上限)。"""
    n = UTIL[(iw, ch)]
    if ch == 'XHS':
        cap = XHS_DAY_CAP * iso_days(iw)
        return f'{n}/{cap}={n / cap * 100:.0f}%'
    if CH_CAP[ch]:
        return f'{n}/{CH_CAP[ch]}={n / CH_CAP[ch] * 100:.0f}%'
    return f'{n}/—'


ws.append([])
ws.append(['ISO周'] + [f'{CH_NAME[c]}利用率' for c in ('XHS', 'DY', 'SPH', 'MP', 'SQ')] + ['合计'])
style_header(ws, ws.max_row, 8)
for iw in ISO_WEEKS:
    ws.append([iw] + [util_cell(iw, ch) for ch in ('XHS', 'DY', 'SPH', 'MP', 'SQ')]
              + [sum(UTIL[(iw, ch)] for ch in ('XHS', 'DY', 'SPH', 'MP', 'SQ'))])
ws.append(['渠道合计'] + [CH_STAT[c] for c in ('XHS', 'DY', 'SPH', 'MP', 'SQ')] + [N_OK])
autowidth(ws, [10] + [12] * 7)
wrap_all(ws, 4)

# 派生依赖链核对
ws = wb.create_sheet('派生链核对')
ws.append([f'{BRAND} · 派生内容依赖链核对（长文→切片→社群三层）'])
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
ws.cell(row=1, column=1).font = __import__('openpyxl').styles.Font(bold=True, size=12)
ws.append([])
ws.append(['二层派生', '一层派生(父)', '一层父(长文)', '长文排定日', '切片排定日', '社群排定日',
           '切片间隔(天)', '社群间隔(天)', '链路状态'])
style_header(ws, ws.max_row, 9)
for cid, p1, gp, d2, d1, d0 in CHAINS:
    if d2 and d1 and d0:
        gap1 = (d1 - d2).days
        gap2 = (d0 - d1).days if d0 else None
        st = f'链路闭合(间隔{gap1}/{gap2}天∈[1,3])' if gap2 is not None else '社群未排入'
        ws.append([cid, p1, gp, d2.strftime('%m-%d'), d1.strftime('%m-%d'),
                   d0.strftime('%m-%d') if d0 else '未排入', gap1, gap2 if gap2 is not None else '—', st])
    else:
        ws.append([cid, p1, gp,
                   d2.strftime('%m-%d') if d2 else '未排入',
                   d1.strftime('%m-%d') if d1 else '未排入',
                   d0.strftime('%m-%d') if d0 else '未排入', '—', '—',
                   '链路断裂(上游未排入，级联未排入)'])
autowidth(ws, [10, 12, 14, 11, 12, 12, 12, 12, 34])
wrap_all(ws, 4)

# 冲突检测与复核
ws = wb.create_sheet('冲突检测与复核')
ws.append([f'{BRAND} · 排期冲突检测与逐规则复核（{PERIOD}）'])
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
ws.cell(row=1, column=1).font = __import__('openpyxl').styles.Font(bold=True, size=12)
ws.append([])
ws.append(['复核项', '规则', '校验结果', '明细'])
style_header(ws, ws.max_row, 4)
checks = [
    ('RQ-001 窗口', f'排定日期∈{WIN_START}~{WIN_END}',
     f'{N_OK}/{N_ALL}条已排入全部在窗口内；未排入{N_BAD}条不占日期', '程序断言通过'),
    ('RQ-002 主题周', '排定日∈目标主题周(TW1~TW5)',
     f'{N_OK}条已排入逐条校验0跨周', '程序断言通过'),
    ('RQ-003 渠道槽位', 'XHS≤2/日；DY≤3、SPH≤1、MP≤1/ISO周；SQ无槽位',
     f'逐日逐ISO周复核：XHS峰值{max((xhs_day.get(WIN_START + timedelta(days=i), 0) for i in range(WIN_DAYS)), default=0)}条/日；DY/SPH/MP周计数均≤上限', '程序断言通过'),
    ('RQ-004 假期节点', '冻结期就绪顺延；10-01~03促销引流禁发',
     f'就绪顺延{sum(1 for it in POOL if FREEZE_START <= d(it["ready"]) <= FREEZE_END)}条；已排促销引流{sum(1 for r in SCHEDULED if r["attr"] == "促销引流")}条均避开10-01~03', '程序断言通过'),
    ('RQ-005 最早可发日', '最早可发日=max(就绪+周期,10-01)',
     '全部已排入排定日≥各自最早可发日', '程序断言通过'),
    ('RQ-006 排序贪心', '原创优先级排序+派生父日排序',
     f'原创{sum(1 for it in POOL if it["layer"] == 0)}条两阶段处理；派生一层{sum(1 for it in POOL if it["layer"] == 1)}条/二层{sum(1 for it in POOL if it["layer"] == 2)}条', '程序断言通过'),
    ('RQ-007 派生依赖', '派生日∈[父日+1,父日+3]∩目标周',
     f'已排派生{sum(1 for r in SCHEDULED if r["layer"] > 0)}条逐条校验间隔∈[1,3]天', '程序断言通过'),
    ('RQ-008 周产能', f'原创≤{QUOTA_ORIG}/派生≤{QUOTA_DERIVED}每ISO周',
     '逐ISO周计数全部≤上限', '程序断言通过'),
    ('RQ-009 素材复用', f'同素材当月≤{MAT_CAP}条',
     f'素材编号{len(set(it["mat"] for it in POOL))}个，已排计数全部≤{MAT_CAP}', '程序断言通过'),
    ('RQ-010 冲突检测', '未排入原因+级联归因+复核勾稽',
     f'未排入{N_BAD}条：' + '、'.join(f'{k}{v}条' for k, v in REASON_STAT.items()), '见未排入清单'),
    ('断档检测', '连续零发布日≥3天判定为发布断档风险',
     f'窗口内零发布日共{EMPTY_DAYS}天；≥3天断档{len(LONG_GAPS)}段：' +
     ('、'.join(f'{a.strftime("%m-%d")}~{b.strftime("%m-%d")}({(b - a).days + 1}天)' for a, b in LONG_GAPS) if LONG_GAPS else '无'),
     '见发布日历'),
]
for r in checks:
    ws.append(list(r))
autowidth(ws, [16, 44, 70, 22])
wrap_all(ws, 4)

wb.save(os.path.join(DEL, '2025年10月全渠道内容发布排期表.xlsx'))
print('written: deliverable')

# ============ stats.json ============
theme_weeks = OrderedDict()
for tw in TW:
    theme_weeks[tw] = OrderedDict([
        ('name', TW[tw][2]), ('range', TW[tw][0] + '~' + TW[tw][1]),
        ('demand', sum(1 for r in rows if r['tw'] == tw)),
        ('scheduled', TW_STAT[tw][0]),
        ('rate_pct', round(TW_STAT[tw][0] / TW_STAT[tw][1] * 100, 1))])
unscheduled_detail = OrderedDict()
for r in UNSCHEDULED:
    unscheduled_detail[r['id']] = OrderedDict([
        ('ch', r['ch_name']), ('title', r['title']), ('tw', r['tw_name']),
        ('earliest', r['earliest']), ('reason', r['reason'])])
iso_utilization = OrderedDict()
for iw in ISO_WEEKS:
    iso_utilization[iw] = OrderedDict((ch, UTIL[(iw, ch)]) for ch in ('XHS', 'DY', 'SPH', 'MP', 'SQ'))
derived_chains = OrderedDict()
for c in CHAINS:
    derived_chains[c[0]] = OrderedDict([
        ('parent_l1', c[1]), ('grandparent', c[2]),
        ('mp_date', c[3].strftime('%m-%d') if c[3] else None),
        ('clip_date', c[4].strftime('%m-%d') if c[4] else None),
        ('sq_date', c[5].strftime('%m-%d') if c[5] else None)])
stats = OrderedDict([
    ('report_date', REPORT_DATE), ('brand', BRAND), ('period', PERIOD), ('scope', SCOPE),
    ('window_days', WIN_DAYS), ('iso_weeks', ISO_WEEKS),
    ('totals', OrderedDict([('all', N_ALL), ('scheduled', N_OK), ('unscheduled', N_BAD),
                            ('rate_pct', round(N_OK / N_ALL * 100, 1))])),
    ('theme_weeks', theme_weeks),
    ('attr_scheduled', ATTR_STAT),
    ('channel_scheduled', CH_STAT),
    ('unscheduled_reasons', REASON_STAT),
    ('unscheduled_detail', unscheduled_detail),
    ('iso_utilization', iso_utilization),
    ('derived_chains', derived_chains),
    ('freeze_adjusted', [it['id'] for it in POOL
                         if FREEZE_START <= d(it['ready']) <= FREEZE_END]),
    ('calendar_gaps', OrderedDict([
        ('empty_days', EMPTY_DAYS),
        ('long_gaps', [[a.strftime('%m-%d'), b.strftime('%m-%d'), (b - a).days + 1] for a, b in LONG_GAPS]),
        ('all_streaks', [[a.strftime('%m-%d'), b.strftime('%m-%d'), (b - a).days + 1] for a, b in GAP_STREAKS]),
    ])),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done')
print('scheduled:', N_OK, '/', N_ALL, '=', round(N_OK / N_ALL * 100, 1), '%')
print('unscheduled:', [(r['id'], r['reason']) for r in UNSCHEDULED])
print('reason stat:', dict(REASON_STAT))
print('TW stat:', {k: f'{v[0]}/{v[1]}' for k, v in TW_STAT.items()})
print('attr:', dict(ATTR_STAT), 'ch:', dict(CH_STAT))
print('empty_days:', EMPTY_DAYS, 'long_gaps:', [(a.strftime('%m-%d'), b.strftime('%m-%d')) for a, b in LONG_GAPS])
for c in CHAINS:
    print('chain', c)
