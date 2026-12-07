#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
tid=7709037509586489130 计算门店岗位需求（P2 meta_hit=false）
场景：棉朵BloomBaby国内2直营旗舰店（SH-S01上海静安旗舰店、CD-S01成都太古里旗舰店）
双12大促周（2025-12-08~2025-12-14，7天×12营业小时=168小时槽，42班次槽，CNY口径）
分时客流、进店转化、客单与排队等候阈值驱动的四岗位（育儿顾问/收银结算/理货补货/O2O打包拣货）
分时工时→早/中/晚班次需求人次测算与人力预算校核。
与T9（北美3合作店Cyber Week退换货潮+圣诞礼盒季多任务工时动因，USD口径）完全区分。
产出：attachments 5份 + deliverables 1份（6工作表）+ tmp/stats.json。
"""
import json
import math
import os
import sys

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

TID = '7709037509586489130'
PROMO_WEEK = '2025-12-08~2025-12-14'
CURRENCY = 'CNY'
CALIBER_NOTE = '国内直营口径：仅限SH-S01上海静安旗舰店与CD-S01成都太古里旗舰店（CNY口径），不含北美合作店与具体员工排班表'

ROLES = ['育儿顾问', '收银结算', '理货补货', 'O2O打包拣货']
SHIFTS = [
    ('早班', '10:00-14:00', [10, 11, 12, 13]),
    ('中班', '14:00-18:00', [14, 15, 16, 17]),
    ('晚班', '18:00-22:00', [18, 19, 20, 21]),
]
HOUR_TO_SHIFT = {h: sname for sname, _, hrs in SHIFTS for h in hrs}
HOURS = list(range(10, 22))

STORES = {
    'SH-S01': {
        'name': '棉朵BloomBaby上海静安旗舰店',
        'city': '上海',
        'area_sqm': 320,
        'pos_counters': 3,
        'o2o_stations': 3,
        'wages': {'育儿顾问': 68, '收银结算': 54, '理货补货': 50, 'O2O打包拣货': 54},
        'approved_budget': 43500.00,
        'role_budgets': {'育儿顾问': 14500.00, '收银结算': 9200.00, '理货补货': 10200.00, 'O2O打包拣货': 9600.00},
        'target_labor_pct': 0.054,  # <= 5.4%
        'target_splh': 1150.0,      # >= 1150 CNY/人时
    },
    'CD-S01': {
        'name': '棉朵BloomBaby成都太古里旗舰店',
        'city': '成都',
        'area_sqm': 240,
        'pos_counters': 2,
        'o2o_stations': 2,
        'wages': {'育儿顾问': 52, '收银结算': 42, '理货补货': 38, 'O2O打包拣货': 42},
        'approved_budget': 30800.00,
        'role_budgets': {'育儿顾问': 10200.00, '收银结算': 6200.00, '理货补货': 7500.00, 'O2O打包拣货': 6900.00},
        'target_labor_pct': 0.048,  # <= 4.8%
        'target_splh': 1000.0,      # >= 1000 CNY/人时
    },
}

DAYS = [
    ('2025-12-08', '周一', '预热期', 0.76, 0.0, 0),
    ('2025-12-09', '周二', '预热期', 0.80, 0.0, 0),
    ('2025-12-10', '周三', '预热期', 0.88, 0.0, 0),
    ('2025-12-11', '周四', '预热内购夜', 1.04, 0.0, 0),
    ('2025-12-12', '周五', '双12爆发日', 1.88, 0.6, 6),
    ('2025-12-13', '周六', '双12返场高峰', 1.98, 0.6, 6),
    ('2025-12-14', '周日', '双12收官日', 1.54, 0.6, 6),
]

# 分时结构曲线（H10~H21）
HOURLY_PROFILE = {
    10: dict(vis_idx=0.44, enter_rate=0.22, conv_base=0.28, aov_base=390, upt=2.0, o2o_idx=0.55, rush_p=0.20, inspect=12, reset=1, tag=6),
    11: dict(vis_idx=0.72, enter_rate=0.24, conv_base=0.31, aov_base=460, upt=2.0, o2o_idx=1.08, rush_p=0.32, inspect=10, reset=2, tag=4),
    12: dict(vis_idx=0.86, enter_rate=0.25, conv_base=0.33, aov_base=480, upt=2.5, o2o_idx=1.28, rush_p=0.36, inspect=10, reset=2, tag=2),
    13: dict(vis_idx=0.94, enter_rate=0.26, conv_base=0.35, aov_base=660, upt=2.0, o2o_idx=0.96, rush_p=0.28, inspect=10, reset=3, tag=2),
    14: dict(vis_idx=1.16, enter_rate=0.28, conv_base=0.36, aov_base=730, upt=2.5, o2o_idx=0.86, rush_p=0.25, inspect=12, reset=4, tag=2),
    15: dict(vis_idx=1.22, enter_rate=0.28, conv_base=0.37, aov_base=720, upt=2.5, o2o_idx=0.92, rush_p=0.26, inspect=12, reset=4, tag=2),
    16: dict(vis_idx=1.10, enter_rate=0.27, conv_base=0.35, aov_base=580, upt=2.5, o2o_idx=1.02, rush_p=0.30, inspect=12, reset=3, tag=4),
    17: dict(vis_idx=0.94, enter_rate=0.25, conv_base=0.34, aov_base=490, upt=2.0, o2o_idx=1.15, rush_p=0.34, inspect=10, reset=2, tag=4),
    18: dict(vis_idx=1.16, enter_rate=0.26, conv_base=0.38, aov_base=480, upt=2.5, o2o_idx=1.28, rush_p=0.38, inspect=12, reset=3, tag=6),
    19: dict(vis_idx=1.44, enter_rate=0.29, conv_base=0.43, aov_base=540, upt=3.0, o2o_idx=1.46, rush_p=0.42, inspect=15, reset=4, tag=4),
    20: dict(vis_idx=1.38, enter_rate=0.28, conv_base=0.42, aov_base=520, upt=2.5, o2o_idx=1.36, rush_p=0.40, inspect=15, reset=3, tag=2),
    21: dict(vis_idx=0.58, enter_rate=0.22, conv_base=0.32, aov_base=330, upt=2.0, o2o_idx=0.65, rush_p=0.22, inspect=10, reset=1, tag=10),
}

# 规则阈值常量（附件05 DEM-01~08, BUD-01~04）
NIGHT_SHIFT_SUBSIDY = 4   # 晚班补贴 +4 CNY/人时
PROMO_PEAK_SUBSIDY = 6    # 双12爆发三日（12-12~12-14）补贴 +6 CNY/人时
LOAD_CAPS = {'育儿顾问': 0.85, '收银结算': 0.75, '理货补货': 0.90, 'O2O打包拣货': 0.80}
ROLE_FLOORS = {'育儿顾问': 1, '收银结算': 1, '理货补货': 1, 'O2O打包拣货': 1}


def consult_params(aov):
    """DEM-02: 按客单价分档返回(档位说明, 接诊渗透率, 单次标准咨询分钟)。"""
    if aov >= 700:
        return '高客单(≥700元)', 0.30, 10.0
    if aov >= 400:
        return '中客单[400,700)', 0.25, 8.0
    return '常规客单(<400元)', 0.20, 6.0


def _avoid_boundary(val, cap, margin=0.022):
    """检查 val/cap 是否距整数界线 < margin。"""
    r = val / cap
    return abs(r - round(r)) < margin


def build_raw_inputs():
    """确定性构造5份输入附件的原始业务记录，所有数值均为显式输入事实，且确保远离ceil整数边界。"""
    pos_records = []
    o2o_records = []
    restock_records = []
    day_meta = {d[0]: d for d in DAYS}

    for scode in ['SH-S01', 'CD-S01']:
        store_vis_scale = 26.0 if scode == 'SH-S01' else 21.5
        store_o2o_scale = 8.8 if scode == 'SH-S01' else 7.2
        aov_offset = 30 if scode == 'SH-S01' else -40

        for dt, wd, dtype, dfac, promo_addon, promo_sub in DAYS:
            for h in HOURS:
                p = HOURLY_PROFILE[h]
                eve_boost = 1.28 if (dt == '2025-12-11' and h >= 18) else 1.0
                o2o_boost = 1.15 if (dt in ('2025-12-12', '2025-12-13') and h in (11, 12, 19, 20)) else 1.0

                visitors = max(6, round(store_vis_scale * p['vis_idx'] * dfac * eve_boost))
                conv_rate = min(0.48, p['conv_base'] + (0.04 if dt in ('2025-12-12', '2025-12-13') else (0.02 if dt == '2025-12-14' else 0.0)))
                pos_orders = max(2, round(visitors * conv_rate))
                upt = p['upt']
                if upt == 2.5 and pos_orders % 2 == 1:
                    pos_orders += 1

                raw_aov = p['aov_base'] + aov_offset + (25 if dt in ('2025-12-12', '2025-12-13') else 0)
                if 385 <= raw_aov <= 415:
                    raw_aov = 425 if raw_aov >= 400 else 375
                if 685 <= raw_aov <= 715:
                    raw_aov = 725 if raw_aov >= 700 else 675
                aov = int(raw_aov)

                # 微调 visitors 远离 R1 ceil 整数界线
                _, c_rate, c_min = consult_params(aov)
                while _avoid_boundary((visitors * c_rate * c_min) / 60.0, LOAD_CAPS['育儿顾问']):
                    visitors += 1

                # 微调 pos_orders 远离 R2 ceil 整数界线（保持 upt=2.5 时为偶数）
                step_pos = 2 if upt == 2.5 else 1
                while _avoid_boundary((pos_orders * (2.2 + promo_addon + 0.5 * upt)) / 60.0, LOAD_CAPS['收银结算']):
                    pos_orders += step_pos

                passby = max(visitors + 20, round(visitors / p['enter_rate']))
                pos_units = int(round(pos_orders * upt))
                pos_gmv = pos_orders * aov

                # O2O 4渠道拆解
                o2o_orders = max(2, round(store_o2o_scale * p['o2o_idx'] * dfac * o2o_boost))
                o2o_upt = 2.0 if h in (10, 17, 21) else (2.5 if h in (11, 13, 14, 15, 16, 18, 20) else 3.0)
                if o2o_upt == 2.5 and o2o_orders % 2 == 1:
                    o2o_orders += 1
                step_o2o = 2 if o2o_upt == 2.5 else 1
                rush_ratio = min(0.55, p['rush_p'] + (0.08 if dt in ('2025-12-12', '2025-12-13') else 0.0))
                while True:
                    o2o_units = int(round(o2o_orders * o2o_upt))
                    rush_orders = round(o2o_orders * rush_ratio)
                    r4_wl = (2.2 * o2o_orders + 0.8 * o2o_units + 1.0 * rush_orders) / 60.0
                    if not _avoid_boundary(r4_wl, LOAD_CAPS['O2O打包拣货']):
                        break
                    o2o_orders += step_o2o

                c_meituan = round(o2o_orders * 0.40)
                c_jddj = round(o2o_orders * 0.25)
                c_mini = round(o2o_orders * 0.22)
                c_dy = o2o_orders - c_meituan - c_jddj - c_mini
                if c_dy < 0:
                    c_meituan += c_dy
                    c_dy = 0
                o2o_aov = 215 if scode == 'SH-S01' else 190
                if dt in ('2025-12-12', '2025-12-13'):
                    o2o_aov += 20
                o2o_gmv = o2o_orders * o2o_aov

                # 补货与店务任务（附件03）
                inbound_units = 0
                if h == 10:
                    base_in = 140 if scode == 'SH-S01' else 100
                    inbound_units = round(base_in * (1.45 if dt in ('2025-12-12', '2025-12-13') else (1.20 if dt in ('2025-12-11', '2025-12-14') else 1.0)))
                closing_min = (24 if scode == 'SH-S01' else 18) if h == 21 else 0
                inspect_min = p['inspect'] if scode == 'SH-S01' else max(8, p['inspect'] - 2)
                resets = round(p['reset'] * (1.5 if dt in ('2025-12-12', '2025-12-13') else 1.0))
                tags = p['tag'] * (2 if dt in ('2025-12-11', '2025-12-12') else 1)

                # 微调 tags 远离 R3 ceil 整数界线
                while True:
                    r3_min = (
                        0.6 * (pos_units + o2o_units)
                        + 0.5 * inbound_units
                        + inspect_min
                        + 3.0 * resets
                        + 1.0 * tags
                        + closing_min
                    )
                    if not _avoid_boundary(r3_min / 60.0, LOAD_CAPS['理货补货']):
                        break
                    tags += 2

                pos_records.append({
                    'store': scode,
                    'date': dt,
                    'weekday': wd,
                    'day_type': dtype,
                    'hour': h,
                    'hour_label': f'{h:02d}:00-{h+1:02d}:00',
                    'shift': HOUR_TO_SHIFT[h],
                    'passby': passby,
                    'visitors': visitors,
                    'pos_orders': pos_orders,
                    'upt': upt,
                    'pos_units': pos_units,
                    'aov': aov,
                    'pos_gmv': pos_gmv,
                    'peak_flag': '大促高峰' if (dt in ('2025-12-12', '2025-12-13', '2025-12-14') and h in (14, 15, 19, 20)) else ('内购夜' if (dt == '2025-12-11' and h >= 18) else '常态时段'),
                })

                o2o_records.append({
                    'store': scode,
                    'date': dt,
                    'hour': h,
                    'hour_label': f'{h:02d}:00-{h+1:02d}:00',
                    'meituan': c_meituan,
                    'jddj': c_jddj,
                    'miniprogram': c_mini,
                    'douyin_o2o': c_dy,
                    'o2o_orders': o2o_orders,
                    'o2o_upt': o2o_upt,
                    'o2o_units': o2o_units,
                    'rush_orders': rush_orders,
                    'o2o_aov': o2o_aov,
                    'o2o_gmv': o2o_gmv,
                })

                restock_records.append({
                    'store': scode,
                    'date': dt,
                    'hour': h,
                    'hour_label': f'{h:02d}:00-{h+1:02d}:00',
                    'inbound_units': inbound_units,
                    'inspect_min': inspect_min,
                    'stroller_resets': resets,
                    'tag_changes': tags,
                    'closing_audit_min': closing_min,
                    'shelf_trigger': '高动销补货' if (pos_units + o2o_units) >= 60 else '常规补货',
                })

    return pos_records, o2o_records, restock_records


def ceil_safe(val, cap, floor=1):
    """安全向上取整。"""
    ratio = val / cap
    need = math.ceil(ratio - 1e-9)
    return max(floor, need), ratio


def compute_all(pos_records, o2o_records, restock_records):
    """严格基于附件01~03原始记录与附件05规则重算168小时、42班次槽及周汇总指标。"""
    o2o_map = {(r['store'], r['date'], r['hour']): r for r in o2o_records}
    rst_map = {(r['store'], r['date'], r['hour']): r for r in restock_records}
    day_meta = {d[0]: d for d in DAYS}

    hourly_rows = []
    near_boundary = []

    for pr in pos_records:
        key = (pr['store'], pr['date'], pr['hour'])
        o2o = o2o_map[key]
        rst = rst_map[key]
        sinfo = STORES[pr['store']]
        _, wd, dtype, _, promo_addon, promo_sub = day_meta[pr['date']]

        # R1 育儿顾问基础
        aov_tier, c_rate, c_min = consult_params(pr['aov'])
        r1_min = pr['visitors'] * c_rate * c_min
        r1_wl = r1_min / 60.0
        r1_base, r1_ratio = ceil_safe(r1_wl, LOAD_CAPS['育儿顾问'], ROLE_FLOORS['育儿顾问'])

        # R2 收银结算：基础2.2分钟/单 + 0.5分钟×件数 + 爆发期叠加券核销0.6分钟/单
        r2_min = pr['pos_orders'] * (2.2 + promo_addon) + 0.5 * pr['pos_units']
        r2_wl = r2_min / 60.0
        r2_theo, r2_ratio = ceil_safe(r2_wl, LOAD_CAPS['收银结算'], ROLE_FLOORS['收银结算'])
        pos_overflow = max(0, r2_theo - sinfo['pos_counters'])
        r2_final = min(sinfo['pos_counters'], r2_theo)

        # DEM-06: 收银物理台数溢出按1:1追加育儿顾问移动POS分流支援
        r1_final = r1_base + pos_overflow

        # R3 理货补货
        total_out_units = pr['pos_units'] + o2o['o2o_units']
        r3_min = (
            0.6 * total_out_units
            + 0.5 * rst['inbound_units']
            + rst['inspect_min']
            + 3.0 * rst['stroller_resets']
            + 1.0 * rst['tag_changes']
            + rst['closing_audit_min']
        )
        r3_wl = r3_min / 60.0
        r3_final, r3_ratio = ceil_safe(r3_wl, LOAD_CAPS['理货补货'], ROLE_FLOORS['理货补货'])

        # R4 O2O打包拣货
        r4_min = 2.2 * o2o['o2o_orders'] + 0.8 * o2o['o2o_units'] + 1.0 * o2o['rush_orders']
        r4_wl = r4_min / 60.0
        r4_theo, r4_ratio = ceil_safe(r4_wl, LOAD_CAPS['O2O打包拣货'], ROLE_FLOORS['O2O打包拣货'])
        o2o_overflow = max(0, r4_theo - sinfo['o2o_stations'])
        r4_final = min(sinfo['o2o_stations'], r4_theo)

        for rname, ratio in [('育儿顾问', r1_ratio), ('收银结算', r2_ratio), ('理货补货', r3_ratio), ('O2O打包拣货', r4_ratio)]:
            frac = ratio - math.floor(ratio)
            if frac < 0.015 or frac > 0.985:
                near_boundary.append((key, rname, round(ratio, 4)))

        warnings = []
        if pos_overflow > 0:
            warnings.append(f'收银超物理台上限({r2_theo}>{sinfo["pos_counters"]})→移动POS分流+{pos_overflow}顾问')
        if o2o_overflow > 0:
            warnings.append(f'O2O超工位上限({r4_theo}>{sinfo["o2o_stations"]})→工位封顶并启预打包')

        hourly_rows.append({
            'store': pr['store'],
            'date': pr['date'],
            'weekday': wd,
            'day_type': dtype,
            'hour': pr['hour'],
            'hour_label': pr['hour_label'],
            'shift': pr['shift'],
            'visitors': pr['visitors'],
            'pos_orders': pr['pos_orders'],
            'pos_units': pr['pos_units'],
            'aov': pr['aov'],
            'aov_tier': aov_tier,
            'pos_gmv': pr['pos_gmv'],
            'o2o_orders': o2o['o2o_orders'],
            'o2o_units': o2o['o2o_units'],
            'rush_orders': o2o['rush_orders'],
            'o2o_gmv': o2o['o2o_gmv'],
            'total_gmv': pr['pos_gmv'] + o2o['o2o_gmv'],
            'inbound_units': rst['inbound_units'],
            'wl': {'育儿顾问': round(r1_wl, 4), '收银结算': round(r2_wl, 4), '理货补货': round(r3_wl, 4), 'O2O打包拣货': round(r4_wl, 4)},
            'theo': {'育儿顾问': r1_base, '收银结算': r2_theo, '理货补货': r3_final, 'O2O打包拣货': r4_theo},
            'final': {'育儿顾问': r1_final, '收银结算': r2_final, '理货补货': r3_final, 'O2O打包拣货': r4_final},
            'pos_overflow': pos_overflow,
            'o2o_overflow': o2o_overflow,
            'warnings': '；'.join(warnings) if warnings else '正常',
        })

    if near_boundary:
        raise ValueError(f'存在靠近ceil整数边界的工时比值: {near_boundary[:5]}')

    # 汇总 42 班次槽（2店 × 7天 × 3班次）
    shift_rows = []
    for scode in ['SH-S01', 'CD-S01']:
        sinfo = STORES[scode]
        for dt, wd, dtype, _, _, promo_sub in DAYS:
            for sname, srange, hrs in SHIFTS:
                sub = [x for x in hourly_rows if x['store'] == scode and x['date'] == dt and x['shift'] == sname]
                night_sub = NIGHT_SHIFT_SUBSIDY if sname == '晚班' else 0
                role_data = {}
                tot_wl = 0.0
                tot_hourly_hc_hrs = 0
                tot_shift_hc = 0
                tot_shift_hrs = 0
                tot_rigid_cost = 0.0
                tot_hourly_cost = 0.0

                for role in ROLES:
                    wl_sum = round(sum(x['wl'][role] for x in sub), 2)
                    hc_hrs = sum(x['final'][role] for x in sub)
                    peak_hc = max(x['final'][role] for x in sub)
                    shift_hrs = peak_hc * 4
                    slack_hrs = shift_hrs - hc_hrs
                    eff_rate = sinfo['wages'][role] + night_sub + promo_sub
                    rigid_cost = shift_hrs * eff_rate
                    hourly_cost = hc_hrs * eff_rate

                    role_data[role] = {
                        'wl_hours': wl_sum,
                        'hourly_hc_hours': hc_hrs,
                        'shift_hc': peak_hc,
                        'shift_hours': shift_hrs,
                        'slack_hours': slack_hrs,
                        'eff_rate': eff_rate,
                        'rigid_cost': rigid_cost,
                        'hourly_cost': hourly_cost,
                    }
                    tot_wl += wl_sum
                    tot_hourly_hc_hrs += hc_hrs
                    tot_shift_hc += peak_hc
                    tot_shift_hrs += shift_hrs
                    tot_rigid_cost += rigid_cost
                    tot_hourly_cost += hourly_cost

                shift_gmv = sum(x['total_gmv'] for x in sub)
                shift_rows.append({
                    'store': scode,
                    'date': dt,
                    'weekday': wd,
                    'day_type': dtype,
                    'shift': sname,
                    'shift_range': srange,
                    'night_sub': night_sub,
                    'promo_sub': promo_sub,
                    'roles': role_data,
                    'tot_wl_hours': round(tot_wl, 2),
                    'tot_hourly_hc_hours': tot_hourly_hc_hrs,
                    'tot_shift_hc': tot_shift_hc,
                    'tot_shift_hours': tot_shift_hrs,
                    'tot_slack_hours': tot_shift_hrs - tot_hourly_hc_hrs,
                    'tot_rigid_cost': round(tot_rigid_cost, 2),
                    'tot_hourly_cost': round(tot_hourly_cost, 2),
                    'shift_gmv': shift_gmv,
                    'shift_splh': round(shift_gmv / tot_shift_hrs, 2),
                    'shift_labor_pct': round(tot_rigid_cost / shift_gmv, 4),
                    'pos_overflow_hrs': sum(1 for x in sub if x['pos_overflow'] > 0),
                    'o2o_overflow_hrs': sum(1 for x in sub if x['o2o_overflow'] > 0),
                })

    return hourly_rows, shift_rows


def summarize_stats(pos_records, o2o_records, hourly_rows, shift_rows):
    """聚合门店、角色、全周统计写入 stats.json 供 TASK.md / spec.json / docs 引用。"""
    store_stats = {}
    for scode, sinfo in STORES.items():
        shs = [x for x in shift_rows if x['store'] == scode]
        hrs = [x for x in hourly_rows if x['store'] == scode]
        tot_gmv = sum(x['total_gmv'] for x in hrs)
        pos_gmv = sum(x['pos_gmv'] for x in hrs)
        o2o_gmv = sum(x['o2o_gmv'] for x in hrs)
        tot_visitors = sum(x['visitors'] for x in hrs)
        tot_pos_orders = sum(x['pos_orders'] for x in hrs)
        tot_o2o_orders = sum(x['o2o_orders'] for x in hrs)
        tot_wl = round(sum(x['tot_wl_hours'] for x in shs), 2)
        tot_hc_hrs = sum(x['tot_hourly_hc_hours'] for x in shs)
        tot_shift_hrs = sum(x['tot_shift_hours'] for x in shs)
        tot_shift_hc = sum(x['tot_shift_hc'] for x in shs)
        tot_slack_hrs = sum(x['tot_slack_hours'] for x in shs)
        tot_rigid_cost = round(sum(x['tot_rigid_cost'] for x in shs), 2)
        tot_hourly_cost = round(sum(x['tot_hourly_cost'] for x in shs), 2)

        by_role = {}
        for role in ROLES:
            r_wl = round(sum(x['roles'][role]['wl_hours'] for x in shs), 2)
            r_hc_hrs = sum(x['roles'][role]['hourly_hc_hours'] for x in shs)
            r_sh_hc = sum(x['roles'][role]['shift_hc'] for x in shs)
            r_sh_hrs = sum(x['roles'][role]['shift_hours'] for x in shs)
            r_cost = round(sum(x['roles'][role]['rigid_cost'] for x in shs), 2)
            r_hcost = round(sum(x['roles'][role]['hourly_cost'] for x in shs), 2)
            r_bud = sinfo['role_budgets'][role]
            by_role[role] = {
                'wl_hours': r_wl,
                'hourly_hc_hours': r_hc_hrs,
                'shift_headcounts': r_sh_hc,
                'shift_hours': r_sh_hrs,
                'slack_hours': r_sh_hrs - r_hc_hrs,
                'rigid_cost': r_cost,
                'hourly_cost': r_hcost,
                'approved_budget': r_bud,
                'budget_diff': round(r_cost - r_bud, 2),
            }

        by_day = {}
        for dt, wd, dtype, _, _, _ in DAYS:
            d_shs = [x for x in shs if x['date'] == dt]
            d_hrs = [x for x in hrs if x['date'] == dt]
            d_gmv = sum(x['total_gmv'] for x in d_hrs)
            d_cost = round(sum(x['tot_rigid_cost'] for x in d_shs), 2)
            d_sh_hrs = sum(x['tot_shift_hours'] for x in d_shs)
            d_labor_pct = round(d_cost / d_gmv, 4)
            by_day[dt] = {
                'weekday': wd,
                'day_type': dtype,
                'visitors': sum(x['visitors'] for x in d_hrs),
                'pos_orders': sum(x['pos_orders'] for x in d_hrs),
                'o2o_orders': sum(x['o2o_orders'] for x in d_hrs),
                'gmv': d_gmv,
                'shift_headcounts': sum(x['tot_shift_hc'] for x in d_shs),
                'shift_hours': d_sh_hrs,
                'hourly_hc_hours': sum(x['tot_hourly_hc_hours'] for x in d_shs),
                'rigid_cost': d_cost,
                'splh': round(d_gmv / d_sh_hrs, 2),
                'labor_pct': d_labor_pct,
                'labor_alert': d_labor_pct > sinfo['target_labor_pct'],
            }

        bud_diff = round(tot_rigid_cost - sinfo['approved_budget'], 2)
        by_shift = {}
        for sname, srange, _ in SHIFTS:
            ssh = [x for x in shs if x['shift'] == sname]
            by_shift[sname] = {
                'shift_range': srange,
                'shift_headcounts': sum(x['tot_shift_hc'] for x in ssh),
                'shift_hours': sum(x['tot_shift_hours'] for x in ssh),
                'hourly_hc_hours': sum(x['tot_hourly_hc_hours'] for x in ssh),
                'slack_hours': sum(x['tot_slack_hours'] for x in ssh),
                'rigid_cost': round(sum(x['tot_rigid_cost'] for x in ssh), 2),
                'by_role_headcounts': {role: sum(x['roles'][role]['shift_hc'] for x in ssh) for role in ROLES},
            }

        store_stats[scode] = {
            'name': sinfo['name'],
            'visitors': tot_visitors,
            'pos_orders': tot_pos_orders,
            'o2o_orders': tot_o2o_orders,
            'pos_gmv': pos_gmv,
            'o2o_gmv': o2o_gmv,
            'total_gmv': tot_gmv,
            'wl_hours': tot_wl,
            'hourly_hc_hours': tot_hc_hrs,
            'shift_headcounts': tot_shift_hc,
            'shift_hours': tot_shift_hrs,
            'slack_hours': tot_slack_hrs,
            'rigid_cost': tot_rigid_cost,
            'hourly_cost': tot_hourly_cost,
            'approved_budget': sinfo['approved_budget'],
            'budget_diff': bud_diff,
            'budget_diff_pct': round(bud_diff / sinfo['approved_budget'], 4),
            'splh': round(tot_gmv / tot_shift_hrs, 2),
            'labor_pct': round(tot_rigid_cost / tot_gmv, 4),
            'hourly_labor_pct': round(tot_hourly_cost / tot_gmv, 4),
            'pos_overflow_count': sum(1 for x in hrs if x['pos_overflow'] > 0),
            'pos_overflow_hours': [f"{x['date']} {x['hour_label']}({x['theo']['收银结算']}>{sinfo['pos_counters']})" for x in hrs if x['pos_overflow'] > 0],
            'o2o_overflow_count': sum(1 for x in hrs if x['o2o_overflow'] > 0),
            'o2o_overflow_hours': [f"{x['date']} {x['hour_label']}({x['theo']['O2O打包拣货']}>{sinfo['o2o_stations']})" for x in hrs if x['o2o_overflow'] > 0],
            'labor_alert_days': [dt for dt, dv in by_day.items() if dv['labor_alert']],
            'by_role': by_role,
            'by_shift': by_shift,
            'by_day': by_day,
        }

    tot_gmv_all = sum(v['total_gmv'] for v in store_stats.values())
    tot_shift_hrs_all = sum(v['shift_hours'] for v in store_stats.values())
    tot_hc_hrs_all = sum(v['hourly_hc_hours'] for v in store_stats.values())
    tot_wl_all = round(sum(v['wl_hours'] for v in store_stats.values()), 2)
    tot_shift_hc_all = sum(v['shift_headcounts'] for v in store_stats.values())
    tot_rigid_cost_all = round(sum(v['rigid_cost'] for v in store_stats.values()), 2)
    tot_hourly_cost_all = round(sum(v['hourly_cost'] for v in store_stats.values()), 2)
    tot_budget_all = sum(v['approved_budget'] for v in store_stats.values())

    role_totals = {}
    for role in ROLES:
        r_wl = round(sum(store_stats[s]['by_role'][role]['wl_hours'] for s in STORES), 2)
        r_hc_hrs = sum(store_stats[s]['by_role'][role]['hourly_hc_hours'] for s in STORES)
        r_sh_hc = sum(store_stats[s]['by_role'][role]['shift_headcounts'] for s in STORES)
        r_sh_hrs = sum(store_stats[s]['by_role'][role]['shift_hours'] for s in STORES)
        r_cost = round(sum(store_stats[s]['by_role'][role]['rigid_cost'] for s in STORES), 2)
        r_hcost = round(sum(store_stats[s]['by_role'][role]['hourly_cost'] for s in STORES), 2)
        r_bud = sum(store_stats[s]['by_role'][role]['approved_budget'] for s in STORES)
        role_totals[role] = {
            'wl_hours': r_wl,
            'hourly_hc_hours': r_hc_hrs,
            'shift_headcounts': r_sh_hc,
            'shift_hours': r_sh_hrs,
            'slack_hours': r_sh_hrs - r_hc_hrs,
            'rigid_cost': r_cost,
            'hourly_cost': r_hcost,
            'approved_budget': r_bud,
            'budget_diff': round(r_cost - r_bud, 2),
        }

    return {
        'tid': TID,
        'scenario': '棉朵BloomBaby国内2直营旗舰店双12大促周门店岗位需求测算',
        'promo_week': PROMO_WEEK,
        'currency': CURRENCY,
        'caliber': CALIBER_NOTE,
        'stores_count': len(STORES),
        'days_count': len(DAYS),
        'hours_per_day': len(HOURS),
        'hourly_slots': len(hourly_rows),
        'shift_slots': len(shift_rows),
        'totals': {
            'visitors': sum(v['visitors'] for v in store_stats.values()),
            'pos_orders': sum(v['pos_orders'] for v in store_stats.values()),
            'o2o_orders': sum(v['o2o_orders'] for v in store_stats.values()),
            'pos_gmv': sum(v['pos_gmv'] for v in store_stats.values()),
            'o2o_gmv': sum(v['o2o_gmv'] for v in store_stats.values()),
            'total_gmv': tot_gmv_all,
            'wl_hours': tot_wl_all,
            'hourly_hc_hours': tot_hc_hrs_all,
            'shift_headcounts': tot_shift_hc_all,
            'shift_hours': tot_shift_hrs_all,
            'slack_hours': tot_shift_hrs_all - tot_hc_hrs_all,
            'rigid_cost': tot_rigid_cost_all,
            'hourly_cost': tot_hourly_cost_all,
            'approved_budget': tot_budget_all,
            'budget_diff': round(tot_rigid_cost_all - tot_budget_all, 2),
            'splh': round(tot_gmv_all / tot_shift_hrs_all, 2),
            'labor_pct': round(tot_rigid_cost_all / tot_gmv_all, 4),
            'hourly_labor_pct': round(tot_hourly_cost_all / tot_gmv_all, 4),
            'pos_overflow_total': sum(v['pos_overflow_count'] for v in store_stats.values()),
            'o2o_overflow_total': sum(v['o2o_overflow_count'] for v in store_stats.values()),
        },
        'roles': role_totals,
        'stores': store_stats,
    }


def write_table(wb, sheet_name, title, headers, rows, widths):
    ws = wb.create_sheet(sheet_name)
    write_title(ws, title, len(headers))
    ws.append(headers)
    style_header(ws, 2, len(headers))
    for row in rows:
        ws.append(row)
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'
    return ws


def generate_attachments(pos_records, o2o_records, restock_records):
    # ---------- 附件01 双12分时客流与销售预测 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    r1 = []
    for x in pos_records:
        er = round(x['visitors'] / x['passby'], 4)
        cr = round(x['pos_orders'] / x['visitors'], 4)
        r1.append([
            x['store'], x['date'], x['weekday'], x['day_type'], x['hour_label'], x['shift'],
            x['passby'], f'{er*100:.1f}%', x['visitors'], f'{cr*100:.1f}%',
            x['pos_orders'], x['upt'], x['pos_units'], x['aov'], x['pos_gmv'], x['peak_flag'],
        ])
    write_table(
        wb, '分时客流与POS预测',
        f'棉朵BloomBaby国内直营店双12周分时客流与POS销售预测（{PROMO_WEEK}，168小时槽，CNY）',
        ['门店编码', '日期', '星期', '促期类型', '小时段', '班次归属', '过店客流', '进店率',
         '进店客流', '进店转化率', 'POS成交单数', '笔均件数UPT', 'POS售出件数', '预期客单价CNY', '预计POS GMV_CNY', '时段标记'],
        r1, [10, 12, 8, 14, 14, 10, 10, 10, 10, 12, 12, 12, 12, 14, 16, 12],
    )
    s_rows = [
        [k, v['name'], v['city'], v['area_sqm'], '10:00-22:00（12h）', v['pos_counters'], v['o2o_stations'],
         '早班10-14/中班14-18/晚班18-22', 'CNY']
        for k, v in STORES.items()
    ]
    write_table(
        wb, '门店基础参数', '国内2直营旗舰店硬件工位与营业参数',
        ['门店编码', '门店名称', '城市', '营业面积㎡', '营业时间', '物理收银台数', 'O2O打包工位数', '班次结构', '结算币种'],
        s_rows, [10, 28, 8, 12, 18, 14, 14, 28, 10],
    )
    write_table(
        wb, '口径说明', '分时客流与POS预测字段口径',
        ['字段', '口径说明'], [
            ['门店范围', '仅限国内2直营旗舰店（SH-S01上海静安旗舰店、CD-S01成都太古里旗舰店），CNY口径'],
            ['时间窗口', '2025-12-08（周一）~2025-12-14（周日），共7天×12营业小时（10:00-22:00）=168小时槽'],
            ['进店率/转化率', '进店率=进店客流÷过店客流；进店转化率=POS成交单数÷进店客流'],
            ['POS售出件数', 'POS售出件数=POS成交单数×笔均件数UPT（整数闭环），用于收银扫码与理货动销回补计算'],
            ['预期客单价CNY', '驱动育儿顾问咨询渗透率与单次服务时长分档（<400/[400,700)/≥700元）'],
        ], [18, 92],
    )
    wb.save(os.path.join(ATT, '附件01_双12分时客流与销售预测.xlsx'))

    # ---------- 附件02 O2O即时零售与同城履约单量 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    r2 = []
    for x in o2o_records:
        rp = x['rush_orders'] / x['o2o_orders'] * 100
        r2.append([
            x['store'], x['date'], x['hour_label'], x['meituan'], x['jddj'], x['miniprogram'], x['douyin_o2o'],
            x['o2o_orders'], x['o2o_upt'], x['o2o_units'], x['rush_orders'], f'{rp:.1f}%', x['o2o_aov'], x['o2o_gmv'],
        ])
    write_table(
        wb, '分时O2O订单预测',
        f'棉朵BloomBaby直营店O2O即时零售分时订单预测（{PROMO_WEEK}，168小时槽，CNY）',
        ['门店编码', '日期', '小时段', '美团闪购单', '京东到家单', '小程序同城单', '抖音小时达单',
         'O2O总单数', 'O2O单均件数', 'O2O出货总件数', '加急15分单数', '加急单占比', 'O2O客单价CNY', '预计O2O GMV_CNY'],
        r2, [10, 12, 14, 12, 12, 12, 12, 12, 12, 14, 14, 12, 14, 16],
    )
    write_table(
        wb, 'O2O履约与工位参数', 'O2O即时零售履约SLA与工位上限参数',
        ['参数项', '标准值', '说明'], [
            ['常规履约SLA', '30分钟同城达（10分钟内完成拣货打包交接）', '美团/京东/小程序/抖音小时达通用'],
            ['加急履约SLA', '15分钟出库打包（超时率红线≤2%）', '双12高优先级加急单（含婴儿车配件/急用纸尿裤湿巾）'],
            ['基础拣货路径', '2.2分钟/单', '接单打印小票+货架/前置仓走动拣货'],
            ['扫描复核封箱', '0.8分钟/件', '按O2O出货总件数计量，含效期核验与防漏液封袋'],
            ['加急插单核验', '+1.0分钟/加急单', '按加急15分单数计量，优先分拣与骑手核销交接'],
            ['打包台物理工位', 'SH-S01=3工位 / CD-S01=2工位', '超出工位上限按物理工位封顶并触发预打包预警（DEM-07）'],
        ], [20, 34, 62],
    )
    write_table(
        wb, '口径说明', 'O2O履约预测口径说明',
        ['项目', '说明'], [
            ['渠道合并', 'O2O总单数 = 美团闪购 + 京东到家 + 小程序同城 + 抖音小时达，4渠道求和严格闭合'],
            ['动销联动', 'O2O出货总件数从门店货架及前置仓出库，与附件01 POS售出件数合并驱动附件03理货补货工时'],
        ], [18, 92],
    )
    wb.save(os.path.join(ATT, '附件02_O2O即时零售与同城履约单量.xlsx'))

    # ---------- 附件03 补货任务与陈列盘点工时底表 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    r3 = [[
        x['store'], x['date'], x['hour_label'], x['inbound_units'],
        x['inspect_min'], x['stroller_resets'], x['tag_changes'], x['closing_audit_min'], x['shelf_trigger'],
    ] for x in restock_records]
    write_table(
        wb, '分时补货与店务任务',
        f'门店分时补货与陈列盘点店务任务输入（{PROMO_WEEK}，168小时槽）',
        ['门店编码', '日期', '小时段', '夜间到货上架件数(H10)', '常规陈列巡检分钟',
         '大件试推样车复位次数', '价签/防盗扣更换件数', '闭店日清盘点分钟(H21)', '补货强度标记'],
        r3, [10, 12, 14, 22, 18, 22, 20, 22, 14],
    )
    sku_norms = [
        ['耗材族', 'NB-DB01/FW-80（纸尿裤/湿巾）', '动销实时回补', '0.60分钟/件', '线下POS售出件数 + O2O出货件数合计驱动'],
        ['喂养家居族', 'BF-150/FM-02/BS-4（奶瓶/辅食机/床品）', '动销实时回补', '0.60分钟/件', '含货架补面与效期先进先出核对'],
        ['大件出行族', 'BB-1000/CS-200/MB-300（婴儿车/安全座椅）', '试推样车复位', '3.00分钟/次', '顾客试推折叠体验后样车清洁复位与安全锁检查'],
        ['全品类到货', '早段夜间统筹补货入店件数', '早段到货上架', '0.50分钟/件', '仅10:00-11:00（H10）发生，扫码入库与前置仓上架'],
        ['全品类价签', '双12活动价签/防盗扣更换', '价签防盗扣作业', '1.00分钟/件', '重点集中在12-11内购夜换签与12-12正日补签'],
        ['门店闭店盘点', '日清盘点与次日备货整理', '闭店日清盘点', 'SH 24分 / CD 18分', '仅21:00-22:00（H21）发生'],
    ]
    write_table(
        wb, '商品族补货标准工时', '棉朵BloomBaby门店SKU族理货与陈列定额（CNY门店适用）',
        ['商品族', '代表SKU', '作业类型', '标准工时定额', '口径说明'],
        sku_norms, [14, 34, 16, 18, 48],
    )
    write_table(
        wb, '口径说明', '理货补货工时数据血缘口径',
        ['项目', '口径'], [
            ['动销联动输入', '理货动销回补件数 = 附件01 POS售出件数 + 附件02 O2O出货总件数，缺一不可复算'],
            ['到货与店务输入', '早段到货件数、巡检分钟、样车复位、价签更换与闭店盘点取自本表「分时补货与店务任务」'],
        ], [18, 92],
    )
    wb.save(os.path.join(ATT, '附件03_补货任务与陈列盘点工时底表.xlsx'))

    # ---------- 附件04 岗位薪酬标准与门店人力预算 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    w_rows = []
    for scode, sinfo in STORES.items():
        for role in ROLES:
            base = sinfo['wages'][role]
            w_rows.append([
                scode, sinfo['name'], role, base, NIGHT_SHIFT_SUBSIDY, PROMO_PEAK_SUBSIDY,
                base + NIGHT_SHIFT_SUBSIDY, base + PROMO_PEAK_SUBSIDY,
                base + NIGHT_SHIFT_SUBSIDY + PROMO_PEAK_SUBSIDY,
                sinfo['role_budgets'][role],
            ])
    write_table(
        wb, '岗位时薪与补贴标准', '国内直营店四岗位综合时薪与双12/晚班补贴标准（CNY/人时）',
        ['门店编码', '门店名称', '岗位名称', '基础综合时薪CNY', '晚班补贴(18-22点)',
         '双12爆发期补贴(12-12~14)', '平时晚班时薪', '爆发日早中班时薪', '爆发日晚班时薪', '分岗周批复预算CNY'],
        w_rows, [10, 28, 14, 16, 18, 22, 14, 16, 16, 18],
    )
    b_rows = [
        [k, v['name'], v['approved_budget'], f"{v['target_labor_pct']*100:.1f}%", v['target_splh'],
         '含全职折算与兼职大促外援综合用工费率；不含店长行政固定管理费']
        for k, v in STORES.items()
    ]
    write_table(
        wb, '双12周人力预算批复表', '双12大促周门店批复人力预算与人效红线',
        ['门店编码', '门店名称', '周批复总预算CNY', '人力成本率Labor%红线', '目标人效SPLH下限(CNY/人时)', '预算说明'],
        b_rows, [10, 28, 18, 22, 26, 48],
    )
    write_table(
        wb, '口径说明', '薪酬与预算口径说明',
        ['项目', '说明'], [
            ['补贴叠加规则', '晚班（18:00-22:00）补贴+4元/人时；双12爆发三日（12-12~12-14）补贴+6元/人时；两者可叠加（爆发日晚班+10元/人时）'],
            ['成本核算口径', '刚性班次排班成本 = Σ(班次需求人次×4h×有效时薪)；分时精准参考成本 = Σ(分时需求人数×1h×有效时薪)'],
            ['人效与费率', 'SPLH = 全渠道预测GMV(POS+O2O) ÷ 班次排班总工时；Labor% = 班次排班总成本 ÷ 全渠道预测GMV'],
        ], [18, 92],
    )
    wb.save(os.path.join(ATT, '附件04_岗位薪酬标准与门店人力预算.xlsx'))

    # ---------- 附件05 岗位需求测算规则与口径 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['DEM-01', '测算时间粒度与范围', '测算范围=SH-S01上海静安旗舰店、CD-S01成都太古里旗舰店；周期=2025-12-08~12-14（7天）；营业时间=10:00-22:00（12h），共168小时槽、42个4h班次槽；货币=CNY。', '全周期闭环'],
        ['DEM-02', '育儿顾问工时与排队阈值', '按附件01预期客单价AOV分三档：<400元接诊率20%×6分钟/人；[400,700)元接诊率25%×8分钟/人；≥700元接诊率30%×10分钟/人。标准工时=(进店客流×接诊率×单次分钟)/60。咨询排队≤5分钟对应安全负荷上限85%（0.85h/人），最低在岗1人：基础需求=max(1, ceil(标准工时/0.85))。', '客流+客单驱动'],
        ['DEM-03', '收银结算工时与排队阈值', '单笔收银耗时=基础结算2.2分钟/单 + 0.5分钟×笔均件数UPT + 大促核销附加（12-08~11为0；12-12~14为+0.6分钟/单）。排队≤5分钟（队列≤4人）对应安全负荷上限75%（0.75h/人），最低1人：理论需求=max(1, ceil(标准工时/0.75))。', '转化+UPT+促期驱动'],
        ['DEM-04', '理货补货工时规则', '标准工时=[0.60×(POS售出件数+O2O出货件数) + 0.50×早段到货件数 + 巡检分钟 + 3.0×样车复位次数 + 1.0×价签更换件数 + 闭店盘点分钟]/60。安全负荷上限90%（0.90h/人），最低1人：需求=max(1, ceil(标准工时/0.90))。', '线下+O2O+店务联动'],
        ['DEM-05', 'O2O打包拣货工时与时效阈值', '标准工时=(2.2×O2O总单数 + 0.8×O2O出货总件数 + 1.0×加急15分单数)/60。常规30分达/加急15分出库（超时率≤2%）对应安全负荷上限80%（0.80h/人），最低1人：理论需求=max(1, ceil(标准工时/0.80))。', 'O2O渠道与加急驱动'],
        ['DEM-06', '收银物理机台上限与跨岗分流', '物理收银台上限：SH-S01=3台、CD-S01=2台。收银最终需求=min(物理台数, 收银理论需求)；若理论需求>物理台数，溢出台数=理论-物理，触发「排队超阈预警」并1:1追加至育儿顾问（移动POS预核销/分流支援），即顾问最终需求=顾问基础需求+收银溢出。', '硬件约束+跨岗协同'],
        ['DEM-07', 'O2O物理工位上限校验', '物理O2O打包工位上限：SH-S01=3工位、CD-S01=2工位。O2O最终需求=min(物理工位数, O2O理论需求)；若理论需求>物理工位数，工位封顶并触发「O2O工位满载预警（需闲时预打包爆品耗材，不自动改写理货人数公式）」。', '物理工位约束'],
        ['DEM-08', '分时向早/中/晚班次转换', '每日12h划为3个不重叠4h班段：早班10:00-14:00(H10~H13)、中班14:00-18:00(H14~H17)、晚班18:00-22:00(H18~H21)。班次需求人次=max(班段内4小时的最终需求人数)（峰值保障法则）；班次排班工时=班次需求人次×4h；波谷冗余工时=班次排班工时-班段内分时需求人时之和。', '峰值保障排班法'],
        ['BUD-01', '人力成本与补贴口径', '有效时薪=基础时薪+(晚班4元 if 晚班)+(爆发期6元 if 12-12~14)。刚性班次成本=Σ(班次排班工时×有效时薪)；分时精准参考成本=Σ(分时需求人时×有效时薪)。', '双口径对照'],
        ['BUD-02', '周预算偏差校核', '预算偏差=刚性班次周总成本-周批复预算（正值为超预算，负值为节余）。若超预算须定量测算通过闲时兼职切分/冗余工时吸收可释放的优化空间。', '预算闭环'],
        ['BUD-03', 'Labor%红线与SPLH校验', 'Labor%=人力成本÷全渠道总GMV(POS+O2O)；SPLH=全渠道总GMV÷排班总工时。日级及周级均须对比门店红线（SH-S01: Labor%≤5.4%, SPLH≥1150；CD-S01: Labor%≤4.8%, SPLH≥1000），超红线单日标警。', '日/周双层校验'],
        ['BUD-04', '业务边界声明', '本任务仅测算四岗位分时/班次需求人次、工时与CNY预算校核，不分配具名员工排班表（属下游排班方案生成），亦不适用北美合作店USD口径及退换货潮场景。', '边界清晰'],
    ]
    write_table(
        wb, '测算规则总表', '门店岗位需求测算与人力预算校核规则（DEM-01~08, BUD-01~04）',
        ['规则编号', '规则名称', '规则正文', '执行要点'],
        rules, [12, 24, 96, 22],
    )
    write_table(
        wb, '四岗位定额与阈值表', '四岗位工时定额、负荷率上限与物理上限速查',
        ['岗位', '驱动变量', '标准耗时定额', '排队/时效SLA', '安全负荷上限', '最低在岗', '物理上限(SH/CD)'], [
            ['育儿顾问', '进店客流、AOV档位', '<400元:20%×6m；[400,700):25%×8m；≥700元:30%×10m', '咨询等候≤5分钟', '85% (0.85h/人)', '1人', '无硬上限(+收银溢出分流)'],
            ['收银结算', 'POS单数、UPT、促期', '基础2.2m/单 + 0.5m×UPT + 爆发期0.6m/单', '排队≤5分钟(≤4人)', '75% (0.75h/人)', '1人', 'SH=3台 / CD=2台(DEM-06)'],
            ['理货补货', 'POS+O2O件数、附件03任务', '动销0.60m/件+到货0.50m/件+巡检/复位×3m/换签×1m/盘点', '货架不断货补面', '90% (0.90h/人)', '1人', '无硬上限'],
            ['O2O打包拣货', 'O2O单数、件数、加急单', '基础2.2m/单 + 0.8m×件数 + 1.0m×加急单', '常规30分/加急15分(超时≤2%)', '80% (0.80h/人)', '1人', 'SH=3工位 / CD=2工位(DEM-07)'],
        ], [14, 22, 46, 24, 16, 10, 26],
    )
    write_table(
        wb, '班次切片与时间表', '每日12营业小时→早/中/晚3班次映射规则',
        ['班次', '覆盖时段', '包含小时槽', '班次时长', '晚班补贴', '人数汇总规则'], [
            ['早班', '10:00-14:00', 'H10, H11, H12, H13', '4小时', '0元/人时', 'max(4小时最终需求人数)'],
            ['中班', '14:00-18:00', 'H14, H15, H16, H17', '4小时', '0元/人时', 'max(4小时最终需求人数)'],
            ['晚班', '18:00-22:00', 'H18, H19, H20, H21', '4小时', '+4元/人时', 'max(4小时最终需求人数)'],
        ], [10, 14, 22, 10, 12, 28],
    )
    write_table(
        wb, '交付物字段字典', '交付台账结构与必审指标字典',
        ['工作表', '必填要素', '说明'], [
            ['测算总览', '分店×分岗周净工时/分时人时/班次人次/班次工时/成本/预算偏差/GMV/SPLH/Labor%', '核心汇总视图'],
            ['门店日班次需求矩阵', '42槽早中晚四岗需求人次、排班工时、波谷冗余工时、班次成本与Labor%', '直接对接下游排班需求'],
            ['分时岗位需求明细', '168小时全驱动输入+四岗标准工时+理论/最终人数+溢出预警', '全量可复算底稿'],
            ['预算校核与人效分析', '分店日级Labor%/SPLH校核+刚性vs分时优化测算', '预算偏差原因与调优方案'],
            ['边界校验与异常预警', 'DEM-06收银溢出/DEM-07 O2O饱和/BUD-03日Labor%超红线清单', '异常处置闭环'],
            ['口径与数据血缘说明', 'DEM-01~08/BUD-01~04与5附件映射及同s3姊妹题边界', '审计合规说明'],
        ], [22, 66, 28],
    )
    wb.save(os.path.join(ATT, '附件05_岗位需求测算规则与口径.xlsx'))


def generate_deliverable(hourly_rows, shift_rows, stats):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # 1. 测算总览
    ov_rows = []
    for scode in ['SH-S01', 'CD-S01']:
        st = stats['stores'][scode]
        for role in ROLES:
            rv = st['by_role'][role]
            ov_rows.append([
                scode, st['name'], role, rv['wl_hours'], rv['hourly_hc_hours'],
                rv['shift_headcounts'], rv['shift_hours'], rv['slack_hours'],
                rv['rigid_cost'], rv['approved_budget'], rv['budget_diff'],
                rv['hourly_cost'], '-', '-', '-',
                '超分岗预算' if rv['budget_diff'] > 0 else '预算可控',
            ])
        ov_rows.append([
            scode, st['name'], '【门店合计】', st['wl_hours'], st['hourly_hc_hours'],
            st['shift_headcounts'], st['shift_hours'], st['slack_hours'],
            st['rigid_cost'], st['approved_budget'], st['budget_diff'],
            st['hourly_cost'], st['total_gmv'], st['splh'], f"{st['labor_pct']*100:.2f}%",
            f"超周预算+{st['budget_diff']:.0f}元" if st['budget_diff'] > 0 else f"节余{-st['budget_diff']:.0f}元",
        ])
    t = stats['totals']
    ov_rows.append([
        'ALL-2店', '国内2直营旗舰店汇总', '【两店总计】', t['wl_hours'], t['hourly_hc_hours'],
        t['shift_headcounts'], t['shift_hours'], t['slack_hours'],
        t['rigid_cost'], t['approved_budget'], t['budget_diff'],
        t['hourly_cost'], t['total_gmv'], t['splh'], f"{t['labor_pct']*100:.2f}%",
        f"总偏差{t['budget_diff']:+.0f}元(分时口径可降至{t['hourly_cost']:.0f}元)",
    ])
    write_table(
        wb, '测算总览',
        f'棉朵BloomBaby双12大促周直营门店岗位需求与人力预算测算总览（{PROMO_WEEK}，CNY）',
        ['门店编码', '门店名称', '岗位维度', '净作业工时h', '分时刚性人时h', '班次需求总人次',
         '班次排班工时h', '波谷冗余工时h', '刚性班次成本CNY', '批复预算CNY', '预算偏差CNY',
         '分时参考成本CNY', '全渠道GMV_CNY', '人效SPLH(CNY/h)', 'Labor%', '预算与校核结论'],
        ov_rows, [10, 26, 14, 12, 14, 14, 14, 14, 16, 14, 14, 16, 14, 16, 10, 28],
    )

    # 2. 门店日班次需求矩阵（42槽）
    mx_rows = []
    for sh in shift_rows:
        r = sh['roles']
        mx_rows.append([
            sh['store'], sh['date'], sh['weekday'], sh['day_type'], sh['shift'], sh['shift_range'],
            r['育儿顾问']['shift_hc'], r['收银结算']['shift_hc'], r['理货补货']['shift_hc'], r['O2O打包拣货']['shift_hc'],
            sh['tot_shift_hc'], sh['tot_wl_hours'], sh['tot_hourly_hc_hours'], sh['tot_shift_hours'],
            sh['tot_slack_hours'], sh['tot_rigid_cost'], sh['tot_hourly_cost'],
            sh['shift_gmv'], sh['shift_splh'], f"{sh['shift_labor_pct']*100:.2f}%",
            '含POS溢出' if sh['pos_overflow_hrs'] > 0 else ('含O2O满载' if sh['o2o_overflow_hrs'] > 0 else '正常'),
        ])
    write_table(
        wb, '门店日班次需求矩阵',
        '双12大促周2店×7天×早中晚=42班次槽四岗位需求人次与工时矩阵',
        ['门店编码', '日期', '星期', '促期类型', '班次', '时段', '育儿顾问(人)', '收银结算(人)',
         '理货补货(人)', 'O2O打包(人)', '班次总人次', '净作业工时h', '分时需求人时h', '班次排班工时h',
         '波谷冗余工时h', '刚性班次成本CNY', '分时参考成本CNY', '班段GMV_CNY', '班段SPLH', '班段Labor%', '异常标记'],
        mx_rows, [10, 12, 8, 13, 8, 13, 12, 12, 12, 12, 11, 12, 14, 14, 14, 16, 16, 13, 12, 11, 14],
    )

    # 3. 分时岗位需求明细（168小时槽）
    hr_rows = []
    for h in hourly_rows:
        hr_rows.append([
            h['store'], h['date'], h['weekday'], h['hour_label'], h['shift'],
            h['visitors'], h['pos_orders'], h['pos_units'], h['aov'], h['aov_tier'],
            h['o2o_orders'], h['o2o_units'], h['rush_orders'], h['inbound_units'],
            round(h['wl']['育儿顾问'], 2), round(h['wl']['收银结算'], 2), round(h['wl']['理货补货'], 2), round(h['wl']['O2O打包拣货'], 2),
            h['theo']['育儿顾问'], h['theo']['收银结算'], h['theo']['理货补货'], h['theo']['O2O打包拣货'],
            h['final']['育儿顾问'], h['final']['收银结算'], h['final']['理货补货'], h['final']['O2O打包拣货'],
            h['pos_overflow'], h['o2o_overflow'], h['warnings'],
        ])
    write_table(
        wb, '分时岗位需求明细',
        '168小时槽全驱动输入、四岗位标准工时与最终需求人数明细（可由附件01~03逐行复算）',
        ['门店编码', '日期', '星期', '小时段', '班次', '进店客流', 'POS单数', 'POS件数', '客单价CNY', '客单分档',
         'O2O单数', 'O2O件数', '加急单数', '早段到货件',
         '顾问工时h', '收银工时h', '理货工时h', 'O2O工时h',
         '顾问基础人', '收银理论人', '理货理论人', 'O2O理论人',
         '顾问最终人', '收银最终人', '理货最终人', 'O2O最终人',
         'POS溢出台', 'O2O溢出位', '预警与处置标记'],
        hr_rows, [10, 12, 8, 13, 8, 9, 9, 9, 10, 15, 9, 9, 9, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 38],
    )

    # 4. 预算校核与人效分析
    bud_rows = []
    for scode in ['SH-S01', 'CD-S01']:
        st = stats['stores'][scode]
        sinfo = STORES[scode]
        for dt, dv in st['by_day'].items():
            bud_rows.append([
                scode, dt, dv['weekday'], dv['day_type'],
                dv['visitors'], dv['pos_orders'], dv['o2o_orders'], dv['gmv'],
                dv['shift_headcounts'], dv['shift_hours'], dv['hourly_hc_hours'],
                dv['shift_hours'] - dv['hourly_hc_hours'], dv['rigid_cost'],
                dv['splh'], f"{dv['labor_pct']*100:.2f}%",
                f"≤{sinfo['target_labor_pct']*100:.1f}%",
                ('超日Labor%红线（爆发期补贴+峰值班次叠加）' if dv['day_type'].startswith('双12') else '超日Labor%红线（预热期保底工时偏高）') if dv['labor_alert'] else ('达标(高峰低费率)' if dv['labor_pct'] < 0.048 else '达标'),
            ])
        # 门店周优化对比行
        save_amt = round(st['rigid_cost'] - st['hourly_cost'], 2)
        bud_rows.append([
            scode, '周汇总校核', '7天', '刚性vs精准优化',
            st['visitors'], st['pos_orders'], st['o2o_orders'], st['total_gmv'],
            st['shift_headcounts'], st['shift_hours'], st['hourly_hc_hours'],
            st['slack_hours'], st['rigid_cost'],
            st['splh'], f"{st['labor_pct']*100:.2f}%",
            f"预算{st['approved_budget']:.0f}元",
            f"刚性偏差{st['budget_diff']:+.0f}元；若用短班/错峰释放{st['slack_hours']}h波谷冗余可省{save_amt:.0f}元→降至{st['hourly_cost']:.0f}元（优于预算）",
        ])
    write_table(
        wb, '预算校核与人效分析',
        '分店日级人力成本率(Labor%)、人效(SPLH)校核及波谷冗余优化测算',
        ['门店编码', '日期/汇总', '星期', '促期/口径', '进店客流', 'POS单数', 'O2O单数', '全渠道GMV_CNY',
         '班次总人次', '排班总工时h', '分时人时h', '波谷冗余h', '刚性人力成本CNY', 'SPLH(CNY/h)',
         '实际Labor%', '目标红线/预算', '校核结论与优化建议'],
        bud_rows, [10, 12, 8, 16, 10, 10, 10, 14, 11, 12, 11, 11, 15, 13, 11, 16, 56],
    )

    # 5. 边界校验与异常预警
    warn_rows = []
    for h in hourly_rows:
        if h['pos_overflow'] > 0:
            warn_rows.append([
                h['store'], h['date'], h['hour_label'], 'DEM-06 收银物理机台溢出',
                f"理论收银{h['theo']['收银结算']}人 > 物理台{STORES[h['store']]['pos_counters']}台（标准工时{h['wl']['收银结算']:.2f}h）",
                f"收银封顶{h['final']['收银结算']}人，育儿顾问追加+{h['pos_overflow']}人手持移动POS预核销/分流至{h['final']['育儿顾问']}人",
            ])
        if h['o2o_overflow'] > 0:
            warn_rows.append([
                h['store'], h['date'], h['hour_label'], 'DEM-07 O2O打包工位饱和溢出',
                f"理论O2O {h['theo']['O2O打包拣货']}人 > 物理工位{STORES[h['store']]['o2o_stations']}个（标准工时{h['wl']['O2O打包拣货']:.2f}h）",
                f"O2O工位封顶{h['final']['O2O打包拣货']}人，须提前在早/中闲时由理货或冗余人时预打包爆品纸尿裤/湿巾并启临时移动拣货车",
            ])
    for scode in ['SH-S01', 'CD-S01']:
        st = stats['stores'][scode]
        for dt in st['labor_alert_days']:
            dv = st['by_day'][dt]
            reason_txt = '双12收官日客流回落但+6元爆发补贴与刚性峰值排班叠加，推高当日费率' if dv['day_type'].startswith('双12') else '预热期客流较低但四岗保底1人×12h导致固定工时占比较高'
            warn_rows.append([
                scode, dt, '全天12h', 'BUD-03 日级Labor%超红线',
                f"当日Labor%={dv['labor_pct']*100:.2f}% > 门店红线{STORES[scode]['target_labor_pct']*100:.1f}%（刚性成本{dv['rigid_cost']:.0f}元 / GMV {dv['gmv']:.0f}元）",
                f'{reason_txt}；建议理货与O2O闲时错峰兼顾，释放波谷冗余工时',
            ])
        if st['budget_diff'] > 0:
            warn_rows.append([
                scode, PROMO_WEEK, '周汇总', 'BUD-02 刚性班次超批复周预算',
                f"刚性班次成本{st['rigid_cost']:.0f}元 > 批复预算{st['approved_budget']:.0f}元（超支+{st['budget_diff']:.0f}元 / +{st['budget_diff_pct']*100:.1f}%）",
                f"本门店存在{st['slack_hours']}h波谷冗余工时（对应{st['rigid_cost']-st['hourly_cost']:.0f}元）；建议预热期与午后波谷用2h兼职/跨岗支援替代部分4h刚性增员，可将周成本压至批复预算以内",
            ])
    write_table(
        wb, '边界校验与异常预警',
        '硬件瓶颈溢出（DEM-06/07）、日级Labor%超标（BUD-03）与周预算偏差（BUD-02）异常台账',
        ['门店编码', '日期', '时段', '触发规则', '量化异常事实', '可执行调优方案'],
        warn_rows, [10, 14, 14, 24, 52, 64],
    )

    # 6. 口径与数据血缘说明
    cal_rows = [
        ['门店与币种边界', '国内2直营旗舰店（SH-S01上海静安/CD-S01成都太古里），双12大促周2025-12-08~12-14，全表CNY口径', 'DEM-01/BUD-04'],
        ['育儿顾问驱动(R1)', '按AOV三档确定接诊率×单次分钟：(<400:20%×6m / [400,700):25%×8m / ≥700:30%×10m)÷60÷0.85向上取整，最低1人，再加DEM-06收银溢出分流', 'DEM-02/DEM-06'],
        ['收银结算驱动(R2)', '(POS单数×(2.2+0.6爆发附加)+0.5×POS件数)÷60÷0.75向上取整，最低1人，受物理台数(SH 3/CD 2)封顶', 'DEM-03/DEM-06'],
        ['理货补货驱动(R3)', '(0.60×(POS件数+O2O件数)+0.50×早段到货+巡检+3.0×复位+1.0×换签+闭店盘点)÷60÷0.90向上取整，最低1人', 'DEM-04'],
        ['O2O打包驱动(R4)', '(2.2×O2O单数+0.8×O2O件数+1.0×加急单)÷60÷0.80向上取整，最低1人，受物理工位(SH 3/CD 2)封顶', 'DEM-05/DEM-07'],
        ['班次转换法则', '早班10-14 / 中班14-18 / 晚班18-22（共42槽）；班次需求人次=班段4h最大分时人数；班次排班工时=人次×4h', 'DEM-08'],
        ['成本与预算口径', '有效时薪=基础时薪+晚班4元+爆发三日(12-12~14)6元；SPLH=总GMV÷排班工时；Labor%=人力成本÷总GMV', 'BUD-01~03'],
        ['数据血缘', 'POS预测←附件01；O2O履约←附件02；到货与店务←附件03；时薪与预算←附件04；公式与阈值←附件05', '本台账'],
        ['姊妹题边界', '下游「生成门店排班方案」负责具名员工分配；姊妹题T9为北美3合作店Cyber Week退换货+圣诞礼盒季USD多任务核算', 'BUD-04'],
    ]
    write_table(
        wb, '口径与数据血缘说明',
        '全口径公式、数据血缘与同Skill姊妹题边界声明',
        ['口径项', '公式/定义', '依据规则'],
        cal_rows, [20, 88, 18],
    )

    wb.save(os.path.join(DEL, '双12直营门店分时与班次岗位需求测算台账.xlsx'))


def main():
    pos_r, o2o_r, rst_r = build_raw_inputs()
    hrs, shs = compute_all(pos_r, o2o_r, rst_r)
    stats = summarize_stats(pos_r, o2o_r, hrs, shs)
    generate_attachments(pos_r, o2o_r, rst_r)
    generate_deliverable(hrs, shs, stats)
    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('generated attachments=5 deliverables=1 stats=', sp)
    print('totals:', json.dumps(stats['totals'], ensure_ascii=False))
    for k, v in stats['stores'].items():
        print(k, 'cost=', v['rigid_cost'], 'bud=', v['approved_budget'], 'diff=', v['budget_diff'],
              'hourly_cost=', v['hourly_cost'], 'splh=', v['splh'], 'labor%=', v['labor_pct'],
              'pos_ovf=', v['pos_overflow_hours'], 'o2o_ovf=', v['o2o_overflow_hours'],
              'alert_days=', v['labor_alert_days'])


if __name__ == '__main__':
    main()
