#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037442859110207 核验供应商经营资质（P1 meta_hit=true）
# 场景：棉朵BloomBaby CB婴幼儿辅食国内生产型工厂三证核验。
#       主线：营业执照/食品生产许可证(SC证)/排污许可证三证勾稽、
#       经营范围关键词命中矩阵、产能-排污许可匹配、主体门槛、工商佐证交叉核对。
# 数字全部由本脚本重算并断言：命中率、覆盖率、匹配率、效期天数、分级名单。
import json
import os
import sys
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
BASELINE = date(2025, 12, 15)
REPORT_DUE = date(2025, 12, 22)
SUPPLY_START = date(2026, 2, 1)
SUPPLY_END = date(2026, 12, 31)
WARN_DAYS = 120            # 证照临期预警阈值
CORRECTION_WORKDAYS = 15   # 补正期限（工作日）
MIN_REG_CAPITAL = 1000     # 注册资本门槛（万元）
MIN_AGE_YEARS = 3          # 成立年限门槛（年）
INSURED_DIFF_LIMIT = 0.20  # 参保差异率上限（分母=申报值）

# 品类排水系数：吨废水/吨产品
WATER_COEFF = {'米粉': 3.5, '果泥': 5.0, '磨牙饼干': 2.0}
PRODUCTS = ['米粉', '果泥', '磨牙饼干']
SC_ITEM = {'米粉': '婴幼儿谷类辅助食品', '果泥': '婴幼儿罐装辅助食品', '磨牙饼干': '婴幼儿饼干'}

# 经营范围关键词命中矩阵：每个申报品类命中任一备选项即覆盖；食品生产为基础必备词
BIZ_BASE_KW = '食品生产'
BIZ_KW_GROUPS = {
    '米粉': ['婴幼儿谷类辅助食品', '特殊膳食食品', '婴幼儿配方食品'],
    '果泥': ['婴幼儿罐装辅助食品', '特殊膳食食品', '婴幼儿配方食品'],
    '磨牙饼干': ['婴幼儿饼干', '婴幼儿谷类辅助食品', '特殊膳食食品', '饼干'],
}


def d(s):
    return date.fromisoformat(s)


def fmt(dt):
    return dt.isoformat() if isinstance(dt, date) else str(dt)


def add_months(day, months):
    month = day.month - 1 + months
    year = day.year + month // 12
    month = month % 12 + 1
    month_days = [31, 29 if year % 4 == 0 and (year % 100 != 0 or year % 400 == 0) else 28,
                  31, 30, 31, 30, 31, 31, 30, 31, 30, 31]
    return date(year, month, min(day.day, month_days[month - 1]))


def add_workdays(start, n):
    cur = start
    added = 0
    while added < n:
        cur += timedelta(days=1)
        if cur.weekday() < 5:
            added += 1
    return cur


CORRECTION_DEADLINE = add_workdays(BASELINE, CORRECTION_WORKDAYS)
assert CORRECTION_DEADLINE == date(2026, 1, 5)

# ============ 输入事实：候选工厂三证申报 ============
# biz_scope/sc_items 是申报文本；官方查验结果以附件04字段为准。
FACTORIES = [
    dict(id='FAC-01', name='杭州禾初辅食科技有限公司', supply_role='CB-GM01米粉+CB-GN02果泥',
         products=['米粉', '果泥'],
         credit_code='91330100MA1HHCC01A', est_date='2019-04-15', reg_capital=2000,
         biz_scope='食品生产；婴幼儿谷类辅助食品、婴幼儿罐装辅助食品生产、销售',
         biz_official='存续',
         sc_no='SC11733011001234', sc_issue='2022-08-10', sc_expiry='2027-08-09',
         sc_items=['婴幼儿谷类辅助食品', '婴幼儿罐装辅助食品'], sc_official='有效',
         sc_note='登记状态有效，证载品种明细与申报一致',
         pe_class='简化管理', pe_expiry='2028-06-30', pe_quota=45000, pe_official='有效',
         capacity={'米粉': 4000, '果泥': 3000},
         insured_declared=210, insured_public=210, biz_exception='无',
         penalties=[], dishonest='无'),
    dict(id='FAC-02', name='湖州稚谷食品有限公司', supply_role='CB-GM01米粉+CB-BT03磨牙饼干',
         products=['米粉', '磨牙饼干'],
         credit_code='91330521MA2ZZGG02B', est_date='2018-03-20', reg_capital=1500,
         biz_scope='食品生产；特殊膳食食品生产、销售',
         biz_official='存续',
         sc_no='SC11733052102256', sc_issue='2023-05-16', sc_expiry='2028-05-15',
         sc_items=['婴幼儿谷类辅助食品', '婴幼儿饼干'], sc_official='有效',
         sc_note='登记状态有效，证载品种明细与申报一致',
         pe_class='简化管理', pe_expiry='2027-11-30', pe_quota=30000, pe_official='有效',
         capacity={'米粉': 5000, '磨牙饼干': 2000},
         insured_declared=180, insured_public=180, biz_exception='无',
         penalties=[], dishonest='无'),
    dict(id='FAC-03', name='嘉兴萌谷食品有限公司', supply_role='CB-GN02果泥+CB-BT03磨牙饼干',
         products=['果泥', '磨牙饼干'],
         credit_code='91330441MA3MMKK03C', est_date='2017-09-01', reg_capital=1800,
         biz_scope='食品生产；婴幼儿罐装辅助食品、饼干生产',
         biz_official='存续',
         sc_no='SC11733044103112', sc_issue='2022-10-20', sc_expiry='2027-10-19',
         sc_items=['婴幼儿罐装辅助食品', '婴幼儿饼干'], sc_official='有效',
         sc_note='登记状态有效，证载品种明细与申报一致',
         pe_class='简化管理', pe_expiry='2026-03-28', pe_quota=28000, pe_official='有效',
         capacity={'果泥': 4000, '磨牙饼干': 1500},
         insured_declared=165, insured_public=165, biz_exception='无',
         penalties=[], dishonest='无'),
    dict(id='FAC-04', name='宁波幼膳食品科技有限公司', supply_role='CB-GM01米粉+CB-GN02果泥',
         products=['米粉', '果泥'],
         credit_code='91330212MA4NNYY04D', est_date='2020-06-18', reg_capital=1200,
         biz_scope='食品生产；婴幼儿谷类辅助食品、婴幼儿罐装辅助食品',
         biz_official='存续',
         sc_no='SC11733021204331', sc_issue='2023-02-15', sc_expiry='2028-02-14',
         sc_items=['婴幼儿谷类辅助食品', '婴幼儿罐装辅助食品'], sc_official='有效',
         sc_note='登记状态有效，证载品种明细与申报一致',
         pe_class='简化管理', pe_expiry='2028-04-30', pe_quota=35000, pe_official='有效',
         capacity={'米粉': 3000, '果泥': 2500},
         insured_declared=156, insured_public=118, biz_exception='无',
         penalties=[dict(date='2024-08', type='环保罚款', amount='2万元', level='一般', disclosed=False)],
         dishonest='无'),
    dict(id='FAC-05', name='苏州童膳食品科技有限公司', supply_role='CB-GN02果泥',
         products=['果泥'],
         credit_code='91320505MA5TTWW05E', est_date='2018-11-05', reg_capital=1600,
         biz_scope='食品生产；婴幼儿谷类辅助食品生产、销售',
         biz_official='存续',
         sc_no='SC11732050505447', sc_issue='2022-06-01', sc_expiry='2027-05-31',
         sc_items=['婴幼儿谷类辅助食品', '婴幼儿罐装辅助食品'], sc_official='有效',
         sc_note='登记状态有效；SC证载明细覆盖果泥，但营业执照经营范围未覆盖',
         pe_class='简化管理', pe_expiry='2028-08-31', pe_quota=25000, pe_official='有效',
         capacity={'果泥': 3000},
         insured_declared=142, insured_public=142, biz_exception='无',
         penalties=[], dishonest='无'),
    dict(id='FAC-06', name='无锡启膳生物科技有限公司', supply_role='CB-GM01米粉+CB-BT03磨牙饼干',
         products=['米粉', '磨牙饼干'],
         credit_code='91320214MA6QQPP06F', est_date='2016-02-28', reg_capital=2200,
         biz_scope='食品生产；婴幼儿谷类辅助食品、饼干',
         biz_official='存续',
         sc_no='SC11732021406558', sc_issue='2021-04-06', sc_expiry='2026-04-05',
         sc_items=['婴幼儿谷类辅助食品', '婴幼儿饼干'], sc_official='有效',
         sc_note='登记状态有效；2026-04-05到期',
         pe_class='简化管理', pe_expiry='2029-01-31', pe_quota=32000, pe_official='有效',
         capacity={'米粉': 4500, '磨牙饼干': 2000},
         insured_declared=196, insured_public=196, biz_exception='无',
         penalties=[], dishonest='无'),
    dict(id='FAC-07', name='东莞婴谷食品有限公司', supply_role='CB-GN02果泥+CB-GM01米粉',
         products=['果泥', '米粉'],
         credit_code='91441900MA7RRSS07G', est_date='2017-12-10', reg_capital=1400,
         biz_scope='食品生产；特殊膳食食品生产',
         biz_official='存续',
         sc_no='SC11744190007888', sc_issue='2022-07-01', sc_expiry='2027-06-30',
         sc_items=['婴幼儿谷类辅助食品', '婴幼儿罐装辅助食品'], sc_official='查无证号',
         sc_note='许可登记库无此证号；申报扫描件印章与官方模板不一致',
         pe_class='简化管理', pe_expiry='2028-03-31', pe_quota=30000, pe_official='有效',
         capacity={'米粉': 3000, '果泥': 3500},
         insured_declared=128, insured_public=128, biz_exception='无',
         penalties=[], dishonest='无'),
    dict(id='FAC-08', name='佛山善膳食品有限公司', supply_role='CB-GN02果泥+CB-GM01米粉',
         products=['果泥', '米粉'],
         credit_code='91440605MA8FFTT08H', est_date='2019-08-22', reg_capital=1800,
         biz_scope='食品生产；婴幼儿谷类辅助食品、婴幼儿罐装辅助食品',
         biz_official='存续',
         sc_no='SC11744060508771', sc_issue='2022-12-21', sc_expiry='2027-12-20',
         sc_items=['婴幼儿谷类辅助食品'], sc_official='有效',
         sc_note='登记状态有效；证载品种明细仅谷类辅助食品，未覆盖申报果泥',
         pe_class='简化管理', pe_expiry='2028-10-31', pe_quota=26000, pe_official='有效',
         capacity={'米粉': 3500, '果泥': 2000},
         insured_declared=173, insured_public=173, biz_exception='无',
         penalties=[], dishonest='无'),
    dict(id='FAC-09', name='中山亲膳食品有限公司', supply_role='CB-GN02果泥+CB-BT03磨牙饼干',
         products=['果泥', '磨牙饼干'],
         credit_code='91442000MA9GGUU09J', est_date='2018-05-30', reg_capital=2000,
         biz_scope='食品生产；婴幼儿罐装辅助食品、饼干',
         biz_official='存续',
         sc_no='SC11744200009662', sc_issue='2023-10-01', sc_expiry='2028-09-30',
         sc_items=['婴幼儿罐装辅助食品', '婴幼儿饼干'], sc_official='有效',
         sc_note='登记状态有效，证载品种明细与申报一致',
         pe_class='简化管理', pe_expiry='2028-12-31', pe_quota=22000, pe_official='有效',
         capacity={'果泥': 6000, '磨牙饼干': 2000},
         insured_declared=150, insured_public=150, biz_exception='无',
         penalties=[], dishonest='无'),
    dict(id='FAC-10', name='漳州贝膳食品有限公司', supply_role='CB-GM01米粉',
         products=['米粉'],
         credit_code='91350623MA1KKVV10K', est_date='2024-06-20', reg_capital=1200,
         biz_scope='食品生产；婴幼儿谷类辅助食品',
         biz_official='存续',
         sc_no='SC11735062310419', sc_issue='2024-12-01', sc_expiry='2029-11-30',
         sc_items=['婴幼儿谷类辅助食品'], sc_official='有效',
         sc_note='登记状态有效，证载品种明细与申报一致',
         pe_class='登记管理', pe_expiry='2029-08-31', pe_quota=20000, pe_official='有效',
         capacity={'米粉': 4000},
         insured_declared=88, insured_public=88, biz_exception='无',
         penalties=[], dishonest='无'),
    dict(id='FAC-11', name='金华膳禾食品有限公司', supply_role='CB-GM01米粉+CB-GN02果泥+CB-BT03磨牙饼干',
         products=['米粉', '果泥', '磨牙饼干'],
         credit_code='91330702MA2HHZZ11L', est_date='2016-10-12', reg_capital=2600,
         biz_scope='食品生产；特殊膳食食品、饼干生产',
         biz_official='存续',
         sc_no='SC11733070211508', sc_issue='2024-04-01', sc_expiry='2029-03-31',
         sc_items=['婴幼儿谷类辅助食品', '婴幼儿罐装辅助食品', '婴幼儿饼干'], sc_official='有效',
         sc_note='登记状态有效，证载品种明细覆盖全部申报品类',
         pe_class='重点管理', pe_expiry='2029-06-30', pe_quota=60000, pe_official='有效',
         capacity={'米粉': 5000, '果泥': 4000, '磨牙饼干': 2500},
         insured_declared=264, insured_public=264, biz_exception='无',
         penalties=[], dishonest='无'),
]

FAC_BY_ID = {f['id']: f for f in FACTORIES}

# ============ 重算：经营范围命中、SC明细覆盖、产能排污匹配、效期 ============
for f in FACTORIES:
    f['est_dt'] = d(f['est_date'])
    f['age_years'] = (BASELINE - f['est_dt']).days / 365.25
    f['age_ok'] = add_months(f['est_dt'], MIN_AGE_YEARS * 12) <= BASELINE
    f['reg_ok'] = f['reg_capital'] >= MIN_REG_CAPITAL
    # 营业执照经营范围命中矩阵
    f['biz_base_ok'] = BIZ_BASE_KW in f['biz_scope']
    f['biz_kw_hit'] = {}
    for p in f['products']:
        f['biz_kw_hit'][p] = next((kw for kw in BIZ_KW_GROUPS[p] if kw in f['biz_scope']), None)
    f['biz_missing_products'] = [p for p in f['products'] if f['biz_kw_hit'][p] is None]
    f['biz_scope_ok'] = f['biz_base_ok'] and not f['biz_missing_products']
    # SC证载品种明细覆盖（申报文本口径）
    f['sc_missing_items'] = [SC_ITEM[p] for p in f['products'] if SC_ITEM[p] not in f['sc_items']]
    f['sc_scope_ok'] = not f['sc_missing_items']
    # 排污许可产能匹配
    f['water_required'] = sum(int(WATER_COEFF[p] * q) for p, q in f['capacity'].items())
    f['water_gap'] = f['water_required'] - f['pe_quota']
    f['pe_match'] = f['water_gap'] <= 0
    # 证照效期
    f['sc_expiry_dt'] = d(f['sc_expiry'])
    f['pe_expiry_dt'] = d(f['pe_expiry'])
    f['sc_days'] = (f['sc_expiry_dt'] - BASELINE).days
    f['pe_days'] = (f['pe_expiry_dt'] - BASELINE).days
    f['sc_expired'] = f['sc_expiry_dt'] < BASELINE
    f['pe_expired'] = f['pe_expiry_dt'] < BASELINE
    f['sc_warning'] = (not f['sc_expired']) and f['sc_days'] <= WARN_DAYS
    f['pe_warning'] = (not f['pe_expired']) and f['pe_days'] <= WARN_DAYS
    # 佐证核对
    f['insured_diff_rate'] = abs(f['insured_declared'] - f['insured_public']) / f['insured_declared']
    f['insured_diff_ok'] = f['insured_diff_rate'] <= INSURED_DIFF_LIMIT
    f['undisclosed_minor'] = [p for p in f['penalties'] if not p['disclosed'] and p['level'] == '一般']
    f['undisclosed_major'] = [p for p in f['penalties'] if not p['disclosed'] and p['level'] == '重大']
    f['info_consistency_ok'] = f['insured_diff_ok'] and not f['undisclosed_minor']

# ============ 重算：分级结论 ============
def add_issue(lst, code, text):
    if not any(x['code'] == code and x['text'] == text for x in lst):
        lst.append({'code': code, 'text': text})


RESULTS = {}
for f in FACTORIES:
    fid = f['id']
    veto, correction = [], []
    # V1 官方查验无效或证照伪造
    if f['biz_official'] != '存续':
        add_issue(veto, 'V1', f"营业执照官方登记状态为「{f['biz_official']}」，主体资格无效")
    if f['sc_official'] != '有效':
        add_issue(veto, 'V1', f"食品生产许可证官方查验为「{f['sc_official']}」：{f['sc_note']}")
    if f['pe_official'] != '有效':
        add_issue(veto, 'V1', f"排污许可证官方查验为「{f['pe_official']}」")
    # V2 证照基准日已过期
    if f['sc_expired']:
        add_issue(veto, 'V2', f"SC证已于{f['sc_expiry']}到期，基准日无效")
    if f['pe_expired']:
        add_issue(veto, 'V2', f"排污许可证已于{f['pe_expiry']}到期，基准日无效")
    # V3 经营范围/证载范围未覆盖仍申报供货
    if f['biz_official'] == '存续' and not f['biz_scope_ok']:
        if not f['biz_base_ok']:
            add_issue(veto, 'V3', f"营业执照经营范围缺基础词「{BIZ_BASE_KW}」")
        if f['biz_missing_products']:
            add_issue(veto, 'V3', '营业执照经营范围关键词组未覆盖申报品类（' + '、'.join(f['biz_missing_products']) + '）仍申报供货')
    if f['sc_official'] == '有效' and not f['sc_scope_ok']:
        add_issue(veto, 'V3', 'SC证载品种明细未覆盖申报品类（缺' + '、'.join(f['sc_missing_items']) + '）仍申报供货')
    # V4 产能-排污不匹配
    if f['pe_official'] == '有效' and not f['pe_match']:
        add_issue(veto, 'V4', f"申报产能所需排水量{f['water_required']:,}吨/年>排污许可{f['pe_quota']:,}吨/年，缺口{f['water_gap']:,}吨")
    # V5 主体门槛/严重失信与重大违规未披露
    if not f['age_ok']:
        add_issue(veto, 'V5', f"成立日期{f['est_date']}，至基准日约{f['age_years']:.1f}年<{MIN_AGE_YEARS}年，主体门槛不满足")
    if not f['reg_ok']:
        add_issue(veto, 'V5', f"注册资本{f['reg_capital']}万元<{MIN_REG_CAPITAL}万元门槛")
    if f['dishonest'] != '无' or f['biz_exception'] == '未移出' or f['undisclosed_major']:
        add_issue(veto, 'V5', '存在失信被执行、经营异常未移出或未披露重大行政处罚')
    # 补正项
    if not veto:
        if f['sc_warning']:
            add_issue(correction, 'C-EXP', f"SC证{fmt(f['sc_expiry_dt'])}到期，距基准日{f['sc_days']}天≤{WARN_DAYS}天，须提交换证受理回执")
        if f['pe_warning']:
            add_issue(correction, 'C-EXP', f"排污许可证{fmt(f['pe_expiry_dt'])}到期，距基准日{f['pe_days']}天≤{WARN_DAYS}天，须提交续证受理回执")
        if not f['insured_diff_ok']:
            add_issue(correction, 'C-INFO', f"申报参保{f['insured_declared']}人 vs 工商公示{f['insured_public']}人，差异率{f['insured_diff_rate']*100:.1f}%>{INSURED_DIFF_LIMIT*100:.0f}%")
        if f['undisclosed_minor']:
            for p in f['undisclosed_minor']:
                add_issue(correction, 'C-INFO', f"{p['date']}{p['type']}{p['amount']}（一般处罚）未在申报包披露")
    grade = '否决' if veto else ('限期补正' if correction else '通过')
    RESULTS[fid] = dict(factory=f, veto=veto, correction=correction, grade=grade)

PASS_IDS = [fid for fid, r in RESULTS.items() if r['grade'] == '通过']
CORR_IDS = [fid for fid, r in RESULTS.items() if r['grade'] == '限期补正']
VETO_IDS = [fid for fid, r in RESULTS.items() if r['grade'] == '否决']
assert PASS_IDS == ['FAC-01', 'FAC-02', 'FAC-11']
assert CORR_IDS == ['FAC-03', 'FAC-04', 'FAC-06']
assert VETO_IDS == ['FAC-05', 'FAC-07', 'FAC-08', 'FAC-09', 'FAC-10']

# ============ 汇总口径 ============
TOTAL = len(FACTORIES)
BIZ_VALID = sum(1 for f in FACTORIES if f['biz_official'] == '存续')
SC_VALID = sum(1 for f in FACTORIES if f['sc_official'] == '有效' and not f['sc_expired'])
PE_VALID = sum(1 for f in FACTORIES if f['pe_official'] == '有效' and not f['pe_expired'])
CERT_TOTAL = TOTAL * 3
CERT_VALID = BIZ_VALID + SC_VALID + PE_VALID
BIZ_SCOPE_FULL = sum(1 for f in FACTORIES if f['biz_scope_ok'])
SC_DECLARED_FULL = sum(1 for f in FACTORIES if f['sc_scope_ok'])
SC_VALID_SCOPE_FULL = sum(1 for f in FACTORIES if f['sc_official'] == '有效' and not f['sc_expired'] and f['sc_scope_ok'])
PE_MATCH_COUNT = sum(1 for f in FACTORIES if f['pe_match'])
WARN_CERTS = [(f['id'], 'SC证', f['sc_days']) for f in FACTORIES if f['sc_warning']] + \
             [(f['id'], '排污许可证', f['pe_days']) for f in FACTORIES if f['pe_warning']]
EXPIRED_CERTS = sum(1 for f in FACTORIES if f['sc_expired'] or f['pe_expired'])
AGE_OK_COUNT = sum(1 for f in FACTORIES if f['age_ok'])
REG_OK_COUNT = sum(1 for f in FACTORIES if f['reg_ok'])
INSURED_DIFF_OVER = [f for f in FACTORIES if not f['insured_diff_ok']]
UNDISCLOSED_MINOR_COUNT = sum(len(f['undisclosed_minor']) for f in FACTORIES)
UNDISCLOSED_MAJOR_COUNT = sum(len(f['undisclosed_major']) for f in FACTORIES)
BIZ_EXC_COUNT = sum(1 for f in FACTORIES if f['biz_exception'] != '无')
DISHONEST_COUNT = sum(1 for f in FACTORIES if f['dishonest'] != '无')
TOTAL_CAPACITY = sum(sum(f['capacity'].values()) for f in FACTORIES)
TOTAL_WATER_REQ = sum(f['water_required'] for f in FACTORIES)
TOTAL_QUOTA = sum(f['pe_quota'] for f in FACTORIES)

assert TOTAL == 11 and CERT_TOTAL == 33
assert BIZ_VALID == 11 and SC_VALID == 10 and PE_VALID == 11 and CERT_VALID == 32
assert BIZ_SCOPE_FULL == 10
assert SC_DECLARED_FULL == 10 and SC_VALID_SCOPE_FULL == 9
assert PE_MATCH_COUNT == 10
assert sorted((x[0], x[1]) for x in WARN_CERTS) == [('FAC-03', '排污许可证'), ('FAC-06', 'SC证')]
assert FAC_BY_ID['FAC-03']['pe_days'] == 103 and FAC_BY_ID['FAC-06']['sc_days'] == 111
assert EXPIRED_CERTS == 0 and AGE_OK_COUNT == 10 and REG_OK_COUNT == 11
assert [f['id'] for f in INSURED_DIFF_OVER] == ['FAC-04']
assert abs(FAC_BY_ID['FAC-04']['insured_diff_rate'] - 0.2436) < 0.001
assert UNDISCLOSED_MINOR_COUNT == 1 and UNDISCLOSED_MAJOR_COUNT == 0
assert BIZ_EXC_COUNT == 0 and DISHONEST_COUNT == 0
assert FAC_BY_ID['FAC-09']['water_required'] == 34000 and FAC_BY_ID['FAC-09']['pe_quota'] == 22000
assert FAC_BY_ID['FAC-09']['water_gap'] == 12000
assert TOTAL_CAPACITY == 70000 and TOTAL_WATER_REQ == 272000 and TOTAL_QUOTA == 353000
assert {x['code'] for x in RESULTS['FAC-05']['veto']} == {'V3'}
assert {x['code'] for x in RESULTS['FAC-07']['veto']} == {'V1'}
assert {x['code'] for x in RESULTS['FAC-08']['veto']} == {'V3'}
assert {x['code'] for x in RESULTS['FAC-09']['veto']} == {'V4'}
assert {x['code'] for x in RESULTS['FAC-10']['veto']} == {'V5'}

# ============ xlsx 写入助手 ============
def write_table(ws, title, headers, rows, widths):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(headers))
    for r, row in enumerate(rows, 3):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


def pct(a, b):
    return f'{a}/{b}={a/b*100:.1f}%'


def joined(xs):
    return '、'.join(xs) if xs else '无'

# ============ 附件01 核验项目背景与分级规则 ============
def build_a1():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '核验范围'
    rows = [
        ('项目名称', 'CB婴幼儿辅食产品线国内生产型工厂寻源项目SRC-2026-035资质核验'),
        ('核验对象', '11家候选生产型工厂：营业执照、食品生产许可证（SC证）、排污许可证三证核验'),
        ('供货品类', 'CB-GM01婴幼儿原味米粉、CB-GN02婴幼儿混合果泥、CB-BT03婴幼儿磨牙饼干'),
        ('品牌与组织', f'{BRAND}供应链中心寻源组；品类采购、质量、法务会签'),
        ('基准日', fmt(BASELINE)),
        ('报告提交期限', fmt(REPORT_DUE)),
        ('拟供货窗口', f'{fmt(SUPPLY_START)}~{fmt(SUPPLY_END)}'),
        ('补正期限', f'基准日后{CORRECTION_WORKDAYS}个工作日，即{fmt(CORRECTION_DEADLINE)}（周末不计，未遇法定节假日）'),
        ('输入边界', '只核验附件02~04所列证照、申报字段、官方查验和工商佐证记录；不得用供应商口头承诺替代证据'),
        ('输出要求', '输出通过/限期补正/否决分级、三证勾稽明细、经营范围命中明细、证照效期倒排、产能排污匹配、否决清单、补正清单与统计汇总'),
    ]
    write_table(ws, '附件01-1 核验项目背景与范围', ['项目', '内容'], rows, [18, 112])

    ws = wb.create_sheet('规则QZ-01-09')
    rows = [
        ('QZ-01', '核验范围与分母', '分母=11家候选工厂；每家核验3张证照（营业执照、SC证、排污许可证），证照分母=33。覆盖率、匹配率等统计须标明分母口径。', '全部工厂'),
        ('QZ-02', '三证官方真实性', '营业执照官方登记状态须为存续；SC证须在许可登记库查验为有效；排污许可证须官方有效。证号不存在、证载不一致、印章/二维码造假，触发V1一票否决。', '全部工厂'),
        ('QZ-03', '证照有效期', f'证照有效期至<基准日→V2否决；0<有效期至-基准日≤{WARN_DAYS}天且未过期→补正，须提交续证受理回执。', '全部证照'),
        ('QZ-04', '经营范围覆盖判定', '按附件01-3关键词命中矩阵逐品类判定：基础词「食品生产」必备，各申报品类命中任一组内备选项即覆盖（特殊膳食食品为谷类辅食/罐装辅食/婴幼儿饼干的上位备选项）。任一申报品类未命中仍供货→V3否决。', '全部工厂'),
        ('QZ-05', 'SC证载明细覆盖', 'SC证须官方有效且证载品种明细覆盖全部申报品类（米粉=婴幼儿谷类辅助食品、果泥=婴幼儿罐装辅助食品、磨牙饼干=婴幼儿饼干）。官方有效但明细未覆盖仍申报供货→V3否决。', '全部工厂'),
        ('QZ-06', '排污许可产能匹配', '所需排水量=Σ申报年产能×品类排水系数（米粉3.5、果泥5.0、磨牙饼干2.0吨废水/吨产品）。所需排水量>排污许可量→V4否决；匹配但余量<10%须在报告中披露。', '全部工厂'),
        ('QZ-07', '主体准入门槛', f'成立日期至基准日满{MIN_AGE_YEARS}年且注册资本≥{MIN_REG_CAPITAL:,}万元；任一不满足→V5否决。失信被执行、经营异常未移出、未披露重大行政处罚同触发V5。', '全部工厂'),
        ('QZ-08', '工商佐证交叉核对', f'申报参保人数 vs 工商公示参保差异率>20%（差异率=|申报−公示|÷申报值）→C-INFO补正；未披露一般行政处罚→C-INFO补正；未披露重大处罚→V5。', '全部工厂'),
        ('QZ-09', '分级规则', f'存在任一V1~V5→否决；无否决但存在任一补正触发→限期补正（期限{fmt(CORRECTION_DEADLINE)}）；无否决且无补正触发→通过。', '全部工厂'),
    ]
    write_table(ws, '附件01-2 三证核验规则（QZ-01~09，唯一判定依据）', ['规则编号', '规则主题', '权威口径', '适用范围'], rows, [10, 22, 104, 16])

    ws = wb.create_sheet('经营范围关键词矩阵')
    rows = [
        ('基础必备', '全部品类', '食品生产', '任一申报品类供货前，经营范围须先含「食品生产」；缺基础词直接V3'),
        ('米粉（谷类辅食）', 'CB-GM01', '婴幼儿谷类辅助食品；特殊膳食食品；婴幼儿配方食品', '命中组内任一关键词即判定该品类覆盖'),
        ('果泥（罐装辅食）', 'CB-GN02', '婴幼儿罐装辅助食品；特殊膳食食品；婴幼儿配方食品', '命中组内任一关键词即判定该品类覆盖'),
        ('磨牙饼干（婴幼儿饼干）', 'CB-BT03', '婴幼儿饼干；婴幼儿谷类辅助食品；特殊膳食食品；饼干', '命中组内任一关键词即判定该品类覆盖；普通「饼干」亦视为覆盖备选项'),
        ('语义命中口径', '—', '特殊膳食食品为谷类辅食/罐装辅食/婴幼儿饼干的上位类', '经营范围仅列「特殊膳食食品生产」时，三个品类组均判定命中，不判缺口'),
    ]
    write_table(ws, '附件01-3 营业执照经营范围关键词命中矩阵', ['品类组', '对应SKU', '组内备选项关键词', '判定口径'], rows, [24, 12, 60, 62])

    ws = wb.create_sheet('排水系数与门槛')
    rows = [
        ('米粉', '3.5', '婴幼儿谷类辅助食品', '磨粉、混合、干燥工段清洗水'),
        ('果泥', '5.0', '婴幼儿罐装辅助食品', '果蔬清洗、蒸煮、灌装工段排水量最高'),
        ('磨牙饼干', '2.0', '婴幼儿饼干', '烘焙工艺排水量最低'),
        ('主体门槛', f'注册资本≥{MIN_REG_CAPITAL:,}万元；成立满{MIN_AGE_YEARS}年', '—', '任一不满足→V5'),
        ('效期预警', f'证照距基准日≤{WARN_DAYS}天未过期→补正', '—', '已过期→V2'),
    ]
    write_table(ws, '附件01-4 品类排水系数与准入门槛', ['品类/主题', '系数/阈值', '对应SC品种明细', '说明'], rows, [18, 40, 26, 60])

    ws = wb.create_sheet('一票否决与补正')
    rows = [
        ('V1', '证照伪造或官方查验无效', '营业执照查无/吊销/注销；SC证查无/注销；排污证查无；印章或二维码造假', '任一发生即否决'),
        ('V2', '证照基准日已过期', '任一证照有效期至早于基准日', '任一发生即否决'),
        ('V3', '经营范围或证载明细未覆盖仍供货', '营业执照关键词组未命中申报品类，或SC证载品种明细未覆盖申报品类', '任一发生即否决'),
        ('V4', '产能-排污许可不匹配', '申报产能所需排水量>排污许可量', '任一发生即否决'),
        ('V5', '主体门槛或严重违规', f'成立<{MIN_AGE_YEARS}年、注册资本<{MIN_REG_CAPITAL:,}万元、失信被执行、经营异常未移出、未披露重大处罚', '任一发生即否决'),
        ('C-EXP', '证照临期补正', f'证照距基准日≤{WARN_DAYS}天且未过期', '限期补正；逾期降级否决'),
        ('C-INFO', '信息一致性补正', '参保差异率>20%或未披露一般行政处罚', '限期补正；逾期降级否决'),
    ]
    write_table(ws, '附件01-5 一票否决与补正触发清单', ['触发编号', '触发项', '判定口径', '处置'], rows, [10, 30, 84, 26])
    save_wb(wb, os.path.join(ATT, '附件01_核验项目背景与分级规则.xlsx'))

# ============ 附件02 候选工厂三证申报汇总 ============
def build_a2():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '营业执照申报'
    rows = []
    for f in FACTORIES:
        rows.append((f['id'], f['name'], f['credit_code'], f['est_date'], f['reg_capital'], f['biz_scope'], f['insured_declared']))
    write_table(ws, '附件02-1 候选工厂营业执照申报汇总',
                ['工厂编号', '工厂名称', '统一社会信用代码', '成立日期', '注册资本(万元)', '申报经营范围原文摘录', '申报参保人数(人)'],
                rows, [12, 26, 22, 14, 14, 66, 14])

    ws = wb.create_sheet('SC证申报')
    rows = []
    for f in FACTORIES:
        rows.append((f['id'], f['name'], f['sc_no'], f['sc_issue'], f['sc_expiry'], '、'.join(f['sc_items']), '杭州湾产业基地（申报地址与证载地址一致）' if f['id'] != 'FAC-07' else '申报地址与扫描件地址一致'))
    write_table(ws, '附件02-2 食品生产许可证（SC证）申报汇总',
                ['工厂编号', '工厂名称', 'SC证编号', '发证日期', '有效期至', '申报证载品种明细', '生产地址一致性说明'],
                rows, [12, 26, 20, 14, 14, 44, 42])

    ws = wb.create_sheet('排污证与产能申报')
    rows = []
    for f in FACTORIES:
        cap = '、'.join(f'{p}{q:,}吨/年' for p, q in f['capacity'].items())
        rows.append((f['id'], f['name'], f['credit_code'] + '001P', f['pe_class'], f['pe_expiry'], f['pe_quota'], cap))
    write_table(ws, '附件02-3 排污许可证与产能申报汇总',
                ['工厂编号', '工厂名称', '排污许可证编号', '管理类别', '有效期至', '许可排水量(吨/年)', '申报年产能'],
                rows, [12, 26, 26, 12, 14, 16, 52])

    ws = wb.create_sheet('申报供货品类')
    rows = []
    for f in FACTORIES:
        rows.append((f['id'], f['name'], '、'.join(f['products']), f['supply_role'], '候选（已完成品类匹配与产能初筛）'))
    write_table(ws, '附件02-4 申报供货品类与供货范围',
                ['工厂编号', '工厂名称', '申报供货品类', '申报供货范围', '寻源状态'],
                rows, [12, 26, 22, 52, 40])

    ws = wb.create_sheet('数据口径')
    rows = [
        ('统一社会信用代码/证照编号', '按供应商提交扫描件抄录；官方查验结果以附件04为准'),
        ('申报经营范围', '按营业执照原文摘录，未做命中结论；命中判定按附件01-3矩阵执行'),
        ('申报证载品种明细', '按SC证明细页逐项摘录，未做覆盖结论'),
        ('许可排水量', '排污许可证证载年度许可排水总量（吨/年）；COD/氨氮分项许可量本题不展开'),
        ('申报年产能', '按供应商产能申报表，单位吨/年；所需排水量按附件01-4系数重算，不得直接采信供应商自报排水量'),
        ('申报参保人数', '按供应商申报表；公示参保人数以附件04工商年报为准'),
    ]
    write_table(ws, '附件02-5 申报数据口径', ['字段/主题', '口径说明'], rows, [26, 108])
    save_wb(wb, os.path.join(ATT, '附件02_候选工厂三证申报汇总.xlsx'))

# ============ 附件03 经营范围与证载范围结构化 ============
def build_a3():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '经营范围结构化'
    rows = []
    for f in FACTORIES:
        tags = [kw for group in BIZ_KW_GROUPS.values() for kw in group if kw in f['biz_scope']]
        tags = sorted(set(tags)) + ([BIZ_BASE_KW] if f['biz_base_ok'] else [])
        rows.append((f['id'], '、'.join(f['products']), f['biz_scope'], '、'.join(sorted(set(tags), key=tags.index)) or '无命中'))
    write_table(ws, '附件03-1 营业执照经营范围结构化摘录',
                ['工厂编号', '申报供货品类', '经营范围原文摘录', '矩阵关键词命中标签（机器摘录）'],
                rows, [12, 20, 74, 52])

    ws = wb.create_sheet('SC品种明细结构化')
    rows = []
    for f in FACTORIES:
        required = '、'.join(sorted({SC_ITEM[p] for p in f['products']}))
        rows.append((f['id'], f['sc_no'], '、'.join(f['sc_items']), required, f['sc_note']))
    write_table(ws, '附件03-2 SC证载品种明细结构化摘录',
                ['工厂编号', 'SC证编号', '证载品种明细（申报摘录）', '申报品类所需明细', '备注'],
                rows, [12, 20, 46, 46, 50])

    ws = wb.create_sheet('命中要求对照')
    rows = []
    for f in FACTORIES:
        for p in f['products']:
            hit = f['biz_kw_hit'][p]
            rows.append((f['id'], p, '；'.join(BIZ_KW_GROUPS[p]), hit if hit else '未命中'))
    write_table(ws, '附件03-3 申报品类×关键词组命中对照（机器摘录）',
                ['工厂编号', '申报品类', '组内备选项', '命中关键词'],
                rows, [12, 14, 62, 30])

    ws = wb.create_sheet('口径说明')
    rows = [
        ('命中标签口径', '标签由寻源组按附件01-3矩阵做机器摘录，仅记录命中的关键词，未给出覆盖结论；覆盖判定须在作答时按矩阵规则完成'),
        ('特殊膳食食品上位类', '「特殊膳食食品」「婴幼儿配方食品」为谷类辅食/罐装辅食/婴幼儿饼干的组内备选项；命中上位词即覆盖下位品类'),
        ('SC明细映射', '米粉→婴幼儿谷类辅助食品；果泥→婴幼儿罐装辅助食品；磨牙饼干→婴幼儿饼干；明细须逐项覆盖，不以近似品类替代'),
        ('申报品类', '以附件02-4申报供货品类为准；供应商未申报的品类不做判定'),
    ]
    write_table(ws, '附件03-4 结构化摘录口径', ['主题', '口径说明'], rows, [22, 112])
    save_wb(wb, os.path.join(ATT, '附件03_经营范围与证载范围结构化.xlsx'))

# ============ 附件04 官方查验与工商风险佐证 ============
def build_a4():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '三证官方查验'
    rows = []
    for f in FACTORIES:
        rows.append((f['id'], '营业执照', f['credit_code'], f['biz_official'], '长期有效',
                     '登记状态与证载一致' if f['biz_official'] == '存续' else '登记异常'))
        rows.append((f['id'], 'SC证', f['sc_no'], f['sc_official'], f['sc_expiry'], f['sc_note']))
        rows.append((f['id'], '排污许可证', f['credit_code'] + '001P', f['pe_official'], f['pe_expiry'],
                     '登记状态有效' if f['pe_official'] == '有效' else '登记异常'))
    write_table(ws, '附件04-1 三证官方查验记录（查验日2025-12-12）',
                ['工厂编号', '证照类型', '证照编号', '官方登记状态', '官方有效期至', '查验备注'],
                rows, [12, 14, 26, 14, 14, 62])

    ws = wb.create_sheet('异常处罚失信')
    rows = []
    for f in FACTORIES:
        pen = '；'.join(f"{p['date']}{p['type']}{p['amount']}（{p['level']}，{'已披露' if p['disclosed'] else '未披露'}）" for p in f['penalties']) or '无'
        rows.append((f['id'], f['name'], f['biz_exception'], pen, f['dishonest'], '2025-12-12'))
    write_table(ws, '附件04-2 经营异常/行政处罚/失信佐证',
                ['工厂编号', '工厂名称', '经营异常名录', '行政处罚记录', '失信被执行人', '查询日期'],
                rows, [12, 26, 16, 72, 16, 14])

    ws = wb.create_sheet('参保佐证')
    rows = []
    for f in FACTORIES:
        rows.append((f['id'], f['name'], f['insured_declared'], f['insured_public'],
                     f"{f['insured_diff_rate']*100:.1f}%", '差异率=|申报−公示|÷申报值'))
    write_table(ws, '附件04-3 申报参保vs工商公示参保佐证',
                ['工厂编号', '工厂名称', '申报参保(人)', '工商公示参保(人)', '差异率', '差异率口径'],
                rows, [12, 26, 14, 16, 12, 40])

    ws = wb.create_sheet('查验口径')
    rows = [
        ('官方查验渠道', '营业执照=国家企业信用信息公示系统；SC证=市场监管部门食品生产许可登记库；排污证=全国排污许可证管理信息平台'),
        ('查验日期', '2025-12-12；基准日2025-12-15；证照状态以查验日记录为准'),
        ('经营异常名录', '「未移出」为存在经营异常记录且未完成移出；「无」为无记录或已移出'),
        ('处罚披露口径', '「未披露」=工商佐证存在处罚记录但供应商申报包未列示；一般处罚触发C-INFO，重大处罚触发V5'),
        ('参保差异率', '差异率=|申报参保−公示参保|÷申报参保；>20%触发C-INFO'),
    ]
    write_table(ws, '附件04-4 官方查验口径', ['主题', '口径说明'], rows, [22, 112])
    save_wb(wb, os.path.join(ATT, '附件04_官方查验与工商风险佐证.xlsx'))

# ============ 附件05 一票否决与补正处置要求 ============
def build_a5():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '处置规则'
    rows = [
        ('通过', '进入现场审计与报价阶段', '不设补正期限；证照仍按季度监控，临期预警自动纳入下轮核验'),
        ('限期补正', f'{fmt(CORRECTION_DEADLINE)}前提交补正证据', '补正期间不进入现场审计排期；逾期不补正或补正不合格→降级否决'),
        ('否决', '暂停准入并归档否决证据', '伪造证/官方查验无效线索移交法务；12个月内不得重新申报同一供货范围'),
    ]
    write_table(ws, '附件05-1 核验结论处置规则', ['结论', '业务处置', '准入联动'], rows, [14, 44, 90])

    ws = wb.create_sheet('补正材料要求')
    rows = [
        ('C-EXP', '证照临期', '续证/换证申请受理回执、评审排期、原证照扫描件', '受理回执须含证号与生产地址；仅承诺书不接受'),
        ('C-INFO', '信息一致性', '参保口径说明（含口径差异原因证明）、补缴/更正凭证、处罚事项书面说明与整改记录', '说明须加盖供应商公章；更正后差异率须≤20%'),
    ]
    write_table(ws, '附件05-2 限期补正材料要求', ['触发码', '触发类型', '必须提交材料', '验收口径'], rows, [14, 20, 72, 60])

    ws = wb.create_sheet('否决归因与联动')
    rows = [
        ('V1', '证照伪造/官方查验无效', '暂停准入；伪造线索移交法务并通报寻源黑名单；关联申报包全部作废'),
        ('V2', '证照过期', '暂停准入；新证办妥后可重新申报，但本轮不递补'),
        ('V3', '范围未覆盖仍供货', '暂停准入；供应商完成经营范围变更或SC增项后可申报下一轮'),
        ('V4', '产能-排污不匹配', '暂停准入；供应商完成排污许可变更扩量并提供受理回执后可申报下一轮'),
        ('V5', '主体门槛/严重违规', '本轮否决；成立年限等自然门槛达标后可重新申报'),
    ]
    write_table(ws, '附件05-3 否决归因与准入联动', ['否决编号', '否决项', '执行口径'], rows, [12, 30, 96])

    ws = wb.create_sheet('复核时序')
    rows = [
        ('T0', fmt(BASELINE), '完成三证官方查验、经营范围命中矩阵与产能排污匹配计算'),
        ('T+1工作日', '2025-12-16', '向限期补正工厂发出补正通知；向否决工厂发出否决告知'),
        ('T+5工作日', fmt(REPORT_DUE), '核验报告提交品类采购负责人；确认进入现场审计名单'),
        ('T+15工作日', fmt(CORRECTION_DEADLINE), '补正截止；逾期不补正或补正不合格→降级否决'),
        ('T+18工作日', '2026-01-08', '寻源组复核补正证据并更新候选名单版本'),
    ]
    write_table(ws, '附件05-4 补正复核时序', ['节点', '日期', '动作'], rows, [16, 16, 100])
    save_wb(wb, os.path.join(ATT, '附件05_一票否决与补正处置要求.xlsx'))

# ============ 交付物 ============
def issue_text(issues):
    return '；'.join(x['text'] for x in issues) if issues else '无'


def primary_basis(res):
    if res['veto']:
        return res['veto'][0]['text']
    if res['correction']:
        return res['correction'][0]['text']
    return '三证官方有效、经营范围与证载明细覆盖、产能排污匹配、主体门槛达标'


def build_deliverable():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '核验结论总表'
    rows = []
    for fid in sorted(RESULTS):
        res = RESULTS[fid]
        f = res['factory']
        action = {'通过': '进入现场审计与报价阶段',
                  '限期补正': f'{fmt(CORRECTION_DEADLINE)}前补正；逾期降级否决',
                  '否决': '暂停准入并归档否决证据'}[res['grade']]
        rows.append((fid, f['name'], f['supply_role'], res['grade'], len(res['veto']), len(res['correction']),
                     primary_basis(res), '、'.join(x['code'] for x in res['veto']) or '无',
                     '、'.join(x['code'] for x in res['correction']) or '无', action))
    write_table(ws, '核验结论总表｜11家工厂三级分级',
                ['工厂编号', '工厂名称', '供货范围', '核验结论', '否决项数', '补正项数', '首要判定依据', '否决码', '补正码', '处置动作'],
                rows, [12, 26, 40, 12, 10, 10, 76, 12, 14, 42])

    ws = wb.create_sheet('三证勾稽明细')
    rows = []
    for fid in sorted(RESULTS):
        res = RESULTS[fid]
        f = res['factory']
        biz_r = '存续' if f['biz_official'] == '存续' else f['biz_official']
        sc_r = '官方有效' if f['sc_official'] == '有效' and not f['sc_expired'] else f['sc_official']
        pe_r = '官方有效' if f['pe_official'] == '有效' and not f['pe_expired'] else f['pe_official']
        scope_r = '覆盖' if f['biz_scope_ok'] else '未覆盖：' + '、'.join(f['biz_missing_products'])
        sc_scope_r = '覆盖' if f['sc_scope_ok'] else '未覆盖：' + '、'.join(f['sc_missing_items'])
        if res['grade'] == '通过':
            cross = '三证勾稽一致'
        elif res['grade'] == '否决':
            cross = '三证勾稽触发否决'
        else:
            cross = '证照或佐证需补正'
        rows.append((fid, biz_r, f"SC剩{f['sc_days']}天/{sc_r}", f"排污剩{f['pe_days']}天/{pe_r}",
                     scope_r, sc_scope_r, '匹配' if f['pe_match'] else f"缺口{f['water_gap']:,}吨",
                     cross, issue_text(res['veto'] or res['correction'])))
    write_table(ws, '营业执照×SC证×排污证三证勾稽明细',
                ['工厂编号', '营业执照状态', 'SC证状态', '排污证状态', '经营范围判定', 'SC明细判定', '产能排污', '勾稽结论', '缺口/否决依据'],
                rows, [12, 14, 22, 24, 26, 32, 16, 20, 84])

    ws = wb.create_sheet('经营范围命中明细')
    rows = []
    for fid in sorted(RESULTS):
        f = FAC_BY_ID[fid]
        for p in f['products']:
            hit = f['biz_kw_hit'][p]
            rows.append((fid, p, '；'.join(BIZ_KW_GROUPS[p]), hit if hit else '未命中',
                         '覆盖' if hit else '缺口→V3' if f['biz_official'] == '存续' else '缺口'))
    write_table(ws, '申报品类×经营范围关键词命中明细',
                ['工厂编号', '申报品类', '组内备选项', '命中关键词', '覆盖判定'],
                rows, [12, 14, 62, 26, 16])

    ws = wb.create_sheet('证照效期倒排')
    rows = []
    for fid in sorted(RESULTS):
        f = FAC_BY_ID[fid]
        for cert, no, expiry, days, status_flag in (
                ('营业执照', f['credit_code'], '长期有效', None, '存续' if f['biz_official'] == '存续' else f['biz_official']),
                ('SC证', f['sc_no'], f['sc_expiry'], f['sc_days'],
                 '已过期' if f['sc_expired'] else ('临期预警' if f['sc_warning'] else ('官方查验无效' if f['sc_official'] != '有效' else '有效'))),
                ('排污许可证', f['credit_code'] + '001P', f['pe_expiry'], f['pe_days'],
                 '已过期' if f['pe_expired'] else ('临期预警' if f['pe_warning'] else '有效'))):
            rows.append((fid, cert, no, expiry, days if days is not None else '—', status_flag))
    rows.sort(key=lambda x: (x[0], x[1]))
    write_table(ws, '证照效期倒排（预警阈值≤120天）',
                ['工厂编号', '证照类型', '证照编号', '有效期至', '距基准日天数', '效期状态'],
                rows, [12, 14, 26, 14, 14, 16])

    ws = wb.create_sheet('产能排污匹配')
    rows = []
    for fid in sorted(RESULTS):
        f = FAC_BY_ID[fid]
        cap = '、'.join(f'{p}{q:,}吨' for p, q in f['capacity'].items())
        ratio = f"{f['water_required']/f['pe_quota']*100:.1f}%"
        rows.append((fid, cap, sum(f['capacity'].values()), f['water_required'], f['pe_quota'],
                     f['water_gap'] if f['water_gap'] > 0 else '—', ratio,
                     '匹配' if f['pe_match'] else '不匹配→V4'))
    write_table(ws, '申报产能×排污许可匹配（所需排水量=Σ产能×品类系数）',
                ['工厂编号', '申报年产能', '产能合计(吨/年)', '所需排水量(吨/年)', '许可排水量(吨/年)', '缺口(吨/年)', '需水量/许可量', '匹配判定'],
                rows, [12, 52, 14, 16, 16, 12, 14, 14])

    ws = wb.create_sheet('一票否决清单')
    rows = []
    for fid in VETO_IDS:
        res = RESULTS[fid]
        for v in res['veto']:
            rows.append((fid, res['factory']['name'], v['code'], v['text'], '暂停准入并归档否决证据'))
    write_table(ws, '一票否决清单',
                ['工厂编号', '工厂名称', '否决编号', '否决依据', '处置'],
                rows, [12, 26, 10, 96, 40])

    ws = wb.create_sheet('限期补正清单')
    rows = []
    for fid in CORR_IDS:
        res = RESULTS[fid]
        for c in res['correction']:
            rows.append((fid, res['factory']['name'], c['code'], c['text'], fmt(CORRECTION_DEADLINE), '逾期不补正或补正不合格→否决'))
    write_table(ws, '限期补正清单',
                ['工厂编号', '工厂名称', '补正码', '补正要求', '截止日期', '逾期处理'],
                rows, [12, 26, 14, 96, 14, 40])

    ws = wb.create_sheet('统计汇总')
    rows = [
        ('工厂分级', '通过', len(PASS_IDS), joined(PASS_IDS)),
        ('工厂分级', '限期补正', len(CORR_IDS), joined(CORR_IDS)),
        ('工厂分级', '否决', len(VETO_IDS), joined(VETO_IDS)),
        ('三证官方有效', '营业执照存续', BIZ_VALID, pct(BIZ_VALID, TOTAL)),
        ('三证官方有效', 'SC证有效', SC_VALID, pct(SC_VALID, TOTAL) + '；FAC-07查无证号'),
        ('三证官方有效', '排污证有效', PE_VALID, pct(PE_VALID, TOTAL)),
        ('三证官方有效', '合计', CERT_VALID, pct(CERT_VALID, CERT_TOTAL)),
        ('经营范围命中', '全品类覆盖', BIZ_SCOPE_FULL, pct(BIZ_SCOPE_FULL, TOTAL) + '；FAC-05缺罐装辅食组'),
        ('SC明细覆盖', '申报文本口径', SC_DECLARED_FULL, pct(SC_DECLARED_FULL, TOTAL)),
        ('SC明细覆盖', '官方有效且明细覆盖', SC_VALID_SCOPE_FULL, pct(SC_VALID_SCOPE_FULL, TOTAL) + '；剔除FAC-07与FAC-08'),
        ('产能排污', '匹配工厂', PE_MATCH_COUNT, pct(PE_MATCH_COUNT, TOTAL) + '；FAC-09缺口12,000吨'),
        ('产能排污', '申报产能合计', TOTAL_CAPACITY, f'{TOTAL_CAPACITY:,}吨/年'),
        ('产能排污', '所需排水量合计', TOTAL_WATER_REQ, f'{TOTAL_WATER_REQ:,}吨/年；许可量合计{TOTAL_QUOTA:,}吨/年'),
        ('证照效期', '基准日已过期', EXPIRED_CERTS, '0张'),
        ('证照效期', '临期预警', len(WARN_CERTS), '；'.join(f'{a}{b}剩{c}天' for a, b, c in sorted(WARN_CERTS))),
        ('主体门槛', '成立年限达标', AGE_OK_COUNT, pct(AGE_OK_COUNT, TOTAL) + '；FAC-10约1.5年'),
        ('主体门槛', '注册资本达标', REG_OK_COUNT, pct(REG_OK_COUNT, TOTAL)),
        ('佐证核对', '参保差异超标', len(INSURED_DIFF_OVER), f"FAC-04差异{FAC_BY_ID['FAC-04']['insured_diff_rate']*100:.1f}%"),
        ('佐证核对', '未披露一般处罚', UNDISCLOSED_MINOR_COUNT, 'FAC-04环保罚款2万元'),
        ('佐证核对', '未披露重大处罚/失信/异常未移出', UNDISCLOSED_MAJOR_COUNT + DISHONEST_COUNT + BIZ_EXC_COUNT, '0家'),
    ]
    write_table(ws, '核验统计汇总', ['主题', '指标', '数值', '口径/名单'], rows, [18, 30, 12, 86])

    ws = wb.create_sheet('口径说明')
    rows = [
        ('基准日', fmt(BASELINE)),
        ('拟供货窗口', f'{fmt(SUPPLY_START)}~{fmt(SUPPLY_END)}'),
        ('经营范围命中', '基础词「食品生产」必备；各品类命中组内任一备选项即覆盖；特殊膳食食品为上位备选项'),
        ('SC明细覆盖', '申报文本口径=证载明细摘录覆盖；有效覆盖口径=官方有效且明细覆盖；两口径不得混用'),
        ('产能排污匹配', '所需排水量=Σ申报年产能×品类排水系数（米粉3.5/果泥5.0/饼干2.0）；>许可量→V4'),
        ('证照效期', f'有效期至-基准日≤{WARN_DAYS}天且未过期→补正；<基准日→V2否决'),
        ('主体门槛', f'成立满{MIN_AGE_YEARS}年且注册资本≥{MIN_REG_CAPITAL:,}万元；失信/异常未移出/未披露重大处罚同触发V5'),
        ('参保差异率', '差异率=|申报−公示|÷申报值；>20%→C-INFO'),
        ('补正期限', f'{CORRECTION_WORKDAYS}个工作日至{fmt(CORRECTION_DEADLINE)}；逾期或补正不合格降级否决'),
    ]
    write_table(ws, '口径说明', ['项目', '口径声明'], rows, [20, 112])
    save_wb(wb, os.path.join(DEL, '婴幼儿辅食工厂三证核验报告.xlsx'))


build_a1()
build_a2()
build_a3()
build_a4()
build_a5()
build_deliverable()

# ============ stats.json：全部关键数字留证 ============
stats = {
    'meta': {
        'tid': '7709037442859110207',
        'brand': BRAND,
        'baseline_date': fmt(BASELINE),
        'report_due': fmt(REPORT_DUE),
        'supply_window': f'{fmt(SUPPLY_START)}~{fmt(SUPPLY_END)}',
        'correction_deadline': fmt(CORRECTION_DEADLINE),
        'warn_days': WARN_DAYS,
        'min_reg_capital': MIN_REG_CAPITAL,
        'min_age_years': MIN_AGE_YEARS,
        'insured_diff_limit': INSURED_DIFF_LIMIT,
        'water_coeff': WATER_COEFF,
    },
    'factories': {
        'total': TOTAL,
        'pass': PASS_IDS,
        'correction': CORR_IDS,
        'veto': VETO_IDS,
        'counts': {'pass': len(PASS_IDS), 'correction': len(CORR_IDS), 'veto': len(VETO_IDS)},
    },
    'certs': {
        'total': CERT_TOTAL,
        'biz_valid': BIZ_VALID,
        'sc_valid': SC_VALID,
        'pe_valid': PE_VALID,
        'official_valid_total': CERT_VALID,
        'expired': EXPIRED_CERTS,
        'warning': [{'factory': a, 'cert': b, 'days': c} for a, b, c in sorted(WARN_CERTS)],
        'forged_or_invalid': {'FAC-07': 'SC证查无证号'},
    },
    'scope': {
        'biz_scope_full': BIZ_SCOPE_FULL,
        'biz_scope_gap': {'FAC-05': FAC_BY_ID['FAC-05']['biz_missing_products']},
        'semantic_hit_cases': {'FAC-02': '特殊膳食食品覆盖米粉/磨牙饼干', 'FAC-11': '特殊膳食食品+饼干覆盖全品类'},
        'sc_declared_full': SC_DECLARED_FULL,
        'sc_valid_scope_full': SC_VALID_SCOPE_FULL,
        'sc_scope_gap': {'FAC-08': FAC_BY_ID['FAC-08']['sc_missing_items']},
    },
    'capacity_pollution': {
        'match_count': PE_MATCH_COUNT,
        'total_capacity': TOTAL_CAPACITY,
        'total_water_required': TOTAL_WATER_REQ,
        'total_quota': TOTAL_QUOTA,
        'mismatch': {'FAC-09': {'required': 34000, 'quota': 22000, 'gap': 12000, 'ratio_pct': 154.5}},
    },
    'threshold': {
        'age_ok': AGE_OK_COUNT,
        'reg_ok': REG_OK_COUNT,
        'fac10_age_years': round(FAC_BY_ID['FAC-10']['age_years'], 2),
    },
    'evidence': {
        'insured_diff_over': [{'factory': f['id'], 'declared': f['insured_declared'], 'public': f['insured_public'],
                               'diff_rate_pct': round(f['insured_diff_rate'] * 100, 1)} for f in INSURED_DIFF_OVER],
        'undisclosed_minor': UNDISCLOSED_MINOR_COUNT,
        'undisclosed_major': UNDISCLOSED_MAJOR_COUNT,
        'biz_exception': BIZ_EXC_COUNT,
        'dishonest': DISHONEST_COUNT,
    },
    'correction_items': {fid: [x['code'] for x in RESULTS[fid]['correction']] for fid in CORR_IDS},
    'veto_items': {fid: [x['code'] for x in RESULTS[fid]['veto']] for fid in VETO_IDS},
}
with open(os.path.join(HERE, 'stats.json'), 'w', encoding='utf-8') as fp:
    json.dump(stats, fp, ensure_ascii=False, indent=2)
print('write stats.json', os.path.getsize(os.path.join(HERE, 'stats.json')))
print('grades:', len(PASS_IDS), len(CORR_IDS), len(VETO_IDS), PASS_IDS, CORR_IDS, VETO_IDS)
print('certs:', CERT_VALID, '/', CERT_TOTAL, 'warn:', WARN_CERTS)
print('scope:', BIZ_SCOPE_FULL, SC_DECLARED_FULL, SC_VALID_SCOPE_FULL, 'pe:', PE_MATCH_COUNT,
      'cap:', TOTAL_CAPACITY, TOTAL_WATER_REQ, TOTAL_QUOTA)
