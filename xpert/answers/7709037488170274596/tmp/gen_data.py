#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037488170274596 评估供应商财务风险（P2 meta_hit=false）
# 场景：棉朵BloomBaby 2026年度供应商准入财务风险评估：三表勾稽+五项财务比率+外部名单交叉+分级供货限额推导。
# 关键数字均由本脚本从同一批输入机械重算并断言，禁止手算写死。
import json
import os
import sys
from collections import OrderedDict, Counter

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
BASE_DATE = '2025-11-01'
SNAPSHOT_DATE = '2025-10-31'
DATA_PERIOD = 'TTM 2024-10-01~2025-09-30'
UNIT = '万元'
REPORT_NAME = '供应商财务风险评估与供货限额方案'


def q2(x):
    return round(float(x) + 1e-9, 2)


def q4(x):
    return round(float(x) + 1e-9, 4)


def fmt_num(x, nd=2):
    return f'{x:,.{nd}f}'


def fmt_pct(x, nd=1):
    return f'{x * 100:.{nd}f}%'


# ============ 输入一：供应商准入批次与采购需求 ============
# annual_plan 单位为万元/年；monthly_base 机械计算=annual_plan/12。
SUPPLIERS = OrderedDict([
    ('S01', {'name': '杭州贝柔芯体科技有限公司', 'short': '贝柔芯体', 'category': '纸尿裤SAP芯体', 'annual_plan': 1200.0, 'criticality': '核心', 'requested_term': '验收后Net60', 'role': 'NB-DB01纸尿裤芯体主供'}),
    ('S02', {'name': '宁波安哺乳业有限公司', 'short': '安哺乳业', 'category': '奶粉基粉', 'annual_plan': 960.0, 'criticality': '核心', 'requested_term': '验收后Net45', 'role': '奶粉基粉年度框架'}),
    ('S03', {'name': '佛山童安五金制品有限公司', 'short': '童安五金', 'category': '婴儿车五金件', 'annual_plan': 720.0, 'criticality': '重要', 'requested_term': '验收后Net45', 'role': 'BB-1000车架五金'}),
    ('S04', {'name': '义乌棉柔纺织有限公司', 'short': '棉柔纺织', 'category': '婴童纺织面料', 'annual_plan': 600.0, 'criticality': '重要', 'requested_term': '验收后Net30', 'role': '床品与隔尿垫面料'}),
    ('S05', {'name': '深圳贝护洗护科技有限公司', 'short': '贝护洗护', 'category': '婴儿洗护液', 'annual_plan': 480.0, 'criticality': '一般', 'requested_term': '30%预付+Net45', 'role': 'BS-300洗护液备选'}),
    ('S06', {'name': '苏州启智玩具制造有限公司', 'short': '启智玩具', 'category': '早教玩具', 'annual_plan': 420.0, 'criticality': '一般', 'requested_term': '20%预付+Net30', 'role': 'TK-100积木扩品'}),
    ('S07', {'name': '广州禾苗辅食科技有限公司', 'short': '禾苗辅食', 'category': '婴幼儿辅食', 'annual_plan': 840.0, 'criticality': '核心', 'requested_term': '验收后Net45', 'role': '辅食米粉与果泥'}),
    ('S08', {'name': '南通安途出行装备有限公司', 'short': '安途出行', 'category': '安全座椅注塑件', 'annual_plan': 1080.0, 'criticality': '核心', 'requested_term': '验收后Net60', 'role': 'CS-200座椅结构件'}),
    ('S09', {'name': '泉州童乐服饰有限公司', 'short': '童乐服饰', 'category': '婴童服饰', 'annual_plan': 360.0, 'criticality': '一般', 'requested_term': '30%预付+Net30', 'role': '内衣与睡袋补位'}),
    ('S10', {'name': '湖州贝安包装有限公司', 'short': '贝安包装', 'category': '食品级包装', 'annual_plan': 540.0, 'criticality': '重要', 'requested_term': '验收后Net30', 'role': '奶粉与辅食包材'}),
])

# ============ 输入二：TTM财务报表设计参数 ============
# 报表单位万元。cr/qr/dr/ar_t/icr 为目标比率；脚本先从输入生成三表，再从生成后的报表重算比率。
# gross_margin 为毛利率；tax 为所得税费用；cashr 为经营现金流/净利润目标；cfo 可显式覆盖。
FIN_INPUT = {
    'S01': dict(revenue=18000.0, gross_margin=0.30, interest=120.0, icr=10.0, tax=220.0, cashr=1.2, da=420.0,
                ar_t=9.0, ar_end=2100.0, cl=2000.0, cr=2.10, qr=1.40, dr=0.38, cash_end=600.0, nca=3000.0,
                begin_cash=450.0, cfi=-500.0, paid_in=1800.0, other_equity=200.0),
    'S02': dict(revenue=12000.0, gross_margin=0.28, interest=100.0, icr=8.0, tax=140.0, cashr=1.0, da=300.0,
                ar_t=8.0, ar_end=1550.0, cl=1800.0, cr=1.80, qr=1.20, dr=0.45, cash_end=500.0, nca=2200.0,
                begin_cash=420.0, cfi=-320.0, paid_in=1500.0, other_equity=100.0),
    'S03': dict(revenue=8500.0, gross_margin=0.27, interest=80.0, icr=8.5, tax=120.0, cashr=0.9, da=255.0,
                ar_t=8.5, ar_end=1020.0, cl=1500.0, cr=1.85, qr=1.19, dr=0.42, cash_end=450.0, nca=1900.0,
                begin_cash=400.0, cfi=-280.0, paid_in=1300.0, other_equity=100.0),
    'S04': dict(revenue=7200.0, gross_margin=0.26, interest=100.0, icr=7.5, tax=130.0, cashr=1.05, da=260.0,
                ar_t=8.0, ar_end=920.0, cl=1300.0, cr=1.82, qr=1.22, dr=0.451, cash_end=400.0, nca=1600.0,
                begin_cash=360.0, cfi=-240.0, paid_in=1100.0, other_equity=50.0),
    'S05': dict(revenue=7600.0, gross_margin=0.22, interest=180.0, icr=1.8, tax=24.0, cashr=0.4, da=220.0,
                ar_t=3.8, ar_end=1500.0, cl=3000.0, cr=0.95, qr=0.68, dr=0.78, cash_end=500.0, nca=1500.0,
                begin_cash=450.0, cfi=-180.0, paid_in=1000.0, other_equity=0.0),
    'S06': dict(revenue=5500.0, gross_margin=0.20, interest=220.0, icr=0.8, tax=0.0, cashr=None, cfo=-120.0, da=160.0,
                ar_t=5.5, ar_end=1040.0, cl=1800.0, cr=1.05, qr=0.75, dr=0.82, cash_end=220.0, nca=1300.0,
                begin_cash=300.0, cfi=-150.0, paid_in=900.0, other_equity=0.0),
    'S07': dict(revenue=7500.0, gross_margin=0.25, interest=110.0, icr=6.5, tax=121.0, cashr=0.8, da=240.0,
                ar_t=7.5, ar_end=1040.0, cl=1600.0, cr=1.55, qr=1.05, dr=0.58, cash_end=420.0, nca=1700.0,
                begin_cash=380.0, cfi=-260.0, paid_in=1200.0, other_equity=50.0),
    'S08': dict(revenue=13500.0, gross_margin=0.29, interest=90.0, icr=9.0, tax=144.0, cashr=1.2, da=320.0,
                ar_t=9.0, ar_end=1560.0, cl=1800.0, cr=2.00, qr=1.35, dr=0.40, cash_end=620.0, nca=2500.0,
                begin_cash=500.0, cfi=-420.0, paid_in=1600.0, other_equity=150.0),
    'S09': dict(revenue=6400.0, gross_margin=0.27, interest=80.0, icr=8.0, tax=112.0, cashr=1.2, da=210.0,
                ar_t=8.0, ar_end=830.0, cl=1200.0, cr=1.90, qr=1.30, dr=0.42, cash_end=360.0, nca=1450.0,
                begin_cash=300.0, cfi=-200.0, paid_in=1000.0, other_equity=50.0),
    'S10': dict(revenue=9600.0, gross_margin=0.28, interest=100.0, icr=8.0, tax=140.0, cashr=1.0, da=288.0,
                ar_t=8.0, ar_end=1240.0, cl=1500.0, cr=1.80, qr=1.20, dr=0.45, cash_end=500.0, nca=2000.0,
                begin_cash=430.0, cfi=-300.0, paid_in=1400.0, other_equity=100.0),
}

# ============ 输入三：外部名单快照 ============
# in_force=True 才构成名单命中；历史已移出/已履行只形成观察标记。
EXTERNAL = {
    'S01': {'legal_rep': '陈某岚', 'controller': '陈某岚', 'dishonest_status': '无记录', 'abnormal_status': '无记录', 'pledge_ratio': 0.0, 'pledge_status': '无出质', 'note': '无外部风险记录'},
    'S02': {'legal_rep': '周某瑾', 'controller': '周某瑾', 'dishonest_status': '无记录', 'abnormal_status': '无记录', 'pledge_ratio': 0.0, 'pledge_status': '无出质', 'note': '无外部风险记录'},
    'S03': {'legal_rep': '梁某锋', 'controller': '梁某锋', 'dishonest_status': '无记录', 'abnormal_status': '无记录', 'pledge_ratio': 0.18, 'pledge_status': '出质18%（<20%观察线）', 'note': '低比例出质，仅留痕'},
    'S04': {'legal_rep': '王某珊', 'controller': '王某珊', 'dishonest_status': '无记录', 'abnormal_status': '无记录', 'pledge_ratio': 0.0, 'pledge_status': '无出质', 'note': '无外部风险记录'},
    'S05': {'legal_rep': '刘某航', 'controller': '刘某航', 'dishonest_status': '无记录', 'abnormal_status': '无记录', 'pledge_ratio': 0.0, 'pledge_status': '无出质', 'note': '外部名单无命中，风险来自财务比率'},
    'S06': {'legal_rep': '沈某琴', 'controller': '沈某琴', 'dishonest_status': '无记录', 'abnormal_status': '无记录', 'pledge_ratio': 0.0, 'pledge_status': '无出质', 'note': '外部名单无命中，财务红线构成禁入'},
    'S07': {'legal_rep': '黄某栩', 'controller': '黄某栩', 'dishonest_status': '无记录', 'abnormal_status': '在列：未按期公示2024年度报告（2025-08-18列入）', 'pledge_ratio': 0.0, 'pledge_status': '无出质', 'note': '经营异常在列，命中即升一级'},
    'S08': {'legal_rep': '赵某铮', 'controller': '南通安途控股集团有限公司', 'dishonest_status': '无记录', 'abnormal_status': '无记录', 'pledge_ratio': 0.62, 'pledge_status': '控股方出质620/1,000=62%（2025-09-12登记）', 'note': '股权出质比例≥50%，命中即升一级'},
    'S09': {'legal_rep': '林某灿', 'controller': '林某灿', 'dishonest_status': '主体在执：买卖合同纠纷128万元未履行（2025-05-22立案）', 'abnormal_status': '无记录', 'pledge_ratio': 0.0, 'pledge_status': '无出质', 'note': '失信被执行人在执，一票否决'},
    'S10': {'legal_rep': '徐某宁', 'controller': '徐某宁', 'dishonest_status': '无记录', 'abnormal_status': '历史在列已移出（2024-12-10列入，2025-03-18移出）', 'pledge_ratio': 0.30, 'pledge_status': '出质300/1,000=30%（在押）', 'note': '历史异常+30%出质，观察不升级'},
}

# 风险等级顺序与供货政策。
GRADE_ORDER = {'低': 0, '中': 1, '高': 2, '禁入': 3}
ORDER_GRADE = {v: k for k, v in GRADE_ORDER.items()}
SUPPLY_POLICY = OrderedDict([
    ('低', {'cap_ratio': 1.2, 'payment': '验收后Net45', 'prepay': '预付≤20%', 'review': '年度复评', 'execution': '可签年度框架；按月滚动下单'}),
    ('中', {'cap_ratio': 0.8, 'payment': '验收后Net30', 'prepay': '预付≤10%', 'review': '半年复评', 'execution': '限额供货；月度订单须财务复核'}),
    ('高', {'cap_ratio': 0.4, 'payment': '验收后Net15', 'prepay': '预付0%', 'review': '月度复评', 'execution': '压缩敞口；同步启用备份供应商'}),
    ('禁入', {'cap_ratio': 0.0, 'payment': '不准入/不付款', 'prepay': '预付0%', 'review': '终止准入', 'execution': '不签框架、不下订单、不支付预付款'}),
])


def build_financials():
    out = OrderedDict()
    for sid, p in FIN_INPUT.items():
        d = OrderedDict()
        # 利润表：收入→毛利→EBIT→税前→净利润。
        d['revenue'] = q2(p['revenue'])
        d['gross_profit'] = q2(d['revenue'] * p['gross_margin'])
        d['cogs'] = q2(d['revenue'] - d['gross_profit'])
        d['ebit'] = q2(p['interest'] * p['icr'])
        d['opex'] = q2(d['gross_profit'] - d['ebit'])
        d['interest'] = q2(p['interest'])
        d['pretax_profit'] = q2(d['ebit'] - d['interest'])
        d['tax'] = q2(p['tax'])
        d['net_profit'] = q2(d['pretax_profit'] - d['tax'])

        # 现金流量表：净利润→经营现金流；经营+投资+筹资=现金净变动；期末现金落入资产负债表。
        d['cfo'] = q2(p['cfo'] if p.get('cfo') is not None else d['net_profit'] * p['cashr'])
        d['da'] = q2(p['da'])
        d['other_operating_adj'] = 0.0
        d['wc_effect'] = q2(d['cfo'] - d['net_profit'] - d['da'] - d['other_operating_adj'])
        d['cfi'] = q2(p['cfi'])
        d['begin_cash'] = q2(p['begin_cash'])
        d['cash_end'] = q2(p['cash_end'])
        d['cff'] = q2(d['cash_end'] - d['begin_cash'] - d['cfo'] - d['cfi'])
        d['net_cash_change'] = q2(d['cfo'] + d['cfi'] + d['cff'])
        d['ending_cash_cf'] = q2(d['begin_cash'] + d['net_cash_change'])

        # 应收账款与资产负债表。先按目标比率生成科目，再用生成后的科目重算比率。
        avg_ar = d['revenue'] / p['ar_t']
        d['ar_begin'] = q2(2 * avg_ar - p['ar_end'])
        d['ar_end'] = q2(p['ar_end'])
        cl_target = q2(p['cl'])
        d['ap'] = q2(cl_target * 0.50)
        d['short_borrow'] = q2(cl_target * 0.35)
        d['other_current_liab'] = q2(cl_target - d['ap'] - d['short_borrow'])
        d['current_liab'] = q2(d['ap'] + d['short_borrow'] + d['other_current_liab'])
        d['current_assets'] = q2(p['cr'] * d['current_liab'])
        d['inventory'] = q2(d['current_assets'] - p['qr'] * d['current_liab'])
        d['other_current_assets'] = q2(d['current_assets'] - d['cash_end'] - d['ar_end'] - d['inventory'])
        d['fixed_assets'] = q2(p['nca'] * 0.70)
        d['other_noncurrent_assets'] = q2(p['nca'] - d['fixed_assets'])
        d['total_assets'] = q2(d['current_assets'] + d['fixed_assets'] + d['other_noncurrent_assets'])
        target_liab = q2(p['dr'] * d['total_assets'])
        noncurrent_liab_total = q2(target_liab - d['current_liab'])
        d['long_borrow'] = q2(noncurrent_liab_total * 0.80)
        d['other_noncurrent_liab'] = q2(noncurrent_liab_total - d['long_borrow'])
        d['total_liab'] = q2(d['current_liab'] + d['long_borrow'] + d['other_noncurrent_liab'])
        d['paid_in'] = q2(p['paid_in'])
        d['other_equity'] = q2(p['other_equity'])
        d['equity'] = q2(d['total_assets'] - d['total_liab'])
        d['retained_earnings'] = q2(d['equity'] - d['paid_in'] - d['other_equity'])

        # 报表勾稽差异。
        d['bs_diff'] = q2(d['total_assets'] - d['total_liab'] - d['equity'])
        d['is_diff'] = q2(d['gross_profit'] - d['opex'] - d['interest'] - d['tax'] - d['net_profit'])
        d['cfo_diff'] = q2(d['net_profit'] + d['da'] + d['wc_effect'] + d['other_operating_adj'] - d['cfo'])
        d['cash_diff'] = q2(d['ending_cash_cf'] - d['cash_end'])

        # 财务比率：全部由生成后的报表科目重算。
        d['current_ratio'] = d['current_assets'] / d['current_liab']
        d['quick_ratio'] = (d['current_assets'] - d['inventory']) / d['current_liab']
        d['debt_ratio'] = d['total_liab'] / d['total_assets']
        d['ar_turnover'] = d['revenue'] / ((d['ar_begin'] + d['ar_end']) / 2)
        d['interest_coverage'] = d['ebit'] / d['interest']
        d['cfo_np_ratio'] = (d['cfo'] / d['net_profit']) if d['net_profit'] > 0 else None

        # 财务初评：禁入红线 > 高压线 > 低风险全绿 > 其他为中。
        green = {
            'current': d['current_ratio'] >= 1.8,
            'quick': d['quick_ratio'] >= 1.2,
            'debt': d['debt_ratio'] <= 0.45,
            'ar': d['ar_turnover'] >= 8.0,
            'interest': d['interest_coverage'] >= 8.0,
            'cash': d['cfo_np_ratio'] is not None and d['cfo_np_ratio'] >= 1.0,
        }
        red = {
            'current': d['current_ratio'] < 1.0,
            'quick': d['quick_ratio'] < 0.7,
            'debt': d['debt_ratio'] > 0.75,
            'ar': d['ar_turnover'] < 4.0,
            'interest': d['interest_coverage'] < 2.0,
            'cash': d['cfo_np_ratio'] is not None and d['cfo_np_ratio'] < 0.5,
        }
        prohibited_reasons = []
        if d['net_profit'] < 0:
            prohibited_reasons.append('净利润<0')
        if d['cfo'] < 0:
            prohibited_reasons.append('经营现金流<0')
        if d['interest_coverage'] < 1.0:
            prohibited_reasons.append('利息保障倍数<1.0')
        if d['debt_ratio'] >= 0.85:
            prohibited_reasons.append('资产负债率≥85%')
        if prohibited_reasons:
            financial_grade = '禁入'
        elif any(red.values()):
            financial_grade = '高'
        elif all(green.values()):
            financial_grade = '低'
        else:
            financial_grade = '中'
        d['green_flags'] = green
        d['red_flags'] = red
        d['prohibited_reasons'] = prohibited_reasons
        d['financial_grade'] = financial_grade
        out[sid] = d
    return out


FIN = build_financials()


def apply_external_and_policy():
    rows = OrderedDict()
    for sid, info in SUPPLIERS.items():
        fin = FIN[sid]
        ext = EXTERNAL[sid]
        financial_grade = fin['financial_grade']
        hits = []
        observations = []
        direct_prohibited = False

        if '在执' in ext['dishonest_status']:
            direct_prohibited = True
            hits.append('失信被执行人在执→禁入')
        if ext['abnormal_status'].startswith('在列'):
            hits.append('经营异常在列→升一级')
        if ext['pledge_ratio'] >= 0.50:
            hits.append(f"股权出质{fmt_pct(ext['pledge_ratio'], 0)}→升一级")
        if '已移出' in ext['abnormal_status'] or '已履行' in ext['dishonest_status']:
            observations.append('历史名单已闭环，观察不升级')
        if 0.20 <= ext['pledge_ratio'] < 0.50:
            observations.append(f"股权出质{fmt_pct(ext['pledge_ratio'], 0)}处20%（含）~50%（不含）观察带")
        elif 0 < ext['pledge_ratio'] < 0.20:
            observations.append(f"股权出质{fmt_pct(ext['pledge_ratio'], 0)}低于20%观察线，仅留痕")

        if direct_prohibited:
            final_grade = '禁入'
            chain = f"财务初评{financial_grade}→失信在执一票否决→禁入"
        else:
            upgrade_count = sum(1 for h in hits if '升一级' in h)
            final_grade = ORDER_GRADE[min(3, GRADE_ORDER[financial_grade] + upgrade_count)]
            if upgrade_count:
                chain = f"财务初评{financial_grade}+" + '+'.join(h.split('→')[0] for h in hits) + f"→{final_grade}"
            else:
                chain = f"财务初评{financial_grade}，无在执/在列/高出质命中→维持{final_grade}"

        monthly_base = q2(info['annual_plan'] / 12)
        policy = SUPPLY_POLICY[final_grade]
        fin_policy = SUPPLY_POLICY[financial_grade]
        initial_cap = q2(monthly_base * fin_policy['cap_ratio'])
        final_cap = q2(monthly_base * policy['cap_ratio'])
        row = OrderedDict([
            ('sid', sid), ('name', info['name']), ('short', info['short']), ('category', info['category']),
            ('annual_plan', q2(info['annual_plan'])), ('monthly_base', monthly_base),
            ('criticality', info['criticality']), ('requested_term', info['requested_term']), ('role', info['role']),
            ('financial_grade', financial_grade), ('external_hits', hits), ('observations', observations),
            ('adjust_chain', chain), ('final_grade', final_grade),
            ('initial_cap', initial_cap), ('cap_ratio', policy['cap_ratio']), ('monthly_cap', final_cap),
            ('cap_delta', q2(final_cap - initial_cap)),
            ('payment', policy['payment']), ('prepay', policy['prepay']), ('review', policy['review']),
            ('execution', policy['execution']),
        ])
        rows[sid] = row
    return rows


RESULT = apply_external_and_policy()

# ============ 机械勾稽断言 ============
assert len(SUPPLIERS) == 10 and len(FIN) == 10 and len(RESULT) == 10
for sid, d in FIN.items():
    assert abs(d['bs_diff']) <= 0.01, (sid, 'bs', d['bs_diff'])
    assert abs(d['is_diff']) <= 0.01, (sid, 'is', d['is_diff'])
    assert abs(d['cfo_diff']) <= 0.01, (sid, 'cfo', d['cfo_diff'])
    assert abs(d['cash_diff']) <= 0.01, (sid, 'cash', d['cash_diff'])
    assert d['other_current_assets'] >= 0, (sid, 'other current assets negative')
    assert d['total_assets'] > 0 and d['current_liab'] > 0
    # 现金流量表与资产负债表货币资金必须闭合。
    assert abs(d['ending_cash_cf'] - d['cash_end']) <= 0.01
    # 权益科目必须回补到资产负债表。
    assert abs(d['paid_in'] + d['retained_earnings'] + d['other_equity'] - d['equity']) <= 0.01

# 关键边界与预期等级断言。
assert abs(FIN['S02']['current_ratio'] - 1.8) < 1e-6 and abs(FIN['S02']['quick_ratio'] - 1.2) < 1e-6
assert abs(FIN['S02']['debt_ratio'] - 0.45) < 1e-6 and abs(FIN['S02']['ar_turnover'] - 8.0) < 1e-6
assert abs(FIN['S02']['interest_coverage'] - 8.0) < 1e-6 and abs(FIN['S02']['cfo_np_ratio'] - 1.0) < 1e-6
assert abs(FIN['S03']['quick_ratio'] - 1.19) < 1e-6
assert q4(FIN['S04']['debt_ratio']) in (0.451, 0.4510)
assert FIN['S05']['financial_grade'] == '高'
assert FIN['S06']['financial_grade'] == '禁入'
assert RESULT['S07']['financial_grade'] == '中' and RESULT['S07']['final_grade'] == '高'
assert RESULT['S08']['financial_grade'] == '低' and RESULT['S08']['final_grade'] == '中'
assert RESULT['S09']['financial_grade'] == '低' and RESULT['S09']['final_grade'] == '禁入'
assert RESULT['S10']['financial_grade'] == '低' and RESULT['S10']['final_grade'] == '低'
assert Counter(r['final_grade'] for r in RESULT.values()) == Counter({'低': 3, '中': 3, '高': 2, '禁入': 2})
assert q2(sum(v['annual_plan'] for v in RESULT.values())) == 7200.0
assert q2(sum(v['monthly_base'] for v in RESULT.values())) == 600.0
assert q2(sum(v['monthly_cap'] for v in RESULT.values())) == 474.0
assert abs(sum(v['monthly_cap'] for v in RESULT.values()) / sum(v['monthly_base'] for v in RESULT.values()) - 0.79) < 1e-9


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
    fill_sheet(ws, title, ['项目', '内容'], rows, [24, 120])


def save(wb, folder, name):
    path = os.path.join(folder, name)
    wb.save(path)
    print('written:', name)
    return path


def grade_rows():
    return list(RESULT.values())


# ============ 附件01 供应商准入批次与采购需求 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '批次与采购需求'
batch_rows = []
for r in grade_rows():
    batch_rows.append((r['sid'], r['name'], r['category'], r['criticality'], r['annual_plan'], r['monthly_base'],
                       r['role'], r['requested_term'], '2026年度框架准入'))
fill_sheet(ws, f'{BRAND} · 2026年度供应商准入财务风险评估批次',
           ['供应商ID', '供应商名称', '供货类目', '供应重要性', '年度计划采购额（万元）', '月均基准采购额（万元/月）', '准入用途', '供应商申请账期', '批次'],
           batch_rows, [10, 30, 18, 12, 20, 22, 34, 20, 20])
ws = wb.create_sheet('汇总与口径')
kv_sheet(ws, '评估口径与批次汇总', [
    ('评估基准日', BASE_DATE),
    ('外部名单快照日', SNAPSHOT_DATE),
    ('财务数据期间', DATA_PERIOD + '；金额单位=万元'),
    ('批次规模', f"{len(SUPPLIERS)}家；年度计划采购额合计{fmt_num(sum(v['annual_plan'] for v in RESULT.values()))}万元"),
    ('月均基准采购额', f"合计{fmt_num(sum(v['monthly_base'] for v in RESULT.values()))}万元/月=年度计划采购额/12"),
    ('权威字段', '年度计划采购额以本附件为准；财务科目以附件02为准；名单状态以附件04为准；限额映射以附件05为准'),
    ('场景边界', '本任务只评估供应商持续供货与财务履约风险，不评估产品质量、生产许可或现场体系审核'),
    ('交付要求', '输出低/中/高/禁入四级结论、月度供货限额、账期、预付上限、复评频率和调整链路'),
])
ws = wb.create_sheet('审批时间窗')
fill_sheet(ws, '准入审批时间窗', ['节点', '日期/时限', '责任方', '输出'], [
    ('财务底稿冻结', '2025-10-31', '供应链财务', 'TTM三表与外部名单快照冻结'),
    ('评估基准日', BASE_DATE, '财务风控', '完成三表勾稽与比率计算'),
    ('评审会', '2025-11-03', '供应链中心/财务法务部', '审定风险等级与供货限额'),
    ('框架协议签署截止', '2025-11-07', '采购经理', '仅低风险与中风险供应商可按限额签署'),
    ('双11应急例外', '不适用', '评审会', '本题场景不走紧急补位绿色通道，防止财务风险后置'),
], [22, 20, 24, 70])
save(wb, ATT, '附件01_供应商准入批次与采购需求.xlsx')

# ============ 附件02 供应商财务三表TTM ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '资产负债表'
bs_rows = []
for sid, d in FIN.items():
    bs_rows.append((sid, SUPPLIERS[sid]['short'], d['cash_end'], d['ar_begin'], d['ar_end'], d['inventory'], d['other_current_assets'],
                    d['current_assets'], d['fixed_assets'], d['other_noncurrent_assets'], d['total_assets'],
                    d['ap'], d['short_borrow'], d['other_current_liab'], d['current_liab'], d['long_borrow'],
                    d['other_noncurrent_liab'], d['total_liab'], d['paid_in'], d['retained_earnings'], d['other_equity'],
                    d['equity'], d['bs_diff']))
fill_sheet(ws, f'资产负债表（{DATA_PERIOD}期末，单位：万元）',
           ['供应商ID', '供应商', '货币资金期末', '应收账款期初', '应收账款期末', '存货', '其他流动资产', '流动资产合计',
            '固定资产净额', '其他非流动资产', '资产总计', '应付账款', '短期借款', '其他流动负债', '流动负债合计',
            '长期借款', '其他非流动负债', '负债合计', '实收资本', '未分配利润', '其他权益', '所有者权益合计', '资产-负债-权益差异'],
           bs_rows, [9, 12, 13, 13, 13, 11, 14, 14, 14, 16, 12, 11, 11, 14, 14, 11, 16, 12, 11, 13, 11, 15, 18])
ws = wb.create_sheet('利润表')
is_rows = []
for sid, d in FIN.items():
    is_rows.append((sid, SUPPLIERS[sid]['short'], d['revenue'], d['cogs'], d['gross_profit'], d['opex'], d['ebit'],
                    d['interest'], d['pretax_profit'], d['tax'], d['net_profit'], d['is_diff']))
fill_sheet(ws, f'利润表（{DATA_PERIOD}，单位：万元）',
           ['供应商ID', '供应商', '营业收入', '营业成本', '毛利', '期间费用', '息税前利润EBIT', '利息费用', '税前利润', '所得税费用', '净利润', '利润表勾稽差异'],
           is_rows, [9, 12, 12, 12, 11, 11, 15, 11, 11, 12, 11, 15])
ws = wb.create_sheet('现金流量表')
cf_rows = []
for sid, d in FIN.items():
    cf_rows.append((sid, SUPPLIERS[sid]['short'], d['net_profit'], d['da'], d['wc_effect'], d['other_operating_adj'], d['cfo'],
                    d['cfi'], d['cff'], d['net_cash_change'], d['begin_cash'], d['ending_cash_cf'], d['cash_end'], d['cash_diff']))
fill_sheet(ws, f'现金流量表（{DATA_PERIOD}，单位：万元）',
           ['供应商ID', '供应商', '净利润', '折旧摊销', '营运资本变动影响', '其他经营调整', '经营活动现金流CFO',
            '投资活动现金流CFI', '筹资活动现金流CFF', '现金净变动', '期初货币资金', '期末货币资金(现金流)', '资产负债表货币资金', '现金勾稽差异'],
           cf_rows, [9, 12, 10, 10, 16, 14, 17, 17, 17, 12, 13, 18, 18, 13])
ws = wb.create_sheet('三表口径说明')
kv_sheet(ws, '三表编制与勾稽口径', [
    ('资产负债表恒等式', '资产总计=负债合计+所有者权益合计；流动资产=货币资金+应收账款期末+存货+其他流动资产'),
    ('利润表勾稽', '净利润=毛利-期间费用-利息费用-所得税费用；毛利=营业收入-营业成本；EBIT=毛利-期间费用'),
    ('净利润与经营现金流勾稽', '经营现金流CFO=净利润+折旧摊销+营运资本变动影响+其他经营调整'),
    ('现金流与货币资金勾稽', '期末货币资金=期初货币资金+CFO+CFI+CFF；现金流表期末货币资金必须等于资产负债表货币资金'),
    ('平均应收账款', '平均应收账款=(应收账款期初+应收账款期末)/2，用于应收账款周转率'),
    ('数据噪声说明', '本批财务数据为供应商审计底稿与管理报表整理口径，金额保留两位小数；勾稽差异容忍度≤0.01万元'),
])
save(wb, ATT, '附件02_供应商财务三表TTM.xlsx')

# ============ 附件03 财务比率规则与勾稽口径 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '比率公式与阈值'
fill_sheet(ws, '财务比率公式与低/高阈值', ['比率', '公式', '低风险阈值', '高压线', '解释'], [
    ('流动比率', '流动资产合计/流动负债合计', '≥1.80', '<1.00', '短期偿债资源覆盖短期债务的能力'),
    ('速动比率', '(流动资产合计-存货)/流动负债合计', '≥1.20', '<0.70', '剔除存货后可快速变现资产的覆盖能力'),
    ('资产负债率', '负债合计/资产总计', '≤45.0%', '>75.0%', '杠杆水平；禁入红线为≥85.0%'),
    ('应收账款周转率', '营业收入/平均应收账款', '≥8.00次', '<4.00次', '回款效率与收入质量'),
    ('利息保障倍数', '息税前利润EBIT/利息费用', '≥8.00倍', '<2.00倍', '盈利覆盖利息支出的能力；禁入红线为<1.00倍'),
    ('经营现金流/净利润', '经营活动现金流CFO/净利润', '≥1.00', '<0.50', '利润现金含量；净利润为负时不适用，直接触发亏损审查'),
], [18, 38, 16, 14, 70])
ws = wb.create_sheet('财务分级规则')
fill_sheet(ws, '财务初评分级规则（FR-03）', ['等级', '判定条件', '优先级/说明'], [
    ('禁入', '净利润<0；或经营现金流CFO<0；或利息保障倍数<1.0；或资产负债率≥85%', '任一满足即财务禁入，优先于其他财务等级'),
    ('高', '未达禁入，但任一高压线命中：流动比率<1.0、速动比率<0.7、资产负债率>75%、应收周转<4次、利息保障<2倍、CFO/净利润<0.5', '高风险仍可限额试供，但必须零预付'),
    ('低', '六项指标全部满足低风险阈值：流动≥1.8、速动≥1.2、资产负债率≤45%、应收周转≥8次、利息保障≥8倍、CFO/净利润≥1.0', '阈值压线视为达标；例如1.80、45.0%、8.00均为低风险达标'),
    ('中', '不满足禁入/高，也不满足低风险全绿', '中间态；允许限额供货'),
], [10, 92, 70])
ws = wb.create_sheet('边界判例')
fill_sheet(ws, '边界判例与判定方向', ['判例', '供应商', '数值', '判定', '原因'], [
    ('低风险阈值压线', 'S02 安哺乳业', '流动1.80/速动1.20/资产负债率45.0%/应收8.00次/利息8.00倍/CFO净利比1.00', '财务低风险', '低风险阈值为含边界口径'),
    ('速动比率差一点', 'S03 童安五金', '速动比率1.19<1.20', '财务中风险', '其余指标达标也不能补正低风险全绿条件'),
    ('资产负债率略超线', 'S04 棉柔纺织', '资产负债率45.1%>45.0%', '财务中风险', '低风险上限为≤45.0%，略超即降为中风险'),
    ('财务恶化但未禁入', 'S05 贝护洗护', '流动0.95/速动0.68/资产负债率78.0%/应收3.80次/利息1.80倍/CFO净利比0.40', '财务高风险', '多条高压线命中，但净利润与CFO仍为正且利息保障≥1'),
    ('财务禁入', 'S06 启智玩具', '净利润-44.00万元、CFO-120.00万元、利息保障0.80倍', '财务禁入', '亏损+经营现金流为负+盈利不能覆盖利息'),
], [20, 18, 72, 18, 62])
ws = wb.create_sheet('比率计算底稿')
ratio_rows = []
for sid, d in FIN.items():
    ratio_rows.append((sid, SUPPLIERS[sid]['short'], q4(d['current_ratio']), q4(d['quick_ratio']), q4(d['debt_ratio']),
                       q4(d['ar_turnover']), q4(d['interest_coverage']),
                       q4(d['cfo_np_ratio']) if d['cfo_np_ratio'] is not None else '不适用（净亏损）',
                       d['financial_grade']))
fill_sheet(ws, '供应商财务比率机算底稿', ['供应商ID', '供应商', '流动比率', '速动比率', '资产负债率', '应收账款周转率', '利息保障倍数', 'CFO/净利润', '财务初评'],
           ratio_rows, [9, 12, 11, 11, 12, 15, 15, 13, 12])
save(wb, ATT, '附件03_财务比率规则与勾稽口径.xlsx')

# ============ 附件04 外部经营异常名单交叉数据 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '主体映射'
map_rows = [(sid, r['name'], EXTERNAL[sid]['legal_rep'], EXTERNAL[sid]['controller'], r['category']) for sid, r in RESULT.items()]
fill_sheet(ws, '供应商主体与关键人员映射', ['供应商ID', '供应商名称', '法定代表人', '实际控制人/控股股东', '供货类目'], map_rows, [9, 30, 14, 28, 18])
ws = wb.create_sheet('失信被执行人名单')
fill_sheet(ws, f'失信被执行人名单快照（{SNAPSHOT_DATE}）', ['名单记录ID', '主体类型', '主体名称', '关联供应商', '状态', '案由/金额', '列入日期', '核验结论'], [
    ('LR-001', '企业', '泉州童乐服饰有限公司', 'S09', '在执', '买卖合同纠纷128万元未履行', '2025-05-22', '命中：一票否决'),
    ('LR-002', '自然人', '林某灿', 'S09', '在执', '同一案件连带责任人', '2025-05-22', '命中：与主体记录相互印证'),
    ('LR-003', '企业', '非本批历史噪声记录', '—', '已履行完毕', '历史货款纠纷42万元，2024-09履行', '2023-11-08', '不匹配，不纳入'),
    ('LR-004', '企业', '非本批供应商噪声记录', '—', '在执', '用于防止名称模糊匹配', '2025-04-01', '不匹配，不纳入'),
], [12, 10, 28, 12, 12, 36, 14, 30])
ws = wb.create_sheet('经营异常名录')
fill_sheet(ws, f'经营异常名录快照（{SNAPSHOT_DATE}）', ['名单记录ID', '主体名称', '关联供应商', '状态', '列入原因', '列入日期', '移出日期', '核验结论'], [
    ('AB-001', '广州禾苗辅食科技有限公司', 'S07', '在列', '未按期公示2024年度报告', '2025-08-18', '—', '命中：升一级'),
    ('AB-002', '湖州贝安包装有限公司', 'S10', '已移出', '住所无法联系', '2024-12-10', '2025-03-18', '历史记录：观察不升级'),
    ('AB-003', '非本批历史噪声记录', '—', '已移出', '年报补报后移出', '2022-06-15', '2022-08-05', '不匹配，不纳入'),
    ('AB-004', '非本批供应商噪声记录', '—', '在列', '未按期公示年报', '2025-07-01', '—', '不匹配，不纳入'),
], [12, 30, 12, 12, 30, 14, 14, 30])
ws = wb.create_sheet('股权出质登记')
fill_sheet(ws, f'股权出质登记快照（{SNAPSHOT_DATE}）', ['登记ID', '出质人/控股股东', '关联供应商', '出质股权数额（万元）', '持股数额（万元）', '出质比例', '状态', '核验结论'], [
    ('PL-001', '南通安途控股集团有限公司', 'S08', 620.0, 1000.0, '62%', '在押', '命中：≥50%升一级'),
    ('PL-002', '徐某宁', 'S10', 300.0, 1000.0, '30%', '在押', '观察带：20%（含）~50%（不含）不升级'),
    ('PL-003', '梁某锋', 'S03', 180.0, 1000.0, '18%', '在押', '低于20%观察线，仅留痕'),
    ('PL-004', '非本批供应商噪声记录', '—', 500.0, 1000.0, '50%', '在押', '不匹配，不纳入'),
], [12, 28, 12, 18, 18, 12, 10, 32])
ws = wb.create_sheet('交叉判定口径')
kv_sheet(ws, '外部名单交叉判定口径（FR-04）', [
    ('失信被执行人在执', '供应商主体、法定代表人或实际控制人任一在执，最终等级直接为禁入，不用财务指标对冲'),
    ('经营异常在列', '供应商主体在列，最终等级在财务初评基础上升一级；低→中、中→高、高→禁入'),
    ('股权出质≥50%', '控股股东或实际控制人出质股权占其持股≥50%，最终等级升一级'),
    ('多次命中', '经营异常在列与股权出质≥50%可累计升级；失信在执优先级最高，直接禁入'),
    ('历史记录', '已移出经营异常、已履行失信记录不构成在执/在列命中，仅列入观察'),
    ('观察带', '股权出质20%（含）~50%（不含）不升级，但须在交付物中标注观察；低于20%仅留痕'),
])
save(wb, ATT, '附件04_外部经营异常名单交叉数据.xlsx')

# ============ 附件05 风险分级与供货限额政策 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '等级映射政策'
policy_rows = [(g, p['cap_ratio'], p['payment'], p['prepay'], p['review'], p['execution']) for g, p in SUPPLY_POLICY.items()]
fill_sheet(ws, '风险等级→供货限额/账期映射（FR-06）',
           ['最终等级', '月度供货限额系数', '执行账期', '预付上限', '复评频率', '执行要求'], policy_rows, [10, 18, 20, 14, 14, 62])
ws = wb.create_sheet('限额计算公式')
kv_sheet(ws, '供货限额推导公式（FR-07）', [
    ('月均基准采购额', '月均基准采购额=年度计划采购额/12；年度计划采购额以附件01为准'),
    ('月度供货限额', '月度供货限额=月均基准采购额×最终等级限额系数；低=120%、中=80%、高=40%、禁入=0'),
    ('财务初评限额', '为呈现外部名单交叉影响，交付物同时列示按财务初评映射的初始限额与最终限额差额'),
    ('账期映射', '低风险验收后Net45；中风险验收后Net30；高风险验收后Net15；禁入不准入不付款'),
    ('预付映射', '低风险预付≤20%；中风险预付≤10%；高风险与禁入预付0%'),
    ('边界原则', '名单命中升级优先于财务指标；不得因收入规模、供应重要性或交期压力取消升级'),
])
ws = wb.create_sheet('边界与审批例外')
fill_sheet(ws, '边界情形与审批例外', ['情形', '判定', '审批要求'], [
    ('财务比率压低风险线', '压线视为达标；例如S02与S10可按低风险初评', '评审会只需确认口径，不需例外审批'),
    ('比率略低于低风险线', '不满足低风险全绿即降为中风险；例如S03速动1.19', '采购总监确认限额执行'),
    ('经营异常在列', '命中即升一级，不因财务指标优秀而豁免', '供应链财务总监复核名单截图与状态'),
    ('股权出质≥50%', '命中即升一级', '法务核验出质登记状态'),
    ('失信被执行人在执', '一票否决为禁入', '风控委员会备案，允许履行完毕后6个月重新申请'),
    ('历史异常已移出', '不升级但列观察', '半年内跟踪是否再次列入'),
    ('双11交期压力', '不得绕过禁入或高风险限额', '确需保供时只能启用已准入备份供应商'),
], [28, 66, 60])
save(wb, ATT, '附件05_风险分级与供货限额政策.xlsx')

# ============ 交付物：供应商财务风险评估与供货限额方案 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '评估结论总表'
conclusion_rows = []
for r in grade_rows():
    conclusion_rows.append((r['sid'], r['name'], r['category'], r['financial_grade'],
                            '；'.join(r['external_hits']) if r['external_hits'] else '无在执/在列/高出质命中',
                            r['adjust_chain'], r['final_grade'], r['monthly_base'], r['monthly_cap'],
                            r['payment'], r['prepay'], r['review'], r['execution']))
fill_sheet(ws, f'{BRAND} · {REPORT_NAME} · 结论总表（基准日{BASE_DATE}）',
           ['供应商ID', '供应商名称', '供货类目', '财务初评', '外部命中', '调整链路', '最终等级', '月均基准采购额（万元/月）', '月度供货限额（万元/月）', '执行账期', '预付上限', '复评频率', '执行要求'],
           conclusion_rows, [9, 30, 18, 11, 42, 50, 10, 22, 22, 18, 14, 14, 54])
ws = wb.create_sheet('三表勾稽核验')
rec_rows = []
for sid, d in FIN.items():
    rec_rows.append((sid, SUPPLIERS[sid]['short'], d['total_assets'], d['total_liab'], d['equity'], d['bs_diff'],
                     d['net_profit'], d['da'], d['wc_effect'], d['other_operating_adj'], d['cfo'], d['cfo_diff'],
                     d['ending_cash_cf'], d['cash_end'], d['cash_diff'], '通过' if abs(d['bs_diff']) <= 0.01 and abs(d['cfo_diff']) <= 0.01 and abs(d['cash_diff']) <= 0.01 else '不通过'))
fill_sheet(ws, '三表勾稽核验（容差≤0.01万元）',
           ['供应商ID', '供应商', '资产总计', '负债合计', '权益合计', '资产-负债-权益差异', '净利润', '折旧摊销', '营运资本变动影响', '其他经营调整', 'CFO', 'CFO勾稽差异', '现金流期末现金', '资产负债表货币资金', '现金差异', '核验结论'],
           rec_rows, [9, 12, 12, 12, 12, 18, 11, 11, 16, 14, 11, 14, 16, 18, 11, 12])
ws = wb.create_sheet('财务比率明细')
ratio_rows = []
for sid, d in FIN.items():
    failed_green = [k for k, v in d['green_flags'].items() if not v]
    hit_red = [k for k, v in d['red_flags'].items() if v]
    ratio_rows.append((sid, SUPPLIERS[sid]['short'], q4(d['current_ratio']), q4(d['quick_ratio']), q4(d['debt_ratio']),
                       q4(d['ar_turnover']), q4(d['interest_coverage']),
                       q4(d['cfo_np_ratio']) if d['cfo_np_ratio'] is not None else '不适用（净亏损）',
                       '；'.join(hit_red) if hit_red else '无高压线',
                       '；'.join(failed_green) if failed_green else '六项全绿', d['financial_grade']))
fill_sheet(ws, '五项财务比率+利润现金含量明细',
           ['供应商ID', '供应商', '流动比率', '速动比率', '资产负债率', '应收账款周转率', '利息保障倍数', 'CFO/净利润', '高压线命中', '低风险未达标项', '财务初评'],
           ratio_rows, [9, 12, 11, 11, 12, 15, 15, 15, 34, 52, 12])
ws = wb.create_sheet('外部名单交叉')
ext_rows = []
for sid, r in RESULT.items():
    ext = EXTERNAL[sid]
    ext_rows.append((sid, r['short'], ext['dishonest_status'], ext['abnormal_status'], ext['pledge_status'],
                     '；'.join(r['external_hits']) if r['external_hits'] else '无升级命中',
                     '；'.join(r['observations']) if r['observations'] else '无观察项', r['adjust_chain']))
fill_sheet(ws, '外部名单交叉与升级链路', ['供应商ID', '供应商', '失信被执行人', '经营异常', '股权出质', '升级命中', '观察项', '调整链路'],
           ext_rows, [9, 12, 42, 44, 40, 34, 42, 54])
ws = wb.create_sheet('限额与账期推导')
limit_rows = []
for r in grade_rows():
    limit_rows.append((r['sid'], r['short'], r['annual_plan'], r['monthly_base'], r['financial_grade'], r['initial_cap'],
                       r['final_grade'], r['cap_ratio'], r['monthly_cap'], r['cap_delta'], r['payment'], r['prepay'], r['review']))
fill_sheet(ws, '月度供货限额与账期推导链',
           ['供应商ID', '供应商', '年度计划采购额（万元）', '月均基准（万元/月）', '财务初评', '财务初评限额（万元/月）', '最终等级', '限额系数', '最终月度限额（万元/月）', '外部调整差额', '执行账期', '预付上限', '复评频率'],
           limit_rows, [9, 12, 20, 18, 11, 20, 10, 11, 20, 14, 18, 14, 14])
ws = wb.create_sheet('统计汇总与边界判例')
counts = Counter(r['final_grade'] for r in RESULT.values())
base_total = sum(r['monthly_base'] for r in RESULT.values())
cap_total = sum(r['monthly_cap'] for r in RESULT.values())
fill_sheet(ws, '统计汇总与边界判例', ['类别', '项目', '结果', '说明'], [
    ('结论分布', '低风险', counts['低'], 'S01/S02/S10'),
    ('结论分布', '中风险', counts['中'], 'S03/S04/S08'),
    ('结论分布', '高风险', counts['高'], 'S05/S07'),
    ('结论分布', '禁入', counts['禁入'], 'S06/S09'),
    ('规模闭合', '年度计划采购额', fmt_num(sum(r['annual_plan'] for r in RESULT.values())), '10家合计，单位万元'),
    ('规模闭合', '月均基准采购额', fmt_num(base_total), '单位万元/月'),
    ('规模闭合', '最终月度供货限额合计', fmt_num(cap_total), f'覆盖率{fmt_pct(cap_total / base_total)}'),
    ('边界判例', 'S02低风险压线', '流动1.80/速动1.20/负债率45.0%/周转8.00/利息8.00/CFO比1.00', '低风险阈值含边界'),
    ('边界判例', 'S03速动差一点', '速动1.19<1.20', '财务中风险'),
    ('边界判例', 'S04负债率略超', '45.1%>45.0%', '财务中风险'),
    ('边界判例', 'S07名单命中升级', '财务中风险+经营异常在列→高', '限额由56降至28万元/月'),
    ('边界判例', 'S08高出质升级', '财务低风险+股权出质62%→中', '限额由108降至72万元/月'),
    ('边界判例', 'S09失信一票否决', '财务低风险+失信在执→禁入', '限额由36降至0万元/月'),
    ('边界判例', 'S10历史记录不升级', '经营异常已移出+出质30%', '维持低风险，列观察'),
], [14, 28, 70, 70])
ws = wb.create_sheet('执行与监控建议')
fill_sheet(ws, '执行动作与监控指标', ['对象', '动作', '时限/频率', '责任方', '触发退出或复评条件'], [
    ('低风险S01/S02/S10', '按月度限额签订年度框架；可执行验收后Net45，预付不超过20%', '年度复评', '采购经理', '任一指标跌破低风险阈值或出现在列名单'),
    ('中风险S03/S04/S08', '按80%月度系数限额；验收后Net30；订单超过限额须财务复核', '半年复评', '采购经理+财务风控', '连续两月超限或外部名单新增命中'),
    ('高风险S05/S07', '按40%月度系数限额；零预付；启用备份供应商', '月度复评', '供应链财务总监', '利息保障继续下降、CFO转负或名单状态恶化'),
    ('禁入S06/S09', '不签框架、不下订单、不支付预付款；S06转入退出观察，S09待失信履行完毕6个月后再申请', '立即执行', '风控委员会', '重新申请须重新提交三表与名单核验'),
    ('观察项S10/S03', 'S10跟踪30%出质与历史异常是否复发；S03跟踪18%出质与速动比率', '月度监控', '财务风控', '出质比例达到50%或再次列入经营异常'),
], [24, 82, 18, 20, 62])
save(wb, DEL, f'{REPORT_NAME}.xlsx')

# ============ stats.json：数字自洽证据 ============
counts = Counter(r['final_grade'] for r in RESULT.values())
fin_counts = Counter(r['financial_grade'] for r in RESULT.values())
base_total = q2(sum(r['monthly_base'] for r in RESULT.values()))
cap_total = q2(sum(r['monthly_cap'] for r in RESULT.values()))
stats = OrderedDict([
    ('meta', OrderedDict([
        ('brand', BRAND), ('base_date', BASE_DATE), ('snapshot_date', SNAPSHOT_DATE),
        ('data_period', DATA_PERIOD), ('unit', UNIT), ('supplier_count', len(SUPPLIERS)),
    ])),
    ('procurement', OrderedDict([
        ('annual_plan_total', q2(sum(r['annual_plan'] for r in RESULT.values()))),
        ('monthly_base_total', base_total),
        ('annual_plan_by_supplier', {sid: r['annual_plan'] for sid, r in RESULT.items()}),
        ('monthly_base_by_supplier', {sid: r['monthly_base'] for sid, r in RESULT.items()}),
    ])),
    ('statement_reconciliation', OrderedDict([
        ('max_abs_bs_diff', max(abs(d['bs_diff']) for d in FIN.values())),
        ('max_abs_is_diff', max(abs(d['is_diff']) for d in FIN.values())),
        ('max_abs_cfo_diff', max(abs(d['cfo_diff']) for d in FIN.values())),
        ('max_abs_cash_diff', max(abs(d['cash_diff']) for d in FIN.values())),
        ('tolerance', 0.01),
    ])),
    ('financial_ratios', {sid: OrderedDict([
        ('current_ratio', q4(d['current_ratio'])), ('quick_ratio', q4(d['quick_ratio'])),
        ('debt_ratio', q4(d['debt_ratio'])), ('ar_turnover', q4(d['ar_turnover'])),
        ('interest_coverage', q4(d['interest_coverage'])),
        ('cfo_np_ratio', q4(d['cfo_np_ratio']) if d['cfo_np_ratio'] is not None else None),
        ('net_profit', d['net_profit']), ('cfo', d['cfo']), ('financial_grade', d['financial_grade']),
    ]) for sid, d in FIN.items()}),
    ('financial_grade_counts', dict(fin_counts)),
    ('external_cross', {sid: OrderedDict([
        ('hits', r['external_hits']), ('observations', r['observations']),
        ('adjust_chain', r['adjust_chain']), ('financial_grade', r['financial_grade']), ('final_grade', r['final_grade']),
    ]) for sid, r in RESULT.items()}),
    ('final_grade_counts', OrderedDict((g, counts.get(g, 0)) for g in ['低', '中', '高', '禁入'])),
    ('supply_limits', OrderedDict([
        ('policy_ratio', {g: p['cap_ratio'] for g, p in SUPPLY_POLICY.items()}),
        ('monthly_cap_by_supplier', {sid: r['monthly_cap'] for sid, r in RESULT.items()}),
        ('initial_cap_by_supplier', {sid: r['initial_cap'] for sid, r in RESULT.items()}),
        ('cap_delta_by_supplier', {sid: r['cap_delta'] for sid, r in RESULT.items()}),
        ('monthly_cap_total', cap_total),
        ('coverage_ratio', q4(cap_total / base_total)),
        ('coverage_pct', round(cap_total / base_total * 100, 1)),
    ])),
    ('payment_terms', {sid: OrderedDict([
        ('payment', r['payment']), ('prepay', r['prepay']), ('review', r['review']),
    ]) for sid, r in RESULT.items()}),
    ('boundary_cases', OrderedDict([
        ('S02_exact_low_thresholds', '流动1.80/速动1.20/资产负债率45.0%/应收8.00/利息8.00/CFO比1.00，全部压线按低风险'),
        ('S03_quick_ratio_just_below', '速动1.19<1.20，财务中风险'),
        ('S04_debt_ratio_just_above', '资产负债率45.1%>45.0%，财务中风险'),
        ('S07_abnormal_upgrade', '财务中风险+经营异常在列→高，限额56→28'),
        ('S08_pledge_upgrade', '财务低风险+股权出质62%→中，限额108→72'),
        ('S09_dishonest_prohibited', '财务低风险+失信在执→禁入，限额36→0'),
        ('S10_historical_observation', '经营异常已移出+出质30%观察，不升级'),
    ])),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done; suppliers', len(SUPPLIERS), 'monthly_base', base_total, 'monthly_cap', cap_total, 'coverage', stats['supply_limits']['coverage_pct'])
