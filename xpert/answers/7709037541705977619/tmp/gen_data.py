#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037541705977619 检验业务控制执行（P2 meta_hit=false）：供应商月结对账与付款审批执行测试
# 场景：棉朵BloomBaby供应链管理部，对12家供应商2025年10~12月货期月结对账单（36期）
# 及对应付款审批单（38笔）执行内控执行测试，三单勾稽=对账单/入库签收记录/付款审批单。
# 控制编号CTRL-01~05：对账编制签认/三单勾稽/双人复核/付款时序时效/异常付款识别。
# 测试程序T1~T5；样本口径=小总体全检（置信度100%等效口径，公式验证n≈N）。
# 缺陷定级：重大/重要/一般；整改时限15/30/60日。
# 与同s3姊妹题差异化：T8=采购三单匹配（PO/入库/发票）；本题=供应商月结对账+付款审批
# 双人复核执行率、付款前审批时效、异常付款识别（拆分/重复/账户变更/退货未冲减）。
# 自包含：供应商/规则/对账/签收/付款/账户台账全部内联；
# 样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys, datetime as dt
from collections import OrderedDict
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

BRAND = '棉朵BloomBaby'
TASK_NO = 'IT-2025-Q4'          # 内控执行测试编号
PERIOD = '2025年10~12月'        # 货期/对账期
PMONTHS = ['2025-10', '2025-11', '2025-12']   # 付款发生月（与货期同月，月结当月付）
OPEN_DATE = '2025-09-30'        # 期初应付基准日
SPLIT_LIMIT = 80.0              # 单笔≥80万须总监审批；同日同供应商拆分合计≥80万同样升级
APPR_DAYS = 15                  # 对账确认后15个自然日内完成付款
APPR_WORKDAYS = 5               # 审批环节用时≤5个工作日
REVIEW_DAYS = 30                # 收款账户变更后30日内付款须账户一致性复核

def R2(x):
    return round(x + 1e-9, 2)

def wd_count(d1, d2):
    """d1->d2 之间工作日数（不含d1含d2，周一~周五）"""
    if d2 <= d1:
        return 0
    n, cur = 0, d1
    while cur < d2:
        cur += dt.timedelta(days=1)
        if cur.weekday() < 5:
            n += 1
    return n

# ============ 供应商主数据（12家：A高风险4/B中风险5/C低风险3） ============
# (编码, 名称, 类别, 期初应付万元2025-09-30, 收款账户后4位, 账户变更日或None)
SUPPLIERS = [
 ('S01', '恒源纸品有限公司',   'A', 180.0, '8801', None),
 ('S02', '小棉熊日化有限公司', 'A', 150.0, '2235', None),
 ('S03', '安宝乐辅食有限公司', 'A',  80.0, '6640', None),
 ('S04', '初蕴孕产用品有限公司','A',120.0, '0917', None),
 ('S05', '天天乐乳业有限公司', 'B',  55.0, '4478', None),
 ('S06', '童乐食品有限公司',   'B',  35.0, '5521', None),
 ('S07', '美护世家化妆品有限公司','B',70.0, '3317', '2025-11-05'),  # 账户变更→新户后4位7742
 ('S08', '玩具星球有限公司',   'B',  45.0, '9083', None),
 ('S09', '婴语家纺有限公司',   'B',  30.0, '1164', None),
 ('S10', '小太阳日化有限公司', 'C',  22.0, '7730', None),
 ('S11', '健乐宝宝用品有限公司','C', 18.0, '3358', None),
 ('S12', '萌芽园艺有限公司',   'C',  15.0, '6649', None),
]
S_BY_CODE = {s[0]: s for s in SUPPLIERS}
NEW_ACCT = {'S07': '7742'}   # 变更后账户后4位

# ============ 月度入库金额（万元，实际签收口径）与退货 ============
R_IN = {  # 供应商 -> [10月,11月,12月]
 'S01': [150.0, 190.0, 175.0], 'S02': [165.0, 200.0, 185.0],
 'S03': [110.0,  88.0, 120.0], 'S04': [145.0, 160.0, 150.0],
 'S05': [ 75.0,  60.0,  68.0], 'S06': [ 50.0,  42.0,  55.0],
 'S07': [ 90.0,  95.0,  88.0], 'S08': [ 60.0,  52.0,  58.0],
 'S09': [ 45.0,  48.0,  44.0], 'S10': [ 30.0,  26.0,  32.0],
 'S11': [ 25.0,  24.0,  28.0], 'S12': [ 20.0,  19.0,  22.0],
}
R_TURN = {  # 退货金额（实际发生）
 ('S03', '2025-10'): 3.0, ('S06', '2025-11'): 8.0,
 ('S09', '2025-12'): 2.0, ('S11', '2025-10'): 1.5,
}
# 对账单记录口径缺陷：退货未冲减
DZ_RETURN_UNRECORDED = {('S06', '2025-11')}   # DZ-202511-S06 退货记0（实际8万）
# 对账单入库金额记录缺陷：多记6.2万
DZ_IN_OVERRIDE = {('S05', '2025-10'): 6.2}    # DZ-202510-S05 入库=75+6.2=81.2
# 对账单付款金额记录缺陷：多记20万
DZ_PAY_UNRECORDED = {('S04', '2025-11'): 20.0}# DZ-202511-S04 付款=145+20=165
# 对账单期末应付勾稽差错（期末≠期初+入库-退货-付款）
DZ_END_OVERRIDE = {  # (供应商,月份)->记录期末（正确值由公式算出后覆盖）
 ('S08', '2025-10'): 51.6,   # 正确60.0，少记8.4
 ('S03', '2025-12'): 132.6,  # 正确120.0，多记12.6
}
# 对账单签认缺陷：未签认
DZ_UNSIGNED = {('S10', '2025-11'), ('S02', '2025-12')}  # S10-11月被12月付款；S02-12月年末未确认

# ============ 人员 ============
APPLICANTS = ['陈晓', '刘洋', '王芳', '赵磊', '孙倩']   # 结算经办
REVIEWERS  = ['周敏', '吴凯']                          # 结算复核
APPROVERS_M = '郑华'   # 财务经理（<80万）
APPROVERS_D = '冯总'   # 财务总监（≥80万或拆分合计≥80万）

def appr_level(amount):
    return APPROVERS_D if amount >= SPLIT_LIMIT else APPROVERS_M

# ============ 付款审批单生成 ============
# 正常付款：金额=所结余额（10月付期初应付OPEN；11月付DZ-10月期末；12月付DZ-11月期末）
# 缺陷注入见 PAY_* 常量。
def add_workdays(d, n):
    cur = d
    while n > 0:
        cur += dt.timedelta(days=1)
        if cur.weekday() < 5:
            n -= 1
    return cur

payments = []   # 每行dict
pay_seq = {}
def new_pay(month, sup, amount, idx, pay_date, submit, appr_done, reviewer, note='', link=None):
    seq = pay_seq.get(month, 0) + 1
    pay_seq[month] = seq
    pid = f'PAY-{month.replace("-", "")}-{seq:02d}'
    payments.append(OrderedDict([
        ('付款单号', pid), ('供应商编码', sup[0]), ('供应商名称', sup[1]),
        ('付款日期', pay_date.isoformat()), ('付款金额（万元）', R2(amount)),
        ('关联对账单号', link), ('申请人（经办）', APPLICANTS[idx % len(APPLICANTS)]),
        ('复核人', reviewer), ('申请提交时间', submit.isoformat()),
        ('审批完成时间', appr_done.isoformat()), ('审批人', appr_level(amount)),
        ('收款账户（后4位）', sup[4] if not (sup[0] == 'S07' and pay_date >= dt.date(2025, 11, 5)) else NEW_ACCT['S07']),
        ('付款方式', '银行电汇'), ('状态', '已付'), ('备注', note),
    ]))
    return pid

def D(y, m, d):
    return dt.date(y, m, d)

# ---- 第一步：计算各期对账单（含记录缺陷）所需的付款合计 ----
# 先按正常口径生成10月付款（金额=期初应付OPEN），11月付款=10月期末(记录值)，12月付款=11月期末(记录值)
# 但11/12月金额依赖期末，故先算期末再回填付款单。
# 为此先构建"计划付款"金额表，再统一生成付款单行。

# 计划付款金额（万元）：(供应商,月)->[金额列表]（拆分/重复为多笔）
plan = {}
for s in SUPPLIERS:
    code = s[0]
    plan[(code, '2025-10')] = [s[3]]                       # 付期初应付
# 10月对账期末（记录口径）
oct_end = {}
for s in SUPPLIERS:
    code = s[0]
    rin = R_IN[code][0] + (DZ_IN_OVERRIDE.get((code, '2025-10'), 0.0))
    rt = R_TURN.get((code, '2025-10'), 0.0)
    if (code, '2025-10') in DZ_RETURN_UNRECORDED: rt = 0.0
    pay = s[3]  # 10月付款=期初应付（正常）
    end = s[3] + rin - rt - pay
    if (code, '2025-10') in DZ_END_OVERRIDE:
        end = DZ_END_OVERRIDE[(code, '2025-10')]
    oct_end[code] = R2(end)
for s in SUPPLIERS:
    code = s[0]
    amt = oct_end[code]
    # 11月付款=10月期末；S01拆分78+79=157（超期初应付150且绕过限额）；S09超付52（应付45）
    if code == 'S01':
        plan[(code, '2025-11')] = [78.0, 79.0]
    elif code == 'S09':
        plan[(code, '2025-11')] = [52.0]
    else:
        plan[(code, '2025-11')] = [amt]
# 11月对账期末（记录口径）：付款合计=S01为157、S04记录165(实际145)、其余=计划额
nov_pay_sum = {c: R2(sum(v)) for (c, m), v in plan.items() if m == '2025-11'}
# S04付款记录缺陷：DZ记录付款=实际145+20=165
nov_end = {}
for s in SUPPLIERS:
    code = s[0]
    rin = R_IN[code][1]
    rt = R_TURN.get((code, '2025-11'), 0.0)
    if (code, '2025-11') in DZ_RETURN_UNRECORDED: rt = 0.0
    pay_rec = nov_pay_sum[code] + DZ_PAY_UNRECORDED.get((code, '2025-11'), 0.0)
    end = oct_end[code] + rin - rt - pay_rec
    nov_end[code] = R2(end)
for s in SUPPLIERS:
    code = s[0]
    amt = nov_end[code]
    # 12月付款=11月期末；S05重复付款60+60=120（应付60）
    if code == 'S05':
        plan[(code, '2025-12')] = [60.0, 60.0]
    else:
        plan[(code, '2025-12')] = [amt]
dec_pay_sum = {c: R2(sum(v)) for (c, m), v in plan.items() if m == '2025-12'}
# 12月对账期末（记录口径）
dec_end = {}
for s in SUPPLIERS:
    code = s[0]
    rin = R_IN[code][2]
    rt = R_TURN.get((code, '2025-12'), 0.0)
    if (code, '2025-12') in DZ_RETURN_UNRECORDED: rt = 0.0
    pay_rec = dec_pay_sum[code]
    end = nov_end[code] + rin - rt - pay_rec
    if (code, '2025-12') in DZ_END_OVERRIDE:
        end = DZ_END_OVERRIDE[(code, '2025-12')]
    dec_end[code] = R2(end)

# 打印关键余额链
print('10月期末:', {c: oct_end[c] for c in sorted(oct_end)})
print('11月期末:', {c: nov_end[c] for c in sorted(nov_end)})
print('12月期末(年末应付):', {c: dec_end[c] for c in sorted(dec_end)})

# ============ 生成付款审批单明细（含缺陷注入） ============
# 每笔默认：申请提交=付款月6~8日；复核完成=提交+1工作日；审批完成=提交+2工作日；付款=审批+1~2日
# 先审后付缺陷：付款日<审批完成日；审批超期：审批-提交>5工作日；对账逾期：付款-签认>15天
PAY_REVIEW_BAD = {   # (月,供应商)->复核缺陷类型
 ('2025-10','S02'): 'self', ('2025-10','S03'): 'self',
 ('2025-11','S05'): 'missing', ('2025-11','S11'): 'self',
 ('2025-12','S10'): 'missing',
}
PAY_BEFORE_APPR = {  # (月,供应商,笔序)->付款早于审批完成
 ('2025-10','S09',0), ('2025-11','S08',0), ('2025-12','S01',0),
}
PAY_SLOW_APPR = {    # (月,供应商,笔序)->审批用时>5工作日
 ('2025-10','S01',0), ('2025-10','S12',0), ('2025-11','S03',0), ('2025-12','S06',0),
}
PAY_LATE_SETTLE = {  # (月,供应商,笔序)->对账确认后>15自然日付款（仅11/12月有对账单）
 ('2025-11','S02',0), ('2025-12','S07',0), ('2025-12','S12',0),
}
PAY_NOTE = {         # 特殊备注
 ('2025-11','S01',0): '同日同供应商两笔拆分付款，合计157.0万≥80万限额，未升级总监审批',
 ('2025-11','S01',1): '同日同供应商两笔拆分付款，合计157.0万≥80万限额，未升级总监审批',
 ('2025-12','S05',0): '与PAY-202512-06疑似重复付款（同额同户同关联单）',
 ('2025-12','S05',1): '与PAY-202512-05疑似重复付款（同额同户同关联单）',
 ('2025-11','S07',0): '收款账户2025-11-05变更，复核环节未见账户一致性核验留痕',
}

def dz_sign_date(code, dzmon):
    """对账单签认日=次月4~6日（按供应商序号错开），2025-12→2026-01"""
    idx = int(code[1:])
    if dzmon == '2025-10':
        return dt.date(2025, 11, 4 + (idx % 3))
    if dzmon == '2025-11':
        return dt.date(2025, 12, 4 + (idx % 3))
    return dt.date(2026, 1, 4 + (idx % 3))

# 生成每月每供应商的付款行
MONTH_DAY_BASE = {'2025-10': 9, '2025-11': 10, '2025-12': 11}  # 付款基准日
for month in PMONTHS:
    y, mth = int(month[:4]), int(month[5:7])
    prev_mon = {'2025-10': '2025-09', '2025-11': '2025-10', '2025-12': '2025-11'}[month]
    has_dz = month in ('2025-11', '2025-12')   # 10月付款结期初余额，无对账单签认日
    for s in SUPPLIERS:
        code = s[0]
        amounts = plan[(code, month)]
        for k, amt in enumerate(amounts):
            base_day = MONTH_DAY_BASE[month]
            pay_date = D(y, mth, base_day + k * 2 + (int(code[1:]) % 3))
            if (month, code) == ('2025-11', 'S01'):
                pay_date = D(2025, 11, 13)   # 拆分付款同日
            submit = D(y, mth, 6 + (int(code[1:]) % 3))
            # 默认审批完成=提交+2工作日，付款=审批+1~2日
            appr_done = add_workdays(submit, 2)
            # 缺陷：先审后付 → 付款日提前到审批完成前1日（审批时效不受影响）
            if (month, code, k) in PAY_BEFORE_APPR:
                pay_date = appr_done - dt.timedelta(days=1)
            # 缺陷：审批超期 → 审批用时6工作日，付款顺延至审批后
            if (month, code, k) in PAY_SLOW_APPR:
                appr_done = add_workdays(submit, 6)
                pay_date = add_workdays(appr_done, 1)
            # 缺陷：对账后>15自然日付款 → 推迟付款日（以关联对账单实际签认日为基准）
            if has_dz and (month, code, k) in PAY_LATE_SETTLE:
                sd = dz_sign_date(code, prev_mon)
                pay_date = sd + dt.timedelta(days=17 + (int(code[1:]) % 3))
                if pay_date < appr_done:
                    appr_done = add_workdays(pay_date, -1) if pay_date > submit else appr_done
            reviewer = REVIEWERS[(int(code[1:]) + mth) % len(REVIEWERS)]
            rv = PAY_REVIEW_BAD.get((month, code))
            if rv == 'self':
                reviewer = APPLICANTS[int(code[1:]) % len(APPLICANTS)]
                # 复核人=经办人：取该笔申请人同名
                # new_pay 内 applicant=APPLICANTS[idx%5]，idx用供应商序号，需对齐
            elif rv == 'missing':
                reviewer = ''
            note = PAY_NOTE.get((month, code, k), '')
            # 关联对账单号：10月→OPEN-20250930；11月→DZ-202510-SS；12月→DZ-202511-SS
            if month == '2025-10':
                link = 'OPEN-20250930'
            elif month == '2025-11':
                link = f'DZ-202510-{code}'
            else:
                link = f'DZ-202511-{code}'
            idx = int(code[1:])
            pid = new_pay(month, s, amt, idx, pay_date, submit, appr_done, reviewer, note, link)

# 修正 self-review：让复核人=该笔申请人（申请人=APPLICANTS[idx%5]）
app_map = {int(s[0][1:]): APPLICANTS[int(s[0][1:]) % len(APPLICANTS)] for s in SUPPLIERS}
for p in payments:
    key = (p['付款日期'][:7], p['供应商编码'])
    rv = PAY_REVIEW_BAD.get(key)
    if rv == 'self':
        p['复核人'] = app_map[int(p['供应商编码'][1:])]

# 审批人按金额定级（拆分付款合计口径在备注体现；单笔<80万→经理）
for p in payments:
    p['审批人'] = appr_level(p['付款金额（万元）'])

print('付款单数:', len(payments))
for p in payments:
    print(p['付款单号'], p['供应商编码'], p['付款金额（万元）'], p['付款日期'], '审', p['审批完成时间'], '复', p['复核人'] or '空')

# ============ 对账单台账（36期） ============
dz_rows = []
dz_map = {}
for i, mon in enumerate(PMONTHS):
    mi = i
    for s in SUPPLIERS:
        code = s[0]
        if mon == '2025-10':
            open_bal, rin_act = s[3], R_IN[code][0]
        elif mon == '2025-11':
            open_bal = oct_end[code]; rin_act = R_IN[code][1]
        else:
            open_bal = nov_end[code]; rin_act = R_IN[code][2]
        rin_rec = rin_act + DZ_IN_OVERRIDE.get((code, mon), 0.0)
        rt_act = R_TURN.get((code, mon), 0.0)
        rt_rec = 0.0 if (code, mon) in DZ_RETURN_UNRECORDED else rt_act
        if mon == '2025-10':
            pay_act = pay_rec = s[3]
        elif mon == '2025-11':
            pay_act = nov_pay_sum[code]
            pay_rec = pay_act + DZ_PAY_UNRECORDED.get((code, mon), 0.0)
        else:
            pay_act = pay_rec = dec_pay_sum[code]
        end_formula = R2(open_bal + rin_rec - rt_rec - pay_rec)
        end_rec = DZ_END_OVERRIDE.get((code, mon), end_formula)
        signed = (code, mon) not in DZ_UNSIGNED
        sign_date = dz_sign_date(code, mon).isoformat() if signed else ''
        dzid = f'DZ-{mon.replace("-", "")}-{code}'
        note = ''
        if (code, mon) in DZ_UNSIGNED:
            note = '供应商未签认' + ('（12月付款仍以该单为依据）' if (code, mon) == ('S10', '2025-11') else '（年末应付未确认）')
        if (code, mon) in DZ_RETURN_UNRECORDED:
            note = (note + '；' if note else '') + '退货未冲减'
        if (code, mon) in DZ_IN_OVERRIDE:
            note = (note + '；' if note else '') + '入库金额与签收记录不符'
        if (code, mon) in DZ_PAY_UNRECORDED:
            note = (note + '；' if note else '') + '付款金额与付款审批单不符'
        if (code, mon) in DZ_END_OVERRIDE:
            note = (note + '；' if note else '') + '期末应付勾稽差错'
        dz_rows.append(OrderedDict([
            ('对账单号', dzid), ('供应商编码', code), ('供应商名称', s[1]),
            ('对账期间', mon), ('期初应付（万元）', R2(open_bal)),
            ('本期入库金额（万元）', R2(rin_rec)), ('本期退货金额（万元）', R2(rt_rec)),
            ('本期付款金额（万元）', R2(pay_rec)), ('期末应付（万元）', R2(end_rec)),
            ('供应商签认', '已签认' if signed else '未签认'),
            ('签认日期', sign_date), ('备注', note),
        ]))
        dz_map[(code, mon)] = dict(open=R2(open_bal), rin=R2(rin_rec), rt=R2(rt_rec),
                                   pay=R2(pay_rec), end=R2(end_rec), signed=signed,
                                   sign_date=sign_date, end_formula=end_formula)

# ============ 入库签收记录（实际口径） ============
# 每供应商×月拆3~4张收货单；退货单独一行（类型=退货）
CAT_ITEM = {'S01': '婴儿纸尿裤', 'S02': '棉柔巾/湿巾', 'S03': '婴幼儿辅食', 'S04': '孕产用品',
            'S05': '液态奶/奶粉', 'S06': '果泥/泡芙', 'S07': '婴童洗护', 'S08': '婴幼儿玩具',
            'S09': '婴童家纺', 'S10': '婴童洗护小件', 'S11': '婴儿健身/洗护', 'S12': '母婴寝具/绿植'}
receipt_rows = []
rc_seq = {}
FRACS = [0.38, 0.34, 0.28]  # 三等分比例，末张吸收尾差
for mon_i, mon in enumerate(PMONTHS):
    y, mth = int(mon[:4]), int(mon[5:7])
    for s in SUPPLIERS:
        code = s[0]
        total = R_IN[code][mon_i]
        # 拆3张：金额=total*frac，末张=尾差
        amts = [R2(total * f) for f in FRACS[:2]]
        amts.append(R2(total - sum(amts)))
        for j, amt in enumerate(amts):
            seq = rc_seq.get((mon, code), 0) + 1
            rc_seq[(mon, code)] = seq
            rid = f'GRN-{mon.replace("-", "")}-{code}-{seq}'
            po = f'PO-{mon.replace("-", "")}-{code}-{seq}'
            rdate = dt.date(y, mth, 3 + j * 8 + (int(code[1:]) % 4)).isoformat()
            price = 20.0 + (int(code[1:]) * 7 + j * 13) % 90   # 元/件 20~110
            qty = int(round(amt * 10000 / price))
            receipt_rows.append(OrderedDict([
                ('收货单号', rid), ('供应商编码', code), ('供应商名称', s[1]),
                ('入库日期', rdate), ('采购订单号', po), ('物料/品类', CAT_ITEM[code]),
                ('数量（件）', qty), ('单价（元/件）', price),
                ('金额（万元）', R2(amt)), ('记录类型', '入库'), ('签收人', '仓储-'+APPLICANTS[(int(code[1:])+j) % 5]),
            ]))
        # 退货行
        tr = R_TURN.get((code, mon), 0.0)
        if tr:
            rid = f'GRN-{mon.replace("-", "")}-{code}-RT'
            receipt_rows.append(OrderedDict([
                ('收货单号', rid), ('供应商编码', code), ('供应商名称', s[1]),
                ('入库日期', dt.date(y, mth, 24).isoformat()), ('采购订单号', f'PO-{mon.replace("-", "")}-{code}-RT'),
                ('物料/品类', CAT_ITEM[code]), ('数量（件）', int(round(tr * 10000 / 30))),
                ('单价（元/件）', 30.0), ('金额（万元）', R2(tr)), ('记录类型', '退货'),
                ('签收人', '仓储-吴凯'),
            ]))
# 校验：签收记录合计 vs R_IN
for mon_i, mon in enumerate(PMONTHS):
    for s in SUPPLIERS:
        code = s[0]
        tot_in = R2(sum(r['金额（万元）'] for r in receipt_rows
                        if r['供应商编码'] == code and r['入库日期'][:7] == mon and r['记录类型'] == '入库'))
        assert abs(tot_in - R_IN[code][mon_i]) < 0.02, (code, mon, tot_in, R_IN[code][mon_i])
        tot_rt = R2(sum(r['金额（万元）'] for r in receipt_rows
                        if r['供应商编码'] == code and r['入库日期'][:7] == mon and r['记录类型'] == '退货'))
        assert abs(tot_rt - R_TURN.get((code, mon), 0.0)) < 0.02

# ============ 执行测试（机械复算） ============
# T1 对账单勾稽与签认
T1_diffs, T1_unsigned = [], []
for d in dz_rows:
    code, mon = d['供应商编码'], d['对账期间']
    formula = R2(d['期初应付（万元）'] + d['本期入库金额（万元）'] - d['本期退货金额（万元）'] - d['本期付款金额（万元）'])
    diff = R2(d['期末应付（万元）'] - formula)
    if abs(diff) > 0.05:
        T1_diffs.append((d['对账单号'], code, mon, formula, d['期末应付（万元）'], diff))
    if d['供应商签认'] == '未签认':
        T1_unsigned.append((d['对账单号'], code, mon))
# T2 三单勾稽
T2_in, T2_pay, T2_over, T2_unsigned_pay = [], [], [], []
for d in dz_rows:
    code, mon = d['供应商编码'], d['对账期间']
    # 入库勾稽：签收记录入库合计 vs DZ入库（记录值）
    act_in = R2(sum(r['金额（万元）'] for r in receipt_rows
                    if r['供应商编码'] == code and r['入库日期'][:7] == mon and r['记录类型'] == '入库'))
    if abs(act_in - d['本期入库金额（万元）']) > 0.05:
        T2_in.append((d['对账单号'], code, mon, act_in, d['本期入库金额（万元）'], R2(d['本期入库金额（万元）'] - act_in)))
    # 付款勾稽：付款审批单合计(实际) vs DZ付款(记录)
    act_pay = R2(sum(p['付款金额（万元）'] for p in payments
                     if p['供应商编码'] == code and p['付款日期'][:7] == mon))
    if abs(act_pay - d['本期付款金额（万元）']) > 0.05:
        T2_pay.append((d['对账单号'], code, mon, act_pay, d['本期付款金额（万元）'], R2(d['本期付款金额（万元）'] - act_pay)))
# 超付：按供应商×月，付款合计 vs 当月期初应付（=上期对账期末或OPEN）
for mon in PMONTHS:
    for s in SUPPLIERS:
        code = s[0]
        paid = R2(sum(p['付款金额（万元）'] for p in payments if p['供应商编码'] == code and p['付款日期'][:7] == mon))
        if mon == '2025-10':
            bal = s[3]
        elif mon == '2025-11':
            bal = oct_end[code]
        else:
            bal = nov_end[code]
        if paid - bal > 0.05:
            T2_over.append((mon, code, paid, bal, R2(paid - bal)))
# 未签认付款：11/12月付款关联的DZ未签认
for p in payments:
    mon = p['付款日期'][:7]
    if mon == '2025-11':
        dz = dz_map.get((p['供应商编码'], '2025-10'))
    elif mon == '2025-12':
        dz = dz_map.get((p['供应商编码'], '2025-11'))
    else:
        dz = None
    if dz and not dz['signed']:
        T2_unsigned_pay.append((p['付款单号'], p['供应商编码'], mon, p['关联对账单号']))
# T3 双人复核
T3_bad = []
for p in payments:
    rev = p['复核人']
    if not rev:
        T3_bad.append((p['付款单号'], p['供应商编码'], p['付款金额（万元）'], '复核人空缺'))
    elif rev == p['申请人（经办）']:
        T3_bad.append((p['付款单号'], p['供应商编码'], p['付款金额（万元）'], '复核人=经办人（自审）'))
# T4 时效
T4_before, T4_slow, T4_late = [], [], []
for p in payments:
    mon = p['付款日期'][:7]
    pay_d = dt.date.fromisoformat(p['付款日期'])
    appr_d = dt.date.fromisoformat(p['审批完成时间'])
    sub_d = dt.date.fromisoformat(p['申请提交时间'])
    if pay_d < appr_d:
        T4_before.append((p['付款单号'], p['供应商编码'], p['付款金额（万元）'], p['付款日期'], p['审批完成时间']))
    if wd_count(sub_d, appr_d) > APPR_WORKDAYS:
        T4_slow.append((p['付款单号'], p['供应商编码'], p['付款金额（万元）'], p['申请提交时间'], p['审批完成时间'], wd_count(sub_d, appr_d)))
    if mon in ('2025-11', '2025-12'):
        dzmon = '2025-10' if mon == '2025-11' else '2025-11'
        sd = dz_map[(p['供应商编码'], dzmon)]['sign_date']
        if sd:
            lag = (pay_d - dt.date.fromisoformat(sd)).days
            if lag > APPR_DAYS:
                T4_late.append((p['付款单号'], p['供应商编码'], p['付款金额（万元）'], sd, p['付款日期'], lag))
# T5 异常付款识别
T5_split, T5_dup, T5_acct, T5_ret = [], [], [], []
# 拆分：同供应商同日多笔、每笔<80万、合计≥80万、审批人均非总监
from collections import defaultdict
by_sd = defaultdict(list)
for p in payments:
    by_sd[(p['供应商编码'], p['付款日期'])].append(p)
for (code, dte), ps in by_sd.items():
    if len(ps) >= 2:
        tot = R2(sum(x['付款金额（万元）'] for x in ps))
        if tot >= SPLIT_LIMIT and all(x['付款金额（万元）'] < SPLIT_LIMIT for x in ps):
            T5_split.append((code, dte, [x['付款单号'] for x in ps], tot))
# 重复：同供应商同额、3日内、同关联单
by_amt = defaultdict(list)
for p in payments:
    by_amt[(p['供应商编码'], p['付款金额（万元）'], p['关联对账单号'])].append(p)
for k, ps in by_amt.items():
    if len(ps) >= 2:
        ps.sort(key=lambda x: x['付款日期'])
        for a, b in zip(ps, ps[1:]):
            if (dt.date.fromisoformat(b['付款日期']) - dt.date.fromisoformat(a['付款日期'])).days <= 3:
                T5_dup.append((k[0], k[1], k[2], a['付款单号'], b['付款单号'], a['付款日期'], b['付款日期']))
# 账户变更未复核：S07变更日2025-11-05后30日内付款且备注无账户核验
for p in payments:
    if p['供应商编码'] == 'S07':
        pd_ = dt.date.fromisoformat(p['付款日期'])
        chg = dt.date(2025, 11, 5)
        if chg <= pd_ <= chg + dt.timedelta(days=REVIEW_DAYS) and '账户一致性核验通过' not in p['备注']:
            T5_acct.append((p['付款单号'], p['付款日期'], p['付款金额（万元）'], p['收款账户（后4位）']))
# 退货未冲减：签收记录有退货但DZ退货=0
for (code, mon) in R_TURN:
    if (code, mon) in DZ_RETURN_UNRECORDED:
        dz = dz_map[(code, mon)]
        T5_ret.append((f'DZ-{mon.replace("-","")}-{code}', code, mon, R_TURN[(code, mon)], dz['rt']))

print('\n=== 测试结果 ===')
print('T1 勾稽差异:', T1_diffs)
print('T1 未签认:', T1_unsigned)
print('T2 入库差异:', T2_in)
print('T2 付款差异:', T2_pay)
print('T2 超付:', T2_over)
print('T2 未签认付款:', T2_unsigned_pay)
print('T3 复核缺陷:', T3_bad)
print('T4 先审后付:', T4_before)
print('T4 审批超期:', T4_slow)
print('T4 对账逾期:', T4_late)
print('T5 拆分:', T5_split)
print('T5 重复:', T5_dup)
print('T5 账户:', T5_acct)
print('T5 退货未冲减:', T5_ret)

# ============ 断言：缺陷清单符合设计 ============
assert len(dz_rows) == 36 and len(payments) == 38 and len(receipt_rows) > 100
assert len(T1_diffs) == 2 and len(T1_unsigned) == 2
assert len(T2_in) == 1 and len(T2_pay) == 1 and len(T2_over) == 3 and len(T2_unsigned_pay) == 1
assert len(T3_bad) == 5
assert len(T4_before) == 3 and len(T4_slow) == 4 and len(T4_late) == 3
assert len(T5_split) == 1 and len(T5_dup) == 1 and len(T5_acct) == 1 and len(T5_ret) == 1
# 超付金额核对
ov_map = {(m, c): v for m, c, _, _, v in T2_over}
assert abs(ov_map[('2025-11', 'S01')] - 7.0) < 0.05, ov_map
assert abs(ov_map[('2025-11', 'S09')] - 7.0) < 0.05, ov_map
assert abs(ov_map[('2025-12', 'S05')] - 60.0) < 0.05, ov_map

# ============ 写附件 ============
def save_wb(wb, fname):
    wb.save(os.path.join(ATT, fname))
    print('att done:', fname)

# 附件01 控制测试规则与样本口径
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '控制点与测试程序'
write_title(ws, f'{BRAND} · 附件01 供应商月结对账与付款审批控制测试规则（{TASK_NO} · 货期{PERIOD}）', 5)
ws.append([])
hdr = ['编号', '控制点/测试程序', '判定标准', '测试程序', '缺陷定性']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
CTRL_ROWS = [
 ('CTRL-01', '对账单编制与签认控制', '月结对账单须含期初应付/本期入库/本期退货/本期付款/期末应付五要素，勾稽式成立：期末应付=期初应付+本期入库-本期退货-本期付款（差异≤0.05万）；供应商签认后方可作为付款依据', 'T1：36期对账单全检，逐期复算勾稽式并核验签认状态', '勾稽差错或未签认即付款→对账缺陷'),
 ('CTRL-02', '三单勾稽控制', '①对账单本期入库金额=入库签收记录同供应商同期入库合计；②对账单本期付款金额=付款审批单同供应商同期已付合计；③付款金额≤所结余额（10月≤期初应付OPEN-20250930；11月≤DZ-10月期末应付；12月≤DZ-11月期末应付）', 'T2：36期对账单×付款审批单38笔×签收记录全量勾稽', '三单不符或超付→勾稽缺陷'),
 ('CTRL-03', '付款双人复核控制', '付款审批须由结算经办提交、结算复核复核；复核人不得为空且不得与经办人为同一人；复核留痕（复核人/时间/结论）', 'T3：付款审批单38笔全检，逐笔核验复核人存在性与独立性', '复核缺失或自审→复核缺陷'),
 ('CTRL-04', '付款时序与时效控制', '①先审后付：付款日期≥审批完成日期；②审批环节用时（申请提交→审批完成）≤5个工作日；③对账确认后15个自然日内完成付款（10月付款对应期初余额不适用对账时效）', 'T4：38笔付款审批单全检，复算三项时效指标', '先审后付/审批超期/对账逾期→时效缺陷'),
 ('CTRL-05', '异常付款识别控制', '①单笔≥80万或同日同供应商拆分合计≥80万须总监审批；②收款账户变更后30日内付款须账户一致性复核；③同额同户同关联单3日内重复付款须拦截；④退货须在对账单冲减后方可按净额付款', 'T5：38笔付款审批单+36期对账单+签收退货记录全量扫描', '拆分绕过/重复/账户未核/退货未冲减→异常付款'),
]
for r in CTRL_ROWS: ws.append(list(r))
autowidth(ws, [9, 22, 80, 40, 30]); wrap_all(ws, ws.max_row - len(CTRL_ROWS) + 1)
ws2 = wb.create_sheet('样本量与置信度口径')
ws2.append(['项目', '口径', '说明']); style_header(ws2, 1, 3)
for a, b, c in [
 ('测试总体', '对账单36期（12家×3月）；付款审批单38笔；入库签收记录明细按供应商×月汇总36格', f'测试编号{TASK_NO}，货期{PERIOD}，付款窗口同货期'),
 ('样本量确定', '小总体全检：付款审批单N=38笔，按95%置信度/10%可容忍偏差率公式n₀=z²pq/e²=3.84×0.25/0.01≈96>N，有限总体修正n≈27<N；因付款属资金关键控制且总体仅38笔，全检成本可接受，选择全检n=38，置信度口径=100%（等效精确推断）', '对账单36期与签收汇总36格同为全检'),
 ('抽样公式验证', 'n₀=⌈1.96²×0.5×0.5/0.10²⌉=96；FPC修正n=n₀/(1+(n₀-1)/N)=96/(1+95/38)≈27<38→全检', '若按27笔抽样将漏检非样本缺陷，故全检'),
 ('执行口径', 'T1/T2/T5为全量扫描（对账勾稽、三单勾稽、异常识别）；T3/T4对38笔付款审批单逐笔执行', '复核执行率=复核合规笔数/38笔'),
 ('金额单位', '万元（保留2位小数）；工作日=周一至周五', '差异容差≤0.05万视为一致'),
]: ws2.append([a, b, c])
autowidth(ws2, [16, 100, 50]); wrap_all(ws2, 2)
ws3 = wb.create_sheet('缺陷定级与整改')
ws3.append(['定级', '判定标准', '整改时限', '责任人', '复核人']); style_header(ws3, 1, 5)
for a, b, c, d, e in [
 ('重大缺陷', '直接导致或可能导致资金损失≥50万；绕过关键审批控制（拆分付款绕过总监审批、先审后付）；重复付款等直接资金风险', '15个自然日内整改完成并复核', '供应链经理/财务共享中心负责人', '内审经理/财务总监'),
 ('重要缺陷', '控制执行存在偏差、未直接造成资金损失但存在损失风险敞口（账户变更未复核、超付<50万、未签认即付款、对账勾稽差错）', '30个自然日内整改完成并复核', '结算主管/采购经理', '供应链经理'),
 ('一般缺陷', '执行瑕疵、影响有限（审批时效超期、对账逾期、退货未冲减金额较小）', '60个自然日内整改完成', '结算专员/仓储主管', '结算主管'),
]: ws3.append([a, b, c, d, e])
autowidth(ws3, [10, 80, 26, 30, 22]); wrap_all(ws3, 2)
ws4 = wb.create_sheet('复核链')
ws4.append(['节点', '角色', '职责', '时限']); style_header(ws4, 1, 4)
for row in [
 ('N1', '内审执行人', '测试执行与缺陷登记（本报告）', '2026-01-15前'),
 ('N2', '内审经理', '复核测试程序执行与缺陷定级', '2026-01-20前'),
 ('N3', '财务负责人', '确认资金影响金额与整改要求', '2026-01-25前'),
 ('N4', '供应链总监', '整改方案审批与资源协调', '2026-02-05前'),
 ('N5', '治理层/审计委员会', '测试结论与整改验收', '2026-03-31前'),
]: ws4.append(list(row))
autowidth(ws4, [8, 20, 50, 14]); wrap_all(ws4, 2)
wb.save(os.path.join(ATT, '附件01_控制测试规则与样本口径.xlsx')); print('att01 done')

# 附件02 供应商月结对账单台账
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '月结对账单台账'
write_title(ws, f'{BRAND} · 附件02 供应商月结对账单台账（{len(dz_rows)}期 · 12家×3月 · 货期{PERIOD}）', 11)
ws.append([])
hdr = ['对账单号', '供应商编码', '供应商名称', '对账期间', '期初应付（万元）', '本期入库金额（万元）',
       '本期退货金额（万元）', '本期付款金额（万元）', '期末应付（万元）', '供应商签认', '签认日期']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for d in dz_rows:
    ws.append([d[k] for k in hdr])
ws.append(['备注列见各行备注；期初应付=上期对账单期末应付滚存，2025-10期初=2025-09-30期初余额OPEN-20250930', '', '', '', '', '', '', '', '', '', ''])
autowidth(ws, [16, 10, 20, 10, 13, 15, 14, 15, 13, 10, 12]); wrap_all(ws, ws.max_row - len(dz_rows))
ws2 = wb.create_sheet('期初余额与滚存说明')
ws2.append(['项目', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('期初余额', f'2025-09-30期初应付合计={R2(sum(s[3] for s in SUPPLIERS))}万元（OPEN-20250930），作为2025-10月对账单期初应付'),
 ('滚存规则', '期末应付=期初应付+本期入库-本期退货-本期付款；下期对账单期初应付=上期对账单期末应付'),
 ('年末应付', f'2025-12月对账单期末应付合计={R2(sum(dec_end.values()))}万元（年末应付账款，2026-01支付不在本测试范围）'),
 ('签认口径', '对账单经供应商签认确认后作为付款依据；签认日期为次月5日前后'),
]: ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_供应商月结对账单台账.xlsx')); print('att02 done')

# 附件03 入库签收记录台账
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '入库签收记录'
write_title(ws, f'{BRAND} · 附件03 入库签收记录台账（{len(receipt_rows)}行 · 入库/退货分列 · 货期{PERIOD}）', 11)
ws.append([])
hdr3 = ['收货单号', '供应商编码', '供应商名称', '入库日期', '采购订单号', '物料/品类',
        '数量（件）', '单价（元/件）', '金额（万元）', '记录类型', '签收人']
ws.append(hdr3); style_header(ws, ws.max_row, len(hdr3))
for r in receipt_rows:
    ws.append([r[k] for k in hdr3])
ws.append(['合计：入库记录金额合计=各供应商各月R_IN口径；退货记录单独列示', '', '', '', '', '', '', '', '', '', ''])
autowidth(ws, [20, 10, 20, 12, 20, 14, 11, 12, 12, 9, 12]); wrap_all(ws, ws.max_row - len(receipt_rows))
ws2 = wb.create_sheet('供应商×月汇总')
ws2.append(['供应商编码', '供应商名称', '期间', '入库金额合计（万元）', '退货金额合计（万元）', '净额（万元）']); style_header(ws2, 1, 6)
for s in SUPPLIERS:
    code = s[0]
    for mon_i, mon in enumerate(PMONTHS):
        tin = R2(sum(r['金额（万元）'] for r in receipt_rows if r['供应商编码'] == code and r['入库日期'][:7] == mon and r['记录类型'] == '入库'))
        trt = R2(sum(r['金额（万元）'] for r in receipt_rows if r['供应商编码'] == code and r['入库日期'][:7] == mon and r['记录类型'] == '退货'))
        ws2.append([code, s[1], mon, tin, trt, R2(tin - trt)])
autowidth(ws2, [10, 22, 10, 18, 18, 14]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_入库签收记录台账.xlsx')); print('att03 done')

# 附件04 付款审批单台账
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '付款审批单台账'
write_title(ws, f'{BRAND} · 附件04 付款审批单台账（{len(payments)}笔 · 付款窗口{PERIOD}）', 14)
ws.append([])
hdr4 = ['付款单号', '供应商编码', '供应商名称', '付款日期', '付款金额（万元）', '关联对账单号',
        '申请人（经办）', '复核人', '申请提交时间', '审批完成时间', '审批人', '收款账户（后4位）',
        '付款方式', '状态', '备注']
# 按付款日期排序输出
pay_sorted = sorted(payments, key=lambda p: (p['付款日期'], p['付款单号']))
for p in pay_sorted:
    ws.append([p[k] for k in hdr4])
ws.append([f'合计：付款{len(pay_sorted)}笔，金额合计{R2(sum(p["付款金额（万元）"] for p in pay_sorted))}万元', '', '', '', '', '', '', '', '', '', '', '', '', '', ''])
autowidth(ws, [15, 10, 20, 12, 14, 16, 12, 10, 14, 14, 10, 14, 10, 8, 46]); wrap_all(ws, ws.max_row - len(pay_sorted))
ws2 = wb.create_sheet('审批层级规则')
ws2.append(['项目', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('审批分级', f'单笔付款≥{SPLIT_LIMIT:.0f}万→财务总监审批；单笔<{SPLIT_LIMIT:.0f}万→财务经理审批'),
 ('拆分识别', f'同日同供应商多笔付款合计≥{SPLIT_LIMIT:.0f}万视同单笔，须按总监级审批；拆分绕过按CTRL-05判异常'),
 ('先审后付', '付款日期不得早于审批完成日期；审批完成后方可发起付款'),
 ('复核要求', '结算经办提交、结算复核复核，复核人≠经办人，复核留痕可回溯'),
 ('账户管理', '收款账户以供应商档案为准；账户变更后30日内付款须账户一致性复核'),
]: ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_付款审批单台账.xlsx')); print('att04 done')

# 附件05 供应商档案与账户变更台账
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '供应商档案'
write_title(ws, f'{BRAND} · 附件05 供应商档案与收款账户台账（12家 · 账户变更见变更记录）', 9)
ws.append([])
hdr5 = ['供应商编码', '供应商名称', '类别', '风险等级', '主供品类', '单笔审批限额（万元）',
        '收款账户（后4位）', '账户变更记录', '合作状态']
ws.append(hdr5); style_header(ws, ws.max_row, len(hdr5))
for s in SUPPLIERS:
    code, name, cat, ob, acct, chg = s
    ws.append([code, name, cat + '类', {'A': '高', 'B': '中', 'C': '低'}[cat], CAT_ITEM[code],
               SPLIT_LIMIT, acct, (f'{chg}变更（原{acct}→新{NEW_ACCT[code]}）' if chg else '无变更'), '正常合作'])
autowidth(ws, [10, 22, 8, 10, 16, 18, 14, 30, 10]); wrap_all(ws, ws.max_row - len(SUPPLIERS))
ws2 = wb.create_sheet('账户变更台账')
ws2.append(['变更单号', '供应商编码', '供应商名称', '变更类型', '变更日期', '原账户后4位', '新账户后4位', '变更原因', '复核状态']); style_header(ws2, 1, 9)
ws2.append(['ACCT-202511-01', 'S07', '美护世家化妆品有限公司', '基本存款账户变更', '2025-11-05', '3317', '7742', '供应商财务主体调整', '待首笔付款账户一致性复核'])
autowidth(ws2, [14, 10, 22, 18, 12, 12, 12, 20, 26]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_供应商档案与账户变更台账.xlsx')); print('att05 done')

# ============ 交付物：执行测试报告 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '测试概况与结论'
write_title(ws, f'{BRAND} · 供应商月结对账与付款审批执行测试报告（{TASK_NO} · 货期{PERIOD} · 依据附件01 CTRL-01~05）', 2)
ws.append([])
for a, b in [
 ('测试范围', f'12家供应商（A类高风险4家/B类中风险5家/C类低风险3家）{PERIOD}月结对账单36期、付款审批单{len(payments)}笔、入库签收记录{len(receipt_rows)}行'),
 ('测试方法', 'T1对账勾稽与签认全检/T2三单勾稽全检/T3双人复核全检/T4付款时序时效全检/T5异常付款全量扫描；样本口径=小总体全检（置信度100%等效口径）'),
 ('总体测试', f'对账单36期、付款审批单{len(payments)}笔、供应商×月签收汇总36格，全部执行测试'),
 ('缺陷汇总', '重大缺陷2项、重要缺陷10项、一般缺陷4项（共16项，详见缺陷定级与整改建议表）'),
 ('资金影响', f'超付/异常付款合计约{R2(sum(v for *_, v in T2_over) + 8.0 + 6.2)}万元（超付{R2(sum(v for *_, v in T2_over))}万+退货未冲减8.0万+入库多记6.2万）；对账单年末应付虚增12.6万（DZ-202512-S03勾稽差错）'),
 ('测试结论', 'CTRL-01~05整体执行存在重大缺陷：付款审批环节双人复核执行率86.8%（33/38）、先审后付违规3笔、拆分付款绕过总监审批1起、重复付款1起60万、收款账户变更未复核1起；建议按重大/重要/一般分级限期整改并复核'),
]: ws.append([a, b])
style_header(ws, 2, 2); autowidth(ws, [14, 120]); wrap_all(ws, 3)

ws = wb.create_sheet('T1对账勾稽与签认')
ws.append(['对账单号', '供应商', '期间', '公式期末=期初+入库-退货-付款', '记录期末', '差异', '签认', '判定']); style_header(ws, 1, 8)
n_diff = n_unsign = 0
for d in dz_rows:
    formula = R2(d['期初应付（万元）'] + d['本期入库金额（万元）'] - d['本期退货金额（万元）'] - d['本期付款金额（万元）'])
    diff = R2(d['期末应付（万元）'] - formula)
    bad = abs(diff) > 0.05 or d['供应商签认'] == '未签认'
    if abs(diff) > 0.05: n_diff += 1
    if d['供应商签认'] == '未签认': n_unsign += 1
    ws.append([d['对账单号'], d['供应商编码'], d['对账期间'], formula, d['期末应付（万元）'], diff,
               d['供应商签认'], '异常' if bad else '正常'])
ws.append([f'合计：{len(dz_rows)}期；勾稽差错{n_diff}期；未签认{n_unsign}期', '', '', '', '', '', '', ''])
autowidth(ws, [16, 9, 9, 18, 12, 10, 9, 8]); wrap_all(ws, 2)

ws = wb.create_sheet('T2三单勾稽')
ws.append(['勾稽项', '明细', '结果']); style_header(ws, 1, 3)
for a, b in [
 ('入库勾稽', f'36期对账单本期入库 vs 签收记录入库合计：差异1期——DZ-202510-S05记录81.2万 vs 签收合计75.0万，差+6.2万（多记）'),
 ('付款勾稽', f'36期对账单本期付款 vs 付款审批单合计：差异1期——DZ-202511-S04记录165.0万 vs 审批单合计145.0万，差+20.0万（多记）'),
 ('超付核查', f'按供应商×月付款合计 vs 当月应付余额：超付3笔——PAY-202511-01/02（S01）合计157.0万 vs DZ-202510-S01期末150.0万超7.0万；PAY-202511-10（S09）52.0万 vs DZ-202510-S09期末45.0万超7.0万；PAY-202512-05/06（S05）合计120.0万 vs DZ-202511-S05期末60.0万超60.0万'),
 ('未签认付款', '1笔——PAY-202512-11（S10）26.0万以未签认的DZ-202511-S10为付款依据'),
 ('勾稽结论', '三单勾稽存在4类差异：入库多记6.2万、付款多记20.0万、超付3笔合计74.0万、未签认付款1笔'),
]: ws.append([a, b, '差异' if '差异' in a or '超付' in a or '未签认' in a else '—'])
autowidth(ws, [12, 110, 8]); wrap_all(ws, 2)

ws = wb.create_sheet('T3双人复核')
hdr = ['付款单号', '供应商', '金额（万元）', '经办人', '复核人', '判定']
ws.append(hdr); style_header(ws, 1, len(hdr))
for p in sorted(payments, key=lambda x: x['付款单号']):
    bad = p['复核人'] == '' or p['复核人'] == p['申请人（经办）']
    ws.append([p['付款单号'], p['供应商编码'], p['付款金额（万元）'], p['申请人（经办）'], p['复核人'] or '（空缺）',
               '缺陷' if bad else '合规'])
ws.append([f'合计：{len(payments)}笔；复核合规{len(payments)-len(T3_bad)}笔；复核缺陷{len(T3_bad)}笔；执行率={R2((len(payments)-len(T3_bad))/len(payments)*100)}%', '', '', '', '', ''])
autowidth(ws, [15, 9, 13, 10, 10, 8]); wrap_all(ws, 2)

ws = wb.create_sheet('T4付款时效')
ws.append(['时效指标', '口径', '合规数', '违规数', '违规明细']); style_header(ws, 1, 5)
for a, b, ok, bad, det in [
 ('先审后付', '付款日期≥审批完成日期', len(payments) - len(T4_before), len(T4_before),
  '；'.join(f"{x[0]}({x[1]})付{x[3]}<审{x[4]}" for x in T4_before)),
 ('审批时效', f'申请提交→审批完成≤{APPR_WORKDAYS}个工作日', len(payments) - len(T4_slow), len(T4_slow),
  '；'.join(f"{x[0]}({x[1]}){x[5]}工作日" for x in T4_slow)),
 ('对账付款时效', f'对账签认→付款≤{APPR_DAYS}自然日（11/12月26笔口径）', 26 - len(T4_late), len(T4_late),
  '；'.join(f"{x[0]}({x[1]})签{x[3]}付{x[4]}={x[5]}天" for x in T4_late)),
]: ws.append([a, b, ok, bad, det])
autowidth(ws, [14, 40, 10, 10, 90]); wrap_all(ws, 2)

ws = wb.create_sheet('T5异常付款识别')
ws.append(['异常类型', '明细', '金额影响（万元）', '判定']); style_header(ws, 1, 4)
for a, b, c, d in [
 ('拆分付款绕过审批', f"{T5_split[0][0]} {T5_split[0][1]}：{T5_split[0][2]}两笔合计{T5_split[0][3]}万，同日同供应商、每笔<80万、合计≥80万未升级总监审批", T5_split[0][3], '重大'),
 ('重复付款', f"{T5_dup[0][0]}：{T5_dup[0][3]}与{T5_dup[0][4]}同额{T5_dup[0][1]}万（{T5_dup[0][2]}），{T5_dup[0][5]}与{T5_dup[0][6]}相隔1日", T5_dup[0][1], '重大'),
 ('账户变更未复核', f"{T5_acct[0][0]}（S07）：收款账户2025-11-05变更（3317→7742），首笔付款{T5_acct[0][1]}金额{T5_acct[0][2]}万未见账户一致性核验", '', '重要'),
 ('超付（对账应付余额）', 'S01超7.0万+S09超7.0万+S05超60.0万=74.0万（详见T2）', 74.0, '重大/重要分列'),
 ('退货未冲减', f"DZ-202511-S06：签收记录退货8.0万未在对账单冲减，12月按虚增应付42.0万付款（应为34.0万）", 8.0, '重要'),
 ('入库多记', 'DZ-202510-S05入库记录81.2万 vs 签收合计75.0万，致11月多付6.2万', 6.2, '重要'),
 ('付款多记', 'DZ-202511-S04付款记录165.0万 vs 审批单合计145.0万，供应商累计少付20.0万（年末应付虚减）', -20.0, '重要'),
]: ws.append([a, b, c, d])
autowidth(ws, [16, 100, 16, 14]); wrap_all(ws, 2)

ws = wb.create_sheet('缺陷定级与整改建议')
ws.append(['缺陷编号', '缺陷描述', '关联控制', '定级', '整改措施', '责任人', '整改时限', '复核人']); style_header(ws, 1, 8)
DEFECTS = [
 ('D-01', 'S01 2025-11-12同日两笔付款78.0+79.0=157.0万结算DZ-202510-S01（期末应付150.0万），拆分绕过总监审批且超付7.0万', 'CTRL-02/05', '重大',
  '①追回超付7.0万或抵减年末应付；②建立同日同供应商拆分识别规则并系统拦截；③补充总监审批', '供应链经理/财务共享中心', '15日', '内审经理'),
 ('D-02', 'S05 2025-12两笔同额60.0万付款（PAY-202512-05/06）结算DZ-202511-S05（期末应付60.0万），疑似重复付款超付60.0万', 'CTRL-02/05', '重大',
  '①核实并追回重复支付60.0万；②付款指令双人核验+银行回单比对；③系统增加同额同户同日拦截', '财务共享中心', '15日', '内审经理'),
 ('D-03', 'PAY-202512-01（S01）付款日12-09早于审批完成12-11，先审后付', 'CTRL-04', '重要',
  '①系统强制审批完成后方可付款；②追查该笔审批绕过原因；③复核同类付款', '结算主管', '30日', '供应链经理'),
 ('D-04', 'PAY-202511-09（S08）付款日11-10早于审批完成11-12，先审后付', 'CTRL-04', '重要', '同D-03', '结算主管', '30日', '供应链经理'),
 ('D-05', 'PAY-202510-09（S09）付款日10-09早于审批完成10-10，先审后付', 'CTRL-04', '重要', '同D-03', '结算主管', '30日', '供应链经理'),
 ('D-06', 'S07收款账户2025-11-05变更后首笔付款PAY-202511-08（90.0万）未做账户一致性复核', 'CTRL-05', '重要',
  '①账户变更后首笔付款强制财务复核账户一致性；②补做该笔账户核验并留痕；③排查其他变更账户付款', '财务共享中心', '30日', '供应链经理'),
 ('D-07', 'DZ-202510-S05入库金额记录81.2万 vs 签收合计75.0万，多记6.2万致11月多付6.2万', 'CTRL-02', '重要',
  '①更正对账单入库金额并追溯多付6.2万；②入库金额以签收记录系统自动带出，禁止手工改数', '采购经理/仓储主管', '30日', '供应链经理'),
 ('D-08', 'DZ-202511-S04付款金额记录165.0万 vs 审批单合计145.0万，多记20.0万致供应商累计少付20.0万', 'CTRL-02', '重要',
  '①更正对账单付款金额并补付差额20.0万；②对账付款金额与付款审批单系统勾稽', '结算主管', '30日', '供应链经理'),
 ('D-09', 'DZ-202512-S03期末应付记录132.6万 vs 勾稽值120.0万，差错12.6万（年末应付虚增）', 'CTRL-01', '重要',
  '①更正期末应付为120.0万；②复核该供应商年末应付与1月付款计划', '结算主管', '30日', '供应链经理'),
 ('D-10', 'DZ-202510-S08期末应付记录51.6万 vs 勾稽值60.0万，差错-8.4万致11月少付8.4万', 'CTRL-01', '重要',
  '①更正期末应付并补付差额8.4万；②期末应付系统自动计算禁止手工覆盖', '结算主管', '30日', '供应链经理'),
 ('D-11', 'PAY-202512-11（S10）以未签认的DZ-202511-S10为付款依据付款26.0万', 'CTRL-01/02', '重要',
  '①未签认对账单不得付款，系统拦截；②补签认或退回重对；③复核S10往来余额', '结算主管', '30日', '供应链经理'),
 ('D-12', '双人复核缺陷5笔：PAY-202510-02/03、PAY-202511-12复核人=经办人（自审）；PAY-202511-06、PAY-202512-11复核人空缺', 'CTRL-03', '重要',
  '①复核人独立性系统校验（复核人≠经办人）；②补复核并留痕；③复核岗人员调整', '结算主管', '30日', '供应链经理'),
 ('D-13', 'DZ-202511-S06退货8.0万未在对账单冲减，12月按虚增应付42.0万付款（应为34.0万）', 'CTRL-02/05', '一般',
  '①退货单与对账单系统联动冲减；②追回多付8.0万或抵减年末应付', '仓储主管/结算专员', '60日', '结算主管'),
 ('D-14', '审批时效超期4笔：PAY-202510-01（S01）、PAY-202510-12（S12）、PAY-202511-04（S03）、PAY-202512-07（S06）审批用时>5个工作日', 'CTRL-04', '一般',
  '①审批时效预警；②分析超期原因（金额大/单据缺失）', '结算专员', '60日', '结算主管'),
 ('D-15', '对账确认后超15自然日付款3笔：PAY-202511-03、PAY-202512-08、PAY-202512-13', 'CTRL-04', '一般',
  '①付款计划与对账签认日联动提醒；②超期付款说明原因', '采购经理', '60日', '供应链经理'),
 ('D-16', 'DZ-202512-S02年末应付未签认（未确认余额挂账）', 'CTRL-01', '一般',
  '①年末未签认对账单限期补签认；②未签认余额单独披露', '结算专员', '60日', '结算主管'),
]
for r in DEFECTS: ws.append(list(r))
autowidth(ws, [9, 80, 12, 8, 50, 18, 10, 10]); wrap_all(ws, ws.max_row - len(DEFECTS))

ws = wb.create_sheet('口径与复核说明')
ws.append(['说明项', '内容']); style_header(ws, 1, 2)
for a, b in [
 ('口径复算', f'对账单36期=12家×3月；付款审批单{len(payments)}笔=12家×3月+S01拆分1笔+S05重复1笔；签收记录{len(receipt_rows)}行；全部由附件01~05按CTRL-01~05复算'),
 ('样本量口径', '小总体全检：付款审批单N=38，95%置信度/10%TDR公式n≈27<N，因资金关键控制全检n=38（置信度100%等效）；对账单36期与签收汇总36格全检'),
 ('关键结果', f'T1勾稽差错2期+未签认2期；T2入库差异1期+付款差异1期+超付3笔74.0万+未签认付款1笔；T3复核缺陷5笔执行率86.8%；T4先审后付3笔+审批超期4笔+对账逾期3笔；T5拆分1起+重复1起+账户未复核1起+退货未冲减1期'),
 ('资金影响', f'超付合计74.0万（S01 7.0+S09 7.0+S05 60.0）+退货未冲减多付8.0万+入库多记多付6.2万≈88.2万；供应商少付20.0万（S04付款多记）；年末应付虚增12.6万（S03勾稽差错）'),
 ('复核链', '内审执行人测试→内审经理复核定级→财务负责人确认资金影响→供应链总监审批整改→治理层验收（附件01 N1~N5）'),
 ('口径区分', '本测试为供应商月结对账与付款审批执行测试（对账/签收/付款三单勾稽+双人复核+时效+异常识别），与采购三单匹配测试（PO/入库/发票）属不同控制域'),
]: ws.append([a, b])
autowidth(ws, [14, 120]); wrap_all(ws, 2)
wb.save(os.path.join(DEL, '供应商月结对账与付款审批执行测试报告.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = OrderedDict([
 ('task_no', TASK_NO), ('period', PERIOD), ('suppliers', OrderedDict([('n', len(SUPPLIERS)),
                            ('by_cat', {c: sum(1 for s in SUPPLIERS if s[2] == c) for c in 'ABC'})])),
 ('open_bal_total', R2(sum(s[3] for s in SUPPLIERS))),
 ('dz', OrderedDict([('n', len(dz_rows)),
                     ('t1_diff', len(T1_diffs)), ('t1_unsigned', len(T1_unsigned)),
                     ('end_by_sup', {m: {c: (oct_end if m == '2025-10' else nov_end if m == '2025-11' else dec_end)[c] for c in sorted(oct_end)} for m in PMONTHS})])),
 ('payments', OrderedDict([('n', len(payments)),
                           ('total_amt', R2(sum(p['付款金额（万元）'] for p in payments))),
                           ('by_month', {m: R2(sum(p['付款金额（万元）'] for p in payments if p['付款日期'][:7] == m)) for m in PMONTHS})])),
 ('receipts', OrderedDict([('rows', len(receipt_rows)),
                           ('in_total', R2(sum(r['金额（万元）'] for r in receipt_rows if r['记录类型'] == '入库'))),
                           ('rt_total', R2(sum(r['金额（万元）'] for r in receipt_rows if r['记录类型'] == '退货')))])),
 ('tests', OrderedDict([
    ('T1', OrderedDict([('diff_n', len(T1_diffs)), ('unsigned_n', len(T1_unsigned)),
                        ('diff_detail', T1_diffs), ('unsigned_detail', T1_unsigned)])),
    ('T2', OrderedDict([('in_diff', T2_in), ('pay_diff', T2_pay), ('over', T2_over), ('unsigned_pay', T2_unsigned_pay)])),
    ('T3', OrderedDict([('bad', T3_bad), ('exec_rate', R2((len(payments) - len(T3_bad)) / len(payments) * 100))])),
    ('T4', OrderedDict([('before', T4_before), ('slow', T4_slow), ('late', T4_late)])),
    ('T5', OrderedDict([('split', T5_split), ('dup', T5_dup), ('acct', T5_acct), ('ret', T5_ret)])),
 ])),
 ('defects', OrderedDict([('major', sum(1 for d in DEFECTS if d[3] == '重大')),
                          ('important', sum(1 for d in DEFECTS if d[3] == '重要')),
                          ('general', sum(1 for d in DEFECTS if d[3] == '一般')),
                          ('total', len(DEFECTS))])),
 ('fund_impact', OrderedDict([('overpay', R2(sum(v for *_, v in T2_over))),
                              ('ret_unrecorded', 8.0), ('in_over', 6.2),
                              ('supplier_underpaid', 20.0), ('dec_end_over', 12.6)])),
 ('closure', '对账36期勾稽差错2+未签认2；付款38笔复核缺陷5执行率86.8%；先审后付3+审批超期4+对账逾期3；拆分1+重复1+账户未复核1+退货未冲减1；超付74.0万'),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done')
