#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057337400217398 · 内部控制与审计工作流/抽取控制测试样本
场景：内部审计部2025年度审计进入控制测试阶段，须对5项关键控制从测试总体
（2025-01-01~2025-10-31）中按SM-R01~06规则确定样本量并系统抽样，输出
《控制测试样本与测试结果报告》。基准日2025-11-01，审计任务编号AUD-2025-IC-07。

抽样规则（附件03）：
- SM-R01 总体=测试期内该控制覆盖的全部记录，剔除状态∈{已作废,已冲正}
- SM-R02 n=⌈ln(0.05)/ln(1-TDR)⌉，置信度95%预期偏差0；TDR按重要性：重大5%/重要7%/一般10%；
  若有效总体N<n则全查
- SM-R03 系统抽样：总体按"业务日期+单据编号"升序；k=⌊N/n⌋；
  起点p=(任务编号数字和 mod k)+1；样本位置=p-1+jk（j=0,1,...直至<N）
- SM-R04 偏差判定按附件02逐控制标准
- SM-R05 结论：偏差率>TDR→控制无效；偏差率≤TDR且偏差≥1→基本有效（建议扩样复核）；0→有效

生成 attachments(4份xlsx) + deliverables + tmp/derived.json。
"""
import json, os, sys, math, random
from datetime import date, timedelta
from collections import Counter
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave73_common as W
import openpyxl

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)
style_sheet = W.style_sheet
r2 = W.r2

ASOF = '2025-11-01'
TASK_NO = 'AUD-2025-IC-07'
SEED = sum(int(ch) for ch in TASK_NO if ch.isdigit())   # 2+0+2+5+0+7=16
print('seed(任务编号数字和):', SEED)
random.seed(20251101)

D0, D1 = date(2025, 1, 2), date(2025, 10, 31)
BD = []
_d = D0
while _d <= D1:
    if _d.weekday() < 5:
        BD.append(_d)
    _d += timedelta(days=1)

def biz_dates(n):
    """n笔交易的业务日期：均匀覆盖测试期（同日多笔按单据编号排序），全部落在2025-01~10"""
    return [BD[min(len(BD)-1, i*len(BD)//n)] for i in range(n)]

APPLICANTS = ['赵鹏','孙立','陈默','高翔','林悦','罗一','吴桐','郑楠','周婷','刘洋','王强','张敏']
REVIEWERS = {'专员': ['钱进','孙俪','郑好','周明'], '主管': ['赵主管','钱主管','孙主管'],
             '总监': ['品牌总监-林悦','运营总监-陈默'], 'CFO': ['CFO-周婷']}
SUPPLIERS = ['宁波恒源婴童用品','慈溪婴贝实业','义乌小小优品','杭州棉朵纺织','绍兴康贝制品',
             '金华童悦家居','宁波海婴日化','温州安可辅食']
CHANNELS = ['Amazon US','Amazon EU','独立站','TikTok Shop','Mercado Libre','天猫国际']
EXP_TYPES = ['办公用品','差旅费','样品费','会展费','咨询费','软件服务费','培训费']

# ============ 控制定义 ============
# (控制编号, 控制名称, 重要性, TDR, 总体表名, 总行数含作废, 偏差规则引用)
CONTROLS = [
 ('CT-A','供应商付款审批（PM-01）','重大',0.05,'付款审批单',240),
 ('CT-B','退款审批（OR-02）','重大',0.05,'退款审批单',180),
 ('CT-C','促销折扣审批（OP-01）','重要',0.07,'促销折扣审批单',150),
 ('CT-D','平台结算差异处理（OR-03）','重要',0.07,'结算差异处理单',480),
 ('CT-E','期间费用报销审批（PM-04）','一般',0.10,'期间费用报销单',25),
]

def n_target(tdr):
    return math.ceil(math.log(1-0.95)/math.log(1-tdr))
for cid, name, imp, tdr, sheet, n in CONTROLS:
    print(cid, imp, 'TDR', tdr, 'n=', n_target(tdr), 'N=', n)

# ============ 生成总体数据（含偏差植入） ============
def gen_payments():
    """付款审批单：单据编号/业务日期/申请人/金额USD/供应商/复核人/复核级别/状态
    偏差(附件02 CT-A)：①复核人空 ②复核人=申请人 ③金额≥10000且复核级别=专员
    正常行约束：复核人非空且≠申请人；级别=专员时金额<10000"""
    rows = []
    dates = biz_dates(240)
    dev_plan = {15:('empty',''), 60:('same',''), 120:('level','专员'),
                180:('empty',''), 210:('same',''), 225:('level','专员')}
    void_idx = {30, 95, 150}
    for idx in range(240):
        app = random.choice(APPLICANTS)
        status = '已作废' if idx in void_idx and idx % 2 == 0 else ('已冲正' if idx in void_idx else '正常')
        if idx in dev_plan and status == '正常':
            kind, _ = dev_plan[idx]
            if kind == 'empty':
                rev, lvl, amt = '', '', round(random.uniform(800, 48000), 2)
            elif kind == 'same':
                rev, lvl = app, random.choice(['专员','主管'])
                amt = round(random.uniform(800, 48000), 2)
                if lvl == '专员': amt = round(random.uniform(800, 9999), 2)  # 避免③叠加? 不，允许叠加——但为清晰单原因，限制<10000
            else:  # level: ≥10000但级别=专员
                rev, lvl, amt = random.choice(REVIEWERS['专员']), '专员', round(random.uniform(10000, 48000), 2)
        else:
            lvl = random.choice(['专员','专员','主管','总监'])
            rev = random.choice(REVIEWERS[lvl])
            if lvl == '专员':
                amt = round(random.uniform(800, 9999), 2)
            else:
                amt = round(random.uniform(800, 48000), 2)
        rows.append(dict(date=dates[idx], no=f'PAY-2025-{idx+1:04d}', app=app,
                         amt=amt, sup=random.choice(SUPPLIERS), rev=rev, lvl=lvl, status=status))
    return rows

def gen_refunds():
    """退款审批单：退款单号/业务日期/订单号/退款金额USD/申请人/审批人/审批级别/状态
    偏差(CT-B)：①金额≥500且审批级别=专员 ②审批人空"""
    rows = []
    dates = biz_dates(180)
    dev_plan = {20:('level','专员'), 55:('empty',''), 100:('level','专员'),
                140:('level','专员'), 165:('empty','')}
    void_idx = {40, 110}
    for idx in range(180):
        app = random.choice(APPLICANTS)
        status = '已作废' if idx in void_idx and idx % 2 == 0 else ('已冲正' if idx in void_idx else '正常')
        if idx in dev_plan and status == '正常':
            kind, _ = dev_plan[idx]
            if kind == 'empty':
                rev, lvl, amt = '', '', round(random.uniform(15, 1200), 2)
            else:  # level: ≥500但级别=专员
                rev, lvl = random.choice(REVIEWERS['专员']), '专员'
                amt = round(random.uniform(500, 1200), 2)
        else:
            lvl = random.choice(['专员','专员','主管','总监'])
            rev = random.choice(REVIEWERS[lvl])
            if lvl == '专员':
                amt = round(random.uniform(15, 499), 2)
            else:
                amt = round(random.uniform(15, 1200), 2)
        rows.append(dict(date=dates[idx], no=f'REF-2025-{idx+1:04d}', order=f'ORD-{random.randint(800000,899999)}',
                         amt=amt, app=app, rev=rev, lvl=lvl, status=status))
    return rows

def gen_promo():
    """促销折扣审批单：审批单号/业务日期/订单号/订单金额USD/折扣率%/申请人/审批人/审批级别/状态
    偏差(CT-C)：①折扣率≥30%且审批级别≠总监 ②折扣率≥10%且审批级别=专员 ③审批人空"""
    rows = []
    dates = biz_dates(150)
    # (折扣率, 级别) 组合偏差
    dev_plan = {30:(38,'专员'), 70:(12,'专员'), 110:(35,'主管'), 130:('empty','')}
    void_idx = {75}
    for idx in range(150):
        app = random.choice(APPLICANTS)
        status = '已作废' if idx in void_idx else '正常'
        amt = round(random.uniform(30, 800), 2)
        if idx in dev_plan and status == '正常':
            v = dev_plan[idx]
            if v[0] == 'empty':
                rev, lvl, disc = '', '', round(random.choice([0,5,8,10,12,15,20,25]),1)
            else:
                disc, lvl = v
                rev = random.choice(REVIEWERS[lvl])
        else:
            lvl = random.choice(['专员','专员','主管','总监'])
            rev = random.choice(REVIEWERS[lvl])
            # 正常行级别-折扣约束：专员<10%、主管<30%、总监不限
            if lvl == '专员':
                disc = round(random.choice([0,5,8]),1)
            elif lvl == '主管':
                disc = round(random.choice([0,5,8,10,12,15,20,25]),1)
            else:
                disc = round(random.choice([0,5,8,10,12,15,20,25,30,35,40]),1)
        rows.append(dict(date=dates[idx], no=f'PRM-2025-{idx+1:04d}', order=f'ORD-{random.randint(800000,899999)}',
                         amt=amt, disc=disc, app=app, rev=rev, lvl=lvl, status=status))
    return rows

def gen_settle():
    """结算差异处理单：处理单号/业务日期/结算批次/渠道/差异金额USD/差异率%/处理人/是否升级财务/处理时长天/状态
    偏差(CT-D)：①差异率≥0.5%且未升级财务 ②处理时长>10天"""
    rows = []
    dates = biz_dates(480)
    # 预置偏差：未升级×4、超时×2（其中1条两者兼有）
    dev_plan = {50:('noup',0), 160:('timeout',0), 260:('noup',0), 330:('timeout',0),
                400:('noup',0), 450:('noup',0)}
    void_idx = {90, 200, 350}
    for idx in range(480):
        diff_rate = round(random.uniform(0.01, 0.45), 3)
        amt = round(random.uniform(20, 9000), 2)
        app = random.choice(APPLICANTS)
        days = random.randint(1, 9)
        esc = '是' if random.random() < 0.4 else '否'
        status = '正常'
        if idx in void_idx:
            status = random.choice(['已作废','已冲正'])
        if idx in dev_plan and status == '正常':
            kind, _ = dev_plan[idx]
            if kind == 'noup':
                diff_rate = round(random.uniform(0.5, 1.8), 3); esc = '否'
            else:
                days = random.randint(11, 21)
        rows.append(dict(date=dates[idx], no=f'STL-2025-{idx+1:04d}', batch=f'BATCH-2025-{random.randint(1,60):02d}',
                         ch=random.choice(CHANNELS), amt=amt, rate=diff_rate, app=app,
                         esc=esc, days=days, status=status))
    return rows

def gen_expense():
    """期间费用报销单：报销单号/业务日期/费用类型/金额USD/预算占用编号/审批级别/状态
    偏差(CT-E)：①预算占用编号空 ②金额>5000且审批级别=专员"""
    rows = []
    dates = biz_dates(25)
    dev_plan = {5:('nobud',''), 12:('nobud',''), 18:('level','专员')}
    void_idx = {22}
    for idx in range(25):
        etype = random.choice(EXP_TYPES)
        status = '已作废' if idx in void_idx else '正常'
        if idx in dev_plan and status == '正常':
            kind, _ = dev_plan[idx]
            if kind == 'nobud':
                bud, lvl = '', random.choice(['专员','主管','总监'])
                amt = round(random.uniform(300, 5000), 2)  # 避免与规则②叠加
            else:  # level: >5000但级别=专员
                bud, lvl = f'BUD-{etype[:2].upper()}-{random.randint(100,999)}', '专员'
                amt = round(random.uniform(5001, 8000), 2)
        else:
            lvl = random.choice(['专员','专员','主管','总监','CFO'])
            bud = f'BUD-{etype[:2].upper()}-{random.randint(100,999)}'
            if lvl == '专员':
                amt = round(random.uniform(300, 5000), 2)
            else:
                amt = round(random.uniform(300, 8000), 2)
        rows.append(dict(date=dates[idx], no=f'EXP-2025-{idx+1:03d}', etype=etype,
                         amt=amt, bud=bud, lvl=lvl, status=status))
    return rows

GENS = {'CT-A': gen_payments, 'CT-B': gen_refunds, 'CT-C': gen_promo,
        'CT-D': gen_settle, 'CT-E': gen_expense}
POP = {cid: GENS[cid]() for cid, *_ in CONTROLS}

# ============ SM-R01~R03 抽样计算 ============
def effective(rows):
    return [r for r in rows if r['status'] == '正常']

def sample_control(cid):
    ctrl = next(c for c in CONTROLS if c[0] == cid)
    _, name, imp, tdr, sheet, n_raw = ctrl
    n_t = n_target(tdr)
    eff = effective(POP[cid])
    # 排序：业务日期+单据编号升序
    eff.sort(key=lambda r: (r['date'], r['no']))
    N = len(eff)
    if N < n_t:
        k = None; p = None; idxs = list(range(N)); census = True
    else:
        census = False
        k = N // n_t
        p = (SEED % k) + 1
        idxs = []
        j = 0
        while p - 1 + j * k < N:
            idxs.append(p - 1 + j * k)
            j += 1
    return dict(cid=cid, name=name, imp=imp, tdr=tdr, n_target=n_t, N=N,
                census=census, k=k, p=p, idxs=idxs, eff=eff)

SAMPLES = {cid: sample_control(cid) for cid, *_ in CONTROLS}
for cid, s in SAMPLES.items():
    print(cid, s['name'], 'N=', s['N'], 'n_target=', s['n_target'],
          'census=', s['census'], 'k=', s['k'], 'p=', s['p'], 'actual=', len(s['idxs']))

# ============ SM-R04 偏差判定 ============
def deviations(cid, row):
    """返回偏差原因列表（空=无偏差）"""
    out = []
    if cid == 'CT-A':
        if not row['rev']: out.append('复核人为空')
        elif row['rev'] == row['app']: out.append('复核人与申请人为同一人')
        if row['amt'] >= 10000 and row['lvl'] == '专员':
            out.append('金额≥US$10,000但复核级别为专员（应双人复核）')
    elif cid == 'CT-B':
        if not row['rev']: out.append('审批人为空')
        if row['amt'] >= 500 and row['lvl'] == '专员':
            out.append('金额≥US$500但审批级别为专员（应≥主管）')
    elif cid == 'CT-C':
        if not row['rev']: out.append('审批人为空')
        if row['disc'] >= 30 and row['lvl'] != '总监':
            out.append(f"折扣率{row['disc']}%≥30%但审批级别为{row['lvl'] or '空'}（应总监）")
        if row['disc'] >= 10 and row['lvl'] == '专员':
            out.append(f"折扣率{row['disc']}%≥10%但审批级别为专员（应≥主管）")
    elif cid == 'CT-D':
        if row['rate'] >= 0.5 and row['esc'] == '否':
            out.append(f"差异率{row['rate']}%≥0.5%但未升级财务")
        if row['days'] > 10:
            out.append(f"处理时长{row['days']}天>10天")
    elif cid == 'CT-E':
        if not row['bud']: out.append('预算占用编号为空')
        if row['amt'] > 5000 and row['lvl'] == '专员':
            out.append('金额>US$5,000但审批级别为专员（应CFO）')
    return out

# 全量偏差（用于核对植入）
all_dev = {}
for cid, s in SAMPLES.items():
    dev_idx = [i for i, r in enumerate(s['eff']) if deviations(cid, r)]
    all_dev[cid] = dev_idx
    print(cid, '总体偏差数=', len(dev_idx), '位置=', dev_idx[:12])

# 样本内偏差
sample_dev = {}
for cid, s in SAMPLES.items():
    sd = []
    for pos, i in enumerate(s['idxs']):
        r = s['eff'][i]
        d = deviations(cid, r)
        if d:
            sd.append(dict(pos=pos+1, idx=i, no=r['no'], date=str(r['date']), dev=d, row=r))
    sample_dev[cid] = sd
    rate = len(sd)/len(s['idxs'])*100 if s['idxs'] else 0
    print(cid, '样本量=', len(s['idxs']), '样本偏差=', len(sd), f'偏差率={rate:.2f}% TDR={s["tdr"]*100:.0f}%')
    for x in sd: print('   ', x['no'], x['date'], x['dev'])

# ============ 附件落盘 ============
# 附件01 总体数据：5个sheet
wb = openpyxl.Workbook()
first = True
for cid, name, imp, tdr, sheet, n_raw in CONTROLS:
    ws = wb.active if first else wb.create_sheet()
    first = False
    ws.title = sheet
    rows = POP[cid]
    if cid == 'CT-A':
        hdr = ['单据编号','业务日期','申请人','金额USD','供应商','复核人','复核级别','状态']
        data = [[r['no'], str(r['date']), r['app'], r['amt'], r['sup'], r['rev'], r['lvl'], r['status']] for r in rows]
        notes = ['口径：①本表为CT-A供应商付款审批控制测试总体（测试期2025-01-01~10-31）；②"状态"∈{正常,已作废,已冲正}，抽样总体仅含"正常"记录（SM-R01）；③复核级别∈{专员,主管,总监}，空值表示未复核；④本表不含偏差判定结论。']
        widths = [16,12,10,12,26,10,10,10]
    elif cid == 'CT-B':
        hdr = ['退款单号','业务日期','订单号','退款金额USD','申请人','审批人','审批级别','状态']
        data = [[r['no'], str(r['date']), r['order'], r['amt'], r['app'], r['rev'], r['lvl'], r['status']] for r in rows]
        notes = ['口径：①本表为CT-B退款审批控制测试总体；②"状态"口径同CT-A；③审批级别∈{专员,主管,总监}，空值表示未审批；④本表不含偏差判定结论。']
        widths = [16,12,14,14,10,10,10,10]
    elif cid == 'CT-C':
        hdr = ['审批单号','业务日期','订单号','订单金额USD','折扣率%','申请人','审批人','审批级别','状态']
        data = [[r['no'], str(r['date']), r['order'], r['amt'], r['disc'], r['app'], r['rev'], r['lvl'], r['status']] for r in rows]
        notes = ['口径：①本表为CT-C促销折扣审批控制测试总体；②折扣率为订单折扣百分比；③审批级别∈{专员,主管,总监}，空值表示未审批；④本表不含偏差判定结论。']
        widths = [16,12,14,14,10,10,10,10,10]
    elif cid == 'CT-D':
        hdr = ['处理单号','业务日期','结算批次','渠道','差异金额USD','差异率%','处理人','是否升级财务','处理时长(天)','状态']
        data = [[r['no'], str(r['date']), r['batch'], r['ch'], r['amt'], r['rate'], r['app'], r['esc'], r['days'], r['status']] for r in rows]
        notes = ['口径：①本表为CT-D平台结算差异处理控制测试总体；②差异率=|结算差异|/渠道GMV×100%；③"是否升级财务"∈{是,否}；④处理时长=差异发现至处理完成天数；⑤本表不含偏差判定结论。']
        widths = [16,12,14,14,14,10,10,12,12,10]
    else:
        hdr = ['报销单号','业务日期','费用类型','金额USD','预算占用编号','审批级别','状态']
        data = [[r['no'], str(r['date']), r['etype'], r['amt'], r['bud'], r['lvl'], r['status']] for r in rows]
        notes = ['口径：①本表为CT-E期间费用报销审批控制测试总体；②预算占用编号为空表示未占用预算；③审批级别∈{专员,主管,总监,CFO}；④本表不含偏差判定结论。']
        widths = [16,12,12,12,18,10,10]
    style_sheet(ws, hdr, data, widths,
     f'棉朵BloomBaby · 附件01 控制测试总体数据-{sheet}（测试期2025-01-01~10-31）',
     notes=notes, freeze=4)
wb.save(os.path.join(ATT, '附件01_控制测试总体数据.xlsx'))

# 附件02 偏差判定标准
DEV_RULES = [
 ['CT-A','供应商付款审批','①复核人字段为空；②复核人与申请人为同一人；③金额≥US$10,000且复核级别="专员"（单笔≥US$10,000须双人复核，复核级别应≥主管）','复核人/申请人/金额USD/复核级别列'],
 ['CT-B','退款审批','①审批人字段为空；②退款金额≥US$500且审批级别="专员"（单笔≥US$500须≥主管审批）','审批人/退款金额USD/审批级别列'],
 ['CT-C','促销折扣审批','①审批人字段为空；②折扣率≥30%且审批级别≠"总监"；③折扣率≥10%且审批级别="专员"（折扣10-30%须≥主管，≥30%须总监）','审批人/折扣率%/审批级别列'],
 ['CT-D','平台结算差异处理','①差异率≥0.5%且"是否升级财务"="否"；②处理时长>10天','差异率%/是否升级财务/处理时长列'],
 ['CT-E','期间费用报销审批','①预算占用编号为空；②金额>US$5,000且审批级别="专员"（单笔>US$5,000须CFO审批）','预算占用编号/金额USD/审批级别列'],
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '偏差判定标准'
hdr = ['控制编号','控制名称','偏差判定标准（满足任一即为偏差）','判定字段']
style_sheet(ws, hdr, DEV_RULES, [10,20,85,30],
 '棉朵BloomBaby · 附件02 控制测试偏差判定标准（2025年度审计）',
 notes=['口径说明：①偏差=样本记录违反该控制的既定标准；②判定仅依据本表字段规则，不得引入表外标准；③同一记录可命中多条偏差原因，均须列示。'], freeze=4)
wb.save(os.path.join(ATT, '附件02_控制测试偏差判定标准.xlsx'))

# 附件03 抽样规则
SM_RULES = [
 ['SM-R01','总体界定','测试总体=测试期2025-01-01~10-31内该控制覆盖的全部记录；剔除"状态"∈{已作废,已冲正}的记录；有效总体数记为N','以附件01各sheet"状态"列为准'],
 ['SM-R02','样本量确定','置信度95%、预期总体偏差率0；可容忍偏差率TDR按控制重要性：重大=5%、重要=7%、一般=10%；样本量n=⌈ln(0.05)/ln(1-TDR)⌉（即59/42/29）；若有效总体N<n则全查（普查）','重大→59、重要→42、一般→29'],
 ['SM-R03','抽样方法','系统抽样：有效总体按"业务日期+单据编号"升序排序；抽样间隔k=⌊N/n⌋；第1笔样本位置p=(审计任务编号"AUD-2025-IC-07"数字和mod k)+1（数字和=16）；样本位置=p-1+jk（j=0,1,2,...，直至位置<N）；实际样本数=⌊(N-p)/k⌋+1','起点由任务编号确定，保证可复算'],
 ['SM-R04','偏差判定','样本记录按附件02对应控制的偏差判定标准逐条核对；命中任一标准即为偏差，同一记录多原因全部列示','—'],
 ['SM-R05','测试结论','样本偏差率=样本偏差数/实际样本数；偏差率>TDR→控制认定无效，须整改后重新测试；0<偏差率≤TDR→控制基本有效，列观察项并建议扩样复核；偏差率=0→控制有效','分母=实际样本数'],
 ['SM-R06','记录要求','样本清单须含：控制编号/总体编号/样本序号/单据编号/业务日期/关键字段/偏差判定/偏差原因；抽样方案须记录N/n/k/p/实际样本数','—'],
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '抽样规则'
hdr = ['规则编号','规则名称','口径','说明']
style_sheet(ws, hdr, SM_RULES, [10,16,100,30],
 '棉朵BloomBaby · 附件03 控制测试抽样规则 SM-R01~06（2025年度审计）',
 notes=['说明：①本规则经审计合伙人2025-10-31批准；②任务编号AUD-2025-IC-07为本次控制测试任务唯一编号；③样本量公式n=⌈ln(0.05)/ln(1-TDR)⌉对应95%置信度、0预期偏差的二项近似。'], freeze=4)
wb.save(os.path.join(ATT, '附件03_控制测试抽样规则.xlsx'))

# 附件04 控制分级与测试计划
PLAN = [
 ['CT-A','供应商付款审批（PM-01）','重大','财务法务部/采购经理','付款单240笔','5%','59','—'],
 ['CT-B','退款审批（OR-02）','重大','海外运营中心/客服主管','退款单180笔','5%','59','—'],
 ['CT-C','促销折扣审批（OP-01）','重要','品牌营销中心/品牌专员','促销审批单150笔','7%','42','—'],
 ['CT-D','平台结算差异处理（OR-03）','重要','财务法务部/结算专员','差异处理单480笔','7%','42','—'],
 ['CT-E','期间费用报销审批（PM-04）','一般','财务法务部/财务共享','报销单25笔','10%','29','—'],
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '控制分级'
hdr = ['控制编号','控制名称','重要性分级','责任部门/岗位','总体记录数(含作废冲正)','可容忍偏差率TDR','目标样本量n','备注']
style_sheet(ws, hdr, PLAN, [10,28,10,22,20,18,12,10],
 '棉朵BloomBaby · 附件04 控制重要性分级与测试计划（2025年度审计）',
 notes=['口径说明：①重要性分级依据2025年度审计计划；②总体记录数为附件01原始行数（含作废/冲正），有效总体N以SM-R01剔除后为准；③目标样本量n按SM-R02公式预填，实际抽样按SM-R03执行。'], freeze=4)
wb.save(os.path.join(ATT, '附件04_控制重要性分级与测试计划.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '抽样方案汇总'
hdr = ['控制编号','控制名称','重要性','有效总体N','目标样本量n','抽样间隔k','起点p','实际样本数','样本偏差数','样本偏差率%','TDR%','测试结论']
data = []
concl_map = {}
for cid, s in SAMPLES.items():
    ns = len(s['idxs']); nd = len(sample_dev[cid])
    rate = round(nd/ns*100, 2) if ns else 0.0
    tdr = s['tdr']*100
    if nd == 0:
        concl = '有效'; concl_map[cid] = '有效'
    elif rate > tdr:
        concl = '无效（偏差率超TDR）'; concl_map[cid] = '无效'
    else:
        concl = '基本有效（建议扩样复核）'; concl_map[cid] = '基本有效'
    data.append([cid, s['name'], s['imp'], s['N'], s['n_target'],
                 s['k'] if s['k'] else '全查', s['p'] if s['p'] else '—', ns, nd, rate, tdr, concl])
style_sheet(ws, hdr, data, [10,28,10,12,12,10,8,12,12,12,8,24],
 '棉朵BloomBaby · 控制测试样本抽样方案汇总（任务编号AUD-2025-IC-07）',
 notes=['口径：①N=SM-R01剔除作废/冲正后的有效总体；②k=⌊N/n⌋、p=(16 mod k)+1；③偏差率=样本偏差数/实际样本数；④结论按SM-R05。'], freeze=4)

ws = wb.create_sheet('样本明细')
hdr = ['控制编号','样本序号','单据编号','业务日期','关键字段','偏差判定','偏差原因']
data = []
KEYCOL = {'CT-A':'金额USD/供应商/复核人/复核级别','CT-B':'订单号/退款金额USD/申请人/审批人/审批级别',
          'CT-C':'订单号/订单金额USD/折扣率%/申请人/审批人/审批级别',
          'CT-D':'结算批次/渠道/差异金额USD/差异率%/处理人/是否升级财务/处理时长(天)',
          'CT-E':'费用类型/金额USD/预算占用编号/审批级别'}
for cid, s in SAMPLES.items():
    devmap = {x['idx']: x['dev'] for x in sample_dev[cid]}
    for pos, i in enumerate(s['idxs'], 1):
        r = s['eff'][i]
        if cid == 'CT-A': key = f"金额{r['amt']}/供应商{r['sup']}/复核{r['rev'] or '空'}/{r['lvl'] or '空'}"
        elif cid == 'CT-B': key = f"订单{r['order']}/退款{r['amt']}/审批{r['rev'] or '空'}/{r['lvl'] or '空'}"
        elif cid == 'CT-C': key = f"订单{r['order']}/金额{r['amt']}/折扣{r['disc']}%/审批{r['rev'] or '空'}/{r['lvl'] or '空'}"
        elif cid == 'CT-D': key = f"{r['batch']}/{r['ch']}/差异{r['amt']}/率{r['rate']}%/升级{r['esc']}/时长{r['days']}天"
        else: key = f"{r['etype']}/金额{r['amt']}/预算{r['bud'] or '空'}/{r['lvl']}"
        d = devmap.get(i)
        data.append([cid, pos, r['no'], str(r['date']), key,
                     '偏差' if d else '无偏差', '；'.join(d) if d else '—'])
style_sheet(ws, hdr, data, [10,10,16,12,70,10,60],
 '棉朵BloomBaby · 控制测试样本明细（共{}笔）'.format(sum(len(s['idxs']) for s in SAMPLES.values())),
 notes=['口径：①样本序号=该控制内按SM-R03位置顺序；②偏差判定按附件02标准；③本表为测试执行底稿。'], freeze=4)

ws = wb.create_sheet('偏差汇总')
hdr = ['控制编号','控制名称','样本偏差数','样本量','偏差率%','TDR%','测试结论','偏差分布说明']
data = []
for cid, s in SAMPLES.items():
    ns = len(s['idxs']); nd = len(sample_dev[cid])
    rate = round(nd/ns*100, 2) if ns else 0.0
    reasons = Counter()
    for x in sample_dev[cid]:
        for d in x['dev']: reasons[d.split('（')[0].split('≥')[0].split('>')[0].strip()] += 1
    data.append([cid, s['name'], nd, ns, rate, s['tdr']*100, concl_map[cid],
                 '、'.join(f'{k}×{v}' for k, v in reasons.items()) if reasons else '—'])
style_sheet(ws, hdr, data, [10,28,12,10,10,8,22,50],
 '棉朵BloomBaby · 样本偏差汇总与测试结论',
 notes=['口径：偏差率分母=实际样本数；结论按SM-R05三档。'], freeze=4)

ws = wb.create_sheet('口径说明')
tot_n = sum(len(s['idxs']) for s in SAMPLES.values())
tot_dev = sum(len(sample_dev[cid]) for cid in SAMPLES)
notes = [
 f'1. 审计任务编号{TASK_NO}；基准日{ASOF}；测试期间2025-01-01~10-31；规则依据附件03 SM-R01~06。',
 f'2. 有效总体（SM-R01剔除作废/冲正）：CT-A={SAMPLES["CT-A"]["N"]}、CT-B={SAMPLES["CT-B"]["N"]}、CT-C={SAMPLES["CT-C"]["N"]}、CT-D={SAMPLES["CT-D"]["N"]}、CT-E={SAMPLES["CT-E"]["N"]}。',
 f'3. 样本量：n=⌈ln(0.05)/ln(1-TDR)⌉→重大59/重要42/一般29；CT-E有效总体24<n=29→全查；抽样间隔k与起点p=(16 mod k)+1见抽样方案汇总。',
 f'4. 实际样本合计{tot_n}笔，样本偏差合计{tot_dev}笔；测试结论：' + '、'.join(f'{cid}={concl_map[cid]}' for cid in SAMPLES) + '。',
 '5. 偏差率=样本偏差数/实际样本数；TDR按重要性5%/7%/10%；结论分三档（有效/基本有效/无效）。',
 '6. 全部样本位置与偏差判定可由附件01原始数据按SM-R01~R04机械复算。',
]
from openpyxl.styles import Alignment
for i, t in enumerate(notes, 1):
    ws.cell(i, 1, t).alignment = Alignment(wrap_text=True, vertical='top')
ws.column_dimensions['A'].width = 120
wb.save(os.path.join(DEL, '控制测试样本与测试结果报告.xlsx'))

# ============ derived.json ============
json.dump(dict(
    asof=ASOF, task_no=TASK_NO, seed=SEED,
    controls=[dict(cid=c[0], name=c[1], imp=c[2], tdr=c[3], n_target=n_target(c[3])) for c in CONTROLS],
    samples={cid: dict(N=s['N'], n_target=s['n_target'], census=s['census'], k=s['k'], p=s['p'],
                      actual=len(s['idxs']), n_dev=len(sample_dev[cid]),
                      dev_rate=round(len(sample_dev[cid])/len(s['idxs'])*100, 2) if s['idxs'] else 0,
                      concl=concl_map[cid],
                      devs=[dict(no=x['no'], date=x['date'], dev=x['dev']) for x in sample_dev[cid]])
             for cid, s in SAMPLES.items()},
    total_samples=tot_n, total_dev=tot_dev,
), open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print('deliverable + derived.json done; total_samples=', tot_n, 'total_dev=', tot_dev)
