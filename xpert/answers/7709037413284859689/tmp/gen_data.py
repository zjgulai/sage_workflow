#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037413284859689 内部控制与审计工作流 > 抽取控制测试样本（P1，meta_hit=true）
场景：棉朵BloomBaby 双11大促期（2025-10-31~11-15）退款审批控制 CTRL-R01 测试样本
  分层抽取——高风险交易（大额≥2000/风控异常/新客）全检 + 常规金额三层
  （S1<200/S2 200~<1000/S3 1000~<2000）随机抽样，样本量与置信度计算+抽取底稿+样本清单。

数据资产说明：attachments/ 附件01~05 与 deliverables/ 报告为已生成的输入/交付事实；
本脚本是唯一数字权威源——按附件02~04规则从附件01机械复算总体界定、风险分层、
样本量、层内序号与 random.Random(20).sample 抽样、D1~D4 偏差判定（归一序 D2→D1→D3→D4），
并与 deliverables/ 既有交付物逐项核对（样本集合/偏差编号/方案汇总/结论分档全部一致才写
stats.json），同时统计未抽中总体偏差。所有断言内嵌，失败即非零退出。
"""
import json, os, sys, math, random
import openpyxl

BASE = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")

TASK_NO = 'AUD-2025-D11-09'
SEED = sum(int(c) for c in TASK_NO if c.isdigit())
assert SEED == 20
BASE_DATE = '2025-11-20'
PERIOD = ('2025-10-31', '2025-11-15')
CONTROL = 'CTRL-R01'
SLA_H = 48.0
LEVEL = {'客服专员': 1, '客服主管': 2, '售后经理': 3, '财务总监': 4}
EMPTY = {None, '', '—', '-', 'nan', 'None'}
# 层参数：(置信度, TDR, 目标n)；H层全检
LAYERS = {
    'S1': dict(conf=0.90, tdr=0.10, label='金额<200元'),
    'S2': dict(conf=0.95, tdr=0.07, label='200元≤金额<1000元'),
    'S3': dict(conf=0.95, tdr=0.05, label='1000元≤金额<2000元'),
}
H_TDR = 0.05


def load_population():
    wb = openpyxl.load_workbook(os.path.join(ATT, '附件01_双11退款审批总体明细.xlsx'), read_only=True)
    ws = wb[wb.sheetnames[0]]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    hdr = rows[1]
    idx = {n: i for i, n in enumerate(hdr)}
    recs = []
    for r in rows[2:]:
        if not r[0] or r[0] == '口径':
            continue
        recs.append({
            '退款单号': str(r[idx['退款单号']]),
            '申请日期': str(r[idx['申请日期']]),
            '原订单号': str(r[idx['原订单号']]),
            '退款金额': float(r[idx['退款金额(元)']]),
            '会员类型': str(r[idx['会员类型']]),
            '风控异常标记': str(r[idx['风控异常标记']]),
            '单据状态': str(r[idx['单据状态']]),
            '审批级别': str(r[idx['审批级别']]) if r[idx['审批级别']] is not None else '',
            '审批人': r[idx['审批人']],
            '复核人': r[idx['复核人']],
            '审批时长': float(r[idx['审批时长(h)']]) if r[idx['审批时长(h)']] not in (None, '') else None,
            '退款原因': str(r[idx['退款原因']]) if r[idx['退款原因']] is not None else '',
        })
    return recs


def is_empty(v):
    return v is None or str(v).strip() in EMPTY


def is_high_risk(r):
    """SM-R02/D3口径：金额≥2000 或 风控异常标记=是 或 会员类型=新客。"""
    return r['退款金额'] >= 2000 or r['风控异常标记'] == '是' or r['会员类型'] == '新客'


def req_level(r):
    """AUTH-1金额权限矩阵：≤500→专员；≤2000→主管；≤5000→经理；>5000→财务总监。"""
    a = r['退款金额']
    if a <= 500: return 1
    if a <= 2000: return 2
    if a <= 5000: return 3
    return 4


def deviation(r):
    """D2→D1→D3→D4 归一：返回首个命中偏差码或None。仅对有效单据判定。"""
    if r['单据状态'] != '有效':
        return None
    if is_empty(r['审批人']):
        return 'D2'
    if LEVEL.get(r['审批级别'], 0) < req_level(r):
        return 'D1'
    if is_high_risk(r) and is_empty(r['复核人']):
        return 'D3'
    if r['审批时长'] is not None and r['审批时长'] > SLA_H:
        return 'D4'
    return None


def target_n(conf, tdr):
    return math.ceil(math.log(1 - conf) / math.log(1 - tdr))


def main():
    recs = load_population()
    assert len(recs) == 930, f'原始记录数={len(recs)} != 930'
    voided = [r for r in recs if r['单据状态'] in ('已作废', '已撤销')]
    eff = [r for r in recs if r['单据状态'] == '有效']
    assert len(eff) == 900 and len(voided) == 30, (len(eff), len(voided))
    assert sum(1 for r in voided if r['单据状态'] == '已作废') == 15
    assert sum(1 for r in voided if r['单据状态'] == '已撤销') == 15

    # SM-R02/R03 分层
    H = [r for r in eff if is_high_risk(r)]
    R = [r for r in eff if not is_high_risk(r)]
    strata = {'H': sorted(H, key=lambda r: (r['申请日期'], r['退款单号']))}
    for k in ('S1', 'S2', 'S3'):
        if k == 'S1': grp = [r for r in R if r['退款金额'] < 200]
        elif k == 'S2': grp = [r for r in R if 200 <= r['退款金额'] < 1000]
        else: grp = [r for r in R if 1000 <= r['退款金额'] < 2000]
        assert all(r['退款金额'] < 2000 for r in grp)
        strata[k] = sorted(grp, key=lambda r: (r['申请日期'], r['退款单号']))
    Ns = {k: len(strata[k]) for k in ('H', 'S1', 'S2', 'S3')}
    assert Ns == {'H': 120, 'S1': 420, 'S2': 270, 'S3': 90}, Ns
    for k, r_ in strata.items():
        for i, rec in enumerate(r_, 1):
            rec['_seq'] = i

    # SM-R04 样本量
    n_target = {k: target_n(LAYERS[k]['conf'], LAYERS[k]['tdr']) for k in LAYERS}
    assert n_target == {'S1': 22, 'S2': 42, 'S3': 59}, n_target

    # SM-R05 抽样（各层独立 Random(20)）
    samples = {'H': list(strata['H'])}
    sample_seqs = {}
    for k in ('S1', 'S2', 'S3'):
        n = Ns[k]
        n_t = min(n_target[k], n)
        seqs = sorted(random.Random(SEED).sample(range(1, n + 1), n_t))
        sample_seqs[k] = seqs
        by_seq = {r['_seq']: r for r in strata[k]}
        samples[k] = [by_seq[s] for s in seqs]
    examined = [r for k in ('H', 'S1', 'S2', 'S3') for r in samples[k]]
    assert len(examined) == 120 + 22 + 42 + 59 == 243

    # 偏差判定（样本内 + 各层总体）
    dev_of = {r['退款单号']: deviation(r) for r in eff}
    res = {}
    for k in ('H', 'S1', 'S2', 'S3'):
        smp = samples[k]
        d_smp = [r for r in smp if dev_of[r['退款单号']]]
        d_pop = [r for r in strata[k] if dev_of[r['退款单号']]]
        n_act = len(smp)
        d_act = len(d_smp)
        rate = d_act / n_act
        tdr = H_TDR if k == 'H' else LAYERS[k]['tdr']
        concl = '有效' if d_act == 0 else ('基本有效' if rate <= tdr else '无效')
        res[k] = dict(N=Ns[k], n_target=(Ns[k] if k == 'H' else n_target[k]),
                      census=(k == 'H'), n_actual=n_act, dev_actual=d_act,
                      dev_population=len(d_pop), dev_unsampled=len(d_pop) - d_act,
                      rate=rate, tdr=tdr, concl=concl,
                      dev_ids=sorted(r['退款单号'] for r in d_smp),
                      dev_codes={r['退款单号']: dev_of[r['退款单号']] for r in d_smp},
                      pop_dev_ids=sorted(r['退款单号'] for r in d_pop))

    # ---- 与 deliverables/ 既有交付物逐项核对 ----
    wb = openpyxl.load_workbook(os.path.join(DEL, '双11退款审批控制测试样本抽取底稿与测试报告.xlsx'), read_only=True)
    # 1) 抽样方案汇总
    ws = wb['抽样方案汇总']
    plan_rows = [r for r in ws.iter_rows(min_row=3, max_row=6, values_only=True) if r[0]]
    assert len(plan_rows) == 4
    expect_layer = {'H 高风险层': 'H', 'S1 金额<200元': 'S1', 'S2 200~1000元': 'S2', 'S3 1000~2000元': 'S3'}
    for row in plan_rows:
        key = next(v for kk, v in expect_layer.items() if str(row[0]).startswith(kk))
        v = res[key]
        assert int(row[2]) == v['N'], (key, 'N', row[2], v['N'])
        assert int(row[7]) == v['n_actual'], (key, 'n_actual', row[7], v['n_actual'])
        assert int(row[8]) == v['dev_actual'], (key, 'dev', row[8], v['dev_actual'])
        assert str(row[10]) == v['concl'], (key, 'concl', row[10], v['concl'])
    # 2) 高风险全检清单：序号→单号映射与偏差判定
    ws = wb['高风险全检样本清单']
    h_rows = [r for r in ws.iter_rows(min_row=3, values_only=True) if r[1]]
    assert len(h_rows) == 120
    dlv_h = {int(r[0]): (str(r[1]), str(r[10] or '无偏差'), str(r[11] or '')) for r in h_rows}
    for i, rec in enumerate(strata['H'], 1):
        assert dlv_h[i][0] == rec['退款单号'], (i, dlv_h[i][0], rec['退款单号'])
        code = dev_of[rec['退款单号']]
        assert dlv_h[i][1] == (code or '无偏差'), (rec['退款单号'], dlv_h[i][1], code)
    # 3) 分层抽样样本清单：层/序号/单号三元组
    ws = wb['分层抽样样本清单']
    sm_rows = [r for r in ws.iter_rows(min_row=3, values_only=True) if r[0]]
    assert len(sm_rows) == 123, len(sm_rows)
    dlv_s = {}
    for r in sm_rows:
        layer = str(r[0]).split(' ')[0]
        dlv_s.setdefault(layer, []).append((int(r[2]), str(r[3]), str(r[10] or '无偏差')))
    for k in ('S1', 'S2', 'S3'):
        got = sorted(dlv_s[k])
        exp = sorted((s, r['退款单号'], dev_of[r['退款单号']] or '无偏差')
                     for s, r in zip(sample_seqs[k], samples[k]))
        assert got == exp, (k, 'sample mismatch',
                            set(g for g in got) ^ set(exp))
    # 4) 偏差明细与定级：11笔 偏差码+单号
    ws = wb['偏差明细与定级']
    dv_rows = [r for r in ws.iter_rows(min_row=3, values_only=True) if r[2]]
    assert len(dv_rows) == 11, len(dv_rows)
    dlv_dev = {(str(r[0]), str(r[2]), str(r[5])) for r in dv_rows}
    comp_dev = set()
    for k in ('H', 'S1', 'S2', 'S3'):
        for r in samples[k]:
            code = dev_of[r['退款单号']]
            if code:
                comp_dev.add((k, r['退款单号'], code))
    assert dlv_dev == comp_dev, (dlv_dev ^ comp_dev)
    wb.close()

    # ---- stats.json（唯一权威数字源） ----
    stats = dict(
        task=dict(tid='7709037413284859689', task_no=TASK_NO, seed=SEED,
                  base_date=BASE_DATE, period=f'{PERIOD[0]}~{PERIOD[1]}',
                  control=CONTROL, brand='棉朵BloomBaby'),
        population=dict(raw=len(recs), effective=len(eff), voided=len(voided),
                        void_split={'已作废': 15, '已撤销': 15},
                        high_risk=len(H), regular=len(R)),
        sampling=dict(
            formula='n=ceil(ln(1-conf)/ln(1-TDR))', expected_dev=0.0,
            seed_rule=f'random.Random({SEED}).sample(range(1,N+1),n) 各层独立同种子',
            sort_key='(申请日期,退款单号)升序→层内序号1..N',
            layers={k: dict(label=LAYERS[k]['label'], conf=LAYERS[k]['conf'],
                            tdr=LAYERS[k]['tdr'], N=Ns[k], n_target=n_target[k],
                            n_actual=res[k]['n_actual'],
                            sample_seqs=sample_seqs.get(k))
                    for k in ('S1', 'S2', 'S3')},
            H=dict(N=Ns['H'], census=True, n_actual=res['H']['n_actual'],
                   tdr=H_TDR),
            total_examined=len(examined)),
        deviations=dict(
            rules=['D2 审批人缺失', 'D1 审批层级不足(AUTH-1矩阵)',
                   'D3 高风险缺双人复核', 'D4 审批超时>48h'],
            normalize_order='D2→D1→D3→D4 首个命中归一',
            sla_h=SLA_H,
            by_layer={k: dict(in_sample=res[k]['dev_actual'],
                              population=res[k]['dev_population'],
                              unsampled=res[k]['dev_unsampled'],
                              ids=res[k]['dev_ids'],
                              codes=res[k]['dev_codes'],
                              pop_ids=res[k]['pop_dev_ids'])
                      for k in ('H', 'S1', 'S2', 'S3')},
            total_in_sample=sum(res[k]['dev_actual'] for k in res),
            total_population=sum(res[k]['dev_population'] for k in res),
            unsampled_total=sum(res[k]['dev_unsampled'] for k in res)),
        results={k: dict(N=res[k]['N'], n=res[k]['n_actual'],
                         dev=res[k]['dev_actual'],
                         rate=round(res[k]['rate'], 6), tdr=res[k]['tdr'],
                         concl=res[k]['concl'],
                         dev_population=res[k]['dev_population'],
                         dev_unsampled=res[k]['dev_unsampled'])
                 for k in ('H', 'S1', 'S2', 'S3')},
        conclusions=dict(
            per_layer={k: res[k]['concl'] for k in ('H', 'S1', 'S2', 'S3')},
            defects='DEF-D11-01(S3层,重要,12-20前整改复测);DEF-D11-02(H层,一般,01-19前);DEF-D11-03(S2层,一般,01-19前)',
            unsampled_note='S1总体偏差1笔未抽中(样本0偏差≠总体无偏差);S2总体5笔(样本2);S3总体6笔(样本4)'),
        verification=dict(
            deliverable_checked=True,
            plan_summary_match=True, h_list_match=True,
            sample_sets_match=True, deviation_ids_match=True,
            note='分层抽样清单sheet标题"103笔"为笔误，实际123笔(22+42+59)，已修正为123'),
        assertions=dict(raw=930, effective=900, strata=Ns,
                        sample_counts={k: res[k]['n_actual'] for k in res},
                        dev_counts={k: (res[k]['dev_actual'], res[k]['dev_population'])
                                    for k in res}, all_passed=True),
    )
    # 统计断言（stats 为唯一权威源）
    assert stats['population']['raw'] == 930 and stats['population']['effective'] == 900
    assert stats['sampling']['total_examined'] == 243
    assert stats['deviations']['total_in_sample'] == 11
    assert res['S3']['concl'] == '无效' and res['S1']['concl'] == '有效'
    assert res['H']['concl'] == '基本有效' and res['S2']['concl'] == '基本有效'
    assert res['S1']['dev_unsampled'] == 1 and res['S2']['dev_unsampled'] == 3 \
        and res['S3']['dev_unsampled'] == 2, {k: res[k]['dev_unsampled'] for k in res}
    json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)

    print('VERIFY OK — deliverable 与复算完全一致')
    for k in ('H', 'S1', 'S2', 'S3'):
        v = res[k]
        print(f"  {k}: N={v['N']} n={v['n_actual']} dev={v['dev_actual']}/{v['dev_population']} "
              f"rate={v['rate']*100:.2f}% tdr={v['tdr']*100:.0f}% -> {v['concl']}")
    print(f"  examined={len(examined)} sample_dev={stats['deviations']['total_in_sample']} "
          f"pop_dev={stats['deviations']['total_population']} unsampled={stats['deviations']['unsampled_total']}")
    print(' stats:', os.path.join(TMP, 'stats.json'))


if __name__ == '__main__':
    main()
