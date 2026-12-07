#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务4 7705056699850411791 目标受众内容偏好分析 — 数据构建+分析引擎+交付物"""
import os, sys, json, pickle
from collections import defaultdict
from openpyxl import Workbook

TMP = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave36_common as W36
import wave46_common as W46

ANS = os.path.dirname(TMP)
ATT = os.path.join(ANS, 'attachments')
DEL = os.path.join(ANS, 'deliverables')

MIN_IMP = 5000      # PA-002 单条内容曝光下限
MIN_N = 5           # PA-006 组合样本数下限(评级)：每条内容曝光量级大，5条已稳定
HI, LO = 1.15, 0.85 # PA-004/005 偏好指数阈值


def sheet(wb, name, headers, rows, widths, title, notes=None, freeze=4):
    ws = wb.create_sheet(name)
    W36.style_sheet(ws, headers, rows, widths, title, notes=notes, freeze=freeze)
    return ws


def rating(pi, n):
    if n < MIN_N:
        return '样本不足'
    if pi >= HI:
        return '偏好高'
    if pi <= LO:
        return '偏好低'
    return '中性'


def main():
    with open('/Users/pray/project/xpert/tmp/wave46_universe.pkl', 'rb') as f:
        u = pickle.load(f)
    perf = u['perf']
    valid = [p for p in perf if p['曝光'] >= MIN_IMP]
    print(f'perf {len(perf)} -> valid {len(valid)} (excluded {len(perf)-len(valid)})')

    # ---------- 附件01 内容表现数据 ----------
    wb = Workbook(); wb.remove(wb.active)
    sheet(wb, '内容表现',
          ['内容ID', '渠道', '渠道code', '内容类型', '主题', '目标人群段', '关联SKU',
           '发布时间', '曝光', '点赞', '评论', '分享', '点击', '归因订单', 'GMV_USD'],
          [[p['内容ID'], p['渠道'], p['渠道code'], p['内容类型'], p['主题'], p['目标人群段'],
            p['关联SKU'], p['发布时间'], p['曝光'], p['点赞'], p['评论'], p['分享'],
            p['点击'], p['归因订单'], p['GMV']] for p in perf],
          [10, 20, 10, 12, 14, 14, 14, 12, 10, 10, 8, 8, 10, 10, 12],
          '附件01 内容表现数据（2025-08-01~10-31）',
          notes=['互动=(点赞+评论+分享)；GMV已折USD；目标人群段为内容投放目标标签；'
                 '分析时须先按PA-002剔除曝光<5000的记录。'])
    wb.save(os.path.join(ATT, '附件01_内容表现数据.xlsx'))

    # ---------- 附件02 受众画像 ----------
    wb = Workbook(); wb.remove(wb.active)
    sheet(wb, '受众画像',
          ['渠道', '渠道code', '市场', '人群段', '粉丝数', '月触达人数', '月成交买家数'],
          [[a['渠道'], a['渠道code'], a['市场'], a['人群段'], a['粉丝数'], a['月触达人数'],
            a['月成交买家数']] for a in u['audience']],
          [20, 10, 8, 16, 12, 14, 14],
          '附件02 受众画像基数（渠道×人群段）',
          notes=['粉丝数/触达/买家为2025-10月度快照；用于判断各人群段在渠道内的规模权重。'])
    wb.save(os.path.join(ATT, '附件02_受众画像数据.xlsx'))

    # ---------- 附件03 候选选题池 ----------
    wb = Workbook(); wb.remove(wb.active)
    sheet(wb, '候选选题池',
          ['选题编号', '选题方向', '内容类型', '目标人群段', '关联SKU', '预估制作成本USD', '建议渠道'],
          [[t['选题编号'], t['选题方向'], t['内容类型'], t['目标人群段'], t['关联SKU'],
            t['预估制作成本USD'], t['建议渠道']] for t in u['topics_q4']],
          [10, 40, 12, 16, 12, 16, 20],
          '附件03 Q4候选选题池（30条）',
          notes=['选题方向为候选创意描述；内容类型∈6类；目标人群段∈4段；成本为单条制作预估USD。'])
    wb.save(os.path.join(ATT, '附件03_候选选题池.xlsx'))

    # ---------- 附件04 分析口径与阈值 ----------
    wb = Workbook(); wb.remove(wb.active)
    sheet(wb, '分析口径',
          ['规则编号', '规则名称', '规则内容', '参数/阈值'],
          [
              ['PA-001', '指标定义', '互动率=(点赞+评论+分享)/曝光；CTR=点击/曝光；CVR=归因订单/点击；千次曝光订单=归因订单/曝光×1000；千次曝光GMV=GMV_USD/曝光×1000', '分母均为曝光或点击'],
              ['PA-002', '小样本剔除', '单条内容曝光<5000的记录不参与任何分群比较', '曝光下限5000'],
              ['PA-003', '分组维度', '人群段×内容类型、主题大类×人群段、渠道×内容类型三组矩阵', '3组'],
              ['PA-004', '互动偏好指数', 'PI_er=组互动率/全人群加权互动率；PI_er≥1.15偏好高、≤0.85偏好低、其余中性', '阈值1.15/0.85'],
              ['PA-005', '转化偏好指数', 'PI_ord=组千次曝光订单/全人群千次曝光订单；同阈值判定', '阈值1.15/0.85'],
              ['PA-006', '样本量门槛', '组合样本数(有效内容条数)<5时不评级，标注"样本不足"', 'n≥5'],
              ['PA-007', '选题推荐', '对每个人群段：①在样本数≥5的组合中按PI_er取互动偏好Top2内容类型；②按PI_ord取转化偏好Top2主题大类；③从选题池筛该人群段候选中内容类型命中Top2者，按成本升序取Top5', 'Top2/Top5'],
          ],
          [12, 18, 95, 30],
          '附件04 分析口径与阈值（PA-001~007）',
          notes=['全部指标与判定必须可由附件01~03按本口径独立复算；千次曝光GMV仅作商业参考不参与偏好判定（受SKU价格结构影响）。'])
    # 主题大类映射
    sheet(wb, '主题大类映射',
          ['主题', '主题大类'],
          [[t, W46.TOPIC_GROUP[t]] for t in W46.TOPICS],
          [20, 14],
          '附件04 主题→主题大类映射（14主题→10大类）',
          notes=['主题大类是PA-003第二组矩阵的分组键；映射为固定口径。'],
          freeze=3)
    wb.save(os.path.join(ATT, '附件04_分析口径与阈值.xlsx'))

    # ---------- 分析计算 ----------
    # Sheet1 人群段×内容类型
    a1 = defaultdict(lambda: {'n': 0, 'imp': 0, 'inter': 0, 'clk': 0, 'ord': 0, 'gmv': 0.0})
    for p in valid:
        k = (p['目标人群段'], p['内容类型'])
        a = a1[k]
        a['n'] += 1; a['imp'] += p['曝光']
        a['inter'] += p['点赞'] + p['评论'] + p['分享']
        a['clk'] += p['点击']; a['ord'] += p['归因订单']; a['gmv'] += p['GMV']
    tot_er = sum(a['inter'] for a in a1.values()) / sum(a['imp'] for a in a1.values())
    tot_ord = sum(a['ord'] for a in a1.values()) / sum(a['imp'] for a in a1.values()) * 1000
    s1_rows, s1_detail = [], {}
    for (seg, ct), a in sorted(a1.items()):
        er = a['inter'] / a['imp']
        o1000 = a['ord'] / a['imp'] * 1000
        pi_er, pi_ord = er / tot_er, o1000 / tot_ord
        r_er, r_ord = rating(pi_er, a['n']), rating(pi_ord, a['n'])
        s1_detail[(seg, ct)] = {'n': a['n'], 'er': round(er, 4), 'pi_er': round(pi_er, 3),
                                'r_er': r_er, 'o1000': round(o1000, 3), 'pi_ord': round(pi_ord, 3),
                                'r_ord': r_ord, 'ctr': round(a['clk'] / a['imp'], 4),
                                'cvr': round(a['ord'] / a['clk'], 4) if a['clk'] else 0,
                                'gmv1000': round(a['gmv'] / a['imp'] * 1000, 2)}
        s1_rows.append([seg, ct, a['n'], a['imp'], a['inter'], round(er, 4), round(pi_er, 3), r_er,
                        a['clk'], round(a['clk'] / a['imp'], 4), a['ord'], round(o1000, 3),
                        round(pi_ord, 3), r_ord, round(a['gmv'] / a['imp'] * 1000, 2)])

    # Sheet2 主题大类×人群段
    a2 = defaultdict(lambda: {'n': 0, 'imp': 0, 'ord': 0, 'gmv': 0.0})
    for p in valid:
        g = W46.TOPIC_GROUP[p['主题']]
        k = (p['目标人群段'], g)
        a = a2[k]
        a['n'] += 1; a['imp'] += p['曝光']; a['ord'] += p['归因订单']; a['gmv'] += p['GMV']
    tot2_ord = sum(a['ord'] for a in a2.values()) / sum(a['imp'] for a in a2.values()) * 1000
    s2_rows, s2_detail = [], {}
    for (seg, g), a in sorted(a2.items()):
        o1000 = a['ord'] / a['imp'] * 1000
        pi = o1000 / tot2_ord
        r = rating(pi, a['n'])
        s2_detail[(seg, g)] = {'n': a['n'], 'o1000': round(o1000, 3), 'pi': round(pi, 3),
                               'r': r, 'gmv1000': round(a['gmv'] / a['imp'] * 1000, 2)}
        s2_rows.append([seg, g, a['n'], a['imp'], a['ord'], round(o1000, 3), round(pi, 3), r,
                        round(a['gmv'] / a['imp'] * 1000, 2)])

    # Sheet3 渠道×内容类型基准
    a3 = defaultdict(lambda: {'n': 0, 'imp': 0, 'inter': 0, 'ord': 0, 'gmv': 0.0})
    for p in valid:
        k = (p['渠道'], p['渠道code'], p['内容类型'])
        a = a3[k]
        a['n'] += 1; a['imp'] += p['曝光']
        a['inter'] += p['点赞'] + p['评论'] + p['分享']
        a['ord'] += p['归因订单']; a['gmv'] += p['GMV']
    s3_rows = []
    for (chn, cc, ct), a in sorted(a3.items()):
        if a['n'] < 5:
            continue
        s3_rows.append([chn, cc, ct, a['n'], a['imp'], round(a['inter'] / a['imp'], 4),
                        round(a['ord'] / a['imp'] * 1000, 3), round(a['gmv'] / a['imp'] * 1000, 2)])

    # Sheet4 偏好结论与选题推荐
    segs = list(W46.SEGMENTS.values())
    s4_rows = []
    recommendations = {}
    for seg in segs:
        # 互动偏好Top2类型：样本数≥MIN_N(非"样本不足")的组合中按PI_er降序
        typed = [(ct, s1_detail[(seg, ct)]) for ct in W46.CTYPES if (seg, ct) in s1_detail]
        elig_t = [t for t in typed if t[1]['r_er'] != '样本不足']
        top_types = [t[0] for t in sorted(elig_t, key=lambda x: -x[1]['pi_er'])[:2]]
        # 转化偏好Top2主题大类：同上按PI_ord降序
        gd = [(g, s2_detail[(seg, g)]) for g in set(W46.TOPIC_GROUP.values()) if (seg, g) in s2_detail]
        elig_g = [t for t in gd if t[1]['r'] != '样本不足']
        top_groups = [t[0] for t in sorted(elig_g, key=lambda x: -x[1]['pi'])[:2]]
        # 选题池匹配
        pool = [t for t in u['topics_q4'] if t['目标人群段'] == seg]
        matched = [t for t in pool if t['内容类型'] in top_types]
        matched.sort(key=lambda x: (x['预估制作成本USD']))
        rec = {'top_types': top_types, 'top_groups': top_groups,
               'pool_n': len(pool), 'matched': matched[:5],
               'unmatched_n': len(pool) - len(matched)}
        recommendations[seg] = rec
        s4_rows.append([seg, '、'.join(top_types), '、'.join(top_groups),
                        len(pool), len(matched),
                        '；'.join(f"{t['选题编号']}:{t['选题方向']}({t['内容类型']},${t['预估制作成本USD']})"
                                 for t in matched[:5]) or '无命中'])

    # ---------- 交付物 ----------
    wb = Workbook(); wb.remove(wb.active)
    sheet(wb, '人群段×内容类型矩阵',
          ['人群段', '内容类型', '样本数', '总曝光', '总互动', '互动率', '互动PI', '互动判定',
           '总点击', 'CTR', '总订单', '千次曝光订单', '转化PI', '转化判定', '千次曝光GMV'],
          s1_rows,
          [16, 12, 8, 12, 10, 10, 9, 9, 10, 9, 9, 12, 9, 9, 12],
          '人群段×内容类型偏好矩阵（有效样本，曝光≥5000）',
          notes=['互动PI=组互动率/全人群加权互动率(基准'+f'{tot_er:.4f}'+')；转化PI=组千次曝光订单/全人群(基准'+
                 f'{tot_ord:.3f}'+')；判定阈值1.15/0.85，样本数<5标"样本不足"。'],
          freeze=4)
    sheet(wb, '主题大类×人群段矩阵',
          ['人群段', '主题大类', '样本数', '总曝光', '总订单', '千次曝光订单', '转化PI', '转化判定', '千次曝光GMV'],
          s2_rows, [16, 12, 8, 12, 9, 12, 9, 9, 12],
          '主题大类×人群段转化偏好矩阵',
          notes=['主题大类映射见附件04"主题大类映射"表；转化PI基准同上；千次曝光GMV仅作商业参考。'],
          freeze=4)
    sheet(wb, '渠道×内容类型基准',
          ['渠道', '渠道code', '内容类型', '样本数', '总曝光', '平均互动率', '千次曝光订单', '千次曝光GMV'],
          s3_rows, [20, 10, 12, 8, 12, 12, 12, 12],
          '渠道×内容类型表现基准（样本数≥5）',
          notes=['平均互动率=总互动/总曝光；千次曝光订单=总订单/总曝光×1000；千次曝光GMV=总GMV/总曝光×1000。'],
          freeze=4)
    sheet(wb, '偏好结论与选题推荐',
          ['人群段', '互动偏好Top2类型', '转化偏好Top2主题大类', '选题池候选数', '类型命中数', '推荐选题(编号:方向/类型/成本USD)'],
          s4_rows, [16, 24, 26, 10, 10, 90],
          '四个人群段偏好结论与Q4选题推荐',
          notes=['互动偏好按PI_er降序取"偏好高"评级Top2；转化偏好按PI_ord取"偏好高"评级Top2；'
                 '推荐选题=选题池中该人群段且内容类型命中互动偏好Top2者，按成本升序取Top5。'],
          freeze=4)
    sheet(wb, '口径说明',
          ['项目', '说明'],
          [['分析窗口', '2025-08-01~10-31历史内容表现762条；有效样本=曝光≥5000共'+str(len(valid))+'条'],
           ['指标口径', '互动率=(赞+评+享)/曝光；CTR=点击/曝光；CVR=订单/点击；千次曝光订单=订单/曝光×1000；千次曝光GMV=GMV/曝光×1000'],
           ['偏好指数', '互动PI=组互动率/全人群加权互动率；转化PI=组千次曝光订单/全人群千次曝光订单'],
           ['判定阈值', 'PI≥1.15偏好高、PI≤0.85偏好低、其余中性；样本数<5标"样本不足"不评级'],
           ['千次曝光GMV用途', '仅作商业参考不参与偏好判定——受SKU价格结构影响（高客单SKU主题天然GMV高）'],
           ['选题推荐规则', 'PA-007：互动Top2类型+转化Top2主题大类+选题池类型命中筛选按成本升序Top5'],
           ['分母声明', '所有比率分母已在指标定义中标注（曝光或点击）；千次曝光类分母为曝光×1000']],
          [16, 110],
          '分析口径说明', notes=['所有数字可由附件01~04按PA-001~007独立复算。'])
    wb.save(os.path.join(DEL, '目标受众内容偏好分析报告.xlsx'))

    # ---------- derived ----------
    derived = {
        'n_perf': len(perf), 'n_valid': len(valid),
        'tot_er': round(tot_er, 4), 'tot_ord1000': round(tot_ord, 3),
        's1': {f'{k[0]}|{k[1]}': v for k, v in s1_detail.items()},
        's2': {f'{k[0]}|{k[1]}': v for k, v in s2_detail.items()},
        's3_n': len(s3_rows),
        'recommendations': {seg: {'top_types': r['top_types'], 'top_groups': r['top_groups'],
                                  'pool_n': r['pool_n'], 'matched': [t['选题编号'] for t in r['matched']],
                                  'unmatched_n': r['unmatched_n']}
                            for seg, r in recommendations.items()},
    }
    with open(os.path.join(TMP, 'derived.json'), 'w') as f:
        json.dump(derived, f, ensure_ascii=False, indent=1)
    print('deliverable saved')
    for seg, r in recommendations.items():
        print(seg, '| types:', r['top_types'], '| groups:', r['top_groups'],
              '| pool', r['pool_n'], 'matched', len(r['matched']), '->',
              [t['选题编号'] for t in r['matched']])


if __name__ == '__main__':
    main()
