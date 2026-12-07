#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057190654168866 · 设施与作业安全治理工作流/识别作业安全风险
基准日 2025-11-20。输入=作业活动×危险源清单(L0/S/现有控制)+历史事故台账+缺陷汇总；
规则=事故修正(同设施+同危险源类型12个月事故数≥3→L+1上限5；1~2标注'有事故史')、score=L×S、
等级≥15重大/8~14高/4~7中/≤3低。输出=风险评估报告。
生成 attachments(4份xlsx)+deliverables+tmp/derived.json
"""
import json, sys
from collections import Counter
from pathlib import Path
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave91_common as W
from wave36_common import style_sheet
import openpyxl

BASE = Path('/Users/pray/project/xpert/answers/7705057190654168866')
ATT, DEL, TMP = BASE/'attachments', BASE/'deliverables', BASE/'tmp'
for d in (ATT, DEL, TMP): d.mkdir(parents=True, exist_ok=True)

reg = W.REGISTER
reg_by_no = {r['no']: r for r in reg}
rr = W.RISK_REG
assert len(rr) == len(W.RISKS)

# derived
lvl = Counter(r['level'] for r in rr)
fac_lvl = Counter((r['fac'], r['level']) for r in rr)
hz_lvl = Counter((r['hazard'], r['level']) for r in rr)
major = [r for r in rr if r['level'] == '重大']
high = [r for r in rr if r['level'] == '高']
inc_mod = [r for r in rr if r['incidents'] >= 3]
inc_hist = [r for r in rr if 1 <= r['incidents'] <= 2]

# 缺陷汇总（附件03用 + golden佐证）
def_sev = Counter(r['sev'] for r in reg)
def_fac = Counter(r['fac'] for r in reg)
cat_sev = Counter((r['cat'], r['sev']) for r in reg)
repeat = [r for r in reg if r['repeat']]

derived = {
 'asof': '2025-11-20', 'n_risks': len(rr),
 'level_dist': dict(lvl), 'fac_level': {f'{f}|{l}': c for (f,l),c in fac_lvl.items()},
 'hazard_level': {f'{h}|{l}': c for (h,l),c in hz_lvl.items()},
 'major': [{'no':r['no'],'fac':r['fac'],'activity':r['activity'],'hazard':r['hazard'],
            'L0':r['L0'],'S':r['S'],'incidents':r['incidents'],'L':r['L'],'score':r['score'],
            'eff':r['eff']} for r in major],
 'high_n': len(high), 'mid_n': lvl.get('中',0), 'low_n': lvl.get('低',0),
 'inc_mod': [r['no'] for r in inc_mod], 'inc_hist_n': len(inc_hist),
 'def_sev': dict(def_sev), 'def_fac': dict(def_fac), 'repeat_n': len(repeat),
 'top10': [{'no':r['no'],'fac':r['fac'],'activity':r['activity'],'hazard':r['hazard'],
           'L':r['L'],'S':r['S'],'score':r['score'],'level':r['level']} 
          for r in sorted(rr,key=lambda x:(-x['score'],-x['incidents'],x['no']))[:10]],
 'all': [{k:r[k] for k in ('no','fac','activity','hazard','L0','S','incidents','L','score','level','ctrl','eff')} for r in rr],
}
json.dump(derived, open(TMP/'derived.json','w'), ensure_ascii=False, indent=1)
print('levels', dict(lvl), 'major', len(major), 'high', len(high),
      'inc_mod', derived['inc_mod'], 'inc_hist', derived['inc_hist_n'])

# ============ 附件01 作业活动×危险源清单 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '风险源清单'
# W.RISKS 元组: (fac, activity, hazard, L0, S, ctrl, eff); hazard='HZ-08人工搬运'
rows = []
for i, (fac, act, hz, l0, s, ctrl, eff) in enumerate(W.RISKS):
    code, name = hz[:5], hz[5:]
    rows.append([i+1, fac, W.FAC[fac]['name'], act, code, name, l0, s, ctrl, eff])
style_sheet(ws, ['序号','设施','设施名称','作业活动','危险源编码','危险源类型','初始可能性L0','伤害严重度S','现有控制措施','控制有效性'],
    rows, [6,8,14,22,10,16,10,10,28,10],
    '棉朵BloomBaby · 设施作业活动×危险源识别清单（42项，基准日2025-11-20）',
    notes=['口径：L0=初始可能性(1罕见~5频繁)，S=伤害严重度(1轻微~5灾难性)，取值定义见附件04 RR-01；控制有效性∈（有效、部分有效、无效）。本表为识别底稿，事故修正/评分/定级按附件04规则执行。'])
wb.save(ATT/'附件01_作业活动危险源识别清单.xlsx')

# ============ 附件02 历史事故与工伤台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '事故台账'
rows = [[i[0], i[1], i[2], W.FAC[i[2]]['name'], i[3], i[4][5:], i[5], i[6]] for i in W.INCIDENTS]
style_sheet(ws, ['编号','日期','设施','设施名称','作业活动','危险源类型','事故类型','损失说明'],
    rows, [8,12,8,14,22,14,10,40],
    '棉朵BloomBaby · 历史事故与工伤台账（2024-11-20~2025-10-31，近12个月）',
    notes=['口径：事故类型∈（工伤-轻微、未遂）；统计窗口=2024-11-20至2025-10-31；按设施+危险源类型归集供附件04 RR-03事故修正使用。'])
wb.save(ATT/'附件02_历史事故与工伤台账.xlsx')

# ============ 附件03 安全检查缺陷汇总 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '缺陷×严重度交叉'
cats = sorted(set(r['cat'] for r in reg))
sevs = ['S1','S2','S3','S4']
hdr = ['检查类别'] + sevs + ['合计']
rows = []
for c in cats:
    row = [c] + [cat_sev.get((c,s),0) for s in sevs]
    row.append(sum(cat_sev.get((c,s),0) for s in sevs))
    rows.append(row)
rows.append(['合计'] + [def_sev.get(s,0) for s in sevs] + [len(reg)])
style_sheet(ws, hdr, rows, [18,8,8,8,8,10],
    '棉朵BloomBaby · 2025Q4安全检查缺陷按类别×严重度分布（71条）',
    notes=['口径：缺陷=安全检查判定"不符合"记录；严重度按缺陷判定矩阵。'])

ws = wb.create_sheet('缺陷按设施')
frows = [[W.FAC[f]['name'], f] + [sum(1 for r in reg if r['fac']==f and r['sev']==s) for s in sevs] +
         [def_fac.get(f,0)] for f in ['HZ','MX','SH','CD']]
frows.append(['合计',''] + [def_sev.get(s,0) for s in sevs] + [len(reg)])
style_sheet(ws, ['设施','编码'] + sevs + ['合计'], frows, [16,8,8,8,8,10],
    '缺陷按设施×严重度分布', notes=None)

ws = wb.create_sheet('重复缺陷清单')
rrows = [[r['no'], r['fac'], r['item_name'], r['sit'], r['sev'], r['date'],
          '、'.join(r['hist_ids']), r['desc'][:40]] for r in repeat]
style_sheet(ws, ['缺陷编号','设施','检查项','情形码','严重度','检查日期','命中历史编号','客观描述摘要'],
    rrows, [10,8,20,10,8,12,16,46],
    '重复缺陷清单（10条）',
    notes=['口径：同设施+同检查项+同情形码90天内历史台账存在且状态∈（整改中、逾期未整改、已关闭-复发）。重复缺陷提示同类风险控制失效，是风险识别的重要佐证。'])
wb.save(ATT/'附件03_安全检查缺陷汇总.xlsx')

# ============ 附件04 风险评估判定规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '风险评估规则'
RULES = [
 ('RR-01','可能性L0与严重度S取值','L0初始可能性：1=极少发生(年<1次)、2=不常发生(年1~3次)、3=可能发生(季1~2次)、4=经常发生(月1~2次)、5=频繁发生(周≥1次)；S伤害严重度：1=轻微不适/不休假、2=一般伤需休假1~3天、3=较重伤休假4~15天、4=重伤/多人伤、5=死亡或重大财产损失。附件01已给定L0/S初评值。','附件01'),
 ('RR-02','事故修正','统计窗口=2024-11-20~2025-10-31（近12个月）。对附件01每项，按"设施编码+危险源类型"在附件02中统计事故数n：n≥3→修正可能性L=min(5,L0+1)；n=1~2→L=L0且标注"有事故史"；n=0→L=L0。事故数n须在报告中列示。','附件02'),
 ('RR-03','风险值与等级','风险值score=L×S；等级：score≥15=重大、8~14=高、4~7=中、≤3=低。等级为本次评估结论列，不得预填。','本规则'),
 ('RR-04','编号与排序','风险编号RSK-01~RSK-42按附件01序号顺序编号；报告风险清单按score降序排列，同分按事故数降序、再按序号升序。','附件01'),
 ('RR-05','佐证要求','风险识别须结合三类证据：①作业活动固有危险源（附件01）；②历史事故/工伤（附件02，按RR-02修正）；③安全检查缺陷与重复缺陷（附件03，重复缺陷对应的作业活动/区域风险应在报告中标注"缺陷佐证"）。','附件01/02/03'),
 ('RR-06','输出口径','报告须含：风险清单明细（42项全量，含L0/L/S/事故数/score/等级/控制措施/有效性）、重大风险清单、按设施与按危险源类型统计、事故修正说明、口径说明；各统计计数与明细勾稽一致。','本规则'),
]
style_sheet(ws, ['规则编号','规则名称','规则内容','判定依据'],
    [list(r) for r in RULES], [10,18,100,16],
    '棉朵BloomBaby · 作业安全风险评估判定规则（RR-01~RR-06，安全管理部2025-11-20版）',
    notes=['基准日：2025-11-20；事故统计窗口：2024-11-20~2025-10-31。'])
wb.save(ATT/'附件04_风险评估判定规则.xlsx')

# ============ 交付物 ============
wbk = openpyxl.Workbook()
w = wbk.active; w.title = '风险清单明细'
srt = sorted(rr, key=lambda x:(-x['score'],-x['incidents'],x['no']))
rows = [[r['no'], r['fac'], W.FAC[r['fac']]['name'], r['activity'], r['hazard'],
         r['L0'], r['S'], r['incidents'], '是' if 1<=r['incidents']<=2 else '',
         r['L'], r['score'], r['level'], r['ctrl'], r['eff']] for r in srt]
style_sheet(w, ['风险编号','设施','作业活动','危险源类型','L0','S','近12月事故数','有事故史','修正L','风险值','等级','现有控制措施','控制有效性'],
    rows, [10,8,22,16,6,6,12,10,8,8,8,28,10],
    '作业安全风险清单明细（42项，按风险值降序）',
    notes=['口径：L=min(5,L0+1)当事故数≥3；1~2标注有事故史；score=L×S；等级按RR-03。'])

w = wbk.create_sheet('重大风险清单')
rows = [[r['no'], r['fac'], W.FAC[r['fac']]['name'], r['activity'], r['hazard'],
         r['L'], r['S'], r['score'], r['eff'], '是' if r['incidents']>=3 else ''] for r in major]
style_sheet(w, ['风险编号','设施','作业活动','危险源类型','修正L','S','风险值','控制有效性','事故修正'],
    rows, [10,8,22,16,8,6,8,10,10], f'重大风险清单（{len(major)}项，score≥15）',
    notes=['口径：等级=重大（score≥15，RR-03）；事故修正=同设施同危险源类型12个月事故数≥3。'])

w = wbk.create_sheet('等级统计')
rows = [['等级','风险项数','占比(%)']]
for lv in ['重大','高','中','低']:
    rows.append([lv, lvl.get(lv,0) if False else Counter(r['level'] for r in rr).get(lv,0),
                 round(Counter(r['level'] for r in rr).get(lv,0)/len(rr)*100,1)])
rows.append(['合计', len(rr), 100.0])
style_sheet(w, rows[0], rows[1:], [10,10,10], '按风险等级统计', notes=['占比=该等级项数/风险项总数42。'])

w = wbk.create_sheet('按设施统计')
fac_rows = []
for f in ['HZ','MX','SH','CD']:
    sub = [r for r in rr if r['fac']==f]
    cc = Counter(r['level'] for r in sub)
    fac_rows.append([W.FAC[f]['name'], f, len(sub), cc.get('重大',0), cc.get('高',0), cc.get('中',0), cc.get('低',0)])
style_sheet(w, ['设施','编码','风险项数','重大','高','中','低'], fac_rows, [16,8,10,8,8,8,8],
    '按设施风险等级分布', notes=['口径：各行合计=该设施风险项数。'])

w = wbk.create_sheet('按危险源类型统计')
hz_rows = []
for h in sorted(set(r['hazard'] for r in rr)):
    sub = [r for r in rr if r['hazard']==h]
    cc = Counter(r['level'] for r in sub)
    hz_rows.append([h, len(sub), cc.get('重大',0), cc.get('高',0), cc.get('中',0), cc.get('低',0)])
hz_rows.sort(key=lambda x:(-x[2],-x[3],-x[1]))
style_sheet(w, ['危险源类型','风险项数','重大','高','中','低'], hz_rows, [20,10,8,8,8,8],
    '按危险源类型风险等级分布', notes=None)

w = wbk.create_sheet('事故修正说明')
rows = [['风险编号','设施','危险源类型','近12月事故数','L0','修正L','是否修正'],
        ] + [[r['no'], r['fac'], r['hazard'], r['incidents'], r['L0'], r['L'],
              '是' if r['L']!=r['L0'] else '否'] for r in rr if r['incidents']>0]
style_sheet(w, rows[0], rows[1:], [10,8,16,12,6,8,10],
    f'事故修正明细（{len(inc_mod)}项修正L+1，{derived["inc_hist_n"]}项标注有事故史）',
    notes=['口径：n≥3→L=min(5,L0+1)；n=1~2→L=L0标注有事故史（RR-02）。'])

w = wbk.create_sheet('口径说明')
for row in [['项目','说明'],
 ['数据源','附件01识别清单42项+附件02事故台账22条+附件03缺陷汇总+附件04规则'],
 ['基准日','2025-11-20；事故窗口2024-11-20~2025-10-31'],
 ['风险项数','42项=附件01序号1~42'],
 ['等级分布','重大11/高22/中3/低6（score=L×S，RR-03）'],
 ['事故修正','7项事故数≥3修正L+1（RSK-01/04/05/14/20/22/23）；另有若干项1~2次标注有事故史'],
 ['重大风险','集中于杭州仓5项+墨西哥仓6项，人工搬运/叉车碰撞/锂电热失控为主'],
 ['缺陷佐证','71条检查缺陷（S1:6/S2:36/S3:21/S4:8）与重复缺陷10条为风险识别佐证']]:
    w.append(row)
for row in w.iter_rows(min_row=2):
    for c in row: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical='top')
w.column_dimensions['A'].width=14; w.column_dimensions['B'].width=110
wbk.save(DEL/'作业安全风险评估报告.xlsx')
print('deliverable saved')
