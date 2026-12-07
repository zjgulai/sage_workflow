#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056920055172879 · 设施与作业安全治理工作流/记录安全检查缺陷
场景：棉朵BloomBaby 2025Q4前综合安全检查（2025-10-15~10-24），覆盖杭州中心仓、
墨西哥海外仓、上海/成都体验店。检查员原始记录需汇总为结构化缺陷登记表。
基准日 2025-10-31（登记表出具日）。

判定规则（附件07 RI-01~08）：
- 判定=不符合 → 生成缺陷；符合/不适用不生成
- 严重度以情形码→矩阵为准，检查员建议等级仅参考
- 缺陷编号 DEF-001 起，按附件02→05顺序+文件内行序
- 重复缺陷：同设施+同检查项+同情形码在90天内历史台账存在，且历史整改状态
  ∈（整改中、逾期未整改、已关闭-复发）；已关闭(复检合格)不算重复

生成 attachments(7份xlsx) + deliverables + tmp/derived.json
"""
import json, os, sys
from collections import Counter
from pathlib import Path
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave91_common as W
from wave36_common import style_sheet

BASE = Path('/Users/pray/project/xpert/answers/7705056920055172879')
ATT, DEL, TMP = BASE/'attachments', BASE/'deliverables', BASE/'tmp'
for d in (ATT, DEL, TMP): d.mkdir(parents=True, exist_ok=True)
import openpyxl

ASOF = '2025-10-31'

# ============ derived.json ============
reg = W.REGISTER
derived = {
 'n_checks': {f: len(W.CHECKS[f]) for f in W.CHECKS},
 'n_defects': len(reg),
 'sev_dist': dict(Counter(d['sev'] for d in reg)),
 'fac_dist': dict(Counter(d['fac'] for d in reg)),
 'cat_dist': dict(Counter(d['cat'] for d in reg)),
 'n_repeat': sum(1 for d in reg if d['repeat']),
 'repeat_ids': [d['no'] for d in reg if d['repeat']],
 'n_insp_mismatch': sum(1 for d in reg if d['insp_sev'] and d['insp_sev'] != d['sev']),
 'hist_in_window': [h[0] for h in W.HISTORY],
 'n_hist': len(W.HISTORY),
 'verdicts': dict(Counter(r['verdict'] for f in W.CHECKS for r in W.CHECKS[f])),
 'register': [{k: d[k] for k in ('no','fac','item','cat','item_name','zone','sit','sev','desc','date','repeat','hist_ids')} for d in reg],
}
json.dump(derived, open(TMP/'derived.json','w'), ensure_ascii=False, indent=1)
print('defects', derived['n_defects'], derived['sev_dist'], derived['fac_dist'],
      'repeat', derived['n_repeat'], 'mismatch', derived['n_insp_mismatch'])

# ============ 附件01 设施台账与检查项目录 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '设施台账'
fac_rows = [[f['code'], f['name'], f['name_en'], f['area'], f['op'], f['shifts'],
             f['staff_peak'], f['forklifts'], f['terminals'], f['inspect'], f['auditor']] for f in W.FACILITIES]
style_sheet(ws, ['设施代码','设施名称','英文名','面积(m²)','运营性质','班次','员工峰值','叉车台数','手持终端','检查日期','检查组'],
    fac_rows, [10,14,20,10,16,8,10,10,10,12,22],
    '棉朵BloomBaby · 自营/运营设施台账（2025-10-31）',
    notes=['口径：北美3家母婴连锁店为渠道方门店，不属我方设施，不在本次检查范围；FBA仓由Amazon运营不在范围。墨西哥海外仓由蓝熊物流3PL运营，我方安全专员+3PL安全员联合检查。'])
ws2 = wb.create_sheet('检查项目录')
item_rows = [[i[0], i[1], i[2], '、'.join(i[3]), '、'.join(i[4])] for i in W.ITEMS]
style_sheet(ws2, ['检查项编号','检查类别','检查项','适用设施','合法情形码'],
    item_rows, [10,14,22,14,40],
    '棉朵BloomBaby · Q4前综合安全检查项目录（43项）',
    notes=['口径：适用设施=HZ杭州中心仓/MX墨西哥海外仓/SH上海体验店/CD成都体验店；合法情形码=该检查项不符合时可引用的情形码全集，缺陷情形码必须属于该集合（RI-03）。'])
wb.save(ATT/'附件01_设施台账与检查项目录.xlsx')

# ============ 附件02~05 各设施检查记录 ============
FAC_FILE = {'HZ': ('附件02_杭州中心仓安全检查记录.xlsx','杭州中心仓'),
            'MX': ('附件03_墨西哥海外仓安全检查记录.xlsx','墨西哥海外仓'),
            'SH': ('附件04_上海体验店安全检查记录.xlsx','上海体验店'),
            'CD': ('附件05_成都体验店安全检查记录.xlsx','成都体验店')}
for code, (fname, fname_cn) in FAC_FILE.items():
    rows = []
    for idx, r in enumerate(W.CHECKS[code], 1):
        rows.append([idx, r['cat'], r['name'], r['zone'], r['verdict'], r['sit'],
                     r['desc'], r['insp_sev'] if r['verdict']=='不符合' else '',
                     r['photo'], r['date']])
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '检查记录'
    style_sheet(ws, ['序号','检查类别','检查项','检查区域','判定','情形码','客观描述','检查员建议等级','照片编号','检查日期'],
        rows, [6,14,20,20,10,10,60,14,10,12],
        f'棉朵BloomBaby · {fname_cn}安全检查记录（{W.FAC[code]["inspect"]}）',
        notes=['口径：判定∈（符合、不符合、不适用）；不符合行的"情形码"对应附件07严重度矩阵；"检查员建议等级"为检查员主观建议，仅供参考（RI-02矩阵优先）；照片编号对应现场影像档案。'])
    wb.save(ATT/fname)

# ============ 附件06 历史缺陷台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '历史缺陷台账'
hrows = [[h[0], h[1], W.FAC[h[1]]['name'], W.ITEM[h[2]]['name'], h[3],
          W.SITUATIONS[h[3]][0], h[3] and W.SIT_SEV[h[3]], h[4], h[5], h[6]] for h in W.HISTORY]
style_sheet(ws, ['历史编号','设施','检查项','情形码','情形描述','严重度','发现日期','整改状态','备注'],
    hrows, [10,8,22,10,34,10,12,14,30],
    '棉朵BloomBaby · 历史缺陷台账（2025-07~09季度检查及复查）',
    notes=['口径：整改状态∈（已关闭(复检合格)、整改中、逾期未整改、已关闭-复发）；本台账用于重复缺陷判定（RI-05），仅收录2025-07-01以来记录。'])
wb.save(ATT/'附件06_历史缺陷台账.xlsx')

# ============ 附件07 判定与登记规则 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '严重度矩阵'
srows = [[k, W.SITUATIONS[k][0], W.SITUATIONS[k][1], W.SEV_NAME[W.SITUATIONS[k][1]]] for k in W.SITUATIONS]
style_sheet(ws, ['情形码','情形描述','严重度','等级名称'],
    srows, [10,60,10,10],
    '棉朵BloomBaby · 安全检查缺陷严重度判定矩阵（58个情形码）',
    notes=['口径：S1致命=直接造成人员伤亡或重大财产损失风险；S2严重=可能造成人员伤害或违反法规强制要求；S3一般=管理不规范短期不直接伤人；S4轻微=环境秩序问题。缺陷严重度以本矩阵为唯一判定依据（RI-02）。'])
ws2 = wb.create_sheet('登记规则')
RULES = [
 ('RI-01','核验范围','以附件02~05四份检查记录为唯一数据源；判定=不符合的行生成缺陷记录，判定=符合或不适用的行不生成缺陷。','附件02~05判定列'),
 ('RI-02','严重度判定','缺陷严重度以"严重度矩阵"中情形码对应等级为准；检查记录中"检查员建议等级"仅为检查员主观建议，与矩阵不一致时以矩阵为准。','附件07严重度矩阵'),
 ('RI-03','情形码合法性','缺陷情形码必须属于该检查项在附件01"合法情形码"集合内；不属于者按数据错误处理并在报告中说明。','附件01检查项目录'),
 ('RI-04','缺陷编号','缺陷编号DEF-001起按序编号：先按附件02→03→04→05文件顺序，再按文件内"序号"列顺序；每条不符合行对应一个缺陷编号。','本规则'),
 ('RI-05','重复缺陷判定','同一设施+同一检查项+同一情形码，在90天内（以本次检查日期往前推90天）于附件06历史缺陷台账中存在记录，且该历史记录整改状态∈（整改中、逾期未整改、已关闭-复发）的，本次缺陷标记为"重复缺陷"；历史状态=已关闭(复检合格)的不算重复缺陷。','附件06历史缺陷台账'),
 ('RI-06','统计口径','缺陷总数=四份检查记录中判定=不符合的行数；按严重度/设施/检查类别分组计数须与登记明细一致，各分组计数之和=缺陷总数。','本规则'),
 ('RI-07','登记字段','缺陷登记明细须含：缺陷编号、设施、检查类别、检查项、检查区域、情形码、情形描述、严重度、客观描述、照片编号、检查日期、重复缺陷标记、命中历史编号。','本规则'),
 ('RI-08','优先标注','严重度为S1或S2的缺陷在登记表中标注"优先整改"，供后续整改计划引用；该标注不改变严重度判定。','本规则'),
]
style_sheet(ws2, ['规则编号','规则名称','规则内容','判定依据'],
    [list(r) for r in RULES], [10,16,95,24],
    '棉朵BloomBaby · 缺陷判定与登记规则（RI-01~RI-08，安全管理部2025-10-31版）',
    notes=['适用范围：2025Q4前综合安全检查缺陷登记；判定顺序：RI-01圈定范围→RI-03校验情形码→RI-02定严重度→RI-04编号→RI-05重复判定→RI-06/07/08输出。'])
wb.save(ATT/'附件07_缺陷判定与登记规则.xlsx')

# ============ 交付物 ============
wbk = openpyxl.Workbook()
w = wbk.active; w.title = '缺陷登记明细'
hdr = ['缺陷编号','设施','设施名称','检查类别','检查项','检查区域','情形码','情形描述','严重度','严重度名称','客观描述','照片编号','检查日期','重复缺陷','命中历史编号','优先整改']
drows = [[d['no'], d['fac'], W.FAC[d['fac']]['name'], d['cat'], d['item_name'], d['zone'],
          d['sit'], d['sit_desc'], d['sev'], d['sev_name'], d['desc'], d['photo'],
          d['date'], '是' if d['repeat'] else '否',
          '、'.join(d['hist_ids']) if d['hist_ids'] else '',
          '是' if d['sev'] in ('S1','S2') else '否'] for d in reg]
style_sheet(w, hdr, drows, [10,8,14,14,18,16,10,30,8,10,50,10,12,10,16,10],
    '棉朵BloomBaby · 2025Q4安全检查缺陷登记明细（基准日2025-10-31）',
    notes=['口径：严重度按RI-02矩阵判定；重复缺陷按RI-05判定；优先整改=S1/S2（RI-08）。'])

w = wbk.create_sheet('缺陷统计')
# 按严重度
sev_rows = [[s, W.SEV_NAME[s], derived['sev_dist'].get(s,0)] for s in ['S1','S2','S3','S4']]
sev_rows.append(['合计','',len(reg)])
style_sheet(w, ['严重度','等级名称','缺陷数'], sev_rows, [10,10,10], '按严重度统计', notes=None)
# 追加按设施×严重度矩阵（同sheet下方）
w2 = wbk.create_sheet('分组统计')
fac_sev = Counter((d['fac'], d['sev']) for d in reg)
cat_c = Counter(d['cat'] for d in reg)
rows1 = [['设施','S1','S2','S3','S4','合计']]
for f in W.FACILITIES:
    c = f['code']
    rows1.append([f'{c} {f["name"]}'] + [fac_sev.get((c,s),0) for s in ['S1','S2','S3','S4']] + [sum(fac_sev.get((c,s),0) for s in ['S1','S2','S3','S4'])])
rows1.append(['合计'] + [derived['sev_dist'].get(s,0) for s in ['S1','S2','S3','S4']] + [len(reg)])
style_sheet(w2, rows1[0], rows1[1:], [20,8,8,8,8,8], '按设施×严重度分布', notes=None)
# 第二个统计块放类别
w3 = wbk.create_sheet('类别统计')
crows = [[c, cat_c[c]] for c in sorted(cat_c, key=lambda x:-cat_c[x])]
crows.append(['合计', len(reg)])
style_sheet(w3, ['检查类别','缺陷数'], crows, [20,10], '按检查类别统计', notes=None)

w = wbk.create_sheet('重复缺陷清单')
rrows = [[d['no'], d['fac'], W.FAC[d['fac']]['name'], d['item_name'], d['sit'],
          d['sev'], '、'.join(d['hist_ids']), d['desc'][:40]] for d in reg if d['repeat']]
style_sheet(w, ['缺陷编号','设施','检查项','情形码','严重度','命中历史编号','客观描述摘要'],
    rrows, [10,8,20,10,8,14,50], '重复缺陷清单（共10条）',
    notes=['口径：重复缺陷=同设施+同检查项+同情形码在90天内历史台账存在且历史状态∈（整改中、逾期未整改、已关闭-复发）（RI-05）。'])

w = wbk.create_sheet('口径说明')
for row in [['项目','说明'],
 ['数据源','附件02~05四份设施检查记录（判定=不符合行）+附件06历史缺陷台账+附件07规则'],
 ['缺陷总数','71条（判定=不符合行数）'],
 ['严重度','按附件07情形码→严重度矩阵判定，检查员建议等级仅参考'],
 ['重复缺陷','10条，命中历史编号见重复缺陷清单'],
 ['编号规则','DEF-001~DEF-071，按附件02→05顺序+文件内行序'],
 ['优先整改','S1/S2缺陷42条标注"优先整改"'],
 ['基准日','2025-10-31']]:
    w.append(row)
for row in w.iter_rows(min_row=2):
    for c in row: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical='top')
w.column_dimensions['A'].width=14; w.column_dimensions['B'].width=110
wbk.save(DEL/'2025Q4安全检查缺陷登记表.xlsx')
print('deliverable saved')
