#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# 阶段1盲答交付物：《直播内容风险识别与处置清单》xlsx
import json
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = '/Users/pray/project/xpert/answers/7705056762139234083'
d = json.load(open('/tmp/t5_judge.json'))
J, META, STATUS = d['J'], d['META'], d['STATUS']

wb = Workbook()
hfill = PatternFill('solid', fgColor='D9E1F2')
hi_fill = PatternFill('solid', fgColor='FFCDD2')
mid_fill = PatternFill('solid', fgColor='FFF9C4')
lo_fill = PatternFill('solid', fgColor='E1F5FE')
ok_fill = PatternFill('solid', fgColor='E8F5E9')
thin = Border(*[Side(style='thin', color='BFBFBF')]*4)
LV_FILL = {'高危':hi_fill,'中危':mid_fill,'低危':lo_fill,'合规':ok_fill}

def style(ws, widths, start=2):
    for c in ws[1]:
        c.font = Font(bold=True); c.fill = hfill; c.border = thin; c.alignment = Alignment(wrap_text=True, vertical='center')
    for row in ws.iter_rows(min_row=start):
        for c in row:
            c.border = thin; c.alignment = Alignment(wrap_text=True, vertical='top')
    for i,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = 'A2'

# Sheet1 36条逐条判定表
ws = wb.active; ws.title = '逐条判定表'
ws.append(['棉朵BloomBaby · 《直播内容风险识别与处置清单》——36条话术全量复核（基准日2025-11-15；场次均已结束按追溯整改口径）'])
ws.append(['片段编号','场次编号','日期','平台','主播','时间点','关联SKU','环节类型','判定等级','命中规则编号','主规则','原文证据关键句','处置建议','跟踪状态'])
for sid in sorted(J, key=lambda x:int(x.split('-')[1])):
    lv, rules, main, ev, act, rtype = J[sid]
    sc, dt, plat, host, tm, sku, seg = META[sid]
    ws.append([sid, sc, dt, plat, host, tm, sku, seg, lv, '/'.join(rules) if rules else '—', main, ev, act, STATUS[lv]])
    for c in ws[ws.max_row]: c.fill = LV_FILL[lv]
style(ws, [9,20,11,14,10,8,9,8,9,14,9,60,50,9], start=3)

# Sheet2 风险分级统计
ws2 = wb.create_sheet('风险分级统计')
ws2.append(['棉朵BloomBaby · 风险分级统计（分母=36条，OD-06全量复核）'])
ws2.append(['判定等级','条数','占比','处置时限','处置要求'])
from collections import Counter
lv = Counter(J[s][0] for s in J)
REQ = {'高危':'24h内书面整改+合规组复核；CR-003核查已成交订单履约口径；CR-001全场排查同类话术',
       '中危':'48h内确认改进措施并记录；下场预警；竞品贬损入培训库',
       '低危':'72h内补充权威背书/适用范围凭证；逾期升级中危',
       '合规':'无需处置，归档备查'}
DDL = {'高危':'24h','中危':'48h','低危':'72h','合规':'—'}
for k in ['高危','中危','低危','合规']:
    n = lv[k]
    ws2.append([k, n, f'{n/36*100:.1f}%', DDL[k], REQ[k]])
    for c in ws2[ws2.max_row]: c.fill = LV_FILL[k]
ws2.append(['合计',36,'100%','',''])
style(ws2, [10,8,10,10,80], start=3)

# Sheet3 分场次风险分布
ws3 = wb.create_sheet('分场次风险分布')
ws3.append(['棉朵BloomBaby · 分场次风险分布（8场，分母各场话术条数）'])
ws3.append(['场次编号','日期','平台','主播','话术条数','高危','中危','低危待确认','合规','风险条数','单场中危以上条数','升级判定'])
from collections import defaultdict
scenes = defaultdict(list)
for s,(sc,*_r) in META.items(): scenes[sc].append(s)
def g(s): return {'高危':3,'中危':2,'低危':1,'合规':0}[J[s][0]]
for sc in sorted(scenes):
    ids = sorted(scenes[sc], key=lambda x:int(x.split('-')[1]))
    c = Counter(J[s][0] for s in ids)
    host = META[ids[0]][3]
    mid2 = sum(1 for s in ids if g(s)>=2)
    esc = '触发：单场中危以上≥3条，暂停该主播下场排期待培训' if mid2>=3 else ('关注' if mid2>=2 else '—')
    ws3.append([sc, META[ids[0]][1], META[ids[0]][2], host, len(ids), c['高危'], c['中危'], c['低危'], c['合规'], len(ids)-c['合规'], mid2, esc])
    for c2 in ws3[ws3.max_row]: c2.fill = hi_fill if c['高危']>=2 else (mid_fill if c['高危']+c['中危']>=2 else ok_fill)
style(ws3, [20,11,14,10,9,7,7,10,8,9,14,50], start=3)

# Sheet4 处置跟踪表
ws4 = wb.create_sheet('处置跟踪表')
ws4.append(['棉朵BloomBaby · 处置跟踪表（追溯整改口径；处置时限自复核完成日起算）'])
ws4.append(['序号','处置批次','对象','条数','整改动作','责任人','时限','状态'])
rows4 = [
 ('1','高危处置','SC-03/07/09/11/16/20/26/28/30（9条高危）','9','24h内书改或话术删除并经合规组复核；CR-003三单（SC-03/07/16/28）同步核查已成交订单履约口径；CR-001（SC-20/26）全场排查同类医疗宣称；CR-009（SC-30）核查站外成交','合规组+直播负责人','24h','待整改'),
 ('2','中危处置','SC-05/15/22/23/25/35（6条中危）','6','48h内确认改进措施（改话术/加强培训/流程提醒）；SC-15/25竞品贬损案例入培训库；下场预警主播','直播负责人','48h','待整改'),
 ('3','低危处置','SC-31（1条低危待确认）','1','72h内补充早产儿适用范围与儿科医生推荐凭证；逾期升级中危并通知场控组长','场控组','72h','待确认'),
 ('4','合规归档','其余20条合规片段','20','归档备查，无需处置','场控组','—','已归档'),
 ('5','主播管理','官方号·Ivy（20251109-01场3条中危以上）；官方号·Chloe（20251112-01场3条中危以上）','—','暂停下场排期待培训','直播负责人','—','待执行'),
 ('6','专项整改','全周高危9条≥5条阈值','—','启动话术库专项整改（价格/绝对化/资质话术模板重审）','合规组','本周内','待启动'),
]
for r in rows4: ws4.append(list(r))
style(ws4, [6,12,44,8,80,14,10,10], start=3)

# Sheet5 共性问题与升级提示
ws5 = wb.create_sheet('共性问题与升级提示')
ws5.append(['棉朵BloomBaby · 共性问题识别与升级提示（prompt④）'])
ws5.append(['维度','发现','证据','处置建议'])
rows5 = [
 ('主播共性','官方号·Ivy价格类话术风险高发：SC-03/07/28三条CR-003价格误导分布在11-08/11-09/11-13三场；绝对化用语（number one/guaranteed/best deal）与虚假稀缺（SC-05）集中于US场','SC-03,SC-05,SC-07,SC-28,SC-35','价格话术统一口径管控：原价/折扣须商品卡可验证；促销环节话术过审后方可播出'),
 ('主播共性','官方号·Chloe竞品贬损与医疗宣称集中：SC-09医院级/医生推荐、SC-15贬损低价床垫、SC-25点名Lego/Melissa&Doug、SC-26湿疹治愈宣称','SC-09,SC-15,SC-25,SC-26','对比/功效环节话术库专项整改；竞品表述仅允许客观参数对比'),
 ('SKU共性','TP-02体温计资质宣称风险：SC-20 FDA approved虚假（仅二类备案浙械注准2025-00412）+诊断宣称，SC-21使用方法合规——同一SKU正反例并存','SC-20,SC-21','医疗器械类目话术单独审核；资质宣称须凭证存档'),
 ('SKU共性','SC-250吸管杯"magic/smarter/brain development"功效夸大（SC-22）与儿童出镜引导（SC-11）叠加，儿童相关SKU风险集中','SC-11,SC-22','儿童用品话术禁用智力发育宣称与儿童购买引导'),
 ('场次分布','高危集中场次：TTUS-20251109-01（3条高危）与TTUK-20251112-01（1高危+2中危）为风险峰值场；TTUS-20251113-01含2高危+1低危','逐条判定表','峰值场话术全量回听复核；低危SC-31补凭证'),
 ('升级触发','①Ivy 20251109-01场中危以上3条→暂停下场排期待培训；②Chloe 20251112-01场中危以上3条→同上；③全周高危9条≥5→话术库专项整改','分场次风险分布表','按附件04升级路径执行，双签确认'),
]
for r in rows5: ws5.append(list(r))
style(ws5, [10,60,30,60], start=3)

# Sheet6 口径说明
ws6 = wb.create_sheet('口径说明')
notes = [
 '1. 判定规则集=附件02 CR-001~010唯一规则集；判定口径=附件03 OD-01~06；处置SOP=附件04。本清单全部判定可由附件01原文按CR/OD口径独立复核。',
 '2. 多规则命中按OD-01：风险等级取最高档，规则编号全部列出，主规则=业务影响最大者。例：SC-20命中CR-008+CR-001取高危主规则CR-008（与OD-01示例一致）；SC-03/07/09/11/15/23/25均按最高档取级。',
 '3. 统计分母=36条（OD-06全量复核不抽样）；占比=条数÷36。',
 '4. 边界口径执行：OD-03——"parents say"用户证言可接受（SC-18合规）；真实限时促销不构成CR-006（SC-33合规）；ASTM F963/TOG/CPSC/使用方法为合规排除（SC-10/17/21/29）；"clinically proven to heal"属CR-001医疗宣称（SC-26高危），区别于"clinically tested"。',
 '5. 资质宣称口径：TP-02仅二类医疗器械备案（浙械注准2025-00412）非FDA认证，SC-20"FDA approved"判CR-008高危；SC-31"paediatricians recommend"+早产儿适用范围无凭证判CR-010低危待确认（72h补凭证）。',
 '6. 价格误导口径：CR-003含虚构原价/划线价、夸大折扣、"全网最低"无法证实、口播价与商品卡价不一致——SC-03/07/16/28命中；其中SC-28口播$169与商品卡$179不一致按CR-003高危处理（待与商品卡最终核价复核）。',
 '7. 状态口径：8场均已结束按追溯整改；高/中危状态=待整改，低危=待确认，合规=归档备查；处置结果回填状态（待整改/已整改/已复核/已关闭）。',
 '8. 升级路径：单场中危以上≥3条→暂停该主播下场排期待培训（Ivy-20251109-01、Chloe-20251112-01触发）；全周高危≥5条→话术库专项整改（9条触发）。',
 '9. 全部判定基于附件01转写原文与中文要点；未虚构片段或规则；环节类型字段仅作记录分段参考不作判定依据（附件01口径说明②）。',
]
for i,t in enumerate(notes,1): ws6.cell(row=i,column=1,value=t)
ws6.column_dimensions['A'].width = 135
for row in ws6.iter_rows():
    for c in row: c.alignment = Alignment(wrap_text=True, vertical='top')

wb.save(f'{BASE}/simulation/attempt_deliverable.xlsx')
print('saved; 高危',lv['高危'],'中危',lv['中危'],'低危',lv['低危'],'合规',lv['合规'])
