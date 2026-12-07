#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# 任务 7705057372661731108 —— 交付物《Amazon US刊登内容合规审查与修正表》
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
from wave03_master import load_hs
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from collections import Counter, defaultdict

ROOT = '/Users/pray/project/xpert/answers/7705057372661731108'
DEL = os.path.join(ROOT, 'deliverables')
HS = load_hs()
D = json.load(open(os.path.join(ROOT,'tmp','derived.json')))
SKUS=D['skus']; EXP=D['expected_defects']; FIX=D['fix_titles']; TL=D['title_lens']
L=D['listings']

HDR_FILL=PatternFill('solid',fgColor='1F4E78'); HDR_FONT=Font(bold=True,color='FFFFFF',size=10)
THIN=Border(*[Side(style='thin',color='B0B0B0')]*4)
WRAP=Alignment(wrap_text=True,vertical='top'); CTR=Alignment(horizontal='center',vertical='center',wrap_text=True)
def sheet_write(ws,rows,widths=None):
    for r in rows: ws.append(r)
    for row in ws.iter_rows():
        for c in row: c.alignment=WRAP; c.border=THIN
    if widths:
        for i,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=w
    for c in ws[1]: c.fill=HDR_FILL; c.font=HDR_FONT; c.alignment=CTR
def style_title(ws,title,ncols):
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=ncols)
    c=ws.cell(1,1,title); c.font=Font(bold=True,size=12); c.alignment=Alignment(vertical='center')
    ws.row_dimensions[1].height=24

# 按SKU聚合缺陷
by_sku=defaultdict(list)
for e in EXP: by_sku[e[0]].append(e)

# 发布建议判定
BLOCK={'TP-02','CM-50','CS-200','BB-1000','SW-60','CM-90','MP-60','BF-150'}
def advise(sku):
    n=len(by_sku[sku])
    if n==0: return '可直接发布'
    if sku in BLOCK: return '阻断·须补证后发布'
    return '需修正后发布'

wb=openpyxl.Workbook()

# Sheet1 审查明细
ws=wb.active; ws.title='审查明细'
style_title(ws,f'Amazon US刊登内容合规审查明细（15个SKU，审查基准日2025-11-01）',12)
rows=[['SKU编码','商品名称','一级类目','标题字符数','标题检查','五点描述检查','图片检查','属性检查','缺陷数','发布建议','主要缺陷摘要','备注']]
for sku in SKUS:
    defs=by_sku[sku]
    tdefs=[d for d in defs if d[1]=='标题']; bdefs=[d for d in defs if d[1] in('五点描述','描述')]
    idefs=[d for d in defs if d[1]=='图片']; adefs=[d for d in defs if d[1]=='属性']
    tl=TL[sku]; imgs=L[sku]['imgs']; bg=L[sku]['main_bg']
    tcheck='违规' if tdefs else '合规'
    bcheck=f'违规{len(bdefs)}处' if bdefs else '合规'
    icheck='违规' if idefs else '合规'
    acheck='违规' if adefs else '合规'
    summary='；'.join(d[3][:30] for d in defs[:3])+('…' if len(defs)>3 else '')
    rows.append([sku,HS[sku]['name'],HS[sku]['cat'],tl,tcheck,
                 bcheck, f'{imgs}张/{bg}', acheck, len(defs), advise(sku), summary,'—'])
sheet_write(ws,rows,[10,20,9,10,10,14,14,10,8,16,60,6])

# Sheet2 缺陷明细
ws=wb.create_sheet('缺陷明细')
style_title(ws,f'刊登内容缺陷明细（共{len(EXP)}处）',7)
rows=[['缺陷编号','SKU编码','商品名称','审查字段','规则编号','问题描述','修正建议']]
for i,e in enumerate(EXP,1):
    rows.append([f'D{i:02d}',e[0],HS[e[0]]['name'],e[1],e[2],e[3],e[4]])
sheet_write(ws,rows,[9,10,20,10,16,60,44])

# Sheet3 禁用词命中
ws=wb.create_sheet('禁用词命中')
style_title(ws,'禁用词与受限宣称命中清单',5)
HITS=[
 ('NB-DB01','标题/描述','best,guaranteed','LT-05/LT-11','bullet5"Best value...guaranteed"'),
 ('FW-80','标题','★','LT-03','标题末尾含★符号'),
 ('FW-80','五点描述','kills germs and bacteria(99.9% pure water)','LT-12','清洁型湿巾宣称杀菌，超备案功能'),
 ('BF-150','五点描述','FDA approved','LT-12/WL-FDA','510(k)待补却宣称approved'),
 ('SC-250','五点描述','100%,guaranteed forever','LT-11','绝对化防漏宣称'),
 ('FM-02','标题','BLOOMBABY(全大写)','LT-02','标题全大写'),
 ('FM-02','五点描述','Certified organic','LT-12/WL-organic','无有机认证'),
 ('BS-4P','标题','Egyptian cotton','LT-12','材质宣称与实物纯棉不符'),
 ('CM-90','标题','Orthopedic','LT-06/WL-orthopedic','医疗/矫形宣称'),
 ('CM-90','五点描述','Orthopedic-grade,Doctor recommended','LT-06/WL-doctor','医疗功效+医生推荐'),
 ('MP-60','五点描述','100% waterproof','LT-11','绝对化防水宣称'),
 ('MP-60','描述','Cure diaper rash','LT-06/WL-cure','治疗宣称'),
 ('BS-300','标题','Organic','LT-12/WL-organic','无有机认证'),
 ('CM-50','标题','FDA Approved','LT-12/WL-FDA','认证宣称待补'),
 ('CM-50','五点描述','treats and cures diaper rash,FDA approved','LT-06/LT-12','治疗+认证双违规'),
 ('TK-100','五点描述','safest,the safest educational toys','LT-11','绝对安全宣称'),
 ('SW-60','标题','Physical Therapy','LT-06','康复宣称'),
 ('SW-60','五点描述','physical therapy and occupational therapy','LT-06','康复宣称'),
 ('BB-1000','五点描述','Airplane travel approved','LT-12/WL-airline','无航空批准文件'),
 ('CS-200','标题','FMVSS 213 Certified','LT-12/WL-FMVSS','认证待补却宣称certified'),
 ('CS-200','五点描述','safest choice','LT-11','绝对安全宣称'),
 ('CS-200','五点描述','FMVSS 213 certified','LT-12/WL-FMVSS','同上'),
 ('TP-02','标题','Medical Grade','LT-06/WL-medical grade','医疗级宣称'),
 ('TP-02','五点描述','Diagnose fever','LT-06/WL-diagnose','诊断宣称'),
]
rows=[['SKU编码','命中位置','命中词/短语','关联规则','说明']]+HITS
sheet_write(ws,rows,[10,12,44,18,44])

# Sheet4 标题修正对照
ws=wb.create_sheet('标题修正对照')
style_title(ws,'刊登标题修正对照（修正后均≤200字符且无禁用词）',5)
rows=[['SKU编码','原标题字符数','原标题（截断显示）','修正标题','修正字符数','是否达标']]
for sku in SKUS:
    orig=L[sku]['title']; fix=FIX[sku]
    rows.append([sku,len(orig),orig[:60]+'…' if len(orig)>60 else orig,fix,len(fix),'达标' if len(fix)<=200 else '超限'])
sheet_write(ws,rows,[10,12,64,70,10,9])

# Sheet5 汇总统计
ws=wb.create_sheet('汇总统计')
style_title(ws,'刊登内容审查汇总统计（基准日2025-11-01）',4)
rows=[['统计项','数值','说明',''],]
# recompute rows properly
rows=[['统计项','数值','说明']]
tot_def=len(EXP)
rows.append(['审查SKU数','15','附件01全部SKU'])
rows.append(['缺陷总数',str(tot_def),'覆盖标题/描述/图片/属性四字段'])
# by rule prefix
pref=Counter()
for e in EXP:
    r=e[2].split('/')[0].split('-')[0]
    pref[r]+=1
rows.append(['标题类缺陷(LT-01~08)',str(sum(1 for e in EXP if e[1]=='标题')),'字符数/禁用词/绝对词/认证宣称'])
rows.append(['描述类缺陷(LT-10~14)',str(sum(1 for e in EXP if e[1] in('五点描述','描述'))),'绝对词/功效宣称/认证宣称'])
rows.append(['图片类缺陷(LT-20~22)',str(sum(1 for e in EXP if e[1]=='图片')),'张数不足/主图底色/场景图'])
rows.append(['属性类缺陷(LT-23~25)',str(sum(1 for e in EXP if e[1]=='属性')),'必填属性缺失/取值错误'])
adv=Counter(advise(s) for s in SKUS)
rows.append(['可直接发布SKU数',str(adv.get('可直接发布',0)),'无缺陷'])
rows.append(['需修正后发布SKU数',str(adv.get('需修正后发布',0)),'删改文案即可'])
rows.append(['阻断·须补证SKU数',str(adv.get('阻断·须补证后发布',0)),'医疗/安全认证宣称待补证'])
# 规则命中top
rulec=Counter(e[2].split('/')[0] for e in EXP)
rows.append(['缺陷最多规则',rulec.most_common(1)[0][0] if rulec else '—',f'命中{rulec.most_common(1)[0][1] if rulec else 0}处' if rulec else ''])
rows.append(['禁用词命中条目','24','附件02禁用词清单命中明细见"禁用词命中"sheet'])
sheet_write(ws,rows,[24,10,70])

wb.save(os.path.join(DEL,'Amazon US刊登内容合规审查与修正表.xlsx'))
print('deliverable saved; defects:',tot_def)
print('advise:',dict(adv))
