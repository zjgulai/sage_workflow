#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# 任务 7705057402400182058 —— 交付物《跨境商品页面发布就绪度审查表》
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
from wave03_master import load_hs
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from collections import Counter, defaultdict

ROOT='/Users/pray/project/xpert/answers/7705057402400182058'
DEL=os.path.join(ROOT,'deliverables')
HS=load_hs()
D=json.load(open(os.path.join(ROOT,'tmp','derived.json')))
ROWS=D['rows']; CERT=D['cert']
CHANNEL={'DE':'Amazon DE','UK':'Amazon UK','MX':'Mercado Libre MX'}
CUR_OK={'DE':'EUR','UK':'GBP','MX':'MXN'}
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

ELEC={'FM-02','PT-03','TP-02'}; COSM={'CM-50','SK-Lotion'}
def cert_rule(sku,mkt,certname):
    if mkt=='MX': return 'RU-15'
    if sku in COSM: return 'RU-14'
    if sku in ELEC: return 'RU-12'
    return 'RU-13'

# ============ 逐行缺陷判定 ============
DEFECTS=[]   # (sku,mkt,rule,field,问题,建议)
VERDICT={}
for r in ROWS:
    sku,m=r['sku'],r['mkt']; issues=[]
    # 认证门控
    for c in CERT[sku]['req'][m]:
        if c=='—': continue
        st=CERT[sku]['st'].get(c,'待补')
        if st=='待补':
            issues.append((cert_rule(sku,m,c),f'认证[{c}]状态=待补',f'补齐{c}认证文件后方可发布'))
    # 语言
    if m=='DE':
        if r['tlang']!='de': issues.append(('RU-01','标题语言=英文(应为德语)','重译为德语标题'))
        if r['dlang']!='de': issues.append(('RU-01','描述语言非德语','重译为德语描述'))
    elif m=='UK':
        if r['tlang']!='en': issues.append(('RU-02','标题语言非英式英语','重译为英式英语'))
        if r['dlang']!='en': issues.append(('RU-02','描述语言非英语','重译为英语描述'))
    else:
        if r['tlang'] not in ('es',): issues.append(('RU-03',f'标题语言={r["tlang"]}(应为西班牙语)','重译为西班牙语'))
        if r['dlang']!='es': issues.append(('RU-03',f'描述语言={r["dlang"]}(应为西班牙语)','重译为西班牙语'))
    # 图片
    if m=='MX':
        if r['img_n']<3: issues.append(('RU-07',f'图片{r["img_n"]}张<3张','补足至≥3张且首图为产品图'))
        if r['bg']!='白底': issues.append(('RU-07',f'首图底色={r["bg"]}','首图改为白底产品图'))
    else:
        if r['bg']!='白底': issues.append(('RU-06',f'主图底色={r["bg"]}','主图改为白底、产品占比≥85%'))
        if r['img_n']<6: issues.append(('RU-06',f'图片{r["img_n"]}张<6张','补足至≥6张'))
    # 币种
    if r['cur']!=CUR_OK[m]:
        issues.append(({ 'DE':'RU-08','UK':'RU-09','MX':'RU-10'}[m],f'价格币种={r["cur"]}(应为{CUR_OK[m]})','改为'+CUR_OK[m]+'计价'))
    # 变体
    if 'child缺价格' in r['variant']:
        issues.append(('RU-11','变体组内子SKU缺价格','补齐全部变体SKU价格与库存'))
    # 单位
    if m in ('DE','UK') and ('lb' in r['wt'] or 'in' in r['dim']):
        issues.append(('RU-16',f'规格含英制单位(重量{r["wt"]}/尺寸{r["dim"]})','改为公制kg/cm/ml/°C'))
    if m=='MX' and ('lb' in r['wt'] or 'in' in r['dim']):
        issues.append(('RU-17',f'规格含英制单位(重量{r["wt"]}/尺寸{r["dim"]})','改为公制kg/cm/ml/°C'))
    # 属性完整性：attr须包含附件02必填属性子串
    miss=[s for s in D['attr_req'][sku] if s not in r['attr']]
    if miss:
        issues.append(('RU-04' if m!='MX' else 'RU-05',f'必填属性缺失[{",".join(miss)}]','补齐类目必填属性:'+','.join(miss)))
    for it in issues: DEFECTS.append((sku,m)+it)
    has_cert=any(i[0] in ('RU-12','RU-13','RU-14','RU-15') for i in issues)
    VERDICT[(sku,m)]='阻断·须补证' if has_cert else ('需修正后发布' if issues else '可直接发布')

# 缺陷字段名映射
FIELD_NAME={'RU-01':'标题/描述语言','RU-02':'标题/描述语言','RU-03':'标题/描述语言',
 'RU-04':'必填属性','RU-05':'必填属性','RU-06':'主图/图片','RU-07':'图片',
 'RU-08':'价格币种','RU-09':'价格币种','RU-10':'价格币种','RU-11':'变体完整性',
 'RU-12':'电气认证','RU-13':'婴幼儿用品认证','RU-14':'化妆品合规','RU-15':'MX认证',
 'RU-16':'规格单位','RU-17':'规格单位','RU-18':'认证宣称'}

print('total defects',len(DEFECTS))
print('verdicts',Counter(VERDICT.values()))
print('by mkt',Counter(d[1] for d in DEFECTS))
print('by rule',Counter(d[2] for d in DEFECTS))

# ============ 交付物 ============
wb=openpyxl.Workbook()
ws=wb.active; ws.title='口径说明'
style_title(ws,'跨境商品页面发布就绪度审查表 · 口径说明（基准日2025-11-01）',2)
for r in [
 ['项目','内容'],
 ['数据来源','附件01多市场刊登草稿(14SKU×3市场=42行)、附件02发布规范RU-01~18、附件03SKU合规档案、附件04价格库存配置'],
 ['市场口径','DE=Amazon德国站(德语/EUR/公制)、UK=Amazon英国站(英式英语/GBP/公制)、MX=Mercado Libre墨西哥站(西班牙语/MXN/公制)'],
 ['判定规则','语言(RU-01~03)、必填属性(RU-04~05)、图片(RU-06~07)、币种(RU-08~10)、变体(RU-11)、认证门控(RU-12~15)、规格单位(RU-16~17)、认证宣称(RU-18)'],
 ['认证口径','所需认证以附件03合规档案为准；状态=待补即阻断；EU电气需CE、玩具EN71、座椅ECE R44/04或R129(不接受FMVSS)、婴儿车EN1888、背带EN13209、睡袋EN16782；EU化妆品需CPNP+INCI；MX电器NOM-019、玩具NOM-252、化妆品COFEPRIS'],
 ['单位口径','三市场规格单位均为公制kg/cm/ml/°C；出现lb/in即违规(与本地化规格单位换算表口径一致)'],
 ['发布建议','可直接发布=无缺陷；需修正后发布=仅内容/图片/币种/单位缺陷可修正；阻断·须补证=必需认证待补'],
]: ws.append(r)
for row in ws.iter_rows():
    for c in row: c.alignment=WRAP; c.border=THIN
for i,w in enumerate([14,110],1): ws.column_dimensions[get_column_letter(i)].width=w
for c in ws[1]: c.fill=HDR_FILL; c.font=HDR_FONT; c.alignment=CTR

# Sheet2 就绪度明细
ws=wb.create_sheet('就绪度明细')
style_title(ws,'跨境商品页面发布就绪度明细（14个SKU×3市场=42行）',10)
ws.append(['SKU编码','商品名称','市场','渠道','标题语言','描述语言','图片(张/底色)',
           '币种','规格单位','认证门控','缺陷数','发布建议'])
for c in ws[2]: c.fill=HDR_FILL; c.font=HDR_FONT; c.alignment=CTR; c.border=THIN
vcount=Counter()
for r in ROWS:
    sku,m=r['sku'],r['mkt']
    n=sum(1 for d in DEFECTS if d[0]==sku and d[1]==m)
    cert_st='通过' if not any(CERT[sku]['st'].get(c,'待补')=='待补' for c in CERT[sku]['req'][m] if c!='—') else '待补'
    unit_ok='公制' if not ('lb' in r['wt'] or 'in' in r['dim']) else '含英制'
    row=[sku,HS[sku]['name'],m,CHANNEL[m],r['tlang'],r['dlang'],f"{r['img_n']}/{r['bg']}",
         r['cur'],unit_ok,cert_st,n,VERDICT[(sku,m)]]
    vcount[VERDICT[(sku,m)]]+=1
    ws.append(row)
for row in ws.iter_rows(min_row=3):
    for c in row: c.alignment=WRAP; c.border=THIN
for i,w in enumerate([10,20,7,18,10,10,14,8,10,10,8,14],1):
    ws.column_dimensions[get_column_letter(i)].width=w

# Sheet3 缺陷明细
ws=wb.create_sheet('缺陷明细')
style_title(ws,f'跨境商品页面发布缺陷明细（{len(DEFECTS)}处）',7)
ws.append(['缺陷编号','SKU编码','市场','规则编号','缺陷字段','问题描述','修正建议'])
for c in ws[2]: c.fill=HDR_FILL; c.font=HDR_FONT; c.alignment=CTR; c.border=THIN
for i,d in enumerate(DEFECTS,1):
    sku,m,rule,prob,sugg=d
    ws.append([f'D{i:02d}',sku,m,rule,FIELD_NAME.get(rule,'其他'),prob,sugg])
for row in ws.iter_rows(min_row=3):
    for c in row: c.alignment=WRAP; c.border=THIN
for i,w in enumerate([9,10,7,9,14,52,40],1):
    ws.column_dimensions[get_column_letter(i)].width=w

# Sheet4 认证门控清单
ws=wb.create_sheet('认证门控清单')
style_title(ws,'各市场必需认证与状态核对（阻断项）',6)
ws.append(['SKU编码','商品名称','市场','所需认证','认证状态','是否阻断'])
for r in ROWS:
    sku,m=r['sku'],r['mkt']
    for c in CERT[sku]['req'][m]:
        if c=='—': continue
        st=CERT[sku]['st'].get(c,'待补')
        ws.append([sku,HS[sku]['name'],m,c,st,'是·阻断' if st=='待补' else '否·通过'])
for row in ws.iter_rows(min_row=3):
    for c in row: c.alignment=WRAP; c.border=THIN
for i,w in enumerate([10,20,7,26,10,12],1):
    ws.column_dimensions[get_column_letter(i)].width=w
# 表头样式
for c in ws[2]: c.fill=HDR_FILL; c.font=HDR_FONT; c.alignment=CTR; c.border=THIN

# Sheet5 汇总统计
ws=wb.create_sheet('汇总统计')
style_title(ws,'跨境商品页面发布就绪度统计（基准日2025-11-01）',4)
rows=[['统计项','数值','说明']]
rows.append(['审查SKU数','14','附件01全部SKU'])
rows.append(['市场数','3','DE/UK/MX'])
rows.append(['刊登行数','42','14SKU×3市场'])
rows.append(['缺陷总数',str(len(DEFECTS)),'逐行规则判定'])
rows.append(['可直接发布',str(vcount['可直接发布']),'无缺陷行'])
rows.append(['需修正后发布',str(vcount['需修正后发布']),'内容/图片/币种/单位缺陷'])
rows.append(['阻断·须补证',str(vcount['阻断·须补证']),'必需认证待补'])
for m in ['DE','UK','MX']:
    rows.append([f'{m}市场缺陷数',str(sum(1 for d in DEFECTS if d[1]==m)),f'{m}站规则违反'])
for rule in sorted(set(d[2] for d in DEFECTS)):
    rows.append([f'规则{rule}命中',str(sum(1 for d in DEFECTS if d[2]==rule)),FIELD_NAME.get(rule,'')])
sheet_write(ws,rows,[24,10,60])

wb.save(os.path.join(DEL,'跨境商品页面发布就绪度审查表.xlsx'))
import collections
json.dump({'defects':[list(d) for d in DEFECTS],'verdict':{f'{k[0]}|{k[1]}':v for k,v in VERDICT.items()}},
          open(os.path.join(ROOT,'tmp','audit_result.json'),'w'),ensure_ascii=False,indent=1)
print('deliverable saved')
