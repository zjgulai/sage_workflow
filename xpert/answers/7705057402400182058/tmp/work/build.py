# -*- coding: utf-8 -*-
import json
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from collections import Counter, defaultdict

drafts=json.load(open('tmp/work/drafts.json'))
defects=json.load(open('tmp/work/defects.json'))
adv=json.load(open('tmp/work/advice.json'))
NAME={d['SKU编码']:d['商品名称'] for d in drafts}
MKT_NAME={'DE':'Amazon DE','UK':'Amazon UK','MX':'Mercado Libre MX'}

wb=Workbook()
thin=Side(style='thin',color='999999'); border=Border(left=thin,right=thin,top=thin,bottom=thin)
hf=PatternFill('solid',fgColor='D9E1F2'); bf=Font(bold=True); wrap=Alignment(wrap_text=True,vertical='top')
blk=PatternFill('solid',fgColor='F8CBAD'); fix=PatternFill('solid',fgColor='FFF2CC')

def hdr(ws,row,n):
    for c in range(1,n+1):
        cell=ws.cell(row=row,column=c);cell.font=bf;cell.fill=hf;cell.border=border;cell.alignment=wrap

# Sheet1 审查总表
ws=wb.active;ws.title='发布就绪度审查总表'
ws.append(['SKU编码','商品名称','市场','渠道','缺陷数','涉及规则','发布建议','核心缺陷摘要'])
hdr(ws,1,8)
rows=defaultdict(list)
for d in defects: rows[(d['SKU编码'],d['市场'])].append(d)
order=[(d['SKU编码'],d['市场']) for d in drafts]
for sku,mkt in order:
    ds=rows.get((sku,mkt),[])
    rules='、'.join(sorted({x['规则'] for x in ds}))
    # 摘要：非五点描述的缺陷优先
    key=[x for x in ds if x['字段']!='五点描述'][:3]
    if not key: key=ds[:1]
    summary='；'.join(f"{x['规则']}:{x['字段']}" for x in key)
    if len(ds)>len(key): summary+=f' 等共{len(ds)}项'
    a=adv[f'{sku}|{mkt}']
    ws.append([sku,NAME[sku],mkt,MKT_NAME[mkt],len(ds),rules,a,summary])
for row in ws.iter_rows(min_row=2):
    for c in row:
        c.border=border;c.alignment=wrap
        if c.column==7:
            c.fill=blk if c.value=='阻断·须补证' else fix
widths=[10,16,6,18,8,20,14,50]
for i,w in enumerate(widths,1):ws.column_dimensions[get_column_letter(i)].width=w
ws.freeze_panes='A2'

# Sheet2 缺陷清单
ws2=wb.create_sheet('缺陷清单')
ws2.append(['缺陷编号','SKU编码','商品名称','市场','规则编号','字段','问题描述','修正建议'])
hdr(ws2,1,8)
for i,d in enumerate(defects,1):
    ws2.append([f'D{i:02d}',d['SKU编码'],d['商品名称'],d['市场'],d['规则'],d['字段'],d['问题'],d['修正建议']])
for row in ws2.iter_rows(min_row=2):
    for c in row:c.border=border;c.alignment=wrap
for i,w in enumerate([8,10,16,6,9,12,60,40],1):ws2.column_dimensions[get_column_letter(i)].width=w
ws2.freeze_panes='A2'

# Sheet3 认证门控清单
ws3=wb.create_sheet('认证门控清单')
ws3.append(['SKU编码','商品名称','市场','所需认证(DE/UK)','所需认证(MX)','认证状态(附件03)','门控结论','依据规则'])
hdr(ws3,1,8)
import openpyxl
wb3=openpyxl.load_workbook('attachments/附件03_SKU合规档案.xlsx',data_only=True)
cert={}
for r in list(wb3['合规档案'].iter_rows(values_only=True))[2:]:
    if r[0]:cert[r[0]]={'deuk':r[4],'mx':r[5],'st':r[6]}
# 门控判定：所需认证为"待补"→阻断
def gate(sku,mkt):
    c=cert[sku]
    req=c['deuk'] if mkt in('DE','UK') else c['mx']
    if req in('不适用','—',None): return '不适用-通过','—'
    # 状态明细中定位该市场所需认证段
    segs=[s.strip() for s in c['st'].split('；')]
    # 所需认证名与状态段名匹配（取冒号前）
    def seg_status(name):
        for s in segs:
            nm=s.split(':')[0].split('：')[0].strip()
            if nm==name.strip(): return s.split(':')[-1].split('：')[-1].strip()
        return None
    st=seg_status(req)
    if st is None:
        # 模糊：req含+或括号时按首段匹配
        base=req.split('+')[0].split('(')[0].strip()
        st=seg_status(base)
    if st=='待补':
        if mkt=='MX': rule='RU-15'
        elif 'ECE' in req or 'EN' in req: rule='RU-13'
        elif 'CPNP' in req or 'INCI' in req: rule='RU-14'
        else: rule='RU-12'
        return '阻断·须补证',rule
    if st=='已提供': return '通过','—'
    return f'待核对({st})','—'
for d in drafts:
    sku,mkt=d['SKU编码'],d['市场']
    c=cert[sku]
    concl,rule=gate(sku,mkt)
    ws3.append([sku,NAME[sku],mkt,c['deuk'],c['mx'],c['st'],concl,rule])
for row in ws3.iter_rows(min_row=2):
    for c in row:c.border=border;c.alignment=wrap
    if c.column==7:
        c.fill=blk if '阻断' in str(c.value) else None
for i,w in enumerate([10,16,6,20,20,42,14,12],1):ws3.column_dimensions[get_column_letter(i)].width=w
ws3.freeze_panes='A2'

# Sheet4 缺陷统计
ws4=wb.create_sheet('缺陷统计')
ws4.append(['统计维度','明细','数值','说明'])
hdr(ws4,1,4)
mc=Counter(d['市场'] for d in defects); rc=Counter(d['规则'] for d in defects)
ac=Counter(adv.values())
ws4.append(['按市场','DE',mc['DE'],'缺陷条数']);ws4.append(['按市场','UK',mc['UK'],'缺陷条数']);ws4.append(['按市场','MX',mc['MX'],'缺陷条数']);ws4.append(['按市场','合计',len(defects),'42行全量'])
ws4.append([])
ws4.append(['按发布建议','可直接发布',ac['可直接发布'],'无缺陷行']);ws4.append(['按发布建议','需修正后发布',ac['需修正后发布'],'有缺陷但认证齐全/不适用']);ws4.append(['按发布建议','阻断·须补证',ac['阻断·须补证'],'所需认证待补(RU-12/13/14/15)']);ws4.append(['按发布建议','合计',42,''])
ws4.append([])
ws4.append(['按规则','RU-01 DE标题语言',rc['RU-01'],'含五点描述中文14条+PT-03标题误译1条'])
ws4.append(['按规则','RU-02 UK标题语言',rc['RU-02'],'五点描述中文14条'])
ws4.append(['按规则','RU-03 MX标题/描述语言',rc['RU-03'],'五点描述14条+标题2条+商品描述2条'])
ws4.append(['按规则','RU-04 DE/UK必填属性',rc['RU-04'],'CS-200 DE缺9-36'])
ws4.append(['按规则','RU-05 MX必填属性',rc['RU-05'],'TP-02/BB-1000/HT-01/CM-90/SW-01/FF-Apple缺子串'])
ws4.append(['按规则','RU-06 DE/UK主图',rc['RU-06'],'SK-Lotion DE场景图'])
ws4.append(['按规则','RU-07 MX图片',rc['RU-07'],'TK-100 MX仅2张'])
ws4.append(['按规则','RU-08 DE币种',rc['RU-08'],'0'])
ws4.append(['按规则','RU-09 UK币种',rc['RU-09'],'HT-01 UK为USD'])
ws4.append(['按规则','RU-10 MX币种',rc['RU-10'],'SW-01 MX为EUR'])
ws4.append(['按规则','RU-11 变体完整性',rc['RU-11'],'FM-02 DE child缺价格'])
ws4.append(['按规则','RU-12 DE/UK电气认证',rc['RU-12'],'FM-02/PT-02/TP-02 DE+UK共4条(PT-03已提供不计)'])
ws4.append(['按规则','RU-13 DE/UK婴幼儿认证',rc['RU-13'],'CS-200 DE+UK共2条'])
ws4.append(['按规则','RU-14 DE/UK化妆品',rc['RU-14'],'CM-50 DE+UK共2条'])
ws4.append(['按规则','RU-15 MX认证',rc['RU-15'],'PT-03/CM-50/SK-Lotion/CS-200/TK-100共5条'])
ws4.append(['按规则','RU-16 DE/UK规格单位',rc['RU-16'],'NB-DB01 DE lb、CM-90 UK in共2条'])
ws4.append(['按规则','RU-17 MX规格单位',rc['RU-17'],'PT-03 MX in共1条'])
ws4.append(['按规则','RU-18 认证宣称',rc['RU-18'],'13条认证待补行的描述/五点描述含认证宣称'])
ws4.append(['按规则','合计',len(defects),''])
for row in ws4.iter_rows(min_row=2):
    for c in row:c.border=border;c.alignment=wrap
for i,w in enumerate([12,26,10,60],1):ws4.column_dimensions[get_column_letter(i)].width=w

wb.save('simulation/attempt_deliverable.xlsx')
print('saved',wb.sheetnames)
