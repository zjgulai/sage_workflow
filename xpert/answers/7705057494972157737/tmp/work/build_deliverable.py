# -*- coding: utf-8 -*-
import json
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

results=json.load(open('tmp/work/results.json'))
errors=json.load(open('tmp/work/errors.json'))
a01=json.load(open('tmp/work/a01.json'))

# SKU顺序与规格项顺序（附件01出现序）
sku_order=[]; item_order={}
for r in a01:
    if r['SKU编码'] not in sku_order: sku_order.append(r['SKU编码'])
    item_order.setdefault(r['SKU编码'],[]).append(r['规格项'])
name_map={}
for r in a01: name_map[r['SKU代码'] if 'SKU代码' in r else r['SKU编码']]=r['商品名称']
mkt_order=['US','EU','MX']
chn_map={'US':'Amazon US','EU':'Amazon EU(DE/UK)','MX':'Mercado Libre MX'}

wb=Workbook()
thin=Side(style='thin',color='999999')
border=Border(left=thin,right=thin,top=thin,bottom=thin)
hdr_fill=PatternFill('solid',fgColor='D9E1F2')
err_fill=PatternFill('solid',fgColor='FCE4E4')
bold=Font(bold=True)
wrap=Alignment(wrap_text=True,vertical='top')

def style_header(ws,row,ncol):
    for c in range(1,ncol+1):
        cell=ws.cell(row=row,column=c); cell.font=bold; cell.fill=hdr_fill; cell.border=border; cell.alignment=wrap

# ---------- Sheet1: 75行 SKU×市场明细 ----------
ws=wb.active; ws.title='本地化规格换算明细'
cols=['SKU编码','商品名称','市场','渠道']
for i in range(1,7):
    cols+= [f'规格项{i}',f'公制源值{i}',f'本地化值{i}',f'本地单位{i}',f'规则{i}']
ws.append(cols); style_header(ws,1,len(cols))
by={}
for r in results: by.setdefault((r['SKU编码'],r['市场']),[]).append(r)
ri=2
for sku in sku_order:
    for m in mkt_order:
        cells=results and by[(sku,m)]
        row=[sku,cells[0]['商品名称'],m,chn_map[m]]
        for i in range(6):
            if i<len(cells):
                c=cells[i]
                row+=[c['规格项'],c['公制源值'],c['本地化值'],c['本地单位'],c['规则']]
            else:
                row+=[None]*5
        ws.append(row); ri+=1
for row in ws.iter_rows(min_row=2,max_row=ws.max_row):
    for c in row: c.border=border; c.alignment=wrap
widths=[10,16,6,20]
for i in range(6): widths+=[14,16,26,10,7]
for i,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=w
ws.freeze_panes='E2'

# ---------- Sheet2: 逐格明细447行 ----------
ws2=wb.create_sheet('逐格换算明细')
ws2.append(['SKU编码','商品名称','市场','渠道','规格项','公制源值','本地化值','本地单位','适用规则','现有导出值','核验结果'])
style_header(ws2,1,11)
err_keys={(e['SKU编码'],e['市场'],e['规格项']) for e in errors}
exp_map={(r['SKU编码'],r['市场'],r['规格项']):r['本地化值'] for r in results}
for r in results:
    k=(r['SKU编码'],r['市场'],r['规格项'])
    ws2.append([r['SKU编码'],r['商品名称'],r['市场'],r['渠道'],r['规格项'],r['公制源值'],
                r['本地化值'],r['本地单位'],r['规则'],r['导出值'],
                '导出错误-已修正' if k in err_keys else '一致'])
for row in ws2.iter_rows(min_row=2,max_row=ws2.max_row):
    for c in row:
        c.border=border; c.alignment=wrap
        if c.column==11 and c.value=='导出错误-已修正': c.fill=err_fill
for i,w in enumerate([10,16,6,20,14,14,26,10,9,26,14],1): ws2.column_dimensions[get_column_letter(i)].width=w
ws2.freeze_panes='A2'

# ---------- Sheet3: 导出错误清单 ----------
ws3=wb.create_sheet('导出错误清单')
ws3.append(['序号','SKU编码','商品名称','市场','规格项','公制源值','现有导出值','现有单位','修正值','修正单位','违反规则','错误类型'])
style_header(ws3,1,12)
err_type={'NB-DB01':None}
for i,e in enumerate(errors,1):
    ws3.append([i,e['SKU编码'],e['商品名称'],e['市场'],e['规格项'],e['公制源值'],
                e['导出值'],e['导出单位'],e['修正值'],e['修正单位'],e['规则'],'数值/单位换算错误'])
for row in ws3.iter_rows(min_row=2,max_row=ws3.max_row):
    for c in row: c.border=border; c.alignment=wrap; c.fill=err_fill
for i,w in enumerate([6,10,16,6,14,12,24,10,24,10,10,16],1): ws3.column_dimensions[get_column_letter(i)].width=w
ws3.freeze_panes='A2'

# ---------- Sheet4: 换算统计 ----------
ws4=wb.create_sheet('换算统计')
ws4.append(['统计维度','规格项/换算类型','US格数','EU格数','MX格数','合计格数','导出错误数','说明'])
style_header(ws4,1,8)
from collections import Counter,defaultdict
stat=defaultdict(lambda:[0,0,0,0,0])
ctype_of={}
for r in a01: pass
# build item->ctype map
item_ctype={}
for r in a01: item_ctype[(r['SKU编码'],r['规格项'])]=r['换算类型']
err_cnt=Counter((e['规格项']) for e in errors)
items=sorted({r['规格项'] for r in results})
tot=[0,0,0,0,0]
for it in items:
    us=sum(1 for r in results if r['规格项']==it and r['市场']=='US')
    eu=sum(1 for r in results if r['规格项']==it and r['市场']=='EU')
    mx=sum(1 for r in results if r['规格项']==it and r['市场']=='MX')
    ec=err_cnt.get(it,0)
    cts=set()
    for sku in sku_order:
        for m in mkt_order:
            for rr in by.get((sku,m),[]):
                if rr['规格项']==it: cts.add(item_ctype[(sku,it)])
    ct=cts.pop() if len(cts)==1 else '混合'
    ws4.append([r'按规格项',it,us,eu,mx,us+eu+mx,ec,ct])
    tot[0]+=us;tot[1]+=eu;tot[2]+=mx;tot[3]+=us+eu+mx;tot[4]+=ec
ws4.append([r'按规格项','合计',tot[0],tot[1],tot[2],tot[3],tot[4],''])
# 按换算类型聚合
tstat=defaultdict(lambda:[0,0,0,0])
for r in results:
    t=item_ctype[(r['SKU编码'],r['规格项'])]; m=r['市场']
    idx={'US':0,'EU':1,'MX':2}[m]; tstat[t][idx]+=1; tstat[t][3]+=1
terr=defaultdict(int)
for e in errors: terr[item_ctype[(e['SKU编码'],e['规格项'])]]+=1
for t in sorted(tstat):
    v=tstat[t]; ws4.append([r'按换算类型',t,v[0],v[1],v[2],v[3],terr.get(t,0),''])
ws4.append([])
ws4.append(['核验结论','详见「无量纲口径与核验结论」sheet','-','-','-','-','-',''])
for row in ws4.iter_rows(min_row=2,max_row=ws4.max_row):
    for c in row: c.border=border; c.alignment=wrap
for i,w in enumerate([12,18,10,10,10,10,12,14],1): ws4.column_dimensions[get_column_letter(i)].width=w

# ---------- Sheet5: 无量纲口径与核验结论 ----------
ws5=wb.create_sheet('无量纲口径与核验结论')
lines=[
 '一、无量纲属性处理口径（规则U-10、F-06）',
 '材质、数量规格、适用年龄/月龄、认证、备案类别、类型、成分、配置、套装内容、安装方式、背法、规格、折叠、轮组、适配、暖标(TOG)、供电、件数、条数、硬度、填充材质、适用尺码(含cm的尺码文本如NB-M(55-75cm))等无量纲/文本属性不做单位换算，三市场均沿用公制源值原文。本批共186格（规格项×市场）属此类，占447格的41.6%。',
 '',
 '二、市场字段要求核验（规则F-01~F-07）',
 'US(Amazon)：item_weight已按lb列示（F-01）；package_dimensions已按in列示（F-01）；液体/耗材容量已按fl oz列示（F-02）；电器功率400W/600W按W列示（F-02）；温控耐温类已按°F列示（F-02）；安全座椅CS-200、背带HT-01、婴儿车BB-1000、感统球SW-60的适用体重/承重已按lb列示（F-03）；净含量按oz列示（F-07）。',
 'EU(Amazon DE/UK)：item_weight按kg 1位小数、package_dimensions按cm整数列示（F-04）；液体容量ml、电器功率W、温度°C、净含量g同口径。',
 'MX(Mercado Libre)：weight按kg、dimensions按cm、液体vol_capacity按ml列示（F-05）；电器功率W、温度°C同口径；净含量按g/ml列示（F-07）。',
 '',
 '三、核验结论',
 f'1. 本次共核验447格（25 SKU×3市场×每SKU规格项数），发现导出错误{len(errors)}格，已全部修正并在「导出错误清单」列示规则编号。',
 '2. 全部本地化值可由附件01公制源值×附件03规则(U-01~U-12)独立复算；US市场英制、EU/MX市场公制口径一致（EU的DE与UK合并列示）。',
 '3. 无量纲属性未做换算，符合F-06；净含量US按oz、EU/MX按g/ml，符合F-07。',
 '4. 刊登前须复核项：NB-DB01等纸尿裤US体重上限11.0lb、CS-200适用体重上限79.4lb等安全相关字段建议与包装实物复核；TP-02认证"FDA 510(k)(待补)"、CS-200"FMVSS 213(待补)"为待补状态，不阻塞规格换算但阻塞合规刊登。',
]
for i,t in enumerate(lines,1):
    ws5.cell(row=i,column=1,value=t)
ws5.column_dimensions['A'].width=140
for row in ws5.iter_rows():
    for c in row: c.alignment=wrap

wb.save('simulation/attempt_deliverable.xlsx')
print('saved. sheets:',wb.sheetnames)
print('errors:',len(errors))
