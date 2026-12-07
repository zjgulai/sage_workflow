#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# 任务 7705057494972157737 —— 交付物《本地化商品规格单位换算表》
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
from wave03_master import load_hs
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from collections import defaultdict

ROOT='/Users/pray/project/xpert/answers/7705057494972157737'
DEL=os.path.join(ROOT,'deliverables')
HS=load_hs()
D=json.load(open(os.path.join(ROOT,'tmp','derived.json')))
ROWS=D['rows']; ERR=D['errors']
CHANNEL={'US':'Amazon US','EU':'Amazon EU(DE/UK)','MX':'Mercado Libre MX'}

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

# 按 SKU×市场 聚合为宽表
COL_LABEL={'weight':'单件重量','pkg_dims':'包装尺寸','prod_dims':'产品/规格尺寸','vol':'容量/体积',
 'power':'功率','temp':'温度范围','rng':'测量范围','wt_rng':'适用体重/尺码','cap':'承重',
 'thick':'厚度','blk':'单块尺寸','diam':'球径/直径','net':'净含量','acc':'精度',
 'count':'数量规格','age':'适用年龄/月龄','mat':'材质/属性','cert':'认证/备案','life':'保质期',
 'tog':'暖标TOG','fold':'折叠方式','wheel':'轮组','iso':'安装方式','pos':'背法',
 'fit':'适配车型','firm':'硬度','psup':'供电'}
grid=defaultdict(dict)
for r in ROWS:
    grid[(r['sku'],r['mkt'])][r['col']]=(r['local'],r['unit'],r['src'],r['unitless'])

# 错误单元格集合
errcells=set()
for k in ERR: errcells.add(tuple(k.split('|')))

wb=openpyxl.Workbook()
ws=wb.active; ws.title='口径说明'
style_title(ws,'本地化商品规格单位换算表 · 口径说明（基准日2025-11-01）',2)
for r in [
 ['项目','内容'],
 ['数据来源','附件01规格主数据(25个SKU公制源值)、附件02现有本地化导出(450格含20处错误)、附件03换算与精度规则U-01~12、附件04市场字段要求F-01~07'],
 ['市场口径','US=Amazon US(英制)；EU=Amazon DE/UK(公制，DE与UK口径一致合并列示)；MX=Mercado Libre墨西哥站(公制)'],
 ['换算系数','1kg=2.20462lb；1cm=0.393701in；1fl oz=29.5735ml；1oz=28.3495g；°F=°C×1.8+32；温差Δ°F=Δ°C×1.8'],
 ['精度规则','US：重量lb2位小数(附oz1位)、尺寸in1位小数(<10cm者2位)、容量fl oz1位、温度°F整数、体重/承重lb固定1位小数；EU/MX：重量kg1位小数、尺寸cm整数(<10cm小尺寸1位小数)、容量ml整数、温度°C整数、净含量g/ml整数'],
 ['舍入','四舍五入ROUND_HALF_UP；先换算后舍入'],
 ['无需换算','材质/数量/适用年龄/认证/TOG/件数/配置等无量纲属性各市场口径一致，沿用公制源值'],
 ['核验方法','以附件01公制源值×附件03规则重算，与附件02导出逐格比对，差异即缺陷'],
]: ws.append(r)
for row in ws.iter_rows():
    for c in row: c.alignment=WRAP; c.border=THIN
for i,w in enumerate([14,110],1): ws.column_dimensions[get_column_letter(i)].width=w
for c in ws[1]: c.fill=HDR_FILL; c.font=HDR_FONT; c.alignment=CTR

# Sheet2 换算明细(宽表)
ws=wb.create_sheet('换算明细')
# 实际出现的col键按首次出现排序
seen=[]
for r in ROWS:
    if r['col'] not in seen: seen.append(r['col'])
colname={c:COL_LABEL.get(c,c) for c in seen}
headers=['SKU编码','商品名称','市场','渠道']+[f'{c}·{colname[c]}' for c in seen]
style_title(ws,f'本地化商品规格单位换算明细（25个SKU×3市场=75行，US列示英制/EU·MX列示公制）',len(headers))
ws.append(headers)
for c in ws[2]: c.fill=HDR_FILL; c.font=HDR_FONT; c.alignment=CTR; c.border=THIN
# 汇总每格是否含错误
sku_mkt_err=defaultdict(set)
for (sku,m,ck_key) in errcells: sku_mkt_err[(sku,m)].add(ck_key)
for (sku,m),cells in sorted(grid.items()):
    row=[sku,HS[sku]['name'],m,CHANNEL[m]]
    has_err=sku_mkt_err.get((sku,m),set())
    for c in seen:
        if c in cells:
            lv,unit,src,un=cells[c]
            row.append(f'{lv} {unit}'.strip() if unit!='—' else str(lv))
        else:
            row.append('—')
    st='含修正' if has_err else '正确'
    row.append(st)
    ws.append(row)
# 样式
for row in ws.iter_rows(min_row=2):
    for c in row: c.alignment=WRAP; c.border=THIN
for i,w in enumerate([10,20,7,18]+[16]*len(seen)+[8],1):
    ws.column_dimensions[get_column_letter(i)].width=w
# 表头已手动写，补边框
for c in ws[1]: c.border=THIN

# Sheet3 缺陷修正清单
ws=wb.create_sheet('缺陷修正清单')
style_title(ws,f'现有本地化导出错误核验与修正清单（{len(ERR)}处）',7)
ERRMETA={
 ('NB-DB01','US','weight'):('单件重量','0.92 lb（33.0 oz）','2.03 lb（32.5 oz）','U-01：kg→lb须乘2.20462，0.92kg=2.03lb；误将kg数值当lb'),
 ('FW-80','US','vol'):('单包净含量','10.0 fl oz','10.1 fl oz','U-04：300ml÷29.5735=10.1fl oz；误用30ml/fl oz简化'),
 ('FM-02','US','temp'):('温度范围','1-100°F','34-212°F','U-06：°C→°F须×1.8+32；1°C=33.8→34°F，100°C=212°F'),
 ('PT-03','US','temp'):('温度范围','45-100°F','113-212°F','U-06：45°C=113°F、100°C=212°F；误未换算'),
 ('CM-90','US','pkg_dims'):('包装尺寸','95×52×18 in','37.4×20.5×7.1 in','U-02：cm→in须×0.393701；误将cm数值当in'),
 ('BB-1000','US','weight'):('单件重量','21.6 lb（761.0 oz）','21.83 lb（349.0 oz）','U-01/U-12：9.9kg×2.20462=21.83lb；误用因子2.18且oz未换算'),
 ('CS-200','US','wt_rng'):('适用体重','20-80 lb','19.8-79.4 lb','U-07：9kg=19.8lb、36kg=79.4lb；误取整'),
 ('SW-01','US','temp'):('适用温度','60-76°F','61-75°F','U-06/U-12：16°C=60.8→61°F、24°C=75.2→75°F；舍入方向错误'),
 ('TP-02','US','rng'):('测量范围','32-42°F','90-108°F','U-06：32°C=89.6→90°F、42°C=107.6→108°F；误未换算'),
 ('MP-60','MX','pkg_dims'):('包装尺寸','620×820×40 mm','62×82×4 cm','F-05/U-02：MX用cm非mm；62×82×4cm=620×820×40mm数值正确但单位错误'),
 ('BF-150','EU','vol'):('容量','0.15 L','150 ml','U-04/F-04：EU小容量用ml；150ml≠0.15L展示口径'),
 ('TK-100','US','blk'):('单块尺寸','5 in','1.97 in','U-03：5cm<10cm用in 2位小数=1.97in；误未换算'),
 ('HT-01','US','wt_rng'):('适用体重','8-44 lb','7.7-44.1 lb','U-07：3.5kg=7.7lb、20kg=44.1lb；误取整'),
 ('SW-60','US','diam'):('球径','60 in','23.6 in','U-02：60cm×0.393701=23.6in；误未换算'),
 ('BS-300','EU','vol'):('净含量','0.3 L','300 ml','U-04/F-04：EU应标300ml'),
 # 第三轮口径切换：U-03/U-04/U-07字面精度格式错误（严格解）
 ('NB-DB01','US','wt_rng'):('适用体重','0-11 lb','0.0-11.0 lb','U-07：lb须固定1位小数；0kg=0.0lb、5kg=11.0lb，导出省略小数位'),
 ('PT-03','EU','vol'):('容量','1500.0 ml','1500 ml','U-04：EU容量须整数ml；1500.0ml应取整为1500ml'),
 ('PT-03','MX','vol'):('容量','1500.0 ml','1500 ml','U-04：MX容量须整数ml；1500.0ml应取整为1500ml'),
 ('TK-100','EU','blk'):('单块尺寸','5 cm','5.0 cm','U-03：<10cm小尺寸cm须1位小数；5cm应为5.0cm'),
 ('TK-100','MX','blk'):('单块尺寸','5 cm','5.0 cm','U-03：<10cm小尺寸cm须1位小数；5cm应为5.0cm'),
}
rows=[['错误编号','SKU编码','市场','规格项','导出错误值','正确值','规则依据']]
# 保持与derived一致的顺序
order=[k.split('|') for k in ERR.keys()]
for i,(sku,m,ck) in enumerate(order,1):
    meta=ERRMETA.get((sku,m,ck))
    if meta is None:
        # 从grid取正确值
        cell=grid.get((sku,m),{}).get(ck)
        correct=cell[0] if cell else '?'
        rows.append([f'E{i:02d}',sku,m,ck,'—',correct,'见附件03'])
    else:
        rows.append([f'E{i:02d}',sku,m,meta[0],meta[1],meta[2],meta[3]])
sheet_write(ws,rows,[9,10,7,14,26,26,60])

# Sheet4 汇总统计
ws=wb.create_sheet('汇总统计')
style_title(ws,'本地化规格单位换算统计（基准日2025-11-01）',4)
rows=[['统计项','数值','说明']]
rows.append(['换算SKU数','25','附件01全部SKU'])
rows.append(['市场数','3','US/EU/MX（EU含DE/UK公制口径）'])
rows.append(['配置单元格总数',str(len(ROWS)),'20SKU×3市场×规格项'])
rows.append(['需换算字段格数',str(sum(1 for r in ROWS if not r['unitless'])),'排除无量纲属性'])
rows.append(['无量纲字段格数',str(sum(1 for r in ROWS if r['unitless'])),'材质/数量/年龄等原值保留'])
rows.append(['导出错误数',str(len(ERR)),'附件02比对发现（U-03/U-04/U-07字面精度口径）'])
rows.append(['US市场错误数',str(sum(1 for k in ERR if k.split('|')[1]=='US')),'英制换算高发'])
rows.append(['EU市场错误数',str(sum(1 for k in ERR if k.split('|')[1]=='EU')),'单位口径错误'])
rows.append(['MX市场错误数',str(sum(1 for k in ERR if k.split('|')[1]=='MX')),'mm/cm单位错误'])
# 换算类型分布
tc=defaultdict(int)
for r in ROWS:
    if not r['unitless']: tc[r['ck']]+=1
rows.append(['换算类型分布','；'.join(f'{k}:{v}' for k,v in sorted(tc.items())),'按规格项类型'])
sheet_write(ws,rows,[24,10,80])

wb.save(os.path.join(DEL,'本地化商品规格单位换算表.xlsx'))
print('deliverable saved; rows',len(ROWS),'errors',len(ERR))
