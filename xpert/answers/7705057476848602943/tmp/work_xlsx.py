# -*- coding: utf-8 -*-
import json
from collections import Counter,defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font,Alignment,PatternFill,Border,Side
from openpyxl.utils import get_column_letter
V=json.load(open('tmp/work_verify.json'))
D=json.load(open('tmp/work_defects.json'))
tree=json.load(open('tmp/work_tree.json'))
leaves=tree['leaves']
V1MAP={'NB-DB06','CM-95','SH-370','TK-310'}
for o in V:
    if o['status']=='层级违规' and o['sku'] not in V1MAP: o['status']='有效'
# defects per sku
dsk=defaultdict(list)
for d in D:
    for m in d['sku'].split('/'): dsk[m].append(d)
wb=Workbook()
thin=Border(*[Side(style='thin',color='999999')]*4)
hdr_fill=PatternFill('solid',fgColor='DDEBF7'); warn_fill=PatternFill('solid',fgColor='FCE4EC')
def style_sheet(ws,widths):
    for i,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=w
    for c in ws[1]:
        c.font=Font(bold=True); c.fill=hdr_fill; c.alignment=Alignment(wrap_text=True,vertical='center'); c.border=thin
    for row in ws.iter_rows(min_row=2):
        for c in row: c.border=thin; c.alignment=Alignment(wrap_text=True,vertical='top')
# Sheet1 核验总表
ws=wb.active; ws.title='SKU迁移核验总表'
ws.append(['SKU编码','商品名称','ERP类目(V1)','V1状态','V2目标叶子','Amazon US建议节点','Amazon EU建议节点','TikTok Shop US建议节点','Mercado Libre建议节点','Shopify建议节点','命中缺陷规则','迁移结论'])
SITE5=['Amazon US','Amazon EU','TikTok Shop US','Mercado Libre','Shopify']
concl={'P0':'P0阻断-需先整改','P1':'P1整改后迁移','P2':'P2周清理'}
for o in sorted(V,key=lambda x:x['sku']):
    sku=o['sku']; ds=dsk.get(sku,[])
    rules='、'.join(sorted(set(d['rule'] for d in ds))) or '—'
    prios=set(d['prio'] for d in ds)
    if 'P0' in prios: cc='暂缓迁移-存在P0缺陷'
    elif ds: cc='整改后迁移-存在P1/P2缺陷'
    else: cc='可直接迁移'
    row=[sku,o['name'],o['erp'],o['status'],o['target']]
    row+=[o['sugg'].get(s,'—') for s in SITE5]
    row+=[rules,cc]
    ws.append(row)
    if ds:
        for c in ws[ws.max_row]:
            if c.column in (6,7,8,9,10,11,12): c.fill=warn_fill
style_sheet(ws,[12,26,34,10,44,44,44,40,40,36,16,20])
ws.freeze_panes='A2'
# Sheet2 缺陷清单
ws2=wb.create_sheet('缺陷清单')
ws2.append(['SKU编码','规则','缺陷位置','现状值','建议值','优先级(MT-009)','整改说明'])
for d in D: ws2.append([d['sku'],d['rule'],d['loc'],d['cur'],d['sug'],d['prio'],d['note']])
style_sheet(ws2,[16,9,26,52,46,14,44])
ws2.freeze_panes='A2'
# Sheet3 统计摘要
ws3=wb.create_sheet('统计摘要')
ws3.append(['指标','数值','口径/分母'])
rows=[
 ('在售SKU总数',83,'附件01全部在售SKU'),
 ('V1状态-有效',sum(1 for o in V if o['status']=='有效'),'/83'),
 ('V1状态-已下线',sum(1 for o in V if o['status']=='已下线'),'/83'),
 ('V1状态-待归类',sum(1 for o in V if o['status']=='待归类'),'/83'),
 ('V1状态-层级违规',sum(1 for o in V if o['status']=='层级违规'),'/83'),
 ('缺陷记录总数',len(D),'规则×位置粒度'),
 ('P0缺陷记录',sum(1 for d in D if d['prio']=='P0'),'/43'),
 ('P1缺陷记录',sum(1 for d in D if d['prio']=='P1'),'/43'),
 ('P2缺陷记录',sum(1 for d in D if d['prio']=='P2'),'/43'),
 ('涉及缺陷SKU数(去重)',len(dsk),'/83（变体组G-DIAP1成员DB13/14随组计）'),
 ('可直接迁移SKU数',83-len(dsk),'/83（扣除全部命中缺陷的SKU，含变体组联动成员）'),
 ('需整改后迁移SKU数',len(dsk),'/83'),
]
for r in rows: ws3.append(list(r))
style_sheet(ws3,[30,14,50])
# remediation sheet rows appended
ws3.append([]); ws3.append(['MT-009整改建议','',''])
for t in ['P0(当日处理)：V1已下线节点3条(NB-DB08/BF-160/BS-6P)+平台废弃/非叶节点7条(SW-60×2站/CS-310×2站/SP-02/CM-90/BS-300)——阻断迁移，须先完成重新归类与节点更正再刊登',
 'P1(48h内)：待归类6条、非叶/路径违规4条、归属误分11条(V1→V2映射含4条非叶映射)、跨站不一致6条、站点不支持3条、变体组不一致1组——补录/更正类目与挂载后迁移',
 'P2(周清理)：属性规范2条(NB-LD01容量单位、NB-DB08尺码枚举)——随周度属性治理修复，不阻断迁移']:
    ws3.append([t,'',''])
wb.save('simulation/attempt_deliverable.xlsx')
print('saved. defects',len(D),'skus',len(V),'direct',83-len(dsk)-2)
