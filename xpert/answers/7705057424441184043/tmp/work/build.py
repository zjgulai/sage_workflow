# -*- coding: utf-8 -*-
import json
from collections import Counter, defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

cls=json.load(open('tmp/work/cls.json'))
FUNC={'C1':'物流履约组','C2':'退换货组','C3':'质量安全组','C4':'售前商品组','C5':'售前商品组','C6':'交易支付组','C7':'账户隐私组','C8':'人工复核组'}
LANGG={'EN':'英语支持组','ES':'西语支持组','DE':'德语支持组'}
SLA={'P0':1,'P1':4,'P2':24,'P3':48}
ML={'P0':1,'P1':2,'P2':12,'P3':24}

wb=Workbook()
thin=Side(style='thin',color='999999');border=Border(left=thin,right=thin,top=thin,bottom=thin)
hf=PatternFill('solid',fgColor='D9E1F2');bf=Font(bold=True);wrap=Alignment(wrap_text=True,vertical='top')
def hdr(ws,row,n):
    for c in range(1,n+1):
        cell=ws.cell(row=row,column=c);cell.font=bf;cell.fill=hf;cell.border=border;cell.alignment=wrap

# Sheet1 分诊明细
ws=wb.active;ws.title='分诊明细'
ws.append(['咨询单号','接收时间','渠道','国家/站点','语言','主意图','次意图','优先级','职能组','值守语言组','SLA首次响应(h)','复核标记','判定依据'])
hdr(ws,1,13)
ml_half=0
for o in cls:
    is_ml = o['渠道']=='ML-MX'
    sla = ML[o['优先级']] if is_ml else SLA[o['优先级']]
    if is_ml: ml_half+=1
    review='是' if o['主意图']=='C8' else '否'
    ws.append([o['单号'],o['接收时间'],o['渠道'],o['国家'],o['语言'],o['主意图'],o['次意图'] or '—',o['优先级'],
               FUNC[o['主意图']],LANGG[o['语言']],sla,review,o['依据']])
for row in ws.iter_rows(min_row=2):
    for c in row:c.border=border;c.alignment=wrap
for i,w in enumerate([16,12,9,10,7,8,8,8,11,11,14,8,58],1):ws.column_dimensions[get_column_letter(i)].width=w
ws.freeze_panes='A2'

# Sheet2 分诊统计
ws2=wb.create_sheet('分诊统计')
ws2.append(['统计维度','类别','条数','占比(分母75)','说明'])
hdr(ws2,1,5)
def pct(n): return f'{n}/75={n/75*100:.1f}%'
stats=[]
# 优先级
for p in ['P0','P1','P2','P3']:
    n=sum(1 for o in cls if o['优先级']==p);stats.append(('优先级',p,n,pct(n),{'P0':'紧急-1h(ML-MX减半仍1h)','P1':'高-4h','P2':'普通-24h','P3':'低-48h'}[p]))
# 职能组
fg=Counter(FUNC[o['主意图']] for o in cls)
for k in ['物流履约组','退换货组','质量安全组','售前商品组','交易支付组','账户隐私组','人工复核组']:
    stats.append(('职能组',k,fg[k],pct(fg[k]),''))
# 语言组
lg=Counter(LANGG[o['语言']] for o in cls)
for k in ['英语支持组','西语支持组','德语支持组']:
    stats.append(('值守语言组',k,lg[k],pct(lg[k]),''))
# 复核
rv=sum(1 for o in cls if o['主意图']=='C8')
stats.append(('复核标记','是(C8)',rv,pct(rv),'TR-06'))
stats.append(('复核标记','否',75-rv,pct(75-rv),''))
# SLA
sla_c=Counter()
for o in cls:
    sla = ML[o['优先级']] if o['渠道']=='ML-MX' else SLA[o['优先级']]
    sla_c[sla]+=1
for h in sorted(sla_c): stats.append(('SLA首次响应','%dh'%h,sla_c[h],pct(sla_c[h]),''))
# 次意图
sec=sum(1 for o in cls if o['次意图'])
stats.append(('次意图','含次意图记录',sec,pct(sec),'复合诉求第二顺位'))
# ML-MX
stats.append(('ML-MX减半','ML-MX渠道记录数',ml_half,pct(ml_half),'TR-03b：P0→1h/P1→2h/P2→12h/P3→24h'))
# 主意图分布
ic=Counter(o['主意图'] for o in cls)
for k in ['C1','C2','C3','C4','C5','C6','C7','C8']:
    stats.append(('主意图',k,ic[k],pct(ic[k]),''))
for s in stats: ws2.append(list(s))
for row in ws2.iter_rows(min_row=2):
    for c in row:c.border=border;c.alignment=wrap
for i,w in enumerate([14,22,8,16,44],1):ws2.column_dimensions[get_column_letter(i)].width=w

# Sheet3 口径说明
ws3=wb.create_sheet('口径说明')
lines=[
 '咨询分诊路由表 · 口径说明',
 '数据来源：附件01待分诊咨询批次75条(2025-10-25~11-03)、附件02意图速查/优先级矩阵/SLAT队列规则、附件03标注口径。',
 '意图判定：8类C1~C8按附件02意图速查与TR-07边界；复合诉求按C3>C2>C1>C6>C4>C5>C7>C8取主意图，次高记次意图(仅记录不改路由)。',
 '优先级判定：TR-02a(P0安全/法律)→TR-02b(C2/C6/C7→P1)→TR-02c(C1/C3一般/C4/C5→P2)→TR-02d(C8→P3)，TR-02e负面情绪P2升P1。',
 'SLA：P0=1h/P1=4h/P2=24h/P3=48h自然小时；ML-MX按TR-03b减半(下限1h)。',
 '路由四要素：职能组(TR-05)+值守语言组(TR-04)+SLA+复核标记(TR-06，C8→是)。',
 f'本批判定：P0={sum(1 for o in cls if o["优先级"]=="P0")}、P1={sum(1 for o in cls if o["优先级"]=="P1")}、P2={sum(1 for o in cls if o["优先级"]=="P2")}、P3={sum(1 for o in cls if o["优先级"]=="P3")}；ML-MX减半记录={ml_half}条；复核={rv}条；含次意图={sec}条。',
]
for i,t in enumerate(lines,1): ws3.cell(row=i,column=1,value=t)
ws3.column_dimensions['A'].width=130
for row in ws3.iter_rows():
    for c in row:c.alignment=wrap
wb.save('simulation/attempt_deliverable.xlsx')
print('saved')
print('prio:',Counter(o['优先级'] for o in cls))
print('func:',fg,'lang:',lg,'sla:',dict(sla_c),'ml:',ml_half,'sec:',sec)
