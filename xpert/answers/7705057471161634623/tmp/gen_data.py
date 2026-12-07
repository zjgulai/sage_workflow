#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057471161634623 · 商品可售率管理工作流/核验门店库存差异
场景：2025-11-10周循环盘点抽样核验（双11期间），5店各抽8个SKU账实核对+可售率失真评估。
与7705056464263679759（月末全量盘点）区分：本题为抽样核验+可售率推算口径。
生成 attachments(4份xlsx) + deliverables + tmp/derived.json
"""
import json, os, random
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE,'attachments'); DEL = os.path.join(BASE,'deliverables'); TMP = os.path.join(BASE,'tmp')
for p in (ATT,DEL,TMP): os.makedirs(p,exist_ok=True)
random.seed(20251110)

# ============ 1. 门店与在售目录（与任务2同宇宙） ============
STORES = [
 ('NA-SF','北美连锁母婴店·旧金山','美国加州旧金山','连锁门店'),
 ('NA-LA','北美连锁母婴店·洛杉矶','美国加州洛杉矶','连锁门店'),
 ('NA-NYC','北美连锁母婴店·纽约','美国纽约州纽约','连锁门店'),
 ('CN-SH','国内体验店·上海','中国上海','体验店'),
 ('CN-CD','国内体验店·成都','中国成都','体验店'),
]
CORE16 = ['BB-1000','BB-1100','CS-200','MB-300','NB-DB01','NB-DB02','FW-80','BF-150',
          'FM-02','SC-250','BS-4P','CM-90','MP-60','BS-300','TK-100','SW-01']
CN10 = ['NB-DB01','NB-DB02','FW-80','BF-150','FM-02','SC-250','MP-60','BS-300','TK-100','SW-01']
ASSORT = {'NA-SF':CORE16,'NA-LA':CORE16,'NA-NYC':CORE16,'CN-SH':CN10,'CN-CD':CN10}
SKU_NAME = {'BB-1000':'轻便婴儿车','BB-1100':'双人折叠婴儿车','CS-200':'提篮式安全座椅','MB-300':'新生儿提篮',
 'NB-DB01':'纸尿裤日用NB','NB-DB02':'纸尿裤夜用NB+','FW-80':'婴儿湿巾80抽','BF-150':'防胀气奶瓶150ml',
 'FM-02':'辅食料理机','SC-250':'吸管杯250ml','BS-4P':'婴儿床品4件套','CM-90':'护脊婴儿床垫90×190',
 'MP-60':'隔尿床笠60×80','BS-300':'二类婴儿洗发沐浴','TK-100':'早教积木100pcs','SW-01':'防惊跳睡袋'}
TIER = {'NB-DB01':(35,85),'NB-DB02':(35,85),'FW-80':(30,75),'BF-150':(28,65),'SC-250':(22,55),
        'BS-300':(28,65),'MP-60':(18,48),'FM-02':(6,22),'BS-4P':(6,22),'TK-100':(8,26),
        'SW-01':(8,26),'BB-1000':(2,9),'BB-1100':(2,9),'CS-200':(3,10),'MB-300':(2,9),'CM-90':(2,9)}

# ============ 2. 全量账面库存（POS，2025-11-10） ============
BOOK={}
for st,_,_,_ in STORES:
    for sku in ASSORT[st]:
        lo,hi=TIER.get(sku,(8,25))
        BOOK[(st,sku)]=random.randint(lo,hi)
# 让部分SKU自然无货（账面=0）
ZERO=[('NA-SF','BB-1100'),('NA-LA','MB-300'),('NA-NYC','BB-1000'),('CN-SH','CM-90') if False else ('CN-SH','BB-1000'),
      ('CN-SH','BS-4P'),('CN-CD','BB-1100'),('CN-CD','CS-200')]
for z in ZERO:
    if z in BOOK: BOOK[z]=0
# CN店不在其在售目录的ZERO项跳过(BOOK无此key)

# ============ 3. 抽样清单与实盘（每店8个） ============
SAMPLE = {
 'NA-SF': ['NB-DB01','BF-150','MP-60','BS-300','BB-1000','CM-90','TK-100','SW-01'],
 'NA-LA': ['NB-DB01','BF-150','MP-60','BS-300','CS-200','BS-4P','FM-02','SW-01'],
 'NA-NYC':['NB-DB01','BF-150','MP-60','BS-300','MB-300','CM-90','SC-250','TK-100'],
 'CN-SH': ['NB-DB01','BF-150','MP-60','BS-300','NB-DB02','FM-02','SC-250','TK-100'],
 'CN-CD': ['NB-DB01','BF-150','MP-60','BS-300','NB-DB02','FW-80','SW-01','FM-02'],
}
CORE4 = ['NB-DB01','BF-150','MP-60','BS-300']
# 实盘设计：key=(store,sku)->phys 或 'book'/'book±N'
PHYS = {
 ('NA-SF','NB-DB01'):'book',('NA-SF','BF-150'):'book-1',('NA-SF','MP-60'):'book+2',('NA-SF','BS-300'):'book',
 ('NA-SF','BB-1000'):0,('NA-SF','CM-90'):'book-3',('NA-SF','TK-100'):'book',('NA-SF','SW-01'):'book+1',
 ('NA-LA','NB-DB01'):'book',('NA-LA','BF-150'):'book-1',('NA-LA','MP-60'):'book',('NA-LA','BS-300'):'book+1',
 ('NA-LA','CS-200'):0,('NA-LA','BS-4P'):'book-1',('NA-LA','FM-02'):1,('NA-LA','SW-01'):'book',
 ('NA-NYC','NB-DB01'):'book',('NA-NYC','BF-150'):'book-1',('NA-NYC','MP-60'):'book',('NA-NYC','BS-300'):'book+1',
 ('NA-NYC','MB-300'):'book',('NA-NYC','CM-90'):'book',('NA-NYC','SC-250'):'book',('NA-NYC','TK-100'):'book',
 ('CN-SH','NB-DB01'):'book',('CN-SH','BF-150'):'book',('CN-SH','MP-60'):'book-1',('CN-SH','BS-300'):'book',
 ('CN-SH','NB-DB02'):'book+3',('CN-SH','FM-02'):'book-1',('CN-SH','SC-250'):'book',('CN-SH','TK-100'):'book',
 ('CN-CD','NB-DB01'):'book',('CN-CD','BF-150'):'book',('CN-CD','MP-60'):'book',('CN-CD','BS-300'):'book-2',
 ('CN-CD','NB-DB02'):'book',('CN-CD','FW-80'):0,('CN-CD','SW-01'):'book',('CN-CD','FM-02'):3,
}
def evalp(expr,book):
    if expr=='book': return book
    if isinstance(expr,int): return expr
    if expr.startswith('book+'): return book+int(expr[5:])
    if expr.startswith('book-'): return max(0,book-int(expr[5:]))
    raise ValueError(expr)

# 覆盖抽样SKU的账面为设计值（保证幽灵/漏记案例book值确定）
FIX_BOOK = {('NA-SF','BB-1000'):6,('NA-SF','CM-90'):4,('NA-LA','CS-200'):5,('NA-LA','FM-02'):0,
            ('CN-CD','FW-80'):8,('CN-CD','FM-02'):0,('CN-SH','FM-02'):2,('NA-NYC','MB-300'):3}
for k,v in FIX_BOOK.items():
    if k in BOOK: BOOK[k]=v

ROWS=[]
for st,_,_,_ in STORES:
    n=len(ASSORT[st])
    book_avail=sum(1 for sku in ASSORT[st] if BOOK[(st,sku)]>0)
    for sku in SAMPLE[st]:
        b=BOOK[(st,sku)]
        expr=PHYS[(st,sku)]
        p=evalp(expr,b)
        d=p-b
        # CY-002 差异判定
        if b>0 and p==0: cat='幽灵库存'; isdiff=True
        elif b==0 and p>0: cat='漏记有货'; isdiff=True
        elif abs(d)>=2: cat='账面虚高' if d<0 else '账面虚低'; isdiff=True
        else: cat='计量误差'; isdiff=False
        kind='核心' if sku in CORE4 else '动态'
        ROWS.append(dict(store=st,sku=sku,name=SKU_NAME[sku],kind=kind,book=b,phys=p,diff=d,
                         isdiff=isdiff,cat=cat,assort_n=n,book_avail=book_avail))

# ============ 4. 门店级核验指标 ============
STORE_RES=[]
for st,_,_,_ in STORES:
    rs=[r for r in ROWS if r['store']==st]
    k=len(rs); diffs=[r for r in rs if r['isdiff']]
    ghost=[r for r in rs if r['cat']=='幽灵库存']
    miss=[r for r in rs if r['cat']=='漏记有货']
    rate_diff=len(diffs)/k*100
    # CY-005 可售率
    book_avail=rs[0]['book_avail']; n=rs[0]['assort_n']
    book_rate=round(book_avail/n*100,1)
    phys_pos=sum(1 for r in rs if r['phys']>0)
    sample_rate=round(phys_pos/k*100,1)
    est_ghost=round(len(ghost)/k*book_avail) if k else 0
    lower_avail=book_avail-est_ghost
    lower_rate=round(lower_avail/n*100,1)
    # CY-003 分级
    if rate_diff<=10: level='正常'
    elif rate_diff<=25: level='关注'
    else: level='预警'
    STORE_RES.append(dict(store=st,k=k,diff_n=len(diffs),rate=rate_diff,level=level,
        ghost_n=len(ghost),miss_n=len(miss),book_avail=book_avail,n=n,book_rate=book_rate,
        phys_pos=phys_pos,sample_rate=sample_rate,est_ghost=est_ghost,lower_rate=lower_rate))

print('== 门店抽样核验 ==')
for s in STORE_RES: print(s)
for r in ROWS:
    if r['isdiff']: print(f"  {r['store']} {r['sku']:8s} book={r['book']:3d} phys={r['phys']:3d} diff={r['diff']:+d} cat={r['cat']}")

# ============ 5. xlsx 生成 ============
HDR_FILL=PatternFill('solid',fgColor='1F4E78'); HDR_FONT=Font(bold=True,color='FFFFFF',size=10)
TITLE_FONT=Font(bold=True,size=13); NOTE_FONT=Font(italic=True,size=9,color='555555')
THIN=Border(*[Side(style='thin',color='BFBFBF')]*4); WRAP=Alignment(wrap_text=True,vertical='top')
STORE_NAME={s[0]:s[1] for s in STORES}

def style_sheet(ws,headers,data,widths,title,notes=None):
    r=1; ws.cell(r,1,title).font=TITLE_FONT; r+=1
    if notes:
        for n in notes: ws.cell(r,1,n).font=NOTE_FONT; r+=1
        r+=1
    for j,h in enumerate(headers,1):
        c=ws.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
    r+=1
    for row in data:
        for j,v in enumerate(row,1):
            c=ws.cell(r,j,v); c.border=THIN; c.alignment=WRAP
            if isinstance(v,float): c.number_format='#,##0.0'
        r+=1
    for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width=w
    ws.freeze_panes='A4'

# 动态抽样依据
DYN_REASON = {
 ('NA-SF','BB-1000'):'上周循环盘点差异SKU+双11重点补货SKU',('NA-SF','CM-90'):'大件低动销+上月报损记录',
 ('NA-SF','TK-100'):'玩具季动销上升SKU',('NA-SF','SW-01'):'季节性SKU进入尾声',
 ('NA-LA','CS-200'):'上周盘点差异SKU+安全座椅类目投诉上升',('NA-LA','BS-4P'):'床品类退货率高位SKU',
 ('NA-LA','FM-02'):'辅食机新品推广SKU',('NA-LA','SW-01'):'季节性SKU进入尾声',
 ('NA-NYC','MB-300'):'清库在售SKU',('NA-NYC','CM-90'):'大件低动销SKU',('NA-NYC','SC-250'):'学饮杯动销上升SKU',
 ('NA-NYC','TK-100'):'玩具季动销上升SKU',
 ('CN-SH','NB-DB02'):'夜用纸尿裤动销SKU',('CN-SH','FM-02'):'辅食机体验店主推SKU',
 ('CN-SH','SC-250'):'学饮杯动销上升SKU',('CN-SH','TK-100'):'玩具季动销上升SKU',
 ('CN-CD','NB-DB02'):'夜用纸尿裤动销SKU',('CN-CD','FW-80'):'湿巾复购型SKU',('CN-CD','SW-01'):'季节性SKU进入尾声',
 ('CN-CD','FM-02'):'辅食机体验店主推SKU',
}

# ---------- 附件01 门店主数据/在售目录/POS账面 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='门店主数据'
hdr=['门店编码','门店名称','所在城市','门店类型','应在售SKU数','POS系统','账面快照日']
data=[[s[0],s[1],s[2],s[3],len(ASSORT[s[0]]),'门店POS v4.2(统一)','2025-11-10'] for s in STORES]
style_sheet(ws,hdr,data,[10,26,16,10,12,22,12],
 '棉朵BloomBaby · 商品可售率管理工作流 · 附件01 门店主数据与POS账面库存（2025-11-10）',
 notes=['口径说明：①应在售SKU数=该店在售目录SKU数，可售率分母以此为准；②POS账面库存为2025-11-10系统结存，含全部68个门店×SKU；③本次为周循环盘点抽样核验，每店抽8个SKU(核心4+动态4)。'])
ws2=wb.create_sheet('在售目录与账面')
hdr2=['门店编码','SKU编码','商品名称','应在售','POS账面库存(件)','账面有货','抽样标记']
data=[]
for st,_,_,_ in STORES:
    for sku in ASSORT[st]:
        b=BOOK[(st,sku)]
        mark='核心抽样' if sku in CORE4 and st in SAMPLE and sku in SAMPLE[st] else ('动态抽样' if sku in SAMPLE[st] else '未抽样')
        data.append([st,sku,SKU_NAME[sku],'是',b,'是' if b>0 else '否',mark])
style_sheet(ws2,hdr2,data,[10,10,18,9,15,10,12],
 '棉朵BloomBaby · 门店在售目录与POS账面库存（68个门店×SKU）')
wb.save(os.path.join(ATT,'附件01_门店主数据与在售目录与POS账面.xlsx'))

# ---------- 附件02 抽样表 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='抽样盘点'
hdr=['门店编码','SKU编码','商品名称','抽样类型','POS账面库存(件)','实盘数量(件)','差异(件)','差异方向','抽样日期']
data=[]
for r in ROWS:
    direction='账面虚高' if r['diff']<0 else ('账面虚低' if r['diff']>0 else '无差异')
    if r['cat']=='幽灵库存': direction='账面虚高(幽灵)'
    elif r['cat']=='漏记有货': direction='账面虚低(漏记)'
    data.append([r['store'],r['sku'],r['name'],r['kind'],r['book'],r['phys'],r['diff'],direction,'2025-11-10'])
style_sheet(ws,hdr,data,[10,10,18,10,15,13,10,16,12],
 '棉朵BloomBaby · 商品可售率管理工作流 · 附件02 周循环盘点抽样表（5店×8SKU=40条，盘点日2025-11-10）',
 notes=['口径说明：①每店抽样8个SKU=核心SKU4个(NB-DB01/BF-150/MP-60/BS-300)+动态SKU4个(依据见附件04)；②实盘数量为盘点日实物清点值；③差异=实盘−账面，可正可负；④差异方向为参考标注，正式判定按CY-002~004。'])
wb.save(os.path.join(ATT,'附件02_周循环盘点抽样表.xlsx'))

# ---------- 附件03 抽样规则与核验口径 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='抽样核验规则'
hdr=['规则编号','规则名称','规则内容']
rules=[
 ['CY-001','抽样范围','每店每周抽样8个SKU：核心SKU固定4个(纸尿裤日用NB-DB01、防胀气奶瓶BF-150、隔尿床笠MP-60、洗发沐浴BS-300)+动态SKU4个(按上周差异/库龄/动销排序选取，依据见附件04)；抽样清单以附件02为准'],
 ['CY-002','差异判定','|实盘−账面|≤1件→计量误差(正常)；|实盘−账面|≥2件→差异；例外：账面>0且实盘=0→幽灵库存(记差异)；账面=0且实盘>0→漏记有货(记差异)；差异方向：实盘<账面=账面虚高(风险)，实盘>账面=账面虚低(机会)'],
 ['CY-003','门店预警分级','抽样差异占比=差异SKU数÷抽样SKU数×100%：≤10%→正常；>10%且≤25%→关注；>25%→预警(触发该店全店复盘)；按店各自占比判定'],
 ['CY-004','幽灵与漏记','幽灵库存=账面>0且实盘=0，POS显示有货但实物无货，直接计入确认不可售并须立即复核；漏记有货=账面=0且实盘>0，核实后补录账面'],
 ['CY-005','可售率核验口径','①账面可售率=账面有货SKU数(book>0)÷应在售SKU数×100%；②抽样实测可售率=抽样SKU中实盘>0数÷抽样SKU数×100%；③推算全店疑似幽灵SKU数=round(抽样幽灵SKU数÷抽样SKU数×账面有货SKU数)；④推算可售率下限=(账面有货SKU数−推算疑似幽灵SKU数)÷应在售SKU数×100%；推算值为估计口径须标注'],
 ['CY-006','处置建议','预警店→全店复盘+POS账务自查；关注店→下周扩大抽样至12个SKU；正常店→例行监控；幽灵SKU→立即下架/复核+POS修正；漏记有货→核实后补录；账面虚高SKU→排查未登记出库/报损'],
 ['CY-007','交付要素','《门店库存差异抽样核验报告》须含：抽样差异明细(40条判定)、门店核验汇总(分级+可售率)、幽灵与漏记清单、可售率核验对比、处置建议与口径说明'],
]
style_sheet(ws,hdr,rules,[10,16,110],
 '棉朵BloomBaby · 商品可售率管理工作流 · 附件03 抽样核验规则与可售率口径（2025-11-10版）',
 notes=['说明：CY-001~007为本次抽样核验的唯一依据；分级阈值与可售率推算公式为硬约束。'])
ws2=wb.create_sheet('分级参数')
svc=[['指标','取值','说明'],
     ['每店抽样数','8个','核心4+动态4(CY-001)'],
     ['差异判定','|diff|≥2或幽灵/漏记','CY-002'],
     ['关注阈值','差异占比>10%且≤25%','CY-003'],
     ['预警阈值','差异占比>25%','CY-003,触发全店复盘'],
     ['可售率下限推算','round(幽灵数/抽样数×账面有货数)','CY-005③④']]
style_sheet(ws2,['参数','取值','说明'],svc,[16,40,60],'棉朵BloomBaby · 抽样核验参数')
wb.save(os.path.join(ATT,'附件03_抽样规则与可售率核验口径.xlsx'))

# ---------- 附件04 抽样依据 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='抽样依据'
hdr=['门店编码','SKU编码','商品名称','抽样类型','抽样依据']
data=[]
for st,_,_,_ in STORES:
    for sku in SAMPLE[st]:
        kind='核心' if sku in CORE4 else '动态'
        reason='核心SKU固定抽样(高动销复购型)' if kind=='核心' else DYN_REASON[(st,sku)]
        data.append([st,sku,SKU_NAME[sku],kind,reason])
style_sheet(ws,hdr,data,[10,10,18,10,52],
 '棉朵BloomBaby · 商品可售率管理工作流 · 附件04 抽样依据说明（动态SKU选取理由）',
 notes=['口径说明：核心SKU4个为每店固定抽样(NB-DB01/BF-150/MP-60/BS-300)；动态SKU4个按上周盘点差异、库龄风险与动销变化排序选取，本表为选取依据留痕。'])
wb.save(os.path.join(ATT,'附件04_抽样依据说明.xlsx'))

# ---------- deliverable ----------
wb=openpyxl.Workbook()
# Sheet1 抽样差异明细
ws=wb.active; ws.title='抽样差异明细'
hdr=['门店编码','SKU编码','商品名称','抽样类型','POS账面(件)','实盘(件)','差异(件)','判定','差异类别','方向解读']
data=[]
for r in ROWS:
    verdict='差异' if r['isdiff'] else '正常(计量误差)'
    interp={'账面虚高':'账面高估，疑似未登记出库/报损','账面虚低':'账面低估，疑似未入账','幽灵库存':'账面有货实物无货，确认不可售','漏记有货':'账面无货实物有货，待补录','计量误差':'±1件正常误差'}.get(r['cat'],r['cat'])
    data.append([r['store'],r['sku'],r['name'],r['kind'],r['book'],r['phys'],r['diff'],verdict,r['cat'],interp])
style_sheet(ws,hdr,data,[10,10,18,10,11,10,9,16,12,34],
 '棉朵BloomBaby · 门店库存差异抽样核验报告（盘点日2025-11-10，口径CY-001~007）',
 notes=['口径说明：判定=差异/正常(计量误差)；差异=|实盘−账面|≥2或幽灵/漏记(CY-002)；方向解读按CY-002口径。'])
# Sheet2 门店核验汇总
ws2=wb.create_sheet('门店核验汇总')
hdr2=['门店编码','门店名称','抽样SKU数','差异SKU数','差异占比(%)','预警级别','幽灵SKU数','漏记SKU数','账面有货SKU数','应在售SKU数','账面可售率(%)','抽样实测可售率(%)','推算疑似幽灵数','推算可售率下限(%)']
data=[]
for s in STORE_RES:
    data.append([s['store'],STORE_NAME[s['store']],s['k'],s['diff_n'],s['rate'],s['level'],s['ghost_n'],s['miss_n'],
                 s['book_avail'],s['n'],s['book_rate'],s['sample_rate'],s['est_ghost'],s['lower_rate']])
style_sheet(ws2,hdr2,data,[10,24,11,11,12,10,10,10,13,12,13,15,13,15],
 '棉朵BloomBaby · 门店抽样核验汇总（CY-003/005口径）',
 notes=['口径说明：①差异占比=差异SKU数÷8×100%；②预警级别≤10%正常/>10-25%关注/>25%预警；③推算疑似幽灵数=round(抽样幽灵数÷8×账面有货数)；④推算可售率下限=(账面有货−推算疑似幽灵)÷应在售，为估计口径。'])
# Sheet3 幽灵与漏记清单
ws3=wb.create_sheet('幽灵与漏记清单')
hdr3=['类型','门店编码','SKU编码','商品名称','账面(件)','实盘(件)','差异(件)','处置建议']
data=[]
for r in ROWS:
    if r['cat'] in ('幽灵库存','漏记有货'):
        act='立即下架/复核+POS修正账面(CY-004/006)' if r['cat']=='幽灵库存' else '实物盘点复核后补录账面(CY-006)'
        data.append([r['cat'],r['store'],r['sku'],r['name'],r['book'],r['phys'],r['diff'],act])
style_sheet(ws3,hdr3,data,[10,10,10,18,10,10,9,40],
 '棉朵BloomBaby · 幽灵库存与漏记有货清单（CY-004）',
 notes=['说明：幽灵库存=账面>0实盘=0，确认不可售；漏记有货=账面=0实盘>0，待补录；共5条。'])
# Sheet4 可售率核验对比
ws4=wb.create_sheet('可售率核验对比')
hdr4=['门店编码','门店名称','账面可售率(%)','抽样实测可售率(%)','推算可售率下限(%)','失真判断','核验结论']
data=[]
for s in STORE_RES:
    gap=round(s['book_rate']-s['lower_rate'],1)
    verdict='账面高估风险' if s['ghost_n']>0 or s['level']=='预警' else ('基本可信' if gap<=3 else '关注')
    concl={'预警':'触发全店复盘+POS账务自查','关注':'下周扩大抽样至12个SKU','正常':'例行监控'}.get(s['level'],'')
    data.append([s['store'],STORE_NAME[s['store']],s['book_rate'],s['sample_rate'],s['lower_rate'],f'{gap}pp',verdict+'；'+concl])
style_sheet(ws4,hdr4,data,[10,24,15,17,15,10,50],
 '棉朵BloomBaby · 门店可售率核验对比（CY-005口径）',
 notes=['口径说明：推算可售率下限为估计口径(CY-005④)；失真判断=账面可售率与推算下限的差距及预警级别综合。'])
wb.save(os.path.join(DEL,'门店库存差异抽样核验报告.xlsx'))

json.dump(dict(stores=STORES,assort={k:v for k,v in ASSORT.items()},book={f'{k[0]}|{k[1]}':v for k,v in BOOK.items()},
               sample={k:v for k,v in SAMPLE.items()},core4=CORE4,rows=ROWS,store_res=STORE_RES),
          open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1,default=str)
print('\nFILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:',f)
print(' del:',os.listdir(DEL))
