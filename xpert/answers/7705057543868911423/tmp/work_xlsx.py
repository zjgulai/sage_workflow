# -*- coding: utf-8 -*-
import json,math
from openpyxl import Workbook,load_workbook
from openpyxl.styles import Font,Alignment,PatternFill,Border,Side
from openpyxl.utils import get_column_letter
cats=json.load(open('tmp/work_cats.json'))['cats']; res=json.load(open('tmp/work_cats.json'))['res']
wb=load_workbook('attachments/附件03_商家申请池.xlsx'); ws=wb.active
apps=[]
for r in ws.iter_rows(min_row=5,values_only=True):
    if not r[0]: continue
    apps.append({'id':r[0],'name':r[1],'cat':r[2],'status':r[3],'date':str(r[4]),'mgmv':r[5],'comp':r[6],'exp':r[7],'brands':r[8]})
QUAL={'已通过待激活','合同待签','保证金待缴'}
bycat={}
for a in apps: bycat.setdefault(a['cat'],[]).append(a)
thin=Border(*[Side(style='thin',color='999999')]*4)
hdr=PatternFill('solid',fgColor='DDEBF7'); sel_fill=PatternFill('solid',fgColor='E2EFDA'); warn=PatternFill('solid',fgColor='FCE4EC')
def styl(ws,widths):
    for i,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=w
    for c in ws[1]:
        c.font=Font(bold=True); c.fill=hdr; c.alignment=Alignment(wrap_text=True,vertical='center'); c.border=thin
    for row in ws.iter_rows(min_row=2):
        for c in row: c.border=thin; c.alignment=Alignment(wrap_text=True,vertical='top')
wb2=Workbook()
# Sheet1 类目缺口总览
ws=wb2.active; ws.title='类目缺口总览RC-01-04'
ws.append(['类目编码','类目名称','战略级别','在营商家','在营SKU','近30天GMV(USD)','Q4季节系数','现状Q4预测GMV(USD)','Q4目标GMV(USD)','缺口GMV(USD)','缺口率(%)','招商优先级','新商家需求(家)','单商家Q4贡献基准(USD)'])
order=['CAT-01','CAT-02','CAT-03','CAT-04','CAT-05','CAT-06','CAT-07','CAT-08','CAT-09','CAT-10','CAT-11','CAT-12']
for c in order:
    d=cats[c]; rr=res[c]
    ws.append([c,d['name'],d['level'],d['merchants'],d['skus'],d['gmv30'],d['coef'],round(rr['pred']),d['target'],round(rr['gap']),round(rr['rate'],1),rr['pri'],rr['need'],round(rr['contrib_base'])])
ws.append(['合计','—','—','—','—',sum(cats[c]['gmv30'] for c in order),'—',sum(res[c]['pred'] for c in order),sum(cats[c]['target'] for c in order),sum(res[c]['gap'] for c in order),'—','—',sum(res[c]['need'] for c in order),'—'])
styl(ws,[9,10,9,10,9,14,10,20,18,16,10,11,14,24])
ws.freeze_panes='A2'
# Sheet2 申请池筛选明细
ws2=wb2.create_sheet('申请池筛选明细RC-05-06')
ws2.append(['申请编号','商家名称','目标类目','申请状态','提交日期','预计月GMV(USD)','资质完整度(%)','平台经验(年)','品牌数','合格候选','入选名单','入选Q4贡献(USD)','备注'])
sel_ids=set()
cat_cov={}
for c in order:
    qual=[a for a in bycat.get(c,[]) if a['status'] in QUAL and a['comp']>=80]
    qual.sort(key=lambda a:-a['mgmv'])
    need=res[c]['need']
    sel=qual[:need] if need>0 else []
    for a in sel: sel_ids.add(a['id'])
    contrib=sum(a['mgmv']*3*0.6 for a in sel)
    cat_cov[c]={'need':need,'qual':len(qual),'sel':len(sel),'contrib':contrib,'gap':res[c]['gap']}
    # 储备候选(合格但未入选)
for a in apps:
    qual = a['status'] in QUAL and a['comp']>=80
    insel = a['id'] in sel_ids
    contrib = a['mgmv']*3*0.6 if insel else None
    if insel: note='入选(预计月GMV降序)'
    elif qual: note='合格候选-类目无需招商(储备)'
    elif a['status']=='资质审核中': note='储备观察-资质审核中'
    elif a['comp']<80: note='储备观察-资质完整度<80%'
    else: note='储备观察'
    ws2.append([a['id'],a['name'],a['cat'],a['status'],a['date'],a['mgmv'],a['comp'],a['exp'],a['brands'],'是' if qual else '否','是' if insel else '否',round(contrib) if contrib else '—',note])
    if insel:
        for c in ws2[ws2.max_row]: c.fill=sel_fill
styl(ws2,[14,22,9,12,12,15,13,11,9,10,9,16,30])
ws2.freeze_panes='A2'
# Sheet3 覆盖测算与外拓
ws3=wb2.create_sheet('覆盖测算与外拓RC-07')
ws3.append(['类目编码','类目名称','优先级','缺口GMV(USD)','合格候选数','新商家需求(家)','入选商家数','入选预计Q4贡献合计(USD)','缺口覆盖率(%)','未覆盖缺口(USD)','需外拓家数(家)','处置建议'])
for c in order:
    d=cats[c]; rr=res[c]; cc=cat_cov[c]
    if rr['gap']<=0:
        covv='—';unc='—';ext='—';sugg='供给超额，不计入招商缺口'
    else:
        covv=round(cc['contrib']/rr['gap']*100,1); unc=round(rr['gap']-cc['contrib']); ext=math.ceil((rr['gap']-cc['contrib'])/rr['contrib_base']) if rr['gap']-cc['contrib']>0 else 0
        sugg='外拓%d家新商家' % ext if ext>0 else '申请池覆盖缺口，无需外拓'
    ws3.append([c,d['name'],rr['pri'],round(rr['gap']),cc['qual'],cc['need'],cc['sel'],round(cc['contrib']),covv,unc,ext,sugg])
styl(ws3,[9,10,9,15,11,14,10,24,12,16,13,30])
ws3.freeze_panes='A2'
# Sheet4 统计摘要与名单
ws4=wb2.create_sheet('统计摘要与招商名单')
ws4.append(['项目','数值','口径/说明'])
sm=[
 ('Q4平台GMV目标(USD)','$7,950,000','附件02招商目标，12类目加总'),
 ('12类目现状Q4预测GMV合计(USD)',f"{sum(res[c]['pred'] for c in order):,.0f}",'RC-01：近30天GMV×3×季节系数'),
 ('招商缺口类目数',8,'缺口率≥0的类目（CAT-01/CAT-08超额不计）'),
 ('新商家需求合计(家)',33,'RC-04逐类目ceil加总，与附件02一致'),
 ('申请池总数(家)',50,'附件03'),
 ('合格候选数(家)',32,'RC-05：状态合格且资质完整度≥80%'),
 ('入选招商目标商家数(家)',30,'RC-06：按预计月GMV降序、≤类目需求'),
 ('储备观察(家)',18,'资质审核中16家+完整度<80%且状态合格2家'),
 ('超额类目合格候选(家)',2,'AP-2025-047(CAT-01)/AP-2025-049(CAT-08)，类目无需招商'),
 ('需外拓类目数',4,'CAT-02/CAT-03/CAT-10/CAT-11覆盖率<100%'),
 ('需外拓家数合计',4,'各类目ceil(未覆盖缺口÷单商家Q4贡献基准)'),
]
for r in sm: ws4.append(list(r))
ws4.append([])
ws4.append(['招商目标商家名单(30家,按类目分组)','', ''])
for c in order:
    need=res[c]['need']; qual=[a for a in bycat.get(c,[]) if a['status'] in QUAL and a['comp']>=80]
    qual.sort(key=lambda a:-a['mgmv']); sel=qual[:need] if need>0 else []
    for a in sel: ws4.append([f"{a['id']} {a['name']}",cats[c]['name'],f"预计月GMV {a['mgmv']} USD / 完整度{a['comp']}% / {a['status']}"])
ws4.append([])
ws4.append(['需外拓类目清单','',''])
for c in ['CAT-02','CAT-03','CAT-10','CAT-11']:
    d=cats[c];cc=cat_cov[c];rr=res[c]
    ws4.append([f"{c} {d['name']}({rr['pri']})",f"缺口{round(rr['gap']):,}USD，入选贡献{round(cc['contrib']):,}USD，覆盖率{round(cc['contrib']/rr['gap']*100,1)}%，未覆盖{round(rr['gap']-cc['contrib']):,}USD，需外拓1家"])
ws4.append([])
ws4.append(['储备与排除说明','',''])
for t in ['资质审核中16家(AP-005/006/010/016/021/023/024/027/028/032/036/041/042/046/048/050)：材料审核阶段，不计入合格候选，转入储备观察',
 '状态合格但资质完整度<80% 2家：AP-2025-011(68%)、AP-2025-037(66%)，补齐材料后可复评',
 '超额类目合格候选2家：AP-2025-047(CAT-01纸尿裤耗材，类目供给超额167,000USD)、AP-2025-049(CAT-08玩具益智，超额79,500USD)，不计入招商需求，可作他类目调剂储备',
 '覆盖率<100%类目处置：CAT-02/CAT-03/CAT-10/CAT-11未覆盖缺口合计81,400USD，按RC-07外拓4家(每类目1家)；或提升在营商家GMV/延长大促窗口']:
    ws4.append([t,'',''])
styl(ws4,[44,16,60])
wb2.save('simulation/attempt_deliverable.xlsx')
print('saved; selected',len(sel_ids))
