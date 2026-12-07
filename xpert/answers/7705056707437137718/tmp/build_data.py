#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7705056707437137718 · 零售定价管理工作流/采集竞争商品价格
生成：
  attachments/附件01_我方商品价格表.xlsx（16SKU×渠道在售价格）
  attachments/附件02_竞品商品价格采集表.xlsx（~160条竞品价格记录）
  attachments/附件03_价格采集与比对规则.xlsx（PC-001~008）
  attachments/附件04_汇率与费用参数.xlsx
  deliverables/竞争商品价格采集与比对报告.xlsx
  tmp/derived.json
基准日：2025-11-01；采集窗口 2025-10-30~2025-11-01
"""
import json
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

ROOT = Path('/Users/pray/project/xpert/answers/7705056707437137718')
ATT=ROOT/'attachments'; DEL=ROOT/'deliverables'; TMP=ROOT/'tmp'
for d in (ATT,DEL,TMP): d.mkdir(parents=True, exist_ok=True)

# ============ 参数 ============
RATES={'USD':7.10,'EUR':7.80,'MXN':0.41,'GBP':9.20}  # 附件04
CH_CCY={'Amazon US':'USD','Amazon EU':'EUR','独立站':'USD','TikTok Shop US':'USD','Mercado Libre':'MXN'}
ALL_CH=['Amazon US','Amazon EU','独立站','TikTok Shop US','Mercado Libre']
# SKU: (名称, USD基准价, 市场偏置b, 渠道列表, 竞品品牌池)
SKUS=[
 ('BB-1000','轻便婴儿车',89.99, 0.22,ALL_CH,['Britax','Chicco','Goodbaby']),
 ('CS-200','提篮式安全座椅',129.99,-0.10,ALL_CH,['Cybex','Maxi-Cosi','Safety 1st']),
 ('BF-150','防胀气奶瓶150ml',12.99, 0.10,ALL_CH,['Dr. Brown','Pigeon','Comotomo']),
 ('FM-02','辅食料理机',59.99,  0.10,ALL_CH,['BEABA','Philips','Babybrezza']),
 ('BS-4P','婴儿床品4件套',39.99,-0.10,ALL_CH,['Mellisa','Cuddledry','Hanes']),
 ('CM-90','护脊婴儿床垫90×190',79.99,0.22,ALL_CH,['Colgate','Moonlight','Babyletto']),
 ('BS-300','二类婴儿洗发沐浴',14.99,-0.10,ALL_CH,['Mustela','Cetaphil Baby','Aveeno Baby']),
 ('CM-50','护臀膏50ml',9.99,  -0.22,ALL_CH,['Boudreaux','Desitin','Weleda']),
 ('NB-DB01','纸尿裤日用NB',24.99, 0.10,ALL_CH,['Pampers','Huggies','Bambo Nature']),
 ('FW-80','婴儿湿巾80抽',11.99, -0.22,ALL_CH,['WaterWipes','Huggies','Bubchen']),
 ('TK-100','早教积木100pcs',49.99, 0.22,ALL_CH,['Mega Bloks','LEGO Duplo','Hape']),
 ('SW-60','婴儿感统球60cm',29.99,-0.22,ALL_CH,['Trideer','URBNFit','B. toys']),
 ('SC-250','吸管杯250ml',13.99, 0.22,ALL_CH,['Munchkin','Nuby','Playtex']),
 ('HT-01','婴儿背带',34.99,   -0.22,['Amazon US','Amazon EU','独立站','TikTok Shop US','Mercado Libre'],['Ergobaby','Tula','Infantino']),
 ('TP-02','婴儿体温计额温枪',39.99,0.10,['Amazon US','Amazon EU','独立站'],['Braun','iHealth','Beurer']),
 ('SW-01','防惊跳睡袋',27.99,-0.10,ALL_CH,['Halo','ergobaby','Little Unicorn']),
]
PATTERNS=[(0.90,1.10),(0.85,1.15),(0.95,1.05),(0.88,1.12),(0.92,1.08)]
# 工程化异常： (sku, ch) -> outlier_factor（绝对系数，乘我方价）
OUTLIERS={('FM-02','Amazon US'):0.50, ('TK-100','独立站'):1.80, ('NB-DB01','Mercado Libre'):0.55, ('SW-60','Amazon EU'):1.40}
# 工程化剔除： (sku,ch,comp_idx) -> status
EXCLUDE={('CM-50','独立站',0):'缺货', ('CM-90','Amazon EU',1):'缺货',
         ('HT-01','Amazon EU',0):'采集失败'}
DATES=['2025-10-30','2025-10-31','2025-11-01']

def our_price(sku, ch):
    base=dict((s[0],s[2]) for s in SKUS)[sku]
    if ch=='Amazon US': return 'USD', round(base,2)
    if ch=='Amazon EU':  return 'EUR', round(base*0.92,2)
    if ch=='独立站':      return 'USD', round(base*1.08,2)
    if ch=='TikTok Shop US': return 'USD', round(base*0.94,2)
    if ch=='Mercado Libre':  return 'MXN', round(base*17.5)
    raise ValueError(ch)

# ============ 生成竞品记录 ============
comps=[]; cid=0
combo_idx=0
for sku,nm,base,bias,chs,brands in SKUS:
    for ch in chs:
        ccy,op=our_price(sku,ch)
        n_comp = 3 if (sku,ch) in OUTLIERS else 2
        for ci in range(n_comp):
            cid+=1
            status='在售'; note=''
            if (sku,ch,ci) in EXCLUDE:
                status=EXCLUDE[(sku,ch,ci)]
            # 价格
            if (sku,ch) in OUTLIERS and ci==1:
                price=round(op*OUTLIERS[(sku,ch)],2)
            elif (sku,ch) in OUTLIERS:
                f=(0.95,1.05)[0 if ci==0 else 1]
                price=round(op*(1+bias)*f,2)
            else:
                f1,f2=PATTERNS[combo_idx%len(PATTERNS)]
                price=round(op*(1+bias)*((f1,f2)[ci]),2)
            if status=='采集失败': price=None
            cny = round(price*RATES[ccy],2) if price is not None else None
            comps.append(dict(id=f'CP-{cid:03d}',sku=sku,brand=brands[ci%3],prod=f'{nm}同类竞品{ci+1}',
                ch=ch,mkt={'Amazon US':'US','Amazon EU':'EU','独立站':'US','TikTok Shop US':'US','Mercado Libre':'MX'}[ch],
                ccy=ccy,price=price,cny=cny,date=DATES[cid%3],status=status,note=note))
        combo_idx+=1
print('竞品记录:',len(comps),'组合数:',combo_idx)

# ============ 有效性与异常判定（两阶段） ============
def group_key(c): return (c['sku'],c['ch'])
groups={}
for c in comps: groups.setdefault(group_key(c),[]).append(c)
# 阶段1：状态/价格有效性
for c in comps:
    c['valid']=True; c['excl_reason']=''
    if c['status'] in ('缺货','下架'): c['valid']=False; c['excl_reason']=f"状态{c['status']}不计入统计"
    elif c['price'] is None or c['price']<=0: c['valid']=False; c['excl_reason']='采集价缺失/无效'
# 阶段2：极端偏离（>30%）——先算全组有效中位数M0，标记异常剔除，再算M1
for k,cs in groups.items():
    val=[c for c in cs if c['valid']]
    if len(val)<2: continue
    prices=sorted(c['price'] for c in val)
    m0=prices[len(prices)//2] if len(prices)%2 else (prices[len(prices)//2-1]+prices[len(prices)//2])/2
    for c in val:
        if abs(c['price']-m0)/m0>0.30:
            c['valid']=False; c['excl_reason']=f"价格偏离组内中位数{abs(c['price']-m0)/m0*100:.0f}%>30%（疑似清仓/定制/采集错误）"
# 阶段3：每组合统计
stats={}
for k,cs in groups.items():
    val=[c for c in cs if c['valid']]
    sku,ch=k; ccy,op=our_price(sku,ch)
    op_cny=round(op*RATES[ccy],2)
    if len(val)<2:
        stats[k]=dict(sku=sku,ch=ch,ccy=ccy,op=op,op_cny=op_cny,n=len(val),
                      lo=None,hi=None,med=None,gap=None,pos='数据不足',outliers=len(cs)-len(val))
        continue
    ps=sorted(c['cny'] for c in val)
    n=len(ps); med=ps[n//2] if n%2 else round((ps[n//2-1]+ps[n//2])/2,2)
    lo,hi=ps[0],ps[-1]
    gap=round((med-op_cny)/med*100,1)
    pos='低于市场' if gap>15 else ('高于市场' if gap<-15 else '持平')
    stats[k]=dict(sku=sku,ch=ch,ccy=ccy,op=op,op_cny=op_cny,n=n,lo=lo,med=med,hi=hi,gap=gap,pos=pos,
                  outliers=len(cs)-len(val))
from collections import Counter
pos_cnt=Counter(s['pos'] for s in stats.values())
print('定位分布:',dict(pos_cnt))
print('异常竞品数:',sum(1 for c in comps if not c['valid']))
for k,s in stats.items():
    if s['pos']=='数据不足' or s['outliers']:
        print(k,s['pos'],'有效',s['n'],'异常',s['outliers'])

# ============ 写附件 ============
HDR_FILL=PatternFill('solid',fgColor='1F4E78'); HDR_FONT=Font(bold=True,color='FFFFFF',size=10)
TITLE_FONT=Font(bold=True,size=13); NOTE_FONT=Font(italic=True,size=9,color='555555')
THIN=Border(*[Side(style='thin',color='BFBFBF')]*4); WRAP=Alignment(wrap_text=True,vertical='top')
def style_sheet(ws,headers,rows,title,notes=None,widths=None):
    r=1; ws.cell(r,1,title).font=TITLE_FONT; r+=1
    if notes:
        for n in notes: ws.cell(r,1,n).font=NOTE_FONT; r+=1
        r+=1
    for j,h in enumerate(headers,1):
        c=ws.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
    r+=1
    for row in rows:
        for j,v in enumerate(row,1):
            c=ws.cell(r,j,v); c.border=THIN; c.alignment=WRAP
        r+=1
    if widths:
        for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width=w
    ws.freeze_panes='A4'

# 附件01 我方价格表
wb=openpyxl.Workbook(); ws=wb.active; ws.title='我方商品价格'
hdr=['SKU','商品名称','渠道','市场','币种','我方售价(原币)','我方售价(CNY)','价格类型','备注']
data=[]
for sku,nm,base,bias,chs,brands in SKUS:
    for ch in chs:
        ccy,p=our_price(sku,ch)
        ptype='日常售价'
        if ch=='TikTok Shop US': ptype='直播专享价'
        if ch=='独立站': ptype='官网价'
        data.append([sku,nm,ch,{'Amazon US':'US','Amazon EU':'EU','独立站':'US','TikTok Shop US':'US','Mercado Libre':'MX'}[ch],
                     ccy,p,round(p*RATES[ccy],2),ptype,'双11活动价另行配置，不在本表'])
style_sheet(ws,hdr,data,'棉朵BloomBaby · 零售定价管理工作流 · 附件01 我方商品价格表（16SKU在售渠道价格，基准日2025-11-01）',
 notes=['口径说明：①价格为当前在售标价（非活动价），双11活动价由促销系统另行配置；②CNY价格=原币售价×附件04汇率；③渠道准入见SKU参数速查（TP-02医疗器械类不入TikTok Shop/Mercado Libre）。'],
 widths=[10,18,15,7,7,13,13,10,26])
wb.save(ATT/'附件01_我方商品价格表.xlsx')

# 附件02 竞品采集表
wb=openpyxl.Workbook(); ws=wb.active; ws.title='竞品价格采集'
hdr=['竞品ID','关联SKU','竞品品牌','竞品产品','平台','市场','币种','采集价(原币)','采集价(CNY)','采集日期','状态','备注']
data=[]
for c in comps:
    data.append([c['id'],c['sku'],c['brand'],c['prod'],c['ch'],c['mkt'],c['ccy'],
                 c['price'] if c['price'] is not None else '采集失败',c['cny'] if c['cny'] is not None else '',
                 c['date'],c['status'],c['note']])
style_sheet(ws,hdr,data,'棉朵BloomBaby · 零售定价管理工作流 · 附件02 竞品商品价格采集表（160条，采集窗口2025-10-30~11-01）',
 notes=['口径说明：①采集价=竞品Listing当前标价（非促销价/非券后价）；②CNY价格=原币价×附件04汇率，保留2位小数；③状态：在售/缺货/下架/采集失败；④每SKU×渠道配置2个竞品（异常组合3个），覆盖Amazon US/Amazon EU/独立站/TikTok Shop US/Mercado Libre。'],
 widths=[9,10,16,22,15,7,7,12,12,11,9,10])
wb.save(ATT/'附件02_竞品商品价格采集表.xlsx')

# 附件03 规则
wb=openpyxl.Workbook(); ws=wb.active; ws.title='价格采集与比对规则'
hdr=['规则编号','规则名称','规则内容']
rules=[
 ('PC-001','采集口径','采集价=竞品Listing当前标价（非促销价、非券后价、非变体最低价）；采集窗口2025-10-30~2025-11-01；状态为缺货/下架的记录不计入价格统计但保留在采集明细'),
 ('PC-002','币种换算','所有价格统一折算为CNY比较：CNY价=原币价×附件04当日汇率（USD/CNY 7.10、EUR/CNY 7.80、MXN/CNY 0.41、GBP/CNY 9.20），保留2位小数'),
 ('PC-003','价格带统计','同一SKU×同一渠道的有效竞品≥2个时计算价格带：最低价/中位价/最高价（CNY）；中位价=有效价升序排列后中间值（偶数个取中间两值平均，保留2位小数）'),
 ('PC-004','价差率','价差率=（竞品中位价CNY-我方售价CNY）÷竞品中位价CNY×100%，保留1位小数；正值表示我方售价低于竞品中位价（价格优势），负值表示高于市场'),
 ('PC-005','市场定位判定','价差率>+15%→低于市场（价格优势）；-15%≤价差率≤+15%→持平；价差率<-15%→高于市场；有效竞品<2个→数据不足不判定'),
 ('PC-006','异常判定','两阶段剔除：①状态缺货/下架、价格缺失或≤0的记录直接无效；②对剩余有效记录先求组内中位数M0，单条价格偏离M0超过±30%的标记异常并剔除（疑似清仓/定制装/采集错误），保留在采集明细并注明原因；再以剩余有效记录按PC-003重算中位价'),
 ('PC-007','覆盖统计','采集覆盖率=可计算价格带的SKU×渠道组合数÷我方在售SKU×渠道组合数；我方在售组合以附件01价格表行为准'),
 ('PC-008','交付结构','输出《竞争商品价格采集与比对报告》：采集明细（全量+有效性标记）、SKU×渠道价格带与市场定位、异常价格清单、汇总统计、口径说明五部分'),
]
style_sheet(ws,hdr,rules,'棉朵BloomBaby · 零售定价管理工作流 · 附件03 价格采集与比对规则（PC-001~008，2025-10-31版）',
 notes=['说明：PC-001~008为本次价格采集与比对的唯一判定依据；核验基准日2025-11-01；汇率取附件04基准值。'],
 widths=[10,16,120])
wb.save(ATT/'附件03_价格采集与比对规则.xlsx')

# 附件04 汇率与费用
wb=openpyxl.Workbook(); ws=wb.active; ws.title='汇率与费用参数'
hdr=['参数类别','项目','数值','单位','适用渠道/备注']
rows=[
 ('汇率','USD/CNY',7.10,'','Amazon US/独立站/TikTok Shop US'),
 ('汇率','EUR/CNY',7.80,'','Amazon EU'),
 ('汇率','MXN/CNY',0.41,'','Mercado Libre墨西哥站'),
 ('汇率','GBP/CNY',9.20,'','备用（本批次未使用）'),
 ('平台费用','Amazon US referral fee',15,'%','售价比例，不计入本次比对'),
 ('平台费用','Amazon EU referral fee',15,'%','售价比例，不计入本次比对'),
 ('平台费用','独立站支付手续费',3.4,'%','第三方支付通道费率参考'),
 ('平台费用','TikTok Shop US commission',6,'%','售价比例参考（类目浮动）'),
 ('平台费用','Mercado Libre Mexico commission',16,'%','售价比例参考（含增值税）'),
 ('物流参考','小包专线均价',38,'CNY/件','0.5kg以内参考，不计入比对'),
]
style_sheet(ws,hdr,rows,'棉朵BloomBaby · 零售定价管理工作流 · 附件04 汇率与费用参数（基准日2025-11-01）',
 notes=['口径说明：①汇率为2025-11-01基准中间价，采集窗口内按此统一折算；②平台费用为费率参考参数，本任务价格比对不扣除费用；③GBP汇率备用。'],
 widths=[10,30,10,8,40])
wb.save(ATT/'附件04_汇率与费用参数.xlsx')

# ============ deliverable ============
wb=openpyxl.Workbook()
ws=wb.active; ws.title='采集明细'
hdr=['竞品ID','关联SKU','SKU名称','竞品品牌','平台','市场','币种','采集价(原币)','采集价(CNY)','采集日期','状态','有效性','剔除/异常原因']
NM=dict((s[0],s[1]) for s in SKUS)
data=[]
for c in comps:
    eff='有效' if c['valid'] else '无效'
    data.append([c['id'],c['sku'],NM[c['sku']],c['brand'],c['ch'],c['mkt'],c['ccy'],
                 c['price'] if c['price'] is not None else '采集失败',c['cny'] if c['cny'] is not None else '',
                 c['date'],c['status'],eff,c['excl_reason']])
style_sheet(ws,hdr,data,'棉朵BloomBaby · 竞争商品价格采集与比对报告 · 采集明细（160条）',
 notes=['口径说明：①有效性按PC-006两阶段判定（状态/无效价→组内中位数±30%极端偏离）；②无效记录保留在明细中备查但不参与价格带统计。'],
 widths=[9,10,16,16,15,7,7,12,12,11,9,8,52])
ws2=wb.create_sheet('价格带与定位')
hdr2=['SKU','商品名称','渠道','我方售价(原币)','我方售价(CNY)','有效竞品数','竞品最低(CNY)','竞品中位(CNY)','竞品最高(CNY)','价差率(%)','市场定位','剔除竞品数']
data2=[]
for (sku,ch),s in stats.items():
    if s['pos']=='数据不足':
        data2.append([sku,NM[sku],ch,f"{s['ccy']} {s['op']}",s['op_cny'],s['n'],'—','—','—','—',s['pos'],s['outliers']])
    else:
        data2.append([sku,NM[sku],ch,f"{s['ccy']} {s['op']}",s['op_cny'],s['n'],s['lo'],s['med'],s['hi'],s['gap'],s['pos'],s['outliers']])
style_sheet(ws2,hdr2,data2,'棉朵BloomBaby · 竞争商品价格采集与比对报告 · SKU×渠道价格带与市场定位（78组合）',
 notes=['口径说明：①价差率=（竞品中位CNY-我方售价CNY）÷竞品中位CNY×100%（PC-004）；②市场定位阈值±15%（PC-005）；③有效竞品<2个判数据不足。'],
 widths=[10,18,15,14,12,9,12,12,12,10,9,9])
ws3=wb.create_sheet('异常价格清单')
hdr3=['竞品ID','关联SKU','平台','币种','采集价(原币)','采集价(CNY)','状态','异常类型','异常说明']
data3=[]
for c in comps:
    if not c['valid']:
        typ='状态剔除' if c['status'] in ('缺货','下架') else ('无效价' if c['price'] is None or (c['price'] or 0)<=0 else '极端偏离')
        data3.append([c['id'],c['sku'],c['ch'],c['ccy'],c['price'] if c['price'] is not None else '采集失败',
                      c['cny'] if c['cny'] is not None else '',c['status'],typ,c['excl_reason']])
style_sheet(ws3,hdr3,data3,'棉朵BloomBaby · 竞争商品价格采集与比对报告 · 异常价格清单',
 notes=['说明：异常记录不参与价格带统计；极端偏离记录建议运营复核是否清仓/定制/采集错误后决定是否恢复统计。'],
 widths=[9,10,15,7,12,12,9,10,60])
ws4=wb.create_sheet('汇总统计')
n_combos=len(stats); n_valid=sum(1 for s in stats.values() if s['pos']!='数据不足')
rows4=[['指标','数值','口径'],
 ['竞品采集记录总数',len(comps),'附件02全部记录'],
 ['有效竞品记录数',sum(1 for c in comps if c['valid']),'PC-006两阶段判定后'],
 ['无效/异常记录数',sum(1 for c in comps if not c['valid']),'状态剔除+无效价+极端偏离'],
 ['我方在售SKU×渠道组合数',n_combos,'附件01价格表行数'],
 ['可计算价格带组合数',n_valid,'有效竞品≥2'],
 ['数据不足组合数',n_combos-n_valid,'有效竞品<2'],
 ['采集覆盖率',f"{n_valid}/{n_combos}={n_valid/n_combos*100:.1f}%",'PC-007'],
 ['低于市场组合数',pos_cnt.get('低于市场',0),'价差率>+15%'],
 ['持平组合数',pos_cnt.get('持平',0),'-15%≤价差率≤+15%'],
 ['高于市场组合数',pos_cnt.get('高于市场',0),'价差率<-15%'],
]
style_sheet(ws4,['指标','数值','口径'],rows4[1:],'棉朵BloomBaby · 汇总统计',widths=[26,30,40])
ws5=wb.create_sheet('口径与说明')
rows5=[['项目','内容'],
 ['核验基准日','2025-11-01；采集窗口2025-10-30~2025-11-01'],
 ['比对范围','我方在售SKU×渠道78个组合（TP-02医疗器械类仅3渠道）'],
 ['价格口径','采集价=竞品当前标价（非促销/券后价）；我方价=当前在售标价（非双11活动价）'],
 ['汇率口径','USD/CNY 7.10、EUR/CNY 7.80、MXN/CNY 0.41（附件04基准值）'],
 ['统计口径','中位价=有效价升序中间值（偶数取两值平均）；价差率分母=竞品中位价CNY'],
 ['异常口径','缺货/下架/无效价直接剔除；组内中位数±30%极端偏离二次剔除（PC-006）'],
 ['定位阈值','价差率>+15%低于市场、<-15%高于市场、其间持平（PC-005）'],
 ['复算方式','全部数字可由附件01我方价+附件02采集价+附件04汇率+PC-001~008复算'],
]
style_sheet(ws5,['项目','内容'],rows5[1:],'棉朵BloomBaby · 口径与说明',widths=[16,110])
wb.save(DEL/'竞争商品价格采集与比对报告.xlsx')

# ============ derived.json ============
out=dict(base_date='2025-11-01',n_combos=n_combos,n_valid_combos=n_valid,n_records=len(comps),
 n_valid_records=sum(1 for c in comps if c['valid']),n_invalid=sum(1 for c in comps if not c['valid']),
 pos_cnt=dict(pos_cnt),coverage=f'{n_valid}/{n_combos}',
 stats={f'{k[0]}|{k[1]}':v for k,v in stats.items()},
 records=[{kk:c[kk] for kk in ('id','sku','ch','ccy','price','cny','date','status','valid','excl_reason')} for c in comps])
json.dump(out,open(TMP/'derived.json','w'),ensure_ascii=False,indent=1)
print('DONE combos:',n_combos,'valid:',n_valid,'pos:',dict(pos_cnt),'records:',len(comps))
import os
for f in sorted(os.listdir(ATT)): print(' att:',f)
print(' del:',os.listdir(DEL))
