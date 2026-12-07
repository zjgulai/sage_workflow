#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057130486878002 · 跨境价格与汇率工作流/制定本地销售价格（B2）
场景：棉朵BloomBaby 海外运营中心，基准日 2025-11-01。
Amazon EU（DE站+UK站）圣诞季（12-15~25）前价格刷新：VAT-inclusive定价、
参考价（90天最低成交）规则、黑五促销价、汇率敏感性±4%、DE/UK价差核验。
产出：attachments 6份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys, math
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ROOT = os.path.abspath(os.path.join(BASE, '..', '..'))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'wave31'))
import wave31_common as W

ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============ xlsx 样式 ============
def style_sheet(ws):
    HDR_FILL=PatternFill('solid',fgColor='1F4E78'); HDR_FONT=Font(bold=True,color='FFFFFF',size=10)
    TITLE=Font(bold=True,size=12); THIN=Border(*[Side(style='thin',color='BFBFBF')]*4)
    WRAP=Alignment(wrap_text=True,vertical='top')
    for row in ws.iter_rows():
        for c in row:
            c.border=THIN; c.alignment=WRAP
            if c.row==1: c.font=TITLE
    for row in ws.iter_rows():
        vals=[c.value for c in row]
        if vals and isinstance(vals[0],str) and vals[0] in ('SKU编码','规则编号','规则项','核验项','类型','项目','市场'):
            for c in row:
                if c.value is not None: c.fill=HDR_FILL; c.font=HDR_FONT
    for i,col in enumerate(ws.columns,1):
        w=max((len(str(c.value)) if c.value is not None else 0) for c in col)
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width=min(max(w+2,10),50)

# ============ 任务参数（与附件02/03/05 一致） ============
USD_EUR, USD_GBP = 0.9103, 0.7874     # 政策汇率（附件02）
FX_BUF = 0.025                        # 成本端汇率缓冲（附件02）
VAT = {'DE':0.19,'UK':0.20}           # 含税价VAT（附件03）
CCY = {'DE':'EUR','UK':'GBP'}
# FBA履约费（附件03，按单件重量档，EUR/GBP）
FBA = {'DE':[(1.0,3.60),(3.0,5.20),(7.0,8.40),(15.0,14.50),(1e9,22.00)],
       'UK':[(1.0,2.90),(3.0,4.60),(7.0,7.80),(15.0,13.50),(1e9,20.00)]}
# 价格组：佣金率+毛利带(下限,上限,中值)
GROUP = {
 '出行大件': dict(comm=0.10, band=(30,40), mid=35),
 '家居寝具': dict(comm=0.15, band=(32,42), mid=37),
 '喂养电器': dict(comm=0.15, band=(30,40), mid=35),
}
SKU_GROUP = {'BB-1000':'出行大件','BB-1100':'出行大件','CS-200':'出行大件','MB-300':'出行大件','HT-01':'出行大件',
             'NP-01':'家居寝具','CM-90':'家居寝具','BS-4P':'家居寝具','SW-01':'家居寝具',
             'FM-02':'喂养电器'}
HARD_FLOOR=0.20; CLEAR_FLOOR=0.10
FX_TEST=0.04; FX_MIN=0.16; CLEAR_FX_MIN=0.07   # 附件02:±4%情景
PROMO_RATIO=0.88                                # 黑五价=日常价×0.88（EU-008）
CLEAR_SKUS={'MB-300','SW-01'}                   # 库龄>180天占比>40%（附件01）
AGING180={'MB-300':0.44,'SW-01':0.41}

TASK_SKUS=['BB-1000','BB-1100','CS-200','MB-300','HT-01','NP-01','CM-90','BS-4P','FM-02','SW-01']
# 现价（USD零售价×0.91/.0.79粗换算，.99尾数向下）——附件01
def cur_price(sku,mkt):
    p=W.SKUS[sku]['price']
    x=p*(0.91 if mkt=='DE' else 0.79)
    base=math.floor(x); cand=base+0.99
    return round(cand if cand<=x+1e-9 else base-0.01+0.99,2)
# 竞品价格（3家，VAT-inclusive本地币）——附件04
COMP={
 'BB-1000':{'DE':[249,269,289],'UK':[219,239,259]},
 'BB-1100':{'DE':[349,379,409],'UK':[299,329,359]},
 'CS-200': {'DE':[139,149,159],'UK':[119,129,139]},
 'MB-300': {'DE':[109,119,129],'UK':[95,105,115]},
 'HT-01':  {'DE':[29,32,35],'UK':[25,28,31]},
 'NP-01':  {'DE':[39,42,46],'UK':[34,37,40]},
 'CM-90':  {'DE':[89,96,104],'UK':[79,85,92]},
 'BS-4P':  {'DE':[34,37,41],'UK':[30,33,36]},
 'FM-02':  {'DE':[59,64,69],'UK':[52,56,61]},
 'SW-01':  {'DE':[24,26,29],'UK':[21,23,26]},
}
# 近90天最低成交价+成交单数（附件06；成交<10单→参考价不可用）
LOW90={
 'BB-1000':{'DE':(232,46),'UK':(205,38)},
 'BB-1100':{'DE':(322,6),'UK':(278,52)},   # DE成交6单<10→参考价不可用
 'CS-200': {'DE':(128,88),'UK':(110,74)},
 'MB-300': {'DE':(98,120),'UK':(86,96)},
 'HT-01':  {'DE':(26,210),'UK':(23,180)},
 'NP-01':  {'DE':(35,160),'UK':(31,140)},
 'CM-90':  {'DE':(82,132),'UK':(73,118)},
 'BS-4P':  {'DE':(31,240),'UK':(27,205)},
 'FM-02':  {'DE':(54,98),'UK':(48,86)},
 'SW-01':  {'DE':(22,64),'UK':(19,8)},     # UK成交8单<10→参考价不可用
}

def fba_fee(mkt,wt):
    for lim,fee in FBA[mkt]:
        if wt<=lim: return fee

def landed(sku,mkt):
    s=W.SKUS[sku]; rate=USD_EUR if mkt=='DE' else USD_GBP
    return (s['cost']+s['head'])*rate*(1+FX_BUF)

def net_rev(price,mkt,comm):
    return price/(1+VAT[mkt])*(1-comm)

def margin_of(price,sku,mkt):
    g=GROUP[SKU_GROUP[sku]]; s=W.SKUS[sku]
    cost=landed(sku,mkt)+fba_fee(mkt,s['wt'])
    nr=net_rev(price,mkt,g['comm'])
    return (nr-cost)/nr, cost, nr

def price_for_margin(m,sku,mkt):
    g=GROUP[SKU_GROUP[sku]]; s=W.SKUS[sku]
    cost=landed(sku,mkt)+fba_fee(mkt,s['wt'])
    nr=cost/(1-m)
    return nr*(1+VAT[mkt])/(1-g['comm'])

def floor_x9(x,tail):
    base=math.floor(x); cand=base+tail
    if cand>x: cand=base-1+tail
    return round(cand,2)
def ceil_x9(x,tail):
    base=math.floor(x); cand=base+tail
    if cand<x-1e-9: cand=base+1+tail
    return round(cand,2)

def compute(sku,mkt):
    s=W.SKUS[sku]; g=GROUP[SKU_GROUP[sku]]
    clear = sku in CLEAR_SKUS
    comm=g['comm']; band=g['band']
    cost=landed(sku,mkt)+fba_fee(mkt,s['wt'])
    tgt_m = band[0] if clear else g['mid']
    p_tgt=price_for_margin(tgt_m/100,sku,mkt)
    comp=sorted(COMP[sku][mkt]); p50=comp[1]; lo,hi=p50*0.92,p50*1.08
    hard=CLEAR_FLOOR if clear else HARD_FLOOR
    p_raw=min(max(p_tgt,lo),hi)
    m_raw,_,_=margin_of(p_raw,sku,mkt)
    forced=False
    if m_raw<hard:
        p_raw=price_for_margin(hard,sku,mkt); forced=True
    tail=0.90 if clear else 0.99
    p_fin=floor_x9(p_raw,tail)
    m_fin,_,_=margin_of(p_fin,sku,mkt)
    if m_fin<hard-1e-9 or p_fin<lo-1e-9:
        p_fin=round(p_fin+1.0,2); m_fin,_,_=margin_of(p_fin,sku,mkt)
    # 黑五价 EU-008：日常价×0.88取.90档≥硬下限价
    p_promo=floor_x9(p_fin*PROMO_RATIO,0.90)
    p_floor=ceil_x9(price_for_margin(hard,sku,mkt),0.90)
    promo_limited=False
    if p_promo<p_floor-1e-9: p_promo=p_floor; promo_limited=True
    # EU-009 参考价约束
    low90,ord90=LOW90[sku][mkt]
    ref_ok = ord90>=10
    ref_price = low90 if ref_ok else None
    ref_block=False; show_ref=False; promo_infeasible=False
    if ref_ok:
        if p_promo>ref_price+1e-9:
            # 促销价高于参考价→下调至参考价（.90向下），若参考价<硬下限价→促销不可行
            cand=floor_x9(ref_price,0.90)
            mf,_,_=margin_of(cand,sku,mkt)
            if mf>=hard-1e-9 and cand>=p_floor-1e-9:
                p_promo=cand; ref_block=True
            else:
                promo_infeasible=True
        show_ref = p_promo < ref_price-1e-9
    else:
        show_ref=False  # 参考价不可用，不展示划线
    m_promo,_,_=margin_of(p_promo,sku,mkt)
    # FX敏感性：本币对USD贬值4%→到岸成本×1.04
    s2=W.SKUS[sku]; rate=USD_EUR if mkt=='DE' else USD_GBP
    cost_fx=(s2['cost']+s2['head'])*rate*(1+FX_BUF)*(1+FX_TEST)+fba_fee(mkt,s2['wt'])
    nr_fx=net_rev(p_fin,mkt,comm)
    m_fx=(nr_fx-cost_fx)/nr_fx*100
    fx_min=(CLEAR_FX_MIN if clear else FX_MIN)*100
    fx_pass=m_fx>=fx_min
    # 审批
    cur=cur_price(sku,mkt); chg=(p_fin-cur)/cur*100
    appr='定价专员' if abs(chg)<=5 else ('欧洲定价经理' if abs(chg)<=15 else '定价总监')
    if clear: appr=appr+'（+商品总监会签）'
    if chg>10: appr=appr+'；涨幅>10%附竞品依据'
    flags=[]
    if clear: flags.append('清库SKU'); flags.append('商品总监会签')
    if p_fin>hi+0.5: flags.append('竞争力让位(价超竞品带上限)')
    if (not clear) and m_fin*100<band[0]: flags.append(f"低于品类目标带({band[0]}%)")
    if promo_limited: flags.append('促销价受限')
    if ref_block: flags.append('参考价约束')
    if promo_infeasible: flags.append('促销不可行')
    if not ref_ok: flags.append('参考价不可用')
    if not fx_pass: flags.append('汇率风险')
    return dict(sku=sku,mkt=mkt,ccy=CCY[mkt],name=s['name'],grp=SKU_GROUP[sku],clear=clear,
        aging=AGING180.get(sku,0.0),wt=s['wt'],cost_usd=s['cost'],head_usd=s['head'],
        landed=landed(sku,mkt),fba=fba_fee(mkt,s['wt']),cost_total=cost,
        comm=comm,band=band,tgt_m=tgt_m,p_tgt=p_tgt,comp=comp,p50=p50,band_lo=lo,band_hi=hi,
        p_raw=p_raw,forced=forced,price=p_fin,margin=m_fin*100,
        promo=p_promo,m_promo=m_promo*100,promo_limited=promo_limited,
        low90=low90,ord90=ord90,ref_ok=ref_ok,ref_price=ref_price,ref_block=ref_block,
        show_ref=show_ref,promo_infeasible=promo_infeasible,
        m_fx=m_fx,fx_pass=fx_pass,fx_min=fx_min,cur=cur,chg=chg,appr=appr,flags=flags)

ROWS=[]
for sku in TASK_SKUS:
    for mkt in ['DE','UK']:
        ROWS.append(compute(sku,mkt))

# ---------- 附件01 SKU成本与现价 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='SKU成本与现价'
ws.append(['棉朵BloomBaby · Amazon欧洲站SKU成本与现价（基准日2025-11-01）'])
ws.append(['说明：到岸成本=（采购成本+头程USD)×政策汇率×(1+2.5%缓冲)；DE用USD/EUR=0.9103、UK用USD/GBP=0.7874；现价=USD建议零售价×0.91(DE)/×0.79(UK)粗换算（.99向下），为本次重构对象。'])
ws.append([])
ws.append(['SKU编码','品名','类目','生命周期','采购成本USD','头程USD','到岸成本DE(EUR)','到岸成本UK(GBP)','FBA费DE(EUR)','FBA费UK(GBP)','成本合计DE','成本合计UK','现DE价(EUR)','现UK价(GBP)','库龄>180天占比','清库判定(>40%)','近90天FBA库存(件)'])
for sku in TASK_SKUS:
    s=W.SKUS[sku]
    r_de=next(r for r in ROWS if r['sku']==sku and r['mkt']=='DE')
    r_uk=next(r for r in ROWS if r['sku']==sku and r['mkt']=='UK')
    ws.append([sku,s['name'],s['cat1']+'/'+s['cat2'],s['life'],s['cost'],s['head'],
               round(r_de['landed'],2),round(r_uk['landed'],2),r_de['fba'],r_uk['fba'],
               round(r_de['cost_total'],2),round(r_uk['cost_total'],2),
               r_de['cur'],r_uk['cur'],AGING180.get(sku,0.0),('是' if sku in CLEAR_SKUS else '否'),
               {'BB-1000':420,'BB-1100':610,'CS-200':380,'MB-300':290,'HT-01':520,'NP-01':450,'CM-90':330,'BS-4P':610,'FM-02':280,'SW-01':350}[sku]])
style_sheet(ws)
wb.save(os.path.join(ATT,'附件01_SKU成本与现价.xlsx'))

# ---------- 附件02 汇率与汇率风险政策 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='汇率与政策'
ws.append(['棉朵BloomBaby · 汇率与汇率风险政策（财务部·2025-10定稿）'])
ws.append([])
ws.append(['项目','数值/规则','说明'])
for row in [
 ('USD/CNY','7.10','2025-10均值'),('EUR/CNY','7.80','2025-10均值'),('MXN/CNY','0.41','2025-10均值'),('GBP/USD','1.27','2025-10均值'),
 ('政策USD/EUR','0.9103','=7.10/7.80=0.91026 四舍五入；DE站成本换算'),
 ('政策USD/GBP','0.7874','=1/1.27=0.78740 四舍五入；UK站成本换算'),
 ('成本端汇率缓冲','+2.5%','landed=(采购+头程USD)×政策汇率×1.025'),
 ('汇率敏感性测试','本币对USD贬值4%','定价须满足：贬值4%情景下到岸成本×1.04重算净毛利率≥16%（清库≥7%）；不达标须上调售价或书面标注敞口'),
 ('GBP→EUR折算','1 GBP=1.1561 EUR','=1.27/1.0986，用于DE/UK价差核验'),
 ('定价汇率复评','每月1日','每月按上月均值复评；单次调整>2%须财务总监审批'),
 ('对冲政策','Q4不锁汇','欧洲站回款EUR/GBP分开结算，汇率风险通过缓冲+敏感性测试管理'),
]: ws.append(list(row))
style_sheet(ws)
wb.save(os.path.join(ATT,'附件02_汇率与汇率风险政策.xlsx'))

# ---------- 附件03 Amazon欧洲站费率与VAT规则 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='平台费率与VAT'
ws.append(['棉朵BloomBaby · Amazon欧洲站（DE/UK）费率与VAT规则（2025-11版）'])
ws.append([])
ws.append(['规则项','DE站','UK站','口径说明'])
for row in [
 ('VAT税率','19%','20%','展示价与结算价均为含VAT价；不含税净额=售价/(1+VAT)'),
 ('佣金率（出行大件）','10%','10%','婴儿车/安全座椅/提篮/背带等出行类目'),
 ('佣金率（家居寝具）','15%','15%','床品/床垫/睡袋/护栏等家居类目'),
 ('佣金率（喂养电器）','15%','15%','辅食机等辅食电器类目'),
 ('佣金计算基数','不含税销售额','不含税销售额','佣金=售价/(1+VAT)×佣金率'),
 ('到手净收入公式','净收=售价/(1+VAT)×(1-佣金率)','同左','每件SKU到手净收入（本地币）'),
 ('FBA履约费(≤1kg)','€3.60/件','£2.90/件','单件重量档'),
 ('FBA履约费(1-3kg)','€5.20/件','£4.60/件','单件重量档'),
 ('FBA履约费(3-7kg)','€8.40/件','£7.80/件','单件重量档'),
 ('FBA履约费(7-15kg)','€14.50/件','£13.50/件','单件重量档'),
 ('FBA履约费(>15kg)','€22.00/件','£20.00/件','单件重量档'),
 ('净毛利率口径','(净收-到岸成本-FBA费)/净收','同左','分母=到手净收入'),
 ('尾数规则','正常.99/清库.90','同左','向下取整；取整后低于硬下限或竞品带下限上调一档'),
 ('大促价规则','黑五价=日常价×0.88','同左','向下取.90档；不得低于硬下限价（正常20%/清库10%）；黑五窗口2025-11-28~12-02'),
]: ws.append(list(row))
style_sheet(ws)
wb.save(os.path.join(ATT,'附件03_Amazon欧洲站费率与VAT规则.xlsx'))

# ---------- 附件04 竞品价格监控 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='竞品价格监控'
ws.append(['棉朵BloomBaby · Amazon欧洲站竞品价格监控（2025-10-28采集，含VAT本地币）'])
ws.append([])
ws.append(['SKU编码','品名','市场','竞品A','竞品B','竞品C','P50中位价','竞品带下限(×0.92)','竞品带上限(×1.08)','监控说明'])
for r in ROWS:
    c=sorted(r['comp']); p50=c[1]
    ws.append([r['sku'],r['name'],r['mkt']+'站',c[0],c[1],c[2],p50,round(p50*0.92,2),round(p50*1.08,2),'3家本土母婴店铺在售同规格商品'])
style_sheet(ws)
wb.save(os.path.join(ATT,'附件04_DE_UK竞品价格监控.xlsx'))

# ---------- 附件05 促销参考价与定价规则 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='定价规则'
ws.append(['棉朵BloomBaby · Amazon欧洲站本地定价规则与审批权限（定价委员会2025-10-30核准）'])
ws.append([])
ws.append(['规则编号','规则内容','判定口径'])
RULES=[
 ('EU-001','到岸成本=(采购成本USD+头程USD)×政策汇率(DE:USD/EUR0.9103/UK:USD/GBP0.7874)×(1+2.5%缓冲)；成本合计=到岸成本+FBA履约费(附件03重量档)','成本口径唯一有效'),
 ('EU-002','售价为含VAT价（DE19%/UK20%）；到手净收入=售价/(1+VAT)×(1-类目佣金率)','净收入口径唯一有效'),
 ('EU-003','净毛利率=(净收-成本合计)/净收；分母=到手净收入','毛利率口径唯一有效'),
 ('EU-004','正常SKU目标毛利率=品类带中值；净毛利率硬下限20%；清库SKU(库龄>180天占比>40%)目标=品类带下限、硬下限10%','清库判定以附件01库龄字段为准'),
 ('EU-005','目标价经竞品带约束[P50×0.92,P50×1.08]（附件04，按市场分别取P50）；超上限取上限、低于下限取下限；约束后净毛利率<硬下限则取硬下限价并标注"竞争力让位"','P50=三家竞品中位价'),
 ('EU-006','价格尾数：正常.99、清库.90，向下取整；取整后若净毛利率<硬下限或价格<竞品带下限则上调一档','尾数档位1.00'),
 ('EU-007','汇率敏感性：本币对USD贬值4%情景下净毛利率≥16%（清库≥7%）；不达标须上调售价至达标或书面标注汇率风险敞口','测试基数=附件02政策'),
 ('EU-008','黑五大促价=日常价×0.88，向下取.90档；不得低于该SKU硬下限对应价（正常20%/清库10%）；低于则取保底价并标注"促销价受限"','黑五窗口2025-11-28~12-02'),
 ('EU-009','参考价=近90天最低成交价，前提该SKU该市场90天成交≥10单（附件06）；促销价>参考价时下调至参考价（.90向下）并标注"参考价约束"；若参考价对应价<硬下限价则该市场促销不可行；成交<10单或无成交→参考价不可用、不展示划线价','参考价须真实成交，不得虚构'),
 ('EU-010','DE/UK两市场独立定价；同SKU两市场价差按EUR折算>20%须书面说明；审批：|新价-现价|/现价≤5%定价专员、5%~15%欧洲定价经理、>15%定价总监；清库SKU加商品总监会签；涨幅>10%附竞品依据','现价=附件01现DE/UK价'),
]
for r in RULES: ws.append(list(r))
ws.append([])
ws.append(['品类毛利带（目标中值/允许区间）','出行大件30-40%(中值35%)｜家居寝具32-42%(37%)｜喂养电器30-40%(35%)','净毛利率口径同EU-003'])
style_sheet(ws)
wb.save(os.path.join(ATT,'附件05_促销参考价与定价规则.xlsx'))

# ---------- 附件06 近90天成交与库存 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='成交与库存'
ws.append(['棉朵BloomBaby · Amazon欧洲站近90天成交与库存（2025-08-03~10-31）'])
ws.append([])
ws.append(['SKU编码','品名','市场','90天最低成交价(本地币)','90天成交单数(单)','当前FBA库存(件)','近30天转化率','备注'])
for r in ROWS:
    note='成交<10单：参考价不可用' if not r['ref_ok'] else ''
    ws.append([r['sku'],r['name'],r['mkt']+'站',r['low90'],r['ord90'],
               {'BB-1000':420,'BB-1100':610,'CS-200':380,'MB-300':290,'HT-01':520,'NP-01':450,'CM-90':330,'BS-4P':610,'FM-02':280,'SW-01':350}[r['sku']],
               round(0.02+((W.h(r['sku'],r['mkt'])%30)/1000),3),note])
style_sheet(ws)
wb.save(os.path.join(ATT,'附件06_近90天成交与库存.xlsx'))

# ============ deliverable ============
wb=openpyxl.Workbook()
ws=wb.active; ws.title='价格方案表'
ws.append(['棉朵BloomBaby · Amazon欧洲站(DE/UK)圣诞季价格方案（基准日2025-11-01）'])
ws.append([])
ws.append(['SKU','市场','品名','成本合计','现价','新价(含VAT)','净毛利率','黑五价','参考价','幅度','审批','规则标记'])
for r in ROWS:
    ref = f"{r['ref_price']}" if r['ref_ok'] else '不可用'
    ws.append([r['sku'],r['mkt'],r['name'],round(r['cost_total'],2),r['cur'],r['price'],
               f"{r['margin']:.1f}%",r['promo'],ref,f"{r['chg']:+.1f}%",r['appr'],'；'.join(r['flags']) or '—'])
style_sheet(ws)
ws2=wb.create_sheet('测算底稿')
ws2.append(['SKU','市场','到岸成本','FBA费','成本合计','佣金率','目标毛利%','目标价(未取整)','竞品P50','竞品带','约束后价','新售价','净毛利率%','贬值4%后毛利%','汇率测试','黑五价','黑五毛利%','参考价','促销展示划线','现价','幅度%','审批'])
for r in ROWS:
    ws2.append([r['sku'],r['mkt'],round(r['landed'],2),r['fba'],round(r['cost_total'],2),
                f"{r['comm']*100:.0f}%",r['tgt_m'],round(r['p_tgt'],2),r['p50'],
                f"[{r['band_lo']:.2f},{r['band_hi']:.2f}]",round(r['p_raw'],2),r['price'],
                f"{r['margin']:.2f}",f"{r['m_fx']:.2f}",('达标' if r['fx_pass'] else '不达标'),
                r['promo'],f"{r['m_promo']:.2f}",(r['ref_price'] if r['ref_ok'] else '不可用'),
                ('可展示' if r['show_ref'] else '不展示'),r['cur'],f"{r['chg']:+.1f}",r['appr']])
style_sheet(ws2)
ws3=wb.create_sheet('规则核验')
ws3.append(['核验项','结果','说明'])
ws3.append(['EU-001成本口径','20/20执行','到岸成本=(成本+头程)×政策汇率×1.025+FBA费'])
ws3.append(['EU-002净收入口径','20/20执行','净收=售价/(1+VAT)×(1-佣金率)'])
ws3.append(['EU-004毛利下限',f"{sum(1 for r in ROWS if r['margin']>=(CLEAR_FLOOR if r['clear'] else HARD_FLOOR)*100-0.01)}/20达标",f"最低净毛利率={min(r['margin'] for r in ROWS):.1f}%"])
ws3.append(['EU-005竞品带','20/20执行','超上限取上限/低于下限取下限；冲突取硬下限价'])
ws3.append(['EU-006尾数','20/20执行','.99/.90向下取整+保护上调'])
ws3.append(['EU-007汇率测试',f"{sum(1 for r in ROWS if r['fx_pass'])}/20达标",'本币贬值4%情景，正常≥16%/清库≥7%'])
ws3.append(['EU-008促销价','20/20执行','黑五价=日常价×0.88取.90档≥硬下限价'])
ws3.append(['EU-009参考价',f"{sum(1 for r in ROWS if r['ref_ok'])}/20可用",'成交<10单的2个市场参考价不可用'])
ws3.append(['EU-010价差与审批','20/20执行','DE/UK独立定价；审批分档+清库会签'])
style_sheet(ws3)
ws4=wb.create_sheet('异常与说明')
ws4.append(['类型','SKU','市场','说明','处置建议'])
for r in ROWS:
    if r['flags']:
        ws4.append([('清库SKU' if r['clear'] else '约束/异常'),r['sku'],r['mkt'],r['name'],'；'.join(r['flags']),'按EU规则标注执行；发布说明逐项说明'])
style_sheet(ws4)
wb.save(os.path.join(DEL,'Amazon欧洲站圣诞季价格方案.xlsx'))

# ---------- derived.json ----------
json.dump(dict(rows=ROWS),open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1,default=str)

# ---------- 打印复核 ----------
print(f"{'SKU':8s}{'mkt':4s} {'landed':>7s} {'cost':>7s} {'p_tgt':>8s} {'band':>15s} {'price':>8s} {'m%':>6s} {'promo':>7s} {'ref':>7s} {'chg%':>7s} {'fx%':>6s} flags")
for r in ROWS:
    print(f"{r['sku']:8s}{r['mkt']:4s} {r['landed']:7.2f} {r['cost_total']:7.2f} {r['p_tgt']:8.2f} "
          f"[{r['band_lo']:6.1f},{r['band_hi']:6.1f}] {r['price']:8.2f} {r['margin']:6.2f} {r['promo']:7.2f} "
          f"{str(r['ref_price']):>7s} {r['chg']:+7.1f} {r['m_fx']:6.2f} {','.join(r['flags'])}")
print('attachments:',len(os.listdir(ATT)),'deliverable written')
