#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056312069754650 · 跨境价格与汇率工作流/制定本地销售价格（B2）
场景：棉朵BloomBaby 海外运营中心，基准日 2025-11-01。
Mercado Libre 墨西哥站黑五（11-28~12-02）前，对 13 个在售 SKU 完成本地价格体系重构：
现价为 USD 锚定粗换算（未计佣金/IVA/履约），需按 RMX-001~010 规则重定 MXN 售价。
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

# ---------- xlsx 样式 ----------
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
        if vals and isinstance(vals[0],str) and vals[0] in ('SKU编码','规则编号','规则项','核验项','类型','项目'):
            for c in row:
                if c.value is not None: c.fill=HDR_FILL; c.font=HDR_FONT
    for i,col in enumerate(ws.columns,1):
        w=max((len(str(c.value)) if c.value is not None else 0) for c in col)
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width=min(max(w+2,10),46)

# ============ 任务参数（与附件02/03/05 一致） ============
USD_MXN = 17.32          # 政策汇率（附件02）
FX_BUF = 0.03            # 汇率缓冲（附件02）
IVA = 0.16               # 墨西哥VAT（附件03）
PAY_FEE = 0.012          # 支付手续费率，对不含税净额（附件03）
FULFILL = [(0.5,30.0),(1.5,48.0),(4.0,90.0),(1e9,170.0)]  # 境内履约费MXN/件按重量档(kg)
# 价格组：佣金率+目标毛利带(下限,上限,中值)；清库SKU硬下限12%，正常22%
GROUP = {
 '快消耗': dict(comm=0.16, band=(32,42), mid=37),
 '洗护':   dict(comm=0.15, band=(30,40), mid=35),
 '喂养':   dict(comm=0.15, band=(30,40), mid=35),
 '家居':   dict(comm=0.16, band=(30,40), mid=35),
 '玩具':   dict(comm=0.18, band=(26,36), mid=31),
 '配件季节':dict(comm=0.17, band=(24,34), mid=29),
}
SKU_GROUP = {
 'NB-DB01':'快消耗','NB-DB02':'快消耗','FW-80':'快消耗',
 'BS-300':'洗护','CM-50':'洗护',
 'BF-150':'喂养','SC-250':'喂养','FM-02':'喂养',
 'BS-4P':'家居','SW-01':'家居',
 'TK-100':'玩具','SW-60':'玩具',
 'BB-Rain':'配件季节',
}
HARD_FLOOR = 0.22        # 正常SKU净毛利率硬下限
CLEAR_FLOOR = 0.12       # 清库SKU净毛利率硬下限
FX_TEST = 0.05           # MXN贬值5%情景（附件02）
FX_MIN_MARGIN = 0.18     # 贬值后净毛利率下限（清库8%）
CLEAR_FX_MIN = 0.08
PROMO_RATIO = 0.85       # 黑五价=日常价×0.85（附件05 RMX-008）
PROMO_FLOOR = HARD_FLOOR # 促销价仍受硬下限约束；清库用CLEAR_FLOOR

# SKU清单（13个）：含库龄/现价/竞品价/近90天销量（场景化子集）
TASK_SKUS = ['NB-DB01','NB-DB02','FW-80','BS-300','CM-50','BF-150','SC-250','FM-02',
             'BS-4P','TK-100','SW-60','SW-01','BB-Rain']
# 库龄>180天占比（附件01/06；清库阈值>40% → SW-01/BB-Rain 命中）
AGING180 = {'SW-01':0.48,'BB-Rain':0.55}
SALES90 = {'NB-DB01':1860,'NB-DB02':1520,'FW-80':980,'BS-300':1240,'CM-50':860,
           'BF-150':720,'SC-250':540,'FM-02':310,'BS-4P':420,'TK-100':380,
           'SW-60':260,'SW-01':190,'BB-Rain':140}
STOCK = {'NB-DB01':5200,'NB-DB02':4100,'FW-80':6800,'BS-300':3900,'CM-50':2700,
         'BF-150':2400,'SC-250':1800,'FM-02':950,'BS-4P':1600,'TK-100':1400,
         'SW-60':900,'SW-01':2100,'BB-Rain':1600}
# 竞品MXN价格（3家，附件04；P50=中位）
COMP = {
 'NB-DB01':[268,285,310],'NB-DB02':[295,318,342],'FW-80':[78,88,98],
 'BS-300':[118,132,148],'CM-50':[108,124,142],'BF-150':[128,146,168],
 'SC-250':[178,196,218],'FM-02':[980,1080,1180],'BS-4P':[515,560,605],
 'TK-100':[395,430,465],'SW-60':[318,352,385],'SW-01':[338,368,398],'BB-Rain':[205,228,252],
}

def fulfill_fee(wt):
    for lim,fee in FULFILL:
        if wt<=lim: return fee
    raise ValueError

def landed_cost(sku):
    s=W.SKUS[sku]
    return (s['cost']+s['head'])*USD_MXN*(1+FX_BUF)

def net_revenue(price, comm):
    """到手净收入MXN/件 = 售价/1.16×(1-佣金-支付手续费)"""
    return price/(1+IVA)*(1-comm-PAY_FEE)

def margin_of(price, sku):
    g=GROUP[SKU_GROUP[sku]]; s=W.SKUS[sku]
    cost=landed_cost(sku)+fulfill_fee(s['wt'])
    nr=net_revenue(price,g['comm'])
    return (nr-cost)/nr, cost, nr

def price_for_margin(m, sku):
    """给定目标净毛利率m，反推含税售价（未取整）"""
    g=GROUP[SKU_GROUP[sku]]; s=W.SKUS[sku]
    cost=landed_cost(sku)+fulfill_fee(s['wt'])
    nr=cost/(1-m)
    return nr*(1+IVA)/(1-g['comm']-PAY_FEE)

def floor99(x):   # 向下取到.99档
    return math.floor(x)+0.99 if x-math.floor(x)>=0.99 else math.floor(x)-0.01+0.99
def floor_x9(x, tail):  # 向下取到指定尾数(.99/.90)
    base=math.floor(x)
    cand=base+tail
    if cand>x: cand=base-1+tail
    return round(cand,2)
def ceil_x9(x, tail):   # 向上取到指定尾数（保底价用，保证不低于x）
    base=math.floor(x)
    cand=base+tail
    if cand<x-1e-9: cand=base+1+tail
    return round(cand,2)

def compute(sku):
    s=W.SKUS[sku]; g=GROUP[SKU_GROUP[sku]]
    clear = sku in ('SW-01','BB-Rain')   # 由AGING180>0.40判定，见附件01
    aging = AGING180.get(sku,0.0)
    assert clear == (aging>0.40)
    comm=g['comm']; band=g['band']; mid=g['mid']
    cost=landed_cost(sku)+fulfill_fee(s['wt'])
    # 1) 目标价（清库取品类带下限，正常取中值）
    tgt_m = band[0] if clear else mid
    p_tgt = price_for_margin(tgt_m/100, sku)
    # 2) 竞品带 [P50*0.90, P50*1.10]
    comp=sorted(COMP[sku]); p50=comp[1]
    lo,hi=p50*0.90,p50*1.10
    hard = CLEAR_FLOOR if clear else HARD_FLOOR
    # 3) 夹逼：超上限取上限、低于下限取下限；再查硬下限
    p_raw = min(max(p_tgt,lo),hi)
    m_raw,_,_ = margin_of(p_raw,sku)
    conflict_low=False; conflict_high=False
    if m_raw < hard:
        # 约束价跌破硬下限 → 取硬下限价，标注竞争力让位
        p_raw = price_for_margin(hard, sku)
        m_raw,_,_ = margin_of(p_raw,sku)
        conflict_low=True   # 价格被毛利底线抬高，偏离竞品带下沿
    # 4) 尾数取整：清库.90，正常.99；向下取整；若毛利<硬下限或跌破竞品带下限上调一档
    tail=0.90 if clear else 0.99
    p_fin = floor_x9(p_raw, tail)
    m_fin,_,_ = margin_of(p_fin,sku)
    if m_fin < hard-1e-9 or p_fin < lo-1e-9:
        p_fin = round(p_fin+1.0,2)   # 下一尾数档（.99→下个.99 / .90→下个.90）
        m_fin,_,_ = margin_of(p_fin,sku)
    # 5) 促销价（黑五）：日常价×0.85 向下取.90；不得低于硬下限价
    p_promo = floor_x9(p_fin*PROMO_RATIO, 0.90)
    p_floor_price = ceil_x9(price_for_margin(hard, sku), 0.90)   # 保底价向上取.90档，保证≥硬下限价
    promo_limited=False
    if p_promo < p_floor_price-1e-9:
        p_promo=p_floor_price; promo_limited=True
    m_promo,_,_ = margin_of(p_promo,sku)
    # 6) FX敏感性：MXN贬值5% → 到岸成本×1.05（汇率缓冲外再承压）
    s2=W.SKUS[sku]; g2=GROUP[SKU_GROUP[sku]]
    cost_fx=(s2['cost']+s2['head'])*USD_MXN*(1+FX_BUF)*(1+FX_TEST)+fulfill_fee(s2['wt'])
    nr_fx=net_revenue(p_fin,g2['comm'])
    m_fx=(nr_fx-cost_fx)/nr_fx
    fx_min = CLEAR_FX_MIN if clear else FX_MIN_MARGIN
    fx_pass = m_fx>=fx_min
    # 7) 幅度与审批
    cur = round(s['price']*17.00)   # 现价=USD零售价×17.00粗换算（附件01口径）
    chg=(p_fin-cur)/cur*100
    appr='定价专员' if abs(chg)<=5 else ('海外定价经理' if abs(chg)<=15 else '定价总监')
    if clear: appr=appr+'（+商品总监会签）'
    if chg>10: appr=appr+'；涨幅>10%附竞品依据'
    # 8) 规则标记
    flags=[]
    if clear: flags.append('清库SKU')
    if p_fin>hi+0.5: flags.append('竞争力让位(价超竞品带上限)')
    if (not clear) and m_fin*100 < band[0]: flags.append(f"低于品类目标带({band[0]}%)")
    if promo_limited: flags.append('促销价受限')
    if not fx_pass: flags.append('汇率风险')
    return dict(sku=sku,name=s['name'],grp=SKU_GROUP[sku],clear=clear,aging=aging,
        wt=s['wt'],cost_usd=s['cost'],head_usd=s['head'],
        landed=landed_cost(sku),fulfill=fulfill_fee(s['wt']),cost_total=cost,
        comm=comm,band=band,mid=mid,tgt_m=tgt_m,p_tgt=p_tgt,
        comp=comp,p50=p50,band_lo=lo,band_hi=hi,p_raw=p_raw,
        flags=flags, conflict=flags[1] if len(flags)>1 else '',
        price=p_fin,margin=m_fin*100,m_promo=m_promo*100,
        promo=p_promo,promo_limited=promo_limited,
        m_fx=m_fx*100,fx_pass=fx_pass,fx_min=fx_min*100,
        cur=cur,chg=chg,appr=appr,sales90=SALES90[sku],stock=STOCK[sku])

ROWS=[compute(s) for s in TASK_SKUS]

# ---------- 附件01 SKU成本与现价 ----------
wb=openpyxl.Workbook()
ws=wb.active; ws.title='SKU成本与现价'
HDR=[('SKU编码','品名','类目','生命周期','采购成本USD','头程USD','到岸成本MXN(政策汇率17.32×1.03)','境内履约费MXN','成本合计MXN','现MXN售价','现价口径','近90天销量(件)','当前库存(件)','库龄>180天占比','清库判定(>40%)')]
ws.append(['棉朵BloomBaby · 墨西哥站SKU成本与现价（基准日2025-11-01）'])
ws.append(['说明：到岸成本MXN=(采购成本+头程)×17.32×1.03；现MXN售价=USD建议零售价×17.00粗换算（未计佣金/IVA/履约），为本次重构对象。'])
ws.append([])
ws.append(['SKU编码','品名','类目','生命周期','采购成本USD','头程USD','到岸成本MXN','境内履约费MXN','成本合计MXN','现MXN售价','现价口径','近90天销量(件)','当前库存(件)','库龄>180天占比','清库判定(>40%)'])
for r in ROWS:
    ws.append([r['sku'],r['name'],W.SKUS[r['sku']]['cat1']+'/'+W.SKUS[r['sku']]['cat2'],W.SKUS[r['sku']]['life'],
               r['cost_usd'],r['head_usd'],round(r['landed'],2),r['fulfill'],round(r['cost_total'],2),
               r['cur'],'USD零售价×17.00',r['sales90'],r['stock'],r['aging'],('是' if r['clear'] else '否')])
style_sheet(ws)
wb.save(os.path.join(ATT,'附件01_墨西哥站SKU成本与现价.xlsx'))

# ---------- 附件02 汇率与汇率风险政策 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='汇率与政策'
ws.append(['棉朵BloomBaby · 汇率与汇率风险政策（财务部·2025-10定稿）'])
ws.append([])
ws.append(['项目','数值/规则','说明'])
ws.append(['USD/CNY','7.10','2025-10均值（BRAND_BIBLE锚点）'])
ws.append(['EUR/CNY','7.80','2025-10均值'])
ws.append(['MXN/CNY','0.41','2025-10均值'])
ws.append(['GBP/USD','1.27','2025-10均值'])
ws.append(['政策USD/MXN','17.32','=7.10/0.41=17.3171 四舍五入至17.32；墨西哥站定价与成本换算统一使用'])
ws.append(['成本端汇率缓冲','+3%','landed_cost=(采购+头程USD)×17.32×1.03，覆盖汇率波动与换汇点差'])
ws.append(['汇率敏感性测试','MXN对USD贬值5%','定价须满足：贬值5%情景下到岸成本×1.05重算净毛利率≥18%（清库SKU≥8%）；不达标SKU须上调售价至达标或书面标注汇率风险敞口'])
ws.append(['定价汇率复评','每月1日','每月按上月均值复评政策汇率；单次调整幅度>2%须财务总监审批'])
ws.append(['对冲政策','Q4不锁汇','墨西哥站Q4销售回款以MXN结算，汇率风险通过定价缓冲+敏感性测试管理，不做金融对冲'])
style_sheet(ws)
wb.save(os.path.join(ATT,'附件02_汇率与汇率风险政策.xlsx'))

# ---------- 附件03 MercadoLibre费率与履约规则 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='平台费率与履约'
ws.append(['棉朵BloomBaby · Mercado Libre墨西哥站费率与履约规则（2025-11版）'])
ws.append([])
ws.append(['规则项','数值/公式','口径说明'])
ws.append(['售价含税','IVA 16%','墨西哥站展示价与结算价均为含IVA价；到手不含税净额=售价/1.16'])
ws.append(['类目佣金率','按价格组','快消耗16%｜洗护15%｜喂养15%｜家居16%｜玩具18%｜配件季节17%'])
ws.append(['支付手续费','1.2%','对不含税净额收取（含Mercado Pago通道费）'])
ws.append(['到手净收入公式','净收=售价/1.16×(1-佣金率-1.2%)','每件SKU到手净收入MXN'])
ws.append(['境内履约费','按重量档MXN/件','≤0.5kg:30｜0.5-1.5kg:48｜1.5-4kg:90｜>4kg:170（墨西哥海外仓拣配+尾程分摊）'])
ws.append(['净毛利率口径','(净收-到岸成本-履约费)/净收','分母为到手净收入；到岸成本含3%汇率缓冲'])
ws.append(['价格尾数','正常.99/清库.90','向下取整至最近尾数档；取整后净毛利率低于适用下限则上调一档'])
ws.append(['大促价规则','黑五价=日常价×0.85','向下取整至.90档；不得低于该SKU硬下限对应价（正常22%/清库12%）；黑五期间(11-28~12-02)执行'])
ws.append(['售后与退货准备金','净收×2%','计入成本测算外的运营准备金，定价分析不重复扣减'])
style_sheet(ws)
wb.save(os.path.join(ATT,'附件03_MercadoLibre墨西哥站费率与履约规则.xlsx'))

# ---------- 附件04 竞品价格监控 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='竞品价格监控'
ws.append(['棉朵BloomBaby · 墨西哥站竞品价格监控（2025-10-28采集，MXN含IVA）'])
ws.append([])
ws.append(['SKU编码','品名','竞品A(MXN)','竞品B(MXN)','竞品C(MXN)','P50中位价(MXN)','竞品带下限(×0.90)','竞品带上限(×1.10)','监控说明'])
for r in ROWS:
    c=sorted(r['comp']); p50=c[1]
    ws.append([r['sku'],r['name'],c[0],c[1],c[2],p50,round(p50*0.90,2),round(p50*1.10,2),
               '3家本土母婴店铺在售同规格商品'])
style_sheet(ws)
wb.save(os.path.join(ATT,'附件04_墨西哥站竞品价格监控.xlsx'))

# ---------- 附件05 定价规则与审批权限 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='定价规则'
ws.append(['棉朵BloomBaby · 墨西哥站本地定价规则与审批权限（定价委员会2025-10-30核准）'])
ws.append([])
ws.append(['规则编号','规则内容','判定口径'])
RULES=[
 ('RMX-001','到岸成本=(采购成本USD+头程USD)×政策USD/MXN17.32×(1+汇率缓冲3%)；再加境内履约费(附件03重量档)得成本合计','成本口径唯一有效'),
 ('RMX-002','售价为含IVA16%价；到手净收入=售价/1.16×(1-类目佣金率-支付手续费1.2%)','净收入口径唯一有效'),
 ('RMX-003','净毛利率=(净收-成本合计)/净收','分母=到手净收入'),
 ('RMX-004','正常SKU目标毛利率=品类带中值；净毛利率硬下限22%；清库SKU(库龄>180天占比>40%)目标=品类带下限、硬下限12%','清库判定以附件01库龄字段为准'),
 ('RMX-005','目标价经竞品带约束[P50×0.90,P50×1.10]：超上限取上限、低于下限取下限；若约束后净毛利率<硬下限，取硬下限价并标注"竞争力让位"','竞品P50=附件04三家中位价'),
 ('RMX-006','价格尾数：正常SKU取.99、清库SKU取.90，向下取整；取整后若净毛利率低于适用硬下限、或价格低于RMX-005约束后区间下限，则上调一档','尾数档位1.00 MXN'),
 ('RMX-007','汇率敏感性：MXN贬值5%情景下净毛利率≥18%(清库≥8%)；不达标须上调售价至达标或书面标注汇率风险敞口','测试基数=附件02政策'),
 ('RMX-008','黑五大促价=日常价×0.85，向下取整.90档；不得低于该SKU硬下限对应价；低于则取下限价并标注"促销价受限"','黑五窗口2025-11-28~12-02'),
 ('RMX-009','审批权限：|新价-现价|/现价≤5%定价专员、5%~15%海外定价经理、>15%定价总监；清库SKU一律加商品总监会签；涨幅>10%须附竞品依据','现价=附件01现MXN售价'),
 ('RMX-010','DE/UK等其他站点价格不受本规则约束；本规则仅适用于ML MX站','适用范围'),
]
for r in RULES: ws.append(list(r))
ws.append([])
ws.append(['品类毛利带（目标中值/允许区间）','快消耗32-42%(中值37%)｜洗护30-40%(35%)｜喂养30-40%(35%)｜家居30-40%(35%)｜玩具26-36%(31%)｜配件季节24-34%(29%)','净毛利率口径同RMX-003'])
style_sheet(ws)
wb.save(os.path.join(ATT,'附件05_本地定价规则与审批权限.xlsx'))

# ---------- 附件06 墨西哥站销售与库存概况 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='销售与库存'
ws.append(['棉朵BloomBaby · 墨西哥站销售与库存概况（近90天：2025-08-03~10-31）'])
ws.append([])
ws.append(['SKU编码','品名','近90天销量(件)','近90天GMV(MXN)','当前库存(件)','库龄>180天占比','转化率','备注'])
CONV={'NB-DB01':0.042,'NB-DB02':0.045,'FW-80':0.038,'BS-300':0.036,'CM-50':0.034,
      'BF-150':0.031,'SC-250':0.029,'FM-02':0.024,'BS-4P':0.026,'TK-100':0.027,
      'SW-60':0.025,'SW-01':0.021,'BB-Rain':0.019}
for r in ROWS:
    note='清库SKU：库龄>180天占比>40%，按RMX-004清库口径定价' if r['clear'] else ''
    ws.append([r['sku'],r['name'],r['sales90'],r['sales90']*r['cur'],r['stock'],r['aging'],CONV[r['sku']],note])
style_sheet(ws)
wb.save(os.path.join(ATT,'附件06_墨西哥站销售与库存概况.xlsx'))

# ============ deliverable ============
wb=openpyxl.Workbook()
ws=wb.active; ws.title='价格方案表'
ws.append(['棉朵BloomBaby · Mercado Libre墨西哥站本地价格方案（基准日2025-11-01，黑五前）'])
ws.append([])
ws.append(['SKU','品名','成本合计MXN','现MXN售价','新MXN售价','净毛利率','黑五价MXN','幅度','审批','规则标记'])
for r in ROWS:
    ws.append([r['sku'],r['name'],round(r['cost_total'],2),r['cur'],r['price'],
               f"{r['margin']:.1f}%",r['promo'],f"{r['chg']:+.1f}%",r['appr'],'；'.join(r['flags']) or '—'])
style_sheet(ws)
ws2=wb.create_sheet('测算底稿')
ws2.append(['SKU','到岸成本MXN','履约费MXN','成本合计','佣金率','目标毛利%','目标价(未取整)','竞品P50','竞品带','约束后价','新售价','净毛利率%','贬值5%后毛利%','汇率测试','黑五价','黑五毛利%','现价','幅度%','审批'])
for r in ROWS:
    ws2.append([r['sku'],round(r['landed'],2),r['fulfill'],round(r['cost_total'],2),
                f"{r['comm']*100:.0f}%",r['tgt_m'],round(r['p_tgt'],2),r['p50'],
                f"[{r['band_lo']:.2f},{r['band_hi']:.2f}]",round(r['p_raw'],2),r['price'],
                f"{r['margin']:.2f}",f"{r['m_fx']:.2f}",('达标' if r['fx_pass'] else '不达标'),
                r['promo'],f"{r['m_promo']:.2f}",r['cur'],f"{r['chg']:+.1f}",r['appr']])
style_sheet(ws2)
ws3=wb.create_sheet('规则核验')
ws3.append(['核验项','结果','说明'])
all_pass=all(r['fx_pass'] for r in ROWS)
ws3.append(['RMX-001成本口径','13/13执行','到岸成本=(成本+头程)×17.32×1.03+履约费'])
ws3.append(['RMX-002净收入口径','13/13执行','净收=售价/1.16×(1-佣金-1.2%)'])
ws3.append(['RMX-004毛利下限','13/13达标',f"正常SKU≥22%、清库SKU≥12%；最低净毛利率={min(r['margin'] for r in ROWS):.1f}%（{min(ROWS,key=lambda r:r['margin'])['sku']}）"])
ws3.append(['RMX-005竞品带','13/13执行','超上限取上限/低于下限取下限；冲突SKU取硬下限价并标注'])
ws3.append(['RMX-006尾数','13/13执行','正常.99/清库.90向下取整'])
ws3.append(['RMX-007汇率测试',f"{sum(1 for r in ROWS if r['fx_pass'])}/13达标",'MXN贬值5%情景'])
ws3.append(['RMX-008促销价','13/13执行','黑五价=日常价×0.85取.90档，不低于硬下限价'])
ws3.append(['RMX-009审批','13/13分档','≤5%专员/≤15%经理/>15%总监；清库加会签'])
style_sheet(ws3)
ws4=wb.create_sheet('异常与说明')
ws4.append(['类型','SKU','说明','处置建议'])
for r in ROWS:
    if r['flags']:
        ws4.append([('清库SKU' if r['clear'] else ('约束冲突' if len(r['flags'])>1 or r['flags'][0]!='清库SKU' else '')),
                    r['sku'],r['name'],'；'.join(r['flags']),
                    '按RMX规则标注执行；清库SKU商品总监会签；发布说明中逐项说明约束' ])
style_sheet(ws4)
wb.save(os.path.join(DEL,'墨西哥站本地价格方案.xlsx'))

# ---------- derived.json ----------
json.dump(dict(rows=ROWS, fx=dict(USD_MXN=USD_MXN,IVA=IVA,PAY_FEE=PAY_FEE)),
          open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1,default=str)

# ---------- 打印复核 ----------
print(f"{'SKU':9s} {'grp':6s} {'landed':>8s} {'cost':>8s} {'p_tgt':>8s} {'band':>15s} {'price':>8s} {'m%':>6s} {'promo':>7s} {'chg%':>7s} {'fx%':>6s} flag")
for r in ROWS:
    print(f"{r['sku']:9s} {r['grp']:6s} {r['landed']:8.2f} {r['cost_total']:8.2f} {r['p_tgt']:8.2f} "
          f"[{r['band_lo']:6.1f},{r['band_hi']:6.1f}] {r['price']:8.2f} {r['margin']:6.2f} {r['promo']:7.2f} "
          f"{r['chg']:+7.1f} {r['m_fx']:6.2f} {'CLR' if r['clear'] else ''}{','.join(r['flags'])}{' FX!' if not r['fx_pass'] else ''}")
print('attachments:',len(os.listdir(ATT)),'deliverable written')
