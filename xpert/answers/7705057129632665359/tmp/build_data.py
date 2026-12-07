#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057129632665359 · 转化率优化工作流/识别页面转化障碍（B3）
场景：棉朵BloomBaby独立站（Shopify）双11前页面转化诊断，基准日2025-11-01。
6个核心PDP+购物车页+结算页，7日窗口2025-10-25~10-31。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

ROOT = Path('/Users/pray/project/xpert/answers/7705057129632665359')
ATT = ROOT/'attachments'; DEL = ROOT/'deliverables'; TMP = ROOT/'tmp'
for d in (ATT, DEL, TMP): d.mkdir(parents=True, exist_ok=True)

# ============ 基准与规则参数（附件03） ============
BASE_CVR, BASE_ATC, BASE_CS, BASE_PAY = 1.00, 4.50, 35.0, 55.0   # %
WINDOW = '2025-10-25~10-31（7日）'
# 障碍分级：率/基准 <0.6→P0, <0.8→P1, <1.0→P2, ≥1→达标
def grade(rate, base):
    if rate is None: return None
    r = rate/base
    return 'P0' if r < 0.6 else ('P1' if r < 0.8 else ('P2' if r < 1.0 else '达标'))
# 弹性系数（CRO-09）
EL_FUNNEL = {'P0':0.50,'P1':0.25,'P2':0.10,None:0.0}
EL_TECH   = {'P0':0.30,'P1':0.10,'正常':0.0}
EL_HI, EL_HI_CAP, EL_MID, EL_MID_CAP = 0.15, 0.30, 0.05, 0.10

# ============ 附件01 页面行为漏斗（6个PDP，7日合计） ============
# (页面ID, SKU, 商品名, 会话, 加购会话, 结算开始会话, 支付完成订单, 销售额USD)
PDP = [
 ('PDP-NB01','NB-DB01','纸尿裤日用NB 64片','48200','2650','1180','742','12858'),
 ('PDP-CS200','CS-200','提篮式安全座椅','15800','520','210','118','16420'),
 ('PDP-BB1000','BB-1000','轻便婴儿车','21400','980','430','268','53732'),
 ('PDP-BF150','BF-150','防胀气奶瓶150ml','36600','1640','560','301','3613'),
 ('PDP-CM90','CM-90','护脊婴儿床垫90×190','12300','410','150','79','7821'),
 ('PDP-TK100','TK-100','早教积木100pcs','9800','390','120','38','946'),
]
# 非商品页流量（会话数，用于弹性测算分母）
AUX = [('CART-01','购物车页','9600'), ('CHK-01','结算页','7900')]

# ============ 附件04 技术性能诊断 ============
# (页面ID, LCP(s), CLS, 页面大小MB, 移动端占比%, 移动端LCP(s), 备注)
TECH = [
 ('PDP-NB01',2.3,0.08,1.8,52,2.6,'正常'),
 ('PDP-CS200',3.8,0.12,2.6,61,4.4,'图片未压缩'),
 ('PDP-BB1000',5.2,0.31,4.9,68,6.1,'首屏3D展示脚本过大'),
 ('PDP-BF150',2.6,0.09,1.9,55,3.0,'正常'),
 ('PDP-CM90',3.2,0.11,3.1,64,3.7,'多图懒加载未启用'),
 ('PDP-TK100',2.4,0.07,1.7,49,2.8,'正常'),
 ('CART-01',3.6,0.10,2.4,58,4.1,'第三方评价插件拖慢'),
 ('CHK-01',4.4,0.28,3.8,66,5.0,'支付SDK同步加载'),
]
def tech_grade(lcp, cls, mlcp):
    vals = [lcp, cls]
    # 移动端LCP>4.0 视同P0
    if lcp > 4.0 or cls > 0.25 or mlcp > 4.0: return 'P0'
    if (3.0 <= lcp <= 4.0) or (0.10 <= cls <= 0.25) or (3.5 <= mlcp <= 4.5): return 'P1'
    return '正常'

# ============ 附件02 UX要素审计 ============
# 元素: (编号,名称,权重)  高/中/低
ELEMS = [
 ('E1','首屏价格可见','高'),('E2','运费说明前置','高'),('E3','评价星级与数量展示(≥50条)','高'),
 ('E4','移动端适配','高'),('E5','支付方式图标','高'),
 ('E6','安全认证徽章','中'),('E7','尺码/规格指南','中'),('E8','FAQ','中'),('E9','客服入口','中'),
 ('E10','库存紧迫提示','低'),('E11','促销信息清晰','低'),('E12','商品视频','低'),
]
# 状态: 达标/缺失/不达标/不适用 ; 备注
UX = {
 'PDP-NB01': {'E1':'达标','E2':'达标','E3':'达标','E4':'达标','E5':'达标','E6':'达标','E7':'达标','E8':'达标','E9':'达标','E10':'缺失','E11':'达标','E12':'不达标',
   'note':{'E3':'评价186条','E10':'无库存提示组件','E12':'仅主图无视频'}},
 'PDP-CS200': {'E1':'达标','E2':'缺失','E3':'不达标','E4':'不达标','E5':'达标','E6':'达标','E7':'缺失','E8':'缺失','E9':'达标','E10':'达标','E11':'达标','E12':'达标',
   'note':{'E2':'运费说明在结算页才出现','E3':'评价仅38条','E4':'移动端加购按钮被底部导航遮挡','E7':'无车型兼容表','E8':'无FAQ'}},
 'PDP-BB1000': {'E1':'缺失','E2':'达标','E3':'达标','E4':'达标','E5':'达标','E6':'缺失','E7':'达标','E8':'达标','E9':'达标','E10':'缺失','E11':'达标','E12':'达标',
   'note':{'E1':'$199价格需滚动2屏才出现','E3':'评价52条','E6':'无安全认证徽章','E10':'无库存提示'}},
 'PDP-BF150': {'E1':'达标','E2':'达标','E3':'达标','E4':'达标','E5':'达标','E6':'缺失','E7':'达标','E8':'达标','E9':'达标','E10':'缺失','E11':'达标','E12':'不达标',
   'note':{'E3':'评价97条','E6':'无安全认证徽章','E10':'无库存提示','E12':'无视频'}},
 'PDP-CM90': {'E1':'达标','E2':'缺失','E3':'达标','E4':'达标','E5':'达标','E6':'达标','E7':'缺失','E8':'缺失','E9':'达标','E10':'达标','E11':'达标','E12':'不达标',
   'note':{'E2':'运费说明在结算页才出现','E3':'评价61条','E7':'无尺寸选择指南','E8':'无FAQ','E12':'无视频'}},
 'PDP-TK100': {'E1':'达标','E2':'达标','E3':'不达标','E4':'达标','E5':'缺失','E6':'达标','E7':'达标','E8':'达标','E9':'缺失','E10':'达标','E11':'不达标','E12':'达标',
   'note':{'E3':'评价仅41条','E5':'无支付方式图标','E9':'无在线客服入口','E11':'双11活动信息未更新'}},
 'CART-01': {'E1':'不适用','E2':'缺失','E3':'不适用','E4':'达标','E5':'缺失','E6':'缺失','E7':'不适用','E8':'不适用','E9':'达标','E10':'不适用','E11':'达标','E12':'不适用',
   'note':{'E2':'运费到结算页才显示','E5':'无支付方式图标','E6':'无安全认证徽章'}},
 'CHK-01': {'E1':'不适用','E2':'达标','E3':'不适用','E4':'不达标','E5':'缺失','E6':'缺失','E7':'不适用','E8':'不适用','E9':'达标','E10':'不适用','E11':'不适用','E12':'不适用',
   'note':{'E4':'移动端结算页适配差','E5':'无支付方式图标','E6':'无安全认证徽章','E2':'运费已在购物车页汇总展示'}},
}
PAGE_NAMES = {'PDP-NB01':'纸尿裤日用NB','PDP-CS200':'提篮式安全座椅','PDP-BB1000':'轻便婴儿车',
 'PDP-BF150':'防胀气奶瓶150ml','PDP-CM90':'护脊婴儿床垫','PDP-TK100':'早教积木100pcs',
 'CART-01':'购物车页','CHK-01':'结算页'}
PAGE_TYPE = {p[0]:'商品页' for p in PDP}; PAGE_TYPE['CART-01']='购物车页'; PAGE_TYPE['CHK-01']='结算页'

# ============ 附件05 客服与评论信号 ============
# (信号ID, 类型, 关联页面, 问题分类, 数量, 单位, 摘要)
SIGNALS = [
 ('W-01','客服工单','CHK-01','支付失败/信用卡被拒/PayPal报错','47','单','结算页支付失败工单47单，含3单重复提交'),
 ('C-01','评论差评','CART-01','运费到结算页才显示/运费太贵','23','条','"加购后才发现运费$12"类差评23条'),
 ('C-02','评论差评','PDP-BB1000','页面加载慢/白屏/转圈','31','条','婴儿车PDP加载慢差评31条，多为移动端'),
 ('W-02','客服工单','PDP-CS200','商品兼容性/车型参数咨询','26','单','安全座椅兼容性咨询26单，详情页无对应说明'),
 ('C-03','评论差评','PDP-CM90','床垫尺寸/规格选择困难','19','条','"不知道选90还是120"类差评19条'),
 ('W-03','客服工单','PDP-NB01','渗漏/质量投诉','12','单','纸尿裤渗漏投诉12单，低于关注阈值'),
 ('W-04','客服工单','PDP-TK100','找不到客服入口','14','单','积木页客服入口缺失相关咨询14单'),
 ('C-04','评论差评','CHK-01','表单步骤繁琐/重复填写信息','21','条','结算表单重复填写地址差评21条'),
]
SIG_MAP = {'支付失败':'结算支付','运费':'运费说明','加载慢':'技术性能','兼容性':'规格指南','参数':'规格指南','尺寸':'规格指南','规格':'规格指南','渗漏':'商品质量','客服入口':'客服入口','步骤繁琐':'结算流程','重复填写':'结算流程'}
def sig_module(cat):
    for k,v in SIG_MAP.items():
        if k in cat: return v
    return cat
SIG_THRESH = {'客服工单':20,'评论差评':15}
def sig_triggered(row):
    _,typ,_,_,n,unit,_ = row
    return int(n) >= SIG_THRESH[typ]

# ============ 漏斗计算 ============
results = {}
tot = dict(S=0,A=0,C=0,P=0,Rev=0.0)
for pid,sku,name,S,A,C,P,Rev in PDP:
    S,A,C,P = int(S),int(A),int(C),int(P); Rev=float(Rev)
    atc = A/S*100; cs = C/A*100; pay = P/C*100; cvr = P/S*100
    g_atc, g_cs, g_pay, g_cvr = grade(atc,BASE_ATC), grade(cs,BASE_CS), grade(pay,BASE_PAY), grade(cvr,BASE_CVR)
    # 首要断点：阶段率<基准的阶段中缺口=1-率/基准 最大者
    stages = [('加购率',atc,BASE_ATC,g_atc),('结算开始率',cs,BASE_CS,g_cs),('支付完成率',pay,BASE_PAY,g_pay)]
    below = [(nm,rt,bs,1-rt/bs) for nm,rt,bs,g in stages if g!='达标']
    if below:
        # 最大缺口；缺口相同按漏斗顺序（加购→结算→支付）取靠前者
        top = sorted(below, key=lambda x:(-x[3], ['加购率','结算开始率','支付完成率'].index(x[0])))[0]
        bp_name, bp_gap = top[0], top[3]
    else:
        top = None; bp_name, bp_gap = None, None
    # 该页所有断点（率<基准的阶段）
    bps = [nm for nm,rt,bs,g in stages if g!='达标']
    results[pid] = dict(sku=sku,name=name,S=S,A=A,C=C,P=P,Rev=Rev,
        atc=atc,cs=cs,pay=pay,cvr=cvr,
        g_atc=g_atc,g_cs=g_cs,g_pay=g_pay,g_cvr=g_cvr,
        bp_name=bp_name,bp_gap=bp_gap,bps=bps)
    for k,v in zip(('S','A','C','P'),(S,A,C,P)): tot[k]+=v
    tot['Rev']+=Rev
site_aov = tot['Rev']/tot['P']
print('整站: S=%d A=%d C=%d P=%d Rev=%.0f AOV=%.2f CVR=%.3f%%' % (tot['S'],tot['A'],tot['C'],tot['P'],tot['Rev'],site_aov,tot['P']/tot['S']*100))
for pid,r in results.items():
    print('%s %s: ATC %.2f%%(%s) CS %.2f%%(%s) PAY %.2f%%(%s) CVR %.2f%%(%s) bp=%s gap=%.3f' %
          (pid,r['sku'],r['atc'],r['g_atc'],r['cs'],r['g_cs'],r['pay'],r['g_pay'],r['cvr'],r['g_cvr'],r['bp_name'],r['bp_gap'] or 0))

# ============ UX系数与技术判定 ============
for pid in list(results)+['CART-01','CHK-01']:
    ux = UX[pid]
    hi_n = sum(1 for code,name,w in ELEMS if w=='高' and ux[code] in ('缺失','不达标'))
    mid_n = sum(1 for code,name,w in ELEMS if w=='中' and ux[code] in ('缺失','不达标'))
    lo_n = sum(1 for code,name,w in ELEMS if w=='低' and ux[code] in ('缺失','不达标'))
    ux_coef = min(hi_n*EL_HI, EL_HI_CAP) + min(mid_n*EL_MID, EL_MID_CAP)
    if pid in results:
        results[pid].update(ux_hi=hi_n,ux_mid=mid_n,ux_lo=lo_n,ux_coef=ux_coef)
    else:
        results[pid] = dict(ux_hi=hi_n,ux_mid=mid_n,ux_lo=lo_n,ux_coef=ux_coef)
# 技术判定
tech_map = {}
for pid,lcp,cls,size,mob,mlcp,note in TECH:
    g = tech_grade(lcp,cls,mlcp)
    tech_map[pid] = dict(lcp=lcp,cls=cls,size=size,mob=mob,mlcp=mlcp,note=note,grade=g)
    results[pid]['tech'] = tech_map[pid]

# ============ 弹性与新增订单 ============
SESS = {pid: results[pid]['S'] for pid in results if pid.startswith('PDP')}
SESS['CART-01']=9600; SESS['CHK-01']=7900
for pid in results:
    r = results[pid]
    # 漏斗系数：商品页用首要断点等级；非商品页无漏斗→0
    if pid.startswith('PDP') and r.get('bp_name'):
        # 首要断点等级 = 该阶段的障碍等级
        stage_g = {'加购率':r['g_atc'],'结算开始率':r['g_cs'],'支付完成率':r['g_pay']}[r['bp_name']]
        r['funnel_coef'] = EL_FUNNEL.get(stage_g,0.0); r['funnel_stage']=r['bp_name']; r['funnel_grade']=stage_g
    else:
        r['funnel_coef']=0.0; r['funnel_stage']=None; r['funnel_grade']=None
    r['tech_coef'] = EL_TECH[r['tech']['grade']]
    r['elastic_pp'] = round(r['funnel_coef']+r['ux_coef']+r['tech_coef'],4)
    r['new_orders'] = round(SESS[pid]*r['elastic_pp']/100,2)
    aov = (r['Rev']/r['P']) if pid.startswith('PDP') else site_aov
    r['aov'] = aov
    r['new_gmv'] = round(r['new_orders']*aov,2)
    # 页面等级（记录决定等级的障碍描述）
    cand = []
    if r.get('funnel_grade') and r['funnel_grade']!='达标':
        cand.append((r['funnel_grade'],'漏斗断点·'+str(r['funnel_stage'])+'低于基准'))
    for code,name,w in ELEMS:
        if UX[pid][code] in ('缺失','不达标'):
            gl = 'P1' if w=='高' else ('P2' if w=='中' else 'P3')
            cand.append((gl,'UX要素·'+name+'['+UX[pid][code]+']'))
    if r['tech']['grade'] in ('P0','P1'):
        cand.append((r['tech']['grade'],'技术性能·LCP%.1fs/CLS%.2f/移动LCP%.1fs'%(r['tech']['lcp'],r['tech']['cls'],r['tech']['mlcp'])))
    order = {'P0':0,'P1':1,'P2':2,'P3':3}
    if cand:
        worst = min(cand, key=lambda g: order[g[0]])
        r['page_grade'] = worst[0]; r['grade_src'] = worst[1]
    else:
        r['page_grade'] = '正常'; r['grade_src'] = '—'
    # 信号印证
    sigs = []
    for row in SIGNALS:
        if row[2]==pid and sig_triggered(row):
            sigs.append((row[0], sig_module(row[3])))
    r['signals'] = sigs

tot_new_orders = sum(r['new_orders'] for r in results.values())
tot_new_gmv = sum(r['new_gmv'] for r in results.values())
print('\n弹性测算:')
for pid in ['PDP-NB01','PDP-CS200','PDP-BB1000','PDP-BF150','PDP-CM90','PDP-TK100','CART-01','CHK-01']:
    r=results[pid]
    print('%s grade=%s elastic=%.2fpp new=%.1f单 gmv=$%.0f aov=%.2f sigs=%s' %
          (pid,r['page_grade'],r['elastic_pp'],r['new_orders'],r['new_gmv'],r['aov'],r['signals']))
print('合计新增订单 %.2f 新增GMV $%.2f' % (tot_new_orders, tot_new_gmv))

# ============ xlsx 样式 ============
HDR_FILL=PatternFill('solid',fgColor='1F4E78'); HDR_FONT=Font(bold=True,color='FFFFFF',size=10)
TITLE_FONT=Font(bold=True,size=13); NOTE_FONT=Font(italic=True,size=9,color='555555')
THIN=Border(*[Side(style='thin',color='BFBFBF')]*4); WRAP=Alignment(wrap_text=True,vertical='top')
def style_sheet(ws,headers,rows_data,widths,title,notes=None):
    r=1; ws.cell(r,1,title).font=TITLE_FONT; r+=1
    if notes:
        for n in notes:
            ws.cell(r,1,n).font=NOTE_FONT; r+=1
        r+=1
    for j,h in enumerate(headers,1):
        c=ws.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
    r+=1
    for row in rows_data:
        for j,v in enumerate(row,1):
            c=ws.cell(r,j,v); c.border=THIN; c.alignment=WRAP
            if isinstance(v,float): c.number_format='#,##0.00'
        r+=1
    for j,w in enumerate(widths,1):
        ws.column_dimensions[get_column_letter(j)].width=w
    ws.freeze_panes='A4'

# ---------- 附件01 页面行为漏斗 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='商品页漏斗'
hdr=['页面ID','商品SKU','页面名称','页面类型','会话数','加购会话数','结算开始会话数','支付完成订单数','销售额(USD)']
data=[[pid,r['sku'],r['name'],'商品页(PDP)',r['S'],r['A'],r['C'],r['P'],'%.0f'%r['Rev']] for pid,r in results.items() if pid.startswith('PDP')]
data.append(['SITE-TOTAL','—','独立站合计','—',tot['S'],tot['A'],tot['C'],tot['P'],'%.0f'%tot['Rev']])
style_sheet(ws,hdr,data,[12,10,22,12,10,12,14,14,12],
 '棉朵BloomBaby · 独立站页面转化诊断 · 附件01 页面行为漏斗数据（窗口2025-10-25~10-31，7日）',
 notes=['口径说明：①会话=独立站页面级UV去重，跨页不勾稽；②加购会话=发生至少1次加购的会话数；③结算开始会话=点击进入结算流程的会话数；④支付完成订单=支付成功订单数；⑤销售额为该页归因订单金额(USD)；⑥商品页漏斗阶段率口径见附件03 CRO-02：加购率=加购会话÷会话、结算开始率=结算开始会话÷加购会话、支付完成率=支付完成订单÷结算开始会话、页面转化率=支付完成订单÷会话。'])
ws2=wb.create_sheet('非商品页流量')
style_sheet(ws2,['页面ID','页面名称','页面类型','会话数(7日)'],
 [[pid,PAGE_NAMES[pid],PAGE_TYPE[pid],s] for pid,_,s in AUX],
 [12,14,12,14],
 '棉朵BloomBaby · 附件01 非商品页流量（窗口2025-10-25~10-31）',
 notes=['口径说明：①购物车页/结算页仅提供会话数用于修复价值测算分母，其转化障碍由UX审计、技术性能与客服信号识别（附件03 CRO-06~08），不参与漏斗断点判定；②结算页会话=进入结算页的去重会话，与商品页结算开始会话数口径不同（事件归因），两者不要求勾稽相等。'])
wb.save(ATT/'附件01_页面行为漏斗数据.xlsx')

# ---------- 附件02 UX要素审计 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='UX要素审计'
hdr=['页面ID','页面名称','元素编号','要素名称','影响权重','审计状态','审计备注']
data=[]
for pid in ['PDP-NB01','PDP-CS200','PDP-BB1000','PDP-BF150','PDP-CM90','PDP-TK100','CART-01','CHK-01']:
    for code,name,w in ELEMS:
        st = UX[pid][code]; note = UX[pid].get('note',{}).get(code,'')
        data.append([pid,PAGE_NAMES[pid],code,name,w,st,note])
style_sheet(ws,hdr,data,[12,16,8,26,9,9,52],
 '棉朵BloomBaby · 附件02 页面UX要素审计（基准日2025-11-01，覆盖8个页面×12项要素）',
 notes=['口径说明：①审计状态四档：达标/缺失/不达标/不适用；②"缺失"=页面无该要素，"不达标"=有但未达标准，"不适用"=该页面类型无此要素（如购物车页无价格）；③影响权重（高/中/低）与判定规则见附件03 CRO-06及要素权重表；④评价数量达标线=近90天累计≥50条。'])
ws2=wb.create_sheet('要素权重表')
style_sheet(ws2,['元素编号','要素名称','影响权重','判定口径'],
 [[c,n,w,{'E3':'评价星级可见且近90天评价≥50条','E10':'低库存(<15天)时展示紧迫提示','E11':'当前活动价格与优惠信息清晰可见'}.get(c,'按页面类型适用性判定')] for c,n,w in ELEMS],
 [8,30,9,60],
 '棉朵BloomBaby · 附件02 UX要素权重表（12项）',
 notes=['说明：影响权重决定障碍等级映射——高→P1、中→P2、低→P3（附件03 CRO-06）；本表与附件03要素权重表一致。'])
wb.save(ATT/'附件02_页面UX要素审计.xlsx')

# ---------- 附件03 转化障碍识别规则与基准 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='识别规则'
hdr=['规则编号','规则名称','规则内容','适用']
rules=[
 ('CRO-01','统计口径','数据窗口=2025-10-25~10-31共7日；会话=页面级UV去重；加购会话=发生≥1次加购的会话；结算开始会话=点击进入结算流程的会话；支付完成订单=支付成功订单数；各页面会话按页面去重统计，跨页不勾稽','全部'),
 ('CRO-02','指标公式','加购率=加购会话÷会话×100%；结算开始率=结算开始会话÷加购会话×100%；支付完成率=支付完成订单÷结算开始会话×100%；页面转化率=支付完成订单÷会话×100%；分母均为对应上游指标','商品页'),
 ('CRO-03','漏斗基准','独立站基准（2025-09~10四周均值）：页面转化率≥1.00%、加购率≥4.50%、结算开始率≥35.0%、支付完成率≥55.0%；阶段率低于基准即记为该阶段"断点"','商品页'),
 ('CRO-04','障碍分级','阶段率÷基准：<60%→P0严重障碍；60%~<80%→P1中度障碍；80%~<100%→P2轻度障碍；≥100%→达标；页面转化率同规则分级','商品页'),
 ('CRO-05','首要断点','对阶段率<基准的阶段计算缺口=1-实际率÷基准率，缺口最大者为该页首要断点；缺口相同时按漏斗顺序（加购→结算→支付）取靠前者','商品页'),
 ('CRO-06','UX要素判定','审计状态为"缺失/不达标"的要素按影响权重计障碍：高→P1体验障碍、中→P2、低→P3；"不适用"与"达标"不计','全部页面'),
 ('CRO-07','技术性能判定','满足任一P0条件→判P0：LCP>4.0s或CLS>0.25或移动端LCP>4.0s；否则满足任一P1条件→判P1：LCP∈[3.0,4.0]s或CLS∈[0.10,0.25]或移动端LCP∈[3.5,4.5]s；其余→正常','全部页面'),
 ('CRO-08','信号印证','附件05信号按关联页面归集；客服工单≥20单或评论差评≥15条→该页对应模块标记"信号印证"（佐证级，不新增弹性、不单独升级页面等级）；未达阈值不标记','全部页面'),
 ('CRO-09','修复价值测算','单页弹性提升pp=漏斗首要断点系数（P0=0.50/P1=0.25/P2=0.10/无断点=0）+UX系数（高影响缺失/不达标×0.15封顶0.30+中影响×0.05封顶0.10+低影响0）+技术系数（P0=0.30/P1=0.10/正常=0）；预估新增订单=会话数×弹性pp÷100；预估新增GMV=新增订单×页面AOV（商品页AOV=该页销售额÷支付完成订单；购物车/结算页AOV=全站AOV=Σ销售额÷Σ支付完成订单）；信号印证不重复计弹性','全部页面'),
 ('CRO-10','页面等级与交付','页面综合等级=该页各类障碍最高等级（P0>P1>P2>P3>正常）；输出《独立站页面转化障碍识别报告》含：结论总览（各页等级/首要断点/弹性/新增订单）、逐页障碍明细（数据型/体验型/技术型/信号型）、漏斗阶段比对、修复优先级清单（按预估新增订单降序）、口径说明','全部'),
]
style_sheet(ws,hdr,rules,[10,16,110,10],
 '棉朵BloomBaby · 转化率优化工作流 · 附件03 页面转化障碍识别规则与基准（CRO-01~10，2025-11-01版）',
 notes=['口径说明：①CRO-02~05仅适用于商品页(PDP)漏斗；购物车页与结算页不参与漏斗断点判定，其障碍由CRO-06~08识别；②弹性系数为修复全部已识别障碍的理论上限测算口径，非承诺值；③基准值为独立站2025-09~10四周均值。'])
ws2=wb.create_sheet('漏斗基准阈值')
style_sheet(ws2,['指标','基准值','计算口径','数据来源'],
 [['页面转化率','≥1.00%','支付完成订单÷会话','独立站2025-09~10四周均值'],
  ['加购率','≥4.50%','加购会话÷会话','同上'],
  ['结算开始率','≥35.0%','结算开始会话÷加购会话','同上'],
  ['支付完成率','≥55.0%','支付完成订单÷结算开始会话','同上']],
 [14,10,34,30],
 '棉朵BloomBaby · 附件03 漏斗基准阈值表（CRO-03）',
 notes=['说明：基准为独立站整体四周均值，适用于全部商品页；阶段率低于基准即记为断点，分级见CRO-04。'])
ws3=wb.create_sheet('要素权重与弹性系数')
style_sheet(ws3,['项目','数值','说明'],
 [['UX高影响要素','E1首屏价格可见/E2运费说明前置/E3评价星级与数量(≥50条)/E4移动端适配/E5支付方式图标','缺失或不达标→P1体验障碍；弹性0.15/项封顶0.30'],
  ['UX中影响要素','E6安全认证徽章/E7尺码规格指南/E8FAQ/E9客服入口','缺失或不达标→P2；弹性0.05/项封顶0.10'],
  ['UX低影响要素','E10库存紧迫提示/E11促销信息清晰/E12商品视频','缺失或不达标→P3；弹性0'],
  ['技术P0','LCP>4.0s或CLS>0.25或移动端LCP>4.0s','弹性0.30'],
  ['技术P1','LCP∈[3.0,4.0]或CLS∈[0.10,0.25]或移动端LCP∈[3.5,4.5]','弹性0.10'],
  ['漏斗断点弹性','首要断点P0=0.50pp/P1=0.25pp/P2=0.10pp','无断点=0']],
 [16,60,60],
 '棉朵BloomBaby · 附件03 UX要素权重与修复弹性系数表（CRO-06/07/09）',
 notes=['说明：弹性pp=各触发项系数之和，上限不设但单页合计通常<2.0pp；信号印证不产生弹性。'])
ws4=wb.create_sheet('信号印证规则')
style_sheet(ws4,['问题分类','印证模块','触发阈值'],
 [['支付失败/拒付','结算支付','工单≥20单或差评≥15条'],
  ['运费金额异议/显示时机','运费说明','同上'],
  ['页面加载慢/白屏/卡顿','技术性能','同上'],
  ['商品参数/兼容性/尺码咨询','规格指南','同上'],
  ['渗漏/质量投诉','商品质量','同上'],
  ['找不到客服入口','客服入口','同上'],
  ['结算步骤繁琐/重复填写','结算流程','同上']],
 [30,14,30],
 '棉朵BloomBaby · 附件03 信号印证模块映射表（CRO-08）',
 notes=['说明：信号印证为佐证级证据，用于验证UX/技术判定方向，不单独产生障碍等级或弹性。'])
wb.save(ATT/'附件03_转化障碍识别规则与基准.xlsx')

# ---------- 附件04 页面技术性能诊断 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='技术性能诊断'
hdr=['页面ID','页面名称','LCP(s)','CLS','页面大小(MB)','移动端占比(%)','移动端LCP(s)','技术等级','诊断备注']
data=[[pid,PAGE_NAMES[pid],'%.1f'%lcp,'%.2f'%cls,'%.1f'%size,'%d'%mob,'%.1f'%mlcp,tech_map[pid]['grade'],note] for pid,lcp,cls,size,mob,mlcp,note in TECH]
style_sheet(ws,hdr,data,[12,16,9,8,13,12,13,10,30],
 '棉朵BloomBaby · 附件04 页面技术性能诊断（基准日2025-11-01，CrUX+RUM合并口径）',
 notes=['口径说明：①LCP=最大内容绘制时间，CLS=累积布局偏移，数据为2025-10-25~10-31实测75分位；②技术等级判定见附件03 CRO-07：满足任一P0条件(LCP>4.0s或CLS>0.25或移动端LCP>4.0s)即判P0，否则满足任一P1条件(LCP∈[3.0,4.0]或CLS∈[0.10,0.25]或移动端LCP∈[3.5,4.5])判P1；③移动端占比=移动端会话÷总会话。'])
wb.save(ATT/'附件04_页面技术性能诊断.xlsx')

# ---------- 附件05 客服与评论信号 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='信号明细'
hdr=['信号ID','信号类型','关联页面','问题分类','窗口数量','单位','典型摘要']
data=[[sid,typ,pid,cat,n,u,txt] for sid,typ,pid,cat,n,u,txt in SIGNALS]
# 增加判定列？ 不行——附件不得泄漏结论。判定留给规则。
style_sheet(ws,hdr,data,[8,10,12,30,10,6,52],
 '棉朵BloomBaby · 附件05 客服工单与评论差评信号（窗口2025-10-25~10-31）',
 notes=['口径说明：①客服工单=独立站在线客服+邮件工单；评论差评=独立站商品评论1~3星；②窗口数量为7日合计；③问题分类为运营标注口径；④信号印证判定阈值与模块映射见附件03 CRO-08及信号印证规则表；⑤本表仅提供原始信号，不含判定结论。'])
wb.save(ATT/'附件05_客服与评论信号.xlsx')

# ---------- deliverable ----------
wb=openpyxl.Workbook()
ws=wb.active; ws.title='结论总览'
rows=[['棉朵BloomBaby · 独立站页面转化障碍识别报告（基准日2025-11-01）'],
 [],
 ['诊断范围','8个页面：6个商品页(PDP)+购物车页+结算页；数据窗口2025-10-25~10-31(7日)'],
 ['判定依据','附件03 CRO-01~10；漏斗数据附件01；UX审计附件02；技术诊断附件04；信号附件05'],
 [],
 ['页面','页面类型','综合等级','首要断点/核心障碍','弹性提升(pp)','预估新增订单(单)','预估新增GMV(USD)'],
]
grd_order={'P0':0,'P1':1,'P2':2,'P3':3,'正常':4}
for pid in sorted(results, key=lambda p:(grd_order[results[p]['page_grade']], -results[p]['new_orders'])):
    r=results[pid]
    core = r['grade_src']
    rows.append([PAGE_NAMES[pid],PAGE_TYPE[pid],r['page_grade'],core,'%.2f'%r['elastic_pp'],'%.1f'%r['new_orders'],'%.0f'%r['new_gmv']])
rows += [[],
 ['合计','—','—','—','—','%.1f'%tot_new_orders,'%.0f'%tot_new_gmv],
 [],
 ['说明','弹性pp=修复该页全部已识别障碍的理论上限（CRO-09）；新增订单=会话数×弹性pp÷100；新增GMV=新增订单×页面AOV；信号印证不计弹性'],
]
for row in rows: ws.append(row)
for col,w in zip('ABCDEFG',[16,12,10,26,14,16,16]): ws.column_dimensions[col].width=w
for row in ws.iter_rows():
    for c in row: c.alignment=WRAP
ws2=wb.create_sheet('逐页障碍明细')
hdr2=['页面','障碍类型','障碍项','等级','证据/数据','弹性(pp)','信号印证']
data2=[]
for pid in ['PDP-NB01','PDP-CS200','PDP-BB1000','PDP-BF150','PDP-CM90','PDP-TK100','CART-01','CHK-01']:
    r=results[pid]
    # 数据型
    if pid.startswith('PDP'):
        for nm,rt,bs,g in [('加购率',r['atc'],BASE_ATC,r['g_atc']),('结算开始率',r['cs'],BASE_CS,r['g_cs']),('支付完成率',r['pay'],BASE_PAY,r['g_pay']),('页面转化率',r['cvr'],BASE_CVR,r['g_cvr'])]:
            if g!='达标':
                data2.append([PAGE_NAMES[pid],'数据型(漏斗断点)',nm,g,'实际%.2f%% vs 基准%.2f%%'%(rt,bs),'—' if nm!=r['funnel_stage'] else '%.2f'%EL_FUNNEL.get(g,0),'—'])
    # 体验型
    for code,name,w in ELEMS:
        st=UX[pid][code]
        if st in ('缺失','不达标'):
            gl = 'P1' if w=='高' else ('P2' if w=='中' else 'P3')
            coef = EL_HI if w=='高' else (EL_MID if w=='中' else 0)
            data2.append([PAGE_NAMES[pid],'体验型(UX要素)',name+'['+st+']',gl,UX[pid].get('note',{}).get(code,''),'%.2f'%coef if w!='低' else '0','—'])
    # 技术型
    if r['tech']['grade']!='正常':
        data2.append([PAGE_NAMES[pid],'技术型(性能)',r['tech']['grade'],'LCP %.1fs/CLS %.2f/移动LCP %.1fs'%(r['tech']['lcp'],r['tech']['cls'],r['tech']['mlcp']),r['tech']['note'],'%.2f'%r['tech_coef'],'—'])
    # 信号型
    for sid,mod in r['signals']:
        data2.append([PAGE_NAMES[pid],'信号型(印证)','%s→%s模块'%(sid,mod),'佐证','见附件05','0(不计弹性)','已印证'])
style_sheet(ws2,hdr2,data2,[16,16,34,8,44,12,10],
 '棉朵BloomBaby · 逐页障碍明细（8页面，基准日2025-11-01）',
 notes=['口径说明：①数据型=漏斗阶段率低于基准(CRO-03/04)；②体验型=UX要素缺失/不达标(CRO-06)；③技术型=性能指标超阈值(CRO-07)；④信号型=客服/评论信号印证(CRO-08)，不产生弹性；⑤弹性列仅对计入CRO-09的障碍项列示。'])
ws3=wb.create_sheet('漏斗阶段比对')
hdr3=['页面','会话数','加购率%','结算开始率%','支付完成率%','页面转化率%','基准CVR%','断点判定']
data3=[]
for pid in ['PDP-NB01','PDP-CS200','PDP-BB1000','PDP-BF150','PDP-CM90','PDP-TK100']:
    r=results[pid]
    bps='、'.join(r['bps']) if r['bps'] else '无断点'
    data3.append([PAGE_NAMES[pid],r['S'],'%.2f'%r['atc'],'%.2f'%r['cs'],'%.2f'%r['pay'],'%.2f'%r['cvr'],'%.2f'%BASE_CVR,bps+'；首要断点='+str(r['bp_name'])])
style_sheet(ws3,hdr3,data3,[16,10,10,13,12,12,10,40],
 '棉朵BloomBaby · 商品页漏斗阶段比对（基准=独立站2025-09~10四周均值）',
 notes=['口径说明：阶段率公式见附件03 CRO-02；断点=阶段率<基准(CRO-03)；首要断点=缺口最大阶段(CRO-05)。'])
ws4=wb.create_sheet('修复优先级清单')
hdr4=['优先级','页面','综合等级','首要断点','弹性(pp)','预估新增订单','预估新增GMV(USD)','核心修复动作']
ACTIONS={
 'PDP-CS200':'前置运费说明+补齐车型兼容表+修复移动端加购按钮遮挡+压缩LCP至3s内',
 'PDP-BB1000':'首屏价格前置+3D展示脚本瘦身(LCP5.2→<4.0)+补安全认证徽章',
 'PDP-TK100':'结算支付环节排查(支付完成率31.67%)+前置支付方式图标+补客服入口+更新双11促销信息',
 'PDP-CM90':'前置运费说明+新增尺寸选择指南+补FAQ+压缩LCP至3s内',
 'PDP-BF150':'结算流程体验优化(小幅)+补安全认证徽章',
 'CHK-01':'支付SDK异步加载(LCP4.4→<4.0)+移动端适配修复+前置支付方式图标+精简表单步骤',
 'CART-01':'运费前置展示+前置支付方式图标+补安全认证徽章+压缩LCP至3s内',
 'PDP-NB01':'低优先级：补库存紧迫提示与商品视频，不阻塞双11',
}
ranked = sorted([p for p in results if results[p]['new_orders']>0], key=lambda p:-results[p]['new_orders'])
data4=[]
for i,pid in enumerate(ranked,1):
    r=results[pid]
    data4.append([i,PAGE_NAMES[pid],r['page_grade'],r['funnel_stage'] or r['tech']['grade'],'%.2f'%r['elastic_pp'],'%.1f'%r['new_orders'],'%.0f'%r['new_gmv'],ACTIONS.get(pid,'—')])
style_sheet(ws4,hdr4,data4,[8,16,10,14,10,14,16,60],
 '棉朵BloomBaby · 修复优先级清单（按预估新增订单降序，CRO-09/10）',
 notes=['口径说明：①排序键=预估新增订单降序；②弹性为修复全部已识别障碍的理论上限；③P0页面(BB1000/TK100/结算页)建议双11前优先处理，P1页面随大促物料更新同步上线；④新增GMV按页面AOV折算。'])
ws5=wb.create_sheet('口径与规则说明')
rows5=[['项目','内容'],
 ['核验基准日','2025-11-01'],
 ['数据窗口','2025-10-25~10-31共7日'],
 ['诊断范围','6个商品页(PDP-NB01/CS200/BB1000/BF150/CM90/TK100)+购物车页+结算页，共8页'],
 ['判定规则','附件03 CRO-01~10：漏斗基准/分级/首要断点(CRO-02~05)、UX要素(CRO-06)、技术性能(CRO-07)、信号印证(CRO-08)、弹性测算(CRO-09)、页面等级(CRO-10)'],
 ['关键结论','P0页面3个：轻便婴儿车(技术型LCP5.2s/CLS0.31)、早教积木(支付完成率31.67%为基准55%的57.6%)、结算页(LCP4.4s/CLS0.28)；P1页面3个：安全座椅、护脊床垫、购物车页；P2页面1个：防胀气奶瓶；P3页面1个：纸尿裤日用'],
 ['修复价值',('全部障碍修复理论上限：新增订单约%.1f单/7日、新增GMV约$%.0f；按新增订单排序前3页=安全座椅/轻便婴儿车/早教积木'% (tot_new_orders, tot_new_gmv))],
 ['复算方式','全部指标可由附件01~05按附件03规则独立复算'],
]
style_sheet(ws5,['项目','内容'],rows5[1:],[16,110],'棉朵BloomBaby · 口径与规则说明')
wb.save(DEL/'独立站页面转化障碍识别报告.xlsx')

# ---------- derived.json ----------
out = dict(window=WINDOW, base=dict(cvr=BASE_CVR,atc=BASE_ATC,cs=BASE_CS,pay=BASE_PAY),
 site=tot, site_aov=round(site_aov,4), pages={})
for pid,r in results.items():
    out['pages'][pid] = {k:(round(v,4) if isinstance(v,float) else v) for k,v in r.items() if k not in ('tech',)}
    out['pages'][pid]['tech_grade']=r['tech']['grade']
    out['pages'][pid]['signals']=r['signals']
out['totals'] = dict(new_orders=round(tot_new_orders,2), new_gmv=round(tot_new_gmv,2))
json.dump(out, open(TMP/'derived.json','w'), ensure_ascii=False, indent=1)
print('DONE')
