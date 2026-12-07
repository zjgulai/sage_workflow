#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056154485231375 · 渠道战略与拓展工作流/评估渠道合作条件（B4，棉朵品牌侧）
场景：棉朵BloomBaby渠道战略团队，基准日2025-11-01，2026扩张前评估5个候选渠道。
五维加权评分（市场20/费用25/门槛15/匹配20/履约20）+一票否决VC-01~04。
产出：attachments 6份xlsx + deliverables 1份xlsx + tmp/derived.json
"""
import json, os, sys
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ROOT = os.path.abspath(os.path.join(BASE, '..', '..'))
sys.path.insert(0, os.path.join(ROOT, 'tmp'))
import wave69_common as W69

ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

def style_sheet(ws):
    HDR_FILL=PatternFill('solid',fgColor='1F4E78'); HDR_FONT=Font(bold=True,color='FFFFFF',size=10)
    TITLE=Font(bold=True,size=12); THIN=Border(*[Side(style='thin',color='BFBFBF')]*4)
    WRAP=Alignment(wrap_text=True,vertical='top')
    HDRS={'编码','渠道名称','类型','目标市场','结算币种','合作模式','市场规模指标值','履约模式','预计妥投时效','清关复杂度','逆向退货可行性','履约覆盖范围','渠道','费用项','费率%','说明','保证金(USD)','首年年费(USD)','资质认证成本估算(USD)','首年GMV目标(USD)','主要资质要求','一级类目','类目SKU数','受限SKU数','受限原因','规则编号','规则项','判定口径','条款项','内容','结果','否决编号','否决条件','是否触发','核查依据','维度','权重','得分','指标值','计算过程'}
    for row in ws.iter_rows():
        for c in row:
            c.border=THIN; c.alignment=WRAP
            if c.row==1: c.font=TITLE
    for row in ws.iter_rows():
        vals=[c.value for c in row]
        if vals and isinstance(vals[0],str) and vals[0] in HDRS:
            for c in row:
                if c.value is not None: c.fill=HDR_FILL; c.font=HDR_FONT
    for i,col in enumerate(ws.columns,1):
        w=max((len(str(c.value)) if c.value is not None else 0) for c in col)
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width=min(max(w+2,10,46),50)

CH={'CH-01':dict(name='Shopee 泰国站',typ='平台电商',market='泰国',ccy='THB',mode='平台入驻',
                 mkt=22.0,scale_name='目标市场母婴零售规模',ful='平台海外仓（Shopee泰国仓）',lead='3~5日',
                 clear='中',reverse='可',cover='全国'),
    'CH-02':dict(name='Mercado Libre 巴西站',typ='平台电商',market='巴西',ccy='BRL',mode='平台入驻',
                 mkt=45.0,scale_name='目标市场母婴零售规模',ful='Mercado Envios Fulfillment官方仓',lead='4~6日',
                 clear='高',reverse='可',cover='全国'),
    'CH-03':dict(name='TikTok Shop 东南亚（泰国+马来西亚）',typ='社交电商',market='泰国+马来西亚',ccy='THB/MYR',mode='达人直播+短视频带货',
                 mkt=60.0,scale_name='目标市场母婴零售规模',ful='平台仓+第三方海外仓',lead='5~7日',
                 clear='中',reverse='可',cover='多国（泰/马）'),
    'CH-04':dict(name='Shopify 欧洲扩站（法国/意大利）',typ='独立站',market='法国+意大利',ccy='EUR',mode='自营站点',
                 mkt=38.0,scale_name='目标市场母婴零售规模',ful='欧洲仓（WH-EU）直发',lead='4~7日',
                 clear='低',reverse='可',cover='欧盟多国'),
    'CH-05':dict(name='北美母婴连锁线下分销',typ='线下零售',market='美国/加拿大',ccy='USD',mode='KA供货+联营陈列',
                 mkt=130.0,scale_name='目标市场母婴零售规模',ful='门店+区域分拨中心',lead='1~3日（到店自提/同城配送）',
                 clear='低',reverse='可',cover='单区域（北美3店辐射圈）')}
CH_ORDER=['CH-01','CH-02','CH-03','CH-04','CH-05']

# 附件02 费用条款（分项费率%，综合费率=合计）
FEES={
 'CH-01':[('平台佣金',6.0,'Shopee平台成交佣金'),('广告流量分摊',3.0,'站内推广/达人分销分摊'),('营销基金分摊',2.0,'平台大促联合营销分摊'),('支付/结算服务',1.5,'收单+提现服务费')],
 'CH-02':[('平台佣金',16.0,'Mercado Libre平台成交佣金'),('广告分摊',2.0,'Mercado Ads分摊'),('支付/结算服务',1.0,'收单+跨境结算费')],
 'CH-03':[('平台佣金',6.0,'TikTok Shop平台佣金'),('达人佣金与广告分摊',5.5,'达人带货佣金+广告投放分摊'),('平台服务费',1.0,'履约与平台服务'),('支付/结算服务',1.0,'收单+提现服务费')],
 'CH-04':[('支付网关',2.9,'Stripe等收单费率'),('广告分摊',4.0,'Meta/Google独立站投放分摊'),('建站与工具分摊',1.0,'Shopify订阅+应用分摊')],
 'CH-05':[('供货折扣让利',38.0,'对零售终端供货折扣（零售价口径）'),('进场费分摊',2.0,'年度进场与陈列位费分摊'),('联合营销分摊',6.0,'门店活动/DM/海报联合营销分摊')],
}
# 附件03 准入条款
DEPOSIT={
 'CH-01':dict(dep=5000,ann=0,cert=2000,gmv=300000,qual='泰国FDA日用品备案+TISI儿童用品认证'),
 'CH-02':dict(dep=8000,ann=0,cert=3000,gmv=250000,qual='ANVISA洗护/食品注册+INMETRO电器认证+巴西税号'),
 'CH-03':dict(dep=3000,ann=0,cert=1500,gmv=200000,qual='平台入驻认证+跨境主体资质+达人合作协议'),
 'CH-04':dict(dep=0,ann=1200,cert=8000,gmv=180000,qual='欧盟VAT税号+CE/EN71沿用+GDPR数据合规'),
 'CH-05':dict(dep=18000,ann=0,cert=16000,gmv=400000,qual='CPC/ASTM检测报告+门店陈列押金+样品铺货费'),
}
# 附件04 SKU适配：一级类目→(SKU数, {ch:受限数}, 原因)
CATS=[('出行',5),('消耗品',4),('喂养',5),('家居',5),('洗护',2),('玩具',3),('健康',1),('服饰',1),('配件',1)]
RESTRICT={
 'CH-01':{'出行':(2,'TISI儿童品强制认证未覆盖双人车/提篮'), '健康':(1,'泰国FDA二类医疗器械注册未取得'), '服饰':(1,'TISI纺织品标签认证未覆盖')},
 'CH-02':{'出行':(2,'INMETRO强制认证未取得（婴儿车/安全座椅）'), '喂养':(2,'ANVISA迁移测试+辅食机INMETRO未取得'), '洗护':(2,'ANVISA化妆品备案未覆盖'), '健康':(1,'ANVISA医疗器械备案未取得'), '服饰':(1,'INPI/ANVISA标签要求')},
 'CH-03':{'出行':(3,'平台对大件退货率限制+带货规格不符'), '健康':(1,'平台健康类目需额外资质'), '服饰':(1,'平台服饰类目季节性窗口限制')},
 'CH-04':{'健康':(1,'欧盟医疗器械备案周期未覆盖'), '服饰':(1,'欧盟服装标签合规需改标')},
 'CH-05':{'出行':(2,'门店陈列尺寸限制（双人车/提篮超规格）'), '家居':(1,'季节性睡袋陈列位受限'), '健康':(1,'门店健康类目需零售资质'), '配件':(1,'雨罩等配件无独立陈列位')},
}
# 附件06 合作条款摘要
TERMS={
 'CH-01':[('合同期限','1年，自动续期'),('独家/排他条款','无'),('违约金','提前解约赔付保证金50%'),('结算账期','T+15'),('营销分摊承诺','大促期间联合营销分摊2%'),('数据合规','平台数据境内存储，导出脱敏')],
 'CH-02':[('合同期限','6个月起，按季度续约'),('独家/排他条款','无'),('违约金','无最低承诺'),('结算账期','T+30跨境结算'),('营销分摊承诺','无强制分摊'),('数据合规','需本地税务代表')],
 'CH-03':[('合同期限','3个月试运营+1年框架'),('独家/排他条款','试运营期类目独家（泰国母婴大件）'),('违约金','达人违约按GMV计提'),('结算账期','T+7~15'),('营销分摊承诺','平台大促流量费分摊'),('数据合规','需TikTok企业认证')],
 'CH-04':[('合同期限','自营无合同约束'),('独家/排他条款','无'),('违约金','不适用'),('结算账期','即时（自有收单）'),('营销分摊承诺','自有预算'),('数据合规','GDPR全合规自控')],
 'CH-05':[('合同期限','2年框架协议'),('独家/排他条款','要求BB-1000/CS-200两款hero SKU在北美线下渠道独家，Amazon US同款须下架或差异化'),('违约金','年框违约赔付合同额20%'),('结算账期','月结T+30'),('营销分摊承诺','联合营销预算$30,000/年'),('数据合规','零售数据共享协议')],
}

# ============ 打分引擎（与附件05规则一致） ============
def score_mkt(v):
    if v>=50: return 5
    if v>30: return 4
    if v>15: return 3
    if v>8: return 2
    return 1
def score_fee(r):
    if r<=10: return 5
    if r<=13: return 4
    if r<=16: return 3
    if r<=20: return 2
    return 1
def score_dep(r):
    if r<=2: return 5
    if r<=4: return 4
    if r<=7: return 3
    if r<=12: return 2
    return 1
def score_fit(rate):
    if rate>=90: return 5
    if rate>75: return 4
    if rate>60: return 3
    if rate>40: return 2
    return 1
def score_ful(lead,clear,reverse,cover):
    # 时效基准：提取天数上限
    import re
    nums=[int(x) for x in re.findall(r'\d+',lead)]
    days=max(nums) if nums else 30
    if days<=7: s=5
    elif days<=12: s=4
    elif days<=20: s=3
    else: s=2
    if clear=='高': s-=1
    if reverse=='不可': s-=1
    if '单区域' in cover: s-=1
    return max(s,1)

RES={}
for cid in CH_ORDER:
    fee_rate=round(sum(x[1] for x in FEES[cid]),2)
    d=DEPOSIT[cid]; dep_cost=d['dep']+d['ann']+d['cert']; dep_rate=dep_cost/d['gmv']*100
    restr=sum(v[0] for v in RESTRICT[cid].values()); fit_rate=(27-restr)/27*100
    sc=dict(
      mkt=(score_mkt(CH[cid]['mkt']),CH[cid]['mkt']),
      fee=(score_fee(fee_rate),fee_rate),
      dep=(score_dep(dep_rate),round(dep_rate,2)),
      fit=(score_fit(fit_rate),round(fit_rate,2)),
      ful=(score_ful(CH[cid]['lead'],CH[cid]['clear'],CH[cid]['reverse'],CH[cid]['cover']),CH[cid]['lead']))
    W={'mkt':0.20,'fee':0.25,'dep':0.15,'fit':0.20,'ful':0.20}
    total=round(sum(sc[k][0]*W[k] for k in W),2)
    grade='优先进入' if total>=4.0 else ('备选观察' if total>3.0 else '不建议进入')
    # 否决核查
    veto=[]
    terms=dict(TERMS[cid])
    if '独家' in str(terms.get('独家/排他条款','')) and '要求' in str(terms.get('独家/排他条款','')):
        veto.append(('VC-03','渠道条款对现有在售核心SKU施加独家/排他限制与现有渠道冲突','触发'))
    if fee_rate>20 and cid=='CH-05': pass
    RES[cid]=dict(fee_rate=fee_rate,dep_cost=dep_cost,dep_rate=dep_rate,restr=restr,fit_rate=fit_rate,
                  scores=sc,total=total,grade=grade,veto=veto,
                  final='不建议进入' if veto else grade)

# ============ 附件01 渠道清单与画像 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='渠道画像'
ws.append(['棉朵BloomBaby · 2026渠道拓展候选清单与市场画像（评估基准日2025-11-01）'])
ws.append(['口径：市场规模指标值=目标市场母婴品类年度零售规模（USD亿，线上+线下口径）；结算币种为渠道结算/交易币种。'])
ws.append([])
ws.append(['编码','渠道名称','类型','目标市场','结算币种','合作模式','市场规模指标值(USD亿/年)','备注'])
for cid in CH_ORDER:
    c=CH[cid]
    ws.append([cid,c['name'],c['typ'],c['market'],c['ccy'],c['mode'],c['mkt'],'—'])
style_sheet(ws)
ws2=wb.create_sheet('履约参数')
ws2.append(['渠道','履约模式','预计妥投时效','清关复杂度','逆向退货可行性','履约覆盖范围','说明'])
for cid in CH_ORDER:
    c=CH[cid]
    ws2.append([c['name'],c['ful'],c['lead'],c['clear'],c['reverse'],c['cover'],'时效为签收口径自然日区间'])
style_sheet(ws2)
wb.save(os.path.join(ATT,'附件01_候选渠道清单与市场画像.xlsx'))

# ============ 附件02 费用条款 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='费用条款'
ws.append(['棉朵BloomBaby · 候选渠道费用条款（费率%，分母=渠道GMV口径）'])
ws.append(['口径：综合费率=Σ分项费率；线下渠道以零售终端销售额为分母；平台渠道以平台成交GMV为分母。'])
ws.append([])
ws.append(['渠道','费用项','费率%','说明'])
for cid in CH_ORDER:
    for item,rate,note in FEES[cid]:
        ws.append([CH[cid]['name'],item,rate,note])
    ws.append([CH[cid]['name'],'综合费率',round(sum(x[1] for x in FEES[cid]),1),'=Σ分项'])
style_sheet(ws)
wb.save(os.path.join(ATT,'附件02_渠道费用条款.xlsx'))

# ============ 附件03 准入条款 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='准入条款'
ws.append(['棉朵BloomBaby · 候选渠道准入条款与成本（USD）'])
ws.append(['口径：门槛成本=保证金+首年年费+资质认证成本估算；门槛成本占比=门槛成本/首年GMV目标。'])
ws.append([])
ws.append(['渠道','保证金(USD)','首年年费(USD)','资质认证成本估算(USD)','首年GMV目标(USD)','主要资质要求'])
for cid in CH_ORDER:
    d=DEPOSIT[cid]
    ws.append([CH[cid]['name'],d['dep'],d['ann'],d['cert'],d['gmv'],d['qual']])
style_sheet(ws)
wb.save(os.path.join(ATT,'附件03_准入条款与成本.xlsx'))

# ============ 附件04 SKU适配表 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='SKU类目适配'
ws.append(['棉朵BloomBaby · 候选SKU类目适配表（候选池=SKU总表27个在售SKU，9个一级类目）'])
ws.append(['口径：受限SKU数=因渠道资质/平台规则/陈列限制暂不可进入该渠道的SKU数；适配率=Σ(类目SKU数-受限SKU数)/27。'])
ws.append([])
hdr=['一级类目','类目SKU数']
for cid in CH_ORDER: hdr+= [f'{cid}受限SKU数',f'{cid}受限原因']
ws.append(hdr)
for cat,n in CATS:
    row=[cat,n]
    for cid in CH_ORDER:
        if cat in RESTRICT[cid]:
            row+=[RESTRICT[cid][cat][0],RESTRICT[cid][cat][1]]
        else:
            row+=[0,'—']
    ws.append(row)
ws.append(['口径','适配率=Σ(类目SKU数−受限SKU数)/27；受限原因为该渠道资质/平台规则/陈列限制导致暂不可售；类目SKU数合计=27（与SKU总表一致）。','','','','','','','','','',''])
style_sheet(ws)
wb.save(os.path.join(ATT,'附件04_SKU类目适配表.xlsx'))

# ============ 附件05 评估规则 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='评估规则'
ws.append(['棉朵BloomBaby · 渠道合作条件评估规则（渠道战略委员会2025-10-30核准）'])
ws.append([])
ws.append(['规则编号','规则项','判定口径'])
for r in [
 ('SC-001','评估维度与权重','五维加权：市场规模20%/费用水平25%/准入门槛15%/品牌匹配度20%/履约可行性20%（合计100%）'),
 ('SC-002','市场规模分','指标=目标市场母婴零售规模（USD亿/年）：≥50→5；>30~50→4；>15~30→3；>8~15→2；≤8→1'),
 ('SC-003','费用水平分','综合费率=Σ分项费率（附件02）：≤10%→5；>10~13→4；>13~16→3；>16~20→2；>20→1'),
 ('SC-004','准入门槛分','门槛成本占比=（保证金+首年年费+资质认证成本）/首年GMV目标：≤2%→5；>2~4→4；>4~7→3；>7~12→2；>12→1'),
 ('SC-005','品牌匹配度分','SKU适配率=Σ(类目SKU数−受限SKU数)/27（附件04）：≥90%→5；>75~90→4；>60~75→3；>40~60→2；≤40→1'),
 ('SC-006','履约可行性分','时效基准：妥投≤7日→5；8~12日→4；13~20日→3；>20日→2；扣分：清关复杂度=高−1、逆向退货不可−1、覆盖仅单区域−1；下限1分'),
 ('SC-007','总分与分级','总分=Σ(维度分×权重)；≥4.0→优先进入；>3.0~4.0→备选观察；≤3.0→不建议进入'),
 ('SC-008','一票否决','任一触发即判不建议进入（总分仅供参考）：VC-01核心类目（纸尿裤/婴儿车/奶瓶）被渠道禁售；VC-02渠道数据合规要求棉朵无法满足；VC-03合作条款对现有在售核心SKU施加独家/排他限制与现有渠道冲突；VC-04保证金率>15%或要求全额预付款'),
 ('SC-009','战略匹配备注','分级不变；对优先进入渠道按"2026战略方向=东南亚优先"标注战略匹配度（高/中/低），作为排序参考'),
]: ws.append(list(r))
style_sheet(ws)
wb.save(os.path.join(ATT,'附件05_评估规则SC001-009.xlsx'))

# ============ 附件06 合作条款摘要 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='合作条款'
ws.append(['棉朵BloomBaby · 候选渠道合作条款摘要（谈判基线，2025-11-01）'])
ws.append([])
ws.append(['渠道','条款项','内容'])
for cid in CH_ORDER:
    for item,content in TERMS[cid]:
        ws.append([CH[cid]['name'],item,content])
style_sheet(ws)
wb.save(os.path.join(ATT,'附件06_合作条款摘要.xlsx'))

# ============ deliverable ============
wb=openpyxl.Workbook()
ws=wb.active; ws.title='评分总表'
ws.append(['棉朵BloomBaby · 候选渠道合作条件评估总表（基准日2025-11-01，规则SC-001~009）'])
ws.append([])
ws.append(['渠道','市场规模分(20%)','费用水平分(25%)','准入门槛分(15%)','品牌匹配度分(20%)','履约可行性分(20%)','加权总分','分级','否决标记','最终结论','战略匹配'])
STRAT={'CH-01':'高（东南亚）','CH-02':'中（拉美新市场）','CH-03':'高（东南亚）','CH-04':'低（成熟红海）','CH-05':'低（线下重资产）'}
for cid in CH_ORDER:
    r=RES[cid]
    ws.append([CH[cid]['name'],r['scores']['mkt'][0],r['scores']['fee'][0],r['scores']['dep'][0],r['scores']['fit'][0],r['scores']['ful'][0],
               r['total'],r['grade'],'VC-03触发' if r['veto'] else '无',r['final'],STRAT[cid]])
ws.append([])
ws.append(['说明','加权总分=Σ(维度分×权重)；否决触发时总分仅供参考（SC-008）；战略匹配为SC-009定性备注不改变分级。'])
style_sheet(ws)
ws2=wb.create_sheet('维度明细')
ws2.append(['渠道','维度','权重','指标值','计算过程','得分'])
for cid in CH_ORDER:
    r=RES[cid]
    ws2.append([CH[cid]['name'],'市场规模','20%',f"{CH[cid]['mkt']}亿/年",f"SC-002 bands → {r['scores']['mkt'][0]}分",r['scores']['mkt'][0]])
    ws2.append([CH[cid]['name'],'费用水平','25%',f"综合费率{r['fee_rate']}%",f"Σ分项费率（附件02）→ SC-003 → {r['scores']['fee'][0]}分",r['scores']['fee'][0]])
    ws2.append([CH[cid]['name'],'准入门槛','15%',f"门槛成本{r['dep_cost']:,}/首年GMV{DEPOSIT[cid]['gmv']:,}={r['dep_rate']}%",f"SC-004 bands → {r['scores']['dep'][0]}分",r['scores']['dep'][0]])
    ws2.append([CH[cid]['name'],'品牌匹配度','20%',f"适配率{r['fit_rate']}%（受限{r['restr']}/27）",f"Σ(类目SKU数−受限)/27（附件04）→ SC-005 → {r['scores']['fit'][0]}分",r['scores']['fit'][0]])
    ws2.append([CH[cid]['name'],'履约可行性','20%',f"时效{CH[cid]['lead']}/清关{CH[cid]['clear']}/逆向{CH[cid]['reverse']}/覆盖{CH[cid]['cover']}",f"时效基准−扣分（SC-006）→ {r['scores']['ful'][0]}分",r['scores']['ful'][0]])
style_sheet(ws2)
ws3=wb.create_sheet('否决核查')
ws3.append(['渠道','否决编号','否决条件','是否触发','核查依据'])
for cid in CH_ORDER:
    r=RES[cid]
    checks=[('VC-01','核心类目（纸尿裤/婴儿车/奶瓶）被渠道禁售','否','附件01类目范围+附件04适配表'),
            ('VC-02','渠道数据合规要求棉朵无法满足','否','附件06数据合规条款'),
            ('VC-03','合作条款对现有在售核心SKU施加独家/排他限制与现有渠道冲突','是' if r['veto'] else '否','附件06独家/排他条款'),
            ('VC-04','保证金率>15%或要求全额预付款','否','附件03保证金条款')]
    for v in checks:
        ws3.append([CH[cid]['name'],v[0],v[1],v[2],v[3]])
style_sheet(ws3)
ws4=wb.create_sheet('结论与建议')
ws4.append(['排序','渠道','加权总分','分级','最终结论','建议'])
rank=sorted(CH_ORDER,key=lambda c:-RES[c]['total'])
for i,cid in enumerate(rank,1):
    r=RES[cid]
    sug={'优先进入':'纳入2026进入候选，按战略匹配度排序推进','备选观察':'暂缓，待优先渠道验证后复评','不建议进入':'否决，不投入'}.get(r['final'],'—')
    if r['veto']: sug='一票否决：独家条款与现有Amazon US渠道冲突，建议要求删除排他条款后复评'
    ws4.append([i,CH[cid]['name'],r['total'],r['grade'],r['final'],sug])
ws4.append([])
ws4.append(['战略备注','2026战略方向=东南亚优先（SC-009）：TikTok Shop东南亚与Shopee泰国站战略匹配度高；Shopify欧洲扩站得分最高但属成熟红海、战略匹配度低；北美线下因独家条款否决；ML巴西站备选观察，待东南亚验证后复评。'])
style_sheet(ws4)
wb.save(os.path.join(DEL,'候选渠道合作条件评估报告.xlsx'))

# ============ derived.json ============
out={cid:dict(name=CH[cid]['name'],mkt=CH[cid]['mkt'],fee_rate=RES[cid]['fee_rate'],dep_cost=RES[cid]['dep_cost'],
              dep_rate=RES[cid]['dep_rate'],restr=RES[cid]['restr'],fit_rate=RES[cid]['fit_rate'],
              scores={k:RES[cid]['scores'][k][0] for k in RES[cid]['scores']},total=RES[cid]['total'],
              grade=RES[cid]['grade'],veto=[v[0] for v in RES[cid]['veto']],final=RES[cid]['final']) for cid in CH_ORDER}
json.dump(out,open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1)

print('=== 复核 ===')
for cid in CH_ORDER:
    r=RES[cid]
    print(f"{cid} {CH[cid]['name'][:14]:16s} fee={r['fee_rate']:5.1f}% dep={r['dep_rate']:5.2f}% fit={r['fit_rate']:5.1f}% restr={r['restr']} "
          f"scores={[r['scores'][k][0] for k in ['mkt','fee','dep','fit','ful']]} total={r['total']} {r['grade']} final={r['final']}")
print('attachments:',sorted(os.listdir(ATT)))
