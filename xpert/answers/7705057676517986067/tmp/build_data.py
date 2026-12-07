#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057676517986067 · 店铺经营计划工作流/复盘店铺目标差异（B4，棉朵品牌侧）
场景：棉朵BloomBaby海外运营中心，基准日2025-11-01，复盘2025年Q3(07-01~09-30)
8家店铺（5渠道×8店铺）的GMV/订单/访客/CVR/AOV目标差异。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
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
    HDRS={'店铺','渠道','市场','币种','GMV目标(USD)','GMV实际(USD)','订单目标','订单实际','访客UV目标','访客UV实际','CVR目标%','AOV目标(USD)','退款率上限%','实际订单数','实际访客UV','实际GMV(原币)','退款订单数','规则编号','规则项','事件','日期','类型','项目'}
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

# ============ 目标（附件01） ============
# sid: (GMV_t USD, orders_t, visitors_t, aov_t, refund_cap%)
# CVR_t = orders/visitors（精确）
TARGET = {
 'ST-AMZUS': dict(gmv=480000, orders=6000,  visitors=250000, aov=80.0,  rcap=4.0),
 'ST-AMZDE': dict(gmv=260000, orders=3250,  visitors=125000, aov=80.0,  rcap=4.5),
 'ST-AMZUK': dict(gmv=190000, orders=2375,  visitors=95000,  aov=80.0,  rcap=4.5),
 'ST-SHUS':  dict(gmv=150000, orders=1875,  visitors=62500,  aov=80.0,  rcap=5.0),
 'ST-SHEU':  dict(gmv=90000,  orders=1125,  visitors=37500,  aov=80.0,  rcap=5.0),
 'ST-TTUS':  dict(gmv=110000, orders=2000,  visitors=100000, aov=55.0,  rcap=6.0),
 'ST-TTUK':  dict(gmv=45000,  orders=900,   visitors=45000,  aov=50.0,  rcap=6.0),
 'ST-MLMX':  dict(gmv=60000,  orders=600,   visitors=30000,  aov=100.0, rcap=7.0),
}
# ============ 实际（附件02）：visitors1, orders1, gmv_usd1(目标值→原币反推), refund1 ============
ACT = {
 'ST-AMZUS': dict(v=255000, o=6600,  gmv_usd=541200,  refund=198),   # +12.75% 超额：流量+2%/CVR升/AOV82
 'ST-AMZDE': dict(v=110000, o=2860,  gmv_usd=228800,  refund=125),   # -12.00% 轻微未达：访客-12%流量主因
 'ST-AMZUK': dict(v=93000,  o=2230,  gmv_usd=173940,  refund=88),    # -8.45% 轻微未达：CVR下滑+AOV78
 'ST-SHUS':  dict(v=65625,  o=1500,  gmv_usd=120000,  refund=135),   # -20.00% 显著未达：访客+5%但CVR崩
 'ST-SHEU':  dict(v=34000,  o=1020,  gmv_usd=79560,   refund=45),    # -11.60% 轻微未达：访客-9.3%+AOV-2.5%
 'ST-TTUS':  dict(v=90000,  o=1800,  gmv_usd=95400,   refund=95),    # -13.27% 轻微未达：访客-10%+AOV-3.6%
 'ST-TTUK':  dict(v=50000,  o=1050,  gmv_usd=50400,   refund=70),    # +12.00% 超额：爆款流量+11%/AOV-4%
 'ST-MLMX':  dict(v=24000,  o=420,   gmv_usd=41544,   refund=45),    # -30.76% 显著未达：物流延误双杀
}
# ML MX 原币：usd/0.0577 → 41544/0.0577=719,964.3 MXN → 取719,964；回算usd=719964*0.0577=41,543.75
CCY={'USD':1.0,'EUR':1.10,'GBP':1.27,'MXN':0.0577}

def usd_of(sid):
    """由原币反推USD（与解题者口径一致：原币×汇率，保留2位）"""
    st=W69.STORES[sid]; rate=CCY[st['ccy']]
    local=round(ACT[sid]['gmv_usd']/rate,2)
    return round(local*rate,2), local

# 预计算
for sid in W69.STORE_ORDER:
    t=TARGET[sid]; a=ACT[sid]
    a['gmv_usd_calc'],a['gmv_local']=usd_of(sid)
    a['cvr1']=a['o']/a['v']; a['aov1']=a['gmv_usd_calc']/a['o']
    a['cvr0']=t['orders']/t['visitors']; a['aov0']=t['aov']
    # VP-03 分解
    fl=(a['v']-t['visitors'])*a['cvr0']*a['aov0']
    cv=(a['cvr1']-a['cvr0'])*a['v']*a['aov0']
    ao=(a['aov1']-a['aov0'])*a['v']*a['cvr1']
    a['d_flow'],a['d_cvr'],a['d_aov']=fl,cv,ao
    a['d_gmv']=a['gmv_usd_calc']-t['gmv']
    a['var']=a['d_gmv']/t['gmv']
    s=abs(fl)+abs(cv)+abs(ao)
    a['sh_flow'],a['sh_cvr'],a['sh_aov']=(abs(fl)/s if s else 0),(abs(cv)/s if s else 0),(abs(ao)/s if s else 0)
    a['refund_rate']=a['refund']/a['o']*100

# ============ 附件01 目标表 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='Q3目标总表'
ws.append(['棉朵BloomBaby · 2025年Q3店铺经营目标表（目标设定日2025-06-15，复盘基准日2025-11-01）'])
ws.append(['口径：GMV=成交口径USD（不含退款）；CVR=订单数/访客UV；AOV=GMV/订单数；退款率上限为目标值非目标值。'])
ws.append([])
ws.append(['店铺','渠道','市场','币种','GMV目标(USD)','订单目标','访客UV目标','CVR目标%','AOV目标(USD)','退款率上限%'])
for sid in W69.STORE_ORDER:
    st=W69.STORES[sid]; t=TARGET[sid]
    ws.append([st['name'],st['channel'],st['market'],st['ccy'],t['gmv'],t['orders'],t['visitors'],
               round(t['orders']/t['visitors']*100,2),t['aov'],t['rcap']])
tg=sum(TARGET[s]['gmv'] for s in W69.STORE_ORDER); to=sum(TARGET[s]['orders'] for s in W69.STORE_ORDER)
tv=sum(TARGET[s]['visitors'] for s in W69.STORE_ORDER)
ws.append(['合计','—','—','—',tg,to,tv,round(to/tv*100,2),'',''])
style_sheet(ws)
wb.save(os.path.join(ATT,'附件01_Q3店铺经营目标表.xlsx'))

# ============ 附件02 实际数据 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='Q3实际数据'
ws.append(['棉朵BloomBaby · 2025年Q3店铺实际经营数据（2025-07-01~09-30）'])
ws.append(['口径：GMV为渠道后台成交原币金额（不含退款）；订单数=成交订单；访客UV=渠道后台去重访客；退款订单数=Q3内发生退款的订单数。'])
ws.append([])
ws.append(['店铺','实际订单数','实际访客UV','实际GMV(原币)','币种','退款订单数'])
for sid in W69.STORE_ORDER:
    st=W69.STORES[sid]; a=ACT[sid]
    ws.append([st['name'],a['o'],a['v'],a['gmv_local'],st['ccy'],a['refund']])
ws.append(['合计','—',sum(ACT[s]['o'] for s in W69.STORE_ORDER),sum(ACT[s]['v'] for s in W69.STORE_ORDER),'',''])
style_sheet(ws)
wb.save(os.path.join(ATT,'附件02_Q3店铺实际经营数据.xlsx'))

# ============ 附件03 规则 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='分析规则'
ws.append(['棉朵BloomBaby · 店铺目标差异复盘规则（海外运营中心2025-10-28核准）'])
ws.append([])
ws.append(['规则编号','规则项','规则内容','判定口径'])
for r in [
 ('VP-001','差异率口径','GMV差异率=(实际GMV折USD−目标GMV)/目标GMV；订单/访客差异率同理；CVR差异=实际CVR−目标CVR（pct点）；AOV差异率=(实际AOV−目标AOV)/目标AOV','分母=目标值；百分比保留1位小数，金额USD保留2位小数'),
 ('VP-002','达标分级','仅按GMV差异率分级：|差异率|≤5.0%→达标；差异率>+5.0%→超额（须标注驱动因素与可持续性）；-15.0%<差异率<-5.0%→轻微未达；差异率≤-15.0%→显著未达','边界：差异率=-5.0%或+5.0%判达标；=-15.0%判显著未达'),
 ('VP-003','GMV差异分解','流量贡献=(实际访客−目标访客)×目标CVR×目标AOV；转化贡献=(实际CVR−目标CVR)×实际访客×目标AOV；客单贡献=(实际AOV−目标AOV)×实际访客×实际CVR；三项合计≈实际GMV−目标GMV（容差±$1）','CVR/AOV以小数参与计算；目标CVR=目标订单/目标访客；目标AOV=目标GMV/目标订单；实际CVR=实际订单/实际访客；实际AOV=实际GMV折USD/实际订单'),
 ('VP-004','贡献占比与主因','贡献占比=|单项贡献|/Σ|三项贡献|；≥50%→主导，30%~50%→次要，<30%→轻微；三项贡献符号不一致时须标注"对冲"；主因=占比最大项','占比分母=三项贡献绝对值之和；对冲=正负贡献并存'),
 ('VP-005','退款率口径','退款率=退款订单数/实际订单数；与附件01退款率上限比较，超限须标注"超限"及超出pct点','退款不冲减GMV（成交口径）；分母=实际订单数'),
 ('VP-006','口径与窗口','分析窗口=2025-07-01~09-30（Q3）；GMV统一折USD（附件04汇率）；访客=渠道后台UV；GMV=成交口径不含退款','非USD店铺先折算再参与全部计算'),
 ('VP-007','结论与行动','显著未达店铺必须输出"主因归因+≥1条可执行行动建议"；轻微未达输出观察项；超额须说明驱动因素与可持续性判断；退款率超限店铺须同步给出质控行动','行动建议须可落地（渠道/品类/人力层面）'),
 ('VP-008','数据质量','各店铺币种不同，折算须用附件04汇率；折算结果保留2位小数USD；订单/访客为整数；如发现原币GMV与订单×AOV口径矛盾须标注','—'),
]: ws.append(list(r))
style_sheet(ws)
wb.save(os.path.join(ATT,'附件03_目标差异分析规则VP001-008.xlsx'))

# ============ 附件04 汇率 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='汇率参数'
ws.append(['棉朵BloomBaby · GMV折算汇率参数（2025-10均值）'])
ws.append([])
ws.append(['币种','折USD汇率','说明'])
ws.append(['USD','1.0000','基准币种'])
ws.append(['EUR','1.1000','1 EUR=1.10 USD（EUR/CNY 7.80 ÷ USD/CNY 7.10）'])
ws.append(['GBP','1.2700','1 GBP=1.27 USD（2025-10均值）'])
ws.append(['MXN','0.0577','1 MXN=0.0577 USD（MXN/CNY 0.41 ÷ USD/CNY 7.10）'])
ws.append([])
ws.append(['口径','折USD金额=原币金额×折USD汇率，保留2位小数；折算后GMV参与VP-001~004全部计算。'])
style_sheet(ws)
wb.save(os.path.join(ATT,'附件04_汇率参数.xlsx'))

# ============ 附件05 促销日历 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='Q3运营日历'
ws.append(['棉朵BloomBaby · 2025年Q3渠道运营与促销日历（归因参考）'])
ws.append([])
ws.append(['事件','日期','影响店铺','事项说明'])
for r in [
 ('Amazon Prime Day 大促','2025-07-08~07-16','Amazon US/DE/UK','平台大促流量峰值，3店GMV环比抬升'),
 ('北美返校季 Back-to-School','2025-08-15~09-10','Amazon US、Shopify US','婴儿车/床品/学饮杯需求上行'),
 ('TikTok UK 达人爆款','2025-08-20~08-27','TikTok Shop UK','母婴囤货主题视频单条播放破千万，带来集中流量'),
 ('欧洲竞品母婴节促销','2025-08-25~09-05','Amazon DE/UK、Shopify EU','竞品折扣力度大，分流平台与独立站流量'),
 ('墨西哥末端物流延误','2025-09-15~09-30','Mercado Libre MX','末端派送时效由3~5日拉长至7~12日，差评与退款上升'),
 ('Shopify US 投放结构调整','2025-09-01~09-30','Shopify US','付费投放暂停，流量转为SEO/自然搜索，UV结构变化导致CVR下滑'),
 ('双11预热（跨境）','2025-10-08~10-31','全部店铺','Q4备货与预售启动，Q3末周环比抬升'),
]: ws.append(list(r))
style_sheet(ws)
wb.save(os.path.join(ATT,'附件05_Q3促销与运营日历.xlsx'))

# ============ deliverable ============
def grade(var):
    if var>0.05: return '超额'
    if var>=-0.05: return '达标'
    if var>-0.15: return '轻微未达'
    return '显著未达'
for sid in W69.STORE_ORDER: ACT[sid]['grade']=grade(ACT[sid]['var'])

wb=openpyxl.Workbook()
ws=wb.active; ws.title='差异总览'
ws.append(['棉朵BloomBaby · Q3店铺经营目标差异复盘总览（2025-07-01~09-30，复盘日2025-11-01）'])
ws.append([])
ws.append(['店铺','GMV目标(USD)','GMV实际(USD)','GMV差异(USD)','GMV差异率%','分级','订单差异率%','访客差异率%','CVR差异(pct)','AOV差异率%','退款率实际%','退款率上限%','退款判定'])
for sid in W69.STORE_ORDER:
    st=W69.STORES[sid]; t=TARGET[sid]; a=ACT[sid]
    ws.append([st['name'],t['gmv'],a['gmv_usd_calc'],round(a['d_gmv'],2),round(a['var']*100,1),a['grade'],
               round((a['o']-t['orders'])/t['orders']*100,1),round((a['v']-t['visitors'])/t['visitors']*100,1),
               round((a['cvr1']-a['cvr0'])*100,2),round((a['aov1']-a['aov0'])/a['aov0']*100,1),
               round(a['refund_rate'],1),t['rcap'],'超限' if a['refund_rate']>t['rcap'] else '达标'])
tg=sum(TARGET[s]['gmv'] for s in W69.STORE_ORDER); ta=sum(ACT[s]['gmv_usd_calc'] for s in W69.STORE_ORDER)
ws.append(['合计',tg,round(ta,2),round(ta-tg,2),round((ta-tg)/tg*100,1),'—','','','','','','',''])
style_sheet(ws)
ws2=wb.create_sheet('GMV差异分解')
ws2.append(['店铺','流量贡献(USD)','转化贡献(USD)','客单贡献(USD)','三项合计(USD)','GMV差异总额(USD)','校验差(USD)','流量占比%','转化占比%','客单占比%','主因','对冲标记'])
for sid in W69.STORE_ORDER:
    st=W69.STORES[sid]; a=ACT[sid]
    s3=a['d_flow']+a['d_cvr']+a['d_aov']
    main=max([('流量',a['sh_flow']),('转化',a['sh_cvr']),('客单',a['sh_aov'])],key=lambda x:x[1])[0]
    signs={a['d_flow']>0,a['d_cvr']>0,a['d_aov']>0}
    hedge='是' if (any(x>0 for x in (a['d_flow'],a['d_cvr'],a['d_aov'])) and any(x<0 for x in (a['d_flow'],a['d_cvr'],a['d_aov']))) else '否'
    ws2.append([st['name'],round(a['d_flow'],2),round(a['d_cvr'],2),round(a['d_aov'],2),round(s3,2),round(a['d_gmv'],2),round(s3-a['d_gmv'],2),
                round(a['sh_flow']*100,1),round(a['sh_cvr']*100,1),round(a['sh_aov']*100,1),main,hedge])
style_sheet(ws2)
ws3=wb.create_sheet('归因与行动')
ws3.append(['店铺','分级','主因归因','归因说明（关联Q3运营日历）','行动建议'])
ATTR={
 'ST-AMZUS':('超额','转化率提升','Prime Day+返校季大盘上行，CVR贡献占比63%为主因，AOV升至$82（套装占比提升）','维持套装策略；Q4黑五继续放大AOV杠杆；关注大件库存深度'),
 'ST-AMZDE':('轻微未达','流量下滑','欧洲竞品母婴节促销分流，访客-12%为主因，CVR/AOV基本持平','观察Q4圣诞季恢复情况；评估DE站广告竞价策略；不追加折扣保毛利'),
 'ST-AMZUK':('轻微未达','转化下滑','竞品促销期价格敏感度上升，CVR-0.16pct+AOV-2.5%双降','核查UK站评论与价格竞争力；测试£79.99价格锚点；Q4黑五前完成价格回归评估'),
 'ST-SHUS':('显著未达','转化崩塌','9月投放暂停后SEO流量占比上升，UV结构恶化致CVR-23.8%；退款率9.0%超限','恢复付费投放结构A/B测试；排查退款TOP原因（尺码/描述）；设CVR周监控阈值2.4%'),
 'ST-SHEU':('轻微未达','流量不足','新站冷启动+欧洲竞品分流，访客-9.3%，AOV-2.5%','延长独立站冷启动预算周期；布局FR/IT引流；Q1复评流量达成率'),
 'ST-TTUS':('轻微未达','流量下滑','达人投放缩减致访客-10%（贡献占比75%主导），低价引流款占比升致AOV-3.6%','重启腰部达人排期；设置AOV护栏≥$54；评估自营短视频矩阵'),
 'ST-TTUK':('超额','流量爆发','8月达人爆款带来访客+11%，CVR微升；AOV-4%为低价款占比上升','把爆款话术沉淀为可复制SOP；上线$60+套装拉升AOV；警惕退款率6.7%超限做品控'),
 'ST-MLMX':('显著未达','物流时效双杀','9月末端物流延误7~12日，访客-20%+CVR-0.25pct+退款率10.7%超限','切换备选末端承运商；暂停远程地区投放；Q4前完成时效恢复验证'),
}
for sid in W69.STORE_ORDER:
    st=W69.STORES[sid]; a=ACT[sid]; g,m,why,act=ATTR[sid]
    ws3.append([st['name'],a['grade'],m,why,act])
style_sheet(ws3)
ws4=wb.create_sheet('口径核验')
ws4.append(['项目','数值','说明'])
tot_o=sum(ACT[s]['o'] for s in W69.STORE_ORDER); tot_v=sum(ACT[s]['v'] for s in W69.STORE_ORDER)
tot_g=sum(ACT[s]['gmv_usd_calc'] for s in W69.STORE_ORDER)
ws4.append(['目标GMV合计(USD)',tg,'8店加总'])
ws4.append(['实际GMV合计(USD)',round(tot_g,2),'原币×附件04汇率后加总'])
ws4.append(['GMV差异合计(USD)',round(tot_g-tg,2),'实际−目标'])
ws4.append(['GMV差异率合计%',round((tot_g-tg)/tg*100,1),'分母=目标合计'])
ws4.append(['实际订单合计',tot_o,'8店加总'])
ws4.append(['实际访客合计',tot_v,'8店加总'])
ws4.append(['分级计数','达标0/轻微未达4/显著未达2/超额2','VP-002分级'])
ws4.append(['退款率超限店铺','Shopify US 9.0%/TikTok UK 6.7%/ML MX 10.7%','VP-005，分母=实际订单'])
ws4.append(['分解校验','8店三项合计与GMV差异差≤$0.01','VP-003容差±$1内'])
style_sheet(ws4)
wb.save(os.path.join(DEL,'Q3店铺经营目标差异复盘报告.xlsx'))

# ============ derived.json ============
out=dict(tgt={s:{'gmv':TARGET[s]['gmv'],'orders':TARGET[s]['orders'],'visitors':TARGET[s]['visitors'],
               'aov':TARGET[s]['aov'],'rcap':TARGET[s]['rcap'],'cvr':TARGET[s]['orders']/TARGET[s]['visitors']} for s in W69.STORE_ORDER},
 act={s:{'v':ACT[s]['v'],'o':ACT[s]['o'],'gmv_usd':ACT[s]['gmv_usd_calc'],'gmv_local':ACT[s]['gmv_local'],
         'refund':ACT[s]['refund'],'cvr':ACT[s]['cvr1'],'aov':ACT[s]['aov1'],'refund_rate':round(ACT[s]['refund_rate'],2),
         'd_gmv':round(ACT[s]['d_gmv'],2),'var':round(ACT[s]['var'],4),'grade':ACT[s]['grade'],
         'd_flow':round(ACT[s]['d_flow'],2),'d_cvr':round(ACT[s]['d_cvr'],2),'d_aov':round(ACT[s]['d_aov'],2),
         'sh_flow':round(ACT[s]['sh_flow'],4),'sh_cvr':round(ACT[s]['sh_cvr'],4),'sh_aov':round(ACT[s]['sh_aov'],4)} for s in W69.STORE_ORDER},
 tot=dict(gmv_t=tg,gmv_a=round(tot_g,2),orders_a=tot_o,visitors_a=tot_v))
json.dump(out,open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1)

# ============ 打印复核 ============
print(f"目标GMV合计 {tg:,} / 实际GMV合计 {tot_g:,.2f} / 差异 {(tot_g-tg)/tg*100:.2f}%")
for sid in W69.STORE_ORDER:
    a=ACT[sid]; t=TARGET[sid]
    print(f"{sid:9s} gmv {a['gmv_usd_calc']:>10,.2f} var {a['var']*100:6.2f}% {a['grade']:5s} "
          f"d=({a['d_flow']:>9,.0f},{a['d_cvr']:>9,.0f},{a['d_aov']:>9,.0f}) sum={a['d_flow']+a['d_cvr']+a['d_aov']:>10,.2f} vs {a['d_gmv']:>10,.2f} "
          f"sh=({a['sh_flow']*100:.0f},{a['sh_cvr']*100:.0f},{a['sh_aov']*100:.0f}) rr={a['refund_rate']:.1f}%")
print('attachments:',sorted(os.listdir(ATT)))
