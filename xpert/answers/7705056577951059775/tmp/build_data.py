#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056577951059775 渠道盈利模型：生成附件+deliverable+derived.json"""
import json, os, sys
sys.path.insert(0,'/Users/pray/project/xpert/tmp')
from wave69_common import ASOF, FX_DISPLAY
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

BASE=os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT=os.path.join(BASE,'attachments'); DEL=os.path.join(BASE,'deliverables'); TMP=os.path.join(BASE,'tmp')
os.makedirs(ATT,exist_ok=True); os.makedirs(DEL,exist_ok=True); os.makedirs(TMP,exist_ok=True)

H=Font(bold=True); FILL=PatternFill('solid',fgColor='D9E1F2'); THIN=Border(*[Side(style='thin')]*4)

def sheet(wb,name,headers,rows,widths=None):
    ws=wb.create_sheet(name); ws.append(headers)
    for c in ws[1]: c.font=H; c.fill=FILL; c.border=THIN
    for r in rows:
        ws.append(list(r))
        for c in ws[ws.max_row]: c.border=THIN
    if widths:
        for i,w in enumerate(widths,1): ws.column_dimensions[chr(64+i)].width=w
    ws.freeze_panes='A2'
    return ws

# ================= 渠道参数（全部USD口径，GMV已折算） =================
# code, 名称, 货币, 月GMV(USD), 客单价, 月订单, 退货率, 回款天数
CH=[
 ('CH-AMZUS','Amazon US 店','USD',90000,30,3000,0.08,45),
 ('CH-AMZDE','Amazon DE 店','EUR',66000,33,2000,0.10,50),
 ('CH-TTUK','TikTok Shop UK 店','GBP',48000,16,3000,0.12,21),
 ('CH-MLMX','Mercado Libre MX 店','MXN',24000,20,1200,0.15,35),
 ('CH-SHEU','Shopify EU 店','EUR',30000,50,600,0.07,14),
]
# 佣金率, 支付费率, 单均履约USD, 货盘成本率(GMV%), 营销费率, 税费率
FEE={
 'CH-AMZUS':(0.15,0.00,5.2,0.30,0.10,0.00),
 'CH-AMZDE':(0.15,0.00,5.8,0.31,0.13,0.00),
 'CH-TTUK':(0.06,0.035,4.2,0.33,0.18,0.00),
 'CH-MLMX':(0.16,0.045,4.0,0.34,0.20,0.08),
 'CH-SHEU':(0.00,0.029,3.8,0.35,0.15,0.00),
}
INVENTORY_DAYS=45; SUPPLIER_TERMS=30  # 库存周转/供应商账期（统一口径）

# ================= 附件01 渠道组合与经营假设 =================
wb=Workbook(); wb.remove(wb.active)
sheet(wb,'渠道经营假设',
 ['渠道代码','渠道名称','结算货币','月GMV(USD折算)','月客单价(USD)','月订单量','退货率','渠道回款天数(天)','说明'],
 [(c,n,ccy,g,a,o,r,pb,f'月订单=GMV/客单价≈{round(g/a)}；退货率=月退货订单/总订单；GMV按{FX_DISPLAY.get(ccy,1.0)}折USD' if ccy!='USD' else f'月订单=GMV/客单价≈{round(g/a)}；退货率=月退货订单/总订单') for c,n,ccy,g,a,o,r,pb in CH]+[
  ['说明','全部渠道按2025-10均值汇率折算为USD口径测算；月订单量为假设稳态值，与GMV/客单价校验一致（四舍五入）；渠道回款天数按各店铺结算政策取值（附件03资金占用参数引用）。','','','','','','','']
 ],[10,22,10,14,13,10,9,16,46])
wb.save(f'{ATT}/附件01_渠道组合与经营假设.xlsx')

# ================= 附件02 费率与履约参数 =================
wb=Workbook(); wb.remove(wb.active)
wb=Workbook(); wb.remove(wb.active)
rows=[]
for c,n,ccy,g,a,o,r,pb in CH:
    f=FEE[c]; rows.append([c,n]+list(f)+['平台佣金按GMV；支付手续费按GMV；履约为单均成本×月订单；成本率/营销/税费均为GMV占比'])
sheet(wb,'费率与履约',
 ['渠道代码','渠道名称','平台佣金率','支付手续费率','单均履约成本(USD/单)','货盘平均成本率(占GMV)','营销投放费率(占GMV)','税费率(占GMV)','参数口径'],
 rows,[10,22,13,13,16,18,17,12,52])
wb.save(f'{ATT}/附件02_费率与履约参数.xlsx')

# ================= 附件03 汇率与资金参数 =================
wb2=Workbook(); wb2.remove(wb2.active)
sheet(wb2,'汇率参数',['货币','USD折算率(1单位外币=USD)','适用范围','说明'],
 [(k,v,'渠道GMV折算','2025-10均值；USD为基准') for k,v in FX_DISPLAY.items() if k!='USD']+
 [('USD',1.0,'基准货币','全部测算统一折算为USD')],[10,18,18,50])
sheet(wb2,'资金占用参数',['参数','数值','口径','适用渠道'],
 [('库存周转天数',INVENTORY_DAYS,'月末库存/日均销售成本×30的近似口径，统一取45天','全部'),
  ('供应商账期(天)',SUPPLIER_TERMS,'采购款支付至到货的平均账期，统一取30天','全部'),
  ('渠道回款天数','见附件01','各渠道回款天数不同，按店铺结算政策','逐渠道'),
  ('资金占用公式','月GMV/30×(库存天数+回款天数-供应商账期)','结果为USD；占用天数为负则取0','全部'),
  ('测算周期','月度稳态','不考虑淡旺季与首年爬坡','全部')],[24,30,62,14])
wb2.save(f'{ATT}/附件03_汇率与资金参数.xlsx')

# ================= 附件04 盈利测算规则 =================
wb=Workbook(); wb.remove(wb.active)
sheet(wb,'PM规则',
 ['规则编号','规则名称','公式/阈值','口径说明'],
 [('PM-001','GMV口径','月GMV(USD)=渠道GMV本币×汇率折算；退货订单GMV不计入有效收入','退货损耗单独核算，不从GMV扣减'),
  ('PM-002','平台佣金','佣金=月GMV×平台佣金率','佣金率见附件02'),
  ('PM-003','支付手续费','支付费=月GMV×支付手续费率','Shopify仅收支付通道费，无平台佣金'),
  ('PM-004','履约费用','履约=月订单量×单均履约成本(USD)','单均成本含仓储操作与尾程派送，不含关税'),
  ('PM-005','商品成本','商品成本=月GMV×货盘平均成本率','成本率为该渠道在售货盘的加权采购成本/GMV'),
  ('PM-006','营销投放','营销=月GMV×营销投放费率','含站内广告与站外投放合计'),
  ('PM-007','退货损耗','退货损耗=月GMV×退货率×成本率×50% + 月订单×退货率×$1.5','第一项=未能二次销售商品成本损失(50%可挽回折价)；第二项=逆向物流单均$1.5'),
  ('PM-008','税费','税费=月GMV×税费率','MLMX税费含进口关税与平台代扣VAT分摊'),
  ('PM-009','贡献利润','贡献利润=GMV-佣金-支付费-履约-商品成本-营销-退货损耗-税费','贡献利润率=贡献利润/GMV(分母=月GMV)'),
  ('PM-010','结论分级','贡献利润率≥18%且ROAS≥2.5→优先投入；贡献利润率≥10%且ROAS≥1.5(未达优先)→维持优化；贡献利润率<10%或ROAS<1.5→整改评估','ROAS=贡献利润/营销投放(分母=月营销费用)；整改评估须给降本或退出建议')],
 [12,16,64,58])
wb.save(f'{ATT}/附件04_盈利测算规则PM001-010.xlsx')

# ================= 附件05 风险与敏感性参数 =================
wb=Workbook(); wb.remove(wb.active)
sheet(wb,'敏感性与风险',
 ['敏感性项','冲击口径','参数值','说明'],
 [('汇率波动','USD计价采购成本变动','±3%','成本按USD结算，人民币贬值3%→商品成本+3%'),
  ('退货率波动','退货率绝对值变动','±2个百分点','按PM-007公式重算退货损耗'),
  ('广告成本波动','营销费率变动','±2个百分点','广告竞价上涨情景'),
  ('库存跌价','大件/季节品跌价','成本率+2个百分点','滞销库存计提'),
  ('渠道政策','佣金率/活动摊销','佣金率+1个百分点','平台年度调费风险')],
 [18,24,24,62])
wb.save(f'{ATT}/附件05_敏感性与风险参数.xlsx')

# ================= 计算 =================
# 逐渠道计算（退货率从CH取）
def channel_calc(c,n,ccy,g,a,o,r):
    comm,pay,ful,cost,mkt,tax=FEE[c]
    commission=g*comm; payment=g*pay; fulfill=o*ful; cogs=g*cost; mktfee=g*mkt; taxfee=g*tax
    retloss=g*r*cost*0.5+o*r*1.5
    profit=g-commission-payment-fulfill-cogs-mktfee-retloss-taxfee
    margin=profit/g; roas=profit/mktfee if mktfee else float('inf')
    verdict='优先投入' if (margin>=0.18 and roas>=2.5) else ('维持优化' if (margin>=0.10 and roas>=1.5) else '整改评估')
    payback=[x[7] for x in CH if x[0]==c][0]
    days=INVENTORY_DAYS+payback-SUPPLIER_TERMS
    fund=g/30*max(days,0)
    return dict(code=c,name=n,ccy=ccy,gmv=g,asp=a,orders=o,ret=r,payback=payback,
        commission=commission,payment=payment,fulfill=fulfill,cogs=cogs,mkt=mktfee,retloss=retloss,tax=taxfee,
        profit=profit,margin=margin,roas=roas,verdict=verdict,fund=fund,days=days)

RES=[channel_calc(*row[:7]) for row in CH]

# ================= deliverable =================
wb3=Workbook(); wb3.remove(wb3.active)
# Sheet1 渠道月度利润总表
sheet(wb3,'渠道月度利润总表',
 ['渠道','月GMV(USD)','佣金','支付费','履约费','商品成本','营销投放','退货损耗','税费','贡献利润','贡献利润率','ROAS','结论'],
 [(r['name'],r['gmv'],round(r['commission']),round(r['payment']),round(r['fulfill']),round(r['cogs']),round(r['mkt']),round(r['retloss']),round(r['tax']),round(r['profit']),f"{r['margin']*100:.1f}%",round(r['roas'],2),r['verdict']) for r in RES]
 +[['合计',sum(r['gmv'] for r in RES)]+[sum(round(r[k]) for r in RES) for k in ['commission','payment','fulfill','cogs','mkt','retloss','tax']]+[sum(round(r['profit']) for r in RES)],'', '','','','','','','','','',''],[24,14,11,10,10,11,11,11,10,13,13,9,12])
# Sheet2 结论与建议
sheet(wb3,'结论与建议',['渠道','结论','核心依据','建议动作'],
 [(r['name'],r['verdict'],f"贡献利润率{r['margin']*100:.1f}%(分母=月GMV{r['gmv']:,}USD)/ROAS{r['roas']:.2f}(分母=月营销{r['mkt']:,.0f}USD)",
   {'优先投入':'维持现有投放并申请预算扩容，优先补库存与广告位',
    '维持优化':'压缩低效广告SKU占比，优化定价与包裹结构后复评',
    '整改评估':'启动降本整改：调佣金活动/换履约模式/砍SKU；90天内复测，仍不达标则退出'}[r['verdict']]) for r in RES],
 [24,12,62,62])
# Sheet3 资金占用
sheet(wb3,'资金占用测算',
 ['渠道','月GMV(USD)','库存天数','回款天数','账期天数','占用天数','资金占用(USD)','回款天数来源'],
 [(r['name'],r['gmv'],INVENTORY_DAYS,r['payback'],SUPPLIER_TERMS,r['days'],round(r['fund']),f"附件01渠道假设") for r in RES],
 [24,14,11,11,11,12,16,22])
# Sheet4 敏感性
sens=[]
for r in RES:
    # 汇率-3%: cogs+3%
    p_fx=r['profit']-r['gmv']*FEE[r['code']][3]*0.03
    # 退货率+2pct
    rl2=r['gmv']*(r['ret']+0.02)*FEE[r['code']][3]*0.5+r['orders']*(r['ret']+0.02)*1.5
    p_ret=r['profit']-(rl2-r['retloss'])
    # 营销费率+2pct
    p_mkt=r['profit']-r['gmv']*0.02
    sens.append([r['name'],f"{(p_fx/r['gmv'])*100:.1f}%",f"{(p_ret/r['gmv'])*100:.1f}%",f"{(p_mkt/r['gmv'])*100:.1f}%"])
sheet(wb3,'敏感性分析',
 ['渠道','汇率成本+3%后利润率','退货率+2pct后利润率','营销费率+2pct后利润率'],
 sens+[['说明','三情景均在基准假设上单变量冲击；利润率分母均为月GMV','','']],
 [24,28,28,30])
wb3.save(f'{DEL}/渠道盈利模型测算表.xlsx')

# ================= derived.json =================
json.dump(dict(RES=RES,sens=sens,INVENTORY_DAYS=INVENTORY_DAYS,SUPPLIER_TERMS=SUPPLIER_TERMS,
    verdicts={r['name']:r['verdict'] for r in RES}),
    open(f'{TMP}/derived.json','w'),ensure_ascii=False,indent=1)

print('=== 复核 ===')
for r in RES:
    print(f"{r['name']}: GMV{r['gmv']} 贡献{r['profit']:,.0f} 利润率{r['margin']*100:.1f}% ROAS{r['roas']:.2f} → {r['verdict']} 资金占用{r['fund']:,.0f}(占用{r['days']}天)")
print('合计GMV',sum(r['gmv'] for r in RES),'合计贡献',sum(round(r['profit']) for r in RES))
