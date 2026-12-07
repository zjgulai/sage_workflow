#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7705057441758842643 · 关键客户销售工作流/提交客户报价审批
生成：
  attachments/附件01_报价审批规则与权限表.xlsx
  attachments/附件02_客户报价申请单_QT-2025-1101-007.xlsx
  attachments/附件03_B2B-EU-2026Q1价目表.xlsx
  attachments/附件04_客户档案与信用额度.xlsx
  attachments/附件05_汇率与费用参数.xlsx
  deliverables/报价审批单_QT-2025-1101-007.xlsx
  tmp/derived.json（全部 golden 数字）
基准日：2025-11-01
"""
import json, os
from pathlib import Path
from collections import OrderedDict
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

ROOT = Path('/Users/pray/project/xpert/answers/7705057441758842643')
ATT = ROOT / 'attachments'; DEL = ROOT / 'deliverables'; TMP = ROOT / 'tmp'
for d in (ATT, DEL, TMP): d.mkdir(parents=True, exist_ok=True)

EUR2USD = 1/0.91   # 1 EUR = 1/0.91 USD（FX锚点：EUR=0.91 USD/EUR）
DISC = 0.12        # 申请折扣率
CREDIT_LIMIT = 520_000.0
AR_OUTSTANDING = 120_000.0

# sku: (名称, EUR基准价, 季度MOQ, USD采购成本, 重量kg)
QUOTE_SKU = OrderedDict([
 ('NB-DB01', ('纸尿裤日用NB',      4.90, 5000, 3.2, 0.9)),
 ('NB-DB02', ('纸尿裤夜用NB+',     5.90, 4000, 3.8, 1.0)),
 ('NB-Pull', ('拉拉裤NB',          6.40, 3000, 4.1, 1.0)),
 ('FW-80',   ('婴儿湿巾80抽',      2.50, 8000, 1.1, 0.35)),
 ('BF-150',  ('防胀气奶瓶150ml',   4.50, 2000, 2.4, 0.25)),
 ('BF-250',  ('防胀气奶瓶250ml',   5.00, 2000, 2.8, 0.3)),
 ('SC-250',  ('吸管杯250ml',       6.40, 1500, 3.2, 0.3)),
 ('BS-4P',   ('婴儿床品4件套',    20.00, 1000, 11.0, 1.1)),
 ('MP-60',   ('隔尿床笠60×80',     5.50, 1500, 2.8, 0.5)),
 ('BS-300',  ('二类婴儿洗发沐浴',  4.50, 2000, 2.2, 0.4)),
 ('CM-50',   ('护臀膏50ml',        4.00, 2000, 1.6, 0.15)),
 ('TK-100',  ('早教积木100pcs',   13.00,  800, 6.5, 0.8)),
 ('CM-90',   ('护脊婴儿床垫90×190',58.00,  300, 38.0, 7.5)),
 ('BB-1000', ('轻便婴儿车',      115.00,  150, 86.0, 9.8)),
])
# 申请数量（件）
REQ_QTY = {
 'NB-DB01':15000,'NB-DB02':10000,'NB-Pull':8000,'FW-80':20000,
 'BF-150':6000,'BF-250':4000,'SC-250':1200,'BS-4P':2500,'MP-60':4000,
 'BS-300':5000,'CM-50':6000,'TK-100':500,'CM-90':800,'BB-1000':300,
}

# ============ 核验计算 ============
def r2(x): return round(x+1e-9, 2)

lines=[]
for sku,(name,eur,moq,cost,wt) in QUOTE_SKU.items():
    qty = REQ_QTY[sku]
    disc_price = r2(eur*(1-DISC))          # 折后EUR单价
    amt_eur = r2(qty*disc_price)
    unit_usd = disc_price*EUR2USD
    amt_usd = amt_eur*EUR2USD
    margin = (unit_usd-cost)/unit_usd
    # 行级核验
    issues=[]
    if qty < moq: issues.append('MOQ')
    if margin < 0.30: issues.append('MARGIN')
    verdict = '剔除' if issues else '有效'
    lines.append(dict(sku=sku,name=name,qty=qty,eur=eur,moq=moq,cost=cost,wt=wt,
        disc_price=disc_price,amt_eur=amt_eur,unit_usd=unit_usd,amt_usd=amt_usd,
        margin=margin,issues=issues,verdict=verdict))

valid = [l for l in lines if l['verdict']=='有效']
invalid = [l for l in lines if l['verdict']=='剔除']
tot_amt_eur_all = sum(l['amt_eur'] for l in lines)
tot_amt_usd_all = sum(l['amt_usd'] for l in lines)
valid_amt_eur = sum(l['amt_eur'] for l in valid)
valid_amt_usd = sum(l['amt_usd'] for l in valid)
exposure = AR_OUTSTANDING + valid_amt_usd
over_limit = exposure - CREDIT_LIMIT
over_pct = over_limit/CREDIT_LIMIT

print('valid lines:', len(valid), 'invalid:', len(invalid))
for l in lines:
    print(f"  {l['sku']:9} qty={l['qty']:>6} discEUR={l['disc_price']:>7} amtEUR={l['amt_eur']:>10} "
          f"unitUSD={l['unit_usd']:>8.4f} margin={l['margin']*100:5.2f}% {l['issues']} {l['verdict']}")
print(f"valid_amt_eur={valid_amt_eur} valid_amt_usd={valid_amt_usd:.2f}")
print(f"exposure={exposure:.2f} limit={CREDIT_LIMIT} over={over_limit:.2f} ({over_pct*100:.2f}%)")

# ============ 写附件 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78')
HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13)
NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4)
WRAP = Alignment(wrap_text=True, vertical='top')

def style_sheet(ws, headers, rows_data, widths, title, notes=None):
    r = 1
    ws.cell(r,1,title).font = TITLE_FONT
    r += 1
    if notes:
        for n in notes:
            ws.cell(r,1,n).font = NOTE_FONT
            r += 1
        r += 1
    for j,h in enumerate(headers,1):
        c = ws.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
    r += 1
    for row in rows_data:
        for j,v in enumerate(row,1):
            c = ws.cell(r,j,v); c.border=THIN; c.alignment=WRAP
            if isinstance(v,float): c.number_format='#,##0.00'
            elif isinstance(v,int) and abs(v)>=1000: c.number_format='#,##0'
        r += 1
    for j,w in enumerate(widths,1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = 'A4'

# ---- 附件01 规则与权限 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title='审批规则与权限'
hdr=['规则编号','规则名称','规则内容']
rules=[
 ('QR-001','报价有效期','报价有效期自提交日起≤30天；本申请单填写45天，超出上限须调整为30天'),
 ('QR-002','折扣权限','折扣率权限：销售经理≤8%、销售总监≤15%、销售副总裁≤20%；超出申请人权限的折扣须由有权限的上级会签后方可生效。本申请单申请折扣率12%，申请人=销售经理，须提交销售总监会签（总监权限≤15%可覆盖）'),
 ('QR-003','账期权限','账期权限：≤Net 30销售经理可批；Net 45须销售总监批准；>Net 45（含Net 60）不予批准，须调整至Net 45。本申请单申请Net 60，须调整为Net 45'),
 ('QR-004','报价毛利底线','逐行核验折后毛利率：折后EUR单价=价目表EUR基准价×(1-申请折扣率)；折后USD单价=折后EUR单价÷0.91；毛利率=(折后USD单价-USD采购成本)÷折后USD单价，必须≥30%；不满足的行剔除出报价'),
 ('QR-005','起订量MOQ','逐行核验申请数量≥该SKU季度MOQ（附件03）；低于MOQ的行剔除出报价'),
 ('QR-006','折扣上限约束','申请折扣率不得超过15%（销售总监权限上限）；12%≤15%在可批范围内，但因超销售经理权限须会签'),
 ('QR-007','信用额度校验','信用敞口=在途应收+本报价有效行折后总额(USD)；敞口≤信用额度→通过；敞口超出额度但超出额≤额度10%→有条件通过（超出部分须100%预付）；超出额>额度10%→驳回。客户额度与在途应收见附件04'),
 ('QR-008','币种与贸易条款','报价币种EUR；贸易条款DAP杜塞尔多夫DC（卖方承担运费至目的地，进口关税与VAT由买方承担）；USD采购成本与信用敞口按附件05汇率折算'),
 ('QR-009','审批结论类型','综合结论三类：①通过=全部核验通过且无会签需求；②有条件通过=存在可修复项（条款调整/权限会签/剔除行/超额预付），修复后生效；③驳回=存在不可修复硬伤（毛利底线全单不成立、信用超限>10%额度、客户资质失效）。一单存在多项问题时按QR-007~008逐项处理后给出综合结论'),
]
style_sheet(ws,hdr,rules,[10,20,110],
 '棉朵BloomBaby · 关键客户销售工作流 · 附件01 报价审批规则与权限表（QR-001~009，2025-10-31版）',
 notes=['说明：以上QR-001~009为本次报价审批的唯一判定依据；审批基准日2025-11-01；审批对象=报价单QT-2025-1101-007。'])

ws2 = wb.create_sheet('审批权限矩阵')
hdr2=['角色','折扣率权限','账期权限','审批权限说明']
perm=[
 ('销售经理','≤8%','≤Net 30','单笔报价可独立审批'),
 ('销售总监','≤15%','≤Net 45','可会签经理权限外折扣、批准Net 45账期'),
 ('销售副总裁','≤20%','—','折扣权限上限20%，账期不在其权限'),
 ('财务法务部','—','—','信用额度与超限预付条款复核'),
]
style_sheet(ws2,hdr2,perm,[14,14,16,50],
 '棉朵BloomBaby · 报价审批权限矩阵（2026财年版）',
 notes=['说明：权限矩阵与QR-002/QR-003配合使用；会签=上级在审批单上加签确认。'])
wb.save(ATT/'附件01_报价审批规则与权限表.xlsx')

# ---- 附件02 报价申请单 ----
wb = openpyxl.Workbook()
ws = wb.active; ws.title='报价申请单'
hdr=['项目','内容']
hdrdata=[
 ('报价单号','QT-2025-1101-007'),
 ('客户','Kleiner Bärchen Baby GmbH（德国杜塞尔多夫，38家门店）'),
 ('提交日期','2025-11-01'),
 ('申请人','销售经理 Jonas Weber（欧洲区域办公室）'),
 ('报价币种','EUR'),
 ('贸易条款','DAP杜塞尔多夫DC（进口关税与VAT买方承担）'),
 ('交期要求','2026-01-15起分批交货，Q1内交完'),
 ('申请折扣率','12%（对B2B-EU价目表基准价）'),
 ('申请账期','Net 60'),
 ('申请有效期','45天'),
 ('订单性质','Q1 2026季度补货订单（框架协议项下）'),
]
style_sheet(ws,hdr,hdrdata,[16,100],
 '棉朵BloomBaby · 客户报价申请单 QT-2025-1101-007（提交日2025-11-01）',
 notes=['说明：本单为客户Kleiner Bärchen Baby GmbH的Q1 2026补货报价申请；折扣率与账期为申请条款，须按附件01规则审批。'])
ws2 = wb.create_sheet('SKU申请明细')
hdr2=['行号','SKU编码','商品名称','申请数量(件)','备注']
data2=[]
for i,(sku,(name,eur,moq,cost,wt)) in enumerate(QUOTE_SKU.items(),1):
    note='常规补货'
    if sku in ('SC-250','TK-100'): note='客户清仓带货需求，数量较小'
    if sku=='BB-1000': note='门店形象款，客户重点关注'
    if sku=='CM-90': note='床垫升级款替换旧型号'
    data2.append([i,sku,name,REQ_QTY[sku],note])
style_sheet(ws2,hdr2,data2,[6,10,24,14,26],
 '棉朵BloomBaby · 报价申请SKU明细（14行，合计申请数量按行列示）',
 notes=['口径说明：①申请数量为客户Q1 2026季度补货需求；②单价未在申请单列示，按申请折扣率12%对附件03价目表基准价折算；③备注为客户销售代表填写的业务说明，不构成审批依据。'])
wb.save(ATT/'附件02_客户报价申请单_QT-2025-1101-007.xlsx')

# ---- 附件03 B2B-EU价目表 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title='B2B-EU价目表'
hdr=['SKU编码','商品名称','B2B-EU基准价(EUR)','季度MOQ(件)','单件重量(kg)','适用市场','备注']
data=[[sku,name,eur,moq,wt,'EU（DE/FR/NL/BE）',''] for sku,(name,eur,moq,cost,wt) in QUOTE_SKU.items()]
style_sheet(ws,hdr,data,[10,24,16,14,12,18,8],
 '棉朵BloomBaby · B2B-EU-2026Q1价目表（欧洲B2B客户专用，2026-01-01生效）',
 notes=['口径说明：①EUR基准价为未含折扣的档案价，折后价=基准价×(1-申请折扣率)；②季度MOQ为单店单季度最低起订量；③USD采购成本见附件01核验用（不在价目表展示口径内，见附件01规则QR-004）；④本价目表适用于欧洲B2B框架客户。'])
wb.save(ATT/'附件03_B2B-EU-2026Q1价目表.xlsx')

# ---- 附件04 客户档案与信用 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title='客户档案与信用'
hdr=['项目','内容']
prof=[
 ('客户名称','Kleiner Bärchen Baby GmbH'),
 ('总部','德国杜塞尔多夫（Düsseldorf）'),
 ('门店规模','38家门店：北威州20家、巴伐利亚州10家、其他州8家'),
 ('业态','社区型母婴零售连锁，主营0-6岁婴幼儿用品'),
 ('合作状态','框架协议客户（2024-03签约），2025年Q3起稳定复购'),
 ('历史采购','2025年1-9月累计采购额约EUR 620,000（折后口径）'),
 ('信用评级','A（2025-10月度评级）'),
 ('信用额度','520,000 USD（集团授信，含全部渠道敞口）'),
 ('在途应收','120,000 USD（截至2025-10-31未到期应收）'),
 ('逾期记录','无逾期记录；2025-08一单因物流延误账期顺延15天已结清'),
 ('付款记录','历史账期执行良好，平均实际回款天数Net 38'),
 ('本次报价背景','Q1 2026季度补货，客户希望锁定12%框架折扣与Net 60账期'),
]
style_sheet(ws,hdr,prof,[16,110],
 '棉朵BloomBaby · 客户档案与信用额度（Kleiner Bärchen Baby，更新日2025-10-31）',
 notes=['说明：信用额度为集团授信口径（USD），含Amazon VC与B2B渠道全部敞口；在途应收为截至2025-10-31未到期应收USD。'])
wb.save(ATT/'附件04_客户档案与信用额度.xlsx')

# ---- 附件05 汇率与费用参数 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title='汇率与费用参数'
hdr=['项目','数值','口径说明']
fx=[
 ('EUR/USD汇率','0.91','1 USD = 0.91 EUR；EUR金额÷0.91=USD金额（2025-10均值锚点）'),
 ('USD/CNY汇率','7.10','仅供参考，审批以USD口径'),
 ('EUR/CNY汇率','7.80','仅供参考'),
 ('信用敞口币种','USD','在途应收与额度均为USD，EUR报价须先折算'),
 ('折算精度','保留2位小数','折后单价/金额先按EUR保留2位小数，再折USD保留2位小数'),
 ('关税与VAT','买方承担','DAP条款下进口关税与VAT由买方承担，不计入我方报价'),
 ('国际运费','卖方承担','DAP杜塞尔多夫DC含国际运费，不另行收取'),
 ('汇率锁定','未锁定','本报价按2025-10均值执行；合同签署时可协商锁定期'),
]
style_sheet(ws,hdr,fx,[18,16,80],
 '棉朵BloomBaby · 汇率与费用参数（2025-10锚点）',
 notes=['说明：本表为报价审批的计价与折算唯一参数来源；与BRAND_BIBLE汇率锚点一致。'])
wb.save(ATT/'附件05_汇率与费用参数.xlsx')

# ============ deliverable ============
wb = openpyxl.Workbook()
verdict = '有条件通过'
ws = wb.active; ws.title='审批结论总览'
rows=[['棉朵BloomBaby · 报价审批单 QT-2025-1101-007（审批基准日2025-11-01）'],
 [],
 ['综合结论',f'{verdict}（QR-009：存在可修复项，修复后生效）'],
 ['审批对象','Kleiner Bärchen Baby GmbH Q1 2026补货报价（14行SKU）'],
 ['有效行','11行（剔除3行：SC-250/TK-100低于MOQ、BB-1000折后毛利<30%）'],
 ['有效行金额',f'EUR {valid_amt_eur:,.2f} / USD {valid_amt_usd:,.2f}'],
 ['信用核验',f'敞口{exposure:,.2f} USD > 额度520,000 USD，超出{over_limit:,.2f}（占额度{over_pct*100:.1f}%≤10%）→超额部分须100%预付'],
 ['条款调整','折扣12%超经理权限→总监会签；账期Net 60→Net 45；有效期45天→30天'],
 ['审批路径','销售经理提交→销售总监会签（折扣）→财务法务部复核（信用预付）→生效'],
]
for row in rows: ws.append(row)
ws.column_dimensions['A'].width=18; ws.column_dimensions['B'].width=120
for row in ws.iter_rows():
    for c in row: c.alignment=WRAP

# Sheet2 条款核验
ws2 = wb.create_sheet('条款核验')
hdr2=['核验项','申请内容','规则依据','核验结果','处理要求']
clause=[
 ('折扣率','12%','QR-002/QR-006：经理≤8%、总监≤15%', '超经理权限、总监可覆盖','提交销售总监会签'),
 ('账期','Net 60','QR-003：>Net45不予批准','超上限','调整为Net 45'),
 ('有效期','45天','QR-001：≤30天','超上限','调整为30天'),
 ('币种/条款','EUR / DAP杜塞尔多夫DC','QR-008','符合','无调整'),
 ('信用敞口',f'在途120,000+有效行USD {valid_amt_usd:,.2f}','QR-007：额度520,000',f'敞口{exposure:,.2f}超限{over_limit:,.2f}({over_pct*100:.1f}%)','超额部分100%预付'),
]
style_sheet(ws2,hdr2,clause,[12,30,44,30,30],
 '棉朵BloomBaby · 报价条款核验（QT-2025-1101-007）',
 notes=[f'口径说明：信用敞口=在途应收120,000 USD+有效行折后总额USD {valid_amt_usd:,.2f}={exposure:,.2f}；超出额={over_limit:,.2f}，占额度{over_pct*100:.1f}%。'])

# Sheet3 SKU行级核验
ws3 = wb.create_sheet('SKU行级核验')
hdr3=['行号','SKU编码','商品名称','申请数量','季度MOQ','折后EUR单价','折后EUR金额','折后USD单价','折后USD金额','折后毛利率','核验结果','剔除原因']
data3=[]
for i,l in enumerate(lines,1):
    reason='；'.join(('低于MOQ' if 'MOQ' in l['issues'] else '')+('；' if len(l['issues'])>1 else '')+('折后毛利率<30%' if 'MARGIN' in l['issues'] else ''))
    data3.append([i,l['sku'],l['name'],l['qty'],l['moq'],l['disc_price'],l['amt_eur'],
                  f"{l['unit_usd']:.4f}",f"{l['amt_usd']:.2f}",f"{l['margin']*100:.2f}%",
                  l['verdict'],reason])
style_sheet(ws3,hdr3,data3,[6,10,24,10,10,12,14,12,14,12,10,24],
 '棉朵BloomBaby · 报价SKU行级核验（14行申请→11行有效）',
 notes=['口径说明：①折后EUR单价=价目表EUR基准价×0.88（12%折扣）；②折后USD单价=折后EUR单价÷0.91；③毛利率=(折后USD单价-USD采购成本)÷折后USD单价，底线30%（QR-004）；④MOQ与毛利任一不满足即剔除（QR-004/QR-005）。'])

# Sheet4 金额汇总
ws4 = wb.create_sheet('金额汇总')
rows4=[['项目','EUR','USD','口径'],
 ['申请总额（14行全量）',f"{tot_amt_eur_all:,.2f}",f"{tot_amt_usd_all:,.2f}",'Σ14行申请数量×折后EUR单价；USD=EUR÷0.91'],
 ['剔除行金额（3行）',f"{tot_amt_eur_all-valid_amt_eur:,.2f}",f"{tot_amt_usd_all-valid_amt_usd:,.2f}",'SC-250+TK-100+BB-1000'],
 ['有效行金额（11行）',f"{valid_amt_eur:,.2f}",f"{valid_amt_usd:,.2f}",'本报价可成交金额'],
 ['在途应收', '—', f"{AR_OUTSTANDING:,.2f}",'截至2025-10-31未到期应收USD'],
 ['信用敞口', '—', f"{exposure:,.2f}",'=在途应收+有效行USD总额'],
 ['信用额度', '—', f"{CREDIT_LIMIT:,.2f}",'集团授信USD'],
 ['超出额度', '—', f"{over_limit:,.2f}", f'=敞口-额度；占额度{over_pct*100:.1f}%'],
 ['预付要求', '—', f"{over_limit:,.2f}",'超出部分100%预付（QR-007）'],
]
for row in rows4: ws4.append(row)
ws4.column_dimensions['A'].width=22; ws4.column_dimensions['B'].width=16; ws4.column_dimensions['C'].width=16; ws4.column_dimensions['D'].width=60
for row in ws4.iter_rows():
    for c in row: c.alignment=WRAP

# Sheet5 审批路径与条件
ws5 = wb.create_sheet('审批路径与条件')
rows5=[['步骤','角色','动作','条件'],
 ['1','销售经理 Jonas Weber','确认条款调整（Net45/30天）并接受3行剔除','调整后重新提交'],
 ['2','销售总监','会签12%折扣率（≤15%权限内）','会签通过后进入财务复核'],
 ['3','财务法务部','复核信用敞口与预付安排',f'超额{over_limit:,.2f} USD须100%预付'],
 ['4','系统生效','报价单生效，有效期30天（至2025-12-01）','客户签署确认'],
 [],
 ['生效条件汇总',f'①折扣12%经总监会签；②账期调整Net 45；③有效期调整30天；④剔除SC-250/TK-100（MOQ）与BB-1000（毛利）；⑤超额预付{over_limit:,.2f} USD'],
]
for row in rows5: ws5.append(row)
ws5.column_dimensions['A'].width=10; ws5.column_dimensions['B'].width=16; ws5.column_dimensions['C'].width=50; ws5.column_dimensions['D'].width=50
for row in ws5.iter_rows():
    for c in row: c.alignment=WRAP
wb.save(DEL/'报价审批单_QT-2025-1101-007.xlsx')

# ============ derived.json ============
out = dict(
    valid_n=len(valid), invalid_n=len(invalid),
    valid_amt_eur=valid_amt_eur, valid_amt_usd=valid_amt_usd,
    tot_amt_eur_all=tot_amt_eur_all, tot_amt_usd_all=tot_amt_usd_all,
    exposure=exposure, over_limit=over_limit, over_pct=over_pct,
    drop_skus=[l['sku'] for l in invalid],
    drop_reasons={l['sku']:l['issues'] for l in invalid},
    lines=lines,
)
json.dump(out, open(TMP/'derived.json','w'), ensure_ascii=False, indent=1)
print('FILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:',f)
print(' del:',os.listdir(DEL))
