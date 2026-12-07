#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# 任务 7705056972722523939 —— 交付物《跨境商品税费配置表》生成
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
from wave03_master import COMMERCIAL, markets_of, load_hs
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

ROOT = '/Users/pray/project/xpert/answers/7705056972722523939'
DEL = os.path.join(ROOT, 'deliverables')
HS = load_hs()
D = json.load(open(os.path.join(ROOT,'tmp','derived.json')))
ROWS = D['rows']

HDR_FILL = PatternFill('solid', fgColor='1F4E78'); HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
SEC_FILL = PatternFill('solid', fgColor='DDEBF7')
THIN = Border(*[Side(style='thin', color='B0B0B0')]*4)
WRAP = Alignment(wrap_text=True, vertical='top'); CTR = Alignment(horizontal='center', vertical='center', wrap_text=True)

def sheet_write(ws, rows, widths=None):
    for r in rows: ws.append(r)
    for row in ws.iter_rows():
        for c in row:
            c.alignment = WRAP; c.border = THIN
            if isinstance(c.value,(int,float)) and not isinstance(c.value,bool): c.number_format='#,##0.00'
    if widths:
        for i,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=w
    for c in ws[1]:
        c.fill=HDR_FILL; c.font=HDR_FONT; c.alignment=CTR

def style_title(ws,title,ncols):
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=ncols)
    c=ws.cell(1,1,title); c.font=Font(bold=True,size=12); c.alignment=Alignment(vertical='center')
    ws.row_dimensions[1].height=24

# 错误说明表（E编号 → 字段/原值/正确值/规则）
ERR_META = {
 'NB-DB01|DE':  ('HS编码(8位)','9619.00.19','9619.00.11','HS归类结果：纸尿裤供婴儿使用归9619.00.11（子目"供婴儿使用的尿裤及尿布"），.19为"其他尿裤及尿布"'),
 'FW-80|MX':    ('VAT/IVA率%','0.0','16.0','TX-23：MX IVA标准税率16%，免税额度内亦须计征'),
 'AS-Wipe|US':  ('HS编码(8位)+关税率MFN%','3808.94.00 / 1.8','3304.99.00 / 0.0','化妆品载体湿巾按制剂归3304.99.00（US MFN Free）；3808.94为消毒剂编码误用'),
 'CM-50|DE':    ('HS编码(8位)+关税率MFN%','3401.30.00 / 6.5','3304.99.00 / 0.0','护臀膏为化妆品归3304.99.00（EU MFN 0%）；3401.30为盥洗制剂编码误用'),
 'TP-02|UK':    ('VAT/IVA率%','8.0','20.0','TX-22：UK VAT标准税率20%；8%为优惠税率误用'),
 'PT-03|UK':    ('渠道佣金率%','8.0','15.0','CH-03：Amazon UK母婴类目referral fee 15%'),
 'TK-100|MX':   ('渠道佣金率%','15.0','13.0','CH-04：ML玩具类目佣金档13%'),
 'BB-1000|MX':  ('关税率MFN%+是否超免税额度','3.4 / 否','15.0 / 是','8715.00.00 MX MFN 15%；FOB95>USD50超免税额度应计征关税14.25；3.4%为3924塑料制品US税率误植'),
 'FF-Mix|DE':   ('申报价值FOB(USD)','4.2','1.7','申报价值应为FOB离岸价1.7，4.2为零售价误填'),
 'MB-300|MX':   ('是否超免税额度','是','否','TX-04：申报价值50.00≤USD50免税额度（含边界），应判免税'),
 'BS-4P|UK':    ('VAT/IVA率%','7.0','20.0','TX-22：UK VAT标准税率20%'),
 'SW-60|MX':    ('渠道佣金率%','15.0','13.0','CH-04：ML玩具类目佣金档13%'),
 'BF-150|DE':   ('VAT/IVA率%','16.0','19.0','TX-21：DE VAT 19%；16%为MX IVA误植'),
 'BB-1100|DE':  ('是否超免税额度','否','是','TX-02：FOB178.00>EUR150≈USD164.79，超IOSS免税额度须判超限（8715 EU税率0%故关税仍为0）'),
 'HT-01|MX':    ('渠道佣金率%','13.0','15.0','CH-04：ML出行类目佣金档15%'),
}

wb = openpyxl.Workbook()

# Sheet1 口径说明
ws = wb.active; ws.title='口径说明'
style_title(ws,'跨境商品税费配置表 · 口径说明（配置基准日2025-11-01）',2)
for r in [
 ['项目','内容'],
 ['数据来源',f'附件01 SKU清单（{len(set(r["sku"] for r in ROWS))}个SKU×目标市场={len(ROWS)}行）、附件02目的国税费规则表、附件03渠道费用规则、附件04现有配置导出（含15处错误）'],
 ['计算口径','单件关税=申报价值FOB×MFN税率（仅当申报价值>免税额度）；单件VAT=(FOB+关税)×VAT率；免税额度内关税=0但VAT照计'],
 ['免税额度','US USD800/票；DE EUR150≈USD164.79；UK GBP135≈USD176.83；MX USD50/票（含边界）'],
 ['VAT口径','US无联邦进口VAT（销售税平台代收，不计入）；DE 19%、UK 20%、MX IVA 16%'],
 ['HS编码','沿用归类题结果（8位中国税号）；本次修正5处错码/错配'],
 ['汇率','USD/CNY 7.10、EUR/CNY 7.80、MXN/CNY 0.41、GBP/CNY 9.30（2025-10均值）'],
 ['佣金口径','示例佣金=建议零售价(USD)×佣金率；Amazon US/DE/UK=15%，ML MX分档13%/15%'],
 ['税率口径','MFN参考税率，不含协定税率/反倾销/Section301；正式申报以目的国最新税则为准'],
]: ws.append(r)
for row in ws.iter_rows():
    for c in row: c.alignment=WRAP; c.border=THIN
for i,w in enumerate([16,100],1): ws.column_dimensions[get_column_letter(i)].width=w
for c in ws[1]: c.fill=HDR_FILL; c.font=HDR_FONT; c.alignment=CTR

# Sheet2 配置明细
ws = wb.create_sheet('配置明细')
style_title(ws,f'跨境商品税费配置明细（{len(ROWS)}行 = {len(set(r["sku"] for r in ROWS))}个SKU×目标市场）',16)
rows=[['SKU编码','商品名称','品类','市场','渠道','HS编码(8位)','申报价值FOB(USD)','MFN关税率%','是否超免税额度','单件关税USD','VAT/IVA率%','单件VAT USD','税费合计USD','渠道佣金率%','示例佣金USD','核验状态']]
for r in ROWS:
    key=f"{r['sku']}|{r['mkt']}"
    st='正常' if key not in ERR_META else '已修正(E)'
    rows.append([r['sku'],HS[r['sku']]['name'],HS[r['sku']]['cat'],r['mkt'],r['channel'],r['hs8'],
                 r['fob'],r['duty_rate'],'是' if r['over'] else '否',r['duty'],r['vat_rate'],
                 r['vat'],r['total_tax'],r['comm_rate'],r['comm'],st])
sheet_write(ws,rows,[10,20,10,7,18,12,12,10,12,10,10,10,10,12,10,9])

# Sheet3 异常修正清单
ws = wb.create_sheet('异常修正清单')
style_title(ws,'现有配置导出错误核验与修正清单（15处）',7)
rows=[['错误编号','SKU编码','市场','错误字段','导出错误值','正确值','规则依据']]
for i,(key,meta) in enumerate(ERR_META.items(),1):
    sku,mkt=key.split('|')
    rows.append([f'E{i:02d}',sku,mkt,meta[0],meta[1],meta[2],meta[3]])
sheet_write(ws,rows,[9,10,7,18,26,26,70])

# Sheet4 分市场统计
ws = wb.create_sheet('分市场统计')
style_title(ws,'分市场税费配置统计（基准日2025-11-01）',8)
rows=[['市场','配置行数','SKU数','超免税额度行数','关税合计USD(逐件加总)','VAT合计USD(逐件加总)','佣金率区间','备注']]
from collections import defaultdict
agg=defaultdict(lambda:{'rows':0,'skus':set(),'over':0,'duty':0.0,'vat':0.0,'cr':set()})
for r in ROWS:
    a=agg[r['mkt']]; a['rows']+=1; a['skus'].add(r['sku']); a['over']+=1 if r['over'] else 0
    a['duty']+=r['duty']; a['vat']+=r['vat']; a['cr'].add(r['comm_rate'])
for m in ['US','DE','UK','MX']:
    a=agg[m]
    note={'US':'全部SKU FOB<USD800免税；VAT不适用','DE':'仅BB-1100超EUR150额度','UK':'仅BB-1100超GBP135额度','MX':'仅BB-1000超USD50额度计征关税14.25；MB-300为边界值判免税'}[m]
    rows.append([m,a['rows'],len(a['skus']),a['over'],round(a['duty'],2),round(a['vat'],2),
                 f"{min(a['cr'])}%~{max(a['cr'])}%",note])
rows.append(['合计',sum(a['rows'] for a in agg.values()),len(set(r['sku'] for r in ROWS)),
             sum(a['over'] for a in agg.values()),round(sum(a['duty'] for a in agg.values()),2),
             round(sum(a['vat'] for a in agg.values()),2),'—','—'])
sheet_write(ws,rows,[8,10,8,14,18,18,14,52])

# Sheet5 高风险提示
ws = wb.create_sheet('高风险提示')
style_title(ws,'税费配置高风险提示清单',4)
rows=[['风险项','涉及SKU/市场','说明','处理建议']]
for r in [
 ['超免税额度须计征','BB-1100/DE、BB-1100/UK','FOB178.00超DE EUR150(≈USD164.79)与UK GBP135(≈USD176.83)；8715税率0%故关税仍为0，但须保留超限判定记录','申报时按超限件处理，VAT计税基数=FOB+关税'],
 ['MX边界值','MB-300/MX','FOB50.00=USD50免税额度边界（含），判免税','维持免税判定；若申报价值上浮超50须改判'],
 ['食品类税率','FF-Apple/FF-Mix（仅US/DE）','20/21章食品MFN税率低且DE VAT 19%照计；MX未配置（NOM-243另核）','食品进口证件与税率以最新税则复核'],
 ['化妆品编码敏感','AS-Wipe/CM-50/SK-Lotion(3304.99.00)','易误套3401/3404编码导致EU/MX税率错误','编码以归类结果为准，变更须重新归类'],
 ['US销售税','全部US行','联邦层无VAT；各州销售税0-10.25%由平台代收','消费者税由Amazon代扣，本表不含'],
 ['Section301提示','全部中国原产US行','MFN口径未含301加征；清单适用商品不适用800美元免税','正式申报前按HTS+原产地核301清单'],
]: rows.append(r)
sheet_write(ws,rows,[18,32,60,44])

wb.save(os.path.join(DEL,'跨境商品税费配置表.xlsx'))
print('deliverable saved:', os.path.join(DEL,'跨境商品税费配置表.xlsx'))

# 汇总校验
n_err=len(ERR_META); n_rows=len(ROWS)
print('rows',n_rows,'errors',n_err)
from collections import Counter
print(Counter(r['mkt'] for r in ROWS))
