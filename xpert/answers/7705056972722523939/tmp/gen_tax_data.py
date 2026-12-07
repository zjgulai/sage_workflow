#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# 任务 7705056972722523939 配置跨境商品税费 —— 数据/附件/交付物生成脚本
# 产出：attachments/4份xlsx + deliverables/1份xlsx + tmp/derived.json
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
from wave03_master import COMMERCIAL, markets_of, load_hs
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

ROOT = '/Users/pray/project/xpert/answers/7705056972722523939'
ATT = os.path.join(ROOT, 'attachments'); DEL = os.path.join(ROOT, 'deliverables')
for d in (ATT, DEL): os.makedirs(d, exist_ok=True)

HDR_FILL = PatternFill('solid', fgColor='1F4E78'); HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
SEC_FILL = PatternFill('solid', fgColor='DDEBF7'); SEC_FONT = Font(bold=True, size=10)
THIN = Border(*[Side(style='thin', color='B0B0B0')]*4)
WRAP = Alignment(wrap_text=True, vertical='top'); CTR = Alignment(horizontal='center', vertical='center', wrap_text=True)

def sheet_write(ws, rows, widths=None):
    for r in rows: ws.append(r)
    for row in ws.iter_rows():
        for c in row:
            c.alignment = WRAP; c.border = THIN
    if widths:
        for i, w in enumerate(widths, 1): ws.column_dimensions[get_column_letter(i)].width = w
    for c in ws[1]:
        c.fill = HDR_FILL; c.font = HDR_FONT; c.alignment = CTR

def style_title(ws, title, ncols):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    c = ws.cell(1, 1, title); c.font = Font(bold=True, size=12); c.alignment = Alignment(vertical='center')
    ws.row_dimensions[1].height = 24

# ============ 任务SKU子集（26个） ============
SKUS = ['NB-DB01','NB-DB02','NB-Pull','FW-80','FW-San','AS-Wipe','BF-150','BF-Glass','BF-Nip',
        'FF-Apple','FF-Mix','BS-4P','CM-90','MP-60','SW-01','BB-1000','BB-1100','CS-200',
        'MB-300','HT-01','BS-300','CM-50','TP-02','PT-03','TK-100','TK-Xmas','SK-Lotion','SW-60']
HS = load_hs()

# BB-1100 申报价值抬至178（超DE €150/$164.79 与 UK £135/$175.50 免税额度，制造边界案例）
COMMERCIAL['BB-1100']['fob'] = 178.0

# ============ 税费规则 ============
# 汇率锚点 2025-10均值（BRAND_BIBLE）：USD/CNY 7.10, EUR/CNY 7.80, MXN/CNY 0.41；GBP/CNY 9.30（本任务口径）
FX = {'USD_CNY':7.10,'EUR_CNY':7.80,'MXN_CNY':0.41,'GBP_CNY':9.30}
EUR_USD = FX['EUR_CNY']/FX['USD_CNY']      # 1.098592
GBP_USD = FX['GBP_CNY']/FX['USD_CNY']      # 1.309859
DE_MIN = {'US':800.00, 'DE':round(150*EUR_USD,2), 'UK':round(135*GBP_USD,2), 'MX':50.00}
# DE: 150*1.098592=164.79 ; UK: 135*1.309859=176.83
print('de_min USD equiv:', DE_MIN)

VAT = {'US':0.0, 'DE':0.19, 'UK':0.20, 'MX':0.16}

# 关税率表 HS8 -> {US,DE,UK,MX} MFN%（与HS题税率提示口径一致；重叠编码沿用同值）
DUTY = {
 '9619.00.11': {'US':0.0,'DE':6.5,'UK':0.0,'MX':15.0},
 '3401.19.90': {'US':0.0,'DE':6.5,'UK':0.0,'MX':15.0},
 '3808.94.00': {'US':1.8,'DE':5.5,'UK':0.0,'MX':15.0},
 '3304.99.00': {'US':0.0,'DE':0.0,'UK':0.0,'MX':15.0},
 '3924.10.00': {'US':3.4,'DE':6.5,'UK':0.0,'MX':15.0},
 '3924.90.00': {'US':3.4,'DE':6.5,'UK':0.0,'MX':15.0},
 '7013.49.00': {'US':0.0,'DE':6.5,'UK':0.0,'MX':15.0},
 '2007.10.00': {'US':0.0,'DE':0.0,'UK':0.0,'MX':10.0},
 '2104.20.00': {'US':0.0,'DE':0.0,'UK':0.0,'MX':10.0},
 '6302.21.90': {'US':11.0,'DE':6.5,'UK':0.0,'MX':15.0},
 '9404.21.90': {'US':4.3,'DE':0.0,'UK':0.0,'MX':15.0},
 '6307.90.90': {'US':6.3,'DE':6.5,'UK':0.0,'MX':15.0},
 '6209.20.00': {'US':11.4,'DE':12.0,'UK':0.0,'MX':15.0},
 '8715.00.00': {'US':0.0,'DE':0.0,'UK':0.0,'MX':15.0},
 '9401.80.90': {'US':0.0,'DE':0.0,'UK':0.0,'MX':15.0},
 '9404.90.90': {'US':0.0,'DE':0.0,'UK':0.0,'MX':15.0},
 '3401.30.00': {'US':0.0,'DE':6.5,'UK':0.0,'MX':15.0},
 '9025.19.90': {'US':0.0,'DE':1.7,'UK':0.0,'MX':15.0},
 '8516.79.90': {'US':2.4,'DE':1.6,'UK':0.0,'MX':15.0},
 '9503.00.40': {'US':0.0,'DE':4.7,'UK':0.0,'MX':15.0},
 '9503.00.89': {'US':0.0,'DE':4.7,'UK':0.0,'MX':15.0},
}

CHANNEL = {'US':'Amazon US','DE':'Amazon DE','UK':'Amazon UK','MX':'Mercado Libre MX'}
# 渠道佣金率（基数=建议零售价USD折算；实际以当地成交价结算为准）
def comm_rate(sku, mkt):
    if mkt in ('US','DE','UK'): return 0.15
    cat = HS[sku]['cat']
    if cat in ('尿裤湿巾','喂养器具','洗护护肤','玩具'): return 0.13
    if cat in ('睡眠家居','出行','健康监测','电器'): return 0.15
    return 0.15

# ============ 正确配置计算 ============
def compute(sku, mkt):
    hs8 = HS[sku]['hs8']; fob = COMMERCIAL[sku]['fob']; price = COMMERCIAL[sku]['price']
    rate = DUTY[hs8][mkt]/100.0
    over = fob > DE_MIN[mkt]
    duty = round(fob*rate,2) if over else 0.0
    vat = round((fob+duty)*VAT[mkt],2)
    cr = comm_rate(sku, mkt)
    comm = round(price*cr,2)
    return dict(sku=sku, hs8=hs8, mkt=mkt, channel=CHANNEL[mkt], fob=fob, price=price,
                duty_rate=DUTY[hs8][mkt], over=over, duty=duty, vat_rate=VAT[mkt]*100,
                vat=vat, comm_rate=cr*100, comm=comm, total_tax=round(duty+vat,2))

ROWS = []
for sku in SKUS:
    for m in markets_of(sku):
        ROWS.append(compute(sku, m))
print('config rows:', len(ROWS))

# ============ 附件01 SKU清单 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = 'SKU清单'
style_title(ws, '棉朵BloomBaby · 待配置税费SKU清单（基准日2025-11-01，HS编码沿用归类结果）', 10)
rows = [['SKU编码','商品名称','品类','HS编码(8位)','申报价值FOB(USD)','建议零售价(USD)','单件重量(kg)','目标市场','销售渠道','备注']]
for sku in SKUS:
    c = COMMERCIAL[sku]; hs8 = HS[sku]['hs8']
    mkts = '+'.join(markets_of(sku))
    ch = '；'.join(sorted(set(CHANNEL[m] for m in markets_of(sku))))
    note = ''
    if sku == 'BB-1100': note = '申报价值超DE/UK免税额度，须计征关税'
    if sku == 'MB-300': note = 'MX申报价值=免税额度边界值'
    if sku in ('FF-Apple','FF-Mix'): note = '辅食食品，暂不发墨西哥（NOM-243进口要求另核）'
    if sku == 'CS-200': note = '仅发US（FMVSS 213认证口径）'
    if sku == 'FW-San': note = '含消毒宣称，EPA/FIFRA口径，仅发US'
    rows.append([sku, HS[sku]['name'], HS[sku]['cat'], hs8, c['fob'], c['price'], c['wt'], mkts, ch, note])
sheet_write(ws, rows, [10,22,10,12,12,12,10,14,26,34])
ws2 = wb.create_sheet('口径说明')
style_title(ws2, '数据口径说明', 2)
for r in [
 ['项目','说明'],
 ['HS编码','沿用《跨境商品HS编码归类与申报要素表》归类结果（任务7705056243433606921），8位中国税号为申报口径'],
 ['申报价值FOB','单件离岸申报价值（USD），为关税与VAT计税基数；不含国际运费保险'],
 ['目标市场','US=Amazon US；DE/UK=Amazon欧洲站；MX=Mercado Libre墨西哥站；EU在附件中展开为DE+UK两个市场分别配置'],
 ['汇率','USD/CNY 7.10、EUR/CNY 7.80、MXN/CNY 0.41、GBP/CNY 9.30（2025-10均值，本任务口径）'],
 ['免税额度','US Section321：USD800/票；DE IOSS：EUR150≈USD164.79；UK：GBP135≈USD176.83；MX快件：USD50/票（含）'],
 ['VAT/IVA','US进口环节无联邦VAT（销售税由平台按州代收，不计入本表）；DE VAT 19%、UK VAT 20%、MX IVA 16%'],
 ['关税率','MFN参考税率（%），不含协定税率、反倾销税与Section301加征；正式申报以目的国最新税则为准'],
 ['渠道佣金','佣金率×建议零售价(USD)为示例佣金；实际以当地结算价（含/不含税口径见渠道合同）为准'],
]: ws2.append(r)
for row in ws2.iter_rows():
    for c in row: c.alignment = WRAP; c.border = THIN
for i,w in enumerate([14,90],1): ws2.column_dimensions[get_column_letter(i)].width = w
for c in ws2[1]: c.fill = HDR_FILL; c.font = HDR_FONT; c.alignment = CTR
wb.save(os.path.join(ATT,'附件01_待配置税费SKU清单.xlsx'))

# ============ 附件02 目的国税费规则表 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '免税额度与汇率'
style_title(ws, '目的国税费规则表 · 免税额度、汇率与VAT（规则编号 TX-xx）', 6)
rows = [['规则编号','市场','免税额度(当地货币)','折合USD','适用说明','VAT/IVA税率']]
for r in [
 ['TX-01','US(美国)','USD 800/票','800.00','Section 321低值免税；中国原产商品如涉Section301加征则不适用（301清单另表核定）；单次/单日口径简化为每票'],
 ['TX-02','DE(德国·EU IOSS)','EUR 150/票','164.79','IOSS申报下关税免征；进口VAT仍须缴纳（结算时按19%计）'],
 ['TX-03','UK(英国)','GBP 135/票','176.83','UKGT口径：≤£135仅缴VAT；超限额关税+VAT双征'],
 ['TX-04','MX(墨西哥)','USD 50/票（含）','50.00','快件免税额度：申报价值≤50美元免征关税；IVA 16%照常计征'],
]: rows.append(r)
rows.append(['汇率','USD/CNY','EUR/CNY','MXN/CNY','GBP/CNY','—'])
rows.append(['数值','7.10','7.80','0.41','9.30','2025-10均值；EUR/USD=1.0986，GBP/USD=1.3099'])
# 合并两段：先写规则行再写汇率行
sheet_write(ws, rows[:5], [10,16,16,12,52,14])
ws.append([])
for r in rows[5:]:
    ws.append(r)
ws3 = wb.create_sheet('关税率表')
style_title(ws3, 'MFN关税率表（HS8 → 目的国税率%，规则编号 TX-10起）', 6)
rows = [['HS编码(8位)','税则品名','US MFN%','DE(EU) MFN%','UK GT%','MX MFN%']]
names = {'9619.00.11':'纸尿裤等卫生护理用品','3401.19.90':'清洁型湿巾','3808.94.00':'零售包装消毒剂','3304.99.00':'化妆品护肤品',
 '3924.10.00':'塑料家用器皿','3924.90.00':'塑料制品其他','7013.49.00':'玻璃器皿','2007.10.00':'均化水果食品',
 '2104.20.00':'均化混合食品','6302.21.90':'棉制床品','9404.21.90':'泡沫塑料褥垫','6307.90.90':'纺织制成品',
 '6209.20.00':'棉制婴儿服装','8715.00.00':'婴儿车','9401.80.90':'其他坐具','9404.90.90':'其他寝具',
 '3401.30.00':'盥洗用制剂','9025.19.90':'体温计','8516.79.90':'电热器具','9503.00.40':'益智玩具','9503.00.89':'感统玩具'}
for hs8, d in DUTY.items():
    rows.append([hs8, names[hs8], d['US'], d['DE'], d['UK'], d['MX']])
rows.append(['注','食品类（20/21章）MX MFN按10%列示；正式申报以协定税率与目的国最新税则为准','','','',''])
sheet_write(ws3, rows, [12,20,10,12,10,10])
ws4 = wb.create_sheet('VAT说明')
style_title(ws4, '增值税/消费税口径（规则编号 TX-20起）', 3)
for r in [
 ['规则编号','市场','口径','说明'],
 ['TX-20','US','无联邦进口VAT','美国进口环节无VAT；销售税由Amazon按买家所在州代收（Marketplace Facilitator），不进入本表关税/VAT计算；各州税率0-10.25%不等'],
 ['TX-21','DE','VAT 19%','IOSS或标准申报均计征；计税基数=申报价值+关税（完税价格）'],
 ['TX-22','UK','VAT 20%','同上；≤£135免税额度内仅缴VAT'],
 ['TX-23','MX','IVA 16%','标准税率；计税基数=申报价值+关税；USMCA协定项下部分商品可享优惠税率（本表按MFN口径）'],
 ['TX-24','全部','计税公式','单件关税=申报价值×MFN税率（超免税额度时）；单件VAT=(申报价值+单件关税)×VAT率；免税额度内关税=0但VAT照计'],
]: ws4.append(r)
for row in ws4.iter_rows():
    for c in row: c.alignment = WRAP; c.border = THIN
for i,w in enumerate([10,8,22,80],1): ws4.column_dimensions[get_column_letter(i)].width = w
for c in ws4[1]: c.fill = HDR_FILL; c.font = HDR_FONT; c.alignment = CTR
wb.save(os.path.join(ATT,'附件02_目的国税费规则表.xlsx'))

# ============ 附件03 渠道费用规则 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '渠道佣金规则'
style_title(ws, '渠道费用规则表（规则编号 CH-xx）', 5)
rows = [['规则编号','市场','销售渠道','佣金率%','佣金基数','说明']]
for r in [
 ['CH-01','US','Amazon US','15.0','成交价(USD)','母婴类目referral fee统一15%；FBA履约费/仓储费按尺寸分段另计，不在本表'],
 ['CH-02','DE','Amazon DE','15.0','成交价(EUR)','Pan-EU统一15%；含VAT定价，佣金按含税成交价计'],
 ['CH-03','UK','Amazon UK','15.0','成交价(GBP)','统一15%；含VAT定价'],
 ['CH-04','MX','Mercado Libre MX','13.0/15.0','成交价(MXN)','分档：日用消耗/喂养/洗护/玩具/配件13%；家居/出行/健康/电器15%；食品类16%（本批无食品发MX）'],
 ['CH-05','全部','—','—','—','佣金示例=建议零售价(USD)×佣金率；实际以当地结算价为准，汇率波动影响USD折算值'],
 ['CH-06','US','Shopify独立站','—','—','支付通道费约2.9%+$0.30/笔，本批SKU未配置独立站税费参数（另案）'],
]: rows.append(r)
sheet_write(ws, rows, [10,8,20,14,16,60])
wb.save(os.path.join(ATT,'附件03_渠道费用规则.xlsx'))

# ============ 附件04 现有税费配置导出（含错误） ============
# ERR 值 = 导出文件中的【错误值】；正确值见 compute()
ERR = {
 ('NB-DB01','DE'): {'hs8':'9619.00.19'},                                   # 子目错配 .19→.11
 ('FW-80','MX'):  {'vat_rate':0.0},                                        # 漏配IVA 16%
 ('AS-Wipe','US'):{'hs8':'3808.94.00','duty_rate':1.8},                    # 误套消毒湿巾码
 ('CM-50','DE'):  {'hs8':'3401.30.00','duty_rate':6.5},                    # 误套洗护制剂码
 ('TP-02','UK'):  {'vat_rate':8.0},                                        # UK VAT误用优惠税率
 ('PT-03','UK'):  {'comm_rate':8.0},                                       # 佣金率误用8%
 ('TK-100','MX'): {'comm_rate':15.0},                                      # ML玩具档应为13%
 ('BB-1000','MX'):{'duty_rate':3.4,'over':False},                          # MX关税率误用US值+超额度误判免税
 ('FF-Mix','DE'): {'fob':4.2},                                             # 申报价值误填零售价
 ('MB-300','MX'): {'over':True},                                           # 边界值误判为应税(应免税)
 ('BS-4P','UK'):  {'vat_rate':7.0},                                        # UK VAT误用7%
 ('SW-60','MX'):  {'comm_rate':15.0},                                      # ML玩具档应为13%
 ('BF-150','DE'): {'vat_rate':16.0},                                       # DE VAT误用MX IVA
 ('BB-1100','DE'):{'over':False},                                          # 超免税额度误判为免税
 ('HT-01','MX'):  {'comm_rate':13.0},                                      # ML出行档应为15%
}
ROWMAP = {(r['sku'], r['mkt']): r for r in ROWS}
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '现有配置导出'
style_title(ws, '现有跨境商品税费配置导出（ERP 2025-10-28 导出，含历史错误，待核验）', 15)
rows = [['SKU编码','商品名称','市场','渠道','HS编码(8位)','申报价值FOB(USD)','关税率MFN%','是否超免税额度','单件关税USD','VAT/IVA率%','单件VAT USD','渠道佣金率%','示例佣金USD','税费合计USD','配置状态']]
for r in ROWS:
    key = (r['sku'], r['mkt'])
    e = ERR.get(key, {})
    vals = dict(hs8=e.get('hs8',r['hs8']), fob=e.get('fob',r['fob']),
                duty_rate=e.get('duty_rate',r['duty_rate']), over=e.get('over',r['over']),
                duty=e.get('duty',r['duty']), vat_rate=e.get('vat_rate',r['vat_rate']),
                vat=e.get('vat',r['vat']), comm_rate=e.get('comm_rate',r['comm_rate']),
                comm=e.get('comm',r['comm']), total_tax=e.get('total_tax',r['total_tax']))
    # 若字段被改，按错误参数重算派生金额（模拟"按错误参数算出的导出结果"）
    if e:
        duty = round(vals['fob']*vals['duty_rate']/100.0,2) if vals['over'] else 0.0
        vat = round((vals['fob']+duty)*vals['vat_rate']/100.0,2)
        comm = round(r['price']*vals['comm_rate']/100.0,2)
        vals.update(duty=duty, vat=vat, comm=comm, total_tax=round(duty+vat,2))
    rows.append([r['sku'], HS[r['sku']]['name'], r['mkt'], r['channel'], vals['hs8'], vals['fob'],
                 vals['duty_rate'], '是' if vals['over'] else '否', vals['duty'], vals['vat_rate'],
                 vals['vat'], vals['comm_rate'], vals['comm'], vals['total_tax'], '待核验'])
sheet_write(ws, rows, [10,20,7,18,12,12,10,12,10,10,10,12,12,10,9])
wb.save(os.path.join(ATT,'附件04_现有税费配置导出.xlsx'))

# ============ derived.json ============
json.dump({'rows':ROWS,'de_min':DE_MIN,'fx':FX,'vat':VAT,'duty':DUTY,
           'errors':{f'{k[0]}|{k[1]}':v for k,v in ERR.items()}},
          open(os.path.join(ROOT,'tmp','derived.json'),'w'), ensure_ascii=False, indent=1, default=str)
print('attachments done')
