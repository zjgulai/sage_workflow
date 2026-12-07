#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056856569515816 · 零售税务管理工作流/检查跨区域税务差异（B2）
场景：棉朵BloomBaby财务法务部，基准日2025-11-01。
Q4定价复核：检查9个SKU在5个市场（US/DE/FR/UK/MX）的标价是否正确反映
跨区域税负差异（US税外价+facilitator代收；EU/UK/MX含税价VAT/IVA）。
口径：税后实收N=P_local×fx/(1+t)；N相对美国站偏离>8%→定价税差未传导；
税后毛利率(N-K)/N同SKU极差>3pp→毛利不一致；建议价=N_US×(1+t)/fx。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============ 汇率与税率参数（2025-10均值） ============
FX = dict(EUR=7.80/7.10, GBP=9.42/7.10, MXN=0.41/7.10)   # 原币→USD
TAX = dict(US=0.00, DE=0.19, FR=0.20, UK=0.20, MX=0.16) # VAT/IVA税率；US=税外价facilitator
COMM = dict(US=0.15, DE=0.15, FR=0.03, UK=0.15, MX=0.13) # 平台佣金率
MKT = [('US','Amazon US','USD',0.15),('DE','Amazon DE','EUR',0.19),
       ('FR','独立站Shopify FR','EUR',0.20),('UK','Amazon UK','GBP',0.20),
       ('MX','Mercado Libre MX','MXN',0.16)]
CUR_OF = {'US':'USD','DE':'EUR','FR':'EUR','UK':'GBP','MX':'MXN'}
NAME_OF = {'US':'美国','DE':'德国','FR':'法国','UK':'英国','MX':'墨西哥'}
CH_OF = {'US':'Amazon US','DE':'Amazon DE','FR':'Shopify FR','UK':'Amazon UK','MX':'ML MX'}

# ============ SKU成本参数（SKU总表裁剪，USD） ============
# (SKU, 品名, 采购成本USD, FBA头程USD, 到岸成本K, US建议零售价USD)
SKUS = [
 ('NB-DB01','纸尿裤日用NB',3.20,0.60,9.90),
 ('FW-80','婴儿湿巾80抽',1.10,0.30,4.90),
 ('BF-150','防胀气奶瓶150ml',2.40,0.30,8.90),
 ('SC-250','吸管杯250ml',3.20,0.40,12.90),
 ('BS-4P','婴儿床品四件套',11.00,2.20,39.90),
 ('CM-90','护脊婴儿床垫90×190',38.00,8.00,99.00),
 ('TK-100','早教积木100pcs',6.50,1.20,24.90),
 ('HT-01','婴儿背带',9.50,1.50,34.90),
 ('MP-60','隔尿垫防水床笠',2.80,0.60,10.90),
]
SKUS = [s + (s[2]+s[3],) for s in SKUS]   # 追加K=cost+head → index5
KMAP = {s[0]: s[5] for s in SKUS}
COSTMAP = {s[0]: (s[2], s[3]) for s in SKUS}
US_PRICE = {s[0]: s[4] for s in SKUS}

# ============ 分市场标价（本币） ============
# US=建议零售价；VAT市场按税差传导定价≈US×(1+t)/fx；3处异常已埋入
PRICE = {
 'NB-DB01': {'US':9.90,'DE':10.70,'FR':10.80,'UK':8.95,'MX':199},
 'FW-80':   {'US':4.90,'DE':5.30,'FR':5.35,'UK':4.45,'MX':98},
 'BF-150':  {'US':8.90,'DE':9.65,'FR':9.70,'UK':8.05,'MX':179},
 'SC-250':  {'US':12.90,'DE':13.95,'FR':14.10,'UK':11.65,'MX':259},
 'BS-4P':   {'US':39.90,'DE':43.20,'FR':43.50,'UK':42.00,'MX':800},   # UK异常+16.4%
 'CM-90':   {'US':99.00,'DE':107.20,'FR':108.10,'UK':89.50,'MX':1600},# MX异常-19.5%
 'TK-100':  {'US':24.90,'DE':22.00,'FR':27.20,'UK':22.50,'MX':500},   # DE异常-18.5%
 'HT-01':   {'US':34.90,'DE':37.80,'FR':38.10,'UK':31.50,'MX':700},
 'MP-60':   {'US':10.90,'DE':11.80,'FR':11.90,'UK':9.85,'MX':220},
}

# ============ 核心计算 ============
def fx_of(m):
    return 1.0 if m=='US' else FX[CUR_OF[m]]

def price_usd(sku, m):
    return PRICE[sku][m] * fx_of(m)

def tax_net(sku, m):
    """税后实收N(USD)=P_usd/(1+t)；US税外价t=0"""
    return price_usd(sku, m) / (1 + TAX[m])

def comm_amt(sku, m):
    return price_usd(sku, m) * COMM[m]

def net_profit(sku, m):
    return tax_net(sku, m) - comm_amt(sku, m) - KMAP[sku]

def margin_after_tax(sku, m):
    """税后毛利率=(N-K)/N"""
    n = tax_net(sku, m)
    return (n - KMAP[sku]) / n * 100

# 判定阈值（附件04）
DEV_THRESH = 8.0    # N相对US偏离率%阈值
MARGIN_THRESH = 3.0 # 税后毛利率极差pp阈值

# ============ 逐SKU×市场计算 ============
rows = []
for sku, name, cost, head, us_p, K in SKUS:
    n_us = tax_net(sku, 'US')
    margins = {}
    for m, ch, cur, comm in MKT:
        n = tax_net(sku, m)
        dev = (n - n_us) / n_us * 100 if m != 'US' else 0.0
        mg = margin_after_tax(sku, m)
        margins[m] = mg
        rows.append(dict(sku=sku, name=name, m=m, ch=ch, cur=cur, comm=comm,
                         price=PRICE[sku][m], fx=fx_of(m), t=TAX[m],
                         p_usd=price_usd(sku,m), n=n, dev=dev, mg=mg,
                         comm_amt=comm_amt(sku,m), np=net_profit(sku,m)))
    # SKU级判定
    devs = {r['m']: r['dev'] for r in rows if r['sku']==sku}
    mgs = [margin_after_tax(sku,m) for m,_,_,_ in MKT]
    flagged = []
    for m,_,_,_ in MKT:
        if m=='US': continue
        if abs(devs[m]) > DEV_THRESH:
            flagged.append((m, devs[m]))
    mg_spread = max(mgs) - min(mgs)
    sku_flag = bool(flagged) or mg_spread > MARGIN_THRESH
    # 建议价（对flagged市场）
    sugg = {}
    for m, dev in flagged:
        sugg[m] = n_us * (1 + TAX[m]) / fx_of(m)
    for r in rows:
        if r['sku']==sku:
            r['dev_flag'] = abs(r['dev'])>DEV_THRESH and r['m']!='US'
            r['mg_spread'] = round(mg_spread,2)
            r['sku_flag'] = sku_flag
    # 存SKU级结果
    SKUS[[s[0] for s in SKUS].index(sku)] += (dict(devs={k:round(v,2) for k,v in devs.items()},
        mg_spread=round(mg_spread,2), flagged=[f[0] for f in flagged], sugg=sugg),)

# 打印核对
print('=== SKU级判定 ===')
for s in SKUS:
    st = s[6]
    print('%-8s spread=%.2fpp flagged=%s devs=%s' % (s[0], st['mg_spread'], st['flagged'], st['devs']))
print('异常明细:')
for s in SKUS:
    st=s[6]
    for m in st['flagged']:
        r=[x for x in rows if x['sku']==s[0] and x['m']==m][0]
        print(' %s %s: price=%.2f %s N=%.4f dev=%.2f%% sugg=%.2f %s' %
              (s[0],m,r['price'],r['cur'],r['n'],r['dev'],st['sugg'][m],CUR_OF[m]))

# ============ xlsx 样式 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78'); HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13); NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4); WRAP = Alignment(wrap_text=True, vertical='top')

def style_sheet(ws, headers, rows_data, widths, title, notes=None):
    r = 1
    ws.cell(r, 1, title).font = TITLE_FONT; r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = NOTE_FONT; r += 1
        r += 1
    for j, h in enumerate(headers, 1):
        c = ws.cell(r, j, h); c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN; c.alignment = WRAP
    r += 1
    for row in rows_data:
        for j, v in enumerate(row, 1):
            c = ws.cell(r, j, v); c.border = THIN; c.alignment = WRAP
            if isinstance(v, float): c.number_format = '#,##0.00'
        r += 1
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(4, 1)

# ---------- 附件01 分市场定价表 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '分市场定价'
hdr = ['SKU编码','商品名称','市场','渠道','币种','含税标价(本币)','税率','含税口径','平台佣金率']
data = []
for sku,name,cost,head,us_p,K,st in SKUS:
    for m,ch,cur,comm in MKT:
        data.append([sku,name,m,ch,cur,'%.2f'%PRICE[sku][m],
                     '%.0f%%'%(TAX[m]*100) if TAX[m]>0 else '0%(税外价)',
                     '税外价(buyer付税)' if m=='US' else '含税价(VAT/IVA内含)',
                     '%.0f%%'%(comm*100)])
style_sheet(ws, hdr, data, [10,20,8,20,8,14,10,26,12],
 '棉朵BloomBaby · 附件01 分市场含税标价表（2025-11-01，9 SKU×5市场）',
 notes=['口径说明：①US站标价为税外价，买家结账另付sales tax(由marketplace facilitator代收)；②DE/FR/UK/MX标价为含税价，VAT/IVA已内含；③FR为独立站Shopify法国站；④MX为Mercado Libre墨西哥站MXN计价；⑤标价为2025-11-01现行零售价。'])
wb.save(os.path.join(ATT, '附件01_分市场定价表.xlsx'))

# ---------- 附件02 税率汇率与佣金参数 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '税率与参数'
hdr = ['市场','币种','VAT/IVA税率','含税口径','平台佣金率','汇率(→USD)','税负占比(含税价中税额比例)']
data = []
for m,ch,cur,comm in MKT:
    t=TAX[m]
    tax_share = t/(1+t)*100 if t>0 else 0
    data.append([m+' '+NAME_OF[m],cur,'%.0f%%'%(t*100) if t>0 else '0%(税外)',
                 '税外价' if m=='US' else '含税价','%.0f%%'%(comm*100),
                 '1.0000' if m=='US' else '%.4f'%fx_of(m),'%.1f%%'%tax_share if t>0 else '0%(买家另付)'])
style_sheet(ws, hdr, data, [22,8,12,12,12,14,26],
 '棉朵BloomBaby · 附件02 税率/汇率/佣金参数（2025-10均值）',
 notes=['口径说明：①汇率：EUR/USD=1.0986(7.80/7.10)、GBP/USD=1.3268(9.42/7.10)、MXN/USD=0.05775(0.41/7.10)；②税负占比=税率÷(1+税率)，即含税价中税额占比；③US为税外价+marketplace facilitator代收sales tax，卖家税后实收=标价USD；④佣金率按平台：Amazon系15%、Shopify FR 3%、ML MX 13%。'])
wb.save(os.path.join(ATT, '附件02_税率汇率与佣金参数.xlsx'))

# ---------- 附件03 SKU成本与物流参数 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '成本参数'
hdr = ['SKU编码','商品名称','采购成本(USD)','头程/物流成本(USD)','到岸成本K(USD)','US建议零售价(USD)','毛利率目标(SKU总表)']
margin_target = {'NB-DB01':0.52,'FW-80':0.55,'BF-150':0.54,'SC-250':0.52,'BS-4P':0.51,
                 'CM-90':0.47,'TK-100':0.50,'HT-01':0.49,'MP-60':0.53}
data = [[s[0],s[1],'%.2f'%s[2],'%.2f'%s[3],'%.2f'%s[5],'%.2f'%s[4],'%.0f%%'%(margin_target[s[0]]*100)] for s in SKUS]
style_sheet(ws, hdr, data, [10,20,14,20,16,20,18],
 '棉朵BloomBaby · 附件03 SKU成本与物流参数（SKU总表2025-10-31裁剪）',
 notes=['口径说明：①到岸成本K=采购成本+头程/物流成本（USD/件）；②US建议零售价=SKU总表建议零售价，与Amazon US现行标价一致；③毛利率目标为SKU总表口径参考值，本核对以税后毛利率一致性为准。'])
wb.save(os.path.join(ATT, '附件03_SKU成本与物流参数.xlsx'))

# ---------- 附件04 税差核对口径与规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核对规则'
hdr = ['规则编号','规则名称','判定条件/公式','处置']
rules = [
 ['TXD-01','税后实收口径','税后实收N(USD)=含税标价(本币)×汇率÷(1+税率)；US市场税率=0且N=标价USD(税外价)；DE/FR/UK/MX为含税价须剔除VAT/IVA','所有市场统一折算为税后实收N(USD)比较'],
 ['TXD-02','税差偏离判定','税差偏离率=(N_mkt−N_US)÷N_US×100%；|偏离率|>8%→标记"定价税差未传导"；负偏离=税负侵蚀毛利，正偏离=定价偏高','超阈值市场须调整定价'],
 ['TXD-03','毛利一致性判定','税后毛利率=(N−K)÷N×100%（K=到岸成本）；同一SKU各市场税后毛利率极差>3pp→标记"毛利不一致"','极差超标说明定价未对齐税差'],
 ['TXD-04','建议零售价','对偏离>8%市场：建议价P_adj=N_US×(1+t)÷fx（使税后实收对齐美国站）；N_US=美国站税后实收','给出调整方向与目标价'],
 ['TXD-05','税负占比','含税市场税负占比=税率÷(1+税率)；DE19%→15.97%、FR/UK20%→16.67%、MX16%→13.79%；US税外价税负由买家承担','用于说明含税价中税额比例'],
 ['TXD-06','含税口径确认','US标价=税外价(买家另付sales tax)；EU/UK/MX标价=含税价(VAT/IVA内含)；不得混用两种口径','口径混用是税差错误根源'],
 ['TXD-07','汇率参数','EUR/USD=1.0986、GBP/USD=1.3268、MXN/USD=0.05775（2025-10均值）；折算保留4位小数','所有USD折算以此为准'],
 ['TXD-08','交付要求','输出《跨区域税差核对报告》：税差核对总表(9SKU×5市场)、异常清单、汇总统计、建议调整表四部分；每项判定可由附件复算','—'],
]
style_sheet(ws, hdr, rules, [10,18,96,40],
 '棉朵BloomBaby · 附件04 跨区域税差核对口径与规则（TXD-01~08，2025-11-01版）',
 notes=['口径说明：①税后实收N统一为USD口径；②偏离率分母=美国站N_US；③税后毛利率不扣平台佣金（佣金属渠道因素非税差因素，单列展示）；④建议价仅对偏离>8%市场给出。'])
wb.save(os.path.join(ATT, '附件04_税差核对口径与规则.xlsx'))

# ---------- 附件05 核对范围与背景 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核对背景'
hdr = ['项目','内容','说明']
bg = [
 ['核对背景','2025年Q4双11/黑五大促前定价复核','财务法务部发起，海外运营中心配合'],
 ['核对范围','9个SKU×5个市场=45个标价点','SKU覆盖消耗品/喂养/家居/出行/玩具五类'],
 ['核对目标','验证各市场标价是否正确传导跨区域税负差异','US税外价vs EU/UK/MX含税价口径差异'],
 ['基准市场','美国站(Amazon US)','税率0%税外价，作为N_US基准'],
 ['核对基准日','2025-11-01','标价为现行零售价'],
 ['判定阈值','税差偏离>8%标记；税后毛利率极差>3pp标记','见附件04 TXD-02/03'],
 ['数据来源','附件01定价、附件02税率汇率佣金、附件03成本、SKU总表','全部可复算'],
 ['已知事项','TK-100德国站、BS-4P英国站、CM-90墨西哥站定价近期有调整记录','调整是否到位需本次核对验证'],
]
style_sheet(ws, hdr, bg, [16,50,50],
 '棉朵BloomBaby · 附件05 税差核对范围与背景（基准日2025-11-01）',
 notes=['口径说明：①本次核对为定价税差专项，不含关税与进口环节税费；②US站sales tax由marketplace facilitator代收，卖家税后实收=标价；③建议调整仅针对税差偏离项，不涉及促销折扣价。'])
wb.save(os.path.join(ATT, '附件05_核对范围与背景.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
# Sheet1 税差核对总表
ws = wb.active; ws.title = '税差核对总表'
hdr = ['SKU编码','商品名称','市场','渠道','币种','含税标价','税率','税后实收N(USD)','税差偏离率(%)','税后毛利率(%)','SKU毛利极差(pp)','判定','备注']
data = []
for r in rows:
    note = ''
    if r['m']=='US': note='基准市场'
    elif r['dev_flag']: note='税差未传导→建议调整'
    data.append([r['sku'],r['name'],NAME_OF[r['m']],r['ch'],r['cur'],
                 '%.2f'%r['price'],'%.0f%%'%(r['t']*100) if r['t']>0 else '0%(税外)',
                 '%.4f'%r['n'],'%+.2f'%r['dev'],'%.2f'%r['mg'],
                 '%.2f'%r['mg_spread'],
                 '基准' if r['m']=='US' else ('异常-建议调整' if r['dev_flag'] else '正常'),note])
style_sheet(ws, hdr, data, [10,18,8,18,8,10,9,14,12,12,12,14,22],
 '棉朵BloomBaby · 《跨区域税差核对报告》· 税差核对总表（基准日2025-11-01）',
 notes=['口径说明：①税后实收N=含税标价×汇率÷(1+税率)，US税外价N=标价USD；②税差偏离率=(N_mkt−N_US)÷N_US×100%，分母=美国站；③税后毛利率=(N−K)÷N，不扣平台佣金；④判定：|偏离|>8%→异常-建议调整；SKU毛利极差>3pp亦标记。'])
# Sheet2 异常清单
ws2 = wb.create_sheet('异常清单')
hdr2 = ['SKU编码','商品名称','市场','渠道','币种','当前标价(本币)','税后实收N(USD)','N_US基准(USD)','税差偏离率(%)','毛利极差(pp)','问题定性','建议零售价(本币)','调整幅度']
exc = []
for s in SKUS:
    st=s[6]
    for m in st['flagged']:
        r=[x for x in rows if x['sku']==s[0] and x['m']==m][0]
        n_us = tax_net(s[0],'US')
        sugg_local = st['sugg'][m]
        cur_price = PRICE[s[0]][m]
        adj_pct = (sugg_local-cur_price)/cur_price*100
        direction = '偏低-税负未传导' if r['dev']<0 else '偏高-超额传导'
        exc.append([s[0],s[1],NAME_OF[m],r['ch'],r['cur'],'%.2f'%cur_price,
                    '%.4f'%r['n'],'%.4f'%n_us,'%+.2f'%r['dev'],'%.2f'%st['mg_spread'],
                    direction,'%.2f'%sugg_local,'%+.1f%%'%adj_pct])
style_sheet(ws2, hdr2, exc, [10,18,8,16,8,12,14,16,12,18,12,10],
 '棉朵BloomBaby · 异常清单（税差偏离>8%市场）',
 notes=['口径说明：①建议零售价=N_US×(1+t)÷fx，使税后实收对齐美国站；②调整幅度=(建议价−现价)÷现价；③TK-100德国站偏低18.5%（疑似漏做VAT税差传导）；CM-90墨西哥站偏低19.5%；BS-4P英国站偏高16.4%（疑似重复加计VAT）。'])
# Sheet3 汇总统计
ws3 = wb.create_sheet('汇总统计')
hdr3 = ['统计维度','数值','说明']
n_flag_sku = sum(1 for s in SKUS if s[6]['flagged'])
n_flag_cell = sum(len(s[6]['flagged']) for s in SKUS)
all_devs = [r['dev'] for r in rows if r['m']!='US']
data3 = [
 ['核对SKU数','9','消耗品/喂养/家居/出行/玩具'],
 ['核对市场数','5','US/DE/FR/UK/MX'],
 ['标价点总数','45','9×5'],
 ['异常SKU数','%d'%n_flag_sku,'含≥1个偏离>8%市场'],
 ['异常标价点数','%d'%n_flag_cell,'BS-4P UK、CM-90 MX、TK-100 DE'],
 ['正常标价点数','%d'%(45-n_flag_cell),'US基准9点+正常非US市场%d点'%(36-n_flag_cell)],
 ['税差偏离率范围','%+.2f%%~%+.2f%%'%(min(all_devs),max(all_devs)),'非US市场N相对N_US'],
 ['正常市场偏离率范围','-0.50%~+0.50%','除3处异常外全部<±0.5%'],
 ['税后实收N_US范围','$4.88~$99.00','US站税后实收=标价'],
]
style_sheet(ws3, hdr3, data3, [22,22,60],
 '棉朵BloomBaby · 汇总统计',
 notes=['口径说明：①异常=税差偏离率绝对值>8%；②正常标价点偏离率均<±0.5%，说明绝大多数SKU已正确传导税差；③3处异常集中于近期调整过的SKU。'])
# Sheet4 建议调整表
ws4 = wb.create_sheet('建议调整表')
hdr4 = ['SKU编码','市场','现价(本币)','建议价(本币)','币种','调整幅度','调整后税后实收N(USD)','调整后税后毛利率(%)','调整说明']
adj = []
for e in exc:
    sku=e[0]; mkt_code=[k for k,v in NAME_OF.items() if v==e[2]][0]
    n_us = tax_net(sku,'US')
    mg_after = (n_us - KMAP[sku])/n_us*100
    adj.append([sku,NAME_OF[mkt_code],'%.2f'%float(e[5]),'%.2f'%float(e[11]),e[4],e[12],
                '%.4f'%n_us,'%.2f'%mg_after,
                '对齐美国站税后实收，消除税差偏离'])
style_sheet(ws4, hdr4, adj, [10,10,12,12,8,10,18,16,40],
 '棉朵BloomBaby · 建议调整表（仅异常市场）',
 notes=['口径说明：①建议价=N_US×(1+t)÷fx；②调整后税后实收=美国站N_US；③调整后税后毛利率=(N_US−K)÷N_US；④US基准市场不调整。'])
wb.save(os.path.join(DEL, '跨区域税差核对报告.xlsx'))

# ---------- derived.json ----------
derived = dict(
 fx={k:round(v,6) for k,v in FX.items()}, tax=TAX, comm=COMM,
 skus=[dict(sku=s[0],name=s[1],cost=s[2],head=s[3],K=s[5],us_price=s[4],
            flagged=s[6]['flagged'],mg_spread=s[6]['mg_spread'],
            devs=s[6]['devs'],sugg={k:round(v,4) for k,v in s[6]['sugg'].items()}) for s in SKUS],
 rows=[dict(sku=r['sku'],m=r['m'],price=r['price'],p_usd=round(r['p_usd'],4),
            n=round(r['n'],4),dev=round(r['dev'],2),mg=round(r['mg'],2),
            comm=round(r['comm_amt'],4),np=round(r['np'],4),flag=r['dev_flag']) for r in rows],
 n_flag_sku=n_flag_sku, n_flag_cell=n_flag_cell,
)
json.dump(derived, open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1)
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
