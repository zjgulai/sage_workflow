#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
棉朵BloomBaby 公司竞争位置评估任务数据生成器
任务：7705057233416064803 公司战略与年度规划工作流 > 评估公司竞争位置
生成：
  attachments/附件01_我方品类经营基线.xlsx
  attachments/附件02_品类市场与竞品格局.xlsx
  attachments/附件03_公司渠道与区域概览.xlsx
  attachments/附件04_竞争位置评估规则.xlsx
  attachments/附件05_竞品动态与市场事件.xlsx
  deliverables/棉朵BloomBaby竞争位置评估报告.xlsx
  tmp/derived.json
品类主数据与任务7705057079317548809/7705056823787556648共享口径：
9个一级品类、2025 GMV合计31.10(USD M)、战略分级、渠道系数。
"""
import json
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

ROOT = Path('/Users/pray/project/xpert/answers/7705057233416064803')
ATT = ROOT / 'attachments'; DEL = ROOT / 'deliverables'; TMP = ROOT / 'tmp'

# ============ 品类主数据（与品类战略任务共享口径） ============
CATS = {
    '消耗品': dict(skus=4, gmv=9.60, yoy=19.0, margin=0.51, turnover=38, cov=6, supply='A',
                 asp=10.5, mkt=5387.7, cagr=7.5, cr5=58, median=10.5, band=(3.5,18.0),
                 months=12, comp='A', grade='重点投入',
                 mix=[30,18,9,10,15,12,6], q4=0.44),
    '喂养':   dict(skus=5, gmv=4.10, yoy=23.0, margin=0.50, turnover=41, cov=5, supply='A',
                 asp=18.6, mkt=1180.0, cagr=9.5, cr5=36, median=15.0, band=(5.0,48.0),
                 months=12, comp='B', grade='重点投入',
                 mix=[32,16,8,12,14,10,8], q4=0.40),
    '家居':   dict(skus=5, gmv=4.80, yoy=16.0, margin=0.48, turnover=45, cov=5, supply='A-',
                 asp=41.5, mkt=1450.0, cagr=6.5, cr5=44, median=26.0, band=(9.0,70.0),
                 months=12, comp='A', grade='选择性投入',
                 mix=[30,20,10,14,8,10,8], q4=0.38),
    '出行':   dict(skus=5, gmv=6.40, yoy=11.0, margin=0.45, turnover=62, cov=4, supply='B+',
                 asp=178.0, mkt=980.0, cagr=5.5, cr5=52, median=92.0, band=(30.0,350.0),
                 months=11, comp='B', grade='维持观察',
                 mix=[38,22,12,20,0,0,8], q4=0.36),
    '洗护':   dict(skus=2, gmv=2.10, yoy=8.0, margin=0.52, turnover=36, cov=6, supply='A',
                 asp=8.4, mkt=620.0, cagr=4.5, cr5=46, median=8.5, band=(3.5,15.5),
                 months=12, comp='A', grade='选择性投入',
                 mix=[34,18,9,11,13,9,6], q4=0.42),
    '玩具':   dict(skus=3, gmv=2.05, yoy=27.0, margin=0.47, turnover=58, cov=4, supply='B',
                 asp=25.3, mkt=890.0, cagr=11.5, cr5=28, median=20.0, band=(7.0,50.0),
                 months=7, comp='B', grade='选择性投入',
                 mix=[36,10,14,12,18,0,10], q4=0.48),
    '健康':   dict(skus=1, gmv=0.72, yoy=9.0, margin=0.50, turnover=33, cov=3, supply='B',
                 asp=29.9, mkt=260.0, cagr=6.0, cr5=40, median=28.0, band=(10.0,60.0),
                 months=11, comp='C', grade='维持观察',
                 mix=[40,14,8,16,10,0,12], q4=0.35),
    '服饰':   dict(skus=1, gmv=0.95, yoy=31.0, margin=0.47, turnover=49, cov=2, supply='C+',
                 asp=22.9, mkt=310.0, cagr=8.0, cr5=38, median=22.0, band=(8.0,45.0),
                 months=6, comp='B', grade='选择性投入',
                 mix=[44,12,6,24,0,0,14], q4=0.30),
    '配件':   dict(skus=1, gmv=0.38, yoy=-9.0, margin=0.49, turnover=71, cov=2, supply='C',
                 asp=14.9, mkt=150.0, cagr=2.5, cr5=50, median=14.0, band=(5.0,30.0),
                 months=7, comp='A', grade='退出评估',
                 mix=[42,16,8,18,0,0,16], q4=0.45),
}
ORDER = ['消耗品','喂养','家居','出行','洗护','玩具','健康','服饰','配件']
CHANNELS = ['Amazon US','Amazon DE','Amazon UK','Shopify独立站','TikTok Shop US','MercadoLibre MX','其他(天猫/京东/线下)']
CH_FACTOR = [1.10, 1.18, 1.15, 1.30, 1.45, 1.35, 1.05]

# 竞品格局：每品类头部品牌份额(可及市场TAM口径)
# (品牌A=国际头部, 品牌B=国际头部2/中国出海头部, 品牌C=区域强势/白牌代表)
# 注：每品类5个列示竞争者份额合计=该品类CR5（与市场全景表一致）
COMP = {
    '消耗品': [('国际头部品牌A(纸尿裤+湿巾双品类)',14.0),('国际头部品牌B(湿巾份额领先)',12.0),('国际头部品牌C(欧洲大卖场渠道)',11.0),('中国出海品牌D(TikTok+独立站)',10.0),('区域白牌集群',11.0)],
    '喂养':   [('国际头部品牌A(玻璃奶瓶+辅食机)',11.0),('国际头部品牌B(学饮杯细分)',9.0),('国际头部品牌C(药店+母婴连锁)',6.0),('区域白牌集群',6.0),('中国出海品牌D(独立站高毛利)',4.0)],
    '家居':   [('区域白牌集群',11.0),('国际头部品牌A(床垫+床品)',10.0),('国际头部品牌B(有机床品)',9.0),('中国出海品牌D(护脊床垫差异化)',8.0),('国际头部品牌C(大卖场家居)',6.0)],
    '出行':   [('国际头部品牌A(婴儿车+安全座椅)',14.0),('国际头部品牌B(高景观婴儿车)',12.0),('国际头部品牌C(欧洲线下渠道)',10.0),('区域白牌集群',9.0),('中国出海品牌D(A5高景观性价比)',7.0)],
    '洗护':   [('区域白牌集群',12.0),('国际头部品牌A(温和洗护)',10.0),('国际头部品牌B(有机婴儿洗护)',9.0),('国际头部品牌C(大众日化延伸)',8.0),('中国出海品牌D(二类械字号卖点)',7.0)],
    '玩具':   [('区域白牌集群',10.0),('国际头部品牌A(益智积木)',7.0),('国际头部品牌B(感统玩具)',6.0),('中国出海品牌D(早教积木性价比)',3.0),('国际头部品牌C(大牌IP授权)',2.0)],
    '健康':   [('国际头部品牌A(体温计+监测)',11.0),('国际头部品牌B(婴儿护理)',9.0),('区域白牌集群',8.0),('中国出海品牌D(额温枪性价比)',7.0),('国际头部品牌C(药妆渠道)',5.0)],
    '服饰':   [('区域白牌集群',20.0),('国际头部品牌A(婴儿服饰)',9.0),('国际头部品牌B(有机棉连体衣)',5.0),('中国出海品牌D(TikTok加厚睡衣)',3.0),('国际头部品牌C(快时尚童装延伸)',1.0)],
    '配件':   [('区域白牌集群',26.0),('国际头部品牌A(婴儿车配件)',9.0),('国际头部品牌B(安全座椅配件)',7.0),('中国出海品牌D(雨罩等长尾)',5.0),('国际头部品牌C(母婴杂货)',3.0)],
}

# ============ 评分模型（附件04规则CP-01~08的唯一实现） ============
def score_growth(d):
    """维度A 增长势能：我方GMV同比% - 市场CAGR% 的差值(pp)分档"""
    diff = d['yoy'] - d['cagr']
    if diff >= 10: return 100, diff
    if diff >= 5:  return 75, diff
    if diff >= 0:  return 50, diff
    if diff >= -5: return 25, diff
    return 0, diff

def score_price(d):
    """维度B 价格竞争力：ASP/市场中位价 分档"""
    r = d['asp'] / d['median']
    if r <= 0.9:  return 100, round(r, 4)
    if r <= 1.1:  return 75, round(r, 4)
    if r <= 1.3:  return 50, round(r, 4)
    if r <= 1.6:  return 25, round(r, 4)
    return 0, round(r, 4)

def score_margin(d):
    """维度C 毛利护城河：毛利率% 分档"""
    m = d['margin'] * 100
    if m >= 52: return 100, m
    if m >= 50: return 80, m
    if m >= 48: return 60, m
    if m >= 45: return 40, m
    return 20, m

def score_channel(d):
    """维度D 渠道覆盖：2025渠道占比≥8%的渠道数分档"""
    n = sum(1 for x in d['mix'] if x >= 8)
    if n >= 7: return 100, n
    if n == 6: return 75, n
    if n == 5: return 50, n
    return 25, n

W = {'A':0.35,'B':0.25,'C':0.20,'D':0.20}
def position_band(s):
    if s >= 80: return '领先位置'
    if s >= 65: return '有竞争力'
    if s >= 50: return '中游跟随'
    if s >= 35: return '弱势'
    return '边缘位置'

# 校验：每品类5个列示竞争者份额合计=CR5
for c in ORDER:
    s5 = sum(s for _, s in COMP[c])
    assert abs(s5 - CATS[c]['cr5']) < 0.01, (c, s5, CATS[c]['cr5'])

results = {}
for c in ORDER:
    d = CATS[c]
    a, diff = score_growth(d); b, ratio = score_price(d)
    cm, marg = score_margin(d); dd, nch = score_channel(d)
    comp = round(W['A']*a + W['B']*b + W['C']*cm + W['D']*dd, 2)
    share = round(d['gmv'] / d['mkt'] * 100, 4)
    results[c] = dict(d, a=a, b=b, c=cm, dd=dd, diff=diff, ratio=ratio,
                      nch=nch, composite=comp, band=position_band(comp),
                      share=share, top1=COMP[c][0][1], cr5=d['cr5'])

total_gmv = sum(d['gmv'] for d in CATS.values())
overall = round(sum(results[c]['gmv']*results[c]['composite'] for c in ORDER)/total_gmv, 2)
from collections import Counter
band_cnt = Counter(results[c]['band'] for c in ORDER)
print('overall=', overall, overall and position_band(overall))
for c in ORDER:
    r = results[c]
    print(f"{c}: A{r['a']} B{r['b']} C{r['c']} D{r['dd']} -> {r['composite']} {r['band']} share={r['share']}%")
print('bands:', dict(band_cnt))

# ============ xlsx 样式 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78'); HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13); NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4); WRAP = Alignment(wrap_text=True, vertical='top')

def style_sheet(ws, headers, rows_data, widths, title, notes=None):
    r = 1
    ws.cell(r,1,title).font = TITLE_FONT; r += 1
    if notes:
        for n in notes: ws.cell(r,1,n).font = NOTE_FONT; r += 1
        r += 1
    for j,h in enumerate(headers,1):
        c = ws.cell(r,j,h); c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN; c.alignment = WRAP
    r += 1
    for row in rows_data:
        for j,v in enumerate(row,1):
            c = ws.cell(r,j,v); c.border = THIN; c.alignment = WRAP
            if isinstance(v,float): c.number_format='#,##0.00'
        r += 1
    for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(r - len(rows_data) - 1, 1)

# ============ 附件01 我方品类经营基线 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '品类经营基线'
hdr = ['一级类目','在售SKU数','2025 GMV(USD M)','GMV同比%','毛利率%','品类ASP(USD)','战略分级','Q4占比%'] + CHANNELS
data = []
for c in ORDER:
    d = CATS[c]
    data.append([c, d['skus'], d['gmv'], d['yoy'], round(d['margin']*100,1), d['asp'], d['grade'], round(d['q4']*100)] + d['mix'])
data.append(['合计', 27, round(total_gmv,2), '', '', '', '', ''] + ['' for _ in CHANNELS])
style_sheet(ws, hdr, data, [10,11,15,11,9,13,12,9]+[11]*7,
 '棉朵BloomBaby · 我方品类经营基线（2025年度，基准日2025-11-01）',
 notes=['口径：①GMV为2025年度口径预估(USD M)；②GMV同比=2025 vs 2024同口径；③毛利率=（GMV−采购成本−履约成本）/GMV；④品类ASP=GMV加权均价(USD)；⑤渠道占比=该品类2025年GMV在各渠道的分布(%)，合计100%；⑥战略分级为2025Q4品类战略会决议；⑦Q4占比=双11+黑五+圣诞GMV占全年比重。'])
ws2 = wb.create_sheet('口径说明')
for row in [['字段','口径说明'],
 ['可及市场TAM','各品类我方现有及计划渠道可触达的母婴品类市场规模，取自附件02'],
 ['市场份额','=品类2025 GMV ÷ 可及市场TAM（分母口径见附件04 CP-02）'],
 ['渠道覆盖判定','某渠道占比≥8%视为该品类在该渠道有实质经营（附件04 CP-06）'],
 ['数据快照','经营数据截至2025-10-31；市场数据为2025-10第三方监测口径']]:
    ws2.append(row)
for row in ws2.iter_rows(min_row=2):
    for c in row: c.alignment = WRAP
for w,col in zip([18,100],'AB'): ws2.column_dimensions[col].width = w
wb.save(ATT/'附件01_我方品类经营基线.xlsx')

# ============ 附件02 品类市场与竞品格局 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '市场全景'
hdr = ['一级类目','可及市场TAM2025(USD M)','市场CAGR%','CR5%','市场中位价(USD)','价格带下限(USD)','价格带上限(USD)','市场第一名份额%','第二名份额%','第三名份额%']
data = []
for c in ORDER:
    d = CATS[c]
    data.append([c, d['mkt'], d['cagr'], d['cr5'], d['median'], d['band'][0], d['band'][1],
                 COMP[c][0][1], COMP[c][1][1], COMP[c][2][1]])
style_sheet(ws, hdr, data, [10,22,11,9,15,15,15,18,18,18],
 '棉朵BloomBaby · 品类市场与竞品格局（2025年可及市场口径，第三方监测2025-10）',
 notes=['口径：①TAM=可及市场规模(USD M)=我方现有及计划渠道（Amazon US/DE/UK、Shopify、TikTok Shop US、MercadoLibre MX）可触达的母婴品类市场；②CAGR=可及市场近3年复合增速；③CR5=前5名品牌合计份额；④市场中位价=全品类可比口径中位价(USD)；⑤价格带=市场主流规格价格区间；⑥头部品牌份额为可及市场TAM口径估算值，合计不含长尾。'])
ws2 = wb.create_sheet('竞品明细')
hdr2 = ['一级类目','竞争者','类型','可及市场份额%','核心打法','备注']
data2 = []
for c in ORDER:
    for name, share in COMP[c]:
        typ = '中国出海品牌' if '中国出海' in name else ('区域白牌集群' if '白牌' in name else '国际头部品牌')
        note = {'消耗品':'纸尿裤+湿巾双品类头部','喂养':'玻璃奶瓶+辅食机头部','家居':'床垫+床品头部',
                '出行':'婴儿车+安全座椅头部','洗护':'温和洗护头部','玩具':'益智玩具头部',
                '健康':'体温监测头部','服饰':'婴儿服饰头部','配件':'母婴配件长尾头部'}.get(c,'')
        data2.append([c, name, typ, share, '', note])
    data2.append([c, '棉朵BloomBaby(我方)', '中国品牌', '按CP-02计算', '全渠道矩阵+供应链成本优势', '份额=品类GMV(附件01)÷TAM(市场全景表)'])
    # 长尾合计=100%−Σ列示项（含我方份额），为残差
    top5 = sum(s for _,s in COMP[c])
    data2.append([c, '其他长尾卖家(合计)', '长尾', '残差', '分散小卖家', '残差=100%−Σ列示5竞品−我方份额'])
style_sheet(ws2, hdr2, data2, [10,34,14,16,34,30],
 '棉朵BloomBaby · 分品类竞品份额明细（可及市场TAM口径）',
 notes=['口径：①份额=该竞争者在品类可及市场中的GMV占比(%)；②我方份额不直接给出，按CP-02以品类GMV÷TAM计算；③"其他长尾卖家"为残差项=100%−Σ列示份额（含我方）；④CR5=前5名品牌合计份额，见市场全景表。'])
wb.save(ATT/'附件02_品类市场与竞品格局.xlsx')

# ============ 附件03 公司渠道与区域概览 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '渠道GMV概览'
# 渠道GMV = Σ品类 mix% × 品类gmv
ch_gmv = [0.0]*7
for c in ORDER:
    d = CATS[c]
    for i in range(7):
        ch_gmv[i] += d['gmv'] * d['mix'][i] / 100
ch_gmv = [round(x,3) for x in ch_gmv]
data = []
for i,ch in enumerate(CHANNELS):
    data.append([ch, ch_gmv[i], round(ch_gmv[i]/total_gmv*100,1), CH_FACTOR[i]])
data.append(['合计', round(total_gmv,2), 100.0, ''])
style_sheet(ws, ['渠道','2025年GMV(USD M)','占比%','2026增长系数'], data, [30,16,10,14],
 '棉朵BloomBaby · 公司渠道GMV概览（2025年度，基准日2025-11-01）',
 notes=['口径：①渠道GMV=Σ品类(品类GMV×该品类渠道占比)，品类渠道占比取自附件01；②占比=渠道GMV÷公司GMV合计；③2026增长系数为2026年度规划渠道增长假设（战略规划部2025-10版），仅作规划参考不进入本次评分。'])
ws2 = wb.create_sheet('区域分布')
# 区域: US(AmazonUS+DE+UK+TT+Shopify部分?) — 简化：按渠道归属区域
# Amazon US/TikTok US → US; Amazon DE/UK/Shopify → EU; MX → MX; 其他 → 国内
reg_map = {'US':['Amazon US','TikTok Shop US'], 'EU':['Amazon DE','Amazon UK','Shopify独立站'], 'MX':['MercadoLibre MX'], 'CN':['其他(天猫/京东/线下)']}
reg_gmv = {}
for reg, chs in reg_map.items():
    reg_gmv[reg] = round(sum(ch_gmv[CHANNELS.index(c)] for c in chs),3)
data2 = [[reg, reg_gmv[reg], round(reg_gmv[reg]/total_gmv*100,1)] for reg in ['US','EU','MX','CN']]
data2.append(['合计', round(total_gmv,2), 100.0])
style_sheet(ws2, ['区域','2025年GMV(USD M)','占比%'], data2, [10,18,10],
 '棉朵BloomBaby · 区域GMV分布（2025年度）',
 notes=['口径：US=Amazon US+TikTok Shop US；EU=Amazon DE+Amazon UK+Shopify独立站；MX=MercadoLibre MX；CN=天猫/京东/线下体验店。'])
wb.save(ATT/'附件03_公司渠道与区域概览.xlsx')

# ============ 附件04 竞争位置评估规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评估规则'
hdr = ['规则编号','规则名称','规则内容','适用范围']
rules = [
 ('CP-01','评估范围与基准日','评估对象=棉朵BloomBaby 9个一级品类（27个SKU）；基准日=2025-11-01；所有金额单位USD M，所有份额分母=品类可及市场TAM(附件02)','全部品类'),
 ('CP-02','市场份额口径','品类市场份额=品类2025 GMV(附件01)÷可及市场TAM2025(附件02)×100%；TAM为分母唯一口径，不得用全球市场或细分口径替代','全部品类'),
 ('CP-03','维度A 增长势能(权重35%)','增速差=我方GMV同比%(附件01)−市场CAGR%(附件02)；≥+10pp得100分，[+5,+10)得75分，[0,+5)得50分，[-5,0)得25分，<-5pp得0分','全部品类'),
 ('CP-04','维度B 价格竞争力(权重25%)','价格比=品类ASP(附件01)÷市场中位价(附件02)；≤0.9得100分，(0.9,1.1]得75分，(1.1,1.3]得50分，(1.3,1.6]得25分，>1.6得0分','全部品类'),
 ('CP-05','维度C 毛利护城河(权重20%)','毛利率=附件01毛利率%；≥52%得100分，[50,52)得80分，[48,50)得60分，[45,48)得40分，<45%得20分','全部品类'),
 ('CP-06','维度D 渠道覆盖(权重20%)','统计该品类2025年渠道占比≥8%的渠道数(附件01)；≥7个得100分，=6得75分，=5得50分，≤4得25分','全部品类'),
 ('CP-07','综合评分与位置分档','品类综合竞争力得分=0.35×A+0.25×B+0.20×C+0.20×D，保留2位小数；≥80=领先位置，[65,80)=有竞争力，[50,65)=中游跟随，[35,50)=弱势，<35=边缘位置','全部品类'),
 ('CP-08','公司整体位置与交付','公司整体竞争力得分=Σ(品类GMV×品类综合分)÷Σ品类GMV，按CP-07同档判定；输出《棉朵BloomBaby竞争位置评估报告》xlsx，含：评估口径、品类评分总表、四维度得分明细、市场份额与竞品参照、公司整体结论五部分','最终交付物'),
]
for r in rules: ws.append(list(r))
for row in ws.iter_rows(min_row=3):
    for c in row: c.alignment = WRAP
for w,col in zip([10,20,120],'ABC'): ws.column_dimensions[col].width = w
wb.save(ATT/'附件04_竞争位置评估规则.xlsx')

# ============ 附件05 竞品动态与市场事件 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '竞品动态Q3'
hdr = ['日期','品类','事件类型','事件描述','量化影响','对我方含义']
events = [
 ('2025-09-05','消耗品','价格战','国际头部品牌A在Amazon US纸尿裤NB段发起9折促销，持续2周','该品牌NB纸尿裤成交价下降约10%','消耗品价格竞争加剧，需关注双11价格保护'),
 ('2025-09-18','喂养','新品上市','国际头部品牌C推出防胀气玻璃奶瓶新规格120ml+250ml套装','套装ASP较单品高15%','喂养品类套装化趋势，我方BF-150/250可跟进套装策略'),
 ('2025-10-02','出行','渠道扩张','国际头部品牌A在欧洲线下母婴连锁新增120家门店陈列','欧洲线下触点大幅扩张','出行品类线下竞争增强，我方北美3家连锁需评估扩展'),
 ('2025-10-11','玩具','达人投放','区域白牌集群在TikTok Shop US玩具类目投放预算环比+45%','白牌玩具GMV环比+22%','玩具品类TikTok渠道竞争白热化'),
 ('2025-10-20','洗护','合规升级','欧盟婴幼儿洗护新规EC 1223/2009修订版生效，二类械字号宣传受限','部分竞品页面被要求下架功效宣称','我方BS-300二类械字号需复核宣称措辞'),
 ('2025-10-27','服饰','季节切换','加厚睡衣类目进入旺季，区域白牌集群库存备货+30%','服饰类目Q4预期GMV+35%','服饰品类季节性强，需提前锁定供应链产能'),
]
style_sheet(ws, hdr, [list(e) for e in events], [12,10,12,60,30,40],
 '棉朵BloomBaby · 竞品动态与市场事件（2025Q3~Q4前瞻）',
 notes=['说明：本表为战略部竞品情报周报摘录，用于竞争位置评估的定性参照；量化影响为情报估算值，不进入CP-01~08评分计算。'])
wb.save(ATT/'附件05_竞品动态与市场事件.xlsx')

# ============ 交付物 ============
wbk = openpyxl.Workbook()
w = wbk.active; w.title = '评估口径'
w.append(['棉朵BloomBaby · 公司竞争位置评估报告（基准日 2025-11-01）'])
w.append([])
w.append(['项目','内容'])
w.append(['评估对象','9个一级品类（27个SKU）'])
w.append(['数据来源','附件01品类经营基线、附件02市场与竞品格局、附件03渠道概览、附件04评估规则CP-01~08、附件05竞品动态'])
w.append(['评分模型','四维加权：A增长势能35% + B价格竞争力25% + C毛利护城河20% + D渠道覆盖20%'])
w.append(['位置分档','≥80领先位置 / [65,80)有竞争力 / [50,65)中游跟随 / [35,50)弱势 / <35边缘位置'])
w.append(['公司整体','GMV加权平均综合分，按同档判定'])

w = wbk.create_sheet('品类评分总表')
hdr = ['一级类目','战略分级','2025 GMV(USD M)','市场份额%','TAM(USD M)','增速差pp','A得分','价格比','B得分','毛利率%','C得分','渠道数','D得分','综合分','位置档']
data = []
for c in ORDER:
    r = results[c]
    data.append([c, CATS[c]['grade'], r['gmv'], r['share'], r['mkt'], round(r['diff'],1), r['a'], r['ratio'], r['b'], round(r['margin']*100,1), r['c'], r['nch'], r['dd'], r['composite'], r['band']])
data.append(['合计/加权','', round(total_gmv,2), round(sum(results[c]['share']*results[c]['gmv'] for c in ORDER)/total_gmv,4), round(sum(CATS[c]['mkt'] for c in ORDER),1), '', '', '', '', '', '', '', '', round(overall,2), position_band(overall)])
style_sheet(w, hdr, data, [10,12,14,11,13,10,8,9,8,10,8,9,8,10,12],
 '品类评分总表（综合分=0.35A+0.25B+0.20C+0.20D）',
 notes=['说明：市场份额=品类GMV÷TAM(CP-02)；增速差=我方同比−市场CAGR(CP-03)；价格比=ASP÷市场中位价(CP-04)；渠道数=占比≥8%渠道数(CP-06)。'])

w = wbk.create_sheet('维度得分明细')
hdr = ['一级类目','维度','得分','判定依据','规则']
data = []
for c in ORDER:
    r = results[c]; d = CATS[c]
    data.append([c,'A增长势能',r['a'],f"我方同比{d['yoy']}%−市场CAGR{d['cagr']}%={r['diff']:+.1f}pp",'CP-03'])
    data.append([c,'B价格竞争力',r['b'],f"ASP{d['asp']}÷中位价{d['median']}={r['ratio']:.4f}",'CP-04'])
    data.append([c,'C毛利护城河',r['c'],f"毛利率{d['margin']*100:.0f}%",'CP-05'])
    data.append([c,'D渠道覆盖',r['dd'],f"占比≥8%渠道数={r['nch']}个",'CP-06'])
style_sheet(w, hdr, data, [10,14,8,60,8],'四维度得分明细（36行=9品类×4维度）',notes=None)

w = wbk.create_sheet('市场份额与竞品参照')
hdr = ['一级类目','我方GMV(USD M)','TAM(USD M)','我方份额%','市场第一名份额%','份额差距倍数(第一名÷我方)','CR5%','我方份额占CR5%']
data = []
for c in ORDER:
    r = results[c]
    gap = round(COMP[c][0][1]/r['share'],1)
    data.append([c, r['gmv'], r['mkt'], r['share'], COMP[c][0][1], gap, r['cr5'], round(r['share']/r['cr5']*100,3)])
style_sheet(w, hdr, data, [10,14,13,11,16,22,9,16],
 '市场份额与竞品参照（可及市场TAM口径）',
 notes=['说明：份额差距倍数=市场第一名份额÷我方份额；我方份额占CR5%=我方份额占前5名合计份额的比例。'])

w = wbk.create_sheet('公司整体结论')
lead = '、'.join(f"{c}{results[c]['composite']}" for c in ORDER if results[c]['band']=='领先位置')
comp_ = '、'.join(f"{c}{results[c]['composite']}" for c in ORDER if results[c]['band']=='有竞争力')
mid = '、'.join(f"{c}{results[c]['composite']}" for c in ORDER if results[c]['band']=='中游跟随')
weak = '、'.join(f"{c}{results[c]['composite']}" for c in ORDER if results[c]['band']=='弱势')
w.append(['项目','数值/结论','依据'])
w.append(['公司整体竞争力得分', overall, f"Σ(品类GMV×综合分)÷Σ品类GMV={overall}，按CP-07判定={position_band(overall)}"])
w.append(['领先位置品类', lead, '均为重点投入品类，增长+渠道维度强'])
w.append(['有竞争力品类', comp_, '选择性投入/维持观察品类为主'])
w.append(['中游跟随品类', mid, '价格比>1.3拖累B维度得分'])
w.append(['弱势品类', weak, '出行价格比1.93+B维度0分；配件增长-11.5pp+A维度0分'])
w.append(['最大机会','消耗品', f"TAM最大{CATS['消耗品']['mkt']}M但份额仅{results['消耗品']['share']}%，0.1pp份额≈{round(CATS['消耗品']['mkt']*0.001,1)}M GMV"])
w.append(['最大风险','出行+配件', '出行价格定位偏离中位价、配件负增长且处于退出评估'])
for row in w.iter_rows(min_row=2):
    for c in row: c.alignment = WRAP
for wcol,col in zip([22,60,60],'ABC'): w.column_dimensions[col].width = wcol

for wsx in wbk.worksheets:
    if wsx.title in ('评估口径','公司整体结论'):
        for row in wsx.iter_rows():
            for c in row:
                c.border = THIN; c.alignment = WRAP
wbk.save(DEL/'棉朵BloomBaby竞争位置评估报告.xlsx')

# ============ derived.json ============
out = {
 'order': ORDER, 'channels': CHANNELS,
 'total_gmv': round(total_gmv,2), 'overall': overall, 'overall_band': position_band(overall),
 'bands': {c: results[c]['band'] for c in ORDER},
 'composite': {c: results[c]['composite'] for c in ORDER},
 'scores': {c: {'a':results[c]['a'],'b':results[c]['b'],'c':results[c]['c'],'d':results[c]['dd'],
                'diff':results[c]['diff'],'ratio':results[c]['ratio'],'nch':results[c]['nch'],
                'share':results[c]['share'],'top1':results[c]['top1'],'cr5':results[c]['cr5']} for c in ORDER},
 'band_counts': dict(band_cnt),
 'ch_gmv': ch_gmv, 'reg_gmv': reg_gmv,
}
json.dump(out, open(TMP/'derived.json','w'), ensure_ascii=False, indent=1)
print('DONE. overall=', overall)
