#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7705056680556613376 · 转化率优化工作流/分析用户转化漏斗
生成：
  attachments/附件01_漏斗分析方法与口径规范.xlsx
  attachments/附件02_10月周度漏斗数据.xlsx
  attachments/附件03_流量来源拆解数据.xlsx
  attachments/附件04_SKU维度漏斗与价格.xlsx
  attachments/附件05_9月同期对比数据.xlsx
  deliverables/TikTokShopUS_10月转化漏斗分析.xlsx
  tmp/derived.json（全部 golden 数字）
基准日：2025-11-01；分析窗：2025-10-01~10-31（31天）；对比基期：2025-09-01~09-28（28天）
数据口径：TikTok Shop US 店铺；漏斗=商品曝光→商品页访问→加入购物车→提交订单→支付成功订单
"""
import json
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

ROOT = Path('/Users/pray/project/xpert/answers/7705056680556613376')
ATT = ROOT / 'attachments'; DEL = ROOT / 'deliverables'; TMP = ROOT / 'tmp'
for d in (ATT, DEL, TMP): d.mkdir(parents=True, exist_ok=True)

TITLE_FONT = Font(bold=True, size=13)
HDR_FONT = Font(bold=True, size=10, color='FFFFFF')
HDR_FILL = PatternFill('solid', fgColor='2F5597')
THIN = Border(*[Side(style='thin')]*4)
WRAP = Alignment(wrap_text=True, vertical='top')

def style_sheet(ws, headers, rows_data, widths, title, notes=None):
    r = 1
    ws.cell(r,1,title).font = TITLE_FONT
    r += 1
    if notes:
        for n in notes:
            ws.cell(r,1,n).font = Font(size=9, italic=True)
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

# ============ 10月周度漏斗（附件02） ============
# (周次,起止,曝光,商品页访问,加购,提交订单,支付订单)
OCT_W = [
 ('W1','2025-10-01~10-07', 2400000, 268800, 23408, 13554, 9718),
 ('W2','2025-10-08~10-14', 2650000, 290150, 23212, 12766,  7776),
 ('W3','2025-10-15~10-21', 2900000, 295800, 23664, 12411,  7217),
 ('W4','2025-10-22~10-28', 2900000, 316500, 23416, 11659,  6299),
]
OCT_TAIL = ('尾期','2025-10-29~10-31', 0,0,0,0,0)  # placeholder unused
IMP  = sum(w[2] for w in OCT_W); PV  = sum(w[3] for w in OCT_W)
ATC  = sum(w[4] for w in OCT_W); CO  = sum(w[5] for w in OCT_W); ORD = sum(w[6] for w in OCT_W)
assert (IMP,PV,ATC,CO,ORD)==(10850000,1171250,93700,50390,31010), (IMP,PV,ATC,CO,ORD)
DAYS_OCT = 31

# ============ 9月同期（附件05，28天） ============
SEP_W = [
 ('S-W1','2025-09-01~09-07', 2100000, 264600, 23529, 12941,  9059),
 ('S-W2','2025-09-08~09-14', 2200000, 264000, 22176, 12197,  8538),
 ('S-W3','2025-09-15~09-21', 2250000, 262500, 21630, 11897,  8328),
 ('S-W4','2025-09-22~09-28', 2300000, 270900, 21935, 12064,  8444),
]
SIMP=sum(w[2] for w in SEP_W); SPV=sum(w[3] for w in SEP_W); SATC=sum(w[4] for w in SEP_W)
SCO=sum(w[5] for w in SEP_W); SORD=sum(w[6] for w in SEP_W)
assert (SIMP,SPV,SATC,SCO,SORD)==(8850000,1062000,89270,49099,34369), (SIMP,SPV,SATC,SCO,SORD)
DAYS_SEP = 28

# ============ 流量来源拆解（附件03，10月全月合计） ============
# (来源,曝光,商品页访问,加购,提交订单,支付订单)
SRC = [
 ('LIVE直播',        4200000, 525000, 42000, 23100, 14183),
 ('短视频',          3600000, 378000, 33805, 18593, 11316),
 ('商品卡+搜索',     2050000, 215250, 14630,  6683,  4144),
 ('达人带货',        1000000,  53000,  3265,  2014,  1367),
]
for i,name in enumerate(['imp','pv','atc','co','ord']):
    s=sum(r[i+1] for r in SRC)
    t=[IMP,PV,ATC,CO,ORD][i]
    assert s==t,(name,s,t)

# ============ SKU维度（附件04，10月全月，主商品归因） ============
# (SKU,名称,商品页访问,加购,支付订单,主商品AOV$)
SKU = [
 ('NB-DB01','NB码纸尿裤',        180000, 16200,  5910, 28),
 ('NB-DB02','NB码纸尿裤-夜用',   160000, 12800,  4564, 30),
 ('FW-80',  '婴儿湿巾80抽',      150000, 13500,  4535, 12),
 ('BF-150', '防胀气奶瓶150ml',   140000,  9800,  3528, 24),
 ('SC-250', '吸管学饮杯250ml',   120000,  9600,  3440, 18),
 ('TK-100', '早教积木套装',      100000,  7000,  1960, 22),
 ('NB-Pull','拉拉裤L码',          90000,  7650,  2983, 32),
 ('CM-50',  '婴儿润肤霜',         80000,  6400,  1080, 16),
 ('长尾SKU合计','其他在售SKU',   151250, 10750,  3010, 20),
]
for i,name in enumerate(['pv','atc','ord']):
    s=sum(r[i+2] for r in SKU); t=[PV,ATC,ORD][i]
    assert s==t,(name,s,t)
GMV = sum(r[4]*r[5] for r in SKU)
assert GMV==719468, GMV
AOV_BLEND = GMV/ORD
assert abs(AOV_BLEND-23.2)<0.01

# ============ 派生指标 ============
def cvr(n,d): return n/d*100
def stage_cvr(rows):
    imp=sum(r[2] for r in rows); pv=sum(r[3] for r in rows); atc=sum(r[4] for r in rows)
    co=sum(r[5] for r in rows);  ord=sum(r[6] for r in rows)
    return dict(imp=imp,pv=pv,atc=atc,co=co,ord=ord,
        c1=cvr(pv,imp), c2=cvr(atc,pv), c3=cvr(co,atc), c4=cvr(ord,co), c5=cvr(ord,imp))
OCT = stage_cvr(OCT_W); SEP = stage_cvr(SEP_W)
assert abs(OCT['c1']-10.80)<0.01 and abs(OCT['c2']-8.00)<0.01
assert abs(OCT['c3']-53.78)<0.02 and abs(OCT['c4']-61.54)<0.02
assert abs(SEP['c1']-12.00)<0.01 and abs(SEP['c4']-70.00)<0.02

# 各环节日均流失（流失人数=上级-下级）
loss = {
 '商品曝光→商品页访问': (OCT['imp']-OCT['pv'])/DAYS_OCT,
 '商品页访问→加入购物车': (OCT['pv']-OCT['atc'])/DAYS_OCT,
 '加入购物车→提交订单':   (OCT['atc']-OCT['co'])/DAYS_OCT,
 '提交订单→支付成功':     (OCT['co']-OCT['ord'])/DAYS_OCT,
}
# vs Sep 降幅(pp) 与 W1→W4 降幅(pp)
d_vs_sep = {k: OCT[k]-SEP[k] for k in ['c1','c2','c3','c4','c5']}
w1,w4 = OCT_W[0], OCT_W[3]
w1c = dict(c1=cvr(w1[3],w1[2]),c2=cvr(w1[4],w1[3]),c3=cvr(w1[5],w1[4]),c4=cvr(w1[6],w1[5]),c5=cvr(w1[6],w1[2]))
w4c = dict(c1=cvr(w4[3],w4[2]),c2=cvr(w4[4],w4[3]),c3=cvr(w4[5],w4[4]),c4=cvr(w4[6],w4[5]),c5=cvr(w4[6],w4[2]))
d_w14 = {k: w4c[k]-w1c[k] for k in w1c}
# WoW ord/co
ordco = [cvr(w[6],w[5]) for w in OCT_W]
# 各环节周度CVR序列与最大周环比降幅
STAGE_KEYS=['c1','c2','c3','c4']
STAGE_WOW={}
for k,ni,di in [('c1',3,2),('c2',4,3),('c3',5,4),('c4',6,5)]:
    seq=[cvr(w[ni],w[di]) for w in OCT_W]
    diffs=[seq[i+1]-seq[i] for i in range(3)]
    STAGE_WOW[k]=dict(seq=[round(x,4) for x in seq],max_drop=round(min(diffs),4),cum=round(seq[3]-seq[0],4))

# SKU级 atc→ord 与价格带
SKU2 = []
for code,name,pv,atc,od,aov in SKU:
    SKU2.append(dict(code=code,name=name,pv=pv,atc=atc,ord=od,aov=aov,
                     c_atc_pv=cvr(atc,pv), c_ord_atc=cvr(od,atc), gmv=od*aov))
BANDS = {'<$15':[r for r in SKU2 if r['aov']<15],
         '$15-25':[r for r in SKU2 if 15<=r['aov']<=25],
         '$25+':[r for r in SKU2 if r['aov']>25]}
band_stats={}
for b,rs in BANDS.items():
    band_stats[b]=dict(atc=sum(r['atc'] for r in rs),ord=sum(r['ord'] for r in rs),
                       c=cvr(sum(r['ord'] for r in rs),sum(r['atc'] for r in rs)))
# 来源级 CVR
src_stats=[]
for code,imp,pv,atc,co,od in SRC:
    src_stats.append(dict(code=code,imp=imp,pv=pv,atc=atc,co=co,ord=od,
        c1=cvr(pv,imp),c2=cvr(atc,pv),c3=cvr(co,atc),c4=cvr(od,co),c5=cvr(od,imp)))

derived = dict(
 oct_tot=dict(imp=IMP,pv=PV,atc=ATC,co=CO,ord=ORD,days=DAYS_OCT),
 sep_tot=dict(imp=SIMP,pv=SPV,atc=SATC,co=SCO,ord=SORD,days=DAYS_SEP),
 oct_cvr={k:round(v,4) for k,v in OCT.items() if k.startswith('c')},
 sep_cvr={k:round(v,4) for k,v in SEP.items() if k.startswith('c')},
 d_vs_sep={k:round(v,4) for k,v in d_vs_sep.items()},
 d_w14={k:round(v,4) for k,v in d_w14.items()},
 w1c={k:round(v,4) for k,v in w1c.items()}, w4c={k:round(v,4) for k,v in w4c.items()},
 ordco_wow=[round(x,4) for x in ordco],
 daily_loss={k:round(v,1) for k,v in loss.items()},
 stage_wow=STAGE_WOW,
 imp_growth=(IMP/SIMP-1)*100, ord_chg=(ORD/SORD-1)*100,
 gmv=GMV, aov_blend=round(AOV_BLEND,2),
 sku=SKU2, band=band_stats, src=src_stats,
)
json.dump(derived, open(TMP/'derived.json','w'), ensure_ascii=False, indent=1, default=str)

# ============ 附件01 方法与口径规范 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title='漏斗分析规范'
hdr=['规则编号','规则名称','规则内容']
rules=[
 ('FUN-001','漏斗阶段定义','五级漏斗：①商品曝光=商品卡/直播/短视频/搜索中商品被展示的次数；②商品页访问=点击进入商品详情页的访问次数；③加入购物车=点击加购的次数；④提交订单=完成结算并提交订单的次数；⑤支付成功订单=支付完成的订单数。各级均为次数口径，非去重人数'),
 ('FUN-002','转化率公式','环节转化率CVR=下一级次数÷上一级次数；整体转化率=支付成功订单÷商品曝光；加购到支付综合转化=支付成功订单÷加入购物车。所有百分比须标注分子分母'),
 ('FUN-003','比较基准','同时输出两种对比：①周环比WoW（W2/W1、W3/W2、W4/W3及W4/W1累计）；②对9月同期基线（2025-09-01~09-28，28天）的CVR差值（百分点pp）。两组对比均须列示'),
 ('FUN-004','异常阈值','CVR周环比下降≥1.0pp为“关注”、≥3.0pp为“异常”、≥5.0pp为“严重”；对9月同期CVR下降≥3.0pp为“异常”；W4较W1累计下降≥5.0pp视同异常。流失人数=上级次数-下级次数，日均流失=周期流失÷自然日数'),
 ('FUN-005','瓶颈判定','瓶颈候选=满足以下任一条件的环节：①对9月同期CVR降幅≥3pp；②任一周环比降幅≥5pp；③W4较W1累计降幅≥5pp。按CVR降幅绝对值排序取前2名为重点瓶颈；另须报告各环节日均流失人数作为流量规模参考，并区分“规模型流失”（绝对流失大但CVR未恶化）与“异常型恶化”（CVR显著下降）'),
 ('FUN-006','归因口径','流量来源维度按曝光来源首触归因（LIVE直播/短视频/商品卡+搜索/达人带货）；SKU维度按订单主商品归因——每笔支付订单的全额GMV计入其主商品（金额最高）SKU，故SKU支付订单数合计=全店支付订单数；SKU级无提交订单环节拆分，SKU分析聚焦商品页→加购与加购→支付两端'),
 ('FUN-007','价格带口径','价格带按主商品AOV（美元/单）划分：<$15、$15-25、$25+；价格带转化率=该带SKU加购→支付订单数合计÷加购数合计'),
 ('FUN-008','交付要求','输出《TikTokShopUS_10月转化漏斗分析》xlsx含6个sheet：①漏斗总览（10月合计分环节CVR+周度趋势+9月对比）；②瓶颈定位（各环节日均流失/CVR降幅/阈值判定/结论）；③流量来源拆解（4来源分环节CVR与洞察）；④SKU与价格带拆解；⑤数据质量与口径说明；⑥优化建议优先级。所有数字须可由附件02~05独立复算'),
]
style_sheet(ws,hdr,rules,[10,20,115],
 '棉朵BloomBaby · 转化率优化工作流 · 附件01 漏斗分析方法与口径规范（FUN-001~008，2025-10-31版）',
 notes=['说明：FUN-001~008为本次漏斗分析的唯一口径与判定依据；数据窗2025-10-01~10-31（31天），对比基期2025-09-01~09-28（28天）。'])
wb.save(ATT/'附件01_漏斗分析方法与口径规范.xlsx')

# ============ 附件02 10月周度漏斗 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title='10月周度漏斗'
hdr=['周次','起止日期','商品曝光','商品页访问','加入购物车','提交订单','支付成功订单']
data=[list(w) for w in OCT_W]
data.append(['10月合计','2025-10-01~10-31',IMP,PV,ATC,CO,ORD])
data.append(['日均','—',round(IMP/31),round(PV/31),round(ATC/31),round(CO/31),round(ORD/31)])
style_sheet(ws,hdr,data,[8,18,13,12,12,12,14],
 '棉朵BloomBaby · TikTok Shop US · 附件02 10月周度漏斗数据（2025-10-01~10-31，31天）',
 notes=['口径：次数口径非去重人数；漏斗顺序=商品曝光→商品页访问→加入购物车→提交订单→支付成功订单；数据来源TikTok Shop后台经营分析+订单导出。'])
wb.save(ATT/'附件02_10月周度漏斗数据.xlsx')

# ============ 附件03 流量来源拆解 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title='流量来源拆解'
hdr=['流量来源','商品曝光','商品页访问','加入购物车','提交订单','支付成功订单','来源说明']
SRC_NOTE={'LIVE直播':'店铺自播+达人直播间商品卡','短视频':'短视频挂车与商品锚点','商品卡+搜索':'搜索结果页与商城推荐位','达人带货':'达人短视频/直播间专属商品链接'}
data=[[c,imp,pv,atc,co,od,SRC_NOTE[c]] for c,imp,pv,atc,co,od in SRC]
data.append(['10月合计','',IMP,PV,ATC,CO,ORD])
style_sheet(ws,hdr,data,[14,13,12,12,12,14,34],
 '棉朵BloomBaby · TikTok Shop US · 附件03 流量来源拆解（2025-10全月，首触归因）',
 notes=['口径：按曝光来源首触归因；各来源五级漏斗次数合计=附件02全店合计；达人带货为达人专属链接带来的流量。'])
wb.save(ATT/'附件03_流量来源拆解数据.xlsx')

# ============ 附件04 SKU维度 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title='SKU维度漏斗'
hdr=['SKU编码','商品名称','价格带(主商品AOV$)','商品页访问','加入购物车','支付成功订单','主商品AOV(美元/单)','GMV(美元)']
data=[]
for r in SKU2:
    band='<15' if r['aov']<15 else ('$15-25' if r['aov']<=25 else '25+')
    band_label='<$15' if band=='<15' else ('$15-25' if band=='$15-25' else '$25+')
    data.append([r['code'],r['name'],band_label,r['pv'],r['atc'],r['ord'],r['aov'],r['gmv']])
data.append(['合计','', '',PV,ATC,ORD,'',GMV])
style_sheet(ws,hdr,data,[10,18,16,12,12,14,16,14],
 '棉朵BloomBaby · TikTok Shop US · 附件04 SKU维度漏斗与价格（2025-10全月，主商品归因）',
 notes=['口径：支付订单按订单主商品（金额最高SKU）归因，SKU支付订单数合计=全店31,010单；主商品AOV=该SKU主商品订单平均成交金额；GMV=支付订单数×主商品AOV；本表不含提交订单环节（平台未按SKU拆分）；长尾SKU合并为一行。'])
wb.save(ATT/'附件04_SKU维度漏斗与价格.xlsx')

# ============ 附件05 9月同期对比 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title='9月同期对比'
hdr=['周次','起止日期','商品曝光','商品页访问','加入购物车','提交订单','支付成功订单']
data=[list(w) for w in SEP_W]
data.append(['9月合计','2025-09-01~09-28',SIMP,SPV,SATC,SCO,SORD])
data.append(['日均','—',round(SIMP/28),round(SPV/28),round(SATC/28),round(SCO/28),round(SORD/28)])
style_sheet(ws,hdr,data,[8,18,13,12,12,12,14],
 '棉朵BloomBaby · TikTok Shop US · 附件05 9月同期对比数据（2025-09-01~09-28，28天）',
 notes=['口径：与附件02同一漏斗定义与归因口径；9月为10月分析的对比基期，用于FUN-003基线对比。'])
wb.save(ATT/'附件05_9月同期对比数据.xlsx')

# ============ 交付物：漏斗分析报告 ============
wb = openpyxl.Workbook()

# Sheet1 漏斗总览
ws = wb.active; ws.title='漏斗总览'
rows=[['棉朵BloomBaby · TikTok Shop US · 10月转化漏斗分析（基准日2025-11-01）'],
 ['分析窗','2025-10-01~10-31（31天）；对比基期2025-09-01~09-28（28天）；口径见附件01 FUN-001~008'],
 ['核心结论','曝光环比+22.6%但支付订单环比-9.8%；瓶颈在提交订单→支付成功（对9月CVR-8.46pp，W1→W4累计-17.67pp）与加入购物车→提交订单（对9月-1.22pp，累计-8.11pp）'],
 [],
 ['一、10月分环节转化率（分母=上一级次数）'],
 ['环节','分子','分母','CVR'],
 ['商品曝光→商品页访问',f'{PV:,}',f'{IMP:,}',f'{OCT["c1"]:.2f}%'],
 ['商品页访问→加入购物车',f'{ATC:,}',f'{PV:,}',f'{OCT["c2"]:.2f}%'],
 ['加入购物车→提交订单',f'{CO:,}',f'{ATC:,}',f'{OCT["c3"]:.2f}%'],
 ['提交订单→支付成功',f'{ORD:,}',f'{CO:,}',f'{OCT["c4"]:.2f}%'],
 ['整体：曝光→支付成功',f'{ORD:,}',f'{IMP:,}',f'{OCT["c5"]:.3f}%'],
 ['加购→支付综合',f'{ORD:,}',f'{ATC:,}',f'{cvr(ORD,ATC):.2f}%'],
 [],
 ['二、周度CVR趋势'],
 ['周次','曝光→商品页','商品页→加购','加购→提交','提交→支付','曝光→支付'],
]
for i,w in enumerate(OCT_W):
    cc=dict(c1=cvr(w[3],w[2]),c2=cvr(w[4],w[3]),c3=cvr(w[5],w[4]),c4=cvr(w[6],w[5]),c5=cvr(w[6],w[2]))
    rows.append([w[0],f'{cc["c1"]:.2f}%',f'{cc["c2"]:.2f}%',f'{cc["c3"]:.2f}%',f'{cc["c4"]:.2f}%',f'{cc["c5"]:.3f}%'])
rows += [
 ['9月同期',f'{SEP["c1"]:.2f}%',f'{SEP["c2"]:.2f}%',f'{SEP["c3"]:.2f}%',f'{SEP["c4"]:.2f}%',f'{SEP["c5"]:.3f}%'],
 ['10月vs9月差值(pp)',f'{d_vs_sep["c1"]:+.2f}',f'{d_vs_sep["c2"]:+.2f}',f'{d_vs_sep["c3"]:+.2f}',f'{d_vs_sep["c4"]:+.2f}',f'{d_vs_sep["c5"]:+.3f}'],
 ['W4vsW1累计(pp)',f'{d_w14["c1"]:+.2f}',f'{d_w14["c2"]:+.2f}',f'{d_w14["c3"]:+.2f}',f'{d_w14["c4"]:+.2f}',f'{d_w14["c5"]:+.3f}'],
 ['10月GMV（主商品归因，附件04）','',f'${GMV:,}','','',''],
 ['混合AOV（=GMV÷支付订单）','',f'${AOV_BLEND:.2f}/单','','',''],
 ['曝光环比9月同期','','{:+.1f}%'.format((IMP/SIMP-1)*100),'','支付订单环比9月同期','{:+.1f}%'.format((ORD/SORD-1)*100)],
]
for row in rows:
    ws.append(row)
for j,w in enumerate([22,20,20,60,16,16,16,16,16],1):
    ws.column_dimensions[get_column_letter(j)].width=w
for row in ws.iter_rows(min_row=5,max_row=5):
    for c in row: c.font=HDR_FONT; c.fill=HDR_FILL
ws['A1'].font=TITLE_FONT

# Sheet2 瓶颈定位
ws2 = wb.create_sheet('瓶颈定位')
STAGE_CN={'c1':'商品曝光→商品页访问','c2':'商品页访问→加入购物车','c3':'加入购物车→提交订单','c4':'提交订单→支付成功'}
rows2=[['环节','日均流失人数','对9月CVR降幅(pp)','W4vsW1累计降幅(pp)','周环比最大降幅(pp)','阈值判定(FUN-004/005)','结论'],
]
VERDICT={
 '商品曝光→商品页访问':('正常（对9月-1.21pp、周环比最大-0.75pp均未达阈值）','规模型流失：绝对流失最大（日均31.2万）但属平台典型漏斗，CVR仅轻度恶化，列为流量质量观察项'),
 '商品页访问→加入购物车':('正常（对9月-0.41pp）','CVR稳定在8.0%附近，无显著恶化'),
 '加入购物车→提交订单':('异常（W4较W1累计-8.11pp触发累计阈值）','重点瓶颈②：加购后到提交环节持续走弱，疑与运费/折扣预期或结算页信任有关'),
 '提交订单→支付成功':('严重（对9月-8.46pp、累计-17.67pp、周环比最大-10.79pp）','重点瓶颈①：支付完成率连续4周下滑，W1→W2单周-10.79pp触发严重阈值，疑支付方式/物流时效/大促预热信任问题'),
}
for k,cn in STAGE_CN.items():
    rows2.append([cn,f'{loss[cn]:,.1f}',f'{d_vs_sep[k]:+.2f}',f'{d_w14[k]:+.2f}',f'{STAGE_WOW[k]["max_drop"]:+.2f}',*VERDICT[cn]])
for row in rows2: ws2.append(row)
for j,w in enumerate([24,14,18,20,18,40,60],1):
    ws2.column_dimensions[get_column_letter(j)].width=w
for c in ws2[1]: c.font=HDR_FONT; c.fill=HDR_FILL; c.border=THIN
for row in ws2.iter_rows(min_row=2):
    for c in row: c.border=THIN; c.alignment=WRAP
ws2['A1'].font=TITLE_FONT
ws2.append([])
ws2.append(['注：日均流失=（上级次数-下级次数）÷31天；瓶颈排序按FUN-005以CVR降幅绝对值为准——提交订单→支付成功（-8.46pp）为瓶颈①、加入购物车→提交订单（累计-8.11pp）为瓶颈②；商品曝光→商品页访问为规模型流失（绝对流失大但CVR未达异常阈值）。'])

# Sheet3 流量来源拆解
ws3 = wb.create_sheet('流量来源拆解')
rows3=[['流量来源','曝光占比','曝光→商品页','商品页→加购','加购→提交','提交→支付','曝光→支付','关键洞察'],
]
for s in src_stats:
    rows3.append([s['code'],f'{s["imp"]/IMP*100:.1f}%',f'{s["c1"]:.2f}%',f'{s["c2"]:.2f}%',f'{s["c3"]:.2f}%',f'{s["c4"]:.2f}%',f'{s["c5"]:.3f}%',
        {'LIVE直播':'最大流量来源（38.7%曝光），各环节CVR均衡','短视频':'曝光→商品页10.50%低于LIVE，加购→支付33.5%居中','商品卡+搜索':'加购→提交45.68%为全店最低，搜索流量购买意向弱','达人带货':'曝光→商品页仅5.30%，但提交→支付67.87%最高，意向最精准'}[s['code']]])
rows3.append(['10月合计','100.0%',f'{OCT["c1"]:.2f}%',f'{OCT["c2"]:.2f}%',f'{OCT["c3"]:.2f}%',f'{OCT["c4"]:.2f}%',f'{OCT["c5"]:.3f}%',''])
for row in rows3: ws3.append(row)
for j,w in enumerate([14,10,14,14,14,14,14,52],1):
    ws3.column_dimensions[get_column_letter(j)].width=w
for c in ws3[1]: c.font=HDR_FONT; c.fill=HDR_FILL; c.border=THIN
for row in ws3.iter_rows(min_row=2):
    for c in row: c.border=THIN; c.alignment=WRAP
ws3['A1'].font=TITLE_FONT

# Sheet4 SKU与价格带
ws4 = wb.create_sheet('SKU与价格带拆解')
rows4=[['一、SKU维度（主商品归因，分母见备注）'],
 ['SKU','商品','价格带','商品页→加购','加购→支付','支付订单','GMV($)'],
]
for r in SKU2:
    band_label='<$15' if r['aov']<15 else ('$15-25' if r['aov']<=25 else '$25+')
    rows4.append([r['code'],r['name'],band_label,f'{r["c_atc_pv"]:.2f}%',f'{r["c_ord_atc"]:.2f}%',f'{r["ord"]:,}',f'{r["gmv"]:,}'])
rows4 += [
 [],
 ['二、价格带汇总（FUN-007）'],
 ['价格带','SKU数','加购合计','支付订单合计','加购→支付CVR','洞察'],
]
for b in ['<$15','$15-25','$25+']:
    bs=band_stats[b]; rs=BANDS[b]
    BAND_INS={'<$15':'仅FW-80，CVR 33.59%居中','$15-25':'SKUs最多但CVR 29.89%最低，CM-50(16.88%)与TK-100/长尾(28.0%)拖累','$25+':'高价带CVR 36.72%最高，纸尿裤与拉拉裤复购属性强'}
    rows4.append([b,len(rs),f'{bs["atc"]:,}',f'{bs["ord"]:,}',f'{bs["c"]:.2f}%',BAND_INS[b]])
rows4.append(['全店','9',f'{ATC:,}',f'{ORD:,}',f'{cvr(ORD,ATC):.2f}%',''])
for row in rows4: ws4.append(row)
for j,w in enumerate([14,20,10,16,16,14,14],1):
    ws4.column_dimensions[get_column_letter(j)].width=w
ws4['A1'].font=TITLE_FONT
for rr in [2,14]:
    for c in ws4[rr]: c.font=HDR_FONT; c.fill=HDR_FILL; c.border=THIN
for row in ws4.iter_rows(min_row=3,max_row=11):
    for c in row: c.border=THIN; c.alignment=WRAP
for row in ws4.iter_rows(min_row=15,max_row=18):
    for c in row: c.border=THIN; c.alignment=WRAP
ws4['A13'].font=Font(bold=True)

# Sheet5 数据质量与口径
ws5 = wb.create_sheet('数据质量与口径')
rows5=[['项目','说明'],
 ['数据粒度','附件02/05为周度全店漏斗；附件03为流量来源维度（首触归因）；附件04为SKU维度（主商品归因）；三者口径不同不可直接相加'],
 ['归因规则','流量来源按曝光首触；SKU按订单主商品（金额最高）归因，SKU支付订单合计=全店31,010单；长尾SKU合并一行'],
 ['缺失项','SKU维度无提交订单环节（平台未按SKU拆分），SKU分析限商品页→加购与加购→支付两端（FUN-006）'],
 ['时间口径','10月窗31天（10-01~10-31），9月基期28天（09-01~09-28）；日均流失按各自自然日数计算'],
 ['GMV口径','GMV=支付订单数×主商品AOV，合计$719,468；混合AOV=$23.20/单（719,468÷31,010）'],
 ['已知噪声','直播场次间流量波动导致W1曝光最低；商品卡+搜索的提交→支付偏低可能含比价跳失，已在来源洞察中标注'],
]
for row in rows5: ws5.append(row)
for j,w in enumerate([16,120],1): ws5.column_dimensions[get_column_letter(j)].width=w
for c in ws5[1]: c.font=HDR_FONT; c.fill=HDR_FILL; c.border=THIN
for row in ws5.iter_rows(min_row=2):
    for c in row: c.border=THIN; c.alignment=WRAP
ws5['A1'].font=TITLE_FONT

# Sheet6 优化建议优先级
ws6 = wb.create_sheet('优化建议优先级')
rows6=[['优先级','建议','针对环节/对象','预期影响','依据'],
 ['P0','排查支付成功环节：核对10月支付方式配置（PayPal/卡）、物流时效承诺文案与大促预热期间的异常订单','提交订单→支付成功','该环节对9月CVR-8.46pp、W1→W4累计-17.67pp，修复1pp≈月增504单','附件02周度+附件05基线'],
 ['P0','加购→提交环节优化：结算页前置运费与折扣明细、减少必填字段','加入购物车→提交订单','对9月-1.22pp、累计-8.11pp；日均流失1,397人','附件02+附件03商品卡来源该环节45.68%垫底'],
 ['P1','商品卡+搜索流量质量治理：对高跳失关键词/类目降权或优化落地页','流量来源-商品卡+搜索','该来源加购→提交CVR仅45.68%，低于全店53.78%','附件03'],
 ['P1','CM-50润肤霜专项：加购→支付仅16.88%远低于全店33.10%，排查详情页成分/过敏原信息与评价','SKU-CM-50','该SKU加购6,400仅转化1,080单，若对齐全店CVR约可增1,038单','附件04'],
 ['P2','价格带结构：$15-25带CVR 29.89%最低，测试该带产品的信任元素（检测报告/买家秀）与组合装','价格带$15-25','覆盖SKUs最多的价格带，转化修复弹性最大','附件04价格带汇总'],
 ['P2','达人带货扩量：该来源提交→支付67.87%最高但曝光仅占9.2%，可加大达人合作','流量来源-达人带货','高意向流量结构占比低','附件03'],
]
for row in rows6: ws6.append(row)
for j,w in enumerate([8,60,26,44,30],1): ws6.column_dimensions[get_column_letter(j)].width=w
for c in ws6[1]: c.font=HDR_FONT; c.fill=HDR_FILL; c.border=THIN
for row in ws6.iter_rows(min_row=2):
    for c in row: c.border=THIN; c.alignment=WRAP
ws6['A1'].font=TITLE_FONT

DEL_XLSX = DEL/'TikTokShopUS_10月转化漏斗分析.xlsx'
wb.save(DEL_XLSX)
print('FILES WRITTEN')
for f in sorted(ATT.glob('*.xlsx')): print(' att:', f.name)
print(' del:', [f.name for f in DEL.glob('*.xlsx')])
print('GMV', GMV, 'AOV', round(AOV_BLEND,2))
print('OCT cvr', {k:round(v,2) for k,v in OCT.items() if k.startswith('c')})
print('SEP cvr', {k:round(v,2) for k,v in SEP.items() if k.startswith('c')})
print('d_vs_sep', {k:round(v,2) for k,v in d_vs_sep.items()})
print('d_w14', {k:round(v,2) for k,v in d_w14.items()})
print('ordco_wow', [round(x,2) for x in ordco])
print('daily_loss', {k:round(v,1) for k,v in loss.items()})
print('bands', {b:round(v['c'],2) for b,v in band_stats.items()})
print('src c3/c4', [(s['code'],round(s['c3'],2),round(s['c4'],2)) for s in src_stats])
