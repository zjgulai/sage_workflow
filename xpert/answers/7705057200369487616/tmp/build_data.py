#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057200369487616 · 商品组合规划工作流/划分商品价格带
生成 attachments(4份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
世界观：棉朵BloomBaby，基准日2025-11-01，销量窗口2025-08-01~10-31（90天）。
"""
import json, os
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments')
DEL = os.path.join(BASE, 'deliverables')
TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============ 1. SKU主数据（SKU总表裁剪，27个SKU） ============
# sku, name, cat1, cat2, msrp, 成本USD, 毛利率目标, 生命周期, 库龄风险, week_avg(件/周)
SKU = [
 ('BB-1000','轻便婴儿车','出行','婴儿车',199,86,0.48,'成长期','低',267),
 ('BB-1100','双人折叠婴儿车','出行','婴儿车',289,132,0.46,'成长期','低',224),
 ('CS-200','提篮式安全座椅','出行','安全座椅',139,58,0.51,'成长期','低',82),
 ('MB-300','新生儿提篮','出行','提篮',119,45,0.49,'成长期','中',147),
 ('HT-01','婴儿背带','出行','背带',34.9,9.5,0.49,'成熟期','低',381),
 ('BB-Rain','婴儿车雨罩','配件','雨具',14.9,3.5,0.52,'季节性','高',167),
 ('NB-DB01','纸尿裤日用NB','消耗品','纸尿裤',9.9,3.2,0.52,'成熟期','低',101),
 ('NB-DB02','纸尿裤夜用NB+','消耗品','纸尿裤',11.9,3.8,0.51,'成熟期','低',221),
 ('NB-Pull','拉拉裤NB','消耗品','纸尿裤',12.9,4.1,0.50,'成熟期','低',273),
 ('FW-80','婴儿湿巾80抽','消耗品','湿巾',4.9,1.1,0.55,'成熟期','低',75),
 ('BF-150','防胀气奶瓶150ml','喂养','奶瓶',8.9,2.4,0.54,'成长期','低',225),
 ('BF-250','防胀气奶瓶250ml','喂养','奶瓶',9.9,2.8,0.53,'成长期','低',278),
 ('FM-02','辅食料理机','喂养','辅食电器',69,24,0.50,'成长期','中',211),
 ('SC-250','吸管杯250ml','喂养','学饮杯',12.9,3.2,0.52,'成长期','低',276),
 ('PT-03','恒温水壶1.5L','喂养','水具',32.9,8.4,0.51,'成熟期','低',373),
 ('BS-4P','婴儿床品4件套','家居','床品',39.9,11,0.51,'成熟期','低',96),
 ('CM-90','护脊婴儿床垫90×190','家居','床垫',99,38,0.47,'成长期','中',323),
 ('MP-60','隔尿床笠60×80','家居','床品',10.9,2.8,0.53,'成熟期','低',263),
 ('SW-01','防惊跳睡袋','家居','睡袋',27.9,7.8,0.50,'季节性','高',366),
 ('NP-01','婴儿床围护栏','家居','安全护栏',44.9,12,0.48,'成熟期','低',108),
 ('BS-300','二类婴儿洗发沐浴','洗护','洗护',8.9,2.2,0.52,'成熟期','低',391),
 ('CM-50','护臀膏50ml','洗护','护肤',7.9,1.6,0.54,'成熟期','低',136),
 ('TK-100','早教积木100pcs','玩具','益智玩具',24.9,6.5,0.50,'成熟期','中',368),
 ('SW-60','婴儿感统球60cm','玩具','感统玩具',19.9,4.8,0.51,'成熟期','中',180),
 ('TK-Xmas','圣诞主题积木','玩具','益智玩具',34.9,8.9,0.49,'季节性','高',310),
 ('TP-02','婴儿体温计额温枪','健康','监测',29.9,7.2,0.52,'成熟期','低',118),
 ('CM-Winter','加厚连体睡衣NB','服饰','服饰',22.9,5.2,0.50,'季节性','高',295),
]

# ============ 2. 近90天销量与成交均价（2025-08-01~10-31） ============
# realized_price: 各渠道成交均价（USD，≈MSRP×折扣）；qty90: 90天销量件数
RP = {'BB-1000':184.9,'BB-1100':268.5,'CS-200':126.4,'MB-300':109.8,'HT-01':32.1,'BB-Rain':13.6,
      'NB-DB01':8.9,'NB-DB02':10.8,'NB-Pull':11.7,'FW-80':4.4,
      'BF-150':8.1,'BF-250':9.0,'FM-02':62.5,'SC-250':11.8,'PT-03':30.2,
      'BS-4P':36.5,'CM-90':90.2,'MP-60':9.9,'SW-01':25.6,'NP-01':41.5,
      'BS-300':8.0,'CM-50':7.1,'TK-100':22.8,'SW-60':18.2,'TK-Xmas':32.0,
      'TP-02':27.4,'CM-Winter':21.0}
# 季节系数（90天销量=week_avg×90/7×sf）
SF = {'BB-1000':1.05,'BB-1100':1.02,'CS-200':0.98,'MB-300':0.72,'HT-01':1.00,'BB-Rain':0.78,
      'NB-DB01':1.08,'NB-DB02':1.10,'NB-Pull':1.12,'FW-80':1.15,
      'BF-150':1.02,'BF-250':1.04,'FM-02':0.95,'SC-250':1.00,'PT-03':0.98,
      'BS-4P':1.00,'CM-90':1.03,'MP-60':1.05,'SW-01':1.08,'NP-01':1.00,
      'BS-300':0.92,'CM-50':0.95,'TK-100':1.18,'SW-60':1.00,'TK-Xmas':1.22,
      'TP-02':1.00,'CM-Winter':1.12}
QTY = {s[0]: int(round(s[9]*90/7*SF[s[0]])) for s in SKU}

# ============ 3. 价格带划分（PB-002边界） ============
def band_of(msrp):
    if msrp < 15: return '引流入门带'
    if msrp < 50: return '走量主力带'
    if msrp < 120: return '品质升级带'
    return '形象旗舰带'
BANDS = ['引流入门带','走量主力带','品质升级带','形象旗舰带']
ROLE = {'引流入门带':'引流款','走量主力带':'走量款','品质升级带':'利润款','形象旗舰带':'形象款'}

sku_rows = []
for s in SKU:
    sku,name,cat1,cat2,msrp,cost,margin,life,aging,wavg = s
    qty = QTY[sku]; rp = RP[sku]; gmv = round(qty*rp,2)
    sku_rows.append(dict(sku=sku,name=name,cat1=cat1,cat2=cat2,msrp=msrp,rp=rp,
                         band=band_of(msrp),qty=qty,gmv=gmv,life=life,margin=margin,cost=cost))
TOT_QTY = sum(r['qty'] for r in sku_rows)
TOT_GMV = sum(r['gmv'] for r in sku_rows)

band_rows = []
for b in BANDS:
    rows = [r for r in sku_rows if r['band']==b]
    q = sum(r['qty'] for r in rows); g = sum(r['gmv'] for r in rows)
    band_rows.append(dict(band=b, n=len(rows), qty=q, gmv=g,
        qty_share=q/TOT_QTY*100, gmv_share=g/TOT_GMV*100,
        avg_msrp=sum(r['msrp'] for r in rows)/len(rows) if rows else 0,
        avg_margin=sum(r['margin'] for r in rows)/len(rows) if rows else 0,
        role=ROLE[b]))

# 类目覆盖检查（PB-006）
cat_rows = []
CATS = sorted(set(r['cat1'] for r in sku_rows))
for c in CATS:
    rows = [r for r in sku_rows if r['cat1']==c]
    bands_present = sorted(set(r['band'] for r in rows), key=BANDS.index)
    has_entry_or_vol = any(b in bands_present for b in ('引流入门带','走量主力带'))
    gap = len(BANDS) - len(bands_present)
    if len(rows) < 2 or len(bands_present) < 2 or not has_entry_or_vol:
        flag = '价格断层'
        if len(bands_present)==1 and bands_present[0]=='引流入门带': note='仅覆盖入门带，缺走量/品质/旗舰，价格结构单一化'
        elif len(bands_present)==1 and bands_present[0]=='走量主力带': note='仅覆盖走量带，缺入门引流与高价带，断层明显'
        elif len(rows)<2: note='类目SKU数<2，价格带结构不成立'
        else: note='缺入门/走量带，高价化风险'
    else:
        flag='正常'; note=''
    cat_rows.append(dict(cat=c,n=len(rows),bands=bands_present,gap=gap,flag=flag,note=note))

# 集中度预警（PB-007）
conc = [b for b in band_rows if b['n']/len(sku_rows)*100 > 50 or b['gmv_share'] > 60]

# 竞品基准（PB-008）
# Amazon US 母婴同品类Top200价格带分布（SKU数占比 / GMV占比）
BENCH = {'引流入门带':(34.0,20.0),'走量主力带':(38.0,33.0),'品质升级带':(19.0,27.0),'形象旗舰带':(9.0,20.0)}
bench_rows = []
for b in BANDS:
    br = next(x for x in band_rows if x['band']==b)
    sku_diff = br['n']/len(sku_rows)*100 - BENCH[b][0]
    gmv_diff = br['gmv_share'] - BENCH[b][1]
    flag = '显著偏离' if abs(gmv_diff) > 10 else ''
    bench_rows.append(dict(band=b, our_sku=br['n']/len(sku_rows)*100, bench_sku=BENCH[b][0],
                           our_gmv=br['gmv_share'], bench_gmv=BENCH[b][1],
                           gmv_diff=gmv_diff, flag=flag))

summary = dict(tot_qty=TOT_QTY, tot_gmv=round(TOT_GMV,2), n_sku=len(sku_rows),
               bands=band_rows, cats=cat_rows, bench=bench_rows,
               n_flag=sum(1 for c in cat_rows if c['flag']=='价格断层'),
               conc_bands=[b['band'] for b in conc])
print(json.dumps(summary, ensure_ascii=False, indent=1, default=str))
json.dump(dict(sku=sku_rows, bands=band_rows, cats=cat_rows, bench=bench_rows,
               totals=dict(qty=TOT_QTY,gmv=TOT_GMV), summary=summary),
          open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1, default=str)

# ============ 4. xlsx 样式 ============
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
            elif isinstance(v,int) and j>1: c.number_format='#,##0'
        r += 1
    for j,w in enumerate(widths,1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = 'A4'

# ---------- 附件01 SKU主数据与价格 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title='SKU主数据'
hdr=['SKU编码','商品名称','一级类目','二级类目','建议零售价USD','采购成本USD','毛利率目标','生命周期','库龄风险']
data=[[s[0],s[1],s[2],s[3],s[4],s[5],f"{s[6]:.0%}",s[7],s[8]] for s in SKU]
style_sheet(ws,hdr,data,[10,20,8,12,14,12,10,9,9],
 '棉朵BloomBaby · 商品组合规划 · 附件01 SKU主数据（2025-10-31快照，27个SKU）',
 notes=['口径说明：①建议零售价为品牌统一零售价口径（USD），价格带划分基准价见附件03 PB-001；②毛利率目标为品类运营目标值，非实际毛利；③库龄风险=库存快照库龄>90天占比分档（低/中/高）。'])
wb.save(os.path.join(ATT,'附件01_SKU主数据与价格.xlsx'))

# ---------- 附件02 近90天销量与成交均价 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title='销量与均价'
hdr=['SKU编码','商品名称','一级类目','近90天销量(件)','成交均价USD','近90天GMV(USD)','销量周均(件)','生命周期']
data=[]
for r in sku_rows:
    data.append([r['sku'],r['name'],r['cat1'],r['qty'],f"${r['rp']}",f"${r['gmv']:,.2f}",
                 next(s[9] for s in SKU if s[0]==r['sku']),r['life']])
data.append(['合计','—','—',TOT_QTY,'—',f"${TOT_GMV:,.2f}",'—','—'])
style_sheet(ws,hdr,data,[10,20,8,14,12,15,12,9],
 '棉朵BloomBaby · 商品组合规划 · 附件02 近90天SKU销量与成交均价（2025-08-01~10-31）',
 notes=['口径说明：①销量为全渠道合计件数；②成交均价=该SKU近90天GMV÷销量的实际成交均价（USD，各渠道折扣后口径）；③GMV=销量×成交均价；④季节性SKU（TK-100/TK-Xmas/CM-Winter/SW-01/BB-Rain/MB-300）销量含季节系数。'])
wb.save(os.path.join(ATT,'附件02_近90天销量与成交均价.xlsx'))

# ---------- 附件03 价格带划分规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title='划分规则'
hdr=['规则编号','规则名称','规则内容']
rules=[
 ['PB-001','价格口径','价格带划分统一采用SKU主数据"建议零售价USD"（附件01）作为基准价；成交均价仅用于GMV与均价指标计算，不参与带归属判定'],
 ['PB-002','价格带边界','四档价格带：引流入门带 p<$15；走量主力带 $15≤p<$50；品质升级带 $50≤p<$120；形象旗舰带 p≥$120；边界值归入上带（$15→走量、$50→品质、$120→旗舰）'],
 ['PB-003','唯一归属','每个SKU按基准价唯一匹配一个价格带，不得跨带重复归属'],
 ['PB-004','销量与GMV口径','销量与GMV取近90天（2025-08-01~10-31）实际值；占比分母=全目录27个SKU合计；带级平均零售价=该带SKU建议零售价算术平均'],
 ['PB-005','带级角色定位','引流入门带→引流款；走量主力带→走量款；品质升级带→利润款；形象旗舰带→形象款；角色为默认映射，可结合断层/集中度检查调整'],
 ['PB-006','类目覆盖检查','每个一级类目应覆盖≥2个价格带且必须包含引流入门带或走量主力带；不满足者标记"价格断层"：仅单带覆盖、SKU数<2、或缺入门/走量带均判定断层'],
 ['PB-007','集中度预警','任一价格带SKU数占比>50%或GMV占比>60%→集中度预警；正常目录应呈哑铃或均匀分布'],
 ['PB-008','竞品基准对照','与附件04 Amazon US母婴同品类Top200价格带分布对比：带级GMV占比差绝对值>10pct→标记"显著偏离"并输出方向性建议'],
 ['PB-009','交付要求','输出《Q4商品价格带划分与组合建议表》：SKU价格带归属表、带级汇总表、类目覆盖与断层表、竞品基准对照与建议；所有占比须标注分母'],
]
style_sheet(ws,hdr,rules,[10,18,100],
 '棉朵BloomBaby · 商品组合规划 · 附件03 商品价格带划分规则与口径（2025-11-01版）',
 notes=['说明：以上PB-001~009为本次价格带划分的唯一依据；价格带边界、类目覆盖与集中度阈值均为硬性口径。'])
wb.save(os.path.join(ATT,'附件03_商品价格带划分规则与口径.xlsx'))

# ---------- 附件04 竞品价格带基准 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title='竞品基准'
hdr=['价格带','Amazon US Top200 SKU数占比(%)','Amazon US Top200 GMV占比(%)','样本说明']
data=[[b, BENCH[b][0], BENCH[b][1],
       {'引流入门带':'<$15','走量主力带':'$15-50','品质升级带':'$50-120','形象旗舰带':'≥$120'}[b]] for b in BANDS]
data.append(['合计',100.0,100.0,'Amazon US 母婴同品类(Baby Products)Top200 ASIN，2025-10爬取'])
style_sheet(ws,hdr,data,[14,22,22,44],
 '棉朵BloomBaby · 商品组合规划 · 附件04 竞品价格带基准（Amazon US母婴Top200，2025-10）',
 notes=['口径说明：①样本=Amazon US母婴同品类销量Top200 ASIN，价格为当前售价中位数口径；②SKU数占比=各带ASIN数÷200；③GMV占比=各带估算GMV÷总GMV；④本表为外部基准，仅用于PB-008对照，不作为我方划分依据。'])
wb.save(os.path.join(ATT,'附件04_竞品价格带基准.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
# Sheet1 SKU归属
ws = wb.active; ws.title='SKU价格带归属'
hdr=['SKU编码','商品名称','一级类目','二级类目','建议零售价USD','成交均价USD','价格带','带内角色','近90天销量(件)','近90天GMV(USD)','生命周期','毛利率目标']
data=[[r['sku'],r['name'],r['cat1'],r['cat2'],f"${r['msrp']}",f"${r['rp']}",r['band'],ROLE[r['band']],
       r['qty'],f"${r['gmv']:,.2f}",r['life'],f"{r['margin']:.0%}"] for r in sku_rows]
data.append(['合计','—','—','—','—','—','—','—',TOT_QTY,f"${TOT_GMV:,.2f}",'—','—'])
style_sheet(ws,hdr,data,[10,20,8,12,13,12,12,10,13,14,9,10],
 '棉朵BloomBaby · Q4商品价格带划分表（基准价=建议零售价，销量窗口2025-08-01~10-31）',
 notes=['口径说明：①价格带按PB-002边界以建议零售价唯一归属；②带内角色按PB-005默认映射；③占比计算见"价格带汇总"表。'])
# Sheet2 带级汇总
ws2 = wb.create_sheet('价格带汇总')
hdr2=['价格带','带内角色','SKU数','SKU数占比(%)','近90天销量(件)','销量占比(%)','近90天GMV(USD)','GMV占比(%)','平均零售价USD','平均毛利率目标']
data=[]
for b in band_rows:
    data.append([b['band'],b['role'],b['n'],f"{b['n']/len(sku_rows)*100:.1f}",f"{b['qty']:,}",
                 f"{b['qty_share']:.1f}",f"${b['gmv']:,.0f}",f"{b['gmv_share']:.1f}",
                 f"${b['avg_msrp']:.1f}",f"{b['avg_margin']:.0%}"])
data.append(['合计','—',len(sku_rows),'100.0',f"{TOT_QTY:,}",'100.0',f"${TOT_GMV:,.0f}",'100.0','—','—'])
style_sheet(ws2,hdr2,data,[14,10,8,11,14,10,15,10,14,14],
 '棉朵BloomBaby · 价格带级汇总（分母=全目录27个SKU，销量窗口90天）',
 notes=['口径说明：①SKU数占比=带内SKU数÷27；②销量/GMV占比分母=全目录90天合计；③集中度预警(PB-007)：SKU数占比>50%或GMV占比>60%触发，本期无触发。'])
# Sheet3 类目覆盖与断层
ws3 = wb.create_sheet('类目覆盖与断层')
hdr3=['一级类目','SKU数','覆盖价格带','缺失价格带','断层判定','说明']
data=[]
allb=set(BANDS)
for c in cat_rows:
    missing = [b for b in BANDS if b not in c['bands']]
    data.append([c['cat'],c['n'],'、'.join(c['bands']),'、'.join(missing),c['flag'],c['note']])
style_sheet(ws3,hdr3,data,[10,8,30,30,10,52],
 '棉朵BloomBaby · 类目价格带覆盖检查（PB-006）',
 notes=['口径说明：①断层判定=不满足"覆盖≥2个价格带且含入门/走量带"；②本期9个一级类目中6个标记价格断层。'])
# Sheet4 竞品对照与建议
ws4 = wb.create_sheet('竞品对照与建议')
hdr4=['价格带','我方SKU数占比(%)','市场SKU数占比(%)','我方GMV占比(%)','市场GMV占比(%)','GMV占比差(pct)','偏离判定','建议']
sug = {'引流入门带':'入门带SKU数占比40.7%高于市场34.0%，但GMV占比仅8.5%显著低于市场20.0%（差-11.5pct）：引流款供给充足但变现效率偏低，建议评估入门带折扣深度与连带销售设计',
       '走量主力带':'走量带SKU数占比37.0%与市场38.0%接近、GMV占比27.6%略低于市场33.0%，结构基本健康；建议维持主力价格带宽度',
       '品质升级带':'品质带SKU仅3个（FM-02/CM-90/MB-300），GMV占比19.5%低于市场27.0%（差-7.5pct，未达显著偏离线但方向偏弱）；建议在喂养/家居类目补充$50-120品质升级SKU',
       '形象旗舰带':'旗舰带仅3个SKU但GMV占比44.4%显著高于市场20.0%（差+24.4pct）：收入对大件高客单依赖度过高，建议监控婴儿车/安全座椅库存周转与价格弹性，分散收入结构风险'}
data=[]
for b in bench_rows:
    data.append([b['band'],f"{b['our_sku']:.1f}",f"{b['bench_sku']:.1f}",
                 f"{b['our_gmv']:.1f}",f"{b['bench_gmv']:.1f}",
                 f"{b['gmv_diff']:+.1f}",b['flag'],sug[b['band']]])
style_sheet(ws4,hdr4,data,[14,14,14,14,14,14,10,60],
 '棉朵BloomBaby · 价格带与竞品基准对照（PB-008，市场=Amazon US母婴Top200）',
 notes=['口径说明：①我方占比分母=全目录27 SKU/90天GMV；②市场占比见附件04；③GMV占比差绝对值>10pct判"显著偏离"。'])
wb.save(os.path.join(DEL,'Q4商品价格带划分与组合建议表.xlsx'))

print('FILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:',f)
print(' del:',os.listdir(DEL))
