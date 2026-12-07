#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056553313472291 · 商品质量标准工作流/识别商品质量风险（SKU×渠道维度）
生成 attachments(4份xlsx) + deliverables + tmp/derived.json
与任务3(供应商维度)差异化：本题评估对象=SKU×渠道单元格的市场端质量风险。
世界观：棉朵BloomBaby，基准日2025-11-01，窗口2024-11~2025-10。
"""
import json, os, random
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE,'attachments'); DEL=os.path.join(BASE,'deliverables'); TMP=os.path.join(BASE,'tmp')
os.makedirs(ATT,exist_ok=True); os.makedirs(DEL,exist_ok=True); os.makedirs(TMP,exist_ok=True)
rng = random.Random(20251201)

# ============ 1. SKU主数据 ============
# sku,name,一级类目,二级类目,week_avg,生命周期
SKU=[
 ('BB-1000','轻便婴儿车','出行','婴儿车',267,'正常'),('BB-1100','双人折叠婴儿车','出行','婴儿车',224,'正常'),
 ('CS-200','提篮式安全座椅','出行','安全座椅',82,'正常'),('MB-300','新生儿提篮','出行','提篮',147,'清库在售'),
 ('NB-DB01','纸尿裤日用NB','消耗品','纸尿裤',101,'正常'),('NB-DB02','纸尿裤夜用NB+','消耗品','纸尿裤',221,'正常'),
 ('NB-Pull','拉拉裤NB','消耗品','纸尿裤',273,'正常'),('FW-80','婴儿湿巾80抽','消耗品','湿巾',75,'正常'),
 ('BF-150','防胀气奶瓶150ml','喂养','奶瓶',225,'正常'),('BF-250','防胀气奶瓶250ml','喂养','奶瓶',278,'正常'),
 ('FM-02','辅食料理机','喂养','辅食电器',211,'正常'),('SC-250','吸管杯250ml','喂养','学饮杯',276,'正常'),
 ('BS-4P','婴儿床品4件套','家居','床品',96,'正常'),('CM-90','护脊婴儿床垫90×190','家居','床垫',323,'正常'),
 ('MP-60','隔尿床笠60×80','家居','床品',263,'正常'),('BS-300','二类婴儿洗发沐浴','洗护','洗护',391,'正常'),
 ('CM-50','护臀膏50ml','洗护','护肤',136,'正常'),('TK-100','早教积木100pcs','玩具','益智玩具',368,'正常'),
 ('SW-60','婴儿感统球60cm','玩具','感统玩具',180,'停采在售'),('HT-01','婴儿背带','出行','背带',381,'正常'),
 ('NP-01','婴儿床围护栏','家居','安全护栏',108,'正常'),('TP-02','婴儿体温计额温枪','健康','监测',118,'正常'),
 ('PT-03','恒温水壶1.5L','喂养','水具',373,'正常'),('SW-01','防惊跳睡袋','家居','睡袋',366,'正常'),
 ('BB-Rain','婴儿车雨罩','配件','雨具',167,'停采在售'),('CM-Winter','加厚连体睡衣NB','服饰','服饰',295,'正常'),
 ('TK-Xmas','圣诞主题积木','玩具','益智玩具',310,'新品'),
]
CHANNELS=['Amazon US','Amazon EU','独立站','TikTok Shop','Mercado Libre']
CH_CODE={'Amazon US':'AUS','Amazon EU':'AEU','独立站':'DTC','TikTok Shop':'TTS','Mercado Libre':'MEL'}
# 上架渠道（未列出的=未上线,不评估）
LISTING={
 'TK-Xmas':{'Amazon US','独立站','TikTok Shop'},
 'SW-60':{'Amazon US','独立站'},
 'BB-Rain':{'Amazon US','Amazon EU'},
 'MB-300':{'Amazon US','Amazon EU','独立站'},
}
def listed(sku,ch): return ch in LISTING.get(sku,set(CHANNELS))

# ============ 2. SKU×渠道 12个月聚合质量数据 ============
# 二级类目基础质量客诉率/退货率/差评率(%)
BASE={'纸尿裤':(0.95,2.6,4.5),'湿巾':(0.75,2.0,4.0),'奶瓶':(0.78,1.9,4.2),'辅食电器':(0.72,1.8,4.0),'学饮杯':(0.72,1.7,4.0),'水具':(0.72,1.7,4.0),
 '床品':(0.72,2.2,4.3),'床垫':(0.75,2.3,4.3),'安全护栏':(0.70,2.0,4.0),'睡袋':(0.75,2.4,4.2),
 '洗护':(0.82,1.6,4.5),'护肤':(0.80,1.6,4.5),'益智玩具':(0.85,2.5,4.8),'感统玩具':(0.85,2.5,4.8),
 '婴儿车':(0.65,1.8,4.0),'安全座椅':(0.68,2.0,4.2),'提篮':(0.68,2.0,4.2),'背带':(0.65,1.7,4.0),'雨具':(0.68,1.9,4.0),
 '监测':(0.65,1.5,3.8),'服饰':(0.78,2.2,4.5)}
# 渠道销量份额与渠道质量系数
CH_SHARE={'Amazon US':0.36,'Amazon EU':0.22,'独立站':0.16,'TikTok Shop':0.16,'Mercado Libre':0.10}
# SKU×渠道 客诉率放大系数(>1=高于品类基准)。缺省=1.0加噪声
COMP_F={
 ('BS-4P','Amazon US'):1.9,('BS-4P','Amazon EU'):1.8,('BS-4P','独立站'):1.9,('BS-4P','TikTok Shop'):2.2,('BS-4P','Mercado Libre'):1.6,  # 色牢度/起球系统性
 ('BF-150','Mercado Libre'):2.1,('BF-150','Amazon US'):1.35,('BF-150','独立站'):1.2,  # 墨西哥站密封圈/套装缺件
 ('NB-Pull','TikTok Shop'):1.8,('NB-Pull','Amazon US'):1.25,  # TTS尺码偏差客诉
 ('TK-Xmas','Amazon US'):1.7,('TK-Xmas','TikTok Shop'):1.5,   # 新品链接差评期
 ('CM-90','Amazon EU'):1.45,   # EU化学检测边缘
 ('BS-300','独立站'):1.3,      # 独立站赠品小样漏液
 ('TK-100','Mercado Libre'):1.3,
 ('SW-01','Amazon EU'):1.3,('SW-01','TikTok Shop'):1.35,  # 睡袋EU/TTS尺寸偏差
 ('PT-03','TikTok Shop'):1.25,
 ('CM-Winter','Amazon US'):1.4,('CM-Winter','Amazon EU'):1.35,('CM-Winter','独立站'):1.3,  # 服饰多渠道色差/缩水
}
RET_F={  # 退货率系数,与客诉部分联动
 ('BS-4P','Amazon US'):1.8,('BS-4P','Amazon EU'):1.7,('BS-4P','独立站'):1.6,('BS-4P','TikTok Shop'):1.9,('BS-4P','Mercado Libre'):1.5,
 ('BF-150','Mercado Libre'):2.0,('BF-150','Amazon US'):1.3,
 ('NB-Pull','TikTok Shop'):1.7,
 ('TK-Xmas','Amazon US'):1.6,('TK-Xmas','TikTok Shop'):1.4,
 ('CM-90','Amazon EU'):1.4,('BS-300','独立站'):1.25,('TK-100','Mercado Libre'):1.25,
}
NEG_F={  # 差评率系数
 ('BS-4P','TikTok Shop'):2.1,('BS-4P','Amazon US'):1.7,('BS-4P','Amazon EU'):1.6,
 ('BF-150','Mercado Libre'):1.9,('NB-Pull','TikTok Shop'):1.6,
 ('TK-Xmas','Amazon US'):1.8,('TK-Xmas','TikTok Shop'):1.5,
 ('CM-90','Amazon EU'):1.4,
}
# 特殊销量形态(月度系数乘到年销量)
SPECIAL={'SW-60':{8:0.5,9:0.3,10:0.15,11:0.05},'BB-Rain':{8:0.7,9:0.45,10:0.2,11:0.1},
         'MB-300':{i:0.88**i for i in range(12)},'TK-Xmas':{i:0.0 for i in range(10)}|{10:0.55,11:1.0}}
MONTHS=['2024-11','2024-12','2025-01','2025-02','2025-03','2025-04','2025-05','2025-06','2025-07','2025-08','2025-09','2025-10']

sku_map={s[0]:s for s in SKU}
cat2={s[0]:s[3] for s in SKU}
cells=[]   # 每SKU×渠道×月 行
for s in SKU:
    sku,name,c1,c2,wk,life=s
    br,rr,nr=BASE[c2]
    for ch in CHANNELS:
        if not listed(sku,ch): continue
        share=CH_SHARE[ch]*rng.uniform(0.75,1.3)   # SKU间渠道偏好差异
        # 年销量=周均×4.33×12×渠道份额×特殊形态年度系数(停采去化/清库/新品爬坡)
        life_factor=sum(SPECIAL.get(sku,{}).get(i,1.0) for i in range(12))/12
        annual=max(0,int(round(wk*4.33*12*share*life_factor*rng.uniform(0.92,1.08))))
        cf_c=COMP_F.get((sku,ch),1.0); cf_r=RET_F.get((sku,ch),1.0); cf_n=NEG_F.get((sku,ch),1.0)
        qcr=br/100*cf_c*rng.uniform(0.9,1.1); rtr=rr/100*cf_r*rng.uniform(0.9,1.1)
        # 年度聚合一次取整,避免月度取整在低销量单元格上抬高比率
        ms=annual
        qc=int(round(ms*qcr)); nqc=int(round(ms*qcr*0.55))
        qr=int(round(ms*rtr)); nqr=int(round(ms*rtr*0.7))
        rev=int(round(ms*rng.uniform(0.03,0.09)))
        neg=int(round(rev*(nr/100*cf_n*rng.uniform(0.85,1.15))))
        cells.append(dict(sku=sku,name=name,c1=c1,c2=c2,ch=ch,chc=CH_CODE[ch],life=life,
            sales=ms,qc=qc,nqc=nqc,qr=qr,nqr=nqr,rev=rev,neg=neg))

# ============ 3. 渠道基准 ============
bench={}
for ch in CHANNELS:
    cs=[c for c in cells if c['ch']==ch]
    ts=sum(c['sales'] for c in cs);tqc=sum(c['qc'] for c in cs);tqr=sum(c['qr'] for c in cs)
    trev=sum(c['rev'] for c in cs);tneg=sum(c['neg'] for c in cs)
    bench[ch]=dict(sales=ts,qc=tqc,qr=tqr,rev=trev,neg=tneg,
        comp=tqc/ts if ts else 0,ret=tqr/ts if ts else 0,neg_rate=tneg/trev if trev else 0)
print('渠道基准(客诉率%/退货率%/差评率%):')
for ch,v in bench.items():
    print(f"  {ch}: comp={v['comp']*100:.3f}% ret={v['ret']*100:.3f}% negrate={v['neg_rate']*100:.2f}% sales={v['sales']:,}")

# ============ 4. 单元格风险判定 QR-004~008 ============
MIN_SALES=400; MIN_REV=30
def grade_ratio(x): return '高' if x>1.5 else ('中' if x>=1.2 else '低')
for c in cells:
    ch=c['ch']; b=bench[ch]
    c['comp_rate']=c['qc']/c['sales'] if c['sales'] else 0
    c['ret_rate']=c['qr']/c['sales'] if c['sales'] else 0
    c['neg_rate']=c['neg']/c['rev'] if c['rev'] else 0
    c['comp_x']=c['comp_rate']/b['comp'] if b['comp'] else 0
    c['ret_x']=c['ret_rate']/b['ret'] if b['ret'] else 0
    c['neg_x']=c['neg_rate']/b['neg_rate'] if b['neg_rate'] else 0
    if c['sales']<MIN_SALES or c['rev']<MIN_REV:
        c['dims']={'质量客诉率':'数据不足','质量退货率':'数据不足','差评率':'数据不足'}
        c['level']='数据不足'
    else:
        c['dims']={'质量客诉率':grade_ratio(c['comp_x']),'质量退货率':grade_ratio(c['ret_x']),'差评率':grade_ratio(c['neg_x'])}
        nh=sum(1 for v in c['dims'].values() if v=='高'); nm=sum(1 for v in c['dims'].values() if v=='中')
        c['level']='高风险' if nh>=2 else ('中风险' if (nh==1 or nm>=2) else '低风险')

# SKU级汇总（QR-008：SKU评级由有效单元格聚合，数据不足单元格不参与取最高但计数）
sku_lvl={}
for s in SKU:
    sku=s[0]; cs=[c for c in cells if c['sku']==sku]
    listed_n=len(cs); high=sum(1 for c in cs if c['level']=='高风险'); mid=sum(1 for c in cs if c['level']=='中风险')
    data_ins=sum(1 for c in cs if c['level']=='数据不足')
    valid=[c for c in cs if c['level']!='数据不足']
    comp_xs=[c['comp_x'] for c in valid]
    systemic=sum(1 for x in comp_xs if x>1.2)   # 客诉率倍数>1.2(中风险及以上)的渠道数
    if not cs: lvl='未上线'
    elif not valid: lvl='数据不足'
    elif high>=1 or mid>=4: lvl='高风险'          # 任一高风险单元格或≥4个中风险单元格→SKU高风险
    elif mid>=2: lvl='中风险'                     # ≥2个中风险单元格→SKU中风险
    elif mid==1: lvl='低风险'                     # 仅1个中风险单元格仍为低风险(局部渠道问题)
    else: lvl='低风险'
    sku_lvl[sku]=dict(level=lvl,cells=cs,listed=listed_n,high=high,mid=mid,dins=data_ins,
                     systemic=systemic,comp_xs=comp_xs)
    print(f"{sku:10s} {lvl:6s} 单元格 高{high}/中{mid}/不足{data_ins} 系统性渠道数={systemic}")

# ============ 5. 系统性标记修正：中/高风险单元格>=3 ============
for sku,v in sku_lvl.items():
    v['systemic']=v['high']+v['mid']
    v['systemic_flag']=v['systemic']>=3

json.dump(dict(sku=SKU,channels=CHANNELS,ch_code=CH_CODE,cells=cells,bench=bench,sku_lvl=sku_lvl,months=MONTHS),
          open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1,default=str)
print('derived.json OK, cells=',len(cells))

# ============ 6. 写入 xlsx ============
from openpyxl.styles import Font as _F, PatternFill as _PF, Alignment as _Al, Border as _BD, Side as _SD
HDR_FILL=_PF('solid',fgColor='1F4E78'); HDR_FONT=_F(color='FFFFFF',bold=True,size=10)
WARN_FILL=_PF('solid',fgColor='FCE4D6'); MID_FILL=_PF('solid',fgColor='FFF2CC')
NA_FILL=_PF('solid',fgColor='D9D9D9'); THIN=_BD(*[Side(style='thin',color='BFBFBF')]*4)
CTR=_Al(horizontal='center',vertical='center',wrap_text=True); LEFT=_Al(horizontal='left',vertical='center',wrap_text=True)
def sheet_write(ws,headers,rows,widths=None):
    for j,h in enumerate(headers,1):
        c=ws.cell(1,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.alignment=CTR; c.border=THIN
    for i,row in enumerate(rows,2):
        for j,v in enumerate(row,1):
            c=ws.cell(i,j,v); c.border=THIN
            c.alignment=CTR if isinstance(v,(int,float)) or (isinstance(v,str) and len(v)<=14) else LEFT
            if isinstance(v,float): c.number_format='0.00'
    if widths:
        for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width=w
    ws.freeze_panes='A2'
def new_wb(path,sheet):
    wb=openpyxl.Workbook(); ws=wb.active; ws.title=sheet
    ws['A1']='棉朵BloomBaby · SKU渠道质量风险评估'; ws['A1'].font=_F(bold=True,size=13)
    ws['A2']='评估窗口:2024-11~2025-10 | 基准日:2025-11-01 | 数据来源:市场质量监控MQC'; ws['A2'].font=_F(size=9,color='808080')
    return wb

# ---------- 附件01 SKU主数据与上架渠道 ----------
wb=new_wb(os.path.join(ATT,'附件01_SKU主数据与上架渠道.xlsx'),'SKU主数据')
ws=wb.active
sheet_write(ws,['SKU编码','商品名称','一级类目','二级类目','周均销量(件)','生命周期状态'],
    [[s[0],s[1],s[2],s[3],s[4],s[5]] for s in SKU],[12,20,10,12,14,12])
ws2=wb.create_sheet('上架渠道矩阵')
mrows=[]
for s in SKU:
    sku=s[0]
    note='未上线:'+('、'.join(ch for ch in CHANNELS if not listed(sku,ch))) if sku in LISTING else '全部5渠道'
    mrows.append([sku,s[1]]+[('已上线' if listed(sku,ch) else '未上线') for ch in CHANNELS]+[note])
sheet_write(ws2,['SKU编码','商品名称']+CHANNELS+['备注'],mrows,[12,20,10,10,10,12,14,20])
wb.save(os.path.join(ATT,'附件01_SKU主数据与上架渠道.xlsx'))

# ---------- 附件02 评估规则 ----------
wb=new_wb(os.path.join(ATT,'附件02_渠道质量风险评估规则.xlsx'),'评估规则')
ws=wb.active
rules=[
 ['QR-001','评估范围','评估对象=SKU×渠道单元格；仅"已上线"渠道纳入（附件01上架矩阵），未上线不评估；生命周期=清库在售/停采在售/新品均纳入'],
 ['QR-002','数据窗口','全部指标按2024-11~2025-10共12个月汇总；差评率分母=该单元格12个月评价数合计'],
 ['QR-003','指标口径','质量客诉率=质量类客诉数/销量；质量退货率=质量类退货数/销量；差评率=差评数/评价数。客诉/退货原因分类见附件04（质量类=外观色差/材质/功能缺陷/安全/尺码误导；非质量类=物流破损/错发漏发/不想要/尺码不合适主观退货）'],
 ['QR-004','渠道基准','各渠道基准=该渠道全部SKU汇总：客诉率基准=渠道质量客诉数合计/渠道销量合计，退货率基准、差评率基准同理（分母=渠道12个月合计，见附件03基准页）'],
 ['QR-005','单元格分级','三个维度倍数=单元格比率/渠道基准：质量客诉率、质量退货率、差评率各自>1.5→高、1.2~1.5→中、<1.2→低；维度取最高档计入单元格高/中维度数'],
 ['QR-006','单元格评级','高风险维度≥2个→高风险单元格；高=1或中≥2→中风险单元格；其余→低风险单元格'],
 ['QR-007','数据不足','单元格销量<400件或评价数<30→该单元格评级=数据不足（差异化监控指标在小样本下不可靠）'],
 ['QR-008','SKU汇总评级','SKU评级=其有效单元格（非数据不足）聚合：任一高风险单元格或≥4个中风险单元格→高风险；≥2个中风险单元格→中风险；仅≤1个中风险单元格且无高风险→低风险；全部单元格数据不足→数据不足'],
 ['QR-009','系统性标记','中/高风险单元格数≥3→标记"跨渠道系统性质量问题"（产品本身问题）；<3→视为渠道/链接特异性问题'],
 ['QR-010','输出要求',f'交付物须覆盖全部{len(SKU)}个SKU：SKU总览（评级+单元格分布+系统性标记）、单元格明细（{len(cells)}个已上线单元格3维度评级+数值）、渠道基准与统计；所有百分比标注分母'],
]
sheet_write(ws,['规则编号','规则项','规则内容'],rules,[10,16,112])
wb.save(os.path.join(ATT,'附件02_渠道质量风险评估规则.xlsx'))

# ---------- 附件03 SKU×渠道质量数据汇总 ----------
wb=new_wb(os.path.join(ATT,'附件03_SKU渠道质量数据汇总.xlsx'),'SKU渠道明细')
ws=wb.active
drows=[]
for c in cells:
    drows.append([c['sku'],c['name'],c['c1'],c['c2'],c['ch'],c['life'],c['sales'],c['qc'],c['nqc'],c['qr'],c['nqr'],c['rev'],c['neg'],
        round(c['comp_rate']*100,3),round(c['ret_rate']*100,3),round(c['neg_rate']*100,2)])
sheet_write(ws,['SKU编码','商品名称','一级类目','二级类目','渠道','生命周期','销量(件)','质量客诉数','非质量客诉数','质量退货数','非质量退货数','评价数','差评数','质量客诉率%','质量退货率%','差评率%'],
    drows,[12,20,10,12,13,10,10,12,12,12,12,10,10,12,12,10])
ws2=wb.create_sheet('渠道基准')
brows=[]
for ch in CHANNELS:
    b=bench[ch]
    brows.append([ch,b['sales'],b['qc'],b['qr'],b['rev'],b['neg'],round(b['comp']*100,3),round(b['ret']*100,3),round(b['neg_rate']*100,2)])
sheet_write(ws2,['渠道','销量合计','质量客诉合计','质量退货合计','评价合计','差评合计','客诉率基准%','退货率基准%','差评率基准%'],brows,[13,12,13,13,11,10,13,13,12])
ws2['A8']='口径：客诉率=质量客诉数/销量；退货率=质量退货数/销量；差评率=差评数/评价数；基准=该渠道全部已上线SKU的12个月汇总'
wb.save(os.path.join(ATT,'附件03_SKU渠道质量数据汇总.xlsx'))

# ---------- 附件04 客诉退货原因分类 ----------
wb=new_wb(os.path.join(ATT,'附件04_客诉与退货原因分类.xlsx'),'原因分类')
ws=wb.active
reason_rows=[
 ['质量类-外观色差','面料褪色/色差/起球','客诉','计入质量客诉与质量退货'],
 ['质量类-材质缺陷','材质异味/过敏/甲醛/安全隐患','客诉/退货','计入质量客诉与质量退货'],
 ['质量类-功能缺陷','漏液/渗漏/断裂/尺寸偏差/功能失效','客诉/退货','计入质量客诉与质量退货'],
 ['质量类-尺码误导','详情页尺码标注与实物严重不符','客诉','计入质量客诉'],
 ['质量类-包装破损','出厂包装/内衬破损致内容物受损','退货','计入质量退货'],
 ['非质量类-物流破损','运输途中挤压/淋湿/丢件','客诉/退货','不计入质量指标'],
 ['非质量类-错发漏发','发错商品/漏发配件赠品','客诉','不计入质量指标'],
 ['非质量类-主观退货','不想要/尺码不合适(非误导)/拍错','退货','不计入质量指标'],
 ['非质量类-使用问题','不会用/说明书不清','客诉','不计入质量指标'],
]
sheet_write(ws,['原因大类','典型原因','来源','计入口径'],reason_rows,[16,40,10,40])
ws2=wb.create_sheet('口径说明')
sheet_write(ws2,['项目','说明'],[
 ['质量客诉数','附件03中qc列=质量类客诉合计(客诉+退货双来源的质量原因客诉部分)'],
 ['质量退货数','附件03中qr列=质量类退货合计'],
 ['差评判定','平台评价≤3星且评论含质量关键词(破损/漏液/褪色/异味/尺寸不符等)'],
 ['统计窗口','2024-11~2025-10共12个月,按SKU×渠道聚合'],
])
wb.save(os.path.join(ATT,'附件04_客诉与退货原因分类.xlsx'))

# ---------- 交付物 SKU渠道质量风险矩阵 ----------
wb=new_wb(os.path.join(DEL,'SKU渠道质量风险矩阵.xlsx'),'SKU风险总览')
ws=wb.active
sku_rows=[]
for s in SKU:
    sku=s[0]; v=sku_lvl[sku]
    bad_ch=[f"{c['ch']}({c['level'][:1]})" for c in v['cells'] if c['level'] in ('高风险','中风险')]
    sku_rows.append([sku,s[1],s[3],v['listed'],f"高{v['high']}/中{v['mid']}/低{sum(1 for c in v['cells'] if c['level']=='低风险')}/不足{v['dins']}",
        v['level'],'是' if v['systemic_flag'] else '否','、'.join(bad_ch) if bad_ch else '—'])
sheet_write(ws,['SKU编码','商品名称','二级类目','已上线渠道数','单元格分布(高/中/低/不足)','SKU评级','跨渠道系统性','风险渠道'],
    sku_rows,[12,20,12,12,26,10,12,40])
for i,row in enumerate(sku_rows,2):
    fill={'高风险':WARN_FILL,'中风险':MID_FILL,'数据不足':NA_FILL}.get(row[5])
    if fill:
        for j in range(1,9): ws.cell(i,j).fill=fill
ws2=wb.create_sheet('单元格明细')
erows=[]
for c in cells:
    d=c['dims']
    erows.append([c['sku'],c['name'],c['ch'],c['sales'],c['qc'],c['qr'],c['rev'],c['neg'],
        round(c['comp_rate']*100,3),round(c['comp_x'],2),d['质量客诉率'],
        round(c['ret_rate']*100,3),round(c['ret_x'],2),d['质量退货率'],
        round(c['neg_rate']*100,2),round(c['neg_x'],2),d['差评率'],c['level']])
sheet_write(ws2,['SKU编码','商品名称','渠道','销量','质量客诉数','质量退货数','评价数','差评数',
    '客诉率%','客诉倍数','客诉评级','退货率%','退货倍数','退货评级','差评率%','差评倍数','差评评级','单元格评级'],
    erows,[12,18,13,10,11,11,9,9,10,9,10,10,9,10,10,9,10,10])
for i,c in enumerate(cells,2):
    fill={'高风险':WARN_FILL,'中风险':MID_FILL,'数据不足':NA_FILL}.get(c['level'])
    if fill:
        for j in range(1,19): ws2.cell(i,j).fill=fill
ws3=wb.create_sheet('渠道基准与统计')
srows=[]
lv_cnt={}
for s in SKU: lv_cnt[sku_lvl[s[0]]['level']]=lv_cnt.get(sku_lvl[s[0]]['level'],0)+1
for ch in CHANNELS:
    b=bench[ch]
    srows.append([ch,'客诉率基准',f"{b['comp']*100:.3f}%",f"分母=渠道销量合计{b['sales']:,}件"])
    srows.append([ch,'退货率基准',f"{b['ret']*100:.3f}%",f"分母=渠道销量合计{b['sales']:,}件"])
    srows.append([ch,'差评率基准',f"{b['neg_rate']*100:.2f}%",f"分母=渠道评价合计{b['rev']:,}条"])
srows.append(['—','SKU评级统计','高风险%d/中风险%d/低风险%d/数据不足%d'%(lv_cnt.get('高风险',0),lv_cnt.get('中风险',0),lv_cnt.get('低风险',0),lv_cnt.get('数据不足',0)),f'共{len(SKU)}个SKU'])
srows.append(['—','单元格统计','高风险%d/中风险%d/低风险%d/数据不足%d'%(sum(1 for c in cells if c['level']=='高风险'),sum(1 for c in cells if c['level']=='中风险'),sum(1 for c in cells if c['level']=='低风险'),sum(1 for c in cells if c['level']=='数据不足')),'共%d个已上线单元格'%len(cells)])
srows.append(['—','系统性质量问题SKU','/'.join(s for s,v in sku_lvl.items() if v['systemic_flag']) or '无','中/高风险单元格≥3'])
sheet_write(ws3,['项目','指标','数值','说明'],srows,[16,16,60,30])
wb.save(os.path.join(DEL,'SKU渠道质量风险矩阵.xlsx'))
print('xlsx written:',os.listdir(ATT),os.listdir(DEL))
