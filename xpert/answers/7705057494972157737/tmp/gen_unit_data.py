#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# 任务 7705057494972157737 本地化商品规格单位 —— 数据/附件生成
# 产出：attachments/4份xlsx + tmp/derived.json
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
from wave03_master import COMMERCIAL, load_hs
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from decimal import Decimal, ROUND_HALF_UP

ROOT = '/Users/pray/project/xpert/answers/7705057494972157737'
ATT = os.path.join(ROOT, 'attachments')
os.makedirs(ATT, exist_ok=True)
HS = load_hs()

HDR_FILL=PatternFill('solid',fgColor='1F4E78'); HDR_FONT=Font(bold=True,color='FFFFFF',size=10)
THIN=Border(*[Side(style='thin',color='B0B0B0')]*4)
WRAP=Alignment(wrap_text=True,vertical='top'); CTR=Alignment(horizontal='center',vertical='center',wrap_text=True)
def sheet_write(ws,rows,widths=None):
    for r in rows: ws.append(r)
    for row in ws.iter_rows():
        for c in row: c.alignment=WRAP; c.border=THIN
    if widths:
        for i,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=w
    for c in ws[1]: c.fill=HDR_FILL; c.font=HDR_FONT; c.alignment=CTR
def style_title(ws,title,ncols):
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=ncols)
    c=ws.cell(1,1,title); c.font=Font(bold=True,size=12); c.alignment=Alignment(vertical='center')
    ws.row_dimensions[1].height=24

def rnd(x,dp):
    return float(Decimal(str(x)).quantize(Decimal('1.'+'0'*dp), rounding=ROUND_HALF_UP))

# ============ 换算规则（与附件03一致） ============
KG2LB=2.20462; CM2IN=0.393701; FLOZ_PER_ML=1/29.5735; G2OZ=1/28.3495
def C2F(c): return c*1.8+32
MKTS=['US','EU','MX']  # EU=DE/UK公制口径

def conv(ck, val, mkt):
    """返回 (本地化显示值, 本地单位)。ck=换算类型, val=源数值/元组, mkt市场"""
    k=ck
    if k=='unitless': return val, '—'
    if k=='wt_kg':
        if mkt=='US':
            lb=rnd(val*KG2LB,2); oz=rnd(val*1000/28.3495,1)
            return f'{lb} lb（{oz} oz）','lb/oz'
        return f'{rnd(val,1)} kg','kg'
    if k=='dims_cm':
        L,W,H=val
        if mkt=='US':
            return f'{rnd(L*CM2IN,1)}×{rnd(W*CM2IN,1)}×{rnd(H*CM2IN,1)} in','in'
        return f'{L}×{W}×{H} cm','cm'
    if k=='vol_ml':
        ml=val
        if mkt=='US': return f'{rnd(ml*FLOZ_PER_ML,1)} fl oz','fl oz'
        return f'{ml} ml','ml'
    if k=='vol_l':
        ml=val*1000
        if mkt=='US': return f'{rnd(ml*FLOZ_PER_ML,1)} fl oz','fl oz'
        return f'{ml:g} ml','ml'  # U-04：EU/MX ml须整数，去掉浮点尾巴
    if k=='pow_w': return f'{val} W','W'
    if k=='temp_c':
        a,b=val
        if mkt=='US':
            if a==b: return f'{int(rnd(C2F(a),0))}°F','°F'
            fa,fb=rnd(C2F(a),0),rnd(C2F(b),0)
            return f'{int(fa)}-{int(fb)}°F','°F'
        return f'{a}°C' if a==b else f'{a}-{b}°C','°C'
    if k=='temp_c1':  # 单值温度
        a=val
        if mkt=='US': return f'{int(rnd(C2F(a),0))}°F','°F'
        return f'{a}°C','°C'
    if k=='wt_rng_kg':
        a,b=val
        if mkt=='US':
            fa,fb=rnd(a*KG2LB,1),rnd(b*KG2LB,1)
            return f'{fa:.1f}-{fb:.1f} lb','lb'  # U-07：lb固定1位小数，不省略.0
        return f'{a}-{b} kg','kg'
    if k=='cap_kg':
        if mkt=='US':
            lb=rnd(val*KG2LB,1); return f'{lb:g} lb','lb'
        return f'{val} kg','kg'
    if k=='dim_cm':
        if mkt=='US':
            dp=1 if val>=10 else 2
            return f'{rnd(val*CM2IN,dp)} in','in'
        # U-03：<10cm小尺寸cm须1位小数；U-02：≥10cm整数
        return (f'{val:.1f} cm' if val<10 else f'{val:g} cm'),'cm'
    if k=='dim_rng_cm':
        a,b=val
        if mkt=='US': return f'{rnd(a*CM2IN,1)}-{rnd(b*CM2IN,1)} in','in'
        return f'{a}-{b} cm','cm'
    if k=='dim2_cm':  # 两维 "A×B cm"
        a,b=val
        if mkt=='US': return f'{rnd(a*CM2IN,1)}×{rnd(b*CM2IN,1)} in','in'
        return f'{a}×{b} cm','cm'
    if k=='net_g':
        if mkt=='US': return f'{rnd(val*G2OZ,1)} oz','oz'
        return f'{val} g','g'
    if k=='net_ml':
        if mkt=='US': return f'{rnd(val*FLOZ_PER_ML,1)} fl oz','fl oz'
        return f'{val} ml','ml'
    if k=='acc_c':  # 精度 ±x°C
        if mkt=='US': return f'±{rnd(abs(val)*1.8,1)}°F','°F'
        return f'±{val}°C','°C'
    return str(val),'—'

# ============ 20个SKU规格字段（显式定义，公制源值） ============
# fields: list of (列键, 显示名, conv_key, val, unitless说明)
SPECS = {
 'NB-DB01': [('weight','单件重量','wt_kg',0.92),('pkg_dims','包装尺寸','dims_cm',(38,27,14)),
             ('count','数量规格','unitless','44片/包'),('wt_rng','适用尺码(体重)','wt_rng_kg',(0,5)),
             ('mat','材质','unitless','无纺布+SAP+PE膜'),('life','保质期','unitless','36个月')],
 'NB-DB02': [('weight','单件重量','wt_kg',1.02),('pkg_dims','包装尺寸','dims_cm',(38,27,15)),
             ('count','数量规格','unitless','38片/包'),('wt_rng','适用尺码(体重)','wt_rng_kg',(4,8)),
             ('mat','材质','unitless','无纺布+SAP+PE膜'),('life','保质期','unitless','36个月')],
 'NB-Pull': [('weight','单件重量','wt_kg',1.05),('pkg_dims','包装尺寸','dims_cm',(30,24,16)),
             ('count','数量规格','unitless','26条/包'),('wt_rng','适用尺码(体重)','wt_rng_kg',(6,11)),
             ('mat','材质','unitless','无纺布+SAP+弹力腰围'),('life','保质期','unitless','36个月')],
 'FW-80':   [('weight','单件重量','wt_kg',0.36),('pkg_dims','包装尺寸','dims_cm',(20,14,9)),
             ('count','数量规格','unitless','80抽/包×6'),('vol','单包净含量','vol_ml',300),
             ('age','适用月龄','unitless','NB+'),('life','保质期','unitless','24个月')],
 'BF-150':  [('weight','单件重量','wt_kg',0.26),('pkg_dims','包装尺寸','dims_cm',(24,8,8)),
             ('vol','容量','vol_ml',150),('temp','耐温范围','temp_c',(100,100)),
             ('mat','材质','unitless','PP+硅胶奶嘴'),('count','数量规格','unitless','单只')],
 'BF-250':  [('weight','单件重量','wt_kg',0.31),('pkg_dims','包装尺寸','dims_cm',(26,9,9)),
             ('vol','容量','vol_ml',250),('temp','耐温范围','temp_c',(100,100)),
             ('mat','材质','unitless','PP+硅胶奶嘴'),('count','数量规格','unitless','单只')],
 'SC-250':  [('weight','单件重量','wt_kg',0.32),('pkg_dims','包装尺寸','dims_cm',(20,8,8)),
             ('vol','容量','vol_ml',250),('temp','耐温范围','temp_c',(100,100)),
             ('mat','材质','unitless','PP+硅胶吸管'),('count','数量规格','unitless','单只')],
 'FM-02':   [('weight','单件重量','wt_kg',1.5),('pkg_dims','包装尺寸','dims_cm',(32,22,18)),
             ('power','功率','pow_w',400),('vol','研磨杯容量','vol_ml',600),
             ('temp','温度范围','temp_c',(1,100)),('count','配置','unitless','主机+研磨杯')],
 'PT-03':   [('weight','单件重量','wt_kg',1.15),('pkg_dims','包装尺寸','dims_cm',(28,20,24)),
             ('power','功率','pow_w',600),('vol','容量','vol_l',1.5),
             ('temp','温度范围','temp_c',(45,100)),('count','配置','unitless','主机+底座')],
 'CM-90':   [('weight','单件重量','wt_kg',7.6),('pkg_dims','包装尺寸','dims_cm',(95,52,18)),
             ('prod_dims','床垫尺寸','dim2_cm',(90,190)),('thick','厚度','dim_cm',12),
             ('firm','硬度','unitless','中硬'),('mat','填充材质','unitless','椰棕+乳胶')],
 'BS-4P':   [('weight','单件重量','wt_kg',1.15),('pkg_dims','包装尺寸','dims_cm',(40,30,12)),
             ('prod_dims','适配床尺寸','dim_rng_cm',(120,200)),('count','套装内容','unitless','被套+床单+枕套×2'),
             ('mat','材质','unitless','纯棉'),('age','适用年龄','unitless','0月+')],
 'MP-60':   [('weight','单件重量','wt_kg',0.52),('pkg_dims','包装尺寸','dims_cm',(62,82,4)),
             ('prod_dims','垫体尺寸','dim2_cm',(60,80)),('thick','厚度','dim_cm',0.3),
             ('mat','材质','unitless','PEVA防水+棉背'),('count','数量规格','unitless','单片')],
 'SW-01':   [('weight','单件重量','wt_kg',0.52),('pkg_dims','包装尺寸','dims_cm',(35,30,10)),
             ('temp','适用温度','temp_c',(16,24)),('wt_rng','适用尺码','unitless','NB-M(55-75cm)'),
             ('tog','暖标','unitless','1.0 TOG'),('mat','材质','unitless','纯棉+羽绒棉')],
 'BB-1000': [('weight','单件重量','wt_kg',9.9),('pkg_dims','包装尺寸','dims_cm',(98,55,105)),
             ('prod_dims','展开尺寸','dims_cm',(98,55,105)),('cap','承重','cap_kg',15),
             ('fold','折叠','unitless','可坐可躺'),('wheel','轮组','unitless','万向轮')],
 'CS-200':  [('weight','单件重量','wt_kg',5.3),('pkg_dims','包装尺寸','dims_cm',(45,45,60)),
             ('wt_rng','适用体重','wt_rng_kg',(9,36)),('iso','安装方式','unitless','ISOFIX+安全带'),
             ('mat','材质','unitless','EPP+面料'),('cert','认证','unitless','FMVSS 213(待补)')],
 'HT-01':   [('weight','单件重量','wt_kg',0.92),('pkg_dims','包装尺寸','dims_cm',(40,15,8)),
             ('wt_rng','适用体重','wt_rng_kg',(3.5,20)),('pos','背法','unitless','前抱/后背/横抱'),
             ('mat','材质','unitless','棉+网布'),('count','规格','unitless','S/M/L可调')],
 'BB-Rain': [('weight','单件重量','wt_kg',0.42),('pkg_dims','包装尺寸','dims_cm',(60,50,4)),
             ('temp','耐温','temp_c',(-10,60)),
             ('mat','材质','unitless','TPU防水'),('fit','适配','unitless','BB-1000/1100')],
 'BS-300':  [('weight','单件重量','wt_kg',0.42),('pkg_dims','包装尺寸','dims_cm',(15,6,6)),
             ('vol','净含量','vol_ml',300),('age','适用年龄','unitless','0月+'),
             ('cert','备案类别','unitless','二类婴童洗护'),('mat','类型','unitless','洗发沐浴二合一')],
 'CM-50':   [('weight','单件重量','wt_kg',0.16),('pkg_dims','包装尺寸','dims_cm',(8,4,4)),
             ('vol','净含量','vol_ml',50),('age','适用年龄','unitless','0月+'),
             ('cert','备案类别','unitless','化妆品-皮肤调理'),('mat','成分','unitless','40%氧化锌')],
 'SK-Lotion':[('weight','单件重量','wt_kg',0.25),('pkg_dims','包装尺寸','dims_cm',(12,5,5)),
             ('vol','净含量','vol_ml',200),('age','适用年龄','unitless','0月+'),
             ('cert','备案类别','unitless','化妆品备案'),('mat','类型','unitless','润肤乳')],
 'TP-02':   [('weight','单件重量','wt_kg',0.32),('pkg_dims','包装尺寸','dims_cm',(18,6,4)),
             ('rng','测量范围','temp_c',(32,42)),('acc','精度','acc_c',0.2),
             ('psup','供电','unitless','2×AAA(不含)'),('cert','认证','unitless','FDA 510(k)(待补)')],
 'TK-100':  [('weight','单件重量','wt_kg',0.85),('pkg_dims','包装尺寸','dims_cm',(30,25,15)),
             ('count','件数','unitless','100pcs'),('blk','单块尺寸','dim_cm',5),
             ('age','适用年龄','unitless','12月+'),('mat','材质','unitless','ABS+TPE')],
 'SW-60':   [('weight','单件重量','wt_kg',0.62),('pkg_dims','包装尺寸','dims_cm',(70,70,70)),
             ('diam','球径','dim_cm',60),('cap','承重','cap_kg',50),
             ('age','适用年龄','unitless','6月+'),('mat','材质','unitless','PVC+ABS把手')],
 'FF-Apple':[('weight','单件重量','wt_kg',0.12),('pkg_dims','包装尺寸','dims_cm',(12,6,3)),
             ('net','每条净含量','net_g',40),('count','条数','unitless','6条/盒'),
             ('age','适用月龄','unitless','6月+'),('life','保质期','unitless','12个月')],
 'FF-Oat':  [('weight','单件重量','wt_kg',0.20),('pkg_dims','包装尺寸','dims_cm',(10,10,12)),
             ('net','净含量','net_g',300),('count','数量规格','unitless','单罐'),
             ('age','适用月龄','unitless','6月+'),('life','保质期','unitless','12个月')],
}
SKUS=list(SPECS.keys())
CHANNEL={'US':'Amazon US','EU':'Amazon EU(DE/UK)','MX':'Mercado Libre MX'}

# ============ 计算正确本地化值 ============
# SPECS 每项 = (列键, 显示名, conv_key, val) 4元组
# ROWS: (sku, mkt, col_key, label, conv_key, src_display, local_val, unit, unitless_flag)
def src_display(ck, val):
    if ck=='unitless': return str(val)
    if ck=='wt_kg': return f'{val} kg'
    if ck=='dims_cm': return '×'.join(str(x) for x in val)+' cm'
    if ck=='vol_ml': return f'{val} ml'
    if ck=='vol_l': return f'{val} L'
    if ck=='pow_w': return f'{val} W'
    if ck=='temp_c':
        a,b=val
        return f'{a}°C' if a==b else f'{a}-{b}°C'
    if ck=='temp_c1': return f'{val}°C'
    if ck=='wt_rng_kg': return f'{val[0]}-{val[1]} kg'
    if ck=='cap_kg': return f'承重{val} kg'
    if ck=='dim_cm': return f'{val} cm'
    if ck=='dim_rng_cm': return f'{val[0]}-{val[1]} cm'
    if ck=='dim2_cm': return '×'.join(str(x) for x in val)+' cm'
    if ck=='net_g': return f'{val} g'
    if ck=='net_ml': return f'{val} ml'
    if ck=='acc_c': return f'±{val}°C'
    return str(val)

ROWS=[]
for sku in SKUS:
    for m in MKTS:
        for (ck_key,label,ck,val) in SPECS[sku]:
            lv,unit=conv(ck,val,m)
            ROWS.append(dict(sku=sku,mkt=m,col=ck_key,label=label,ck=ck,val=val,
                             src=src_display(ck,val),local=lv,unit=unit,
                             unitless=(ck=='unitless')))
print('total cells:',len(ROWS))
from collections import Counter
print(Counter(r['mkt'] for r in ROWS))

# ============ 附件01 SKU规格主数据（公制） ============
wb=openpyxl.Workbook()
ws=wb.active; ws.title='规格主数据'
style_title(ws,'棉朵BloomBaby · SKU规格主数据（公制口径，2025-10-31快照）',8)
UNIT_OF={'wt_kg':'kg','dims_cm':'cm','dim2_cm':'cm','dim_cm':'cm','dim_rng_cm':'cm','vol_ml':'ml','vol_l':'L','pow_w':'W','temp_c':'°C','wt_rng_kg':'kg','cap_kg':'kg','net_g':'g','net_ml':'ml','acc_c':'°C','unitless':'—'}
rows=[['SKU编码','商品名称','一级类目','规格项','公制源值','单位','换算类型','备注']]
for sku in SKUS:
    c=COMMERCIAL[sku]
    for (ck_key,label,ck,val) in SPECS[sku]:
        rows.append([sku,HS[sku]['name'],HS[sku]['cat'],label,src_display(ck,val),
                     UNIT_OF.get(ck,'—'),ck,'公制源值，待本地化换算' if ck!='unitless' else '无量纲/文本属性，无需换算'])
sheet_write(ws,rows,[10,20,9,16,24,8,10,30])
wb.save(os.path.join(ATT,'附件01_SKU规格主数据（公制）.xlsx'))

# ============ 附件02 现有本地化规格导出（含错误） ============
# 先生成全部正确值，再按 ERR 突变
ERR={
 ('NB-DB01','US','weight'):'0.92 lb（33.0 oz）',          # kg数值误当lb
 ('FW-80','US','vol'):'10.0 fl oz',                      # 300/30误算
 ('FM-02','US','temp'):'1-100°F',                        # 未换算
 ('PT-03','US','temp'):'45-100°F',                       # 未换算
 ('CM-90','US','pkg_dims'):'95×52×18 in',                # cm数值误当in
 ('BB-1000','US','weight'):'21.6 lb（761.0 oz）',        # 换算因子误用2.18
 ('CS-200','US','wt_rng'):'20-80 lb',                    # 取整误差
 ('SW-01','US','temp'):'60-76°F',                        # 舍入方向错误
 ('TP-02','US','rng'):'32-42°F',                         # 未换算
 ('MP-60','MX','pkg_dims'):'620×820×40 mm',              # MX误用mm
 ('BF-150','EU','vol'):'0.15 L',                         # EU小容量应ml
 ('TK-100','US','blk'):'5 in',                           # 未换算(应1.97in)
 ('HT-01','US','wt_rng'):'8-44 lb',                      # 取整误差
 ('SW-60','US','diam'):'60 in',                          # 未换算
 ('BS-300','EU','vol'):'0.3 L',                          # EU应ml
 # 第三轮口径切换：U-03/U-04/U-07字面精度——格式精度差异计入导出错误（严格解）
 ('NB-DB01','US','wt_rng'):'0-11 lb',                    # lb未保留1位小数，应0.0-11.0 lb
 ('PT-03','EU','vol'):'1500.0 ml',                       # ml未取整，应1500 ml
 ('PT-03','MX','vol'):'1500.0 ml',                       # 同上
 ('TK-100','EU','blk'):'5 cm',                           # <10cm未保留1位小数，应5.0 cm
 ('TK-100','MX','blk'):'5 cm',                           # 同上
}
def export_local(sku,m,ck_key,val,ck):
    """导出文件中的值：默认正确，ERR命中则用错误值"""
    key=(sku,m,ck_key)
    if key in ERR: return ERR[key]
    lv,unit=conv(ck,val,m)
    if ck=='unitless': return str(val)
    return lv

wb=openpyxl.Workbook()
ws=wb.active; ws.title='现有本地化导出'
style_title(ws,'现有本地化规格导出（运营 2025-10-30 整理，含换算错误待核验）',9)
rows=[['SKU编码','商品名称','市场','渠道','规格项','公制源值','本地化值','本地单位','状态']]
for r in ROWS:
    ex=export_local(r['sku'],r['mkt'],r['col'],r['val'],r['ck'])
    rows.append([r['sku'],HS[r['sku']]['name'],r['mkt'],CHANNEL[r['mkt']],r['label'],
                 r['src'],ex,r['unit'] if not r['unitless'] else '—','待核验'])
sheet_write(ws,rows,[10,20,7,18,14,22,34,10,8])
wb.save(os.path.join(ATT,'附件02_现有本地化规格导出.xlsx'))

# ============ 附件03 单位换算与精度规则 ============
wb=openpyxl.Workbook()
ws=wb.active; ws.title='换算规则'
style_title(ws,'单位换算与精度规则表（规则编号 U-xx）',5)
rows=[['规则编号','规格项','公制源单位','US本地单位与精度','EU/MX本地单位与精度','说明']]
for r in [
 ['U-01','单件重量','kg','lb，2位小数；附oz参考(1位小数)','kg，1位小数','1kg=2.20462lb；oz=kg×35.274'],
 ['U-02','包装/产品尺寸','cm','in，1位小数（长宽高各自换算）','cm，整数','1cm=0.393701in；公制市场保留整数cm'],
 ['U-03','小尺寸(<10cm)','cm','in，2位小数','cm，1位小数','薄小件需更高精度避免归零'],
 ['U-04','容量/体积','ml或L','fl oz，1位小数（1fl oz=29.5735ml；L先换算ml）','ml，整数（L×1000）','液体容量US用液量盎司'],
 ['U-05','功率','W','W（不换算）','W（不换算）','美国亦用W制，无需换算'],
 ['U-06','温度范围','°C','°F整数（°F=°C×1.8+32）','°C整数','单值与区间均适用；区间两端分别换算'],
 ['U-07','适用体重/承重','kg','lb，1位小数','kg，1位小数','体重范围/承重上限换算'],
 ['U-08','净含量(克)','g','oz，1位小数（1oz=28.3495g）','g，整数','食品/耗材净含量'],
 ['U-09','精度/误差','±°C','±°F，1位小数（按温差换算，不加32）','±°C，1位小数','温差换算只乘1.8'],
 ['U-10','无量纲属性','—','原值保留','原值保留','材质/数量/年龄/认证/TOG/件数等不换算'],
 ['U-11','换算方向','—','公制→英制','公制→公制(不变)','严禁cm数值直接当in、kg数值直接当lb'],
 ['U-12','舍入','—','四舍五入(ROUND_HALF_UP)','四舍五入(ROUND_HALF_UP)','精度位按上表，先换算后舍入'],
]: rows.append(r)
sheet_write(ws,rows,[10,14,10,30,26,44])
ws2=wb.create_sheet('换算系数')
style_title(ws2,'换算系数与汇率说明',2)
for r in [
 ['项目','数值'],
 ['1 kg =','2.20462 lb'],
 ['1 cm =','0.393701 in'],
 ['1 fl oz =','29.5735 ml'],
 ['1 oz =','28.3495 g'],
 ['°F =','°C × 1.8 + 32'],
 ['温差换算','Δ°F = Δ°C × 1.8（不加32）'],
 ['计量体系','US=英制 customary；EU(DE/UK)=公制 metric；MX=公制 metric'],
 ['口径','本批20个SKU均按US/EU/MX三市场配置；EU市场DE与UK规格单位口径一致(公制)，合并列示'],
]: ws2.append(r)
for row in ws2.iter_rows():
    for c in row: c.alignment=WRAP; c.border=THIN
for i,w in enumerate([16,80],1): ws2.column_dimensions[get_column_letter(i)].width=w
for c in ws2[1]: c.fill=HDR_FILL; c.font=HDR_FONT; c.alignment=CTR
wb.save(os.path.join(ATT,'附件03_单位换算与精度规则.xlsx'))

# ============ 附件04 市场规格字段要求 ============
wb=openpyxl.Workbook()
ws=wb.active; ws.title='市场字段要求'
style_title(ws,'各市场规格字段要求表（规则编号 F-xx）',5)
rows=[['规则编号','市场','必填规格字段','字段口径','说明']]
for r in [
 ['F-01','US(Amazon)','item_weight(商品重量)、package_dimensions(包装尺寸长宽高)','lb / in','Amazon后台shipping profile必填；液体另需volume(fl oz)'],
 ['F-02','US(Amazon)','vol_capacity(容量,液体类)、power(W,电器类)、temp_range(温度,温控/耐温类)','fl oz / W / °F','按品类条件必填'],
 ['F-03','US(Amazon)','weight_range(适用体重/承重,安全/承重类)','lb','安全座椅/背带/婴儿车/球类必填'],
 ['F-04','EU(Amazon DE/UK)','item_weight(kg)、package_dimensions(cm长宽高)','kg / cm','公制口径；液体容量ml、电器功率W、温度°C同理'],
 ['F-05','MX(Mercado Libre)','weight(kg)、dimensions(cm长宽高)、vol_capacity(ml,液体类)','kg / cm / ml','ML运费报价按重量尺寸计算；电器功率W、温度°C同理'],
 ['F-06','全部','count(数量)、age(适用年龄)、material(材质)、cert(认证)','原值/文本','无量纲属性各市场口径一致，沿用公制源值'],
 ['F-07','全部','net_content(净含量)','US:oz / EU,MX:g或ml','食品耗材净含量按市场单位'],
]: rows.append(r)
sheet_write(ws,rows,[10,16,44,16,56])
wb.save(os.path.join(ATT,'附件04_市场规格字段要求表.xlsx'))

json.dump({'rows':[{k:(str(v) if not isinstance(v,(int,float)) else v) for k,v in r.items()} for r in ROWS],
           'errors':{f'{k[0]}|{k[1]}|{k[2]}':v for k,v in ERR.items()}},
          open(os.path.join(ROOT,'tmp','derived.json'),'w'), ensure_ascii=False, indent=1)
print('attachments done; cells',len(ROWS),'errors',len(ERR))

