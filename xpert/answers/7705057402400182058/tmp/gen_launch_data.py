#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# 任务 7705057402400182058 发布跨境商品页面(Amazon EU+ML就绪度) —— 数据/附件生成
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
from wave03_master import COMMERCIAL, load_hs
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

ROOT='/Users/pray/project/xpert/answers/7705057402400182058'
ATT=os.path.join(ROOT,'attachments'); os.makedirs(ATT,exist_ok=True)
HS=load_hs()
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

MKTS=['DE','UK','MX']
CHANNEL={'DE':'Amazon DE','UK':'Amazon UK','MX':'Mercado Libre MX'}
CUR={'DE':'EUR','UK':'GBP','MX':'MXN'}

# 14个SKU子集
SKUS=['FM-02','PT-03','TP-02','CM-50','SK-Lotion','CS-200','BB-1000','HT-01','SW-60','TK-100','NB-DB01','CM-90','SW-01','FF-Apple']

# 认证档案：每SKU所需认证(按市场)与状态 {cert:status} status∈已提供/待补/不适用
# required: {mkt: [cert,...]}; status: {cert: '已提供'/'待补'/'不适用'}
CERT={
 'FM-02':   {'req':{'DE':['CE(EMC/LVD)'],'UK':['CE(EMC/LVD)'],'MX':['NOM-019-SE']},
             'st':{'CE(EMC/LVD)':'待补','NOM-019-SE':'已提供'}},
 'PT-03':   {'req':{'DE':['CE(EMC/LVD)'],'UK':['CE(EMC/LVD)'],'MX':['NOM-019-SE']},
             'st':{'CE(EMC/LVD)':'已提供','NOM-019-SE':'待补'}},
 'TP-02':   {'req':{'DE':['CE(MDR医疗器械)'],'UK':['CE(MDR医疗器械)'],'MX':['NOM-019-SE']},
             'st':{'CE(MDR医疗器械)':'待补','NOM-019-SE':'已提供'}},
 'CM-50':   {'req':{'DE':['CPNP备案+INCI'],'UK':['CPNP备案+INCI'],'MX':['COFEPRIS登记']},
             'st':{'CPNP备案+INCI':'待补','COFEPRIS登记':'待补'}},
 'SK-Lotion':{'req':{'DE':['CPNP备案+INCI'],'UK':['CPNP备案+INCI'],'MX':['COFEPRIS登记']},
             'st':{'CPNP备案+INCI':'已提供','COFEPRIS登记':'待补'}},
 'CS-200':  {'req':{'DE':['ECE R44/04或R129'],'UK':['ECE R44/04或R129'],'MX':['NOM安全座椅']},
             'st':{'ECE R44/04或R129':'待补','NOM安全座椅':'待补','FMVSS 213':'已提供(仅US)'}},
 'BB-1000': {'req':{'DE':['EN1888+CE'],'UK':['EN1888+CE'],'MX':['NOM婴儿车']},
             'st':{'EN1888+CE':'已提供','NOM婴儿车':'已提供'}},
 'HT-01':   {'req':{'DE':['EN13209+CE'],'UK':['EN13209+CE'],'MX':['NOM婴儿背带']},
             'st':{'EN13209+CE':'已提供','NOM婴儿背带':'已提供'}},
 'SW-60':   {'req':{'DE':['EN71+CE(玩具)'],'UK':['EN71+CE(玩具)'],'MX':['NOM-252(玩具)']},
             'st':{'EN71+CE(玩具)':'已提供','NOM-252(玩具)':'已提供'}},
 'TK-100':  {'req':{'DE':['EN71+CE(玩具)'],'UK':['EN71+CE(玩具)'],'MX':['NOM-252(玩具)']},
             'st':{'EN71+CE(玩具)':'已提供','NOM-252(玩具)':'待补'}},
 'NB-DB01': {'req':{'DE':['—'],'UK':['—'],'MX':['—']},'st':{'—':'不适用'}},
 'CM-90':   {'req':{'DE':['—'],'UK':['—'],'MX':['NOM床上用品']},
             'st':{'NOM床上用品':'已提供','—':'不适用'}},
 'SW-01':   {'req':{'DE':['EN16782+CE(婴儿睡袋)'],'UK':['EN16782+CE(婴儿睡袋)'],'MX':['NOM婴儿用品']},
             'st':{'EN16782+CE(婴儿睡袋)':'已提供','NOM婴儿用品':'已提供'}},
 'FF-Apple':{'req':{'DE':['—'],'UK':['—'],'MX':['—']},'st':{'—':'不适用'}},
}

# 刊登草稿内容（按市场生成；含缺陷注入）
# 每SKU基础信息：中/英/德/西 标题模板 + 属性 + 规格
BASE={
 'FM-02':dict(cat='厨房电器',title_zh='棉朵辅食料理机 家用多功能婴儿辅食机',
   title_de='Baumwollbaby Babybrei-Herstellungsgerät 400W',title_en='BloomBaby Food Processor 400W',
   title_mx='Procesador de alimentos para bebés BloomBaby 400W',
   attr_de='Leistung:400W;Schüssel:600ml;Temperatur:1-100°C',attr_mx='Potencia:400W;Capacidad:600ml',
   wt={'DE':'1.5 kg','UK':'1.5 kg','MX':'1.5 kg'},dim={'DE':'32×22×18 cm','UK':'32×22×18 cm','MX':'32×22×18 cm'}),
 'PT-03':dict(cat='厨房电器',title_zh='棉朵恒温水壶 婴儿奶瓶加热器',
   title_de='Baumwollbaby Babyflaschenwärmer 600W',title_en='BloomBaby Bottle Warmer 600W',
   title_mx='Calentador de biberones BloomBaby 600W',
   attr_de='Leistung:600W;Fassungsvermögen:1.5L',attr_mx='Potencia:600W;Capacidad:1.5L',
   wt={'DE':'1.2 kg','UK':'1.2 kg','MX':'1.2 kg'},dim={'DE':'28×20×24 cm','UK':'28×20×24 cm','MX':'28×20×24 in'}),
 'TP-02':dict(cat='医疗健康',title_zh='棉朵额温枪 婴儿体温计',
   title_de='Baumwollbaby Stirnthermometer',title_en='BloomBaby Forehead Thermometer',
   title_mx='Termómetro de frente BloomBaby',
   attr_de='Messbereich:32-42°C;Genauigkeit:±0.2°C',attr_mx='Rango:32-42°C',
   wt={'DE':'0.3 kg','UK':'0.3 kg','MX':'0.3 kg'},dim={'DE':'18×6×4 cm','UK':'18×6×4 cm','MX':'18×6×4 cm'}),
 'CM-50':dict(cat='母婴护理',title_zh='棉朵护臀膏 婴儿护臀霜',
   title_de='Baumwollbaby Baby-Pflegelotion',title_en='BloomBaby Diaper Rash Cream',
   title_mx='Crema para rozaduras BloomBaby',
   attr_de='Inhalt:50ml;INCI:Zinkoxid 40%',attr_mx='Contenido:50ml',
   wt={'DE':'0.2 kg','UK':'0.2 kg','MX':'0.2 kg'},dim={'DE':'8×4×4 cm','UK':'8×4×4 cm','MX':'8×4×4 cm'}),
 'SK-Lotion':dict(cat='母婴护理',title_zh='棉朵婴儿润肤乳',
   title_de='Baumwollbaby Baby-Feuchtigkeitslotion',title_en='BloomBaby Baby Lotion',
   title_mx='Loción para bebés BloomBaby',
   attr_de='Inhalt:200ml;INCI:Shea-Butter',attr_mx='Contenido:200ml',
   wt={'DE':'0.3 kg','UK':'0.3 kg','MX':'0.3 kg'},dim={'DE':'12×5×5 cm','UK':'12×5×5 cm','MX':'12×5×5 cm'}),
 'CS-200':dict(cat='出行安全',title_zh='棉朵安全座椅 汽车儿童座椅',
   title_de='Baumwollbaby Kindersitz 9-36kg',title_en='BloomBaby Car Seat 9-36kg',
   title_mx='Silla de auto para niños BloomBaby',
   attr_de='Gewicht:9-36kg;Zulassung:ECE R44/04',attr_mx='Peso:9-36kg',
   wt={'DE':'5.3 kg','UK':'5.3 kg','MX':'5.3 kg'},dim={'DE':'45×45×60 cm','UK':'45×45×60 cm','MX':'45×45×60 cm'}),
 'BB-1000':dict(cat='出行装备',title_zh='棉朵婴儿车 可坐可躺',
   title_de='Baumwollbaby Babywagen',title_en='BloomBaby Stroller',
   title_mx='Cochecito de bebé BloomBaby',
   attr_de='Gewicht:9.9kg;Traglast:15kg',attr_mx='Peso:9.9kg',
   wt={'DE':'9.9 kg','UK':'9.9 kg','MX':'9.9 kg'},dim={'DE':'98×55×105 cm','UK':'98×55×105 cm','MX':'98×55×105 cm'}),
 'HT-01':dict(cat='出行装备',title_zh='棉朵婴儿背带 多功能腰凳',
   title_de='Baumwollbaby Babytrage',title_en='BloomBaby Baby Carrier',
   title_mx='Portabebés BloomBaby',
   attr_de='Gewicht:0.92kg;Traglast:3.5-20kg',attr_mx='Peso:0.92kg',
   wt={'DE':'0.9 kg','UK':'0.9 kg','MX':'0.9 kg'},dim={'DE':'40×15×8 cm','UK':'40×15×8 cm','MX':'40×15×8 cm'}),
 'SW-60':dict(cat='玩具',title_zh='棉朵感统训练球',
   title_de='Baumwollbaby Sinnesball 60cm',title_en='BloomBaby Sensory Ball',
   title_mx='Pelota sensorial BloomBaby',
   attr_de='Durchmesser:60cm;Traglast:50kg',attr_mx='Diámetro:60cm',
   wt={'DE':'0.6 kg','UK':'0.6 kg','MX':'0.6 kg'},dim={'DE':'70×70×70 cm','UK':'70×70×70 cm','MX':'70×70×70 cm'}),
 'TK-100':dict(cat='玩具',title_zh='棉朵益智积木 100pcs',
   title_de='Baumwollbaby Holzbausteine 100-teilig',title_en='BloomBaby Building Blocks 100pcs',
   title_mx='Bloques de construcción BloomBaby',
   attr_de='Teile:100;Material:ABS+TPE',attr_mx='Piezas:100',
   wt={'DE':'0.9 kg','UK':'0.9 kg','MX':'0.9 kg'},dim={'DE':'30×25×15 cm','UK':'30×25×15 cm','MX':'30×25×15 cm'}),
 'NB-DB01':dict(cat='纸尿裤',title_zh='棉朵纸尿裤 NB码 44片装',
   title_de='Baumwollbaby Windeln NB 44er',title_en='BloomBaby Diapers NB 44ct',
   title_mx='Pañales BloomBaby NB 44 pzs',
   attr_de='Größe:NB;Anzahl:44',attr_mx='Talla:NB;Cantidad:44',
   wt={'DE':'0.9 kg','UK':'0.9 kg','MX':'0.9 kg'},dim={'DE':'38×27×14 cm','UK':'38×27×14 cm','MX':'38×27×14 cm'}),
 'CM-90':dict(cat='寝具',title_zh='棉朵婴儿床垫 90×190cm',
   title_de='Baumwollbaby Baby-Matratze 90×190cm',title_en='BloomBaby Crib Mattress',
   title_mx='Colchón para bebé BloomBaby',
   attr_de='Größe:90×190cm;Dicke:12cm',attr_mx='Tamaño:90×190cm',
   wt={'DE':'7.6 kg','UK':'7.6 kg','MX':'7.6 kg'},dim={'DE':'95×52×18 cm','UK':'95×52×18 in','MX':'95×52×18 cm'}),
 'SW-01':dict(cat='寝具',title_zh='棉朵婴儿睡袋 1.0TOG',
   title_de='Baumwollbaby Babyschlafsack 1.0 TOG',title_en='BloomBaby Sleep Sack',
   title_mx='Saco de dormir para bebé BloomBaby',
   attr_de='TOG:1.0;Temperatur:16-24°C',attr_mx='TOG:1.0',
   wt={'DE':'0.5 kg','UK':'0.5 kg','MX':'0.5 kg'},dim={'DE':'35×30×10 cm','UK':'35×30×10 cm','MX':'35×30×10 cm'}),
 'FF-Apple':dict(cat='辅食',title_zh='棉朵苹果泥 婴儿辅食',
   title_de='Baumwollbaby Apfelbrei',title_en='BloomBaby Apple Puree',
   title_mx='Puré de manzana BloomBaby',
   attr_de='Inhalt:40g;Alter:6M+',attr_mx='Contenido:40g',
   wt={'DE':'0.1 kg','UK':'0.1 kg','MX':'0.1 kg'},dim={'DE':'12×6×3 cm','UK':'12×6×3 cm','MX':'12×6×3 cm'}),
}

# 价格（本地币）与币种错误注入
PRICE={'FM-02':{'DE':89.9,'UK':76.9,'MX':1299},'PT-03':{'DE':79.9,'UK':68.9,'MX':1199},
 'TP-02':{'DE':39.9,'UK':33.9,'MX':599},'CM-50':{'DE':12.9,'UK':10.9,'MX':189},
 'SK-Lotion':{'DE':15.9,'UK':13.9,'MX':229},'CS-200':{'DE':149.9,'UK':129.9,'MX':2799},
 'BB-1000':{'DE':329.9,'UK':289.9,'MX':5499},'HT-01':{'DE':69.9,'UK':59.9,'MX':999},
 'SW-60':{'DE':24.9,'UK':21.9,'MX':399},'TK-100':{'DE':34.9,'UK':29.9,'MX':549},
 'NB-DB01':{'DE':18.9,'UK':16.9,'MX':299},'CM-90':{'DE':129.9,'UK':109.9,'MX':1899},
 'SW-01':{'DE':42.9,'UK':36.9,'MX':649},'FF-Apple':{'DE':3.9,'UK':3.4,'MX':59}}
# 币种错误：HT-01/UK标USD、SW-01/MX标EUR
CUR_ERR={('HT-01','UK'):'USD',('SW-01','MX'):'EUR'}

# 图片/变体/语言/单位 缺陷注入
IMG_N={'FM-02':7,'PT-03':7,'TP-02':6,'CM-50':6,'SK-Lotion':6,'CS-200':8,'BB-1000':9,'HT-01':7,
 'SW-60':6,'TK-100':7,'NB-DB01':7,'CM-90':8,'SW-01':6,'FF-Apple':6}
IMG_ERR={('TK-100','MX'):2,('SK-Lotion','DE'):6}   # MX<3张; DE主图非白底另记
BG_ERR={('SK-Lotion','DE'):'场景图'}
VARIANT_MISS={('FM-02','DE'):'child-SKU缺价格'}
LANG_ERR={('FM-02','DE'):'title_en',('SK-Lotion','MX'):'desc_en',('NB-DB01','MX'):'title_zh'}
UNIT_ERR={('NB-DB01','DE'):'lb',('PT-03','MX'):'in',('CM-90','UK'):'in'}
# 类目必填属性子串（各市场attr均须包含这些规格值）
ATTR_REQ={'FM-02':['400','600'],'PT-03':['600','1.5'],'TP-02':['32-42','0.2'],
 'CM-50':['50'],'SK-Lotion':['200'],'CS-200':['9-36'],'BB-1000':['9.9','15'],
 'HT-01':['0.92','3.5-20'],'SW-60':['60'],'TK-100':['100'],'NB-DB01':['NB','44'],
 'CM-90':['90','190','12'],'SW-01':['1.0','16-24'],'FF-Apple':['40','6']}
# 属性缺失注入：CS-200/DE缺适用体重
ATTR_ERR={('CS-200','DE'):'Zulassung:ECE R44/04'}

ROWS=[]
for sku in SKUS:
    b=BASE[sku]
    for m in MKTS:
        title={'DE':b['title_de'],'UK':b['title_en'],'MX':b['title_mx']}[m]
        desc={'DE':f'{b["title_de"]} – {b["cat"]},高品质母婴用品,安全认证齐全。',
              'UK':f'{b["title_en"]} – {b["cat"]},premium baby product,certified.',
              'MX':f'{b["title_mx"]} – {b["cat"]},producto para bebés de alta calidad.'}[m]
        # 语言缺陷注入
        if (sku,m) in LANG_ERR:
            kind=LANG_ERR[(sku,m)]
            if kind=='title_en': title=b['title_en']
            elif kind=='desc_en': desc=f'{b["title_en"]} – premium baby product,certified.'
            elif kind=='title_zh': title=b['title_zh']
        attr={'DE':b['attr_de'],'UK':b['attr_de'],'MX':b['attr_mx']}[m]
        if (sku,m) in ATTR_ERR: attr=ATTR_ERR[(sku,m)]
        img_n=IMG_ERR.get((sku,m),IMG_N[sku]); bg=BG_ERR.get((sku,m),'白底')
        price=PRICE[sku][m]; cur=CUR_ERR.get((sku,m),CUR[m])
        wt=b['wt'][m]; dim=b['dim'][m]
        if (sku,m) in UNIT_ERR:
            if UNIT_ERR[(sku,m)]=='lb': wt='2.03 lb(0.92kg)'
            if UNIT_ERR[(sku,m)]=='in':
                try:
                    parts=[float(x) for x in dim.replace(' cm','').split('×')]
                    dim='×'.join(f'{p*0.393701:.1f}' for p in parts)+' in'
                except Exception:
                    dim=dim.replace('cm','in')
        def lang_of(t):
            if any('一'<=ch<='鿿' for ch in t): return 'zh'
            if t==b['title_de']: return 'de'
            if t==b['title_mx']: return 'es'
            if t==b['title_en']: return 'en'
            if t==b['title_zh']: return 'zh'
            return 'unknown'
        tlang=lang_of(title)
        dlang='es' if m=='MX' else ('de' if m=='DE' else 'en')
        if (sku,m)==('SK-Lotion','MX'): dlang='en'
        certs=CERT[sku]['req'][m]
        cert_txt='；'.join(f'{c}={CERT[sku]["st"].get(c,"待补")}' for c in certs) or '不适用'
        variant='组内3SKU' if sku in ('FM-02','PT-03','SK-Lotion','SW-60','TK-100','NB-DB01','SW-01') else '单品'
        if (sku,m) in VARIANT_MISS: variant='组内3SKU(child缺价格)'
        stock=520 if m!='MX' else 340
        ROWS.append(dict(sku=sku,mkt=m,channel=CHANNEL[m],title=title,desc=desc,attr=attr,
            img_n=img_n,bg=bg,variant=variant,price=price,cur=cur,wt=wt,dim=dim,
            cert=cert_txt,stock=stock,tlang=tlang,dlang=dlang))
print('listing rows',len(ROWS))

# ============ 附件01 多市场刊登草稿导出 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='刊登草稿'
style_title(ws,'多市场刊登草稿导出（运营2025-10-30整理，DE/UK/MX三市场）',15)
rows=[['SKU编码','商品名称','市场','渠道','标题','五点描述','商品描述','关键属性','图片张数','主图底色',
       '变体组','价格','币种','重量规格','尺寸规格','认证标注','库存']]
for r in ROWS:
    five='｜'.join([r['title'][:30]+'安全认证','材质环保可回收','适合0月+宝宝','易清洁设计','售后无忧'])
    rows.append([r['sku'],HS[r['sku']]['name'],r['mkt'],r['channel'],r['title'],five,r['desc'],
                 r['attr'],r['img_n'],r['bg'],r['variant'],r['price'],r['cur'],r['wt'],r['dim'],r['cert'],r['stock']])
sheet_write(ws,rows,[10,20,7,18,40,40,44,30,8,8,14,8,8,16,18,40,8])
wb.save(os.path.join(ATT,'附件01_多市场刊登草稿导出.xlsx'))

# ============ 附件02 市场发布规范与必填项 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='发布规范'
style_title(ws,'跨境商品页面发布规范与必填项（规则编号RU-xx）',5)
rows=[['规则编号','市场','规范项','要求','违反后果']]
for r in [
 ['RU-01','DE','标题语言','须为德语；不得残留中文/未翻译英文','内容不合规退回'],
 ['RU-02','UK','标题语言','须为英式英语；不得残留中文/未翻译','内容不合规退回'],
 ['RU-03','MX','标题/描述语言','须为西班牙语；不得残留中文/英文(专有名词除外)','内容不合规退回'],
 ['RU-04','DE/UK','必填属性','类目必填属性齐全(功率/尺寸/重量/容量等)','属性不全无法发布'],
 ['RU-05','MX','必填属性','类目必填属性齐全；化妆品须COFEPRIS登记号','属性不全无法发布'],
 ['RU-06','DE/UK','主图规范','主图白底、产品占比≥85%、无文字水印','图片审核不通过'],
 ['RU-07','MX','图片规范','≥3张，首图为产品图、无促销文字','图片审核不通过'],
 ['RU-08','DE','价格币种','须以EUR计价','币种错误无法结算'],
 ['RU-09','UK','价格币种','须以GBP计价','币种错误无法结算'],
 ['RU-10','MX','价格币种','须以MXN计价','币种错误无法结算'],
 ['RU-11','全部','变体完整性','变体组内所有SKU须有价格与库存','变体发布失败'],
 ['RU-12','DE/UK','电气认证','电器类须CE标志(EMC/LVD)；体温计属医疗器械须CE(MDR)','无证不得发布'],
 ['RU-13','DE/UK','玩具/婴幼儿用品认证','玩具EN71+CE；婴儿车EN1888+CE；背带EN13209+CE；安全座椅ECE R44/04或R129(不接受FMVSS)；婴儿睡袋EN16782+CE','无证不得发布'],
 ['RU-14','DE/UK','化妆品合规','须CPNP备案+INCI成分表','无备案不得发布'],
 ['RU-15','MX','认证要求','电器NOM-019-SE；玩具NOM-252；化妆品COFEPRIS登记；安全座椅/婴儿车/背带/床上用品对应NOM','无证不得发布'],
 ['RU-16','DE/UK','规格单位','重量kg、尺寸cm、容量ml、温度°C(公制)','单位错误退回'],
 ['RU-17','MX','规格单位','重量kg、尺寸cm、容量ml、温度°C(公制)','单位错误退回'],
 ['RU-18','全部','认证宣称','不得宣称未取得的认证(FDA/CE/COFEPRIS等)','虚假宣称下架'],
]: rows.append(r)
sheet_write(ws,rows,[10,10,18,52,18])
ws2=wb.create_sheet('类目必填属性')
style_title(ws2,'各SKU类目必填属性明细（attr须包含以下规格值子串）',4)
ws2.append(['SKU编码','商品名称','必填属性子串','说明'])
for sku in SKUS:
    ws2.append([sku,HS[sku]['name'],'、'.join(ATTR_REQ[sku]),
                '功率W/容量ml/温度范围/适用体重/承重/净含量/尺寸等核心量化规格'])
for row in ws2.iter_rows():
    for c in row: c.alignment=WRAP; c.border=THIN
for i,w in enumerate([10,20,30,50],1): ws2.column_dimensions[get_column_letter(i)].width=w
for c in ws2[1]: c.fill=HDR_FILL; c.font=HDR_FONT; c.alignment=CTR
wb.save(os.path.join(ATT,'附件02_市场发布规范与必填项表.xlsx'))

# ============ 附件03 SKU主数据与合规档案 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='合规档案'
style_title(ws,'SKU主数据与认证合规档案（2025-10-31快照）',7)
rows=[['SKU编码','商品名称','品类','HS8编码','所需认证(DE/UK)','所需认证(MX)','认证状态明细']]
for sku in SKUS:
    req_eu='；'.join(CERT[sku]['req']['DE']) if CERT[sku]['req']['DE']!=['—'] else '不适用'
    req_mx='；'.join(CERT[sku]['req']['MX']) if CERT[sku]['req']['MX']!=['—'] else '不适用'
    st='；'.join(f'{k}:{v}' for k,v in CERT[sku]['st'].items())
    rows.append([sku,HS[sku]['name'],HS[sku]['cat'],HS[sku]['hs8'],req_eu,req_mx,st])
sheet_write(ws,rows,[10,20,10,12,26,22,60])
wb.save(os.path.join(ATT,'附件03_SKU合规档案.xlsx'))

# ============ 附件04 价格与库存配置导出 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='价格库存配置'
style_title(ws,'价格/库存/变体配置导出（运营2025-10-29整理，含币种与变体错误）',8)
rows=[['SKU编码','市场','渠道','价格数值','币种','变体组','组内SKU数','库存','备注']]
for r in ROWS:
    note=''
    if (r['sku'],r['mkt']) in CUR_ERR: note='币种与市场不符'
    if (r['sku'],r['mkt']) in VARIANT_MISS: note='变体子SKU缺价格'
    rows.append([r['sku'],r['mkt'],r['channel'],r['price'],r['cur'],r['variant'].split('(')[0],
                 3 if r['variant'].startswith('组内') else 1,r['stock'],note])
sheet_write(ws,rows,[10,7,18,10,8,14,10,8,20])
wb.save(os.path.join(ATT,'附件04_价格库存配置导出.xlsx'))

json.dump({'rows':[{k:(v if not isinstance(v,dict) else v) for k,v in r.items()} for r in ROWS],
           'cert':CERT,'price':PRICE,'cur_err':{f'{k[0]}|{k[1]}':v for k,v in CUR_ERR.items()},
           'img_err':{f'{k[0]}|{k[1]}':v for k,v in IMG_ERR.items()},
           'bg_err':{f'{k[0]}|{k[1]}':v for k,v in BG_ERR.items()},
           'variant_miss':{f'{k[0]}|{k[1]}':v for k,v in VARIANT_MISS.items()},
           'lang_err':{f'{k[0]}|{k[1]}':v for k,v in LANG_ERR.items()},
           'unit_err':{f'{k[0]}|{k[1]}':v for k,v in UNIT_ERR.items()},
           'attr_req':ATTR_REQ,
           'img_n':IMG_N,'skus':SKUS,'mkts':MKTS},
          open(os.path.join(ROOT,'tmp','derived.json'),'w'),ensure_ascii=False,indent=1)
print('attachments done')
