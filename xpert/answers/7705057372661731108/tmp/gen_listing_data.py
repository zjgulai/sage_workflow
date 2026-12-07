#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# 任务 7705057372661731108 发布跨境商品页面(Amazon US内容合规审查) —— 数据/附件生成
# 产出：attachments/4份xlsx + tmp/derived.json（缺陷期望值）
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
from wave03_master import COMMERCIAL, load_hs
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

ROOT = '/Users/pray/project/xpert/answers/7705057372661731108'
ATT = os.path.join(ROOT, 'attachments')
os.makedirs(ATT, exist_ok=True)
HS = load_hs()

HDR_FILL = PatternFill('solid', fgColor='1F4E78'); HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
THIN = Border(*[Side(style='thin', color='B0B0B0')]*4)
WRAP = Alignment(wrap_text=True, vertical='top'); CTR = Alignment(horizontal='center', vertical='center', wrap_text=True)

def sheet_write(ws, rows, widths=None):
    for r in rows: ws.append(r)
    for row in ws.iter_rows():
        for c in row: c.alignment = WRAP; c.border = THIN
    if widths:
        for i,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=w
    for c in ws[1]: c.fill=HDR_FILL; c.font=HDR_FONT; c.alignment=CTR

def style_title(ws,title,ncols):
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=ncols)
    c=ws.cell(1,1,title); c.font=Font(bold=True,size=12); c.alignment=Alignment(vertical='center')
    ws.row_dimensions[1].height=24

# ============ 15个SKU刊登内容（含刻意缺陷） ============
# 字段: sku, title, b1..b5, desc, attrs(dict), imgs, main_bg, variant, status
# defects 由人工审查规则判定；下方 EXPECTED 记录期望缺陷（供校验）
L = {}

L['NB-DB01'] = dict(
 title='BloomBaby Newborn Diapers NB Size 1 Daily Use 44 Count',
 b=['BloomBaby NB diapers for newborns, gentle on sensitive skin',
    'Absorbent core locks wetness for up to 12 hours',
    'Soft breathable outer cover keeps baby dry and comfy all day',
    'Easy tabs and stretchy sides for quick changes on the go',
    'Best value newborn diapers you will ever buy, guaranteed'],
 desc='Daily use newborn diapers. 44 count pack.',
 attrs={'数量规格':'44片/包','适用月龄尺码':'NB(0-5kg)','材质':'无纺布+SAP+PE膜','净含量':'每片约42g','保质期':'36个月','品牌':'BloomBaby'},
 imgs=5, main_bg='白底', variant='单品', status='草稿')

L['FW-80'] = dict(
 title='BloomBaby Baby Wipes 80ct Hypoallergenic Unscented Thick Soft Sensitive Skin Moisturizing Clean Facial Body Diaper Area Travel Pack 6 Packs Gentle Formula for Newborns and Toddlers Daily Care Sensitive★',
 b=['BloomBaby wipes are 99.9% pure water, ultra soft for newborn skin',
    'Kills germs and bacteria on contact for hygienic cleaning',
    'Thick durable cloth keeps hands clean during diaper changes',
    'No alcohol no parabens dermatologist tested gentle formula',
    'Perfect for faces hands bottoms and car seats on the go'],
 desc='Baby wipes 80ct x6 packs.',
 attrs={'数量规格':'80抽/包×6','适用月龄尺码':'NB+','材质':'无纺布','浸渍液':'表面活性剂清洁液','保质期':'24个月','品牌':'BloomBaby'},
 imgs=6, main_bg='白底', variant='单品', status='草稿')

L['BF-150'] = dict(
 title='BloomBaby Anti-Colic Baby Bottle 150ml with Soft Silicone Nipple Slow Flow BPA Free Leakproof Newborn Feeding Gift',
 b=['BloomBaby bottle designed with anti-colic vent to reduce air intake and colic',
    'Soft food-grade silicone nipple mimics natural breastfeeding for easy latch',
    'Wide neck 150ml capacity easy to fill clean and assemble quickly',
    'Dishwasher safe and boil safe up to 100°C for daily sterilizing',
    'FDA approved baby bottle trusted by millions of parents worldwide'],
 desc='Anti-colic baby bottle 150ml.',
 attrs={'容量':'150ml','材质':'PP+食品级硅胶','适用年龄':'0月+','是否食品接触级':'是','认证':'FDA 510(k)(待补)','品牌':'BloomBaby'},
 imgs=6, main_bg='白底', variant='容量150ml/250ml', status='草稿')

L['SC-250'] = dict(
 title='BloomBaby Anti-Leak Straw Cup 250ml Spill Proof Leakproof Kids Water Bottle Sippy Cup for Toddlers BPA Free',
 b=['BloomBaby straw cup is 100% spill proof and leak proof guaranteed forever',
    'Soft silicone straw is gentle on teeth and gums during early drinking',
    'One hand flip straw valve lets kids drink independently with no spills',
    '250ml capacity with measurement marks for hydration tracking',
    'BPA free durable Tritan material safe for daily use and drops'],
 desc='Spill proof straw cup 250ml.',
 attrs={'容量':'250ml','材质':'PP+硅胶吸管','适用年龄':'6月+','是否食品接触级':'是','品牌':'BloomBaby'},
 imgs=4, main_bg='场景图', variant='单品', status='草稿')

L['FM-02'] = dict(
 title='BLOOMBABY BABY FOOD MAKER 400W MULTI FUNCTION STEAM BLEND PUREE MACHINE FOR HOMEMADE BABY FOOD',
 b=['All in one machine steams blends and purees fresh food in 20 minutes',
    'Smart touch panel with 24 hour keep warm and memory function',
    'Dual blade system and 600ml cup make smooth lump free purees',
    'Certified organic materials and BPA free food grade parts',
    'Easy to clean detachable parts dishwasher safe for busy parents'],
 desc='Baby food maker 400W.',
 attrs={'功率':'400W','研磨杯容量':'600ml','温度范围':'1-100°C可调','适用年龄':'6月+','材质':'PP+不锈钢','品牌':'BloomBaby'},
 imgs=7, main_bg='白底', variant='单品', status='草稿')

L['BS-4P'] = dict(
 title='BloomBaby Baby Crib Bedding Set 4 Piece Egyptian Cotton Fitted Sheet Quilt Cover Pillowcases Soft Breathable for Standard Crib',
 b=['BloomBaby 4 piece crib bedding set fits standard 120x60cm cribs',
    'Egyptian long staple cotton gives silky soft and breathable feel',
    'Elastic fitted sheet stays snug on mattress without slipping',
    'Reversible quilt cover and two pillowcases complete the set',
    'Machine washable and dryer friendly for easy baby laundry day'],
 desc='Crib bedding 4 piece set.',
 attrs={'件数':'4件套','尺寸':'适配120×60cm婴儿床','材质':'纯棉','品牌':'BloomBaby','适用年龄':'0月+'},
 imgs=8, main_bg='白底', variant='尺寸120×60cm', status='草稿')

L['CM-90'] = dict(
 title='BloomBaby Orthopedic Support Baby Crib Mattress 90x190cm High Density Memory Foam Breathable Waterproof Cover CertiPUR-US Foam Dual Sided Medium Firm for Newborns Infants and Toddlers Safe Sleep Support',
 b=['Orthopedic-grade memory foam supports healthy spine development in babies',
    'Doctor recommended medium firm surface ideal for newborn to toddler',
    'Breathable 3D mesh cover keeps baby cool and dry all night long',
    'Waterproof TPU layer protects core from leaks and spills easily',
    'Fits standard 90x190cm cribs with snug gap free edges for safety'],
 desc='Support crib mattress 90x190cm.',
 attrs={'尺寸':'90×190cm','厚度':'12cm','填充材质':'椰棕+乳胶','硬度':'中硬','适用年龄':'0月+','品牌':'BloomBaby'},
 imgs=6, main_bg='白底', variant='尺寸90×190cm', status='草稿')

L['MP-60'] = dict(
 title='BloomBaby Waterproof Diaper Changing Pad Cover 60x80cm Reusable Bed Pad Leakproof Absorbent Soft for Baby Crib and Travel',
 b=['BloomBaby pad is 100% waterproof and machine washable',
    'Absorbent quilted top layer keeps sheets dry through the night',
    'Non slip bottom grips mattress securely for safe diaper changes',
    'Soft plush surface gentle on baby sensitive delicate skin',
    'Cure diaper rash quickly with this therapeutic grade cover'],
 desc='Waterproof changing pad 60x80cm.',
 attrs={'尺寸':'60×80cm','厚度':'0.3cm','材质':'PEVA防水+棉背','品牌':'BloomBaby'},
 imgs=5, main_bg='白底', variant='单品', status='草稿')

L['BS-300'] = dict(
 title='BloomBaby Organic Baby Shampoo and Body Wash 2 in 1 Gentle Tear Free Daily Clean 300ml for Newborn Sensitive Skin',
 b=['Organic certified gentle formula cleans hair and body in one step',
    'Tear free pH balanced for newborn delicate sensitive skin',
    'No sulfates no parabens no artificial fragrance or dyes',
    'Moisturizing natural oils leave skin soft and hydrated',
    'Pediatrician tested daily use from birth for boys and girls'],
 desc='Baby wash 2 in 1 300ml.',
 attrs={'净含量':'300ml','适用年龄':'0月+','备案类别':'二类婴童洗护','使用方法':'取适量揉搓清水冲净','品牌':'BloomBaby'},
 imgs=6, main_bg='白底', variant='单品', status='草稿')

L['CM-50'] = dict(
 title='BloomBaby Diaper Rash Cream 50g Zinc Oxide Soothing Ointment for Babies Pediatrician Recommended FDA Approved',
 b=['BloomBaby cream treats and cures diaper rash in 24 hours guaranteed',
    'Contains 40% zinc oxide to create protective barrier on skin',
    'FDA approved pediatrician recommended formula for daily use',
    'Fragrance free hypoallergenic safe for newborn sensitive skin',
    'Easy squeeze tube with flip cap for one handed diaper changes'],
 desc='Diaper rash cream 50g.',
 attrs={'净含量':'50g','适用年龄':'0月+','备案类别':'化妆品-皮肤调理','使用方法':'清洁后薄涂患处','品牌':'BloomBaby'},
 imgs=6, main_bg='白底', variant='单品', status='草稿')

L['TK-100'] = dict(
 title='BloomBaby Building Blocks Set 100pcs Colorful Educational STEM Toys for Toddlers Ages 1 2 3 4 Kids Gift',
 b=['BloomBaby 100 piece building block set sparks creativity and STEM learning',
    'Bright colors and varied shapes encourage fine motor skill development',
    'Safe for babies ages 0 to 36 months under parent supervision',
    'Storage bag included for quick tidy up after playtime fun',
    'The safest educational toys on the market guaranteed non toxic'],
 desc='Building blocks 100pcs.',
 attrs={'件数':'100pcs','适用年龄':'12月+','材质':'ABS+TPE','单块尺寸':'≤5cm','认证':'EN71/CPC(待补)','品牌':'BloomBaby'},
 imgs=4, main_bg='场景图', variant='单品', status='草稿')

L['SW-60'] = dict(
 title='BloomBaby Sensory Ball 60cm Inflatable Physical Therapy Exercise Ball for Babies Toddlers Balance Coordination',
 b=['BloomBaby sensory ball strengthens muscles and improves balance in babies',
    'Perfect for physical therapy and occupational therapy at home',
    'Burst resistant 0.5mm PVC with soft anti slip handle grip',
    '60cm diameter fits standard strollers and playpens easily',
    'Pumps quickly with included hand pump for instant play fun'],
 desc='Sensory ball 60cm.',
 attrs={'直径':'60cm','材质':'PVC+ABS把手','适用年龄':'6月+','承重':'50kg','品牌':'BloomBaby'},
 imgs=7, main_bg='白底', variant='单品', status='草稿')

L['BB-1000'] = dict(
 title='BloomBaby Lightweight Stroller BB-1000 Full Recline Travel System One Hand Fold Compact Baby Carriage with Adjustable Canopy and Storage Basket for Newborns Infants and Toddlers up to 15kg Daily Walks Gift',
 b=['BloomBaby stroller folds with one hand in 3 seconds for easy storage',
    'Full 170 degree recline flat seat ideal for newborn to toddler naps',
    'Large canopy with UV protection and peekaboo window for sunny days',
    'Airplane travel approved compact size fits overhead cabin bins',
    'All terrain wheels with suspension for smooth rides on any surface'],
 desc='Lightweight stroller.',
 attrs={'承重':'15kg','展开尺寸':'98×55×105cm','折叠方式':'一键折叠','适用月龄':'新生儿-3岁','认证':'CCC/EN1888(待补)','品牌':'BloomBaby'},
 imgs=6, main_bg='白底', variant='颜色:灰/粉', status='草稿')

L['CS-200'] = dict(
 title='BloomBaby Convertible Car Seat 9-36kg Group 0 1 2 3 FMVSS 213 Certified Side Impact Protection for Infants Toddlers',
 b=['BloomBaby car seat is the safest choice with side impact protection',
    'FMVSS 213 certified for US road safety standards compliance',
    '4 position harness and 5 point safety system grows with your child',
    'Convertible rear forward facing for newborns through big kids',
    'Machine washable cover and cup holder for long road trips'],
 desc='Convertible car seat.',
 attrs={'适用体重':'9-36kg(9月-12岁)','安装方式':'ISOFIX+安全带','认证':'FMVSS 213(待补)','品牌':'BloomBaby','产地':'中国'},
 imgs=6, main_bg='白底', variant='单品', status='草稿')

L['TP-02'] = dict(
 title='BloomBaby Forehead Thermometer Infrared Digital Thermometer Medical Grade Fever Detector for Baby Adults 32-42C',
 b=['BloomBaby thermometer gives accurate readings in 1 second for quick checks',
    'Medical grade clinical accuracy ±0.2°C trusted by doctors worldwide',
    'Diagnose fever early with fever alarm and color coded display',
    'Non contact infrared for hygienic no touch temperature taking',
    'Large backlit LCD silent mode for nighttime baby checks easy'],
 desc='Forehead thermometer.',
 attrs={'量程':'32-42°C','精度':'±0.2°C','供电':'2×AAA(不含)','适用对象':'婴幼儿及成人','品牌':'BloomBaby','认证':'FDA 510(k)(待补)'},
 imgs=6, main_bg='白底', variant='单品', status='草稿')

SKUS = list(L.keys())

# ============ 附件01 刊登内容导出 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title='刊登内容导出'
style_title(ws,'Amazon US 刊登内容导出（2025-11-01 待发布批次，15个SKU）',12)
rows=[['SKU编码','商品名称','一级类目','listing标题','五点描述(bullet1-5)','商品描述','关键属性','图片张数','主图底色','变体主题','发布状态','备注']]
for sku in SKUS:
    d=L[sku]; hs=HS[sku]
    bullets='\n'.join(f'{i+1}. {b}' for i,b in enumerate(d['b']))
    attrs='；'.join(f'{k}:{v}' for k,v in d['attrs'].items())
    rows.append([sku,hs['name'],hs['cat'],d['title'],bullets,d['desc'],attrs,d['imgs'],d['main_bg'],d['variant'],d['status'],'—'])
sheet_write(ws,rows,[10,20,9,60,70,30,50,8,9,16,9,8])
wb.save(os.path.join(ATT,'附件01_Amazon US刊登内容导出.xlsx'))

# ============ 附件02 规范与禁用词表 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title='标题与描述规范'
style_title(ws,'Amazon US 刊登规范（规则编号 LT-xx / WL-xx）',4)
rows=[['规则编号','适用位置','规范内容','违规示例']]
for r in [
 ['LT-01','标题','标题长度≤200字符（含空格标点）','标题215字符仍提交'],
 ['LT-02','标题','禁止全大写单词（品牌名BloomBaby除外）','BLOOMBABY BABY FOOD MAKER'],
 ['LT-03','标题','禁止特殊符号★!™®#$%^*等（允许& , - / ( )）','标题含★'],
 ['LT-04','标题','品牌名最多出现1次','BloomBaby BloomBaby双瓶装'],
 ['LT-05','标题/描述','禁止促销词：best/#1/free/cheap/sale/guaranteed/lowest price','Best value...guaranteed'],
 ['LT-06','标题/描述','禁止医疗功效宣称：cure/treat/diagnose/medical grade/clinical/doctor recommended用于非医疗器械','treats diaper rash','diagnose fever'],
 ['LT-07','标题','禁止关键词堆砌：同一实义词重复≥3次','wipes wipes wipes gentle wipes'],
 ['LT-08','标题','必须含品名+核心规格+适用对象','缺容量/尺寸等关键参数'],
 ['LT-10','五点描述','每条bullet≤500字符，共5条','bullet超500字符'],
 ['LT-11','五点描述','禁止绝对化宣称：100%/never/always/guaranteed/safest/best/only','100% spill proof guaranteed forever'],
 ['LT-12','五点描述/描述','禁止未经证实的认证与功效宣称：FDA approved、organic、certified、clinical、physician/doctor recommended、FAA/airline approved','FDA approved','Certified organic','Doctor recommended'],
 ['LT-13','五点描述','每条bullet须含可验证卖点（材质/尺寸/功能/适用），不得纯形容词','soft comfy nice great good'],
 ['LT-14','描述','描述≤2000字符，不得与bullet大量重复','描述复制bullet全文'],
 ['LT-20','图片','主图：纯白底(RGB255,255,255)、产品占比≥85%、长边≥1000px','主图为场景图/彩色底'],
 ['LT-21','图片','每个SKU至少6张图片（主图+场景+细节+尺寸图）','仅4-5张'],
 ['LT-22','图片','图片不得含促销文字/水印/logo以外标识','图片含BEST/SALE字样'],
 ['LT-23','属性','类目必填属性必须完整（见附件04）','缺认证/尺寸/适用年龄'],
 ['LT-24','变体','变体主题须与父ASIN一致，子体属性差异唯一','容量变体混入颜色属性'],
 ['LT-25','全局','婴幼儿用品安全宣称（safe/non-toxic）须有CPSIA/CPC支撑文件','safe for newborn无证书'],
]: rows.append(r)
sheet_write(ws,rows,[10,12,80,40])

ws = wb.create_sheet('禁用词与宣称清单')
style_title(ws,'禁用词与受限宣称清单（WL-xx，命中即违规）',4)
rows=[['词条/短语','类别','关联规则','说明']]
for r in [
 ['best','#1畅销/最优类','LT-05','促销极限词'],
 ['#1','销量排名宣称','LT-05','未经证明不得使用'],
 ['free','免费宣称','LT-05','如BPA free可豁免（材质事实），free shipping类禁止'],
 ['cheap','低价宣称','LT-05','促销极限词'],
 ['sale','促销宣称','LT-05','标题/描述禁用'],
 ['guaranteed','绝对保证','LT-05/LT-11','绝对化宣称'],
 ['100%','绝对化','LT-11','如100% waterproof/纯水宣称须证据'],
 ['never','绝对化','LT-11','绝对化副词'],
 ['always','绝对化','LT-11','绝对化副词'],
 ['safest','绝对化安全','LT-11','安全类绝对宣称'],
 ['cure','医疗功效','LT-06','治疗宣称禁用'],
 ['treat','医疗功效','LT-06','治疗宣称禁用'],
 ['treats','医疗功效','LT-06','treats diaper rash违规'],
 ['diagnose','医疗功效','LT-06','诊断宣称禁用'],
 ['medical grade','医疗级宣称','LT-06','非医疗器械禁用'],
 ['doctor recommended','医生推荐','LT-12','需推荐人资质证明'],
 ['physician recommended','医生推荐','LT-12','同上'],
 ['clinical','临床宣称','LT-12','需临床数据'],
 ['clinically proven','临床证明','LT-12','需临床数据'],
 ['FDA approved','FDA批准','LT-12','婴童用品多非FDA审批对象，如实标注510(k)状态'],
 ['FDA registered','FDA注册','LT-12','须与实际注册状态一致'],
 ['organic','有机宣称','LT-12','须有有机认证'],
 ['certified','认证宣称','LT-12','须有对应证书'],
 ['airplane/airline approved','航空批准','LT-12','须有航空公司批准文件'],
 ['orthopedic','骨科/矫形','LT-06','非医疗器械禁用'],
 ['physical therapy','物理治疗','LT-06','康复宣称禁用'],
 ['hypoallergenic','低敏宣称','LT-25','需CPSIA测试报告支撑'],
 ['non-toxic','无毒宣称','LT-25','需检测报告支撑'],
 ['therapeutic','治疗级','LT-06','治疗宣称禁用'],
]: rows.append(r)
sheet_write(ws,rows,[26,14,10,50])

ws = wb.create_sheet('口径说明')
style_title(ws,'审查口径说明',2)
for r in [
 ['项目','说明'],
 ['审查范围','附件01的15个SKU×标题/五点描述/描述/关键属性/图片/变体六个维度全量审查'],
 ['判定原则','命中禁用词清单或违反LT规范即为缺陷；同一字段可含多个缺陷分别计数'],
 ['标题字符数','含空格与标点的总字符数，>200判LT-01违规'],
 ['修正原则','修正后标题≤200字符且不含禁用词/绝对词/未证实认证宣称；修正描述同步删除违规表述'],
 ['图片判定','按导出字段"图片张数/主图底色"判定LT-20/21；图片内容文字覆盖按备注判定LT-22'],
 ['属性判定','按附件04类目必填属性逐项核对；属性值错误（如适用年龄0-36月与12月+不符）按LT-23违规'],
 ['发布建议','缺陷0→可直接发布；缺陷1-3且无阻断项→修正后发布；含医疗宣称/未证实认证/图片严重缺失→阻断待补证'],
]: ws.append(r)
for row in ws.iter_rows():
    for c in row: c.alignment=WRAP; c.border=THIN
for i,w in enumerate([14,100],1): ws.column_dimensions[get_column_letter(i)].width=w
for c in ws[1]: c.fill=HDR_FILL; c.font=HDR_FONT; c.alignment=CTR
wb.save(os.path.join(ATT,'附件02_Amazon刊登规范与禁用词表.xlsx'))

# ============ 附件03 商品规格主数据 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title='规格主数据'
style_title(ws,'商品规格主数据（公制口径，2025-10-31快照）',8)
rows=[['SKU编码','商品名称','一级类目','规格项','规格值','单位','数据来源','备注']]
for sku in SKUS:
    c=COMMERCIAL[sku]; specs=c['specs']
    for k,v in specs.items():
        rows.append([sku,HS[sku]['name'],HS[sku]['cat'],k,v,'—','ERP主数据','—'])
    rows.append([sku,HS[sku]['name'],HS[sku]['cat'],'单件重量',c['wt'],'kg','ERP主数据','—'])
    rows.append([sku,HS[sku]['name'],HS[sku]['cat'],'包装尺寸','×'.join(str(x) for x in c['dims']),'cm(长×宽×高)','ERP主数据','—'])
sheet_write(ws,rows,[10,20,9,12,30,12,12,20])
wb.save(os.path.join(ATT,'附件03_商品规格主数据.xlsx'))

# ============ 附件04 类目属性要求 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title='类目必填属性'
style_title(ws,'Amazon US 类目必填属性表（按一级类目）',5)
rows=[['一级类目','属性名','是否必填','取值要求','本批SKU']]
CAT_ATTRS = {
 '消耗品':['数量规格(片/抽/条)','适用月龄尺码','材质','净含量','保质期','是否食品接触级(湿巾)'],
 '喂养':['容量/功率','材质','适用年龄','是否食品接触级','认证状态','变体维度'],
 '家居':['尺寸','材质','填充物','适用年龄','可调节性','床品件数'],
 '洗护':['净含量','成分/INCI','适用年龄','备案类别','使用方法','是否食品级'],
 '玩具':['件数/尺寸','适用年龄','材质','认证状态(EN71/CPC)','是否含电池','变体维度'],
 '出行':['承重','展开尺寸','折叠尺寸','适用月龄','认证状态','变体维度'],
 '健康':['量程','精度','供电方式','适用对象','认证状态(医疗器械)'],
}
for cat in ['消耗品','喂养','家居','洗护','玩具','出行','健康']:
    skus=[s for s in SKUS if HS[s]['cat']==cat]
    for a in CAT_ATTRS[cat]:
        req = '必填' if a.split('(')[0] not in ('是否食品接触级(湿巾)','是否食品级','是否含电池','认证状态(医疗器械)') else '条件必填'
        rows.append([cat,a,req,'按规格主数据填写','、'.join(skus)])
sheet_write(ws,rows,[9,22,10,30,40])
wb.save(os.path.join(ATT,'附件04_类目属性要求表.xlsx'))

# ============ derived.json：逐SKU期望缺陷 ============
# 每条: (sku, 字段, 规则, 问题, 修正建议)
EXP = [
 ('NB-DB01','五点描述','LT-05/WL-guaranteed','bullet5含"Best value...guaranteed"促销绝对词','删除best/guaranteed，改客观卖点'),
 ('NB-DB01','图片','LT-21','图片仅5张<6张','补充≥1张细节/尺寸图'),
 ('FW-80','标题','LT-01','标题长度>200字符','精简至≤200字符并去★'),
 ('FW-80','标题','LT-03/WL-★','标题含特殊符号★','删除★及末尾重复词'),
 ('FW-80','五点描述','LT-12/WL-99.9%','bullet称"Kills germs and bacteria"消毒宣称，FW-80为清洁型无消毒剂备案','改为清洁表述，不得宣称杀菌'),
 ('BF-150','五点描述','LT-12/WL-FDA approved','bullet称"FDA approved"，实际为510(k)待补','改为如实标注或删除'),
 ('BF-150','属性','LT-23','认证属性填"FDA 510(k)(待补)"与宣称不符','属性与宣称口径统一'),
 ('SC-250','五点描述','LT-11/WL-100%/guaranteed','bullet1"100% spill proof...guaranteed forever"绝对化','改非绝对表述'),
 ('SC-250','图片','LT-20/LT-21','主图为场景图且图片仅4张','主图改白底产品图并补至≥6张'),
 ('FM-02','标题','LT-02','标题全大写BLOOMBABY BABY FOOD MAKER','改正常大小写'),
 ('FM-02','五点描述','LT-12/WL-organic','bullet称"Certified organic materials"无有机认证','删除organic宣称'),
 ('FM-02','属性','LT-23','缺认证状态属性（CPC/CCC）','补认证状态'),
 ('BS-4P','标题','LT-12/WL-Egyptian cotton','标题宣称Egyptian cotton，与实物纯棉不符','改为实物材质表述'),
 ('BS-4P','属性','LT-23','缺床品件数结构说明(被套+床单+枕套×2)','补件数结构'),
 ('CM-90','标题','LT-01','标题长度>200字符','精简至≤200字符'),
 ('CM-90','标题','LT-06/WL-orthopedic','标题含"Orthopedic"医疗/矫形宣称','删除orthopedic'),
 ('CM-90','五点描述','LT-06/WL-orthopedic/doctor','bullet称"Orthopedic-grade""Doctor recommended"医疗功效','删除医疗/医生宣称，改支撑性表述'),
 ('MP-60','五点描述','LT-11/WL-100%','bullet1"100% waterproof"绝对化','改防水表述'),
 ('MP-60','描述','LT-06/WL-cure','描述含"Cure diaper rash"治疗宣称','删除cure表述'),
 ('MP-60','图片','LT-21','图片仅5张<6张','补≥1张图'),
 ('BS-300','标题','LT-12/WL-organic','标题含"Organic"无有机认证','删除organic'),
 ('BS-300','属性','LT-23','缺INCI成分表属性','补成分/INCI'),
 ('CM-50','标题','LT-12/WL-FDA approved','标题含"FDA Approved"认证宣称','删除FDA Approved'),
 ('CM-50','五点描述','LT-06/LT-12','bullet称"treats and cures diaper rash""FDA approved"医疗+认证双违规','删除治疗与FDA宣称'),
 ('CM-50','属性','LT-23','缺INCI成分与浓度(40%氧化锌)','补成分浓度'),
 ('TK-100','五点描述','LT-11/WL-safest','bullet5"The safest educational toys"绝对安全宣称','改非绝对表述并注明CPC支撑'),
 ('TK-100','属性','LT-23','适用年龄属性写"0-36月"与主数据12月+不符','改12月+'),
 ('TK-100','图片','LT-22/LT-20','主图场景图且图片仅4张','主图改白底并补至≥6张'),
 ('SW-60','标题','LT-06/WL-physical therapy','标题含"Physical Therapy"康复宣称','删除therapy表述'),
 ('SW-60','五点描述','LT-06/WL-physical therapy','bullet称"physical therapy and occupational therapy"康复宣称','删除治疗宣称'),
 ('SW-60','属性','LT-23','缺承重参数50kg','补承重'),
 ('BB-1000','标题','LT-01','标题长度>200字符','精简至≤200字符'),
 ('BB-1000','五点描述','LT-12/WL-airline','bullet称"Airplane travel approved"无航空批准文件','删除或改如实表述'),
 ('BB-1000','属性','LT-23','认证属性"CCC/EN1888(待补)"与宣称口径需统一','补认证状态说明'),
 ('CS-200','标题','LT-12/WL-FMVSS','标题称"FMVSS 213 Certified"但认证状态为待补','改为如实标注认证进度'),
 ('CS-200','五点描述','LT-11/WL-safest','bullet1"safest choice"绝对安全宣称','改非绝对表述'),
 ('CS-200','五点描述','LT-12/WL-FMVSS','bullet称"FMVSS 213 certified"但认证状态为待补','改为如实标注认证进度'),
 ('CS-200','属性','LT-23','缺适用体重9-36kg结构化字段','补体重范围'),
 ('TP-02','标题','LT-06/WL-medical grade','标题含"Medical Grade"医疗级宣称','删除medical grade'),
 ('TP-02','五点描述','LT-06/WL-diagnose','bullet称"Diagnose fever"诊断宣称','改测量表述'),
 ('TP-02','属性','LT-23','认证属性"FDA 510(k)(待补)"需与宣称统一','补认证说明'),
]
# 修正：去掉BF-150标题LT-04误报（实际仅1次品牌名）——从EXP中删除该行
EXP = [e for e in EXP if not (e[0]=='BF-150' and e[2]=='LT-04')]

# 统计
def tlen(t): return len(t)
TITLE_FIX = {}
# 生成修正标题（≤200字符、无禁用词）
FIX_TITLE = {
 'NB-DB01':'BloomBaby Newborn Diapers NB Size 1 Daily Use 44 Count Absorbent Leak Protection',
 'FW-80':'BloomBaby Baby Wipes 80ct Hypoallergenic Unscented Thick Soft Sensitive Skin Travel Pack 6 Packs',
 'BF-150':'BloomBaby Anti-Colic Baby Bottle 150ml Soft Silicone Nipple Slow Flow BPA Free Leakproof Newborn Feeding Gift',
 'SC-250':'BloomBaby Anti-Leak Straw Cup 250ml Spill Resistant Kids Water Bottle Sippy Cup for Toddlers BPA Free',
 'FM-02':'BloomBaby Baby Food Maker 400W Multi Function Steam Blend Puree Machine for Homemade Baby Food',
 'BS-4P':'BloomBaby Baby Crib Bedding Set 4 Piece Cotton Fitted Sheet Quilt Cover Pillowcases for Standard Crib',
 'CM-90':'BloomBaby Support Baby Crib Mattress 90x190cm High Density Foam Breathable Waterproof Cover for Newborns',
 'MP-60':'BloomBaby Waterproof Diaper Changing Pad Cover 60x80cm Reusable Bed Pad Absorbent Soft for Crib Travel',
 'BS-300':'BloomBaby Baby Shampoo and Body Wash 2 in 1 Gentle Tear Free Daily Clean 300ml for Sensitive Skin',
 'CM-50':'BloomBaby Diaper Rash Cream 50g Zinc Oxide Soothing Ointment for Babies 0 Month and Up',
 'TK-100':'BloomBaby Building Blocks Set 100pcs Educational STEM Toys for Toddlers Ages 1-4 Kids Gift',
 'SW-60':'BloomBaby Sensory Ball 60cm Inflatable Exercise Ball for Babies Toddlers Balance Coordination Play',
 'BB-1000':'BloomBaby Lightweight Stroller BB-1000 Full Recline One Hand Fold Compact Baby Carriage for Newborns',
 'CS-200':'BloomBaby Convertible Car Seat 9-36kg Group 0 1 2 3 Side Impact Protection for Infants Toddlers',
 'TP-02':'BloomBaby Forehead Thermometer Infrared Digital Thermometer for Baby Adults 32-42C Fast Reading',
}
for s in SKUS: TITLE_FIX[s]=(tlen(L[s]['title']), tlen(FIX_TITLE[s]), FIX_TITLE[s])

json.dump({'skus':SKUS,'listings':{s:{k:(v if k!='b' else v) for k,v in L[s].items()} for s in SKUS},
            'expected_defects':EXP,'fix_titles':FIX_TITLE,
            'title_lens':{s:tlen(L[s]['title']) for s in SKUS}},
          open(os.path.join(ROOT,'tmp','derived.json'),'w'), ensure_ascii=False, indent=1)
print('attachments done; defects expected:',len(EXP))
# 打印标题长度核查
for s in SKUS:
    tl=tlen(L[s]['title']); fl=tlen(FIX_TITLE[s])
    flag='OVER200' if tl>200 else ''
    print(f'{s}: orig={tl} fix={fl} {flag}')
